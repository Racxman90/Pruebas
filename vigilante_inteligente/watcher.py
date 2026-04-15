# watcher.py - Detección de eventos en tiempo real
"""
Tres watchers independientes que corren en hilos daemon:
  1. ClipboardWatcher  — polling del portapapeles cada N segundos
  2. KeyboardWatcher   — captura texto tecleado en apps objetivo
  3. FileWatcher       — watchdog sobre directorios para archivos Excel

Cada uno publica eventos en una queue compartida consumida por main.py
"""
import threading
import time
import queue
import logging
import os

try:
    import pyperclip
    PYPERCLIP_AVAILABLE = True
except ImportError:
    PYPERCLIP_AVAILABLE = False

try:
    from pynput import keyboard as pynput_keyboard
    PYNPUT_AVAILABLE = True
except ImportError:
    PYNPUT_AVAILABLE = False

try:
    from watchdog.observers import Observer
    from watchdog.events import FileSystemEventHandler
    WATCHDOG_AVAILABLE = True
except ImportError:
    WATCHDOG_AVAILABLE = False

try:
    import win32gui
    import win32process
    import psutil
    WIN32_AVAILABLE = True
except ImportError:
    WIN32_AVAILABLE = False

from config import (
    CLIPBOARD_CHECK_INTERVAL, KEYBOARD_BUFFER_TIMEOUT,
    MIN_TEXT_LENGTH, EXCEL_EXTENSIONS, EXCEL_WATCH_DIRS, TARGET_APPS,
)

logger = logging.getLogger(__name__)

# ─── Tipos de eventos ─────────────────────────────────────────────────────────
# Cada evento es un dict con 'type' + campos específicos

EVT_CLIPBOARD = "clipboard"
EVT_KEYBOARD = "keyboard"
EVT_EXCEL_MODIFIED = "excel_modified"
EVT_EXCEL_CREATED = "excel_created"


# ─── 1. Clipboard Watcher ─────────────────────────────────────────────────────

class ClipboardWatcher(threading.Thread):
    """Detecta cambios en el portapapeles por polling."""

    def __init__(self, event_queue: queue.Queue):
        super().__init__(daemon=True, name="ClipboardWatcher")
        self.event_queue = event_queue
        self._last_text = ""
        self._running = True

    def run(self):
        if not PYPERCLIP_AVAILABLE:
            logger.warning("pyperclip no disponible — clipboard watcher desactivado")
            return

        logger.info("ClipboardWatcher iniciado")
        while self._running:
            try:
                current = pyperclip.paste()
                if (current
                        and current != self._last_text
                        and len(current.strip()) >= MIN_TEXT_LENGTH):
                    self._last_text = current
                    self.event_queue.put({
                        "type": EVT_CLIPBOARD,
                        "text": current,
                        "source": "clipboard",
                    })
                    logger.debug("Clipboard: %d chars detectados", len(current))
            except Exception as e:
                logger.debug("Clipboard error: %s", e)
            time.sleep(CLIPBOARD_CHECK_INTERVAL)

    def stop(self):
        self._running = False


# ─── 2. Keyboard Watcher ─────────────────────────────────────────────────────

class KeyboardWatcher:
    """
    Captura texto tecleado en aplicaciones objetivo.
    Usa un buffer con timer: cuando el usuario deja de escribir
    por KEYBOARD_BUFFER_TIMEOUT segundos, vuelca el buffer.
    """

    def __init__(self, event_queue: queue.Queue):
        self.event_queue = event_queue
        self._buffer: list[str] = []
        self._timer: threading.Timer = None
        self._listener = None
        self._lock = threading.Lock()

    def _get_active_app(self) -> str:
        if not WIN32_AVAILABLE:
            return "unknown"
        try:
            hwnd = win32gui.GetForegroundWindow()
            _, pid = win32process.GetWindowThreadProcessId(hwnd)
            proc = psutil.Process(pid)
            return proc.name().lower().replace(".exe", "")
        except Exception:
            return "unknown"

    def _on_press(self, key):
        try:
            char = None
            if hasattr(key, "char") and key.char:
                char = key.char
            elif key == pynput_keyboard.Key.space:
                char = " "
            elif key == pynput_keyboard.Key.enter:
                char = "\n"
                self._schedule_flush(immediate=True)
                return

            if char:
                with self._lock:
                    self._buffer.append(char)
                self._schedule_flush()
        except Exception as e:
            logger.debug("Keyboard press error: %s", e)

    def _schedule_flush(self, immediate: bool = False):
        if self._timer:
            self._timer.cancel()
        delay = 0.1 if immediate else KEYBOARD_BUFFER_TIMEOUT
        self._timer = threading.Timer(delay, self._flush)
        self._timer.daemon = True
        self._timer.start()

    def _flush(self):
        with self._lock:
            text = "".join(self._buffer).strip()
            self._buffer.clear()

        if len(text) < MIN_TEXT_LENGTH:
            return

        app = self._get_active_app()
        is_target = any(t in app for t in TARGET_APPS)

        if is_target:
            self.event_queue.put({
                "type": EVT_KEYBOARD,
                "text": text,
                "source": app,
            })
            logger.debug("Keyboard flush: %d chars desde '%s'", len(text), app)

    def start(self):
        if not PYNPUT_AVAILABLE:
            logger.warning("pynput no disponible — keyboard watcher desactivado")
            return
        self._listener = pynput_keyboard.Listener(on_press=self._on_press)
        self._listener.daemon = True
        self._listener.start()
        logger.info("KeyboardWatcher iniciado")

    def stop(self):
        if self._timer:
            self._timer.cancel()
        if self._listener:
            self._listener.stop()


# ─── 3. Excel / File Watcher ─────────────────────────────────────────────────

class _ExcelEventHandler(FileSystemEventHandler):
    """Handler de watchdog para archivos Excel."""

    def __init__(self, event_queue: queue.Queue):
        super().__init__()
        self.event_queue = event_queue

    def _is_excel(self, path: str) -> bool:
        return any(path.lower().endswith(ext) for ext in EXCEL_EXTENSIONS)

    def on_modified(self, event):
        if not event.is_directory and self._is_excel(event.src_path):
            self.event_queue.put({
                "type": EVT_EXCEL_MODIFIED,
                "path": event.src_path,
            })

    def on_created(self, event):
        if not event.is_directory and self._is_excel(event.src_path):
            self.event_queue.put({
                "type": EVT_EXCEL_CREATED,
                "path": event.src_path,
            })


class FileWatcher:
    """Observa directorios en busca de cambios en archivos Excel."""

    def __init__(self, event_queue: queue.Queue):
        self.event_queue = event_queue
        self._observer: Observer = None

    def start(self, directories: list[str] = None):
        if not WATCHDOG_AVAILABLE:
            logger.warning("watchdog no disponible — file watcher desactivado")
            return

        dirs = directories or EXCEL_WATCH_DIRS
        handler = _ExcelEventHandler(self.event_queue)

        self._observer = Observer()
        watched = 0
        for d in dirs:
            if os.path.isdir(d):
                self._observer.schedule(handler, d, recursive=False)
                watched += 1
            else:
                logger.debug("Directorio no encontrado: %s", d)

        if watched:
            self._observer.start()
            logger.info("FileWatcher observando %d directorios", watched)
        else:
            logger.warning("FileWatcher: ningún directorio válido para observar")

    def stop(self):
        if self._observer and self._observer.is_alive():
            self._observer.stop()
            self._observer.join()


# ─── Fábrica ──────────────────────────────────────────────────────────────────

def create_all_watchers(event_queue: queue.Queue) -> dict:
    """Crea e inicia todos los watchers, devuelve referencias para cleanup."""
    clipboard = ClipboardWatcher(event_queue)
    keyboard = KeyboardWatcher(event_queue)
    files = FileWatcher(event_queue)

    clipboard.start()
    keyboard.start()
    files.start()

    return {"clipboard": clipboard, "keyboard": keyboard, "files": files}


def stop_all_watchers(watchers: dict):
    """Detiene todos los watchers de forma ordenada."""
    for name, w in watchers.items():
        try:
            w.stop()
            logger.debug("Watcher '%s' detenido", name)
        except Exception as e:
            logger.warning("Error al detener watcher '%s': %s", name, e)
