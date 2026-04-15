# notifier.py - Sistema de notificaciones con prioridad y anti-spam
"""
Gestiona las alertas al usuario mediante popups del sistema.
Cola con prioridades, cooldown por tipo para no ser intrusivo,
y fallback a consola si plyer no funciona.
"""
import time
import queue
import threading
import logging
from typing import Optional

try:
    from plyer import notification as plyer_notify
    PLYER_AVAILABLE = True
except ImportError:
    PLYER_AVAILABLE = False

try:
    import win10toast
    WIN10TOAST_AVAILABLE = True
except ImportError:
    WIN10TOAST_AVAILABLE = False

from config import NOTIFICATION_COOLDOWN, NOTIFICATION_TIMEOUT_HIGH, NOTIFICATION_TIMEOUT_LOW

logger = logging.getLogger(__name__)

# Mapa de prioridad → número (menor = más urgente en PriorityQueue)
PRIORITY_NUM = {"high": 1, "medium": 2, "low": 3}
PRIORITY_LABELS = {"high": "ALTA", "medium": "MEDIA", "low": "BAJA"}
PRIORITY_ICONS = {"high": "[!!!]", "medium": "[!]", "low": "[i]"}


class NotificationManager:
    """
    Cola de notificaciones con:
    - Prioridades (alta pasa primero)
    - Cooldown por tipo (evita spam)
    - Deduplicación de mensajes idénticos
    - Fallback a consola si no hay GUI
    """

    def __init__(self):
        self._queue: queue.PriorityQueue = queue.PriorityQueue()
        self._last_notif: dict[str, float] = {}  # tipo → timestamp
        self._seen_messages: set[str] = set()    # deduplicación
        self._running = True
        self._worker = threading.Thread(target=self._process_loop, daemon=True)
        self._worker.start()
        logger.info("NotificationManager iniciado (plyer=%s)", PLYER_AVAILABLE)

    # ─── API pública ──────────────────────────────────────────────────────────

    def send(self, title: str, message: str,
             priority: str = "medium",
             notification_type: str = "general"):
        """Encola una notificación."""
        # Deduplicar: mismo mensaje en los últimos 60s → ignorar
        msg_key = f"{notification_type}:{message[:80]}"
        if msg_key in self._seen_messages:
            return
        self._seen_messages.add(msg_key)
        # Limpiar set periódicamente para no crecer indefinidamente
        if len(self._seen_messages) > 200:
            self._seen_messages.clear()

        priority_num = PRIORITY_NUM.get(priority, 2)
        self._queue.put((priority_num, time.time(), {
            "title": title,
            "message": message,
            "priority": priority,
            "type": notification_type,
        }))

    def send_error_alert(self, errors: list[str], priority: str,
                         source: str = "texto"):
        """Atajo para enviar alerta de errores detectados."""
        if not errors:
            return
        title = f"Error detectado en {source}"
        # Máximo 3 errores en el popup para no saturar
        body = "\n".join(f"• {e}" for e in errors[:3])
        if len(errors) > 3:
            body += f"\n(+{len(errors) - 3} más)"
        self.send(title, body, priority=priority,
                  notification_type=f"error_{source}")

    def stop(self):
        self._running = False

    # ─── Worker ───────────────────────────────────────────────────────────────

    def _process_loop(self):
        """Procesa la cola de notificaciones en hilo dedicado."""
        while self._running:
            try:
                _, _, notif = self._queue.get(timeout=1.0)
                if self._can_notify(notif["type"]):
                    self._show(notif)
                    self._last_notif[notif["type"]] = time.time()
                else:
                    logger.debug("Notificación suprimida por cooldown: %s", notif["type"])
            except queue.Empty:
                continue
            except Exception as e:
                logger.error("Error en loop de notificaciones: %s", e)

    def _can_notify(self, notif_type: str) -> bool:
        last = self._last_notif.get(notif_type, 0)
        return (time.time() - last) >= NOTIFICATION_COOLDOWN

    def _show(self, notif: dict):
        """Muestra la notificación usando el backend disponible."""
        priority = notif["priority"]
        icon = PRIORITY_ICONS.get(priority, "[!]")
        label = PRIORITY_LABELS.get(priority, "MEDIA")
        title = f"Vigilante {icon} [{label}] — {notif['title']}"
        message = notif["message"][:250]
        timeout = NOTIFICATION_TIMEOUT_HIGH if priority == "high" else NOTIFICATION_TIMEOUT_LOW

        shown = False

        # Backend 1: plyer (multiplataforma)
        if PLYER_AVAILABLE:
            try:
                plyer_notify.notify(
                    title=title,
                    message=message,
                    app_name="Vigilante Inteligente",
                    timeout=timeout,
                )
                shown = True
            except Exception as e:
                logger.debug("plyer falló: %s", e)

        # Backend 2: win10toast
        if not shown and WIN10TOAST_AVAILABLE:
            try:
                toaster = win10toast.ToastNotifier()
                toaster.show_toast(title, message,
                                   duration=timeout, threaded=True)
                shown = True
            except Exception as e:
                logger.debug("win10toast falló: %s", e)

        # Fallback: consola
        if not shown:
            separator = "=" * 60
            print(f"\n{separator}")
            print(f"  VIGILANTE INTELIGENTE — {label}")
            print(f"  {notif['title']}")
            print(f"  {message}")
            print(separator)
