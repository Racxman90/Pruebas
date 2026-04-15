#!/usr/bin/env python3
# main.py - Orquestador principal del Vigilante Inteligente
"""
Punto de entrada del sistema. Coordina todos los módulos:
  watcher → event_queue → procesador → analyzer + rules → notifier → memory

Ejecutar:  python main.py
Detener:   Ctrl+C  (cierra limpiamente y guarda memoria)
"""
import queue
import logging
import signal
import sys
import time
import threading
import os
from datetime import datetime

# ── Logging primero ─────────────────────────────────────────────────────────
os.makedirs("data", exist_ok=True)

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(name)s — %(message)s",
    handlers=[
        logging.FileHandler("data/vigilante.log", encoding="utf-8"),
        logging.StreamHandler(sys.stdout),
    ],
)
logger = logging.getLogger("main")

# ── Módulos propios ──────────────────────────────────────────────────────────
from config import MIN_TEXT_LENGTH
from watcher import create_all_watchers, stop_all_watchers
from analyzer import OllamaAnalyzer
from rules import RuleEngine
from notifier import NotificationManager
from memory import MemorySystem
from excel_reader import ExcelReader

# ─────────────────────────────────────────────────────────────────────────────
BANNER = """
╔══════════════════════════════════════════════════════╗
║          VIGILANTE INTELIGENTE  v1.0                 ║
║   Monitor autónomo de errores en tiempo real         ║
║   Presiona Ctrl+C para detener                       ║
╚══════════════════════════════════════════════════════╝
"""

# Último Excel detectado (compartido entre hilos)
_last_excel_path: str = None
_excel_lock = threading.Lock()


# ─────────────────────────────────────────────────────────────────────────────
class Vigilante:
    """Controlador principal: orquesta watchers, análisis y notificaciones."""

    def __init__(self):
        self.event_queue: queue.Queue = queue.Queue(maxsize=100)
        self.analyzer = OllamaAnalyzer()
        self.rules = RuleEngine()
        self.notifier = NotificationManager()
        self.memory = MemorySystem()
        self.excel = ExcelReader()
        self._watchers = {}
        self._running = False
        self._processed = 0
        self._errors_found = 0

    # ── Ciclo principal ───────────────────────────────────────────────────────

    def start(self):
        print(BANNER)
        logger.info("Iniciando Vigilante Inteligente...")

        self._watchers = create_all_watchers(self.event_queue)
        self._running = True

        # Hilo de estadísticas periódicas
        stats_thread = threading.Thread(target=self._stats_loop, daemon=True)
        stats_thread.start()

        logger.info("Sistema activo — esperando eventos...")
        self.notifier.send(
            "Sistema Iniciado",
            "Vigilante Inteligente está activo y monitoreando.",
            priority="low",
            notification_type="startup",
        )

        try:
            while self._running:
                self._process_next_event()
        except KeyboardInterrupt:
            pass
        finally:
            self.shutdown()

    def shutdown(self):
        logger.info("Deteniendo sistema...")
        self._running = False
        stop_all_watchers(self._watchers)
        self.memory.close()
        self.notifier.stop()
        summary = self.memory.get_summary()
        print(f"\n{'─'*50}")
        print(f"  Sesión finalizada — {datetime.now().strftime('%H:%M:%S')}")
        print(f"  Textos procesados : {self._processed}")
        print(f"  Errores detectados: {self._errors_found}")
        print(f"  Total histórico   : {summary['total_analyses']}")
        print(f"{'─'*50}\n")

    # ── Procesador de eventos ─────────────────────────────────────────────────

    def _process_next_event(self):
        """Extrae y procesa un evento de la cola."""
        try:
            event = self.event_queue.get(timeout=1.0)
        except queue.Empty:
            return

        etype = event.get("type", "")

        # Actualizar Excel de referencia
        if etype in ("excel_modified", "excel_created"):
            self._handle_excel_event(event)
            return

        # Eventos de texto (clipboard, keyboard)
        text = event.get("text", "").strip()
        if not text or len(text) < MIN_TEXT_LENGTH:
            return

        source = event.get("source", "desconocido")
        logger.debug("Procesando evento '%s' desde '%s' (%d chars)", etype, source, len(text))
        self._processed += 1

        self._analyze_text(text, source)

    def _handle_excel_event(self, event: dict):
        global _last_excel_path
        path = event.get("path", "")
        action = "abierto" if event["type"] == "excel_created" else "modificado"
        logger.info("Excel %s: %s", action, os.path.basename(path))

        with _excel_lock:
            _last_excel_path = path

        self.notifier.send(
            f"Excel {action}",
            f"Archivo: {os.path.basename(path)}\nDatos disponibles para validación.",
            priority="low",
            notification_type="excel_event",
        )

    def _analyze_text(self, text: str, source: str):
        """Pipeline completo de análisis para un fragmento de texto."""
        all_errors = []
        max_priority = "low"
        priority_rank = {"low": 0, "medium": 1, "high": 2}

        # ── 1. Reglas rápidas (sin IA) ────────────────────────────────────────
        rule_results = self.rules.run_all(text)
        aggregated = self.rules.aggregate_errors(rule_results)

        if aggregated["errors"]:
            all_errors.extend(aggregated["errors"])
            if priority_rank[aggregated["priority"]] > priority_rank[max_priority]:
                max_priority = aggregated["priority"]

        needs_ai = self.rules.needs_ai_analysis(rule_results)

        # ── 2. Análisis IA (Ollama) ───────────────────────────────────────────
        if self.analyzer.available and needs_ai:
            excel_context = self._get_excel_context()
            ai_result = self.analyzer.analyze(text, excel_context)

            if ai_result and ai_result.get("errors"):
                # Evitar duplicados obvios
                for err in ai_result["errors"]:
                    if err and not any(err[:30] in ex for ex in all_errors):
                        all_errors.append(err)

                ai_priority = ai_result.get("priority", "low")
                if priority_rank.get(ai_priority, 0) > priority_rank.get(max_priority, 0):
                    max_priority = ai_priority

        # ── 3. Notificar y guardar ────────────────────────────────────────────
        if all_errors:
            self._errors_found += 1
            self.notifier.send_error_alert(all_errors, max_priority, source)

            for err in all_errors:
                self.memory.record_error(
                    error_type=self._classify_error(err),
                    description=err,
                    source=source,
                    priority=max_priority,
                )
            logger.info("✗ %d error(es) encontrados en texto de '%s' [%s]",
                        len(all_errors), source, max_priority.upper())
        else:
            logger.debug("✓ Texto de '%s' sin errores", source)

    # ── Helpers ───────────────────────────────────────────────────────────────

    def _get_excel_context(self):
        """Devuelve contexto del último Excel conocido (si existe)."""
        with _excel_lock:
            path = _last_excel_path

        if not path:
            # Intentar con archivos abiertos en Excel
            open_files = self.excel.get_open_excel_files()
            if open_files:
                path = open_files[0]

        if path:
            return self.excel.get_context_for_analysis(path)
        return None

    def _classify_error(self, error_description: str) -> str:
        """Clasifica un error para la memoria."""
        desc_lower = error_description.lower()
        if "adjunto" in desc_lower or "attach" in desc_lower:
            return "attachment"
        if "cálculo" in desc_lower or "número" in desc_lower or "total" in desc_lower:
            return "numerical"
        if "tono" in desc_lower or "formal" in desc_lower or "informal" in desc_lower:
            return "tone"
        if "fecha" in desc_lower or "año" in desc_lower:
            return "date"
        if "contradicción" in desc_lower or "inconsistencia" in desc_lower:
            return "contradiction"
        return "general"

    def _stats_loop(self):
        """Imprime estadísticas cada 5 minutos."""
        while self._running:
            time.sleep(300)
            if self._running:
                summary = self.memory.get_summary()
                logger.info(
                    "Stats — Procesados: %d | Errores hoy: %d | Tipo más común: %s",
                    self._processed,
                    summary["errors_last_24h"],
                    summary["most_common_type"] or "N/A",
                )


# ─────────────────────────────────────────────────────────────────────────────

def main():
    vigilante = Vigilante()

    # Manejo de señales para cierre limpio en Windows
    def handle_signal(sig, frame):
        logger.info("Señal de cierre recibida")
        vigilante._running = False

    signal.signal(signal.SIGINT, handle_signal)
    signal.signal(signal.SIGTERM, handle_signal)

    vigilante.start()


if __name__ == "__main__":
    main()
