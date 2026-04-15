# memory.py - Sistema de memoria y aprendizaje persistente
"""
Almacena errores detectados, patrones de comportamiento del usuario
y construye un perfil que ajusta la sensibilidad del sistema con el tiempo.
"""
import json
import os
import logging
from datetime import datetime, timedelta

from config import DATA_DIR, MEMORY_FILE, PATTERNS_FILE, MEMORY_MAX_ERRORS, AUTOSAVE_EVERY

logger = logging.getLogger(__name__)


class MemorySystem:
    """Memoria persistente con aprendizaje de patrones de error."""

    _EMPTY_MEMORY = {
        "errors_detected": [],
        "total_analyses": 0,
        "errors_by_type": {},
        "errors_by_source": {},
        "sessions": [],
    }

    _EMPTY_PATTERNS = {
        "frequent_errors": [],
        "ignored_patterns": [],
        "user_profile": {
            "most_common_error_type": None,
            "error_frequency": "low",   # low | medium | high
            "common_apps": [],
            "active_since": None,
        },
    }

    # ─── Init ─────────────────────────────────────────────────────────────────

    def __init__(self):
        os.makedirs(DATA_DIR, exist_ok=True)
        self.memory = self._load_json(MEMORY_FILE, self._EMPTY_MEMORY)
        self.patterns = self._load_json(PATTERNS_FILE, self._EMPTY_PATTERNS)
        self._analyses_since_save = 0
        self._session_start = datetime.now().isoformat()

        if not self.patterns["user_profile"]["active_since"]:
            self.patterns["user_profile"]["active_since"] = self._session_start

        logger.info("MemorySystem iniciado — %d errores históricos cargados",
                    len(self.memory["errors_detected"]))

    # ─── Carga / Guardado ─────────────────────────────────────────────────────

    def _load_json(self, path: str, default: dict) -> dict:
        try:
            if os.path.exists(path):
                with open(path, "r", encoding="utf-8") as f:
                    data = json.load(f)
                    # Fusionar claves nuevas sin borrar datos existentes
                    for key, value in default.items():
                        data.setdefault(key, value)
                    return data
        except Exception as e:
            logger.warning("No se pudo cargar %s: %s — usando defaults", path, e)
        return dict(default)

    def save(self):
        """Persiste memoria y patrones en disco."""
        try:
            with open(MEMORY_FILE, "w", encoding="utf-8") as f:
                json.dump(self.memory, f, ensure_ascii=False, indent=2, default=str)
            with open(PATTERNS_FILE, "w", encoding="utf-8") as f:
                json.dump(self.patterns, f, ensure_ascii=False, indent=2)
        except Exception as e:
            logger.error("Error al guardar memoria: %s", e)

    # ─── Registro de errores ──────────────────────────────────────────────────

    def record_error(self, error_type: str, description: str,
                     source: str, priority: str):
        """Registra un error detectado y actualiza estadísticas."""
        entry = {
            "timestamp": datetime.now().isoformat(),
            "type": error_type,
            "description": description,
            "source": source,
            "priority": priority,
        }
        self.memory["errors_detected"].append(entry)

        # Limitar historial
        if len(self.memory["errors_detected"]) > MEMORY_MAX_ERRORS:
            self.memory["errors_detected"] = \
                self.memory["errors_detected"][-MEMORY_MAX_ERRORS:]

        # Contadores
        self.memory["total_analyses"] = self.memory.get("total_analyses", 0) + 1
        by_type = self.memory["errors_by_type"]
        by_type[error_type] = by_type.get(error_type, 0) + 1

        by_source = self.memory["errors_by_source"]
        by_source[source] = by_source.get(source, 0) + 1

        self._update_patterns()

        self._analyses_since_save += 1
        if self._analyses_since_save >= AUTOSAVE_EVERY:
            self.save()
            self._analyses_since_save = 0

    def _update_patterns(self):
        """Actualiza el perfil de usuario basado en estadísticas acumuladas."""
        by_type = self.memory["errors_by_type"]
        if not by_type:
            return

        most_common = max(by_type, key=by_type.get)
        total = sum(by_type.values())
        profile = self.patterns["user_profile"]

        profile["most_common_error_type"] = most_common

        ratio = by_type[most_common] / total if total else 0
        if total < 5:
            profile["error_frequency"] = "low"
        elif ratio > 0.5:
            profile["error_frequency"] = "high"
        elif ratio > 0.25:
            profile["error_frequency"] = "medium"
        else:
            profile["error_frequency"] = "low"

        # Top apps
        by_source = self.memory["errors_by_source"]
        top_apps = sorted(by_source, key=by_source.get, reverse=True)[:3]
        profile["common_apps"] = top_apps

    # ─── Consultas ────────────────────────────────────────────────────────────

    def is_pattern_ignored(self, pattern: str) -> bool:
        return pattern in self.patterns.get("ignored_patterns", [])

    def ignore_pattern(self, pattern: str):
        ignored = self.patterns.setdefault("ignored_patterns", [])
        if pattern not in ignored:
            ignored.append(pattern)
            self.save()

    def get_summary(self) -> dict:
        """Resumen de actividad de las últimas 24 horas."""
        cutoff = (datetime.now() - timedelta(hours=24)).isoformat()
        recent = [
            e for e in self.memory["errors_detected"]
            if e["timestamp"] >= cutoff
        ]
        by_priority = {"high": 0, "medium": 0, "low": 0}
        for e in recent:
            by_priority[e.get("priority", "low")] += 1

        return {
            "total_analyses": self.memory.get("total_analyses", 0),
            "errors_last_24h": len(recent),
            "by_priority": by_priority,
            "most_common_type": self.patterns["user_profile"]["most_common_error_type"],
            "error_frequency": self.patterns["user_profile"]["error_frequency"],
            "common_apps": self.patterns["user_profile"]["common_apps"],
        }

    def close(self):
        """Guarda todo al salir."""
        self.save()
        logger.info("MemorySystem cerrado — datos guardados")
