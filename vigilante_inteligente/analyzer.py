# analyzer.py - Motor de análisis con IA local (Ollama)
"""
Integra con Ollama para análisis profundo de texto.
Diseñado para ser rápido: prompts cortos, respuestas JSON estructuradas,
caché de resultados recientes para evitar análisis duplicados.
"""
import json
import re
import hashlib
import time
import logging
import requests
from typing import Optional

from config import (
    OLLAMA_URL, OLLAMA_MODEL, OLLAMA_TIMEOUT,
    OLLAMA_MAX_TOKENS, OLLAMA_TEMPERATURE, MAX_TEXT_ANALYZE,
    EMAIL_INDICATORS,
)

logger = logging.getLogger(__name__)

# ─── Plantillas de prompts ────────────────────────────────────────────────────

PROMPT_EMAIL = """\
Eres un corrector de correos empresariales. Analiza el texto en español/inglés.
Responde SOLO con JSON válido, sin explicaciones extra:
{{"errores": ["descripción corta"], "prioridad": "baja|media|alta", "resumen": "una frase"}}

Detecta SOLO problemas REALES:
- Tono inadecuado (demasiado informal en contexto formal o viceversa)
- Información contradictoria
- Referencias rotas ("ver adjunto" sin adjunto visible, "como hablamos" sin contexto)
- Errores factuales obvios

Texto:
{text}

JSON:"""

PROMPT_NUMBERS = """\
Analiza los números y datos cuantitativos del siguiente texto.
Responde SOLO con JSON válido:
{{"errores": ["descripción corta"], "prioridad": "baja|media|alta", "resumen": "una frase"}}

Busca:
- Totales que no cuadran
- Fechas imposibles o contradictorias
- Porcentajes fuera de rango (>100% sin contexto)
- Cantidades negativas donde no tiene sentido
- Inconsistencias entre cantidades mencionadas{excel_context}

Texto:
{text}

JSON:"""

PROMPT_GENERAL = """\
Analiza el siguiente texto y detecta errores importantes de contenido o lógica.
Responde SOLO con JSON válido:
{{"errores": ["descripción corta"], "prioridad": "baja|media|alta", "resumen": "una frase"}}

Si no hay errores claros, devuelve: {{"errores": [], "prioridad": "baja", "resumen": "Sin problemas detectados"}}

Texto:
{text}

JSON:"""


class OllamaAnalyzer:
    """Analiza texto usando modelos locales vía Ollama."""

    def __init__(self):
        self._cache: dict[str, tuple[dict, float]] = {}  # hash → (result, timestamp)
        self._cache_ttl = 120  # segundos
        self.available = self._check_availability()
        if self.available:
            logger.info("Ollama disponible en %s — modelo: %s", OLLAMA_URL, OLLAMA_MODEL)
        else:
            logger.warning("Ollama no disponible — modo solo-reglas activo")

    # ─── Disponibilidad ───────────────────────────────────────────────────────

    def _check_availability(self) -> bool:
        try:
            resp = requests.get(f"{OLLAMA_URL}/api/tags", timeout=3)
            return resp.status_code == 200
        except Exception:
            return False

    def recheck_availability(self) -> bool:
        self.available = self._check_availability()
        return self.available

    # ─── API call ─────────────────────────────────────────────────────────────

    def _call_ollama(self, prompt: str) -> Optional[str]:
        if not self.available:
            return None
        try:
            resp = requests.post(
                f"{OLLAMA_URL}/api/generate",
                json={
                    "model": OLLAMA_MODEL,
                    "prompt": prompt,
                    "stream": False,
                    "options": {
                        "num_predict": OLLAMA_MAX_TOKENS,
                        "temperature": OLLAMA_TEMPERATURE,
                        "top_p": 0.9,
                    },
                },
                timeout=OLLAMA_TIMEOUT,
            )
            if resp.status_code == 200:
                return resp.json().get("response", "")
        except requests.exceptions.Timeout:
            logger.warning("Ollama timeout — respuesta tomó más de %ds", OLLAMA_TIMEOUT)
        except Exception as e:
            logger.error("Error Ollama API: %s", e)
            self.available = False  # dejar de intentar hasta próximo ciclo
        return None

    # ─── Caché ────────────────────────────────────────────────────────────────

    def _cache_key(self, text: str, mode: str) -> str:
        return hashlib.md5(f"{mode}:{text[:200]}".encode()).hexdigest()

    def _get_cache(self, key: str) -> Optional[dict]:
        if key in self._cache:
            result, ts = self._cache[key]
            if time.time() - ts < self._cache_ttl:
                return result
            del self._cache[key]
        return None

    def _set_cache(self, key: str, result: dict):
        self._cache[key] = (result, time.time())
        # Limpiar caché antigua
        if len(self._cache) > 50:
            oldest = min(self._cache, key=lambda k: self._cache[k][1])
            del self._cache[oldest]

    # ─── Parse JSON robusto ───────────────────────────────────────────────────

    def _parse_response(self, raw: Optional[str]) -> Optional[dict]:
        if not raw:
            return None
        try:
            match = re.search(r'\{[^{}]*\}', raw, re.DOTALL)
            if match:
                data = json.loads(match.group())
                # Normalizar claves
                errors = data.get("errores", data.get("errors", []))
                priority_raw = data.get("prioridad", data.get("priority", "baja"))
                priority_map = {"baja": "low", "media": "medium", "alta": "high",
                                "low": "low", "medium": "medium", "high": "high"}
                return {
                    "errors": errors if isinstance(errors, list) else [str(errors)],
                    "priority": priority_map.get(str(priority_raw).lower(), "low"),
                    "summary": data.get("resumen", data.get("summary", "")),
                }
        except Exception as e:
            logger.debug("No se pudo parsear respuesta JSON: %s | raw: %s", e, raw[:100])
        return None

    # ─── Métodos públicos de análisis ─────────────────────────────────────────

    def analyze_email(self, text: str) -> Optional[dict]:
        """Analiza un correo electrónico."""
        key = self._cache_key(text, "email")
        cached = self._get_cache(key)
        if cached:
            return cached

        truncated = text[:MAX_TEXT_ANALYZE]
        prompt = PROMPT_EMAIL.format(text=truncated)
        result = self._parse_response(self._call_ollama(prompt))

        if result:
            self._set_cache(key, result)
        return result

    def analyze_numbers(self, text: str, excel_data: Optional[dict] = None) -> Optional[dict]:
        """Analiza consistencia numérica, opcionalmente vs datos Excel."""
        key = self._cache_key(text + str(excel_data), "numbers")
        cached = self._get_cache(key)
        if cached:
            return cached

        excel_ctx = ""
        if excel_data:
            excel_ctx = f"\n\nDatos de referencia Excel:\n{json.dumps(excel_data, ensure_ascii=False)[:300]}"

        truncated = text[:MAX_TEXT_ANALYZE]
        prompt = PROMPT_NUMBERS.format(text=truncated, excel_context=excel_ctx)
        result = self._parse_response(self._call_ollama(prompt))

        if result:
            self._set_cache(key, result)
        return result

    def analyze_general(self, text: str) -> Optional[dict]:
        """Análisis general de consistencia y calidad."""
        key = self._cache_key(text, "general")
        cached = self._get_cache(key)
        if cached:
            return cached

        truncated = text[:MAX_TEXT_ANALYZE]
        prompt = PROMPT_GENERAL.format(text=truncated)
        result = self._parse_response(self._call_ollama(prompt))

        if result:
            self._set_cache(key, result)
        return result

    def detect_text_type(self, text: str) -> str:
        """Clasifica el texto para elegir el prompt adecuado."""
        text_low = text.lower()
        if any(ind in text_low for ind in EMAIL_INDICATORS):
            return "email"
        if re.search(r'[\$€£¥]\s?\d|\d+\.?\d*\s?%|\d[\d,.]+', text):
            return "numbers"
        return "general"

    def analyze(self, text: str, excel_data: Optional[dict] = None) -> Optional[dict]:
        """Punto de entrada principal: detecta tipo y aplica análisis correcto."""
        text_type = self.detect_text_type(text)
        if text_type == "email":
            return self.analyze_email(text)
        if text_type == "numbers":
            return self.analyze_numbers(text, excel_data)
        return self.analyze_general(text)
