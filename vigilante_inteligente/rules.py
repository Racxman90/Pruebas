# rules.py - Motor de reglas híbrido (deterministas + contextuales)
"""
Capa rápida de detección sin IA. Evalúa texto con regex y lógica
determinista antes de escalar a Ollama, reduciendo latencia y carga.
"""
import re
import logging
from dataclasses import dataclass, field
from datetime import datetime
from typing import List

from config import ATTACHMENT_KEYWORDS, EMAIL_INDICATORS

logger = logging.getLogger(__name__)


@dataclass
class RuleResult:
    triggered: bool
    errors: List[str]
    priority: str          # 'low' | 'medium' | 'high'
    rule_name: str
    needs_ai: bool = False  # si True → el analyzer debe profundizar con IA
    metadata: dict = field(default_factory=dict)


class RuleEngine:
    """Ejecuta todas las reglas sobre un texto y devuelve resultados agregados."""

    # ─── Reglas individuales ──────────────────────────────────────────────────

    def check_attachment_reference(self, text: str) -> RuleResult:
        """Detecta mención de adjunto sin confirmación de archivo."""
        text_low = text.lower()
        triggered = any(kw in text_low for kw in ATTACHMENT_KEYWORDS)
        if triggered:
            return RuleResult(
                triggered=True,
                errors=["Texto menciona un adjunto — verifica que el archivo fue incluido."],
                priority="high",
                rule_name="attachment_reference",
                needs_ai=False,
            )
        return RuleResult(False, [], "low", "attachment_reference")

    def check_numerical_errors(self, text: str) -> RuleResult:
        """Valida operaciones aritméticas explícitas y detecta anomalías numéricas."""
        errors = []
        metadata = {"numbers_found": [], "amounts": []}

        # Suma explícita: "3 + 4 = 8"
        for a, b, c in re.findall(r'(\d+)\s*\+\s*(\d+)\s*=\s*(\d+)', text):
            if int(a) + int(b) != int(c):
                errors.append(f"Cálculo incorrecto: {a} + {b} ≠ {c} (debería ser {int(a)+int(b)})")

        # Resta explícita: "10 - 3 = 6"
        for a, b, c in re.findall(r'(\d+)\s*-\s*(\d+)\s*=\s*(\d+)', text):
            if int(a) - int(b) != int(c):
                errors.append(f"Cálculo incorrecto: {a} - {b} ≠ {c} (debería ser {int(a)-int(b)})")

        # Años fuera de rango razonable
        current_year = datetime.now().year
        for year_str in re.findall(r'\b((?:19|20)\d{2})\b', text):
            year = int(year_str)
            if year > current_year + 5 or year < 1990:
                errors.append(f"Año fuera de rango: {year_str}")

        # Recopilar montos para metadatos (los analizará la IA si hay texto largo)
        amounts = re.findall(
            r'[\$€£¥]\s?[\d,]+\.?\d*|\d[\d,]*\.?\d*\s?(?:USD|EUR|MXN|pesos?|dólares?)',
            text, re.IGNORECASE
        )
        metadata["amounts"] = amounts

        if errors:
            return RuleResult(True, errors, "high", "numerical_check", needs_ai=True, metadata=metadata)
        if amounts:
            return RuleResult(False, [], "low", "numerical_check", needs_ai=True, metadata=metadata)
        return RuleResult(False, [], "low", "numerical_check", metadata=metadata)

    def check_email_tone(self, text: str) -> RuleResult:
        """Detecta inconsistencias de tono y contradicciones en correos."""
        text_low = text.lower()
        errors = []

        is_email = any(ind in text_low for ind in EMAIL_INDICATORS)
        if not is_email:
            return RuleResult(False, [], "low", "email_tone")

        # Tono contradictorio: formal + informal
        has_formal = any(w in text_low for w in ["estimado", "estimada", "dear", "distinguished"])
        has_informal_close = any(w in text_low for w in ["ciao", "bye", "besos", "chao", "hasta luego"])
        if has_formal and has_informal_close:
            errors.append("Tono inconsistente: saludo formal con despedida informal.")

        # Urgencia contradictoria
        if "urgente" in text_low and "cuando puedas" in text_low:
            errors.append("Contradicción: el texto dice 'urgente' pero también 'cuando puedas'.")

        # "Sin embargo" contradictorio (mejora futura con NLP)
        if re.search(r'no hay problema.{0,40}problema', text_low):
            errors.append("Posible contradicción detectada cerca de 'no hay problema'.")

        priority = "medium" if errors else "low"
        needs_ai = is_email  # siempre refinar correos con IA
        return RuleResult(bool(errors), errors, priority, "email_tone", needs_ai=needs_ai)

    def check_date_consistency(self, text: str) -> RuleResult:
        """Detecta fechas incoherentes entre sí o con el contexto."""
        errors = []
        today = datetime.now()

        # Extraer fechas dd/mm/aaaa o dd-mm-aaaa
        dates_raw = re.findall(r'\b(\d{1,2})[/\-](\d{1,2})[/\-](\d{2,4})\b', text)
        parsed_dates = []
        for d, m, y in dates_raw:
            try:
                year = int(y) if len(y) == 4 else 2000 + int(y)
                dt = datetime(year, int(m), int(d))
                parsed_dates.append(dt)
            except ValueError:
                errors.append(f"Fecha inválida: {d}/{m}/{y}")

        # Detectar fechas pasadas que se referencian como futuras
        future_words = ["próximo", "siguiente", "venidero", "next", "upcoming"]
        has_future_ref = any(fw in text.lower() for fw in future_words)
        if has_future_ref:
            for dt in parsed_dates:
                if dt < today:
                    errors.append(f"Fecha {dt.strftime('%d/%m/%Y')} referida como futura pero ya pasó.")

        priority = "high" if errors else "low"
        return RuleResult(bool(errors), errors, priority, "date_consistency")

    def check_missing_context(self, text: str) -> RuleResult:
        """Detecta referencias huérfanas ('como acordamos', 'el archivo', etc.)."""
        errors = []
        text_low = text.lower()

        orphan_patterns = [
            (r'\bcomo acordamos\b', "Referencia a acuerdo previo no especificado."),
            (r'\bel archivo\b(?!\s+\w+\.)', "Referencia a 'el archivo' sin nombre específico."),
            (r'\bel informe\b(?!\s+de|\s+del|\s+sobre)', "Referencia a 'el informe' sin contexto."),
            (r'\blos datos\b(?!\s+de|\s+del)', "Referencia vaga a 'los datos'."),
        ]
        for pattern, msg in orphan_patterns:
            if re.search(pattern, text_low):
                errors.append(msg)

        priority = "low" if errors else "low"
        return RuleResult(bool(errors), errors, priority, "missing_context", needs_ai=bool(errors))

    # ─── Ejecutor de todas las reglas ─────────────────────────────────────────

    def run_all(self, text: str) -> List[RuleResult]:
        """Aplica todas las reglas y devuelve solo las disparadas."""
        checks = [
            self.check_attachment_reference,
            self.check_numerical_errors,
            self.check_email_tone,
            self.check_date_consistency,
            self.check_missing_context,
        ]
        results = []
        for check in checks:
            try:
                result = check(text)
                results.append(result)
            except Exception as e:
                logger.warning("Error en regla %s: %s", check.__name__, e)
        return results

    def needs_ai_analysis(self, results: List[RuleResult]) -> bool:
        """¿Alguna regla recomienda escalado a IA?"""
        return any(r.needs_ai for r in results)

    def aggregate_errors(self, results: List[RuleResult]) -> dict:
        """Consolida todos los errores de reglas en un dict uniforme."""
        all_errors = []
        max_priority = "low"
        priority_rank = {"low": 0, "medium": 1, "high": 2}

        for r in results:
            if r.triggered:
                all_errors.extend(r.errors)
                if priority_rank.get(r.priority, 0) > priority_rank.get(max_priority, 0):
                    max_priority = r.priority

        return {
            "errors": all_errors,
            "priority": max_priority,
            "triggered_rules": [r.rule_name for r in results if r.triggered],
        }
