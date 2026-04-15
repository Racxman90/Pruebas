# config.py - Configuración central del Vigilante Inteligente
import os

# ─── Ollama / IA ──────────────────────────────────────────────────────────────
OLLAMA_URL = "http://localhost:11434"
OLLAMA_MODEL = "llama3"          # Alternativa: "mistral", "phi3"
OLLAMA_TIMEOUT = 20              # segundos máximo de espera por respuesta
OLLAMA_MAX_TOKENS = 250          # tokens máximos en respuesta
OLLAMA_TEMPERATURE = 0.1         # bajo = más determinista y consistente

# ─── Monitoreo ────────────────────────────────────────────────────────────────
CLIPBOARD_CHECK_INTERVAL = 1.2   # segundos entre lecturas del portapapeles
KEYBOARD_BUFFER_TIMEOUT = 2.5    # segundos de silencio antes de analizar texto
MIN_TEXT_LENGTH = 30             # caracteres mínimos para disparar análisis
MAX_TEXT_ANALYZE = 800           # caracteres máximos enviados a la IA

# ─── Alertas ──────────────────────────────────────────────────────────────────
NOTIFICATION_COOLDOWN = 45       # segundos mínimos entre alertas del mismo tipo
NOTIFICATION_TIMEOUT_HIGH = 10   # segundos visibles — prioridad alta
NOTIFICATION_TIMEOUT_LOW = 5     # segundos visibles — prioridad baja/media

# ─── Excel ────────────────────────────────────────────────────────────────────
EXCEL_EXTENSIONS = ('.xlsx', '.xls', '.xlsm', '.xlsb')
EXCEL_WATCH_DIRS = [
    os.path.expanduser("~/Documents"),
    os.path.expanduser("~/Desktop"),
    os.path.expanduser("~/Downloads"),
]
EXCEL_MAX_ROWS = 200             # filas máximas a leer de Excel
EXCEL_MAX_COLS = 20              # columnas máximas a leer de Excel

# ─── Memoria / Persistencia ───────────────────────────────────────────────────
DATA_DIR = os.path.join(os.path.dirname(__file__), "data")
MEMORY_FILE = os.path.join(DATA_DIR, "memory.json")
PATTERNS_FILE = os.path.join(DATA_DIR, "error_patterns.json")
LOG_FILE = os.path.join(DATA_DIR, "vigilante.log")
MEMORY_MAX_ERRORS = 1000         # máximo de errores guardados en historial
AUTOSAVE_EVERY = 15              # guardar memoria cada N análisis

# ─── Aplicaciones objetivo para captura de teclado ───────────────────────────
TARGET_APPS = [
    "outlook", "thunderbird",    # clientes de correo
    "chrome", "firefox", "msedge", "brave",  # navegadores
    "winword", "libreoffice",    # procesadores de texto
    "notepad", "notepad++",      # editores
]

# ─── Reglas ───────────────────────────────────────────────────────────────────
# Palabras que indican referencia a adjunto
ATTACHMENT_KEYWORDS = [
    "adjunto", "adjuntos", "adjuntó", "adjunta", "adjuntamos",
    "ver adjunto", "en el adjunto", "archivo adjunto", "documento adjunto",
    "attached", "attachment", "please find", "see attached",
    "enclosed", "herewith",
]

# Palabras que disparan análisis de correo
EMAIL_INDICATORS = [
    "estimado", "estimada", "dear", "buenos días", "buenas tardes",
    "buenas noches", "saludos", "atentamente", "cordialmente",
    "subject:", "asunto:", "para:", "to:", "de:", "from:",
]
