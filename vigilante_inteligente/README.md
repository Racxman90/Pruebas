# Vigilante Inteligente

Monitor autónomo de errores en tiempo real para Windows.  
Detecta errores en correos, textos y archivos Excel usando IA local (Ollama) + reglas deterministas.

---

## Arquitectura del sistema

```
vigilante_inteligente/
├── main.py              # Orquestador — arranca todo y procesa eventos
├── config.py            # Configuración centralizada (ajusta aquí)
├── watcher.py           # Detección: clipboard, teclado, archivos Excel
├── analyzer.py          # IA local — integración con Ollama
├── rules.py             # Motor de reglas sin IA (rápido y determinista)
├── notifier.py          # Alertas de escritorio con prioridades
├── memory.py            # Aprendizaje y perfil de errores persistente
├── excel_reader.py      # Lectura e integración con archivos Excel
├── setup_autostart.py   # Configurar inicio automático con Windows
├── requirements.txt     # Dependencias Python
└── data/                # Memoria, patrones y logs (se crea al iniciar)
    ├── memory.json
    ├── error_patterns.json
    └── vigilante.log
```

### Flujo de datos

```
[Portapapeles / Teclado / Excel]
           ↓
       watcher.py  →  event_queue
           ↓
       main.py  (procesador de eventos)
       ├── rules.py       → errores rápidos sin IA
       ├── analyzer.py    → análisis profundo con Ollama
       └── excel_reader.py → contexto numérico
           ↓
       notifier.py  → popup de escritorio
           ↓
       memory.py    → guarda y aprende
```

---

## Requisitos previos

| Requisito | Detalle |
|-----------|---------|
| Python | 3.10 o superior |
| Windows | 10 / 11 |
| Ollama | Opcional pero recomendado — [ollama.ai](https://ollama.ai) |
| Espacio en disco | ~100 MB (+ modelo Ollama: ~4 GB para llama3) |

---

## Instalación paso a paso

### 1. Clonar o descargar el proyecto

```bash
git clone https://github.com/racxman90/pruebas.git
cd pruebas/vigilante_inteligente
```

### 2. Crear entorno virtual

```bash
python -m venv venv
venv\Scripts\activate
```

### 3. Instalar dependencias

```bash
pip install -r requirements.txt
```

> **Nota:** `pywin32` puede requerir post-instalación:
> ```bash
> python venv\Scripts\pywin32_postinstall.py -install
> ```

### 4. Instalar Ollama (opcional — activa análisis IA)

1. Descargar desde [https://ollama.ai/download](https://ollama.ai/download)
2. Instalar y ejecutar Ollama
3. Descargar el modelo:

```bash
ollama pull llama3
# Alternativa más ligera:
ollama pull mistral
```

4. Verificar que está corriendo:

```bash
curl http://localhost:11434/api/tags
```

### 5. Ajustar configuración (opcional)

Editar `config.py` para personalizar:

```python
OLLAMA_MODEL = "llama3"          # modelo a usar
CLIPBOARD_CHECK_INTERVAL = 1.2   # frecuencia de monitoreo (segundos)
NOTIFICATION_COOLDOWN = 45       # segundos mínimos entre alertas iguales
EXCEL_WATCH_DIRS = [             # directorios que monitorear
    "C:/Users/TuUsuario/Documents",
    "C:/Users/TuUsuario/Desktop",
]
```

### 6. Ejecutar

```bash
# Con entorno virtual activo:
python main.py

# Sin ventana de consola (background):
pythonw main.py
```

---

## Configurar inicio automático con Windows

```bash
# Instalar autostart
python setup_autostart.py install

# Verificar estado
python setup_autostart.py status

# Desinstalar autostart
python setup_autostart.py remove
```

El script registra el programa en:
- `HKCU\Software\Microsoft\Windows\CurrentVersion\Run` (Registro de Windows)
- Como fallback: carpeta `%APPDATA%\Microsoft\Windows\Start Menu\Programs\Startup`

---

## Qué detecta el sistema

### Reglas automáticas (sin IA, instantáneas)

| Regla | Ejemplo detectado |
|-------|-------------------|
| **Adjunto faltante** | "Ver el archivo adjunto" sin adjunto |
| **Error de cálculo** | "3 + 4 = 8" en el texto |
| **Año fuera de rango** | Año 2045 en una fecha |
| **Tono inconsistente** | Saludo formal + despedida informal |
| **Contradicción** | "Es urgente" + "cuando puedas" |
| **Referencia huérfana** | "Como acordamos" sin contexto |

### Análisis IA (Ollama)

- **Correos**: tono, coherencia, referencias rotas
- **Números**: totales que no cuadran, porcentajes > 100%
- **General**: inconsistencias lógicas, datos contradictorios
- **Excel**: comparación entre texto y datos de la hoja

### Prioridades de alerta

| Nivel | Ícono | Cuándo |
|-------|-------|--------|
| `alta` | `[!!!]` | Error aritmético, adjunto faltante |
| `media` | `[!]` | Tono inadecuado, contradicción |
| `baja` | `[i]` | Referencia vaga, posible problema |

---

## Memoria y aprendizaje

El sistema guarda en `data/memory.json`:
- Historial de todos los errores detectados (últimos 1000)
- Conteo por tipo de error y aplicación
- Perfil del usuario (tipo de error más frecuente, apps usadas)

En `data/error_patterns.json`:
- Patrones ignorados (configurables)
- Perfil de frecuencia de errores (`low` / `medium` / `high`)

---

## Solución de problemas

**El sistema no detecta texto del portapapeles:**
```bash
pip install pyperclip
# En Windows puede necesitar: pip install pyperclip pywin32
```

**No aparecen notificaciones:**
```bash
pip install plyer
# Verificar que las notificaciones de Windows están habilitadas
```

**Ollama no responde:**
```bash
# Verificar que Ollama está corriendo
ollama serve
# Probar la API
curl http://localhost:11434/api/tags
```

**Error al importar win32:**
```bash
pip install pywin32
python venv\Scripts\pywin32_postinstall.py -install
```

**El teclado no se captura:**
- Ejecutar como Administrador puede ser necesario para hooks globales de teclado
- Alternativa: usar solo monitoreo de clipboard (siempre funciona sin permisos especiales)

---

## Escalabilidad futura

| Mejora | Descripción |
|--------|-------------|
| **Dashboard web** | Flask/FastAPI con historial de errores visualizado |
| **Integración Outlook** | `win32com.client` para leer/interceptar correos directamente |
| **UI de bandeja** | `pystray` para ícono en la barra de tareas con menú |
| **Modelos locales mejores** | `mistral-nemo`, `phi3-mini` para más velocidad |
| **Análisis de voz** | `whisper.cpp` para monitorear dictado |
| **Métricas** | SQLite + gráficas de errores por día/semana |
| **Modo silencioso** | Suprimir alertas durante reuniones (detectar Teams/Zoom activo) |
| **Sincronización** | Backup de perfiles de error en la nube |

---

## Dependencias clave

| Librería | Propósito |
|----------|-----------|
| `pyperclip` | Leer portapapeles |
| `pynput` | Capturar teclado globalmente |
| `watchdog` | Monitorear cambios en archivos |
| `openpyxl` | Leer archivos Excel |
| `requests` | Llamadas a la API de Ollama |
| `plyer` | Notificaciones de escritorio |
| `pywin32` | API Windows (procesos, ventanas) |
| `psutil` | Información de procesos del sistema |
