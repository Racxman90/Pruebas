#!/usr/bin/env python3
# setup_autostart.py - Configura el inicio automático en Windows
"""
Registra el Vigilante Inteligente para que arranque automáticamente
con Windows usando el Registro o la carpeta Startup.

Uso:
    python setup_autostart.py install    # instalar autostart
    python setup_autostart.py remove     # desinstalar autostart
    python setup_autostart.py status     # verificar estado
"""
import sys
import os

APP_NAME = "VigilanteInteligente"
SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
MAIN_SCRIPT = os.path.join(SCRIPT_DIR, "main.py")
VENV_PYTHON = os.path.join(SCRIPT_DIR, "venv", "Scripts", "pythonw.exe")


def get_python_executable() -> str:
    """Usa pythonw.exe si está en venv (sin ventana de consola)."""
    if os.path.exists(VENV_PYTHON):
        return VENV_PYTHON
    # Intentar encontrar pythonw en el mismo directorio que python
    python = sys.executable
    pythonw = python.replace("python.exe", "pythonw.exe")
    if os.path.exists(pythonw):
        return pythonw
    return python


def install_via_registry() -> bool:
    """Agrega entrada al registro de Windows (HKCU\\...\\Run)."""
    try:
        import winreg
        key_path = r"Software\Microsoft\Windows\CurrentVersion\Run"
        python_exe = get_python_executable()
        command = f'"{python_exe}" "{MAIN_SCRIPT}"'

        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, key_path,
                            0, winreg.KEY_SET_VALUE) as key:
            winreg.SetValueEx(key, APP_NAME, 0, winreg.REG_SZ, command)

        print(f"[OK] Autostart instalado en registro de Windows")
        print(f"     Comando: {command}")
        return True
    except ImportError:
        return False
    except Exception as e:
        print(f"[ERROR] No se pudo escribir al registro: {e}")
        return False


def install_via_startup_folder() -> bool:
    """Crea un .bat en la carpeta Startup del usuario."""
    try:
        startup_dir = os.path.join(
            os.environ.get("APPDATA", ""),
            r"Microsoft\Windows\Start Menu\Programs\Startup"
        )
        if not os.path.isdir(startup_dir):
            print(f"[ERROR] Carpeta Startup no encontrada: {startup_dir}")
            return False

        python_exe = get_python_executable()
        bat_path = os.path.join(startup_dir, f"{APP_NAME}.bat")

        bat_content = f"""@echo off
REM Vigilante Inteligente - Auto-inicio
cd /d "{SCRIPT_DIR}"
"{python_exe}" "{MAIN_SCRIPT}"
"""
        with open(bat_path, "w") as f:
            f.write(bat_content)

        print(f"[OK] Archivo de inicio creado: {bat_path}")
        return True
    except Exception as e:
        print(f"[ERROR] No se pudo crear archivo en Startup: {e}")
        return False


def remove_autostart() -> bool:
    """Elimina todas las entradas de autostart."""
    removed = False

    # Registro
    try:
        import winreg
        key_path = r"Software\Microsoft\Windows\CurrentVersion\Run"
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, key_path,
                            0, winreg.KEY_SET_VALUE) as key:
            winreg.DeleteValue(key, APP_NAME)
        print("[OK] Entrada del registro eliminada")
        removed = True
    except Exception:
        pass

    # Startup folder
    try:
        startup_dir = os.path.join(
            os.environ.get("APPDATA", ""),
            r"Microsoft\Windows\Start Menu\Programs\Startup"
        )
        bat_path = os.path.join(startup_dir, f"{APP_NAME}.bat")
        if os.path.exists(bat_path):
            os.remove(bat_path)
            print("[OK] Archivo .bat de Startup eliminado")
            removed = True
    except Exception as e:
        print(f"[WARN] {e}")

    if not removed:
        print("[INFO] No se encontraron entradas de autostart para eliminar")
    return removed


def check_status():
    """Verifica si el autostart está instalado."""
    registry_ok = False
    startup_ok = False

    try:
        import winreg
        key_path = r"Software\Microsoft\Windows\CurrentVersion\Run"
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, key_path) as key:
            val, _ = winreg.QueryValueEx(key, APP_NAME)
            registry_ok = True
            print(f"[OK] Registro: {val}")
    except Exception:
        print("[--] Registro: no instalado")

    startup_dir = os.path.join(
        os.environ.get("APPDATA", ""),
        r"Microsoft\Windows\Start Menu\Programs\Startup"
    )
    bat_path = os.path.join(startup_dir, f"{APP_NAME}.bat")
    if os.path.exists(bat_path):
        startup_ok = True
        print(f"[OK] Startup folder: {bat_path}")
    else:
        print("[--] Startup folder: no instalado")

    return registry_ok or startup_ok


# ─────────────────────────────────────────────────────────────────────────────

if __name__ == "__main__":
    action = sys.argv[1] if len(sys.argv) > 1 else "install"

    print(f"\n{'='*50}")
    print(f"  Vigilante Inteligente — Configuración de autostart")
    print(f"{'='*50}\n")

    if action == "install":
        print("Instalando autostart...\n")
        # Intentar registro primero, luego Startup folder como fallback
        if not install_via_registry():
            install_via_startup_folder()
        print("\n[INFO] El sistema se iniciará automáticamente con Windows")

    elif action == "remove":
        print("Eliminando autostart...\n")
        remove_autostart()

    elif action == "status":
        print("Verificando estado...\n")
        is_active = check_status()
        print(f"\nEstado: {'ACTIVO' if is_active else 'NO instalado'}")

    else:
        print(f"Uso: python {sys.argv[0]} [install|remove|status]")
