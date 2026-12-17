"""Rutas persistentes externas y recursos incluidos por PyInstaller."""

import sys
import tempfile
from pathlib import Path


def directorio_aplicacion() -> Path:
    if not getattr(sys, "frozen", False):
        return Path(__file__).resolve().parent.parent

    ejecutable = Path(sys.executable).resolve()
    # El ejecutable de macOS vive en Nombre.app/Contents/MacOS.
    bundle = next((p for p in ejecutable.parents if p.suffix.lower() == ".app"), None)
    return bundle.parent if bundle else ejecutable.parent


def directorio_trabajo(aplicacion: Path) -> Path:
    if not getattr(sys, "frozen", False):
        return aplicacion
    try:
        # Comprobar permisos reales; os.access no siempre refleja ACL/permisos.
        with tempfile.TemporaryFile(dir=aplicacion):
            pass
    except OSError:
        return Path.home() / "CNBVResponse"
    return aplicacion


DIRECTORIO_APLICACION = directorio_aplicacion()
DIRECTORIO_TRABAJO = directorio_trabajo(DIRECTORIO_APLICACION)
DIRECTORIO_RECURSOS = Path(__file__).resolve().parent / "assets"


def archivo_credenciales() -> Path:
    if not getattr(sys, "frozen", False):
        return DIRECTORIO_APLICACION / "app" / "credenciales.json"
    externo = DIRECTORIO_APLICACION / "credenciales.json"
    if externo.is_file():
        return externo
    # Permite colocar las credenciales en la carpeta personal si la instalación
    # está protegida. Nunca buscar secretos dentro del temporal de PyInstaller.
    return DIRECTORIO_TRABAJO / "credenciales.json"
