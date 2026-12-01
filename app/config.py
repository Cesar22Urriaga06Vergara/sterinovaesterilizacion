from __future__ import annotations

import os
import shutil
import sys
from dataclasses import dataclass
from pathlib import Path

from dotenv import load_dotenv


def get_runtime_base_dir() -> Path:
    """Carpeta donde viven datos/, salida/ y .env (junto al .exe o raíz del proyecto)."""
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent.parent


def get_bundle_dir() -> Path:
    """Carpeta de recursos internos (templates, static y plantillas por defecto)."""
    if getattr(sys, "frozen", False):
        return Path(getattr(sys, "_MEIPASS")).resolve()
    return Path(__file__).resolve().parent.parent


BASE_DIR = get_runtime_base_dir()


@dataclass(frozen=True)
class AppConfig:
    base_dir: Path
    bundle_dir: Path
    datos_dir: Path
    salida_dir: Path
    pdf_dir: Path
    firmas_dir: Path
    clientes_xlsx: Path
    protocolos_json: Path
    auditoria_db: Path
    auditoria_xlsx: Path
    static_dir: Path
    templates_dir: Path
    host: str
    port: int
    correo_modo: str
    chrome_path: str


def _asegurar_archivo_desde_bundle(destino: Path, origen: Path) -> None:
    if not destino.exists() and origen.exists():
        destino.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy2(origen, destino)


def load_config(base_dir: Path | None = None, *, copiar_protocolos: bool = True) -> AppConfig:
    root = (base_dir or get_runtime_base_dir()).resolve()
    bundle = get_bundle_dir()

    datos = root / "datos"
    salida = root / "salida"
    pdf_dir = salida / "Certificados_PDF"
    firmas_dir = datos / "firmas"
    datos.mkdir(parents=True, exist_ok=True)
    pdf_dir.mkdir(parents=True, exist_ok=True)
    firmas_dir.mkdir(parents=True, exist_ok=True)

    _asegurar_archivo_desde_bundle(root / ".env", bundle / ".env.example")
    if copiar_protocolos:
        _asegurar_archivo_desde_bundle(datos / "protocolos.json", bundle / "datos" / "protocolos.json")
    if getattr(sys, "frozen", False):
        _asegurar_archivo_desde_bundle(datos / "clientes.xlsx", bundle / "datos" / "clientes.xlsx")

    load_dotenv(root / ".env", override=False)

    correo_modo = os.getenv("CORREO_MODO", "outlook_borrador").strip().lower()
    if correo_modo not in {"outlook_borrador", "outlook_enviar"}:
        correo_modo = "outlook_borrador"

    return AppConfig(
        base_dir=root,
        bundle_dir=bundle,
        datos_dir=datos,
        salida_dir=salida,
        pdf_dir=pdf_dir,
        firmas_dir=firmas_dir,
        clientes_xlsx=datos / "clientes.xlsx",
        protocolos_json=datos / "protocolos.json",
        auditoria_db=datos / "auditoria.db",
        auditoria_xlsx=salida / "Registro_Auditoria.xlsx",
        static_dir=bundle / "app" / "static",
        templates_dir=bundle / "app" / "templates",
        host=os.getenv("APP_HOST", "127.0.0.1").strip() or "127.0.0.1",
        port=int(os.getenv("APP_PORT", "5055") or "5055"),
        correo_modo=correo_modo,
        chrome_path=os.getenv("CHROME_PATH", "").strip(),
    )
