from __future__ import annotations

import base64
import hashlib
import re
import shutil
import subprocess
import tempfile
from time import monotonic
from pathlib import Path
from typing import Any

from jinja2 import Environment, FileSystemLoader, select_autoescape

from app.config import AppConfig
from app.reglas import formatear_fecha_co

CANDIDATOS_NAVEGADOR = [
    r"C:\Program Files\Google\Chrome\Application\chrome.exe",
    r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe",
    r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
    r"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
]


def _imagen_data_uri(path: Path) -> str:
    if not path.exists():
        return ""
    ext = path.suffix.lower().lstrip(".") or "png"
    mime = "jpeg" if ext in {"jpg", "jpeg"} else ext
    encoded = base64.b64encode(path.read_bytes()).decode("ascii")
    return f"data:image/{mime};base64,{encoded}"


def navegadores_disponibles(chrome_path: str = "") -> list[Path]:
    rutas = [chrome_path, *CANDIDATOS_NAVEGADOR]
    rutas.extend(shutil.which(cmd) or "" for cmd in ("chrome", "msedge", "chromium"))
    disponibles = []
    for ruta in rutas:
        if ruta and Path(ruta).is_file():
            ejecutable = Path(ruta).resolve()
            if ejecutable not in disponibles:
                disponibles.append(ejecutable)
    if not disponibles:
        raise RuntimeError(
            "Para generar el PDF, instala Google Chrome o Microsoft Edge, "
            "o configura CHROME_PATH en el archivo .env."
        )
    return disponibles


def nombre_archivo_seguro(texto: str) -> str:
    limpio = re.sub(r"[^A-Za-z0-9_-]+", "_", (texto or "").strip())
    return limpio.strip("_")[:60] or "SIN_NOMBRE"


def obtener_ruta_sello_defecto(config: AppConfig) -> Path:
    preferido = config.static_dir / "sello-aseguramiento-calidad.png"
    if preferido.exists():
        return preferido
    return config.static_dir / "sello-calidad.png"


def renderizar_html_certificado(
    snapshot: dict[str, Any],
    config: AppConfig,
    incluir_sello: bool = False,
) -> str:
    env = Environment(
        loader=FileSystemLoader(str(config.templates_dir)),
        autoescape=select_autoescape(["html", "xml"]),
    )
    template = env.get_template("certificado_pdf.html")

    logo_uri = _imagen_data_uri(config.static_dir / "Logo1.png")
    firmas_snapshot = snapshot.get("firmas") or {}

    sello_uri = ""
    if incluir_sello:
        sello_custom = firmas_snapshot.get("sello_calidad")
        nombre_sello = str((sello_custom or {}).get("nombre_archivo", ""))
        if re.fullmatch(r"[a-f0-9]{64}\.(?:png|jpg)", nombre_sello):
            sello_uri = _imagen_data_uri(config.firmas_dir / nombre_sello)
        if not sello_uri:
            sello_uri = _imagen_data_uri(obtener_ruta_sello_defecto(config))

    firmas_uri: dict[str, str] = {}
    for rol, firma in firmas_snapshot.items():
        nombre = str(firma.get("nombre_archivo", ""))
        if re.fullmatch(r"[a-f0-9]{64}\.(?:png|jpg)", nombre):
            firmas_uri[rol] = _imagen_data_uri(config.firmas_dir / nombre)

    materiales = snapshot.get("materiales") or [
        {
            "descripcion": "N/A",
            "referencia": "N/A",
            "lote": "N/A",
            "cantidad": "N/A",
            "empaque": "N/A",
            "muestras_retencion": "N/A",
            "muestras_cliente": "N/A",
            "muestras_laboratorio": "N/A",
        }
    ]

    return template.render(
        consecutivo=snapshot["consecutivo"],
        fecha_emision_co=formatear_fecha_co(snapshot["documento"]["fecha_emision"]),
        fecha_esterilizacion_co=formatear_fecha_co(
            snapshot["documento"]["fecha_esterilizacion"]
        ),
        fecha_vencimiento_co=formatear_fecha_co(
            snapshot["documento"]["fecha_vencimiento"]
        ),
        control_formato=snapshot["control_formato"],
        fecha_version_co=formatear_fecha_co(snapshot["control_formato"]["fecha_version"]),
        cliente=snapshot["cliente"],
        metodo=snapshot["ciclo_esterilizacion"]["metodo"],
        ciclo_esterilizacion=snapshot["ciclo_esterilizacion"],
        materiales=materiales,
        informacion_tecnica=snapshot["informacion_tecnica"],
        elaborado_por=snapshot.get("elaborado_por") or {},
        verificado_por=snapshot.get("verificado_por") or {},
        aprobado_por=snapshot.get("aprobado_por") or {},
        logo_data_uri=logo_uri,
        sello_data_uri=sello_uri,
        firmas_data_uri=firmas_uri,
        anulado_motivo=snapshot.get("anulado_motivo", ""),
    )


def generar_pdf_certificado(
    snapshot: dict[str, Any],
    config: AppConfig,
    incluir_sello: bool = False,
) -> tuple[Path, str]:
    """Genera el PDF con Edge/Chrome headless, lo archiva por año/mes y devuelve (ruta, sha256)."""
    navegadores = navegadores_disponibles(config.chrome_path)
    html = renderizar_html_certificado(snapshot, config, incluir_sello=incluir_sello)

    fecha_emision = snapshot["documento"]["fecha_emision"]
    anio = fecha_emision[:4] if len(fecha_emision) >= 4 else "SIN_ANIO"
    mes = fecha_emision[:7] if len(fecha_emision) >= 7 else "SIN_MES"
    carpeta_destino = config.pdf_dir / anio / mes
    carpeta_destino.mkdir(parents=True, exist_ok=True)

    nombre_consecutivo = nombre_archivo_seguro(snapshot["consecutivo"])
    nombre_cliente = nombre_archivo_seguro(snapshot["cliente"].get("razon_social", ""))
    pdf_path = carpeta_destino / f"{nombre_consecutivo}_{nombre_cliente}.pdf"

    with (
        tempfile.TemporaryDirectory(prefix="sterinova_pdf_", dir=carpeta_destino) as tmp_dir,
        tempfile.TemporaryDirectory(prefix="sterinova_chromium_", ignore_cleanup_errors=True) as perfiles,
    ):
        tmp_path = Path(tmp_dir)
        html_file = tmp_path / "certificado.html"
        html_file.write_text(html, encoding="utf-8")
        errores = []
        limite = monotonic() + 60
        for indice, browser in enumerate(navegadores):
            restante = limite - monotonic()
            if restante <= 0:
                errores.append("se agotó el tiempo de impresión")
                break
            pdf_temporal = tmp_path / f"certificado-{indice}.pdf"
            cmd = [
                str(browser),
                "--headless",
                "--disable-gpu",
                "--no-first-run",
                "--no-default-browser-check",
                "--no-pdf-header-footer",
                f"--user-data-dir={Path(perfiles) / f'perfil-{indice}'}",
                f"--print-to-pdf={pdf_temporal}",
                html_file.as_uri(),
            ]
            try:
                result = subprocess.run(
                    cmd, capture_output=True, text=True, errors="replace",
                    timeout=min(restante, 30) if indice < len(navegadores) - 1 else restante,
                    check=False,
                )
            except (OSError, subprocess.TimeoutExpired) as exc:
                errores.append(f"{browser.name}: {exc}")
                continue
            contenido = pdf_temporal.read_bytes() if pdf_temporal.is_file() else b""
            if result.returncode == 0 and contenido.startswith(b"%PDF-"):
                pdf_temporal.replace(pdf_path)
                return pdf_path, hashlib.sha256(contenido).hexdigest()
            detalle = (result.stderr or result.stdout).strip()[-300:] or "sin PDF válido"
            errores.append(f"{browser.name} (código {result.returncode}): {detalle}")
    raise RuntimeError("No se pudo generar el PDF. " + " | ".join(errores))
