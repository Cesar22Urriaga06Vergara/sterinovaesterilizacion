from __future__ import annotations

from datetime import date, datetime
import hashlib
import io
import json
import os
from pathlib import Path
import re
import shutil
from typing import Any
import unicodedata
import zipfile

from flask import Flask, g, jsonify, render_template, request, send_file

from app.auditoria import AuditoriaRepo
from app.clientes_excel import (
    agrupar_materiales_por_cliente,
    cargar_catalogo_materiales,
    cargar_clientes,
    guardar_clientes_en_excel,
    importar_archivo_clientes_excel,
    validar_correos,
)
from app.config import AppConfig, get_bundle_dir, load_config
from app.correo_service import ResultadoEnvio, despachar_certificado
from app.pdf_service import generar_pdf_certificado, nombre_archivo_seguro, renderizar_html_certificado
from app.servicios_nube import preparar_mensaje
from app.reglas import (
    cargar_protocolos,
    fecha_vencimiento,
    guardar_protocolos,
    preparar_informacion_tecnica,
)
from app.respaldo_nube import LIMITE_ZIP, empaquetar_respaldo, leer_respaldo


def _clave_cliente(valor: str) -> str:
    texto = unicodedata.normalize("NFD", (valor or "").casefold())
    sin_acentos = "".join(
        caracter for caracter in texto if unicodedata.category(caracter) != "Mn"
    )
    return " ".join(sin_acentos.split())


def _clave_nit(valor: str) -> str:
    return "".join(caracter for caracter in (valor or "").casefold() if caracter.isalnum())


def _mismo_cliente(a: dict[str, Any], b: dict[str, Any]) -> bool:
    nit_a = _clave_nit(str(a.get("nit", "")))
    nit_b = _clave_nit(str(b.get("nit", "")))
    if nit_a and nit_b and nit_a == nit_b:
        return True

    nombre_igual = _clave_cliente(str(a.get("razon_social", ""))) == _clave_cliente(
        str(b.get("razon_social", ""))
    )
    return bool(nombre_igual and (not nit_a or not nit_b or nit_a == nit_b))


def _combinar_clientes(
    clientes_excel: list[Any], clientes_locales: list[dict[str, Any]]
) -> list[dict[str, Any]]:
    combinados: list[dict[str, Any]] = []
    for cliente in clientes_excel:
        item = cliente.to_dict()
        item["origen"] = "Excel"
        item["editable"] = False
        combinados.append(item)

    for cliente in clientes_locales:
        existente = next(
            (item for item in combinados if _mismo_cliente(item, cliente)), None
        )
        if existente:
            existente["origen"] = "Excel y módulo"
            existente["local_id"] = cliente.get("id")
            continue
        combinados.append(
            {
                **cliente,
                "local_id": cliente.get("id"),
                "activo": True,
                "origen": "Módulo",
                "editable": True,
            }
        )

    combinados.sort(key=lambda item: _clave_cliente(item["razon_social"]))
    return combinados


def _limpiar_materiales(raw_items: Any) -> list[dict[str, Any]]:
    if not isinstance(raw_items, list):
        return []
    limpios: list[dict[str, Any]] = []
    for item in raw_items:
        if not isinstance(item, dict):
            continue
        desc = str(item.get("descripcion", "")).strip()
        ref = str(item.get("referencia", "")).strip()
        lote = str(item.get("lote", "")).strip()
        cant = str(item.get("cantidad", "")).strip()
        if not any([desc, ref, lote, cant]):
            continue
        limpios.append(
            {
                "descripcion": desc or "N/A",
                "referencia": ref or "N/A",
                "lote": lote or "N/A",
                "cantidad": cant or "N/A",
                "empaque": str(item.get("empaque", "")).strip() or "N/A",
                "muestras_retencion": str(item.get("muestras_retencion", "")).strip() or "N/A",
                "muestras_cliente": str(item.get("muestras_cliente", "")).strip() or "N/A",
                "muestras_laboratorio": str(item.get("muestras_laboratorio", "")).strip() or "N/A",
            }
        )
    return limpios


def _construir_snapshot(
    payload: dict[str, Any],
    protocolos_data: dict[str, Any],
    control_formato: dict[str, Any],
    firmas: dict[str, dict[str, Any]],
    consecutivo: str,
) -> dict[str, Any]:
    cliente_nombre = str(payload.get("cliente_nombre", "")).strip()
    if not cliente_nombre:
        raise ValueError("El nombre del cliente es obligatorio")

    fecha_emision = str(payload.get("fecha_emision", "")).strip() or date.today().isoformat()
    fecha_est = str(payload.get("fecha_esterilizacion", "")).strip()
    if not fecha_est:
        raise ValueError("La fecha de esterilización es obligatoria")

    fecha_venc = str(payload.get("fecha_vencimiento", "")).strip()
    for campo, valor in (
        ("fecha_emision", fecha_emision),
        ("fecha_esterilizacion", fecha_est),
        ("fecha_vencimiento", fecha_venc),
    ):
        if campo == "fecha_vencimiento" and not valor:
            continue
        try:
            if date.fromisoformat(valor).isoformat() != valor:
                raise ValueError
        except ValueError as exc:
            raise ValueError(f"{campo} debe ser una fecha válida (YYYY-MM-DD)") from exc
    vigencia_meses = payload.get("vigencia_meses")
    if "vigencia_meses" in payload:
        fecha_venc = fecha_vencimiento(fecha_est, vigencia_meses)
    elif not fecha_venc:
        raise ValueError("Indica la vigencia en meses o una fecha de vencimiento")
    if fecha_venc < fecha_est:
        raise ValueError("La fecha de vencimiento no puede ser anterior a la fecha de esterilización")
    metodo = str(payload.get("metodo", "ETO")).strip().upper()
    if metodo not in {"ETO", "VAPOR"}:
        raise ValueError("El método debe ser ETO o VAPOR")

    parametros_input = payload.get("parametros") or {}
    if not isinstance(parametros_input, dict):
        raise ValueError("Formato inválido de parámetros técnicos")

    info_tecnica = preparar_informacion_tecnica(metodo, protocolos_data, parametros_input)
    materiales = _limpiar_materiales(payload.get("materiales"))
    if not materiales:
        raise ValueError("Debes ingresar al menos un material en la tabla")

    monitoreo_def = protocolos_data.get("monitoreo_defecto") or {}
    default_bio = str(monitoreo_def.get("control_biologico", "NO SE OBSERVA CRECIMIENTO")).strip()
    default_quim = str(monitoreo_def.get("control_quimico", "CAMBIO DE COLOR")).strip()

    return {
        "schema_version": 3,
        "control_formato": {
            "codigo": control_formato["codigo"],
            "version": control_formato["version"],
            "fecha_version": control_formato["fecha_version"],
        },
        "firmas": {
            rol: {"nombre_archivo": item["nombre_archivo"], "sha256": item["sha256"]}
            for rol, item in firmas.items()
        },
        "consecutivo": consecutivo,
        "documento": {
            "fecha_emision": fecha_emision,
            "fecha_esterilizacion": fecha_est,
            "fecha_vencimiento": fecha_venc,
            "vigencia_meses": vigencia_meses,
        },
        "cliente": {
            "razon_social": cliente_nombre,
            "nit": str(payload.get("cliente_nit", "")).strip(),
        },
        "ciclo_esterilizacion": {
            "metodo": metodo,
            "equipo": str(payload.get("equipo", "")).strip(),
            "ciclo": str(payload.get("ciclo", "")).strip(),
            "control_biologico": str(payload.get("control_biologico", default_bio)).strip(),
            "criterio_biologico": str(payload.get("criterio_biologico", "CUMPLE")).strip() or "CUMPLE",
            "control_quimico": str(payload.get("control_quimico", default_quim)).strip(),
            "criterio_quimico": str(payload.get("criterio_quimico", "CUMPLE")).strip() or "CUMPLE",
        },
        "materiales": materiales,
        "informacion_tecnica": info_tecnica,
        "elaborado_por": {
            "nombre": str(payload.get("elaborado_nombre", "")).strip(),
            "cargo": str(payload.get("elaborado_cargo", "")).strip(),
        },
        "verificado_por": {
            "nombre": str(payload.get("verificado_nombre", "")).strip(),
            "cargo": str(payload.get("verificado_cargo", "")).strip(),
        },
        "aprobado_por": {
            "nombre": str(payload.get("aprobado_nombre", "")).strip(),
            "cargo": str(payload.get("aprobado_cargo", "")).strip(),
        },
    }


def create_app(
    config: AppConfig | None = None,
    *,
    modo_web: bool = False,
    nube: bool = False,
    repositorio: AuditoriaRepo | None = None,
    sellos=None,
    render_pdf=None,
    enviar_smtp=None,
    remitente: str = "",
) -> Flask:
    cfg = config if config is not None else load_config()
    repo = repositorio if repositorio is not None else AuditoriaRepo(cfg.auditoria_db, cfg.auditoria_xlsx)
    recursos = get_bundle_dir() / "app"

    app = Flask(
        __name__,
        template_folder=str(recursos / "templates" if nube else cfg.templates_dir),
        static_folder=str(recursos / "static" if nube else cfg.static_dir),
    )

    @app.get("/")
    def index():
        return render_template(
            "index.html", modo_web=modo_web, nube=nube,
            carga_sello=not nube or sellos is not None, nonce=g.get("nonce", ""),
            pdf_nube=render_pdf is not None, smtp_nube=render_pdf is not None and enviar_smtp is not None,
            respaldo_nube=nube and hasattr(repo, "exportar_respaldo"),
        )

    def renderizar_documento(snapshot, incluir_sello):
        if nube:
            for rol, firma in snapshot.get("firmas", {}).items():
                if rol == "sello_calidad" and not incluir_sello:
                    continue
                identificador = firma.get("nombre_archivo", "")
                if re.fullmatch(r"[a-f0-9]{64}\.(?:png|jpg)", identificador):
                    if sellos is None:
                        raise RuntimeError("El almacenamiento privado de imágenes no está configurado.")
                    (cfg.firmas_dir / identificador).write_bytes(sellos.leer(identificador))
        return renderizar_html_certificado(snapshot, cfg, incluir_sello=incluir_sello)

    def renderizar_registro(item):
        snapshot = json.loads(item["snapshot_json"])
        if item["estado_certificado"] == "ANULADO":
            snapshot["anulado_motivo"] = item["motivo_anulacion"]
        return renderizar_documento(snapshot, bool(snapshot.get("incluir_sello")))

    def descargar_excel(ruta: Path, nombre: str):
        contenido = io.BytesIO(ruta.read_bytes()) if nube else ruta
        if nube and contenido.getbuffer().nbytes > 4_000_000:
            return jsonify({"ok": False, "error": "El Excel excede el límite de descarga en Vercel."}), 413
        return send_file(contenido, as_attachment=True, download_name=nombre)

    @app.get("/api/bootstrap")
    def api_bootstrap():
        clientes = _combinar_clientes(
            cargar_clientes(cfg.clientes_xlsx), repo.listar_clientes_locales()
        )
        catalogo_materiales = agrupar_materiales_por_cliente(
            cargar_catalogo_materiales(cfg.clientes_xlsx)
        )
        protocolos = cargar_protocolos(cfg.protocolos_json)
        consecutivo = repo.sugerir_consecutivo()
        control_actual = repo.obtener_control_formato_actual()
        hoy_iso = date.today().isoformat()
        return jsonify(
            {
                "hoy": hoy_iso,
                "consecutivo_sugerido": consecutivo,
                "correo_modo_defecto": "solo_guardar" if modo_web else cfg.correo_modo,
                "clientes_xlsx": str(cfg.clientes_xlsx),
                "auditoria_xlsx": str(cfg.auditoria_xlsx),
                "pdf_dir": str(cfg.pdf_dir),
                "clientes": clientes,
                "catalogo_materiales": catalogo_materiales,
                "protocolos": protocolos,
                "control_formato": control_actual,
                "kpis": repo.obtener_estadisticas(hoy_iso),
            }
        )

    @app.get("/api/clientes")
    def api_listar_clientes():
        clientes = _combinar_clientes(
            cargar_clientes(cfg.clientes_xlsx), repo.listar_clientes_locales()
        )
        catalogo_materiales = agrupar_materiales_por_cliente(
            cargar_catalogo_materiales(cfg.clientes_xlsx)
        )
        return jsonify(
            {
                "ok": True,
                "items": clientes,
                "total": len(clientes),
                "catalogo_materiales": catalogo_materiales,
            }
        )

    @app.get("/api/clientes/excel")
    def api_descargar_clientes_excel():
        clientes = _combinar_clientes(
            cargar_clientes(cfg.clientes_xlsx), repo.listar_clientes_locales()
        )
        destino = cfg.salida_dir / "clientes.xlsx" if nube else cfg.clientes_xlsx
        guardar_clientes_en_excel(destino, clientes, materiales=cargar_catalogo_materiales(cfg.clientes_xlsx))
        return descargar_excel(destino, "clientes.xlsx")

    @app.post("/api/clientes/excel/guardar-como")
    def api_guardar_como_clientes_excel():
        if modo_web:
            return jsonify({"ok": False, "error": "Descarga el Excel desde el navegador."}), 409
        import tkinter as tk
        from tkinter import filedialog

        clientes = _combinar_clientes(
            cargar_clientes(cfg.clientes_xlsx), repo.listar_clientes_locales()
        )
        guardar_clientes_en_excel(cfg.clientes_xlsx, clientes)
        try:
            root = tk.Tk()
            root.withdraw()
            root.attributes("-topmost", True)
            destino = filedialog.asksaveasfilename(
                parent=root,
                title="Guardar base de datos de clientes en Excel",
                initialfile="Clientes_Sterinova.xlsx",
                defaultextension=".xlsx",
                filetypes=[("Libro de Excel", "*.xlsx")],
            )
            root.destroy()
            if not destino:
                return jsonify({"ok": False, "cancelado": True, "error": "Descarga cancelada"})
            destino_path = Path(destino)
            shutil.copy2(cfg.clientes_xlsx, destino_path)
            return jsonify({"ok": True, "ruta": str(destino_path), "total": len(clientes)})
        except Exception as exc:
            return jsonify({"ok": False, "error": f"No se pudo guardar el archivo: {exc}"}), 500

    @app.get("/api/auditoria/excel")
    def api_descargar_auditoria_excel():
        repo.exportar_excel()
        return descargar_excel(cfg.auditoria_xlsx, "Registro_Auditoria.xlsx")

    @app.post("/api/auditoria/excel/guardar-como")
    def api_guardar_como_auditoria_excel():
        if modo_web:
            return jsonify({"ok": False, "error": "Descarga el Excel desde el navegador."}), 409
        import tkinter as tk
        from tkinter import filedialog

        repo.exportar_excel()
        try:
            root = tk.Tk()
            root.withdraw()
            root.attributes("-topmost", True)
            destino = filedialog.asksaveasfilename(
                parent=root,
                title="Guardar Registro de Auditoría en Excel",
                initialfile="Registro_Auditoria_Sterinova.xlsx",
                defaultextension=".xlsx",
                filetypes=[("Libro de Excel", "*.xlsx")],
            )
            root.destroy()
            if not destino:
                return jsonify({"ok": False, "cancelado": True, "error": "Descarga cancelada"})
            destino_path = Path(destino)
            shutil.copy2(cfg.auditoria_xlsx, destino_path)
            return jsonify({"ok": True, "ruta": str(destino_path)})
        except Exception as exc:
            return jsonify({"ok": False, "error": f"No se pudo guardar el archivo: {exc}"}), 500

    @app.post("/api/clientes/excel")
    def api_subir_clientes_excel():
        if request.content_length and request.content_length > 5 * 1024 * 1024:
            return jsonify({"ok": False, "error": "El archivo Excel no puede superar 5 MB"}), 413
        archivo = request.files.get("archivo")
        if archivo is None or not archivo.filename:
            return jsonify({"ok": False, "error": "Selecciona un archivo Excel (.xlsx)"}), 400
        contenido = archivo.stream.read(5 * 1024 * 1024 + 1)
        if len(contenido) > 5 * 1024 * 1024:
            return jsonify({"ok": False, "error": "El archivo Excel no puede superar 5 MB"}), 413
        try:
            importados = importar_archivo_clientes_excel(
                contenido, cfg.clientes_xlsx, nombre_archivo=archivo.filename or ""
            )
            combinados = _combinar_clientes(importados, repo.listar_clientes_locales())
            catalogo_materiales = agrupar_materiales_por_cliente(
                cargar_catalogo_materiales(cfg.clientes_xlsx)
            )
            return jsonify(
                {
                    "ok": True,
                    "importados": len(importados),
                    "total": len(combinados),
                    "items": combinados,
                    "catalogo_materiales": catalogo_materiales,
                }
            )
        except ValueError as exc:
            return jsonify({"ok": False, "error": str(exc)}), 400

    @app.post("/api/abrir-carpeta")
    def api_abrir_carpeta():
        if modo_web:
            return jsonify({"ok": False, "error": "Consulta los archivos desde el historial web."}), 409
        payload = request.get_json(silent=True) or {}
        destino = str(payload.get("destino", "salida")).strip().lower()
        ruta = cfg.datos_dir if destino == "datos" else cfg.salida_dir
        ruta.mkdir(parents=True, exist_ok=True)
        try:
            if hasattr(os, "startfile"):
                os.startfile(str(ruta))  # type: ignore[attr-defined]
            return jsonify({"ok": True, "ruta": str(ruta)})
        except Exception as exc:
            return jsonify({"ok": False, "error": f"No se pudo abrir la carpeta: {exc}"}), 500

    def escribir_respaldo(destino: Path | io.BytesIO) -> int:
        total_archivos = 0
        with zipfile.ZipFile(destino, "w", compression=zipfile.ZIP_DEFLATED) as zf:
            for carpeta in (cfg.datos_dir, cfg.salida_dir):
                for archivo in carpeta.rglob("*"):
                    if archivo.is_file():
                        zf.write(archivo, archivo.relative_to(cfg.base_dir).as_posix())
                        total_archivos += 1
        return total_archivos

    @app.get("/api/backup/exportar")
    def api_descargar_backup():
        if nube:
            if not hasattr(repo, "exportar_respaldo"):
                return jsonify({"ok": False, "error": "El respaldo requiere el repositorio de TiDB."}), 409
            try:
                respaldo = empaquetar_respaldo(repo.exportar_respaldo(), sellos)
            except ValueError as exc:
                return jsonify({"ok": False, "error": str(exc)}), 400
            return send_file(respaldo, mimetype="application/zip", as_attachment=True,
                             download_name=f"Respaldo_Sterinova_Web_{date.today().isoformat()}.zip")
        repo.exportar_excel()
        respaldo = io.BytesIO()
        escribir_respaldo(respaldo)
        respaldo.seek(0)
        fecha_tag = datetime.now().strftime("%Y%m%d_%H%M")
        return send_file(respaldo, mimetype="application/zip", as_attachment=True,
                         download_name=f"Respaldo_Sterinova_{fecha_tag}.zip")

    @app.post("/api/backup/exportar")
    def api_exportar_backup():
        if modo_web:
            return jsonify({"ok": False, "error": "Descarga el respaldo desde el navegador."}), 409
        import tkinter as tk
        from tkinter import filedialog

        repo.exportar_excel()
        fecha_tag = datetime.now().strftime("%Y%m%d_%H%M")
        try:
            root = tk.Tk()
            root.withdraw()
            root.attributes("-topmost", True)
            destino = filedialog.asksaveasfilename(
                parent=root,
                title="Guardar Copia de Seguridad Completa — Sterinova",
                initialfile=f"Respaldo_Sterinova_{fecha_tag}.zip",
                defaultextension=".zip",
                filetypes=[("Archivo ZIP de Respaldo", "*.zip")],
            )
            root.destroy()
            if not destino:
                return jsonify({"ok": False, "cancelado": True, "error": "Respaldo cancelado"})
            destino_path = Path(destino)
            total_archivos = escribir_respaldo(destino_path)
            return jsonify({"ok": True, "ruta": str(destino_path), "archivos": total_archivos})
        except Exception as exc:
            return jsonify({"ok": False, "error": f"No se pudo crear el respaldo: {exc}"}), 500

    @app.post("/api/backup/restaurar")
    def api_restaurar_backup():
        archivo = request.files.get("archivo")
        if archivo is None or not archivo.filename:
            return jsonify({"ok": False, "error": "Selecciona un archivo de respaldo (.zip)"}), 400
        if nube:
            if not hasattr(repo, "restaurar_respaldo"):
                return jsonify({"ok": False, "error": "La restauración requiere el repositorio de TiDB."}), 409
            contenido = archivo.stream.read(LIMITE_ZIP + 1)
            if len(contenido) > LIMITE_ZIP:
                return jsonify({"ok": False, "error": "El archivo supera el límite del respaldo web."}), 413
            try:
                tablas, imagenes = leer_respaldo(contenido)
                repo.restaurar_respaldo(tablas, imagenes, sellos)
            except ValueError as exc:
                return jsonify({"ok": False, "error": str(exc)}), 400
            return jsonify({"ok": True, "archivos": 1 + len(imagenes)})
        contenido = archivo.stream.read()
        if not contenido or not contenido.startswith(b"PK\x03\x04"):
            return jsonify({"ok": False, "error": "El archivo seleccionado no es un ZIP válido"}), 400
        try:
            with zipfile.ZipFile(io.BytesIO(contenido), "r") as zf:
                miembros = [m for m in zf.infolist() if not m.is_dir()]
                nombres = [m.filename.replace("\\", "/") for m in miembros]
                if not any(n.startswith("datos/") for n in nombres):
                    return jsonify({"ok": False, "error": "El ZIP no contiene una carpeta 'datos/' válida de Sterinova"}), 400
                restaurados = 0
                for miembro in miembros:
                    rel = Path(miembro.filename.replace("\\", "/"))
                    if rel.is_absolute() or ".." in rel.parts:
                        continue
                    if rel.parts[0] not in {"datos", "salida"}:
                        continue
                    destino_archivo = cfg.base_dir / rel
                    destino_archivo.parent.mkdir(parents=True, exist_ok=True)
                    with zf.open(miembro, "r") as src, destino_archivo.open("wb") as dst:
                        shutil.copyfileobj(src, dst)
                    restaurados += 1
            return jsonify({"ok": True, "archivos": restaurados})
        except Exception as exc:
            return jsonify({"ok": False, "error": f"No se pudo restaurar el respaldo: {exc}"}), 400

    @app.get("/api/firmas")
    def api_listar_firmas():
        items = repo.listar_firmas()
        for firma in items.values():
            firma["image_url"] = f"/api/firmas/imagen/{firma['nombre_archivo']}"
        return jsonify(
            {
                "ok": True,
                "items": items,
                "sello_defecto_url": "/static/sello-aseguramiento-calidad.png",
            }
        )

    @app.get("/api/firmas/imagen/<nombre_archivo>")
    def api_ver_firma(nombre_archivo: str):
        if not re.fullmatch(r"[a-f0-9]{64}\.(?:png|jpg)", nombre_archivo):
            return jsonify({"ok": False, "error": "Imagen de firma no válida"}), 404
        if nube:
            activos = {firma["nombre_archivo"] for firma in repo.listar_firmas().values()}
            if sellos is None or nombre_archivo not in activos:
                return jsonify({"ok": False, "error": "Imagen no encontrada"}), 404
            mime = "image/png" if nombre_archivo.endswith(".png") else "image/jpeg"
            return send_file(io.BytesIO(sellos.leer(nombre_archivo)), mimetype=mime)
        ruta = cfg.firmas_dir / nombre_archivo
        if not ruta.is_file():
            return jsonify({"ok": False, "error": "No se encontró la imagen de firma"}), 404
        mime = "image/png" if ruta.suffix == ".png" else "image/jpeg"
        return send_file(ruta, mimetype=mime, max_age=3600, conditional=True)

    @app.post("/api/firmas/<rol>")
    def api_subir_firma(rol: str):
        if nube and sellos is None:
            return jsonify({"ok": False, "error": "La carga de esta imagen no está habilitada."}), 409
        roles = {"elaborado_por", "verificado_por", "aprobado_por", "sello_calidad"}
        if rol not in roles:
            return jsonify({"ok": False, "error": "Rol de firma o sello no válido"}), 404
        if request.content_length and request.content_length > 2 * 1024 * 1024 + 128 * 1024:
            return jsonify({"ok": False, "error": "La imagen no puede superar 2 MB"}), 413
        archivo = request.files.get("archivo")
        if archivo is None or not archivo.filename:
            return jsonify({"ok": False, "error": "Selecciona una imagen PNG o JPG"}), 400
        contenido = archivo.stream.read(2 * 1024 * 1024 + 1)
        if len(contenido) > 2 * 1024 * 1024:
            return jsonify({"ok": False, "error": "La imagen no puede superar 2 MB"}), 413
        if contenido.startswith(b"\x89PNG\r\n\x1a\n"):
            extension = "png"
        elif contenido.startswith(b"\xff\xd8\xff"):
            extension = "jpg"
        else:
            return jsonify({"ok": False, "error": "El archivo debe ser una imagen PNG o JPG válida"}), 400
        digest = hashlib.sha256(contenido).hexdigest()
        nombre_archivo = f"{digest}.{extension}"
        cfg.firmas_dir.mkdir(parents=True, exist_ok=True)
        ruta = cfg.firmas_dir / nombre_archivo
        if nube:
            sellos.guardar(nombre_archivo, contenido)
        elif not ruta.exists():
            ruta.write_bytes(contenido)
        metadata = repo.guardar_firma(rol, nombre_archivo, digest)
        metadata["image_url"] = f"/api/firmas/imagen/{nombre_archivo}"
        return jsonify({"ok": True, "firma": metadata})

    @app.delete("/api/firmas/<rol>")
    def api_eliminar_firma(rol: str):
        if nube and sellos is None:
            return jsonify({"ok": False, "error": "La edición de esta imagen no está habilitada."}), 409
        roles = {"elaborado_por", "verificado_por", "aprobado_por", "sello_calidad"}
        if rol not in roles:
            return jsonify({"ok": False, "error": "Rol no válido"}), 404
        repo.eliminar_firma(rol)
        return jsonify({"ok": True})

    @app.get("/api/control-formato")
    def api_obtener_control_formato():
        return jsonify({
            "ok": True,
            "actual": repo.obtener_control_formato_actual(),
            "historial": repo.listar_revisiones_formato(),
            "consecutivo_sugerido": repo.sugerir_consecutivo(),
        })

    @app.put("/api/control-formato/consecutivo")
    def api_configurar_consecutivo():
        payload = request.get_json(silent=True)
        entrada = payload.get("numero") if isinstance(payload, dict) else None
        valor = str(entrada).strip() if type(entrada) in (str, int) else ""
        if len(valor) > 48 or not re.fullmatch(r"[A-Za-z0-9]+(?:[-_][A-Za-z0-9]+)*", valor):
            return jsonify({
                "ok": False,
                "error": "Ingresa hasta 48 caracteres: letras A-Z, números y separadores - o _ entre ellos.",
            }), 400
        try:
            siguiente = repo.configurar_proximo_consecutivo(valor)
        except ValueError as exc:
            return jsonify({"ok": False, "error": str(exc)}), 409
        return jsonify({"ok": True, "consecutivo_sugerido": siguiente})

    @app.post("/api/control-formato")
    def api_guardar_control_formato():
        payload = request.get_json(silent=True)
        if not isinstance(payload, dict):
            return jsonify({"ok": False, "error": "Datos de control documental inválidos"}), 400
        codigo = str(payload.get("codigo", "")).strip()
        version = str(payload.get("version", "")).strip()
        fecha_version = str(payload.get("fecha_version", "")).strip()
        if not codigo or not version or not fecha_version:
            return jsonify({"ok": False, "error": "Código, versión y fecha son obligatorios"}), 400
        if len(codigo) > 40 or len(version) > 20:
            return jsonify({"ok": False, "error": "Revisa la longitud del código o la versión"}), 400
        try:
            if date.fromisoformat(fecha_version).isoformat() != fecha_version:
                raise ValueError
        except ValueError:
            return jsonify({"ok": False, "error": "La fecha debe tener formato válido AAAA-MM-DD"}), 400
        actual, cambio = repo.crear_revision_formato(codigo, version, fecha_version)
        return jsonify({"ok": True, "actual": actual, "historial": repo.listar_revisiones_formato(), "nueva_revision": cambio}), (201 if cambio else 200)

    @app.get("/api/protocolos")
    def api_obtener_protocolos():
        return jsonify({"ok": True, "protocolos": cargar_protocolos(cfg.protocolos_json)})

    @app.post("/api/protocolos")
    def api_guardar_protocolos():
        payload = request.get_json(silent=True)
        if not isinstance(payload, dict):
            return jsonify({"ok": False, "error": "Datos de protocolo inválidos"}), 400
        try:
            actualizado = guardar_protocolos(cfg.protocolos_json, payload)
            return jsonify({"ok": True, "protocolos": actualizado})
        except ValueError as exc:
            return jsonify({"ok": False, "error": str(exc)}), 400

    @app.post("/api/clientes")
    @app.put("/api/clientes/<int:cliente_id>")
    def api_guardar_cliente(cliente_id: int | None = None):
        payload = request.get_json(silent=True)
        if not isinstance(payload, dict):
            return jsonify({"ok": False, "error": "Datos de cliente inválidos"}), 400

        cliente = {
            "razon_social": str(payload.get("razon_social") or "").strip(),
            "nit": str(payload.get("nit") or "").strip(),
            "correo_principal": str(payload.get("correo_principal") or "").strip(),
            "correos_cc": str(payload.get("correos_cc") or "").strip(),
        }
        if not cliente["razon_social"]:
            return jsonify({"ok": False, "error": "La razón social es obligatoria"}), 400
        if len(cliente["razon_social"]) > 180 or len(cliente["nit"]) > 40:
            return jsonify({"ok": False, "error": "Revisa la longitud del nombre o del NIT"}), 400

        try:
            validar_correos(cliente["correo_principal"])
            validar_correos(cliente["correos_cc"])
        except ValueError as exc:
            return jsonify({"ok": False, "error": str(exc)}), 400

        clientes_excel = cargar_clientes(cfg.clientes_xlsx)
        try:
            with repo.transaccion_escritura() as conn:
                locales = repo.listar_clientes_locales()
                if cliente_id is not None and not any(item["id"] == cliente_id for item in locales):
                    return jsonify({"ok": False, "error": "Cliente local no encontrado"}), 404

                existentes = [item.to_dict() for item in clientes_excel]
                existentes.extend(item for item in locales if item["id"] != cliente_id)
                if any(_mismo_cliente(item, cliente) for item in existentes):
                    return jsonify({"ok": False, "error": "Ya existe un cliente con ese nombre o NIT"}), 409

                if cliente_id is None:
                    nuevo_id = repo.crear_cliente_local(conn, **cliente)
                    if isinstance(payload.get("materiales"), list):
                        mats_actuales = cargar_catalogo_materiales(cfg.clientes_xlsx)
                        clave_n = _clave_cliente(cliente["razon_social"])
                        mats_filtrados = [m for m in mats_actuales if _clave_cliente(m.get("cliente", "")) != clave_n]
                        for m in payload["materiales"]:
                            if isinstance(m, dict) and str(m.get("descripcion", "")).strip():
                                mats_filtrados.append({
                                    "cliente": cliente["razon_social"],
                                    "descripcion": str(m.get("descripcion", "")).strip(),
                                    "referencia": str(m.get("referencia", "")).strip(),
                                    "empaque": str(m.get("empaque", "")).strip(),
                                })
                        lista_excel = [item.to_dict() for item in clientes_excel]
                        if not any(_clave_cliente(c["razon_social"]) == clave_n for c in lista_excel):
                            lista_excel.append({**cliente, "activo": True})
                        guardar_clientes_en_excel(cfg.clientes_xlsx, lista_excel, materiales=mats_filtrados)
                    return jsonify({"ok": True, "id": nuevo_id, "cliente": cliente}), 201
                repo.actualizar_cliente_local(conn, cliente_id, **cliente)
                if isinstance(payload.get("materiales"), list):
                    mats_actuales = cargar_catalogo_materiales(cfg.clientes_xlsx)
                    clave_n = _clave_cliente(cliente["razon_social"])
                    mats_filtrados = [m for m in mats_actuales if _clave_cliente(m.get("cliente", "")) != clave_n]
                    for m in payload["materiales"]:
                        if isinstance(m, dict) and str(m.get("descripcion", "")).strip():
                            mats_filtrados.append({
                                "cliente": cliente["razon_social"],
                                "descripcion": str(m.get("descripcion", "")).strip(),
                                "referencia": str(m.get("referencia", "")).strip(),
                                "empaque": str(m.get("empaque", "")).strip(),
                            })
                    lista_excel = [item.to_dict() for item in clientes_excel]
                    if not any(_clave_cliente(c["razon_social"]) == clave_n for c in lista_excel):
                        lista_excel.append({**cliente, "activo": True})
                    guardar_clientes_en_excel(cfg.clientes_xlsx, lista_excel, materiales=mats_filtrados)
        except ValueError as exc:
            return jsonify({"ok": False, "error": str(exc)}), 409

        return jsonify({"ok": True, "cliente": cliente})

    @app.post("/api/clientes/excel/actualizar")
    def api_actualizar_cliente_excel():
        payload = request.get_json(silent=True)
        if not isinstance(payload, dict):
            return jsonify({"ok": False, "error": "Datos de cliente inválidos"}), 400
        orig_nombre = str(payload.get("original_razon_social") or "").strip()
        orig_nit = str(payload.get("original_nit") or "").strip()
        nuevo = {
            "razon_social": str(payload.get("razon_social") or "").strip(),
            "nit": str(payload.get("nit") or "").strip(),
            "correo_principal": str(payload.get("correo_principal") or "").strip(),
            "correos_cc": str(payload.get("correos_cc") or "").strip(),
            "activo": True,
        }
        if not nuevo["razon_social"]:
            return jsonify({"ok": False, "error": "La razón social es obligatoria"}), 400
        try:
            validar_correos(nuevo["correo_principal"])
            validar_correos(nuevo["correos_cc"])
        except ValueError as exc:
            return jsonify({"ok": False, "error": str(exc)}), 400

        clientes_excel = [c.to_dict() for c in cargar_clientes(cfg.clientes_xlsx)]
        ref_orig = {"razon_social": orig_nombre, "nit": orig_nit}
        encontrado = False
        for i, item in enumerate(clientes_excel):
            if _mismo_cliente(item, ref_orig):
                clientes_excel[i] = nuevo
                encontrado = True
                break
        if not encontrado:
            return jsonify({"ok": False, "error": "Cliente no encontrado en clientes.xlsx"}), 404

        mats_param = None
        if isinstance(payload.get("materiales"), list):
            mats_actuales = cargar_catalogo_materiales(cfg.clientes_xlsx)
            clave_orig = _clave_cliente(orig_nombre)
            clave_nuevo = _clave_cliente(nuevo["razon_social"])
            mats_param = [
                m for m in mats_actuales
                if _clave_cliente(m.get("cliente", "")) not in {clave_orig, clave_nuevo}
            ]
            for m in payload["materiales"]:
                if isinstance(m, dict) and str(m.get("descripcion", "")).strip():
                    mats_param.append({
                        "cliente": nuevo["razon_social"],
                        "descripcion": str(m.get("descripcion", "")).strip(),
                        "referencia": str(m.get("referencia", "")).strip(),
                        "empaque": str(m.get("empaque", "")).strip(),
                    })
        guardar_clientes_en_excel(cfg.clientes_xlsx, clientes_excel, materiales=mats_param)
        return jsonify({"ok": True, "cliente": nuevo})

    @app.post("/api/clientes/excel/eliminar")
    def api_eliminar_cliente_excel():
        payload = request.get_json(silent=True) or {}
        ref_orig = {
            "razon_social": str(payload.get("razon_social") or "").strip(),
            "nit": str(payload.get("nit") or "").strip(),
        }
        clientes_excel = [c.to_dict() for c in cargar_clientes(cfg.clientes_xlsx)]
        filtrados = [item for item in clientes_excel if not _mismo_cliente(item, ref_orig)]
        if len(filtrados) == len(clientes_excel):
            return jsonify({"ok": False, "error": "Cliente no encontrado en clientes.xlsx"}), 404
        guardar_clientes_en_excel(cfg.clientes_xlsx, filtrados)
        return jsonify({"ok": True})

    @app.delete("/api/clientes/<int:cliente_id>")
    def api_eliminar_cliente(cliente_id: int):
        eliminado = repo.eliminar_cliente_local(cliente_id)
        if not eliminado:
            return jsonify({"ok": False, "error": "Cliente local no encontrado"}), 404
        return jsonify({"ok": True})

    @app.post("/api/preview")
    def api_preview():
        payload = request.get_json(silent=True) or {}
        try:
            protocolos = cargar_protocolos(cfg.protocolos_json)
            snapshot = _construir_snapshot(
                payload, protocolos, repo.obtener_control_formato_actual(), repo.listar_firmas(),
                repo.sugerir_consecutivo(),
            )
            incluir_sello = bool(payload.get("incluir_sello", False))
            html = renderizar_documento(snapshot, incluir_sello)
            return jsonify({"ok": True, "html": html})
        except Exception as exc:
            return jsonify({"ok": False, "error": str(exc)}), 400

    @app.get("/api/certificados")
    def api_listar_certificados():
        texto = str(request.args.get("q", "")).strip()[:100]
        metodo = str(request.args.get("metodo", "")).strip().upper()
        estado = str(request.args.get("estado", "")).strip().upper()
        desde = str(request.args.get("desde", "")).strip()
        hasta = str(request.args.get("hasta", "")).strip()
        try:
            pagina = min(1_000_000, max(1, int(request.args.get("page", "1"))))
        except (TypeError, ValueError):
            pagina = 1

        tamano_pagina = 50
        items, total = repo.buscar_historial(
            texto=texto,
            metodo=metodo,
            estado=estado,
            desde=desde,
            hasta=hasta,
            limite=tamano_pagina,
            desplazamiento=(pagina - 1) * tamano_pagina,
        )
        paginas = max(1, (total + tamano_pagina - 1) // tamano_pagina)
        if pagina > paginas:
            pagina = paginas
            items, total = repo.buscar_historial(
                texto=texto,
                metodo=metodo,
                estado=estado,
                desde=desde,
                hasta=hasta,
                limite=tamano_pagina,
                desplazamiento=(pagina - 1) * tamano_pagina,
            )

        return jsonify(
            {
                "ok": True,
                "items": items,
                "total": total,
                "page": pagina,
                "page_size": tamano_pagina,
                "pages": paginas,
            }
        )

    @app.get("/api/certificados/<int:cert_id>")
    def api_obtener_certificado(cert_id: int):
        item = repo.obtener(cert_id)
        if not item:
            return jsonify({"ok": False, "error": "Certificado no encontrado"}), 404
        try:
            snapshot = json.loads(item.get("snapshot_json") or "{}")
        except Exception:
            snapshot = {}
        return jsonify({"ok": True, "item": item, "snapshot": snapshot})

    @app.post("/api/certificados")
    def api_emitir_certificado():
        payload = request.get_json(silent=True) or {}
        try:
            protocolos = cargar_protocolos(cfg.protocolos_json)
            modo_defecto = "solo_guardar" if modo_web else cfg.correo_modo
            modo_correo = str(payload.get("modo_correo", modo_defecto)).strip().lower()
            if modo_web and modo_correo != "solo_guardar":
                raise ValueError("El envío de correo está desactivado en el piloto web.")
            if modo_correo not in {"outlook_borrador", "outlook_enviar", "solo_guardar"}:
                raise ValueError("El modo de correo no está disponible")
            correo_destino = str(payload.get("correo_destino", "")).strip()
            correo_cc = str(payload.get("correo_cc", "")).strip()

            if modo_correo != "solo_guardar":
                if not validar_correos(correo_destino):
                    raise ValueError("Debes ingresar un correo electrónico válido del cliente para enviar.")
                validar_correos(correo_cc)

            incluir_sello = bool(payload.get("incluir_sello", False))
            with repo.transaccion_escritura(timeout=65) as conn:
                consecutivo = repo.siguiente_consecutivo(conn)
                snapshot = _construir_snapshot(
                    payload, protocolos, repo.obtener_control_formato_actual(),
                    repo.listar_firmas(), consecutivo,
                )
                if nube:
                    snapshot["incluir_sello"] = incluir_sello
                    texto = json.dumps(snapshot, ensure_ascii=False, sort_keys=True)
                    sha256 = hashlib.sha256(texto.encode("utf-8")).hexdigest()
                    pdf_path = ""
                else:
                    pdf_path, sha256 = generar_pdf_certificado(snapshot, cfg, incluir_sello=incluir_sello)

                cert_id = repo.registrar_certificado(
                    conn,
                    consecutivo=consecutivo,
                    fecha_emision=snapshot["documento"]["fecha_emision"],
                    cliente_nombre=snapshot["cliente"]["razon_social"],
                    cliente_nit=snapshot["cliente"]["nit"],
                    correo_destino=correo_destino,
                    correo_cc=correo_cc,
                    metodo=snapshot["ciclo_esterilizacion"]["metodo"],
                    equipo=snapshot["ciclo_esterilizacion"]["equipo"],
                    ciclo=snapshot["ciclo_esterilizacion"]["ciclo"],
                    fecha_esterilizacion=snapshot["documento"]["fecha_esterilizacion"],
                    fecha_vencimiento=snapshot["documento"]["fecha_vencimiento"],
                    pdf_path=pdf_path,
                    sha256_pdf=sha256,
                    snapshot=snapshot,
                )
            if not nube:
                repo.exportar_excel()

            correo_cfg = protocolos.get("correo_config") or {}
            resultado_correo = ResultadoEnvio("SOLO_GUARDADO", "Documento registrado sin envío de correo.") if nube else despachar_certificado(
                config=cfg,
                modo=modo_correo,
                correo_destino=correo_destino,
                correo_cc=correo_cc,
                consecutivo=consecutivo,
                cliente_nombre=snapshot["cliente"]["razon_social"],
                metodo=snapshot["ciclo_esterilizacion"]["metodo"],
                ciclo=snapshot["ciclo_esterilizacion"]["ciclo"],
                pdf_path=pdf_path,
                cuenta_remitente=str(correo_cfg.get("cuenta_remitente", "")).strip(),
                cc_institucional=str(correo_cfg.get("cc_institucional", "")).strip(),
            )

            repo.actualizar_estado_correo(
                cert_id,
                estado_correo=resultado_correo.estado,
                detalle=resultado_correo.detalle,
            )

            siguiente = repo.sugerir_consecutivo()
            return jsonify(
                {
                    "ok": True,
                    "id": cert_id,
                    "consecutivo": consecutivo,
                    "siguiente_consecutivo": siguiente,
                    "pdf_path": str(pdf_path),
                    "documento_url": f"/api/certificados/{cert_id}/documento" if nube else f"/api/certificados/{cert_id}/pdf",
                    "sha256_pdf": sha256,
                    "estado_correo": resultado_correo.estado,
                    "detalle_correo": resultado_correo.detalle,
                    "kpis": repo.obtener_estadisticas(date.today().isoformat()),
                }
            )
        except ValueError as exc:
            return jsonify({"ok": False, "error": str(exc)}), 400
        except Exception as exc:
            if nube:
                app.logger.exception("Falló el registro del certificado")
                return jsonify({"ok": False, "error": "No se pudo registrar el certificado."}), 500
            return jsonify({"ok": False, "error": f"Error interno: {exc}"}), 500

    @app.get("/api/certificados/<int:cert_id>/documento")
    def api_ver_documento(cert_id: int):
        item = repo.obtener(cert_id) if nube else None
        if not item:
            return jsonify({"ok": False, "error": "Documento no encontrado"}), 404
        return renderizar_registro(item)

    @app.get("/api/certificados/<int:cert_id>/pdf")
    def api_descargar_pdf(cert_id: int):
        if nube and render_pdf is None:
            return jsonify({"ok": False, "error": "Abre el documento para imprimirlo desde el navegador."}), 404
        item = repo.obtener(cert_id)
        if not item:
            return jsonify({"ok": False, "error": "Certificado no encontrado"}), 404
        if nube:
            nombre = nombre_archivo_seguro(item["consecutivo"]) + ".pdf"
            return send_file(io.BytesIO(render_pdf(renderizar_registro(item))), mimetype="application/pdf",
                             as_attachment=True, download_name=nombre)
        pdf_path = Path(item["pdf_path"])
        if modo_web and not pdf_path.resolve().is_relative_to(cfg.pdf_dir.resolve()):
            return jsonify({"ok": False, "error": "El PDF no pertenece al archivo del piloto."}), 404
        if not pdf_path.exists():
            return jsonify({"ok": False, "error": "El archivo PDF no se encontró en el disco"}), 404
        return send_file(pdf_path, mimetype="application/pdf", as_attachment=False)

    @app.post("/api/certificados/<int:cert_id>/reenviar")
    def api_reenviar(cert_id: int):
        if modo_web and not nube:
            return jsonify({"ok": False, "error": "El envío de correo está desactivado en el piloto web."}), 409
        item = repo.obtener(cert_id)
        if not item:
            return jsonify({"ok": False, "error": "Certificado no encontrado"}), 404
        if item["estado_certificado"] == "ANULADO":
            return jsonify({"ok": False, "error": "No se puede enviar un certificado anulado"}), 400

        payload = request.get_json(silent=True) or {}
        correo_destino = str(payload.get("correo_destino") or item["correo_destino"]).strip()
        correo_cc = str(payload.get("correo_cc") if "correo_cc" in payload else item["correo_cc"]).strip()
        modo = str(payload.get("modo_correo") or cfg.correo_modo).strip().lower()
        if nube:
            if render_pdf is None or modo not in {"eml", "smtp"} or (modo == "smtp" and enviar_smtp is None):
                return jsonify({"ok": False, "error": "Esta opción de correo todavía no está configurada."}), 409
            try:
                correo_cfg = cargar_protocolos(cfg.protocolos_json).get("correo_config") or {}
                copias = validar_correos(correo_cc) + validar_correos(str(correo_cfg.get("cc_institucional", "")))
                correo_cc = "; ".join(dict.fromkeys(copias))
                nombre = nombre_archivo_seguro(item["consecutivo"])
                mensaje = preparar_mensaje(item, correo_destino, correo_cc, remitente,
                                           render_pdf(renderizar_registro(item)), nombre + ".pdf")
                if modo == "eml":
                    mensaje["X-Unsent"] = "1"
                    if item["estado_correo"] not in {"ENVIADO", "ENVIO_PARCIAL"}:
                        repo.actualizar_estado_correo(cert_id, estado_correo="BORRADOR_WEB",
                                                     detalle="Borrador preparado para descargar.",
                                                     correo_destino=correo_destino, correo_cc=correo_cc)
                    return send_file(io.BytesIO(mensaje.as_bytes()), mimetype="message/rfc822",
                                     as_attachment=True, download_name=nombre + ".eml")
                rechazados = enviar_smtp(mensaje)
                estado = "ENVIO_PARCIAL" if rechazados else "ENVIADO"
                detalle = (
                    "El servidor SMTP rechazó parte de los destinatarios. Revisa la lista antes de reenviar."
                    if rechazados else "El servidor SMTP aceptó el mensaje."
                )
            except ValueError as exc:
                return jsonify({"ok": False, "error": str(exc)}), 400
            except Exception:
                app.logger.warning("No se pudo confirmar el despacho del certificado %s", cert_id)
                estado, detalle = "ERROR", "No se pudo confirmar el despacho. Revisa el buzón antes de reintentar."
            if modo == "eml":
                return jsonify({"ok": False, "error": detalle}), 502
            repo.actualizar_estado_correo(cert_id, estado_correo=estado, detalle=detalle,
                                         correo_destino=correo_destino, correo_cc=correo_cc)
            return jsonify({"ok": estado == "ENVIADO", "estado_correo": estado, "detalle_correo": detalle})
        if modo not in {"outlook_borrador", "outlook_enviar"}:
            return jsonify({"ok": False, "error": "El modo de correo no está disponible"}), 400

        try:
            protocolos_actual = cargar_protocolos(cfg.protocolos_json)
            correo_cfg = protocolos_actual.get("correo_config") or {}
            resultado = despachar_certificado(
                config=cfg,
                modo=modo,
                correo_destino=correo_destino,
                correo_cc=correo_cc,
                consecutivo=item["consecutivo"],
                cliente_nombre=item["cliente_nombre"],
                metodo=item["metodo"],
                ciclo=item["ciclo"],
                pdf_path=Path(item["pdf_path"]),
                cuenta_remitente=str(correo_cfg.get("cuenta_remitente", "")).strip(),
                cc_institucional=str(correo_cfg.get("cc_institucional", "")).strip(),
            )
            repo.actualizar_estado_correo(
                cert_id,
                estado_correo=resultado.estado,
                detalle=resultado.detalle,
                correo_destino=correo_destino,
                correo_cc=correo_cc,
            )
            return jsonify(
                {
                    "ok": resultado.estado != "ERROR",
                    "estado_correo": resultado.estado,
                    "detalle_correo": resultado.detalle,
                }
            )
        except Exception as exc:
            return jsonify({"ok": False, "error": str(exc)}), 400

    @app.post("/api/certificados/<int:cert_id>/anular")
    def api_anular(cert_id: int):
        item = repo.obtener(cert_id)
        if not item:
            return jsonify({"ok": False, "error": "Certificado no encontrado"}), 404
        payload = request.get_json(silent=True) or {}
        motivo = str(payload.get("motivo", "")).strip()
        try:
            repo.anular(cert_id, motivo)
            if modo_web:
                return jsonify({"ok": True})
            try:
                snapshot = json.loads(item.get("snapshot_json") or "{}")
                if snapshot:
                    snapshot["anulado_motivo"] = motivo
                    generar_pdf_certificado(snapshot, cfg, incluir_sello=False)
            except Exception:
                # Si el navegador headless no está disponible en ese instante,
                # la anulación en SQLite y Excel de auditoría ya quedó registrada.
                pass
            return jsonify({"ok": True})
        except ValueError as exc:
            return jsonify({"ok": False, "error": str(exc)}), 400

    return app


if __name__ == "__main__":
    configuration = load_config()
    flask_app = create_app(configuration)
    print(f"Sterinova Certificados Local corriendo en http://{configuration.host}:{configuration.port}")
    flask_app.run(host=configuration.host, port=configuration.port, debug=False)
