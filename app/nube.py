import json
import os
import secrets
from pathlib import Path
from tempfile import TemporaryDirectory
from urllib.parse import urlsplit

from flask import Response, g, jsonify, request
from werkzeug.local import LocalProxy
from app.acceso_cloudflare import configuracion_acceso, validar_acceso

from app.clientes_excel import (
    cargar_catalogo_materiales,
    cargar_clientes,
    guardar_clientes_en_excel,
)
from app.config import load_config
from app.main import create_app
from app.sellos_r2 import configurar_sellos
from app.servicios_nube import configurar_pdf, configurar_smtp
from app.tidb import AuditoriaTiDB, ConexionAuditoria, conectar


def crear_app_nube():
    config = LocalProxy(lambda: g.config_piloto)
    remitente, enviar_smtp = configurar_smtp()
    app = create_app(
        config, modo_web=True, nube=True,
        repositorio=AuditoriaTiDB(config), sellos=configurar_sellos(),
        render_pdf=configurar_pdf(), enviar_smtp=enviar_smtp, remitente=remitente,
    )
    app.config["MAX_CONTENT_LENGTH"] = 4_000_000

    @app.before_request
    def abrir_solicitud():
        g.nonce = secrets.token_urlsafe(24)
        acceso = configuracion_acceso()
        if acceso is not None:
            if not acceso:
                return jsonify(error="El acceso corporativo todavía no está configurado."), 503
            if not validar_acceso(request.headers.get("Cf-Access-Jwt-Assertion"), *acceso):
                return jsonify(error="Abre el sistema desde el dominio corporativo protegido por Cloudflare Access."), 403
        else:
            rechazo = comprobar_acceso_piloto()
            if rechazo is not None:
                return rechazo
        return abrir_datos()

    def comprobar_acceso_piloto():
        usuario = os.getenv("PILOTO_USUARIO", "")
        clave = os.getenv("PILOTO_CLAVE", "")
        if not usuario or len(clave) < 20:
            return jsonify(error="El acceso al piloto todavía no está configurado."), 503
        auth = request.authorization
        if (
            not auth
            or auth.type != "basic"
            or not secrets.compare_digest((auth.username or "").encode(), usuario.encode())
            or not secrets.compare_digest((auth.password or "").encode(), clave.encode())
        ):
            return Response("Acceso al piloto de Sterinova", 401, {
                "WWW-Authenticate": 'Basic realm="Sterinova", charset="UTF-8"',
            })
        return None

    def abrir_datos():
        if request.endpoint in {None, "index", "static"}:
            return None
        escritura = request.method not in {"GET", "HEAD", "OPTIONS"}
        origen = request.headers.get("Origin")
        if escritura and (
            request.headers.get("Sec-Fetch-Site") == "cross-site"
            or (origen and urlsplit(origen).netloc != request.host)
        ):
            return jsonify(error="Origen de solicitud no permitido."), 403

        g.contabilidad_tidb = conectar()
        g.tidb = ConexionAuditoria(g.contabilidad_tidb)
        g.escritura_piloto = escritura
        if escritura:
            g.tidb.execute("SET TRANSACTION ISOLATION LEVEL READ COMMITTED")
            g.tidb.execute("BEGIN PESSIMISTIC")
            bloqueo = g.tidb.execute(
                "SELECT clave FROM app_estado WHERE clave = 'escritura' FOR UPDATE"
            ).fetchone()
            if not bloqueo:
                raise RuntimeError("Falta instalar schema_tidb.sql")

        g.temporal_piloto = TemporaryDirectory(prefix="sterinova-nube-")
        g.config_piloto = load_config(Path(g.temporal_piloto.name), copiar_protocolos=False)
        filas = g.tidb.execute(
            "SELECT clave, contenido FROM app_estado WHERE clave IN ('clientes', 'protocolos')"
        ).fetchall()
        g.estado_piloto = {fila["clave"]: fila["contenido"] for fila in filas}
        if protocolos := g.estado_piloto.get("protocolos"):
            config.protocolos_json.write_text(protocolos, encoding="utf-8")
        clientes = json.loads(g.estado_piloto.get("clientes", "{}"))
        guardar_clientes_en_excel(
            config.clientes_xlsx, clientes.get("items", []), materiales=clientes.get("materiales", [])
        )
        return None

    @app.after_request
    def cerrar_respuesta(respuesta):
        if g.get("escritura_piloto") and 200 <= respuesta.status_code < 300:
            if request.endpoint in {
                "api_subir_clientes_excel", "api_guardar_cliente", "api_actualizar_cliente_excel",
                "api_eliminar_cliente_excel",
            }:
                maestros = {
                    "items": [cliente.to_dict() for cliente in cargar_clientes(config.clientes_xlsx)],
                    "materiales": cargar_catalogo_materiales(config.clientes_xlsx),
                }
                guardar_estado("clientes", json.dumps(maestros, ensure_ascii=False))
            if request.endpoint == "api_guardar_protocolos":
                guardar_estado("protocolos", config.protocolos_json.read_text(encoding="utf-8"))
            g.contabilidad_tidb.commit()
        if respuesta.status_code == 500:
            respuesta.set_data(json.dumps({"ok": False, "error": "Error interno del piloto."}))
            respuesta.mimetype = "application/json"
        respuesta.headers["Cache-Control"] = "private, no-store"
        respuesta.headers["X-Content-Type-Options"] = "nosniff"
        respuesta.headers["Content-Security-Policy"] = (
            f"default-src 'self'; script-src 'self' 'nonce-{g.get('nonce', '')}'; "
            "style-src 'self' 'unsafe-inline'; img-src 'self' data: blob:; "
            "object-src 'none'; base-uri 'none'; form-action 'self'; frame-ancestors 'self'"
        )
        return respuesta

    @app.teardown_request
    def limpiar(_error):
        if conexion := g.pop("contabilidad_tidb", None):
            conexion.close()
        if temporal := g.pop("temporal_piloto", None):
            temporal.cleanup()

    return app


def guardar_estado(clave, contenido):
    if contenido != g.estado_piloto.get(clave):
        g.tidb.execute(
            "INSERT INTO app_estado (clave, contenido) VALUES (?, ?) "
            "ON DUPLICATE KEY UPDATE contenido = VALUES(contenido)",
            (clave, contenido),
        )
