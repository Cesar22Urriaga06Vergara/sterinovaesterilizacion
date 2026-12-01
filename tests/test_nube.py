import tempfile
import unittest
from base64 import b64decode, b64encode
from hashlib import sha256
from io import BytesIO
from pathlib import Path
from unittest.mock import MagicMock, patch

from app.config import load_config
from app.main import create_app


class TestDocumentoNube(unittest.TestCase):
    def test_acceso_corporativo_valida_firma_y_audiencia_sin_prompt_basico(self):
        import time
        import jwt
        from cryptography.hazmat.primitives.asymmetric import rsa
        from app.nube import crear_app_nube

        privada = rsa.generate_private_key(public_exponent=65537, key_size=2048)
        dominio = "pruebas.cloudflareaccess.com"
        claims = {"iss": f"https://{dominio}", "aud": "aud-test", "sub": "usuario",
                  "email": "usuario@example.com", "exp": int(time.time()) + 120}
        token = jwt.encode(claims, privada, algorithm="RS256", headers={"kid": "prueba"})
        otro = jwt.encode({**claims, "aud": "otra-app"}, privada, algorithm="RS256", headers={"kid": "prueba"})
        variables = {"CF_ACCESS_TEAM_URL": f"https://{dominio}", "CF_ACCESS_AUD": "aud-test"}
        cliente_claves = MagicMock()
        cliente_claves.get_signing_key_from_jwt.return_value.key = privada.public_key()
        with patch.dict("os.environ", variables), patch("app.acceso_cloudflare.claves_equipo", return_value=cliente_claves):
            client = crear_app_nube().test_client()
            anonimo = client.get("/")
            self.assertEqual(anonimo.status_code, 403)
            self.assertNotIn("WWW-Authenticate", anonimo.headers)
            self.assertEqual(client.get("/", headers={"Cf-Access-Jwt-Assertion": otro}).status_code, 403)
            self.assertEqual(client.get("/", headers={"Cf-Access-Jwt-Assertion": token}).status_code, 200)

    def test_respaldo_en_linea_conserva_texto_e_imagenes_por_id(self):
        from app.respaldo_nube import TABLAS, empaquetar_respaldo, leer_respaldo

        imagen = b"imagen ficticia"
        id_ = sha256(imagen).hexdigest() + ".png"
        datos = {tabla: [] for tabla in TABLAS}
        datos["firmas_config"] = [{"nombre_archivo": id_}]
        sellos = MagicMock()
        sellos.leer.return_value = imagen
        respaldo = empaquetar_respaldo(datos, sellos)
        tablas, imagenes = leer_respaldo(respaldo.getvalue())
        self.assertEqual(tablas, datos)
        self.assertEqual(imagenes, {id_: imagen})
        sellos.leer.return_value = b"corrompido"
        with self.assertRaisesRegex(ValueError, "no coincide"):
            leer_respaldo(empaquetar_respaldo(datos, sellos).getvalue())

    def test_descarga_borrador_y_envio_con_pdf_renderizado(self):
        import email
        from email.policy import default

        carpeta = self.enterContext(tempfile.TemporaryDirectory())
        config = load_config(Path(carpeta), copiar_protocolos=False)
        render = MagicMock(return_value=b"%PDF-ficticio")
        smtp = MagicMock(return_value={})
        client = create_app(config, modo_web=True, nube=True, render_pdf=render,
                            enviar_smtp=smtp, remitente="remitente@example.com").test_client()
        emision = client.post("/api/certificados", json={
            "cliente_nombre": "Prueba", "fecha_esterilizacion": "2026-11-26",
            "vigencia_meses": 6, "correo_destino": "destinatario@example.com",
            "materiales": [{"descripcion": "Material ficticio"}],
        })
        self.assertEqual(emision.status_code, 200)
        api = f"/api/certificados/{emision.json['id']}"
        borrador = client.post(api + "/reenviar", json={"modo_correo": "eml"})
        self.assertEqual(borrador.status_code, 200)
        mensaje = email.message_from_bytes(borrador.data, policy=default)
        self.assertEqual(mensaje["To"], "destinatario@example.com")
        self.assertEqual(next(mensaje.iter_attachments()).get_payload(decode=True), b"%PDF-ficticio")
        smtp.assert_not_called()
        envio = client.post(api + "/reenviar", json={"modo_correo": "smtp"})
        self.assertEqual(envio.json["estado_correo"], "ENVIADO")
        smtp.assert_called_once()
        self.assertFalse(list(config.pdf_dir.rglob("*.pdf")))

    def test_sello_con_identificador_y_version_historica(self):
        carpeta = self.enterContext(tempfile.TemporaryDirectory())
        config = load_config(Path(carpeta), copiar_protocolos=False)
        sellos = MagicMock()
        objetos = {}
        sellos.guardar.side_effect = objetos.__setitem__
        sellos.leer.side_effect = objetos.__getitem__
        client = create_app(config, modo_web=True, nube=True, sellos=sellos).test_client()
        imagen = b64decode("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+/aX8AAAAASUVORK5CYII=")

        primero = client.post("/api/firmas/sello_calidad", data={"archivo": (BytesIO(imagen), "sello.png")})
        identificador = sha256(imagen).hexdigest() + ".png"
        self.assertEqual(primero.json["firma"]["nombre_archivo"], identificador)
        emision = client.post("/api/certificados", json={
            "cliente_nombre": "Cliente ficticio", "fecha_esterilizacion": "2026-11-26",
            "vigencia_meses": 6, "incluir_sello": True,
            "materiales": [{"descripcion": "Material ficticio"}],
        })
        self.assertEqual(emision.status_code, 200, emision.data)
        client.delete("/api/firmas/sello_calidad")
        documento = client.get(emision.json["documento_url"])
        self.assertEqual(documento.status_code, 200)
        sellos.leer.assert_called_once_with(identificador)
        self.assertIn(b64encode(imagen), documento.data)

    def test_emite_texto_y_renderiza_al_abrir(self):
        carpeta = self.enterContext(tempfile.TemporaryDirectory())
        config = load_config(Path(carpeta), copiar_protocolos=False)
        client = create_app(config, modo_web=True, nube=True).test_client()
        with patch("app.main.generar_pdf_certificado") as generar:
            emision = client.post("/api/certificados", json={
                "cliente_nombre": "Cliente ficticio",
                "fecha_esterilizacion": "2026-11-26",
                "vigencia_meses": 6,
                "materiales": [{"descripcion": "Material ficticio"}],
            })
            self.assertEqual(emision.status_code, 200)
            generar.assert_not_called()
        datos = emision.get_json()
        self.assertEqual(datos["pdf_path"], "")
        self.assertEqual(client.get(datos["documento_url"]).status_code, 200)
        self.assertIn(b"Cliente ficticio", client.get(datos["documento_url"]).data)
        self.assertFalse(list(config.pdf_dir.rglob("*.pdf")))
        anulado = client.post(f"/api/certificados/{datos['id']}/anular", json={"motivo": "Prueba"})
        self.assertEqual(anulado.status_code, 200)
        self.assertIn(b"ANULADO", client.get(datos["documento_url"]).data)
        self.assertEqual(client.get(f"/api/certificados/{datos['id']}/pdf").status_code, 404)

    def test_acceso_y_estado_textual_en_transaccion(self):
        from app.nube import crear_app_nube

        usuario, clave = "pruebas", "clave-ficticia-solo-para-pruebas"
        token = b64encode(f"{usuario}:{clave}".encode()).decode()
        auth = {"Authorization": f"Basic {token}"}
        conexion = MagicMock()
        cursor = conexion.cursor.return_value
        cursor.fetchone.return_value = {"clave": "escritura"}
        cursor.fetchall.return_value = []
        config = {"PILOTO_USUARIO": usuario, "PILOTO_CLAVE": clave}

        with patch.dict("os.environ", config), patch("app.nube.conectar", return_value=conexion) as conectar:
            client = crear_app_nube().test_client()
            self.assertEqual(client.get("/").status_code, 401)
            self.assertEqual(client.post("/api/protocolos", headers={**auth, "Origin": "https://otro.test"}).status_code, 403)
            conectar.assert_not_called()
            inicio = client.get("/", headers=auth)
            self.assertEqual(inicio.status_code, 200)
            self.assertIn(b"script nonce=", inicio.data)
            self.assertIn("no-store", inicio.headers["Cache-Control"])
            conectar.assert_not_called()
            guardado = client.post("/api/protocolos", json={"correo_config": {}}, headers=auth)
            self.assertEqual(guardado.status_code, 200, guardado.data)
            llamadas = [llamada.args for llamada in cursor.execute.call_args_list]
            self.assertTrue(any("FOR UPDATE" in sql for sql, _ in llamadas))
            estado = next(params for sql, params in llamadas if sql.startswith("INSERT INTO app_estado"))
            self.assertEqual(estado[0], "protocolos")
            self.assertIsInstance(estado[1], str)
            conexion.commit.assert_called_once()
            conexion.close.assert_called_once()
