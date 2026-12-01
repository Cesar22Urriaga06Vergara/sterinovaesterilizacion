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
