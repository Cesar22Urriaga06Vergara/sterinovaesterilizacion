from __future__ import annotations

import io
import sqlite3
import subprocess
import tempfile
import unittest
from contextlib import closing
from dataclasses import replace
from pathlib import Path
from unittest.mock import patch

from openpyxl import Workbook

from app.auditoria import AuditoriaRepo
from app.clientes_excel import cargar_clientes, validar_correos
from app.config import load_config
from app.correo_service import ResultadoEnvio
from app.main import create_app
from app.pdf_service import generar_pdf_certificado
from app.reglas import (
    DEFAULT_PROTOCOLOS,
    en_rango,
    fecha_vencimiento,
    preparar_informacion_tecnica,
)

class TestCertificadosLocal(unittest.TestCase):
    def test_conserva_el_ajuste_numerico_de_la_version_anterior(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            cfg = load_config(Path(tmp))
            with closing(sqlite3.connect(cfg.auditoria_db)) as conn, conn:
                conn.execute("CREATE TABLE ajustes_consecutivo (id INTEGER PRIMARY KEY, numero TEXT NOT NULL, registrado_at TEXT DEFAULT CURRENT_TIMESTAMP)")
                conn.execute("INSERT INTO ajustes_consecutivo (numero) VALUES ('483')")
            client = create_app(cfg).test_client()
            self.assertEqual(client.get("/api/bootstrap").get_json()["consecutivo_sugerido"], "CERT-0483")
            nuevo = client.put("/api/control-formato/consecutivo", json={"numero": "0483"})
            self.assertEqual(nuevo.get_json()["consecutivo_sugerido"], "0483")

    def test_control_formato_configura_y_conserva_el_proximo_consecutivo(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            cfg = load_config(Path(tmp))
            client = create_app(cfg).test_client()
            ruta = "/api/control-formato/consecutivo"
            self.assertIn(b'id="proximoConsecutivo"', client.get("/").data)
            self.assertNotIn(b'<span class="input-group-text">CERT-</span>', client.get("/").data)
            for invalido in ("-1", "1.5", True):
                self.assertEqual(client.put(ruta, json={"numero": invalido}).status_code, 400)
            self.assertEqual(
                client.put(ruta, json={"numero": "9999"}).get_json()["consecutivo_sugerido"],
                "9999",
            )
            client = create_app(cfg).test_client()
            self.assertEqual(client.get("/api/control-formato").get_json()["consecutivo_sugerido"], "9999")
            self.assertEqual(client.get("/api/bootstrap").get_json()["consecutivo_sugerido"], "9999")
            payload = {
                "cliente_nombre": "Prueba de continuidad",
                "fecha_esterilizacion": "2026-11-26",
                "vigencia_meses": 12,
                "materiales": [{"descripcion": "Material"}],
                "modo_correo": "solo_guardar",
            }
            self.assertIn("9999", client.post("/api/preview", json=payload).get_json()["html"])
            with patch("app.main.generar_pdf_certificado", return_value=(cfg.pdf_dir / "prueba.pdf", "0" * 64)):
                emitido = client.post("/api/certificados", json=payload).get_json()
            self.assertEqual(emitido["consecutivo"], "9999")
            self.assertEqual(emitido["siguiente_consecutivo"], "10000")
            self.assertEqual(client.put(ruta, json={"numero": "9999"}).status_code, 409)
            self.assertEqual(client.get("/api/bootstrap").get_json()["consecutivo_sugerido"], "10000")
            for inicial, siguiente in (("LG-009", "LG-010"), ("abZ", "acA"), ("T09A", "T10A")):
                with self.subTest(inicial=inicial):
                    self.assertEqual(client.put(ruta, json={"numero": inicial}).status_code, 200)
                    with patch("app.main.generar_pdf_certificado", return_value=(cfg.pdf_dir / "prueba.pdf", "0" * 64)):
                        emitido = client.post("/api/certificados", json=payload).get_json()
                    self.assertEqual(emitido["consecutivo"], inicial)
                    self.assertEqual(emitido["siguiente_consecutivo"], siguiente)
            self.assertEqual(client.put(ruta, json={"numero": "lg-009"}).status_code, 409)


    def test_acciones_de_outlook_y_vista_previa(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            cfg = replace(load_config(Path(tmp)), correo_modo="outlook_borrador")
            client = create_app(cfg).test_client()
            payload = {
                "cliente_nombre": "Prueba",
                "correo_destino": "prueba@example.com",
                "fecha_esterilizacion": "2026-11-24",
                "vigencia_meses": 12,
                "materiales": [{"descripcion": "Material"}],
            }
            html = client.get("/").data
            self.assertIn(b'id="btnGuardarBorrador"', html)
            self.assertIn(b'id="btnEnviarDirecto"', html)
            self.assertIn(b'id="btnPreview"', html)
            self.assertIn(b'id="vigencia_meses" min="1" step="1"', html)
            self.assertIn(b'data-vigencia-meses="36"', html)
            self.assertNotIn(b'<option value="smtp">', html)
            with (
                patch("app.main.generar_pdf_certificado", return_value=(cfg.pdf_dir / "prueba.pdf", "0" * 64)) as imprimir,
                patch("app.main.despachar_certificado", return_value=ResultadoEnvio("BORRADOR_OUTLOOK", "Prueba")) as enviar,
            ):
                sin_vigencia = {campo: valor for campo, valor in payload.items() if campo != "vigencia_meses"}
                for endpoint in ("/api/preview", "/api/certificados"):
                    self.assertEqual(client.post(endpoint, json=sin_vigencia).status_code, 400)
                    anterior = {**sin_vigencia, "fecha_vencimiento": "2026-11-23"}
                    self.assertEqual(client.post(endpoint, json=anterior).status_code, 400)
                personalizados = (
                    ({"vigencia_meses": 3}, "24/02/2027"),
                    ({"fecha_vencimiento": "2026-12-09"}, "09/12/2026"),
                )
                for vigencia, esperado in personalizados:
                    vista = client.post("/api/preview", json={**sin_vigencia, **vigencia})
                    self.assertEqual(vista.status_code, 200)
                    self.assertIn(esperado, vista.get_json()["html"])
                self.assertEqual(client.post("/api/preview", json=payload).status_code, 200)
                self.assertEqual(client.post("/api/certificados", json={**payload, "modo_correo": "smtp"}).status_code, 400)
                imprimir.assert_not_called()
                enviar.assert_not_called()
                self.assertEqual(client.post("/api/certificados", json=payload).status_code, 200)
                self.assertEqual(enviar.call_args.kwargs["modo"], "outlook_borrador")
                self.assertEqual(client.post("/api/certificados", json={**payload, "modo_correo": "outlook_enviar"}).status_code, 200)
                self.assertEqual(enviar.call_args.kwargs["modo"], "outlook_enviar")

    def test_clientes_al_editar_aplica_validacion_y_rechaza_duplicados(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            client = create_app(load_config(Path(tmp))).test_client()
            excel = client.get("/api/clientes").get_json()["items"][0]
            alta = client.post("/api/clientes", json={"razon_social": "Cliente local", "nit": "123-4"})
            self.assertEqual(alta.status_code, 201)
            url = f"/api/clientes/{alta.get_json()['id']}"
            propio = {"razon_social": "Cliente local", "nit": "1234", "correo_principal": "prueba@example.com"}
            self.assertEqual(client.put(url, json=propio).status_code, 200)
            duplicado_excel = {**propio, "nit": excel["nit"].replace("-", "")}
            self.assertEqual(client.put(url, json=duplicado_excel).status_code, 409)
            self.assertEqual(client.post("/api/clientes", json=duplicado_excel).status_code, 409)
            self.assertEqual(client.post("/api/clientes", json={"razon_social": "Otro", "nit": "567-8"}).status_code, 201)
            self.assertEqual(client.put(url, json={**propio, "nit": "5678"}).status_code, 409)
            self.assertEqual(client.put(url, json={**propio, "razon_social": "X" * 181}).status_code, 400)
            self.assertEqual(client.put("/api/clientes/9999", json=duplicado_excel).status_code, 404)
            items = client.get("/api/clientes").get_json()["items"]
            self.assertEqual(next(item for item in items if item["razon_social"] == "Cliente local")["nit"], "1234")

    def test_rechaza_fechas_invalidas_en_vista_previa_y_emision(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            cfg = load_config(Path(tmp))
            client = create_app(cfg).test_client()
            payload = {
                "cliente_nombre": "Prueba",
                "fecha_emision": "2026-11-24",
                "fecha_esterilizacion": "2026-11-24",
                "fecha_vencimiento": "2029-11-24",
                "materiales": [{"descripcion": "Material"}],
                "modo_correo": "solo_guardar",
            }
            with patch("app.main.generar_pdf_certificado") as generar:
                for endpoint in ("/api/preview", "/api/certificados"):
                    for campo in ("fecha_emision", "fecha_esterilizacion", "fecha_vencimiento"):
                        with self.subTest(endpoint=endpoint, campo=campo):
                            response = client.post(endpoint, json={**payload, campo: "2026-02-30"})
                            self.assertEqual(response.status_code, 400)
                            self.assertIn(campo, response.get_json()["error"])
                generar.assert_not_called()

    def test_impresion_sin_archivo_no_reutiliza_pdf_existente(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            cfg = load_config(Path(tmp))
            destino = cfg.pdf_dir / "2026" / "2026-11" / "CERT-0001_Prueba.pdf"
            destino.parent.mkdir(parents=True)
            original = b"%PDF-1.4\ncontenido anterior"
            destino.write_bytes(original)
            snapshot = {
                "consecutivo": "CERT-0001",
                "documento": {"fecha_emision": "2026-11-24"},
                "cliente": {"razon_social": "Prueba"},
            }
            with (
                patch("app.pdf_service.navegadores_disponibles", return_value=[Path("msedge.exe")]),
                patch("app.pdf_service.renderizar_html_certificado", return_value="<html></html>"),
                patch("app.pdf_service.subprocess.run", return_value=subprocess.CompletedProcess([], 0, "", "")),
                self.assertRaisesRegex(RuntimeError, "No se pudo generar"),
            ):
                generar_pdf_certificado(snapshot, cfg)
            self.assertEqual(destino.read_bytes(), original)

    def test_impresion_intenta_otro_navegador_si_el_primero_falla(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            cfg = load_config(Path(tmp))
            snapshot = {
                "consecutivo": "CERT-0001",
                "documento": {"fecha_emision": "2026-11-24"},
                "cliente": {"razon_social": "Prueba"},
            }
            motores = [Path("msedge.exe"), Path("chrome.exe")]
            contenido = b"%PDF-1.4\nresultado del segundo motor"

            def imprimir(cmd, **kwargs):
                if cmd[0] == "chrome.exe":
                    ruta = next(arg.split("=", 1)[1] for arg in cmd if arg.startswith("--print-to-pdf="))
                    Path(ruta).write_bytes(contenido)
                return subprocess.CompletedProcess(cmd, 0, "", "")

            with (
                patch("app.pdf_service.navegadores_disponibles", return_value=motores),
                patch("app.pdf_service.renderizar_html_certificado", return_value="<html></html>"),
                patch("app.pdf_service.subprocess.run", side_effect=imprimir) as run,
            ):
                ruta, _ = generar_pdf_certificado(snapshot, cfg)
            self.assertEqual(ruta.read_bytes(), contenido)
            self.assertEqual([call.args[0][0] for call in run.call_args_list], ["msedge.exe", "chrome.exe"])

    def test_consecutivo_automatico_supera_cuatro_digitos(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            cfg = load_config(Path(tmp))
            client = create_app(cfg).test_client()
            payload = {
                "consecutivo": "MANUAL-9999",
                "cliente_nombre": "Cliente de prueba",
                "fecha_esterilizacion": "2026-11-24",
                "vigencia_meses": 12,
                "materiales": [{"descripcion": "Material"}],
                "modo_correo": "solo_guardar",
            }
            self.assertIn(b"readonly", client.get("/").data.split(b'id="consecutivo"')[1].split(b">")[0])
            with patch("app.main.generar_pdf_certificado", return_value=(cfg.pdf_dir / "prueba.pdf", "0" * 64)):
                first = client.post("/api/certificados", json=payload).get_json()
                self.assertEqual(first["consecutivo"], "0001")
                with closing(sqlite3.connect(cfg.auditoria_db)) as conn, conn:
                    conn.execute("UPDATE certificados SET consecutivo = 'CERT-9999'")
                response = client.post("/api/certificados", json=payload).get_json()
                self.assertEqual(response["consecutivo"], "CERT-10000")
                self.assertEqual(response["siguiente_consecutivo"], "CERT-10001")

    def test_fecha_vencimiento_suma_tres_anios_y_bisiesto(self) -> None:
        self.assertEqual(fecha_vencimiento("2026-11-24", 36), "2029-11-24")
        self.assertEqual(fecha_vencimiento("2024-02-29", 36), "2027-02-28")
        self.assertEqual(fecha_vencimiento("2024-08-31", 6), "2025-02-28")
        self.assertEqual(fecha_vencimiento("2024-02-29", 12), "2025-02-28")
        self.assertEqual(fecha_vencimiento("2024-02-29", 24), "2026-02-28")
        self.assertEqual(fecha_vencimiento("2027-08-31", 6), "2028-02-29")
        self.assertEqual(fecha_vencimiento("2026-01-31", 3), "2026-04-30")
        self.assertEqual(fecha_vencimiento("2026-11-24", 18), "2028-05-24")
        for invalida in (None, "6", 6.0, True, 0, -3, 120000):
            with self.subTest(vigencia=invalida), self.assertRaises(ValueError):
                fecha_vencimiento("2026-11-24", invalida)
        with self.assertRaises(ValueError):
            fecha_vencimiento("2026-02-30", 36)

    def test_validacion_rangos_y_protocolo_oficial(self) -> None:
        self.assertTrue(en_rango(55, "Rango 50 - 60"))
        self.assertFalse(en_rango(62, "Rango 50 - 60"))
        self.assertTrue(en_rango(-5, "Rango -10 a -4"))
        self.assertTrue(en_rango(134, "134 +/- 2°C"))
        self.assertTrue(en_rango(180, "180 min"))

        protocolos = DEFAULT_PROTOCOLOS
        info = preparar_informacion_tecnica(
            "ETO",
            protocolos,
            {
                "temperatura": {"especificacion": "Rango 50 - 60", "resultado": "55"},
                "humedad": {"especificacion": "Rango 30 - 80", "resultado": "70%"},
                "presion": {"especificacion": "Rango -10 a -4", "resultado": "-5"},
                "tiempo_exposicion": {"especificacion": "180 min", "resultado": "180"},
                "tiempo_aireacion": {"especificacion": "Rango 9 - 20", "resultado": "10"},
            },
        )
        self.assertEqual(info["metodo"], "ETO")
        self.assertEqual(info["tablas"]["ETO"][0]["criterio"], "CUMPLE")
        self.assertEqual(info["tablas"]["ETO"][0]["seleccionada"], "Rango 50 - 60")
        self.assertEqual(info["tablas"]["ETO"][1]["resultado"], "70%")
        self.assertEqual(len(info["tablas"]["VAPOR"]), 3)
        self.assertEqual(info["tablas"]["VAPOR"][0]["criterio"], "N/A")
        self.assertFalse(info["tablas"]["VAPOR"][0]["activo"])

    def test_clientes_excel_y_validacion_correos(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            xlsx = Path(tmp) / "clientes.xlsx"
            clientes = cargar_clientes(xlsx)
            self.assertTrue(xlsx.exists())
            self.assertEqual(len(clientes), 1)
            self.assertEqual(clientes[0].correo_principal, "calidad@ejemplo.com")

        self.assertEqual(
            validar_correos("a@b.com; c@d.co"),
            ["a@b.com", "c@d.co"],
        )
        with self.assertRaises(ValueError):
            validar_correos("correo-invalido")

    def test_subir_y_descargar_clientes_excel_desde_interfaz(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            cfg = load_config(Path(tmp))
            client = create_app(cfg).test_client()

            wb = Workbook()
            ws = wb.active
            ws.append(["razon_social", "nit", "correo_principal", "correos_cc", "activo"])
            ws.append(["HOSPITAL CENTRAL S.A.S.", "800111222-3", "central@hospital.co", "cc@hospital.co", "SI"])
            ws.append(["CLÍNICA NORTE", "800333444-5", "norte@clinica.co", "", "SI"])
            buf = io.BytesIO()
            wb.save(buf)
            buf.seek(0)

            up = client.post(
                "/api/clientes/excel",
                data={"archivo": (buf, "mis_clientes.xlsx")},
                content_type="multipart/form-data",
            )
            self.assertEqual(up.status_code, 200, up.get_data(as_text=True))
            body = up.get_json()
            self.assertTrue(body["ok"])
            self.assertEqual(body["importados"], 2)

            dl = client.get("/api/clientes/excel")
            self.assertEqual(dl.status_code, 200)
            self.assertTrue(dl.data.startswith(b"PK\x03\x04"))
            dl.close()

    def test_flujo_completo_emision_pdf_protocolos_editables_y_auditoria(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            cfg = load_config(Path(tmp))
            app = create_app(cfg)
            client = app.test_client()

            boot = client.get("/api/bootstrap").get_json()
            self.assertEqual(boot["consecutivo_sugerido"], "0001")
            self.assertEqual(boot["control_formato"]["codigo"], "R-AQ-09")
            self.assertEqual(boot["control_formato"]["version"], "05")

            # Edición de versión de formato para auditoría
            rev_resp = client.post(
                "/api/control-formato",
                json={"codigo": "R-AQ-09", "version": "06", "fecha_version": "2026-11-24"},
            )
            self.assertEqual(rev_resp.status_code, 201)

            # Vista previa con encabezado R-AQ-09 y casilla X
            payload = {
                "consecutivo": "CERT-0001",
                "cliente_nombre": "CLÍNICA PRUEBA S.A.S.",
                "cliente_nit": "900999888-1",
                "correo_destino": "calidad@clinicaprueba.com",
                "metodo": "ETO",
                "equipo": "Autoclave EtO 1",
                "ciclo": "012",
                "fecha_emision": "2026-11-24",
                "fecha_esterilizacion": "2026-11-24",
                "modo_correo": "solo_guardar",
                "vigencia_meses": 6,
                "incluir_sello": True,
                "materiales": [
                    {
                        "descripcion": "Bata quirúrgica estéril",
                        "referencia": "BQ-10",
                        "lote": "L2026-1",
                        "cantidad": "50",
                        "empaque": "Tyvek",
                    }
                ],
                "parametros": {
                    "temperatura": {"especificacion": "Rango 50 - 60", "resultado": "55"},
                    "humedad": {"especificacion": "Rango 30 - 80", "resultado": "70"},
                    "presion": {"especificacion": "Rango -10 a -4", "resultado": "-5"},
                    "tiempo_exposicion": {"especificacion": "180 min", "resultado": "180"},
                    "tiempo_aireacion": {"especificacion": "Rango 9 - 20", "resultado": "10"},
                },
            }

            prev = client.post("/api/preview", json=payload).get_json()
            self.assertTrue(prev["ok"])
            self.assertIn("VERSION: 06", prev["html"])
            self.assertIn("NO SE OBSERVA CRECIMIENTO", prev["html"])
            self.assertIn("CAMBIO DE COLOR", prev["html"])
            self.assertIn("24/05/2027", prev["html"])
            for metodo, inactiva in (("ETO", 1), ("VAPOR", 0)):
                vista = client.post("/api/preview", json={**payload, "metodo": metodo}).get_json()["html"]
                tablas = [parte.split("</table>", 1)[0] for parte in vista.split('<table class="tech-table">')[1:]]
                self.assertIn('class="tech-not-applicable"', tablas[inactiva])
                self.assertNotIn("N/A", tablas[inactiva])
                self.assertNotIn('class="tech-not-applicable"', tablas[1 - inactiva])

            resp = client.post("/api/certificados", json=payload)
            self.assertEqual(resp.status_code, 200, resp.get_data(as_text=True))
            body = resp.get_json()
            self.assertTrue(body["ok"])
            self.assertEqual(body["siguiente_consecutivo"], "0002")
            self.assertTrue(Path(body["pdf_path"]).exists())
            self.assertGreater(Path(body["pdf_path"]).stat().st_size, 5000)
            self.assertEqual(len(body["sha256_pdf"]), 64)
            self.assertTrue(cfg.auditoria_xlsx.exists())

            # Recuperar detalle para plantilla
            detalle = client.get(f"/api/certificados/{body['id']}").get_json()
            self.assertTrue(detalle["ok"])
            self.assertEqual(detalle["snapshot"]["control_formato"]["version"], "06")
            self.assertEqual(detalle["snapshot"]["documento"]["vigencia_meses"], 6)
            self.assertEqual(detalle["snapshot"]["documento"]["fecha_vencimiento"], "2027-05-24")

            # Anulación con motivo para auditoría
            anular = client.post(
                f"/api/certificados/{body['id']}/anular",
                json={"motivo": "Error en número de lote"},
            )
            self.assertEqual(anular.status_code, 200)
            repo = AuditoriaRepo(cfg.auditoria_db, cfg.auditoria_xlsx)
            saved = repo.obtener(body["id"])
            self.assertEqual(saved["estado_certificado"], "ANULADO")
            self.assertEqual(saved["motivo_anulacion"], "Error en número de lote")


if __name__ == "__main__":
    unittest.main()
