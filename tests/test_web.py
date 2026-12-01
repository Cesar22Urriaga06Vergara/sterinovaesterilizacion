import io
import tempfile
import unittest
import zipfile
from pathlib import Path
from unittest.mock import patch

from app.config import load_config
from app.main import create_app


class TestPilotoWeb(unittest.TestCase):
    def setUp(self):
        carpeta = self.enterContext(tempfile.TemporaryDirectory())
        self.config = load_config(Path(carpeta))
        self.client = create_app(self.config, modo_web=True).test_client()

    def test_descargas_y_respaldo_sin_dialogos_nativos(self):
        self.assertIn(b'Piloto web', self.client.get('/').data)
        self.assertEqual(self.client.get('/api/bootstrap').json['correo_modo_defecto'], 'solo_guardar')
        for ruta in ('/api/clientes/excel', '/api/auditoria/excel'):
            with self.client.get(ruta) as respuesta:
                self.assertEqual(respuesta.status_code, 200)
                self.assertIn('attachment', respuesta.headers['Content-Disposition'])
                self.assertTrue(respuesta.data.startswith(b'PK'))
        with self.client.get('/api/backup/exportar') as respuesta:
            self.assertEqual(respuesta.status_code, 200)
            respaldo = respuesta.data
        with zipfile.ZipFile(io.BytesIO(respaldo)) as archivo:
            self.assertIn('datos/auditoria.db', archivo.namelist())
            self.assertIn('salida/Registro_Auditoria.xlsx', archivo.namelist())
        restauracion = self.client.post('/api/backup/restaurar', data={
            'archivo': (io.BytesIO(respaldo), 'piloto.zip'),
        })
        self.assertEqual(restauracion.status_code, 200)
        self.assertEqual(self.client.post('/api/abrir-carpeta').status_code, 409)

    def test_correo_esta_bloqueado_en_el_servidor_del_piloto(self):
        with patch('app.main.despachar_certificado') as despacho:
            respuesta = self.client.post('/api/certificados', json={'modo_correo': 'outlook_enviar'})
            self.assertEqual(respuesta.status_code, 400)
            self.assertIn('piloto web', respuesta.json['error'])
            self.assertEqual(self.client.post('/api/certificados/1/reenviar').status_code, 409)
            despacho.assert_not_called()

    def test_anulacion_conserva_el_pdf_original(self):
        ruta = self.config.pdf_dir / 'original.pdf'
        ruta.write_bytes(b'%PDF-original')
        with patch('app.main.generar_pdf_certificado', return_value=(ruta, '0' * 64)) as generar:
            emitido = self.client.post('/api/certificados', json={
                'cliente_nombre': 'Cliente de prueba',
                'fecha_esterilizacion': '2026-11-26',
                'vigencia_meses': 6,
                'materiales': [{'descripcion': 'Material de prueba'}],
            })
            self.assertEqual(emitido.status_code, 200)
            cert_id = emitido.json['id']
            anulado = self.client.post(f'/api/certificados/{cert_id}/anular', json={'motivo': 'Prueba'})
            self.assertEqual(anulado.status_code, 200)
            generar.assert_called_once()
        with self.client.get(f'/api/certificados/{cert_id}/pdf') as pdf:
            self.assertEqual(pdf.data, b'%PDF-original')
