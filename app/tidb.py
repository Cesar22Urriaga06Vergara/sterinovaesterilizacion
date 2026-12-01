import os
import sqlite3
import ssl
from contextlib import contextmanager

import certifi
import pymysql
from flask import g
from pymysql.constants import CLIENT
from pymysql.cursors import DictCursor

from app.auditoria import AuditoriaRepo
from app.respaldo_nube import TABLAS


class Fila(dict):
    def __getitem__(self, clave):
        if clave == 0:
            return next(iter(self.values()))
        return super().__getitem__(clave)


class Cursor(DictCursor):
    dict_type = Fila


def conectar():
    tls = ssl.create_default_context(cafile=certifi.where())
    return pymysql.connect(
        host=os.environ["TIDB_HOST"],
        port=int(os.getenv("TIDB_PORT", "4000")),
        user=os.environ["TIDB_USER"],
        password=os.environ["TIDB_PASSWORD"],
        database=os.environ["TIDB_DATABASE"],
        charset="utf8mb4",
        ssl=tls,
        connect_timeout=5,
        read_timeout=10,
        write_timeout=10,
        client_flag=CLIENT.FOUND_ROWS,
        cursorclass=Cursor,
    )


class ConexionAuditoria:
    def __init__(self, conexion):
        self.conexion = conexion

    def execute(self, sql, parametros=()):
        sql = (
            sql.replace("?", "%s")
            .replace(" COLLATE NOCASE", " COLLATE utf8mb4_unicode_ci")
            .replace("consecutivo GLOB 'CERT-[0-9]*'", "consecutivo REGEXP '^CERT-[0-9]'")
            .replace("normalizar_busqueda(cliente_nombre)", "cliente_nombre COLLATE utf8mb4_unicode_ci")
            .replace("normalizar_busqueda(consecutivo)", "consecutivo COLLATE utf8mb4_unicode_ci")
            .replace("ON CONFLICT(rol) DO UPDATE SET nombre_archivo=excluded.nombre_archivo, "
                     "sha256=excluded.sha256, uploaded_at=excluded.uploaded_at",
                     "ON DUPLICATE KEY UPDATE nombre_archivo=VALUES(nombre_archivo), "
                     "sha256=VALUES(sha256), uploaded_at=VALUES(uploaded_at)")
        )
        cursor = self.conexion.cursor()
        try:
            cursor.execute(sql, parametros or None)
        except pymysql.IntegrityError as exc:
            cursor.close()
            raise sqlite3.IntegrityError(str(exc)) from exc
        return cursor

    def create_function(self, nombre, *_args, **_kwargs):
        if nombre != "normalizar_busqueda":
            raise ValueError("Función SQL no disponible")


class AuditoriaTiDB(AuditoriaRepo):
    sincronizar_archivo_excel = False

    def __init__(self, config):
        self.config = config

    @property
    def excel_path(self):
        return self.config.auditoria_xlsx

    @contextmanager
    def _connect(self, timeout=5):
        yield g.tidb

    @contextmanager
    def transaccion_escritura(self, timeout=5):
        # La transacción y el bloqueo se abren antes de cargar el estado de la solicitud.
        yield g.tidb

    def exportar_respaldo(self):
        return {tabla: g.tidb.execute(f"SELECT * FROM {tabla}").fetchall() for tabla in TABLAS}

    def restaurar_respaldo(self, tablas, imagenes, sellos):
        for tabla in TABLAS:
            filtro = {
                "app_estado": "WHERE clave <> 'escritura'",
                "control_formato_revisiones": "WHERE id <> 1 OR vigente <> 1 OR version <> '05' OR codigo <> 'R-AQ-09'",
            }.get(tabla, "")
            if g.tidb.execute(f"SELECT 1 FROM {tabla} {filtro} LIMIT 1").fetchone():
                raise ValueError("La restauración requiere una base recién inicializada, sin registros de trabajo.")
        if not any(fila.get("clave") == "escritura" for fila in tablas["app_estado"]):
            raise ValueError("El respaldo no incluye el control de escritura.")
        if sum(fila.get("vigente") == 1 for fila in tablas["control_formato_revisiones"]) != 1:
            raise ValueError("El respaldo debe tener exactamente un formato vigente.")
        for tabla, filas in tablas.items():
            columnas = [
                fila["Field"] for fila in g.tidb.execute(f"SHOW COLUMNS FROM {tabla}").fetchall()
                if fila["Field"] != "nit_unico"
            ]
            for fila in filas:
                if set(fila) - {"nit_unico"} != set(columnas):
                    raise ValueError(f"Las columnas de {tabla} no coinciden con la base.")
        if imagenes and sellos is None:
            raise ValueError("Configura R2 antes de restaurar un respaldo con imágenes.")
        for id_, imagen in imagenes.items():
            sellos.guardar(id_, imagen)
        for tabla in TABLAS:
            g.tidb.execute(f"DELETE FROM {tabla}")
            for fila in tablas[tabla]:
                columnas = [columna for columna in fila if columna != "nit_unico"]
                nombres = ", ".join(f"`{columna}`" for columna in columnas)
                valores = ", ".join("?" for _ in columnas)
                g.tidb.execute(f"INSERT INTO {tabla} ({nombres}) VALUES ({valores})",
                               tuple(fila[columna] for columna in columnas))
