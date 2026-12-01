from __future__ import annotations

import json
import re
import sqlite3
import unicodedata
from contextlib import contextmanager
from datetime import datetime
from itertools import chain
from pathlib import Path
from typing import Any, Iterator

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

COLUMNAS_AUDITORIA = [
    "ID",
    "Consecutivo",
    "Fecha Registro",
    "Fecha Emisión",
    "Cliente",
    "NIT",
    "Correo Destino",
    "CC",
    "Método",
    "Equipo",
    "Ciclo",
    "Fecha Esterilización",
    "Fecha Vencimiento",
    "Estado Certificado",
    "Estado Correo",
    "Fecha Envío Correo",
    "Detalle Correo",
    "Ruta PDF",
    "Hash SHA-256 PDF",
    "Motivo Anulación",
    "Código Formato",
    "Versión Formato",
    "Fecha Versión Formato",
]


def _normalizar_busqueda(valor: object) -> str:
    texto = unicodedata.normalize("NFD", str(valor or "").casefold())
    return "".join(caracter for caracter in texto if unicodedata.category(caracter) != "Mn")


def _partes_consecutivo(valor: str) -> tuple[str, str, str] | None:
    match = re.fullmatch(r"(.*?)([0-9]+)([^0-9]*)", valor)
    if match:
        return match.groups()
    match = re.fullmatch(r"(.*?)([A-Za-z]+)", valor)
    if match:
        return (*match.groups(), "")
    return None


def _orden_consecutivo(bloque: str) -> int:
    if bloque.isascii() and bloque.isdecimal():
        return int(bloque)
    orden = 0
    for letra in bloque.upper():
        orden = orden * 26 + ord(letra) - ord("A") + 1
    return orden


def _formatear_bloque(bloque: str, orden: int) -> str:
    if bloque.isdecimal():
        return str(orden).zfill(len(bloque))
    letras = []
    while orden:
        orden, indice = divmod(orden - 1, 26)
        letra = chr(ord("A") + indice)
        posicion = max(-len(bloque), -len(letras) - 1)
        letras.append(letra.lower() if bloque[posicion].islower() else letra)
    return "".join(reversed(letras))


class AuditoriaRepo:
    """Controla consecutivos, persistencia SQLite y espejo en Excel para auditoría."""

    sincronizar_archivo_excel = True

    def __init__(self, db_path: Path, excel_path: Path) -> None:
        self.db_path = db_path
        self.excel_path = excel_path
        self.db_path.parent.mkdir(parents=True, exist_ok=True)
        self.excel_path.parent.mkdir(parents=True, exist_ok=True)
        self._init_db()

    @contextmanager
    def _connect(self, timeout: float = 5) -> Iterator[sqlite3.Connection]:
        conn = sqlite3.connect(self.db_path, timeout=timeout)
        conn.row_factory = sqlite3.Row
        try:
            with conn:
                yield conn
        finally:
            conn.close()

    def _init_db(self) -> None:
        with self._connect() as conn:
            conn.execute(
                """
                CREATE TABLE IF NOT EXISTS ajustes_consecutivo (
                    id INTEGER PRIMARY KEY,
                    numero TEXT NOT NULL,
                    formato_libre INTEGER NOT NULL DEFAULT 0,
                    registrado_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP
                )
                """
            )
            columnas_ajustes = {row["name"] for row in conn.execute("PRAGMA table_info(ajustes_consecutivo)")}
            if "formato_libre" not in columnas_ajustes:
                conn.execute("ALTER TABLE ajustes_consecutivo ADD COLUMN formato_libre INTEGER NOT NULL DEFAULT 0")
            conn.execute(
                """
                CREATE TABLE IF NOT EXISTS certificados (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    consecutivo TEXT NOT NULL UNIQUE,
                    created_at TEXT NOT NULL,
                    fecha_emision TEXT NOT NULL,
                    cliente_nombre TEXT NOT NULL,
                    cliente_nit TEXT NOT NULL DEFAULT '',
                    correo_destino TEXT NOT NULL DEFAULT '',
                    correo_cc TEXT NOT NULL DEFAULT '',
                    metodo TEXT NOT NULL,
                    equipo TEXT NOT NULL DEFAULT '',
                    ciclo TEXT NOT NULL DEFAULT '',
                    fecha_esterilizacion TEXT NOT NULL,
                    fecha_vencimiento TEXT NOT NULL,
                    estado_certificado TEXT NOT NULL DEFAULT 'EMITIDO',
                    estado_correo TEXT NOT NULL DEFAULT 'PENDIENTE',
                    enviado_at TEXT NOT NULL DEFAULT '',
                    detalle_correo TEXT NOT NULL DEFAULT '',
                    pdf_path TEXT NOT NULL,
                    sha256_pdf TEXT NOT NULL,
                    motivo_anulacion TEXT NOT NULL DEFAULT '',
                    codigo_formato TEXT NOT NULL DEFAULT '',
                    version_formato TEXT NOT NULL DEFAULT '',
                    fecha_version_formato TEXT NOT NULL DEFAULT '',
                    snapshot_json TEXT NOT NULL
                )
                """
            )
            columnas_certificados = {
                row["name"] for row in conn.execute("PRAGMA table_info(certificados)")
            }
            for columna in (
                "codigo_formato",
                "version_formato",
                "fecha_version_formato",
            ):
                if columna not in columnas_certificados:
                    conn.execute(
                        f"ALTER TABLE certificados ADD COLUMN {columna} TEXT NOT NULL DEFAULT ''"
                    )
            conn.execute(
                """
                CREATE TABLE IF NOT EXISTS control_formato_revisiones (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    codigo TEXT NOT NULL,
                    version TEXT NOT NULL,
                    fecha_version TEXT NOT NULL,
                    registrado_at TEXT NOT NULL,
                    vigente INTEGER NOT NULL DEFAULT 0
                )
                """
            )
            existente = conn.execute(
                "SELECT 1 FROM control_formato_revisiones LIMIT 1"
            ).fetchone()
            if not existente:
                conn.execute(
                    """
                    INSERT INTO control_formato_revisiones (
                        codigo, version, fecha_version, registrado_at, vigente
                    ) VALUES (?, ?, ?, ?, 1)
                    """,
                    (
                        "R-AQ-09",
                        "05",
                        "2024-11-25",
                        datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                    ),
                )
            conn.execute(
                """
                CREATE TABLE IF NOT EXISTS clientes_locales (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    razon_social TEXT NOT NULL,
                    nit TEXT NOT NULL DEFAULT '',
                    correo_principal TEXT NOT NULL DEFAULT '',
                    correos_cc TEXT NOT NULL DEFAULT '',
                    created_at TEXT NOT NULL
                )
                """
            )
            conn.execute(
                """
                CREATE TABLE IF NOT EXISTS firmas_config (
                    rol TEXT PRIMARY KEY,
                    nombre_archivo TEXT NOT NULL,
                    sha256 TEXT NOT NULL,
                    uploaded_at TEXT NOT NULL
                )
                """
            )
            conn.execute(
                """
                CREATE UNIQUE INDEX IF NOT EXISTS idx_clientes_locales_nit
                ON clientes_locales(nit COLLATE NOCASE)
                WHERE trim(nit) <> ''
                """
            )

    def obtener_control_formato_actual(self) -> dict[str, Any]:
        with self._connect() as conn:
            row = conn.execute(
                "SELECT id, codigo, version, fecha_version, registrado_at, vigente "
                "FROM control_formato_revisiones WHERE vigente = 1 ORDER BY id DESC LIMIT 1"
            ).fetchone()
        if row is None:
            raise RuntimeError("No hay una revisión vigente del formato")
        return dict(row)

    def listar_firmas(self) -> dict[str, dict[str, Any]]:
        with self._connect() as conn:
            rows = conn.execute(
                "SELECT rol, nombre_archivo, sha256, uploaded_at FROM firmas_config"
            ).fetchall()
        return {row["rol"]: dict(row) for row in rows}

    def guardar_firma(self, rol: str, nombre_archivo: str, sha256: str) -> dict[str, Any]:
        uploaded_at = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        with self._connect() as conn:
            conn.execute(
                "INSERT INTO firmas_config (rol, nombre_archivo, sha256, uploaded_at) VALUES (?, ?, ?, ?) "
                "ON CONFLICT(rol) DO UPDATE SET nombre_archivo=excluded.nombre_archivo, "
                "sha256=excluded.sha256, uploaded_at=excluded.uploaded_at",
                (rol, nombre_archivo, sha256, uploaded_at),
            )
        return {"rol": rol, "nombre_archivo": nombre_archivo, "sha256": sha256, "uploaded_at": uploaded_at}

    def eliminar_firma(self, rol: str) -> bool:
        with self._connect() as conn:
            cur = conn.execute("DELETE FROM firmas_config WHERE rol = ?", (rol,))
            return cur.rowcount > 0

    def listar_revisiones_formato(self) -> list[dict[str, Any]]:
        with self._connect() as conn:
            rows = conn.execute(
                "SELECT id, codigo, version, fecha_version, registrado_at, vigente "
                "FROM control_formato_revisiones ORDER BY id DESC"
            ).fetchall()
        return [dict(row) for row in rows]

    def crear_revision_formato(self, codigo: str, version: str, fecha_version: str) -> tuple[dict[str, Any], bool]:
        with self._connect() as conn:
            actual = conn.execute(
                "SELECT id, codigo, version, fecha_version, registrado_at, vigente "
                "FROM control_formato_revisiones WHERE vigente = 1 ORDER BY id DESC LIMIT 1"
            ).fetchone()
            if actual and (actual["codigo"], actual["version"], actual["fecha_version"]) == (codigo, version, fecha_version):
                return dict(actual), False
            conn.execute("UPDATE control_formato_revisiones SET vigente = 0 WHERE vigente = 1")
            cur = conn.execute(
                "INSERT INTO control_formato_revisiones (codigo, version, fecha_version, registrado_at, vigente) VALUES (?, ?, ?, ?, 1)",
                (codigo, version, fecha_version, datetime.now().strftime("%Y-%m-%d %H:%M:%S")),
            )
            row = conn.execute(
                "SELECT id, codigo, version, fecha_version, registrado_at, vigente FROM control_formato_revisiones WHERE id = ?",
                (cur.lastrowid,),
            ).fetchone()
        return dict(row), True

    def listar_clientes_locales(self) -> list[dict[str, Any]]:
        with self._connect() as conn:
            rows = conn.execute(
                """
                SELECT id, razon_social, nit, correo_principal, correos_cc, created_at
                FROM clientes_locales
                ORDER BY razon_social COLLATE NOCASE
                """
            ).fetchall()
            return [dict(row) for row in rows]

    def crear_cliente_local(
        self,
        conn: sqlite3.Connection,
        *,
        razon_social: str,
        nit: str,
        correo_principal: str,
        correos_cc: str,
    ) -> int:
        try:
            cursor = conn.execute(
                """
                INSERT INTO clientes_locales (
                    razon_social, nit, correo_principal, correos_cc, created_at
                ) VALUES (?, ?, ?, ?, ?)
                """,
                (
                    razon_social.strip(),
                    nit.strip(),
                    correo_principal.strip(),
                    correos_cc.strip(),
                    datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                ),
            )
            return int(cursor.lastrowid)
        except sqlite3.IntegrityError as exc:
            raise ValueError("Ya existe un cliente local con ese NIT") from exc

    def actualizar_cliente_local(
        self,
        conn: sqlite3.Connection,
        cliente_id: int,
        *,
        razon_social: str,
        nit: str,
        correo_principal: str,
        correos_cc: str,
    ) -> bool:
        try:
            cur = conn.execute(
                """
                UPDATE clientes_locales
                SET razon_social = ?, nit = ?, correo_principal = ?, correos_cc = ?
                WHERE id = ?
                """,
                (
                    razon_social.strip(),
                    nit.strip(),
                    correo_principal.strip(),
                    correos_cc.strip(),
                    cliente_id,
                ),
            )
            return cur.rowcount > 0
        except sqlite3.IntegrityError as exc:
            raise ValueError("Ya existe otro cliente local con ese NIT") from exc

    def eliminar_cliente_local(self, cliente_id: int) -> bool:
        with self._connect() as conn:
            cur = conn.execute("DELETE FROM clientes_locales WHERE id = ?", (cliente_id,))
            return cur.rowcount > 0

    @contextmanager
    def transaccion_escritura(self, timeout: float = 5) -> Iterator[sqlite3.Connection]:
        with self._connect(timeout=timeout) as conn:
            conn.execute("BEGIN IMMEDIATE")
            yield conn

    def sugerir_consecutivo(self) -> str:
        with self._connect() as conn:
            return self.siguiente_consecutivo(conn)

    def siguiente_consecutivo(self, conn: sqlite3.Connection) -> str:
        ajustes = self._ajustes_consecutivo(conn)
        if ajustes:
            base = ajustes[-1]
        else:
            legado = conn.execute(
                "SELECT 1 FROM certificados WHERE consecutivo GLOB 'CERT-[0-9]*' LIMIT 1"
            ).fetchone()
            base = "CERT-0001" if legado else "0001"
        return self._proximo_en_serie(conn, base, ajustes)

    def _ajustes_consecutivo(self, conn: sqlite3.Connection) -> list[str]:
        return [
            row["numero"] if row["formato_libre"] else f"CERT-{int(row['numero']):04d}"
            for row in conn.execute("SELECT numero, formato_libre FROM ajustes_consecutivo ORDER BY id")
        ]

    def _proximo_en_serie(self, conn: sqlite3.Connection, base: str, ajustes: list[str]) -> str:
        prefijo, bloque, sufijo = _partes_consecutivo(base)
        serie = (prefijo.casefold(), sufijo.casefold(), bloque.isdecimal())
        siguiente = _orden_consecutivo(bloque)
        usados = conn.execute("SELECT consecutivo FROM certificados")
        for valor, avance in chain(((row["consecutivo"], 1) for row in usados), ((ajuste, 0) for ajuste in ajustes)):
            partes = _partes_consecutivo(valor)
            if partes is None:
                continue
            inicio, tramo, fin = partes
            if (inicio.casefold(), fin.casefold(), tramo.isdecimal()) == serie:
                siguiente = max(siguiente, _orden_consecutivo(tramo) + avance)
        return f"{prefijo}{_formatear_bloque(bloque, siguiente)}{sufijo}"

    def configurar_proximo_consecutivo(self, identificador: str) -> str:
        with self.transaccion_escritura(timeout=65) as conn:
            ajustes = self._ajustes_consecutivo(conn)
            actual = self._proximo_en_serie(conn, identificador, ajustes)
            if identificador != actual:
                raise ValueError(f"El próximo consecutivo de esta serie debe ser {actual} o mayor.")
            if not ajustes or ajustes[-1] != identificador:
                conn.execute(
                    "INSERT INTO ajustes_consecutivo (numero, formato_libre) VALUES (?, 1)",
                    (identificador,),
                )
            return identificador

    def registrar_certificado(
        self,
        conn: sqlite3.Connection,
        *,
        consecutivo: str,
        fecha_emision: str,
        cliente_nombre: str,
        cliente_nit: str,
        correo_destino: str,
        correo_cc: str,
        metodo: str,
        equipo: str,
        ciclo: str,
        fecha_esterilizacion: str,
        fecha_vencimiento: str,
        pdf_path: Path | str,
        sha256_pdf: str,
        snapshot: dict[str, Any],
    ) -> int:
        ahora = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        cur = conn.execute(
            """
            INSERT INTO certificados (
                consecutivo, created_at, fecha_emision,
                cliente_nombre, cliente_nit, correo_destino, correo_cc,
                metodo, equipo, ciclo, fecha_esterilizacion, fecha_vencimiento,
                estado_certificado, estado_correo, pdf_path, sha256_pdf,
                codigo_formato, version_formato, fecha_version_formato, snapshot_json
            )
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 'EMITIDO', 'PENDIENTE', ?, ?, ?, ?, ?, ?)
            """,
            (
                consecutivo.strip(),
                ahora,
                fecha_emision,
                cliente_nombre.strip(),
                cliente_nit.strip(),
                correo_destino.strip(),
                correo_cc.strip(),
                metodo,
                equipo.strip(),
                ciclo.strip(),
                fecha_esterilizacion,
                fecha_vencimiento,
                str(pdf_path),
                sha256_pdf,
                snapshot["control_formato"]["codigo"],
                snapshot["control_formato"]["version"],
                snapshot["control_formato"]["fecha_version"],
                json.dumps(snapshot, ensure_ascii=False),
            ),
        )
        cert_id = int(cur.lastrowid)

        return cert_id

    def actualizar_estado_correo(
        self,
        cert_id: int,
        *,
        estado_correo: str,
        detalle: str,
        correo_destino: str | None = None,
        correo_cc: str | None = None,
    ) -> None:
        enviado_at = (
            datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            if estado_correo in {"ENVIADO", "BORRADOR_OUTLOOK", "ENVIO_PARCIAL"}
            else ""
        )
        with self._connect() as conn:
            if correo_destino is not None:
                conn.execute(
                    """
                    UPDATE certificados
                    SET estado_correo = ?, enviado_at = ?, detalle_correo = ?,
                        correo_destino = ?, correo_cc = ?
                    WHERE id = ?
                    """,
                    (
                        estado_correo,
                        enviado_at,
                        detalle,
                        correo_destino.strip(),
                        (correo_cc or "").strip(),
                        cert_id,
                    ),
                )
            else:
                conn.execute(
                    """
                    UPDATE certificados
                    SET estado_correo = ?, enviado_at = ?, detalle_correo = ?
                    WHERE id = ?
                    """,
                    (estado_correo, enviado_at, detalle, cert_id),
                )
        if self.sincronizar_archivo_excel:
            self.exportar_excel()

    def anular(self, cert_id: int, motivo: str) -> None:
        motivo_limpio = motivo.strip()
        if not motivo_limpio:
            raise ValueError("Debes indicar un motivo de anulación para auditoría")
        with self._connect() as conn:
            conn.execute(
                """
                UPDATE certificados
                SET estado_certificado = 'ANULADO', motivo_anulacion = ?
                WHERE id = ?
                """,
                (motivo_limpio, cert_id),
            )
        if self.sincronizar_archivo_excel:
            self.exportar_excel()

    def obtener(self, cert_id: int) -> dict[str, Any] | None:
        with self._connect() as conn:
            row = conn.execute(
                "SELECT * FROM certificados WHERE id = ?", (cert_id,)
            ).fetchone()
            return dict(row) if row else None

    def obtener_estadisticas(self, hoy_iso: str) -> dict[str, int]:
        with self._connect() as conn:
            total = int(conn.execute("SELECT COUNT(*) FROM certificados").fetchone()[0])
            emitidos_hoy = int(
                conn.execute(
                    "SELECT COUNT(*) FROM certificados WHERE fecha_emision = ? AND estado_certificado != 'ANULADO'",
                    (hoy_iso,),
                ).fetchone()[0]
            )
            enviados = int(
                conn.execute(
                    "SELECT COUNT(*) FROM certificados WHERE estado_correo IN ('ENVIADO', 'BORRADOR_OUTLOOK') AND estado_certificado != 'ANULADO'"
                ).fetchone()[0]
            )
            anulados = int(
                conn.execute(
                    "SELECT COUNT(*) FROM certificados WHERE estado_certificado = 'ANULADO'"
                ).fetchone()[0]
            )
        return {
            "total": total,
            "emitidos_hoy": emitidos_hoy,
            "enviados": enviados,
            "anulados": anulados,
        }

    def listar(self, limit: int = 200) -> list[dict[str, Any]]:
        with self._connect() as conn:
            rows = conn.execute(
                "SELECT * FROM certificados ORDER BY id DESC LIMIT ?", (limit,)
            ).fetchall()
            return [dict(r) for r in rows]

    def buscar_historial(
        self,
        *,
        texto: str = "",
        metodo: str = "",
        estado: str = "",
        desde: str = "",
        hasta: str = "",
        limite: int = 50,
        desplazamiento: int = 0,
    ) -> tuple[list[dict[str, Any]], int]:
        """Busca el historial por consecutivo/cliente y filtros de auditoría."""
        limite = max(1, min(int(limite), 100))
        desplazamiento = max(0, int(desplazamiento))
        consulta = _normalizar_busqueda(texto.strip())

        with self._connect() as conn:
            conn.create_function(
                "normalizar_busqueda", 1, _normalizar_busqueda, deterministic=True
            )
            condiciones: list[str] = []
            parametros: list[Any] = []
            if consulta:
                patron = (
                    "%"
                    + consulta.replace("!", "!!")
                    .replace("%", "!%")
                    .replace("_", "!_")
                    + "%"
                )
                condiciones.append(
                    "(normalizar_busqueda(cliente_nombre) LIKE ? ESCAPE '!' "
                    "OR normalizar_busqueda(consecutivo) LIKE ? ESCAPE '!')"
                )
                parametros.extend([patron, patron])
            if metodo.strip().upper() in {"ETO", "VAPOR"}:
                condiciones.append("UPPER(metodo) = ?")
                parametros.append(metodo.strip().upper())
            if estado.strip().upper() in {"EMITIDO", "ANULADO"}:
                condiciones.append("UPPER(estado_certificado) = ?")
                parametros.append(estado.strip().upper())
            if re.fullmatch(r"\d{4}-\d{2}-\d{2}", desde.strip()):
                condiciones.append("fecha_emision >= ?")
                parametros.append(desde.strip())
            if re.fullmatch(r"\d{4}-\d{2}-\d{2}", hasta.strip()):
                condiciones.append("fecha_emision <= ?")
                parametros.append(hasta.strip())

            where = f"WHERE {' AND '.join(condiciones)}" if condiciones else ""
            params_tuple = tuple(parametros)

            total = int(
                conn.execute(
                    f"SELECT COUNT(*) FROM certificados {where}", params_tuple
                ).fetchone()[0]
            )
            rows = conn.execute(
                f"""
                SELECT id, consecutivo, fecha_emision, cliente_nombre,
                       correo_destino, metodo, equipo, ciclo,
                       codigo_formato, version_formato, fecha_version_formato,
                       estado_certificado, estado_correo,
                       detalle_correo, sha256_pdf
                FROM certificados {where}
                ORDER BY id DESC
                LIMIT ? OFFSET ?
                """,
                (*params_tuple, limite, desplazamiento),
            ).fetchall()
            return [dict(row) for row in rows], total

    def exportar_excel(self) -> Path:
        """Sincroniza el registro completo a salida/Registro_Auditoria.xlsx."""
        registros = self.listar(limit=50000)
        wb = Workbook()
        ws = wb.active
        ws.title = "Auditoria_Certificados"
        ws.append(COLUMNAS_AUDITORIA)

        header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
        header_font = Font(color="FFFFFF", bold=True)
        for cell in ws[1]:
            cell.fill = header_fill
            cell.font = header_font

        for r in reversed(registros):
            ws.append(
                [
                    r["id"],
                    r["consecutivo"],
                    r["created_at"],
                    r["fecha_emision"],
                    r["cliente_nombre"],
                    r["cliente_nit"],
                    r["correo_destino"],
                    r["correo_cc"],
                    r["metodo"],
                    r["equipo"],
                    r["ciclo"],
                    r["fecha_esterilizacion"],
                    r["fecha_vencimiento"],
                    r["estado_certificado"],
                    r["estado_correo"],
                    r["enviado_at"],
                    r["detalle_correo"],
                    r["pdf_path"],
                    r["sha256_pdf"],
                    r["motivo_anulacion"],
                    r["codigo_formato"],
                    r["version_formato"],
                    r["fecha_version_formato"],
                ]
            )

        widths = {
            "A": 6,
            "B": 14,
            "C": 20,
            "D": 14,
            "E": 34,
            "F": 16,
            "G": 28,
            "H": 24,
            "I": 10,
            "J": 18,
            "K": 10,
            "L": 18,
            "M": 18,
            "N": 18,
            "O": 18,
            "P": 20,
            "Q": 34,
            "R": 48,
            "S": 66,
            "T": 32,
            "U": 18,
            "V": 16,
            "W": 20,
        }
        for col, width in widths.items():
            ws.column_dimensions[col].width = width

        try:
            wb.save(self.excel_path)
        except PermissionError:
            # Si el usuario tiene el Excel abierto en ese momento, no interrumpimos la emisión;
            # los datos siguen seguros en SQLite y se sincronizarán en el próximo evento.
            pass
        return self.excel_path
