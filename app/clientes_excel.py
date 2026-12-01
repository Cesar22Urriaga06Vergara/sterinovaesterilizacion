from __future__ import annotations

import csv
import io
import re
import unicodedata
from dataclasses import dataclass
from pathlib import Path
from typing import Any

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill

EMAIL_RE = re.compile(r"^[^@\s]+@[^@\s]+\.[^@\s]+$")

COLUMNAS_CLIENTES = [
    "razon_social",
    "nit",
    "correo_principal",
    "correos_cc",
    "activo",
    "descripcion",
    "referencia",
    "empaque",
]


@dataclass(frozen=True)
class Cliente:
    razon_social: str
    nit: str
    correo_principal: str
    correos_cc: str
    activo: bool = True

    def to_dict(self) -> dict[str, str | bool]:
        return {
            "razon_social": self.razon_social,
            "nit": self.nit,
            "correo_principal": self.correo_principal,
            "correos_cc": self.correos_cc,
            "activo": self.activo,
        }


def normalizar_clave_texto(valor: object) -> str:
    """Normaliza texto para comparaciones sin tildes, mayúsculas ni espacios extra."""
    texto = str(valor or "").strip()
    texto = re.sub(r"\s+", " ", texto)
    sin_tildes = "".join(
        ch for ch in unicodedata.normalize("NFD", texto) if unicodedata.category(ch) != "Mn"
    )
    return sin_tildes.lower()


def _limpiar_texto(valor: object) -> str:
    return re.sub(r"\s+", " ", str(valor or "").strip())


def _aplicar_estilo_excel_clientes(ws: Any) -> None:
    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True)
    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font

    widths = {
        "A": 40,
        "B": 18,
        "C": 30,
        "D": 28,
        "E": 10,
        "F": 48,
        "G": 24,
        "H": 30,
    }
    for col, width in widths.items():
        ws.column_dimensions[col].width = width


def crear_plantilla_clientes(path: Path) -> None:
    """Crea un archivo clientes.xlsx de una sola hoja con las 8 columnas completas."""
    path.parent.mkdir(parents=True, exist_ok=True)
    wb = Workbook()
    ws = wb.active
    ws.title = "Clientes"
    ws.append(COLUMNAS_CLIENTES)
    ws.append(
        [
            "CLÍNICA EJEMPLO S.A.S.",
            "900123456-1",
            "calidad@ejemplo.com",
            "",
            "SI",
            "KIT QUIRÚRGICO ESTÁNDAR",
            "REF-001",
            "BOLSA PGM X 1 UND",
        ]
    )
    _aplicar_estilo_excel_clientes(ws)
    wb.save(path)
    wb.close()


def _deduplicar_materiales(items: list[dict[str, str]]) -> list[dict[str, str]]:
    vistos: set[tuple[str, str, str, str]] = set()
    resultado: list[dict[str, str]] = []
    for item in items:
        cliente = _limpiar_texto(item.get("cliente", ""))
        descripcion = _limpiar_texto(item.get("descripcion", ""))
        referencia = _limpiar_texto(item.get("referencia", ""))
        empaque = _limpiar_texto(item.get("empaque", ""))
        if not cliente or not descripcion:
            continue
        clave = (
            normalizar_clave_texto(cliente),
            normalizar_clave_texto(descripcion),
            normalizar_clave_texto(referencia),
            normalizar_clave_texto(empaque),
        )
        if clave in vistos:
            continue
        vistos.add(clave)
        resultado.append(
            {
                "cliente": cliente,
                "descripcion": descripcion,
                "referencia": referencia,
                "empaque": empaque,
            }
        )
    resultado.sort(
        key=lambda m: (
            normalizar_clave_texto(m["cliente"]),
            normalizar_clave_texto(m["descripcion"]),
            normalizar_clave_texto(m["referencia"]),
        )
    )
    return resultado


def guardar_clientes_en_excel(
    path: Path,
    items: list[dict[str, Any]],
    materiales: list[dict[str, str]] | None = None,
) -> Path:
    """Escribe clientes y sus materiales en una sola hoja de clientes.xlsx."""
    path.parent.mkdir(parents=True, exist_ok=True)
    if materiales is None:
        materiales = cargar_catalogo_materiales(path) if path.exists() else []
    materiales_limpios = _deduplicar_materiales(materiales)

    mats_por_cliente: dict[str, list[dict[str, str]]] = {}
    for mat in materiales_limpios:
        clave = normalizar_clave_texto(mat["cliente"])
        mats_por_cliente.setdefault(clave, []).append(mat)

    wb = Workbook()
    ws = wb.active
    ws.title = "Clientes"
    ws.append(COLUMNAS_CLIENTES)

    vistos_clientes: set[str] = set()
    for item in items:
        razon = _limpiar_texto(item.get("razon_social", ""))
        if not razon:
            continue
        clave = normalizar_clave_texto(razon)
        if clave in vistos_clientes:
            continue
        vistos_clientes.add(clave)
        nit = _limpiar_texto(item.get("nit", ""))
        correo = _limpiar_texto(item.get("correo_principal", ""))
        cc = _limpiar_texto(item.get("correos_cc", ""))
        activo = "SI" if item.get("activo", True) else "NO"

        mats = mats_por_cliente.get(clave, [])
        if mats:
            for mat in mats:
                ws.append(
                    [
                        razon,
                        nit,
                        correo,
                        cc,
                        activo,
                        mat["descripcion"],
                        mat["referencia"],
                        mat["empaque"],
                    ]
                )
        else:
            ws.append([razon, nit, correo, cc, activo, "", "", ""])

    _aplicar_estilo_excel_clientes(ws)
    wb.save(path)
    wb.close()
    return path


def _normalizar_header(valor: object) -> str:
    texto = normalizar_clave_texto(valor)
    return texto.replace(" ", "_")


def _es_activo(valor: object) -> bool:
    texto = str(valor or "SI").strip().upper()
    return texto not in {"NO", "0", "FALSE", "INACTIVO", "N"}


def _extraer_clientes_y_materiales_filas(
    rows: list[tuple[object, ...]],
) -> tuple[list[Cliente], list[dict[str, str]]]:
    if not rows:
        return [], []

    headers = [_normalizar_header(h) for h in rows[0]]
    idx = {name: i for i, name in enumerate(headers)}

    aliases_razon = ("razon_social", "cliente", "nombre", "nombre_cliente", "empresa")
    if not any(alias in idx for alias in aliases_razon):
        raise ValueError(
            "El archivo debe incluir la columna 'razon_social' o 'cliente' en la primera fila."
        )

    def get_val(row: tuple[object, ...], *aliases: str) -> str:
        for alias in aliases:
            pos = idx.get(alias)
            if pos is not None and pos < len(row) and row[pos] is not None:
                return _limpiar_texto(row[pos])
        return ""

    tiene_desc = any(a in idx for a in ("descripcion", "material", "producto", "item"))
    clientes_map: dict[str, Cliente] = {}
    materiales: list[dict[str, str]] = []

    for row in rows[1:]:
        razon = get_val(row, *aliases_razon)
        if not razon:
            continue
        activo_raw = get_val(row, "activo", "estado")
        if activo_raw and not _es_activo(activo_raw):
            continue
        nit = get_val(row, "nit", "documento", "identificacion")
        correo = get_val(row, "correo_principal", "correo", "email", "mail")
        cc = get_val(row, "correos_cc", "cc", "copia")

        clave = normalizar_clave_texto(razon)
        prev = clientes_map.get(clave)
        if prev is None:
            clientes_map[clave] = Cliente(
                razon_social=razon,
                nit=nit,
                correo_principal=correo,
                correos_cc=cc,
                activo=True,
            )
        else:
            clientes_map[clave] = Cliente(
                razon_social=prev.razon_social,
                nit=prev.nit or nit,
                correo_principal=prev.correo_principal or correo,
                correos_cc=prev.correos_cc or cc,
                activo=True,
            )

        if tiene_desc:
            desc = get_val(row, "descripcion", "material", "producto", "item")
            ref = get_val(row, "referencia", "ref", "codigo")
            emp = get_val(row, "empaque", "presentacion", "embalaje")
            if desc:
                materiales.append(
                    {
                        "cliente": clientes_map[clave].razon_social,
                        "descripcion": desc,
                        "referencia": ref,
                        "empaque": emp,
                    }
                )

    clientes = sorted(clientes_map.values(), key=lambda c: normalizar_clave_texto(c.razon_social))
    return clientes, _deduplicar_materiales(materiales)


def _extraer_workbook_completo(wb: Any) -> tuple[list[Cliente], list[dict[str, str]]]:
    if "Maestro" in wb.sheetnames:
        filas = wb["Maestro"].iter_rows(values_only=True)
        encabezados = {_normalizar_header(nombre): i for i, nombre in enumerate(next(filas, ()))}
        if "cliente_certificado_esterilizacion" in encabezados:
            origen = (
                "cliente_certificado_esterilizacion",
                "nit",
                "correo_principal_certificado_esterilizacion",
                "correos_cc_certificado_esterilizacion",
                "activo_ce",
                "descripcion",
                "referencia",
                "empaque",
            )
            faltantes = [campo for campo in (*origen, "en_ce") if campo not in encabezados]
            if faltantes:
                nombres = ", ".join(campo.replace("_", " ") for campo in faltantes)
                raise ValueError(f"Faltan columnas de Certificados en la hoja Maestro: {nombres}.")

            posiciones = [encabezados[campo] for campo in origen]
            filas_certificados: list[tuple[object, ...]] = [tuple(COLUMNAS_CLIENTES)]
            for fila in filas:
                en_ce = normalizar_clave_texto(fila[encabezados["en_ce"]])
                activo_ce = normalizar_clave_texto(fila[encabezados["activo_ce"]])
                if en_ce == "si" and activo_ce == "si":
                    filas_certificados.append(tuple(fila[posicion] for posicion in posiciones))
            return _extraer_clientes_y_materiales_filas(filas_certificados)

    hoja = wb["Clientes"] if "Clientes" in wb.sheetnames else wb.active
    rows = list(hoja.iter_rows(values_only=True))
    return _extraer_clientes_y_materiales_filas(rows)


def cargar_clientes(path: Path) -> list[Cliente]:
    """Lee clientes activos únicos desde datos/clientes.xlsx."""
    if not path.exists():
        crear_plantilla_clientes(path)

    wb = load_workbook(path, data_only=True)
    try:
        clientes, _ = _extraer_workbook_completo(wb)
        return clientes
    finally:
        wb.close()


def cargar_catalogo_materiales(path: Path) -> list[dict[str, str]]:
    """Lee el catálogo de materiales únicos (cliente, descripcion, referencia, empaque)."""
    if not path.exists():
        crear_plantilla_clientes(path)

    wb = load_workbook(path, data_only=True)
    try:
        _, materiales = _extraer_workbook_completo(wb)
        return materiales
    finally:
        wb.close()


def agrupar_materiales_por_cliente(
    materiales: list[dict[str, str]],
) -> dict[str, list[dict[str, str]]]:
    """Agrupa materiales por clave normalizada de cliente para autocompletado instantáneo."""
    agrupado: dict[str, list[dict[str, str]]] = {}
    for mat in materiales:
        clave = normalizar_clave_texto(mat.get("cliente", ""))
        if not clave:
            continue
        agrupado.setdefault(clave, []).append(
            {
                "descripcion": mat.get("descripcion", ""),
                "referencia": mat.get("referencia", ""),
                "empaque": mat.get("empaque", ""),
            }
        )
    return agrupado


def _leer_csv_filas(contenido: bytes) -> list[tuple[object, ...]]:
    texto = ""
    for enc in ("utf-8-sig", "utf-8", "latin-1"):
        try:
            texto = contenido.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    if not texto.strip():
        return []
    muestra = texto[:4096]
    delimitador = ";" if muestra.count(";") > muestra.count(",") else ","
    reader = csv.reader(io.StringIO(texto), delimiter=delimitador)
    return [tuple(row) for row in reader if any(str(c).strip() for c in row)]


def importar_archivo_clientes_excel(
    contenido: bytes,
    destino: Path,
    nombre_archivo: str = "",
) -> list[Cliente]:
    """Importa un archivo .xlsx o .csv de clientes/materiales en una sola hoja, conservando NIT y correos."""
    if not contenido:
        raise ValueError("El archivo seleccionado está vacío.")

    es_xlsx = len(contenido) >= 4 and contenido.startswith(b"PK\x03\x04")
    es_csv = nombre_archivo.lower().endswith(".csv") and not es_xlsx

    if es_xlsx:
        try:
            wb = load_workbook(io.BytesIO(contenido), data_only=True)
        except Exception as exc:
            raise ValueError("No se pudo abrir el archivo Excel (.xlsx).") from exc
        try:
            nuevos_clientes, nuevos_materiales = _extraer_workbook_completo(wb)
        finally:
            wb.close()
    elif es_csv:
        filas = _leer_csv_filas(contenido)
        nuevos_clientes, nuevos_materiales = _extraer_clientes_y_materiales_filas(filas)
    else:
        raise ValueError("El archivo seleccionado no es un libro de Excel (.xlsx) o CSV válido.")

    if not nuevos_clientes:
        raise ValueError("El archivo no contiene ningún cliente activo.")

    existentes_map: dict[str, Cliente] = {}
    materiales_existentes: list[dict[str, str]] = []
    if destino.exists():
        try:
            for c in cargar_clientes(destino):
                existentes_map[normalizar_clave_texto(c.razon_social)] = c
            materiales_existentes = cargar_catalogo_materiales(destino)
        except Exception:
            pass

    combinados: dict[str, dict[str, Any]] = {}
    for c in nuevos_clientes:
        clave = normalizar_clave_texto(c.razon_social)
        prev = existentes_map.get(clave)
        combinados[clave] = {
            "razon_social": c.razon_social,
            "nit": c.nit or (prev.nit if prev else ""),
            "correo_principal": c.correo_principal or (prev.correo_principal if prev else ""),
            "correos_cc": c.correos_cc or (prev.correos_cc if prev else ""),
            "activo": True,
        }

    materiales_finales = (
        _deduplicar_materiales(materiales_existentes + nuevos_materiales)
        if nuevos_materiales
        else materiales_existentes
    )

    lista_final = sorted(combinados.values(), key=lambda item: normalizar_clave_texto(item["razon_social"]))
    guardar_clientes_en_excel(destino, lista_final, materiales=materiales_finales)
    return [
        Cliente(
            razon_social=item["razon_social"],
            nit=item["nit"],
            correo_principal=item["correo_principal"],
            correos_cc=item["correos_cc"],
            activo=True,
        )
        for item in lista_final
    ]


def validar_correos(lista_correos: str) -> list[str]:
    """Separa correos por coma o punto y coma y valida su formato básico."""
    if not lista_correos or not lista_correos.strip():
        return []
    partes = [p.strip() for p in re.split(r"[;,]+", lista_correos) if p.strip()]
    invalidos = [p for p in partes if not EMAIL_RE.match(p)]
    if invalidos:
        raise ValueError(f"Correo(s) con formato inválido: {', '.join(invalidos)}")
    return partes
