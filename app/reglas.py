from __future__ import annotations

import calendar
import copy
import json
import re
from datetime import date
from pathlib import Path
from typing import Any

PARAMETER_LABELS: dict[str, str] = {
    "temperatura": "Temperatura",
    "humedad": "Humedad relativa",
    "presion": "Presión",
    "tiempo_exposicion": "Tiempo de exposición",
    "tiempo_aireacion": "Aireación",
    "tiempo_secado": "Tiempo de secado",
    "humedad_presion": "Humedad/Presión",
}

DEFAULT_PROTOCOLOS: dict[str, Any] = {
    "firmantes_defecto": {
        "elaborado_por": {"nombre": "", "cargo": "Auxiliar de Calidad"},
        "verificado_por": {"nombre": "", "cargo": "Analista de Calidad"},
        "aprobado_por": {"nombre": "", "cargo": "Director Técnico"},
    },
    "monitoreo_defecto": {
        "control_biologico": "NO SE OBSERVA CRECIMIENTO",
        "criterio_biologico": "CUMPLE",
        "control_quimico": "CAMBIO DE COLOR",
        "criterio_quimico": "CUMPLE",
    },
    "correo_config": {
        "cuenta_remitente": "",
        "cc_institucional": "",
    },
    "equipos": {
        "ETO": ["Autoclave EtO 1", "Autoclave EtO 2"],
        "VAPOR": ["Autoclave Vapor 1"],
    },
    "protocolos": {
        "ETO": [
            {
                "parametro": "temperatura",
                "label": "Temperatura",
                "unidad": "°C",
                "opciones": ["Rango 50 - 60", "Rango 34 - 40", "Rango 17 - 23"],
                "aplicable": True,
            },
            {
                "parametro": "humedad",
                "label": "Humedad relativa",
                "unidad": "%HR",
                "opciones": ["Rango 30 - 80"],
                "aplicable": True,
            },
            {
                "parametro": "presion",
                "label": "Presión",
                "unidad": "kPa",
                "opciones": ["Rango -10 a -4"],
                "aplicable": True,
            },
            {
                "parametro": "tiempo_exposicion",
                "label": "Tiempo de exposición",
                "unidad": "min",
                "opciones": ["180 min", "360 min", "720 min"],
                "aplicable": True,
            },
            {
                "parametro": "tiempo_aireacion",
                "label": "Aireación",
                "unidad": "h",
                "opciones": ["Rango 9 - 20"],
                "aplicable": True,
            },
        ],
        "VAPOR": [
            {
                "parametro": "temperatura",
                "label": "Temperatura",
                "unidad": "°C",
                "opciones": ["134 +/- 2°C", "121 +/- 2°C"],
                "aplicable": True,
            },
            {
                "parametro": "tiempo_exposicion",
                "label": "Tiempo de exposición",
                "unidad": "min",
                "opciones": ["Rango 7 a 10 min", "Rango 10 a 20 min", "Rango 20 a 30 min"],
                "aplicable": True,
            },
            {
                "parametro": "tiempo_secado",
                "label": "Tiempo de secado",
                "unidad": "min",
                "opciones": ["Rango 10 a 20 min", "Rango 21 a 40 min"],
                "aplicable": True,
            },
        ],
    },
}

PARAMETROS_POR_METODO: dict[str, list[str]] = {
    "ETO": [
        "temperatura",
        "humedad",
        "presion",
        "tiempo_exposicion",
        "tiempo_aireacion",
    ],
    "VAPOR": [
        "temperatura",
        "tiempo_exposicion",
        "tiempo_secado",
    ],
}


def fecha_vencimiento(fecha_iso: str, vigencia_meses: int) -> str:
    """Suma meses civiles y ajusta al último día si el mes es más corto."""
    if type(vigencia_meses) is not int or vigencia_meses < 1:
        raise ValueError("La vigencia debe ser un número entero de meses mayor que cero")
    if not isinstance(fecha_iso, str) or not re.fullmatch(r"\d{4}-\d{2}-\d{2}", fecha_iso):
        raise ValueError("Se requiere fecha_esterilizacion válida (YYYY-MM-DD)")
    year, month, day = (int(part) for part in fecha_iso.split("-"))
    date(year, month, day)
    years, month_index = divmod(month - 1 + vigencia_meses, 12)
    target_year = year + years
    if target_year > date.max.year:
        raise ValueError("La vigencia supera el año máximo de vencimiento (9999)")
    target_month = month_index + 1
    max_day = calendar.monthrange(target_year, target_month)[1]
    target_day = min(day, max_day)
    return date(target_year, target_month, target_day).isoformat()


def formatear_fecha_co(valor: str | None) -> str:
    if not valor:
        return "—"
    match = re.fullmatch(r"(\d{4})-(\d{2})-(\d{2})", str(valor).strip())
    if match:
        return f"{match.group(3)}/{match.group(2)}/{match.group(1)}"
    return str(valor)


def extraer_numero_resultado(valor: str) -> float:
    """Extrae el valor numérico de un resultado como '70%', '55', '-5', '180 min'."""
    limpio = str(valor or "").strip().replace(",", ".")
    match = re.match(r"^\s*(-?\d+(?:\.\d+)?)\s*(?:%|°c|min|h|kpa)?\s*$", limpio, flags=re.IGNORECASE)
    if not match:
        raise ValueError("Debe ser un número válido")
    return float(match.group(1))


def en_rango(value: float, especificacion: str) -> bool:
    """Valida si un valor numérico cumple la especificación (ej. 'Rango 50 - 60', '134 +/- 2°C', '180 min')."""
    texto = (especificacion or "").strip()
    if not texto:
        return False

    rango = re.match(
        r"^Rango\s+(-?\d+(?:\.\d+)?)\s*(?:a\s+|-\s*)(-?\d+(?:\.\d+)?)",
        texto,
        flags=re.IGNORECASE,
    )
    if rango:
        low, high = float(rango.group(1)), float(rango.group(2))
        if low > high:
            low, high = high, low
        return low <= value <= high

    numbers = [float(n) for n in re.findall(r"-?\d+(?:\.\d+)?", texto)]
    if "+/-" in texto or "±" in texto:
        return len(numbers) >= 2 and abs(value - numbers[0]) <= abs(numbers[1])
    if re.match(r"^Rango\s+", texto, flags=re.IGNORECASE) and len(numbers) >= 2:
        low, high = min(numbers[0], numbers[1]), max(numbers[0], numbers[1])
        return low <= value <= high
    return len(numbers) == 1 and value == numbers[0]


def cargar_protocolos(path: Path) -> dict[str, Any]:
    if not path.exists():
        guardar_protocolos(path, DEFAULT_PROTOCOLOS)
        return copy.deepcopy(DEFAULT_PROTOCOLOS)
    with path.open("r", encoding="utf-8") as fh:
        data = json.load(fh)
    # Migrar automáticamente si tiene los rangos antiguos de ejemplo ("Rango 37 a 55")
    eto_list = (data.get("protocolos") or {}).get("ETO") or []
    if eto_list and "Rango 37 a 55" in (eto_list[0].get("opciones") or []):
        data["protocolos"] = copy.deepcopy(DEFAULT_PROTOCOLOS["protocolos"])
        data["monitoreo_defecto"] = copy.deepcopy(DEFAULT_PROTOCOLOS["monitoreo_defecto"])
        guardar_protocolos(path, data)
    if "monitoreo_defecto" not in data:
        data["monitoreo_defecto"] = copy.deepcopy(DEFAULT_PROTOCOLOS["monitoreo_defecto"])
    if "correo_config" not in data:
        data["correo_config"] = copy.deepcopy(DEFAULT_PROTOCOLOS["correo_config"])
    return data


def guardar_protocolos(path: Path, data: dict[str, Any]) -> dict[str, Any]:
    """Valida y persiste la configuración de protocolos, equipos, firmantes y monitoreo."""
    if not isinstance(data, dict):
        raise ValueError("El formato de protocolos es inválido")

    firmantes_in = data.get("firmantes_defecto") or {}
    firmantes_out: dict[str, dict[str, str]] = {}
    for rol, default_info in DEFAULT_PROTOCOLOS["firmantes_defecto"].items():
        item = firmantes_in.get(rol) if isinstance(firmantes_in, dict) else {}
        if not isinstance(item, dict):
            item = {}
        firmantes_out[rol] = {
            "nombre": str(item.get("nombre", default_info["nombre"])).strip()[:120],
            "cargo": str(item.get("cargo", default_info["cargo"])).strip()[:120],
        }

    monitoreo_in = data.get("monitoreo_defecto") or {}
    if not isinstance(monitoreo_in, dict):
        monitoreo_in = {}
    monitoreo_out = {
        "control_biologico": str(
            monitoreo_in.get("control_biologico", "NO SE OBSERVA CRECIMIENTO")
        ).strip()[:120]
        or "NO SE OBSERVA CRECIMIENTO",
        "criterio_biologico": (
            "NO CUMPLE"
            if str(monitoreo_in.get("criterio_biologico", "CUMPLE")).strip().upper() == "NO CUMPLE"
            else "CUMPLE"
        ),
        "control_quimico": str(
            monitoreo_in.get("control_quimico", "CAMBIO DE COLOR")
        ).strip()[:120]
        or "CAMBIO DE COLOR",
        "criterio_quimico": (
            "NO CUMPLE"
            if str(monitoreo_in.get("criterio_quimico", "CUMPLE")).strip().upper() == "NO CUMPLE"
            else "CUMPLE"
        ),
    }

    equipos_in = data.get("equipos") or {}
    equipos_out: dict[str, list[str]] = {}
    for metodo in ("ETO", "VAPOR"):
        raw_list = equipos_in.get(metodo) if isinstance(equipos_in, dict) else []
        if isinstance(raw_list, str):
            raw_list = [x.strip() for x in raw_list.split(",") if x.strip()]
        elif isinstance(raw_list, list):
            raw_list = [str(x).strip() for x in raw_list if str(x).strip()]
        else:
            raw_list = []
        equipos_out[metodo] = raw_list or copy.deepcopy(DEFAULT_PROTOCOLOS["equipos"][metodo])

    protocolos_in = data.get("protocolos") or {}
    if not isinstance(protocolos_in, dict):
        raise ValueError("Falta la sección 'protocolos'")

    protocolos_out: dict[str, list[dict[str, Any]]] = {}
    for metodo in ("ETO", "VAPOR"):
        filas_in = protocolos_in.get(metodo)
        if not isinstance(filas_in, list) or not filas_in:
            filas_in = DEFAULT_PROTOCOLOS["protocolos"][metodo]
        filas_limpias: list[dict[str, Any]] = []
        for fila in filas_in:
            if not isinstance(fila, dict):
                continue
            param = str(fila.get("parametro", "")).strip()
            if not param:
                continue
            label = str(fila.get("label") or PARAMETER_LABELS.get(param, param)).strip()
            unidad_raw = fila.get("unidad")
            unidad = str(unidad_raw).strip() if unidad_raw not in (None, "") else None
            aplicable = bool(fila.get("aplicable", True))
            opciones_raw = fila.get("opciones") or []
            if isinstance(opciones_raw, str):
                opciones = [op.strip() for op in opciones_raw.split(",") if op.strip()]
            elif isinstance(opciones_raw, list):
                opciones = [str(op).strip() for op in opciones_raw if str(op).strip()]
            else:
                opciones = []
            if aplicable and not opciones:
                raise ValueError(f"El parámetro '{label}' ({metodo}) debe tener al menos una especificación")
            filas_limpias.append(
                {
                    "parametro": param,
                    "label": label,
                    "unidad": unidad,
                    "opciones": opciones,
                    "aplicable": aplicable,
                }
            )
        if not filas_limpias:
            raise ValueError(f"El protocolo {metodo} debe tener parámetros configurados")
        protocolos_out[metodo] = filas_limpias

    correo_in = data.get("correo_config") or {}
    if not isinstance(correo_in, dict):
        correo_in = {}
    correo_out = {
        "cuenta_remitente": str(correo_in.get("cuenta_remitente", "")).strip()[:160],
        "cc_institucional": str(correo_in.get("cc_institucional", "")).strip()[:300],
    }

    normalizado = {
        "firmantes_defecto": firmantes_out,
        "monitoreo_defecto": monitoreo_out,
        "correo_config": correo_out,
        "equipos": equipos_out,
        "protocolos": protocolos_out,
    }
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", encoding="utf-8") as fh:
        json.dump(normalizado, fh, ensure_ascii=False, indent=2)
    return normalizado


def _fila_no_aplica(fila_def: dict[str, Any]) -> dict[str, Any]:
    parametro = fila_def.get("parametro", "")
    opciones = [str(op).strip() for op in (fila_def.get("opciones") or []) if str(op).strip()]
    return {
        "parametro": parametro,
        "label": fila_def.get("label") or PARAMETER_LABELS.get(parametro, parametro),
        "unidad": fila_def.get("unidad"),
        "opciones": opciones or ["N/A"],
        "tiene_selector": len(opciones) > 1,
        "especificacion": "N/A",
        "seleccionada": "",
        "resultado": "N/A",
        "criterio": "N/A",
        "activo": False,
    }


def preparar_informacion_tecnica(
    metodo: str,
    protocolos_data: dict[str, Any],
    entradas_parametros: dict[str, dict[str, Any]],
) -> dict[str, Any]:
    """Construye las tablas ETO y VAPOR con sus opciones para el formato oficial y valida el método activo."""
    metodo_norm = (metodo or "").strip().upper()
    if metodo_norm not in ("ETO", "VAPOR"):
        raise ValueError("El método debe ser ETO o VAPOR")

    protocolos_map = protocolos_data.get("protocolos", {})
    filas_eto_def = protocolos_map.get("ETO") or DEFAULT_PROTOCOLOS["protocolos"]["ETO"]
    filas_vapor_def = protocolos_map.get("VAPOR") or DEFAULT_PROTOCOLOS["protocolos"]["VAPOR"]

    # Solo consideramos las filas aplicables para que VAPOR tenga sus 3 filas oficiales
    filas_eto_aplicables = [f for f in filas_eto_def if f.get("aplicable", True)]
    filas_vapor_aplicables = [f for f in filas_vapor_def if f.get("aplicable", True)]

    tablas: dict[str, list[dict[str, Any]]] = {
        "ETO": [_fila_no_aplica(f) for f in filas_eto_aplicables],
        "VAPOR": [_fila_no_aplica(f) for f in filas_vapor_aplicables],
    }

    filas_protocolo = filas_eto_aplicables if metodo_norm == "ETO" else filas_vapor_aplicables
    filas_activas: list[dict[str, Any]] = []

    for fila in filas_protocolo:
        param = fila["parametro"]
        opciones = [str(op).strip() for op in (fila.get("opciones") or []) if str(op).strip()]
        entrada = entradas_parametros.get(param, {})
        especificacion = str(entrada.get("especificacion", "")).strip()
        if not especificacion and opciones:
            especificacion = opciones[0]
        if especificacion and opciones and especificacion not in opciones:
            opciones = [especificacion, *opciones]

        resultado_raw = str(entrada.get("resultado", "")).strip()
        if resultado_raw == "" or resultado_raw.upper() == "N/A":
            filas_activas.append(
                {
                    "parametro": param,
                    "label": fila.get("label") or PARAMETER_LABELS.get(param, param),
                    "unidad": fila.get("unidad"),
                    "opciones": opciones or [especificacion or "N/A"],
                    "tiene_selector": len(opciones) > 1,
                    "especificacion": especificacion or "N/A",
                    "seleccionada": especificacion if len(opciones) > 1 else "",
                    "resultado": "N/A",
                    "criterio": "N/A",
                    "activo": True,
                }
            )
            continue

        try:
            resultado_num = extraer_numero_resultado(resultado_raw)
        except ValueError as exc:
            raise ValueError(
                f"El resultado de '{fila.get('label', param)}' debe ser numérico"
            ) from exc

        criterio_manual = str(entrada.get("criterio", "")).strip().upper()
        if criterio_manual in {"CUMPLE", "NO_CUMPLE", "NO CUMPLE", "N/A"}:
            criterio = (
                "NO CUMPLE"
                if criterio_manual in {"NO_CUMPLE", "NO CUMPLE"}
                else criterio_manual
            )
        else:
            criterio = "CUMPLE" if en_rango(resultado_num, especificacion) else "NO CUMPLE"

        valor_limpio: int | float = (
            int(resultado_num) if resultado_num.is_integer() else resultado_num
        )
        # En humedad relativa o si el usuario escribió %, conservamos el símbolo % como en el formato oficial (ej. 70%)
        if param == "humedad" or "%" in resultado_raw:
            resultado_mostrar: str | int | float = f"{valor_limpio}%"
        else:
            resultado_mostrar = valor_limpio

        filas_activas.append(
            {
                "parametro": param,
                "label": fila.get("label") or PARAMETER_LABELS.get(param, param),
                "unidad": fila.get("unidad"),
                "opciones": opciones or [especificacion],
                "tiene_selector": len(opciones) > 1,
                "especificacion": especificacion,
                "seleccionada": especificacion,
                "resultado": resultado_mostrar,
                "criterio": criterio,
                "activo": True,
            }
        )

    tablas[metodo_norm] = filas_activas
    return {
        "metodo": metodo_norm,
        "tablas": tablas,
    }
