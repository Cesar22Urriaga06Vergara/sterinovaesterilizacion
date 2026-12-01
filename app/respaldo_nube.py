import hashlib
import io
import json
import re
import zipfile


TABLAS = (
    "app_estado", "ajustes_consecutivo", "certificados", "control_formato_revisiones",
    "clientes_locales", "firmas_config",
)
LIMITE_ZIP = 3_900_000
LIMITE_DATOS = 32_000_000


def imagenes_referenciadas(tablas):
    identificadores = {fila["nombre_archivo"] for fila in tablas["firmas_config"]}
    for registro in tablas["certificados"]:
        snapshot = json.loads(registro["snapshot_json"])
        identificadores.update(imagen["nombre_archivo"] for imagen in snapshot.get("firmas", {}).values())
    if any(not re.fullmatch(r"[a-f0-9]{64}\.(?:png|jpg)", id_) for id_ in identificadores):
        raise ValueError("Hay un identificador de imagen inválido en el respaldo.")
    return identificadores


def empaquetar_respaldo(tablas, sellos):
    contenido = io.BytesIO()
    with zipfile.ZipFile(contenido, "w", compression=zipfile.ZIP_DEFLATED) as zip_:
        texto = json.dumps({"version": 1, "tablas": tablas}, ensure_ascii=False, default=str).encode()
        if len(texto) > LIMITE_DATOS:
            raise ValueError("El respaldo supera el tamaño admitido.")
        zip_.writestr("respaldo.json", texto)
        total = len(texto)
        for id_ in sorted(imagenes_referenciadas(tablas)):
            if sellos is None:
                raise ValueError("Configura R2 para incluir las imágenes del respaldo.")
            imagen = sellos.leer(id_)
            total += len(imagen)
            if total > LIMITE_DATOS or contenido.tell() > LIMITE_ZIP:
                raise ValueError("El respaldo supera el tamaño admitido para descargarlo.")
            zip_.writestr(f"imagenes/{id_}", imagen)
    if contenido.tell() > LIMITE_ZIP:
        raise ValueError("El respaldo supera el límite de descarga de Vercel.")
    contenido.seek(0)
    return contenido


def leer_respaldo(contenido):
    try:
        with zipfile.ZipFile(io.BytesIO(contenido)) as zip_:
            nombres = zip_.namelist()
            if len(set(nombres)) != len(nombres) or sum(f.file_size for f in zip_.infolist()) > LIMITE_DATOS:
                raise ValueError("El respaldo supera el tamaño admitido o tiene entradas duplicadas.")
            datos = json.loads(zip_.read("respaldo.json"))
            tablas = datos["tablas"]
            if datos["version"] != 1 or set(tablas) != set(TABLAS):
                raise ValueError("El respaldo no tiene el formato de la edición en línea.")
            if any(not isinstance(filas, list) or any(not isinstance(fila, dict) for fila in filas)
                   for filas in tablas.values()):
                raise ValueError("El respaldo contiene tablas inválidas.")
            ids = imagenes_referenciadas(tablas)
            if set(nombres) != {"respaldo.json", *(f"imagenes/{id_}" for id_ in ids)}:
                raise ValueError("Los archivos de imagen del respaldo no están completos.")
            imagenes = {}
            for id_ in ids:
                archivo = zip_.getinfo(f"imagenes/{id_}")
                if archivo.file_size > 2 * 1024 * 1024:
                    raise ValueError("Una imagen supera el tamaño permitido.")
                imagen = zip_.read(archivo)
                if hashlib.sha256(imagen).hexdigest() != id_.split(".")[0]:
                    raise ValueError("Una imagen del respaldo no coincide con su identificador.")
                imagenes[id_] = imagen
            return tablas, imagenes
    except (zipfile.BadZipFile, KeyError, TypeError, AttributeError, UnicodeError) as exc:
        raise ValueError("Selecciona un ZIP válido generado por la edición en línea.") from exc
