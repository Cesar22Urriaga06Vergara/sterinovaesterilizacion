import hashlib
import os
import re


class SellosR2:
    def __init__(self, cliente, bucket):
        self.cliente = cliente
        self.bucket = bucket

    def guardar(self, identificador, contenido):
        self.cliente.put_object(
            Bucket=self.bucket, Key=f"sellos/{identificador}", Body=contenido,
            ContentType="image/png" if identificador.endswith(".png") else "image/jpeg",
        )

    def leer(self, identificador):
        if not re.fullmatch(r"[a-f0-9]{64}\.(?:png|jpg)", identificador):
            raise ValueError("Identificador de sello inválido")
        respuesta = self.cliente.get_object(Bucket=self.bucket, Key=f"sellos/{identificador}")
        flujo = respuesta["Body"]
        try:
            contenido = flujo.read(2 * 1024 * 1024 + 1)
        finally:
            flujo.close()
        if len(contenido) > 2 * 1024 * 1024 or hashlib.sha256(contenido).hexdigest() != identificador.split(".")[0]:
            raise ValueError("La imagen del sello no coincide con su identificador")
        return contenido


def configurar_sellos():
    claves = ("R2_ACCOUNT_ID", "R2_BUCKET", "R2_ACCESS_KEY_ID", "R2_SECRET_ACCESS_KEY")
    cuenta, bucket, acceso, secreto = (os.getenv(clave, "") for clave in claves)
    if not any((cuenta, bucket, acceso, secreto)):
        return None
    if not all((cuenta, bucket, acceso, secreto)) or not re.fullmatch(r"[a-f0-9]{32}", cuenta):
        raise RuntimeError("Configuración de Cloudflare R2 incompleta o inválida")
    import boto3
    from botocore.config import Config

    cliente = boto3.client(
        "s3", endpoint_url=f"https://{cuenta}.r2.cloudflarestorage.com", region_name="auto",
        aws_access_key_id=acceso, aws_secret_access_key=secreto,
        config=Config(connect_timeout=4, read_timeout=6, retries={"total_max_attempts": 2}),
    )
    return SellosR2(cliente, bucket)
