import json
import os
import re
import smtplib
import ssl
from email.message import EmailMessage
from urllib.request import Request, urlopen

from app.clientes_excel import validar_correos
from app.correo_service import construir_asunto_y_cuerpo


def configurar_pdf():
    cuenta = os.getenv("CF_BROWSER_ACCOUNT_ID", "")
    token = os.getenv("CF_BROWSER_TOKEN", "")
    if not re.fullmatch(r"[0-9a-f]{32}", cuenta) or not token:
        return None

    def renderizar(html):
        solicitud = Request(
            f"https://api.cloudflare.com/client/v4/accounts/{cuenta}/browser-rendering/pdf",
            data=json.dumps({
                "html": html,
                "setJavaScriptEnabled": False,
                "pdfOptions": {"printBackground": True, "preferCSSPageSize": True},
            }).encode(),
            headers={"Authorization": f"Bearer {token}", "Content-Type": "application/json"},
        )
        with urlopen(solicitud, timeout=12) as resultado:
            pdf = resultado.read(2_800_001)
        if len(pdf) > 2_800_000 or not pdf.startswith(b"%PDF-"):
            raise ValueError("El servicio no devolvió un PDF válido dentro del tamaño permitido.")
        return pdf

    return renderizar


def configurar_smtp():
    remitente = os.getenv("SMTP_USER", "")
    clave = os.getenv("SMTP_PASSWORD", "")
    host = os.getenv("SMTP_HOST", "")
    prueba = os.getenv("SMTP_TEST_TO", "").strip().casefold()
    if not remitente or not clave or not host:
        return remitente, None

    def enviar(mensaje):
        if prueba and (mensaje["To"].casefold() != prueba or mensaje["Cc"]):
            raise ValueError("El SMTP de prueba solo permite enviar a la dirección autorizada, sin copias.")
        with smtplib.SMTP_SSL(
            host, int(os.getenv("SMTP_PORT", "465")), timeout=8,
            context=ssl.create_default_context(),
        ) as smtp:
            smtp.login(remitente, clave)
            return smtp.send_message(mensaje)

    return remitente, enviar


def preparar_mensaje(item, destinatario, copia, remitente, pdf, nombre_pdf):
    para = validar_correos(destinatario)
    if not para:
        raise ValueError("Ingresa un correo de destino válido.")
    cc = validar_correos(copia)
    asunto, cuerpo = construir_asunto_y_cuerpo(
        consecutivo=item["consecutivo"], cliente_nombre=item["cliente_nombre"],
        metodo=item["metodo"], ciclo=item["ciclo"],
    )
    mensaje = EmailMessage()
    mensaje["Subject"] = " ".join(asunto.splitlines())
    mensaje["To"] = ", ".join(para)
    if remitente:
        mensaje["From"] = remitente
    if cc:
        mensaje["Cc"] = ", ".join(cc)
    mensaje.set_content(cuerpo)
    mensaje.add_attachment(pdf, maintype="application", subtype="pdf", filename=nombre_pdf)
    return mensaje
