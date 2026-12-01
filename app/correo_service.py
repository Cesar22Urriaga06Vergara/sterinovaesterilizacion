from __future__ import annotations

import json
import subprocess
import tempfile
from dataclasses import dataclass
from pathlib import Path

from app.clientes_excel import validar_correos
from app.config import AppConfig


@dataclass(frozen=True)
class ResultadoEnvio:
    estado: str  # ENVIADO | BORRADOR_OUTLOOK | SOLO_GUARDADO | ERROR
    detalle: str


OUTLOOK_PS_SCRIPT = r"""
param([Parameter(Mandatory=$true)][string]$PayloadPath)
$ErrorActionPreference = 'Stop'
$data = Get-Content -LiteralPath $PayloadPath -Raw -Encoding UTF8 | ConvertFrom-Json

try {
    $outlook = New-Object -ComObject Outlook.Application
} catch {
    throw "No se pudo conectar con Outlook clasico de escritorio. Verifica que Outlook clasico este instalado y configurado. Detalle: $($_.Exception.Message)"
}

$mail = $outlook.CreateItem(0)
if ($data.from_account) {
    $targetAccount = ([string]$data.from_account).Trim().ToLowerInvariant()
    $matchedAccount = $null
    $availableAccounts = @()
    foreach ($acc in $outlook.Session.Accounts) {
        if ($acc.SmtpAddress) {
            $availableAccounts += $acc.SmtpAddress
            if ($acc.SmtpAddress.ToLowerInvariant() -eq $targetAccount) {
                $matchedAccount = $acc
            }
        }
    }
    if ($null -eq $matchedAccount) {
        $listaCuentas = if ($availableAccounts.Count -gt 0) { $availableAccounts -join ", " } else { "ninguna detectada" }
        throw "La cuenta remitente '$($data.from_account)' no esta configurada en Outlook clasico. Cuentas disponibles en Outlook: $listaCuentas. Agregala en Outlook (Archivo -> Agregar cuenta) o actualiza la cuenta en Control de Formato."
    }
    $mail.SendUsingAccount = $matchedAccount
}
$mail.To = [string]$data.to
if ($data.cc) {
    $mail.CC = [string]$data.cc
}
$mail.Subject = [string]$data.subject
$mail.Body = [string]$data.body
$mail.Attachments.Add([string]$data.attachment) | Out-Null

if ($data.send -eq $true) {
    $mail.Send()
    Write-Output "SENT"
} else {
    $mail.Save()
    $mail.Display($false)
    Write-Output "DRAFT"
}
"""


def construir_asunto_y_cuerpo(
    *,
    consecutivo: str,
    cliente_nombre: str,
    metodo: str,
    ciclo: str,
) -> tuple[str, str]:
    asunto = f"Certificado de Esterilización {consecutivo} - {cliente_nombre}"
    cuerpo = (
        f"Cordial saludo,\n\n"
        f"Adjuntamos el Certificado de Esterilización {consecutivo} correspondiente a "
        f"{cliente_nombre} (Método: {metodo}, Ciclo: {ciclo or 'N/A'}).\n\n"
        f"Quedamos atentos a cualquier inquietud.\n\n"
        f"Cordialmente,\n"
        f"Área de Calidad - Sterinova"
    )
    return asunto, cuerpo


def enviar_por_outlook_desktop(
    *,
    para: list[str],
    cc: list[str],
    asunto: str,
    cuerpo: str,
    pdf_path: Path,
    enviar_directo: bool,
    cuenta_remitente: str = "",
) -> ResultadoEnvio:
    if not pdf_path.exists():
        raise FileNotFoundError(f"No existe el PDF adjunto: {pdf_path}")

    payload = {
        "to": "; ".join(para),
        "cc": "; ".join(cc),
        "subject": asunto,
        "body": cuerpo,
        "attachment": str(pdf_path.resolve()),
        "send": bool(enviar_directo),
        "from_account": (cuenta_remitente or "").strip(),
    }

    with tempfile.TemporaryDirectory(prefix="sterinova_mail_") as tmp_dir:
        tmp = Path(tmp_dir)
        payload_file = tmp / "payload.json"
        ps_file = tmp / "send_outlook.ps1"
        payload_file.write_text(json.dumps(payload, ensure_ascii=False), encoding="utf-8")
        ps_file.write_text(OUTLOOK_PS_SCRIPT, encoding="utf-8")

        result = subprocess.run(
            [
                "powershell",
                "-NoProfile",
                "-ExecutionPolicy",
                "Bypass",
                "-File",
                str(ps_file),
                "-PayloadPath",
                str(payload_file),
            ],
            capture_output=True,
            text=True,
            timeout=45,
            check=False,
        )

    if result.returncode != 0:
        err = (result.stderr or result.stdout or "Error desconocido en Outlook").strip()
        return ResultadoEnvio(estado="ERROR", detalle=err)

    esperado = "SENT" if enviar_directo else "DRAFT"
    if esperado not in result.stdout.splitlines():
        return ResultadoEnvio(estado="ERROR", detalle="Outlook no confirmó la operación.")

    if enviar_directo:
        return ResultadoEnvio(
            estado="ENVIADO",
            detalle=f"Enviado automáticamente vía Outlook clásico a {', '.join(para)}",
        )
    return ResultadoEnvio(
        estado="BORRADOR_OUTLOOK",
        detalle=f"Borrador guardado y abierto en Outlook clásico para {', '.join(para)}",
    )


def despachar_certificado(
    *,
    config: AppConfig,
    modo: str,
    correo_destino: str,
    correo_cc: str,
    consecutivo: str,
    cliente_nombre: str,
    metodo: str,
    ciclo: str,
    pdf_path: Path,
    cuenta_remitente: str = "",
    cc_institucional: str = "",
) -> ResultadoEnvio:
    modo_norm = (modo or config.correo_modo).strip().lower()
    if modo_norm == "solo_guardar":
        return ResultadoEnvio(
            estado="SOLO_GUARDADO",
            detalle="PDF archivado localmente sin envío de correo.",
        )

    para = validar_correos(correo_destino)
    if not para:
        return ResultadoEnvio(
            estado="ERROR",
            detalle="No se indicó un correo electrónico de destino para el cliente.",
        )

    cc = validar_correos(correo_cc)
    if cc_institucional:
        for extra in validar_correos(cc_institucional):
            if extra.lower() not in {c.lower() for c in cc}:
                cc.append(extra)
    asunto, cuerpo = construir_asunto_y_cuerpo(
        consecutivo=consecutivo,
        cliente_nombre=cliente_nombre,
        metodo=metodo,
        ciclo=ciclo,
    )

    if modo_norm == "outlook_borrador":
        return enviar_por_outlook_desktop(
            para=para,
            cc=cc,
            asunto=asunto,
            cuerpo=cuerpo,
            pdf_path=pdf_path,
            enviar_directo=False,
            cuenta_remitente=cuenta_remitente,
        )
    if modo_norm == "outlook_enviar":
        return enviar_por_outlook_desktop(
            para=para,
            cc=cc,
            asunto=asunto,
            cuerpo=cuerpo,
            pdf_path=pdf_path,
            enviar_directo=True,
            cuenta_remitente=cuenta_remitente,
        )
    return ResultadoEnvio(
        estado="ERROR",
        detalle=f"Modo de correo no reconocido: {modo_norm}",
    )
