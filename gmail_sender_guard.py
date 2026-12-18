"""Bloqueo de identidad Gmail: no enviar desde cuentas personales.

Requiere token OAuth generado para gmail.send + openid + email.
La identidad se obtiene de Google UserInfo, NUNCA de From ni de un secret editable.
"""
import requests
from google.auth.transport.requests import Request

REMITENTE_CORPORATIVO = "estructurados@gobravo.com.co"
GMAIL_SCOPES_IDENTIDAD = [
    "https://www.googleapis.com/auth/gmail.send",
    "openid",
    "email",
]


def validar_identidad_gmail(credentials, esperado=REMITENTE_CORPORATIVO):
    """Falla antes del primer envio si no se puede probar identidad corporativa."""
    try:
        credentials.refresh(Request())
        respuesta = requests.get(
            "https://openidconnect.googleapis.com/v1/userinfo",
            headers={"Authorization": f"Bearer {credentials.token}"},
            timeout=15,
        )
        respuesta.raise_for_status()
        perfil = respuesta.json()
    except Exception as exc:
        raise RuntimeError(
            "BLOQUEO DE SEGURIDAD: imposible verificar la identidad de Gmail. "
            "Reautorizar OAuth con gmail.send, openid y email para la cuenta corporativa. "
            f"Motivo: {type(exc).__name__}"
        ) from exc
    correo = str(perfil.get("email") or "").strip().casefold()
    if perfil.get("email_verified") is not True or not correo:
        raise RuntimeError(
            "BLOQUEO DE SEGURIDAD: Gmail no devolvio email verificado. "
            "El token debe autorizar gmail.send, openid y email."
        )
    if correo != esperado.casefold():
        raise RuntimeError(
            f"BLOQUEO DE SEGURIDAD: OAuth pertenece a {correo}, "
            f"pero el remitente corporativo obligatorio es {esperado}. "
            "Ningun correo fue enviado por esta ejecucion."
        )
    print(f"IDENTIDAD GMAIL VERIFICADA: {correo}")
    return correo
