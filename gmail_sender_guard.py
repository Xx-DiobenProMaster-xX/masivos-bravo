"""Verifica remitente corporativo antes de cualquier envío automático.

Cuenta OAuth aprobada: dioben.araujo@gobravo.com.co.
Alias de envío: estructurados@gobravo.com.co.
No se permite utilizar una cuenta diferente ni aceptar un alias sin verificar.
"""
import requests
from google.auth.transport.requests import Request

CUENTA_AUTORIZADA = "dioben.araujo@gobravo.com.co"
REMITENTE_CORPORATIVO = "estructurados@gobravo.com.co"
GMAIL_SCOPES_IDENTIDAD = [
    "https://www.googleapis.com/auth/gmail.send",
    "https://www.googleapis.com/auth/gmail.settings.basic",
    "openid",
    "email",
]


def _comprobar_direccion(cuenta, alias, perfil, aliases):
    """Regla pura; permite pruebas sin secretos ni acceso a Google."""
    correo = str(perfil.get("email") or "").strip().casefold()
    if perfil.get("email_verified") is not True or correo != cuenta.casefold():
        raise RuntimeError(
            "BLOQUEO DE SEGURIDAD: cuenta OAuth no autorizada. "
            f"Se esperaba {cuenta}; se encontró {correo or '(sin email verificado)'}."
        )
    for item in aliases:
        direccion = str(item.get("sendAsEmail") or "").strip().casefold()
        if direccion != alias.casefold():
            continue
        if item.get("isPrimary") is True or item.get("verificationStatus") == "accepted":
            return correo
        raise RuntimeError("BLOQUEO DE SEGURIDAD: alias Estructurados sin verificación aceptada.")
    raise RuntimeError("BLOQUEO DE SEGURIDAD: Estructurados no aparece como alias sendAs autorizado.")


def validar_identidad_gmail(credentials, esperado=REMITENTE_CORPORATIVO):
    """Falla cerrado antes del primer envío si no se verifica cuenta y alias."""
    try:
        credentials.refresh(Request())
        headers = {"Authorization": f"Bearer {credentials.token}"}
        respuesta = requests.get(
            "https://openidconnect.googleapis.com/v1/userinfo",
            headers=headers, timeout=15,
        )
        respuesta.raise_for_status()
        perfil = respuesta.json()

        respuesta_alias = requests.get(
            "https://gmail.googleapis.com/gmail/v1/users/me/settings/sendAs",
            headers=headers, timeout=15,
        )
        respuesta_alias.raise_for_status()
        aliases = respuesta_alias.json().get("sendAs", [])
        cuenta = _comprobar_direccion(CUENTA_AUTORIZADA, esperado, perfil, aliases)
    except Exception as exc:
        raise RuntimeError(
            "BLOQUEO DE SEGURIDAD: cuenta OAuth o alias Estructurados "
            "no verificados. No se enviará ningún correo. "
            "La autorización debe usar Dioben y permisos "
            "gmail.send, gmail.settings.basic, openid y email. "
            f"Detalle: {type(exc).__name__}: {exc}"
        ) from exc
    print(f"IDENTIDAD GMAIL VERIFICADA: {cuenta}")
    print(f"ALIAS DE ENVIO VERIFICADO: {esperado}")
    return cuenta
