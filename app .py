
import streamlit as st
import streamlit.components.v1 as components
import pandas as pd
import gspread
from gspread.exceptions import APIError
import random
from time import sleep
import google.auth
import json
from google.oauth2.service_account import Credentials
from google.oauth2.credentials import Credentials as OAuthCredentials
from google_auth_oauthlib.flow import Flow
from googleapiclient.discovery import build
import requests
from datetime import datetime, timedelta, date
from zoneinfo import ZoneInfo
import unicodedata
import re
import base64
from email.message import EmailMessage
from email import policy
from email.parser import BytesParser
from email.utils import parseaddr
import secrets


# ============================================================
# RETRY GLOBAL PARA GSPREAD
# Todas las llamadas de Client / Spreadsheet / Worksheet pasan
# automáticamente por _retry, incluyendo open_by_key(),
# worksheet(), get(), get_all_values(), update_cell(),
# append_row(s), delete_rows(), batch_update(), etc.
# ============================================================

_RETRIABLE_HTTP_CODES = {429, 500, 502, 503, 504}


def _retry(fn, label="", tries=10, base_sleep=1.5, jitter=0.6, max_sleep=45):
    last_err = None

    for i in range(tries):
        try:
            return fn()
        except APIError as e:
            last_err = e

            response = getattr(e, "response", None)
            status = getattr(response, "status_code", None)

            # Fallback para versiones de gspread donde el status no viene expuesto.
            msg = str(e)
            retriable = (
                status in _RETRIABLE_HTTP_CODES
                or any(f"[{code}]" in msg for code in _RETRIABLE_HTTP_CODES)
            )

            if not retriable:
                raise

            sleep_s = min(
                base_sleep * (2 ** i) + random.uniform(0, jitter),
                max_sleep
            )

            print(
                f"[GSPREAD RETRY {i + 1}/{tries}] "
                f"{label or 'request'} -> "
                f"{'HTTP ' + str(status) if status else msg[:100]} | "
                f"sleep {sleep_s:.1f}s"
            )
            sleep(sleep_s)

    raise last_err


def _wrap_gspread_result(value):
    """Envuelve recursivamente objetos gspread; deja intactos datos normales."""
    if isinstance(value, _GSpreadRetryProxy):
        return value

    # Worksheet.get() devuelve ValueRange, una subclase de list del módulo
    # gspread. Es información (filas), NO un cliente/worksheet con métodos.
    # Envolverlo en _GSpreadRetryProxy rompe len(), índices y recorridos.
    if isinstance(value, (list, tuple, dict, set)):
        return value

    module = getattr(value.__class__, "__module__", "")
    clase = getattr(value.__class__, "__name__", "")
    # Solo envolver objetos de API; ValueRange u otros resultados tabulares
    # pueden no heredar de list y requieren len(), indexación e iteración.
    if module.startswith("gspread") and clase in {"Client", "Spreadsheet", "Worksheet"}:
        return _GSpreadRetryProxy(value)

    return value


class _GSpreadRetryProxy:
    """
    Proxy transparente: cualquier método de gspread ejecutado sobre Client,
    Spreadsheet o Worksheet usa _retry. Los objetos gspread devueltos por
    una llamada también quedan envueltos automáticamente.
    """

    __slots__ = ("_obj",)

    def __init__(self, obj):
        object.__setattr__(self, "_obj", obj)

    def __getattr__(self, name):
        attr = getattr(self._obj, name)

        if not callable(attr):
            return _wrap_gspread_result(attr)

        def wrapped(*args, **kwargs):
            obj_name = self._obj.__class__.__name__
            result = _retry(
                lambda: attr(*args, **kwargs),
                label=f"{obj_name}.{name}"
            )
            return _wrap_gspread_result(result)

        return wrapped

    def __setattr__(self, name, value):
        setattr(self._obj, name, value)

    def __repr__(self):
        return repr(self._obj)


def _gspread_client_with_retry(credentials):
    # authorize() crea el cliente localmente. Desde aquí, todas sus
    # operaciones HTTP quedan protegidas por el proxy.
    return _GSpreadRetryProxy(gspread.authorize(credentials))


# ============================================================
# CONFIGURACIÓN
# ============================================================

st.set_page_config(
    page_title="Masivos Bravo",
    page_icon="📧",
    layout="wide",
    initial_sidebar_state="expanded"
)

SPREADSHEET_ID = "1VGdEUGRDFxBjKRLF1KF7EcHIBf3f8ujtN3iPm6TatjI"

# Fuente donde vive Excluir_correo
EXCLUSIONES_SPREADSHEET_ID = "15sbBsZcMj8PMkHXByLqjcuqtvsY_2FGYiwhkKPmfIYM"
HOJA_EXCLUIR_CORREO = "Excluir_correo"
# Clientes de Cierres LDI: exclusión absoluta, independientemente de la mora.
CIERRES_LDI_SPREADSHEET_ID = "1ok1JGU5Ke1olS2Mfq-JdDN_rPr3hSEiTnIMnc0yYQU0"
CIERRES_LDI_HOJA = "Cierres"

# Base maestra para completar nombre y correo de clientes
CARTERA_BEREX_SPREADSHEET_ID = "13Vf32LzRI2V95dIUqfevzm-ZmsDR3d17UTre_7XJ-UU"
HOJA_CARTERA_BEREX = "2. Cartera Berex"
ALIANZAS_SOURCE_SPREADSHEET_ID = "1BO59uLIIPwkLcz3LmVEiM7_9IewAzabfBmztbcpYS_c"
HOJA_ALIANZAS_DESTINO = "ALIANZAS"
ALIANZAS_TEMPLATE_ID = "TAL001"
ALIANZAS_DE_TEMPLATE_ID = "TALDE001"
ALIANZAS_DE_TAB = "DE"
from alianzas_deposito_extra import html_deposito_extra, monto_de, dinero_colombiano
PREVENCION_TEMPLATE_ID = "TPREV001"
MORA_ESTADOS_SPREADSHEET_ID = "1jcPPhtF2YK3Kr7P_A0Mgh2OqhOfnVWB2to3UPoSH5tE"
HOJA_MORA_COMISION = "Comisión"
UNIDOS_EST_SPREADSHEET_ID = "15sbBsZcMj8PMkHXByLqjcuqtvsY_2FGYiwhkKPmfIYM"
HOJA_UNIDOS_EST = "Unidos_Est"

# Segunda fuente de respaldo dentro del mismo archivo
# El código probará estos nombres de pestaña por si el nombre visible difiere.
HOJAS_INFO_CLIENTES_V2 = [
    "Info_Clientes_V2",
    "Hoja Info_Clientes_V2",
    ". Hoja Info_Clientes_V2"
]

TZ = ZoneInfo("America/Bogota")
AHORA = datetime.now(TZ)
HOY = AHORA.date()


# ============================================================
# GOOGLE OAUTH / GMAIL
# ============================================================

GOOGLE_OAUTH_SCOPES = [
    "openid",
    "https://www.googleapis.com/auth/userinfo.email",
    "https://www.googleapis.com/auth/userinfo.profile",
    "https://www.googleapis.com/auth/gmail.send",
    "https://www.googleapis.com/auth/gmail.settings.basic",
    "https://www.googleapis.com/auth/gmail.readonly",
    "https://www.googleapis.com/auth/drive.file",
]

def obtener_config_oauth():
    if "google_oauth" not in st.secrets:
        return None
    cfg = st.secrets["google_oauth"]
    requeridos = ["client_id", "client_secret", "redirect_uri"]
    if any(not str(cfg.get(k, "")).strip() for k in requeridos):
        return None
    return {k: str(cfg[k]).strip() for k in requeridos}

def crear_flujo_oauth(state=None):
    cfg = obtener_config_oauth()
    if not cfg:
        raise ValueError("Falta configurar [google_oauth] en Streamlit Secrets.")
    client_config = {
        "web": {
            "client_id": cfg["client_id"],
            "client_secret": cfg["client_secret"],
            "auth_uri": "https://accounts.google.com/o/oauth2/auth",
            "token_uri": "https://oauth2.googleapis.com/token",
            "redirect_uris": [cfg["redirect_uri"]],
        }
    }
    return Flow.from_client_config(
        client_config, scopes=GOOGLE_OAUTH_SCOPES,
        redirect_uri=cfg["redirect_uri"], state=state,
        autogenerate_code_verifier=False
    )

def credenciales_gmail_sesion():
    datos = st.session_state.get("google_oauth_credentials")
    if not datos:
        return None
    return OAuthCredentials(
        token=datos.get("token"),
        refresh_token=datos.get("refresh_token"),
        token_uri="https://oauth2.googleapis.com/token",
        client_id=datos.get("client_id"),
        client_secret=datos.get("client_secret"),
        scopes=datos.get("scopes") or GOOGLE_OAUTH_SCOPES,
    )

def procesar_callback_oauth():
    """Callback OAuth en modo diagnóstico: conserva y muestra el error real."""
    code = st.query_params.get("code")
    if isinstance(code, list):
        code = code[0] if code else None

    error_oauth = st.query_params.get("error")
    if isinstance(error_oauth, list):
        error_oauth = error_oauth[0] if error_oauth else None

    if error_oauth:
        st.session_state["oauth_diagnostico"] = (
            f"Google devolvió error antes del token: {error_oauth}"
        )
        return

    if not code:
        return

    state = st.query_params.get("state")
    if isinstance(state, list):
        state = state[0] if state else None

    try:
        flujo = crear_flujo_oauth()
        flujo.fetch_token(code=code)
        cred = flujo.credentials

        datos = {
            "token": cred.token,
            "refresh_token": cred.refresh_token,
            "token_uri": cred.token_uri,
            "client_id": cred.client_id,
            "client_secret": cred.client_secret,
            "scopes": list(cred.scopes or GOOGLE_OAUTH_SCOPES),
        }

        anteriores = st.session_state.get("google_oauth_credentials", {}) or {}
        if not datos["refresh_token"]:
            datos["refresh_token"] = anteriores.get("refresh_token")

        servicio = build("gmail", "v1", credentials=cred, cache_discovery=False)
        perfil = servicio.users().getProfile(userId="me").execute()

        st.session_state["google_oauth_credentials"] = datos
        st.session_state["google_oauth_email"] = str(
            perfil.get("emailAddress", "") or ""
        ).strip()
        st.session_state["oauth_diagnostico"] = (
            "OK - OAuth completado. Cuenta: "
            + st.session_state["google_oauth_email"]
        )
        st.session_state.pop("google_oauth_state", None)
        st.query_params.clear()
        st.rerun()

    except Exception as e:
        # IMPORTANTE: durante el diagnóstico NO limpiar ?code= ni hacer rerun.
        # Así el usuario puede ver el error real que impide guardar el token.
        st.session_state["oauth_diagnostico"] = (
            f"{type(e).__name__}: {e}"
        )
        st.error(
            "DIAGNÓSTICO OAUTH — no pude completar la conexión con Google:\n\n"
            + st.session_state["oauth_diagnostico"]
        )
        return

# Procesar inmediatamente el callback que Google devuelve en la URL.
# Sin esta llamada, la función existe pero nunca canjea ?code=... por credenciales.
procesar_callback_oauth()

# ============================================================
# GMAIL / ENVÍO CONTROLADO
# ============================================================

GMAIL_FROM = "estructurados@gobravo.com.co"
GMAIL_REPLY_TO = "estructurados@gobravo.com.co"
ALIANZAS_RESPUESTAS_EMAIL = "alianzasco@gobravo.com.co"
ALIANZAS_WHATSAPP = "576017438029"
ALIANZAS_WHATSAPP_DISPLAY = "+57 601 743 8029"

BRAVO_LOGO_URL = "https://drive.google.com/uc?export=view&id=13kK3v4FiyXFa4UzM_au3TllhOhwjvWb7"
BRAVO_WHATSAPP = "573012411885"
BRAVO_WHATSAPP_DISPLAY = "301 241 1885"

def _texto_a_html_bravo(texto):
    """
    Convierte el texto de PLANTILLAS a HTML para el correo.
    Soporta **texto en negrita** y conserva saltos de línea.
    """
    import html as _html

    texto = str(texto or "")
    lineas = texto.replace("\r\n", "\n").replace("\r", "\n").split("\n")
    salida = []

    def _formatear_linea(linea):
        # Escapamos primero para no permitir HTML arbitrario desde Sheets.
        segura = _html.escape(str(linea or ""))

        # **texto** -> <strong>texto</strong>
        segura = re.sub(
            r"\*\*(.+?)\*\*",
            r'<strong style="color:#2d2088;font-weight:700;">\1</strong>',
            segura
        )

        # Si la línea es el saludo personalizado, destacamos el nombre aunque
        # en Sheets no venga encerrado entre **.
        patrones_saludo = [
            r"^(Estimado\(a\)\s+)(.+?)(,?)$",
            r"^(Hola\s+)(.+?)(,?)$",
        ]
        for patron in patrones_saludo:
            m = re.match(patron, segura, flags=re.I)
            if m and "<strong" not in m.group(2):
                segura = (
                    m.group(1)
                    + '<strong style="color:#2d2088;font-weight:700;">'
                    + m.group(2)
                    + "</strong>"
                    + m.group(3)
                )
                break

        return segura

    for linea in lineas:
        if not linea.strip():
            salida.append('<div style="height:10px;line-height:10px;">&nbsp;</div>')
            continue

        contenido = _formatear_linea(linea)
        salida.append(
            '<div style="font-size:14px;line-height:22px;color:#27304f;'
            'margin:0 0 10px 0;">'
            + contenido +
            '</div>'
        )

    return "".join(salida)

def envolver_html_bravo(cuerpo):
    """Maqueta clásica Bravo, basada en tablas para máxima compatibilidad con Gmail."""
    contenido = _texto_a_html_bravo(cuerpo)
    return f"""<!doctype html>
<html>
<head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"></head>
<body style="margin:0;padding:0;background-color:#f3f4f8;font-family:Arial,Helvetica,sans-serif;">
<table role="presentation" border="0" cellpadding="0" cellspacing="0" width="100%" style="width:100%;background-color:#f3f4f8;margin:0;padding:0;">
<tr><td align="center" style="padding:24px 12px;">
<table role="presentation" border="0" cellpadding="0" cellspacing="0" width="600" style="width:600px;max-width:600px;background-color:#ffffff;border-collapse:collapse;border-top:5px solid #3d2d8f;">
<tr><td align="center" width="600" style="width:600px;padding:24px 34px 16px;box-sizing:border-box;">
<img src="{BRAVO_LOGO_URL}" alt="Bravo" width="115" style="display:block;width:115px;max-width:115px;height:auto;border:0;">
<div style="font-family:Arial,Helvetica,sans-serif;font-size:10px;line-height:16px;color:#8b8f9b;margin-top:6px;">Información importante sobre tu proceso</div>
</td></tr>
<tr><td width="600" style="width:600px;border-top:1px solid #e8e8ee;padding:24px 34px 8px;box-sizing:border-box;min-width:0;">
<table role="presentation" border="0" cellpadding="0" cellspacing="0" width="100%" style="width:100%;border-collapse:collapse;table-layout:fixed;">
<tr><td style="width:100%;font-family:Arial,Helvetica,sans-serif;font-size:15px;line-height:24px;color:#333b55;word-break:normal;overflow-wrap:break-word;white-space:normal;">{contenido}</td></tr>
</table>
</td></tr>
<tr><td width="600" style="width:600px;padding:8px 34px 26px;box-sizing:border-box;">
<div style="border-top:1px solid #e5e5eb;margin:0 0 20px 0;"></div>
<a href="https://wa.me/{BRAVO_WHATSAPP}" style="background-color:#40318f;color:#ffffff;text-decoration:none;font-weight:bold;font-family:Arial,Helvetica,sans-serif;font-size:13px;line-height:18px;padding:13px 18px;border-radius:4px;display:inline-block;margin:0 8px 8px 0;">Contactar a Bravo por WhatsApp</a>
<a href="mailto:{GMAIL_REPLY_TO}" style="border:1px solid #40318f;color:#40318f;text-decoration:none;font-weight:bold;font-family:Arial,Helvetica,sans-serif;font-size:13px;line-height:18px;padding:12px 18px;border-radius:4px;display:inline-block;margin:0 0 8px 0;">Contactar por correo</a>
</td></tr>
<tr><td width="600" style="width:600px;background-color:#fafafa;padding:18px 34px;border-bottom:4px solid #27bfd0;box-sizing:border-box;font-family:Arial,Helvetica,sans-serif;color:#62677a;font-size:11px;line-height:18px;">
<b style="color:#3d2d8f;">Bravo S.A.S.</b><br>
WhatsApp: <a href="https://wa.me/{BRAVO_WHATSAPP}" style="color:#3d2d8f;text-decoration:underline;">{BRAVO_WHATSAPP_DISPLAY}</a><br>
Lunes a viernes, 8:00 a.m. - 6:00 p.m.
</td></tr>
</table>
</td></tr></table>
</body></html>"""


def remitente_segun_campana(campana):
    """Alianzas usa su dirección propia; el resto conserva remitente actual."""
    if campana is None:
        return GMAIL_FROM
    try:
        tipo = str(campana.get("FILTRO", "") or "").strip().upper()
        plantilla = str(campana.get("PLANTILLA", "") or "").strip().upper()
    except (AttributeError, TypeError):
        return GMAIL_FROM
    return ALIANZAS_RESPUESTAS_EMAIL if tipo in {"ALIANZAS", "ALIANZAS_DE"} or plantilla in {ALIANZAS_TEMPLATE_ID, ALIANZAS_DE_TEMPLATE_ID} else GMAIL_FROM


def construir_mensaje_gmail(destinatario, asunto, cuerpo_html, remitente=GMAIL_FROM):
    destinatario = str(destinatario or "").strip()
    asunto = str(asunto or "").strip()
    cuerpo_html = str(cuerpo_html or "")
    if "<html" not in cuerpo_html.lower() and "<!doctype" not in cuerpo_html.lower():
        cuerpo_html = envolver_html_bravo(cuerpo_html)
    if not destinatario:
        raise ValueError("El envío no tiene EMAIL.")
    if not asunto:
        raise ValueError("El envío no tiene ASUNTO.")

    msg = EmailMessage()
    msg["To"] = destinatario
    msg["From"] = f"Bravo S.A.S. <{remitente}>"
    msg["Reply-To"] = remitente if remitente == ALIANZAS_RESPUESTAS_EMAIL else GMAIL_REPLY_TO
    msg["Subject"] = asunto

    # Versión de texto simple como respaldo y HTML como contenido principal.
    texto_plano = re.sub(r"<[^>]+>", " ", cuerpo_html)
    texto_plano = re.sub(r"\s+", " ", texto_plano).strip()
    msg.set_content(texto_plano or "Bravo S.A.S.")
    msg.add_alternative(cuerpo_html, subtype="html")

    raw = base64.urlsafe_b64encode(msg.as_bytes()).decode("utf-8")
    return {"raw": raw}


def verificar_remitente_alianzas(credenciales, servicio):
    """Verifica la autorización REAL de Gmail antes de enviar campañas Alianzas.

    Evita que Gmail sustituya el From por la cuenta personal del operador.
    La verificación solo se cachea durante la sesión y se invalida al cambiar
    las credenciales o el usuario OAuth.
    """
    correo_oauth = str(st.session_state.get("google_oauth_email", "") or "").strip().lower()
    token_actual = str(getattr(credenciales, "refresh_token", "") or "")
    cache_key = (correo_oauth, token_actual)
    if st.session_state.get("alianzas_remitente_verificado_key") == cache_key:
        return
    scopes = set(getattr(credenciales, "scopes", None) or [])
    permiso = "https://www.googleapis.com/auth/gmail.settings.basic"
    if permiso not in scopes:
        raise ValueError(
            "Para enviar desde Alianzas hay que reconectar Gmail en Configuración "
            "y autorizar la comprobación de remitentes. No se envió ningún correo."
        )
    try:
        lista = servicio.users().settings().sendAs().list(userId="me").execute()
    except Exception as exc:
        raise ValueError(
            "No se pudo verificar en Gmail el remitente Alianzas. "
            "Reconecta Google en Configuración y prueba nuevamente. "
            "No se envió ningún correo."
        ) from exc
    permitidos = lista.get("sendAs", [])
    coincide = any(
        str(alias.get("sendAsEmail", "")).strip().lower() == ALIANZAS_RESPUESTAS_EMAIL.lower()
        and str(alias.get("verificationStatus", "")).strip().lower() == "accepted"
        for alias in permitidos
    )
    if not coincide:
        raise ValueError(
            "Gmail no confirma alianzasco@gobravo.com.co como remitente verificado "
            "en la cuenta conectada. Revisa Gmail > Configuración > Cuentas > "
            "Enviar mensaje como. No se envió ningún correo."
        )
    st.session_state["alianzas_remitente_verificado_key"] = cache_key


def enviar_mensaje_gmail(credenciales, destinatario, asunto, cuerpo_html, remitente=GMAIL_FROM):
    servicio = build("gmail", "v1", credentials=credenciales, cache_discovery=False)
    if str(remitente).strip().lower() == ALIANZAS_RESPUESTAS_EMAIL.lower():
        verificar_remitente_alianzas(credenciales, servicio)
    body = construir_mensaje_gmail(destinatario, asunto, cuerpo_html, remitente=remitente)
    return servicio.users().messages().send(userId="me", body=body).execute()


def _email_normalizado(valor):
    """Extrae y normaliza una dirección tipo 'Nombre <correo@dominio.com>'."""
    return parseaddr(str(valor or ""))[1].strip().lower()


def _fecha_sheet_a_dt(valor):
    """Convierte fechas de COLA_ENVIO a datetime con zona Bogotá."""
    if valor is None or str(valor).strip() == "":
        return None
    if isinstance(valor, datetime):
        dt = valor
    else:
        dt = None
        texto = str(valor).strip()
        for formato in (
            "%d/%m/%Y %H:%M:%S",
            "%d/%m/%Y %H:%M",
            "%Y-%m-%d %H:%M:%S",
            "%Y-%m-%d %H:%M",
            "%Y-%m-%dT%H:%M:%S",
            "%Y-%m-%dT%H:%M",
        ):
            try:
                dt = datetime.strptime(texto, formato)
                break
            except Exception:
                pass
        if dt is None:
            try:
                dt = pd.to_datetime(texto, dayfirst=True, errors="raise").to_pydatetime()
            except Exception:
                return None
    if dt.tzinfo is None:
        return dt.replace(tzinfo=TZ)
    return dt.astimezone(TZ)


def _texto_mensaje_email(msg):
    """Devuelve solo el contenido textual útil del correo recibido."""
    partes = []
    if msg.is_multipart():
        for parte in msg.walk():
            tipo = parte.get_content_type()
            disp = str(parte.get("Content-Disposition", "") or "").lower()
            if tipo != "text/plain" or "attachment" in disp:
                continue
            try:
                contenido = parte.get_content()
            except Exception:
                payload = parte.get_payload(decode=True) or b""
                contenido = payload.decode(parte.get_content_charset() or "utf-8", errors="replace")
            if contenido:
                partes.append(str(contenido))
    else:
        try:
            partes.append(str(msg.get_content()))
        except Exception:
            payload = msg.get_payload(decode=True) or b""
            partes.append(payload.decode(msg.get_content_charset() or "utf-8", errors="replace"))

    texto = "\n".join(partes).replace("\r\n", "\n").replace("\r", "\n").strip()

    # Quitar, cuando sea posible, la conversación citada del correo anterior.
    cortes = [
        r"\nOn .+ wrote:\s*$",
        r"\nEl .+ escribió:\s*$",
        r"\nDe:\s*.+\nEnviado:",
        r"\nFrom:\s*.+\nSent:",
        r"\n-{2,}\s*Original Message\s*-{2,}",
        r"\n-{2,}\s*Mensaje original\s*-{2,}",
    ]
    posiciones = []
    for patron in cortes:
        m = re.search(patron, texto, flags=re.I | re.M)
        if m:
            posiciones.append(m.start())
    if posiciones:
        texto = texto[:min(posiciones)].strip()

    # Evitar respuestas gigantes por firmas/hilos completos.
    return texto[:12000].strip()


def _asegurar_columnas_respuestas(hoja):
    """Mantiene RESPUESTAS compatible con la interfaz actual A:Q."""
    encabezados = [
        "ID_RESPUESTA", "FECHA_RESPUESTA", "EMAIL_CLIENTE", "NOMBRE_CLIENTE",
        "REFERENCIA", "ID_CAMPAÑA", "ID_ENVIO", "PLANTILLA", "ASUNTO",
        "RESPUESTA", "ENCARGADO", "GMAIL_MESSAGE_ID", "ESTADO",
        "NOTIFICACION_ENCARGADO", "CHEK", "COMENTARIOS", "ALERTA_NO_RESPONDIDO"
    ]
    actuales = hoja.row_values(1)
    if not actuales:
        hoja.update("A1:Q1", [encabezados])
        return encabezados

    # Solo completar encabezados faltantes al final; no mover columnas existentes.
    for i, nombre in enumerate(encabezados, start=1):
        actual = str(actuales[i - 1]).strip() if len(actuales) >= i else ""
        if not actual:
            hoja.update_cell(1, i, nombre)
    return encabezados


def sincronizar_respuestas_gmail(credenciales, dias=30, max_mensajes=500):
    """
    Lee respuestas dirigidas a estructurados@gobravo.com.co y las agrega a
    RESPUESTAS. Relaciona por email del cliente con el envío ENVIADO más
    reciente ocurrido antes de la respuesta. Deduplica por GMAIL_MESSAGE_ID.
    """
    if credenciales is None:
        raise ValueError("Gmail no está conectado.")

    servicio = build("gmail", "v1", credentials=credenciales, cache_discovery=False)
    archivo = obtener_archivo()
    hoja_cola = archivo.worksheet("COLA_ENVIO")
    hoja_resp = archivo.worksheet("RESPUESTAS")
    _asegurar_columnas_respuestas(hoja_resp)

    cola_vals = hoja_cola.get_all_values()
    if len(cola_vals) <= 1:
        return {"nuevas": 0, "revisadas": 0, "sin_relacion": 0, "duplicadas": 0}

    cab = [str(x).strip() for x in cola_vals[0]]
    necesarias = [
        "ID_ENVIO", "ID_CAMPAÑA", "REFERENCIA", "NOMBRE", "EMAIL",
        "PLANTILLA", "ASUNTO", "ESTADO", "FECHA_ENVIO", "ENCARGADO"
    ]
    faltan = [c for c in necesarias if c not in cab]
    if faltan:
        raise ValueError("Faltan columnas en COLA_ENVIO: " + ", ".join(faltan))
    idx = {c: cab.index(c) for c in necesarias}

    ids_campanas_alianzas_sync = set()
    try:
        registros_camp = archivo.worksheet("CAMPAÑAS").get_all_values()
        if registros_camp:
            columnas_camp = {n.strip():i for i,n in enumerate(registros_camp[0])}
            for cr in registros_camp[1:]:
                def cv(n):
                    j=columnas_camp.get(n)
                    return str(cr[j]).strip() if j is not None and j < len(cr) else ""
                if cv("FILTRO").upper() in {"ALIANZAS","ALIANZAS_DE"} or cv("PLANTILLA").upper() in {ALIANZAS_TEMPLATE_ID, ALIANZAS_DE_TEMPLATE_ID}:
                    ids_campanas_alianzas_sync.add(cv("ID_CAMPAÑA"))
    except Exception:
        pass
    por_email = {}
    for fila in cola_vals[1:]:
        def v(col):
            i = idx[col]
            return fila[i] if len(fila) > i else ""

        if str(v("ESTADO")).strip().upper() != "ENVIADO":
            continue
        email = _email_normalizado(v("EMAIL"))
        if not email:
            continue
        fecha_envio = _fecha_sheet_a_dt(v("FECHA_ENVIO"))
        por_email.setdefault(email, []).append({
            "ID_ENVIO": str(v("ID_ENVIO")).strip(),
            "ID_CAMPAÑA": str(v("ID_CAMPAÑA")).strip(),
            "REFERENCIA": str(v("REFERENCIA")).strip(),
            "NOMBRE": str(v("NOMBRE")).strip(),
            "EMAIL": email,
            "PLANTILLA": str(v("PLANTILLA")).strip(),
            "ASUNTO": str(v("ASUNTO")).strip(),
            "ENCARGADO": str(v("ENCARGADO")).strip(),
            "FECHA_ENVIO": fecha_envio,
        })

    for lista in por_email.values():
        lista.sort(
            key=lambda x: x["FECHA_ENVIO"] or datetime.min.replace(tzinfo=TZ),
            reverse=True
        )

    resp_vals = hoja_resp.get_all_values()
    ids_existentes = set()
    if resp_vals:
        cab_r = [str(x).strip() for x in resp_vals[0]]
        if "GMAIL_MESSAGE_ID" in cab_r:
            j = cab_r.index("GMAIL_MESSAGE_ID")
            ids_existentes = {
                str(f[j]).strip()
                for f in resp_vals[1:]
                if len(f) > j and str(f[j]).strip()
            }

    # Solo mensajes que llegaron al buzón de Estructurados.
    query = f"{{to:{GMAIL_REPLY_TO} to:{ALIANZAS_RESPUESTAS_EMAIL}}} newer_than:{int(dias)}d"
    ids_gmail = []
    token = None
    while len(ids_gmail) < int(max_mensajes):
        kwargs = {
            "userId": "me",
            "q": query,
            "maxResults": min(100, int(max_mensajes) - len(ids_gmail)),
        }
        if token:
            kwargs["pageToken"] = token
        pagina = servicio.users().messages().list(**kwargs).execute()
        ids_gmail.extend([x.get("id") for x in pagina.get("messages", []) if x.get("id")])
        token = pagina.get("nextPageToken")
        if not token:
            break

    nuevas_filas = []
    revisadas = 0
    duplicadas = 0
    sin_relacion = 0

    for gmail_id in ids_gmail:
        revisadas += 1
        if gmail_id in ids_existentes:
            duplicadas += 1
            continue

        dato = servicio.users().messages().get(
            userId="me", id=gmail_id, format="raw"
        ).execute()
        raw = dato.get("raw", "")
        if not raw:
            continue

        raw += "=" * (-len(raw) % 4)
        msg = BytesParser(policy=policy.default).parsebytes(
            base64.urlsafe_b64decode(raw.encode("utf-8"))
        )

        para_alianzas = any(ALIANZAS_RESPUESTAS_EMAIL.lower() in str(msg.get(h, "")).lower() for h in ("To", "Cc", "Delivered-To", "X-Original-To"))
        email_cliente = _email_normalizado(msg.get("From", ""))
        if not email_cliente or email_cliente == GMAIL_REPLY_TO.lower():
            continue

        candidatos = por_email.get(email_cliente, [])
        if para_alianzas:
            candidatos = [c for c in candidatos if c["ID_CAMPAÑA"] in ids_campanas_alianzas_sync or c["PLANTILLA"].upper() in {ALIANZAS_TEMPLATE_ID, ALIANZAS_DE_TEMPLATE_ID}]
        else:
            candidatos = [c for c in candidatos if c["ID_CAMPAÑA"] not in ids_campanas_alianzas_sync and c["PLANTILLA"].upper() not in {ALIANZAS_TEMPLATE_ID, ALIANZAS_DE_TEMPLATE_ID}]
        if not candidatos and not para_alianzas:
            sin_relacion += 1
            continue

        try:
            fecha_respuesta = datetime.fromtimestamp(
                int(dato.get("internalDate", "0")) / 1000,
                tz=ZoneInfo("UTC")
            ).astimezone(TZ)
        except Exception:
            fecha_respuesta = datetime.now(TZ)

        envio = None
        for candidato in candidatos:
            fenv = candidato["FECHA_ENVIO"]
            if fenv is None or fenv <= fecha_respuesta:
                envio = candidato
                break
        if envio is None and not para_alianzas:
            sin_relacion += 1
            continue
        if envio is None:
            sin_relacion += 1
            envio = {"NOMBRE":"","REFERENCIA":"","ID_CAMPAÑA":"","ID_ENVIO":"","PLANTILLA":ALIANZAS_TEMPLATE_ID,"ENCARGADO":"Alianzas"}

        respuesta = _texto_mensaje_email(msg)
        if not respuesta:
            continue

        nuevas_filas.append([
            "RSP-" + secrets.token_hex(6).upper(),
            fecha_respuesta.strftime("%d/%m/%Y %H:%M:%S"),
            email_cliente,
            envio["NOMBRE"],
            envio["REFERENCIA"],
            envio["ID_CAMPAÑA"],
            envio["ID_ENVIO"],
            envio["PLANTILLA"],
            str(msg.get("Subject", "") or "").strip(),
            respuesta,
            envio["ENCARGADO"],
            gmail_id,
            "NUEVA",
            "PENDIENTE",
            "FALSE",
            "",
            "",
        ])
        ids_existentes.add(gmail_id)

    if nuevas_filas:
        hoja_resp.append_rows(nuevas_filas, value_input_option="USER_ENTERED")
        st.cache_data.clear()

    return {
        "nuevas": len(nuevas_filas),
        "revisadas": revisadas,
        "sin_relacion": sin_relacion,
        "duplicadas": duplicadas,
    }


def _parse_fecha_programada(valor):
    texto = str(valor or "").strip()
    if not texto:
        return None
    formatos = [
        "%d/%m/%Y %H:%M",
        "%d/%m/%Y %H:%M:%S",
        "%Y-%m-%d %H:%M",
        "%Y-%m-%dT%H:%M",
    ]
    for formato in formatos:
        try:
            dt = datetime.strptime(texto, formato)
            return dt.replace(tzinfo=TZ)
        except Exception:
            pass
    try:
        dt = pd.to_datetime(texto, dayfirst=True, errors="raise").to_pydatetime()
        if dt.tzinfo is None:
            dt = dt.replace(tzinfo=TZ)
        return dt.astimezone(TZ)
    except Exception:
        return None


def _estado_campana_actual(id_campana):
    archivo = obtener_archivo()
    hoja = archivo.worksheet("CAMPAÑAS")
    valores = hoja.get_all_values()
    if len(valores) <= 1:
        return ""
    encabezados = [str(x).strip() for x in valores[0]]
    if "ID_CAMPAÑA" not in encabezados or "ESTADO" not in encabezados:
        return ""
    i_id = encabezados.index("ID_CAMPAÑA")
    i_estado = encabezados.index("ESTADO")
    for fila in valores[1:]:
        if len(fila) > i_id and str(fila[i_id]).strip() == str(id_campana).strip():
            return str(fila[i_estado] if len(fila) > i_estado else "").strip().upper()
    return ""


def procesar_campanas_programadas_gmail(credenciales, limite=100):
    """
    Envía únicamente filas BORRADOR cuya campaña está PROGRAMADA y cuya
    FECHA_PROG ya venció. Cada fila se marca ENVIANDO antes de llamar Gmail,
    lo que evita un doble envío por una segunda ejecución concurrente.
    """
    if credenciales is None:
        raise ValueError("Gmail no está conectado.")

    archivo = obtener_archivo()
    hoja = archivo.worksheet("COLA_ENVIO")
    valores = hoja.get_all_values()
    if len(valores) <= 1:
        return {"enviados": 0, "errores": 0, "omitidos": 0, "detalle": []}

    enc = [str(x).strip() for x in valores[0]]
    requeridas = {
        "ID_ENVIO", "ID_CAMPAÑA", "EMAIL", "ASUNTO", "CUERPO", "ESTADO",
        "FECHA_PROG", "FECHA_ENVIO", "INTENTOS", "ERROR", "ID_MENSAJE"
    }
    faltan = requeridas - set(enc)
    if faltan:
        raise ValueError("Faltan columnas en COLA_ENVIO: " + ", ".join(sorted(faltan)))

    idx = {c: enc.index(c) for c in requeridas}
    ahora = datetime.now(TZ)
    enviados = errores = omitidos = 0
    detalle = []
    campanas_tocadas = set()
    estados_campana = {}
    campanas_remitentes = {}

    for numero_fila, fila in enumerate(valores[1:], start=2):
        if enviados + errores >= int(limite):
            break

        def val(c):
            i = idx[c]
            return str(fila[i] if len(fila) > i else "").strip()

        estado = val("ESTADO").upper()
        if estado != "BORRADOR":
            continue

        id_campana = val("ID_CAMPAÑA")
        # Seguridad: Mora 1 automatizada permanece bloqueada hasta habilitar un flujo de envío revisado.
        if str(id_campana).startswith("MORA1-") or str(val("ID_ENVIO")).startswith("MORA1-"):
            omitidos += 1
            continue
        if id_campana not in estados_campana:
            estados_campana[id_campana] = _estado_campana_actual(id_campana)
        if id_campana not in campanas_remitentes:
            campanas_remitentes[id_campana] = remitente_segun_campana(fila_campana_por_id(id_campana))
        if estados_campana[id_campana] != "PROGRAMADA":
            omitidos += 1
            continue

        fecha_prog = _parse_fecha_programada(val("FECHA_PROG"))
        if fecha_prog is None or fecha_prog > ahora:
            omitidos += 1
            continue

        email = val("EMAIL")
        asunto = val("ASUNTO")
        cuerpo = val("CUERPO")
        id_envio = val("ID_ENVIO")
        intentos_previos = entero_seguro(val("INTENTOS"), 0)

        # Bloqueo previo al envío para idempotencia/concurrencia.
        hoja.update_cell(numero_fila, idx["ESTADO"] + 1, "ENVIANDO")
        hoja.update_cell(numero_fila, idx["INTENTOS"] + 1, intentos_previos + 1)

        try:
            respuesta = enviar_mensaje_gmail(
                credenciales=credenciales,
                destinatario=email,
                asunto=asunto,
                cuerpo_html=cuerpo,
                remitente=campanas_remitentes[id_campana],
            )
            gmail_id = str(respuesta.get("id", "")).strip()
            fecha_envio = datetime.now(TZ).strftime("%d/%m/%Y %H:%M:%S")

            hoja.update_cell(numero_fila, idx["FECHA_ENVIO"] + 1, fecha_envio)
            hoja.update_cell(numero_fila, idx["ID_MENSAJE"] + 1, gmail_id)
            hoja.update_cell(numero_fila, idx["ERROR"] + 1, "")
            hoja.update_cell(numero_fila, idx["ESTADO"] + 1, "ENVIADO")
            enviados += 1
            detalle.append({"ID_ENVIO": id_envio, "EMAIL": email, "RESULTADO": "ENVIADO"})
        except Exception as e:
            # ERROR no se reintenta automáticamente: requiere revisión explícita.
            hoja.update_cell(numero_fila, idx["ERROR"] + 1, str(e)[:500])
            hoja.update_cell(numero_fila, idx["ESTADO"] + 1, "ERROR")
            errores += 1
            detalle.append({"ID_ENVIO": id_envio, "EMAIL": email, "RESULTADO": f"ERROR: {e}"})

        campanas_tocadas.add(id_campana)

    # Recalcular contadores y estado de cada campaña tocada.
    for id_campana in campanas_tocadas:
        _recalcular_campana_desde_cola(id_campana)

    st.cache_data.clear()
    return {
        "enviados": enviados,
        "errores": errores,
        "omitidos": omitidos,
        "detalle": detalle,
    }


def _recalcular_campana_desde_cola(id_campana):
    archivo = obtener_archivo()
    hoja_cola = archivo.worksheet("COLA_ENVIO")
    valores = hoja_cola.get_all_values()
    if len(valores) <= 1:
        return

    enc = [str(x).strip() for x in valores[0]]
    if "ID_CAMPAÑA" not in enc or "ESTADO" not in enc:
        return
    i_camp = enc.index("ID_CAMPAÑA")
    i_estado = enc.index("ESTADO")

    estados = []
    for f in valores[1:]:
        camp = str(f[i_camp] if len(f) > i_camp else "").strip()
        if camp == str(id_campana).strip():
            estados.append(str(f[i_estado] if len(f) > i_estado else "").strip().upper())

    if not estados:
        return

    total = len(estados)
    enviados = sum(e == "ENVIADO" for e in estados)
    errores = sum(e in {"ERROR", "BLOQUEADO"} for e in estados)
    pendientes = sum(e in {"BORRADOR", "PENDIENTE", "ENVIANDO"} for e in estados)

    if pendientes > 0:
        estado_camp = "EN PROCESO" if enviados or errores else "PROGRAMADA"
    elif errores > 0:
        estado_camp = "FINALIZADA CON ERRORES"
    else:
        estado_camp = "FINALIZADA"

    _actualizar_campos_campana(
        id_campana,
        {
            "TOTAL_CLIENTES": total,
            "ENVIADOS": enviados,
            "PENDIENTES": pendientes,
            "ERRORES": errores,
            "ESTADO": estado_camp,
        },
    )


# ============================================================
# ESTILOS
# ============================================================

st.markdown(
    """
    <style>

    .block-container {
        padding-top: 2.2rem;
        padding-bottom: 2rem;
        max-width: 1500px;
    }

    [data-testid="stSidebar"] {
        background: linear-gradient(
            180deg,
            #37317e 0%,
            #292463 100%
        );
    }

    [data-testid="stSidebar"] * {
        color: white;
    }

    .titulo {
        font-size: 42px;
        line-height: 1.2;
        font-weight: 800;
        color: #37317e;
        margin-bottom: 5px;
    }

    .subtitulo {
        font-size: 18px;
        color: #737688;
        margin-bottom: 25px;
    }

    .pab-card {
        background: #ffffff;
        border: 1px solid #e7e7ef;
        border-radius: 16px;
        padding: 18px;
        margin-bottom: 12px;
    }

    .estado-ok {
        color: #159b69;
        font-weight: 700;
    }

    .estado-pendiente {
        color: #d69b00;
        font-weight: 700;
    }

    .estado-hoy {
        color: #d94a4a;
        font-weight: 700;
    }

    </style>
    """,
    unsafe_allow_html=True
)


# ============================================================
# GOOGLE SHEETS
# ============================================================

@st.cache_resource(show_spinner=False)
def obtener_gc():

    # --------------------------------------------------------
    # STREAMLIT CLOUD
    # Usa la cuenta de servicio guardada en Secrets
    # --------------------------------------------------------

    if "MI_JSON" in st.secrets:

        info = json.loads(
            st.secrets["MI_JSON"]
        )

        scopes = [
            "https://www.googleapis.com/auth/spreadsheets",
            "https://www.googleapis.com/auth/drive"
        ]

        credentials = (
            Credentials
            .from_service_account_info(
                info,
                scopes=scopes
            )
        )

    # --------------------------------------------------------
    # COLAB
    # Mantener compatibilidad para pruebas
    # --------------------------------------------------------

    else:

        credentials, _ = (
            google.auth.default()
        )

    return _gspread_client_with_retry(credentials)


@st.cache_resource(show_spinner=False)
def obtener_archivo():

    gc = obtener_gc()

    return gc.open_by_key(
        SPREADSHEET_ID
    )


@st.cache_data(ttl=600, show_spinner=False)
def cargar_hoja(nombre):
    """Lee una hoja con values_get: evita worksheet(), que pide metadata extra a Sheets."""
    archivo = obtener_archivo()
    nombre_seguro = str(nombre).replace("'", "''")
    respuesta = archivo.values_get(f"'{nombre_seguro}'!A:ZZ")
    valores = respuesta.get("values", [])

    if not valores:
        return pd.DataFrame()

    encabezados = valores[0]

    encabezados_finales = []
    usados = {}

    for i, encabezado in enumerate(encabezados):

        encabezado = str(
            encabezado
        ).strip()

        if not encabezado:
            encabezado = f"COLUMNA_{i+1}"

        if encabezado in usados:

            usados[encabezado] += 1

            encabezado = (
                f"{encabezado}_{usados[encabezado]}"
            )

        else:

            usados[encabezado] = 1

        encabezados_finales.append(
            encabezado
        )

    if len(valores) == 1:

        return pd.DataFrame(
            columns=encabezados_finales
        )

    # Google Sheets omite las celdas vacías al final de cada fila.
    # Normalizamos todas las filas al mismo ancho que los encabezados.
    ancho = len(encabezados_finales)
    filas_normalizadas = []
    for fila in valores[1:]:
        fila = list(fila)
        if len(fila) < ancho:
            fila = fila + [""] * (ancho - len(fila))
        elif len(fila) > ancho:
            fila = fila[:ancho]
        filas_normalizadas.append(fila)

    df = pd.DataFrame(
        filas_normalizadas,
        columns=encabezados_finales
    )

    df = df[
        ~df.apply(
            lambda fila:
            fila.astype(str)
            .str.strip()
            .eq("")
            .all(),
            axis=1
        )
    ].copy()

    return df


# ============================================================
# FUNCIONES AUXILIARES
# ============================================================

def normalizar(valor):

    texto = str(
        valor or ""
    ).strip()

    texto = unicodedata.normalize(
        "NFD",
        texto
    )

    texto = "".join(
        x for x in texto
        if unicodedata.category(x) != "Mn"
    )

    return texto.upper()


def es_true(valor):

    return normalizar(valor) in {
        "TRUE",
        "VERDADERO",
        "SI",
        "1",
        "X"
    }


def convertir_fechas(serie):

    return pd.to_datetime(
        serie,
        errors="coerce",
        dayfirst=True
    )


def numero(valor):

    texto = str(
        valor or ""
    ).strip()

    if not texto:
        return 0.0

    texto = (
        texto
        .replace("$", "")
        .replace("COP", "")
        .replace(" ", "")
    )

    # 4,034,000
    if "," in texto and "." not in texto:
        texto = texto.replace(",", "")

    # 4.034.000
    elif "." in texto and "," not in texto:

        partes = texto.split(".")

        if len(partes) > 1 and all(
            len(p) == 3
            for p in partes[1:]
        ):
            texto = "".join(partes)

    # 4.034.000,50
    elif "." in texto and "," in texto:

        texto = (
            texto
            .replace(".", "")
            .replace(",", ".")
        )

    texto = re.sub(
        r"[^0-9.\-]",
        "",
        texto
    )

    try:
        return float(texto)

    except Exception:
        return 0.0


def moneda(valor):

    try:

        return (
            "$"
            + f"{float(valor):,.0f}"
            .replace(",", ".")
        )

    except Exception:

        return "$0"


def fecha_larga_pab(valor):
    try:
        d = pd.to_datetime(valor, dayfirst=True, errors="coerce")
        if pd.isna(d):
            return str(valor or "").strip()
        meses = ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto", "septiembre", "octubre", "noviembre", "diciembre"]
        return f"{d.day} de {meses[d.month - 1]} de {d.year}"
    except Exception:
        return str(valor or "").strip()


def html_pab_bravo(nombre, fecha_pab, valor_pab, dias):
    """Correo PaB inspirado en la pieza visual Bravo, construido en HTML dinámico."""
    import html as _html
    nombre = _html.escape(str(nombre or "Cliente").strip() or "Cliente")
    fecha_txt = _html.escape(fecha_larga_pab(fecha_pab) or "Fecha por confirmar")
    valor_txt = _html.escape(moneda(numero(valor_pab)))
    dias = int(numero(dias))
    if dias == 0:
        titulo_1, titulo_2 = "Tu pago a banco", "es hoy"
        recordatorio_1, recordatorio_2 = "Tu pago es", "hoy"
        bajada = "Queremos recordarte que hoy corresponde la fecha programada de tu pago a banco."
    else:
        titulo_1, titulo_2 = "Tu próximo pago", "está cerca"
        recordatorio_1, recordatorio_2 = "Faltan 3 días", "para tu pago a banco."
        bajada = "Queremos recordarte la fecha programada de tu pago a banco."

    return f'''<!doctype html><html><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"></head>
<body style="margin:0;padding:0;background:#f4f5f9;font-family:Arial,Helvetica,sans-serif;color:#525b82;">
<table role="presentation" width="100%" cellspacing="0" cellpadding="0" border="0" style="background:#f4f5f9;width:100%;border-collapse:collapse;"><tr><td align="center" style="padding:18px 8px;">
<table role="presentation" width="700" cellspacing="0" cellpadding="0" border="0" style="width:700px;max-width:700px;background:#fff;border-collapse:collapse;border-top:6px solid #38278f;">
<tr><td style="padding:26px 48px 10px;"><table role="presentation" width="100%" cellspacing="0" cellpadding="0" border="0"><tr><td width="68%" align="center"><img src="{BRAVO_LOGO_URL}" width="170" alt="Bravo" style="display:block;width:170px;height:auto;border:0;margin:0 auto 6px;"><div style="font-size:12px;line-height:18px;color:#7a82a1;">Soluciones financieras para un mejor futuro</div></td><td width="32%" align="right" valign="top" style="font-size:12px;line-height:16px;color:#6f789a;font-weight:bold;padding-top:8px;">TU TRANQUILIDAD<br>TAMBIÉN CUENTA</td></tr></table></td></tr>
<tr><td style="padding:20px 48px 0;"><table role="presentation" width="100%" cellspacing="0" cellpadding="0" border="0"><tr><td width="66%" valign="middle" style="font-size:42px;line-height:43px;font-weight:800;letter-spacing:-1px;color:#35238f;">{titulo_1}<br><span style="color:#08b9bd;">{titulo_2}</span></td><td width="34%" align="center" valign="middle"><table role="presentation" width="132" height="132" cellspacing="0" cellpadding="0" border="0" style="width:132px;height:132px;background:#f2f0ff;border-radius:66px;"><tr><td align="center" valign="middle" style="font-size:70px;line-height:80px;">&#128197;</td></tr></table></td></tr></table></td></tr>
<tr><td style="padding:6px 48px 20px;font-size:18px;line-height:26px;color:#525b82;">{bajada}</td></tr>
<tr><td style="padding:8px 48px 10px;font-size:18px;line-height:27px;color:#525b82;">Hola <strong style="color:#2d2088;">{nombre},</strong></td></tr>
<tr><td style="padding:0 48px 20px;font-size:17px;line-height:26px;color:#525b82;">Te recordamos que, según tu acuerdo, la próxima fecha de pago a banco es la siguiente:</td></tr>
<tr><td style="padding:0 48px 18px;"><table role="presentation" width="100%" cellspacing="0" cellpadding="0" border="0" style="background:#f5f3ff;border-radius:14px;border-collapse:separate;"><tr><td width="50%" style="padding:22px;border-right:1px solid #dcd9f0;"><table role="presentation" cellspacing="0" cellpadding="0" border="0"><tr><td width="58" valign="middle"><table role="presentation" width="48" height="48" cellspacing="0" cellpadding="0" border="0" style="background:#e9e5ff;border-radius:24px;"><tr><td align="center" style="font-size:25px;">&#128197;</td></tr></table></td><td><div style="font-size:15px;color:#596184;">Fecha de pago</div><div style="font-size:22px;line-height:27px;font-weight:800;color:#251780;">{fecha_txt}</div></td></tr></table></td><td width="50%" style="padding:22px;"><table role="presentation" cellspacing="0" cellpadding="0" border="0"><tr><td width="58"><table role="presentation" width="48" height="48" cellspacing="0" cellpadding="0" border="0" style="background:#e9e5ff;border-radius:24px;"><tr><td align="center" style="font-size:26px;color:#35238f;font-weight:bold;">$</td></tr></table></td><td><div style="font-size:15px;color:#596184;">Valor del pago</div><div style="font-size:24px;line-height:29px;font-weight:800;color:#251780;">{valor_txt}</div></td></tr></table></td></tr></table></td></tr>
<tr><td style="padding:0 48px 22px;"><table role="presentation" width="100%" cellspacing="0" cellpadding="0" border="0" style="background:#e9fbfc;border-radius:14px;"><tr><td width="86" align="center" style="padding:18px 0;font-size:34px;">&#9200;</td><td style="padding:16px 20px;border-left:1px solid #c6e9ed;"><div style="font-size:25px;line-height:28px;font-weight:800;color:#08aaaf;">{recordatorio_1}</div><div style="font-size:17px;line-height:24px;color:#525b82;">{recordatorio_2}</div></td></tr></table></td></tr>
<tr><td style="padding:0 48px 18px;font-size:16px;line-height:25px;color:#525b82;">Una vez realices el pago, recuerda conservar el soporte correspondiente.<br>Si tienes alguna duda o necesitas apoyo, nuestro equipo está listo para acompañarte.</td></tr>
<tr><td style="padding:4px 48px 28px;"><table role="presentation" width="100%" cellspacing="0" cellpadding="0" border="0"><tr><td align="center" bgcolor="#08b9bd" style="border-radius:14px;"><a href="https://wa.me/{BRAVO_WHATSAPP}" style="display:block;padding:18px 22px;color:#fff;text-decoration:none;font-size:19px;line-height:23px;font-weight:800;">&#9742; &nbsp; Habla con nosotros por WhatsApp &nbsp; &#8594;</a></td></tr></table></td></tr>
<tr><td style="padding:18px 38px 28px;"><table role="presentation" width="100%" cellspacing="0" cellpadding="0" border="0"><tr><td width="33%" style="padding:0 10px;text-align:center;color:#525b82;font-size:12px;line-height:17px;"><div style="font-size:28px;color:#35238f;">&#9993;</div><strong style="display:block;color:#2d2088;font-size:15px;line-height:18px;margin:7px 0 4px;">Resuelve<br>tus dudas</strong>Nuestro equipo<br>te acompaña.</td><td width="34%" style="padding:0 10px;text-align:center;color:#525b82;font-size:12px;line-height:17px;"><div style="font-size:28px;color:#35238f;">&#9671;</div><strong style="display:block;color:#2d2088;font-size:15px;line-height:18px;margin:7px 0 4px;">Tu información<br>está segura</strong>Tratamos tus datos<br>con confidencialidad.</td><td width="33%" style="padding:0 10px;text-align:center;color:#525b82;font-size:12px;line-height:17px;"><div style="font-size:28px;color:#35238f;">&#9675;</div><strong style="display:block;color:#2d2088;font-size:15px;line-height:18px;margin:7px 0 4px;">Juntos es<br>posible</strong>Seguimos a tu lado<br>en este proceso.</td></tr></table></td></tr>
<tr><td style="padding:20px 48px;border-top:1px solid #dfe2ed;"><table role="presentation" width="100%" cellspacing="0" cellpadding="0" border="0"><tr><td width="34%"><img src="{BRAVO_LOGO_URL}" width="115" alt="Bravo" style="display:block;width:115px;height:auto;border:0;"></td><td width="66%" style="padding-left:24px;border-left:1px solid #dfe2ed;color:#525b82;font-size:12px;line-height:19px;"><strong style="font-size:14px;color:#2d2088;">Bravo S.A.S.</strong><br>&#9742; {BRAVO_WHATSAPP_DISPLAY}<br>Lunes a viernes, 8:00 a.m. - 6:00 p.m.</td></tr></table></td></tr>
<tr><td height="18" style="height:18px;background:#f3f0ff;border-bottom:5px solid #10bcc6;font-size:0;line-height:0;">&nbsp;</td></tr>
</table></td></tr></table></body></html>'''


def aviso_generado(valor):

    texto = normalizar(valor)

    return texto in {
        "GENERADO",
        "ENVIADO",
        "TRUE",
        "SI"
    }


# ============================================================
# PLANTILLAS VISUALES DE MORA
# ============================================================

def _html_final_para_preview(cuerpo):
    cuerpo = str(cuerpo or "")
    if re.search(r"<\s*(html|body|table)\b", cuerpo, flags=re.I):
        return cuerpo
    return envolver_html_bravo(cuerpo)


def html_mora_bravo(nombre, mora, id_plantilla="T001"):
    import html as _html

    nombre = _html.escape(str(nombre or "Cliente").strip() or "Cliente")
    idp = str(id_plantilla or "T001").strip().upper()

    configuracion = {
        "T001": {
            "titulo_1": "Tu acuerdo",
            "titulo_2": "necesita atención",
            "mensaje": "Identificamos que el pago correspondiente a tu acuerdo se encuentra pendiente. Queremos ayudarte a regularizarlo cuanto antes y mantener tu proceso al día.",
            "destacado": "Aún estás a tiempo",
            "destacado_2": "de ponerte al día con tu acuerdo.",
            "accion": "Cuéntanos cómo podemos ayudarte",
            "repercusiones": [
                "Reportes negativos ante centrales de riesgo",
                "Notificaciones de cobro constantes",
            ],
        },
        "T030": {
            "titulo_1": "Queremos ayudarte",
            "titulo_2": "a ponerte al día",
            "mensaje": "Tu acuerdo presenta un pago pendiente y queremos acompañarte para encontrar una alternativa que te permita regularizar tu situación.",
            "destacado": "Hablemos de tu caso",
            "destacado_2": "podemos revisar contigo las opciones disponibles.",
            "accion": "Revisar mi situación por WhatsApp",
            "repercusiones": [
                "Intereses de mora",
                "Gastos de cobranza",
            ],
        },
        "T060": {
            "titulo_1": "Tu proceso",
            "titulo_2": "requiere atención",
            "mensaje": "Tu acuerdo continúa con pagos pendientes. Es importante revisar tu situación para definir una alternativa y evitar que el atraso siga avanzando.",
            "destacado": "Podemos buscar una alternativa",
            "destacado_2": "para ayudarte a retomar tu acuerdo.",
            "accion": "Hablar con el equipo Bravo",
            "repercusiones": [
                "Hacer efectivo el pagaré",
                "No posibilidad de negociación de comisiones pendientes",
                "Reportes negativos ante centrales de riesgo",
            ],
        },
        "T090": {
            "titulo_1": "Es importante",
            "titulo_2": "que hablemos",
            "mensaje": "Tu acuerdo presenta un atraso prolongado. Queremos revisar contigo las opciones disponibles para regularizar tu situación y definir los próximos pasos de tu proceso.",
            "destacado": "Revisemos tu caso hoy",
            "destacado_2": "nuestro equipo está disponible para orientarte.",
            "accion": "Contactar a Bravo por WhatsApp",
            "repercusiones": [
                "Cobro prejurídico",
                "Hacer efectivo el pagaré",
            ],
        },
    }

    cfg = configuracion.get(idp, configuracion["T001"])
    dias_visibles = {"T001": 1, "T030": 30, "T060": 60, "T090": 90}.get(idp)
    if dias_visibles is not None:
        mora_txt = f"{dias_visibles} día en mora" if dias_visibles == 1 else f"{dias_visibles} días en mora"
    else:
        mora_txt = _html.escape(str(mora or "Pago pendiente").strip() or "Pago pendiente")

    repercusiones_html = "".join(
        f"""<tr>
<td width="34" valign="top" style="padding:7px 0 7px 2px;">
<div style="width:25px;height:25px;line-height:25px;text-align:center;background:#fff0f3;border-radius:13px;color:#c73762;font-size:13px;font-weight:800;">{i}</div>
</td>
<td valign="top" style="padding:8px 0 7px 8px;font-size:15px;line-height:22px;color:#525b82;">{_html.escape(item)}</td>
</tr>"""
        for i, item in enumerate(cfg.get("repercusiones", []), start=1)
    )

    return f'''<!doctype html>
<html><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"></head>
<body style="margin:0;padding:0;background:#f4f5f9;font-family:Arial,Helvetica,sans-serif;color:#525b82;">
<table role="presentation" width="100%" cellspacing="0" cellpadding="0" border="0" style="width:100%;background:#f4f5f9;border-collapse:collapse;"><tr><td align="center" style="padding:18px 8px;">
<table role="presentation" width="700" cellspacing="0" cellpadding="0" border="0" style="width:700px;max-width:700px;background:#fff;border-collapse:collapse;border-top:6px solid #38278f;">

<tr><td style="padding:26px 48px 10px;"><table role="presentation" width="100%" cellspacing="0" cellpadding="0" border="0"><tr>
<td width="68%" align="center"><img src="{BRAVO_LOGO_URL}" width="170" alt="Bravo" style="display:block;width:170px;height:auto;border:0;margin:0 auto 6px;"><div style="font-size:12px;line-height:18px;color:#7a82a1;">Soluciones financieras para un mejor futuro</div></td>
<td width="32%" align="right" valign="top" style="font-size:12px;line-height:16px;color:#6f789a;font-weight:bold;padding-top:8px;">TU TRANQUILIDAD<br>TAMBIÉN CUENTA</td>
</tr></table></td></tr>

<tr><td style="padding:24px 48px 4px;"><table role="presentation" width="100%" cellspacing="0" cellpadding="0" border="0"><tr>
<td width="68%" valign="middle" style="font-size:40px;line-height:42px;font-weight:800;letter-spacing:-1px;color:#35238f;">{cfg["titulo_1"]}<br><span style="color:#08b9bd;">{cfg["titulo_2"]}</span></td>
<td width="32%" align="center"><table role="presentation" width="124" height="124" cellspacing="0" cellpadding="0" border="0" style="width:124px;height:124px;background:#f2f0ff;border-radius:62px;"><tr><td align="center" valign="middle" style="font-size:58px;">&#128172;</td></tr></table></td>
</tr></table></td></tr>

<tr><td style="padding:12px 48px 10px;font-size:18px;line-height:27px;color:#525b82;">Hola <strong style="color:#2d2088;">{nombre},</strong></td></tr>
<tr><td style="padding:0 48px 22px;font-size:17px;line-height:27px;color:#525b82;">{cfg["mensaje"]}</td></tr>

<tr><td style="padding:0 48px 18px;"><table role="presentation" width="100%" cellspacing="0" cellpadding="0" border="0" style="background:#f5f3ff;border-radius:14px;"><tr>
<td width="82" align="center" style="padding:20px 0;font-size:34px;">&#128197;</td>
<td style="padding:18px 20px;border-left:1px solid #dcd9f0;"><div style="font-size:14px;line-height:20px;color:#596184;">Estado de tu acuerdo</div><div style="font-size:23px;line-height:29px;font-weight:800;color:#251780;">{mora_txt}</div></td>
</tr></table></td></tr>

<tr><td style="padding:0 48px 18px;">
<table role="presentation" width="100%" cellspacing="0" cellpadding="0" border="0" style="background:#fff7f8;border:1px solid #f2d7df;border-radius:14px;">
<tr><td style="padding:18px 22px 10px;">
<div style="font-size:13px;line-height:18px;font-weight:800;letter-spacing:.5px;color:#c73762;text-transform:uppercase;">Ten presente</div>
<div style="font-size:20px;line-height:27px;font-weight:800;color:#35238f;margin-top:3px;">El atraso puede generar repercusiones como:</div>
</td></tr>
<tr><td style="padding:0 22px 16px;">
<table role="presentation" width="100%" cellspacing="0" cellpadding="0" border="0">
{repercusiones_html}
</table>
</td></tr>
</table>
</td></tr>

<tr><td style="padding:0 48px 22px;"><table role="presentation" width="100%" cellspacing="0" cellpadding="0" border="0" style="background:#e9fbfc;border-radius:14px;"><tr>
<td width="86" align="center" style="padding:18px 0;font-size:34px;">&#10003;</td>
<td style="padding:16px 20px;border-left:1px solid #c6e9ed;"><div style="font-size:24px;line-height:29px;font-weight:800;color:#08aaaf;">{cfg["destacado"]}</div><div style="font-size:16px;line-height:24px;color:#525b82;">{cfg["destacado_2"]}</div></td>
</tr></table></td></tr>

<tr><td style="padding:0 48px 18px;font-size:16px;line-height:25px;color:#525b82;">Si tuviste alguna dificultad con tu pago o tu situación cambió, escríbenos. Nuestro equipo está listo para revisar tu caso y orientarte.</td></tr>

<tr><td style="padding:4px 48px 28px;"><table role="presentation" width="100%" cellspacing="0" cellpadding="0" border="0"><tr><td align="center" bgcolor="#08b9bd" style="border-radius:14px;">
<a href="https://wa.me/{BRAVO_WHATSAPP}" style="display:block;padding:18px 22px;color:#fff;text-decoration:none;font-size:19px;line-height:23px;font-weight:800;">&#9742; &nbsp; {cfg["accion"]} &nbsp; &#8594;</a>
</td></tr></table></td></tr>

<tr><td style="padding:18px 38px 28px;"><table role="presentation" width="100%" cellspacing="0" cellpadding="0" border="0"><tr>
<td width="33%" style="padding:0 10px;text-align:center;color:#525b82;font-size:12px;line-height:17px;"><div style="font-size:28px;color:#35238f;">&#9993;</div><strong style="display:block;color:#2d2088;font-size:15px;line-height:18px;margin:7px 0 4px;">Resuelve<br>tus dudas</strong>Nuestro equipo<br>te acompaña.</td>
<td width="34%" style="padding:0 10px;text-align:center;color:#525b82;font-size:12px;line-height:17px;"><div style="font-size:28px;color:#35238f;">&#9671;</div><strong style="display:block;color:#2d2088;font-size:15px;line-height:18px;margin:7px 0 4px;">Tu información<br>está segura</strong>Tratamos tus datos<br>con confidencialidad.</td>
<td width="33%" style="padding:0 10px;text-align:center;color:#525b82;font-size:12px;line-height:17px;"><div style="font-size:28px;color:#35238f;">&#9675;</div><strong style="display:block;color:#2d2088;font-size:15px;line-height:18px;margin:7px 0 4px;">Juntos es<br>posible</strong>Seguimos a tu lado<br>en este proceso.</td>
</tr></table></td></tr>

<tr><td style="padding:20px 48px;border-top:1px solid #dfe2ed;"><table role="presentation" width="100%" cellspacing="0" cellpadding="0" border="0"><tr>
<td width="34%"><img src="{BRAVO_LOGO_URL}" width="115" alt="Bravo" style="display:block;width:115px;height:auto;border:0;"></td>
<td width="66%" style="padding-left:24px;border-left:1px solid #dfe2ed;color:#525b82;font-size:12px;line-height:19px;"><strong style="font-size:14px;color:#2d2088;">Bravo S.A.S.</strong><br>&#9742; {BRAVO_WHATSAPP_DISPLAY}<br>Lunes a viernes, 8:00 a.m. - 6:00 p.m.</td>
</tr></table></td></tr>

<tr><td height="18" style="height:18px;background:#f3f0ff;border-bottom:5px solid #10bcc6;font-size:0;line-height:0;">&nbsp;</td></tr>
</table></td></tr></table></body></html>'''


def plantilla_prevencion_virtual():
    return pd.Series({
        "ID_PLANTILLA": PREVENCION_TEMPLATE_ID,
        "NOMBRE": "Prevención · próximo pago",
        "ASUNTO": "Tu próximo pago está cerca | Bravo",
        "CUERPO": "",
        "ESTADO": "ACTIVA",
    })


def html_prevencion_bravo(nombre, fecha_proximo_pago):
    """Plantilla preventiva manual. No decide destinatarios ni automatiza envíos."""
    import html as _html
    nombre = _html.escape(str(nombre or "Cliente").strip() or "Cliente")
    fecha_txt = _html.escape(fecha_larga_pab(fecha_proximo_pago) or "Fecha por confirmar")
    wa_ayuda = f"https://wa.me/{BRAVO_WHATSAPP}?text=" + requests.utils.quote("Hola, necesito ayuda con mi próximo pago de Bravo.")
    return f'''<!doctype html><html><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"></head>
<body style="margin:0;padding:0;background:#f4f5f9;font-family:Arial,Helvetica,sans-serif;color:#525b82;">
<table role="presentation" width="100%" cellspacing="0" cellpadding="0" border="0" style="background:#f4f5f9;width:100%;border-collapse:collapse;"><tr><td align="center" style="padding:18px 8px;">
<table role="presentation" width="700" cellspacing="0" cellpadding="0" border="0" style="width:700px;max-width:700px;background:#fff;border-collapse:collapse;border-top:6px solid #38278f;">
<tr><td style="padding:26px 48px 10px;"><table role="presentation" width="100%"><tr><td width="68%" align="center"><img src="{BRAVO_LOGO_URL}" width="170" alt="Bravo" style="display:block;width:170px;height:auto;border:0;margin:0 auto 6px;"><div style="font-size:12px;line-height:18px;color:#7a82a1;">Soluciones financieras para un mejor futuro</div></td><td width="32%" align="right" valign="top" style="font-size:12px;line-height:16px;color:#6f789a;font-weight:bold;padding-top:8px;">TU TRANQUILIDAD<br>TAMBIÉN CUENTA</td></tr></table></td></tr>
<tr><td style="padding:20px 48px 4px;"><table role="presentation" width="100%"><tr><td width="68%" style="font-size:40px;line-height:43px;font-weight:800;letter-spacing:-1px;color:#35238f;">Tu próximo pago<br><span style="color:#08b9bd;">está cerca</span></td><td width="32%" align="center" style="font-size:66px;">&#128197;</td></tr></table></td></tr>
<tr><td style="padding:12px 48px 10px;font-size:18px;line-height:27px;">Hola <strong style="color:#2d2088;">{nombre},</strong></td></tr>
<tr><td style="padding:0 48px 22px;font-size:17px;line-height:27px;">Queremos ayudarte a mantener tu proceso al día. Tu próximo pago está programado para:</td></tr>
<tr><td style="padding:0 48px 22px;"><table role="presentation" width="100%" style="background:#f5f3ff;border-radius:14px;"><tr><td width="82" align="center" style="padding:20px 0;font-size:34px;">&#128197;</td><td style="padding:18px 20px;border-left:1px solid #dcd9f0;"><div style="font-size:14px;color:#596184;">Próxima fecha de pago</div><div style="font-size:24px;line-height:30px;font-weight:800;color:#251780;">{fecha_txt}</div></td></tr></table></td></tr>
<tr><td style="padding:0 48px 18px;font-size:16px;line-height:25px;">Si todo está listo, puedes confirmarnos que realizarás tu pago. Si tuviste algún inconveniente o necesitas apoyo, escríbenos y revisamos tu caso contigo.</td></tr>
<tr><td style="padding:4px 48px 10px;"><table role="presentation" width="100%"><tr><td align="center" bgcolor="#08b9bd" style="border-radius:14px;"><a href="https://wa.me/{BRAVO_WHATSAPP}?text=Voy%20a%20realizar%20mi%20pago" style="display:block;padding:17px 22px;color:#fff;text-decoration:none;font-size:18px;font-weight:800;">&#10003; &nbsp; Voy a realizar mi pago</a></td></tr></table></td></tr>
<tr><td style="padding:4px 48px 28px;"><table role="presentation" width="100%"><tr><td align="center" style="border:2px solid #40318f;border-radius:14px;"><a href="{wa_ayuda}" style="display:block;padding:15px 22px;color:#40318f;text-decoration:none;font-size:18px;font-weight:800;">&#9742; &nbsp; Necesito ayuda con mi pago</a></td></tr></table></td></tr>
<tr><td style="padding:20px 48px;border-top:1px solid #dfe2ed;"><table role="presentation" width="100%"><tr><td width="34%"><img src="{BRAVO_LOGO_URL}" width="115" alt="Bravo" style="display:block;width:115px;height:auto;border:0;"></td><td width="66%" style="padding-left:24px;border-left:1px solid #dfe2ed;color:#525b82;font-size:12px;line-height:19px;"><strong style="font-size:14px;color:#2d2088;">Bravo S.A.S.</strong><br>&#9742; {BRAVO_WHATSAPP_DISPLAY}<br>Lunes a viernes, 8:00 a.m. - 6:00 p.m.</td></tr></table></td></tr>
<tr><td height="18" style="height:18px;background:#f3f0ff;border-bottom:5px solid #10bcc6;font-size:0;line-height:0;">&nbsp;</td></tr>
</table></td></tr></table></body></html>'''


def construir_html_campana(id_plantilla, fila, cuerpo_base=""):
    idp = str(id_plantilla or "").strip().upper()

    if idp in {"T001", "T030", "T060", "T090"}:
        return html_mora_bravo(
            nombre=fila.get("NOMBRE", ""),
            mora=fila.get("MORA", ""),
            id_plantilla=idp,
        )

    if idp == ALIANZAS_TEMPLATE_ID:
        return html_alianzas_bravo(fila.get("NOMBRE", ""), fila.get("BANCO", ""))

    if idp == ALIANZAS_DE_TEMPLATE_ID:
        return html_deposito_extra(fila.get("NOMBRE", ""), fila.get("BANCO", ""), fila.get("DE_TRADICIONAL", ""), BRAVO_LOGO_URL, ALIANZAS_WHATSAPP)

    if idp == PREVENCION_TEMPLATE_ID:
        return html_prevencion_bravo(fila.get("NOMBRE", ""), fila.get("FECHA_PROXIMO_PAGO", ""))

    if idp in PLANTILLAS_BENEFICIOS:
        return html_beneficio_bravo(fila.get("NOMBRE", ""), idp)

    cuerpo = reemplazar_variables_genericas(cuerpo_base, fila)
    return _html_final_para_preview(cuerpo)


# ============================================================
# PLANTILLA VISUAL ALIANZAS
# ============================================================
def html_alianzas_bravo(nombre, nombre_banco):
    import html as _html
    nombre = _html.escape(str(nombre or "Cliente").strip() or "Cliente")
    banco = _html.escape(str(nombre_banco or "tu entidad financiera").strip() or "tu entidad financiera")
    plantilla = '<!doctype html><html><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"></head>\n<body style="margin:0;padding:0;background:#f4f5f9;font-family:Arial,Helvetica,sans-serif;color:#525b82;">\n<table role="presentation" width="100%" cellspacing="0" cellpadding="0" border="0" style="width:100%;background:#f4f5f9;border-collapse:collapse;"><tr><td align="center" style="padding:18px 8px;">\n<table role="presentation" width="700" cellspacing="0" cellpadding="0" border="0" style="width:700px;max-width:700px;background:#fff;border-collapse:collapse;border-top:6px solid #38278f;">\n<tr><td style="padding:26px 48px 10px;"><table width="100%" role="presentation"><tr><td width="68%" align="center"><img src="{BRAVO_LOGO_URL}" width="170" alt="Bravo" style="display:block;width:170px;height:auto;border:0;margin:0 auto 6px;"><div style="font-size:12px;line-height:18px;color:#7a82a1;">Soluciones financieras para un mejor futuro</div></td><td width="32%" align="right" valign="top" style="font-size:12px;line-height:16px;color:#6f789a;font-weight:bold;padding-top:8px;">UNA OPORTUNIDAD<br>PARA TI</td></tr></table></td></tr>\n<tr><td style="padding:24px 48px 4px;"><table width="100%" role="presentation"><tr><td width="68%" style="font-size:38px;line-height:42px;font-weight:800;letter-spacing:-1px;color:#35238f;">¡Grandes noticias!<br><span style="color:#08b9bd;">Logramos una oferta especial</span></td><td width="32%" align="center"><table width="124" height="124" role="presentation" style="width:124px;height:124px;background:#f2f0ff;border-radius:62px;"><tr><td align="center" style="font-size:58px;">&#128640;</td></tr></table></td></tr></table></td></tr>\n<tr><td style="padding:12px 48px 10px;font-size:18px;line-height:27px;">Hola <strong style="color:#2d2088;">{nombre},</strong></td></tr>\n<tr><td style="padding:0 48px 22px;font-size:17px;line-height:27px;">Gracias a las gestiones con nuestros aliados estratégicos, hemos conseguido un <strong>descuento exclusivo para tu deuda con {banco}</strong>. Con este beneficio lograrás saldar tu deuda con un monto menor al previsto en tu plan de liquidación.</td></tr>\n<tr><td style="padding:0 48px 18px;"><table width="100%" role="presentation" style="background:#f5f3ff;border-radius:14px;"><tr><td width="82" align="center" style="padding:20px 0;font-size:34px;">&#127991;</td><td style="padding:18px 20px;border-left:1px solid #dcd9f0;"><div style="font-size:14px;color:#596184;">Entidad bancaria</div><div style="font-size:23px;line-height:29px;font-weight:800;color:#251780;">{banco}</div></td></tr></table></td></tr>\n<tr><td style="padding:0 48px 18px;"><table width="100%" role="presentation" style="background:#f0faf7;border:1px solid #cceee5;border-radius:14px;"><tr><td style="padding:18px 22px 10px;"><div style="font-size:13px;font-weight:800;letter-spacing:.5px;color:#08aaaf;text-transform:uppercase;">Beneficio Exclusivo</div><div style="font-size:20px;line-height:27px;font-weight:800;color:#35238f;margin-top:3px;">¿Por qué tomar esta oferta?</div></td></tr><tr><td style="padding:0 22px 16px;font-size:15px;line-height:22px;">\n<div style="padding:6px 0;"><strong style="color:#35238f;">• Máximo descuento posible:</strong> Un descuento superior al proyectado inicialmente.</div>\n<div style="padding:6px 0;"><strong style="color:#35238f;">• Recupera tu tranquilidad financiera:</strong> Vuelves a abrirte paso en el sistema financiero.</div>\n<div style="padding:6px 0;"><strong style="color:#35238f;">• Cierre definitivo:</strong> Aseguras una liquidación definitiva en condiciones favorables.</div></td></tr></table></td></tr>\n<tr><td style="padding:0 48px 22px;"><table width="100%" role="presentation" style="background:#e9fbfc;border-radius:14px;"><tr><td width="86" align="center" style="padding:18px 0;font-size:34px;">&#129309;</td><td style="padding:16px 20px;border-left:1px solid #c6e9ed;"><div style="font-size:24px;line-height:29px;font-weight:800;color:#08aaaf;">Contacta tu negociador</div><div style="font-size:16px;line-height:24px;">Estamos listos para acompañarte y diseñar la mejor opción de pago adaptada a tus necesidades.</div></td></tr></table></td></tr>\n<tr><td style="padding:0 48px 18px;font-size:16px;line-height:25px;">Queremos ayudarte a aprovechar esta oportunidad antes de que venza el plazo fijado por el aliado. Comunícate hoy mismo con nosotros.</td></tr>\n<tr><td style="padding:4px 48px 28px;"><table width="100%" role="presentation"><tr><td align="center" bgcolor="#08b9bd" style="border-radius:14px;"><a href="https://wa.me/{ALIANZAS_WHATSAPP}" style="display:block;padding:18px 22px;color:#fff;text-decoration:none;font-size:19px;line-height:23px;font-weight:800;">&#9742; &nbsp; Hablar con mi negociador &nbsp; &#8594;</a></td></tr></table></td></tr>\n<tr><td style="padding:18px 38px 28px;"><table width="100%" role="presentation"><tr><td width="33%" align="center" style="font-size:12px;line-height:17px;"><div style="font-size:28px;color:#35238f;">&#128161;</div><strong style="display:block;color:#2d2088;font-size:15px;margin:7px 0 4px;">Asesoría<br>personalizada</strong>Analizamos la mejor<br>opción para ti.</td><td width="34%" align="center" style="font-size:12px;line-height:17px;"><div style="font-size:28px;color:#35238f;">&#9671;</div><strong style="display:block;color:#2d2088;font-size:15px;margin:7px 0 4px;">Tu información<br>está segura</strong>Tratamos tus datos<br>con confidencialidad.</td><td width="33%" align="center" style="font-size:12px;line-height:17px;"><div style="font-size:28px;color:#35238f;">&#9675;</div><strong style="display:block;color:#2d2088;font-size:15px;margin:7px 0 4px;">Juntos es<br>posible</strong>Seguimos a tu lado<br>en este proceso.</td></tr></table></td></tr>\n<tr><td style="padding:20px 48px;border-top:1px solid #dfe2ed;"><table width="100%" role="presentation"><tr><td width="34%"><img src="{BRAVO_LOGO_URL}" width="115" alt="Bravo" style="display:block;width:115px;height:auto;border:0;"></td><td width="66%" style="padding-left:24px;border-left:1px solid #dfe2ed;font-size:12px;line-height:19px;"><strong style="font-size:14px;color:#2d2088;">Bravo S.A.S.</strong><br>&#9742; {ALIANZAS_WHATSAPP_DISPLAY}<br>Lunes a viernes, 8:00 a.m. - 6:00 p.m.</td></tr></table></td></tr>\n<tr><td height="18" style="height:18px;background:#f3f0ff;border-bottom:5px solid #10bcc6;">&nbsp;</td></tr>\n</table></td></tr></table></body></html>'
    return plantilla.format(
        BRAVO_LOGO_URL=BRAVO_LOGO_URL,
        nombre=nombre,
        banco=banco,
        ALIANZAS_WHATSAPP=ALIANZAS_WHATSAPP,
        ALIANZAS_WHATSAPP_DISPLAY=ALIANZAS_WHATSAPP_DISPLAY,
    )

def plantilla_alianzas_virtual():
    return pd.Series({
        "ID_PLANTILLA": ALIANZAS_TEMPLATE_ID,
        "NOMBRE": "Oferta especial Alianzas",
        "ASUNTO": "¡Tenemos una oferta especial para tu deuda con {{BANCO}}! | Bravo",
        "CUERPO": "",
        "ESTADO": "ACTIVA",
    })



# ============================================================
# PLANTILLAS BENEFICIOS / ALTERNATIVAS DE PAGO
# ============================================================

PLANTILLAS_BENEFICIOS = {
    "DESCINC001": {
        "ID_PLANTILLA": "DESCINC001",
        "NOMBRE": "INCOBRABLE · descuento comisión de éxito",
        "ASUNTO": "Tenemos un beneficio especial para ti | Bravo",
        "ESTADO": "ACTIVA",
    },
    "ALTPAGO001": {
        "ID_PLANTILLA": "ALTPAGO001",
        "NOMBRE": "Alternativas de pago · ponte al día",
        "ASUNTO": "Tenemos alternativas de pago para ti | Bravo",
        "ESTADO": "ACTIVA",
    },
}


def plantilla_beneficio_virtual(id_plantilla):
    idp = str(id_plantilla or "").strip().upper()
    datos = PLANTILLAS_BENEFICIOS.get(idp)
    return pd.Series(datos) if datos else None


def html_beneficio_bravo(nombre, id_plantilla):
    import html as _html
    from urllib.parse import quote as _quote

    nombre = _html.escape(str(nombre or "Cliente").strip() or "Cliente")
    idp = str(id_plantilla or "").strip().upper()

    if idp == "DESCINC001":
        etiqueta = "TENEMOS UN BENEFICIO PARA TI"
        intro = (
            "Queremos ayudarte a finalizar tus compromisos pendientes con Bravo. "
            "Por eso, tenemos un <strong>beneficio especial sobre tu comisión de éxito.</strong>"
        )
        titulo = "Descuento en tu comisión de éxito"
        detalle = (
            "Aprovecha este beneficio para finalizar tu comisión de éxito pendiente "
            "y quedar a paz y salvo con Bravo."
        )
        cierre = "Una oportunidad para cerrar esta etapa."
        subcierre = "Estamos contigo para ayudarte a finalizar tu proceso."
        boton = "Quiero aprovechar mi descuento"
        mensaje_wa = "Hola, quiero conocer el beneficio disponible sobre mi comisión de éxito con Bravo."
    else:
        etiqueta = "TENEMOS ALTERNATIVAS PARA TI"
        intro = "Queremos ayudarte a encontrar una solución para tus compromisos pendientes con Bravo."
        titulo = "Tenemos alternativas de pago para ti"
        detalle = (
            "Conoce las opciones disponibles para ponerte al día "
            "y avanzar hacia tu paz y salvo con Bravo."
        )
        cierre = "Siempre hay un siguiente paso."
        subcierre = "Estamos contigo para ayudarte a encontrarlo."
        boton = "Conocer mis alternativas de pago"
        mensaje_wa = "Hola, quiero conocer las alternativas de pago que tengo disponibles con Bravo."

    whatsapp_url = f"https://wa.me/573012411885?text={_quote(mensaje_wa)}"

    return f'''<!doctype html>
<html><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"></head>
<body style="margin:0;padding:0;background:#f4f3f9;font-family:Arial,Helvetica,sans-serif;color:#17145c;">
<table role="presentation" width="100%" cellspacing="0" cellpadding="0" border="0" style="width:100%;background:#f4f3f9;border-collapse:collapse;"><tr><td align="center" style="padding:24px 10px;">
<table role="presentation" width="600" cellspacing="0" cellpadding="0" border="0" style="width:600px;max-width:600px;background:#ffffff;border-collapse:separate;border-spacing:0;border-radius:18px;overflow:hidden;">

<tr><td align="center" style="background:#3e2c96;padding:26px 20px;">
<img src="{BRAVO_LOGO_URL}" width="150" alt="Bravo" style="display:block;width:150px;height:auto;border:0;margin:auto;">
</td></tr>

<tr><td align="center" style="padding:34px 40px 10px;">
<table role="presentation" cellspacing="0" cellpadding="0" border="0"><tr><td align="center" style="background:#eee9ff;color:#4934a5;font-size:12px;line-height:16px;font-weight:bold;padding:9px 18px;border-radius:20px;">{etiqueta}</td></tr></table>
<div style="margin-top:20px;font-size:29px;line-height:35px;font-weight:800;color:#17145c;">¡Hola, {nombre}! &#128075;</div>
<div style="margin-top:16px;font-size:15px;line-height:24px;color:#4d4969;">{intro}</div>
</td></tr>

<tr><td style="padding:22px 40px 10px;">
<table role="presentation" width="100%" cellspacing="0" cellpadding="0" border="0" style="background:#f1edff;border-radius:18px;">
<tr><td align="center" style="padding:30px 25px;">
<div style="font-size:13px;font-weight:bold;color:#6156a6;letter-spacing:.5px;">QUEREMOS AYUDARTE</div>
<div style="margin-top:11px;font-size:26px;line-height:32px;font-weight:800;color:#3e2c96;">{titulo}</div>
<div style="margin-top:10px;font-size:15px;line-height:23px;color:#514c72;">{detalle}</div>
</td></tr></table>
</td></tr>

<tr><td style="padding:20px 40px 4px;">
<table role="presentation" width="100%" cellspacing="0" cellpadding="0" border="0">
<tr><td style="background:#f8f7fc;border-radius:14px;padding:19px 22px;">
<table role="presentation" width="100%" cellspacing="0" cellpadding="0" border="0"><tr>
<td width="42" valign="top" style="font-size:21px;color:#3e2c96;">&#10003;</td>
<td><div style="font-size:16px;font-weight:bold;color:#17145c;">Encuentra una solución</div>
<div style="margin-top:5px;font-size:13px;line-height:20px;color:#625e7a;">Nuestro equipo puede revisar contigo las opciones disponibles para resolver tus compromisos pendientes.</div></td>
</tr></table></td></tr>
<tr><td height="12"></td></tr>
<tr><td style="background:#f8f7fc;border-radius:14px;padding:19px 22px;">
<table role="presentation" width="100%" cellspacing="0" cellpadding="0" border="0"><tr>
<td width="42" valign="top" style="font-size:21px;color:#3e2c96;">&#10003;</td>
<td><div style="font-size:16px;font-weight:bold;color:#17145c;">Avanza con Bravo</div>
<div style="margin-top:5px;font-size:13px;line-height:20px;color:#625e7a;">Da el siguiente paso para ponerte al día o avanzar hacia tu paz y salvo con Bravo.</div></td>
</tr></table></td></tr>
</table>
</td></tr>

<tr><td align="center" style="padding:28px 40px 34px;">
<div style="margin-bottom:17px;font-size:14px;line-height:22px;color:#5e5a78;">Escríbenos para conocer las condiciones y opciones disponibles. Nuestro equipo está listo para ayudarte.</div>
<table role="presentation" width="100%" cellspacing="0" cellpadding="0" border="0"><tr><td align="center" bgcolor="#16c477" style="border-radius:12px;">
<a href="{whatsapp_url}" target="_blank" style="display:block;padding:16px 18px;color:#ffffff;text-decoration:none;font-size:16px;line-height:21px;font-weight:bold;">&#128172; &nbsp; {boton}</a>
</td></tr></table>
<div style="margin-top:14px;font-size:12px;line-height:18px;color:#77738d;">También puedes escribirnos por WhatsApp al <strong>301 241 1885</strong></div>
</td></tr>

<tr><td align="center" style="background:#eeeaff;padding:22px 30px;">
<div style="font-size:16px;font-weight:bold;color:#241778;">{cierre}</div>
<div style="margin-top:6px;font-size:12px;line-height:18px;color:#625d83;">{subcierre}</div>
</td></tr>

<tr><td align="center" style="background:#3e2c96;padding:24px 30px;">
<img src="{BRAVO_LOGO_URL}" width="100" alt="Bravo" style="display:block;width:100px;height:auto;border:0;margin:0 auto 11px;">
<div style="color:#ffffff;font-size:11px;line-height:17px;">¡Gracias por confiar en nosotros!<br>Equipo Bravo</div>
</td></tr>

</table></td></tr></table>
</body></html>'''


# ============================================================
# PLANTILLAS CLIENTES AL DÍA
# ============================================================

PLANTILLAS_AL_DIA = {
    "ALDIA003": {
        "ID_PLANTILLA": "ALDIA003",
        "NOMBRE": "Cliente al día · 3 días antes",
        "ASUNTO": "Se acerca la fecha de tu apartado mensual | Bravo",
        "ESTADO": "ACTIVA",
    },
    "ALDIA000": {
        "ID_PLANTILLA": "ALDIA000",
        "NOMBRE": "Cliente al día · apartado mensual hoy",
        "ASUNTO": "Hoy es la fecha de tu apartado mensual | Bravo",
        "ESTADO": "ACTIVA",
    },
}


def plantilla_al_dia_virtual(id_plantilla):
    idp = str(id_plantilla or "").strip().upper()
    datos = PLANTILLAS_AL_DIA.get(idp)
    return pd.Series(datos) if datos else None


def html_al_dia_bravo(nombre, fecha_pago, dias):
    """HTML para recordar la fecha del apartado mensual de clientes que están al día."""
    import html as _html

    nombre = _html.escape(str(nombre or "Cliente").strip() or "Cliente")
    fecha_txt = _html.escape(fecha_larga_pab(fecha_pago) or "Fecha por confirmar")
    dias = int(numero(dias))

    if dias == 0:
        intro = "Te recordamos que hoy es la fecha de tu apartado mensual en Bravo."
        destacado = "Hoy es la fecha de tu apartado mensual"
        destacado_2 = "Ten presente esta fecha para mantener tu programa al día."
        fondo_destacado = "#e9f7ff"
        color_destacado = "#147fd1"
    else:
        intro = "Queremos recordarte que se acerca la fecha de tu apartado mensual en Bravo."
        destacado = "Faltan 3 días"
        destacado_2 = "para la fecha de tu apartado mensual."
        fondo_destacado = "#f1edff"
        color_destacado = "#5b45c6"

    return f'''<!doctype html>
<html><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"></head>
<body style="margin:0;padding:0;background:#f4f5f9;font-family:Arial,Helvetica,sans-serif;color:#525b82;">
<table role="presentation" width="100%" cellspacing="0" cellpadding="0" border="0" style="background:#f4f5f9;width:100%;border-collapse:collapse;"><tr><td align="center" style="padding:18px 8px;">
<table role="presentation" width="700" cellspacing="0" cellpadding="0" border="0" style="width:700px;max-width:700px;background:#fff;border-collapse:collapse;border-top:6px solid #38278f;">

<tr><td style="padding:26px 48px 18px;"><table role="presentation" width="100%" cellspacing="0" cellpadding="0" border="0"><tr>
<td width="68%"><img src="{BRAVO_LOGO_URL}" width="170" alt="Bravo" style="display:block;width:170px;height:auto;border:0;"></td>
<td width="32%" align="right" style="font-size:13px;line-height:18px;color:#525b82;"><strong>Personas con<br>más posibilidades</strong></td>
</tr></table></td></tr>

<tr><td style="padding:14px 48px 4px;font-size:31px;line-height:38px;font-weight:800;color:#11183f;">Hola, <span style="color:#35238f;">{nombre}</span> &#128075;</td></tr>
<tr><td style="padding:8px 48px 22px;font-size:18px;line-height:28px;color:#525b82;">{intro}</td></tr>

<tr><td style="padding:0 48px 22px;"><table role="presentation" width="100%" cellspacing="0" cellpadding="0" border="0" style="background:{fondo_destacado};border-radius:18px;border-collapse:separate;"><tr>
<td width="145" align="center" valign="middle" style="padding:28px 12px;font-size:68px;line-height:75px;">&#128197;</td>
<td valign="middle" style="padding:28px 28px 28px 8px;">
<div style="font-size:14px;line-height:20px;font-weight:800;text-transform:uppercase;color:{color_destacado};">Fecha de tu apartado mensual</div>
<div style="padding-top:5px;font-size:29px;line-height:36px;font-weight:800;color:#11183f;">{fecha_txt}</div>
<div style="margin-top:18px;padding:13px 16px;background:#ffffff;border-radius:12px;">
<span style="font-size:19px;line-height:25px;font-weight:800;color:{color_destacado};">{destacado}</span><br>
<span style="font-size:16px;line-height:23px;color:#525b82;">{destacado_2}</span>
</div></td></tr></table></td></tr>

<tr><td style="padding:0 48px 16px;font-size:17px;line-height:27px;color:#525b82;">Tener presente la fecha de tu apartado mensual te ayuda a mantener tu programa al día y continuar avanzando en tu proceso.</td></tr>
<tr><td style="padding:0 48px 22px;font-size:17px;line-height:27px;color:#525b82;">Si tienes alguna duda o necesitas apoyo, puedes comunicarte con nuestro equipo por WhatsApp.</td></tr>

<tr><td style="padding:2px 48px 30px;"><table role="presentation" width="100%" cellspacing="0" cellpadding="0" border="0"><tr>
<td align="center" bgcolor="#12bd70" style="border-radius:14px;"><a href="https://wa.me/{BRAVO_WHATSAPP}" style="display:block;padding:18px 20px;color:#fff;text-decoration:none;font-size:19px;line-height:24px;font-weight:800;">&#9742; &nbsp; Hablar con Bravo por WhatsApp</a></td>
</tr></table></td></tr>

<tr><td style="padding:14px 42px 26px;"><table role="presentation" width="100%" cellspacing="0" cellpadding="0" border="0"><tr>
<td width="33%" align="center" style="font-size:12px;line-height:17px;color:#525b82;"><div style="font-size:27px;color:#5b45c6;">&#9671;</div><strong style="display:block;margin-top:6px;color:#2d2088;">Misma seguridad</strong></td>
<td width="34%" align="center" style="font-size:12px;line-height:17px;color:#525b82;"><div style="font-size:27px;color:#5b45c6;">&#128101;</div><strong style="display:block;margin-top:6px;color:#2d2088;">El mismo equipo</strong></td>
<td width="33%" align="center" style="font-size:12px;line-height:17px;color:#525b82;"><div style="font-size:27px;color:#5b45c6;">&#9635;</div><strong style="display:block;margin-top:6px;color:#2d2088;">Más posibilidades</strong></td>
</tr></table></td></tr>

<tr><td align="center" style="padding:20px 48px;border-top:1px solid #dfe2ed;font-size:17px;line-height:25px;color:#11183f;"><strong>¡Gracias por ser parte de Bravo!</strong><br><span style="font-size:15px;color:#525b82;">Equipo Bravo</span></td></tr>

<tr><td style="padding:20px 48px;background:#f6f4ff;"><table role="presentation" width="100%" cellspacing="0" cellpadding="0" border="0"><tr>
<td width="35%"><img src="{BRAVO_LOGO_URL}" width="120" alt="Bravo" style="display:block;width:120px;height:auto;border:0;"></td>
<td width="65%" style="padding-left:22px;border-left:1px solid #d9d5ec;font-size:12px;line-height:19px;color:#525b82;"><strong style="color:#2d2088;">Bravo S.A.S.</strong><br>&#9742; {BRAVO_WHATSAPP_DISPLAY}<br>Lunes a viernes, 8:00 a.m. - 6:00 p.m.</td>
</tr></table></td></tr>

<tr><td height="14" style="height:14px;background:#38278f;font-size:0;line-height:0;">&nbsp;</td></tr>
</table></td></tr></table></body></html>'''


# ============================================================
# PLANTILLAS PAB
# ============================================================

def obtener_plantilla_pab(id_plantilla):

    if plantillas.empty:
        return None

    if "ID_PLANTILLA" not in plantillas.columns:
        return None

    candidatos = plantillas[
        plantillas["ID_PLANTILLA"]
        .astype(str)
        .str.strip()
        .str.upper()
        == str(id_plantilla).strip().upper()
    ].copy()

    if candidatos.empty:
        return None

    if "ESTADO" in candidatos.columns:

        activas = candidatos[
            candidatos["ESTADO"]
            .astype(str)
            .str.strip()
            .str.upper()
            == "ACTIVA"
        ]

        if not activas.empty:
            candidatos = activas

    return candidatos.iloc[0]


def reemplazar_variables_pab(texto, fila, tipo_aviso):

    texto = str(texto or "")

    nombre = str(
        fila.get(
            "NOMBRE",
            ""
        )
    ).strip()

    referencia = str(
        fila.get(
            "REFERENCIA",
            ""
        )
    ).strip()

    fecha_original = str(
        fila.get(
            "FECHA_PAB",
            ""
        )
    ).strip()

    fecha_dt = fila.get(
        "_FECHA"
    )

    if pd.notna(fecha_dt):
        fecha_pab = fecha_dt.strftime("%d/%m/%Y")
    else:
        fecha_pab = fecha_original

    valor_original = fila.get(
        "VALOR_PAB",
        ""
    )

    valor_pab = moneda(
        numero(
            valor_original
        )
    )

    reemplazos = {
        "{{NOMBRE}}": nombre,
        "{{REFERENCIA}}": referencia,
        "{{FECHA_PAB}}": fecha_pab,
        "{{VALOR_PAB}}": valor_pab,
        "{{TIPO_AVISO}}": tipo_aviso
    }

    for variable, valor in reemplazos.items():
        texto = texto.replace(
            variable,
            str(valor)
        )

    return texto


def preparar_vista_previa_pab(fila):

    dias = fila.get(
        "_DIAS"
    )

    if dias == 0:
        id_plantilla = "PAB000"
        tipo_aviso = "Pago programado para hoy"

    elif dias == 3:
        id_plantilla = "PAB003"
        tipo_aviso = "Recordatorio 3 días antes"

    else:
        return None

    plantilla = obtener_plantilla_pab(
        id_plantilla
    )

    if plantilla is None:
        return {
            "id_plantilla": id_plantilla,
            "tipo_aviso": tipo_aviso,
            "error": (
                f"No encontré la plantilla {id_plantilla} "
                "en PLANTILLAS."
            )
        }

    asunto = reemplazar_variables_pab(
        plantilla.get(
            "ASUNTO",
            ""
        ),
        fila,
        tipo_aviso
    )

    cuerpo = html_pab_bravo(
        nombre=fila.get("NOMBRE", ""),
        fecha_pab=fila.get("FECHA_PAB", ""),
        valor_pab=fila.get("VALOR_PAB", ""),
        dias=dias,
    )

    return {
        "id_plantilla": id_plantilla,
        "tipo_aviso": tipo_aviso,
        "asunto": asunto,
        "cuerpo": cuerpo,
        "error": None
    }



# ============================================================
# COLA PAB / SEGURIDAD
# ============================================================

def obtener_hoja_externa(spreadsheet_id, nombre_hoja):

    gc = obtener_gc()

    archivo = gc.open_by_key(
        spreadsheet_id
    )

    return archivo.worksheet(
        nombre_hoja
    )


def normalizar_referencia(valor):
    """
    Convierte referencias provenientes de distintas hojas a una llave común.

    Ejemplos que terminan como 3115580892:
    - 3115580892
    - "3115580892"
    - "3115580892.0"
    - "3.115.580.892"
    - "3,115,580,892"
    - " 3115580892 "
    """
    if valor is None:
        return ""

    texto = str(valor).strip()

    if not texto:
        return ""

    if texto.upper() in {"NAN", "NONE", "NULL"}:
        return ""

    # Quitar espacios normales y espacios no separables.
    texto = texto.replace("\xa0", "").replace(" ", "")

    # Caso típico de Sheets/Pandas: 3115580892.0
    if re.fullmatch(r"[+-]?\d+\.0+", texto):
        return texto.split(".")[0].lstrip("+")

    # Si es un entero con separadores de miles, quitarlos.
    if re.fullmatch(r"[+-]?\d{1,3}([.,]\d{3})+", texto):
        return re.sub(r"[.,]", "", texto).lstrip("+")

    # Si ya son solo dígitos, devolverlos.
    if re.fullmatch(r"[+-]?\d+", texto):
        return texto.lstrip("+")

    # Intentar notación científica o número decimal exacto.
    try:
        numero_ref = float(texto.replace(",", ""))
        if numero_ref.is_integer():
            return str(int(numero_ref))
    except Exception:
        pass

    # Último recurso: conservar solo dígitos.
    # Esto permite empatar referencias con caracteres invisibles o separadores.
    solo_digitos = re.sub(r"\D", "", texto)
    return solo_digitos


def valor_vacio(valor):

    texto = str(
        valor or ""
    ).strip()

    return (
        not texto
        or texto.upper() in {
            "NAN",
            "NONE",
            "NULL"
        }
    )


def entero_seguro(valor, default=0):
    """Convierte a entero sin romper la app por vacíos, NaN o texto no numérico."""
    try:
        if valor is None:
            return default
        texto = str(valor).strip()
        if not texto or texto.upper() in {"NAN", "NONE", "NULL"}:
            return default
        return int(float(texto))
    except Exception:
        try:
            return int(valor)
        except Exception:
            return default


@st.cache_data(ttl=600, show_spinner=False)
def cargar_maestro_cartera_berex():
    """
    Construye un diccionario de clientes desde 2. Cartera Berex.

    La búsqueda no depende de una sola columna: indexa cada cliente por
    Referencia, Referencia_Berex y Numero. Así cubrimos diferencias entre
    las referencias usadas por PAB_PROXIMOS y las guardadas en Cartera Berex.
    """

    hoja = obtener_hoja_externa(
        CARTERA_BEREX_SPREADSHEET_ID,
        HOJA_CARTERA_BEREX
    )

    # B:G:
    # B Referencia
    # C Referencia_Berex
    # D Cedula
    # E Nombre_Cliente
    # F Email
    # G Numero
    valores = hoja.get("B:G")

    if not valores:
        return {}

    encabezados = [
        str(x).strip()
        for x in valores[0]
    ]

    requeridos = {
        "Referencia",
        "Nombre_Cliente",
        "Email"
    }

    faltantes = requeridos - set(encabezados)

    if faltantes:
        raise ValueError(
            "Faltan columnas en 2. Cartera Berex: "
            + ", ".join(sorted(faltantes))
        )

    i_nombre = encabezados.index("Nombre_Cliente")
    i_email = encabezados.index("Email")

    columnas_llave = [
        c
        for c in [
            "Referencia",
            "Referencia_Berex",
            "Numero"
        ]
        if c in encabezados
    ]

    indices_llave = [
        encabezados.index(c)
        for c in columnas_llave
    ]

    maestro = {}

    def guardar_datos(llave, nombre, email):
        llave = normalizar_referencia(llave)

        if not llave:
            return

        if llave not in maestro:
            maestro[llave] = {
                "NOMBRE": "",
                "EMAIL": ""
            }

        # Solo completa; nunca reemplaza un dato válido por uno vacío.
        if (
            valor_vacio(maestro[llave].get("NOMBRE", ""))
            and not valor_vacio(nombre)
        ):
            maestro[llave]["NOMBRE"] = nombre

        if (
            valor_vacio(maestro[llave].get("EMAIL", ""))
            and not valor_vacio(email)
        ):
            maestro[llave]["EMAIL"] = email

    for fila in valores[1:]:
        nombre = str(
            fila[i_nombre]
            if len(fila) > i_nombre
            else ""
        ).strip()

        email = str(
            fila[i_email]
            if len(fila) > i_email
            else ""
        ).strip()

        for i_llave in indices_llave:
            llave = (
                fila[i_llave]
                if len(fila) > i_llave
                else ""
            )
            guardar_datos(
                llave,
                nombre,
                email
            )

    return maestro



@st.cache_data(ttl=600, show_spinner=False)
def cargar_maestro_info_clientes_v2():
    """
    Segunda fuente de respaldo.

    Columnas informadas por el usuario:
    C = Referencia
    E = Nombre cliente
    F = Email
    """

    gc = obtener_gc()
    archivo = gc.open_by_key(
        CARTERA_BEREX_SPREADSHEET_ID
    )

    hoja = None
    nombre_encontrado = None

    for nombre_hoja in HOJAS_INFO_CLIENTES_V2:
        try:
            hoja = archivo.worksheet(nombre_hoja)
            nombre_encontrado = nombre_hoja
            break
        except Exception:
            continue

    if hoja is None:
        raise ValueError(
            "No encontré la pestaña Info_Clientes_V2. "
            "Probé: " + ", ".join(HOJAS_INFO_CLIENTES_V2)
        )

    # C:F -> Referencia, (D), Nombre, Email
    valores = hoja.get("C:F")

    if not valores:
        return {}

    maestro = {}

    # No dependemos del texto exacto del encabezado;
    # usamos las posiciones indicadas por el usuario.
    for fila in valores[1:]:
        referencia = normalizar_referencia(
            fila[0] if len(fila) > 0 else ""
        )

        if not referencia:
            continue

        nombre = str(
            fila[2] if len(fila) > 2 else ""
        ).strip()

        email = str(
            fila[3] if len(fila) > 3 else ""
        ).strip()

        if referencia not in maestro:
            maestro[referencia] = {
                "NOMBRE": "",
                "EMAIL": "",
                "FUENTE": nombre_encontrado
            }

        if (
            valor_vacio(maestro[referencia].get("NOMBRE", ""))
            and not valor_vacio(nombre)
        ):
            maestro[referencia]["NOMBRE"] = nombre

        if (
            valor_vacio(maestro[referencia].get("EMAIL", ""))
            and not valor_vacio(email)
        ):
            maestro[referencia]["EMAIL"] = email

    return maestro


def enriquecer_pab_con_cartera_berex(df_pab):
    """
    Prioridad:
    1. Datos ya existentes en PAB_PROXIMOS
    2. Info_Clientes_V2

    Completa NOMBRE y EMAIL de forma independiente.
    """

    if df_pab.empty:
        return (
            df_pab.copy(),
            {
                "nombres_completados_info_v2": 0,
                "emails_completados_info_v2": 0,
                "sin_nombre": 0,
                "sin_email": 0,
                "error_info_v2": None
            }
        )

    df = df_pab.copy()

    if "NOMBRE" not in df.columns:
        df["NOMBRE"] = ""

    if "EMAIL" not in df.columns:
        df["EMAIL"] = ""

    if "REFERENCIA" not in df.columns:
        return (
            df,
            {
                "nombres_completados_info_v2": 0,
                "emails_completados_info_v2": 0,
                "sin_nombre": len(df),
                "sin_email": len(df),
                "error_info_v2": "PAB_PROXIMOS no tiene REFERENCIA."
            }
        )

    error_info_v2 = None

    try:
        maestro_info_v2 = cargar_maestro_info_clientes_v2()
    except Exception as e:
        maestro_info_v2 = {}
        error_info_v2 = str(e)

    nombres_completados = 0
    emails_completados = 0

    for idx in df.index:
        referencia = normalizar_referencia(
            df.at[idx, "REFERENCIA"]
        )

        if not referencia:
            continue

        datos = maestro_info_v2.get(referencia)

        if not datos:
            continue

        if valor_vacio(df.at[idx, "NOMBRE"]):
            nombre = datos.get("NOMBRE", "")

            if not valor_vacio(nombre):
                df.at[idx, "NOMBRE"] = nombre
                nombres_completados += 1

        if valor_vacio(df.at[idx, "EMAIL"]):
            email = datos.get("EMAIL", "")

            if not valor_vacio(email):
                df.at[idx, "EMAIL"] = email
                emails_completados += 1

    sin_nombre = int(
        df["NOMBRE"].apply(valor_vacio).sum()
    )

    sin_email = int(
        df["EMAIL"].apply(valor_vacio).sum()
    )

    return (
        df,
        {
            "nombres_completados_info_v2": nombres_completados,
            "emails_completados_info_v2": emails_completados,
            "sin_nombre": sin_nombre,
            "sin_email": sin_email,
            "error_info_v2": error_info_v2
        }
    )


@st.cache_data(ttl=600, show_spinner=False)
def obtener_referencias_excluidas():
    """Unión fail-closed: Excluir_correo y Cierres LDI, siempre columna A."""
    fuentes = (
        (EXCLUSIONES_SPREADSHEET_ID, HOJA_EXCLUIR_CORREO),
        (CIERRES_LDI_SPREADSHEET_ID, CIERRES_LDI_HOJA),
    )
    referencias = set()
    for spreadsheet_id, pestana in fuentes:
        try:
            hoja = obtener_hoja_externa(spreadsheet_id, pestana)
            valores = hoja.col_values(1)
            if not valores:
                raise ValueError("Columna A vacía")
            for valor in valores[1:]:
                ref = normalizar_referencia(valor)
                if ref and ref.isdigit():
                    referencias.add(ref)
        except Exception as e:
            raise PermissionError(
                f"Bloqueo preventivo: no pude leer {pestana}. "
                "No se permite preparar ni enviar correos mientras falte "
                f"acceso a una lista de exclusión. Detalle: {e}"
            ) from e
    return referencias


def validar_exclusion_preenvio(referencia, referencias_excluidas):
    """Requiere referencia trazable; nunca envía si está excluida."""
    ref = normalizar_referencia(referencia)
    if not ref or not ref.isdigit():
        raise ValueError("Envío bloqueado: referencia ausente o inválida.")
    if ref in referencias_excluidas:
        raise ValueError("Envío bloqueado: referencia en Excluir_correo o Cierres LDI.")



def _extraer_dias_mora_texto(valor):
    texto = normalizar(valor).replace("_", " ")
    nums = re.findall(r"\d+", texto)
    return max([int(x) for x in nums], default=0)


@st.cache_data(ttl=600, show_spinner=False)
def cargar_dias_mora_comision():
    """Máximo día de mora por referencia usando Comisión, columna M."""
    archivo = obtener_gc().open_by_key(MORA_ESTADOS_SPREADSHEET_ID)
    respuesta = archivo.values_get(f"'{HOJA_MORA_COMISION}'!A:M")
    valores = respuesta.get("values", [])
    if len(valores) <= 1:
        return {}

    encabezados = [normalizar(x).replace(" ", "_") for x in valores[0]]
    i_ref = 0
    for candidato in ("REFERENCIA", "REFERENCE", "REF"):
        if candidato in encabezados:
            i_ref = encabezados.index(candidato)
            break
    i_dias = 12  # columna M, indicada por operación

    salida = {}
    for fila in valores[1:]:
        ref = normalizar_referencia(fila[i_ref] if len(fila) > i_ref else "")
        if not ref:
            continue
        dias = int(numero(fila[i_dias] if len(fila) > i_dias else 0))
        salida[ref] = max(salida.get(ref, 0), dias)
    return salida


def dias_mora_referencia(referencia, mora_fallback=""):
    global DIAS_MORA_POR_REFERENCIA, ERROR_DIAS_MORA
    ref = normalizar_referencia(referencia)

    if DIAS_MORA_POR_REFERENCIA is None:
        try:
            DIAS_MORA_POR_REFERENCIA = cargar_dias_mora_comision()
            ERROR_DIAS_MORA = ""
        except Exception as e:
            DIAS_MORA_POR_REFERENCIA = {}
            ERROR_DIAS_MORA = str(e)

    dias = DIAS_MORA_POR_REFERENCIA.get(ref)
    if dias is not None:
        return int(dias)
    return _extraer_dias_mora_texto(mora_fallback)


def excede_limite_mora(referencia, mora_fallback=""):
    return dias_mora_referencia(referencia, mora_fallback) >= 366


# Compatibilidad: ya no significa "Mora 180"; solo queda para llamadas antiguas.
def es_mora_180(valor):
    return _extraer_dias_mora_texto(valor) >= 366


def obtener_encabezados_hoja(hoja):

    encabezados = hoja.row_values(1)

    return [
        str(x).strip()
        for x in encabezados
    ]


def construir_fila_por_encabezados(
    encabezados,
    datos
):

    return [
        datos.get(
            encabezado,
            ""
        )
        for encabezado in encabezados
    ]


def existe_envio_pab_en_cola(
    referencia,
    id_plantilla,
    fecha_pab
):

    archivo = obtener_archivo()

    hoja = archivo.worksheet(
        "COLA_ENVIO"
    )

    valores = hoja.get_all_values()

    if len(valores) <= 1:
        return False

    encabezados = [
        str(x).strip()
        for x in valores[0]
    ]

    try:
        i_ref = encabezados.index(
            "REFERENCIA"
        )
        i_plantilla = encabezados.index(
            "PLANTILLA"
        )
        i_estado = encabezados.index(
            "ESTADO"
        )

    except ValueError:
        return False

    referencia = str(
        referencia
    ).strip()

    id_plantilla = str(
        id_plantilla
    ).strip().upper()

    for fila in valores[1:]:

        ref = (
            str(fila[i_ref]).strip()
            if len(fila) > i_ref
            else ""
        )

        plantilla = (
            str(fila[i_plantilla]).strip().upper()
            if len(fila) > i_plantilla
            else ""
        )

        estado = (
            str(fila[i_estado]).strip().upper()
            if len(fila) > i_estado
            else ""
        )

        if (
            ref == referencia
            and
            plantilla == id_plantilla
            and
            estado not in {
                "ERROR",
                "CANCELADO",
                "BLOQUEADO"
            }
        ):
            return True

    return False


def asegurar_campana_pab(
    id_campana
):

    archivo = obtener_archivo()

    hoja = archivo.worksheet(
        "CAMPAÑAS"
    )

    valores = hoja.get_all_values()

    if valores:

        encabezados = [
            str(x).strip()
            for x in valores[0]
        ]

    else:

        raise ValueError(
            "CAMPAÑAS no tiene encabezados."
        )

    if "ID_CAMPAÑA" not in encabezados:

        raise ValueError(
            "No encontré ID_CAMPAÑA en CAMPAÑAS."
        )

    i_id = encabezados.index(
        "ID_CAMPAÑA"
    )

    for fila in valores[1:]:

        valor = (
            str(fila[i_id]).strip()
            if len(fila) > i_id
            else ""
        )

        if valor == id_campana:
            return

    datos = {
        "ID_CAMPAÑA": id_campana,
        "NOMBRE_CAMPAÑA": (
            f"Recordatorios PaB "
            f"{HOY.strftime('%d/%m/%Y')}"
        ),
        "PLANTILLA": "PAB",
        "FILTRO": "PAB",
        "FECHA_ENVIO": HOY.strftime(
            "%d/%m/%Y"
        ),
        "HORA_ENVIO": AHORA.strftime(
            "%H:%M"
        ),
        "ESTADO": "PROGRAMADA",
        "TOTAL_CLIENTES": 0,
        "ENVIADOS": 0,
        "PENDIENTES": 0,
        "ERRORES": 0,
        "FECHA_CREACIÓN": AHORA.strftime(
            "%d/%m/%Y %H:%M:%S"
        ),
        "COMENTARIOS": (
            "Campaña creada desde Masivos Bravo"
        )
    }

    fila_nueva = construir_fila_por_encabezados(
        encabezados,
        datos
    )

    hoja.append_row(
        fila_nueva,
        value_input_option="USER_ENTERED"
    )


def actualizar_contadores_campana_pab(
    id_campana
):

    archivo = obtener_archivo()

    hoja_cola = archivo.worksheet(
        "COLA_ENVIO"
    )

    cola_valores = hoja_cola.get_all_values()

    if len(cola_valores) <= 1:
        return

    encabezados_cola = [
        str(x).strip()
        for x in cola_valores[0]
    ]

    if (
        "ID_CAMPAÑA" not in encabezados_cola
        or
        "ESTADO" not in encabezados_cola
    ):
        return

    i_camp = encabezados_cola.index(
        "ID_CAMPAÑA"
    )
    i_estado = encabezados_cola.index(
        "ESTADO"
    )

    filas_campana = []

    for fila in cola_valores[1:]:

        camp = (
            str(fila[i_camp]).strip()
            if len(fila) > i_camp
            else ""
        )

        if camp == id_campana:
            filas_campana.append(
                fila
            )

    total = len(
        filas_campana
    )

    enviados = sum(
        1
        for fila in filas_campana
        if (
            str(
                fila[i_estado]
                if len(fila) > i_estado
                else ""
            ).strip().upper()
            == "ENVIADO"
        )
    )

    pendientes = sum(
        1
        for fila in filas_campana
        if (
            str(
                fila[i_estado]
                if len(fila) > i_estado
                else ""
            ).strip().upper()
            in {"BORRADOR", "PENDIENTE", "ENVIANDO"}
        )
    )

    errores = sum(
        1
        for fila in filas_campana
        if (
            str(
                fila[i_estado]
                if len(fila) > i_estado
                else ""
            ).strip().upper()
            in {
                "ERROR",
                "BLOQUEADO"
            }
        )
    )

    hoja_camp = archivo.worksheet(
        "CAMPAÑAS"
    )

    camp_valores = hoja_camp.get_all_values()

    if len(camp_valores) <= 1:
        return

    encabezados_camp = [
        str(x).strip()
        for x in camp_valores[0]
    ]

    if "ID_CAMPAÑA" not in encabezados_camp:
        return

    i_id = encabezados_camp.index(
        "ID_CAMPAÑA"
    )

    fila_objetivo = None

    for numero_fila, fila in enumerate(
        camp_valores[1:],
        start=2
    ):

        camp = (
            str(fila[i_id]).strip()
            if len(fila) > i_id
            else ""
        )

        if camp == id_campana:
            fila_objetivo = numero_fila
            break

    if not fila_objetivo:
        return

    actualizaciones = {
        "TOTAL_CLIENTES": total,
        "ENVIADOS": enviados,
        "PENDIENTES": pendientes,
        "ERRORES": errores,
        "ESTADO": (
            "EN PROCESO"
            if pendientes > 0
            else "FINALIZADA"
        )
    }

    for encabezado, valor in actualizaciones.items():

        if encabezado in encabezados_camp:

            col = encabezados_camp.index(
                encabezado
            ) + 1

            hoja_camp.update_cell(
                fila_objetivo,
                col,
                valor
            )


def actualizar_estado_pab_proximos(
    id_evento,
    id_plantilla
):

    # Los eventos ALDIA vienen de Unidos_Est y son virtuales; la cola ya evita duplicados.
    if str(id_evento or "").startswith("ALDIA-"):
        return

    archivo = obtener_archivo()

    hoja = archivo.worksheet(
        "PAB_PROXIMOS"
    )

    valores = hoja.get_all_values()

    if len(valores) <= 1:
        raise ValueError(
            "PAB_PROXIMOS no contiene datos."
        )

    encabezados = [
        str(x).strip()
        for x in valores[0]
    ]

    if "ID_EVENTO" not in encabezados:

        raise ValueError(
            "No encontré ID_EVENTO en PAB_PROXIMOS."
        )

    i_evento = encabezados.index(
        "ID_EVENTO"
    )

    fila_objetivo = None

    for numero_fila, fila in enumerate(
        valores[1:],
        start=2
    ):

        evento = (
            str(fila[i_evento]).strip()
            if len(fila) > i_evento
            else ""
        )

        if evento == str(
            id_evento
        ).strip():

            fila_objetivo = numero_fila
            break

    if not fila_objetivo:

        raise ValueError(
            f"No encontré ID_EVENTO {id_evento}."
        )

    if id_plantilla == "PAB003":
        encabezado_estado = "AVISO_3_DIAS"

    else:
        encabezado_estado = "AVISO_HOY"

    if encabezado_estado not in encabezados:

        raise ValueError(
            f"No encontré {encabezado_estado} "
            "en PAB_PROXIMOS."
        )

    columna = encabezados.index(
        encabezado_estado
    ) + 1

    hoja.update_cell(
        fila_objetivo,
        columna,
        "GENERADO"
    )


def agregar_recordatorio_pab_a_cola(
    fila,
    vista_previa
):

    referencia = str(
        fila.get(
            "REFERENCIA",
            ""
        )
    ).strip()

    id_evento = str(
        fila.get(
            "ID_EVENTO",
            ""
        )
    ).strip()

    email = str(
        fila.get(
            "EMAIL",
            ""
        )
    ).strip()

    mora = fila.get(
        "MORA",
        ""
    )

    id_plantilla = str(
        vista_previa[
            "id_plantilla"
        ]
    ).strip().upper()

    if not referencia:
        raise ValueError(
            "El registro no tiene REFERENCIA."
        )

    if not id_evento:
        raise ValueError(
            "El registro no tiene ID_EVENTO."
        )

    if not email:
        raise ValueError(
            "El cliente no tiene correo."
        )

    if excede_limite_mora(referencia, mora):
        raise ValueError(
            "Cliente excluido automáticamente por tener 366 días o más en mora."
        )

    referencias_excluidas = obtener_referencias_excluidas()

    if normalizar_referencia(referencia) in referencias_excluidas:
        raise ValueError(
            "Referencia bloqueada en Excluir_correo."
        )

    dias = fila.get(
        "_DIAS"
    )

    if (
        id_plantilla == "PAB000"
        and dias != 0
    ):
        raise ValueError(
            "PAB000 solo puede agregarse el día del pago."
        )

    if (
        id_plantilla == "PAB003"
        and dias != 3
    ):
        raise ValueError(
            "PAB003 solo puede agregarse exactamente 3 días antes."
        )

    fecha_pab = fila.get(
        "_FECHA"
    )

    if existe_envio_pab_en_cola(
        referencia,
        id_plantilla,
        fecha_pab
    ):
        raise ValueError(
            "Este recordatorio ya existe en COLA_ENVIO."
        )

    id_campana = (
        f"PAB-{HOY.strftime('%Y%m%d')}"
    )

    asegurar_campana_pab(
        id_campana
    )

    archivo = obtener_archivo()

    hoja_cola = archivo.worksheet(
        "COLA_ENVIO"
    )

    encabezados = obtener_encabezados_hoja(
        hoja_cola
    )

    id_envio = (
        f"ENV-PAB-"
        f"{HOY.strftime('%Y%m%d')}-"
        f"{referencia}-"
        f"{id_plantilla}"
    )

    datos = {
        "ID_ENVIO": id_envio,
        "ID_CAMPAÑA": id_campana,
        "REFERENCIA": referencia,
        "NOMBRE": str(
            fila.get(
                "NOMBRE",
                ""
            )
        ).strip(),
        "EMAIL": email,
        "PLANTILLA": id_plantilla,
        "ASUNTO": vista_previa.get(
            "asunto",
            ""
        ),
        "ESTADO": "BORRADOR",
        "FECHA_PROG": AHORA.strftime(
            "%d/%m/%Y %H:%M"
        ),
        "FECHA_ENVIO": "",
        "INTENTOS": 0,
        "ERROR": "",
        "ID_MENSAJE": "",
        "CUERPO": vista_previa.get(
            "cuerpo",
            ""
        ),
        "ENCARGADO": str(
            fila.get(
                "ENCARGADO",
                ""
            )
        ).strip()
    }

    fila_nueva = construir_fila_por_encabezados(
        encabezados,
        datos
    )

    hoja_cola.append_row(
        fila_nueva,
        value_input_option="USER_ENTERED"
    )

    actualizar_estado_pab_proximos(
        id_evento,
        id_plantilla
    )

    actualizar_contadores_campana_pab(
        id_campana
    )

    st.cache_data.clear()

    return id_envio




def reconstruir_html_pab_actual(referencia, id_plantilla, cuerpo_guardado=""):
    """
    Para envíos PaB siempre reconstruye el HTML con el diseño visual actual.
    Esto evita que una fila antigua de COLA_ENVIO conserve y envíe el CUERPO viejo.
    """
    plantilla = str(id_plantilla or "").strip().upper()
    if plantilla not in {"PAB000", "PAB003"}:
        return str(cuerpo_guardado or "")

    ref_objetivo = normalizar_referencia(referencia)
    dias = 0 if plantilla == "PAB000" else 3

    try:
        if not pab.empty and "REFERENCIA" in pab.columns:
            coincidencias = pab[
                pab["REFERENCIA"].apply(normalizar_referencia) == ref_objetivo
            ].copy()

            if not coincidencias.empty:
                fila_pab = coincidencias.iloc[0]
                return html_pab_bravo(
                    nombre=fila_pab.get("NOMBRE", ""),
                    fecha_pab=fila_pab.get("FECHA_PAB", ""),
                    valor_pab=fila_pab.get("VALOR_PAB", ""),
                    dias=dias,
                )
    except Exception:
        pass

    # Si no se encuentra en PAB_PROXIMOS, no inventamos datos.
    # Se conserva el cuerpo guardado para no romper otros flujos.
    return str(cuerpo_guardado or "")


def enviar_id_envio_gmail(id_envio, credenciales):
    """Envía exactamente una fila de COLA_ENVIO si continúa en BORRADOR."""
    if credenciales is None:
        raise ValueError("Gmail no está conectado en esta sesión.")

    archivo = obtener_archivo()
    hoja = archivo.worksheet("COLA_ENVIO")
    valores = hoja.get_all_values()
    if len(valores) <= 1:
        raise ValueError("COLA_ENVIO está vacía.")

    enc = [str(x).strip() for x in valores[0]]
    requeridas = [
        "ID_ENVIO", "ID_CAMPAÑA", "REFERENCIA", "EMAIL", "PLANTILLA",
        "ASUNTO", "CUERPO", "ESTADO", "FECHA_ENVIO", "INTENTOS",
        "ERROR", "ID_MENSAJE"
    ]
    faltan = [c for c in requeridas if c not in enc]
    if faltan:
        raise ValueError("Faltan columnas en COLA_ENVIO: " + ", ".join(faltan))
    idx = {c: enc.index(c) for c in requeridas}

    fila_num = None
    fila = None
    for n, f in enumerate(valores[1:], start=2):
        actual = str(f[idx["ID_ENVIO"]] if len(f) > idx["ID_ENVIO"] else "").strip()
        if actual == str(id_envio).strip():
            fila_num, fila = n, f
            break
    if fila_num is None:
        raise ValueError(f"No encontré {id_envio} en COLA_ENVIO.")

    def val(c):
        i = idx[c]
        return str(fila[i] if len(fila) > i else "").strip()

    estado = val("ESTADO").upper()
    if estado == "ENVIADO":
        return {"estado": "YA_ENVIADO", "gmail_id": val("ID_MENSAJE")}
    if estado != "BORRADOR":
        raise ValueError(f"{id_envio} está en estado {estado}; no se reenviará.")

    # Releer las exclusiones antes de cada correo individual de recordatorio.
    obtener_referencias_excluidas.clear()
    try:
        validar_exclusion_preenvio(val("REFERENCIA"), obtener_referencias_excluidas())
    except ValueError as bloqueo:
        hoja.update_cell(fila_num, idx["ESTADO"] + 1, "BLOQUEADO")
        hoja.update_cell(fila_num, idx["ERROR"] + 1, str(bloqueo)[:500])
        return {"estado": "BLOQUEADO", "gmail_id": ""}
    # Si falla la lectura, la excepción detiene el envío (fail-closed).
    intentos = entero_seguro(val("INTENTOS"), 0)
    hoja.update_cell(fila_num, idx["ESTADO"] + 1, "ENVIANDO")
    hoja.update_cell(fila_num, idx["INTENTOS"] + 1, intentos + 1)

    try:
        cuerpo_a_enviar = reconstruir_html_pab_actual(
            referencia=val("REFERENCIA"),
            id_plantilla=val("PLANTILLA"),
            cuerpo_guardado=val("CUERPO"),
        )

        r = enviar_mensaje_gmail(
            credenciales,
            val("EMAIL"),
            val("ASUNTO"),
            cuerpo_a_enviar,
        )
        gmail_id = str(r.get("id", "")).strip()
        hoja.update_cell(
            fila_num, idx["FECHA_ENVIO"] + 1,
            datetime.now(TZ).strftime("%d/%m/%Y %H:%M:%S")
        )
        hoja.update_cell(fila_num, idx["ID_MENSAJE"] + 1, gmail_id)
        hoja.update_cell(fila_num, idx["ERROR"] + 1, "")
        hoja.update_cell(fila_num, idx["ESTADO"] + 1, "ENVIADO")
        return {"estado": "ENVIADO", "gmail_id": gmail_id}
    except Exception as e:
        hoja.update_cell(fila_num, idx["ERROR"] + 1, str(e)[:500])
        hoja.update_cell(fila_num, idx["ESTADO"] + 1, "ERROR")
        raise


def enviar_pab_hoy_ahora(credenciales):
    """
    Genera y envía los PAB000 pendientes de HOY.
    Respeta sin email, límite de mora (<366 días), Excluir_correo, AVISO_HOY y duplicados.
    """
    if credenciales is None:
        raise ValueError("Gmail no está conectado. Ve a Configuración.")

    if pab.empty:
        return {"enviados": 0, "errores": 0, "omitidos": 0, "detalle": []}

    candidatos = pab[
        (pab["_DIAS"] == 0)
        & (~pab["_AVISO_HOY"])
    ].copy()

    enviados = errores = omitidos = 0
    detalle = []

    for _, fila in candidatos.iterrows():
        ref = str(fila.get("REFERENCIA", "")).strip()
        email = str(fila.get("EMAIL", "")).strip()
        try:
            vista = preparar_vista_previa_pab(fila)
            if vista is None or vista.get("error"):
                omitidos += 1
                detalle.append({"REFERENCIA": ref, "EMAIL": email, "RESULTADO": "OMITIDO"})
                continue

            # agregar_recordatorio... valida email, mora, exclusiones y duplicados.
            try:
                id_envio = agregar_recordatorio_pab_a_cola(fila, vista)
            except Exception as e:
                # Si ya existe en cola, recuperar el ID determinístico y procesarlo
                # solo si todavía está BORRADOR.
                id_envio = (
                    f"ENV-PAB-{HOY.strftime('%Y%m%d')}-{ref}-PAB000"
                )
                if "ya existe en COLA_ENVIO" not in str(e):
                    raise

            r = enviar_id_envio_gmail(id_envio, credenciales)
            if r["estado"] in {"ENVIADO", "YA_ENVIADO"}:
                enviados += 1
                detalle.append({"REFERENCIA": ref, "EMAIL": email, "RESULTADO": r["estado"]})
            else:
                omitidos += 1
        except Exception as e:
            errores += 1
            detalle.append({"REFERENCIA": ref, "EMAIL": email, "RESULTADO": f"ERROR: {e}"})

    # Actualizar la campaña de hoy después de procesar todos los correos.
    try:
        actualizar_contadores_campana_pab(f"PAB-{HOY.strftime('%Y%m%d')}")
    except Exception:
        pass

    st.cache_data.clear()
    return {
        "enviados": enviados,
        "errores": errores,
        "omitidos": omitidos,
        "detalle": detalle,
    }



# ============================================================
# ALIANZAS / SINCRONIZACIÓN
# ============================================================
def _fecha_desde_nombre_pestana(nombre):
    m = re.fullmatch(r"(\d{1,2})[_\-/](\d{1,2})(?:[_\-/](\d{2,4}))?", str(nombre or "").strip())
    if not m: return None
    dia, mes = int(m.group(1)), int(m.group(2))
    anio = int(m.group(3)) if m.group(3) else HOY.year
    if anio < 100: anio += 2000
    try: return date(anio, mes, dia)
    except Exception: return None

def obtener_pestana_alianzas_mas_reciente():
    """Fuente fija de Alianzas Ilocalizados: pestaña Enviar_Ahora.

    Mantener el nombre de la función por compatibilidad con leer_fuente_alianzas.
    La campaña independiente Depósito Extra continúa utilizando la pestaña DE.
    """
    nombre_objetivo = "Enviar_Ahora"
    libro = obtener_gc().open_by_key(ALIANZAS_SOURCE_SPREADSHEET_ID)
    disponibles = [str(ws.title).strip() for ws in libro.worksheets()]
    if nombre_objetivo not in disponibles:
        raise ValueError(
            f"No encontré la pestaña {nombre_objetivo} "
            f"en Masivos_Descuento_Ilocalizado. "
            f"Pestañas disponibles: {', '.join(disponibles)}"
        )
    return nombre_objetivo

def leer_fuente_alianzas():
    libro = obtener_gc().open_by_key(ALIANZAS_SOURCE_SPREADSHEET_ID)
    pestana = obtener_pestana_alianzas_mas_reciente()
    valores = libro.worksheet(pestana).get_all_values()
    if len(valores) < 2: return pd.DataFrame(), pestana
    headers = [str(x).strip() for x in valores[0]]
    ancho = len(headers)
    df = pd.DataFrame([(f + [""]*ancho)[:ancho] for f in valores[1:]], columns=headers)
    mapa = {normalizar(c).replace(" ","_"): c for c in df.columns}
    def col(*ops):
        for op in ops:
            k=normalizar(op).replace(" ","_")
            if k in mapa: return mapa[k]
        return None
    c_ref,c_ced,c_banco,c_email=col("Referencia"),col("Cedula","Cédula"),col("Banco"),col("Correo","Email")
    c_nl,c_n=col("Nombre Limpio"),col("Nombre")
    if not c_ref or not c_banco or not c_email:
        raise ValueError("La fuente debe tener Referencia, Banco y Correo.")
    out=pd.DataFrame({
        "REFERENCIA":df[c_ref],"CEDULA":df[c_ced] if c_ced else "",
        "BANCO":df[c_banco],"EMAIL":df[c_email],
        "NOMBRE":df[c_nl] if c_nl else (df[c_n] if c_n else "")
    })
    out["REFERENCIA"]=out["REFERENCIA"].apply(normalizar_referencia)
    for c in ["CEDULA","BANCO","EMAIL","NOMBRE"]: out[c]=out[c].astype(str).str.strip()
    out=out[out["REFERENCIA"]!=""].drop_duplicates("REFERENCIA",keep="first").copy()
    out["ENCARGADO"]="Alianzas"
    out["FUENTE_PESTANA"]=pestana
    out["FECHA_ACTUALIZACION"]=datetime.now(TZ).strftime("%d/%m/%Y %H:%M:%S")
    return out,pestana

def asegurar_hoja_alianzas():
    archivo=obtener_archivo()
    try: return archivo.worksheet(HOJA_ALIANZAS_DESTINO)
    except Exception:
        ws=archivo.add_worksheet(title=HOJA_ALIANZAS_DESTINO,rows=2500,cols=8)
        ws.append_row(["REFERENCIA","CEDULA","BANCO","EMAIL","NOMBRE","ENCARGADO","FUENTE_PESTANA","FECHA_ACTUALIZACION"])
        return ws

def sincronizar_alianzas():
    df,pestana=leer_fuente_alianzas()
    ws=asegurar_hoja_alianzas()
    headers=["REFERENCIA","CEDULA","BANCO","EMAIL","NOMBRE","ENCARGADO","FUENTE_PESTANA","FECHA_ACTUALIZACION"]
    vals=[headers]+df[headers].fillna("").astype(str).values.tolist()
    ws.clear()
    ws.update(range_name=f"A1:H{len(vals)}", values=vals)
    st.cache_data.clear()
    return len(df),pestana

def cargar_alianzas_local():
    try: return cargar_hoja(HOJA_ALIANZAS_DESTINO)
    except Exception: return pd.DataFrame(columns=["REFERENCIA","CEDULA","BANCO","EMAIL","NOMBRE","ENCARGADO","FUENTE_PESTANA","FECHA_ACTUALIZACION"])


def plantilla_alianzas_de_virtual():
    return pd.Series({
        "ID_PLANTILLA": ALIANZAS_DE_TEMPLATE_ID,
        "NOMBRE": "Alianzas · Depósito Extra",
        "ASUNTO": "¡Una oportunidad especial con {{BANCO}}! | Bravo",
        "CUERPO": "",
        "ESTADO": "ACTIVA",
    })


def leer_fuente_alianzas_deposito_extra():
    """Fuente: Masivos_Descuento_Localizado / DE (gid 323455966).

    Lectura directa y exclusiva de A:J:
    A Referencia, D Primer Nombre, F Banco, G DE_Tradicional y J Correo.
    No cruza datos con bases de ilocalizados ni con Info_Clientes_V2.
    """
    # DE es una lectura aislada: evitar por completo _GSpreadRetryProxy.
    # El proxy de la aplicación no implementa la interfaz de secuencia y
    # puede causar el error '_GSpreadRetryProxy has no len()' dentro de gspread.
    cliente_con_retry = obtener_gc()
    cliente_directo = (
        cliente_con_retry._obj
        if isinstance(cliente_con_retry, _GSpreadRetryProxy)
        else cliente_con_retry
    )
    # Reutilizar la cuenta de servicio actual, sin permisos ni secretos nuevos.
    # Usar exactamente el mismo tipo de lectura que la base de ilocalizados.
    try:
        libro = _retry(
            lambda: cliente_directo.open_by_key(ALIANZAS_SOURCE_SPREADSHEET_ID),
            label="DE.open_by_key",
        )
        worksheet_de = _retry(
            lambda: libro.worksheet(ALIANZAS_DE_TAB),
            label="DE.worksheet",
        )
        valores = _retry(
            lambda: worksheet_de.get_all_values(),
            label="DE.get_all_values",
        )
    except Exception as error_de:
        import traceback
        print("ERROR CONSULTA DE (stack completo):")
        traceback.print_exc()
        raise ValueError(
            "Falló la lectura directa de DE (revisar logs de Streamlit). "
            f"{type(error_de).__name__}: {error_de}"
        ) from error_de
    if not isinstance(valores, list):
        raise ValueError(
            "DE devolvió datos con formato inesperado: "
            f"{type(valores).__name__} (esperado: lista de filas)."
        )
    columnas = ["REFERENCIA", "NOMBRE", "BANCO", "DE_TRADICIONAL", "EMAIL", "ENCARGADO"]
    if len(valores) < 2:
        return pd.DataFrame(columns=columnas)

    # Evitar mapear equivocadamente si alguien cambia la estructura de DE.
    # Normalización LOCAL de encabezados DE: no afecta las demás campañas.
    # Sheets puede incluir espacios no separables, caracteres de ancho cero,
    # o guiones bajos aunque el texto parezca idéntico en pantalla.
    import re
    import unicodedata

    def clave_cabecera_de(valor):
        texto = unicodedata.normalize("NFKC", str(valor or ""))
        texto = "".join(
            " " if unicodedata.category(c).startswith("Z") else c
            for c in texto
            if not unicodedata.category(c).startswith("C")
        )
        texto = unicodedata.normalize("NFKD", texto)
        texto = "".join(c for c in texto if unicodedata.category(c) != "Mn")
        return re.sub(r"[\s_]+", " ", texto).strip().casefold()

    cabecera = [clave_cabecera_de(x) for x in valores[0]]
    campos_esperados = {
        0: {"referencia"},
        3: {"primer nombre", "pimer nombre"},
        5: {"banco"},
        6: {"de tradicional"},
        9: {"correo", "email"},
    }
    for posicion, posibles in campos_esperados.items():
        encontrado = cabecera[posicion] if len(cabecera) > posicion else ""
        if encontrado not in posibles:
            original = valores[0][posicion] if len(valores[0]) > posicion else ""
            raise ValueError(
                f"La hoja DE cambió su estructura: columna {posicion + 1} "
                f"debe ser {sorted(posibles)} y aparece {original!r} "
                f"(normalizado: {encontrado!r}; "
                f"caracteres: {[hex(ord(c)) for c in str(original)]}). "
                "No se preparó ninguna campaña."
            )

    resultado = []
    vistos = set()
    for fila in valores[1:]:
        ref = normalizar_referencia(fila[0] if len(fila) > 0 else "")
        nombre = str(fila[3] if len(fila) > 3 else "").strip()
        banco = str(fila[5] if len(fila) > 5 else "").strip()
        monto = str(fila[6] if len(fila) > 6 else "").strip()
        correo = str(fila[9] if len(fila) > 9 else "").strip().lower()
        if not ref or not ref.isdigit() or ref in vistos or not nombre or not banco or monto_de(monto) is None:
            continue
        vistos.add(ref)
        resultado.append({
            "REFERENCIA": ref, "NOMBRE": nombre,
            "BANCO": banco, "DE_TRADICIONAL": monto,
            "EMAIL": correo, "ENCARGADO": "Alianzas",
        })
    return pd.DataFrame(resultado, columns=columnas)


# ============================================================
# CAMPAÑAS MANUALES / PREPARACIÓN SEGURA
# ============================================================

MAPA_PLANTILLAS_MORA = {
    "MORA_1": "T001",
    "MORA_30": "T030",
    "MORA_60": "T060",
    "MORA_90": "T090",
}

TIPOS_CAMPANA_MANUAL = [
    "PRUEBA",
    "MORA_1",
    "MORA_30",
    "MORA_60",
    "MORA_90",
    "PERSONALIZADA",
    "ALIANZAS",
    "ALIANZAS_DE",
]


def obtener_ids_plantillas_activas():
    if plantillas.empty or "ID_PLANTILLA" not in plantillas.columns:
        return []

    vista = plantillas.copy()
    if "ESTADO" in vista.columns:
        activas = vista[
            vista["ESTADO"].astype(str).str.strip().str.upper() == "ACTIVA"
        ]
        if not activas.empty:
            vista = activas

    ids = {
        str(x).strip()
        for x in vista["ID_PLANTILLA"].tolist()
        if str(x).strip()
    }
    ids.update(PLANTILLAS_BENEFICIOS.keys())
    ids.add(PREVENCION_TEMPLATE_ID)
    ids.add(ALIANZAS_DE_TEMPLATE_ID)
    return sorted(ids)


def obtener_plantilla_generica(id_plantilla):
    idp = str(id_plantilla or "").strip().upper()
    if idp == ALIANZAS_TEMPLATE_ID:
        return plantilla_alianzas_virtual()
    if idp == ALIANZAS_DE_TEMPLATE_ID:
        return plantilla_alianzas_de_virtual()
    if idp == PREVENCION_TEMPLATE_ID:
        return plantilla_prevencion_virtual()
    if idp in PLANTILLAS_AL_DIA:
        return plantilla_al_dia_virtual(idp)
    if idp in PLANTILLAS_BENEFICIOS:
        return plantilla_beneficio_virtual(idp)
    if plantillas.empty or "ID_PLANTILLA" not in plantillas.columns:
        return None

    candidatos = plantillas[
        plantillas["ID_PLANTILLA"].astype(str).str.strip().str.upper()
        == str(id_plantilla).strip().upper()
    ].copy()

    if candidatos.empty:
        return None

    if "ESTADO" in candidatos.columns:
        activas = candidatos[
            candidatos["ESTADO"].astype(str).str.strip().str.upper() == "ACTIVA"
        ]
        if not activas.empty:
            candidatos = activas

    return candidatos.iloc[0]


def reemplazar_variables_genericas(texto, fila):
    texto = str(texto or "")
    reemplazos = {
        "{{NOMBRE}}": str(fila.get("NOMBRE", "")).strip(),
        "{{REFERENCIA}}": str(fila.get("REFERENCIA", "")).strip(),
        "{{EMAIL}}": str(fila.get("EMAIL", "")).strip(),
        "{{MORA}}": str(fila.get("MORA", "")).strip(),
        "{{ENCARGADO}}": str(fila.get("ENCARGADO", "")).strip(),
        "{{SALDO}}": moneda(numero(fila.get("SALDO", 0))),
        "{{BANCO}}": str(fila.get("BANCO", "")).strip(),
        "{{CEDULA}}": str(fila.get("CEDULA", "")).strip(),
        "{{FECHA_PROXIMO_PAGO}}": fecha_larga_pab(fila.get("FECHA_PROXIMO_PAGO", "")),
    }
    for variable, valor in reemplazos.items():
        texto = texto.replace(variable, str(valor))
    return texto


def nombre_plantilla_visible(id_plantilla):
    idp = str(id_plantilla or "").strip().upper()
    nombres_base = {
        "PAB000": "Pago a banco · día del pago",
        "PAB003": "Pago a banco · 3 días antes",
        "ALDIA000": "Cliente al día · apartado mensual hoy",
        "ALDIA003": "Cliente al día · 3 días antes",
        "DESCINC001": "INCOBRABLE · descuento comisión de éxito",
        "ALTPAGO001": "Alternativas de pago · ponte al día",
        "T001": "1 día en mora",
        "T030": "30 días en mora",
        "T060": "60 días en mora",
        "T090": "90 días en mora",
        "TAL001": "Alianzas · oferta especial",
        "TALDE001": "Alianzas · Depósito Extra",
        "TPREV001": "Prevención · próximo pago",
    }
    fila = obtener_plantilla_generica(idp)
    if fila is not None:
        for col in ("NOMBRE_PLANTILLA", "NOMBRE", "DESCRIPCION", "DESCRIPCIÓN"):
            try:
                valor = str(fila.get(col, "")).strip()
            except Exception:
                valor = ""
            if valor:
                return valor
    return nombres_base.get(idp, idp)


def opciones_plantillas_visibles(ids):
    return {f"{nombre_plantilla_visible(i)}  ({i})": i for i in ids}


def crear_campana_manual(
    nombre,
    tipo,
    id_plantilla,
    fecha_envio,
    hora_envio,
    comentarios="",
    referencias_personalizadas=""
):
    nombre = str(nombre or "").strip()
    tipo = str(tipo or "").strip().upper()
    id_plantilla = str(id_plantilla or "").strip()
    referencias_personalizadas = str(referencias_personalizadas or "").strip()

    if not nombre:
        raise ValueError("Escribe un nombre para la campaña.")
    if tipo not in TIPOS_CAMPANA_MANUAL:
        raise ValueError("Tipo de campaña no válido.")
    if not id_plantilla:
        raise ValueError("La campaña debe tener una plantilla.")
    if obtener_plantilla_generica(id_plantilla) is None:
        raise ValueError(f"No encontré la plantilla {id_plantilla} en PLANTILLAS.")

    referencias_limpias = []
    if tipo == "PERSONALIZADA":
        partes = re.split(r"[\n,;\t ]+", referencias_personalizadas)
        vistas = set()
        for parte in partes:
            ref = normalizar_referencia(parte)
            if ref and ref not in vistas:
                vistas.add(ref)
                referencias_limpias.append(ref)
        if not referencias_limpias:
            raise ValueError(
                "En una campaña PERSONALIZADA debes pegar al menos una referencia."
            )

    archivo = obtener_archivo()
    hoja = archivo.worksheet("CAMPAÑAS")
    encabezados = obtener_encabezados_hoja(hoja)
    if "ID_CAMPAÑA" not in encabezados:
        raise ValueError("CAMPAÑAS no tiene la columna ID_CAMPAÑA.")

    # No modificamos encabezados ni estructura de CAMPAÑAS porque la hoja
    # puede tener rangos protegidos. Las referencias personalizadas se
    # conservan dentro de COMENTARIOS con una marca interna.

    ahora = datetime.now(TZ)
    base_id = f"MAN-{ahora.strftime('%Y%m%d-%H%M%S')}"
    id_campana = base_id

    existentes = set()
    valores = hoja.get_all_values()
    if len(valores) > 1:
        i_id = encabezados.index("ID_CAMPAÑA")
        existentes = {
            str(f[i_id]).strip()
            for f in valores[1:]
            if len(f) > i_id and str(f[i_id]).strip()
        }
    n = 2
    while id_campana in existentes:
        id_campana = f"{base_id}-{n}"
        n += 1

    datos = {
        "ID_CAMPAÑA": id_campana,
        "NOMBRE_CAMPAÑA": nombre,
        "PLANTILLA": id_plantilla,
        "FILTRO": tipo,
        "FECHA_ENVIO": fecha_envio.strftime("%d/%m/%Y"),
        "HORA_ENVIO": hora_envio.strftime("%H:%M"),
        "ESTADO": "BORRADOR",
        "TOTAL_CLIENTES": 0,
        "ENVIADOS": 0,
        "PENDIENTES": 0,
        "ERRORES": 0,
        "FECHA_CREACIÓN": ahora.strftime("%d/%m/%Y %H:%M:%S"),
        "COMENTARIOS": (
            (comentarios + "\n" if comentarios else "")
            + (f"[REFS_PERSONALIZADAS:{','.join(referencias_limpias)}]" if tipo == "PERSONALIZADA" else "")
        ).strip(),
    }
    hoja.append_row(
        construir_fila_por_encabezados(encabezados, datos),
        value_input_option="USER_ENTERED"
    )
    st.cache_data.clear()
    return id_campana


def fila_campana_por_id(id_campana):
    if campanas.empty or "ID_CAMPAÑA" not in campanas.columns:
        return None
    candidatos = campanas[
        campanas["ID_CAMPAÑA"].astype(str).str.strip() == str(id_campana).strip()
    ]
    if candidatos.empty:
        return None
    return candidatos.iloc[0]


def referencias_excluidas_normalizadas():
    return {
        normalizar_referencia(x)
        for x in obtener_referencias_excluidas()
        if normalizar_referencia(x)
    }


def preparar_clientes_campana(fila_campana):
    """Devuelve candidatos elegibles. No escribe ni envía nada."""
    resumen_vacio = {
        "total_base": 0,
        "elegibles": 0,
        "excluidos": 0,
        "mora_180": 0,
        "sin_email": 0,
        "duplicados": 0,
        "no_encontradas": 0,
    }
    if fila_campana is None:
        return pd.DataFrame(), resumen_vacio

    tipo = str(fila_campana.get("FILTRO", "")).strip().upper()
    id_plantilla = str(fila_campana.get("PLANTILLA", "")).strip()

    if tipo == "PRUEBA":
        base = pruebas.copy()
    elif tipo == "ALIANZAS":
        base = alianzas.copy()
    elif tipo == "ALIANZAS_DE":
        base = leer_fuente_alianzas_deposito_extra()
    else:
        base = clientes.copy()

    # CLIENTES/PRUEBAS conservan los encabezados tal como están escritos en Sheets
    # (por ejemplo: Referencia, Nombre, Email, Mora). Pandas distingue
    # mayúsculas/minúsculas, por eso aquí los convertimos a nombres canónicos
    # sin exigir cambios en Google Sheets.
    def _clave_columna(nombre):
        texto = unicodedata.normalize("NFKD", str(nombre or ""))
        texto = "".join(c for c in texto if not unicodedata.combining(c))
        return re.sub(r"[^A-Z0-9]+", "_", texto.upper()).strip("_")

    aliases = {
        "REFERENCIA": {"REFERENCIA", "REFERENCE", "REF"},
        "NOMBRE": {"NOMBRE", "NOMBRE_CLIENTE", "CLIENTE"},
        "EMAIL": {"EMAIL", "CORREO", "CORREO_ELECTRONICO", "E_MAIL"},
        "SALDO": {"SALDO", "SALDO_CLIENTE"},
        "MORA": {"MORA", "MORA_STATUS", "STATUS_MORA", "ESTADO_MORA"},
        "ENCARGADO": {"ENCARGADO", "PERSONA", "NEGOCIADOR", "RESPONSABLE"},
        "BANCO": {"BANCO", "ENTIDAD", "NOMBRE_BANCO"},
        "CEDULA": {"CEDULA", "DOCUMENTO", "IDENTIFICACION"},
        "FECHA_PROXIMO_PAGO": {"FECHA_PROXIMO_PAGO", "PROXIMO_PAGO", "FECHA_PAGO", "FECHA_PROX_PAGO"},
    }
    columnas_por_clave = {_clave_columna(c): c for c in base.columns}
    for canonica, posibles in aliases.items():
        if canonica in base.columns:
            continue
        origen = next((columnas_por_clave[p] for p in posibles if p in columnas_por_clave), None)
        base[canonica] = base[origen] if origen is not None else ""

    # Normalizamos primero para evitar que valores vacíos o formatos de Sheets
    # rompan la construcción de destinatarios.
    base["_REF"] = base["REFERENCIA"].apply(normalizar_referencia)
    base = base[base["_REF"] != ""].copy()

    no_encontradas = 0
    if tipo == "PERSONALIZADA":
        comentarios_guardados = str(fila_campana.get("COMENTARIOS", "") or "")
        match_refs = re.search(r"\[REFS_PERSONALIZADAS:([^\]]*)\]", comentarios_guardados)
        refs_txt = match_refs.group(1).strip() if match_refs else ""
        refs_solicitadas = []
        vistas = set()
        for parte in re.split(r"[\n,;\t ]+", refs_txt):
            ref = normalizar_referencia(parte)
            if ref and ref not in vistas:
                vistas.add(ref)
                refs_solicitadas.append(ref)

        if not refs_solicitadas:
            raise ValueError(
                "Esta campaña PERSONALIZADA no tiene referencias guardadas."
            )

        refs_en_base = set(base["_REF"].tolist())
        no_encontradas = len([r for r in refs_solicitadas if r not in refs_en_base])
        base = base[base["_REF"].isin(refs_solicitadas)].copy()

    elif tipo == "PRUEBA":
        pass

    elif tipo in {"ALIANZAS", "ALIANZAS_DE"}:
        comentarios_guardados = str(fila_campana.get("COMENTARIOS", "") or "")
        m_bancos = re.search(r"\[BANCOS_ALIANZAS:([^\]]*)\]", comentarios_guardados)
        if m_bancos:
            bancos = {normalizar(x) for x in m_bancos.group(1).split("|") if str(x).strip()}
            if bancos:
                base = base[base["BANCO"].apply(lambda x: normalizar(x) in bancos)].copy()

    elif tipo in MAPA_PLANTILLAS_MORA:
        objetivo = normalizar(tipo).replace("_", " ")
        base = base[
            base["MORA"].apply(
                lambda x: normalizar(x).replace("_", " ") == objetivo
            )
        ].copy()
    else:
        raise ValueError(f"Tipo de campaña no soportado: {tipo}")

    total_base = len(base)

    duplicados = entero_seguro(
        base.duplicated(subset=["_REF"], keep="first").sum()
    )
    base = base.drop_duplicates(subset=["_REF"], keep="first").copy()

    if tipo == "PRUEBA":
        n_mora_180 = 0
        n_excl = 0
    else:
        if tipo in {"ALIANZAS", "ALIANZAS_DE"}:
            n_mora_180 = 0
        else:
            mask_180 = base.apply(
                lambda r: excede_limite_mora(r.get("REFERENCIA", ""), r.get("MORA", "")),
                axis=1,
            )
            n_mora_180 = entero_seguro(mask_180.sum())
            base = base[~mask_180].copy()
        excluidas = referencias_excluidas_normalizadas()
        mask_excl = base["_REF"].isin(excluidas)
        n_excl = entero_seguro(mask_excl.sum())
        base = base[~mask_excl].copy()

    if tipo == "ALIANZAS_DE":
        # Nunca permitir destinatarios incompletos o malformados en Depósito Extra.
        mask_sin_email = ~base["EMAIL"].astype(str).str.fullmatch(
            r"[A-Za-z0-9.!#$%&'*+/=?^`{|}~-]+@[A-Za-z0-9](?:[A-Za-z0-9-]*[A-Za-z0-9])?(?:\.[A-Za-z0-9](?:[A-Za-z0-9-]*[A-Za-z0-9])?)+"
        ).fillna(False)
    else:
        mask_sin_email = base["EMAIL"].apply(valor_vacio)
    n_sin_email = entero_seguro(mask_sin_email.sum())
    base = base[~mask_sin_email].copy()

    plantilla = obtener_plantilla_generica(id_plantilla)
    if plantilla is None:
        raise ValueError(f"No encontré la plantilla {id_plantilla}.")

    base["ASUNTO_PREVIO"] = base.apply(
        lambda f: reemplazar_variables_genericas(plantilla.get("ASUNTO", ""), f),
        axis=1
    )
    base["CUERPO_PREVIO"] = base.apply(
        lambda f: construir_html_campana(
            id_plantilla=id_plantilla,
            fila=f,
            cuerpo_base=plantilla.get("CUERPO", "")
        ),
        axis=1
    )

    return base, {
        "total_base": total_base,
        "elegibles": len(base),
        "excluidos": n_excl,
        "mora_180": n_mora_180,
        "sin_email": n_sin_email,
        "duplicados": duplicados,
        "no_encontradas": no_encontradas,
    }


def ids_envio_existentes():
    if cola.empty or "ID_ENVIO" not in cola.columns:
        return set()
    return {
        str(x).strip()
        for x in cola["ID_ENVIO"].tolist()
        if str(x).strip()
    }


def preparar_campana_en_cola(id_campana, df_destinatarios):
    """Escribe en COLA_ENVIO como BORRADOR. Nunca envía correos."""
    if df_destinatarios.empty:
        raise ValueError("No hay destinatarios elegibles para preparar.")

    fila_camp = fila_campana_por_id(id_campana)
    if fila_camp is None:
        raise ValueError("No encontré la campaña seleccionada.")

    estado = str(fila_camp.get("ESTADO", "")).strip().upper()
    if estado not in {"BORRADOR", "PREPARADA"}:
        raise ValueError(f"La campaña está en estado {estado} y no puede prepararse.")

    archivo = obtener_archivo()
    hoja_cola = archivo.worksheet("COLA_ENVIO")
    encabezados_cola = obtener_encabezados_hoja(hoja_cola)
    existentes = ids_envio_existentes()

    fecha_txt = str(fila_camp.get("FECHA_ENVIO", "")).strip()
    hora_txt = str(fila_camp.get("HORA_ENVIO", "")).strip()
    fecha_prog = f"{fecha_txt} {hora_txt}".strip()
    id_plantilla = str(fila_camp.get("PLANTILLA", "")).strip()

    filas = []
    agregados = 0
    omitidos = 0
    # Segunda protección al escribir BORRADOR (incluye campañas ya creadas).
    obtener_referencias_excluidas.clear()
    exclusiones_vigentes = obtener_referencias_excluidas()

    for _, f in df_destinatarios.iterrows():
        ref = normalizar_referencia(f.get("REFERENCIA", ""))
        if not ref or ref in exclusiones_vigentes:
            omitidos += 1
            continue

        id_envio = f"ENV-{id_campana}-{ref}"
        if id_envio in existentes:
            omitidos += 1
            continue

        datos = {
            "ID_ENVIO": id_envio,
            "ID_CAMPAÑA": id_campana,
            "REFERENCIA": ref,
            "NOMBRE": str(f.get("NOMBRE", "")).strip(),
            "EMAIL": str(f.get("EMAIL", "")).strip(),
            "PLANTILLA": id_plantilla,
            "ASUNTO": str(f.get("ASUNTO_PREVIO", "")).strip(),
            "ESTADO": "BORRADOR",
            "FECHA_PROG": fecha_prog,
            "FECHA_ENVIO": "",
            "INTENTOS": 0,
            "ERROR": "",
            "ID_MENSAJE": "",
            "CUERPO": str(f.get("CUERPO_PREVIO", "")).strip(),
            "ENCARGADO": str(f.get("ENCARGADO", "")).strip(),
        }
        filas.append(construir_fila_por_encabezados(encabezados_cola, datos))
        existentes.add(id_envio)
        agregados += 1

    if filas:
        hoja_cola.append_rows(filas, value_input_option="USER_ENTERED")

    # Actualizar campaña: sigue sin ser enviable.
    hoja_camp = archivo.worksheet("CAMPAÑAS")
    valores_camp = hoja_camp.get_all_values()
    enc_camp = [str(x).strip() for x in valores_camp[0]]
    i_id = enc_camp.index("ID_CAMPAÑA")
    fila_obj = None
    for n, f in enumerate(valores_camp[1:], start=2):
        if len(f) > i_id and str(f[i_id]).strip() == id_campana:
            fila_obj = n
            break

    if fila_obj:
        cambios = {
            "ESTADO": "PREPARADA",
            "TOTAL_CLIENTES": agregados,
            "PENDIENTES": agregados,
            "ENVIADOS": 0,
            "ERRORES": 0,
        }
        for enc, val in cambios.items():
            if enc in enc_camp:
                hoja_camp.update_cell(fila_obj, enc_camp.index(enc) + 1, val)

    st.cache_data.clear()
    return agregados, omitidos


def _buscar_fila_campana_en_sheet(hoja_camp, id_campana):
    """Devuelve (numero_fila, encabezados) para una campaña."""
    valores = hoja_camp.get_all_values()
    if not valores:
        raise ValueError("La hoja CAMPAÑAS está vacía.")
    encabezados = [str(x).strip() for x in valores[0]]
    if "ID_CAMPAÑA" not in encabezados:
        raise ValueError("CAMPAÑAS no tiene la columna ID_CAMPAÑA.")
    i_id = encabezados.index("ID_CAMPAÑA")
    for numero_fila, fila in enumerate(valores[1:], start=2):
        if len(fila) > i_id and str(fila[i_id]).strip() == str(id_campana).strip():
            return numero_fila, encabezados
    raise ValueError("No encontré la campaña seleccionada en CAMPAÑAS.")


def _actualizar_campos_campana(id_campana, cambios):
    """Actualiza varios campos de CAMPAÑAS en UNA sola petición a Sheets."""
    archivo = obtener_archivo()
    hoja_camp = archivo.worksheet("CAMPAÑAS")
    fila_obj, encabezados = _buscar_fila_campana_en_sheet(hoja_camp, id_campana)

    data = []
    for encabezado, valor in cambios.items():
        if encabezado in encabezados:
            col = encabezados.index(encabezado) + 1
            data.append({
                "range": gspread.utils.rowcol_to_a1(fila_obj, col),
                "values": [[valor]],
            })

    if data:
        hoja_camp.batch_update(data, value_input_option="USER_ENTERED")


def programar_campana_segura(id_campana):
    """
    Marca la CAMPAÑA como PROGRAMADA, pero mantiene TODOS sus correos en
    COLA_ENVIO como BORRADOR. Por diseño, esta función NO habilita envíos.
    """
    fila = fila_campana_por_id(id_campana)
    if fila is None:
        raise ValueError("No encontré la campaña seleccionada.")
    estado = str(fila.get("ESTADO", "")).strip().upper()
    if estado != "PREPARADA":
        raise ValueError("Solo una campaña PREPARADA puede programarse.")

    # Verificar que existan correos preparados y que ninguno deje BORRADOR.
    archivo = obtener_archivo()
    hoja_cola = archivo.worksheet("COLA_ENVIO")
    valores = hoja_cola.get_all_values()
    if not valores:
        raise ValueError("COLA_ENVIO está vacía.")
    encabezados = [str(x).strip() for x in valores[0]]
    if "ID_CAMPAÑA" not in encabezados or "ESTADO" not in encabezados:
        raise ValueError("COLA_ENVIO no tiene ID_CAMPAÑA o ESTADO.")
    i_camp = encabezados.index("ID_CAMPAÑA")
    i_estado = encabezados.index("ESTADO")
    filas_camp = [
        f for f in valores[1:]
        if len(f) > i_camp and str(f[i_camp]).strip() == str(id_campana).strip()
    ]
    if not filas_camp:
        raise ValueError("La campaña no tiene correos preparados en COLA_ENVIO.")
    estados_no_seguros = {
        str(f[i_estado]).strip().upper()
        for f in filas_camp if len(f) > i_estado
    } - {"BORRADOR"}
    if estados_no_seguros:
        raise ValueError(
            "Hay correos de esta campaña fuera de BORRADOR: "
            + ", ".join(sorted(estados_no_seguros))
        )

    _actualizar_campos_campana(id_campana, {"ESTADO": "PROGRAMADA"})
    st.cache_data.clear()
    return len(filas_camp)


def cancelar_preparacion_campana(id_campana):
    """
    Elimina de COLA_ENVIO únicamente los BORRADORES de la campaña y devuelve
    CAMPAÑAS a BORRADOR. Nunca toca filas enviadas o habilitadas.
    """
    fila = fila_campana_por_id(id_campana)
    if fila is None:
        raise ValueError("No encontré la campaña seleccionada.")
    estado = str(fila.get("ESTADO", "")).strip().upper()
    if estado not in {"PREPARADA", "PROGRAMADA"}:
        raise ValueError("Solo se puede cancelar una campaña PREPARADA o PROGRAMADA.")

    archivo = obtener_archivo()
    hoja_cola = archivo.worksheet("COLA_ENVIO")
    valores = hoja_cola.get_all_values()
    eliminadas = 0

    if valores:
        encabezados = [str(x).strip() for x in valores[0]]
        if "ID_CAMPAÑA" not in encabezados or "ESTADO" not in encabezados:
            raise ValueError("COLA_ENVIO no tiene ID_CAMPAÑA o ESTADO.")
        i_camp = encabezados.index("ID_CAMPAÑA")
        i_estado = encabezados.index("ESTADO")
        filas_borrar = []
        estados_bloqueantes = set()
        for numero_fila, f in enumerate(valores[1:], start=2):
            if len(f) <= i_camp or str(f[i_camp]).strip() != str(id_campana).strip():
                continue
            est = str(f[i_estado]).strip().upper() if len(f) > i_estado else ""
            if est == "BORRADOR":
                filas_borrar.append(numero_fila)
            else:
                estados_bloqueantes.add(est or "VACÍO")

        if estados_bloqueantes:
            raise ValueError(
                "No puedo cancelar porque existen correos fuera de BORRADOR: "
                + ", ".join(sorted(estados_bloqueantes))
            )

        # Borrar de abajo hacia arriba para no desplazar números de fila.
        for numero_fila in reversed(filas_borrar):
            hoja_cola.delete_rows(numero_fila)
            eliminadas += 1

    _actualizar_campos_campana(
        id_campana,
        {
            "ESTADO": "BORRADOR",
            "TOTAL_CLIENTES": 0,
            "PENDIENTES": 0,
            "ENVIADOS": 0,
            "ERRORES": 0,
        }
    )
    st.cache_data.clear()
    return eliminadas



def borrar_campana_segura(id_campana):
    """
    Borra completamente una campaña de prueba y sus filas de COLA_ENVIO
    SOLO si no existe ningún correo ENVIADO/ENVIANDO/ERROR u otro estado
    distinto de BORRADOR. Sirve para limpiar BORRADOR, PREPARADA o PROGRAMADA.
    """
    fila = fila_campana_por_id(id_campana)
    if fila is None:
        raise ValueError("No encontré la campaña seleccionada.")

    estado = str(fila.get("ESTADO", "")).strip().upper()
    if estado not in {"BORRADOR", "PREPARADA", "PROGRAMADA"}:
        raise ValueError(
            "Solo se pueden borrar campañas BORRADOR, PREPARADA o PROGRAMADA."
        )

    archivo = obtener_archivo()
    hoja_cola = archivo.worksheet("COLA_ENVIO")
    valores_cola = hoja_cola.get_all_values()
    filas_borrar_cola = []

    if valores_cola:
        enc_cola = [str(x).strip() for x in valores_cola[0]]
        if "ID_CAMPAÑA" in enc_cola:
            i_camp = enc_cola.index("ID_CAMPAÑA")
            i_estado = enc_cola.index("ESTADO") if "ESTADO" in enc_cola else None
            bloqueantes = set()

            for numero_fila, f in enumerate(valores_cola[1:], start=2):
                camp = str(f[i_camp] if len(f) > i_camp else "").strip()
                if camp != str(id_campana).strip():
                    continue

                est = (
                    str(f[i_estado] if i_estado is not None and len(f) > i_estado else "")
                    .strip().upper()
                )
                if est in {"", "BORRADOR"}:
                    filas_borrar_cola.append(numero_fila)
                else:
                    bloqueantes.add(est)

            if bloqueantes:
                raise ValueError(
                    "No puedo borrar esta campaña porque tiene correos fuera de BORRADOR: "
                    + ", ".join(sorted(bloqueantes))
                )

    # Primero retirar la cola.
    for numero_fila in reversed(filas_borrar_cola):
        hoja_cola.delete_rows(numero_fila)

    # Luego borrar la fila de CAMPAÑAS.
    hoja_camp = archivo.worksheet("CAMPAÑAS")
    numero_fila_camp, _ = _buscar_fila_campana_en_sheet(hoja_camp, id_campana)
    hoja_camp.delete_rows(numero_fila_camp)

    st.cache_data.clear()
    return len(filas_borrar_cola)


def enviar_campana_ahora_gmail(id_campana, credenciales, tamano_lote=10):
    """
    Envía SOLO la campaña indicada. Requiere estado PROGRAMADA.

    Para evitar el límite de escritura de Google Sheets:
    - reserva hasta `tamano_lote` filas con UN batch_update;
    - envía Gmail fila por fila;
    - registra todo el resultado del lote con UN batch_update.

    Las llamadas gspread pasan además por el retry global para 429/5xx.
    """
    if credenciales is None:
        raise ValueError(
            "Gmail no está conectado en esta sesión. Ve a Configuración y conecta Google."
        )

    fila = fila_campana_por_id(id_campana)
    if fila is None:
        raise ValueError("No encontré la campaña seleccionada.")

    estado_camp = str(fila.get("ESTADO", "")).strip().upper()
    if estado_camp not in {"PROGRAMADA", "EN PROCESO"}:
        raise ValueError("Solo una campaña PROGRAMADA o EN PROCESO puede enviarse.")

    archivo = obtener_archivo()
    hoja = archivo.worksheet("COLA_ENVIO")
    valores = hoja.get_all_values()
    if len(valores) <= 1:
        raise ValueError("COLA_ENVIO está vacía.")

    enc = [str(x).strip() for x in valores[0]]
    requeridas = {
        "ID_ENVIO", "ID_CAMPAÑA", "REFERENCIA", "EMAIL", "ASUNTO", "CUERPO", "ESTADO",
        "FECHA_ENVIO", "INTENTOS", "ERROR", "ID_MENSAJE"
    }
    faltan = requeridas - set(enc)
    if faltan:
        raise ValueError("Faltan columnas en COLA_ENVIO: " + ", ".join(sorted(faltan)))

    idx = {c: enc.index(c) for c in requeridas}
    filas_objetivo = []

    for numero_fila, f in enumerate(valores[1:], start=2):
        camp = str(f[idx["ID_CAMPAÑA"]] if len(f) > idx["ID_CAMPAÑA"] else "").strip()
        if camp != str(id_campana).strip():
            continue
        est = str(f[idx["ESTADO"]] if len(f) > idx["ESTADO"] else "").strip().upper()
        if est == "BORRADOR":
            filas_objetivo.append((numero_fila, f))
        elif est in {"ENVIADO", "ERROR", "BLOQUEADO", "ENVIANDO"}:
            # Nunca reenviar automáticamente filas ya procesadas o reservadas.
            continue
        else:
            raise ValueError(
                f"La campaña contiene una fila en estado {est or 'VACÍO'}; "
                "no iniciaré el envío para evitar duplicados."
            )

    if not filas_objetivo:
        raise ValueError("No hay correos BORRADOR pendientes para esta campaña.")

    _actualizar_campos_campana(id_campana, {"ESTADO": "EN PROCESO"})

    enviados = 0
    errores = 0
    detalle = []
    tamano_lote = max(1, min(int(tamano_lote or 10), 25))

    for inicio in range(0, len(filas_objetivo), tamano_lote):
        lote = filas_objetivo[inicio:inicio + tamano_lote]
        # Actualizar la unión antes de cada lote. Si falla alguna hoja,
        # se detiene el envío por completo, no se presupone lista vacía.
        obtener_referencias_excluidas.clear()
        exclusiones_vigentes = obtener_referencias_excluidas()

        # 1) Reservar TODO el lote en una sola petición a Sheets.
        cambios_reserva = []
        for numero_fila, f in lote:
            intentos_previos = entero_seguro(
                str(f[idx["INTENTOS"]] if len(f) > idx["INTENTOS"] else "").strip(), 0
            )
            cambios_reserva.extend([
                {
                    "range": f"{gspread.utils.rowcol_to_a1(numero_fila, idx['ESTADO'] + 1)}",
                    "values": [["ENVIANDO"]],
                },
                {
                    "range": f"{gspread.utils.rowcol_to_a1(numero_fila, idx['INTENTOS'] + 1)}",
                    "values": [[intentos_previos + 1]],
                },
            ])
        hoja.batch_update(cambios_reserva, value_input_option="USER_ENTERED")

        # 2) Gmail se ejecuta una vez por destinatario. No se mete dentro de _retry.
        resultados_lote = []
        for numero_fila, f in lote:
            def val(c):
                i = idx[c]
                return str(f[i] if len(f) > i else "").strip()

            email = val("EMAIL")
            asunto = val("ASUNTO")
            cuerpo = val("CUERPO")

            try:
                validar_exclusion_preenvio(val("REFERENCIA"), exclusiones_vigentes)
                respuesta = enviar_mensaje_gmail(
                    credenciales=credenciales,
                    destinatario=email,
                    asunto=asunto,
                    cuerpo_html=cuerpo,
                    remitente=remitente_segun_campana(fila),
                )
                gmail_id = str(respuesta.get("id", "")).strip()
                fecha_envio = datetime.now(TZ).strftime("%d/%m/%Y %H:%M:%S")
                resultados_lote.append((numero_fila, "ENVIADO", fecha_envio, gmail_id, ""))
                enviados += 1
                detalle.append({"EMAIL": email, "RESULTADO": "ENVIADO"})
            except ValueError as e:
                # Exclusión absoluta: no se ejecutó Gmail.
                if str(e).startswith("Envío bloqueado:"):
                    resultados_lote.append((numero_fila, "BLOQUEADO", "", "", str(e)[:500]))
                    detalle.append({"EMAIL": email, "RESULTADO": f"BLOQUEADO: {e}"})
                else:
                    resultados_lote.append((numero_fila, "ERROR", "", "", str(e)[:500]))
                    errores += 1
                    detalle.append({"EMAIL": email, "RESULTADO": f"ERROR: {e}"})
            except Exception as e:
                resultados_lote.append((numero_fila, "ERROR", "", "", str(e)[:500]))
                errores += 1
                detalle.append({"EMAIL": email, "RESULTADO": f"ERROR: {e}"})

        # 3) Registrar TODO el resultado del lote en una sola petición a Sheets.
        cambios_resultado = []
        for numero_fila, estado, fecha_envio, gmail_id, error in resultados_lote:
            cambios_resultado.extend([
                {
                    "range": gspread.utils.rowcol_to_a1(numero_fila, idx["FECHA_ENVIO"] + 1),
                    "values": [[fecha_envio]],
                },
                {
                    "range": gspread.utils.rowcol_to_a1(numero_fila, idx["ID_MENSAJE"] + 1),
                    "values": [[gmail_id]],
                },
                {
                    "range": gspread.utils.rowcol_to_a1(numero_fila, idx["ERROR"] + 1),
                    "values": [[error]],
                },
                {
                    "range": gspread.utils.rowcol_to_a1(numero_fila, idx["ESTADO"] + 1),
                    "values": [[estado]],
                },
            ])
        hoja.batch_update(cambios_resultado, value_input_option="USER_ENTERED")

        # Dar margen a la cuota por usuario de Google Sheets entre lotes.
        # Gmail no se reintenta ni se repite: esta pausa ocurre DESPUÉS de
        # registrar el resultado del lote.
        if inicio + tamano_lote < len(filas_objetivo):
            sleep(2.0)

    _recalcular_campana_desde_cola(id_campana)

    return {
        "enviados": enviados,
        "errores": errores,
        "detalle": detalle,
    }



def guardar_comentario(
    id_respuesta,
    comentario
):

    archivo = obtener_archivo()

    hoja = archivo.worksheet(
        "RESPUESTAS"
    )

    fila = buscar_fila_respuesta_por_id(
        hoja,
        id_respuesta
    )

    if not fila:

        raise ValueError(
            f"No encontré ID_RESPUESTA: {id_respuesta}"
        )

    # P = COMENTARIOS
    hoja.update_cell(
        fila,
        16,
        comentario
    )

    st.cache_data.clear()


def marcar_respuesta_gestionada(
    id_respuesta,
    comentario
):

    archivo = obtener_archivo()

    hoja = archivo.worksheet(
        "RESPUESTAS"
    )

    fila = buscar_fila_respuesta_por_id(
        hoja,
        id_respuesta
    )

    if not fila:

        raise ValueError(
            f"No encontré ID_RESPUESTA: {id_respuesta}"
        )

    # O = CHEK
    hoja.update_cell(
        fila,
        15,
        "TRUE"
    )

    # P = COMENTARIOS
    hoja.update_cell(
        fila,
        16,
        comentario
    )

    st.cache_data.clear()


# ============================================================
# PAGOS AL DÍA DESDE UNIDOS_EST
# ============================================================

@st.cache_data(ttl=600, show_spinner=False)
def cargar_pagos_al_dia_unidos():
    """Lee Unidos_Est sin indexar objetos gspread. A=referencia, C=status actual, H=fecha, I=valor."""
    archivo = obtener_gc().open_by_key(UNIDOS_EST_SPREADSHEET_ID)
    respuesta = archivo.values_get(f"'{HOJA_UNIDOS_EST}'!A:I")
    valores = respuesta.get("values", [])
    if len(valores) <= 1:
        return pd.DataFrame()

    filas = []
    for fila in valores[1:]:
        ref = normalizar_referencia(fila[0] if len(fila) > 0 else "")
        status_actual = str(fila[2] if len(fila) > 2 else "").strip()
        fecha = str(fila[7] if len(fila) > 7 else "").strip()
        valor = fila[8] if len(fila) > 8 else ""
        if not ref or normalizar(status_actual) != "AL DIA" or not fecha:
            continue
        fecha_dt = pd.to_datetime(fecha, errors="coerce", dayfirst=True)
        if pd.isna(fecha_dt):
            continue
        filas.append({
            "ID_EVENTO": f"ALDIA-{ref}-{fecha_dt.strftime('%Y%m%d')}",
            "REFERENCIA": ref,
            "FECHA_PAB": fecha_dt.strftime("%d/%m/%Y"),
            "VALOR_PAB": valor,
            "STATUS": "Al día",
            "AVISO_3_DIAS": "",
            "AVISO_HOY": "",
            "FUENTE": "Unidos_Est",
        })
    return pd.DataFrame(filas).drop_duplicates(subset=["REFERENCIA", "FECHA_PAB"], keep="last") if filas else pd.DataFrame()


def enriquecer_pagos_al_dia_con_clientes(df, df_clientes):
    if df.empty:
        return df
    salida = df.copy()
    base = df_clientes.copy()
    def clave(c):
        t = unicodedata.normalize("NFKD", str(c or ""))
        t = "".join(x for x in t if not unicodedata.combining(x))
        return re.sub(r"[^A-Z0-9]+", "_", t.upper()).strip("_")
    mapa = {clave(c): c for c in base.columns}
    def origen(*nombres):
        for n in nombres:
            if clave(n) in mapa:
                return mapa[clave(n)]
        return None
    c_ref = origen("REFERENCIA", "REFERENCE", "REF")
    if not c_ref:
        return salida
    base["_REF"] = base[c_ref].apply(normalizar_referencia)
    base = base.drop_duplicates("_REF", keep="last").set_index("_REF")
    for destino, candidatos in {
        "NOMBRE": ("NOMBRE", "NOMBRE_CLIENTE"),
        "EMAIL": ("EMAIL", "CORREO"),
        "MORA": ("MORA", "MORA_STATUS"),
        "ENCARGADO": ("ENCARGADO", "NEGOCIADOR", "PERSONA"),
    }.items():
        c = origen(*candidatos)
        salida[destino] = salida["REFERENCIA"].map(base[c].to_dict()) if c else ""
    return salida


# ============================================================
# CARGAR DATOS
# ============================================================

try:

    clientes = cargar_hoja(
        "CLIENTES"
    )

    # Destinatarios controlados para pruebas reales.
    # Estructura esperada: REFERENCIA, NOMBRE, EMAIL, SALDO, MORA, ENCARGADO,
    # EMAIL NEGOCIADOR, PLANTILLA.
    pruebas = cargar_hoja(
        "PRUEBAS"
    )

    campanas = cargar_hoja(
        "CAMPAÑAS"
    )

    cola = cargar_hoja(
        "COLA_ENVIO"
    )

    respuestas = cargar_hoja(
        "RESPUESTAS"
    )

    pab = cargar_hoja(
        "PAB_PROXIMOS"
    )

    plantillas = cargar_hoja(
        "PLANTILLAS"
    )

    alianzas = cargar_alianzas_local()

except Exception as e:

    st.error(
        "No pude conectar con Google Sheets."
    )

    st.exception(e)

    st.stop()


# Regla operativa de mora.
# No consultar DF_MORA_ESTADOS durante el arranque.
DIAS_MORA_POR_REFERENCIA = None
ERROR_DIAS_MORA = ""

# Unidos_Est no se consulta durante el arranque.
pagos_al_dia_unidos = pd.DataFrame()
ERROR_PAGOS_AL_DIA = ""


# ============================================================
# COMPLETAR NOMBRE / EMAIL DE PAB DESDE CARTERA BEREX
# ============================================================

pab, info_enriquecimiento_pab = (
    enriquecer_pab_con_cartera_berex(
        pab
    )
)


# ============================================================
# PREPARAR RESPUESTAS
# ============================================================

if "CHEK" in respuestas.columns:

    respuestas["_ATENDIDA"] = (
        respuestas["CHEK"]
        .map(es_true)
    )

else:

    respuestas["_ATENDIDA"] = False


if "FECHA_RESPUESTA" in respuestas.columns:

    respuestas["_FECHA"] = convertir_fechas(
        respuestas["FECHA_RESPUESTA"]
    )

else:

    respuestas["_FECHA"] = pd.NaT


limite_24h = (
    AHORA.replace(tzinfo=None)
    - timedelta(hours=24)
)


respuestas["_MAS_24H"] = (
    respuestas["_FECHA"].notna()
    &
    (
        respuestas["_FECHA"]
        <= limite_24h
    )
    &
    (
        ~respuestas["_ATENDIDA"]
    )
)


def texto_tiempo_pendiente(fecha):
    if pd.isna(fecha):
        return "Sin fecha"
    try:
        delta = AHORA.replace(tzinfo=None) - fecha.to_pydatetime()
        horas = max(0, int(delta.total_seconds() // 3600))
        if horas < 24:
            return f"{horas} h"
        dias = horas // 24
        resto = horas % 24
        return f"{dias} d {resto} h"
    except Exception:
        return "Sin fecha"

respuestas["_TIEMPO_PENDIENTE"] = respuestas["_FECHA"].apply(texto_tiempo_pendiente)


# Separación segura de respuestas:
# una respuesta es de Alianzas si su ID_CAMPAÑA pertenece a una campaña
# TIPO/FILTRO = ALIANZAS o PLANTILLA = TAL001.
_ids_campanas_alianzas = set()

if not campanas.empty and "ID_CAMPAÑA" in campanas.columns:
    for _, _camp in campanas.iterrows():
        _idc = str(_camp.get("ID_CAMPAÑA", "")).strip()
        _tipo = normalizar(_camp.get("FILTRO", ""))
        _plant = str(_camp.get("PLANTILLA", "")).strip().upper()
        if _idc and (_tipo in {"alianzas", "alianzas_de"} or _plant in {ALIANZAS_TEMPLATE_ID, ALIANZAS_DE_TEMPLATE_ID}):
            _ids_campanas_alianzas.add(_idc)

if "ID_CAMPAÑA" in respuestas.columns:
    respuestas["_ES_ALIANZAS"] = (respuestas["ID_CAMPAÑA"].astype(str).str.strip().isin(_ids_campanas_alianzas) | respuestas.get("PLANTILLA", pd.Series("", index=respuestas.index)).astype(str).str.strip().str.upper().isin([ALIANZAS_TEMPLATE_ID, ALIANZAS_DE_TEMPLATE_ID]))
else:
    respuestas["_ES_ALIANZAS"] = False

respuestas_alianzas = respuestas[respuestas["_ES_ALIANZAS"]].copy()
respuestas_regulares = respuestas[~respuestas["_ES_ALIANZAS"]].copy()


total_respuestas = len(
    respuestas_regulares
)

total_atendidas = int(
    respuestas_regulares["_ATENDIDA"].sum()
)

total_pendientes = int(
    (~respuestas_regulares["_ATENDIDA"]).sum()
)

pendientes_24 = int(
    respuestas_regulares["_MAS_24H"].sum()
)

total_respuestas_alianzas = len(respuestas_alianzas)
total_atendidas_alianzas = int(respuestas_alianzas["_ATENDIDA"].sum()) if not respuestas_alianzas.empty else 0
total_pendientes_alianzas = int((~respuestas_alianzas["_ATENDIDA"]).sum()) if not respuestas_alianzas.empty else 0
pendientes_24_alianzas = int(respuestas_alianzas["_MAS_24H"].sum()) if not respuestas_alianzas.empty else 0


# ============================================================
# PREPARAR PAB
# ============================================================

if "FECHA_PAB" in pab.columns:

    pab["_FECHA"] = convertir_fechas(
        pab["FECHA_PAB"]
    )

else:

    pab["_FECHA"] = pd.NaT


if "VALOR_PAB" in pab.columns:

    pab["_VALOR"] = (
        pab["VALOR_PAB"]
        .apply(numero)
    )

else:

    pab["_VALOR"] = 0.0


if "AVISO_3_DIAS" in pab.columns:

    pab["_AVISO_3"] = (
        pab["AVISO_3_DIAS"]
        .apply(aviso_generado)
    )

else:

    pab["_AVISO_3"] = False


if "AVISO_HOY" in pab.columns:

    pab["_AVISO_HOY"] = (
        pab["AVISO_HOY"]
        .apply(aviso_generado)
    )

else:

    pab["_AVISO_HOY"] = False


pab["_DIAS"] = (
    pab["_FECHA"].dt.date
    .apply(
        lambda x:
        (x - HOY).days
        if pd.notna(x)
        else None
    )
)


pab_hoy_mask = (
    pab["_DIAS"] == 0
)

pab_3_dias_mask = (
    pab["_DIAS"].notna()
    &
    (
        pab["_DIAS"] >= 0
    )
    &
    (
        pab["_DIAS"] <= 3
    )
)


total_pab_hoy = int(
    pab_hoy_mask.sum()
)


total_pab_3_dias = int(
    pab_3_dias_mask.sum()
)


valor_pab_hoy = float(
    pab.loc[
        pab_hoy_mask,
        "_VALOR"
    ].sum()
)


pendientes_aviso_hoy = int(
    (
        pab_hoy_mask
        &
        (~pab["_AVISO_HOY"])
    ).sum()
)


# Para recordatorio 3 días:
# únicamente pagos que son exactamente dentro de 3 días

pab_exactamente_3_mask = (
    pab["_DIAS"] == 3
)

pendientes_aviso_3 = int(
    (
        pab_exactamente_3_mask
        &
        (~pab["_AVISO_3"])
    ).sum()
)


total_recordatorios_pendientes = (
    pendientes_aviso_hoy
    +
    pendientes_aviso_3
)


# ============================================================
# SIDEBAR
# ============================================================

with st.sidebar:

    st.markdown(
        "## Masivos Correos"
    )

    st.caption(
        "Crecemos juntos"
    )

    st.markdown("---")

    menu = st.radio(
        "Menú",
        [
            "🏠 Inicio",
            "📧 Campañas",
            "🤝 Alianzas",
            "🏦 Pagos a Banco",
            "💬 Respuestas",
            "⚠️ Pendientes",
            "📝 Plantillas",
            "🕘 Historial",
            "⚙️ Configuración"
        ],
        label_visibility="collapsed"
    )

    st.markdown("---")

    if st.button(
        "🔄 Actualizar datos",
        use_container_width=True
    ):

        st.cache_data.clear()

        st.rerun()

    st.caption(
        AHORA.strftime(
            "Actualizado: %d/%m/%Y %I:%M %p"
        )
    )


# ============================================================
# INICIO
# ============================================================

if menu == "🏠 Inicio":

    st.markdown(
        '<div class="titulo">'
        'Masivos Bravo'
        '</div>',
        unsafe_allow_html=True
    )

    st.markdown(
        '<div class="subtitulo">'
        'Gestión de campañas, respuestas y comunicaciones con clientes'
        '</div>',
        unsafe_allow_html=True
    )

    # --------------------------------------------------------
    # KPIs OPERATIVOS DE HOY
    # --------------------------------------------------------

    enviados_hoy = 0
    errores_cola = 0

    if not cola.empty:
        if "ESTADO" in cola.columns:
            estados_cola = cola["ESTADO"].astype(str).str.strip().str.upper()
            errores_cola = int(estados_cola.isin(["ERROR", "BLOQUEADO"]).sum())
        else:
            estados_cola = pd.Series("", index=cola.index)

        if "FECHA_ENVIO" in cola.columns:
            fechas_envio = convertir_fechas(cola["FECHA_ENVIO"])
            enviados_hoy = int(
                (
                    (estados_cola == "ENVIADO")
                    &
                    (fechas_envio.dt.date == HOY)
                ).sum()
            )

    respuestas_hoy = 0
    if not respuestas.empty and "_FECHA" in respuestas.columns:
        respuestas_hoy = int(
            (respuestas["_FECHA"].dt.date == HOY).sum()
        )

    campanas_activas = 0
    if not campanas.empty and "ESTADO" in campanas.columns:
        campanas_activas = int(
            campanas["ESTADO"]
            .astype(str)
            .str.strip()
            .str.upper()
            .isin(["BORRADOR", "PROGRAMADA", "PENDIENTE", "EN PROCESO"])
            .sum()
        )

    c1, c2, c3, c4 = st.columns(4)

    c1.metric(
        "📨 Correos enviados hoy",
        enviados_hoy
    )

    c2.metric(
        "💬 Respuestas nuevas hoy",
        respuestas_hoy
    )

    c3.metric(
        "🔴 Pendientes +24h",
        pendientes_24
    )

    c4.metric(
        "🏦 PaB hoy",
        total_pab_hoy
    )

    st.markdown("---")

    p1, p2, p3, p4 = st.columns(4)

    p1.metric(
        "📅 PaB próximos 3 días",
        total_pab_3_dias
    )

    p2.metric(
        "💰 Valor PaB hoy",
        moneda(valor_pab_hoy)
    )

    p3.metric(
        "⏳ Recordatorios PaB pendientes",
        total_recordatorios_pendientes
    )

    p4.metric(
        "📧 Campañas abiertas",
        campanas_activas
    )

    # --------------------------------------------------------
    # ACCIONES RÁPIDAS
    # --------------------------------------------------------

    st.markdown("---")
    st.subheader("⚡ Acciones rápidas")
    st.caption("Accede a las funciones que más usa el equipo.")

    a1, a2, a3, a4 = st.columns(4)

    with a1:
        if st.button(
            "➕ Nueva campaña",
            use_container_width=True,
            type="primary"
        ):
            st.session_state["navegar_a"] = "📧 Campañas"
            st.session_state["abrir_nueva_campana"] = True
            st.rerun()

    with a2:
        if st.button(
            "💬 Ver respuestas",
            use_container_width=True
        ):
            st.session_state["navegar_a"] = "💬 Respuestas"
            st.rerun()

    with a3:
        if st.button(
            "🏦 Ver pagos a banco",
            use_container_width=True
        ):
            st.session_state["navegar_a"] = "🏦 Pagos a Banco"
            st.rerun()

    with a4:
        if st.button(
            "⚠️ Ver pendientes",
            use_container_width=True
        ):
            st.session_state["navegar_a"] = "⚠️ Pendientes"
            st.rerun()

    st.markdown("---")

    izquierda, derecha = st.columns([1.65, 1])

    with izquierda:
        st.subheader("🕘 Actividad reciente")

        if cola.empty:
            st.info("Todavía no hay actividad registrada en COLA_ENVIO.")
        else:
            actividad = cola.copy().tail(10).iloc[::-1]

            columnas_actividad = [
                c
                for c in [
                    "FECHA_ENVIO",
                    "FECHA_PROG",
                    "REFERENCIA",
                    "PLANTILLA",
                    "ESTADO",
                    "ENCARGADO"
                ]
                if c in actividad.columns
            ]

            st.dataframe(
                actividad[columnas_actividad],
                use_container_width=True,
                hide_index=True,
                height=330
            )

    with derecha:
        st.subheader("⚙️ Estado operativo")

        st.success(
            "🏦 **Pagos a Banco**\n\n"
            "Automatización diaria en preparación para las 8:00 a. m."
        )

        st.info(
            "📧 **Campañas de mora**\n\n"
            "Mora 1, 30, 60 y 90 se crean y programan manualmente por el equipo."
        )

        if errores_cola:
            st.warning(
                f"⚠️ Hay {errores_cola} registros con ERROR o BLOQUEADO en COLA_ENVIO."
            )
        else:
            st.success("✅ Sin errores activos detectados en la cola.")

# ============================================================
# PAGOS A BANCO
# ============================================================

elif menu == "🏦 Pagos a Banco":

    # Carga Unidos_Est únicamente cuando el usuario entra a Pagos a Banco.
    try:
        pagos_al_dia_unidos = cargar_pagos_al_dia_unidos()
        pagos_al_dia_unidos = enriquecer_pagos_al_dia_con_clientes(
            pagos_al_dia_unidos, clientes
        )

        if not pagos_al_dia_unidos.empty:
            if pab.empty:
                pab = pagos_al_dia_unidos.copy()
            else:
                for c in set(pab.columns).union(pagos_al_dia_unidos.columns):
                    if c not in pab.columns:
                        pab[c] = ""
                    if c not in pagos_al_dia_unidos.columns:
                        pagos_al_dia_unidos[c] = ""

                existentes = set(
                    zip(
                        pab["REFERENCIA"].apply(normalizar_referencia),
                        pd.to_datetime(
                            pab["FECHA_PAB"], errors="coerce", dayfirst=True
                        ).dt.strftime("%Y-%m-%d")
                    )
                ) if "REFERENCIA" in pab.columns and "FECHA_PAB" in pab.columns else set()

                pagos_al_dia_unidos = pagos_al_dia_unidos[
                    ~pagos_al_dia_unidos.apply(
                        lambda r: (
                            normalizar_referencia(r.get("REFERENCIA", "")),
                            pd.to_datetime(
                                r.get("FECHA_PAB", ""),
                                errors="coerce",
                                dayfirst=True
                            ).strftime("%Y-%m-%d")
                        ) in existentes,
                        axis=1
                    )
                ]

                pab = pd.concat(
                    [pab, pagos_al_dia_unidos[pab.columns]],
                    ignore_index=True
                )

        ERROR_PAGOS_AL_DIA = ""
    except Exception as e:
        pagos_al_dia_unidos = pd.DataFrame()
        ERROR_PAGOS_AL_DIA = str(e)

    if not pab.empty and "FECHA_PAB" in pab.columns:
        pab["_FECHA"] = pd.to_datetime(
            pab["FECHA_PAB"], errors="coerce", dayfirst=True
        ).dt.date
        pab["_DIAS"] = pab["_FECHA"].apply(
            lambda x: (x - HOY).days if pd.notna(x) else 9999
        )
        pab["_AVISO_3"] = pab.get(
            "AVISO_3_DIAS", pd.Series([""] * len(pab), index=pab.index)
        ).apply(es_true)
        pab["_AVISO_HOY"] = pab.get(
            "AVISO_HOY", pd.Series([""] * len(pab), index=pab.index)
        ).apply(es_true)

    st.markdown(
        '<div class="titulo">'
        '🏦 Pagos a Banco'
        '</div>',
        unsafe_allow_html=True
    )

    st.markdown(
        '<div class="subtitulo">'
        'Seguimiento de próximos pagos y recordatorios a clientes'
        '</div>',
        unsafe_allow_html=True
    )

    st.markdown("### 🚀 Envío PaB de hoy")
    cred_pab_hoy = credenciales_gmail_sesion()
    pendientes_hoy_reales = int(
        ((pab["_DIAS"] == 0) & (~pab["_AVISO_HOY"])).sum()
    ) if not pab.empty else 0

    cph1, cph2 = st.columns([1, 2])
    cph1.metric("Pendientes de hoy", pendientes_hoy_reales)
    with cph2:
        if cred_pab_hoy is None:
            st.warning(
                "Gmail no está conectado en esta sesión. Ve a ⚙️ Configuración "
                "y conecta Google antes de enviar."
            )
        elif pendientes_hoy_reales == 0:
            st.success("✅ No hay recordatorios PAB000 pendientes para hoy.")
        else:
            st.warning(
                f"Son las {datetime.now(TZ).strftime('%H:%M')} en Bogotá. "
                f"Hay {pendientes_hoy_reales} recordatorio(s) de pago de hoy pendientes."
            )
            confirmar_pab_hoy = st.checkbox(
                f"Confirmo enviar ahora los {pendientes_hoy_reales} PaB pendientes de hoy",
                key="confirmar_envio_pab_hoy"
            )
            if st.button(
                "🏦📨 ENVIAR PaB DE HOY AHORA",
                type="primary",
                use_container_width=True,
                disabled=not confirmar_pab_hoy,
                key="enviar_pab_hoy_ahora"
            ):
                try:
                    with st.spinner("Generando y enviando PaB de hoy..."):
                        resultado_pab_hoy = enviar_pab_hoy_ahora(cred_pab_hoy)
                    st.success(
                        f"✅ PaB procesados: {resultado_pab_hoy['enviados']} enviados, "
                        f"{resultado_pab_hoy['errores']} errores, "
                        f"{resultado_pab_hoy['omitidos']} omitidos."
                    )
                    if resultado_pab_hoy["detalle"]:
                        st.dataframe(
                            pd.DataFrame(resultado_pab_hoy["detalle"]),
                            use_container_width=True,
                            hide_index=True
                        )
                except Exception as e:
                    st.error(f"❌ No pude procesar los PaB de hoy: {e}")

    st.markdown("---")

    error_info_v2 = info_enriquecimiento_pab.get(
        "error_info_v2"
    )

    if error_info_v2:
        st.warning(
            "⚠️ No pude consultar Info_Clientes_V2: "
            + error_info_v2
        )

    nv2 = info_enriquecimiento_pab.get(
        "nombres_completados_info_v2",
        0
    )
    ev2 = info_enriquecimiento_pab.get(
        "emails_completados_info_v2",
        0
    )

    if nv2 or ev2:
        st.success(
            "✅ Datos de clientes completados: "
            f"{nv2} nombres / {ev2} correos"
        )

    faltan_nombre = info_enriquecimiento_pab.get(
        "sin_nombre",
        0
    )
    faltan_email = info_enriquecimiento_pab.get(
        "sin_email",
        0
    )

    if faltan_nombre or faltan_email:
        st.caption(
            f"ℹ️ Aún faltan {faltan_nombre} nombres y "
            f"{faltan_email} correos después de consultar Info_Clientes_V2."
        )

    # --------------------------------------------------------
    # MÉTRICAS
    # --------------------------------------------------------

    m1, m2, m3, m4 = st.columns(
        4
    )

    m1.metric(
        "🏦 Pagos hoy",
        total_pab_hoy
    )

    m2.metric(
        "📅 Hoy + próximos 3 días",
        total_pab_3_dias
    )

    m3.metric(
        "💰 Valor pagos hoy",
        moneda(
            valor_pab_hoy
        )
    )

    m4.metric(
        "⚠️ Avisos pendientes",
        total_recordatorios_pendientes
    )

    st.markdown("---")

    # --------------------------------------------------------
    # FILTROS
    # --------------------------------------------------------

    st.subheader(
        "🔎 Buscar y filtrar"
    )

    f1, f2, f3 = st.columns(
        [1.5, 1, 1]
    )

    with f1:

        buscar_pab = st.text_input(
            "Buscar",
            placeholder=(
                "Referencia, deuda, nombre, correo..."
            ),
            key="buscar_pab"
        )

    with f2:

        encargados = []

        if "ENCARGADO" in pab.columns:

            encargados = sorted(
                [
                    str(x).strip()
                    for x in pab[
                        "ENCARGADO"
                    ].unique()
                    if str(x).strip()
                ]
            )

        encargado_pab = st.selectbox(
            "Encargado",
            ["Todos"] + encargados,
            key="encargado_pab"
        )

    with f3:

        negociadores = []

        if "NEGOCIADOR" in pab.columns:

            negociadores = sorted(
                [
                    str(x).strip()
                    for x in pab[
                        "NEGOCIADOR"
                    ].unique()
                    if str(x).strip()
                ]
            )

        negociador_pab = st.selectbox(
            "Negociador",
            ["Todos"] + negociadores,
            key="negociador_pab"
        )

    f4, f5, f6 = st.columns(
        3
    )

    with f4:

        semaforos = []

        if "SEMAFORO" in pab.columns:

            semaforos = sorted(
                [
                    str(x).strip()
                    for x in pab[
                        "SEMAFORO"
                    ].unique()
                    if str(x).strip()
                ]
            )

        semaforo_pab = st.selectbox(
            "Semáforo",
            ["Todos"] + semaforos,
            key="semaforo_pab"
        )

    with f5:

        ventana_pab = st.selectbox(
            "Fecha",
            [
                "Próximos pagos",
                "Hoy",
                "Próximos 3 días",
                "Este mes",
                "Todos"
            ],
            key="ventana_pab"
        )

    with f6:

        aviso_pab = st.selectbox(
            "Estado recordatorio",
            [
                "Todos",
                "Aviso pendiente",
                "Aviso generado"
            ],
            key="aviso_pab"
        )

    # --------------------------------------------------------
    # FILTRAR
    # --------------------------------------------------------

    vista_pab = pab.copy()


    if buscar_pab.strip():

        texto = (
            buscar_pab
            .strip()
            .lower()
        )

        columnas_busqueda = [
            c
            for c in [
                "REFERENCIA",
                "ID_DEUDA",
                "NOMBRE",
                "EMAIL",
                "NEGOCIADOR",
                "ENCARGADO"
            ]
            if c in vista_pab.columns
        ]

        mascara = pd.Series(
            False,
            index=vista_pab.index
        )

        for col in columnas_busqueda:

            mascara |= (
                vista_pab[col]
                .astype(str)
                .str.lower()
                .str.contains(
                    texto,
                    regex=False,
                    na=False
                )
            )

        vista_pab = vista_pab[
            mascara
        ]


    if (
        encargado_pab != "Todos"
        and
        "ENCARGADO" in vista_pab.columns
    ):

        vista_pab = vista_pab[
            vista_pab["ENCARGADO"]
            == encargado_pab
        ]


    if (
        negociador_pab != "Todos"
        and
        "NEGOCIADOR" in vista_pab.columns
    ):

        vista_pab = vista_pab[
            vista_pab["NEGOCIADOR"]
            == negociador_pab
        ]


    if (
        semaforo_pab != "Todos"
        and
        "SEMAFORO" in vista_pab.columns
    ):

        vista_pab = vista_pab[
            vista_pab["SEMAFORO"]
            == semaforo_pab
        ]


    if ventana_pab == "Próximos pagos":

        vista_pab = vista_pab[
            vista_pab["_DIAS"].notna()
            &
            (
                vista_pab["_DIAS"]
                >= 0
            )
        ]


    elif ventana_pab == "Hoy":

        vista_pab = vista_pab[
            vista_pab["_DIAS"]
            == 0
        ]


    elif ventana_pab == "Próximos 3 días":

        vista_pab = vista_pab[
            vista_pab["_DIAS"].notna()
            &
            (
                vista_pab["_DIAS"]
                >= 0
            )
            &
            (
                vista_pab["_DIAS"]
                <= 3
            )
        ]


    elif ventana_pab == "Este mes":

        vista_pab = vista_pab[
            vista_pab["_FECHA"].notna()
            &
            (
                vista_pab["_FECHA"].dt.month
                == HOY.month
            )
            &
            (
                vista_pab["_FECHA"].dt.year
                == HOY.year
            )
        ]


    if aviso_pab != "Todos":

        def tiene_aviso_correcto(fila):

            dias = fila["_DIAS"]

            if dias == 0:
                return bool(
                    fila["_AVISO_HOY"]
                )

            if dias == 3:
                return bool(
                    fila["_AVISO_3"]
                )

            return False


        estado_aviso_fila = (
            vista_pab.apply(
                tiene_aviso_correcto,
                axis=1
            )
        )


        if aviso_pab == "Aviso generado":

            vista_pab = vista_pab[
                estado_aviso_fila
            ]


        elif aviso_pab == "Aviso pendiente":

            vista_pab = vista_pab[
                ~estado_aviso_fila
            ]


    vista_pab = vista_pab.sort_values(
        "_FECHA",
        ascending=True,
        na_position="last"
    )

    st.markdown("---")

    # --------------------------------------------------------
    # RESULTADOS
    # --------------------------------------------------------

    st.write(
        f"### 📋 {len(vista_pab)} pagos encontrados"
    )

    if vista_pab.empty:

        st.info(
            "No hay pagos que cumplan "
            "los filtros seleccionados."
        )

    else:

        # Tabla resumen
        columnas_tabla = [
            c
            for c in [
                "REFERENCIA",
                "ID_DEUDA",
                "NOMBRE",
                "FECHA_PAB",
                "VALOR_PAB",
                "NEGOCIADOR",
                "ENCARGADO",
                "SEMAFORO",
                "N_PAGO_ACTUAL",
                "N_PAGOS_RESTANTES",
                "AVISO_3_DIAS",
                "AVISO_HOY"
            ]
            if c in vista_pab.columns
        ]

        st.dataframe(
            vista_pab[
                columnas_tabla
            ],
            use_container_width=True,
            hide_index=True,
            height=360
        )

        st.markdown("---")

        st.subheader(
            "🔍 Detalle de pagos"
        )

        cantidad_pab = st.selectbox(
            "Mostrar detalle de",
            [
                10,
                20,
                50
            ],
            index=0
        )


        for idx, fila in (
            vista_pab
            .head(cantidad_pab)
            .iterrows()
        ):

            nombre = str(
                fila.get(
                    "NOMBRE",
                    "Cliente"
                )
            ).strip()

            referencia = str(
                fila.get(
                    "REFERENCIA",
                    ""
                )
            ).strip()

            fecha_pab = str(
                fila.get(
                    "FECHA_PAB",
                    ""
                )
            ).strip()

            valor_pab = str(
                fila.get(
                    "VALOR_PAB",
                    ""
                )
            ).strip()

            encargado = str(
                fila.get(
                    "ENCARGADO",
                    ""
                )
            ).strip()

            negociador = str(
                fila.get(
                    "NEGOCIADOR",
                    ""
                )
            ).strip()

            semaforo = str(
                fila.get(
                    "SEMAFORO",
                    ""
                )
            ).strip()

            dias = fila.get(
                "_DIAS"
            )

            aviso_3 = bool(
                fila.get(
                    "_AVISO_3",
                    False
                )
            )

            aviso_hoy_fila = bool(
                fila.get(
                    "_AVISO_HOY",
                    False
                )
            )


            if dias == 0:

                estado_fecha = (
                    "🔴 HOY"
                )

            elif dias == 1:

                estado_fecha = (
                    "🟠 Mañana"
                )

            elif dias == 3:

                estado_fecha = (
                    "🟡 En 3 días"
                )

            elif (
                dias is not None
                and
                dias > 0
            ):

                estado_fecha = (
                    f"🟢 En {int(dias)} días"
                )

            elif (
                dias is not None
                and
                dias < 0
            ):

                estado_fecha = (
                    f"⚪ Vencido hace "
                    f"{abs(int(dias))} días"
                )

            else:

                estado_fecha = (
                    "Fecha no disponible"
                )


            titulo = (
                f"{estado_fecha} · "
                f"{nombre} · "
                f"{referencia}"
            )


            with st.expander(
                titulo,
                expanded=False
            ):

                d1, d2, d3, d4 = st.columns(
                    4
                )

                d1.write(
                    "**Fecha PaB**"
                )

                d1.write(
                    fecha_pab
                )

                d2.write(
                    "**Valor PaB**"
                )

                d2.write(
                    valor_pab
                )

                d3.write(
                    "**Encargado**"
                )

                d3.write(
                    encargado
                )

                d4.write(
                    "**Semáforo**"
                )

                d4.write(
                    semaforo
                )

                st.markdown("---")

                e1, e2, e3 = st.columns(
                    3
                )

                e1.write(
                    "**Negociador**"
                )

                e1.write(
                    negociador
                )

                e2.write(
                    "**Pago actual**"
                )

                e2.write(
                    fila.get(
                        "N_PAGO_ACTUAL",
                        ""
                    )
                )

                e3.write(
                    "**Pagos restantes**"
                )

                e3.write(
                    fila.get(
                        "N_PAGOS_RESTANTES",
                        ""
                    )
                )

                st.markdown("---")

                a1, a2 = st.columns(
                    2
                )

                if aviso_3:

                    a1.success(
                        "✅ Recordatorio 3 días generado"
                    )

                else:

                    a1.warning(
                        "⏳ Recordatorio 3 días pendiente"
                    )


                if aviso_hoy_fila:

                    a2.success(
                        "✅ Recordatorio del día generado"
                    )

                else:

                    a2.warning(
                        "⏳ Recordatorio del día pendiente"
                    )

                st.markdown("---")

                vista_previa = preparar_vista_previa_pab(
                    fila
                )

                if vista_previa is None:

                    st.info(
                        "ℹ️ Este pago no requiere un recordatorio "
                        "hoy. La vista previa aparecerá cuando falten "
                        "exactamente 3 días o cuando sea la fecha del pago."
                    )

                elif vista_previa.get("error"):

                    st.error(
                        vista_previa["error"]
                    )

                else:

                    st.markdown(
                        "#### ✉️ Vista previa del correo"
                    )

                    st.caption(
                        f"Plantilla: {vista_previa['id_plantilla']} · "
                        f"{vista_previa['tipo_aviso']}"
                    )

                    email_cliente = str(
                        fila.get(
                            "EMAIL",
                            ""
                        )
                    ).strip()

                    if email_cliente:

                        st.write(
                            f"**Para:** {email_cliente}"
                        )

                    else:

                        st.warning(
                            "⚠️ Este registro no tiene correo del cliente."
                        )

                    st.write(
                        "**Asunto**"
                    )

                    st.code(
                        vista_previa["asunto"],
                        language=None
                    )

                    st.write(
                        "**Cuerpo**"
                    )

                    st.markdown(
                        vista_previa["cuerpo"],
                        unsafe_allow_html=True
                    )

                    st.info(
                        "🔒 Este botón solo agrega el recordatorio a "
                        "COLA_ENVIO. No envía el correo directamente."
                    )

                    puede_agregar = True
                    motivo_bloqueo = ""

                    if not email_cliente:

                        puede_agregar = False
                        motivo_bloqueo = (
                            "El cliente no tiene correo."
                        )

                    elif excede_limite_mora(
                        fila.get("REFERENCIA", ""),
                        fila.get("MORA", "")
                    ):

                        puede_agregar = False
                        motivo_bloqueo = (
                            "Cliente excluido por tener 366 días o más en mora."
                        )

                    elif (
                        vista_previa["id_plantilla"] == "PAB000"
                        and fila.get("_AVISO_HOY", False)
                    ):

                        puede_agregar = False
                        motivo_bloqueo = (
                            "El recordatorio de hoy ya figura como generado."
                        )

                    elif (
                        vista_previa["id_plantilla"] == "PAB003"
                        and fila.get("_AVISO_3", False)
                    ):

                        puede_agregar = False
                        motivo_bloqueo = (
                            "El recordatorio de 3 días ya figura como generado."
                        )

                    if not puede_agregar:

                        st.warning(
                            f"⚠️ {motivo_bloqueo}"
                        )

                    confirmar = st.checkbox(
                        "Confirmo que revisé la vista previa y quiero "
                        "agregar este recordatorio a COLA_ENVIO.",
                        key=f"confirmar_pab_{idx}"
                    )

                    if st.button(
                        "📤 Agregar recordatorio a COLA_ENVIO",
                        key=f"agregar_pab_{idx}",
                        use_container_width=True,
                        type="primary",
                        disabled=(
                            (not confirmar)
                            or
                            (not puede_agregar)
                        )
                    ):

                        try:

                            id_envio = agregar_recordatorio_pab_a_cola(
                                fila,
                                vista_previa
                            )

                            st.success(
                                "✅ Recordatorio agregado correctamente "
                                f"a COLA_ENVIO. ID: {id_envio}"
                            )

                            st.rerun()

                        except Exception as e:

                            st.error(
                                f"❌ No se pudo agregar: {e}"
                            )

                st.caption(
                    "Masivos Bravo valida duplicados, mora menor a 366 días y "
                    "Excluir_correo antes de escribir en COLA_ENVIO."
                )


# ============================================================
# RESPUESTAS
# ============================================================

elif menu == "💬 Respuestas":

    st.markdown(
        '<div class="titulo">'
        '💬 Respuestas'
        '</div>',
        unsafe_allow_html=True
    )

    st.markdown(
        '<div class="subtitulo">'
        'Bandeja de respuestas recibidas de clientes'
        '</div>',
        unsafe_allow_html=True
    )

    cred_respuestas = credenciales_gmail_sesion()
    col_sync, col_estado_sync = st.columns([1, 3])

    with col_sync:
        if st.button(
            "🔄 Sincronizar Gmail",
            key="sincronizar_respuestas_gmail",
            use_container_width=True,
            type="primary"
        ):
            if cred_respuestas is None:
                st.error("Conecta Gmail desde ⚙️ Configuración primero.")
            else:
                try:
                    with st.spinner("Buscando respuestas nuevas en Gmail..."):
                        resultado_sync = sincronizar_respuestas_gmail(cred_respuestas)
                    st.success(
                        f"✅ {resultado_sync['nuevas']} respuesta(s) nueva(s). "
                        f"Revisadas: {resultado_sync['revisadas']} · "
                        f"Sin relación: {resultado_sync['sin_relacion']}."
                    )
                    st.rerun()
                except Exception as e:
                    st.error(f"No pude sincronizar Gmail: {e}")

    with col_estado_sync:
        if cred_respuestas is None:
            st.caption(
                "Gmail no está conectado. Ve a ⚙️ Configuración y vuelve a conectar "
                "Google para habilitar lectura de respuestas."
            )
        else:
            st.caption(
                "Busca respuestas dirigidas a estructurados@gobravo.com.co, "
                "evita duplicados y las registra directamente en RESPUESTAS."
            )

    m1, m2, m3, m4 = st.columns(
        4
    )

    m1.metric(
        "💬 Total",
        total_respuestas
    )

    m2.metric(
        "🟡 Pendientes",
        total_pendientes
    )

    m3.metric(
        "🔴 Pendientes +24h",
        pendientes_24
    )

    m4.metric(
        "✅ Atendidas",
        total_atendidas
    )

    st.markdown("---")

    st.subheader(
        "🔎 Buscar y filtrar"
    )

    f1, f2, f3 = st.columns(
        [1.5, 1, 1]
    )

    with f1:

        buscar = st.text_input(
            "Buscar",
            placeholder=(
                "Nombre, referencia, correo "
                "o respuesta..."
            )
        )

    with f2:

        encargados_resp = []

        if "ENCARGADO" in respuestas_regulares.columns:

            encargados_resp = sorted(
                [
                    str(x).strip()
                    for x in respuestas_regulares[
                        "ENCARGADO"
                    ].unique()
                    if str(x).strip()
                ]
            )

        encargado_filtro = st.selectbox(
            "Encargado",
            ["Todos"] + encargados_resp,
            key="encargado_resp"
        )

    with f3:

        estado_filtro = st.selectbox(
            "Estado",
            [
                "Pendientes",
                "Pendientes +24h",
                "Atendidas",
                "Todas"
            ]
        )

    vista = respuestas_regulares.copy()

    if estado_filtro == "Pendientes":

        vista = vista[
            ~vista["_ATENDIDA"]
        ]

    elif estado_filtro == "Pendientes +24h":

        vista = vista[
            vista["_MAS_24H"]
        ]

    elif estado_filtro == "Atendidas":

        vista = vista[
            vista["_ATENDIDA"]
        ]

    if (
        encargado_filtro != "Todos"
        and
        "ENCARGADO" in vista.columns
    ):

        vista = vista[
            vista["ENCARGADO"]
            == encargado_filtro
        ]

    if buscar.strip():

        texto = (
            buscar
            .lower()
            .strip()
        )

        columnas_busqueda = [
            c
            for c in [
                "NOMBRE_CLIENTE",
                "REFERENCIA",
                "EMAIL_CLIENTE",
                "RESPUESTA",
                "ASUNTO"
            ]
            if c in vista.columns
        ]

        mascara = pd.Series(
            False,
            index=vista.index
        )

        for col in columnas_busqueda:

            mascara |= (
                vista[col]
                .astype(str)
                .str.lower()
                .str.contains(
                    texto,
                    regex=False,
                    na=False
                )
            )

        vista = vista[
            mascara
        ]

    vista = vista.sort_values(
        "_FECHA",
        ascending=False,
        na_position="last"
    )

    st.markdown("---")

    st.write(
        f"### 📥 {len(vista)} resultados"
    )

    for idx, fila in (
        vista
        .head(50)
        .iterrows()
    ):

        id_respuesta = str(
            fila.get(
                "ID_RESPUESTA",
                ""
            )
        ).strip()

        nombre = str(
            fila.get(
                "NOMBRE_CLIENTE",
                "Cliente"
            )
        ).strip()

        referencia = str(
            fila.get(
                "REFERENCIA",
                ""
            )
        ).strip()

        encargado = str(
            fila.get(
                "ENCARGADO",
                ""
            )
        ).strip()

        asunto = str(
            fila.get(
                "ASUNTO",
                ""
            )
        ).strip()

        respuesta_cliente = str(
            fila.get(
                "RESPUESTA",
                ""
            )
        ).strip()

        comentario_actual = str(
            fila.get(
                "COMENTARIOS",
                ""
            )
        ).strip()

        atendida = bool(
            fila["_ATENDIDA"]
        )

        mas_24h = bool(
            fila["_MAS_24H"]
        )

        if atendida:

            estado_txt = (
                "✅ Atendida"
            )

        elif mas_24h:

            estado_txt = (
                "🔴 Pendiente +24h"
            )

        else:

            estado_txt = (
                "🟡 Pendiente"
            )

        titulo = (
            f"{estado_txt} · "
            f"{nombre}"
        )

        if referencia:

            titulo += (
                f" · {referencia}"
            )

        with st.expander(
            titulo,
            expanded=False
        ):

            a, b, c = st.columns(
                3
            )

            a.write(
                "**Cliente**"
            )

            a.write(
                nombre
            )

            b.write(
                "**Referencia**"
            )

            b.write(
                referencia
            )

            c.write(
                "**Encargado**"
            )

            c.write(
                encargado
            )

            d, e, f = st.columns(3)
            d.write("**Fecha respuesta**")
            fecha_txt = fila.get("FECHA_RESPUESTA", "")
            d.write(str(fecha_txt) if str(fecha_txt).strip() else "—")
            e.write("**Campaña**")
            camp_txt = str(fila.get("ID_CAMPAÑA", "")).strip()
            e.write(camp_txt if camp_txt else "—")
            f.write("**Tiempo pendiente**")
            f.write("Gestionada" if atendida else str(fila.get("_TIEMPO_PENDIENTE", "Sin fecha")))

            email_txt = str(fila.get("EMAIL_CLIENTE", "")).strip()
            if email_txt:
                st.caption(f"📧 {email_txt}")

            st.markdown("---")

            st.write(
                "**Asunto**"
            )

            st.write(
                asunto
            )

            st.write(
                "**Respuesta del cliente**"
            )

            st.info(
                respuesta_cliente
                if respuesta_cliente
                else "Sin texto"
            )

            st.markdown("---")

            comentario_nuevo = st.text_area(
                "🗒️ Comentario interno",
                value=comentario_actual,
                placeholder=(
                    "Escribe aquí el comentario "
                    "de gestión..."
                ),
                height=100,
                key=f"comentario_{id_respuesta}_{idx}"
            )

            if atendida:

                st.success(
                    "✅ Esta respuesta ya está gestionada."
                )

                if st.button(
                    "💾 Guardar comentario",
                    key=f"guardar_{id_respuesta}_{idx}",
                    use_container_width=True
                ):

                    try:

                        guardar_comentario(
                            id_respuesta,
                            comentario_nuevo
                        )

                        st.rerun()

                    except Exception as e:

                        st.error(
                            f"Error: {e}"
                        )

            else:

                col1, col2 = st.columns(
                    2
                )

                with col1:

                    if st.button(
                        "💾 Guardar comentario",
                        key=f"guardar_{id_respuesta}_{idx}",
                        use_container_width=True
                    ):

                        try:

                            guardar_comentario(
                                id_respuesta,
                                comentario_nuevo
                            )

                            st.rerun()

                        except Exception as e:

                            st.error(
                                f"Error: {e}"
                            )

                with col2:

                    if st.button(
                        "✅ Marcar gestionada",
                        key=f"gestionar_{id_respuesta}_{idx}",
                        use_container_width=True,
                        type="primary"
                    ):

                        try:

                            marcar_respuesta_gestionada(
                                id_respuesta,
                                comentario_nuevo
                            )

                            st.rerun()

                        except Exception as e:

                            st.error(
                                f"Error: {e}"
                            )


# ============================================================
# CAMPAÑAS
# ============================================================


elif menu == "🤝 Alianzas":
    st.markdown('<div class="titulo">🤝 Alianzas</div>', unsafe_allow_html=True)
    st.markdown(
        '<div class="subtitulo">Clientes con ofertas especiales de descuento</div>',
        unsafe_allow_html=True
    )

    tab_base_alianzas, tab_deposito_extra, tab_resp_alianzas = st.tabs([
        "📨 Base y campañas",
        "💰 Depósito Extra",
        "💬 Respuestas Alianzas",
    ])

    with tab_base_alianzas:
        st.info(
            "Fuente: Masivos_Descuento · pestaña más reciente disponible hasta hoy. "
            "La sincronización carga Referencia, Cédula, Banco, Correo y Nombre Limpio."
        )

        if st.button(
            "🔄 Sincronizar base de Alianzas",
            type="primary",
            use_container_width=True,
            key="sync_alianzas"
        ):
            try:
                cantidad, pestana = sincronizar_alianzas()
                st.success(
                    f"✅ {cantidad} referencias sincronizadas desde {pestana}."
                )
                st.rerun()
            except Exception as e:
                st.error(
                    f"❌ No pude sincronizar Alianzas: {e}"
                )

        if alianzas.empty:
            st.warning("La hoja ALIANZAS todavía está vacía. Sincronízala primero.")
        else:
            vista_a = alianzas.copy()
            for c in ["REFERENCIA", "NOMBRE", "BANCO", "EMAIL"]:
                if c not in vista_a.columns:
                    vista_a[c] = ""

            bancos = sorted({
                str(x).strip()
                for x in vista_a["BANCO"].tolist()
                if str(x).strip()
            })
            con_email = int((vista_a["EMAIL"].astype(str).str.strip() != "").sum())

            c1, c2, c3, c4 = st.columns(4)
            c1.metric("Referencias", len(vista_a))
            c2.metric("Con correo", con_email)
            c3.metric("Sin correo", len(vista_a) - con_email)
            c4.metric("Bancos", len(bancos))

            st.divider()

            bancos_sel = st.multiselect(
                "Bancos a incluir",
                bancos,
                default=bancos,
                key="bancos_alianzas"
            )

            previa = (
                vista_a[vista_a["BANCO"].astype(str).isin(bancos_sel)].copy()
                if bancos_sel
                else vista_a.iloc[0:0].copy()
            )

            st.dataframe(
                previa[
                    [c for c in ["REFERENCIA", "NOMBRE", "BANCO", "EMAIL"] if c in previa.columns]
                ].head(300),
                use_container_width=True,
                hide_index=True
            )

            with st.expander("👁️ Ver ejemplo TAL001", expanded=False):
                if not previa.empty:
                    ej = previa.iloc[0]
                    asunto = reemplazar_variables_genericas(
                        plantilla_alianzas_virtual().get("ASUNTO", ""),
                        ej
                    )
                    st.caption(f"Asunto: {asunto}")
                    components.html(
                        html_alianzas_bravo(
                            ej.get("NOMBRE", ""),
                            ej.get("BANCO", "")
                        ),
                        height=980,
                        scrolling=True
                    )
                else:
                    st.info("Selecciona al menos un banco para ver el ejemplo.")

            with st.expander("🧪 Prueba de remitente Alianzas (sin clientes reales)", expanded=False):
                st.caption(
                    "Esta prueba envía exclusivamente a dioben2523@gmail.com. "
                    "No crea campañas, no modifica COLA_ENVIO y no utiliza los 397 contactos."
                )
                st.write("**Remitente solicitado:** " + ALIANZAS_RESPUESTAS_EMAIL)
                st.write("**Destinatario:** dioben2523@gmail.com")
                cred_prueba_alianzas = credenciales_gmail_sesion()
                if cred_prueba_alianzas is None:
                    st.warning("Conecta Google en Configuración antes de hacer la prueba.")
                else:
                    if st.button(
                        "📨 Enviar UNA prueba desde Alianzas",
                        key="alianzas_prueba_remitente_streamlit",
                        use_container_width=True
                    ):
                        try:
                            respuesta_prueba = enviar_mensaje_gmail(
                                cred_prueba_alianzas,
                                "dioben2523@gmail.com",
                                "[PRUEBA ALIANZAS] Verificar remitente Bravo",
                                html_alianzas_bravo("Cliente de prueba", "Banco de prueba"),
                                remitente=ALIANZAS_RESPUESTAS_EMAIL,
                            )
                            st.success(
                                "Gmail aceptó el envío de prueba. Comprueba en el correo recibido "
                                "que el campo De diga alianzasco@gobravo.com.co. "
                                "ID: " + str(respuesta_prueba.get("id", ""))
                            )
                        except Exception as error_prueba:
                            st.error(
                                "No se envió la prueba de Alianzas: "
                                + str(error_prueba)
                            )

            with st.form("form_alianzas"):
                nombre_c = st.text_input(
                    "Nombre de la campaña",
                    value=f"Alianzas descuentos - {HOY.strftime('%d/%m/%Y')}"
                )
                x1, x2 = st.columns(2)
                with x1:
                    fecha_c = st.date_input(
                        "Fecha programada",
                        value=HOY,
                        key="alianzas_fecha"
                    )
                with x2:
                    hora_c = st.time_input(
                        "Hora programada",
                        value=AHORA.replace(second=0, microsecond=0).time(),
                        key="alianzas_hora"
                    )

                comentarios_c = st.text_area("Comentarios", height=80)
                crear_c = st.form_submit_button(
                    "💾 Crear campaña ALIANZAS como BORRADOR",
                    type="primary",
                    use_container_width=True
                )

            if crear_c:
                if not bancos_sel:
                    st.error("Selecciona al menos un banco.")
                else:
                    try:
                        marca = "[BANCOS_ALIANZAS:" + "|".join(bancos_sel) + "]"
                        comentarios_final = (
                            (comentarios_c + "\n" if comentarios_c else "")
                            + marca
                        )
                        id_nueva = crear_campana_manual(
                            nombre_c,
                            "ALIANZAS",
                            ALIANZAS_TEMPLATE_ID,
                            fecha_c,
                            hora_c,
                            comentarios_final,
                            ""
                        )
                        st.success(
                            f"✅ Campaña {id_nueva} creada. "
                            "Ahora ve a 📧 Campañas para revisar, preparar y enviar."
                        )
                        st.rerun()
                    except Exception as e:
                        st.error(f"❌ No pude crear la campaña: {e}")

    with tab_deposito_extra:
        st.subheader("💰 Alianzas · Depósito Extra")
        st.info(
            "Fuente: Masivos_Descuento_LIocalizado → pestaña DE. "
            "A = Referencia, D = Primer Nombre, F = Banco, G = DE_Tradicional. "
            "J = Correo. La fuente DE se consulta directamente y no se modifica "
            "la base de ilocalizados."
        )
        if st.button("🔄 Consultar base DE", key="de_actualizar"):
            st.cache_data.clear()
            st.rerun()
        try:
            base_de = leer_fuente_alianzas_deposito_extra()
        except Exception as error_de:
            base_de = pd.DataFrame()
            st.error("No se pudo consultar DE: " + str(error_de))
        if base_de.empty:
            st.warning("No hay registros válidos con referencia, nombre, banco y DE_Tradicional mayor a cero.")
        else:
            total_de = len(base_de)
            con_mail_de = int(base_de["EMAIL"].astype(str).str.fullmatch(
                r"[^@\s]+@[^@\s]+\.[^@\s]+"
            ).fillna(False).sum())
            met1,met2,met3 = st.columns(3)
            met1.metric("Referencias DE válidas", total_de)
            met2.metric("Con correo", con_mail_de)
            met3.metric("Sin correo", total_de-con_mail_de)
            bancos_de = sorted(x for x in base_de["BANCO"].unique() if str(x).strip())
            bancos_elegidos_de = st.multiselect(
                "Bancos a incluir · Depósito Extra",
                bancos_de,
                default=bancos_de,
                key="bancos_de_extra",
            )
            vista_de = base_de[base_de["BANCO"].isin(bancos_elegidos_de)].copy()
            vista_de["DE_ESTIMADO"] = vista_de["DE_TRADICIONAL"].apply(dinero_colombiano)
            st.dataframe(
                vista_de[["REFERENCIA","NOMBRE","BANCO","DE_ESTIMADO","EMAIL"]].head(300),
                use_container_width=True, hide_index=True
            )
            with st.expander("👁️ Ver ejemplo Depósito Extra · TALDE001",expanded=False):
                if vista_de.empty:
                    st.info("Selecciona al menos un banco.")
                else:
                    ej_de = vista_de.iloc[0]
                    st.caption(
                        "Vista previa con valores reales de la primera referencia mostrada. "
                        "DE_Tradicional se presenta como aporte adicional estimado."
                    )
                    components.html(
                        html_deposito_extra(
                            ej_de["NOMBRE"], ej_de["BANCO"], ej_de["DE_TRADICIONAL"],
                            BRAVO_LOGO_URL, ALIANZAS_WHATSAPP
                        ), height=950, scrolling=True
                    )
            with st.form("form_alianzas_deposito_extra"):
                nombre_de = st.text_input(
                    "Nombre de la campaña · Depósito Extra",
                    value=f"Alianzas Depósito Extra - {HOY.strftime('%d/%m/%Y')}"
                )
                c_de1,c_de2 = st.columns(2)
                with c_de1:
                    fecha_de = st.date_input("Fecha programada DE",value=HOY,key="fecha_de")
                with c_de2:
                    hora_de = st.time_input("Hora programada DE",value=AHORA.replace(second=0,microsecond=0).time(),key="hora_de")
                comentario_de = st.text_area("Comentarios internos DE",height=75)
                confirmar_de = st.checkbox(
                    "He revisado la base DE y los importes estimados; crear únicamente como BORRADOR."
                )
                crear_de = st.form_submit_button(
                    "💾 Crear campaña DEPÓSITO EXTRA como BORRADOR",
                    type="primary", use_container_width=True
                )
            if crear_de:
                if not bancos_elegidos_de:
                    st.error("Selecciona al menos un banco.")
                elif con_mail_de == 0:
                    st.error("No hay correos vinculados para DE. No se creará la campaña.")
                elif not confirmar_de:
                    st.error("Confirma la revisión de los importes antes de crear.")
                else:
                    try:
                        marca_de = "[BANCOS_ALIANZAS:" + "|".join(bancos_elegidos_de) + "]"
                        id_de = crear_campana_manual(
                            nombre_de, "ALIANZAS_DE", ALIANZAS_DE_TEMPLATE_ID,
                            fecha_de, hora_de,
                            (comentario_de + "\n" if comentario_de else "")+marca_de, ""
                        )
                        st.success(
                            f"Campaña {id_de} creada como BORRADOR. "
                            "Ve a 📧 Campañas para revisar la elegibilidad, preparar y autorizar el envío."
                        )
                    except Exception as exc_de:
                        st.error("No se pudo crear la campaña: "+str(exc_de))

    with tab_resp_alianzas:
        if st.button("🔄 Sincronizar respuestas de Alianzas", key="sync_respuestas_alianzas"):
            cred = credenciales_gmail_sesion()
            if cred is None:
                st.error("Conecta Gmail en Configuración para consultar respuestas.")
            else:
                try:
                    res = sincronizar_respuestas_gmail(cred, dias=90, max_mensajes=1000)
                    st.success("Respuestas nuevas registradas: " + str(res["nuevas"]))
                    st.rerun()
                except Exception as exc:
                    st.error("Error de sincronización: " + str(exc))
        st.caption(
            "Aquí aparecen únicamente respuestas cuyo ID_CAMPAÑA pertenece a "
            "una campaña ALIANZAS / TAL001."
        )

        r1, r2, r3, r4 = st.columns(4)
        r1.metric("💬 Total", total_respuestas_alianzas)
        r2.metric("🟡 Pendientes", total_pendientes_alianzas)
        r3.metric("🔴 +24h", pendientes_24_alianzas)
        r4.metric("✅ Atendidas", total_atendidas_alianzas)

        if respuestas_alianzas.empty:
            st.info("Todavía no hay respuestas asociadas a campañas de Alianzas.")
        else:
            fa1, fa2, fa3 = st.columns([1.5, 1, 1])
            with fa1:
                buscar_a = st.text_input(
                    "Buscar respuesta",
                    placeholder="Nombre, referencia, correo o respuesta...",
                    key="buscar_resp_alianzas"
                )
            with fa2:
                encargados_a = sorted([
                    str(x).strip()
                    for x in respuestas_alianzas.get(
                        "ENCARGADO", pd.Series(dtype=str)
                    ).unique()
                    if str(x).strip()
                ])
                encargado_a = st.selectbox(
                    "Encargado",
                    ["Todos"] + encargados_a,
                    key="encargado_resp_alianzas"
                )
            with fa3:
                estado_a = st.selectbox(
                    "Estado",
                    ["Pendientes", "Pendientes +24h", "Atendidas", "Todas"],
                    key="estado_resp_alianzas"
                )

            vista_r = respuestas_alianzas.copy()

            if estado_a == "Pendientes":
                vista_r = vista_r[~vista_r["_ATENDIDA"]]
            elif estado_a == "Pendientes +24h":
                vista_r = vista_r[vista_r["_MAS_24H"]]
            elif estado_a == "Atendidas":
                vista_r = vista_r[vista_r["_ATENDIDA"]]

            if encargado_a != "Todos" and "ENCARGADO" in vista_r.columns:
                vista_r = vista_r[vista_r["ENCARGADO"] == encargado_a]

            if buscar_a.strip():
                q = buscar_a.lower().strip()
                mask = pd.Series(False, index=vista_r.index)
                for c in [
                    "NOMBRE_CLIENTE", "REFERENCIA", "EMAIL_CLIENTE",
                    "RESPUESTA", "ASUNTO"
                ]:
                    if c in vista_r.columns:
                        mask |= (
                            vista_r[c].astype(str).str.lower()
                            .str.contains(q, regex=False, na=False)
                        )
                vista_r = vista_r[mask]

            vista_r = vista_r.sort_values(
                "_FECHA", ascending=False, na_position="last"
            )

            st.write(f"### 📥 {len(vista_r)} resultados")

            for idx, fila in vista_r.head(50).iterrows():
                id_respuesta = str(fila.get("ID_RESPUESTA", "")).strip()
                nombre = str(fila.get("NOMBRE_CLIENTE", "Cliente")).strip()
                referencia = str(fila.get("REFERENCIA", "")).strip()
                encargado = str(fila.get("ENCARGADO", "")).strip()
                asunto = str(fila.get("ASUNTO", "")).strip()
                respuesta_cliente = str(fila.get("RESPUESTA", "")).strip()
                comentario_actual = str(fila.get("COMENTARIOS", "")).strip()
                atendida = bool(fila["_ATENDIDA"])
                mas_24h = bool(fila["_MAS_24H"])

                estado_txt = (
                    "✅ Atendida"
                    if atendida
                    else ("🔴 Pendiente +24h" if mas_24h else "🟡 Pendiente")
                )

                titulo = f"{estado_txt} · {nombre}"
                if referencia:
                    titulo += f" · {referencia}"

                with st.expander(titulo, expanded=False):
                    a, b, c = st.columns(3)
                    a.write("**Cliente**")
                    a.write(nombre)
                    b.write("**Referencia**")
                    b.write(referencia or "—")
                    c.write("**Encargado**")
                    c.write(encargado or "—")

                    d, e, f = st.columns(3)
                    d.write("**Fecha respuesta**")
                    d.write(str(fila.get("FECHA_RESPUESTA", "") or "—"))
                    e.write("**Campaña**")
                    e.write(str(fila.get("ID_CAMPAÑA", "") or "—"))
                    f.write("**Tiempo pendiente**")
                    f.write(
                        "Gestionada"
                        if atendida
                        else str(fila.get("_TIEMPO_PENDIENTE", "Sin fecha"))
                    )

                    email_txt = str(fila.get("EMAIL_CLIENTE", "")).strip()
                    if email_txt:
                        st.caption(f"📧 {email_txt}")

                    st.write("**Asunto**")
                    st.write(asunto or "—")
                    st.write("**Respuesta del cliente**")
                    st.info(respuesta_cliente or "Sin texto")

                    comentario_nuevo = st.text_area(
                        "🗒️ Comentario interno",
                        value=comentario_actual,
                        height=100,
                        key=f"comentario_alianzas_{id_respuesta}_{idx}"
                    )

                    if atendida:
                        st.success("✅ Esta respuesta ya está gestionada.")
                        if st.button(
                            "💾 Guardar comentario",
                            key=f"guardar_alianzas_{id_respuesta}_{idx}",
                            use_container_width=True
                        ):
                            try:
                                guardar_comentario(
                                    id_respuesta,
                                    comentario_nuevo
                                )
                                st.rerun()
                            except Exception as e:
                                st.error(f"Error: {e}")
                    else:
                        g1, g2 = st.columns(2)
                        with g1:
                            if st.button(
                                "💾 Guardar comentario",
                                key=f"guardar_alianzas_{id_respuesta}_{idx}",
                                use_container_width=True
                            ):
                                try:
                                    guardar_comentario(
                                        id_respuesta,
                                        comentario_nuevo
                                    )
                                    st.rerun()
                                except Exception as e:
                                    st.error(f"Error: {e}")
                        with g2:
                            if st.button(
                                "✅ Marcar gestionada",
                                key=f"gestionar_alianzas_{id_respuesta}_{idx}",
                                use_container_width=True,
                                type="primary"
                            ):
                                try:
                                    marcar_respuesta_gestionada(
                                        id_respuesta,
                                        comentario_nuevo
                                    )
                                    st.rerun()
                                except Exception as e:
                                    st.error(f"Error: {e}")


elif menu == "📧 Campañas":

    st.markdown(
        '<div class="titulo">📧 Campañas</div>',
        unsafe_allow_html=True
    )
    st.markdown(
        '<div class="subtitulo">Crea, revisa, programa y envía campañas manuales desde un flujo controlado</div>',
        unsafe_allow_html=True
    )

    st.info(
        "🔒 Modo seguro: crear o preparar una campaña NO envía correos. "
        "Los registros preparados quedan en estado BORRADOR."
    )

    tab_nueva, tab_preparar, tab_historial = st.tabs([
        "➕ Nueva campaña",
        "👥 Revisar y preparar",
        "📋 Campañas creadas",
    ])

    with tab_nueva:
        st.subheader("Crear campaña manual")

        tipo_campana = st.selectbox(
            "Tipo / segmento",
            TIPOS_CAMPANA_MANUAL,
            key="tipo_nueva_campana"
        )

        es_personalizada = tipo_campana == "PERSONALIZADA"
        es_prueba = tipo_campana == "PRUEBA"
        ids_plantillas = obtener_ids_plantillas_activas()

        with st.form("form_nueva_campana", clear_on_submit=False):
            c1, c2 = st.columns(2)

            with c1:
                nombre_campana = st.text_input(
                    "Nombre de la campaña",
                    placeholder=(
                        "Ej. Prueba HTML T001"
                        if es_prueba
                        else (
                            "Ej. Seguimiento personalizado - septiembre"
                            if es_personalizada
                            else "Ej. Seguimiento Mora 30 - septiembre"
                        )
                    )
                )

            with c2:
                fecha_campana = st.date_input(
                    "Fecha programada",
                    value=HOY
                )
                hora_campana = st.time_input(
                    "Hora programada",
                    value=AHORA.replace(second=0, microsecond=0).time()
                )

            if es_personalizada or es_prueba:
                if ids_plantillas:
                    _opciones_tpl = opciones_plantillas_visibles(ids_plantillas)
                    _etiqueta_tpl = st.selectbox(
                        "Plantilla",
                        list(_opciones_tpl.keys()),
                        help=(
                            "Elige la plantilla que quieres enviar a los destinatarios de PRUEBAS."
                            if es_prueba
                            else "Elige la plantilla que se usará para esta campaña personalizada."
                        )
                    )
                    plantilla_campana = _opciones_tpl[_etiqueta_tpl]
                else:
                    plantilla_campana = ""
                    st.error("No encontré plantillas activas en PLANTILLAS.")

                if es_prueba:
                    referencias_personalizadas = ""
                    st.info(
                        f"🧪 Esta campaña usará únicamente los {len(pruebas)} registros de la hoja PRUEBAS. "
                        "Podrás revisar nombre, correo y asunto antes de preparar."
                    )
                else:
                    referencias_personalizadas = st.text_area(
                        "Referencias de clientes",
                        placeholder=(
                            "Pega una referencia por línea. También puedes separarlas por coma.\n"
                            "Ejemplo:\n3227405997\n3145427821\n3175113385"
                        ),
                        height=180,
                        help="El sistema buscará nombre y correo en CLIENTES y aplicará las exclusiones antes de preparar."
                    )
            else:
                plantilla_campana = MAPA_PLANTILLAS_MORA.get(tipo_campana, "")
                st.text_input(
                    "Plantilla",
                    value=nombre_plantilla_visible(plantilla_campana),
                    disabled=True,
                    help="La plantilla se asigna automáticamente según la mora."
                )
                referencias_personalizadas = ""

            comentarios_campana = st.text_area(
                "Comentarios",
                placeholder="Opcional",
                height=90
            )

            crear = st.form_submit_button(
                "💾 Crear como BORRADOR",
                type="primary",
                use_container_width=True
            )

        if crear:
            try:
                id_nueva = crear_campana_manual(
                    nombre_campana,
                    tipo_campana,
                    plantilla_campana,
                    fecha_campana,
                    hora_campana,
                    comentarios_campana,
                    referencias_personalizadas
                )
                st.success(
                    f"✅ Campaña {id_nueva} creada como BORRADOR. No se envió ningún correo."
                )
                st.rerun()
            except Exception as e:
                st.error(f"❌ No se pudo crear la campaña: {e}")

    with tab_preparar:
        st.subheader("Revisar y preparar campaña")
        st.caption(
            "Selecciona un borrador para ver exactamente qué clientes entrarían. "
            "Nada se envía en esta etapa."
        )

        if campanas.empty or "ID_CAMPAÑA" not in campanas.columns:
            st.info("Todavía no hay campañas disponibles.")
        else:
            estados_permitidos = {"BORRADOR", "PREPARADA", "PROGRAMADA"}
            estados_serie = (
                campanas["ESTADO"]
                if "ESTADO" in campanas.columns
                else pd.Series("", index=campanas.index)
            )
            disponibles = campanas[
                estados_serie.astype(str).str.strip().str.upper().isin(estados_permitidos)
            ].copy()

            if disponibles.empty:
                st.info("No hay campañas en BORRADOR, PREPARADA o PROGRAMADA para revisar.")
            else:
                opciones = disponibles["ID_CAMPAÑA"].astype(str).tolist()
                id_sel = st.selectbox(
                    "Campaña",
                    opciones,
                    format_func=lambda x: (
                        f"{x} · "
                        f"{str(disponibles.loc[disponibles['ID_CAMPAÑA'].astype(str) == x, 'NOMBRE_CAMPAÑA'].iloc[0])}"
                        if "NOMBRE_CAMPAÑA" in disponibles.columns else x
                    )
                )

                fila_sel = fila_campana_por_id(id_sel)

                if fila_sel is not None:
                    d1, d2, d3, d4 = st.columns(4)
                    d1.metric("Tipo", str(fila_sel.get("FILTRO", "")))
                    d2.metric("Plantilla", str(fila_sel.get("PLANTILLA", "")))
                    d3.metric("Fecha", str(fila_sel.get("FECHA_ENVIO", "")))
                    d4.metric("Estado", str(fila_sel.get("ESTADO", "")))

                    tipo_sel = str(fila_sel.get("FILTRO", "")).strip().upper()

                    try:
                        candidatos, resumen = preparar_clientes_campana(fila_sel)

                        if tipo_sel == "PRUEBA":
                            r1, r2, r3 = st.columns(3)
                            r1.metric("Destinatarios de prueba", len(candidatos))
                            r2.metric("Sin correo", resumen.get("sin_email", 0))
                            r3.metric("Duplicados", resumen.get("duplicados", 0))
                        elif tipo_sel == "PERSONALIZADA":
                            r1, r2, r3, r4, r5, r6 = st.columns(6)
                            r1.metric("Elegibles", len(candidatos))
                            r2.metric("No encontradas", resumen.get("no_encontradas", 0))
                            r3.metric("Excluir_correo", resumen.get("excluidos", 0))
                            r4.metric("366+ días mora", resumen.get("mora_180", 0))
                            r5.metric("Sin correo", resumen.get("sin_email", 0))
                            r6.metric("Duplicados", resumen.get("duplicados", 0))
                        else:
                            r1, r2, r3, r4, r5 = st.columns(5)
                            r1.metric("Elegibles", len(candidatos))
                            r2.metric("Excluir_correo", resumen.get("excluidos", 0))
                            r3.metric("366+ días mora", resumen.get("mora_180", 0))
                            r4.metric("Sin correo", resumen.get("sin_email", 0))
                            r5.metric("Duplicados", resumen.get("duplicados", 0))

                        if candidatos.empty:
                            st.info("No hay destinatarios elegibles con estas reglas.")
                        else:
                            mostrar = [
                                c for c in [
                                    "REFERENCIA", "NOMBRE", "EMAIL", "MORA",
                                    "ENCARGADO", "SALDO", "ASUNTO_PREVIO"
                                ] if c in candidatos.columns
                            ]
                            st.dataframe(
                                candidatos[mostrar].head(500),
                                use_container_width=True,
                                hide_index=True
                            )

                            st.caption(
                                f"Vista previa: {min(len(candidatos), 500)} de {len(candidatos)} destinatarios."
                            )

                            primera_fila = candidatos.iloc[0]
                            asunto_ejemplo = str(primera_fila.get("ASUNTO_PREVIO", "")).strip()
                            cuerpo_ejemplo = str(primera_fila.get("CUERPO_PREVIO", "")).strip()
                            html_ejemplo = _html_final_para_preview(cuerpo_ejemplo)
                            with st.expander("👁️ Ver plantilla que se usará · ejemplo del primer correo", expanded=False):
                                st.caption(f"Asunto: {asunto_ejemplo or 'Sin asunto'}")
                                st.caption("Ejemplo construido con el primer destinatario elegible: " + str(primera_fila.get("NOMBRE", "")).strip() + " · " + str(primera_fila.get("REFERENCIA", "")).strip())
                                components.html(html_ejemplo, height=760, scrolling=True)

                            estado_actual = str(fila_sel.get("ESTADO", "")).strip().upper()

                            if estado_actual in {"PREPARADA", "PROGRAMADA"}:
                                if estado_actual == "PREPARADA":
                                    st.success(
                                        "✅ Esta campaña ya fue preparada. Los correos siguen en BORRADOR."
                                    )
                                    st.markdown("### 🗓️ Programar envío")
                                    fecha_programada = str(fila_sel.get("FECHA_ENVIO", "")).strip() or "Sin fecha"
                                    hora_programada = str(fila_sel.get("HORA_ENVIO", "")).strip() or "Sin hora"
                                    p1, p2, p3 = st.columns(3)
                                    p1.metric("Destinatarios", len(candidatos))
                                    p2.metric("Fecha programada", fecha_programada)
                                    p3.metric("Hora programada", hora_programada)
                                    st.warning(
                                        "🔒 Programar ahora SOLO cambia la campaña a PROGRAMADA. "
                                        "Los correos permanecen en BORRADOR y NO se enviarán."
                                    )
                                    confirmar_programacion = st.checkbox(
                                        "Confirmo fecha, hora, plantilla y destinatarios.",
                                        key=f"confirmar_programacion_{id_sel}"
                                    )
                                    col_prog, col_cancel = st.columns(2)
                                    with col_prog:
                                        if st.button(
                                            "🗓️ Programar campaña (sin enviar)",
                                            type="primary",
                                            use_container_width=True,
                                            disabled=not confirmar_programacion,
                                            key=f"programar_{id_sel}"
                                        ):
                                            try:
                                                cantidad = programar_campana_segura(id_sel)
                                                st.success(
                                                    f"✅ Campaña PROGRAMADA con {cantidad} correos. "
                                                    "Todos continúan en BORRADOR; no se envió nada."
                                                )
                                                st.rerun()
                                            except Exception as e:
                                                st.error(f"❌ No se pudo programar: {e}")
                                    with col_cancel:
                                        if st.button(
                                            "↩️ Cancelar preparación",
                                            use_container_width=True,
                                            key=f"cancelar_preparacion_{id_sel}"
                                        ):
                                            try:
                                                eliminadas = cancelar_preparacion_campana(id_sel)
                                                st.success(
                                                    f"↩️ Campaña devuelta a BORRADOR. "
                                                    f"Se retiraron {eliminadas} borradores de COLA_ENVIO."
                                                )
                                                st.rerun()
                                            except Exception as e:
                                                st.error(f"❌ No se pudo cancelar: {e}")
                                else:
                                    st.success(
                                        "🗓️ Campaña PROGRAMADA. Por seguridad, sus correos continúan en BORRADOR y NO se enviarán."
                                    )
                                    fecha_programada = str(fila_sel.get("FECHA_ENVIO", "")).strip() or "Sin fecha"
                                    hora_programada = str(fila_sel.get("HORA_ENVIO", "")).strip() or "Sin hora"
                                    p1, p2, p3 = st.columns(3)
                                    p1.metric("Destinatarios", len(candidatos))
                                    p2.metric("Fecha", fecha_programada)
                                    p3.metric("Hora", hora_programada)
                                    confirmar_cancelacion = st.checkbox(
                                        "Confirmo que quiero cancelar esta programación y volver a BORRADOR.",
                                        key=f"confirmar_cancelacion_{id_sel}"
                                    )
                                    if st.button(
                                        "↩️ Cancelar programación y volver a BORRADOR",
                                        use_container_width=True,
                                        disabled=not confirmar_cancelacion,
                                        key=f"cancelar_programacion_{id_sel}"
                                    ):
                                        try:
                                            eliminadas = cancelar_preparacion_campana(id_sel)
                                            st.success(
                                                f"↩️ Programación cancelada. Se retiraron {eliminadas} "
                                                "borradores de COLA_ENVIO."
                                            )
                                            st.rerun()
                                        except Exception as e:
                                            st.error(f"❌ No se pudo cancelar: {e}")
                            else:
                                confirmar = st.checkbox(
                                    "Confirmo que revisé los destinatarios. Preparar en COLA_ENVIO como BORRADOR.",
                                    key=f"confirmar_{id_sel}"
                                )

                                if st.button(
                                    "📥 Preparar campaña",
                                    type="primary",
                                    use_container_width=True,
                                    disabled=not confirmar,
                                    key=f"preparar_{id_sel}"
                                ):
                                    try:
                                        agregados, omitidos = preparar_campana_en_cola(
                                            id_sel,
                                            candidatos
                                        )
                                        st.success(
                                            f"✅ Preparada: {agregados} destinatarios en BORRADOR. "
                                            f"Omitidos por duplicado: {omitidos}. No se envió ningún correo."
                                        )
                                        st.rerun()
                                    except Exception as e:
                                        st.error(f"❌ No se pudo preparar: {e}")

                    except Exception as e:
                        st.error(f"❌ No pude construir los destinatarios: {e}")

    with tab_historial:
        st.subheader("Panel de campañas")
        st.caption(
            "Consulta el estado operativo de cada campaña y sus destinatarios. "
            "Desde el detalle puedes eliminar campañas de prueba o enviar manualmente una campaña PROGRAMADA."
        )

        if campanas.empty:
            st.info("No hay campañas registradas.")
        else:
            vista_camp = campanas.copy()

            # Normalizar columnas mínimas sin modificar Google Sheets.
            for col in [
                "ID_CAMPAÑA", "NOMBRE_CAMPAÑA", "PLANTILLA", "FILTRO",
                "FECHA_ENVIO", "HORA_ENVIO", "ESTADO", "TOTAL_CLIENTES",
                "ENVIADOS", "PENDIENTES", "ERRORES", "FECHA_CREACIÓN"
            ]:
                if col not in vista_camp.columns:
                    vista_camp[col] = ""

            # Conteos reales desde COLA_ENVIO. Así el panel no depende de que
            # los contadores históricos de CAMPAÑAS estén actualizados.
            conteos_cola = {}
            if not cola.empty and "ID_CAMPAÑA" in cola.columns:
                cola_panel = cola.copy()
                if "ESTADO" not in cola_panel.columns:
                    cola_panel["ESTADO"] = ""
                cola_panel["_ID_CAMP"] = cola_panel["ID_CAMPAÑA"].astype(str).str.strip()
                cola_panel["_ESTADO"] = cola_panel["ESTADO"].astype(str).str.strip().str.upper()

                for camp_id, grupo in cola_panel.groupby("_ID_CAMP"):
                    estados = grupo["_ESTADO"]
                    enviados = int(estados.eq("ENVIADO").sum())
                    errores = int(estados.eq("ERROR").sum())
                    borradores = int(estados.eq("BORRADOR").sum())
                    pendientes = int(estados.isin(["PENDIENTE", "PROGRAMADO", "PROGRAMADA"]).sum())
                    conteos_cola[camp_id] = {
                        "DESTINATARIOS": len(grupo),
                        "ENVIADOS_REAL": enviados,
                        "PENDIENTES_REAL": pendientes,
                        "BORRADORES_REAL": borradores,
                        "ERRORES_REAL": errores,
                    }

            def _conteo_camp(row, campo, fallback=0):
                camp_id = str(row.get("ID_CAMPAÑA", "")).strip()
                if camp_id in conteos_cola:
                    return conteos_cola[camp_id].get(campo, fallback)
                try:
                    valor = row.get("TOTAL_CLIENTES", fallback)
                    if valor in (None, ""):
                        return fallback
                    return int(float(str(valor).replace(",", "")))
                except Exception:
                    return fallback

            vista_camp["DESTINATARIOS"] = vista_camp.apply(
                lambda r: _conteo_camp(r, "DESTINATARIOS", 0), axis=1
            )
            vista_camp["ENVIADOS_PANEL"] = vista_camp.apply(
                lambda r: conteos_cola.get(str(r.get("ID_CAMPAÑA", "")).strip(), {}).get(
                    "ENVIADOS_REAL", 0
                ), axis=1
            )
            vista_camp["PENDIENTES_PANEL"] = vista_camp.apply(
                lambda r: conteos_cola.get(str(r.get("ID_CAMPAÑA", "")).strip(), {}).get(
                    "PENDIENTES_REAL", 0
                ), axis=1
            )
            vista_camp["BORRADORES_PANEL"] = vista_camp.apply(
                lambda r: conteos_cola.get(str(r.get("ID_CAMPAÑA", "")).strip(), {}).get(
                    "BORRADORES_REAL", 0
                ), axis=1
            )
            vista_camp["ERRORES_PANEL"] = vista_camp.apply(
                lambda r: conteos_cola.get(str(r.get("ID_CAMPAÑA", "")).strip(), {}).get(
                    "ERRORES_REAL", 0
                ), axis=1
            )

            if "FECHA_CREACIÓN" in vista_camp.columns:
                vista_camp["_ORDEN"] = pd.to_datetime(
                    vista_camp["FECHA_CREACIÓN"], errors="coerce", dayfirst=True
                )
                vista_camp = vista_camp.sort_values(
                    "_ORDEN", ascending=False, na_position="last"
                )

            estados_panel = vista_camp["ESTADO"].astype(str).str.strip().str.upper()
            m1, m2, m3, m4 = st.columns(4)
            m1.metric("Campañas", len(vista_camp))
            m2.metric("Borrador", int(estados_panel.eq("BORRADOR").sum()))
            m3.metric(
                "Preparadas / programadas",
                int(estados_panel.isin(["PREPARADA", "PROGRAMADA"]).sum())
            )
            m4.metric(
                "Finalizadas",
                int(estados_panel.isin(["FINALIZADA", "FINALIZADA CON ERRORES"]).sum())
            )

            filtro_estado = st.multiselect(
                "Filtrar por estado",
                sorted([x for x in estados_panel.unique().tolist() if x]),
                default=[],
                key="filtro_estado_panel_campanas"
            )
            vista_filtrada = vista_camp.copy()
            if filtro_estado:
                vista_filtrada = vista_filtrada[
                    vista_filtrada["ESTADO"].astype(str).str.strip().str.upper().isin(filtro_estado)
                ].copy()

            tabla_panel = pd.DataFrame({
                "CAMPAÑA": vista_filtrada["NOMBRE_CAMPAÑA"].astype(str),
                "TIPO": vista_filtrada["FILTRO"].astype(str),
                "PLANTILLA": vista_filtrada["PLANTILLA"].astype(str),
                "ESTADO": vista_filtrada["ESTADO"].astype(str),
                "DESTINATARIOS": vista_filtrada["DESTINATARIOS"],
                "BORRADORES": vista_filtrada["BORRADORES_PANEL"],
                "ENVIADOS": vista_filtrada["ENVIADOS_PANEL"],
                "PENDIENTES": vista_filtrada["PENDIENTES_PANEL"],
                "ERRORES": vista_filtrada["ERRORES_PANEL"],
                "FECHA": vista_filtrada["FECHA_ENVIO"].astype(str),
                "HORA": vista_filtrada["HORA_ENVIO"].astype(str),
            })

            st.dataframe(
                tabla_panel,
                use_container_width=True,
                hide_index=True
            )

            st.markdown("### 🔎 Detalle de campaña")
            # CAMPAÑAS es la única fuente de opciones del selector.
            # Si el usuario borró una campaña directamente en Sheets,
            # quitamos cualquier selección vieja guardada por Streamlit.
            ids_detalle = [
                str(x).strip()
                for x in vista_camp["ID_CAMPAÑA"].astype(str).tolist()
                if str(x).strip()
            ]
            clave_detalle = "detalle_panel_campanas"
            if (
                clave_detalle in st.session_state
                and str(st.session_state.get(clave_detalle, "")).strip() not in ids_detalle
            ):
                del st.session_state[clave_detalle]

            if ids_detalle:
                id_detalle = st.selectbox(
                    "Selecciona una campaña",
                    ids_detalle,
                    format_func=lambda x: (
                        f"{x} · "
                        f"{str(vista_camp.loc[vista_camp['ID_CAMPAÑA'].astype(str) == x, 'NOMBRE_CAMPAÑA'].iloc[0])}"
                    ),
                    key="detalle_panel_campanas"
                )

                detalle = vista_camp[
                    vista_camp["ID_CAMPAÑA"].astype(str) == str(id_detalle)
                ].iloc[0]
                estado_detalle = str(detalle.get("ESTADO", "")).strip().upper()

                d1, d2, d3, d4 = st.columns(4)
                d1.metric("Estado", estado_detalle or "—")
                d2.metric("Destinatarios", int(detalle.get("DESTINATARIOS", 0) or 0))
                d3.metric("Enviados", int(detalle.get("ENVIADOS_PANEL", 0) or 0))
                d4.metric("Errores", int(detalle.get("ERRORES_PANEL", 0) or 0))

                st.write(
                    f"**Tipo:** {detalle.get('FILTRO', '')}  |  "
                    f"**Plantilla:** {detalle.get('PLANTILLA', '')}  |  "
                    f"**Programación:** {detalle.get('FECHA_ENVIO', '')} {detalle.get('HORA_ENVIO', '')}"
                )

                if not cola.empty and "ID_CAMPAÑA" in cola.columns:
                    detalle_cola = cola[
                        cola["ID_CAMPAÑA"].astype(str).str.strip() == str(id_detalle).strip()
                    ].copy()
                else:
                    detalle_cola = pd.DataFrame()

                if detalle_cola.empty:
                    st.info(
                        "Esta campaña todavía no tiene registros en COLA_ENVIO. "
                        "Si está en BORRADOR, puedes prepararla desde la pestaña Revisar y preparar."
                    )
                else:
                    columnas_detalle = [
                        c for c in [
                            "REFERENCIA", "NOMBRE", "EMAIL", "PLANTILLA",
                            "ESTADO", "FECHA_PROG", "FECHA_ENVIO", "INTENTOS", "ERROR"
                        ] if c in detalle_cola.columns
                    ]
                    st.dataframe(
                        detalle_cola[columnas_detalle],
                        use_container_width=True,
                        hide_index=True
                    )

                if estado_detalle == "BORRADOR":
                    st.info("➡️ Acción disponible: revisar destinatarios y preparar la campaña.")
                elif estado_detalle == "PREPARADA":
                    st.info("➡️ Acción disponible: programar o cancelar la preparación.")
                elif estado_detalle == "PROGRAMADA":
                    st.success(
                        "🗓️ Campaña PROGRAMADA y lista. Puedes enviarla manualmente desde este panel."
                    )

                    cred_panel = credenciales_gmail_sesion()
                    if cred_panel is None:
                        st.warning(
                            "Gmail no está conectado en esta sesión. Ve a ⚙️ Configuración, "
                            "conecta Google y vuelve a Campañas."
                        )
                    else:
                        total_borradores = int(detalle.get("BORRADORES_PANEL", 0) or 0)
                        st.warning(
                            f"📨 ENVIAR AHORA enviará {total_borradores} correo(s) reales "
                            "de esta campaña, aunque la hora programada todavía no haya llegado."
                        )
                        confirmar_envio = st.checkbox(
                            f"Confirmo el envío real de la campaña {id_detalle}",
                            key=f"confirmar_envio_real_{id_detalle}"
                        )
                        if st.button(
                            "📨 ENVIAR AHORA",
                            type="primary",
                            use_container_width=True,
                            disabled=not confirmar_envio,
                            key=f"enviar_ahora_{id_detalle}"
                        ):
                            try:
                                with st.spinner("Enviando campaña..."):
                                    resultado = enviar_campana_ahora_gmail(
                                        id_detalle,
                                        cred_panel
                                    )
                                st.success(
                                    f"✅ Campaña procesada: {resultado['enviados']} enviados, "
                                    f"{resultado['errores']} errores."
                                )
                                if resultado["detalle"]:
                                    st.dataframe(
                                        pd.DataFrame(resultado["detalle"]),
                                        use_container_width=True,
                                        hide_index=True
                                    )
                                st.rerun()
                            except Exception as e:
                                st.error(f"❌ No se pudo enviar la campaña: {e}")

                elif estado_detalle in {"FINALIZADA", "FINALIZADA CON ERRORES"}:
                    st.success("✅ Campaña cerrada.")

                # Limpieza segura de campañas de prueba.
                if estado_detalle in {"BORRADOR", "PREPARADA", "PROGRAMADA"}:
                    st.markdown("---")
                    st.markdown("#### 🗑️ Eliminar campaña de prueba")
                    st.caption(
                        "Elimina la campaña y sus filas BORRADOR de COLA_ENVIO. "
                        "Por seguridad se bloquea si existe cualquier correo ya procesado."
                    )
                    confirmar_borrado = st.checkbox(
                        f"Confirmo que quiero eliminar definitivamente {id_detalle}",
                        key=f"confirmar_borrado_camp_{id_detalle}"
                    )
                    if st.button(
                        "🗑️ Eliminar campaña",
                        use_container_width=True,
                        disabled=not confirmar_borrado,
                        key=f"borrar_camp_{id_detalle}"
                    ):
                        try:
                            retiradas = borrar_campana_segura(id_detalle)
                            st.success(
                                f"🗑️ Campaña eliminada. Se retiraron {retiradas} "
                                "fila(s) de COLA_ENVIO."
                            )
                            st.rerun()
                        except Exception as e:
                            st.error(f"❌ No se pudo eliminar: {e}")


# ============================================================
# PENDIENTES
# ============================================================

elif menu == "⚠️ Pendientes":

    st.markdown('<div class="titulo">⚠️ Centro de pendientes</div>', unsafe_allow_html=True)
    st.markdown(
        '<div class="subtitulo">Prioriza respuestas de clientes que todavía no han sido gestionadas</div>',
        unsafe_allow_html=True
    )

    pendientes_resp = respuestas[~respuestas["_ATENDIDA"]].copy()
    pendientes_resp = pendientes_resp.sort_values("_FECHA", ascending=True, na_position="last")

    p1, p2, p3, p4 = st.columns(4)
    p1.metric("🟡 Sin gestionar", len(pendientes_resp))
    p2.metric("🔴 +24 horas", pendientes_24)
    p3.metric("🟢 Menos de 24h", max(0, len(pendientes_resp) - pendientes_24))
    p4.metric("🏦 PaB pendientes", total_recordatorios_pendientes)

    st.markdown("---")

    if pendientes_resp.empty:
        st.success("✅ No hay respuestas pendientes de gestión.")
    else:
        f1, f2 = st.columns([1, 1])
        with f1:
            prioridad = st.selectbox(
                "Prioridad",
                ["Todas", "Solo +24h", "Menos de 24h"],
                key="prioridad_pendientes"
            )
        with f2:
            encargados_p = []
            if "ENCARGADO" in pendientes_resp.columns:
                encargados_p = sorted([
                    str(x).strip() for x in pendientes_resp["ENCARGADO"].unique()
                    if str(x).strip()
                ])
            encargado_p = st.selectbox(
                "Encargado", ["Todos"] + encargados_p, key="encargado_pendientes"
            )

        vista_p = pendientes_resp.copy()
        if prioridad == "Solo +24h":
            vista_p = vista_p[vista_p["_MAS_24H"]]
        elif prioridad == "Menos de 24h":
            vista_p = vista_p[~vista_p["_MAS_24H"]]
        if encargado_p != "Todos" and "ENCARGADO" in vista_p.columns:
            vista_p = vista_p[vista_p["ENCARGADO"].astype(str).str.strip() == encargado_p]

        columnas_p = [c for c in [
            "FECHA_RESPUESTA", "REFERENCIA", "NOMBRE_CLIENTE", "EMAIL_CLIENTE",
            "ID_CAMPAÑA", "ASUNTO", "ENCARGADO", "_TIEMPO_PENDIENTE"
        ] if c in vista_p.columns]
        tabla_p = vista_p[columnas_p].copy()
        tabla_p = tabla_p.rename(columns={"_TIEMPO_PENDIENTE": "TIEMPO PENDIENTE"})
        st.dataframe(tabla_p.head(500), use_container_width=True, hide_index=True)
        st.caption(f"Mostrando {min(len(vista_p), 500)} de {len(vista_p)} respuestas pendientes.")

        st.markdown("---")
        st.subheader("🛠️ Gestionar pendiente")

        opciones_p = vista_p.index.tolist()
        if opciones_p:
            idx_p = st.selectbox(
                "Selecciona una respuesta",
                opciones_p,
                format_func=lambda i: (
                    f"{'🔴' if bool(vista_p.loc[i, '_MAS_24H']) else '🟡'} "
                    f"{str(vista_p.loc[i].get('NOMBRE_CLIENTE', 'Cliente'))} · "
                    f"{str(vista_p.loc[i].get('REFERENCIA', ''))} · "
                    f"{str(vista_p.loc[i].get('_TIEMPO_PENDIENTE', ''))}"
                ),
                key="detalle_pendiente"
            )
            fp = vista_p.loc[idx_p]
            idp = str(fp.get("ID_RESPUESTA", "")).strip()

            q1, q2, q3, q4 = st.columns(4)
            q1.metric("Cliente", str(fp.get("NOMBRE_CLIENTE", "")) or "—")
            q2.metric("Referencia", str(fp.get("REFERENCIA", "")) or "—")
            q3.metric("Encargado", str(fp.get("ENCARGADO", "")) or "—")
            q4.metric("Pendiente", str(fp.get("_TIEMPO_PENDIENTE", "")) or "—")

            st.write("**Asunto**")
            st.write(str(fp.get("ASUNTO", "")) or "—")
            st.write("**Respuesta del cliente**")
            st.info(str(fp.get("RESPUESTA", "")) or "Sin texto")

            comentario_p = st.text_area(
                "🗒️ Comentario interno",
                value=str(fp.get("COMENTARIOS", "")).strip(),
                height=100,
                key=f"comentario_pendiente_{idp}_{idx_p}"
            )
            c1, c2 = st.columns(2)
            with c1:
                if st.button("💾 Guardar comentario", key=f"guardar_p_{idp}_{idx_p}", use_container_width=True):
                    try:
                        guardar_comentario(idp, comentario_p)
                        st.success("Comentario guardado.")
                        st.rerun()
                    except Exception as e:
                        st.error(f"Error: {e}")
            with c2:
                if st.button("✅ Marcar gestionada", key=f"gestionar_p_{idp}_{idx_p}", use_container_width=True, type="primary"):
                    try:
                        marcar_respuesta_gestionada(idp, comentario_p)
                        st.success("Respuesta marcada como gestionada.")
                        st.rerun()
                    except Exception as e:
                        st.error(f"Error: {e}")


# ============================================================
# PLANTILLAS
# ============================================================

elif menu == "📝 Plantillas":

    # Panel integrado, sin activar envio de correos.
    from plantillas_mora1_ui import render_plantillas_mora1
    with st.expander("✉️ Plantillas Mora 1 — MORA101 a MORA105", expanded=True):
        render_plantillas_mora1()


    with st.expander("🧪 Prueba controlada de correo Mora 1", expanded=False):
        st.warning("Este botón envía una única prueba al correo indicado. NO envía a clientes de Cartera Dioben.")
        codigos_mora_prueba = ["T001", "MORA101", "MORA102", "MORA103", "MORA104", "MORA105"]
        codigo_mora_prueba = st.selectbox("Plantilla para probar", codigos_mora_prueba, key="mora1_codigo_prueba")
        destinatario_mora_prueba = st.text_input("Correo de prueba (no cliente)", key="mora1_email_prueba")
        confirmar_mora_prueba = st.checkbox("Confirmo que este correo es de prueba y autorizo un único envío", key="mora1_confirmar_prueba")
        if st.button("Enviar prueba de Mora 1", key="mora1_boton_prueba", disabled=not confirmar_mora_prueba):
            import html as html_seguro
            from email.utils import parseaddr as parseaddr_seguro
            correo_limpio = parseaddr_seguro(destinatario_mora_prueba)[1].strip()
            if not correo_limpio or "@" not in correo_limpio or "\\n" in destinatario_mora_prueba:
                st.error("Escribe una dirección de correo válida para la prueba.")
            else:
                datos_plantilla = obtener_plantilla_generica(codigo_mora_prueba)
                credenciales_prueba = credenciales_gmail_sesion()
                if datos_plantilla is None:
                    st.error("No se encontró la plantilla seleccionada en PLANTILLAS.")
                elif not credenciales_prueba:
                    st.error("Conecta tu cuenta de Gmail dentro de Masivos Correos antes de enviar.")
                else:
                    asunto_prueba = str(datos_plantilla.get("ASUNTO", "") or "")
                    cuerpo_prueba = str(datos_plantilla.get("CUERPO", "") or "")
                    ejemplo_prueba = {"NOMBRE": "Cliente de prueba", "REFERENCIA": "REF-PRUEBA-001"}
                    asunto_prueba = reemplazar_variables_genericas(asunto_prueba, ejemplo_prueba)
                    cuerpo_prueba = reemplazar_variables_genericas(cuerpo_prueba, ejemplo_prueba)
                    if not cuerpo_prueba.strip() or not asunto_prueba.strip():
                        st.error("La plantilla no tiene asunto o contenido.")
                    else:
                        if not re.search(r"<\s*(?:!doctype|html|body|table|div|p)\b", cuerpo_prueba, flags=re.I):
                            cuerpo_prueba = envolver_html_bravo(cuerpo_prueba)
                        try:
                            resultado_prueba = enviar_mensaje_gmail(
                                credenciales_prueba, correo_limpio,
                                "[PRUEBA MORA 1] " + asunto_prueba, cuerpo_prueba,
                            )
                            st.success("Prueba enviada al correo indicado. Revisa también las imágenes y el logo BRAVO.")
                            st.caption("Gmail ID: " + str(resultado_prueba.get("id", "")))
                        except Exception as error_envio:
                            st.error(f"No se pudo enviar la prueba: {type(error_envio).__name__}: {error_envio}")

    st.title("📝 Plantillas")
    st.caption("Consulta la base de plantillas y valida visualmente el resultado que recibirá el cliente.")
    st.dataframe(plantillas, use_container_width=True, hide_index=True)

    if plantillas.empty or "ID_PLANTILLA" not in plantillas.columns:
        st.info("No hay plantillas disponibles para previsualizar.")
    else:
        ids_plantilla = [str(x).strip() for x in plantillas["ID_PLANTILLA"].tolist() if str(x).strip()]
        ids_plantilla.extend([ALIANZAS_TEMPLATE_ID, ALIANZAS_DE_TEMPLATE_ID, PREVENCION_TEMPLATE_ID, "ALDIA003", "ALDIA000", "DESCINC001", "ALTPAGO001"])
        ids_plantilla = list(dict.fromkeys(ids_plantilla))
        st.divider()
        st.subheader("👁️ Vista previa de plantilla")
        _opciones_preview = opciones_plantillas_visibles(ids_plantilla)
        _etiqueta_preview = st.selectbox("Plantilla", list(_opciones_preview.keys()), key="plantilla_preview_id")
        id_preview = _opciones_preview[_etiqueta_preview]
        fila_preview = obtener_plantilla_generica(id_preview)
        if fila_preview is not None:
            id_upper = str(id_preview).strip().upper()
            if id_upper == ALIANZAS_TEMPLATE_ID:
                fila_preview = plantilla_alianzas_virtual()
                ejemplo={"NOMBRE":"Cliente de ejemplo","REFERENCIA":"PRUEBA-001","EMAIL":"cliente@ejemplo.com","BANCO":"Banco de ejemplo","ENCARGADO":"Alianzas"}
                asunto_preview=reemplazar_variables_genericas(fila_preview.get("ASUNTO",""),ejemplo)
                html_preview=html_alianzas_bravo(ejemplo["NOMBRE"],ejemplo["BANCO"])
            elif id_upper == ALIANZAS_DE_TEMPLATE_ID:
                fila_preview = plantilla_alianzas_de_virtual()
                ejemplo = {"NOMBRE":"Cliente de ejemplo","REFERENCIA":"PRUEBA-DE-001","EMAIL":"cliente@ejemplo.com","BANCO":"Banco de ejemplo","DE_TRADICIONAL":"1600000","ENCARGADO":"Alianzas"}
                asunto_preview = reemplazar_variables_genericas(fila_preview.get("ASUNTO",""),ejemplo)
                html_preview = html_deposito_extra(ejemplo["NOMBRE"],ejemplo["BANCO"],ejemplo["DE_TRADICIONAL"],BRAVO_LOGO_URL,ALIANZAS_WHATSAPP)
            elif id_upper == PREVENCION_TEMPLATE_ID:
                fila_preview = plantilla_prevencion_virtual()
                ejemplo = {"NOMBRE":"Cliente de ejemplo","REFERENCIA":"3176743342","EMAIL":"cliente@ejemplo.com","FECHA_PROXIMO_PAGO":"31/10/2026","ENCARGADO":"Equipo Bravo"}
                asunto_preview = reemplazar_variables_genericas(fila_preview.get("ASUNTO", ""), ejemplo)
                html_preview = html_prevencion_bravo(ejemplo["NOMBRE"], ejemplo["FECHA_PROXIMO_PAGO"])
            elif id_upper in {"ALDIA000", "ALDIA003"}:
                dias_preview = 0 if id_upper == "ALDIA000" else 3
                fila_preview = plantilla_al_dia_virtual(id_upper)
                asunto_preview = str(fila_preview.get("ASUNTO", "")).strip()
                html_preview = html_al_dia_bravo(
                    "Dioben Jesus Araujo Hernandez",
                    "25/09/2026",
                    dias_preview
                )
            elif id_upper in {"DESCINC001", "ALTPAGO001"}:
                fila_preview = plantilla_beneficio_virtual(id_upper)
                asunto_preview = str(fila_preview.get("ASUNTO", "")).strip()
                html_preview = html_beneficio_bravo("Cliente de ejemplo", id_upper)
            elif id_upper in {"PAB000", "PAB003"}:
                dias_preview = 0 if id_upper == "PAB000" else 3
                datos_demo = {"NOMBRE":"Dioben Jesus Araujo Hernandez","REFERENCIA":"PRUEBA-001","FECHA_PAB":"18/09/2026","VALOR_PAB":1000000}
                asunto_preview = reemplazar_variables_pab(fila_preview.get("ASUNTO", ""), datos_demo, "Pago programado para hoy" if dias_preview == 0 else "Recordatorio 3 días antes")
                html_preview = html_pab_bravo("Dioben Jesus Araujo Hernandez", "18/09/2026", 1000000, dias_preview)
            elif id_upper in {"T001", "T030", "T060", "T090"}:
                mora_demo = {
                    "T001": "1 día en mora",
                    "T030": "30 días en mora",
                    "T060": "60 días en mora",
                    "T090": "90 días en mora",
                }.get(id_upper, "Mora")
                ejemplo = {
                    "NOMBRE": "Dioben Jesus Araujo Hernandez",
                    "REFERENCIA": "PRUEBA-001",
                    "EMAIL": "cliente@ejemplo.com",
                    "MORA": mora_demo,
                    "ENCARGADO": "Equipo Bravo",
                    "SALDO": 1000000,
                }
                asunto_preview = reemplazar_variables_genericas(
                    fila_preview.get("ASUNTO", ""), ejemplo
                )
                html_preview = construir_html_campana(
                    id_plantilla=id_upper,
                    fila=ejemplo,
                    cuerpo_base=fila_preview.get("CUERPO", "")
                )
            else:
                ejemplo = {"NOMBRE":"Cliente de ejemplo","REFERENCIA":"PRUEBA-001","EMAIL":"cliente@ejemplo.com","MORA":"Mora 30","ENCARGADO":"Equipo Bravo","SALDO":1000000}
                asunto_preview = reemplazar_variables_genericas(fila_preview.get("ASUNTO", ""), ejemplo)
                cuerpo_preview = reemplazar_variables_genericas(fila_preview.get("CUERPO", ""), ejemplo)
                html_preview = _html_final_para_preview(cuerpo_preview)
            st.caption(f"Asunto de ejemplo: {asunto_preview or 'Sin asunto'}")
            components.html(html_preview, height=980, scrolling=True)


# ============================================================
# HISTORIAL
# ============================================================

elif menu == "🕘 Historial":

    st.title(
        "🕘 Historial"
    )

    st.dataframe(
        cola,
        use_container_width=True,
        hide_index=True
    )


# ============================================================
# CONFIGURACIÓN
# ============================================================

elif menu == "⚙️ Configuración":

    st.info(
        "Remitente configurado: estructurados@gobravo.com.co. "
        "WhatsApp exclusivo de Alianzas: +57 601 743 8029. "
        "Las respuestas deben seguir entrando al buzón de Estructurados para conservar la asignación por ENCARGADO. "
        "Las respuestas de campañas Alianzas deben copiarse a alianzasco@gobravo.com.co desde el recolector de respuestas."
    )

    st.title(
        "⚙️ Configuración"
    )

    st.success(
        "✅ Google Sheets conectado"
    )

    st.write(
        "**Respuestas:** escritura habilitada"
    )

    st.write(
        "**Pagos a Banco:** vista previa + agregar a COLA_ENVIO"
    )

    st.write(
        "**Datos PaB:** completa NOMBRE y EMAIL desde "
        "Info_Clientes_V2 cuando estén vacíos"
    )

    st.write(
        "**Zona horaria:** America/Bogota"
    )

    st.divider()
    st.subheader("📨 Google Cloud / Gmail")
    cfg_oauth = obtener_config_oauth()
    diagnostico_oauth = st.session_state.get("oauth_diagnostico", "")
    if diagnostico_oauth:
        if diagnostico_oauth.startswith("OK"):
            st.success(diagnostico_oauth)
        else:
            st.error("🔎 Diagnóstico OAuth: " + diagnostico_oauth)

    cred_gmail = credenciales_gmail_sesion()

    if not cfg_oauth:
        st.error("No encontré la configuración [google_oauth] en Streamlit Secrets.")
    elif cred_gmail is None:
        st.warning("Gmail todavía no está conectado en esta sesión.")
        try:
            flujo = crear_flujo_oauth()
            url_auth, state = flujo.authorization_url(
                access_type="offline",
                include_granted_scopes="true",
                prompt="consent"
            )
            st.session_state["google_oauth_state"] = state
            st.link_button("🔐 Conectar con Google", url_auth, type="primary")
            st.caption(f"Redirect configurado: {cfg_oauth['redirect_uri']}")
        except Exception as e:
            st.error(f"No pude preparar OAuth: {e}")
    else:
        email_oauth = st.session_state.get("google_oauth_email", "")
        st.success(
            "✅ Gmail conectado" + (f" como {email_oauth}" if email_oauth else "")
        )
        st.info(
            "La conexión permite enviar correos y leer Gmail para sincronizar respuestas. "
            "La lectura se usa únicamente para registrar respuestas relacionadas con COLA_ENVIO."
        )
        try:
            build("gmail", "v1", credentials=cred_gmail, cache_discovery=False)
            st.success("✅ Gmail API lista para enviar y sincronizar respuestas")
        except Exception as e:
            st.error(f"No pude inicializar Gmail API: {e}")

        st.markdown("#### ⏰ Automatización GitHub (8:00 a. m.)")
        datos_oauth_gh = st.session_state.get("google_oauth_credentials", {})
        refresh_gh = str(datos_oauth_gh.get("refresh_token", "") or "").strip()
        if refresh_gh:
            with st.expander("🔐 Preparar Gmail para GitHub Actions"):
                st.warning(
                    "Este valor es una credencial sensible. Cópialo únicamente a "
                    "GitHub → Settings → Secrets and variables → Actions."
                )
                st.code(refresh_gh, language=None)
                st.caption(
                    "Créalo con el nombre exacto GMAIL_REFRESH_TOKEN. "
                    "No lo pegues en el código ni lo compartas por chat."
                )
        else:
            st.warning(
                "La sesión Gmail no contiene refresh_token. Desconecta Google y vuelve "
                "a conectarlo para generar uno con acceso offline."
            )

        st.markdown("#### 🚀 Motor de envío")
        st.caption(
            "Solo procesa campañas PROGRAMADA cuya fecha/hora ya llegó. "
            "Las campañas BORRADOR o PREPARADA nunca se envían."
        )

        col_test, col_motor = st.columns(2)

        with col_test:
            st.markdown("**Prueba aislada**")
            email_prueba = st.text_input(
                "Correo de prueba",
                value=email_oauth,
                key="gmail_email_prueba"
            )
            if st.button("📨 Enviar correo de prueba", key="gmail_enviar_prueba"):
                try:
                    r = enviar_mensaje_gmail(
                        cred_gmail,
                        email_prueba,
                        "Prueba Masivos Bravo",
                        "<p>Hola,</p><p>Este es un correo de prueba enviado desde <b>Masivos Bravo</b> mediante Gmail API.</p><p>Bravo S.A.S.</p>",
                    )
                    st.success(f"✅ Prueba enviada. Gmail ID: {r.get('id', '')}")
                except Exception as e:
                    st.error(f"No pude enviar la prueba: {e}")

        with col_motor:
            st.markdown("**Campañas vencidas**")
            st.warning(
                "Este botón SÍ envía correos reales de campañas PROGRAMADA "
                "cuya FECHA_PROG ya haya llegado."
            )
            confirmar_motor = st.checkbox(
                "Confirmo que deseo procesar los envíos vencidos",
                key="confirmar_motor_gmail"
            )
            if st.button(
                "🚀 Procesar campañas programadas",
                type="primary",
                disabled=not confirmar_motor,
                key="procesar_motor_gmail"
            ):
                try:
                    with st.spinner("Procesando envíos..."):
                        resultado = procesar_campanas_programadas_gmail(
                            cred_gmail,
                            limite=100
                        )
                    st.success(
                        f"Proceso terminado: {resultado['enviados']} enviados, "
                        f"{resultado['errores']} errores."
                    )
                    if resultado["detalle"]:
                        st.dataframe(
                            pd.DataFrame(resultado["detalle"]),
                            use_container_width=True,
                            hide_index=True
                        )
                except Exception as e:
                    st.error(f"No pude procesar las campañas: {e}")

        if st.button("Desconectar Google", key="desconectar_google_oauth"):
            st.session_state.pop("google_oauth_credentials", None)
            st.session_state.pop("google_oauth_email", None)
            st.session_state.pop("google_oauth_state", None)
            st.rerun()
