import os
from datetime import date
from urllib.parse import quote

import requests


GRAPH_USERS = "https://graph.microsoft.com/v1.0/users"


def _env_first(*names: str) -> str:
    for name in names:
        value = os.getenv(name, "").strip()
        if value:
            return value
    return ""


def _graph_access_token() -> str:
    tenant_id = _env_first("GRAPH_TENANT_ID", "AZURE_TENANT_ID")
    client_id = _env_first("GRAPH_CLIENT_ID", "AZURE_CLIENT_ID")
    client_secret = _env_first("GRAPH_CLIENT_SECRET", "AZURE_CLIENT_SECRET")

    if tenant_id and client_id and client_secret:
        token_url = f"https://login.microsoftonline.com/{tenant_id}/oauth2/v2.0/token"
        form = {
            "client_id": client_id,
            "client_secret": client_secret,
            "scope": "https://graph.microsoft.com/.default",
            "grant_type": "client_credentials",
        }
        token_response = requests.post(token_url, data=form, timeout=30)
        if token_response.status_code != 200:
            raise RuntimeError(
                f"No se pudo obtener token Graph: {token_response.status_code} {token_response.text}"
            )
        body = token_response.json()
        access_token = str(body.get("access_token") or "").strip()
        if not access_token:
            raise RuntimeError("Azure no devolvio access_token para Graph")
        return access_token

    fallback = os.getenv("GRAPH_ACCESS_TOKEN", "").strip()
    if fallback:
        return fallback

    raise RuntimeError(
        "Faltan credenciales de Graph. Define AZURE_TENANT_ID/AZURE_CLIENT_ID/AZURE_CLIENT_SECRET o GRAPH_ACCESS_TOKEN"
    )


def send_mail_graph(to_email: str, subject: str, html_body: str) -> None:
    token = _graph_access_token()
    sender = os.getenv("GRAPH_SENDER_UPN", "").strip() or os.getenv(
        "GRAPH_SENDER_USER_ID", ""
    ).strip()
    if not sender:
        raise RuntimeError("Falta GRAPH_SENDER_UPN o GRAPH_SENDER_USER_ID")

    url = f"https://graph.microsoft.com/v1.0/users/{sender}/sendMail"
    payload = {
        "message": {
            "subject": subject,
            "body": {"contentType": "HTML", "content": html_body},
            "toRecipients": [{"emailAddress": {"address": to_email}}],
        },
        "saveToSentItems": "true",
    }
    headers = {
        "Authorization": f"Bearer {token}",
        "Content-Type": "application/json",
    }
    response = requests.post(url, json=payload, headers=headers, timeout=30)
    if response.status_code not in (200, 202):
        raise RuntimeError(f"Graph sendMail fallo: {response.status_code} {response.text}")


# Lectura de un buzon: solo GET, no marca leidos ni mueve ni borra correos.
def _graph_get(url: str, params: dict | None = None) -> requests.Response:
    headers = {"Authorization": f"Bearer {_graph_access_token()}"}
    response = requests.get(url, headers=headers, params=params, timeout=60)
    if response.status_code != 200:
        raise RuntimeError(f"Graph no pudo leer el buzon: {response.status_code} {response.text[:300]}")
    return response


def _graph_lista(url: str, params: dict) -> list[dict]:
    filas: list[dict] = []
    siguiente: str | None = url
    parametros: dict | None = params
    while siguiente:
        body = _graph_get(siguiente, parametros).json()
        filas.extend(body.get("value", []))
        siguiente, parametros = body.get("@odata.nextLink"), None  # nextLink ya trae los parametros
    return filas


def _mensajes_url(buzon: str) -> str:
    return f"{GRAPH_USERS}/{quote(buzon, safe='@.')}/messages"


def buscar_correos(buzon: str, desde: date, texto_asunto: str, con_adjuntos: bool = True) -> list[dict]:
    """Correos recibidos desde esa fecha cuyo asunto contiene el texto, del mas nuevo al mas antiguo."""
    texto = texto_asunto.replace("'", "''")
    params = {
        "$filter": f"receivedDateTime ge {desde.isoformat()}T00:00:00Z and contains(subject,'{texto}')",
        "$orderby": "receivedDateTime desc",
        "$select": "id,subject,receivedDateTime,from,hasAttachments",
        "$top": 50,
    }
    correos = _graph_lista(_mensajes_url(buzon), params)
    return [m for m in correos if m.get("hasAttachments")] if con_adjuntos else correos


def leer_cuerpo(buzon: str, mensaje_id: str) -> str:
    """Cuerpo del correo en HTML."""
    body = _graph_get(f"{_mensajes_url(buzon)}/{mensaje_id}", {"$select": "body"}).json()
    return body["body"]["content"]


def listar_adjuntos(buzon: str, mensaje_id: str) -> list[dict]:
    return _graph_lista(f"{_mensajes_url(buzon)}/{mensaje_id}/attachments", {"$select": "id,name,size"})


def descargar_adjunto(buzon: str, mensaje_id: str, adjunto_id: str) -> bytes:
    return _graph_get(f"{_mensajes_url(buzon)}/{mensaje_id}/attachments/{adjunto_id}/$value").content
