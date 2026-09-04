"""Send email through Microsoft 365 via Graph, including file attachments."""

from __future__ import annotations

import base64
import mimetypes
import sys
from pathlib import Path

import msal
import requests

GRAPH_SCOPE = ["Mail.Send"]
SEND_MAIL_URL = "https://graph.microsoft.com/v1.0/me/sendMail"
XLSX_TYPE = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


def _auth_error_hint(error: str) -> str:
    if "AADSTS7000218" in error or "client_secret" in error:
        return (
            "\n\nThis app is treated as a confidential client. In Azure Portal open "
            "the app registration → Authentication → Advanced settings → set "
            "'Allow public client flows' to Yes."
        )
    return ""


def get_access_token(
    client_id: str,
    tenant_id: str,
    token_cache_path: Path,
    *,
    interactive: bool = False,
) -> str:
    authority = f"https://login.microsoftonline.com/{tenant_id}"
    cache = msal.SerializableTokenCache()
    if token_cache_path.exists():
        cache.deserialize(token_cache_path.read_text(encoding="utf-8"))

    app = msal.PublicClientApplication(
        client_id,
        authority=authority,
        token_cache=cache,
    )

    accounts = app.get_accounts()
    result = None
    if accounts:
        result = app.acquire_token_silent(GRAPH_SCOPE, account=accounts[0])

    if not result:
        if interactive:
            result = app.acquire_token_interactive(scopes=GRAPH_SCOPE)
        else:
            flow = app.initiate_device_flow(scopes=GRAPH_SCOPE)
            if "user_code" not in flow:
                raise RuntimeError(f"Device flow failed: {flow}")
            print(flow["message"], file=sys.stderr)
            result = app.acquire_token_by_device_flow(flow)

    if cache.has_state_changed:
        token_cache_path.parent.mkdir(parents=True, exist_ok=True)
        token_cache_path.write_text(cache.serialize(), encoding="utf-8")

    if "access_token" not in result:
        error = result.get("error_description") or result.get("error") or result
        raise RuntimeError(f"Authentication failed: {error}{_auth_error_hint(str(error))}")

    return result["access_token"]


def send_mail_with_attachment(
    access_token: str,
    to: list[str],
    subject: str,
    body: str,
    attachment_path: Path,
    *,
    cc: list[str] | None = None,
) -> None:
    content_type = mimetypes.guess_type(attachment_path.name)[0] or XLSX_TYPE
    message: dict = {
        "subject": subject,
        "body": {"contentType": "Text", "content": body},
        "toRecipients": [{"emailAddress": {"address": addr}} for addr in to],
        "attachments": [
            {
                "@odata.type": "#microsoft.graph.fileAttachment",
                "name": attachment_path.name,
                "contentType": content_type,
                "contentBytes": base64.b64encode(attachment_path.read_bytes()).decode("ascii"),
            }
        ],
    }
    if cc:
        message["ccRecipients"] = [{"emailAddress": {"address": addr}} for addr in cc]

    response = requests.post(
        SEND_MAIL_URL,
        headers={
            "Authorization": f"Bearer {access_token}",
            "Content-Type": "application/json",
        },
        json={"message": message, "saveToSentItems": True},
        timeout=120,
    )
    if response.status_code != 202:
        raise RuntimeError(f"Graph API error {response.status_code}: {response.text}")
