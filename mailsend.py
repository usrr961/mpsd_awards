"""Microsoft Graph browser authentication and Word invitation delivery."""

import base64
import hashlib
import html
import io
import os
import re
import secrets
import zipfile
from email.message import EmailMessage
from pathlib import Path
from typing import Optional
from xml.etree import ElementTree

import msal
import requests
from docx import Document
from docx.oxml.ns import qn
from docx.table import Table
from docx.text.paragraph import Paragraph
from docx.text.run import Run


CLIENT_ID = "73a746c2-ac02-40bf-871e-ff983e5338ca"
TENANT_ID = "ddf2e44e-d46c-4efc-bcce-918aad948461"
AUTHORITY = f"https://login.microsoftonline.com/{TENANT_ID}"
SCOPES = ["Mail.Send"]
SEND_MAIL_URL = "https://graph.microsoft.com/v1.0/me/sendMail"
WORD_CONTENT_TYPE = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
MAX_ATTACHMENT_BYTES = 3 * 1024 * 1024
WORD_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
WORD_PROTECTION_SPIN_COUNT = 10000
TOKEN_CACHE_PATH = Path.home() / ".cache" / "msal_graph_mail_cache.json"
_token_cache = None
_public_client_application = None


def _get_token_cache() -> msal.SerializableTokenCache:
    global _token_cache
    if _token_cache is None:
        cache = msal.SerializableTokenCache()
        if TOKEN_CACHE_PATH.exists():
            cache.deserialize(TOKEN_CACHE_PATH.read_text(encoding="utf-8"))
        _token_cache = cache
    return _token_cache


def _save_token_cache(cache: msal.SerializableTokenCache) -> None:
    if not cache.has_state_changed:
        return
    TOKEN_CACHE_PATH.parent.mkdir(parents=True, exist_ok=True)
    TOKEN_CACHE_PATH.write_text(cache.serialize(), encoding="utf-8")
    try:
        os.chmod(TOKEN_CACHE_PATH, 0o600)
    except OSError:
        pass


def _get_public_client_application() -> msal.PublicClientApplication:
    global _public_client_application
    if _public_client_application is None:
        _public_client_application = msal.PublicClientApplication(
            CLIENT_ID,
            authority=AUTHORITY,
            token_cache=_get_token_cache(),
        )
    return _public_client_application


def get_signed_in_email() -> Optional[str]:
    """Return the email for the first cached Microsoft account, if present."""
    accounts = _get_public_client_application().get_accounts()
    return accounts[0].get("username") if accounts else None


def sign_out_account() -> Optional[str]:
    """Remove the first cached Microsoft account and persist the updated cache."""
    cache = _get_token_cache()
    application = _get_public_client_application()
    accounts = application.get_accounts()
    if not accounts:
        return None
    email = accounts[0].get("username")
    application.remove_account(accounts[0])
    _save_token_cache(cache)
    return email


def acquire_interactive_token(scopes=None) -> str:
    """Reuse a cached token or sign in through the default browser."""
    requested_scopes = scopes or SCOPES
    cache = _get_token_cache()
    application = _get_public_client_application()
    accounts = application.get_accounts()
    token_result = application.acquire_token_silent(requested_scopes, account=accounts[0]) if accounts else None
    if not token_result:
        token_result = application.acquire_token_interactive(
            scopes=requested_scopes,
            login_hint="",
        )
    _save_token_cache(cache)
    access_token = token_result.get("access_token")
    if not access_token:
        error = token_result.get("error", "unknown_error")
        description = token_result.get("error_description", "No access token was returned.")
        if error == "invalid_client" and "AADSTS7000218" in description:
            description += (
                " In Entra ID, enable 'Allow public client flows' for this app registration and "
                "add http://localhost under Authentication > Mobile and desktop applications."
            )
        raise RuntimeError(f"Authentication failed: {error} - {description}")
    return access_token


def _document_paragraphs(document):
    def table_paragraphs(table):
        for row in table.rows:
            for cell in row.cells:
                yield from cell.paragraphs
                for nested_table in cell.tables:
                    yield from table_paragraphs(nested_table)

    paragraphs = list(document.paragraphs)
    for table in document.tables:
        paragraphs.extend(table_paragraphs(table))
    for section in document.sections:
        for story in (section.header, section.first_page_header, section.even_page_header,
                      section.footer, section.first_page_footer, section.even_page_footer):
            paragraphs.extend(story.paragraphs)
            for table in story.tables:
                paragraphs.extend(table_paragraphs(table))
    return paragraphs


def render_word_invitation(template_path, values) -> bytes:
    """Fill a copy of the real Word invitation and return its complete DOCX bytes."""
    document = Document(str(template_path))
    for paragraph in _document_paragraphs(document):
        for run in paragraph.runs:
            if "{" not in run.text:
                continue
            missing = [key for key in re.findall(r"\{([^{}]+)\}", run.text) if key not in values]
            if missing:
                raise ValueError("Missing Word invitation values: " + ", ".join(sorted(set(missing))))
            run.text = re.sub(
                r"\{([^{}]+)\}",
                lambda match: str(values.get(match.group(1), "")),
                run.text,
            )
    output = io.BytesIO()
    document.save(output)
    return output.getvalue()


def protect_docx_read_only(document_bytes: bytes) -> bytes:
    """Apply Word's read-only editing restriction to a DOCX copy."""
    salt = secrets.token_bytes(16)
    password = secrets.token_urlsafe(32).encode("utf-16-le")
    password_hash = hashlib.sha512(salt + password).digest()
    for iteration in range(WORD_PROTECTION_SPIN_COUNT):
        password_hash = hashlib.sha512(iteration.to_bytes(4, "little") + password_hash).digest()

    ElementTree.register_namespace("w", WORD_NS)
    protection_tag = f"{{{WORD_NS}}}documentProtection"
    settings_path = "word/settings.xml"
    output = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(document_bytes), "r") as source:
        with zipfile.ZipFile(output, "w", zipfile.ZIP_DEFLATED) as protected:
            found_settings = False
            for item in source.infolist():
                data = source.read(item.filename)
                if item.filename == settings_path:
                    found_settings = True
                    settings = ElementTree.fromstring(data)
                    for existing in settings.findall(protection_tag):
                        settings.remove(existing)
                    protection = ElementTree.Element(protection_tag, {
                        f"{{{WORD_NS}}}edit": "readOnly",
                        f"{{{WORD_NS}}}enforcement": "1",
                        f"{{{WORD_NS}}}cryptProviderType": "rsaAES",
                        f"{{{WORD_NS}}}cryptAlgorithmClass": "hash",
                        f"{{{WORD_NS}}}cryptAlgorithmType": "typeAny",
                        f"{{{WORD_NS}}}cryptAlgorithmSid": "14",
                        f"{{{WORD_NS}}}cryptSpinCount": str(WORD_PROTECTION_SPIN_COUNT),
                        f"{{{WORD_NS}}}hash": base64.b64encode(password_hash).decode("ascii"),
                        f"{{{WORD_NS}}}salt": base64.b64encode(salt).decode("ascii"),
                    })
                    settings.insert(0, protection)
                    data = ElementTree.tostring(settings, encoding="utf-8", xml_declaration=True)
                protected.writestr(item, data)
    if not found_settings:
        raise ValueError("The invitation DOCX is missing word/settings.xml.")
    return output.getvalue()


def send_word_invitation(access_token, recipient, parent_email, subject, student_name, attachment_name,
                         document_bytes, *, request_post=requests.post):
    """Send normalized invitation text and attach the personalized protected DOCX."""
    if len(document_bytes) > MAX_ATTACHMENT_BYTES:
        raise ValueError("The invitation DOCX exceeds Microsoft Graph's 3 MB simple-attachment limit.")
    document_bytes = protect_docx_read_only(document_bytes)
    if len(document_bytes) > MAX_ATTACHMENT_BYTES:
        raise ValueError("The protected invitation DOCX exceeds Microsoft Graph's 3 MB simple-attachment limit.")
    body = word_document_to_html(document_bytes)
    message = EmailMessage()
    message["To"] = recipient
    if parent_email:
        message["Cc"] = parent_email
    message["Subject"] = subject
    plain_body = html.unescape(re.sub(r"<[^>]+>", "", body))
    message.set_content(plain_body, cte="base64")
    message.add_alternative(body, subtype="html", cte="base64")
    message.add_attachment(
        document_bytes,
        maintype="application",
        subtype="vnd.openxmlformats-officedocument.wordprocessingml.document",
        filename=Path(attachment_name).with_suffix(".docx").name,
    )
    mime_content = base64.b64encode(message.as_bytes()).decode("ascii")
    response = request_post(
        SEND_MAIL_URL,
        headers={"Authorization": f"Bearer {access_token}", "Content-Type": "text/plain"},
        data=mime_content,
        timeout=30,
    )
    if response.status_code != 202:
        detail = response.text[:1000]
        raise RuntimeError(f"Microsoft Graph returned {response.status_code}: {detail}")


def _container_blocks(container):
    if hasattr(container, "iter_inner_content"):
        yield from container.iter_inner_content()
        return
    for child in container._element.iterchildren():
        if child.tag == qn("w:p"):
            yield Paragraph(child, container)
        elif child.tag == qn("w:tbl"):
            yield Table(child, container)


def _run_html(run):
    pieces = []
    for child in run._r.iterchildren():
        if child.tag == qn("w:t"):
            pieces.append(html.escape(child.text or ""))
        elif child.tag == qn("w:tab"):
            pieces.append("&emsp;")
        elif child.tag in {qn("w:br"), qn("w:cr")}:
            pieces.append("<br>")
    content = "".join(pieces)
    if not content:
        return ""
    styles = []
    if run.bold:
        styles.append("font-weight:bold")
    if run.italic:
        styles.append("font-style:italic")
    if run.underline:
        styles.append("text-decoration:underline")
    return f'<span style="{";".join(styles)}">{content}</span>' if styles else content


def _paragraph_html(paragraph):
    pieces = []
    for child in paragraph._p.iterchildren():
        if child.tag == qn("w:r"):
            pieces.append(_run_html(Run(child, paragraph)))
        elif child.tag == qn("w:hyperlink"):
            link_parts = [
                _run_html(Run(run_node, paragraph))
                for run_node in child.iterchildren(qn("w:r"))
            ]
            relationship_id = child.get(qn("r:id"))
            relationship = paragraph.part.rels.get(relationship_id) if relationship_id else None
            target = relationship.target_ref if relationship is not None else ""
            content = "".join(link_parts)
            if target.startswith(("https://", "http://", "mailto:")):
                pieces.append(f'<a href="{html.escape(target, quote=True)}">{content}</a>')
            else:
                pieces.append(content)
    content = "".join(pieces)
    if not content:
        return ""
    style = ["margin:0 0 14px 0;white-space:pre-wrap;font-size:12pt;font-family:Arial,sans-serif"]
    alignment = paragraph.alignment
    if alignment is not None:
        alignment_name = getattr(alignment, "name", "").lower()
        if alignment_name in {"left", "center", "right", "justify"}:
            style.append(f"text-align:{alignment_name}")
    return f'<p style="{";".join(style)}">{content}</p>'


def _table_html(table):
    rows = []
    for row in table.rows:
        cells = []
        for cell in row.cells:
            content = _blocks_html(cell)
            cells.append(f'<td style="border:1px solid #999;padding:4px;vertical-align:top;">{content}</td>')
        rows.append("<tr>" + "".join(cells) + "</tr>")
    return '<table style="border-collapse:collapse;width:100%;margin:0 0 12px 0;">' + "".join(rows) + "</table>"


def _blocks_html(container):
    rendered = []
    blocks = list(_container_blocks(container))
    for index, block in enumerate(blocks):
        if isinstance(block, Paragraph):
            text = block.text.strip()
            if not text:
                continue
            oversized_duplicate = any(
                run.text.strip() and run.font.size is not None and run.font.size.pt > 14
                for run in block.runs
            )
            if oversized_duplicate:
                following_text = next(
                    (candidate.text.strip() for candidate in blocks[index + 1:]
                     if isinstance(candidate, Paragraph) and candidate.text.strip()),
                    None,
                )
                if following_text == text:
                    continue
            rendered.append(_paragraph_html(block))
        else:
            rendered.append(_table_html(block))
    return "".join(rendered)


def word_document_to_html(document_bytes):
    """Render the letter body with uniform typography, excluding Word header/footer art."""
    document = Document(io.BytesIO(document_bytes))
    document_html = _blocks_html(document)
    body = (
        '<div style="font-family:Arial,sans-serif;font-size:12pt;line-height:1.5;'
        'color:#111;max-width:720px;margin:0 auto;">'
        + document_html + "</div>"
    )
    return body


def send_graph_email(access_token, recipient, parent_email, subject, html_body, *, attachments=None,
                     request_post=requests.post):
    """Send an HTML Graph message, optionally with file attachments."""
    message = {
        "subject": subject,
        "body": {"contentType": "HTML", "content": html_body},
        "toRecipients": [{"emailAddress": {"address": recipient}}],
    }
    if parent_email:
        message["ccRecipients"] = [{"emailAddress": {"address": parent_email}}]
    if attachments:
        message["attachments"] = attachments
    response = request_post(
        SEND_MAIL_URL,
        headers={"Authorization": f"Bearer {access_token}", "Content-Type": "application/json"},
        json={"message": message, "saveToSentItems": True},
        timeout=30,
    )
    if response.status_code != 202:
        detail = response.text[:1000]
        raise RuntimeError(f"Microsoft Graph returned {response.status_code}: {detail}")


def plain_text_to_html(text):
    """Convert a plain-text counselor message to safe, readable HTML."""
    escaped = html.escape(text)
    escaped = re.sub(
        r"(https?://[^\s<]+)",
        lambda match: f'<a href="{match.group(1)}">{match.group(1)}</a>',
        escaped,
    )
    paragraphs = [part.replace("\n", "<br>") for part in escaped.split("\n\n")]
    return '<div style="font-family:Arial,sans-serif;line-height:1.5;color:#111;">' + "".join(
        f"<p>{paragraph}</p>" for paragraph in paragraphs if paragraph
    ) + "</div>"


def word_attachment_name(student_name, student_id="") -> str:
    """Return a filesystem- and mail-safe name for the personalized letter."""
    base = student_id or student_name or "student"
    safe = re.sub(r"[^A-Za-z0-9_-]+", "_", base).strip("_") or "student"
    return f"CSA_Service_Award_{safe}.docx"
