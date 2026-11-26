from __future__ import annotations

import logging
import smtplib
import ssl
from email.mime.base import MIMEBase
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email import encoders
from pathlib import Path

from app.settings import settings

logger = logging.getLogger(__name__)


def send_export(subject: str, body: str, files: list[Path]) -> None:
    if not settings.email_enabled:
        logger.info("Отправка почты отключена")
        return
    if not settings.sender_email or not settings.recipient_email:
        logger.warning("Почта не настроена")
        return
    msg = MIMEMultipart()
    msg["From"] = settings.sender_email
    msg["To"] = settings.recipient_email
    msg["Subject"] = subject
    msg.attach(MIMEText(body, "plain", "utf-8"))
    for filepath in files:
        if not filepath.exists():
            continue
        with open(filepath, "rb") as f:
            part = MIMEBase("application", "octet-stream")
            part.set_payload(f.read())
        encoders.encode_base64(part)
        part.add_header("Content-Disposition", f'attachment; filename="{filepath.name}"')
        msg.attach(part)
    context = ssl.create_default_context()
    with smtplib.SMTP_SSL(settings.smtp_server, settings.smtp_port, context=context) as server:
        server.login(settings.sender_email, settings.sender_password)
        server.send_message(msg)
    logger.info("Письмо отправлено")
