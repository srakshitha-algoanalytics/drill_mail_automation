import os
import smtplib
import ssl

import email_automation as automation


automation.load_env_file(automation.BASE_DIR / ".env")

username = os.environ["SMTP_USER"]
password = os.environ["SMTP_PASSWORD"]

if username.lower() in automation.BLOCKED_SENDER_EMAILS:
    raise RuntimeError(f"{username} is blocked as a sender.")

context = ssl.create_default_context()
context.minimum_version = ssl.TLSVersion.TLSv1_2

with smtplib.SMTP_SSL(os.environ["SMTP_HOST"], int(os.environ["SMTP_PORT"]), context=context, timeout=30) as smtp:
    smtp.login(username, password)

print("LOGIN SUCCESS")
