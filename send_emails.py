"""
Excel Reader & SMTP Email Sender
=================================
Reads insurer data from an Excel file and sends personalized
login-credential emails via Outlook SMTP (Office 365).

Environment variables required:
    SENDER_EMAIL   – the Office 365 sender address
    SENDER_PASSWORD – the app / account password for that mailbox
"""

import os
import re
import sys
import smtplib
import ssl
from email.message import EmailMessage

import pandas as pd
from dotenv import load_dotenv

# ──────────────────────────────────────────────
# Configuration
# ──────────────────────────────────────────────
# SMTP_SERVER = "smtp.office365.com"
# SMTP_PORT = 587
SMTP_SERVER = "smtp.gmail.com"
SMTP_PORT = 587

INPUT_FILE = "insurers.xlsx"
OUTPUT_FILE = "insurers_updated.xlsx"


def load_credentials() -> tuple[str, str]:
    """Load sender email and password from environment variables."""
    load_dotenv()  # reads .env if present

    sender_email = os.getenv("SENDER_EMAIL")
    sender_password = os.getenv("SENDER_PASSWORD")

    if not sender_email or not sender_password:
        sys.exit(
            "❌  Missing environment variables.\n"
            "   Set SENDER_EMAIL and SENDER_PASSWORD in your .env file or shell."
        )

    return sender_email, sender_password


def build_email(
    sender: str,
    recipient: str,
    insurer_name: str,
    username: str,
    password: str,
) -> EmailMessage:
    """Compose a personalised credential email for an insurer."""
    msg = EmailMessage()
    msg["From"] = sender
    msg["To"] = recipient
    msg["Subject"] = f"Login Credentials - {insurer_name}"

    # Plain-text fallback
    plain = (
        f"Dear Sir/Madam,\n\n"
        f"Login credentials have been created for {insurer_name}.\n\n"
        f"Username : {username}\n"
        f"Password : {password}\n\n"
        f"Please keep this information confidential and change your "
        f"password after your first login.\n\n"
        f"Thanks & Regards,\n"
        f"P&C+ Team\n\n"
        f"NOTE: This is an auto-generated email. Please do not reply."
    )
    msg.set_content(plain)

    # HTML version matching IIB P&C+ iPRAN template
    html = f"""\
    <html>
    <body style="margin:0; padding:0; background-color:#f4f4f4; font-family:Arial, Helvetica, sans-serif;">
      <table width="100%" cellpadding="0" cellspacing="0" style="background-color:#f4f4f4; padding:20px 0;">
        <tr>
          <td align="center">
            <table width="600" cellpadding="0" cellspacing="0" style="background-color:#ffffff; border-radius:8px; overflow:hidden; box-shadow:0 2px 8px rgba(0,0,0,0.1);">

              <!-- Header Banner -->
              <tr>
                <td style="background-color:#2877bb; padding:20px 30px; text-align:center;">
                  <h2 style="margin:0; color:#ffffff; font-size:18px; font-weight:bold;">
                    Insurance Information Bureau of India
                  </h2>
                </td>
              </tr>

              <!-- Body -->
              <tr>
                <td style="padding:30px;">
                  <p style="color:#333333; font-size:14px; margin:0 0 15px;">Dear Sir/Madam,</p>
                  <p style="color:#333333; font-size:14px; margin:0 0 20px;">
                    Login credentials have been created for <strong>{insurer_name}</strong>.
                    Please find the details below.
                  </p>

                  <p style="color:#333333; font-size:14px; font-weight:bold; margin:0 0 10px;">Login Details:</p>

                  <!-- Details Table -->
                  <table width="100%" cellpadding="8" cellspacing="0" style="border-collapse:collapse; margin-bottom:25px;">
                    <tr style="border-bottom:1px solid #eeeeee;">
                      <td style="color:#666666; font-size:13px; width:40%; padding:10px 8px;">Username:</td>
                      <td style="color:#333333; font-size:13px; font-weight:bold; padding:10px 8px;">{username}</td>
                    </tr>
                    <tr style="border-bottom:1px solid #eeeeee;">
                      <td style="color:#666666; font-size:13px; padding:10px 8px;">Password:</td>
                      <td style="color:#333333; font-size:13px; font-weight:bold; padding:10px 8px;">{password}</td>
                    </tr>
                  </table>


                  <p style="color:#333333; font-size:14px; margin:0 0 5px;">Thanks &amp; Regards,</p>
                  <p style="color:#333333; font-size:14px; font-weight:bold; margin:0;">IIB</p>
                </td>
              </tr>

              <!-- Footer -->
              <tr>
                <td style="background-color:#f9f9f9; padding:15px 30px; border-top:1px solid #eeeeee;">
                  <p style="color:#999999; font-size:11px; font-style:italic; margin:0; text-align:center;">
                    NOTE: This is an auto-generated email. Please do not reply.
                  </p>
                </td>
              </tr>

            </table>
          </td>
        </tr>
      </table>
    </body>
    </html>
    """

    msg.add_alternative(html, subtype="html")
    return msg


# Simple email format check
EMAIL_REGEX = re.compile(r"^[a-zA-Z0-9_.+-]+@[a-zA-Z0-9-]+\.[a-zA-Z0-9-.]+$")


def send_email(
    smtp_conn: smtplib.SMTP,
    sender: str,
    recipient: str,
    insurer_name: str,
    username: str,
    password: str,
) -> tuple[str, str]:
    """
    Send a single credential email.

    Returns
    -------
    tuple[str, str]
        (status, error_reason)  –  status is 'Sent' or 'Failed'.
    """
    # Validate email format first
    if not recipient or not EMAIL_REGEX.match(recipient):
        reason = f"Invalid email format: '{recipient}'"
        print(f"  ❌  {reason} ({insurer_name})")
        return "Failed", reason

    try:
        msg = build_email(sender, recipient, insurer_name, username, password)
        smtp_conn.send_message(msg)
        print(f"  ✅  Email sent to {recipient} ({insurer_name})")
        return "Sent", ""
    except smtplib.SMTPRecipientsRefused as exc:
        reason = f"Recipient refused: {exc}"
        print(f"  ❌  {reason} – {recipient}")
    except smtplib.SMTPDataError as exc:
        reason = f"SMTP data error: {exc}"
        print(f"  ❌  {reason} – {recipient}")
    except smtplib.SMTPException as exc:
        reason = f"SMTP error: {exc}"
        print(f"  ❌  {reason} – {recipient}")
    except Exception as exc:                       # noqa: BLE001
        reason = f"Unexpected error: {exc}"
        print(f"  ❌  {reason} – {recipient}")

    return "Failed", reason


def read_excel(filepath: str) -> pd.DataFrame:
    """Read the insurer Excel file and validate its columns."""
    if not os.path.isfile(filepath):
        sys.exit(f"❌  Input file '{filepath}' not found.")

    df = pd.read_excel(filepath)

    required_cols = {"insurer_name", "email", "username", "password"}
    missing = required_cols - set(df.columns)
    if missing:
        sys.exit(f"❌  Missing columns in Excel file: {missing}")

    print(f"📄  Loaded {len(df)} row(s) from '{filepath}'")
    return df


def main() -> None:
    """Orchestrate the full read → email → write workflow."""
    # 1. Load credentials
    sender_email, sender_password = load_credentials()

    # 2. Read Excel data
    df = read_excel(INPUT_FILE)

    # 3. Open a single SMTP session for all emails
    statuses: list[str] = []
    reasons: list[str] = []
    context = ssl.create_default_context()

    print(f"\n📧  Connecting to {SMTP_SERVER}:{SMTP_PORT} …")
    try:
        with smtplib.SMTP(SMTP_SERVER, SMTP_PORT, timeout=30) as server:
            server.ehlo()
            server.starttls(context=context)
            server.ehlo()
            server.login(sender_email, sender_password)
            print("🔐  Authenticated successfully.\n")

            for _, row in df.iterrows():
                status, reason = send_email(
                    smtp_conn=server,
                    sender=sender_email,
                    recipient=str(row["email"]).strip(),
                    insurer_name=str(row["insurer_name"]).strip(),
                    username=str(row["username"]).strip(),
                    password=str(row["password"]).strip(),
                )
                statuses.append(status)
                reasons.append(reason)

    except smtplib.SMTPAuthenticationError:
        sys.exit(
            "❌  Authentication failed. Check SENDER_EMAIL / SENDER_PASSWORD."
        )
    except smtplib.SMTPConnectError:
        sys.exit(f"❌  Could not connect to {SMTP_SERVER}:{SMTP_PORT}.")
    except Exception as exc:                       # noqa: BLE001
        sys.exit(f"❌  Fatal SMTP error: {exc}")

    # 4. Write results
    df["status"] = statuses
    df["error_reason"] = reasons
    df.to_excel(OUTPUT_FILE, index=False)
    print(f"\n💾  Results saved to '{OUTPUT_FILE}'")

    sent = statuses.count("Sent")
    failed = statuses.count("Failed")
    print(f"📊  Summary  →  Sent: {sent}  |  Failed: {failed}")


if __name__ == "__main__":
    main()
