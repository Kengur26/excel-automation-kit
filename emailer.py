# emailer.py — Attach an Excel file and send it via SMTP

import smtplib
import os
from email.mime.multipart import MIMEMultipart
from email.mime.base import MIMEBase
from email.mime.text import MIMEText
from email import encoders


def send_excel(smtp_host, port, user, password, to_email, subject, excel_path):
    # Validate the Excel file exists before attempting to send
    if not os.path.isfile(excel_path):
        raise FileNotFoundError(f"Excel file not found: {excel_path}")

    # Build the email message container
    msg = MIMEMultipart()
    msg["From"] = user
    msg["To"] = to_email
    msg["Subject"] = subject

    # Plain-text body
    body = (
        f"Hello,\n\n"
        f"Please find the attached Excel report: {os.path.basename(excel_path)}\n\n"
        f"This email was sent automatically by the Excel Automation Kit.\n"
    )
    msg.attach(MIMEText(body, "plain"))

    # Read and attach the Excel file
    with open(excel_path, "rb") as f:
        part = MIMEBase("application", "octet-stream")
        part.set_payload(f.read())

    encoders.encode_base64(part)
    part.add_header(
        "Content-Disposition",
        f"attachment; filename={os.path.basename(excel_path)}",
    )
    msg.attach(part)

    # Connect and send — uses STARTTLS for ports like 587, SSL for 465
    print(f"Connecting to {smtp_host}:{port} ...")
    if port == 465:
        with smtplib.SMTP_SSL(smtp_host, port) as server:
            server.login(user, password)
            server.sendmail(user, to_email, msg.as_string())
    else:
        with smtplib.SMTP(smtp_host, port) as server:
            server.ehlo()
            server.starttls()             # Upgrade to secure connection
            server.login(user, password)
            server.sendmail(user, to_email, msg.as_string())

    print(f"Email sent successfully to {to_email}.")
    print(f"  Subject    : {subject}")
    print(f"  Attachment : {excel_path}")


# --- Quick test (fill in real credentials before running) ---
if __name__ == "__main__":
    send_excel(
        smtp_host="smtp.gmail.com",
        port=587,
        user="your_email@gmail.com",
        password="your_app_password",
        to_email="recipient@example.com",
        subject="Automated Excel Report",
        excel_path="sample_report.xlsx",
    )