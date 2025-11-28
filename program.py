from flask import Flask, request, jsonify
from flask_cors import CORS
import base64
import tempfile
import os
import win32com.client as win32

app = Flask(__name__)
CORS(app)

@app.get("/current-user")
def current_user():
    """
    מחזיר את חשבון ה-Outlook שמחובר במחשב
    """
    try:
        outlook = win32.Dispatch("Outlook.Application")
        session = outlook.Session
        accounts = session.Accounts

        # אם יש כמה חשבונות – ניקח את הראשון
        if accounts and accounts.Count > 0:
            email = accounts.Item(1).SmtpAddress
        else:
            email = session.CurrentUser.Address

        return jsonify({"email": email})

    except Exception as e:
        return jsonify({"email": None, "error": str(e)})


@app.post("/open-drafts")
def open_drafts():
    data = request.get_json()

    if data is None:
        return jsonify({"error": "Invalid payload"}), 400

    sender = data.get("sender")
    subject = data.get("subject")
    body = data.get("body")
    recipients = data.get("recipients", [])
    attachment_name = data.get("attachmentFileName")
    attachment_base64 = data.get("attachmentBase64")

    results = []

    for recipient in recipients:
        try:
            open_outlook_draft(sender, subject, body, recipient, attachment_name, attachment_base64)
            results.append({"recipient": recipient, "status": "ok"})
        except Exception as e:
            results.append({"recipient": recipient, "status": "error", "error": str(e)})

    return jsonify({"results": results})


def open_outlook_draft(sender, subject, body, recipient, file_name, base64_str):
    if not all([sender, subject, body, recipient, file_name, base64_str]):
        raise ValueError("Missing required parameters for opening draft")

    # יצירת קובץ זמני
    temp_dir = tempfile.gettempdir()
    temp_path = os.path.join(temp_dir, file_name)

    with open(temp_path, "wb") as f:
        f.write(base64.b64decode(base64_str))

    # פתיחת Outlook
    try:
        outlook = win32.Dispatch("Outlook.Application")
        mail = outlook.CreateItem(0)  # olMailItem
    except Exception as e:
        raise RuntimeError(f"Cannot start Outlook: {e}")

    mail.Subject = subject
    mail.HTMLBody = body
    mail.To = recipient

    # כתובת השולח
    try:
        mail.SentOnBehalfOfName = sender
    except Exception as e:
        raise RuntimeError(f"Cannot set sender address '{sender}': {e}")

    # הוספת קובץ
    try:
        mail.Attachments.Add(temp_path)
    except Exception as e:
        raise RuntimeError(f"Cannot attach file '{file_name}': {e}")

    mail.Display()


if __name__ == "__main__":
    app.run(host="localhost", port=4545)
