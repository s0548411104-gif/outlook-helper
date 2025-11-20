from flask import Flask, request, jsonify
from flask_cors import CORS
import win32com.client as win32
import pythoncom
import os
import tempfile
import requests
from threading import Thread

app = Flask(__name__)
CORS(app)

def create_outlook_drafts(recipients, subject, body, attachment_path=None):
    pythoncom.CoInitialize()
    try:
        outlook = win32.Dispatch("Outlook.Application")
        for r in recipients:
            print(f"[Draft] Recipient: {r}")
            print(f"[Draft] Subject: {subject}")
            print(f"[Draft] Body: {body}")
            if attachment_path:
                if os.path.exists(attachment_path):
                    print(f"[Draft] Attachment found: {attachment_path}")
                else:
                    print(f"[Draft] Attachment NOT found: {attachment_path}")

            mail = outlook.CreateItem(0)
            mail.To = r
            mail.Subject = subject
            mail.Body = body

            if attachment_path and os.path.exists(attachment_path):
                mail.Attachments.Add(attachment_path)

            mail.Display(False)
            print("[Draft] Displayed successfully")
    finally:
        pythoncom.CoUninitialize()

@app.route("/create", methods=["POST"])
def create():
    data = request.json
    print("[Request] Received data:", data)

    recipients = data.get("recipients", [])
    subject = data.get("subject", "")
    body = data.get("body", "")
    attachment_url = data.get("attachmentUrl", None)
    attachment_path = data.get("attachmentPath", None)

    temp_path = None

    try:
        if attachment_url:
            print(f"[Attachment] Downloading from URL: {attachment_url}")
            r = requests.get(attachment_url, stream=True)
            r.raise_for_status()

            fd, temp_path = tempfile.mkstemp(suffix=".pdf")
            os.close(fd)

            with open(temp_path, "wb") as f:
                for chunk in r.iter_content(8192):
                    f.write(chunk)
            print(f"[Attachment] Saved to temporary path: {temp_path}")

        final_attachment = attachment_path if attachment_path else temp_path

        if final_attachment and not os.path.exists(final_attachment):
            return jsonify({"error": "Attachment file not found"}), 400

        t = Thread(target=create_outlook_drafts, args=(recipients, subject, body, final_attachment))
        t.start()

        return jsonify({"status": "ok"})

    except Exception as e:
        print("[Error]", str(e))
        return jsonify({"error": str(e)}), 500

    finally:
        if temp_path and os.path.exists(temp_path) and not attachment_path:
            os.remove(temp_path)
            print(f"[Attachment] Temporary file removed: {temp_path}")

if __name__ == "__main__":
    print("Local Helper is running at: http://localhost:9876/create")
    app.run(host="127.0.0.1", port=9876)