import os
import tempfile
from flask import Flask, render_template, request, redirect, url_for, flash
import win32com.client as win32
import pythoncom

app = Flask(__name__)
app.secret_key = "dev-secret"  # רק להודעות flash

@app.route("/")
def index():
    return render_template("index.html")

@app.route("/create-drafts", methods=["POST"])
@app.route("/create-drafts", methods=["POST"])
def create_drafts():
    subject = request.form.get("subject", "").strip()
    recipients_raw = request.form.get("recipients", "").strip()
    body = request.form.get("body", "").strip()
    file = request.files.get("attachment")

    if not subject or not recipients_raw or not body or not file:
        flash("Please fill all fields and attach a file.")
        return redirect(url_for("index"))

    # פירוק הנמענים
    recipients = [
        r.strip()
        for r in recipients_raw.replace(";", ",").split(",")
        if r.strip()
    ]

    # שמירת הקובץ הזמני
    tmp_dir = tempfile.mkdtemp(prefix="cv_mail_")
    attachment_path = os.path.join(tmp_dir, file.filename)
    file.save(attachment_path)

    # התחלת COM ל-thread הזה
    pythoncom.CoInitialize()
    try:
        try:
            outlook = win32.Dispatch("Outlook.Application")
        except Exception as e:
            flash("Could not connect to Outlook. Make sure Outlook Desktop (classic) is installed and configured.")
            return redirect(url_for("index"))

        # כאן הבעיה שלך – אין CreateItem באובייקט הזה:
        if not hasattr(outlook, "CreateItem"):
            flash(
                "Outlook on this machine does not expose the CreateItem API. "
                "This usually happens when the 'new Outlook' is enabled. "
                "Please switch back to classic Outlook Desktop for automation."
            )
            return redirect(url_for("index"))

        # אם הכול טוב – נייצר טיוטות
        for recipient in recipients:
            mail = outlook.CreateItem(0)  # 0 = olMailItem
            mail.To = recipient
            mail.Subject = subject
            mail.Body = body
            mail.Attachments.Add(attachment_path)
            mail.Display(False)  # טיוטה פתוחה, לא שולח

        flash(f"Created {len(recipients)} draft(s) in Outlook.")
        return redirect(url_for("index"))

    finally:
        pythoncom.CoUninitialize()

    subject = request.form.get("subject", "").strip()
    recipients_raw = request.form.get("recipients", "").strip()
    body = request.form.get("body", "").strip()
    file = request.files.get("attachment")

    if not subject or not recipients_raw or not body or not file:
        flash("Please fill all fields and attach a file.")
        return redirect(url_for("index"))

    # פירוק הנמענים
    recipients = [
        r.strip()
        for r in recipients_raw.replace(";", ",").split(",")
        if r.strip()
    ]

    # שמירת הקובץ הזמני
    tmp_dir = tempfile.mkdtemp(prefix="cv_mail_")
    attachment_path = os.path.join(tmp_dir, file.filename)
    file.save(attachment_path)

    # 🔹 התחלת COM ל-thread הזה
    pythoncom.CoInitialize()
    try:
        # פתיחת Outlook
        outlook = win32.Dispatch("Outlook.Application")

        for recipient in recipients:
            mail = outlook.CreateItem(0)  # 0 = olMailItem
            mail.To = recipient
            mail.Subject = subject
            mail.Body = body
            mail.Attachments.Add(attachment_path)
            mail.Display(False)  # טיוטה פתוחה, לא שולח

        flash(f"Created {len(recipients)} draft(s) in Outlook.")
    finally:
        # 🔹 שחרור COM
        pythoncom.CoUninitialize()

    return redirect(url_for("index"))

    subject = request.form.get("subject", "").strip()
    recipients_raw = request.form.get("recipients", "").strip()
    body = request.form.get("body", "").strip()
    file = request.files.get("attachment")

    if not subject or not recipients_raw or not body or not file:
        flash("Please fill all fields and attach a file.")
        return redirect(url_for("index"))

    # פירוק הנמענים לפי פסיק/נקודה-פסיק
    recipients = [
        r.strip()
        for r in recipients_raw.replace(";", ",").split(",")
        if r.strip()
    ]

    # שמירת הקובץ לקובץ זמני
    tmp_dir = tempfile.mkdtemp(prefix="cv_mail_")
    attachment_path = os.path.join(tmp_dir, file.filename)
    file.save(attachment_path)

    # פתיחת Outlook
    outlook = win32.Dispatch("Outlook.Application")

    for recipient in recipients:
        mail = outlook.CreateItem(0)  # 0 = olMailItem
        mail.To = recipient
        mail.Subject = subject
        mail.Body = body

        mail.Attachments.Add(attachment_path)

        # מציג חלון טיוטה (לא שולח)
        mail.Display(False)

    flash(f"Created {len(recipients)} draft(s) in Outlook.")
    return redirect(url_for("index"))

if __name__ == "__main__":
    # Flask server local
    app.run(host="127.0.0.1", port=5000, debug=True)
