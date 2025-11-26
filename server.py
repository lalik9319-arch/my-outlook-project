from flask import Flask, request, jsonify
from werkzeug.utils import secure_filename
from flask_cors import CORS
import os
import win32com.client
import pythoncom

app = Flask(__name__)
CORS(app)

UPLOAD_FOLDER = "uploads"
os.makedirs(UPLOAD_FOLDER, exist_ok=True)
app.config['UPLOAD_FOLDER'] = UPLOAD_FOLDER

def is_outlook_running():
    try:
        pythoncom.CoInitialize()
        # GetActiveObject זורק שגיאה אם Outlook לא רץ
        outlook = win32com.client.GetActiveObject("Outlook.Application")
        pythoncom.CoUninitialize()
        return True
    except:
        pythoncom.CoUninitialize()
        return False


def create_outlook_draft(subject, recipient, body, attachment_path=None):
    try:
        pythoncom.CoInitialize()

        # מתחבר ל-Outlook הפתוח
        outlook = win32com.client.GetActiveObject("Outlook.Application")

        # יצירת מייל חדש
        mail = outlook.CreateItem(0)  # 0 = MailItem
        mail.Subject = subject
        mail.To = recipient
        mail.Body = body

        # הוספת מצורף אם קיים
        if attachment_path and os.path.exists(attachment_path):
            mail.Attachments.Add(os.path.abspath(attachment_path))

        # שמירה כטיוטה
        mail.Save()
        return True, f"טיוטה נוצרה בהצלחה עבור {recipient}"

    except Exception as e:
        return False, f"שגיאה: {str(e)}"

    finally:
        pythoncom.CoUninitialize()


@app.route('/create-draft', methods=['POST'])
def create_draft():
    # 🔴 בדיקה ראשונה - האם Outlook בכלל רץ?
    if not is_outlook_running():
        return jsonify({
            "status": "error",
            "message": "⚠️ Outlook לא פתוח! אנא פתחי את Outlook לפני שליחת הטופס."
        }), 400

    # קבלת הנתונים מהטופס
    subject = request.form.get('subject', '').strip()
    recipients_str = request.form.get('recipients', '').strip()
    body = request.form.get('body', '').strip()
    attachment = request.files.get('attachment')

    # בדיקה בסיסית
    errors = []
    if not subject:
        errors.append("חסר נושא")
    if not body:
        errors.append("חסר גוף ההודעה")
    if not recipients_str:
        errors.append("חסרים נמענים")
    if errors:
        return jsonify({"status": "error", "messages": errors}), 400

    # שמירת קובץ אם קיים
    attachment_path = None
    if attachment:
        attachment_filename = secure_filename(attachment.filename)
        attachment_path = os.path.join(app.config['UPLOAD_FOLDER'], attachment_filename)
        attachment.save(attachment_path)

    recipients = [r.strip() for r in recipients_str.split(',') if r.strip()]

    # יצירת טיוטה עבור כל נמען
    success_count = 0
    failed = []

    for recipient in recipients:
        success, message = create_outlook_draft(subject, recipient, body, attachment_path)
        if success:
            success_count += 1
        else:
            failed.append(f"{recipient}: {message}")

    # תגובה לפי הצלחות
    if success_count == len(recipients):
        return jsonify({
            "status": "success", 
            "message": f"✅ נוצרו {success_count} טיוטות בהצלחה! בדקי את תיקיית Drafts ב-Outlook."
        }), 200
    elif success_count > 0:
        return jsonify({
            "status": "partial", 
            "message": f"נוצרו {success_count} מתוך {len(recipients)} טיוטות", 
            "failed": failed
        }), 207
    else:
        return jsonify({
            "status": "error", 
            "message": "❌ לא נוצרו טיוטות", 
            "failed": failed
        }), 500


if __name__ == "__main__":
    print("=== 🚀 השרת רץ על http://localhost:5000 ===")
    print("=== ⚠️ וודאי ש-Outlook פתוח לפני שליחת טופס! ===")
    app.run(host='localhost', port=5000, debug=True)