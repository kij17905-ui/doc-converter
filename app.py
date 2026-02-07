from flask import Flask, request, render_template_string, redirect, url_for, flash
import os
import threading
import pythoncom
import win32com.client as win32
import smtplib
from email.message import EmailMessage
from email.utils import formataddr

# Flask app
app = Flask(__name__)
app.secret_key = "any_secret_key"  # required for flash messages

# Upload folder
UPLOAD_FOLDER = "uploads"
os.makedirs(UPLOAD_FOLDER, exist_ok=True)

# HTML page with styling
HTML_PAGE = """<html>
<head>
<style>
body { font-family: Arial, sans-serif; background-color: #f0f2f5; padding: 40px; }
h2 { color: #333; }
form { background: #fff; padding: 20px; border-radius: 8px; box-shadow: 0 2px 6px rgba(0,0,0,0.2); width: 400px; }
input[type=file], input[type=email], input[type=submit] { width: 100%; padding: 8px; margin: 10px 0; }
input[type=submit] { background-color: #4CAF50; color: white; border: none; cursor: pointer; }
input[type=submit]:hover { background-color: #45a049; }
ul { color: green; }
</style>
</head>
<body>
<h2>Document to PDF Converter</h2>

{% with messages = get_flashed_messages() %}
  {% if messages %}
    <ul>
    {% for message in messages %}
      <li>{{ message }}</li>
    {% endfor %}
    </ul>
  {% endif %}
{% endwith %}

<form method="POST" enctype="multipart/form-data">
    Upload Word or Excel (multiple allowed):<br><br>
    <input type="file" name="file" multiple required><br><br>
    Recipient Email:<br><br>
    <input type="email" name="email" required><br><br>
    <input type="submit" value="Convert and Send">
</form>
</body>
</html>
"""

# Excel conversion
def convert_excel_to_pdf(input_path, output_path):
    def run_excel():
        pythoncom.CoInitialize()
        excel = win32.Dispatch("Excel.Application")
        wb = excel.Workbooks.Open(input_path)
        wb.ExportAsFixedFormat(0, output_path)
        wb.Close(False)
        excel.Quit()
    t = threading.Thread(target=run_excel)
    t.start()
    t.join()
    return output_path

# Word conversion
def convert_word_to_pdf(input_path, output_path):
    def run_word():
        pythoncom.CoInitialize()
        word = win32.Dispatch("Word.Application")
        doc = word.Documents.Open(input_path)
        doc.SaveAs(output_path, FileFormat=17)  # 17 = PDF
        doc.Close(False)
        word.Quit()
    t = threading.Thread(target=run_word)
    t.start()
    t.join()
    return output_path

# Send email
def send_email(receiver, pdf_path):
    sender = "louismccarthy16@gmail.com"
    password = "pytjlnpqcioxwvns"  # Your Gmail App Password

    msg = EmailMessage()
    msg["Subject"] = "Your PDF File"
    # Friendly name for sender so it shows in Gmail
    msg["From"] = formataddr(("Louis McCarthy", sender))
    msg["To"] = receiver
    msg.set_content("Attached is your converted PDF.")

    with open(pdf_path, "rb") as f:
        msg.add_attachment(
            f.read(),
            maintype="application",
            subtype="pdf",
            filename=os.path.basename(pdf_path)
        )

    with smtplib.SMTP_SSL("smtp.gmail.com", 465) as smtp:
        smtp.login(sender, password)
        smtp.send_message(msg)

# Flask route
@app.route("/", methods=["GET", "POST"])
def index():
    if request.method == "POST":
        files = request.files.getlist("file")
        email = request.form["email"]

        for file in files:
            if file:
                filepath = os.path.join(UPLOAD_FOLDER, file.filename)
                file.save(filepath)
                pdf_path = os.path.join(UPLOAD_FOLDER, os.path.splitext(file.filename)[0] + ".pdf")
                pdf_path = os.path.abspath(pdf_path)

                if filepath.endswith(".docx"):
                    pdf_path = convert_word_to_pdf(os.path.abspath(filepath), pdf_path)
                elif filepath.endswith(".xlsx"):
                    pdf_path = convert_excel_to_pdf(os.path.abspath(filepath), pdf_path)
                else:
                    continue  # skip unsupported files

                send_email(email, pdf_path)

        flash(f"PDF(s) sent to {email}")
        return redirect(url_for("index"))

    return render_template_string(HTML_PAGE)

# Run app
if __name__ == "__main__":
    app.run(debug=True)
