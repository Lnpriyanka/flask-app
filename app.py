from flask import Flask, render_template, request, send_from_directory, jsonify
import os
import pandas as pd
import requests
from openpyxl import Workbook
from datetime import datetime

app = Flask(__name__)
UPLOAD_FOLDER = "uploads"
OUTPUT_FOLDER = "outputs"

os.makedirs(UPLOAD_FOLDER, exist_ok=True)
os.makedirs(OUTPUT_FOLDER, exist_ok=True)

# Homepage
@app.route("/")
def index():
    return render_template("index.html")

# Upload & Process CSV
@app.route("/process", methods=["POST"])
def process():
    file = request.files["file"]
    if not file:
        return jsonify({"error": "No file uploaded"}), 400

    filepath = os.path.join(UPLOAD_FOLDER, file.filename)
    file.save(filepath)

    df = pd.read_csv(filepath)
    user_ids = df['UID'].unique().tolist()

    # Create Excel
    wb = Workbook()
    ws = wb.active
    ws.title = "User Metadata"
    headers = ["User ID", "Display Name", "First Name", "Last Name", "Email", "Gender", "DOB", "College"]
    ws.append(headers)

    base_url = "https://sso-dev.tpml.in/auth/get-user-metadata?userId="
    for uid in user_ids:
        url = base_url + str(uid)
        response = requests.get(url)

        if response.status_code == 200:
            data = response.json().get("metadata", {})
            row = [
                uid,
                data.get("displayName", "N/A"),
                data.get("first_name", "N/A"),
                data.get("last_name", "N/A"),
                data.get("dh", {}).get("newsLetter", {}).get("email", "N/A"),
                data.get("gender", "N/A"),
                f'{data.get("dob", {}).get("day", "N/A")}-{data.get("dob", {}).get("month", "N/A")}-{data.get("dob", {}).get("year", "N/A")}',
                data.get("college", "N/A"),
            ]
            ws.append(row)
        else:
            ws.append([uid, "Failed to retrieve data", "", "", "", "", "", ""])

    output_file = f"user_metadata_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
    output_path = os.path.join(OUTPUT_FOLDER, output_file)
    wb.save(output_path)

    return jsonify({"download_url": f"/download/{output_file}"})

# Download endpoint
@app.route("/download/<filename>")
def download(filename):
    return send_from_directory(OUTPUT_FOLDER, filename, as_attachment=True)

if __name__ == "__main__":
    import os
    port = int(os.environ.get("PORT", 10000))  # Render sets PORT automatically
    app.run(debug=False, host="0.0.0.0", port=port)
