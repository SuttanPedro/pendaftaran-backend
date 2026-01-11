from flask import Flask, request, jsonify, send_file
from flask_cors import CORS
import openpyxl
import os

app = Flask(__name__)
CORS(app)

DATA_DIR = "data"
FILE_PATH = os.path.join(DATA_DIR, "pendaftar.xlsx")

if not os.path.exists(DATA_DIR):
    os.makedirs(DATA_DIR)

if not os.path.exists(FILE_PATH):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["Nama", "Email", "No HP", "Instansi"])
    wb.save(FILE_PATH)

@app.route("/daftar", methods=["POST"])
def daftar():
    data = request.json
    nama = data.get("nama")
    email = data.get("email")
    no_hp = data.get("no_hp")
    instansi = data.get("instansi")

    if not all([nama, email, no_hp, instansi]):
        return jsonify({"status": "error"}), 400

    wb = openpyxl.load_workbook(FILE_PATH)
    ws = wb.active
    ws.append([nama, email, no_hp, instansi])
    wb.save(FILE_PATH)

    return jsonify({"status": "success"})

@app.route("/download", methods=["GET"])
def download():
    return send_file(FILE_PATH, as_attachment=True)

if __name__ == "__main__":
    app.run(host="0.0.0.0", port=5000)
