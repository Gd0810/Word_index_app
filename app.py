from flask import Flask, render_template, request, send_file, jsonify, flash, redirect, url_for
from werkzeug.utils import secure_filename
import os
from utils.docx_parser import extract_headings
from utils.index_generator import generate_index_docx, generate_index_pdf

app = Flask(__name__)
app.secret_key = "word_index_secret_key"

UPLOAD_FOLDER = os.path.join(os.path.dirname(__file__), "uploads")
OUTPUT_FOLDER = os.path.join(os.path.dirname(__file__), "outputs")
ALLOWED_EXTENSIONS = {"docx"}

app.config["UPLOAD_FOLDER"] = UPLOAD_FOLDER
app.config["OUTPUT_FOLDER"] = OUTPUT_FOLDER
app.config["MAX_CONTENT_LENGTH"] = 20 * 1024 * 1024  # 20MB max


def allowed_file(filename):
    return "." in filename and filename.rsplit(".", 1)[1].lower() in ALLOWED_EXTENSIONS


@app.route("/")
def index():
    return render_template("index.html")


@app.route("/upload", methods=["POST"])
def upload():
    if "file" not in request.files:
        return jsonify({"error": "No file provided"}), 400

    file = request.files["file"]
    if file.filename == "":
        return jsonify({"error": "No file selected"}), 400

    if not allowed_file(file.filename):
        return jsonify({"error": "Only .docx files are supported"}), 400

    filename = secure_filename(file.filename)
    filepath = os.path.join(app.config["UPLOAD_FOLDER"], filename)
    file.save(filepath)

    try:
        headings = extract_headings(filepath)
        if not headings:
            return jsonify({"error": "No headings found in document. Make sure your document uses Word heading styles (Heading 1, Heading 2, etc.)"}), 400

        return jsonify({
            "success": True,
            "filename": filename,
            "headings": headings,
            "original_name": file.filename
        })
    except Exception as e:
        return jsonify({"error": f"Failed to parse document: {str(e)}"}), 500


@app.route("/generate", methods=["POST"])
def generate():
    data = request.get_json()
    filename = data.get("filename")
    headings = data.get("headings")
    output_format = data.get("format", "docx")
    title = data.get("title", "Table of Contents")

    if not filename or not headings:
        return jsonify({"error": "Missing data"}), 400

    try:
        base_name = os.path.splitext(filename)[0]

        if output_format == "pdf":
            out_filename = f"{base_name}_index.pdf"
            out_path = os.path.join(app.config["OUTPUT_FOLDER"], out_filename)
            generate_index_pdf(headings, out_path, title)
        else:
            out_filename = f"{base_name}_index.docx"
            out_path = os.path.join(app.config["OUTPUT_FOLDER"], out_filename)
            generate_index_docx(headings, out_path, title)

        return jsonify({"success": True, "download_file": out_filename})
    except Exception as e:
        return jsonify({"error": f"Failed to generate index: {str(e)}"}), 500


@app.route("/download/<filename>")
def download(filename):
    filename = secure_filename(filename)
    file_path = os.path.join(app.config["OUTPUT_FOLDER"], filename)
    if not os.path.exists(file_path):
        return "File not found", 404
    return send_file(file_path, as_attachment=True, download_name=filename)


if __name__ == "__main__":
    os.makedirs(UPLOAD_FOLDER, exist_ok=True)
    os.makedirs(OUTPUT_FOLDER, exist_ok=True)
    app.run(debug=True, port=5000)
