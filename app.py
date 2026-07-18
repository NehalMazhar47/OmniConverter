from flask import Flask, render_template, request, jsonify, send_from_directory, url_for
import os
from werkzeug.utils import secure_filename
from config import *
from converters.converter import convert_file

app = Flask(__name__)

app.secret_key = SECRET_KEY

app.config["UPLOAD_FOLDER"] = UPLOAD_FOLDER
app.config["CONVERTED_FOLDER"] = CONVERTED_FOLDER
app.config["MAX_CONTENT_LENGTH"] = MAX_CONTENT_LENGTH

os.makedirs(UPLOAD_FOLDER, exist_ok=True)
os.makedirs(CONVERTED_FOLDER, exist_ok=True)

@app.route("/")
def home():
    return render_template("index.html")

@app.route("/convert", methods=["POST"])
def convert():
    if "file" not in request.files:
        return jsonify({"error": "No file uploaded"}), 400
    
    file = request.files["file"]
    if file.filename == "":
        return jsonify({"error": "No selected file"}), 400
        
    to_format = request.form.get("toFormat")
    if not to_format:
        return jsonify({"error": "No target format specified"}), 400
        
    filename = secure_filename(file.filename)
    from_ext = filename.split(".")[-1].lower() if "." in filename else ""
    if not from_ext:
        return jsonify({"error": "File does not have an extension"}), 400
        
    # Save the input file to the upload folder
    input_path = os.path.join(app.config["UPLOAD_FOLDER"], filename)
    file.save(input_path)
    
    # Generate unique output filename
    base_name = os.path.splitext(filename)[0]
    out_filename = f"{base_name}_converted.{to_format.lower()}"
    output_path = os.path.join(app.config["CONVERTED_FOLDER"], out_filename)
    
    try:
        convert_file(input_path, output_path, from_ext, to_format)
        download_url = url_for("download_file", filename=out_filename)
        return jsonify({"success": True, "download_url": download_url})
    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({"error": str(e)}), 500

@app.route("/download/<filename>")
def download_file(filename):
    return send_from_directory(app.config["CONVERTED_FOLDER"], filename, as_attachment=True)

if __name__ == "__main__":
    app.run(debug=True)