from flask import Flask, render_template, request, send_file, jsonify
from flask_cors import CORS
import os
from werkzeug.utils import secure_filename
from utils.converters import convert_file
import mimetypes
from io import BytesIO
import traceback
import logging
from datetime import datetime

app = Flask(__name__)
CORS(app, resources={r"/*": {"origins": "*"}})

# Configuration
app.config["UPLOAD_FOLDER"] = "uploads"
app.config["MAX_CONTENT_LENGTH"] = 50 * 1024 * 1024  # 50MB
app.config["ALLOWED_EXTENSIONS"] = {
    "pdf",
    "docx",
    "doc",
    "txt",
    "html",
    "xlsx",
    "xls",
    "csv",
    "json",
    "jpg",
    "jpeg",
    "png",
    "webp",
    "bmp",
}

# Setup logging
logging.basicConfig(
    level=logging.INFO, format="%(asctime)s - %(levelname)s - %(message)s"
)
logger = logging.getLogger(__name__)

os.makedirs(app.config["UPLOAD_FOLDER"], exist_ok=True)


def allowed_file(filename):
    return (
        "." in filename
        and filename.rsplit(".", 1)[1].lower() in app.config["ALLOWED_EXTENSIONS"]
    )


@app.route("/")
def index():
    return render_template("index.html")


@app.route("/detect", methods=["POST"])
def detect_file():
    try:
        if "file" not in request.files:
            return jsonify({"error": "No file provided"}), 400

        file = request.files["file"]

        if file.filename == "":
            return jsonify({"error": "No file selected"}), 400

        if not allowed_file(file.filename):
            return jsonify({"error": "File type not supported"}), 400

        filename = secure_filename(file.filename)
        ext = os.path.splitext(filename)[1].lower()

        format_map = {
            ".pdf": ["txt", "docx", "html"],
            ".docx": ["pdf", "txt", "html"],
            ".doc": ["pdf", "txt", "html"],
            ".txt": ["pdf", "docx", "html"],
            ".html": ["pdf", "txt", "docx"],
            ".xlsx": ["csv", "json", "pdf"],
            ".xls": ["csv", "json", "pdf"],
            ".csv": ["xlsx", "json", "pdf"],
            ".json": ["csv", "xlsx", "pdf"],
            ".jpg": ["png", "pdf", "webp", "bmp"],
            ".jpeg": ["png", "pdf", "webp", "bmp"],
            ".png": ["jpg", "pdf", "webp", "bmp"],
            ".webp": ["jpg", "png", "pdf", "bmp"],
            ".bmp": ["jpg", "png", "pdf", "webp"],
        }

        formats = format_map.get(ext, [])

        logger.info(f"Detected file: {filename}, formats available: {formats}")

        return jsonify(
            {
                "filename": filename,
                "extension": ext,
                "formats": formats,
                "size": file.content_length,
            }
        )

    except Exception as e:
        logger.error(f"Detection error: {str(e)}")
        return jsonify({"error": "Failed to detect file format"}), 500


@app.route("/convert", methods=["POST"])
def convert():
    filepath = None
    output_path = None

    try:
        if "file" not in request.files:
            return jsonify({"error": "No file uploaded"}), 400

        file = request.files["file"]
        target_format = request.form.get("format")

        if not target_format:
            return jsonify({"error": "No target format specified"}), 400

        if not allowed_file(file.filename):
            return jsonify({"error": "File type not supported"}), 400

        filename = secure_filename(file.filename)
        filepath = os.path.join(
            app.config["UPLOAD_FOLDER"], f"{datetime.now().timestamp()}_{filename}"
        )

        logger.info(f"Converting {filename} to {target_format}")

        file.save(filepath)

        if not os.path.exists(filepath) or os.path.getsize(filepath) == 0:
            return jsonify({"error": "File upload failed or file is empty"}), 400

        input_size = os.path.getsize(filepath)
        logger.info(f"Input file size: {input_size} bytes")

        # Convert the file
        output_path = convert_file(filepath, target_format)

        if not os.path.exists(output_path):
            return jsonify({"error": "Conversion failed: Output file not created"}), 500

        output_size = os.path.getsize(output_path)
        logger.info(f"Output file size: {output_size} bytes")

        if output_size == 0:
            return (
                jsonify(
                    {
                        "error": "Conversion produced empty file. Possible reasons:\n"
                        "• PDF contains only scanned images (requires OCR)\n"
                        "• PDF is encrypted or password-protected\n"
                        "• Source file is corrupted or empty"
                    }
                ),
                500,
            )

        # Read file into memory BEFORE cleanup
        with open(output_path, "rb") as f:
            file_data = BytesIO(f.read())

        # Now cleanup files
        try:
            if filepath and os.path.exists(filepath):
                os.remove(filepath)
                logger.info(f"Cleaned up input: {filepath}")
        except Exception as e:
            logger.warning(f"Failed to remove input file: {e}")

        try:
            if output_path and os.path.exists(output_path):
                os.remove(output_path)
                logger.info(f"Cleaned up output: {output_path}")
        except Exception as e:
            logger.warning(f"Failed to remove output file: {e}")

        # Generate output filename
        base_name = os.path.splitext(filename)[0]
        output_filename = f"{base_name}.{target_format}"

        # Determine MIME type
        mime_type = (
            mimetypes.guess_type(output_filename)[0] or "application/octet-stream"
        )

        logger.info(
            f"Sending file: {output_filename} ({len(file_data.getvalue())} bytes)"
        )

        # Seek to beginning of BytesIO
        file_data.seek(0)

        return send_file(
            file_data,
            mimetype=mime_type,
            as_attachment=True,
            download_name=output_filename,
        )

    except Exception as e:
        error_msg = str(e)
        logger.error(f"Conversion error: {error_msg}")
        logger.error(traceback.format_exc())

        # Cleanup on error
        try:
            if filepath and os.path.exists(filepath):
                os.remove(filepath)
            if output_path and os.path.exists(output_path):
                os.remove(output_path)
        except:
            pass

        if (
            "No text could be extracted" in error_msg
            or "No extractable text" in error_msg
        ):
            return (
                jsonify(
                    {
                        "error": "Cannot extract text from PDF:\n"
                        "• PDF may contain scanned images (needs OCR)\n"
                        "• PDF may be encrypted or protected\n"
                        "• PDF uses unsupported encoding\n"
                        "• Try selecting text in the PDF first"
                    }
                ),
                500,
            )
        elif "empty" in error_msg.lower():
            return jsonify({"error": "Source file is empty or has no content"}), 500
        else:
            return jsonify({"error": f"Conversion failed: {error_msg}"}), 500


@app.errorhandler(413)
def too_large(e):
    return jsonify({"error": "File too large. Maximum size is 50MB"}), 413


@app.errorhandler(500)
def internal_error(e):
    logger.error(f"Internal server error: {str(e)}")
    return jsonify({"error": "Internal server error"}), 500


if __name__ == "__main__":
    port = int(os.environ.get("PORT", 5007))
    app.run(debug=True, host="0.0.0.0", port=port)
