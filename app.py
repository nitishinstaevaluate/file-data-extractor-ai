from flask import Flask, jsonify, request, send_file, render_template
import logging
from logging.handlers import TimedRotatingFileHandler
import os
import warnings
from datetime import datetime
from config import Config
from api_client import OpenAPIClient, AnthropicClient
from excel_processor import ExcelProcessor
from metadata_cache import MetadataCache
from werkzeug.utils import secure_filename
from data_normalizer import DataNormalizer

# Silence noisy openpyxl defined-name warnings like:
# "Print area cannot be set to Defined name: None."
warnings.filterwarnings(
    "ignore",
    category=UserWarning,
    module="openpyxl",
    message=r"Print area cannot be set to Defined name: .*",
)

app = Flask(__name__)

# Create directories if they don't exist
for d in ("logs", "uploads", "templates", "document", "uploads/normalized", "debug", "cache"):
    if not os.path.exists(d):
        os.makedirs(d)

# Configure logging
def setup_logging():
    logger = logging.getLogger()
    logger.setLevel(logging.INFO)
    formatter = logging.Formatter("%(asctime)s - %(name)s - %(levelname)s - %(message)s")
    log_file = os.path.join("logs", "app.log")
    file_handler = TimedRotatingFileHandler(
        log_file, when="midnight", interval=1, backupCount=30, encoding="utf-8"
    )
    file_handler.setLevel(logging.INFO)
    file_handler.setFormatter(formatter)
    console_handler = logging.StreamHandler()
    console_handler.setLevel(logging.INFO)
    console_handler.setFormatter(formatter)

    # Avoid duplicate handlers when reloading in debug
    if not logger.handlers:
        logger.addHandler(file_handler)
        logger.addHandler(console_handler)
    return logger

# Setup logging
logger = setup_logging()

# Initialize API clients
try:
    openai_client = OpenAPIClient()
    logger.info(f"OpenAI client initialized successfully (provider: {Config.OPENAI_PROVIDER})")
except ValueError as e:
    logger.warning(f"OpenAI client not initialized: {e}")
    openai_client = None

try:
    anthropic_client = AnthropicClient()
    logger.info("Anthropic client initialized successfully")
except ValueError as e:
    logger.warning(f"Anthropic client not initialized: {e}")
    anthropic_client = None

# Initialize Excel processor and metadata cache
try:
    excel_processor = ExcelProcessor()
    logger.info("Excel processor initialized successfully")
except Exception as e:
    logger.warning(f"Excel processor not initialized: {e}")
    excel_processor = None
meta_cache = MetadataCache()

# Data normalizer instance
normalizer = DataNormalizer()

# File upload configuration
ALLOWED_EXTENSIONS = {"xlsx", "xls", "pdf"}
MAX_FILE_SIZE = 16 * 1024 * 1024  # 16MB

def allowed_file(filename: str) -> bool:
    """Check if file extension is allowed"""
    return "." in filename and filename.rsplit(".", 1)[1].lower() in ALLOWED_EXTENSIONS

def _make_safe_xlsx_name(name: str, fallback: str) -> str:
    """
    Sanitize a desired output file name, ensure .xlsx extension, and fall back if needed.
    """
    name = (name or "").strip()
    if not name:
        return fallback
    if not name.lower().endswith(".xlsx"):
        name += ".xlsx"
    safe = secure_filename(name)
    return safe or fallback

def _ensure_unique_path(base_dir: str, filename: str) -> str:
    """
    Ensure the output path does not overwrite an existing file by appending a timestamp if necessary.
    """
    path = os.path.join(base_dir, filename)
    if not os.path.exists(path):
        return path
    stem, ext = os.path.splitext(filename)
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    return os.path.join(base_dir, f"{stem}_{ts}{ext}")

@app.route("/")
def index():
    """Serve the upload form"""
    return render_template("upload.html")

@app.route("/health", methods=["GET"])
def health_check():
    logger.info("Health check endpoint accessed")
    return jsonify({"message": "project running"}), 200

@app.route("/api/upload/excel", methods=["POST"])
def upload_excel():
    """
    Endpoint to upload and process Excel/PDF files using the built-in template on disk.
    For Excel files, a normalized copy is created before processing.
    For PDFs, the file is passed through (ExcelProcessor handles PDF logic).
    Optional form field: output_name -> desired output XLSX filename.
    """
    if not excel_processor:
        return jsonify({"error": "Excel processor not available"}), 500

    try:
        if "file" not in request.files:
            return jsonify({"error": "No file provided"}), 400
        file = request.files["file"]
        if file.filename == "":
            return jsonify({"error": "No file selected"}), 400
        if not allowed_file(file.filename):
            return jsonify({"error": "Invalid file type. Only .xlsx, .xls, .pdf files are allowed"}), 400

        # Optional custom output name (form field)
        desired_output_name = request.form.get("output_name", "").strip()

        # Check file size
        file.seek(0, os.SEEK_END)
        file_size = file.tell()
        file.seek(0)
        if file_size > MAX_FILE_SIZE:
            return jsonify({"error": "File too large. Maximum size is 16MB"}), 400

        filename = secure_filename(file.filename)
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        uploaded_filename = f"{timestamp}_{filename}"
        uploaded_file_path = os.path.join("uploads", uploaded_filename)
        file.save(uploaded_file_path)
        logger.info(f"File uploaded: {uploaded_filename}")

        # Normalize first for Excel; for PDFs, skip excel normalization.
        ext = os.path.splitext(uploaded_file_path)[1].lower()
        if ext in (".xlsx", ".xls"):
            normalized_path = normalizer.write_normalized_copy(uploaded_file_path)
        else:
            normalized_path = uploaded_file_path
        logger.info(f"Normalized copy written: {normalized_path}")

        # Process the file (uses template_path inside ExcelProcessor)
        logger.info(f"Starting file processing: {uploaded_filename}")
        output_path = excel_processor.process_uploaded_file(normalized_path)
        output_filename = os.path.basename(output_path)

        # If caller provided a desired output name, rename the file safely
        if desired_output_name:
            safe_name = _make_safe_xlsx_name(desired_output_name, output_filename)
            final_path = _ensure_unique_path("document", safe_name)
            try:
                os.replace(output_path, final_path)
                output_path = final_path
                output_filename = os.path.basename(final_path)
            except Exception as e:
                logger.warning(f"Failed to rename output to '{safe_name}': {e}")

        # Clean up uploaded file
        try:
            os.remove(uploaded_file_path)
            logger.info(f"Cleaned up uploaded file: {uploaded_filename}")
        except Exception as e:
            logger.warning(f"Failed to clean up uploaded file: {e}")

        return jsonify(
            {
                "message": "File processed successfully",
                "output_file": output_filename,
                "download_url": f"/api/download/{output_filename}",
            }
        ), 200

    except Exception as e:
        logger.error(f"Error processing uploaded file: {str(e)}")
        return jsonify({"error": f"Processing failed: {str(e)}"}), 500

# ================= Metadata-driven Upload Flow =================

@app.route("/api/upload/source", methods=["POST"])
def upload_source_extract_metadata():
    """
    Upload source Excel/PDF, normalize if Excel, extract metadata, cache it, and return metadata_id(s).
    For PDFs, the ExcelProcessor will extract raw text for LLM ingestion.
    """
    if not excel_processor:
        return jsonify({"error": "Excel processor not available"}), 500
    files = request.files.getlist("file")
    if not files:
        return jsonify({"error": "No file provided"}), 400

    meta_ids = []
    for file in files:
        if file.filename == "":
            continue
        if not allowed_file(file.filename):
            meta_ids.append({"filename": file.filename, "error": "Invalid file type"})
            continue
        filename = secure_filename(file.filename)
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        uploaded_filename = f"{timestamp}_{filename}"
        uploaded_file_path = os.path.join("uploads", uploaded_filename)
        try:
            file.save(uploaded_file_path)
            ext = os.path.splitext(uploaded_file_path)[1].lower()
            if ext in (".xlsx", ".xls"):
                normalized_path = normalizer.write_normalized_copy(uploaded_file_path)
            else:
                normalized_path = uploaded_file_path

            source_meta = excel_processor.extract_source_metadata(normalized_path)
            source_meta["original_file_path"] = uploaded_file_path
            source_meta["normalized_file_path"] = normalized_path
            meta_id = meta_cache.save("source", source_meta, source_path=normalized_path)
            meta_ids.append({"filename": filename, "metadata_id": meta_id})
        except Exception as e:
            meta_ids.append({"filename": filename, "error": str(e)})

    return jsonify({"message": "Source metadata extracted", "items": meta_ids}), 200

@app.route("/api/upload/template", methods=["POST"])
def upload_template_analyze():
    """Upload a template Excel, analyze structure, cache it, and return a template_id."""
    if not excel_processor:
        return jsonify({"error": "Excel processor not available"}), 500
    if "file" not in request.files:
        return jsonify({"error": "No file provided"}), 400
    file = request.files["file"]
    if file.filename == "":
        return jsonify({"error": "No file selected"}), 400
    # Templates must be Excel files only
    ext = os.path.splitext(file.filename)[1].lower()
    if ext not in (".xlsx", ".xls"):
        return jsonify({"error": "Invalid template type. Only .xlsx or .xls allowed"}), 400

    filename = secure_filename(file.filename)
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    uploaded_filename = f"{timestamp}_{filename}"
    uploaded_file_path = os.path.join("uploads", uploaded_filename)
    file.save(uploaded_file_path)

    # Analyze and cache template
    template_meta = excel_processor.analyze_template_file(uploaded_file_path)
    template_id = meta_cache.save("template", template_meta, source_path=uploaded_file_path)

    return jsonify(
        {
            "message": "Template analyzed",
            "template_id": template_id,
            "sheets": list(template_meta.get("sheets", {}).keys()),
        }
    ), 200

@app.route("/api/map", methods=["POST"])
def map_cached_source_to_template():
    """
    Perform LLM mapping using cached source and template metadata, then return an output file and metrics.
    Accepts:
      - metadata_id: string or list of strings
      - template_id: string
      - output_name: optional string to name the output file(s)
        * If a single metadata_id is provided, the output_name will be used as-is (sanitized, .xlsx appended if needed).
        * If multiple metadata_ids are provided, files will be named with an index suffix: <output_name>_1.xlsx, _2.xlsx, etc.
    """
    if not excel_processor:
        return jsonify({"error": "Excel processor not available"}), 500
    data = request.get_json() or {}
    template_id = data.get("template_id")
    source_ids = data.get("metadata_id")
    desired_output_name = (data.get("output_name") or "").strip()

    if isinstance(source_ids, str):
        source_ids = [source_ids]
    source_ids = [sid for sid in (source_ids or []) if sid]
    if not source_ids or not template_id:
        return jsonify({"error": "metadata_id (string or list) and template_id are required"}), 400

    try:
        template_entry = meta_cache.load(template_id)
    except FileNotFoundError as e:
        return jsonify({"error": str(e)}), 404

    tpl_payload = template_entry.get("payload", {})
    results = []

    for idx, sid in enumerate(source_ids, start=1):
        try:
            source_entry = meta_cache.load(sid)
        except FileNotFoundError as e:
            results.append({"metadata_id": sid, "error": str(e)})
            continue
        try:
            mapping = excel_processor.map_with_llm_from_metadata(
                source_meta=source_entry.get("payload", {}),
                template_meta=tpl_payload,
            )
            os.makedirs("document", exist_ok=True)

            # Determine output filename with optional custom naming
            if desired_output_name:
                if len(source_ids) == 1:
                    base_name = _make_safe_xlsx_name(desired_output_name, f"mapped_{sid}.xlsx")
                else:
                    # multiple sources: append index
                    base_name = _make_safe_xlsx_name(f"{desired_output_name}_{idx}", f"mapped_{sid}.xlsx")
            else:
                base_name = f"mapped_{sid}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"

            output_path = _ensure_unique_path("document", base_name)

            excel_processor.write_output_from_mapping(
                template_path=tpl_payload.get("file_path"),
                mapping=mapping,
                output_path=output_path,
            )
            map_id = meta_cache.save("mapping", mapping)
            metrics = mapping.get("_metrics", {})
            results.append(
                {
                    "metadata_id": sid,
                    "mapping_id": map_id,
                    "output_file": os.path.basename(output_path),
                    "download_url": f"/api/download/{os.path.basename(output_path)}",
                    "metrics": metrics,
                    "debug": mapping.get("_debug", {}),
                }
            )
        except Exception as e:
            results.append({"metadata_id": sid, "error": f"mapping_failed: {str(e)}"})

    return jsonify({"message": "Mapping completed", "items": results}), 200

@app.route("/api/download/<filename>", methods=["GET"])
def download_file(filename: str):
    try:
        file_path = os.path.join("document", filename)
        if not os.path.exists(file_path):
            return jsonify({"error": "File not found"}), 404
        logger.info(f"File downloaded: {filename}")
        return send_file(file_path, as_attachment=True, download_name=filename)
    except Exception as e:
        logger.error(f"Error downloading file: {str(e)}")
        return jsonify({"error": "Download failed"}), 500

@app.route("/api/openai/chat", methods=["POST"])
def openai_chat():
    if not openai_client:
        return jsonify({"error": "OpenAI API key not configured"}), 500
    try:
        data = request.get_json()
        if not data or "messages" not in data:
            return jsonify({"error": "Messages are required"}), 400
        messages = data["messages"]
        temperature = data.get("temperature", 0.7)
        max_tokens = data.get("max_tokens", 1000)
        logger.info(
            f"Making OpenAI chat request with {len(messages)} messages (provider: {Config.OPENAI_PROVIDER})"
        )
        response = openai_client.make_chat_completion(
            messages=messages, temperature=temperature, max_tokens=max_tokens
        )
        return jsonify(response), 200
    except Exception as e:
        logger.error(f"OpenAI chat request failed: {str(e)}")
        return jsonify({"error": str(e)}), 500

@app.route("/api/anthropic/chat", methods=["POST"])
def anthropic_chat():
    if not anthropic_client:
        return jsonify({"error": "Anthropic API key not configured"}), 500
    try:
        data = request.get_json()
        if not data or "messages" not in data:
            return jsonify({"error": "Messages are required"}), 400
        messages = data["messages"]
        model = data.get("model", "claude-3-sonnet-20240229")
        max_tokens = data.get("max_tokens", 1000)
        logger.info(f"Making Anthropic chat request with {len(messages)} messages")
        response = anthropic_client.make_message(
            messages=messages, model=model, max_tokens=max_tokens
        )
        return jsonify(response), 200
    except Exception as e:
        logger.error(f"Anthropic chat request failed: {str(e)}")
        return jsonify({"error": str(e)}), 500

@app.route("/api/status", methods=["GET"])
def api_status():
    status = {
        "openai_configured": openai_client is not None,
        "openai_provider": Config.OPENAI_PROVIDER,
        "anthropic_configured": anthropic_client is not None,
        "excel_processor_configured": excel_processor is not None,
        "missing_keys": Config.validate_api_keys(),
    }
    if Config.OPENAI_PROVIDER == "azure":
        status["azure_config"] = {
            "endpoint": Config.AZURE_OPENAI_ENDPOINT,
            "deployment": Config.AZURE_OPENAI_DEPLOYMENT,
            "api_version": Config.AZURE_OPENAI_API_VERSION,
        }
    else:
        status["openai_config"] = {
            "api_base": Config.OPENAI_API_BASE,
            "model": Config.OPENAI_MODEL,
        }
    return jsonify(status), 200

@app.before_request
def log_request():
    logger.info(f"Request: {request.method} {request.url} from {request.remote_addr}")

@app.after_request
def log_response(response):
    logger.info(f"Response: {response.status_code} for {request.method} {request.url}")
    return response

if __name__ == "__main__":
    logger.info("Starting Flask application")
    app.run(debug=True, host="0.0.0.0", port=5001)