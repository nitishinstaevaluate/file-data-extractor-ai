from flask import Flask, jsonify, request, send_file, render_template
import logging
from logging.handlers import TimedRotatingFileHandler
import os
import warnings
from datetime import datetime
from config import Config
from api_client import OpenAPIClient, AnthropicClient
from azure_filler import azure_fill_with_llm
from werkzeug.utils import secure_filename
from typing import List
try:
    from data_normalizer import DataNormalizer
except Exception:
    DataNormalizer = None  # In simplified mode, we won't need normalization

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
for d in ("logs", "uploads", "templates", "document"):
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

excel_processor = None  # Removed in simplified flow
meta_cache = None
normalizer = DataNormalizer() if DataNormalizer else None

# File upload configuration
ALLOWED_EXTENSIONS = {"xlsx", "xls", "csv", "pdf", "txt", "md", "rtf", "json", "html", "htm"}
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
    """Serve the simplified upload form"""
    return render_template("upload.html")

@app.route("/ui/fill")
def ui_fill():
    return render_template("upload.html")

@app.route("/health", methods=["GET"])
def health_check():
    logger.info("Health check endpoint accessed")
    return jsonify({"message": "project running"}), 200

@app.route("/api/fill-template", methods=["POST"])
def fill_template():
    """
    Simplified endpoint: Accepts one or more source files (Excel/PDF/TXT/CSV) and a template Excel, sends both to OpenAI
    with Code Interpreter to fill BS/P&L/Cash Flow using template formulas and source values,
    and returns the generated Excel workbook.
    """
    if not openai_client:
        return jsonify({"error": "OpenAI not configured"}), 500

    try:
        if "template" not in request.files:
            return jsonify({"error": "'template' Excel file is required"}), 400
        tpl = request.files["template"]
        # Accept multiple sources via input name="sources" or singular "source"
        src_files = request.files.getlist("sources") or ([request.files.get("source")] if request.files.get("source") else [])
        if not src_files:
            return jsonify({"error": "At least one source file is required (sources[])"}), 400
        if tpl.filename == "":
            return jsonify({"error": "Empty template filename"}), 400
        if not allowed_file(tpl.filename):
            return jsonify({"error": "Template must be Excel (.xlsx/.xls)"}), 400

        # Optional output name
        desired_output_name = (request.form.get("output_name") or "").strip()

        # Size checks
        for up in ([tpl] + src_files):
            up.seek(0, os.SEEK_END)
            size = up.tell()
            up.seek(0)
            if size > MAX_FILE_SIZE:
                return jsonify({"error": f"File too large: {up.filename}"}), 400

        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        tpl_name = secure_filename(f"{ts}_tpl_{tpl.filename}")
        tpl_path = os.path.join("uploads", tpl_name)
        tpl.save(tpl_path)
        src_paths: List[str] = []
        for idx, s in enumerate(src_files, start=1):
            if not s or s.filename == "":
                continue
            if not allowed_file(s.filename):
                return jsonify({"error": f"Unsupported file type: {s.filename}"}), 400
            s_name = secure_filename(f"{ts}_src{idx}_{s.filename}")
            s_path = os.path.join("uploads", s_name)
            s.save(s_path)
            src_paths.append(s_path)
        logger.info(f"Uploaded template={tpl_name}, sources={len(src_paths)}")

        try:
            if Config.OPENAI_PROVIDER == "openai":
                # For openai path, attach only Excel sources (Code Interpreter handles files directly).
                # We'll pick the first Excel-like source as primary; others will still be attached implicitly via instructions if needed later.
                excel_sources = [p for p in src_paths if os.path.splitext(p)[1].lower() in (".xlsx", ".xls")]
                primary_src = excel_sources[0] if excel_sources else src_paths[0]
                extra_paths = [p for p in src_paths if p != primary_src]
                data = openai_client.fill_template_with_code_interpreter(source_path=primary_src, template_path=tpl_path, extra_paths=extra_paths)
                # Persist output
                os.makedirs("document", exist_ok=True)
                base_default = f"filled_{ts}.xlsx"
                safe_name = _make_safe_xlsx_name(desired_output_name, base_default)
                out_path = _ensure_unique_path("document", safe_name)
                with open(out_path, "wb") as f:
                    f.write(data)
            else:
                # Azure fallback: produce JSON mapping and write to template locally
                base_default = f"filled_{ts}.xlsx"
                safe_name = _make_safe_xlsx_name(desired_output_name, base_default)
                out_path = _ensure_unique_path("document", safe_name)
                out_path = azure_fill_with_llm(source_path=src_paths[0], template_path=tpl_path, openai_client=openai_client, output_path=out_path, additional_sources=src_paths[1:])
        finally:
            # keep uploads for debugging for now; could be cleaned later
            pass

        return jsonify({
            "message": "Template filled",
            "output_file": os.path.basename(out_path),
            "download_url": f"/api/download/{os.path.basename(out_path)}",
        }), 200
    except Exception as e:
        logger.exception("fill_template failed")
        return jsonify({"error": str(e)}), 500

## Removed metadata-driven routes in simplified flow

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
    "excel_processor_configured": False,
        "missing_keys": Config.validate_api_keys(),
    "supports_code_interpreter": Config.OPENAI_PROVIDER == "openai",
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