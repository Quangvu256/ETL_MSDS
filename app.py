# -*- coding: utf-8 -*-
"""
MSDS Toxicity Summary - Web Application
========================================
Flask web app cho phép upload tối đa 10 PDF MSDS,
trích xuất & tóm tắt độc tính bằng Mistral API,
matching vào PIF Excel và download kết quả.

Usage:
    python app.py
    → Open http://localhost:5000
"""

import os
import re
import sys
import json
import uuid
import time
import shutil
import logging
import threading
from pathlib import Path
from datetime import datetime

from flask import (
    Flask, render_template_string, request, jsonify,
    send_file, Response, stream_with_context
)
from werkzeug.utils import secure_filename

# Import ETL modules
from msds_etl import (
    PdfExtractor, MistralSummarizer, NameMatcher,
    ExcelWriter, MsdsResult, PifMaterial,
    MISTRAL_MODEL
)

# ─────────────────────────────────────────────
# App Config
# ─────────────────────────────────────────────
app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 50 * 1024 * 1024  # 50MB max total upload


def app_base_dir() -> Path:
    """Directory for runtime files when running from source or PyInstaller exe."""
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent


def bundled_resource(filename: str) -> Path:
    """Resolve read-only files bundled by PyInstaller."""
    if getattr(sys, "frozen", False) and hasattr(sys, "_MEIPASS"):
        return Path(sys._MEIPASS) / filename
    return Path(__file__).resolve().parent / filename


BASE_DIR = app_base_dir()
app.config["UPLOAD_FOLDER"] = BASE_DIR / "uploads"
app.config["OUTPUT_FOLDER"] = BASE_DIR / "outputs"

ALLOWED_EXTENSIONS = {".pdf"}
MAX_PDF_FILES = 10
PIF_DEFAULT = bundled_resource("pif_raw_materials_final.xlsx")

# Job storage (in-memory, single server)
jobs: dict[str, dict] = {}

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    handlers=[logging.StreamHandler(sys.stdout)],
)
log = logging.getLogger(__name__)


# ─────────────────────────────────────────────
# Helpers
# ─────────────────────────────────────────────
def ensure_dirs():
    app.config["UPLOAD_FOLDER"].mkdir(exist_ok=True)
    app.config["OUTPUT_FOLDER"].mkdir(exist_ok=True)


def allowed_file(filename: str) -> bool:
    return Path(filename).suffix.lower() in ALLOWED_EXTENSIONS


# ─────────────────────────────────────────────
# Background Job Processing
# ─────────────────────────────────────────────
def process_job(job_id: str, pdf_paths: list[str], api_key: str, pif_path: str):
    """Run ETL pipeline in background thread."""
    job = jobs[job_id]

    try:
        # ── Step 1: Extract PDF text ──
        job["status"] = "extracting"
        job["message"] = "Đang trích xuất text từ PDF..."
        job["progress"] = 5

        extractor = PdfExtractor()
        results = []
        for i, pdf_path in enumerate(pdf_paths):
            fname = Path(pdf_path).name
            job["message"] = f"Trích xuất: {fname} ({i+1}/{len(pdf_paths)})"
            job["progress"] = 5 + int(15 * (i + 1) / len(pdf_paths))

            full_text = extractor.extract_text(pdf_path)
            product_name = extractor.extract_product_name(full_text)
            synonyms = extractor.extract_synonyms(full_text)

            if not product_name:
                product_name = re.sub(
                    r"[\s_]*(MSDS|SDS|Safety\s*Data\s*Sheet).*$", "",
                    Path(pdf_path).stem, flags=re.IGNORECASE
                ).strip()

            result = MsdsResult(
                pdf_path=pdf_path,
                product_name=product_name,
                full_text=full_text,
            )
            result._synonyms = synonyms
            results.append(result)

            log.info(f"  [{job_id[:8]}] Extracted: {fname} → '{product_name}'")

        # ── Step 2: Mistral API summarize ──
        job["status"] = "summarizing"
        job["message"] = "Đang tóm tắt độc tính qua Mistral API..."
        job["progress"] = 20

        summarizer = MistralSummarizer(api_key)
        for i, r in enumerate(results):
            job["message"] = f"Tóm tắt: {r.product_name} ({i+1}/{len(results)})"
            job["progress"] = 20 + int(50 * (i + 1) / len(results))

            r.toxicity_summary = summarizer.summarize(r.product_name, r.full_text)
            log.info(f"  [{job_id[:8]}] Summarized: {r.product_name}")

            if i < len(results) - 1:
                time.sleep(1)  # Rate limiting

        # ── Step 3: Load PIF ──
        job["status"] = "matching"
        job["message"] = "Đang load dữ liệu PIF..."
        job["progress"] = 72

        materials = ExcelWriter.load_pif(Path(pif_path))

        # ── Step 4: Name matching ──
        job["message"] = f"Đang matching tên hóa chất (5 bước)..."
        job["progress"] = 75

        matcher = NameMatcher(mistral_client=summarizer)
        results = matcher.match_all(results, materials)

        # ── Step 5: Write output ──
        job["status"] = "writing"
        job["message"] = "Đang ghi file Excel kết quả..."
        job["progress"] = 90

        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        output_filename = f"pif_sds_result_{timestamp}.xlsx"
        output_path = app.config["OUTPUT_FOLDER"] / output_filename
        ExcelWriter.write_output(Path(pif_path), output_path, materials, results)

        # ── Build result summary ──
        result_rows = []
        for r in results:
            result_rows.append({
                "pdf_file": Path(r.pdf_path).name,
                "product_name": r.product_name,
                "matched_pif": r.matched_pif_name or "❌ Không tìm thấy",
                "match_step": r.match_step,
                "match_score": round(r.match_score, 2),
                "summary_preview": (r.toxicity_summary[:150] + "...") if len(r.toxicity_summary) > 150 else r.toxicity_summary,
                "full_summary": r.toxicity_summary,
            })

        matched = sum(1 for r in results if r.matched_pif_name)

        job["status"] = "done"
        job["message"] = f"✅ Hoàn thành! {matched}/{len(results)} hóa chất đã match."
        job["progress"] = 100
        job["output_file"] = output_filename
        job["results"] = result_rows

    except Exception as e:
        log.error(f"  [{job_id[:8]}] FAILED: {e}", exc_info=True)
        job["status"] = "error"
        job["message"] = f"❌ Lỗi: {str(e)}"
        job["progress"] = 0


# ─────────────────────────────────────────────
# Routes
# ─────────────────────────────────────────────
@app.route("/")
def index():
    return render_template_string(HTML_TEMPLATE)


@app.route("/api/upload", methods=["POST"])
def upload():
    """Upload PDFs + start processing."""
    ensure_dirs()

    # Validate API key
    api_key = request.form.get("api_key", "").strip()
    if not api_key:
        return jsonify({"error": "Vui lòng nhập Mistral API Key"}), 400

    # Validate PDF files
    files = request.files.getlist("pdfs")
    if not files or all(f.filename == "" for f in files):
        return jsonify({"error": "Vui lòng chọn ít nhất 1 file PDF"}), 400

    if len(files) > MAX_PDF_FILES:
        return jsonify({"error": f"Tối đa {MAX_PDF_FILES} file PDF"}), 400

    # Create job
    job_id = str(uuid.uuid4())
    job_dir = app.config["UPLOAD_FOLDER"] / job_id
    job_dir.mkdir(parents=True, exist_ok=True)

    # Save uploaded PDFs
    pdf_paths = []
    for f in files:
        if f and f.filename and allowed_file(f.filename):
            fname = secure_filename(f.filename)
            # Preserve original name for better matching
            if not fname or fname == "":
                fname = f"upload_{len(pdf_paths)}.pdf"
            fpath = job_dir / fname
            f.save(str(fpath))
            pdf_paths.append(str(fpath))

    if not pdf_paths:
        return jsonify({"error": "Không có file PDF hợp lệ"}), 400

    # Handle PIF file
    pif_file = request.files.get("pif_excel")
    if pif_file and pif_file.filename:
        pif_path = job_dir / secure_filename(pif_file.filename)
        pif_file.save(str(pif_path))
    else:
        pif_path = PIF_DEFAULT

    # Initialize job
    jobs[job_id] = {
        "status": "queued",
        "message": "Đang khởi tạo...",
        "progress": 0,
        "output_file": None,
        "results": [],
        "pdf_count": len(pdf_paths),
        "created_at": datetime.now().isoformat(),
    }

    # Start background processing
    thread = threading.Thread(
        target=process_job,
        args=(job_id, pdf_paths, api_key, str(pif_path)),
        daemon=True,
    )
    thread.start()

    return jsonify({"job_id": job_id, "pdf_count": len(pdf_paths)})


@app.route("/api/status/<job_id>")
def job_status(job_id):
    """Poll job status."""
    job = jobs.get(job_id)
    if not job:
        return jsonify({"error": "Job not found"}), 404
    return jsonify({
        "status": job["status"],
        "message": job["message"],
        "progress": job["progress"],
        "results": job.get("results", []),
        "output_file": job.get("output_file"),
    })


@app.route("/api/download/<filename>")
def download(filename):
    """Download result Excel."""
    filepath = app.config["OUTPUT_FOLDER"] / secure_filename(filename)
    if not filepath.exists():
        return jsonify({"error": "File not found"}), 404
    return send_file(str(filepath), as_attachment=True)


# ─────────────────────────────────────────────
# HTML Template (embedded for single-file deploy)
# ─────────────────────────────────────────────
HTML_TEMPLATE = r"""
<!DOCTYPE html>
<html lang="vi">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>MSDS Toxicity Analyzer</title>
    <meta name="description" content="Trích xuất và tóm tắt độc tính từ MSDS PDF cho nguyên liệu mỹ phẩm">
    <link rel="preconnect" href="https://fonts.googleapis.com">
    <link href="https://fonts.googleapis.com/css2?family=Inter:wght@300;400;500;600;700&display=swap" rel="stylesheet">
    <style>
        :root {
            --bg-primary: #0a0e1a;
            --bg-secondary: #111827;
            --bg-card: rgba(17, 24, 39, 0.8);
            --bg-glass: rgba(255, 255, 255, 0.03);
            --border: rgba(255, 255, 255, 0.08);
            --border-active: rgba(99, 102, 241, 0.5);
            --text-primary: #f1f5f9;
            --text-secondary: #94a3b8;
            --text-muted: #64748b;
            --accent: #6366f1;
            --accent-light: #818cf8;
            --accent-glow: rgba(99, 102, 241, 0.15);
            --success: #10b981;
            --success-bg: rgba(16, 185, 129, 0.1);
            --warning: #f59e0b;
            --warning-bg: rgba(245, 158, 11, 0.1);
            --error: #ef4444;
            --error-bg: rgba(239, 68, 68, 0.1);
            --gradient-1: linear-gradient(135deg, #6366f1, #8b5cf6, #a78bfa);
            --gradient-2: linear-gradient(135deg, #0ea5e9, #6366f1);
            --shadow-lg: 0 20px 60px rgba(0, 0, 0, 0.4);
            --radius: 16px;
            --radius-sm: 10px;
        }

        * {
            margin: 0;
            padding: 0;
            box-sizing: border-box;
        }

        body {
            font-family: 'Inter', -apple-system, BlinkMacSystemFont, sans-serif;
            background: var(--bg-primary);
            color: var(--text-primary);
            min-height: 100vh;
            overflow-x: hidden;
        }

        /* Animated background */
        body::before {
            content: '';
            position: fixed;
            top: -50%;
            left: -50%;
            width: 200%;
            height: 200%;
            background: radial-gradient(ellipse at 20% 50%, rgba(99, 102, 241, 0.08) 0%, transparent 50%),
                        radial-gradient(ellipse at 80% 20%, rgba(139, 92, 246, 0.06) 0%, transparent 50%),
                        radial-gradient(ellipse at 50% 80%, rgba(14, 165, 233, 0.05) 0%, transparent 50%);
            animation: bgFloat 20s ease-in-out infinite;
            z-index: 0;
        }

        @keyframes bgFloat {
            0%, 100% { transform: translate(0, 0) rotate(0deg); }
            33% { transform: translate(2%, -2%) rotate(1deg); }
            66% { transform: translate(-1%, 1%) rotate(-0.5deg); }
        }

        .container {
            max-width: 1100px;
            margin: 0 auto;
            padding: 40px 24px;
            position: relative;
            z-index: 1;
        }

        /* Header */
        .header {
            text-align: center;
            margin-bottom: 48px;
        }

        .header .badge {
            display: inline-flex;
            align-items: center;
            gap: 6px;
            padding: 6px 16px;
            background: var(--accent-glow);
            border: 1px solid rgba(99, 102, 241, 0.2);
            border-radius: 100px;
            font-size: 12px;
            font-weight: 500;
            color: var(--accent-light);
            letter-spacing: 0.5px;
            text-transform: uppercase;
            margin-bottom: 20px;
        }

        .header h1 {
            font-size: 42px;
            font-weight: 700;
            background: var(--gradient-1);
            -webkit-background-clip: text;
            -webkit-text-fill-color: transparent;
            background-clip: text;
            margin-bottom: 12px;
            letter-spacing: -0.5px;
        }

        .header p {
            color: var(--text-secondary);
            font-size: 16px;
            max-width: 600px;
            margin: 0 auto;
            line-height: 1.6;
        }

        /* Cards */
        .card {
            background: var(--bg-card);
            backdrop-filter: blur(20px);
            border: 1px solid var(--border);
            border-radius: var(--radius);
            padding: 32px;
            margin-bottom: 24px;
            transition: border-color 0.3s ease;
        }

        .card:hover {
            border-color: rgba(255, 255, 255, 0.12);
        }

        .card-title {
            display: flex;
            align-items: center;
            gap: 10px;
            font-size: 18px;
            font-weight: 600;
            margin-bottom: 20px;
        }

        .card-title .icon {
            width: 36px;
            height: 36px;
            display: flex;
            align-items: center;
            justify-content: center;
            background: var(--accent-glow);
            border-radius: 10px;
            font-size: 18px;
        }

        /* Form elements */
        .form-group {
            margin-bottom: 20px;
        }

        .form-group label {
            display: block;
            font-size: 13px;
            font-weight: 500;
            color: var(--text-secondary);
            margin-bottom: 8px;
            letter-spacing: 0.3px;
        }

        .form-group input[type="text"],
        .form-group input[type="password"] {
            width: 100%;
            padding: 12px 16px;
            background: var(--bg-glass);
            border: 1px solid var(--border);
            border-radius: var(--radius-sm);
            color: var(--text-primary);
            font-size: 14px;
            font-family: 'Inter', sans-serif;
            transition: all 0.2s ease;
            outline: none;
        }

        .form-group input:focus {
            border-color: var(--border-active);
            box-shadow: 0 0 0 3px var(--accent-glow);
        }

        .form-group input::placeholder {
            color: var(--text-muted);
        }

        .form-hint {
            font-size: 12px;
            color: var(--text-muted);
            margin-top: 6px;
        }

        /* Upload Zone */
        .upload-zone {
            border: 2px dashed var(--border);
            border-radius: var(--radius);
            padding: 48px 32px;
            text-align: center;
            cursor: pointer;
            transition: all 0.3s ease;
            position: relative;
            overflow: hidden;
        }

        .upload-zone:hover,
        .upload-zone.dragover {
            border-color: var(--accent);
            background: var(--accent-glow);
        }

        .upload-zone .upload-icon {
            font-size: 48px;
            margin-bottom: 16px;
            opacity: 0.6;
        }

        .upload-zone h3 {
            font-size: 16px;
            font-weight: 600;
            margin-bottom: 8px;
        }

        .upload-zone p {
            color: var(--text-muted);
            font-size: 13px;
        }

        .upload-zone input {
            display: none;
        }

        /* File List */
        .file-list {
            margin-top: 16px;
        }

        .file-item {
            display: flex;
            align-items: center;
            justify-content: space-between;
            padding: 10px 14px;
            background: var(--bg-glass);
            border: 1px solid var(--border);
            border-radius: var(--radius-sm);
            margin-bottom: 8px;
            font-size: 13px;
            animation: slideIn 0.3s ease;
        }

        @keyframes slideIn {
            from { opacity: 0; transform: translateY(-8px); }
            to { opacity: 1; transform: translateY(0); }
        }

        .file-item .file-info {
            display: flex;
            align-items: center;
            gap: 8px;
        }

        .file-item .file-size {
            color: var(--text-muted);
            font-size: 12px;
        }

        .file-item .remove-btn {
            background: none;
            border: none;
            color: var(--text-muted);
            cursor: pointer;
            font-size: 18px;
            padding: 4px 8px;
            border-radius: 6px;
            transition: all 0.2s;
        }

        .file-item .remove-btn:hover {
            background: var(--error-bg);
            color: var(--error);
        }

        /* Two-column layout */
        .form-row {
            display: grid;
            grid-template-columns: 1fr 1fr;
            gap: 20px;
        }

        @media (max-width: 768px) {
            .form-row { grid-template-columns: 1fr; }
            .header h1 { font-size: 28px; }
        }

        /* Buttons */
        .btn {
            display: inline-flex;
            align-items: center;
            justify-content: center;
            gap: 8px;
            padding: 14px 32px;
            font-size: 15px;
            font-weight: 600;
            font-family: 'Inter', sans-serif;
            border: none;
            border-radius: var(--radius-sm);
            cursor: pointer;
            transition: all 0.3s ease;
            letter-spacing: 0.3px;
        }

        .btn-primary {
            background: var(--gradient-1);
            color: white;
            box-shadow: 0 4px 20px rgba(99, 102, 241, 0.3);
            width: 100%;
        }

        .btn-primary:hover:not(:disabled) {
            transform: translateY(-2px);
            box-shadow: 0 8px 30px rgba(99, 102, 241, 0.4);
        }

        .btn-primary:disabled {
            opacity: 0.5;
            cursor: not-allowed;
            transform: none;
        }

        .btn-download {
            background: linear-gradient(135deg, #10b981, #059669);
            color: white;
            box-shadow: 0 4px 15px rgba(16, 185, 129, 0.3);
            text-decoration: none;
            margin-top: 16px;
        }

        .btn-download:hover {
            transform: translateY(-2px);
            box-shadow: 0 6px 25px rgba(16, 185, 129, 0.4);
        }

        /* Progress Section */
        .progress-section {
            display: none;
        }

        .progress-section.active {
            display: block;
        }

        .progress-bar-container {
            width: 100%;
            height: 8px;
            background: var(--bg-glass);
            border-radius: 100px;
            overflow: hidden;
            margin-bottom: 12px;
        }

        .progress-bar {
            height: 100%;
            background: var(--gradient-1);
            border-radius: 100px;
            transition: width 0.5s ease;
            width: 0%;
            position: relative;
        }

        .progress-bar::after {
            content: '';
            position: absolute;
            top: 0;
            left: 0;
            right: 0;
            bottom: 0;
            background: linear-gradient(90deg, transparent, rgba(255,255,255,0.2), transparent);
            animation: shimmer 2s infinite;
        }

        @keyframes shimmer {
            0% { transform: translateX(-100%); }
            100% { transform: translateX(100%); }
        }

        .progress-text {
            display: flex;
            justify-content: space-between;
            font-size: 13px;
            color: var(--text-secondary);
        }

        .progress-text .status-emoji {
            font-size: 16px;
        }

        /* Results Table */
        .results-section {
            display: none;
        }

        .results-section.active {
            display: block;
        }

        .results-table {
            width: 100%;
            border-collapse: separate;
            border-spacing: 0;
            font-size: 13px;
        }

        .results-table thead th {
            padding: 12px 16px;
            text-align: left;
            font-weight: 600;
            font-size: 12px;
            text-transform: uppercase;
            letter-spacing: 0.5px;
            color: var(--text-muted);
            border-bottom: 1px solid var(--border);
            background: var(--bg-glass);
            position: sticky;
            top: 0;
        }

        .results-table tbody td {
            padding: 14px 16px;
            border-bottom: 1px solid var(--border);
            vertical-align: top;
        }

        .results-table tbody tr {
            transition: background 0.2s;
        }

        .results-table tbody tr:hover {
            background: var(--bg-glass);
        }

        .match-badge {
            display: inline-flex;
            align-items: center;
            gap: 4px;
            padding: 3px 10px;
            border-radius: 100px;
            font-size: 11px;
            font-weight: 600;
        }

        .match-badge.success {
            background: var(--success-bg);
            color: var(--success);
        }

        .match-badge.warning {
            background: var(--warning-bg);
            color: var(--warning);
        }

        .match-badge.error {
            background: var(--error-bg);
            color: var(--error);
        }

        .summary-cell {
            max-width: 400px;
            line-height: 1.5;
            color: var(--text-secondary);
        }

        .summary-toggle {
            color: var(--accent-light);
            cursor: pointer;
            font-size: 12px;
            margin-top: 4px;
            display: inline-block;
        }

        .summary-toggle:hover {
            text-decoration: underline;
        }

        /* Status Message */
        .status-msg {
            padding: 16px 20px;
            border-radius: var(--radius-sm);
            font-size: 14px;
            margin-bottom: 20px;
        }

        .status-msg.success {
            background: var(--success-bg);
            border: 1px solid rgba(16, 185, 129, 0.2);
            color: var(--success);
        }

        .status-msg.error {
            background: var(--error-bg);
            border: 1px solid rgba(239, 68, 68, 0.2);
            color: var(--error);
        }

        /* Spinner */
        .spinner {
            width: 20px;
            height: 20px;
            border: 2px solid var(--border);
            border-top-color: var(--accent);
            border-radius: 50%;
            animation: spin 0.8s linear infinite;
            display: inline-block;
        }

        @keyframes spin {
            to { transform: rotate(360deg); }
        }

        /* Footer */
        .footer {
            text-align: center;
            padding: 32px 0;
            color: var(--text-muted);
            font-size: 12px;
        }

        .footer a {
            color: var(--accent-light);
            text-decoration: none;
        }

        /* Toggle eye for API key */
        .input-wrapper {
            position: relative;
        }

        .input-wrapper .toggle-vis {
            position: absolute;
            right: 12px;
            top: 50%;
            transform: translateY(-50%);
            background: none;
            border: none;
            color: var(--text-muted);
            cursor: pointer;
            font-size: 16px;
            padding: 4px;
        }

        /* PIF upload optional */
        .pif-upload-area {
            padding: 16px;
            background: var(--bg-glass);
            border: 1px solid var(--border);
            border-radius: var(--radius-sm);
            text-align: center;
            cursor: pointer;
            transition: all 0.2s;
        }

        .pif-upload-area:hover {
            border-color: var(--border-active);
        }

        .pif-upload-area .pif-label {
            font-size: 13px;
            color: var(--text-secondary);
        }

        .pif-upload-area .pif-default {
            font-size: 11px;
            color: var(--text-muted);
            margin-top: 4px;
        }
    </style>
</head>
<body>
    <div class="container">
        <!-- Header -->
        <header class="header">
            <div class="badge">🧪 Powered by Mistral AI</div>
            <h1>MSDS Toxicity Analyzer</h1>
            <p>Upload tối đa 10 file PDF MSDS → Tự động trích xuất & tóm tắt độc tính → Matching vào danh sách nguyên liệu PIF</p>
        </header>

        <!-- Upload Form -->
        <form id="uploadForm" enctype="multipart/form-data">
            <div class="card">
                <div class="card-title">
                    <div class="icon">🔑</div>
                    Cấu hình
                </div>
                <div class="form-row">
                    <div class="form-group">
                        <label for="apiKey">Mistral API Key</label>
                        <div class="input-wrapper">
                            <input type="password" id="apiKey" name="api_key"
                                   placeholder="Nhập API key từ console.mistral.ai"
                                   autocomplete="off" required>
                            <button type="button" class="toggle-vis" onclick="toggleApiKey()">👁</button>
                        </div>
                        <div class="form-hint">API key sẽ không được lưu trữ</div>
                    </div>
                    <div class="form-group">
                        <label>File PIF Excel (tùy chọn)</label>
                        <div class="pif-upload-area" onclick="document.getElementById('pifFile').click()">
                            <div class="pif-label" id="pifLabel">📊 Click để tải lên file PIF</div>
                            <div class="pif-default">Mặc định: pif_raw_materials_final.xlsx</div>
                            <input type="file" id="pifFile" name="pif_excel" accept=".xlsx,.xls"
                                   onchange="updatePifLabel(this)" style="display:none">
                        </div>
                    </div>
                </div>
            </div>

            <div class="card">
                <div class="card-title">
                    <div class="icon">📄</div>
                    Upload PDF MSDS
                </div>
                <div class="upload-zone" id="dropZone"
                     ondragover="handleDragOver(event)"
                     ondragleave="handleDragLeave(event)"
                     ondrop="handleDrop(event)"
                     onclick="document.getElementById('pdfInput').click()">
                    <div class="upload-icon">📁</div>
                    <h3>Kéo thả hoặc click để chọn file</h3>
                    <p>Tối đa 10 file PDF • Mỗi file tối đa 10MB</p>
                    <input type="file" id="pdfInput" name="pdfs" accept=".pdf"
                           multiple onchange="handleFileSelect(this.files)">
                </div>
                <div class="file-list" id="fileList"></div>
            </div>

            <button type="submit" class="btn btn-primary" id="submitBtn">
                🚀 Bắt đầu Phân tích
            </button>
        </form>

        <!-- Progress -->
        <div class="card progress-section" id="progressSection">
            <div class="card-title">
                <div class="icon"><div class="spinner"></div></div>
                Đang xử lý...
            </div>
            <div class="progress-bar-container">
                <div class="progress-bar" id="progressBar"></div>
            </div>
            <div class="progress-text">
                <span id="progressMessage">Đang khởi tạo...</span>
                <span id="progressPercent">0%</span>
            </div>
        </div>

        <!-- Results -->
        <div class="card results-section" id="resultsSection">
            <div class="card-title">
                <div class="icon">📊</div>
                Kết quả Phân tích
            </div>
            <div id="statusMessage"></div>
            <div style="overflow-x: auto;">
                <table class="results-table">
                    <thead>
                        <tr>
                            <th>File PDF</th>
                            <th>Tên sản phẩm</th>
                            <th>PIF Match</th>
                            <th>Bước</th>
                            <th>Tóm tắt độc tính</th>
                        </tr>
                    </thead>
                    <tbody id="resultsBody"></tbody>
                </table>
            </div>
            <div id="downloadArea" style="text-align: center;"></div>
        </div>

        <footer class="footer">
            MSDS Toxicity Analyzer &bull; Mistral AI &bull; 5-Step Name Matching Pipeline
        </footer>
    </div>

    <script>
        // ─── File Management ───
        let selectedFiles = [];

        function handleFileSelect(files) {
            for (const file of files) {
                if (selectedFiles.length >= 10) break;
                if (file.type === 'application/pdf' && !selectedFiles.find(f => f.name === file.name)) {
                    selectedFiles.push(file);
                }
            }
            renderFileList();
        }

        function removeFile(index) {
            selectedFiles.splice(index, 1);
            renderFileList();
        }

        function renderFileList() {
            const list = document.getElementById('fileList');
            if (selectedFiles.length === 0) {
                list.innerHTML = '';
                return;
            }
            list.innerHTML = selectedFiles.map((f, i) => `
                <div class="file-item">
                    <div class="file-info">
                        <span>📄</span>
                        <span>${f.name}</span>
                        <span class="file-size">${(f.size / 1024).toFixed(0)} KB</span>
                    </div>
                    <button type="button" class="remove-btn" onclick="removeFile(${i})">✕</button>
                </div>
            `).join('');
        }

        // ─── Drag & Drop ───
        function handleDragOver(e) {
            e.preventDefault();
            e.currentTarget.classList.add('dragover');
        }
        function handleDragLeave(e) {
            e.currentTarget.classList.remove('dragover');
        }
        function handleDrop(e) {
            e.preventDefault();
            e.currentTarget.classList.remove('dragover');
            handleFileSelect(e.dataTransfer.files);
        }

        // ─── API Key Toggle ───
        function toggleApiKey() {
            const input = document.getElementById('apiKey');
            input.type = input.type === 'password' ? 'text' : 'password';
        }

        // ─── PIF Label ───
        function updatePifLabel(input) {
            const label = document.getElementById('pifLabel');
            label.textContent = input.files[0] ? `📊 ${input.files[0].name}` : '📊 Click để tải lên file PIF';
        }

        // ─── Form Submit ───
        document.getElementById('uploadForm').addEventListener('submit', async (e) => {
            e.preventDefault();

            const apiKey = document.getElementById('apiKey').value.trim();
            if (!apiKey) return alert('Vui lòng nhập Mistral API Key');
            if (selectedFiles.length === 0) return alert('Vui lòng chọn ít nhất 1 file PDF');

            const formData = new FormData();
            formData.append('api_key', apiKey);
            selectedFiles.forEach(f => formData.append('pdfs', f));

            const pifFile = document.getElementById('pifFile').files[0];
            if (pifFile) formData.append('pif_excel', pifFile);

            // Disable form
            document.getElementById('submitBtn').disabled = true;
            document.getElementById('submitBtn').innerHTML = '<div class="spinner"></div> Đang tải lên...';

            try {
                const res = await fetch('/api/upload', { method: 'POST', body: formData });
                const data = await res.json();

                if (data.error) {
                    alert(data.error);
                    resetForm();
                    return;
                }

                // Show progress, start polling
                document.getElementById('progressSection').classList.add('active');
                pollStatus(data.job_id);

            } catch (err) {
                alert('Lỗi kết nối: ' + err.message);
                resetForm();
            }
        });

        // ─── Poll Status ───
        async function pollStatus(jobId) {
            const poll = async () => {
                try {
                    const res = await fetch(`/api/status/${jobId}`);
                    const data = await res.json();

                    // Update progress
                    document.getElementById('progressBar').style.width = data.progress + '%';
                    document.getElementById('progressMessage').textContent = data.message;
                    document.getElementById('progressPercent').textContent = data.progress + '%';

                    if (data.status === 'done') {
                        showResults(data);
                        return;
                    }
                    if (data.status === 'error') {
                        showError(data.message);
                        return;
                    }

                    // Continue polling
                    setTimeout(poll, 1000);
                } catch (err) {
                    setTimeout(poll, 2000);
                }
            };
            poll();
        }

        // ─── Show Results ───
        function showResults(data) {
            document.getElementById('progressSection').classList.remove('active');
            document.getElementById('resultsSection').classList.add('active');

            // Status message
            const statusDiv = document.getElementById('statusMessage');
            statusDiv.innerHTML = `<div class="status-msg success">${data.message}</div>`;

            // Table
            const tbody = document.getElementById('resultsBody');
            tbody.innerHTML = data.results.map(r => {
                const matchClass = r.match_step > 0 ? 'success' : 'error';
                const stepLabel = r.match_step > 0 ? `Step ${r.match_step} (${r.match_score})` : '—';
                const summaryId = 'sum_' + Math.random().toString(36).substr(2, 6);

                return `<tr>
                    <td>📄 ${r.pdf_file}</td>
                    <td><strong>${r.product_name}</strong></td>
                    <td><span class="match-badge ${matchClass}">${r.matched_pif}</span></td>
                    <td><span class="match-badge ${matchClass}">${stepLabel}</span></td>
                    <td class="summary-cell">
                        <div id="${summaryId}_short">${r.summary_preview}
                            <span class="summary-toggle" onclick="toggleSummary('${summaryId}')">Xem thêm ▾</span>
                        </div>
                        <div id="${summaryId}_full" style="display:none">${r.full_summary.replace(/\n/g, '<br>')}
                            <span class="summary-toggle" onclick="toggleSummary('${summaryId}')">Thu gọn ▴</span>
                        </div>
                    </td>
                </tr>`;
            }).join('');

            // Download button
            if (data.output_file) {
                document.getElementById('downloadArea').innerHTML =
                    `<a href="/api/download/${data.output_file}" class="btn btn-download">
                        📥 Tải xuống Excel kết quả
                    </a>`;
            }

            resetForm();
        }

        function showError(message) {
            document.getElementById('progressSection').classList.remove('active');
            document.getElementById('resultsSection').classList.add('active');
            document.getElementById('statusMessage').innerHTML =
                `<div class="status-msg error">${message}</div>`;
            resetForm();
        }

        function toggleSummary(id) {
            const short = document.getElementById(id + '_short');
            const full = document.getElementById(id + '_full');
            const isShort = short.style.display !== 'none';
            short.style.display = isShort ? 'none' : 'block';
            full.style.display = isShort ? 'block' : 'none';
        }

        function resetForm() {
            document.getElementById('submitBtn').disabled = false;
            document.getElementById('submitBtn').innerHTML = '🚀 Bắt đầu Phân tích';
        }
    </script>
</body>
</html>
"""

# ─────────────────────────────────────────────
# Run
# ─────────────────────────────────────────────
if __name__ == "__main__":
    ensure_dirs()
    log.info("🚀 MSDS Toxicity Analyzer - http://localhost:5000")
    port = int(os.environ.get("PORT", "5000"))
    log.info(f"MSDS Toxicity Analyzer - http://127.0.0.1:{port}")
    debug = os.environ.get("FLASK_DEBUG", "").lower() in {"1", "true", "yes"}
    app.run(host="127.0.0.1", port=port, debug=debug, use_reloader=False)
