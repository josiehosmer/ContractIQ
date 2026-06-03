#!/usr/bin/env python3
"""
ContractIQ Local Server
-----------------------
Run this once from the same folder as index.html:
    python contractiq_server.py

Requires Python 3.7+ and python-docx:
    pip install python-docx flask flask-cors

Listens on http://localhost:5000
"""

import base64
import io
import json
import os
import re
import datetime
from pathlib import Path

from flask import Flask, request, jsonify
from flask_cors import CORS

try:
    from docx import Document
    from docx.shared import RGBColor, Pt
    from docx.enum.text import WD_COLOR_INDEX
    DOCX_AVAILABLE = True
except ImportError:
    DOCX_AVAILABLE = False
    print("WARNING: python-docx not installed. Run: pip install python-docx flask flask-cors")

app = Flask(__name__)
CORS(app)  # Allow requests from GitHub Pages or any local origin

WORKING_DRAFTS_DIR = Path("WorkingDrafts")
WORKING_DRAFTS_DIR.mkdir(exist_ok=True)


# ── Health check ──────────────────────────────────────────────────────────────

@app.route("/ping", methods=["POST", "GET"])
def ping():
    return jsonify({"ok": True})


# ── List drafts ───────────────────────────────────────────────────────────────

@app.route("/list-drafts", methods=["POST"])
def list_drafts():
    drafts = []
    for f in sorted(WORKING_DRAFTS_DIR.glob("*.docx"), key=lambda x: x.stat().st_mtime, reverse=True):
        stat = f.stat()
        drafts.append({
            "name": f.name,
            "modified": datetime.datetime.fromtimestamp(stat.st_mtime).strftime("%d %b %Y %H:%M"),
            "size": stat.st_size,
        })
    return jsonify({"drafts": drafts})


# ── Delete draft ──────────────────────────────────────────────────────────────

@app.route("/delete-draft", methods=["POST"])
def delete_draft():
    data = request.get_json()
    name = data.get("name", "")
    # Sanitise — no path traversal
    name = Path(name).name
    target = WORKING_DRAFTS_DIR / name
    if target.exists():
        target.unlink()
        return jsonify({"ok": True})
    return jsonify({"ok": False, "error": "File not found"}), 404


# ── Generate redline .docx ────────────────────────────────────────────────────

@app.route("/generate-redline", methods=["POST"])
def generate_redline():
    if not DOCX_AVAILABLE:
        return jsonify({"success": False, "error": "python-docx not installed. Run: pip install python-docx flask flask-cors"}), 500

    data = request.get_json()
    file_data_b64 = data.get("fileData", "")
    file_name     = data.get("fileName", "contract.docx")
    file_type     = data.get("fileType", "docx")   # "docx" or "pdf"
    deviations    = data.get("deviations", [])
    customer      = data.get("customer", "Contract")

    # ── Build the output document ──────────────────────────────────────────────
    # If the original is a .docx we open it directly; for PDF or missing data
    # we create a clean summary document instead.
    doc = None
    if file_type == "docx" and file_data_b64:
        try:
            raw = base64.b64decode(file_data_b64)
            doc = Document(io.BytesIO(raw))
        except Exception:
            doc = None

    if doc is None:
        # Fallback: create a fresh document with the redline summary
        doc = Document()

    # ── Add redline summary section ────────────────────────────────────────────
    doc.add_page_break()

    heading = doc.add_heading("ContractIQ — Redline Review Summary", level=1)
    heading.runs[0].font.color.rgb = RGBColor(0x1A, 0x1A, 0x1A)

    meta = doc.add_paragraph()
    meta.add_run(f"Customer: ").bold = True
    meta.add_run(customer)
    meta.add_run(f"   |   Generated: ").bold = True
    meta.add_run(datetime.datetime.now().strftime("%d %b %Y %H:%M"))

    doc.add_paragraph()  # spacer

    if not deviations:
        doc.add_paragraph("No deviations recorded.")
    else:
        # Status colour map
        status_colors = {
            "Hard Hold":    RGBColor(0xA3, 0x2D, 0x2D),  # red
            "Escalate":     RGBColor(0xA3, 0x2D, 0x2D),
            "Negotiate":    RGBColor(0x85, 0x4F, 0x0B),  # amber
            "Accept":       RGBColor(0x3B, 0x6D, 0x11),  # green
            "Standard":     RGBColor(0x3B, 0x6D, 0x11),
        }

        for dev in deviations:
            clause      = dev.get("clause", "—")
            status      = dev.get("status", "—")
            tradeability= dev.get("tradeability", "")
            concern     = dev.get("concern", "")
            ir_standard = dev.get("irStandard", "")
            contract_pos= dev.get("contractPosition", "")
            stance_rec  = dev.get("stanceRecommendation", "")
            suggested   = dev.get("suggestedLanguage", "")

            # Clause heading
            p = doc.add_paragraph()
            run = p.add_run(f"▸ {clause}")
            run.bold = True
            run.font.size = Pt(11)

            # Status badge line
            p2 = doc.add_paragraph()
            status_run = p2.add_run(f"  Status: {status}")
            color = status_colors.get(status, RGBColor(0x44, 0x44, 0x44))
            status_run.font.color.rgb = color
            status_run.bold = True
            if tradeability:
                p2.add_run(f"   |   Tradeability: {tradeability}")

            # Detail lines
            def add_field(label, value):
                if value:
                    p = doc.add_paragraph(style="List Bullet")
                    r = p.add_run(f"{label}: ")
                    r.bold = True
                    p.add_run(value)

            add_field("Concern", concern)
            add_field("IR Standard", ir_standard)
            add_field("Contract Position", contract_pos)
            add_field("Stance Recommendation", stance_rec)
            add_field("Suggested Language", suggested)

            doc.add_paragraph()  # spacer between clauses

    # ── Save to WorkingDrafts and return base64 ────────────────────────────────
    safe_customer = re.sub(r"[^\w\s-]", "", customer).strip().replace(" ", "_")
    date_str = datetime.datetime.now().strftime("%Y-%m-%d")
    out_name = f"Redline_{safe_customer}_{date_str}.docx"
    out_path = WORKING_DRAFTS_DIR / out_name

    buffer = io.BytesIO()
    doc.save(buffer)
    doc_bytes = buffer.getvalue()

    # Save locally
    with open(out_path, "wb") as f:
        f.write(doc_bytes)

    return jsonify({
        "success": True,
        "fileName": out_name,
        "fileData": base64.b64encode(doc_bytes).decode("utf-8"),
    })


# ── Entry point ───────────────────────────────────────────────────────────────

if __name__ == "__main__":
    print("=" * 55)
    print("  ContractIQ Server running at http://localhost:5000")
    print("  Keep this window open while using ContractIQ.")
    print("  Press Ctrl+C to stop.")
    print("=" * 55)
    app.run(host="127.0.0.1", port=5000, debug=False)
