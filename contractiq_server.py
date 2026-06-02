#!/usr/bin/env python3
"""
ContractIQ Local Server
Run this alongside contractiq_personal.html to enable tracked-changes Word doc generation.

Usage:
    python contractiq_server.py

Runs on http://localhost:5000
"""

import http.server
import json
import zipfile
import shutil
import os
import re
import base64
import datetime
import io
import copy
from pathlib import Path
from urllib.parse import urlparse

# ── Config ──────────────────────────────────────────────────────────────────
PORT = 5000
DRAFTS_DIR = Path("WorkingDrafts")
DRAFTS_DIR.mkdir(exist_ok=True)

# Word XML namespaces
NS = {
    'w':   'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
    'r':   'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
    'w14': 'http://schemas.microsoft.com/office/word/2010/wordml',
}
for prefix, uri in NS.items():
    try:
        import xml.etree.ElementTree as ET
        ET.register_namespace(prefix, uri)
    except Exception:
        pass

import xml.etree.ElementTree as ET

W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'

def w(tag): return f'{{{W}}}{tag}'

# ── Tracked change injection ─────────────────────────────────────────────────

def make_ins(text, change_id, author="ContractIQ", date=None):
    """Create a <w:ins> element."""
    if date is None:
        date = datetime.datetime.utcnow().strftime("%Y-%m-%dT%H:%M:%SZ")
    ins = ET.Element(w('ins'))
    ins.set(f'{{{W}}}id', str(change_id))
    ins.set(f'{{{W}}}author', author)
    ins.set(f'{{{W}}}date', date)
    run = ET.SubElement(ins, w('r'))
    t = ET.SubElement(run, w('t'))
    t.text = text
    if text.startswith(' ') or text.endswith(' '):
        t.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
    return ins

def make_del(text, change_id, author="ContractIQ", date=None):
    """Create a <w:del> element."""
    if date is None:
        date = datetime.datetime.utcnow().strftime("%Y-%m-%dT%H:%M:%SZ")
    d = ET.Element(w('del'))
    d.set(f'{{{W}}}id', str(change_id))
    d.set(f'{{{W}}}author', author)
    d.set(f'{{{W}}}date', date)
    run = ET.SubElement(d, w('r'))
    dt = ET.SubElement(run, w('delText'))
    dt.text = text
    if text.startswith(' ') or text.endswith(' '):
        dt.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
    return d

def make_comment_paragraph(clause, concern, recommendation, suggested, para_id):
    """Create a standalone paragraph with a comment-style note for a deviation."""
    # We'll add a visually marked paragraph as a comment block since
    # full comment XML is complex — this appears as a highlighted insertion
    date = datetime.datetime.utcnow().strftime("%Y-%m-%dT%H:%M:%SZ")
    p = ET.Element(w('p'))
    pPr = ET.SubElement(p, w('pPr'))
    shd = ET.SubElement(pPr, w('shd'))
    shd.set(f'{{{W}}}val', 'clear')
    shd.set(f'{{{W}}}color', 'auto')
    shd.set(f'{{{W}}}fill', 'FFF2CC')  # yellow highlight

    ins = ET.SubElement(p, w('ins'))
    ins.set(f'{{{W}}}id', str(para_id))
    ins.set(f'{{{W}}}author', 'ContractIQ')
    ins.set(f'{{{W}}}date', date)

    run = ET.SubElement(ins, w('r'))
    rPr = ET.SubElement(run, w('rPr'))
    b = ET.SubElement(rPr, w('b'))
    color = ET.SubElement(rPr, w('color'))
    color.set(f'{{{W}}}val', 'C00000')
    t = ET.SubElement(run, w('t'))
    t.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
    t.text = f'[ContractIQ — {clause}] '

    run2 = ET.SubElement(ins, w('r'))
    t2 = ET.SubElement(run2, w('t'))
    t2.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
    parts = []
    if concern: parts.append(f'Issue: {concern}')
    if recommendation: parts.append(f'Recommendation: {recommendation}')
    if suggested: parts.append(f'Suggested language: {suggested}')
    t2.text = ' | '.join(parts)
    return p


def inject_tracked_changes(docx_bytes, deviations):
    """
    Read a docx, append tracked-change annotation paragraphs for each deviation,
    and return the modified docx as bytes.
    """
    src = io.BytesIO(docx_bytes)
    dst = io.BytesIO()
    date = datetime.datetime.utcnow().strftime("%Y-%m-%dT%H:%M:%SZ")

    with zipfile.ZipFile(src, 'r') as zin:
        with zipfile.ZipFile(dst, 'w', zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                data = zin.read(item.filename)
                if item.filename == 'word/document.xml':
                    data = process_document_xml(data, deviations, date)
                zout.writestr(item, data)

    return dst.getvalue()


def process_document_xml(xml_bytes, deviations, date):
    """Append annotation paragraphs at end of document body."""
    try:
        # Parse preserving namespaces
        xml_str = xml_bytes.decode('utf-8')

        # Register all namespaces found in the document to avoid ns0: prefixes
        namespaces = dict(re.findall(r'xmlns:?(\w*)=["\']([^"\']+)["\']', xml_str))
        for prefix, uri in namespaces.items():
            if prefix:
                ET.register_namespace(prefix, uri)
        ET.register_namespace('', namespaces.get('', ''))

        root = ET.fromstring(xml_str)
        body = root.find(f'{{{W}}}body')
        if body is None:
            return xml_bytes

        # Find the last sectPr to insert before it
        sect_pr = body.find(f'{{{W}}}sectPr')
        insert_pos = list(body).index(sect_pr) if sect_pr is not None else len(list(body))

        change_id = 5000  # Start high to avoid conflicts

        # Add a header paragraph
        header_p = ET.Element(w('p'))
        header_ins = ET.SubElement(header_p, w('ins'))
        header_ins.set(f'{{{W}}}id', str(change_id)); change_id += 1
        header_ins.set(f'{{{W}}}author', 'ContractIQ')
        header_ins.set(f'{{{W}}}date', date)
        header_run = ET.SubElement(header_ins, w('r'))
        header_rPr = ET.SubElement(header_run, w('rPr'))
        header_b = ET.SubElement(header_rPr, w('b'))
        header_sz = ET.SubElement(header_rPr, w('sz'))
        header_sz.set(f'{{{W}}}val', '28')
        header_color = ET.SubElement(header_rPr, w('color'))
        header_color.set(f'{{{W}}}val', '1F4E79')
        header_t = ET.SubElement(header_run, w('t'))
        header_t.text = f'ContractIQ Redline Annotations — {datetime.datetime.utcnow().strftime("%B %d, %Y")}'
        body.insert(insert_pos, header_p)
        insert_pos += 1

        # Filter to only deviations that need action
        actionable = [d for d in deviations if d.get('status') in ('Negotiate', 'Escalate', 'Acceptable Variance')]

        for dev in actionable:
            clause = dev.get('clause', '')
            status = dev.get('status', '')
            tradeability = dev.get('tradeability', '')
            concern = dev.get('concern', '')
            recommendation = dev.get('stanceRecommendation', '')
            suggested = dev.get('suggestedLanguage', '')
            ir_standard = dev.get('irStandard', '')
            contract_pos = dev.get('contractPosition', '')

            if not (concern or recommendation or suggested):
                continue

            # Status color
            status_colors = {'Escalate': 'C00000', 'Negotiate': 'ED7D31', 'Acceptable Variance': '375623'}
            color_val = status_colors.get(status, '404040')

            # Clause header paragraph
            p_header = ET.Element(w('p'))
            ins_h = ET.SubElement(p_header, w('ins'))
            ins_h.set(f'{{{W}}}id', str(change_id)); change_id += 1
            ins_h.set(f'{{{W}}}author', 'ContractIQ')
            ins_h.set(f'{{{W}}}date', date)
            r_h = ET.SubElement(ins_h, w('r'))
            rPr_h = ET.SubElement(r_h, w('rPr'))
            b_h = ET.SubElement(rPr_h, w('b'))
            c_h = ET.SubElement(rPr_h, w('color'))
            c_h.set(f'{{{W}}}val', color_val)
            t_h = ET.SubElement(r_h, w('t'))
            t_h.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
            t_h.text = f'▶ {clause} [{status} / {tradeability}]'
            body.insert(insert_pos, p_header); insert_pos += 1

            # Detail rows
            rows = []
            if contract_pos: rows.append(('Contract position', contract_pos))
            if ir_standard:  rows.append(('IR standard', ir_standard))
            if concern:      rows.append(('Issue', concern))
            if recommendation: rows.append(('Recommendation', recommendation))
            if suggested:    rows.append(('Suggested language', suggested))

            for label, text in rows:
                p_row = ET.Element(w('p'))
                ins_r = ET.SubElement(p_row, w('ins'))
                ins_r.set(f'{{{W}}}id', str(change_id)); change_id += 1
                ins_r.set(f'{{{W}}}author', 'ContractIQ')
                ins_r.set(f'{{{W}}}date', date)

                # Bold label run
                r_label = ET.SubElement(ins_r, w('r'))
                rPr_l = ET.SubElement(r_label, w('rPr'))
                b_l = ET.SubElement(rPr_l, w('b'))
                t_l = ET.SubElement(r_label, w('t'))
                t_l.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
                t_l.text = f'    {label}: '

                # Text run
                r_text = ET.SubElement(ins_r, w('r'))
                t_text = ET.SubElement(r_text, w('t'))
                t_text.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
                t_text.text = text
                body.insert(insert_pos, p_row); insert_pos += 1

            # Spacer
            spacer = ET.Element(w('p'))
            body.insert(insert_pos, spacer); insert_pos += 1

        # Serialize back
        ET.register_namespace('wpc', 'http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas')
        result = ET.tostring(root, encoding='unicode', xml_declaration=False)
        return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' + result).encode('utf-8')

    except Exception as e:
        print(f'XML processing error: {e}')
        import traceback; traceback.print_exc()
        return xml_bytes


# ── HTTP Server ──────────────────────────────────────────────────────────────

class Handler(http.server.BaseHTTPRequestHandler):

    def log_message(self, format, *args):
        print(f'[ContractIQ] {args[0]} {args[1]}')

    def send_cors(self):
        self.send_header('Access-Control-Allow-Origin', '*')
        self.send_header('Access-Control-Allow-Methods', 'POST, OPTIONS')
        self.send_header('Access-Control-Allow-Headers', 'Content-Type')

    def do_OPTIONS(self):
        self.send_response(200)
        self.send_cors()
        self.end_headers()

    def do_POST(self):
        path = urlparse(self.path).path

        if path == '/generate-redline':
            self.handle_generate_redline()
        elif path == '/save-draft':
            self.handle_save_draft()
        elif path == '/list-drafts':
            self.handle_list_drafts()
        elif path == '/delete-draft':
            self.handle_delete_draft()
        else:
            self.send_response(404)
            self.end_headers()

    def read_json_body(self):
        length = int(self.headers.get('Content-Length', 0))
        body = self.rfile.read(length)
        return json.loads(body)

    def handle_generate_redline(self):
        try:
            payload = self.read_json_body()
            file_b64 = payload.get('fileData')      # base64 encoded docx or pdf
            file_name = payload.get('fileName', 'contract.docx')
            file_type = payload.get('fileType', 'docx')
            deviations = payload.get('deviations', [])
            customer = payload.get('customer', 'Contract')

            if not file_b64:
                raise ValueError('No file data provided')

            docx_bytes = base64.b64decode(file_b64)

            if file_type == 'pdf':
                # For PDFs we can't inject tracked changes — generate a redline memo docx instead
                result_bytes = generate_redline_memo(customer, deviations)
                out_name = f'{customer}_ContractIQ_Redline_Memo.docx'
            else:
                result_bytes = inject_tracked_changes(docx_bytes, deviations)
                stem = Path(file_name).stem
                out_name = f'{stem}_ContractIQ_Redline.docx'

            # Save to WorkingDrafts
            draft_path = DRAFTS_DIR / out_name
            with open(draft_path, 'wb') as f:
                f.write(result_bytes)

            print(f'[ContractIQ] Saved draft: {draft_path}')

            # Return file as base64
            result_b64 = base64.b64encode(result_bytes).decode('utf-8')
            response = json.dumps({
                'success': True,
                'fileName': out_name,
                'fileData': result_b64,
                'savedTo': str(draft_path)
            })

            self.send_response(200)
            self.send_header('Content-Type', 'application/json')
            self.send_cors()
            self.end_headers()
            self.wfile.write(response.encode('utf-8'))

        except Exception as e:
            import traceback
            print(f'[ContractIQ] Error: {e}')
            traceback.print_exc()
            self.send_response(500)
            self.send_header('Content-Type', 'application/json')
            self.send_cors()
            self.end_headers()
            self.wfile.write(json.dumps({'success': False, 'error': str(e)}).encode())

    def handle_save_draft(self):
        try:
            payload = self.read_json_body()
            file_b64 = payload.get('fileData')
            file_name = payload.get('fileName', 'draft.docx')
            docx_bytes = base64.b64decode(file_b64)
            draft_path = DRAFTS_DIR / file_name
            with open(draft_path, 'wb') as f:
                f.write(docx_bytes)
            self.send_response(200)
            self.send_header('Content-Type', 'application/json')
            self.send_cors()
            self.end_headers()
            self.wfile.write(json.dumps({'success': True, 'savedTo': str(draft_path)}).encode())
        except Exception as e:
            self.send_response(500)
            self.send_cors()
            self.end_headers()
            self.wfile.write(json.dumps({'success': False, 'error': str(e)}).encode())

    def handle_list_drafts(self):
        try:
            drafts = []
            for f in sorted(DRAFTS_DIR.iterdir()):
                if f.suffix in ('.docx', '.pdf'):
                    stat = f.stat()
                    drafts.append({
                        'name': f.name,
                        'size': stat.st_size,
                        'modified': datetime.datetime.fromtimestamp(stat.st_mtime).strftime('%b %d, %Y %H:%M')
                    })
            self.send_response(200)
            self.send_header('Content-Type', 'application/json')
            self.send_cors()
            self.end_headers()
            self.wfile.write(json.dumps({'drafts': drafts}).encode())
        except Exception as e:
            self.send_response(500)
            self.send_cors()
            self.end_headers()
            self.wfile.write(json.dumps({'error': str(e)}).encode())

    def handle_delete_draft(self):
        try:
            payload = self.read_json_body()
            name = Path(payload.get('name', '')).name  # sanitize
            path = DRAFTS_DIR / name
            if path.exists():
                path.unlink()
            self.send_response(200)
            self.send_header('Content-Type', 'application/json')
            self.send_cors()
            self.end_headers()
            self.wfile.write(json.dumps({'success': True}).encode())
        except Exception as e:
            self.send_response(500)
            self.send_cors()
            self.end_headers()
            self.wfile.write(json.dumps({'error': str(e)}).encode())


def generate_redline_memo(customer, deviations):
    """Generate a standalone redline memo docx for PDF contracts."""
    try:
        from docx import Document
        from docx.shared import Pt, RGBColor
        from docx.enum.text import WD_ALIGN_PARAGRAPH

        doc = Document()
        doc.add_heading(f'ContractIQ Redline Memo — {customer}', 0)
        doc.add_paragraph(f'Generated: {datetime.datetime.utcnow().strftime("%B %d, %Y")}')
        doc.add_paragraph('This memo summarizes redline positions for the contract above. Apply these changes to the original document.')

        actionable = [d for d in deviations if d.get('status') in ('Negotiate', 'Escalate', 'Acceptable Variance')]

        for dev in actionable:
            clause = dev.get('clause', '')
            status = dev.get('status', '')
            h = doc.add_heading(f'{clause} — {status}', level=2)
            rows = [
                ('Contract Position', dev.get('contractPosition', '')),
                ('IR Standard', dev.get('irStandard', '')),
                ('Issue', dev.get('concern', '')),
                ('Recommendation', dev.get('stanceRecommendation', '')),
                ('Suggested Language', dev.get('suggestedLanguage', '')),
            ]
            for label, text in rows:
                if text:
                    p = doc.add_paragraph()
                    run_label = p.add_run(f'{label}: ')
                    run_label.bold = True
                    p.add_run(text)

        buf = io.BytesIO()
        doc.save(buf)
        return buf.getvalue()
    except ImportError:
        # Fallback: return a minimal docx if python-docx not available
        return b''


# ── Entry point ──────────────────────────────────────────────────────────────

if __name__ == '__main__':
    import socket
    hostname = socket.gethostname()
    print(f'''
╔══════════════════════════════════════════════════════╗
║         ContractIQ Local Server v1.0                 ║
╠══════════════════════════════════════════════════════╣
║  Running on: http://localhost:{PORT}                    ║
║  Drafts saved to: ./WorkingDrafts/                   ║
║                                                      ║
║  Keep this window open while using ContractIQ.       ║
║  Press Ctrl+C to stop.                               ║
╚══════════════════════════════════════════════════════╝
''')
    server = http.server.HTTPServer(('localhost', PORT), Handler)
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print('\n[ContractIQ] Server stopped.')
