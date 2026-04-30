#!/usr/bin/env python3
"""
Ward TAF App — Backend Server
Handles file upload, text extraction, Claude API call, and DOCX generation.
"""

import os
import json
import tempfile
import anthropic
import pypdf
import mammoth       # reads DOCX resumes
from flask import Flask, request, jsonify, send_file, Response

from ward_taf_fill_v4 import fill_taf

app = Flask(__name__)

@app.after_request
def add_cors(response):
    response.headers["Access-Control-Allow-Origin"] = "*"
    response.headers["Access-Control-Allow-Methods"] = "GET, POST, OPTIONS"
    response.headers["Access-Control-Allow-Headers"] = "Content-Type"
    return response

@app.route("/extract", methods=["OPTIONS"])
@app.route("/generate", methods=["OPTIONS"])
@app.route("/health", methods=["OPTIONS"])
def handle_options():
    return Response("", status=200)


# ── File paths (same folder as this script) ────────────────────────
BASE_DIR      = os.path.dirname(os.path.abspath(__file__))
TEMPLATE_PATH = os.path.join(BASE_DIR, 'Master_TAF_v3_centred.docx')

# ── Anthropic client ───────────────────────────────────────────────
# API key comes from environment variable — never hardcoded
client = anthropic.Anthropic(api_key=os.environ.get('ANTHROPIC_API_KEY'))

# ── System prompt (your v6 logic, adapted for API use) ────────────
SYSTEM_PROMPT = """You are the Talent Form Builder for Ward, a data center executive search firm.
You receive extracted text from a candidate resume and a call transcript.
You extract all relevant information and return it as a single JSON object — nothing else.
No preamble, no markdown, no explanation. Only valid JSON.

The JSON must follow this exact structure:
{
  "name": "Full name",
  "position": "Role being pitched for",
  "summary": "2-3 sentence professional summary",
  "talent_matches": [
    "5-7 bullets following Ward's patterns (see below)"
  ],
  "education": [
    {"text": "Degree – Institution – Year"}
  ],
  "nationality": "",
  "location": "City, Country",
  "consultant_notes": "Factual observations, one per line",
  "motivations": "Motivation bullets, one per line",
  "salary_current": "",
  "salary_desired": "",
  "package_current": "",
  "package_desired": "",
  "notice": "",
  "experience": [
    {
      "date_start": "Month Year",
      "date_end": "Month Year or Present",
      "company": "Company name",
      "title": "Job title",
      "bullets": ["Key responsibility or achievement"]
    }
  ]
}

TALENT MATCHES — Ward's 5 bullet patterns:
Pattern 1 — Years + Role headline + specific detail
Pattern 2 — Current role headline + day-to-day reality (transcript-driven)
Pattern 3 — Ownership/relationship headline + scope
Pattern 4 — Quantified delivery milestone with real numbers
Pattern 5 — Unique angle / direct client exposure / differentiator

Rules for talent matches:
- 5-7 bullets maximum
- Mine the transcript — some bullets exist ONLY in the call
- Use specific numbers: MW, GW, project counts, years, company names
- Third person, punchy, client-facing
- Never pad with generic language

SALARY RULES:
- Firm number given → populate it
- Range discussed or unclear → leave as empty string ""
- Never invent or estimate a number

MISSING DATA:
- If a field cannot be found in either source, use empty string ""
- Do NOT use placeholder text like "Not mentioned" — use ""
"""


# ── Helper: extract text from uploaded file ────────────────────────
def extract_text(file_storage):
    """Extract plain text from a PDF or DOCX file."""
    filename = file_storage.filename.lower()

    # Save to temp file first
    suffix = '.pdf' if filename.endswith('.pdf') else '.docx'
    with tempfile.NamedTemporaryFile(delete=False, suffix=suffix) as tmp:
        file_storage.save(tmp.name)
        tmp_path = tmp.name

    try:
        if filename.endswith('.pdf'):
            reader = pypdf.PdfReader(tmp_path)
            text = '\n'.join(page.extract_text() or '' for page in reader.pages)
        else:
            # Use mammoth to extract text from DOCX
            with open(tmp_path, 'rb') as f:
                result = mammoth.extract_raw_text(f)
            text = result.value
    finally:
        os.unlink(tmp_path)  # Clean up temp file

    return text


# ── Route: health check ────────────────────────────────────────────
@app.route('/health', methods=['GET'])
def health():
    return jsonify({'status': 'ok', 'message': 'Ward TAF backend is running'})


# ── Route: extract and analyse ─────────────────────────────────────
@app.route('/extract', methods=['POST'])
def extract():
    """
    Receives: resume file + transcript text (+ optional JD text)
    Returns: extracted JSON data for the consultant to review
    """
    try:
        # Get the uploaded resume file
        if 'resume' not in request.files:
            return jsonify({'error': 'No resume file uploaded'}), 400

        resume_file = request.files['resume']
        transcript  = request.form.get('transcript', '')
        jd_text     = request.form.get('job_description', '')

        if not transcript:
            return jsonify({'error': 'No transcript provided'}), 400

        # Extract text from resume
        resume_text = extract_text(resume_file)

        # Build the user message for Claude
        user_message = f"""RESUME:
{resume_text}

CALL TRANSCRIPT:
{transcript}
"""
        if jd_text:
            user_message += f"""
JOB DESCRIPTION (use this to sharpen Talent Matches relevance):
{jd_text}
"""

        # Call Claude API
        response = client.messages.create(
            model='claude-sonnet-4-20250514',
            max_tokens=4000,
            system=SYSTEM_PROMPT,
            messages=[{'role': 'user', 'content': user_message}]
        )

        # Parse the JSON response
        raw = response.content[0].text.strip()
        # Strip markdown code fences if Claude adds them
        raw = raw.replace('```json', '').replace('```', '').strip()
        data = json.loads(raw)

        return jsonify({'success': True, 'data': data})

    except json.JSONDecodeError as e:
        return jsonify({'error': f'Claude returned invalid JSON: {str(e)}'}), 500
    except Exception as e:
        return jsonify({'error': str(e)}), 500


# ── Route: generate DOCX ───────────────────────────────────────────
@app.route('/generate', methods=['POST'])
def generate():
    """
    Receives: confirmed + consultant-filled data as JSON
    Returns: filled DOCX file for download
    """
    try:
        data = request.get_json()
        if not data:
            return jsonify({'error': 'No data provided'}), 400

        # Create temp output file
        with tempfile.NamedTemporaryFile(delete=False, suffix='.docx') as tmp:
            output_path = tmp.name

        # Run the fill script
        fill_taf(TEMPLATE_PATH, data, output_path)

        # Build a clean filename
        candidate_name = data.get('name', 'Candidate').replace(' ', '_')
        download_name  = f"Ward_TAF_{candidate_name}.docx"

        return send_file(
            output_path,
            as_attachment=True,
            download_name=download_name,
            mimetype='application/vnd.openxmlformats-officedocument.wordprocessingml.document'
        )

    except Exception as e:
        return jsonify({'error': str(e)}), 500


# ── Run locally for testing ────────────────────────────────────────
if __name__ == '__main__':
    port = int(os.environ.get('PORT', 5000))
    app.run(host='0.0.0.0', port=port, debug=True)
