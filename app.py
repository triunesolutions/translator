"""
HVAC Takeoff Scanner - Flask Web Application
Translates French HVAC PDFs to English with preserved drawings and markings.
"""

import os
from pathlib import Path
from flask import Flask, render_template, request, jsonify, send_from_directory
from translator import translate_pdf

app = Flask(__name__)
app.config['MAX_CONTENT_LENGTH'] = 100 * 1024 * 1024  # 100MB max

# Use /tmp on cloud platforms (Render, etc.) for writable storage
if os.environ.get('RENDER') or os.environ.get('RAILWAY_ENVIRONMENT') or os.environ.get('SPACE_ID'):
    UPLOAD_DIR = '/tmp/hvac_uploads'
    OUTPUT_DIR = '/tmp/hvac_output'
else:
    UPLOAD_DIR = os.path.join(os.path.dirname(__file__), 'uploads')
    OUTPUT_DIR = os.path.join(os.path.dirname(__file__), 'output')
os.makedirs(UPLOAD_DIR, exist_ok=True)
os.makedirs(OUTPUT_DIR, exist_ok=True)

# Simple progress tracking
progress = {"current": 0, "total": 0, "message": "Idle"}


def update_progress(current, total, message):
    global progress
    progress = {"current": current, "total": total, "message": message}


@app.route('/')
def index():
    return render_template('index.html')


@app.route('/progress')
def get_progress():
    return jsonify(progress)


@app.route('/translate', methods=['POST'])
def translate():
    global progress

    if 'file' not in request.files:
        return jsonify({"error": "No file uploaded"})

    file = request.files['file']
    if not file.filename.lower().endswith('.pdf'):
        return jsonify({"error": "Please upload a PDF file"})

    engine = request.form.get('engine', 'google')
    output_format = request.form.get('format', 'both')
    api_key = request.form.get('api_key', '').strip()

    if engine in ('claude', 'claude_vision') and not api_key:
        # Try environment variable
        api_key = os.environ.get('ANTHROPIC_API_KEY', '')
        if not api_key:
            return jsonify({"error": "Claude API key required. Set ANTHROPIC_API_KEY or enter it in the form."})

    # Save uploaded file
    upload_path = os.path.join(UPLOAD_DIR, file.filename)
    file.save(upload_path)

    try:
        progress = {"current": 0, "total": 0, "message": "Starting..."}

        result = translate_pdf(
            input_path=upload_path,
            output_dir=OUTPUT_DIR,
            use_claude=(engine in ('claude', 'claude_vision')),
            use_vision=(engine == 'claude_vision'),
            api_key=api_key if engine in ('claude', 'claude_vision') else None,
            progress_callback=update_progress,
        )

        response = {
            "pages": result["pages"],
            "texts_translated": result["texts_translated"],
            "total_texts": result["total_texts"],
            "vision_texts_found": result.get("vision_texts_found", 0),
            "image_only_texts": result.get("image_only_texts", 0),
        }

        if output_format in ('both', 'pdf') and result.get("pdf_path"):
            response["pdf_path"] = result["pdf_path"]
            response["pdf_filename"] = os.path.basename(result["pdf_path"])

        if output_format in ('both', 'docx') and result.get("docx_path"):
            response["docx_path"] = result["docx_path"]
            response["docx_filename"] = os.path.basename(result["docx_path"])

        return jsonify(response)

    except Exception as e:
        return jsonify({"error": str(e)})
    finally:
        # Clean up upload
        try:
            os.remove(upload_path)
        except Exception:
            pass


@app.route('/download/<filename>')
def download(filename):
    return send_from_directory(OUTPUT_DIR, filename, as_attachment=True)


if __name__ == '__main__':
    print("\n" + "=" * 60)
    print("  HVAC Takeoff Scanner - French to English PDF Translator")
    print("=" * 60)
    print(f"  Open in browser: http://localhost:5000")
    print(f"  Upload dir: {UPLOAD_DIR}")
    print(f"  Output dir: {OUTPUT_DIR}")
    print("=" * 60 + "\n")
    app.run(debug=True, port=5000)
