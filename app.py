import os
import uuid
import shutil
import time
import threading
from flask import Flask, request, jsonify, send_from_directory
from flask_cors import CORS
from werkzeug.utils import secure_filename
import pandas as pd
from mail_merge import run_mail_merge, apply_substitutions
from utils.file_converter import docx_to_pdf, pdf_to_docx, images_to_pdf
from utils.video_processor import compress_video, convert_video

app = Flask(__name__)
CORS(app)

UPLOAD_FOLDER = 'uploads'
OUTPUT_FOLDER = 'outputs'
app.config['UPLOAD_FOLDER'] = UPLOAD_FOLDER
app.config['OUTPUT_FOLDER'] = OUTPUT_FOLDER

os.makedirs(UPLOAD_FOLDER, exist_ok=True)
os.makedirs(OUTPUT_FOLDER, exist_ok=True)

def cleanup_old_files():
    """Background task to delete files older than 1 hour."""
    while True:
        try:
            now = time.time()
            for folder in [UPLOAD_FOLDER, OUTPUT_FOLDER]:
                for item in os.listdir(folder):
                    path = os.path.join(folder, item)
                    if os.path.getmtime(path) < now - 3600:
                        if os.path.isdir(path):
                            shutil.rmtree(path)
                        else:
                            os.remove(path)
        except Exception as e:
            print(f"Cleanup error: {e}")
        time.sleep(600) # Run every 10 mins

threading.Thread(target=cleanup_old_files, daemon=True).start()

@app.route('/')
def index():
    return send_from_directory('static', 'index.html')

@app.route('/static/<path:path>')
def send_static(path):
    return send_from_directory('static', path)

@app.route('/api/mail-merge', methods=['POST'])
def handle_mail_merge():
    if 'excel' not in request.files:
        return jsonify({"success": False, "error": "No Excel file uploaded"}), 400
    
    excel_file = request.files['excel']
    template_files = request.files.getlist('templates')
    
    job_id = str(uuid.uuid4())
    job_dir = os.path.join(app.config['UPLOAD_FOLDER'], job_id)
    os.makedirs(job_dir, exist_ok=True)
    
    excel_path = os.path.join(job_dir, secure_filename(excel_file.filename))
    excel_file.save(excel_path)
    
    template_dir = os.path.join(job_dir, 'templates')
    os.makedirs(template_dir, exist_ok=True)
    for t in template_files:
        t.save(os.path.join(template_dir, secure_filename(t.filename)))
    
    output_dir = os.path.join(app.config['OUTPUT_FOLDER'], job_id)
    os.makedirs(output_dir, exist_ok=True)
    
    config = {
        "excel_path": excel_path,
        "template_dir": template_dir,
        "output_dir": output_dir,
        "sheet": request.form.get("sheet", 0),
        "filename_column": request.form.get("filename_column", "Name"),
        "template_column": request.form.get("template_column", "Template"),
        "required_column": request.form.get("required_column", "Name"),
    }
    
    try:
        result = run_mail_merge(config)
        if result["success"]:
            zip_name = f"mail_merge_{job_id}.zip"
            zip_path = os.path.join(app.config['OUTPUT_FOLDER'], zip_name)
            shutil.make_archive(zip_path.replace('.zip', ''), 'zip', output_dir)
            
            # Add absolute URLs for the generated files (for per-row download/preview)
            # Actually just relative is fine
            return jsonify({
                "success": True, 
                "job_id": job_id,
                "download_url": f"/outputs/{zip_name}",
                "success_count": result["success_count"],
                "errors": result["errors"],
                "generated_files": result.get("generated_files", [])
            })
        else:
            return jsonify({"success": False, "error": result["error"]}), 500
    except Exception as e:
        return jsonify({"success": False, "error": str(e)}), 500

@app.route('/api/preview', methods=['POST'])
def handle_preview():
    """Generates a text-based preview of the first row for a template."""
    # Check for both 'template' and 'templates[]' for flexibility
    excel = request.files.get('excel')
    template = request.files.get('template') or request.files.get('templates[]')
    
    if not excel or not template:
        return jsonify({"success": False, "error": "Missing files"}), 400
    
    try:
        from docx import Document
        import io
        
        df = pd.read_excel(excel, nrows=1, dtype=str)
        if df.empty:
            return jsonify({"success": False, "error": "Excel is empty"}), 400
        
        row_dict = df.iloc[0].to_dict()
        row_dict["_generated_at"] = time.strftime("%Y-%m-%d %H:%M")
        row_dict["_row_number"] = "1"
        
        filename = template.filename.lower()
        if filename.endswith('.docx'):
            file_stream = io.BytesIO(template.read())
            doc = Document(file_stream)
            t_content = "\n".join([p.text for p in doc.paragraphs])
        else:
            t_content = template.read().decode('utf-8', errors='ignore')
            
        preview_text = apply_substitutions(t_content, row_dict)
        return jsonify({"success": True, "preview": preview_text})
    except Exception as e:
        print(f"Preview Error: {e}")
        return jsonify({"success": False, "error": str(e)}), 500

@app.route('/outputs/<path:filename>')
def download_file(filename):
    return send_from_directory(app.config['OUTPUT_FOLDER'], filename)

@app.route('/api/convert/pdf-to-docx', methods=['POST'])
def handle_pdf_to_docx():
    if 'file' not in request.files:
        return jsonify({"success": False, "error": "No file uploaded"}), 400
    file = request.files['file']
    job_id = str(uuid.uuid4())
    input_path = os.path.join(app.config['UPLOAD_FOLDER'], f"{job_id}_{secure_filename(file.filename)}")
    output_filename = f"{os.path.splitext(secure_filename(file.filename))[0]}.docx"
    output_path = os.path.join(app.config['OUTPUT_FOLDER'], f"{job_id}_{output_filename}")
    
    file.save(input_path)
    try:
        pdf_to_docx(input_path, output_path)
        return jsonify({"success": True, "download_url": f"/outputs/{job_id}_{output_filename}"})
    except Exception as e:
        return jsonify({"success": False, "error": str(e)}), 500

@app.route('/api/convert/images-to-pdf', methods=['POST'])
def handle_images_to_pdf():
    files = request.files.getlist('files')
    if not files:
        return jsonify({"success": False, "error": "No files uploaded"}), 400
    job_id = str(uuid.uuid4())
    temp_dir = os.path.join(app.config['UPLOAD_FOLDER'], job_id)
    os.makedirs(temp_dir, exist_ok=True)
    
    image_paths = []
    for f in files:
        p = os.path.join(temp_dir, secure_filename(f.filename))
        f.save(p)
        image_paths.append(p)
    
    output_filename = f"converted_{job_id}.pdf"
    output_path = os.path.join(app.config['OUTPUT_FOLDER'], output_filename)
    try:
        images_to_pdf(image_paths, output_path)
        return jsonify({"success": True, "download_url": f"/outputs/{output_filename}"})
    except Exception as e:
        return jsonify({"success": False, "error": str(e)}), 500

@app.route('/api/video/compress', methods=['POST'])
def handle_video_compress():
    if 'file' not in request.files:
        return jsonify({"success": False, "error": "No file uploaded"}), 400
    file = request.files['file']
    bitrate = request.form.get('bitrate', '1000k')
    job_id = str(uuid.uuid4())
    input_path = os.path.join(app.config['UPLOAD_FOLDER'], f"{job_id}_{secure_filename(file.filename)}")
    output_filename = f"compressed_{secure_filename(file.filename)}"
    output_path = os.path.join(app.config['OUTPUT_FOLDER'], f"{job_id}_{output_filename}")
    
    file.save(input_path)
    try:
        compress_video(input_path, output_path, bitrate=bitrate)
        return jsonify({"success": True, "download_url": f"/outputs/{job_id}_{output_filename}"})
    except Exception as e:
        return jsonify({"success": False, "error": str(e)}), 500

@app.route('/api/video/convert', methods=['POST'])
def handle_video_convert():
    if 'file' not in request.files:
        return jsonify({"success": False, "error": "No file uploaded"}), 400
    file = request.files['file']
    target_format = request.form.get('format', 'mp4')
    job_id = str(uuid.uuid4())
    input_path = os.path.join(app.config['UPLOAD_FOLDER'], f"{job_id}_{secure_filename(file.filename)}")
    output_filename = f"converted_{os.path.splitext(secure_filename(file.filename))[0]}.{target_format}"
    output_path = os.path.join(app.config['OUTPUT_FOLDER'], f"{job_id}_{output_filename}")
    
    file.save(input_path)
    try:
        convert_video(input_path, output_path)
        return jsonify({"success": True, "download_url": f"/outputs/{job_id}_{output_filename}"})
    except Exception as e:
        return jsonify({"success": False, "error": str(e)}), 500

if __name__ == '__main__':
    app.run(host='0.0.0.0', port=5000, debug=True)
