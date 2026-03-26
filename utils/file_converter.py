import os
from pdf2docx import Converter
import img2pdf
from PIL import Image
import shutil
import tempfile
import subprocess

def docx_to_pdf(docx_path, output_pdf, soffice_path=r"C:\Program Files\LibreOffice\program\soffice.exe"):
    """Converts .docx to PDF using LibreOffice."""
    if not os.path.exists(soffice_path):
        raise RuntimeError(f"LibreOffice (soffice) not found at {soffice_path}")

    with tempfile.TemporaryDirectory() as tmpdir:
        temp_docx = os.path.join(tmpdir, os.path.basename(docx_path))
        shutil.copy2(docx_path, temp_docx)
        
        cmd = [
            soffice_path,
            "--headless",
            "--convert-to", "pdf",
            "--outdir", tmpdir,
            temp_docx
        ]
        
        result = subprocess.run(cmd, capture_output=True, text=True)
        if result.returncode != 0:
            raise RuntimeError(f"LibreOffice conversion failed: {result.stderr}")
        
        pdf_name = os.path.splitext(os.path.basename(temp_docx))[0] + ".pdf"
        generated_pdf = os.path.join(tmpdir, pdf_name)
        
        if os.path.exists(generated_pdf):
            if os.path.exists(output_pdf):
                os.remove(output_pdf)
            shutil.move(generated_pdf, output_pdf)
        else:
            raise RuntimeError(f"LibreOffice failed to generate PDF: {generated_pdf}")

def pdf_to_docx(pdf_path, docx_path):
    """Converts PDF to DOCX using pdf2docx."""
    cv = Converter(pdf_path)
    cv.convert(docx_path, start=0, end=None)
    cv.close()

def images_to_pdf(image_paths, pdf_path):
    """Converts a list of images to a single PDF using img2pdf."""
    # Ensure images are in a format img2pdf likes (RGB)
    temp_images = []
    with tempfile.TemporaryDirectory() as tmpdir:
        for i, img_path in enumerate(image_paths):
            with Image.open(img_path) as img:
                rgb_img = img.convert('RGB')
                temp_img_path = os.path.join(tmpdir, f"img_{i}.jpg")
                rgb_img.save(temp_img_path, "JPEG")
                temp_images.append(temp_img_path)
        
        with open(pdf_path, "wb") as f:
            f.write(img2pdf.convert(temp_images))
