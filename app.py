from flask import Flask, render_template, request, send_file
from pypdf import PdfReader, PdfWriter
from PIL import Image
import pymupdf

import io
import zipfile
import tempfile
import subprocess
import os


app = Flask(__name__)


# ============================================================
# HOME
# ============================================================

@app.route("/")
def home():
    return render_template("index.html")


# ============================================================
# 1. MERGE PDFs
# ============================================================

@app.route("/merge", methods=["POST"])
def merge():

    files = request.files.getlist("files")

    if not files:
        return "No PDF files selected", 400

    try:

        merger = PdfWriter()

        for file in files:

            if file.filename == "":
                continue

            merger.append(file)

        output = io.BytesIO()

        merger.write(output)
        merger.close()

        output.seek(0)

        return send_file(
            output,
            as_attachment=True,
            download_name="merged.pdf",
            mimetype="application/pdf"
        )

    except Exception as e:

        return f"Error merging PDFs: {e}", 500


# ============================================================
# 2. SPLIT PDF
# ============================================================

@app.route("/split", methods=["POST"])
def split():

    file = request.files.get("file")

    if not file:
        return "No PDF file selected", 400

    try:

        start = int(request.form["start"])
        end = int(request.form["end"])

        if start < 1 or end < start:
            return "Invalid page range", 400

        reader = PdfReader(file)

        total_pages = len(reader.pages)

        if end > total_pages:
            return f"PDF has only {total_pages} pages", 400

        writer = PdfWriter()

        # Convert to Python index
        start_index = start - 1

        for page_number in range(start_index, end):

            writer.add_page(
                reader.pages[page_number]
            )

        output = io.BytesIO()

        writer.write(output)

        output.seek(0)

        return send_file(
            output,
            as_attachment=True,
            download_name="split.pdf",
            mimetype="application/pdf"
        )

    except ValueError:

        return "Start and end pages must be numbers", 400

    except Exception as e:

        return f"Error splitting PDF: {e}", 500


# ============================================================
# 3. PDF → IMAGES
# ============================================================

@app.route("/pdf-to-image", methods=["POST"])
def pdf_to_image():

    file = request.files.get("file")

    if not file:
        return "No PDF file selected", 400

    try:

        # Read PDF directly into memory
        pdf_data = file.read()

        pdf = pymupdf.open(
            stream=pdf_data,
            filetype="pdf"
        )

        # ZIP will also exist only in memory
        zip_buffer = io.BytesIO()

        with zipfile.ZipFile(
            zip_buffer,
            "w",
            zipfile.ZIP_DEFLATED
        ) as zip_file:

            for page_number, page in enumerate(pdf):

                # Render page as PNG
                pixmap = page.get_pixmap(
                    dpi=150
                )

                image_data = pixmap.tobytes(
                    "png"
                )

                zip_file.writestr(
                    f"page_{page_number + 1}.png",
                    image_data
                )

        pdf.close()

        zip_buffer.seek(0)

        return send_file(
            zip_buffer,
            as_attachment=True,
            download_name="pdf_images.zip",
            mimetype="application/zip"
        )

    except Exception as e:

        return f"Error converting PDF to images: {e}", 500


# ============================================================
# 4. IMAGES → PDF
# ============================================================

@app.route("/image-to-pdf", methods=["POST"])
def image_to_pdf():

    files = request.files.getlist("files")

    if not files:
        return "No images selected", 400

    try:

        images = []

        for file in files:

            if file.filename == "":
                continue

            image = Image.open(file)

            # PDF needs RGB
            image = image.convert("RGB")

            images.append(image)

        if not images:
            return "No valid images found", 400

        output = io.BytesIO()

        # First image becomes the first PDF page
        images[0].save(
            output,
            format="PDF",
            save_all=True,
            append_images=images[1:]
        )

        output.seek(0)

        return send_file(
            output,
            as_attachment=True,
            download_name="images.pdf",
            mimetype="application/pdf"
        )

    except Exception as e:

        return f"Error converting images to PDF: {e}", 500


# ============================================================
# 5. PDF → DOCX
# ============================================================

@app.route("/pdf-to-docx", methods=["POST"])
def pdf_to_docx():

    file = request.files.get("file")

    if not file:
        return "No PDF file selected", 400

    pdf_path = None
    docx_path = None

    try:

        # ----------------------------------------------------
        # pdf2docx requires file paths
        # ----------------------------------------------------

        pdf_temp = tempfile.NamedTemporaryFile(
            suffix=".pdf",
            delete=False
        )

        pdf_path = pdf_temp.name

        file.save(pdf_path)

        pdf_temp.close()

        # Create temporary DOCX
        docx_fd, docx_path = tempfile.mkstemp(
            suffix=".docx"
        )

        os.close(docx_fd)

        # ----------------------------------------------------
        # Convert
        # ----------------------------------------------------

        from pdf2docx import Converter

        converter = Converter(pdf_path)

        converter.convert(docx_path)

        converter.close()

        # ----------------------------------------------------
        # Read DOCX into memory
        # ----------------------------------------------------

        with open(docx_path, "rb") as f:

            output = io.BytesIO(
                f.read()
            )

        output.seek(0)

        return send_file(
            output,
            as_attachment=True,
            download_name="converted.docx",
            mimetype=(
                "application/vnd.openxmlformats-"
                "officedocument.wordprocessingml.document"
            )
        )

    except Exception as e:

        return f"Error converting PDF to DOCX: {e}", 500

    finally:

        # Always delete temporary files
        if pdf_path and os.path.exists(pdf_path):

            os.remove(pdf_path)

        if docx_path and os.path.exists(docx_path):

            os.remove(docx_path)


# ============================================================
# 6. DOCX → PDF
# ============================================================

@app.route("/docx-to-pdf", methods=["POST"])
def docx_to_pdf():

    file = request.files.get("file")

    if not file:
        return "No DOCX file selected", 400

    temp_dir = None
    docx_path = None
    pdf_path = None

    try:

        # ----------------------------------------------------
        # Create temporary directory
        # ----------------------------------------------------

        temp_dir = tempfile.mkdtemp()

        docx_path = os.path.join(
            temp_dir,
            "input.docx"
        )

        file.save(docx_path)

        # ----------------------------------------------------
        # LibreOffice conversion
        # ----------------------------------------------------

        subprocess.run(
            [
                "libreoffice",
                "--headless",
                "--convert-to",
                "pdf",
                "--outdir",
                temp_dir,
                docx_path
            ],
            check=True,
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE
        )

        pdf_path = os.path.join(
            temp_dir,
            "input.pdf"
        )

        if not os.path.exists(pdf_path):

            return "PDF conversion failed", 500

        # ----------------------------------------------------
        # Read PDF into memory
        # ----------------------------------------------------

        with open(pdf_path, "rb") as f:

            output = io.BytesIO(
                f.read()
            )

        output.seek(0)

        return send_file(
            output,
            as_attachment=True,
            download_name="converted.pdf",
            mimetype="application/pdf"
        )

    except FileNotFoundError:

        return (
            "LibreOffice is not installed or "
            "is not available in PATH.",
            500
        )

    except subprocess.CalledProcessError as e:

        return (
            f"LibreOffice conversion failed: {e}",
            500
        )

    except Exception as e:

        return f"Error converting DOCX to PDF: {e}", 500

    finally:

        # ----------------------------------------------------
        # Cleanup
        # ----------------------------------------------------

        if temp_dir and os.path.exists(temp_dir):

            try:

                for filename in os.listdir(temp_dir):

                    filepath = os.path.join(
                        temp_dir,
                        filename
                    )

                    if os.path.isfile(filepath):

                        os.remove(filepath)

                os.rmdir(temp_dir)

            except Exception:

                pass


if __name__ == "__main__":

    app.run(
        host="0.0.0.0",
        port=int(os.environ.get("PORT", 5000)),
        debug=True
    )
