import io
import os
import tempfile
import zipfile

import pymupdf
from flask import Blueprint, request, send_file
from PIL import Image
from pptx import Presentation
from pptx.util import Inches
from pypdf import PdfReader, PdfWriter


bp = Blueprint("pdf_tools", __name__)


@bp.route("/merge", methods=["POST"])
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


@bp.route("/split", methods=["POST"])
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


@bp.route("/pdf-to-image", methods=["POST"])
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


@bp.route("/image-to-pdf", methods=["POST"])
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


@bp.route("/pdf-to-docx", methods=["POST"])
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


@bp.route("/pdf-to-text", methods=["POST"])
def pdf_to_text():
    file = request.files.get("file")
    if not file:
        return "No PDF file selected", 400

    try:
        pdf = pymupdf.open(stream=file.read(), filetype="pdf")
        text_parts = []
        for page_number, page in enumerate(pdf, start=1):
            page_text = page.get_text("text").strip()
            if page_text:
                text_parts.append(f"--- Page {page_number} ---\n{page_text}")
        pdf.close()

        output = io.BytesIO("\n\n".join(text_parts).encode("utf-8"))
        output.seek(0)
        return send_file(output, as_attachment=True, download_name="converted.txt", mimetype="text/plain")
    except Exception as error:
        return f"Error converting PDF to TXT: {error}", 500


@bp.route("/pdf-to-html", methods=["POST"])
def pdf_to_html():
    file = request.files.get("file")
    if not file:
        return "No PDF file selected", 400

    try:
        pdf = pymupdf.open(stream=file.read(), filetype="pdf")
        pages = []
        for page_number, page in enumerate(pdf, start=1):
            html = page.get_text("html")
            pages.append(f'<section><h2>Page {page_number}</h2>{html}</section>')
        pdf.close()

        full_html = (
            "<!DOCTYPE html><html><head><meta charset=\"utf-8\">"
            "<title>Converted PDF</title>"
            "<style>body{font-family:Arial,sans-serif;max-width:900px;margin:40px auto;"
            "padding:0 20px}section{border-bottom:1px solid #ddd;padding:20px 0}</style>"
            "</head><body>" + "".join(pages) + "</body></html>"
        )
        output = io.BytesIO(full_html.encode("utf-8"))
        output.seek(0)
        return send_file(output, as_attachment=True, download_name="converted.html", mimetype="text/html")
    except Exception as error:
        return f"Error converting PDF to HTML: {error}", 500


@bp.route("/pdf-to-pptx", methods=["POST"])
def pdf_to_pptx():
    file = request.files.get("file")
    if not file:
        return "No PDF file selected", 400

    pdf = None
    try:
        pdf = pymupdf.open(stream=file.read(), filetype="pdf")
        presentation = Presentation()
        presentation.slide_width = Inches(13.333)
        presentation.slide_height = Inches(7.5)
        blank_layout = presentation.slide_layouts[6]

        for page in pdf:
            pixmap = page.get_pixmap(dpi=110)
            image_bytes = io.BytesIO(pixmap.tobytes("png"))

            slide = presentation.slides.add_slide(blank_layout)
            slide_width = presentation.slide_width
            slide_height = presentation.slide_height
            page_width = pixmap.width
            page_height = pixmap.height
            scale = min(slide_width / page_width, slide_height / page_height)
            width = int(page_width * scale)
            height = int(page_height * scale)
            left = int((slide_width - width) / 2)
            top = int((slide_height - height) / 2)
            slide.shapes.add_picture(image_bytes, left, top, width=width, height=height)

        pdf.close()
        pdf = None
        output = io.BytesIO()
        presentation.save(output)
        output.seek(0)
        return send_file(
            output,
            as_attachment=True,
            download_name="converted.pptx",
            mimetype="application/vnd.openxmlformats-officedocument.presentationml.presentation",
        )
    except Exception as error:
        return f"Error converting PDF to PPTX: {error}", 500
    finally:
        if pdf:
            pdf.close()
