from flask import Flask, render_template, request, send_file
from pypdf import PdfReader, PdfWriter
from PIL import Image
import pymupdf
import io
import zipfile
import tempfile
import subprocess
import os
import shutil
from html.parser import HTMLParser
from xml.sax.saxutils import escape
from docx import Document
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.lib.utils import ImageReader
from reportlab.pdfgen import canvas
from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle


app = Flask(__name__)


def libreoffice_command():
    for command in ("libreoffice", "soffice"):
        if shutil.which(command):
            return command
    return None


def make_docx_pdf(input_path):
    document = Document(input_path)
    styles = getSampleStyleSheet()
    story = []

    for paragraph in document.paragraphs:
        text = escape(paragraph.text).replace("\n", "<br/>")
        if text:
            style = styles["Heading1"] if paragraph.style.name.startswith("Heading") else styles["Normal"]
            story.append(Paragraph(text, style))
            story.append(Spacer(1, 5))

    for table in document.tables:
        rows = [
            [Paragraph(escape(cell.text).replace("\n", "<br/>"), styles["Normal"]) for cell in row.cells]
            for row in table.rows
        ]
        if rows:
            pdf_table = Table(rows, repeatRows=1)
            pdf_table.setStyle(TableStyle([
                ("GRID", (0, 0), (-1, -1), 0.5, colors.grey),
                ("VALIGN", (0, 0), (-1, -1), "TOP"),
                ("BACKGROUND", (0, 0), (-1, 0), colors.whitesmoke),
                ("LEFTPADDING", (0, 0), (-1, -1), 6),
                ("RIGHTPADDING", (0, 0), (-1, -1), 6),
            ]))
            story.extend([pdf_table, Spacer(1, 10)])

    output = io.BytesIO()
    SimpleDocTemplate(output, pagesize=A4).build(story)
    output.seek(0)
    return output


class PlainHTMLParser(HTMLParser):
    block_tags = {"address", "article", "blockquote", "div", "h1", "h2", "h3", "h4", "li", "p", "section", "tr"}

    def __init__(self):
        super().__init__(convert_charrefs=True)
        self.blocks = []
        self.current = []
        self.skip_depth = 0

    def handle_starttag(self, tag, attrs):
        if tag in {"script", "style"}:
            self.skip_depth += 1
        elif not self.skip_depth and tag in self.block_tags:
            self._flush()
        elif not self.skip_depth and tag == "br":
            self.current.append(" ")

    def handle_endtag(self, tag):
        if tag in {"script", "style"} and self.skip_depth:
            self.skip_depth -= 1
        elif not self.skip_depth and tag in self.block_tags:
            self._flush()

    def handle_data(self, data):
        if not self.skip_depth:
            self.current.append(data)

    def _flush(self):
        text = " ".join("".join(self.current).split())
        if text:
            self.blocks.append(text)
        self.current = []


def make_html_pdf(input_path):
    with open(input_path, "r", encoding="utf-8", errors="replace") as html_file:
        parser = PlainHTMLParser()
        parser.feed(html_file.read())
    parser._flush()

    styles = getSampleStyleSheet()
    story = [Paragraph(escape(block), styles["Normal"]) for block in parser.blocks]
    output = io.BytesIO()
    SimpleDocTemplate(output, pagesize=A4).build(story)
    output.seek(0)
    return output


def make_pptx_pdf(input_path):
    presentation = Presentation(input_path)
    slide_width = presentation.slide_width / 12700
    slide_height = presentation.slide_height / 12700
    output = io.BytesIO()
    pdf = canvas.Canvas(output, pagesize=(slide_width, slide_height))

    for slide in presentation.slides:
        for shape in slide.shapes:
            x = shape.left / 12700
            y = slide_height - (shape.top + shape.height) / 12700
            width = shape.width / 12700
            height = shape.height / 12700

            if shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
                pdf.drawImage(
                    ImageReader(io.BytesIO(shape.image.blob)),
                    x,
                    y,
                    width=width,
                    height=height,
                    preserveAspectRatio=True,
                    anchor="c",
                    mask="auto",
                )
            elif getattr(shape, "has_text_frame", False) and shape.text.strip():
                lines = "<br/>".join(escape(line.text) for line in shape.text_frame.paragraphs)
                paragraph = Paragraph(lines, getSampleStyleSheet()["Normal"])
                _, paragraph_height = paragraph.wrap(width, height)
                paragraph.drawOn(pdf, x + 3, y + max(0, height - paragraph_height - 3))

        pdf.showPage()

    pdf.save()
    output.seek(0)
    return output


def make_fallback_pdf(input_path, input_suffix):
    if input_suffix == ".docx":
        return make_docx_pdf(input_path)
    if input_suffix == ".html":
        return make_html_pdf(input_path)
    if input_suffix == ".pptx":
        return make_pptx_pdf(input_path)
    raise ValueError(f"No built-in PDF converter is available for {input_suffix}")


def convert_office_document(file, input_suffix, output_format):
    temp_dir = tempfile.mkdtemp()
    input_path = os.path.join(temp_dir, f"input{input_suffix}")
    try:
        file.save(input_path)
        libreoffice = libreoffice_command()
        if not libreoffice:
            if output_format == "pdf":
                return make_fallback_pdf(input_path, input_suffix), None
            return None, "LibreOffice is not installed or is not available in PATH."

        subprocess.run(
            [
                libreoffice,
                "--headless",
                "--convert-to",
                output_format,
                "--outdir",
                temp_dir,
                input_path,
            ],
            check=True,
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            timeout=120,
        )

        output_path = os.path.join(temp_dir, f"input.{output_format}")
        if not os.path.exists(output_path):
            return None, f"{output_format.upper()} conversion failed"

        with open(output_path, "rb") as converted_file:
            output = io.BytesIO(converted_file.read())
        output.seek(0)
        return output, None
    except subprocess.TimeoutExpired:
        return None, "Document conversion timed out"
    except subprocess.CalledProcessError as error:
        return None, f"LibreOffice conversion failed: {error}"
    except Exception as error:
        return None, f"Error converting document: {error}"
    finally:
        shutil.rmtree(temp_dir, ignore_errors=True)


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

    output, error = convert_office_document(file, ".docx", "pdf")
    if error:
        return error, 500

    return send_file(
        output,
        as_attachment=True,
        download_name="converted.pdf",
        mimetype="application/pdf"
    )


# ============================================================
# 7. TXT → PDF
# ============================================================

@app.route("/txt-to-pdf", methods=["POST"])
def txt_to_pdf():
    file = request.files.get("file")
    if not file:
        return "No TXT file selected", 400

    try:
        text = file.read().decode("utf-8", errors="replace")
        output = io.BytesIO()
        document = SimpleDocTemplate(output, pagesize=A4)
        styles = getSampleStyleSheet()
        story = []

        for line in text.splitlines() or [""]:
            escaped = (
                line.replace("&", "&amp;")
                .replace("<", "&lt;")
                .replace(">", "&gt;")
            )
            story.append(Paragraph(escaped or "&nbsp;", styles["Normal"]))

        document.build(story)
        output.seek(0)
        return send_file(output, as_attachment=True, download_name="converted.pdf", mimetype="application/pdf")
    except Exception as error:
        return f"Error converting TXT to PDF: {error}", 500


# ============================================================
# 8. PDF → TXT
# ============================================================

@app.route("/pdf-to-text", methods=["POST"])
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


# ============================================================
# 9. DOCX → TXT
# ============================================================

@app.route("/docx-to-text", methods=["POST"])
def docx_to_text():
    file = request.files.get("file")
    if not file:
        return "No DOCX file selected", 400

    try:
        document = Document(file)
        lines = [paragraph.text for paragraph in document.paragraphs]
        for table in document.tables:
            for row in table.rows:
                lines.append("\t".join(cell.text for cell in row.cells))

        output = io.BytesIO("\n".join(lines).encode("utf-8"))
        output.seek(0)
        return send_file(output, as_attachment=True, download_name="converted.txt", mimetype="text/plain")
    except Exception as error:
        return f"Error converting DOCX to TXT: {error}", 500


# ============================================================
# 10. TXT → DOCX
# ============================================================

@app.route("/txt-to-docx", methods=["POST"])
def txt_to_docx():
    file = request.files.get("file")
    if not file:
        return "No TXT file selected", 400

    try:
        text = file.read().decode("utf-8", errors="replace")
        document = Document()
        for line in text.splitlines():
            document.add_paragraph(line)
        if not text:
            document.add_paragraph("")

        output = io.BytesIO()
        document.save(output)
        output.seek(0)
        return send_file(
            output,
            as_attachment=True,
            download_name="converted.docx",
            mimetype="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        )
    except Exception as error:
        return f"Error converting TXT to DOCX: {error}", 500


# ============================================================
# 11. PDF → HTML
# ============================================================

@app.route("/pdf-to-html", methods=["POST"])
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


# ============================================================
# 12. HTML → PDF
# ============================================================

@app.route("/html-to-pdf", methods=["POST"])
def html_to_pdf():
    file = request.files.get("file")
    if not file:
        return "No HTML file selected", 400

    output, error = convert_office_document(file, ".html", "pdf")
    if error:
        status = 500
        return error, status
    return send_file(output, as_attachment=True, download_name="converted.pdf", mimetype="application/pdf")


# ============================================================
# 13. PPTX → PDF
# ============================================================

@app.route("/pptx-to-pdf", methods=["POST"])
def pptx_to_pdf():
    file = request.files.get("file")
    if not file:
        return "No PPTX file selected", 400

    output, error = convert_office_document(file, ".pptx", "pdf")
    if error:
        return error, 500
    return send_file(output, as_attachment=True, download_name="converted.pdf", mimetype="application/pdf")


# ============================================================
# 14. PDF → PPTX
# ============================================================

@app.route("/pdf-to-pptx", methods=["POST"])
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


if __name__ == "__main__":

    app.run(
        host="0.0.0.0",
        port=int(os.environ.get("PORT", 5000)),
        debug=True
    )
