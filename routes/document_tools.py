import io

from docx import Document
from flask import Blueprint, request, send_file
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.platypus import Paragraph, SimpleDocTemplate

from converters import convert_office_document

bp = Blueprint("document_tools", __name__)


@bp.route("/docx-to-pdf", methods=["POST"])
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


@bp.route("/txt-to-pdf", methods=["POST"])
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


@bp.route("/docx-to-text", methods=["POST"])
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


@bp.route("/txt-to-docx", methods=["POST"])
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


@bp.route("/html-to-pdf", methods=["POST"])
def html_to_pdf():
    file = request.files.get("file")
    if not file:
        return "No HTML file selected", 400

    output, error = convert_office_document(file, ".html", "pdf")
    if error:
        status = 500
        return error, status
    return send_file(output, as_attachment=True, download_name="converted.pdf", mimetype="application/pdf")


@bp.route("/pptx-to-pdf", methods=["POST"])
def pptx_to_pdf():
    file = request.files.get("file")
    if not file:
        return "No PPTX file selected", 400

    output, error = convert_office_document(file, ".pptx", "pdf")
    if error:
        return error, 500
    return send_file(output, as_attachment=True, download_name="converted.pdf", mimetype="application/pdf")
