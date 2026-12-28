import io
import os
import shutil
import subprocess
import tempfile
from html.parser import HTMLParser
from xml.sax.saxutils import escape

import pymupdf
from docx import Document
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.utils import ImageReader
from reportlab.pdfgen import canvas
from reportlab.platypus import (
    PageBreak, Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle,
)


def make_text_only_docx_from_pdf(pdf_data):
    pdf = pymupdf.open(stream=pdf_data, filetype="pdf")
    try:
        page_texts = [page.get_text("text").strip() for page in pdf]
    finally:
        pdf.close()

    if not any(page_texts):
        raise ValueError("This PDF has no selectable text. Scanned PDFs require OCR.")

    document = Document()
    has_content = False

    for page_text in page_texts:
        if not page_text:
            continue
        if has_content:
            document.add_page_break()

        paragraph = document.add_paragraph()
        lines = page_text.splitlines()
        for line_number, line in enumerate(lines):
            if line_number:
                paragraph.add_run().add_break()
            paragraph.add_run(line)
        has_content = True

    output = io.BytesIO()
    document.save(output)
    output.seek(0)
    return output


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


def make_spreadsheet_pdf(sheets):
    styles = getSampleStyleSheet()
    cell_style = ParagraphStyle(
        "SpreadsheetCell",
        parent=styles["BodyText"],
        fontSize=7,
        leading=9,
    )
    header_style = ParagraphStyle(
        "SpreadsheetHeader",
        parent=cell_style,
        fontName="Helvetica-Bold",
        textColor=colors.white,
    )
    story = []
    page_width, _ = landscape(A4)
    available_width = page_width - 60

    for sheet_name, rows in sheets:
        if story:
            story.append(PageBreak())
        story.append(Paragraph(escape(sheet_name), styles["Heading2"]))

        if not rows:
            story.append(Paragraph("No data found.", styles["Normal"]))
            continue

        column_count = max(len(row) for row in rows)
        if not column_count:
            story.append(Paragraph("No data found.", styles["Normal"]))
            continue

        table_rows = []
        for row_number, row in enumerate(rows):
            cells = []
            for value in row:
                text = "" if value is None else str(value)
                cell_style_for_row = header_style if row_number == 0 else cell_style
                cells.append(Paragraph(escape(text).replace("\n", "<br/>"), cell_style_for_row))
            cells.extend([""] * (column_count - len(cells)))
            table_rows.append(cells)

        table = Table(
            table_rows,
            colWidths=[available_width / column_count] * column_count,
            repeatRows=1,
            splitByRow=1,
        )
        table.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), colors.slategray),
            ("GRID", (0, 0), (-1, -1), 0.35, colors.grey),
            ("VALIGN", (0, 0), (-1, -1), "TOP"),
            ("LEFTPADDING", (0, 0), (-1, -1), 4),
            ("RIGHTPADDING", (0, 0), (-1, -1), 4),
            ("TOPPADDING", (0, 0), (-1, -1), 3),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
        ]))
        story.append(table)

    output = io.BytesIO()
    SimpleDocTemplate(
        output,
        pagesize=landscape(A4),
        leftMargin=30,
        rightMargin=30,
        topMargin=30,
        bottomMargin=30,
    ).build(story or [Paragraph("No data found.", styles["Normal"])])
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
