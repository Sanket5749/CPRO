import csv
import io

from flask import Blueprint, request, send_file
from openpyxl import load_workbook

from converters import make_spreadsheet_pdf

bp = Blueprint("spreadsheet_tools", __name__)


@bp.route("/csv-to-pdf", methods=["POST"])
def csv_to_pdf():
    file = request.files.get("file")
    if not file:
        return "No CSV file selected", 400

    try:
        csv_bytes = file.read()
        try:
            csv_text = csv_bytes.decode("utf-8-sig")
        except UnicodeDecodeError:
            csv_text = csv_bytes.decode("cp1252")

        rows = list(csv.reader(io.StringIO(csv_text, newline="")))
        output = make_spreadsheet_pdf([("CSV Data", rows)])
        return send_file(
            output,
            as_attachment=True,
            download_name="converted.pdf",
            mimetype="application/pdf",
        )
    except Exception as error:
        return f"Error converting CSV to PDF: {error}", 500


@bp.route("/excel-to-pdf", methods=["POST"])
def excel_to_pdf():
    file = request.files.get("file")
    if not file:
        return "No Excel file selected", 400

    workbook = None
    try:
        workbook = load_workbook(file, read_only=True, data_only=True)
        sheets = [
            (worksheet.title, list(worksheet.iter_rows(values_only=True)))
            for worksheet in workbook.worksheets
        ]
        output = make_spreadsheet_pdf(sheets)
        return send_file(
            output,
            as_attachment=True,
            download_name="converted.pdf",
            mimetype="application/pdf",
        )
    except Exception as error:
        return f"Error converting Excel to PDF: {error}", 500
    finally:
        if workbook:
            workbook.close()
