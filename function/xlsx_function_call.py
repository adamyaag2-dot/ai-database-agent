"""
JSON-to-XLSX conversion service.

Receives query results from the n8n workflow as JSON, builds a formatted
Excel workbook, and returns it as a file download.

Configuration (environment variables):
    XLSX_FUNCTION_PASSWORD  Shared secret that callers must send in the request body (required)
    PORT                    Port to listen on (default: 5000)
"""

import hmac
import io
import json
import os

import openpyxl
from flask import Flask, make_response, request
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

# =====================================
# Configuration
# =====================================
PASSWORD = os.environ.get("XLSX_FUNCTION_PASSWORD")
if not PASSWORD:
    raise RuntimeError("XLSX_FUNCTION_PASSWORD environment variable is not set")

app = Flask(__name__)


# =====================================
# Core Excel generator
# =====================================
def json_to_excel_bytes(json_string, header_color="4F81BD", max_width=50):
    """Convert a JSON string (list of objects) into formatted .xlsx bytes."""
    try:
        json_data = json.loads(json_string)
    except json.JSONDecodeError as e:
        raise ValueError(f"Failed to parse JSON: {e}")

    if not json_data or not isinstance(json_data, list) or not isinstance(json_data[0], dict):
        raise ValueError("Invalid or empty JSON data. Must be a list of dictionaries.")

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Results"

    headers = list(json_data[0].keys())
    ws.append(headers)

    header_font = Font(bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color=header_color, end_color=header_color, fill_type="solid")
    wrap_alignment = Alignment(wrap_text=True, vertical="top")

    for col_index in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=col_index)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = wrap_alignment

    for row_index, row in enumerate(json_data, start=2):
        for col_index, header in enumerate(headers, start=1):
            cell = ws.cell(row=row_index, column=col_index, value=row.get(header, ""))
            cell.alignment = wrap_alignment

    # Auto-size columns, capped at max_width
    for col_index, header in enumerate(headers, start=1):
        column_letter = get_column_letter(col_index)
        max_length = len(str(header))
        for cell in ws[column_letter]:
            max_length = max(max_length, len(str(cell.value or "")))
        ws.column_dimensions[column_letter].width = min(max_length + 2, max_width)

    # Save to memory instead of a temp file, so nothing piles up on disk
    buffer = io.BytesIO()
    wb.save(buffer)
    return buffer.getvalue()


# =====================================
# Routes
# =====================================
@app.route("/", methods=["POST"])
def json_to_xlsx():
    """Convert the request's JSON payload to an XLSX file download."""
    data = request.get_json(silent=True)
    if not data:
        return make_response("Invalid JSON body", 400)

    # Constant-time comparison to avoid timing attacks
    if not hmac.compare_digest(str(data.get("password", "")), PASSWORD):
        return make_response("Unauthorized", 403)

    json_str = data.get("json_string")
    if not json_str:
        return make_response("Missing 'json_string'", 400)

    try:
        excel_data = json_to_excel_bytes(json_str)
    except ValueError as e:
        return make_response(f"Bad request: {e}", 400)
    except Exception as e:
        app.logger.exception("Unexpected error while building workbook: %s", e)
        return make_response("Internal server error", 500)

    response = make_response(excel_data)
    response.headers.set(
        "Content-Type",
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
    response.headers.set("Content-Disposition", "attachment", filename="answer.xlsx")
    return response


@app.route("/health", methods=["GET"])
def health():
    """Simple health check."""
    return make_response("OK", 200)


if __name__ == "__main__":
    # Development server. In production, run behind gunicorn, e.g.:
    #   gunicorn -b 0.0.0.0:5000 xlsx_function:app
    app.run(host="0.0.0.0", port=int(os.environ.get("PORT", 5000)))
