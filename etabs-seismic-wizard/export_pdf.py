"""
export_pdf.py - write the step results to a PDF report (A4 landscape).

Used by: window.py ("Export PDF" button) and main.py --batch.
ETABS tables read: none (it only prints StepResults).
`shared` keys: none.

The report has:
    cover block   title, model, date/time, overall status
    inputs        every value of shared["user_inputs"] (if given)
    summary       one row per step: step, status, key message
    one section per step: result lines, messages, detail tables

    export_results_pdf(results, "My model", "output/checks.pdf", user_inputs)

It uses reportlab "platypus": you make a list of building blocks (paragraphs, tables, spacers)
called the "story", and reportlab places them on pages for you. Long tables continue on the
next page with the header row repeated.
"""

import datetime
import os
from xml.sax.saxutils import escape

from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import mm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import KeepTogether, Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

from log_file import log
from wizard_runner import format_value, key_message, overall_status

REPORT_TITLE = "ETABS Helper for NSCP 2015 – Seismic"

PAGE_SIZE = landscape(A4)
MARGIN = 15 * mm
USABLE_WIDTH = PAGE_SIZE[0] - 2 * MARGIN

STATUS_COLORS = {
    "PASS": colors.HexColor("#C6EFCE"),
    "NOTE": colors.HexColor("#DDEBF7"),
    "WARN": colors.HexColor("#FFE699"),
    "FAIL": colors.HexColor("#FFC7CE"),
    "BLOCK": colors.HexColor("#E06666"),     # darker red than FAIL, black text still readable
}
HEADER_COLOR = colors.HexColor("#D9D9D9")
GRID_COLOR = colors.HexColor("#A6A6A6")

# Fonts that have Greek letters and ≤ ≥ (tried in this order). If none is found, the
# built-in Helvetica is used and the special characters are replaced (see PLAIN_REPLACEMENTS).
FONT_CANDIDATES = [
    ("C:/Windows/Fonts/arial.ttf", "C:/Windows/Fonts/arialbd.ttf"),
    ("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf", "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf"),
    ("/Library/Fonts/Arial.ttf", "/Library/Fonts/Arial Bold.ttf"),
]
PLAIN_REPLACEMENTS = {
    "≤": "<=", "≥": ">=", "Δ": "Delta ", "δ": "d", "θ": "theta", "ρ": "rho", "Ω": "Omega",
    "–": "-", "−": "-", "✓": "OK", "✗": "X", "■": "#", "√": "sqrt", "×": "x", "≈": "~",
}


# ============================================================================= fonts
def _register_report_font():
    """
    Use a TrueType font with Greek letters if one is on this computer, else Helvetica.
    Called ONCE, when this file is imported. Returns (regular font name, bold font name).
    """
    for regular_path, bold_path in FONT_CANDIDATES:
        if not (os.path.isfile(regular_path) and os.path.isfile(bold_path)):
            continue
        try:
            pdfmetrics.registerFont(TTFont("ReportFont", regular_path))
            pdfmetrics.registerFont(TTFont("ReportFont-Bold", bold_path))
            return "ReportFont", "ReportFont-Bold"
        except Exception as error:
            log(f"Could not use font {regular_path}: {error}")
    return "Helvetica", "Helvetica-Bold"          # built in; Greek letters are replaced (pdf_text)


FONT_REGULAR, FONT_BOLD = _register_report_font()


# ============================================================================= main function
def export_results_pdf(results, model_name, path, user_inputs=None):
    """Write all results (list of StepResult, None entries are skipped) to `path`.
    user_inputs: shared["user_inputs"], printed in an "Inputs" table (None = left out)."""
    finished = []
    for result in results:
        if result is not None:
            finished.append(result)

    styles = _make_styles()
    story = []
    story += _cover_block(finished, model_name, styles)
    story += _inputs_block(user_inputs, styles)
    story += _summary_block(finished, styles)
    for result in finished:
        story += _step_section(result, styles)

    folder = os.path.dirname(os.path.abspath(path))
    os.makedirs(folder, exist_ok=True)
    document = SimpleDocTemplate(path, pagesize=PAGE_SIZE, leftMargin=MARGIN, rightMargin=MARGIN,
                                 topMargin=MARGIN, bottomMargin=MARGIN, title=REPORT_TITLE)
    document.model_name = model_name             # draw_footer reads it from here
    document.build(story, onFirstPage=draw_footer, onLaterPages=draw_footer)
    log(f"PDF font used: {FONT_REGULAR}")
    log(f"PDF report written: {path}", show=True)
    return path


def pdf_text(value):
    """Value -> safe text for a reportlab Paragraph (numbers formatted, < > & escaped)."""
    text = format_value(value)
    if FONT_REGULAR == "Helvetica":
        for special, plain in PLAIN_REPLACEMENTS.items():
            text = text.replace(special, plain)
    return escape(text)


def _make_styles():
    """The paragraph styles used in the report (headings use the bold font)."""
    base = getSampleStyleSheet()
    return {
        "title": ParagraphStyle("title", parent=base["Title"], fontName=FONT_BOLD, fontSize=20),
        "heading": ParagraphStyle("heading", parent=base["Heading2"], fontName=FONT_BOLD),
        "small_heading": ParagraphStyle("small_heading", parent=base["Heading4"], fontName=FONT_BOLD),
        "normal": ParagraphStyle("normal", parent=base["Normal"], fontName=FONT_REGULAR, fontSize=9),
    }


def _cell_style(font_name, font_size):
    """Style for text inside table cells (it wraps inside the column)."""
    return ParagraphStyle("cell", fontName=font_name, fontSize=font_size, leading=font_size + 2)


# ============================================================================= report parts
def _cover_block(results, model_name, styles):
    status = overall_status(results)
    cover_rows = [
        ["Model", model_name],
        ["Date / time", f"{datetime.datetime.now():%Y-%m-%d %H:%M}"],
        ["Overall status", status],
        ["Steps run", str(len(results))],
    ]
    table = _make_table(["Item", "Value"], cover_rows, styles, column_widths=[50 * mm, 150 * mm])
    return [Paragraph(pdf_text(REPORT_TITLE), styles["title"]), Spacer(1, 4 * mm), table,
            Spacer(1, 8 * mm)]


def _inputs_block(user_inputs, styles):
    """Table of every user input (name, value). Nothing when user_inputs is None."""
    if user_inputs is None:
        return []
    rows = []
    for name, value in user_inputs.items():
        rows.append([name, value])
    table = _make_table(["Input", "Value"], rows, styles, column_widths=[70 * mm, 130 * mm])
    return [Paragraph("Inputs", styles["heading"]), table, Spacer(1, 8 * mm)]


def _summary_block(results, styles):
    rows = []
    for result in results:
        rows.append([result.title, result.status, key_message(result)])
    widths = [70 * mm, 22 * mm, USABLE_WIDTH - 92 * mm]
    table = _make_table(["Step", "Status", "Key message"], rows, styles, column_widths=widths)
    return [Paragraph("Summary", styles["heading"]), table]


def _step_section(result, styles):
    """Everything about one step: heading, lines, messages, detail tables."""
    heading = Paragraph(pdf_text(f"{result.title}   [{result.status}]"), styles["heading"])
    first_parts = [Spacer(1, 8 * mm), heading]
    if result.lines:
        first_parts.append(_lines_table(result.lines, styles))
    parts = [KeepTogether(first_parts)]          # do not leave a heading alone at the bottom of a page
    if result.messages:
        parts.append(Spacer(1, 3 * mm))
        parts.append(_messages_table(result.messages, styles))
    for table in result.tables:
        parts.append(Spacer(1, 4 * mm))
        parts.append(Paragraph(pdf_text(table["title"]), styles["small_heading"]))
        parts.append(_make_table(table["headers"], table["rows"], styles))
    if result.tables_used:
        parts.append(Spacer(1, 2 * mm))
        used = "ETABS tables used: " + ", ".join(result.tables_used)
        parts.append(Paragraph(pdf_text(used), styles["normal"]))
    return parts


def _lines_table(lines, styles):
    rows = []
    for line in lines:
        rows.append([line["label"], line["value"], line["unit"], line["limit"], line["status"]])
    widths = [90 * mm, 45 * mm, 25 * mm, USABLE_WIDTH - 182 * mm, 22 * mm]
    return _make_table(["Item", "Value", "Unit", "Limit", "Status"], rows, styles, column_widths=widths)


def _messages_table(messages, styles):
    rows = []
    for message in messages:
        rows.append([message["status"], message["text"]])
    widths = [22 * mm, USABLE_WIDTH - 22 * mm]
    return _make_table(["Status", "Message"], rows, styles, column_widths=widths)


# ============================================================================= building a table
def _make_table(headers, rows, styles, column_widths=None):
    """A grid table with a grey header row (repeated on each page) and coloured status cells."""
    if not headers:
        headers = [""]                                # reportlab cannot draw a table with no columns
    font_name = styles["normal"].fontName
    font_size = _font_size_for(len(headers))
    cell_style = _cell_style(font_name, font_size)
    fixed_rows = []
    for row in rows:
        fixed_rows.append(_same_length(row, len(headers)))
    if column_widths is None:
        column_widths = _automatic_column_widths(headers, fixed_rows)

    header_style = _cell_style(FONT_BOLD, font_size)
    data = [_paragraph_row(headers, header_style)]
    for row in fixed_rows:
        data.append(_paragraph_row(row, cell_style))
    table = Table(data, colWidths=column_widths, repeatRows=1, hAlign="LEFT")
    table.setStyle(_table_style(fixed_rows))
    return table


def _same_length(row, length):
    """reportlab needs every row as long as the header: pad short rows, cut long ones."""
    fixed = list(row)[:length]
    while len(fixed) < length:
        fixed.append("")
    return fixed


def _paragraph_row(values, cell_style):
    cells = []
    for value in values:
        cells.append(Paragraph(pdf_text(value), cell_style))
    return cells


def _font_size_for(number_of_columns):
    """Wide tables get a smaller font so they fit across the page."""
    if number_of_columns <= 8:
        return 8
    if number_of_columns <= 12:
        return 7
    return 6


def _automatic_column_widths(headers, rows):
    """Share the page width between the columns, in proportion to their longest text."""
    longest = []
    for column_index, header in enumerate(headers):
        length = len(str(header))
        for row in rows[:200]:                        # the first 200 rows are enough to judge
            if column_index < len(row):
                length = max(length, len(format_value(row[column_index])))
        longest.append(min(max(length, 4), 40))       # not too narrow, not too wide
    total = sum(longest)
    widths = []
    for length in longest:
        widths.append(USABLE_WIDTH * length / total)
    return widths


def _table_style(rows):
    commands = [
        ("BACKGROUND", (0, 0), (-1, 0), HEADER_COLOR),
        ("GRID", (0, 0), (-1, -1), 0.4, GRID_COLOR),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("TOPPADDING", (0, 0), (-1, -1), 2),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 2),
    ]
    for row_index, row in enumerate(rows, start=1):           # row 0 is the header
        for column_index, value in enumerate(row):
            color = STATUS_COLORS.get(value) if isinstance(value, str) else None
            if color is not None:
                commands.append(("BACKGROUND", (column_index, row_index),
                                 (column_index, row_index), color))
    return TableStyle(commands)


def draw_footer(canvas, document):
    """reportlab calls this on every page. The model name was stored on the document."""
    canvas.saveState()
    canvas.setFont(FONT_REGULAR, 7)
    footer_text = f"{REPORT_TITLE}   |   {document.model_name}   |   page {document.page}"
    if FONT_REGULAR == "Helvetica":
        footer_text = footer_text.replace("–", "-")
    canvas.drawString(MARGIN, 8 * mm, footer_text)
    canvas.restoreState()
