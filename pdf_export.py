"""PDF report generator (ReportLab) for Abdullah's Wedding Guest Manager."""

from __future__ import annotations

from datetime import datetime
from io import BytesIO
from typing import List

import pandas as pd
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import mm
from reportlab.platypus import (
    PageBreak,
    Paragraph,
    SimpleDocTemplate,
    Spacer,
    Table,
    TableStyle,
)

HEADER_BG = colors.HexColor("#1F4E78")
SUBHEADER_BG = colors.HexColor("#D9E2F3")
TOTAL_BG = colors.HexColor("#E8EEF5")
ZEBRA_BG = colors.HexColor("#F7F9FC")
BORDER_COLOR = colors.HexColor("#C5CED9")


def _add_page_number(canvas, doc) -> None:
    canvas.saveState()
    canvas.setFont("Helvetica", 8)
    canvas.setFillColor(colors.grey)
    canvas.drawRightString(
        doc.pagesize[0] - 15 * mm,
        10 * mm,
        f"Page {doc.page}",
    )
    canvas.restoreState()


def _build_summary_elements(
    loc_summary: pd.DataFrame,
    func_summary: pd.DataFrame,
    functions: List[str],
    styles,
    title: str,
) -> list:
    elements = []

    title_style = ParagraphStyle(
        "ReportTitle",
        parent=styles["Heading1"],
        fontSize=16,
        textColor=HEADER_BG,
        spaceAfter=4,
    )
    subtitle_style = ParagraphStyle(
        "ReportSubtitle",
        parent=styles["Normal"],
        fontSize=9,
        textColor=colors.grey,
        spaceAfter=12,
    )
    section_style = ParagraphStyle(
        "SectionHeading",
        parent=styles["Heading2"],
        fontSize=12,
        textColor=HEADER_BG,
        spaceBefore=10,
        spaceAfter=6,
    )

    elements.append(Paragraph(title, title_style))
    elements.append(
        Paragraph(
            f"Generated on {datetime.now().strftime('%d %b %Y, %H:%M')}",
            subtitle_style,
        )
    )

    # 1. Location x Function Summary Table
    elements.append(Paragraph("1. Total People & Invitation Cards by Location and Function", section_style))

    headers = ["Location", "Entries"] + functions + ["Cards Needed"]
    table_data = [headers]

    for _, row in loc_summary.iterrows():
        line = [str(row["Location"]), int(row["Entries"])]
        for fn in functions:
            line.append(int(row[fn]))
        line.append(int(row["Cards Needed"]))
        table_data.append(line)

    # Grand total row
    grand_row = ["GRAND TOTAL", int(loc_summary["Entries"].sum())]
    for fn in functions:
        grand_row.append(int(loc_summary[fn].sum()))
    grand_row.append(int(loc_summary["Cards Needed"].sum()))
    table_data.append(grand_row)

    # Column widths (A4 portrait usable width ~ 180mm)
    num_cols = len(headers) - 1
    loc_width = 72 * mm
    other_width = (180 * mm - loc_width) / max(1, num_cols)
    col_widths = [loc_width] + [other_width] * num_cols

    loc_table = Table(table_data, colWidths=col_widths, repeatRows=1)
    loc_table.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, 0), HEADER_BG),
                ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
                ("FONTSIZE", (0, 0), (-1, 0), 9.5),
                ("ALIGN", (0, 0), (0, -1), "LEFT"),
                ("ALIGN", (1, 0), (-1, -1), "RIGHT"),
                ("FONTNAME", (0, 1), (-1, -2), "Helvetica"),
                ("FONTSIZE", (0, 1), (-1, -2), 9),
                ("ROWBACKGROUNDS", (0, 1), (-1, -2), [colors.white, ZEBRA_BG]),
                # Grand Total row styling
                ("BACKGROUND", (0, -1), (-1, -1), TOTAL_BG),
                ("FONTNAME", (0, -1), (-1, -1), "Helvetica-Bold"),
                ("FONTSIZE", (0, -1), (-1, -1), 9.5),
                ("LINEABOVE", (0, -1), (-1, -1), 1.2, HEADER_BG),
                ("GRID", (0, 0), (-1, -1), 0.4, BORDER_COLOR),
                ("TOPPADDING", (0, 0), (-1, -1), 6),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
                ("LEFTPADDING", (0, 0), (-1, -1), 6),
                ("RIGHTPADDING", (0, 0), (-1, -1), 6),
            ]
        )
    )
    elements.append(loc_table)
    elements.append(Spacer(1, 8 * mm))

    # 2. Summary by Function Table
    elements.append(Paragraph("2. Total People by Function", section_style))
    fn_headers = ["Function", "Invited Entries (Families)", "Total People"]
    fn_data = [fn_headers]
    for _, row in func_summary.iterrows():
        fn_data.append(
            [
                str(row["Function"]),
                int(row["Invited Entries"]),
                int(row["Total People"]),
            ]
        )

    fn_table = Table(fn_data, colWidths=[72 * mm, 54 * mm, 54 * mm], repeatRows=1)
    fn_table.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, 0), HEADER_BG),
                ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
                ("FONTSIZE", (0, 0), (-1, 0), 9.5),
                ("ALIGN", (0, 0), (0, -1), "LEFT"),
                ("ALIGN", (1, 0), (-1, -1), "RIGHT"),
                ("FONTNAME", (0, 1), (-1, -1), "Helvetica"),
                ("FONTSIZE", (0, 1), (-1, -1), 9),
                ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, ZEBRA_BG]),
                ("GRID", (0, 0), (-1, -1), 0.4, BORDER_COLOR),
                ("TOPPADDING", (0, 0), (-1, -1), 6),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
                ("LEFTPADDING", (0, 0), (-1, -1), 6),
                ("RIGHTPADDING", (0, 0), (-1, -1), 6),
            ]
        )
    )
    elements.append(fn_table)

    return elements


def generate_summary_pdf(
    loc_summary: pd.DataFrame,
    func_summary: pd.DataFrame,
    functions: List[str],
) -> bytes:
    """Generate a concise PDF with totals per location and function."""
    buf = BytesIO()
    doc = SimpleDocTemplate(
        buf,
        pagesize=A4,
        leftMargin=15 * mm,
        rightMargin=15 * mm,
        topMargin=15 * mm,
        bottomMargin=16 * mm,
        title="Abdullah Wedding - Location & Function Summary",
    )
    styles = getSampleStyleSheet()
    elements = _build_summary_elements(
        loc_summary,
        func_summary,
        functions,
        styles,
        title="Abdullah's Wedding — Summary by Location & Function",
    )
    doc.build(elements, onFirstPage=_add_page_number, onLaterPages=_add_page_number)
    return buf.getvalue()


def generate_full_report_pdf(
    df: pd.DataFrame,
    loc_summary: pd.DataFrame,
    func_summary: pd.DataFrame,
    functions: List[str],
) -> bytes:
    """Generate a full PDF with Summary tables + per-location guest tables and subtotals."""
    buf = BytesIO()
    doc = SimpleDocTemplate(
        buf,
        pagesize=A4,
        leftMargin=15 * mm,
        rightMargin=15 * mm,
        topMargin=15 * mm,
        bottomMargin=16 * mm,
        title="Abdullah Wedding - Full Guest Report by Location",
    )
    styles = getSampleStyleSheet()
    elements = _build_summary_elements(
        loc_summary,
        func_summary,
        functions,
        styles,
        title="Abdullah's Wedding — Complete Guest List & Totals",
    )

    loc_heading_style = ParagraphStyle(
        "LocHeading",
        parent=styles["Heading2"],
        fontSize=12,
        textColor=HEADER_BG,
        spaceBefore=8,
        spaceAfter=5,
    )

    elements.append(PageBreak())

    headers = ["S.N", "Guest Name"] + functions + ["Cards", "Remark"]
    # Column widths summing to 180mm
    sn_w = 12 * mm
    name_w = 66 * mm
    rem_w = 24 * mm
    num_w = (180 * mm - sn_w - name_w - rem_w) / max(1, len(functions) + 1)
    col_widths = [sn_w, name_w] + [num_w] * (len(functions) + 1) + [rem_w]

    for loc_name in loc_summary["Location"].tolist():
        loc_df = df[df["Location"] == loc_name].reset_index(drop=True)
        if loc_df.empty:
            continue

        elements.append(Paragraph(f"Location: {loc_name} ({len(loc_df)} entries)", loc_heading_style))

        rows = [headers]
        for idx, r in loc_df.iterrows():
            line = [idx + 1, str(r["Name"])]
            for fn in functions:
                line.append(int(r[fn]))
            line.append(int(r["Cards"]))
            line.append(str(r["Remark"] or ""))
            rows.append(line)

        subtotal = ["", f"TOTAL — {loc_name}"]
        for fn in functions:
            subtotal.append(int(loc_df[fn].sum()))
        subtotal.append(int(loc_df["Cards"].sum()))
        subtotal.append("")
        rows.append(subtotal)

        t = Table(rows, colWidths=col_widths, repeatRows=1)
        t.setStyle(
            TableStyle(
                [
                    ("BACKGROUND", (0, 0), (-1, 0), HEADER_BG),
                    ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                    ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
                    ("FONTSIZE", (0, 0), (-1, 0), 8.5),
                    ("ALIGN", (0, 0), (0, -1), "CENTER"),
                    ("ALIGN", (1, 0), (1, -1), "LEFT"),
                    ("ALIGN", (2, 0), (-2, -1), "RIGHT"),
                    ("ALIGN", (-1, 0), (-1, -1), "LEFT"),
                    ("FONTNAME", (0, 1), (-1, -2), "Helvetica"),
                    ("FONTSIZE", (0, 1), (-1, -2), 8.5),
                    ("ROWBACKGROUNDS", (0, 1), (-1, -2), [colors.white, ZEBRA_BG]),
                    ("BACKGROUND", (0, -1), (-1, -1), TOTAL_BG),
                    ("FONTNAME", (0, -1), (-1, -1), "Helvetica-Bold"),
                    ("FONTSIZE", (0, -1), (-1, -1), 8.5),
                    ("LINEABOVE", (0, -1), (-1, -1), 1.0, HEADER_BG),
                    ("GRID", (0, 0), (-1, -1), 0.35, BORDER_COLOR),
                    ("TOPPADDING", (0, 0), (-1, -1), 4),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
                    ("LEFTPADDING", (0, 0), (-1, -1), 4),
                    ("RIGHTPADDING", (0, 0), (-1, -1), 4),
                ]
            )
        )
        elements.append(t)
        elements.append(Spacer(1, 8 * mm))

    doc.build(elements, onFirstPage=_add_page_number, onLaterPages=_add_page_number)
    return buf.getvalue()
