"""Export měsíčních reportů do CSV a PDF."""

import csv
import io
from datetime import datetime


def summarize_entries(entries):
    """Agreguje SQLite záznamy na součty hodin a volných dnů podle zaměstnance."""
    report = {}
    for entry in entries:
        names = [name.strip() for name in (entry.get("employee_names") or "").split(",") if name.strip()]
        hours = 0.0
        if not entry.get("is_free_day") and entry.get("start_time") and entry.get("end_time"):
            start = datetime.strptime(entry["start_time"], "%H:%M")
            end = datetime.strptime(entry["end_time"], "%H:%M")
            hours = max(0.0, (end - start).total_seconds() / 3600 - float(entry.get("lunch_duration") or 0))
        for name in names:
            item = report.setdefault(name, {"total_hours": 0.0, "free_days": 0})
            if entry.get("is_free_day"):
                item["free_days"] += 1
            else:
                item["total_hours"] += hours
    return {
        name: {"total_hours": round(item["total_hours"], 2), "free_days": item["free_days"]}
        for name, item in report.items()
    }


def build_csv(report_data, month, year, project_name="", daily_entries=None, period_label=""):
    """Vytvoří CSV kompatibilní s Excel Windows."""
    output = io.StringIO()
    writer = csv.writer(output, delimiter=";", lineterminator="\n")
    writer.writerow(["Projekt", project_name])
    writer.writerow(["Období", period_label or f"{month:02d}/{year}"])
    writer.writerow([])
    writer.writerow(["Zaměstnanec", "Celkem hodin", "Volné dny"])
    total_hours = 0.0
    total_free_days = 0
    for employee, data in sorted(report_data.items()):
        hours = float(data.get("total_hours", 0))
        free_days = int(data.get("free_days", 0))
        writer.writerow([employee, f"{hours:.2f}".replace(".", ","), free_days])
        total_hours += hours
        total_free_days += free_days
    writer.writerow([])
    writer.writerow(["Celkem", f"{total_hours:.2f}".replace(".", ","), total_free_days])

    if daily_entries:
        writer.writerow([])
        writer.writerow(["Denní přehled"])
        writer.writerow(["Datum", "Zaměstnanci", "Čas", "Přestávka (h)", "Typ", "Popis práce"])
        for entry in daily_entries:
            writer.writerow(
                [
                    entry.get("entry_date", ""),
                    entry.get("employee_names", ""),
                    (
                        f"{entry.get('start_time') or '00:00'}–{entry.get('end_time') or '00:00'}"
                        if not entry.get("is_free_day")
                        else ""
                    ),
                    f"{float(entry.get('lunch_duration') or 0):.2f}".replace(".", ","),
                    "volný den" if entry.get("is_free_day") else "práce",
                    entry.get("work_description", ""),
                ]
            )
    return output.getvalue().encode("utf-8-sig")


def build_pdf(report_data, month, year, project_name="", daily_entries=None, period_label=""):
    """Vytvoří jednoduchý PDF report; reportlab je jediná exportní závislost."""
    from reportlab.lib import colors
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import getSampleStyleSheet
    from reportlab.lib.units import mm
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont
    from reportlab.platypus import SimpleDocTemplate, Spacer, Table, TableStyle, Paragraph

    output = io.BytesIO()
    document = SimpleDocTemplate(output, pagesize=A4, rightMargin=18 * mm, leftMargin=18 * mm)
    styles = getSampleStyleSheet()
    font_name = "Helvetica"
    font_path = "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"
    try:
        pdfmetrics.registerFont(TTFont("HodinyUnicode", font_path))
        font_name = "HodinyUnicode"
    except Exception:
        pass
    styles["Title"].fontName = font_name
    styles["Normal"].fontName = font_name
    elements = [
        Paragraph("Evidence pracovní doby", styles["Title"]),
        Paragraph(f"Projekt: {project_name or 'Nepojmenovaný projekt'}", styles["Normal"]),
        Paragraph(
            f"Období: {period_label or f'{month:02d}/{year}'} | Vytvořeno: {datetime.now():%d.%m.%Y %H:%M}",
            styles["Normal"],
        ),
        Spacer(1, 8 * mm),
    ]
    rows = [["Zaměstnanec", "Celkem hodin", "Volné dny"]]
    total_hours = 0.0
    total_free_days = 0
    for employee, data in sorted(report_data.items()):
        hours = float(data.get("total_hours", 0))
        free_days = int(data.get("free_days", 0))
        rows.append([employee, f"{hours:.2f} h", str(free_days)])
        total_hours += hours
        total_free_days += free_days
    rows.append(["Celkem", f"{total_hours:.2f} h", str(total_free_days)])
    table = Table(rows, colWidths=[95 * mm, 45 * mm, 35 * mm])
    table.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#004EA3")),
                ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
                ("FONTNAME", (0, 0), (-1, -1), font_name),
                ("GRID", (0, 0), (-1, -1), 0.5, colors.grey),
                ("BACKGROUND", (0, -1), (-1, -1), colors.HexColor("#eaf2f8")),
                ("FONTNAME", (0, -1), (-1, -1), "Helvetica-Bold"),
                ("ALIGN", (1, 1), (-1, -1), "RIGHT"),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ]
        )
    )
    elements.append(table)

    if daily_entries:
        elements.append(Spacer(1, 6 * mm))
        elements.append(Paragraph("Denní přehled", styles["Heading2"]))
        detail_rows = [["Datum", "Zaměstnanci", "Čas", "Přestávka", "Popis"]]
        for entry in daily_entries:
            detail_rows.append(
                [
                    entry.get("entry_date", ""),
                    (entry.get("employee_names", "") or "")[:60],
                    (
                        f"{entry.get('start_time') or '00:00'}–{entry.get('end_time') or '00:00'}"
                        if not entry.get("is_free_day")
                        else "volný den"
                    ),
                    f"{float(entry.get('lunch_duration') or 0):g} h",
                    (entry.get("work_description", "") or "")[:80],
                ]
            )
        detail_table = Table(detail_rows, colWidths=[22 * mm, 55 * mm, 30 * mm, 18 * mm, 50 * mm])
        detail_table.setStyle(
            TableStyle(
                [
                    ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#004EA3")),
                    ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                    ("FONTNAME", (0, 0), (-1, -1), font_name),
                    ("GRID", (0, 0), (-1, -1), 0.5, colors.grey),
                    ("VALIGN", (0, 0), (-1, -1), "TOP"),
                    ("FONTSIZE", (0, 0), (-1, -1), 8),
                ]
            )
        )
        elements.append(detail_table)

    document.build(elements)
    return output.getvalue()
