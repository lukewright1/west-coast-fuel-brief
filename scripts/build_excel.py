"""Build one Excel workbook per month from data/settlements.json, laid out like the
monthly pricing sheet: dates across row 2, Brent and WTI below, month-to-date
average in column B, the WTI-Brent spread, and a line chart of both prices."""
import calendar, datetime, json, os
from openpyxl import Workbook
from openpyxl.chart import LineChart, Reference
from openpyxl.chart.text import RichText
from openpyxl.drawing.text import CharacterProperties, Paragraph, ParagraphProperties
from openpyxl.styles import Alignment, Border, Font, Side
from openpyxl.utils import get_column_letter

ROOT = os.path.join(os.path.dirname(__file__), "..")
FONT = "Aptos Narrow"
BRENT, WTI = "0E4B43", "C7802A"  # the same two colors the website uses for Brent and WTI
MONEY = '_("$"* #,##0.00_);_("$"* \\(#,##0.00\\);_("$"* "-"??_);_(@_)'


def build(month, rows):
    year, mon = int(month[:4]), int(month[5:])
    name = "%s %d" % (calendar.month_name[mon], year)
    days = [datetime.date(year, mon, d) for d in range(1, calendar.monthrange(year, mon)[1] + 1)]
    days = [d for d in days if d.weekday() < 5]
    by = {r["date"]: r for r in rows}
    last = get_column_letter(2 + len(days))

    wb = Workbook()
    ws = wb.active
    ws.title = name
    bold, plain = Font(name=FONT, size=11, bold=True), Font(name=FONT, size=11)
    ws["C1"] = "%s Brent & WTI Crude Prices" % name
    ws["C1"].font = Font(name=FONT, size=12, bold=True)
    ws["C1"].alignment = Alignment(horizontal="center")
    ws.merge_cells("C1:Q1")
    ws["B2"] = "Month to date \naverage"
    ws["B2"].font = bold
    ws["B2"].alignment = Alignment(wrap_text=True, horizontal="center")
    ws.row_dimensions[2].height = 30
    for label, row in (("Brent", 3), ("WTI", 4), ("WTI-Brent  Spread", 5), ("Source", 6)):
        ws.cell(row=row, column=1, value=label).font = bold
    ws["B3"] = "=AVERAGE(C3:%s3)" % last
    ws["B4"] = "=AVERAGE(C4:%s4)" % last
    ws["B5"] = "=B4-B3"
    color = {3: Font(name=FONT, size=11, bold=True, color=BRENT), 4: Font(name=FONT, size=11, bold=True, color=WTI)}
    for ref, row in (("B3", 3), ("B4", 4)):
        ws[ref].font, ws[ref].number_format = color[row], MONEY
    ws["B5"].font, ws["B5"].number_format = plain, MONEY

    for i, day in enumerate(days):
        col = 3 + i
        letter = get_column_letter(col)
        c = ws.cell(row=2, column=col, value=day)
        c.number_format, c.font = "[$-409]d\\-mmm;@", plain
        ws.column_dimensions[letter].width = 9.5
        r = by.get(day.isoformat())
        if not r:
            continue
        for row, key in ((3, "brent"), (4, "wti")):
            cell = ws.cell(row=row, column=col, value=r[key])
            cell.number_format, cell.font = MONEY, color[row]
        sp = ws.cell(row=5, column=col, value="=%s4-%s3" % (letter, letter))
        sp.number_format, sp.font = MONEY, plain
        src = ws.cell(row=6, column=col, value="CME" if r.get("source", "cme") == "cme" else "Unverified")
        src.font = Font(name=FONT, size=9, color="808080")
        src.alignment = Alignment(horizontal="right")
    # borders as on the pricing sheet: a rule under the WTI row, and one to the right of the average column
    line = Side(style="thin", color="000000")
    for col in range(1, 3 + len(days)):
        for row in range(2, 6):
            ws.cell(row=row, column=col).border = Border(bottom=line if row == 4 else None, right=line if col == 2 else None)
    ws.column_dimensions["A"].width = 19.3
    ws.column_dimensions["B"].width = 13

    chart = LineChart()
    chart.title = "%s\nBrent & WTI Crude Prices" % name
    chart.height, chart.width = 7.5, 19
    chart.roundedCorners = False
    chart.add_data(Reference(ws, min_col=1, max_col=2 + len(days), min_row=3, max_row=4), from_rows=True, titles_from_data=True)
    # column B holds the average, not a day: start the plotted values at column C
    for s, row in zip(chart.series, (3, 4)):
        s.val.numRef.f = "'%s'!$C$%d:$%s$%d" % (name, row, last, row)
        s.smooth = False
        s.marker.symbol = "none"
    chart.set_categories(Reference(ws, min_col=3, max_col=2 + len(days), min_row=2))
    for s, rgb in zip(chart.series, (BRENT, WTI)):
        s.graphicalProperties.line.solidFill = rgb
        s.graphicalProperties.line.width = 28575
    chart.y_axis.number_format = '"$"0.00'
    chart.y_axis.scaling.min = float(int(min(min(r["brent"], r["wti"]) for r in rows) / 5) * 5 - 5)
    chart.y_axis.majorGridlines = chart.y_axis.majorGridlines
    chart.x_axis.number_format = "d-mmm"
    chart.x_axis.delete = False
    chart.y_axis.delete = False
    chart.x_axis.txPr = RichText(bodyPr=None, p=[Paragraph(pPr=ParagraphProperties(defRPr=CharacterProperties(sz=900)), endParaRPr=CharacterProperties(sz=900))])
    chart.x_axis.txPr.properties.rot = -2700000
    chart.legend.position = "b"
    chart.legend.overlay = False
    chart.title.overlay = False
    chart.dispBlanksAs = "gap"
    ws.add_chart(chart, "A8")

    ws["A24"] = "Source: CME Group front-month settlements (first contract month listed for each trade date). Days marked Unverified in row 6 are closes from a free quote site, pending confirmation from CME."
    ws["A24"].font = Font(name=FONT, size=9, italic=True, color="808080")
    out = os.path.join(ROOT, "exports", "Monthly Pricing - %s.xlsx" % name)
    wb.save(out)
    return out


def main():
    rows = json.load(open(os.path.join(ROOT, "data", "settlements.json")))["settlements"]
    os.makedirs(os.path.join(ROOT, "exports"), exist_ok=True)
    months = sorted({r["date"][:7] for r in rows})
    for m in months[-2:]:  # current month and the one before it; older files are already final
        print("built", os.path.basename(build(m, [r for r in rows if r["date"][:7] == m])))


if __name__ == "__main__":
    main()
