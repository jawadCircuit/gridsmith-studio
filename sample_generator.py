"""Generate realistic messy workbooks for offline demos and regression testing."""
from __future__ import annotations

import datetime as _dt
import random
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


COMPANIES = [
    "Acme Corp", "ACME CORP", "Acme Corp.", "acme corp", "Acme Corporation",
    "Globex Inc", "GLOBEX", "Globex Incorporated", "Globex Inc.",
    "Initech LLC", "INITECH", "Initech L.L.C.",
    "Umbrella Health", "UMBRELLA HEALTH", "Umbrela Health",
    "Hooli", "HOOLI", "Hooli Inc", "Hooly",
    "Stark Industries", "STARK INDUSTRIES", "Stark Industires",
    "Wayne Enterprises", "WAYNE ENTERPRISES", "Wayne Enterprise",
    "Wonka Foods", "WONKA FOODS", "Wonka Food",
    "Soylent Co", "SOYLENT", "Soylent Corp",
    "Cyberdyne Systems", "CYBERDYNE", "Cyberdine Systems",
]

CITIES = [
    "New York", "new york", "NEW YORK", "N.Y.",
    "San Francisco", "san francisco", "SF",
    "London", "london", "LONDON",
    "Berlin", "berlin", "BERLIN",
    "Toronto", "toronto", "TORONTO",
    "Tokyo", "tokyo", "TOKYO",
    "Sydney", "sydney", "SYDNEY",
]

NAMES = [
    "john smith", "JOHN SMITH", "John  Smith", "jane doe", "JANE DOE",
    "robert johnson", "ROBERT JOHNSON", "mary williams", "MARY WILLIAMS",
    "michael brown", "MICHAEL BROWN", "linda davis", "LINDA DAVIS",
    "william miller", "WILLIAM MILLER", "elizabeth wilson", "ELIZABETH WILSON",
    "david moore", "DAVID MOORE", "jennifer taylor", "JENNIFER TAYLOR",
    "charles anderson", "CHARLES ANDERSON", "patricia thomas", "PATRICIA THOMAS",
    "joseph martinez", "JOSEPH MARTINEZ", "barbara garcia", "BARBARA GARCIA",
    "thomas rodriguez", "THOMAS RODRIGUEZ", "susan lee", "SUSAN LEE",
    "john o'brien", "JOHN O'BRIEN", "mary-jane watson", "MARY-JANE WATSON",
]

ENGINEERS = [
    "john smith", "JOHN SMITH", "John  Smith", "sara ali", "SARA ALI",
    "MOHAMMED RAUF", "mohammed rauf", "fatima noon", "FATIMA NOON",
    "Peter Jones", "peter jones", "Dana Wright", "DANA WRIGHT",
    "omar khan", "OMAR KHAN", "leila hassan", "LEILA HASSAN",
]

DEPARTMENTS = ["Engineering", "engineering", "ENGINEERING", "Sales", "sales", "SALES", "Marketing", "marketing", "MARKETING", "Support", "support", "SUPPORT", "Finance", "finance", "FINANCE"]

STATUSES = ["Open", "open", "OPEN", "Closed", "closed", "CLOSED", "Pending", "pending", "PENDING", "Escalated", "escalated", "ESCALATED"]

EMAILS = [
    "john.smith@example.com", "JOHN.SMITH@EXAMPLE.COM", "John.Smith@Example.com ",
    "jane.doe@example.com", "JANE.DOE@EXAMPLE.COM",
    "robert.johnson@example.com", "mary.williams@example.com",
    "michael.brown@example.com", "linda.davis@example.com",
    "william.miller@example.com", "elizabeth.wilson@example.com",
]

PHONES = [
    "(212) 555-0199", "212.555.0199", "2125550199", "+1 212 555 0199",
    "(415) 555-0111", "415-555-0111", "+14155550111",
    "(202) 555-0144", "+1 (202) 555-0144", "202 555 0144",
    "+44 20 7946 0958", "020 7946 0958",
]

MOJIBAKE = [
    "Caf" + chr(195) + chr(169) + " Deluxe",
    "M" + chr(195) + chr(188) + "ller GmbH",
    "Cr" + chr(195) + chr(168) + "me Br" + chr(195) + chr(187) + chr(195) + chr(169) + "e",
    "Se" + chr(195) + chr(177) + "or Analyst",
    "Na" + chr(195) + chr(175) + "ve Pricing",
]

BANNER = Font(size=18, bold=True, color="FFFFFF")
BANNER_FILL = PatternFill("solid", fgColor="111C31")


def _dates(rng: random.Random, count: int, style: str) -> list:
    out = []
    base = _dt.datetime(2023, 1, 1)
    for _ in range(count):
        day = base + _dt.timedelta(days=rng.randint(0, 700))
        if style == "mixed":
            choice = rng.choice(["iso", "dmy", "mdy", "text", "long", "serial", "dayfirst_clear"])
        else:
            choice = style
        if choice == "iso":
            out.append(day.strftime("%Y-%m-%d"))
        elif choice == "dmy":
            out.append(day.strftime("%d/%m/%Y"))
        elif choice == "mdy":
            out.append(day.strftime("%m/%d/%Y"))
        elif choice == "text":
            out.append(day.strftime("%d %b %Y"))
        elif choice == "long":
            out.append(day.strftime("%B %d, %Y"))
        elif choice == "serial":
            out.append((day - _dt.datetime(1899, 12, 30)).days)
        elif choice == "dayfirst_clear":
            clear = day.replace(day=rng.randint(13, 28))
            out.append(clear.strftime("%d/%m/%Y"))
    return out


def _money(rng: random.Random, low: float, high: float) -> str:
    value = round(rng.uniform(low, high), 2)
    style = rng.choice(["raw", "dollar", "usd", "paren", "comma"])
    if style == "raw":
        return value
    if style == "dollar":
        return f"${value:,.2f}"
    if style == "usd":
        return f"USD {value:,.2f}"
    if style == "paren":
        return f"({abs(value):,.2f})" if rng.random() < 0.3 else f"${value:,.2f}"
    return f"{value:,.2f}"


def _write_banner(ws, title: str, subtitle: str, width: int) -> None:
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=width)
    cell = ws.cell(1, 1, title)
    cell.font = BANNER
    cell.fill = BANNER_FILL
    cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 32
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=width)
    cell = ws.cell(2, 1, subtitle)
    cell.font = Font(size=10, italic=True, color="0E7C6B")
    cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)


def build_sales_sheet(wb: Workbook, rows: int = 180, seed: int = 7) -> None:
    rng = random.Random(seed)
    ws = wb.active
    ws.title = "SALES 2024"
    headers = ["Invoice ID", "Customer Name", "Company", "Email", "Phone", "City", "Department",
               "Invoice Date", "Due Date", "Country", "Status", "Unit Price", "Quantity",
               "Discount", "Total", "Weight", "Notes"]
    _write_banner(ws, "GLOBAL SALES LEDGER   |   FY2024", "Export generated from CRM - internal use only", len(headers))
    for c, header in enumerate(headers, start=1):
        cell = ws.cell(3, c, header)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="0E7C6B")
    ws.freeze_panes = "A4"
    start_row = 4
    for i in range(rows):
        r = start_row + i
        doc = f"INV-{100000 + rng.randint(0, 99999)}"
        price = round(rng.uniform(20, 2500), 2)
        qty = rng.choice([1, 2, 3, 5, 8, 12, 20, 40, 100, 250])
        discount = rng.choice(["0%", "5%", "10%", "12.5%", "0.05", "0.1", ""])
        total = round(price * qty, 2)
        values = [
            doc,
            rng.choice(NAMES) if rng.random() > 0.03 else None,
            rng.choice(COMPANIES),
            rng.choice(EMAILS),
            rng.choice(PHONES),
            rng.choice(CITIES),
            rng.choice(DEPARTMENTS),
            _dates(rng, 1, "mixed")[0],
            _dates(rng, 1, "mixed")[0],
            rng.choice(["USA", "USA ", " USA", "United States", "US"]),
            rng.choice(STATUSES),
            _money(rng, 20, 2500),
            qty,
            discount,
            None,
            f"{rng.uniform(0.5, 50):.2f} kg" if rng.random() > 0.3 else f"{rng.uniform(1, 110):.0f} lb",
            rng.choice([None, "  rush  order ", "VIP account", "Cancelled delivery", "PRIORITY", "cancelled delivery", rng.choice(MOJIBAKE)]),
        ]
        for c, value in enumerate(values, start=1):
            ws.cell(r, c, value)
        ws.cell(r, 15).value = f"=K{r}*M{r}"
        ws.cell(r, 15).number_format = "#,##0.00"
    ws.cell(3, 12).value = "Unit Price"
    # Broken formulas further down the ledger.
    broken = [
        f"=VLOOKUP(A{start_row},CUSTOMER_MASTER!A:D,4,FALSE)",
        f"=SUM(K{start_row}:K{start_row + 2}",
        f"=K{start_row}/*2",
        f"=IFERROR(1/0,0)+NOPE(1)",
        f"=M{start_row}/K{start_row}",
        f"=AVERAGE(K{start_row}:K{start_row + 5000})",
        f"=XLOOKUP(A{start_row},A:A,B:B)",
        f"=IF(L{start_row}=\"Open\", 1, 0",
        f"=SUM(K{start_row}:K{start_row + 1})+N",
        f"=SUMM(K{start_row}:K{start_row + 4})",
    ]
    for offset, formula in enumerate(broken[:6]):
        ws.cell(start_row + rows + 3 + offset, 15).value = formula
    # Hardcoded replacements inside the live Total column.
    for i in (4, 11, 23, 39, 57):
        ws.cell(start_row + i, 15).value = float(round(rng.uniform(100, 9000), 2))
    # Exact duplicates and near duplicates.
    for src, dst in ((4, 40), (7, 41), (12, 42)):
        for c in range(1, 15):
            ws.cell(start_row + dst, c).value = ws.cell(start_row + src, c).value
    ws.cell(start_row + 43, 2).value = "JOHN SMITH "
    ws.cell(start_row + 43, 3).value = "ACME CORP"
    ws.cell(start_row + 43, 1).value = ws.cell(start_row + 4, 1).value
    # Ghost rows and column: whitespace-only cells everywhere.
    for r in (start_row + 60, start_row + 61):
        for c in range(1, 12):
            ws.cell(r, c).value = "   " if c % 2 else chr(160)
    for r in range(start_row, start_row + 12):
        ws.cell(r, 19).value = chr(8203)
    # Outliers and impossible negatives.
    ws.cell(start_row + 8, 12).value = 987654.32
    ws.cell(start_row + 9, 12).value = -1200.0
    ws.cell(start_row + 33, 13).value = 500000
    ws.cell(start_row + 71, 13).value = -5
    ws.cell(start_row + 50, 1).value = ws.cell(start_row + 4, 1).value
    ws.column_dimensions["A"].width = 14
    ws.column_dimensions["B"].width = 22


def build_hr_sheet(wb: Workbook, rows: int = 60, seed: int = 11) -> None:
    rng = random.Random(seed)
    ws = wb.create_sheet("People")
    headers = ["Employee ID", "Engineer", "Department", "Hire Date", "Salary", "Bonus", "Travel Cost", "Region", "Notes"]
    _write_banner(ws, "HR MASTER LIST", "Confidential - payroll extract", len(headers))
    for c, header in enumerate(headers, start=1):
        cell = ws.cell(3, c, header)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="111C31")
    ws.cell(5, 1).value = " "
    regions = ["EMEA", "emea", "APAC", "apac", "AMER", "amer"]
    for i in range(rows):
        r = 4 + i
        salary = round(rng.uniform(45000, 210000), -2)
        bonus = round(salary * rng.uniform(0.02, 0.2), 2)
        values = [
            f"E{2000 + i}",
            rng.choice(ENGINEERS),
            rng.choice(DEPARTMENTS),
            _dates(rng, 1, "dayfirst_clear")[0],
            f"${salary:,.0f}",
            bonus,
            f"({rng.uniform(100, 900):.2f})" if rng.random() < 0.15 else f"${rng.uniform(100, 9000):,.2f}",
            rng.choice(regions),
            rng.choice([None, "  ", "internal", "INTERNAL", "Contractor"]),
        ]
        for c, value in enumerate(values, start=1):
            ws.cell(r, c, value)
    ws.cell(4 + rows + 2, 1).value = "Generated by HRIS"


def build_summary_sheet(wb: Workbook, seed: int = 3) -> None:
    rng = random.Random(seed)
    ws = wb.create_sheet("Summary")
    ws["A1"] = "REGIONAL ROLLUP"
    ws["A1"].font = Font(size=16, bold=True, color="FFFFFF")
    ws["A1"].fill = BANNER_FILL
    headers = ["Region", "Revenue", "Cost", "Margin", "Bookings"]
    for c, header in enumerate(headers, start=1):
        cell = ws.cell(3, c, header)
        cell.font = Font(bold=True)
    regions = ["EMEA", "APAC", "AMER", "LATAM"]
    for i, region in enumerate(regions):
        r = 4 + i
        ws.cell(r, 1, region)
        ws.cell(r, 2, f"${rng.uniform(1e6, 9e6):,.2f}")
        ws.cell(r, 3, f"${rng.uniform(5e5, 5e6):,.2f}")
        ws.cell(r, 4).value = f"=(B{r}-C{r})/B{r}"
        ws.cell(r, 4).number_format = "0.0%"
        ws.cell(r, 5, rng.randint(100, 900))
    ws.cell(8, 1, "Total")
    ws.cell(8, 2).value = "=SUM(B4:B7)"
    ws.cell(8, 3).value = "=SUM(C4:C7"
    ws.cell(8, 5).value = "=SUMM(E4:E7)"


def generate_nightmare_workbook(path: str | Path, rows: int = 180, seed: int = 7) -> Path:
    wb = Workbook()
    build_sales_sheet(wb, rows=rows, seed=seed)
    build_hr_sheet(wb, rows=max(20, rows // 2), seed=seed + 1)
    build_summary_sheet(wb, seed=seed + 2)
    wb.properties.title = "Nightmare Audit Demo"
    wb.properties.creator = "Gridsmith Studio Sample Generator"
    target = Path(path)
    target.parent.mkdir(parents=True, exist_ok=True)
    wb.save(target)
    return target


def generate_simple_workbook(path: str | Path, rows: int = 40) -> Path:
    wb = Workbook()
    ws = wb.active
    ws.title = "Data"
    ws.append(["Name", "Email", "Amount"])
    for i in range(rows):
        ws.append([f"user {i}", f"User{i}@Example.com", f"${i * 10}.00"])
    target = Path(path)
    wb.save(target)
    return target


if __name__ == "__main__":
    out = generate_nightmare_workbook(Path(__file__).resolve().parent / "Nightmare_Audit_Demo.xlsx")
    print(f"Generated {out}")
