#!/usr/bin/env python3
"""Rebuild samples/. Every name, address and amount here is invented."""
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.platypus import SimpleDocTemplate, Table

out = Path(__file__).parent / "samples"
out.mkdir(exist_ok=True)

# 1. Semicolon CSV in cp1252, European decimals, a blank line, an extra column
(out / "shop_export.csv").write_bytes("\r\n".join([
    "Order No;Client;E-mail;Date;Total;Internal note",
    "ORD-1001;  José  Almeida ;JOSE@example.com;03/11/2026;1.234,50;",
    "ORD-1002;Marta Nunes;marta@example.com;04/11/2026;89,90;gift",
    "",
    "ORD-1003;Café Central;contact@example;05/11/2026;45,00;",
    "ORD-1004;;anon@example.com;05/11/2026;12,00;",
    "ORD-1002;Marta Nunes;marta@example.com;04/11/2026;89,90;gift",
    "ORD-1005;Rui Costa;;31/02/2026;30,00;",
    "ORD-1006;Ana Prata;ana@example.com;06/11/2026;1,250;",
]).encode("cp1252"))

# 2. Excel with other headers, real dates and numbers
wb = Workbook()
ws = wb.active
for row in [
    ["Ref.", "Customer name", "Mail", "Ordered on", "Value (EUR)"],
    ["ORD-2001", "Northwind Demo", "ops@example.org", datetime(2026, 11, 7), 310.4],
    ["ORD-2002", "Lena Vogt", "lena@example.org", "08.11.2026", "75.00"],
    ["ORD-1001", "Jose Almeida", "jose@example.com", datetime(2026, 11, 3), 1234.5],
    ["2003", "Paul Reed", "paul@example.org", datetime(2026, 11, 9), 20],
    ["ORD-2004", "Iris Holm", "iris@example.org", datetime(2026, 11, 9), -15],
    ["ORD-2005", "Sam Okoro", "sam@example.org", datetime(2026, 11, 10), "tbc"],
]:
    ws.append(row)
wb.save(out / "partner_orders.xlsx")

# 3. Text PDF whose header repeats on every page
rows = [["Order", "Client", "E-mail", "Date", "Total"]]
rows += [[f"ORD-3{i:03d}", f"Demo Customer {i}", f"c{i}@example.net", f"2026-11-{i % 28 + 1:02d}", f"{i * 7.25:.2f}"]
         for i in range(1, 61)]
doc = SimpleDocTemplate(str(out / "invoice_list.pdf"), pagesize=A4, invariant=1)
doc.build([Table(rows, repeatRows=1, style=[("GRID", (0, 0), (-1, -1), 0.5, colors.black)])])
print("samples written to", out)
