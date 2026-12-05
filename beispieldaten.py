from datetime import date
from openpyxl import Workbook

# Erfundene Rechnungen. Einige enthalten absichtlich Fehler,
# damit wir sie spaeter mit dem Pruefskript finden koennen.
zeilen = [
    ["R-1001", date(2026, 11, 2),  "Büro Müller GmbH",    120.50, "Büro",     "bezahlt"],
    ["R-1002", date(2026, 11, 3),  "Telekom",              59.99, "Telefon",  "offen"],
    ["R-1003", date(2026, 11, 5),  None,                  300.00, "Material", "offen"],    # Lieferant fehlt
    ["R-1004", date(2026, 11, 6),  "Stadtwerke Fulda",    -45.00, "Energie",  "bezahlt"],  # negativer Betrag
    ["R-1002", date(2026, 11, 8),  "Telekom",              59.99, "Telefon",  "offen"],    # doppelte Nummer
    ["R-1006", "gestern",          "Buchhandlung Weber",   24.90, "Büro",     "bezahlt"],  # kein gueltiges Datum
    ["R-1007", date(2026, 11, 10), "IT-Shop Fulda",       899.00, None,       "offen"],    # Kategorie fehlt
    ["R-1008", date(2026, 11, 12), "Büro Müller GmbH",     75.00, "Büro",     "bezahlt"],
]

wb = Workbook()
ws = wb.active
ws.title = "Rechnungen"
ws.append(["Rechnungsnummer", "Datum", "Lieferant", "Betrag", "Kategorie", "Status"])
for zeile in zeilen:
    ws.append(zeile)

wb.save("rechnungen.xlsx")
print("rechnungen.xlsx wurde erstellt mit", len(zeilen), "Rechnungen.")
