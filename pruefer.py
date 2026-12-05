import sys
from datetime import date
from openpyxl import Workbook, load_workbook

PFLICHTFELDER = ["Rechnungsnummer", "Datum", "Lieferant", "Betrag", "Kategorie"]


def lese_zeilen(pfad):
    """Liest die Excel-Datei und gibt (Zeilennummer, Daten) zurueck."""
    ws = load_workbook(pfad).active
    kopf = [zelle.value for zelle in ws[1]]
    zeilen = []
    for nr, werte in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
        zeilen.append((nr, dict(zip(kopf, werte))))
    return zeilen


def ist_leer(wert):
    return wert is None or (isinstance(wert, str) and wert.strip() == "")


def pruefe_pflichtfelder(zeilen):
    funde = []
    for nr, z in zeilen:
        for feld in PFLICHTFELDER:
            if ist_leer(z.get(feld)):
                funde.append((nr, "Pflichtfeld fehlt", f"{feld} ist leer"))
    return funde


def pruefe_betrag(zeilen):
    funde = []
    for nr, z in zeilen:
        betrag = z.get("Betrag")
        if ist_leer(betrag):
            continue  # fehlende Betraege meldet schon pruefe_pflichtfelder
        if not isinstance(betrag, (int, float)):
            funde.append((nr, "Betrag ungueltig", f"'{betrag}' ist keine Zahl"))
        elif betrag <= 0:
            funde.append((nr, "Betrag ungueltig", f"Betrag {betrag} ist nicht positiv"))
    return funde


def pruefe_datum(zeilen):
    funde = []
    for nr, z in zeilen:
        datum = z.get("Datum")
        if not ist_leer(datum) and not isinstance(datum, date):
            funde.append((nr, "Datum ungueltig", f"'{datum}' ist kein Datum"))
    return funde


def pruefe_doppelte_nummern(zeilen):
    funde = []
    gesehen = {}  # Rechnungsnummer -> erste Zeile
    for nr, z in zeilen:
        nummer = z.get("Rechnungsnummer")
        if ist_leer(nummer):
            continue
        if nummer in gesehen:
            funde.append((nr, "Doppelte Rechnungsnummer",
                          f"{nummer} kommt schon in Zeile {gesehen[nummer]} vor"))
        else:
            gesehen[nummer] = nr
    return funde


def schreibe_bericht(funde, pfad):
    wb = Workbook()
    ws = wb.active
    ws.title = "Auffaelligkeiten"
    ws.append(["Zeile", "Regel", "Meldung"])
    for fund in funde:
        ws.append(list(fund))
    wb.save(pfad)


def main():
    datei = sys.argv[1] if len(sys.argv) > 1 else "rechnungen.xlsx"
    zeilen = lese_zeilen(datei)

    funde = []
    funde += pruefe_pflichtfelder(zeilen)
    funde += pruefe_betrag(zeilen)
    funde += pruefe_datum(zeilen)
    funde += pruefe_doppelte_nummern(zeilen)
    funde.sort()  # nach Zeilennummer sortieren

    print(f"Geprueft: {len(zeilen)} Zeilen aus {datei}")
    if not funde:
        print("Keine Auffaelligkeiten gefunden.")
        return
    for nr, regel, meldung in funde:
        print(f"  Zeile {nr}: {regel} - {meldung}")
    schreibe_bericht(funde, "bericht.xlsx")
    print(f"{len(funde)} Auffaelligkeiten gefunden. Bericht: bericht.xlsx")


if __name__ == "__main__":
    main()
    