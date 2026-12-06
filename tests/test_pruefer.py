from datetime import date
from pathlib import Path

from pruefer import (
    ist_leer,
    lese_zeilen,
    pruefe_betrag,
    pruefe_datum,
    pruefe_doppelte_nummern,
    pruefe_pflichtfelder,
)


def test_ist_leer_erkennt_leere_werte():
    assert ist_leer(None)
    assert ist_leer("   ")
    assert not ist_leer("Text")
    assert not ist_leer(0)


def test_negativer_betrag_wird_gemeldet():
    funde = pruefe_betrag([(2, {"Betrag": -5})])
    assert len(funde) == 1
    assert funde[0][0] == 2


def test_positiver_betrag_ist_in_ordnung():
    assert pruefe_betrag([(2, {"Betrag": 10.5})]) == []


def test_betrag_als_text_wird_gemeldet():
    funde = pruefe_betrag([(2, {"Betrag": "abc"})])
    assert len(funde) == 1


def test_datum_als_text_wird_gemeldet():
    funde = pruefe_datum([(2, {"Datum": "gestern"})])
    assert len(funde) == 1


def test_echtes_datum_ist_in_ordnung():
    assert pruefe_datum([(2, {"Datum": date(2026, 11, 2)})]) == []


def test_doppelte_rechnungsnummer_wird_gemeldet():
    zeilen = [
        (2, {"Rechnungsnummer": "R-1"}),
        (3, {"Rechnungsnummer": "R-1"}),
    ]
    funde = pruefe_doppelte_nummern(zeilen)
    assert len(funde) == 1
    assert funde[0][0] == 3
    assert "Zeile 2" in funde[0][2]


def test_fehlendes_pflichtfeld_wird_gemeldet():
    zeile = {
        "Rechnungsnummer": "R-1",
        "Datum": date(2026, 11, 2),
        "Lieferant": None,
        "Betrag": 5,
        "Kategorie": "Büro",
    }
    funde = pruefe_pflichtfelder([(2, zeile)])
    assert len(funde) == 1
    assert "Lieferant" in funde[0][2]


def test_vollstaendige_zeile_hat_keine_funde():
    zeile = {
        "Rechnungsnummer": "R-1",
        "Datum": date(2026, 11, 2),
        "Lieferant": "Telekom",
        "Betrag": 59.99,
        "Kategorie": "Telefon",
    }
    assert pruefe_pflichtfelder([(2, zeile)]) == []


def test_beispieldatei_enthaelt_genau_die_eingebauten_fehler():
    datei = Path(__file__).parent.parent / "rechnungen.xlsx"
    zeilen = lese_zeilen(datei)
    funde = (
        pruefe_pflichtfelder(zeilen)
        + pruefe_betrag(zeilen)
        + pruefe_datum(zeilen)
        + pruefe_doppelte_nummern(zeilen)
    )
    assert len(funde) == 5