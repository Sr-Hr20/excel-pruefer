# Excel-Prüfer

Ein kleines Python-Tool, das eine Excel-Liste mit Rechnungen nach festen Regeln
prüft und alle Auffälligkeiten in einem Bericht zusammenfasst.

## Warum dieses Projekt?

In vielen Firmen werden Excel-Listen von Hand kontrolliert: Fehlen Pflichtangaben?
Gibt es doppelte Rechnungsnummern? Stimmen die Beträge? Dieses Projekt zeigt, wie
man solche wiederkehrenden Kontrollen mit Python automatisiert, und wie man neue
Regeln einfach ergänzen kann.

## Was wird geprüft?

| Regel | Beispiel |
|---|---|
| Pflichtfelder vorhanden | Lieferant oder Kategorie ist leer |
| Betrag gültig | Betrag ist negativ, null oder keine Zahl |
| Datum gültig | in der Datumsspalte steht "gestern" |
| Keine doppelten Rechnungsnummern | R-1002 kommt zweimal vor |

## Installation und Start

Voraussetzung: Python 3.10 oder neuer.

```bash
python -m venv .venv
.venv\Scripts\activate        # Windows (PowerShell: .\.venv\Scripts\Activate.ps1)
pip install -r requirements.txt

python beispieldaten.py       # erzeugt rechnungen.xlsx mit absichtlichen Fehlern
python pruefer.py             # prüft rechnungen.xlsx und schreibt bericht.xlsx
python pruefer.py meine.xlsx  # eine andere Datei prüfen
```

Beispielausgabe:

```
Geprueft: 8 Zeilen aus rechnungen.xlsx
  Zeile 4: Pflichtfeld fehlt - Lieferant ist leer
  Zeile 5: Betrag ungueltig - Betrag -45 ist nicht positiv
  ...
5 Auffaelligkeiten gefunden. Bericht: bericht.xlsx
```

## Tests

```bash
pip install -r requirements-dev.txt
python -m pytest -v
```

Jede Regel hat eigene Tests mit kleinen, selbst gebauten Daten sowie einen Test
mit der Beispieldatei.

## Neue Regel hinzufügen

1. In `pruefer.py` eine Funktion `pruefe_...(zeilen)` schreiben. Sie bekommt die Liste von `(Zeilennummer, Daten)` und gibt eine Liste von `(Zeilennummer, Regel, Meldung)` zurück, leer, wenn alles in Ordnung ist.
2. In `main()` mit `funde += pruefe_...(zeilen)` aufrufen.
3. Einen Test in `tests/test_pruefer.py` ergänzen.
## Hinweis

Das Projekt ist als Lernprojekt mit KI-Unterstützung entstanden. Die Beispieldaten
sind erfunden. Ich habe den Code durchgearbeitet und mit Tests abgesichert.

Ein Lernprojekt von Sara Hassar · [GitHub](https://github.com/Sr-Hr20)