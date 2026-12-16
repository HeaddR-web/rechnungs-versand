# Rechnungsversand

[![Tests](https://github.com/HeaddR-web/rechnungs-versand/actions/workflows/tests.yml/badge.svg)](https://github.com/HeaddR-web/rechnungs-versand/actions/workflows/tests.yml)

**Früher:** Eine Tankstelle hat jede Monatsrechnung einzeln ausgedruckt, gefaltet und per Brief verschickt, geschätzt 3 Minuten pro Rechnung.<br>
**Jetzt:** Rechnungen als Ordner aus der Kasse ziehen, im Programm auswählen, senden.

Das Programm liest die PDFs der Kasse, ordnet jede über die Kundennummer zu und schickt je Rechnung eine Mail. Was nicht eindeutig ist, bleibt liegen, statt beim falschen Kunden zu landen.

Seit Dezember 2026 im Einsatz, Kunden ohne E-Mail-Versand lassen sich in der Tabelle abschalten. Dieses Repository ist eine bereinigte Fassung zum Ansehen: Alle Firmen, Adressen und Beträge sind erfunden.

![Zehn Rechnungen: fünf sind bereit, fünf stehen unter Klären, jeweils mit Grund](bilder/pruefung.png)

Vor dem Senden: Doppelte Rechnung, Kunde will Papier, Kunde unbekannt, Dateiname und PDF widersprechen sich. Das Programm nennt den Grund und sendet nicht.

![Ergebnis: drei gesendet, eine abgelehnt, eine unklar](bilder/ergebnis.png)

Nach dem Senden: Bei der letzten Mail ist die Verbindung abgerissen. Niemand weiß, ob sie ankam, also heißt sie „unklar“ und geht nicht von selbst noch einmal raus.

## Ausprobieren

Python ab 3.9. Die Demo startet einen Attrappen-Mailserver auf dem eigenen Rechner, es geht keine echte Mail raus.

```bash
pip install -r requirements.txt
python3 demo.py
```

Im Browser den Mailtext freigeben, das angezeigte Demo-Passwort eintippen, senden.

## Entscheidungen

- **Lieber anhalten als raten.** Rechnungsnummer, Kundennummer und Datum müssen auf allen Seiten gleich sein und zum Dateinamen passen. Sonst geht die Rechnung nicht raus.
- **Kein doppelter Versand.** Vor jeder Mail schreibt das Protokoll „begonnen“, danach den Ausgang. Fällt dazwischen der Strom aus, gilt die Rechnung als unklar. Noch einmal senden geht nur mit eigenem Haken.
- **Drei Ausgänge statt zwei.** Gesendet, fehlgeschlagen, unklar. Nur „fehlgeschlagen“ darf ohne Nachsehen wiederholt werden.
- **Die PDF bleibt, wie sie ist.** Angehängt werden die Originalbytes. Steckt darin schon eine E-Rechnung (ZUGFeRD), kommt sie unverändert an. Das Programm erzeugt und prüft selbst keine.
- **Passwort nur im Speicher.** Es wird je Sendelauf eingetippt und nie gespeichert.
- **Läuft lokal.** Der Dienst lauscht nur auf `127.0.0.1` und weist Anfragen fremder Webseiten über Host, Origin und ein Token je Start ab. Empfänger und Anhänge bestimmt der Dienst, nie der Browser.

## Aufbau

| Datei | Aufgabe |
|---|---|
| [`rechnung_lesen.py`](rechnung_lesen.py) | PDF über die Position der Felder lesen |
| [`kunden.py`](kunden.py) | Kundentabelle aus Excel streng prüfen |
| [`versand.py`](versand.py) | Mail bauen, senden, Protokoll führen |
| [`dienst.py`](dienst.py) | lokaler Dienst und Ablauf |
| [`Rechnungsversand.html`](Rechnungsversand.html) | Oberfläche |
| [`demo.py`](demo.py) | Demo mit erfundenen Daten |

## Tests

```bash
python3 tests/pruefstand.py
python3 tests/sabotage.py
```

Der Prüfstand startet das echte Programm gegen den Attrappen-Mailserver und macht 154 Prüfungen, bei jedem Push auch auf GitHub. Der Sabotage-Lauf baut 56 absichtlich kaputte Fassungen, zum Beispiel ohne Doppelversand-Sperre. Der Prüfstand hat alle 56 bemerkt (Lauf vom 16.12.2026, dauert eine Weile).

## Grenzen

- Gelesen wird genau ein Rechnungsformular. Andere Kassen brauchen eine eigene Vermessung.
- Im Einsatz ist die Fassung ohne Installer. Dieser Stand (1.1.0) ist auf macOS geprüft, unter Windows steht der Test noch aus. Installer und Datenübernahme sind deshalb nicht dabei.
- „Gesendet“ heißt, der Mailserver hat angenommen. Ob der Kunde die Mail liest, weiß das Programm nicht.

## Wie es entstanden ist

Ablauf, Regeln und Abnahme kommen von mir, den Code hat überwiegend Claude Code geschrieben, Codex hat gegengelesen.

---

Alle Rechte vorbehalten. Ansehen ausdrücklich erwünscht, für eine Nutzung bitte kurz melden.
