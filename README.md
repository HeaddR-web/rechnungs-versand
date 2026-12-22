# Rechnungsversand

[![Tests](https://github.com/HeaddR-web/rechnungs-versand/actions/workflows/tests.yml/badge.svg)](https://github.com/HeaddR-web/rechnungs-versand/actions/workflows/tests.yml)

> **In short:** A petrol station used to print, fold and post every monthly invoice by hand. This tool reads the PDFs from the till, matches each one to a customer, turns it into an EN 16931 e-invoice (ZUGFeRD) and sends it by email. Anything ambiguous is held back rather than guessed. A log entry is written before and after each customer invoice email, so a crash cannot lead to a silent second send. 57 deliberately broken versions check that the tests notice.

**Früher:** Eine Tankstelle hat jede Monatsrechnung einzeln ausgedruckt, gefaltet und per Brief verschickt, geschätzt 3 Minuten pro Rechnung.<br>
**Jetzt:** Rechnungen als Ordner aus der Kasse ziehen, im Programm prüfen lassen, als E-Rechnung (ZUGFeRD) per Mail senden.

Das Programm liest die PDFs der Kasse, ordnet jede über die Kundennummer zu, baut daraus eine E-Rechnung nach EN 16931 und schickt je Rechnung eine Mail. Was nicht eindeutig ist, bleibt liegen, statt beim falschen Kunden zu landen.

Die erste Fassung ist seit Dezember 2026 im Einsatz, hier liegt Version 1.11.4, bereinigt zum Ansehen: Die Demo arbeitet mit erfundenen Daten, alle Firmen, Adressen und Beträge auf den Bildern sind erfunden.

![Prüfansicht: Eine Rechnung wird ausgedruckt, vier sind erst zu klären, jeweils mit dem Grund in Rot](bilder/pruefung.png)

Vor dem Senden: Doppelte Rechnung, Kunde unbekannt, Dateiname und PDF widersprechen sich. Das Programm nennt den Grund und sendet nicht. Kunden, die Papier wollen, landen unter „Wird ausgedruckt“.

![Ergebnis: drei gesendet, eine fehlgeschlagen, eine unklar](bilder/ergebnis.png)

Nach dem Senden: Eine Adresse hat der Mailserver abgelehnt, bei einer anderen ist die Verbindung abgerissen. Niemand weiß, ob diese Mail ankam, also heißt sie „unklar“ und geht nicht von selbst noch einmal raus.

## Ausprobieren

Geprüft mit Python 3.9 und 3.14, die Tests auf GitHub laufen mit 3.12. Die Demo startet einen Attrappen-Mailserver auf dem eigenen Rechner, es geht keine echte Mail raus. Alles, was sie schreibt, liegt in einem Temp-Ordner.

```bash
pip install -r requirements.txt
python3 demo.py
```

Der Browser öffnet sich von selbst. Im Testmodus funktioniert jedes Passwort.

## Entscheidungen

- **Lieber anhalten als raten.** Rechnungsnummer, Kundennummer und Datum dürfen sich zwischen den Seiten nicht widersprechen, die beiden Nummern auch nicht mit dem Dateinamen. Der Name aus der Kundenliste muss auf der Rechnung stehen. Sonst geht die Rechnung nicht raus. Baut das Programm die E-Rechnung selbst, müssen außerdem die Positionen je Steuersatz und in der Summe den Zahlbetrag ergeben.
- **E-Rechnung nur geprüft.** Fehlt der PDF eine E-Rechnung, baut das Programm sie aus den gelesenen Positionen (Factur-X, Profil EN 16931) und prüft sie gegen das Schema und alle Geschäftsregeln der EN 16931. Bringt die Kasse schon eine mit, wird diese gegen Schema, Regeln und die PDF selbst geprüft. Fehlt der Regelprüfer (Saxon), gilt die Prüfung als nicht bestanden. Ohne E-Rechnung geht eine PDF nur raus, wenn das so eingestellt ist oder jemand die Ausnahme für genau diese Rechnung bestätigt.
- **Die Seiten bleiben, wie sie sind.** Die XML wird beim Senden in die PDF der Kasse eingebettet. Danach liest das Programm die fertige Datei noch einmal und vergleicht Nummer, Datum, Betrag und Steuer mit dem eingelesenen Stand.
- **Kein doppelter Versand.** Vor jeder Mail schreibt das Protokoll „begonnen“, danach den Ausgang. Fällt dazwischen der Strom aus, gilt die Rechnung als unklar. Liegt sie schon im Archiv der gesendeten Rechnungen, gilt sie auch ohne Protokollzeile als unklar. Noch einmal senden geht nur mit eigenem Haken.
- **Drei Ausgänge statt zwei.** Gesendet, fehlgeschlagen, unklar. Nur „fehlgeschlagen“ darf ohne Nachsehen wiederholt werden.
- **Passwort nur im Speicher.** Es wird je Sendelauf eingetippt und nie gespeichert.
- **Doppelt gesichert.** Kunden, Einstellungen, Mailtext, Protokoll und jede gesendete Rechnung landen an zwei Orten, sobald ein zweiter Sicherungsort eingerichtet ist. Jede neue Kopie wird zurückgelesen und verglichen. Liegt eine Rechnung mit gleichem Namen und gleicher Größe schon dort, wird sie übersprungen. Ein fremder USB-Stick mit demselben Laufwerksbuchstaben wird nicht beschrieben.
- **Läuft lokal.** Der Dienst lauscht nur auf `127.0.0.1` und weist Anfragen fremder Webseiten über Host, Origin, Sec-Fetch-Site und ein Token je Start ab. Empfänger und Anhänge bestimmt der Dienst, nie der Browser.

## Aufbau

| Datei | Aufgabe |
|---|---|
| [`rechnung_lesen.py`](rechnung_lesen.py) | PDF der Kasse über die Position der Felder lesen und nachrechnen |
| [`kunden.py`](kunden.py) | Kundentabelle aus Excel streng prüfen |
| [`erechnung.py`](erechnung.py) | E-Rechnung bauen, prüfen, einbetten |
| [`versand.py`](versand.py) | Mail bauen, senden, Protokoll führen |
| [`sicherung.py`](sicherung.py) | doppelte Sicherung |
| [`zugang.py`](zugang.py) | Anmeldung über Google oder Microsoft (braucht eigene Client-IDs, nicht im Repo) |
| [`dienst.py`](dienst.py) | lokaler Dienst und Ablauf |
| [`Rechnungsversand.html`](Rechnungsversand.html) | Oberfläche |
| [`demo.py`](demo.py) | Demo mit erfundenen Daten |

## Tests

```bash
python3 tests/pruefstand.py
python3 tests/sabotage.py
```

Der Prüfstand startet das echte Programm gegen einen Schein-Mailserver auf dem eigenen Rechner: 131 Fälle mit 487 assert-Zeilen, bei jedem Push auch auf GitHub. Sechs Fälle brauchen Windows und werden auf macOS und Linux übersprungen. Die Tests durchlaufen 75 % des Codes. Am wenigsten abgedeckt sind die Demo und die Anmeldung über Google oder Microsoft. Auf GitHub prüfen vorher `ruff` den Stil und `mypy` die Typen.

Der Sabotage-Lauf baut 57 absichtlich kaputte Fassungen, zum Beispiel ohne Doppelversand-Sperre, ohne Namensprüfung oder mit einer E-Rechnung, deren verletzte Regel nur als Hinweis durchgeht. Bemerkt gilt nur, was der Prüfstand mit einer FEHLER-Zeile meldet, ein Absturz zählt nicht. Ergebnis: 57 von 57 bemerkt (Lauf vom 22.12.2026, dauert eine Weile).

## Grenzen

- Nachrechnen und in eine E-Rechnung umwandeln kann das Programm nur das Formular einer Kasse (in zwei Ausgaben). Andere PDFs liest es über Beschriftungen wie „Rechnungsnummer“ und „Gesamtbetrag“, eine E-Rechnung baut es daraus nicht.
- Gebaut ist das Programm für Windows, dieser Stand hier ist auf macOS geprüft. Was nur unter Windows geht (verschlüsselte Ablage der Anmeldung, von Excel gesperrte Dateien), prüft der Prüfstand auch nur dort; auf macOS und auf GitHub werden diese Fälle übersprungen.
- Geprüft werden die Regeln der EN 16931. Die zusätzlichen deutschen Regeln der XRechnung (BR-DE) prüft das Programm nicht.
- „Gesendet“ heißt, der Mailserver hat angenommen. Ob der Kunde die Mail liest, weiß das Programm nicht.

## Wie es entstanden ist

Ablauf, Regeln und Abnahme kommen von mir, den Code hat überwiegend Claude Code geschrieben, Codex hat gegengelesen.

---

Alle Rechte vorbehalten. Ansehen ausdrücklich erwünscht, für eine Nutzung bitte kurz melden.
