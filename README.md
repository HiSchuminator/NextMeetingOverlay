# Nächster Termin (NextMeetingOverlay)

Kleines Windows-Overlay, das den nächsten Outlook-Termin anzeigt – als unauffällige Ampel-Pille am Bildschirmrand, mit Details bei Mausberührung.

*A tiny always-on-top Windows overlay showing your next Outlook meeting as a traffic-light pill (German UI).*

![Klein als Ampel-Pille, aufgeklappt mit Details und das Kontextmenü](docs/screenshot.png)

## Funktionen

- **Ampel-Pille:** grün = mehr als 2 Std frei · gelb = Termin in ≤ 2 Std · rot = in ≤ 15 Min oder läuft (blinkt in der letzten Minute) · „+1“ bei überschneidenden Terminen · hinter der Zeit steht der Titel des Termins, bei Länge mit „…“ gekürzt (abschaltbar: Rechtsklick → Anzeige → „Termintitel in der kleinen Pille“)
- **Details** bei Mausberührung oder Klick: Uhrzeit, Countdown, Ort, parallele Termine, Folgetermin mit freier Zeit, Tagesübersicht (die Tagesübersicht erscheint nur über dem Terminbereich, nicht über Todos und TMetric). Der Knopf **–** (Minimieren) klappt die Details sofort wieder zur kleinen Pille ein – auch wenn sie per Klick festgehalten waren; die Pille öffnet sich erst wieder, nachdem die Maus sie einmal verlassen hat.
- **„Beitreten“-Knopf** für Teams-, Zoom-, Meet- und Webex-Links – erscheint ab 15 Minuten vor Beginn und verschwindet, sobald du über das Overlay beigetreten bist (erneut beitreten: Strg+Alt+Umschalt+J oder Rechtsklick → „Erneut beitreten“)
- **Nicht teilnehmen (✕):** blendet einen einzelnen Termin im Overlay aus – das nächste rückt nach. In Outlook bleibt der Termin unverändert, es geht keine Absage raus. Rückgängig über den Hinweis oder Rechtsklick → „Ausgeblendete Termine wieder anzeigen“
- **Filter:** als „frei“ markierte Blocker, Stichwörter (Mittag, Pause, …), ganztägige, abgesagte, private Termine – alles einzeln schaltbar
- **Andocken** oben links / Mitte / rechts, auf jedem Monitor
- **Bei Bildschirmfreigabe unsichtbar:** In Teams-/Zoom-Freigaben und auf Screenshots sehen andere das Overlay nicht – du schon
- **Bei Vollbild/Präsentation** automatisch ausgeblendet
- **Todos und Termine** festhalten (＋ Todo oder Strg+Alt+Umschalt+N) – beim Erfassen wählst du die Art:
  - **☐ Todo:** bleibt im Overlay, Erinnerung optional „nach diesem Termin“ oder zu einer Uhrzeit – das Overlay erinnert. Die Pille zählt offene Todos (`☐ 3`, orange wenn fällig); abhaken oder löschen, beides mit Rückgängig.
  - **📅 Termin in Outlook:** erzeugt einen Erinnerungstermin – standardmäßig privat und als „frei“, mit Outlook-Erinnerung – und öffnet ihn in Outlook; dort Kalender wählen und speichern. Outlook erinnert, im Overlay steht er bis zur Uhrzeit als „an Outlook übergeben“ und verschwindet dann von selbst. Funktioniert ohne IT-Freigabe, auch mit dem neuen Outlook.
  - Ein bestehendes Todo lässt sich per 📅 in einen Outlook-Termin umwandeln. Alles wird lokal neben den Einstellungen gespeichert.
  - **✎ Bearbeiten** (oder Doppelklick auf den Text): Text, Erinnerung und Uhrzeit nachträglich ändern. Wird ein Outlook-Termin verschoben, öffnet ihn das Overlay erneut in Outlook – dort speichern (taucht der alte Termin zusätzlich auf, in Outlook löschen).
- **Tastenkürzel** (Strg+Alt+Umschalt + O/J/A/N/K): ein/aus, beitreten, Aufnahme, Todo, Klick-durch-Modus
- **Optional: [JohnnyAI](https://github.com/HiSchuminator/JohnnyAI)-Steuerung** – Aufnahme mit dem Termin verknüpft starten/stoppen, Aufnahmestatus in der Pille, bei Terminbeginn anbieten oder automatisch starten. Ist JohnnyAI nicht installiert, blendet das Overlay Menü, Knopf und Tastenkürzel dafür automatisch aus.

- **Optional: TMetric-Arbeitszeit** – standardmäßig aus. Einschalten: Rechtsklick → **TMetric (Arbeitszeit)** → „Arbeitszeit aus TMetric anzeigen“ und den persönlichen API-Token eintragen (TMetric → Profil → „Get new API token“). Der Token wird nur auf deinem PC verschlüsselt gespeichert.
  - **Anzeige:** heute erfasste Zeit (`⏱ 5:12`, mit laufendem Timer `● 5:12` in Grün). In der eingeklappten Pille steht in einer zweiten Zeile der laufende Vorgang; aufgeklappt ist er grün markiert („läuft seit 09:40 Uhr · 12 min“). Die bisherige Dauer zählt live mit, ab einer Stunde zusätzlich als Stunden:Minuten („85 min (1:25 h)“); sie steht auch in der Pillen-Zeile. Ein Klick auf die Zeit öffnet die TMetric-Desktop-App bzw. die Webseite.
  - **Alles abschaltbar:** Der Hauptschalter „TMetric-Anbindung einschalten“ (Rechtsklick → TMetric) steuert alles. Ist er aus – das ist der Standard –, läuft das Overlay, als gäbe es TMetric nicht: keine Abfrage, keine Anzeige. Eingeschaltet lassen sich die Teile einzeln wegnehmen: die zweite Zeile in der eingeklappten Pille und die grüne Zeile des laufenden Vorgangs.
  - **Log-Datei (optional, standardmäßig aus):** Rechtsklick → TMetric → „Einträge in Log-Datei schreiben“. Das Overlay schreibt dann jeden TMetric-Eintrag (Datum, Start, Ende, Dauer, Kunde, Projekt, Ticket, Aufgabe, Notiz, Tags, abrechenbar, fakturiert) in den Ordner `TMetric-Log` neben den Einstellungen:
    - **`TMetric-Log.xlsx`** – die Excel-Datei zum Ansehen und Kontrollieren: **ein Blatt pro Jahr**, darin **ein Block pro Monat** mit den Einträgen nach Datum, einer **Tagessumme** nach jedem Tag und einer **Monatssumme**. Öffnen: „Log-Datei öffnen (Excel …)“ im Menü.
    - **Pausen:** Einträge ohne Kunde und Projekt, deren Aufgabe oder Notiz „Pause“, „Mittag…“, „Lunch“ oder „Break“ enthält, gelten als Pause. Sie stehen in der Spalte „Pause“; Tages- und Monatssumme zählen nur die Arbeitszeit und nennen die Pause daneben („ohne 1:00 h Pause“).
    - **`TMetric-JJJJ-MM.csv`** – eine Rohdaten-Datei pro Monat; aus ihnen wird die Excel-Datei automatisch neu erzeugt.
    - **Historie:** Beim Einschalten lädt das Overlay einmalig die **letzten 5 Jahre** Monat für Monat aus TMetric nach (im Hintergrund, eine Meldung zeigt das Ende; erneut per „Historie neu aus TMetric laden“). Danach einmal zu Beginn jedes Monats der Monat bis heute – für Tage, an denen das Overlay nicht lief. Ältere Jahre sind so detailliert, wie sie in TMetric erfasst wurden.
    - **Laufend:** Bei jeder Abfrage werden die Einträge von gestern bis morgen abgeglichen: Änderungen oder Löschungen in TMetric werden übernommen, ältere Tage bleiben stehen, ein laufender Timer wächst mit („läuft“ in der Spalte „Ende“).
    - Ist die Excel-Datei gerade geöffnet, kann sie nicht aktualisiert werden; sie wird bei der nächsten Änderung nachgezogen. Die Dateien enthalten Ticket- und Notiztexte – gib den Ordner nicht weiter.
  - **Nur Lesen:** Das Overlay liest ausschließlich deine Arbeitszeit und den laufenden Vorgang. Es ändert nie etwas in TMetric – Timer starten, wechseln und beenden machst du in TMetric selbst.
  - Abgefragt wird alle 30 Sekunden und sofort beim Aufklappen. Der Knopf **↻** (oder Rechtsklick → „Jetzt aktualisieren“) lädt Kalender und TMetric sofort neu.

## Sicherung der Konfiguration

Rechtsklick → **Sicherung**. Einstellungen und Todos liegen als `settings.json` und `todos.json` im Ordner `NextMeetingOverlay-Daten`.

- **Automatische Sicherung (standardmäßig an):** Bei jeder echten Änderung (Kalender, Filter, TMetric …) legt das Overlay eine Kopie im Ordner `Sicherungen` daneben ab. Das Verschieben des Fensters oder das Ausblenden eines Termins zählt nicht. Behalten werden die letzten 10 Stände, je der erste und letzte Stand der letzten 14 Tage und der letzte Stand mit TMetric-Token. Die Todos werden höchstens alle 10 Minuten gesichert.
- **Wiederherstellen:** „Einstellungen wiederherstellen …“ und „Todos wiederherstellen …“ zeigen die Stände mit Datum; der jetzige Stand wird vorher gesichert, das Overlay startet danach neu.
- **Token-Warnung:** Fehlt beim Start der TMetric-Token, in einer Sicherung war er aber noch da, bietet das Overlay an, die TMetric-Einstellungen von dort zurückzuholen. „Nein“ merkt sich die Antwort für diese Sicherung.
- **Export mit Passwort:** „Konfiguration exportieren (mit Passwort) …“ schreibt eine `.nmocfg`-Datei mit Einstellungen, Kalender-Links, TMetric-Token und Todos, verschlüsselt mit AES-256 (Schlüssel aus dem Passwort per PBKDF2). Anders als `settings.json` (Windows-Konto-gebunden) lässt sie sich auf einem anderen PC mit „Konfiguration importieren …“ einlesen. Das Passwort wird nirgends gespeichert – ohne es ist die Datei nicht mehr zu öffnen.
- Die Sicherungskopien enthalten Token und Links in der Windows-Verschlüsselung (nur dein Konto auf diesem PC kann sie lesen); den Ordner `Sicherungen` trotzdem nicht weitergeben.

## Kalender

Rechtsklick → **Kalender …**: beliebig viele Kalender eintragen, einzeln ein- und ausschalten. Die Termine aller eingeschalteten Kalender werden zusammen angezeigt; steht derselbe Termin in mehreren Kalendern, erscheint er nur einmal. Bei mehr als einem Kalender steht dessen Name beim Termin (z. B. „Arbeit“, „Privat“). Ist ein Kalender nicht erreichbar, laufen die anderen weiter – der Hinweis steht im Tooltip.

| Kalender | Einrichtung |
|---|---|
| Klassisches Outlook | „Klassisches Outlook hinzufügen“ – das Overlay liest den geöffneten Standardkalender direkt (COM) |
| Neues Outlook / Outlook im Web | „Kalender-Link hinzufügen“: Outlook → Einstellungen → Kalender → Freigegebene Kalender → „Kalender veröffentlichen“ → ICS-Link kopieren |
| Google Kalender | „Kalender-Link hinzufügen“: Einstellungen → Kalender → „Geheime Adresse im iCal-Format“ |
| iCloud | „Kalender-Link hinzufügen“: Kalender teilen → „Öffentlicher Kalender“ → Link kopieren |

Kalender-Links werden mit Windows DPAPI verschlüsselt gespeichert und funktionieren nur unter dem Windows-Konto, das sie eingetragen hat. Wer einen Link kennt, kann den Kalender lesen – nicht weitergeben.

## Installation

Unter [Releases](../../releases) eine der beiden Dateien herunterladen und starten – keine Installation nötig:

| Datei | Größe | Wann nehmen? |
|---|---|---|
| `NextMeetingOverlay.exe` | ca. 69 MB | Läuft auf jedem Windows-PC, .NET ist eingebaut. **Im Zweifel diese.** |
| `NextMeetingOverlay-klein.exe` | ca. 1 MB | Wenn die [.NET 8 Desktop Runtime](https://dotnet.microsoft.com/download/dotnet/8.0) schon installiert ist. Fehlt sie, zeigt Windows beim Start einen Download-Link. |

Beide können dasselbe. Einstellungen landen im Ordner `NextMeetingOverlay-Daten` neben der Exe – ein Wechsel zwischen den Varianten ist ohne Einstellungsverlust möglich (Datei in denselben Ordner legen). Autostart: Rechtsklick → „Mit Windows starten“.

## Selbst bauen

Voraussetzung: .NET 8 SDK (Windows).

```bash
dotnet publish -c Release -p:Portable=true -o portable
```

Kleine portable Variante (< 1 MB, braucht die installierte .NET-8-Desktop-Laufzeit):

```bash
dotnet publish -c Release -p:Portable=true -p:SelfContained=false -p:EnableCompressionInSingleFile=false -o portable-klein
```

Ganz ohne `-p:Portable=true` entsteht eine Exe, die ihre Einstellungen unter `%APPDATA%\NextMeetingOverlay` statt neben der Exe ablegt.
`--profile <name>` startet eine getrennte Instanz mit eigenen Einstellungen (zum Testen).
`--demo-screenshot docs/screenshot.png` erzeugt das Bild oben neu – mit erfundenen Beispielterminen, ohne Kalenderzugriff.

## Lizenz

[MIT](LICENSE)
