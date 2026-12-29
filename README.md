# MultiData Werkbank

Tampermonkey-Userscript, das in der MultiData-Weboberfläche (`csp.synaforce.com/mdweb`) eine schnellere Arbeitsoberfläche einblendet: Ticketsuche mit Filtern und Vorlagen, Tickets und Kommentare bearbeiten, Zeiten buchen, Mails mit Anhängen senden, Tickets anlegen, QuickClose, Zeiten-Übersicht mit Personio-Abgleich. Die Werkbank kann in mehreren Browser-Tabs parallel laufen; die Tabs halten sich gegenseitig aktuell.

Das Skript nutzt die gleiche interne Schnittstelle wie die MultiData-Weboberfläche, und zwar mit der eigenen, angemeldeten Sitzung. Es gibt keine eigenen Zugangsdaten und keinen Server. Alle Einstellungen bleiben lokal im Browser.

## Installation (Kolleg:innen)

1. Die Browser-Erweiterung **Tampermonkey** installieren (Chrome/Edge Web Store).
2. Nur Chrome/Edge: Unter `chrome://extensions` bei Tampermonkey **„Details“ → „Nutzerskripts zulassen“** (bzw. den Entwicklermodus) aktivieren, sonst laufen keine Skripte.
3. Diesen Link öffnen, dann in Tampermonkey auf **Installieren** klicken:
   **https://raw.githubusercontent.com/AleB-Roni/multidata-AleWorkbench/main/stable/multidata-werkbank.user.js**
4. MultiData neu laden. Unten rechts erscheint **⚡ Werkbank** (oder Alt+Q).
5. Beim ersten Start unter **⚙ → Team-Konfiguration** die Datei importieren, die im Team geteilt wird. Alternativ selbst festlegen, welche Kunden nicht abrechenbar bzw. intern sind.

## Neu in 1.8 (Beta)

- **Modernisierte Oberfläche:** neue Kopfzeile mit Logo und Reitern als Pillen (bei schmalem Fenster seitlich scrollbar; Hell/Dunkel, Vollbild und Schließen bleiben sichtbar), einheitliche Design-Tokens für Farben, Abstände und Radien, überarbeitete Knöpfe, Eingabefelder mit Fokus-Ring, Karten, Tabellen, KPI-Kacheln, Editor-Werkzeugleiste und Dark Mode. Alle Funktionen, Tastenkürzel und gespeicherten Einstellungen bleiben unverändert.
- **Übersicht in Spalten ▦:** Die Übersicht ist standardmäßig dreispaltig: links ⏰ Erinnerungen und 🔔 Ticket-Updates, in der Mitte (breiter) 🏠 Meine Tickets, rechts 🆕 Neue Tickets. Unter **▦** → *Art: Spalten* zieht man Kacheln am Kopf ✥ in eine andere Spalte oder an eine andere Stelle; eine Linie zeigt, wo sie landen. Die Kacheln stehen untereinander. **Unterkante ziehen** = feste Höhe (Doppelklick = wieder an Inhalt), **↕** schaltet zwischen fester Höhe und „an Inhalt“ um, **⤓ Spalte füllen** lässt eine Kachel die ganze restliche Höhe der Spalte einnehmen. Den **Trenner ┃ zwischen den Spalten** zieht man für die Breite, **⇔ gleich breit** macht alle gleich. *Spalten* 1–4 und *Abstand* sind wählbar; leere Spalten nehmen außerhalb des Bearbeitens keinen Platz weg. *Art: Raster frei* wechselt zum freien Raster (die aktuelle Anordnung wird übernommen). Spalten gibt es auch für Inbox, Suche und Ticket.
- **Kacheln frei anordnen ▦:** Auf *Übersicht*, *Inbox*, *Suche* und *Ticket* öffnet **▦** in der Kopfzeile den Bearbeiten-Modus. Die Kacheln rasten in ein Raster ein: am Kopf **✥ ziehen** = verschieben, an der **Ecke ◢ ziehen** = Breite und Höhe ändern. Andere Kacheln weichen nach unten aus, sonst bleibt alles an seinem Platz. Je Kachel: **↕ Höhe** fest (Inhalt scrollt in der Kachel) oder an den Inhalt angepasst, **⛶ Ganze Seite** (volle Breite, so hoch wie das Fenster; „Zurück“ stellt die alte Größe wieder her). Oben wählt man das Raster: **Spalten** (4–24), **Raster** fein/mittel/grob und **Abstand**. **↺ Standard** stellt die ursprüngliche Anordnung der Seite wieder her, **✓ Fertig** oder Esc beendet den Modus. Jede Seite hat ihr eigenes Layout, gespeichert in diesem Browser. In Suche und Inbox sind *Filter* und *Liste* je eine Kachel. Bei sehr schmalem Fenster stehen die Kacheln untereinander.
- **Kompakter und aufgeräumter:** geringere Abstände und Feldhöhen. Filter und Optionen stecken in Aufklappmenüs, deren Knopf die aktuelle Auswahl zeigt (z. B. „Status: offene“, „Zeitraum: Heute“). Weicht ein Filter von „alle“ ab, ist der Knopf hervorgehoben. Esc oder ein Klick daneben schließt das Menü.
  - *Suche:* ☆ Vorlagen, Status, Zeitraum, Kunden-Übersicht; ↺ setzt die Filter zurück.
- **Ticket-Link mit einem Klick:** **🔗** im Ticket-Kopf (neben ⏰) kopiert die Adresse des Tickets in MultiData; mit Umschalt+Klick „#Nr. Betreff“ plus Link.
- **Beschreibung lesbar machen:** Über dem Text der Beschreibung vergrößern/verkleinern **A+ / A−** (oder **Strg + Mausrad**) die Schrift, ein Klick auf die Prozentzahl setzt 100 % zurück. **◐ Invertieren** kehrt die Farben um (Bilder bleiben normal). Beides merkt sich die Werkbank. Zusätzlich erkennt sie **schlecht lesbaren Text** (z. B. weiße Schrift auf weißem Grund oder blaue auf blauem) in Beschreibung, Kommentaren und Mails und färbt ihn lesbar; über dem Text steht dann „⚠ n schlecht lesbare Textstellen angepasst“. Abschaltbar unter ⚙ → *Darstellung*.
- **Beschreibung in der Höhe ziehbar:** Der Text der Kachel *Beschreibung* ist auf eine handliche Höhe begrenzt und scrollt innen mit dem Mausrad. Unten rechts lässt er sich kleiner oder größer ziehen; die Werkbank merkt sich die Höhe.
- **Ticket-Seite in Kacheln:** Oben stehen Ticketnummer, Betreff, QuickClose und ⋯. Darunter vier Kacheln: *Ticketdaten* (Felder + Speichern), *Übersicht* (Angelegt, Ersteller, Stunden, abrechenbar, Empfänger), *Beschreibung* (Anlagetext) und *Anhänge*. Darunter folgen breit *Kommentar, Zeit oder Mail* und *Kommentare / Verlauf*. In schmalen Fenstern stehen die Kacheln untereinander. Beschreibung, Anhänge und das Kommentarformular lassen sich über ihre Überschrift einklappen.
- **Kontaktdaten & Anrufen:** Die Kachel *Übersicht & Kontakt* zeigt neben den Kennzahlen die Empfänger (An/Cc) sowie Telefon, Mobil, Ansprechpartner und weitere Kontaktfelder aus MultiData. Dazu kommen Telefon und Adresse der Firma.
  - Welche Felder es gibt, hängt von der MultiData-Konfiguration ab. Die Werkbank erkennt sie am Feldnamen (Telefon, Mobil, Fax, Ansprechpartner, E-Mail, Adresse …). Unter **⚙ Felder** in der Kachel lässt sich festlegen, welche angezeigt werden (gilt für alle Tickets; „Automatisch“ setzt zurück).
  - Telefonnummern: **📞 Teams** ruft über einen Teams-Link an. Die Nummer wird dafür ins internationale Format umgewandelt, z. B. `0911 12345` → `+4991112345`. **📋** kopiert die Nummer, falls der Anruf nicht klappt (z. B. ohne Teams-Telefonie-Lizenz).
  - Unter ⚙ → *Telefon & Kontakt*: Anrufen über Teams oder die Standard-Telefon-App (`tel:`) sowie die Ländervorwahl (Standard `+49`).
- **Neues Ticket – Bearbeiter und Queue:** Beim Anlegen wählt man den Bearbeiter (*👤 Ich*, *∅ Kein Bearbeiter – landet in der Queue* oder eine Kollegin/einen Kollegen) und die Queue. Die letzte Wahl wird gemerkt. Setzt MultiData trotzdem einen Bearbeiter, entfernt die Werkbank ihn direkt danach wieder; die Meldung nennt Bearbeiter und Queue des neuen Tickets.
- **🏠 Übersicht (Hauptseite):** Neuer erster Reiter, standardmäßig die Start-Ansicht (änderbar unter ⚙ → Darstellung → *Start-Ansicht*).
  - **🔔 Ticket-Updates** (links oben): Antworten, Kommentare von Kolleg:innen, Änderungen, Zuweisungen, „wieder neu“ und fällige Termine zu deinen Tickets. Jeder Eintrag zeigt nur Art, Ticketnummer und Betreff; Ungelesenes ist markiert. Je Ticket steht nur **eine Zeile mit der neuesten Änderung**; ältere stehen als „+N“ daneben (Tooltip zeigt sie). Über **Kategorien** blendet man Arten wie Änderung, Antwort oder Termin aus (wird gespeichert). Ein Klick öffnet das Ticket. **✕** entfernt alle Einträge dieses Tickets, **✕ Alle entfernen** leert die Liste; in der Inbox bleiben die Einträge als gelesen erhalten. *Änderung* heißt: Das Ticket wurde geändert (z. B. Status), ohne dass eine Antwort oder ein Kommentar dahintersteckt und ohne dass du es selbst über die Werkbank geändert hast. Wechselt ein Ticket in den Status **ZP**, gibt es keine Meldung; weitere Status lassen sich unter ⚙ → *Benachrichtigungen* ausnehmen. Die Daten kommen aus der Inbox (Abruf alle paar Minuten).
  - **🔊 Ton:** Bei einem neuen Ticket (gefiltert wie im Widget „Neue Tickets“) und wenn dir ein Ticket zugewiesen wird, spielt die Werkbank einen kurzen Ton – pro Ticket nur einmal, auch bei mehreren offenen Tabs. Unter ⚙ → *Benachrichtigungen* lässt sich beides einzeln an- und ausschalten; dort wählt man auch Klang (Gong, Ping, Dreiklang, Glocke), Lautstärke und **Lautsprecher** (Chrome/Edge; „↻ Geräte“ lädt die Namen, dafür fragt der Browser einmal nach dem Mikrofon). Ohne Auswahl spielt der Standard-Lautsprecher. Der Browser spielt Töne erst, nachdem man einmal auf die MultiData-Seite geklickt hat.
  - **Meine Tickets** (links): Filter für Bearbeiter, Kunden, Queues und Status. Die Filter bleiben gespeichert. Die Liste ist nach Priorität sortiert, auf Wunsch nach Status gruppiert (dann hat **jede Status-Gruppe ihre eigene Sortierung**, wählbar rechts im Gruppenkopf: Priorität, Angelegt neueste/älteste zuerst, zuletzt geändert, Betreff, Kunde oder Stunden – z. B. „Neu“ nach Anlagedatum und „In Arbeit“ nach Priorität; wird gespeichert), und aktualisiert sich automatisch. Ein Klick öffnet das Ticket. **Priorität** und **Status** wirken wie normaler Text; ein Klick darauf öffnet die Auswahl, die Änderung wird sofort gespeichert, ohne das Ticket zu öffnen.
  - **QuickClose aus der Liste:** In *Meine Tickets* und in der *Suche* blendet der Haken **„QuickClose-Knöpfe“** an jedem offenen Ticket einen roten Knopf *QuickClose* ein. Ohne Haken gibt es keinen Knopf. Geschlossen wird erst beim **zweiten Klick** („Wirklich schließen?“, läuft nach 4 Sekunden ab). Der Haken wird je Liste gespeichert.
  - **🆕 Neue Tickets** (rechts, Widget): eigener Filter unter ⚙ im Widget (Standard: *ohne Bearbeiter*, Status *Neu* und *Wieder neu*; Queues und Kunden wählbar). Mit **Betreff enthält nicht** blendet man Tickets mit bestimmten Wörtern im Titel aus, mehrere mit ; trennen, z. B. `Backup; Monitoring`. Ausgeblendete Tickets zählen weder am Reiter noch fürs Pop-up; unten steht, wie viele ausgeblendet sind. Unter **Ansicht** wählt man *Liste*, *Liste, farbig nach Queue* (farbiger Rand und Queue-Etikett) oder *Spalten je Queue*. In der Spalten-Ansicht steht das Widget breit über „Meine Tickets“, mit einer farbigen Spalte pro Queue. Das Widget prüft alle 1–10 Minuten, auch wenn ein anderer Reiter offen ist. Neue Tickets sind gelb markiert, am Reiter steht ihre Anzahl, auf Wunsch erscheint ein Pop-up. **✋ Nehmen** (zweimal klicken) trägt dich als Bearbeiter ein. Die Werkbank prüft vorher, ob es inzwischen jemand anderes genommen hat.
- **Inbox nach Tagen:** Die Einträge sind nach Tagen gruppiert, jede Überschrift zeigt z. B. „Heute · Donnerstag, 26.11.2026“, die Anzahl der Einträge und die ungelesenen. Mit **✓ Tag gelesen** markiert man einen ganzen Tag als gelesen. Die Einträge zeigen nur die Uhrzeit, das volle Datum steht im Tooltip. Der Knopf **↓ Neueste zuerst / ↑ Älteste zuerst** dreht die Sortierung um; die Wahl wird gemerkt.
- **Erinnerung ⏰ (Outlook-Kalender):** Der Knopf ⏰ im Ticket-Kopf öffnet ein Menü mit **Datum**, **Uhrzeit**, Dauer und Notiz. Die Schnellwahl (In 1 Std., Heute 16:00, Morgen 9:00, In 3 Tagen, Montag 9:00, In 1 Woche) füllt Datum und Uhrzeit nur vor. **📅 Im Kalender anlegen** öffnet Outlook mit einem vorausgefüllten Termin: „🔔 #Nr. Betreff“, darin Notiz, Kunde, Status und Links zum Ticket (Werkbank und MultiData). In Outlook nur noch „Speichern“.
  - Die Erinnerung merkt sich auch die Werkbank: **ca. 30 Minuten vorher** erscheint das Ticket in der Kachel **⏰ Erinnerungen ganz oben in der Übersicht**, dazu ein Pop-up und eine Zahl am Reiter Übersicht. Dort **+15 Min.** (später nochmal), **✓ Erledigt** oder das Ticket öffnen; noch nicht fällige stehen unter „Geplant“. Den Vorlauf (zum Zeitpunkt, 15 Min., 30 Min., 1 Std.) stellt man unter ⚙ → *Erinnerungen* ein. Tickets mit Erinnerung tragen in *Meine Tickets*, *Neue Tickets* und in der *Suche* ein Zeichen **⏰ 14:30** (Uhrzeit bzw. Tag der nächsten Erinnerung, orange sobald fällig; Tooltip mit Zeit und Notiz). Nach „✓ Erledigt“ verschwindet es.
  - Unter ⚙ → *Erinnerungen* wählt man den Kalender: Outlook im Web mit Arbeitskonto (Standard), Outlook.com privat oder eine **.ics-Datei** für Outlook am Desktop (mit Erinnerung zum Termin, als „frei“ eingetragen). Dort auch die Standard-Dauer.
- **KI direkt im Feld ✨ (Gemini oder Browser-KI):** Unter ⚙ → *KI* wählt man, womit ✨ arbeitet: **Gemini**, **Browser-KI** oder **Copilot** (wie bisher, siehe unten). Bei Gemini und Browser-KI genügt ein Klick auf die Vorlage im ✨-Menü oder **Alt+1 … Alt+9** im Textfeld. Nach 1–3 Sekunden ersetzt das Ergebnis die Markierung bzw. den eigenen Text im selben Feld; Signatur und Zitat bleiben, **Strg+Z** macht es rückgängig.
  - *Gemini:* Kostenlosen API-Schlüssel unter aistudio.google.com/apikey erstellen und unter ⚙ → *KI* eintragen (bleibt nur in diesem Browser, wird nicht exportiert), dann „Verbindung testen“. Modell wählbar, Standard `gemini-flash-latest`. **Datenschutz:** Beim kostenlosen Zugang darf Google die Texte auswerten – keine vertraulichen Kundendaten senden, wenn das nicht erlaubt ist.
  - *Browser-KI (Test):* Die in Chrome/Edge eingebaute KI läuft lokal auf dem PC, kostenlos und ohne Schlüssel. Übersetzen nutzt die Übersetzer-API; Korrigieren, Umformulieren und Kürzen brauchen die Prompt-, Korrektur- oder Umschreib-API, die es je nach Browser nur in neueren Versionen oder über `chrome://flags` / `edge://flags` gibt. „Browser prüfen“ zeigt, was verfügbar ist.
- **Copilot ✨ (Text korrigieren):** Im Editor (Kommentar, Kommentar bearbeiten, Signatur, Bausteine) und an der Beschreibung bei „Neues Ticket“ öffnet **✨** ein Menü: *Korrigieren*, *Freundlicher & klarer*, *Kürzer*, *Auf Englisch*.
  - Die Werkbank kopiert Anweisung und Text in die Zwischenablage und öffnet Copilot. Je nach Copilot ist der Text schon eingetragen, sonst mit Strg+V einfügen. Dann senden und die Antwort in Copilot kopieren.
  - **✨ → 📋 Antwort einfügen** ersetzt den Text. Die Leiste unten ist standardmäßig aus und lässt sich unter ⚙ → Copilot einschalten. Bearbeitet wird die Markierung oder der ganze eigene Text; Signatur und zitierte Mail bleiben unverändert. Absätze, Aufzählungen und **fett** bleiben erhalten, Strg+Z macht es rückgängig.
  - **Eigene Vorlagen:** Unter ⚙ → *Copilot* → *Vorlagen im ✨-Menü* legt man Name und Anweisung fest, ändert die Reihenfolge, löscht Vorlagen oder stellt die Standard-Vorlagen wieder her. Der Text wird hinten angehängt oder dort eingesetzt, wo `{text}` steht. Beispiel: „Formuliere aus diesen Stichpunkten: {text} eine höfliche Antwort an den Kunden.“
  - **Chats:** Standard ist *Immer derselbe Chat*. Beim ersten ✨ öffnet die Werkbank Copilot (bzw. den Agent) in einem eigenen Tab. Danach lädt sie diesen Tab nicht mehr neu, sondern holt ihn nur nach vorne. Man fügt mit Strg+V in denselben Chat ein. Wurde der Tab geschlossen, startet beim nächsten Mal ein neuer Chat. Alternativ: *Jedes Mal ein neuer Chat in einem neuen Tab* oder *Nicht öffnen – nur kopieren*.
  - **Kurzbefehle (immer derselbe Chat):** Jede Vorlage hat einen Kurzbefehl (Standard: `#K` Korrigieren, `#F` Freundlicher, `#KZ` Kürzer, `#EN` Englisch; eigene frei wählbar). **📋 Für Agent kopieren** bzw. **📋 Für Chat kopieren** erzeugt den Einrichtungstext, der Copilot alle Kurzbefehle erklärt. Die Agent-Fassung enthält kein „Antworte mit Bereit“ – das würde dort für jede Nachricht gelten. So richtet man es ein:
    - *Ein offener Chat:* „Für Chat kopieren“, dort einmal senden, *Copilot öffnen* auf „Nicht öffnen – nur kopieren“ stellen und **Kurzbefehle verwenden** einschalten. Ab dann kopiert ✨ nur noch z. B. `#K` + Text. Im Chat mit Strg+V einfügen und senden.
    - *Eigener Agent* (M365 Copilot → Agent erstellen): „Für Agent kopieren“ und als Anweisungen des Agents einfügen und die Adresse des Agents als Copilot-Adresse eintragen. Dann kennt auch jeder neue Chat die Kurzbefehle.
    - Nach Änderungen an den Vorlagen den Einrichtungstext erneut senden bzw. im Agent aktualisieren.
  - Weitere Einstellungen: Copilot-Adresse (Standard: Microsoft 365 Copilot `https://m365.cloud.microsoft/chat`, privat `https://copilot.microsoft.com`) und Übergabe des Textes über die Adresse.
  - Copilot hat keine Schnittstelle für die Werkbank. Deshalb geht das Hin und Her über die Zwischenablage. Beim ersten Einfügen fragt der Browser, ob die Seite die Zwischenablage lesen darf.
- **Diktieren 🎤:** Kommentar/Zeit-Editor, „Kommentar bearbeiten“, Betreff und Beschreibung bei „Neues Ticket“, Signatur und Textbausteine haben einen Mikrofon-Knopf. Ein Klick startet das Diktat, ein zweiter Klick, **■ Stopp** oder Esc beendet es. Der Text landet an der Einfügemarke, Satzanfänge werden großgeschrieben, Strg+Z macht es rückgängig. Sprachbefehle: „Punkt“, „Komma“, „Doppelpunkt“, „Fragezeichen“, „Ausrufezeichen“, „neue Zeile“, „neuer Absatz“. Sprache, Sprachbefehle und Knopf lassen sich unter ⚙ → *Diktieren* einstellen. Das funktioniert in Chrome und Edge; der Browser fragt beim ersten Mal nach dem Mikrofon (siehe [Datenschutz](#datenschutz)).
- **Favoritenleiste:** Unter ☆ Vorlagen macht ein Klick auf den Stern eine Vorlage zum Favoriten ★. Favoriten erscheinen als Knopfleiste über der Suche. Ein Klick wendet die Vorlage an und sucht sofort; die zuletzt gewählte ist hervorgehoben. Abschaltbar unter ⚙ → *Darstellung*.
- **Themen, Gruppieren und Sortieren in der Suche:**
  - **Themen** legt man unter ⚙ → *Themen (Betreff-Stichwörter)* an: ein Name und Stichwörter, getrennt mit ; (z. B. „Wartung“: *Wartungswoche; Wartung*). Groß-/Kleinschreibung spielt keine Rolle. Passt ein Betreff zu mehreren Themen, zählt das obere (↑ ändert die Reihenfolge). Jedes Thema bekommt eine eigene **Farbe** (Farbwähler) und ein **Symbol** (Emoji, z. B. 🚗 für Vor-Ort-Termine, leer = 🏷). Die Vorschau des Etiketts steht direkt daneben.
  - Filter **Thema:** Es lassen sich ein oder mehrere Themen wählen, oder „Ohne Thema“.
  - **Mehr Filter · Ausschließen:** Priorität und *Betreff enthält nicht* (mehrere Wörter mit ; trennen). Der Knopf zeigt die aktiven Ausschlusswörter direkt an, z. B. „· ohne „Backup““.
  - **Ansicht:** *Gruppieren nach* Priorität, Thema, Status, Kunde oder Bearbeiter, *Sortieren nach* jeder Spalte (auf-/absteigend; Betreff mit natürlicher Zahlensortierung). Jeder Gruppenkopf zeigt Anzahl und Stunden; ein Klick klappt die Gruppe ein.
  - Tickets mit Thema tragen in der Liste das Etikett 🏷. Vorlagen speichern Thema, weitere Filter, Gruppierung und Sortierung mit. Beim Team-Export (mit Haken „Suchvorlagen und Themen“) werden die Themen mit exportiert.
  - Thema und Priorität fragt die Werkbank direkt bei MultiData ab. *Betreff enthält nicht* und „Ohne Thema“ filtert sie im Browser, innerhalb der neuesten 300 Treffer.
  - *Zeiten:* Zeitraum (Schnellwahl) und Ansicht (Farben, Wochenenden, Einzelbuchungen, CSV-Export).
  - *Inbox:* Typen.
  - *Ticket:* „⋯“ enthält In MultiData öffnen, In neuem Tab, Link kopieren, Child-Tickets und Zusammenführen.
  - *Einstellungen:* Abschnitte sind einklappbar; die Werkbank merkt sich, welche offen sind.
  - *Buchen:* Die Dauer-Schnellwerte (0,25 h … 4 h) stecken im ▾ am Dauer-Feld. Mit **− / +** daneben (oder Pfeil runter/hoch im Feld) ändert man die Dauer in 0,25-h-Schritten; krumme Werte rasten auf die nächste Viertelstunde ein. „Abrechenbar“, „Vor Ort“ und „Als Mail senden“ sind Umschalt-Pillen in einer Zeile. Die abrechenbaren Stunden trägt man direkt an der Abrechenbar-Pille ein (leer = wie gebucht).
  - *Texteditor:* Die Tabellen-Befehle (neue Tabelle, Zeile/Spalte einfügen oder löschen) stecken im Menü ⊞ ▾. Format entfernen (✕), Signatur (✍) und die Listen sind Symbolknöpfe mit Tooltip.

- **Zeiten wochenweise:** Beim ersten Öffnen lädt der Zeiten-Tab automatisch die aktuelle Woche (Montag bis heute). Mit **‹** und **›** blättert man eine Woche zurück bzw. vor (Montag–Sonntag; nicht über die laufende Woche hinaus), **Heute** springt zurück zur aktuellen Woche. Über den Feldern steht die Kalenderwoche (z. B. „KW 46“). Eigene Zeiträume gehen weiterhin über von/bis oder das Menü „Zeitraum“.

## Neu in 1.7

- **Personio mit einem Klick:** „⟳ Aus Personio holen“ im Zeiten-Tab übernimmt die Arbeitszeiten direkt aus Personio, ohne CSV-Download (siehe [Personio-Abgleich](#personio-abgleich)). Der CSV-Import versteht jetzt auch den aktuellen Export „Stundenzettel exportieren“.
- **Texteditor überarbeitet:** Listen und Einzüge verhalten sich wie in Word. Eingefügte Texte lassen sich normal weiterbearbeiten. Strg+Z/Strg+Y funktionieren, das Textfeld ist in der Höhe ziehbar, und die Rechtschreibprüfung des Browsers ist aktiv.
- **Ticket:** *🕘 Verlauf* mit dem MultiData-Protokoll, **🔗 Teilen** (MultiData-Link), Ersteller im Kopf, Haken *🚗 Vor-Ort-Termin*. Große Tickets laden schneller und bleiben nicht mehr bei „Lade …“ hängen.
- **Internes Zeiten-Ticket** je Monat; Restzeiten bucht man im Zeiten-Tab mit einem Klick darauf.
- **Anhänge:** Vorschau im Browser ohne Download (Word, Excel, Bilder, Video, Text); Office-Dateien öffnen im lokalen Office.
- **Fehlermeldungen** erscheinen als Pop-up unten im sichtbaren Bereich, auch wenn man weit unten im Ticket arbeitet.
- **Protokoll:** Ticketnummern sind anklickbar, Filter nach Text oder Ticket-Nr.

Updates: Tampermonkey prüft regelmäßig (standardmäßig täglich) und installiert neue Versionen automatisch. Sofort prüfen geht über das Tampermonkey-Menü → „Nach Userscript-Updates suchen“.

## Kanäle

| Kanal | Datei | Für wen |
|---|---|---|
| Beta | `beta/multidata-werkbank.user.js` | Entwicklung/Test (Version `x.y.z.n`, Name „… (Beta)“) |
| Stable | `stable/multidata-werkbank.user.js` | alle Kolleg:innen (Version `x.y.z`) |

Bitte **nicht beide** gleichzeitig aktiv haben; es läuft ohnehin nur die zuerst geladene.

## Release-Ablauf

1. Änderung in `beta/multidata-werkbank.user.js` einchecken und `@version` erhöhen: `1.5.0.1` → `1.5.0.2` … bzw. für ein neues Release `1.5.1.1`. Die Beta-Installation aktualisiert sich automatisch.
2. Selbst testen.
3. Freigeben: **Actions → „Beta freigeben“ → Run workflow** (optional mit kurzer Notiz). Der Workflow
   - kopiert die Beta nach `stable/`,
   - setzt `@name` ohne „(Beta)“, `@version` ohne die 4. Stelle (`1.5.1.3` → `1.5.1`) und die Update-URLs auf `stable/`,
   - legt einen Git-Tag und ein GitHub-Release an. Gibt es `docs/releases/v<Version>.md` (z. B. `v1.8.0.md`), wird sie als Release-Text verwendet, mit Bildern aus demselben Ordner (relativ verlinkt: `./v1.8/bild.png`). Sonst gilt die Notiz aus dem Formular.
   Er bricht ab, wenn die Stable-Version nicht höher würde.
4. Kolleg:innen erhalten das Update automatisch über Tampermonkey.

## Team-Konfiguration

Kundenspezifisches (welche Kunden nicht abrechenbar bzw. intern sind) steht **nicht im Code**. Diese Angaben werden unter ⚙ gepflegt und als JSON-Datei weitergegeben (Format siehe `team-config.example.json`). Die echte Team-Datei gehört **nicht** in dieses Repository; sie wird intern geteilt, z. B. über Teams oder SharePoint.

## Arbeiten im Ticket

- **Meldungen:** Fehler und Warnungen (z. B. „keine Zeit eingetragen“) erscheinen zusätzlich als Pop-up unten in der Werkbank, egal wie weit man gescrollt hat. Ein Klick schließt sie; nach einigen Sekunden verschwinden sie von selbst. Am Griff **⠿** links im Pop-up lässt sich der Meldungsbereich an eine andere Stelle im Werkbank-Fenster ziehen, z. B. wenn andere Programme den unteren Rand verdecken. Die Position wird gemerkt, ein Doppelklick auf den Griff (oder ⚙ → Darstellung → „Meldungen an den Standardplatz“) setzt sie zurück. Das gilt ebenso für die Leisten „Diktat läuft …“ und „✨ Copilot“.
- **Kopfzeile:** Angelegt am … von *Ersteller* (MultiData-Feld „Ersteller“), Stunden und abrechenbare Stunden.
- **Kopf:** Betreff, Status, Priorität, Queue, Bearbeiter, Firma, Parent-Ticket und „Keine Benachrichtigungen“ werden nur vorgemerkt (gelb markiert) und gemeinsam mit **Speichern** übernommen; **Verwerfen** stellt den alten Stand wieder her. Bearbeiter und Firma sucht man direkt im Feld. Beim Firmenwechsel kann MultiData abrechenbare Stunden zurücksetzen – die Werkbank weist darauf hin. Im Bearbeiter-Feld gibt es **„∅ Kein Bearbeiter – zurück in die Queue“**, damit lässt sich der Bearbeiter nachträglich entfernen (mit „Speichern“ übernehmen).
- **🚗 Vor Ort** (Vor-Ort-Termin): Haken beim Buchen (oder beim Bearbeiten eines Kommentars) setzt im Kommentar *Wegzeit* und *Wegstrecke* auf 1 – das Kennzeichen für die Buchhaltung. Solche Kommentare tragen das Etikett „🚗 vor Ort“.
- **Reiter unten:** *💬 Kommentare* und *🕘 Verlauf*. Der Verlauf zeigt Anlage, Kommentare, Mails, Anhänge und alle Feldänderungen aus dem MultiData-Protokoll (Tabelle `MDERRDA_MDERRDAP`: wer, wann, Feld, alt → neu – dasselbe wie der Reiter „Protokoll“ in MultiData). Ist das Protokoll nicht abrufbar, zeigt die Werkbank ersatzweise die Änderungen, die sie selbst erkannt hat.
- **Texteditor** (Kommentar, Kommentar bearbeiten, Signatur, Textbausteine):
  - Die **Rechtschreibprüfung** des Browsers ist in allen Textfeldern aktiv (Deutsch; Korrekturvorschläge per Rechtsklick).
  - **Tab** / **Umschalt+Tab** rücken Listenpunkte und Absätze ein bzw. aus, ebenso die Knöpfe ⇥ / ⇤. Eine neue Unterebene ist eine Aufzählung (•), außer die Liste hat schon nummerierte Unterebenen. In Tabellen springt Tab zur nächsten Zelle.
  - **Enter** in einem leeren Punkt und **Rücktaste** am Anfang eines Punkts rücken ihn eine Ebene aus. Auf oberster Ebene wird er ein normaler Absatz direkt unter der Liste; die Einfügemarke bleibt dort. Folgen noch Punkte, läuft die Nummerierung weiter.
  - „• Liste“ / „1. Liste“ schalten die Liste aus oder wechseln die Art.
  - **Einfügen:** Fremde Schriftarten, -größen, Abstände und Zeilenhöhen werden entfernt, damit der Text aussieht wie der eigene und man normal weiterschreiben kann. Fett, kursiv, unterstrichen, farbige Schrift, Hervorhebungen, Ausrichtung, Listen, Tabellen, Links und Bilder bleiben. Listen aus Word, Google Docs oder Web-Editoren werden echte Listen.
  - **Strg+Z** / **Strg+Y** machen auch Listen- und Einzugsänderungen rückgängig bzw. wieder.
  - **Größe:** Das Textfeld lässt sich unten rechts größer und kleiner ziehen. Die Werkbank merkt sich die Höhe je Editor (Kommentar, Kommentar bearbeiten, Signatur).
- **⋯ → 🔗 Link kopieren** (früher „Teilen“) kopiert die originale MultiData-Adresse des Tickets (`…/mdweb/rwi/MDERRDA/%7B%22SID%22:808626%7D`) in die Zwischenablage, ohne MultiData zu öffnen. Mit Umschalt+Klick zusätzlich „#Nr. Betreff“ davor.
- Große Tickets bauen sich stückweise auf; Kommentarinhalte werden erst gerendert, wenn sie in die Nähe des sichtbaren Bereichs kommen. Antwortet MultiData nicht, gibt es nach 30 s (plus einem automatischen zweiten Versuch) eine Fehlermeldung statt eines endlosen „Lade …“.

## Internes Zeiten-Ticket (Restzeiten)

Unter ⚙ → *Internes Zeiten-Ticket* wird das monatliche interne Ticket festgelegt (z. B. „Zeiten LE NOV 26“; Kürzel, Betreff-Muster und Firma sind einstellbar, Standard-Firma ist die erste interne Firma der Team-Konfiguration).

- **＋ Neues Ticket für <Monat>** legt es an: Priorität *Niedrig*, Status *Warten intern*, keine Benachrichtigungen. Das Ticket des Vormonats wird dabei per QuickClose geschlossen. Gibt es für den Monat schon eins, wird keins doppelt angelegt.
- Im **Zeiten-Tab** hat jeder Tag (bei den eigenen Zeiten) den Knopf **＋ intern**: Stunden eintragen, *Buchen* – der Rest wird als Kommentar ohne Text auf das interne Ticket **des jeweiligen Monats** gebucht. Mit Personio-Abgleich ist die Differenz schon vorausgefüllt („+1,25 h intern“), „Alle Fehlzeiten intern buchen“ erledigt alle Tage auf einmal.

## Personio-Abgleich

Im Zeiten-Tab unter *⚖ Personio-Abgleich*:

- **⟳ Aus Personio holen** übernimmt die Arbeitszeiten für den oben gewählten Zeitraum (höchstens bis heute) mit einem Klick. Die Werkbank öffnet dazu kurz ein kleines Personio-Fenster. Darin liest sie mit der eigenen Personio-Anmeldung den Stundenzettel (dieselben Daten wie „Stundenzettel exportieren“), gibt die Minuten je Tag zurück, und das Fenster schließt sich wieder.
  - Voraussetzung: Personio ist im selben Browser angemeldet, und Pop-ups für `csp.synaforce.com` sind erlaubt. Verlangt Personio eine Anmeldung, dort anmelden und danach erneut klicken.
  - Das Skript läuft dafür zusätzlich auf `*.app.personio.com/my-desk`, tut dort aber nur etwas, wenn die Werkbank das Fenster geöffnet hat (Adresse mit `?mdqt-import=…`). Es liest nur die eigenen Zeiten und schickt sie ausschließlich an die Werkbank.
  - Die Personio-Adresse steht unter ⚙ → Personio (Standard: `https://synaforce-gmbh.app.personio.com`).
- Alternativ die CSV aus Personio (*Anwesenheiten → ⚙ → Stundenzettel exportieren*) in das Feld ziehen. Ältere Exporte im Format `TT.MM.JJJJ;Minuten` funktionieren weiterhin.
- Künftige Tage werden nicht übernommen. Der heutige Tag kommt erst dazu, wenn die Stempeluhr nicht mehr läuft (beim CSV-Import immer erst am nächsten Tag).
- Feiertage und Abwesenheiten aus Personio erscheinen als Etikett am Tag (Homeoffice nicht).

## Protokoll

Alle Aktionen der Werkbank (nur in diesem Browser). Ticketnummern sind Links (Klick: öffnen, Mittelklick: neuer Tab); oben kann man nach Text oder Ticket-Nr. filtern.

## Anhänge im Browser öffnen

- **.eml** wird direkt in der Werkbank als Mail angezeigt: Kopfzeilen, Text und Anhänge, auch weitergeleitete Mails. Das passiert vollständig im Browser, ohne Upload. Externe Bilder lädt die Vorschau erst auf Klick, Skripte in der Mail werden nie ausgeführt.
- **Vorschau ohne Download** („👁 Vorschau“ bzw. „👁 Anzeigen“): Die Datei wird nur in den Arbeitsspeicher geladen und in einem neuen Fenster angezeigt, ohne Upload und ohne Anmeldung. Auch Anhänge innerhalb von .eml-Mails lassen sich so ansehen.
  - Bilder: png, jpg, gif, webp, bmp, svg, avif (Klick wechselt zwischen eingepasst und Originalgröße)
  - Video und Audio: mp4, webm, mov, mp3, wav, m4a, ogg … (was der Browser abspielen kann)
  - Word: docx (Text, Tabellen, Bilder, Kopf-/Fußzeilen; komplexe Layouts können abweichen)
  - Excel: xlsx, xlsm, xlsb, xls, ods, csv (alle sichtbaren Blätter als Reiter, je Blatt die ersten 2.000 Zeilen, Werte statt Formeln)
  - Text: txt, log, json, xml, ps1 …
  - Keine Vorschau: altes .doc, PowerPoint, Visio – dafür „In Office öffnen“.
  - Dokumentinhalte laufen in einer abgeschotteten Ansicht ohne Skripte. Die Bibliotheken dafür ([docx-preview](https://github.com/VolodymyrBaydalka/docxjs), [SheetJS](https://sheetjs.com), JSZip) lädt Tampermonkey einmalig mit Prüfsumme.
- **Word, Excel, PowerPoint und Visio**: „🖥 In Office öffnen“ lädt die Originaldatei herunter, der Browser öffnet sie im lokal installierten Office. Änderungen werden **nicht** nach MultiData zurückgeschrieben. Die Datei öffnet sich in der geschützten Ansicht; zum Bearbeiten „Bearbeitung aktivieren“.

### Office-Dateien ohne Klick öffnen

Damit sich die Datei nach dem Download sofort in Office öffnet, braucht der Browser für den Dateityp die Einstellung „Dateien dieses Typs immer öffnen“. Beim ersten Öffnen eines Dateityps zeigt die Werkbank dazu eine kurze Anleitung für Chrome bzw. Edge. Das ist einmal je Dateityp (docx, xlsx …) nötig. Unter ⚙ → Office-Dateien lassen sich die Hinweise wieder einblenden.

## Datenschutz

- Lokal im Browser (localStorage) liegen: Signatur, Textbausteine, Entwürfe, Filter und Vorlagen, Personio-Zeiten und -Abwesenheiten (falls übernommen), Posteingangs-Vorschau, Protokoll, Ticket-Verlauf (zuletzt gesehener Stand der letzten 400 Tickets) und die Nummern der internen Zeiten-Tickets.
- Diese Daten werden nirgendwohin übertragen. Unter ⚙ → „Alle Werkbank-Daten in diesem Browser löschen“ lassen sie sich entfernen.
- **Copilot:** Mit ✨ geht der gewählte Text an Microsoft Copilot (über die Zwischenablage bzw. die Adresse). Nur nutzen, wenn das für Kundendaten erlaubt ist.
- **Diktieren:** Nur solange ein Diktat läuft (🎤), schickt der Browser die Sprachaufnahme an seinen Spracherkennungsdienst (Chrome: Google, Edge: Microsoft). Die Werkbank selbst speichert oder sendet keine Aufnahmen. Wer das nicht möchte, blendet den Knopf unter ⚙ → Diktieren aus.
- Das Skript spricht im Betrieb nur mit `csp.synaforce.com` und – bei „⟳ Aus Personio holen“ – im Personio-Fenster mit der eigenen Personio-Instanz. Vorschauen entstehen im Browser; „In Office öffnen“ lädt in den Downloads-Ordner. Außer beim Diktieren (s. o.) wird nichts in eine Cloud hochgeladen.
- Tampermonkey lädt beim Installieren/Aktualisieren zusätzlich die Vorschau-Bibliotheken von `cdn.jsdelivr.net` und `cdn.sheetjs.com` (fest versioniert, mit Prüfsumme).

## Hinweise

- Inoffizielles Werkzeug; es nutzt die interne Web-API von MultiData. Nach MultiData-Updates können einzelne Funktionen ausfallen, bis das Skript angepasst ist.
- Fehler und Wünsche bitte als GitHub-Issue oder direkt an Lukas Ebner.
