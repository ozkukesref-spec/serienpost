# Serienpost

Outlook-Add-in für personalisierte Serien-E-Mails. Läuft im klassischen Outlook für Windows, im neuen Outlook, in Outlook im Web und auf dem Mac. Versand über Microsoft Graph mit dem eigenen Postfach.

## Funktionen
- Empfänger aus Excel (.xlsx), CSV (UTF-8 oder Windows-1252, Trennzeichen automatisch), Outlook-Kontakten oder eingefügter Tabelle
- Spaltenzuordnung für An, Anzeigename, CC, BCC, Anhänge; Filter mit Bedingungen; Auswahl per Häkchen; doppelte Adressen entfernen
- Platzhalter in Betreff, Text und Dateinamen: `{{Spalte}}`, `{{Spalte|Ersatz}}`, `{{#wenn Spalte = Wert}}…{{sonst}}…{{/wenn}}`, `{{Datum}}`, `{{Nr}}`
- Editor mit Formatierung, eingefügten Bildern und HTML-Quelltext, oder Übernahme der geöffneten Outlook-Mail inklusive Bildern und Anhängen
- Anhänge für alle und pro Empfänger (Dateien oder ganzer Ordner), große Dateien per Upload-Session
- HTML oder Text, Wichtigkeit, Lese- und Übermittlungsbestätigung, CC/BCC für alle, Antwortadresse, Senden als anderes Postfach
- Pause zwischen Mails, geplanter Versand über den Server (Outlook darf zu sein), nur Entwürfe erzeugen
- Vorschau pro Empfänger, Prüfung vor dem Versand, Testmail, Pause/Abbruch, Protokoll mit CSV-Export und erneutem Senden
- Projekt speichern und laden (JSON), automatische Zwischenspeicherung

## Bauen
```
npm install
BASE_URL=https://deine-domain.de/serienpost npm run build
```
Mit `CLIENT_ID=<Anwendungs-ID>` wird die ID fest eingebaut, dann müssen Nutzer nichts eintragen. `dist/` auf einen HTTPS-Webserver hochladen, `dist/manifest.xml` in Outlook installieren. Einrichtung der Microsoft-Anmeldung: siehe `src/hilfe.html`.

## Aufbau
- `src/merge.js` Platzhalter-Engine
- `src/recipients.js` Import und Filter
- `src/graph.js` Anmeldung (Nested App Authentication) und Versand über Microsoft Graph
- `src/main.js` Oberfläche
- `manifest.template.xml` Add-in-Manifest (XML, für alle Outlook-Varianten)
