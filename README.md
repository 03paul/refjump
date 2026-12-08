# RefJump – Excel-Add-in für Formel-Referenzen (Mac)

| Shortcut (Mac) | Wirkung |
|---|---|
| `Ctrl + Option + 1` … `9` | springt zur n-ten Referenz der Formel in der aktiven Zelle (auch auf andere Blätter) |
| `Ctrl + Option + 0` | springt zur letzten Ursprungszelle zurück (Stack, beliebig tief verschachtelt) |

Beispiel: In `=A12+Inputs!B13` springt `⌃⌥2` nach **Inputs!B13**. Dort kannst du mit `⌃⌥1` weiter in die nächste Formel springen. Jedes `⌃⌥0` geht eine Ebene zurück.

Auf Windows und im Web gilt `Ctrl + Alt + Shift + Zahl`, weil `Ctrl+Alt` dort auf deutschen Tastaturen AltGr ist (z. B. `{ [ ] }`).

## Was gezählt wird

Referenzen werden **in der Reihenfolge gezählt, in der sie in der Formel stehen**. **Doppelte werden nur einmal gezählt** (`=IF(A1>0,A1,B1)` → 1 = A1, 2 = B1).

- Zellen und Bereiche: `A1`, `$A$1`, `A1:B5`, `C:C`, `2:4`, Spill `A1#`
- Andere Blätter: `Inputs!B13`, `'Mein Blatt'!C3`, 3D-Bezüge `Jan:Dez!B5` (Sprung auf das erste Blatt)
- Definierte Namen (arbeitsmappen- und blattbezogen). Namen ohne Zellbereich, z. B. eine Konstante, werden gezählt, sind aber nicht anspringbar.
- Tabellen: `Sales[Preis]`, `[@Menge]`, `Sales[[#Totals],[Preis]]`, `Sales[#All]`
- **Nicht** gezählt werden Funktionsnamen, Text in Anführungszeichen, `LET`/`LAMBDA`-Variablen und Fehlerwerte.
- Externe Mappen (`[Book.xlsx]Sheet!A1`) werden gezählt, aber nicht angesprungen.

Mit dem Ribbon-Button **Start → RefJump** öffnest du einen Taskpane. Er zeigt die nummerierten Referenzen der aktiven Zelle und den Stack. Mit einem Klick auf eine Referenz springst du ebenfalls dorthin.

## Installation (einmalig)

Office-Add-ins bestehen aus einem Manifest und ein paar Web-Dateien. Diese müssen per HTTPS erreichbar sein. Dafür gibt es zwei Wege.

### Variante A – GitHub Pages (empfohlen, kein Server nötig)

1. Lege ein neues GitHub-Repo an, z. B. `refjump`, und lade alle Dateien dieses Ordners hoch.
2. Gehe im Repo zu **Settings → Pages**. Wähle als Source **Deploy from branch** und dann `main` / `(root)`.
3. Setze die URL im Manifest:
   ```bash
   ./configure.sh https://<dein-github-user>.github.io/refjump
   ```
   Committe das geänderte `manifest.xml` und pushe es. Das ist optional, aber dann ist die Datei im Repo aktuell.
4. Kopiere das Manifest zu Excel:
   ```bash
   ./install-mac.sh
   ```
5. Beende Excel komplett mit **Cmd+Q** und starte es neu. Gehe dann zu **Start → Add-ins → Meine Add-ins** (ggf. „Entwickler-Add-ins“) und wähle **RefJump**.

Der Code ist dann öffentlich, enthält aber keine Daten. Die Formeln werden ausschließlich lokal in Excel verarbeitet.

### Variante B – lokal

```bash
./serve-local.sh      # muss laufen, solange du Excel nutzt
./install-mac.sh
```
Das Manifest zeigt standardmäßig auf `https://localhost:3000`.

## Nutzung und bekannte Eigenheiten

- **Aktivierung pro Mappe:** Office lädt das Add-in erst, nachdem es in einer Mappe einmal geöffnet wurde. Klick also in einer neuen Mappe einmal auf **RefJump**. Den Taskpane kannst du danach wieder schließen. Ab dann lädt die Mappe das Add-in beim Öffnen automatisch, die Einstellung wird dabei in der Datei gespeichert.
- **Shortcut-Konflikt:** Wenn Excel oder ein anderes Add-in die Kombination schon belegt, fragt Excel beim ersten Drücken, welche Aktion gelten soll. Zurücksetzen kannst du das über das „Sag mir“-Suchfeld mit *Reset Office Add-in Shortcut Preferences*.
- **Andere Tasten:** Passe `shortcuts.json` an, z. B. `"mac": "Ctrl+Alt+Shift+1"`, und starte Excel neu.
- Pro geöffneter Mappe gibt es einen eigenen Stack. Er liegt im Speicher, nach dem Schließen ist er leer.
- Ausgeblendete Blätter werden nicht angesprungen. Ohne offenen Taskpane gibt es kein visuelles Feedback, weil Office.js keine Statusleiste hat.
- Voraussetzung ist Excel für Mac ab Version 16.55 (Microsoft 365).

## Updates / Cache

Excel für Mac cached Add-in-Dateien. Wenn Änderungen nicht ankommen, beende Excel und leere diese Ordner:

```bash
rm -rf ~/Library/Containers/com.microsoft.Excel/Data/Library/Caches/*
rm -rf ~/Library/Containers/com.microsoft.Excel/Data/Library/Application\ Support/Microsoft/Office/16.0/Wef/*
```

## Deinstallation

```bash
rm ~/Library/Containers/com.microsoft.Excel/Data/Documents/wef/refjump.manifest.xml
```

## Dateien

| Datei | Zweck |
|---|---|
| `manifest.xml` | Add-in-Definition (Shared Runtime, Ribbon-Button, Verweis auf Shortcuts) |
| `shortcuts.json` | Tastenkombinationen → Aktionen |
| `taskpane.html` | Laufzeitseite und Taskpane |
| `parser.js` | Formel-Tokenizer, extrahiert die Referenzen in Reihenfolge |
| `refjump.js` | Auflösung (Blätter, Namen, Tabellen), Sprung, Stack |
| `test/` | `node test/parser.test.js`, `node test/flow.test.js` |
