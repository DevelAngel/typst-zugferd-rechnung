# ZUGFeRD-Rechnungen aus Excel

ZUGFeRD-Rechnungen (EN 16931) aus Excel-Lieferscheindaten erzeugen, mit Typst,
invoice-pro, Mustang und PowerShell unter Windows.

## Idee

Die Rechnungsdaten werden wie gewohnt in Excel erfasst. Die Excel-Datei wird auf
eine Verknüpfung gezogen, daneben entsteht eine ZUGFeRD-Rechnung als PDF. Wer
die Rechnung erstellt, muss weder Typst noch PowerShell kennen.

```
Excel (.xlsx)
  -> rechnung.ps1
       1. Typst + invoice-pro   erzeugt PDF/A-3b mit Rechnungs-XML
       2. Mustang               extrahiert die XML und ergänzt die fehlenden Metadaten
       3. Mustang               prüft das Ergebnis
  -> PDF neben der Excel-Datei
```

### Warum so?

- **Elektronische Rechnung:** Die Ausstellungspflicht gilt je nach Umsatz des
  Ausstellers ab 2027 oder 2028.
- **Excel bleibt:** keine neue Oberfläche, kein CSV-Export. Typst liest die
  `.xlsx` direkt (Paket `spreet`).
- **Keine Makros:** Die Arbeitsmappe bleibt eine reine `.xlsx`.
- **Warum Mustang:** Typst CLI 0.15.1 kann die für ZUGFeRD nötigen XMP-Metadaten
  noch nicht in das PDF schreiben. Das Java-Programm Mustang ergänzt sie nach
  dem Erzeugen. Stand der Funktion in Typst:
  https://github.com/typst/typst/issues/5667
- **PowerShell-Skript:** führt alle Schritte nacheinander aus und bricht bei
  Fehlern ab.

## Installation unter Windows

### 1. Typst und Java

In PowerShell:

```powershell
winget install --id Typst.Typst --version 0.15.1
winget pin add --id Typst.Typst
winget install --id EclipseAdoptium.Temurin.21.JRE
```

Die Version wird festgehalten, damit ein Update die Vorlage nicht unbemerkt
bricht.

Danach PowerShell neu öffnen und prüfen:

```powershell
typst --version
java -version
```

### 2. Repository klonen

Die Mustang-JAR liegt per Git LFS im Repository. Git for Windows bringt Git LFS
mit:

```powershell
winget install --id Git.Git
```

PowerShell neu öffnen, dann:

```powershell
git lfs install
cd "$([Environment]::GetFolderPath('MyDocuments'))"
git clone <Repository-URL> Rechnung
```

**Nicht als ZIP herunterladen:** Das ZIP enthält in der Regel statt der JAR nur
eine kleine Verweisdatei. Die echte JAR ist rund 59 MB groß. Ist sie viel
kleiner, im Repository-Ordner nachladen:

```powershell
git lfs pull
```

### 3. Ordnerstruktur

```
Rechnung\
├── rechnung.ps1
├── Mustang-CLI-2.26.0.jar
└── vorlage\
    ├── rechnung.typ
    └── eingabe.xlsx      (Beispieldaten)
```

### 4. Eigene Daten

Aussteller, Empfänger und Positionen stehen ausschließlich in der Excel-Datei.
`vorlage\rechnung.typ` enthält nur Layout und Logik.

Ausgefüllte Excel-Dateien mit echten Daten **nicht committen**. Ins Repository
gehört nur die Beispielmappe.

### 5. Verknüpfung erstellen

1. Rechtsklick auf den Desktop, **Neu → Verknüpfung**.
2. Als Speicherort eingeben (Pfad anpassen):

   ```
   powershell.exe -NoProfile -ExecutionPolicy RemoteSigned -File "C:\Users\NAME\Documents\Rechnung\rechnung.ps1"
   ```

3. Als Namen `Rechnung erstellen` vergeben.

Den echten Pfad liefert `Umschalt` + Rechtsklick auf `rechnung.ps1`, **Als Pfad
kopieren**.

"Senden an → Desktop" reicht nicht: Diese Verknüpfung zeigt direkt auf die
`.ps1` und nimmt keine hineingezogene Datei an.

Blockiert Windows das Skript als nicht signiert, nach Prüfung des Inhalts einmal
freigeben:

```powershell
Unblock-File "C:\Users\NAME\Documents\Rechnung\rechnung.ps1"
```

## Benutzung

1. `vorlage\eingabe.xlsx` kopieren, umbenennen, ausfüllen, **speichern**.
2. Die Datei mit der Maus auf die Verknüpfung **Rechnung erstellen** ziehen.
3. Das PDF entsteht neben der Excel-Datei mit gleichem Namen und wird geöffnet.
4. Rechnungsnummer, Empfänger und Summe prüfen.

Beim ersten Lauf lädt Typst die Pakete aus dem Internet.

Ein vorhandenes PDF gleichen Namens wird überschrieben. Ist es noch geöffnet,
vorher schließen. Eine bereits versendete Rechnung wird über eine
Rechnungskorrektur berichtigt, nicht ersetzt. Der Aussteller muss die versendete
Datei unverändert aufbewahren.

## Aufbau der Excel-Datei

Blattnamen, Feldnamen und Spaltenreihenfolge nicht ändern. In den ersten drei
Blättern steht in Spalte A der Feldname und in Spalte B der Wert. Felder mit dem
Zusatz `(optional)` dürfen leer bleiben.

### Blatt `Rechnung`

- `Rechnungsnummer`: vom Aussteller vorgegeben
- `Rechnungsdatum`

### Blatt `Empfänger`

- `Kundennummer`
- `Name`
- `Zusatz (optional)`: z. B. Niederlassung
- `Straße`
- `PLZ Ort`
- `E-Mail (optional)`

### Blatt `Absender`

- `Firma (optional)`
- `Name`
- `Straße`
- `PLZ Ort`
- `E-Mail (optional)`
- `Fax (optional)`
- `Mobil 1 (optional)`
- `Mobil 2 (optional)`
- `Steuer-Nr.`
- `USt-IdNr. (optional)`
- `Bank`
- `IBAN`
- `BIC (optional)`
- `Zahlungsziel (Tage)`

### Blatt `Positionen`

Zeile 1 enthält die Überschriften, ab Zeile 2 steht je Zeile eine Position.

- **A `Lieferdatum`:** Positionen werden danach gruppiert
- **B `Artikelbezeichnung`**
- **C `Menge`**
- **D `VE`:** Verpackungseinheit aus der Auswahlliste
- **E `Einzelpreis`:** netto, je Verpackungseinheit
- **F `USt %`:** als Zahl, z. B. `7`
- **G `Herkunft`:** Ländercode mit 2 Buchstaben

Auswahlliste für `VE`: `Stk`, `kg`, `Bund`, `10er Bund`, `Kiste`, `Kisten`,
`Schale`, `Schalen`, `h`, `m`, `Psch`. Eine neue Einheit muss in die
Auswahlliste und in `einheiten` in `rechnung.typ`.

## Fehlersuche

- **Fenster schließt sofort:** `-NoExit` vor `-NoProfile` in das
  Verknüpfungsziel einfügen.
- **`typst` oder `java` nicht gefunden:** ab- und wieder anmelden.
- **`dictionary does not contain key`:** Feldname oder Einheit fehlt oder ist
  anders geschrieben.
- **`IP-PERIOD-03`:** `references.service-time()` fehlt im `references`-Block.
- **`IP-EADDR-01` (Warnung):** keine E-Mail hinterlegt; bei ZUGFeRD optional.

Vorlage ohne Skript testen (im Ordner `vorlage`):

```powershell
typst compile --pdf-standard=a-3b rechnung.typ
```

Das so erzeugte PDF ist **nicht** zum Versand geeignet, weil der Mustang-Schritt
fehlt.
