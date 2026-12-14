ENGLISH BELOW!

# =======
# Dutch
# =======

# Inventarislijst Excel naar Word

Een kleine Windows-applicatie waarmee je inventarisgegevens uit een Excelbestand (`.xlsx`) omzet naar een overzichtelijk Word-document (`.docx`). De applicatie heeft een wizard met drie stappen en is geschikt voor inventaris- en metadatabeschrijvingen.

## Functionaliteiten

- Selecteer een Excelbestand via een bestandsvenster.
- Kies welke werkbladen je wilt verwerken. Standaard zijn alle tabbladen geselecteerd.
- Verwerk geselecteerde tabbladen **van links naar rechts**, in dezelfde volgorde als in Excel.
- Laat ieder geselecteerd tabblad desgewenst op een nieuwe pagina beginnen.
- Sla het Word-document standaard op in dezelfde map als het Excelbestand, of kies zelf een bestandsnaam en locatie.
- Gebruik een scrollbare tabbladlijst met knoppen om alles te selecteren of deselecteren.
- Ontvang een melding na de export of bij een fout.

## Excelbestand voorbereiden

Elk tabblad wordt afzonderlijk verwerkt volgens dezelfde indeling:

| Kolom | Inhoud |
| --- | --- |
| A | Referentienummer van de beschrijving |
| B en verder | Metadata, bijvoorbeeld titel, auteur, jaar of omvang |
| Rij 1 | Kolomkoppen / namen van de metadatavelden |
| Rij 2 en verder | Eén beschrijving per rij |

Voorbeeld:

| Referentie | Titel | Auteur | Jaar |
| --- | --- | --- | --- |
| 12345 | Alice in Wonderland | Lewis Carroll | 1865 |
| 12346 | Voorbeeldtitel | Voorbeeldauteur | 1900 |

**Let op:**
- Rijen zonder referentienummer in kolom A worden overgeslagen.
- Lege metadatacellen worden overgeslagen.
- De applicatie gebruikt de waarden uit Excel (`data_only=True`). Formules moeten dus al een opgeslagen berekend resultaat hebben.
- Gebruik bij voorkeur een ingevulde kolomkop voor iedere metadatakolom.

## Gebruik

1. **Excelbestand selecteren:** klik op **Bladeren...** en kies een `.xlsx`-bestand. Klik daarna op **Volgende**.
2. **Verwerkingsinstellingen:** vink de gewenste tabbladen aan of uit. Gebruik eventueel **Alles selecteren** of **Alles deselecteren**. Zet indien gewenst **Elk tabblad op een nieuwe pagina beginnen** aan. Klik op **Volgende**.
3. **Export:** controleer de voorgestelde bestandsnaam en opslaglocatie, of kies een andere locatie via **Bladeren...**. Klik op **Exporteren naar Word**.

Met **Vorige** kun je teruggaan om keuzes aan te passen. De geselecteerde instellingen blijven tijdens het navigeren behouden.

## Opmaak van het Word-document

- **Tabbladnaam:** Heading 2, Aptos, 16 pt, niet vet.
- **Referentienummer:** Heading 3, Aptos, 14 pt, niet vet, met 8 pt ruimte ervoor en 4 pt erna.
- **Metadata:** echte Word-opsommingstekens (`List Bullet`), Aptos, 11 pt, met een linkerinspringing van 1,27 cm.
- **Veldnamen:** vetgedrukt, gevolgd door een dubbele punt en de waarde.
- **Normale tekst:** Aptos, 11 pt, regelafstand 1,16 en 8 pt ruimte na de alinea.

Voorbeeld van de inhoud:

**Tabblad: Boeken** (Heading 2)

**12345** (Heading 3, in het document niet vet)

- **Titel:** Alice in Wonderland
- **Auteur:** Lewis Carroll
- **Jaar:** 1865

De daadwerkelijke opmaak wordt toegepast in Word. Het exacte uiterlijk kan afhankelijk zijn van de geïnstalleerde lettertypen en het Word-thema.

## Installatie en starten

### Vereisten

- Windows met een werkende Python-installatie, inclusief `tkinter`.
- Python-packages: `openpyxl` en `python-docx`.
- Microsoft Word of een andere toepassing die `.docx` kan openen.

Installeer de packages indien nodig met:

```bash
python -m pip install openpyxl python-docx
```

Het script probeert ontbrekende packages ook zelf te installeren. Dit vereist een werkende `pip`-installatie en toegang tot de pakketbron. Op beheerde werkcomputers kan automatische installatie worden geblokkeerd.

### Starten

Sla het script op als bijvoorbeeld `Inventaris_Export.pyw` en dubbelklik erop. Een `.pyw`-bestand opent op Windows normaal gesproken zonder consolevenster. Het Excelbestand hoeft niet in dezelfde map als het script te staan.

## Uitvoer

Bij een invoerbestand `inventarislijst.xlsx` stelt de applicatie standaard de naam `inventarislijst_verwerkt.docx` voor, in dezelfde map als het Excelbestand.

Bestaat het uitvoerbestand al, dan vraagt de applicatie voordat het wordt overschreven.

## Problemen oplossen

| Probleem | Mogelijke oplossing |
| --- | --- |
| Dubbelklikken op `.pyw` opent niets | Controleer of Python en de `.pyw`-bestandskoppeling werken. Start een `.py`-kopie vanuit een terminal om foutmeldingen te zien. |
| Packages kunnen niet worden geïnstalleerd | Probeer `python -m pip install openpyxl python-docx` of neem contact op met de beheerder van de werkcomputer. |
| Een tabblad ontbreekt in Word | Controleer of het tabblad is aangevinkt in stap 2. |
| Een beschrijving ontbreekt | Controleer of kolom A van die rij een referentienummer bevat. |
| Een formule levert geen waarde op | Open het Excelbestand in Excel, laat de formules berekenen en sla het bestand opnieuw op. |
| Opslaan mislukt | Controleer of de doelmap schrijfbaar is en of het bestaande Wordbestand niet in gebruik is. |
| De opmaak wijkt af | Controleer of het lettertype Aptos beschikbaar is en bekijk de stijlen in Word. |

## Technische opbouw

- **`tkinter` / `ttk`:** grafische interface met drie stappen.
- **`openpyxl`:** uitlezen van werkbladen, kolomkoppen en rijen uit Excel.
- **`python-docx`:** aanmaken en opmaken van het Word-document.
- **`pathlib`:** werken met bestandsnamen en opslaglocaties.

De functies `configure_styles()` en `export_to_word()` houden de documentopmaak en de exportlogica gescheiden van de gebruikersinterface (`InventarisApp`). Dat maakt het mogelijk om later bijvoorbeeld een apart scherm voor opmaakinstellingen toe te voegen.

## Aandachtspunten

- De applicatie verwerkt `.xlsx`-bestanden; oudere `.xls`-bestanden worden niet ondersteund.
- Alle geselecteerde tabbladen worden in **één** Word-document samengevoegd.
- De tabbladvolgorde wordt niet gewijzigd door de volgorde waarin je de checkboxen aanklikt.
- Er wordt geen automatische inhoudsopgave gemaakt.
- Controleer het gegenereerde Word-document voordat je het verder verspreidt of publiceert.

# =======
# ENGLISH
# =======

# Excel Inventory List to Word

A small Windows application that converts inventory data from an Excel file (`.xlsx`) into a well-structured Word document (`.docx`). The application features a three-step wizard and is suitable for inventory records and metadata descriptions.

## Features

- Select an Excel file using a file browser.
- Choose which worksheets to process. By default, all worksheets are selected.
- Process selected worksheets **from left to right**, in the same order as in Excel.
- Optionally start each selected worksheet on a new page.
- Save the Word document to the same folder as the Excel file by default, or choose a custom filename and location.
- Use a scrollable worksheet list with buttons to select or deselect all worksheets.
- Receive a notification when the export is complete or if an error occurs.

## Preparing the Excel File

Each worksheet is processed separately using the same structure:

| Column | Content |
| --- | --- |
| A | Reference number of the record |
| B onwards | Metadata, such as title, author, year, or extent |
| Row 1 | Column headers / metadata field names |
| Row 2 onwards | One record per row |

Example:

| Reference | Title | Author | Year |
| --- | --- | --- | --- |
| 12345 | Alice in Wonderland | Lewis Carroll | 1865 |
| 12346 | Example Title | Example Author | 1900 |

**Important:**
- Rows without a reference number in column A are skipped.
- Empty metadata cells are skipped.
- The application uses the stored values from Excel (`data_only=True`). Formulas must therefore already have a saved calculated result.
- It is recommended to provide a column header for every metadata column.

## How to Use

1. **Select Excel File:** Click **Browse...** and select an `.xlsx` file. Then click **Next**.
2. **Processing Settings:** Select or deselect the worksheets you want to process. Use **Select All** or **Deselect All** if needed. Optionally enable **Start each worksheet on a new page**. Click **Next**.
3. **Export:** Review the suggested filename and save location, or choose a different location using **Browse...**. Click **Export to Word**.

Use **Back** to return to previous steps and adjust your selections. Your settings are preserved when navigating between steps.

## Word Document Formatting

- **Worksheet name:** Heading 2, Aptos, 16 pt, not bold.
- **Reference number:** Heading 3, Aptos, 14 pt, not bold, with 8 pt spacing before and 4 pt after.
- **Metadata:** Native Word bullet points (`List Bullet`), Aptos, 11 pt, with a left indentation of 1.27 cm.
- **Field names:** Bold, followed by a colon and the corresponding value.
- **Normal text:** Aptos, 11 pt, line spacing of 1.16, and 8 pt spacing after each paragraph.

Example document content:

**Worksheet: Books** (Heading 2)

**12345** (Heading 3, not bold in the actual document)

- **Title:** Alice in Wonderland
- **Author:** Lewis Carroll
- **Year:** 1865

The formatting is applied directly in Word. The exact appearance may vary depending on the installed fonts and Word theme.

## Installation and Running the Application

### Requirements

- Windows with a working Python installation, including `tkinter`.
- Python packages: `openpyxl` and `python-docx`.
- Microsoft Word or another application capable of opening `.docx` files.

If necessary, install the required packages using:

```bash
python -m pip install openpyxl python-docx
```

The script also attempts to install missing packages automatically. This requires a working `pip` installation and access to the package repository. Automatic installation may be blocked on managed work computers.

### Running the Application

Save the script as, for example, `Inventaris_Export.pyw` and double-click it. On Windows, a `.pyw` file normally opens without a console window. The Excel file does not need to be in the same folder as the script.

## Output

For an input file named `inventarislijst.xlsx`, the application suggests `inventarislijst_verwerkt.docx` as the default output filename, in the same folder as the Excel file.

If the output file already exists, the application asks for confirmation before overwriting it.

## Troubleshooting

| Problem | Possible Solution |
| --- | --- |
| Double-clicking the `.pyw` file does nothing | Check that Python and the `.pyw` file association are working. Run a `.py` copy from a terminal to view error messages. |
| Packages cannot be installed | Try `python -m pip install openpyxl python-docx` or contact your work computer administrator. |
| A worksheet is missing from the Word document | Check whether the worksheet was selected in step 2. |
| A record is missing | Check whether column A of that row contains a reference number. |
| A formula produces no value | Open the Excel file in Excel, recalculate the formulas, and save the file again. |
| Saving fails | Check that the destination folder is writable and that the existing Word document is not in use. |
| Formatting looks different | Check that the Aptos font is available and review the styles in Word. |

## Technical Structure

- **`tkinter` / `ttk`:** Three-step graphical user interface.
- **`openpyxl`:** Reads worksheets, column headers, and rows from Excel.
- **`python-docx`:** Creates and formats the Word document.
- **`pathlib`:** Handles filenames and save locations.

The `configure_styles()` and `export_to_word()` functions keep document formatting and export logic separate from the user interface (`InventarisApp`). This makes it possible to add, for example, a separate screen for formatting settings in the future.

## Notes and Limitations

- The application processes `.xlsx` files; older `.xls` files are not supported.
- All selected worksheets are combined into **one** Word document.
- Worksheet order is not affected by the order in which you click the checkboxes.
- No automatic table of contents is generated.
- Review the generated Word document before distributing or publishing it.
