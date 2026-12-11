# NuORDER Client

A Windows program that turns brand linesheets and order forms into NuORDER-ready product data, handles product images, updates existing linesheets, and keeps a history of every run.

Current version: **3.5**

## Easiest way: download the compiled program (no building)

GitHub compiles the program by itself every time it changes. Download the newest one here:

**https://github.com/dioniciogarcia/tirsorder/releases/latest/download/NuORDER-Client.exe**

(or open the [Releases page](https://github.com/dioniciogarcia/tirsorder/releases)). Put it anywhere you like and double-click it.

**Updating:** open **Settings** in the program and press **Check for updates**, then **Update now**. The program downloads the newest version from GitHub, replaces itself and restarts. History and settings are kept. It also checks by itself when it starts (you can switch that off in Settings) and shows "Settings • update" in the menu when something new is available.

### How a new version is published
1. Change `nuorder_client.py` and raise `APP_VERSION` (for example 3.5 → 3.6).
2. Add a `### Version 3.23 - Linesheet Manager
- "Linesheet Updater" is now "Linesheet Manager", with three choices at the top:
  - Update a linesheet with the brand's changes (as before).
  - Cross-check a cleaned file with portal Data Exports: one file with sheet 1 "Existing styles (update)" (the portal rows with their _id, everything that differs updated and highlighted yellow - linesheet name, season, prices ...), sheet 2 "New styles" in the same format (move it to the first place and upload it next) and sheet 3 "Backup existing".
  - Archive styles: every style of the Data Export(s) gets archived = Y and "_[ARCHIVED]" added to Color and brand_id (black -> black_[ARCHIVED]); one file per export, with a Backup sheet.
- The result file opens automatically in every mode.

### Version 3.22 - Saint Laurent collection files
- New "Saint Laurent (collection file)" data type for the W HB / W MINI BAGS / W SLG ... collection files. The price lists are now shown as "Saint Laurent (price list)".
- STYLE NUMBER = STYLE CODE, NAME and DESCRIPTION = STYLE DESCRIPTION, COLOR = COLOR DESCRIPTION, COLOR CODE, DIVISION = PRODUCT CATEGORY, CATEGORY = FUNCTION (or MACRO FUNCTION), SUBCATEGORY = MICRO FUNCTION, COLLECTION NAME = LINE, FABRIC DESCRIPTION / FABRIC CODE = MATERIAL, HARDWARE = GALVA, GARMENT MEASUREMENTS = dimensions, RETAIL USD = $, SIZE 1 = OS, SEASON from the file name (FA27 -> FALL 2027), BRAND_ID = CONCATEN 1_COLOR (as in the NuORDER export), SKETCH pictures saved as BRAND_ID_01.
- The collection files have no wholesale price: run the Linesheet Updater (Pricing only) with the Saint Laurent price list to fill WHOLESALE USD.

### Version 3.21 - Majestic Filatures
- New Majestic Filatures data type (title "MAJESTIC FILATURES - ... LINE SHEET UPLOAD").
- Sizes: only the size columns (O/S, 1-5) holding 0 are offered; empty cells are not offered. O/S = OS. Products offered in OS and other sizes are listed in the log to check.
- Pictures: one picture per style is shared by all its colors (STYLE_COLOR_01 for every color, _02 when a style has two pictures).
- LINESHEET NAME from the title row, SEASON from the title (PF27), FABRIC DESCRIPTION = Materials, US COUNTRY OF SOURCING = Country of Origin, prices from WholeSale (USD) / Sugg. Retail (USD), BRAND_ID = STYLE NUMBER_COLOR.

### Version 3.20 - Updater backup sheet
- Linesheet Updater: the updated file now has a second sheet, "Backup", with the data as it was before the update; the columns that changed are highlighted in light blue.
- The updated file opens automatically when the Updater finishes.

### Version 3.19 - Saint Laurent price lists
- New Saint Laurent data type for the price lists (Status, Style, Line, Description, Department, Subdpt, prices).
- STYLE NUMBER = Style as written (554465 DTI0W), MATERIAL CODE = DTI0W, BRAND_ID = 554465DTI0W, NAME = Description, COLLECTION NAME = Line (ZNOT APPLICABLE left empty), DEPARTMENT, SUBCATEGORY = Subdpt (DEFAULT left empty), MASTER ORDER/CARRY OVER = Status, COLOR = NA, SIZE 1 = OS, SEASON from the file name (FW27 -> FALL 2027), one linesheet per department ("FW27 BELTS RP").
- Two price columns both called "USD" are now understood everywhere (also in the Linesheet Updater): the higher price is RETAIL USD, the other WHOLESALE USD.

### Version 3.18 - Balenciaga categories
- Balenciaga HOLIDAY and SPORT sheets: CATEGORY = Holiday / Sport (the sheet name). MLG sheet: CATEGORY = Leather Goods (was empty).

### Version 3.17 - Balenciaga
- New Balenciaga data type (detected automatically; before, these files were read as Velvet). Every sheet of the file is processed (WLG, MLG, WRTW, MRTW, W SHOE, JWL M, SUN W ...).
- LINESHEET NAME = season + sheet ("FALL 27 - WLG RP"), STYLE NUMBER and BRAND_ID = Style Material Color (A00U04-2ACRZ-1000), MATERIAL CODE and COLOR CODE taken from it, NAME = Product Name, FABRIC DESCRIPTION = Material Name, COLOR = Color Name, CATEGORY and GENDER from the sheet name, WHOLESALE USD = US WHLS Price, RETAIL USD = US MSRP, sizes from the Sizes list (U = OS), SEASON from the file name (FALL 27).
- Pictures from every sheet are saved as BRAND_ID_01 and resized; the Balenciaga logo at the top of each sheet is ignored.

### Version 3.16 - extract pictures without a data file
- Image Renaming tab: new choice "Extract pictures from PDFs or Excel files - no data file needed".
- Add PDFs and / or Excel files (or pick a folder). Name the pictures with:
  - PDF: model code (MMLDRITTO_01), model + color code (one copy per color), article / root code, or PDF name + page number (works for any PDF).
  - Excel: Style Number + Color (found automatically), or any one or two columns of the file. Logos above the table and below the Total row are ignored.
- Every picture is resized like the rest of the program (shortest side, JPG) and saved in an "Extracted Images" folder (changeable).

### Version 3.15 - JOOR order linesheets, open the result
- JOOR order files (sheet named "PO# 20558429") are recognised by the sheet name and their linesheet is named after it: "PO# 20558429 RP".
- When Clean Data & Images finishes, the cleaned Excel file (_Processed.xlsx) opens automatically.

### Version 3.14 - JOOR orders recognised
- JOOR order / PO exports (brand, PO Number, Start Ship / Complete on top, product table with Style Image) are now shown as "JOOR order" instead of "Unknown".

### Version 3.13 - JOOR upload template
- JOOR upload / export files (Action Code, Style Name, Style Number, Color Name, Sizes, Wholesale Price 1 ...) are detected automatically.
- STYLE NUMBER and NAME = Style Name, COLOR = Color Name, BRAND_ID = STYLE NUMBER_COLOR, sizes from the Sizes list, prices from Wholesale / Suggested Retail Price 1, Gender, Category1 / Category2, Season Name, ship dates when filled.
- Notes left in cells ("REVISAR: ...") are removed and listed in the log to review. Rows with Action Code "Delete" are skipped.
- Pictures are downloaded from Style Image 1, Style Image 2, Color Style Image and Color Swatch Image when those columns have links; the log says when they are empty.

### Version 3.12 - CORE season
- When no season can be found (column, title, file name or the Season box), SEASON is filled with CORE.

### Version 3.11 - JOOR orders, Givenchy, image links
- JOOR order exports (e.g. Shopbop orders): the product table ends at the "Total:" row, so phone numbers, e-mails, links and "Order last modified" lines are no longer read as products. Start Ship / Complete dates written above the table are used.
- Image links are also found by looking at the cells (e.g. Givenchy "IMAGE LOOKUP"), not only by the column name.
- New "Name the images with" option next to the link column: pick any column to name downloaded / extracted images (BRAND_ID by default).
- New columns recognised: OPEN SIZES (also "OPEN SEIZES"), US COST, US SRP, CAD COST, CAD SRP (also "CAS SRP"), CATEGORY, SUBCATEGORY / FAMILY, GENDER. "TU" sizes = OS.
- Colors like "201-DARK BROWN" are split into COLOR CODE 201 and COLOR DARK BROWN when there is no color code column.
- A season written above the table (e.g. "FALL 27") is used.
- Key fields are never empty: no sizes -> SIZE 1 = OS, no color -> NA, no name -> the Style Number.

### Version 3.10 - Gucci S73 layout
- Gucci linesheets with a single STYLE NUMBER column (no SMC / MATERIAL / COLOUR columns), WHOLESALE PRICE and RETAIL PRICE are now detected as Gucci.
- MATERIAL CODE and COLOR CODE are taken from the style number (A00TH1 EY000 1000).
- Ship windows like "15 APRIL 2027 - 31 AUG 2027" and size scales like "5-16 (HALF SIZES OFFERED BUT NO 5.5, 11.5 ...)" are handled.

### Version 3.9 - Gucci sizes
- Gucci linesheets now also get SIZE 1, SIZE 2 ... from SIZE SCALE (kept as text too): "34 - 42, INC HALF SIZES" -> 34, 34.5 ... 42; "36 - 39" -> 36, 37, 38, 39 (half sizes only when listed); "NO HALF SIZES" -> whole sizes only.
- Older Gucci master linesheets: STYLE NUMBER, BRAND_ID and picture names have no underscores any more (A00BZQ0PV004009).

### Version 3.8 - Gucci linesheets
- New Gucci profile for linesheets with a title row (e.g. WOMEN'S SHOES FW27 GUCCI MAGGIO COLLECTION), a SHIP WINDOW line and US COST / US MSRP columns. It is detected automatically, even when the file has other sheets.
- Output follows the cleaned NuORDER layout: LINESHEET NAME (title + RP), SEASON (FW27), STYLE NUMBER and BRAND_ID (full code), MATERIAL CODE, COLOR CODE, AVAILABLE FROM / UNTIL (from the ship window), SEASONALITY, NAME, DESCRIPTION, FABRIC DESCRIPTION, COLOR, HEEL HEIGHT, CATEGORY, DELIVERY MONTH, EXOTIC, PRINT/FOCUS, SIZE SCALE, WHOLESALE USD, RETAIL USD.
- Pictures in the PHOTO column are saved as BRAND_ID_01.
- Ship windows written like "15 APRIL - 31 AUGUST 2027" are now read correctly.
- Older Gucci master linesheets (with SMC and customer price columns) still work as before.

### Version 3.7 — one less tab
- The separate "MaxMara PDF" page was removed: everything it did is now inside the first tab (Clean Data & Images, Images section) and the Image Renaming tab.

### Version 3.6` section to the Changelog below (it becomes the release notes).
3. Push to `main`. GitHub (Actions tab → *Build NuORDER Client*) compiles `NuORDER-Client.exe` on Windows and publishes it as release `v3.6`, together with `nuorder_client.py`. This takes about 5 minutes.

## How to build and run yourself (Windows)

1. Install Python 3 from [python.org](https://www.python.org/downloads/). During setup, tick **"Add python.exe to PATH"**.
2. Put these three files in the same folder:
   - `nuorder_client.py`
   - `Build_NuORDER_Client.bat`
   - `Run_NuORDER_Client_without_building.bat`
3. Double-click **`Build_NuORDER_Client.bat`** and wait until the black window says **DONE!** (3–5 minutes). It installs openpyxl, Pillow and PyInstaller, then creates **`NuORDER Client.exe`** in the same folder.
4. Open **`NuORDER Client.exe`**.

To try the program without building the .exe, double-click `Run_NuORDER_Client_without_building.bat`.

## What it does

- **Linesheet Manager** (formerly Linesheet Updater): applies a brand's update file (prices, style numbers, names, season, dates, sizes, UPCs…) to a processed file or NuORDER data export, highlighting only the changed cells.
- **Image Renaming**: matches a folder of images to the products of a file and copies them renamed (`BRAND_ID_01`, `_02`…) and resized.
- **MaxMara PDF**: pulls the product pictures out of MaxMara's PDF catalogs (one JPG per product code starting with MML, saved as CODE.jpg), ready for the Image Renaming page.
- **History**: every run, with a saved copy of each cleaned data file.

Brand files, results and the built .exe are never uploaded to this repository (see `.gitignore`).

## Changelog

### Version 3.6 — MaxMara PDFs everywhere
- The first tab (Clean Data & Images) now has a "MaxMara PDF catalogs" block in the Images section: add the PDFs, tick to extract the pictures and/or fill sizes and fabric from them.
- The Image Renaming tab can also import MaxMara PDFs.
- "Pick a brand folder" now also finds the PDFs in the folder.
- Pictures taken from PDFs follow the same resizing rules as every other picture (shortest side, JPG, Lanczos).

### Version 3.5 — updates from GitHub
- New **Settings** page with **Check for updates** and **Update now**: downloads the newest compiled program from this repository's Releases, replaces the running one and restarts it. Shows the release notes of the newest version.
- Optional check at start-up (on by default), with a "Settings • update" marker in the menu.
- GitHub compiles `NuORDER-Client.exe` automatically (Actions workflow `Build NuORDER Client`) and publishes it as a Release, so building on the laptop is no longer needed.
- Running the Python file instead of the .exe also works: Update replaces `nuorder_client.py` (a `.bak` copy is kept).

### Version 3.4 — MaxMara data format
- **New data type "MaxMara"** (detected automatically from the Excel columns Exit Collection Description / Ship Window / VPN / Model / Class Description / Variant). Every sheet (MM1, MM2 ...) becomes its own linesheet.
- **Column rules (set up like MaxMara's NuORDER portal data):** STYLE NUMBER = VPN, NAME = Model (MML...), COLOR / COLOR CODE = Color Description / Variant, DESCRIPTION = Class Description, WHOLESALE USD = Cost, RETAIL USD = Retail, SEASON as written in the file name (SS27), BRAND_ID = STYLE NUMBER_COLOR, LINESHEET NAME = season - sheet (SS27 - MM1 RP).
- **Ship Window** becomes AVAILABLE FROM / UNTIL using the season year (Dec 1 - Feb 28 of SS27 = 12/1/2026 - 2/28/2027).
- **PDF catalogs in the Clean Data list:** add the brand's PDFs next to the Excel and the program reads them for the sizes (a size is offered when its quantity is above 0, per color), the fabric composition and the pictures, which are saved as BRAND_ID_01 (resized like the other images). A composition that does not add up to 100% is flagged in the log (the PDF text itself may be cut off).
- **PDF reader** improved over Randy's script: handles rotated pages, finds the same model on several pages, and flags anything it cannot place with certainty.

### Version 3.3 — MaxMara PDF images
- New **MaxMara PDF** page (based on Randy's extractor script): add one or more PDF catalogs, choose a folder, and the program saves the picture of every product code that starts with MML as `CODE.jpg`.
- The first picture of a repeated code is kept, existing files are never overwritten, and codes where the picture can't be identified with certainty are listed in the log to check by hand.
- Optional resizing (off by default on this page; the Image Renaming page resizes afterwards).
- The build files now install PyMuPDF.

### Version 3.2 — new design
- **Left sidebar**, always open, with the logo, version and the four sections as a menu. The current section is highlighted.
- **Accent colors:** Red, Purple, Pink, Blue (the default) and two-tone Olive & Old Rose. Pick one from the swatches at the bottom of the sidebar, and the program remembers it.
- **Theme switch:** Auto (follows Windows), Light or Dark. Dark mode also darkens the window's title bar on Windows.
- **Top bar** on every page with the title, a description and a summary badge, for example "2 files · 1 brand detected" or "4 runs saved".
- **White cards** with thin borders, numbered step circles and a short description under each title.
- **Collapsible sections** (Advanced, More settings, Images) are clean bars with a **+** box, title, description and a **Show / Hide** link.
- **Buttons** are white with a thin outline and turn to the accent color when you point at them. **Run** is filled with the accent color.
- **Sizes and spacing follow the Windows zoom level** (100%, 125%, 150%), so nothing gets cut off.
- **File list:** recognized brands show in green, and column headings are aligned left.
- **History buttons** are on two rows so none get cut off.

### Version 3.1 — image tools, saved copies, UPCs
- **Image Renaming tab:**
  - Pick product file(s) and an images folder, or a whole brand folder.
  - Works with processed files, NuORDER data exports and raw brand files. A raw file is only read, never saved.
  - Images are matched the same way as in the first tab and copied with new names into a `Renamed Images` folder inside the images folder.
  - Writes `Image_Renaming_Log.csv` and `Renaming_Log.txt`.
  - Runs are recorded in History.
- **Image resizing:**
  - Always on by default in both image tabs.
  - Same settings as XnConvert: shortest side 1024 px (adjustable from 500 to 6000), proportions kept, no borders, Lanczos, always resize.
  - Saved as JPG, about 100–200 KB each.
  - Transparent backgrounds become white, and photos are turned the right way up.
- **Pick a brand folder** button (Clean Data and Image Renaming tabs): finds every data file (.xlsx, .xlsm, .xlsb, .csv) and image in the folder and its sub-folders. It skips Excel's temporary files and anything the program made before.
- **Images section** is collapsed by default, and its bar shows what's on.
- **Linesheet list in the status box** at the end of each run: every linesheet name with its product count and row color.
- **Saved copies in History:**
  - Every Clean Data run keeps a copy of its cleaned data file (no images).
  - New **Open saved copy** and **Save copy as…** buttons.
  - Deleting a run, or **Clear all**, deletes its copy too, after a warning.
  - The run details show the linesheet names, and the Excel export includes linesheet names and copy locations.
- **Update UPCs** in the Linesheet Updater:
  - Each UPC goes into the UPC column of its matching size.
  - EAN, barcode and GTIN columns count as UPCs.
  - Works with one-row-per-size update files and UPC 1 / SIZE 1 layouts.
  - A UPC that lost its leading 0 in Excel gets it back.
  - A UPC that can't be placed (size not in the file, or no color given for a multi-color style) is listed on a new **"UPCs not placed"** sheet.
  - "Everything found" also updates UPCs.
- **Updater change log:** a product matched by style + color now says so.
- **Build file** now installs Pillow, which the image resizing needs.

### Version 3.0
- **History tab:** every Clean Data run is recorded and kept forever. You can search, open a run's folder or log, edit the brand, export to Excel, delete selected runs or clear all.
- **Linesheet Updater tab:**
  - Applies a brand's update file to a processed file or NuORDER data export.
  - Matches style numbers regardless of spaces, dashes or capitals, and scans every sheet and column.
  - "What to update" choices: everything, pricing, style numbers, names, season, dates, sizes or picked columns.
  - Blank cells never erase data, and a style without a color updates all its colors.
  - Only changed cells are highlighted yellow; `_id` and column order are untouched.
  - Saves `_Updated.xlsx` and a `_Changes.xlsx` log (Changes, Not in data file, Not in update, Column pairing, Conflicts).
- **Summer 27 fixes:**
  - Every sheet with the same layout is processed.
  - SIZE 1…N columns win over a grouped sizes column.
  - Sizes: 00-14 expands in even steps, `*` is removed, sizes are capitals and stored as text.
  - Available Month goes to DELIVERY MONTH, and dates are real dates shown as 1/15/2027.
- **Armani profiles:** GA Men, EA Men, EA Women, Bodywear and Armani Exchange.
  - Suit size scales expand (46S, 46R, 46L…).
  - UPCs come from BARCODE/EAN.
  - Pictures are named MODEL_FABRIC CODE_COLOR CODE.
- **Ferragamo update:** Italian or English headers, plus extra columns (Group, Typology, Heel High, Hardware Color…).
- **Gucci update:** BRAND_ID = Style_Material_Colour, plus Division, Seasonality, Delivery Month and Fabric Description.
- **Window:**
  - Collapsible Advanced and More settings sections. Advanced is hidden for brand profiles and opens by itself when the Style Number column is missing.
  - **Start over** button, which keeps the save folder.

### Before 3.0 — the foundation
- **Cleaning:** brand linesheets and order forms (.xlsx, .xlsm, .xlsb, .csv) become NuORDER-ready data.
  - Several files combine into one master file, with each linesheet in its own light row color and a legend.
- **Data Identifier:** recognizes JOOR exports, Ferragamo, Gucci, Velvet and NuORDER Default Data, and uses general rules with column mapping for anything else.
- **NuORDER rules:**
  - " RP" is added to every linesheet name, and an optional Linesheet Name box (for a single file) replaces the file's own name.
  - Color codes are padded to 3 digits.
  - WHOLESALE/RETAIL USD get 0.01 when there's no USD price.
  - Currency comes from the prices, and the season is kept as written.
  - Size ranges expand (23-34, XXS-XL).
- **Images:**
  - Pictures pasted in sheets are extracted, including in-cell pictures.
  - Image links are downloaded from every link column.
  - A folder of loose images can be matched to the products, including fuzzy names and short color names like BLK. Unclear images are skipped and listed.
  - Everything is named NAME_01, _02…
- **Built-in .xlsb reader**, so no extra software is needed.
- **Build files:** `Build_NuORDER_Client.bat` makes a single `NuORDER Client.exe`, and `Run_NuORDER_Client_without_building.bat` runs it directly.
