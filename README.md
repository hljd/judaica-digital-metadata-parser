# Judaica Digital Metadata Parser (JDMP)

Builds a ready-to-import **SharedShelf** spreadsheet for a batch of digitized Judaica items (posters, ephemera, memorabilia, photographs).

Upload two files, answer a few questions, and download a filled-in SharedShelf template:

- **URNs file:** the DRS export listing each image file and its URN.
- **Descriptive metadata file:** your spreadsheet of titles, dates, and other details for each item.

The app combines them, adds the standard Judaica Division values (repository, rights, crediting, and so on), and keeps only the template columns it fills in.

## Opening the app

Go to **[jdmpnew.streamlit.app](https://jdmpnew.streamlit.app/)** in any web browser.

If the page says the app has gone to sleep, click the button to wake it up and wait a minute for it to start.

## Using the app

1. **Upload the URNs file** exported from DRS, as it comes: Excel (`.xlsx`), CSV, or text (`.txt`). Both the older DRS export (`FILE-URN`, `FILE-OSN`, `OBJ-OSN` columns) and the newer one (an object row followed by its image rows) work.
2. **Upload the descriptive metadata file:** Excel, CSV, or text.
3. **Check each file's selections:** the worksheet, the header row (the row with column names), and the columns below. The app usually picks these correctly. Open **Preview the first rows** to check. For CSV or text files with garbled text, open **Text file options** and try another encoding (for Hebrew, try Windows-1255).
   - **URN column:** each image's delivery URN (`FILE-URN` or `Delivery URN`). Rows with no URN (such as the METS `.xml` rows) are skipped, and the app says how many images it found.
   - **Match fields:** the item ID found in both files, used to pair each image with its row of descriptive metadata. In the URNs file this is the object ID (`Object OSN` or `FILE-OSN`); in the descriptive metadata, `FileName` or the column whose values match (such as `directory`).
   - **Classification number column:** the object ID (`Object OSN` or `OBJ-OSN`). See *What the app fills in*.
4. **Answer the questions about the batch:**
   - **Metadata type:** Posters, Ephemera, Memorabilia, or Photographs.
   - **Cataloging type:** Full Cataloging or Provisional Records (the default).
   - **Geographic type:** Israel or World Judaica. For World Judaica, also choose the column that holds each item's country.
   - **Title, start date, and end date columns** from your descriptive metadata.
   - **General note:** a column from your descriptive metadata, your own text, or no note.
5. **Enter the creator and subject** (optional). Whatever you type is used for every row.
6. **Choose the rights statement** (the standard Harvard statement, or your own text) and the **crediting source** (the fund that paid for digitization).
7. **Check the preview** of the first 10 rows and any warnings above it, then click **Download** for Excel or CSV. The file is named after the URNs file, for example `JDMP_JPCDPAFI1-1845-1.xlsx`.

The download buttons appear once both files are uploaded, but stay greyed out until every required choice is made. The app lists what is still missing, including any "OTHER" text box left empty.

### Optional: preview the images

Open **Preview URN Images** to page through the images in the URNs file, using the arrows or by typing a number. If no image appears, click **Open in browser** and log in with your HarvardKey.

### Optional: use a different template or crediting table

Open **Optional Uploads** to use your own SharedShelf template or crediting table. Otherwise the app uses the defaults stored with it (see *For maintainers*).

## What the app fills in

Every row gets the same fixed values:

| Column | Value |
|---|---|
| SSID | `NEW` |
| File Count | `1` |
| Repository, Image Repository | Judaica Division, Widener Library |
| Send To Harvard | TRUE |
| In House Use Only, Export Only In Group | FALSE |

The other columns come from your files and choices:

| Column | Where it comes from |
|---|---|
| **Filename** | `drs:` followed by the item's URN |
| **Repository Classification Number, Image Classification Number** | The object ID from the classification number column, in capitals, with the first underscore removed (`JPHP_457_1` becomes `JPHP457_1`). All images of one object share it. |
| **Repository Number** | The same, followed by ` (classification)` |
| **Title** | See *Titles* below |
| **Date Description, Earliest and Latest Dates** (both the ARTstor and standard versions) | Your start and end date columns. See *Dates* below. |
| **Work Type, Materials/Techniques, Materials Techniques Note** | `posters`, `ephemera`, or `photographs`. Left blank for Memorabilia. |
| **Culture** | `Israeli` (Israel) or `Jewish` (World Judaica) |
| **Artstor Country** | `Israel` (Israel), or your country column (World Judaica) |
| **Description** | Your general note |
| **Creator, Subject** | What you typed |
| **Rights, Rights/Access Information** | Your rights statement |
| **Notes** | The crediting note for the fund you chose |

### Titles

- **Full Cataloging:** the title exactly as in your spreadsheet.
- **Provisional Records:** the title with a collection name before it and `[CATALOGING IN PROCESS.]` after it, for example:
  `Judaica Photograph Collection - Jews in Germany, Frankfurt am Main, music, 1934 [CATALOGING IN PROCESS.]`

| Metadata type | Israel | World Judaica |
|---|---|---|
| Posters | Israel Poster Collection | Judaica Poster Collection |
| Ephemera | Israel Ephemera Collection | Judaica Ephemera Collection |
| Memorabilia | Israel Realia Collection | Judaica Realia Collection |
| Photographs | Israel Photograph Collection | Judaica Photograph Collection |

### Dates

Dates should be years (such as `1934`). If a cell holds more than a year, such as `1840s?`, `ca. 1900`, or `1995-05-01`, the app takes the first four-digit year from it and lists those items so you can check them. A date with no year in it (such as `unknown`) counts as blank.

| Your spreadsheet | Date Description | Earliest | Latest |
|---|---|---|---|
| Start 1840, end 1849 | 1840-1849 | 1840 | 1849 |
| Start and end both 1934 | 1934 | 1934 | 1934 |
| Start only | the start year | start | start |
| End only | the end year | end | end |
| Start later than end | the start year | start | start |
| Both blank | 1900-(this year) | 1900 | this year |

The app warns you when any of the last three cases happens, and names the items, so you can check those rows.

## Good to know

- **Rows are paired by the match fields, not by position.** The two files can be in any order. The download follows the order of the URNs file, with one row per image.
- **Several images can share one row of descriptive metadata.** For example, in the newer DRS export, the images `JPCDPAFI1.0001` and `JPCDPAFI1.0002` both belong to object `JPCDPAFI1`, which has one metadata row. Each image still gets its own row in the download.
- The app warns you if:
  - an image's item is missing from the descriptive metadata. That image still gets a row, but with a blank title, note, and country, and the default dates. Fix these before downloading.
  - a title, country, or classification number is blank. The cell is left blank in the download; the app names the items.
  - Metadata rows for items not in this batch are simply left out (the app shows how many), so one metadata file can cover several batches.
  - the same match value appears more than once in the descriptive metadata. Only the first of those rows is used.
- The CSV download opens correctly in Excel, including Hebrew and other non-English characters.
- Nothing you upload is saved. Closing or reloading the page clears everything.

## Troubleshooting

| Problem | What to do |
|---|---|
| No URN column is picked, or "0 images found" | Check the worksheet and header row (newer DRS Excel exports keep the data on the **Data** worksheet), then choose the URN column by hand. |
| Garbled text in the preview (CSV or text files) | Open **Text file options** and try another encoding. For Hebrew, try Windows-1255. |
| ".xls files are not supported" | Open the file in Excel and save it as `.xlsx`. |
| "Key mismatch detected" | The list shows items in the URNs file with no descriptive metadata. Check the match fields, look for typos in the match values, or add the missing rows. |
| "Duplicate Match Field values" | Two rows of descriptive metadata have the same match value. Only the first is used; remove or fix the other. |
| "The template is missing these columns" | The uploaded template is not the standard SharedShelf template. Remove it to use the default. |
| The download buttons are greyed out | Read the message above them: it lists the choices or text still needed. |
| A crediting source is missing from the list | Upload an updated crediting table under **Optional Uploads**, or choose **OTHER** and type the note. |
| No image in the preview | Click **Open in browser** and log in with your HarvardKey, then return to the app. |

---

## For maintainers

- **Versions:** each script is a separate Streamlit app.

  | Script | Version | Link | Status |
  |---|---|---|---|
  | `jdmp_v2.py` | Reduced (keeps only the columns it fills) | [jdmpnew.streamlit.app](https://jdmpnew.streamlit.app/) | **Official.** This is the link to give library staff. |
  | `jdmp_v1.py` | Full (keeps all template columns) | [jdmpold.streamlit.app](https://jdmpold.streamlit.app/) | **Outdated** (the app says so): no longer updated, reads Excel only, and pairs rows by position |

- **Code:** `jdmp_v2.py` is the app; `file_import.py` reads the uploaded files (Excel, CSV, TSV, TXT; worksheet and header row) and turns a newer DRS export into one row per image with its `Object OSN`. `jdmp_v1.py` reads Excel only.
- **Requirements:** `requirements.txt` sets minimum and maximum versions (Streamlit 1.49+, pandas 2.2–3.x, openpyxl 3.1+), because Streamlit Community Cloud installs the newest versions allowed. The app is tested with both pandas 2 and pandas 3.
- **Default files** (read from the app's folder):
  - `SharedShelf Template.xlsx`: the empty template whose column headers define the output.
  - `Notes-Crediting - Translation Table - Column DB.xlsx`: two columns, `source` (the short fund name shown in the app) and `notes` (the full crediting text). Add a row here to add a fund.
- **Output columns:** the template's own column order, keeping only the columns the app fills in (plus Creator and Subject, even when blank).
- **Repositories:** [hljd/judaica-digital-metadata-parser](https://github.com/hljd/judaica-digital-metadata-parser) is the official copy; [qiucanrong/judaica-digital-metadata-parser](https://github.com/qiucanrong/judaica-digital-metadata-parser) is a personal copy with the same history. Make changes in one, then push the same commits to the other so they stay in sync.
- **Running locally:**
  ```bash
  python3 -m venv .venv
  .venv/bin/pip install -r requirements.txt
  .venv/bin/streamlit run jdmp_v2.py
  ```
- **Codespaces:** `.devcontainer/` starts `jdmp_v2.py` automatically.
