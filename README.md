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

1. **Upload the URNs file** as Excel (`.xlsx`). DRS exports it as a text (`.txt`) file: open that file in Excel and save it as an Excel workbook first. The app removes rows with no `FILE-URN` (such as the METS `.xml` rows) and says how many rows remain.
2. **Upload the descriptive metadata file** (`.xlsx`).
3. **Check the match fields:** `FILE-OSN` in the URNs file and `FileName` in the descriptive metadata are picked automatically when present. The app uses them to pair each image with its row of descriptive metadata.
4. **Answer the questions about the batch:**
   - **Metadata type:** Posters, Ephemera, Memorabilia, or Photographs.
   - **Cataloging type:** Full Cataloging or Provisional Records (the default).
   - **Geographic type:** Israel or World Judaica. For World Judaica, also choose the column that holds each item's country.
   - **Title, start date, and end date columns** from your descriptive metadata.
   - **General note:** a column from your descriptive metadata, your own text, or no note.
5. **Enter the creator and subject** (optional). Whatever you type is used for every row.
6. **Choose the rights statement** (the standard Harvard statement, or your own text) and the **crediting source** (the fund that paid for digitization).
7. **Check the preview** of the first 10 rows, then click **Download** for Excel or CSV.

The download buttons appear only once every required choice is made. If something is missing, the app lists it.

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
| **Repository Classification Number, Image Classification Number** | The item's `OBJ-OSN`, in capitals, with the first underscore removed (`JPHP_457_1` becomes `JPHP457_1`) |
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

Dates must be years (such as `1934`).

| Your spreadsheet | Date Description | Earliest | Latest |
|---|---|---|---|
| Start 1840, end 1849 | 1840-1849 | 1840 | 1849 |
| Start and end both 1934 | 1934 | 1934 | 1934 |
| Start only | the start year | start | start |
| End only | the end year | end | end |
| Start later than end | the start year | start | start |
| Both blank | 1900-2025 | 1900 | 2025 |

The app warns you when any of the last three cases happens, so you can check those rows.

## Good to know

- **Rows are paired by the match fields, not by position.** The two files can be in any order. The download follows the order of the URNs file, with one row per image.
- For a multi-image item, give **each image its own row** in the descriptive metadata, with a match value matching that image's `FILE-OSN` (for example `JPHP_457_4_1` and `JPHP_457_4_2`).
- The app warns you if:
  - an item is in one file but not the other. An image with no descriptive metadata still gets a row, but its title, note, and country show `nan` and it gets the default dates. Fix these before downloading.
  - the same match value appears more than once in the descriptive metadata. Only the first of those rows is used.
  - the two files have a different number of rows.
- The CSV download opens correctly in Excel, including Hebrew and other non-English characters.
- Nothing you upload is saved. Closing or reloading the page clears everything.

## Troubleshooting

| Problem | What to do |
|---|---|
| "Column 'FILE-URN' not found" | The URNs file is not a DRS export, or its column names were changed. Upload the original export, saved as Excel. |
| The URNs `.txt` file cannot be selected | The app takes Excel only. Open the `.txt` file in Excel and save it as `.xlsx`. |
| "Key mismatch detected" | The lists show which items are in one file but not the other. Check for typos or extra spaces in the match values, or add the missing rows. |
| "Duplicate Match Field values" | Two rows of descriptive metadata have the same match value. Give each image its own value. |
| "Template missing expected column(s)" | The uploaded template is not the standard SharedShelf template. Remove it to use the default. |
| A crediting source is missing from the list | Upload an updated crediting table under **Optional Uploads**, or choose **OTHER** and type the note. |
| No image in the preview | Click **Open in browser** and log in with your HarvardKey, then return to the app. |

---

## For maintainers

- **Versions:** each script is a separate Streamlit app.

  | Script | Version | Link | Status |
  |---|---|---|---|
  | `jdmp_v2.py` | Reduced (keeps only the columns it fills) | [jdmpnew.streamlit.app](https://jdmpnew.streamlit.app/) | **Official.** This is the link to give library staff. |
  | `jdmp_v1.py` | Full (keeps all template columns) | [jdmpold.streamlit.app](https://jdmpold.streamlit.app/) | Older; not all formatting and other updates carried over, and rows are still paired by position |
  | `jdmp_v3.py` | Reduced, plus `.txt` URNs upload | [jdmptxt.streamlit.app](https://jdmptxt.streamlit.app/) | Trial: same as v2, but also accepts the DRS `.txt` export directly |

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
