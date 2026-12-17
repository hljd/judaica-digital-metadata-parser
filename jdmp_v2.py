import streamlit as st
import pandas as pd
import io
import re
import datetime
import hashlib
from pathlib import Path
from openpyxl.styles import Border, Side, Alignment

from file_import import (
    ENCODINGS, OBJECT_OSN_COL, as_text, SEPARATORS, TEXT_EXTENSIONS, UPLOAD_TYPES, ImportErrorMessage,
    first_present, guess_header_row, guess_sheet, prepare_drs_export, preview_rows, read_sheets, to_table,
)

st.set_page_config(page_title="JDMP Reduced", layout="centered")

st.title("Judaica Digital Metadata Parser (Reduced Version)")
st.header("Exporting SharedShelf templates with selected columns only")

# column names that mark the header row (lowercase), used to pick the default worksheet and header row
URNS_HINTS = {"file-urn", "delivery urn", "owner supplied name", "obj-osn", "file-osn"}
DESC_HINTS = {"filename", "title"}


def pick_table(uploaded, prefix, hints):
    """Worksheet, header row, and preview for an uploaded file (as in Library Catalog ISBN Search).
    Returns the chosen table, or None if the file cannot be read."""
    contents = uploaded.getvalue()
    file_hash = hashlib.sha256(contents).hexdigest()[:16]
    encoding, delimiter = "Auto", "Auto"
    if Path(uploaded.name).suffix.lower() in TEXT_EXTENSIONS:
        with st.expander("Text file options (change these if the preview looks wrong)"):
            encoding = ENCODINGS[st.selectbox("Text encoding", list(ENCODINGS), key=f"{prefix}:enc:{file_hash}")]
            delimiter = SEPARATORS[st.selectbox("Column separator", list(SEPARATORS), key=f"{prefix}:sep:{file_hash}")]
    try:
        sheets, warnings = read_sheets(uploaded.name, contents, encoding, delimiter)
    except ImportErrorMessage as e:
        st.error(str(e))
        return None
    for warning in warnings:
        st.warning(warning)

    sheet_names = list(sheets)
    sheet_name = st.selectbox("Worksheet", sheet_names, index=guess_sheet(sheets, hints),
                              key=f"{prefix}:sheet:{file_hash}")
    grid = sheets[sheet_name]
    if grid.empty:
        st.error("This worksheet is empty. Choose another worksheet.")
        return None
    header_choices = list(range(1, min(5, len(grid)) + 1))
    header_row = st.selectbox("Header row (column names)", header_choices,
                              index=guess_header_row(grid, hints) - 1,
                              key=f"{prefix}:header:{file_hash}:{sheet_name}",
                              help="Rows above it are ignored; rows below it are read as data.")
    with st.expander("Preview the first rows"):
        st.dataframe(preview_rows(grid), hide_index=True)
        if grid.shape[1] > 12:
            st.caption("The preview shows columns A–L. All columns are available below.")
    table = to_table(grid, header_row)
    if table.empty:
        st.error("No data found below the header row. Check the worksheet and header row.")
        return None
    return table


# --- upload files ---
urns_file = st.file_uploader("**Upload URNs file from DRS** (Excel, CSV, or TXT)", type=UPLOAD_TYPES)
desc_file = st.file_uploader("**Upload Descriptive Metadata** (Excel, CSV, or TXT)", type=UPLOAD_TYPES)

# every template column the app fills in; the template must have all of them
TEMPLATE_COLUMNS = [
    "SSID", "File Count", "Repository[34349]", "Image Repository[34365]",
    "Send To Harvard[34382]", "In House Use Only[34383]", "Export Only In Group[34411]",
    "Filename",
    "Repository Classification Number[34364]", "Image Classification Number[34369]", "Repository Number[2560412]",
    "Title[34338]",
    "Date Description[34341]", "ARTstor Earliest Date[34342]", "ARTstor Latest Date[34343]",
    "Earliest Date[2560433]", "Latest Date[2560435]",
    "Materials/Techniques[34345]", "Work Type[34348]", "Materials Techniques Note[2560408]",
    "Description[34357]",
    "Creator[34336]", "Subject[34358]",
    "Culture[34337]",
    "Artstor Country[34356]",
    "Rights[34363]", "Rights/Access Information[2560402]",
    "Notes[2560400]",
]

# problems with the template or crediting table are shown outside the (collapsed) expander
setup_errors = []

with st.expander("**📤 Optional Uploads (click to expand)**"):
    template_file = st.file_uploader("Upload SharedShelf Template Excel (optional - if none uploaded, will use default SharedShelf template)", type=["xlsx"])

# --- template file handling ---
    # cached function: loads template (or any Excel) file once, then reuses result
    @st.cache_data
    def load_template(path: str):
        return pd.read_excel(path)

    if template_file: # if user uploads a new template
        try:
            template_df = pd.read_excel(template_file)
            st.caption(f"Custom template loaded: {template_df.shape[1]} columns.")
        except Exception as e:
            setup_errors.append(f"Could not read the uploaded template: {e}")
            template_df = None
    else: # fallback to default stored template
        try:
            template_df = load_template("SharedShelf Template.xlsx")
            st.caption(f"Using the default SharedShelf template ({template_df.shape[1]} columns).")
        except Exception as e:
            setup_errors.append(f"Default template not found or unreadable: {e}")
            template_df = None

    if template_df is not None:
        missing_template_cols = [c for c in TEMPLATE_COLUMNS if c not in template_df.columns]
        if missing_template_cols:
            setup_errors.append("The template is missing these columns, so it cannot be filled in: "
                                + ", ".join(missing_template_cols)
                                + ". Upload the standard SharedShelf template, or remove the uploaded one.")
            template_df = None

# --- crediting file handling ---
    crediting_file = st.file_uploader("Upload Crediting-Notes Translation Table (optional)", type=["xlsx"])

    @st.cache_data
    def load_crediting_table(path):
        # read first two columns only and normalize; blank cells become "" (not "nan")
        df = pd.read_excel(path, dtype=object)
        df = df.iloc[:, :2].copy()
        df.columns = ["source", "notes"]
        df["source"] = as_text(df["source"])
        df["notes"] = as_text(df["notes"])
        df = df[df["source"] != ""].reset_index(drop=True)
        return df

    if crediting_file:  # if user uploads a new table
        try:
            crediting_df = load_crediting_table(crediting_file)
            st.caption(f"Custom crediting table loaded: {len(crediting_df)} sources.")
        except Exception as e:
            setup_errors.append(f"Could not read the uploaded crediting table: {e}")
            crediting_df = None
    else:  # fallback to default table
        try:
            crediting_df = load_crediting_table("Notes-Crediting - Translation Table - Column DB.xlsx")
            st.caption(f"Using the default crediting table ({len(crediting_df)} sources).")
        except Exception as e:
            setup_errors.append(f"Default crediting table not found or unreadable: {e}")
            crediting_df = None

for message in setup_errors:
    st.error(message)

# --- URNs file handling ---
missing_selections = []

urn_col = None
if urns_file:
    st.divider()
    st.subheader("URNs")
    urns_df = pick_table(urns_file, "urns", URNS_HINTS)
    if urns_df is None:
        st.stop()

    # newer DRS exports: keep the file (image) rows and add each image's Object OSN
    urns_df, object_count = prepare_drs_export(urns_df)

    urns_cols = urns_df.columns.tolist()
    urns_cols_with_none = [None] + urns_cols

    def default_index(candidates):
        col = first_present(urns_cols, candidates)
        return urns_cols_with_none.index(col) if col else 0

    # URN column (older exports: FILE-URN; newer exports: Delivery URN)
    urn_col = st.selectbox(
        "**Select URN Column from URNs Spreadsheet**",
        urns_cols_with_none,
        index=default_index(["FILE-URN", "Delivery URN"]),
        help="The image's delivery URN (URN-3:FHCL.JUD:...). Becomes the Filename (drs:URN).",
    )

    # match field & default column (the item ID that also appears in the descriptive metadata)
    urns_key_col = st.selectbox(
        "**Select Match Field from URNs Spreadsheet**",
        urns_cols_with_none,
        index=default_index([OBJECT_OSN_COL, "FILE-OSN"]),
    )

    # classification number (object ID)
    urns_class_col = st.selectbox(
        "**Select Classification Number Column from URNs Spreadsheet**",
        urns_cols_with_none,
        index=default_index([OBJECT_OSN_COL, "OBJ-OSN"]),
        help="The object's ID (OSN). Used for Repository/Image Classification Number and Repository Number.",
    )

    # drop rows with a blank URN (e.g., METS .xml rows in older exports)
    if urn_col is not None:
        urns_df = urns_df.copy()
        urns_df[urn_col] = as_text(urns_df[urn_col])
        urns_df = urns_df[urns_df[urn_col] != ""].reset_index(drop=True)
        if object_count is not None:
            st.success(f"{len(urns_df)} images found (from {object_count} objects)")
        else:
            st.success(f"{len(urns_df)} images found")

    if urn_col is None:
        missing_selections.append("URN Column")
    if urns_key_col is None:
        missing_selections.append("Match Field for URNs Spreadsheet")
    if urns_class_col is None:
        missing_selections.append("Classification Number Column")

# --- URNs image preview utility ---
if urns_file and urn_col is not None and len(urns_df) > 0:
    with st.expander("🖼️ Preview URN Images (click to expand)"):
        urns_df["image_url"] = "https://nrs.harvard.edu/" + urns_df[urn_col] + "?"

        # keep session index valid and in sync
        if "image_index" not in st.session_state:
            st.session_state.image_index = 0
        st.session_state.image_index = max(0, min(st.session_state.image_index, len(urns_df) - 1))

        idx = st.session_state.image_index
        row = urns_df.iloc[idx]

        st.markdown(f"[Open in browser (if no image below, click to log in)]({row['image_url']})")
        st.markdown(f"**Image {idx + 1} of {len(urns_df)}**")
        st.markdown(f"**URN:** {row[urn_col]}")

        # numeric jump box (1-based for users)
        jump_val = st.number_input(
            "Go to image",
            min_value=1,
            max_value=len(urns_df),
            value=idx + 1,
            step=1,
            help="Enter a number to jump directly to that image."
        )
        if (jump_val - 1) != st.session_state.image_index:
            st.session_state.image_index = jump_val - 1
            idx = st.session_state.image_index
            row = urns_df.iloc[idx]

        # side-by-side layout: prev | image | next 
        col_prev, col_img, col_next = st.columns([1, 8, 1])

        with col_prev:
            st.markdown("<br><br><br><br><br><br>", unsafe_allow_html=True)
            if st.button("⬅️") and st.session_state.image_index > 0:
                st.session_state.image_index -= 1

        with col_next:
            st.markdown("<br><br><br><br><br><br>", unsafe_allow_html=True)
            if st.button("➡️") and st.session_state.image_index < len(urns_df) - 1:
                st.session_state.image_index += 1

        # refresh row after any button click
        st.session_state.image_index = max(0, min(st.session_state.image_index, len(urns_df) - 1))
        idx = st.session_state.image_index
        row = urns_df.iloc[idx]

        with col_img:
            try:
                st.image(row["image_url"])
            except Exception as e:
                st.warning(f"**Could not load image for URN {row[urn_col]}: {e}**")

# --- descriptive metadata file handling (relevant selections included) ---
if desc_file:
    st.divider()
    st.subheader("Descriptive Metadata")
    desc_df = pick_table(desc_file, "desc", DESC_HINTS)
    if desc_df is None:
        st.stop()

    desc_cols = desc_df.columns.tolist()
    desc_cols_with_none = [None] + desc_cols

    # match field & default column
    # default: FileName, else the column sharing the most values with the URNs match field
    desc_default_col = first_present(desc_cols, ["FileName"])
    if desc_default_col is None and urns_file and urns_key_col is not None:
        urn_key_values = set(as_text(urns_df[urns_key_col])) - {""}
        overlaps = {c: as_text(desc_df[c]).isin(urn_key_values).sum() for c in desc_cols}
        best = max(overlaps, key=overlaps.get, default=None)
        desc_default_col = best if best is not None and overlaps[best] > 0 else None
    desc_default_idx = desc_cols_with_none.index(desc_default_col) if desc_default_col else 0
    desc_key_col = st.selectbox(
        "**Select Match Field from Desc Metadata Spreadsheet**",
        desc_cols_with_none,
        index=desc_default_idx
    )

    # select types
    metadata_type = st.selectbox("**Select Metadata Type**", [None, "Posters", "Ephemera", "Memorabilia", "Photographs"])
    cataloging_type = st.radio("**Select Cataloging Type**", ["Full Cataloging", "Provisional Records"], index=1, horizontal=True)
    geographic_type = st.selectbox("**Select Geographic Type**", [None, "Israel", "World Judaica"])
    if geographic_type == "World Judaica":
        artstor_country_col = st.selectbox("Select Country Column from Desc Metadata Spreadsheet", desc_cols_with_none)
    else:
        artstor_country_col = ""

    # select columns
    desc_title_col = st.selectbox("**Select Title Column from Desc Metadata Spreadsheet**", desc_cols_with_none)
    desc_start_date_col = st.selectbox("**Select Start Date Column from Desc Metadata Spreadsheet**", desc_cols_with_none)
    desc_end_date_col = st.selectbox("**Select End Date Column from Desc Metadata Spreadsheet**", desc_cols_with_none)

    # select general note
    desc_source_type = st.selectbox("**Select Source for General Note / Shareshelf Description**",
                                    [None, "Descriptive Metadata Column", "NO GENERAL NOTE", "OTHER"])
    if desc_source_type == "Descriptive Metadata Column":
        desc_note_col = st.selectbox("Select the Note Column", [None] + desc_cols)
    elif desc_source_type == "OTHER":
        desc_source_text = st.text_area("Enter Custom General Note")

    # check if user made all required selections
    if metadata_type is None:
        missing_selections.append("Metadata Type")
    if geographic_type is None:
        missing_selections.append("Geographic Type")
    if geographic_type == "World Judaica" and artstor_country_col is None:
        missing_selections.append("Artstor Country Column")
    if desc_key_col is None:
        missing_selections.append("Match Field for Descriptive Metadata")
    if desc_title_col is None:
        missing_selections.append("Title Column")
    if desc_start_date_col is None:
        missing_selections.append("Start Date Column")
    if desc_end_date_col is None:
        missing_selections.append("End Date Column")
    if desc_source_type is None:
        missing_selections.append("Source for General Note")
    elif desc_source_type == "Descriptive Metadata Column" and desc_note_col is None:
        missing_selections.append("Note Column")
    elif desc_source_type == "OTHER" and not desc_source_text.strip():
        missing_selections.append("Custom General Note text")

# --- template-related selections ---
if urns_file and desc_file and template_df is not None:
    # enter creator & subject info
    template_creator = st.text_area("**Enter Creator Information**")
    template_subject = st.text_area("**Enter Subject Information**")

    # select copyright info
    template_rights_type = st.selectbox("**Select Source for Rights**", [None, "STANDARD", "OTHER"])
    if template_rights_type == "STANDARD":
        template_rights_text = "The President and Fellows of Harvard College make no representation that they are the owner of the copyright; any researcher wishing to make use of an image must therefore assume all responsibility for clearing reproduction rights and for any infringement of Title 17 of the United States Code."
    elif template_rights_type == "OTHER":
        template_rights_text = st.text_area("Enter Custom Copyright Information")
    
    # select crediting info
    template_credit_type = None
    template_credit_text = ""

    if crediting_df is not None and not crediting_df.empty:
        crediting_df_source = crediting_df["source"].tolist()

        template_credit_type = st.selectbox(
            "**Select Source for Crediting**",
            [None] + crediting_df_source + ["OTHER"]
        )

        if template_credit_type and template_credit_type != "OTHER":
            credit_df_notes = crediting_df.loc[crediting_df["source"] == template_credit_type, "notes"]
            template_credit_text = next((t for t in credit_df_notes if t), "")
            if not template_credit_text:
                st.warning("This source has no crediting note in the table. Choose another source, "
                           "or choose OTHER and enter the note.")
        elif template_credit_type == "OTHER":
            template_credit_text = st.text_area("Enter Custom Crediting Information")
    else:
        st.error("No crediting table is available. Upload one under Optional Uploads, "
                 "or include the default file in the app repo.")

    # check if user made all required selections
    if template_rights_type is None:
        missing_selections.append("Source for Rights")
    elif not template_rights_text.strip():
        missing_selections.append("Custom Copyright Information text")
    if template_credit_type is None:
        missing_selections.append("Source for Crediting")
    elif not template_credit_text.strip():
        missing_selections.append("Crediting Note text")

# --- validation + matching (by match field) ---
def preview_list(values, limit=20):
    """Up to `limit` IDs for a message, e.g. "JPHP_457_1, JPHP_457_2, ... (25 in all)"."""
    values = sorted({v if v else "(blank)" for v in values})
    shown = ", ".join(values[:limit])
    return shown + (f", ... ({len(values)} in all)" if len(values) > limit else "")


ready_to_fill = False
if urns_file and desc_file:
    if urn_col is not None and urns_key_col is not None and desc_key_col is not None:
        urn_key_series = as_text(urns_df[urns_key_col])
        desc_key_series = as_text(desc_df[desc_key_col])
        urn_keys = set(urn_key_series)
        desc_keys = set(desc_key_series) - {""}

        # row counts can differ: one metadata row may cover several images,
        # and one metadata file may cover several batches
        desc_missing_keys = urn_keys - desc_keys
        urns_missing_keys = desc_keys - urn_keys

        if desc_missing_keys:
            st.warning(f"Key mismatch detected: {len(desc_missing_keys)} item(s) in the URNs file have no "
                       f"descriptive metadata: {preview_list(desc_missing_keys)}. Their images get a blank "
                       "title, note, and country, and the default dates.")
        if urns_missing_keys:
            st.caption(f"{len(urns_missing_keys)} descriptive metadata row(s) are not in this URNs file "
                       "and will be left out (fine if the metadata covers several batches).")

        # join: line up desc metadata with URNs rows by match field (one output row per URN row, in URNs order)
        desc_keyed = desc_df.assign(__jdmp_key=desc_key_series)
        desc_keyed = desc_keyed[desc_keyed["__jdmp_key"] != ""]
        desc_dup_keys = desc_keyed.loc[desc_keyed["__jdmp_key"].duplicated(), "__jdmp_key"].unique().tolist()
        if desc_dup_keys:
            st.warning(f"Duplicate match field values in the descriptive metadata; the first row is used for each: "
                       f"{preview_list(desc_dup_keys)}")
        desc_keyed = desc_keyed.drop_duplicates(subset="__jdmp_key", keep="first")
        desc_df = (
            pd.DataFrame({"__jdmp_key": urn_key_series})
            .merge(desc_keyed, on="__jdmp_key", how="left")
            .drop(columns="__jdmp_key")
            .reset_index(drop=True)
        )
        ready_to_fill = template_df is not None
    else:
        st.info("Choose the URN column and both match fields to fill in the template.")

# --- template population pipeline ---
COLLECTION_REGIONS = {"Israel": "Israel", "World Judaica": "Judaica"}
COLLECTION_TYPES = {"Posters": "Poster", "Ephemera": "Ephemera", "Memorabilia": "Realia", "Photographs": "Photograph"}
WORK_TYPES = {"Posters": "posters", "Ephemera": "ephemera", "Memorabilia": "", "Photographs": "photographs"}
FALLBACK_START_YEAR = 1900
FALLBACK_END_YEAR = datetime.date.today().year
YEAR_IN_TEXT = re.compile(r"(?<!\d)(\d{4})(?!\d)")


def parse_year(text):
    """Return (year or None, exact). Exact means the cell is just a year, like 1934."""
    if text == "":
        return None, True
    if re.fullmatch(r"\d{3,4}", text):
        return int(text), True
    found = YEAR_IN_TEXT.search(text)  # e.g. "1840s?", "ca. 1900", "1995-05-01"
    return (int(found.group(1)), False) if found else (None, False)


template_export = None
if ready_to_fill:
    st.divider()
    st.subheader("Populated SharedShelf Template")

    def ids_at(positions):
        return preview_list(urn_key_series.iloc[positions])

    # initialize blank template aligned to URNs row count
    target_rows = len(urns_df)
    template_out = template_df.head(0).copy()
    template_out = template_out.reindex(range(target_rows)).reset_index(drop=True)

    # category 1: template population - standard fixed values
    template_out.loc[:, "SSID"] = "NEW"
    template_out.loc[:, "File Count"] = 1
    template_out.loc[:, "Repository[34349]"] = "Judaica Division, Widener Library"
    template_out.loc[:, "Image Repository[34365]"] = "Judaica Division, Widener Library"
    template_out.loc[:, "Send To Harvard[34382]"] = True
    template_out.loc[:, "In House Use Only[34383]"] = False
    template_out.loc[:, "Export Only In Group[34411]"] = False

    # category 2: URNs value population - URN + classification number (object ID)
    template_out.loc[:, "Filename"] = ("drs:" + urns_df[urn_col]).values
    if urns_class_col is not None:
        class_numbers = as_text(urns_df[urns_class_col]).str.upper().str.replace("_", "", n=1)
        template_out.loc[:, "Repository Classification Number[34364]"] = class_numbers.values
        template_out.loc[:, "Image Classification Number[34369]"] = class_numbers.values
        template_out.loc[:, "Repository Number[2560412]"] = (class_numbers + " (classification)").where(class_numbers != "", "").values
        if (class_numbers == "").any():
            st.warning(f"No classification number for: {ids_at(list((class_numbers == '').to_numpy().nonzero()[0]))}")

    # category 3-1: descriptive metadata population - start/end dates
    if desc_start_date_col is not None and desc_end_date_col is not None:
        start_texts = as_text(desc_df[desc_start_date_col])
        end_texts = as_text(desc_df[desc_end_date_col])
        template_date_cols = ["Date Description[34341]", "ARTstor Earliest Date[34342]", "ARTstor Latest Date[34343]",
                              "Earliest Date[2560433]", "Latest Date[2560435]"]

        date_values = []
        date_cases = {"later": [], "no_start": [], "none": [], "approx": [], "unreadable": []}
        for i, (start_text, end_text) in enumerate(zip(start_texts, end_texts)):
            start, start_exact = parse_year(start_text)
            end, end_exact = parse_year(end_text)
            if (start_text and start is None) or (end_text and end is None):
                date_cases["unreadable"].append(i)
            elif not (start_exact and end_exact):
                date_cases["approx"].append(i)
            if start is not None and end is not None:  # both present
                if start > end:
                    date_cases["later"].append(i)
                    date_values.append((str(start), start, start, start, start))
                elif start == end:
                    date_values.append((str(start), start, end, start, end))
                else:
                    date_values.append((f"{start}-{end}", start, end, start, end))
            elif start is not None:  # start present, end blank
                date_values.append((str(start), start, start, start, start))
            elif end is not None:  # start blank, end present
                date_cases["no_start"].append(i)
                date_values.append((str(end), end, end, end, end))
            else:  # both blank
                date_cases["none"].append(i)
                date_values.append((f"{FALLBACK_START_YEAR}-{FALLBACK_END_YEAR}", FALLBACK_START_YEAR,
                                    FALLBACK_END_YEAR, FALLBACK_START_YEAR, FALLBACK_END_YEAR))

        date_messages = {
            "unreadable": "No year found in the date, so it was treated as blank",
            "approx": "Year taken from a longer date (such as \"1840s?\" or \"ca. 1900\"); please check",
            "later": "Start date is later than end date; start date used",
            "no_start": "No start date; end date used",
            "none": f"No start or end date; defaulted to {FALLBACK_START_YEAR}–{FALLBACK_END_YEAR}",
        }
        for case, message in date_messages.items():
            if date_cases[case]:
                st.warning(f"{message}: {ids_at(date_cases[case])}")

        date_df = pd.DataFrame(date_values, columns=template_date_cols)
        for col in date_df.columns:
            template_out[col] = date_df[col].values

    # category 3-2: descriptive metadata population - title
    if desc_title_col is not None and metadata_type is not None:
        titles = as_text(desc_df[desc_title_col])
        populated_titles = None
        if cataloging_type == "Full Cataloging":
            populated_titles = titles
        elif geographic_type is not None:  # provisional records need the geographic type for the collection name
            prefix = f"{COLLECTION_REGIONS[geographic_type]} {COLLECTION_TYPES[metadata_type]} Collection - "
            populated_titles = (prefix + titles + " [CATALOGING IN PROCESS.]").where(titles != "", "")
        if populated_titles is not None:
            template_out.loc[:, "Title[34338]"] = populated_titles.values
        blank_titles = (titles == "").to_numpy().nonzero()[0]
        if len(blank_titles):
            st.warning(f"No title, so Title is left blank: {ids_at(list(blank_titles))}")

    # category 3-3: descriptive metadata population - metadata type-related
    if metadata_type is not None:
        if metadata_type in ("Memorabilia", "Photographs"):
            template_out.loc[:, "Creator[34336]"] = ""
        for col in ["Materials/Techniques[34345]", "Work Type[34348]", "Materials Techniques Note[2560408]"]:
            template_out.loc[:, col] = WORK_TYPES[metadata_type]

    # category 3-4: descriptive metadata population - general note
    if desc_source_type == "Descriptive Metadata Column" and desc_note_col:
        template_out.loc[:, "Description[34357]"] = as_text(desc_df[desc_note_col]).values
    elif desc_source_type == "NO GENERAL NOTE":
        template_out.loc[:, "Description[34357]"] = ""
    elif desc_source_type == "OTHER" and desc_source_text.strip():
        template_out.loc[:, "Description[34357]"] = desc_source_text.strip()

    # category 3-5: descriptive metadata population - culture
    if geographic_type == "Israel":
        template_out.loc[:, "Culture[34337]"] = "Israeli"
    elif geographic_type == "World Judaica":
        template_out.loc[:, "Culture[34337]"] = "Jewish"

    # category 3-6: descriptive metadata population - artstor country
    if geographic_type == "Israel":
        template_out.loc[:, "Artstor Country[34356]"] = "Israel"
    elif geographic_type == "World Judaica" and artstor_country_col is not None:
        countries = as_text(desc_df[artstor_country_col])
        template_out.loc[:, "Artstor Country[34356]"] = countries.values
        blank_countries = (countries == "").to_numpy().nonzero()[0]
        if len(blank_countries):
            st.warning(f"No country, so Artstor Country is left blank: {ids_at(list(blank_countries))}")

    # category 1-2: template population - creator + subject
    if template_creator and template_creator.strip():
        template_out.loc[:, "Creator[34336]"] = template_creator.strip()
    if template_subject and template_subject.strip():
        template_out.loc[:, "Subject[34358]"] = template_subject.strip()

    # category 1-3: template population - copyright + crediting info
    if template_rights_type is not None and template_rights_text.strip():
        template_out.loc[:, "Rights[34363]"] = template_rights_text.strip()
        template_out.loc[:, "Rights/Access Information[2560402]"] = template_rights_text.strip()
    if template_credit_type is not None and template_credit_text.strip():
        template_out.loc[:, "Notes[2560400]"] = template_credit_text.strip()

    # save intermediate for future categories
    st.session_state["template_out"] = template_out

# --- template column reduction for export (keep template order) ---
    non_empty_cols = set()
    for col in template_out.columns:
        series = template_out[col]
        cleaned = series.where(series.notna(), "")
        cleaned = cleaned.astype(str).str.strip()
        cleaned = cleaned.replace(["nan", "NaN", "None", "NONE", "NaT", "<NA>"], "")
        has_content = cleaned.ne("").any()

        if has_content:
            non_empty_cols.add(col)

    # final keep set:
    # - any columns with content
    # - every column the app fills in (TEMPLATE_COLUMNS, including Creator/Subject even when blank)
    keep_cols_set = non_empty_cols.union(TEMPLATE_COLUMNS)
    keep_cols = [c for c in template_df.columns if (c in keep_cols_set and c in template_out.columns)]
    template_export = template_out.loc[:, keep_cols].copy()

# --- preview ---
    st.dataframe(template_export.head(10), hide_index=True)
    st.caption(f"Showing the first {min(10, len(template_export))} of {len(template_export)} rows.")

# --- export / download ---
# the buttons stay visible once both files are uploaded, and are greyed out until everything is chosen
if urns_file and desc_file:
    if template_df is None:
        missing_selections.append("a valid SharedShelf template (see the error above)")
    if missing_selections:
        st.warning("Before downloading, choose or enter: " + ", ".join(dict.fromkeys(missing_selections)) + ".")

    can_download = template_export is not None and not missing_selections
    xlsx_bytes, csv_bytes = b"", b""
    if can_download:
        # - Excel -
        xlsx_output = io.BytesIO()
        with pd.ExcelWriter(xlsx_output, engine="openpyxl") as writer:
            template_export.to_excel(writer, index=False, sheet_name="Sheet1")

            # styling: borders + top alignment + wrap
            worksheet = writer.sheets["Sheet1"]
            thin = Side(border_style="thin", color="000000")
            border = Border(top=thin, left=thin, right=thin, bottom=thin)
            align_top = Alignment(vertical="top", horizontal="left", wrap_text=True)

            for row in worksheet.iter_rows(
                min_row=1, max_row=worksheet.max_row, min_col=1, max_col=worksheet.max_column
            ):
                for cell in row:
                    cell.border = border
                    cell.alignment = align_top
        xlsx_bytes = xlsx_output.getvalue()

        # - CSV -
        # use UTF-8 with BOM so Excel on Windows opens it without mojibake
        csv_bytes = template_export.to_csv(index=False).encode("utf-8-sig")

    # file name: JDMP_ + the URNs file's name (the batch)
    batch_name = Path(urns_file.name).stem.strip() or "batch"
    st.download_button(
        label="Download Populated SharedShelf Template (Excel)",
        type="primary",
        data=xlsx_bytes,
        file_name=f"JDMP_{batch_name}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        disabled=not can_download,
    )
    st.download_button(
        label="Download Populated SharedShelf Template (CSV)",
        data=csv_bytes,
        file_name=f"JDMP_{batch_name}.csv",
        mime="text/csv",
        disabled=not can_download,
    )
