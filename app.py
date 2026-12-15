import os
import re
import math
import zipfile
from collections import Counter
import streamlit as st
import pandas as pd
from docx import Document
from docx.shared import Cm, Pt, RGBColor
from docx.enum.table import (
    WD_TABLE_ALIGNMENT,
    WD_CELL_VERTICAL_ALIGNMENT,
    WD_ROW_HEIGHT_RULE
)
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from num2words import num2words
from datetime import datetime, date
from io import BytesIO


# ==================================================
# PAGE CONFIG & LOGIN AUTHENTICATION
# ==================================================

st.set_page_config(
    page_title="Excel to Word Label Maker",
    page_icon="📄",
    layout="wide"
)

LOGIN_USERNAME = "sruthy"
LOGIN_PASSWORD = "1992"

if "authenticated" not in st.session_state:
    st.session_state.authenticated = False


def show_login_page():
    _, center_col, _ = st.columns([1, 1.5, 1])
    with center_col:
        st.title("🔐 Login")
        st.write("Excel to Word Label Maker")

        with st.form("login_form"):
            username = st.text_input("Username")
            password = st.text_input("Password", type="password")
            submit = st.form_submit_button(
                "Login",
                type="primary",
                use_container_width=True
            )

            if submit:
                if (
                    username.strip() == LOGIN_USERNAME
                    and password == LOGIN_PASSWORD
                ):
                    st.session_state.authenticated = True
                    st.rerun()
                else:
                    st.error("Invalid username or password.")


if not st.session_state.authenticated:
    show_login_page()
    st.stop()


# ==================================================
# APPLICATION HEADER & SETTINGS
# ==================================================

header_col1, header_col2 = st.columns([6, 1])
with header_col1:
    st.title("Excel to Word Label Maker")
    st.write("Upload Excel, manually select worksheets and generate labels.")
with header_col2:
    st.write("")
    if st.button("Logout", use_container_width=True):
        st.session_state.authenticated = False
        st.rerun()

COD_RATE = 100
MAX_COUNT_PER_LABEL = 5

# A4 page settings (4 x 6.8 cm = 27.2 cm fits cleanly inside 28.4 cm body height -> no blank trailing page)
PAGE_WIDTH = 21
PAGE_HEIGHT = 29.7

TOP_MARGIN = 0.5
LEFT_MARGIN = 0.5
RIGHT_MARGIN = 0.5
BOTTOM_MARGIN = 0.8
FOOTER_DISTANCE = 0.3

# Label settings (4 rows x 2 cols = 8 labels per A4 page)
LABEL_WIDTH = 10
LABEL_HEIGHT = 6.8

LABELS_ACROSS = 2
LABELS_DOWN = 4
LABELS_PER_PAGE = 8

FONT_NAME = "Calibri"
FONT_SIZE = 14
SLNO_FONT_SIZE = 10
FOOTER_FONT_SIZE = 8


# ==================================================
# HELPER FUNCTIONS
# ==================================================

def clean_value(value):

    if value is None:
        return ""

    try:
        if pd.isna(value):
            return ""
    except (TypeError, ValueError):
        pass

    if isinstance(value, (pd.Timestamp, datetime, date)):
        return value.strftime("%d/%m/%Y")

    if isinstance(value, float) and value.is_integer():
        return str(int(value))

    return str(value).strip()


def clean_house_no(value):
    """Keeps HOUSE NO as house number even if Excel auto-converted '1-4' to a date."""

    if value is None:
        return ""

    try:
        if pd.isna(value):
            return ""
    except (TypeError, ValueError):
        pass

    if isinstance(value, (pd.Timestamp, datetime, date)):
        return f"{value.day}-{value.month}"

    if isinstance(value, float) and value.is_integer():
        return str(int(value))

    return str(value).strip()


def normalize_mobile(value):
    """Normalizes a mobile number string for duplicate comparison."""
    text = clean_value(value)
    if not text:
        return ""
    return re.sub(r"[\s\-\.]", "", text)


def mark_duplicate_mobiles(records, mapping):
    """
    Checks MOBILE 1 and MOBILE 2 across all rows in a worksheet.
    If a number appears more than once anywhere in MOBILE 1 or MOBILE 2
    (including same number in MOBILE 1 and MOBILE 2 of the same row),
    marks '_is_duplicate_mobile' as True on every matching row.
    """
    mobile1_col = mapping["mobile1"]
    mobile2_col = mapping["mobile2"]

    counts = Counter()
    row_numbers = []

    for record in records:
        nums = []
        m1 = normalize_mobile(get_column_value(record, mobile1_col))
        m2 = normalize_mobile(get_column_value(record, mobile2_col))

        if m1:
            nums.append(m1)
            counts[m1] += 1
        if m2:
            nums.append(m2)
            counts[m2] += 1

        row_numbers.append(nums)

    duplicate_row_count = 0
    for record, nums in zip(records, row_numbers):
        is_dup = any(counts[n] > 1 for n in nums)
        record["_is_duplicate_mobile"] = is_dup
        if is_dup:
            duplicate_row_count += 1

    return duplicate_row_count


def parse_sheet_date(sheet_name):
    """
    Parses various tab date formats such as:
    26112026, 261126, 26.11.26, 26.11.2026, 26/11/26, 26-11-26, 26-11-2026
    Returns (footer_date_str, folder_date_str).
    Example: ('26-11-2026', '26_11_26')
    """
    text = str(sheet_name).strip()

    date_formats = (
        "%d%m%Y",
        "%d%m%y",
        "%d-%m-%Y",
        "%d-%m-%y",
        "%d/%m/%Y",
        "%d/%m/%y",
        "%d.%m.%Y",
        "%d.%m.%y",
        "%d_%m_%Y",
        "%d_%m_%y",
        "%d %m %Y",
        "%d %m %y",
        "%Y-%m-%d",
        "%Y/%m/%d",
        "%Y.%m.%d",
    )

    for fmt in date_formats:
        try:
            dt = datetime.strptime(text, fmt)
            return dt.strftime("%d-%m-%Y"), dt.strftime("%d_%m_%y")
        except ValueError:
            continue

    # Fallback if tab name is not a date
    safe_folder = re.sub(r"[^A-Za-z0-9_-]+", "_", text).strip("_") or "Sheet"
    return text, safe_folder


def get_amount_words(amount):

    try:
        return num2words(
            int(amount),
            lang="en_IN"
        ).upper()
    except Exception:
        return num2words(
            int(amount),
            lang="en"
        ).upper()


def get_number(value):

    try:
        if pd.isna(value) or str(value).strip() == "":
            return 0

        return float(
            str(value).replace(",", "").strip()
        )

    except (ValueError, TypeError):
        return 0


def split_total_count(total_count, max_per_label=MAX_COUNT_PER_LABEL):
    """
    Splits count evenly so each label has at most max_per_label (5).
    Examples:
      1..5 -> [1]..[5]
      6    -> [3, 3]
      7    -> [4, 3]
      8    -> [4, 4]
      10   -> [5, 5]
      12   -> [4, 4, 4]
      20   -> [5, 5, 5, 5]
    """
    count = int(round(total_count))

    if count <= max_per_label:
        return [count]

    num_labels = math.ceil(count / max_per_label)
    base = count // num_labels
    remainder = count % num_labels

    return [base + (1 if i < remainder else 0) for i in range(num_labels)]


def expand_records(records, mapping):
    """Splits records with TOTAL COUNT > 5 into multiple labels keeping the same SL NO."""
    expanded = []
    total_col = mapping["total"]

    for record in records:
        total_val = get_column_value(record, total_col)
        total_count = get_number(total_val)
        parts = split_total_count(total_count)

        for part in parts:
            new_record = record.copy()
            new_record["_split_count"] = part
            expanded.append(new_record)

    return expanded


def get_column_value(record, column):

    if column is None or column == "(None)":
        return ""

    return clean_value(record.get(column, ""))


def find_default(columns, keywords):

    # First try exact matching
    for keyword in keywords:
        for col in columns:
            if str(col).strip().upper() == keyword:
                return col

    # Then try partial matching
    for keyword in keywords:
        for col in columns:
            if keyword in str(col).strip().upper():
                return col

    return columns[0] if columns else None


def set_cell_margins(cell):

    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()

    tcMar = tcPr.first_child_found_in("w:tcMar")

    if tcMar is None:
        tcMar = OxmlElement("w:tcMar")
        tcPr.append(tcMar)

    # Top margin set to 180 dxa (~3.2 mm) for clean gap below cut line
    margins = {
        "top": 180,
        "start": 220,
        "bottom": 80,
        "end": 220
    }

    for margin_name, value in margins.items():

        node = tcMar.find(qn("w:" + margin_name))

        if node is None:
            node = OxmlElement("w:" + margin_name)
            tcMar.append(node)

        node.set(qn("w:w"), str(value))
        node.set(qn("w:type"), "dxa")


def set_table_borders(table, border_style="inside_dotted"):

    tbl = table._tbl
    tblPr = tbl.tblPr

    existing = tblPr.find(qn("w:tblBorders"))
    if existing is not None:
        tblPr.remove(existing)

    borders = OxmlElement("w:tblBorders")

    # Determine line type and edges
    line_type = "dotted" if "dotted" in border_style else "dashed"
    inside_only = "inside" in border_style

    for edge in (
        "top", "left", "bottom", "right",
        "insideH", "insideV"
    ):
        element = OxmlElement("w:" + edge)

        if border_style == "none":
            element.set(qn("w:val"), "nil")
        elif inside_only and edge not in ("insideH", "insideV"):
            element.set(qn("w:val"), "nil")
        else:
            element.set(qn("w:val"), line_type)
            element.set(qn("w:sz"), "6")        # 0.75 pt
            element.set(qn("w:space"), "0")
            element.set(qn("w:color"), "666666")

        borders.append(element)

    tblPr.append(borders)


def set_no_row_split(row):

    trPr = row._tr.get_or_add_trPr()

    cant_split = OxmlElement("w:cantSplit")
    trPr.append(cant_split)


def format_run(run, size=14, color="000000", underline=False):

    run.font.name = FONT_NAME
    run.font.size = Pt(size)
    run.font.color.rgb = RGBColor.from_string(color)
    run.underline = underline

    rPr = run._element.get_or_add_rPr()

    rFonts = rPr.rFonts

    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)

    rFonts.set(qn("w:ascii"), FONT_NAME)
    rFonts.set(qn("w:hAnsi"), FONT_NAME)
    rFonts.set(qn("w:eastAsia"), FONT_NAME)


def add_page_number_field(paragraph, size=FOOTER_FONT_SIZE, color="000000"):
    """Adds a dynamic Word PAGE field to the given paragraph."""

    run_begin = paragraph.add_run()
    format_run(run_begin, size=size, color=color)
    fld_begin = OxmlElement("w:fldChar")
    fld_begin.set(qn("w:fldCharType"), "begin")
    run_begin._r.append(fld_begin)

    run_instr = paragraph.add_run()
    format_run(run_instr, size=size, color=color)
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = " PAGE "
    run_instr._r.append(instr)

    run_sep = paragraph.add_run()
    format_run(run_sep, size=size, color=color)
    fld_sep = OxmlElement("w:fldChar")
    fld_sep.set(qn("w:fldCharType"), "separate")
    run_sep._r.append(fld_sep)

    run_end = paragraph.add_run()
    format_run(run_end, size=size, color=color)
    fld_end = OxmlElement("w:fldChar")
    fld_end.set(qn("w:fldCharType"), "end")
    run_end._r.append(fld_end)


def add_document_footer(section, base_filename, sheet_date_text=None):
    """Adds an 8pt footer to all pages (keeps normal case, NOT forced uppercase)."""

    footer = section.footer
    footer.is_linked_to_previous = False

    paragraph = footer.paragraphs[0]
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER

    pf = paragraph.paragraph_format
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    pf.line_spacing = 1.0

    if sheet_date_text:
        prefix_text = f"{base_filename} | {sheet_date_text} | Page "
    else:
        prefix_text = f"{base_filename} | Page "

    run_prefix = paragraph.add_run(prefix_text)
    format_run(run_prefix, size=FOOTER_FONT_SIZE, color="000000")

    add_page_number_field(paragraph, size=FOOTER_FONT_SIZE, color="000000")


def add_label_paragraph(
    cell,
    text="",
    size=14,
    color="000000",
    align=WD_ALIGN_PARAGRAPH.LEFT,
    underline=False
):
    """Adds a label line in UPPERCASE (all label content is capitalized)."""

    if len(cell.paragraphs) == 1 and not cell.paragraphs[0].text:
        paragraph = cell.paragraphs[0]
    else:
        paragraph = cell.add_paragraph()

    paragraph.alignment = align

    pf = paragraph.paragraph_format
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    pf.line_spacing = 1.0
    pf.keep_together = True

    run = paragraph.add_run(str(text).upper())
    format_run(run, size, color, underline=underline)

    return paragraph


# ==================================================
# BUILD LABEL CONTENT
# ==================================================

def fill_label(cell, record, mapping):

    name = get_column_value(record, mapping["name"])

    # Special handling for HOUSE NO so dates like '1-4' stay as house numbers
    house_col = mapping["house"]
    house = (
        "" if (house_col is None or house_col == "(None)")
        else clean_house_no(record.get(house_col, ""))
    )

    address1 = get_column_value(record, mapping["address1"])
    address2 = get_column_value(record, mapping["address2"])
    post = get_column_value(record, mapping["post"])
    district = get_column_value(record, mapping["district"])
    pin = get_column_value(record, mapping["pin"])
    mobile1 = get_column_value(record, mapping["mobile1"])
    mobile2 = get_column_value(record, mapping["mobile2"])
    serial = get_column_value(record, mapping["serial"])
    is_dup_mobile = bool(record.get("_is_duplicate_mobile", False))

    if "_split_count" in record:
        total_count = record["_split_count"]
    else:
        total = get_column_value(record, mapping["total"])
        total_count = get_number(total)

    cod_amount = round(total_count * COD_RATE)

    cod_text = (
        f"COD FOR RS {cod_amount}/- "
        f"({get_amount_words(cod_amount)} ONLY)"
    )

    # Address combinations
    line1 = ", ".join(
        x for x in [house, address1] if x
    )

    line3 = " ".join(
        x for x in [
            district,
            f"PIN:{pin}" if pin else ""
        ] if x
    )

    mobile = ",".join(
        x for x in [mobile1, mobile2] if x
    )

    # Remove original cell content
    cell.text = ""

    cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.TOP
    set_cell_margins(cell)

    # Center aligned & Underlined headers
    add_label_paragraph(
        cell,
        "SPCOD ADV:1225481053",
        align=WD_ALIGN_PARAGRAPH.CENTER,
        underline=True
    )

    add_label_paragraph(
        cell,
        cod_text,
        align=WD_ALIGN_PARAGRAPH.CENTER,
        underline=True
    )

    add_label_paragraph(cell, "TO")

    add_label_paragraph(cell, name)

    if line1:
        add_label_paragraph(cell, line1)

    # ADDRESS 2 and POST OFFICE on separate lines
    if address2:
        add_label_paragraph(cell, address2)

    if post:
        add_label_paragraph(cell, post)

    if line3:
        add_label_paragraph(cell, line3)

    # Always show MOB line ('MOB: -' if no mobile number)
    if mobile:
        add_label_paragraph(cell, f"MOB:{mobile}")
    else:
        add_label_paragraph(cell, "MOB: -")

    # SL NO in RED, 10 pt (append ' - D' if duplicate mobile number)
    if serial:
        serial_text = f"{serial} - D" if is_dup_mobile else serial
        add_label_paragraph(
            cell,
            serial_text,
            size=SLNO_FONT_SIZE,
            color="FF0000"
        )
    elif is_dup_mobile:
        add_label_paragraph(
            cell,
            "D",
            size=SLNO_FONT_SIZE,
            color="FF0000"
        )


# ==================================================
# CREATE ONE PAGE OF 8 LABELS
# ==================================================

def create_label_page(doc, page_records, mapping, border_style="inside_dotted"):

    table = doc.add_table(
        rows=LABELS_DOWN,
        cols=LABELS_ACROSS
    )

    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False

    # Fixed table layout
    tblPr = table._tbl.tblPr

    layout = OxmlElement("w:tblLayout")
    layout.set(qn("w:type"), "fixed")
    tblPr.append(layout)

    # Set total table width
    tblW = tblPr.find(qn("w:tblW"))

    if tblW is not None:
        tblW.set(qn("w:w"), str(round(LABEL_WIDTH * LABELS_ACROSS * 566.93)))
        tblW.set(qn("w:type"), "dxa")

    # Column widths
    for column in table.columns:
        column.width = Cm(LABEL_WIDTH)

    set_table_borders(table, border_style)

    index = 0

    for row in table.rows:

        row.height = Cm(LABEL_HEIGHT)
        row.height_rule = WD_ROW_HEIGHT_RULE.EXACTLY

        set_no_row_split(row)

        for cell in row.cells:

            cell.width = Cm(LABEL_WIDTH)

            if index < len(page_records):
                fill_label(
                    cell,
                    page_records[index],
                    mapping
                )

            else:
                cell.text = ""
                cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.TOP
                set_cell_margins(cell)

            index += 1


# ==================================================
# GENERATE WORD DOCUMENT
# ==================================================

def generate_word(
    records,
    mapping,
    border_style="inside_dotted",
    base_filename="Labels",
    sheet_date_text=None
):

    doc = Document()

    section = doc.sections[0]

    section.page_width = Cm(PAGE_WIDTH)
    section.page_height = Cm(PAGE_HEIGHT)

    section.top_margin = Cm(TOP_MARGIN)
    section.left_margin = Cm(LEFT_MARGIN)
    section.right_margin = Cm(RIGHT_MARGIN)
    section.bottom_margin = Cm(BOTTOM_MARGIN)

    section.header_distance = Cm(0)
    section.footer_distance = Cm(FOOTER_DISTANCE)

    # Add 8pt footer to all pages
    add_document_footer(section, base_filename, sheet_date_text)

    # Default font
    normal = doc.styles["Normal"]
    normal.font.name = FONT_NAME
    normal.font.size = Pt(FONT_SIZE)
    normal.font.color.rgb = RGBColor(0, 0, 0)

    normal.paragraph_format.space_before = Pt(0)
    normal.paragraph_format.space_after = Pt(0)

    # Split records into pages of 8
    total_records = len(records)

    for start in range(0, total_records, LABELS_PER_PAGE):

        page_records = records[
            start:start + LABELS_PER_PAGE
        ]

        create_label_page(
            doc,
            page_records,
            mapping,
            border_style
        )

        # Add compact 1pt page break between label pages
        if start + LABELS_PER_PAGE < total_records:
            p_break = doc.add_paragraph()
            p_break.paragraph_format.space_before = Pt(0)
            p_break.paragraph_format.space_after = Pt(0)
            p_break.paragraph_format.line_spacing = Pt(1)
            run_break = p_break.add_run()
            run_break.font.size = Pt(1)
            run_break.add_break(WD_BREAK.PAGE)

    # Always add a tiny 1pt trailing paragraph so Word does not insert a 14pt blank-page paragraph
    p_end = doc.add_paragraph()
    p_end.paragraph_format.space_before = Pt(0)
    p_end.paragraph_format.space_after = Pt(0)
    p_end.paragraph_format.line_spacing = Pt(1)
    r_end = p_end.add_run()
    r_end.font.size = Pt(1)

    output = BytesIO()
    doc.save(output)
    output.seek(0)

    return output


# ==================================================
# USER INTERFACE
# ==================================================

excel_file = st.file_uploader(
    "Upload Excel file (.xlsx)",
    type=["xlsx"]
)

if excel_file:

    try:

        excel_bytes = excel_file.getvalue()
        base_filename = os.path.splitext(excel_file.name)[0]

        workbook = pd.ExcelFile(
            BytesIO(excel_bytes)
        )

        valid_sheets = {}

        for sheet in workbook.sheet_names:

            df = pd.read_excel(
                BytesIO(excel_bytes),
                sheet_name=sheet,
                dtype=object
            )

            df = df.dropna(how="all")

            if not df.empty:
                df.columns = [str(c).strip() for c in df.columns]
                valid_sheets[sheet] = df

        if not valid_sheets:
            st.error("No data found in Excel worksheets.")
            st.stop()

        st.subheader("Select worksheets")

        # Manual selection (default is empty)
        selected_sheets = st.multiselect(
            "Choose worksheets manually",
            options=list(valid_sheets.keys()),
            default=[]
        )

        if not selected_sheets:
            st.info("Please select one or more worksheets to continue.")
            st.stop()

        combined_preview = pd.concat(
            [valid_sheets[s] for s in selected_sheets],
            ignore_index=True
        )

        st.success(
            f"{len(selected_sheets)} worksheet(s) selected"
        )

        st.write(
            f"Total Excel rows across selected worksheets: {len(combined_preview)}"
        )

        st.dataframe(
            combined_preview,
            use_container_width=True
        )

        # ==========================================
        # COLUMN MAPPING
        # ==========================================

        st.subheader("Excel column mapping")

        columns = list(combined_preview.columns)

        optional_columns = ["(None)"] + columns

        def select_column(label, key, keywords, optional=False):

            options = optional_columns if optional else columns

            default = find_default(columns, keywords)

            if optional:
                options_index = (
                    options.index(default)
                    if default in options else 0
                )
            else:
                options_index = (
                    columns.index(default)
                    if default in columns else 0
                )

            return st.selectbox(
                label,
                options,
                index=options_index,
                key=key
            )

        col1, col2, col3 = st.columns(3)

        with col1:

            name_col = select_column(
                "NAME",
                "name",
                ["NAME"]
            )

            house_col = select_column(
                "HOUSE NO",
                "house",
                ["HOUSE NO", "HOUSE"],
                True
            )

            address1_col = select_column(
                "ADDRESS 1",
                "address1",
                ["ADDRESS 1"],
                True
            )

            address2_col = select_column(
                "ADDRESS 2",
                "address2",
                ["ADDRESS 2"],
                True
            )

        with col2:

            post_col = select_column(
                "POST OFFICE",
                "post",
                ["POST OFFICE", "POST"],
                True
            )

            district_col = select_column(
                "DISTRICT",
                "district",
                ["DISTRICT"],
                True
            )

            pin_col = select_column(
                "PIN",
                "pin",
                ["PIN"],
                True
            )

        with col3:

            mobile1_col = select_column(
                "MOBILE 1",
                "mobile1",
                ["MOBILE 1"],
                True
            )

            mobile2_col = select_column(
                "MOBILE 2",
                "mobile2",
                ["MOBILE 2"],
                True
            )

            serial_col = select_column(
                "SL NO",
                "serial",
                ["SL NO", "SLNO"],
                True
            )

            total_col = select_column(
                "TOTAL COUNT",
                "total",
                ["TOTAL COUNT", "TOTAL"]
            )

        mapping = {
            "name": name_col,
            "house": house_col,
            "address1": address1_col,
            "address2": address2_col,
            "post": post_col,
            "district": district_col,
            "pin": pin_col,
            "mobile1": mobile1_col,
            "mobile2": mobile2_col,
            "serial": serial_col,
            "total": total_col
        }

        # Prepare per-sheet records & summary
        sheet_jobs = []
        summary_rows = []
        total_raw_count = 0
        total_label_count = 0
        total_page_count = 0

        for sheet in selected_sheets:
            df_sheet = valid_sheets[sheet].copy()

            if name_col in df_sheet.columns:
                df_sheet = df_sheet[
                    df_sheet[name_col].apply(lambda x: clean_value(x) != "")
                ].copy()
            else:
                df_sheet = df_sheet.iloc[0:0]

            raw_records = df_sheet.to_dict("records")

            # Mark duplicate mobile numbers within this tab BEFORE splitting counts
            dup_mobile_rows = mark_duplicate_mobiles(raw_records, mapping)

            label_records = expand_records(raw_records, mapping)

            footer_date, folder_date = parse_sheet_date(sheet)
            docx_filename = f"{base_filename}_{folder_date}.docx"
            pages = (
                (len(label_records) + LABELS_PER_PAGE - 1) // LABELS_PER_PAGE
                if label_records else 0
            )

            sheet_jobs.append({
                "sheet": sheet,
                "footer_date": footer_date,
                "folder_date": folder_date,
                "docx_filename": docx_filename,
                "raw_records": raw_records,
                "label_records": label_records,
                "pages": pages,
            })

            summary_rows.append({
                "Worksheet": sheet,
                "Footer Date": footer_date,
                "Folder": folder_date,
                "Word File": docx_filename,
                "Excel Records": len(raw_records),
                "Duplicate Mobiles": dup_mobile_rows,
                "Total Labels": len(label_records),
                "Pages": pages,
            })

            total_raw_count += len(raw_records)
            total_label_count += len(label_records)
            total_page_count += pages

        st.divider()

        st.subheader("Label border style")

        border_options = {
            "Dotted - Inside Cut Lines Only": "inside_dotted",
            "Dotted - All Borders": "all_dotted",
            "Dashed - Inside Cut Lines Only": "inside_dashed",
            "Dashed - All Borders": "all_dashed",
            "No Borders": "none"
        }

        selected_border_label = st.radio(
            "Choose cutting border style",
            options=list(border_options.keys()),
            horizontal=True
        )
        border_style = border_options[selected_border_label]

        st.divider()

        st.subheader("Output summary")

        a, b, c, d = st.columns(4)

        a.metric("Selected tabs", len(sheet_jobs))
        b.metric("Excel records", total_raw_count)
        c.metric("Total labels", total_label_count)
        d.metric("Total pages", total_page_count)

        st.dataframe(
            pd.DataFrame(summary_rows),
            use_container_width=True,
            hide_index=True
        )

        st.info(
            "COD Amount = TOTAL COUNT × ₹100 | "
            "Counts above 5 are split evenly across multiple labels (max 5 per label) with the same SL NO. "
            "Duplicate mobile numbers within a tab are marked with ' - D' on SL NO."
        )

        # ==========================================
        # GENERATE
        # ==========================================

        valid_jobs = [job for job in sheet_jobs if job["label_records"]]

        button_label = (
            f"Generate Word Document ({valid_jobs[0]['docx_filename']})"
            if len(valid_jobs) == 1
            else f"Generate ZIP ({base_filename}.zip with {len(valid_jobs)} folders)"
        ) if valid_jobs else "Generate Word Document"

        if st.button(
            button_label,
            type="primary",
            use_container_width=True
        ):

            if not valid_jobs:
                st.error("No valid records found in the selected worksheets.")

            elif len(valid_jobs) == 1:

                job = valid_jobs[0]

                with st.spinner(f"Creating {job['docx_filename']}..."):
                    word_output = generate_word(
                        job["label_records"],
                        mapping,
                        border_style,
                        base_filename=base_filename,
                        sheet_date_text=job["footer_date"]
                    )

                st.success(
                    f"Word document '{job['docx_filename']}' created successfully!"
                )

                st.download_button(
                    f"Download {job['docx_filename']}",
                    data=word_output.getvalue(),
                    file_name=job["docx_filename"],
                    mime=(
                        "application/vnd.openxmlformats-officedocument."
                        "wordprocessingml.document"
                    ),
                    use_container_width=True
                )

            else:

                zip_filename = f"{base_filename}.zip"

                with st.spinner(f"Creating {len(valid_jobs)} Word documents inside {zip_filename}..."):
                    zip_buffer = BytesIO()
                    used_paths = set()

                    with zipfile.ZipFile(zip_buffer, "w", zipfile.ZIP_DEFLATED) as zf:
                        for job in valid_jobs:
                            word_output = generate_word(
                                job["label_records"],
                                mapping,
                                border_style,
                                base_filename=base_filename,
                                sheet_date_text=job["footer_date"]
                            )

                            arc_path = f"{job['folder_date']}/{job['docx_filename']}"

                            # Prevent duplicate path collision if two tabs parse to same date
                            counter = 2
                            while arc_path in used_paths:
                                stem, ext = os.path.splitext(job["docx_filename"])
                                arc_path = f"{job['folder_date']}/{stem}_{counter}{ext}"
                                counter += 1

                            used_paths.add(arc_path)
                            zf.writestr(arc_path, word_output.getvalue())

                    zip_buffer.seek(0)

                st.success(
                    f"ZIP file '{zip_filename}' with {len(valid_jobs)} separate folders created successfully!"
                )

                st.download_button(
                    f"Download {zip_filename}",
                    data=zip_buffer.getvalue(),
                    file_name=zip_filename,
                    mime="application/zip",
                    use_container_width=True
                )

    except Exception as error:

        st.error(f"Error: {error}")

        st.write(
            "Please check the Excel file and column mapping."
        )
