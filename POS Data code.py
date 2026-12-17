# ============================================================
# CHANGE LOG (Code Review Fixes, v3)
#
# 先前修正 FIX #1 ~ #8 保留不變。
#
# FIX #9   月份分頁保護：有月份分頁但找不到當月時，
#          不再回傳全部分頁（會把其他月份加總進來），
#          改成只保留「非月份名稱」的分頁。
#          並套用到 T1 / T3A / T3B / T5 / T7。
# FIX #10  T5 SOURCE_SHEET 全部 NaN：temp 先建立 index。
# FIX #11  T17 箱 / 罐 / 條 / 筆：不再在解析時直接丟掉，
#          改為保留資料列並標記 EXCLUDE_REASON，
#          最終報表「品類」= 排除，Excel 另有 Excluded Rows 工作表。
#
# NEW      STEP 5 Data Cleansing：只保留 Whisky / Brandy，
#          Others / 空白 / 0 用品名關鍵字重新判斷。
# NEW      STEP 6 Item Code：上傳 Item Code 對照檔並加到清洗後報表。
#          原本的 Export 改為 STEP 7。
#
# FIX #12  月份分頁判斷誤判：分頁名稱若是檔名（例如
#          2035_32001783_202610_...），業務 ID 2035 會被當成
#          「2035 年 3 月」，整張分頁被當成其他月份剔除。
#          改為只辨識前後不接數字的「年 + 月」，並逐一比對數值；
#          也支援 2026.10.31、115年10月、10月 等寫法。
#          T5 錯誤訊息會列出檔名月份與活頁簿所有分頁。
#
# FIX #13  只有「活頁簿含多個月份分頁」才篩選：
#          - 分頁名稱辨識出 2 個以上不同的年月 → 只讀檔名月份的分頁
#            （找不到當月分頁 → 該檔 FAILED，避免其他月份被加總）
#          - 其他情況（只有一張表、或只有一個月份名稱）→ 全部照讀
#          年 / 月一律以檔名 YYYYMM 為準。
#
# CHANGE   SKU Mapping 欄位 Manufacture → Manufacturer。
# CHANGE   匯出 / 顯示的報表把「年」「月」合併成一欄「年月」（例如 2026/10）。
# NEW      Template 18：POS 公版 CSV，表頭儲存格換行且沒有加引號
#          （例：豊棋祥特利中平）。先把表頭接回來，再依欄名讀資料。
# ============================================================

import io
import re
import unicodedata
from pathlib import Path

import pandas as pd
import streamlit as st

# ============================================================
# UI SECTION HEADER
# ============================================================

def section_header(
    step_number,
    title,
    subtitle="",
):

    st.markdown(
f"""
<div style="
    background: linear-gradient(
        90deg,
        rgba(80,80,80,0.10),
        rgba(80,80,80,0.03)
    );
    padding: 18px 22px;
    border-radius: 14px;
    border: 1px solid rgba(128,128,128,0.18);
    margin-top: 24px;
    margin-bottom: 16px;
">
<div style="
    display: flex;
    align-items: center;
    gap: 14px;
">

<div style="
    width: 44px;
    height: 44px;
    min-width: 44px;
    border-radius: 50%;
    background: rgba(120,120,120,0.18);
    display: flex;
    align-items: center;
    justify-content: center;
    font-size: 21px;
    font-weight: 700;
">
{step_number}
</div>

<div>

<div style="
    font-size: 23px;
    font-weight: 700;
    margin-bottom: 2px;
">
{title}
</div>

<div style="
    font-size: 14px;
    color: #888;
">
{subtitle}
</div>

</div>

</div>
</div>
""",
        unsafe_allow_html=True,
    )






# ============================================================
# Page Config
# ============================================================
st.set_page_config(
    page_title="POS Monthly Data Mapping",
    page_icon="🥃",
    layout="wide",
)




# ============================================================
# HEADER
# ============================================================

header_col1, header_col2 = st.columns(
    [0.8, 6],
    vertical_alignment="center",
    gap="small",
)

with header_col1:
    st.image(
        "logo.png",
        width=160,
    )

with header_col2:
    st.markdown(
        """
        <h1 style="
            margin-bottom: 0;
            padding-bottom: 0;
            margin-left: -20px;
        ">
            POS Monthly Data Mapping
        </h1>

        <p style="
            color: grey;
            font-size: 16px;
            margin-top: 4px;
            margin-left: -10px;
        ">
            Monthly POS Data Integration,
            Mapping & Submission Dashboard
        </p>
        """,
        unsafe_allow_html=True,
    )

st.divider()

# ============================================================
# Final Output Columns
# ============================================================
OUTPUT_COLUMNS = [
    "地區",
    "業務員",
    "合約等級",
    "合約編號",
    "合約名稱",
    "店家編號",
    "店家名稱",
    "銷量(瓶)",
    "單價",
    "總價",
    "建議售價",
    "價格帶",
    "製造商",
    "品牌",
    "統一品項名稱",
    "品項",
    "SKU Mapping Status",
    "容量",
    "品類",
    "年",
    "月",
]


# ============================================================
# Mapping Required Fields
# ============================================================
CUSTOMER_REQUIRED = [
    "REGION",
    "Sales ID",
    "Sales",
    "CONTRACT TYPE",
    "Contract JDE",
    "Contract NAME",
    "Outlet No",
    "Outlet NAME",
    "Rawdata Name",
]

SKU_REQUIRED = [
    "Mapping Name",
    "RSP",
    "Price Band",
    "Manufacturer",
    "Brand",
    "SKU Name",
    "SIZE",
    "CATEGORY",
]


# ============================================================
# Product Mapping Architecture
#
# Business SKU mapping is NAME-ONLY:
# RAW_SKU -> normalized SKU_KEY -> SKU Mapping["SKU Name"]
#
# Item codes / barcodes may still be inspected internally by a
# template detector/parser when required to understand structure,
# but they are NOT mapping keys and are NOT part of standard output.
# ============================================================


# ============================================================
# General Helpers
# ============================================================
def norm_text(value):
    if pd.isna(value):
        return ""

    text = unicodedata.normalize("NFKC", str(value))
    text = text.strip()
    text = re.sub(r"\s+", " ", text)

    return text


def norm_key(value):
    text = norm_text(value).upper()
    text = re.sub(
        r"[^\w\u4e00-\u9fff]+",
        "",
        text,
        flags=re.UNICODE,
    )
    return text


def norm_col(value):
    text = norm_text(value).lower()
    text = re.sub(r"[_\-]+", " ", text)
    text = re.sub(r"\s+", " ", text)
    return text


def clean_file_label(filename):
    stem = Path(filename).stem
    stem = re.sub(r"\(\d+\)$", "", stem).strip()
    return stem

# ------------------------------------------------------------
# FIX #12: Year / month found in a worksheet name
#
# 年份前、月份後都不能緊接數字，避免把
# 業務 ID、合約編號等長數字誤判成「年 + 月」。
#
#   "2026 10"                         -> [(2026, 10)]
#   "2026年10月" / "2026.10.31"       -> [(2026, 10)]
#   "202610" / "202610-1"             -> [(2026, 10)]
#   "115年10月" (民國)                -> [(2026, 10)]
#   "10月"                            -> [(None, 10)]
#   "2035_32001783_202610_32001783_以" -> [(2026, 10)]
#        (2035 後面接的是 "3" + "2001783"，不是月份)
# ------------------------------------------------------------

SHEET_YEAR_MONTH_PATTERN = re.compile(
    r"(?<!\d)(20\d{2})\s*[年./_\-]?\s*(1[0-2]|0?[1-9])(?!\d)"
)

SHEET_ROC_YEAR_MONTH_PATTERN = re.compile(
    r"(?<!\d)(1[01]\d)\s*年\s*(1[0-2]|0?[1-9])(?!\d)"
)

SHEET_MONTH_ONLY_PATTERN = re.compile(
    r"(?<!\d)(1[0-2]|0?[1-9])\s*月"
)


def sheet_year_months(sheet_name):

    sheet_text = norm_text(sheet_name)

    found = [
        (int(year), int(month))
        for year, month in SHEET_YEAR_MONTH_PATTERN.findall(sheet_text)
    ]

    found += [
        (int(year) + 1911, int(month))
        for year, month in SHEET_ROC_YEAR_MONTH_PATTERN.findall(sheet_text)
    ]

    if not found:

        found = [
            (None, int(month))
            for month in SHEET_MONTH_ONLY_PATTERN.findall(sheet_text)
        ]

    return found


def select_target_month_sheets(
    sheets,
    meta,
):
    """
    FIX #13:
    Only filter when the workbook contains MULTIPLE
    different months in its worksheet names.
    Then keep only the worksheet(s) matching the
    reporting YEAR / MONTH from the filename.

    One sheet, or only one month-like sheet name
    → nothing is filtered; month comes from filename.

    Example:
        Filename : 2233_31011044_202610_31011044_承合(南豐).xlsx
        Workbook : 2026 10 / 2026 09 / 2026 08
        Result   : only "2026 10"

    If worksheets are month-like but none matches the
    target month, return only the NON-month worksheets
    (FIX #9). If no worksheet is month-like at all,
    return all sheets unchanged.

    FIX #12: year / month are parsed with sheet_year_months()
    and compared by value, instead of comparing all digits
    in the sheet name.
    """

    if not isinstance(
        sheets,
        dict,
    ):
        return sheets

    target_year = meta.get(
        "YEAR"
    )

    target_month = meta.get(
        "MONTH"
    )

    if (
        target_year is None
        or
        target_month is None
    ):
        return sheets

    target_year = int(target_year)
    target_month = int(target_month)

    matched_sheets = {}
    month_like_sheet_names = set()

    # FIX #13: 活頁簿裡出現過的不同年月
    distinct_months = set()

    for (
        sheet_name,
        df
    ) in sheets.items():

        year_months = sheet_year_months(
            sheet_name
        )

        if not year_months:
            continue

        month_like_sheet_names.add(
            sheet_name
        )

        distinct_months.update(
            year_months
        )

        if any(
            month == target_month
            and (
                year is None
                or year == target_year
            )
            for year, month in year_months
        ):
            matched_sheets[
                sheet_name
            ] = df

    # ========================================================
    # FIX #13:
    # 只有一個（或沒有）月份 → 不篩選，全部照讀
    # ========================================================

    if len(distinct_months) < 2:
        return sheets

    # ========================================================
    # Multiple months → use ONLY target month sheet(s)
    # ========================================================

    if matched_sheets:
        return matched_sheets

    # ========================================================
    # FIX #9:
    # 有多個月份分頁、卻沒有當月分頁 → 只保留「非月份名稱」的分頁，
    # 避免其他月份被加總成當月。
    # ========================================================

    if month_like_sheet_names:

        return {
            sheet_name: df
            for sheet_name, df in sheets.items()
            if sheet_name not in month_like_sheet_names
        }

    # 完全沒有月份分頁：維持原本多工作表行為
    return sheets


def describe_month_tabs(sheet_names, meta):
    """
    FIX #12: 錯誤訊息用，列出檔名月份與活頁簿分頁
    """

    year = meta.get("YEAR")
    month = meta.get("MONTH")

    target = (
        f"{year}/{int(month):02d}"
        if year is not None and month is not None
        else "（檔名沒有年月）"
    )

    names = "、".join(
        str(name)
        for name in sheet_names
    ) or "（無）"

    return f"檔名月份：{target}；活頁簿分頁：{names}"


# ============================================================
# Numeric Cleaner
#
# Supports:
# 26瓶        -> 26
# 2,408瓶     -> 2408
# 10 箱       -> 10
# 15支        -> 15
# 1,250.5瓶   -> 1250.5
# ============================================================

def numeric(series):

    raw = (
        series
        .astype(str)
        .str.strip()
        .str.replace(",", "", regex=False)
    )


    # ========================================================
    # Exclude barcode / product-code-like values
    #
    # Example:
    # 4713268580974
    # 6921014044399
    #
    # Pure integer with 8 ~ 14 digits
    # will NOT be treated as quantity.
    # ========================================================

    is_barcode_like = (
        raw
        .str.match(
            r"^\d{8,14}$",
            na=False,
        )
    )


    cleaned = (
        raw
        .str.replace(
            r"(瓶|支|罐|箱|盒|包|桶|組|入|個|PCS|PC|BOTTLE|BOTTLES)",
            "",
            regex=True,
            case=False,
        )
        .str.replace(
            r"\s+",
            "",
            regex=True,
        )
        .str.extract(
            r"([-+]?\d*\.?\d+)",
            expand=False,
        )
    )


    result = pd.to_numeric(
        cleaned,
        errors="coerce",
    )


    # Barcode-like values -> NaN
    result.loc[
        is_barcode_like
    ] = pd.NA


    return result

def norm_id_key(value):

    if pd.isna(value):
        return ""

    text = str(value).strip()

    # 31020549.0 -> 31020549
    if re.fullmatch(
        r"\d+\.0+",
        text,
    ):
        text = text.split(".")[0]

    text = re.sub(
        r"[^\w]+",
        "",
        text,
    )

    return text.upper()

# ============================================================
# Filename Parser
#
# Example:
# 2233_31035675_202607_31020549_加州洋酒三重店.xlsx
#
# Sales ID
# Contract JDE
# YYYYMM
# Outlet No
# Rawdata Name / Branch
# ============================================================
def parse_filename(filename):

    # ========================================================
    # 1. Original uploaded filename
    # ========================================================

    original_filename = Path(
        filename
    ).name


    # Remove extension
    stem = Path(
        original_filename
    ).stem


    # Remove Streamlit duplicate suffix
    #
    # Example:
    # abc(1).xlsx
    # abc(2).xlsx
    # ========================================================

    stem = re.sub(
        r"\(\d+\)$",
        "",
        stem,
    ).strip()


    # ========================================================
    # 2. Split Filename
    #
    # Expected:
    #
    # SalesID_ContractJDE_YYYYMM_OutletNo_RawdataName
    # ========================================================

    parts = [
        p.strip()
        for p
        in stem.split("_")
    ]


    sales_id = (
        parts[0]
        if len(parts) > 0
        else ""
    )


    contract_jde = (
        parts[1]
        if len(parts) > 1
        else ""
    )


    period = (
        parts[2]
        if len(parts) > 2
        else ""
    )


    outlet_no = (
        parts[3]
        if len(parts) > 3
        else ""
    )


    rawdata_name = (
        "_".join(
            parts[4:]
        ).strip()
        if len(parts) > 4
        else ""
    )


    # ========================================================
    # 3. Validate Period
    # ========================================================

    year = None
    month = None


    period_digits = re.sub(
        r"\D",
        "",
        period,
    )


    # --------------------------------------------------------
    # YYYYMM
    #
    # Example:
    # 202610
    # --------------------------------------------------------

    if len(period_digits) == 6:

        try:

            y = int(
                period_digits[:4]
            )


            m = int(
                period_digits[4:]
            )


            if (
                1900 <= y <= 2200
                and
                1 <= m <= 12
            ):

                year = y
                month = m


        except Exception:

            pass


    # --------------------------------------------------------
    # ROC YYYMM
    #
    # Example:
    # 11510
    # --------------------------------------------------------

    elif len(period_digits) == 5:

        try:

            y = (
                int(
                    period_digits[:3]
                )
                + 1911
            )


            m = int(
                period_digits[3:]
            )


            if (
                1 <= m <= 12
            ):

                year = y
                month = m


        except Exception:

            pass


    # ========================================================
    # 4. Filename Validation
    #
    # IMPORTANT:
    # This validation is based ONLY on uploaded filename.
    # ========================================================

    filename_issues = []


    # --------------------------------------------------------
    # Minimum structure
    #
    # Need at least:
    # Sales ID
    # Contract JDE
    # Period
    # Outlet No
    # --------------------------------------------------------

    if len(parts) < 4:

        filename_issues.append(
            "檔名欄位不足"
        )


    # --------------------------------------------------------
    # Sales ID
    # --------------------------------------------------------

    if not sales_id:

        filename_issues.append(
            "缺少業務代號"
        )


    # --------------------------------------------------------
    # Contract JDE
    # --------------------------------------------------------

    if not contract_jde:

        filename_issues.append(
            "缺少合約編號"
        )


    # --------------------------------------------------------
    # Period
    # --------------------------------------------------------

    if (
        year is None
        or
        month is None
    ):

        filename_issues.append(
            "年月格式錯誤"
        )


    # --------------------------------------------------------
    # Outlet No
    # --------------------------------------------------------

    if not outlet_no:

        filename_issues.append(
            "缺少店家編號"
        )


    # ========================================================
    # 5. Final Filename Status
    # ========================================================

    filename_status = (
        "OK"
        if not filename_issues
        else "CHECK"
    )


    filename_error = (
        ""
        if not filename_issues
        else " / ".join(
            filename_issues
        )
    )


    # ========================================================
    # 6. Return
    # ========================================================

    return {

        "FILE_SALES_ID":
            sales_id,

        "FILE_CONTRACT_JDE":
            contract_jde,

        "FILE_PERIOD":
            period,

        "FILE_OUTLET_NO":
            outlet_no,

        "FILE_RAWDATA_NAME":
            rawdata_name,

        "YEAR":
            year,

        "MONTH":
            month,

        "FILENAME_STATUS":
            filename_status,

        "FILENAME_ERROR":
            filename_error,

        "ORIGINAL_FILENAME":
            original_filename,
    }

# ============================================================
# File Readers
# ============================================================

def read_txt_flexible(uploaded_file):

    uploaded_file.seek(0)

    raw = uploaded_file.read()

    if isinstance(raw, str):
        return raw

    last_error = None

    for encoding in [
        "utf-8-sig",
        "utf-8",
        "cp950",
        "big5",
        "latin1",
    ]:

        try:
            return raw.decode(encoding)

        except Exception as e:
            last_error = e

    raise ValueError(
        f"TXT 無法讀取：{last_error}"
    )

    
def read_csv_flexible(uploaded_file, header=0):
    raw = uploaded_file.getvalue()
    last_error = None

    for encoding in [
        "utf-8-sig",
        "utf-8",
        "cp950",
        "big5",
        "latin1",
    ]:
        try:
            return pd.read_csv(
                io.BytesIO(raw),
                encoding=encoding,
                header=header,
            )
        except Exception as e:
            last_error = e

    raise ValueError(
        f"CSV 無法讀取：{last_error}"
    )


def read_excel_bytes(uploaded_file, **kwargs):
    uploaded_file.seek(0)
    return pd.read_excel(
        uploaded_file,
        **kwargs,
    )

def read_excel_all_sheets(
    uploaded_file,
    header=None,
):

    suffix = Path(
        uploaded_file.name
    ).suffix.lower()

    uploaded_file.seek(0)

    # ========================================================
    # XLS
    # ========================================================

    if suffix == ".xls":

        try:

            return pd.read_excel(
                uploaded_file,
                sheet_name=None,
                header=header,
                engine="xlrd",
            )

        except Exception:

            uploaded_file.seek(0)

            return pd.read_excel(
                uploaded_file,
                sheet_name=None,
                header=header,
            )


    # ========================================================
    # XLSX / XLSM
    # ========================================================

    uploaded_file.seek(0)

    return pd.read_excel(
        uploaded_file,
        sheet_name=None,
        header=header,
    )

# ============================================================
# FIX #6: Target Sheet Resolver
#
# detect_template_type() 會掃描所有工作表，
# 但多數 transform 原本只讀第一張工作表 (sheet_name=0)。
# 這裡找出第一張「表頭符合」的工作表，讓轉換讀到同一張。
# ============================================================

def resolve_target_sheet(
    uploaded_file,
    header_test,
):

    suffix = Path(
        uploaded_file.name
    ).suffix.lower()

    if suffix in [".csv", ".txt"]:
        return 0

    try:

        sheets = read_excel_all_sheets(
            uploaded_file,
            header=None,
        )

    except Exception:

        uploaded_file.seek(0)
        return 0

    uploaded_file.seek(0)

    if not isinstance(sheets, dict) or not sheets:
        return 0

    first_sheet = next(
        iter(sheets.keys())
    )

    for sheet_name, raw in sheets.items():

        if raw is None or raw.empty:
            continue

        try:

            if header_test(raw):
                return sheet_name

        except Exception:
            continue

    return first_sheet


def sheet_label(
    uploaded_file,
    target_sheet,
):

    suffix = Path(
        uploaded_file.name
    ).suffix.lower()

    if suffix == ".csv":
        return "CSV"

    return str(target_sheet)


def _header_rows(raw, max_rows):

    for i in range(
        min(
            max_rows,
            len(raw),
        )
    ):

        yield [
            norm_text(value)
            for value
            in raw.iloc[i].tolist()
        ]


def sheet_has_t2_header(raw):

    return any(
        "商品代號" in values
        and "商品名稱" in values
        for values in _header_rows(raw, 20)
    )


def sheet_has_t9_header(raw):

    targets = {
        norm_key("品號"),
        norm_key("品名規格"),
        norm_key("淨銷數量"),
    }

    for values in _header_rows(raw, 20):

        keys = {
            norm_key(v)
            for v in values
            if v
        }

        if targets.issubset(keys):
            return True

    return False


def sheet_has_t11_header(raw):

    keys = {
        norm_key(v)
        for v in next(_header_rows(raw, 1), [])
        if v
    }

    return (
        norm_key("品牌") in keys
        and norm_key("數量") in keys
    )


def sheet_has_t12_header(raw):

    return any(
        norm_key("品項名稱") in norm_key(v)
        for v in next(_header_rows(raw, 1), [])
        if v
    )


def sheet_has_t13_header(raw):

    months = {
        "JAN", "FEB", "MAR", "APR", "MAY", "JUN",
        "JUL", "AUG", "SEP", "OCT", "NOV", "DEC",
    }

    return any(
        len(
            months.intersection(
                {v.upper() for v in values}
            )
        ) >= 6
        for values in _header_rows(raw, 30)
    )


T16_PRODUCT_CODE_ALIASES = [
    "產品編號",
    "產品代號",
    "商品編號",
    "商品代號",
    "商品號碼",
    "貨品編號",
    "貨品代號",
    "貨品號碼",
    "品號",
    "SKU Code",
]


T16_PRODUCT_NAME_ALIASES = [
    "產品品名",
    "產品名稱",
    "商品名稱",
    "商品品名",
    "貨品名稱",
    "品項名稱",
    "品名",
    "SKU Name",
    "Product Name",
]


def sheet_has_t16_header(raw):

    code_keys = {
        norm_key(a)
        for a in T16_PRODUCT_CODE_ALIASES
    }

    name_keys = {
        norm_key(a)
        for a in T16_PRODUCT_NAME_ALIASES
    }

    for values in _header_rows(raw, 30):

        keys = {
            norm_key(v)
            for v in values
            if v
        }

        if keys & code_keys and keys & name_keys:
            return True

    return False


def first_matching_column(df, keywords):
    columns = list(df.columns)

    # Exact match first
    for column in columns:
        current = norm_col(column)

        for keyword in keywords:
            if norm_col(keyword) == current:
                return column

    # Contains match
    for column in columns:
        current = norm_col(column)

        for keyword in keywords:
            keyword_normalized = norm_col(keyword)

            if (
                keyword_normalized
                and keyword_normalized in current
            ):
                return column

    return None


# ============================================================
# STANDARD HEADER MAPPING
# ============================================================

STANDARD_HEADER_MAPPING = {

    "SKU": [
        "品項名稱 SKU Name",
        "SKU Name",
        "SKU NAME",
        "Product Name",
        "品項名稱",
        "貨品名稱",
        "商品名稱",
        "商品品名",
        "產品名稱",
        "產品品名",
        "品名",
        "品名規格",
        "單品名稱",
    ],

    "QTY": [
        "銷量 Quantity",
        "Quantity",
        "QTY",
        "數量",
        "數 量",
        "銷量",
        "銷售量",
        "瓶數",
        "淨銷數量",
        "實銷",
    ],

    "PRODUCT_CODE": [
        "商品號碼",
        "商品代號",
        "商品編號",
        "貨品號碼",
        "貨品代號",
        "貨品編號",
        "產品編號",
        "產品代號",
        "品號",
        "品項代碼",
        "SKU Code",
        "SKU code",
    ],

    "CUSTOMER": [
        "客戶名稱",
        "客戶",
        "店家名稱",
        "門市名稱",
        "Customer Name",
    ],

    "UNIT_PRICE": [
        "單價",
        "售價",
        "價格",
        "Unit Price",
        "Price",
    ],

    "TOTAL_PRICE": [
        "小計",
        "小計金額",
        "總價",
        "總金額",
        "銷貨金額",
        "金額",
        "Amount",
        "Total",
        "Total Price",
    ],

    "BRAND": [
        "品牌名稱 Brand Name",
        "Brand Name",
        "Brand",
        "品牌名稱",
        "品牌",
    ],

    "SIZE": [
        "規格 Size (ml)",
        "Size (ml)",
        "Size",
        "容量",
        "規格",
    ],

    "CATEGORY": [
        "品類 Category",
        "Category",
        "品類",
    ],
}


# ============================================================
# HEADER MATCH HELPER
# Exact first, then contains match.
# ============================================================

def header_matches(actual_value, candidate_value):

    actual_key = norm_key(actual_value)
    candidate_key = norm_key(candidate_value)

    if not actual_key or not candidate_key:
        return False

    if actual_key == candidate_key:
        return True

    if candidate_key in actual_key:
        return True

    if actual_key in candidate_key:
        return True

    return False


# ============================================================
# FIND HEADER ROW
# ============================================================

def find_header_row(raw, required_fields, max_rows=30):

    if raw is None or raw.empty:
        return None

    for row_idx in range(min(max_rows, len(raw))):

        row_values = [
            norm_text(value)
            for value in raw.iloc[row_idx].tolist()
            if norm_text(value)
        ]

        if not row_values:
            continue

        all_fields_found = True

        for field_name in required_fields:

            aliases = STANDARD_HEADER_MAPPING.get(field_name, [])
            field_found = False

            for actual_value in row_values:
                for alias in aliases:
                    if header_matches(actual_value, alias):
                        field_found = True
                        break
                if field_found:
                    break

            if not field_found:
                all_fields_found = False
                break

        if all_fields_found:
            return row_idx

    return None


# ============================================================
# VALID SKU + QTY CHECK
# A sheet is considered a valid sales sheet only when at least
# one row contains both non-blank SKU and numeric QTY.
# ============================================================

def has_valid_sku_qty_data(df, sku_col, qty_col):

    if df is None or df.empty:
        return False

    if sku_col is None or qty_col is None:
        return False

    try:
        raw_sku = df[sku_col].map(norm_text)
        qty = numeric(df[qty_col])
        return bool((raw_sku.ne("") & qty.notna()).any())
    except Exception:
        return False


# ============================================================
# TEMPLATE 5 STRUCTURE CHECK
# SKU + QTY + at least one PRT signal (Brand / Size / Category)
# ============================================================

def looks_like_template_5(raw):

    if raw is None or raw.empty:
        return False

    for row_idx in range(min(30, len(raw))):

        values = [
            norm_text(value)
            for value in raw.iloc[row_idx].tolist()
            if norm_text(value)
        ]

        if not values:
            continue

        def field_exists(field_name):
            aliases = STANDARD_HEADER_MAPPING.get(field_name, [])
            return any(
                header_matches(actual, alias)
                for actual in values
                for alias in aliases
            )

        if (
            field_exists("SKU")
            and field_exists("QTY")
            and (
                field_exists("BRAND")
                or field_exists("SIZE")
                or field_exists("CATEGORY")
            )
        ):
            return True

    return False


# ============================================================
# FIX #8: Unique Header Names
#
# 表頭有重複（例如兩個「數量」）或空白時，
# df["數量"] 會回傳 DataFrame 而不是 Series，
# has_valid_sku_qty_data() 會吃掉例外，整張工作表被默默跳過。
# 這裡把重複欄名改成「數量.1」，空白改成「Unnamed: n」，
# 與 pd.read_excel(header=...) 的行為一致。
# ============================================================

def make_unique_headers(headers):

    used = set()
    counts = {}
    unique = []

    for i, header in enumerate(headers):

        base = header if header else f"Unnamed: {i}"
        name = base
        k = counts.get(base, 0)

        while name in used:
            k += 1
            name = f"{base}.{k}"

        counts[base] = k
        used.add(name)
        unique.append(name)

    return unique


# ============================================================
# BUILD DATAFRAME FROM RAW HEADER ROW
# ============================================================

def build_dataframe_from_header(raw, header_row):

    if raw is None or raw.empty or header_row is None:
        return pd.DataFrame()

    headers = [
        norm_text(value)
        for value in raw.iloc[header_row].tolist()
    ]

    df = raw.iloc[header_row + 1:].copy()
    df.columns = make_unique_headers(headers)  # FIX #8

    return (
        df
        .dropna(how="all")
        .reset_index(drop=True)
    )


# ============================================================
# FIND VALID SKU/QTY SHEETS
# ============================================================

def find_valid_header_sheets(
    uploaded_file,
    required_fields=None,
    max_header_rows=30,
):

    if required_fields is None:
        required_fields = ["SKU", "QTY"]

    sheets = read_excel_all_sheets(
        uploaded_file,
        header=None,
    )

    valid_sheets = []

    for sheet_name, raw in sheets.items():

        if raw is None or raw.empty:
            continue

        raw = raw.dropna(how="all").reset_index(drop=True)

        if raw.empty:
            continue

        header_row = find_header_row(
            raw,
            required_fields=required_fields,
            max_rows=max_header_rows,
        )

        if header_row is None:
            continue

        df = build_dataframe_from_header(raw, header_row)

        if df.empty:
            continue

        sku_col = first_matching_column(
            df,
            STANDARD_HEADER_MAPPING["SKU"],
        )

        qty_col = first_matching_column(
            df,
            STANDARD_HEADER_MAPPING["QTY"],
        )

        if not has_valid_sku_qty_data(df, sku_col, qty_col):
            continue

        valid_sheets.append({
            "sheet_name": sheet_name,
            "header_row": header_row,
            "dataframe": df,
            "sku_col": sku_col,
            "qty_col": qty_col,
        })

    return valid_sheets


# ============================================================
# Base Output Records
# ============================================================
def base_records(
    df,
    meta,
    template_type,
    source_file,
):
    output = pd.DataFrame(index=df.index)

    output["SOURCE_FILE"] = source_file
    output["SOURCE_ROW"] = range(
        1,
        len(df) + 1,
    )
    output["TEMPLATE_TYPE"] = template_type

    for key, value in meta.items():
        output[key] = value

    return output


# ============================================================
# TEMPLATE 1
# Standard POS SKU Table
# Example: 冠德系列
# ============================================================
def transform_template_1(uploaded_file):

    meta = parse_filename(
        uploaded_file.name
    )

    suffix = Path(
        uploaded_file.name
    ).suffix.lower()


    # ========================================================
    # CSV
    # ========================================================

    if suffix == ".csv":

        uploaded_file.seek(0)

        sheets = {
            "CSV":
                read_csv_flexible(
                    uploaded_file,
                    header=0,
                )
        }


    # ========================================================
    # Excel
    # Read ALL sheets
    # ========================================================

    else:

        uploaded_file.seek(0)

        sheets = pd.read_excel(
            uploaded_file,
            sheet_name=None,
            header=0,
        )

        # FIX #9: 月份分頁保護
        sheets = select_target_month_sheets(
            sheets,
            meta,
        )


    frames = []


    # ========================================================
    # Process every sheet
    # ========================================================

    for sheet_name, df in sheets.items():

        if (
            df is None
            or df.empty
        ):
            continue


        df = (
            df
            .dropna(
                how="all"
            )
            .reset_index(
                drop=True
            )
        )


        # ====================================================
        # Find SKU
        # ====================================================

        # FIX #7: 與 detect_template_type() 使用同一份欄名清單
        sku_col = first_matching_column(
            df,
            STANDARD_HEADER_MAPPING["SKU"],
        )


        # ====================================================
        # Find QTY
        # ====================================================

        qty_col = first_matching_column(
            df,
            STANDARD_HEADER_MAPPING["QTY"],
        )


        # ----------------------------------------------------
        # Skip sheets that are not sales-detail sheets
        # ----------------------------------------------------

        if (
            sku_col is None
            or qty_col is None
        ):
            continue
        if not has_valid_sku_qty_data(
            df,
            sku_col,
            qty_col,
        ):
            continue

        # ====================================================
        # Optional columns
        # ====================================================

        brand_col = first_matching_column(
            df,
            [
                "品牌名稱 Brand Name",
                "品牌名稱",
                "Brand Name",
            ],
        )


        size_col = first_matching_column(
            df,
            [
                "規格 Size (ml)",
                "Size (ml)",
                "規格",
                "容量",
            ],
        )


        category_col = first_matching_column(
            df,
            [
                "品類 Category",
                "Category",
                "品類",
            ],
        )


        # ====================================================
        # Temporary standardized frame
        # ====================================================

        # FIX #3: 先建立 index，否則純量 sheet_name 會變成 NaN
        temp = pd.DataFrame(
            index=df.index
        )

        temp[
            "SOURCE_SHEET"
        ] = sheet_name


        temp[
            "SOURCE_INNER_ROW"
        ] = range(
            2,
            len(df) + 2,
        )


        temp[
            "RAW_SKU"
        ] = (
            df[
                sku_col
            ]
            .map(
                norm_text
            )
        )


        temp[
            "QTY"
        ] = numeric(
            df[
                qty_col
            ]
        )


        temp[
            "RAW_BRAND"
        ] = (
            df[
                brand_col
            ]
            .map(norm_text)
            if brand_col is not None
            else ""
        )


        temp[
            "RAW_SIZE"
        ] = (
            df[
                size_col
            ]
            .map(norm_text)
            if size_col is not None
            else ""
        )


        temp[
            "RAW_CATEGORY"
        ] = (
            df[
                category_col
            ]
            .map(norm_text)
            if category_col is not None
            else ""
        )


        # ====================================================
        # Keep SKU rows
        # ====================================================

        temp = (
            temp[
                temp[
                    "RAW_SKU"
                ].ne("")
            ]
            .copy()
            .reset_index(
                drop=True
            )
        )


        if not temp.empty:

            frames.append(
                temp
            )


    # ========================================================
    # Validation
    # ========================================================

    if not frames:

        raise ValueError(
            "Template 1 找不到任何包含 SKU / QTY 的工作表。"
        )


    # ========================================================
    # Combine all valid sheets
    # ========================================================

    data = pd.concat(
        frames,
        ignore_index=True,
    )


    # ========================================================
    # Standard output
    # ========================================================

    output = base_records(
        data,
        meta,
        "T1_STANDARD_POS",
        uploaded_file.name,
    )


    output[
        "SOURCE_SHEET"
    ] = data[
        "SOURCE_SHEET"
    ]


    output[
        "SOURCE_INNER_ROW"
    ] = data[
        "SOURCE_INNER_ROW"
    ]


    output[
        "RAW_CUSTOMER"
    ] = meta[
        "FILE_RAWDATA_NAME"
    ]


    output[
        "RAW_ROW_CUSTOMER"
    ] = ""


    output[
        "RAW_SKU"
    ] = data[
        "RAW_SKU"
    ]


    output[
        "QTY"
    ] = data[
        "QTY"
    ]


    output[
        "RAW_BRAND"
    ] = data[
        "RAW_BRAND"
    ]


    output[
        "RAW_SIZE"
    ] = data[
        "RAW_SIZE"
    ]


    output[
        "RAW_CATEGORY"
    ] = data[
        "RAW_CATEGORY"
    ]


    output[
        "UNIT_PRICE"
    ] = pd.NA


    output[
        "TOTAL_PRICE"
    ] = pd.NA


    output[
        "SOURCE_QTY_COLUMN"
    ] = "Detected per sheet"


    output[
        "SOURCE_PRICE_COLUMN"
    ] = (
        "RSP_FROM_SKU_MAPPING"
    )


    return output


# ============================================================
# TEMPLATE 2
# Horizontal Monthly Actual Sales
# Example: 洋酒城系列
# ============================================================
# ============================================================
# ============================================================
# ============================================================
# TEMPLATE 2
# Horizontal Monthly Actual Sales
#
# Example:
# 洋酒城系列
#
# 商品名稱 -> RAW_SKU
# 商品代號 -> structure detection only
# 實銷     -> QTY
#
# Customer:
# 由檔名取得
#
# Price:
# 不使用 Template 價格
# Report 統一使用 SKU Mapping RSP
# ============================================================

def transform_template_2(uploaded_file):

    # ========================================================
    # 1. Parse Filename
    # ========================================================

    meta = parse_filename(
        uploaded_file.name
    )

    # FIX #6: 偵測會掃所有工作表，轉換也要讀到同一張工作表
    target_sheet = resolve_target_sheet(
        uploaded_file,
        sheet_has_t2_header,
    )


    # ========================================================
    # 2. Read Excel
    # ========================================================

    raw = read_excel_bytes(
        uploaded_file,
        sheet_name=target_sheet,
        header=None,
    )


    if len(raw) < 4:

        raise ValueError(
            "Template 2 資料列不足。"
        )


    # ========================================================
    # 3. Find Header Row
    # ========================================================

    header_row = None


    for i in range(
        min(
            20,
            len(raw),
        )
    ):

        values = [
            norm_text(value)
            for value
            in raw.iloc[i].tolist()
        ]


        if (
            "商品代號" in values
            and
            "商品名稱" in values
        ):

            header_row = i

            break


    if header_row is None:

        raise ValueError(
            "Template 2 找不到「商品代號 / 商品名稱」表頭。"
        )


    # ========================================================
    # 4. Header + Date Row
    # ========================================================

    date_row = max(
        0,
        header_row - 1,
    )


    headers = [
        norm_text(value)
        for value
        in raw.iloc[
            header_row
        ].tolist()
    ]


    dates = list(
        raw.iloc[
            date_row
        ].tolist()
    )


    # ========================================================
    # 5. Forward Fill Date
    # ========================================================

    ff_dates = []

    current_date = None


    for value in dates:

        if (
            pd.notna(value)
            and
            norm_text(value)
        ):

            current_date = value


        ff_dates.append(
            current_date
        )


    # ========================================================
    # 6. Find Product Columns
    # ========================================================

    product_name_idx = next(
        (
            i
            for i, header
            in enumerate(headers)
            if header == "商品名稱"
        ),
        None,
    )


    if product_name_idx is None:

        raise ValueError(
            "Template 2 找不到「商品名稱」欄位。"
        )


    # ========================================================
    # 7. Target Reporting Period
    # ========================================================

    target_year = meta[
        "YEAR"
    ]

    target_month = meta[
        "MONTH"
    ]


    # ========================================================
    # 8. Find Correct Actual Sales Column
    # ========================================================

    actual_sales_idx = None


    for i, header in enumerate(
        headers
    ):

        if "實銷" not in header:
            continue


        date_value = pd.to_datetime(
            ff_dates[i],
            errors="coerce",
        )


        if (
            pd.notna(date_value)
            and
            target_year is not None
            and
            target_month is not None
            and
            date_value.year == target_year
            and
            date_value.month == target_month
        ):

            actual_sales_idx = i

            break


    # ========================================================
    # 9. Fallback
    # ========================================================

    if actual_sales_idx is None:

        actual_sales_idx = next(
            (
                i
                for i, header
                in enumerate(headers)
                if "實銷" in header
            ),
            None,
        )


    if actual_sales_idx is None:

        raise ValueError(
            "Template 2 找不到「實銷」欄位。"
        )


    # ========================================================
    # 10. Extract Data
    # ========================================================

    data = (
        raw
        .iloc[
            header_row + 1:
        ]
        .copy()
        .dropna(
            how="all"
        )
        .reset_index(
            drop=True
        )
    )


    # ========================================================
    # 11. Raw SKU
    # ========================================================

    raw_sku = (
        data.iloc[
            :,
            product_name_idx
        ]
        .map(
            norm_text
        )
    )


    # ========================================================
    # 12. Quantity
    # ========================================================

    qty = numeric(
        data.iloc[
            :,
            actual_sales_idx
        ]
    )


    # ========================================================
    # 13. Keep Valid Product Rows
    # ========================================================

    valid = (
        raw_sku
        .ne("")
    )


    data = (
        data.loc[
            valid
        ]
        .reset_index(
            drop=True
        )
    )


    raw_sku = (
        raw_sku.loc[
            valid
        ]
        .reset_index(
            drop=True
        )
    )


    qty = (
        qty.loc[
            valid
        ]
        .reset_index(
            drop=True
        )
    )


    # ========================================================
    # 14. Build Standard Output
    # ========================================================

    output = base_records(
        data,
        meta,
        "T2_MONTHLY_ACTUAL",
        uploaded_file.name,
    )


    # ========================================================
    # 15. Customer Metadata
    #
    # Customer Mapping 之後會使用：
    #
    # FILE_OUTLET_NO
    # FILE_RAWDATA_NAME
    #
    # 兩者都已經由 base_records(meta) 保留
    # ========================================================

    output[
        "RAW_CUSTOMER"
    ] = meta[
        "FILE_RAWDATA_NAME"
    ]


    output[
        "RAW_ROW_CUSTOMER"
    ] = ""


    # ========================================================
    # 16. SKU
    # ========================================================

    output[
        "RAW_SKU"
    ] = raw_sku


    # ========================================================
    # 17. Quantity
    # ========================================================

    output[
        "QTY"
    ] = qty


    # ========================================================
    # 18. Price
    #
    # 不使用 Template Price
    # ========================================================

    output[
        "UNIT_PRICE"
    ] = pd.NA


    output[
        "TOTAL_PRICE"
    ] = pd.NA


    # ========================================================
    # 20. Audit
    # ========================================================

    output[
        "SOURCE_QTY_COLUMN"
    ] = "實銷"


    output[
        "SOURCE_PRICE_COLUMN"
    ] = "RSP_FROM_SKU_MAPPING"


    return output

# ============================================================
# TEMPLATE 3A
# Multi-sheet Transaction Detail
# Example: 國泰
# ============================================================
def transform_template_3_multisheet(uploaded_file):

    meta = parse_filename(
        uploaded_file.name
    )

    sheets = read_excel_all_sheets(
        uploaded_file,
        header=None,
    )

    # FIX #9: 月份分頁保護
    sheets = select_target_month_sheets(
        sheets,
        meta,
    )

    frames = []

    for sheet_name, raw in sheets.items():

        if raw is None or raw.empty:
            continue

        raw = raw.dropna(how="all").copy()

        if raw.empty:
            continue

        header_row = None

        for i in range(
            min(15, len(raw))
        ):

            values = [
                norm_text(value)
                for value in raw.iloc[i].tolist()
            ]

            value_keys = {
                norm_key(value)
                for value in values
                if norm_text(value)
            }

            has_sku = (
                norm_key("品名規格")
                in value_keys
            )

            has_qty = (
                norm_key("數量")
                in value_keys
                or
                norm_key("數量2")
                in value_keys
            )

            if has_sku and has_qty:
                header_row = i
                break

        if header_row is None:
            continue

        headers = [
            norm_text(value)
            for value in raw.iloc[header_row].tolist()
        ]

        df = raw.iloc[header_row + 1:].copy()
        df.columns = make_unique_headers(headers)  # FIX #8
        df = df.dropna(how="all")

        if df.empty:
            continue

        df = df.reset_index(drop=True)

        sku_col = first_matching_column(
            df,
            ["品名規格"],
        )

        qty_col = first_matching_column(
            df,
            ["數量2", "數量"],
        )

        customer_col = first_matching_column(
            df,
            ["名稱", "客戶名稱"],
        )

        unit_price_col = first_matching_column(
            df,
            ["單價", "價格"],
        )

        total_price_col = first_matching_column(
            df,
            ["總價", "金額"],
        )

        if sku_col is None or qty_col is None:
            continue

        # Sheet must contain at least one genuine SKU + numeric QTY row.
        if not has_valid_sku_qty_data(
            df,
            sku_col,
            qty_col,
        ):
            continue

        raw_sku = df[sku_col].map(norm_text)
        qty = numeric(df[qty_col])

        # Once a sheet is accepted, preserve all non-empty SKU rows,
        # including rows whose quantity needs later audit.
        valid = raw_sku.ne("")

        source_rows = pd.Series(
            range(
                header_row + 2,
                header_row + 2 + len(df),
            ),
            index=df.index,
        )

        temp = pd.DataFrame({
            "RAW_SKU": raw_sku.loc[valid].values,
            "QTY": qty.loc[valid].values,
            "RAW_ROW_CUSTOMER": (
                df.loc[valid, customer_col]
                .map(norm_text)
                .values
                if customer_col is not None
                else [""] * int(valid.sum())
            ),
            "UNIT_PRICE": (
                numeric(df.loc[valid, unit_price_col]).values
                if unit_price_col is not None
                else [pd.NA] * int(valid.sum())
            ),
            "TOTAL_PRICE": (
                numeric(df.loc[valid, total_price_col]).values
                if total_price_col is not None
                else [pd.NA] * int(valid.sum())
            ),
            "SOURCE_SHEET": sheet_name,
            "SOURCE_INNER_ROW": source_rows.loc[valid].values,
            "SOURCE_ROW": source_rows.loc[valid].values,
        })

        if not temp.empty:
            frames.append(temp)

    if not frames:
        raise ValueError(
            "Template 3A 找不到任何有效的「品名規格 / 數量」工作表。"
        )

    data = pd.concat(
        frames,
        ignore_index=True,
    )

    output = base_records(
        data,
        meta,
        "T3_TRANSACTION_MULTISHEET",
        uploaded_file.name,
    )

    output["SOURCE_ROW"] = data["SOURCE_ROW"].values
    output["SOURCE_SHEET"] = data["SOURCE_SHEET"].values
    output["SOURCE_INNER_ROW"] = data["SOURCE_INNER_ROW"].values

    output["RAW_CUSTOMER"] = meta["FILE_RAWDATA_NAME"]
    output["RAW_ROW_CUSTOMER"] = data["RAW_ROW_CUSTOMER"].values
    output["RAW_SKU"] = data["RAW_SKU"].values
    output["QTY"] = data["QTY"].values

    # Source price is audit-only. Final report price still uses RSP.
    output["RAW_UNIT_PRICE"] = data["UNIT_PRICE"].values
    output["RAW_TOTAL_PRICE"] = data["TOTAL_PRICE"].values
    output["UNIT_PRICE"] = pd.NA
    output["TOTAL_PRICE"] = pd.NA

    output["SOURCE_QTY_COLUMN"] = "數量 / 數量2"
    output["SOURCE_PRICE_COLUMN"] = "RSP_FROM_SKU_MAPPING"

    return output


# ============================================================
# TEMPLATE 3B
# Single-sheet Sales Detail
# Example: 加州洋酒
# ============================================================
def transform_template_3_salesdetail(uploaded_file):

    meta = parse_filename(
        uploaded_file.name
    )

    sheets = read_excel_all_sheets(
        uploaded_file,
        header=None,
    )

    # FIX #9: 月份分頁保護
    sheets = select_target_month_sheets(
        sheets,
        meta,
    )

    frames = []

    for sheet_name, raw in sheets.items():

        if raw is None or raw.empty:
            continue

        raw = raw.dropna(how="all").copy()

        if raw.empty:
            continue

        header_row = None

        for i in range(
            min(40, len(raw))
        ):

            values = [
                norm_text(value)
                for value in raw.iloc[i].tolist()
            ]

            has_product = any(
                header_matches(value, "貨品名稱")
                for value in values
                if norm_text(value)
            )

            has_qty = any(
                header_matches(value, "數量")
                or header_matches(value, "數 量")
                for value in values
                if norm_text(value)
            )

            if has_product and has_qty:
                header_row = i
                break

        if header_row is None:
            continue

        headers = [
            norm_text(value)
            for value in raw.iloc[header_row].tolist()
        ]

        df = raw.iloc[header_row + 1:].copy()
        df.columns = make_unique_headers(headers)  # FIX #8
        df = df.dropna(how="all")

        if df.empty:
            continue

        df = df.reset_index(drop=True)

        sku_col = first_matching_column(
            df,
            ["貨品名稱"],
        )

        qty_col = first_matching_column(
            df,
            ["數 量", "數量"],
        )

        unit_price_col = first_matching_column(
            df,
            ["單 價", "單價"],
        )

        total_price_col = first_matching_column(
            df,
            ["總 價", "總價"],
        )

        customer_col = first_matching_column(
            df,
            ["客戶名稱"],
        )

        if sku_col is None or qty_col is None:
            continue

        if not has_valid_sku_qty_data(
            df,
            sku_col,
            qty_col,
        ):
            continue

        raw_sku = df[sku_col].map(norm_text)
        qty = numeric(df[qty_col])
        valid = raw_sku.ne("")

        source_rows = pd.Series(
            range(
                header_row + 2,
                header_row + 2 + len(df),
            ),
            index=df.index,
        )

        temp = pd.DataFrame({
            "SOURCE_SHEET": sheet_name,
            "SOURCE_ROW": source_rows.loc[valid].values,
            "SOURCE_INNER_ROW": source_rows.loc[valid].values,
            "RAW_SKU": raw_sku.loc[valid].values,
            "QTY": qty.loc[valid].values,
            "RAW_ROW_CUSTOMER": (
                df.loc[valid, customer_col]
                .map(norm_text)
                .values
                if customer_col is not None
                else [""] * int(valid.sum())
            ),
            "RAW_UNIT_PRICE": (
                numeric(df.loc[valid, unit_price_col]).values
                if unit_price_col is not None
                else [pd.NA] * int(valid.sum())
            ),
            "RAW_TOTAL_PRICE": (
                numeric(df.loc[valid, total_price_col]).values
                if total_price_col is not None
                else [pd.NA] * int(valid.sum())
            ),
        })

        if not temp.empty:
            frames.append(temp)

    if not frames:
        raise ValueError(
            "Template 3B 找不到任何有效的「貨品名稱 / 數量」工作表。"
        )

    data = pd.concat(
        frames,
        ignore_index=True,
    )

    output = base_records(
        data,
        meta,
        "T3_SALES_DETAIL",
        uploaded_file.name,
    )

    output["SOURCE_ROW"] = data["SOURCE_ROW"].values
    output["SOURCE_SHEET"] = data["SOURCE_SHEET"].values
    output["SOURCE_INNER_ROW"] = data["SOURCE_INNER_ROW"].values

    output["RAW_CUSTOMER"] = meta["FILE_RAWDATA_NAME"]
    output["RAW_ROW_CUSTOMER"] = data["RAW_ROW_CUSTOMER"].values
    output["RAW_SKU"] = data["RAW_SKU"].values
    output["QTY"] = data["QTY"].values

    output["RAW_UNIT_PRICE"] = data["RAW_UNIT_PRICE"].values
    output["RAW_TOTAL_PRICE"] = data["RAW_TOTAL_PRICE"].values
    output["UNIT_PRICE"] = pd.NA
    output["TOTAL_PRICE"] = pd.NA

    output["SOURCE_QTY_COLUMN"] = "數量"
    output["SOURCE_PRICE_COLUMN"] = "RSP_FROM_SKU_MAPPING"

    return output


# ============================================================
# TEMPLATE 4
# Multi-page Product Sales Report
# Example: 麥金酒
#
# 商品貨號 -> structure / continuation parsing only
# 商品名稱 -> RAW_SKU
# 商品名稱右側欄位 -> QTY
#
# Customer:
# 從檔名取得
#
# Price:
# 不使用 Template 原始價格
# Report 統一使用 SKU Mapping RSP
#
# Special:
# 商品名稱可能因換頁 / 換行而拆成下一列
# 系統會自動 append 回上一筆商品
# ============================================================

def transform_template_4(uploaded_file):

    # ========================================================
    # 1. Parse Filename
    # ========================================================

    meta = parse_filename(
        uploaded_file.name
    )


    # ========================================================
    # 2. Read All Sheets
    # ========================================================

    uploaded_file.seek(0)

    sheets = pd.read_excel(
        uploaded_file,
        sheet_name=None,
        header=None,
    )


    if not isinstance(
        sheets,
        dict,
    ):
        raise ValueError(
            "Template 4 無法讀取 Excel 工作表。"
        )


    # ========================================================
    # 3. Store All Product Records
    # ========================================================

    records = []

    last_record_index = None


    # ========================================================
    # 4. Process Every Sheet
    # ========================================================

    for sheet_name, raw in sheets.items():

        if (
            raw is None
            or raw.empty
        ):
            continue


        raw = raw.copy()


        # ====================================================
        # 5. Find Header Row
        #
        # Expected:
        # 商品貨號 | 商品名稱 | QTY
        # ====================================================

        header_row = None


        for i in range(
            min(
                20,
                len(raw),
            )
        ):

            values = [
                norm_text(value)
                for value
                in raw.iloc[i].tolist()
            ]


            if (
                "商品貨號" in values
                and
                "商品名稱" in values
            ):

                header_row = i
                break


        if header_row is None:
            continue


        # ====================================================
        # 6. Get Header Positions
        # ====================================================

        headers = [
            norm_text(value)
            for value
            in raw.iloc[
                header_row
            ].tolist()
        ]


        product_code_idx = next(
            (
                i
                for i, header
                in enumerate(headers)
                if header == "商品貨號"
            ),
            None,
        )


        product_name_idx = next(
            (
                i
                for i, header
                in enumerate(headers)
                if header == "商品名稱"
            ),
            None,
        )


        if (
            product_code_idx is None
            or product_name_idx is None
        ):
            continue


        # ====================================================
        # 7. QTY Column
        #
        # 麥金酒的數量欄沒有固定 Header
        # 數量在「商品名稱」右邊第一欄
        # ====================================================

        qty_idx = (
            product_name_idx
            + 1
        )


        if qty_idx >= raw.shape[1]:

            raise ValueError(
                f"Template 4｜{sheet_name} 找不到數量欄位。"
            )


        # ====================================================
        # 8. Process Data Rows
        # ====================================================

        for row_idx in range(
            header_row + 1,
            len(raw),
        ):

            row = raw.iloc[
                row_idx
            ]


            # ------------------------------------------------
            # Product Code
            # ------------------------------------------------

            raw_product_code = ""

            if (
                product_code_idx
                < len(row)
            ):

                raw_product_code = norm_text(
                    row.iloc[
                        product_code_idx
                    ]
                )


            # ------------------------------------------------
            # SKU Name
            # ------------------------------------------------

            raw_sku = ""

            if (
                product_name_idx
                < len(row)
            ):

                raw_sku = norm_text(
                    row.iloc[
                        product_name_idx
                    ]
                )


            # ------------------------------------------------
            # Quantity
            # ------------------------------------------------

            qty_value = pd.NA

            if qty_idx < len(row):

                qty_value = pd.to_numeric(
                    row.iloc[
                        qty_idx
                    ],
                    errors="coerce",
                )


            # =================================================
            # CASE 1
            # Normal Product Row
            #
            # Example:
            # T001 | 黑牌12年700cc | 5
            # =================================================

            if (
                raw_sku != ""
                and
                pd.notna(
                    qty_value
                )
            ):

                records.append(
                    {
                        "SOURCE_FILE":
                            uploaded_file.name,

                        "SOURCE_SHEET":
                            sheet_name,

                        "SOURCE_ROW":
                            row_idx + 1,

                        "SOURCE_INNER_ROW":
                            row_idx + 1,

                        "RAW_SKU":
                            raw_sku,

                        "QTY":
                            qty_value,
                    }
                )


                last_record_index = (
                    len(records)
                    - 1
                )


                continue


            # =================================================
            # CASE 2
            # Wrapped SKU / Continuation Row
            #
            # Example:
            #
            # T020-1 | 蘇格登13年貴腐酒桶(亞 | 23
            # 版)
            #
            # 下一列的「版)」會出現在第一欄
            # =================================================

            is_continuation = (

                raw_product_code != ""

                and

                raw_sku == ""

                and

                pd.isna(
                    qty_value
                )
            )


            if (
                is_continuation
                and
                last_record_index
                is not None
            ):

                continuation_text = (
                    raw_product_code
                )


                # 避免 footer / 無效文字
                if continuation_text not in [
                    "以下空白",
                    "合計",
                    "總計",
                ]:

                    previous_sku = (
                        records[
                            last_record_index
                        ][
                            "RAW_SKU"
                        ]
                    )


                    records[
                        last_record_index
                    ][
                        "RAW_SKU"
                    ] = (
                        previous_sku
                        +
                        continuation_text
                    )


    # ========================================================
    # 9. Validation
    # ========================================================

    if not records:

        raise ValueError(
            "Template 4 找不到有效商品資料。"
        )


    # ========================================================
    # 10. Build DataFrame
    # ========================================================

    data = pd.DataFrame(
        records
    )


    # ========================================================
    # 11. Remove Invalid Rows
    # ========================================================

    data = data[
        data[
            "RAW_SKU"
        ]
        .map(
            norm_text
        )
        .ne("")
    ].copy()


    data = (
        data
        .reset_index(
            drop=True
        )
    )


    # ========================================================
    # 12. Build Standard Output
    # ========================================================

    output = base_records(
        data,
        meta,
        "T4_MAIJIN_MULTI_PAGE",
        uploaded_file.name,
    )


    # ========================================================
    # 13. Audit Fields
    # ========================================================

    output[
        "SOURCE_SHEET"
    ] = data[
        "SOURCE_SHEET"
    ].values


    output[
        "SOURCE_INNER_ROW"
    ] = data[
        "SOURCE_INNER_ROW"
    ].values


    output[
        "SOURCE_ROW"
    ] = data[
        "SOURCE_ROW"
    ].values


    # ========================================================
    # 14. Customer
    # ========================================================

    output[
        "RAW_CUSTOMER"
    ] = meta[
        "FILE_RAWDATA_NAME"
    ]


    output[
        "RAW_ROW_CUSTOMER"
    ] = ""


    # ========================================================
    # 15. Product
    # ========================================================

    output[
        "RAW_SKU"
    ] = data[
        "RAW_SKU"
    ].values


    # ========================================================
    # 16. Quantity
    # ========================================================

    output[
        "QTY"
    ] = pd.to_numeric(
        data[
            "QTY"
        ],
        errors="coerce",
    ).values


    # ========================================================
    # 17. Price
    #
    # 全部後續使用 SKU Mapping RSP
    # ========================================================

    output[
        "UNIT_PRICE"
    ] = pd.NA


    output[
        "TOTAL_PRICE"
    ] = pd.NA


    # ========================================================
    # 18. Optional Raw Product Information
    # ========================================================

    output[
        "RAW_BRAND"
    ] = ""


    output[
        "RAW_SIZE"
    ] = ""


    output[
        "RAW_CATEGORY"
    ] = ""


    # ========================================================
    # 19. Audit
    # ========================================================

    output[
        "SOURCE_QTY_COLUMN"
    ] = (
        "商品名稱右側欄位"
    )


    output[
        "SOURCE_PRICE_COLUMN"
    ] = (
        "RSP_FROM_SKU_MAPPING"
    )


    return output



# ============================================================
# TEMPLATE 5
# POS Standard Table with Header on Row 2
# Example: 康尼克
#
# Header row:
# Excel Row 2
#
# SKU:
# 品項名稱 SKU Name
#
# QTY:
# 銷量 Quantity
#
# Brand:
# 品牌名稱 Brand Name
#
# Size:
# 規格 Size (ml)
#
# Category:
# 品類 Category
#
# Customer:
# From filename
#
# Price:
# Do not use source price
# Final report uses SKU Mapping RSP
# ============================================================

def transform_template_5(
    uploaded_file
):

    meta = parse_filename(
        uploaded_file.name
    )


    suffix = Path(
        uploaded_file.name
    ).suffix.lower()


    # ========================================================
    # Read Source
    # ========================================================

    original_sheet_names = ["CSV"]

    if suffix == ".csv":

        uploaded_file.seek(0)

        sheets = {
            "CSV":
                read_csv_flexible(
                    uploaded_file,
                    header=None,
                )
        }


    else:

        sheets = read_excel_all_sheets(
            uploaded_file,
            header=None,
        )


        # ====================================================
        # TEMPLATE 5 MONTH-TAB PROTECTION
        #
        # Example:
        #
        # filename:
        # 2233_31011044_202610_31011044_承合(南豐).xlsx
        #
        # sheets:
        # 2026 10
        # 2026 09
        # 2026 08
        #
        # → only keep 2026 10
        # ====================================================

        # FIX #12: 錯誤訊息用
        original_sheet_names = list(
            sheets.keys()
        )

        sheets = select_target_month_sheets(
            sheets,
            meta,
        )


    frames = []


    # ========================================================
    # Process valid Template 5 sheets
    # ========================================================

    for (
        sheet_name,
        raw
    ) in sheets.items():

        if (
            raw is None
            or
            raw.empty
        ):

            continue


        raw = (
            raw
            .dropna(
                how="all"
            )
            .reset_index(
                drop=True
            )
        )


        if raw.empty:

            continue


        # ====================================================
        # Find Template 5 header
        # ====================================================

        header_row = find_header_row(
            raw,
            required_fields=[
                "SKU",
                "QTY",
            ],
            max_rows=30,
        )


        if header_row is None:

            continue


        df = build_dataframe_from_header(
            raw,
            header_row,
        )


        if df.empty:

            continue


        # ====================================================
        # Required columns
        # ====================================================

        sku_col = first_matching_column(
            df,
            STANDARD_HEADER_MAPPING[
                "SKU"
            ],
        )


        qty_col = first_matching_column(
            df,
            STANDARD_HEADER_MAPPING[
                "QTY"
            ],
        )


        if (
            sku_col is None
            or
            qty_col is None
        ):

            continue


        # ====================================================
        # Sheet must contain real SKU + QTY data
        # ====================================================

        if not has_valid_sku_qty_data(
            df,
            sku_col,
            qty_col,
        ):

            continue


        # ====================================================
        # Optional columns
        # ====================================================

        brand_col = first_matching_column(
            df,
            STANDARD_HEADER_MAPPING[
                "BRAND"
            ],
        )


        size_col = first_matching_column(
            df,
            STANDARD_HEADER_MAPPING[
                "SIZE"
            ],
        )


        category_col = first_matching_column(
            df,
            STANDARD_HEADER_MAPPING[
                "CATEGORY"
            ],
        )


        # ====================================================
        # Build temporary standardized data
        # ====================================================

        # FIX #10: 先建立 index，否則純量 sheet_name 會變成 NaN
        temp = pd.DataFrame(
            index=df.index
        )


        temp[
            "SOURCE_SHEET"
        ] = sheet_name


        temp[
            "SOURCE_INNER_ROW"
        ] = range(
            header_row + 2,
            header_row + 2 + len(df),
        )


        temp[
            "RAW_SKU"
        ] = (
            df[
                sku_col
            ]
            .map(
                norm_text
            )
        )


        temp[
            "QTY"
        ] = numeric(
            df[
                qty_col
            ]
        )


        temp[
            "RAW_BRAND"
        ] = (
            df[
                brand_col
            ]
            .map(
                norm_text
            )
            if brand_col is not None
            else ""
        )


        temp[
            "RAW_SIZE"
        ] = (
            df[
                size_col
            ]
            .map(
                norm_text
            )
            if size_col is not None
            else ""
        )


        temp[
            "RAW_CATEGORY"
        ] = (
            df[
                category_col
            ]
            .map(
                norm_text
            )
            if category_col is not None
            else ""
        )


        # ====================================================
        # Keep SKU rows
        #
        # Do NOT remove invalid QTY here.
        # Once sheet is valid, preserve SKU rows for audit.
        # ====================================================

        temp = (
            temp[
                temp[
                    "RAW_SKU"
                ].ne("")
            ]
            .copy()
            .reset_index(
                drop=True
            )
        )


        if not temp.empty:

            frames.append(
                temp
            )


    # ========================================================
    # Validation
    # ========================================================

    if not frames:

        raise ValueError(
            "Template 5 找不到有效的 SKU / Quantity 工作表"
            "（若活頁簿有多個月份分頁，只會讀檔名月份那一頁）。"
            + describe_month_tabs(
                original_sheet_names,
                meta,
            )
        )


    # ========================================================
    # Combine
    # ========================================================

    data = pd.concat(
        frames,
        ignore_index=True,
    )


    # ========================================================
    # Standard Output
    # ========================================================

    output = base_records(
        data,
        meta,
        "T5_POS_HEADER_ROW_2",
        uploaded_file.name,
    )


    output[
        "SOURCE_SHEET"
    ] = data[
        "SOURCE_SHEET"
    ].values


    output[
        "SOURCE_INNER_ROW"
    ] = data[
        "SOURCE_INNER_ROW"
    ].values


    output[
        "RAW_CUSTOMER"
    ] = meta[
        "FILE_RAWDATA_NAME"
    ]


    output[
        "RAW_ROW_CUSTOMER"
    ] = ""


    output[
        "RAW_SKU"
    ] = data[
        "RAW_SKU"
    ].values


    output[
        "QTY"
    ] = data[
        "QTY"
    ].values


    output[
        "RAW_BRAND"
    ] = data[
        "RAW_BRAND"
    ].values


    output[
        "RAW_SIZE"
    ] = data[
        "RAW_SIZE"
    ].values


    output[
        "RAW_CATEGORY"
    ] = data[
        "RAW_CATEGORY"
    ].values


    # ========================================================
    # Price
    # Final report uses SKU Mapping RSP
    # ========================================================

    output[
        "UNIT_PRICE"
    ] = pd.NA


    output[
        "TOTAL_PRICE"
    ] = pd.NA


    output[
        "SOURCE_QTY_COLUMN"
    ] = "Detected per sheet"


    output[
        "SOURCE_PRICE_COLUMN"
    ] = "RSP_FROM_SKU_MAPPING"


    return output

# ============================================================
# TEMPLATE 6
# No-header Transaction Detail
# ============================================================
# TEMPLATE 6
# 松賀
#
# Supports TWO no-header structures
#
# ------------------------------------------------------------
# Legacy Format
#
# 0 日期
# 1 客戶號碼
# 2 客戶名稱
# 3 商品號碼
# 4 商品名稱
# 5 單價
# 6 數量
# 7 小計
#
# ------------------------------------------------------------
# New Format
#
# 0 Item / Barcode-like code
# 1 SKU Name
# 2 Source Unit Price
# 3 QTY
#
# IMPORTANT:
# Item Code is NOT used for SKU Mapping.
# Final price still comes from SKU Mapping RSP.
# ============================================================

def transform_template_6(uploaded_file):

    # ========================================================
    # 1. Filename Metadata
    # ========================================================

    meta = parse_filename(
        uploaded_file.name
    )


    # ========================================================
    # 2. Read XLS / XLSX
    # ========================================================

    uploaded_file.seek(0)

    suffix = Path(
        uploaded_file.name
    ).suffix.lower()


    if suffix == ".xls":

        df = pd.read_excel(
            uploaded_file,
            sheet_name=0,
            header=None,
            engine="xlrd",
        )

    else:

        df = pd.read_excel(
            uploaded_file,
            sheet_name=0,
            header=None,
        )


    df = (
        df
        .dropna(
            how="all"
        )
        .reset_index(
            drop=True
        )
    )


    if df.empty:

        raise ValueError(
            "Template 6｜松賀檔案沒有資料。"
        )


    # ========================================================
    # 3. Detect 松賀 Structure
    # ========================================================

    column_count = df.shape[1]


    # --------------------------------------------------------
    # Legacy format
    # --------------------------------------------------------

    if column_count >= 8:

        structure_type = (
            "LEGACY_8_COLUMN"
        )


    # --------------------------------------------------------
    # New format
    # --------------------------------------------------------

    elif column_count == 4:

        structure_type = (
            "NEW_4_COLUMN"
        )


    else:

        raise ValueError(
            "Template 6｜松賀欄位結構無法辨識。 "
            f"Detected Columns={column_count}"
        )


    # ========================================================
    # 4A. Legacy 松賀
    # ========================================================

    if structure_type == "LEGACY_8_COLUMN":

        DATE_COL = 0
        CUSTOMER_NO_COL = 1
        CUSTOMER_NAME_COL = 2

        SKU_COL = 4

        UNIT_PRICE_COL = 5
        QTY_COL = 6
        TOTAL_PRICE_COL = 7


        raw_sku = (
            df.iloc[
                :,
                SKU_COL
            ]
            .map(
                norm_text
            )
        )


        qty = numeric(
            df.iloc[
                :,
                QTY_COL
            ]
        )


        valid = (
            raw_sku.ne("")
        )


        filtered = (
            df.loc[
                valid
            ]
            .copy()
            .reset_index(
                drop=False
            )
        )


        raw_sku = (
            raw_sku.loc[
                valid
            ]
            .reset_index(
                drop=True
            )
        )


        qty = (
            qty.loc[
                valid
            ]
            .reset_index(
                drop=True
            )
        )


        output = base_records(
            filtered,
            meta,
            "T6_SONGHE_LEGACY",
            uploaded_file.name,
        )


        # Original Excel row
        output[
            "SOURCE_ROW"
        ] = (
            filtered[
                "index"
            ]
            + 1
        ).values


        output[
            "SOURCE_SHEET"
        ] = "Sheet1"


        output[
            "RAW_CUSTOMER"
        ] = meta[
            "FILE_RAWDATA_NAME"
        ]


        output[
            "RAW_ROW_CUSTOMER"
        ] = (
            filtered.iloc[
                :,
                CUSTOMER_NAME_COL + 1
            ]
            .map(
                norm_text
            )
            .values
        )


        output[
            "RAW_CUSTOMER_NO"
        ] = (
            filtered.iloc[
                :,
                CUSTOMER_NO_COL + 1
            ]
            .map(
                norm_text
            )
            .values
        )


        output[
            "RAW_SKU"
        ] = raw_sku.values


        output[
            "QTY"
        ] = qty.values


        output[
            "RAW_TRANSACTION_DATE"
        ] = (
            filtered.iloc[
                :,
                DATE_COL + 1
            ]
            .map(
                norm_text
            )
            .values
        )


        # Source prices only for audit
        output[
            "RAW_UNIT_PRICE"
        ] = numeric(
            filtered.iloc[
                :,
                UNIT_PRICE_COL + 1
            ]
        ).values


        output[
            "RAW_TOTAL_PRICE"
        ] = numeric(
            filtered.iloc[
                :,
                TOTAL_PRICE_COL + 1
            ]
        ).values


        # Final Report does NOT use source price
        output[
            "UNIT_PRICE"
        ] = pd.NA


        output[
            "TOTAL_PRICE"
        ] = pd.NA


        output[
            "SOURCE_QTY_COLUMN"
        ] = "Legacy Column G"


        output[
            "SOURCE_PRICE_COLUMN"
        ] = "RSP_FROM_SKU_MAPPING"


        output[
            "SOURCE_STRUCTURE"
        ] = structure_type


        return output


    # ========================================================
    # 4B. New 松賀
    # ========================================================

    elif structure_type == "NEW_4_COLUMN":

        # ----------------------------------------------------
        # New Structure
        #
        # A = Item ID / Barcode-like code
        # B = SKU
        # C = Source Unit Price
        # D = QTY
        #
        # Item ID is intentionally ignored.
        # ----------------------------------------------------

        SKU_COL = 1
        UNIT_PRICE_COL = 2
        QTY_COL = 3


        # ====================================================
        # SKU
        # ====================================================

        raw_sku = (
            df.iloc[
                :,
                SKU_COL
            ]
            .map(
                norm_text
            )
        )


        # ====================================================
        # Quantity
        # ====================================================

        qty = numeric(
            df.iloc[
                :,
                QTY_COL
            ]
        )


        # ====================================================
        # Source Unit Price
        #
        # IMPORTANT:
        # Do NOT use quantity_numeric logic here if it blocks
        # long numeric values.
        # ====================================================

        raw_unit_price = pd.to_numeric(
            df.iloc[
                :,
                UNIT_PRICE_COL
            ]
            .astype(str)
            .str.replace(
                ",",
                "",
                regex=False,
            )
            .str.strip(),
            errors="coerce",
        )


        # ====================================================
        # Validation
        #
        # Do NOT require Item Code.
        # SKU + QTY are enough.
        # ====================================================

        valid = (
            raw_sku.ne("")
            &
            qty.notna()
        )


        filtered = (
            df.loc[
                valid
            ]
            .copy()
            .reset_index(
                drop=False
            )
        )


        raw_sku = (
            raw_sku.loc[
                valid
            ]
            .reset_index(
                drop=True
            )
        )


        qty = (
            qty.loc[
                valid
            ]
            .reset_index(
                drop=True
            )
        )


        raw_unit_price = (
            raw_unit_price.loc[
                valid
            ]
            .reset_index(
                drop=True
            )
        )


        if filtered.empty:

            raise ValueError(
                "Template 6｜新版松賀找不到有效 SKU / QTY。"
            )


        # ====================================================
        # Standard Output
        # ====================================================

        output = base_records(
            filtered,
            meta,
            "T6_SONGHE_NEW",
            uploaded_file.name,
        )


        # Preserve actual original Excel row number
        output[
            "SOURCE_ROW"
        ] = (
            filtered[
                "index"
            ]
            + 1
        ).values


        output[
            "SOURCE_SHEET"
        ] = "Sheet1"


        # ====================================================
        # Customer
        #
        # New file has no row-level customer.
        # Therefore customer comes from filename metadata.
        # ====================================================

        output[
            "RAW_CUSTOMER"
        ] = meta[
            "FILE_RAWDATA_NAME"
        ]


        output[
            "RAW_ROW_CUSTOMER"
        ] = ""


        # ====================================================
        # SKU
        # ====================================================

        output[
            "RAW_SKU"
        ] = raw_sku.values


        # ====================================================
        # QTY
        # ====================================================

        output[
            "QTY"
        ] = qty.values


        # ====================================================
        # Source Price Audit
        #
        # Source price is retained ONLY for audit.
        # Final Report still uses Mapping RSP.
        # ====================================================

        output[
            "RAW_UNIT_PRICE"
        ] = raw_unit_price.values


        output[
            "UNIT_PRICE"
        ] = pd.NA


        output[
            "TOTAL_PRICE"
        ] = pd.NA


        # ====================================================
        # Audit
        # ====================================================

        output[
            "SOURCE_QTY_COLUMN"
        ] = "Column D"


        output[
            "SOURCE_PRICE_COLUMN"
        ] = "RSP_FROM_SKU_MAPPING"


        output[
            "SOURCE_STRUCTURE"
        ] = structure_type


        return output

# ============================================================
# TEMPLATE 7
# Generic SKU + QTY Transaction Detail
# ============================================================

def transform_template_7(uploaded_file):

    meta = parse_filename(
        uploaded_file.name
    )

    suffix = Path(
        uploaded_file.name
    ).suffix.lower()

    if suffix == ".csv":
        uploaded_file.seek(0)
        sheets = {
            "CSV": read_csv_flexible(
                uploaded_file,
                header=None,
            )
        }
    else:
        sheets = read_excel_all_sheets(
            uploaded_file,
            header=None,
        )

        # FIX #9: 月份分頁保護
        sheets = select_target_month_sheets(
            sheets,
            meta,
        )

    frames = []

    for sheet_name, raw in sheets.items():

        if raw is None or raw.empty:
            continue

        raw = raw.dropna(how="all").copy()

        if raw.empty:
            continue

        header_row = find_header_row(
            raw,
            required_fields=[
                "SKU",
                "QTY",
            ],
            max_rows=40,
        )

        if header_row is None:
            continue

        df = build_dataframe_from_header(
            raw,
            header_row,
        )

        if df.empty:
            continue

        sku_col = first_matching_column(
            df,
            STANDARD_HEADER_MAPPING["SKU"],
        )

        qty_col = first_matching_column(
            df,
            STANDARD_HEADER_MAPPING["QTY"],
        )

        if sku_col is None or qty_col is None:
            continue

        if not has_valid_sku_qty_data(
            df,
            sku_col,
            qty_col,
        ):
            continue

        customer_col = first_matching_column(
            df,
            STANDARD_HEADER_MAPPING["CUSTOMER"],
        )

        unit_price_col = first_matching_column(
            df,
            STANDARD_HEADER_MAPPING["UNIT_PRICE"],
        )

        total_price_col = first_matching_column(
            df,
            STANDARD_HEADER_MAPPING["TOTAL_PRICE"],
        )

        brand_col = first_matching_column(
            df,
            STANDARD_HEADER_MAPPING["BRAND"],
        )

        size_col = first_matching_column(
            df,
            STANDARD_HEADER_MAPPING["SIZE"],
        )

        category_col = first_matching_column(
            df,
            STANDARD_HEADER_MAPPING["CATEGORY"],
        )

        raw_sku = df[sku_col].map(norm_text)
        qty = numeric(df[qty_col])

        # Do not filter by unit. Case/box sales are retained for audit.
        valid = raw_sku.ne("")

        source_rows = pd.Series(
            range(
                header_row + 2,
                header_row + 2 + len(df),
            ),
            index=df.index,
        )

        temp = pd.DataFrame({
            "SOURCE_SHEET": sheet_name,
            "SOURCE_ROW": source_rows.loc[valid].values,
            "SOURCE_INNER_ROW": source_rows.loc[valid].values,
            "RAW_SKU": raw_sku.loc[valid].values,
            "QTY": qty.loc[valid].values,
            "RAW_ROW_CUSTOMER": (
                df.loc[valid, customer_col]
                .map(norm_text)
                .values
                if customer_col is not None
                else [""] * int(valid.sum())
            ),
            "RAW_BRAND": (
                df.loc[valid, brand_col]
                .map(norm_text)
                .values
                if brand_col is not None
                else [""] * int(valid.sum())
            ),
            "RAW_SIZE": (
                df.loc[valid, size_col]
                .map(norm_text)
                .values
                if size_col is not None
                else [""] * int(valid.sum())
            ),
            "RAW_CATEGORY": (
                df.loc[valid, category_col]
                .map(norm_text)
                .values
                if category_col is not None
                else [""] * int(valid.sum())
            ),
            "RAW_UNIT_PRICE": (
                numeric(df.loc[valid, unit_price_col]).values
                if unit_price_col is not None
                else [pd.NA] * int(valid.sum())
            ),
            "RAW_TOTAL_PRICE": (
                numeric(df.loc[valid, total_price_col]).values
                if total_price_col is not None
                else [pd.NA] * int(valid.sum())
            ),
            "SOURCE_QTY_COLUMN": qty_col,
        })

        if not temp.empty:
            frames.append(temp)

    if not frames:
        raise ValueError(
            "Template 7 找不到任何包含有效 SKU / QTY 資料的工作表。"
        )

    data = pd.concat(
        frames,
        ignore_index=True,
    )

    output = base_records(
        data,
        meta,
        "T7_TRANSACTION_DETAIL",
        uploaded_file.name,
    )

    output["SOURCE_ROW"] = data["SOURCE_ROW"].values
    output["SOURCE_SHEET"] = data["SOURCE_SHEET"].values
    output["SOURCE_INNER_ROW"] = data["SOURCE_INNER_ROW"].values

    output["RAW_CUSTOMER"] = meta["FILE_RAWDATA_NAME"]
    output["RAW_ROW_CUSTOMER"] = data["RAW_ROW_CUSTOMER"].values
    output["RAW_SKU"] = data["RAW_SKU"].values
    output["QTY"] = data["QTY"].values

    output["RAW_BRAND"] = data["RAW_BRAND"].values
    output["RAW_SIZE"] = data["RAW_SIZE"].values
    output["RAW_CATEGORY"] = data["RAW_CATEGORY"].values

    output["RAW_UNIT_PRICE"] = data["RAW_UNIT_PRICE"].values
    output["RAW_TOTAL_PRICE"] = data["RAW_TOTAL_PRICE"].values

    output["UNIT_PRICE"] = pd.NA
    output["TOTAL_PRICE"] = pd.NA

    output["SOURCE_QTY_COLUMN"] = data["SOURCE_QTY_COLUMN"].values
    output["SOURCE_PRICE_COLUMN"] = "RSP_FROM_SKU_MAPPING"

    return output


# ============================================================
# TEMPLATE 8
# 唯君系列
#
# ROW-LEVEL UNIT / QTY DETECTION
#
# IMPORTANT:
#
# - NO BARCODE
# - Unit column can move between rows
# - QTY column can move between rows
# - Blank columns are skipped automatically
#
# Structure:
#
# [Product Description Area]
#           ↓
#        [UNIT]
#           ↓
#     Blank / Blank
#           ↓
#         [QTY]
#           ↓
#     Blank / Amount
#
# Example:
#
# Row A:
# SKU ... 瓶 | Blank | 19 | Blank | 13110
#
# Row B:
# SKU ... Blank | 瓶 | 1 | Blank | 350
#
# Both rows are supported.
# ============================================================

def transform_template_8(uploaded_file):

    # ========================================================
    # 1. Filename Metadata
    # ========================================================

    meta = parse_filename(
        uploaded_file.name
    )


    # ========================================================
    # 2. Read All Sheets
    # ========================================================

    uploaded_file.seek(0)

    sheets = pd.read_excel(
        uploaded_file,
        sheet_name=None,
        header=None,
    )


    if (
        sheets is None
        or
        not isinstance(
            sheets,
            dict,
        )
        or
        not sheets
    ):

        raise ValueError(
            "Template 8 找不到任何工作表。"
        )


    # ========================================================
    # 3. Settings
    # ========================================================

    UNIT_VALUES = {
        "瓶",
        "罐",
        "支",
        "箱",
        "盒",
        "組",
    }


    # --------------------------------------------------------
    # Common non-product labels
    # --------------------------------------------------------

    INVALID_SKU_KEYS = {

        norm_key("商品名稱"),
        norm_key("商品"),
        norm_key("品名"),
        norm_key("品項名稱"),
        norm_key("產品名稱"),
        norm_key("產品品名"),
        norm_key("貨品名稱"),

        norm_key("條碼"),
        norm_key("商品條碼"),
        norm_key("Barcode"),

        norm_key("單位"),
        norm_key("數量"),
        norm_key("銷量"),
        norm_key("金額"),
        norm_key("售價"),
        norm_key("小計"),

        norm_key("合計"),
        norm_key("總計"),
        norm_key("TOTAL"),
        norm_key("以下空白"),
    }


    frames = []


    # ========================================================
    # 4. Helpers
    # ========================================================

    def to_number(value):

        """
        Convert ONE cell to numeric.

        Unlike global numeric(),
        this is intentionally simple and row-level.
        """

        if pd.isna(value):

            return pd.NA


        text = norm_text(
            value
        )


        if not text:

            return pd.NA


        text = (
            text
            .replace(",", "")
            .replace("$", "")
            .replace("NT$", "")
            .replace("NTD", "")
        )


        # Remove quantity units if embedded
        text = re.sub(
            r"(瓶|罐|支|箱|盒|組|包|桶|入|個|PCS|PC)",
            "",
            text,
            flags=re.IGNORECASE,
        )


        text = text.strip()


        # Strict numeric first
        number = pd.to_numeric(
            text,
            errors="coerce",
        )


        if pd.notna(
            number
        ):

            return number


        # Fallback:
        # 26瓶 -> 26
        # 2,408元 -> 2408
        match = re.search(
            r"[-+]?\d*\.?\d+",
            text,
        )


        if match:

            return pd.to_numeric(
                match.group(),
                errors="coerce",
            )


        return pd.NA


    # ========================================================

    def is_numeric_only(value):

        """
        Check whether cell is essentially numeric.
        Used to prevent numbers from entering RAW_SKU.
        """

        value_num = to_number(
            value
        )


        if pd.isna(
            value_num
        ):

            return False


        text = norm_text(
            value
        )


        cleaned = (
            text
            .replace(",", "")
            .replace("$", "")
            .strip()
        )


        return bool(
            re.fullmatch(
                r"[-+]?\d*\.?\d+",
                cleaned,
            )
        )


    # ========================================================

    def find_unit_in_row(row):

        """
        Find actual unit position in THIS row.

        Unit position is NOT assumed to be fixed.
        """

        for col_idx in range(
            len(row)
        ):

            value = norm_text(
                row.iloc[
                    col_idx
                ]
            )


            if value in UNIT_VALUES:

                return (
                    col_idx,
                    value,
                )


        return (
            None,
            "",
        )


    # ========================================================

    def find_qty_after_unit(
        row,
        unit_col,
    ):

        """
        Starting immediately after UNIT:

        - skip Blank
        - skip text
        - first valid numeric cell = QTY
        """

        for col_idx in range(
            unit_col + 1,
            len(row),
        ):

            raw_value = (
                row.iloc[
                    col_idx
                ]
            )


            # -----------------------------------------------
            # Blank
            # -----------------------------------------------

            if pd.isna(
                raw_value
            ):

                continue


            text = norm_text(
                raw_value
            )


            if not text:

                continue


            # -----------------------------------------------
            # Numeric
            # -----------------------------------------------

            qty_value = to_number(
                raw_value
            )


            if pd.isna(
                qty_value
            ):

                continue


            # -----------------------------------------------
            # Extra QTY sanity check
            #
            # Avoid obvious giant numbers accidentally
            # becoming QTY.
            #
            # This is intentionally generous.
            # -----------------------------------------------

            if abs(
                float(qty_value)
            ) > 100000:

                continue


            return (
                col_idx,
                qty_value,
            )


        return (
            None,
            pd.NA,
        )


    # ========================================================

    def find_amount_after_qty(
        row,
        qty_col,
    ):

        """
        Amount is audit only.

        Search all numeric cells to the right of QTY.
        Use the LAST valid numeric value.
        """

        amount_col = None
        amount_value = pd.NA


        for col_idx in range(
            qty_col + 1,
            len(row),
        ):

            raw_value = (
                row.iloc[
                    col_idx
                ]
            )


            if pd.isna(
                raw_value
            ):

                continue


            text = norm_text(
                raw_value
            )


            if not text:

                continue


            number = to_number(
                raw_value
            )


            if pd.isna(
                number
            ):

                continue


            amount_col = col_idx
            amount_value = number


        return (
            amount_col,
            amount_value,
        )


    # ========================================================

    def build_sku_before_unit(
        row,
        unit_col,
    ):

        """
        Build SKU from text cells BEFORE UNIT.

        Important:
        - remove blanks
        - remove pure numbers
        - remove known header labels
        - remove units
        - remove adjacent duplicates

        Because 唯君 SKU may span multiple cells.
        """

        parts = []


        for col_idx in range(
            0,
            unit_col,
        ):

            raw_value = (
                row.iloc[
                    col_idx
                ]
            )


            value = norm_text(
                raw_value
            )


            if not value:

                continue


            # -----------------------------------------------
            # Unit
            # -----------------------------------------------

            if value in UNIT_VALUES:

                continue


            # -----------------------------------------------
            # Pure numbers
            #
            # e.g.
            # 700
            # 40
            # 0.4
            # -----------------------------------------------

            if is_numeric_only(
                value
            ):

                continue


            # -----------------------------------------------
            # Header / Summary Labels
            # -----------------------------------------------

            value_key = norm_key(
                value
            )


            if value_key in INVALID_SKU_KEYS:

                continue


            # -----------------------------------------------
            # Skip obvious date-like values
            # -----------------------------------------------

            if re.fullmatch(
                r"\d{4}[-/]\d{1,2}[-/]\d{1,2}",
                value,
            ):

                continue


            parts.append(
                value
            )


        # ====================================================
       # ====================================================
        # Preserve all SKU parts
        #
        # Do NOT automatically remove duplicate text here.
        # Duplicate-looking values may be legitimate source data.
        # ====================================================
        
        sku = norm_text(
            " ".join(
                parts
            )
        )
        
        
        return sku
    # ========================================================
    # 5. Process Every Sheet
    # ========================================================

    for (
        sheet_name,
        raw
    ) in sheets.items():

        # ----------------------------------------------------
        # Validate Sheet
        # ----------------------------------------------------

        if (
            raw is None
            or
            raw.empty
        ):

            continue


        raw = raw.copy()


        records = []


        # ====================================================
        # 6. Process EVERY ROW independently
        # ====================================================

        for row_idx in range(
            len(raw)
        ):

            row = (
                raw.iloc[
                    row_idx
                ]
            )


            # =================================================
            # STEP A
            # Find Unit in THIS row
            # =================================================

            (
                unit_col,
                unit_value,
            ) = find_unit_in_row(
                row
            )


            if unit_col is None:

                continue


            # =================================================
            # STEP B
            # Find QTY AFTER Unit
            # =================================================

            (
                qty_col,
                qty_value,
            ) = find_qty_after_unit(
                row,
                unit_col,
            )


            if (
                qty_col is None
                or
                pd.isna(
                    qty_value
                )
            ):

                continue


            # =================================================
            # STEP C
            # Build SKU BEFORE Unit
            # =================================================

            sku = build_sku_before_unit(
                row,
                unit_col,
            )


            if not sku:

                continue


            # -------------------------------------------------
            # Basic SKU Validation
            # -------------------------------------------------

            sku_key = norm_key(
                sku
            )


            if (
                not sku_key
                or
                sku_key in INVALID_SKU_KEYS
            ):

                continue


            # =================================================
            # STEP D
            # Find Amount after QTY
            # =================================================

            (
                amount_col,
                amount_value,
            ) = find_amount_after_qty(
                row,
                qty_col,
            )


            # =================================================
            # STEP E
            # Save Record
            # =================================================

            records.append({

                # ---------------------------------------------
                # Product
                # ---------------------------------------------

                "RAW_SKU":
                    sku,


                # ---------------------------------------------
                # Quantity
                # ---------------------------------------------

                "QTY":
                    qty_value,


                # ---------------------------------------------
                # Raw Price
                # ---------------------------------------------

                "RAW_TOTAL_PRICE":
                    amount_value,


                # ---------------------------------------------
                # Audit
                # ---------------------------------------------

                "SOURCE_ROW":
                    row_idx + 1,

                "SOURCE_SHEET":
                    sheet_name,

                "SOURCE_UNIT":
                    unit_value,

                "SOURCE_UNIT_COLUMN":
                    unit_col,

                "SOURCE_QTY_COLUMN":
                    qty_col,

                "SOURCE_AMOUNT_COLUMN":
                    (
                        amount_col
                        if amount_col is not None
                        else ""
                    ),

            })


        # ====================================================
        # 7. Sheet Result
        # ====================================================

        if records:

            sheet_df = pd.DataFrame(
                records
            )


            frames.append(
                sheet_df
            )


    # ========================================================
    # 8. Validation
    # ========================================================

    if not frames:

        raise ValueError(
            "Template 8 所有 Sheet 都沒有找到有效的 "
            "SKU / Unit / QTY 資料。"
        )


    # ========================================================
    # 9. Combine All Sheets
    # ========================================================

    data = pd.concat(
        frames,
        ignore_index=True,
        sort=False,
    )


    # ========================================================
    # 10. Clean Data
    # ========================================================

    data[
        "RAW_SKU"
    ] = (
        data[
            "RAW_SKU"
        ]
        .map(
            norm_text
        )
    )


    data[
        "QTY"
    ] = pd.to_numeric(
        data[
            "QTY"
        ],
        errors="coerce",
    )


    data[
        "RAW_TOTAL_PRICE"
    ] = pd.to_numeric(
        data[
            "RAW_TOTAL_PRICE"
        ],
        errors="coerce",
    )


    # ========================================================
    # 11. Final Row Validation
    # ========================================================

    valid = (

        data[
            "RAW_SKU"
        ]
        .ne("")

        &

        data[
            "QTY"
        ]
        .notna()

    )


    data = (
        data.loc[
            valid
        ]
        .reset_index(
            drop=True
        )
    )


    if data.empty:

        raise ValueError(
            "Template 8 找到結構，"
            "但沒有有效的商品 / QTY 資料。"
        )


    # ========================================================
    # 12. Build Standard Output
    # ========================================================

    output = base_records(
        data,
        meta,
        "T8_WEIJUN_ROW_LEVEL",
        uploaded_file.name,
    )


    # ========================================================
    # 13. Source
    # ========================================================

    output[
        "SOURCE_ROW"
    ] = (
        data[
            "SOURCE_ROW"
        ]
        .values
    )


    output[
        "SOURCE_SHEET"
    ] = (
        data[
            "SOURCE_SHEET"
        ]
        .values
    )


    # ========================================================
    # 14. Customer
    # ========================================================

    output[
        "RAW_CUSTOMER"
    ] = (
        meta[
            "FILE_RAWDATA_NAME"
        ]
    )


    output[
        "RAW_ROW_CUSTOMER"
    ] = ""


    # ========================================================
    # 15. Product
    #
    # NO BARCODE
    # ========================================================

    output[
        "RAW_SKU"
    ] = (
        data[
            "RAW_SKU"
        ]
        .values
    )


    # ========================================================
    # 16. Quantity
    # ========================================================

    output[
        "QTY"
    ] = (
        data[
            "QTY"
        ]
        .values
    )


    # ========================================================
    # 17. Raw Amount
    #
    # Audit only
    # ========================================================

    output[
        "RAW_TOTAL_PRICE"
    ] = (
        data[
            "RAW_TOTAL_PRICE"
        ]
        .values
    )


    output[
        "RAW_UNIT_PRICE"
    ] = pd.NA


    # ========================================================
    # 18. Final Price
    #
    # Final Report uses SKU Mapping RSP
    # ========================================================

    output[
        "UNIT_PRICE"
    ] = pd.NA


    output[
        "TOTAL_PRICE"
    ] = pd.NA


    # ========================================================
    # 19. Optional Raw Fields
    # ========================================================

    output[
        "RAW_BRAND"
    ] = ""


    output[
        "RAW_SIZE"
    ] = ""


    output[
        "RAW_CATEGORY"
    ] = ""


    # ========================================================
    # 20. Audit Fields
    # ========================================================

    output[
        "SOURCE_UNIT"
    ] = (
        data[
            "SOURCE_UNIT"
        ]
        .values
    )


    output[
        "SOURCE_UNIT_COLUMN"
    ] = (
        data[
            "SOURCE_UNIT_COLUMN"
        ]
        .values
    )


    output[
        "SOURCE_QTY_COLUMN"
    ] = (
        data[
            "SOURCE_QTY_COLUMN"
        ]
        .values
    )


    output[
        "SOURCE_AMOUNT_COLUMN"
    ] = (
        data[
            "SOURCE_AMOUNT_COLUMN"
        ]
        .values
    )


    output[
        "SOURCE_PRICE_COLUMN"
    ] = (
        "RSP_FROM_SKU_MAPPING"
    )


    # ========================================================
    # 21. Clean attrs
    # ========================================================

    output.attrs = {}


    # ========================================================
    # 22. Final Validation
    # ========================================================

    if output.empty:

        raise ValueError(
            "Template 8 最終沒有有效資料。"
        )


    # ========================================================
    # 23. Return
    # ========================================================

    return output


# ============================================================
# TEMPLATE 9
# New Store Lee / Diageo Net Sales
# Example: 新店李系列
#
# Structure:
#
# Row 1:
# 帝亞吉歐
#
# Row 2:
# 品號 | 品名規格 | 淨銷數量
#
# Mapping:
# 品號     -> structure detection only
# 品名規格 -> RAW_SKU
# 淨銷數量 -> QTY
#
# Customer:
# From filename
#
# Price:
# Final Report uses SKU Mapping RSP
# ============================================================

def transform_template_9(uploaded_file):

    # ========================================================
    # 1. Parse Filename
    # ========================================================

    meta = parse_filename(
        uploaded_file.name
    )

    # FIX #6: 偵測會掃所有工作表，轉換也要讀到同一張工作表
    target_sheet = resolve_target_sheet(
        uploaded_file,
        sheet_has_t9_header,
    )


    # ========================================================
    # 2. Read Raw Excel
    # ========================================================

    uploaded_file.seek(0)

    raw = pd.read_excel(
        uploaded_file,
        sheet_name=target_sheet,
        header=None,
    )


    if raw.empty:

        raise ValueError(
            "Template 9 檔案沒有資料。"
        )


    # ========================================================
    # 3. Find Header Row
    #
    # Expected:
    # 品號 | 品名規格 | 淨銷數量
    #
    # 不 hardcode row 2，
    # 掃描前 20 rows 比較安全
    # ========================================================

    header_row = None


    for i in range(
        min(
            20,
            len(raw),
        )
    ):

        values = [
            norm_text(value)
            for value
            in raw.iloc[i].tolist()
        ]


        has_product_code = any(
            norm_key(value)
            ==
            norm_key("品號")
            for value
            in values
        )


        has_sku = any(
            norm_key(value)
            ==
            norm_key("品名規格")
            for value
            in values
        )


        has_qty = any(
            norm_key(value)
            ==
            norm_key("淨銷數量")
            for value
            in values
        )


        if (
            has_product_code
            and
            has_sku
            and
            has_qty
        ):

            header_row = i
            break


    if header_row is None:

        raise ValueError(
            "Template 9 找不到"
            "「品號 / 品名規格 / 淨銷數量」表頭。"
        )


    # ========================================================
    # 4. Read Again Using Correct Header
    # ========================================================

    uploaded_file.seek(0)

    df = pd.read_excel(
        uploaded_file,
        sheet_name=target_sheet,
        header=header_row,
    )


    df.columns = [
        norm_text(column)
        for column
        in df.columns
    ]


    df = (
        df
        .dropna(
            how="all"
        )
        .reset_index(
            drop=True
        )
    )


    # ========================================================
    # 5. Find Columns
    # ========================================================

    sku_col = first_matching_column(
        df,
        [
            "品名規格",
        ],
    )


    qty_col = first_matching_column(
        df,
        [
            "淨銷數量",
        ],
    )


    # ========================================================
    # 6. Validate Required Columns
    # ========================================================

    if sku_col is None:

        raise ValueError(
            "Template 9 找不到「品名規格」欄位。"
        )


    if qty_col is None:

        raise ValueError(
            "Template 9 找不到「淨銷數量」欄位。"
        )


    # ========================================================
    # 7. Prepare Raw SKU
    # ========================================================

    raw_sku = (
        df[
            sku_col
        ]
        .map(
            norm_text
        )
    )


    # ========================================================
    # 8. Prepare Quantity
    #
    # numeric() should support:
    #
    # 42
    # 2408
    # 2,408
    # 26瓶
    # 2,408瓶
    # ========================================================

    qty = numeric(
        df[
            qty_col
        ]
    )


    # ========================================================
    # 9. Keep Valid Product Rows
    #
    # SKU 有值就保留
    # 不因 QTY 暫時轉換失敗而直接刪掉
    # ========================================================

    valid = (
        raw_sku
        .ne("")
    )


    df = (
        df.loc[
            valid
        ]
        .reset_index(
            drop=True
        )
    )


    raw_sku = (
        raw_sku.loc[
            valid
        ]
        .reset_index(
            drop=True
        )
    )


    qty = (
        qty.loc[
            valid
        ]
        .reset_index(
            drop=True
        )
    )


    # ========================================================
    # 10. Build Standard Output
    # ========================================================

    output = base_records(
        df,
        meta,
        "T9_DIAGEO_NET_SALES",
        uploaded_file.name,
    )


    # ========================================================
    # 11. Source Information
    # ========================================================

    output[
        "SOURCE_ROW"
    ] = range(
        header_row + 2,
        header_row + 2 + len(df),
    )


    output[
        "SOURCE_SHEET"
    ] = sheet_label(
        uploaded_file,
        target_sheet,
    )


    # ========================================================
    # 12. Customer
    #
    # From filename:
    #
    # 2172_31032115_202609_31032115_新店李系列.xlsx
    #
    # RAW_CUSTOMER = 新店李系列
    # ========================================================

    output[
        "RAW_CUSTOMER"
    ] = meta[
        "FILE_RAWDATA_NAME"
    ]


    output[
        "RAW_ROW_CUSTOMER"
    ] = ""


    # ========================================================
    # 14. SKU
    # ========================================================

    output[
        "RAW_SKU"
    ] = raw_sku


    # ========================================================
    # 15. Quantity
    # ========================================================

    output[
        "QTY"
    ] = qty


    # ========================================================
    # 16. Source Quantity
    #
    # Audit 用：
    # 保留原本 Excel 的值
    # ========================================================

    output[
        "RAW_QTY"
    ] = (
        df[
            qty_col
        ]
        .astype(str)
    )


    # ========================================================
    # 17. Price
    #
    # Template 9 沒有價格欄
    #
    # Final Report:
    #
    # 單價 = RSP
    # 總價 = QTY * RSP
    # 建議售價 = RSP
    # ========================================================

    output[
        "UNIT_PRICE"
    ] = pd.NA


    output[
        "TOTAL_PRICE"
    ] = pd.NA


    output[
        "RAW_UNIT_PRICE"
    ] = pd.NA


    output[
        "RAW_TOTAL_PRICE"
    ] = pd.NA


    # ========================================================
    # 18. Optional Raw Fields
    # ========================================================

    output[
        "RAW_BRAND"
    ] = ""


    output[
        "RAW_SIZE"
    ] = ""


    output[
        "RAW_CATEGORY"
    ] = ""


    # ========================================================
    # 19. Audit
    # ========================================================

    output[
        "SOURCE_QTY_COLUMN"
    ] = qty_col


    output[
        "SOURCE_PRICE_COLUMN"
    ] = (
        "RSP_FROM_SKU_MAPPING"
    )


    # ========================================================
    # 20. Return
    # ========================================================

    return output



# ============================================================
# TEMPLATE 10
# No Header - Fixed Two Columns
#
# Example:
# 名酒集系列
#
# Column 1 -> 商品 / SKU
# Column 2 -> 數量 / QTY
#
# NO HEADER
#
# Customer:
# From filename
#
# Price:
# Final Report uses SKU Mapping RSP
# ============================================================

def transform_template_10(uploaded_file):

    # ========================================================
    # 1. Parse Filename
    # ========================================================

    meta = parse_filename(
        uploaded_file.name
    )


    # ========================================================
    # 2. Read File
    # ========================================================

    uploaded_file.seek(0)

    suffix = Path(
        uploaded_file.name
    ).suffix.lower()


    if suffix == ".xls":

        df = pd.read_excel(
            uploaded_file,
            sheet_name=0,
            header=None,
            engine="xlrd",
        )

    else:

        df = pd.read_excel(
            uploaded_file,
            sheet_name=0,
            header=None,
        )


    # ========================================================
    # 3. Remove Empty Rows / Columns
    # ========================================================

    df = (
        df
        .dropna(
            how="all"
        )
        .dropna(
            axis=1,
            how="all",
        )
        .reset_index(
            drop=True
        )
    )


    if df.empty:

        raise ValueError(
            "Template 10 檔案沒有資料。"
        )


    # ========================================================
    # 4. Validate Column Count
    # ========================================================

    if df.shape[1] < 2:

        raise ValueError(
            "Template 10 欄位不足。"
            f" Expected >= 2, Actual={df.shape[1]}"
        )


    # ========================================================
    # 5. Fixed Column Positions
    #
    # Python index:
    #
    # Column 1 -> 0
    # Column 2 -> 1
    # ========================================================

    SKU_COL = 0
    QTY_COL = 1


    # ========================================================
    # 6. SKU
    # ========================================================

    raw_sku = (
        df.iloc[
            :,
            SKU_COL
        ]
        .map(
            norm_text
        )
    )


    # ========================================================
    # 7. Quantity
    #
    # numeric() 可處理：
    #
    # 12
    # 1,200
    # 12瓶
    # 1,200瓶
    # ========================================================

    qty = numeric(
        df.iloc[
            :,
            QTY_COL
        ]
    )


    # ========================================================
    # 8. Keep Valid Rows
    #
    # 商品名稱有值才保留
    #
    # 同時排除很明顯不是商品資料的 row
    # ========================================================

    valid = (
        raw_sku
        .ne("")
    )


    df = (
        df.loc[
            valid
        ]
        .reset_index(
            drop=True
        )
    )


    raw_sku = (
        raw_sku.loc[
            valid
        ]
        .reset_index(
            drop=True
        )
    )


    qty = (
        qty.loc[
            valid
        ]
        .reset_index(
            drop=True
        )
    )


    # ========================================================
    # 9. Build Standard Output
    # ========================================================

    output = base_records(
        df,
        meta,
        "T10_NO_HEADER_SKU_QTY",
        uploaded_file.name,
    )


    # ========================================================
    # 10. Source Info
    # ========================================================

    output[
        "SOURCE_ROW"
    ] = range(
        1,
        len(df) + 1,
    )


    output[
        "SOURCE_SHEET"
    ] = "Sheet1"


    # ========================================================
    # 11. Customer
    # ========================================================

    output[
        "RAW_CUSTOMER"
    ] = meta[
        "FILE_RAWDATA_NAME"
    ]


    output[
        "RAW_ROW_CUSTOMER"
    ] = ""


    # ========================================================
    # 12. SKU
    # ========================================================

    output[
        "RAW_SKU"
    ] = raw_sku


    # ========================================================
    # 13. Quantity
    # ========================================================

    output[
        "QTY"
    ] = qty


    # ========================================================
    # 14. Keep Original Quantity for Audit
    # ========================================================

    output[
        "RAW_QTY"
    ] = (
        df.iloc[
            :,
            QTY_COL
        ]
        .astype(str)
    )


    # ========================================================
    # 15. Product Code
    #
    # Template 10 沒有 Product Code
    # ========================================================

    # ========================================================
    # 16. Price
    #
    # Final Report:
    #
    # 單價 = SKU Mapping RSP
    # 總價 = QTY * RSP
    # ========================================================

    output[
        "UNIT_PRICE"
    ] = pd.NA


    output[
        "TOTAL_PRICE"
    ] = pd.NA


    output[
        "RAW_UNIT_PRICE"
    ] = pd.NA


    output[
        "RAW_TOTAL_PRICE"
    ] = pd.NA


    # ========================================================
    # 17. Optional Fields
    # ========================================================

    output[
        "RAW_BRAND"
    ] = ""


    output[
        "RAW_SIZE"
    ] = ""


    output[
        "RAW_CATEGORY"
    ] = ""


    # ========================================================
    # 18. Audit
    # ========================================================

    output[
        "SOURCE_QTY_COLUMN"
    ] = "Column 2"


    output[
        "SOURCE_PRICE_COLUMN"
    ] = (
        "RSP_FROM_SKU_MAPPING"
    )


    # ========================================================
    # 19. Return
    # ========================================================

    return output


# ============================================================
# TEMPLATE 11
# 酒江村系列
#
# 國際條碼 -> structure detection only
# 品牌     -> RAW_SKU
# 數量     -> QTY
# ============================================================

def transform_template_11(uploaded_file):

    meta = parse_filename(
        uploaded_file.name
    )

    # FIX #6: 偵測會掃所有工作表，轉換也要讀到同一張工作表
    target_sheet = resolve_target_sheet(
        uploaded_file,
        sheet_has_t11_header,
    )

    uploaded_file.seek(0)

    df = pd.read_excel(
        uploaded_file,
        sheet_name=target_sheet,
        header=0,
    )

    df.columns = [
        norm_text(c)
        for c in df.columns
    ]

    sku_col = first_matching_column(
        df,
        ["品牌"],
    )

    qty_col = first_matching_column(
        df,
        ["數量"],
    )

    if sku_col is None or qty_col is None:

        raise ValueError(
            "Template 11 找不到「品牌 / 數量」欄位。"
        )

    raw_sku = (
        df[sku_col]
        .map(norm_text)
    )

    qty = numeric(
        df[qty_col]
    )

    valid = (
        raw_sku.ne("")
    )

    df = (
        df.loc[valid]
        .reset_index(drop=True)
    )

    raw_sku = (
        raw_sku.loc[valid]
        .reset_index(drop=True)
    )

    qty = (
        qty.loc[valid]
        .reset_index(drop=True)
    )

    output = base_records(
        df,
        meta,
        "T11_JIUJIANGCUN",
        uploaded_file.name,
    )

    output["SOURCE_ROW"] = range(
        2,
        2 + len(df),
    )

    output["SOURCE_SHEET"] = sheet_label(
        uploaded_file,
        target_sheet,
    )

    output["RAW_CUSTOMER"] = (
        meta["FILE_RAWDATA_NAME"]
    )

    output["RAW_ROW_CUSTOMER"] = ""

    output["RAW_SKU"] = raw_sku
    output["QTY"] = qty

    output["UNIT_PRICE"] = pd.NA
    output["TOTAL_PRICE"] = pd.NA

    output["RAW_BRAND"] = ""
    output["RAW_SIZE"] = ""
    output["RAW_CATEGORY"] = ""

    output["SOURCE_QTY_COLUMN"] = qty_col
    output["SOURCE_PRICE_COLUMN"] = (
        "RSP_FROM_SKU_MAPPING"
    )

    return output

# ============================================================
# TEMPLATE 12
# 廣茂隆 POS Public Format Variant
#
# SKU = 品項名稱 SKU Name
# QTY = 最後一欄 Column J
# ============================================================

def transform_template_12(uploaded_file):

    meta = parse_filename(
        uploaded_file.name
    )

    # FIX #6: 偵測會掃所有工作表，轉換也要讀到同一張工作表
    target_sheet = resolve_target_sheet(
        uploaded_file,
        sheet_has_t12_header,
    )

    uploaded_file.seek(0)

    df = pd.read_excel(
        uploaded_file,
        sheet_name=target_sheet,
        header=0,
    )

    df.columns = [
        norm_text(c)
        for c in df.columns
    ]

    sku_col = first_matching_column(
        df,
        [
            "品項名稱 SKU Name",
            "品項名稱",
        ],
    )

    brand_col = first_matching_column(
        df,
        [
            "品牌名稱 Brand Name",
            "品牌名稱",
        ],
    )

    size_col = first_matching_column(
        df,
        [
            "規格 Size (ml)",
            "規格",
        ],
    )

    category_col = first_matching_column(
        df,
        [
            "品類 Category",
            "品類",
        ],
    )

    if sku_col is None:

        raise ValueError(
            "Template 12 找不到品項名稱。"
        )

    # 最後一欄就是實際 QTY
    qty_col = df.columns[-1]

    raw_sku = (
        df[sku_col]
        .map(norm_text)
    )

    qty = numeric(
        df.iloc[:, -1]
    )

    # 這類公版很多 SKU 是清單但沒有銷量
    # 保留 SKU，但 QTY 沒值者後續仍可 audit
    valid = raw_sku.ne("")

    df = (
        df.loc[valid]
        .reset_index(drop=True)
    )

    raw_sku = (
        raw_sku.loc[valid]
        .reset_index(drop=True)
    )

    qty = (
        qty.loc[valid]
        .reset_index(drop=True)
    )

    output = base_records(
        df,
        meta,
        "T12_POS_BLANK_QTY_HEADER",
        uploaded_file.name,
    )

    output["SOURCE_ROW"] = range(
        2,
        2 + len(df),
    )

    output["SOURCE_SHEET"] = sheet_label(
        uploaded_file,
        target_sheet,
    )

    output["RAW_CUSTOMER"] = (
        meta["FILE_RAWDATA_NAME"]
    )

    output["RAW_ROW_CUSTOMER"] = ""

    output["RAW_SKU"] = raw_sku
    output["QTY"] = qty

    output["RAW_BRAND"] = (
        df[brand_col].map(norm_text)
        if brand_col is not None
        else ""
    )

    output["RAW_SIZE"] = (
        df[size_col].map(norm_text)
        if size_col is not None
        else ""
    )

    output["RAW_CATEGORY"] = (
        df[category_col].map(norm_text)
        if category_col is not None
        else ""
    )

    output["UNIT_PRICE"] = pd.NA
    output["TOTAL_PRICE"] = pd.NA

    output["SOURCE_QTY_COLUMN"] = (
        "LAST_COLUMN"
    )

    output["SOURCE_PRICE_COLUMN"] = (
        "RSP_FROM_SKU_MAPPING"
    )

    return output
    
# ============================================================
# TEMPLATE 13
# 橡木桶
#
# Logic:
# - Product Code = Column A
# - SKU          = Column B
# - QTY          = Current month column
#
# Example:
# filename period = 202609
# → target month = SEP
# → QTY = SEP column
# ============================================================

def transform_template_13(uploaded_file):

    # ========================================================
    # 1. Parse Filename
    # ========================================================

    meta = parse_filename(
        uploaded_file.name
    )

    # FIX #6: 偵測會掃所有工作表，轉換也要讀到同一張工作表
    target_sheet = resolve_target_sheet(
        uploaded_file,
        sheet_has_t13_header,
    )


    # ========================================================
    # 2. Get Target Month From Filename
    # ========================================================

    month_map = {
        1: "JAN",
        2: "FEB",
        3: "MAR",
        4: "APR",
        5: "MAY",
        6: "JUN",
        7: "JUL",
        8: "AUG",
        9: "SEP",
        10: "OCT",
        11: "NOV",
        12: "DEC",
    }


    target_month = pd.to_numeric(
        meta.get(
            "MONTH"
        ),
        errors="coerce",
    )


    if pd.isna(
        target_month
    ):

        raise ValueError(
            "Template 13｜橡木桶 "
            "無法從檔名取得月份。"
        )


    target_month = int(
        target_month
    )


    if (
        target_month
        not in month_map
    ):

        raise ValueError(
            "Template 13｜橡木桶 "
            f"月份不正確：{target_month}"
        )


    target_month_col = (
        month_map[
            target_month
        ]
    )


    # ========================================================
    # 3. Read Excel Raw
    # ========================================================

    uploaded_file.seek(0)

    raw = pd.read_excel(
        uploaded_file,
        sheet_name=target_sheet,
        header=None,
        engine="calamine",
    )


    if raw.empty:

        raise ValueError(
            "Template 13｜橡木桶 "
            "檔案沒有資料。"
        )


    # ========================================================
    # 4. Find Header Row
    #
    # Look for:
    # JAN / FEB / ... / DEC
    #
    # Example actual row:
    #
    # NO. | in | | JAN | FEB | ... | SEP | ...
    # ========================================================

    header_row = None


    month_headers = {
        "JAN",
        "FEB",
        "MAR",
        "APR",
        "MAY",
        "JUN",
        "JUL",
        "AUG",
        "SEP",
        "OCT",
        "NOV",
        "DEC",
    }


    for i in range(
        min(
            30,
            len(raw),
        )
    ):

        values = [
            norm_text(value)
            .upper()

            for value
            in raw.iloc[
                i
            ].tolist()
        ]


        found_months = (
            month_headers
            .intersection(
                set(values)
            )
        )


        # 至少找到 6 個月份欄位
        # 才認為這列是 month header
        if (
            len(
                found_months
            )
            >= 6
        ):

            header_row = i

            break


    if (
        header_row
        is None
    ):

        raise ValueError(
            "Template 13｜橡木桶 "
            "找不到 JAN～DEC 月份 Header。"
        )


    # ========================================================
    # 5. Get Header Values
    # ========================================================

    headers = [
        norm_text(value)
        .upper()

        for value
        in raw.iloc[
            header_row
        ].tolist()
    ]


    # ========================================================
    # 6. Find Target Month Column Index
    # ========================================================

    try:

        qty_col_idx = (
            headers.index(
                target_month_col
            )
        )

    except ValueError:

        raise ValueError(
            "Template 13｜橡木桶 "
            f"找不到當月份欄位："
            f"{target_month_col}"
        )


    # ========================================================
    # 7. Data Starts After Header
    # ========================================================

    df = (
        raw.iloc[
            header_row + 1:
        ]
        .copy()
        .reset_index(
            drop=True
        )
    )


    # ========================================================
    # 8. Fixed Product Columns
    #
    # Column A = Product Code
    # Column B = SKU
    # ========================================================

    raw_product_code = (
        df.iloc[
            :,
            0
        ]
        .map(
            norm_text
        )
    )


    raw_sku = (
        df.iloc[
            :,
            1
        ]
        .map(
            norm_text
        )
    )


    qty = numeric(
        df.iloc[
            :,
            qty_col_idx
        ]
    )


    # ========================================================
    # 9. Valid Product Rows
    #
    # Keep:
    # - Product Code exists
    # - SKU exists
    # - QTY is numeric
    #
    # Remove:
    # - Bootles
    # - TOTAL
    # - blank rows
    # ========================================================

    valid = (
        raw_product_code
        .ne("")
        &
        raw_sku
        .ne("")
        &
        qty
        .notna()
    )


    # Remove non-product rows
    invalid_keywords = [
        "BOOTLES",
        "BOTTLES",
        "TOTAL",
        "NO.",
    ]


    product_code_upper = (
        raw_product_code
        .str
        .upper()
    )


    for keyword in (
        invalid_keywords
    ):

        valid = (
            valid
            &
            ~product_code_upper
            .str
            .startswith(
                keyword
            )
        )


    # ========================================================
    # 10. Apply Filter
    # ========================================================

    df = (
        df.loc[
            valid
        ]
        .reset_index(
            drop=True
        )
    )


    raw_sku = (
        raw_sku.loc[
            valid
        ]
        .reset_index(
            drop=True
        )
    )


    qty = (
        qty.loc[
            valid
        ]
        .reset_index(
            drop=True
        )
    )


    # ========================================================
    # 11. Build Output
    # ========================================================

    output = base_records(
        df,
        meta,
        "T13_OAK_BARREL",
        uploaded_file.name,
    )


    output[
        "RAW_CUSTOMER"
    ] = (
        meta[
            "FILE_RAWDATA_NAME"
        ]
    )


    output[
        "RAW_ROW_CUSTOMER"
    ] = ""


    output[
        "RAW_SKU"
    ] = (
        raw_sku
    )


    output[
        "QTY"
    ] = (
        qty
    )


    # ========================================================
    # 12. Price
    #
    # Final Report uses SKU Mapping RSP
    # ========================================================

    output[
        "UNIT_PRICE"
    ] = pd.NA


    output[
        "TOTAL_PRICE"
    ] = pd.NA


    output[
        "RAW_UNIT_PRICE"
    ] = pd.NA


    output[
        "RAW_TOTAL_PRICE"
    ] = pd.NA


    output[
        "RAW_BRAND"
    ] = ""


    output[
        "RAW_SIZE"
    ] = ""


    output[
        "RAW_CATEGORY"
    ] = ""


    # ========================================================
    # 13. Audit Information
    # ========================================================

    output[
        "SOURCE_QTY_COLUMN"
    ] = (
        target_month_col
    )


    output[
        "SOURCE_PRICE_COLUMN"
    ] = (
        "RSP_FROM_SKU_MAPPING"
    )


    return output


# ============================================================
# TEMPLATE 14
# 美滿商行
#
# Fixed Column Structure:
#
# Column D -> SKU
# Column F -> Quantity
#
# Filter:
# - Remove blank SKU
# - Remove SKU cells starting with "D"
#
# Final Price:
# Use SKU Mapping RSP
# ============================================================

def transform_template_14(uploaded_file):

    # ========================================================
    # 1. Parse Filename
    # ========================================================

    meta = parse_filename(
        uploaded_file.name
    )


    # ========================================================
    # 2. Read XLS
    #
    # No header
    # ========================================================

    uploaded_file.seek(0)

    raw = pd.read_excel(
        uploaded_file,
        sheet_name=0,
        header=None,
        engine="xlrd",
    )


    if raw.empty:

        raise ValueError(
            "Template 14 檔案沒有資料。"
        )


    # ========================================================
    # 3. Validate Column Count
    #
    # Excel:
    #
    # A = index 0
    # B = index 1
    # C = index 2
    # D = index 3 -> SKU
    # E = index 4
    # F = index 5 -> QTY
    # ========================================================

    if raw.shape[1] < 6:

        raise ValueError(
            "Template 14 欄位不足。"
            f"目前只有 {raw.shape[1]} 欄，"
            "至少需要到 F 欄。"
        )


    # ========================================================
    # 4. Fixed Columns
    # ========================================================

    SKU_COL = 3
    QTY_COL = 5


    # ========================================================
    # 5. Read SKU
    # ========================================================

    raw_sku = (
        raw.iloc[
            :,
            SKU_COL
        ]
        .map(
            norm_text
        )
    )


    # ========================================================
    # 6. Read Quantity
    # ========================================================

    qty = numeric(
        raw.iloc[
            :,
            QTY_COL
        ]
    )


    # ========================================================
    # 7. Filter Valid SKU
    #
    # Keep:
    # - non-blank SKU names
    # - normal product names beginning with D
    #   (e.g. DAMORE / DALMORE / DEWAR'S)
    #
    # Remove only D-prefixed internal-code-like values:
    # - D001-00-070-001
    # - D002-12-070-003
    # - D12345
    # - D001/002
    #
    # Important:
    # Do NOT remove every SKU starting with D.
    # ========================================================

    sku_clean = (
        raw_sku
        .fillna("")
        .astype(str)
        .str.strip()
    )

    is_internal_d_code = (
        sku_clean
        .str.upper()
        .str.match(
            r"^D\d[\d\-_/\.]*$",
            na=False,
        )
    )

    valid = (
        sku_clean.ne("")
        &
        ~is_internal_d_code
    )


    # ========================================================
    # 8. Apply Filter
    # ========================================================

    filtered = (
        raw.loc[
            valid
        ]
        .copy()
        .reset_index(
            drop=False
        )
    )


    raw_sku = (
        raw_sku.loc[
            valid
        ]
        .reset_index(
            drop=True
        )
    )


    qty = (
        qty.loc[
            valid
        ]
        .reset_index(
            drop=True
        )
    )


    # ========================================================
    # 9. Keep Original Excel Row Number
    #
    # index 0 -> Excel row 1
    # ========================================================

    source_rows = (
        filtered[
            "index"
        ]
        + 1
    )


    filtered = (
        filtered
        .drop(
            columns=[
                "index",
            ]
        )
        .reset_index(
            drop=True
        )
    )


    # ========================================================
    # 10. Build Standard Output
    # ========================================================

    output = base_records(
        filtered,
        meta,
        "T14_MEIMAN_FIXED_D_F",
        uploaded_file.name,
    )


    # ========================================================
    # 11. Source Information
    # ========================================================

    output[
        "SOURCE_ROW"
    ] = (
        source_rows
        .reset_index(
            drop=True
        )
    )


    output[
        "SOURCE_SHEET"
    ] = "Sheet1"


    # ========================================================
    # 12. Customer
    # ========================================================

    output[
        "RAW_CUSTOMER"
    ] = (
        meta[
            "FILE_RAWDATA_NAME"
        ]
    )


    output[
        "RAW_ROW_CUSTOMER"
    ] = ""


    # ========================================================
    # 13. SKU
    #
    # Excel Column D
    # ========================================================

    output[
        "RAW_SKU"
    ] = raw_sku


    # ========================================================
    # 14. Quantity
    #
    # Excel Column F
    # ========================================================

    output[
        "QTY"
    ] = qty


    # ========================================================
    # 15. Original Quantity
    # ========================================================

    output[
        "RAW_QTY"
    ] = (
        filtered.iloc[
            :,
            QTY_COL
        ]
        .astype(str)
    )


    # ========================================================
    # 16. No Product Code
    #
    # D 開頭的商品代碼已經被排除
    # ========================================================

    # ========================================================
    # 17. Price
    #
    # Final Report uses SKU Mapping RSP
    # ========================================================

    output[
        "UNIT_PRICE"
    ] = pd.NA


    output[
        "TOTAL_PRICE"
    ] = pd.NA


    output[
        "RAW_UNIT_PRICE"
    ] = pd.NA


    output[
        "RAW_TOTAL_PRICE"
    ] = pd.NA


    # ========================================================
    # 18. Optional Raw Fields
    # ========================================================

    output[
        "RAW_BRAND"
    ] = ""


    output[
        "RAW_SIZE"
    ] = ""


    output[
        "RAW_CATEGORY"
    ] = ""


    # ========================================================
    # 19. Audit
    # ========================================================

    output[
        "SOURCE_QTY_COLUMN"
    ] = "F"


    output[
        "SOURCE_PRICE_COLUMN"
    ] = (
        "RSP_FROM_SKU_MAPPING"
    )


    # ========================================================
    # 20. Validate Result
    # ========================================================

    if output.empty:

        raise ValueError(
            "Template 14 過濾後沒有有效 SKU 資料。"
        )


    # ========================================================
    # 21. Return
    # ========================================================

    return output


# ============================================================
# TEMPLATE 15
# Multi-sheet SKU / QTY
# Example: 精湛酒藏
# ============================================================

def transform_template_15(uploaded_file):

    meta = parse_filename(
        uploaded_file.name
    )

    uploaded_file.seek(0)

    sheets = pd.read_excel(
        uploaded_file,
        sheet_name=None,
        header=0,
    )

    frames = []

    for (
        sheet_name,
        df
    ) in sheets.items():

        if df.empty:
            continue

        df.columns = [
            norm_text(c)
            for c
            in df.columns
        ]

        sku_col = first_matching_column(
            df,
            [
                "產品名稱",
                "商品名稱",
                "貨品名稱",
                "品項名稱",
                "品名",
            ],
        )

        qty_col = first_matching_column(
            df,
            [
                "銷售量",
                "數量",
                "銷量",
                "Quantity",
                "QTY",
            ],
        )

        if (
            sku_col is None
            or
            qty_col is None
        ):

            continue

        temp = pd.DataFrame()

        temp["RAW_SKU"] = (
            df[sku_col]
            .map(norm_text)
        )

        temp["QTY"] = numeric(
            df[qty_col]
        )

        temp["SOURCE_SHEET"] = (
            sheet_name
        )

        temp["SOURCE_ROW"] = range(
            2,
            2 + len(temp),
        )

        temp = temp[
            temp["RAW_SKU"]
            .ne("")
        ].copy()

        frames.append(
            temp
        )

    if not frames:

        raise ValueError(
            "Template 15 沒有找到可用的 SKU / QTY Sheet。"
        )

    data = pd.concat(
        frames,
        ignore_index=True,
    )

    output = base_records(
        data,
        meta,
        "T15_MULTI_SHEET_SKU_QTY",
        uploaded_file.name,
    )

    output["SOURCE_SHEET"] = (
        data["SOURCE_SHEET"]
    )

    output["SOURCE_ROW"] = (
        data["SOURCE_ROW"]
    )

    output["RAW_CUSTOMER"] = (
        meta["FILE_RAWDATA_NAME"]
    )

    output["RAW_ROW_CUSTOMER"] = ""

    output["RAW_SKU"] = (
        data["RAW_SKU"]
    )

    output["QTY"] = (
        data["QTY"]
    )

    output["UNIT_PRICE"] = pd.NA
    output["TOTAL_PRICE"] = pd.NA

    output["RAW_BRAND"] = ""
    output["RAW_SIZE"] = ""
    output["RAW_CATEGORY"] = ""

    output["SOURCE_QTY_COLUMN"] = (
        "銷售量"
    )

    output["SOURCE_PRICE_COLUMN"] = (
        "RSP_FROM_SKU_MAPPING"
    )

    return output

# ============================================================
# ============================================================
# TEMPLATE 16
# Store Sales Matrix
#
# Rule:
#
# Product Code = 產品編號 / 商品編號 / 品號...
# SKU          = 產品品名 / 商品名稱 / 品名...
# QTY          = SKU column immediately to the RIGHT
#
# Example:
#
# 產品編號 | 產品品名             | 東門店
# F120     | 亞伯樂 雪莉原桶-76桶 | 3
#
# Product code is structure-only and is not exported
# RAW_SKU          = 亞伯樂 雪莉原桶-76桶
# QTY              = 3
#
# Price:
# Final Report uses SKU Mapping RSP
# ============================================================

def transform_template_16(uploaded_file):

    # ========================================================
    # 1. Parse Filename
    # ========================================================

    meta = parse_filename(
        uploaded_file.name
    )

    # FIX #6: 偵測會掃所有工作表，轉換也要讀到同一張工作表
    target_sheet = resolve_target_sheet(
        uploaded_file,
        sheet_has_t16_header,
    )

    suffix = Path(
        uploaded_file.name
    ).suffix.lower()


    # ========================================================
    # 2. Read Raw File
    # ========================================================

    uploaded_file.seek(0)


    if suffix == ".csv":

        raw = read_csv_flexible(
            uploaded_file,
            header=None,
        )


    elif suffix == ".xlsx":

        uploaded_file.seek(0)

        raw = pd.read_excel(
            uploaded_file,
            sheet_name=target_sheet,
            header=None,
            engine="openpyxl",
        )


    elif suffix == ".xls":

        try:

            uploaded_file.seek(0)

            raw = pd.read_excel(
                uploaded_file,
                sheet_name=target_sheet,
                header=None,
                engine="xlrd",
            )

        except Exception:

            uploaded_file.seek(0)

            raw = pd.read_excel(
                uploaded_file,
                sheet_name=target_sheet,
                header=None,
            )


    else:

        raise ValueError(
            f"Template 16 不支援此檔案格式：{suffix}"
        )


    if raw is None:

        raise ValueError(
            "Template 16 讀取結果為 None。"
        )


    if raw.empty:

        raise ValueError(
            "Template 16 檔案沒有資料。"
        )


    # ========================================================
    # 3. Header Aliases
    # ========================================================

    product_code_aliases = [
        "產品編號",
        "產品代號",
        "商品編號",
        "商品代號",
        "商品號碼",
        "貨品編號",
        "貨品代號",
        "貨品號碼",
        "品號",
        "SKU Code",
        "SKU code",
    ]


    product_name_aliases = [
        "產品品名",
        "產品名稱",
        "商品名稱",
        "商品品名",
        "貨品名稱",
        "品項名稱",
        "品名",
        "SKU Name",
        "Product Name",
    ]


    # ========================================================
    # 4. Find Header Row
    #
    # Only need:
    #
    # Product Code
    # +
    # Product Name
    #
    # QTY header does NOT matter.
    # ========================================================

    header_row = None


    for i in range(
        min(
            30,
            len(raw),
        )
    ):

        row_values = [
            norm_text(value)
            for value
            in raw.iloc[i].tolist()
        ]


        normalized_values = [
            norm_key(value)
            for value
            in row_values
            if norm_text(value)
        ]


        has_product_code = any(
            norm_key(alias)
            in normalized_values

            for alias
            in product_code_aliases
        )


        has_product_name = any(
            norm_key(alias)
            in normalized_values

            for alias
            in product_name_aliases
        )


        if (
            has_product_code
            and
            has_product_name
        ):

            header_row = i

            break


    if header_row is None:

        raise ValueError(
            "Template 16 找不到「產品編號 + 產品品名」類型 Header。"
        )


    # ========================================================
    # 5. Read Again Using Correct Header
    # ========================================================

    uploaded_file.seek(0)


    if suffix == ".csv":

        df = read_csv_flexible(
            uploaded_file,
            header=header_row,
        )


    elif suffix == ".xlsx":

        uploaded_file.seek(0)

        df = pd.read_excel(
            uploaded_file,
            sheet_name=target_sheet,
            header=header_row,
            engine="openpyxl",
        )


    elif suffix == ".xls":

        try:

            uploaded_file.seek(0)

            df = pd.read_excel(
                uploaded_file,
                sheet_name=target_sheet,
                header=header_row,
                engine="xlrd",
            )

        except Exception:

            uploaded_file.seek(0)

            df = pd.read_excel(
                uploaded_file,
                sheet_name=target_sheet,
                header=header_row,
            )


    else:

        raise ValueError(
            f"Template 16 不支援此檔案格式：{suffix}"
        )


    if df is None:

        raise ValueError(
            "Template 16 Header 重新讀取結果為 None。"
        )


    # ========================================================
    # 6. Clean Column Names
    # ========================================================

    df.columns = [
        norm_text(column)
        for column
        in df.columns
    ]


    df = (
        df
        .dropna(
            how="all"
        )
        .reset_index(
            drop=True
        )
    )


    if df.empty:

        raise ValueError(
            "Template 16 Header 後沒有資料。"
        )


    # ========================================================
    # 8. Find SKU Column
    # ========================================================

    sku_col = first_matching_column(
        df,
        product_name_aliases,
    )


    if sku_col is None:

        raise ValueError(
            "Template 16 找不到產品品名欄位。"
            f" Available Columns={list(df.columns)}"
        )


    # ========================================================
    # 9. QTY Column
    #
    # IMPORTANT:
    #
    # Do NOT use store name.
    #
    # QTY = column immediately RIGHT of SKU column.
    #
    # Example:
    #
    # 產品編號 | 產品品名 | 東門店
    #
    # SKU index = 1
    # QTY index = 2
    # ========================================================

    columns = list(
        df.columns
    )


    try:

        sku_col_index = columns.index(
            sku_col
        )


    except ValueError:

        raise ValueError(
            "Template 16 無法定位產品品名欄位位置。"
        )


    qty_col_index = (
        sku_col_index
        + 1
    )


    if (
        qty_col_index
        >= len(columns)
    ):

        raise ValueError(
            "Template 16 產品品名右邊沒有欄位，"
            "因此無法取得銷量。"
        )


    qty_col = columns[
        qty_col_index
    ]


    # ========================================================
    # 11. Prepare Raw SKU
    # ========================================================

    raw_sku = (
        df[
            sku_col
        ]
        .map(
            norm_text
        )
    )


    # ========================================================
    # 12. Prepare Quantity
    # ========================================================

    qty = numeric(
        df[
            qty_col
        ]
    )


    # ========================================================
    # 13. Valid Rows
    #
    # Keep:
    #
    # SKU not blank
    # QTY numeric
    # ========================================================

    valid = (
        raw_sku
        .ne("")
        &
        qty
        .notna()
    )


    # ========================================================
    # 14. Remove Obvious Header / Total Rows by SKU text
    #
    # Item Code is intentionally not used as a business key.
    # ========================================================

    sku_key = raw_sku.map(norm_key)

    invalid_sku_keys = {
        norm_key("TOTAL"),
        norm_key("合計"),
        norm_key("總計"),
        norm_key("產品品名"),
        norm_key("產品名稱"),
        norm_key("商品名稱"),
        norm_key("品名"),
    }

    valid = (
        valid
        &
        ~sku_key.isin(invalid_sku_keys)
    )


    # ========================================================
    # 15. Apply Filter
    # ========================================================

    df = (
        df.loc[
            valid
        ]
        .reset_index(
            drop=True
        )
    )


    raw_sku = (
        raw_sku.loc[
            valid
        ]
        .reset_index(
            drop=True
        )
    )


    qty = (
        qty.loc[
            valid
        ]
        .reset_index(
            drop=True
        )
    )


    # ========================================================
    # 16. Validate Final Data
    # ========================================================

    if df.empty:

        raise ValueError(
            "Template 16 已找到產品品名與右側 QTY 欄位，"
            "但沒有可使用的 SKU / QTY 資料。"
            f" SKU Column={sku_col}"
            f"｜QTY Column={qty_col}"
        )


    # ========================================================
    # 17. Build Standard Output
    # ========================================================

    output = base_records(
        df,
        meta,
        "T16_STORE_SALES_MATRIX",
        uploaded_file.name,
    )


    # ========================================================
    # 18. Source Row
    # ========================================================

    output[
        "SOURCE_ROW"
    ] = range(
        header_row + 2,
        header_row + 2 + len(df),
    )


    # ========================================================
    # 19. Customer
    #
    # Still use filename metadata for customer mapping.
    #
    # But it is NOT used for finding QTY anymore.
    # ========================================================

    output[
        "RAW_CUSTOMER"
    ] = meta[
        "FILE_RAWDATA_NAME"
    ]


    output[
        "RAW_ROW_CUSTOMER"
    ] = ""


    # ========================================================
    # 21. SKU
    # ========================================================

    output[
        "RAW_SKU"
    ] = raw_sku


    # ========================================================
    # 22. Quantity
    # ========================================================

    output[
        "QTY"
    ] = qty


    # ========================================================
    # 23. Raw Source Price
    #
    # Not used in Template 16
    # ========================================================

    output[
        "RAW_UNIT_PRICE"
    ] = pd.NA


    output[
        "RAW_TOTAL_PRICE"
    ] = pd.NA


    # ========================================================
    # 24. Final Price
    #
    # Final report uses SKU Mapping RSP
    # ========================================================

    output[
        "UNIT_PRICE"
    ] = pd.NA


    output[
        "TOTAL_PRICE"
    ] = pd.NA


    # ========================================================
    # 25. Optional Raw Fields
    # ========================================================

    output[
        "RAW_BRAND"
    ] = ""


    output[
        "RAW_SIZE"
    ] = ""


    output[
        "RAW_CATEGORY"
    ] = ""


    # ========================================================
    # 26. Audit
    # ========================================================

    output[
        "SOURCE_QTY_COLUMN"
    ] = str(
        qty_col
    )


    output[
        "SOURCE_PRICE_COLUMN"
    ] = (
        "RSP_FROM_SKU_MAPPING"
    )


    # ========================================================
    # 27. Clean attrs
    # ========================================================

    output.attrs = {}


    # ========================================================
    # 28. Return
    # ========================================================

    return output

# ============================================================
# AUTO DETECT TEMPLATE TYPE
#
# MULTI-SHEET SAFE
#
# Priority:
# 1. Strong filename rules
# 2. TXT / CSV
# 3. Specific Excel structures
# 4. T1 / T5 PRT family
# 5. T7 generic SKU+QTY fallback LAST
# ============================================================

def detect_template_type(uploaded_file):

    suffix = Path(uploaded_file.name).suffix.lower()
    filename_text = norm_text(Path(uploaded_file.name).stem)

    # ========================================================
    # 1. Strong filename rules
    # ========================================================

    if suffix == ".xls" and "美滿商行" in filename_text:
        return "TEMPLATE_14"

    if "橡木桶" in filename_text:
        return "TEMPLATE_13"

    if "合歡" in filename_text:
        return "TEMPLATE_16"

    if "唯君" in filename_text:
        return "TEMPLATE_8"

    # Explicit override only. Generic T7 is checked at the end.
    if "匯眾" in filename_text:
        return "TEMPLATE_7"

    # ========================================================
    # 2. TXT
    # ========================================================

    if suffix == ".txt":

        if "駱北" in filename_text:
            return "TEMPLATE_17"

        try:
            uploaded_file.seek(0)
            txt = read_txt_flexible(uploaded_file)
            first_text = "\n".join(txt.splitlines()[:40])

            if (
                "銷退貨明細表" in first_text
                and "貨品名稱" in first_text
                and "數量" in first_text
                and "單位" in first_text
            ):
                return "TEMPLATE_17"
        except Exception:
            pass

        return "UNKNOWN"

    # ========================================================
    # 3. CSV
    # ========================================================

    if suffix == ".csv":

        # NEW: Template 18（表頭換行的 POS 公版 CSV）
        # 一般 CSV 讀取會在這種格式直接失敗，所以要先判斷
        if looks_like_template_18(uploaded_file):
            return "TEMPLATE_18"

        try:
            uploaded_file.seek(0)
            raw = read_csv_flexible(uploaded_file, header=None)
        except Exception:
            return "UNKNOWN"

        if raw is None or raw.empty:
            return "UNKNOWN"

        # ----------------------------------------------------
        # T1: Header on first row
        # ----------------------------------------------------
        try:
            uploaded_file.seek(0)
            df = read_csv_flexible(uploaded_file, header=0)

            sku_col = first_matching_column(
                df,
                STANDARD_HEADER_MAPPING["SKU"],
            )
            qty_col = first_matching_column(
                df,
                STANDARD_HEADER_MAPPING["QTY"],
            )

            if has_valid_sku_qty_data(df, sku_col, qty_col):
                return "TEMPLATE_1"
        except Exception:
            pass

        # ----------------------------------------------------
        # T5: PRT header below first row
        # ----------------------------------------------------
        try:
            if looks_like_template_5(raw):
                header_row = find_header_row(
                    raw,
                    required_fields=["SKU", "QTY"],
                    max_rows=30,
                )

                if header_row is not None and header_row > 0:
                    df = build_dataframe_from_header(raw, header_row)
                    sku_col = first_matching_column(
                        df,
                        STANDARD_HEADER_MAPPING["SKU"],
                    )
                    qty_col = first_matching_column(
                        df,
                        STANDARD_HEADER_MAPPING["QTY"],
                    )

                    if has_valid_sku_qty_data(df, sku_col, qty_col):
                        return "TEMPLATE_5"
        except Exception:
            pass

        # ----------------------------------------------------
        # T7: Generic fallback LAST
        # ----------------------------------------------------
        try:
            header_row = find_header_row(
                raw,
                required_fields=["SKU", "QTY"],
                max_rows=40,
            )

            if header_row is not None:
                df = build_dataframe_from_header(raw, header_row)
                sku_col = first_matching_column(
                    df,
                    STANDARD_HEADER_MAPPING["SKU"],
                )
                qty_col = first_matching_column(
                    df,
                    STANDARD_HEADER_MAPPING["QTY"],
                )

                if has_valid_sku_qty_data(df, sku_col, qty_col):
                    return "TEMPLATE_7"
        except Exception:
            pass

        return "UNKNOWN"

    # ========================================================
    # 4. Excel only below
    # ========================================================

    if suffix not in [".xlsx", ".xls", ".xlsm"]:
        return "UNKNOWN"

    try:
        sheets = read_excel_all_sheets(uploaded_file, header=None)
    except Exception:
        return "UNKNOWN"

    if not isinstance(sheets, dict) or not sheets:
        return "UNKNOWN"

    candidate_sheets = []

    for sheet_name, raw in sheets.items():
        if raw is None or raw.empty:
            continue

        raw_clean = raw.dropna(how="all").copy()

        if raw_clean.empty:
            continue

        candidate_sheets.append((sheet_name, raw_clean))

    if not candidate_sheets:
        return "UNKNOWN"

    # ========================================================
    # 5. T4 - 麥金酒
    # ========================================================
    try:
        for sheet_name, raw in candidate_sheets:
            first_text = " ".join(
                norm_text(value)
                for value in raw.iloc[:20].to_numpy().flatten()
            )

            header_found = False
            for i in range(min(30, len(raw))):
                values = [norm_text(v) for v in raw.iloc[i].tolist()]
                if "商品貨號" in values and "商品名稱" in values:
                    header_found = True
                    break

            if header_found and (
                "麥金酒" in filename_text
                or "麥金酒" in first_text
                or "期間商品銷售統計表" in first_text
            ):
                return "TEMPLATE_4"
    except Exception:
        pass

    # ========================================================
    # 6. T6 - 松賀
    # ========================================================
    try:
        if "松賀" in filename_text:
            for sheet_name, raw in candidate_sheets:
                df = raw.dropna(how="all").reset_index(drop=True)
                if df.empty:
                    continue

                if df.shape[1] >= 8:
                    sku = df.iloc[:, 4].map(norm_text)
                    qty = numeric(df.iloc[:, 6])
                    if (sku.ne("") & qty.notna()).any():
                        return "TEMPLATE_6"

                elif df.shape[1] == 4:
                    sku = df.iloc[:, 1].map(norm_text)
                    price = pd.to_numeric(
                        df.iloc[:, 2].astype(str).str.replace(",", "", regex=False),
                        errors="coerce",
                    )
                    qty = numeric(df.iloc[:, 3])

                    if (
                        sku.ne("").mean() >= 0.80
                        and price.notna().mean() >= 0.70
                        and qty.notna().mean() >= 0.70
                    ):
                        return "TEMPLATE_6"
    except Exception:
        pass

    # ========================================================
    # 7. T9 - 新店李 / Diageo
    # Must be before T3/T1/T7 because it is more specific.
    # ========================================================
    try:
        for sheet_name, raw in candidate_sheets:
            for i in range(min(30, len(raw))):
                values = [
                    norm_key(v)
                    for v in raw.iloc[i].tolist()
                    if norm_text(v)
                ]

                if (
                    norm_key("品號") in values
                    and norm_key("品名規格") in values
                    and norm_key("淨銷數量") in values
                ):
                    return "TEMPLATE_9"
    except Exception:
        pass

    # ========================================================
    # 8. T10 - 名酒集
    # ========================================================
    try:
        if "名酒集" in filename_text:
            for sheet_name, raw in candidate_sheets:
                if raw.shape[1] < 2:
                    continue
                sku = raw.iloc[:, 0].map(norm_text)
                qty = numeric(raw.iloc[:, 1])
                if (sku.ne("") & qty.notna()).any():
                    return "TEMPLATE_10"
    except Exception:
        pass

    # ========================================================
    # 9. T11 - 酒江村
    # ========================================================
    try:
        for sheet_name, raw in candidate_sheets:
            header_row = None

            for i in range(min(10, len(raw))):
                values = [
                    norm_key(v)
                    for v in raw.iloc[i].tolist()
                    if norm_text(v)
                ]

                if (
                    norm_key("國際條碼") in values
                    and norm_key("品牌") in values
                    and norm_key("數量") in values
                ):
                    header_row = i
                    break

            if header_row is None:
                continue

            df = build_dataframe_from_header(raw, header_row)
            sku_col = first_matching_column(df, ["品牌"])
            qty_col = first_matching_column(df, ["數量"])

            if has_valid_sku_qty_data(df, sku_col, qty_col):
                return "TEMPLATE_11"
    except Exception:
        pass

    # ========================================================
    # 10. T12 - 廣茂隆
    # ========================================================
    try:
        if "廣茂隆" in filename_text:
            for sheet_name, raw in candidate_sheets:
                if raw.shape[1] < 10:
                    continue

                first_row = [
                    norm_key(v)
                    for v in raw.iloc[0].tolist()
                    if norm_text(v)
                ]

                has_sku_header = any(
                    norm_key("品項名稱") in value
                    for value in first_row
                )

                if not has_sku_header:
                    continue

                qty = numeric(raw.iloc[1:, 9])
                if qty.notna().any():
                    return "TEMPLATE_12"
    except Exception:
        pass

    # ========================================================
    # 11. T15 - 精湛酒藏
    # ========================================================
    if "精湛酒藏" in filename_text and len(candidate_sheets) > 1:
        return "TEMPLATE_15"

    # ========================================================
    # 12. T2 - 洋酒城
    # 商品代號 + 商品名稱 + 實銷 (same or nearby header rows)
    # ========================================================
    try:
        for sheet_name, raw in candidate_sheets:
            for i in range(min(30, len(raw))):
                values = [norm_text(v) for v in raw.iloc[i].tolist()]

                if not ("商品代號" in values and "商品名稱" in values):
                    continue

                nearby_start = max(0, i - 2)
                nearby_end = min(len(raw), i + 3)
                nearby_text = " ".join(
                    norm_text(v)
                    for v in raw.iloc[nearby_start:nearby_end]
                    .to_numpy()
                    .flatten()
                )

                if "實銷" in nearby_text:
                    return "TEMPLATE_2"
    except Exception:
        pass

    # ========================================================
    # 13. T3A - 國泰 multi-sheet
    #
    # IMPORTANT:
    # - Exact header matching only
    # - 品名規格 + 數量 / 數量2
    # - Must contain actual SKU + numeric QTY data
    # - Returns TEMPLATE_3A directly
    # ========================================================
    try:
        if len(candidate_sheets) > 1:
            for sheet_name, raw in candidate_sheets:
                for i in range(min(15, len(raw))):

                    raw_values = [
                        norm_text(v)
                        for v in raw.iloc[i].tolist()
                    ]

                    value_keys = {
                        norm_key(v)
                        for v in raw_values
                        if norm_text(v)
                    }

                    has_sku = (
                        norm_key("品名規格")
                        in value_keys
                    )

                    has_qty = (
                        norm_key("數量")
                        in value_keys
                        or
                        norm_key("數量2")
                        in value_keys
                    )

                    if not (has_sku and has_qty):
                        continue

                    headers = [
                        norm_text(v)
                        for v in raw.iloc[i].tolist()
                    ]

                    df_check = raw.iloc[i + 1:].copy()
                    df_check.columns = make_unique_headers(headers)  # FIX #8
                    df_check = df_check.dropna(how="all")

                    if df_check.empty:
                        continue

                    sku_col = first_matching_column(
                        df_check,
                        ["品名規格"],
                    )

                    qty_col = first_matching_column(
                        df_check,
                        ["數量2", "數量"],
                    )

                    if has_valid_sku_qty_data(
                        df_check,
                        sku_col,
                        qty_col,
                    ):
                        return "TEMPLATE_3A"

    except Exception:
        pass

    # ========================================================
    # 14. T3B - 加州洋酒
    #
    # IMPORTANT:
    # - Exact header matching only
    # - 貨品名稱 + 數量 / 數 量
    # - Do NOT allow 淨銷數量 to match generic 數量
    # - Must contain actual SKU + numeric QTY data
    # - Returns TEMPLATE_3B directly
    # ========================================================
    try:
        for sheet_name, raw in candidate_sheets:
            for i in range(min(40, len(raw))):

                raw_values = [
                    norm_text(v)
                    for v in raw.iloc[i].tolist()
                ]

                value_keys = {
                    norm_key(v)
                    for v in raw_values
                    if norm_text(v)
                }

                has_product = (
                    norm_key("貨品名稱")
                    in value_keys
                )

                has_qty = (
                    norm_key("數量")
                    in value_keys
                    or
                    norm_key("數 量")
                    in value_keys
                )

                if not (has_product and has_qty):
                    continue

                headers = [
                    norm_text(v)
                    for v in raw.iloc[i].tolist()
                ]

                df_check = raw.iloc[i + 1:].copy()
                df_check.columns = make_unique_headers(headers)  # FIX #8
                df_check = df_check.dropna(how="all")

                if df_check.empty:
                    continue

                sku_col = first_matching_column(
                    df_check,
                    ["貨品名稱"],
                )

                qty_col = first_matching_column(
                    df_check,
                    ["數 量", "數量"],
                )

                if has_valid_sku_qty_data(
                    df_check,
                    sku_col,
                    qty_col,
                ):
                    return "TEMPLATE_3B"

    except Exception:
        pass

    # ========================================================
    # 15. T16 structure fallback
    # ========================================================
    try:
        product_code_aliases = STANDARD_HEADER_MAPPING["PRODUCT_CODE"]
        product_name_aliases = STANDARD_HEADER_MAPPING["SKU"]

        meta = parse_filename(uploaded_file.name)
        target_store = norm_key(meta.get("FILE_RAWDATA_NAME", ""))

        for sheet_name, raw in candidate_sheets:
            for i in range(min(30, len(raw))):
                headers = [
                    norm_text(v)
                    for v in raw.iloc[i].tolist()
                    if norm_text(v)
                ]

                has_code = any(
                    header_matches(actual, alias)
                    for actual in headers
                    for alias in product_code_aliases
                )
                has_name = any(
                    header_matches(actual, alias)
                    for actual in headers
                    for alias in product_name_aliases
                )

                if not (has_code and has_name):
                    continue

                has_normal_qty = any(
                    header_matches(actual, alias)
                    for actual in headers
                    for alias in STANDARD_HEADER_MAPPING["QTY"]
                )

                if has_normal_qty:
                    continue

                store_found = any(
                    target_store
                    and (
                        target_store == norm_key(value)
                        or target_store in norm_key(value)
                        or (
                            norm_key(value)
                            and norm_key(value) in target_store
                        )
                    )
                    for value in headers
                )

                if store_found:
                    return "TEMPLATE_16"
    except Exception:
        pass

    # ========================================================
    # 16. T1 - Standard POS header on FIRST row
    # Must run before T5 / T7.
    # ========================================================
    try:
        for sheet_name, raw in candidate_sheets:
            if raw is None or raw.empty:
                continue

            headers = [
                norm_text(v)
                for v in raw.iloc[0].tolist()
            ]

            df = raw.iloc[1:].copy()
            df.columns = make_unique_headers(headers)  # FIX #8

            sku_col = first_matching_column(
                df,
                STANDARD_HEADER_MAPPING["SKU"],
            )
            qty_col = first_matching_column(
                df,
                STANDARD_HEADER_MAPPING["QTY"],
            )

            if has_valid_sku_qty_data(df, sku_col, qty_col):
                return "TEMPLATE_1"
    except Exception:
        pass

    # ========================================================
    # 17. T5 - PRT header BELOW first row
    # ========================================================
    try:
        for sheet_name, raw in candidate_sheets:
            if not looks_like_template_5(raw):
                continue

            header_row = find_header_row(
                raw,
                required_fields=["SKU", "QTY"],
                max_rows=30,
            )

            if header_row is None or header_row == 0:
                continue

            df = build_dataframe_from_header(raw, header_row)
            sku_col = first_matching_column(
                df,
                STANDARD_HEADER_MAPPING["SKU"],
            )
            qty_col = first_matching_column(
                df,
                STANDARD_HEADER_MAPPING["QTY"],
            )

            if has_valid_sku_qty_data(df, sku_col, qty_col):
                return "TEMPLATE_5"
    except Exception:
        pass

    # ========================================================
    # 18. T7 - Generic SKU+QTY fallback LAST
    # ========================================================
    try:
        for sheet_name, raw in candidate_sheets:
            header_row = find_header_row(
                raw,
                required_fields=["SKU", "QTY"],
                max_rows=40,
            )

            if header_row is None:
                continue

            df = build_dataframe_from_header(raw, header_row)
            sku_col = first_matching_column(
                df,
                STANDARD_HEADER_MAPPING["SKU"],
            )
            qty_col = first_matching_column(
                df,
                STANDARD_HEADER_MAPPING["QTY"],
            )

            if has_valid_sku_qty_data(df, sku_col, qty_col):
                return "TEMPLATE_7"
    except Exception:
        pass

    return "UNKNOWN"


# ============================================================
# FIX #11: Units intentionally excluded from bottle sales
#
# 這些單位的資料列會保留在 detail / audit，
# 但標記 EXCLUDE_REASON，最終報表「品類」= 排除。
# ============================================================

EXCLUDED_UNITS = {
    "箱",
    "罐",
    "條",
    "筆",
}

EXCLUDED_CATEGORY_LABEL = "排除"


# ============================================================
# TEMPLATE 17
# 駱北 TXT Fixed-Width Sales Detail
#
# Source:
# .txt fixed-width report
#
# Expected structure:
#
# 貨單日期 | 貨單編號 | 貨品名稱 | 數量 | 單位 | 售價 | 小計 | ...
#
# Important:
# - Date / document number may be blank on continuation rows
# - Product name + QTY + Unit are the core fields
# - No Item Code is required
# - SKU Mapping uses RAW_SKU only
# ============================================================

def transform_template_17(uploaded_file):

    meta = parse_filename(
        uploaded_file.name
    )


    # ========================================================
    # 1. Read TXT
    # ========================================================

    text = read_txt_flexible(
        uploaded_file
    )

    lines = text.splitlines()


    # ========================================================
    # 2. Row Pattern
    #
    # Examples:
    #
    # 115/10/01 銷貨1151001002 百富14 6.00 瓶 ...
    #
    # continuation:
    #
    #           慕赫12年 6.00 瓶 ...
    #
    # ========================================================

    row_pattern = re.compile(
        r"""
        ^\s*

        (?:
            (?P<date>
                \d{3}/\d{1,2}/\d{1,2}
            )
            \s+
        )?

        (?:
            (?P<document>
                (?:銷貨|退貨)\S+
            )
            \s+
        )?

        (?P<sku>
            .+?
        )

        \s{2,}

        (?P<qty>
            [-+]?
            \d[\d,]*
            (?:\.\d+)?
        )

        \s+

        (?P<unit>
            瓶|
            罐|
            支|
            箱|
            盒|
            組|
            套|
            條|
            個|
            筆|
            入|
            桶
        )

        (?:\s+|$)
        """,
        re.VERBOSE,
    )


    # ========================================================
    # 3. Parse Rows
    # ========================================================

    records = []

    current_date = ""
    current_document = ""


    for line_number, line in enumerate(
        lines,
        start=1,
    ):

        match = row_pattern.search(
            line
        )

        if match is None:
            continue


        parsed_date = norm_text(
            match.group("date")
        )

        parsed_document = norm_text(
            match.group("document")
        )

        raw_sku = norm_text(
            match.group("sku")
        )

        raw_qty = (
            match.group("qty")
        )

        raw_unit = norm_text(
            match.group("unit")
        )


        # ----------------------------------------------------
        # Forward-fill document metadata
        # ----------------------------------------------------

        if parsed_date:
            current_date = parsed_date

        if parsed_document:
            current_document = parsed_document


        # ----------------------------------------------------
        # Basic SKU validation
        # ----------------------------------------------------

        if not raw_sku:
            continue


        invalid_sku_keys = {
            norm_key("貨品名稱"),
            norm_key("數量"),
            norm_key("合計"),
            norm_key("總計"),
            norm_key("小計"),
        }


        if norm_key(raw_sku) in invalid_sku_keys:
            continue


        # ----------------------------------------------------
        # Quantity
        # ----------------------------------------------------

        qty = pd.to_numeric(
            str(raw_qty).replace(
                ",",
                "",
            ),
            errors="coerce",
        )


        if pd.isna(qty):
            continue


        records.append(
            {
                "SOURCE_ROW":
                    line_number,

                "RAW_TRANSACTION_DATE":
                    current_date,

                "RAW_DOCUMENT_NO":
                    current_document,

                "RAW_SKU":
                    raw_sku,

                "QTY":
                    qty,

                "RAW_UNIT":
                    raw_unit,

                # FIX #11: 刻意排除的單位，保留資料列並標記原因
                "EXCLUDE_REASON":
                    (
                        f"單位={raw_unit}（刻意排除）"
                        if raw_unit in EXCLUDED_UNITS
                        else ""
                    ),
            }
        )


    # ========================================================
    # 4. Validation
    # ========================================================

    if not records:

        raise ValueError(
            "Template 17 找不到有效商品資料。"
        )


    data = pd.DataFrame(
        records
    )


    # ========================================================
    # 5. Preserve Parsed Product Rows
    #
    # FIX #11:
    # 箱 / 罐 / 條 / 筆 是刻意排除的單位，
    # 但不在這裡刪除資料列，而是標記 EXCLUDE_REASON：
    # - Audit Detail / Excluded Rows 可以查到被排除的內容
    # - 最終報表「品類」會顯示為「排除」
    # ========================================================

    data = data.reset_index(drop=True)


    # ========================================================
    # 6. Standard Output
    # ========================================================

    output = base_records(
        data,
        meta,
        "T17_LOBEI_TXT",
        uploaded_file.name,
    )


    output[
        "SOURCE_ROW"
    ] = data[
        "SOURCE_ROW"
    ].values


    output[
        "RAW_CUSTOMER"
    ] = meta[
        "FILE_RAWDATA_NAME"
    ]


    output[
        "RAW_ROW_CUSTOMER"
    ] = ""


    output[
        "RAW_SKU"
    ] = data[
        "RAW_SKU"
    ].values


    output[
        "QTY"
    ] = data[
        "QTY"
    ].values


    output[
        "RAW_UNIT"
    ] = data[
        "RAW_UNIT"
    ].values


    output[
        "RAW_TRANSACTION_DATE"
    ] = data[
        "RAW_TRANSACTION_DATE"
    ].values


    output[
        "RAW_DOCUMENT_NO"
    ] = data[
        "RAW_DOCUMENT_NO"
    ].values


    # FIX #11
    output[
        "EXCLUDE_REASON"
    ] = data[
        "EXCLUDE_REASON"
    ].values


    # ========================================================
    # 7. Price
    #
    # Final Report still uses SKU Mapping RSP
    # ========================================================

    output[
        "UNIT_PRICE"
    ] = pd.NA


    output[
        "TOTAL_PRICE"
    ] = pd.NA


    output[
        "SOURCE_QTY_COLUMN"
    ] = (
        "TXT fixed-width quantity"
    )


    output[
        "SOURCE_PRICE_COLUMN"
    ] = (
        "RSP_FROM_SKU_MAPPING"
    )


    return output


# ============================================================
# TEMPLATE 18
# POS 公版 CSV：表頭儲存格換行、沒有加引號
#
# Example: 2227_31000099_202611_31000099_豊棋祥特利中平.csv
#
# Excel 表頭儲存格裡有換行（Alt+Enter），存成 CSV 時沒加引號，
# 一個表頭列被拆成好幾行：
#
#   集團（保樂力加或競品集團）
#   Group (PRT or Competitors) ,FY27 Status,品牌名稱
#   Brand Name,產品Barcode,品項名稱
#   ...
#   Quantity
#   Diageo,,Johnnie Walker,,XR 21,,750ml,,Whisky,3     ← 資料從這裡開始
#
# 做法：
# 1. 以「最常見的欄位數」當作正確欄數
# 2. 從第一行開始把表頭接回來：
#    上一行最後一格 + 下一行第一格 = 同一個儲存格
#    直到欄數 = 正確欄數
# 3. 之後每一行都是資料
#
# 欄位依表頭名稱判斷，不寫死欄位位置。
# 銷量空白的品項列保留（與 Template 5 相同），銷量留空。
# ============================================================

T18_SKU_HEADERS = [
    "品項名稱 SKU Name",
    "SKU Name",
    "品項名稱",
]

T18_QTY_HEADERS = [
    "銷量 Quantity",
    "Quantity",
    "銷量",
]

T18_BRAND_HEADERS = [
    "品牌名稱 Brand Name",
    "Brand Name",
    "品牌名稱",
]

T18_SIZE_HEADERS = [
    "規格 Size (ml)",
    "Size (ml)",
    "規格",
]

T18_CATEGORY_HEADERS = [
    "品類 Category",
    "Category",
    "品類",
]

T18_GROUP_HEADERS = [
    "集團",
    "Group",
]

T18_SKU_CODE_HEADERS = [
    "品項代碼",
    "SKU code",
]

T18_BARCODE_HEADERS = [
    "產品Barcode",
    "Barcode",
]

T18_ENGLISH_NAME_HEADERS = [
    "英文品名",
]


def parse_multiline_header_csv(uploaded_file):
    """
    Returns (headers, data_rows, header_line_count)
    or None when the file is NOT this broken-header format.
    """

    import csv
    from collections import Counter

    raw = uploaded_file.getvalue()

    text = None

    for encoding in [
        "utf-8-sig",
        "utf-8",
        "cp950",
        "big5",
    ]:

        try:
            text = raw.decode(encoding)
            break
        except UnicodeDecodeError:
            continue

    if text is None:
        return None

    lines = text.splitlines()

    while lines and not lines[-1].strip():
        lines.pop()

    if len(lines) < 3:
        return None

    rows = [
        next(csv.reader([line])) if line else []
        for line in lines
    ]

    width, _ = Counter(
        len(row)
        for row in rows
        if row
    ).most_common(1)[0]

    # 第一行已經是完整表頭 → 一般 CSV，交給其他 Template
    if width < 2 or len(rows[0]) >= width:
        return None

    header = list(rows[0])
    line_index = 1

    while len(header) < width and line_index < len(rows):

        next_row = rows[line_index]

        if next_row:
            header[-1] = (
                f"{header[-1].strip()} {next_row[0].strip()}"
            ).strip()
            header += next_row[1:]

        line_index += 1

    if len(header) != width:
        return None

    # 最後一格表頭可能還有換行（例如「銷量」下一行是「Quantity」）：
    # 只有一格的行，接到最後一個表頭
    while (
        line_index < len(rows)
        and len(rows[line_index]) == 1
        and width > 1
    ):
        header[-1] = (
            f"{header[-1].strip()} {rows[line_index][0].strip()}"
        ).strip()
        line_index += 1

    headers = make_unique_headers(
        [norm_text(h) for h in header]
    )

    data_rows = []

    for offset, row in enumerate(rows[line_index:]):

        if not any(str(cell).strip() for cell in row):
            continue

        row = (row + [""] * width)[:width]

        # 第幾行（Excel / 文字編輯器看到的行號）
        data_rows.append(
            (line_index + offset + 1, row)
        )

    return headers, data_rows, line_index


def t18_find_column(columns, primary_headers, fallback_headers=None):

    dummy = pd.DataFrame(columns=columns)

    column = first_matching_column(
        dummy,
        primary_headers,
    )

    if column is None and fallback_headers:
        column = first_matching_column(
            dummy,
            fallback_headers,
        )

    return column


def looks_like_template_18(uploaded_file):

    try:

        uploaded_file.seek(0)

        parsed = parse_multiline_header_csv(
            uploaded_file
        )

    except Exception:
        return False

    finally:
        uploaded_file.seek(0)

    if parsed is None:
        return False

    headers, data_rows, _ = parsed

    sku_col = t18_find_column(headers, T18_SKU_HEADERS)
    qty_col = t18_find_column(headers, T18_QTY_HEADERS)

    return (
        sku_col is not None
        and qty_col is not None
        and len(data_rows) > 0
    )


def transform_template_18(uploaded_file):

    meta = parse_filename(
        uploaded_file.name
    )

    uploaded_file.seek(0)

    parsed = parse_multiline_header_csv(
        uploaded_file
    )

    if parsed is None:
        raise ValueError(
            "Template 18 無法還原表頭（不是表頭換行的 POS 公版 CSV）。"
        )

    headers, data_rows, header_line_count = parsed

    df = pd.DataFrame(
        [row for _, row in data_rows],
        columns=headers,
    )

    line_numbers = [
        line_number
        for line_number, _ in data_rows
    ]

    # --------------------------------------------------------
    # Detect columns by header name
    # --------------------------------------------------------

    sku_col = t18_find_column(headers, T18_SKU_HEADERS, STANDARD_HEADER_MAPPING["SKU"])
    qty_col = t18_find_column(headers, T18_QTY_HEADERS, STANDARD_HEADER_MAPPING["QTY"])

    if sku_col is None or qty_col is None:
        raise ValueError(
            "Template 18 找不到「品項名稱 / 銷量」欄位。"
            f"表頭：{headers}"
        )

    brand_col = t18_find_column(headers, T18_BRAND_HEADERS)
    size_col = t18_find_column(headers, T18_SIZE_HEADERS)
    category_col = t18_find_column(headers, T18_CATEGORY_HEADERS)
    group_col = t18_find_column(headers, T18_GROUP_HEADERS)
    sku_code_col = t18_find_column(headers, T18_SKU_CODE_HEADERS)
    barcode_col = t18_find_column(headers, T18_BARCODE_HEADERS)
    english_col = t18_find_column(headers, T18_ENGLISH_NAME_HEADERS)

    def text_column(column):

        if column is None:
            return pd.Series("", index=df.index)

        return df[column].map(norm_text)

    raw_sku = text_column(sku_col)

    # 中文品名空白時，用英文品名
    english_name = text_column(english_col)

    raw_sku = raw_sku.where(
        raw_sku.ne(""),
        english_name,
    )

    data = pd.DataFrame({
        "SOURCE_INNER_ROW": line_numbers,
        "RAW_SKU": raw_sku.values,
        "QTY": numeric(df[qty_col]).values,
        "RAW_BRAND": text_column(brand_col).values,
        "RAW_SIZE": text_column(size_col).values,
        "RAW_CATEGORY": text_column(category_col).values,
        "RAW_GROUP": text_column(group_col).values,
        "RAW_SKU_CODE": text_column(sku_code_col).values,
        "RAW_BARCODE": text_column(barcode_col).values,
        "RAW_ENGLISH_NAME": english_name.values,
    })

    # 保留有品名的列；銷量空白不刪（與 Template 5 相同）
    data = (
        data[
            data["RAW_SKU"].ne("")
        ]
        .copy()
        .reset_index(drop=True)
    )

    if data.empty:
        raise ValueError(
            "Template 18 找不到任何品項資料。"
        )

    # --------------------------------------------------------
    # Standard Output
    # --------------------------------------------------------

    output = base_records(
        data,
        meta,
        "T18_POS_CSV_MULTILINE_HEADER",
        uploaded_file.name,
    )

    output["SOURCE_SHEET"] = "CSV"
    output["SOURCE_INNER_ROW"] = data["SOURCE_INNER_ROW"].values
    output["SOURCE_ROW"] = data["SOURCE_INNER_ROW"].values

    output["RAW_CUSTOMER"] = meta["FILE_RAWDATA_NAME"]
    output["RAW_ROW_CUSTOMER"] = ""

    for column in [
        "RAW_SKU",
        "QTY",
        "RAW_BRAND",
        "RAW_SIZE",
        "RAW_CATEGORY",
        "RAW_GROUP",
        "RAW_SKU_CODE",
        "RAW_BARCODE",
        "RAW_ENGLISH_NAME",
    ]:
        output[column] = data[column].values

    # Final report uses SKU Mapping RSP
    output["UNIT_PRICE"] = pd.NA
    output["TOTAL_PRICE"] = pd.NA

    output["SOURCE_QTY_COLUMN"] = qty_col
    output["SOURCE_PRICE_COLUMN"] = "RSP_FROM_SKU_MAPPING"

    return output


# ============================================================
# Unified Auto Transformer
# ============================================================

def auto_transform_template(
    uploaded_file,
    template_type=None,
):

    uploaded_file.seek(0)

    if template_type is None:

        template_type = detect_template_type(
            uploaded_file
        )


    # ========================================================
    # TEMPLATE 1
    # ========================================================

    if template_type == "TEMPLATE_1":

        result = transform_template_1(
            uploaded_file
        )

        return (
            result,
            "Template 1｜標準 PRT_POS Template",
        )


    # ========================================================
    # TEMPLATE 2
    # ========================================================

    elif template_type == "TEMPLATE_2":

        uploaded_file.seek(0)

        result = transform_template_2(
            uploaded_file
        )

        return (
            result,
            "Template 2｜月份實銷表",
        )


    # ========================================================
    # TEMPLATE 3A
    # 國泰 multi-sheet
    # ========================================================

    elif template_type == "TEMPLATE_3A":

        uploaded_file.seek(0)

        result = transform_template_3_multisheet(
            uploaded_file
        )

        return (
            result,
            "Template 3A｜品名規格 / 數量多工作表銷售明細",
        )


    # ========================================================
    # TEMPLATE 3B
    # 加州洋酒 sales detail
    # ========================================================

    elif template_type == "TEMPLATE_3B":

        uploaded_file.seek(0)

        result = transform_template_3_salesdetail(
            uploaded_file
        )

        return (
            result,
            "Template 3B｜貨品名稱 / 數量銷貨明細",
        )


    # ========================================================
    # LEGACY TEMPLATE 3 FALLBACK
    #
    # Keep this only for older session state / manual input.
    # New detector no longer returns TEMPLATE_3.
    # ========================================================

    elif template_type == "TEMPLATE_3":

        t3a_error = None

        try:
            uploaded_file.seek(0)
            result = transform_template_3_multisheet(
                uploaded_file
            )
            return (
                result,
                "Template 3A｜品名規格 / 數量多工作表銷售明細",
            )
        except Exception as e:
            t3a_error = e

        try:
            uploaded_file.seek(0)
            result = transform_template_3_salesdetail(
                uploaded_file
            )
            return (
                result,
                "Template 3B｜貨品名稱 / 數量銷貨明細",
            )
        except Exception as t3b_error:
            raise ValueError(
                "Template 3 無法轉換。"
                f" T3A={t3a_error};"
                f" T3B={t3b_error}"
            )


    # ========================================================
    # TEMPLATE 4
    # 麥金酒
    # ========================================================

    elif template_type == "TEMPLATE_4":

        uploaded_file.seek(0)

        result = transform_template_4(
            uploaded_file
        )

        return (
            result,
            "Template 4｜麥金酒期間商品銷售統計表",
        )


    # ========================================================
    # TEMPLATE 5
    # POS 公版 / 康尼克
    # ========================================================

    elif template_type == "TEMPLATE_5":

        uploaded_file.seek(0)

        result = transform_template_5(
            uploaded_file
        )

        return (
            result,
            "Template 5｜POS 公版_HEADER on 2nd row",
        )





    elif template_type == "TEMPLATE_6":
    
        uploaded_file.seek(0)
    
        result = transform_template_6(
            uploaded_file
        )
    
        return (
            result,
            "Template 6｜(松賀) no HEADER",
        )
       



    
    elif template_type == "TEMPLATE_7":
    
        uploaded_file.seek(0)
    
        result = transform_template_7(
            uploaded_file
        )
    
        return (
            result,
            "Template 7｜(七七會社) HEADER on 2nd row",
        )
    


    elif template_type == "TEMPLATE_8":

        uploaded_file.seek(0)
    
        result = transform_template_8(
            uploaded_file
        )
        
        return (
            result,
            "Template 8｜唯君系列",
        )
            

    elif template_type == "TEMPLATE_9":
    
        uploaded_file.seek(0)
    
        result = transform_template_9(
            uploaded_file
        )
    
        return (
            result,
            "Template 9｜新店李淨銷報表",
        )



    elif template_type == "TEMPLATE_10":
    
        uploaded_file.seek(0)
    
        result = transform_template_10(
            uploaded_file
        )
    
        return (
            result,
            "Template 10｜名酒集無表頭 SKU / QTY",
        )


    elif template_type == "TEMPLATE_11":
    
        uploaded_file.seek(0)
    
        result = transform_template_11(
            uploaded_file
        )
    
        return (
            result,
            "Template 11｜酒江村商品銷量",
        )
    
    
    elif template_type == "TEMPLATE_12":
    
        uploaded_file.seek(0)
    
        result = transform_template_12(
            uploaded_file
        )
    
        return (
            result,
            "Template 12｜POS 公版無 QTY Header",
        )

    
    elif template_type == "TEMPLATE_13":

        uploaded_file.seek(0)
    
        result = transform_template_13(
            uploaded_file
        )
    
        return (
            result,
            "Template 13｜橡木桶",
        )
    
    elif template_type == "TEMPLATE_14":
    
        uploaded_file.seek(0)
    
        result = transform_template_14(
            uploaded_file
        )
    
        return (
            result,
            "Template 14｜美滿商行商品彙總",
        )
    
    
    elif template_type == "TEMPLATE_15":
    
        uploaded_file.seek(0)
    
        result = transform_template_15(
            uploaded_file
        )
    
        return (
            result,
            "Template 15｜Multi-sheet SKU / QTY",
        )


    elif template_type == "TEMPLATE_16":

        uploaded_file.seek(0)
    
        result = transform_template_16(
            uploaded_file
        )

        return (
            result,
            "Template 16｜Store Sales Matrix",
        )


    elif template_type == "TEMPLATE_17":

        uploaded_file.seek(0)
    
        result = transform_template_17(
            uploaded_file
        )
    
        return (
            result,
            "Template 17｜駱北 TXT 銷退貨明細",
        )


    elif template_type == "TEMPLATE_18":

        uploaded_file.seek(0)

        result = transform_template_18(
            uploaded_file
        )

        return (
            result,
            "Template 18｜POS 公版 CSV（表頭換行）",
        )
    
    # ========================================================
    # UNKNOWN
    # ========================================================

    else:

        raise ValueError(
            f"無法辨識此檔案的 Template 格式：{template_type}"
        )

# ============================================================
# Mapping Helpers
# ============================================================
def resolve_required(
    df,
    required,
):
    lookup = {
        norm_key(c): c
        for c in df.columns
    }

    resolved = {}
    missing = []

    for required_name in required:
        key = norm_key(
            required_name
        )

        if key in lookup:
            resolved[
                required_name
            ] = lookup[key]
        else:
            missing.append(
                required_name
            )

    return (
        resolved,
        missing,
    )

# ============================================================
# Customer Mapping
# ============================================================
# ============================================================
# CUSTOMER MAPPING PREPARATION
# ============================================================

def prepare_customer_mapping(df):

    resolved, missing = resolve_required(
        df,
        CUSTOMER_REQUIRED,
    )

    if missing:

        raise ValueError(
            "Customer Mapping 缺少欄位："
            + ", ".join(missing)
        )


    mapping = pd.DataFrame({

        column:
            df[source]

        for column, source
        in resolved.items()
    })


    # ========================================================
    # IMPORTANT
    #
    # ID 欄位一定使用 norm_id_key
    # 不要使用 norm_key
    # ========================================================

    mapping["OUTLET_KEY"] = (
        mapping["Outlet No"]
        .map(
            norm_id_key
        )
    )


    mapping["SALES_KEY"] = (
        mapping["Sales ID"]
        .map(
            norm_id_key
        )
    )


    mapping["CONTRACT_KEY"] = (
        mapping["Contract JDE"]
        .map(
            norm_id_key
        )
    )


    # ========================================================
    # Name 欄位才使用 norm_key
    # ========================================================

    mapping["RAWDATA_KEY"] = (
        mapping["Rawdata Name"]
        .map(
            norm_key
        )
    )


    # ========================================================
    # Duplicate Outlet Check
    # ========================================================

    duplicate_outlet = mapping[
        mapping["OUTLET_KEY"].ne("")
        &
        mapping.duplicated(
            subset=[
                "OUTLET_KEY"
            ],
            keep=False,
        )
    ].copy()


    return (
        mapping,
        duplicate_outlet,
    )

# ============================================================
# SKU Mapping
# ============================================================
# ============================================================
# SKU MAPPING
#
# JOIN KEY:
# Template RAW_SKU
#      ↓
# SKU Mapping["SKU Name"]
#
# RETURN:
# Mapping Name
# RSP
# Price Band
# Manufacturer
# Brand
# SIZE
# CATEGORY
# ============================================================
def prepare_sku_mapping(df):

    df = df.copy()

    # --------------------------------------------------------
    # Clean column names
    # --------------------------------------------------------

    df.columns = [
        norm_text(col)
        for col in df.columns
    ]


    # --------------------------------------------------------
    # Find required columns
    # --------------------------------------------------------

    resolved, missing = (
        resolve_required(
            df,
            SKU_REQUIRED,
        )
    )


    if missing:

        raise ValueError(
            "SKU Mapping 缺少欄位："
            + ", ".join(missing)
            + f"\n目前欄位：{list(df.columns)}"
        )


    # --------------------------------------------------------
    # Standardise Mapping DataFrame
    # --------------------------------------------------------

    mapping = pd.DataFrame({

        "Mapping Name":
            df[
                resolved[
                    "Mapping Name"
                ]
            ],

        "RSP":
            df[
                resolved[
                    "RSP"
                ]
            ],

        "Price Band":
            df[
                resolved[
                    "Price Band"
                ]
            ],

        "Manufacturer":
            df[
                resolved[
                    "Manufacturer"
                ]
            ],

        "Brand":
            df[
                resolved[
                    "Brand"
                ]
            ],

        "SKU Name":
            df[
                resolved[
                    "SKU Name"
                ]
            ],

        "SIZE":
            df[
                resolved[
                    "SIZE"
                ]
            ],

        "CATEGORY":
            df[
                resolved[
                    "CATEGORY"
                ]
            ],
    })


    # --------------------------------------------------------
    # IMPORTANT
    #
    # SKU Name is JOIN KEY
    # NOT Mapping Name
    # --------------------------------------------------------

    mapping[
        "SKU_KEY"
    ] = (

        mapping[
            "SKU Name"
        ]

        .map(
            norm_key
        )
    )


    # --------------------------------------------------------
    # Remove blank SKU keys
    # --------------------------------------------------------

    mapping = mapping[
        mapping[
            "SKU_KEY"
        ].ne("")
    ].copy()


    # --------------------------------------------------------
    # Duplicate SKU Name check
    # --------------------------------------------------------

    duplicate_mapping = mapping[
        mapping.duplicated(
            subset=[
                "SKU_KEY"
            ],
            keep=False,
        )
    ].copy()


    # --------------------------------------------------------
    # Mapping table used for join
    #
    # Keep first only prevents duplicate join expansion.
    # Duplicate records remain visible in duplicate report.
    # --------------------------------------------------------

    mapping_for_join = (

        mapping

        .drop_duplicates(
            subset=[
                "SKU_KEY"
            ],
            keep="first",
        )

        .reset_index(
            drop=True
        )
    )


    return (
        mapping_for_join,
        duplicate_mapping,
    )


# ============================================================
# Mapping File Reader
# ============================================================
def read_mapping_file(
    uploaded_file,
    preferred_sheet=None,
):
    suffix = Path(
        uploaded_file.name
    ).suffix.lower()

    if suffix == ".csv":
        return read_csv_flexible(
            uploaded_file,
            header=0,
        )

    uploaded_file.seek(0)

    excel_file = pd.ExcelFile(
        uploaded_file
    )

    if (
        preferred_sheet
        and preferred_sheet in excel_file.sheet_names
    ):
        sheet = preferred_sheet
    else:
        sheet = excel_file.sheet_names[0]

    uploaded_file.seek(0)

    return pd.read_excel(
        uploaded_file,
        sheet_name=sheet,
        header=0,
    )


# ============================================================
# Customer Mapping Join
#
# Priority:
# 1. Outlet No
# 2. Rawdata Name fallback
#
# LEFT JOIN only
# ============================================================
# ============================================================
# CUSTOMER MAPPING JOIN
#
# Priority:
# 1. Outlet No
# 2. Rawdata Name fallback
#
# LEFT JOIN only
# ============================================================

# ============================================================
# CUSTOMER MAPPING JOIN
#
# Priority:
# 1. Outlet No
# 2. Rawdata Name
#
# IMPORTANT:
# ID -> norm_id_key
# Name -> norm_key
# ============================================================

def attach_customer_mapping(
    raw,
    customer_map,
):

    source = raw.copy()


    # ========================================================
    # 1. SOURCE KEYS
    # ========================================================

    source["FILE_OUTLET_KEY"] = (
        source["FILE_OUTLET_NO"]
        .map(
            norm_id_key
        )
    )


    source["FILE_RAWDATA_KEY"] = (
        source["FILE_RAWDATA_NAME"]
        .map(
            norm_key
        )
    )


    # ========================================================
    # 2. FIRST MATCH BY OUTLET NO
    # ========================================================

    by_outlet = (
        customer_map[
            customer_map[
                "OUTLET_KEY"
            ].ne("")
        ]
        .drop_duplicates(
            subset=[
                "OUTLET_KEY"
            ],
            keep="first",
        )
        .copy()
    )


    merged = source.merge(
        by_outlet,
        how="left",
        left_on="FILE_OUTLET_KEY",
        right_on="OUTLET_KEY",
        suffixes=(
            "",
            "_CM",
        ),
    )


    # ========================================================
    # 3. FIND UNMATCHED
    # ========================================================

    unmatched = (
        merged[
            "Outlet No"
        ].isna()
        |
        merged[
            "Outlet No"
        ]
        .map(
            norm_text
        )
        .eq("")
    )


    # ========================================================
    # 4. FALLBACK BY RAWDATA NAME
    # ========================================================

    if unmatched.any():

        by_raw = (
            customer_map[
                customer_map[
                    "RAWDATA_KEY"
                ].ne("")
            ]
            .drop_duplicates(
                subset=[
                    "RAWDATA_KEY"
                ],
                keep="first",
            )
            .copy()
        )


        fallback_source = (
            source.loc[
                unmatched.values
            ]
            .copy()
        )


        fallback = fallback_source.merge(
            by_raw,
            how="left",
            left_on="FILE_RAWDATA_KEY",
            right_on="RAWDATA_KEY",
            suffixes=(
                "",
                "_CM",
            ),
        )


        mapping_columns = (
            CUSTOMER_REQUIRED
            + [
                "OUTLET_KEY",
                "RAWDATA_KEY",
                "SALES_KEY",
                "CONTRACT_KEY",
            ]
        )


        for column in mapping_columns:

            if (
                column in fallback.columns
                and
                column in merged.columns
            ):

                merged.loc[
                    unmatched,
                    column
                ] = fallback[
                    column
                ].values


    # ========================================================
    # 5. MAPPING STATUS
    # ========================================================

    merged[
        "CUSTOMER_MAPPING_STATUS"
    ] = (
        merged[
            "Outlet No"
        ]
        .apply(
            lambda value:
                "MAPPED"
                if norm_text(value)
                else "UNMAPPED"
        )
    )


    # ========================================================
    # 6. RESPONSIBLE SALES
    #
    # FILE_SALES_ID 不再決定負責業務
    #
    # 負責業務一律來自 Customer Mapping：
    #
    # FILE_OUTLET_NO
    #     ↓
    # Customer Mapping - Outlet No
    #     ↓
    # Sales ID / Sales
    #
    # ========================================================

    merged[
        "SUBMISSION_CUSTOMER_ID"
    ] = (
        merged[
            "FILE_OUTLET_NO"
        ]
        .map(
            norm_id_key
        )
    )


    # --------------------------------------------------------
    # Responsible Sales ID
    # --------------------------------------------------------

    merged[
        "RESPONSIBLE_SALES_ID"
    ] = (
        merged[
            "Sales ID"
        ]
        .fillna("")
        .map(
            norm_id_key
        )
    )


    # --------------------------------------------------------
    # Responsible Sales Name
    # --------------------------------------------------------

    merged[
        "RESPONSIBLE_SALES"
    ] = (
        merged[
            "Sales"
        ]
        .fillna("")
        .map(
            norm_text
        )
    )


    # --------------------------------------------------------
    # Responsible Sales Status
    #
    # Customer Mapping 成功
    # 且有 Sales ID
    # 才算成功判定負責業務
    # --------------------------------------------------------

    merged[
        "RESPONSIBLE_SALES_STATUS"
    ] = merged.apply(
        lambda row:
        (
            "MAPPED"
            if (
                row[
                    "CUSTOMER_MAPPING_STATUS"
                ]
                == "MAPPED"
                and
                norm_id_key(
                    row[
                        "Sales ID"
                    ]
                )
                != ""
            )
            else "UNMAPPED"
        ),
        axis=1,
    )


    # ========================================================
    # 7. FILE SALES ID AUDIT
    #
    # 檔名 Sales ID 只保留 Audit
    # 不再影響：
    #
    # - Customer Mapping
    # - Responsible Sales
    # - Submission Status
    # - 業務繳交進度
    #
    # ========================================================

    merged[
        "FILE_SALES_ID_AUDIT"
    ] = (
        merged[
            "FILE_SALES_ID"
        ]
        .fillna("")
        .map(
            norm_id_key
        )
    )


    # ========================================================
    # 8. CONTRACT CHECK
    #
    # Audit only
    #
    # Contract 不再參與 Submission matching
    # ========================================================

    merged[
        "CONTRACT_CHECK"
    ] = merged.apply(
        lambda row:
        (
            "UNMAPPED"
            if (
                row[
                    "CUSTOMER_MAPPING_STATUS"
                ]
                == "UNMAPPED"
            )
            else (
                "MATCH"
                if (
                    norm_id_key(
                        row[
                            "FILE_CONTRACT_JDE"
                        ]
                    )
                    ==
                    norm_id_key(
                        row[
                            "Contract JDE"
                        ]
                    )
                )
                else "MISMATCH"
            )
        ),
        axis=1,
    )


    # ========================================================
    # 9. OUTLET CHECK
    #
    # 這是最重要的 Customer ID Audit
    #
    # FILE_OUTLET_NO
    # vs
    # Customer Mapping Outlet No
    # ========================================================

    merged[
        "OUTLET_CHECK"
    ] = merged.apply(
        lambda row:
        (
            "UNMAPPED"
            if (
                row[
                    "CUSTOMER_MAPPING_STATUS"
                ]
                == "UNMAPPED"
            )
            else (
                "MATCH"
                if (
                    norm_id_key(
                        row[
                            "FILE_OUTLET_NO"
                        ]
                    )
                    ==
                    norm_id_key(
                        row[
                            "Outlet No"
                        ]
                    )
                )
                else "MISMATCH"
            )
        ),
        axis=1,
    )


    # ========================================================
    # 10. RAWDATA NAME CHECK
    #
    # Audit only
    #
    # 因為 Customer Mapping 有 fallback by Rawdata Name
    # 所以不一定要完全一致才能視為成功 Mapping
    # ========================================================

    merged[
        "RAWDATA_NAME_CHECK"
    ] = merged.apply(
        lambda row:
        (
            "UNMAPPED"
            if (
                row[
                    "CUSTOMER_MAPPING_STATUS"
                ]
                == "UNMAPPED"
            )
            else (
                "MATCH"
                if (
                    norm_key(
                        row[
                            "FILE_RAWDATA_NAME"
                        ]
                    )
                    ==
                    norm_key(
                        row[
                            "Rawdata Name"
                        ]
                    )
                )
                else "MISMATCH"
            )
        ),
        axis=1,
    )


    # ========================================================
    # 12. Return
    # ========================================================

    return merged

# ============================================================
# SKU MAPPING JOIN
#
# RAW_SKU
#   ↓
# SKU_KEY
#   ↓
# SKU Mapping["SKU Name"]
#
# IMPORTANT:
# - LEFT JOIN only
# - Never delete source rows
# - Unmapped SKU must remain
# - Duplicate SKU mapping keys are reduced to first match
# ============================================================

def attach_sku_mapping(
    raw,
    sku_map,
):

    # ========================================================
    # 0. Preserve Source
    # ========================================================

    output = raw.copy()


    source_row_count = len(
        output
    )


    # ========================================================
    # 1. Build Source SKU Key
    # ========================================================

    output[
        "SKU_KEY"
    ] = (
        output[
            "RAW_SKU"
        ]
        .fillna("")
        .map(
            norm_key
        )
    )


    # ========================================================
    # 2. Prepare SKU Mapping
    #
    # IMPORTANT:
    # One SKU_KEY must only have ONE mapping row.
    #
    # Otherwise merge may multiply source rows.
    # ========================================================

    sku_lookup = (
        sku_map
        .copy()
    )


    # --------------------------------------------------------
    # Ensure SKU_KEY exists
    # --------------------------------------------------------

    if (
        "SKU_KEY"
        not in sku_lookup.columns
    ):

        sku_lookup[
            "SKU_KEY"
        ] = (
            sku_lookup[
                "SKU Name"
            ]
            .fillna("")
            .map(
                norm_key
            )
        )


    # --------------------------------------------------------
    # Remove blank mapping keys
    # --------------------------------------------------------

    sku_lookup = (
        sku_lookup[
            sku_lookup[
                "SKU_KEY"
            ].ne("")
        ]
        .copy()
    )


    # --------------------------------------------------------
    # Prevent row multiplication
    #
    # First mapping wins.
    # Duplicate report can be handled separately.
    # --------------------------------------------------------

    sku_lookup = (
        sku_lookup
        .drop_duplicates(
            subset=[
                "SKU_KEY"
            ],
            keep="first",
        )
        .copy()
    )


    # ========================================================
    # 3. Select Mapping Columns
    # ========================================================

    mapping_columns = [
        "SKU_KEY",
        "SKU Name",
        "Mapping Name",
        "RSP",
        "Price Band",
        "Manufacturer",
        "Brand",
        "SIZE",
        "CATEGORY",
    ]


    mapping_columns = [
        column
        for column
        in mapping_columns
        if column
        in sku_lookup.columns
    ]


    # ========================================================
    # 4. LEFT JOIN
    #
    # This MUST remain LEFT JOIN.
    #
    # MAPPED:
    # source row + mapping information
    #
    # UNMAPPED:
    # source row remains,
    # mapping columns = NaN
    # ========================================================

    output = output.merge(
        sku_lookup[
            mapping_columns
        ],
        how="left",
        on="SKU_KEY",
        validate="many_to_one",
    )


    # ========================================================
    # 5. Mapping Status
    # ========================================================

    if (
        "Mapping Name"
        in output.columns
    ):

        output[
            "SKU_MAPPING_STATUS"
        ] = (
            output[
                "Mapping Name"
            ]
            .apply(
                lambda value:
                    "MAPPED"
                    if norm_text(value)
                    else "UNMAPPED"
            )
        )


    else:

        output[
            "SKU_MAPPING_STATUS"
        ] = "UNMAPPED"


    # ========================================================
    # 6. Row Count Protection
    #
    # SKU mapping must NEVER delete or multiply rows.
    # ========================================================

    final_row_count = len(
        output
    )


    if (
        final_row_count
        !=
        source_row_count
    ):

        raise ValueError(
            "SKU Mapping row count mismatch: "
            f"Before={source_row_count:,}, "
            f"After={final_row_count:,}"
        )


    # ========================================================
    # 7. Return
    # ========================================================

    return output

# ============================================================
# Build Final Report
# ============================================================
# ============================================================
# SAFE COLUMN GETTER
# ============================================================

def safe_column(
    df,
    column_name,
    default=pd.NA,
):

    if column_name in df.columns:

        return df[
            column_name
        ]

    return pd.Series(
        [default] * len(df),
        index=df.index,
    )


# ============================================================
# BUILD FINAL REPORT
#
# PRICE LOGIC:
# 單價     = RSP
# 總價     = QTY * RSP
# 建議售價 = RSP
#
# SKU LOGIC:
# Template 商品名稱
#       ↓
# RAW_SKU
#       ↓
# JOIN SKU Mapping["SKU Name"]
#       ↓
# Mapping Name / Brand / RSP / etc.
# ============================================================

def build_report(detail):

    # ========================================================
    # 0. INITIALIZE REPORT
    # ========================================================

    report = pd.DataFrame(
        index=detail.index
    )


    # ========================================================
    # 1. CUSTOMER MAPPING FIELDS
    # ========================================================

    report["地區"] = safe_column(
        detail,
        "REGION",
    )


    report["業務員"] = safe_column(
        detail,
        "Sales",
    )


    report["合約等級"] = safe_column(
        detail,
        "CONTRACT TYPE",
    )


    report["合約編號"] = safe_column(
        detail,
        "Contract JDE",
    )


    report["合約名稱"] = safe_column(
        detail,
        "Contract NAME",
    )


    # ========================================================
    # Store
    #
    # 店家編號：
    # 使用檔名裡面的 FILE_OUTLET_NO
    #
    # 店家名稱：
    # 使用 Customer Mapping 的 Outlet NAME
    # ========================================================

    report["店家編號"] = safe_column(
        detail,
        "FILE_OUTLET_NO",
    )


    report["店家名稱"] = safe_column(
        detail,
        "Outlet NAME",
    )


    # ========================================================
    # 2. SKU MAPPING STATUS
    #
    # MAPPED / UNMAPPED
    # ========================================================

    sku_mapping_status = safe_column(
        detail,
        "SKU_MAPPING_STATUS",
    )


    report[
        "SKU Mapping Status"
    ] = (
        sku_mapping_status
        .fillna("UNMAPPED")
        .astype(str)
        .str.strip()
        .str.upper()
        .replace(
            {
                "": "UNMAPPED",
                "NAN": "UNMAPPED",
                "NONE": "UNMAPPED",
                "<NA>": "UNMAPPED",
            }
        )
    )


    # ========================================================
    # 3. SALES QUANTITY
    # ========================================================

    qty = pd.to_numeric(
        safe_column(
            detail,
            "QTY",
        ),
        errors="coerce",
    )


    report[
        "銷量(瓶)"
    ] = qty


    # ========================================================
    # 4. RSP / PRICE
    #
    # IMPORTANT:
    # 所有 Final Report 價格
    # 都使用 SKU Mapping RSP
    #
    # 單價     = RSP
    # 建議售價 = RSP
    # 總價     = QTY × RSP
    # ========================================================

    rsp = pd.to_numeric(
        safe_column(
            detail,
            "RSP",
        ),
        errors="coerce",
    )


    report[
        "單價"
    ] = rsp


    report[
        "建議售價"
    ] = rsp


    report[
        "總價"
    ] = (
        qty
        *
        rsp
    )


    # ========================================================
    # 5. SKU MAPPING FIELDS
    # ========================================================

    report[
        "價格帶"
    ] = safe_column(
        detail,
        "Price Band",
    )


    report[
        "製造商"
    ] = safe_column(
        detail,
        "Manufacturer",
    )


    report[
        "品牌"
    ] = safe_column(
        detail,
        "Brand",
    )


    report[
        "統一品項名稱"
    ] = safe_column(
        detail,
        "Mapping Name",
    )


    # ========================================================
    # 6. ORIGINAL SKU NAME
    #
    # 品項 = 原始 Template SKU
    # ========================================================

    report[
        "品項"
    ] = safe_column(
        detail,
        "RAW_SKU",
    )


    report[
        "容量"
    ] = safe_column(
        detail,
        "SIZE",
    )


    report[
        "品類"
    ] = safe_column(
        detail,
        "CATEGORY",
    )


    # --------------------------------------------------------
    # FIX #11: 刻意排除的資料列（例如 箱 / 罐）
    # 品類直接顯示為「排除」，方便在報表中篩選
    # --------------------------------------------------------

    exclude_reason = (
        safe_column(
            detail,
            "EXCLUDE_REASON",
            "",
        )
        .fillna("")
        .astype(str)
        .str.strip()
    )

    excluded_rows = exclude_reason.ne("")

    if excluded_rows.any():

        report["品類"] = report["品類"].astype(object)

        report.loc[
            excluded_rows,
            "品類",
        ] = EXCLUDED_CATEGORY_LABEL


    # ========================================================
    # 7. YEAR / MONTH
    # ========================================================

    report[
        "年"
    ] = pd.to_numeric(
        safe_column(
            detail,
            "YEAR",
        ),
        errors="coerce",
    ).astype(
        "Int64"
    )


    report[
        "月"
    ] = pd.to_numeric(
        safe_column(
            detail,
            "MONTH",
        ),
        errors="coerce",
    ).astype(
        "Int64"
    )


    # ========================================================
    # 8. ENSURE ALL OUTPUT COLUMNS EXIST
    #
    # 如果 OUTPUT_COLUMNS 裡有欄位
    # 但上面沒有建立
    # 自動補 pd.NA
    # ========================================================

    for column in OUTPUT_COLUMNS:

        if column not in report.columns:

            report[
                column
            ] = pd.NA


    # ========================================================
    # 9. CLEAN / NORMALIZE QTY
    # ========================================================

    report[
        "銷量(瓶)"
    ] = pd.to_numeric(
        report[
            "銷量(瓶)"
        ],
        errors="coerce",
    )


    # ========================================================
    # 10. KEEP ALL ROWS
    #
    # IMPORTANT:
    #
    # 不做 groupby
    # 不做 aggregation
    # 不合併相同 SKU
    #
    # detail 有幾筆
    # Final Report 就保留幾筆
    # ========================================================

    report = (
        report
        .copy()
        .reset_index(
            drop=True
        )
    )


    # ========================================================
    # 11. FORCE FINAL COLUMN ORDER
    # ========================================================

    report = report[
        OUTPUT_COLUMNS
    ].copy()


    # ========================================================
    # 12. NO SORT HERE
    #
    # FIX #1:
    # 保持與 detail 相同的列順序，
    # Unmapped 預覽用 mask 對齊時才不會錯位。
    # 排序改由 sort_final_report() 在顯示 / 匯出時處理。
    # ========================================================


    # ========================================================
    # 13. CLEAN ATTRS
    # ========================================================

    report.attrs = {}


    # ========================================================
    # 14. RETURN
    # ========================================================

    return report


# ============================================================
# FIX #1: Sorted copy for display / export only
# ============================================================

def sort_final_report(report):

    sort_columns = [
        column
        for column in [
            "年",
            "月",
            "店家編號",
            "品項",
        ]
        if column in report.columns
    ]

    if not sort_columns:
        return combine_year_month(report)

    return combine_year_month(
        report
        .sort_values(
            by=sort_columns,
            na_position="last",
            kind="stable",
        )
        .reset_index(
            drop=True
        )
    )


# ============================================================
# Combine 年 + 月 into one 年月 column (display / export)
#
# 2026 + 10  ->  "2026/10"
#
# 內部資料（final_report、Store Reconciliation 等）仍保留
# 年 / 月 兩欄；只有顯示與匯出的報表合併成「年月」，
# 並放在原本「年」的位置。
# ============================================================

def combine_year_month(report):

    output = report.copy()

    if "年" not in output.columns or "月" not in output.columns:
        return output

    year = pd.to_numeric(output["年"], errors="coerce")
    month = pd.to_numeric(output["月"], errors="coerce")

    year_month = [
        f"{int(y)}/{int(m):02d}"
        if pd.notna(y) and pd.notna(m)
        else ""
        for y, m in zip(year, month)
    ]

    position = list(output.columns).index("年")

    output = output.drop(columns=["年", "月"])

    output.insert(position, "年月", year_month)

    return output


# ============================================================
# Excel Export
# Removes characters that Excel / openpyxl cannot write.
# ============================================================

import io
import re
import pandas as pd


# ============================================================
# Illegal XML / Excel Characters
#
# Excel XML 不允許：
# \x00-\x08
# \x0B-\x0C
# \x0E-\x1F
# ============================================================

ILLEGAL_EXCEL_CHARACTERS_RE = re.compile(
    r"[\x00-\x08\x0B\x0C\x0E-\x1F]"
)


def clean_excel_value(value):

    # --------------------------------------------------------
    # Keep NaN / None
    # --------------------------------------------------------

    if pd.isna(value):

        return value


    # --------------------------------------------------------
    # Only clean strings
    # --------------------------------------------------------

    if isinstance(
        value,
        str,
    ):

        value = (
            ILLEGAL_EXCEL_CHARACTERS_RE
            .sub(
                "",
                value,
            )
        )


        # Excel cell text limit = 32,767 characters
        if len(value) > 32767:

            value = value[:32767]


    return value


# ============================================================
# Clean DataFrame Before Excel Export
# ============================================================

def clean_dataframe_for_excel(df):

    if df is None:

        return pd.DataFrame()


    if not isinstance(
        df,
        pd.DataFrame,
    ):

        return pd.DataFrame(
            df
        )


    cleaned = df.copy()


    # --------------------------------------------------------
    # Clean column names
    # --------------------------------------------------------

    cleaned.columns = [
        clean_excel_value(
            str(column)
        )
        for column
        in cleaned.columns
    ]


    # --------------------------------------------------------
    # Clean object / string columns only
    # --------------------------------------------------------

    for column in cleaned.columns:

        if (
            pd.api.types.is_object_dtype(
                cleaned[column]
            )
            or
            pd.api.types.is_string_dtype(
                cleaned[column]
            )
        ):

            cleaned[column] = (
                cleaned[column]
                .map(
                    clean_excel_value
                )
            )


    cleaned.attrs = {}


    return cleaned


# ============================================================
# Excel Export
# ============================================================

def excel_bytes(sheets):

    buffer = io.BytesIO()


    with pd.ExcelWriter(
        buffer,
        engine="openpyxl",
    ) as writer:


        for (
            sheet_name,
            dataframe
        ) in sheets.items():


            # =================================================
            # Clean Sheet Name
            # =================================================

            safe_sheet_name = (
                clean_excel_value(
                    str(
                        sheet_name
                    )
                )
            )


            # Excel sheet names cannot contain:
            # : \ / ? * [ ]
            safe_sheet_name = re.sub(
                r'[:\\/?*\[\]]',
                "_",
                safe_sheet_name,
            )


            safe_sheet_name = (
                safe_sheet_name[:31]
            )


            if not safe_sheet_name:

                safe_sheet_name = "Sheet"


            # =================================================
            # Clean DataFrame
            # =================================================

            safe_dataframe = (
                clean_dataframe_for_excel(
                    dataframe
                )
            )


            # =================================================
            # Write Excel
            # =================================================

            safe_dataframe.to_excel(
                writer,
                sheet_name=safe_sheet_name,
                index=False,
            )


    buffer.seek(0)


    return buffer.getvalue()


# ============================================================
# ============================================================
import io
import zipfile
from pathlib import Path

# ============================================================
# STEP 1 - Upload Monthly Template
# ZIP + Excel/CSV Dual Mode
# ============================================================

section_header(
    "1",
    "Upload monthly POS templates",
    "上傳當月份資料",
)


upload_mode = st.radio(
    "Upload Method",
    [
        "📦 ZIP File (批次上傳)",
        "📄 Excel / CSV / TXT (多檔上傳)",
    ],
    horizontal=True,
)


template_files = []


# ============================================================
# MODE A - ZIP Upload
# ============================================================

if upload_mode == "📦 ZIP File (批次上傳)":

    zip_file = st.file_uploader(
        "上傳當月份 Upload POS ZIP File",
        type=["zip"],
        key="pos_zip",
        on_change="ignore",
    )


    if zip_file is not None:

        try:

            zip_file.seek(0)

            with zipfile.ZipFile(
                zip_file,
                "r",
            ) as z:

                supported_files = []

                ignored_files = []


                for file_info in z.infolist():

                    file_name = file_info.filename


                    # ========================================
                    # Ignore folders
                    # ========================================

                    if file_info.is_dir():

                        continue


                    # ========================================
                    # Ignore macOS hidden files
                    # ========================================

                    if (
                        "__MACOSX" in file_name
                        or
                        Path(file_name).name.startswith(".")
                    ):

                        continue


                    suffix = (
                        Path(file_name)
                        .suffix
                        .lower()
                    )


                    # ========================================
                    # Supported Formats
                    # ========================================

                    # FIX #4: 加入 .txt（Template 17 駱北）
                    if suffix not in [
                        ".xlsx",
                        ".xls",
                        ".csv",
                        ".txt",
                    ]:

                        ignored_files.append(
                            file_name
                        )

                        continue


                    # ========================================
                    # Read file bytes from ZIP
                    # ========================================

                    file_bytes = z.read(
                        file_info
                    )


                    # ========================================
                    # Convert to BytesIO
                    # ========================================

                    file_obj = io.BytesIO(
                        file_bytes
                    )


                    # ========================================
                    # Preserve original filename
                    #
                    # IMPORTANT:
                    # parse_filename() depends on this
                    # ========================================

                    file_obj.name = (
                        Path(file_name).name
                    )


                    # Optional size attribute
                    file_obj.size = (
                        len(file_bytes)
                    )


                    supported_files.append(
                        file_obj
                    )


                template_files = (
                    supported_files
                )


            # ================================================
            # ZIP Summary
            # ================================================

            if template_files:

                total_size_mb = (
                    sum(
                        file.size
                        for file
                        in template_files
                    )
                    /
                    1024
                    /
                    1024
                )


                st.success(
                    f"ZIP 解壓縮成功："
                    f"{len(template_files)} 個可處理檔案"
                )


                col1, col2, col3 = st.columns(
                    3
                )


                col1.metric(
                    "可處理檔案",
                    len(template_files),
                )


                col2.metric(
                    "總大小",
                    f"{total_size_mb:.2f} MB",
                )


                col3.metric(
                    "忽略檔案",
                    len(ignored_files),
                )


                # ============================================
                # File Preview
                # ============================================

                with st.expander(
                    "📂 查看 ZIP 內檔案",
                    expanded=False,
                ):

                    preview_rows = []

                    for file in template_files:

                        preview_rows.append({

                            "檔案":
                                file.name,

                            "大小 KB":
                                round(
                                    file.size
                                    /
                                    1024,
                                    1,
                                ),

                            "格式":
                                Path(
                                    file.name
                                ).suffix.lower(),

                        })


                    st.dataframe(
                        pd.DataFrame(
                            preview_rows
                        ),
                        width="stretch",
                        hide_index=True,
                    )


                # ============================================
                # Ignored Files
                # ============================================

                if ignored_files:

                    with st.expander(
                        "⚠️ 被忽略的檔案",
                        expanded=False,
                    ):

                        for file_name in ignored_files:

                            st.write(
                                file_name
                            )


            else:

                st.warning(
                    "ZIP 裡沒有找到可處理的 "
                    "Excel / CSV / TXT 檔案。"
                )


        except zipfile.BadZipFile:

            st.error(
                "ZIP File error (檔案無法讀取或已損毀)。"
            )

            st.stop()


        except Exception as e:

            st.error(
                f"ZIP 解壓縮失敗：{e}"
            )

            st.stop()


# ============================================================
# MODE B - Original Multi-file Upload
# ============================================================

else:

    uploaded_files = st.file_uploader(
        "可一次上傳多個 Excel / CSV / TXT Template",
        # FIX #4: 加入 txt（Template 17 駱北）
        type=[
            "xlsx",
            "xls",
            "csv",
            "txt",
        ],
        accept_multiple_files=True,
        key="templates",
        on_change="ignore",
    )


    if uploaded_files:

        template_files = (
            uploaded_files
        )


        total_template_size_mb = (
            sum(
                file.size
                for file
                in template_files
            )
            /
            1024
            /
            1024
        )


        st.caption(
            f"已選擇 "
            f"{len(template_files)} 個 Template"
            f" ｜ "
            f"總大小 "
            f"{total_template_size_mb:.2f} MB"
        )


    else:

        st.caption(
            "系統會自動辨識不同 Template 格式，"
            "不需要人工選擇格式。"
        )


# ============================================================
# STEP 2 - Upload Mapping
# ============================================================

section_header(
    "2",
    "Upload customer and SKU mapping files",
    "上傳 Mapping 資料",
)

map_col1, map_col2 = st.columns(2)


with map_col1:

    customer_file = st.file_uploader(
        "Customer Mapping",
        type=["xlsx", "xls", "csv"],
        key="customer",
        on_change="ignore",
    )


with map_col2:

    sku_files = st.file_uploader(
        "SKU Mapping",
        type=["xlsx", "xls", "csv"],
        accept_multiple_files=True,
        key="sku",
        on_change="ignore",
    )

    if sku_files:

        st.caption(
            f"已選擇 {len(sku_files)} 個 SKU Mapping 檔案"
        )


# ============================================================
# STEP 3 - Start Processing
# ============================================================

section_header(
    "3",
    "Process uploaded POS and mapping files",
    "開始處理資料",
)


# ============================================================
# Persistent State
# ============================================================

if "processing_started" not in st.session_state:

    st.session_state[
        "processing_started"
    ] = False


# ============================================================
# Buttons
# ============================================================


st.markdown(
    """
    <style>
    div.stButton > button[kind="primary"] {
        background-color: #4A4A4A !important;
        color: white !important;
        border: 1px solid #4A4A4A !important;
        font-weight: 600 !important;
    }

    div.stButton > button[kind="primary"]:hover {
        background-color: #3A3A3A !important;
        border-color: #3A3A3A !important;
        color: white !important;
    }

    div.stButton > button[kind="primary"]:active {
        background-color: #2F2F2F !important;
        border-color: #2F2F2F !important;
        color: white !important;
    }
    </style>
    """,
    unsafe_allow_html=True,
)


col_start, col_reset = st.columns(
    [4, 1]
)


with col_start:

    if st.button(
        "▶️ Start Processing data",
        type="primary",
        width="stretch",
    ):

        st.session_state[
            "processing_started"
        ] = True


with col_reset:

    if st.button(
        "🔄 Reset",
        width="stretch",
    ):

        st.session_state[
            "processing_started"
        ] = False

        st.rerun()


# ============================================================
# Stop Before Processing
# ============================================================

if not st.session_state[
    "processing_started"
]:

    st.info(
        "Please make sure that all the mapping files have been uploaded before starting the process."
    )

    st.stop()


# ============================================================
# Validate Files
# ============================================================

if not template_files:

    st.error(
        "請至少上傳一個當月份 Template。"
    )

    st.stop()


if customer_file is None:

    st.error(
        "請上傳 Customer Mapping。"
    )

    st.stop()


if not sku_files:

    st.error(
        "請至少上傳一個 SKU Mapping。"
    )

    st.stop()


# ============================================================
# Load Customer Mapping
# ============================================================

try:

    customer_file.seek(0)

    customer_raw = read_mapping_file(
        customer_file,
        preferred_sheet="Customer data",
    )


    (
        customer_map,
        customer_duplicates,
    ) = prepare_customer_mapping(
        customer_raw
    )


except Exception as e:

    st.error(
        f"Customer Mapping 讀取失敗：{e}"
    )

    st.stop()


# ============================================================
# Load Multiple SKU Mapping Files
# ============================================================

try:

    sku_frames = []
    sku_file_logs = []


    for sku_file in sku_files:

        try:

            sku_file.seek(0)

            sku_temp = read_mapping_file(
                sku_file,
                preferred_sheet="SKU data",
            )


            if sku_temp is None:

                raise ValueError(
                    "讀取結果為 None"
                )


            if not isinstance(
                sku_temp,
                pd.DataFrame,
            ):

                raise ValueError(
                    "讀取結果不是 DataFrame"
                )


            if sku_temp.empty:

                raise ValueError(
                    "SKU Mapping 沒有資料"
                )


            sku_temp = sku_temp.copy()


            sku_temp[
                "SKU_MAPPING_SOURCE_FILE"
            ] = sku_file.name


            sku_frames.append(
                sku_temp
            )


            sku_file_logs.append({

                "檔案":
                    sku_file.name,

                "狀態":
                    "SUCCESS",

                "筆數":
                    len(sku_temp),

                "錯誤":
                    "",

            })


        except Exception as file_error:

            sku_file_logs.append({

                "檔案":
                    sku_file.name,

                "狀態":
                    "FAILED",

                "筆數":
                    0,

                "錯誤":
                    (
                        f"{type(file_error).__name__}: "
                        f"{str(file_error)}"
                    ),

            })


    # ========================================================
    # Create Log
    # ========================================================

    sku_upload_log = pd.DataFrame(
        sku_file_logs
    )


    # ========================================================
    # At least one file successful
    # ========================================================

    if not sku_frames:

        st.error(
            "所有 SKU Mapping 檔案都讀取失敗。"
        )

        st.dataframe(
            sku_upload_log,
            width="stretch",
            hide_index=True,
        )

        st.stop()


    # ========================================================
    # Combine
    # ========================================================

    sku_raw = pd.concat(
        sku_frames,
        ignore_index=True,
        sort=False,
    )


    (
        sku_map,
        sku_duplicates,
    ) = prepare_sku_mapping(
        sku_raw
    )


except Exception as e:

    st.error(
        f"SKU Mapping 整併 / Mapping Prepare 失敗：{e}"
    )

    st.stop()


# ============================================================
# SKU Mapping Upload Status
# ============================================================

if "sku_upload_log" in locals():

    with st.expander(
        "📦 SKU Mapping 上傳狀況",
        expanded=False,
    ):

        st.dataframe(
            sku_upload_log,
            width="stretch",
            hide_index=True,
        )


# ============================================================
# NOW START TEMPLATE PROCESSING
# ============================================================

import time

frames = []
upload_logs = []

# ============================================================
# Auto Process All Templates
# WITH TIMING
# ============================================================
import time
frames = []
upload_logs = []


for file in template_files:

    # ========================================================
    # Start Timer
    # ========================================================

    file_start_time = time.perf_counter()


    meta = parse_filename(
        file.name
    )


    # ========================================================
    # 1. TEMPLATE DETECTION
    # ========================================================

    detect_start_time = time.perf_counter()

    # FIX #2: except 結束後 detect_error 會被刪除，先存訊息
    detect_error_message = ""


    try:

        file.seek(0)

        detected_type_code = (
            detect_template_type(
                file
            )
        )


        detect_status = "SUCCESS"


    except Exception as detect_error:

        detect_error_message = (
            f"{type(detect_error).__name__}: "
            f"{detect_error}"
        )

        detected_type_code = "DETECTION_ERROR"

        detect_status = "FAILED"


    detect_seconds = (
        time.perf_counter()
        -
        detect_start_time
    )


    # ========================================================
    # If Detection Failed
    # ========================================================

    if (
        detected_type_code
        ==
        "DETECTION_ERROR"
    ):

        total_seconds = (
            time.perf_counter()
            -
            file_start_time
        )


        upload_logs.append({

            "檔案":
                file.name,

            "辨識格式":
                "DETECTION_ERROR",

            "Template Code":
                "DETECTION_ERROR",

            "狀態":
                "FAILED",

            "錯誤":
                detect_error_message,

            "原始筆數":
                0,

            "Detect 秒數":
                round(
                    detect_seconds,
                    3,
                ),

            "Transform 秒數":
                0,

            "總秒數":
                round(
                    total_seconds,
                    3,
                ),

            "業務代號":
                meta[
                    "FILE_SALES_ID"
                ],

            "合約編號":
                meta[
                    "FILE_CONTRACT_JDE"
                ],

            "年月":
                meta[
                    "FILE_PERIOD"
                ],

            "店家編號":
                meta[
                    "FILE_OUTLET_NO"
                ],

            "分店/Rawdata Name":
                meta[
                    "FILE_RAWDATA_NAME"
                ],

            "檔名格式":
                meta[
                    "FILENAME_STATUS"
                ],

        })


        continue


    # ========================================================
    # 2. TRANSFORM
    # ========================================================

    transform_start_time = (
        time.perf_counter()
    )


    try:

        file.seek(0)


        (
            data,
            detected_template,
        ) = auto_transform_template(
            file,
            detected_type_code,
        )


        transform_seconds = (
            time.perf_counter()
            -
            transform_start_time
        )


        # ====================================================
        # Validate Result
        # ====================================================

        if data is None:

            raise ValueError(
                "Transformer 回傳 None。"
            )


        if not isinstance(
            data,
            pd.DataFrame,
        ):

            raise ValueError(
                "Transformer 沒有回傳 DataFrame。"
            )


        if data.empty:

            raise ValueError(
                "Transformer 回傳空 DataFrame。"
            )


        # ====================================================
        # Clean attrs
        # ====================================================

        data.attrs = {}


        # ====================================================
        # Save Successful Frame
        # ====================================================

        frames.append(
            data
        )


        # ====================================================
        # Total Time
        # ====================================================

        total_seconds = (
            time.perf_counter()
            -
            file_start_time
        )


        upload_logs.append({

            "檔案":
                file.name,

            "辨識格式":
                detected_template,

            "Template Code":
                detected_type_code,

            "狀態":
                "SUCCESS",

            "錯誤":
                "",

            "原始筆數":
                len(data),

            # ================================================
            # TIMING
            # ================================================

            "Detect 秒數":
                round(
                    detect_seconds,
                    3,
                ),

            "Transform 秒數":
                round(
                    transform_seconds,
                    3,
                ),

            "總秒數":
                round(
                    total_seconds,
                    3,
                ),

            # ================================================
            # Filename Metadata
            # ================================================

            "業務代號":
                meta[
                    "FILE_SALES_ID"
                ],

            "合約編號":
                meta[
                    "FILE_CONTRACT_JDE"
                ],

            "年月":
                meta[
                    "FILE_PERIOD"
                ],

            "店家編號":
                meta[
                    "FILE_OUTLET_NO"
                ],

            "分店/Rawdata Name":
                meta[
                    "FILE_RAWDATA_NAME"
                ],

            "檔名格式":
                meta[
                    "FILENAME_STATUS"
                ],

        })


    # ========================================================
    # Transform Failed
    # ========================================================

    except Exception as e:

        transform_seconds = (
            time.perf_counter()
            -
            transform_start_time
        )


        total_seconds = (
            time.perf_counter()
            -
            file_start_time
        )


        upload_logs.append({

            "檔案":
                file.name,

            "辨識格式":
                detected_type_code,

            "Template Code":
                detected_type_code,

            "狀態":
                "FAILED",

            "錯誤":
                str(e),

            "原始筆數":
                0,

            # ================================================
            # TIMING
            # ================================================

            "Detect 秒數":
                round(
                    detect_seconds,
                    3,
                ),

            "Transform 秒數":
                round(
                    transform_seconds,
                    3,
                ),

            "總秒數":
                round(
                    total_seconds,
                    3,
                ),

            # ================================================
            # Filename Metadata
            # ================================================

            "業務代號":
                meta[
                    "FILE_SALES_ID"
                ],

            "合約編號":
                meta[
                    "FILE_CONTRACT_JDE"
                ],

            "年月":
                meta[
                    "FILE_PERIOD"
                ],

            "店家編號":
                meta[
                    "FILE_OUTLET_NO"
                ],

            "分店/Rawdata Name":
                meta[
                    "FILE_RAWDATA_NAME"
                ],

            "檔名格式":
                meta[
                    "FILENAME_STATUS"
                ],

        })


# ============================================================
# Upload Log
# ============================================================

upload_log = pd.DataFrame(
    upload_logs
)

# ============================================================
# Fail Safe
# ============================================================
if not frames:
    st.error(
        "所有 Template 都處理失敗。"
    )

    st.dataframe(
        upload_log,
        use_container_width=True,
        hide_index=True,
    )

    st.stop()


# ============================================================
# Combine All Templates
# ============================================================
raw_all = pd.concat(
    frames,
    ignore_index=True,
    sort=False,
)

# ============================================================
# Customer Mapping
# ============================================================
with_customer = attach_customer_mapping(
    raw_all,
    customer_map,
)


# ============================================================
# SKU Mapping
# ============================================================
detail = attach_sku_mapping(
    with_customer,
    sku_map,
)


# ============================================================
# Final Report
# ============================================================

final_report = build_report(
    detail
)


# FIX #1: 顯示 / 匯出用排序後的副本；
# final_report 本身維持與 detail 對齊
final_report_sorted = sort_final_report(
    final_report
)


# ============================================================
# STORE RECONCILIATION
# ============================================================

source_store_check = (
    detail
    .assign(
        QTY_CHECK=pd.to_numeric(
            detail["QTY"],
            errors="coerce",
        )
    )
    .groupby(
        [
            "YEAR",
            "MONTH",
            "FILE_OUTLET_NO",
        ],
        dropna=False,
        as_index=False,
    )
    .agg(
        SOURCE_ROWS=(
            "QTY_CHECK",
            "size",
        ),
        SOURCE_QTY=(
            "QTY_CHECK",
            "sum",
        ),
    )
)


source_store_check = (
    source_store_check
    .rename(
        columns={
            "YEAR": "年",
            "MONTH": "月",
            "FILE_OUTLET_NO": "店家編號",
        }
    )
)


output_store_check = (
    final_report
    .assign(
        QTY_CHECK=pd.to_numeric(
            final_report["銷量(瓶)"],
            errors="coerce",
        )
    )
    .groupby(
        [
            "年",
            "月",
            "店家編號",
        ],
        dropna=False,
        as_index=False,
    )
    .agg(
        店家名稱=(
            "店家名稱",
            "first",
        ),
        OUTPUT_ROWS=(
            "QTY_CHECK",
            "size",
        ),
        OUTPUT_QTY=(
            "QTY_CHECK",
            "sum",
        ),
    )
)


store_reconciliation = (
    source_store_check
    .merge(
        output_store_check,
        how="outer",
        on=[
            "年",
            "月",
            "店家編號",
        ],
    )
)


for column in [
    "SOURCE_ROWS",
    "OUTPUT_ROWS",
    "SOURCE_QTY",
    "OUTPUT_QTY",
]:

    store_reconciliation[column] = (
        pd.to_numeric(
            store_reconciliation[column],
            errors="coerce",
        )
        .fillna(0)
    )


store_reconciliation[
    "QTY_DIFF"
] = (
    store_reconciliation[
        "OUTPUT_QTY"
    ]
    -
    store_reconciliation[
        "SOURCE_QTY"
    ]
)


store_reconciliation[
    "MERGED_ROWS"
] = (
    store_reconciliation[
        "SOURCE_ROWS"
    ]
    -
    store_reconciliation[
        "OUTPUT_ROWS"
    ]
)


store_reconciliation[
    "STATUS"
] = (
    store_reconciliation[
        "QTY_DIFF"
    ]
    .apply(
        lambda x:
        "PASS"
        if abs(x) < 0.000001
        else "CHECK"
    )
)


# ============================================================
# Dashboard Metrics
# ============================================================

source_count = len(
    raw_all
)

output_count = len(
    final_report
)


# ============================================================
# Mapping Quality
# ============================================================

customer_unmapped = int(
    detail[
        "CUSTOMER_MAPPING_STATUS"
    ]
    .eq("UNMAPPED")
    .sum()
)


sku_unmapped = int(
    detail[
        "SKU_MAPPING_STATUS"
    ]
    .eq("UNMAPPED")
    .sum()
)


both_unmapped = int(
    (
        detail[
            "CUSTOMER_MAPPING_STATUS"
        ].eq("UNMAPPED")
        &
        detail[
            "SKU_MAPPING_STATUS"
        ].eq("UNMAPPED")
    )
    .sum()
)


# ============================================================
# Audit Metrics
#
# Contract mismatch 只做 Audit
# 不影響 Submission matching
# ============================================================

contract_mismatch = int(
    detail[
        "CONTRACT_CHECK"
    ]
    .eq("MISMATCH")
    .sum()
)


# ============================================================
# File Processing Status
# ============================================================

failed_files = int(
    upload_log[
        "狀態"
    ]
    .eq("FAILED")
    .sum()
)


successful_files = int(
    upload_log[
        "狀態"
    ]
    .eq("SUCCESS")
    .sum()
)


# ============================================================
# KPI ROW
# ============================================================

d1, d2, d3 = st.columns(3)
d4, d5, d6 = st.columns(3)


with d1:

    st.metric(
        "🐄 Source Count (來源資料)",
        f"{source_count:,}",
    )


with d2:

    st.metric(
        "🧀 Output Count (輸出資料)",
        f"{output_count:,}",
        delta=(
            f"{output_count - source_count:+,}"
        ),
    )


with d3:

    st.metric(
        "🍪 Customer Unmapped",
        f"{customer_unmapped:,}",
    )


with d4:

    st.metric(
        "🍾 SKU Unmapped",
        f"{sku_unmapped:,}",
    )


with d5:

    st.metric(
        "✔️ Successful Files (成功檔案)",
        f"{successful_files:,}",
    )


with d6:

    st.metric(
        "❌ Failed Files (失敗檔案)",
        f"{failed_files:,}",
    )

# ============================================================
# ============================================================
# STORE-LEVEL RECONCILIATION
# ============================================================

store_pass_count = int(
    store_reconciliation[
        "STATUS"
    ]
    .eq("PASS")
    .sum()
)


store_check_count = int(
    store_reconciliation[
        "STATUS"
    ]
    .eq("CHECK")
    .sum()
)


total_store_count = len(
    store_reconciliation
)


# ========================================================
# KPI
# ========================================================

r1, r2, r3 = st.columns(3)


with r1:

    st.metric(
        "🏪 Total Store Count (核對店家)",
        f"{total_store_count:,}",
    )


with r2:

    st.metric(
        "✅ PASS",
        f"{store_pass_count:,}",
    )


with r3:

    st.metric(
        "⚠️ CHECK",
        f"{store_check_count:,}",
    )


# ========================================================
# Result
# ========================================================

if store_check_count == 0:

    st.success(
        "✅ 所有店家銷量核對完成："
        "來源資料與最終輸出總銷量一致。"
        "Store check count have been validated."
    )


else:

    st.error(
        f"⚠️ 有 {store_check_count:,} 間店家 "
        "來源與輸出銷量不一致。"
    )


    reconciliation_issues = (
        store_reconciliation[
            store_reconciliation[
                "STATUS"
            ]
            .eq("CHECK")
        ]
        .copy()
    )


    st.dataframe(
        reconciliation_issues,
        use_container_width=True,
        hide_index=True,
    )


# ============================================================
# ============================================================
# Additional Quality Metrics
# ============================================================

q1, q2, q3 = st.columns(3)

with q1:
    st.metric(
        "Customer + SKU 同時 Unmapped",
        f"{both_unmapped:,}",
    )

with q3:
    st.metric(
        "合約編號不一致（Audit）",
        f"{contract_mismatch:,}",
    )


# ============================================================
# ============================================================
# MONTHLY SUBMISSION TRACKING
# ============================================================


# ============================================================
# 1. NORMALIZE PERIOD
#
# 202609 -> 202609
# 11509  -> 202609
# ============================================================

def normalize_period_key(value):

    text = norm_text(value)

    digits = re.sub(
        r"\D",
        "",
        text,
    )

    # YYYYMM
    if len(digits) == 6:

        year = int(
            digits[:4]
        )

        month = int(
            digits[4:]
        )

        if (
            1900 <= year <= 2200
            and
            1 <= month <= 12
        ):
            return f"{year}{month:02d}"


    # ROC YYYMM
    # 11509 -> 202609
    if len(digits) == 5:

        year = (
            int(digits[:3])
            + 1911
        )

        month = int(
            digits[3:]
        )

        if 1 <= month <= 12:
            return f"{year}{month:02d}"


    return ""


# ============================================================
# 2. PREPARE ACTUAL UPLOAD
# ============================================================

actual_upload = (
    upload_log
    .copy()
)


# ============================================================
# 3. PERIOD KEY
# ============================================================

actual_upload[
    "PERIOD_KEY"
] = (
    actual_upload[
        "年月"
    ]
    .map(
        normalize_period_key
    )
)


# ============================================================
# 4. AVAILABLE MONTHS
# ============================================================

available_periods = sorted(
    actual_upload[
        "PERIOD_KEY"
    ]
    .replace(
        "",
        pd.NA,
    )
    .dropna()
    .unique(),
    reverse=True,
)


# ============================================================
# 5. MONTH SELECTOR
# ============================================================

if available_periods:

    selected_period = st.selectbox(
        "📅 選擇繳交月份",
        options=available_periods,
        index=0,
        format_func=lambda x:
            f"{x[:4]} / {x[4:]}",
        key="reporting_period_selector",
    )

else:

    selected_period = ""


reporting_period = selected_period


# ============================================================
# 6. EXPECTED SUBMISSION LIST
#
# Customer Mapping = 每月應繳名單
#
# IMPORTANT:
# 業務歸屬直接使用 Customer Mapping 裡的：
# Sales ID / Sales
#
# Submission matching 不再使用：
# - File Sales ID
# - Contract JDE
#
# ============================================================

expected_submission = (
    customer_map[
        [
            "Sales ID",
            "Sales",
            "Contract JDE",
            "Contract NAME",
            "Outlet No",
            "Outlet NAME",
            "Rawdata Name",
        ]
    ]
    .copy()
)


# ============================================================
# 7. REMOVE INVALID OUTLET
#
# 沒有 Customer ID / Outlet No 的資料
# 無法作為應繳店家
# ============================================================

expected_submission = (
    expected_submission[
        expected_submission[
            "Outlet No"
        ]
        .map(
            norm_id_key
        )
        .ne("")
    ]
    .copy()
)


# ============================================================
# 8. EXPECTED KEYS
# ============================================================

# ------------------------------------------------------------
# Reporting Period
# ------------------------------------------------------------

expected_submission[
    "PERIOD_KEY"
] = selected_period


# ------------------------------------------------------------
# Customer / Outlet ID
#
# 這是新的主要 tracking key
# ------------------------------------------------------------

expected_submission[
    "OUTLET_TRACKING_KEY"
] = (
    expected_submission[
        "Outlet No"
    ]
    .map(
        norm_id_key
    )
)


# ------------------------------------------------------------
# Responsible Sales
#
# 只供 Dashboard / 業務繳交進度使用
# 不參與 EXPECTED_KEY matching
# ------------------------------------------------------------

expected_submission[
    "RESPONSIBLE_SALES_ID"
] = (
    expected_submission[
        "Sales ID"
    ]
    .map(
        norm_id_key
    )
)


expected_submission[
    "RESPONSIBLE_SALES"
] = (
    expected_submission[
        "Sales"
    ]
    .fillna("")
    .map(
        norm_text
    )
)


# ============================================================
# 9. EXPECTED KEY
#
# NEW RULE:
#
# YYYYMM | Customer ID
#
# Example:
# 202609|32014065
#
# 不再使用：
# Sales ID
# Contract JDE
# ============================================================

expected_submission[
    "EXPECTED_KEY"
] = (
    expected_submission[
        "PERIOD_KEY"
    ]
    + "|"
    + expected_submission[
        "OUTLET_TRACKING_KEY"
    ]
)


# ============================================================
# 10. EXPECTED DUPLICATE REMOVAL
#
# 同月份 + 同 Customer ID
# 只算一個應繳店家
# ============================================================

expected_submission = (
    expected_submission
    .drop_duplicates(
        subset=[
            "EXPECTED_KEY"
        ],
        keep="first",
    )
    .reset_index(
        drop=True
    )
)

# ============================================================
# 11. ACTUAL UPLOAD KEYS
# ============================================================

actual_upload[
    "OUTLET_TRACKING_KEY"
] = (
    actual_upload[
        "店家編號"
    ]
    .map(
        norm_id_key
    )
)


actual_upload[
    "UPLOAD_KEY"
] = (
    actual_upload[
        "PERIOD_KEY"
    ]
    + "|"
    + actual_upload[
        "OUTLET_TRACKING_KEY"
    ]
)


# ============================================================
# 12. FILTER SELECTED MONTH
# ============================================================

actual_upload_month = (
    actual_upload[
        actual_upload[
            "PERIOD_KEY"
        ]
        == selected_period
    ]
    .copy()
)


# ============================================================
# 13. STATUS PRIORITY
#
# SUCCESS > FAILED
# ============================================================

actual_upload_month[
    "_STATUS_PRIORITY"
] = (
    actual_upload_month[
        "狀態"
    ]
    .map({
        "SUCCESS": 2,
        "FAILED": 1,
    })
    .fillna(0)
    .astype(int)
)


# ============================================================
# 14. DUPLICATE UPLOAD PROCESSING
#
# 同月份、同業務、同合約、同店家
# 如果有 SUCCESS，就保留 SUCCESS
# ============================================================

if actual_upload_month.empty:

    actual_upload_best = (
        actual_upload_month
        .drop(
            columns=[
                "_STATUS_PRIORITY"
            ],
            errors="ignore",
        )
        .copy()
    )

else:

    actual_upload_best = (
        actual_upload_month
        .sort_values(
            by=[
                "UPLOAD_KEY",
                "_STATUS_PRIORITY",
            ],
            ascending=[
                True,
                False,
            ],
            na_position="last",
        )
        .drop_duplicates(
            subset=[
                "UPLOAD_KEY"
            ],
            keep="first",
        )
        .drop(
            columns=[
                "_STATUS_PRIORITY"
            ],
            errors="ignore",
        )
        .reset_index(
            drop=True
        )
    )


# ============================================================
# 15. REQUIRED UPLOAD COLUMNS
# ============================================================

required_upload_columns = [
    "UPLOAD_KEY",
    "PERIOD_KEY",
    "檔案",
    "辨識格式",
    "狀態",
    "錯誤",
    "原始筆數",
    "年月",
    "檔名格式",
    "業務代號",
    "合約編號",
    "店家編號",
    "分店/Rawdata Name",
]


for column in required_upload_columns:

    if column not in actual_upload_best.columns:

        actual_upload_best[
            column
        ] = pd.NA


# ============================================================
# 16. EXPECTED VS ACTUAL
# ============================================================

submission_detail = (
    expected_submission
    .merge(
        actual_upload_best[
            required_upload_columns
        ],
        how="left",
        left_on="EXPECTED_KEY",
        right_on="UPLOAD_KEY",
        suffixes=(
            "",
            "_UPLOAD",
        ),
    )
)


# ============================================================
# 17. SUBMISSION STATUS
# ============================================================

def get_submission_status(row):

    if pd.isna(
        row.get(
            "檔案"
        )
    ):
        return "MISSING"

    if (
        row.get(
            "狀態"
        )
        == "SUCCESS"
    ):
        return "SUCCESS"

    return "FAILED"


submission_detail[
    "SUBMISSION_STATUS"
] = (
    submission_detail
    .apply(
        get_submission_status,
        axis=1,
    )
)


# ============================================================
# 18. UNMATCHED UPLOAD
#
# 有上傳，但是找不到 Customer Mapping 對應
# ============================================================

matched_upload_keys = set(
    submission_detail[
        "UPLOAD_KEY"
    ]
    .dropna()
    .astype(str)
)


unmatched_uploads = (
    actual_upload_best[
        ~actual_upload_best[
            "UPLOAD_KEY"
        ]
        .astype(str)
        .isin(
            matched_upload_keys
        )
    ]
    .copy()
)


unmatched_upload_count = len(
    unmatched_uploads
)


# ============================================================
# 19. KPI COUNTS
# ============================================================

expected_count = len(
    expected_submission
)


success_count = int(
    submission_detail[
        "SUBMISSION_STATUS"
    ]
    .eq(
        "SUCCESS"
    )
    .sum()
)


submission_failed_count = int(
    submission_detail[
        "SUBMISSION_STATUS"
    ]
    .eq(
        "FAILED"
    )
    .sum()
)


missing_count = int(
    submission_detail[
        "SUBMISSION_STATUS"
    ]
    .eq(
        "MISSING"
    )
    .sum()
)


# ============================================================
# 20. OVERALL COMPLETION
# ============================================================

if expected_count > 0:

    overall_completion = (
        success_count
        /
        expected_count
    )

else:

    overall_completion = 0


# ============================================================
# MONTHLY SUBMISSION DASHBOARD
# ============================================================

st.markdown("---")


if selected_period:

    st.markdown(
        f"### 🔄 {selected_period[:4]} / "
        f"{selected_period[4:]} 繳交進度"
    )

else:

    st.markdown(
        "### 🔄 繳交進度"
    )


# ============================================================
# 21. SUBMISSION KPI
# ============================================================

s1, s2, s3, s4, s5 = (
    st.columns(5)
)


with s1:

    st.metric(
        "📋 本月應繳 (待確認FY27合約數!)",
        f"{expected_count:,}",
    )


with s2:

    st.metric(
        "✔️ Submission Successful (成功繳交)",
        f"{success_count:,}",
    )


with s3:

    st.metric(
        "❌ Submission Failed (上傳失敗)",
        f"{submission_failed_count:,}",
    )


with s4:

    st.metric(
        "⏳ Missing Submission (尚未繳交)",
        f"{missing_count:,}",
    )


with s5:

    st.metric(
        "⚠️ Error (無法識別)",
        f"{unmatched_upload_count:,}",
    )


# ============================================================
# 22. OVERALL SUBMISSION PROGRESS
# ============================================================

st.markdown(
    "#### Overall Submission Progress"
)


progress_col1, progress_col2 = st.columns(
    [5, 1],
    vertical_alignment="center",
)


with progress_col1:

    st.progress(
        max(
            0.0,
            min(
                1.0,
                overall_completion,
            ),
        )
    )


with progress_col2:

    st.markdown(
        f"### {overall_completion:.1%}"
    )


st.caption(
    f"{success_count:,} / "
    f"{expected_count:,} stores completed"
)


# ============================================================
# 23. SALES SUBMISSION TABLE
# ============================================================

sales_submission = (
    submission_detail
    .groupby(
        [
            "Sales ID",
            "Sales",
        ],
        dropna=False,
        as_index=False,
    )
    .agg(

        應繳=(
            "EXPECTED_KEY",
            "count",
        ),

        成功=(
            "SUBMISSION_STATUS",
            lambda x:
                int(
                    (
                        x == "SUCCESS"
                    )
                    .sum()
                ),
        ),

        失敗=(
            "SUBMISSION_STATUS",
            lambda x:
                int(
                    (
                        x == "FAILED"
                    )
                    .sum()
                ),
        ),

        未繳=(
            "SUBMISSION_STATUS",
            lambda x:
                int(
                    (
                        x == "MISSING"
                    )
                    .sum()
                ),
        ),
    )
)


# ============================================================
# 24. COMPLETION RATE
# ============================================================

sales_submission[
    "完成率_RAW"
] = (
    sales_submission[
        "成功"
    ]
    /
    sales_submission[
        "應繳"
    ]
)


sales_submission[
    "完成率_RAW"
] = (
    sales_submission[
        "完成率_RAW"
    ]
    .fillna(0)
)


sales_submission[
    "完成率"
] = (
    sales_submission[
        "完成率_RAW"
    ]
    .apply(
        lambda x:
            f"{x:.1%}"
    )
)


# ============================================================
# 25. SORT SALES
# ============================================================

if not sales_submission.empty:

    sales_submission = (
        sales_submission
        .sort_values(
            by=[
                "完成率_RAW",
                "未繳",
            ],
            ascending=[
                True,
                False,
            ],
            na_position="last",
        )
        .reset_index(
            drop=True
        )
    )


# ============================================================
# SALES SUBMISSION PROGRESS
# Compact Display
# ============================================================

st.markdown(
    "#### 👥 業務繳交進度"
)


sales_progress_display = (
    sales_submission[
        [
            "Sales ID",
            "Sales",
            "應繳",
            "成功",
            "失敗",
            "未繳",
            "完成率",
        ]
    ]
    .copy()
)


# ============================================================
# Dynamic table height
# ============================================================

table_height = min(
    420,
    max(
        160,
        38 + len(sales_progress_display) * 35,
    ),
)


# ============================================================
# Compact layout
# ============================================================

col1, col2 = st.columns(
    [3, 2],
)


with col1:

    st.dataframe(
        sales_progress_display,
        hide_index=True,
        height=table_height,
        width="stretch",

        column_config={

            "Sales ID":
                st.column_config.TextColumn(
                    "Sales ID",
                    width="small",
                ),

            "Sales":
                st.column_config.TextColumn(
                    "業務員",
                    width="medium",
                ),

            "應繳":
                st.column_config.NumberColumn(
                    "應繳",
                    width="small",
                    format="%d",
                ),

            "成功":
                st.column_config.NumberColumn(
                    "成功",
                    width="small",
                    format="%d",
                ),

            "失敗":
                st.column_config.NumberColumn(
                    "失敗",
                    width="small",
                    format="%d",
                ),

            "未繳":
                st.column_config.NumberColumn(
                    "未繳",
                    width="small",
                    format="%d",
                ),

            "完成率":
                st.column_config.TextColumn(
                    "完成率",
                    width="small",
                ),

            "狀態":
                st.column_config.TextColumn(
                    "狀態",
                    width="medium",
                ),
        },
    )


# ============================================================
# 28. SHOP DETAIL
# ============================================================

st.markdown(
    "#### 🍩 店家繳交明細"
)


shop_detail = (
    submission_detail[
        [
            "Sales ID",
            "Sales",
            "Contract JDE",
            "Contract NAME",
            "Outlet No",
            "Outlet NAME",
            "檔案",
            "辨識格式",
            "SUBMISSION_STATUS",
            "錯誤",
        ]
    ]
    .copy()
)


shop_detail.insert(
    0,
    "年月",
    selected_period,
)


shop_detail = (
    shop_detail
    .rename(
        columns={

            "Sales ID":
                "業務代號",

            "Sales":
                "業務員",

            "Contract JDE":
                "合約編號",

            "Contract NAME":
                "合約名稱",

            "Outlet No":
                "店家編號",

            "Outlet NAME":
                "店家名稱",

            "SUBMISSION_STATUS":
                "繳交狀態",
        }
    )
)


# ============================================================
# 29. STATUS FILTER
# ============================================================

status_filter = st.multiselect(
    "篩選繳交狀態",
    options=[
        "SUCCESS",
        "FAILED",
        "MISSING",
    ],
    default=[
        "SUCCESS",
        "FAILED",
        "MISSING",
    ],
    key="submission_status_filter",
)


filtered_shop_detail = (
    shop_detail[
        shop_detail[
            "繳交狀態"
        ]
        .isin(
            status_filter
        )
    ]
)


st.dataframe(
    filtered_shop_detail,
    use_container_width=True,
    hide_index=True,
    height=450,
)


# ============================================================
# 30. UNMATCHED UPLOAD
# ============================================================

if unmatched_upload_count > 0:

    st.warning(
        f"⚠️ 有 {unmatched_upload_count:,} 個上傳檔案"
        "無法與 Customer Mapping 對應。"
    )


    with st.expander(
        "查看無法識別的上傳檔案"
    ):

        unmatched_columns = [
            "年月",
            "業務代號",
            "合約編號",
            "店家編號",
            "分店/Rawdata Name",
            "檔案",
            "辨識格式",
            "狀態",
            "錯誤",
            "UPLOAD_KEY",
        ]


        unmatched_columns = [
            column
            for column
            in unmatched_columns
            if column
            in unmatched_uploads.columns
        ]


        st.dataframe(
            unmatched_uploads[
                unmatched_columns
            ],
            use_container_width=True,
            hide_index=True,
        )


# ============================================================
# FILE UPLOAD STATUS
# Technical detail only
# ============================================================

with st.expander(
    "📁 檔案上傳狀況 / Processing Log",
    expanded=False,
):

    upload_health_columns = [
        "檔案",
        "辨識格式",
        "狀態",
        "原始筆數",
        "業務代號",
        "合約編號",
        "年月",
        "店家編號",
        "分店/Rawdata Name",
        "檔名格式",
        "錯誤",
    ]


    upload_health_columns = [
        column
        for column in upload_health_columns
        if column in upload_log.columns
    ]


    upload_health = (
        upload_log[
            upload_health_columns
        ]
        .copy()
    )


    st.dataframe(
        upload_health,
        use_container_width=True,
        hide_index=True,
        height=400,
    )

# ============================================================
# 32. FILE FAILURE WARNING
# ============================================================

failed_uploads = (
    upload_log[
        upload_log[
            "狀態"
        ]
        == "FAILED"
    ]
)


if len(
    failed_uploads
) > 0:

    st.error(
        f"⚠️ 有 {len(failed_uploads):,} 個檔案處理失敗，"
        "請至「檔案上傳狀況」查看錯誤訊息。"
    )



# ============================================================
# DEBUG
#
# 測試階段先保留
# ============================================================

with st.expander(
    "🔧 Submission Tracking Debug"
):

    st.write(
        "Selected Period:",
        selected_period,
    )


    st.write(
        "Expected Submission"
    )


    st.dataframe(
        expected_submission[
            [
                "Sales ID",
                "Contract JDE",
                "Outlet No",
                "PERIOD_KEY",
                "EXPECTED_KEY",
            ]
        ],
        use_container_width=True,
        hide_index=True,
        height=250,
    )


    st.write(
        "Actual Upload"
    )


    actual_debug_columns = [
        "業務代號",
        "合約編號",
        "店家編號",
        "PERIOD_KEY",
        "UPLOAD_KEY",
        "狀態",
        "檔案",
    ]


    actual_debug_columns = [
        column
        for column
        in actual_debug_columns
        if column
        in actual_upload_best.columns
    ]


    st.dataframe(
        actual_upload_best[
            actual_debug_columns
        ],
        use_container_width=True,
        hide_index=True,
        height=250,
    )



# ============================================================
# AUDIT COLUMNS
#
# 用於 Preview / Unmapped / Audit 顯示
# ============================================================

audit_columns = [
    "SOURCE_FILE",
    "SOURCE_ROW",
    "TEMPLATE_TYPE",

    "FILE_SALES_ID",
    "FILE_CONTRACT_JDE",
    "FILE_PERIOD",
    "FILE_OUTLET_NO",
    "FILE_RAWDATA_NAME",

    "RAW_CUSTOMER",
    "RAW_ROW_CUSTOMER",

    "RAW_SKU",

    "QTY",

    # FIX #11
    "RAW_UNIT",
    "EXCLUDE_REASON",

    "CUSTOMER_MAPPING_STATUS",
    "SKU_MAPPING_STATUS",

    "SALES_ID_CHECK",
    "CONTRACT_CHECK",
    "OUTLET_CHECK",
    "RAWDATA_NAME_CHECK",
]


# ============================================================
# 只保留 detail 裡實際存在的欄位
#
# 避免某些 Template 沒有特定欄位時出現 KeyError
# ============================================================

audit_columns = [
    column
    for column
    in audit_columns
    if column in detail.columns
]


# ============================================================
# STEP 4 - DATA PREVIEW
# ============================================================

section_header(
    "4",
    "Data Preview",
    "Review final output, unmapped records and mapping exceptions",
)
tabs = st.tabs([
    "最終報表",
    "Customer Unmapped",
    "SKU Unmapped",
    "全部 Unmapped",
    "上傳明細",
   # "Customer Mapping 重複",
   # "SKU Mapping 重複",
])


# Final Report
with tabs[0]:
    st.dataframe(
        final_report_sorted,
        use_container_width=True,
        hide_index=True,
        height=550,
    )


# Customer Unmapped
with tabs[1]:
    mask = (
        detail[
            "CUSTOMER_MAPPING_STATUS"
        ]
        .eq("UNMAPPED")
    )

    preview = pd.concat(
        [
            detail.loc[
                mask,
                audit_columns,
            ].reset_index(
                drop=True
            ),

            final_report.loc[
                mask
            ].reset_index(
                drop=True
            ),
        ],
        axis=1,
    )

    st.write(
        f"共 {len(preview):,} 筆"
    )

    st.dataframe(
        preview,
        use_container_width=True,
        hide_index=True,
        height=520,
    )


# SKU Unmapped
with tabs[2]:
    mask = (
        detail[
            "SKU_MAPPING_STATUS"
        ]
        .eq("UNMAPPED")
    )

    preview = pd.concat(
        [
            detail.loc[
                mask,
                audit_columns,
            ].reset_index(
                drop=True
            ),

            final_report.loc[
                mask
            ].reset_index(
                drop=True
            ),
        ],
        axis=1,
    )

    st.write(
        f"共 {len(preview):,} 筆"
    )

    st.dataframe(
        preview,
        use_container_width=True,
        hide_index=True,
        height=520,
    )


# All Unmapped
with tabs[3]:
    mask = (
        detail[
            "CUSTOMER_MAPPING_STATUS"
        ].eq("UNMAPPED")
        |
        detail[
            "SKU_MAPPING_STATUS"
        ].eq("UNMAPPED")
    )

    preview = pd.concat(
        [
            detail.loc[
                mask,
                audit_columns,
            ].reset_index(
                drop=True
            ),

            final_report.loc[
                mask
            ].reset_index(
                drop=True
            ),
        ],
        axis=1,
    )

    st.write(
        f"共 {len(preview):,} 筆"
    )

    st.dataframe(
        preview,
        use_container_width=True,
        hide_index=True,
        height=520,
    )


# Upload Log
with tabs[4]:
    st.dataframe(
        upload_log,
        use_container_width=True,
        hide_index=True,
        height=520,
    )


# ============================================================
# STEP 5 - DATA CLEANSING
#
# 目的：
# 最終報表只保留 Whisky / Brandy。
#
# 規則：
# 1. 品類本身就是 Whisky / Brandy        → KEEP
# 2. 品類是 Others / 空白 / 0 等不明值    → 用品名、統一品項名稱、
#    品牌、製造商的關鍵字判斷：
#       - 只命中 Whisky 關鍵字          → RECLASSIFIED (Whisky)
#       - 只命中 Brandy 關鍵字          → RECLASSIFIED (Brandy)
#       - 兩邊都命中                    → REVIEW（不放進報表，請人工確認）
#       - 都沒命中                      → DROPPED
# 3. 品類是其他明確品類（Wine / Vodka…）→ DROPPED
# 4. 品類 = 排除（箱 / 罐 等刻意排除單位）→ DROPPED
#
# 所有判斷結果都保留在 Cleansing Log，可以回頭檢查。
# 關鍵字清單可在下方直接修改，或在畫面上「自訂關鍵字」補充。
# ============================================================

# ------------------------------------------------------------
# 5.1 Keyword Settings
# ------------------------------------------------------------

# 一看就知道是威士忌的通用詞（優先權最高）
WHISKY_GENERIC_KEYWORDS = [
    "威士忌",
    "WHISKY",
    "WHISKEY",
    "單一麥芽",
    "單一純麥",
    "SINGLE MALT",
    "BLENDED MALT",
    "純麥",
    "調和麥芽",
    "SCOTCH",
    "BOURBON",
    "波本",
]

# 威士忌品牌 / 酒廠（品類不明時輔助判斷）
WHISKY_BRAND_KEYWORDS = [
    "約翰走路", "JOHNNIE WALKER", "黑牌", "紅牌", "藍牌", "綠牌",
    "麥卡倫", "MACALLAN",
    "格蘭菲迪", "GLENFIDDICH",
    "百富", "BALVENIE",
    "格蘭利威", "GLENLIVET",
    "格蘭傑", "GLENMORANGIE",
    "格蘭冠", "GLEN GRANT",
    "格蘭花格", "GLENFARCLAS",
    "格蘭多納", "GLENDRONACH",
    "起瓦士", "CHIVAS",
    "皇家禮炮", "ROYAL SALUTE",
    "蘇格登", "SINGLETON",
    "慕赫", "MORTLACH",
    "泰斯卡", "TALISKER",
    "樂加維林", "LAGAVULIN",
    "卡爾里拉", "CAOL ILA",
    "拉弗格", "LAPHROAIG",
    "雅柏", "ARDBEG",
    "波摩", "BOWMORE",
    "布萊迪", "BRUICHLADDICH",
    "布納哈本", "BUNNAHABHAIN",
    "大摩", "DALMORE",
    "歐肯", "AUCHENTOSHAN",
    "汀士頓", "DEANSTON",
    "噶瑪蘭", "KAVALAN",
    "山崎", "YAMAZAKI",
    "白州", "HAKUSHU",
    "響", "HIBIKI",
    "余市", "YOICHI",
    "宮城峽", "MIYAGIKYO",
    "竹鶴", "TAKETSURU",
    "知多", "CHITA",
    "傑克丹尼", "JACK DANIEL",
    "野火雞", "WILD TURKEY",
    "金賓", "JIM BEAM",
    "美格", "MAKER'S MARK", "MAKERS MARK",
    "尊美醇", "JAMESON",
    "帝王", "DEWAR",
    "威雀", "FAMOUS GROUSE",
    "順風", "CUTTY SARK",
    "百齡罈", "BALLANTINE",
]

# 一看就知道是白蘭地的通用詞（優先權最高）
BRANDY_GENERIC_KEYWORDS = [
    "白蘭地",
    "BRANDY",
    "干邑",
    "COGNAC",
    "雅瑪邑",
    "雅馬邑",
    "ARMAGNAC",
    "VSOP",
    "V.S.O.P",
    "XO",
    "X.O",
]

# 白蘭地品牌（品類不明時輔助判斷）
BRANDY_BRAND_KEYWORDS = [
    "軒尼詩", "HENNESSY",
    "人頭馬", "REMY MARTIN", "RÉMY MARTIN",
    "馬爹利", "MARTELL",
    "拿破崙", "NAPOLEON", "COURVOISIER",
    "卡慕", "CAMUS",
    "御鹿", "HINE",
    "法拉賓", "FRAPIN",
    "路易十三", "LOUIS XIII",
    "拉森", "LARSEN",
    "百事吉", "BISQUIT",
]

# 出現這些字就不靠「品牌」判斷（避免周邊商品或其他酒類被誤判）
# 注意：通用詞（例如「威士忌」）仍然優先
NON_SPIRIT_KEYWORDS = [
    "啤酒", "BEER",
    "葡萄酒", "紅酒", "白酒", "WINE",
    "香檳", "CHAMPAGNE",
    "清酒", "SAKE",
    "伏特加", "VODKA",
    "琴酒",
    "蘭姆",
    "龍舌蘭", "TEQUILA",
    "利口酒", "LIQUEUR",
    "高粱",
    "杯", "GLASS",
    "禮袋", "提袋", "贈品",
]

# 品類「不明」的值：這些需要用關鍵字重新判斷
UNCLEAR_CATEGORY_VALUES = {
    "",
    "0",
    "OTHER",
    "OTHERS",
    "其他",
    "其它",
    "NAN",
    "NONE",
    "NULL",
    "NA",
    "UNKNOWN",
    "UNMAPPED",
}

DEFAULT_WHISKY_LABEL = "Whisky"
DEFAULT_BRANDY_LABEL = "Brandy"


# ------------------------------------------------------------
# 5.2 Helpers
# ------------------------------------------------------------

def keyword_keys(keywords):

    return [
        key
        for key in (
            norm_key(keyword)
            for keyword in keywords
        )
        if key
    ]


def first_keyword_hit(text_key, keys, originals):

    for key, original in zip(keys, originals):

        if key and key in text_key:
            return original

    return ""


def category_class(category_value):
    """
    WHISKY / BRANDY / UNCLEAR / EXCLUDED / OTHER
    """

    key = norm_key(category_value)

    if key == norm_key(EXCLUDED_CATEGORY_LABEL):
        return "EXCLUDED"

    if key in UNCLEAR_CATEGORY_VALUES:
        return "UNCLEAR"

    if "WHISK" in key or "威士忌" in key:
        return "WHISKY"

    if (
        "BRANDY" in key
        or "白蘭地" in key
        or "COGNAC" in key
        or "干邑" in key
        or "ARMAGNAC" in key
    ):
        return "BRANDY"

    return "OTHER"


def build_keyword_rules(extra_whisky, extra_brandy):

    whisky_generic = WHISKY_GENERIC_KEYWORDS + extra_whisky
    brandy_generic = BRANDY_GENERIC_KEYWORDS + extra_brandy

    return {
        "whisky_generic": (keyword_keys(whisky_generic), [k for k in whisky_generic if norm_key(k)]),
        "brandy_generic": (keyword_keys(brandy_generic), [k for k in brandy_generic if norm_key(k)]),
        "whisky_brand": (keyword_keys(WHISKY_BRAND_KEYWORDS), [k for k in WHISKY_BRAND_KEYWORDS if norm_key(k)]),
        "brandy_brand": (keyword_keys(BRANDY_BRAND_KEYWORDS), [k for k in BRANDY_BRAND_KEYWORDS if norm_key(k)]),
        "non_spirit": (keyword_keys(NON_SPIRIT_KEYWORDS), [k for k in NON_SPIRIT_KEYWORDS if norm_key(k)]),
    }


def classify_by_keywords(text_key, rules):
    """
    Returns (result_class, reason)
    result_class: WHISKY / BRANDY / BOTH / NONE
    """

    whisky_hit = first_keyword_hit(text_key, *rules["whisky_generic"])
    brandy_hit = first_keyword_hit(text_key, *rules["brandy_generic"])

    # 1. Generic words first
    if whisky_hit and brandy_hit:
        return "BOTH", f"同時命中：{whisky_hit} / {brandy_hit}"

    if whisky_hit:
        return "WHISKY", f"關鍵字：{whisky_hit}"

    if brandy_hit:
        return "BRANDY", f"關鍵字：{brandy_hit}"

    # 2. Brand names, unless it looks like another product type
    non_spirit_hit = first_keyword_hit(text_key, *rules["non_spirit"])

    if non_spirit_hit:
        return "NONE", f"非烈酒關鍵字：{non_spirit_hit}"

    whisky_brand_hit = first_keyword_hit(text_key, *rules["whisky_brand"])
    brandy_brand_hit = first_keyword_hit(text_key, *rules["brandy_brand"])

    if whisky_brand_hit and brandy_brand_hit:
        return "BOTH", f"同時命中品牌：{whisky_brand_hit} / {brandy_brand_hit}"

    if whisky_brand_hit:
        return "WHISKY", f"品牌：{whisky_brand_hit}"

    if brandy_brand_hit:
        return "BRANDY", f"品牌：{brandy_brand_hit}"

    return "NONE", "沒有威士忌 / 白蘭地關鍵字"


def pick_label(categories, target_class, default_label):
    """
    沿用報表裡已經在用的品類寫法（例如 WHISKY / Whiskey），
    讓重新分類的資料和原本的資料寫法一致。
    """

    labels = [
        norm_text(value)
        for value in categories
        if category_class(value) == target_class
    ]

    if not labels:
        return default_label

    return pd.Series(labels).value_counts().index[0]


def cleanse_report(report, extra_whisky=None, extra_brandy=None):

    extra_whisky = extra_whisky or []
    extra_brandy = extra_brandy or []

    rules = build_keyword_rules(
        extra_whisky,
        extra_brandy,
    )

    whisky_label = pick_label(
        report["品類"],
        "WHISKY",
        DEFAULT_WHISKY_LABEL,
    )

    brandy_label = pick_label(
        report["品類"],
        "BRANDY",
        DEFAULT_BRANDY_LABEL,
    )

    text_columns = [
        column
        for column in [
            "統一品項名稱",
            "品項",
            "品牌",
            "製造商",
        ]
        if column in report.columns
    ]

    search_text = (
        report[text_columns]
        .fillna("")
        .astype(str)
        .agg(" ".join, axis=1)
        .map(norm_key)
    )

    cache = {}
    results = []

    for category_value, text_key in zip(
        report["品類"],
        search_text,
    ):

        category_type = category_class(category_value)

        if category_type == "WHISKY":
            results.append(("KEEP", category_value, "品類 = Whisky"))
            continue

        if category_type == "BRANDY":
            results.append(("KEEP", category_value, "品類 = Brandy"))
            continue

        if category_type == "EXCLUDED":
            results.append(("DROPPED", pd.NA, "刻意排除的單位（箱 / 罐 等）"))
            continue

        if category_type == "OTHER":
            results.append(("DROPPED", pd.NA, f"品類 = {norm_text(category_value)}"))
            continue

        # UNCLEAR: Others / 空白 / 0 → keyword check
        if text_key not in cache:
            cache[text_key] = classify_by_keywords(text_key, rules)

        keyword_class, reason = cache[text_key]

        if keyword_class == "WHISKY":
            results.append(("RECLASSIFIED", whisky_label, reason))

        elif keyword_class == "BRANDY":
            results.append(("RECLASSIFIED", brandy_label, reason))

        elif keyword_class == "BOTH":
            results.append(("REVIEW", pd.NA, reason))

        else:
            results.append(("DROPPED", pd.NA, f"品類不明，{reason}"))

    log = report.copy()

    log.insert(
        0,
        "原始品類",
        report["品類"],
    )

    log["清洗結果"] = [result[0] for result in results]
    log["清洗後品類"] = [result[1] for result in results]
    log["判斷依據"] = [result[2] for result in results]

    keep_mask = log["清洗結果"].isin(
        [
            "KEEP",
            "RECLASSIFIED",
        ]
    )

    cleansed = report.loc[keep_mask].copy()

    cleansed["品類"] = log.loc[
        keep_mask,
        "清洗後品類",
    ].values

    return cleansed, log


def parse_keyword_input(text):

    return [
        item.strip()
        for item in re.split(r"[,，、\n]+", text or "")
        if item.strip()
    ]


# ------------------------------------------------------------
# 5.3 UI
# ------------------------------------------------------------

st.divider()

section_header(
    "5",
    "Data Cleansing",
    "只保留 Whisky / Brandy；Others、空白、0 用品名關鍵字重新判斷",
)


with st.expander(
    "🔑 自訂關鍵字（補充判斷用）",
    expanded=False,
):

    st.caption(
        "多個關鍵字用逗號分隔。新增的字會被當成「通用詞」，"
        "只要品名裡出現，就會歸到該品類。"
    )

    extra_whisky_text = st.text_input(
        "額外 Whisky 關鍵字",
        value="",
        key="extra_whisky_keywords",
        placeholder="例如：Highland, 高地",
    )

    extra_brandy_text = st.text_input(
        "額外 Brandy 關鍵字",
        value="",
        key="extra_brandy_keywords",
        placeholder="例如：Calvados",
    )


cleansed_report, cleansing_log = cleanse_report(
    final_report,
    extra_whisky=parse_keyword_input(extra_whisky_text),
    extra_brandy=parse_keyword_input(extra_brandy_text),
)


cleansed_report_sorted = sort_final_report(
    cleansed_report
)


cleanse_counts = (
    cleansing_log["清洗結果"]
    .value_counts()
)

kept_count = int(cleanse_counts.get("KEEP", 0))
reclassified_count = int(cleanse_counts.get("RECLASSIFIED", 0))
dropped_count = int(cleanse_counts.get("DROPPED", 0))
review_count = int(cleanse_counts.get("REVIEW", 0))


c1, c2, c3, c4, c5 = st.columns(5)

with c1:
    st.metric("📄 清洗前筆數", f"{len(final_report):,}")

with c2:
    st.metric("🥃 保留筆數", f"{len(cleansed_report):,}")

with c3:
    st.metric("🔁 重新分類", f"{reclassified_count:,}")

with c4:
    st.metric("🗑️ 剔除", f"{dropped_count:,}")

with c5:
    st.metric("⚠️ 待確認", f"{review_count:,}")


if review_count > 0:

    st.warning(
        f"有 {review_count:,} 筆同時命中 Whisky 與 Brandy 關鍵字，"
        "沒有放進清洗後報表，請到「待確認」分頁檢查。"
    )


# 品類不明、且沒被判斷為 Whisky / Brandy 的資料
# → 最可能「漏判」的地方
unclear_dropped = cleansing_log[
    cleansing_log["清洗結果"].eq("DROPPED")
    &
    cleansing_log["原始品類"].map(category_class).eq("UNCLEAR")
]


cleansing_tabs = st.tabs([
    "清洗後報表",
    "重新分類",
    "待確認",
    "Others / 空白 被剔除",
    "品類統計",
])


log_display_columns = [
    column
    for column in [
        "原始品類",
        "清洗後品類",
        "清洗結果",
        "判斷依據",
        "統一品項名稱",
        "品項",
        "品牌",
        "製造商",
        "店家編號",
        "店家名稱",
        "銷量(瓶)",
        "年",
        "月",
    ]
    if column in cleansing_log.columns
]


with cleansing_tabs[0]:

    st.dataframe(
        cleansed_report_sorted,
        use_container_width=True,
        hide_index=True,
        height=500,
    )


with cleansing_tabs[1]:

    st.caption(
        "原本是 Others / 空白 / 0，依關鍵字改成 Whisky 或 Brandy 的資料。"
    )

    st.dataframe(
        cleansing_log.loc[
            cleansing_log["清洗結果"].eq("RECLASSIFIED"),
            log_display_columns,
        ],
        use_container_width=True,
        hide_index=True,
        height=450,
    )


with cleansing_tabs[2]:

    st.dataframe(
        cleansing_log.loc[
            cleansing_log["清洗結果"].eq("REVIEW"),
            log_display_columns,
        ],
        use_container_width=True,
        hide_index=True,
        height=450,
    )


with cleansing_tabs[3]:

    st.caption(
        "品類不明、也找不到 Whisky / Brandy 關鍵字而被剔除的品項。"
        "如果這裡有應該保留的酒，請在「自訂關鍵字」補上，"
        "或更新 SKU Mapping 的 CATEGORY。"
    )

    unclear_dropped_summary = (
        unclear_dropped
        .groupby(
            [
                column
                for column in [
                    "原始品類",
                    "統一品項名稱",
                    "品項",
                    "品牌",
                ]
                if column in unclear_dropped.columns
            ],
            dropna=False,
            as_index=False,
        )
        .agg(
            筆數=("清洗結果", "size"),
            銷量合計=("銷量(瓶)", "sum"),
        )
        .sort_values(
            by="銷量合計",
            ascending=False,
        )
    )

    st.dataframe(
        unclear_dropped_summary,
        use_container_width=True,
        hide_index=True,
        height=450,
    )


with cleansing_tabs[4]:

    category_summary = (
        cleansing_log
        .assign(
            原始品類=cleansing_log["原始品類"].fillna("(空白)"),
            清洗後品類=cleansing_log["清洗後品類"].fillna("—"),
        )
        .groupby(
            [
                "原始品類",
                "清洗結果",
                "清洗後品類",
            ],
            dropna=False,
            as_index=False,
        )
        .agg(
            筆數=("清洗結果", "size"),
            銷量合計=("銷量(瓶)", "sum"),
        )
        .sort_values(
            by=["清洗結果", "筆數"],
            ascending=[True, False],
        )
    )

    st.dataframe(
        category_summary,
        use_container_width=True,
        hide_index=True,
        height=450,
    )


# ============================================================
# STEP 6 - ITEM CODE
#
# 上傳獨立的 Item Code 對照檔，
# 依「統一品項名稱」比對；比對不到再用「品項」(原始品名) 比對。
#
# IMPORTANT:
# - LEFT JOIN，不會刪除或增加清洗後報表的資料列
# - 同一個品名在對照檔出現多次時，以第一筆為準，
#   並列在「Item Code 重複」讓你檢查
# ============================================================

ITEM_CODE_COLUMN_ALIASES = [
    "Item Code",
    "ItemCode",
    "Item No",
    "Item Number",
    "Item#",
    "JDE Item",
    "JDE Item Code",
    "Short Item",
    "SKU Code",
    "Product Code",
    "料號",
    "品號",
    "商品代號",
    "商品編號",
    "產品編號",
    "產品代號",
]

ITEM_NAME_COLUMN_ALIASES = [
    "Mapping Name",
    "統一品項名稱",
    "SKU Name",
    "Item Name",
    "Item Description",
    "Description",
    "Product Name",
    "品項",
    "品名",
    "商品名稱",
    "產品名稱",
]


def guess_column(columns, aliases):

    normalized = {
        norm_key(column): column
        for column in columns
    }

    for alias in aliases:

        key = norm_key(alias)

        if key in normalized:
            return normalized[key]

    for alias in aliases:

        key = norm_key(alias)

        for column_key, column in normalized.items():

            if key and key in column_key:
                return column

    return None


def attach_item_code(report, item_table, code_column, name_column):

    lookup = item_table[[name_column, code_column]].copy()

    lookup["ITEM_KEY"] = lookup[name_column].map(norm_key)

    lookup[code_column] = lookup[code_column].map(norm_id_key)

    lookup = lookup[
        lookup["ITEM_KEY"].ne("")
        &
        lookup[code_column].ne("")
    ]

    duplicate_keys = lookup["ITEM_KEY"].duplicated(keep=False)

    duplicates = (
        lookup.loc[duplicate_keys]
        .sort_values("ITEM_KEY")
        .drop(columns=["ITEM_KEY"])
        .reset_index(drop=True)
    )

    code_by_key = (
        lookup
        .drop_duplicates(subset=["ITEM_KEY"], keep="first")
        .set_index("ITEM_KEY")[code_column]
    )

    output = report.copy()

    mapping_key = output["統一品項名稱"].map(norm_key)
    raw_key = output["品項"].map(norm_key)

    by_mapping_name = mapping_key.map(code_by_key)
    by_raw_name = raw_key.map(code_by_key)

    item_code = by_mapping_name.fillna(by_raw_name)

    match_method = pd.Series(
        "UNMAPPED",
        index=output.index,
    )

    match_method[by_raw_name.notna()] = "品項"
    match_method[by_mapping_name.notna()] = "統一品項名稱"

    insert_at = (
        list(output.columns).index("統一品項名稱") + 1
        if "統一品項名稱" in output.columns
        else len(output.columns)
    )

    output.insert(insert_at, "Item Code", item_code)

    output["Item Code 對應方式"] = match_method

    if len(output) != len(report):
        raise ValueError(
            "Item Code join row count mismatch: "
            f"Before={len(report):,}, After={len(output):,}"
        )

    return output, duplicates


st.divider()

section_header(
    "6",
    "Item Code",
    "上傳 Item Code 對照檔，加到清洗後報表",
)


item_code_file = st.file_uploader(
    "Item Code 對照檔",
    type=["xlsx", "xls", "csv"],
    key="item_code_file",
)


item_code_report = cleansed_report.copy()
item_code_unmapped = pd.DataFrame()
item_code_duplicates = pd.DataFrame()
item_code_ready = False


if item_code_file is None:

    st.info(
        "尚未上傳 Item Code 對照檔。"
        "上傳後會依「統一品項名稱」比對，比對不到再用「品項」比對。"
    )

else:

    try:

        item_code_file.seek(0)

        item_code_raw = read_mapping_file(
            item_code_file,
        )

        item_code_raw.columns = make_unique_headers(
            [norm_text(column) for column in item_code_raw.columns]
        )

        item_columns = list(item_code_raw.columns)

        guessed_code_column = guess_column(
            item_columns,
            ITEM_CODE_COLUMN_ALIASES,
        )

        guessed_name_column = guess_column(
            [c for c in item_columns if c != guessed_code_column],
            ITEM_NAME_COLUMN_ALIASES,
        )

        col_code, col_name = st.columns(2)

        with col_code:

            code_column = st.selectbox(
                "Item Code 欄位",
                options=item_columns,
                index=(
                    item_columns.index(guessed_code_column)
                    if guessed_code_column in item_columns
                    else 0
                ),
                key="item_code_column",
            )

        with col_name:

            name_options = [c for c in item_columns if c != code_column]

            name_column = st.selectbox(
                "品名欄位（用來比對）",
                options=name_options,
                index=(
                    name_options.index(guessed_name_column)
                    if guessed_name_column in name_options
                    else 0
                ),
                key="item_name_column",
            )

        (
            item_code_report,
            item_code_duplicates,
        ) = attach_item_code(
            cleansed_report,
            item_code_raw,
            code_column,
            name_column,
        )

        item_code_ready = True

    except Exception as item_error:

        st.error(
            f"Item Code 對照檔讀取失敗："
            f"{type(item_error).__name__}: {item_error}"
        )


if item_code_ready:

    item_mapped_mask = item_code_report["Item Code 對應方式"].ne("UNMAPPED")

    item_code_unmapped = (
        item_code_report.loc[~item_mapped_mask]
        .groupby(
            ["統一品項名稱", "品項", "品類"],
            dropna=False,
            as_index=False,
        )
        .agg(
            筆數=("Item Code 對應方式", "size"),
            銷量合計=("銷量(瓶)", "sum"),
        )
        .sort_values(by="銷量合計", ascending=False)
        .reset_index(drop=True)
    )

    i1, i2, i3, i4 = st.columns(4)

    with i1:
        st.metric("✅ 已對應 Item Code", f"{int(item_mapped_mask.sum()):,}")

    with i2:
        st.metric("❓ 未對應", f"{int((~item_mapped_mask).sum()):,}")

    with i3:
        st.metric("🧾 未對應品項數", f"{len(item_code_unmapped):,}")

    with i4:
        st.metric("♻️ 對照檔重複", f"{len(item_code_duplicates):,}")

    item_tabs = st.tabs([
        "含 Item Code 報表",
        "未對應品項",
        "Item Code 重複",
    ])

    with item_tabs[0]:
        st.dataframe(
            sort_final_report(item_code_report),
            use_container_width=True,
            hide_index=True,
            height=500,
        )

    with item_tabs[1]:
        st.caption("請把這些品名補進 Item Code 對照檔。")
        st.dataframe(
            item_code_unmapped,
            use_container_width=True,
            hide_index=True,
            height=450,
        )

    with item_tabs[2]:
        st.caption("同一個品名對到多個 Item Code 時，以第一筆為準。")
        st.dataframe(
            item_code_duplicates,
            use_container_width=True,
            hide_index=True,
            height=450,
        )


item_code_report_sorted = sort_final_report(
    item_code_report
)


# ============================================================
# Export Data
# ============================================================

st.divider()


# ============================================================
# STEP 7 - EXPORT
# ============================================================

section_header(
    "7",
    "Export",
    "Download final report, audit records and unmapped records",
)


# ============================================================
# 1. EXPORT PERIOD
#
# 用 selected_period 當檔名
# 如果沒有 selected_period，就用 ALL
# ============================================================

export_period = (
    str(selected_period)
    if (
        "selected_period" in locals()
        and selected_period
    )
    else "ALL"
)


# ============================================================
# 2. SAFE COLUMN HELPER
#
# 避免某些 Template 沒有特定 Audit column
# 造成 KeyError
# ============================================================

def existing_columns(
    dataframe,
    columns,
):

    return [
        column
        for column in columns
        if column in dataframe.columns
    ]


# ============================================================
# 3. DETAIL-LEVEL AUDIT COLUMNS
#
# IMPORTANT:
#
# detail = 原始 row-level
# final_report = aggregation 後資料
#
# 所以兩者不再直接 concat
# ============================================================

audit_export_columns = [

    # --------------------------------------------------------
    # Source
    # --------------------------------------------------------
    "SOURCE_FILE",
    "SOURCE_SHEET",
    "SOURCE_ROW",
    "TEMPLATE_TYPE",

    # --------------------------------------------------------
    # Filename Metadata
    # --------------------------------------------------------
    "FILE_PERIOD",
    "FILE_SALES_ID",
    "FILE_SALES_ID_AUDIT",
    "FILE_CONTRACT_JDE",
    "FILE_OUTLET_NO",
    "FILE_RAWDATA_NAME",

    # --------------------------------------------------------
    # Customer Ownership
    # --------------------------------------------------------
    "SUBMISSION_CUSTOMER_ID",
    "RESPONSIBLE_SALES_ID",
    "RESPONSIBLE_SALES",
    "RESPONSIBLE_SALES_STATUS",
    "CUSTOMER_OWNER_STATUS",

    # --------------------------------------------------------
    # Customer Mapping Result
    # --------------------------------------------------------
    "Sales ID",
    "Sales",
    "Contract JDE",
    "Contract NAME",
    "Outlet No",
    "Outlet NAME",
    "Rawdata Name",

    # --------------------------------------------------------
    # Customer Mapping Status
    # --------------------------------------------------------
    "CUSTOMER_MAPPING_STATUS",
    "OUTLET_CHECK",
    "CONTRACT_CHECK",
    "RAWDATA_NAME_CHECK",

    # --------------------------------------------------------
    # Raw Product
    # --------------------------------------------------------
    "RAW_SKU",
    "RAW_BRAND",
    "RAW_SIZE",
    "RAW_CATEGORY",
    "QTY",

    # FIX #11
    "RAW_UNIT",
    "EXCLUDE_REASON",

    # --------------------------------------------------------
    # SKU Mapping
    # --------------------------------------------------------
    "SKU_MAPPING_STATUS",
    "Mapping Name",
    "RSP",
    "Price Band",
    "Manufacturer",
    "Brand",
    "SKU Name",
    "SIZE",
    "CATEGORY",

    # --------------------------------------------------------
    # Price Audit
    # --------------------------------------------------------
    "RAW_UNIT_PRICE",
    "RAW_TOTAL_PRICE",
    "UNIT_PRICE",
    "TOTAL_PRICE",

    # --------------------------------------------------------
    # Detection Audit
    # --------------------------------------------------------
    "SOURCE_QTY_COLUMN",
    "SOURCE_PRICE_COLUMN",
]


audit_export_columns = existing_columns(
    detail,
    audit_export_columns,
)


# ============================================================
# 4. COMPLETE AUDIT DETAIL
#
# Row-level
# 不跟 final_report 橫向拼接
# ============================================================

audit_export = (
    detail[
        audit_export_columns
    ]
    .copy()
    .reset_index(
        drop=True
    )
)


# ============================================================
# 5. CUSTOMER UNMAPPED
# ============================================================

customer_unmapped_mask = (
    detail[
        "CUSTOMER_MAPPING_STATUS"
    ]
    .eq("UNMAPPED")
)


customer_unmapped_export = (
    detail.loc[
        customer_unmapped_mask,
        audit_export_columns,
    ]
    .copy()
    .reset_index(
        drop=True
    )
)


# ============================================================
# 6. SKU UNMAPPED
# ============================================================

# ============================================================
# 6. SKU UNMAPPED
# For SKU Mapping Database Update
# ============================================================

sku_unmapped_mask = (
    detail[
        "SKU_MAPPING_STATUS"
    ]
    .eq("UNMAPPED")
)


sku_unmapped_export = (
    detail.loc[
        sku_unmapped_mask,
        [
            "RAW_SKU",
        ],
    ]
    .copy()
)


# Clean SKU
sku_unmapped_export[
    "RAW_SKU"
] = (
    sku_unmapped_export[
        "RAW_SKU"
    ]
    .map(norm_text)
)


# Remove blank SKU
sku_unmapped_export = (
    sku_unmapped_export[
        sku_unmapped_export[
            "RAW_SKU"
        ]
        .ne("")
    ]
    .copy()
)


# Remove duplicated SKU
sku_unmapped_export = (
    sku_unmapped_export
    .drop_duplicates(
        subset=[
            "RAW_SKU",
        ]
    )
    .sort_values(
        by="RAW_SKU"
    )
    .reset_index(
        drop=True
    )
)


# Rename directly to SKU Mapping key
sku_unmapped_export = (
    sku_unmapped_export
    .rename(
        columns={
            "RAW_SKU":
                "SKU Name",
        }
    )
)

# ============================================================
# 7. ALL UNMAPPED
#
# Customer OR SKU Unmapped
# ============================================================

unmapped_mask = (
    customer_unmapped_mask
    |
    sku_unmapped_mask
)


unmapped = (
    detail.loc[
        unmapped_mask,
        audit_export_columns,
    ]
    .copy()
    .reset_index(
        drop=True
    )
)


# ============================================================
# 8. CUSTOMER + SKU BOTH UNMAPPED
# ============================================================

both_unmapped_mask = (
    detail[
        "CUSTOMER_MAPPING_STATUS"
    ]
    .eq("UNMAPPED")
    &
    detail[
        "SKU_MAPPING_STATUS"
    ]
    .eq("UNMAPPED")
)


both_unmapped_export = (
    detail.loc[
        both_unmapped_mask,
        audit_export_columns,
    ]
    .copy()
    .reset_index(
        drop=True
    )
)


# ============================================================
# 8B. EXCLUDED ROWS
#
# FIX #11: 刻意排除的資料列（例如 箱 / 罐 / 條 / 筆）
# ============================================================

if "EXCLUDE_REASON" in detail.columns:

    excluded_mask = (
        detail[
            "EXCLUDE_REASON"
        ]
        .fillna("")
        .astype(str)
        .str.strip()
        .ne("")
    )

else:

    excluded_mask = pd.Series(
        False,
        index=detail.index,
    )


excluded_export = (
    detail.loc[
        excluded_mask,
        audit_export_columns,
    ]
    .copy()
    .reset_index(
        drop=True
    )
)


# ============================================================
# 12. SUBMISSION TRACKER
#
# 現在真正的 submission tracking dataframe
# 是 submission_detail
#
# 不再使用舊的 submission 變數
# ============================================================

if (
    "submission_detail"
    in locals()
    and
    isinstance(
        submission_detail,
        pd.DataFrame,
    )
):

    submission_export = (
        submission_detail
        .copy()
        .reset_index(
            drop=True
        )
    )

else:

    submission_export = pd.DataFrame()


# ============================================================
# 13. SALES SUBMISSION SUMMARY
# ============================================================

if (
    "sales_submission"
    in locals()
    and
    isinstance(
        sales_submission,
        pd.DataFrame,
    )
):

    sales_submission_export = (
        sales_submission
        .copy()
        .reset_index(
            drop=True
        )
    )

else:

    sales_submission_export = (
        pd.DataFrame()
    )


# ============================================================
# 14. UNMATCHED UPLOAD
#
# 有上傳，但 Customer ID 無法對 Customer Mapping
# ============================================================

if (
    "unmatched_uploads"
    in locals()
    and
    isinstance(
        unmatched_uploads,
        pd.DataFrame,
    )
):

    unmatched_upload_export = (
        unmatched_uploads
        .copy()
        .reset_index(
            drop=True
        )
    )

else:

    unmatched_upload_export = (
        pd.DataFrame()
    )


# ============================================================
# 15. STORE RECONCILIATION
# ============================================================

if (
    "store_reconciliation"
    in locals()
    and
    isinstance(
        store_reconciliation,
        pd.DataFrame,
    )
):

    store_reconciliation_export = (
        store_reconciliation
        .copy()
        .reset_index(
            drop=True
        )
    )

else:

    store_reconciliation_export = (
        pd.DataFrame()
    )


# ============================================================
# 16. CLEAN DATAFRAME ATTRS
#
# 避免 Excel / Arrow serialization 問題
# ============================================================
filename_error_count = int(
    (
        upload_log[
            "檔名格式"
        ]
        != "OK"
    )
    .sum()
)


export_dataframes = [
    final_report,
    final_report_sorted,
    cleansing_log,
    item_code_report_sorted,
    item_code_unmapped,
    item_code_duplicates,
    upload_log,
    submission_export,
    sales_submission_export,
    unmapped,
    customer_unmapped_export,
    sku_unmapped_export,
    both_unmapped_export,
    excluded_export,
    audit_export,
    unmatched_upload_export,
    customer_duplicates,
    sku_duplicates,
    store_reconciliation_export,
]


for dataframe in export_dataframes:

    if isinstance(
        dataframe,
        pd.DataFrame,
    ):

        dataframe.attrs = {}


# ============================================================
# 17. FULL WORKBOOK
# ============================================================

workbook_sheets = {

    # --------------------------------------------------------
    # Main Report
    # --------------------------------------------------------
    "Final Report":
        final_report_sorted,

    # --------------------------------------------------------
    # NEW: Cleansed (Whisky / Brandy) + Item Code
    # --------------------------------------------------------
    "Cleansed Report":
        item_code_report_sorted,

    "Cleansing Log":
        cleansing_log[
            cleansing_log["清洗結果"].ne("KEEP")
        ],

    "Item Code Unmapped":
        item_code_unmapped,

    "Item Code Duplicates":
        item_code_duplicates,

    # --------------------------------------------------------
    # File Processing
    # --------------------------------------------------------
    "Upload Log":
        upload_log,

    # --------------------------------------------------------
    # Submission Tracking
    # --------------------------------------------------------
    "Submission Tracker":
        submission_export,

    "Sales Submission":
        sales_submission_export,

    # --------------------------------------------------------
    # Mapping Problems
    # --------------------------------------------------------
    "All Unmapped":
        unmapped,

    "Customer Unmapped":
        customer_unmapped_export,

    "SKU Unmapped":
        sku_unmapped_export,

    "Both Unmapped":
        both_unmapped_export,

    # FIX #11
    "Excluded Rows":
        excluded_export,

    # --------------------------------------------------------
    # Duplicate Mapping
    # --------------------------------------------------------
    "Customer Duplicates":
        customer_duplicates,

    "SKU Duplicates":
        sku_duplicates,

    # --------------------------------------------------------
    # Reconciliation
    # --------------------------------------------------------
    "Store Reconciliation":
        store_reconciliation_export,
}


# ============================================================
# 18. REMOVE EMPTY OPTIONAL SHEETS
#
# Final Report / Upload Log 保留
# 其他完全空白的 sheet 可以拿掉
# ============================================================

required_sheet_names = {
    "Final Report",
    "Upload Log",
}


workbook_sheets = {

    sheet_name:
        dataframe

    for (
        sheet_name,
        dataframe
    )
    in workbook_sheets.items()

    if (
        sheet_name
        in required_sheet_names
        or
        (
            isinstance(
                dataframe,
                pd.DataFrame,
            )
            and
            not dataframe.empty
        )
    )
}


# ============================================================
# 19. GENERATE FULL EXCEL
# ============================================================

workbook = excel_bytes(
    workbook_sheets
)


# ============================================================
# 20. FINAL CSV
# ============================================================

final_csv = (
    final_report_sorted
    .to_csv(
        index=False
    )
    .encode(
        "utf-8-sig"
    )
)


# ============================================================
# 21. UNMAPPED WORKBOOK
#
# 獨立 Unmapped Excel
# ============================================================

unmapped_workbook_sheets = {

    "All Unmapped":
        unmapped,

    "Customer Unmapped":
        customer_unmapped_export,

    "SKU Unmapped":
        sku_unmapped_export,

    "Both Unmapped":
        both_unmapped_export,
}


unmapped_workbook_sheets = {

    sheet_name:
        dataframe

    for (
        sheet_name,
        dataframe
    )
    in unmapped_workbook_sheets.items()

    if (
        isinstance(
            dataframe,
            pd.DataFrame,
        )
        and
        not dataframe.empty
    )
}


# 如果完全沒有 Unmapped
if not unmapped_workbook_sheets:

    unmapped_workbook_sheets = {

        "Unmapped":
            pd.DataFrame({
                "Status": [
                    "No unmapped records"
                ]
            })
    }


unmapped_workbook = excel_bytes(
    unmapped_workbook_sheets
)


# ============================================================
# 22. EXPORT SUMMARY
# ============================================================

export_summary_col1, export_summary_col2, export_summary_col3 = (
    st.columns(3)
)


with export_summary_col1:

    st.metric(
        "Final Report",
        f"{len(final_report):,}",
    )


with export_summary_col2:

    st.metric(
        "Unmapped Rows",
        f"{len(unmapped):,}",
    )


# FIX #11
with export_summary_col3:

    st.metric(
        "Excluded Rows（排除）",
        f"{len(excluded_export):,}",
    )



# ============================================================
# 23. DOWNLOAD BUTTONS
# ============================================================

export_col1, export_col2, export_col3 = (
    st.columns(3)
)


# ------------------------------------------------------------
# Full Excel
# ------------------------------------------------------------

with export_col1:

    st.download_button(
        "📥 下載完整 Excel",
        data=workbook,
        file_name=(
            f"POS_Monthly_Report_"
            f"{export_period}.xlsx"
        ),
        mime=(
            "application/"
            "vnd.openxmlformats-officedocument."
            "spreadsheetml.sheet"
        ),
        width="stretch",

        # Streamlit 1.66+
        # Download 時不要重新跑整支程式
        on_click="ignore",
    )


# ------------------------------------------------------------
# Final CSV
# ------------------------------------------------------------

with export_col2:

    st.download_button(
        "📄 下載 Final CSV",
        data=final_csv,
        file_name=(
            f"POS_Monthly_Final_"
            f"{export_period}.csv"
        ),
        mime="text/csv",
        width="stretch",
        on_click="ignore",
    )


# ------------------------------------------------------------
# Unmapped Excel
# ------------------------------------------------------------

with export_col3:

    st.download_button(
        "⚠️ 下載 Unmapped Excel",
        data=unmapped_workbook,
        file_name=(
            f"POS_Unmapped_"
            f"{export_period}.xlsx"
        ),
        mime=(
            "application/"
            "vnd.openxmlformats-officedocument."
            "spreadsheetml.sheet"
        ),
        width="stretch",
        on_click="ignore",
    )


# ------------------------------------------------------------
# NEW: Cleansed Report (Whisky / Brandy + Item Code)
# ------------------------------------------------------------

cleansed_csv = (
    item_code_report_sorted
    .to_csv(
        index=False
    )
    .encode(
        "utf-8-sig"
    )
)


cleansed_workbook_sheets = {
    "Cleansed Report":
        item_code_report_sorted,
    "Cleansing Log":
        cleansing_log[
            cleansing_log["清洗結果"].ne("KEEP")
        ],
    "Item Code Unmapped":
        item_code_unmapped,
}


cleansed_workbook = excel_bytes(
    {
        sheet_name: dataframe
        for sheet_name, dataframe in cleansed_workbook_sheets.items()
        if sheet_name == "Cleansed Report" or not dataframe.empty
    }
)


cleansed_col1, cleansed_col2 = st.columns(2)


with cleansed_col1:

    st.download_button(
        "🥃 下載清洗後報表 Excel",
        data=cleansed_workbook,
        file_name=(
            f"POS_Cleansed_Report_"
            f"{export_period}.xlsx"
        ),
        mime=(
            "application/"
            "vnd.openxmlformats-officedocument."
            "spreadsheetml.sheet"
        ),
        width="stretch",
        on_click="ignore",
    )


with cleansed_col2:

    st.download_button(
        "🥃 下載清洗後報表 CSV",
        data=cleansed_csv,
        file_name=(
            f"POS_Cleansed_Report_"
            f"{export_period}.csv"
        ),
        mime="text/csv",
        width="stretch",
        on_click="ignore",
    )
