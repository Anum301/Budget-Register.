import json
import re
import zipfile
from copy import deepcopy
from io import BytesIO
from pathlib import Path

import pandas as pd
import streamlit as st
from openpyxl.utils.exceptions import InvalidFileException

st.set_page_config(page_title="Proposal & Grant Budget", layout="wide")

# --- ACCESS CONTROL - ONLY ANUM CAN EDIT, OTHERS CAN ONLY VIEW ---
if "is_anum" not in st.session_state:
    st.session_state.is_anum = False

CAN_EDIT = st.session_state.is_anum

# Hide sidebar for everyone, login is at bottom of page
st.markdown(
    """
    <style>
    [data-testid="stSidebar"] { display: none !important; }
    [data-testid="collapsedControl"] { display: none !important; }
    </style>
    """,
    unsafe_allow_html=True,
)
# --- END OF ACCESS CONTROL ---

CALLS = ["Call A", "Call B", "Call C", "Call D"]
MONTHS = [
    "July",
    "August",
    "September",
    "October",
    "November",
    "December",
    "January",
    "February",
    "March",
    "April",
    "May",
    "June",
]
YEARS = ["2026-27", "2027-28", "2025-26"]
CALL_A_COLUMNS = [
    "Names",
    "Project Title",
    "Amount Requested ($)",
    "Amount Requested (PKR)",
    "Amount Approved",
    "Remarks",
    "Month",
]
OTHER_CALL_COLUMNS = [
    "Names",
    "Project Title",
    "Other Currency",
    "Amount Requested (PKR)",
    "Amount Approved",
    "Remarks",
    "Month",
]
BASE_DIR = Path(__file__).resolve().parents[1]
DATA_PATH = BASE_DIR / "uploads" / "hss_budget_register.json"

st.markdown(
    """
    <style>
    /* ADDED: Make disabled / view-only text black, not light grey */
    input:disabled, textarea:disabled, select:disabled {
        color: #000000 !important;
        -webkit-text-fill-color: #000000 !important;
        opacity: 1 !important;
    }
    div[data-testid="stTextInput"] input:disabled,
    div[data-testid="stTextArea"] textarea:disabled,
    div[data-testid="stNumberInput"] input:disabled,
    div[data-testid="stSelectbox"] input:disabled {
        color: #000000 !important;
        -webkit-text-fill-color: #000000 !important;
        opacity: 1 !important;
    }
    .stApp { background: #f2f6f8; color: #233740; }
    .block-container {
        max-width: none; padding: 1.5rem 5vw 3rem; overflow-x: auto;
    }
    html, body, [data-testid="stAppViewContainer"], [data-testid="stMarkdownContainer"],
    [data-testid="stMarkdownContainer"] *, input, button, textarea, select,
    [data-testid="stDataFrame"] {
        font-family: "Times New Roman", Times, serif !important;
    }
    .st-key-budget_hero {
        width: calc(100% + 10vw); max-width: none;
        background: #104e5d; color: #fff; padding: 33px 5vw 20px;
        margin: -1.5rem -5vw 28px; min-height: 174px; box-sizing: border-box;
    }
    .st-key-budget_hero [data-testid="stHorizontalBlock"] { align-items: center; transform: translateY(8px); }
    .br-brand { color: #a8c9d0; font-size: 14px; font-weight: 700; letter-spacing: 2px; line-height: 1.15; transform: translateY(8px); }
    .br-title { color: #fff; font-family: "Times New Roman", Times, serif; font-size: 40px; font-weight: 700; line-height: 1.05; margin: 14px 0 5px; }
    .br-subtitle { color: #d2e0e3; font-size: 20px; line-height: 1.15; margin-bottom: 0; }
    .st-key-budget_hero [data-testid="stSelectbox"] { width: 181px; transform: translate(1px, 4px); }
    .st-key-budget_hero [data-testid="stWidgetLabel"] { margin-bottom: 1px; }
    .st-key-budget_hero [data-testid="stSelectbox"] input[role="combobox"],
    .st-key-budget_hero [data-testid="stSelectbox"] button { height: 48px; min-height: 48px; }
    .br-eyebrow { color: #86aeb7; font-size: 13px; font-weight: 700; letter-spacing: 2px; }
    .br-card {
        background: white; border: 1px solid #dce5e8; border-radius: 14px;
        padding: 20px 22px; min-height: 126px; box-shadow: 0 2px 6px #143b4610;
    }
    .br-card-label { color: #74838a; font-size: 16px; }
    .br-card-value { color: #164c5b; font-size: 30px; font-weight: 700; margin: 7px 0; }
    .br-card-note { color: #819097; font-size: 14px; }
    .summary-grid {
        display: grid; grid-template-columns: repeat(4, minmax(0, 1fr));
        gap: 16px;
    }
    @media (max-width: 900px) {
        .summary-grid { grid-template-columns: repeat(2, minmax(0, 1fr)); }
    }
    @media (max-width: 520px) {
        .summary-grid { grid-template-columns: 1fr; }
    }
    div[data-testid="stVerticalBlockBorderWrapper"] {
        border: 1px solid #dce5e8; border-radius: 14px; background: white;
    }
    div[data-testid="stButton"] > button {
        border-radius: 8px; border: 0; background: #104e5d; color: white;
        font-weight: 700; min-height: 42px;
    }
    div[data-testid="stProgressBar"] > div > div { background: #84aeb6; }
    .st-key-budget_hero label, .st-key-budget_hero p { color: #fff !important; }
    [data-testid="stDataFrame"] {
        --gdg-bg-header: #104e5d;
        --gdg-bg-header-hover: #0c4350;
        --gdg-text-header: #ffffff;
        --gdg-bg-cell: #ffffff;
        --gdg-text-dark: #233740;
        --gdg-accent-color: #104e5d;
        --gdg-border-color: #dce5e8;
    }
    div[class*="st-key-month_tile_"] {
        background: #fff; border: 1px solid #dce5e8; border-radius: 8px;
        padding: 2px 6px; min-height: 48px; margin-bottom: 7px;
        transition: background-color .16s ease, border-color .16s ease, box-shadow .16s ease;
    }
    div[class*="st-key-month_tile_"]:hover {
        background: #104e5d; border-color: #104e5d;
        box-shadow: 0 3px 10px #104e5d24; cursor: pointer; transform: translateY(-2px);
    }
    div[class*="st-key-month_tile_"]:has(input:checked) {
        background: #104e5d; border-color: #104e5d;
    }
    div[class*="st-key-month_tile_"]:hover label,
    div[class*="st-key-month_tile_"]:hover p,
    div[class*="st-key-month_tile_"]:has(input:checked) label,
    div[class*="st-key-month_tile_"]:has(input:checked) p { color: #fff !important; }
    div[class*="st-key-month_tile_"] [data-testid="stCheckbox"] { margin-bottom: 0; }
    div[class*="st-key-month_row_"] [data-testid="stHorizontalBlock"],
    div[class*="st-key-register_row_"] [data-testid="stHorizontalBlock"] {
        flex-wrap: nowrap !important;
    }
    div[class*="st-key-register_row_"] [data-testid="stHorizontalBlock"] {
        min-width: 1200px;
    }
    div[class*="st-key-month_row_"] [data-testid="stColumn"] {
        min-width: 0 !important; width: 0 !important; flex: 1 1 0 !important;
    }
    div[class*="st-key-register_row_"] [data-testid="stColumn"] { min-width: 0 !important; }
    div[class*="st-key-register_row_"] [data-testid="stHorizontalBlock"] > [data-testid="stColumn"]:nth-child(1) { flex: .45 1 0 !important; }
    div[class*="st-key-register_row_"] [data-testid="stHorizontalBlock"] > [data-testid="stColumn"]:nth-child(2) { flex: 1 1 0 !important; }
    div[class*="st-key-register_row_"] [data-testid="stHorizontalBlock"] > [data-testid="stColumn"]:nth-child(3) { flex: 1.8 1 0 !important; }
    div[class*="st-key-register_row_"] [data-testid="stHorizontalBlock"] > [data-testid="stColumn"]:nth-child(4) { flex: .8 1 0 !important; }
    div[class*="st-key-register_row_"] [data-testid="stHorizontalBlock"] > [data-testid="stColumn"]:nth-child(5) { flex: 1 1 0 !important; }
    div[class*="st-key-register_row_"] [data-testid="stHorizontalBlock"] > [data-testid="stColumn"]:nth-child(6) { flex: .9 1 0 !important; }
    div[class*="st-key-register_row_"] [data-testid="stHorizontalBlock"] > [data-testid="stColumn"]:nth-child(7) { flex: 1.15 1 0 !important; }
    div[class*="st-key-register_row_"] [data-testid="stHorizontalBlock"] > [data-testid="stColumn"]:nth-child(8) { flex: .95 1 0 !important; }
    div[class*="st-key-month_tile_"] [data-testid="stHorizontalBlock"] {
        flex-wrap: nowrap !important;
    }
    div[class*="st-key-month_tile_"] [data-testid="stColumn"] {
        min-width: 0 !important; width: 0 !important; flex: 1 1 0 !important;
    }
    .month-total {
        color: #65777e; font-size: 13px; line-height: 1.25;
        text-align: right; white-space: nowrap;
    }
    div[class*="st-key-month_tile_"]:hover .month-total,
    div[class*="st-key-month_tile_"]:has(input:checked) .month-total { color: #fff; }
    .register-header, .register-total {
        display: grid;
        grid-template-columns: .45fr 1fr 1.8fr .8fr 1fr .9fr 1.15fr .95fr;
        align-items: center; gap: 8px; padding: 10px 12px;
        min-width: 1200px; box-sizing: border-box;
    }
    .register-header {
        background: #104e5d; color: #fff; font-weight: 700;
        border-radius: 7px 7px 0 0; font-size: 14px; text-align: center;
    }
    .register-total {
        background: #f0dce5; color: #27363c; font-weight: 700;
        border-top: 1px solid #d5bac6; min-height: 42px;
    }
    div[class*="st-key-register_row_"] {
        background: #fff; border-bottom: 1px solid #e1e7e9;
        padding: 5px 8px; transition: background-color .15s ease;
    }
    div[class*="st-key-register_row_"]:hover { background: #eef4f5; }
    div[class*="st-key-register_row_"] [data-testid="stTextInput"],
    div[class*="st-key-register_row_"] [data-testid="stTextArea"],
    div[class*="st-key-register_row_"] [data-testid="stNumberInput"],
    div[class*="st-key-register_row_"] [data-testid="stSelectbox"] { margin-bottom: 0; }
    div[class*="st-key-register_row_"] textarea {
        line-height: 1.25; resize: vertical;
    }
    .register-serial, .register-approved {
        min-height: 42px; display: flex; align-items: center;
        justify-content: center; font-weight: 700; color: #27424a;
    }
    </style>
    """,
    unsafe_allow_html=True,
)

def empty_year():
    return {
        "yearly_budget": None,
        "total_funds": None,
        "calls": {call: [] for call in CALLS},
    }

def initial_2026_27_year():
    year = empty_year()
    year["yearly_budget"] = 7_500_000
    year["total_funds"] = 7_500_000
    year["calls"]["Call A"] = [
        {
            "Names": "Dr. Asma Faiz",
            "Project Title": "Dilemmas of A Small Power: Pakistan and the Gulf War",
            "Amount Requested ($)": None,
            "Amount Requested (PKR)": 230_000,
            "Amount Approved": 215_000,
            "Remarks": "",
            "Month": "Not assigned",
        },
        {
            "Names": "Dr. Baqar Hassan Syed",
            "Project Title": "Editing Research Work",
            "Amount Requested ($)": None,
            "Amount Requested (PKR)": 60_000,
            "Amount Approved": 70_000,
            "Remarks": "",
            "Month": "Not assigned",
        },
        {
            "Names": "Dr. Mohammad Hamza Iftikhar",
            "Project Title": (
                "Signal, Theatre, or Noise? How Policymakers Interpret Foreign "
                "Leaders’ Social Media Posts: Evidence from Pakistan’s Foreign "
                "Policy Process"
            ),
            "Amount Requested ($)": None,
            "Amount Requested (PKR)": 965_000,
            "Amount Approved": 188_000,
            "Remarks": "",
            "Month": "Not assigned",
        },
        {
            "Names": "Dr. Taimur Rahman",
            "Project Title": "Political Islam: A Marxist Analysis",
            "Amount Requested ($)": None,
            "Amount Requested (PKR)": 90_000,
            "Amount Approved": 105_000,
            "Remarks": "",
            "Month": "Not assigned",
        },
        {
            "Names": "Dr. Sadia Zulfiqar",
            "Project Title": "Who is a Muslim Woman? Leila Aboulela, Histories and Fiction",
            "Amount Requested ($)": None,
            "Amount Requested (PKR)": 50_000,
            "Amount Approved": 50_000,
            "Remarks": "",
            "Month": "Not assigned",
        },
        {
            "Names": "Dr. Samira Musleh",
            "Project Title": (
                "Race, Place, Romance: Contemporary “Marriage Crisis” and "
                "Transnational Romantic Ideologies in the Maldives"
            ),
            "Amount Requested ($)": None,
            "Amount Requested (PKR)": 781_500,
            "Amount Approved": 0,
            "Remarks": "",
            "Month": "Not assigned",
        },
    ]
    year["calls"]["Call B"] = [
        {
            "Names": "Dr. Sadia Zulfiqar",
            "Project Title": "Leila Aboulela",
            "Other Currency": "£175 (GBP)",
            "Amount Requested (PKR)": 65_000,
            "Amount Approved": 65_000,
            "Remarks": "",
            "Month": "October",
        },
        {
            "Names": "Dr. Ali Usman Qasmi",
            "Project Title": "Aiwan-e-Jamhoor: Curating Pakistan's Assembly Debates, 1947-56",
            "Other Currency": "",
            "Amount Requested (PKR)": 250_000,
            "Amount Approved": 300_000,
            "Remarks": "",
            "Month": "October",
        },
        {
            "Names": "Dr. Azam Khalid",
            "Project Title": (
                "Probability across the Human Sciences: A Comparative Literature "
                "Review of Psychology, Evolutionary Science, and Economics"
            ),
            "Other Currency": "",
            "Amount Requested (PKR)": 600_000,
            "Amount Approved": 180_000,
            "Remarks": "",
            "Month": "October",
        },
        {
            "Names": "Dr. Baqar Hassan Syed",
            "Project Title": "Editing Book Manuscript",
            "Other Currency": "",
            "Amount Requested (PKR)": 180_000,
            "Amount Approved": 180_000,
            "Remarks": "",
            "Month": "October",
        },
        {
            "Names": "Dr. Ilyas Chattha",
            "Project Title": "Boundaries of Belonging: Defining Citizenship in Pakistan",
            "Other Currency": "",
            "Amount Requested (PKR)": 345_000,
            "Amount Approved": 345_000,
            "Remarks": "",
            "Month": "October",
        },
        {
            "Names": "Dr. Maryam Wasif Khan",
            "Project Title": "Enraptured Nation: Viewing in the Era of State Broadcasting",
            "Other Currency": "",
            "Amount Requested (PKR)": 235_000,
            "Amount Approved": 245_000,
            "Remarks": "",
            "Month": "October",
        },
        {
            "Names": "Dr. Samira Musleh",
            "Project Title": (
                "Paradise Lost and Found: The Ethicolegal Landscape of Romantic "
                "Love in the Maldives"
            ),
            "Other Currency": "",
            "Amount Requested (PKR)": 907_000,
            "Amount Approved": 0,
            "Remarks": "",
            "Month": "October",
        },
        {
            "Names": "Dr. Shabbir Ahsen",
            "Project Title": (
                "Muhammad Iqbal’s The Reconstruction of Religious Thought in "
                "Islam and Enlightenment: A Critical Analysis"
            ),
            "Other Currency": "",
            "Amount Requested (PKR)": 180_000,
            "Amount Approved": 180_000,
            "Remarks": "",
            "Month": "October",
        },
        {
            "Names": "Younis Bin Azeem",
            "Project Title": "Cockfighting in Lahore",
            "Other Currency": "",
            "Amount Requested (PKR)": 90_000,
            "Amount Approved": 0,
            "Remarks": "",
            "Month": "October",
        },
    ]
    return year

def load_register():
    if not DATA_PATH.exists():
        return {"years": {}}, False

    try:
        with DATA_PATH.open("r", encoding="utf-8") as register_file:
            data = json.load(register_file)
        if not isinstance(data, dict) or not isinstance(data.get("years"), dict):
            raise ValueError("The saved register has an invalid structure.")
        return data, False
    except (OSError, json.JSONDecodeError, TypeError, ValueError) as error:
        st.error(f"Could not load the saved register: {error}")
        return {"years": {}}, True

def number_or_zero(value):
    if value is None or pd.isna(value):
        return 0.0
    try:
        return max(0.0, float(value))
    except (TypeError, ValueError):
        return 0.0

def optional_number(value):
    return None if value is None or pd.isna(value) or value == "" else number_or_zero(value)

def text_or_blank(value):
    return "" if value is None or pd.isna(value) else str(value)

def blank_row(columns):
    return {column: "" for column in columns}

def normalized_header(value):
    return "".join(character for character in str(value).strip().lower() if character.isalnum())

def parse_import_amount(value, field, excel_row, required=False):
    if value is None or pd.isna(value) or not str(value).strip():
        if required:
            raise ValueError(f"Excel row {excel_row}: {field} is required.")
        return None

    if isinstance(value, (int, float)):
        amount = float(value)
    else:
        cleaned_value = re.sub(r"[^0-9.-]", "", str(value).replace(",", ""))
        try:
            amount = float(cleaned_value)
        except ValueError as error:
            raise ValueError(
                f"Excel row {excel_row}: {field} must be a number."
            ) from error

    if amount < 0:
        raise ValueError(f"Excel row {excel_row}: {field} cannot be negative.")
    return amount

def parse_import_month(value, excel_row):
    if value is None or pd.isna(value) or not str(value).strip():
        return "Not assigned"
    if str(value).strip().lower() in {"not assigned", "unassigned"}:
        return "Not assigned"

    if hasattr(value, "month"):
        month_number = value.month
        if 1 <= month_number <= 12:
            return MONTHS[(month_number + 5) % 12]

    month_names = {month.lower(): month for month in MONTHS}
    month = month_names.get(str(value).strip().lower())
    if month:
        return month
    raise ValueError(
        f"Excel row {excel_row}: Month must be a month name or blank."
    )

def parse_call_workbook(uploaded_file, call):
    frame = pd.read_excel(BytesIO(uploaded_file.getvalue()), dtype=object)
    if frame.empty:
        raise ValueError("The first worksheet is empty.")

    aliases = {
        "names": "Names",
        "name": "Names",
        "applicant": "Names",
        "applicantname": "Names",
        "nameofapplicant": "Names",
        "piname": "Names",
        "principalinvestigator": "Names",
        "projecttitle": "Project Title",
        "projectname": "Project Title",
        "title": "Project Title",
        "amountrequestedpkr": "Amount Requested (PKR)",
        "requestedamountpkr": "Amount Requested (PKR)",
        "requestedpkr": "Amount Requested (PKR)",
        "amountpkr": "Amount Requested (PKR)",
        "amountapproved": "Amount Approved",
        "approvedamount": "Amount Approved",
        "approvedpkr": "Amount Approved",
        "remarks": "Remarks",
        "remark": "Remarks",
        "comments": "Remarks",
        "month": "Month",
    }
    if call == "Call A":
        aliases.update(
            {
                "amountrequested": "Amount Requested ($)",
                "amountrequesteddollar": "Amount Requested ($)",
                "amountrequestedusd": "Amount Requested ($)",
                "requestedamountusd": "Amount Requested ($)",
                "requestedusd": "Amount Requested ($)",
                "usd": "Amount Requested ($)",
            }
        )
    else:
        aliases.update(
            {
                "othercurrency": "Other Currency",
                "currency": "Other Currency",
                "foreigncurrency": "Other Currency",
                "amountinothercurrency": "Other Currency",
            }
        )

    source_columns = {}
    for source_column in frame.columns:
        target_column = aliases.get(normalized_header(source_column))
        if target_column:
            if target_column in source_columns.values():
                raise ValueError(
                    f"The worksheet has more than one column for {target_column}."
                )
            source_columns[source_column] = target_column

    required_columns = {"Names", "Project Title", "Amount Requested (PKR)"}
    missing_columns = required_columns - set(source_columns.values())
    if missing_columns:
        raise ValueError(
            "Missing required column(s): " + ", ".join(sorted(missing_columns)) + "."
        )

    imported_rows = []
    for excel_row, (_, source_row) in enumerate(frame.iterrows(), start=2):
        source_values = {
            target: source_row[source]
            for source, target in source_columns.items()
        }
        if all(
            value is None or pd.isna(value) or not str(value).strip()
            for value in source_values.values()
        ):
            continue

        row = blank_row(CALL_A_COLUMNS if call == "Call A" else OTHER_CALL_COLUMNS)
        row["Names"] = text_or_blank(source_values.get("Names"))
        row["Project Title"] = text_or_blank(source_values.get("Project Title"))
        row["Amount Requested (PKR)"] = parse_import_amount(
            source_values.get("Amount Requested (PKR)"),
            "Amount Requested (PKR)",
            excel_row,
            required=True,
        )
        if call == "Call A":
            row["Amount Requested ($)"] = parse_import_amount(
                source_values.get("Amount Requested ($)"),
                "Amount Requested ($)",
                excel_row,
            )
        else:
            row["Other Currency"] = text_or_blank(source_values.get("Other Currency"))
        row["Amount Approved"] = parse_import_amount(
            source_values.get("Amount Approved"),
            "Amount Approved",
            excel_row,
        )
        row["Remarks"] = text_or_blank(source_values.get("Remarks"))
        row["Month"] = parse_import_month(source_values.get("Month"), excel_row)
        imported_rows.append(row)

    if not imported_rows:
        raise ValueError("No project rows were found in the first worksheet.")
    return imported_rows

def input_widget_key(year, call, index, column):
    column_key = "".join(char.lower() for char in column if char.isalnum())
    return f"register_{year.replace('-', '_')}_{call.replace(' ', '_')}_{index}_{column_key}"

def sync_widget_rows(year, call, rows):
    columns = CALL_A_COLUMNS if call == "Call A" else OTHER_CALL_COLUMNS
    synchronized = []
    for index, row in enumerate(rows):
        current = dict(row)
        for column in columns:
            key = input_widget_key(year, call, index, column)
            if key not in st.session_state:
                if column == "Month":
                    st.session_state[key] = text_or_blank(current.get(column)) or "Not assigned"
                elif column.startswith("Amount Requested") or column == "Amount Approved":
                    st.session_state[key] = optional_number(current.get(column))
                else:
                    st.session_state[key] = text_or_blank(current.get(column))
            current[column] = st.session_state[key]
        synchronized.append(current)
    return clean_call_rows(call, synchronized)

def styled_register_table(frame):
    return frame.style.set_table_styles(
        [
            {
                "selector": "thead th",
                "props": [
                    ("background-color", "#104e5d"),
                    ("color", "#ffffff"),
                    ("font-weight", "700"),
                ],
            },
            {
                "selector": "tbody tr:last-child td",
                "props": [
                    ("background-color", "#f0dce5"),
                    ("font-weight", "700"),
                ],
            },
        ]
    )

def clean_call_rows(call, rows):
    columns = CALL_A_COLUMNS if call == "Call A" else OTHER_CALL_COLUMNS
    cleaned = []
    for row in rows:
        item = {}
        for column in columns:
            value = row.get(column, "")
            if column.startswith("Amount Requested") or column == "Amount Approved":
                item[column] = optional_number(value)
            else:
                item[column] = text_or_blank(value)
        cleaned.append(item)
    return cleaned

def calculate_calls(call_data, yearly_budget, total_funds):
    limits = [value for value in (yearly_budget, total_funds) if value is not None]
    funding_cap = min(limits) if limits else 0.0
    remaining = max(0.0, funding_cap)
    requested_totals = {call: 0.0 for call in CALLS}
    approved_totals = {call: 0.0 for call in CALLS}
    calculated_rows = {call: [] for call in CALLS}
    sequence = 0

    for call in CALLS:
        for row in call_data.get(call, []):
            sequence += 1
            requested = number_or_zero(row.get("Amount Requested (PKR)"))
            approval_override = optional_number(row.get("Amount Approved"))
            approval_target = (
                min(requested, remaining)
                if approval_override is None
                else approval_override
            )
            approved = min(approval_target, remaining)
            remaining = max(0.0, remaining - approved)
            requested_totals[call] += requested
            approved_totals[call] += approved
            calculated_rows[call].append(
                {
                    "Sr. No": len(calculated_rows[call]) + 1,
                    "Names": text_or_blank(row.get("Names")),
                    "Project Title": text_or_blank(row.get("Project Title")),
                    "Amount Requested ($)": (
                        "—"
                        if call != "Call A"
                        else number_or_zero(row.get("Amount Requested ($)"))
                    ),
                    "Other Currency": (
                        ""
                        if call == "Call A"
                        else text_or_blank(row.get("Other Currency"))
                    ),
                    "Amount Requested (PKR)": requested,
                    "Amount Approved": approved,
                    "Remarks": text_or_blank(row.get("Remarks")),
                    "Month": text_or_blank(row.get("Month")) or "Not assigned",
                }
            )

    return calculated_rows, requested_totals, approved_totals, funding_cap

if "budget_register_file" not in st.session_state:
    loaded_data, load_failed = load_register()
    st.session_state.budget_register_file = loaded_data
    st.session_state.budget_register_load_failed = load_failed

if not st.session_state.budget_register_load_failed:
    st.session_state.budget_register_file["years"].setdefault(
        "2026-27", initial_2026_27_year()
    )

if "budget_register_working" not in st.session_state:
    st.session_state.budget_register_working = deepcopy(
        st.session_state.budget_register_file["years"]
    )
if not st.session_state.budget_register_load_failed:
    st.session_state.budget_register_working.setdefault(
        "2026-27",
        deepcopy(st.session_state.budget_register_file["years"]["2026-27"]),
    )

all_years = st.session_state.budget_register_file["years"]
working_years = st.session_state.budget_register_working
if st.session_state.get("financial_year") not in YEARS:
    st.session_state["financial_year"] = YEARS[0]
if st.session_state.get("import_notice"):
    st.success(st.session_state.pop("import_notice"))
with st.container(key="budget_hero"):
    title_column, year_column = st.columns([8, 1], vertical_alignment="center")
    with title_column:
        st.markdown(
            """
            <div class="br-brand">LUMS · HSS FINANCE</div>
            <div class="br-title">Proposal &amp; Grant Budget</div>
            <div class="br-subtitle">Annual budget overview and monthly project records</div>
            """,
            unsafe_allow_html=True,
        )
    with year_column:
        selected_year = st.selectbox("Financial year", YEARS, key="financial_year", disabled=not CAN_EDIT)

year_data = deepcopy(working_years.get(selected_year, all_years.get(selected_year, empty_year())))
year_data.setdefault("yearly_budget", None)
year_data.setdefault("total_funds", None)
year_data.setdefault("calls", {call: [] for call in CALLS})
for call in CALLS:
    year_data["calls"].setdefault(call, [])
    year_data["calls"][call] = sync_widget_rows(
        selected_year,
        call,
        clean_call_rows(call, year_data["calls"][call]),
    )

# --- ONLY CHANGE: MONTH AUTO-SYNC - Keep assigned Month in working copy and file so it shows in its month tile ---
if CAN_EDIT and not st.session_state.budget_register_load_failed:
    year_data_for_sync = deepcopy(year_data)
    year_data_for_sync["yearly_budget"] = optional_number(st.session_state.get(f"yearly_budget_{selected_year}", year_data.get("yearly_budget")))
    year_data_for_sync["total_funds"] = optional_number(st.session_state.get(f"total_funds_{selected_year}", year_data.get("total_funds")))
    if working_years.get(selected_year) != year_data_for_sync:
        working_years[selected_year] = deepcopy(year_data_for_sync)
        all_years[selected_year] = deepcopy(year_data_for_sync)
        try:
            DATA_PATH.parent.mkdir(parents=True, exist_ok=True)
            with DATA_PATH.open("w", encoding="utf-8") as register_file:
                json.dump(st.session_state.budget_register_file, register_file, indent=2)
        except OSError:
            pass
# --- END OF ONLY CHANGE ---

budget_key = f"yearly_budget_{selected_year}"
funds_key = f"total_funds_{selected_year}"
if budget_key not in st.session_state:
    st.session_state[budget_key] = year_data["yearly_budget"]
if funds_key not in st.session_state:
    st.session_state[funds_key] = year_data["total_funds"]

yearly_budget = optional_number(st.session_state[budget_key])
total_funds = optional_number(st.session_state[funds_key])

calculated_calls, requested_totals, approved_totals, funding_cap = calculate_calls(
    year_data["calls"], yearly_budget, total_funds
)
total_requested = sum(requested_totals.values())
total_approved = sum(approved_totals.values())
year_balance = max(0.0, (yearly_budget or 0.0) - total_approved)

summary_cards = [
    ("Yearly budget", f"PKR {yearly_budget or 0:,.0f}", "Enter approved annual budget"),
    ("Total requested", f"PKR {total_requested:,.0f}", "Across all four calls"),
    ("Total approved", f"PKR {total_approved:,.0f}", "Across all four calls"),
    ("Balance remaining", f"PKR {year_balance:,.0f}", "Yearly budget less approved"),
]
summary_html = "".join(
    f'<div class="br-card"><div class="br-card-label">{label}</div>'
    f'<div class="br-card-value">{value}</div>'
    f'<div class="br-card-note">{note}</div></div>'
    for label, value, note in summary_cards
)
st.markdown(f'<div class="summary-grid">{summary_html}</div>', unsafe_allow_html=True)

# --- ADDED: YEARLY BUDGET GRAPH - ONLY ON YEARLY BUDGET CARD, TOGGLE ON / OFF ---
if "show_yearly_graph" not in st.session_state:
    st.session_state.show_yearly_graph = False

graph_col1, _, _, _ = st.columns(4)
with graph_col1:
    graph_label = "Hide Graph ✖" if st.session_state.show_yearly_graph else "View Graph 📊"
    if st.button(graph_label):
        st.session_state.show_yearly_graph = not st.session_state.show_yearly_graph
        st.rerun()

if st.session_state.show_yearly_graph:
    with st.container(border=True):
        st.subheader("Yearly Budget Graph")
        yearly_graph_data = pd.DataFrame(
            {
                "Category": ["Yearly Budget", "Total Requested", "Total Approved", "Balance Remaining"],
                "Amount (PKR)": [yearly_budget or 0, total_requested, total_approved, year_balance],
            }
        )
        st.bar_chart(yearly_graph_data.set_index("Category"))
# --- END OF ADDED YEARLY GRAPH ---

st.write("")
save_budget_clicked = False
with st.container(border=True):
    header_left, header_right = st.columns([3, 1])
    with header_left:
        st.markdown(
            '<div class="br-eyebrow">ANNUAL CONTROL</div><h2 style="margin-top:4px">Yearly budget</h2>',
            unsafe_allow_html=True,
        )
    with header_right:
        st.write("")
        save_budget_clicked = st.button(
            "Save budget",
            key="save_annual_budget",
            disabled=st.session_state.budget_register_load_failed or not CAN_EDIT,
        )
    budget_value_column, budget_progress_column = st.columns([1, 2])
    with budget_value_column:
        st.number_input(
            "Approved annual budget (PKR)",
            min_value=0.0,
            step=1000.0,
            placeholder="Enter yearly budget",
            key=budget_key,
            disabled=not CAN_EDIT,
        )
    with budget_progress_column:
        st.write("")
        st.write("")
        progress = min(1.0, total_approved / yearly_budget) if yearly_budget else 0.0
        st.progress(progress)
        st.caption(
            f"PKR {total_approved:,.0f} approved · {progress:.0%} of yearly budget"
        )

working_calls = year_data["calls"]
st.markdown(
    '<div class="br-eyebrow">MONTHLY BREAKDOWN</div>'
    '<h2 style="margin-top:4px">Choose a month to view its full register</h2>'
    '<p>Tick a month to expand the same spreadsheet-style project table.</p>',
    unsafe_allow_html=True,
)

month_totals = {month: {"count": 0, "approved": 0.0} for month in MONTHS}
for call in CALLS:
    for row in calculated_calls[call]:
        month = row["Month"]
        if month in month_totals:
            month_totals[month]["count"] += 1
            month_totals[month]["approved"] += row["Amount Approved"]

selected_months = []
for row_start in range(0, len(MONTHS), 4):
    with st.container(key=f"month_row_{row_start}"):
        month_columns = st.columns(4)
        for column, month in zip(month_columns, MONTHS[row_start : row_start + 4]):
            with column:
                tile_key = f"month_tile_{selected_year.replace('-', '_')}_{month.lower()}"
                with st.container(key=tile_key):
                    label_column, count_column = st.columns(
                        [1.1, 1], vertical_alignment="center"
                    )
                    with label_column:
                        selected = st.checkbox(
                            month,
                            key=f"month_{selected_year}_{month}",
                        )
                    with count_column:
                        st.markdown(
                            f'<div class="month-total">{month_totals[month]["count"]} projects'
                            f'<br>PKR {month_totals[month]["approved"]:,.0f}</div>',
                            unsafe_allow_html=True,
                        )
                if selected:
                    selected_months.append(month)

if selected_months:
    st.markdown(
        '<div class="br-eyebrow">ASSIGNED MONTH REGISTER</div>'
        '<h2 style="margin-top:4px">Monthly project details</h2>',
        unsafe_allow_html=True,
    )
    for month in selected_months:
        monthly_records = []
        for call in CALLS:
            monthly_records.extend(
                {"Call": call, **row}
                for row in calculated_calls[call]
                if row["Month"] == month
            )
        with st.container(border=True):
            st.subheader(month)
            if monthly_records:
                monthly_records.append(
                    {
                        "Call": "Total",
                        "Sr. No": "",
                        "Names": "",
                        "Project Title": "",
                        "Amount Requested ($)": sum(
                            row["Amount Requested ($)"]
                            for row in monthly_records
                            if isinstance(row["Amount Requested ($)"], (int, float))
                        ),
                        "Other Currency": "",
                        "Amount Requested (PKR)": sum(
                            row["Amount Requested (PKR)"] for row in monthly_records
                        ),
                        "Amount Approved": sum(
                            row["Amount Approved"] for row in monthly_records
                        ),
                        "Remarks": "",
                        "Month": month,
                    }
                )
                st.dataframe(
                    styled_register_table(pd.DataFrame(monthly_records)),
                    use_container_width=True,
                    hide_index=True,
                )
                # --- ADDED: MONTH GRAPH FOR CLICKED MONTH ---
                st.subheader(f"{month} - Graph")
                month_graph_rows = []
                for call in CALLS:
                    call_month_rows = [
                        row for row in calculated_calls[call] if row["Month"] == month
                    ]
                    month_graph_rows.append(
                        {
                            "Call": call,
                            "Amount Requested (PKR)": sum(
                                row["Amount Requested (PKR)"] for row in call_month_rows
                            ),
                            "Amount Approved": sum(
                                row["Amount Approved"] for row in call_month_rows
                            ),
                        }
                    )
                month_graph_data = pd.DataFrame(month_graph_rows)
                st.bar_chart(month_graph_data.set_index("Call"))
                # --- END OF ADDED MONTH GRAPH ---
            else:
                st.info(f"No assigned records for {month} yet.")

save_funding_clicked = False
call_entry_add_buttons = {}
for call in CALLS:
    is_first_call = call == "Call A"
    eyebrow = "SOURCE REGISTER" if is_first_call else "FUNDING ROUND"
    if selected_year == "2026-27" and call in ("Call A", "Call B"):
        call_description = ""
    else:
        call_description = "Enter information yourself. This register starts empty."
    with st.container(border=True):
        heading_column, add_column, upload_column = st.columns([4, 1, 1.4])
        with heading_column:
            st.markdown(
                f'<div class="br-eyebrow">{eyebrow}</div>'
                f'<h2 style="margin-top:4px">P&amp;G {selected_year} · {call}</h2>'
                f"<p>{call_description}</p>",
                unsafe_allow_html=True,
            )
        with add_column:
            st.write("")
            call_entry_add_buttons[call] = st.button(
                f"+ Add {call} entry",
                key=f"add_{selected_year}_{call}",
                disabled=not CAN_EDIT,
            )
        with upload_column:
            uploaded_workbook = st.file_uploader(
                f"Excel file for {call} (.xlsx)",
                type=["xlsx"],
                key=f"upload_{selected_year}_{call.replace(' ', '_')}",
                disabled=not CAN_EDIT,
            )
            import_clicked = st.button(
                f"Import to {call}",
                key=f"import_{selected_year}_{call.replace(' ', '_')}",
                disabled=uploaded_workbook is None
                or st.session_state.budget_register_load_failed
                or not CAN_EDIT,
            )
        if call_entry_add_buttons.get(call):
            columns = CALL_A_COLUMNS if call == "Call A" else OTHER_CALL_COLUMNS
            working_calls[call].append(blank_row(columns))
            year_data["calls"] = working_calls
            working_years[selected_year] = year_data
        if import_clicked and uploaded_workbook is not None:
            try:
                imported_rows = parse_call_workbook(uploaded_workbook, call)
            except (
                ImportError,
                InvalidFileException,
                OSError,
                TypeError,
                ValueError,
                zipfile.BadZipFile,
                pd.errors.ParserError,
            ) as error:
                st.error(f"Could not import the Excel file into {call}: {error}")
            else:
                first_imported_index = len(working_calls[call])
                for row_offset, imported_row in enumerate(imported_rows):
                    row_index = first_imported_index + row_offset
                    working_calls[call].append(imported_row)
                    for column, value in imported_row.items():
                        st.session_state[
                            input_widget_key(selected_year, call, row_index, column)
                        ] = value
                year_data["calls"] = working_calls
                working_years[selected_year] = deepcopy(year_data)
                st.session_state["import_notice"] = (
                    f"Imported {len(imported_rows)} row(s) into {call}. "
                    "Review them, then select Save register entries to keep the changes."
                )
                st.rerun()

        calculated_calls, requested_totals, approved_totals, funding_cap = calculate_calls(
            working_calls, yearly_budget, total_funds
        )
        call_display_rows = calculated_calls[call]
        ratios = [.45, 1, 1.8, .8, 1, .9, 1.15, .95]
        headers = [
            "Sr. No",
            "Names",
            "Project Title",
            "Amount Requested ($)" if call == "Call A" else "Other Currency",
            "Amount Requested (PKR)",
            "Amount Approved",
            "Remarks",
            "Month",
        ]
        header_html = "".join(f"<div>{header}</div>" for header in headers)
        st.markdown(
            f'<div class="register-header" style="grid-template-columns:'
            f'{".45fr 1fr 1.8fr .8fr 1fr .9fr 1.15fr .95fr"}">{header_html}</div>',
            unsafe_allow_html=True,
        )
        if not working_calls[call]:
            st.markdown(
                f'<div style="background:#fff;text-align:center;padding:12px;color:#75848a">'
                f"No {call} entries yet. Use the add button to enter the information.</div>",
                unsafe_allow_html=True,
            )

        for row_index, (row, calculated_row) in enumerate(
            zip(working_calls[call], call_display_rows)
        ):
            with st.container(
                key=f"register_row_{selected_year.replace('-', '_')}_{call.replace(' ', '_')}_{row_index}"
            ):
                widget_row = st.columns(ratios, vertical_alignment="center", gap="small")
                with widget_row[0]:
                    st.markdown(
                        f'<div class="register-serial">{calculated_row["Sr. No"]}</div>',
                        unsafe_allow_html=True,
                    )
                with widget_row[1]:
                    st.text_input(
                        "Names",
                        key=input_widget_key(selected_year, call, row_index, "Names"),
                        placeholder="Names",
                        label_visibility="collapsed",
                        disabled=not CAN_EDIT,
                    )
                with widget_row[2]:
                    project_title = text_or_blank(row.get("Project Title"))
                    title_lines = max(2, min(7, (len(project_title) + 27) // 28))
                    st.text_area(
                        "Project Title",
                        key=input_widget_key(selected_year, call, row_index, "Project Title"),
                        placeholder="Project title",
                        label_visibility="collapsed",
                        height=title_lines * 22 + 20,
                        disabled=not CAN_EDIT,
                    )
                with widget_row[3]:
                    if call == "Call A":
                        st.number_input(
                            "Amount Requested ($)",
                            min_value=0.0,
                            step=100.0,
                            key=input_widget_key(
                                selected_year, call, row_index, "Amount Requested ($)"
                            ),
                            placeholder="—",
                            label_visibility="collapsed",
                            disabled=not CAN_EDIT,
                        )
                    else:
                        st.text_input(
                            "Other Currency",
                            key=input_widget_key(
                                selected_year, call, row_index, "Other Currency"
                            ),
                            placeholder="Currency",
                            label_visibility="collapsed",
                            disabled=not CAN_EDIT,
                        )
                with widget_row[4]:
                    st.number_input(
                        "Amount Requested (PKR)",
                        min_value=0.0,
                        step=1000.0,
                        key=input_widget_key(
                            selected_year, call, row_index, "Amount Requested (PKR)"
                        ),
                        placeholder="Amount",
                        label_visibility="collapsed",
                        disabled=not CAN_EDIT,
                    )
                with widget_row[5]:
                    st.markdown(
                        f'<div class="register-approved">'
                        f'{calculated_row["Amount Approved"]:,.0f}</div>',
                        unsafe_allow_html=True,
                    )
                with widget_row[6]:
                    st.text_input(
                        "Remarks",
                        key=input_widget_key(selected_year, call, row_index, "Remarks"),
                        placeholder="Remarks",
                        label_visibility="collapsed",
                        disabled=not CAN_EDIT,
                    )
                with widget_row[7]:
                    st.selectbox(
                        "Month",
                        ["Not assigned"] + MONTHS,
                        key=input_widget_key(selected_year, call, row_index, "Month"),
                        label_visibility="collapsed",
                        disabled=not CAN_EDIT,
                    )

        requested_usd = sum(
            number_or_zero(row.get("Amount Requested ($)"))
            for row in working_calls[call]
        )
        requested_pkr = requested_totals[call]
        approved_pkr = approved_totals[call]
        other_currency_total = ", ".join(
            dict.fromkeys(
                row["Other Currency"]
                for row in call_display_rows
                if row["Other Currency"]
            )
        )
        total_cells = [
            "Total",
            "",
            "",
            f"{requested_usd:,.0f}" if call == "Call A" else other_currency_total,
            f"{requested_pkr:,.0f}",
            f"{approved_pkr:,.0f}",
            "",
            "",
        ]
        st.markdown(
            f'<div class="register-total" style="grid-template-columns:'
            f'{".45fr 1fr 1.8fr .8fr 1fr .9fr 1.15fr .95fr"}">'
            f'{"".join(f"<div>{cell}</div>" for cell in total_cells)}</div>',
            unsafe_allow_html=True,
        )
        csv_columns = [
            "Sr. No",
            "Names",
            "Project Title",
            "Amount Requested ($)" if call == "Call A" else "Other Currency",
            "Amount Requested (PKR)",
            "Amount Approved",
            "Remarks",
            "Month",
        ]
        csv_rows = [
            {column: row.get(column, "") for column in csv_columns}
            for row in call_display_rows
        ]
        csv_total = {column: "" for column in csv_columns}
        csv_total.update(
            {
                "Sr. No": "Total",
                "Amount Requested ($)" if call == "Call A" else "Other Currency": (
                    f"{requested_usd:,.0f}"
                    if call == "Call A"
                    else other_currency_total
                ),
                "Amount Requested (PKR)": requested_pkr,
                "Amount Approved": approved_pkr,
            }
        )
        csv_data = pd.DataFrame(
            [*csv_rows, csv_total], columns=csv_columns
        ).to_csv(index=False).encode("utf-8-sig")
        st.download_button(
            f"Download {call} CSV",
            data=csv_data,
            file_name=f"P-G-{selected_year}-{call.replace(' ', '-')}.csv",
            mime="text/csv",
            key=f"download_{selected_year}_{call.replace(' ', '_')}",
        )

st.write("")
with st.container(border=True):
    st.markdown(
        '<div class="br-eyebrow">P&amp;G FUND CONTROL</div>'
        '<h2 style="margin-top:4px">Funding summary</h2>'
        '<p>Enter the fund figures. Utilized and remaining funds calculate automatically.</p>',
        unsafe_allow_html=True,
    )
    total_funds_input, call_a_summary, call_b_summary, call_c_summary, call_d_summary = st.columns(5)
    with total_funds_input:
        st.number_input(
            "Total Funds P&G (PKR)",
            min_value=0.0,
            step=1000.0,
            placeholder="Enter total funds",
            key=funds_key,
            disabled=not CAN_EDIT,
        )
    for column, call in zip(
        [call_a_summary, call_b_summary, call_c_summary, call_d_summary], CALLS
    ):
        with column:
            st.markdown(
                f"""
                <div class="br-card">
                  <div class="br-card-label">Approved in {call}</div>
                  <div class="br-card-value">PKR {approved_totals[call]:,.0f}</div>
                </div>
                """,
                unsafe_allow_html=True,
            )

total_funds = optional_number(st.session_state[funds_key])
calculated_calls, requested_totals, approved_totals, funding_cap = calculate_calls(
    working_calls, yearly_budget, total_funds
)
total_approved = sum(approved_totals.values())
remaining_funds = max(0.0, (total_funds or 0.0) - total_approved)
utilized_column, remaining_column = st.columns(2)
with utilized_column:
    st.markdown(
        f'<div class="br-card"><div class="br-card-label">Total utilized</div>'
        f'<div class="br-card-value">PKR {total_approved:,.0f}</div>'
        '<div class="br-card-note">Approved across all four calls</div></div>',
        unsafe_allow_html=True,
    )
with remaining_column:
    st.markdown(
        f'<div class="br-card"><div class="br-card-label">Remaining Funds</div>'
        f'<div class="br-card-value">PKR {remaining_funds:,.0f}</div>'
        '<div class="br-card-note">Total funds less approved amount</div></div>',
        unsafe_allow_html=True,
    )
call_summary_rows = [
    {
        "Call": call,
        "Amount Requested (PKR)": requested_totals[call],
        "Amount Approved (PKR)": approved_totals[call],
    }
    for call in CALLS
]
call_summary_rows.append(
    {
        "Call": "Total",
        "Amount Requested (PKR)": sum(requested_totals.values()),
        "Amount Approved (PKR)": total_approved,
    }
)
st.dataframe(
    styled_register_table(pd.DataFrame(call_summary_rows)),
    use_container_width=True,
    hide_index=True,
)

save_funding_clicked = st.button(
    "Save funding figures",
    key="save_funding_figures",
    disabled=st.session_state.budget_register_load_failed or not CAN_EDIT,
)
save_register_clicked = st.button(
    "Save register entries",
    key="save_register_entries",
    disabled=st.session_state.budget_register_load_failed or not CAN_EDIT,
)
if (
    save_budget_clicked or save_funding_clicked or save_register_clicked
) and not st.session_state.budget_register_load_failed:
    # --- FIXED: Re-read latest widget values before saving, so Month change is saved ---
    fresh_calls = {}
    for _call in CALLS:
        _columns = CALL_A_COLUMNS if _call == "Call A" else OTHER_CALL_COLUMNS
        _fresh_rows = []
        for _idx, _row in enumerate(working_calls.get(_call, [])):
            _fresh = dict(_row)
            for _col in _columns:
                _key = input_widget_key(selected_year, _call, _idx, _col)
                if _key in st.session_state:
                    _fresh[_col] = st.session_state[_key]
            _fresh_rows.append(_fresh)
        fresh_calls[_call] = clean_call_rows(_call, _fresh_rows)
    working_calls = fresh_calls
    year_data["calls"] = fresh_calls
    # --- END OF FIX ---
    year_data["yearly_budget"] = optional_number(st.session_state[budget_key])
    year_data["total_funds"] = optional_number(st.session_state[funds_key])
    year_data["calls"] = working_calls
    all_years[selected_year] = year_data
    working_years[selected_year] = deepcopy(year_data)
    try:
        DATA_PATH.parent.mkdir(parents=True, exist_ok=True)
        with DATA_PATH.open("w", encoding="utf-8") as register_file:
            json.dump(st.session_state.budget_register_file, register_file, indent=2)
        st.success("Register saved on this computer.")
        st.rerun()
    except OSError as error:
        st.error(f"Could not save the register: {error}")
elif st.session_state.budget_register_load_failed:
    st.warning("Saving is disabled until the existing register file can be read.")

# --- HIDDEN LOGIN FOR ANUM ONLY - TINY DOT AT BOTTOM ---
with st.expander("."):
    if not st.session_state.is_anum:
        st.markdown("### Access")
        anum_password = st.text_input("Anum Password", type="password", key="anum_password_input")
        if st.button("Login as Anum"):
            if anum_password == "Anum1234":
                st.session_state.is_anum = True
                st.rerun()
            else:
                st.error("Incorrect password. Only Anum can edit.")
    else:
        st.success("Logged in as Anum. Edit mode is ON.")
        if st.button("Logout"):
            st.session_state.is_anum = False
            st.rerun()
# --- END OF HIDDEN LOGIN ---

st.caption(
    "Imported approval amounts are preserved up to available funding; new entries are "
    "calculated sequentially across Calls A–D. "
    "Remaining balances are floored at zero. Register data is saved locally when you select a Save button."
)
