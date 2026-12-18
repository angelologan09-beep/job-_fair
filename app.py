import base64
import os
import re
import time
import threading
import streamlit as st
import pandas as pd

EXCEL_FILE  = "Untitled spreadsheet.xlsx"
QR_IMAGE    = "qr_register.png"
SHEET_CSV   = (
    "https://docs.google.com/spreadsheets/d/e/"
    "2PACX-1vST2bfTnjwI2zYgE-DDg017K4GUrY4V_bAnKUzQG2jyR4-C2czt4QnYEm0ZroSDdPKLM22SM4kwtDNG"
    "/pub?gid=1330190250&single=true&output=csv"
)
# Column names in the Google Form sheet
SHEET_NAME_COL  = "Full Name"
SHEET_PHONE_COL = "Whatsapp Contact Number "   # trailing space is intentional


@st.cache_data
def _qr_base64() -> str | None:
    """Read the QR image once and return it as a base64 data URI, or None if missing."""
    if not os.path.exists(QR_IMAGE):
        return None
    with open(QR_IMAGE, "rb") as f:
        data = base64.b64encode(f.read()).decode()
    return f"data:image/png;base64,{data}"


def _file_mtime() -> float:
    """Return the last-modified timestamp of the Excel file."""
    try:
        return os.path.getmtime(EXCEL_FILE)
    except OSError:
        return 0.0


def _load_excel() -> dict[str, str]:
    """Load the local Excel file; re-reads only when the file has changed."""
    mtime = _file_mtime()
    cache = st.session_state.get("_excel_cache")
    if cache is not None and cache["mtime"] == mtime:
        return cache["data"]

    phones: dict[str, str] = {}
    try:
        df = pd.read_excel(EXCEL_FILE, dtype=str)
        name_col  = df.columns[0]
        phone_col = df.columns[1]
        for _, row in df.iterrows():
            name      = str(row[name_col]).strip()  if pd.notna(row[name_col])  else ""
            raw_phone = str(row[phone_col]).strip() if pd.notna(row[phone_col]) else ""
            normalised = normalise_input(raw_phone)
            if normalised and name:
                phones[normalised] = name
    except Exception:
        pass

    st.session_state["_excel_cache"] = {"mtime": mtime, "data": phones}
    return phones


# ── Background Google Sheet fetcher ──────────────────────────────────────────
# Runs in a daemon thread so it never blocks the Streamlit UI.
_sheet_lock  = threading.Lock()
_sheet_store = {"data": {}, "ts": 0.0}   # module-level shared store


def _fetch_sheet_bg() -> None:
    """Fetch the Google Sheet CSV and update the shared store."""
    phones: dict[str, str] = {}
    try:
        df = pd.read_csv(SHEET_CSV, dtype=str)
        for _, row in df.iterrows():
            name      = str(row.get(SHEET_NAME_COL,  "")).strip()
            raw_phone = str(row.get(SHEET_PHONE_COL, "")).strip()
            normalised = normalise_input(raw_phone)
            if normalised and name:
                phones[normalised] = name
    except Exception:
        pass
    with _sheet_lock:
        _sheet_store["data"] = phones
        _sheet_store["ts"]   = time.time()


def _ensure_sheet_fresh() -> None:
    """Trigger a background refresh if data is older than 30 seconds."""
    with _sheet_lock:
        age = time.time() - _sheet_store["ts"]
    if age > 30:
        t = threading.Thread(target=_fetch_sheet_bg, daemon=True)
        t.start()


def _load_sheet() -> dict[str, str]:
    """Return the latest cached Google Sheet data (never blocks)."""
    _ensure_sheet_fresh()
    with _sheet_lock:
        return dict(_sheet_store["data"])


def load_data() -> dict[str, str]:
    """Merge local Excel + live Google Sheet into one phone→name dict."""
    combined = {}
    combined.update(_load_excel())   # existing 2355 students
    combined.update(_load_sheet())   # new Google Form registrations
    return combined


def normalise_input(raw: str) -> str | None:
    """Strip formatting, remove +91/91 prefix, return 10-digit number or None."""
    s = re.sub(r"[\s\-\.\(\)]+", "", raw)
    if s.startswith("+91"):
        s = s[3:]
    elif s.startswith("0091"):
        s = s[4:]
    elif s.startswith("91") and len(s) == 12:
        s = s[2:]
    elif s.startswith("0") and len(s) == 11:
        s = s[1:]
    if re.fullmatch(r"[6-9]\d{9}", s):
        return s
    return None


# ── Page config ──────────────────────────────────────────────────────────────
st.set_page_config(
    page_title="Job Fair Registration Verification",
    page_icon="🎓",
    layout="centered",
)

# ── Minimal custom CSS ────────────────────────────────────────────────────────
st.markdown(
    """
    <style>
        .main { max-width: 560px; margin: 0 auto; }
        .block-container { padding-top: 2rem; padding-bottom: 2rem; }
        .result-box {
            padding: 1.2rem 1.6rem;
            border-radius: 8px;
            font-size: 1.25rem;
            font-weight: 700;
            text-align: center;
            letter-spacing: 0.04em;
            margin-top: 1rem;
        }
        .registered   { background: #d1fae5; color: #065f46; border: 2px solid #34d399; }
        .unregistered { background: #fee2e2; color: #991b1b; border: 2px solid #f87171; }
    </style>
    """,
    unsafe_allow_html=True,
)

# ── Load database (auto-reloads when Excel file is saved) ────────────────────
phones_db = load_data()

# ── UI ────────────────────────────────────────────────────────────────────────
st.title("🎓 Job Fair Registration Verification")
st.markdown("---")

# Session state for the input and result
if "mobile_input" not in st.session_state:
    st.session_state.mobile_input = ""
if "result" not in st.session_state:
    st.session_state.result = None   # None | "registered" | "unregistered"
if "student_name" not in st.session_state:
    st.session_state.student_name = ""

mobile = st.text_input(
    "Enter Mobile Number",
    value=st.session_state.mobile_input,
    placeholder="e.g. 9876543210 or +919876543210",
    max_chars=15,
    key="mobile_input",
)

col1, col2 = st.columns([2, 1])

with col1:
    check_clicked = st.button("✅ Check Registration", use_container_width=True, type="primary")

with col2:
    clear_clicked = st.button("🔄 Clear", use_container_width=True)

# ── Handle clear ──────────────────────────────────────────────────────────────
if clear_clicked:
    st.session_state.mobile_input = ""
    st.session_state.result = None
    st.session_state.student_name = ""
    st.rerun()

# ── Handle check ─────────────────────────────────────────────────────────────
if check_clicked:
    raw = st.session_state.mobile_input.strip()
    if not raw:
        st.warning("Please enter a mobile number before checking.")
    else:
        normalised = normalise_input(raw)
        if normalised is None:
            st.error("Invalid mobile number. Please enter a valid 10-digit Indian mobile number.")
            st.session_state.result = None
            st.session_state.student_name = ""
        elif normalised in phones_db:
            st.session_state.result = "registered"
            st.session_state.student_name = phones_db[normalised]
        else:
            st.session_state.result = "unregistered"
            st.session_state.student_name = ""

# ── Show result ───────────────────────────────────────────────────────────────
if st.session_state.result == "registered":
    name_html = f'<div style="font-size:1rem;font-weight:400;margin-top:0.4rem;opacity:0.85;">{st.session_state.student_name}</div>'
    st.markdown(
        f'<div class="result-box registered">✅ STUDENT REGISTERED{name_html}</div>',
        unsafe_allow_html=True,
    )
elif st.session_state.result == "unregistered":
    st.markdown(
        '<div class="result-box unregistered">❌ STUDENT NOT REGISTERED</div>',
        unsafe_allow_html=True,
    )
    qr_src = _qr_base64()
    if qr_src:
        st.markdown(
            f"""
            <div style="text-align:center; margin-top:1.2rem;">
                <img src="{qr_src}" width="200"
                     style="border-radius:8px; border:1px solid #e5e7eb;" />
                <p style="margin-top:0.6rem; color:#57606a; font-size:0.9rem;">
                    Not registered yet? Scan the QR code above or<br>
                    <a href="https://docs.google.com/forms/d/e/1FAIpQLSelNya06x6N-C6J-g8H53jpIjHkHrJc0Ix9LQc7Wxsh7J1gog/viewform"
                       target="_blank"
                       style="color:#3b82d4; font-weight:700; text-decoration:none;">
                        👉 Click here to fill the Registration Form
                    </a>
                </p>
            </div>
            """,
            unsafe_allow_html=True,
        )

st.markdown("---")
st.caption(f"Database loaded: **{len(phones_db):,}** registered students")
