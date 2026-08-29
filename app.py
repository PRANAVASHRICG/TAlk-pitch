"""
VARNAVE — Event Registration & Problem Statement Portal
Built with Streamlit + Google Sheets

Flow:
 1) Team registers (Participant 1 required, Participant 2 optional) -> gets a random Team ID
 2) Team comes back, enters Team ID, picks a theme -> gets a random problem statement
    (locked forever once assigned — cannot be changed)
 All data is written live to a Google Sheet.
"""

import random
import re
import string
from datetime import datetime

import gspread
import streamlit as st
from google.oauth2.service_account import Credentials

# =========================================================
# CONFIG — edit these for your event
# =========================================================
SHEET_NAME = "Varnave_Registrations"     # exact name of your Google Sheet file
WORKSHEET_NAME = "Registrations"          # tab name inside the sheet
ID_PREFIX = "VNV"

THEMES = {
    "AI & Machine Learning": [
        "Build a system to detect fake news using NLP",
        "Design a recommendation engine for local farmers",
        "Create an AI model to predict crop yield from weather data",
        "Build an AI chatbot for student mental-health first response",
    ],
    "Web Development": [
        "Build a campus lost-and-found portal",
        "Create a real-time carpooling web app for students",
        "Design an accessible e-learning platform for rural schools",
        "Build a peer-to-peer skill exchange platform",
    ],
    "IoT & Hardware": [
        "Smart irrigation system using soil-moisture sensors",
        "IoT based accident detection and alert system",
        "Smart waste segregation and management system",
        "Home energy monitoring and automation system",
    ],
    "Open Innovation": [
        "Solve a real problem faced by your college canteen",
        "Build a tool to reduce paper usage in your department",
        "Create a solution for better hostel room allocation",
        "Design a system to reduce exam-hall seating chaos",
    ],
}

HEADERS = [
    "Team ID", "Team Name",
    "P1 Name", "P1 Email", "P1 Phone", "P1 Dept", "P1 Year", "P1 College",
    "P2 Name", "P2 Email", "P2 Phone", "P2 Dept", "P2 Year", "P2 College",
    "Registered At", "Theme", "Problem Statement", "Assigned At",
]

# =========================================================
# PAGE SETUP + STYLE
# =========================================================
st.set_page_config(
    page_title="Varnave 2026 | Registration",
    page_icon="🚀",
    layout="centered",
    initial_sidebar_state="collapsed",
)

st.markdown("""
<style>
#MainMenu, footer, header {visibility: hidden;}

.stApp {
    background: radial-gradient(circle at top, #1b1035 0%, #0d0a1f 60%, #05040d 100%);
}

.hero {
    text-align: center;
    padding: 1.2rem 0 0.4rem 0;
}
.hero h1 {
    font-size: 2.6rem;
    font-weight: 800;
    background: linear-gradient(90deg, #a78bfa, #f472b6, #60a5fa);
    -webkit-background-clip: text;
    -webkit-text-fill-color: transparent;
    margin-bottom: 0.1rem;
}
.hero p {
    color: #b8b3d1;
    font-size: 1.05rem;
    margin-top: 0;
}

div[data-testid="stForm"] {
    background: rgba(255,255,255,0.045);
    border: 1px solid rgba(255,255,255,0.10);
    border-radius: 18px;
    padding: 1.6rem 1.6rem 1rem 1.6rem;
    backdrop-filter: blur(6px);
}

.section-label {
    color: #c4b5fd;
    font-weight: 700;
    font-size: 0.95rem;
    text-transform: uppercase;
    letter-spacing: 0.06em;
    margin: 0.6rem 0 0.2rem 0;
    border-bottom: 1px solid rgba(255,255,255,0.12);
    padding-bottom: 0.3rem;
}

.stTextInput input, .stSelectbox div[data-baseweb="select"] > div {
    background-color: rgba(255,255,255,0.06) !important;
    border-radius: 10px !important;
    color: #f1f1f6 !important;
}

.stButton button, .stFormSubmitButton button {
    background: linear-gradient(90deg, #7c3aed, #ec4899) !important;
    color: white !important;
    border: none !important;
    border-radius: 12px !important;
    padding: 0.6rem 1.4rem !important;
    font-weight: 700 !important;
    width: 100%;
    transition: transform 0.15s ease;
}
.stButton button:hover, .stFormSubmitButton button:hover {
    transform: scale(1.015);
}

.id-card {
    text-align: center;
    background: linear-gradient(135deg, rgba(124,58,237,0.25), rgba(236,72,153,0.20));
    border: 1px solid rgba(255,255,255,0.18);
    border-radius: 20px;
    padding: 1.6rem;
    margin: 1rem 0;
}
.id-card .label { color: #d8d2f5; font-size: 0.95rem; letter-spacing: 0.05em; }
.id-card .idval {
    font-size: 2.1rem;
    font-weight: 800;
    color: #fff;
    letter-spacing: 0.06em;
    margin-top: 0.3rem;
}

.theme-card {
    background: rgba(255,255,255,0.05);
    border: 1px solid rgba(255,255,255,0.12);
    border-radius: 14px;
    padding: 1rem 1.2rem;
    margin-bottom: 0.6rem;
}

.locked-box {
    background: rgba(34,197,94,0.10);
    border: 1px solid rgba(34,197,94,0.35);
    border-radius: 16px;
    padding: 1.3rem;
    margin-top: 0.8rem;
}
</style>
""", unsafe_allow_html=True)

st.markdown("""
<div class="hero">
    <h1>🚀 VARNAVE 2026</h1>
    <p>Team Registration &amp; Problem Statement Portal</p>
</div>
""", unsafe_allow_html=True)

# =========================================================
# GOOGLE SHEETS CONNECTION
# =========================================================
@st.cache_resource(show_spinner=False)
def get_worksheet():
    scopes = [
        "https://www.googleapis.com/auth/spreadsheets",
        "https://www.googleapis.com/auth/drive",
    ]
    creds = Credentials.from_service_account_info(
        st.secrets["gcp_service_account"], scopes=scopes
    )
    client = gspread.authorize(creds)
    sheet = client.open(SHEET_NAME)
    try:
        worksheet = sheet.worksheet(WORKSHEET_NAME)
    except gspread.WorksheetNotFound:
        worksheet = sheet.add_worksheet(title=WORKSHEET_NAME, rows=2000, cols=len(HEADERS))
        worksheet.append_row(HEADERS)
    # make sure header row exists / is correct
    if worksheet.row_values(1) != HEADERS:
        worksheet.update("A1", [HEADERS])
    return worksheet


def all_records(worksheet):
    return worksheet.get_all_records()


def generate_unique_id(worksheet):
    existing_ids = set(worksheet.col_values(1)[1:])  # skip header
    while True:
        candidate = ID_PREFIX + "-" + "".join(random.choices(string.digits, k=5))
        if candidate not in existing_ids:
            return candidate


def find_row_by_id(worksheet, team_id):
    try:
        cell = worksheet.find(team_id, in_column=1)
    except gspread.exceptions.CellNotFound:
        return None
    return cell.row


EMAIL_RE = re.compile(r"^[^@\s]+@[^@\s]+\.[^@\s]+$")


def valid_email(x):
    return bool(EMAIL_RE.match(x.strip()))


def valid_phone(x):
    return bool(re.fullmatch(r"\d{10}", x.strip()))


# =========================================================
# NAVIGATION
# =========================================================
tab1, tab2 = st.tabs(["📝  Register Team", "🎯  Get Problem Statement"])

# =========================================================
# TAB 1 — REGISTRATION
# =========================================================
with tab1:
    if "reg_success_id" not in st.session_state:
        st.session_state.reg_success_id = None

    if st.session_state.reg_success_id:
        st.markdown(f"""
        <div class="id-card">
            <div class="label">🎉 Registration Successful — Your Team ID</div>
            <div class="idval">{st.session_state.reg_success_id}</div>
        </div>
        """, unsafe_allow_html=True)
        st.code(st.session_state.reg_success_id, language=None)
        st.warning("Save this Team ID safely — you'll need it to get your problem statement. It cannot be recovered automatically.")
        if st.button("Register another team"):
            st.session_state.reg_success_id = None
            st.rerun()
    else:
        with st.form("registration_form", clear_on_submit=False):
            team_name = st.text_input("Team Name *")

            add_p2 = st.checkbox("➕ Add a second participant (optional)")

            st.markdown('<div class="section-label">Participant 1 (Required)</div>', unsafe_allow_html=True)
            c1, c2 = st.columns(2)
            p1_name = c1.text_input("Full Name *", key="p1_name")
            p1_email = c2.text_input("Email *", key="p1_email")
            c3, c4 = st.columns(2)
            p1_phone = c3.text_input("Phone Number *", key="p1_phone", max_chars=10)
            p1_dept = c4.text_input("Department *", key="p1_dept")
            c5, c6 = st.columns(2)
            p1_year = c5.selectbox("Year *", ["", "1st Year", "2nd Year", "3rd Year", "4th Year"], key="p1_year")
            p1_college = c6.text_input("College Name *", key="p1_college")

            p2_name = p2_email = p2_phone = p2_dept = p2_year = p2_college = ""
            if add_p2:
                st.markdown('<div class="section-label">Participant 2 (Optional)</div>', unsafe_allow_html=True)
                c7, c8 = st.columns(2)
                p2_name = c7.text_input("Full Name", key="p2_name")
                p2_email = c8.text_input("Email", key="p2_email")
                c9, c10 = st.columns(2)
                p2_phone = c9.text_input("Phone Number", key="p2_phone", max_chars=10)
                p2_dept = c10.text_input("Department", key="p2_dept")
                c11, c12 = st.columns(2)
                p2_year = c11.selectbox("Year", ["", "1st Year", "2nd Year", "3rd Year", "4th Year"], key="p2_year")
                p2_college = c12.text_input("College Name", key="p2_college")

            submitted = st.form_submit_button("Submit Registration 🚀")

        if submitted:
            errors = []
            if not team_name.strip():
                errors.append("Team Name is required.")
            for label, val in [("Participant 1 Name", p1_name), ("Participant 1 Dept", p1_dept),
                                ("Participant 1 College", p1_college)]:
                if not val.strip():
                    errors.append(f"{label} is required.")
            if not p1_year:
                errors.append("Participant 1 Year is required.")
            if not valid_email(p1_email):
                errors.append("Participant 1 Email is invalid.")
            if not valid_phone(p1_phone):
                errors.append("Participant 1 Phone must be exactly 10 digits.")

            if add_p2 and any([p2_name, p2_email, p2_phone, p2_dept, p2_year, p2_college]):
                # if they started filling P2, validate what's given
                if p2_email and not valid_email(p2_email):
                    errors.append("Participant 2 Email is invalid.")
                if p2_phone and not valid_phone(p2_phone):
                    errors.append("Participant 2 Phone must be exactly 10 digits.")

            if errors:
                for e in errors:
                    st.error(e)
            else:
                with st.spinner("Saving your registration..."):
                    ws = get_worksheet()

                    # prevent duplicate registration by P1 email
                    existing = all_records(ws)
                    if any(r.get("P1 Email", "").strip().lower() == p1_email.strip().lower() for r in existing):
                        st.error("This email is already registered. Please check your Team ID from before.")
                    else:
                        new_id = generate_unique_id(ws)
                        row = [
                            new_id, team_name.strip(),
                            p1_name.strip(), p1_email.strip(), p1_phone.strip(), p1_dept.strip(), p1_year, p1_college.strip(),
                            p2_name.strip(), p2_email.strip(), p2_phone.strip(), p2_dept.strip(), p2_year, p2_college.strip(),
                            datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                            "", "", "",  # theme, problem statement, assigned at — filled later
                        ]
                        ws.append_row(row)
                        st.session_state.reg_success_id = new_id
                        st.rerun()

# =========================================================
# TAB 2 — THEME + PROBLEM STATEMENT
# =========================================================
with tab2:
    st.markdown("Enter the **Team ID** you received during registration.")
    team_id_input = st.text_input("Team ID", placeholder=f"{ID_PREFIX}-XXXXX").strip().upper()

    if st.button("Continue ➜"):
        st.session_state.lookup_id = team_id_input

    lookup_id = st.session_state.get("lookup_id", "")

    if lookup_id:
        ws = get_worksheet()
        row_num = find_row_by_id(ws, lookup_id)

        if not row_num:
            st.error("Team ID not found. Please check and try again.")
        else:
            row_values = ws.row_values(row_num)
            row_dict = dict(zip(HEADERS, row_values + [""] * (len(HEADERS) - len(row_values))))

            st.success(f"Welcome, **{row_dict['Team Name']}**!")

            if row_dict.get("Theme") and row_dict.get("Problem Statement"):
                # ALREADY LOCKED — show, do not allow change
                st.markdown(f"""
                <div class="locked-box">
                    <b>🔒 Your assignment is locked in</b><br><br>
                    <b>Theme:</b> {row_dict['Theme']}<br>
                    <b>Problem Statement:</b> {row_dict['Problem Statement']}<br>
                    <span style="color:#9ca3af; font-size:0.85rem;">Assigned at {row_dict.get('Assigned At','')}</span>
                </div>
                """, unsafe_allow_html=True)
            else:
                st.markdown("### Choose your theme")
                st.caption("⚠️ Once you pick a theme and get your problem statement, it is final and cannot be changed.")

                theme_choice = st.radio(
                    "Available Themes",
                    list(THEMES.keys()),
                    label_visibility="collapsed",
                )

                confirm = st.checkbox("I understand this choice is final.")

                if st.button("🎲 Get My Problem Statement", disabled=not confirm):
                    with st.spinner("Assigning your problem statement..."):
                        # re-check the row hasn't been assigned in the meantime
                        current_theme = ws.cell(row_num, HEADERS.index("Theme") + 1).value
                        if current_theme:
                            st.warning("A theme was already assigned to this team. Refresh to see it.")
                        else:
                            problem = random.choice(THEMES[theme_choice])
                            now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                            ws.update(
                                f"P{row_num}:R{row_num}",
                                [[theme_choice, problem, now]],
                            )
                            st.balloons()
                            st.rerun()

st.markdown(
    "<p style='text-align:center; color:#6b6483; font-size:0.8rem; margin-top:2rem;'>Varnave 2026 · Powered by Streamlit</p>",
    unsafe_allow_html=True,
)
