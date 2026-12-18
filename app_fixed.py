# app_v2.py
# uKids Kids Availability Form
#
# Window:  Monday 05:00 SAST  →  Sunday 23:00 SAST
# Target:  the services of that same week (normally Sunday Morning + Evening)
#
# Christmas week (the Mon–Sun week containing 25 Dec) is automatic every year:
# it adds a Christmas morning service on 25 Dec and switches on the Christmas
# look. One submission covers all of that week's services. Other one-off weeks
# can be set in SPECIAL_WEEKS below.
#
# Sheet tabs managed automatically:
#   "uKids Kids SB"  — master child list
#                      (Family Code | Name & Surname | Age | Birth Year | Birth Year Recorded)
#   "Master Log"     — every submission ever appended (never modified)
#   "27 Dec 2026"    — auto-created after window closes; latest submission per child, flattened
#
# Birth year: asked once per child. If "Birth Year" is empty for a child, the
# availability form asks for it before that family can submit. Once saved it is
# never asked again (clear the cell in the sheet to ask again).

import re
import time
import random
from datetime import datetime, timedelta

import pandas as pd
import streamlit as st

try:
    from zoneinfo import ZoneInfo
except ImportError:
    try:
        from backports.zoneinfo import ZoneInfo
    except ImportError:
        ZoneInfo = None

try:
    import gspread
    from gspread.exceptions import APIError, WorksheetNotFound
    from gspread.utils import rowcol_to_a1
except ImportError:
    gspread = None
    class APIError(Exception):
        pass
    class WorksheetNotFound(Exception):
        pass
    def rowcol_to_a1(row, col):
        letters = ""
        while col:
            col, rem = divmod(col - 1, 26)
            letters = chr(65 + rem) + letters
        return f"{letters}{row}"


# ─────────────────────────────────────────────────────────────
# Constants
# ─────────────────────────────────────────────────────────────
TZ_NAME   = "Africa/Johannesburg"
TAB_SB        = "uKids Kids SB"
TAB_FINAL     = "Final Schedule"
MAX_KIDS      = 5

# Columns kept on the child list. New columns are added to the right of the
# existing ones automatically; nothing already in the sheet is moved.
SB_COLS = ["Family Code", "Name & Surname", "Age", "Birth Year", "Birth Year Recorded"]

# Earliest birth year offered in the dropdowns.
MIN_BIRTH_YEAR = 2000

# ── Services ────────────────────────────────────────────────
# "key"   = column name in the Master Log and value in the weekly "Service" column
# "label" = what parents see on the form
# "date"  = actual day of the service (YYYY-MM-DD); None means the Sunday
DEFAULT_SERVICES = [
    {"key": "Morning", "label": "Morning", "date": None},
    {"key": "Evening", "label": "Evening", "date": None},
]

# One-off weeks with extra / different services, keyed by that week's Sunday.
# Christmas does NOT need an entry here — it is handled automatically every year.
# An entry here overrides the automatic services for that week. Example:
#   "2027-03-28": [
#       {"key": "Good Friday", "label": "Good Friday", "date": "2027-03-26"},
#       {"key": "Morning",     "label": "Easter Sunday morning", "date": None},
#       {"key": "Evening",     "label": "Easter Sunday evening", "date": None},
#   ],
SPECIAL_WEEKS = {}

TEAL   = "#5BC4C0"
ORANGE = "#E8724A"
PURPLE = "#7B4FA6"
YELLOW = "#F5C842"
CREAM  = "#FAF6EE"
WHITE  = "#FFFFFF"
DARK   = "#2A2A2A"
MUTED  = "#7A6F6F"


def weekly_tab_name(service_date_str: str) -> str:
    """'2026-06-22'  ->  '22 Jun 2026'"""
    try:
        dt = datetime.strptime(service_date_str, "%Y-%m-%d")
        return f"{dt.day} {dt.strftime('%b %Y')}"
    except Exception:
        return service_date_str


def short_day(date_str: str) -> str:
    """'2026-12-25'  ->  'Fri 25 Dec'"""
    try:
        dt = datetime.strptime(date_str, "%Y-%m-%d")
        return f"{dt.strftime('%a')} {dt.day} {dt.strftime('%b')}"
    except Exception:
        return date_str


def is_christmas_week(service_date_str: str) -> bool:
    """True for the Monday–Sunday week that contains 25 December, every year.
    That week's Sunday always falls between 25 and 31 December."""
    try:
        sunday = datetime.strptime(service_date_str, "%Y-%m-%d")
    except Exception:
        return False
    return sunday.month == 12 and 25 <= sunday.day <= 31


def christmas_services(service_date_str: str) -> list:
    """Christmas week every year: Christmas morning on 25 Dec plus the Sunday
    services. If 25 Dec is itself the Sunday, the Sunday services are the
    Christmas services, so there is no separate extra one."""
    year = service_date_str[:4]
    if service_date_str == f"{year}-12-25":
        return [
            {"key": "Morning", "label": "Christmas Sunday morning", "date": None},
            {"key": "Evening", "label": "Christmas Sunday evening", "date": None},
        ]
    return [
        {"key": "Christmas Morning", "label": "Christmas morning", "date": f"{year}-12-25"},
        {"key": "Morning",           "label": "Sunday morning",    "date": None},
        {"key": "Evening",           "label": "Sunday evening",    "date": None},
    ]


def easter_sunday(year: int) -> datetime:
    """Western (Gregorian) Easter Sunday for the given year."""
    a = year % 19
    b, c = divmod(year, 100)
    d, e = divmod(b, 4)
    f = (b + 8) // 25
    g = (b - f + 1) // 3
    h = (19 * a + b - d - g + 15) % 30
    i, k = divmod(c, 4)
    l = (32 + 2 * e + 2 * i - h - k) % 7
    m = (a + 11 * h + 22 * l) // 451
    month, day = divmod(h + l - 7 * m + 114, 31)
    return datetime(year, month, day + 1)


def is_easter_week(service_date_str: str) -> bool:
    """True for the Monday–Sunday week whose Sunday is Easter Sunday, every year."""
    try:
        sunday = datetime.strptime(service_date_str, "%Y-%m-%d")
    except Exception:
        return False
    return sunday == easter_sunday(sunday.year)


def easter_services(service_date_str: str) -> list:
    """Easter week every year: Good Friday morning plus Easter Sunday morning and evening."""
    good_friday = (datetime.strptime(service_date_str, "%Y-%m-%d") - timedelta(days=2)).strftime("%Y-%m-%d")
    return [
        {"key": "Good Friday Morning", "label": "Good Friday morning",   "date": good_friday},
        {"key": "Morning",             "label": "Easter Sunday morning", "date": None},
        {"key": "Evening",             "label": "Easter Sunday evening", "date": None},
    ]


def has_special_services(service_date_str: str) -> bool:
    return (
        service_date_str in SPECIAL_WEEKS
        or is_christmas_week(service_date_str)
        or is_easter_week(service_date_str)
    )


def services_for_week(service_date_str: str) -> list:
    """Services for the week whose Sunday is service_date_str, with real dates filled in."""
    if service_date_str in SPECIAL_WEEKS:
        base = SPECIAL_WEEKS[service_date_str]
    elif is_christmas_week(service_date_str):
        base = christmas_services(service_date_str)
    elif is_easter_week(service_date_str):
        base = easter_services(service_date_str)
    else:
        base = DEFAULT_SERVICES
    out = []
    for s in base:
        out.append({
            "key":   s["key"],
            "label": s["label"],
            "date":  s.get("date") or service_date_str,
        })
    return out


# ─────────────────────────────────────────────────────────────
# Time helpers
# ─────────────────────────────────────────────────────────────
def get_now_sast() -> datetime:
    if ZoneInfo:
        return datetime.now(ZoneInfo(TZ_NAME)).replace(tzinfo=None)
    return datetime.utcnow() + timedelta(hours=2)


def get_window():
    now               = get_now_sast()
    days_since_monday = now.weekday()
    monday            = now.replace(hour=0, minute=0, second=0, microsecond=0) - timedelta(days=days_since_monday)
    opening_dt        = monday.replace(hour=5,  minute=0, second=0, microsecond=0)
    deadline_dt       = (monday + timedelta(days=6)).replace(hour=23, minute=0, second=0, microsecond=0)
    sunday_dt         = monday + timedelta(days=6)
    service_date_str  = sunday_dt.strftime("%Y-%m-%d")
    is_open           = opening_dt <= now < deadline_dt
    return is_open, service_date_str, opening_dt, deadline_dt, now


def get_closed_info(now: datetime, opening_dt: datetime, deadline_dt: datetime):
    """While the form is closed: (Sunday of the week that just closed, next opening, next deadline)."""
    if now < opening_dt:
        # Monday 00:00–05:00: last week's window closed last night; this week's opens today.
        last_closed_sunday = opening_dt - timedelta(days=1)
        next_open          = opening_dt
    else:
        # Sunday 23:00–24:00: this week's window just closed; next opens tomorrow.
        last_closed_sunday = deadline_dt
        next_open          = opening_dt + timedelta(days=7)
    next_deadline = (next_open + timedelta(days=6)).replace(hour=23, minute=0, second=0, microsecond=0)
    return last_closed_sunday.strftime("%Y-%m-%d"), next_open, next_deadline


def format_time_remaining(delta_seconds: float) -> str:
    secs = max(0, int(delta_seconds))
    hrs  = secs // 3600
    mins = (secs % 3600) // 60
    return f"{hrs}h {mins}m" if hrs > 0 else f"{mins}m"


# The Christmas and Easter looks show every year, only while that week's form
# is open. Every other week uses the normal uKids colours.
_theme_open, _theme_week, _, _, _ = get_window()
IS_CHRISTMAS = _theme_open and is_christmas_week(_theme_week)
IS_EASTER    = _theme_open and is_easter_week(_theme_week)

# Header wording depends on whether that week has a separate Christmas-day
# service (not the case when 25 Dec is itself the Sunday).
HAS_XMAS_SERVICE = any(
    s["key"] != "Morning" and s["key"] != "Evening" for s in services_for_week(_theme_week)
)


# ─────────────────────────────────────────────────────────────
# Page config & CSS
# ─────────────────────────────────────────────────────────────
st.set_page_config(
    page_title=(
        "uKids Christmas Availability" if IS_CHRISTMAS
        else "uKids Easter Availability" if IS_EASTER
        else "uKids Availability"
    ),
    page_icon="🎄" if IS_CHRISTMAS else "🌸" if IS_EASTER else None,
    layout="centered",
)

st.markdown(f"""
<style>
  @import url('https://fonts.googleapis.com/css2?family=Nunito:wght@400;600;700;800;900&display=swap');
  html, body, [class*="css"] {{ font-family: 'Nunito', sans-serif; }}
  :root {{
    --teal:{TEAL}; --orange:{ORANGE}; --purple:{PURPLE};
    --yellow:{YELLOW}; --cream:{CREAM}; --white:{WHITE};
    --dark:{DARK}; --muted:{MUTED};
  }}
  .stApp {{ background:var(--cream); }}
  section[data-testid="stSidebar"] {{ display:none; }}

  /* ── BLACK text on everything by default ── */
  html, body, .stApp, .stApp * {{
    color: var(--dark) !important;
  }}

  /* ── WHITE text on coloured backgrounds — must come AFTER the black rule ── */
  .ukids-hero *,
  .info-banner, .info-banner *,
  .closed-banner, .closed-banner * {{
    color: var(--white) !important;
  }}

  /* ── Buttons always white text ── */
  .stButton > button, .stButton > button * {{
    color: var(--white) !important;
  }}

  /* ── Section pill (yellow background) stays dark ── */
  .section-pill {{ color: var(--dark) !important; }}

  .ukids-hero {{
    background:var(--teal); border-radius:20px;
    padding:34px 28px 28px; margin-bottom:28px;
    text-align:center; position:relative; overflow:hidden;
  }}
  .ukids-hero::before {{
    content:''; position:absolute; top:-40px; right:-40px;
    width:160px; height:160px; background:var(--orange); border-radius:50%; opacity:0.28;
  }}
  .ukids-hero::after {{
    content:''; position:absolute; bottom:-30px; left:-30px;
    width:110px; height:110px; background:var(--purple); border-radius:50%; opacity:0.22;
  }}
  .ukids-hero-content {{ position:relative; z-index:2; }}
  .ukids-hero h1 {{
    font-size:2rem; font-weight:900; color:var(--white);
    margin:0 0 6px; letter-spacing:-0.5px; text-shadow:0 2px 8px rgba(0,0,0,0.15);
  }}
  .ukids-hero p {{ font-size:1rem; color:var(--white); opacity:0.93; margin:0; }}

  .ukids-card {{
    background:var(--white); border-radius:14px;
    padding:20px 20px 16px; margin-bottom:16px;
    box-shadow:0 2px 8px rgba(0,0,0,0.06); border-top:4px solid var(--teal);
  }}
  .ukids-card-orange {{ border-top-color:var(--orange); }}
  .ukids-card-purple {{ border-top-color:var(--purple); }}
  .ukids-card h3 {{
    font-size:1.05rem; font-weight:800; color:var(--dark);
    margin:0 0 12px; text-transform:uppercase; letter-spacing:0.04em;
  }}

  .info-banner {{
    background:linear-gradient(135deg, var(--purple) 0%, #9B6FC6 100%);
    border-radius:12px; padding:14px 18px;
    font-size:0.88rem; color:var(--white); margin-bottom:16px; line-height:1.75;
  }}
  .info-banner strong {{ font-weight:800; }}

  .closed-banner {{
    background:linear-gradient(135deg, var(--purple) 0%, #9B6FC6 100%);
    border-radius:12px; padding:16px 18px; font-size:0.95rem;
    color:var(--white); margin-bottom:16px; line-height:1.7; text-align:center;
  }}

  .kid-block {{
    background:#F7F5FF; border:1.5px solid #D6CCF0;
    border-radius:12px; padding:14px 16px 10px; margin-bottom:14px;
  }}
  .kid-name {{ font-size:1.05rem; font-weight:800; color:var(--purple); }}
  .kid-age  {{ font-size:0.82rem; color:var(--muted); margin-bottom:8px; }}
  .kid-age-missing {{ font-size:0.82rem; font-weight:800; color:var(--orange) !important; margin-bottom:8px; }}

  .child-block {{
    background:#FFF8F0; border:1.5px solid #FCDAB8;
    border-radius:12px; padding:16px 16px 10px; margin-bottom:14px;
  }}
  .child-block-label {{
    font-size:0.75rem; font-weight:800; color:var(--orange);
    text-transform:uppercase; letter-spacing:0.06em; margin-bottom:8px;
  }}

  hr {{ border-color:#EDE8DC; margin:10px 0; }}

  .sticky-submit {{
    position:sticky; bottom:0; z-index:999;
    background:var(--cream); padding:10px 0 4px; border-top:2px solid #EDE8DC;
  }}

  .stButton > button {{
    width:100%; height:52px; font-size:1.05rem; font-weight:800;
    border-radius:12px; background:var(--teal) !important;
    color:var(--white) !important; border:none !important;
    letter-spacing:0.02em; transition:background 0.2s, transform 0.1s;
  }}
  .stButton > button:hover {{ background:#3AADA9 !important; transform:translateY(-1px); }}
  .stButton > button:active {{ transform:translateY(0); }}

  .section-pill {{
    display:inline-block; background:var(--yellow); color:var(--dark);
    font-size:0.7rem; font-weight:800; text-transform:uppercase;
    letter-spacing:0.08em; padding:3px 10px; border-radius:20px; margin-bottom:10px;
  }}

  @media (max-width:520px) {{
    div[data-testid="column"] {{ width:100% !important; flex:0 0 100% !important; }}
    .ukids-hero h1 {{ font-size:1.55rem; }}
  }}
</style>
""", unsafe_allow_html=True)

# ── Christmas look (every year, only while the Christmas-week form is open) ──
XMAS_RED   = "#C62828"
XMAS_GREEN = "#1E7A4C"
XMAS_GOLD  = "#E8B923"

if IS_CHRISTMAS:
    st.markdown(f"""
<style>
  :root {{
    --teal:{XMAS_GREEN}; --orange:{XMAS_RED}; --purple:{XMAS_RED};
    --yellow:{XMAS_GOLD}; --cream:#E6F2EA;
  }}
  /* frosty green page with falling-snow dots (replaces the beige) */
  .stApp {{
    background-color:#E6F2EA;
    background-image:
      radial-gradient(#FFFFFF 2px, transparent 2.4px),
      radial-gradient(rgba(255,255,255,0.75) 1.2px, transparent 1.6px);
    background-size:34px 34px, 22px 22px;
    background-position:0 0, 11px 13px;
  }}
  /* Streamlit's own header bar matches the page */
  header[data-testid="stHeader"] {{ background:#E6F2EA; }}

  .ukids-hero {{
    background:linear-gradient(135deg, #B71C1C 0%, {XMAS_RED} 55%, #D84343 100%);
    padding-top:44px; border-bottom:6px solid {XMAS_GREEN};
  }}
  .ukids-hero::before {{ background:{XMAS_GOLD}; opacity:0.22; }}
  .ukids-hero::after  {{ background:#FFFFFF;     opacity:0.12; }}

  /* string of fairy lights across the top of the header */
  .xmas-lights {{
    position:absolute; top:0; left:0; right:0; z-index:3;
    display:flex; justify-content:space-around; padding:0 10px;
    border-top:2px solid rgba(0,0,0,0.25);
  }}
  .xmas-lights span {{
    display:block; width:10px; height:14px; margin-top:4px;
    border-radius:50% 50% 50% 50% / 60% 60% 40% 40%;
    animation:xmas-twinkle 1.6s ease-in-out infinite alternate;
  }}
  .xmas-lights span:nth-child(4n+1) {{ background:#FFD54F; box-shadow:0 0 8px #FFD54F; }}
  .xmas-lights span:nth-child(4n+2) {{ background:#69F0AE; box-shadow:0 0 8px #69F0AE; animation-delay:.4s; }}
  .xmas-lights span:nth-child(4n+3) {{ background:#FFFFFF; box-shadow:0 0 8px #FFFFFF; animation-delay:.8s; }}
  .xmas-lights span:nth-child(4n+4) {{ background:#40C4FF; box-shadow:0 0 8px #40C4FF; animation-delay:1.2s; }}
  @keyframes xmas-twinkle {{ from {{ opacity:1; }} to {{ opacity:0.35; }} }}

  /* gently falling snowflakes inside the header */
  .xmas-snow {{ position:absolute; inset:0; z-index:1; pointer-events:none; overflow:hidden; }}
  .xmas-snow span {{
    position:absolute; top:-20px; font-size:14px; opacity:0.95;
    text-shadow:0 0 4px rgba(255,255,255,0.8);
    animation:xmas-fall linear infinite;
  }}
  @keyframes xmas-fall {{
    0%   {{ transform:translateY(0) rotate(0deg); }}
    100% {{ transform:translateY(260px) rotate(180deg); }}
  }}
  @media (prefers-reduced-motion: reduce) {{
    .xmas-snow span, .xmas-lights span {{ animation:none; }}
    .xmas-snow span {{ display:none; }}
  }}

  .xmas-tag {{
    display:inline-block; background:{XMAS_GOLD}; border-radius:20px;
    padding:3px 12px; margin-bottom:10px;
    font-size:0.72rem; font-weight:900; letter-spacing:0.1em; text-transform:uppercase;
  }}
  .ukids-hero .xmas-tag {{ color:#5A1010 !important; }}

  .info-banner, .closed-banner {{
    background:linear-gradient(135deg, {XMAS_GREEN} 0%, #2E9A62 100%);
    border-left:6px solid {XMAS_GOLD};
  }}

  .ukids-card {{ border-top:4px solid {XMAS_GREEN}; }}
  .ukids-card-purple {{ border-top-color:{XMAS_RED}; }}
  .ukids-card-orange {{ border-top-color:{XMAS_GOLD}; }}

  .kid-block  {{ background:#FFFFFF; border-color:#9FD0B2; }}
  .child-block {{ background:#FFF3F3; border-color:#F3C4C4; }}

  .stButton > button:hover {{ background:#17603C !important; }}
</style>
""", unsafe_allow_html=True)

    snow_spans = "".join(
        f'<span style="left:{left}%;animation-duration:{dur}s;animation-delay:{delay}s;font-size:{size}px">❄</span>'
        for left, dur, delay, size in [
            (6, 7, 0, 12), (15, 9, 2, 16), (27, 8, 4, 11), (38, 10, 1, 14), (49, 7.5, 3, 12),
            (60, 9.5, 0.5, 17), (71, 8, 2.5, 12), (82, 10, 4.5, 15), (92, 7, 1.5, 11),
        ]
    )
    lights = "<span></span>" * 18
    st.markdown(f"""
<div class="ukids-hero">
  <div class="xmas-lights">{lights}</div>
  <div class="xmas-snow">{snow_spans}</div>
  <div class="ukids-hero-content">
    <span class="xmas-tag">🎄 Christmas week 🎄</span>
    <h1>uKids Christmas Availability</h1>
    <p>{"Christmas morning and Sunday services — let us know which ones your children can serve at."
        if HAS_XMAS_SERVICE else
        "Let us know which Christmas Sunday services your children can serve at."}</p>
  </div>
</div>
""", unsafe_allow_html=True)

elif IS_EASTER:
    EASTER_PURPLE = "#6B3FA0"
    EASTER_ROSE   = "#C2577A"
    EASTER_GOLD   = "#F2C14E"
    EASTER_GREEN  = "#5FA777"
    st.markdown(f"""
<style>
  :root {{
    --teal:{EASTER_PURPLE}; --orange:{EASTER_ROSE}; --purple:{EASTER_PURPLE};
    --yellow:{EASTER_GOLD}; --cream:#F4EEFA;
  }}
  /* soft lilac page with little pastel spring dots (replaces the beige) */
  .stApp {{
    background-color:#F4EEFA;
    background-image:
      radial-gradient(#F7C6D9 2px, transparent 2.4px),
      radial-gradient(#FBE3A6 1.8px, transparent 2.2px),
      radial-gradient(#C9E8D2 1.6px, transparent 2px);
    background-size:44px 44px, 44px 44px, 44px 44px;
    background-position:0 0, 22px 15px, 11px 30px;
  }}
  header[data-testid="stHeader"] {{ background:#F4EEFA; }}

  /* sunrise header */
  .ukids-hero {{
    background:linear-gradient(180deg, #3E2A6E 0%, {EASTER_PURPLE} 45%, {EASTER_ROSE} 100%);
    border-bottom:6px solid {EASTER_GOLD};
    padding-top:40px; padding-bottom:40px;
  }}
  .ukids-hero::before {{ background:#F7C6D9; opacity:0.18; }}
  .ukids-hero::after  {{ background:{EASTER_GREEN}; opacity:0.25; }}

  /* the rising sun with slowly turning rays, behind the text */
  .easter-sun {{
    position:absolute; left:50%; bottom:-150px; width:300px; height:300px;
    margin-left:-150px; border-radius:50%; z-index:1; pointer-events:none;
    background:radial-gradient(circle, rgba(255,226,140,0.95) 0%, rgba(242,193,78,0.75) 32%,
                               rgba(242,193,78,0.25) 52%, transparent 70%);
  }}
  .easter-rays {{
    position:absolute; left:50%; bottom:-330px; width:660px; height:660px;
    margin-left:-330px; border-radius:50%; z-index:1; pointer-events:none;
    background:repeating-conic-gradient(rgba(255,236,170,0.16) 0deg 7deg, transparent 7deg 20deg);
    -webkit-mask-image:radial-gradient(circle, #000 25%, transparent 70%);
            mask-image:radial-gradient(circle, #000 25%, transparent 70%);
    animation:easter-turn 60s linear infinite;
  }}
  @keyframes easter-turn {{ to {{ transform:rotate(360deg); }} }}

  /* blossoms drifting down */
  .easter-petals {{ position:absolute; inset:0; z-index:1; pointer-events:none; overflow:hidden; }}
  .easter-petals span {{
    position:absolute; top:-24px; opacity:0.9;
    animation:easter-drift linear infinite;
  }}
  @keyframes easter-drift {{
    0%   {{ transform:translate(0, 0) rotate(0deg); }}
    50%  {{ transform:translate(18px, 140px) rotate(120deg); }}
    100% {{ transform:translate(-6px, 290px) rotate(240deg); }}
  }}
  @media (prefers-reduced-motion: reduce) {{
    .easter-rays {{ animation:none; }}
    .easter-petals span {{ display:none; }}
  }}

  .ukids-hero h1, .ukids-hero p {{ text-shadow:0 2px 10px rgba(40,10,60,0.45); }}
  .easter-cross {{ font-size:1.6rem; line-height:1; margin-bottom:6px; }}
  .ukids-hero .easter-cross {{ color:#FFE9A8 !important; text-shadow:0 0 14px rgba(255,220,120,0.9); }}

  .easter-tag {{
    display:inline-block; background:{EASTER_GOLD}; border-radius:20px;
    padding:3px 12px; margin-bottom:10px;
    font-size:0.72rem; font-weight:900; letter-spacing:0.1em; text-transform:uppercase;
  }}
  .ukids-hero .easter-tag {{ color:#4A2C6E !important; }}

  .info-banner, .closed-banner {{
    background:linear-gradient(135deg, {EASTER_PURPLE} 0%, #9B6FC6 100%);
    border-left:6px solid {EASTER_GOLD};
  }}

  .ukids-card {{ border-top:4px solid {EASTER_PURPLE}; }}
  .ukids-card-purple {{ border-top-color:{EASTER_ROSE}; }}
  .ukids-card-orange {{ border-top-color:{EASTER_GOLD}; }}

  .kid-block  {{ background:#FFFFFF; border-color:#D9C6EE; }}
  .child-block {{ background:#FFF4F8; border-color:#F3C9DA; }}
  .section-pill {{ background:{EASTER_GOLD}; }}

  .stButton > button:hover {{ background:#55307F !important; }}
</style>
""", unsafe_allow_html=True)

    petal_spans = "".join(
        f'<span style="left:{left}%;animation-duration:{dur}s;animation-delay:{delay}s;font-size:{size}px">{ch}</span>'
        for left, dur, delay, size, ch in [
            (5, 11, 0, 14, "🌸"), (17, 13, 3, 12, "🌼"), (29, 12, 6, 13, "🌸"),
            (70, 12.5, 1, 14, "🌸"), (81, 11, 4, 12, "🌼"), (93, 13.5, 2, 13, "🌸"),
        ]
    )
    st.markdown(f"""
<div class="ukids-hero">
  <div class="easter-rays"></div>
  <div class="easter-sun"></div>
  <div class="easter-petals">{petal_spans}</div>
  <div class="ukids-hero-content">
    <div class="easter-cross">✝</div>
    <span class="easter-tag">Easter weekend</span>
    <h1>uKids Easter Availability</h1>
    <p>Good Friday and Easter Sunday services — let us know which ones your children can serve at.</p>
  </div>
</div>
""", unsafe_allow_html=True)

else:
    st.markdown("""
<div class="ukids-hero">
  <div class="ukids-hero-content">
    <h1>uKids Availability</h1>
    <p>Let us know which services your children can serve at this week.</p>
  </div>
</div>
""", unsafe_allow_html=True)


PILE_COLOURS = {
    # Christmas baubles: (main colour, darker edge)
    "bauble": [("#D62839", "#8E1020"), ("#E8B923", "#9C7300"), ("#1E7A4C", "#0F4A2C"),
               ("#C9D3DD", "#7D8A97"), ("#2F6FD6", "#173F85"), ("#B5179E", "#6A0C5C")],
    # Easter eggs: (main colour, stripe / dot colour)
    "egg":    [("#F7B2CC", "#FFFFFF"), ("#B9E4C9", "#FFFFFF"), ("#FBE3A6", "#F29CB9"),
               ("#CDB8F0", "#FFF3B0"), ("#A8D8F0", "#FFFFFF"), ("#FFC9A8", "#B9E4C9")],
}


def show_pile(kind: str):
    """Baubles or eggs fall from the top of the screen and pile up at the
    bottom, then fade away after a few seconds. Pure CSS (no scripts)."""
    rng     = random.Random()
    colours = PILE_COLOURS[kind]
    rows    = [13, 11, 9, 7, 5, 3]          # widest row at the bottom → a mound
    items   = []
    for r, count in enumerate(rows):
        for i in range(count):
            main, accent = rng.choice(colours)
            offset = (i - (count - 1) / 2) * 7.2 + rng.uniform(-1.2, 1.2)    # vw from centre
            delay  = r * 0.35 + rng.uniform(0, 0.6)
            rot    = rng.uniform(-25, 25) if kind == "bauble" else rng.uniform(-35, 35)
            style  = (
                f"left:calc(50% + {offset:.2f}vw);"
                f"bottom:calc({r} * var(--pile-row) + {rng.uniform(-3, 3):.1f}px);"
                f"--main:{main};--accent:{accent};--rot:{rot:.0f}deg;"
                f"animation-delay:{delay:.2f}s;"
            )
            if kind == "egg":
                pattern = rng.choice(["stripes", "dots", "zigzag"])
                items.append(f'<i class="pile-egg {pattern}" style="{style}"></i>')
            else:
                items.append(f'<i class="pile-bauble" style="{style}"></i>')

    st.markdown(f"""
<style>
  .pile-overlay {{
    position:fixed; inset:0; z-index:100000; pointer-events:none; overflow:hidden;
    --pile-size:clamp(30px, 6.4vw, 54px);
    --pile-row:calc(var(--pile-size) * 0.78);
    animation:pile-fade 1.2s ease 7s forwards;
  }}
  @keyframes pile-fade {{ to {{ opacity:0; visibility:hidden; }} }}
  .pile-overlay i {{
    position:absolute; display:block; margin-left:calc(var(--pile-size) / -2);
    transform:translateY(-120vh);
    animation:pile-fall 1.3s cubic-bezier(.45,.05,.55,.95) forwards;
  }}
  @keyframes pile-fall {{
    0%   {{ transform:translateY(-120vh) rotate(0deg); }}
    68%  {{ transform:translateY(0) rotate(var(--rot)); }}
    80%  {{ transform:translateY(-16px) rotate(var(--rot)); }}
    90%  {{ transform:translateY(0) rotate(var(--rot)); }}
    95%  {{ transform:translateY(-4px) rotate(var(--rot)); }}
    100% {{ transform:translateY(0) rotate(var(--rot)); }}
  }}

  /* Christmas bauble: shiny ball with a gold cap */
  .pile-bauble {{
    width:var(--pile-size); height:var(--pile-size); border-radius:50%;
    background:
      radial-gradient(circle at 32% 28%, rgba(255,255,255,0.95) 0 9%, rgba(255,255,255,0) 22%),
      radial-gradient(circle at 50% 50%, var(--main) 0 55%, var(--accent) 100%);
    box-shadow:inset 0 -4px 8px rgba(0,0,0,0.25), 0 3px 6px rgba(0,0,0,0.25);
  }}
  .pile-bauble::before {{
    content:''; position:absolute; left:50%; top:-14%; width:28%; height:18%;
    transform:translateX(-50%); border-radius:3px 3px 1px 1px;
    background:linear-gradient(90deg, #A67C00, #F5D76E, #A67C00);
  }}
  .pile-bauble::after {{
    content:''; position:absolute; left:50%; top:-26%; width:16%; height:16%;
    transform:translateX(-50%); border-radius:50%; border:2px solid #C9A227;
  }}

  /* Easter egg: pastel egg shape with stripes, dots or zigzags */
  .pile-egg {{
    width:calc(var(--pile-size) * 0.8); height:var(--pile-size);
    margin-left:calc(var(--pile-size) * -0.4);
    border-radius:50% 50% 50% 50% / 60% 60% 40% 40%;
    background-color:var(--main);
    box-shadow:inset -5px -6px 10px rgba(0,0,0,0.12), inset 4px 4px 8px rgba(255,255,255,0.6),
               0 3px 6px rgba(0,0,0,0.18);
  }}
  .pile-egg.stripes {{
    background-image:linear-gradient(180deg, transparent 0 30%, var(--accent) 30% 40%,
                                     transparent 40% 58%, var(--accent) 58% 68%, transparent 68%);
  }}
  .pile-egg.dots {{
    background-image:radial-gradient(var(--accent) 0 18%, transparent 20%);
    background-size:34% 26%;
  }}
  .pile-egg.zigzag {{
    background-image:
      linear-gradient(135deg, transparent 0 45%, var(--accent) 45% 55%, transparent 55%),
      linear-gradient(225deg, transparent 0 45%, var(--accent) 45% 55%, transparent 55%);
    background-size:30% 30%; background-repeat:repeat-x; background-position:0 50%, 0 50%;
  }}

  @media (prefers-reduced-motion: reduce) {{
    .pile-overlay i {{ animation:none; transform:rotate(var(--rot)); }}
  }}
</style>
<div class="pile-overlay">{''.join(items)}</div>
""", unsafe_allow_html=True)


def celebrate():
    """After a submission: baubles piling up in Christmas week, Easter eggs in
    Easter week, balloons the rest of the year."""
    if IS_CHRISTMAS:
        show_pile("bauble")
    elif IS_EASTER:
        show_pile("egg")
    else:
        st.balloons()


# ─────────────────────────────────────────────────────────────
# Secrets
# ─────────────────────────────────────────────────────────────
def _get_secret_any(*paths):
    try:
        cur = st.secrets
    except Exception:
        return None
    for path in paths:
        c, ok = cur, True
        for k in path:
            if k in c:
                c = c[k]
            else:
                ok = False
                break
        if ok:
            return c
    return None


ADMIN_KEY = str(_get_secret_any(["ADMIN_KEY"], ["general", "ADMIN_KEY"]) or "")


def is_sheets_enabled() -> bool:
    if gspread is None:
        return False
    return bool(
        _get_secret_any(["gcp_service_account"], ["general", "gcp_service_account"])
        and _get_secret_any(["GSHEET_ID"], ["general", "GSHEET_ID"])
    )


if not is_sheets_enabled():
    st.error("Google Sheets is not configured. Add GSHEET_ID and [gcp_service_account] to Secrets.")
    st.stop()


# ─────────────────────────────────────────────────────────────
# Google Sheets connection
# ─────────────────────────────────────────────────────────────
def gs_retry(func, *args, **kwargs):
    for attempt in range(6):
        try:
            return func(*args, **kwargs)
        except APIError as e:
            status = getattr(getattr(e, "response", None), "status_code", None)
            if status in (429, 500, 502, 503):
                time.sleep(min(15, (2 ** attempt) + random.random()))
                continue
            raise


@st.cache_resource
def get_spreadsheet():
    sa       = _get_secret_any(["gcp_service_account"], ["general", "gcp_service_account"])
    sheet_id = _get_secret_any(["GSHEET_ID"], ["general", "GSHEET_ID"])
    if not sa or not sheet_id:
        raise RuntimeError("Missing GSHEET_ID or gcp_service_account in secrets.")
    sa = dict(sa)
    pk = sa.get("private_key", "")
    if isinstance(pk, str):
        pk = pk.replace("\\n", "\n").strip()
        if not pk.endswith("\n"):
            pk += "\n"
        sa["private_key"] = pk
    gc = gspread.service_account_from_dict(sa)
    return gs_retry(gc.open_by_key, sheet_id)


def ensure_worksheet(sh, title: str, rows: int = 2000, cols: int = 50):
    try:
        return sh.worksheet(title)
    except WorksheetNotFound:
        return sh.add_worksheet(title=title, rows=rows, cols=cols)


def make_unique_headers(header: list) -> list:
    counts: dict = {}
    out = []
    for h in header:
        base = str(h).strip() or "Unnamed"
        counts[base] = counts.get(base, 0) + 1
        out.append(base if counts[base] == 1 else f"{base}_{counts[base]}")
    return out


def ws_get_values_and_df(ws):
    values = gs_retry(ws.get_all_values)
    if not values:
        return [], [], pd.DataFrame()
    header_raw    = values[0]
    header_unique = make_unique_headers(header_raw)
    rows          = values[1:]
    return header_raw, header_unique, pd.DataFrame(rows, columns=header_unique)


def ws_ensure_header(ws, desired_header: list) -> list:
    """Make sure every desired column exists. Returns the sheet's actual header
    (existing columns keep their position; missing ones are added on the right)."""
    header = gs_retry(ws.row_values, 1)
    if not header:
        gs_retry(ws.update, "1:1", [desired_header])
        return list(desired_header)
    missing = [c for c in desired_header if c not in header]
    if missing:
        header = header + missing
        gs_retry(ws.update, "1:1", [header])
    return header


def header_col_index(header: list) -> dict:
    """Column name -> 1-based column number (first occurrence wins)."""
    out = {}
    for i, h in enumerate(header):
        h = str(h).strip()
        if h and h not in out:
            out[h] = i + 1
    return out


# ─────────────────────────────────────────────────────────────
# Sheet writing — Master Log + auto weekly summary
# ─────────────────────────────────────────────────────────────
TAB_MASTER = "Master Log"
BASE_COLS  = ["timestamp", "Service date", "Family Code", "Name", "Age", "Birth Year"]
# Existing columns stay first, in the same order; new ones are on the right.
FLAT_COLS  = ["timestamp", "Service date", "Service", "Name", "Age", "Birth Year", "Service day"]


def append_to_master_log(rows_to_write: list, service_keys: list):
    sh             = get_spreadsheet()
    desired_header = BASE_COLS + service_keys
    ws             = ensure_worksheet(sh, TAB_MASTER, rows=20000, cols=len(desired_header) + 5)
    header         = ws_ensure_header(ws, desired_header)
    # Write values in the order of the sheet's real header, so new columns
    # added on the right never shift values into the wrong column.
    rows_as_lists  = [[r.get(c, "") for c in header] for r in rows_to_write]
    gs_retry(ws.append_rows, rows_as_lists)


def build_weekly_summary(service_date_str: str):
    sh       = get_spreadsheet()
    tab_name = weekly_tab_name(service_date_str)

    ws_master = ensure_worksheet(sh, TAB_MASTER, rows=20000, cols=100)
    _, _, df  = ws_get_values_and_df(ws_master)

    if df.empty or "Service date" not in df.columns:
        return

    week_df = df[df["Service date"].str.strip() == service_date_str].copy()
    if week_df.empty:
        return

    services = [s for s in services_for_week(service_date_str) if s["key"] in week_df.columns]

    if "timestamp" in week_df.columns:
        week_df = week_df.sort_values("timestamp")
    week_df = week_df.drop_duplicates(subset=["Name"], keep="last")

    rows_out = []
    for _, row in week_df.iterrows():
        birth_year = parse_birth_year(row.get("Birth Year", ""))
        for svc in services:
            if str(row.get(svc["key"], "")).strip().lower() == "yes":
                if birth_year:
                    age = str(int(svc["date"][:4]) - birth_year)
                else:
                    age = row.get("Age", "")
                rows_out.append([
                    row.get("timestamp", ""),
                    row.get("Service date", ""),
                    svc["key"],
                    row.get("Name", ""),
                    age,
                    str(birth_year) if birth_year else "",
                    short_day(svc["date"]),
                ])

    ws_week = ensure_worksheet(sh, tab_name, rows=2000, cols=10)
    ws_week.clear()
    gs_retry(ws_week.update, "A1", [FLAT_COLS])
    if rows_out:
        gs_retry(ws_week.append_rows, rows_out)


def maybe_build_weekly_summary(service_date_str: str):
    sh       = get_spreadsheet()
    tab_name = weekly_tab_name(service_date_str)

    try:
        ws_existing = sh.worksheet(tab_name)
        values      = gs_retry(ws_existing.get_all_values)
        if values and len(values) > 1:
            return
    except WorksheetNotFound:
        pass

    build_weekly_summary(service_date_str)



# ─────────────────────────────────────────────────────────────
# Data loading — session_state based, fetch once per session
# ─────────────────────────────────────────────────────────────
def _raw_fetch_sb() -> pd.DataFrame:
    sh = get_spreadsheet()
    ws = ensure_worksheet(sh, TAB_SB, rows=4000, cols=20)
    _, _, df = ws_get_values_and_df(ws)
    if df.empty:
        return df
    for col in SB_COLS:
        if col in df.columns:
            df[col] = df[col].astype(str).str.strip()
        else:
            df[col] = ""
    return df


def load_all_data(force: bool = False):
    if not force and st.session_state.get("data_loaded"):
        return True, ""

    try:
        sb = _raw_fetch_sb()
    except Exception as e:
        return False, str(e)

    if sb.empty:
        st.session_state["sb_df"]       = sb
        st.session_state["data_loaded"] = True
        return True, ""

    miss = {"Family Code", "Name & Surname"} - set(sb.columns)
    if miss:
        return False, f"Sheet '{TAB_SB}' missing columns: {', '.join(sorted(miss))}"

    st.session_state["sb_df"]       = sb
    st.session_state["data_loaded"] = True
    return True, ""


# ─────────────────────────────────────────────────────────────
# Pure data helpers
# ─────────────────────────────────────────────────────────────
def _clean_cell(x) -> str:
    s = str(x).strip()
    return "" if (s == "" or s.lower() == "nan") else s


def _is_truthy(v) -> bool:
    return str(v).strip().lower() in ("1", "true", "yes", "y", "t")


def _safe_parse_date_ymd(s: str) -> datetime:
    try:
        return datetime.strptime(str(s).strip(), "%Y-%m-%d")
    except Exception:
        return datetime(1900, 1, 1)


def _current_year_sast() -> int:
    return get_now_sast().year


def parse_birth_year(v):
    """Returns the birth year as an int if the cell holds a sensible year, else None."""
    s = _clean_cell(v)
    m = re.fullmatch(r"(\d{4})(\.0)?", s)
    if not m:
        return None
    y = int(m.group(1))
    if 1990 <= y <= _current_year_sast():
        return y
    return None


def birth_year_options() -> list:
    """Dropdown choices, newest first, with an empty 'not chosen yet' option at the top."""
    return [None] + list(range(_current_year_sast(), MIN_BIRTH_YEAR - 1, -1))


def birth_year_label(y) -> str:
    return "Select year born" if y is None else str(y)


def birth_year_display(birth_year) -> str:
    if not birth_year:
        return ""
    year = _current_year_sast()
    return f"Born {birth_year} (turns {year - birth_year} in {year})"


# ─────────────────────────────────────────────────────────────
# Child list writes — registration + birth years
# ─────────────────────────────────────────────────────────────
def is_duplicate_name(name: str, df: pd.DataFrame) -> bool:
    if df.empty or "Name & Surname" not in df.columns:
        return False
    existing = df["Name & Surname"].str.strip().str.lower().tolist()
    return name.strip().lower() in existing


def get_next_family_code(df: pd.DataFrame) -> int:
    if df.empty or "Family Code" not in df.columns:
        return 1
    codes = pd.to_numeric(df["Family Code"], errors="coerce").dropna()
    return int(codes.max()) + 1 if not codes.empty else 1


def get_family_code_for_sibling(sibling_name: str, df: pd.DataFrame) -> str:
    if df.empty or "Name & Surname" not in df.columns:
        return ""
    rows = df[df["Name & Surname"].str.strip() == sibling_name.strip()]
    if rows.empty:
        return ""
    return _clean_cell(rows.iloc[0].get("Family Code", ""))


def register_children_batch(children: list, family_code: str):
    sh     = get_spreadsheet()
    ws     = ensure_worksheet(sh, TAB_SB, rows=4000, cols=20)
    header = ws_ensure_header(ws, SB_COLS)

    _, _, latest_df = ws_get_values_and_df(ws)
    if latest_df.empty or "Name & Surname" not in latest_df.columns:
        existing_names = set()
    else:
        existing_names = set(latest_df["Name & Surname"].str.strip().str.lower().tolist())

    today     = get_now_sast().strftime("%Y-%m-%d")
    this_year = _current_year_sast()

    rows_to_add, skipped = [], []
    for child in children:
        name_clean = child["name"].strip()
        if not name_clean:
            continue
        if name_clean.lower() in existing_names:
            skipped.append(name_clean)
            continue
        by = int(child["birth_year"])
        row_map = {
            "Family Code":         family_code,
            "Name & Surname":      name_clean,
            "Age":                 str(this_year - by),
            "Birth Year":          str(by),
            "Birth Year Recorded": today,
        }
        rows_to_add.append([row_map.get(h, "") for h in header])
        existing_names.add(name_clean.lower())

    if rows_to_add:
        gs_retry(ws.append_rows, rows_to_add)

    st.session_state["data_loaded"] = False
    return len(rows_to_add), skipped


def save_birth_years(updates: dict):
    """updates: {child name: birth year}. Writes Birth Year, Birth Year Recorded
    and a refreshed Age onto each child's row in the child list."""
    if not updates:
        return
    sh     = get_spreadsheet()
    ws     = ensure_worksheet(sh, TAB_SB, rows=4000, cols=20)
    header = ws_ensure_header(ws, SB_COLS)
    col    = header_col_index(header)
    values = gs_retry(ws.get_all_values)

    wanted    = {str(n).strip().lower(): int(y) for n, y in updates.items()}
    today     = get_now_sast().strftime("%Y-%m-%d")
    this_year = _current_year_sast()
    name_i    = col["Name & Surname"] - 1

    data = []
    for r, row in enumerate(values[1:], start=2):
        name = row[name_i].strip().lower() if len(row) > name_i else ""
        if name in wanted:
            by = wanted[name]
            for col_name, val in (
                ("Birth Year", str(by)),
                ("Birth Year Recorded", today),
                ("Age", str(this_year - by)),
            ):
                data.append({"range": rowcol_to_a1(r, col[col_name]), "values": [[val]]})

    if data:
        gs_retry(ws.batch_update, data)
    st.session_state["data_loaded"] = False


# ═════════════════════════════════════════════════════════════
# LOAD DATA
# ═════════════════════════════════════════════════════════════
with st.spinner("Loading..."):
    ok, err = load_all_data()

if not ok:
    st.error(f"Could not load data from Google Sheets: {err}")
    st.stop()

sb_df = st.session_state["sb_df"]


# ═════════════════════════════════════════════════════════════
# SECTION 1 — AVAILABILITY FORM
# ═════════════════════════════════════════════════════════════
is_open, service_date_key, opening_dt, deadline_dt, now_sast = get_window()
remaining_seconds = (deadline_dt - now_sast).total_seconds() if is_open else 0

if is_open:
    week_services = services_for_week(service_date_key)
    service_keys  = [s["key"] for s in week_services]
    is_special    = has_special_services(service_date_key)

    if is_special:
        services_html = "<br>".join(
            f"&bull; <strong>{s['label']}</strong> ({short_day(s['date'])})" for s in week_services
        )
        what_line = (
            f"Submitting availability for the week of <strong>{weekly_tab_name(service_date_key)}</strong> "
            f"&mdash; one submission covers all of these:<br>{services_html}<br>"
        )
    else:
        what_line = (
            f"Submitting availability for <strong>{weekly_tab_name(service_date_key)}</strong> "
            f"(Sunday service)<br>"
        )

    st.markdown(f"""
<div class="info-banner">
  {what_line}
  Form open from <strong>{opening_dt.strftime('%A %d %b, %H:%M')}</strong>
  until <strong>{deadline_dt.strftime('%A %d %b, %H:%M')}</strong> SAST<br>
  Time remaining: <strong>{format_time_remaining(remaining_seconds)}</strong>
  &nbsp;&mdash;&nbsp; You can submit more than once.
</div>
""", unsafe_allow_html=True)

    if st.button("Refresh timer"):
        st.rerun()

    child_names = sorted({
        n for n in sb_df["Name & Surname"].tolist()
        if n and str(n).strip().lower() not in ("", "nan")
    }) if not sb_df.empty and "Name & Surname" in sb_df.columns else []

    def get_family_code_for_child(name: str) -> str:
        rows = sb_df[sb_df["Name & Surname"] == name]
        return _clean_cell(rows.iloc[0].get("Family Code", "")) if not rows.empty else ""

    def get_kids_info(family_code: str) -> list:
        rows = sb_df[sb_df["Family Code"] == family_code].copy()
        out  = []
        for idx, row in rows.reset_index(drop=True).iterrows():
            kid_name = _clean_cell(row.get("Name & Surname", ""))
            if kid_name:
                out.append({
                    "slot":       idx + 1,
                    "name":       kid_name,
                    "age":        _clean_cell(row.get("Age", "")),
                    "birth_year": parse_birth_year(row.get("Birth Year", "")),
                })
        return out

    if not child_names:
        st.info("No children are registered yet. Use the registration form below to add your family.")
    else:
        st.markdown("""
<div class="ukids-card">
  <span class="section-pill">Step 1</span>
  <h3>Submit your child's availability</h3>
</div>
""", unsafe_allow_html=True)

        selected_child = st.selectbox(
            "Search for one child from your family",
            options=[""] + child_names,
            index=0,
            key="main_child_select",
        )

        if not selected_child:
            st.caption("Select one child to load your whole family's form.")

        else:
            family_code = get_family_code_for_child(selected_child)
            if not family_code:
                st.error("Could not find a family code for that child.")

            else:
                kids_info = get_kids_info(family_code)
                if not kids_info:
                    st.warning("No children found for this family in the sheet.")

                else:
                    st.markdown(f"""
<div class="ukids-card ukids-card-purple">
  <span class="section-pill">Step 2</span>
  <h3>Select services — {weekly_tab_name(service_date_key)}</h3>
</div>
""", unsafe_allow_html=True)

                    if any(not k["birth_year"] for k in kids_info):
                        st.info(
                            "We're now recording the year each child was born. "
                            "Please choose it below for any child that asks — "
                            "you only need to do this once."
                        )

                    kids_selected_map: dict = {}
                    new_birth_years: dict   = {}   # name -> year chosen in this form (or None)

                    for k in kids_info:
                        slot   = k["slot"]
                        k_name = k["name"]

                        if k["birth_year"]:
                            age_html = f'<div class="kid-age">{birth_year_display(k["birth_year"])}</div>'
                        else:
                            age_html = '<div class="kid-age-missing">Year born needed (only asked once)</div>'

                        st.markdown(f"""
<div class="kid-block">
  <div class="kid-name">{k_name}</div>
  {age_html}
</div>
""", unsafe_allow_html=True)

                        if not k["birth_year"]:
                            new_birth_years[k_name] = st.selectbox(
                                f"Year {k_name} was born",
                                options=birth_year_options(),
                                format_func=birth_year_label,
                                index=0,
                                key=f"by_{family_code}_{slot}",
                            )

                        st.caption("Which services can this child attend?")

                        selected_keys = []
                        for svc in week_services:
                            if is_special:
                                display_label = f"{svc['label']} — {short_day(svc['date'])}"
                            else:
                                display_label = f"{svc['label']} — {weekly_tab_name(svc['date'])}"
                            if st.checkbox(display_label, key=f"svc_{slot}_{service_date_key}_{svc['key']}"):
                                selected_keys.append(svc["key"])
                        kids_selected_map[slot] = set(selected_keys)
                        st.divider()

                    st.markdown("**Review**")
                    for k in kids_info:
                        count = len(kids_selected_map.get(k["slot"], set()))
                        st.write(f"**{k['name']}** — {count} service{'s' if count != 1 else ''} selected")

                    missing_years = [n for n, y in new_birth_years.items() if y is None]
                    if missing_years:
                        st.warning(
                            "Please choose the year born for: **"
                            + ", ".join(missing_years)
                            + "** before submitting."
                        )

                    st.markdown('<div class="sticky-submit">', unsafe_allow_html=True)
                    submitted = st.button("Submit availability", disabled=bool(missing_years))
                    st.markdown("</div>", unsafe_allow_html=True)

                    if submitted and not missing_years:
                        is_still_open, _, _, _, _ = get_window()
                        if not is_still_open:
                            st.error("The form has just closed. Submissions are no longer accepted.")
                        else:
                            now_sast_ts   = get_now_sast()
                            now_iso       = now_sast_ts.strftime("%Y-%m-%dT%H:%M:%S") + "+02:00"
                            service_year  = int(service_date_key[:4])
                            rows_to_write = []

                            for k in kids_info:
                                slot = k["slot"]
                                by   = k["birth_year"] or new_birth_years.get(k["name"])
                                row_map = {
                                    "timestamp":    now_iso,
                                    "Service date": service_date_key,
                                    "Family Code":  family_code,
                                    "Name":         k["name"],
                                    "Age":          str(service_year - int(by)) if by else k["age"],
                                    "Birth Year":   str(by) if by else "",
                                }
                                for key in service_keys:
                                    row_map[key] = "Yes" if key in kids_selected_map.get(slot, set()) else "No"
                                rows_to_write.append(row_map)

                            try:
                                with st.spinner("Saving..."):
                                    save_birth_years({n: y for n, y in new_birth_years.items() if y})
                                    append_to_master_log(rows_to_write, service_keys)
                                n = len(rows_to_write)
                                st.success(
                                    f"Submitted. Availability saved for "
                                    f"{n} child{'ren' if n != 1 else ''}."
                                )
                                celebrate()
                            except Exception as e:
                                st.error(f"Failed to save: {e}")

else:
    last_closed_date, next_open, next_deadline = get_closed_info(now_sast, opening_dt, deadline_dt)
    next_sunday = next_deadline

    try:
        maybe_build_weekly_summary(last_closed_date)
    except Exception:
        pass

    st.markdown(f"""
<div class="closed-banner">
  <strong>The availability form is currently closed.</strong><br><br>
  The next window opens <strong>{next_open.strftime('%A %d %b at %H:%M')}</strong> SAST<br>
  and closes <strong>{next_deadline.strftime('%A %d %b at %H:%M')}</strong> SAST<br>
  for the <strong>{next_sunday.strftime('%d %b %Y')}</strong> Sunday service.
</div>
""", unsafe_allow_html=True)




# ═════════════════════════════════════════════════════════════
# SECTION 2 — FAMILY REGISTRATION
# ═════════════════════════════════════════════════════════════
st.markdown("---")
st.markdown("""
<div class="ukids-card ukids-card-orange">
  <span class="section-pill">New to uKids serving?</span>
  <h3>Register your family</h3>
</div>
""", unsafe_allow_html=True)

with st.expander("Open registration form", expanded=False):
    st.caption(
        "Use this section if any of your children are not yet on the list. "
        "You can register your whole family at once. "
        "Children already on the list will be skipped automatically."
    )

    num_children = st.number_input(
        "How many children are you registering?",
        min_value=1, max_value=MAX_KIDS, value=1, step=1,
        key="reg_num_children",
    )

    reg_children = []
    for i in range(int(num_children)):
        ordinal = ["First", "Second", "Third", "Fourth", "Fifth"][i]
        st.markdown(
            f'<div class="child-block"><div class="child-block-label">{ordinal} child</div>',
            unsafe_allow_html=True,
        )
        c_name = st.text_input(
            "Full name (Name & Surname)",
            placeholder="e.g. Levi Van der Vyver",
            key=f"reg_child_name_{i}",
        )
        c_birth = st.selectbox(
            "Year born",
            options=birth_year_options(),
            format_func=birth_year_label,
            index=0,
            key=f"reg_child_birth_{i}",
        )
        if c_name.strip() and c_birth:
            st.caption(f"Will be stored as: **{birth_year_display(c_birth)}**")
        st.markdown("</div>", unsafe_allow_html=True)
        reg_children.append({"name": c_name.strip(), "birth_year": c_birth})

    st.markdown("---")
    st.markdown("**Is any sibling from your family already on the list?**")
    st.caption(
        "If a sibling is already registered, select their name so the new children "
        "are linked to the same family. Otherwise a new family code will be created."
    )

    link_choice = st.radio(
        "Family link",
        options=["Yes — pick an existing sibling", "No — this is a brand-new family"],
        key="reg_link_choice",
        label_visibility="collapsed",
    )

    resolved_fam_code = None
    chosen_sibling    = None

    if link_choice == "Yes — pick an existing sibling":
        reg_child_list = sorted({
            n for n in sb_df["Name & Surname"].tolist()
            if n and str(n).strip().lower() not in ("", "nan")
        }) if not sb_df.empty and "Name & Surname" in sb_df.columns else []
        chosen_sibling = st.selectbox(
            "Select an existing sibling",
            options=[""] + reg_child_list,
            key="reg_sibling",
        )
        if chosen_sibling:
            resolved_fam_code = get_family_code_for_sibling(chosen_sibling, sb_df)
            if resolved_fam_code:
                st.success(f"New children will be added to Family Code **{resolved_fam_code}**.")
            else:
                st.error("Could not find a family code for that sibling. Try the 'new family' option.")
    else:
        resolved_fam_code = str(get_next_family_code(sb_df))
        st.info(f"A new Family Code **{resolved_fam_code}** will be assigned to your family.")

    all_names_filled = all(c["name"] for c in reg_children)
    all_years_filled = all(c["birth_year"] for c in reg_children)
    sibling_ok = (
        link_choice != "Yes — pick an existing sibling"
        or (chosen_sibling and resolved_fam_code)
    )
    reg_ready = all_names_filled and all_years_filled and sibling_ok and bool(resolved_fam_code)

    if all_names_filled and not all_years_filled:
        st.caption("Choose the year born for every child to continue.")

    if st.button("Register family", disabled=not reg_ready, key="btn_register"):
        valid_children = [c for c in reg_children if c["name"] and c["birth_year"]]
        all_dupes = [c["name"] for c in valid_children if is_duplicate_name(c["name"], sb_df)]
        non_dupes = [c for c in valid_children if not is_duplicate_name(c["name"], sb_df)]

        if all_dupes and not non_dupes:
            st.error(
                f"All the names you entered are already on the list: "
                f"**{', '.join(all_dupes)}**. "
                "If you believe this is a different child with the same name, "
                "please contact **Ps Some** to resolve this manually."
            )
        else:
            try:
                with st.spinner("Registering..."):
                    written, skipped = register_children_batch(valid_children, resolved_fam_code)
                    load_all_data(force=True)
                    sb_df = st.session_state["sb_df"]

                if written > 0:
                    names_written = [
                        c["name"] for c in valid_children
                        if c["name"].lower() not in [s.lower() for s in skipped]
                    ]
                    st.success(
                        f"Registered {written} child{'ren' if written != 1 else ''}: "
                        f"**{', '.join(names_written)}** (Family Code {resolved_fam_code}). "
                        "They now appear in the availability form above."
                    )
                    celebrate()

                if skipped:
                    st.warning(
                        f"Already on the list (skipped): **{', '.join(skipped)}**. "
                        "If you think this is a different child with the same name, "
                        "please contact **Ps Some**."
                    )
            except Exception as e:
                st.error(f"Registration failed: {e}")

# ═════════════════════════════════════════════════════════════
# ADMIN — absolute bottom of the page, outside all other sections
# ═════════════════════════════════════════════════════════════
summary_date_key = (
    service_date_key if is_open
    else get_closed_info(now_sast, opening_dt, deadline_dt)[0]
)

st.markdown("---")
st.caption(
    "Generate the weekly summary sheet from all responses received so far. "
    "The sheet is also built automatically when the form closes."
)
if st.button("Generate summary now", key="btn_generate_admin"):
    try:
        with st.spinner(f"Building '{weekly_tab_name(summary_date_key)}' from Master Log..."):
            build_weekly_summary(summary_date_key)
        st.success(
            f"Done — **'{weekly_tab_name(summary_date_key)}'** has been updated "
            "with the latest responses. You can run this again at any time."
        )
    except Exception as e:
        st.error(f"Could not generate summary: {e}")
