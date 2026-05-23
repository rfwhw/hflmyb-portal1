from __future__ import annotations

import json
import sqlite3
import html
import re
from dataclasses import dataclass
from datetime import date, datetime, time, timedelta
from pathlib import Path
from typing import Iterable, Optional

import pandas as pd
import plotly.express as px
import streamlit as st

APP_DIR = Path(__file__).resolve().parent
DB_PATH = APP_DIR / "scheduler.db"
DEFAULT_WORKBOOK = APP_DIR / "data" / "2026_schedule_final.xlsx"

st.set_page_config(page_title="Baseball Scheduler + Chowhut", layout="wide")

LEAGUE_YELLOW = "#FFD200"
LEAGUE_BLACK = "#111111"

def apply_league_theme() -> None:
    st.markdown(
        f"""
        <style>
        :root {{
            --league-yellow: {LEAGUE_YELLOW};
            --league-black: {LEAGUE_BLACK};
            --app-bg: #0b0d10;
            --panel-bg: #151922;
            --panel-bg-2: #1d2330;
            --input-bg: #242b38;
            --text-main: #f5f7fb;
            --text-muted: #c7ccd8;
            --border: #3a4150;
            --danger: #ff5a57;
        }}

        /* Overall dark theme */
        .stApp {{
            background: linear-gradient(180deg, #0b0d10 0%, #121620 300px, #0b0d10 100%) !important;
            color: var(--text-main) !important;
        }}
        .block-container {{
            padding-top: 2rem;
        }}

        /* Sidebar */
        section[data-testid="stSidebar"] {{
            background: #07080a !important;
            border-right: 1px solid #222836;
        }}
        section[data-testid="stSidebar"] * {{
            color: var(--text-main) !important;
        }}
        /* Sidebar menu: simple list with a radio circle, not button-style navigation. */
        section[data-testid="stSidebar"] [role="radiogroup"] {{
            gap: 0 !important;
        }}
        section[data-testid="stSidebar"] [role="radiogroup"] label {{
            background: transparent !important;
            border: 0 !important;
            box-shadow: none !important;
            border-radius: 0 !important;
            padding: 4px 2px !important;
            margin: 2px 0 !important;
            min-height: 28px !important;
            font-weight: 500 !important;
        }}
        section[data-testid="stSidebar"] [role="radiogroup"] label:hover {{
            background: transparent !important;
            border: 0 !important;
            box-shadow: none !important;
        }}
        section[data-testid="stSidebar"] [role="radiogroup"] label:has(input:checked) {{
            background: transparent !important;
            border: 0 !important;
            box-shadow: none !important;
        }}
        section[data-testid="stSidebar"] [role="radiogroup"] label p {{
            font-size: .96rem !important;
            line-height: 1.25 !important;
            font-weight: 650 !important;
        }}
        section[data-testid="stSidebar"] [role="radiogroup"] label:has(input:checked) p {{
            color: var(--text-main) !important;
        }}
        /* Keep only the selected radio circle yellow. */
        section[data-testid="stSidebar"] [data-baseweb="radio"] div:first-child,
        section[data-testid="stSidebar"] [role="radio"] {{
            border-color: #7a8190 !important;
        }}
        section[data-testid="stSidebar"] label:has(input:checked) [data-baseweb="radio"] div:first-child,
        section[data-testid="stSidebar"] label:has(input:checked) [role="radio"] {{
            border-color: var(--league-yellow) !important;
            background: var(--league-yellow) !important;
        }}

        /* Text */
        .stApp, .stApp p, .stApp div, .stApp span, .stApp label,
        .stApp h1, .stApp h2, .stApp h3, .stApp h4, .stApp h5, .stApp h6,
        .stMarkdown, .stMarkdown p, .stCaptionContainer,
        div[data-testid="stWidgetLabel"], div[data-testid="stWidgetLabel"] *,
        div[data-testid="stMarkdownContainer"], div[data-testid="stMarkdownContainer"] * {{
            color: var(--text-main) !important;
        }}
        .stCaptionContainer, .compact-note, small {{
            color: var(--text-muted) !important;
        }}

        /* Expanders / cards / panels */
        div[data-testid="stExpander"] {{
            background: var(--panel-bg) !important;
            border: 1px solid var(--border) !important;
            border-radius: 14px !important;
            overflow: hidden;
        }}
        div[data-testid="stExpander"] details,
        div[data-testid="stExpander"] summary {{
            background: var(--panel-bg) !important;
            color: var(--text-main) !important;
        }}
        div[data-testid="stExpander"] summary p,
        div[data-testid="stExpander"] summary span,
        div[data-testid="stExpander"] * {{
            color: var(--text-main) !important;
        }}
        .section-card {{
            border: 1px solid rgba(255,210,0,.35);
            border-radius: 16px;
            padding: 14px 16px;
            background: var(--panel-bg) !important;
            margin-bottom: 12px;
        }}
        .quick-instructions {{
            border: 1px solid var(--border);
            background: var(--panel-bg);
            border-radius: 14px;
            padding: 14px 18px;
            margin: 0 0 18px 0;
            line-height: 1.7;
        }}
        .quick-instructions div {{
            color: var(--text-main) !important;
            margin: 2px 0;
        }}
        .quick-instructions strong {{
            color: var(--league-yellow) !important;
            margin-right: 6px;
        }}
        div[data-testid="stMetric"] {{
            background: var(--panel-bg) !important;
            border-left: 7px solid var(--league-yellow);
            border-radius: 14px;
            padding: 14px;
            box-shadow: 0 2px 14px rgba(0,0,0,.28);
        }}
        div[data-testid="stMetric"] * {{
            color: var(--text-main) !important;
        }}

        /* Form controls: inputs, selects, multiselects, date/time pickers */
        div[data-baseweb="input"],
        div[data-baseweb="select"],
        div[data-baseweb="textarea"],
        div[data-baseweb="base-input"],
        div[data-baseweb="popover"],
        div[data-baseweb="menu"],
        div[data-baseweb="calendar"],
        div[data-baseweb="timepicker"],
        .stDateInput > div,
        .stTimeInput > div,
        .stNumberInput > div {{
            background: var(--input-bg) !important;
            color: var(--text-main) !important;
            border-color: var(--border) !important;
        }}
        input, textarea, select,
        div[data-baseweb="input"] input,
        div[data-baseweb="select"] input,
        div[data-baseweb="textarea"] textarea {{
            background: var(--input-bg) !important;
            color: var(--text-main) !important;
            caret-color: var(--league-yellow) !important;
        }}
        input::placeholder, textarea::placeholder {{
            color: #9aa3b5 !important;
            opacity: 1 !important;
        }}
        div[data-baseweb="select"] span,
        div[data-baseweb="select"] div,
        div[data-baseweb="input"] span,
        div[data-baseweb="input"] div,
        div[data-baseweb="textarea"] span,
        div[data-baseweb="textarea"] div {{
            color: var(--text-main) !important;
        }}
        div[data-baseweb="tag"] {{
            background: var(--league-yellow) !important;
            border: 1px solid #d8b300 !important;
        }}
        div[data-baseweb="tag"] span,
        div[data-baseweb="tag"] svg {{
            color: var(--league-black) !important;
            fill: var(--league-black) !important;
        }}
        div[data-baseweb="tag"] {{
            max-width: none !important;
            min-width: fit-content !important;
            padding-left: 12px !important;
            padding-right: 10px !important;
            overflow: visible !important;
        }}
        div[data-baseweb="tag"] span {{
            overflow: visible !important;
            text-overflow: clip !important;
            white-space: nowrap !important;
        }}
        [data-baseweb="menu"] li,
        [role="option"],
        [role="listbox"] * {{
            background: var(--panel-bg-2) !important;
            color: var(--text-main) !important;
        }}
        [data-baseweb="menu"] li:hover,
        [role="option"]:hover {{
            background: #2d3546 !important;
            color: var(--league-yellow) !important;
        }}

        /* Toggles / checkboxes / radios */
        label[data-baseweb="checkbox"] span,
        label[data-baseweb="radio"] span {{
            color: var(--text-main) !important;
        }}
        [data-testid="stCheckbox"], [data-testid="stRadio"] {{
            color: var(--text-main) !important;
        }}
        /* Make filter toggles easier to see/click. */
        [data-testid="stToggle"] label {{
            min-height: 34px !important;
            display: flex !important;
            align-items: center !important;
            gap: 10px !important;
        }}
        [data-testid="stToggle"] [role="switch"] {{
            transform: scale(1.18) !important;
            transform-origin: left center !important;
            margin-right: 6px !important;
        }}
        [data-testid="stToggle"] p {{
            font-size: 1.02rem !important;
            font-weight: 800 !important;
        }}

        /* Buttons */
        .stButton > button[kind="primary"], .stDownloadButton > button {{
            background: var(--league-yellow) !important;
            color: var(--league-black) !important;
            border: 1px solid var(--league-yellow) !important;
            font-weight: 800 !important;
            border-radius: 12px !important;
        }}
        .stButton > button[kind="primary"] *, .stDownloadButton > button * {{
            color: var(--league-black) !important;
        }}
        .stButton > button:not([kind="primary"]) {{
            background: #1a1f2a !important;
            color: var(--text-main) !important;
            border: 1px solid var(--border) !important;
            font-weight: 700 !important;
            border-radius: 12px !important;
        }}
        .stButton > button:not([kind="primary"]) * {{
            color: var(--text-main) !important;
        }}
        .stButton > button:hover, .stDownloadButton > button:hover {{
            border-color: var(--league-yellow) !important;
            filter: brightness(1.08);
        }}

        /* Tabs */
        div[data-testid="stTabs"] {{
            margin-top: 0.75rem;
        }}
        div[data-testid="stTabs"] [role="tablist"] {{
            gap: 10px !important;
            border-bottom: 1px solid rgba(255,210,0,.25) !important;
            padding: 8px 8px 10px 8px !important;
            background: rgba(21,25,34,.72) !important;
            border-radius: 16px 16px 0 0 !important;
            overflow-x: auto !important;
        }}
        button[data-baseweb="tab"] {{
            color: var(--text-main) !important;
            background: #1a1f2a !important;
            border: 1px solid var(--border) !important;
            border-radius: 999px !important;
            padding: 13px 22px !important;
            min-height: 54px !important;
            font-weight: 900 !important;
            box-shadow: 0 2px 12px rgba(0,0,0,.18) !important;
        }}
        button[data-baseweb="tab"] p {{
            color: var(--text-main) !important;
            font-weight: 900 !important;
            font-size: 1.08rem !important;
            white-space: nowrap !important;
        }}
        button[data-baseweb="tab"]:hover {{
            border-color: var(--league-yellow) !important;
            transform: translateY(-1px);
        }}
        button[data-baseweb="tab"][aria-selected="true"] {{
            color: var(--league-black) !important;
            background: var(--league-yellow) !important;
            border-color: var(--league-yellow) !important;
            box-shadow: 0 0 0 3px rgba(255,210,0,.18), 0 4px 16px rgba(0,0,0,.28) !important;
        }}
        button[data-baseweb="tab"][aria-selected="true"] p,
        button[data-baseweb="tab"][aria-selected="true"] span {{
            color: var(--league-black) !important;
        }}
        div[data-testid="stTabs"] [data-baseweb="tab-panel"] {{
            background: rgba(15,18,26,.55) !important;
            border: 1px solid rgba(255,210,0,.16) !important;
            border-top: 0 !important;
            border-radius: 0 0 16px 16px !important;
            padding: 18px 4px 8px 4px !important;
        }}
        .portal-section-header {{
            display: flex;
            align-items: center;
            justify-content: space-between;
            gap: 12px;
            border: 1px solid rgba(255,210,0,.32);
            background: linear-gradient(90deg, rgba(255,210,0,.12), rgba(21,25,34,.75));
            border-radius: 16px;
            padding: 14px 16px;
            margin: 14px 0 8px 0;
        }}
        .portal-section-title {{
            font-size: 1.05rem;
            font-weight: 900;
            letter-spacing: .02em;
            color: var(--text-main) !important;
        }}
        .portal-section-help {{
            color: var(--text-muted) !important;
            font-size: .92rem;
        }}
        .trader-hero {{
            border: 1px solid rgba(255,210,0,.28);
            background: linear-gradient(135deg, rgba(255,210,0,.14), rgba(15,18,26,.92));
            border-radius: 18px;
            padding: 18px 20px;
            margin: 8px 0 14px 0;
            box-shadow: 0 10px 28px rgba(0,0,0,.22);
        }}
        .trader-hero-title {{
            color: var(--text-main) !important;
            font-size: 1.18rem;
            font-weight: 900;
            margin-bottom: 6px;
        }}
        .trader-hero-text {{
            color: var(--text-muted) !important;
            font-size: .98rem;
            line-height: 1.45;
        }}
        .trader-step-grid {{
            display: grid;
            grid-template-columns: repeat(4, minmax(0, 1fr));
            gap: 10px;
            margin: 8px 0 16px 0;
        }}
        .trader-step {{
            border: 1px solid rgba(255,210,0,.18);
            background: rgba(21,25,34,.75);
            border-radius: 14px;
            padding: 12px 14px;
            min-height: 86px;
        }}
        .trader-step b {{
            color: var(--league-yellow) !important;
            display: block;
            margin-bottom: 6px;
            font-size: .95rem;
        }}
        .trader-step span {{
            color: var(--text-muted) !important;
            display: block;
            font-size: .9rem;
            line-height: 1.32;
        }}
        .trader-howto {{
            border: 1px solid rgba(255,210,0,.28);
            background: rgba(15,18,26,.78);
            border-radius: 18px;
            padding: 18px 20px;
            margin: 10px 0 16px 0;
        }}
        .trader-howto-title {{
            color: var(--league-yellow) !important;
            font-size: 1.25rem;
            font-weight: 950;
            margin-bottom: 10px;
        }}
        .trader-howto ol {{
            margin: 0;
            padding-left: 1.25rem;
        }}
        .trader-howto li {{
            color: var(--text-main) !important;
            margin: 6px 0;
            font-size: 1.02rem;
            line-height: 1.42;
        }}
        .trader-howto small {{
            color: var(--text-muted) !important;
        }}
        .chow-calendar-grid {{
            display: grid;
            grid-template-columns: repeat(7, minmax(0, 1fr));
            gap: 8px;
            margin-top: 10px;
        }}
        .chow-calendar-day {{
            min-height: 116px;
            border: 1px solid rgba(255,255,255,.10);
            background: rgba(21,25,34,.76);
            border-radius: 12px;
            padding: 8px;
        }}
        .chow-calendar-day.dim {{ opacity: .45; }}
        .chow-calendar-date {{
            color: var(--text-muted) !important;
            font-size: .85rem;
            font-weight: 800;
            margin-bottom: 6px;
        }}
        .chow-calendar-chip {{
            display: block;
            border-left: 4px solid var(--league-yellow);
            background: rgba(255,210,0,.10);
            color: var(--text-main) !important;
            border-radius: 8px;
            padding: 6px 7px;
            margin-bottom: 6px;
            font-size: .82rem;
            line-height: 1.24;
        }}
        @media (max-width: 900px) {{
            .trader-step-grid {{ grid-template-columns: repeat(2, minmax(0, 1fr)); }}
        }}
        @media (max-width: 560px) {{
            .trader-step-grid {{ grid-template-columns: 1fr; }}
        }}

        /* Dataframes and tables */
        [data-testid="stDataFrame"],
        [data-testid="stTable"],
        [data-testid="stDataEditor"],
        [data-testid="stDataFrame"] *,
        [data-testid="stTable"] *,
        [data-testid="stDataEditor"] * {{
            color: var(--text-main) !important;
        }}
        [data-testid="stDataFrame"],
        [data-testid="stDataEditor"],
        [data-testid="stTable"] {{
            background: #0f131b !important;
            border-radius: 12px !important;
        }}
        [data-testid="stDataFrame"] div,
        [data-testid="stDataEditor"] div,
        [data-testid="stTable"] div {{
            background-color: transparent !important;
        }}
        /* Streamlit's editable tables use a canvas grid. The config.toml theme drives the canvas,
           while these rules keep the surrounding controls from flashing light. */
        div[data-testid="stDataFrame"] section,
        div[data-testid="stDataEditor"] section,
        div[data-testid="stDataFrame"] canvas,
        div[data-testid="stDataEditor"] canvas {{
            background: #0f131b !important;
        }}
        div[data-testid="stDataFrame"] input,
        div[data-testid="stDataEditor"] input {{
            background: #1d2330 !important;
            color: var(--text-main) !important;
        }}
        /* Keep Streamlit table action icons visible, but keep them above the table
           instead of overlapping the header cells. */
        div[data-testid="stDataFrame"],
        div[data-testid="stDataEditor"] {{
            position: relative !important;
            margin-top: 42px !important;
            overflow: visible !important;
        }}
        div[data-testid="stDataFrame"] [data-testid="stElementToolbar"],
        div[data-testid="stDataEditor"] [data-testid="stElementToolbar"] {{
            opacity: 1 !important;
            visibility: visible !important;
            pointer-events: auto !important;
            position: absolute !important;
            top: -38px !important;
            right: 0 !important;
            z-index: 9999 !important;
            gap: 4px !important;
            display: flex !important;
            transform: none !important;
        }}
        div[data-testid="stDataFrame"] [data-testid="stElementToolbar"] *,
        div[data-testid="stDataEditor"] [data-testid="stElementToolbar"] *,
        div[data-testid="stDataFrame"] div:has(> [data-testid="stElementToolbar"]),
        div[data-testid="stDataEditor"] div:has(> [data-testid="stElementToolbar"]) {{
            opacity: 1 !important;
            visibility: visible !important;
            pointer-events: auto !important;
        }}
        [data-testid="stElementToolbar"] button,
        [data-testid="stToolbar"] button {{
            background: #1a1f2a !important;
            color: var(--text-main) !important;
            border: 1px solid var(--border) !important;
            border-radius: 8px !important;
            box-shadow: 0 2px 8px rgba(0,0,0,.35) !important;
        }}
        [data-testid="stElementToolbar"] button svg,
        [data-testid="stToolbar"] button svg {{
            color: var(--text-main) !important;
            fill: none !important;
            stroke: var(--text-main) !important;
        }}
        .table-tool-panel {{
            display: flex;
            gap: 10px;
            flex-wrap: wrap;
            align-items: center;
            padding: 10px 12px;
            margin: 8px 0 10px 0;
            border: 1px solid var(--border);
            border-radius: 14px;
            background: #111722;
        }}
        .tool-pill {{
            display: inline-flex;
            align-items: center;
            gap: 6px;
            padding: 6px 10px;
            border-radius: 999px;
            background: #1d2330;
            border: 1px solid var(--border);
            color: var(--text-main) !important;
            font-weight: 700;
        }}
        .tool-pill-accent {{
            background: rgba(255, 210, 0, .12);
            border-color: rgba(255, 210, 0, .55);
            color: var(--league-yellow) !important;
        }}

        /* Alerts */
        .stAlert {{
            background: #20283a !important;
            border: 1px solid var(--border) !important;
            color: var(--text-main) !important;
        }}
        .stAlert * {{
            color: var(--text-main) !important;
        }}

        /* Scrollbars */
        ::-webkit-scrollbar {{ width: 10px; height: 10px; }}
        ::-webkit-scrollbar-track {{ background: #0b0d10; }}
        ::-webkit-scrollbar-thumb {{ background: #3a4150; border-radius: 99px; }}
        ::-webkit-scrollbar-thumb:hover {{ background: #596174; }}
        </style>
        """,
        unsafe_allow_html=True,
    )

DIVISIONS = ["Majors", "Minors", "Intermediate", "T-Ball"]
DEFAULT_FIELDS = ["Field 1", "Field 2", "Field A", "Field B", "Field C", "Field D", "Moffit Field"]
DEFAULT_DIVISION_RULES = {
    "Majors": {
        "target_games": 12,
        "allowed_fields": "Field 1,Field 2",
        "watch_field": "Field 1",
        "allowed_days": "Monday,Wednesday,Saturday",
        "allowed_times": "6:00 PM,9:30 AM,12:00 PM",
        "min_rest_hours": 20,
        "home_away_tolerance": 1,
        "required_chowhut_shifts_per_family": 1,
        "required_chowhut_shifts_per_team": 3,
    },
    "Minors": {
        "target_games": 16,
        "allowed_fields": "Field A,Field B",
        "watch_field": "Field B",
        "allowed_days": "Tuesday,Thursday,Saturday",
        "allowed_times": "6:00 PM,9:30 AM,12:00 PM",
        "min_rest_hours": 20,
        "home_away_tolerance": 1,
        "required_chowhut_shifts_per_family": 1,
        "required_chowhut_shifts_per_team": 4,
    },
    "Intermediate": {
        "target_games": 14,
        "allowed_fields": "Field A,Field B,Field C",
        "watch_field": "Field B",
        "allowed_days": "Monday,Wednesday,Saturday",
        "allowed_times": "6:00 PM,9:30 AM,12:30 PM",
        "min_rest_hours": 20,
        "home_away_tolerance": 1,
        "required_chowhut_shifts_per_family": 1,
        "required_chowhut_shifts_per_team": 2,
    },
    "T-Ball": {
        "target_games": 15,
        "allowed_fields": "Field D,Field 2,Field C",
        "watch_field": "Field D",
        "allowed_days": "Tuesday,Thursday,Saturday",
        "allowed_times": "6:00 PM,9:00 AM,10:30 AM,12:00 PM,1:30 PM",
        "min_rest_hours": 20,
        "home_away_tolerance": 1,
        "required_chowhut_shifts_per_family": 1,
        "required_chowhut_shifts_per_team": 2,
    },
}


SETTING_GROUPS = {
    "Schedule": [
        ("friday_blocked", "Block Friday games", "Keeps regular season games off Fridays unless an admin overrides the rule.", "1"),
        ("sunday_blocked", "Block Sunday games", "Keeps Sundays closed for normal scheduling.", "1"),
        ("allow_holiday_games", "Allow holiday games", "Allows games on dates marked as holidays or league-wide closures.", "0"),
        ("allow_games_during_school_events", "Allow games during school events", "Allows games even when a matching grade, age, or division event is marked as blocking games.", "0"),
        ("allow_doubleheaders", "Allow doubleheaders", "Allows the same team to play twice in one day when the schedule generator or admin marks it as intentional.", "0"),
        ("allow_back_to_back_games", "Allow back-to-back day games", "Allows teams to play on consecutive days. Turn off to protect rest days.", "1"),
        ("require_min_rest_between_games", "Require minimum rest between games", "Uses each division's minimum rest hours when checking or generating schedules.", "1"),
        ("limit_games_per_team_per_week", "Limit games per team per week", "Flags or avoids schedules where a team has too many games in a rolling week.", "1"),
        ("balance_home_away", "Balance home/away games", "Keeps each team's home and away game counts close to even.", "1"),
        ("balance_field_usage_by_team", "Balance field usage by team", "Prevents one team from getting the same field much more often than others.", "1"),
        ("balance_weekday_weekend_games", "Balance weekday/weekend games", "Keeps each team's weekday and weekend game count reasonably balanced.", "1"),
        ("avoid_same_opponent_twice", "Avoid same opponent twice in a row", "Tries not to schedule a team against the same opponent in consecutive games.", "1"),
        ("avoid_same_time_slot_twice", "Avoid same time slot twice in a row", "Tries not to give a team the same start time repeatedly.", "0"),
    ],
    "Fields": [
        ("use_only_active_fields", "Use only active fields", "Hides inactive fields from schedule and practice choices.", "1"),
        ("require_field_buffer", "Require field buffer", "Adds cleanup/setup time between games and practices on the same field.", "1"),
        ("require_field_prep_after_games", "Require field prep after games", "Blocks a short field-prep window after games before the next booking.", "1"),
        ("require_warmup_before_games", "Require warmup before games", "Blocks a warmup window before games so practices do not run too close.", "1"),
        ("allow_practices_on_game_fields", "Allow practices on game fields during season", "Allows coaches to request fields that also host games during the season when open windows exist.", "1"),
        ("allow_practices_before_games", "Allow practices before games", "Allows practices earlier on a field that has a game later that day.", "1"),
        ("allow_practices_after_games", "Allow practices after games", "Allows practices after scheduled games when there is enough time and light.", "0"),
        ("block_maintenance_windows", "Block maintenance windows", "Treats field maintenance records as unavailable time.", "1"),
        ("allow_blackout_override", "Allow blackout override by admin", "Lets a top-level admin approve exceptions to blackout and blocked-date rules.", "0"),
    ],
    "Divisions": [
        ("use_division_specific_fields", "Use division-specific fields only", "Limits each division to the fields selected in Division Setup.", "1"),
        ("use_division_specific_time_slots", "Use division-specific time slots only", "Limits each division to the start times selected in Division Setup.", "1"),
        ("protect_young_divisions_late_starts", "Protect younger divisions from late starts", "Prevents younger divisions from receiving late start times.", "1"),
        ("older_divisions_full_field_priority", "Give older divisions priority on full-size fields", "Helps reserve larger fields for older divisions when field space gets tight.", "0"),
        ("allow_interdivision_field_sharing", "Allow inter-division field sharing", "Allows divisions to use each other's usual fields during makeups, playoffs, or tight weeks.", "0"),
        ("enable_playoffs", "Enable playoffs", "Adds playoff scheduling features and playoff conflict checks.", "1"),
        ("schedule_playoffs_after_regular_season", "Schedule playoffs after regular season", "Keeps playoff games after all regular season games for that division.", "1"),
    ],
    "Chowhut": [
        ("require_watch_field_for_chowhut", "Require child's team on watch field", "Parents qualify for chowhut only when their child's team plays on the division's watch field.", "1"),
        ("allow_chowhut_when_child_not_playing", "Allow parent to volunteer when child is not playing", "Lets parents cover optional or traded shifts even if their child is not playing.", "0"),
        ("allow_parent_public_trades", "Allow parents to trade shifts", "Enables trade requests in the parent-facing portal.", "1"),
        ("coach_confirmation_required", "Use coach approvals for chowhut", "Optional legacy setting. Current recommended workflow lets parents swap shifts without coach approval.", "0"),
        ("admin_confirmation_required", "Require admin approval for trades/shifts", "Requires the league chowhut admin to confirm duty coverage or trade activity.", "1"),
        ("require_both_parent_trade_acceptance", "Require both parents to accept trade", "A swap is not final until both families accept it.", "1"),
        ("allow_one_way_shift_giveaway", "Allow one-way shift giveaway", "Lets a parent give away a shift without receiving a different shift back.", "0"),
        ("allow_extra_duty_volunteers", "Allow extra-duty volunteers", "Lets parents take more than their required number of shifts.", "1"),
        ("cap_parent_shifts_per_week", "Cap parent shifts per week", "Prevents one family from receiving too many duties in the same week.", "1"),
        ("cap_parent_shifts_per_season", "Cap parent shifts per season", "Prevents one family from receiving more than the configured season maximum.", "0"),
        ("require_min_family_shifts", "Require minimum family shifts", "Tracks each family's required duty count for the season.", "1"),
        ("require_team_shift_quota", "Require team shift quota", "Tracks each team's total chowhut duty obligation.", "1"),
        ("auto_assign_chowhut", "Auto-assign unfilled chowhut shifts", "Lets the system fill open shifts using eligible families and fairness rules.", "1"),
        ("avoid_coach_families_chowhut", "Avoid assigning coach families to chowhut", "Keeps coach families out of auto-assignments unless manually selected.", "0"),
        ("avoid_board_member_families_chowhut", "Avoid assigning board members to chowhut", "Keeps board-member families out of auto-assignments unless manually selected.", "0"),
        ("round_robin_chowhut_families", "Rotate all families before repeats", "Avoids assigning a second shift to one family before other eligible families receive one.", "1"),
        ("allow_tbd_chowhut_assignments", "Allow TBD chowhut assignments", "Allows placeholder assignments before parent rosters are complete.", "1"),
        ("require_shift_check_in", "Require shift check-in confirmation", "Lets a parent confirm arrival at the start of a chowhut shift.", "0"),
        ("require_shift_completion_confirmation", "Require shift completion confirmation", "Requires completion confirmation after a chowhut shift.", "1"),
        ("notify_coach_missed_chowhut", "Notify coach when shift is missed", "Future email/text hook for missed shift alerts to coaches.", "1"),
        ("notify_admin_missed_chowhut", "Notify league admin when shift is missed", "Future email/text hook for missed shift alerts to the league admin.", "1"),
    ],
    "ChowHut Trader": [
        ("parent_portal_enabled", "Enable ChowHut Trader", "Turns the parent-facing chowhut page on or off.", "1"),
        ("parents_can_view_own_quota", "Show each family's quota", "Lets parents see assigned, completed, and still-needed shift counts for their own family.", "1"),
        ("parents_can_view_team_quota", "Show team chowhut quota", "Lets parents see whether their team has met its required chowhut coverage.", "1"),
        ("parents_can_view_shift_bank", "Show shift bank", "Lets parents browse released shifts that other families need covered.", "1"),
        ("parents_can_release_to_bank", "Allow release to shift bank", "Lets parents put an assigned shift into the public bank for another eligible family to claim.", "1"),
        ("parent_bank_release_requires_admin", "Require admin approval to bank shifts", "Requires an admin to approve a released shift before other parents can claim it.", "0"),
        ("parents_can_claim_bank_shifts", "Allow parents to claim banked shifts", "Lets parents take shifts from the bank and request transfer approval.", "1"),
        ("require_shift_offer_before_bank_claim", "Require parents to offer one of their shifts", "Requires a parent to already hold a chowhut shift and offer that shift as the swap before claiming another family’s released shift.", "1"),
        ("require_assigned_shift_before_bank_browse", "Require assigned shift before browsing bank", "Parents must first hold a chowhut assignment before they can browse released shifts in the bank.", "1"),
        ("hide_bank_family_identity", "Hide banked-shift family details", "Parents can see shift times and team context, but not the identity of the family releasing or claiming the shift.", "1"),
        ("expire_shift_bids_48_hours", "Auto-expire bids 48 hours before shift", "Swap offers that have not been accepted before the 48-hour deadline expire automatically, leaving the original assignment in place.", "1"),
        ("allow_immediate_bank_after_signup", "Ask at signup if parent wants bids", "When a parent volunteers for an open shift, they can immediately place that committed shift into the bank for swap offers.", "1"),
        ("parent_bank_claim_requires_admin", "Require admin approval for bank claims", "Keeps claimed bank shifts pending until a chowhut admin approves the transfer.", "1"),
        ("parent_bank_claim_requires_coach", "Require coach approval for bank claims", "Optional legacy setting. Leave off to let parent swaps complete without coach approval.", "0"),
        ("parents_can_request_specific_trade", "Allow specific-family trade requests", "Lets a parent send a trade request to another selected family.", "1"),
        ("parents_can_request_admin_help", "Allow admin-help requests", "Lets a parent ask the chowhut admin for manual help finding coverage.", "1"),
        ("parents_can_confirm_arrival", "Allow parent shift check-in", "Lets a parent mark that they arrived for a shift.", "1"),
        ("parents_can_confirm_completion", "Allow parent completion note", "Lets a parent mark a shift as covered and leave a completion note.", "1"),
        ("parents_can_view_open_volunteer_shifts", "Show open volunteer shifts", "Shows regular unfilled chowhut shifts in addition to the trade bank.", "1"),
        ("parents_can_volunteer_extra", "Allow extra volunteer shifts", "Lets families pick up extra open shifts beyond their minimum requirement.", "1"),
        ("show_team_coverage_to_parents", "Show team coverage board", "Shows a team-level duty summary so teams can see whether they are fulfilling obligations.", "1"),
        ("hide_other_parent_contact_in_portal", "Hide other parent contact details", "Keeps other families' emails and phone numbers hidden in the ChowHut Trader.", "1"),
        ("allow_parent_notes_on_requests", "Allow parent notes on requests", "Lets parents add a message when releasing, claiming, or requesting a trade.", "1"),
    ],
    "Practices": [
        ("coach_practice_requests_enabled", "Allow coach practice requests", "Lets verified coaches request open field time.", "1"),
        ("admin_approval_for_practices", "Require admin approval for practices", "Practice requests stay pending until an admin approves them.", "1"),
        ("allow_instant_practice_booking", "Allow instant booking for coaches", "Verified coaches can book open fields without admin approval.", "0"),
        ("limit_practice_requests_per_team_week", "Limit practice requests per team per week", "Controls how many practice requests one team can make each week.", "1"),
        ("limit_practice_length", "Limit practice length", "Restricts practice requests to approved lengths, such as 1, 1.5, or 2 hours.", "1"),
        ("allow_multi_slot_practice_requests", "Allow multi-slot practice requests", "Lets a coach select more than one available slot in one request.", "1"),
        ("allow_weekend_practices", "Allow weekend practices", "Allows coaches to request Saturday or Sunday field time.", "1"),
        ("allow_daytime_practice_availability", "Allow daytime practice availability", "Allows 8 AM–3 PM availability to show when requested.", "1"),
        ("block_practices_on_same_team_game_day", "Block practices on game days for same team", "Prevents a team from practicing on a day it already plays.", "0"),
        ("allow_practice_before_same_day_game", "Allow practice before same-day game", "Allows a pregame practice on the same day if there is enough buffer time.", "1"),
        ("require_buffer_between_practice_and_game", "Require buffer between practice and game", "Keeps a safety/setup window between any practice and game on the same field.", "1"),
        ("public_can_browse_field_availability", "Let coaches see availability without login", "Allows browsing open field windows before entering a coach email.", "1"),
        ("verified_coach_required_for_requests", "Only verified coaches can request fields", "Requires the email to match a coach in Team Setup before submitting a practice request.", "1"),
    ],
    "Events": [
        ("block_games_for_affected_grades", "Block games for affected grades", "Grade-based events block only teams whose grade band matches.", "1"),
        ("block_practices_for_affected_grades", "Block practices for affected grades", "Grade-based events block practices for matching teams.", "1"),
        ("use_warning_only_events", "Use warning-only events", "Allows events to warn admins without blocking scheduling.", "1"),
        ("allow_event_overrides", "Allow event overrides", "Lets an admin approve a game or practice despite a matching event conflict.", "0"),
        ("apply_events_by_division", "Apply events by division", "Events can target one or more divisions.", "1"),
        ("apply_events_by_grade", "Apply events by grade", "Events can target grade bands like 3rd, 4th, or 5th grade.", "1"),
        ("apply_events_by_age", "Apply events by age", "Events can target age groups like 8U, 10U, or 12U.", "1"),
        ("apply_events_by_school", "Apply events by school", "Future option for leagues with players from multiple schools.", "0"),
        ("support_recurring_events", "Support recurring events", "Future option for repeated closures like every Friday or weekly maintenance.", "0"),
    ],
    "Public Pages": [
        ("show_public_league_schedule", "Show public league schedule", "Allows a public schedule page for families and coaches.", "1"),
        ("show_coach_contact_info_publicly", "Show coach contact info publicly", "Shows coach contact details outside the admin area.", "0"),
        ("show_coach_email_publicly", "Show coach email publicly", "Allows coach email addresses on public pages.", "0"),
        ("show_coach_cell_publicly", "Show coach cell publicly", "Allows coach cell numbers on public pages. Keep this off unless coaches opt in.", "0"),
        ("show_chowhut_assignments_publicly", "Show chowhut assignments publicly", "Shows chowhut coverage on public pages.", "0"),
        ("show_parent_names_publicly", "Show parent names on public duty schedule", "Shows parent names publicly. Usually off for privacy.", "0"),
        ("show_field_availability_publicly", "Show field availability publicly", "Allows people to view open field windows.", "1"),
        ("hide_internal_notes_publicly", "Hide internal notes from public pages", "Keeps admin notes off public views.", "1"),
        ("show_rainout_status_publicly", "Show rainout/makeup status publicly", "Shows rainouts and makeup status on public views.", "1"),
    ],
    "Notifications": [
        ("email_coaches_schedule_changes", "Email coaches schedule changes", "Future email hook for schedule edits affecting coaches.", "0"),
        ("email_parents_chowhut_assignments", "Email parents chowhut assignments", "Future email hook for new chowhut duties.", "0"),
        ("email_parents_trade_requests", "Email parents trade requests", "Future email hook when someone requests a duty trade.", "0"),
        ("email_coaches_trade_approvals", "Email coaches trade approvals", "Future email hook when trades need coach review.", "0"),
        ("email_admins_missed_chowhut", "Email admins missed chowhut shifts", "Future email hook when a shift is not completed.", "0"),
        ("email_coaches_practice_approvals", "Email coaches practice approvals", "Future email hook when a practice request is approved.", "0"),
        ("email_coaches_practice_denials", "Email coaches practice denials", "Future email hook when a practice request is denied.", "0"),
        ("send_weekly_schedule_digest", "Send weekly schedule digest", "Future email hook for each team's coming-week schedule.", "0"),
        ("send_day_before_game_reminders", "Send day-before game reminders", "Future reminder hook for games tomorrow.", "0"),
        ("send_day_before_chowhut_reminders", "Send day-before chowhut reminders", "Future reminder hook for chowhut shifts tomorrow.", "0"),
        ("send_rainout_alerts", "Send rainout alerts", "Future alert hook for rainouts and field closures.", "0"),
    ],
    "Permissions": [
        ("require_admin_login", "Require admin login", "Future production setting for protecting the admin panel.", "0"),
        ("require_coach_login", "Require coach login", "Future production setting for coach-only pages.", "0"),
        ("require_parent_login", "Require parent login", "Future production setting for parent accounts.", "0"),
        ("allow_family_code_access", "Allow family-code access", "Lets parents use a private family code instead of a full login.", "1"),
        ("allow_coach_code_access", "Allow coach-code access", "Lets coaches use a private coach code instead of a full login.", "1"),
        ("allow_read_only_public_schedule", "Allow read-only public schedule", "Lets the public view schedules without editing anything.", "1"),
        ("allow_assistant_admins", "Allow assistant admins", "Future role for helpers who can manage limited sections.", "0"),
        ("allow_division_commissioners", "Allow division commissioners", "Future role for division-specific admins.", "0"),
        ("limit_coaches_to_own_team", "Limit coaches to their own team", "Coaches can only request or manage items tied to their team.", "1"),
        ("limit_parents_to_own_family", "Limit parents to their own family", "Parents can only view and trade their own family's duties.", "1"),
    ],
}

PRESET_OVERRIDES = {
    "Strict regular season": {
        "friday_blocked": "1", "sunday_blocked": "1", "allow_holiday_games": "0", "allow_doubleheaders": "0",
        "balance_home_away": "1", "require_watch_field_for_chowhut": "1", "admin_approval_for_practices": "1",
        "allow_instant_practice_booking": "0", "show_parent_names_publicly": "0",
    },
    "Flexible regular season": {
        "friday_blocked": "1", "sunday_blocked": "0", "allow_holiday_games": "0", "allow_doubleheaders": "1",
        "allow_back_to_back_games": "1", "allow_interdivision_field_sharing": "1", "allow_event_overrides": "1",
        "allow_instant_practice_booking": "0",
    },
    "Tournament weekend": {
        "friday_blocked": "0", "sunday_blocked": "0", "allow_holiday_games": "1", "allow_doubleheaders": "1",
        "allow_back_to_back_games": "1", "require_min_rest_between_games": "0", "balance_home_away": "0",
        "allow_practices_after_games": "0", "show_public_league_schedule": "1",
    },
    "Playoffs": {
        "enable_playoffs": "1", "schedule_playoffs_after_regular_season": "1", "friday_blocked": "0", "sunday_blocked": "0",
        "allow_doubleheaders": "1", "allow_blackout_override": "1", "show_rainout_status_publicly": "1",
    },
    "Off-season practices": {
        "coach_practice_requests_enabled": "1", "admin_approval_for_practices": "0", "allow_instant_practice_booking": "1",
        "allow_weekend_practices": "1", "allow_daytime_practice_availability": "1", "show_field_availability_publicly": "1",
        "public_can_browse_field_availability": "1",
    },
}


def all_setting_defaults() -> dict[str, str]:
    defaults = {}
    for items in SETTING_GROUPS.values():
        for key, _label, _help, default in items:
            defaults[key] = default
    return defaults


def connect() -> sqlite3.Connection:
    con = sqlite3.connect(DB_PATH)
    con.row_factory = sqlite3.Row
    return con


def exec_many(sql: str, rows: Iterable[tuple]) -> None:
    with connect() as con:
        con.executemany(sql, list(rows))
        con.commit()


def q(sql: str, params: tuple = ()) -> pd.DataFrame:
    with connect() as con:
        return pd.read_sql_query(sql, con, params=params)


def scalar(sql: str, params: tuple = ()):
    with connect() as con:
        cur = con.execute(sql, params)
        row = cur.fetchone()
        return None if row is None else row[0]



def ensure_column(con: sqlite3.Connection, table: str, column: str, definition: str) -> None:
    existing = [row[1] for row in con.execute(f"PRAGMA table_info({table})").fetchall()]
    if column not in existing:
        con.execute(f"ALTER TABLE {table} ADD COLUMN {column} {definition}")


def team_label(division: str, team_number: int) -> str:
    name = scalar("SELECT team_name FROM teams WHERE division=? AND team_number=?", (division, int(team_number)))
    return str(name or f"{division} Team {team_number}")


def init_db() -> None:
    with connect() as con:
        con.executescript(
            """
            PRAGMA foreign_keys = ON;
            CREATE TABLE IF NOT EXISTS app_settings (
                key TEXT PRIMARY KEY,
                value TEXT NOT NULL
            );
            CREATE TABLE IF NOT EXISTS league_presets (
                name TEXT PRIMARY KEY,
                settings_json TEXT NOT NULL,
                is_default INTEGER DEFAULT 0,
                created_at TEXT DEFAULT CURRENT_TIMESTAMP,
                updated_at TEXT DEFAULT CURRENT_TIMESTAMP
            );
            CREATE TABLE IF NOT EXISTS division_rules (
                division TEXT PRIMARY KEY,
                target_games INTEGER,
                allowed_fields TEXT,
                watch_field TEXT,
                allowed_days TEXT,
                allowed_times TEXT,
                min_rest_hours INTEGER,
                home_away_tolerance INTEGER,
                required_chowhut_shifts_per_family INTEGER,
                required_chowhut_shifts_per_team INTEGER
            );
            CREATE TABLE IF NOT EXISTS teams (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                division TEXT NOT NULL,
                team_number INTEGER NOT NULL,
                team_name TEXT NOT NULL,
                coach_name TEXT,
                coach_email TEXT,
                UNIQUE(division, team_number)
            );
            CREATE TABLE IF NOT EXISTS fields (
                field_name TEXT PRIMARY KEY,
                active INTEGER DEFAULT 1,
                notes TEXT
            );
            CREATE TABLE IF NOT EXISTS division_coordinators (
                division TEXT PRIMARY KEY,
                coordinator_name TEXT,
                cell_phone TEXT,
                email TEXT,
                notes TEXT
            );
            CREATE TABLE IF NOT EXISTS games (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                division TEXT NOT NULL,
                game_date TEXT NOT NULL,
                weekday TEXT,
                start_time TEXT NOT NULL,
                field_name TEXT NOT NULL,
                home_team_number INTEGER NOT NULL,
                away_team_number INTEGER NOT NULL,
                label TEXT,
                status TEXT DEFAULT 'scheduled',
                source TEXT DEFAULT 'manual'
            );
            CREATE TABLE IF NOT EXISTS families (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                parent_name TEXT NOT NULL,
                email TEXT,
                phone TEXT,
                division TEXT NOT NULL,
                team_number INTEGER NOT NULL,
                player_name TEXT,
                family_code TEXT UNIQUE NOT NULL,
                exempt INTEGER DEFAULT 0,
                notes TEXT
            );
            CREATE TABLE IF NOT EXISTS parent_roster_master (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                season_year INTEGER,
                import_batch TEXT NOT NULL,
                source_file TEXT,
                sheet_name TEXT,
                row_number INTEGER,
                player_name TEXT,
                division TEXT,
                team_number INTEGER,
                team_name TEXT,
                grade TEXT,
                age TEXT,
                parent1_name TEXT,
                parent1_email TEXT,
                parent1_phone TEXT,
                parent2_name TEXT,
                parent2_email TEXT,
                parent2_phone TEXT,
                notes TEXT,
                raw_json TEXT,
                imported_at TEXT DEFAULT CURRENT_TIMESTAMP
            );
            CREATE TABLE IF NOT EXISTS chowhut_shifts (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                shift_date TEXT NOT NULL,
                shift_start TEXT NOT NULL,
                shift_end TEXT NOT NULL,
                label TEXT,
                required_count INTEGER DEFAULT 1,
                status TEXT DEFAULT 'open',
                notes TEXT
            );
            CREATE TABLE IF NOT EXISTS chowhut_assignments (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                shift_id INTEGER NOT NULL,
                family_id INTEGER NOT NULL,
                assigned_team_division TEXT,
                assigned_team_number INTEGER,
                status TEXT DEFAULT 'assigned',
                confirmed_by_coach INTEGER DEFAULT 0,
                confirmed_by_admin INTEGER DEFAULT 0,
                completion_note TEXT,
                created_at TEXT DEFAULT CURRENT_TIMESTAMP,
                UNIQUE(shift_id, family_id),
                FOREIGN KEY(shift_id) REFERENCES chowhut_shifts(id) ON DELETE CASCADE,
                FOREIGN KEY(family_id) REFERENCES families(id) ON DELETE CASCADE
            );
            CREATE TABLE IF NOT EXISTS trade_requests (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                assignment_id INTEGER NOT NULL,
                from_family_id INTEGER NOT NULL,
                to_family_id INTEGER,
                requested_shift_id INTEGER,
                request_type TEXT NOT NULL,
                message TEXT,
                status TEXT DEFAULT 'pending',
                admin_note TEXT,
                created_at TEXT DEFAULT CURRENT_TIMESTAMP,
                FOREIGN KEY(assignment_id) REFERENCES chowhut_assignments(id) ON DELETE CASCADE
            );
            CREATE TABLE IF NOT EXISTS calendar_events (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                event_date TEXT NOT NULL,
                event_name TEXT NOT NULL,
                event_type TEXT DEFAULT 'warning',
                blocks_games INTEGER DEFAULT 0,
                notes TEXT
            );
            CREATE TABLE IF NOT EXISTS practice_requests (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                coach_email TEXT NOT NULL,
                division TEXT NOT NULL,
                team_number INTEGER NOT NULL,
                practice_date TEXT NOT NULL,
                start_time TEXT NOT NULL,
                end_time TEXT NOT NULL,
                field_name TEXT NOT NULL,
                status TEXT DEFAULT 'requested',
                notes TEXT,
                created_at TEXT DEFAULT CURRENT_TIMESTAMP
            );
            """
        )
        ensure_column(con, "teams", "coach_code", "TEXT")
        ensure_column(con, "teams", "coach_phone", "TEXT")
        ensure_column(con, "teams", "grade_band", "TEXT")
        ensure_column(con, "teams", "age_group", "TEXT")
        ensure_column(con, "calendar_events", "end_date", "TEXT")
        ensure_column(con, "calendar_events", "affected_divisions", "TEXT")
        ensure_column(con, "calendar_events", "affected_grades", "TEXT")
        ensure_column(con, "calendar_events", "affected_ages", "TEXT")
        ensure_column(con, "calendar_events", "blocks_practices", "INTEGER DEFAULT 1")
        ensure_column(con, "calendar_events", "active", "INTEGER DEFAULT 1")
        ensure_column(con, "trade_requests", "offer_assignment_id", "INTEGER")
        ensure_column(con, "parent_roster_master", "season_year", "INTEGER")
        for key, value in all_setting_defaults().items():
            con.execute("INSERT OR IGNORE INTO app_settings(key, value) VALUES (?, ?)", (key, value))
        for name, settings in PRESET_OVERRIDES.items():
            con.execute(
                "INSERT OR IGNORE INTO league_presets(name, settings_json, is_default) VALUES (?, ?, 1)",
                (name, json.dumps(settings, sort_keys=True)),
            )
        for division, r in DEFAULT_DIVISION_RULES.items():
            con.execute(
                """
                INSERT OR IGNORE INTO division_rules
                (division, target_games, allowed_fields, watch_field, allowed_days, allowed_times, min_rest_hours,
                 home_away_tolerance, required_chowhut_shifts_per_family, required_chowhut_shifts_per_team)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    division,
                    r["target_games"],
                    r["allowed_fields"],
                    r["watch_field"],
                    r["allowed_days"],
                    r["allowed_times"],
                    r["min_rest_hours"],
                    r["home_away_tolerance"],
                    r["required_chowhut_shifts_per_family"],
                    r["required_chowhut_shifts_per_team"],
                ),
            )
        for f in DEFAULT_FIELDS:
            con.execute("INSERT OR IGNORE INTO fields(field_name) VALUES (?)", (f,))
        for division in DIVISIONS:
            con.execute("INSERT OR IGNORE INTO division_coordinators(division, coordinator_name, cell_phone, email, notes) VALUES (?, '', '', '', '')", (division,))
        con.commit()


def get_setting(key: str, default: str = "") -> str:
    value = scalar("SELECT value FROM app_settings WHERE key=?", (key,))
    return default if value is None else str(value)


def set_setting(key: str, value: str) -> None:
    with connect() as con:
        con.execute("INSERT INTO app_settings(key,value) VALUES(?,?) ON CONFLICT(key) DO UPDATE SET value=excluded.value", (key, value))
        con.commit()


def is_on(key: str, default: str = "0") -> bool:
    return get_setting(key, default) == "1"


def assignment_summary_for_family(family_id: int, division: str) -> dict[str, int]:
    required = scalar("SELECT required_chowhut_shifts_per_family FROM division_rules WHERE division=?", (division,))
    required = int(required or 0)
    assigned = int(scalar("SELECT COUNT(*) FROM chowhut_assignments WHERE family_id=? AND status NOT IN ('cancelled','removed','no_show')", (family_id,)) or 0)
    completed = int(scalar("SELECT COUNT(*) FROM chowhut_assignments WHERE family_id=? AND (status='complete' OR confirmed_by_admin=1)", (family_id,)) or 0)
    banked = int(scalar("""
        SELECT COUNT(*) FROM trade_requests
        WHERE from_family_id=? AND request_type='Shift bank release' AND status IN ('banked','release_pending','claim_pending')
    """, (family_id,)) or 0)
    return {"required": required, "assigned": assigned, "completed": completed, "needed": max(0, required - completed), "banked": banked}


def team_chowhut_summary_df() -> pd.DataFrame:
    rows = q("""
        SELECT t.division, t.team_number, t.team_name,
               COALESCE(dr.required_chowhut_shifts_per_team, 0) AS required_team_shifts
        FROM teams t
        LEFT JOIN division_rules dr ON dr.division=t.division
        ORDER BY t.division, t.team_number
    """)
    if rows.empty:
        return rows
    counts = q("""
        SELECT f.division, f.team_number,
               COUNT(a.id) AS assigned_shifts,
               SUM(CASE WHEN a.status='complete' OR a.confirmed_by_admin=1 THEN 1 ELSE 0 END) AS completed_shifts,
               SUM(CASE WHEN tr.status IN ('banked','release_pending','claim_pending') THEN 1 ELSE 0 END) AS banked_shifts
        FROM families f
        LEFT JOIN chowhut_assignments a ON a.family_id=f.id AND a.status NOT IN ('cancelled','removed','no_show')
        LEFT JOIN trade_requests tr ON tr.assignment_id=a.id AND tr.request_type='Shift bank release'
        GROUP BY f.division, f.team_number
    """)
    out = rows.merge(counts, on=["division", "team_number"], how="left")
    for c in ["assigned_shifts", "completed_shifts", "banked_shifts"]:
        out[c] = out[c].fillna(0).astype(int)
    out["still_needed"] = (out["required_team_shifts"].fillna(0).astype(int) - out["completed_shifts"]).clip(lower=0)
    out["status"] = out.apply(lambda r: "Met" if int(r.completed_shifts) >= int(r.required_team_shifts or 0) else "Needs coverage", axis=1)
    return out


def apply_trade_approval(trade_id: int, note: str = "") -> None:
    tr = q("SELECT * FROM trade_requests WHERE id=?", (trade_id,))
    if tr.empty:
        return
    r = tr.iloc[0]
    with connect() as con:
        to_family_id = None if pd.isna(r.get("to_family_id")) or r.get("to_family_id") is None else int(r.to_family_id)
        from_family_id = int(r.from_family_id) if not pd.isna(r.get("from_family_id")) else None
        bank_assignment_id = int(r.assignment_id)
        offer_assignment_id = None
        if "offer_assignment_id" in tr.columns and not pd.isna(r.get("offer_assignment_id")) and r.get("offer_assignment_id") is not None:
            offer_assignment_id = int(r.offer_assignment_id)

        # Normal bank claim: move the released/banked assignment to the claiming family.
        if to_family_id is not None:
            to_fam = con.execute("SELECT division, team_number FROM families WHERE id=?", (to_family_id,)).fetchone()
            if to_fam:
                con.execute(
                    """
                    UPDATE chowhut_assignments
                    SET family_id=?, assigned_team_division=?, assigned_team_number=?, status='traded'
                    WHERE id=?
                    """,
                    (to_family_id, to_fam[0], to_fam[1], bank_assignment_id),
                )

        # True swap: the claimant offered one of their own shifts, so move that offered
        # assignment back to the family who released the banked shift.
        if offer_assignment_id is not None and from_family_id is not None:
            from_fam = con.execute("SELECT division, team_number FROM families WHERE id=?", (from_family_id,)).fetchone()
            if from_fam:
                con.execute(
                    """
                    UPDATE chowhut_assignments
                    SET family_id=?, assigned_team_division=?, assigned_team_number=?, status='swapped'
                    WHERE id=?
                    """,
                    (from_family_id, from_fam[0], from_fam[1], offer_assignment_id),
                )

        con.execute("UPDATE trade_requests SET status='approved', admin_note=? WHERE id=?", (note, trade_id))
        # Once a swap/claim is accepted, cancel competing pending bids so one family
        # does not accidentally hold multiple active swaps at the same time.
        related_family_ids = [x for x in [from_family_id, to_family_id] if x is not None]
        related_assignment_ids = [x for x in [bank_assignment_id, offer_assignment_id] if x is not None]
        clauses = []
        params = []
        if related_family_ids:
            fam_marks = ",".join("?" for _ in related_family_ids)
            clauses.append(f"(to_family_id IN ({fam_marks}) OR from_family_id IN ({fam_marks}))")
            params.extend(related_family_ids)
            params.extend(related_family_ids)
        if related_assignment_ids:
            assign_marks = ",".join("?" for _ in related_assignment_ids)
            clauses.append(f"(assignment_id IN ({assign_marks}) OR offer_assignment_id IN ({assign_marks}))")
            params.extend(related_assignment_ids)
            params.extend(related_assignment_ids)
        if clauses:
            params.append(trade_id)
            con.execute(
                f"""
                UPDATE trade_requests
                SET status='canceled', admin_note='Canceled automatically because another bid/swap was accepted.'
                WHERE status IN ('swap_pending_from_parent','claim_pending')
                  AND ({' OR '.join(clauses)})
                  AND id<>?
                """,
                tuple(params),
            )
        con.commit()



def parse_shift_datetime(row) -> Optional[datetime]:
    try:
        d = str(row["shift_date"])
        t = str(row["shift_start"])
        for fmt in ("%Y-%m-%d %I:%M %p", "%Y-%m-%d %H:%M", "%Y-%m-%d %H:%M:%S"):
            try:
                return datetime.strptime(f"{d} {t}", fmt)
            except ValueError:
                pass
    except Exception:
        return None
    return None



def fmt_portal_date(value) -> str:
    try:
        dt = pd.to_datetime(value, errors="coerce")
        if pd.isna(dt):
            return str(value) if value is not None else ""
        return f"{dt.month}/{dt.day}/{dt.year}"
    except Exception:
        return str(value) if value is not None else ""


def fmt_portal_shift(row) -> str:
    return f"{fmt_portal_date(row.get('shift_date'))} {row.get('shift_start','')}-{row.get('shift_end','')}"


def portal_shift_display_df(df: pd.DataFrame) -> pd.DataFrame:
    """Parent-facing shift table with only the fields parents need by default."""
    if df is None or df.empty:
        return pd.DataFrame()
    out = df.copy()
    if "shift_date" in out.columns:
        out["shift_date"] = out["shift_date"].apply(fmt_portal_date)
    keep = [c for c in ["shift_date", "shift_start", "shift_end", "label", "status"] if c in out.columns]
    return out[keep]


def active_bid_count_for_family(family_id: int) -> int:
    row = q(
        """
        SELECT COUNT(*) AS n
        FROM trade_requests
        WHERE to_family_id=?
          AND status IN ('swap_pending_from_parent','claim_pending')
        """,
        (family_id,),
    )
    return int(row.iloc[0].n) if not row.empty else 0

def expire_parent_shift_bids() -> int:
    """Expire pending swap offers once the wanted shift is inside the 48-hour window."""
    if not is_on("expire_shift_bids_48_hours", "1"):
        return 0
    pending = q(
        """
        SELECT tr.id, s.shift_date, s.shift_start
        FROM trade_requests tr
        JOIN chowhut_assignments a ON a.id=tr.assignment_id
        JOIN chowhut_shifts s ON s.id=a.shift_id
        WHERE tr.request_type='Shift bank release'
          AND tr.status IN ('swap_pending_from_parent','claim_pending')
        """
    )
    if pending.empty:
        return 0
    now = datetime.now()
    expired_ids: list[int] = []
    for _, row in pending.iterrows():
        shift_dt = parse_shift_datetime(row)
        if shift_dt is not None and shift_dt - now <= timedelta(hours=48):
            expired_ids.append(int(row.id))
    if not expired_ids:
        return 0
    placeholders = ",".join("?" for _ in expired_ids)
    with connect() as con:
        con.execute(
            f"""
            UPDATE trade_requests
            SET status='expired', admin_note='Automatically expired because the shift is within 48 hours.'
            WHERE id IN ({placeholders})
            """,
            tuple(expired_ids),
        )
        con.commit()
    return len(expired_ids)


def all_switch_keys() -> list[str]:
    keys: list[str] = []
    for items in SETTING_GROUPS.values():
        for key, _label, _help, _default in items:
            keys.append(key)
    return keys


def current_switch_settings_from_db() -> dict[str, str]:
    defaults = all_setting_defaults()
    return {key: get_setting(key, defaults.get(key, "0")) for key in all_switch_keys()}


def list_presets() -> pd.DataFrame:
    return q("SELECT name, settings_json, is_default, created_at, updated_at FROM league_presets ORDER BY is_default DESC, name")


def load_preset_settings(name: str) -> dict[str, str]:
    raw = scalar("SELECT settings_json FROM league_presets WHERE name=?", (name,))
    if not raw:
        return {}
    try:
        data = json.loads(str(raw))
    except json.JSONDecodeError:
        return {}
    return {str(k): str(v) for k, v in data.items() if str(k) in all_switch_keys()}


def save_preset(name: str, settings: dict[str, str], is_default: int = 0) -> None:
    clean_name = name.strip()
    if not clean_name:
        raise ValueError("Preset name cannot be blank.")
    clean_settings = {k: str(v) for k, v in settings.items() if k in all_switch_keys()}
    with connect() as con:
        con.execute(
            """
            INSERT INTO league_presets(name, settings_json, is_default, updated_at)
            VALUES (?, ?, ?, CURRENT_TIMESTAMP)
            ON CONFLICT(name) DO UPDATE SET
                settings_json=excluded.settings_json,
                is_default=excluded.is_default,
                updated_at=CURRENT_TIMESTAMP
            """,
            (clean_name, json.dumps(clean_settings, sort_keys=True), int(is_default)),
        )
        con.commit()


def delete_preset(name: str) -> None:
    with connect() as con:
        con.execute("DELETE FROM league_presets WHERE name=?", (name,))
        con.commit()


def restore_default_presets() -> None:
    with connect() as con:
        con.execute("DELETE FROM league_presets")
        for name, settings in PRESET_OVERRIDES.items():
            con.execute(
                "INSERT INTO league_presets(name, settings_json, is_default) VALUES (?, ?, 1)",
                (name, json.dumps(settings, sort_keys=True)),
            )
        con.commit()


def apply_preset_to_settings(name: str) -> int:
    settings = load_preset_settings(name)
    for key, value in settings.items():
        set_setting(key, value)
    return len(settings)




def table_count(table: str) -> int:
    try:
        return int(scalar(f"SELECT COUNT(*) FROM {table}") or 0)
    except Exception:
        return 0


def cleanup_counts() -> dict[str, int]:
    return {
        "Games": table_count("games"),
        "Teams": table_count("teams"),
        "Fields": table_count("fields"),
        "Families": table_count("families"),
        "Chowhut shifts": table_count("chowhut_shifts"),
        "Chowhut assignments": table_count("chowhut_assignments"),
        "Trades": table_count("trade_requests"),
        "Events": table_count("calendar_events"),
        "Practices": table_count("practice_requests"),
        "Presets": table_count("league_presets"),
    }


def restore_default_fields(con: sqlite3.Connection) -> None:
    con.execute("DELETE FROM fields")
    con.executemany("INSERT INTO fields(field_name, active, notes) VALUES (?, 1, '')", [(f,) for f in DEFAULT_FIELDS])


def restore_default_division_rules(con: sqlite3.Connection) -> None:
    con.execute("DELETE FROM division_rules")
    for division, r in DEFAULT_DIVISION_RULES.items():
        con.execute(
            """
            INSERT INTO division_rules
            (division, target_games, allowed_fields, watch_field, allowed_days, allowed_times, min_rest_hours,
             home_away_tolerance, required_chowhut_shifts_per_family, required_chowhut_shifts_per_team)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                division,
                r["target_games"],
                r["allowed_fields"],
                r["watch_field"],
                r["allowed_days"],
                r["allowed_times"],
                r["min_rest_hours"],
                r["home_away_tolerance"],
                r["required_chowhut_shifts_per_family"],
                r["required_chowhut_shifts_per_team"],
            ),
        )


def restore_default_switches(con: sqlite3.Connection) -> None:
    con.execute("DELETE FROM app_settings")
    for key, value in all_setting_defaults().items():
        con.execute("INSERT INTO app_settings(key, value) VALUES (?, ?)", (key, value))


def restore_builtin_presets(con: sqlite3.Connection) -> None:
    con.execute("DELETE FROM league_presets")
    for name, settings in PRESET_OVERRIDES.items():
        con.execute(
            "INSERT INTO league_presets(name, settings_json, is_default) VALUES (?, ?, 1)",
            (name, json.dumps(settings, sort_keys=True)),
        )


def clear_data_section(section_key: str) -> str:
    with connect() as con:
        con.execute("PRAGMA foreign_keys = ON")
        if section_key == "games":
            con.execute("DELETE FROM games")
            msg = "Removed all games."
        elif section_key == "teams":
            con.execute("DELETE FROM teams")
            msg = "Removed all teams and coach contact rows."
        elif section_key == "events":
            con.execute("DELETE FROM calendar_events")
            msg = "Removed all non-baseball events."
        elif section_key == "practices":
            con.execute("DELETE FROM practice_requests")
            msg = "Removed all practice requests."
        elif section_key == "families":
            con.execute("DELETE FROM trade_requests")
            con.execute("DELETE FROM chowhut_assignments")
            con.execute("DELETE FROM families")
            msg = "Removed all family records, chowhut assignments, and trades tied to families."
        elif section_key == "chowhut":
            con.execute("DELETE FROM trade_requests")
            con.execute("DELETE FROM chowhut_assignments")
            con.execute("DELETE FROM chowhut_shifts")
            msg = "Removed all chowhut shifts, assignments, and trade requests."
        elif section_key == "fields_reset":
            restore_default_fields(con)
            msg = "Reset fields to the recommended field list."
        elif section_key == "division_rules_reset":
            restore_default_division_rules(con)
            msg = "Reset division setup to recommended defaults."
        elif section_key == "switches_reset":
            restore_default_switches(con)
            msg = "Reset league-wide switches to recommended defaults."
        elif section_key == "presets_reset":
            restore_builtin_presets(con)
            msg = "Restored the original built-in presets."
        elif section_key == "presets_clear":
            con.execute("DELETE FROM league_presets")
            msg = "Removed all presets. Use restore defaults if you need the built-in presets back."
        elif section_key == "all_user_data":
            con.execute("DELETE FROM trade_requests")
            con.execute("DELETE FROM chowhut_assignments")
            con.execute("DELETE FROM chowhut_shifts")
            con.execute("DELETE FROM practice_requests")
            con.execute("DELETE FROM calendar_events")
            con.execute("DELETE FROM families")
            con.execute("DELETE FROM games")
            con.execute("DELETE FROM teams")
            restore_default_switches(con)
            restore_default_division_rules(con)
            restore_default_fields(con)
            restore_builtin_presets(con)
            msg = "Removed schedule, teams, families, chowhut, events, and practices, then restored settings, fields, rules, and presets."
        else:
            msg = "No cleanup action matched."
        con.commit()
    return msg


def data_cleanup_button(label: str, section_key: str, help_text: str, confirm_label: str, button_type: str = "secondary") -> None:
    safe_key = f"cleanup_{section_key}"
    st.caption(help_text)
    confirmed = st.checkbox(confirm_label, key=f"{safe_key}_confirm")
    if st.button(label, key=f"{safe_key}_button", type=button_type, disabled=not confirmed, use_container_width=True):
        msg = clear_data_section(section_key)
        st.success(msg)
        st.rerun()

def split_csv(value: str) -> list[str]:
    return [x.strip() for x in str(value or "").split(",") if x.strip()]


def normalize_division(sheet_name: str) -> Optional[str]:
    s = sheet_name.lower()
    if "major" in s:
        return "Majors"
    if "minor" in s:
        return "Minors"
    if "intermediate" in s or "inter" in s:
        return "Intermediate"
    if "t-ball" in s or "tball" in s or "t ball" in s:
        return "T-Ball"
    return None


def parse_team_map(raw: pd.DataFrame, division: str) -> dict[int, str]:
    """Pull team names from the loose header area of each division sheet.

    The league workbook usually lists teams as rows like:
        1- | Coach Name | Sponsor/Team Name
    Some versions also use labels like Team 1. This parser accepts both.
    """
    team_map: dict[int, str] = {}
    text_rows = raw.head(15).fillna("").astype(str)
    for _, row in text_rows.iterrows():
        vals = [v.strip() for v in row.tolist()]
        non_empty = [v for v in vals if v and v.lower() != "nan"]
        for i, v in enumerate(vals):
            if not v or v.lower() == "nan":
                continue
            low = v.lower().replace("#", "").strip()
            digits = "".join(ch for ch in low if ch.isdigit())
            looks_like_team_label = low.startswith("team") and digits
            looks_like_number_dash = low.replace(" ", "").rstrip(".").endswith("-") and digits
            if not (looks_like_team_label or looks_like_number_dash):
                continue
            num = int(digits)
            if num < 1 or num > 40:
                continue

            # In the actual sheets, the sponsor/team name is usually two cells to the right.
            candidates = []
            for j in (i + 2, i + 1, i + 3):
                if j < len(vals):
                    cand = vals[j].strip()
                    if cand and cand.lower() != "nan":
                        candidates.append(cand)
            name = next((c for c in candidates if not c.lower().startswith("coach")), f"{division} Team {num}")
            team_map[num] = name
    return team_map


def read_workbook_schedule(path: Path) -> tuple[pd.DataFrame, pd.DataFrame]:
    xls = pd.ExcelFile(path)
    game_rows = []
    team_rows = []
    has_current_year_sheets = any("26" in str(sheet) or "2026" in str(sheet) for sheet in xls.sheet_names)
    for sheet in xls.sheet_names:
        division = normalize_division(sheet)
        sheet_low = sheet.lower()
        if not division or "all" in sheet_low:
            continue
        if has_current_year_sheets and not ("26" in str(sheet) or "2026" in str(sheet)):
            continue
        raw = pd.read_excel(path, sheet_name=sheet, header=None)
        team_map = parse_team_map(raw, division)
        for n in sorted(team_map):
            team_rows.append({"division": division, "team_number": n, "team_name": team_map[n]})
        header_idx = None
        for idx, row in raw.iterrows():
            vals = [str(v).strip().lower() for v in row.tolist()]
            has_date = "date" in vals
            has_place = any(("field" in x or "location" in x) for x in vals)
            has_teams = any("home" in x for x in vals) and any(("away" in x or "visitor" in x) for x in vals)
            if has_date and has_place and has_teams:
                header_idx = idx
                break
        if header_idx is None:
            continue
        df = pd.read_excel(path, sheet_name=sheet, header=header_idx)
        df.columns = [str(c).strip() for c in df.columns]
        cols = {c.lower(): c for c in df.columns}
        date_col = next((c for c in df.columns if c.lower() == "date"), None)
        time_col = next((c for c in df.columns if "time" in c.lower()), None)
        field_col = next((c for c in df.columns if "field" in c.lower() or "location" in c.lower()), None)
        home_col = next((c for c in df.columns if "home" in c.lower()), None)
        away_col = next((c for c in df.columns if "away" in c.lower() or "visitor" in c.lower()), None)
        if not all([date_col, time_col, field_col, home_col, away_col]):
            continue
        for _, r in df.iterrows():
            game_date = pd.to_datetime(r.get(date_col), errors="coerce")
            if pd.isna(game_date):
                continue
            home = pd.to_numeric(r.get(home_col), errors="coerce")
            away = pd.to_numeric(r.get(away_col), errors="coerce")
            if pd.isna(home) or pd.isna(away):
                continue
            field = str(r.get(field_col, "")).strip()
            start = str(r.get(time_col, "")).strip()
            if not field or field.lower() == "nan" or not start or start.lower() == "nan":
                continue
            label = ""
            for c in df.columns:
                if "note" in c.lower() or "event" in c.lower() or "week" in c.lower():
                    value = r.get(c)
                    if pd.notna(value):
                        label = str(value)
                        break
            game_rows.append(
                {
                    "division": division,
                    "game_date": game_date.date().isoformat(),
                    "weekday": game_date.day_name(),
                    "start_time": normalize_time(start),
                    "field_name": field,
                    "home_team_number": int(home),
                    "away_team_number": int(away),
                    "label": label,
                    "source": "excel",
                }
            )
    return pd.DataFrame(game_rows), pd.DataFrame(team_rows).drop_duplicates() if team_rows else pd.DataFrame()


def normalize_time(value: str) -> str:
    s = str(value).strip()
    dt = pd.to_datetime(s, errors="coerce")
    if pd.notna(dt):
        return dt.strftime("%I:%M %p").lstrip("0") if hasattr(dt, "strftime") else s
    return s.replace("a.m.", "AM").replace("p.m.", "PM")


def import_workbook(path: Path) -> tuple[int, int]:
    games, teams = read_workbook_schedule(path)
    with connect() as con:
        if not teams.empty:
            for _, r in teams.iterrows():
                con.execute(
                    """
                    INSERT INTO teams(division, team_number, team_name)
                    VALUES (?, ?, ?)
                    ON CONFLICT(division, team_number) DO UPDATE SET team_name=excluded.team_name
                    """,
                    (r.division, int(r.team_number), str(r.team_name)),
                )
        if not games.empty:
            con.execute("DELETE FROM games WHERE source='excel'")
            for _, r in games.iterrows():
                con.execute(
                    """
                    INSERT INTO games(division, game_date, weekday, start_time, field_name, home_team_number, away_team_number, label, source)
                    VALUES (?, ?, ?, ?, ?, ?, ?, ?, 'excel')
                    """,
                    (r.division, r.game_date, r.weekday, r.start_time, r.field_name, int(r.home_team_number), int(r.away_team_number), r.label),
                )
                con.execute("INSERT OR IGNORE INTO fields(field_name) VALUES (?)", (r.field_name,))
        con.commit()
    return len(games), len(teams)


def _parse_chowhut_team(team_value: object) -> tuple[str | None, int | None, str]:
    raw = "" if pd.isna(team_value) else str(team_value).strip()
    clean = raw.upper().replace("#", " ").replace("-", " ")
    parts = clean.split()
    if not parts:
        return None, None, raw
    div_map = {"MAJ": "Majors", "MAJORS": "Majors", "MIN": "Minors", "MINORS": "Minors", "INT": "Intermediate", "INTERMEDIATE": "Intermediate", "TB": "T-Ball", "TBALL": "T-Ball", "T-BALL": "T-Ball"}
    div = div_map.get(parts[0])
    num = None
    for part in parts[1:]:
        if part.isdigit():
            num = int(part)
            break
    return div, num, raw


def _format_chowhut_time(part: str, is_end: bool = False) -> str:
    text = str(part).strip().lower().replace(".", "")
    if not text:
        return ""
    if "close" in text:
        return "Close"
    m = re.search(r"(\d{1,2})(?::(\d{2}))?\s*(am|pm)?", text)
    if not m:
        return str(part).strip()
    hour = int(m.group(1))
    minute = int(m.group(2) or 0)
    suffix = m.group(3)
    if suffix:
        suffix = suffix.upper()
    else:
        # League conventions in the workbook: 5:15 is PM, 9:30 and 11:30 are AM, noon/2:00 endpoints are PM.
        if hour in (5, 6, 7, 8):
            suffix = "PM"
        elif is_end and hour in (12, 1, 2, 3, 4):
            suffix = "PM"
        else:
            suffix = "AM"
    hour12 = hour if 1 <= hour <= 12 else ((hour - 1) % 12) + 1
    return f"{hour12}:{minute:02d} {suffix}"


def _parse_chowhut_time_range(time_value: object) -> tuple[str | None, str | None]:
    raw = "" if pd.isna(time_value) else str(time_value).strip()
    if not raw or any(word in raw.lower() for word in ["memorial", "tbd"]):
        return None, None
    if "-" in raw:
        start, end = raw.split("-", 1)
        return _format_chowhut_time(start, False), _format_chowhut_time(end, True)
    return _format_chowhut_time(raw, False), "Close"


def read_workbook_chowhut(path: Path) -> pd.DataFrame:
    try:
        xls = pd.ExcelFile(path)
    except Exception:
        return pd.DataFrame()
    sheet = None
    for sh in xls.sheet_names:
        if "26" in sh and "CONCESS" in sh.upper():
            sheet = sh
            break
    if sheet is None:
        for sh in xls.sheet_names:
            if "CONCESS" in sh.upper():
                sheet = sh
                break
    if sheet is None:
        return pd.DataFrame()
    raw = pd.read_excel(path, sheet_name=sheet, header=None)
    rows = []
    current_date = None
    for idx, row in raw.iterrows():
        date_val = row.get(0)
        parsed_date = pd.to_datetime(date_val, errors="coerce")
        if pd.notna(parsed_date):
            current_date = parsed_date.date().isoformat()
        team_raw = row.get(1)
        time_raw = row.get(2)
        if current_date is None or pd.isna(team_raw) or pd.isna(time_raw):
            continue
        start, end = _parse_chowhut_time_range(time_raw)
        if not start or not end:
            continue
        division, team_number, label_team = _parse_chowhut_team(team_raw)
        rows.append({
            "shift_date": current_date,
            "shift_start": start,
            "shift_end": end,
            "label": f"{label_team} chowhut",
            "assigned_division": division,
            "assigned_team_number": team_number,
            "team_raw": label_team,
            "source_row": int(idx) + 1,
        })
    return pd.DataFrame(rows)


def seed_chowhut_from_workbook(path: Path, clear_existing: bool = True, create_bank_demo: bool = True) -> tuple[int, int, int, pd.DataFrame]:
    """Load the concessions sheet, create demo families, assign shifts, and optionally bank one shift for testing."""
    # Make sure teams/games exist so the verification table can show what game each assigned team is covering.
    try:
        import_workbook(path)
    except Exception:
        pass
    concessions = read_workbook_chowhut(path)
    if concessions.empty:
        return 0, 0, 0, pd.DataFrame()
    demo_rows = []
    with connect() as con:
        if clear_existing:
            con.execute("DELETE FROM trade_requests")
            con.execute("DELETE FROM chowhut_assignments")
            con.execute("DELETE FROM chowhut_shifts")
            con.execute("DELETE FROM families WHERE notes LIKE '%Demo family generated from concessions workbook%'")
        shift_count = 0
        assignment_count = 0
        for _, r in concessions.iterrows():
            cur = con.execute(
                "SELECT id FROM chowhut_shifts WHERE shift_date=? AND shift_start=? AND shift_end=? AND label=?",
                (r.shift_date, r.shift_start, r.shift_end, r.label),
            ).fetchone()
            if cur:
                shift_id = int(cur[0])
            else:
                con.execute(
                    "INSERT INTO chowhut_shifts(shift_date, shift_start, shift_end, label, required_count, status, notes) VALUES (?,?,?,?,1,'open',?)",
                    (r.shift_date, r.shift_start, r.shift_end, r.label, f"Imported from concessions workbook row {r.source_row}"),
                )
                shift_id = int(con.execute("SELECT last_insert_rowid()").fetchone()[0])
                shift_count += 1
            if pd.notna(r.assigned_division) and r.assigned_division and pd.notna(r.assigned_team_number):
                division = str(r.assigned_division)
                team_number = int(r.assigned_team_number)
                team_name_row = con.execute("SELECT team_name FROM teams WHERE division=? AND team_number=?", (division, team_number)).fetchone()
                team_name = team_name_row[0] if team_name_row else f"{division} Team {team_number}"
                fam = con.execute(
                    "SELECT id, family_code FROM families WHERE division=? AND team_number=? AND notes LIKE '%Demo family generated from concessions workbook%' ORDER BY id LIMIT 1",
                    (division, team_number),
                ).fetchone()
                if fam:
                    family_id, family_code = int(fam[0]), fam[1]
                else:
                    parent_name = f"Demo {division} {team_number} Parent"
                    player_name = f"Demo Player {division} {team_number}"
                    family_code = _unique_family_code_in_conn(con, parent_name, player_name, division, team_number)
                    # Guard against old manual/demo data that may already use the generated code.
                    for _attempt in range(50):
                        try:
                            con.execute(
                                "INSERT INTO families(parent_name,email,phone,division,team_number,player_name,family_code,exempt,notes) VALUES (?,?,?,?,?,?,?,?,?)",
                                (parent_name, f"demo.{division.lower().replace(' ', '').replace('-', '')}{team_number}@example.com", "555-0100", division, team_number, player_name, family_code, 0, "Demo family generated from concessions workbook for testing."),
                            )
                            break
                        except sqlite3.IntegrityError:
                            family_code = _unique_family_code_in_conn(con, parent_name + str(_attempt + 1), player_name, division, team_number)
                    else:
                        raise RuntimeError("Could not create a unique demo family code.")
                    family_id = int(con.execute("SELECT last_insert_rowid()").fetchone()[0])
                con.execute(
                    "INSERT OR IGNORE INTO chowhut_assignments(shift_id,family_id,assigned_team_division,assigned_team_number,status) VALUES (?,?,?,?, 'assigned')",
                    (shift_id, family_id, division, team_number),
                )
                if con.total_changes:
                    assignment_count += 1
                demo_rows.append({
                    "family_code": family_code,
                    "parent": f"Demo {division} {team_number} Parent",
                    "division": division,
                    "team_number": team_number,
                    "team_name": team_name,
                })
        bank_count = 0
        if create_bank_demo:
            # Put one later assigned shift into the bank so the ChowHut Trader has something to claim immediately.
            bank_row = con.execute(
                """
                SELECT a.id, a.family_id, s.shift_date, s.shift_start, s.label
                FROM chowhut_assignments a
                JOIN chowhut_shifts s ON s.id=a.shift_id
                WHERE NOT EXISTS (SELECT 1 FROM trade_requests tr WHERE tr.assignment_id=a.id AND tr.request_type='Shift bank release')
                ORDER BY s.shift_date DESC, s.shift_start DESC
                LIMIT 1
                """
            ).fetchone()
            if bank_row:
                con.execute(
                    "INSERT INTO trade_requests(assignment_id, from_family_id, request_type, message, status, admin_note) VALUES (?,?,?,?, 'banked', ?)",
                    (int(bank_row[0]), int(bank_row[1]), "Shift bank release", "Demo banked shift created so the swap/bid workflow can be tested.", "Demo shift already released to the bank."),
                )
                bank_count = 1
        con.commit()
    codes = pd.DataFrame(demo_rows).drop_duplicates().sort_values(["division", "team_number"]) if demo_rows else pd.DataFrame()
    return len(concessions), assignment_count, bank_count, codes


def rules_df() -> pd.DataFrame:
    return q("SELECT * FROM division_rules ORDER BY division")


def teams_df() -> pd.DataFrame:
    return q("SELECT * FROM teams ORDER BY division, team_number")


def games_df() -> pd.DataFrame:
    df = q("SELECT * FROM games ORDER BY game_date, start_time, field_name")
    if not df.empty:
        df["game_date"] = pd.to_datetime(df["game_date"]).dt.date
    return df


def families_df() -> pd.DataFrame:
    return q(
        """
        SELECT f.*, COALESCE(t.team_name, f.division || ' Team ' || f.team_number) AS team_name
        FROM families f
        LEFT JOIN teams t ON t.division=f.division AND t.team_number=f.team_number
        ORDER BY f.division, f.team_number, f.parent_name
        """
    )

def _unique_column_names(names: list[str]) -> list[str]:
    seen = {}
    out = []
    for name in names:
        base = str(name)
        if base not in seen:
            seen[base] = 0
            out.append(base)
        else:
            seen[base] += 1
            out.append(f"{base} {seen[base] + 1}")
    return out

def pretty_columns(df: pd.DataFrame) -> pd.DataFrame:
    labels = {
        "id": "ID",
        "shift_id": "Shift ID",
        "assignment_id": "Assignment ID",
        "request_id": "Request ID",
        "division": "Division",
        "team_number": "Team #",
        "team_name": "Team",
        "parent_name": "Parent",
        "player_name": "Player",
        "shift_date": "Date",
        "shift_start": "Start",
        "shift_end": "End",
        "shift_time": "Time",
        "label": "Notes",
        "shift_label": "Shift Notes",
        "required_count": "Needed",
        "assigned_count": "Assigned",
        "coverage_status": "Coverage",
        "assignment_status": "Assignment Status",
        "confirmed_by_coach": "Coach Confirmed",
        "confirmed_by_admin": "Admin Confirmed",
        "status": "Status",
        "message": "Message",
        "admin_note": "Admin Note",
        "created_at": "Released",
        "bid_deadline": "Bid Deadline",
        "from_division": "Division",
        "from_team_number": "Team #",
        "from_team_name": "Team",
        "claimed_by": "Claimed By",
        "email": "Email",
        "phone": "Phone",
        "exempt": "Exempt",
        "notes": "Notes",
        "family_code": "Family Code",
        "current_family_duties": "Family Duties",
        "current_team_duties": "Team Duties",
        "watch_field": "Watch Field",
        "child_game_on_watch_field": "Child Game On Watch Field",
        "coverage": "Coverage",
        "verify": "Review",
        "assigned_team": "Assigned Team",
        "assigned_family": "Assigned Family",
        "child_team_game": "Child Team Game",
        "all_games_during_shift": "Games During Shift",
        "coach_confirmed": "Coach Confirmed",
        "admin_confirmed": "Admin Confirmed",
        "home_team": "Home Team",
        "away_team": "Away Team",
        "field_name": "Field",
        "game_date": "Game Date",
        "start_time": "Start Time",
    }
    out = df.copy()
    if "shift_date" in out.columns:
        out["shift_date"] = pd.to_datetime(out["shift_date"], errors="coerce").dt.strftime("%m/%d/%Y")
    if "game_date" in out.columns:
        out["game_date"] = pd.to_datetime(out["game_date"], errors="coerce").dt.strftime("%m/%d/%Y")
    renamed = out.rename(columns={c: labels.get(c, c.replace("_", " ").title()) for c in out.columns})
    renamed.columns = _unique_column_names(list(renamed.columns))
    return renamed


def is_coach_family_row(family: pd.Series) -> bool:
    try:
        team = q("SELECT coach_name, coach_email, coach_phone FROM teams WHERE division=? AND team_number=?", (family.division, int(family.team_number)))
        if team.empty:
            return False
        t = team.iloc[0]
        fam_email = str(family.get("email", "") or "").strip().lower()
        fam_phone = ''.join(ch for ch in str(family.get("phone", "") or "") if ch.isdigit())
        fam_name = str(family.get("parent_name", "") or "").strip().lower()
        fam_notes = str(family.get("notes", "") or "").strip().lower()
        coach_email = str(t.get("coach_email", "") or "").strip().lower()
        coach_phone = ''.join(ch for ch in str(t.get("coach_phone", "") or "") if ch.isdigit())
        coach_name = str(t.get("coach_name", "") or "").strip().lower()
        if "coach" in fam_notes or "coach spouse" in fam_notes:
            return True
        if coach_email and fam_email and coach_email == fam_email:
            return True
        if coach_phone and fam_phone and coach_phone == fam_phone:
            return True
        if coach_name and fam_name and (coach_name == fam_name or coach_name in fam_name or fam_name in coach_name):
            return True
    except Exception:
        return False
    return False


def scheduled_team_shifts_for_family(family: pd.Series) -> pd.DataFrame:
    return q(
        """
        SELECT s.shift_date, s.shift_start, s.shift_end, s.label,
               COALESCE(t.team_name, a.assigned_team_division || ' Team ' || a.assigned_team_number) AS team_name,
               a.assigned_team_division AS division, a.assigned_team_number AS team_number,
               f.player_name, f.parent_name, a.status, a.confirmed_by_coach, a.confirmed_by_admin
        FROM chowhut_assignments a
        JOIN chowhut_shifts s ON s.id=a.shift_id
        LEFT JOIN families f ON f.id=a.family_id
        LEFT JOIN teams t ON t.division=a.assigned_team_division AND t.team_number=a.assigned_team_number
        WHERE a.assigned_team_division=? AND a.assigned_team_number=?
        ORDER BY s.shift_date, s.shift_start, f.parent_name
        """,
        (str(family.division), int(family.team_number)),
    )


def render_chowhut_month_calendar(df: pd.DataFrame, month_date: date) -> None:
    import calendar as _calendar
    first = month_date.replace(day=1)
    cal = _calendar.Calendar(firstweekday=6)
    weeks = cal.monthdatescalendar(first.year, first.month)
    by_day = {}
    if df is not None and not df.empty and "shift_date" in df.columns:
        tmp = df.copy()
        tmp["_day"] = pd.to_datetime(tmp["shift_date"], errors="coerce").dt.date
        for d, rows in tmp.groupby("_day"):
            by_day[d] = rows
    html = ['<div class="chow-calendar-grid">']
    for day_name in ["Sun", "Mon", "Tue", "Wed", "Thu", "Fri", "Sat"]:
        html.append(f'<div class="chow-calendar-date" style="text-align:center;">{day_name}</div>')
    for week in weeks:
        for d in week:
            dim = " dim" if d.month != first.month else ""
            html.append(f'<div class="chow-calendar-day{dim}"><div class="chow-calendar-date">{d.month}/{d.day}</div>')
            rows = by_day.get(d)
            if rows is not None:
                for _, r in rows.iterrows():
                    time_txt = f"{r.get('shift_start','')}–{r.get('shift_end','')}"
                    note = str(r.get('label','') or '')
                    parent = str(r.get('parent_name','Assigned') or 'Assigned')
                    html.append(f'<span class="chow-calendar-chip"><b>{time_txt}</b><br>{note}<br>{parent}</span>')
            html.append('</div>')
    html.append('</div>')
    st.markdown(''.join(html), unsafe_allow_html=True)


def shift_assignments_df() -> pd.DataFrame:
    return q(
        """
        SELECT s.id AS shift_id, s.shift_date, s.shift_start, s.shift_end, s.label AS shift_label,
               s.required_count, s.status AS shift_status,
               a.id AS assignment_id, a.status AS assignment_status, a.confirmed_by_coach, a.confirmed_by_admin,
               f.id AS family_id, f.parent_name, f.email, f.division, f.team_number, f.player_name,
               COALESCE(t.team_name, f.division || ' Team ' || f.team_number) AS team_name
        FROM chowhut_shifts s
        LEFT JOIN chowhut_assignments a ON a.shift_id=s.id
        LEFT JOIN families f ON f.id=a.family_id
        LEFT JOIN teams t ON t.division=f.division AND t.team_number=f.team_number
        ORDER BY s.shift_date, s.shift_start, s.id, f.parent_name
        """
    )


def conflict_report() -> pd.DataFrame:
    games = q("SELECT * FROM games")
    rules = rules_df().set_index("division") if not rules_df().empty else pd.DataFrame()
    rows = []
    if games.empty:
        return pd.DataFrame(columns=["severity", "type", "date", "time", "division", "field", "details"])
    games["dt_key"] = games["game_date"].astype(str) + " " + games["start_time"].astype(str)
    for (d, t, f), grp in games.groupby(["game_date", "start_time", "field_name"]):
        if len(grp) > 1:
            rows.append({"severity": "High", "type": "Field double-booking", "date": d, "time": t, "division": "Multiple", "field": f, "details": "; ".join(grp.apply(lambda r: f"{r.division} {r.home_team_number} vs {r.away_team_number}", axis=1))})
    for (d, t, div), grp in games.groupby(["game_date", "start_time", "division"]):
        used = []
        for _, r in grp.iterrows():
            for side in [r.home_team_number, r.away_team_number]:
                if side in used:
                    rows.append({"severity": "High", "type": "Team double-booking", "date": d, "time": t, "division": div, "field": r.field_name, "details": f"Team {side} appears more than once"})
                used.append(side)
    for _, r in games.iterrows():
        if r.weekday == "Friday" and get_setting("friday_blocked", "1") == "1":
            rows.append({"severity": "Medium", "type": "Blocked Friday", "date": r.game_date, "time": r.start_time, "division": r.division, "field": r.field_name, "details": "Friday games are blocked in settings"})
        if r.weekday == "Sunday" and get_setting("sunday_blocked", "1") == "1":
            rows.append({"severity": "Medium", "type": "Blocked Sunday", "date": r.game_date, "time": r.start_time, "division": r.division, "field": r.field_name, "details": "Sunday games are blocked in settings"})
        for event_name in blocking_events_for_game(r):
            rows.append({"severity": "High", "type": "Non-baseball event conflict", "date": r.game_date, "time": r.start_time, "division": r.division, "field": r.field_name, "details": f"Conflicts with: {event_name}"})
        if r.division in rules.index:
            allowed_fields = split_csv(rules.loc[r.division, "allowed_fields"])
            allowed_days = split_csv(rules.loc[r.division, "allowed_days"])
            allowed_times = split_csv(rules.loc[r.division, "allowed_times"])
            if allowed_fields and r.field_name not in allowed_fields:
                rows.append({"severity": "Medium", "type": "Invalid field", "date": r.game_date, "time": r.start_time, "division": r.division, "field": r.field_name, "details": f"Allowed fields: {', '.join(allowed_fields)}"})
            if allowed_days and r.weekday not in allowed_days:
                rows.append({"severity": "Low", "type": "Unusual weekday", "date": r.game_date, "time": r.start_time, "division": r.division, "field": r.field_name, "details": f"Allowed days: {', '.join(allowed_days)}"})
            if allowed_times and r.start_time not in allowed_times:
                rows.append({"severity": "Low", "type": "Unusual start time", "date": r.game_date, "time": r.start_time, "division": r.division, "field": r.field_name, "details": f"Allowed times: {', '.join(allowed_times)}"})
    rows.extend(chowhut_rule_violations().to_dict("records"))
    return pd.DataFrame(rows)


def chowhut_rule_violations() -> pd.DataFrame:
    allow_override = get_setting("allow_chowhut_when_child_not_playing", "0") == "1"
    if allow_override:
        return pd.DataFrame(columns=["severity", "type", "date", "time", "division", "field", "details"])
    assigns = shift_assignments_df()
    rules = rules_df().set_index("division") if not rules_df().empty else pd.DataFrame()
    games = q("SELECT * FROM games")
    rows = []
    if assigns.empty or games.empty or rules.empty:
        return pd.DataFrame(columns=["severity", "type", "date", "time", "division", "field", "details"])
    for _, a in assigns.dropna(subset=["family_id"]).iterrows():
        division = a.division
        if division not in rules.index:
            continue
        watch_field = rules.loc[division, "watch_field"]
        day_games = games[(games.game_date == a.shift_date) & (games.division == division) & (games.field_name == watch_field)]
        team_games = day_games[(day_games.home_team_number == a.team_number) | (day_games.away_team_number == a.team_number)]
        if team_games.empty:
            rows.append({"severity": "High", "type": "Chowhut watch-field rule", "date": a.shift_date, "time": f"{a.shift_start}-{a.shift_end}", "division": division, "field": watch_field, "details": f"{a.parent_name} is assigned, but child team {int(a.team_number)} is not playing on {watch_field}."})
    return pd.DataFrame(rows)


def eligible_families_for_shift(shift: sqlite3.Row) -> pd.DataFrame:
    rules = rules_df().set_index("division")
    games = q("SELECT * FROM games WHERE game_date=?", (shift["shift_date"],))
    fam = families_df()
    if fam.empty or games.empty:
        return pd.DataFrame()
    eligible_rows = []
    allow_override = get_setting("allow_chowhut_when_child_not_playing", "0") == "1"
    skip_coach_families = get_setting("avoid_coach_families_chowhut", "0") == "1"
    for _, family in fam[fam.exempt == 0].iterrows():
        if skip_coach_families and is_coach_family_row(family):
            continue
        div = family.division
        if div not in rules.index:
            continue
        watch_field = rules.loc[div, "watch_field"]
        match = games[(games.division == div) & (games.field_name == watch_field) & ((games.home_team_number == family.team_number) | (games.away_team_number == family.team_number))]
        if not match.empty or allow_override:
            duty_count = scalar("SELECT COUNT(*) FROM chowhut_assignments WHERE family_id=?", (int(family.id),)) or 0
            team_count = scalar("SELECT COUNT(*) FROM chowhut_assignments WHERE assigned_team_division=? AND assigned_team_number=?", (div, int(family.team_number))) or 0
            row = family.to_dict()
            row["watch_field"] = watch_field
            row["child_game_on_watch_field"] = "Yes" if not match.empty else "Override"
            row["current_family_duties"] = duty_count
            row["current_team_duties"] = team_count
            eligible_rows.append(row)
    return pd.DataFrame(eligible_rows).sort_values(["current_family_duties", "current_team_duties", "division", "team_number", "parent_name"]) if eligible_rows else pd.DataFrame()


def auto_assign_chowhut() -> int:
    with connect() as con:
        shifts = con.execute("SELECT * FROM chowhut_shifts ORDER BY shift_date, shift_start").fetchall()
        made = 0
        for shift in shifts:
            existing = con.execute("SELECT COUNT(*) FROM chowhut_assignments WHERE shift_id=?", (shift["id"],)).fetchone()[0]
            needed = max(0, int(shift["required_count"] or 1) - existing)
            if needed <= 0:
                continue
            eligible = eligible_families_for_shift(shift)
            if eligible.empty:
                continue
            already_ids = set(pd.read_sql_query("SELECT family_id FROM chowhut_assignments WHERE shift_id=?", con, params=(shift["id"],))["family_id"].tolist())
            for _, fam in eligible.iterrows():
                if int(fam.id) in already_ids:
                    continue
                con.execute(
                    """
                    INSERT OR IGNORE INTO chowhut_assignments(shift_id, family_id, assigned_team_division, assigned_team_number)
                    VALUES (?, ?, ?, ?)
                    """,
                    (shift["id"], int(fam.id), fam.division, int(fam.team_number)),
                )
                made += 1
                needed -= 1
                if needed <= 0:
                    break
        con.commit()
    return made


def generate_default_chowhut_shifts() -> int:
    games = q("SELECT DISTINCT game_date, weekday FROM games ORDER BY game_date")
    if games.empty:
        return 0
    made = 0
    with connect() as con:
        for _, r in games.iterrows():
            if r.weekday == "Saturday":
                slots = [("9:30 AM", "12:00 PM", "Saturday early"), ("11:30 AM", "2:00 PM", "Saturday late")]
            elif r.weekday in ["Monday", "Tuesday", "Wednesday", "Thursday"]:
                slots = [("5:15 PM", "Close", "Weeknight")]
            else:
                slots = []
            for start, end, label in slots:
                cur = con.execute("SELECT id FROM chowhut_shifts WHERE shift_date=? AND shift_start=?", (r.game_date, start)).fetchone()
                if not cur:
                    con.execute("INSERT INTO chowhut_shifts(shift_date, shift_start, shift_end, label, required_count) VALUES (?, ?, ?, ?, 1)", (r.game_date, start, end, label))
                    made += 1
        con.commit()
    return made


def _time_to_minutes(value: str):
    """Best-effort time parser for schedule labels like 6:00 PM, 12:30 PM, 15:00, or Close."""
    if value is None:
        return None
    raw = str(value).strip()
    if not raw or raw.lower() in {"close", "tbd", "nan", "none"}:
        return None
    for fmt in ("%I:%M %p", "%I %p", "%H:%M", "%H"):
        try:
            dt = datetime.strptime(raw.upper(), fmt)
            return dt.hour * 60 + dt.minute
        except ValueError:
            pass
    return None


def _game_in_chow_shift(start_time: str, shift_start: str, shift_end: str) -> bool:
    """Return True when a game start likely falls during a chowhut shift."""
    game_min = _time_to_minutes(start_time)
    start_min = _time_to_minutes(shift_start)
    end_min = _time_to_minutes(shift_end)
    if game_min is None:
        return True
    if start_min is None and end_min is None:
        return True
    if start_min is not None and game_min < start_min:
        return False
    if end_min is not None and game_min > end_min:
        return False
    return True


def chowhut_assignment_verification_df() -> pd.DataFrame:
    """Build a human-checkable table linking chowhut assignments to the assigned team's game(s)."""
    assignments = shift_assignments_df()
    games = q("SELECT * FROM games ORDER BY game_date, start_time, field_name")
    teams = teams_df()
    rules = rules_df().set_index("division") if not rules_df().empty else pd.DataFrame()
    if assignments.empty:
        return pd.DataFrame(columns=[
            "coverage", "shift_date", "shift_time", "assigned_team", "assigned_family", "watch_field",
            "child_team_game", "all_games_during_shift", "verify"
        ])

    team_name_lookup = {}
    if not teams.empty:
        for _, t in teams.iterrows():
            team_name_lookup[(t.division, int(t.team_number))] = t.team_name

    rows = []
    for _, a in assignments.iterrows():
        assigned = pd.notna(a.get("assignment_id")) if hasattr(a, "get") else False
        div = a.get("division") if assigned else None
        team_num = int(a.team_number) if assigned and pd.notna(a.get("team_number")) else None
        watch_field = ""
        if div and div in rules.index:
            watch_field = str(rules.loc[div, "watch_field"] or "")

        day_games = games[games["game_date"].astype(str) == str(a.shift_date)] if not games.empty else pd.DataFrame()
        during_shift = pd.DataFrame()
        if not day_games.empty:
            during_shift = day_games[day_games.apply(lambda g: _game_in_chow_shift(str(g.start_time), str(a.shift_start), str(a.shift_end)), axis=1)]

        child_games = pd.DataFrame()
        if assigned and div and team_num is not None and not day_games.empty:
            child_games = day_games[(day_games.division == div) & ((day_games.home_team_number == team_num) | (day_games.away_team_number == team_num))]
            if watch_field:
                child_games = child_games[child_games.field_name == watch_field]
            # Keep the watch-field rule strict, but still show same-day team games if none are on watch field.
            if child_games.empty:
                fallback = day_games[(day_games.division == div) & ((day_games.home_team_number == team_num) | (day_games.away_team_number == team_num))]
                child_games = fallback

        def fmt_game(g):
            home = team_name_lookup.get((g.division, int(g.home_team_number)), f"Team {int(g.home_team_number)}")
            away = team_name_lookup.get((g.division, int(g.away_team_number)), f"Team {int(g.away_team_number)}")
            return f"{g.start_time} | {g.field_name} | {g.division}: {home} vs {away}"

        child_text = ""
        if not child_games.empty:
            child_text = " ; ".join(child_games.apply(fmt_game, axis=1).tolist())

        during_text = ""
        if not during_shift.empty:
            during_text = " ; ".join(during_shift.apply(fmt_game, axis=1).tolist())

        assigned_team_name = "Unassigned"
        if assigned and div and team_num is not None:
            assigned_team_name = f"{div} Team {team_num}"
            if pd.notna(a.get("team_name")):
                assigned_team_name += f" — {a.team_name}"

        if not assigned:
            verify = "Open shift — assign a family/team"
            coverage = "Open"
        elif child_text and (not watch_field or watch_field in child_text):
            verify = "Looks right"
            coverage = "Assigned"
        elif child_text:
            verify = "Review — team plays, but not on watch field"
            coverage = "Needs review"
        else:
            verify = "Review — no matching team game found"
            coverage = "Needs review"

        rows.append({
            "coverage": coverage,
            "shift_id": a.get("shift_id"),
            "assignment_id": a.get("assignment_id"),
            "shift_date": a.shift_date,
            "shift_time": f"{a.shift_start}-{a.shift_end}",
            "shift_label": a.get("shift_label"),
            "assigned_team": assigned_team_name,
            "assigned_family": a.get("parent_name") if assigned else "",
            "player": a.get("player_name") if assigned else "",
            "watch_field": watch_field,
            "child_team_game": child_text,
            "all_games_during_shift": during_text,
            "verify": verify,
            "coach_confirmed": a.get("confirmed_by_coach") if assigned else "",
            "admin_confirmed": a.get("confirmed_by_admin") if assigned else "",
        })
    return pd.DataFrame(rows)


def save_edited_table(table: str, df: pd.DataFrame, id_col: str = "id") -> None:
    with connect() as con:
        existing = pd.read_sql_query(f"SELECT * FROM {table}", con)
        columns = [c for c in df.columns if c in existing.columns]
        for _, r in df.iterrows():
            row = {c: r[c] for c in columns if c != id_col}
            if id_col in df.columns and pd.notna(r.get(id_col)):
                setters = ", ".join([f"{c}=?" for c in row.keys()])
                con.execute(f"UPDATE {table} SET {setters} WHERE {id_col}=?", tuple(row.values()) + (int(r[id_col]),))
            else:
                keys = list(row.keys())
                con.execute(f"INSERT INTO {table}({', '.join(keys)}) VALUES ({', '.join(['?']*len(keys))})", tuple(row.values()))
        con.commit()


def role_pages(role: str) -> list[str]:
    if role == "Parents":
        return ["ChowHut Trader"]
    if role == "Coaches":
        return ["Roster List", "Field Availability", "Contacts"]
    return [
        "Dashboard",
        "Admin Panel",
        "Season Scheduler",
        "Conflict Checker",
        "Chowhut Admin",
        "Roster List",
        "ChowHut Trader",
        "Field Availability Settings",
        "Coach Contacts",
        "Data Export",
    ]


def role_landing() -> None:
    # Hide the sidebar until someone chooses an access area.
    st.markdown(
        """
        <style>
            [data-testid="stSidebar"] {display: none;}
            .main .block-container {max-width: 1220px; padding-top: 2.4rem;}
            .hfl-hero {
                text-align: center;
                padding: 42px 28px 32px 28px;
                margin: 0 auto 26px auto;
                border: 1px solid rgba(255, 211, 0, 0.28);
                border-radius: 38px;
                background:
                    radial-gradient(circle at 12% 5%, rgba(255, 211, 0, 0.22), transparent 24%),
                    radial-gradient(circle at 88% 18%, rgba(255, 211, 0, 0.12), transparent 24%),
                    linear-gradient(135deg, rgba(24, 28, 40, 0.98), rgba(8, 10, 16, 0.98) 58%, rgba(3, 5, 9, 1));
                box-shadow:
                    0 28px 70px rgba(0,0,0,.42),
                    inset 0 1px 0 rgba(255,255,255,.08),
                    inset 0 -1px 0 rgba(255,211,0,.16);
                position: relative;
                overflow: hidden;
            }
            .hfl-hero::after {
                content: "";
                position: absolute;
                left: 50%;
                bottom: 24px;
                transform: translateX(-50%);
                width: 220px;
                height: 4px;
                border-radius: 999px;
                background: linear-gradient(90deg, transparent, #ffd300, transparent);
                opacity: .9;
            }
            .hfl-hero h1 {
                margin: 0;
                font-size: clamp(3.2rem, 6vw, 5.7rem);
                line-height: .94;
                font-weight: 1000;
                letter-spacing: -0.075em;
                color: #ffffff;
                text-shadow: 0 8px 34px rgba(0,0,0,.42);
            }
            .hfl-hero .accent { color: #ffd300; }
            .hfl-hero p {
                margin: 18px auto 14px auto;
                max-width: 760px;
                color: rgba(248,250,252,.82);
                font-size: 1.15rem;
                line-height: 1.45;
            }
            .landing-card-note {
                margin: 12px 4px 0 4px;
                padding: 0 10px;
                text-align: center;
                color: rgba(248,250,252,.76);
                font-size: 1.02rem;
                line-height: 1.35;
                font-weight: 650;
            }
            div[data-testid="stButton"] > button,
            button[data-testid="baseButton-secondary"] {
                min-height: 122px !important;
                height: 122px !important;
                padding: 18px 20px !important;
                border-radius: 34px !important;
                border: 1px solid rgba(255, 211, 0, 0.46) !important;
                background:
                    linear-gradient(112deg, rgba(255,211,0,.24) 0%, rgba(255,211,0,.07) 30%, transparent 31%),
                    radial-gradient(circle at 84% 16%, rgba(255, 211, 0, 0.36), transparent 24%),
                    linear-gradient(150deg, #22283a 0%, #121824 50%, #05070c 100%) !important;
                color: #ffffff !important;
                box-shadow:
                    inset 0 1px 0 rgba(255,255,255,.15),
                    inset 0 -26px 48px rgba(0,0,0,.22),
                    0 18px 40px rgba(0,0,0,.38),
                    0 0 0 1px rgba(255,211,0,.08),
                    0 0 34px rgba(255,211,0,.06) !important;
                position: relative !important;
                overflow: hidden !important;
                transition: transform .16s ease, border-color .16s ease, box-shadow .16s ease, background .16s ease !important;
            }
            div[data-testid="stButton"] > button p,
            div[data-testid="stButton"] > button span,
            div[data-testid="stButton"] > button div,
            div[data-testid="stButton"] > button div[data-testid="stMarkdownContainer"],
            div[data-testid="stButton"] > button div[data-testid="stMarkdownContainer"] p,
            button[data-testid="baseButton-secondary"] p,
            button[data-testid="baseButton-secondary"] span,
            button[data-testid="baseButton-secondary"] div {
                font-size: clamp(2.65rem, 3.6vw, 4.05rem) !important;
                font-weight: 1000 !important;
                line-height: .92 !important;
                letter-spacing: -0.055em !important;
                color: #ffffff !important;
                text-transform: uppercase !important;
                text-shadow: 0 4px 18px rgba(0,0,0,.55) !important;
            }
            div[data-testid="stButton"] > button::before {
                content: "";
                position: absolute;
                left: 22px;
                top: 22px;
                width: 13px;
                height: 13px;
                border-radius: 999px;
                background: #ffd300;
                box-shadow: 0 0 26px rgba(255, 211, 0, .8);
            }
            div[data-testid="stButton"] > button::after {
                content: "";
                position: absolute;
                right: 18px;
                bottom: 18px;
                width: 58px;
                height: 4px;
                border-radius: 999px;
                background: linear-gradient(90deg, rgba(255,211,0,0), rgba(255,211,0,.95));
                opacity: .85;
            }
            div[data-testid="stButton"] > button:hover,
            button[data-testid="baseButton-secondary"]:hover {
                border-color: rgba(255, 211, 0, .98) !important;
                transform: translateY(-3px) !important;
                background:
                    linear-gradient(112deg, rgba(255,211,0,.32) 0%, rgba(255,211,0,.10) 30%, transparent 31%),
                    radial-gradient(circle at 84% 16%, rgba(255, 211, 0, 0.46), transparent 24%),
                    linear-gradient(150deg, #293149 0%, #141b29 50%, #07090f 100%) !important;
                box-shadow:
                    inset 0 1px 0 rgba(255,255,255,.18),
                    inset 0 -26px 48px rgba(0,0,0,.20),
                    0 26px 58px rgba(0,0,0,.48),
                    0 0 0 2px rgba(255,211,0,.18),
                    0 0 42px rgba(255,211,0,.17) !important;
            }
            div[data-testid="stButton"] > button:hover p,
            div[data-testid="stButton"] > button:hover span,
            div[data-testid="stButton"] > button:hover div {
                color: #ffd300 !important;
            }
            div[data-testid="stButton"] > button:active {
                transform: translateY(0) scale(.99) !important;
            }
        </style>
        <div class="hfl-hero">
            <h1><span class="accent">HFLMYB</span> Portal</h1>
            <p>Choose your access area. The menu will open with only the tools for that group.</p>
        </div>
        """,
        unsafe_allow_html=True,
    )
    c1, c2, c3 = st.columns(3, gap="large")
    with c1:
        if st.button("Parents", use_container_width=True, key="landing_parents"):
            st.session_state["access_area"] = "Parents"
            st.session_state["selected_page"] = "ChowHut Trader"
            st.rerun()
        st.markdown('<div class="landing-card-note">Trade chowhut shifts and view family assignments.</div>', unsafe_allow_html=True)
    with c2:
        if st.button("Coaches", use_container_width=True, key="landing_coaches"):
            st.session_state["access_area"] = "Coaches"
            st.session_state["selected_page"] = "Roster List"
            st.rerun()
        st.markdown('<div class="landing-card-note">View rosters and request field time.</div>', unsafe_allow_html=True)
    with c3:
        if st.button("Board", use_container_width=True, key="landing_board"):
            st.session_state["access_area"] = "Board"
            st.session_state["selected_page"] = "Dashboard"
            st.rerun()
        st.markdown('<div class="landing-card-note">Manage schedules, chowhut, exports, and settings.</div>', unsafe_allow_html=True)

def sidebar() -> str:
    st.sidebar.title("HFLMYB Portal")
    role = st.session_state.get("access_area", "Board")
    pages = role_pages(role)

    st.sidebar.markdown(f"### {role} menu")
    if st.sidebar.button("Return to Main", use_container_width=True):
        st.session_state.pop("access_area", None)
        st.session_state.pop("selected_page", None)
        st.rerun()

    current_page = st.session_state.get("selected_page", pages[0])
    if current_page not in pages:
        current_page = pages[0]
    page = st.sidebar.radio("Go to", pages, index=pages.index(current_page))
    st.session_state["selected_page"] = page
    st.sidebar.caption(f"Mode: {role}")
    st.sidebar.caption(f"Database: {DB_PATH.name}")
    return page


def page_dashboard():
    st.title("League Dashboard")
    games = games_df()
    fam = families_df()
    assigns = shift_assignments_df()
    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Games", len(games))
    c2.metric("Families", len(fam))
    c3.metric("Chowhut shifts", scalar("SELECT COUNT(*) FROM chowhut_shifts") or 0)
    c4.metric("Assignments", scalar("SELECT COUNT(*) FROM chowhut_assignments") or 0)
    if not games.empty:
        st.subheader("Games by division")
        fig = px.histogram(games, x="division", color="division")
        st.plotly_chart(fig, use_container_width=True)
        st.subheader("Field usage")
        field_counts = games.groupby("field_name").size().reset_index(name="games")
        st.plotly_chart(px.bar(field_counts, x="field_name", y="games"), use_container_width=True)
        st.subheader("Team balance")
        balance_rows = []
        for div in games.division.unique():
            d = games[games.division == div]
            teams = sorted(set(d.home_team_number) | set(d.away_team_number))
            for team in teams:
                home = len(d[d.home_team_number == team])
                away = len(d[d.away_team_number == team])
                balance_rows.append({"division": div, "team": team, "home": home, "away": away, "total": home + away, "imbalance": abs(home - away)})
        st.dataframe(pd.DataFrame(balance_rows), use_container_width=True, hide_index=True)
    if not assigns.empty:
        st.subheader("Chowhut duty counts by team")
        duty = assigns.dropna(subset=["family_id"]).groupby(["division", "team_number", "team_name"]).size().reset_index(name="duties")
        st.dataframe(duty, use_container_width=True, hide_index=True)


def page_admin():
    st.title("Admin Setup")
    st.write("Simple setup first. Use buttons and toggles for the normal league settings. Open Advanced only when you need spreadsheet-style edits.")
    init_db()

    with st.container(border=True):
        st.subheader("1. Start here")
        st.caption("Use the built-in workbook, or upload a newer workbook before importing.")
        uploaded_workbook = st.file_uploader(
            "Optional: upload schedule workbook",
            type=["xlsx"],
            help="Upload the league workbook you want to import. If you skip this, the app uses the workbook packaged with the app.",
        )
        c1, c2, c3 = st.columns(3)
        if c1.button("Initialize / repair database", type="primary", use_container_width=True):
            init_db()
            st.success("Database ready.")
        if c2.button("Import workbook schedule", use_container_width=True):
            import_path = DEFAULT_WORKBOOK
            if uploaded_workbook is not None:
                import_path = APP_DIR / "data" / "uploaded_schedule.xlsx"
                import_path.parent.mkdir(exist_ok=True)
                import_path.write_bytes(uploaded_workbook.getvalue())
            if not import_path.exists():
                st.error("No workbook found. Upload an .xlsx file, then click Import workbook schedule again.")
            else:
                games, teams = import_workbook(import_path)
                if games == 0 and teams == 0:
                    st.warning("The import finished, but found 0 games and 0 teams. Check that the workbook has division tabs with DATE, GAME TIME, LOCATION, HOME TEAM, and AWAY TEAM columns.")
                else:
                    st.success(f"Imported {games} games and {teams} teams.")
        if c3.button("Restore recommended defaults", use_container_width=True):
            with connect() as con:
                for key, value in all_setting_defaults().items():
                    con.execute("INSERT INTO app_settings(key,value) VALUES(?,?) ON CONFLICT(key) DO UPDATE SET value=excluded.value", (key, value))
                for division, r in DEFAULT_DIVISION_RULES.items():
                    con.execute(
                        """
                        INSERT INTO division_rules
                        (division, target_games, allowed_fields, watch_field, allowed_days, allowed_times, min_rest_hours,
                         home_away_tolerance, required_chowhut_shifts_per_family, required_chowhut_shifts_per_team)
                        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                        ON CONFLICT(division) DO UPDATE SET
                        target_games=excluded.target_games, allowed_fields=excluded.allowed_fields, watch_field=excluded.watch_field,
                        allowed_days=excluded.allowed_days, allowed_times=excluded.allowed_times, min_rest_hours=excluded.min_rest_hours,
                        home_away_tolerance=excluded.home_away_tolerance,
                        required_chowhut_shifts_per_family=excluded.required_chowhut_shifts_per_family,
                        required_chowhut_shifts_per_team=excluded.required_chowhut_shifts_per_team
                        """,
                        (division, r["target_games"], r["allowed_fields"], r["watch_field"], r["allowed_days"], r["allowed_times"],
                         r["min_rest_hours"], r["home_away_tolerance"], r["required_chowhut_shifts_per_family"], r["required_chowhut_shifts_per_team"]),
                    )
                con.commit()
            st.success("Recommended defaults restored.")

    st.subheader("2. League-wide switches")
    st.caption("Use plain yes/no switches. Each switch has a ? hover explanation so admins know exactly what it controls.")

    with st.container(border=True):
        st.markdown("**League presets**")
        presets_df = list_presets()
        preset_names = presets_df["name"].tolist() if not presets_df.empty else []
        p1, p2 = st.columns([2, 1])
        preset_choice = p1.selectbox(
            "Apply saved preset",
            ["Choose a preset..."] + preset_names,
            help="A preset is a saved group of league-wide switches. Apply one to flip many settings at once, then fine-tune any switch below.",
        )
        if p2.button("Apply preset", type="primary", use_container_width=True, disabled=preset_choice == "Choose a preset..."):
            count = apply_preset_to_settings(preset_choice)
            st.success(f"Applied {preset_choice} preset ({count} switches changed or confirmed).")
            st.rerun()

        m1, m2, m3 = st.columns([2, 1, 1])
        delete_choice = m1.selectbox(
            "Delete preset",
            ["Choose a preset to delete..."] + preset_names,
            help="Deletes the selected preset from this app. Built-in presets can be restored with the restore button.",
        )
        confirm_delete = m2.checkbox("Confirm delete", help="Turn this on before deleting a preset so you do not remove one by accident.")
        if m3.button("Delete preset", use_container_width=True, disabled=(delete_choice == "Choose a preset to delete..." or not confirm_delete)):
            delete_preset(delete_choice)
            st.warning(f"Deleted preset: {delete_choice}")
            st.rerun()

        r1, r2 = st.columns([2, 1])
        r1.caption("Deleted or changed too much? Restore the original preset list in one click.")
        if r2.button("Restore default presets", use_container_width=True, help="Recreates the original built-in presets and removes any custom presets."):
            restore_default_presets()
            st.success("Default presets restored.")
            st.rerun()

    st.caption("League-wide switches below exclude chowhut and parent-trader rules. Those now live under Chowhut Admin, where the chowhut operator will expect them.")
    admin_setting_groups = [g for g in SETTING_GROUPS.keys() if g not in ["Chowhut", "ChowHut Trader"]]
    changed_settings = render_setting_toggle_group(admin_setting_groups, key_prefix="admin_toggle")

    with st.container(border=True):
        st.markdown("**Save switches and presets**")
        s1, s2, s3 = st.columns([1, 2, 1])
        if s1.button("Save all league switches", type="primary", use_container_width=True, help="Saves the switch positions currently shown on this page."):
            save_setting_payload(changed_settings)
            st.success("League switches saved.")
            st.rerun()

        preset_name = s2.text_input(
            "New or existing preset name",
            placeholder="Example: 2026 Regular Season",
            help="Name a custom preset. Use an existing preset name to overwrite it with the current switches.",
        )
        save_as_default = s3.checkbox(
            "Mark as default preset",
            help="Default presets appear with the built-in presets. This is only a label; it does not lock the preset.",
        )
        b1, b2 = st.columns([1, 2])
        if b1.button("Save current switches as preset", use_container_width=True, disabled=not preset_name.strip(), help="Captures the switch positions currently shown above as a reusable preset."):
            save_preset(preset_name, changed_settings, is_default=1 if save_as_default else 0)
            st.success(f"Saved preset: {preset_name.strip()}")
            st.rerun()
        b2.caption("Tip: adjust the switches first, then save them as a named preset. You can apply, delete, or restore presets from the preset box above.")

    st.subheader("3. Division setup")
    st.caption("Pick options from lists instead of typing comma-separated settings.")
    all_fields = q("SELECT field_name FROM fields ORDER BY field_name")
    field_options = all_fields.field_name.tolist() if not all_fields.empty else DEFAULT_FIELDS
    day_options = ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday"]
    time_options = ["6:00 PM", "9:00 AM", "9:30 AM", "10:30 AM", "12:00 PM", "12:30 PM", "1:30 PM"]
    rules = rules_df().set_index("division") if not rules_df().empty else pd.DataFrame()
    division_payload = {}
    for div in DIVISIONS:
        default = DEFAULT_DIVISION_RULES[div]
        row = rules.loc[div] if div in rules.index else pd.Series(default)
        with st.expander(div, expanded=False):
            c1, c2, c3 = st.columns(3)
            target_games = c1.number_input("Target games per team", min_value=1, max_value=40, value=int(row.get("target_games", default["target_games"])), key=f"target_{div}")
            family_quota = c2.number_input("Required shifts per family", min_value=0, max_value=10, value=int(row.get("required_chowhut_shifts_per_family", default["required_chowhut_shifts_per_family"])), key=f"famquota_{div}")
            team_quota = c3.number_input("Required shifts per team", min_value=0, max_value=20, value=int(row.get("required_chowhut_shifts_per_team", default["required_chowhut_shifts_per_team"])), key=f"teamquota_{div}")
            allowed_fields = st.multiselect("Allowed fields", field_options, default=[x for x in split_csv(row.get("allowed_fields", default["allowed_fields"])) if x in field_options], key=f"fields_{div}")
            watch_default = row.get("watch_field", default["watch_field"])
            watch_choices = allowed_fields or field_options
            watch_index = watch_choices.index(watch_default) if watch_default in watch_choices else 0
            watch_field = st.selectbox("Parent watch field for chowhut eligibility", watch_choices, index=watch_index, key=f"watch_{div}")
            allowed_days = st.multiselect("Allowed game days", day_options, default=[x for x in split_csv(row.get("allowed_days", default["allowed_days"])) if x in day_options], key=f"days_{div}")
            allowed_times = st.multiselect("Allowed start times", time_options, default=[x for x in split_csv(row.get("allowed_times", default["allowed_times"])) if x in time_options], key=f"times_{div}")
            c4, c5 = st.columns(2)
            rest_hours = c4.number_input("Minimum rest hours", min_value=0, max_value=168, value=int(row.get("min_rest_hours", default["min_rest_hours"])), key=f"rest_{div}")
            ha_tol = c5.number_input("Home/away tolerance", min_value=0, max_value=10, value=int(row.get("home_away_tolerance", default["home_away_tolerance"])), key=f"ha_{div}")
            division_payload[div] = (div, int(target_games), ",".join(allowed_fields), watch_field, ",".join(allowed_days), ",".join(allowed_times), int(rest_hours), int(ha_tol), int(family_quota), int(team_quota))
    if st.button("Save division setup", type="primary"):
        with connect() as con:
            for payload in division_payload.values():
                con.execute(
                    """
                    INSERT INTO division_rules VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                    ON CONFLICT(division) DO UPDATE SET
                    target_games=excluded.target_games, allowed_fields=excluded.allowed_fields, watch_field=excluded.watch_field,
                    allowed_days=excluded.allowed_days, allowed_times=excluded.allowed_times, min_rest_hours=excluded.min_rest_hours,
                    home_away_tolerance=excluded.home_away_tolerance,
                    required_chowhut_shifts_per_family=excluded.required_chowhut_shifts_per_family,
                    required_chowhut_shifts_per_team=excluded.required_chowhut_shifts_per_team
                    """,
                    payload,
                )
            con.commit()
        st.success("Division setup saved.")

    st.subheader("4. Fields")
    st.caption("Turn fields on or off. Keep inactive fields hidden from normal scheduling choices.")
    fields = q("SELECT * FROM fields ORDER BY field_name")
    if fields.empty:
        st.info("No fields yet. Initialize the database first.")
    else:
        field_changes = []
        for _, r in fields.iterrows():
            c1, c2 = st.columns([1, 3])
            active = c1.toggle(str(r.field_name), value=bool(r.active), key=f"field_active_{r.field_name}")
            notes = c2.text_input("Notes", value=str(r.notes or ""), key=f"field_notes_{r.field_name}", label_visibility="collapsed")
            field_changes.append((int(active), notes, r.field_name))
        if st.button("Save field switches"):
            with connect() as con:
                con.executemany("UPDATE fields SET active=?, notes=? WHERE field_name=?", field_changes)
                con.commit()
            st.success("Fields saved.")

    st.subheader("5. Teams")
    st.caption("Compact team setup. Use Coach Contacts for the larger contact list.")
    team_div = st.selectbox("Division", DIVISIONS, key="team_div_edit")
    teams = teams_df()
    shown = teams[teams.division == team_div].copy() if not teams.empty else pd.DataFrame(columns=["id", "division", "team_number", "team_name", "coach_name", "coach_email", "coach_code", "grade_band", "age_group"])
    shown["division"] = shown.get("division", team_div)
    compact_cols = ["id", "team_number", "team_name", "coach_name", "coach_email", "grade_band", "age_group"]
    shown = shown[[c for c in compact_cols if c in shown.columns]].copy()
    rename_map = {
        "team_number": "#",
        "team_name": "Team",
        "coach_name": "Coach",
        "coach_email": "Email",
        "grade_band": "Grade",
        "age_group": "Age",
    }
    display_full = shown.rename(columns=rename_map)
    team_column_labels = ["#", "Team", "Coach", "Email", "Grade", "Age"]
    if "team_columns_to_show" not in st.session_state:
        st.session_state["team_columns_to_show"] = team_column_labels.copy()

    st.markdown("**Table columns**")
    c_cols, c_all, c_core = st.columns([5, 1, 1])
    selected_team_cols = c_cols.multiselect(
        "Columns to show for every division",
        team_column_labels,
        default=st.session_state["team_columns_to_show"],
        key="team_columns_to_show",
        help="These column choices stay the same when you switch between Majors, Minors, Intermediate, and T-Ball.",
    )
    if c_all.button("Show all", key="show_all_team_columns"):
        st.session_state["team_columns_to_show"] = team_column_labels.copy()
        st.rerun()
    if c_core.button("Core only", key="core_team_columns"):
        st.session_state["team_columns_to_show"] = ["#", "Team", "Coach", "Email"]
        st.rerun()
    if not selected_team_cols:
        st.warning("Pick at least one column to show. Showing # and Team for now.")
        selected_team_cols = ["#", "Team"]

    display_cols = ["id"] + [c for c in selected_team_cols if c in display_full.columns]
    display = display_full[display_cols].copy()
    edited_display = st.data_editor(
        display,
        num_rows="dynamic",
        use_container_width=True,
        key="simple_teams_editor",
        disabled=["id"],
        column_config={
            "id": st.column_config.NumberColumn("id", width="small", disabled=True),
            "#": st.column_config.NumberColumn("#", width="small", min_value=1, max_value=99),
            "Team": st.column_config.TextColumn("Team", width="medium"),
            "Coach": st.column_config.TextColumn("Coach", width="medium"),
            "Email": st.column_config.TextColumn("Email", width="medium"),
            "Grade": st.column_config.TextColumn("Grade", width="small"),
            "Age": st.column_config.TextColumn("Age", width="small"),
        },
        hide_index=True,
    )
    if st.button("Save teams"):
        reverse_map = {v: k for k, v in rename_map.items()}
        edited_teams = edited_display.rename(columns=reverse_map)
        edited_teams["division"] = team_div
        if "coach_code" not in edited_teams.columns:
            edited_teams["coach_code"] = ""
        save_edited_table("teams", edited_teams)
        st.success("Teams saved.")

    st.subheader("6. Non-baseball events")
    st.caption("Add school functions, concerts, tests, graduations, and other events before you build the schedule. Use grades/ages so the warning only applies to affected teams.")
    grade_options = ["Pre-K", "K", "1", "2", "3", "4", "5", "6", "7", "8", "9", "10", "11", "12"]
    age_options = [str(x) for x in range(4, 19)]
    with st.container(border=True):
        c1, c2, c3 = st.columns(3)
        event_name = c1.text_input("Event name", key="event_name_new")
        event_date = c2.date_input("Start date", value=date.today(), key="event_date_new")
        event_end = c3.date_input("End date", value=date.today(), key="event_end_new")
        c4, c5, c6 = st.columns(3)
        event_type = c4.selectbox("Type", ["School", "Community", "League", "Weather", "Other"], key="event_type_new")
        blocks_games = c5.toggle("Blocks affected games", value=True, key="event_blocks_games")
        blocks_practices = c6.toggle("Blocks affected practices", value=True, key="event_blocks_practices")
        affected_divs = st.multiselect("Affected divisions", DIVISIONS, help="Leave blank if the event only uses grade/age filters.", key="event_divs_new")
        affected_grades = st.multiselect("Affected grades", grade_options, key="event_grades_new")
        affected_ages = st.multiselect("Affected ages", age_options, key="event_ages_new")
        event_notes = st.text_area("Notes", key="event_notes_new")
        if st.button("Add non-baseball event", type="primary"):
            if not event_name:
                st.error("Add an event name first.")
            else:
                with connect() as con:
                    con.execute(
                        """
                        INSERT INTO calendar_events(event_date, end_date, event_name, event_type, blocks_games, blocks_practices,
                                                    affected_divisions, affected_grades, affected_ages, notes, active)
                        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 1)
                        """,
                        (event_date.isoformat(), event_end.isoformat(), event_name, event_type, int(blocks_games), int(blocks_practices),
                         ",".join(affected_divs), ",".join(affected_grades), ",".join(affected_ages), event_notes),
                    )
                    con.commit()
                st.success("Event added.")
    events = q("SELECT * FROM calendar_events ORDER BY event_date, event_name")
    if events.empty:
        st.info("No non-baseball events yet.")
    else:
        edited_events = st.data_editor(events, num_rows="dynamic", use_container_width=True, key="events_editor")
        if st.button("Save non-baseball events"):
            save_edited_table("calendar_events", edited_events)
            st.success("Events saved.")


    st.subheader("7. Data cleanup")
    st.caption("Remove data by section when you want to re-import, rebuild, or test a clean setup. Each action requires its own confirmation checkbox.")
    counts = cleanup_counts()
    count_cols = st.columns(5)
    for i, (name, count) in enumerate(counts.items()):
        count_cols[i % 5].metric(name, count)

    with st.expander("Schedule data", expanded=False):
        c1, c2 = st.columns(2)
        with c1:
            data_cleanup_button(
                "Remove all games",
                "games",
                "Clears the game schedule only. Teams, fields, families, chowhut shifts, and settings stay in place.",
                "I understand this removes every game.",
            )
        with c2:
            data_cleanup_button(
                "Remove all practice requests",
                "practices",
                "Clears coach practice requests and approvals. Game schedules stay in place.",
                "I understand this removes every practice request.",
            )

    with st.expander("Teams, coaches, and field setup", expanded=False):
        c1, c2, c3 = st.columns(3)
        with c1:
            data_cleanup_button(
                "Remove all teams / coaches",
                "teams",
                "Clears teams and coach contact rows. Games remain, but coach/team names may no longer match until you re-import or re-enter teams.",
                "I understand this removes every team and coach row.",
            )
        with c2:
            data_cleanup_button(
                "Reset fields",
                "fields_reset",
                "Restores the recommended field list and active field settings.",
                "I understand this resets field setup.",
            )
        with c3:
            data_cleanup_button(
                "Reset division setup",
                "division_rules_reset",
                "Restores division fields, days, times, game targets, and chowhut quotas to recommended defaults.",
                "I understand this resets all division setup.",
            )

    with st.expander("Chowhut and families", expanded=False):
        c1, c2 = st.columns(2)
        with c1:
            data_cleanup_button(
                "Remove chowhut shifts / assignments",
                "chowhut",
                "Clears chowhut shifts, assignments, and trade requests. Family records stay in place.",
                "I understand this removes chowhut shifts and assignments.",
            )
        with c2:
            data_cleanup_button(
                "Remove family roster",
                "families",
                "Clears families, parent contact rows, chowhut assignments, and trades tied to those families.",
                "I understand this removes every family and related assignment.",
            )

    with st.expander("Events, switches, and presets", expanded=False):
        c1, c2, c3 = st.columns(3)
        with c1:
            data_cleanup_button(
                "Remove non-baseball events",
                "events",
                "Clears school, community, weather, and warning events.",
                "I understand this removes every non-baseball event.",
            )
        with c2:
            data_cleanup_button(
                "Reset league switches",
                "switches_reset",
                "Restores every league-wide switch to the recommended default setting.",
                "I understand this resets every switch.",
            )
        with c3:
            data_cleanup_button(
                "Restore built-in presets",
                "presets_reset",
                "Recreates the original built-in presets. This also removes custom presets.",
                "I understand this restores presets and removes custom ones.",
            )
        c4, _ = st.columns([1, 2])
        with c4:
            data_cleanup_button(
                "Remove all presets",
                "presets_clear",
                "Deletes every preset. You can restore the built-in presets afterward.",
                "I understand this removes every preset.",
            )

    with st.expander("Full reset", expanded=False):
        st.warning("This is the big reset for testing. It clears league data and restores settings, fields, division rules, and built-in presets.")
        data_cleanup_button(
            "Full clean reset",
            "all_user_data",
            "Removes schedule, teams, families, chowhut, events, and practices, then restores defaults for settings, fields, division rules, and presets.",
            "I understand this performs a full clean reset.",
            button_type="primary",
        )

    with st.expander("Advanced spreadsheet-style editors", expanded=False):
        st.warning("Use these only when you need direct table access.")
        st.write("Global settings")
        settings = q("SELECT * FROM app_settings ORDER BY key")
        edited = st.data_editor(settings, num_rows="dynamic", use_container_width=True, key="settings_editor_advanced")
        if st.button("Save advanced global settings"):
            for _, r in edited.iterrows():
                if r.key:
                    set_setting(str(r.key), str(r.value))
            st.success("Advanced settings saved.")
        st.write("Raw division rules")
        raw_rules = rules_df()
        edited_rules = st.data_editor(raw_rules, num_rows="dynamic", use_container_width=True, key="rules_editor_advanced")
        if st.button("Save raw division rules"):
            with connect() as con:
                for _, r in edited_rules.iterrows():
                    con.execute(
                        """
                        INSERT INTO division_rules VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                        ON CONFLICT(division) DO UPDATE SET
                        target_games=excluded.target_games, allowed_fields=excluded.allowed_fields, watch_field=excluded.watch_field,
                        allowed_days=excluded.allowed_days, allowed_times=excluded.allowed_times, min_rest_hours=excluded.min_rest_hours,
                        home_away_tolerance=excluded.home_away_tolerance,
                        required_chowhut_shifts_per_family=excluded.required_chowhut_shifts_per_family,
                        required_chowhut_shifts_per_team=excluded.required_chowhut_shifts_per_team
                        """,
                        tuple(r[c] for c in raw_rules.columns),
                    )
                con.commit()
            st.success("Raw division rules saved.")

def games_with_team_details() -> pd.DataFrame:
    games = games_df()
    teams = teams_df()
    if games.empty:
        return games
    if teams.empty:
        games["home_team"] = games["home_team_number"].astype(str)
        games["away_team"] = games["away_team_number"].astype(str)
        games["home_coach"] = ""
        games["away_coach"] = ""
        games["home_coach_email"] = ""
        games["away_coach_email"] = ""
        return games
    team_cols = ["division", "team_number", "team_name", "coach_name", "coach_email"]
    for c in team_cols:
        if c not in teams.columns:
            teams[c] = ""
    home = teams[team_cols].rename(columns={
        "team_number": "home_team_number",
        "team_name": "home_team",
        "coach_name": "home_coach",
        "coach_email": "home_coach_email",
    })
    away = teams[team_cols].rename(columns={
        "team_number": "away_team_number",
        "team_name": "away_team",
        "coach_name": "away_coach",
        "coach_email": "away_coach_email",
    })
    out = games.merge(home, on=["division", "home_team_number"], how="left")
    out = out.merge(away, on=["division", "away_team_number"], how="left")
    out["home_team"] = out["home_team"].fillna(out["home_team_number"].astype(str))
    out["away_team"] = out["away_team"].fillna(out["away_team_number"].astype(str))
    out["home_coach"] = out["home_coach"].fillna("")
    out["away_coach"] = out["away_coach"].fillna("")
    out["home_coach_email"] = out["home_coach_email"].fillna("")
    out["away_coach_email"] = out["away_coach_email"].fillna("")
    return out



def get_division_rule(division: str) -> dict:
    df = q("SELECT * FROM division_rules WHERE division=?", (division,))
    if df.empty:
        return {}
    return df.iloc[0].to_dict()


def upsert_division_team_names(division: str, team_names: list[str]) -> None:
    """Save a simple team-name list for a division while preserving existing coach/contact fields.

    Blank rows are removed first, then the remaining team names are saved in order.
    Existing coach/contact data stays attached to the same team number whenever possible.
    """
    cleaned = [str(x or "").strip() for x in team_names if str(x or "").strip()]
    with connect() as con:
        for idx, name in enumerate(cleaned, start=1):
            con.execute(
                """
                INSERT INTO teams(division, team_number, team_name)
                VALUES (?, ?, ?)
                ON CONFLICT(division, team_number) DO UPDATE SET team_name=excluded.team_name
                """,
                (division, idx, name),
            )
        # Remove leftover rows only after blanks have been compressed out of the saved list.
        # This lets admins lower the visible row count without accidentally deleting typed team names.
        con.execute("DELETE FROM teams WHERE division=? AND team_number>?", (division, len(cleaned)))
        con.commit()


def division_team_options(division: str) -> tuple[list[str], dict[str, int]]:
    teams = q("SELECT team_number, team_name FROM teams WHERE division=? ORDER BY team_number", (division,))
    if teams.empty:
        nums = list(range(1, 13))
        labels = [str(n) for n in nums]
        return labels, {str(n): n for n in nums}
    labels = []
    mapping = {}
    for _, r in teams.iterrows():
        n = int(r.team_number)
        name = str(r.team_name or f"Team {n}")
        label = f"{n} — {name}"
        labels.append(label)
        mapping[label] = n
    return labels, mapping


def _schedule_slots_for_range(division: str, start_day: date, end_day: date) -> list[dict]:
    rule = get_division_rule(division)
    allowed_days = split_csv(rule.get("allowed_days", "")) or ["Monday", "Tuesday", "Wednesday", "Thursday", "Saturday"]
    allowed_fields = split_csv(rule.get("allowed_fields", ""))
    if not allowed_fields:
        fields = q("SELECT field_name FROM fields WHERE active=1 ORDER BY field_name")
        allowed_fields = fields.field_name.tolist() if not fields.empty else ["Field 1"]
    allowed_times = split_csv(rule.get("allowed_times", "")) or ["6:00 PM"]
    slots = []
    current = start_day
    while current <= end_day:
        if current.strftime("%A") in allowed_days:
            for start_time in allowed_times:
                for field_name in allowed_fields:
                    slots.append({
                        "game_date": current,
                        "weekday": current.strftime("%A"),
                        "start_time": start_time,
                        "field_name": field_name,
                    })
        current += timedelta(days=1)
    return slots


def generate_division_schedule(division: str, start_day: date, end_day: date, clear_existing: bool = False, clear_scope: str = "generated", allow_doubleheaders: bool = False) -> tuple[int, list[str]]:
    """Create a simple generated round-robin schedule for one division using current division rules."""
    messages = []
    team_rows = q("SELECT team_number, team_name FROM teams WHERE division=? ORDER BY team_number", (division,))
    team_rows = team_rows[team_rows.team_name.astype(str).str.strip() != ""] if not team_rows.empty else team_rows
    if len(team_rows) < 2:
        return 0, ["Add at least two team names for this division first."]

    team_numbers = [int(x) for x in team_rows.team_number.tolist()]
    rule = get_division_rule(division)
    try:
        target_games = int(rule.get("target_games") or 0)
    except Exception:
        target_games = 0
    if target_games <= 0:
        target_games = max(1, len(team_numbers) - 1)

    slots = _schedule_slots_for_range(division, start_day, end_day)
    if not slots:
        return 0, ["No valid slots exist in that date range based on the division's allowed days, fields, and times."]

    with connect() as con:
        if clear_existing:
            if clear_scope == "all":
                con.execute("DELETE FROM games WHERE division=?", (division,))
            else:
                con.execute("DELETE FROM games WHERE division=? AND COALESCE(source, '') IN ('generated', '')", (division,))
            con.commit()

    existing = q("SELECT * FROM games")
    booked_field_times = set()
    booked_team_dates = set()
    if not existing.empty:
        for _, r in existing.iterrows():
            gdate = str(r.game_date)
            booked_field_times.add((gdate, str(r.start_time), str(r.field_name)))
            if str(r.division) == division:
                booked_team_dates.add((gdate, int(r.home_team_number)))
                booked_team_dates.add((gdate, int(r.away_team_number)))

    all_pairs = []
    for i, a in enumerate(team_numbers):
        for b in team_numbers[i + 1:]:
            all_pairs.append((a, b))
    game_counts = {n: 0 for n in team_numbers}
    matchup_counts = {tuple(sorted(p)): 0 for p in all_pairs}
    desired_total = len(team_numbers) * target_games // 2
    pair_plan = []
    safety = 0
    while len(pair_plan) < desired_total and safety < desired_total * max(10, len(all_pairs)):
        safety += 1
        ordered_pairs = sorted(all_pairs, key=lambda p: (matchup_counts[tuple(sorted(p))], game_counts[p[0]] + game_counts[p[1]]))
        added_this_pass = False
        for a, b in ordered_pairs:
            if len(pair_plan) >= desired_total:
                break
            if game_counts[a] >= target_games or game_counts[b] >= target_games:
                continue
            key = tuple(sorted((a, b)))
            if matchup_counts[key] % 2 == 0:
                home, away = a, b
            else:
                home, away = b, a
            pair_plan.append((home, away))
            game_counts[a] += 1
            game_counts[b] += 1
            matchup_counts[key] += 1
            added_this_pass = True
        if not added_this_pass:
            break

    inserted = 0
    unplaced = 0
    slot_index = 0
    rows_to_insert = []
    for home, away in pair_plan:
        placed = False
        while slot_index < len(slots):
            slot = slots[slot_index]
            slot_index += 1
            gdate = slot["game_date"].isoformat()
            field_key = (gdate, slot["start_time"], slot["field_name"])
            if field_key in booked_field_times:
                continue
            if not allow_doubleheaders and ((gdate, home) in booked_team_dates or (gdate, away) in booked_team_dates):
                continue
            booked_field_times.add(field_key)
            booked_team_dates.add((gdate, home))
            booked_team_dates.add((gdate, away))
            rows_to_insert.append((
                division, gdate, slot["weekday"], slot["start_time"], slot["field_name"],
                int(home), int(away), "Generated schedule", "scheduled", "generated"
            ))
            inserted += 1
            placed = True
            break
        if not placed:
            unplaced += 1

    if rows_to_insert:
        with connect() as con:
            con.executemany(
                """
                INSERT INTO games(division, game_date, weekday, start_time, field_name, home_team_number, away_team_number, label, status, source)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                rows_to_insert,
            )
            con.commit()
    if unplaced:
        messages.append(f"{unplaced} planned games could not fit into the available slots. Expand the date range or allow more fields/times.")
    messages.append(f"Created {inserted} games for {division}.")
    return inserted, messages


def render_division_schedule_builder(div: str) -> None:
    """Step-by-step division schedule builder for non-technical admins."""
    existing = q("SELECT team_number, team_name FROM teams WHERE division=? ORDER BY team_number", (div,))
    default_count = int(existing.team_number.max()) if not existing.empty else 4
    default_count = max(default_count, 2)
    rule = get_division_rule(div)
    default_rule = DEFAULT_DIVISION_RULES.get(div, {})
    all_fields = q("SELECT field_name FROM fields WHERE active=1 ORDER BY field_name")
    field_options = all_fields.field_name.tolist() if not all_fields.empty else DEFAULT_FIELDS
    day_options = ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday"]
    time_options = ["6:00 PM", "9:00 AM", "9:30 AM", "10:30 AM", "12:00 PM", "12:30 PM", "1:30 PM"]

    saved_fields = split_csv(rule.get("allowed_fields", default_rule.get("allowed_fields", "")))
    saved_days = split_csv(rule.get("allowed_days", default_rule.get("allowed_days", "")))
    saved_times = split_csv(rule.get("allowed_times", default_rule.get("allowed_times", "")))
    saved_fields = [x for x in saved_fields if x in field_options] or field_options[:1]
    saved_days = [x for x in saved_days if x in day_options] or ["Monday", "Wednesday", "Saturday"]
    saved_times = [x for x in saved_times if x in time_options] or ["6:00 PM"]

    existing_named = existing[existing.team_name.astype(str).str.strip() != ""] if not existing.empty and "team_name" in existing.columns else pd.DataFrame()
    games_count = int(q("SELECT COUNT(*) AS n FROM games WHERE division=?", (div,)).iloc[0].n)
    controls_ready = bool(saved_fields and saved_days and saved_times)
    default_snapshot = DEFAULT_DIVISION_RULES.get(div, {})
    using_defaults = (
        int(rule.get("target_games", default_snapshot.get("target_games", 0)) or 0) == int(default_snapshot.get("target_games", 0) or 0)
        and set(saved_fields) == set(split_csv(default_snapshot.get("allowed_fields", "")))
        and set(saved_days) == set(split_csv(default_snapshot.get("allowed_days", "")))
        and set(saved_times) == set(split_csv(default_snapshot.get("allowed_times", "")))
    )
    badge = "Using league defaults" if using_defaults else "Custom schedule settings active"

    st.caption("Work left to right. Each step contains only the controls needed for that part of the schedule.")

    # Clear, readable summary at the top of each division so a non-technical user can confirm what has been saved.
    summary_start = st.session_state.get(f"gen_start_{div}", date.today())
    summary_end = st.session_state.get(f"gen_end_{div}", date.today() + timedelta(days=45))
    summary_fields = st.session_state.get(f"step2_fields_{div}", saved_fields)
    summary_days = st.session_state.get(f"step2_days_{div}", saved_days)
    summary_times = st.session_state.get(f"step2_times_{div}", saved_times)
    summary_target = st.session_state.get(f"step2_target_{div}", int(rule.get("target_games", default_rule.get("target_games", 12)) or default_rule.get("target_games", 12)))
    st.markdown(
        f"""
        <div class="league-card" style="margin-top:10px; margin-bottom:16px;">
            <div style="font-size:1.1rem; font-weight:900; margin-bottom:8px; color:#f5f7fb;">Current setup summary</div>
            <div style="display:grid; grid-template-columns: repeat(4, minmax(0, 1fr)); gap:10px;">
                <div><b>Teams</b><br>{len(existing_named)} saved</div>
                <div><b>Fields</b><br>{html.escape(', '.join(summary_fields) if summary_fields else 'None selected')}</div>
                <div><b>Days</b><br>{html.escape(', '.join(summary_days) if summary_days else 'None selected')}</div>
                <div><b>Times</b><br>{html.escape(', '.join(summary_times) if summary_times else 'None selected')}</div>
            </div>
            <div style="margin-top:10px; color:#c7ccd8;">Target: <b>{summary_target}</b> games per team · Season: <b>{summary_start}</b> to <b>{summary_end}</b></div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    def save_division_controls_from_session() -> tuple[bool, str]:
        allowed_fields = st.session_state.get(f"step2_fields_{div}", saved_fields)
        allowed_days = st.session_state.get(f"step2_days_{div}", saved_days)
        allowed_times = st.session_state.get(f"step2_times_{div}", saved_times)
        if not allowed_fields or not allowed_days or not allowed_times:
            return False, "Choose at least one field, one day, and one start time in Step 2."
        target_games = int(st.session_state.get(f"step2_target_{div}", int(rule.get("target_games", default_rule.get("target_games", 12)) or default_rule.get("target_games", 12))))
        min_rest_hours = int(st.session_state.get(f"step2_rest_{div}", int(rule.get("min_rest_hours", default_rule.get("min_rest_hours", 0)) or 0)))
        home_away_tol = int(st.session_state.get(f"step2_ha_{div}", int(rule.get("home_away_tolerance", default_rule.get("home_away_tolerance", 1)) or 1)))
        watch_field = rule.get("watch_field") or (allowed_fields[0] if allowed_fields else "")
        if watch_field not in allowed_fields and allowed_fields:
            watch_field = allowed_fields[0]
        family_quota = int(rule.get("required_chowhut_shifts_per_family", default_rule.get("required_chowhut_shifts_per_family", 1)) or 1)
        team_quota = int(rule.get("required_chowhut_shifts_per_team", default_rule.get("required_chowhut_shifts_per_team", 1)) or 1)
        with connect() as con:
            con.execute(
                """
                INSERT INTO division_rules VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                ON CONFLICT(division) DO UPDATE SET
                target_games=excluded.target_games,
                allowed_fields=excluded.allowed_fields,
                watch_field=excluded.watch_field,
                allowed_days=excluded.allowed_days,
                allowed_times=excluded.allowed_times,
                min_rest_hours=excluded.min_rest_hours,
                home_away_tolerance=excluded.home_away_tolerance,
                required_chowhut_shifts_per_family=excluded.required_chowhut_shifts_per_family,
                required_chowhut_shifts_per_team=excluded.required_chowhut_shifts_per_team
                """,
                (div, target_games, ",".join(allowed_fields), watch_field, ",".join(allowed_days), ",".join(allowed_times), min_rest_hours, home_away_tol, family_quota, team_quota),
            )
            con.commit()
        return True, f"Saved schedule controls for {div}."

    step1, step2, step3, step4, step5 = st.tabs([
        "Step 1 · Teams",
        "Step 2 · Days, times & fields",
        "Step 3 · Season dates",
        "Step 4 · Review",
        "Step 5 · Generate",
    ])

    with step1:
        st.subheader(f"Step 1: Add {div} teams")
        st.caption("Enter team names only. Team numbers assign automatically and stay tied to the schedule.")
        clear_left, clear_right = st.columns([3, 1])
        clear_left.caption("Use Clear All only when you want to wipe this division's team list and start over.")
        if clear_right.button("Clear All", key=f"clear_step1_{div}", use_container_width=True):
            with connect() as con:
                con.execute("DELETE FROM teams WHERE division=?", (div,))
                con.commit()
            names_key = f"schedule_builder_team_names_{div}"
            st.session_state.pop(names_key, None)
            for key in list(st.session_state.keys()):
                if key.startswith(f"team_name_input_{div}_"):
                    st.session_state.pop(key, None)
            st.success(f"Cleared the {div} team list.")
            st.rerun()

        existing_map = {int(r.team_number): str(r.team_name) for _, r in existing.iterrows()} if not existing.empty else {}
        names_key = f"schedule_builder_team_names_{div}"
        if names_key not in st.session_state:
            loaded_names = [existing_map.get(i, "") for i in range(1, max(default_count, 2) + 1)]
            st.session_state[names_key] = loaded_names
            for idx, name in enumerate(loaded_names, start=1):
                st.session_state.setdefault(f"team_name_input_{div}_{idx}", name)

        # Pull current text-box values before changing the requested row count. This preserves typed
        # names when an admin adjusts the number of teams before saving.
        current_names = []
        for idx in range(1, len(st.session_state[names_key]) + 1):
            current_names.append(str(st.session_state.get(f"team_name_input_{div}_{idx}", st.session_state[names_key][idx - 1]) or ""))
        st.session_state[names_key] = current_names

        c1, c2 = st.columns([1, 3])
        requested_count = c1.number_input(
            "Number of teams",
            min_value=2,
            max_value=24,
            value=max(2, len(st.session_state[names_key])),
            step=1,
            help="Adds blank team-name rows. If you lower the number, the app removes blank rows first and keeps any team names you already typed.",
            key=f"schedule_builder_team_count_{div}",
        )
        c2.info("Tip: changing this number will not delete typed team names. It only adds blank rows or removes blank rows first.")

        names = list(st.session_state[names_key])
        requested_count = int(requested_count)
        if requested_count > len(names):
            names.extend([""] * (requested_count - len(names)))
        elif requested_count < len(names):
            # Remove blank rows first, starting at the bottom. If all remaining rows have names, keep them.
            while len(names) > requested_count and any(not str(x).strip() for x in names):
                blank_indexes = [i for i, value in enumerate(names) if not str(value).strip()]
                names.pop(blank_indexes[-1])
            if len(names) > requested_count:
                st.warning(
                    f"Kept {len(names)} rows because they already contain team names. Clear a team name first if you want to remove that row."
                )
        st.session_state[names_key] = names

        st.markdown("#### Team names")
        st.caption("Blank rows get removed when you save. Existing typed names stay safe when you change the team count.")
        team_values = []
        for idx, name in enumerate(st.session_state[names_key], start=1):
            key = f"team_name_input_{div}_{idx}"
            if key not in st.session_state:
                st.session_state[key] = name
            row_cols = st.columns([0.12, 0.88])
            row_cols[0].markdown(f"**{idx}**")
            team_values.append(row_cols[1].text_input("Team name", key=key, label_visibility="collapsed", placeholder=f"Team {idx} name"))

        nonblank_count = len([x for x in team_values if str(x).strip()])
        st.caption(f"Ready to save: {nonblank_count} named team{'s' if nonblank_count != 1 else ''}. Blank rows will be ignored.")

        save_col, next_col = st.columns([1, 2])
        if save_col.button("Save Settings", key=f"save_team_names_{div}", type="primary", use_container_width=True):
            upsert_division_team_names(div, team_values)
            cleaned = [str(x or "").strip() for x in team_values if str(x or "").strip()]
            st.session_state[names_key] = cleaned if cleaned else [""] * max(2, requested_count)
            for key in list(st.session_state.keys()):
                if key.startswith(f"team_name_input_{div}_"):
                    st.session_state.pop(key, None)
            st.success(f"Saved {div} team settings. Blank rows were removed and the summary at the top has been updated.")
            st.rerun()
        next_col.caption("After saving teams, open Step 2 to choose fields, days, and start times.")

    with step2:
        st.subheader("Step 2: Choose fields, days, and start times")
        st.caption("Pick visible options instead of using dropdown chips. Selected items stay readable and easy to verify.")

        st.markdown(
            """
            <style>
            .step-card {
                border: 1px solid rgba(255,210,0,.22);
                background: rgba(21,25,34,.72);
                border-radius: 16px;
                padding: 14px 16px;
                margin: 12px 0;
            }
            .step-card-title {
                font-size: 1.05rem;
                font-weight: 900;
                margin-bottom: 4px;
                color: #f5f7fb !important;
            }
            .step-card-help {
                color: #c7ccd8 !important;
                font-size: .92rem;
                margin-bottom: 10px;
            }
            .step-selected-summary {
                border: 1px solid rgba(255,210,0,.24);
                border-left: 5px solid #FFD200;
                border-radius: 12px;
                background: rgba(255,210,0,.07);
                padding: 10px 12px;
                margin-top: 10px;
                color: #f5f7fb !important;
                font-weight: 700;
            }
            .step-selected-summary span {
                color: #FFD200 !important;
            }
            </style>
            """,
            unsafe_allow_html=True,
        )

        def option_key(kind: str, option: str) -> str:
            return f"step2_{kind}_{div}_" + re.sub(r"[^a-zA-Z0-9]+", "_", option).strip("_").lower()

        def selected_from(kind: str, options: list[str], fallback: list[str]) -> list[str]:
            stored = st.session_state.get(f"step2_{kind}_{div}")
            if isinstance(stored, list):
                return [x for x in stored if x in options]
            return [x for x in fallback if x in options]

        def set_group(kind: str, options: list[str], selected: list[str]) -> None:
            selected_set = set(selected)
            for opt in options:
                st.session_state[option_key(kind, opt)] = opt in selected_set
            st.session_state[f"step2_{kind}_{div}"] = [opt for opt in options if opt in selected_set]

        def render_option_grid(kind: str, label: str, help_text: str, options: list[str], fallback: list[str], columns_per_row: int = 4) -> list[str]:
            current = selected_from(kind, options, fallback)
            st.markdown(
                f"""
                <div class="step-card">
                    <div class="step-card-title">{html.escape(label)}</div>
                    <div class="step-card-help">{html.escape(help_text)}</div>
                """,
                unsafe_allow_html=True,
            )
            for opt in options:
                key = option_key(kind, opt)
                if key not in st.session_state:
                    st.session_state[key] = opt in current
            cols = st.columns(columns_per_row)
            for idx, opt in enumerate(options):
                with cols[idx % columns_per_row]:
                    st.checkbox(opt, key=option_key(kind, opt))
            chosen = [opt for opt in options if st.session_state.get(option_key(kind, opt), False)]
            st.session_state[f"step2_{kind}_{div}"] = chosen
            summary = ", ".join(chosen) if chosen else "Nothing selected yet"
            st.markdown(f"<div class='step-selected-summary'>Selected: <span>{html.escape(summary)}</span></div></div>", unsafe_allow_html=True)
            return chosen

        clear_left, clear_right = st.columns([3, 1])
        clear_left.caption("Clear All resets every Step 2 choice for this division so you can rebuild the fields, days, and times from scratch.")
        if clear_right.button("Clear All", key=f"clear_step2_{div}", use_container_width=True):
            st.session_state[f"step2_target_{div}"] = int(default_rule.get("target_games", 12))
            st.session_state[f"step2_rest_{div}"] = int(default_rule.get("min_rest_hours", 0))
            st.session_state[f"step2_ha_{div}"] = int(default_rule.get("home_away_tolerance", 1))
            set_group("fields", field_options, [])
            set_group("days", day_options, [])
            set_group("times", time_options, [])
            st.success(f"Cleared Step 2 scheduling choices for {div}.")
            st.rerun()

        st.markdown("<div class='step-card'><div class='step-card-title'>A. Game volume and spacing</div><div class='step-card-help'>Set how many games this division should receive and how tightly games can be scheduled.</div>", unsafe_allow_html=True)
        c1, c2, c3 = st.columns(3)
        c1.number_input(
            "Target games per team",
            min_value=1,
            max_value=40,
            value=int(rule.get("target_games", default_rule.get("target_games", 12)) or default_rule.get("target_games", 12)),
            help="The generator tries to give each team this many regular-season games.",
            key=f"step2_target_{div}",
        )
        c2.number_input(
            "Minimum rest hours",
            min_value=0,
            max_value=168,
            value=int(rule.get("min_rest_hours", default_rule.get("min_rest_hours", 0)) or 0),
            help="Planning value for conflict checking and future generator improvements. Same-day games still stay blocked unless doubleheaders are allowed.",
            key=f"step2_rest_{div}",
        )
        c3.number_input(
            "Home/away tolerance",
            min_value=0,
            max_value=10,
            value=int(rule.get("home_away_tolerance", default_rule.get("home_away_tolerance", 1)) or 1),
            help="How far home and away totals can drift before the conflict checker should warn.",
            key=f"step2_ha_{div}",
        )
        st.markdown("</div>", unsafe_allow_html=True)

        f1, f2 = st.columns([1, 1])
        with f1:
            if st.button("Select all fields", key=f"step2_fields_all_{div}", use_container_width=True):
                set_group("fields", field_options, field_options)
                st.rerun()
        with f2:
            if st.button("Clear fields", key=f"step2_fields_clear_{div}", use_container_width=True):
                set_group("fields", field_options, [])
                st.rerun()
        render_option_grid(
            "fields",
            "B. Fields",
            "Choose every field this division may use. Selected fields appear in the summary below.",
            field_options,
            saved_fields,
            columns_per_row=3,
        )

        q1, q2, q3, q4 = st.columns(4)
        if q1.button("Weeknights only", key=f"step2_weeknights_{div}", use_container_width=True):
            set_group("days", day_options, ["Monday", "Tuesday", "Wednesday", "Thursday"])
            st.rerun()
        if q2.button("Add Saturday", key=f"step2_add_saturday_{div}", use_container_width=True):
            days = set(selected_from("days", day_options, saved_days))
            days.add("Saturday")
            set_group("days", day_options, [d for d in day_options if d in days])
            st.rerun()
        if q3.button("No Fri/Sun", key=f"step2_no_fri_sun_{div}", use_container_width=True):
            set_group("days", day_options, [d for d in selected_from("days", day_options, saved_days) if d not in ["Friday", "Sunday"]])
            st.rerun()
        if q4.button("Clear days", key=f"step2_days_clear_{div}", use_container_width=True):
            set_group("days", day_options, [])
            st.rerun()
        render_option_grid(
            "days",
            "C. Game days",
            "Pick the weekdays this division can play. Use the quick buttons above for common setups.",
            day_options,
            saved_days,
            columns_per_row=4,
        )

        t1, t2, t3, t4 = st.columns(4)
        if t1.button("Evening only", key=f"step2_evening_only_{div}", use_container_width=True):
            set_group("times", time_options, ["6:00 PM"])
            st.rerun()
        if t2.button("Saturday times", key=f"step2_saturday_times_{div}", use_container_width=True):
            set_group("times", time_options, [x for x in ["9:00 AM", "9:30 AM", "10:30 AM", "12:00 PM", "12:30 PM", "1:30 PM"] if x in time_options])
            st.rerun()
        if t3.button("All times", key=f"step2_all_times_{div}", use_container_width=True):
            set_group("times", time_options, time_options)
            st.rerun()
        if t4.button("Clear times", key=f"step2_times_clear_{div}", use_container_width=True):
            set_group("times", time_options, [])
            st.rerun()
        render_option_grid(
            "times",
            "D. Start times",
            "Choose every start time the generator can use for this division.",
            time_options,
            saved_times,
            columns_per_row=4,
        )

        save_col, restore_col = st.columns(2)
        if save_col.button("Save Settings", key=f"save_step2_controls_{div}", type="primary", use_container_width=True):
            ok, msg = save_division_controls_from_session()
            if ok:
                st.success(f"{msg} The summary at the top has been updated. Move to Step 3 next.")
                st.rerun()
            else:
                st.error(msg)
        if restore_col.button("Restore default Step 2 choices", key=f"restore_step2_controls_{div}", use_container_width=True):
            r = DEFAULT_DIVISION_RULES[div]
            with connect() as con:
                con.execute(
                    """
                    INSERT INTO division_rules VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                    ON CONFLICT(division) DO UPDATE SET
                    target_games=excluded.target_games,
                    allowed_fields=excluded.allowed_fields,
                    watch_field=excluded.watch_field,
                    allowed_days=excluded.allowed_days,
                    allowed_times=excluded.allowed_times,
                    min_rest_hours=excluded.min_rest_hours,
                    home_away_tolerance=excluded.home_away_tolerance,
                    required_chowhut_shifts_per_family=excluded.required_chowhut_shifts_per_family,
                    required_chowhut_shifts_per_team=excluded.required_chowhut_shifts_per_team
                    """,
                    (div, r["target_games"], r["allowed_fields"], r["watch_field"], r["allowed_days"], r["allowed_times"], r["min_rest_hours"], r["home_away_tolerance"], r["required_chowhut_shifts_per_family"], r["required_chowhut_shifts_per_team"]),
                )
                con.commit()
            for key in [f"step2_fields_{div}", f"step2_days_{div}", f"step2_times_{div}"]:
                st.session_state.pop(key, None)
            for kind, opts in [("fields", field_options), ("days", day_options), ("times", time_options)]:
                for opt in opts:
                    st.session_state.pop(option_key(kind, opt), None)
            st.success(f"Restored {div} defaults.")
            st.rerun()

    with step3:
        st.subheader("Step 3: Pick the season window")
        st.caption("Choose the first and last dates the generator may use for this division.")
        start_default = date.today()
        end_default = date.today() + timedelta(days=45)
        clear_left, clear_right = st.columns([3, 1])
        clear_left.caption("Clear All resets the season window and generator behavior for this division.")
        if clear_right.button("Clear All", key=f"clear_step3_{div}", use_container_width=True):
            st.session_state[f"gen_start_{div}"] = start_default
            st.session_state[f"gen_end_{div}"] = end_default
            st.session_state[f"sched_ctrl_doubleheaders_{div}"] = False
            st.session_state[f"sched_ctrl_preserve_manual_{div}"] = True
            st.session_state[f"gen_clear_{div}"] = False
            st.success(f"Cleared Step 3 season settings for {div}.")
            st.rerun()
        d1, d2 = st.columns(2)
        d1.date_input("Season start", value=st.session_state.get(f"gen_start_{div}", start_default), key=f"gen_start_{div}")
        d2.date_input("Season end", value=st.session_state.get(f"gen_end_{div}", end_default), key=f"gen_end_{div}")
        st.markdown("##### Generator behavior")
        g1, g2, g3 = st.columns(3)
        g1.toggle("Allow doubleheaders", value=st.session_state.get(f"sched_ctrl_doubleheaders_{div}", False), help="When off, the generator avoids scheduling the same team twice on the same date.", key=f"sched_ctrl_doubleheaders_{div}")
        g2.toggle("Preserve manual games", value=st.session_state.get(f"sched_ctrl_preserve_manual_{div}", True), help="When replacing, keep manually entered games and replace only generated games.", key=f"sched_ctrl_preserve_manual_{div}")
        g3.toggle("Replace existing games", value=st.session_state.get(f"gen_clear_{div}", False), help="When on, this replaces existing generated games for this division during generation.", key=f"gen_clear_{div}")
        events = q("SELECT event_date, event_name, event_type, blocks_games, affected_divisions FROM calendar_events ORDER BY event_date")
        st.markdown("##### Special dates reminder")
        if events.empty:
            st.info("No non-baseball events have been entered yet.")
        else:
            applies = []
            for _, e in events.iterrows():
                affected = split_csv(e.get("affected_divisions", ""))
                if not affected or div in affected:
                    applies.append(e)
            if applies:
                st.dataframe(pd.DataFrame(applies)[["event_date", "event_name", "event_type", "blocks_games", "affected_divisions"]], use_container_width=True, hide_index=True)
            else:
                st.caption("No entered events currently target this division.")
        save_col, spacer = st.columns([1, 1])
        if save_col.button("Save Settings", key=f"save_step3_settings_{div}", type="primary", use_container_width=True):
            st.success("Saved season settings. The summary at the top has been updated.")
            st.rerun()

    with step4:
        st.subheader("Step 4: Review before generating")
        ok_controls, controls_msg = save_division_controls_from_session()
        if ok_controls:
            st.caption("The current Step 2 controls are saved for review. You can still go back and change them.")
        else:
            st.warning(controls_msg)
        review_rule = get_division_rule(div)
        start_day = st.session_state.get(f"gen_start_{div}", date.today())
        end_day = st.session_state.get(f"gen_end_{div}", date.today() + timedelta(days=45))
        if end_day < start_day:
            st.error("Season end must be after season start.")
            preview_slots = []
        else:
            preview_slots = _schedule_slots_for_range(div, start_day, end_day)
        r1, r2, r3, r4 = st.columns(4)
        r1.metric("Teams", len(existing_named))
        r2.metric("Candidate slots", len(preview_slots))
        r3.metric("Target games/team", int(review_rule.get("target_games", 0) or 0))
        r4.metric("Existing games", games_count)
        summary = pd.DataFrame([
            {"Setting": "Season", "Value": f"{start_day} to {end_day}"},
            {"Setting": "Fields", "Value": review_rule.get("allowed_fields", "")},
            {"Setting": "Days", "Value": review_rule.get("allowed_days", "")},
            {"Setting": "Times", "Value": review_rule.get("allowed_times", "")},
            {"Setting": "Doubleheaders", "Value": "Allowed" if st.session_state.get(f"sched_ctrl_doubleheaders_{div}", False) else "Not allowed"},
            {"Setting": "Manual games", "Value": "Preserved" if st.session_state.get(f"sched_ctrl_preserve_manual_{div}", True) else "May be replaced"},
        ])
        st.dataframe(summary, use_container_width=True, hide_index=True)
        needed_games = int(len(existing_named) * int(review_rule.get("target_games", 0) or 0) / 2) if len(existing_named) else 0
        if needed_games and len(preview_slots) < needed_games:
            st.warning(f"This setup may not have enough slots. Planned games: about {needed_games}; candidate slots: {len(preview_slots)}.")
        elif needed_games:
            st.success(f"This setup has enough raw slots for about {needed_games} games before conflict rules.")

    with step5:
        st.subheader("Step 5: Generate the season")
        st.caption("This saves the current division controls, creates a first-pass schedule, and then you can review the Games table and Conflict Checker.")
        start_day = st.session_state.get(f"gen_start_{div}", date.today())
        end_day = st.session_state.get(f"gen_end_{div}", date.today() + timedelta(days=45))
        clear_existing = st.session_state.get(f"gen_clear_{div}", False)
        preserve_manual = st.session_state.get(f"sched_ctrl_preserve_manual_{div}", True)
        clear_scope = "generated" if preserve_manual else "all"
        st.info(
            f"Ready to generate {div} from {start_day} to {end_day}. "
            f"Existing games will {'be replaced' if clear_existing else 'remain in place'}. "
            f"Manual games are {'preserved' if preserve_manual else 'not protected'}."
        )
        if st.button(f"Generate {div} schedule", key=f"create_generated_schedule_{div}", type="primary", use_container_width=True):
            if end_day < start_day:
                st.error("Season end must be after season start.")
            elif len(existing_named) < 2:
                st.error("Go back to Step 1 and save at least two teams first.")
            else:
                ok, msg = save_division_controls_from_session()
                if not ok:
                    st.error(msg)
                else:
                    _, messages = generate_division_schedule(
                        div,
                        start_day,
                        end_day,
                        clear_existing=clear_existing,
                        clear_scope=clear_scope,
                        allow_doubleheaders=st.session_state.get(f"sched_ctrl_doubleheaders_{div}", False),
                    )
                    for msg in messages:
                        if "could not" in msg or "No valid" in msg or "Add at least" in msg:
                            st.warning(msg)
                        else:
                            st.success(msg)
                    st.session_state["schedule_game_added"] = True
                    st.rerun()

def render_schedule_builder_setup() -> None:
    st.markdown("#### Build a new schedule")
    st.caption("Open a division below, enter only team names, then generate a first-pass schedule from that division's rules.")
    for div in DIVISIONS:
        existing = q("SELECT COUNT(*) AS n FROM teams WHERE division=?", (div,))
        team_count = int(existing.iloc[0].n) if not existing.empty else 0
        games = q("SELECT COUNT(*) AS n FROM games WHERE division=?", (div,))
        game_count = int(games.iloc[0].n) if not games.empty else 0
        label = f"{div} — teams: {team_count} · games: {game_count}"
        with st.expander(label, expanded=False):
            render_division_schedule_builder(div)

def page_schedule():
    st.title("Season Scheduler")
    if st.session_state.pop("schedule_game_added", False):
        st.success("Schedule updated and the games list refreshed.")

    st.markdown("### Quick instructions")
    st.markdown(
        """
        <div class="quick-instructions">
            <div><strong>1.</strong> Open the division you want to schedule.</div>
            <div><strong>2.</strong> Add or review the team names.</div>
            <div><strong>3.</strong> Choose the fields, days, and start times.</div>
            <div><strong>4.</strong> Pick the season start and end dates.</div>
            <div><strong>5.</strong> Review, generate, then use the Games table to search, filter, and export.</div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    total_teams_df = q("SELECT COUNT(*) AS n FROM teams")
    total_teams = int(total_teams_df.iloc[0].n) if not total_teams_df.empty else 0
    st.markdown("### Schedule setup tools")
    tool_left, tool_right = st.columns([1, 3])
    with tool_left:
        if st.button("Clear all teams", key="schedule_clear_all_teams_request", use_container_width=True):
            st.session_state["confirm_clear_all_schedule_teams"] = True
    with tool_right:
        st.caption(f"Saved teams: {total_teams}. This clears team names from every division. Existing games stay until you clear or regenerate them separately.")

    if st.session_state.get("confirm_clear_all_schedule_teams", False):
        st.warning("Are you sure? This removes all saved team names from every division. Existing games will remain unless you clear them separately.")
        c_yes, c_no, c_blank = st.columns([1.2, 1, 2])
        if c_yes.button("Yes, clear all teams", key="schedule_clear_all_teams_confirm", type="primary", use_container_width=True):
            with connect() as con:
                con.execute("DELETE FROM teams")
                con.commit()
            for key in list(st.session_state.keys()):
                if key.startswith("schedule_builder_team_names_") or key.startswith("team_name_input_"):
                    st.session_state.pop(key, None)
            st.session_state["confirm_clear_all_schedule_teams"] = False
            st.success("All teams were cleared.")
            st.rerun()
        if c_no.button("Cancel", key="schedule_clear_all_teams_cancel", use_container_width=True):
            st.session_state["confirm_clear_all_schedule_teams"] = False
            st.rerun()

    render_schedule_builder_setup()

    with st.expander("Add one game manually", expanded=False):
        c1, c2, c3, c4 = st.columns(4)
        div = c1.selectbox("Division", DIVISIONS, key="manual_game_division")
        d = c2.date_input("Date", value=date.today(), key="manual_game_date")
        start_time_value = c3.text_input("Start time", "6:00 PM", key="manual_game_time")
        fields = q("SELECT field_name FROM fields WHERE active=1 ORDER BY field_name")
        field = c4.selectbox("Field", fields.field_name.tolist() if not fields.empty else ["Field 1"], key="manual_game_field")
        team_labels, team_map = division_team_options(div)
        if len(team_labels) < 2:
            st.warning("Add at least two team names in Build a new schedule before adding a manual game for this division.")
            return
        home_label = st.selectbox("Home team", team_labels, key="manual_home_team")
        away_options = [x for x in team_labels if x != home_label]
        away_label = st.selectbox("Away team", away_options, key="manual_away_team")
        label = st.text_input("Notes", key="manual_game_label")
        if st.button("Add game", key="manual_add_game"):
            home = team_map[home_label]
            away = team_map[away_label]
            with connect() as con:
                con.execute(
                    "INSERT INTO games(division, game_date, weekday, start_time, field_name, home_team_number, away_team_number, label, source) VALUES (?, ?, ?, ?, ?, ?, ?, ?, 'manual')",
                    (div, d.isoformat(), d.strftime("%A"), start_time_value, field, int(home), int(away), label),
                )
                con.commit()
            st.session_state["schedule_game_added"] = True
            st.rerun()

    st.subheader("Games")
    games = games_with_team_details()
    if games.empty:
        st.info("No games loaded yet. Use Admin Panel → Import workbook schedule.")
        return

    st.markdown("#### View and CSV export filters")
    st.caption("Turn on only the filters you need. The search bar is directly above the table.")

    filtered = games.copy()
    left, right = st.columns([1, 1])

    with left:
        use_date = st.toggle("Filter by date range", value=False, help="Limit the table and CSV to games between the selected start and end dates.")
        if use_date:
            min_day = pd.to_datetime(games.game_date).min().date()
            max_day = pd.to_datetime(games.game_date).max().date()
            c1, c2 = st.columns(2)
            start_day = c1.date_input("Start", value=min_day, key="sched_export_start")
            end_day = c2.date_input("End", value=max_day, key="sched_export_end")
            filtered = filtered[(pd.to_datetime(filtered.game_date).dt.date >= start_day) & (pd.to_datetime(filtered.game_date).dt.date <= end_day)]

        use_division = st.toggle("Filter by division", value=False, help="Choose one or more divisions, such as Majors or Minors.")
        if use_division:
            division_options = sorted(games.division.dropna().unique().tolist())
            st.write("Divisions")
            cols = st.columns(min(4, max(1, len(division_options))))
            selected_divisions = []
            for i, div_name in enumerate(division_options):
                if cols[i % len(cols)].checkbox(div_name, value=True, key=f"sched_div_{div_name}"):
                    selected_divisions.append(div_name)
            filtered = filtered[filtered.division.isin(selected_divisions)] if selected_divisions else filtered.iloc[0:0]

        use_field = st.toggle("Filter by field", value=False, help="Choose one or more fields to include in the table and CSV.")
        if use_field:
            field_options = sorted(games.field_name.dropna().unique().tolist())
            c1, c2 = st.columns([1, 1])
            if c1.button("All fields", key="sched_all_fields"):
                for f in field_options:
                    st.session_state[f"sched_field_{f}"] = True
                st.rerun()
            if c2.button("Clear fields", key="sched_clear_fields"):
                for f in field_options:
                    st.session_state[f"sched_field_{f}"] = False
                st.rerun()
            field_cols = st.columns(min(4, max(1, len(field_options))))
            selected_fields = []
            for i, field_name in enumerate(field_options):
                key = f"sched_field_{field_name}"
                if key not in st.session_state:
                    st.session_state[key] = True
                if field_cols[i % len(field_cols)].checkbox(field_name, key=key):
                    selected_fields.append(field_name)
            filtered = filtered[filtered.field_name.isin(selected_fields)] if selected_fields else filtered.iloc[0:0]

    with right:
        use_team = st.toggle("Filter by team", value=False, help="Include games where the selected team is either home or away.")
        if use_team:
            team_rows = teams_df()
            if team_rows.empty:
                st.warning("Add teams first to filter by team.")
            else:
                team_rows = team_rows.sort_values(["division", "team_number"])
                labels = [f"{r.division} Team {int(r.team_number)} — {r.team_name}" for _, r in team_rows.iterrows()]
                label_to_key = {label: (team_rows.iloc[i].division, int(team_rows.iloc[i].team_number)) for i, label in enumerate(labels)}
                chosen = st.selectbox("Team", labels, key="sched_team_filter")
                div_key, num_key = label_to_key[chosen]
                filtered = filtered[(filtered.division == div_key) & ((filtered.home_team_number == num_key) | (filtered.away_team_number == num_key))]

        use_coach = st.toggle("Filter by coach", value=False, help="Include games where the selected coach is tied to either team.")
        if use_coach:
            coach_rows = teams_df()
            coach_rows = coach_rows[(coach_rows.get("coach_name", "") != "") | (coach_rows.get("coach_email", "") != "")] if not coach_rows.empty else coach_rows
            if coach_rows.empty:
                st.warning("Add coach names or emails first to filter by coach.")
            else:
                coach_labels = []
                for _, r in coach_rows.sort_values(["division", "team_number"]).iterrows():
                    coach = r.get("coach_name", "") or r.get("coach_email", "") or "Coach"
                    email = r.get("coach_email", "") or "no email"
                    coach_labels.append(f"{coach} — {r.division} Team {int(r.team_number)} — {email}")
                selected_coach = st.selectbox("Coach", coach_labels, key="sched_coach_filter")
                coach_row = coach_rows.sort_values(["division", "team_number"]).iloc[coach_labels.index(selected_coach)]
                div_key = coach_row.division
                num_key = int(coach_row.team_number)
                filtered = filtered[(filtered.division == div_key) & ((filtered.home_team_number == num_key) | (filtered.away_team_number == num_key))]

        use_status_source = st.toggle("Filter by status/source", value=False, help="Limit the table by game status, such as scheduled, and source, such as workbook or manual.")
        if use_status_source:
            c1, c2 = st.columns(2)
            status_opts = sorted([x for x in games.status.dropna().unique().tolist()]) if "status" in games.columns else []
            source_opts = sorted([x for x in games.source.dropna().unique().tolist()]) if "source" in games.columns else []
            selected_status = c1.multiselect("Status", status_opts, default=status_opts, key="sched_status_filter")
            selected_source = c2.multiselect("Source", source_opts, default=source_opts, key="sched_source_filter")
            if selected_status:
                filtered = filtered[filtered.status.isin(selected_status)]
            else:
                filtered = filtered.iloc[0:0]
            if selected_source:
                filtered = filtered[filtered.source.isin(selected_source)]
            else:
                filtered = filtered.iloc[0:0]

        show_coach_columns = st.toggle("Show coach columns", value=False, help="Show Home Coach and Away Coach in the table and CSV. They stay hidden by default to keep the game table cleaner.")
        show_detail_numbers = st.toggle("Show ID and team numbers", value=False, help="Show the internal game ID plus Home # and Away # columns. They stay hidden by default because most users only need the team names.")
        show_source_column = st.toggle("Show source column", value=False, help="Show where each game came from, such as workbook import, manual entry, or generated schedule. Hidden by default for a cleaner table.")

    base_preferred_cols = [
        "division", "game_date", "weekday", "start_time", "field_name",
        "home_team", "away_team",
        "label", "status",
    ]
    preferred_cols = base_preferred_cols.copy()
    if show_source_column:
        preferred_cols.append("source")
    if show_detail_numbers:
        preferred_cols.insert(0, "id")
        preferred_cols.insert(preferred_cols.index("home_team"), "home_team_number")
        preferred_cols.insert(preferred_cols.index("away_team"), "away_team_number")
    if show_coach_columns:
        preferred_cols.insert(preferred_cols.index("away_team"), "home_coach")
        preferred_cols.insert(preferred_cols.index("label"), "away_coach")

    table_cols = [c for c in preferred_cols if c in filtered.columns]

    st.markdown("#### Search games")
    search_term = st.text_input(
        "Search games table",
        value="",
        placeholder="Search team, coach, field, date, division, time, label, status, or any table text...",
        key="schedule_games_prominent_search",
        help="Searches across every game-table column and combines with any active filters above.",
        label_visibility="collapsed",
    ).strip()
    if search_term:
        searchable_cols = [c for c in table_cols if c in filtered.columns]
        search_blob = filtered[searchable_cols].astype(str).agg(" | ".join, axis=1).str.lower()
        filtered = filtered[search_blob.str.contains(search_term.lower(), na=False)]

    filename = "schedule_filtered.csv" if len(filtered) != len(games) else "schedule_all_games.csv"
    export_df = filtered[table_cols].copy()

    def format_game_dates_for_display(df: pd.DataFrame) -> pd.DataFrame:
        out = df.copy()
        if "game_date" in out.columns:
            out["game_date"] = pd.to_datetime(out["game_date"], errors="coerce").dt.strftime("%m/%d/%Y")
        return out

    export_display_df = format_game_dates_for_display(export_df)
    all_games_display_df = format_game_dates_for_display(games[[c for c in table_cols if c in games.columns]].copy())

    column_labels = {
        "id": "ID",
        "division": "Division",
        "game_date": "Game Date",
        "weekday": "Day",
        "start_time": "Start Time",
        "field_name": "Field",
        "home_team_number": "Home #",
        "home_team": "Home Team",
        "home_coach": "Home Coach",
        "away_team_number": "Away #",
        "away_team": "Away Team",
        "away_coach": "Away Coach",
        "label": "Notes",
        "status": "Status",
        "source": "Source",
    }

    def pretty_schedule_columns(df: pd.DataFrame) -> pd.DataFrame:
        return df.rename(columns={c: column_labels.get(c, c.replace("_", " ").title()) for c in df.columns})

    pretty_export_df = pretty_schedule_columns(export_display_df)
    pretty_all_games_df = pretty_schedule_columns(all_games_display_df)

    st.markdown(f"**Showing {len(filtered)} of {len(games)} games.**")

    b1, b2, b3 = st.columns([1.2, 1.2, 3])
    with b1:
        st.download_button("Download CSV", pretty_export_df.to_csv(index=False), filename, mime="text/csv", use_container_width=True)
    with b2:
        st.download_button("Download all games", pretty_all_games_df.to_csv(index=False), "schedule_all_games.csv", mime="text/csv", use_container_width=True)
    with b3:
        st.caption("Use the table toolbar for search, download, and full-screen view.")

    st.dataframe(pretty_export_df, use_container_width=True, hide_index=True)


def date_in_range(day: str, start: str, end: str | None) -> bool:
    try:
        d = pd.to_datetime(day).date()
        s = pd.to_datetime(start).date()
        e = pd.to_datetime(end or start).date()
        return s <= d <= e
    except Exception:
        return False


def event_applies_to_team(event: pd.Series, division: str, team_number: int) -> bool:
    divs = split_csv(event.get("affected_divisions", ""))
    grades = split_csv(event.get("affected_grades", ""))
    ages = split_csv(event.get("affected_ages", ""))
    if divs and division in divs:
        return True
    team = q("SELECT grade_band, age_group FROM teams WHERE division=? AND team_number=?", (division, int(team_number)))
    if not team.empty:
        grade = str(team.iloc[0].get("grade_band") or "")
        age = str(team.iloc[0].get("age_group") or "")
        if grades and grade in grades:
            return True
        if ages and age in ages:
            return True
    return not divs and not grades and not ages


def blocking_events_for_game(game: pd.Series) -> list[str]:
    events = q("SELECT * FROM calendar_events WHERE active=1 AND blocks_games=1")
    hits = []
    for _, event in events.iterrows():
        if not date_in_range(str(game.game_date), str(event.event_date), event.get("end_date")):
            continue
        home_hit = event_applies_to_team(event, game.division, int(game.home_team_number))
        away_hit = event_applies_to_team(event, game.division, int(game.away_team_number))
        if home_hit or away_hit:
            hits.append(str(event.event_name))
    return hits


def parse_clock(value: str) -> Optional[time]:
    value = str(value or "").strip()
    for fmt in ("%I:%M %p", "%I %p", "%H:%M"):
        try:
            return datetime.strptime(value, fmt).time()
        except ValueError:
            continue
    return None


def fmt_clock(value: time) -> str:
    return datetime.combine(date.today(), value).strftime("%I:%M %p").lstrip("0")


def add_minutes_to_clock(value: str, minutes: int) -> str:
    parsed = parse_clock(value)
    if parsed is None:
        return value
    dt = datetime.combine(date.today(), parsed) + timedelta(minutes=minutes)
    return fmt_clock(dt.time())


def times_overlap(start_a: time, end_a: time, start_b: time, end_b: time) -> bool:
    return start_a < end_b and start_b < end_a


def estimated_game_end(row: pd.Series) -> str:
    division = str(row.get("division", ""))
    start = str(row.get("start_time", ""))
    # Most league games block about 90 minutes. T-Ball can finish faster,
    # but 90 minutes keeps practice availability safely conservative.
    duration = 90
    if division == "T-Ball" and "6:00" not in start:
        duration = 75
    return add_minutes_to_clock(start, duration)


def field_blocks_for_date(day: date) -> pd.DataFrame:
    games = q("SELECT game_date, start_time, field_name, division, home_team_number, away_team_number, 'Game' AS block_type, label AS notes FROM games WHERE game_date=?", (day.isoformat(),))
    if not games.empty:
        games["end_time"] = games.apply(estimated_game_end, axis=1)
    practices = q("SELECT practice_date AS game_date, start_time, end_time, field_name, division, team_number AS home_team_number, NULL AS away_team_number, 'Practice' AS block_type, status AS notes FROM practice_requests WHERE practice_date=? AND status IN ('requested','approved')", (day.isoformat(),))
    cols = ["game_date", "start_time", "end_time", "field_name", "division", "home_team_number", "away_team_number", "block_type", "notes"]
    frames = []
    if not games.empty:
        frames.append(games[[c for c in cols if c in games.columns]])
    if not practices.empty:
        frames.append(practices[[c for c in cols if c in practices.columns]])
    return pd.concat(frames, ignore_index=True) if frames else pd.DataFrame(columns=cols)


def available_field_slots(day: date, field_names: list[str], slot_minutes: int, day_start: time, day_end: time, step_minutes: int = 30) -> pd.DataFrame:
    blocks = field_blocks_for_date(day)
    rows = []
    cursor = datetime.combine(day, day_start)
    final_start = datetime.combine(day, day_end) - timedelta(minutes=slot_minutes)
    while cursor <= final_start:
        slot_start = cursor.time()
        slot_end = (cursor + timedelta(minutes=slot_minutes)).time()
        for field_name in field_names:
            status = "Open"
            reason = ""
            if not blocks.empty:
                field_blocks = blocks[blocks.field_name == field_name]
                for _, block in field_blocks.iterrows():
                    block_start = parse_clock(str(block.get("start_time", "")))
                    block_end = parse_clock(str(block.get("end_time", "")))
                    if block_start and block_end and times_overlap(slot_start, slot_end, block_start, block_end):
                        status = "Booked"
                        label = str(block.get("block_type", "Booked"))
                        detail = str(block.get("division", ""))
                        reason = f"{label}: {detail} {block.get('start_time', '')}-{block.get('end_time', '')}"
                        break
            rows.append({
                "select": False,
                "date": day.isoformat(),
                "field": field_name,
                "start": fmt_clock(slot_start),
                "end": fmt_clock(slot_end),
                "duration_min": slot_minutes,
                "status": status,
                "reason": reason,
            })
        cursor += timedelta(minutes=step_minutes)
    return pd.DataFrame(rows)


def render_availability_calendar(
    slots: pd.DataFrame,
    view_mode: str,
    dates_to_check: list[date],
    selected_fields: list[str],
    show_open_slots: bool = True,
    show_games: bool = True,
    show_practices: bool = True,
    compact_text: bool = True,
) -> None:
    """Show polished wall-calendar availability views with optional booked-game overlays."""
    slots = slots.copy() if slots is not None else pd.DataFrame()
    open_slots = pd.DataFrame()
    if not slots.empty and "status" in slots.columns:
        open_slots = slots[slots["status"] == "Open"].copy()
        open_slots["date_obj"] = pd.to_datetime(open_slots["date"]).dt.date
        open_slots["start_sort"] = pd.to_datetime(open_slots["start"], format="%H:%M", errors="coerce")
        open_slots = open_slots.sort_values(["date_obj", "field", "start_sort", "start"])

    teams_df = q("SELECT division, team_number, team_name FROM teams")
    team_lookup = {}
    if not teams_df.empty:
        for _, t in teams_df.iterrows():
            try:
                team_lookup[(str(t.division), int(t.team_number))] = str(t.team_name)
            except Exception:
                pass

    bookings_by_date: dict[date, pd.DataFrame] = {}
    if show_games or show_practices:
        for d in dates_to_check:
            blocks = field_blocks_for_date(d)
            if blocks.empty:
                bookings_by_date[d] = blocks
                continue
            if not show_games:
                blocks = blocks[blocks["block_type"] != "Game"]
            if not show_practices:
                blocks = blocks[blocks["block_type"] != "Practice"]
            if selected_fields:
                blocks = blocks[blocks["field_name"].isin(selected_fields)]
            bookings_by_date[d] = blocks.copy()

    def _fmt_team(division: str, team_number) -> str:
        try:
            n = int(float(team_number))
        except Exception:
            return ""
        return team_lookup.get((str(division), n), f"Team {n}")

    def slot_badges(day_df: pd.DataFrame, max_items: int = 8) -> str:
        if (not show_open_slots) or day_df.empty:
            return ""
        pieces = []
        for _, r in day_df.head(max_items).iterrows():
            field = html.escape(str(r.get("field", "")))
            start = html.escape(str(r.get("start", "")))
            end = html.escape(str(r.get("end", "")))
            pieces.append(f'<div class="cal-item cal-open"><b>{field}</b><span>{start}–{end}</span></div>')
        remaining = len(day_df) - max_items
        if remaining > 0:
            pieces.append(f'<div class="cal-more">+ {remaining} more open</div>')
        return "".join(pieces)

    def booking_badges(day_value: date, max_items: int = 5) -> str:
        blocks = bookings_by_date.get(day_value, pd.DataFrame())
        if blocks is None or blocks.empty:
            return ""
        pieces = []
        blocks = blocks.sort_values(["field_name", "start_time"])
        for _, b in blocks.head(max_items).iterrows():
            block_type = str(b.get("block_type", "Booked"))
            field = html.escape(str(b.get("field_name", "")))
            start = html.escape(str(b.get("start_time", "")))
            division = str(b.get("division", ""))
            if block_type == "Game":
                home = html.escape(_fmt_team(division, b.get("home_team_number")))
                away = html.escape(_fmt_team(division, b.get("away_team_number")))
                if compact_text:
                    label = f'{home} vs {away}'
                    meta = f'{field} · {start}'
                else:
                    label = f'{html.escape(division)}: {home} vs {away}'
                    meta = f'{field} · {start}'
                cls = "cal-game"
            else:
                team = html.escape(_fmt_team(division, b.get("home_team_number")))
                label = f'Practice · {team}' if team else 'Practice'
                meta = f'{field} · {start}'
                cls = "cal-practice"
            pieces.append(f'<div class="cal-item {cls}"><b>{label}</b><span>{meta}</span></div>')
        remaining = len(blocks) - max_items
        if remaining > 0:
            pieces.append(f'<div class="cal-more">+ {remaining} more booked</div>')
        return "".join(pieces)

    def day_card(day_value: date, day_df: pd.DataFrame, muted: bool = False) -> str:
        cls = "wall-day muted" if muted else "wall-day"
        bookings_html = booking_badges(day_value)
        slots_html = slot_badges(day_df)
        body = bookings_html + slots_html
        if not body:
            body = '<div class="cal-empty">No items</div>'
        return (
            f'<div class="{cls}">'
            f'<div class="wall-date"><span>{html.escape(day_value.strftime("%a"))}</span><strong>{html.escape(day_value.strftime("%b"))} {day_value.day}</strong></div>'
            f'<div class="wall-slots">{body}</div>'
            f'</div>'
        )

    st.markdown(
        """
        <style>
        .wall-calendar-wrap { margin-top: .75rem; width: 100%; }
        .wall-grid { display: grid; gap: 12px; width: 100%; }
        .wall-grid.daily { grid-template-columns: repeat(auto-fit, minmax(280px, 1fr)); }
        .wall-grid.weekly, .wall-grid.monthly { grid-template-columns: repeat(7, minmax(135px, 1fr)); align-items: stretch; }
        .wall-weekday { color: #ffd200; font-weight: 900; text-align: center; padding: 8px 4px; border-bottom: 1px solid #343b4a; text-transform: uppercase; letter-spacing: .04em; }
        .wall-day { min-height: 170px; background: #111620; border: 1px solid #343b4a; border-radius: 16px; padding: 10px; box-shadow: 0 6px 18px rgba(0,0,0,.25); overflow: hidden; }
        .wall-day.muted { opacity: .42; }
        .wall-date { display: flex; justify-content: space-between; align-items: baseline; gap: 8px; margin-bottom: 8px; }
        .wall-date span { color: #aab2c0; font-size: .78rem; font-weight: 800; }
        .wall-date strong { color: #ffffff; font-size: .98rem; }
        .wall-slots { display: flex; flex-direction: column; gap: 6px; }
        .cal-item { display: flex; flex-direction: column; gap: 2px; border-radius: 9px; padding: 6px 7px; color: #f5f7fb; font-size: .76rem; line-height: 1.12; }
        .cal-item b { color: #ffffff; font-weight: 800; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }
        .cal-item span { color: #c7ccd8; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }
        .cal-open { background: #232816; border-left: 4px solid #ffd200; }
        .cal-open b { color: #ffd200; }
        .cal-game { background: #1b2433; border-left: 4px solid #7387ff; }
        .cal-practice { background: #193325; border-left: 4px solid #55d17a; }
        .cal-more { color: #ffd200; font-weight: 900; font-size: .76rem; padding: 1px 2px; }
        .cal-empty { color: #7f8899; font-size: .8rem; padding-top: 8px; }
        @media (max-width: 1100px) { .wall-grid.weekly, .wall-grid.monthly { grid-template-columns: repeat(2, minmax(160px, 1fr)); } }
        </style>
        """,
        unsafe_allow_html=True,
    )

    if view_mode == "Daily calendar":
        day_options = [d.isoformat() for d in dates_to_check]
        chosen_day = st.selectbox("Calendar day", day_options, key="avail_calendar_day")
        chosen_date = datetime.strptime(chosen_day, "%Y-%m-%d").date()
        day_df = open_slots[open_slots["date_obj"] == chosen_date] if not open_slots.empty else pd.DataFrame()
        cards = []
        for field in selected_fields:
            field_df = day_df[day_df["field"] == field] if not day_df.empty else pd.DataFrame()
            header = f'<div class="wall-weekday">{html.escape(field)}</div>'
            card = day_card(chosen_date, field_df)
            cards.append(f'<div>{header}{card}</div>')
        st.markdown(f'<div class="wall-calendar-wrap"><div class="wall-grid daily">{"".join(cards)}</div></div>', unsafe_allow_html=True)

    elif view_mode == "Weekly calendar":
        week_starts = sorted({d - timedelta(days=d.weekday()) for d in dates_to_check})
        week_labels = {w: f"Week of {w.strftime('%m/%d/%Y')}" for w in week_starts}
        chosen_label = st.selectbox("Calendar week", list(week_labels.values()), key="avail_calendar_week")
        chosen_week = next(w for w, label in week_labels.items() if label == chosen_label)
        week_days = [chosen_week + timedelta(days=i) for i in range(7)]
        headers = "".join([f'<div class="wall-weekday">{html.escape(d.strftime("%a"))}</div>' for d in week_days])
        cards = []
        for d in week_days:
            day_df = open_slots[open_slots["date_obj"] == d] if not open_slots.empty else pd.DataFrame()
            cards.append(day_card(d, day_df))
        st.markdown(f'<div class="wall-calendar-wrap"><div class="wall-grid weekly">{headers}{"".join(cards)}</div></div>', unsafe_allow_html=True)

    elif view_mode == "Monthly calendar":
        # The month selector is rendered in page_field_availability. This function receives a full month of dates.
        if not dates_to_check:
            st.info("No dates available for the selected month.")
            return
        first_day = min(dates_to_check)
        month_num = first_day.month
        year = first_day.year
        first_month_day = date(year, month_num, 1)
        if month_num == 12:
            next_month = date(year + 1, 1, 1)
        else:
            next_month = date(year, month_num + 1, 1)
        last_day = next_month - timedelta(days=1)
        grid_start = first_month_day - timedelta(days=first_month_day.weekday())
        grid_end = last_day + timedelta(days=(6 - last_day.weekday()))
        headers = "".join([f'<div class="wall-weekday">{name}</div>' for name in ["Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun"]])
        cards = []
        current = grid_start
        while current <= grid_end:
            day_df = open_slots[open_slots["date_obj"] == current] if not open_slots.empty else pd.DataFrame()
            cards.append(day_card(current, day_df, muted=(current.month != month_num)))
            current += timedelta(days=1)
        st.markdown(f'<div class="wall-calendar-wrap"><div class="wall-grid monthly">{headers}{"".join(cards)}</div></div>', unsafe_allow_html=True)


def page_conflicts():
    st.title("Conflict Checker")
    report = conflict_report()
    if report.empty:
        st.success("No conflicts found under the current rules.")
    else:
        st.warning(f"Found {len(report)} potential conflicts or warnings.")
        sev = st.multiselect("Severity", sorted(report.severity.unique()), default=sorted(report.severity.unique()))
        st.dataframe(report[report.severity.isin(sev)], use_container_width=True, hide_index=True)




def _clean_roster_value(value) -> str:
    if value is None or pd.isna(value):
        return ""
    text = str(value).strip()
    return "" if text.lower() in {"nan", "none", "nat"} else text


def _norm_col_name(name: str) -> str:
    return "".join(ch for ch in str(name).lower() if ch.isalnum())


def _best_column(columns: list[str], candidates: list[str]) -> str | None:
    normalized = {_norm_col_name(c): c for c in columns}
    candidate_norms = [_norm_col_name(c) for c in candidates]
    for c in candidate_norms:
        if c in normalized:
            return normalized[c]
    for norm, original in normalized.items():
        for c in candidate_norms:
            if c and c in norm:
                return original
    return None


def _safe_int(value) -> int | None:
    text = _clean_roster_value(value)
    if not text:
        return None
    try:
        return int(float(text))
    except Exception:
        digits = "".join(ch for ch in text if ch.isdigit())
        return int(digits) if digits else None


def _unique_family_code(parent_name: str, player_name: str, division: str, team_number: int | None) -> str:
    base_text = f"{parent_name} {player_name} {division} {team_number or ''}"
    base = "".join(ch.upper() for ch in base_text if ch.isalnum())[:14] or f"FAM{datetime.now().strftime('%H%M%S')}"
    code = base
    i = 1
    while scalar("SELECT id FROM families WHERE family_code=?", (code,)) is not None:
        i += 1
        code = f"{base[:10]}{i:03d}"
    return code



def _unique_family_code_in_conn(con, parent_name: str, player_name: str, division: str, team_number: int | None) -> str:
    base_text = f"{parent_name} {player_name} {division} {team_number or ''}"
    base = "".join(ch.upper() for ch in base_text if ch.isalnum())[:14] or f"FAM{datetime.now().strftime('%H%M%S')}"
    code = base
    i = 1
    while con.execute("SELECT id FROM families WHERE family_code=?", (code,)).fetchone() is not None:
        i += 1
        code = f"{base[:10]}{i:03d}"
    return code

def _infer_team_number(division: str, team_name: str, team_number) -> int | None:
    n = _safe_int(team_number)
    if n is not None:
        return n
    if division and team_name:
        hit = scalar(
            "SELECT team_number FROM teams WHERE lower(division)=lower(?) AND lower(team_name)=lower(?)",
            (division, team_name),
        )
        if hit is not None:
            return int(hit)
        # allow partial match because sponsor names sometimes have punctuation or abbreviations
        teams = q("SELECT team_number, team_name FROM teams WHERE lower(division)=lower(?)", (division,))
        for _, t in teams.iterrows():
            tn = str(t.team_name).lower()
            needle = team_name.lower()
            if needle in tn or tn in needle:
                return int(t.team_number)
    return None


def parent_roster_master_df() -> pd.DataFrame:
    return q("SELECT * FROM parent_roster_master ORDER BY season_year DESC, imported_at DESC, division, team_number, player_name, id")


def _roster_import_ui() -> None:
    st.subheader("Player / parent roster import")
    st.caption("Upload a spreadsheet with players and their parent contact info. The app stores the full sheet as a master roster and can also create parent/family records for chowhut.")
    roster_year = st.number_input("Roster season year", min_value=2000, max_value=2100, value=max(date.today().year, 2026), step=1, help="Use this to build a multi-year roster database and filter current/past seasons later.")

    uploaded = st.file_uploader("Upload player-parent spreadsheet", type=["xlsx", "xls", "csv"], key="parent_roster_upload")
    if uploaded is None:
        st.info("Upload an Excel or CSV roster. Suggested columns: Division, Team #, Team, Player, Grade, Age, Parent 1, Parent 1 Email, Parent 1 Phone, Parent 2, Parent 2 Email, Parent 2 Phone.")
    else:
        try:
            if uploaded.name.lower().endswith(".csv"):
                sheets = {"CSV": pd.read_csv(uploaded)}
            else:
                sheets = pd.read_excel(uploaded, sheet_name=None)
        except Exception as exc:
            st.error(f"Could not read that roster file: {exc}")
            sheets = {}

        if sheets:
            sheet_names = list(sheets.keys())
            selected_sheet = st.selectbox("Sheet to import", sheet_names, key="roster_sheet_select")
            raw = sheets[selected_sheet].dropna(how="all").copy()
            raw.columns = [str(c).strip() for c in raw.columns]
            st.markdown("#### Preview")
            st.dataframe(raw.head(25), use_container_width=True, hide_index=True)

            columns = [""] + list(raw.columns)
            auto = {
                "Division": _best_column(list(raw.columns), ["division", "league", "level"]),
                "Team #": _best_column(list(raw.columns), ["team #", "team no", "team number", "team_number", "team"]),
                "Team name": _best_column(list(raw.columns), ["team name", "team_name", "sponsor", "team"]),
                "Player": _best_column(list(raw.columns), ["player", "player name", "child", "child name", "kid", "kid name"]),
                "Grade": _best_column(list(raw.columns), ["grade", "school grade"]),
                "Age": _best_column(list(raw.columns), ["age", "age group", "birth year"]),
                "Parent 1": _best_column(list(raw.columns), ["parent 1", "parent1", "parent", "mother", "father", "guardian 1", "guardian"]),
                "Parent 1 email": _best_column(list(raw.columns), ["parent 1 email", "parent1 email", "email", "email 1", "guardian 1 email"]),
                "Parent 1 phone": _best_column(list(raw.columns), ["parent 1 phone", "parent1 phone", "phone", "cell", "cell phone", "mobile", "guardian 1 phone"]),
                "Parent 2": _best_column(list(raw.columns), ["parent 2", "parent2", "guardian 2", "secondary parent"]),
                "Parent 2 email": _best_column(list(raw.columns), ["parent 2 email", "parent2 email", "email 2", "guardian 2 email"]),
                "Parent 2 phone": _best_column(list(raw.columns), ["parent 2 phone", "parent2 phone", "phone 2", "cell 2", "guardian 2 phone"]),
                "Notes": _best_column(list(raw.columns), ["notes", "comments", "comment"]),
            }

            st.markdown("#### Column matching")
            m1, m2, m3 = st.columns(3)
            mapping = {}
            labels = list(auto.keys())
            for idx, label in enumerate(labels):
                container = [m1, m2, m3][idx % 3]
                default_col = auto.get(label) or ""
                default_index = columns.index(default_col) if default_col in columns else 0
                mapping[label] = container.selectbox(label, columns, index=default_index, key=f"roster_map_{label}")

            create_family_records = st.toggle("Create / update chowhut family records from this roster", value=True, help="When on, each listed parent becomes a family/contact row tied to the player's team.")
            replace_master = st.toggle("Clear previous master roster before import for this year", value=False, help="Use this when the uploaded sheet should replace the current master roster for the selected season year. Other years stay saved.")
            import_btn = st.button("Import roster", type="primary", use_container_width=True)

            if import_btn:
                required = ["Division", "Player", "Parent 1"]
                missing = [x for x in required if not mapping.get(x)]
                if missing:
                    st.error("Please map these required fields first: " + ", ".join(missing))
                else:
                    batch = f"{datetime.now().strftime('%Y%m%d-%H%M%S')} | {uploaded.name} | {selected_sheet}"
                    inserted_master = 0
                    inserted_families = 0
                    skipped_family_rows = 0
                    with connect() as con:
                        if replace_master:
                            con.execute("DELETE FROM parent_roster_master WHERE season_year=?", (int(roster_year),))
                        for row_num, (_, row) in enumerate(raw.iterrows(), start=2):
                            def val(label: str) -> str:
                                col = mapping.get(label)
                                return _clean_roster_value(row.get(col)) if col else ""

                            division = val("Division")
                            team_name = val("Team name")
                            team_number = _infer_team_number(division, team_name, val("Team #"))
                            player_name = val("Player")
                            grade = val("Grade")
                            age = val("Age")
                            p1 = val("Parent 1")
                            p1_email = val("Parent 1 email")
                            p1_phone = val("Parent 1 phone")
                            p2 = val("Parent 2")
                            p2_email = val("Parent 2 email")
                            p2_phone = val("Parent 2 phone")
                            notes = val("Notes")
                            raw_json = json.dumps({str(k): _clean_roster_value(v) for k, v in row.to_dict().items()}, ensure_ascii=False)

                            if not (division or player_name or p1 or p2):
                                continue
                            con.execute(
                                """
                                INSERT INTO parent_roster_master(season_year, import_batch, source_file, sheet_name, row_number, player_name, division, team_number, team_name, grade, age, parent1_name, parent1_email, parent1_phone, parent2_name, parent2_email, parent2_phone, notes, raw_json)
                                VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)
                                """,
                                (int(roster_year), batch, uploaded.name, selected_sheet, row_num, player_name, division, team_number, team_name, grade, age, p1, p1_email, p1_phone, p2, p2_email, p2_phone, notes, raw_json),
                            )
                            inserted_master += 1

                            if create_family_records and division and team_number and player_name:
                                for parent_name, email, phone in [(p1, p1_email, p1_phone), (p2, p2_email, p2_phone)]:
                                    if not parent_name:
                                        continue
                                    exists = con.execute(
                                        """
                                        SELECT id FROM families
                                        WHERE lower(parent_name)=lower(?) AND lower(COALESCE(player_name,''))=lower(?)
                                          AND lower(division)=lower(?) AND team_number=?
                                        """,
                                        (parent_name, player_name, division, int(team_number)),
                                    ).fetchone()
                                    if exists:
                                        con.execute(
                                            "UPDATE families SET email=COALESCE(NULLIF(?,''), email), phone=COALESCE(NULLIF(?,''), phone), notes=COALESCE(NULLIF(?,''), notes) WHERE id=?",
                                            (email, phone, notes, int(exists[0])),
                                        )
                                        skipped_family_rows += 1
                                    else:
                                        code = _unique_family_code(parent_name, player_name, division, team_number)
                                        con.execute(
                                            "INSERT INTO families(parent_name,email,phone,division,team_number,player_name,family_code,exempt,notes) VALUES (?,?,?,?,?,?,?,?,?)",
                                            (parent_name, email, phone, division, int(team_number), player_name, code, 0, notes),
                                        )
                                        inserted_families += 1
                        con.commit()
                    st.success(f"Imported {inserted_master} roster row(s). Created {inserted_families} family/contact row(s). Updated/skipped {skipped_family_rows} existing family row(s).")
                    st.rerun()

    st.markdown("### Master roster list")
    roster = parent_roster_master_df()
    if roster.empty:
        st.info("No master roster rows have been imported yet.")
        return

    f0, f1, f2, f3, f4 = st.columns([0.8, 1.2, 1, 1, 1.4])
    years = sorted([int(x) for x in roster["season_year"].dropna().unique().tolist()]) if "season_year" in roster else []
    selected_years = f0.multiselect("Season year", years, default=years[-1:] if years else [], key="roster_filter_year", help="Filter current or past seasons. Leave empty to show all saved years.")
    batches = sorted(roster["import_batch"].dropna().unique().tolist())
    selected_batches = f1.multiselect("Import batch", batches, default=batches, key="roster_filter_batch")
    divs = sorted(roster["division"].dropna().unique().tolist())
    selected_divs = f2.multiselect("Division", divs, default=divs, key="roster_filter_div")
    teams = sorted([int(x) for x in roster["team_number"].dropna().unique().tolist()]) if "team_number" in roster else []
    selected_teams = f3.multiselect("Team #", teams, default=teams, key="roster_filter_team")
    search = f4.text_input("Search player, parent, email, phone", key="roster_filter_search")

    f5, f6, f7, f8 = st.columns(4)
    grades = sorted([str(x) for x in roster["grade"].dropna().unique().tolist() if str(x).strip()])
    selected_grades = f5.multiselect("Grade", grades, default=grades, key="roster_filter_grade")
    ages = sorted([str(x) for x in roster["age"].dropna().unique().tolist() if str(x).strip()])
    selected_ages = f6.multiselect("Age", ages, default=ages, key="roster_filter_age")
    show_raw = f7.toggle("Show raw import JSON", value=False, help="Useful for troubleshooting unusual columns from the original spreadsheet.")
    show_contact = f8.toggle("Show parent contact columns", value=True)

    view = roster.copy()
    if selected_years:
        view = view[view["season_year"].fillna(-1).astype(int).isin(selected_years)]
    if selected_batches:
        view = view[view["import_batch"].isin(selected_batches)]
    if selected_divs:
        view = view[view["division"].isin(selected_divs)]
    if selected_teams:
        view = view[view["team_number"].fillna(-1).astype(int).isin(selected_teams)]
    if selected_grades:
        view = view[view["grade"].fillna("").astype(str).isin(selected_grades)]
    if selected_ages:
        view = view[view["age"].fillna("").astype(str).isin(selected_ages)]
    if search:
        needle = search.lower()
        search_cols = ["player_name", "parent1_name", "parent1_email", "parent1_phone", "parent2_name", "parent2_email", "parent2_phone", "team_name", "notes"]
        view = view[view.apply(lambda r: needle in " ".join(str(r.get(c, "")) for c in search_cols).lower(), axis=1)]

    base_cols = ["id", "season_year", "imported_at", "source_file", "sheet_name", "row_number", "division", "team_number", "team_name", "player_name", "grade", "age"]
    contact_cols = ["parent1_name", "parent1_email", "parent1_phone", "parent2_name", "parent2_email", "parent2_phone"]
    other_cols = ["notes", "import_batch"]
    cols = [c for c in base_cols + (contact_cols if show_contact else []) + other_cols + (["raw_json"] if show_raw else []) if c in view.columns]
    st.caption(f"Showing {len(view)} of {len(roster)} imported roster row(s).")
    st.dataframe(view[cols], use_container_width=True, hide_index=True)
    c1, c2, c3 = st.columns(3)
    c1.download_button("Download filtered master roster CSV", view.to_csv(index=False).encode("utf-8"), "master_parent_roster_filtered.csv", "text/csv", use_container_width=True)
    c2.download_button("Download full master roster CSV", roster.to_csv(index=False).encode("utf-8"), "master_parent_roster_full.csv", "text/csv", use_container_width=True)
    with c3:
        delete_confirm = st.checkbox("Confirm roster delete", key="delete_master_roster_confirm")
        if st.button("Delete master roster", disabled=not delete_confirm, use_container_width=True):
            with connect() as con:
                con.execute("DELETE FROM parent_roster_master")
                con.commit()
            st.warning("Master roster rows deleted. Existing family/contact rows were not deleted.")
            st.rerun()


def page_roster_list():
    st.title("Roster List")
    st.caption("Import player/parent spreadsheets and keep a searchable multi-year roster database separate from chowhut operations.")
    _roster_import_ui()


def page_chowhut_admin():
    st.title("Chowhut Admin")
    st.caption("Manage parent roster, shift coverage, fair rotation, watch-field eligibility, confirmations, and exports from one clean control center.")

    shifts = q("SELECT * FROM chowhut_shifts ORDER BY shift_date, shift_start")
    families = families_df()
    assignments = shift_assignments_df()
    violations = chowhut_rule_violations()

    assigned_rows = assignments.dropna(subset=["assignment_id"]) if not assignments.empty and "assignment_id" in assignments.columns else pd.DataFrame()
    total_shifts = len(shifts)
    total_required = int(shifts["required_count"].fillna(1).sum()) if not shifts.empty and "required_count" in shifts.columns else 0
    total_assigned = len(assigned_rows)
    open_needed = max(0, total_required - total_assigned)
    confirmed = 0
    if not assigned_rows.empty:
        confirmed = int(((assigned_rows["confirmed_by_coach"].fillna(0).astype(int) == 1) & (assigned_rows["confirmed_by_admin"].fillna(0).astype(int) == 1)).sum())

    k1, k2, k3, k4, k5 = st.columns(5)
    k1.metric("Shifts", total_shifts)
    k2.metric("Needed spots", total_required)
    k3.metric("Assigned", total_assigned)
    k4.metric("Still open", open_needed)
    k5.metric("Fully confirmed", confirmed)

    if not violations.empty:
        st.warning(f"{len(violations)} watch-field issue(s) need review.")
    elif total_shifts > 0:
        st.success("Chowhut coverage has no watch-field rule violations right now.")

    tabs = st.tabs(["Coverage board", "Assign shifts", "Families", "Confirmations", "Settings & exports"])

    with tabs[0]:
        st.subheader("Coverage board")
        st.caption("Use this as the main operating view. Filter the board, find open shifts, and check whether each shift has enough coverage.")
        if shifts.empty:
            st.info("No chowhut shifts exist yet. Use the setup tools on the Assign shifts tab to create them from game dates or add them manually.")
        else:
            c1, c2, c3, c4 = st.columns(4)
            start_default = pd.to_datetime(shifts["shift_date"]).min().date()
            end_default = pd.to_datetime(shifts["shift_date"]).max().date()
            board_start = c1.date_input("Start", value=start_default, key="chow_board_start")
            board_end = c2.date_input("End", value=end_default, key="chow_board_end")
            status_options = ["Open / needs coverage", "Covered", "Overfilled", "All"]
            board_status = c3.selectbox("Coverage", status_options, key="chow_board_status")
            show_detail = c4.toggle("Show parent details", value=True, help="Turn this off when you want a cleaner shift-only view.")

            board = assignments.copy()
            if board.empty:
                board = shifts.copy()
                board["assigned_count"] = 0
                board["coverage_status"] = "Open / needs coverage"
            else:
                counts = assigned_rows.groupby("shift_id").size().rename("assigned_count").reset_index() if not assigned_rows.empty else pd.DataFrame(columns=["shift_id", "assigned_count"])
                base = shifts.rename(columns={"id": "shift_id"}).merge(counts, on="shift_id", how="left")
                base["assigned_count"] = base["assigned_count"].fillna(0).astype(int)
                base["coverage_status"] = base.apply(lambda r: "Open / needs coverage" if int(r.assigned_count) < int(r.required_count or 1) else ("Overfilled" if int(r.assigned_count) > int(r.required_count or 1) else "Covered"), axis=1)
                if show_detail:
                    board = board.merge(base[["shift_id", "assigned_count", "coverage_status"]], on="shift_id", how="left")
                else:
                    board = base

            date_col = "shift_date"
            board[date_col] = board[date_col].astype(str)
            board = board[(pd.to_datetime(board[date_col]).dt.date >= board_start) & (pd.to_datetime(board[date_col]).dt.date <= board_end)]
            if board_status != "All" and "coverage_status" in board.columns:
                board = board[board["coverage_status"] == board_status]

            cols = [c for c in ["coverage_status", "shift_date", "shift_start", "shift_end", "label", "required_count", "assigned_count", "parent_name", "division", "team_number", "team_name", "player_name", "assignment_status", "confirmed_by_coach", "confirmed_by_admin"] if c in board.columns]
            st.dataframe(pretty_columns(board[cols] if cols else board), use_container_width=True, hide_index=True)
            st.download_button("Download coverage board CSV", data=board.to_csv(index=False).encode("utf-8"), file_name="chowhut_coverage_board.csv", mime="text/csv")

            if not board.empty and "coverage_status" in board.columns:
                need = board[board["coverage_status"] == "Open / needs coverage"]
                if not need.empty:
                    st.markdown("### Needs coverage")
                    need_cols = [c for c in ["shift_id", "shift_date", "shift_start", "shift_end", "label", "required_count", "assigned_count"] if c in need.columns]
                    st.dataframe(pretty_columns(need[need_cols].drop_duplicates() if need_cols else need), use_container_width=True, hide_index=True)

    with tabs[1]:
        st.subheader("Assign shifts")
        st.caption("Create shifts, auto-fill eligible families, or manually assign a family to a shift.")
        excl = st.toggle(
            "Exclude coach spouses/families from auto-selection",
            value=is_on("avoid_coach_families_chowhut", "0"),
            help="When on, auto-assignment skips families marked in notes as coach/coach spouse and families whose contact information matches the team coach. Manual assignment still works.",
            key="exclude_coach_families_assign_tab",
        )
        if excl != is_on("avoid_coach_families_chowhut", "0"):
            set_setting("avoid_coach_families_chowhut", "1" if excl else "0")
            st.success("Coach-family auto-selection setting saved.")
            st.rerun()
        c1, c2, c3 = st.columns(3)
        if c1.button("Generate shifts from game dates", use_container_width=True, help="Creates standard weeknight/Saturday chowhut shifts from the current game schedule. Existing matching shifts are not duplicated."):
            made = generate_default_chowhut_shifts()
            st.success(f"Created {made} new shift(s).")
            st.rerun()
        if c2.button("Auto-assign eligible families", use_container_width=True, help="Fills open shifts with families whose child plays on the configured watch field, unless your league-wide switches allow an override."):
            made = auto_assign_chowhut()
            st.success(f"Created {made} assignment(s).")
            st.rerun()
        if c3.button("Refresh", use_container_width=True):
            st.rerun()

        if st.button("Generate shifts + auto-assign eligible families", use_container_width=True, help="One-click setup: create standard chowhut shifts from game dates, then assign eligible families using the watch-field rule."):
            new_shifts = generate_default_chowhut_shifts()
            new_assignments = auto_assign_chowhut()
            st.success(f"Created {new_shifts} shift(s) and {new_assignments} assignment(s).")
            st.rerun()

        with st.expander("Load workbook chowhut dates for demo testing", expanded=True):
            st.caption("This loads the 2026 concessions/chowhut sheet you provided, creates demo parent/family records by assigned team, assigns the shifts, and releases one shift to the bank so you can test the parent bid workflow immediately.")
            d1, d2, d3 = st.columns([1, 1, 1])
            clear_demo = d1.toggle("Clear current chowhut demo data first", value=True, help="Removes existing chowhut shifts, assignments, trades, and demo families before loading the workbook concessions dates.")
            bank_demo = d2.toggle("Put one demo shift in the bank", value=True, help="Creates one banked shift so another demo family can request it from the ChowHut Trader.")
            d3.write("")
            d3.write("")
            if d3.button("Load 2026 chowhut demo", use_container_width=True):
                shifts_loaded, assignments_loaded, banked, demo_codes = seed_chowhut_from_workbook(DEFAULT_WORKBOOK, clear_existing=clear_demo, create_bank_demo=bank_demo)
                st.session_state["demo_chowhut_codes"] = demo_codes
                st.success(f"Loaded {shifts_loaded} workbook chowhut date(s), created/linked {assignments_loaded} assignment(s), and banked {banked} shift(s) for testing.")
                st.rerun()
            demo_codes = st.session_state.get("demo_chowhut_codes")
            if isinstance(demo_codes, pd.DataFrame) and not demo_codes.empty:
                st.markdown("**Demo ChowHut Trader family codes**")
                st.caption("Use one family code to log into ChowHut Trader, then use another code to test a bank claim/swap.")
                st.dataframe(demo_codes, use_container_width=True, hide_index=True)
                st.download_button("Download demo family codes", demo_codes.to_csv(index=False).encode("utf-8"), "demo_chowhut_family_codes.csv", "text/csv")
            else:
                recent_demo = q("""
                    SELECT family_code, parent_name AS parent, division, team_number, player_name
                    FROM families
                    WHERE notes LIKE '%Demo family generated from concessions workbook%'
                    ORDER BY division, team_number, parent_name
                """)
                if not recent_demo.empty:
                    st.markdown("**Demo ChowHut Trader family codes**")
                    st.caption("Use these codes in the ChowHut Trader to test assigned shifts, the shift bank, and swap offers.")
                    st.dataframe(recent_demo, use_container_width=True, hide_index=True)
                    st.download_button("Download demo family codes", recent_demo.to_csv(index=False).encode("utf-8"), "demo_chowhut_family_codes.csv", "text/csv")

        st.markdown("### Assigned dates and verification")
        st.caption("Use this table to manually verify each assigned chowhut team against the game they are covering and the field where that team's child is playing.")
        verify_df = chowhut_assignment_verification_df()
        if verify_df.empty:
            st.info("No shifts or assignments exist yet. Generate shifts from game dates, then auto-assign eligible families.")
        else:
            v1, v2, v3 = st.columns([1, 1, 1])
            try:
                v_start_default = pd.to_datetime(verify_df["shift_date"]).min().date()
                v_end_default = pd.to_datetime(verify_df["shift_date"]).max().date()
            except Exception:
                v_start_default = date.today()
                v_end_default = date.today()
            v_start = v1.date_input("Verify start", value=v_start_default, key="chow_verify_start")
            v_end = v2.date_input("Verify end", value=v_end_default, key="chow_verify_end")
            status_choices = ["All"] + sorted([x for x in verify_df["coverage"].dropna().unique().tolist() if x])
            v_status = v3.selectbox("Verification status", status_choices, key="chow_verify_status")
            verify_view = verify_df.copy()
            verify_view["shift_date_dt"] = pd.to_datetime(verify_view["shift_date"]).dt.date
            verify_view = verify_view[(verify_view["shift_date_dt"] >= v_start) & (verify_view["shift_date_dt"] <= v_end)]
            if v_status != "All":
                verify_view = verify_view[verify_view["coverage"] == v_status]
            verify_view = verify_view.drop(columns=["shift_date_dt"], errors="ignore")
            summary = verify_view.groupby("coverage").size().reset_index(name="count") if not verify_view.empty else pd.DataFrame()
            if not summary.empty:
                st.dataframe(pretty_columns(summary), use_container_width=True, hide_index=True)
            show_cols = [c for c in ["coverage", "verify", "shift_date", "shift_time", "shift_label", "assigned_team", "assigned_family", "player", "watch_field", "child_team_game", "all_games_during_shift", "coach_confirmed", "admin_confirmed"] if c in verify_view.columns]
            st.dataframe(pretty_columns(verify_view[show_cols]), use_container_width=True, hide_index=True)
            st.download_button("Download assignment verification CSV", verify_view.to_csv(index=False).encode("utf-8"), "chowhut_assignment_verification.csv", "text/csv")

        with st.expander("Add one shift manually", expanded=False):
            m1, m2, m3, m4 = st.columns(4)
            shift_date = m1.date_input("Date", value=date.today(), key="manual_chow_date")
            shift_start = m2.text_input("Start", value="5:15 PM", key="manual_chow_start")
            shift_end = m3.text_input("End", value="Close", key="manual_chow_end")
            req = m4.number_input("Needed", min_value=1, max_value=10, value=1, key="manual_chow_required")
            label = st.text_input("Label", value="Weeknight chowhut", key="manual_chow_label")
            notes = st.text_input("Notes", key="manual_chow_notes")
            if st.button("Add shift", key="add_chow_shift"):
                with connect() as con:
                    con.execute("INSERT INTO chowhut_shifts(shift_date, shift_start, shift_end, label, required_count, notes) VALUES (?,?,?,?,?,?)", (shift_date.isoformat(), shift_start, shift_end, label, int(req), notes))
                    con.commit()
                st.success("Shift added.")
                st.rerun()

        st.markdown("### Manual assignment")
        shifts = q("SELECT * FROM chowhut_shifts ORDER BY shift_date, shift_start")
        families = families_df()
        if shifts.empty or families.empty:
            st.info("Add at least one shift and one family before assigning manually.")
        else:
            s1, s2 = st.columns([2, 1])
            shift_label = s1.selectbox("Shift", shifts.apply(lambda r: f"{int(r.id)} | {r.shift_date} | {r.shift_start}-{r.shift_end} | {r.label or ''}", axis=1), key="manual_assign_shift")
            shift_id = int(str(shift_label).split("|")[0].strip())
            show_all = s2.toggle("Show ineligible families", value=False, help="Eligible families follow the current watch-field rule. Turn this on for manual overrides.")
            with connect() as con:
                selected_shift = con.execute("SELECT * FROM chowhut_shifts WHERE id=?", (shift_id,)).fetchone()
            eligible = eligible_families_for_shift(selected_shift)
            pool = families.copy() if show_all else eligible.copy()
            if pool.empty:
                st.warning("No eligible families were found for this shift under the current rule setup.")
            else:
                p1, p2, p3 = st.columns(3)
                div_filter = p1.multiselect("Division", sorted(pool["division"].dropna().unique()), default=sorted(pool["division"].dropna().unique()), key="assign_div_filter")
                if div_filter:
                    pool = pool[pool["division"].isin(div_filter)]
                team_choices = sorted([int(x) for x in pool["team_number"].dropna().unique()]) if not pool.empty else []
                team_filter = p2.multiselect("Team #", team_choices, default=team_choices, key="assign_team_filter")
                if team_filter:
                    pool = pool[pool["team_number"].astype(int).isin(team_filter)]
                search = p3.text_input("Search parent/player", key="assign_family_search")
                if search:
                    mask = pool["parent_name"].fillna("").str.contains(search, case=False, na=False) | pool["player_name"].fillna("").str.contains(search, case=False, na=False)
                    pool = pool[mask]
                preview_cols = [c for c in ["id", "parent_name", "player_name", "division", "team_number", "team_name", "watch_field", "child_game_on_watch_field", "current_family_duties", "current_team_duties", "email", "phone"] if c in pool.columns]
                st.dataframe(pretty_columns(pool[preview_cols]), use_container_width=True, hide_index=True)
                if not pool.empty:
                    fam_label = st.selectbox("Family to assign", pool.apply(lambda r: f"{int(r.id)} | {r.parent_name} | {r.division} Team {int(r.team_number)}", axis=1), key="manual_assign_family")
                    fid = int(str(fam_label).split("|")[0].strip())
                    if st.button("Create assignment", key="create_chow_assignment", use_container_width=True):
                        frow = families[families.id == fid].iloc[0]
                        with connect() as con:
                            con.execute("INSERT OR IGNORE INTO chowhut_assignments(shift_id,family_id,assigned_team_division,assigned_team_number) VALUES (?,?,?,?)", (shift_id, fid, frow.division, int(frow.team_number)))
                            con.commit()
                        st.success("Assignment created.")
                        st.rerun()

        with st.expander("Edit shift table", expanded=False):
            shifts = q("SELECT * FROM chowhut_shifts ORDER BY shift_date, shift_start")
            edited_shifts = st.data_editor(shifts, num_rows="dynamic", use_container_width=True, key="shifts_editor_clean")
            if st.button("Save shift table", key="save_chow_shifts"):
                save_edited_table("chowhut_shifts", edited_shifts)
                st.success("Shifts saved.")
                st.rerun()

    with tabs[2]:
        st.subheader("Families")
        st.caption("Keep parent contact info, player/team linkage, family codes, and exemptions here.")
        with st.expander("Quick add family", expanded=True):
            c1, c2, c3, c4 = st.columns(4)
            parent = c1.text_input("Parent", key="quick_parent")
            phone = c2.text_input("Cell", key="quick_phone")
            email = c3.text_input("Email", key="quick_email")
            code = c4.text_input("Code", value=f"FAM{datetime.now().strftime('%H%M%S')}", key="quick_family_code")
            c5, c6, c7, c8 = st.columns(4)
            div = c5.selectbox("Division", DIVISIONS, key="quick_div_clean")
            team = c6.number_input("Team #", min_value=1, max_value=99, value=1, key="quick_team_clean")
            player = c7.text_input("Player", key="quick_player")
            exempt = c8.toggle("Exempt", value=False, help="Exempt families are skipped by auto-assignment.")
            notes = st.text_input("Notes", key="quick_family_notes")
            if st.button("Add family", key="add_family_clean", use_container_width=True) and parent and code:
                with connect() as con:
                    con.execute("INSERT INTO families(parent_name,email,phone,division,team_number,player_name,family_code,exempt,notes) VALUES (?,?,?,?,?,?,?,?,?)", (parent, email, phone, div, int(team), player, code, 1 if exempt else 0, notes))
                    con.commit()
                st.success("Family added.")
                st.rerun()

        families = families_df()
        if families.empty:
            st.info("No families have been added yet.")
        else:
            f1, f2, f3 = st.columns(3)
            divs = sorted(families["division"].dropna().unique())
            fam_div_filter = f1.multiselect("Division filter", divs, default=divs, key="fam_div_filter_clean")
            fam_search = f2.text_input("Search", key="fam_search_clean")
            show_exempt = f3.toggle("Show exempt", value=True, key="show_exempt_families")
            fam_view = families.copy()
            if fam_div_filter:
                fam_view = fam_view[fam_view["division"].isin(fam_div_filter)]
            if fam_search:
                fam_view = fam_view[fam_view.apply(lambda r: fam_search.lower() in " ".join([str(r.get(c, "")) for c in ["parent_name", "player_name", "email", "phone", "team_name"]]).lower(), axis=1)]
            if not show_exempt and "exempt" in fam_view.columns:
                fam_view = fam_view[fam_view["exempt"].fillna(0).astype(int) == 0]
            display_cols = [c for c in ["id", "parent_name", "phone", "email", "division", "team_number", "team_name", "player_name", "family_code", "exempt", "notes"] if c in fam_view.columns]
            st.dataframe(fam_view[display_cols], use_container_width=True, hide_index=True)
            st.download_button("Download families CSV", fam_view.to_csv(index=False).encode("utf-8"), "chowhut_families.csv", "text/csv")

            with st.expander("Advanced family table edit", expanded=False):
                edited_fam = st.data_editor(families, num_rows="dynamic", use_container_width=True, key="fam_editor_clean")
                if st.button("Save family table", key="save_fam_table_clean"):
                    cols = ["id", "parent_name", "email", "phone", "division", "team_number", "player_name", "family_code", "exempt", "notes"]
                    save_edited_table("families", edited_fam[[c for c in cols if c in edited_fam.columns]])
                    st.success("Families saved.")
                    st.rerun()

        st.markdown("### Team duty summary")
        if not assigned_rows.empty:
            team_summary = assigned_rows.groupby(["division", "team_number", "team_name"], dropna=False).agg(assignments=("assignment_id", "count"), families_used=("family_id", "nunique"), coach_confirmed=("confirmed_by_coach", "sum"), admin_confirmed=("confirmed_by_admin", "sum")).reset_index()
            st.dataframe(team_summary, use_container_width=True, hide_index=True)
        else:
            st.info("No assignments yet, so no team duty summary is available.")

    with tabs[3]:
        st.subheader("Confirmations")
        st.caption("Track coach/admin confirmation and mark missed or completed shifts.")
        assignments = shift_assignments_df()
        assigned_rows = assignments.dropna(subset=["assignment_id"]) if not assignments.empty and "assignment_id" in assignments.columns else pd.DataFrame()
        if assigned_rows.empty:
            st.info("No assignments to confirm yet.")
        else:
            pending = assigned_rows[(assigned_rows["confirmed_by_coach"].fillna(0).astype(int) == 0) | (assigned_rows["confirmed_by_admin"].fillna(0).astype(int) == 0)]
            st.markdown("### Pending confirmations")
            show = pending if not pending.empty else assigned_rows
            confirm_cols = [c for c in ["assignment_id", "shift_date", "shift_start", "shift_end", "parent_name", "division", "team_number", "team_name", "assignment_status", "confirmed_by_coach", "confirmed_by_admin"] if c in show.columns]
            st.dataframe(show[confirm_cols], use_container_width=True, hide_index=True)

            label_series = assigned_rows.apply(lambda r: f"{int(r.assignment_id)} | {r.shift_date} {r.shift_start}-{r.shift_end} | {r.parent_name}", axis=1)
            selected = st.selectbox("Update assignment", label_series, key="confirm_assignment_select")
            assignment_id = int(str(selected).split("|")[0].strip())
            a1, a2, a3, a4 = st.columns(4)
            if a1.button("Coach confirmed", use_container_width=True):
                with connect() as con:
                    con.execute("UPDATE chowhut_assignments SET confirmed_by_coach=1, status='completed' WHERE id=?", (assignment_id,))
                    con.commit()
                st.success("Coach confirmation saved.")
                st.rerun()
            if a2.button("Admin confirmed", use_container_width=True):
                with connect() as con:
                    con.execute("UPDATE chowhut_assignments SET confirmed_by_admin=1, status='completed' WHERE id=?", (assignment_id,))
                    con.commit()
                st.success("Admin confirmation saved.")
                st.rerun()
            if a3.button("Mark missed", use_container_width=True):
                with connect() as con:
                    con.execute("UPDATE chowhut_assignments SET status='missed' WHERE id=?", (assignment_id,))
                    con.commit()
                st.warning("Assignment marked missed.")
                st.rerun()
            if a4.button("Remove assignment", use_container_width=True):
                with connect() as con:
                    con.execute("DELETE FROM chowhut_assignments WHERE id=?", (assignment_id,))
                    con.commit()
                st.warning("Assignment removed.")
                st.rerun()

        st.markdown("### Rule violations")
        violations = chowhut_rule_violations()
        if violations.empty:
            st.success("No watch-field rule violations found.")
        else:
            st.dataframe(violations, use_container_width=True, hide_index=True)

    with tabs[4]:
        st.subheader("Settings & exports")
        st.caption("Chowhut operating rules and parent-facing ChowHut Trader settings live here instead of Admin Setup.")

        st.markdown("### Chowhut operating switches")
        chowhut_payload = render_setting_toggle_group(["Chowhut", "ChowHut Trader"], key_prefix="chowhut_admin_toggle")
        if st.button("Save chowhut settings", type="primary", use_container_width=True):
            save_setting_payload(chowhut_payload)
            st.success("Chowhut and ChowHut Trader settings saved.")
            st.rerun()

        st.markdown("### Exports")
        shifts = q("SELECT * FROM chowhut_shifts ORDER BY shift_date, shift_start")
        families = families_df()
        assignments = shift_assignments_df()
        e1, e2, e3 = st.columns(3)
        e1.download_button("Download shifts CSV", shifts.to_csv(index=False).encode("utf-8"), "chowhut_shifts.csv", "text/csv", use_container_width=True)
        e2.download_button("Download assignments CSV", assignments.to_csv(index=False).encode("utf-8"), "chowhut_assignments.csv", "text/csv", use_container_width=True)
        e3.download_button("Download families CSV", families.to_csv(index=False).encode("utf-8"), "chowhut_families.csv", "text/csv", use_container_width=True)

        with st.expander("Cleanup tools", expanded=False):
            st.warning("These actions change chowhut data. Use them carefully.")
            confirm_cleanup = st.checkbox("I understand these cleanup actions cannot be undone easily.", key="confirm_chow_cleanup")
            c1, c2 = st.columns(2)
            if c1.button("Delete all chowhut assignments", disabled=not confirm_cleanup, use_container_width=True):
                with connect() as con:
                    con.execute("DELETE FROM chowhut_assignments")
                    con.commit()
                st.warning("All assignments deleted.")
                st.rerun()
            if c2.button("Delete all chowhut shifts", disabled=not confirm_cleanup, use_container_width=True):
                with connect() as con:
                    con.execute("DELETE FROM chowhut_assignments")
                    con.execute("DELETE FROM chowhut_shifts")
                    con.commit()
                st.warning("All shifts and assignments deleted.")
                st.rerun()

def page_parent_portal():
    expired_count = expire_parent_shift_bids()
    st.title("ChowHut Trader")
    st.markdown(
        """
        <div class="trader-howto">
            <div class="trader-howto-title">How it works</div>
            <ol>
                <li><b>Enter your family code.</b> This opens only your family's chowhut information.</li>
                <li><b>Check My shifts.</b> See what you already have and what still needs coverage.</li>
                <li><b>Use Trade Shift.</b> After you hold a shift, you can browse released shifts and offer one of your shifts as a swap.</li>
                <li><b>Track the result.</b> The app shows whether the swap was accepted, denied, expired, or still needs approval.</li>
            </ol>
            <small>Parent names stay hidden in Trade Shift unless the league turns that setting on.</small>
        </div>
        """,
        unsafe_allow_html=True,
    )
    if expired_count:
        st.info(f"{expired_count} pending shift bid(s) expired automatically because the shift is within 48 hours.")

    if not is_on("parent_portal_enabled", "1"):
        st.warning("The ChowHut Trader is currently turned off by the league admin.")
        return

    code = st.text_input("Family code", help="Use the private family code assigned by the league. A production website would replace this with secure login or magic links.")
    if not code:
        st.info("Enter your family code to see your assignments, team coverage, and shift-trade options.")
        if is_on("parents_can_view_shift_bank", "1"):
            st.subheader("Trade Shift")
            st.caption("Log in with a family code and hold a committed shift to browse released shifts. Family names stay hidden.")
        return

    fam = q("SELECT * FROM families WHERE family_code=?", (code.strip(),))
    if fam.empty:
        st.error("Family code not found.")
        return
    f = fam.iloc[0]
    family_id = int(f.id)
    st.success(f"Welcome, {f.parent_name}. Team: {f.division} #{int(f.team_number)}")

    my_summary = assignment_summary_for_family(family_id, str(f.division))
    team_summary_all = team_chowhut_summary_df()
    my_team_summary = team_summary_all[(team_summary_all["division"] == f.division) & (team_summary_all["team_number"] == int(f.team_number))] if not team_summary_all.empty else pd.DataFrame()

    # Put clear, card-style navigation tabs immediately after login so parents see the portal sections first.
    st.markdown(
        """
        <div class="portal-section-header">
            <div>
                <div class="portal-section-title">Choose what you want to do</div>
                <div class="portal-section-help">Use the large buttons below to view your shifts, trade a shift, check scheduled team shifts, or review requests.</div>
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )
    tabs = st.tabs(["My Shifts", "Trade Shift", "Scheduled Team Shifts", "Request History", "How Trades Work"])

    with tabs[0]:
        st.subheader("My chowhut assignments")
        if is_on("parents_can_view_own_quota", "1"):
            st.caption(f"You are assigned to {my_summary['assigned']} shift(s). Completed: {my_summary['completed']}. Still needed: {my_summary['needed']}.")
        my_assignments = q(
            """
            SELECT a.id AS assignment_id, s.id AS shift_id, s.shift_date, s.shift_start, s.shift_end, s.label,
                   a.status, a.confirmed_by_coach, a.confirmed_by_admin, a.completion_note
            FROM chowhut_assignments a
            JOIN chowhut_shifts s ON s.id=a.shift_id
            WHERE a.family_id=?
            ORDER BY s.shift_date, s.shift_start
            """,
            (family_id,),
        )
        if my_assignments.empty:
            st.info("You do not have assigned shifts yet. Once the league assigns or you volunteer for a shift, it will show here.")
        else:
            st.dataframe(pretty_columns(portal_shift_display_df(my_assignments)), use_container_width=True, hide_index=True)
            st.info("To trade a shift, open the Trade Shift tab. That page has the full swap workflow in one place.")

            st.markdown("### Who is scheduled with my team?")
            st.caption("This shows the scheduled chowhut shifts for your team. Once a swap is accepted, the new parent assigned to that team shift appears here.")
            team_shift_view = scheduled_team_shifts_for_family(f)
            if team_shift_view.empty:
                st.write("No team shifts have been scheduled yet.")
            else:
                my_dates = set(my_assignments["shift_date"].astype(str).tolist()) if "shift_date" in my_assignments.columns else set()
                if my_dates and "shift_date" in team_shift_view.columns:
                    team_shift_view = team_shift_view[team_shift_view["shift_date"].astype(str).isin(my_dates)]
                cols = [c for c in ["shift_date", "shift_start", "shift_end", "label", "parent_name", "player_name", "status"] if c in team_shift_view.columns]
                team_shift_table = team_shift_view[cols].copy()
                if "shift_date" in team_shift_table.columns:
                    team_shift_table["shift_date"] = team_shift_table["shift_date"].apply(fmt_portal_date)
                st.dataframe(pretty_columns(team_shift_table), use_container_width=True, hide_index=True)

    with tabs[1]:
        st.subheader("Trade Shift")
        st.caption("Use this page to open one of your shifts for trade, browse released shifts, and offer one of your shifts as a swap.")

        my_assignments = q(
            """
            SELECT a.id AS assignment_id, s.id AS shift_id, s.shift_date, s.shift_start, s.shift_end, s.label,
                   a.status, a.confirmed_by_coach, a.confirmed_by_admin, a.completion_note
            FROM chowhut_assignments a
            JOIN chowhut_shifts s ON s.id=a.shift_id
            WHERE a.family_id=?
            ORDER BY s.shift_date, s.shift_start
            """,
            (family_id,),
        )

        incoming_swaps = q("""
            SELECT tr.id AS request_id, tr.status, tr.message, tr.admin_note, tr.offer_assignment_id,
                   sf.parent_name AS claiming_parent,
                   bank_shift.shift_date AS wanted_date, bank_shift.shift_start AS wanted_start, bank_shift.shift_end AS wanted_end, bank_shift.label AS wanted_label,
                   offer_shift.shift_date AS offered_date, offer_shift.shift_start AS offered_start, offer_shift.shift_end AS offered_end, offer_shift.label AS offered_label
            FROM trade_requests tr
            JOIN families sf ON sf.id=tr.to_family_id
            JOIN chowhut_assignments bank_a ON bank_a.id=tr.assignment_id
            JOIN chowhut_shifts bank_shift ON bank_shift.id=bank_a.shift_id
            LEFT JOIN chowhut_assignments offer_a ON offer_a.id=tr.offer_assignment_id
            LEFT JOIN chowhut_shifts offer_shift ON offer_shift.id=offer_a.shift_id
            WHERE tr.from_family_id=? AND tr.status='swap_pending_from_parent'
            ORDER BY tr.created_at DESC
        """, (family_id,))
        if not incoming_swaps.empty:
            st.markdown("### Offers on your open shifts")
            st.caption("Other families sent these offers for shifts you opened. Parent names stay hidden unless league settings allow them.")
            incoming_view = incoming_swaps.copy()
            if is_on("hide_bank_family_identity", "1"):
                incoming_view = incoming_view.drop(columns=["claiming_parent"], errors="ignore")
            for dc in ["wanted_date", "offered_date"]:
                if dc in incoming_view.columns:
                    incoming_view[dc] = incoming_view[dc].apply(fmt_portal_date)
            st.dataframe(pretty_columns(incoming_view), use_container_width=True, hide_index=True)
            swap_lookup = incoming_swaps.set_index("request_id").to_dict("index")

            def incoming_swap_label(request_id):
                r = swap_lookup.get(request_id, {})
                offered = f"{fmt_portal_date(r.get('offered_date'))} {r.get('offered_start','')}-{r.get('offered_end','')}"
                wanted = f"{fmt_portal_date(r.get('wanted_date'))} {r.get('wanted_start','')}-{r.get('wanted_end','')}"
                if is_on("hide_bank_family_identity", "1"):
                    return f"Offer: {offered} for your {wanted}"
                return f"{r.get('claiming_parent','Another family')} offers {offered} for your {wanted}"

            swap_id = st.selectbox(
                "Choose an offer to review",
                incoming_swaps["request_id"].astype(int).tolist(),
                format_func=incoming_swap_label,
                key="incoming_swap_pick_trade_tab",
            )
            b1, b2 = st.columns(2)
            if b1.button("Accept selected offer", use_container_width=True):
                next_status = "claim_pending" if is_on("parent_bank_claim_requires_admin", "1") else "approved"
                if next_status == "approved":
                    apply_trade_approval(swap_id, "Accepted by releasing parent.")
                else:
                    with connect() as con:
                        con.execute("UPDATE trade_requests SET status=?, admin_note=? WHERE id=?", (next_status, "Accepted by releasing parent; waiting for final approval.", swap_id))
                        con.commit()
                st.success("Swap accepted." + (" It now waits for final approval." if next_status != "approved" else " Assignments were swapped."))
                st.rerun()
            if b2.button("Decline selected offer", use_container_width=True):
                with connect() as con:
                    con.execute("UPDATE trade_requests SET status='banked', to_family_id=NULL, offer_assignment_id=NULL, admin_note=? WHERE id=?", ("Declined by releasing parent; shift returned to trade list.", swap_id))
                    con.commit()
                st.warning("Offer declined. Your released shift remains available for other bids.")
                st.rerun()

        if my_assignments.empty:
            st.warning("You need an assigned chowhut shift before you can trade. Once you have one, this page will let you open it for bids or offer it for another shift.")
        else:
            st.markdown("### 1. Choose one of your shifts")
            active_release_rows = q(
                """
                SELECT id, assignment_id, status, created_at, admin_note
                FROM trade_requests
                WHERE from_family_id=?
                  AND request_type='Shift bank release'
                  AND status IN ('banked','release_pending','swap_pending_from_parent','claim_pending')
                ORDER BY created_at DESC
                """,
                (family_id,),
            )
            open_map = {}
            if not active_release_rows.empty:
                open_map = {int(r.assignment_id): str(r.status) for _, r in active_release_rows.iterrows() if not pd.isna(r.assignment_id)}
            mine = my_assignments.copy()
            mine["trade_status"] = mine["assignment_id"].apply(lambda x: "Open for bids" if int(x) in open_map else "Private")
            my_table = mine[[c for c in ["shift_date", "shift_start", "shift_end", "label", "trade_status", "status"] if c in mine.columns]].copy()
            if "shift_date" in my_table.columns:
                my_table["shift_date"] = my_table["shift_date"].apply(fmt_portal_date)
            st.dataframe(pretty_columns(my_table), use_container_width=True, hide_index=True)

            assignment_lookup = my_assignments.set_index("assignment_id").to_dict("index")
            assignment_id = st.selectbox(
                "My shift",
                my_assignments["assignment_id"].astype(int).tolist(),
                format_func=lambda aid: fmt_portal_shift(assignment_lookup.get(aid, {})),
                key="trade_tab_my_shift_select",
            )
            active_release = q(
                """
                SELECT id, status, created_at, admin_note
                FROM trade_requests
                WHERE assignment_id=?
                  AND from_family_id=?
                  AND request_type='Shift bank release'
                  AND status IN ('banked','release_pending','swap_pending_from_parent','claim_pending')
                ORDER BY created_at DESC
                LIMIT 1
                """,
                (assignment_id, family_id),
            )
            c_keep, c_open = st.columns(2)
            with c_keep:
                st.markdown("**Keep this shift private**")
                st.caption("No one can offer a swap for this shift unless you open it.")
                if not active_release.empty:
                    if st.button("Stop accepting bids", use_container_width=True):
                        with connect() as con:
                            con.execute(
                                """
                                UPDATE trade_requests
                                SET status='closed', admin_note='Closed by parent. Parent will keep this shift.'
                                WHERE assignment_id=? AND from_family_id=? AND request_type='Shift bank release' AND status IN ('banked','release_pending','swap_pending_from_parent','claim_pending')
                                """,
                                (assignment_id, family_id),
                            )
                            con.commit()
                        st.success("Bidding is closed. You are keeping this shift.")
                        st.rerun()
                else:
                    st.info("This shift is private right now.")
            with c_open:
                st.markdown("**Open this shift for trade bids**")
                st.caption("Other families can offer one of their assigned shifts. You decide whether to accept.")
                if not is_on("parents_can_release_to_bank", "1"):
                    st.info("The league has turned off parent releases.")
                elif not active_release.empty:
                    st.success("This shift is already open for bids.")
                else:
                    release_note = st.text_area("Optional note", key="release_note_trade_tab", disabled=not is_on("allow_parent_notes_on_requests", "1"))
                    if st.button("Open selected shift for bids", use_container_width=True):
                        status = "release_pending" if is_on("parent_bank_release_requires_admin", "0") else "banked"
                        with connect() as con:
                            con.execute(
                                """
                                INSERT INTO trade_requests(assignment_id, from_family_id, request_type, message, status)
                                VALUES (?, ?, 'Shift bank release', ?, ?)
                                """,
                                (assignment_id, family_id, release_note if is_on("allow_parent_notes_on_requests", "1") else "", status),
                            )
                            con.commit()
                        st.success("This shift is open for bids." if status == "banked" else "Release request sent for admin approval.")
                        st.rerun()

        st.markdown("### 2. Browse released shifts")
        if is_on("require_assigned_shift_before_bank_browse", "1") and my_assignments.empty:
            st.warning("You need to commit to at least one chowhut shift before you can browse or request released shifts.")
        elif not is_on("parents_can_view_shift_bank", "1"):
            st.info("Trade Shift is currently hidden by league settings.")
        else:
            bank = q("""
                SELECT tr.id AS request_id, tr.status, tr.message, tr.created_at,
                       s.shift_date, s.shift_start, s.shift_end, s.label,
                       a.id AS assignment_id,
                       ff.division AS from_division, ff.team_number AS from_team_number,
                       COALESCE(tt.team_name, ff.division || ' Team ' || ff.team_number) AS from_team_name
                FROM trade_requests tr
                JOIN chowhut_assignments a ON a.id=tr.assignment_id
                JOIN chowhut_shifts s ON s.id=a.shift_id
                JOIN families ff ON ff.id=tr.from_family_id
                LEFT JOIN teams tt ON tt.division=ff.division AND tt.team_number=ff.team_number
                WHERE tr.request_type='Shift bank release' AND tr.status IN ('banked','claim_pending','release_pending')
                ORDER BY s.shift_date, s.shift_start
            """)
            if bank.empty:
                st.info("No released shifts are available right now.")
            else:
                quick_view = st.radio(
                    "Show released shifts",
                    ["All Shifts", "Shifts Released in Last 24 Hours", "Shifts Released in Last 7 Days"],
                    horizontal=True,
                    key="trade_shift_quick_view",
                )
                bank["created_dt"] = pd.to_datetime(bank["created_at"], errors="coerce")
                now_ts = pd.Timestamp.now()
                if quick_view == "Shifts Released in Last 24 Hours":
                    bank = bank[bank["created_dt"] >= now_ts - pd.Timedelta(hours=24)]
                elif quick_view == "Shifts Released in Last 7 Days":
                    bank = bank[bank["created_dt"] >= now_ts - pd.Timedelta(days=7)]
                if bank.empty:
                    st.info("No released shifts match that filter.")
                else:
                    if is_on("expire_shift_bids_48_hours", "1"):
                        bank["bid_deadline"] = bank.apply(lambda r: (parse_shift_datetime(r) - timedelta(hours=48)).strftime("%m/%d/%Y %I:%M %p") if parse_shift_datetime(r) else "", axis=1)
                    else:
                        bank["bid_deadline"] = ""
                    if is_on("hide_bank_family_identity", "1"):
                        show_cols = ["shift_date", "shift_start", "shift_end", "bid_deadline", "label", "from_division", "from_team_number", "created_at"]
                    else:
                        show_cols = ["shift_date", "shift_start", "shift_end", "bid_deadline", "label", "from_division", "from_team_number", "from_team_name", "created_at"]
                    bank_view = bank[show_cols].copy()
                    if "shift_date" in bank_view.columns:
                        bank_view["shift_date"] = bank_view["shift_date"].apply(fmt_portal_date)
                    if "created_at" in bank_view.columns:
                        bank_view["created_at"] = pd.to_datetime(bank_view["created_at"], errors="coerce").dt.strftime("%m/%d/%Y %I:%M %p").fillna("")
                    st.dataframe(pretty_columns(bank_view), use_container_width=True, hide_index=True)

                    claimable = bank[(bank["status"] == "banked") & (bank["assignment_id"].notna())]
                    if is_on("parents_can_claim_bank_shifts", "1") and not claimable.empty and not my_assignments.empty:
                        st.markdown("### 3. Send a bid")
                        st.caption("Choose the shift you want, then choose one of your shifts to offer. The other family can accept or decline.")
                        claim_lookup = claimable.set_index("request_id").to_dict("index")
                        request_id = st.selectbox(
                            "Shift I want",
                            claimable["request_id"].astype(int).tolist(),
                            format_func=lambda rid: fmt_portal_shift(claim_lookup.get(rid, {})),
                            key="released_shift_bid_pick",
                        )
                        eligible_offer = my_assignments[~my_assignments["status"].isin(["completed", "missed", "no_show", "complete"])] if not my_assignments.empty else pd.DataFrame()
                        active_trade_ids = q("""
                            SELECT DISTINCT assignment_id AS assignment_id FROM trade_requests
                            WHERE status IN ('banked','release_pending','swap_pending_from_parent','claim_pending')
                            UNION
                            SELECT DISTINCT offer_assignment_id AS assignment_id FROM trade_requests
                            WHERE offer_assignment_id IS NOT NULL AND status IN ('swap_pending_from_parent','claim_pending')
                        """)
                        if not active_trade_ids.empty and not eligible_offer.empty:
                            blocked_ids = set(active_trade_ids["assignment_id"].dropna().astype(int).tolist())
                            eligible_offer = eligible_offer[~eligible_offer["assignment_id"].astype(int).isin(blocked_ids)]
                        if eligible_offer.empty:
                            st.warning("You need a private assigned shift available to offer before you can bid.")
                        else:
                            offer_lookup = eligible_offer.set_index("assignment_id").to_dict("index")
                            offered_assignment_id = st.selectbox(
                                "Shift I will offer",
                                eligible_offer["assignment_id"].astype(int).tolist(),
                                format_func=lambda aid: fmt_portal_shift(offer_lookup.get(aid, {})),
                                key="offer_shift_for_bank_claim",
                            )
                            active_bids = active_bid_count_for_family(family_id)
                            if active_bids >= 5:
                                st.warning("You already have 5 pending bids. Wait for one to be accepted, declined, canceled, or expired before placing another bid.")
                            else:
                                st.caption(f"Pending bids: {active_bids} of 5")
                            claim_note = st.text_area("Optional note", key="claim_note", disabled=not is_on("allow_parent_notes_on_requests", "1"))
                            if st.button("Send bid", disabled=active_bids >= 5, use_container_width=True):
                                with connect() as con:
                                    con.execute(
                                        "UPDATE trade_requests SET to_family_id=?, offer_assignment_id=?, status='swap_pending_from_parent', admin_note=? WHERE id=?",
                                        (family_id, offered_assignment_id, claim_note if is_on("allow_parent_notes_on_requests", "1") else "", request_id),
                                    )
                                    con.commit()
                                st.success("Bid sent. The other family can accept or decline it.")
                                st.rerun()

        if is_on("parents_can_view_open_volunteer_shifts", "1"):
            with st.expander("Open volunteer shifts", expanded=False):
                open_shifts = q(
                    """
                    SELECT s.*, COALESCE(COUNT(a.id), 0) AS assigned_count,
                           s.required_count - COALESCE(COUNT(a.id), 0) AS openings
                    FROM chowhut_shifts s
                    LEFT JOIN chowhut_assignments a ON a.shift_id=s.id
                    GROUP BY s.id
                    HAVING openings > 0
                    ORDER BY s.shift_date, s.shift_start
                    """
                )
                if open_shifts.empty:
                    st.write("No unfilled shifts right now.")
                else:
                    st.dataframe(pretty_columns(portal_shift_display_df(open_shifts.rename(columns={"id":"shift_id"}))), use_container_width=True, hide_index=True)
                    if is_on("parents_can_volunteer_extra", "1") or my_summary["needed"] > 0:
                        open_lookup = open_shifts.set_index("id").to_dict("index")
                        sid = st.selectbox(
                            "Volunteer for open shift",
                            open_shifts["id"].astype(int).tolist(),
                            format_func=lambda x: fmt_portal_shift(open_lookup.get(x, {})),
                            key="volunteer_open_shift",
                        )
                        put_up_for_bid = False
                        bank_note = ""
                        if is_on("allow_immediate_bank_after_signup", "1") and is_on("parents_can_release_to_bank", "1"):
                            bid_choice = st.radio(
                                "After I take this shift",
                                ["Keep it — do not accept bids", "Open it for swap bids"],
                                horizontal=True,
                                help="Choose whether other families can offer you swaps for this shift after you commit.",
                            )
                            put_up_for_bid = bid_choice == "Open it for swap bids"
                            if put_up_for_bid and is_on("allow_parent_notes_on_requests", "1"):
                                bank_note = st.text_input("Optional bank note", key="volunteer_bank_note")
                        if st.button("Volunteer for this open shift"):
                            with connect() as con:
                                cur = con.execute("INSERT OR IGNORE INTO chowhut_assignments(shift_id,family_id,assigned_team_division,assigned_team_number,status) VALUES (?,?,?,?, 'volunteered')", (sid, family_id, f.division, int(f.team_number)))
                                assignment_id_new = cur.lastrowid
                                if not assignment_id_new:
                                    row = con.execute("SELECT id FROM chowhut_assignments WHERE shift_id=? AND family_id=? ORDER BY id DESC LIMIT 1", (sid, family_id)).fetchone()
                                    assignment_id_new = row[0] if row else None
                                if put_up_for_bid and assignment_id_new:
                                    status = "release_pending" if is_on("parent_bank_release_requires_admin", "0") else "banked"
                                    con.execute(
                                        "INSERT INTO trade_requests(assignment_id, from_family_id, request_type, message, status) VALUES (?, ?, 'Shift bank release', ?, ?)",
                                        (assignment_id_new, family_id, bank_note if is_on("allow_parent_notes_on_requests", "1") else "", status),
                                    )
                                con.commit()
                            st.success("Volunteer assignment added" + (" and opened for bids." if put_up_for_bid else "."))
                            st.rerun()

        if is_on("parents_can_request_admin_help", "1"):
            with st.expander("Need help from the league?", expanded=False):
                if st.button("Ask admin for help", use_container_width=True):
                    # Use the first assignment if available; otherwise store request without an assignment if schema allows only assignment_id nullable.
                    help_assignment_id = int(my_assignments.iloc[0].assignment_id) if not my_assignments.empty else None
                    if help_assignment_id is None:
                        st.warning("You need an assigned shift before asking for shift-specific help here.")
                    else:
                        with connect() as con:
                            con.execute(
                                "INSERT INTO trade_requests(assignment_id, from_family_id, request_type, message, status) VALUES (?, ?, 'Request admin help', 'Parent requested admin help from ChowHut Trader.', 'pending')",
                                (help_assignment_id, family_id),
                            )
                            con.commit()
                        st.success("Admin-help request sent.")
    with tabs[2]:
        st.subheader("Scheduled Team Shifts")
        if not is_on("parents_can_view_team_quota", "1") and not is_on("show_team_coverage_to_parents", "1"):
            st.info("Scheduled team shift details are hidden by league settings.")
        else:
            team_shifts = scheduled_team_shifts_for_family(f)
            if team_shifts.empty:
                st.info("No chowhut shifts have been scheduled for your team yet.")
            else:
                view_mode = st.radio("View", ["Table", "Monthly calendar"], horizontal=True, key="team_shift_view_mode")
                if view_mode == "Table":
                    show_parent_names = st.toggle("Show assigned parent names", value=False, help="Leave off for a cleaner parent-facing view. Admins still see full details in Chowhut Admin.")
                    table = team_shifts.copy()
                    if not show_parent_names or is_on("hide_bank_family_identity", "1"):
                        table = table.drop(columns=["parent_name"], errors="ignore")
                    cols = [c for c in ["shift_date", "shift_start", "shift_end", "label", "team_name", "division", "team_number", "player_name", "parent_name", "status"] if c in table.columns]
                    view_table = table[cols].copy()
                    if "shift_date" in view_table.columns:
                        view_table["shift_date"] = view_table["shift_date"].apply(fmt_portal_date)
                    st.dataframe(pretty_columns(view_table), use_container_width=True, hide_index=True)
                else:
                    dates = pd.to_datetime(team_shifts["shift_date"], errors="coerce").dropna()
                    default_month = dates.min().date().replace(day=1) if not dates.empty else date.today().replace(day=1)
                    cal_month = st.date_input("Calendar month", value=default_month, key="team_shift_calendar_month")
                    render_chowhut_month_calendar(team_shifts, cal_month.replace(day=1))

            if is_on("show_team_coverage_to_parents", "1") and not team_summary_all.empty:
                with st.expander("Team coverage summary", expanded=False):
                    only_my_team = st.toggle("Show only my team", value=True)
                    view = my_team_summary if only_my_team else team_summary_all
                    st.dataframe(pretty_columns(view), use_container_width=True, hide_index=True)

    with tabs[3]:
        st.subheader("My request history")
        history = q("""
            SELECT tr.id, tr.request_type, tr.status, tr.message, tr.admin_note, tr.created_at,
                   s.shift_date, s.shift_start, s.shift_end, s.label,
                   tf.parent_name AS claimed_by
            FROM trade_requests tr
            JOIN chowhut_assignments a ON a.id=tr.assignment_id
            JOIN chowhut_shifts s ON s.id=a.shift_id
            LEFT JOIN families tf ON tf.id=tr.to_family_id
            WHERE tr.from_family_id=? OR tr.to_family_id=?
            ORDER BY tr.created_at DESC
        """, (family_id, family_id))
        if history.empty:
            st.info("No trade, release, or claim requests yet.")
        else:
            if is_on("hide_bank_family_identity", "1"):
                history_view = history.drop(columns=["claimed_by"], errors="ignore")
            else:
                history_view = history
            st.dataframe(pretty_columns(history_view), use_container_width=True, hide_index=True)

    with tabs[4]:
        st.subheader("How the shift bank works")
        st.markdown(
            """
            1. A parent first commits to at least one chowhut shift.  
            2. When committing to an open shift, the parent can choose whether to place that shift into the bid bank right away.  
            3. Parents can browse banked shifts, but family identities stay hidden by default.  
            4. To request a banked shift, a parent must offer one of their own shifts as the swap.  
            5. The releasing parent accepts or declines the offered shift.  
            6. Any bid not accepted before the 48-hour deadline expires automatically, and the original family remains responsible.  
            7. Parent-to-parent swaps complete without coach approval unless the board turns on an admin review rule.  
            8. A family can have up to 5 pending bids at one time.
            9. When one bid/swap gets accepted, the app cancels that family's other pending bids so assignments do not pile up accidentally.
            10. After a completed swap, the family can bid again using the same rules.
            """
        )


def page_field_availability_settings():
    st.title("Field Availability Settings")
    st.write("Board controls for field availability, coach practice requests, default views, and available fields.")

    init_db()
    with connect() as con:
        for f in DEFAULT_FIELDS:
            con.execute("INSERT OR IGNORE INTO fields(field_name, active, notes) VALUES (?, 1, '')", (f,))
        con.commit()

    with st.expander("Coach Request Rules", expanded=True):
        c1, c2, c3 = st.columns(3)
        practice_enabled = c1.toggle(
            "Allow coach practice requests",
            value=is_on("coach_practice_requests_enabled", "1"),
            help="Turn this off to let coaches view openings without submitting new requests.",
        )
        approval_required = c2.toggle(
            "Require board approval",
            value=is_on("admin_approval_for_practices", "1"),
            help="When on, practice requests stay pending until the board approves them.",
        )
        verified_required = c3.toggle(
            "Require verified coach email",
            value=is_on("verified_coach_required_for_requests", "1"),
            help="Requires the coach email to match a team before the request can be submitted.",
        )
        c4, c5, c6 = st.columns(3)
        request_limit_label = c4.selectbox(
            "Max slots per request",
            ["One slot", "Up to two slots", "Any number of slots"],
            index={"1": 0, "2": 1, "any": 2}.get(get_setting("practice_request_slot_limit", "2"), 1),
            help="Controls how many open slots a coach can submit in one request.",
        )
        weekend_allowed = c5.toggle(
            "Allow weekend practice requests",
            value=is_on("allow_weekend_practices", "1"),
            help="Lets coaches request Saturday or Sunday field time.",
        )
        daytime_allowed = c6.toggle(
            "Allow daytime availability",
            value=is_on("allow_daytime_practice_availability", "1"),
            help="Allows coaches to reveal 8 AM–3 PM openings when needed.",
        )

    with st.expander("Default Coach View", expanded=True):
        d1, d2, d3, d4 = st.columns(4)
        default_weekdays = d1.toggle("Show weekdays by default", value=is_on("fa_default_show_weekdays", "1"))
        default_weekends = d2.toggle("Show weekends by default", value=is_on("fa_default_show_weekends", "1"))
        default_daytime = d3.toggle("Show 8 AM–3 PM by default", value=is_on("fa_default_show_school_hours", "0"))
        public_browse = d4.toggle("Allow browsing before email", value=is_on("public_can_browse_field_availability", "1"))
        d5, d6, d7 = st.columns(3)
        default_view = d5.selectbox(
            "Default availability view",
            ["List", "Daily calendar", "Weekly calendar", "Monthly calendar"],
            index=["List", "Daily calendar", "Weekly calendar", "Monthly calendar"].index(get_setting("fa_default_view_mode", "List")) if get_setting("fa_default_view_mode", "List") in ["List", "Daily calendar", "Weekly calendar", "Monthly calendar"] else 0,
        )
        default_length = d6.selectbox(
            "Default slot length",
            ["1 hour", "1.5 hours", "2 hours"],
            index=["1 hour", "1.5 hours", "2 hours"].index(get_setting("fa_default_slot_length", "1 hour")) if get_setting("fa_default_slot_length", "1 hour") in ["1 hour", "1.5 hours", "2 hours"] else 0,
        )
        default_spacing = d7.selectbox(
            "Default start spacing",
            ["Every 30 min", "Every 15 min", "Every hour"],
            index=["Every 30 min", "Every 15 min", "Every hour"].index(get_setting("fa_default_spacing", "Every 30 min")) if get_setting("fa_default_spacing", "Every 30 min") in ["Every 30 min", "Every 15 min", "Every hour"] else 0,
        )
        t1, t2 = st.columns(2)
        default_from = t1.time_input("Default openings from", value=parse_clock(get_setting("fa_default_start_time", "15:00")) or time(15, 0))
        default_until = t2.time_input("Default openings until", value=parse_clock(get_setting("fa_default_end_time", "21:00")) or time(21, 0))

    with st.expander("Calendar Display Defaults", expanded=False):
        g1, g2, g3, g4 = st.columns(4)
        show_open = g1.toggle("Show open practice slots", value=is_on("fa_default_show_open_slots", "1"))
        show_games = g2.toggle("Show scheduled games", value=is_on("fa_default_show_games", "1"))
        show_practices = g3.toggle("Show practices", value=is_on("fa_default_show_practices", "1"))
        compact_text = g4.toggle("Use compact calendar text", value=is_on("fa_default_compact_text", "1"))

    with st.expander("Fields Available for Practice", expanded=True):
        st.caption("Turn fields on or off for the Field Availability page. Moffit Field is included here as a standard field option.")
        fields_df = q("SELECT field_name, active, notes FROM fields ORDER BY field_name")
        if fields_df.empty:
            fields_df = pd.DataFrame({"field_name": [], "active": [], "notes": []})
        active_updates = {}
        cols = st.columns(3)
        for idx, row in fields_df.iterrows():
            field_key = str(row.field_name)
            active_updates[field_key] = cols[idx % 3].checkbox(field_key, value=bool(row.active), key=f"practice_field_active_{field_key}")
        new_field = st.text_input("Add another field", placeholder="Example: Moffit Field")

    if st.button("Save Field Availability Settings", type="primary", use_container_width=True):
        set_setting("coach_practice_requests_enabled", "1" if practice_enabled else "0")
        set_setting("admin_approval_for_practices", "1" if approval_required else "0")
        set_setting("verified_coach_required_for_requests", "1" if verified_required else "0")
        set_setting("practice_request_slot_limit", {"One slot": "1", "Up to two slots": "2", "Any number of slots": "any"}[request_limit_label])
        set_setting("allow_weekend_practices", "1" if weekend_allowed else "0")
        set_setting("allow_daytime_practice_availability", "1" if daytime_allowed else "0")
        set_setting("fa_default_show_weekdays", "1" if default_weekdays else "0")
        set_setting("fa_default_show_weekends", "1" if default_weekends else "0")
        set_setting("fa_default_show_school_hours", "1" if default_daytime else "0")
        set_setting("public_can_browse_field_availability", "1" if public_browse else "0")
        set_setting("fa_default_view_mode", default_view)
        set_setting("fa_default_slot_length", default_length)
        set_setting("fa_default_spacing", default_spacing)
        set_setting("fa_default_start_time", default_from.strftime("%H:%M"))
        set_setting("fa_default_end_time", default_until.strftime("%H:%M"))
        set_setting("fa_default_show_open_slots", "1" if show_open else "0")
        set_setting("fa_default_show_games", "1" if show_games else "0")
        set_setting("fa_default_show_practices", "1" if show_practices else "0")
        set_setting("fa_default_compact_text", "1" if compact_text else "0")
        with connect() as con:
            for field_name, active in active_updates.items():
                con.execute("UPDATE fields SET active=? WHERE field_name=?", (1 if active else 0, field_name))
            if new_field.strip():
                con.execute("INSERT OR IGNORE INTO fields(field_name, active, notes) VALUES (?, 1, '')", (new_field.strip(),))
            con.commit()
        st.success("Field availability settings saved.")
        st.rerun()

    st.subheader("Current Fields")
    st.dataframe(pretty_columns(q("SELECT field_name, active, notes FROM fields ORDER BY field_name")), use_container_width=True, hide_index=True)

def page_field_availability():
    st.title("Field Availability")
    st.write("Find open field time, review booked windows, and request practice slots. Coaches can browse first and verify their email only when submitting.")

    if get_setting("coach_practice_requests_enabled", "1") != "1":
        st.warning("Coach practice requests are currently turned off. Coaches can still browse openings, but they cannot submit requests.")

    fields = q("SELECT field_name FROM fields WHERE active=1 ORDER BY field_name")
    field_options = fields.field_name.tolist() if not fields.empty else DEFAULT_FIELDS

    st.markdown("### Find open practice slots")

    def set_availability_range(start_value, end_value):
        st.session_state["avail_start_day"] = start_value
        st.session_state["avail_end_day"] = end_value

    today_value = date.today()
    if "avail_start_day" not in st.session_state:
        st.session_state["avail_start_day"] = today_value
    if "avail_end_day" not in st.session_state:
        st.session_state["avail_end_day"] = st.session_state["avail_start_day"]

    days_until_saturday = (5 - today_value.weekday()) % 7
    this_saturday = today_value + timedelta(days=days_until_saturday)
    this_sunday = this_saturday + timedelta(days=1)
    next_saturday = this_saturday + timedelta(days=7)
    next_sunday = next_saturday + timedelta(days=1)

    quick_ranges = {
        "Today": (today_value, today_value),
        "This week": (today_value, today_value + timedelta(days=6)),
        "This weekend": (this_saturday, this_sunday),
        "Next weekend": (next_saturday, next_sunday),
        "Next 30 days": (today_value, today_value + timedelta(days=30)),
    }

    current_range = (st.session_state.get("avail_start_day"), st.session_state.get("avail_end_day"))
    active_quick_label = next((label for label, rng in quick_ranges.items() if rng == current_range), "Custom")

    st.markdown("### Choose Dates")
    st.caption("Use a quick range or pick your own start and end dates.")
    quick_cols = st.columns(5)
    for col, label in zip(quick_cols, quick_ranges.keys()):
        start_value, end_value = quick_ranges[label]
        active = active_quick_label == label
        button_label = f"✓ {label}" if active else label
        if col.button(button_label, key=f"quick_{label.lower().replace(' ', '_')}", type="primary" if active else "secondary", use_container_width=True):
            set_availability_range(start_value, end_value)
            st.rerun()

    d1, d2, d3 = st.columns([1, 1, 2])
    start_day = d1.date_input("Start date", key="avail_start_day")
    end_day = d2.date_input("End date", key="avail_end_day")
    d3.markdown("&nbsp;", unsafe_allow_html=True)

    st.markdown("### Pick Fields and Time Window")
    st.caption("Choose the fields and hours to scan. The app removes times already blocked by games or practice requests.")
    left, right = st.columns([1.35, 1.0], gap="large")

    with left:
        st.markdown("**Fields**")
        fb1, fb2 = st.columns(2)
        if fb1.button("Select all fields", key="avail_all_fields", use_container_width=True):
            for f in field_options:
                st.session_state[f"avail_field_{f}"] = True
            st.rerun()
        if fb2.button("Clear fields", key="avail_clear_fields", use_container_width=True):
            for f in field_options:
                st.session_state[f"avail_field_{f}"] = False
            st.rerun()
        selected_fields = []
        grid_cols = st.columns(3)
        for idx, f in enumerate(field_options):
            key = f"avail_field_{f}"
            if key not in st.session_state:
                st.session_state[key] = True
            picked = grid_cols[idx % 3].checkbox(f, key=key)
            if picked:
                selected_fields.append(f)
        st.caption("Selected fields: " + (", ".join(selected_fields) if selected_fields else "None"))

    with right:
        st.markdown("**Days and hours**")
        include_weekdays = st.toggle("Show weekdays", value=is_on("fa_default_show_weekdays", "1"), help="Turn this off when you only want Saturday/Sunday openings.")
        include_weekends = st.toggle("Show weekends", value=is_on("fa_default_show_weekends", "1"), help="Turn this off when you only want Monday-Friday openings.")
        include_school_hours = st.toggle("Show 8 AM–3 PM availability", value=is_on("fa_default_show_school_hours", "0"), disabled=not is_on("allow_daytime_practice_availability", "1"), help="Turn this on to see daytime openings too. Off keeps the view focused on after-school/evening time.")
        default_start = time(8, 0) if include_school_hours else time(15, 0)
        default_end = time(21, 0)
        t1, t2 = st.columns(2)
        day_start = t1.time_input("From", value=parse_clock(get_setting("fa_default_start_time", default_start.strftime("%H:%M"))) or default_start)
        day_end = t2.time_input("Until", value=parse_clock(get_setting("fa_default_end_time", default_end.strftime("%H:%M"))) or default_end)

    st.markdown("### Choose Slot Size and View")
    st.caption("List view lets coaches request slots. Calendar views help coaches scan open windows.")
    c1, c2, c3 = st.columns([1.0, 1.0, 1.25])
    duration_label = c1.radio("Slot length", ["1 hour", "1.5 hours", "2 hours"], index=["1 hour", "1.5 hours", "2 hours"].index(get_setting("fa_default_slot_length", "1 hour")) if get_setting("fa_default_slot_length", "1 hour") in ["1 hour", "1.5 hours", "2 hours"] else 0, horizontal=False)
    slot_minutes = {"1 hour": 60, "1.5 hours": 90, "2 hours": 120}[duration_label]
    step_label = c2.selectbox("Start-time spacing", ["Every 30 min", "Every 15 min", "Every hour"], index=["Every 30 min", "Every 15 min", "Every hour"].index(get_setting("fa_default_spacing", "Every 30 min")) if get_setting("fa_default_spacing", "Every 30 min") in ["Every 30 min", "Every 15 min", "Every hour"] else 0)
    step_minutes = {"Every 15 min": 15, "Every 30 min": 30, "Every hour": 60}[step_label]
    view_mode = c3.radio(
        "Availability view",
        ["List", "Daily calendar", "Weekly calendar", "Monthly calendar"],
        index=["List", "Daily calendar", "Weekly calendar", "Monthly calendar"].index(get_setting("fa_default_view_mode", "List")) if get_setting("fa_default_view_mode", "List") in ["List", "Daily calendar", "Weekly calendar", "Monthly calendar"] else 0,
        horizontal=False,
        help="Use List to select slots. Use calendar views to scan availability by day, week, or month.",
    )

    request_setting = get_setting("practice_request_slot_limit", "2")
    request_amount = {"1": "One slot", "2": "Up to two slots", "any": "Any number of slots"}.get(request_setting, "Up to two slots")
    st.caption(f"Board setting: coaches may submit **{request_amount.lower()}** per request.")

    st.markdown("### Optional Display Settings")
    o1, o2, o3, o4 = st.columns(4)
    show_open_calendar_slots = o1.toggle("Show open practice slots", value=is_on("fa_default_show_open_slots", "1"), help="Shows available practice windows in calendar views.")
    show_calendar_games = o2.toggle("Show scheduled games", value=is_on("fa_default_show_games", "1"), help="Shows existing games inside the calendar in compact text.")
    show_calendar_practices = o3.toggle("Show practices", value=is_on("fa_default_show_practices", "1"), help="Shows requested and approved practices inside the calendar.")
    compact_calendar_text = o4.toggle("Compact calendar text", value=is_on("fa_default_compact_text", "1"), help="Keeps calendar entries short so more items fit in each day.")
    show_booked = st.toggle("Show booked slots too", value=False, help="When on, the list includes game/practice blocks along with openings.")

    if end_day < start_day:
        st.warning("The end date must be the same as or after the start date.")
        return
    if (end_day - start_day).days > 31:
        st.warning("Limit the field-availability search to 31 days at a time so the page stays fast.")
        return
    if not include_weekdays and not include_weekends:
        st.warning("Turn on weekdays, weekends, or both.")
        return
    if not selected_fields:
        st.warning("Pick at least one field.")
        return
    if datetime.combine(start_day, day_end) <= datetime.combine(start_day, day_start):
        st.warning("The ending time must come after the starting time.")
        return

    dates_to_check = []
    check_day = start_day
    while check_day <= end_day:
        is_weekend = check_day.weekday() >= 5
        if (is_weekend and include_weekends) or ((not is_weekend) and include_weekdays):
            dates_to_check.append(check_day)
        check_day += timedelta(days=1)

    if not dates_to_check:
        st.warning("No dates match the weekday/weekend filters.")
        s1, s2 = st.columns(2)
        if include_weekends and not include_weekdays:
            days_until_saturday = (5 - start_day.weekday()) % 7
            suggested_start = start_day + timedelta(days=days_until_saturday)
            suggested_end = suggested_start + timedelta(days=1)
            if s1.button(f"Jump to weekend {suggested_start.strftime('%m/%d')}–{suggested_end.strftime('%m/%d')}", key="jump_matching_weekend"):
                set_availability_range(suggested_start, suggested_end)
                st.rerun()
            if s2.button("Use next 30 days", key="jump_30_from_warning"):
                set_availability_range(start_day, start_day + timedelta(days=30))
                st.rerun()
        elif include_weekdays and not include_weekends:
            suggested_start = start_day
            while suggested_start.weekday() >= 5:
                suggested_start += timedelta(days=1)
            if s1.button(f"Jump to weekday {suggested_start.strftime('%m/%d')}", key="jump_matching_weekday"):
                set_availability_range(suggested_start, suggested_start)
                st.rerun()
            if s2.button("Use next 30 days", key="jump_30_from_weekday_warning"):
                set_availability_range(start_day, start_day + timedelta(days=30))
                st.rerun()
        return

    if view_mode == "Monthly calendar":
        def _add_months(base: date, months: int) -> date:
            y = base.year + (base.month - 1 + months) // 12
            m = (base.month - 1 + months) % 12 + 1
            return date(y, m, 1)
        start_month = date(start_day.year, start_day.month, 1)
        end_month = date(end_day.year, end_day.month, 1)
        month_options = []
        cur_month = start_month
        final_month = max(end_month, _add_months(start_month, 11))
        while cur_month <= final_month:
            month_options.append(cur_month.strftime("%Y-%m"))
            cur_month = _add_months(cur_month, 1)
        chosen_month = st.selectbox(
            "Calendar month",
            month_options,
            format_func=lambda value: datetime.strptime(value, "%Y-%m").strftime("%B %Y"),
            key="avail_calendar_month",
        )
        year, month_num = map(int, chosen_month.split("-"))
        first_month_day = date(year, month_num, 1)
        next_month = date(year + (1 if month_num == 12 else 0), 1 if month_num == 12 else month_num + 1, 1)
        last_month_day = next_month - timedelta(days=1)
        dates_to_check = []
        check_day = first_month_day
        while check_day <= last_month_day:
            is_weekend = check_day.weekday() >= 5
            if (is_weekend and include_weekends) or ((not is_weekend) and include_weekdays):
                dates_to_check.append(check_day)
            check_day += timedelta(days=1)
        if not dates_to_check:
            st.warning("No dates in that month match the weekday/weekend filters.")
            return

    slot_frames = [available_field_slots(check_day, selected_fields, slot_minutes, day_start, day_end, step_minutes) for check_day in dates_to_check]
    slots = pd.concat(slot_frames, ignore_index=True) if slot_frames else pd.DataFrame()
    open_slots = slots[slots.status == "Open"].copy()
    display_slots = slots if show_booked else open_slots
    display_slots = display_slots.copy()

    st.markdown("### Review Openings")
    if view_mode != "List":
        render_availability_calendar(slots, view_mode, dates_to_check, selected_fields, show_open_calendar_slots, show_calendar_games, show_calendar_practices, compact_calendar_text)

    st.caption("Open slots exclude scheduled games plus requested or approved practices. Game blocks use a conservative estimated end time.")
    if display_slots.empty:
        st.warning("No matching open slots found for this date, field selection, and slot length.")
    else:
        st.write(f"Showing {len(display_slots)} {'total' if show_booked else 'open'} slot(s).")

    selected_rows = pd.DataFrame()
    if not display_slots.empty:
        preselect_all = False
        if request_amount == "Any number of slots":
            preselect_all = st.toggle("Select all visible open slots", value=False)
        display_slots["select"] = (display_slots["status"].eq("Open") & preselect_all)
        display_slots = display_slots[["select", "date", "field", "start", "end", "duration_min", "status", "reason"]]
        edited = st.data_editor(
            display_slots,
            hide_index=True,
            use_container_width=True,
            disabled=["date", "field", "start", "end", "duration_min", "status", "reason"],
            column_config={
                "select": st.column_config.CheckboxColumn("Pick", help=f"Select slots based on the board limit: {request_amount.lower()} per request."),
                "date": "Date",
                "field": "Field",
                "start": "Start",
                "end": "End",
                "duration_min": "Minutes",
                "status": "Status",
                "reason": "Booked by",
            },
            key="open_slot_selector",
        )
        selected_rows = edited[(edited["select"] == True) & (edited["status"] == "Open")].copy()

    selected_count = 0 if selected_rows.empty else len(selected_rows)
    if request_amount == "One slot" and selected_count > 1:
        st.warning("The board currently allows one slot per request. Uncheck extras before submitting.")
    if request_amount == "Up to two slots" and selected_count > 2:
        st.warning("The board currently allows up to two slots per request. Uncheck extras before submitting.")

    with st.expander("Booked items for selected date range", expanded=False):
        block_frames = [field_blocks_for_date(check_day) for check_day in dates_to_check]
        blocks = pd.concat(block_frames, ignore_index=True) if block_frames else pd.DataFrame()
        if blocks.empty:
            st.success("No games or practice requests found for the selected dates.")
        else:
            st.dataframe(pretty_columns(blocks.sort_values(["game_date", "field_name", "start_time"])), use_container_width=True, hide_index=True)

    st.markdown("### Request Selected Practice Slots")
    st.write("Enter a coach email that already appears on a team. The app uses that email to connect the request to the right team.")
    coach_email = st.text_input("Coach email", key="practice_coach_email")
    coach_teams = pd.DataFrame()
    coach_verified = False
    if coach_email:
        coach_teams = q("SELECT * FROM teams WHERE lower(coach_email)=lower(?) ORDER BY division, team_number", (coach_email.strip(),))
        if coach_teams.empty:
            st.error("No coach team found for that email. Add the coach email to a team first in Coach Contacts or Admin Panel → Teams.")
        else:
            coach_verified = True
            st.success("Coach verified.")
            st.dataframe(pretty_columns(coach_teams[[c for c in ["division", "team_number", "team_name", "coach_name", "grade_band", "age_group"] if c in coach_teams.columns]]), use_container_width=True, hide_index=True)
    else:
        st.info("Coaches only need to enter an email when they are ready to submit selected slots.")

    if selected_rows.empty:
        st.info(f"Select open slots above. Current board limit: {request_amount.lower()} per request.")
    else:
        preview_cols = ["date", "field", "start", "end", "duration_min"]
        st.write("Selected requests:")
        st.dataframe(pretty_columns(selected_rows[preview_cols]), use_container_width=True, hide_index=True)

    amount_ok = True
    if request_amount == "One slot" and selected_count != 1:
        amount_ok = False
    if request_amount == "Up to two slots" and not (1 <= selected_count <= 2):
        amount_ok = False
    if request_amount == "Any number of slots" and selected_count < 1:
        amount_ok = False

    can_submit = coach_verified and amount_ok and not selected_rows.empty and get_setting("coach_practice_requests_enabled", "1") == "1"
    if coach_verified and not amount_ok:
        st.warning("Adjust the selected slots so they match the board's request limit.")

    if coach_verified:
        team_labels = coach_teams.apply(lambda r: f"{r.division} Team {int(r.team_number)} — {r.team_name}", axis=1).tolist()
        team_choice = st.selectbox("Team", team_labels)
        selected_team = coach_teams.iloc[team_labels.index(team_choice)]
        notes = st.text_area("Notes for board", placeholder="Example: full-field practice, batting cages, shared field is OK, etc.")
    else:
        selected_team = None
        notes = ""

    if st.button("Submit selected practice request", type="primary", disabled=not can_submit):
        status = "requested" if get_setting("admin_approval_for_practices", "1") == "1" else "approved"
        created = 0
        with connect() as con:
            for _, row in selected_rows.iterrows():
                con.execute(
                    """
                    INSERT INTO practice_requests(coach_email, division, team_number, practice_date, start_time, end_time, field_name, status, notes)
                    VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
                    """,
                    (coach_email.strip(), selected_team.division, int(selected_team.team_number), str(row.date), str(row.start), str(row.end), str(row.field), status, notes),
                )
                created += 1
            con.commit()
        st.success(f"Submitted {created} practice request(s) as {status}.")
        st.rerun()

    with st.expander("Custom request", expanded=False):
        st.write("Use this only when the coach needs a non-standard time that does not appear in the open-slot table.")
        c9, c10, c11 = st.columns(3)
        custom_start = c9.text_input("Custom start", value="4:00 PM")
        custom_end = c10.text_input("Custom end", value="5:30 PM")
        custom_field = c11.selectbox("Custom field", field_options, key="custom_practice_field")
        custom_notes = st.text_area("Custom notes", key="custom_practice_notes")
        if st.button("Submit custom practice request", disabled=not coach_verified):
            status = "requested" if get_setting("admin_approval_for_practices", "1") == "1" else "approved"
            with connect() as con:
                con.execute(
                    """
                    INSERT INTO practice_requests(coach_email, division, team_number, practice_date, start_time, end_time, field_name, status, notes)
                    VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
                    """,
                    (coach_email.strip(), selected_team.division, int(selected_team.team_number), start_day.isoformat(), custom_start, custom_end, custom_field, status, custom_notes),
                )
                con.commit()
            st.success(f"Custom practice request submitted as {status}.")

    if coach_verified:
        st.markdown("#### My practice requests")
        my_requests = q("SELECT * FROM practice_requests WHERE lower(coach_email)=lower(?) ORDER BY practice_date, start_time", (coach_email.strip(),))
        st.dataframe(pretty_columns(my_requests), use_container_width=True, hide_index=True)

def page_coach_confirmations():
    st.title("Coach / Admin Confirmations")
    st.subheader("Practice request approvals")
    practice_requests = q("SELECT * FROM practice_requests ORDER BY practice_date, start_time")
    if practice_requests.empty:
        st.info("No practice requests yet.")
    else:
        st.dataframe(practice_requests, use_container_width=True, hide_index=True)
        pr_label = st.selectbox("Practice request to update", practice_requests.apply(lambda r: f"{int(r.id)}: {r.practice_date} {r.start_time}-{r.end_time} {r.field_name} {r.division} Team {int(r.team_number)} [{r.status}]", axis=1))
        pr_id = int(str(pr_label).split(":")[0])
        p1, p2, p3 = st.columns(3)
        if p1.button("Approve practice"):
            with connect() as con:
                con.execute("UPDATE practice_requests SET status='approved' WHERE id=?", (pr_id,))
                con.commit()
            st.success("Practice approved.")
        if p2.button("Deny practice"):
            with connect() as con:
                con.execute("UPDATE practice_requests SET status='denied' WHERE id=?", (pr_id,))
                con.commit()
            st.warning("Practice denied.")
        if p3.button("Cancel practice"):
            with connect() as con:
                con.execute("UPDATE practice_requests SET status='cancelled' WHERE id=?", (pr_id,))
                con.commit()
            st.warning("Practice cancelled.")
    st.subheader("Pending assignments")
    assigns = shift_assignments_df().dropna(subset=["assignment_id"])
    if assigns.empty:
        st.info("No assignments yet.")
    else:
        st.dataframe(assigns, use_container_width=True, hide_index=True)
        assignment_label = st.selectbox("Assignment to update", assigns.apply(lambda r: f"{int(r.assignment_id)}: {r.shift_date} {r.parent_name} {r.division} Team {int(r.team_number)}", axis=1))
        aid = int(str(assignment_label).split(":")[0])
        c1, c2, c3 = st.columns(3)
        if c1.button("Coach confirms covered"):
            with connect() as con:
                con.execute("UPDATE chowhut_assignments SET confirmed_by_coach=1, status='coach_confirmed' WHERE id=?", (aid,))
                con.commit()
            st.success("Coach confirmation saved.")
        if c2.button("Admin confirms covered"):
            with connect() as con:
                con.execute("UPDATE chowhut_assignments SET confirmed_by_admin=1, status='complete' WHERE id=?", (aid,))
                con.commit()
            st.success("Admin confirmation saved.")
        if c3.button("Mark no-show"):
            with connect() as con:
                con.execute("UPDATE chowhut_assignments SET status='no_show' WHERE id=?", (aid,))
                con.commit()
            st.warning("Assignment marked no-show.")
    st.subheader("Trade requests")
    trades = q(
        """
        SELECT tr.*, ff.parent_name AS from_parent, tf.parent_name AS to_parent
        FROM trade_requests tr
        LEFT JOIN families ff ON ff.id=tr.from_family_id
        LEFT JOIN families tf ON tf.id=tr.to_family_id
        ORDER BY tr.created_at DESC
        """
    )
    st.dataframe(trades, use_container_width=True, hide_index=True)
    if not trades.empty:
        trade_label = st.selectbox("Trade request", trades.apply(lambda r: f"{int(r.id)}: {r.request_type} from {r.from_parent} [{r.status}]", axis=1))
        tid = int(str(trade_label).split(":")[0])
        note = st.text_input("Admin note")
        c1, c2 = st.columns(2)
        if c1.button("Approve trade request"):
            tr_row = q("SELECT * FROM trade_requests WHERE id=?", (tid,))
            if not tr_row.empty and str(tr_row.iloc[0].status) == "release_pending":
                with connect() as con:
                    con.execute("UPDATE trade_requests SET status='banked', admin_note=? WHERE id=?", (note, tid))
                    con.commit()
                st.success("Shift release approved and moved into the bank.")
            else:
                apply_trade_approval(tid, note)
                st.success("Trade request approved and assignment updated when a claiming/target family exists.")
        if c2.button("Deny trade request"):
            with connect() as con:
                con.execute("UPDATE trade_requests SET status='denied', admin_note=? WHERE id=?", (note, tid))
                con.commit()
            st.warning("Trade request denied.")


def page_coach_contacts():
    st.title("Coach Contacts")
    st.write("Board entry area for division coordinators and team coach contact information.")
    init_db()
    with connect() as con:
        ensure_column(con, "teams", "coach_phone", "TEXT")
        con.commit()

    st.subheader("Division Coordinators")
    st.caption("Enter the league coordinator for each division. Coaches will see this information on their Contacts page.")
    coordinators = q("SELECT division, coordinator_name, cell_phone, email, notes FROM division_coordinators ORDER BY CASE division WHEN 'Majors' THEN 1 WHEN 'Minors' THEN 2 WHEN 'Intermediate' THEN 3 WHEN 'T-Ball' THEN 4 ELSE 99 END")
    coord_display = coordinators.rename(columns={
        "division": "Division",
        "coordinator_name": "Coordinator",
        "cell_phone": "Cell",
        "email": "Email",
        "notes": "Notes",
    })
    coord_edit = st.data_editor(
        coord_display,
        use_container_width=True,
        hide_index=True,
        num_rows="fixed",
        key="division_coordinators_editor",
        column_config={
            "Division": st.column_config.SelectboxColumn("Division", options=DIVISIONS, width="small"),
            "Coordinator": st.column_config.TextColumn("Coordinator", width="medium"),
            "Cell": st.column_config.TextColumn("Cell", width="medium"),
            "Email": st.column_config.TextColumn("Email", width="medium"),
            "Notes": st.column_config.TextColumn("Notes", width="large"),
        },
    )
    if st.button("Save division coordinators", type="primary", use_container_width=True):
        with connect() as con:
            for _, r in coord_edit.iterrows():
                div = str(r.get("Division", "")).strip()
                if not div:
                    continue
                con.execute(
                    """
                    INSERT INTO division_coordinators(division, coordinator_name, cell_phone, email, notes)
                    VALUES (?, ?, ?, ?, ?)
                    ON CONFLICT(division) DO UPDATE SET
                        coordinator_name=excluded.coordinator_name,
                        cell_phone=excluded.cell_phone,
                        email=excluded.email,
                        notes=excluded.notes
                    """,
                    (div, str(r.get("Coordinator", "") or ""), str(r.get("Cell", "") or ""), str(r.get("Email", "") or ""), str(r.get("Notes", "") or "")),
                )
            con.commit()
        st.success("Division coordinators saved.")

    st.subheader("Team Coaches")
    teams = q("SELECT id, division, team_number, team_name, coach_name, coach_phone, coach_email, coach_code, grade_band, age_group FROM teams ORDER BY division, team_number")
    if teams.empty:
        st.info("No teams yet. Go to Admin Panel and import the workbook schedule or add teams first.")
        return
    c1, c2 = st.columns([1, 2])
    divs = c1.multiselect("Division", DIVISIONS, default=DIVISIONS)
    search = c2.text_input("Search coach, team, email, or phone")
    shown = teams[teams.division.isin(divs)].copy() if divs else teams.copy()
    if search:
        text = search.lower().strip()
        mask = shown.astype(str).apply(lambda col: col.str.lower().str.contains(text, na=False)).any(axis=1)
        shown = shown[mask]
    display = shown.rename(columns={
        "division": "Division",
        "team_number": "#",
        "team_name": "Team",
        "coach_name": "Coach",
        "coach_phone": "Cell",
        "coach_email": "Email",
        "coach_code": "Coach Code",
        "grade_band": "Grade",
        "age_group": "Age",
    })
    edited = st.data_editor(
        display,
        num_rows="dynamic",
        use_container_width=True,
        hide_index=True,
        key="coach_contacts_editor",
        disabled=["id"],
        column_config={
            "Division": st.column_config.SelectboxColumn("Division", options=DIVISIONS, width="small"),
            "#": st.column_config.NumberColumn("#", width="small", min_value=1, max_value=99),
            "Team": st.column_config.TextColumn("Team", width="medium"),
            "Coach": st.column_config.TextColumn("Coach", width="medium"),
            "Cell": st.column_config.TextColumn("Cell", width="medium"),
            "Email": st.column_config.TextColumn("Email", width="medium"),
            "Coach Code": st.column_config.TextColumn("Coach Code", width="small"),
            "Grade": st.column_config.TextColumn("Grade", width="small"),
            "Age": st.column_config.TextColumn("Age", width="small"),
        },
    )
    if st.button("Save coach contacts", type="primary"):
        reverse = {
            "Division": "division", "#": "team_number", "Team": "team_name", "Coach": "coach_name",
            "Cell": "coach_phone", "Email": "coach_email", "Coach Code": "coach_code",
            "Grade": "grade_band", "Age": "age_group",
        }
        save_edited_table("teams", edited.rename(columns=reverse))
        st.success("Coach contacts saved.")

    st.subheader("Printable contact list")
    contact_list = shown.rename(columns={
        "division": "Division", "team_number": "#", "team_name": "Team", "coach_name": "Coach",
        "coach_phone": "Cell", "coach_email": "Email", "grade_band": "Grade", "age_group": "Age"
    })[["Division", "#", "Team", "Coach", "Cell", "Email", "Grade", "Age"]]
    st.dataframe(contact_list, use_container_width=True, hide_index=True)
    st.download_button("Download coach contacts CSV", contact_list.to_csv(index=False), "coach_contacts.csv")


def page_contacts():
    st.title("Contacts")
    st.write("Coach and division coordinator contact information, sorted by division.")
    init_db()
    coordinators = q("SELECT division, coordinator_name, cell_phone, email, notes FROM division_coordinators ORDER BY CASE division WHEN 'Majors' THEN 1 WHEN 'Minors' THEN 2 WHEN 'Intermediate' THEN 3 WHEN 'T-Ball' THEN 4 ELSE 99 END")
    teams = q("""
        SELECT division, team_number, team_name, coach_name, coach_phone, coach_email
        FROM teams
        ORDER BY CASE division WHEN 'Majors' THEN 1 WHEN 'Minors' THEN 2 WHEN 'Intermediate' THEN 3 WHEN 'T-Ball' THEN 4 ELSE 99 END, team_number
    """)
    if teams.empty and coordinators.empty:
        st.info("No contact information has been entered yet. Board users can add it under Coach Contacts.")
        return

    search = st.text_input("Search contacts", placeholder="Search coach, team, coordinator, email, or phone")
    for division in DIVISIONS:
        coord = coordinators[coordinators["division"] == division] if not coordinators.empty else pd.DataFrame()
        div_teams = teams[teams["division"] == division].copy() if not teams.empty else pd.DataFrame()
        if search:
            needle = search.lower().strip()
            coord_match = False
            if not coord.empty:
                coord_match = coord.astype(str).apply(lambda col: col.str.lower().str.contains(needle, na=False)).any(axis=1).any()
            if not div_teams.empty:
                team_mask = div_teams.astype(str).apply(lambda col: col.str.lower().str.contains(needle, na=False)).any(axis=1)
                div_teams = div_teams[team_mask]
            if div_teams.empty and not coord_match:
                continue

        st.subheader(division)
        if not coord.empty:
            c = coord.iloc[0]
            coord_name = str(c.get("coordinator_name") or "Not entered")
            coord_cell = str(c.get("cell_phone") or "")
            coord_email = str(c.get("email") or "")
            st.markdown(f"**League Coordinator:** {coord_name}")
            bits = []
            if coord_cell:
                bits.append(f"Cell: {coord_cell}")
            if coord_email:
                bits.append(f"Email: {coord_email}")
            if bits:
                st.caption(" · ".join(bits))
            if str(c.get("notes") or "").strip():
                st.caption(str(c.get("notes")))
        else:
            st.caption("League coordinator not entered yet.")

        if div_teams.empty:
            st.info("No coaches entered for this division yet.")
            continue
        display = div_teams.rename(columns={
            "team_number": "#",
            "team_name": "Team",
            "coach_name": "Coach",
            "coach_phone": "Cell",
            "coach_email": "Email",
        })[["#", "Team", "Coach", "Cell", "Email"]]
        st.dataframe(display, use_container_width=True, hide_index=True)

    export = teams.rename(columns={
        "division": "Division", "team_number": "#", "team_name": "Team",
        "coach_name": "Coach", "coach_phone": "Cell", "coach_email": "Email"
    })[["Division", "#", "Team", "Coach", "Cell", "Email"]] if not teams.empty else pd.DataFrame()
    st.download_button("Download contacts CSV", export.to_csv(index=False), "coach_contacts.csv")


def page_export():
    st.title("Data Export")
    tables = ["teams", "division_rules", "fields", "division_coordinators", "games", "families", "parent_roster_master", "chowhut_shifts", "chowhut_assignments", "trade_requests", "calendar_events", "practice_requests", "app_settings"]
    table = st.selectbox("Table", tables)
    df = q(f"SELECT * FROM {table}")
    st.dataframe(df, use_container_width=True, hide_index=True)
    st.download_button(f"Download {table}.csv", df.to_csv(index=False), f"{table}.csv")
    if st.button("Export all tables to Excel"):
        out = APP_DIR / "league_scheduler_export.xlsx"
        with pd.ExcelWriter(out, engine="openpyxl") as writer:
            for t in tables:
                q(f"SELECT * FROM {t}").to_excel(writer, index=False, sheet_name=t[:31])
        st.success(f"Exported {out.name}")
        st.download_button("Download full Excel export", out.read_bytes(), out.name)


def main():
    init_db()
    apply_league_theme()
    if "access_area" not in st.session_state:
        role_landing()
        return
    page = sidebar()
    if page == "Dashboard":
        page_dashboard()
    elif page == "Admin Panel":
        page_admin()
    elif page == "Season Scheduler":
        page_schedule()
    elif page == "Conflict Checker":
        page_conflicts()
    elif page == "Chowhut Admin":
        page_chowhut_admin()
    elif page == "Roster List":
        page_roster_list()
    elif page == "ChowHut Trader":
        page_parent_portal()
    elif page == "Field Availability":
        page_field_availability()
    elif page == "Field Availability Settings":
        page_field_availability_settings()
    elif page == "Contacts":
        page_contacts()
    elif page == "Coach Contacts":
        page_coach_contacts()
    elif page == "Data Export":
        page_export()


if __name__ == "__main__":
    main()

def render_setting_toggle_group(group_names, key_prefix="settings"):
    """Render grouped league switches and return {setting_key: "1"/"0"}."""
    changed = {}
    for group_name in group_names:
        items = SETTING_GROUPS.get(group_name, [])
        if not items:
            continue
        with st.expander(group_name, expanded=True):
            cols = st.columns(2)
            for idx, (key, label, help_text, default) in enumerate(items):
                current = get_setting(key, default) == "1"
                val = cols[idx % 2].toggle(label, value=current, help=help_text, key=f"{key_prefix}_{key}")
                changed[key] = "1" if val else "0"
    return changed

def save_setting_payload(payload):
    for key, val in payload.items():
        set_setting(key, val)


