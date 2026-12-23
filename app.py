from datetime import datetime
from difflib import get_close_matches
from fpdf import FPDF
import hashlib
import io
import json
import math
import os
import re
import time
import numpy as np
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import pandas as pd
from scipy.optimize import Bounds, LinearConstraint, milp
import streamlit as st
import streamlit.components.v1 as components

st.set_page_config(
    page_title="Global MUN Allocation & ILP Optimization System",
    page_icon="🌐",
    layout="wide",
)

st.title("🌐 Global MUN Capacity & Preference Optimization System")
st.caption("Lexicographic Integer Linear Programming (Exact MILP) Model | TÜBİTAK Araştırma Projesi")

# ==========================================
# 1. SABİTLER, KATSAYILAR & DIŞ CSV OKUMA
# ==========================================
AWARD_WEIGHTS = {"best delegate": 18, "outstanding delegate": 7, "honorable mention": 2}
EXEC_TEAM_MULTIPLIER = 2.5
CHAIRBOARD_MULTIPLIER = 2.0
ADMIN_PRESS_MULTIPLIER = 0.8
UNI_MULTIPLIER = 1.5
UNI_TRAIN_MULTIPLIER = 1.25
MAJOR_HS_MULTIPLIER = 1.10
HS_MULTIPLIER = 1.0

EXEC_PATTERN = re.compile(
    r"\b(?:exec|executive(?:\s+team)?|secretary[\s-]+general|deputy\s+secretary(?:\s+general)?|"
    r"director[\s-]+general|deputy\s+director(?:\s+general)?|under[\s-]+secretary(?:\s+general)?|"
    r"sg|dsg|dg|ddg|usg|head\s+of(?:\s+[a-z]+)?)\b",
    re.IGNORECASE,
)
CHAIR_PATTERN = re.compile(
    r"\b(?:chair|chairboard|co[\s-]?chair|president\s+chair|deputy\s+chair|head\s+chair|academic\s+board|acad)\b",
    re.IGNORECASE,
)
ADMIN_PRESS_PATTERN = re.compile(
    r"\b(?:admin|press|media|staff|page|runner|photographer|journalist)\b",
    re.IGNORECASE,
)

AI_BUZZWORDS = [
    "delve", "testament", "tapestry", "paramount", "foster", "pivotal",
    "keen interest", "moreover", "furthermore", "in conclusion", "ever-evolving",
    "landscape", "crucial role", "nuanced", "comprehensive", "unwavering",
    "underscore", "multifaceted", "realm", "beacon", "synergy", "embark"
]

COMMITTEES = {
    "HCC": {
        "agenda": "OPERATION VALKYRIE (1944): THE INTERNAL COLLAPSE OF THE THIRD REICH",
        "min_score": 35, "max_capacity": 12, "difficulty_weight": 1.6,
        "ranked_countries": [
            ("CLAUS VON STAUFFENBERG", 50), ("HEINRICH HIMMLER", 48), ("ERWIN ROMMEL", 46),
            ("HERMANN GORING", 45), ("JOSEPH GOEBBELS", 44), ("LUDWIG BECK", 42),
            ("WILHELM KEITEL", 40), ("FRIEDRICH FROMM", 39), ("ERICH HOEPNER", 38),
            ("CARL GOERDELER", 37), ("ALBERT SPEER", 36), ("HENNING VON TRESCKOW", 35),
        ],
    },
    "H-UNSC": {
        "agenda": "THE CUBAN MISSILE CRISIS OF 1962: PREVENTING GLOBAL NUCLEAR ESCALATION",
        "min_score": 30, "max_capacity": 10, "difficulty_weight": 1.5,
        "ranked_countries": [
            ("USA", 48), ("USSR", 48), ("CHINA", 42), ("CUBA", 40), ("TURKIYE", 35),
            ("UK", 35), ("FRANCE", 34), ("ITALY", 33), ("WEST GERMANY", 32), ("POLAND", 30),
            ("EAST GERMANY", 30), ("INDIA", 30), ("EGYPT", 30), ("GHANA", 30), ("VENEZUELA", 30),
        ],
    },
    "NATO": {
        "agenda": "HYBRID WARFARE IN THE BALTIC SEA AND CRITICAL UNDERSEA INFRASTRUCTURE DEFENSE (SEMI-CRISIS)",
        "min_score": 20, "max_capacity": 20, "difficulty_weight": 1.35,
        "ranked_countries": [
            ("USA", 44), ("UK", 40), ("TURKIYE", 38), ("FRANCE", 38), ("GERMANY", 36),
            ("POLAND", 34), ("FINLAND", 32), ("SWEDEN", 32), ("NORWAY", 30), ("ESTONIA", 28),
            ("LATVIA", 28), ("LITHUANIA", 28), ("ITALY", 26), ("CANADA", 26), ("NETHERLANDS", 24),
            ("SPAIN", 24), ("ROMANIA", 22), ("GREECE", 22), ("DENMARK", 20), ("BELGIUM", 20),
        ],
    },
    "DISEC": {
        "agenda": "PREVENTING THE WEAPONIZATION OF OUTER SPACE AND REGULATING AUTONOMOUS DRONE WARFARE",
        "min_score": 0, "max_capacity": 30, "difficulty_weight": 1.2,
        "ranked_countries": [
            ("USA", 46), ("RUSSIA", 46), ("CHINA", 44), ("ISRAEL", 40), ("IRAN", 38),
            ("NORTH KOREA", 38), ("UK", 34), ("FRANCE", 34), ("TURKIYE", 28), ("PAKISTAN", 28),
            ("INDIA", 25), ("SAUDI ARABIA", 22), ("GERMANY", 20), ("UKRAINE", 18), ("JAPAN", 15),
            ("SOUTH KOREA", 14), ("EGYPT", 12), ("SYRIA", 12), ("POLAND", 10), ("AUSTRALIA", 8),
            ("BRAZIL", 6), ("SOUTH AFRICA", 6), ("CANADA", 4), ("ARGENTINA", 4), ("MEXICO", 0),
            ("INDONESIA", 0), ("NIGERIA", 0), ("SWEDEN", 0), ("VIETNAM", 0), ("IRELAND", 0),
        ],
    },
    "SOCHUM": {
        "agenda": "PROTECTING THE RIGHTS OF INTERNALLY DISPLACED PERSONS AND REGULATING AI-DRIVEN SURVEILLANCE",
        "min_score": 0, "max_capacity": 30, "difficulty_weight": 1.0,
        "ranked_countries": [
            ("USA", 42), ("CHINA", 42), ("RUSSIA", 38), ("SAUDI ARABIA", 34), ("IRAN", 30),
            ("TURKIYE", 28), ("QATAR", 24), ("AFGHANISTAN", 22), ("MYANMAR", 20), ("GERMANY", 18),
            ("FRANCE", 18), ("UK", 16), ("JAPAN", 14), ("BRAZIL", 12), ("CANADA", 10),
            ("MEXICO", 8), ("SOUTH AFRICA", 8), ("INDIA", 6), ("AUSTRALIA", 6), ("EGYPT", 4),
            ("HUNGARY", 4), ("VENEZUELA", 4), ("NIGERIA", 0), ("SWEDEN", 0), ("INDONESIA", 0),
            ("KENYA", 0), ("NORWAY", 0), ("PAKISTAN", 0), ("CHILE", 0), ("NEW ZEALAND", 0),
        ],
    },
    "UNODC": {
        "agenda": "COMBATING TRANSNATIONAL ILLICIT DRUG CARTELS AND ILLICIT FINANCIAL FLOWS VIA CRYPTOCURRENCY",
        "min_score": 0, "max_capacity": 30, "difficulty_weight": 0.8,
        "ranked_countries": [
            ("USA", 42), ("MEXICO", 38), ("COLOMBIA", 35), ("CHINA", 32), ("NETHERLANDS", 28),
            ("UK", 26), ("TURKIYE", 24), ("AFGHANISTAN", 22), ("MYANMAR", 22), ("PERU", 18),
            ("BOLIVIA", 18), ("ITALY", 15), ("SPAIN", 14), ("IRAN", 12), ("RUSSIA", 12),
            ("GERMANY", 10), ("FRANCE", 10), ("THAILAND", 8), ("ECUADOR", 8), ("AUSTRALIA", 5),
            ("CANADA", 5), ("SOUTH AFRICA", 3), ("BRAZIL", 3), ("NIGERIA", 0), ("JAPAN", 0),
            ("SINGAPORE", 0), ("PORTUGAL", 0), ("MOROCCO", 0), ("PANAMA", 0), ("PHILIPPINES", 0),
        ],
    },
}


def sanitize_filename(name, prefix_id=None):
    tr_map = str.maketrans("İıĞğÜüŞşÖöÇç", "IiGgUuSsOoCc")
    ascii_name = (name or "Delegate").strip().translate(tr_map)
    clean = re.sub(r"[^A-Za-z0-9_-]+", "_", ascii_name).strip("_") or "Delegate"
    return f"{prefix_id}_{clean}" if prefix_id is not None else clean


def ascii_safe(text):
    tr_map = str.maketrans("İıĞğÜüŞşÖöÇç—", "IiGgUuSsOoCc-")
    return str(text).translate(tr_map).encode("latin-1", "replace").decode("latin-1")


def compute_sha256_text(text_data):
    return hashlib.sha256(text_data.encode("utf-8")).hexdigest()


def normalize_conf_name(name):
    if not isinstance(name, str):
        return ""
    tr_map = str.maketrans("İıĞğÜüŞşÖöÇç", "IIGGUUSSOOCC")
    clean = name.translate(tr_map).upper()
    clean = re.sub(r"['’]?\d{2,4}", "", clean)
    return re.sub(r"[^A-Z]", "", clean).strip()


@st.cache_data
def load_external_databases():
    uni_muns = {"ITUMUN", "BOGAZICIMUN", "MUNDP"}
    uni_trains = {"MARMARAMUNTRAIN", "HASTRAIN", "ITUMUNTRAIN"}
    major_hs_muns = {"CALMUN", "RCIMUN", "MUNDP"}
    if os.path.exists("university_muns.csv"):
        df_u = pd.read_csv("university_muns.csv")
        if "Conference_Name" in df_u.columns:
            for c in df_u["Conference_Name"].dropna():
                uni_muns.add(normalize_conf_name(str(c)))
    if os.path.exists("university_trainings.csv"):
        df_t = pd.read_csv("university_trainings.csv")
        if "Conference_Name" in df_t.columns:
            for c in df_t["Conference_Name"].dropna():
                uni_trains.add(normalize_conf_name(str(c)))
    if os.path.exists("major_hs_muns.csv"):
        df_h = pd.read_csv("major_hs_muns.csv")
        if "Conference_Name" in df_h.columns:
            for c in df_h["Conference_Name"].dropna():
                major_hs_muns.add(normalize_conf_name(str(c)))
    return uni_muns, uni_trains, major_hs_muns


UNIVERSITY_MUNS, UNIVERSITY_TRAINS, MAJOR_HS_MUNS = load_external_databases()


def analyze_motivation_letter(text):
    if not isinstance(text, str) or not text.strip():
        return 0, 0, 0.90, "Missing / Empty Letter (0 words | 0.90x Penalty)"
    clean_text = text.strip()
    words = re.findall(r"\b[a-zA-ZçğıöşüÇĞİÖŞÜ']+\b", clean_text.lower())
    word_count = len(words)

    if word_count < 50:
        return 0, word_count, 0.90, f"Too Short ({word_count} words < 50 min | 0.90x Penalty)"
    if word_count > 200:
        return 0, word_count, 0.90, f"Too Long ({word_count} words > 200 max | 0.90x Penalty)"

    sentences = [s.strip() for s in re.split(r"[.!?]+", clean_text) if len(s.strip()) > 2]

    buzz_hits = sum(1 for bw in AI_BUZZWORDS if re.search(rf"\b{re.escape(bw)}\b", clean_text.lower()))
    buzz_score = min(65.0, buzz_hits * 22.0)

    if len(sentences) >= 3:
        sent_lengths = [len(re.findall(r"\b\w+\b", s)) for s in sentences]
        mean_len = sum(sent_lengths) / len(sent_lengths)
        std_dev = math.sqrt(sum((x - mean_len) ** 2 for x in sent_lengths) / len(sent_lengths))
        if std_dev < 3.5 and mean_len > 14:
            uniformity_score = min(25.0, (3.5 - std_dev) * 10.0)
        else:
            uniformity_score = 0.0
    else:
        uniformity_score = 0.0

    ttr = len(set(words)) / word_count
    if ttr < 0.48:
        repetition_score = min(15.0, (0.48 - ttr) * 80.0)
    else:
        repetition_score = 0.0

    ai_percentage = max(0, min(99, int(round(buzz_score + uniformity_score + repetition_score))))

    if ai_percentage <= 15:
        return ai_percentage, word_count, 1.15, f"%{ai_percentage} AI ({word_count} words | Human / Original - 1.15x Bonus)"
    elif ai_percentage <= 40:
        return ai_percentage, word_count, 1.00, f"%{ai_percentage} AI ({word_count} words | Acceptable - 1.00x Neutral)"
    elif ai_percentage <= 70:
        return ai_percentage, word_count, 0.85, f"%{ai_percentage} AI ({word_count} words | High AI Probability - 0.85x Penalty)"
    return ai_percentage, word_count, 0.65, f"%{ai_percentage} AI ({word_count} words | AI Generated - 0.65x Heavy Penalty)"

def detect_staff_role(tag_text):
    if not tag_text:
        return None
    if EXEC_PATTERN.search(tag_text):
        return "exec"
    if CHAIR_PATTERN.search(tag_text):
        return "chair"
    if ADMIN_PRESS_PATTERN.search(tag_text):
        return "admin_press"
    return None


def get_conference_multiplier(conf_name, staff_role=None):
    if staff_role == "exec":
        return EXEC_TEAM_MULTIPLIER, "Executive Team"
    if staff_role == "chair":
        return CHAIRBOARD_MULTIPLIER, "Chairboard"
    if staff_role == "admin_press":
        return ADMIN_PRESS_MULTIPLIER, "Admin / Press"
    clean_conf = normalize_conf_name(conf_name)
    if clean_conf in UNIVERSITY_TRAINS or "TRAIN" in clean_conf:
        return UNI_TRAIN_MULTIPLIER, "University Training"
    if clean_conf in UNIVERSITY_MUNS:
        return UNI_MULTIPLIER, "University"
    if get_close_matches(clean_conf, list(UNIVERSITY_MUNS), n=1, cutoff=0.85):
        return UNI_MULTIPLIER, "University"
    if clean_conf in MAJOR_HS_MUNS:
        return MAJOR_HS_MULTIPLIER, "Major High School"
    if get_close_matches(clean_conf, list(MAJOR_HS_MUNS), n=1, cutoff=0.85):
        return MAJOR_HS_MULTIPLIER, "Major High School"
    return HS_MULTIPLIER, "High School"


def calculate_experience_score(w_exp):
    if w_exp <= 3:
        return w_exp * 4
    elif w_exp <= 7:
        return 12 + ((w_exp - 3) * 2)
    return 20 + ((w_exp - 7) * 1)


def match_preference(user_pref):
    if not isinstance(user_pref, str) or not user_pref.strip():
        return ""
    clean_input = user_pref.strip().upper()
    valid_names = list(COMMITTEES.keys())
    if clean_input in valid_names:
        return clean_input
    matches = get_close_matches(clean_input, valid_names, n=1, cutoff=0.4)
    return matches[0] if matches else ""


def generate_styled_excel(res_df):
    """Kurumsal mavi başlıklı, filtreli ve zebra satırlı Excel raporunu üretir."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Allocation Data"

    headers = list(res_df.columns)
    ws.append(headers)

    header_fill = PatternFill(start_color="005A8D", end_color="005A8D", fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    even_fill = PatternFill(start_color="F4F7FA", end_color="F4F7FA", fill_type="solid")
    odd_fill = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
    body_font = Font(name="Calibri", size=10, color="0F172A")
    thin_side = Side(border_style="thin", color="CBD5E1")
    cell_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    ws.row_dimensions[1].height = 28
    for col_idx in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = cell_border

    numeric_cols = {
        "Total Experience", "Exec Team", "Chairboard", "Admin / Press",
        "University MUN", "Uni Trainings", "Final Weighted Score"
    }

    for r_idx, row_vals in enumerate(res_df.itertuples(index=False), start=2):
        ws.append(list(row_vals))
        ws.row_dimensions[r_idx].height = 22
        fill = even_fill if r_idx % 2 == 0 else odd_fill
        for c_idx, col_name in enumerate(headers, start=1):
            cell = ws.cell(row=r_idx, column=c_idx)
            cell.fill = fill
            cell.font = body_font
            cell.border = cell_border
            if col_name in numeric_cols:
                cell.alignment = Alignment(horizontal="right", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center")

    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{len(res_df) + 1}"
    ws.freeze_panes = "A2"

    for c_idx, col_name in enumerate(headers, start=1):
        col_letter = get_column_letter(c_idx)
        max_len = len(str(col_name)) + 4
        for r_idx in range(2, len(res_df) + 2):
            val_len = len(str(ws.cell(row=r_idx, column=c_idx).value or ""))
            if val_len > max_len:
                max_len = val_len
        ws.column_dimensions[col_letter].width = min(max_len + 4, 65)

    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


def add_formal_pdf_page(pdf, d, a_comm, a_country, p_badge, d_hash, run_ts):
    """Mevcut FPDF belgesine delege için yeni bir kurumsal atama sayfası ekler."""
    pdf.add_page()

    pdf.set_fill_color(244, 247, 250)
    pdf.rect(0, 0, 210, 297, style="F")

    pdf.set_font("Helvetica", "", 8)
    pdf.set_text_color(71, 85, 105)
    pdf.set_xy(10, 6)
    pdf.cell(60, 5, datetime.now().strftime("%d.%m.%Y %H:%M"), align="L")
    pdf.cell(130, 5, "MODEL UNITED NATIONS - OFFICIAL ALLOCATION LETTER", align="R")

    card_x, card_y, card_w, card_h = 15, 16, 180, 266
    pdf.set_fill_color(255, 255, 255)
    pdf.set_draw_color(218, 226, 236)
    pdf.set_line_width(0.4)
    pdf.rect(card_x, card_y, card_w, card_h, style="DF")

    pdf.set_xy(card_x, 28)
    pdf.set_font("Helvetica", "B", 20)
    pdf.set_text_color(0, 102, 178)
    pdf.cell(card_w, 10, "MODEL UNITED NATIONS", align="C", ln=True)

    pdf.set_x(card_x)
    pdf.set_font("Helvetica", "B", 11)
    pdf.set_text_color(71, 85, 105)
    pdf.cell(card_w, 7, "OFFICIAL ALLOCATION LETTER", align="C", ln=True)

    pdf.set_draw_color(0, 119, 200)
    pdf.set_line_width(0.9)
    pdf.line(card_x + 12, 48, card_x + card_w - 12, 48)

    badge_w, badge_h = 74, 8.5
    badge_x = card_x + (card_w - badge_w) / 2
    badge_y = 56
    if "1ST" in p_badge or "2ND" in p_badge or "3RD" in p_badge:
        pdf.set_fill_color(224, 242, 254)
        pdf.set_text_color(3, 105, 161)
    else:
        pdf.set_fill_color(241, 245, 249)
        pdf.set_text_color(51, 65, 85)
    pdf.rect(badge_x, badge_y, badge_w, badge_h, style="F")
    pdf.set_xy(badge_x, badge_y + 1.5)
    pdf.set_font("Helvetica", "B", 9.5)
    pdf.cell(badge_w, 5.5, ascii_safe(p_badge), align="C")

    def draw_section_header(title, y_pos):
        pdf.set_fill_color(0, 119, 200)
        pdf.rect(card_x + 12, y_pos, 1.8, 6, style="F")
        pdf.set_xy(card_x + 16, y_pos)
        pdf.set_font("Helvetica", "B", 11)
        pdf.set_text_color(15, 23, 42)
        pdf.cell(card_w - 28, 6, title, align="L")

    def draw_kv_table(rows, start_y):
        tbl_x = card_x + 12
        col1_w = 56
        col2_w = card_w - 24 - col1_w
        curr_y = start_y
        pdf.set_draw_color(226, 232, 240)
        pdf.set_line_width(0.3)

        for label, value in rows:
            pdf.set_font("Helvetica", "B", 9)
            l_lines = pdf.multi_cell(col1_w - 6, 5, ascii_safe(label), split_only=True)
            pdf.set_font("Helvetica", "", 9.5)
            v_lines = pdf.multi_cell(col2_w - 6, 5, ascii_safe(value), split_only=True)
            n_lines = max(len(l_lines), len(v_lines), 1)
            row_h = max(12, n_lines * 5.2 + 5)

            pdf.set_fill_color(241, 245, 249)
            pdf.rect(tbl_x, curr_y, col1_w, row_h, style="DF")
            pdf.set_fill_color(255, 255, 255)
            pdf.rect(tbl_x + col1_w, curr_y, col2_w, row_h, style="DF")

            l_block_h = len(l_lines) * 5.0
            pdf.set_xy(tbl_x + 3, curr_y + (row_h - l_block_h) / 2)
            pdf.set_font("Helvetica", "B", 8.8)
            pdf.set_text_color(51, 65, 85)
            pdf.multi_cell(col1_w - 6, 5.0, ascii_safe(label), align="L")

            v_block_h = len(v_lines) * 5.0
            pdf.set_xy(tbl_x + col1_w + 3, curr_y + (row_h - v_block_h) / 2)
            pdf.set_font("Helvetica", "", 9.5)
            pdf.set_text_color(15, 23, 42)
            pdf.multi_cell(col2_w - 6, 5.0, ascii_safe(value), align="L")

            curr_y += row_h
        return curr_y

    draw_section_header("DELEGATE INFORMATION", 74)
    exp_summary = (
        f"{d['exp_count']} Prior Conferences "
        f"({d['exec_exp_count']} Exec Team, {d['chair_exp_count']} Chairboard, "
        f"{d['uni_exp_count']} University, {d['uni_train_count']} Uni Training, "
        f"{d['admin_press_count']} Admin/Press)"
    )
    ai_summary = f"%{d['ai_pct']} AI Detected ({d['mot_wc']} Words) - Multiplier Applied: {d['mot_mult']}x"

    next_y = draw_kv_table(
        [
            ("FULL NAME", d["name"].upper()),
            ("CONFERENCE\nEXPERIENCE", exp_summary),
            ("SCORE BREAKDOWN", d["breakdown"]),
            ("AI DETECTION\n(MOTIVATION LETTER)", ai_summary),
        ],
        start_y=84,
    )

    sec2_y = next_y + 12
    draw_section_header("COMMITTEE & COUNTRY ASSIGNMENT", sec2_y)
    draw_kv_table(
        [
            ("ASSIGNED COMMITTEE", a_comm),
            ("REPRESENTED\nCOUNTRY / ROLE", a_country),
            ("AGENDA ITEM", COMMITTEES[a_comm]["agenda"]),
        ],
        start_y=sec2_y + 10,
    )

    pdf.set_draw_color(203, 213, 225)
    pdf.line(card_x + 12, 260, card_x + card_w - 12, 260)

    pdf.set_xy(card_x, 263)
    pdf.set_font("Helvetica", "", 8)
    pdf.set_text_color(100, 116, 139)
    pdf.cell(card_w, 4.5, "CONFIDENTIAL & OFFICIAL DOCUMENT - MODEL UNITED NATIONS SECRETARIAT", align="C", ln=True)
    pdf.set_x(card_x)
    pdf.cell(card_w, 4.5, f"VERIFICATION ID: SHA256-{d_hash[:16].upper()} - GENERATED: {run_ts}", align="C", ln=True)


def parse_delegates_df(df):
    shared_mot = ""
    if "Motivation Letter" in df.columns:
        valid = [str(v).strip() for v in df["Motivation Letter"].dropna() if str(v).strip() and str(v).strip().lower() != "nan"]
        if valid:
            shared_mot = valid[0]

    ai_pct, mot_wc, mot_mult, ai_status = analyze_motivation_letter(shared_mot)
    delegates = []
    for idx, row in df.iterrows():
        d_id = idx + 1
        d_name = str(row.get("Full Name", f"Delegate #{d_id}")).strip()
        p1 = match_preference(str(row.get("Pref 1", "")))
        p2 = match_preference(str(row.get("Pref 2", "")))
        p3 = match_preference(str(row.get("Pref 3", "")))

        confs_raw = str(row.get("Conferences", ""))
        conf_items = [c.strip() for c in confs_raw.split("|") if c.strip() and c.strip().lower() != "nan"]

        exec_cnt = chair_cnt = admin_cnt = uni_cnt = train_cnt = early_bonus = 0
        w_exp = award_score = 0.0
        awards_list, history_list = [], []

        for order_idx, item in enumerate(conf_items, 1):
            aw_clean = ""
            if "(" in item and item.endswith(")"):
                c_part, a_part = item.rsplit("(", 1)
                conf_name, aw_clean = c_part.strip(), a_part[:-1].strip().lower()
            else:
                conf_name = item.strip()

            role = detect_staff_role(aw_clean)
            mult, tag = get_conference_multiplier(conf_name, role)
            w_exp += mult
            history_list.append(f"{conf_name} [{tag}]")

            if tag == "Executive Team":
                exec_cnt += 1
            elif tag == "Chairboard":
                chair_cnt += 1
            elif tag == "Admin / Press":
                admin_cnt += 1
            elif tag == "University":
                uni_cnt += 1
            elif tag == "University Training":
                train_cnt += 1

            if role is None and aw_clean in AWARD_WEIGHTS:
                award_score += AWARD_WEIGHTS[aw_clean] * mult
                awards_list.append(f"{aw_clean.title()} @ {conf_name}")
                if aw_clean == "best delegate":
                    early_bonus += 10 if order_idx <= 2 else (5 if order_idx <= 4 else 0)

        exp_s = round(calculate_experience_score(w_exp), 2)
        aw_s = round(award_score, 2)
        raw_s = round(exp_s + aw_s + early_bonus, 2)
        final_s = round(raw_s * mot_mult, 2)

        delegates.append({
            "id": d_id, "name": d_name, "exp_count": len(conf_items),
            "exec_exp_count": exec_cnt, "chair_exp_count": chair_cnt, "admin_press_count": admin_cnt,
            "uni_exp_count": uni_cnt, "uni_train_count": train_cnt,
            "conf_history": ", ".join(history_list) if history_list else "None",
            "awards": ", ".join(awards_list) if awards_list else "No Awards",
            "ai_pct": ai_pct, "mot_wc": mot_wc, "ai_status": ai_status, "mot_mult": mot_mult,
            "score": final_s,
            "breakdown": f"Exp: {exp_s} + Award: {aw_s} + Early: {early_bonus} | Raw: {raw_s} x AI({mot_mult}) = {final_s}",
            "prefs": [p1.lower(), p2.lower(), p3.lower()],
        })
    return delegates, ai_status


def solve_ilp_model(delegates_data):
    max_countries = max(len(c["ranked_countries"]) for c in COMMITTEES.values())
    max_diff = max(c["difficulty_weight"] for c in COMMITTEES.values())
    step = max(50, math.ceil(max_countries * max_diff) + 2)
    P4, P3, P2, P1 = 1, step, step ** 2, step ** 3

    t1 = time.perf_counter()
    var_keys = []
    c_vec = []
    ub_vec = []

    for d in delegates_data:
        for cname, cinfo in COMMITTEES.items():
            cc = cname.lower()
            tot_c = len(cinfo["ranked_countries"])
            diff = cinfo["difficulty_weight"]
            for idx, (country, min_cs) in enumerate(cinfo["ranked_countries"]):
                var_keys.append((d["id"], cname, country))
                if d["score"] < cinfo["min_score"] or d["score"] < min_cs:
                    ub_vec.append(0.0)
                    c_vec.append(0.0)
                else:
                    ub_vec.append(1.0)
                    cw = P1 if cc == d["prefs"][0] else (P2 if cc == d["prefs"][1] else (P3 if cc == d["prefs"][2] else P4))
                    c_vec.append(-float(cw * (1 + d["score"]) * (tot_c - idx) * diff))

    n_vars = len(var_keys)
    A_rows, lb_rows, ub_rows = [], [], []

    del_map = {}
    for k_i, (did, _, _) in enumerate(var_keys):
        del_map.setdefault(did, []).append(k_i)
    for d in delegates_data:
        row = np.zeros(n_vars)
        row[del_map[d["id"]]] = 1.0
        A_rows.append(row)
        lb_rows.append(1.0)
        ub_rows.append(1.0)

    slot_map = {}
    for k_i, (_, cname, country) in enumerate(var_keys):
        slot_map.setdefault((cname, country), []).append(k_i)
    for idxs in slot_map.values():
        row = np.zeros(n_vars)
        row[idxs] = 1.0
        A_rows.append(row)
        lb_rows.append(-np.inf)
        ub_rows.append(1.0)

    comm_map = {}
    for k_i, (_, cname, _) in enumerate(var_keys):
        comm_map.setdefault(cname, []).append(k_i)
    for cname, idxs in comm_map.items():
        row = np.zeros(n_vars)
        row[idxs] = 1.0
        A_rows.append(row)
        lb_rows.append(-np.inf)
        ub_rows.append(float(COMMITTEES[cname]["max_capacity"]))

    res = milp(
        c=np.array(c_vec),
        integrality=np.ones(n_vars),
        bounds=Bounds(np.zeros(n_vars), np.array(ub_vec)),
        constraints=LinearConstraint(np.array(A_rows), lb_rows, ub_rows),
    )
    ilp_ms = round((time.perf_counter() - t1) * 1000.0, 2)

    assigned_map = {}
    if res.x is not None:
        for k_i, val in enumerate(np.round(res.x)):
            if val == 1:
                did, cname, cnt = var_keys[k_i]
                assigned_map[did] = (cname, cnt)

    output_rows = []
    combined_pdf = FPDF(orientation="P", unit="mm", format="A4")
    combined_pdf.set_auto_page_break(auto=False)
    assigned_count = 0

    run_ts = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    i_p1 = i_p2 = i_p3 = i_fb = 0

    for d in delegates_data:
        a_comm, a_country = assigned_map.get(d["id"], (None, None))

        p_rank, p_badge = "Outside Top 3 (Fallback)", "FALLBACK ASSIGNMENT"
        if a_comm:
            cc = a_comm.lower()
            if cc == d["prefs"][0]:
                p_rank, p_badge = "1st Preference", "1ST PREFERENCE MATCHED"
                i_p1 += 1
            elif cc == d["prefs"][1]:
                p_rank, p_badge = "2nd Preference", "2ND PREFERENCE MATCHED"
                i_p2 += 1
            elif cc == d["prefs"][2]:
                p_rank, p_badge = "3rd Preference", "3RD PREFERENCE MATCHED"
                i_p3 += 1
            else:
                i_fb += 1
        else:
            i_fb += 1

        rec = {
            "Delegate Name": d["name"],
            "Total Experience": d["exp_count"],
            "Exec Team": d["exec_exp_count"],
            "Chairboard": d["chair_exp_count"],
            "Admin / Press": d["admin_press_count"],
            "University MUN": d["uni_exp_count"],
            "Uni Trainings": d["uni_train_count"],
            "AI Detection (%)": f"%{d['ai_pct']}",
            "Motivation Multiplier": f"{d['mot_mult']}x",
            "Final Weighted Score": d["score"],
            "Score Breakdown": d["breakdown"],
            "Conferences": d["conf_history"],
            "Awards": d["awards"],
            "Assigned Committee": a_comm or "UNASSIGNED",
            "Preference Rank": p_rank,
            "Assigned Country": a_country or "UNASSIGNED",
        }
        d_hash = compute_sha256_text(json.dumps(rec, sort_keys=True, ensure_ascii=False))
        rec["Verification SHA-256"] = d_hash[:16].upper()
        output_rows.append(rec)

        if a_comm and a_country:
            add_formal_pdf_page(combined_pdf, d, a_comm, a_country, p_badge, d_hash, run_ts)
            assigned_count += 1

    n = len(delegates_data)
    i_sat = round((i_p1 * 100 + i_p2 * 60 + i_p3 * 30) / n, 1) if n else 0
    ilp_obj = round(-float(res.fun), 2) if res.fun is not None else 0.0

    metrics = {
        "p1": i_p1,
        "p2": i_p2,
        "p3": i_p3,
        "fb": i_fb,
        "sat": i_sat,
        "obj": ilp_obj,
        "ms": ilp_ms,
        "n": n,
    }
    pdf_bytes = bytes(combined_pdf.output()) if assigned_count > 0 else b""
    return output_rows, metrics, pdf_bytes, assigned_count


# ==========================================
# 2. STREAMLIT KULLANICI ARAYÜZÜ
# ==========================================
if "manual_delegates" not in st.session_state:
    st.session_state.manual_delegates = []

st.subheader("1️⃣ Veri Giriş Yöntemini Seçin")
input_mode = st.radio(
    "Nasıl veri girmek istersiniz?",
    [
        "✍️ Elle / Form ile Giriş (Bireysel veya Delegasyon)",
        "📂 Excel / CSV Dosyası Yükle",
        "📊 Hazır Örnek Veri Setini Kullan (25 Delege Demo)",
    ],
    horizontal=True,
)

with st.sidebar:
    st.subheader("📋 Komite Kapasite & Barajları")
    comm_table = pd.DataFrame([
        {"Komite": k, "Kapasite": v["max_capacity"], "Taban Puan": v["min_score"], "Zorluk": v["difficulty_weight"]}
        for k, v in COMMITTEES.items()
    ])
    st.dataframe(comm_table, hide_index=True, use_container_width=True)

df_in = None
source_label = ""
comm_options = list(COMMITTEES.keys())

if input_mode == "✍️ Elle / Form ile Giriş (Bireysel veya Delegasyon)":
    st.markdown("---")
    shared_mot_input = st.text_area(
        "📝 Ortak / Bireysel Motivation Letter (50–200 Kelime)",
        height=120,
    )
    mot_word_count = len(re.findall(r"\b[a-zA-ZçğıöşüÇĞİÖŞÜ']+\b", shared_mot_input))

    components.html(
        f"""
        <div id="live-wc" style="text-align: right; font-family: sans-serif; font-size: 13px; color: #f59e0b; padding-right: 4px;">
            <b>{mot_word_count} / 200 kelime</b> (50–200 kelime aralığı)
        </div>
        <script>
            const parentDoc = window.parent.document;
            const textareas = parentDoc.querySelectorAll('textarea');
            const target = textareas[textareas.length - 1];
            const counter = document.getElementById('live-wc');
            function updateCount() {{
                const text = target ? target.value.trim() : "";
                const words = text ? text.match(/[a-zA-ZçğıöşüÇĞİÖŞÜ']+/g) : [];
                const count = words ? words.length : 0;
                const ok = count >= 50 && count <= 200;
                counter.style.color = ok ? '#10b981' : '#f59e0b';
                counter.innerHTML = '<b>' + count + ' / 200 kelime</b> (' + (ok ? 'Uygun aralık' : '50–200 kelime aralığı') + ')';
            }}
            if (target) {{
                target.addEventListener('input', updateCount);
                updateCount();
            }}
        </script>
        """,
        height=28,
    )
    if "mun_cat" not in st.session_state:
        st.session_state.mun_cat = "uni"
    if "temp_confs" not in st.session_state:
        st.session_state.temp_confs = []

    st.markdown("**1️⃣ Katıldığı MUN Kategorisini Seçin**")
    b1, b2, b3, b4 = st.columns(4)
    if b1.button("🎓 Üniversite MUN", use_container_width=True):
        st.session_state.mun_cat = "uni"
    if b2.button("📚 Üniversite Training", use_container_width=True):
        st.session_state.mun_cat = "train"
    if b3.button("🏫 Önemli Lise MUN", use_container_width=True):
        st.session_state.mun_cat = "hs"
    if b4.button("➕ Diğer", use_container_width=True):
        st.session_state.mun_cat = "other"

    role_options = [
        "Delege (Ödül Yok)",
        "Best Delegate",
        "Outstanding Delegate",
        "Honorable Mention",
        "Chairboard",
        "Executive Team",
        "Admin / Press",
    ]

    sel_col1, sel_col2, sel_col3 = st.columns([2, 1.5, 1])
    with sel_col1:
        if st.session_state.mun_cat == "uni":
            selected_conf = st.selectbox("Üniversite MUN Listesi", sorted(list(UNIVERSITY_MUNS)))
        elif st.session_state.mun_cat == "train":
            selected_conf = st.selectbox("Üniversite Training Listesi", sorted(list(UNIVERSITY_TRAINS)))
        elif st.session_state.mun_cat == "hs":
            selected_conf = st.selectbox("Önemli Lise MUN Listesi", sorted(list(MAJOR_HS_MUNS)))
        else:
            selected_conf = st.text_input("Diğer MUN Adı", placeholder="Örn: XYZMUN'26")

    with sel_col2:
        selected_role = st.selectbox("Ödül / Rol", role_options)

    with sel_col3:
        st.markdown("<div style='margin-top: 28px;'></div>", unsafe_allow_html=True)
        if st.button("➕ Listeye Ekle", use_container_width=True):
            if selected_conf and selected_conf.strip():
                conf_entry = (
                    selected_conf.strip()
                    if selected_role == "Delege (Ödül Yok)"
                    else f"{selected_conf.strip()} ({selected_role})"
                )
                st.session_state.temp_confs.append(conf_entry)
            else:
                st.warning("Lütfen bir konferans adı girin.")

    if st.session_state.temp_confs:
        st.caption("**Bu delegeye eklenen konferanslar:** " + " | ".join(st.session_state.temp_confs))
        if st.button("↩️ Eklenen Konferansları Sıfırla"):
            st.session_state.temp_confs = []
            st.rerun()

    st.markdown("---")
    with st.form("manual_delegate_form", clear_on_submit=True):
        st.markdown("**2️⃣ Delege Bilgileri ve Tercihler**")
        d_name = st.text_input("Ad Soyad *", placeholder="Örn: Ege Eratlı")
        p1_col, p2_col, p3_col = st.columns(3)
        p1 = p1_col.selectbox("1. Komite Tercihi", comm_options, index=0)
        p2 = p2_col.selectbox("2. Komite Tercihi", comm_options, index=1)
        p3 = p3_col.selectbox("3. Komite Tercihi", comm_options, index=2)

        submitted = st.form_submit_button("✅ Delegeyi Ana Listeye Kaydet", type="primary")
        if submitted:
            if d_name.strip():
                confs_combined = " | ".join(st.session_state.temp_confs)
                st.session_state.manual_delegates.append({
                    "Full Name": d_name.strip(),
                    "Conferences": confs_combined,
                    "Motivation Letter": shared_mot_input.strip(),
                    "Pref 1": p1,
                    "Pref 2": p2,
                    "Pref 3": p3,
                })
                st.session_state.temp_confs = []
                st.success(f"**{d_name.strip()}** listeye eklendi!")
                st.rerun()
            else:
                st.warning("Lütfen delege adını boş bırakmayın.")
    if st.session_state.manual_delegates:
        for item in st.session_state.manual_delegates:
            item["Motivation Letter"] = shared_mot_input.strip()
        df_in = pd.DataFrame(st.session_state.manual_delegates)
        source_label = f"Elle Girilen Liste ({len(df_in)} Delege)"
        if st.button("🗑️ Girilen Listeyi Temizle"):
            st.session_state.manual_delegates = []
            st.rerun()            
elif input_mode == "📂 Excel / CSV Dosyası Yükle":
    with st.expander("📋 Örnek Excel Formatı ve Sütun Kuralları", expanded=True):
        st.markdown(
            "- **`Full Name`**: Delegenin adı soyadı *(Zorunlu)*\n"
            "- **`Conferences`**: Katıldığı MUN'lar `|` ile ayrılır, ödül/rol parantez içinde yazılır\n"
            "- **`Motivation Letter`**: Niyet mektubu metni *(İlk dolu satır tüm delegasyon için baz alınır)*\n"
            "- **`Pref 1`, `Pref 2`, `Pref 3`**: Komite tercihleri *(`HCC`, `H-UNSC`, `NATO`, `DISEC`, `SOCHUM`, `UNODC`)*"
        )
        if os.path.exists("ekrangoruntusu.png"):
            st.image("ekrangoruntusu.png", caption="Örnek Excel Dosyası Görünümü", use_container_width=True)

    uploaded_file = st.file_uploader("Delege Listesi Dosyasını Seçin (.xlsx veya .csv)", type=["xlsx", "csv"])
    if uploaded_file is not None:
        df_in = pd.read_csv(uploaded_file) if uploaded_file.name.endswith(".csv") else pd.read_excel(uploaded_file)
        source_label = uploaded_file.name

else:
    if os.path.exists("delegates_input.xlsx"):
        df_in = pd.read_excel("delegates_input.xlsx")
        source_label = "delegates_input.xlsx (Depodaki Hazır Örnek Veri)"
    else:
        st.warning("Depoda 'delegates_input.xlsx' bulunamadı, lütfen dosya yükleyin veya elle giriş yapın.")

# ==========================================
# 3. OPTİMİZASYON ÇALIŞTIRMA VE SONUÇ EKRANI
# ==========================================
if df_in is not None and len(df_in) > 0:
    st.success(f"✅ **{source_label}** hazır ({len(df_in)} delege).")

    with st.expander("Girilen / Yüklenen Ham Veriyi Önizle", expanded=(input_mode.startswith("✍️"))):
        st.dataframe(df_in, use_container_width=True)

    if st.button("🚀 ILP Optimizasyonunu Çalıştır", type="primary"):
        with st.spinner("Global optimizasyon modeli çözülüyor ve kurumsal Excel/PDF raporları üretiliyor..."):
            delegates_list, ai_status = parse_delegates_df(df_in)
            results, metrics, pdf_bytes, assigned_count = solve_ilp_model(delegates_list)

        st.info(f"🧠 **Delegasyon Niyet Mektubu AI Analizi:** {ai_status}")

        st.subheader("📊 ILP Optimizasyon Sonuç Özeti")
        c1, c2, c3, c4 = st.columns(4)
        c1.metric("Ağırlıklı Tercih Memnuniyeti", f"%{metrics['sat']}")
        c2.metric("1. Tercih Yerleşimi", f"{metrics['p1']} / {metrics['n']}")
        c3.metric("2. Tercih Yerleşimi", f"{metrics['p2']} / {metrics['n']}")
        c4.metric("Çözüm Süresi (MILP Solver)", f"{metrics['ms']} ms")

        chart_df = pd.DataFrame({
            "Yerleşen Delege Sayısı": [metrics["p1"], metrics["p2"], metrics["p3"], metrics["fb"]],
        }, index=["1. Tercih", "2. Tercih", "3. Tercih", "Tercih Dışı"])
        st.bar_chart(chart_df)

        st.subheader("📑 Delege Atama ve Puan Dökümü Tablosu")
        res_df = pd.DataFrame(results)
        st.dataframe(res_df, use_container_width=True)

        styled_excel_bytes = generate_styled_excel(res_df)

        d1, d2 = st.columns(2)
        d1.download_button(
            "📥 Sonuç Excel Dosyasını İndir (.xlsx)",
            data=styled_excel_bytes,
            file_name="MUN_Assignment_Result.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )

        if pdf_bytes:
            pdf_filename = (
                f"{sanitize_filename(delegates_list[0]['name'], 1)}_Letter.pdf"
                if assigned_count == 1
                else "MUN_Allocation_Letters.pdf"
            )
            d2.download_button(
                f"📄 Resmi Atama Mektuplarını İndir ({assigned_count} Sayfa .pdf)",
                data=pdf_bytes,
                file_name=pdf_filename,
                mime="application/pdf",
            )
