# File: health_agent.pypip3 install fastapi uvicorn

"""
Nutrition Chat Analyzer Web App (FastAPI)

DISCLAIMER:
- General educational estimates only, not medical advice.
- For teens (13–17), calorie targets and supplements should be reviewed with a parent/guardian
  and ideally a clinician/dietitian—especially for weight change goals, sports training,
  medical conditions, or suspected deficiencies.
- Supplements are only "considerations" based on common gaps; no dosing is provided.

Run:
  pip install fastapi uvicorn python-docx langgraph langchain-openai
  uvicorn health_agent:app --reload
   

Open:
  http://127.0.0.1:8000

LLM:
  export OPENAI_API_KEY="your-key"
  export HEALTH_AGENT_MODEL="gpt-4o-mini"  # optional

Welcome email (optional):
  export SMTP_HOST="smtp.gmail.com"
  export SMTP_PORT="587"
  export SMTP_USER="you@example.com"
  export SMTP_PASSWORD="app-password"
  export SMTP_FROM="you@example.com"
  export SMTP_USE_TLS="true"
"""

# ═══════════════════════════════════════════════════════════════════════════
# BLOCK 1: IMPORTS & DEPENDENCIES
# ═══════════════════════════════════════════════════════════════════════════

from __future__ import annotations

import math
import re
import uuid
import io
import os
import sqlite3
import json
import hmac
import base64
import hashlib
import secrets
import smtplib
import webbrowser
import threading

from dataclasses import dataclass, field, asdict
from typing import Dict, Optional, List, Tuple, Any, TypedDict, Literal
from datetime import datetime
from pathlib import Path
from email.message import EmailMessage

from fastapi import FastAPI, HTTPException, Header, status
from fastapi.responses import FileResponse, HTMLResponse, JSONResponse, StreamingResponse, RedirectResponse
from pydantic import BaseModel
from docx import Document
from docx.shared import Pt, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
# Nutrition calculation utilities (assumed to be implemented elsewhere)

try:
    from langgraph.graph import StateGraph, END
except ImportError:
    StateGraph = None
    END = None

try:
    from langchain_openai import ChatOpenAI
except ImportError:
    ChatOpenAI = None


# ═══════════════════════════════════════════════════════════════════════════
# BLOCK 2: DATA MODELS & SCHEMA
# ═══════════════════════════════════════════════════════════════════════════

@dataclass
class UserProfile:
    """User nutrition profile with age, height, weight, activity, and dietary flags"""
    age_years: Optional[int] = None  # 13-17 expected
    sex_at_birth: Optional[str] = None  # "male" or "female"
    height_cm: Optional[float] = None
    weight_kg: Optional[float] = None
    activity: Optional[str] = None  # sedentary/light/moderate/active/athlete
    goal: str = "maintain"  # maintain/lose/gain

    dietary_flags: Dict[str, bool] = field(default_factory=lambda: {
        "vegan": False,
        "vegetarian": False,
        "low_dairy": False,
        "low_fish": False,
        "low_sun": False,
        "heavy_periods_or_low_iron_risk": False,
        "picky_or_low_variety": False,
        "no_iodized_salt_or_low_seafood": False,
    })


class ChatRequest(BaseModel):
    """Chat API request schema"""
    session_id: Optional[str] = None
    message: str


class ChatResponse(BaseModel):
    """Chat API response schema"""
    session_id: str
    reply: str
    profile: Dict[str, Any]


class RegisterRequest(BaseModel):
    full_name: str
    email: str
    password: str
    gender: Optional[Literal["woman", "man", "nonbinary"]] = None


class LoginRequest(BaseModel):
    email: str
    password: str


class AuthResponse(BaseModel):
    access_token: str
    token_type: str = "bearer"
    user_id: int
    email: str
    full_name: str


# ═══════════════════════════════════════════════════════════════════════════
# BLOCK 3: APP INITIALIZATION & GLOBALS
# ═══════════════════════════════════════════════════════════════════════════

app = FastAPI(title="Nutrition Chat Analyzer")
SESSIONS: Dict[str, UserProfile] = {}  # Backward compatibility in-memory map
USER_SESSIONS: Dict[int, Dict[str, UserProfile]] = {}
DB_PATH = os.path.expanduser(
    os.environ.get("HEALTH_AGENT_DB_PATH", "~/Desktop/health_agent_users.db")
)
TOKEN_SECRET = os.environ.get("HEALTH_AGENT_TOKEN_SECRET", secrets.token_hex(32))
TOKEN_TTL_SECONDS = 60 * 60 * 24


# -----------------------------
def init_auth_db() -> None:
    conn = sqlite3.connect(DB_PATH)
    conn.execute("BEGIN IMMEDIATE")
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS users (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            full_name TEXT NOT NULL,
            email TEXT UNIQUE NOT NULL,
            password_hash TEXT NOT NULL,
            created_at TEXT NOT NULL,
            gender TEXT
        )
        """
    )
    columns = {column[1] for column in conn.execute("PRAGMA table_info(users)")}
    if "gender" not in columns:
        conn.execute("ALTER TABLE users ADD COLUMN gender TEXT")
    conn.commit()
    conn.close()


def normalize_email(email: str) -> str:
    return email.strip().lower()


def hash_password(password: str) -> str:
    salt = secrets.token_bytes(16)
    dk = hashlib.pbkdf2_hmac("sha256", password.encode("utf-8"), salt, 210_000)
    return f"{salt.hex()}:{dk.hex()}"


def verify_password(password: str, encoded: str) -> bool:
    try:
        salt_hex, hash_hex = encoded.split(":")
    except ValueError:
        return False
    salt = bytes.fromhex(salt_hex)
    expected = bytes.fromhex(hash_hex)
    check = hashlib.pbkdf2_hmac("sha256", password.encode("utf-8"), salt, 210_000)
    return hmac.compare_digest(check, expected)


def b64url_encode(data: bytes) -> str:
    return base64.urlsafe_b64encode(data).rstrip(b"=").decode("utf-8")


def b64url_decode(data: str) -> bytes:
    pad = "=" * (-len(data) % 4)
    return base64.urlsafe_b64decode(data + pad)


def create_access_token(user_id: int, email: str) -> str:
    now_ts = int(datetime.utcnow().timestamp())
    payload = {
        "sub": user_id,
        "email": email,
        "iat": now_ts,
        "exp": now_ts + TOKEN_TTL_SECONDS,
    }
    payload_json = json.dumps(payload, separators=(",", ":"), sort_keys=True).encode("utf-8")
    payload_b64 = b64url_encode(payload_json)
    sig = hmac.new(TOKEN_SECRET.encode("utf-8"), payload_b64.encode("utf-8"), hashlib.sha256).digest()
    return f"{payload_b64}.{b64url_encode(sig)}"


def decode_access_token(token: str) -> Dict[str, Any]:
    try:
        payload_part, sig_part = token.split(".", 1)
        expected_sig = hmac.new(
            TOKEN_SECRET.encode("utf-8"), payload_part.encode("utf-8"), hashlib.sha256
        ).digest()
        if not hmac.compare_digest(b64url_decode(sig_part), expected_sig):
            raise ValueError("Invalid token signature")
        payload = json.loads(b64url_decode(payload_part).decode("utf-8"))
        if int(payload.get("exp", 0)) < int(datetime.utcnow().timestamp()):
            raise ValueError("Token expired")
        return payload
    except Exception as exc:
        raise HTTPException(
            status_code=status.HTTP_401_UNAUTHORIZED,
            detail="Invalid or expired token",
        ) from exc


def get_bearer_token(authorization: Optional[str]) -> str:
    if not authorization:
        raise HTTPException(status_code=status.HTTP_401_UNAUTHORIZED, detail="Missing Authorization header")
    if not authorization.lower().startswith("bearer "):
        raise HTTPException(status_code=status.HTTP_401_UNAUTHORIZED, detail="Authorization must be Bearer token")
    return authorization.split(" ", 1)[1].strip()


def get_current_user(authorization: Optional[str]) -> Dict[str, Any]:
    token = get_bearer_token(authorization)
    payload = decode_access_token(token)
    return {"user_id": int(payload["sub"]), "email": str(payload["email"])}


def get_or_create_profile_for_user(user_id: int, session_id: Optional[str]) -> Tuple[str, UserProfile]:
    user_map = USER_SESSIONS.setdefault(user_id, {})
    sid = session_id or str(uuid.uuid4())
    if sid not in user_map:
        user_map[sid] = UserProfile()
    return sid, user_map[sid]


def send_welcome_email(to_email: str, full_name: str) -> bool:
    """
    Sends a greeting email on successful registration.
    Required env vars:
      SMTP_HOST, SMTP_PORT, SMTP_USER, SMTP_PASSWORD, SMTP_FROM
    Optional:
      SMTP_USE_TLS=true|false (default true)
    """
    smtp_host = os.environ.get("SMTP_HOST")
    smtp_port = os.environ.get("SMTP_PORT")
    smtp_user = os.environ.get("SMTP_USER")
    smtp_password = os.environ.get("SMTP_PASSWORD")
    smtp_from = os.environ.get("SMTP_FROM", smtp_user or "")
    smtp_use_tls = os.environ.get("SMTP_USE_TLS", "true").strip().lower() != "false"

    if not smtp_host or not smtp_port or not smtp_user or not smtp_password or not smtp_from:
        return False

    msg = EmailMessage()
    msg["Subject"] = "Welcome to Nutrition Chat Analyzer"
    msg["From"] = smtp_from
    msg["To"] = to_email
    msg.set_content(
        f"Hi {full_name},\n\n"
        "Welcome to Nutrition Chat Analyzer.\n"
        "Your account is now active, and you can start your personalized nutrition journey.\n\n"
        "Regards,\n"
        "Health Agent Team"
    )

    try:
        with smtplib.SMTP(smtp_host, int(smtp_port), timeout=20) as server:
            if smtp_use_tls:
                server.starttls()
            server.login(smtp_user, smtp_password)
            server.send_message(msg)
        return True
    except Exception:
        return False


init_auth_db()


# -----------------------------




# PDF/Word Document Export
# -----------------------------

def generate_diet_report(profile: UserProfile, person_name: str = "User") -> io.BytesIO:
    """Generate a Word document with the diet analysis and meal plan"""
    
    if not profile_complete(profile):
        doc = Document()
        doc.add_heading("Diet Report", 0)
        doc.add_paragraph("Profile is incomplete. Please complete your nutrition assessment first.")
        
        output = io.BytesIO()
        doc.save(output)
        output.seek(0)
        return output
    
    doc = Document()
    
    # Title with personalization
    title = doc.add_heading("Your Personal Nutrition Journey", 0)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    subtitle = doc.add_paragraph(f"A Customized Plan for {person_name}")
    subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER
    subtitle_format = subtitle.runs[0]
    subtitle_format.italic = True
    subtitle_format.font.size = Pt(14)
    subtitle_format.font.color.rgb = RGBColor(100, 100, 100)
    
    # Brief intro
    intro = doc.add_paragraph(
        f"This report is tailored specifically to help {person_name} achieve health and fitness goals "
        f"through balanced nutrition. All recommendations are based on personal metrics and lifestyle."
    )
    intro.runs[0].font.size = Pt(11)
    intro.runs[0].font.italic = True
    doc.add_paragraph()
    
    # Personal Info (more conversational)
    doc.add_heading("About You", level=1)
    info_para = doc.add_paragraph()
    info_para.add_run(f"{person_name}, ").bold = True
    info_para.add_run(
        f"age {profile.age_years}, is {profile.height_cm:.1f} cm tall and currently weighs {profile.weight_kg:.1f} kg. "
        f"With a {profile.activity.capitalize()} activity level and a goal to {profile.goal.lower()}, "
        f"here's your personalized nutrition strategy."
    )
    doc.add_paragraph()
    
    # BMI Calculation with context
    doc.add_heading("Your Body Metrics", level=1)
    b = bmi(profile.weight_kg, profile.height_cm)
    cat = bmi_category_adult(b)
    
    bmi_context = {
        "Underweight": "You're on the lighter side. Focus on nutrient-dense foods to support energy and muscle.",
        "Normal weight": "You're at a healthy weight range. Maintain with balanced nutrition and activity.",
        "Overweight": "You're carrying extra weight. A slight calorie deficit with exercise can help.",
        "Obese": "Consider consulting a healthcare provider for personalized guidance.",
    }
    
    bmi_para = doc.add_paragraph()
    bmi_para.add_run(f"BMI: {b:.1f} — ").bold = True
    bmi_para.add_run(f"{cat}")
    doc.add_paragraph()
    _add_bmi_meter(doc, b)

    context_msg = bmi_context.get(cat, "")
    if context_msg:
        doc.add_paragraph(context_msg, style='Normal')
    
    lo_w, hi_w = healthy_weight_range_by_bmi(profile.height_cm)
    range_para = doc.add_paragraph(
        f"For your height, a healthy weight range is approximately {lo_w:.1f}–{hi_w:.1f} kg. "
        f"This may vary based on muscle mass and individual factors."
    )
    doc.add_paragraph()
    
    # Calorie & Macro Calculations
    doc.add_heading("Your Calorie & Nutrition Targets", level=1)
    
    age = int(profile.age_years or 0)
    sex = str(profile.sex_at_birth)
    h = float(profile.height_cm or 0)
    w = float(profile.weight_kg or 0)
    activity = str(profile.activity)
    goal = str(profile.goal)
    
    bmr = mifflin_st_jeor_bmr(age, sex, w, h)
    tdee = estimate_tdee(bmr, activity)
    target = tdee + teen_safe_goal_adjustment(goal)
    min_floor = 1600.0 if sex == "male" else 1400.0
    target = max(target, min_floor)
    macros = macro_targets(target, w, goal)
    
    # Energy explanation
    energy_para = doc.add_paragraph()
    energy_para.add_run(f"Daily Calorie Target: {target:.0f} kcal\n").bold = True
    energy_para.add_run(
        f"This is calculated based on your Basal Metabolic Rate ({bmr:.0f} kcal), "
        f"your activity level, and your goal ({goal.lower()}). "
        f"Eating around this amount should support your desired changes."
    )
    doc.add_paragraph()
    
    # Macros with context
    doc.add_heading("Daily Macro Breakdown", level=2)
    macro_para = doc.add_paragraph()
    macro_para.add_run("Here's how to distribute your calories:\n").bold = True
    
    macro_bullets = doc.add_paragraph(style='List Bullet')
    macro_bullets.add_run(f"Protein: {macros['protein_g']:.0f}g — ").bold = True
    macro_bullets.add_run("Builds muscle, repairs tissue, keeps you full longer.")
    
    macro_bullets = doc.add_paragraph(style='List Bullet')
    macro_bullets.add_run(f"Carbohydrates: {macros['carbs_g']:.0f}g — ").bold = True
    macro_bullets.add_run("Provides energy for workouts and daily activities.")
    
    macro_bullets = doc.add_paragraph(style='List Bullet')
    macro_bullets.add_run(f"Fat: {macros['fat_g']:.0f}g — ").bold = True
    macro_bullets.add_run("Essential for hormones, brain health, and nutrient absorption.")
    
    doc.add_paragraph()
    
    # Dietary Preferences & Restrictions
    doc.add_heading("Your Dietary Preferences", level=1)
    has_flags = False
    flags_text = []
    
    for k in FLAG_KEYS:
        if profile.dietary_flags.get(k, False):
            flags_text.append(k.replace("_", " ").title())
            has_flags = True
    
    if has_flags:
        prefs_para = doc.add_paragraph()
        prefs_para.add_run("We've noted your preferences: ").bold = True
        prefs_para.add_run(", ".join(flags_text) + ". ")
        prefs_para.add_run("All recommendations respect these choices.")
    else:
        doc.add_paragraph("No specific restrictions. All food groups are welcome in your plan.")
    
    doc.add_paragraph()
    
    # Supplement Suggestions
    doc.add_heading("Nutrients to Watch", level=1)
    supplements = supplement_suggestions(profile)
    
    if supplements:
        doc.add_paragraph("Based on your profile, consider focusing on these nutrients:")
        for supp in supplements:
            doc.add_paragraph(supp, style='List Bullet')
    else:
        doc.add_paragraph("A balanced diet covering all food groups should meet your nutritional needs. No specific supplements required.")
    
    doc.add_paragraph()
    
    # Meal Plan with better formatting
    doc.add_heading("Your 7-Day Meal Framework", level=1)
    intro_meal = doc.add_paragraph(
        "Here's a flexible framework for your weekly meals. Feel free to swap similar foods based on your preferences and availability."
    )
    intro_meal.runs[0].font.italic = True
    
    meal_text = mealplan_week(profile, target, macros)
    lines = meal_text.split("\n")
    for line in lines:
        if line.startswith("Daily target:"):
            p = doc.add_paragraph()
            p.add_run(line).bold = True
        elif line.startswith("Meal calorie targets:"):
            doc.add_heading("Meal Timing & Portions", level=2)
        elif line.startswith("Weekly plan"):
            doc.add_heading("Sample Weekly Meals", level=2)
        elif line.startswith("Portion tips"):
            doc.add_heading("Portion Guidelines", level=2)
        elif line.strip() and not line.startswith(" "):
            doc.add_paragraph(line, style='Normal')
        elif line.strip():
            doc.add_paragraph(line.strip(), style='List Bullet')
    
    doc.add_paragraph()
    
    # Closing thoughts
    doc.add_heading("Making It Work For You", level=1)
    closing = doc.add_paragraph()
    closing.add_run("✓ Start with these basics and adjust as you go\n").bold = False
    closing.add_run("✓ Track your progress weekly, not daily\n").bold = False
    closing.add_run("✓ Drink plenty of water throughout the day\n").bold = False
    closing.add_run("✓ Get consistent sleep and manage stress\n").bold = False
    closing.add_run("✓ Mix in foods you genuinely enjoy\n").bold = False
    
    # Footer
    doc.add_paragraph()
    doc.add_paragraph("_" * 80)
    
    footer_para = doc.add_paragraph()
    footer_para.add_run("Report Generated: ").bold = True
    footer_para.add_run(datetime.now().strftime("%B %d, %Y at %H:%M"))
    
    disclaimer = doc.add_paragraph()
    disclaimer.runs.clear()
    disclaimer_run = disclaimer.add_run("⚠️ Disclaimer: ")
    disclaimer_run.bold = True
    disclaimer.add_run(
        "This report provides general educational guidance only, not medical advice. "
        "For teens, please discuss nutrition, weight changes, and supplements with a parent/guardian and a healthcare provider or dietitian."
    )
    disclaimer.runs[0].font.size = Pt(10)
    disclaimer.runs[0].font.color.rgb = RGBColor(150, 150, 150)
    
    output = io.BytesIO()
    doc.save(output)
    output.seek(0)
    return output


def _set_cell_fill(cell, fill_hex: str) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), fill_hex)
    tc_pr.append(shd)


def _add_bmi_meter(doc: Document, bmi_value: float) -> None:
    """
    Add a simple graphical BMI meter to the Word document using colored cells.
    """
    total_slots = 24
    min_bmi = 14.0
    max_bmi = 40.0

    normalized = (bmi_value - min_bmi) / (max_bmi - min_bmi)
    normalized = max(0.0, min(1.0, normalized))
    marker_index = int(round(normalized * (total_slots - 1)))

    zone_limits = [18.5, 25.0, 30.0]
    zone_colors = {
        "underweight": "7FB3D5",
        "healthy": "58D68D",
        "overweight": "F5B041",
        "obesity": "EC7063",
    }

    meter = doc.add_table(rows=2, cols=total_slots)
    meter.alignment = WD_TABLE_ALIGNMENT.CENTER

    for i in range(total_slots):
        bmi_at_slot = min_bmi + (i / (total_slots - 1)) * (max_bmi - min_bmi)
        if bmi_at_slot < zone_limits[0]:
            fill = zone_colors["underweight"]
        elif bmi_at_slot < zone_limits[1]:
            fill = zone_colors["healthy"]
        elif bmi_at_slot < zone_limits[2]:
            fill = zone_colors["overweight"]
        else:
            fill = zone_colors["obesity"]

        top_cell = meter.rows[0].cells[i]
        top_cell.text = " "
        _set_cell_fill(top_cell, fill)

        marker_cell = meter.rows[1].cells[i]
        marker_cell.text = "▲" if i == marker_index else " "
        if i == marker_index:
            p = marker_cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            run = p.runs[0]
            run.bold = True
            run.font.color.rgb = RGBColor(0, 0, 0)
        _set_cell_fill(marker_cell, "FFFFFF")

    legend = doc.add_paragraph(
        "Underweight  |  Healthy  |  Overweight  |  Obesity"
    )
    legend.alignment = WD_ALIGN_PARAGRAPH.CENTER
    legend.runs[0].font.size = Pt(10)

    marker_text = doc.add_paragraph(f"BMI Marker: {bmi_value:.1f}")
    marker_text.alignment = WD_ALIGN_PARAGRAPH.CENTER
    marker_text.runs[0].bold = True


# -----------------------------
# HTML UI
# -----------------------------

LANDING_HTML = """
<!doctype html>
<html>
<head>
  <meta charset="utf-8" />
  <meta name="viewport" content="width=device-width,initial-scale=1" />
  <title>Health Agent</title>
  <style>
    :root {
      --ink: #ecfeff;
      --glass: rgba(255,255,255,.14);
      --line: rgba(255,255,255,.3);
      --accent: #22c55e;
    }
    * { box-sizing: border-box; margin: 0; padding: 0; }
    body {
      min-height: 100vh;
      font-family: "Trebuchet MS", "Segoe UI", sans-serif;
      color: var(--ink);
      background:
        radial-gradient(circle at 10% 10%, rgba(34,197,94,.28), transparent 40%),
        radial-gradient(circle at 90% 20%, rgba(59,130,246,.26), transparent 40%),
        radial-gradient(circle at 50% 90%, rgba(251,146,60,.24), transparent 30%),
        linear-gradient(135deg, rgba(0,0,0,.68), rgba(0,0,0,.42)),
        url('https://images.unsplash.com/photo-1540497077202-7c8a3999166f?w=1800&fit=crop');
      background-size: cover;
      background-position: center;
    }
    .wrap { width: min(1140px, 94%); margin: 0 auto; padding: 24px 0 36px; }
    .top {
      display: flex;
      justify-content: space-between;
      align-items: center;
      margin-bottom: 24px;
    }
    .brand { font-size: 30px; font-weight: 900; letter-spacing: 1px; text-shadow: 1px 2px 10px rgba(0,0,0,.7); }
    .login-btn, .analyze-btn {
      border: 0;
      border-radius: 999px;
      padding: 10px 18px;
      font-weight: 800;
      cursor: pointer;
      color: #052e16;
      background: linear-gradient(135deg, #86efac, #4ade80);
      box-shadow: 0 8px 24px rgba(34,197,94,.35);
    }
    .hero {
      background: var(--glass);
      border: 1px solid var(--line);
      border-radius: 24px;
      padding: 28px;
      backdrop-filter: blur(12px);
      box-shadow: 0 20px 50px rgba(0,0,0,.28);
    }
    .hero h1 { font-size: clamp(32px, 5vw, 56px); line-height: 1.03; margin-bottom: 12px; }
    .hero p { font-size: 17px; max-width: 720px; color: rgba(236,254,255,.92); }
    .cta-row { margin-top: 18px; display: flex; gap: 10px; flex-wrap: wrap; }
    .ghost {
      border: 2px solid rgba(255,255,255,.45);
      background: rgba(255,255,255,.08);
      color: #fff;
      border-radius: 12px;
      padding: 10px 14px;
      font-weight: 700;
    }
    .grid {
      margin-top: 22px;
      display: grid;
      grid-template-columns: repeat(3, minmax(0,1fr));
      gap: 14px;
    }
    .panel {
      border-radius: 18px;
      border: 1px solid var(--line);
      min-height: 210px;
      background-size: cover;
      background-position: center;
      position: relative;
      overflow: hidden;
      box-shadow: 0 16px 30px rgba(0,0,0,.26);
      cursor: pointer;
      transition: transform .2s ease, box-shadow .2s ease;
    }
    .panel:hover {
      transform: translateY(-4px);
      box-shadow: 0 24px 36px rgba(0,0,0,.35);
    }
    .panel::after {
      content: "";
      position: absolute; inset: 0;
      background: linear-gradient(180deg, rgba(0,0,0,.1), rgba(0,0,0,.62));
    }
    .label {
      position: absolute;
      left: 14px;
      bottom: 14px;
      z-index: 1;
      font-size: 20px;
      font-weight: 900;
      text-shadow: 0 2px 8px rgba(0,0,0,.72);
    }
    .gym { background-image: url('https://images.unsplash.com/photo-1534258936925-c58bed479fcb?w=1000&fit=crop'); }
    .diet { background-image: url('https://images.unsplash.com/photo-1498837167922-ddd27525d352?w=1000&fit=crop'); }
    .fitness { background-image: url('https://images.unsplash.com/photo-1517836357463-d25dfeac3438?w=1000&fit=crop'); }
    .note { margin-top: 12px; color: rgba(255,255,255,.88); font-size: 13px; }
    @media (max-width: 900px) {
      .grid { grid-template-columns: 1fr; }
      .hero { padding: 22px; }
      .top { margin-bottom: 16px; }
    }
  </style>
</head>
<body>
  <div class="wrap">
    <div class="top">
      <div class="brand">HEALTH AGENT</div>
      <button id="topAction" class="login-btn" onclick="goAuth()">Login</button>
    </div>

    <section class="hero">
      <h1>Gym. Diet. Fitness.<br/>One Smart Analyzer.</h1>
      <p>
        Transform your routine with AI-guided nutrition analysis, structured meal plans, and fitness-aware recommendations.
      </p>
      <div class="cta-row">
        <button class="analyze-btn" onclick="goWithMode('analyze')">Open Health Report</button>
        <button class="ghost" onclick="goWithMode('mealplan')">Open Diet Planner</button>
      </div>
      <div class="grid">
        <article class="panel diet" onclick="goWithMode('mealplan')"><div class="label">Diet Planning</div></article>
        <article class="panel gym" onclick="goWithMode('workout')"><div class="label">Gym Training</div></article>
        <article class="panel fitness" onclick="goWithMode('analyze')"><div class="label">Fitness Health Report</div></article>
      </div>
      <p class="note">Login to continue into the Chat Analyzer.</p>
    </section>
  </div>
<script>
  function goAuth() {
    const token = localStorage.getItem("auth_token") || "";
    if (token) window.location.href = "/analyzer";
    else window.location.href = "/login";
  }

  function goWithMode(mode) {
    const token = localStorage.getItem("auth_token") || "";
    if (token) window.location.href = "/analyzer?mode=" + encodeURIComponent(mode);
    else window.location.href = "/login?next=" + encodeURIComponent("/analyzer?mode=" + mode);
  }

  (function initTopAction() {
    const token = localStorage.getItem("auth_token") || "";
    const btn = document.getElementById("topAction");
    if (token) {
      btn.textContent = "Open Analyzer";
      btn.className = "analyze-btn";
    }
  })();
</script>
</body>
</html>
"""

LOGIN_HTML = """
<!doctype html>
<html>
<head>
  <meta charset="utf-8" />
  <meta name="viewport" content="width=device-width,initial-scale=1" />
  <title>Health Agent | Sign in</title>
  <style>
    :root { --ink:#16352c; --green:#1f9d72; --green-dark:#18785a; --cream:#f5f7ed; --line:#dde7dc; }
    * { box-sizing:border-box; margin:0; padding:0; }
    body { min-height:100vh; font-family:Inter,system-ui,-apple-system,"Segoe UI",sans-serif; color:var(--ink); background:#edf2e9; }
    .auth { min-height:100vh; display:grid; grid-template-columns:minmax(0,1.12fr) minmax(420px,.88fr); }
    .visual { position:relative; min-height:100vh; background:linear-gradient(145deg,rgba(25,74,57,.12),rgba(19,47,38,.48)),url('https://images.unsplash.com/photo-1498837167922-ddd27525d352?w=1600&fit=crop') center/cover; color:white; }
    .visual::after { content:""; position:absolute; inset:0; background:linear-gradient(90deg,rgba(10,48,36,.45),transparent 80%); }
    .brand { position:absolute; z-index:2; top:34px; left:42px; display:flex; align-items:center; gap:11px; font-size:20px; font-weight:850; letter-spacing:.4px; }
    .brand-mark { width:38px; height:38px; display:grid; place-items:center; border-radius:12px; background:#fff; color:var(--green); font-size:20px; }
    .visual-copy { position:absolute; z-index:2; left:42px; bottom:48px; max-width:520px; }
    .visual-copy h1 { font-size:clamp(38px,5vw,68px); line-height:.98; letter-spacing:-3px; margin-bottom:16px; }
    .visual-copy p { max-width:460px; font-size:17px; line-height:1.6; color:rgba(255,255,255,.88); }
    .panel { background:var(--cream); display:grid; place-items:center; padding:38px; }
    .card { width:min(430px,100%); }
    .eyebrow { color:var(--green); font-size:12px; font-weight:850; letter-spacing:1.8px; text-transform:uppercase; margin-bottom:10px; }
    h2 { font-size:38px; letter-spacing:-1.8px; margin-bottom:8px; }
    .subtitle { color:#6b7d76; margin-bottom:28px; line-height:1.5; }
    .tabs { display:grid; grid-template-columns:1fr 1fr; background:#e7ede4; border-radius:12px; padding:4px; margin-bottom:18px; }
    .tab { border:0; background:transparent; border-radius:9px; height:44px; color:#718079; font-weight:800; cursor:pointer; }
    .tab.active { background:white; color:var(--ink); box-shadow:0 3px 12px rgba(27,70,55,.08); }
    .field { margin-bottom:14px; }
    .field label { display:block; font-size:13px; font-weight:800; margin-bottom:7px; }
    input { width:100%; height:52px; border:1px solid var(--line); border-radius:12px; background:white; padding:0 15px; color:var(--ink); font-size:15px; outline:none; }
    input:focus { border-color:var(--green); box-shadow:0 0 0 3px rgba(31,157,114,.10); }
    .primary { width:100%; height:54px; border:0; border-radius:12px; margin-top:6px; background:var(--green); color:white; font-size:15px; font-weight:850; cursor:pointer; box-shadow:0 12px 24px rgba(31,157,114,.18); }
    .primary:hover { background:var(--green-dark); }
    .msg { min-height:20px; margin-top:12px; text-align:center; color:#9b4b42; font-size:13px; }
    .field.hidden { display:none; }
    .field select { width:100%; min-height:42px; padding:8px; border:1px solid #b8c9c1; border-radius:8px; background:white; color:#18392f; }
    @media(max-width:850px) { .auth{grid-template-columns:1fr}.visual{display:none}.panel{min-height:100vh}.card{max-width:460px} }
    #gender-help{display:block;color:#4f665d;font-size:12px;margin-top:6px;line-height:1.5}
    .field select{min-height:52px;border-color:var(--line);border-radius:12px;padding:0 14px;font:inherit}
    .card>a{display:block;text-align:center;color:#17553f;font-weight:700;margin-top:10px}
    .msg:empty{display:none}
    button:focus-visible,a:focus-visible,select:focus-visible{outline:2px solid var(--green-dark);outline-offset:3px}
    @media(max-width:420px){.panel{padding:22px 16px}h2{font-size:32px}}
  </style>
</head>
<body>
  <main class="auth">
    <section class="visual">
      <div class="brand"><span class="brand-mark">✚</span> HEALTH AGENT</div>
      <div class="visual-copy"><h1>Your health,<br/>made personal.</h1><p>Build a clearer picture of your nutrition, activity and weekly goals with your own health dashboard.</p></div>
    </section>
    <section class="panel">
      <div class="card">
        <div class="eyebrow">Personal wellness</div><h2>Welcome back</h2>
        <p class="subtitle">Create an account to save your workout video default, or continue as a guest.</p>
        <div class="tabs"><button id="loginTab" class="tab active" onclick="setMode('login')">Sign in</button><button id="registerTab" class="tab" onclick="setMode('register')">Create account</button></div>
        <div id="fullNameField" class="field hidden"><label for="fullName">Full name</label><input id="fullName" placeholder="Alex Morgan" /></div>
        <div class="field"><label for="email">Email address</label><input id="email" type="email" placeholder="you@example.com" /></div>
        <div class="field"><label for="password">Password</label><input id="password" type="password" placeholder="At least 8 characters" /></div>
        <div id="genderField" class="field hidden">
          <label for="gender">Gender (optional)</label>
          <select id="gender" aria-describedby="gender-help">
            <option value="">Prefer not to say</option><option value="woman">Woman</option>
            <option value="man">Man</option><option value="nonbinary">Nonbinary</option>
          </select>
          <small id="gender-help">This sets your starting instructor filter. You can change the filter in the library.</small>
        </div>
        <button id="submitBtn" class="primary" onclick="submitAuth()">Sign in</button><div id="msg" class="msg" role="status"></div><a href="/analyzer">Continue as guest</a>
      </div>
    </section>
  </main>
<script>
let mode='login';
function setMode(next){
  mode=next;
  document.querySelectorAll('.tab').forEach(t=>t.classList.remove('active'));
  document.getElementById(next==='login'?'loginTab':'registerTab').classList.add('active');
  document.getElementById('fullNameField').classList.toggle('hidden',next==='login');
  document.getElementById('genderField').classList.toggle('hidden',next==='login');
  document.querySelector('h2').textContent=next==='login'?'Welcome back':'Create account';
  document.getElementById('submitBtn').textContent=next==='login'?'Sign in':'Create account';
}
function setMsg(t){document.getElementById('msg').textContent=t}
async function submitAuth(){
  const email=document.getElementById('email').value.trim(), password=document.getElementById('password').value;
  const payload={email,password};
  if(mode==='register') {
    payload.full_name = document.getElementById('fullName').value.trim();
    payload.gender = document.getElementById('gender').value || null;
  }
  setMsg('');
  const button = document.getElementById('submitBtn');
  if (button.disabled) return;
  button.disabled = true;
  try {
    const res = await fetch('/api/auth/'+mode,{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify(payload)});
    const data = await res.json();
    if (!res.ok) return setMsg(typeof data.detail === 'string' ? data.detail : 'Check the fields and try again.');
    localStorage.setItem('health_account_token', data.access_token);
    sessionStorage.removeItem('account_session');
    window.location.href = '/analyzer#workout-library';
  } catch {
    setMsg('Could not reach the Health Agent. Try again.');
  } finally {
    button.disabled = false;
  }
}
if (new URLSearchParams(location.search).get('mode') === 'register') setMode('register');
document.getElementById('password').addEventListener('keydown',e=>{if(e.key==='Enter')submitAuth()});
</script>
</body>
</html>
"""

APP_HTML = """
<!doctype html>
<html>
<head>
<meta charset="utf-8"/><meta name="viewport" content="width=device-width,initial-scale=1"/><title>Health Agent Dashboard</title>
<style>
:root{--green:#1f9d72;--dark:#18392f;--ink:#21352f;--muted:#77867f;--line:#e5ebe6;--paper:#f7f9f4;--white:#fff}
*{box-sizing:border-box;margin:0;padding:0}body{font-family:Inter,system-ui,-apple-system,"Segoe UI",sans-serif;background:var(--paper);color:var(--ink);min-height:100vh}.app{display:grid;grid-template-columns:240px minmax(0,1fr);min-height:100vh}.sidebar{background:#18392f;color:white;padding:26px 18px;display:flex;flex-direction:column}.logo{display:flex;align-items:center;gap:10px;font-weight:900;font-size:16px;letter-spacing:.6px;padding:0 8px 28px}.logo-badge{width:36px;height:36px;border-radius:11px;background:white;color:var(--green);display:grid;place-items:center}.nav{display:grid;gap:6px}.nav button{border:0;color:#bed0c7;background:transparent;border-radius:10px;padding:12px 13px;text-align:left;font-weight:750;cursor:pointer}.nav button.active,.nav button:hover{background:rgba(255,255,255,.11);color:white}.nav button span{display:inline-block;width:24px}.side-bottom{margin-top:auto}.user-mini{border-top:1px solid rgba(255,255,255,.12);padding-top:18px}.user-mini strong,.user-mini small{display:block}.user-mini small{color:#a9beb4;margin-top:3px}.logout{margin-top:12px;width:100%;height:38px;border:1px solid rgba(255,255,255,.16);background:transparent;color:white;border-radius:9px;cursor:pointer}.main{min-width:0;padding:26px 32px 34px}.topbar{display:flex;align-items:center;justify-content:space-between;margin-bottom:22px}.topbar h1{font-size:29px;letter-spacing:-1px}.topbar p{color:var(--muted);font-size:13px;margin-top:4px}.download{border:0;border-radius:10px;background:var(--green);color:white;height:42px;padding:0 16px;font-weight:800;cursor:pointer}.dashboard{display:grid;grid-template-columns:minmax(0,1.55fr) minmax(280px,.65fr);gap:18px}.chat-card,.side-card{background:white;border:1px solid var(--line);border-radius:18px}.chat-card{height:calc(100vh - 110px);min-height:620px;display:flex;flex-direction:column;overflow:hidden}.chat-head{height:68px;padding:0 18px;border-bottom:1px solid var(--line);display:flex;align-items:center;gap:11px}.agent-avatar{width:38px;height:38px;border-radius:12px;background:#dff1e7;color:var(--green);display:grid;place-items:center;font-weight:900}.chat-head strong{display:block}.chat-head small{color:#71a58f}.chat{flex:1;overflow:auto;padding:18px}.msg{display:flex;margin:10px 0}.bubble{max-width:78%;padding:12px 14px;border-radius:14px;white-space:pre-wrap;line-height:1.5;font-size:14px}.me{justify-content:flex-end}.me .bubble{background:var(--dark);color:white;border-bottom-right-radius:4px}.bot .bubble{background:#f1f5ef;border-bottom-left-radius:4px}.quick{display:flex;gap:7px;overflow:auto;padding:0 18px 10px}.quick button,.chip{border:1px solid var(--line);background:white;border-radius:999px;padding:8px 12px;color:#597068;font-size:12px;font-weight:800;cursor:pointer;white-space:nowrap}.composer{display:flex;gap:8px;padding:12px 18px 18px;border-top:1px solid var(--line)}.composer input{flex:1;height:48px;border:1px solid var(--line);border-radius:12px;padding:0 14px;outline:none}.composer input:focus{border-color:var(--green)}.send{width:48px;border:0;border-radius:12px;background:var(--green);color:white;font-size:18px;cursor:pointer}.side{display:grid;gap:14px;align-content:start}.side-card{padding:16px}.side-card h3{font-size:14px;margin-bottom:13px}.metric{display:grid;grid-template-columns:44px 1fr;gap:10px;align-items:center;margin-bottom:12px}.metric:last-child{margin-bottom:0}.metric-icon{width:44px;height:44px;border-radius:12px;background:#edf5ed;display:grid;place-items:center}.metric strong{display:block;font-size:17px}.metric small{color:var(--muted)}.chips{display:flex;flex-wrap:wrap;gap:7px}.disclaimer{color:#8a9691;font-size:11px;line-height:1.5}@media(max-width:1050px){.app{grid-template-columns:82px 1fr}.logo span:last-child,.nav button:not(.active) span{display:none}.logo{justify-content:center;padding-left:0;padding-right:0}.nav button{text-align:center}.nav button span{width:auto}.sidebar{padding:22px 10px}.user-mini strong,.user-mini small{display:none}.dashboard{grid-template-columns:1fr}.side{grid-template-columns:repeat(3,1fr)}.chat-card{height:640px}}@media(max-width:760px){.app{display:block}.sidebar{display:none}.main{padding:16px}.topbar h1{font-size:23px}.dashboard{display:block}.side{grid-template-columns:1fr;margin-top:12px}.chat-card{height:650px}.bubble{max-width:88%}.download{padding:0 11px}}

.scan-card{margin-bottom:18px}.scan-card summary{cursor:pointer;font-weight:800}.scan-body{display:grid;grid-template-columns:repeat(auto-fit,minmax(min(100%,260px),1fr));gap:18px;margin-top:14px}.scan-body p,.scan-body ol,.scan-body ul{font-size:14px;line-height:1.5;margin:8px 0}.scan-body ol,.scan-body ul{padding-left:22px}.scan-controls{display:flex;flex-wrap:wrap;gap:8px;margin:10px 0}.scan-controls button:disabled{opacity:.55;cursor:default}.scan-body video,.scan-body canvas{width:100%;max-height:420px;object-fit:contain;background:#eef4ef;border-radius:10px}.scan-body label{display:grid;gap:4px;font-size:13px}.scan-body input{padding:8px;max-width:100%;border:1px solid var(--line);border-radius:8px}.scan-body form{display:grid;gap:8px}.scan-body form button{justify-self:start}.scan-videos{display:grid;gap:10px;list-style:none;padding-left:0!important}.scan-videos video{display:block;margin:5px 0;aspect-ratio:16/9}.scan-body select{width:100%;padding:8px;border:1px solid var(--line);border-radius:8px;background:white;color:var(--ink)}

.workout-instructor{display:flex;align-items:center;gap:8px;margin-top:12px;font-size:14px}.workout-instructor select{font:inherit;padding:6px;border:1px solid var(--line);border-radius:7px;background:white;color:var(--dark)}.workout-library{margin-bottom:18px;scroll-margin-top:16px}.workout-library h2{font-size:21px;margin-bottom:5px}.workout-library p{line-height:1.5;font-size:14px;color:var(--muted)}.workout-filters,.workout-actions{display:flex;gap:7px;flex-wrap:wrap;align-items:center}.workout-filters{margin:12px 0}.workout-filters [aria-pressed=true]{background:var(--dark);color:white}.workout-grid{display:grid;grid-template-columns:repeat(auto-fit,minmax(min(100%,220px),1fr));gap:10px}.workout-card{padding:12px;border:1px solid var(--line);border-radius:12px}.workout-card h3{margin:5px 0;font-size:15px}.workout-card small{color:var(--muted);font-size:12px}.workout-actions{margin-top:10px}.workout-actions a,#workout-player a{font-size:13px;color:var(--dark)}.workout-player-head{display:flex;justify-content:space-between;align-items:center;gap:8px;margin-bottom:8px}.workout-player-head h3{margin:0}#workout-player{max-width:720px;margin:12px 0}#workout-frame iframe{width:100%;aspect-ratio:16/9;border:0;border-radius:10px;background:#18392f}

:root{--muted:#4f665d;--green:#18785a}
:focus-visible{outline:2px solid #137e67;outline-offset:3px}
[hidden]{display:none!important}
.app{grid-template-columns:216px minmax(0,1fr)}
.sidebar{padding:24px 16px;position:sticky;top:0;height:100vh;overflow:auto}
.nav a{display:block;color:#e4eee8;padding:11px 12px;border-radius:9px;text-decoration:none;font-size:14px;font-weight:700}
.nav a:hover,.nav a:focus-visible{background:#34554a}
.main{width:100%;max-width:1540px;margin:0 auto;padding:26px clamp(16px,3vw,42px) 36px}
.topbar{gap:14px;flex-wrap:wrap;margin-bottom:14px}
.topbar-actions,.section-links{display:flex;flex-wrap:wrap;gap:8px;align-items:center}
.topbar-actions a,.section-links a{display:inline-flex;align-items:center;min-height:38px;text-decoration:none}
.section-links{margin-bottom:18px}
.section-links a{padding:8px 12px;border:1px solid var(--line);border-radius:9px;background:white;color:var(--dark);font-size:13px;font-weight:750}
.section-links a:hover{border-color:#729a89}
.main [id]{scroll-margin-top:18px}
.dashboard,.scan-card,.recovery-card{margin-bottom:18px}
.chat-card{height:550px;min-height:0}
.composer input{min-width:0}
.scan-body>section{padding:13px;border:1px solid var(--line);border-radius:12px;min-width:0}
.recovery-card h2,.workout-library h2{font-size:21px;line-height:1.25}
.recovery-card p{font-size:14px;line-height:1.5;margin:7px 0}
.recovery-grid{display:grid;grid-template-columns:repeat(auto-fit,minmax(min(100%,138px),1fr));gap:10px;margin:13px 0}
.recovery-grid select{min-width:0;width:100%;padding:9px;border:1px solid var(--line);border-radius:8px;background:white;color:var(--dark);font:inherit}.plan-check{display:flex;gap:8px;align-items:center;margin:12px 0;font-size:14px}.plan-import{font-size:13px;font-weight:700}.plan-import input{max-width:100%;display:block;margin:5px 0}.daily-plan-grid{display:grid;grid-template-columns:repeat(auto-fit,minmax(min(100%,240px),1fr));gap:12px;margin-top:12px}.daily-plan-grid section{background:white;border:1px solid var(--line);padding:12px;border-radius:10px;min-width:0}.daily-plan-grid ul{padding-left:20px;font-size:14px}.daily-plan-grid video{display:block;max-width:100%;border-radius:8px}.daily-plan-grid a{display:inline-block;margin-top:6px;color:var(--dark)}.recovery-grid label{display:grid;gap:5px;font-size:13px;font-weight:700}
.recovery-grid input{min-width:0;width:100%;padding:9px;border:1px solid var(--line);border-radius:8px;font:inherit}
.recovery-result{margin-top:12px;padding:10px 12px;border-left:4px solid #678479;background:#f0f5f0;border-radius:7px}
.recovery-result[data-zone=low]{border-color:#b34238}
.recovery-result[data-zone=moderate]{border-color:#97711c}
.recovery-result[data-zone=high]{border-color:#18785a}
.workout-head{display:flex;justify-content:space-between;align-items:end;gap:10px;flex-wrap:wrap}
.workout-instructor{margin:0}
.workout-card{display:flex;flex-direction:column;min-width:0}
.workout-card .workout-actions{margin-top:auto;padding-top:11px}
@media(max-width:1100px){.app{grid-template-columns:164px minmax(0,1fr)}.sidebar{padding:18px 10px}.logo{justify-content:flex-start;padding:0 2px 18px;white-space:nowrap;font-size:12px}.logo span:last-child,.user-mini strong{display:block}.logo-badge{width:30px;height:30px}.dashboard{grid-template-columns:minmax(0,1fr)}.side{grid-template-columns:repeat(auto-fit,minmax(min(100%,190px),1fr))}}
@media(max-width:760px){.app{display:block}.main{padding:16px 12px 28px}.sidebar{display:none}.dashboard{display:grid}.side{margin-top:0}.chat-card{height:470px}.download{min-height:38px;height:auto}.workout-grid{grid-template-columns:repeat(auto-fit,minmax(min(100%,230px),1fr))}}
</style>
</head>
<body>
<div class="app">
<aside class="sidebar">
  <div class="logo"><div class="logo-badge">✚</div><span>HEALTH AGENT</span></div>
  <nav class="nav" aria-label="Dashboard sections">
    <a href="#overview">Overview</a>
    <a href="#recovery">Recovery</a>
    <a href="#body-scan">Body scan &amp; BMI</a>
    <a href="#workout-library">Workout videos</a>
    <a href="/project-updates" target="_blank" rel="noopener">Project updates</a>
  </nav>
  <div class="side-bottom"><div class="user-mini"><strong id="account-name">Guest</strong></div></div>
</aside>
<main class="main">
  <header class="topbar">
    <div><h1>Health dashboard</h1><p id="today">Your personal wellness overview</p></div>
    <div class="topbar-actions">
      <a class="chip" id="account-link" href="/login?mode=register">Create account or sign in</a>
      <button id="account-signout" class="chip" type="button" hidden>Sign out</button>
      <button class="download" type="button" onclick="downloadReport()">Download report</button>
    </div>
  </header>
  <nav class="section-links" aria-label="Health tools">
    <a href="#recovery">Recovery check-in</a>
    <a href="#body-scan">Body scan &amp; BMI</a>
    <a href="#workout-library">Workout videos</a>
    <a href="/project-updates" target="_blank" rel="noopener">Project updates</a>
  </nav>
  <section id="recovery" class="side-card recovery-card" aria-labelledby="recovery-title">
    <h2 id="recovery-title">Daily plan with WHOOP</h2>
    <p>Enter today's WHOOP readings or choose the physiological cycles CSV from your WHOOP export. Scan your pose or movements to add exercise demos to your plan.</p>
    <p><a href="#body-scan">Open body scan</a> · <a href="https://support.whoop.com/s/article/How-to-Export-Your-Data" target="_blank" rel="noopener">How to export WHOOP data</a></p>
    <form id="recovery-form">
      <div class="recovery-grid">
        <label>Recovery (%)<input name="recovery" type="number" min="0" max="100" step="1" required placeholder="0–100"></label>
        <label>Sleep Performance (%)<input name="sleep" type="number" min="0" max="100" step="1" placeholder="Optional"></label>
        <label>Strain (0–21)<input name="strain" type="number" min="0" max="21" step="0.1" placeholder="Optional"></label>
        <label>HRV (ms)<input name="hrv" type="number" min="1" step="any" placeholder="Optional"></label>
        <label>Resting heart rate (bpm)<input name="resting" type="number" min="1" step="any" placeholder="Optional"></label>
      </div>
      <label class="plan-import">WHOOP CSV (optional)<input id="whoop-csv" type="file" accept=".csv,text/csv"></label>
      <p id="whoop-import-status" role="status"></p>
      <div class="recovery-grid">
        <label>Usual workout duration (minutes)<input name="minutes" type="number" min="1" max="180" step="1" value="20" required></label>
        <label>Workout preference<select name="activity">
          <option value="Auto">Choose for me</option><option>Strength</option><option>Cardio</option><option>Pilates</option><option>Yoga</option><option>Dance</option><option>Cycling</option><option>Mobility</option>
        </select></label>
        <label>Food preference<select name="diet"><option value="mixed">Omnivore</option><option value="vegetarian">Vegetarian</option><option value="vegan">Vegan</option></select></label>
      </div>
      <label class="plan-check"><input type="checkbox" name="unwell"> I feel unwell or have pain with exercise today</label>
      <div class="topbar-actions">
        <button class="chip" type="submit">Generate daily plan</button>
        <button class="chip" type="reset">Clear</button>
      </div>
    </form>
    <div id="recovery-result" class="recovery-result" hidden>
      <div role="status"><strong id="recovery-status"></strong><p id="recovery-guidance"></p><p id="recovery-readings" hidden></p></div>
      <div class="daily-plan-grid">
        <section><h3>Workout for today</h3><p id="plan-duration"></p><p id="plan-effort"></p>
          <a id="plan-video" target="_blank" rel="noopener noreferrer" hidden></a>
          <p><a id="recovery-workouts" href="#workout-library">Browse matching videos</a></p>
        </section>
        <section><h3>Meals for today</h3><ul id="plan-meals"></ul><p id="plan-fueling"></p></section>
        <section><h3>Body scan and exercise demos</h3><p id="plan-scan-status"></p><ul id="plan-demos"></ul><a href="#body-scan">Scan or track movement</a></section>
      </div>
    </div>
    <p><small>Readings and imported files are processed on this page. Workout duration suggestions use your usual session and how you feel. <a href="https://support.whoop.com/s/article/WHOOP-Recovery?language=en_US" target="_blank" rel="noopener">How WHOOP defines Recovery</a></small></p>
  </section>
<div class="dashboard" id="overview"><section class="chat-card"><header class="chat-head"><div class="agent-avatar">H</div><div><strong>Health assistant</strong><small>Online · Ready to analyze</small></div></header><div id="chat" class="chat"></div><div class="quick"><button onclick="sendQuick('start')">Start assessment</button><button onclick="sendQuick('analyze')">Analyze profile</button><button onclick="sendQuick('mealplan')">7-day meal plan</button><button onclick="sendQuick('workout')">Workout plan</button><button onclick="sendQuick('flags')">Diet flags</button></div><div class="composer"><input id="msg" placeholder="Ask about your health profile..."/><button id="btn" class="send" onclick="send()">➤</button></div></section>
<aside class="side"><section class="side-card"><h3>Body overview</h3><div class="metric"><div class="metric-icon">⚖</div><div><strong id="weightValue">—</strong><small>Weight</small></div></div><div class="metric"><div class="metric-icon">↕</div><div><strong id="heightValue">—</strong><small>Height</small></div></div><div class="metric"><div class="metric-icon">◉</div><div><strong id="bmiValue">—</strong><small>BMI estimate</small></div></div></section><section class="side-card"><h3>Daily targets</h3><div class="metric"><div class="metric-icon">♨</div><div><strong id="calorieValue">—</strong><small>Calories</small></div></div><div class="metric"><div class="metric-icon">●</div><div><strong id="goalValue">Maintain</strong><small>Goal</small></div></div></section><section class="side-card"><h3>Diet preferences</h3><div class="chips"><button class="chip" onclick="setDietPreference('vegan')">Vegan</button><button class="chip" onclick="setDietPreference('vegetarian')">Vegetarian</button><button class="chip" onclick="setDietPreference('non-veg')">Omnivore</button></div></section><section class="side-card disclaimer">General wellness guidance only. Teen nutrition and supplements should be discussed with a parent or healthcare professional.</section></aside></div>
<details class="side-card scan-card" id="body-scan">
  <summary>Body scan, BMI and fitness</summary>
  <div class="scan-body">
    <section>
      <h3>Scan your pose</h3>
      <p>Use a well-lit image with one person in view from head to feet. Images are processed in your browser.</p>
      <div class="scan-controls">
        <button class="chip" type="button" id="scan-camera">Start camera</button>
        <button class="chip" type="button" id="scan-capture" disabled>Capture pose</button>
        <button class="chip" type="button" id="scan-track" disabled>Track movement</button>
        <button class="chip" type="button" id="scan-clear" disabled>Clear scan</button>
      </div>
      <label>Choose a body photo<input id="scan-photo" type="file" accept="image/*"></label>
      <video id="scan-video" autoplay muted playsinline hidden></video>
      <canvas id="scan-preview" role="img" aria-label="Photo with detected pose landmarks" hidden></canvas>
      <p id="scan-status" role="status"></p>
      <p id="scan-movement" aria-live="off"></p>
    </section>
    <section>
      <h3>Calculate BMI</h3>
      <p>BMI is a screening measure calculated from your measured height and weight.</p>
      <form id="scan-bmi">
        <label>Height (cm)<input id="scan-height" type="number" min="1" step="any" required></label>
        <label>Weight (kg)<input id="scan-weight" type="number" min="1" step="any" required></label>
        <button class="chip" type="submit">Calculate BMI</button>
        <output id="scan-bmi-result" aria-live="polite"></output>
      </form>
      <p><a href="https://www.cdc.gov/bmi/about/">CDC guide to BMI</a></p>
    </section>
    <section>
      <h3>Build a fitness routine</h3>
      <ol>
        <li>Pick an activity you enjoy and put your first session on the calendar.</li>
        <li>Start at a pace you can sustain. Adults can build toward 150 minutes of moderate activity a week and two days of strength training.</li>
        <li>Log completed sessions and review your progress each week. Adjust the next week to fit your schedule and how you feel.</li>
      </ol>
      <p><a href="https://www.cdc.gov/healthy-weight-growth/physical-activity/index.html">CDC physical activity guidance</a></p>
      <h3>Workout suggestions from your scan</h3>
      <p id="scan-workout" role="status">Track movement to get suggestions for the exercises you demonstrate.</p>
      <ul id="scan-exercises" class="scan-videos"></ul>
      <details>
        <summary>Browse all exercise demos</summary>
        <ul id="scan-demo-library" class="scan-videos"></ul>
      </details>
      <p><a href="https://www.nhs.uk/live-well/exercise/strength-exercises/">NHS guide to strength exercises</a></p>
      <button class="chip" type="button" onclick="sendQuick('workout')">Get a profile-based plan in chat</button>
      <p><a href="#workout-library">Explore instructor-led workouts</a></p>
    </section>
    <section>
      <h3>Skin self-check</h3>
      <p>Use a mirror in good light to check your skin, including your scalp, back, nails and soles. The pose model tracks joints. Use your own observations for this check.</p>
      <label for="skin-observation">Have you noticed a spot that is new, different, changing, itching or bleeding?</label>
      <select id="skin-observation">
        <option value="">Choose an answer</option>
        <option value="yes">Yes</option>
        <option value="unsure">I'm unsure</option>
        <option value="no">I haven't noticed one</option>
      </select>
      <p id="skin-guidance" role="status"></p>
      <p><a href="https://www.aad.org/public/diseases/skin-cancer/check-skin">AAD illustrated skin self-exam</a></p>
    </section>
    <section>
      <h3>External health checklist</h3>
      <ul>
        <li><strong>Skin.</strong> Use a gentle cleanser and moisturize dry skin. Outdoors, use broad-spectrum SPF 30 or higher. <a href="https://www.aad.org/public/everyday-care/skin-care-basics/care/skin-care-budget">AAD skin care</a></li>
        <li><strong>Hair and scalp.</strong> Wash your hair regularly and rinse your scalp thoroughly. <a href="https://www.cdc.gov/hygiene/about/hair-and-scalp-hygiene.html">CDC scalp hygiene</a></li>
        <li><strong>Feet and nails.</strong> Wash and dry your feet, change damp socks, and keep toenails clean and trimmed. <a href="https://www.cdc.gov/hygiene/about/foot-hygiene.html">CDC foot hygiene</a></li>
        <li><strong>Teeth and gums.</strong> Brush twice daily with fluoride toothpaste and clean between your teeth daily. <a href="https://www.mouthhealthy.org/oral-health-recommendations/">ADA dental care</a></li>
        <li><strong>Eyes.</strong> Wear UV-blocking sunglasses outdoors and protective eyewear when the activity calls for it. <a href="https://www.nei.nih.gov/eye-health-information/healthy-vision/nei-for-kids/protective-eyewear">NEI eye protection</a></li>
      </ul>
    </section>
    <section>
      <h3>Food for staying active</h3>
      <p>Build meals around foods you enjoy from several groups. Try a whole grain, a protein source, and fruit or vegetables.</p>
      <ul>
        <li>Breakfast: oatmeal with berries and plain yogurt or an unsweetened fortified soy alternative.</li>
        <li>Lunch: lentils, brown rice, and vegetables.</li>
        <li>Dinner: salmon or tofu, quinoa, and roasted vegetables.</li>
      </ul>
      <p>For a plan that uses your assessment and diet preferences, complete your profile in chat.</p>
      <button class="chip" type="button" onclick="sendQuick('mealplan'); document.querySelector('.chat-card').scrollIntoView()">Open 7-day meal plan in chat</button>
      <p><a href="https://www.cdc.gov/healthy-weight-growth/healthy-eating/meals-snacks.html">CDC meal and snack ideas</a></p>
    </section>
  </div>
</details>

<section id="workout-library" class="side-card workout-library" aria-labelledby="workout-library-title">
  <div class="workout-head"><div><h2 id="workout-library-title">Workout video library</h2>
  <p>Choose a workout style and follow a real instructor at your own pace.</p></div>
  <label class="workout-instructor">Instructor
    <select id="workout-instructor">
      <option value="all">Any instructor</option><option value="woman">Women instructors</option>
      <option value="man">Men instructors</option>
    </select>
  </label></div>
  <div class="workout-filters" role="group" aria-label="Workout type">
    <button class="chip" type="button" data-workout-filter="All" aria-pressed="true">All</button>
<button class="chip" type="button" data-workout-filter="Strength" aria-pressed="false">Strength</button>
<button class="chip" type="button" data-workout-filter="Cardio" aria-pressed="false">Cardio</button>
<button class="chip" type="button" data-workout-filter="Pilates" aria-pressed="false">Pilates</button>
<button class="chip" type="button" data-workout-filter="Yoga" aria-pressed="false">Yoga</button>
<button class="chip" type="button" data-workout-filter="Dance" aria-pressed="false">Dance</button>
<button class="chip" type="button" data-workout-filter="Cycling" aria-pressed="false">Cycling</button>
<button class="chip" type="button" data-workout-filter="Mobility" aria-pressed="false">Mobility</button>
  </div>
  <section id="workout-player" hidden aria-label="Workout player">
    <div class="workout-player-head"><h3 id="workout-player-title" tabindex="-1"></h3><button id="workout-player-close" class="chip" type="button">Close video</button></div>
    <div id="workout-frame"></div>
    <p><a id="workout-player-source" target="_blank" rel="noopener noreferrer">Open instructor video</a></p>
  </section>
  <p id="workout-empty" role="status" hidden>No sessions match these filters. Try another workout type or select Any instructor.</p>
  <div class="workout-grid">
      <article class="workout-card" data-workout-kind="Strength" data-instructor="woman">
        <small>Strength · 20 min · Dumbbells</small>
        <h3>Full-body dumbbell strength</h3>
        <p>Standing squats, rows, presses and core work with Lindsey Bomgren.</p>
        <div class="workout-actions"><button class="chip" type="button" data-workout-video="8Ow41XXSdXg">Play here</button><a href="https://www.nourishmovelove.com/quick-full-body-workout/" target="_blank" rel="noopener noreferrer">Open instructor video</a></div>
      </article>
      <article class="workout-card" data-workout-kind="Strength" data-instructor="woman">
        <small>Strength · 20 min · No equipment</small>
        <h3>Bodyweight strength</h3>
        <p>A beginner session covering legs, upper body and core with Lindsey Bomgren.</p>
        <div class="workout-actions"><button class="chip" type="button" data-workout-video="C7-xW9mRNiI">Play here</button><a href="https://www.nourishmovelove.com/workout-routine-for-beginners/" target="_blank" rel="noopener noreferrer">Open instructor video</a></div>
      </article>
      <article class="workout-card" data-workout-kind="Cardio" data-instructor="woman">
        <small>Cardio · 10 min · Seated or standing</small>
        <h3>Low-intensity cardio</h3>
        <p>Follow marching and step patterns with the British Heart Foundation.</p>
        <div class="workout-actions"><button class="chip" type="button" data-workout-video="LyR0l_GEgZI">Play here</button><a href="https://www.bhf.org.uk/informationsupport/heart-matters-magazine/activity/aerobic-exercises" target="_blank" rel="noopener noreferrer">Open instructor video</a></div>
      </article>
      <article class="workout-card" data-workout-kind="Cardio" data-instructor="man">
        <small>Cardio · 20 min · Treadmill</small>
        <h3>Treadmill power walk</h3>
        <p>Follow James King III through walking intervals, with a warm-up and cool-down.</p>
        <div class="workout-actions"><button class="chip" type="button" data-workout-video="uHTpEIAgkZw">Play here</button><a href="https://sunnyhealthfitness.com/blogs/workouts/treadmill-power-walk-workout-beginner-20-minutes" target="_blank" rel="noopener noreferrer">Open instructor video</a></div>
      </article>
      <article class="workout-card" data-workout-kind="Pilates">
        <small>Pilates · 45 min · Mat helpful</small>
        <h3>Beginner mat Pilates</h3>
        <p>Follow InstructorLive through a beginner class focused on posture, strength and flexibility.</p>
        <div class="workout-actions"><a href="https://www.nhs.uk/live-well/exercise/pilates-and-yoga/pilates-for-beginners/" target="_blank" rel="noopener noreferrer">Open instructor video</a></div>
      </article>
      <article class="workout-card" data-workout-kind="Pilates">
        <small>Pilates · 30 min · Stable chair</small>
        <h3>Chair-based Pilates</h3>
        <p>An InstructorLive class for people who prefer chair support.</p>
        <div class="workout-actions"><a href="https://www.nhs.uk/live-well/exercise/pilates-and-yoga/chair-based-pilates-exercise-video/" target="_blank" rel="noopener noreferrer">Open instructor video</a></div>
      </article>
      <article class="workout-card" data-workout-kind="Yoga" data-instructor="woman">
        <small>Yoga · 20 min · Mat helpful</small>
        <h3>Beginner yoga foundations</h3>
        <p>Practice breathing and foundational poses with Adriene Mishler.</p>
        <div class="workout-actions"><button class="chip" type="button" data-workout-video="vNyJuQuuMC8">Play here</button><a href="https://yogawithadriene.com/yoga-for-beginners-20-minute-practice/" target="_blank" rel="noopener noreferrer">Open instructor video</a></div>
      </article>
      <article class="workout-card" data-workout-kind="Yoga">
        <small>Yoga · 50 min · Mat helpful</small>
        <h3>Vinyasa flow</h3>
        <p>Connect breath and movement in a longer class led by LJ.</p>
        <div class="workout-actions"><a href="https://www.nhs.uk/live-well/exercise/pilates-and-yoga/yoga-with-lj/" target="_blank" rel="noopener noreferrer">Open instructor video</a></div>
      </article>
      <article class="workout-card" data-workout-kind="Dance">
        <small>Dance · 45 min · Clear floor space</small>
        <h3>Beginner belly dance</h3>
        <p>An InstructorLive dance class that combines aerobic movement and core work.</p>
        <div class="workout-actions"><a href="https://www.nhs.uk/live-well/exercise/aerobic-exercises/belly-dancing-for-beginners/" target="_blank" rel="noopener noreferrer">Open instructor video</a></div>
      </article>
      <article class="workout-card" data-workout-kind="Cycling" data-instructor="man">
        <small>Cycling · 10 min · Stationary bike</small>
        <h3>Beginner stationary bike ride</h3>
        <p>Ride with Nathan Harris through a warm-up, pace changes and cool-down.</p>
        <div class="workout-actions"><a href="https://sunnyhealthfitness.com/blogs/workouts/10-minute-beginner-cycling-workout" target="_blank" rel="noopener noreferrer">Open instructor video</a></div>
      </article>
      <article class="workout-card" data-workout-kind="Mobility">
        <small>Mobility · No equipment</small>
        <h3>Warm-down stretches</h3>
        <p>Follow the NHS warm-down video to ease out of an exercise session.</p>
        <div class="workout-actions"><a href="https://www.nhs.uk/better-health/get-active/home-workout-videos/" target="_blank" rel="noopener noreferrer">Open instructor video</a></div>
      </article>
    <article class="workout-card" data-workout-kind="Strength" data-instructor="man">
      <small>Strength · 10 min · No equipment</small><h3>Beginner bodyweight strength</h3><p>Full-body strength with Jared Rodriguez.</p>
      <div class="workout-actions"><a href="https://sunnyhealthfitness.com/blogs/workouts/10-minute-bodyweight-strength-workout" target="_blank" rel="noopener noreferrer">Open instructor video</a></div>
    </article>
    <article class="workout-card" data-workout-kind="Pilates" data-instructor="woman">
      <small>Pilates · 20 min · No equipment</small><h3>Express mat Pilates</h3><p>A beginner-to-moderate class with Nicole McPherson.</p>
      <div class="workout-actions"><a href="https://www.youtube.com/watch?v=y2RcYo36boM" target="_blank" rel="noopener noreferrer">Open instructor video</a></div>
    </article>
    <article class="workout-card" data-workout-kind="Pilates" data-instructor="man">
      <small>Pilates · Mat helpful</small><h3>Beginner Pilates with Sean</h3><p>Learn basic Pilates movements with Sean Vigue.</p>
      <div class="workout-actions"><a href="https://www.youtube.com/watch?v=g9ZdfEAgzrY" target="_blank" rel="noopener noreferrer">Open instructor video</a></div>
    </article>
    <article class="workout-card" data-workout-kind="Yoga" data-instructor="man">
      <small>Yoga · 35 min · Mat helpful</small><h3>Beginner yoga with Sean</h3><p>Follow a beginner flow with Sean Vigue.</p>
      <div class="workout-actions"><a href="https://hasfit.com/workouts/yoga/yoga-for-beginners/" target="_blank" rel="noopener noreferrer">Open instructor video</a></div>
    </article>
    <article class="workout-card" data-workout-kind="Cycling" data-instructor="woman">
      <small>Cycling · 25 min · Stationary bike</small><h3>Beginner indoor cycling</h3><p>Learn cadence and resistance with Sydney Bueckert.</p>
      <div class="workout-actions"><a href="https://sunnyhealthfitness.com/blogs/workouts/beginner-cycle-bike-workout" target="_blank" rel="noopener noreferrer">Open instructor video</a></div>
    </article>
    <article class="workout-card" data-workout-kind="Mobility" data-instructor="man">
      <small>Mobility · 10 min · Foam roller</small><h3>Foam roller mobility</h3><p>A lower-body mobility session led by Jared Rodriguez.</p>
      <div class="workout-actions"><a href="https://sunnyhealthfitness.com/blogs/workouts/10-minute-foam-roller-workout" target="_blank" rel="noopener noreferrer">Open instructor video</a></div>
    </article>
  </div>
</section>
</main></div>
<script>
let accountToken = localStorage.getItem('health_account_token') || '';
let token = sessionStorage.getItem('guest_token') || '';
let sessionId = sessionStorage.getItem(accountToken ? 'account_session' : 'guest_session') || '';
const chat=document.getElementById('chat'),msg=document.getElementById('msg'),btn=document.getElementById('btn');
document.getElementById('today').textContent=new Intl.DateTimeFormat('en',{weekday:'long',month:'short',day:'numeric'}).format(new Date());
function addMsg(text,who){const w=document.createElement('div');w.className='msg '+who;const b=document.createElement('div');b.className='bubble';b.textContent=text;w.appendChild(b);chat.appendChild(w);chat.scrollTop=chat.scrollHeight}
let guestTokenRequest;
async function getGuestToken() {
  if (token) return token;
  if (!guestTokenRequest) {
    guestTokenRequest = (async () => {
      const response = await fetch('/api/auth/guest', {method:'POST'});
      if (!response.ok) throw new Error('Guest session unavailable');
      token = (await response.json()).access_token;
      sessionStorage.setItem('guest_token', token);
      return token;
    })().finally(() => { guestTokenRequest = undefined; });
  }
  return guestTokenRequest;
}
async function authFetch(url, options = {}) {
  const requestToken = accountToken || await getGuestToken();
  const headers = {'Content-Type':'application/json','Authorization':'Bearer '+requestToken};
  const response = await fetch(url, {...options, headers});
  if (response.status === 401 && accountToken && accountToken === requestToken) {
    signOut();
    addMsg('Your account session expired. Sign in again or continue as a guest.', 'bot');
  } else if (response.status === 401 && token === requestToken) {
    token = '';
    sessionId = '';
    sessionStorage.removeItem('guest_token');
    sessionStorage.removeItem('guest_session');
    addMsg('Your guest session expired. Try again to start a new session.', 'bot');
  }
  return response;
}
async function sendQuick(text){msg.value=text;await send()}
function updateMetrics(profile){if(!profile)return;if(profile.weight_kg)document.getElementById('weightValue').textContent=profile.weight_kg+' kg';if(profile.height_cm)document.getElementById('heightValue').textContent=profile.height_cm+' cm';if(profile.goal)document.getElementById('goalValue').textContent=profile.goal[0].toUpperCase()+profile.goal.slice(1);if(profile.weight_kg&&profile.height_cm){const h=profile.height_cm/100,b=profile.weight_kg/(h*h);document.getElementById('bmiValue').textContent=b.toFixed(1)}if(profile.age_years&&profile.sex_at_birth&&profile.height_cm&&profile.weight_kg&&profile.activity){const s=profile.sex_at_birth==='male';let bmr=10*profile.weight_kg+6.25*profile.height_cm-5*profile.age_years+(s?5:-161);const mult={sedentary:1.2,light:1.375,moderate:1.55,active:1.725,athlete:1.9}[profile.activity]||1.55;let cal=bmr*mult+(profile.goal==='lose'?-250:profile.goal==='gain'?250:0);cal=Math.max(cal,s?1600:1400);document.getElementById('calorieValue').textContent=Math.round(cal)+' kcal'}}
async function send() {
  const text = msg.value.trim();
  if (!text || btn.disabled) return;
  addMsg(text, 'me');
  msg.value = '';
  btn.disabled = true;
  try {
    const res = await authFetch('/api/message', {
      method:'POST', body:JSON.stringify({session_id:sessionId||null,message:text})
    });
    const data = await res.json();
    if (res.ok) {
      sessionId = data.session_id;
      sessionStorage.setItem(accountToken ? 'account_session' : 'guest_session', sessionId);
      addMsg(data.reply, 'bot');
      updateMetrics(data.profile);
    } else if (res.status !== 401) {
      addMsg(data.detail || 'Request failed', 'bot');
    }
  } catch {
    addMsg('Could not reach the Health Agent. Try again.', 'bot');
  } finally {
    btn.disabled = false;
  }
}
async function setDietPreference(pref){const commands=pref==='vegan'?['flag vegan on']:pref==='vegetarian'?['flag vegetarian on','flag vegan off']:['flag vegan off','flag vegetarian off'];for(const text of commands){const res=await authFetch('/api/message',{method:'POST',body:JSON.stringify({session_id:sessionId||null,message:text})});const data=await res.json();if(res.ok){sessionId=data.session_id;sessionStorage.setItem(accountToken ? 'account_session' : 'guest_session',sessionId);updateMetrics(data.profile)}}addMsg('Diet preference updated.','bot')}
async function downloadReport(){if(!sessionId)return alert('Complete the assessment first.');const name=prompt('Name for report','User');if(!name)return;const res=await authFetch('/api/download-report?session_id='+encodeURIComponent(sessionId)+'&name='+encodeURIComponent(name),{method:'GET'});if(!res.ok)return addMsg('Could not download the report yet.','bot');const blob=await res.blob(),url=URL.createObjectURL(blob),a=document.createElement('a');a.href=url;a.download='nutrition-report-'+name.replace(/\s+/g,'_')+'.docx';document.body.appendChild(a);a.click();URL.revokeObjectURL(url);a.remove()}
msg.addEventListener('keydown',e=>{if(e.key==='Enter')send()});
function signOut() {
  accountToken = '';
  localStorage.removeItem('health_account_token');
  sessionStorage.removeItem('account_session');
  sessionId = sessionStorage.getItem('guest_session') || '';
  document.getElementById('account-name').textContent = 'Guest';
  document.getElementById('account-link').hidden = false;
  document.getElementById('account-signout').hidden = true;
  instructor.value = 'all';
  applyWorkoutFilters();
}
document.getElementById('account-signout').addEventListener('click', () => {
  signOut();
  location.reload();
});
async function bootstrap() {
  if (accountToken) {
    try {
      const response = await fetch('/api/auth/me', {
        headers: {Authorization: 'Bearer ' + accountToken},
      });
      if (!response.ok) {
        signOut();
      } else {
        const account = await response.json();
        document.getElementById('account-name').textContent = account.full_name;
        document.getElementById('account-link').hidden = true;
        document.getElementById('account-signout').hidden = false;
        instructor.value = ['man', 'woman'].includes(account.gender) ? account.gender : 'all';
        applyWorkoutFilters();
      }
    } catch {
      addMsg('Could not load your saved workout preference. Try refreshing.', 'bot');
    }
  }
  addMsg('Welcome. Type “start” to begin your health assessment.', 'bot');
  const mode = new URLSearchParams(location.search).get('mode');
  if (['analyze','mealplan','workout'].includes(mode)) {
    await sendQuick(mode);
    history.replaceState({},'',location.pathname);
  }
}
const library = document.getElementById('workout-library');
const workoutFilters = library.querySelectorAll('[data-workout-filter]');
const workoutCards = library.querySelectorAll('[data-workout-kind]');
const instructor = document.getElementById('workout-instructor');
let workoutCategory = 'All';
function applyWorkoutFilters() {
  let count = 0;
  for (const card of workoutCards) {
    const kindMatches = workoutCategory === 'All' || card.dataset.workoutKind === workoutCategory;
    const instructorMatches = instructor.value === 'all' || card.dataset.instructor === instructor.value;
    card.hidden = !kindMatches || !instructorMatches;
    if (!card.hidden) count += 1;
  }
  document.getElementById('workout-empty').hidden = count > 0;
}
instructor.addEventListener('change', applyWorkoutFilters);
function selectWorkoutCategory(category) {
  workoutCategory = category;
  for (const button of workoutFilters) {
    button.setAttribute('aria-pressed', String(button.dataset.workoutFilter === category));
  }
  applyWorkoutFilters();
}
for (const filter of workoutFilters) {
  filter.addEventListener('click', () => selectWorkoutCategory(filter.dataset.workoutFilter));
}
for (const link of document.querySelectorAll('a[href="#body-scan"]')) {
  link.addEventListener('click', () => { document.getElementById('body-scan').open = true; });
}
const workoutPlayer = document.getElementById('workout-player');
const workoutFrame = document.getElementById('workout-frame');
const workoutTitle = document.getElementById('workout-player-title');
let lastWorkoutButton;
for (const button of library.querySelectorAll('[data-workout-video]')) {
  button.addEventListener('click', () => {
    lastWorkoutButton = button;
    const card = button.closest('article');
    const title = card.querySelector('h3').textContent;
    const player = document.createElement('iframe');
    player.src = 'https://www.youtube-nocookie.com/embed/' + button.dataset.workoutVideo;
    player.title = title;
    player.allow = 'encrypted-media; picture-in-picture; fullscreen';
    player.allowFullscreen = true;
    player.referrerPolicy = 'strict-origin-when-cross-origin';
    workoutFrame.replaceChildren(player);
    workoutTitle.textContent = title;
    document.getElementById('workout-player-source').href = card.querySelector('a').href;
    workoutPlayer.hidden = false;
    workoutTitle.focus();
  });
}
document.getElementById('workout-player-close').addEventListener('click', () => {
  workoutFrame.replaceChildren();
  workoutPlayer.hidden = true;
  if (lastWorkoutButton?.closest('article').hidden) {
    library.querySelector('[aria-pressed="true"]').focus();
  } else {
    lastWorkoutButton?.focus();
  }
});
bootstrap();
</script>
<script type="module" src="/daily-plan.js"></script>
<script type="module" src="/body-scan.js"></script>
</body>
</html>
"""


@app.get("/")
def index():
    return RedirectResponse(url="/analyzer")


@app.get("/login", response_class=HTMLResponse)
def login_page() -> str:
    return LOGIN_HTML


@app.get("/analyzer", response_class=HTMLResponse)
def analyzer_page() -> str:
    return APP_HTML


@app.get("/project-updates")
def project_updates() -> FileResponse:
    project = Path(__file__).resolve().parent
    path = project / "project-materials" / "Project Updates.html"
    if not path.is_file():
        path = project.parent / "Project Updates.html"
    return FileResponse(path, media_type="text/html")


@app.get("/daily-plan.js")
def daily_plan_script() -> FileResponse:
    return FileResponse(Path(__file__).with_name("daily-plan.js"), media_type="text/javascript")


@app.get("/body-scan.js")
def body_scan_script() -> FileResponse:
    return FileResponse(Path(__file__).with_name("body-scan.js"), media_type="text/javascript")


@app.get("/workout-videos/{name}.mp4")
def workout_video(name: str) -> FileResponse:
    if name not in {"sit-to-stand", "arm-raise", "curl"}:
        raise HTTPException(status_code=404, detail="Workout video not found")
    path = Path(__file__).with_name("workout-videos") / f"{name}.mp4"
    return FileResponse(path, media_type="video/mp4")


@app.get("/logout")
def logout_page():
    return RedirectResponse(url="/")


def _open_landing_page() -> None:
    try:
        webbrowser.open("http://127.0.0.1:8000/")
    except Exception:
        pass


if __name__ == "__main__":
    import uvicorn

    threading.Timer(1.0, _open_landing_page).start()
    uvicorn.run("health_agent:app", host="127.0.0.1", port=8000, reload=False)


# -----------------------------
# Parsing helpers
# -----------------------------

def _safe_float(x: str) -> Optional[float]:
    try:
        return float(x)
    except ValueError:
        return None


def parse_height_to_cm(text: str) -> Optional[float]:
    t = text.strip().lower()

    m = re.match(r"^\s*(\d+(\.\d+)?)\s*m\s*$", t)
    if m:
        return float(m.group(1)) * 100.0

    m = re.match(r"^\s*(\d+(\.\d+)?)\s*cm\s*$", t)
    if m:
        return float(m.group(1))

    m = re.match(r"^\s*(\d+(\.\d+)?)\s*(in|inch|inches)\s*$", t)
    if m:
        return float(m.group(1)) * 2.54

    m = re.match(r"^\s*(\d+)\s*'\s*(\d+)?\s*(\"|in|inch|inches)?\s*$", t)
    if m:
        feet = int(m.group(1))
        inches = int(m.group(2)) if m.group(2) else 0
        return (feet * 12 + inches) * 2.54

    m = re.match(r"^\s*(\d+)\s*(ft|feet)\s*(\d+)?\s*(in|inch|inches)?\s*$", t)
    if m:
        feet = int(m.group(1))
        inches = int(m.group(3)) if m.group(3) else 0
        return (feet * 12 + inches) * 2.54

    num = _safe_float(t)
    if num is not None and 80 <= num <= 230:
        return float(num)

    return None


def parse_weight_to_kg(text: str) -> Optional[float]:
    t = text.strip().lower()

    m = re.match(r"^\s*(\d+(\.\d+)?)\s*kg\s*$", t)
    if m:
        return float(m.group(1))

    m = re.match(r"^\s*(\d+(\.\d+)?)\s*(lb|lbs|pound|pounds)\s*$", t)
    if m:
        return float(m.group(1)) * 0.45359237

    num = _safe_float(t)
    if num is not None and 25 <= num <= 250:
        return float(num)

    return None


def extract_age(text: str) -> Optional[int]:
    t = text.lower().strip()
    m = re.search(r"\bage\s*[:=]?\s*(\d{1,2})\b", t)
    if m:
        a = int(m.group(1))
        if 5 <= a <= 100:
            return a
    # standalone like "15 years"
    m = re.search(r"\b(\d{1,2})\s*(y|yr|yrs|year|years)\b", t)
    if m:
        a = int(m.group(1))
        if 5 <= a <= 100:
            return a
    return None


def extract_sex(text: str) -> Optional[str]:
    t = text.lower()
    if re.search(r"\bmale\b", t):
        return "male"
    if re.search(r"\bfemale\b", t):
        return "female"
    return None


def extract_activity(text: str) -> Optional[str]:
    t = text.lower()
    m = re.search(r"\bactivity\s*[:=]?\s*(sedentary|light|moderate|active|athlete)\b", t)
    if m:
        return m.group(1)
    for k in ["sedentary", "light", "moderate", "active", "athlete"]:
        if re.search(rf"\b{k}\b", t):
            return k
    return None


def extract_goal(text: str) -> Optional[str]:
    t = text.lower()
    m = re.search(r"\bgoal\s*[:=]?\s*(maintain|lose|gain)\b", t)
    if m:
        return m.group(1)
    if re.search(r"\bmaintain\b", t):
        return "maintain"
    if re.search(r"\blose\b|\bcut\b|\bweight loss\b", t):
        return "lose"
    if re.search(r"\bgain\b|\bbulk\b|\bweight gain\b", t):
        return "gain"
    return None


def extract_height_weight(text: str) -> Tuple[Optional[float], Optional[float]]:
    """
    Attempt to find a height and weight anywhere in the message.
    Examples:
      "170 cm 60 kg"
      "5'7 132 lb"
      "height 170cm weight 60kg"
    """
    t = text.lower()

    # try explicit labels first
    m_h = re.search(r"\bheight\s*[:=]?\s*([0-9\.'\" ]+\s*(cm|m|ft|feet|in|inch|inches)?)\b", t)
    m_w = re.search(r"\bweight\s*[:=]?\s*([0-9\. ]+\s*(kg|lb|lbs|pound|pounds)?)\b", t)

    h = parse_height_to_cm(m_h.group(1)) if m_h else None
    w = parse_weight_to_kg(m_w.group(1)) if m_w else None

    if h is not None or w is not None:
        return h, w

    # fallback: scan tokens
    # height candidates
    height_candidates = []
    weight_candidates = []

    # common patterns in free text
    patterns = [
        r"(\d+(\.\d+)?)\s*cm",
        r"(\d+(\.\d+)?)\s*m",
        r"(\d+(\.\d+)?)\s*(in|inch|inches)",
        r"(\d+)\s*'\s*(\d+)?\s*(\"|in|inch|inches)?",
        r"(\d+)\s*(ft|feet)\s*(\d+)?\s*(in|inch|inches)?",
        r"(\d+(\.\d+)?)\s*kg",
        r"(\d+(\.\d+)?)\s*(lb|lbs|pound|pounds)",
    ]
    for pat in patterns:
        for m in re.finditer(pat, t):
            s = m.group(0)
            if any(u in s for u in ["kg", "lb", "lbs", "pound"]):
                weight_candidates.append(s)
            else:
                height_candidates.append(s)

    h2 = parse_height_to_cm(height_candidates[0]) if height_candidates else None
    w2 = parse_weight_to_kg(weight_candidates[0]) if weight_candidates else None
    return h2, w2


# -----------------------------
# Nutrition math
# -----------------------------

ACTIVITY_MULTIPLIERS: Dict[str, float] = {
    "sedentary": 1.2,
    "light": 1.375,
    "moderate": 1.55,
    "active": 1.725,
    "athlete": 1.9,
}


def bmi(weight_kg: float, height_cm: float) -> float:
    h_m = height_cm / 100.0
    return weight_kg / (h_m * h_m)


def bmi_category_adult(bmi_value: float) -> str:
    if bmi_value < 18.5:
        return "Underweight (adult cutoffs; teens use growth charts)"
    if bmi_value < 25:
        return "Healthy range (adult cutoffs; teens use growth charts)"
    if bmi_value < 30:
        return "Overweight (adult cutoffs; teens use growth charts)"
    return "Obesity (adult cutoffs; teens use growth charts)"


def mifflin_st_jeor_bmr(age: int, sex_at_birth: str, weight_kg: float, height_cm: float) -> float:
    s = sex_at_birth.strip().lower()
    if s == "male":
        return 10 * weight_kg + 6.25 * height_cm - 5 * age + 5
    return 10 * weight_kg + 6.25 * height_cm - 5 * age - 161


def estimate_tdee(bmr_kcal: float, activity: str) -> float:
    return bmr_kcal * ACTIVITY_MULTIPLIERS.get(activity, 1.55)


def teen_safe_goal_adjustment(goal: str) -> float:
    g = goal.lower().strip()
    if g == "lose":
        return -250.0
    if g == "gain":
        return 250.0
    return 0.0


def macro_targets(calories: float, weight_kg: float, goal: str) -> Dict[str, float]:
    g = goal.lower().strip()
    if g == "lose":
        protein_g = 1.4 * weight_kg
    elif g == "gain":
        protein_g = 1.3 * weight_kg
    else:
        protein_g = 1.2 * weight_kg

    protein_kcal = protein_g * 4.0
    fat_kcal = calories * 0.25
    fat_g = fat_kcal / 9.0

    remaining_kcal = max(0.0, calories - protein_kcal - fat_kcal)
    carbs_g = remaining_kcal / 4.0

    return {"protein_g": protein_g, "fat_g": fat_g, "carbs_g": carbs_g}


def healthy_weight_range_by_bmi(height_cm: float) -> Tuple[float, float]:
    h_m = height_cm / 100.0
    lo = 18.5 * (h_m * h_m)
    hi = 24.9 * (h_m * h_m)
    return lo, hi


# -----------------------------
# Supplements (general, teen-safe)
# -----------------------------

def supplement_suggestions(profile: UserProfile) -> List[str]:
    f = profile.dietary_flags
    out: List[str] = []

    out.append(
        "Food-first: consistent meals, protein, fruits/veg, whole grains, and calcium-rich foods. "
        "Supplements are only to cover gaps—not replace food."
    )

    if f["low_sun"] or f["picky_or_low_variety"]:
        out.append("Consider Vitamin D if sun/fortified foods are low; ask a clinician about a blood test if possible.")

    if f["vegan"]:
        out.append("Vitamin B12 is usually needed for vegan diets (or reliable fortified foods); confirm with a clinician/guardian.")

    if f["low_fish"] or f["vegan"] or f["vegetarian"]:
        out.append("Omega-3: if you rarely eat fatty fish, consider algae-based omega-3 or focus on chia/flax/walnuts.")

    if f["low_dairy"] or f["vegan"]:
        out.append("Calcium: prioritize fortified plant milks/tofu/greens; consider a supplement only if intake stays low.")

    if f["heavy_periods_or_low_iron_risk"] or f["vegan"]:
        out.append("Iron: supplement only with clinician guidance/labs (ferritin/iron). Food sources + vitamin C can help.")

    if f["no_iodized_salt_or_low_seafood"]:
        out.append("Iodine: if no iodized salt + low seafood/dairy, discuss iodine with a clinician (too much can be harmful).")

    out.append("Protein powder: optional convenience; prefer third-party tested basics, avoid 'performance' blends.")
    out.append("Avoid: fat-burners, megadose vitamins, hormone boosters, high-stimulant pre-workouts—risky for teens.")

    return out


# -----------------------------
# Meal template generator
# -----------------------------

MEAL_SPLITS = {
    "4_meals": [0.28, 0.34, 0.28, 0.10],  # breakfast, lunch, dinner, snack
    "5_meals": [0.22, 0.28, 0.28, 0.12, 0.10],  # + extra snack
}

DAYS = ["Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun"]


def pick_meal_bank(profile: UserProfile) -> Dict[str, List[str]]:
    f = profile.dietary_flags
    vegan = f["vegan"]
    vegetarian = f["vegetarian"] and not vegan
    low_dairy = f["low_dairy"]
    low_fish = f["low_fish"]

    # Keep these as templates, not recipes.
    if vegan:
        return {
            "breakfast": [
                "Oats + soy/pea milk + banana + peanut butter",
                "Tofu scramble + whole-grain toast + fruit",
                "Smoothie: soy milk + berries + oats + peanut butter",
            ],
            "lunch": [
                "Rice bowl: beans/lentils + veggies + salsa + avocado",
                "Chickpea salad wrap + fruit",
                "Tofu/tempeh stir-fry + rice",
            ],
            "dinner": [
                "Lentil pasta + tomato sauce + side salad",
                "Bean chili + rice + veggies",
                "Tofu curry + rice + vegetables",
            ],
            "snack": [
                "Trail mix (nuts + dried fruit)",
                "Hummus + pita + carrots",
                "Fortified plant yogurt + fruit",
            ],
        }

    if vegetarian:
        base = {
            "breakfast": [
                "Greek yogurt (or plant yogurt if low dairy) + granola + fruit",
                "Eggs + toast + fruit",
                "Oats + milk (or fortified plant milk) + berries",
            ],
            "lunch": [
                "Bean & cheese (or tofu) burrito bowl",
                "Egg salad sandwich + fruit",
                "Lentil soup + bread + side salad",
            ],
            "dinner": [
                "Pasta + veggies + cheese (or tofu)",
                "Stir-fry: tofu/eggs + rice + veggies",
                "Baked potatoes + beans + veggies",
            ],
            "snack": [
                "Cottage cheese (or plant yogurt) + fruit",
                "Peanut butter sandwich",
                "Cheese + crackers (or nuts + fruit)",
            ],
        }
        if low_dairy:
            base["breakfast"] = [
                "Oats + fortified plant milk + berries",
                "Eggs + toast + fruit",
                "Smoothie: fortified plant milk + berries + oats",
            ]
            base["snack"] = [
                "Nuts + fruit",
                "Hummus + pita",
                "Peanut butter toast",
            ]
        return base

    # Omnivore
    bank = {
        "breakfast": [
            "Eggs + toast + fruit",
            "Greek yogurt + granola + fruit",
            "Oats + milk (or fortified plant milk) + berries",
        ],
        "lunch": [
            "Chicken/turkey sandwich + fruit + veggies",
            "Rice bowl: chicken/beans + veggies",
            "Tuna (or beans if low fish) wrap + fruit",
        ],
        "dinner": [
            "Salmon (or chicken) + rice/potatoes + veggies",
            "Lean meat/tofu stir-fry + rice + veggies",
            "Pasta + lean protein + side salad",
        ],
        "snack": [
            "Yogurt + fruit",
            "Hummus + pita + carrots",
            "Nuts + fruit",
        ],
    }
    if low_fish:
        bank["lunch"] = [
            "Chicken/turkey sandwich + fruit + veggies",
            "Rice bowl: chicken/beans + veggies",
            "Bean burrito bowl + veggies",
        ]
        bank["dinner"] = [
            "Chicken + rice/potatoes + veggies",
            "Lean meat/tofu stir-fry + rice + veggies",
            "Pasta + lean protein + side salad",
        ]
    if low_dairy:
        bank["breakfast"] = [
            "Eggs + toast + fruit",
            "Oats + fortified plant milk + berries",
            "Smoothie: fortified plant milk + berries + oats",
        ]
        bank["snack"] = [
            "Nuts + fruit",
            "Hummus + pita + carrots",
            "Peanut butter toast",
        ]
    return bank


def mealplan_week(profile: UserProfile, calories: float, macros: Dict[str, float]) -> str:
    bank = pick_meal_bank(profile)

    # choose 4 meals by default; athlete -> 5 meals
    split = MEAL_SPLITS["5_meals"] if profile.activity == "athlete" else MEAL_SPLITS["4_meals"]
    meal_names = ["Breakfast", "Lunch", "Dinner", "Snack"] if len(split) == 4 else ["Breakfast", "Lunch", "Dinner", "Snack 1", "Snack 2"]

    meal_kcals = [round(calories * p) for p in split]

    def pick(lst: List[str], i: int) -> str:
        return lst[i % len(lst)]

    lines: List[str] = []
    lines.append("7-Day Meal Template (simple, repeatable)")
    lines.append(f"Daily target: ~{round(calories)} kcal | Protein ~{round(macros['protein_g'])}g | Fat ~{round(macros['fat_g'])}g | Carbs ~{round(macros['carbs_g'])}g")
    lines.append("")
    lines.append("Meal calorie targets:")
    for name, kcal in zip(meal_names, meal_kcals):
        lines.append(f"  - {name}: ~{kcal} kcal")
    lines.append("")
    lines.append("Weekly plan (swap similar foods freely):")

    for d_i, day in enumerate(DAYS):
        b = pick(bank["breakfast"], d_i)
        l = pick(bank["lunch"], d_i + 1)
        dn = pick(bank["dinner"], d_i + 2)
        s1 = pick(bank["snack"], d_i + 3)

        if len(split) == 4:
            lines.append(f"{day}:")
            lines.append(f"  Breakfast: {b}")
            lines.append(f"  Lunch:     {l}")
            lines.append(f"  Dinner:    {dn}")
            lines.append(f"  Snack:     {s1}")
        else:
            s2 = pick(bank["snack"], d_i + 4)
            lines.append(f"{day}:")
            lines.append(f"  Breakfast: {b}")
            lines.append(f"  Lunch:     {l}")
            lines.append(f"  Dinner:    {dn}")
            lines.append(f"  Snack 1:   {s1}")
            lines.append(f"  Snack 2:   {s2}")

        lines.append("")

    lines.append("Portion tips (to match targets):")
    lines.append("  - Add protein: extra beans/tofu/eggs/chicken/yogurt.")
    lines.append("  - Add calories: olive oil, nuts, avocado, extra rice/oats.")
    lines.append("  - Reduce calories: smaller starch portions, more veggies, keep protein steady.")
    lines.append("  - Hydration + sleep: huge for energy and health.")
    return "\n".join(lines)


# -----------------------------
# Conversation logic
# -----------------------------

HELP_TEXT = (
    "Commands:\n"
    "  start      guided setup\n"
    "  analyze    compute calories/macros + supplement considerations\n"
    "  mealplan   generate a 7-day meal template\n"
    "  workout    generate an activity-based gym training plan\n"
    "  flags      set diet/lifestyle flags quickly\n"
    "  show       show current saved profile\n"
    "  reset      clear session\n"
    "  help       show help\n\n"
    "You can also type details directly:\n"
    "  age 15\n"
    "  male / female\n"
    "  170 cm or 5'7\n"
    "  60 kg or 132 lb\n"
    "  activity moderate\n"
    "  goal maintain / lose / gain\n"
)

FLAG_KEYS = [
    "vegan",
    "vegetarian",
    "low_dairy",
    "low_fish",
    "low_sun",
    "heavy_periods_or_low_iron_risk",
    "picky_or_low_variety",
    "no_iodized_salt_or_low_seafood",
]


def profile_complete(p: UserProfile) -> bool:
    return all([
        p.age_years is not None,
        p.sex_at_birth is not None,
        p.height_cm is not None,
        p.weight_kg is not None,
        p.activity is not None,
        p.goal is not None,
    ])


def teen_guardrail_note(p: UserProfile) -> str:
    if p.age_years is None:
        return ""
    if 13 <= p.age_years <= 17:
        return "Teen note: needs can vary with growth/puberty/sports. Discuss weight changes or supplements with a parent/guardian + clinician.\n\n"
    return "Note: This tool is general wellness guidance, not medical advice.\n\n"


def analyze_text(profile: UserProfile) -> str:
    if not profile_complete(profile):
        return (
            "I’m missing some info. Please provide:\n"
            "- age (13–17)\n- sex at birth (male/female)\n- height (cm or 5'7)\n- weight (kg or lb)\n- activity (sedentary/light/moderate/active/athlete)\n- goal (maintain/lose/gain)\n\n"
            "Example: “age 15, male, 170 cm, 60 kg, activity moderate, goal maintain”."
        )

    age = int(profile.age_years or 0)
    sex = str(profile.sex_at_birth)
    h = float(profile.height_cm or 0)
    w = float(profile.weight_kg or 0)
    activity = str(profile.activity)
    goal = str(profile.goal)

    b = bmi(w, h)
    cat = bmi_category_adult(b)

    bmr = mifflin_st_jeor_bmr(age, sex, w, h)
    tdee = estimate_tdee(bmr, activity)
    target = tdee + teen_safe_goal_adjustment(goal)

    min_floor = 1600.0 if sex == "male" else 1400.0
    target = max(target, min_floor)

    macros = macro_targets(target, w, goal)
    lo_w, hi_w = healthy_weight_range_by_bmi(h)

    lines: List[str] = []
    lines.append(teen_guardrail_note(profile).rstrip())
    lines.append("Nutrition Estimate Report")
    lines.append("------------------------")
    lines.append(f"Height: {h:.1f} cm | Weight: {w:.1f} kg")
    lines.append(f"BMI: {b:.1f} → {cat}")
    lines.append(f"Rough adult-BMI 'healthy' weight range: {lo_w:.1f}–{hi_w:.1f} kg")
    lines.append("")
    lines.append(f"BMR:  {bmr:.0f} kcal/day")
    lines.append(f"TDEE: {tdee:.0f} kcal/day (activity: {activity})")

    label = "maintain" if goal == "maintain" else ("mild deficit" if goal == "lose" else "mild surplus")
    lines.append(f"Target calories: {target:.0f} kcal/day ({label}; conservative for teens)")
    lines.append("")
    lines.append("Macro targets (approx):")
    lines.append(f"  Protein: {macros['protein_g']:.0f} g/day")
    lines.append(f"  Fat:     {macros['fat_g']:.0f} g/day")
    lines.append(f"  Carbs:   {macros['carbs_g']:.0f} g/day")
    lines.append("")
    lines.append("Supplement considerations (no dosing):")
    for s in supplement_suggestions(profile):
        lines.append(f"  - {s}")
    lines.append("")
    lines.append("Try: 'mealplan' to get a weekly template, or 'flags' to refine supplement suggestions.")
    return "\n".join([l for l in lines if l != ""])


def set_flags_quick(profile: UserProfile) -> str:
    f = profile.dietary_flags
    lines = [
        "Set flags by typing like:",
        "  flag vegan on",
        "  flag low_fish on",
        "  flag low_sun off",
        "",
        "Current flags:"
    ]
    for k in FLAG_KEYS:
        lines.append(f"  - {k}: {f.get(k, False)}")
    return "\n".join(lines)


def apply_flag_command(profile: UserProfile, text: str) -> Optional[str]:
    """
    flag <name> on/off
    """
    t = text.strip().lower()
    m = re.match(r"^\s*flag\s+([a-z0-9_]+)\s+(on|off)\s*$", t)
    if not m:
        return None

    name = m.group(1)
    val = m.group(2) == "on"
    if name not in profile.dietary_flags:
        return f"Unknown flag '{name}'. Available: {', '.join(FLAG_KEYS)}"
    if name == "vegan" and val:
        profile.dietary_flags["vegetarian"] = True
    profile.dietary_flags[name] = val
    return f"Set {name} = {val}. Type 'analyze' or 'mealplan'."


def upsert_profile_from_text(profile: UserProfile, text: str) -> List[str]:
    notes: List[str] = []

    age = extract_age(text)
    if age is not None:
        profile.age_years = age
        notes.append(f"Age set to {age}.")

    sex = extract_sex(text)
    if sex is not None:
        profile.sex_at_birth = sex
        notes.append(f"Sex at birth set to {sex}.")

    act = extract_activity(text)
    if act is not None:
        profile.activity = act
        notes.append(f"Activity set to {act}.")

    goal = extract_goal(text)
    if goal is not None:
        profile.goal = goal
        notes.append(f"Goal set to {goal}.")

    h, w = extract_height_weight(text)
    if h is not None:
        if 120 <= h <= 220:
            profile.height_cm = h
            notes.append(f"Height set to {h:.1f} cm.")
        else:
            notes.append("Height looked unusual—please re-check.")

    if w is not None:
        if 30 <= w <= 250:
            profile.weight_kg = w
            notes.append(f"Weight set to {w:.1f} kg.")
        else:
            notes.append("Weight looked unusual—please re-check.")

    return notes


def guided_next_question(profile: UserProfile) -> str:
    if profile.age_years is None:
        return "What’s your age (13–17)? (Example: “age 15”)"
    if profile.sex_at_birth is None:
        return "Sex at birth? (male/female)"
    if profile.height_cm is None:
        return "Your height? (Example: “170 cm” or “5'7”)"
    if profile.weight_kg is None:
        return "Your weight? (Example: “60 kg” or “132 lb”)"
    if profile.activity is None:
        return "Activity level? (sedentary/light/moderate/active/athlete)"
    if profile.goal is None:
        profile.goal = "maintain"
    return "Type 'analyze' for report, 'mealplan' for 7-day diet, or 'workout' for gym training plan."


def mealplan_text(profile: UserProfile) -> str:
    if not profile_complete(profile):
        return "Please complete your profile first (type 'start' or paste your details), then try 'mealplan'."

    age = int(profile.age_years or 0)
    sex = str(profile.sex_at_birth)
    h = float(profile.height_cm or 0)
    w = float(profile.weight_kg or 0)
    activity = str(profile.activity)
    goal = str(profile.goal)

    bmr = mifflin_st_jeor_bmr(age, sex, w, h)
    tdee = estimate_tdee(bmr, activity)
    target = max(tdee + teen_safe_goal_adjustment(goal), 1600.0 if sex == "male" else 1400.0)
    macros = macro_targets(target, w, goal)

    header = teen_guardrail_note(profile)
    return header + mealplan_week(profile, target, macros)


def workout_plan_text(profile: UserProfile) -> str:
    if profile.activity is None:
        return (
            "I need your activity level first. Set it with text like:\n"
            "- activity sedentary\n- activity light\n- activity moderate\n- activity active\n- activity athlete"
        )
    if profile.goal is None:
        profile.goal = "maintain"

    activity = str(profile.activity).lower()
    goal = str(profile.goal).lower()
    goal_focus = {
        "lose": "fat loss with muscle retention",
        "maintain": "body recomposition and consistency",
        "gain": "muscle and strength gain",
    }.get(goal, "general fitness")

    templates: Dict[str, Dict[str, Any]] = {
        "sedentary": {
            "days": 3,
            "split": ["Day 1 Full Body", "Day 2 Cardio + Core", "Day 3 Full Body"],
            "cardio": "20-25 min brisk walk or cycling (2-3 days/week)",
            "steps": "6000-8000 steps/day",
            "strength": "2 sets per exercise, 10-12 reps",
        },
        "light": {
            "days": 4,
            "split": ["Day 1 Upper", "Day 2 Lower", "Day 3 Cardio + Core", "Day 4 Full Body"],
            "cardio": "25-30 min moderate cardio (2-3 days/week)",
            "steps": "7000-9000 steps/day",
            "strength": "3 sets per exercise, 8-12 reps",
        },
        "moderate": {
            "days": 5,
            "split": ["Day 1 Push", "Day 2 Pull", "Day 3 Legs", "Day 4 Cardio + Core", "Day 5 Full Body"],
            "cardio": "30 min intervals or incline walk (2-3 days/week)",
            "steps": "8000-10000 steps/day",
            "strength": "3-4 sets per exercise, 6-12 reps",
        },
        "active": {
            "days": 5,
            "split": ["Day 1 Push", "Day 2 Pull", "Day 3 Legs", "Day 4 Upper Hypertrophy", "Day 5 Lower + Conditioning"],
            "cardio": "30-35 min structured cardio (3 days/week)",
            "steps": "9000-11000 steps/day",
            "strength": "4 sets per exercise, 6-10 reps compounds, 10-15 accessories",
        },
        "athlete": {
            "days": 6,
            "split": ["Day 1 Power Lower", "Day 2 Power Upper", "Day 3 Conditioning", "Day 4 Hypertrophy Lower", "Day 5 Hypertrophy Upper", "Day 6 Mobility + Sport Skills"],
            "cardio": "Sport-specific intervals + zone-2 conditioning",
            "steps": "10000+ steps/day as tolerated",
            "strength": "4-5 sets per key lifts with periodized intensity",
        },
    }
    plan = templates.get(activity, templates["moderate"])

    lines: List[str] = []
    lines.append(teen_guardrail_note(profile).rstrip())
    lines.append("Gym Training Plan")
    lines.append("-----------------")
    lines.append(f"Goal focus: {goal_focus}")
    lines.append(f"Activity level: {activity}")
    lines.append(f"Training days/week: {plan['days']}")
    lines.append("")
    lines.append("Weekly split:")
    for item in plan["split"]:
        lines.append(f"  - {item}")
    lines.append("")
    lines.append("Session blueprint:")
    lines.append(f"  - Strength prescription: {plan['strength']}")
    lines.append("  - Main lifts: squat/hinge/push/pull/lunge/core patterns")
    lines.append("  - Warm-up: 8-10 min dynamic mobility + activation")
    lines.append("  - Cool-down: 5-8 min easy cardio + stretching")
    lines.append("")
    lines.append("Conditioning and activity targets:")
    lines.append(f"  - Cardio: {plan['cardio']}")
    lines.append(f"  - Daily movement: {plan['steps']}")
    lines.append("")
    lines.append("Progression rules:")
    lines.append("  - Add 1-2 reps each week, then increase weight by 2.5-5%")
    lines.append("  - Keep 1-2 reps in reserve on most sets")
    lines.append("  - Deload every 5th or 6th week if fatigue is high")
    lines.append("")
    lines.append("Type 'analyze' for BMI/calorie/macros and 'mealplan' for 7-day diet support.")
    return "\n".join([l for l in lines if l != ""])


def show_profile(profile: UserProfile) -> str:
    d = asdict(profile)
    return "Current profile:\n" + "\n".join([
        f"- age_years: {d.get('age_years')}",
        f"- sex_at_birth: {d.get('sex_at_birth')}",
        f"- height_cm: {d.get('height_cm')}",
        f"- weight_kg: {d.get('weight_kg')}",
        f"- activity: {d.get('activity')}",
        f"- goal: {d.get('goal')}",
        "Flags:",
        *[f"  - {k}: {profile.dietary_flags.get(k)}" for k in FLAG_KEYS],
    ])


def handle_message(profile: UserProfile, message: str) -> str:
    msg = message.strip()

    if not msg:
        return "Type 'help' for commands."

    cmd = msg.lower().strip()

    if cmd in {"help", "?"}:
        return HELP_TEXT

    if cmd == "reset":
        profile.age_years = None
        profile.sex_at_birth = None
        profile.height_cm = None
        profile.weight_kg = None
        profile.activity = None
        profile.goal = "maintain"
        profile.dietary_flags = {k: False for k in profile.dietary_flags.keys()}
        return "Reset done. Type 'start' to begin."

    if cmd == "show":
        return show_profile(profile)

    if cmd == "flags":
        return set_flags_quick(profile)

    maybe_flag = apply_flag_command(profile, msg)
    if maybe_flag is not None:
        return maybe_flag

    if cmd == "start":
        return "Let’s set you up.\n" + guided_next_question(profile)

    if cmd == "analyze":
        return analyze_text(profile)

    if cmd == "mealplan":
        return mealplan_text(profile)

    if cmd in {"workout", "gym", "training", "workout plan", "gym training"}:
        return workout_plan_text(profile)

    # Otherwise: treat as free-text updates
    updates = upsert_profile_from_text(profile, msg)
    if updates:
        tail = guided_next_question(profile)
        return "\n".join(updates) + "\n\n" + tail

    # No structured info detected
    return (
        "I didn’t catch numbers/fields in that message.\n"
        "Try: “age 15, male, 170 cm, 60 kg, activity moderate, goal maintain”\n"
        "Or type 'start' for guided setup."
    )


# -----------------------------
# LangGraph + LLM orchestration
# -----------------------------

class AgentState(TypedDict):
    message: str
    deterministic_reply: str
    profile_snapshot: Dict[str, Any]
    final_reply: str


def build_llm_reply(message: str, profile: UserProfile, deterministic_reply: str) -> str:
    if ChatOpenAI is None:
        return deterministic_reply
    if not os.environ.get("OPENAI_API_KEY"):
        return deterministic_reply + "\n\n(LLM disabled: set OPENAI_API_KEY to enable LangGraph AI responses.)"

    llm = ChatOpenAI(model=os.environ.get("HEALTH_AGENT_MODEL", "gpt-4o-mini"), temperature=0.2)
    profile_json = json.dumps(asdict(profile), indent=2)
    prompt = (
        "You are a nutrition assistant for educational guidance only.\n"
        "Use the deterministic tool output as source of truth. Keep advice concise and safe.\n"
        "Never provide medication instructions or supplement dosages.\n\n"
        f"User message:\n{message}\n\n"
        f"Profile JSON:\n{profile_json}\n\n"
        f"Deterministic reply:\n{deterministic_reply}\n\n"
        "Return a helpful final reply that preserves key numbers and recommendations."
    )
    ai = llm.invoke(prompt)
    return str(ai.content).strip() if ai and ai.content else deterministic_reply


def create_langgraph_executor():
    if StateGraph is None or END is None:
        return None

    workflow = StateGraph(AgentState)

    def deterministic_node(state: AgentState) -> AgentState:
        return state

    def llm_node(state: AgentState) -> AgentState:
        # Commands should remain deterministic to preserve strict math outputs.
        command_like = state["message"].strip().lower() in {
            "help", "?", "start", "analyze", "mealplan", "workout", "gym", "training",
            "workout plan", "gym training", "show", "flags", "reset"
        } or state["message"].strip().lower().startswith("flag ")
        if command_like:
            state["final_reply"] = state["deterministic_reply"]
            return state
        state["final_reply"] = build_llm_reply(
            state["message"],
            UserProfile(**state["profile_snapshot"]),
            state["deterministic_reply"],
        )
        return state

    workflow.add_node("deterministic", deterministic_node)
    workflow.add_node("llm", llm_node)
    workflow.set_entry_point("deterministic")
    workflow.add_edge("deterministic", "llm")
    workflow.add_edge("llm", END)
    return workflow.compile()


LANGGRAPH_EXECUTOR = create_langgraph_executor()


def handle_message_with_ai(profile: UserProfile, message: str) -> str:
    deterministic_reply = handle_message(profile, message)
    if LANGGRAPH_EXECUTOR is None:
        return deterministic_reply + "\n\n(LangGraph unavailable: install langgraph and langchain-openai.)"
    state: AgentState = {
        "message": message,
        "deterministic_reply": deterministic_reply,
        "profile_snapshot": asdict(profile),
        "final_reply": deterministic_reply,
    }
    result = LANGGRAPH_EXECUTOR.invoke(state)
    return str(result.get("final_reply", deterministic_reply))


# -----------------------------
# API
# -----------------------------

@app.post("/api/auth/guest")
def create_guest_session() -> JSONResponse:
    guest_id = -uuid.uuid4().int
    return JSONResponse(
        {"access_token": create_access_token(guest_id, "")},
        headers={"Cache-Control": "no-store"},
    )


@app.post("/api/auth/register", response_model=AuthResponse)
def register(req: RegisterRequest):
    email = normalize_email(req.email)
    full_name = req.full_name.strip()
    if len(req.password) < 8:
        raise HTTPException(status_code=400, detail="Password must be at least 8 characters")
    if not full_name:
        raise HTTPException(status_code=400, detail="Full name is required")

    conn = sqlite3.connect(DB_PATH)
    try:
        password_hash = hash_password(req.password)
        cur = conn.execute(
            "INSERT INTO users (full_name, email, password_hash, created_at, gender) VALUES (?, ?, ?, ?, ?)",
            (full_name, email, password_hash, datetime.utcnow().isoformat(), req.gender),
        )
        conn.commit()
        user_id = int(cur.lastrowid)
    except sqlite3.IntegrityError as exc:
        raise HTTPException(status_code=409, detail="Email already registered") from exc
    finally:
        conn.close()

    send_welcome_email(email, full_name)
    token = create_access_token(user_id, email)
    return AuthResponse(access_token=token, user_id=user_id, email=email, full_name=full_name)


@app.post("/api/auth/login", response_model=AuthResponse)
def login(req: LoginRequest):
    email = normalize_email(req.email)
    conn = sqlite3.connect(DB_PATH)
    row = conn.execute(
        "SELECT id, full_name, email, password_hash FROM users WHERE email = ?",
        (email,),
    ).fetchone()
    conn.close()

    if not row or not verify_password(req.password, str(row[3])):
        raise HTTPException(status_code=401, detail="Invalid credentials")

    user_id = int(row[0])
    full_name = str(row[1])
    token = create_access_token(user_id, str(row[2]))
    return AuthResponse(access_token=token, user_id=user_id, email=str(row[2]), full_name=full_name)


@app.get("/api/auth/me")
def me(authorization: Optional[str] = Header(default=None)):
    user = get_current_user(authorization)
    conn = sqlite3.connect(DB_PATH)
    row = conn.execute(
        "SELECT id, full_name, email, created_at, gender FROM users WHERE id = ?",
        (user["user_id"],),
    ).fetchone()
    conn.close()
    if not row:
        raise HTTPException(status_code=404, detail="User not found")
    return {"id": int(row[0]), "full_name": str(row[1]), "email": str(row[2]), "created_at": str(row[3]), "gender": row[4]}


@app.post("/api/message", response_model=ChatResponse)
def api_message(req: ChatRequest, authorization: Optional[str] = Header(default=None)) -> JSONResponse:
    user = get_current_user(authorization)
    session_id, profile = get_or_create_profile_for_user(user["user_id"], req.session_id)
    reply = handle_message_with_ai(profile, req.message)
    return JSONResponse(
        ChatResponse(session_id=session_id, reply=reply, profile=asdict(profile)).model_dump()
    )


@app.get("/api/download-report")
def download_report(
    session_id: str,
    name: str = "User",
    authorization: Optional[str] = Header(default=None),
):
    """Download the nutrition report as a Word document"""
    user = get_current_user(authorization)
    profile = USER_SESSIONS.get(user["user_id"], {}).get(session_id)
    if profile is None or not profile_complete(profile):
        return JSONResponse({"error": "Profile not found or incomplete"}, status_code=404)

    doc_bytes = generate_diet_report(profile, name)
    filename = f"nutrition_report_{name.replace(' ', '_')}.docx"
    return StreamingResponse(
        iter([doc_bytes.getvalue()]),
        media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        headers={"Content-Disposition": f"attachment; filename={filename}"},
    )

