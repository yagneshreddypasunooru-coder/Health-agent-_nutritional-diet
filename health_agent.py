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
from typing import Dict, Optional, List, Tuple, Any, TypedDict
from datetime import datetime
from email.message import EmailMessage

from fastapi import FastAPI, HTTPException, Header, status
from fastapi.responses import HTMLResponse, JSONResponse, StreamingResponse, RedirectResponse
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
DB_PATH = os.path.expanduser("~/Desktop/health_agent_users.db")
TOKEN_SECRET = os.environ.get("HEALTH_AGENT_TOKEN_SECRET", secrets.token_hex(32))
TOKEN_TTL_SECONDS = 60 * 60 * 24


# -----------------------------
def init_auth_db() -> None:
    conn = sqlite3.connect(DB_PATH)
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS users (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            full_name TEXT NOT NULL,
            email TEXT UNIQUE NOT NULL,
            password_hash TEXT NOT NULL,
            created_at TEXT NOT NULL
        )
        """
    )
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
  <title>Login | Nutrition Chat Analyzer</title>
  <style>
    * { box-sizing: border-box; margin: 0; padding: 0; }
    body {
      min-height: 100vh;
      font-family: system-ui, -apple-system, Segoe UI, Roboto, Arial, sans-serif;
      background:
        linear-gradient(135deg, rgba(0,0,0,.55), rgba(0,0,0,.2)),
        url('https://images.unsplash.com/photo-1490645935967-10de6ba17061?w=1600&fit=crop');
      background-size: cover;
      background-position: center;
      display: grid;
      place-items: center;
      padding: 20px;
    }
    .card {
      width: min(520px, 100%);
      background: rgba(255,255,255,.14);
      border: 1px solid rgba(255,255,255,.32);
      border-radius: 22px;
      backdrop-filter: blur(16px);
      box-shadow: 0 24px 60px rgba(0,0,0,.28);
      padding: 26px;
      color: #fff;
    }
    h1 { font-size: 30px; margin-bottom: 8px; }
    p { font-size: 14px; color: rgba(255,255,255,.88); margin-bottom: 16px; }
    .row { display: grid; grid-template-columns: 1fr; gap: 10px; margin-bottom: 10px; }
    input {
      width: 100%;
      border: 0;
      border-radius: 12px;
      padding: 12px 14px;
      background: rgba(255,255,255,.93);
      color: #1f2937;
      font-size: 14px;
    }
    .actions { display: flex; gap: 10px; margin-top: 8px; }
    button {
      flex: 1;
      border: 0;
      border-radius: 12px;
      padding: 11px 14px;
      color: #fff;
      cursor: pointer;
      font-weight: 700;
    }
    .login { background: linear-gradient(135deg,#10b981,#059669); }
    .register { background: linear-gradient(135deg,#2563eb,#1d4ed8); }
    .msg { margin-top: 12px; font-size: 13px; color: #fef9c3; min-height: 18px; }
  </style>
</head>
<body>
  <div class="card">
    <h1>Health Agent</h1>
    <p>Login or register, then the analyzer opens on a separate page.</p>
    <div class="row">
      <input id="fullName" placeholder="Full name (for register)" />
      <input id="email" placeholder="Email" />
      <input id="password" type="password" placeholder="Password (min 8 chars)" />
    </div>
    <div class="actions">
      <button class="register" onclick="registerUser()">Register</button>
      <button class="login" onclick="loginUser()">Login</button>
    </div>
    <div id="msg" class="msg"></div>
  </div>

<script>
  const msgEl = document.getElementById("msg");
  function setMsg(text) { msgEl.textContent = text; }

  async function registerUser() {
    const full_name = document.getElementById("fullName").value.trim();
    const email = document.getElementById("email").value.trim();
    const password = document.getElementById("password").value;
    const res = await fetch("/api/auth/register", {
      method: "POST",
      headers: {"Content-Type":"application/json"},
      body: JSON.stringify({ full_name, email, password })
    });
    const data = await res.json();
    if (!res.ok) return setMsg(data.detail || "Registration failed");
    localStorage.setItem("auth_token", data.access_token);
    localStorage.removeItem("session_id");
    const next = new URLSearchParams(window.location.search).get("next");
    window.location.href = next || "/analyzer";
  }

  async function loginUser() {
    const email = document.getElementById("email").value.trim();
    const password = document.getElementById("password").value;
    const res = await fetch("/api/auth/login", {
      method: "POST",
      headers: {"Content-Type":"application/json"},
      body: JSON.stringify({ email, password })
    });
    const data = await res.json();
    if (!res.ok) return setMsg(data.detail || "Login failed");
    localStorage.setItem("auth_token", data.access_token);
    const next = new URLSearchParams(window.location.search).get("next");
    window.location.href = next || "/analyzer";
  }

  document.getElementById("password").addEventListener("keydown", (e) => {
    if (e.key === "Enter") loginUser();
  });
</script>
</body>
</html>
"""

APP_HTML = """
<!doctype html>
<html>
<head>
  <meta charset="utf-8" />
  <meta name="viewport" content="width=device-width,initial-scale=1" />
  <title>Nutrition Chat Analyzer</title>
  <style>
    * { margin: 0; padding: 0; box-sizing: border-box; }
    body {
      font-family: system-ui, -apple-system, Segoe UI, Roboto, Arial, sans-serif;
      background:
        linear-gradient(135deg, rgba(0,0,0,0.45) 0%, rgba(0,0,0,0.28) 50%, rgba(0,0,0,0.45) 100%),
        url('https://images.unsplash.com/photo-1512621776951-a57141f2eefd?w=1400&h=900&fit=crop');
      background-size: cover;
      background-position: center;
      background-attachment: fixed;
      min-height: 100vh;
      position: relative;
      overflow-x: hidden;
    }
    body::after {
      content: 'TRAIN HARD • EAT CLEAN • STAY CONSISTENT';
      position: fixed;
      bottom: 18px;
      left: 50%;
      transform: translateX(-50%);
      font-size: 13px;
      color: rgba(255,255,255,0.95);
      font-weight: 800;
      letter-spacing: 1.2px;
      text-shadow: 1px 1px 4px rgba(0,0,0,0.7);
      z-index: 0;
    }
    .wrap { max-width: 950px; margin: 0 auto; padding: 18px; position: relative; z-index: 10; }
    .card {
      background: rgba(255, 255, 255, 0.14);
      border-radius: 22px;
      padding: 26px;
      box-shadow: 0 24px 60px rgba(0,0,0,0.28);
      backdrop-filter: blur(16px);
      border: 1px solid rgba(255,255,255,0.3);
    }
    .topbar { display: flex; justify-content: space-between; align-items: center; margin-bottom: 10px; gap: 8px; }
    .title { font-size: 30px; font-weight: 800; color: #ffffff; text-shadow: 1px 1px 3px rgba(0,0,0,0.32); }
    .user { color: #e6f7ff; font-size: 12px; }
    .logout {
      padding: 9px 12px; border: 0; border-radius: 10px;
      background: linear-gradient(135deg,#ef4444,#dc2626); color:#fff; cursor: pointer; font-weight: 700;
    }
    .chat {
      height: 420px;
      overflow: auto;
      border: 2px solid rgba(255,255,255,0.24);
      border-radius: 16px;
      padding: 12px;
      background: rgba(255,255,255,0.1);
    }
    .msg { margin: 10px 0; display: flex; }
    .bubble {
      max-width: 80%;
      padding: 12px 16px;
      border-radius: 16px;
      line-height: 1.45;
      white-space: pre-wrap;
      word-wrap: break-word;
    }
    .me { justify-content: flex-end; }
    .me .bubble { background: linear-gradient(135deg, #3b82f6, #1d4ed8); color: white; }
    .bot .bubble { background: rgba(255,255,255,0.96); color: #222; }
    .bar { display: flex; gap: 10px; margin-top: 16px; }
    input[type=text] {
      flex: 1; padding: 12px 16px; border-radius: 12px; border: 2px solid rgba(255,255,255,0.65); font-size: 14px;
    }
    button.send {
      padding: 12px 18px; border: none; border-radius: 12px;
      background: linear-gradient(135deg, #3b82f6, #1d4ed8); color: #fff; font-weight: 700; cursor: pointer;
    }
    .pillbar { display: flex; flex-wrap: wrap; gap: 8px; margin-top: 14px; }
    .pill {
      background: rgba(255,255,255,0.2);
      border: 2px solid rgba(255,255,255,0.45);
      border-radius: 999px;
      padding: 8px 14px;
      cursor: pointer;
      color: #fff;
      font-size: 13px;
      font-weight: 700;
    }
    .small { font-size: 12px; color: #f3f4f6; margin-top: 12px; line-height: 1.4; }
  </style>
</head>
<body>
  <div class="wrap">
    <div class="card">
      <div class="topbar">
        <div>
          <div class="title">Nutrition Chat Analyzer</div>
          <div id="userLabel" class="user">Authenticated session</div>
        </div>
        <button class="logout" onclick="logoutUser()">Logout</button>
      </div>

      <div id="chat" class="chat"></div>

      <div class="pillbar">
        <div class="pill" onclick="sendQuick('start')">start</div>
        <div class="pill" onclick="sendQuick('analyze')">analyze</div>
        <div class="pill" onclick="sendQuick('mealplan')">mealplan</div>
        <div class="pill" onclick="sendQuick('workout')">workout</div>
        <div class="pill" onclick="sendQuick('flags')">flags</div>
        <div class="pill" onclick="sendQuick('show')">show</div>
        <div class="pill" onclick="sendQuick('reset')">reset</div>
        <div class="pill" onclick="sendQuick('help')">help</div>
        <div class="pill" onclick="downloadReport()">download report</div>
      </div>

      <div style="margin-top: 14px;">
        <div class="pillbar">
          <div class="pill" onclick="setDietPreference('vegan')">vegan</div>
          <div class="pill" onclick="setDietPreference('vegetarian')">vegetarian</div>
          <div class="pill" onclick="setDietPreference('non-veg')">non-veg</div>
          <div class="pill" onclick="setDietPreference('both')">both</div>
        </div>
      </div>

      <div class="bar">
        <input id="msg" type="text" placeholder="Type here..." autocomplete="off" />
        <button id="btn" class="send" onclick="send()">Send</button>
      </div>
      <div class="small">
        General guidance only. For teens, discuss weight changes and supplements with parent/guardian and clinician.
      </div>
    </div>
  </div>

<script>
  let token = localStorage.getItem("auth_token") || "";
  let sessionId = localStorage.getItem("session_id") || "";
  const chatEl = document.getElementById("chat");
  const msgEl = document.getElementById("msg");
  const btnEl = document.getElementById("btn");
  const userLabelEl = document.getElementById("userLabel");

  function addMsg(text, who) {
    const wrap = document.createElement("div");
    wrap.className = "msg " + who;
    const b = document.createElement("div");
    b.className = "bubble";
    b.textContent = text;
    wrap.appendChild(b);
    chatEl.appendChild(wrap);
    chatEl.scrollTop = chatEl.scrollHeight;
  }

  async function authFetch(url, options = {}) {
    const headers = options.headers || {};
    headers["Content-Type"] = headers["Content-Type"] || "application/json";
    headers["Authorization"] = "Bearer " + token;
    return fetch(url, {...options, headers});
  }

  function logoutUser() {
    localStorage.removeItem("auth_token");
    localStorage.removeItem("session_id");
    window.location.href = "/login";
  }

  async function sendQuick(t) {
    msgEl.value = t;
    await send();
  }

  async function send() {
    const text = msgEl.value.trim();
    if (!text || !token) return;
    addMsg(text, "me");
    msgEl.value = "";
    btnEl.disabled = true;
    const res = await authFetch("/api/message", {
      method: "POST",
      body: JSON.stringify({ session_id: sessionId || null, message: text })
    });
    const data = await res.json();
    if (!res.ok) {
      addMsg(data.detail || "Request failed", "bot");
      btnEl.disabled = false;
      return;
    }
    sessionId = data.session_id;
    localStorage.setItem("session_id", sessionId);
    addMsg(data.reply, "bot");
    btnEl.disabled = false;
  }

  async function downloadReport() {
    if (!sessionId || !token) return alert("Complete assessment first.");
    const name = prompt("Name for report:", "User");
    if (!name) return;
    const res = await authFetch(`/api/download-report?session_id=${encodeURIComponent(sessionId)}&name=${encodeURIComponent(name)}`, { method: "GET", headers: {"Authorization":"Bearer " + token} });
    if (!res.ok) return addMsg("Could not download report yet. Try 'analyze' first.", "bot");
    const blob = await res.blob();
    const url = window.URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = `nutrition-report-${name.replace(/\\s+/g, "_")}.docx`;
    document.body.appendChild(a);
    a.click();
    window.URL.revokeObjectURL(url);
    a.remove();
  }

  async function setDietPreference(pref) {
    let messages = [];
    if (pref === "vegan") messages = ["flag vegan on"];
    else if (pref === "vegetarian") messages = ["flag vegetarian on", "flag vegan off"];
    else if (pref === "non-veg") messages = ["flag vegan off", "flag vegetarian off"];
    else if (pref === "both") messages = ["flag vegan off", "flag vegetarian off"];
    if (messages.length === 0) return;
    for (const m of messages) {
      const res = await authFetch("/api/message", {
        method: "POST",
        body: JSON.stringify({ session_id: sessionId || null, message: m })
      });
      const data = await res.json();
      if (!res.ok) {
        addMsg(data.detail || "Failed to set preference", "bot");
        return;
      }
      sessionId = data.session_id;
      localStorage.setItem("session_id", sessionId);
    }
    addMsg("Diet preference updated. Use analyze or mealplan.", "bot");
  }

  if (msgEl) {
    msgEl.addEventListener("keydown", (e) => {
      if (e.key === "Enter") send();
    });
  }

  async function bootstrap() {
    if (!token) {
      window.location.href = "/login";
      return;
    }
    const res = await authFetch("/api/auth/me", { method: "GET", headers: {"Authorization":"Bearer " + token} });
    if (!res.ok) {
      localStorage.removeItem("auth_token");
      localStorage.removeItem("session_id");
      window.location.href = "/login";
      return;
    }
    const data = await res.json();
    userLabelEl.textContent = "Logged in as " + data.full_name + " (" + data.email + ")";
    addMsg("Session restored. Type 'start' to begin.", "bot");

    const params = new URLSearchParams(window.location.search);
    const mode = (params.get("mode") || "").toLowerCase();
    const allowed = new Set(["analyze", "mealplan", "workout"]);
    if (allowed.has(mode)) {
      await sendQuick(mode);
      params.delete("mode");
      const newQuery = params.toString();
      const newUrl = window.location.pathname + (newQuery ? "?" + newQuery : "");
      window.history.replaceState({}, "", newUrl);
    }
  }
  bootstrap();
</script>
</body>
</html>
"""


@app.get("/", response_class=HTMLResponse)
def index() -> str:
    return LANDING_HTML


@app.get("/login", response_class=HTMLResponse)
def login_page() -> str:
    return LOGIN_HTML


@app.get("/analyzer", response_class=HTMLResponse)
def analyzer_page() -> str:
    return APP_HTML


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
            "INSERT INTO users (full_name, email, password_hash, created_at) VALUES (?, ?, ?, ?)",
            (full_name, email, password_hash, datetime.utcnow().isoformat()),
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
        "SELECT id, full_name, email, created_at FROM users WHERE id = ?",
        (user["user_id"],),
    ).fetchone()
    conn.close()
    if not row:
        raise HTTPException(status_code=404, detail="User not found")
    return {"id": int(row[0]), "full_name": str(row[1]), "email": str(row[2]), "created_at": str(row[3])}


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
 
