"""
Automated Certificate Generation and Email Sending System
DV Analytics

Run with:  streamlit run app.py
"""

import os
import io
import zipfile
from datetime import datetime

import pandas as pd
import streamlit as st
from dotenv import load_dotenv

from certificate_generator import (
    load_template_as_image,
    generate_certificate,
    render_certificate_image,
    suggest_text_style,
    suggest_name_position,
)
from email_sender import EmailSender, SMTPConfig, GraphConfig, MSGraphSender, is_valid_email
from utils import (
    validate_excel_columns,
    normalize_records,
    build_report_dataframe,
    get_secret,
    save_env_settings,
    log_event,
    now_str,
    LOG_PATH,
)
from workshop_templates import (
    WORKSHOP_KEYS,
    WORKSHOP_PRESETS,
    detect_workshop_key,
    get_workshop_preset,
    render_workshop_email,
)

load_dotenv()

OUTPUT_DIR = "output"
CERT_DIR = os.path.join(OUTPUT_DIR, "certificates")
REPORT_PATH = os.path.join(OUTPUT_DIR, "Email_Sending_Report.xlsx")
ERROR_REPORT_PATH = os.path.join(OUTPUT_DIR, "Error_Report.xlsx")

os.makedirs(CERT_DIR, exist_ok=True)

# ---------------------------------------------------------------------------
# Page config & modern theme
# ---------------------------------------------------------------------------
st.set_page_config(
    page_title="DV Analytics — Certificate & Email Suite",
    page_icon="🎓",
    layout="wide",
)


# ---------------------------------------------------------------------------
# Login gate — Interactive Lamp Login Animation
# ---------------------------------------------------------------------------
def login():
    # Build 20 randomized fireflies with organic drift coordinates
    import random
    firefly_spans = []
    for i in range(20):
        size = random.randint(3, 7)
        dur = random.randint(28, 55)
        del_sec = round(random.uniform(0, 4), 1)
        x1, y1 = random.randint(5, 45), random.randint(15, 80)
        x2, y2 = random.randint(10, 50), random.randint(10, 85)
        x3, y3 = random.randint(5, 55), random.randint(20, 75)
        firefly_spans.append(
            f'<span class="lamp-firefly" style="width:{size}px; height:{size}px; '
            f'--dur:{dur}s; --del:{del_sec}s; --x1:{x1}%; --y1:{y1}%; --x2:{x2}%; --y2:{y2}%; --x3:{x3}%; --y3:{y3}%;"></span>'
        )
    fireflies_html = "\n".join(firefly_spans)

    st.markdown(
        f"""
        <style>
        [data-testid="stHeader"] {{ display: none !important; }}
        [data-testid="stToolbar"] {{ display: none !important; }}
        #MainMenu {{ visibility: hidden !important; }}
        footer {{ visibility: hidden !important; }}

        :root {{
            --lamp-gold: #ffcb42;
            --lamp-glow: rgba(255, 203, 66, 0.45);
        }}

        .stApp {{
            background:
                radial-gradient(circle at 24% 45%, rgba(255, 199, 39, 0.10), transparent 40%),
                radial-gradient(circle at 80% 50%, rgba(20, 24, 38, 0.5), transparent 50%),
                #0c0d12 !important;
            min-height: 100vh;
            color: #ffffff;
            overflow-x: hidden;
        }}

        .block-container {{
            max-width: 1040px !important;
            padding-top: 2.5rem !important;
            padding-bottom: 2rem !important;
        }}

        /* ---------------- Lamp & Fireflies Scene ---------------- */
        .lamp-scene-wrap {{
            position: relative;
            width: 100%;
            height: 530px;
            display: flex;
            flex-direction: column;
            align-items: center;
            justify-content: flex-end;
            user-select: none;
            overflow: visible;
        }}

        /* Pure CSS Lamp interactive toggle switch */
        #lamp-switch {{
            display: none;
        }}

        /* Hanging Pull-Cord Switch */
        .lamp-pull-cord {{
            position: absolute;
            top: 136px;
            left: calc(50% + 55px);
            z-index: 12;
            cursor: pointer;
            display: flex;
            flex-direction: column;
            align-items: center;
            transform-origin: top center;
            transition: transform 0.15s ease;
        }}
        .lamp-pull-cord:hover .cord-bead {{
            box-shadow: 0 0 10px #ffc727;
            transform: scale(1.15);
        }}
        .lamp-pull-cord:active {{
            transform: translateY(18px);
        }}
        .cord-string {{
            width: 2px;
            height: 65px;
            background: linear-gradient(to bottom, #777c8e, #d1d5db, #656977);
            box-shadow: 1px 0 2px rgba(0,0,0,0.5);
        }}
        .cord-bead {{
            width: 11px;
            height: 17px;
            border-radius: 5px;
            background: linear-gradient(135deg, #ffe082 0%, #ffb300 50%, #8d5b00 100%);
            border: 1px solid rgba(255, 255, 255, 0.4);
            box-shadow: 0 2px 6px rgba(0,0,0,0.6);
            transition: transform 0.2s ease, box-shadow 0.2s ease;
        }}
        .cord-hint {{
            position: absolute;
            bottom: -24px;
            left: 50%;
            transform: translateX(-50%);
            font-size: 10px;
            font-weight: 600;
            color: #ffcb42;
            white-space: nowrap;
            background: rgba(14, 15, 19, 0.9);
            padding: 2px 7px;
            border-radius: 4px;
            border: 1px solid rgba(255, 203, 66, 0.3);
            pointer-events: none;
            opacity: 0;
            transition: opacity 0.2s ease;
        }}
        .lamp-pull-cord:hover .cord-hint {{
            opacity: 1;
        }}

        /* Conical light beam */
        .cone-beam {{
            position: absolute;
            top: 132px;
            left: 50%;
            transform: translateX(-50%);
            width: 410px;
            height: 360px;
            clip-path: polygon(42% 0%, 58% 0%, 98% 100%, 2% 100%);
            background: linear-gradient(
                to bottom,
                rgba(255, 222, 115, 0.65) 0%,
                rgba(255, 199, 45, 0.35) 30%,
                rgba(255, 185, 30, 0.16) 65%,
                transparent 100%
            );
            filter: blur(12px);
            pointer-events: none;
            transition: opacity 0.45s ease;
            z-index: 2;
        }}
        .cone-beam-core {{
            position: absolute;
            top: 134px;
            left: 50%;
            transform: translateX(-50%);
            width: 300px;
            height: 340px;
            clip-path: polygon(44% 0%, 56% 0%, 88% 100%, 12% 100%);
            background: linear-gradient(
                to bottom,
                rgba(255, 250, 210, 0.75) 0%,
                rgba(255, 218, 90, 0.35) 40%,
                transparent 100%
            );
            filter: blur(6px);
            pointer-events: none;
            transition: opacity 0.45s ease;
            z-index: 3;
        }}

        /* Table floor light pool */
        .floor-light {{
            position: absolute;
            bottom: 30px;
            width: 360px;
            height: 70px;
            border-radius: 50%;
            background: radial-gradient(ellipse at center, rgba(255, 215, 75, 0.5) 0%, rgba(255, 195, 40, 0.18) 50%, transparent 80%);
            filter: blur(10px);
            pointer-events: none;
            transition: opacity 0.45s ease;
            z-index: 1;
        }}

        /* Lamp head */
        .head-finial {{
            position: absolute;
            top: 72px;
            width: 14px;
            height: 10px;
            background: linear-gradient(to right, #1b1c20, #3c3e47, #1b1c20);
            border-radius: 5px 5px 0 0;
            z-index: 6;
        }}
        .head-shade {{
            position: absolute;
            top: 80px;
            width: 165px;
            height: 54px;
            background: linear-gradient(175deg, #2b2d35 0%, #15161a 75%, #0e0f13 100%);
            border-radius: 90px 90px 6px 6px;
            box-shadow: inset 0 2px 3px rgba(255,255,255,0.22), inset 0 -2px 4px rgba(0,0,0,0.8), 0 8px 24px rgba(0,0,0,0.7);
            border: 1px solid rgba(255,255,255,0.08);
            overflow: hidden;
            z-index: 6;
        }}
        .head-shade::before {{
            content: "";
            position: absolute;
            top: 6px;
            left: 18px;
            width: 125px;
            height: 18px;
            border-radius: 50%;
            background: linear-gradient(to bottom, rgba(255, 255, 255, 0.12), transparent);
            filter: blur(1px);
        }}
        .head-rim {{
            position: absolute;
            bottom: 0; left: 0; right: 0;
            height: 8px;
            background: linear-gradient(to right, #453512 0%, #ffeaa7 50%, #453512 100%);
            box-shadow: 0 0 15px 4px rgba(255, 210, 60, 0.85);
            border-radius: 0 0 6px 6px;
            transition: all 0.4s ease;
        }}
        .head-bulb {{
            position: absolute;
            top: 124px;
            width: 44px;
            height: 20px;
            border-radius: 50%;
            background: #ffffff;
            box-shadow: 0 0 20px 8px #ffea79, 0 0 45px 18px rgba(255, 195, 30, 0.75);
            transition: all 0.4s ease;
            z-index: 5;
        }}

        /* Stand & Base */
        .lamp-stem {{
            position: absolute;
            top: 132px;
            width: 7px;
            height: 350px;
            background: linear-gradient(to right, #111215, #3a3c46, #16171c);
            box-shadow: inset 1px 0 0 rgba(255,255,255,0.12), 2px 0 8px rgba(0,0,0,0.6);
            border-radius: 3px;
            z-index: 4;
        }}
        .lamp-foot {{
            position: absolute;
            bottom: 42px;
            width: 135px;
            height: 15px;
            background: linear-gradient(180deg, #373943 0%, #15161a 60%, #0d0e12 100%);
            border-radius: 70px / 12px;
            border: 1px solid rgba(255,255,255,0.14);
            box-shadow: 0 10px 25px rgba(0,0,0,0.8), inset 0 2px 3px rgba(255,255,255,0.25);
            z-index: 4;
        }}

        /* Pure CSS Lamp OFF state via checkbox toggle */
        #lamp-switch:not(:checked) ~ .cone-beam,
        #lamp-switch:not(:checked) ~ .cone-beam-core,
        #lamp-switch:not(:checked) ~ .floor-light {{
            opacity: 0 !important;
        }}
        #lamp-switch:not(:checked) ~ .head-bulb {{
            background: #25272e !important;
            box-shadow: none !important;
        }}
        #lamp-switch:not(:checked) ~ .head-shade .head-rim {{
            background: #1c1d22 !important;
            box-shadow: none !important;
        }}
        #lamp-switch:not(:checked) ~ .fireflies-layer .lamp-firefly {{
            opacity: 0.12 !important;
            box-shadow: 0 0 3px rgba(255, 215, 64, 0.3) !important;
        }}

        /* Fireflies Layer */
        .fireflies-layer {{
            position: absolute;
            inset: 0;
            pointer-events: none;
            overflow: hidden;
            z-index: 3;
        }}
        .lamp-firefly {{
            position: absolute;
            border-radius: 50%;
            background: #ffe57f;
            box-shadow: 0 0 6px 2px rgba(255, 215, 64, 0.9), 0 0 14px 4px rgba(255, 180, 0, 0.4);
            animation: fireflyFloat var(--dur, 35s) ease-in-out infinite var(--del, 0s);
        }}
        @keyframes fireflyFloat {{
            0% {{ transform: translate(var(--x1), var(--y1)) scale(0.6); opacity: 0.2; }}
            33% {{ transform: translate(var(--x2), var(--y2)) scale(1.1); opacity: 0.9; }}
            66% {{ transform: translate(var(--x3), var(--y3)) scale(0.8); opacity: 0.95; }}
            100% {{ transform: translate(var(--x1), var(--y1)) scale(0.6); opacity: 0.2; }}
        }}

        /* ---------------- Right Login Card ---------------- */
        .login-card-container {{
            background: rgba(24, 25, 30, 0.92);
            border: 1px solid rgba(255, 255, 255, 0.08);
            border-radius: 28px;
            padding: 38px 34px 28px;
            box-shadow: 0 30px 80px rgba(0, 0, 0, 0.65), inset 0 1px 0 rgba(255, 255, 255, 0.08);
            backdrop-filter: blur(24px);
            margin-top: 10px;
        }}

        .login-card-header {{
            text-align: center;
            margin-bottom: 24px;
        }}
        .login-card-header h2 {{
            font-size: 29px;
            font-weight: 800;
            letter-spacing: -0.6px;
            color: #ffffff;
            margin: 0 0 6px;
        }}
        .login-card-header p {{
            color: #848794;
            font-size: 13.5px;
            font-weight: 500;
            margin: 0;
        }}

        /* Streamlit Input field overrides */
        .stTextInput {{
            margin-bottom: 12px !important;
        }}
        .stTextInput > label {{
            color: #ffcb42 !important;
            font-weight: 600 !important;
            font-size: 13px !important;
            letter-spacing: .2px;
            margin-bottom: 5px !important;
        }}
        .stTextInput > div > div {{
            background: #14151a !important;
            border: 1px solid rgba(255, 255, 255, 0.1) !important;
            border-radius: 14px !important;
            min-height: 52px !important;
            transition: all 0.2s ease !important;
        }}
        .stTextInput > div > div:focus-within {{
            border-color: rgba(255, 199, 39, 0.7) !important;
            background: #171920 !important;
            box-shadow: 0 0 0 3.5px rgba(255, 199, 39, 0.14) !important;
        }}
        .stTextInput input {{
            color: #ffffff !important;
            font-size: 14.5px !important;
            padding: 0 16px !important;
        }}
        .stTextInput input::placeholder {{
            color: #555866 !important;
            font-weight: 500 !important;
        }}

        .login-actions {{
            display: flex;
            justify-content: space-between;
            align-items: center;
            color: rgba(238, 243, 255, 0.70);
            font-size: 12.5px;
            margin: 6px 2px 18px;
        }}
        .login-actions .remember {{
            display: flex;
            gap: 6px;
            align-items: center;
        }}
        .login-actions .remember .tick {{
            color: #ffc727;
            font-weight: 800;
        }}
        .login-actions .secure-access {{
            display: flex;
            align-items: center;
            gap: 6px;
            color: #ffcb42;
            font-weight: 600;
        }}

        /* Golden Sign-in Button */
        .stButton > button {{
            width: 100% !important;
            min-height: 52px !important;
            border: 0 !important;
            border-radius: 14px !important;
            color: #121316 !important;
            font-size: 15.5px !important;
            font-weight: 750 !important;
            letter-spacing: 0.2px !important;
            background: #ffc727 !important;
            box-shadow: 0 8px 24px rgba(255, 199, 39, 0.32) !important;
            transition: all 0.2s cubic-bezier(0.4, 0, 0.2, 1) !important;
            margin-top: 6px !important;
        }}
        .stButton > button:hover {{
            background: #ffcf43 !important;
            transform: translateY(-2px) !important;
            box-shadow: 0 12px 28px rgba(255, 199, 39, 0.42) !important;
        }}
        .stButton > button:active {{
            transform: translateY(0px) scale(0.99) !important;
        }}

        /* Divider */
        .card-divider {{
            display: flex;
            align-items: center;
            text-align: center;
            margin: 22px 0 18px;
            color: #555866;
            font-size: 11px;
            font-weight: 700;
            letter-spacing: 0.8px;
        }}
        .card-divider::before,
        .card-divider::after {{
            content: '';
            flex: 1;
            border-bottom: 1px solid rgba(255, 255, 255, 0.08);
        }}
        .card-divider span {{
            padding: 0 12px;
        }}

        /* Social Pill Buttons */
        .social-grid {{
            display: grid;
            grid-template-columns: 1fr 1fr;
            gap: 12px;
            margin-bottom: 16px;
        }}
        .social-pill {{
            display: flex;
            align-items: center;
            justify-content: center;
            gap: 8px;
            height: 46px;
            background: #14151a;
            border: 1px solid rgba(255, 255, 255, 0.1);
            border-radius: 12px;
            color: #d1d5db;
            font-size: 13px;
            font-weight: 600;
            cursor: pointer;
            text-decoration: none;
            transition: all 0.2s ease;
        }}
        .social-pill:hover {{
            background: #1c1e26;
            border-color: rgba(255, 255, 255, 0.2);
            color: #ffffff;
            transform: translateY(-1.5px);
        }}

        .lamp-card-footer {{
            text-align: center;
            font-size: 11.5px;
            color: #555866;
            margin-top: 14px;
        }}
        .lamp-card-footer span.author {{
            color: #ffc727;
            font-weight: 600;
        }}

        @media (max-width: 820px) {{
            .lamp-scene-wrap {{
                height: 380px;
            }}
            .cone-beam {{ width: 300px; height: 260px; }}
            .cone-beam-core {{ width: 220px; height: 240px; }}
            .head-shade {{ width: 135px; height: 44px; }}
            .lamp-stem {{ height: 250px; }}
            .lamp-pull-cord {{ left: calc(50% + 45px); top: 120px; }}
        }}
        </style>
        """,
        unsafe_allow_html=True,
    )

    col_lamp, col_login = st.columns([1.1, 1], gap="large")

    with col_lamp:
        st.markdown(
            f"""
            <div class="lamp-scene-wrap">
                <input type="checkbox" id="lamp-switch" checked />
                <label for="lamp-switch" class="lamp-pull-cord" title="Click to toggle light">
                    <div class="cord-string"></div>
                    <div class="cord-bead"></div>
                    <div class="cord-hint">Pull switch</div>
                </label>
                <div class="cone-beam"></div>
                <div class="cone-beam-core"></div>
                <div class="floor-light"></div>
                <div class="head-finial"></div>
                <div class="head-shade">
                    <div class="head-rim"></div>
                </div>
                <div class="head-bulb"></div>
                <div class="lamp-stem"></div>
                <div class="lamp-foot"></div>
                <div class="fireflies-layer">
                    {fireflies_html}
                </div>
            </div>
            """,
            unsafe_allow_html=True,
        )

    with col_login:
        st.markdown(
            """
            <div class="login-card-container">
                <div class="login-card-header">
                    <h2>Welcome Back</h2>
                    <p>Enter your details to access your account</p>
                </div>
            """,
            unsafe_allow_html=True,
        )

        username = st.text_input("Username", value="", placeholder="Enter your email address", key="login_username")
        password = st.text_input("Password", type="password", placeholder="Enter your password", key="login_password")

        st.markdown(
            """
            <div class="login-actions">
                <span class="remember"><span class="tick">✓</span> Keep me signed in</span>
                <span class="secure-access">🔐 Secure access</span>
            </div>
            """,
            unsafe_allow_html=True,
        )

        if st.button("🚀  Login", key="login_button", use_container_width=True):
            valid_username = get_secret("APP_USERNAME", "")
            valid_password = get_secret("APP_PASSWORD", "")

            if not valid_username or not valid_password:
                st.error("⚠️ Login is not configured. Set APP_USERNAME and APP_PASSWORD in .env or Streamlit secrets.")
            elif username == valid_username and password == valid_password:
                st.session_state["logged_in"] = True
                st.rerun()
            else:
                st.error("❌ Invalid username or password")

        st.markdown(
            """
                <div class="card-divider">
                    <span>OR CONTINUE WITH</span>
                </div>
                <div class="social-grid">
                    <div class="social-pill" onclick="alert('Google sign-in is enabled in enterprise mode')">
                        <svg width="17" height="17" viewBox="0 0 24 24">
                            <path fill="#4285F4" d="M22.56 12.25c0-.78-.07-1.53-.2-2.25H12v4.26h5.92c-.26 1.37-1.04 2.53-2.21 3.31v2.77h3.57c2.08-1.92 3.28-4.74 3.28-8.09z"/>
                            <path fill="#34A853" d="M12 23c2.97 0 5.46-.98 7.28-2.66l-3.57-2.77c-.98.66-2.23 1.06-3.71 1.06-2.86 0-5.29-1.93-6.16-4.53H2.18v2.84C3.99 20.53 7.7 23 12 23z"/>
                            <path fill="#FBBC05" d="M5.84 14.09c-.22-.66-.35-1.36-.35-2.09s.13-1.43.35-2.09V7.06H2.18C1.43 8.55 1 10.22 1 12s.43 3.45 1.18 4.94l2.85-2.22.81-.63z"/>
                            <path fill="#EA4335" d="M12 5.38c1.62 0 3.06.56 4.21 1.64l3.15-3.15C17.45 2.09 14.97 1 12 1 7.7 1 3.99 3.47 2.18 7.06l3.66 2.84c.87-2.6 3.3-4.52 6.16-4.52z"/>
                        </svg>
                        <span>Google</span>
                    </div>
                    <div class="social-pill" onclick="alert('GitHub sign-in is enabled in enterprise mode')">
                        <svg width="17" height="17" viewBox="0 0 24 24" fill="currentColor">
                            <path fill-rule="evenodd" clip-rule="evenodd" d="M12 2C6.477 2 2 6.484 2 12.017c0 4.425 2.865 8.18 6.839 9.504.5.092.682-.217.682-.483 0-.237-.008-.868-.013-1.703-2.782.605-3.369-1.343-3.369-1.343-.454-1.158-1.11-1.466-1.11-1.466-.908-.62.069-.608.069-.608 1.003.07 1.53 1.032 1.53 1.032.892 1.53 2.341 1.088 2.91.832.092-.647.35-1.088.636-1.338-2.22-.253-4.555-1.113-4.555-4.951 0-1.093.39-1.988 1.029-2.688-.103-.253-.446-1.272.098-2.65 0 0 .84-.27 2.75 1.026A9.564 9.564 0 0112 6.844c.85.004 1.705.115 2.504.337 1.909-1.296 2.747-1.027 2.747-1.027.546 1.379.202 2.398.1 2.651.64.7 1.028 1.595 1.028 2.688 0 3.848-2.339 4.695-4.566 4.943.359.309.678.92.678 1.855 0 1.338-.012 2.419-.012 2.747 0 .268.18.58.688.482A10.019 10.019 0 0022 12.017C22 6.484 17.522 2 12 2z"/>
                        </svg>
                        <span>GitHub</span>
                    </div>
                </div>
                <div class="lamp-card-footer">
                    <span>DV Analytics · Inspired by <span class="author">@Devbymansi</span></span>
                </div>
            </div>
            """,
            unsafe_allow_html=True,
        )

    return st.session_state.get("logged_in", False)


if not st.session_state.get("logged_in", False):
    login()
    st.stop()



NAVY = "#0B1B4D"
NAVY_DEEP = "#03143f"
RED = "#EF233C"
ACCENT = "#3b8cff"
ACCENT_2 = "#a832ff"
GOLD = "#D4AF37"
BG = "#03143f"
CARD = "rgba(255,255,255,.06)"
BORDER = "rgba(255,255,255,.14)"
MUTED = "rgba(232,238,255,.68)"
TEXT = "#EAF0FF"

st.markdown(
    f"""
    <link rel="preconnect" href="https://fonts.googleapis.com">
    <link href="https://fonts.googleapis.com/css2?family=Poppins:wght@500;600;700;800&family=Inter:wght@400;500;600&display=swap" rel="stylesheet">
    <style>
        html, body, [class*="css"] {{ font-family: 'Inter', sans-serif; }}
        .stApp {{
            background:
                radial-gradient(circle at 8% 82%, rgba(0, 183, 255, .20), transparent 27%),
                radial-gradient(circle at 92% 78%, rgba(210, 40, 255, .19), transparent 30%),
                radial-gradient(circle at 50% 0%, rgba(65, 93, 255, .14), transparent 38%),
                linear-gradient(135deg, #03143f 0%, #071b4f 45%, #13052f 100%);
            min-height: 100vh;
        }}
        #MainMenu, footer, header[data-testid="stHeader"] {{ visibility: hidden; }}

        /* ---------- Global text colors for dark theme ---------- */
        .stApp, .stApp p, .stApp span, .stApp label, .stApp li,
        .stApp .stMarkdown, .stApp .stCaption, [data-testid="stCaptionContainer"] {{
            color: {TEXT};
        }}
        .stApp h1, .stApp h2, .stApp h3, .stApp h4 {{ color: #ffffff; }}

        /* ---------- Hero ---------- */
        .dv-hero {{
            position: relative; overflow: hidden;
            background: radial-gradient(130% 180% at 0% 0%, {ACCENT_2}3d 0%, transparent 45%),
                        radial-gradient(120% 160% at 100% 100%, {RED}26 0%, transparent 40%),
                        linear-gradient(145deg, rgba(255,255,255,.10), rgba(255,255,255,.03));
            padding: 32px 36px; border-radius: 22px; margin-bottom: 28px;
            display: flex; align-items: center; justify-content: space-between; gap: 18px;
            box-shadow: 0 20px 45px -18px rgba(0,0,0,.55), inset 0 1px 0 rgba(255,255,255,.08);
            border: 1px solid rgba(255,255,255,.14);
            backdrop-filter: blur(18px);
        }}
        .dv-hero-left {{ display: flex; align-items: center; gap: 18px; }}
        .dv-hero .mark {{
            width: 54px; height: 54px; border-radius: 15px; flex-shrink: 0;
            background: linear-gradient(135deg, {RED}, #ff7a7a);
            display: flex; align-items: center; justify-content: center;
            color: white; font-weight: 800; font-size: 20px; letter-spacing: -1px;
            font-family: 'Poppins', sans-serif;
            box-shadow: 0 8px 20px -4px {RED}aa, inset 0 1px 0 rgba(255,255,255,.25);
        }}
        .dv-hero h1 {{
            color: white; font-size: 24px; margin: 0; font-family: 'Poppins', sans-serif; font-weight: 700;
            letter-spacing: -.3px;
        }}
        .dv-hero p {{ color: #B7C2F5; font-size: 13px; margin: 4px 0 0; }}
        .dv-hero-pill {{
            display: flex; align-items: center; gap: 8px; color: #EAF0FF; font-size: 12.5px;
            font-weight: 600; padding: 8px 14px; border-radius: 999px;
            background: rgba(255,255,255,.08); border: 1px solid rgba(255,255,255,.14);
            backdrop-filter: blur(8px); white-space: nowrap;
        }}
        .dv-hero-pill .dot {{
            width: 7px; height: 7px; border-radius: 50%; background: #34d399;
            box-shadow: 0 0 0 3px rgba(52,211,153,.25);
        }}

        /* ---------- Glass cards ---------- */
        .dv-card {{
            background: linear-gradient(145deg, rgba(255,255,255,.09), rgba(255,255,255,.035));
            border: 1px solid {BORDER}; border-radius: 20px;
            padding: 24px 26px; margin-bottom: 20px;
            box-shadow: 0 18px 45px -22px rgba(0,0,0,.55), inset 0 1px 0 rgba(255,255,255,.06);
            backdrop-filter: blur(18px);
            transition: box-shadow .2s ease, border-color .2s ease;
        }}
        .dv-card:hover {{ box-shadow: 0 22px 55px -22px rgba(0,0,0,.65); border-color: rgba(255,255,255,.22); }}
        .dv-section-title {{
            font-family: 'Poppins', sans-serif; font-weight: 700; font-size: 17.5px;
            color: #ffffff; margin-bottom: 2px; display: flex; align-items: center; gap: 8px;
        }}
        .dv-section-title:before {{
            content: ""; display: inline-block; width: 6px; height: 18px; border-radius: 4px;
            background: linear-gradient(180deg, {ACCENT}, {RED});
        }}
        .dv-section-sub {{ color: {MUTED}; font-size: 13px; margin: 4px 0 16px 14px; }}

        /* ---------- Tabs as pill nav ---------- */
        div[data-testid="stTabs"] div[data-baseweb="tab-list"] {{
            gap: 6px; background: rgba(255,255,255,.05); padding: 6px; border-radius: 14px;
            border: 1px solid {BORDER};
        }}
        div[data-testid="stTabs"] button[data-baseweb="tab"] {{
            font-family: 'Poppins', sans-serif; font-weight: 600; font-size: 13.5px;
            color: {MUTED}; padding: 10px 18px; border-radius: 10px; transition: all .15s ease;
        }}
        div[data-testid="stTabs"] button[data-baseweb="tab"] p {{ color: inherit; }}
        div[data-testid="stTabs"] button[aria-selected="true"] {{
            color: white !important;
            background: linear-gradient(135deg, #096dff 0%, #7140ff 55%, #a82cff 100%);
            box-shadow: 0 6px 18px -6px rgba(120,80,255,.55);
        }}
        div[data-testid="stTabs"] button[aria-selected="true"] p {{ color: white !important; }}
        div[data-testid="stTabs"] div[data-baseweb="tab-highlight"] {{ display: none; }}
        div[data-testid="stTabs"] div[data-baseweb="tab-border"] {{ display: none; }}

        /* ---------- Metrics ---------- */
        div[data-testid="stMetric"] {{
            background: linear-gradient(145deg, rgba(255,255,255,.09), rgba(255,255,255,.03));
            border: 1px solid {BORDER}; border-radius: 16px;
            padding: 16px 18px; box-shadow: 0 6px 18px -12px rgba(0,0,0,.4);
            border-top: 3px solid {ACCENT};
            backdrop-filter: blur(14px);
        }}
        div[data-testid="stMetricLabel"] {{ color: {MUTED} !important; font-weight: 600; font-size: 12.5px; text-transform: uppercase; letter-spacing: .3px; }}
        div[data-testid="stMetricValue"] {{ color: #ffffff !important; font-family: 'Poppins', sans-serif; font-weight: 700; }}

        /* ---------- Advanced buttons ---------- */
        .stButton>button {{
            position: relative; overflow: hidden;
            background: linear-gradient(135deg, #096dff 0%, #7140ff 55%, #a82cff 100%);
            background-size: 200% auto;
            color: white; border-radius: 12px; font-weight: 700; border: none;
            padding: 0.68em 1.5em; font-family: 'Poppins', sans-serif; font-size: 14.5px;
            box-shadow: 0 10px 26px -8px rgba(62,78,255,.45), inset 0 1px 0 rgba(255,255,255,.18);
            transition: all .22s ease; letter-spacing: .1px;
        }}
        .stButton>button:hover {{
            transform: translateY(-2px); background-position: right center;
            box-shadow: 0 16px 34px -10px rgba(120,80,255,.55), inset 0 1px 0 rgba(255,255,255,.25); color: white;
        }}
        .stButton>button:active {{ transform: translateY(0px) scale(.99); }}
        .stButton>button:disabled {{
            background: rgba(255,255,255,.08); color: rgba(234,240,255,.35); box-shadow: none; transform: none;
        }}
        .stDownloadButton>button {{
            background: rgba(255,255,255,.06); color: #EAF0FF; border: 1.5px solid rgba(255,255,255,.20); border-radius: 12px;
            font-weight: 700; font-family: 'Poppins', sans-serif; font-size: 13.5px;
            transition: all .18s ease; padding: 0.6em 1.2em; backdrop-filter: blur(10px);
        }}
        .stDownloadButton>button:hover {{
            border-color: {ACCENT}; color: {ACCENT}; transform: translateY(-1px);
            box-shadow: 0 8px 20px -10px {ACCENT}aa;
        }}

        /* Primary CTA buttons (generate / send) get an extra glow */
        div[data-testid="stTabs"] .stButton>button[kind="secondary"],
        button[kind="primary"] {{
            background: linear-gradient(135deg, {RED} 0%, {ACCENT_2} 100%) !important;
        }}

        .dv-badge {{
            display: inline-block; padding: 4px 13px; border-radius: 999px;
            font-size: 12px; font-weight: 700; font-family: 'Poppins', sans-serif;
            letter-spacing: .2px;
        }}
        .dv-badge-ok {{ background: rgba(52,211,153,.16); color: #34d399; border: 1px solid rgba(52,211,153,.3); }}
        .dv-badge-warn {{ background: rgba(239,35,60,.16); color: #ff8398; border: 1px solid rgba(239,35,60,.3); }}

        div[data-testid="stProgress"] > div > div {{
            background: linear-gradient(90deg, {ACCENT}, {RED}); border-radius: 999px;
        }}
        div[data-testid="stProgress"] {{ background: rgba(255,255,255,.08); border-radius: 999px; }}

        /* ---------- File uploader ---------- */
        [data-testid="stFileUploaderDropzone"] {{
            background: linear-gradient(180deg, rgba(255,255,255,.05), rgba(255,255,255,.02)) !important;
            border: 1.5px dashed rgba(255,255,255,.25) !important; border-radius: 14px !important;
        }}
        [data-testid="stFileUploaderDropzone"] * {{ color: {TEXT} !important; }}
        [data-testid="stFileUploaderDropzone"] small {{ color: {MUTED} !important; }}
        [data-testid="stFileUploaderDropzone"] button {{
            background: rgba(255,255,255,.08) !important; color: #EAF0FF !important;
            border: 1px solid rgba(255,255,255,.2) !important;
        }}

        /* ---------- Inputs, sliders, checkboxes, color picker ---------- */
        .stTextInput > div > div, .stTextArea > div > div {{
            background: rgba(255,255,255,.05) !important; border: 1px solid rgba(255,255,255,.16) !important;
            border-radius: 12px !important;
        }}
        .stTextInput > div > div:focus-within, .stTextArea > div > div:focus-within {{
            border-color: {ACCENT} !important; box-shadow: 0 0 0 3px rgba(59,140,255,.16) !important;
        }}
        .stTextInput input, .stTextArea textarea {{ color: #ffffff !important; }}
        .stTextInput input::placeholder, .stTextArea textarea::placeholder {{ color: rgba(255,255,255,.35) !important; }}
        .stSlider [data-baseweb="slider"] > div > div {{ background: rgba(255,255,255,.12) !important; }}
        .stSlider [role="slider"] {{ background: {ACCENT} !important; box-shadow: 0 0 0 6px rgba(59,140,255,.16) !important; }}
        .stCheckbox label span, .stCheckbox p {{ color: {TEXT} !important; }}
        [data-testid="stColorPickerBlock"] {{ border: 1px solid {BORDER}; border-radius: 10px; overflow: hidden; }}

        /* ---------- Expander ---------- */
        details[data-testid="stExpander"] {{
            background: linear-gradient(145deg, rgba(255,255,255,.06), rgba(255,255,255,.02));
            border: 1px solid {BORDER}; border-radius: 14px; backdrop-filter: blur(10px);
        }}
        details[data-testid="stExpander"] summary {{ color: {TEXT} !important; font-weight: 600; }}

        /* ---------- Dataframe ---------- */
        [data-testid="stDataFrame"] {{
            border: 1px solid {BORDER}; border-radius: 14px; overflow: hidden;
        }}

        /* ---------- Alerts (info / warning / success / error) ---------- */
        div[data-testid="stAlert"] {{
            background: rgba(255,255,255,.06) !important; border: 1px solid {BORDER} !important;
            border-radius: 12px !important; backdrop-filter: blur(10px);
        }}
        div[data-testid="stAlert"] p {{ color: {TEXT} !important; }}

        /* ---------- Sidebar ---------- */
        section[data-testid="stSidebar"] {{
            background: linear-gradient(180deg, {NAVY_DEEP}, {NAVY}) !important;
            border-right: 1px solid rgba(255,255,255,.08);
        }}
        section[data-testid="stSidebar"] * {{ color: #EAF0FF !important; }}
        section[data-testid="stSidebar"] hr {{ border-color: rgba(255,255,255,.12) !important; }}

        /* ---------- Workshop Preset Banner ---------- */
        .dv-preset-banner {{
            background: linear-gradient(135deg, rgba(52,211,153,.13), rgba(59,140,255,.12));
            border: 1px solid rgba(52,211,153,.32);
            border-radius: 14px;
            padding: 14px 18px;
            margin: 10px 0 16px;
            font-size: 13.5px;
            line-height: 1.55;
            color: #EAF0FF;
        }}
        .dv-preset-banner strong {{ color: #ffffff; }}
        .dv-pill-row {{
            display: flex; flex-wrap: wrap; gap: 8px; margin: 10px 0 6px;
        }}
        .dv-ws-pill {{
            display: inline-block; padding: 4px 11px; border-radius: 999px;
            font-size: 11.5px; font-weight: 600;
            background: rgba(255,255,255,.07); border: 1px solid rgba(255,255,255,.16);
            color: #C9D6FF;
        }}
        .dv-ws-pill.active {{
            background: rgba(59,140,255,.26); border-color: rgba(59,140,255,.65);
            color: #ffffff;
        }}
    </style>

    <div class="dv-hero">
        <div class="dv-hero-left">
            <div class="mark">DV</div>
            <div>
                <h1>Certificate &amp; Email Suite</h1>
                <p>Automated certificate generation and personalized email delivery</p>
            </div>
        </div>
        <div class="dv-hero-pill"><span class="dot"></span> DV Analytics Workspace</div>
    </div>
    """,
    unsafe_allow_html=True,
)


def card_start(title: str, subtitle: str = ""):
    sub_html = f'<div class="dv-section-sub">{subtitle}</div>' if subtitle else ""
    st.markdown(
        f'<div class="dv-card"><div class="dv-section-title">{title}</div>{sub_html}',
        unsafe_allow_html=True,
    )


def card_end():
    st.markdown("</div>", unsafe_allow_html=True)


# ---------------------------------------------------------------------------
# Session state & Email Provider Configuration
# ---------------------------------------------------------------------------
env_email = get_secret("SMTP_EMAIL", "md.sajid@dvdataanalytics.com")
env_host = get_secret("SMTP_HOST", "smtp.office365.com")
env_sender_name = get_secret("SMTP_SENDER_NAME", "DV Analytics Team")
env_has_graph = bool(
    get_secret("MS_TENANT_ID") and get_secret("MS_CLIENT_ID") and get_secret("MS_CLIENT_SECRET")
)

if env_has_graph:
    default_provider = "Microsoft Graph API (Office 365 OAuth)"
elif "gmail" in env_host.lower():
    default_provider = "Gmail (SMTP)"
else:
    default_provider = "Outlook / Office 365 (SMTP)"

defaults = {
    "records": [],
    "column_map": {},
    "template_path": None,
    "template_fingerprint": None,
    "cert_paths": {},
    "results": [],
    "font_size": 60,
    "y_pos_pct": 50,
    "text_color_hex": "#0B1B4D",
    "confirmed_params": None,
    "selected_workshop": WORKSHOP_KEYS[0],
    "workshop_date": datetime.now().strftime("%d-%b-%Y"),
    "email_mode": "⚡ Ready-to-Send Workshop Preset (Auto)",
    "auto_match_excel_workshop": True,
    "custom_email_subject": WORKSHOP_PRESETS[WORKSHOP_KEYS[0]]["subject"],
    "custom_email_body": WORKSHOP_PRESETS[WORKSHOP_KEYS[0]]["body"],
    "smtp_provider": default_provider,
    "smtp_email": env_email,
    "smtp_password": get_secret("SMTP_PASSWORD", ""),
    "smtp_sender_name": env_sender_name,
    "smtp_host": env_host,
    "smtp_port": int(get_secret("SMTP_PORT", "587") or 587),
    "ms_tenant_id": get_secret("MS_TENANT_ID", ""),
    "ms_client_id": get_secret("MS_CLIENT_ID", ""),
    "ms_client_secret": get_secret("MS_CLIENT_SECRET", ""),
    "ms_sender_email": get_secret("MS_SENDER_EMAIL", env_email),
}
for k, v in defaults.items():
    if k not in st.session_state:
        st.session_state[k] = v


def _sync_workshop_from_tab1():
    chosen = st.session_state.ui_workshop_tab1
    st.session_state.selected_workshop = chosen
    st.session_state.ui_workshop_tab3 = chosen


def _sync_workshop_from_tab3():
    chosen = st.session_state.ui_workshop_tab3
    st.session_state.selected_workshop = chosen
    st.session_state.ui_workshop_tab1 = chosen


def resolve_record_workshop(rec: dict, use_excel_col: bool = True) -> str:
    """Resolve the workshop key for one participant record."""
    fallback_ws = st.session_state.get("selected_workshop", WORKSHOP_KEYS[0])
    if use_excel_col:
        raw_ws = str(rec.get("Workshop", "")).strip()
        if raw_ws:
            detected = detect_workshop_key(raw_ws)
            if detected:
                return detected
    return fallback_ws


def get_active_email_for_record(rec: dict) -> tuple[str, str, str]:
    """
    Return (resolved_workshop_key, rendered_subject, rendered_body) for a participant.
    Automatically uses the official workshop preset (including per-row Excel
    auto-detection when enabled) or the user's custom template.
    """
    mode = st.session_state.get("email_mode", "⚡ Ready-to-Send Workshop Preset (Auto)")
    use_excel = st.session_state.get("auto_match_excel_workshop", True)
    ws_key = resolve_record_workshop(rec, use_excel_col=use_excel)
    date_val = str(rec.get("Date", "")).strip() or st.session_state.get("workshop_date", datetime.now().strftime("%d-%b-%Y"))

    if mode == "✏️ Custom Email":
        subj_tpl = st.session_state.get("custom_email_subject", WORKSHOP_PRESETS[ws_key]["subject"])
        body_tpl = st.session_state.get("custom_email_body", WORKSHOP_PRESETS[ws_key]["body"])
        subj, body = render_workshop_email(
            ws_key,
            name=rec["Name"],
            email=rec.get("Email ID", ""),
            mobile=rec.get("Mobile Number", ""),
            date_str=date_val,
            custom_subject=subj_tpl,
            custom_body=body_tpl,
        )
        return ws_key, subj, body

    # Ready-to-Send Workshop Preset (Auto): use any live edits stored for this preset key, or official default
    subj_tpl = st.session_state.get(f"preset_subj_{ws_key}", WORKSHOP_PRESETS[ws_key]["subject"])
    body_tpl = st.session_state.get(f"preset_body_{ws_key}", WORKSHOP_PRESETS[ws_key]["body"])
    subj, body = render_workshop_email(
        ws_key,
        name=rec["Name"],
        email=rec.get("Email ID", ""),
        mobile=rec.get("Mobile Number", ""),
        date_str=date_val,
        custom_subject=subj_tpl,
        custom_body=body_tpl,
    )
    return ws_key, subj, body


def get_smtp_config() -> SMTPConfig:
    provider = st.session_state.get("smtp_provider", default_provider)
    email = st.session_state.get("smtp_email", "").strip()
    password = st.session_state.get("smtp_password", "")
    sender_name = st.session_state.get("smtp_sender_name", "DV Analytics Team").strip() or "DV Analytics Team"

    if "Outlook" in provider:
        host = "smtp.office365.com"
        port = 587
    elif "Gmail" in provider:
        host = "smtp.gmail.com"
        port = 587
    else:
        host = st.session_state.get("smtp_host", "smtp.office365.com")
        port = int(st.session_state.get("smtp_port", 587))

    return SMTPConfig(host=host, port=port, username=email, password=password, sender_name=sender_name)


def get_graph_config() -> GraphConfig:
    return GraphConfig(
        tenant_id=st.session_state.get("ms_tenant_id", "").strip(),
        client_id=st.session_state.get("ms_client_id", "").strip(),
        client_secret=st.session_state.get("ms_client_secret", "").strip(),
        sender_email=st.session_state.get("ms_sender_email", "").strip() or st.session_state.get("smtp_email", "").strip(),
    )


def is_email_configured() -> bool:
    provider = st.session_state.get("smtp_provider", default_provider)
    if provider == "Microsoft Graph API (Office 365 OAuth)":
        return get_graph_config().is_configured()
    else:
        return get_smtp_config().is_configured()


def get_email_sender():
    provider = st.session_state.get("smtp_provider", default_provider)
    if provider == "Microsoft Graph API (Office 365 OAuth)":
        return MSGraphSender(get_graph_config())
    else:
        return EmailSender(get_smtp_config())


def _build_sample_excel_bytes() -> bytes:
    """Create a downloadable sample Excel file covering all 6 workshops."""
    sample_rows = [
        {"Name": "Aarav Sharma", "Mobile Number": "9876543210", "Email ID": "aarav.sharma@example.com", "Workshop": "FDE"},
        {"Name": "Ananya Patel", "Mobile Number": "9812345678", "Email ID": "ananya.patel@example.com", "Workshop": "SQL"},
        {"Name": "Rohan Verma", "Mobile Number": "9823456789", "Email ID": "rohan.verma@example.com", "Workshop": "EXCEL AI"},
        {"Name": "Priya Nair", "Mobile Number": "9834567890", "Email ID": "priya.nair@example.com", "Workshop": "PYTHON"},
        {"Name": "Vikram Das", "Mobile Number": "9845678901", "Email ID": "vikram.das@example.com", "Workshop": "SAS"},
        {"Name": "Sneha Reddy", "Mobile Number": "9856789012", "Email ID": "sneha.reddy@example.com", "Workshop": "GEN AI AND AGENTICS"},
    ]
    buf = io.BytesIO()
    pd.DataFrame(sample_rows).to_excel(buf, index=False)
    return buf.getvalue()


def _dispatch_batch(records: list, cert_paths: dict, indices_to_send: list, existing_results: list = None):
    """Send emails for the requested record indices and persist Excel reports."""
    progress = st.progress(0, text="Connecting to email service...")
    sender = get_email_sender()
    connect_error = ""
    try:
        sender.connect()
    except Exception as e:
        connect_error = str(e)
        st.error(f"Could not connect to email service: {e}")
        sender = None

    # Map existing results by index when retrying failed rows
    results_by_idx = {}
    if existing_results and len(existing_results) == len(records):
        for idx, r in enumerate(existing_results):
            results_by_idx[idx] = dict(r)

    total_to_send = max(len(indices_to_send), 1)
    for step_num, i in enumerate(indices_to_send, start=1):
        rec = records[i]
        name = rec["Name"]
        mobile = rec.get("Mobile Number", "")
        email = rec.get("Email ID", "")
        cert_path = cert_paths.get(i, cert_paths.get(name))
        ws_key, rendered_subject, rendered_body = get_active_email_for_record(rec)

        row = {
            "Name": name,
            "Mobile Number": mobile,
            "Email ID": email,
            "Workshop": ws_key,
            "Certificate Generated": "Yes" if cert_path else "No",
            "Email Sent": "No",
            "Sent Date & Time": "",
            "Error Message": "",
        }

        progress.progress(step_num / total_to_send, text=f"Sending {step_num} of {total_to_send} — {name} ({ws_key})")

        if not cert_path:
            row["Error Message"] = "Certificate not generated"
            log_event(email, "SKIPPED", "Certificate not generated")
            results_by_idx[i] = row
            continue
        if not is_valid_email(email):
            row["Error Message"] = "Invalid email address"
            log_event(email, "FAILED", "Invalid email address")
            results_by_idx[i] = row
            continue
        if sender is None:
            row["Error Message"] = connect_error or "Email connection unavailable"
            results_by_idx[i] = row
            continue

        try:
            sender.send(email, rendered_subject, rendered_body, cert_path)
            row["Email Sent"] = "Yes"
            row["Sent Date & Time"] = now_str()
            log_event(email, f"SENT ({ws_key})")
        except Exception as e:
            row["Error Message"] = str(e)
            log_event(email, f"FAILED ({ws_key})", str(e))

        results_by_idx[i] = row

    if sender is not None:
        sender.close()

    results = [results_by_idx[i] for i in sorted(results_by_idx.keys())]
    st.session_state.results = results
    progress.empty()

    report_df = build_report_dataframe(results)
    report_df.to_excel(REPORT_PATH, index=False)
    errors_df = report_df[report_df["Error Message"] != ""]
    errors_df.to_excel(ERROR_REPORT_PATH, index=False)
    return results


# ---------------------------------------------------------------------------
# Sidebar — Email & Provider Configuration
# ---------------------------------------------------------------------------
with st.sidebar:
    st.markdown("#### ✉️ Email Configuration")
    configured = is_email_configured()

    if configured:
        st.markdown('<span class="dv-badge dv-badge-ok">● Ready to Send</span>', unsafe_allow_html=True)
        current_p = st.session_state.get("smtp_provider", default_provider)
        if current_p == "Microsoft Graph API (Office 365 OAuth)":
            st.caption(f"**{st.session_state.ms_sender_email}**\nvia Microsoft Graph API")
        else:
            cfg = get_smtp_config()
            st.caption(f"**{cfg.username}**\nvia `{cfg.host}:{cfg.port}`")
    else:
        st.markdown('<span class="dv-badge dv-badge-warn">● Not configured</span>', unsafe_allow_html=True)

    st.caption(f"🎯 Active Workshop: **{st.session_state.selected_workshop}**")

    with st.expander("⚙️ Account & Provider Settings", expanded=not configured):
        provider_options = [
            "Outlook / Office 365 (SMTP)",
            "Microsoft Graph API (Office 365 OAuth)",
            "Gmail (SMTP)",
            "Custom SMTP",
        ]
        current_p = st.session_state.get("smtp_provider", default_provider)
        p_index = provider_options.index(current_p) if current_p in provider_options else 0

        selected_provider = st.selectbox(
            "Email Delivery Method",
            provider_options,
            index=p_index,
            key="ui_smtp_provider",
        )
        st.session_state.smtp_provider = selected_provider

        if selected_provider == "Microsoft Graph API (Office 365 OAuth)":
            ms_tenant = st.text_input("Tenant ID (Directory ID)", value=st.session_state.ms_tenant_id, key="ui_ms_tenant")
            st.session_state.ms_tenant_id = ms_tenant

            ms_client = st.text_input("Client ID (Application ID)", value=st.session_state.ms_client_id, key="ui_ms_client")
            st.session_state.ms_client_id = ms_client

            ms_secret = st.text_input("Client Secret", value=st.session_state.ms_client_secret, type="password", key="ui_ms_secret")
            st.session_state.ms_client_secret = ms_secret

            ms_sender = st.text_input("Sender Email Address", value=st.session_state.ms_sender_email, placeholder="md.sajid@dvdataanalytics.com", key="ui_ms_sender")
            st.session_state.ms_sender_email = ms_sender

            st.markdown(
                "💡 **Microsoft Graph API Setup Tip:**\n"
                "- Bypasses legacy SMTP AUTH entirely.\n"
                "- Requires Azure App Registration with `Mail.Send` permission.\n"
                "- Enter your Tenant ID, Client ID, Client Secret, and Sender Email."
            )
        else:
            email_val = st.text_input(
                "Email Address",
                value=st.session_state.smtp_email,
                placeholder="your_name@outlook.com",
                key="ui_smtp_email",
            )
            st.session_state.smtp_email = email_val

            pass_val = st.text_input(
                "Password / App Password",
                value=st.session_state.smtp_password,
                type="password",
                placeholder="Enter Password",
                key="ui_smtp_password",
            )
            st.session_state.smtp_password = pass_val

            sender_name_val = st.text_input(
                "Sender Display Name",
                value=st.session_state.smtp_sender_name,
                placeholder="DV Analytics Team",
                key="ui_smtp_sender_name",
            )
            st.session_state.smtp_sender_name = sender_name_val

            if selected_provider == "Custom SMTP":
                host_val = st.text_input("SMTP Host", value=st.session_state.smtp_host, key="ui_smtp_host")
                port_val = st.number_input("SMTP Port", value=st.session_state.smtp_port, min_value=1, max_value=65535, key="ui_smtp_port")
                st.session_state.smtp_host = host_val
                st.session_state.smtp_port = port_val

            if selected_provider == "Outlook / Office 365 (SMTP)":
                st.markdown(
                    "💡 **Outlook Setup Tip:**\n"
                    "- Host is set to `smtp.office365.com:587`.\n"
                    "- Requires SMTP AUTH enabled in Microsoft 365 Admin Center."
                )
            elif selected_provider == "Gmail (SMTP)":
                st.markdown(
                    "💡 **Gmail Setup Tip:**\n"
                    "- Gmail requires 2-Step Verification enabled.\n"
                    "- Create an **App Password** at [myaccount.google.com/apppasswords](https://myaccount.google.com/apppasswords)."
                )

        sb1, sb2 = st.columns(2)
        with sb1:
            if st.button("🔌 Test", key="btn_test_conn", use_container_width=True, disabled=not is_email_configured()):
                try:
                    msg = get_email_sender().test_connection()
                    st.success(f"✅ {msg}")
                except Exception as e:
                    st.error(f"❌ Connection failed: {e}")
        with sb2:
            if st.button("💾 Save .env", key="btn_save_env", use_container_width=True, disabled=not is_email_configured()):
                if selected_provider == "Microsoft Graph API (Office 365 OAuth)":
                    payload = {
                        "MS_TENANT_ID": st.session_state.ms_tenant_id,
                        "MS_CLIENT_ID": st.session_state.ms_client_id,
                        "MS_CLIENT_SECRET": st.session_state.ms_client_secret,
                        "MS_SENDER_EMAIL": st.session_state.ms_sender_email,
                    }
                else:
                    cfg = get_smtp_config()
                    payload = {
                        "SMTP_HOST": cfg.host,
                        "SMTP_PORT": str(cfg.port),
                        "SMTP_EMAIL": cfg.username,
                        "SMTP_PASSWORD": cfg.password,
                        "SMTP_SENDER_NAME": cfg.sender_name,
                    }
                try:
                    save_env_settings(payload)
                    st.success("✅ Saved locally to .env — auto-loads next time!")
                except Exception as e:
                    st.error(f"❌ Could not save .env: {e}")

    st.divider()
    st.caption("DV Analytics · Workshop Certificate & Email Suite")

tab1, tab2, tab3, tab4 = st.tabs(
    ["①  Upload & Workshop", "②  Generate", "③  Ready-to-Send Email", "④  Dashboard"]
)

# ---------------------------------------------------------------------------
# TAB 1 — Upload & Workshop Selection
# ---------------------------------------------------------------------------
with tab1:
    card_start(
        "Workshop selection (auto-ready for email)",
        "Pick your workshop once — email subject, body, and certificate filename tag are pre-filled automatically.",
    )
    ws_col1, ws_col2 = st.columns([2, 1])
    with ws_col1:
        st.selectbox(
            "Select Workshop",
            WORKSHOP_KEYS,
            index=WORKSHOP_KEYS.index(st.session_state.selected_workshop),
            key="ui_workshop_tab1",
            on_change=_sync_workshop_from_tab1,
            format_func=lambda k: f"{k} — {WORKSHOP_PRESETS[k]['title']}",
        )
    with ws_col2:
        ws_date = st.text_input(
            "Workshop Date",
            value=st.session_state.workshop_date,
            help="Inserted into {{Date}} in email templates (can be overridden by a Date column in Excel).",
            key="ui_workshop_date",
        )
        st.session_state.workshop_date = ws_date

    active_preset = get_workshop_preset(st.session_state.selected_workshop)
    pills_html = "".join(
        f'<span class="dv-ws-pill{" active" if k == active_preset["key"] else ""}">{k}</span>'
        for k in WORKSHOP_KEYS
    )
    st.markdown(
        f"""
        <div class="dv-preset-banner">
            <strong>✅ Ready-to-Send Email Loaded:</strong> {active_preset['title']}<br/>
            <span style="opacity:.85;">Subject:</span> <code>{active_preset['subject']}</code>
            <div class="dv-pill-row">{pills_html}</div>
            <div style="font-size:12px; opacity:.8; margin-top:4px;">
                Tip: If your Excel sheet also has a <code>Workshop</code> (or <code>Course</code>) column, each participant automatically gets their exact matching workshop email!
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )
    card_end()

    card_start(
        "Participant list",
        "Required: Name, Mobile Number, Email ID · Optional: Workshop, Date — headers are matched flexibly.",
    )
    up_col, sample_col = st.columns([3, 1])
    with up_col:
        excel_file = st.file_uploader("Excel file (.xlsx)", type=["xlsx"], label_visibility="collapsed")
    with sample_col:
        st.download_button(
            "⬇️ Sample Excel",
            data=_build_sample_excel_bytes(),
            file_name="DV_Workshop_Sample_List.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )

    if excel_file:
        try:
            df = pd.read_excel(excel_file)
            is_valid, column_map, missing = validate_excel_columns(df)
            if not is_valid:
                st.error(f"Missing required column(s): {', '.join(missing)}")
            else:
                records = normalize_records(df, column_map)
                st.session_state.records = records
                st.session_state.column_map = column_map
                mapping_str = " · ".join(f"{k} → `{v}`" for k, v in column_map.items())
                badges = f'<span class="dv-badge dv-badge-ok">✓ {len(records)} records validated</span>'
                if "Workshop" in column_map:
                    badges += f' &nbsp;<span class="dv-badge dv-badge-ok">🤖 Per-row Workshop detected ({column_map["Workshop"]})</span>'
                st.markdown(badges, unsafe_allow_html=True)
                st.caption(mapping_str)
                st.dataframe(pd.DataFrame(records), use_container_width=True, height=220)
        except Exception as e:
            st.error(f"Could not read Excel file: {e}")
    card_end()

    card_start("Certificate template", "PNG, JPG, or PDF — the name is drawn centered on top of this image.")
    template_file = st.file_uploader("Certificate template", type=["png", "jpg", "jpeg", "pdf"], label_visibility="collapsed")

    if template_file:
        template_path = os.path.join(OUTPUT_DIR, f"template{os.path.splitext(template_file.name)[1]}")
        with open(template_path, "wb") as f:
            f.write(template_file.getbuffer())
        st.session_state.template_path = template_path

        fingerprint = (template_file.name, template_file.size)
        is_new_template = fingerprint != st.session_state.template_fingerprint

        template_img = load_template_as_image(template_path)

        if is_new_template:
            st.session_state.template_fingerprint = fingerprint
            suggested_y = suggest_name_position(template_img)
            suggested_size, suggested_color = suggest_text_style(template_img, suggested_y)
            st.session_state.y_pos_pct = int(round(suggested_y * 100))
            st.session_state.font_size = suggested_size
            st.session_state.text_color_hex = "#%02x%02x%02x" % suggested_color
            st.session_state.confirmed_params = None
            st.markdown('<span class="dv-badge dv-badge-ok">✓ Template uploaded — name placement auto-detected</span>', unsafe_allow_html=True)
        else:
            st.markdown('<span class="dv-badge dv-badge-ok">✓ Template uploaded</span>', unsafe_allow_html=True)

        with st.expander("🎨 Customize name placement, size & color", expanded=False):
            c1, c2 = st.columns(2)
            with c1:
                font_size = st.slider("Font size (px)", 20, 300, key="font_size")
                y_pos = st.slider("Vertical position (% down)", 0, 100, key="y_pos_pct") / 100.0
            with c2:
                color_hex = st.color_picker("Text color", key="text_color_hex")
                if st.button("↺ Auto-fit to this template"):
                    s_y = suggest_name_position(template_img)
                    s_size, s_color = suggest_text_style(template_img, s_y)
                    st.session_state.y_pos_pct = int(round(s_y * 100))
                    st.session_state.font_size = s_size
                    st.session_state.text_color_hex = "#%02x%02x%02x" % s_color
                    st.session_state.confirmed_params = None
                    st.rerun()

        font_size = st.session_state.font_size
        y_pos = st.session_state.y_pos_pct / 100.0
        color_hex = st.session_state.text_color_hex
        text_color = tuple(int(color_hex.lstrip("#")[i:i + 2], 16) for i in (0, 2, 4))

        if st.session_state.records:
            sample_name = st.session_state.records[0]["Name"]
            preview_img = render_certificate_image(
                template_img, sample_name, None, font_size, text_color, y_pos
            )
            st.image(preview_img, caption=f"Live preview — {sample_name}", use_container_width=True)

            current_params = (fingerprint, font_size, round(y_pos, 3), color_hex)
            confirmed = st.checkbox(
                "✅ I can clearly see the name above on the certificate",
                value=(st.session_state.confirmed_params == current_params),
            )
            if confirmed:
                st.session_state.confirmed_params = current_params
            elif st.session_state.confirmed_params == current_params:
                st.session_state.confirmed_params = None
        else:
            st.info("Upload the participant list above to preview a sample name on this template.")
    card_end()

# ---------------------------------------------------------------------------
# TAB 2 — Generate Certificates
# ---------------------------------------------------------------------------
with tab2:
    card_start("Generate certificates")

    records = st.session_state.records
    template_path = st.session_state.template_path

    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Total records", len(records))
    c2.metric("Active workshop", st.session_state.selected_workshop)
    c3.metric("Template ready", "Yes" if template_path else "No")
    c4.metric("Certificates generated", len(st.session_state.cert_paths))

    fingerprint = st.session_state.template_fingerprint
    font_size = st.session_state.font_size
    y_pos = st.session_state.y_pos_pct / 100.0
    color_hex = st.session_state.text_color_hex
    text_color = tuple(int(color_hex.lstrip("#")[i:i + 2], 16) for i in (0, 2, 4))
    current_params = (fingerprint, font_size, round(y_pos, 3), color_hex)
    preview_confirmed = st.session_state.confirmed_params == current_params and fingerprint is not None

    disabled = not (records and template_path)
    if disabled:
        st.info("Upload both the participant list and the certificate template in Step ① first.")
    elif not preview_confirmed:
        st.warning("Go back to Step ① and confirm the name preview looks correct before generating in bulk.")

    if st.button("🎓  Generate Certificates", disabled=disabled or not preview_confirmed, key="btn_generate"):
        template_img = load_template_as_image(template_path)
        progress = st.progress(0, text="Starting...")
        used_names = {}
        cert_paths = {}
        for i, rec in enumerate(records):
            name = rec["Name"]
            ws_key = resolve_record_workshop(rec, use_excel_col=st.session_state.auto_match_excel_workshop)
            file_tag = get_workshop_preset(ws_key)["file_tag"]
            try:
                path = generate_certificate(
                    template_img, name, CERT_DIR,
                    font_path=None, font_size=font_size,
                    text_color=text_color, y_position_pct=y_pos,
                    used_names=used_names,
                    filename_tag=file_tag,
                )
                cert_paths[i] = path
            except Exception as e:
                cert_paths[i] = None
                log_event(rec.get("Email ID", ""), "CERT_GENERATION_FAILED", str(e))
            progress.progress((i + 1) / len(records), text=f"Generating {i+1} of {len(records)} — {name}")
        st.session_state.cert_paths = cert_paths
        progress.empty()
        ok_count = sum(1 for v in cert_paths.values() if v)
        st.success(f"Done — {ok_count} of {len(records)} certificates generated.")

    if st.session_state.cert_paths:
        st.markdown("**Review**")
        review_df = pd.DataFrame(
            [
                {
                    "Name": records[i]["Name"] if i < len(records) else f"Record {i+1}",
                    "Workshop": resolve_record_workshop(records[i]) if i < len(records) else st.session_state.selected_workshop,
                    "Certificate File": os.path.basename(p) if p else "—",
                    "Certificate Generated": "Yes" if p else "No",
                }
                for i, p in st.session_state.cert_paths.items()
            ]
        )
        st.dataframe(review_df, use_container_width=True, height=220)

        sample_paths = [p for p in st.session_state.cert_paths.values() if p]
        if sample_paths:
            with st.expander("🔍 Preview a generated certificate"):
                st.image(load_template_as_image(sample_paths[0]), use_container_width=True)
    card_end()

# ---------------------------------------------------------------------------
# TAB 3 — Ready-to-Send Workshop Email
# ---------------------------------------------------------------------------
with tab3:
    card_start(
        "Ready-to-send workshop email",
        "Zero manual typing — choose a workshop preset (or auto-detect from Excel) and send immediately.",
    )

    email_mode = st.radio(
        "Email Mode",
        ["⚡ Ready-to-Send Workshop Preset (Auto)", "✏️ Custom Email"],
        index=0 if st.session_state.email_mode == "⚡ Ready-to-Send Workshop Preset (Auto)" else 1,
        horizontal=True,
        key="ui_email_mode",
    )
    st.session_state.email_mode = email_mode

    if email_mode == "⚡ Ready-to-Send Workshop Preset (Auto)":
        pcol1, pcol2 = st.columns([2, 1])
        with pcol1:
            st.selectbox(
                "Workshop Email Preset",
                WORKSHOP_KEYS,
                index=WORKSHOP_KEYS.index(st.session_state.selected_workshop),
                key="ui_workshop_tab3",
                on_change=_sync_workshop_from_tab3,
                format_func=lambda k: f"{k} — {WORKSHOP_PRESETS[k]['title']}",
            )
        with pcol2:
            active_ws = st.session_state.selected_workshop
            st.markdown("<div style='height:28px;'></div>", unsafe_allow_html=True)
            if st.button("↺ Reset Preset to Official Text", key="btn_reset_preset", use_container_width=True):
                st.session_state[f"preset_subj_{active_ws}"] = WORKSHOP_PRESETS[active_ws]["subject"]
                st.session_state[f"preset_body_{active_ws}"] = WORKSHOP_PRESETS[active_ws]["body"]
                st.rerun()

        if "Workshop" in st.session_state.column_map:
            auto_match = st.checkbox(
                f"🤖 Auto-match each participant's workshop from Excel column `{st.session_state.column_map['Workshop']}` (fallback: {st.session_state.selected_workshop})",
                value=st.session_state.auto_match_excel_workshop,
                key="ui_auto_match_excel",
            )
            st.session_state.auto_match_excel_workshop = auto_match

        active_ws = st.session_state.selected_workshop
        subj_key = f"preset_subj_{active_ws}"
        body_key = f"preset_body_{active_ws}"
        if subj_key not in st.session_state:
            st.session_state[subj_key] = WORKSHOP_PRESETS[active_ws]["subject"]
        if body_key not in st.session_state:
            st.session_state[body_key] = WORKSHOP_PRESETS[active_ws]["body"]

        st.text_input(
            f"Subject ({active_ws} — auto-filled, editable)",
            key=subj_key,
        )
        st.text_area(
            f"Body ({active_ws} — auto-filled, editable · Tags: {{{{Name}}}}, {{{{Workshop}}}}, {{{{Date}}}})",
            key=body_key,
            height=220,
        )

        with st.expander("📋 Browse all 6 ready-made workshop templates (FDE · SQL · EXCEL AI · PYTHON · SAS · GEN AI AND AGENTICS)", expanded=False):
            ws_tabs = st.tabs(WORKSHOP_KEYS)
            for t, k in zip(ws_tabs, WORKSHOP_KEYS):
                with t:
                    p = WORKSHOP_PRESETS[k]
                    st.markdown(f"**Workshop:** {p['title']}")
                    st.markdown(f"**Subject:** `{p['subject']}`")
                    st.text_area(
                        f"{k} Official Body",
                        value=p["body"],
                        height=200,
                        disabled=True,
                        key=f"browse_body_{k}",
                    )
    else:
        st.caption("Available tags: `{{Name}}` · `{{Workshop}}` · `{{Date}}` · `{{Email}}` · `{{Mobile}}`")
        st.text_input("Custom Subject", key="custom_email_subject")
        st.text_area("Custom Body", key="custom_email_body", height=220)

    # Live preview before sending
    records = st.session_state.records
    cert_paths = st.session_state.cert_paths
    if records:
        with st.expander("👁️ Live Preview (exact email participant will receive)", expanded=True):
            preview_idx = 0
            if len(records) > 1:
                preview_idx = st.selectbox(
                    "Preview recipient",
                    options=list(range(len(records))),
                    format_func=lambda idx: f"#{idx + 1} — {records[idx]['Name']} ({records[idx].get('Email ID', '')})",
                    key="ui_preview_idx",
                )
            sample_rec = records[preview_idx]
            prev_ws, prev_subj, prev_body = get_active_email_for_record(sample_rec)
            sample_cert = cert_paths.get(preview_idx, cert_paths.get(sample_rec["Name"]))
            att_name = os.path.basename(sample_cert) if sample_cert else "Not generated yet (Step ②)"
            st.markdown(
                f"**To:** `{sample_rec.get('Email ID', '')}` &nbsp;·&nbsp; "
                f"**Workshop:** `{prev_ws}` &nbsp;·&nbsp; "
                f"**Attachment:** `{att_name}`"
            )
            st.markdown(f"**Subject:** {prev_subj}")
            st.text_area(
                "Rendered Message Preview",
                value=prev_body,
                height=200,
                disabled=True,
                key="ui_rendered_preview",
            )
    card_end()

    card_start("Test & Bulk Send")
    total = len(records)
    sent_count = sum(1 for r in st.session_state.results if r.get("Email Sent") == "Yes")
    failed_count = sum(1 for r in st.session_state.results if r.get("Email Sent") == "No")
    pending_count = total - sent_count - failed_count

    m1, m2, m3, m4 = st.columns(4)
    m1.metric("Total Records", total)
    m2.metric("Sent Successfully", sent_count)
    m3.metric("Failed", failed_count)
    m4.metric("Pending", max(pending_count, 0))

    configured = is_email_configured()
    can_send = bool(records) and bool(cert_paths) and configured
    if not records or not cert_paths:
        st.info("Generate certificates in Step ② before bulk sending.")
    elif not configured:
        st.warning("Email provider is not configured — open the sidebar to enter your credentials.")

    # Quick Test Send to yourself before blasting the whole list
    with st.expander("🧪 Send a Test Email to Yourself First (Recommended)", expanded=False):
        default_test_addr = (
            st.session_state.ms_sender_email
            if st.session_state.smtp_provider == "Microsoft Graph API (Office 365 OAuth)"
            else st.session_state.smtp_email
        )
        tcol1, tcol2 = st.columns([2, 1])
        with tcol1:
            test_to = st.text_input(
                "Test Recipient Email",
                value=default_test_addr,
                placeholder="your_email@dvdataanalytics.com",
                key="ui_test_to_email",
            )
        with tcol2:
            st.markdown("<div style='height:28px;'></div>", unsafe_allow_html=True)
            if st.button("🧪 Send Test Email", disabled=not configured, key="btn_send_test", use_container_width=True):
                if not is_valid_email(test_to):
                    st.error("Please enter a valid test email address.")
                else:
                    sample_rec = records[0] if records else {
                        "Name": "Sample Participant",
                        "Email ID": test_to,
                        "Mobile Number": "",
                    }
                    sample_cert = cert_paths.get(0) if cert_paths else None
                    _, t_subj, t_body = get_active_email_for_record(sample_rec)
                    try:
                        with get_email_sender() as s:
                            s.send(test_to.strip(), f"[TEST] {t_subj}", t_body, sample_cert)
                        st.success(f"✅ Test email sent to {test_to.strip()}!")
                    except Exception as e:
                        st.error(f"❌ Test send failed: {e}")

    failed_indices = [
        idx for idx, r in enumerate(st.session_state.results)
        if r.get("Email Sent") == "No" and idx < len(records)
    ]

    act1, act2 = st.columns([2, 1])
    with act1:
        if st.button("✉️  Send All Certificates", disabled=not can_send, key="btn_send", use_container_width=True):
            results = _dispatch_batch(records, cert_paths, list(range(len(records))))
            n_sent = sum(1 for r in results if r["Email Sent"] == "Yes")
            st.success(f"Done — {n_sent} of {total} emails sent successfully.")
            st.rerun()
    with act2:
        if st.button(
            f"🔁  Retry Failed Only ({len(failed_indices)})",
            disabled=not (can_send and failed_indices),
            key="btn_retry_failed",
            use_container_width=True,
        ):
            results = _dispatch_batch(
                records, cert_paths, failed_indices, existing_results=st.session_state.results
            )
            n_sent = sum(1 for r in results if r["Email Sent"] == "Yes")
            st.success(f"Retry complete — {n_sent} of {total} emails now sent.")
            st.rerun()
    card_end()

# ---------------------------------------------------------------------------
# TAB 4 — Report & Dashboard
# ---------------------------------------------------------------------------
with tab4:
    card_start("Dashboard")

    records = st.session_state.records
    cert_paths = st.session_state.cert_paths
    results = st.session_state.results

    total = len(records)
    certs_generated = sum(1 for v in cert_paths.values() if v)
    emails_sent = sum(1 for r in results if r.get("Email Sent") == "Yes")
    emails_failed = sum(1 for r in results if r.get("Email Sent") == "No")
    success_rate = f"{(emails_sent / total * 100):.1f}%" if total else "0.0%"

    d1, d2, d3, d4, d5 = st.columns(5)
    d1.metric("Total Participants", total)
    d2.metric("Certificates Generated", certs_generated)
    d3.metric("Emails Sent", emails_sent)
    d4.metric("Failed Emails", emails_failed)
    d5.metric("Success Rate", success_rate)
    card_end()

    card_start("Downloads")
    dl1, dl2, dl3, dl4 = st.columns(4)

    with dl1:
        if cert_paths and any(cert_paths.values()):
            buf = io.BytesIO()
            with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
                for key, path in cert_paths.items():
                    if path and os.path.exists(path):
                        zf.write(path, arcname=os.path.basename(path))
            st.download_button("⬇️ Certificates (.zip)", buf.getvalue(), file_name="Certificates.zip", mime="application/zip")
        else:
            st.button("⬇️ Certificates (.zip)", disabled=True)

    with dl2:
        if os.path.exists(REPORT_PATH):
            with open(REPORT_PATH, "rb") as f:
                st.download_button("⬇️ Email Report", f.read(), file_name="Email_Sending_Report.xlsx",
                                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        else:
            st.button("⬇️ Email Report", disabled=True)

    with dl3:
        if os.path.exists(ERROR_REPORT_PATH):
            with open(ERROR_REPORT_PATH, "rb") as f:
                st.download_button("⬇️ Error Report", f.read(), file_name="Error_Report.xlsx",
                                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        else:
            st.button("⬇️ Error Report", disabled=True)

    with dl4:
        if os.path.exists(LOG_PATH):
            with open(LOG_PATH, "rb") as f:
                st.download_button("⬇️ Log File", f.read(), file_name="email_log.txt")
        else:
            st.button("⬇️ Log File", disabled=True)
    card_end()

    if results:
        card_start("Full report")
        st.dataframe(build_report_dataframe(results), use_container_width=True, height=320)
        card_end()
