"""
Automated Certificate Generation and Email Sending System
DV Analytics — Zero-Friction 1-Click Workshop Automation

Run with:  streamlit run app.py
"""

import importlib
import io
import os
import sys
import zipfile
from datetime import date, datetime

import pandas as pd
import streamlit as st
import streamlit.components.v1 as components
from dotenv import load_dotenv

# Ensure Streamlit Cloud hot-reloads pick up newly added symbols if older
# versions of local submodules remain cached in sys.modules.
for _mod_name, _req_attr in (
    ("workshop_templates", "DEFAULT_EMAIL_BODY"),
    ("certificate_generator", "render_dv_workshop_certificate"),
    ("utils", "save_batch_history"),
    ("email_sender", "EMAIL_SENDER_AUTO_FALLBACK"),
):
    _cached_mod = sys.modules.get(_mod_name)
    if _cached_mod is not None and not hasattr(_cached_mod, _req_attr):
        importlib.reload(_cached_mod)

from certificate_generator import (
    generate_certificate,
    generate_dv_workshop_certificate,
    load_template_as_image,
    render_certificate_image,
    render_dv_workshop_certificate,
    sanitize_filename,
    suggest_name_position,
    suggest_text_style,
)
from email_sender import EmailSender, GraphConfig, MSGraphSender, SMTPConfig, is_valid_email
from utils import (
    LOG_PATH,
    build_report_dataframe,
    get_secret,
    load_batch_history,
    log_event,
    normalize_records,
    now_str,
    save_batch_history,
    save_env_settings,
    validate_excel_columns,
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
# Page config
# ---------------------------------------------------------------------------
st.set_page_config(
    page_title="DV Analytics — Automated Certificate & Email Suite",
    page_icon="🎓",
    layout="wide",
)


# ---------------------------------------------------------------------------
# Login gate — Interactive Lamp Login Animation
# ---------------------------------------------------------------------------
def login():
    import random

    firefly_spans = []
    for _ in range(18):
        size = random.randint(3, 6)
        dur = random.randint(18, 34)
        del_sec = round(random.uniform(0, 4), 1)
        left_pct = random.randint(10, 88)
        top_pct = random.randint(12, 85)
        dx1, dy1 = random.randint(-28, 28), random.randint(-24, 24)
        dx2, dy2 = random.randint(-34, 34), random.randint(-28, 28)
        dx3, dy3 = random.randint(-24, 24), random.randint(-22, 22)
        firefly_spans.append(
            f'<span class="lamp-firefly" style="width:{size}px; height:{size}px; '
            f'left:{left_pct}%; top:{top_pct}%; --dur:{dur}s; --del:{del_sec}s; '
            f'--dx1:{dx1}px; --dy1:{dy1}px; --dx2:{dx2}px; --dy2:{dy2}px; '
            f'--dx3:{dx3}px; --dy3:{dy3}px;"></span>'
        )
    fireflies_html = "\n".join(firefly_spans)

    st.markdown(
        """
        <style>
        [data-testid="stHeader"] { display: none !important; }
        [data-testid="stToolbar"] { display: none !important; }
        #MainMenu { visibility: hidden !important; }
        footer { visibility: hidden !important; }

        .stApp {
            background:
                radial-gradient(circle at 26% 48%, rgba(255, 199, 39, 0.11), transparent 42%),
                radial-gradient(circle at 78% 52%, rgba(20, 24, 38, 0.5), transparent 50%),
                #0c0d12 !important;
            min-height: 100vh;
            color: #ffffff;
            overflow-x: hidden;
        }
        .block-container {
            max-width: 1040px !important;
            padding-top: 2.5rem !important;
            padding-bottom: 2rem !important;
        }

        /* Unified glass login card wrapping the right column widgets */
        div[data-testid="stHorizontalBlock"] > div[data-testid="stColumn"]:nth-of-type(2) > div,
        div[data-testid="stHorizontalBlock"] > div[data-testid="column"]:nth-of-type(2) > div {
            background: rgba(24, 25, 30, 0.92);
            border: 1px solid rgba(255, 255, 255, 0.09);
            border-radius: 26px;
            padding: 36px 32px 26px;
            box-shadow: 0 30px 80px rgba(0, 0, 0, 0.65), inset 0 1px 0 rgba(255, 255, 255, 0.08);
            backdrop-filter: blur(24px);
            margin-top: 12px;
        }

        .login-card-header { text-align: center; margin-bottom: 22px; }
        .login-card-header h2 { font-size: 28px; font-weight: 800; letter-spacing: -0.6px; color: #ffffff; margin: 0 0 6px; }
        .login-card-header p { color: #8b8f9e; font-size: 13.5px; font-weight: 500; margin: 0; }
        .stTextInput { margin-bottom: 12px !important; }
        .stTextInput > label { color: #ffcb42 !important; font-weight: 600 !important; font-size: 13px !important; margin-bottom: 5px !important; }
        .stTextInput > div > div { background: #14151a !important; border: 1px solid rgba(255, 255, 255, 0.12) !important; border-radius: 14px !important; min-height: 50px !important; }
        .stTextInput > div > div:focus-within { border-color: rgba(255, 199, 39, 0.75) !important; background: #171920 !important; box-shadow: 0 0 0 3.5px rgba(255, 199, 39, 0.14) !important; }
        .stTextInput input { color: #ffffff !important; font-size: 14.5px !important; padding: 0 16px !important; }
        .stTextInput input::placeholder { color: #676b7a !important; }
        .login-actions { display: flex; justify-content: space-between; align-items: center; color: rgba(238, 243, 255, 0.72); font-size: 12.5px; margin: 6px 2px 16px; }
        .login-actions .remember .tick { color: #ffc727; font-weight: 800; }
        .login-actions .secure-access { color: #ffcb42; font-weight: 600; }
        .stButton > button {
            width: 100% !important; min-height: 50px !important; border: 0 !important; border-radius: 14px !important;
            color: #121316 !important; font-size: 15.5px !important; font-weight: 750 !important;
            background: #ffc727 !important; box-shadow: 0 8px 24px rgba(255, 199, 39, 0.32) !important; margin-top: 6px !important;
        }
        .stButton > button:hover { background: #ffcf43 !important; transform: translateY(-2px) !important; }
        .lamp-card-footer { text-align: center; font-size: 11.5px; color: #676b7a; margin-top: 18px; }
        .lamp-card-footer span.author { color: #ffc727; font-weight: 600; }
        </style>
        """,
        unsafe_allow_html=True,
    )

    col_lamp, col_login = st.columns([1.1, 1], gap="large")

    with col_lamp:
        lamp_component_html = f"""
        <!DOCTYPE html>
        <html>
        <head>
        <meta charset="utf-8" />
        <style>
        * {{ box-sizing: border-box; margin: 0; padding: 0; }}
        html, body {{
            width: 100%;
            height: 100%;
            background: transparent;
            overflow: hidden;
            font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif;
            user-select: none;
        }}
        .lamp-scene-wrap {{
            position: relative;
            width: 100%;
            height: 530px;
            display: flex;
            flex-direction: column;
            align-items: center;
            justify-content: flex-end;
        }}

        /* Interactive Pull-Cord Switch */
        .lamp-pull-cord {{
            position: absolute;
            top: 134px;
            left: calc(50% + 54px);
            z-index: 20;
            cursor: pointer;
            display: flex;
            flex-direction: column;
            align-items: center;
            padding: 0 10px 10px;
            transform-origin: top center;
            transition: transform 0.18s cubic-bezier(0.34, 1.56, 0.64, 1);
            background: transparent;
            border: none;
            outline: none;
        }}
        .lamp-pull-cord:hover .cord-bead {{
            box-shadow: 0 0 12px #ffc727;
            transform: scale(1.18);
        }}
        .lamp-pull-cord.pulling {{
            transform: translateY(18px);
        }}
        .cord-string {{
            width: 2px;
            height: 68px;
            background: linear-gradient(to bottom, #777c8e, #d1d5db, #656977);
            box-shadow: 1px 0 2px rgba(0,0,0,0.5);
        }}
        .cord-bead {{
            width: 12px;
            height: 18px;
            border-radius: 6px;
            background: linear-gradient(135deg, #ffe082 0%, #ffb300 50%, #8d5b00 100%);
            border: 1px solid rgba(255, 255, 255, 0.45);
            box-shadow: 0 2px 6px rgba(0,0,0,0.6);
            transition: transform 0.2s ease, box-shadow 0.2s ease;
        }}
        .cord-hint {{
            margin-top: 6px;
            font-size: 10.5px;
            font-weight: 600;
            color: #ffcb42;
            white-space: nowrap;
            background: rgba(14, 15, 19, 0.92);
            padding: 3px 8px;
            border-radius: 5px;
            border: 1px solid rgba(255, 203, 66, 0.35);
            opacity: 0;
            transition: opacity 0.2s ease;
            pointer-events: none;
        }}
        .lamp-pull-cord:hover .cord-hint,
        .lamp-scene-wrap.lamp-off .cord-hint {{
            opacity: 1;
        }}

        /* Status Pill */
        .lamp-status-pill {{
            position: absolute;
            bottom: 8px;
            left: 50%;
            transform: translateX(-50%);
            display: inline-flex;
            align-items: center;
            gap: 6px;
            font-size: 11.5px;
            font-weight: 600;
            color: rgba(255, 232, 163, 0.9);
            background: rgba(20, 22, 28, 0.85);
            border: 1px solid rgba(255, 203, 66, 0.28);
            padding: 4px 12px;
            border-radius: 999px;
            cursor: pointer;
            z-index: 15;
            transition: all 0.25s ease;
        }}
        .lamp-status-pill .dot {{
            width: 7px;
            height: 7px;
            border-radius: 50%;
            background: #ffcb42;
            box-shadow: 0 0 8px #ffcb42;
            transition: all 0.25s ease;
        }}
        .lamp-scene-wrap.lamp-off .lamp-status-pill {{
            color: #848794;
            border-color: rgba(255, 255, 255, 0.12);
        }}
        .lamp-scene-wrap.lamp-off .lamp-status-pill .dot {{
            background: #4b4f5e;
            box-shadow: none;
        }}

        /* Conical Light Beams & Floor Pool */
        .cone-beam {{
            position: absolute; top: 132px; left: 50%; transform: translateX(-50%);
            width: 410px; height: 356px; clip-path: polygon(42% 0%, 58% 0%, 98% 100%, 2% 100%);
            background: linear-gradient(to bottom, rgba(255, 222, 115, 0.65) 0%, rgba(255, 199, 45, 0.35) 30%, rgba(255, 185, 30, 0.16) 65%, transparent 100%);
            filter: blur(12px); pointer-events: none; transition: opacity 0.4s ease; z-index: 2;
        }}
        .cone-beam-core {{
            position: absolute; top: 134px; left: 50%; transform: translateX(-50%);
            width: 300px; height: 336px; clip-path: polygon(44% 0%, 56% 0%, 88% 100%, 12% 100%);
            background: linear-gradient(to bottom, rgba(255, 250, 210, 0.75) 0%, rgba(255, 218, 90, 0.35) 40%, transparent 100%);
            filter: blur(6px); pointer-events: none; transition: opacity 0.4s ease; z-index: 3;
        }}
        .floor-light {{
            position: absolute; bottom: 32px; width: 360px; height: 70px; border-radius: 50%;
            background: radial-gradient(ellipse at center, rgba(255, 215, 75, 0.5) 0%, rgba(255, 195, 40, 0.18) 50%, transparent 80%);
            filter: blur(10px); pointer-events: none; transition: opacity 0.4s ease; z-index: 1;
        }}

        /* Lamp Head, Bulb, Stem, Base */
        .head-finial {{
            position: absolute; top: 72px; width: 14px; height: 10px;
            background: linear-gradient(to right, #1b1c20, #3c3e47, #1b1c20);
            border-radius: 5px 5px 0 0; z-index: 6;
        }}
        .head-shade {{
            position: absolute; top: 80px; width: 165px; height: 54px;
            background: linear-gradient(175deg, #2b2d35 0%, #15161a 75%, #0e0f13 100%);
            border-radius: 90px 90px 6px 6px;
            box-shadow: inset 0 2px 3px rgba(255,255,255,0.22), inset 0 -2px 4px rgba(0,0,0,0.8), 0 8px 24px rgba(0,0,0,0.7);
            border: 1px solid rgba(255,255,255,0.08); overflow: hidden; z-index: 6;
            cursor: pointer;
        }}
        .head-rim {{
            position: absolute; bottom: 0; left: 0; right: 0; height: 8px;
            background: linear-gradient(to right, #453512 0%, #ffeaa7 50%, #453512 100%);
            box-shadow: 0 0 15px 4px rgba(255, 210, 60, 0.85);
            border-radius: 0 0 6px 6px; transition: all 0.35s ease;
        }}
        .head-bulb {{
            position: absolute; top: 124px; width: 44px; height: 20px; border-radius: 50%;
            background: #ffffff; box-shadow: 0 0 20px 8px #ffea79, 0 0 45px 18px rgba(255, 195, 30, 0.75);
            transition: all 0.35s ease; z-index: 5;
        }}
        .lamp-stem {{
            position: absolute; top: 132px; width: 7px; height: 344px;
            background: linear-gradient(to right, #111215, #3a3c46, #16171c);
            box-shadow: inset 1px 0 0 rgba(255,255,255,0.12), 2px 0 8px rgba(0,0,0,0.6);
            border-radius: 3px; z-index: 4;
        }}
        .lamp-foot {{
            position: absolute; bottom: 44px; width: 135px; height: 15px;
            background: linear-gradient(180deg, #373943 0%, #15161a 60%, #0d0e12 100%);
            border-radius: 70px / 12px; border: 1px solid rgba(255,255,255,0.14);
            box-shadow: 0 10px 25px rgba(0,0,0,0.8), inset 0 2px 3px rgba(255,255,255,0.25); z-index: 4;
        }}

        /* Lamp OFF State */
        .lamp-scene-wrap.lamp-off .cone-beam,
        .lamp-scene-wrap.lamp-off .cone-beam-core,
        .lamp-scene-wrap.lamp-off .floor-light {{
            opacity: 0;
        }}
        .lamp-scene-wrap.lamp-off .head-bulb {{
            background: #25272e;
            box-shadow: none;
        }}
        .lamp-scene-wrap.lamp-off .head-rim {{
            background: #1c1d22;
            box-shadow: none;
        }}
        .lamp-scene-wrap.lamp-off .fireflies-layer .lamp-firefly {{
            opacity: 0.12 !important;
            box-shadow: 0 0 3px 1px rgba(255, 215, 64, 0.25);
        }}

        /* Organic Fireflies */
        .fireflies-layer {{ position: absolute; inset: 0; pointer-events: none; overflow: hidden; z-index: 3; }}
        .lamp-firefly {{
            position: absolute; border-radius: 50%; background: #ffe57f;
            box-shadow: 0 0 6px 2px rgba(255, 215, 64, 0.85), 0 0 12px 3px rgba(255, 180, 0, 0.35);
            animation: fireflyFloat var(--dur, 24s) ease-in-out infinite var(--del, 0s);
            transition: opacity 0.4s ease;
        }}
        @keyframes fireflyFloat {{
            0%   {{ transform: translate(0px, 0px) scale(0.75); opacity: 0.25; }}
            33%  {{ transform: translate(var(--dx1), var(--dy1)) scale(1.1); opacity: 0.85; }}
            66%  {{ transform: translate(var(--dx2), var(--dy2)) scale(0.85); opacity: 0.95; }}
            100% {{ transform: translate(0px, 0px) scale(0.75); opacity: 0.25; }}
        }}
        </style>
        </head>
        <body>
            <div class="lamp-scene-wrap" id="lampScene">
                <button type="button" class="lamp-pull-cord" id="pullCord" title="Click to toggle light">
                    <div class="cord-string"></div>
                    <div class="cord-bead"></div>
                    <div class="cord-hint" id="cordHint">Turn Light Off</div>
                </button>
                <div class="cone-beam"></div>
                <div class="cone-beam-core"></div>
                <div class="floor-light"></div>
                <div class="head-finial"></div>
                <div class="head-shade" id="lampShade" title="Click to toggle light"><div class="head-rim"></div></div>
                <div class="head-bulb"></div>
                <div class="lamp-stem"></div>
                <div class="lamp-foot"></div>
                <div class="fireflies-layer">{fireflies_html}</div>
                <div class="lamp-status-pill" id="statusPill"><span class="dot"></span><span id="statusText">Light: ON</span></div>
            </div>
            <script>
                (function() {{
                    const scene = document.getElementById("lampScene");
                    const cord = document.getElementById("pullCord");
                    const shade = document.getElementById("lampShade");
                    const pill = document.getElementById("statusPill");
                    const hint = document.getElementById("cordHint");
                    const statusText = document.getElementById("statusText");

                    function toggleLamp() {{
                        cord.classList.add("pulling");
                        setTimeout(() => cord.classList.remove("pulling"), 190);
                        const isOff = scene.classList.toggle("lamp-off");
                        hint.textContent = isOff ? "Turn Light On" : "Turn Light Off";
                        statusText.textContent = isOff ? "Light: OFF" : "Light: ON";
                    }}

                    cord.addEventListener("click", toggleLamp);
                    shade.addEventListener("click", toggleLamp);
                    pill.addEventListener("click", toggleLamp);
                }})();
            </script>
        </body>
        </html>
        """
        components.html(lamp_component_html, height=540, scrolling=False)

    with col_login:
        st.markdown(
            """
            <div class="login-card-header">
                <h2>DV Analytics Portal</h2>
                <p>Sign in to send workshop certificates automatically</p>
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
            <div class="lamp-card-footer">
                <span>DV Analytics · <span class="author">Automated Certificate Suite</span></span>
            </div>
            """,
            unsafe_allow_html=True,
        )

    return st.session_state.get("logged_in", False)


if not st.session_state.get("logged_in", False):
    login()
    st.stop()


# ---------------------------------------------------------------------------
# Main App Theme (Dark Glassmorphism)
# ---------------------------------------------------------------------------
NAVY = "#0B1B4D"
NAVY_DEEP = "#03143f"
RED = "#EF233C"
ACCENT = "#3b8cff"
ACCENT_2 = "#a832ff"
BORDER = "rgba(255,255,255,.14)"
MUTED = "rgba(232,238,255,.70)"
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
        .stApp, .stApp p, .stApp span, .stApp label, .stApp li,
        .stApp .stMarkdown, .stApp .stCaption, [data-testid="stCaptionContainer"] {{ color: {TEXT}; }}
        .stApp h1, .stApp h2, .stApp h3, .stApp h4 {{ color: #ffffff; }}

        .dv-hero {{
            position: relative; overflow: hidden;
            background: radial-gradient(130% 180% at 0% 0%, {ACCENT_2}3d 0%, transparent 45%),
                        radial-gradient(120% 160% at 100% 100%, {RED}26 0%, transparent 40%),
                        linear-gradient(145deg, rgba(255,255,255,.10), rgba(255,255,255,.03));
            padding: 24px 30px; border-radius: 20px; margin-bottom: 22px;
            display: flex; align-items: center; justify-content: space-between; gap: 18px;
            box-shadow: 0 20px 45px -18px rgba(0,0,0,.55), inset 0 1px 0 rgba(255,255,255,.08);
            border: 1px solid rgba(255,255,255,.14); backdrop-filter: blur(18px);
        }}
        .dv-hero-left {{ display: flex; align-items: center; gap: 16px; }}
        .dv-hero .mark {{
            width: 50px; height: 50px; border-radius: 14px; flex-shrink: 0;
            background: linear-gradient(135deg, {RED}, #ff7a7a);
            display: flex; align-items: center; justify-content: center;
            color: white; font-weight: 800; font-size: 19px; font-family: 'Poppins', sans-serif;
            box-shadow: 0 8px 20px -4px {RED}aa;
        }}
        .dv-hero h1 {{ color: white; font-size: 22px; margin: 0; font-family: 'Poppins', sans-serif; font-weight: 700; }}
        .dv-hero p {{ color: #B7C2F5; font-size: 13px; margin: 3px 0 0; }}
        .dv-hero-pill {{
            display: flex; align-items: center; gap: 8px; color: #EAF0FF; font-size: 12.5px;
            font-weight: 600; padding: 8px 14px; border-radius: 999px;
            background: rgba(255,255,255,.08); border: 1px solid rgba(255,255,255,.14); white-space: nowrap;
        }}
        .dv-hero-pill .dot {{ width: 7px; height: 7px; border-radius: 50%; background: #34d399; box-shadow: 0 0 0 3px rgba(52,211,153,.25); }}

        .dv-card {{
            background: linear-gradient(145deg, rgba(255,255,255,.09), rgba(255,255,255,.035));
            border: 1px solid {BORDER}; border-radius: 18px;
            padding: 20px 24px; margin-bottom: 18px;
            box-shadow: 0 18px 45px -22px rgba(0,0,0,.55), inset 0 1px 0 rgba(255,255,255,.06);
            backdrop-filter: blur(18px);
        }}
        .dv-section-title {{
            font-family: 'Poppins', sans-serif; font-weight: 700; font-size: 16.5px;
            color: #ffffff; margin-bottom: 2px; display: flex; align-items: center; gap: 8px;
        }}
        .dv-section-title:before {{
            content: ""; display: inline-block; width: 6px; height: 18px; border-radius: 4px;
            background: linear-gradient(180deg, {ACCENT}, {RED});
        }}
        .dv-section-sub {{ color: {MUTED}; font-size: 12.5px; margin: 4px 0 14px 14px; }}

        .dv-auto-banner {{
            background: linear-gradient(135deg, rgba(52,211,153,.14), rgba(59,140,255,.12));
            border: 1px solid rgba(52,211,153,.34); border-radius: 12px;
            padding: 12px 16px; margin-top: 8px; font-size: 13px; color: #EAF0FF;
        }}
        .dv-email-preview-box {{
            background: rgba(12, 18, 42, 0.72); border: 1px solid rgba(255,255,255,.16);
            border-radius: 14px; padding: 16px 18px; font-size: 13px; line-height: 1.58;
            color: #E5ECFF;
        }}
        .dv-email-meta {{
            border-bottom: 1px solid rgba(255,255,255,.12); padding-bottom: 10px; margin-bottom: 12px;
            font-size: 12.5px; color: #BFD0FF;
        }}
        .dv-email-meta strong {{ color: #ffffff; }}

        div[data-testid="stTabs"] div[data-baseweb="tab-list"] {{
            gap: 8px; background: rgba(255,255,255,.05); padding: 6px; border-radius: 14px;
            border: 1px solid {BORDER}; margin-bottom: 14px;
        }}
        div[data-testid="stTabs"] button[data-baseweb="tab"] {{
            font-family: 'Poppins', sans-serif; font-weight: 600; font-size: 14px;
            color: {MUTED}; padding: 10px 22px; border-radius: 10px;
        }}
        div[data-testid="stTabs"] button[aria-selected="true"] {{
            color: white !important;
            background: linear-gradient(135deg, #096dff 0%, #7140ff 55%, #a82cff 100%);
            box-shadow: 0 6px 18px -6px rgba(120,80,255,.55);
        }}
        div[data-testid="stTabs"] button[aria-selected="true"] p {{ color: white !important; }}
        div[data-testid="stTabs"] div[data-baseweb="tab-highlight"],
        div[data-testid="stTabs"] div[data-baseweb="tab-border"] {{ display: none; }}

        div[data-testid="stMetric"] {{
            background: linear-gradient(145deg, rgba(255,255,255,.09), rgba(255,255,255,.03));
            border: 1px solid {BORDER}; border-radius: 14px; padding: 14px 16px;
            border-top: 3px solid {ACCENT};
        }}
        div[data-testid="stMetricLabel"] {{ color: {MUTED} !important; font-weight: 600; font-size: 12px; text-transform: uppercase; }}
        div[data-testid="stMetricValue"] {{ color: #ffffff !important; font-family: 'Poppins', sans-serif; font-weight: 700; }}

        .stButton>button {{
            background: linear-gradient(135deg, #096dff 0%, #7140ff 55%, #a82cff 100%);
            color: white; border-radius: 12px; font-weight: 700; border: none;
            padding: 0.68em 1.4em; font-family: 'Poppins', sans-serif; font-size: 14px;
            box-shadow: 0 10px 26px -8px rgba(62,78,255,.45); transition: all .2s ease;
        }}
        .stButton>button:hover {{ transform: translateY(-2px); box-shadow: 0 14px 32px -10px rgba(120,80,255,.6); color: white; }}
        .stButton>button[kind="primary"] {{
            background: linear-gradient(135deg, #10b981 0%, #059669 50%, #047857 100%) !important;
            box-shadow: 0 10px 28px -8px rgba(16,185,129,.55) !important;
            font-size: 15.5px !important; padding: 0.8em 1.6em !important;
        }}
        .stButton>button:disabled {{ background: rgba(255,255,255,.08) !important; color: rgba(234,240,255,.35) !important; box-shadow: none !important; transform: none !important; }}
        .stDownloadButton>button {{
            background: rgba(255,255,255,.06); color: #EAF0FF; border: 1.5px solid rgba(255,255,255,.22);
            border-radius: 12px; font-weight: 600; font-family: 'Poppins', sans-serif; font-size: 13px;
        }}
        .stDownloadButton>button:hover {{ border-color: {ACCENT}; color: {ACCENT}; }}

        .dv-badge {{ display: inline-block; padding: 4px 12px; border-radius: 999px; font-size: 12px; font-weight: 700; font-family: 'Poppins', sans-serif; }}
        .dv-badge-ok {{ background: rgba(52,211,153,.16); color: #34d399; border: 1px solid rgba(52,211,153,.32); }}
        .dv-badge-warn {{ background: rgba(239,35,60,.16); color: #ff8398; border: 1px solid rgba(239,35,60,.32); }}

        [data-testid="stFileUploaderDropzone"] {{
            background: linear-gradient(180deg, rgba(255,255,255,.05), rgba(255,255,255,.02)) !important;
            border: 1.5px dashed rgba(255,255,255,.28) !important; border-radius: 14px !important;
        }}
        [data-testid="stFileUploaderDropzone"] * {{ color: {TEXT} !important; }}
        [data-testid="stFileUploaderDropzone"] button {{ background: rgba(255,255,255,.08) !important; border: 1px solid rgba(255,255,255,.22) !important; }}

        .stTextInput > div > div, .stTextArea > div > div {{
            background: rgba(255,255,255,.05) !important; border: 1px solid rgba(255,255,255,.16) !important; border-radius: 12px !important;
        }}
        .stTextInput input, .stTextArea textarea {{ color: #ffffff !important; }}
        [data-testid="stExpander"],
        details[data-testid="stExpander"] {{
            background: rgba(14, 26, 66, 0.78) !important;
            border: 1px solid {BORDER} !important;
            border-radius: 12px !important;
            overflow: hidden;
        }}
        details[data-testid="stExpander"] summary,
        details[data-testid="stExpander"] summary:hover,
        details[data-testid="stExpander"][open] summary {{
            background: rgba(18, 33, 82, 0.92) !important;
            color: {TEXT} !important;
            font-weight: 600 !important;
        }}
        details[data-testid="stExpander"] summary * {{
            color: {TEXT} !important;
        }}
        [data-testid="stAlert"],
        [data-testid="stAlertContainer"],
        div[data-testid="stAlert"],
        div[data-testid="stAlert"] > div,
        [data-baseweb="notification"] {{
            background: rgba(14, 26, 66, 0.88) !important;
            background-color: rgba(14, 26, 66, 0.88) !important;
            border: 1px solid rgba(115, 162, 255, 0.35) !important;
            border-radius: 12px !important;
            color: {TEXT} !important;
        }}
        [data-testid="stAlert"] *,
        [data-testid="stAlertContainer"] *,
        [data-baseweb="notification"] * {{
            color: {TEXT} !important;
        }}
        section[data-testid="stSidebar"] {{ background: linear-gradient(180deg, {NAVY_DEEP}, {NAVY}) !important; border-right: 1px solid rgba(255,255,255,.08); }}
        section[data-testid="stSidebar"] * {{ color: #EAF0FF !important; }}
    </style>

    <div class="dv-hero">
        <div class="dv-hero-left">
            <div class="mark">DV</div>
            <div>
                <h1>Workshop Certificate Automation</h1>
                <p>① Upload → ② Preview → ③ Send → ④ Dashboard</p>
            </div>
        </div>
        <div class="dv-hero-pill"><span class="dot"></span> Full Auto Mode</div>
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
# Session state initialization
# ---------------------------------------------------------------------------
env_email = get_secret("SMTP_EMAIL", "md.sajid@dvdataanalytics.com")
raw_env_host = get_secret("SMTP_HOST", "").strip()
env_sender_name = get_secret("SMTP_SENDER_NAME", "DV Data & Analytics Team")
env_has_graph = bool(
    get_secret("MS_TENANT_ID") and get_secret("MS_CLIENT_ID") and get_secret("MS_CLIENT_SECRET")
)

if env_has_graph:
    default_provider = "Microsoft Graph API (Office 365 OAuth)"
    env_host = raw_env_host or "smtp.office365.com"
elif raw_env_host:
    env_host = raw_env_host
    host_l = raw_env_host.lower()
    if "gmail" in host_l:
        default_provider = "Gmail (SMTP)"
    elif any(k in host_l for k in ("office365", "outlook", "hotmail", "live.com")):
        default_provider = "Outlook / Office 365 (SMTP)"
    else:
        default_provider = "Custom SMTP"
elif env_email.lower().endswith("@gmail.com"):
    default_provider = "Gmail (SMTP)"
    env_host = "smtp.gmail.com"
else:
    default_provider = "Outlook / Office 365 (SMTP)"
    env_host = "smtp.office365.com"

defaults = {
    "records": [],
    "column_map": {},
    "source_filename": "",
    "cert_paths": {},
    "results": [],
    "last_batch_id": None,
    "last_send_banner": "",
    "selected_workshop": WORKSHOP_KEYS[0],  # POWER BI
    "workshop_date_obj": date.today(),
    "use_excel_workshop_col": False,
    "use_excel_date_col": False,
    # Optional advanced overrides (unused in normal 1-click flow)
    "name_color_hex": "#050374",
    "name_font_scale": 1.0,
    "trainer_name": "",
    "org_head_name": "",
    "custom_template_path": None,
    "custom_template_fingerprint": None,
    "custom_font_size": 60,
    "custom_y_pos_pct": 50,
    "use_custom_email": False,
    "custom_email_subject": WORKSHOP_PRESETS[WORKSHOP_KEYS[0]]["subject"],
    "custom_email_body": WORKSHOP_PRESETS[WORKSHOP_KEYS[0]]["body"],
    # Email provider settings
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


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------
def get_selected_date_str() -> str:
    d = st.session_state.get("workshop_date_obj", date.today())
    if isinstance(d, (date, datetime)):
        return d.strftime("%d-%m-%Y")
    return str(d)


def hex_to_rgb(hex_str: str) -> tuple:
    h = hex_str.lstrip("#")
    return tuple(int(h[i:i + 2], 16) for i in (0, 2, 4))


def resolve_record_workshop(rec: dict) -> str:
    fallback_ws = st.session_state.get("selected_workshop", WORKSHOP_KEYS[0])
    if st.session_state.get("use_excel_workshop_col", False):
        raw_ws = str(rec.get("Workshop", "")).strip()
        if raw_ws:
            detected = detect_workshop_key(raw_ws)
            if detected:
                return detected
    return fallback_ws


def resolve_record_date(rec: dict) -> str:
    if st.session_state.get("use_excel_date_col", False):
        raw_d = str(rec.get("Date", "")).strip()
        if raw_d:
            return raw_d
    return get_selected_date_str()


def get_email_for_record(rec: dict) -> tuple[str, str, str, str]:
    """Return (workshop_key, date_str, subject, body) automatically for a participant."""
    ws_key = resolve_record_workshop(rec)
    date_str = resolve_record_date(rec)
    if st.session_state.get("use_custom_email", False):
        subj, body = render_workshop_email(
            ws_key,
            name=rec["Name"],
            email=rec.get("Email ID", ""),
            mobile=rec.get("Mobile Number", ""),
            date_str=date_str,
            custom_subject=st.session_state.custom_email_subject,
            custom_body=st.session_state.custom_email_body,
        )
    else:
        subj, body = render_workshop_email(
            ws_key,
            name=rec["Name"],
            email=rec.get("Email ID", ""),
            mobile=rec.get("Mobile Number", ""),
            date_str=date_str,
        )
    return ws_key, date_str, subj, body


def render_preview_image_for_record(rec: dict):
    """Render live preview PIL image for one participant (built-in official template or custom override)."""
    ws_key = resolve_record_workshop(rec)
    date_str = resolve_record_date(rec)
    custom_path = st.session_state.get("custom_template_path")
    name_color = hex_to_rgb(st.session_state.get("name_color_hex", "#050374"))

    if custom_path and os.path.exists(custom_path):
        tpl_img = load_template_as_image(custom_path)
        return render_certificate_image(
            tpl_img,
            rec["Name"],
            font_path=None,
            font_size=st.session_state.custom_font_size,
            text_color=name_color,
            y_position_pct=st.session_state.custom_y_pos_pct / 100.0,
        )

    return render_dv_workshop_certificate(
        name=rec["Name"],
        workshop_key=ws_key,
        workshop_date=date_str,
        name_color=name_color,
        name_font_scale=st.session_state.get("name_font_scale", 1.0),
        trainer_name=st.session_state.get("trainer_name", ""),
        org_head_name=st.session_state.get("org_head_name", ""),
    )


def generate_one_certificate_for_record(rec: dict, used_names: dict) -> str:
    """Generate and save a single PDF certificate for `rec`."""
    ws_key = resolve_record_workshop(rec)
    date_str = resolve_record_date(rec)
    custom_path = st.session_state.get("custom_template_path")
    name_color = hex_to_rgb(st.session_state.get("name_color_hex", "#050374"))

    if custom_path and os.path.exists(custom_path):
        tpl_img = load_template_as_image(custom_path)
        file_tag = get_workshop_preset(ws_key)["file_tag"]
        return generate_certificate(
            tpl_img,
            rec["Name"],
            CERT_DIR,
            font_path=None,
            font_size=st.session_state.custom_font_size,
            text_color=name_color,
            y_position_pct=st.session_state.custom_y_pos_pct / 100.0,
            used_names=used_names,
            filename_tag=file_tag,
        )

    return generate_dv_workshop_certificate(
        name=rec["Name"],
        workshop_key=ws_key,
        workshop_date=date_str,
        output_dir=CERT_DIR,
        used_names=used_names,
        name_color=name_color,
        name_font_scale=st.session_state.get("name_font_scale", 1.0),
        trainer_name=st.session_state.get("trainer_name", ""),
        org_head_name=st.session_state.get("org_head_name", ""),
    )


def get_smtp_config() -> SMTPConfig:
    provider = st.session_state.get("smtp_provider", default_provider)
    email = st.session_state.get("smtp_email", "").strip()
    password = st.session_state.get("smtp_password", "")
    sender_name = st.session_state.get("smtp_sender_name", "DV Data & Analytics Team").strip() or "DV Data & Analytics Team"
    configured_port = int(st.session_state.get("smtp_port", 587) or 587)

    if "Outlook" in provider:
        host = "smtp.office365.com"
        port = configured_port if configured_port in (587, 465) else 587
    elif "Gmail" in provider:
        host = "smtp.gmail.com"
        raw_env_port = get_secret("SMTP_PORT", "").strip()
        if raw_env_port in ("465", "587"):
            port = int(raw_env_port)
        else:
            port = 465
    else:
        host = st.session_state.get("smtp_host", "smtp.office365.com")
        port = configured_port

    return SMTPConfig(host=host, port=port, username=email, password=password, sender_name=sender_name)


def get_graph_config() -> GraphConfig:
    return GraphConfig(
        tenant_id=st.session_state.get("ms_tenant_id", "").strip(),
        client_id=st.session_state.get("ms_client_id", "").strip(),
        client_secret=st.session_state.get("ms_client_secret", "").strip(),
        sender_email=st.session_state.get("ms_sender_email", "").strip() or st.session_state.get("smtp_email", "").strip(),
    )


def is_email_configured() -> bool:
    if st.session_state.get("smtp_provider", default_provider) == "Microsoft Graph API (Office 365 OAuth)":
        return get_graph_config().is_configured()
    return get_smtp_config().is_configured()


def get_email_sender():
    if st.session_state.get("smtp_provider", default_provider) == "Microsoft Graph API (Office 365 OAuth)":
        return MSGraphSender(get_graph_config())
    return EmailSender(get_smtp_config())


def _build_sample_excel_bytes() -> bytes:
    sample_rows = [
        {"Name": "Aarav Sharma", "Mobile Number": "9876543210", "Email ID": "aarav.sharma@example.com"},
        {"Name": "Ananya Patel", "Mobile Number": "9812345678", "Email ID": "ananya.patel@example.com"},
        {"Name": "Rohan Verma", "Mobile Number": "9823456789", "Email ID": "rohan.verma@example.com"},
        {"Name": "Priya Nair", "Mobile Number": "9834567890", "Email ID": "priya.nair@example.com"},
    ]
    buf = io.BytesIO()
    pd.DataFrame(sample_rows).to_excel(buf, index=False)
    return buf.getvalue()


def _build_zip_bytes(cert_paths: dict) -> bytes:
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        for path in cert_paths.values():
            if path and os.path.exists(path):
                zf.write(path, arcname=os.path.basename(path))
    return buf.getvalue()


def _df_to_excel_bytes(df: pd.DataFrame) -> bytes:
    buf = io.BytesIO()
    df.to_excel(buf, index=False)
    return buf.getvalue()


def _run_full_generate_and_send(records: list, indices_to_send: list, existing_results: list = None, batch_id: str = None):
    """
    1-Click Engine: automatically generates missing PDF certificates, sends
    personalized emails with PDF attachments, updates live progress, exports
    Excel reports, and records the batch in persistent Dashboard history.
    """
    progress = st.progress(0, text="Connecting to email service...")
    sender = get_email_sender()
    connect_error = ""
    try:
        sender.connect()
    except Exception as e:
        connect_error = str(e)
        st.error(f"Could not connect to email service: {e}")
        sender = None

    results_by_idx = {}
    if existing_results and len(existing_results) == len(records):
        for idx, r in enumerate(existing_results):
            results_by_idx[idx] = dict(r)

    cert_paths = dict(st.session_state.get("cert_paths", {})) if existing_results else {}
    used_names = {}
    total_steps = max(len(indices_to_send), 1)

    for step_num, i in enumerate(indices_to_send, start=1):
        rec = records[i]
        name = rec["Name"]
        mobile = rec.get("Mobile Number", "")
        email = rec.get("Email ID", "")
        ws_key, date_str, rendered_subject, rendered_body = get_email_for_record(rec)

        progress.progress(
            (step_num - 0.5) / total_steps,
            text=f"Generating certificate & sending ({step_num}/{total_steps}) — {name}",
        )

        # 1. Generate certificate automatically if not already generated for this index
        cert_path = cert_paths.get(i)
        cert_err = ""
        if not cert_path or not os.path.exists(cert_path):
            try:
                cert_path = generate_one_certificate_for_record(rec, used_names)
                cert_paths[i] = cert_path
            except Exception as e:
                cert_path = None
                cert_paths[i] = None
                cert_err = f"Certificate generation failed: {e}"
                log_event(email, "CERT_GENERATION_FAILED", str(e))

        row = {
            "Name": name,
            "Mobile Number": mobile,
            "Email ID": email,
            "Workshop": get_workshop_preset(ws_key)["short_label"],
            "Workshop Date": date_str,
            "Certificate Generated": "Yes" if cert_path else "No",
            "Email Sent": "No",
            "Sent Date & Time": "",
            "Error Message": "",
        }

        # 2. Validate & send email automatically
        if not cert_path:
            row["Error Message"] = cert_err or "Certificate not generated"
        elif not is_valid_email(email):
            row["Error Message"] = "Invalid email address"
            log_event(email, "FAILED", "Invalid email address")
        elif sender is None:
            row["Error Message"] = connect_error or "Email connection unavailable"
        else:
            try:
                sender.send(email, rendered_subject, rendered_body, cert_path)
                row["Email Sent"] = "Yes"
                row["Sent Date & Time"] = now_str()
                log_event(email, f"SENT ({ws_key})")
            except Exception as e:
                row["Error Message"] = str(e)
                log_event(email, f"FAILED ({ws_key})", str(e))

        results_by_idx[i] = row
        progress.progress(step_num / total_steps, text=f"Processed {step_num} of {total_steps} — {name}")

    if sender is not None:
        sender.close()

    results = [results_by_idx[i] for i in sorted(results_by_idx.keys())]
    st.session_state.cert_paths = cert_paths
    st.session_state.results = results
    progress.empty()

    # Persist Excel reports & JSON batch history for Dashboard
    report_df = build_report_dataframe(results)
    report_df.to_excel(REPORT_PATH, index=False)
    errors_df = report_df[report_df["Error Message"] != ""]
    errors_df.to_excel(ERROR_REPORT_PATH, index=False)

    preset_label = get_workshop_preset(st.session_state.selected_workshop)["short_label"]
    entry = save_batch_history(
        workshop=preset_label,
        workshop_date=get_selected_date_str(),
        results=results,
        source_file=st.session_state.get("source_filename", ""),
        batch_id=batch_id,
    )
    st.session_state.last_batch_id = entry["batch_id"]
    return results


# ---------------------------------------------------------------------------
# Sidebar — One-Time Email Account Setup
# ---------------------------------------------------------------------------
with st.sidebar:
    st.markdown("#### ✉️ Sender Email Setup")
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
        st.markdown('<span class="dv-badge dv-badge-warn">● Setup Required Once</span>', unsafe_allow_html=True)

    st.caption(
        f"🎯 Workshop: **{get_workshop_preset(st.session_state.selected_workshop)['short_label']}**\n\n"
        f"📅 Date: **{get_selected_date_str()}**"
    )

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
            st.session_state.ms_tenant_id = st.text_input("Tenant ID", value=st.session_state.ms_tenant_id, key="ui_ms_tenant")
            st.session_state.ms_client_id = st.text_input("Client ID", value=st.session_state.ms_client_id, key="ui_ms_client")
            st.session_state.ms_client_secret = st.text_input("Client Secret", value=st.session_state.ms_client_secret, type="password", key="ui_ms_secret")
            st.session_state.ms_sender_email = st.text_input("Sender Email", value=st.session_state.ms_sender_email, placeholder="md.sajid@dvdataanalytics.com", key="ui_ms_sender")
        else:
            st.session_state.smtp_email = st.text_input("Sender Email", value=st.session_state.smtp_email, placeholder="md.sajid@dvdataanalytics.com", key="ui_smtp_email")
            st.session_state.smtp_password = st.text_input("Password / App Password", value=st.session_state.smtp_password, type="password", key="ui_smtp_password")
            st.session_state.smtp_sender_name = st.text_input("Sender Name", value=st.session_state.smtp_sender_name, key="ui_smtp_sender_name")
            if selected_provider == "Custom SMTP":
                st.session_state.smtp_host = st.text_input("SMTP Host", value=st.session_state.smtp_host, key="ui_smtp_host")
                st.session_state.smtp_port = st.number_input("SMTP Port", value=st.session_state.smtp_port, min_value=1, max_value=65535, key="ui_smtp_port")

        sb1, sb2 = st.columns(2)
        with sb1:
            if st.button("🔌 Test", key="btn_test_conn", use_container_width=True, disabled=not is_email_configured()):
                try:
                    msg = get_email_sender().test_connection()
                    st.success(f"✅ {msg}")
                except Exception as e:
                    st.error(f"❌ {e}")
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
                    st.success("✅ Saved! Auto-loads next time.")
                except Exception as e:
                    st.error(f"❌ {e}")

    st.divider()
    if st.button("🔓 Logout", use_container_width=True):
        st.session_state["logged_in"] = False
        st.rerun()
    st.caption("DV Analytics · Fully Automated Suite")


# ---------------------------------------------------------------------------
# Main 4-Tab Automated Workspace (Separate Upload, Preview, Send & Dashboard)
# ---------------------------------------------------------------------------
tab_upload, tab_preview, tab_send, tab_dash = st.tabs(
    ["①  Upload", "②  Preview", "③  Send", "④  Dashboard"]
)


def _get_preview_context():
    """Return (records, sample_rec, prev_ws, prev_date, prev_subj, prev_body, expected_pdf_name)."""
    records = st.session_state.records
    if records:
        if len(records) > 1:
            preview_idx = st.selectbox(
                "Preview participant",
                options=list(range(len(records))),
                format_func=lambda idx: f"#{idx + 1} — {records[idx]['Name']} ({records[idx].get('Email ID', 'no email')})",
                key="ui_preview_participant_idx",
            )
        else:
            preview_idx = 0
        sample_rec = records[preview_idx]
    else:
        sample_rec = {
            "Name": "Aarav Sharma",
            "Email ID": "aarav.sharma@example.com",
            "Mobile Number": "9876543210",
        }
    prev_ws, prev_date, prev_subj, prev_body = get_email_for_record(sample_rec)
    prev_preset = get_workshop_preset(prev_ws)
    expected_pdf_name = f"{sanitize_filename(sample_rec['Name'])}_{sanitize_filename(prev_preset['file_tag'])}_Certificate.pdf"
    return records, sample_rec, prev_ws, prev_date, prev_subj, prev_body, expected_pdf_name


# ===========================================================================
# TAB 1 — Upload (Select Workshop, Date & Excel Sheet)
# ===========================================================================
with tab_upload:
    card_start(
        "Step 1 · Select Workshop & Date",
        "Certificate design, workshop highlights, and official DV Analytics email body load automatically.",
    )
    s1_col1, s1_col2 = st.columns([2.2, 1])
    with s1_col1:
        chosen_ws = st.selectbox(
            "Workshop",
            WORKSHOP_KEYS,
            index=WORKSHOP_KEYS.index(st.session_state.selected_workshop),
            format_func=lambda k: f"{WORKSHOP_PRESETS[k]['short_label']} — {WORKSHOP_PRESETS[k]['title']}",
            key="ui_selected_workshop",
        )
        st.session_state.selected_workshop = chosen_ws

    with s1_col2:
        chosen_date = st.date_input(
            "Workshop Date",
            value=st.session_state.workshop_date_obj,
            format="DD/MM/YYYY",
            key="ui_workshop_date_picker",
        )
        st.session_state.workshop_date_obj = chosen_date

    active_preset = get_workshop_preset(st.session_state.selected_workshop)
    st.markdown(
        f"""
        <div class="dv-auto-banner">
            <strong>✅ Ready Automatically:</strong>
            Official <strong>{active_preset['certificate_title']}</strong> certificate template
            (<code>Held on ({get_selected_date_str()}) at DV Analytics</code>)
            &amp; pre-written <strong>{active_preset['title']}</strong> email loaded — no template upload or copy-paste needed!
        </div>
        """,
        unsafe_allow_html=True,
    )
    card_end()

    card_start(
        "Step 2 · Upload Participant Excel Sheet",
        "Required columns: Name and Email ID (Mobile Number is optional). Supports .xlsx and .csv.",
    )
    up_col, dl_col = st.columns([3.2, 1])
    with up_col:
        uploaded_file = st.file_uploader(
            "Upload Excel or CSV file",
            type=["xlsx", "xls", "csv"],
            label_visibility="collapsed",
            key="ui_excel_uploader",
        )
    with dl_col:
        st.download_button(
            "⬇️ Sample Excel",
            data=_build_sample_excel_bytes(),
            file_name="DV_Workshop_Sample_List.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )

    if uploaded_file is not None:
        try:
            if uploaded_file.name.lower().endswith(".csv"):
                df = pd.read_csv(uploaded_file)
            else:
                df = pd.read_excel(uploaded_file)

            is_valid, col_map, missing = validate_excel_columns(df)
            if not is_valid:
                st.error(f"Missing required column(s): {', '.join(missing)}. Please make sure your sheet has Name and Email columns.")
            else:
                records = normalize_records(df, col_map)
                file_sig = f"{uploaded_file.name}:{uploaded_file.size}"
                if st.session_state.get("uploaded_file_sig") != file_sig:
                    st.session_state.uploaded_file_sig = file_sig
                    st.session_state.cert_paths = {}
                    st.session_state.results = []
                    st.session_state.last_send_banner = ""
                    st.session_state.last_batch_id = None

                st.session_state.records = records
                st.session_state.column_map = col_map
                st.session_state.source_filename = uploaded_file.name

                valid_email_count = sum(1 for r in records if is_valid_email(r.get("Email ID", "")))
                invalid_email_count = len(records) - valid_email_count

                badge_html = (
                    f'<span class="dv-badge dv-badge-ok">✓ {len(records)} participants loaded</span> '
                    f'<span class="dv-badge dv-badge-ok">✉️ {valid_email_count} valid emails</span>'
                )
                if invalid_email_count:
                    badge_html += f' <span class="dv-badge dv-badge-warn">⚠️ {invalid_email_count} invalid email(s)</span>'
                st.markdown(badge_html, unsafe_allow_html=True)

                opt_cols = st.columns(2)
                if "Workshop" in col_map:
                    with opt_cols[0]:
                        st.session_state.use_excel_workshop_col = st.checkbox(
                            f"Use per-row Workshop from Excel column `{col_map['Workshop']}`",
                            value=st.session_state.use_excel_workshop_col,
                            help="Leave unchecked to send the selected workshop above to everyone.",
                        )
                if "Date" in col_map:
                    with opt_cols[1]:
                        st.session_state.use_excel_date_col = st.checkbox(
                            f"Use per-row Date from Excel column `{col_map['Date']}`",
                            value=st.session_state.use_excel_date_col,
                            help="Leave unchecked to use the Date picked in Step 1 for everyone.",
                        )

                with st.expander(f"📋 View uploaded participant list ({len(records)} rows)", expanded=False):
                    st.dataframe(pd.DataFrame(records), use_container_width=True, height=220)
        except Exception as e:
            st.error(f"Could not read file: {e}")

    with st.expander("⚙️ Advanced Customization (Optional — Signatory Names, Email Text, or Custom Template)", expanded=False):
        adv_c1, adv_c2 = st.columns(2)
        with adv_c1:
            st.session_state.trainer_name = st.text_input(
                "Lead Instructor Name (optional)",
                value=st.session_state.trainer_name,
                placeholder="Leave blank for 'Lead Instructor / DV Analytics'",
            )
            st.session_state.name_color_hex = st.color_picker("Student Name Color", value=st.session_state.name_color_hex)
        with adv_c2:
            st.session_state.org_head_name = st.text_input(
                "Director Name (optional)",
                value=st.session_state.org_head_name,
                placeholder="Leave blank for 'Director, DV Analytics'",
            )
            st.session_state.name_font_scale = st.slider(
                "Student Name Size Scale", 0.75, 1.25, float(st.session_state.name_font_scale), 0.05
            )

        st.divider()
        st.session_state.use_custom_email = st.checkbox(
            "Override official DV Analytics email text",
            value=st.session_state.use_custom_email,
        )
        if st.session_state.use_custom_email:
            st.caption("Placeholders: `{{Name}}` · `{{Workshop}}` · `{{Date}}`")
            st.session_state.custom_email_subject = st.text_input("Custom Subject", value=st.session_state.custom_email_subject)
            st.session_state.custom_email_body = st.text_area("Custom Body", value=st.session_state.custom_email_body, height=200)

        st.divider()
        st.caption("Optional: Upload a custom PNG/JPG/PDF template to override the built-in DV Analytics certificate:")
        custom_tpl = st.file_uploader("Custom template override", type=["png", "jpg", "jpeg", "pdf"], key="ui_custom_tpl")
        if custom_tpl is not None:
            cpath = os.path.join(OUTPUT_DIR, f"custom_template{os.path.splitext(custom_tpl.name)[1]}")
            with open(cpath, "wb") as f:
                f.write(custom_tpl.getbuffer())
            fp = (custom_tpl.name, custom_tpl.size)
            if fp != st.session_state.custom_template_fingerprint:
                st.session_state.custom_template_fingerprint = fp
                timg = load_template_as_image(cpath)
                sy = suggest_name_position(timg)
                ssize, scolor = suggest_text_style(timg, sy)
                st.session_state.custom_y_pos_pct = int(round(sy * 100))
                st.session_state.custom_font_size = ssize
                st.session_state.name_color_hex = "#%02x%02x%02x" % scolor
            st.session_state.custom_template_path = cpath
            tc_a, tc_b = st.columns(2)
            with tc_a:
                st.session_state.custom_font_size = st.slider("Custom Template Font Size", 20, 260, st.session_state.custom_font_size)
            with tc_b:
                st.session_state.custom_y_pos_pct = st.slider("Custom Template Vertical Position (%)", 0, 100, st.session_state.custom_y_pos_pct)
        elif st.session_state.custom_template_path:
            if st.button("↺ Switch Back to Built-in Official DV Analytics Template"):
                st.session_state.custom_template_path = None
                st.session_state.custom_template_fingerprint = None
                st.session_state.name_color_hex = "#050374"
                st.rerun()

    st.info("👉 Next: Click **② Preview** above to inspect your certificate and email before sending.")
    card_end()


# ===========================================================================
# TAB 2 — Dedicated Preview (Certificate + Email)
# ===========================================================================
with tab_preview:
    card_start(
        "Certificate & Email Preview",
        "Inspect the exact PDF certificate and personalized email each participant will receive.",
    )
    records, sample_rec, prev_ws, prev_date, prev_subj, prev_body, expected_pdf_name = _get_preview_context()
    prev_preset = get_workshop_preset(prev_ws)

    if not records:
        st.info("👆 Upload your Excel sheet in **① Upload** to preview real participants. Showing live sample preview below:")

    col_cert, col_email = st.columns([1.25, 1], gap="large")
    with col_cert:
        st.markdown("**🎓 Certificate Preview (exact PDF that will be attached)**")
        preview_img = render_preview_image_for_record(sample_rec)
        st.image(
            preview_img,
            caption=f"{sample_rec['Name']} · {prev_preset['short_label']} · Held on ({prev_date})",
            use_container_width=True,
        )

    with col_email:
        st.markdown("**✉️ Automatic Email Preview (zero copy-paste)**")
        safe_body_html = prev_body.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;").replace("\n", "<br/>")
        st.markdown(
            f"""
            <div class="dv-email-preview-box">
                <div class="dv-email-meta">
                    <div><strong>To:</strong> {sample_rec.get('Email ID', '—')}</div>
                    <div><strong>Subject:</strong> {prev_subj}</div>
                    <div><strong>Attachment:</strong> 📎 <code>{expected_pdf_name}</code></div>
                </div>
                <div>{safe_body_html}</div>
            </div>
            """,
            unsafe_allow_html=True,
        )

    st.markdown("<div style='height:10px;'></div>", unsafe_allow_html=True)
    st.success("Looks good? Click **③ Send** above to generate & email certificates.")
    card_end()


# ===========================================================================
# TAB 3 — Dedicated Send Screen
# ===========================================================================
with tab_send:
    records = st.session_state.records
    active_preset = get_workshop_preset(st.session_state.selected_workshop)
    configured = is_email_configured()
    can_send_now = bool(records) and configured

    card_start(
        "Send Certificates",
        "Generate all PDF certificates and email them automatically in one click.",
    )

    s1, s2, s3, s4 = st.columns(4)
    s1.metric("Workshop", active_preset["short_label"])
    s2.metric("Workshop Date", get_selected_date_str())
    s3.metric("Participants", len(records))
    s4.metric("Email Service", "Ready" if configured else "Setup Needed")

    st.markdown("<div style='height:8px;'></div>", unsafe_allow_html=True)

    if st.session_state.get("last_send_banner"):
        st.success(st.session_state.last_send_banner)

    if not records:
        st.warning("Upload an Excel sheet in **① Upload** to enable sending.")
    elif not configured:
        st.warning("Configure your sender email in the left sidebar (one-time setup) to enable sending.")

    failed_indices = [
        idx for idx, r in enumerate(st.session_state.results)
        if r.get("Email Sent") == "No" and idx < len(records)
    ]

    btn_col1, btn_col2, btn_col3 = st.columns([2.2, 1.1, 1.1])
    with btn_col1:
        send_label = (
            f"🚀  Send Certificates to All {len(records)} Participants"
            if records
            else "🚀  Send Certificates"
        )
        if st.button(send_label, type="primary", disabled=not can_send_now, use_container_width=True, key="btn_one_click_send"):
            results = _run_full_generate_and_send(records, list(range(len(records))))
            n_sent = sum(1 for r in results if r["Email Sent"] == "Yes")
            n_fail = len(results) - n_sent
            if n_fail == 0:
                st.session_state.last_send_banner = (
                    f"🎉 All {n_sent} of {len(results)} certificates were generated & emailed successfully! "
                    f"Click **④ Dashboard** above to view & download your report."
                )
            else:
                st.session_state.last_send_banner = (
                    f"✅ {n_sent} of {len(results)} sent ({n_fail} failed). "
                    f"Click **Retry Failed** or check **④ Dashboard** for error details."
                )
            st.rerun()

    with btn_col2:
        if st.button(
            f"🔁 Retry Failed ({len(failed_indices)})",
            disabled=not (can_send_now and failed_indices),
            use_container_width=True,
            key="btn_retry_failed",
        ):
            results = _run_full_generate_and_send(
                records,
                failed_indices,
                existing_results=st.session_state.results,
                batch_id=st.session_state.last_batch_id,
            )
            n_sent = sum(1 for r in results if r["Email Sent"] == "Yes")
            st.session_state.last_send_banner = (
                f"🔁 Retry complete — {n_sent} of {len(results)} emails now sent. "
                f"Click **④ Dashboard** above to view the updated report."
            )
            st.rerun()

    with btn_col3:
        if st.button(
            "📦 Generate ZIP Only",
            disabled=not bool(records),
            use_container_width=True,
            key="btn_generate_zip_only",
            help="Generate all PDF certificates without sending emails yet.",
        ):
            prog = st.progress(0, text="Generating PDF certificates...")
            used_names = {}
            cpaths = {}
            for i, rec in enumerate(records):
                try:
                    cpaths[i] = generate_one_certificate_for_record(rec, used_names)
                except Exception as e:
                    cpaths[i] = None
                    log_event(rec.get("Email ID", ""), "CERT_GENERATION_FAILED", str(e))
                prog.progress((i + 1) / len(records), text=f"Generated {i + 1}/{len(records)} — {rec['Name']}")
            st.session_state.cert_paths = cpaths
            prog.empty()
            ok_cnt = sum(1 for v in cpaths.values() if v)
            st.success(f"✅ Generated {ok_cnt} of {len(records)} PDF certificates! Download below or in **④ Dashboard**.")

    if st.session_state.cert_paths and any(st.session_state.cert_paths.values()):
        st.download_button(
            f"⬇️ Download Generated Certificates ({sum(1 for v in st.session_state.cert_paths.values() if v)} PDFs .zip)",
            data=_build_zip_bytes(st.session_state.cert_paths),
            file_name=f"DV_{active_preset['file_tag']}_{get_selected_date_str()}_Certificates.zip",
            mime="application/zip",
        )

    with st.expander("🧪 Send a Test Email to Yourself First (Optional)", expanded=False):
        test_rec = records[0] if records else {
            "Name": "Aarav Sharma",
            "Email ID": "aarav.sharma@example.com",
            "Mobile Number": "9876543210",
        }
        _, _, test_subj, test_body = get_email_for_record(test_rec)
        default_test_addr = (
            st.session_state.ms_sender_email
            if st.session_state.smtp_provider == "Microsoft Graph API (Office 365 OAuth)"
            else st.session_state.smtp_email
        )
        tc1, tc2 = st.columns([2.5, 1])
        with tc1:
            test_to = st.text_input("Test Recipient Email", value=default_test_addr, key="ui_test_email_addr")
        with tc2:
            st.markdown("<div style='height:28px;'></div>", unsafe_allow_html=True)
            if st.button("Send Test", disabled=not configured, use_container_width=True, key="btn_send_test"):
                if not is_valid_email(test_to):
                    st.error("Please enter a valid email address.")
                else:
                    try:
                        test_pdf = generate_one_certificate_for_record(test_rec, {})
                        with get_email_sender() as s:
                            s.send(test_to.strip(), f"[TEST] {test_subj}", test_body, test_pdf)
                        st.success(f"✅ Test email with attached certificate sent to {test_to.strip()}!")
                    except Exception as e:
                        st.error(f"❌ Test send failed: {e}")

    card_end()


# ===========================================================================
# TAB 4 — Dashboard & Persistent Reports
# ===========================================================================
with tab_dash:
    history = load_batch_history()

    if not history and not st.session_state.results:
        card_start("Dashboard & Reports", "Your delivery reports appear here automatically right after you click Send.")
        st.info("No certificates have been sent yet. Go to **① Upload** → **② Preview** → **③ Send** — your full report will appear here immediately!")
        card_end()
    else:
        # Build selector options from persistent history
        card_start("Delivery Report Overview", "Automatic report for your latest run plus complete historical archive.")

        batch_options = []
        if history:
            for idx, h in enumerate(history):
                tag = "Latest · " if idx == 0 else ""
                label = (
                    f"{tag}{h.get('workshop', 'Workshop')} ({h.get('workshop_date', '')}) "
                    f"— {h.get('sent', 0)}/{h.get('total', 0)} sent · {h.get('timestamp', '')}"
                )
                batch_options.append((label, h))
            if len(history) > 1:
                all_rows = [r for h in history for r in h.get("results", [])]
                batch_options.append((f"📚 All Combined History ({len(history)} batches · {len(all_rows)} records)", {"results": all_rows, "workshop": "All Workshops", "workshop_date": "All"}))

            selected_idx = st.selectbox(
                "Select Report Batch",
                options=list(range(len(batch_options))),
                format_func=lambda i: batch_options[i][0],
                key="ui_dashboard_batch_select",
            )
            active_batch = batch_options[selected_idx][1]
            dash_results = active_batch.get("results", [])
        else:
            dash_results = st.session_state.results
            active_batch = {"workshop": st.session_state.selected_workshop, "workshop_date": get_selected_date_str()}

        report_df = build_report_dataframe(dash_results)
        total = len(dash_results)
        certs_generated = sum(1 for r in dash_results if r.get("Certificate Generated") == "Yes")
        emails_sent = sum(1 for r in dash_results if r.get("Email Sent") == "Yes")
        emails_failed = sum(1 for r in dash_results if r.get("Email Sent") == "No")
        success_rate = f"{(emails_sent / total * 100):.1f}%" if total else "0.0%"

        m1, m2, m3, m4, m5 = st.columns(5)
        m1.metric("Total Participants", total)
        m2.metric("Certificates Generated", certs_generated)
        m3.metric("Emails Sent", emails_sent)
        m4.metric("Failed Emails", emails_failed)
        m5.metric("Success Rate", success_rate)
        card_end()

        # Downloads Bar
        card_start("Export & Downloads")
        dl1, dl2, dl3, dl4 = st.columns(4)
        with dl1:
            if st.session_state.cert_paths and any(st.session_state.cert_paths.values()):
                st.download_button(
                    "⬇️ Certificates (.zip)",
                    data=_build_zip_bytes(st.session_state.cert_paths),
                    file_name="DV_Certificates.zip",
                    mime="application/zip",
                    use_container_width=True,
                )
            else:
                st.button("⬇️ Certificates (.zip)", disabled=True, use_container_width=True)

        with dl2:
            st.download_button(
                "⬇️ Full Report (.xlsx)",
                data=_df_to_excel_bytes(report_df),
                file_name=f"DV_Report_{sanitize_filename(active_batch.get('workshop', 'Workshop'))}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
            )

        with dl3:
            err_df = report_df[report_df["Error Message"].astype(str).str.strip() != ""]
            if len(err_df) > 0:
                st.download_button(
                    f"⬇️ Error Report ({len(err_df)})",
                    data=_df_to_excel_bytes(err_df),
                    file_name="Error_Report.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True,
                )
            else:
                st.button("⬇️ Error Report (0)", disabled=True, use_container_width=True)

        with dl4:
            if os.path.exists(LOG_PATH):
                with open(LOG_PATH, "rb") as lf:
                    st.download_button("⬇️ Log File (.txt)", lf.read(), file_name="email_log.txt", use_container_width=True)
            else:
                st.button("⬇️ Log File (.txt)", disabled=True, use_container_width=True)
        card_end()

        # Searchable, Filterable Report Table
        card_start("Participant Delivery Report")
        f1, f2 = st.columns([2, 1])
        with f1:
            search_q = st.text_input("Search by Name or Email", placeholder="Type a student name or email...", key="ui_dash_search")
        with f2:
            status_filter = st.selectbox("Filter Status", ["All", "Sent Only ✅", "Failed Only ❌"], key="ui_dash_status")

        filtered_df = report_df.copy()
        if status_filter == "Sent Only ✅":
            filtered_df = filtered_df[filtered_df["Email Sent"] == "Yes"]
        elif status_filter == "Failed Only ❌":
            filtered_df = filtered_df[filtered_df["Email Sent"] == "No"]
        if search_q.strip():
            q = search_q.strip().lower()
            filtered_df = filtered_df[
                filtered_df["Name"].astype(str).str.lower().str.contains(q, na=False)
                | filtered_df["Email ID"].astype(str).str.lower().str.contains(q, na=False)
            ]

        st.dataframe(filtered_df, use_container_width=True, height=340)
        card_end()

        # Workshop-wise Summary across History
        if len(history) >= 1:
            card_start("Workshop Batch Summary")
            summary_rows = [
                {
                    "Sent At": h.get("timestamp", ""),
                    "Workshop": h.get("workshop", ""),
                    "Workshop Date": h.get("workshop_date", ""),
                    "Source File": h.get("source_file", "—"),
                    "Total": h.get("total", 0),
                    "Sent": h.get("sent", 0),
                    "Failed": h.get("failed", 0),
                    "Success %": f"{(h.get('sent', 0) / h.get('total', 1) * 100):.1f}%" if h.get("total") else "0.0%",
                }
                for h in history
            ]
            st.dataframe(pd.DataFrame(summary_rows), use_container_width=True, height=200)
            card_end()
