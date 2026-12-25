"""Dr. Manju Gawai Homeopathy Clinic — Premium Streamlit Web Application.

Run locally with:
    streamlit run app.py
"""

from __future__ import annotations

import base64
import hmac
import html
import os
import textwrap
from datetime import date, datetime
from pathlib import Path
from typing import Dict, Optional
from urllib.parse import quote

import streamlit as st
import streamlit.components.v1 as components

import appointment_manager
import config
import database
import excel_export

# ---------------------------------------------------------------------------
# Page Configuration (must be the very first Streamlit call)
# ---------------------------------------------------------------------------
st.set_page_config(
    page_title=f"{config.CLINIC_NAME} | {config.LOCATION_SHORT}",
    page_icon="🌿",
    layout="wide",
    initial_sidebar_state="collapsed",
)

database.init_db()

# ---------------------------------------------------------------------------
# Inline SVG Icons (clean botanical / healthcare line icons)
# ---------------------------------------------------------------------------
_SVG_ICONS: Dict[str, str] = {
    "brand_leaf": (
        '<svg viewBox="0 0 32 32" fill="none" stroke="currentColor" stroke-width="1.6" '
        'stroke-linecap="round" stroke-linejoin="round">'
        '<path d="M16 28V12"/>'
        '<path d="M16 14C16 7 22 4 27 4C27 10 24 16 16 16Z"/>'
        '<path d="M16 20C16 14 10 11 5 11C5 17 8 22 16 22Z"/>'
        '</svg>'
    ),
    "award": (
        '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.7" '
        'stroke-linecap="round" stroke-linejoin="round">'
        '<circle cx="12" cy="8" r="5"/>'
        '<path d="M8.5 12.8 7 22l5-2.5L17 22l-1.5-9.2"/>'
        '</svg>'
    ),
    "heart": (
        '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.7" '
        'stroke-linecap="round" stroke-linejoin="round">'
        '<path d="M19 14c1.5-1.5 3-3.2 3-5.5A5.5 5.5 0 0 0 12 6a5.5 5.5 0 0 0-10 2.5'
        'c0 2.3 1.5 4 3 5.5l7 7 7-7Z"/>'
        '</svg>'
    ),
    "leaf": (
        '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.7" '
        'stroke-linecap="round" stroke-linejoin="round">'
        '<path d="M11 20A7 7 0 0 1 9.8 6.1C15.5 5 17 4.48 19 2c1 2 2 4.18 2 8 0 5.5-4.78 10-10 10Z"/>'
        '<path d="M2 21c0-3 1.85-5.36 5.08-6C9.5 14.52 12 13 13 12"/>'
        '</svg>'
    ),
    "compass": (
        '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.7" '
        'stroke-linecap="round" stroke-linejoin="round">'
        '<circle cx="12" cy="12" r="9"/>'
        '<polygon points="16.24 7.76 14.12 14.12 7.76 16.24 9.88 9.88 16.24 7.76"/>'
        '</svg>'
    ),
    "stethoscope": (
        '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.7" '
        'stroke-linecap="round" stroke-linejoin="round">'
        '<path d="M4.5 3v5.5a5 5 0 0 0 10 0V3"/>'
        '<path d="M9.5 13.5V16a4.5 4.5 0 0 0 9 0v-2"/>'
        '<circle cx="18.5" cy="12" r="2"/>'
        '</svg>'
    ),
    "flower": (
        '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.7" '
        'stroke-linecap="round" stroke-linejoin="round">'
        '<circle cx="12" cy="12" r="3"/>'
        '<path d="M12 2a3 3 0 0 1 3 3c0 1.6-3 4-3 4s-3-2.4-3-4a3 3 0 0 1 3-3Z"/>'
        '<path d="M12 22a3 3 0 0 1-3-3c0-1.6 3-4 3-4s3 2.4 3 4a3 3 0 0 1-3 3Z"/>'
        '<path d="M2 12a3 3 0 0 1 3-3c1.6 0 4 3 4 3s-2.4 3-4 3a3 3 0 0 1-3-3Z"/>'
        '<path d="M22 12a3 3 0 0 1-3 3c-1.6 0-4-3-4-3s2.4-3 4-3a3 3 0 0 1 3 3Z"/>'
        '</svg>'
    ),
    "sparkle": (
        '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.7" '
        'stroke-linecap="round" stroke-linejoin="round">'
        '<path d="m12 3 1.9 5.6L19.5 10.5l-5.6 1.9L12 18l-1.9-5.6L4.5 10.5l5.6-1.9L12 3Z"/>'
        '<path d="M5 3v4M3 5h4M19 17v4M17 19h4"/>'
        '</svg>'
    ),
    "droplet": (
        '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.7" '
        'stroke-linecap="round" stroke-linejoin="round">'
        '<path d="M12 2.7 17.7 8.4a8 8 0 1 1-11.4 0Z"/>'
        '</svg>'
    ),
    "wind": (
        '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.7" '
        'stroke-linecap="round" stroke-linejoin="round">'
        '<path d="M9.6 4.6A2 2 0 1 1 11 8H2"/>'
        '<path d="M12.6 19.4A2 2 0 1 0 14 16H2"/>'
        '<path d="M17.7 7.7a2.5 2.5 0 1 1 1.8 4.3H2"/>'
        '</svg>'
    ),
    "activity": (
        '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.7" '
        'stroke-linecap="round" stroke-linejoin="round">'
        '<polyline points="22 12 18 12 15 21 9 3 6 12 2 12"/>'
        '</svg>'
    ),
    "moon": (
        '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.7" '
        'stroke-linecap="round" stroke-linejoin="round">'
        '<path d="M21 12.8A9 9 0 1 1 11.2 3 7 7 0 0 0 21 12.8Z"/>'
        '</svg>'
    ),
    "sun": (
        '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.7" '
        'stroke-linecap="round" stroke-linejoin="round">'
        '<circle cx="12" cy="12" r="4"/>'
        '<path d="M12 2v2M12 20v2M4.9 4.9l1.4 1.4M17.7 17.7l1.4 1.4M2 12h2M20 12h2'
        'M6.3 17.7l-1.4 1.4M19.1 4.9l-1.4 1.4"/>'
        '</svg>'
    ),
    "plus": (
        '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.7" '
        'stroke-linecap="round" stroke-linejoin="round">'
        '<circle cx="12" cy="12" r="9"/>'
        '<path d="M12 8v8M8 12h8"/>'
        '</svg>'
    ),
    "map_pin": (
        '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.7" '
        'stroke-linecap="round" stroke-linejoin="round">'
        '<path d="M20 10c0 6-8 12-8 12s-8-6-8-12a8 8 0 0 1 16 0Z"/>'
        '<circle cx="12" cy="10" r="3"/>'
        '</svg>'
    ),
    "phone": (
        '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.7" '
        'stroke-linecap="round" stroke-linejoin="round">'
        '<path d="M22 16.9v3a2 2 0 0 1-2.2 2 19.8 19.8 0 0 1-8.6-3.1 '
        '19.5 19.5 0 0 1-6-6A19.8 19.8 0 0 1 2.1 4.2 2 2 0 0 1 4.1 2h3a2 2 0 0 1 2 1.7 '
        '12.8 12.8 0 0 0 .7 2.8 2 2 0 0 1-.4 2.1L8.1 9.9a16 16 0 0 0 6 6l1.3-1.3 '
        'a2 2 0 0 1 2.1-.4 12.8 12.8 0 0 0 2.8.7A2 2 0 0 1 22 16.9Z"/>'
        '</svg>'
    ),
    "mail": (
        '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.7" '
        'stroke-linecap="round" stroke-linejoin="round">'
        '<rect width="20" height="16" x="2" y="4" rx="2"/>'
        '<path d="m22 7-8.97 5.7a1.94 1.94 0 0 1-2.06 0L2 7"/>'
        '</svg>'
    ),
    "clock": (
        '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.7" '
        'stroke-linecap="round" stroke-linejoin="round">'
        '<circle cx="12" cy="12" r="9"/>'
        '<polyline points="12 7 12 12 15.5 14"/>'
        '</svg>'
    ),
    "check_circle": (
        '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" '
        'stroke-linecap="round" stroke-linejoin="round">'
        '<circle cx="12" cy="12" r="9"/>'
        '<path d="m8.5 12 2.4 2.4 4.8-4.8"/>'
        '</svg>'
    ),
    "quote": (
        '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.6" '
        'stroke-linecap="round" stroke-linejoin="round">'
        '<path d="M10 11H6a1 1 0 0 1-1-1V7a1 1 0 0 1 1-1h3a1 1 0 0 1 1 1v6c0 2.5-1.5 4.5-4 5"/>'
        '<path d="M20 11h-4a1 1 0 0 1-1-1V7a1 1 0 0 1 1-1h3a1 1 0 0 1 1 1v6c0 2.5-1.5 4.5-4 5"/>'
        '</svg>'
    ),
    "shield": (
        '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.7" '
        'stroke-linecap="round" stroke-linejoin="round">'
        '<path d="M12 2 4 5v6.1c0 5 3.4 9.7 8 10.9 4.6-1.2 8-5.9 8-10.9V5l-8-3Z"/>'
        '<path d="m9 12 2 2 4-4"/>'
        '</svg>'
    ),
}


def _svg(name: str, css_class: str = "") -> str:
    markup = _SVG_ICONS.get(name, _SVG_ICONS["leaf"])
    if css_class:
        return f'<span class="{css_class}">{markup}</span>'
    return markup


def _esc(value: object) -> str:
    return html.escape(str(value or ""))


def _html(markup: str) -> None:
    """Render HTML cleanly without accidental Markdown code-block indentation."""
    compact = "\n".join(line.strip() for line in textwrap.dedent(markup).splitlines() if line.strip())
    st.markdown(compact, unsafe_allow_html=True)


@st.cache_data(show_spinner=False)
def _load_image_data_uri(path_str: str) -> Optional[str]:
    path = Path(path_str)
    if not path.exists():
        return None
    ext = path.suffix.lower().lstrip(".")
    mime = "image/jpeg" if ext in {"jpg", "jpeg"} else f"image/{ext}"
    encoded = base64.b64encode(path.read_bytes()).decode("ascii")
    return f"data:{mime};base64,{encoded}"


def _get_configured_admin_password() -> Optional[str]:
    """Read admin password from environment variable or Streamlit secrets."""
    env_pw = os.environ.get("ADMIN_PASSWORD", "").strip()
    if env_pw:
        return env_pw
    try:
        secret_pw = str(st.secrets.get("ADMIN_PASSWORD", "")).strip()
        if secret_pw and secret_pw != "CHANGE_ME_TO_A_STRONG_PASSWORD":
            return secret_pw
    except Exception:
        pass
    return None


def _navigate(page: str, preselected_concern: Optional[str] = None) -> None:
    st.session_state["current_page"] = page
    st.session_state["scroll_top"] = True
    if preselected_concern and preselected_concern in config.HEALTH_CONCERN_OPTIONS:
        st.session_state["booking_prefill_concern"] = preselected_concern
    st.rerun()


def _scroll_to_top_if_needed() -> None:
    if st.session_state.pop("scroll_top", False):
        components.html(
            """
            <script>
                try {
                    window.parent.scrollTo({top: 0, behavior: 'smooth'});
                } catch (e) {}
            </script>
            """,
            height=0,
        )


def _init_session_state() -> None:
    defaults = {
        "current_page": "Home",
        "booking_prefill_concern": config.HEALTH_CONCERN_OPTIONS[0],
        "last_booking": None,
        "admin_authenticated": False,
        "admin_failed_attempts": 0,
        "delete_confirm_id": None,
        "scroll_top": False,
    }
    for key, val in defaults.items():
        if key not in st.session_state:
            st.session_state[key] = val


# ---------------------------------------------------------------------------
# Premium Custom CSS (Editorial Botanical Healthcare Aesthetic)
# ---------------------------------------------------------------------------
def _inject_styles() -> None:
    st.markdown(
        """
        <style>
        @import url('https://fonts.googleapis.com/css2?family=DM+Sans:ital,opsz,wght@0,9..40,300;0,9..40,400;0,9..40,500;0,9..40,600;0,9..40,700;1,9..40,400&family=Playfair+Display:ital,wght@0,400;0,500;0,600;0,700;1,400;1,500&display=swap');

        :root {
            --forest: #203D31;
            --forest-deep: #162B22;
            --forest-hover: #2A5040;
            --sage: #6A8876;
            --sage-soft: #DCE5DC;
            --sage-tint: #EFF3EE;
            --cream: #FBF9F5;
            --beige: #F2ECE1;
            --beige-border: #E5DCCB;
            --card-white: #FFFFFF;
            --text-primary: #1D2B25;
            --text-secondary: #516159;
            --text-muted: #6F7E76;
            --accent-gold: #A98952;
            --shadow-soft: 0 10px 30px rgba(28, 52, 42, 0.06);
            --shadow-card: 0 6px 20px rgba(28, 52, 42, 0.05);
            --shadow-hover: 0 16px 36px rgba(28, 52, 42, 0.11);
            --radius-lg: 22px;
            --radius-md: 16px;
            --radius-sm: 10px;
            --radius-pill: 999px;
        }

        /* Hide default Streamlit chrome */
        #MainMenu, header, footer, [data-testid="stHeader"],
        [data-testid="stToolbar"], [data-testid="stDecoration"],
        [data-testid="stStatusWidget"], [data-testid="collapsedControl"],
        section[data-testid="stSidebar"] {
            display: none !important;
            visibility: hidden !important;
        }

        html, body, .stApp {
            background-color: var(--cream) !important;
            color: var(--text-primary) !important;
            font-family: 'DM Sans', -apple-system, BlinkMacSystemFont, 'Segoe UI', sans-serif !important;
            -webkit-font-smoothing: antialiased;
        }

        .block-container {
            max-width: 1220px !important;
            padding: 0.9rem 2rem 2rem 2rem !important;
            margin: 0 auto !important;
        }

        @media (max-width: 768px) {
            .block-container {
                padding: 0.65rem 1rem 1.5rem 1rem !important;
            }
        }

        h1, h2, h3, h4, .serif {
            font-family: 'Playfair Display', Georgia, 'Times New Roman', serif !important;
            color: var(--forest-deep);
            letter-spacing: -0.015em;
        }

        p, li, label, span, div {
            font-family: 'DM Sans', -apple-system, BlinkMacSystemFont, 'Segoe UI', sans-serif;
        }

        /* SVG wrapper helpers */
        .ico { display: inline-flex; align-items: center; justify-content: center; }
        .ico svg { width: 20px; height: 20px; }
        .ico-lg svg { width: 24px; height: 24px; }
        .ico-sm svg { width: 16px; height: 16px; }
        .ico-brand svg { width: 28px; height: 28px; color: var(--forest); }

        /* Top brand row */
        .brand-lockup {
            display: flex;
            align-items: center;
            gap: 0.65rem;
            padding: 0.25rem 0;
        }
        .brand-mark {
            width: 42px;
            height: 42px;
            border-radius: 13px;
            background: var(--sage-tint);
            border: 1px solid var(--sage-soft);
            display: flex;
            align-items: center;
            justify-content: center;
            flex-shrink: 0;
        }
        .brand-title {
            font-family: 'Playfair Display', Georgia, serif !important;
            font-size: 1.2rem;
            font-weight: 600;
            color: var(--forest-deep);
            line-height: 1.1;
            margin: 0;
        }
        .brand-sub {
            font-size: 0.72rem;
            font-weight: 600;
            letter-spacing: 0.14em;
            text-transform: uppercase;
            color: var(--sage);
            margin: 0.15rem 0 0 0;
        }

        .nav-divider {
            border-bottom: 1px solid var(--beige-border);
            margin: 0.4rem 0 1.45rem 0;
        }

        /* Style Streamlit nav buttons */
        div[class*="st-key-nav_"] button {
            background: transparent !important;
            border: none !important;
            box-shadow: none !important;
            color: var(--text-secondary) !important;
            font-size: 0.9rem !important;
            font-weight: 500 !important;
            padding: 0.45rem 0.4rem !important;
            border-radius: var(--radius-pill) !important;
            transition: all 0.2s ease !important;
            min-height: 2.3rem !important;
            white-space: nowrap !important;
        }
        div[class*="st-key-nav_"] button:hover {
            color: var(--forest) !important;
            background: var(--sage-tint) !important;
        }
        div[class*="st-key-nav_active_"] button {
            background: var(--sage-tint) !important;
            color: var(--forest-deep) !important;
            font-weight: 600 !important;
        }
        div[class*="st-key-nav_cta_"] button {
            background: var(--forest) !important;
            color: #FFFFFF !important;
            border: 1px solid var(--forest) !important;
            border-radius: var(--radius-pill) !important;
            font-weight: 600 !important;
            font-size: 0.88rem !important;
            padding: 0.45rem 1.05rem !important;
            box-shadow: 0 4px 14px rgba(32, 61, 49, 0.2) !important;
            white-space: nowrap !important;
        }
        div[class*="st-key-nav_cta_"] button:hover {
            background: var(--forest-hover) !important;
            transform: translateY(-1px) !important;
        }

        /* Primary & Secondary Action Buttons */
        div[class*="st-key-btn_primary_"] button,
        div[data-testid="stFormSubmitButton"] button {
            background: var(--forest) !important;
            color: #FFFFFF !important;
            border: 1px solid var(--forest) !important;
            border-radius: var(--radius-pill) !important;
            padding: 0.72rem 1.5rem !important;
            font-weight: 600 !important;
            font-size: 0.94rem !important;
            letter-spacing: 0.01em !important;
            box-shadow: 0 8px 20px rgba(32, 61, 49, 0.18) !important;
            transition: all 0.22s ease !important;
            min-height: 2.85rem !important;
        }
        div[class*="st-key-btn_primary_"] button:hover,
        div[data-testid="stFormSubmitButton"] button:hover {
            background: var(--forest-hover) !important;
            transform: translateY(-2px) !important;
            box-shadow: 0 12px 26px rgba(32, 61, 49, 0.24) !important;
        }

        div[class*="st-key-btn_secondary_"] button {
            background: #FFFFFF !important;
            color: var(--forest) !important;
            border: 1.5px solid var(--sage-soft) !important;
            border-radius: var(--radius-pill) !important;
            padding: 0.72rem 1.4rem !important;
            font-weight: 600 !important;
            font-size: 0.94rem !important;
            transition: all 0.22s ease !important;
            min-height: 2.85rem !important;
        }
        div[class*="st-key-btn_secondary_"] button:hover {
            background: var(--sage-tint) !important;
            border-color: var(--sage) !important;
            transform: translateY(-2px) !important;
        }

        div[class*="st-key-btn_subtle_"] button {
            background: var(--sage-tint) !important;
            color: var(--forest) !important;
            border: 1px solid var(--sage-soft) !important;
            border-radius: var(--radius-pill) !important;
            font-weight: 500 !important;
            font-size: 0.84rem !important;
            padding: 0.42rem 0.9rem !important;
            transition: all 0.2s ease !important;
        }
        div[class*="st-key-btn_subtle_"] button:hover {
            background: var(--forest) !important;
            color: #FFFFFF !important;
            border-color: var(--forest) !important;
        }

        div[data-testid="stDownloadButton"] button {
            background: var(--forest) !important;
            color: #FFFFFF !important;
            border: none !important;
            border-radius: var(--radius-pill) !important;
            font-weight: 600 !important;
            padding: 0.65rem 1.35rem !important;
            box-shadow: 0 6px 16px rgba(32, 61, 49, 0.16) !important;
            transition: all 0.2s ease !important;
        }
        div[data-testid="stDownloadButton"] button:hover {
            background: var(--forest-hover) !important;
            transform: translateY(-1px) !important;
        }

        div[class*="st-key-btn_danger_"] button {
            background: #991B1B !important;
            color: #FFFFFF !important;
            border: none !important;
            border-radius: var(--radius-pill) !important;
            font-weight: 600 !important;
        }
        div[class*="st-key-btn_danger_"] button:hover {
            background: #7F1D1D !important;
        }

        /* Hero Section */
        .hero-shell {
            background: linear-gradient(135deg, #F4EFE6 0%, #FFFFFF 52%, #EDF2EC 100%);
            border: 1px solid var(--beige-border);
            border-radius: 28px;
            padding: 2.8rem 2.8rem 2.6rem 2.8rem;
            box-shadow: var(--shadow-soft);
            margin-bottom: 1.5rem;
            position: relative;
            overflow: hidden;
        }
        .eyebrow {
            display: inline-flex;
            align-items: center;
            gap: 0.45rem;
            background: var(--sage-tint);
            color: var(--forest);
            border: 1px solid var(--sage-soft);
            border-radius: var(--radius-pill);
            padding: 0.36rem 0.9rem;
            font-size: 0.78rem;
            font-weight: 600;
            letter-spacing: 0.08em;
            text-transform: uppercase;
            margin-bottom: 1.15rem;
        }
        .hero-title {
            font-family: 'Playfair Display', Georgia, serif !important;
            font-size: clamp(2.25rem, 4.1vw, 3.35rem);
            font-weight: 600;
            line-height: 1.09;
            color: var(--forest-deep);
            margin: 0 0 0.35rem 0;
        }
        .hero-subtitle {
            font-family: 'Playfair Display', Georgia, serif !important;
            font-size: clamp(1.25rem, 2vw, 1.55rem);
            font-weight: 400;
            font-style: italic;
            color: var(--sage);
            margin: 0 0 1.05rem 0;
        }
        .hero-tagline {
            font-size: 0.94rem;
            font-weight: 600;
            color: var(--accent-gold);
            letter-spacing: 0.04em;
            margin: 0 0 0.9rem 0;
        }
        .hero-desc {
            font-size: 1.02rem;
            line-height: 1.68;
            color: var(--text-secondary);
            max-width: 540px;
            margin: 0 0 1.4rem 0;
        }
        .hero-meta-row {
            display: flex;
            flex-wrap: wrap;
            gap: 0.8rem;
            margin-top: 0.9rem;
            font-size: 0.84rem;
            color: var(--text-muted);
        }
        .hero-meta-pill {
            display: inline-flex;
            align-items: center;
            gap: 0.35rem;
            background: rgba(255, 255, 255, 0.82);
            border: 1px solid var(--beige-border);
            border-radius: var(--radius-pill);
            padding: 0.32rem 0.78rem;
        }

        .hero-visual-frame {
            position: relative;
            border-radius: 24px;
            overflow: hidden;
            box-shadow: 0 18px 40px rgba(24, 48, 37, 0.14);
            border: 4px solid #FFFFFF;
            aspect-ratio: 4 / 3.4;
            background: var(--beige);
        }
        .hero-visual-frame img {
            width: 100%;
            height: 100%;
            object-fit: cover;
            display: block;
        }
        .hero-image-caption {
            position: absolute;
            left: 14px;
            right: 14px;
            bottom: 14px;
            background: rgba(251, 249, 245, 0.92);
            backdrop-filter: blur(8px);
            border: 1px solid rgba(255, 255, 255, 0.7);
            border-radius: 14px;
            padding: 0.72rem 0.95rem;
            display: flex;
            align-items: center;
            justify-content: space-between;
            gap: 0.6rem;
        }
        .hero-cap-title {
            font-family: 'Playfair Display', Georgia, serif !important;
            font-size: 0.96rem;
            font-weight: 600;
            color: var(--forest-deep);
            margin: 0;
        }
        .hero-cap-sub {
            font-size: 0.74rem;
            color: var(--text-muted);
            margin: 0.1rem 0 0 0;
        }
        .hero-cap-badge {
            background: var(--forest);
            color: #FFFFFF;
            font-size: 0.7rem;
            font-weight: 600;
            letter-spacing: 0.04em;
            padding: 0.3rem 0.65rem;
            border-radius: var(--radius-pill);
            white-space: nowrap;
        }

        /* Editorial Banner Strip */
        .banner-strip {
            position: relative;
            border-radius: 22px;
            overflow: hidden;
            height: 220px;
            margin: 1rem 0 2.2rem 0;
            box-shadow: var(--shadow-card);
            border: 1px solid var(--beige-border);
        }
        .banner-strip img {
            width: 100%;
            height: 100%;
            object-fit: cover;
            object-position: center 55%;
            display: block;
        }
        .banner-overlay {
            position: absolute;
            inset: 0;
            background: linear-gradient(90deg, rgba(22, 43, 34, 0.78) 0%, rgba(22, 43, 34, 0.42) 55%, rgba(22, 43, 34, 0.14) 100%);
            display: flex;
            flex-direction: column;
            justify-content: center;
            padding: 2rem 2.6rem;
        }
        .banner-overlay h3 {
            font-family: 'Playfair Display', Georgia, serif !important;
            color: #FFFFFF !important;
            font-size: clamp(1.35rem, 2.5vw, 1.9rem);
            margin: 0 0 0.4rem 0;
            max-width: 560px;
        }
        .banner-overlay p {
            color: rgba(255, 255, 255, 0.88);
            font-size: 0.94rem;
            margin: 0;
            max-width: 520px;
        }

        /* Trust Strip */
        .trust-grid {
            display: grid;
            grid-template-columns: repeat(4, minmax(0, 1fr));
            gap: 1rem;
            margin: 1.35rem 0 2.6rem 0;
        }
        @media (max-width: 900px) {
            .trust-grid { grid-template-columns: repeat(2, minmax(0, 1fr)); }
        }
        @media (max-width: 520px) {
            .trust-grid { grid-template-columns: 1fr; }
        }
        .trust-card {
            background: var(--card-white);
            border: 1px solid var(--beige-border);
            border-radius: var(--radius-md);
            padding: 1.15rem 1.2rem;
            display: flex;
            align-items: center;
            gap: 0.9rem;
            box-shadow: var(--shadow-card);
            transition: transform 0.22s ease, box-shadow 0.22s ease, border-color 0.22s ease;
        }
        .trust-card:hover {
            transform: translateY(-3px);
            box-shadow: var(--shadow-hover);
            border-color: var(--sage-soft);
        }
        .trust-icon {
            width: 44px;
            height: 44px;
            border-radius: 13px;
            background: var(--sage-tint);
            color: var(--forest);
            display: flex;
            align-items: center;
            justify-content: center;
            flex-shrink: 0;
        }
        .trust-title {
            font-size: 0.94rem;
            font-weight: 600;
            color: var(--forest-deep);
            margin: 0;
            line-height: 1.25;
        }
        .trust-sub {
            font-size: 0.79rem;
            color: var(--text-muted);
            margin: 0.18rem 0 0 0;
        }

        /* Section Header */
        .section-head {
            text-align: center;
            max-width: 680px;
            margin: 0 auto 2rem auto;
        }
        .section-head-left {
            text-align: left;
            margin: 0 0 1.4rem 0;
        }
        .section-kicker {
            font-size: 0.76rem;
            font-weight: 700;
            text-transform: uppercase;
            letter-spacing: 0.16em;
            color: var(--sage);
            margin: 0 0 0.45rem 0;
        }
        .section-title {
            font-family: 'Playfair Display', Georgia, serif !important;
            font-size: clamp(1.75rem, 3vw, 2.35rem);
            font-weight: 600;
            color: var(--forest-deep);
            margin: 0 0 0.55rem 0;
            line-height: 1.18;
        }
        .section-desc {
            font-size: 0.97rem;
            color: var(--text-secondary);
            line-height: 1.65;
            margin: 0;
        }

        /* About Profile Card */
        .about-card {
            background: var(--card-white);
            border: 1px solid var(--beige-border);
            border-radius: 26px;
            padding: 2.2rem;
            box-shadow: var(--shadow-soft);
            margin: 0.8rem 0 1.8rem 0;
        }
        .doctor-portrait-wrap {
            border-radius: 20px;
            overflow: hidden;
            border: 1px solid var(--beige-border);
            box-shadow: var(--shadow-card);
            background: var(--beige);
            position: relative;
        }
        .doctor-portrait-wrap img {
            width: 100%;
            aspect-ratio: 4 / 4.6;
            object-fit: cover;
            display: block;
        }
        .placeholder-tag {
            background: var(--beige);
            color: var(--text-secondary);
            font-size: 0.75rem;
            text-align: center;
            padding: 0.55rem 0.8rem;
            border-top: 1px solid var(--beige-border);
        }
        .focus-pills {
            display: flex;
            flex-wrap: wrap;
            gap: 0.5rem;
            margin: 1.15rem 0 0.6rem 0;
        }
        .focus-pill {
            background: var(--sage-tint);
            color: var(--forest);
            border: 1px solid var(--sage-soft);
            border-radius: var(--radius-pill);
            padding: 0.36rem 0.88rem;
            font-size: 0.82rem;
            font-weight: 500;
        }

        /* Service Cards */
        .service-card {
            background: var(--card-white);
            border: 1px solid var(--beige-border);
            border-radius: var(--radius-lg);
            padding: 1.45rem 1.45rem 1.25rem 1.45rem;
            box-shadow: var(--shadow-card);
            transition: transform 0.25s ease, box-shadow 0.25s ease, border-color 0.25s ease;
            min-height: 218px;
            display: flex;
            flex-direction: column;
            margin-bottom: 0.55rem;
        }
        .service-card:hover {
            transform: translateY(-4px);
            box-shadow: var(--shadow-hover);
            border-color: var(--sage);
        }
        .service-top {
            display: flex;
            align-items: center;
            justify-content: space-between;
            margin-bottom: 0.9rem;
        }
        .service-icon-box {
            width: 46px;
            height: 46px;
            border-radius: 14px;
            background: var(--sage-tint);
            color: var(--forest);
            border: 1px solid var(--sage-soft);
            display: flex;
            align-items: center;
            justify-content: center;
        }
        .service-tag {
            font-size: 0.7rem;
            font-weight: 600;
            text-transform: uppercase;
            letter-spacing: 0.08em;
            color: var(--accent-gold);
            background: #F9F3E7;
            border: 1px solid #EDE0C7;
            border-radius: var(--radius-pill);
            padding: 0.24rem 0.62rem;
        }
        .service-title {
            font-family: 'Playfair Display', Georgia, serif !important;
            font-size: 1.15rem;
            font-weight: 600;
            color: var(--forest-deep);
            margin: 0 0 0.45rem 0;
            line-height: 1.28;
        }
        .service-desc {
            font-size: 0.89rem;
            line-height: 1.58;
            color: var(--text-secondary);
            margin: 0;
            flex-grow: 1;
        }

        /* Medical Disclaimer Callout */
        .notice-box {
            background: #F4EFE6;
            border: 1px solid var(--beige-border);
            border-left: 4px solid var(--sage);
            border-radius: var(--radius-sm);
            padding: 0.95rem 1.2rem;
            font-size: 0.86rem;
            line-height: 1.58;
            color: var(--text-secondary);
            margin: 1.25rem 0;
        }
        .notice-box strong {
            color: var(--forest-deep);
        }

        /* Review Placeholder Cards */
        .review-card {
            background: var(--card-white);
            border: 1px solid var(--beige-border);
            border-radius: var(--radius-lg);
            padding: 1.55rem 1.5rem;
            box-shadow: var(--shadow-card);
            height: 100%;
            min-height: 235px;
            display: flex;
            flex-direction: column;
            justify-content: space-between;
            transition: transform 0.22s ease, box-shadow 0.22s ease;
        }
        .review-card:hover {
            transform: translateY(-3px);
            box-shadow: var(--shadow-hover);
        }
        .sample-badge {
            display: inline-flex;
            align-items: center;
            background: #F9F3E7;
            color: #8A6D3B;
            border: 1px solid #EBDAB8;
            border-radius: var(--radius-pill);
            padding: 0.2rem 0.65rem;
            font-size: 0.7rem;
            font-weight: 700;
            letter-spacing: 0.06em;
            text-transform: uppercase;
        }
        .review-text {
            font-family: 'Playfair Display', Georgia, serif !important;
            font-size: 1rem;
            font-style: italic;
            line-height: 1.62;
            color: var(--text-primary);
            margin: 0.9rem 0 1.2rem 0;
        }
        .review-author {
            font-size: 0.88rem;
            font-weight: 600;
            color: var(--forest-deep);
            margin: 0;
        }
        .review-meta {
            font-size: 0.76rem;
            color: var(--text-muted);
            margin: 0.15rem 0 0 0;
        }

        /* External Link Pill Buttons */
        .link-btn-row {
            display: flex;
            flex-wrap: wrap;
            gap: 0.75rem;
            margin-top: 1.15rem;
        }
        .pill-link {
            display: inline-flex;
            align-items: center;
            gap: 0.45rem;
            text-decoration: none !important;
            padding: 0.68rem 1.35rem;
            border-radius: var(--radius-pill);
            font-size: 0.9rem;
            font-weight: 600;
            transition: all 0.2s ease;
            border: 1.5px solid transparent;
        }
        .pill-link-primary {
            background: var(--forest);
            color: #FFFFFF !important;
            box-shadow: 0 6px 18px rgba(32, 61, 49, 0.18);
        }
        .pill-link-primary:hover {
            background: var(--forest-hover);
            transform: translateY(-1px);
        }
        .pill-link-wa {
            background: #1F6F54;
            color: #FFFFFF !important;
            box-shadow: 0 6px 18px rgba(31, 111, 84, 0.2);
        }
        .pill-link-wa:hover {
            background: #195944;
            transform: translateY(-1px);
        }
        .pill-link-outline {
            background: #FFFFFF;
            color: var(--forest) !important;
            border-color: var(--sage-soft);
        }
        .pill-link-outline:hover {
            background: var(--sage-tint);
            border-color: var(--sage);
        }
        .pill-link-disabled {
            background: #F4F1EA;
            color: var(--text-muted) !important;
            border-color: var(--beige-border);
            cursor: default;
        }

        /* Location & Contact Cards */
        .info-card {
            background: var(--card-white);
            border: 1px solid var(--beige-border);
            border-radius: var(--radius-lg);
            padding: 1.7rem;
            box-shadow: var(--shadow-card);
            height: 100%;
        }
        .info-item {
            display: flex;
            align-items: flex-start;
            gap: 0.85rem;
            padding: 0.72rem 0;
            border-bottom: 1px solid #EFEAE0;
        }
        .info-item:last-child {
            border-bottom: none;
            padding-bottom: 0;
        }
        .info-ico {
            width: 38px;
            height: 38px;
            border-radius: 11px;
            background: var(--sage-tint);
            color: var(--forest);
            display: flex;
            align-items: center;
            justify-content: center;
            flex-shrink: 0;
        }
        .info-label {
            font-size: 0.73rem;
            font-weight: 700;
            text-transform: uppercase;
            letter-spacing: 0.1em;
            color: var(--sage);
            margin: 0;
        }
        .info-val {
            font-size: 0.94rem;
            color: var(--forest-deep);
            font-weight: 500;
            margin: 0.18rem 0 0 0;
            line-height: 1.45;
        }
        .map-frame-wrap {
            border-radius: var(--radius-lg);
            overflow: hidden;
            border: 1px solid var(--beige-border);
            box-shadow: var(--shadow-card);
            background: var(--beige);
            line-height: 0;
        }

        /* CTA Band */
        .cta-band {
            background: linear-gradient(125deg, var(--forest-deep) 0%, #2B5241 100%);
            border-radius: 26px;
            padding: 2.5rem 2.6rem;
            color: #FFFFFF;
            box-shadow: var(--shadow-soft);
            margin: 2.2rem 0;
            text-align: center;
        }
        .cta-band h2 {
            font-family: 'Playfair Display', Georgia, serif !important;
            color: #FFFFFF !important;
            font-size: clamp(1.6rem, 2.8vw, 2.15rem);
            margin: 0 0 0.55rem 0;
        }
        .cta-band p {
            color: rgba(255, 255, 255, 0.85);
            font-size: 0.98rem;
            max-width: 580px;
            margin: 0 auto;
            line-height: 1.62;
        }

        /* Form Styling */
        div[data-testid="stForm"] {
            background: var(--card-white) !important;
            border: 1px solid var(--beige-border) !important;
            border-radius: 24px !important;
            padding: 2rem 2rem 1.8rem 2rem !important;
            box-shadow: var(--shadow-soft) !important;
        }
        div[data-testid="stTextInput"] input,
        div[data-testid="stNumberInput"] input,
        div[data-testid="stTextArea"] textarea,
        div[data-testid="stDateInput"] input,
        div[data-baseweb="select"] > div {
            border-radius: 12px !important;
            border-color: #D7CEC0 !important;
            background-color: #FCFBF8 !important;
        }
        div[data-testid="stTextInput"] input:focus,
        div[data-testid="stTextArea"] textarea:focus,
        div[data-baseweb="select"] > div:focus-within {
            border-color: var(--forest) !important;
            box-shadow: 0 0 0 2px rgba(32, 61, 49, 0.14) !important;
        }

        /* Booking Confirmation Card */
        .confirm-card {
            background: linear-gradient(155deg, #FFFFFF 0%, #F1F6F1 100%);
            border: 1.5px solid #B7CEBC;
            border-radius: 24px;
            padding: 2rem 2.1rem;
            box-shadow: var(--shadow-soft);
            margin-bottom: 1.25rem;
        }
        .confirm-badge {
            display: inline-flex;
            align-items: center;
            gap: 0.45rem;
            background: #FEF3C7;
            color: #92400E;
            border: 1px solid #FCD34D;
            border-radius: var(--radius-pill);
            padding: 0.34rem 0.9rem;
            font-size: 0.78rem;
            font-weight: 700;
            letter-spacing: 0.04em;
            text-transform: uppercase;
            margin-bottom: 0.9rem;
        }
        .confirm-id-box {
            background: var(--forest-deep);
            color: #FFFFFF;
            border-radius: 14px;
            padding: 0.9rem 1.2rem;
            display: inline-block;
            margin: 0.85rem 0 1.2rem 0;
        }
        .confirm-id-label {
            font-size: 0.68rem;
            text-transform: uppercase;
            letter-spacing: 0.14em;
            color: rgba(255, 255, 255, 0.7);
            margin: 0;
        }
        .confirm-id-val {
            font-size: 1.28rem;
            font-weight: 700;
            letter-spacing: 0.06em;
            margin: 0.18rem 0 0 0;
            font-family: 'DM Sans', monospace;
        }
        .confirm-grid {
            display: grid;
            grid-template-columns: repeat(3, minmax(0, 1fr));
            gap: 0.85rem;
            margin-top: 0.5rem;
        }
        @media (max-width: 700px) {
            .confirm-grid { grid-template-columns: 1fr; }
        }
        .confirm-cell {
            background: #FFFFFF;
            border: 1px solid var(--sage-soft);
            border-radius: 12px;
            padding: 0.78rem 0.95rem;
        }
        .confirm-cell-lbl {
            font-size: 0.72rem;
            text-transform: uppercase;
            letter-spacing: 0.08em;
            color: var(--text-muted);
            margin: 0;
        }
        .confirm-cell-val {
            font-size: 0.94rem;
            font-weight: 600;
            color: var(--forest-deep);
            margin: 0.2rem 0 0 0;
        }

        /* Admin KPI Cards */
        .kpi-grid {
            display: grid;
            grid-template-columns: repeat(6, minmax(0, 1fr));
            gap: 0.85rem;
            margin: 1.1rem 0 1.45rem 0;
        }
        @media (max-width: 1024px) {
            .kpi-grid { grid-template-columns: repeat(3, minmax(0, 1fr)); }
        }
        @media (max-width: 560px) {
            .kpi-grid { grid-template-columns: repeat(2, minmax(0, 1fr)); }
        }
        .kpi-card {
            background: var(--card-white);
            border: 1px solid var(--beige-border);
            border-radius: 16px;
            padding: 1.1rem 1.05rem;
            box-shadow: var(--shadow-card);
        }
        .kpi-label {
            font-size: 0.74rem;
            font-weight: 600;
            text-transform: uppercase;
            letter-spacing: 0.08em;
            color: var(--text-muted);
            margin: 0;
        }
        .kpi-num {
            font-family: 'Playfair Display', Georgia, serif !important;
            font-size: 1.9rem;
            font-weight: 700;
            color: var(--forest-deep);
            margin: 0.25rem 0 0 0;
            line-height: 1;
        }
        .kpi-pending { border-top: 3px solid #D97706; }
        .kpi-approved { border-top: 3px solid #16A34A; }
        .kpi-cancelled { border-top: 3px solid #DC2626; }
        .kpi-total { border-top: 3px solid var(--forest); }
        .kpi-today { border-top: 3px solid var(--sage); }
        .kpi-upcoming { border-top: 3px solid var(--accent-gold); }

        .status-pill {
            display: inline-flex;
            align-items: center;
            border-radius: var(--radius-pill);
            padding: 0.26rem 0.78rem;
            font-size: 0.76rem;
            font-weight: 700;
            letter-spacing: 0.04em;
        }
        .status-Pending { background: #FEF3C7; color: #92400E; }
        .status-Approved { background: #DCFCE7; color: #166534; }
        .status-Completed { background: #E0F2FE; color: #075985; }
        .status-Cancelled { background: #FEE2E2; color: #991B1B; }

        /* Admin Login Shell */
        .login-card {
            background: var(--card-white);
            border: 1px solid var(--beige-border);
            border-radius: 24px;
            padding: 2rem 2.2rem;
            box-shadow: var(--shadow-soft);
            text-align: center;
            margin-bottom: 1rem;
        }

        /* Detail Card */
        .detail-card {
            background: var(--card-white);
            border: 1px solid var(--beige-border);
            border-radius: 18px;
            padding: 1.4rem 1.6rem;
            box-shadow: var(--shadow-card);
            margin-bottom: 1rem;
        }

        /* Footer */
        .clinic-footer {
            background: var(--forest-deep);
            color: rgba(255, 255, 255, 0.85);
            border-radius: 26px;
            padding: 2.4rem 2.5rem 1.6rem 2.5rem;
            margin-top: 3rem;
        }
        .footer-grid {
            display: grid;
            grid-template-columns: 1.5fr 1fr 1fr;
            gap: 2rem;
        }
        @media (max-width: 820px) {
            .footer-grid { grid-template-columns: 1fr; gap: 1.4rem; }
        }
        .footer-brand {
            font-family: 'Playfair Display', Georgia, serif !important;
            color: #FFFFFF !important;
            font-size: 1.38rem;
            font-weight: 600;
            margin: 0 0 0.35rem 0;
        }
        .footer-heading {
            font-size: 0.78rem;
            font-weight: 700;
            letter-spacing: 0.14em;
            text-transform: uppercase;
            color: #A9C2B3;
            margin: 0 0 0.75rem 0;
        }
        .footer-text {
            font-size: 0.88rem;
            line-height: 1.62;
            color: rgba(255, 255, 255, 0.78);
            margin: 0 0 0.45rem 0;
        }
        .footer-disclaimer {
            border-top: 1px solid rgba(255, 255, 255, 0.14);
            margin-top: 1.6rem;
            padding-top: 1.1rem;
            font-size: 0.79rem;
            line-height: 1.58;
            color: rgba(255, 255, 255, 0.68);
        }
        .footer-copy {
            display: flex;
            flex-wrap: wrap;
            justify-content: space-between;
            gap: 0.6rem;
            margin-top: 0.9rem;
            font-size: 0.78rem;
            color: rgba(255, 255, 255, 0.56);
        }

        /* Quick footer nav buttons (rendered below dark footer card on cream bg) */
        div[class*="st-key-fnav_"] button {
            background: var(--sage-tint) !important;
            color: var(--forest-deep) !important;
            border: 1px solid var(--sage-soft) !important;
            border-radius: var(--radius-pill) !important;
            font-size: 0.82rem !important;
            font-weight: 500 !important;
            padding: 0.38rem 0.8rem !important;
            min-height: 2.2rem !important;
            white-space: nowrap !important;
            transition: all 0.2s ease !important;
        }
        div[class*="st-key-fnav_"] button:hover {
            background: var(--forest) !important;
            color: #FFFFFF !important;
            border-color: var(--forest) !important;
        }

        /* Spacer helper */
        .v-space-sm { height: 0.75rem; }
        .v-space-md { height: 1.6rem; }
        .v-space-lg { height: 2.5rem; }

        /* Hide dataframe fullscreen clutter subtly */
        [data-testid="stDataFrame"] {
            border-radius: 14px;
            overflow: hidden;
            border: 1px solid var(--beige-border);
        }
        </style>
        """,
        unsafe_allow_html=True,
    )


# ---------------------------------------------------------------------------
# Reusable UI Sections
# ---------------------------------------------------------------------------
def _render_navbar() -> None:
    current = st.session_state["current_page"]
    brand_col, nav_spacer, c_home, c_about, c_services, c_reviews, c_contact, c_admin, c_book = st.columns(
        [2.7, 0.35, 0.72, 0.72, 0.85, 0.82, 0.82, 0.78, 1.28],
        vertical_alignment="center",
    )

    with brand_col:
        _html(
            f"""
            <div class="brand-lockup">
              <div class="brand-mark">{_svg("brand_leaf", "ico ico-brand")}</div>
              <div>
                <p class="brand-title">{_esc(config.BRAND_TITLE)}</p>
                <p class="brand-sub">{_esc(config.BRAND_SUBTITLE)}</p>
              </div>
            </div>
            """
        )

    nav_items = [
        (c_home, "Home", "Home"),
        (c_about, "About", "About"),
        (c_services, "Services", "Services"),
        (c_reviews, "Reviews", "Reviews"),
        (c_contact, "Contact", "Contact"),
        (c_admin, "Admin", "Admin"),
    ]
    for col, label, target in nav_items:
        with col:
            key_prefix = "nav_active_" if current == target else "nav_"
            if st.button(label, key=f"{key_prefix}{target}", width="stretch"):
                _navigate(target)

    with c_book:
        if st.button("Book Now", key="nav_cta_book", width="stretch"):
            _navigate("Book")

    _html('<div class="nav-divider"></div>')


def _render_hero_section() -> None:
    doctor_uri = _load_image_data_uri(str(config.DOCTOR_IMAGE_PATH))
    if doctor_uri:
        img_html = (
            f'<img src="{doctor_uri}" alt="Clinic consultation desk placeholder '
            f'for {html.escape(config.DOCTOR_NAME)}"/>'
        )
    else:
        img_html = (
            '<div style="width:100%;height:100%;display:flex;align-items:center;'
            'justify-content:center;color:#516159;padding:2rem;text-align:center;">'
            'Add assets/doctor_placeholder.jpg</div>'
        )

    left, right = st.columns([1.18, 1], gap="large", vertical_alignment="center")
    with left:
        _html(
            f"""
            <div class="eyebrow">{_svg("leaf", "ico ico-sm")} {_esc(config.EXPERIENCE_BADGE)}</div>
            <h1 class="hero-title">{_esc(config.DOCTOR_NAME)}</h1>
            <p class="hero-subtitle">{_esc(config.BRAND_SUBTITLE)}</p>
            <p class="hero-tagline">"{_esc(config.TAGLINE)}"</p>
            <p class="hero-desc">
              Thoughtful, personalized homeopathic consultations designed around your
              individual health history, lifestyle, and goals. Taking time to listen
              carefully in a calm, supportive setting in {_esc(config.LOCATION_SHORT)}.
            </p>
            """
        )
        btn_col1, btn_col2, _ = st.columns([1.22, 1.15, 0.7])
        with btn_col1:
            if st.button("Book an Appointment", key="btn_primary_hero_book", width="stretch"):
                _navigate("Book")
        with btn_col2:
            if st.button("Contact the Clinic", key="btn_secondary_hero_contact", width="stretch"):
                _navigate("Contact")

        _html(
            f"""
            <div class="hero-meta-row">
              <span class="hero-meta-pill">{_svg("map_pin", "ico ico-sm")} {_esc(config.LOCATION_SHORT)}</span>
              <span class="hero-meta-pill">{_svg("shield", "ico ico-sm")} Private, Individual Care</span>
            </div>
            """
        )

    with right:
        _html(
            f"""
            <div class="hero-visual-frame">
              {img_html}
              <div class="hero-image-caption">
                <div>
                  <p class="hero-cap-title">{_esc(config.DOCTOR_NAME)}</p>
                  <p class="hero-cap-sub">Clinic placeholder · Replace with doctor photo</p>
                </div>
                <span class="hero-cap-badge">10+ Years</span>
              </div>
            </div>
            """
        )


def _render_trust_indicators() -> None:
    cards_html = []
    for item in config.TRUST_INDICATORS:
        cards_html.append(
            f"""
            <div class="trust-card">
              <div class="trust-icon">{_svg(item["icon"], "ico ico-lg")}</div>
              <div>
                <p class="trust-title">{_esc(item["title"])}</p>
                <p class="trust-sub">{_esc(item["subtitle"])}</p>
              </div>
            </div>
            """
        )
    _html(f'<div class="trust-grid">{"".join(cards_html)}</div>')


def _render_editorial_banner() -> None:
    banner_uri = _load_image_data_uri(str(config.CLINIC_BANNER_PATH))
    if not banner_uri:
        return
    _html(
        f"""
        <div class="banner-strip">
          <img src="{banner_uri}" alt="Calm botanical homeopathy apothecary table"/>
          <div class="banner-overlay">
            <h3>Calm, unhurried consultations rooted in attentive listening.</h3>
            <p>
              Every appointment request is reviewed individually to offer respectful,
              patient-centred homeopathic care in {_esc(config.LOCATION_SHORT)}.
            </p>
          </div>
        </div>
        """
    )


def _render_about_section(compact: bool = False) -> None:
    doctor_uri = _load_image_data_uri(str(config.DOCTOR_IMAGE_PATH))
    portrait_html = (
        f'<img src="{doctor_uri}" alt="Doctor profile placeholder"/>'
        if doctor_uri
        else '<div style="padding:3rem;text-align:center;">Placeholder image</div>'
    )

    col_img, col_bio = st.columns([0.85, 1.35], gap="large", vertical_alignment="center")
    with col_img:
        _html(
            f"""
            <div class="doctor-portrait-wrap">
              {portrait_html}
              <div class="placeholder-tag">
                Image Placeholder — replace <code>assets/doctor_placeholder.jpg</code> with actual photograph
              </div>
            </div>
            """
        )

    with col_bio:
        _html(
            f"""
            <div class="section-head-left">
              <p class="section-kicker">About the Doctor</p>
              <h2 class="section-title">{_esc(config.DOCTOR_NAME)}</h2>
              <p style="font-size:0.95rem;font-weight:600;color:#6A8876;margin:-0.2rem 0 1rem 0;">
                Homeopathy Practitioner · {_esc(config.EXPERIENCE_BADGE)} · {_esc(config.LOCATION_SHORT)}
              </p>
              <p class="section-desc" style="margin-bottom:0.9rem;">
                With over 10 years of experience in homeopathic consultations,
                {_esc(config.DOCTOR_NAME)} offers calm, individualized care focused on
                understanding each patient as a whole person rather than only looking at
                isolated symptoms.
              </p>
              <p class="section-desc" style="margin-bottom:0.9rem;">
                Consultations cover general health concerns, women's health, and
                fertility-related concerns including infertility consultations. Each session
                emphasizes attentive case-taking, open communication, and practical wellness
                guidance tailored to your personal health journey.
              </p>
              <p class="section-desc">
                Patients are always encouraged to continue appropriate diagnostic evaluation
                and evidence-based medical care alongside complementary homeopathic consultations.
              </p>
              <div class="focus-pills">
                <span class="focus-pill">General Health</span>
                <span class="focus-pill">Women's Health</span>
                <span class="focus-pill">Fertility &amp; Infertility Consultations</span>
                <span class="focus-pill">Holistic Case-Taking</span>
                <span class="focus-pill">10+ Years Experience</span>
              </div>
            </div>
            """
        )
        c1, c2, _ = st.columns([1.05, 1.0, 0.95])
        with c1:
            if st.button(
                "Request a Consultation",
                key=f"btn_primary_about_book_{'home' if compact else 'page'}",
                width="stretch",
            ):
                _navigate("Book")
        if compact:
            with c2:
                if st.button("Explore Services", key="btn_secondary_about_srv", width="stretch"):
                    _navigate("Services")

    if not compact:
        _html('<div class="v-space-md"></div>')
        p1, p2, p3 = st.columns(3, gap="medium")
        pillars = [
            (
                "compass",
                "Thoughtful Case-Taking",
                "Unhurried conversations that explore personal health history, daily routine, sleep, stress, and individual patterns.",
            ),
            (
                "heart",
                "Respectful & Private Care",
                "A calm, supportive consultation environment—especially valued for sensitive women's health and fertility discussions.",
            ),
            (
                "shield",
                "Responsible Guidance",
                "Transparent communication regarding complementary care, never claiming guaranteed cures or replacing necessary medical care.",
            ),
        ]
        for col, (ico, title, desc) in zip((p1, p2, p3), pillars):
            with col:
                _html(
                    f"""
                    <div class="service-card" style="min-height:190px;">
                      <div class="service-icon-box" style="margin-bottom:0.85rem;">{_svg(ico, "ico ico-lg")}</div>
                      <h4 class="service-title">{_esc(title)}</h4>
                      <p class="service-desc">{_esc(desc)}</p>
                    </div>
                    """
                )
        _html(f'<div class="notice-box"><strong>Important Notice:</strong> {_esc(config.MEDICAL_DISCLAIMER)}</div>')


def _render_services_section(show_book_buttons: bool = True, key_prefix: str = "srv") -> None:
    _html(
        """
        <div class="section-head">
          <p class="section-kicker">Consultation Areas</p>
          <h2 class="section-title">Thoughtful Care Across Health Concerns</h2>
          <p class="section-desc">
            Every consultation is tailored to your personal health history and comfort.
            Select an area below to request an appointment with Dr. Manju Gawai.
          </p>
        </div>
        """
    )

    services = config.SERVICES
    cols_per_row = 2 if not show_book_buttons else 2
    # Use a balanced 2-column editorial grid (5 rows of 2 cards) so all 10 align evenly
    for start in range(0, len(services), cols_per_row):
        row_items = services[start : start + cols_per_row]
        cols = st.columns(cols_per_row, gap="medium")
        for col, service in zip(cols, row_items):
            with col:
                _html(
                    f"""
                    <div class="service-card">
                      <div class="service-top">
                        <div class="service-icon-box">{_svg(service["icon"], "ico ico-lg")}</div>
                        <span class="service-tag">{_esc(service["tag"])}</span>
                      </div>
                      <h3 class="service-title">{_esc(service["title"])}</h3>
                      <p class="service-desc">{_esc(service["description"])}</p>
                    </div>
                    """
                )
                if show_book_buttons:
                    btn_key = f"btn_subtle_{key_prefix}_{start}_{service['title'][:12].replace(' ', '_')}"
                    if st.button(f"Request Consultation →", key=btn_key, width="stretch"):
                        _navigate("Book", preselected_concern=service["title"])
        _html('<div class="v-space-sm"></div>')

    _html(
        f"""
        <div class="notice-box">
          <strong>Medical Disclaimer:</strong> {_esc(config.MEDICAL_DISCLAIMER)}
        </div>
        """
    )


def _render_cta_band() -> None:
    _html(
        """
        <div class="cta-band">
          <p class="section-kicker" style="color:#B9D3C3;">Begin Your Consultation</p>
          <h2>Ready to request a personal appointment?</h2>
          <p>
            Share your preferred date and time window online. Our clinic will review your
            request and confirm appointment availability directly with you.
          </p>
        </div>
        """
    )
    _, btn_c1, btn_c2, _ = st.columns([1, 1.15, 1.15, 1])
    with btn_c1:
        if st.button("Book an Appointment", key="btn_primary_cta_band_book", width="stretch"):
            _navigate("Book")
    with btn_c2:
        if st.button("View Clinic Location", key="btn_secondary_cta_band_loc", width="stretch"):
            _navigate("Contact")


def _render_reviews_section() -> None:
    _html(
        """
        <div class="section-head">
          <p class="section-kicker">Patient Feedback</p>
          <h2 class="section-title">Patient Reviews</h2>
          <p class="section-desc">
            Genuine patient reviews will appear here after obtaining written consent.
            The cards below are clearly marked development placeholders and do not
            represent real patient feedback or star ratings.
          </p>
        </div>
        """
    )

    cols = st.columns(3, gap="medium")
    for col, item in zip(cols, config.SAMPLE_TESTIMONIALS):
        with col:
            _html(
                f"""
                <div class="review-card">
                  <div>
                    <div style="display:flex;align-items:center;justify-content:space-between;">
                      <span class="sample-badge">{_esc(item["label"])}</span>
                      <span style="color:#B9C7BC;">{_svg("quote", "ico ico-lg")}</span>
                    </div>
                    <p class="review-text">“{_esc(item["quote"])}”</p>
                  </div>
                  <div>
                    <p class="review-author">{_esc(item["author"])}</p>
                    <p class="review-meta">{_esc(item["visit_context"])}</p>
                  </div>
                </div>
                """
            )

    _html('<div class="v-space-sm"></div>')
    read_url = config.GOOGLE_REVIEWS_READ_URL.strip()
    write_url = config.GOOGLE_REVIEWS_WRITE_URL.strip()

    read_btn = (
        f'<a class="pill-link pill-link-outline" href="{_esc(read_url)}" target="_blank" rel="noopener">'
        f'{_svg("compass", "ico ico-sm")} Read Google Reviews</a>'
        if read_url
        else f'<span class="pill-link pill-link-disabled">{_svg("compass", "ico ico-sm")} Read Google Reviews (Add URL in config.py)</span>'
    )
    write_btn = (
        f'<a class="pill-link pill-link-primary" href="{_esc(write_url)}" target="_blank" rel="noopener">'
        f'{_svg("sparkle", "ico ico-sm")} Write a Review</a>'
        if write_url
        else f'<span class="pill-link pill-link-disabled">{_svg("sparkle", "ico ico-sm")} Write a Review (Add URL in config.py)</span>'
    )
    _html(
        f"""
        <div style="text-align:center;margin-top:0.8rem;">
          <div class="link-btn-row" style="justify-content:center;">
            {read_btn}
            {write_btn}
          </div>
          <p style="font-size:0.78rem;color:#6F7E76;margin-top:0.7rem;">
            No ratings, review counts, or external Google review URLs are pre-filled.
            Add the clinic's verified Google Business links in <code>config.py</code> once supplied.
          </p>
        </div>
        """
    )


def _render_location_and_contact(show_booking_cta: bool = True, key_suffix: str = "home") -> None:
    _html(
        """
        <div class="section-head">
          <p class="section-kicker">Visit &amp; Connect</p>
          <h2 class="section-title">Clinic Location &amp; Contact</h2>
          <p class="section-desc">
            Located in Avdoot Nagar, Nagpur, Maharashtra. Reach out directly by phone,
            WhatsApp, or email, or submit an appointment request online.
          </p>
        </div>
        """
    )

    col_map, col_info = st.columns([1.15, 1], gap="large")
    with col_map:
        _html(
            f"""
            <div class="map-frame-wrap">
              <iframe
                src="{_esc(config.GOOGLE_MAPS_EMBED_URL)}"
                width="100%"
                height="370"
                style="border:0;display:block;"
                allowfullscreen=""
                loading="lazy"
                referrerpolicy="no-referrer-when-downgrade"
                title="Map showing Avdoot Nagar, Nagpur, Maharashtra, India">
              </iframe>
            </div>
            <div class="link-btn-row">
              <a class="pill-link pill-link-primary" href="{_esc(config.GOOGLE_MAPS_DIRECTIONS_URL)}" target="_blank" rel="noopener">
                {_svg("map_pin", "ico ico-sm")} Get Directions
              </a>
              <a class="pill-link pill-link-outline" href="{_esc(config.GOOGLE_MAPS_SEARCH_URL)}" target="_blank" rel="noopener">
                Open in Google Maps
              </a>
            </div>
            <p style="font-size:0.77rem;color:#6F7E76;margin-top:0.55rem;">
              Map displays the general area of {_esc(config.LOCATION_FULL)} (no street address or pin assumed).
            </p>
            """
        )

    with col_info:
        phone_val = config.PHONE_DISPLAY
        phone_html = (
            f'<a href="tel:{_esc(config.PHONE_NUMBER_DIGITS)}" style="color:inherit;text-decoration:none;">{_esc(phone_val)}</a>'
            if config.PHONE_NUMBER_DIGITS.strip()
            else _esc(phone_val)
        )
        email_val = config.EMAIL_DISPLAY
        email_html = (
            f'<a href="mailto:{_esc(config.EMAIL_ADDRESS)}" style="color:inherit;text-decoration:none;">{_esc(email_val)}</a>'
            if config.EMAIL_ADDRESS.strip()
            else _esc(email_val)
        )
        wa_message = (
            f"Hello {config.CLINIC_NAME}, I would like to inquire about booking a consultation."
        )
        wa_url = appointment_manager.build_whatsapp_url(wa_message)
        wa_note = (
            ""
            if config.WHATSAPP_NUMBER_DIGITS.strip()
            else '<span style="font-size:0.75rem;color:#8A6D3B;"> (Configure WhatsApp number in config.py)</span>'
        )
        _html(
            f"""
            <div class="info-card">
              <h3 class="serif" style="font-size:1.35rem;margin:0 0 0.75rem 0;">{_esc(config.CLINIC_NAME)}</h3>
              <div class="info-item">
                <div class="info-ico">{_svg("map_pin", "ico")}</div>
                <div>
                  <p class="info-label">Location</p>
                  <p class="info-val">{_esc(config.LOCATION_FULL)}<br/>
                    <span style="font-size:0.81rem;color:#6F7E76;">{_esc(config.STREET_ADDRESS_PLACEHOLDER)}</span>
                  </p>
                </div>
              </div>
              <div class="info-item">
                <div class="info-ico">{_svg("phone", "ico")}</div>
                <div>
                  <p class="info-label">Phone</p>
                  <p class="info-val">{phone_html}</p>
                </div>
              </div>
              <div class="info-item">
                <div class="info-ico">{_svg("mail", "ico")}</div>
                <div>
                  <p class="info-label">Email</p>
                  <p class="info-val">{email_html}</p>
                </div>
              </div>
              <div class="info-item">
                <div class="info-ico">{_svg("clock", "ico")}</div>
                <div>
                  <p class="info-label">Clinic Timings</p>
                  <p class="info-val">{_esc(config.CLINIC_TIMINGS)}</p>
                </div>
              </div>
              <div class="link-btn-row" style="margin-top:1.1rem;">
                <a class="pill-link pill-link-wa" href="{_esc(wa_url)}" target="_blank" rel="noopener">
                  WhatsApp Clinic
                </a>
              </div>
              <p style="font-size:0.76rem;color:#6F7E76;margin-top:0.5rem;">
                {wa_note if wa_note else "Opens WhatsApp with a pre-filled clinic inquiry message."}
              </p>
            </div>
            """
        )
        if show_booking_cta:
            _html('<div class="v-space-sm"></div>')
            if st.button(
                "Book an Appointment",
                key=f"btn_primary_contact_book_{key_suffix}",
                width="stretch",
            ):
                _navigate("Book")


def _render_footer() -> None:
    year = datetime.now().year
    _html(
        f"""
        <div class="clinic-footer">
          <div class="footer-grid">
            <div>
              <p class="footer-brand">{_esc(config.CLINIC_NAME)}</p>
              <p class="footer-text" style="color:#C8DACF;font-style:italic;">"{_esc(config.TAGLINE)}"</p>
              <p class="footer-text">{_esc(config.LOCATION_FULL)}</p>
            </div>
            <div>
              <p class="footer-heading">Contact Details</p>
              <p class="footer-text">Phone: {_esc(config.PHONE_DISPLAY)}</p>
              <p class="footer-text">Email: {_esc(config.EMAIL_DISPLAY)}</p>
              <p class="footer-text">Timings: {_esc(config.CLINIC_TIMINGS)}</p>
            </div>
            <div>
              <p class="footer-heading">Quick Links</p>
              <p class="footer-text">Navigate using the buttons below.</p>
            </div>
          </div>
          <div class="footer-disclaimer">
            <strong style="color:#FFFFFF;">Medical Disclaimer:</strong> {_esc(config.MEDICAL_DISCLAIMER)}
          </div>
          <div class="footer-copy">
            <span>© {year} {_esc(config.CLINIC_NAME)}. All rights reserved.</span>
            <span>Edit clinic details in config.py</span>
          </div>
        </div>
        """
    )
    _html(
        """
        <div style="text-align:center;margin:0.85rem 0 0.45rem 0;font-size:0.74rem;
        font-weight:700;letter-spacing:0.14em;text-transform:uppercase;color:#6A8876;">
          Quick Navigation
        </div>
        """
    )
    f_cols = st.columns([1, 1, 1, 1, 1.1, 1.2, 1], gap="small")
    footer_links = [
        ("Home", "Home"),
        ("About", "About"),
        ("Services", "Services"),
        ("Reviews", "Reviews"),
        ("Contact", "Contact"),
        ("Book Now", "Book"),
        ("Admin", "Admin"),
    ]
    for col, (label, target) in zip(f_cols, footer_links):
        with col:
            if st.button(label, key=f"fnav_{target}", width="stretch"):
                _navigate(target)


# ---------------------------------------------------------------------------
# Pages
# ---------------------------------------------------------------------------
def _page_home() -> None:
    _render_hero_section()
    _render_trust_indicators()
    _render_editorial_banner()
    _render_about_section(compact=True)
    _html('<div class="v-space-lg"></div>')
    _render_services_section(show_book_buttons=True, key_prefix="home_srv")
    _render_cta_band()
    _render_reviews_section()
    _html('<div class="v-space-lg"></div>')
    _render_location_and_contact(show_booking_cta=True, key_suffix="home")


def _page_about() -> None:
    _render_about_section(compact=False)
    _html('<div class="v-space-md"></div>')
    _render_trust_indicators()
    _render_cta_band()


def _page_services() -> None:
    _render_services_section(show_book_buttons=True, key_prefix="srv_page")
    _render_cta_band()


def _page_reviews() -> None:
    _render_reviews_section()
    _html('<div class="v-space-md"></div>')
    _render_cta_band()


def _page_contact() -> None:
    _render_location_and_contact(show_booking_cta=True, key_suffix="contact_page")


def _render_booking_confirmation(record: Dict[str, object]) -> None:
    wa_msg = appointment_manager.build_whatsapp_booking_message(record)
    wa_url = appointment_manager.build_whatsapp_url(wa_msg)
    display_date = appointment_manager.format_display_date(str(record.get("appointment_date", "")))
    wa_hint = (
        "Share your request ID with the clinic on WhatsApp to follow up."
        if config.WHATSAPP_NUMBER_DIGITS.strip()
        else "WhatsApp opens with your pre-filled booking summary. Add the clinic's WhatsApp number in config.py to send directly."
    )

    _html(
        f"""
        <div class="confirm-card">
          <div class="confirm-badge">{_svg("clock", "ico ico-sm")} Booking Request Received · Pending Clinic Approval</div>
          <h2 class="serif" style="margin:0 0 0.4rem 0;font-size:1.85rem;">Thank you, {_esc(record.get("patient_name"))}</h2>
          <p style="color:#516159;font-size:0.96rem;margin:0;line-height:1.58;">
            Your appointment <strong>request</strong> has been saved. Please note that this
            is <strong>not yet confirmed by the doctor</strong> until the clinic reviews
            availability and approves your request.
          </p>
          <div class="confirm-id-box">
            <p class="confirm-id-label">Appointment Request ID</p>
            <p class="confirm-id-val">{_esc(record.get("appointment_id"))}</p>
          </div>
          <div class="confirm-grid">
            <div class="confirm-cell">
              <p class="confirm-cell-lbl">Patient Name</p>
              <p class="confirm-cell-val">{_esc(record.get("patient_name"))}</p>
            </div>
            <div class="confirm-cell">
              <p class="confirm-cell-lbl">Preferred Date</p>
              <p class="confirm-cell-val">{_esc(display_date)}</p>
            </div>
            <div class="confirm-cell">
              <p class="confirm-cell-lbl">Preferred Time Window</p>
              <p class="confirm-cell-val">{_esc(record.get("appointment_time"))}</p>
            </div>
            <div class="confirm-cell">
              <p class="confirm-cell-lbl">Visit Type</p>
              <p class="confirm-cell-val">{_esc(record.get("visit_type"))}</p>
            </div>
            <div class="confirm-cell">
              <p class="confirm-cell-lbl">Health Concern</p>
              <p class="confirm-cell-val">{_esc(record.get("health_concern"))}</p>
            </div>
            <div class="confirm-cell">
              <p class="confirm-cell-lbl">Status</p>
              <p class="confirm-cell-val">Pending Clinic Approval</p>
            </div>
          </div>
          <div class="link-btn-row" style="margin-top:1.3rem;">
            <a class="pill-link pill-link-wa" href="{_esc(wa_url)}" target="_blank" rel="noopener">
              Send Request on WhatsApp
            </a>
          </div>
          <p style="font-size:0.8rem;color:#6F7E76;margin-top:0.55rem;">{_esc(wa_hint)}</p>
        </div>
        """
    )

    c1, c2, _ = st.columns([1.05, 1, 1.5])
    with c1:
        if st.button("Book Another Appointment", key="btn_secondary_new_booking", width="stretch"):
            st.session_state["last_booking"] = None
            st.rerun()
    with c2:
        if st.button("Return Home", key="btn_subtle_back_home", width="stretch"):
            st.session_state["last_booking"] = None
            _navigate("Home")


def _page_book() -> None:
    _html(
        """
        <div class="section-head">
          <p class="section-kicker">Appointment Request</p>
          <h2 class="section-title">Book an Appointment</h2>
          <p class="section-desc">
            Complete the form below to submit an appointment request with Dr. Manju Gawai
            Homeopathy Clinic. Every submission is recorded as a <strong>booking request</strong>
            until reviewed and approved by the clinic.
          </p>
        </div>
        """
    )

    if st.session_state.get("last_booking"):
        _render_booking_confirmation(st.session_state["last_booking"])
        return

    prefill = st.session_state.get("booking_prefill_concern", config.HEALTH_CONCERN_OPTIONS[0])
    default_concern_idx = (
        config.HEALTH_CONCERN_OPTIONS.index(prefill)
        if prefill in config.HEALTH_CONCERN_OPTIONS
        else 0
    )

    col_form, col_side = st.columns([1.55, 0.85], gap="large")
    with col_form:
        with st.form("appointment_booking_form", clear_on_submit=False):
            st.markdown("#### Patient Details")
            f1, f2 = st.columns([1.6, 0.8])
            with f1:
                patient_name = st.text_input(
                    "Patient Full Name *",
                    max_chars=100,
                    placeholder="Enter patient's full name",
                )
            with f2:
                age = st.number_input(
                    "Age (years) *",
                    min_value=0,
                    max_value=120,
                    value=30,
                    step=1,
                    help="Enter 0 for infants under 1 year of age.",
                )

            f3, f4 = st.columns(2)
            with f3:
                gender = st.selectbox("Gender *", config.GENDER_OPTIONS)
            with f4:
                mobile_number = st.text_input(
                    "Mobile Number (India) *",
                    max_chars=15,
                    placeholder="e.g., 9876543210 or +91 9876543210",
                )

            email = st.text_input(
                "Email Address (Optional)",
                max_chars=120,
                placeholder="name@example.com",
            )

            st.markdown("#### Consultation Preferences")
            health_concern = st.selectbox(
                "Health Concern / Reason for Visit *",
                config.HEALTH_CONCERN_OPTIONS,
                index=default_concern_idx,
            )

            d1, d2 = st.columns(2)
            with d1:
                appointment_date = st.date_input(
                    "Preferred Appointment Date *",
                    value=date.today(),
                    min_value=date.today(),
                    format="DD/MM/YYYY",
                )
            with d2:
                appointment_time = st.selectbox(
                    "Preferred Appointment Time *",
                    config.PREFERRED_TIME_WINDOWS,
                    help="General time preference only. Exact clinic timings will be confirmed by the clinic.",
                )

            visit_type = st.radio(
                "Visit Type *",
                config.VISIT_TYPES,
                horizontal=True,
            )

            additional_notes = st.text_area(
                "Additional Notes (Optional)",
                max_chars=500,
                height=100,
                placeholder="Briefly mention scheduling preferences (avoid unnecessary sensitive medical details).",
            )

            _html(
                f"""
                <div class="notice-box" style="margin:0.8rem 0 0.6rem 0;">
                  <strong>Privacy Notice:</strong> {_esc(config.PRIVACY_NOTICE)}
                </div>
                """
            )
            privacy_consent = st.checkbox(
                "I have read the privacy notice and consent to sharing my contact details for appointment scheduling. *"
            )

            submitted = st.form_submit_button("Confirm Appointment", width="stretch")

        if submitted:
            payload = {
                "patient_name": patient_name,
                "age": age,
                "gender": gender,
                "mobile_number": mobile_number,
                "email": email,
                "health_concern": health_concern,
                "appointment_date": appointment_date,
                "appointment_time": appointment_time,
                "visit_type": visit_type,
                "additional_notes": additional_notes,
                "privacy_consent": privacy_consent,
            }
            result = appointment_manager.create_booking_request(payload)
            if result["success"]:
                st.session_state["last_booking"] = result["appointment"]
                st.session_state["scroll_top"] = True
                st.rerun()
            else:
                if result["error_type"] == "duplicate":
                    existing = result.get("appointment") or {}
                    st.warning(result["errors"][0])
                    if existing.get("appointment_id"):
                        st.info(
                            f"Existing Request ID: **{existing['appointment_id']}** · "
                            f"Status: **{existing.get('status', 'Pending')}**"
                        )
                else:
                    for err in result["errors"]:
                        st.error(err)

    with col_side:
        _html(
            f"""
            <div class="info-card" style="height:auto;">
              <h3 class="serif" style="font-size:1.25rem;margin:0 0 0.85rem 0;">What Happens Next?</h3>
              <div class="info-item">
                <div class="info-ico">{_svg("check_circle", "ico")}</div>
                <div>
                  <p class="info-label">Step 1 · Request Saved</p>
                  <p class="info-val" style="font-weight:400;font-size:0.86rem;">
                    You receive a unique Appointment Request ID immediately upon submission.
                  </p>
                </div>
              </div>
              <div class="info-item">
                <div class="info-ico">{_svg("clock", "ico")}</div>
                <div>
                  <p class="info-label">Step 2 · Clinic Review</p>
                  <p class="info-val" style="font-weight:400;font-size:0.86rem;">
                    The clinic team reviews your preferred date and time window. Your slot is
                    only confirmed after clinic approval.
                  </p>
                </div>
              </div>
              <div class="info-item">
                <div class="info-ico">{_svg("phone", "ico")}</div>
                <div>
                  <p class="info-label">Step 3 · Follow-Up</p>
                  <p class="info-val" style="font-weight:400;font-size:0.86rem;">
                    Optionally share your Request ID via WhatsApp for faster coordination.
                  </p>
                </div>
              </div>
            </div>
            <div class="notice-box" style="margin-top:1rem;">
              <strong>Please Note:</strong> {_esc(config.MEDICAL_DISCLAIMER)}
            </div>
            """
        )


def _page_admin() -> None:
    configured_pw = _get_configured_admin_password()

    _html(
        """
        <div class="section-head-left">
          <p class="section-kicker">Restricted Clinic Portal</p>
          <h2 class="section-title">Admin Dashboard</h2>
          <p class="section-desc">
            Manage appointment requests, filter records, update approval status, and download
            formatted Excel reports.
          </p>
        </div>
        """
    )

    if not configured_pw:
        st.warning(
            "Admin password is not configured yet. To protect patient data, the admin "
            "dashboard stays locked until `ADMIN_PASSWORD` is set via environment variable "
            "or `.streamlit/secrets.toml`."
        )
        _html(
            """
            <div class="info-card" style="height:auto;">
              <h4 class="serif" style="margin:0 0 0.6rem 0;">Quick Setup Instructions</h4>
              <p style="font-size:0.9rem;color:#516159;line-height:1.6;margin:0 0 0.7rem 0;">
                1. Copy <code>.streamlit/secrets.toml.example</code> to
                <code>.streamlit/secrets.toml</code>.<br/>
                2. Replace <code>CHANGE_ME_TO_A_STRONG_PASSWORD</code> with a strong private password.<br/>
                3. Alternatively, set the <code>ADMIN_PASSWORD</code> environment variable before
                launching Streamlit.<br/>
                4. Never commit <code>secrets.toml</code> or appointment database files to GitHub.
              </p>
            </div>
            """
        )
        return

    if not st.session_state.get("admin_authenticated"):
        _, mid, _ = st.columns([1, 1.35, 1])
        with mid:
            _html(
                f"""
                <div class="login-card">
                  <div class="trust-icon" style="margin:0 auto 0.85rem auto;">{_svg("shield", "ico ico-lg")}</div>
                  <h3 class="serif" style="margin:0 0 0.3rem 0;">Clinic Admin Sign In</h3>
                  <p style="font-size:0.88rem;color:#6F7E76;margin:0;">
                    Enter the clinic password stored in Streamlit secrets or environment variables.
                  </p>
                </div>
                """
            )
            with st.form("admin_login_form"):
                pw_input = st.text_input(
                    "Admin Password",
                    type="password",
                    placeholder="Enter admin password",
                )
                login_btn = st.form_submit_button("Sign In to Dashboard", width="stretch")

            if login_btn:
                if st.session_state.get("admin_failed_attempts", 0) >= 8:
                    st.error("Too many unsuccessful attempts in this session. Please refresh to try again.")
                elif pw_input and hmac.compare_digest(pw_input, configured_pw):
                    st.session_state["admin_authenticated"] = True
                    st.session_state["admin_failed_attempts"] = 0
                    st.rerun()
                else:
                    st.session_state["admin_failed_attempts"] = (
                        st.session_state.get("admin_failed_attempts", 0) + 1
                    )
                    st.error("Incorrect password. Please try again.")
        return

    # --- Authenticated Dashboard ---
    top_l, top_r = st.columns([3, 0.7], vertical_alignment="center")
    with top_l:
        _html(
            f"""
            <p style="font-size:0.88rem;color:#516159;margin:0;">
              Signed in to <strong>{_esc(config.CLINIC_NAME)}</strong> · Live SQLite storage
            </p>
            """
        )
    with top_r:
        if st.button("Sign Out", key="btn_secondary_admin_logout", width="stretch"):
            st.session_state["admin_authenticated"] = False
            st.session_state["delete_confirm_id"] = None
            st.rerun()

    metrics = database.get_dashboard_metrics()
    _html(
        f"""
        <div class="kpi-grid">
          <div class="kpi-card kpi-total">
            <p class="kpi-label">Total</p>
            <p class="kpi-num">{metrics["total"]}</p>
          </div>
          <div class="kpi-card kpi-today">
            <p class="kpi-label">Today's Requests</p>
            <p class="kpi-num">{metrics["today_requests"]}</p>
          </div>
          <div class="kpi-card kpi-upcoming">
            <p class="kpi-label">Upcoming</p>
            <p class="kpi-num">{metrics["upcoming_requests"]}</p>
          </div>
          <div class="kpi-card kpi-pending">
            <p class="kpi-label">Pending</p>
            <p class="kpi-num">{metrics["pending"]}</p>
          </div>
          <div class="kpi-card kpi-approved">
            <p class="kpi-label">Approved</p>
            <p class="kpi-num">{metrics["approved"]}</p>
          </div>
          <div class="kpi-card kpi-cancelled">
            <p class="kpi-label">Cancelled</p>
            <p class="kpi-num">{metrics["cancelled"]}</p>
          </div>
        </div>
        """
    )

    # Search & Filter Controls
    with st.container(border=True):
        st.markdown("##### Search & Filter Appointments")
        fc1, fc2, fc3, fc4 = st.columns([1.8, 1.0, 1.0, 0.75], vertical_alignment="bottom")
        with fc1:
            search_query = st.text_input(
                "Search Patient Name / ID / Mobile / Concern",
                placeholder="Type to search...",
                key="admin_search",
            )
        with fc2:
            status_filter = st.selectbox(
                "Appointment Status",
                ["All"] + config.APPOINTMENT_STATUSES,
                key="admin_status_filter",
            )
        with fc3:
            use_date_filter = st.checkbox("Filter by specific date", key="admin_use_date")
            selected_date = None
            if use_date_filter:
                selected_date = st.date_input(
                    "Date",
                    value=date.today(),
                    format="DD/MM/YYYY",
                    key="admin_date_picker",
                ).isoformat()
        with fc4:
            if st.button("Refresh", key="btn_subtle_admin_refresh", width="stretch"):
                st.rerun()

    all_df = appointment_manager.get_appointments_dataframe()
    filtered_df = appointment_manager.get_appointments_dataframe(
        search=search_query,
        status=status_filter,
        exact_date=selected_date,
    )

    # Excel Export Action Bar
    st.markdown("##### Export Excel Reports")
    dl1, dl2, dl_info = st.columns([1.2, 1.25, 1.5], vertical_alignment="center")
    stamp = datetime.now().strftime("%Y%m%d_%H%M")
    with dl1:
        all_xlsx = excel_export.generate_appointments_excel(all_df, report_scope="All Appointments")
        st.download_button(
            label="⬇ Download Excel Report (All)",
            data=all_xlsx,
            file_name=f"clinic_appointments_all_{stamp}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            width="stretch",
        )
    with dl2:
        scope_parts = []
        if status_filter != "All":
            scope_parts.append(f"Status: {status_filter}")
        if selected_date:
            scope_parts.append(f"Date: {selected_date}")
        if search_query.strip():
            scope_parts.append(f"Search: {search_query.strip()}")
        filtered_scope = "Filtered (" + ", ".join(scope_parts) + ")" if scope_parts else "Filtered (Matches All)"
        filtered_xlsx = excel_export.generate_appointments_excel(filtered_df, report_scope=filtered_scope)
        st.download_button(
            label=f"⬇ Download Filtered ({len(filtered_df)})",
            data=filtered_xlsx,
            file_name=f"clinic_appointments_filtered_{stamp}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            width="stretch",
        )
    with dl_info:
        st.caption(
            f"Showing **{len(filtered_df)}** of **{len(all_df)}** records · "
            f"Completed: **{metrics['completed']}**"
        )

    # Appointments Table
    st.markdown("##### Appointment Records")
    if filtered_df.empty:
        st.info("No appointment records match the current filters.")
    else:
        st.dataframe(
            filtered_df,
            width="stretch",
            hide_index=True,
            column_config={
                "Age": st.column_config.NumberColumn("Age", width="small"),
                "Mobile Number": st.column_config.TextColumn("Mobile Number", width="medium"),
                "Appointment ID": st.column_config.TextColumn("Appointment ID", width="medium"),
                "Appointment Status": st.column_config.TextColumn("Status", width="small"),
                "Additional Notes": st.column_config.TextColumn("Additional Notes", width="large"),
            },
        )

    # Individual Record Inspector & Status Management
    if not filtered_df.empty:
        st.markdown("##### Inspect & Manage Individual Appointment")
        options = [
            f"{row['Appointment ID']} — {row['Patient Name']} ({row['Appointment Date']} · {row['Appointment Status']})"
            for _, row in filtered_df.iterrows()
        ]
        chosen_label = st.selectbox("Select Appointment Record", options, key="admin_selected_appt")
        chosen_id = chosen_label.split(" — ")[0].strip()
        record = database.get_appointment_by_id(chosen_id)

        if record:
            status_val = str(record.get("status", "Pending"))
            _html(
                f"""
                <div class="detail-card">
                  <div style="display:flex;flex-wrap:wrap;justify-content:space-between;align-items:center;gap:0.6rem;margin-bottom:0.9rem;">
                    <div>
                      <h4 class="serif" style="margin:0;font-size:1.3rem;">{_esc(record.get("patient_name"))}</h4>
                      <p style="margin:0.15rem 0 0 0;font-size:0.84rem;color:#6F7E76;">
                        ID: <strong>{_esc(record.get("appointment_id"))}</strong> ·
                        Submitted: {_esc(record.get("booking_timestamp"))}
                      </p>
                    </div>
                    <span class="status-pill status-{_esc(status_val)}">{_esc(status_val)}</span>
                  </div>
                  <div class="confirm-grid">
                    <div class="confirm-cell">
                      <p class="confirm-cell-lbl">Age / Gender</p>
                      <p class="confirm-cell-val">{_esc(record.get("age"))} yrs · {_esc(record.get("gender"))}</p>
                    </div>
                    <div class="confirm-cell">
                      <p class="confirm-cell-lbl">Mobile Number</p>
                      <p class="confirm-cell-val">{_esc(record.get("mobile_number"))}</p>
                    </div>
                    <div class="confirm-cell">
                      <p class="confirm-cell-lbl">Email</p>
                      <p class="confirm-cell-val">{_esc(record.get("email") or "Not provided")}</p>
                    </div>
                    <div class="confirm-cell">
                      <p class="confirm-cell-lbl">Preferred Date</p>
                      <p class="confirm-cell-val">{_esc(appointment_manager.format_display_date(str(record.get("appointment_date"))))}</p>
                    </div>
                    <div class="confirm-cell">
                      <p class="confirm-cell-lbl">Preferred Time</p>
                      <p class="confirm-cell-val">{_esc(record.get("appointment_time"))}</p>
                    </div>
                    <div class="confirm-cell">
                      <p class="confirm-cell-lbl">Visit Type</p>
                      <p class="confirm-cell-val">{_esc(record.get("visit_type"))}</p>
                    </div>
                  </div>
                  <div style="margin-top:0.9rem;font-size:0.9rem;color:#33453D;">
                    <strong>Health Concern:</strong> {_esc(record.get("health_concern"))}<br/>
                    <strong>Additional Notes:</strong> {_esc(record.get("additional_notes") or "None provided")}
                  </div>
                </div>
                """
            )

            act1, act2 = st.columns([1.25, 1], gap="medium")
            with act1:
                with st.container(border=True):
                    st.markdown("**Update Status**")
                    current_idx = (
                        config.APPOINTMENT_STATUSES.index(status_val)
                        if status_val in config.APPOINTMENT_STATUSES
                        else 0
                    )
                    new_status = st.selectbox(
                        "New Status",
                        config.APPOINTMENT_STATUSES,
                        index=current_idx,
                        key=f"status_select_{chosen_id}",
                        label_visibility="collapsed",
                    )
                    if st.button("Save Status Update", key=f"btn_primary_save_status_{chosen_id}", width="stretch"):
                        if database.update_appointment_status(chosen_id, new_status):
                            st.success(f"Updated {chosen_id} to **{new_status}**.")
                            st.rerun()
                        else:
                            st.error("Unable to update record. It may have been removed.")

            with act2:
                with st.container(border=True):
                    st.markdown("**Delete Appointment**")
                    confirm_del = st.checkbox(
                        f"Confirm permanent deletion of {chosen_id}",
                        key=f"confirm_del_{chosen_id}",
                    )
                    if st.button(
                        "Delete Permanently",
                        key=f"btn_danger_delete_{chosen_id}",
                        width="stretch",
                        disabled=not confirm_del,
                    ):
                        if database.delete_appointment(chosen_id):
                            st.success(f"Appointment {chosen_id} deleted.")
                            st.rerun()
                        else:
                            st.error("Record could not be deleted.")

            # Admin-only WhatsApp patient follow-up link
            patient_mobile = str(record.get("mobile_number", ""))
            if appointment_manager.is_valid_indian_mobile(patient_mobile):
                followup_msg = (
                    f"Hello {record.get('patient_name', '')}, this is {config.CLINIC_NAME} "
                    f"regarding your appointment request ({chosen_id}) for "
                    f"{record.get('appointment_date', '')} ({record.get('appointment_time', '')}). "
                    f"Current status: {status_val}."
                )
                patient_wa_url = f"https://wa.me/91{patient_mobile}?text={quote(followup_msg)}"
                _html(
                    f"""
                    <div class="link-btn-row" style="margin-top:0.65rem;">
                      <a class="pill-link pill-link-wa" href="{_esc(patient_wa_url)}" target="_blank" rel="noopener">
                        Message Patient on WhatsApp
                      </a>
                    </div>
                    """
                )

    _html(
        f"""
        <div class="notice-box" style="margin-top:1.8rem;">
          <strong>Storage &amp; Security Note:</strong> {_esc(config.STORAGE_NOTICE)}
        </div>
        """
    )


# ---------------------------------------------------------------------------
# App Entry Point
# ---------------------------------------------------------------------------
def main() -> None:
    _init_session_state()
    _inject_styles()
    _scroll_to_top_if_needed()
    _render_navbar()

    page = st.session_state["current_page"]
    routes = {
        "Home": _page_home,
        "About": _page_about,
        "Services": _page_services,
        "Reviews": _page_reviews,
        "Contact": _page_contact,
        "Book": _page_book,
        "Admin": _page_admin,
    }
    routes.get(page, _page_home)()
    _render_footer()


if __name__ == "__main__":
    main()
