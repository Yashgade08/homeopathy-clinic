"""Inject clinic SEO meta tags and MedicalClinic JSON-LD into Streamlit's index.html.

Runs safely and idempotently before `streamlit run app.py` on deployment so
Google Search crawlers and WhatsApp link previews receive the clinic's real
title, description, Open Graph tags, and structured data in the initial HTML.
"""

from __future__ import annotations

import html
import json
import re
from pathlib import Path
from typing import Optional

import config

_START_MARKER = "<!-- DMG_SEO_START -->"
_END_MARKER = "<!-- DMG_SEO_END -->"


def build_seo_block() -> str:
    """Build verified SEO meta tags and Schema.org MedicalClinic JSON-LD."""
    title = f"{config.CLINIC_NAME} | {config.LOCATION_SHORT}"
    description = (
        f"{config.CLINIC_NAME} in {config.LOCATION_FULL}. "
        f"{config.EXPERIENCE_BADGE} offering personalized homeopathic consultations "
        "for general health, women's health, fertility-related concerns, skin, hair, "
        f"digestive, respiratory, stress, and child wellness. Open {config.CLINIC_TIMINGS}."
    )
    site_url = config.SITE_URL

    # Only include verified details — no fabricated street address, ratings, or credentials.
    schema = {
        "@context": "https://schema.org",
        "@type": "MedicalClinic",
        "name": config.CLINIC_NAME,
        "description": description,
        "url": site_url,
        "medicalSpecialty": "Homeopathic",
        "address": {
            "@type": "PostalAddress",
            "addressLocality": config.LOCATION_SHORT,
            "addressRegion": "Maharashtra",
            "addressCountry": "IN",
        },
    }
    if config.PHONE_NUMBER_DIGITS.strip():
        schema["telephone"] = config.PHONE_NUMBER_DIGITS.strip()
    if config.EMAIL_ADDRESS.strip():
        schema["email"] = config.EMAIL_ADDRESS.strip()

    lines = [
        _START_MARKER,
        f'<meta name="description" content="{html.escape(description, quote=True)}" />',
        '<meta name="robots" content="index, follow" />',
        (
            '<meta name="keywords" content="Dr. Manju Gawai, Homeopathy Clinic Nagpur, '
            'Avdoot Nagar homeopathy, homeopathic consultation Nagpur, women\'s health '
            'homeopathy, fertility consultation Nagpur" />'
        ),
        f'<link rel="canonical" href="{html.escape(site_url, quote=True)}/" />',
        '<meta property="og:type" content="website" />',
        f'<meta property="og:title" content="{html.escape(title, quote=True)}" />',
        f'<meta property="og:description" content="{html.escape(description, quote=True)}" />',
        f'<meta property="og:url" content="{html.escape(site_url, quote=True)}/" />',
        f'<meta property="og:site_name" content="{html.escape(config.CLINIC_NAME, quote=True)}" />',
        '<meta name="twitter:card" content="summary" />',
        f'<meta name="twitter:title" content="{html.escape(title, quote=True)}" />',
        f'<meta name="twitter:description" content="{html.escape(description, quote=True)}" />',
    ]

    if config.GOOGLE_SITE_VERIFICATION:
        lines.append(
            f'<meta name="google-site-verification" content="{html.escape(config.GOOGLE_SITE_VERIFICATION, quote=True)}" />'
        )

    schema_json = json.dumps(schema, ensure_ascii=False).replace("</", "<\\/")
    lines.append(f'<script type="application/ld+json">{schema_json}</script>')
    lines.append(_END_MARKER)
    return "\n    ".join(lines)


def patch_index_html(index_path: Optional[Path] = None) -> bool:
    """Idempotently inject SEO metadata into Streamlit's static index.html."""
    if index_path is None:
        import streamlit

        index_path = Path(streamlit.__file__).resolve().parent / "static" / "index.html"

    if not index_path.exists():
        print(f"[inject_seo] index.html not found at {index_path}; skipping.")
        return False

    original = index_path.read_text(encoding="utf-8")
    updated = original

    title = f"{config.CLINIC_NAME} | {config.LOCATION_SHORT}"
    updated = re.sub(
        r"<title>.*?</title>",
        f"<title>{html.escape(title)}</title>",
        updated,
        count=1,
        flags=re.IGNORECASE | re.DOTALL,
    )

    seo_block = build_seo_block()
    marker_pattern = re.compile(
        re.escape(_START_MARKER) + r".*?" + re.escape(_END_MARKER),
        flags=re.DOTALL,
    )
    if marker_pattern.search(updated):
        updated = marker_pattern.sub(seo_block, updated, count=1)
    elif "</head>" in updated:
        updated = updated.replace("</head>", f"    {seo_block}\n  </head>", 1)
    else:
        print("[inject_seo] </head> tag not found; skipping.")
        return False

    if updated != original:
        index_path.write_text(updated, encoding="utf-8")
        print(f"[inject_seo] Updated SEO metadata in {index_path}")
    else:
        print(f"[inject_seo] SEO metadata already up to date in {index_path}")
    return True


if __name__ == "__main__":
    try:
        patch_index_html()
    except Exception as exc:
        # Never block Streamlit startup if patching fails in any environment.
        print(f"[inject_seo] Warning: skipped SEO injection ({exc})")
