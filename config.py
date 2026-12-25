"""Central configuration for Dr. Manju Gawai Homeopathy Clinic.

Edit the placeholders below to add the clinic's verified contact details,
street address, clinic timings, and Google review links before going live.
Do NOT store passwords or secret keys in this file.
"""

import os
from pathlib import Path
from typing import Dict, List

BASE_DIR = Path(__file__).resolve().parent
ASSETS_DIR = BASE_DIR / "assets"
DATA_DIR = Path(os.environ.get("DATA_DIR", str(BASE_DIR / "data")))
DATABASE_PATH = Path(os.environ.get("DATABASE_PATH", str(DATA_DIR / "clinic_appointments.db")))

DOCTOR_IMAGE_PATH = ASSETS_DIR / "doctor_placeholder.jpg"
CLINIC_BANNER_PATH = ASSETS_DIR / "clinic_banner.jpg"

# ---------------------------------------------------------------------------
# Brand & Identity (verified details only — do not invent credentials/counts)
# ---------------------------------------------------------------------------
BRAND_TITLE = "Dr. Manju Gawai"
BRAND_SUBTITLE = "Homeopathy Clinic"
CLINIC_NAME = "Dr. Manju Gawai Homeopathy Clinic"
DOCTOR_NAME = "Dr. Manju Gawai"
TAGLINE = "Natural Care. Personal Attention. Healthier Living."
EXPERIENCE_BADGE = "10+ Years of Experience"

# Public site URL & optional Google Search Console verification token
SITE_URL = os.environ.get("SITE_URL", "https://dr-manju-gawai-clinic.up.railway.app").rstrip("/")
GOOGLE_SITE_VERIFICATION = os.environ.get("GOOGLE_SITE_VERIFICATION", "").strip()

# ---------------------------------------------------------------------------
# Location (Avdoot Nagar, Nagpur — update street details when ready)
# ---------------------------------------------------------------------------
LOCATION_SHORT = "Avdoot Nagar, Nagpur"
LOCATION_FULL = "Avdoot Nagar, Nagpur, Maharashtra, India"
STREET_ADDRESS_PLACEHOLDER = "[Add street / building address in config.py]"

GOOGLE_MAPS_QUERY = "Avdoot Nagar, Nagpur, Maharashtra, India"
GOOGLE_MAPS_EMBED_URL = (
    "https://maps.google.com/maps?q=Avdoot%20Nagar%2C%20Nagpur%2C%20Maharashtra%2C%20India"
    "&t=&z=14&ie=UTF8&iwloc=&output=embed"
)
GOOGLE_MAPS_DIRECTIONS_URL = (
    "https://www.google.com/maps/dir/?api=1&destination="
    "Avdoot%20Nagar%2C%20Nagpur%2C%20Maharashtra%2C%20India"
)
GOOGLE_MAPS_SEARCH_URL = (
    "https://www.google.com/maps/search/?api=1&query="
    "Avdoot%20Nagar%2C%20Nagpur%2C%20Maharashtra%2C%20India"
)

# ---------------------------------------------------------------------------
# Editable Contact Details
# ---------------------------------------------------------------------------
PHONE_NUMBER_DIGITS = "+919623448537"  # e.g., "+91XXXXXXXXXX"
PHONE_DISPLAY = "+91 96234 48537"

WHATSAPP_NUMBER_DIGITS = "919623448537"  # Digits only with country code, e.g., "91XXXXXXXXXX"
WHATSAPP_DISPLAY = "+91 96234 48537"

EMAIL_ADDRESS = "dr.manjugawai41@gmail.com"  # e.g., "clinic@example.com"
EMAIL_DISPLAY = "dr.manjugawai41@gmail.com"

CLINIC_TIMINGS = "9:00 AM – 10:00 PM"

# ---------------------------------------------------------------------------
# Google Reviews Links (supply actual clinic URLs once available)
# ---------------------------------------------------------------------------
GOOGLE_REVIEWS_READ_URL = ""  # e.g., "https://g.page/..."
GOOGLE_REVIEWS_WRITE_URL = ""  # e.g., "https://g.page/r/.../review"

# ---------------------------------------------------------------------------
# Appointment Settings
# ---------------------------------------------------------------------------
APPOINTMENT_STATUSES: List[str] = [
    "Pending",
    "Approved",
    "Completed",
    "Cancelled",
]

VISIT_TYPES: List[str] = [
    "First Visit",
    "Follow-up",
]

GENDER_OPTIONS: List[str] = [
    "Female",
    "Male",
    "Other",
    "Prefer not to say",
]

# Verified clinic timings: 9:00 AM – 10:00 PM (exact slot confirmed by clinic)
PREFERRED_TIME_WINDOWS: List[str] = [
    "9:00 AM – 11:00 AM",
    "11:00 AM – 1:00 PM",
    "1:00 PM – 4:00 PM",
    "4:00 PM – 7:00 PM",
    "7:00 PM – 10:00 PM",
    "Flexible (9:00 AM – 10:00 PM)",
]

TRUST_INDICATORS: List[Dict[str, str]] = [
    {
        "title": "10+ Years of Experience",
        "subtitle": "Dedicated homeopathic consultations",
        "icon": "award",
    },
    {
        "title": "Personalized Consultations",
        "subtitle": "Individual case-taking and care",
        "icon": "heart",
    },
    {
        "title": "Multiple Health Concerns",
        "subtitle": "General, women's, fertility & family care",
        "icon": "leaf",
    },
    {
        "title": "Patient-Centred Approach",
        "subtitle": "Thoughtful listening and clear guidance",
        "icon": "compass",
    },
]

# ---------------------------------------------------------------------------
# Services (careful, non-claiming, patient-friendly wording)
# ---------------------------------------------------------------------------
SERVICES: List[Dict[str, str]] = [
    {
        "title": "General Health Consultation",
        "description": (
            "Individualized homeopathic consultations for everyday and recurring "
            "wellness concerns, taking time to understand your overall health history."
        ),
        "icon": "stethoscope",
        "tag": "Primary Care",
    },
    {
        "title": "Women's Health",
        "description": (
            "Respectful, private consultations focused on women's health across life "
            "stages, including menstrual concerns and general hormonal wellness."
        ),
        "icon": "flower",
        "tag": "Specialized Focus",
    },
    {
        "title": "Fertility and Infertility Consultation",
        "description": (
            "Compassionate, personalized consultations supporting individuals and couples "
            "navigating fertility-related concerns alongside appropriate medical care."
        ),
        "icon": "sparkle",
        "tag": "Specialized Focus",
    },
    {
        "title": "Skin and Hair Concerns",
        "description": (
            "Thoughtful case-taking for common skin and hair concerns, considering "
            "lifestyle, routine, and individual health patterns."
        ),
        "icon": "droplet",
        "tag": "Wellness",
    },
    {
        "title": "Digestive Health",
        "description": (
            "Personalized consultations for digestive discomfort and irregular routines, "
            "paired with practical lifestyle conversation."
        ),
        "icon": "leaf",
        "tag": "Wellness",
    },
    {
        "title": "Respiratory Health",
        "description": (
            "Supportive consultations for seasonal and ongoing respiratory concerns, "
            "always advising prompt medical evaluation when clinically needed."
        ),
        "icon": "wind",
        "tag": "Wellness",
    },
    {
        "title": "Joint and Muscle Concerns",
        "description": (
            "Holistic consultations considering comfort, mobility, daily posture, and "
            "individual health context for joint and muscle concerns."
        ),
        "icon": "activity",
        "tag": "Comfort & Care",
    },
    {
        "title": "Stress and Sleep Concerns",
        "description": (
            "Calm, attentive consultations addressing stress, fatigue, and sleep "
            "disturbances with a whole-person perspective."
        ),
        "icon": "moon",
        "tag": "Mind & Rest",
    },
    {
        "title": "Child Health Consultation",
        "description": (
            "Gentle, parent-guided consultations tailored for children's general wellness "
            "concerns, complementing routine pediatric care."
        ),
        "icon": "sun",
        "tag": "Family Care",
    },
    {
        "title": "Other Health Concerns",
        "description": (
            "Speak directly with Dr. Manju Gawai about other personal health questions "
            "to understand how a homeopathic consultation may fit your care plan."
        ),
        "icon": "plus",
        "tag": "Consultation",
    },
]

HEALTH_CONCERN_OPTIONS: List[str] = [service["title"] for service in SERVICES]

# ---------------------------------------------------------------------------
# Placeholder Testimonials (clearly labeled — NO fabricated real reviews)
# Replace entries below with verified reviews after obtaining patient consent.
# ---------------------------------------------------------------------------
SAMPLE_TESTIMONIALS: List[Dict[str, str]] = [
    {
        "label": "Sample Placeholder 01",
        "author": "Verified Patient Name (To Be Added)",
        "visit_context": "Replace after written patient consent",
        "quote": (
            "This space is reserved for a genuine, consented patient review describing "
            "their consultation experience, clinic comfort, and communication with "
            "Dr. Manju Gawai."
        ),
    },
    {
        "label": "Sample Placeholder 02",
        "author": "Verified Patient Name (To Be Added)",
        "visit_context": "Replace after written patient consent",
        "quote": (
            "Sample placeholder card for development preview only. Do not publish "
            "sample text as an actual patient testimonial or claim specific outcomes."
        ),
    },
    {
        "label": "Sample Placeholder 03",
        "author": "Verified Patient Name (To Be Added)",
        "visit_context": "Replace after written patient consent",
        "quote": (
            "Connect your clinic's official Google Business review link in config.py "
            "so visitors can read authentic public feedback or leave a new review."
        ),
    },
]

# ---------------------------------------------------------------------------
# Compliance Disclaimers & Privacy Notice
# ---------------------------------------------------------------------------
MEDICAL_DISCLAIMER = (
    "Homeopathic consultations are complementary in nature and do not guarantee "
    "specific outcomes or cures. They do not replace necessary evidence-based "
    "medical evaluation, diagnostic testing, prescribed conventional treatment, "
    "or emergency medical care. For urgent or severe symptoms, please seek "
    "immediate emergency medical attention."
)

PRIVACY_NOTICE = (
    "By submitting this form, you consent to Dr. Manju Gawai Homeopathy Clinic "
    "storing your contact details and preferred appointment information solely "
    "for scheduling and follow-up communication. Please avoid entering "
    "unnecessary sensitive medical records in the notes field."
)

STORAGE_NOTICE = (
    "Appointment records are stored locally in SQLite for this deployment. "
    "For multi-user or cloud production hosting, migrate to a persistent "
    "managed database with automated encrypted backups."
)
