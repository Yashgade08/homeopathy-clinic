# Dr. Manju Gawai Homeopathy Clinic — Website & Appointment Portal

A modern, responsive, premium healthcare website built with **Python**, **Streamlit**, **Pandas**, **SQLite**, and **OpenPyXL** for **Dr. Manju Gawai Homeopathy Clinic** (Avdoot Nagar, Nagpur, Maharashtra, India).

> *"Natural Care. Personal Attention. Healthier Living."*

---

## Key Features

- **Editorial Botanical Healthcare Design**: Custom CSS overriding Streamlit's default look with Playfair Display headings, DM Sans body typography, sage green / forest green / warm beige palette, rounded cards, smooth hover animations, and bespoke SVG icons.
- **Full Clinic Website Sections**:
  - Hero section with clinic visual placeholder, trust indicators, and primary CTAs
  - About Dr. Manju Gawai (10+ years of experience, women's health, fertility/infertility consultations, holistic care)
  - 10 consultation service cards with non-claiming descriptions and medical disclaimers
  - Appointment Booking Request form with strict validation, Indian mobile number checks, duplicate prevention, privacy notice + consent, unique request ID, and WhatsApp follow-up link
  - Patient Reviews section with clearly marked sample placeholders and configurable Google Review links (no fabricated reviews or ratings)
  - Clinic Location with embedded Google Maps search iframe for *Avdoot Nagar, Nagpur, Maharashtra, India* and Directions link
  - Editable Contact section & responsive Footer with dynamic copyright year
- **Password-Protected Admin Dashboard**:
  - Protected via `ADMIN_PASSWORD` stored in `.streamlit/secrets.toml` or environment variables (constant-time verification, never hardcoded)
  - Live KPI metrics: Total, Today's Requests, Upcoming, Pending, Approved, Cancelled (plus Completed count)
  - Search & filter by name/ID/mobile/concern, status, and specific date
  - Update appointment status, inspect full individual details, send WhatsApp follow-up, and delete records with confirmation
- **Professional Excel Export (`.xlsx`)**:
  - Download **All Appointments** or **Filtered Appointments**
  - Formatted Forest Green headers, borders, alternating row shading, status color coding, frozen header row, Excel AutoFilter, auto-fitted column widths, landscape print setup, formula-injection protection, and an executive **Report Summary** tab

---

## Project Structure

```text
dr_manju_gawai_clinic/
│
├── app.py                          # Main Streamlit UI & custom CSS
├── database.py                     # Parameterized SQLite persistence layer
├── appointment_manager.py          # Validation, booking logic & WhatsApp helpers
├── excel_export.py                 # Styled Pandas + OpenPyXL .xlsx exporter
├── config.py                       # Editable brand, contact, services & links
├── requirements.txt                # Python dependencies
├── .gitignore                      # Protects secrets, DB files & Excel exports
├── .streamlit/
│   ├── config.toml                 # Light botanical theme & server config
│   └── secrets.toml.example        # Template for admin password
├── assets/
│   ├── doctor_placeholder.jpg      # Replace with actual doctor photograph
│   └── clinic_banner.jpg           # Editorial clinic hero banner
└── README.md
```

---

## Local Setup & Running

### 1. Install Dependencies
```bash
cd dr_manju_gawai_clinic
pip install -r requirements.txt
```

### 2. Configure Admin Password (Required for Admin Dashboard)
Option A — **Streamlit Secrets** (recommended locally):
```bash
cp .streamlit/secrets.toml.example .streamlit/secrets.toml
```
*(On Windows PowerShell: `Copy-Item .streamlit/secrets.toml.example .streamlit/secrets.toml`)*

Edit `.streamlit/secrets.toml` and replace `CHANGE_ME_TO_A_STRONG_PASSWORD` with your own strong password.

Option B — **Environment Variable**:
```powershell
$env:ADMIN_PASSWORD = "your-strong-password"
```
*(Linux/macOS: `export ADMIN_PASSWORD="your-strong-password"`)*

### 3. Run the Application
```bash
streamlit run app.py
```

---

## Customizing Clinic Details Before Going Live

Open `config.py` and replace the clearly marked placeholders with verified details:

1. **Phone & WhatsApp Number**: `PHONE_DISPLAY`, `PHONE_NUMBER_DIGITS`, `WHATSAPP_NUMBER_DIGITS` (country code + digits, e.g., `"9198XXXXXXXX"`)
2. **Email & Timings**: `EMAIL_DISPLAY`, `EMAIL_ADDRESS`, `CLINIC_TIMINGS`, and `PREFERRED_TIME_WINDOWS`
3. **Street Address**: `STREET_ADDRESS_PLACEHOLDER` and update map query/URLs once exact pin is supplied
4. **Google Reviews**: `GOOGLE_REVIEWS_READ_URL` and `GOOGLE_REVIEWS_WRITE_URL`
5. **Verified Reviews**: Replace `SAMPLE_TESTIMONIALS` only with real reviews collected with written patient consent
6. **Doctor Photograph**: Replace `assets/doctor_placeholder.jpg` with Dr. Manju Gawai's actual portrait (same filename)

---

## Security, Privacy & Production Storage Notes

- All SQL queries in `database.py` use parameterized `?` placeholders.
- `ADMIN_PASSWORD` is never hardcoded or exposed in frontend code.
- Never commit `.streamlit/secrets.toml`, `data/clinic_appointments.db`, or exported `.xlsx` files to GitHub (already excluded via `.gitignore`).
- **SQLite Storage Notice**: Local SQLite (`data/clinic_appointments.db`) is suitable for a single-instance or small clinic deployment. On ephemeral cloud hosts (such as Streamlit Community Cloud), local files may reset on container restarts. For production hosting, migrate to a persistent managed database (e.g., PostgreSQL / Supabase / Neon) with automated encrypted backups and role-based access control.
- **Deployment Checklist** (Streamlit Community Cloud / Render / Railway):
  1. Push code (excluding secrets and `data/`) to a private repository.
  2. Add `ADMIN_PASSWORD` in your platform's Secrets / Environment Variables settings.
  3. Set up HTTPS (provided by default on major cloud hosts) and regular database backups.

---

## Medical Disclaimer

Homeopathic consultations are complementary in nature and do not guarantee specific outcomes or cures. They do not replace necessary evidence-based medical evaluation, diagnostic testing, prescribed treatment, or emergency medical care.
