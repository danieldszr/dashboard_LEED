from datetime import date, datetime, timedelta, time
from html import escape
from io import BytesIO
from pathlib import Path
import io
import re
import zipfile

import requests
import streamlit as st
from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Mm, Pt, RGBColor
from PIL import Image, ImageDraw, ImageFont, ImageOps
from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import mm
from reportlab.lib.utils import ImageReader
from reportlab.platypus import (
    Paragraph,
    Image as ReportImage,
    SimpleDocTemplate,
    Spacer,
    Table,
    TableStyle,
)

try:
    from pillow_heif import register_heif_opener
    register_heif_opener()
    HEIF_SUPPORTED = True
except ImportError:
    HEIF_SUPPORTED = False

BASE_DIR = Path(__file__).resolve().parent
LOGO_PATH = BASE_DIR / "GET-Consulting-LOGO.jpg"

ADDITIONAL_SECTION_TITLE = "Misure addizionali / Additional measures (CAM dm 23.06.2022 n.256 – criteri 2.6)"

CHECKLIST_DATA = {
    "ESC Inspection Checklist": [
        "Recinzione (SE- 1) / Perimeter control: silt fence",
        "Pulizia delle strade (SE-7) / Street Sweeping and Vacuuming",
        "Protezione tombini (SE-10) / Storm drain inlet protection",
        "Entrata-uscita stabilizzata (TC-1) / Stabilized Construction Entry-Exit",
        "Piste di cantiere stabilizzata (TC-2) / Stabilized Construction roadway",
        "Lavaggio ruote (TC-3) / Tire wash",
        "Controllo delle polveri (EC-3) / Dust control",
        "Scarico e stoccaggio materiali (WM-1) / Material delivery and storage",
        "Gestione dei cumuli (WM-3) / Stockpile management",
        "Gestione dei rifiuti solidi (WM-5) / Solid waste management",
        "Lavaggio del calcestruzzo (WM-8) / Concrete waste management",
        "Rifornimento di veicoli e mezzi (NS-9) / Vehicle and equipment fueling",
        "Protezione della vegetazione esistente (EC-2) / Preservation of Existing Vegetation",
    ],
    ADDITIONAL_SECTION_TITLE: [
        "Uso efficiente dell’energia in cantiere (CAM 2.6.1) / Efficient use on energy on construction site",
        "Abbattimento delle emissioni gassose delle macchine (CAM 2.6.1) / Reduction of gaseous emissions from machines",
        "Risparmio idrico (CAM 2.6.1) / Water saving",
        "Conservazione dello strato superficiale del terreno (CAM 2.6.2) / Preservation of the soil surface layer",
        "Rinterri e riempimenti (CAM 2.6.3) / Backfills and fills",
    ],
    "CDWM Inspection Checklist": [
        "Identificazione di un’area dedicata all’interno del cantiere destinata allo stoccaggio e separazione dei rifiuti di costruzione. / Identification of a dedicated area inside the construction site for the storage and separation of construction waste",
        "I rifiuti pericolosi sono stoccati separatamente e opportunamente segnalati. / Hazardous waste is stored separately and properly reported.",
        "I cassoni/ cumuli omogeni dei rifiuti sono opportunamente contrassegnati da cartellonistica indicante il codice CER. / Homogeneous waste bins are properly identified by signage indicating the CER code.",
        "L’area di raccolta dei rifiuti è mantenuta pulita e ordinata. / Waste collection area is properly kept clean and organized.",
        "Cestini per la raccolta differenziata dei rifiuti prodotti dai lavoratori sono presenti in sito. / Bins for recycling waste produced by workers are present on site."
    ],
    "IAQ Inspection Checklist": [
        "I prodotti chimici sono stoccati in contenitori sigillati e chiaramente identificati. / Chemicals are stored in sealed and clearly identified containers",
        "I prodotti chimici sono stoccati in aree ventilate e/o a diretto contatto con l’esterno. / Chemicals are stored in naturally ventilated areas and/or directly linked to outside areas.",
        "I materiali sono forniti in cantiere con proprio imballaggio. / Building materials are delivered on site with proper packaging.",
        "I materiali isolanti, cartongessi, etc. sono stoccati in luoghi asciutti, coperti e sollevati da terra ai fini di proteggerli dall’umidità e sporcizia. / Porous and absorbing materials (insulation, plaster boards,..) are stored in dry covered areas, packaged and raised up from the floor to protect them from dirt and moisture.",
        "Utilizzo di appropriate procedure anti-polvere. / Procedures to avoid dust are implemented.",
        "Delimitazione aree per lavorazioni che producono polvere. / Delimitation of area for activities that produce dust.",
        "Divieto di fumo correttamente indicato. / Smoking ban is clearly indicated.",
        "Aree fumatori delimitate. / Bounded smoking areas.",
        "Le apparecchiature degli impianti HVAC sono consegnate sigillate con i propri imballaggi. / HVAC systems equipment and components are delivered on site with proper packaging.",
        "Le apparecchiature ed i canali sono debitamente stoccati prima dell'installazione in modo da prevenire contaminazione da polveri e umidità. / HVAC systems equipment and components (ducts) are properly stored on site before installation to prevent dust and moisture contamination.",
        "Le apparecchiature ed i canali sono debitamente sigillati con plastica o simile dopo l'installazione a prevenire contaminazione da polveri e umidità. / HVAC systems equipment and components (ducts) are properly sealed with taped plastic after installation to prevent dust and moisture contamination."
    ]
}

CHECKLIST_FILENAME_MAP = {
    "ESC Inspection Checklist": "ESC",
    "CDWM Inspection Checklist": "CDWM",
    "IAQ Inspection Checklist": "IAQ",
}


def _build_report_title(active_checklists: dict) -> str:
    checklist_codes = [
        code
        for section, code in CHECKLIST_FILENAME_MAP.items()
        if section in active_checklists
    ]
    checklist_suffix = "/".join(checklist_codes)
    return (
        f"Ispezione di cantiere LEED · {checklist_suffix} / "
        f"LEED · {checklist_suffix} Site Inspection"
    )


STATUSES = ("Da verificare / TBD", "Sì / Yes", "No", "N/A")

# Paleta corporativa contemporánea manteniendo #4FA8BA
TEAL_HEX = "4FA8BA"
HEADER_BG_HEX = "F1F5F9"
LABEL_BG_HEX = "EEF7F9"
NOTE_BG_HEX = "F8FAFC"
BORDER_HEX = "E2E8F0"
TEXT_DARK_HEX = "0F172A"

GREEN_HEX = "ECFDF5"
RED_HEX = "FEF2F2"

GREEN_FILL = colors.HexColor(f"#{GREEN_HEX}")
RED_FILL = colors.HexColor(f"#{RED_HEX}")
HEADER_TEAL = colors.HexColor(f"#{TEAL_HEX}")
HEADER_BG = colors.HexColor(f"#{HEADER_BG_HEX}")
LABEL_BG = colors.HexColor(f"#{LABEL_BG_HEX}")
NOTE_BG = colors.HexColor(f"#{NOTE_BG_HEX}")
BORDER_COLOR = colors.HexColor(f"#{BORDER_HEX}")
TEXT_DARK = colors.HexColor(f"#{TEXT_DARK_HEX}")

BMP_INSTALLED_COLORS = {
    "Sì / Yes": GREEN_FILL,
    "No": RED_FILL,
}

BMP_MAINTENANCE_COLORS = {
    "Sì / Yes": RED_FILL,
    "No": GREEN_FILL,
}

BMP_INSTALLED_HEX = {
    "Sì / Yes": GREEN_HEX,
    "No": RED_HEX,
}

BMP_MAINTENANCE_HEX = {
    "Sì / Yes": RED_HEX,
    "No": GREEN_HEX,
}

INSPECTORS_DIRECTORY = {
    "Alessandra Viotti": {
        "email": "alessandra.viotti@get-consulting.it",
        "title": "LEED AP",
    },
    "Andrea Pizza": {
        "email": "andrea.pizza@get-consulting.it",
        "title": "Sustainability consultant",
    },
    "Daniel Suarez": {
        "email": "daniel.suarez@get-consulting.it",
        "title": "Sustainability consultant",
    },
    "Daniele Guglielmino": {
        "email": "daniele.guglielmino@get-consulting.it",
        "title": "LEED AP",
    },
    "Dario Prando": {
        "email": "dario.prando@get-consulting.it",
        "title": "Sustainability consultant",
    },
    "Davide Borello": {
        "email": "davide.borello@get-consulting.it",
        "title": "LEED GA",
    },
    "Elia Lupo": {
        "email": "elia.lupo@get-consulting.it",
        "title": "LEED AP",
    },
    "Elisa Sirombo": {
        "email": "elisa.sirombo@get-consulting.it",
        "title": "LEED AP",
    },
    "Gaetana Battaglia": {
        "email": "gaetana.battaglia@get-consulting.it",
        "title": "Sustainability consultant",
    },
    "Giulia Tarantino": {
        "email": "giulia.tarantino@get-consulting.it",
        "title": "Sustainability consultant",
    },
    "Ilaria Colombo": {
        "email": "ilaria.colombo@get-consulting.it",
        "title": "Sustainability consultant",
    },
    "Laura Arteaga Albarello": {
        "email": "laura.arteaga@get-consulting.it",
        "title": "Sustainability consultant",
    },
    "Laura Gualdron": {
        "email": "laura.gualdron@get-consulting.it",
        "title": "LEED AP",
    },
    "Lina Garcia": {
        "email": "lina.garcia@get-consulting.it",
        "title": "LEED GA",
    },
    "Marco Bonanno": {
        "email": "marco.bonanno@get-consulting.it",
        "title": "Sustainability consultant",
    },
    "Simone Massini": {
        "email": "simone.massini@get-consulting.it",
        "title": "Sustainability consultant",
    },
    "Sofia Mori": {
        "email": "sofia.mori@get-consulting.it",
        "title": "LEED AP",
    },
    "Staff GET": {
        "email": "staff@get-consulting.it",
        "title": "Sustainability consultant",
    },
    "Stefano Esposito": {
        "email": "stefano.esposito@get-consulting.it",
        "title": "Sustainability consultant",
    },
}

INSPECTOR_TITLES = (
    "LEED AP",
    "LEED GA",
    "Sustainability consultant",
)

CONSTRUCTION_PHASES = (
    "Allestimento cantiere / Site Mobilization",
    "Demolizioni / Demolition",
    "Scavi e movimenti terra / Excavation & Earthworks",
    "Strutture e fondazioni / Foundations & Structure",
    "Involucro edilizio / Building Envelope",
    "Impianti (MEP) / MEP Rough-in",
    "Finiture interne / Interior Finishes",
    "Sistemazioni esterne / Site Works & Landscaping",
    "Collaudi e pre-consegna / Commissioning & Handover",
)

INSPECTION_TYPES = (
    "Regolare (mensile) / Regular (monthly)",
    "Prima di un evento meteorico / Pre-storm event",
    "Durante un evento meteorico / During Storm Event",
    "Dopo un evento meteorico / Post-storm event",
    "Altro / Other"
)

WEATHER_CODES = {
    0: "Sereno / Clear sky",
    1: "Prevalentemente sereno / Mainly clear",
    2: "Parzialmente nuvoloso / Partly cloudy",
    3: "Coperto / Overcast",
    45: "Nebbia / Fog",
    48: "Nebbia con brina / Depositing rime fog",
    51: "Pioviggine leggera / Light drizzle",
    53: "Pioviggine moderata / Moderate drizzle",
    55: "Pioviggine intensa / Dense drizzle",
    56: "Pioviggine gelata leggera / Light freezing drizzle",
    57: "Pioviggine gelata intensa / Dense freezing drizzle",
    61: "Pioggia debole / Slight rain",
    63: "Pioggia moderata / Moderate rain",
    65: "Pioggia intensa / Heavy rain",
    66: "Pioggia gelata debole / Light freezing rain",
    67: "Pioggia gelata intensa / Heavy freezing rain",
    71: "Neve debole / Slight snow fall",
    73: "Neve moderata / Moderate snow fall",
    75: "Neve intensa / Heavy snow fall",
    77: "Granuli di neve / Snow grains",
    80: "Rovesci deboli / Slight rain showers",
    81: "Rovesci moderati / Moderate rain showers",
    82: "Rovesci violenti / Violent rain showers",
    85: "Rovesci deboli di neve / Slight snow showers",
    86: "Rovesci intensi di neve / Heavy snow showers",
    95: "Temporale / Thunderstorm",
    96: "Temporale con grandine debole / Thunderstorm with slight hail",
    99: "Temporale con grandine intensa / Thunderstorm with heavy hail",
}
RECENT_HISTORY_DAYS = 92


class WeatherLookupError(Exception):
    pass


def _sync_inspector_details():
    """Aggiorna automaticamente email e titolo in base agli ispettori selezionati."""
    selected = st.session_state.get("inspectors") or []
    emails = []
    titles = []
    for name in selected:
        info = INSPECTORS_DIRECTORY.get(name)
        if not info:
            continue
        email = info.get("email", "").strip()
        title = info.get("title", "").strip()
        if email and email not in emails:
            emails.append(email)
        if title and title in INSPECTOR_TITLES and title not in titles:
            titles.append(title)
    st.session_state["inspector_email"] = ", ".join(emails)
    st.session_state["inspector_titles"] = titles


def _sanitize_project_code(value: object) -> str:
    """Rimuove spazi iniziali/finali e caratteri non validi dal codice commessa."""
    if value is None:
        return ""
    text = str(value).strip()
    if not text or text.lower() in {"undefined", "null", "nan", "none"}:
        return ""
    text = re.sub(r'[\\/:*?"<>|]+', "", text)
    text = re.sub(r"[\s_]+", "-", text)
    text = re.sub(r"-{2,}", "-", text).strip("-")
    if text.lower() in {"undefined", "null", "nan", "none"}:
        return ""
    return text


def _build_report_base_filename(
    inspection_date_val: object,
    project_code: object,
    active_checklists_dict: dict,
) -> tuple[str | None, list[str]]:
    """Valida i campi e restituisce il nome base AAMMGG_CODICE-COMMESSA_TIPO Site inspection (senza estensione)."""
    errors = []

    date_prefix = ""
    if isinstance(inspection_date_val, date):
        date_prefix = inspection_date_val.strftime("%y%m%d")
    elif isinstance(inspection_date_val, str) and inspection_date_val.strip():
        raw_date = inspection_date_val.strip()
        parsed_date = None
        for fmt in ("%d/%m/%Y", "%Y-%m-%d"):
            try:
                parsed_date = datetime.strptime(raw_date, fmt).date()
                break
            except ValueError:
                continue
        if parsed_date is not None:
            date_prefix = parsed_date.strftime("%y%m%d")
        else:
            errors.append("la **Data ispezione** non è valida (formato atteso GG/MM/AAAA)")
    else:
        errors.append("la **Data ispezione** è mancante o non valida")

    clean_project = _sanitize_project_code(project_code)
    if not clean_project:
        errors.append("il **Codice commessa** (`Commessa / Project Name`) è mancante")

    mapped_types = [
        CHECKLIST_FILENAME_MAP[section]
        for section in active_checklists_dict
        if section in CHECKLIST_FILENAME_MAP
    ]
    if not mapped_types:
        errors.append("il **Tipo di checklist** (`ESC`, `CDWM` o `IAQ`) non è selezionato")

    if errors:
        return None, errors

    checklist_code = "-".join(mapped_types)
    return f"{date_prefix}_{clean_project}_{checklist_code} Site inspection", []


def _sync_na_maintenance(question_key: str):
    """Imposta automaticamente la manutenzione su N/A se BMP installata è N/A."""
    if st.session_state.get(f"{question_key}_bmp_inst") == "N/A":
        st.session_state[f"{question_key}_bmp_maint"] = "N/A"


def _load_font(size: int):
    for font_name in (
        "DejaVuSans-Bold.ttf",
        "DejaVuSans.ttf",
        "LiberationSans-Bold.ttf",
        "LiberationSans-Regular.ttf",
        "Arial.ttf",
        "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf",
        "/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf",
    ):
        try:
            return ImageFont.truetype(font_name, size)
        except OSError:
            continue
    return ImageFont.load_default(size=size)


@st.cache_data(show_spinner=False)
def watermark_photo(photo_bytes: bytes, project_name: str, insp_date: str, place: str) -> bytes:
    """Ridimensiona, ottimizza e applica una didascalia in basso a destra con commessa, data e luogo."""
    img = Image.open(io.BytesIO(photo_bytes))
    try:
        img = ImageOps.exif_transpose(img)
    except Exception:
        pass

    max_dim = 600
    if max(img.size) > max_dim:
        img.thumbnail((max_dim, max_dim), Image.Resampling.LANCZOS)

    img = img.convert("RGBA")

    lines = [p.strip() for p in (project_name, insp_date, place) if p and p.strip()]
    if not lines:
        out_io = io.BytesIO()
        img.convert("RGB").save(out_io, format="JPEG", quality=62, optimize=True)
        return out_io.getvalue()

    width, height = img.size

    overlay = Image.new("RGBA", img.size, (0, 0, 0, 0))
    draw = ImageDraw.Draw(overlay)

    font_size = max(18, int(min(width, height) * 0.035))
    font = _load_font(font_size)

    margin = max(8, int(min(width, height) * 0.02))
    pad_x = max(10, int(font_size * 0.35))
    pad_y = max(6, int(font_size * 0.25))
    line_spacing = max(4, int(font_size * 0.18))
    max_box_width = int(width * 0.85)
    max_box_height = int(height * 0.35)

    def measure_lines(fnt, l_sp):
        bboxes = [draw.textbbox((0, 0), line, font=fnt) for line in lines]
        max_w = max(b[2] - b[0] for b in bboxes)
        heights = [b[3] - b[1] for b in bboxes]
        total_h = sum(heights) + l_sp * (len(lines) - 1)
        return bboxes, max_w, heights, total_h

    bboxes, text_w, line_heights, text_h = measure_lines(font, line_spacing)

    scale_w = (max_box_width - 2 * pad_x) / text_w if (text_w + 2 * pad_x > max_box_width and text_w > 0) else 1.0
    scale_h = (max_box_height - 2 * pad_y) / text_h if (text_h + 2 * pad_y > max_box_height and text_h > 0) else 1.0
    scale_ratio = min(scale_w, scale_h)

    if scale_ratio < 1.0:
        font_size = max(12, int(font_size * scale_ratio))
        font = _load_font(font_size)
        pad_x = max(6, int(font_size * 0.35))
        pad_y = max(5, int(font_size * 0.25))
        line_spacing = max(3, int(font_size * 0.18))
        bboxes, text_w, line_heights, text_h = measure_lines(font, line_spacing)

    box_right = width - margin
    box_bottom = height - margin
    box_left = max(margin, box_right - text_w - 2 * pad_x)
    box_top = max(margin, box_bottom - text_h - 2 * pad_y)

    draw.rectangle(
        [box_left, box_top, box_right, box_bottom],
        fill=(15, 23, 42, 215),
    )

    current_y = box_top + pad_y
    for line, bbox, lh in zip(lines, bboxes, line_heights):
        line_w = bbox[2] - bbox[0]
        text_x = box_right - pad_x - line_w - bbox[0]
        draw.text(
            (text_x, current_y - bbox[1]),
            line,
            font=font,
            fill=(255, 255, 255, 255),
        )
        current_y += lh + line_spacing

    watermarked = Image.alpha_composite(img, overlay).convert("RGB")
    out_io = io.BytesIO()
    watermarked.save(out_io, format="JPEG", quality=62, optimize=True)
    return out_io.getvalue()


@st.cache_data(ttl=3600, show_spinner=False)
def geocodificar_direccion(direccion: str) -> dict:
    geocoding_url = "https://nominatim.openstreetmap.org/search"
    headers = {"User-Agent": "LEED-Site-Inspection-App/1.0"}

    def search_location(query: str):
        response = requests.get(
            geocoding_url,
            params={
                "q": query,
                "format": "json",
                "addressdetails": 1,
                "limit": 1,
            },
            headers=headers,
            timeout=8,
        )
        response.raise_for_status()
        results = response.json()
        if not isinstance(results, list):
            raise ValueError("Unexpected response from Nominatim.")
        if not results:
            return None

        result = results[0]
        if not isinstance(result, dict):
            raise ValueError("Unexpected result from Nominatim.")
        address_details = result.get("address") or {}
        if not isinstance(address_details, dict):
            address_details = {}
        city = next(
            (
                address_details.get(key)
                for key in ("city", "town", "village", "municipality", "county")
                if address_details.get(key)
            ),
            "",
        )
        return {
            "lat": float(result["lat"]),
            "lon": float(result["lon"]),
            "city": city,
            "display_name": result["display_name"],
        }

    try:
        location = search_location(direccion)
        if location is None and "," in direccion:
            fallback_query = direccion.rsplit(",", 1)[-1].strip()
            if fallback_query:
                location = search_location(fallback_query)
        if location is None:
            raise WeatherLookupError(
                "Indirizzo non trovato. Prova a inserire una città o un indirizzo più preciso. / Address not found. Try a city or a more precise address."
            )
        return location
    except WeatherLookupError:
        raise
    except (requests.RequestException, ValueError, KeyError, TypeError, IndexError) as error:
        raise WeatherLookupError(
            "Non è stato possibile geocodificare l'indirizzo. Controlla la connessione e riprova. / The address could not be geocoded. Check your connection and try again."
        ) from error


@st.cache_data(ttl=3600, show_spinner=False)
def fetch_weather(latitude: float, longitude: float, location_name: str, inspection_day: str) -> dict:
    selected_date = date.fromisoformat(inspection_day)
    today = date.today()
    if selected_date > today + timedelta(days=15):
        raise WeatherLookupError(
            "Le previsioni sono disponibili in una finestra di 16 giorni, incluso oggi. / Forecasts are available in a 16-day window, including today."
        )
    if selected_date < today - timedelta(days=RECENT_HISTORY_DAYS):
        weather_endpoint = "https://archive-api.open-meteo.com/v1/archive"
        weather_dates = {
            "start_date": inspection_day,
            "end_date": inspection_day,
        }
        data_source = "archivio climatico / climate archive"
    elif selected_date < today:
        weather_endpoint = "https://api.open-meteo.com/v1/forecast"
        weather_dates = {
            "past_days": (today - selected_date).days,
            "forecast_days": 1,
        }
        data_source = "dati meteo recenti / recent weather data"
    else:
        weather_endpoint = "https://api.open-meteo.com/v1/forecast"
        weather_dates = {
            "start_date": inspection_day,
            "end_date": inspection_day,
        }
        data_source = "previsioni meteo / weather forecast"

    try:
        weather_response = requests.get(
            weather_endpoint,
            params={
                "latitude": latitude,
                "longitude": longitude,
                **weather_dates,
                "daily": (
                    "weather_code,temperature_2m_max,temperature_2m_min,"
                    "precipitation_sum,wind_speed_10m_max"
                ),
                "timezone": "auto",
            },
            timeout=15,
        )
        weather_response.raise_for_status()
        daily = weather_response.json().get("daily", {})
    except WeatherLookupError:
        raise
    except (requests.RequestException, ValueError, KeyError) as error:
        raise WeatherLookupError(
            "Non è stato possibile recuperare i dati meteo. Controlla la connessione e riprova. / Weather data could not be retrieved. Check your connection and try again."
        ) from error

    try:
        day_index = daily.get("time", []).index(inspection_day)
    except ValueError as error:
        raise WeatherLookupError(
            "Il servizio meteo non ha dati disponibili per la data selezionata. / The weather service has no data available for the selected date."
        ) from error

    def daily_value(field: str):
        values = daily.get(field, [])
        return values[day_index] if day_index < len(values) else None

    code = daily_value("weather_code")
    description = WEATHER_CODES.get(code, f"Condizioni variabili / Variable conditions (code {code})")
    max_temp = daily_value("temperature_2m_max")
    min_temp = daily_value("temperature_2m_min")
    precipitation = daily_value("precipitation_sum")
    max_wind = daily_value("wind_speed_10m_max")

    def formatted(value, suffix: str) -> str:
        return f"{value:g}{suffix}" if isinstance(value, (int, float)) else "n/d"

    summary = (
        f"{location_name} — {description}; "
        f"max {formatted(max_temp, ' °C')}, min {formatted(min_temp, ' °C')}; "
        f"precipitazioni / precipitation {formatted(precipitation, ' mm')}; "
        f"vento / wind max {formatted(max_wind, ' km/h')}."
    )
    return {
        "summary": summary,
        "location": location_name,
        "description": description,
        "data_source": data_source,
        "max_temp": max_temp,
        "min_temp": min_temp,
        "precipitation": precipitation,
        "max_wind": max_wind,
    }


def format_bilingual(text: object, bold_all: bool = False) -> str:
    """Formatta i testi bilingue rendendo in corsivo (<i>) la parte in inglese."""
    s = str(text)
    if s == "Sì / Yes":
        res = "Sì / <i>Yes</i>"
    elif s.startswith("Sì / Yes:"):
        res = f"Sì / <i>Yes:</i> {escape(s[9:].strip())}"
    elif " / " in s:
        parts = s.split(", ")
        if len(parts) > 1 and all(" / " in p for p in parts):
            formatted_parts = []
            for p in parts:
                it_p, en_p = p.split(" / ", 1)
                formatted_parts.append(f"{escape(it_p)} / <i>{escape(en_p)}</i>")
            res = ", ".join(formatted_parts)
        else:
            it_part, en_part = s.split(" / ", 1)
            res = f"{escape(it_part)} / <i>{escape(en_part)}</i>"
    else:
        res = escape(s)
    res = res.replace("\n", "<br/>")
    return f"<b>{res}</b>" if bold_all else res


def make_pdf(metadata: dict, answers: dict, active_checklists: dict) -> bytes:
    buffer = BytesIO()
    left_margin = 17 * mm
    right_margin = 17 * mm
    content_left_x = left_margin + 6
    report_title = _build_report_title(active_checklists)

    doc = SimpleDocTemplate(
        buffer,
        pagesize=A4,
        pageCompression=1,
        rightMargin=right_margin,
        leftMargin=left_margin,
        topMargin=22 * mm,
        bottomMargin=18 * mm,
        title=report_title,
        author="Dashboard checklist LEED",
    )
    styles = getSampleStyleSheet()
    styles["BodyText"].textColor = TEXT_DARK

    styles.add(
        ParagraphStyle(
            name="ChecklistTitle",
            parent=styles["Title"],
            fontName="Helvetica-Bold",
            fontSize=16,
            leading=20,
            alignment=TA_CENTER,
            textColor=TEXT_DARK,
            spaceAfter=5 * mm,
        )
    )
    styles.add(
        ParagraphStyle(
            name="SectionHeading",
            parent=styles["Heading2"],
            fontSize=11,
            leading=14,
            textColor=TEXT_DARK,
            spaceBefore=6 * mm,
            spaceAfter=2.5 * mm,
        )
    )
    styles.add(
        ParagraphStyle(
            name="SmallCell",
            parent=styles["BodyText"],
            fontSize=8,
            leading=10.5,
            textColor=TEXT_DARK,
            spaceAfter=0,
        )
    )
    styles.add(
        ParagraphStyle(
            name="SmallCellCenter",
            parent=styles["BodyText"],
            fontSize=8,
            leading=10.5,
            textColor=TEXT_DARK,
            spaceAfter=0,
            alignment=TA_CENTER,
        )
    )
    styles.add(
        ParagraphStyle(
            name="TableHeader",
            parent=styles["BodyText"],
            fontName="Helvetica-Bold",
            fontSize=8,
            leading=10,
            textColor=TEXT_DARK,
            spaceAfter=0,
        )
    )
    styles.add(
        ParagraphStyle(
            name="TableHeaderCenter",
            parent=styles["BodyText"],
            fontName="Helvetica-Bold",
            fontSize=8,
            leading=10,
            textColor=TEXT_DARK,
            alignment=TA_CENTER,
            spaceAfter=0,
        )
    )

    def para(value: object, style="SmallCell", bilingual: bool = True, bold: bool = False) -> Paragraph:
        if bilingual:
            formatted = format_bilingual(value, bold_all=bold)
        else:
            escaped = escape(str(value)).replace("\n", "<br/>")
            formatted = f"<b>{escaped}</b>" if bold else escaped
        return Paragraph(formatted, styles[style])

    story = [
        Paragraph(
            format_bilingual(report_title),
            styles["ChecklistTitle"],
        ),
        Spacer(1, 4 * mm),
    ]

    metadata_rows = [
        [para("Informazioni generali / General information", "TableHeader"), "", "", ""],
        [para("Commessa / Project"), para(metadata["project"], bilingual=False), para("Ispettore / Inspector"), para(metadata["inspector"], bilingual=False)],
        [para("Data / Date"), para(metadata["inspection_date"], bilingual=False), para("Titolo / Title"), para(metadata["inspector_titles"], bilingual=False)],
        [para("Ora / Time"), para(metadata["time_range"], bilingual=False), para("Email / Email"), para(metadata["inspector_email"], bilingual=False)],
        [para("Fase costruzione / Construction phase"), para(metadata["phase"]), para("Tipo ispezione / Inspection type"), para(metadata["inspection_type"])],
        [para("Indirizzo / Address"), para(metadata["address"], bilingual=False), "", ""],
        [para("Meteo / Weather"), para(metadata["weather"]), "", ""],
    ]
    metadata_table = Table(metadata_rows, colWidths=[31 * mm, 55.5 * mm, 31 * mm, 55.5 * mm])
    metadata_table.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, 0), HEADER_BG),
                ("LINEBELOW", (0, 0), (-1, 0), 1.5, HEADER_TEAL),
                ("SPAN", (0, 0), (3, 0)),
                ("BACKGROUND", (0, 1), (0, -1), LABEL_BG),
                ("BACKGROUND", (2, 1), (2, 4), LABEL_BG),
                ("TEXTCOLOR", (0, 1), (-1, -1), TEXT_DARK),
                ("LINEBELOW", (0, 1), (-1, -1), 0.5, BORDER_COLOR),
                ("VALIGN", (0, 0), (-1, -1), "TOP"),
                ("LEFTPADDING", (0, 0), (-1, -1), 7),
                ("RIGHTPADDING", (0, 0), (-1, -1), 7),
                ("TOPPADDING", (0, 0), (-1, -1), 6),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
                ("SPAN", (1, 5), (3, 5)),
                ("SPAN", (1, 6), (3, 6)),
            ]
        )
    )
    story.extend([metadata_table, Spacer(1, 4 * mm)])

    events_rows = [
        [para("Evento meteorico dall'ultima ispezione? / Storm event since last inspection?"), para(metadata["storm_event"])],
        [para("Fuoriuscita dall'ultima ispezione? / Discharges since the last inspection?"), para(metadata["spill_past"])],
        [para("Fuoriuscita al momento dell'ispezione? / Discharges at the time of inspection?"), para(metadata["spill_current"])],
    ]
    events_table = Table(events_rows, colWidths=[80 * mm, 93 * mm])
    events_table.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (0, -1), LABEL_BG),
                ("TEXTCOLOR", (0, 0), (-1, -1), TEXT_DARK),
                ("LINEABOVE", (0, 0), (-1, 0), 0.5, BORDER_COLOR),
                ("LINEBELOW", (0, 0), (-1, -1), 0.5, BORDER_COLOR),
                ("VALIGN", (0, 0), (-1, -1), "TOP"),
                ("LEFTPADDING", (0, 0), (-1, -1), 7),
                ("RIGHTPADDING", (0, 0), (-1, -1), 7),
                ("TOPPADDING", (0, 0), (-1, -1), 6),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
            ]
        )
    )
    story.extend([events_table, Spacer(1, 4 * mm)])

    ENGLISH_ONLY_SECTIONS = {
        "ESC Inspection Checklist",
        "CDWM Inspection Checklist",
        "IAQ Inspection Checklist",
    }

    for section, questions in active_checklists.items():
        if section in ENGLISH_ONLY_SECTIONS:
            section_heading_html = f"<i>{escape(section)}</i>"
        else:
            section_heading_html = format_bilingual(section)
        story.append(Paragraph(section_heading_html, styles["SectionHeading"]))

        rows = [[
            para("BMP o attività / BMP or activity", "TableHeader"),
            para("BMP inst.?", "TableHeaderCenter", bilingual=False),
            para("Manut. / Maint.?", "TableHeaderCenter"),
        ]]
        table_style = [
            ("BACKGROUND", (0, 0), (-1, 0), HEADER_BG),
            ("LINEBELOW", (0, 0), (-1, 0), 1.5, HEADER_TEAL),
            ("TEXTCOLOR", (0, 1), (-1, -1), TEXT_DARK),
            ("LINEBELOW", (0, 1), (-1, -1), 0.5, BORDER_COLOR),
            ("VALIGN", (0, 0), (-1, -1), "TOP"),
            ("LEFTPADDING", (0, 0), (-1, -1), 7),
            ("RIGHTPADDING", (0, 0), (-1, -1), 7),
            ("TOPPADDING", (0, 0), (-1, -1), 6),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
        ]

        section_index = list(CHECKLIST_DATA.keys()).index(section)
        current_row = 1
        row_heights = [None]

        for question_index, question in enumerate(questions):
            question_number = question_index + 1
            key = f"q_{section_index}_{question_index}"
            answer = answers.get(key, {})
            bmp_inst = answer.get("bmp_installed", "Da verificare / TBD")
            bmp_maint = answer.get("bmp_maintenance", "Da verificare / TBD")
            note = answer.get("note", "").strip()
            photos = answer.get("photos", [])

            rows.append([
                para(f"{question_number}. {question}", "SmallCell", bilingual=True, bold=True),
                para(bmp_inst, "SmallCellCenter", bilingual=True),
                para(bmp_maint, "SmallCellCenter", bilingual=True),
            ])
            row_heights.append(None)

            if bmp_inst in BMP_INSTALLED_COLORS:
                table_style.append(("BACKGROUND", (1, current_row), (1, current_row), BMP_INSTALLED_COLORS[bmp_inst]))
            if bmp_maint in BMP_MAINTENANCE_COLORS:
                table_style.append(("BACKGROUND", (2, current_row), (2, current_row), BMP_MAINTENANCE_COLORS[bmp_maint]))
            current_row += 1

            note_display = escape(note).replace("\n", "<br/>") if note else "—"
            rows.append([
                Paragraph(f"<b>Note-Evidenze / <i>Notes</i>:</b> {note_display}", styles["SmallCell"]),
                "",
                "",
            ])
            row_heights.append(None)
            table_style.append(("SPAN", (0, current_row), (2, current_row)))
            table_style.append(("BACKGROUND", (0, current_row), (2, current_row), NOTE_BG))
            current_row += 1

            if photos:
                photos_per_row = 3
                photo_col_width = 57.5 * mm
                for chunk_start in range(0, len(photos), photos_per_row):
                    chunk = photos[chunk_start:chunk_start + photos_per_row]
                    photo_cells = []
                    for photo in chunk:
                        img = ReportImage(
                            BytesIO(photo["data"]),
                            width=54 * mm,
                            height=35 * mm,
                            kind="bound",
                        )
                        img.hAlign = "LEFT"
                        photo_cells.append(img)
                    while len(photo_cells) < photos_per_row:
                        photo_cells.append("")

                    photo_grid = Table([photo_cells], colWidths=[photo_col_width] * photos_per_row)
                    photo_grid.setStyle(
                        TableStyle(
                            [
                                ("VALIGN", (0, 0), (-1, -1), "TOP"),
                                ("LEFTPADDING", (0, 0), (-1, -1), 0),
                                ("RIGHTPADDING", (0, 0), (-1, -1), 3),
                                ("TOPPADDING", (0, 0), (-1, -1), 2),
                                ("BOTTOMPADDING", (0, 0), (-1, -1), 2),
                            ]
                        )
                    )
                    rows.append([photo_grid, "", ""])
                    row_heights.append(None)
                    table_style.append(("SPAN", (0, current_row), (2, current_row)))
                    current_row += 1

            if question_index < len(questions) - 1:
                rows.append(["", "", ""])
                row_heights.append(3 * mm)
                table_style.append(("SPAN", (0, current_row), (2, current_row)))
                table_style.append(("BACKGROUND", (0, current_row), (2, current_row), colors.white))
                table_style.append(("LINEBELOW", (0, current_row), (2, current_row), 0, colors.white))
                table_style.append(("TOPPADDING", (0, current_row), (2, current_row), 0))
                table_style.append(("BOTTOMPADDING", (0, current_row), (2, current_row), 0))
                current_row += 1

        table = Table(rows, colWidths=[128 * mm, 22 * mm, 23 * mm], rowHeights=row_heights, repeatRows=1)
        table.setStyle(TableStyle(table_style))
        story.append(table)

    def build_nc_box(header_text: str, content_text: str) -> Table:
        display_text = (
            escape(content_text).replace("\n", "<br/>")
            if content_text.strip()
            else "<br/><br/><br/>"
        )
        box = Table(
            [
                [para(header_text, "TableHeader")],
                [Paragraph(display_text, styles["SmallCell"])],
            ],
            colWidths=[173 * mm],
        )
        box.setStyle(
            TableStyle(
                [
                    ("BACKGROUND", (0, 0), (0, 0), HEADER_BG),
                    ("LINEBELOW", (0, 0), (0, 0), 1.5, HEADER_TEAL),
                    ("LINEBELOW", (0, 1), (0, 1), 0.5, BORDER_COLOR),
                    ("TEXTCOLOR", (0, 1), (0, 1), TEXT_DARK),
                    ("VALIGN", (0, 0), (-1, -1), "TOP"),
                    ("LEFTPADDING", (0, 0), (-1, -1), 7),
                    ("RIGHTPADDING", (0, 0), (-1, -1), 7),
                    ("TOPPADDING", (0, 0), (-1, -1), 7),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), 7),
                ]
            )
        )
        return box

    story.append(Spacer(1, 6 * mm))
    story.append(
        build_nc_box(
            "Non conformità rilevate / Non-compliance",
            metadata.get("non_compliance", ""),
        )
    )
    story.append(Spacer(1, 4 * mm))
    story.append(
        build_nc_box(
            "Risoluzione non conformità rilevate precedentemente / Previous non-compliance resolution",
            metadata.get("prev_non_compliance_res", ""),
        )
    )
    story.extend(
        [
            Spacer(1, 7 * mm),
            para("Firma ispettore / Inspector Signature: ____________________________________"),
        ]
    )

    footer_codes = []
    if "ESC Inspection Checklist" in active_checklists:
        footer_codes.append("ESC")
    if "CDWM Inspection Checklist" in active_checklists:
        footer_codes.append("CDWM")
    if "IAQ Inspection Checklist" in active_checklists:
        footer_codes.append("IAQ")
    footer_suffix = "/".join(footer_codes) if footer_codes else "LEED"
    footer_caption = f"Checklist LEED - {footer_suffix}"

    logo_reader = None
    if LOGO_PATH.is_file():
        with Image.open(LOGO_PATH) as logo_img:
            logo_img = logo_img.convert("RGB")
            logo_img.thumbnail((400, 400), Image.Resampling.LANCZOS)
            logo_buf = BytesIO()
            logo_img.save(logo_buf, format="JPEG", quality=85, optimize=True)
            logo_buf.seek(0)
            logo_reader = ImageReader(logo_buf)

    def add_header_footer(canvas, document):
        canvas.saveState()

        if logo_reader is not None:
            img_w, img_h = logo_reader.getSize()
            target_height = 11 * mm
            target_width = target_height * (img_w / img_h)
            canvas.drawImage(
                logo_reader,
                content_left_x,
                A4[1] - 16 * mm,
                width=target_width,
                height=target_height,
                preserveAspectRatio=True,
                mask="auto",
            )
        else:
            canvas.setFont("Helvetica", 8)
            canvas.setFillColor(TEXT_DARK)
            canvas.drawString(content_left_x, A4[1] - 12 * mm, "GET Consulting Srl")

        canvas.setFont("Helvetica", 8)
        canvas.setFillColor(colors.HexColor("#64748B"))
        canvas.drawString(content_left_x, 10 * mm, footer_caption)
        canvas.drawRightString(A4[0] - right_margin - 6, 10 * mm, f"Pagina / Page {document.page}")
        canvas.restoreState()

    doc.build(story, onFirstPage=add_header_footer, onLaterPages=add_header_footer)
    return buffer.getvalue()


def _docx_set_cell_bg(cell, hex_color: str):
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def _docx_set_cell_bottom_border(cell, hex_color: str, sz: str = "12"):
    tcPr = cell._tc.get_or_add_tcPr()
    tcBorders = parse_xml(
        f'<w:tcBorders {nsdecls("w")}>'
        f'<w:bottom w:val="single" w:sz="{sz}" w:space="0" w:color="{hex_color}"/>'
        f"</w:tcBorders>"
    )
    tcPr.append(tcBorders)


def _docx_set_cell_margins(cell, top=100, bottom=100, left=120, right=120):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for side, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def _docx_set_table_borders(table, border_color: str = BORDER_HEX):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="none"/>'
        f'<w:bottom w:val="single" w:sz="4" w:space="0" w:color="{border_color}"/>'
        f'<w:left w:val="none"/>'
        f'<w:right w:val="none"/>'
        f'<w:insideH w:val="single" w:sz="4" w:space="0" w:color="{border_color}"/>'
        f'<w:insideV w:val="none"/>'
        f"</w:tblBorders>"
    )
    tblPr.append(borders)


def _docx_write_bilingual(paragraph, text: object, font_size: float = 8.5, bold_all: bool = False, color_rgb: RGBColor | None = None):
    s = str(text)
    if s == "Sì / Yes":
        segments = [("Sì / ", False), ("Yes", True)]
    elif s.startswith("Sì / Yes:"):
        segments = [("Sì / ", False), ("Yes:", True), (f" {s[9:].strip()}", False)]
    elif " / " in s:
        parts = s.split(", ")
        if len(parts) > 1 and all(" / " in p for p in parts):
            segments = []
            for idx, p in enumerate(parts):
                if idx > 0:
                    segments.append((", ", False))
                it_p, en_p = p.split(" / ", 1)
                segments.append((f"{it_p} / ", False))
                segments.append((en_p, True))
        else:
            it_part, en_part = s.split(" / ", 1)
            segments = [(f"{it_part} / ", False), (en_part, True)]
    else:
        segments = [(s, False)]

    for content, is_italic in segments:
        run = paragraph.add_run(content)
        run.font.name = "Calibri"
        run.font.size = Pt(font_size)
        run.bold = bold_all
        run.italic = is_italic
        if color_rgb is not None:
            run.font.color.rgb = color_rgb


def _docx_fill_cell(
    cell,
    text: object,
    bilingual: bool = True,
    bold: bool = False,
    align=WD_ALIGN_PARAGRAPH.LEFT,
    bg_hex: str | None = None,
    text_rgb: RGBColor | None = None,
    font_size: float = 8.5,
):
    cell.text = ""
    cell.vertical_alignment = WD_ALIGN_VERTICAL.TOP
    _docx_set_cell_margins(cell)
    if bg_hex:
        _docx_set_cell_bg(cell, bg_hex)
    p = cell.paragraphs[0]
    p.alignment = align
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.line_spacing = 1.15
    if bilingual:
        _docx_write_bilingual(p, text, font_size=font_size, bold_all=bold, color_rgb=text_rgb)
    else:
        run = p.add_run(str(text))
        run.font.name = "Calibri"
        run.font.size = Pt(font_size)
        run.bold = bold
        if text_rgb is not None:
            run.font.color.rgb = text_rgb


def make_docx(metadata: dict, answers: dict, active_checklists: dict) -> bytes:
    """Genera il verbale modificabile in formato Word (.docx) con la stessa struttura del PDF."""
    doc = Document()
    report_title = _build_report_title(active_checklists)

    section_page = doc.sections[0]
    section_page.page_width = Mm(210)
    section_page.page_height = Mm(297)
    section_page.left_margin = Mm(17)
    section_page.right_margin = Mm(17)
    section_page.top_margin = Mm(22)
    section_page.bottom_margin = Mm(18)
    section_page.header_distance = Mm(8)
    section_page.footer_distance = Mm(8)

    normal_style = doc.styles["Normal"]
    normal_style.font.name = "Calibri"
    normal_style.font.size = Pt(9)
    normal_style.font.color.rgb = RGBColor(15, 23, 42)

    header = section_page.header
    hp = header.paragraphs[0]
    hp.paragraph_format.space_after = Pt(0)
    if LOGO_PATH.is_file():
        hrun = hp.add_run()
        hrun.add_picture(str(LOGO_PATH), height=Mm(11))
    else:
        hrun = hp.add_run("GET Consulting Srl")
        hrun.font.size = Pt(8)

    footer_codes = []
    if "ESC Inspection Checklist" in active_checklists:
        footer_codes.append("ESC")
    if "CDWM Inspection Checklist" in active_checklists:
        footer_codes.append("CDWM")
    if "IAQ Inspection Checklist" in active_checklists:
        footer_codes.append("IAQ")
    footer_suffix = "/".join(footer_codes) if footer_codes else "LEED"
    footer_caption = f"Checklist LEED - {footer_suffix}"

    footer = section_page.footer
    ftbl = footer.add_table(rows=1, cols=2, width=Mm(176))
    ftbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    ftbl.autofit = False
    ftbl.columns[0].width = Mm(116)
    ftbl.columns[1].width = Mm(60)
    fp_left = ftbl.cell(0, 0).paragraphs[0]
    fp_left.paragraph_format.space_after = Pt(0)
    r_left = fp_left.add_run(footer_caption)
    r_left.font.size = Pt(8)
    r_left.font.color.rgb = RGBColor(100, 116, 139)

    fp_right = ftbl.cell(0, 1).paragraphs[0]
    fp_right.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    fp_right.paragraph_format.space_after = Pt(0)
    r_pg_lbl = fp_right.add_run("Pagina / Page ")
    r_pg_lbl.font.size = Pt(8)
    r_pg_lbl.font.color.rgb = RGBColor(100, 116, 139)
    fld_simple = OxmlElement("w:fldSimple")
    fld_simple.set(qn("w:instr"), "PAGE")
    fp_right._p.append(fld_simple)

    title_p = doc.add_paragraph()
    title_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title_p.paragraph_format.space_before = Pt(2)
    title_p.paragraph_format.space_after = Pt(10)
    _docx_write_bilingual(
        title_p,
        report_title,
        font_size=15,
        bold_all=True,
        color_rgb=RGBColor(15, 23, 42),
    )

    meta_widths = [Mm(32), Mm(56), Mm(32), Mm(56)]
    meta_tbl = doc.add_table(rows=7, cols=4)
    meta_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    meta_tbl.autofit = False
    _docx_set_table_borders(meta_tbl)

    for row in meta_tbl.rows:
        for idx, w in enumerate(meta_widths):
            row.cells[idx].width = w

    header_cell = meta_tbl.cell(0, 0).merge(meta_tbl.cell(0, 3))
    _docx_fill_cell(
        header_cell,
        "Informazioni generali / General information",
        bilingual=True,
        bold=True,
        bg_hex=HEADER_BG_HEX,
        text_rgb=RGBColor(15, 23, 42),
    )
    _docx_set_cell_bottom_border(header_cell, TEAL_HEX, sz="12")

    meta_grid = [
        (1, "Commessa / Project", metadata["project"], False, "Ispettore / Inspector", metadata["inspector"], False),
        (2, "Data / Date", metadata["inspection_date"], False, "Titolo / Title", metadata["inspector_titles"], False),
        (3, "Ora / Time", metadata["time_range"], False, "Email / Email", metadata["inspector_email"], False),
        (4, "Fase costruzione / Construction phase", metadata["phase"], True, "Tipo ispezione / Inspection type", metadata["inspection_type"], True),
    ]
    for r_idx, l1, v1, b1, l2, v2, b2 in meta_grid:
        _docx_fill_cell(meta_tbl.cell(r_idx, 0), l1, bilingual=True, bg_hex=LABEL_BG_HEX)
        _docx_fill_cell(meta_tbl.cell(r_idx, 1), v1, bilingual=b1)
        _docx_fill_cell(meta_tbl.cell(r_idx, 2), l2, bilingual=True, bg_hex=LABEL_BG_HEX)
        _docx_fill_cell(meta_tbl.cell(r_idx, 3), v2, bilingual=b2)

    _docx_fill_cell(meta_tbl.cell(5, 0), "Indirizzo / Address", bilingual=True, bg_hex=LABEL_BG_HEX)
    addr_val = meta_tbl.cell(5, 1).merge(meta_tbl.cell(5, 3))
    _docx_fill_cell(addr_val, metadata["address"], bilingual=False)

    _docx_fill_cell(meta_tbl.cell(6, 0), "Meteo / Weather", bilingual=True, bg_hex=LABEL_BG_HEX)
    weather_val = meta_tbl.cell(6, 1).merge(meta_tbl.cell(6, 3))
    _docx_fill_cell(weather_val, metadata["weather"], bilingual=True)

    sp1 = doc.add_paragraph()
    sp1.paragraph_format.space_before = Pt(0)
    sp1.paragraph_format.space_after = Pt(8)

    ev_tbl = doc.add_table(rows=3, cols=2)
    ev_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    ev_tbl.autofit = False
    _docx_set_table_borders(ev_tbl)
    ev_rows = [
        ("Evento meteorico dall'ultima ispezione? / Storm event since last inspection?", metadata["storm_event"]),
        ("Fuoriuscita dall'ultima ispezione? / Discharges since the last inspection?", metadata["spill_past"]),
        ("Fuoriuscita al momento dell'ispezione? / Discharges at the time of inspection?", metadata["spill_current"]),
    ]
    for idx, (q_txt, a_txt) in enumerate(ev_rows):
        ev_tbl.rows[idx].cells[0].width = Mm(82)
        ev_tbl.rows[idx].cells[1].width = Mm(94)
        _docx_fill_cell(ev_tbl.cell(idx, 0), q_txt, bilingual=True, bg_hex=LABEL_BG_HEX)
        _docx_fill_cell(ev_tbl.cell(idx, 1), a_txt, bilingual=True)

    ENGLISH_ONLY_SECTIONS = {
        "ESC Inspection Checklist",
        "CDWM Inspection Checklist",
        "IAQ Inspection Checklist",
    }

    chk_widths = [Mm(130), Mm(23), Mm(23)]

    for section, questions in active_checklists.items():
        sec_p = doc.add_paragraph()
        sec_p.paragraph_format.space_before = Pt(12)
        sec_p.paragraph_format.space_after = Pt(5)
        sec_p.paragraph_format.keep_with_next = True
        if section in ENGLISH_ONLY_SECTIONS:
            r = sec_p.add_run(section)
            r.italic = True
            r.bold = True
            r.font.size = Pt(11)
        else:
            _docx_write_bilingual(sec_p, section, font_size=11, bold_all=True)

        tbl = doc.add_table(rows=1, cols=3)
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        tbl.autofit = False
        _docx_set_table_borders(tbl)

        hdr_cells = tbl.rows[0].cells
        for idx, w in enumerate(chk_widths):
            hdr_cells[idx].width = w
        trPr = tbl.rows[0]._tr.get_or_add_trPr()
        trPr.append(OxmlElement("w:tblHeader"))

        _docx_fill_cell(
            hdr_cells[0],
            "BMP o attività / BMP or activity",
            bilingual=True,
            bold=True,
            bg_hex=HEADER_BG_HEX,
            text_rgb=RGBColor(15, 23, 42),
        )
        _docx_set_cell_bottom_border(hdr_cells[0], TEAL_HEX, sz="12")

        _docx_fill_cell(
            hdr_cells[1],
            "BMP inst.?",
            bilingual=False,
            bold=True,
            align=WD_ALIGN_PARAGRAPH.CENTER,
            bg_hex=HEADER_BG_HEX,
            text_rgb=RGBColor(15, 23, 42),
        )
        _docx_set_cell_bottom_border(hdr_cells[1], TEAL_HEX, sz="12")

        _docx_fill_cell(
            hdr_cells[2],
            "Manut. / Maint.?",
            bilingual=True,
            bold=True,
            align=WD_ALIGN_PARAGRAPH.CENTER,
            bg_hex=HEADER_BG_HEX,
            text_rgb=RGBColor(15, 23, 42),
        )
        _docx_set_cell_bottom_border(hdr_cells[2], TEAL_HEX, sz="12")

        section_index = list(CHECKLIST_DATA.keys()).index(section)
        for question_index, question in enumerate(questions):
            question_number = question_index + 1
            key = f"q_{section_index}_{question_index}"
            answer = answers.get(key, {})
            bmp_inst = answer.get("bmp_installed", "Da verificare / TBD")
            bmp_maint = answer.get("bmp_maintenance", "Da verificare / TBD")
            note = answer.get("note", "").strip()
            photos = answer.get("photos", [])

            q_row = tbl.add_row()
            for idx, w in enumerate(chk_widths):
                q_row.cells[idx].width = w
            _docx_fill_cell(q_row.cells[0], f"{question_number}. {question}", bilingual=True, bold=True)
            _docx_fill_cell(
                q_row.cells[1],
                bmp_inst,
                bilingual=True,
                align=WD_ALIGN_PARAGRAPH.CENTER,
                bg_hex=BMP_INSTALLED_HEX.get(bmp_inst),
            )
            _docx_fill_cell(
                q_row.cells[2],
                bmp_maint,
                bilingual=True,
                align=WD_ALIGN_PARAGRAPH.CENTER,
                bg_hex=BMP_MAINTENANCE_HEX.get(bmp_maint),
            )

            n_row = tbl.add_row()
            for idx, w in enumerate(chk_widths):
                n_row.cells[idx].width = w
            note_cell = n_row.cells[0].merge(n_row.cells[2])
            note_cell.text = ""
            _docx_set_cell_margins(note_cell)
            _docx_set_cell_bg(note_cell, NOTE_BG_HEX)
            np = note_cell.paragraphs[0]
            np.paragraph_format.space_before = Pt(0)
            np.paragraph_format.space_after = Pt(0)
            r_b1 = np.add_run("Note-Evidenze / ")
            r_b1.bold = True
            r_b1.font.size = Pt(8.5)
            r_b2 = np.add_run("Notes")
            r_b2.bold = True
            r_b2.italic = True
            r_b2.font.size = Pt(8.5)
            r_b3 = np.add_run(f": {note if note else '—'}")
            r_b3.font.size = Pt(8.5)

            if photos:
                p_row = tbl.add_row()
                for idx, w in enumerate(chk_widths):
                    p_row.cells[idx].width = w
                photo_cell = p_row.cells[0].merge(p_row.cells[2])
                photo_cell.text = ""
                _docx_set_cell_margins(photo_cell, top=80, bottom=80, left=100, right=100)
                pp = photo_cell.paragraphs[0]
                pp.paragraph_format.space_before = Pt(0)
                pp.paragraph_format.space_after = Pt(2)
                for p_idx, photo in enumerate(photos):
                    run_img = pp.add_run()
                    run_img.add_picture(BytesIO(photo["data"]), width=Mm(54))
                    if p_idx % 3 != 2 and p_idx < len(photos) - 1:
                        pp.add_run("  ")
                    elif p_idx % 3 == 2 and p_idx < len(photos) - 1:
                        pp = photo_cell.add_paragraph()
                        pp.paragraph_format.space_before = Pt(2)
                        pp.paragraph_format.space_after = Pt(2)

    def add_docx_nc_box(header_text: str, content_text: str):
        box = doc.add_table(rows=2, cols=1)
        box.alignment = WD_TABLE_ALIGNMENT.CENTER
        box.autofit = False
        _docx_set_table_borders(box, border_color=BORDER_HEX)
        box.rows[0].cells[0].width = Mm(176)
        box.rows[1].cells[0].width = Mm(176)
        _docx_fill_cell(
            box.cell(0, 0),
            header_text,
            bilingual=True,
            bold=True,
            bg_hex=HEADER_BG_HEX,
            text_rgb=RGBColor(15, 23, 42),
        )
        _docx_set_cell_bottom_border(box.cell(0, 0), TEAL_HEX, sz="12")
        _docx_fill_cell(
            box.cell(1, 0),
            content_text.strip() if content_text.strip() else "\n\n",
            bilingual=False,
        )

    sp_before_nc = doc.add_paragraph()
    sp_before_nc.paragraph_format.space_before = Pt(0)
    sp_before_nc.paragraph_format.space_after = Pt(10)

    add_docx_nc_box("Non conformità rilevate / Non-compliance", metadata.get("non_compliance", ""))
    sp_nc = doc.add_paragraph()
    sp_nc.paragraph_format.space_before = Pt(0)
    sp_nc.paragraph_format.space_after = Pt(6)
    add_docx_nc_box(
        "Risoluzione non conformità rilevate precedentemente / Previous non-compliance resolution",
        metadata.get("prev_non_compliance_res", ""),
    )

    sig_p = doc.add_paragraph()
    sig_p.paragraph_format.space_before = Pt(14)
    _docx_write_bilingual(
        sig_p,
        "Firma ispettore / Inspector Signature: ____________________________________",
        font_size=9,
    )

    out_buf = BytesIO()
    doc.save(out_buf)
    return out_buf.getvalue()


st.set_page_config(page_title="LEED Site Inspection Checklist", page_icon="✅", layout="wide")

st.markdown(
    """
    <style>
    @import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&display=swap');

    html {
        scroll-behavior: smooth;
    }

    html, body, [class*="css"] {
        font-family: 'Inter', -apple-system, BlinkMacSystemFont, sans-serif;
    }
    .stApp {
        background-color: #FFFFFF;
        color: #0F172A;
    }
    div[data-testid="stExpander"] {
        background: #FFFFFF;
        border: 1px solid #E2E8F0;
        border-radius: 12px;
        box-shadow: 0 1px 3px rgba(15, 23, 42, 0.04);
        margin-bottom: 1rem;
    }
    div[data-testid="stExpander"] summary {
        font-weight: 600;
        font-size: 1rem;
        padding: 0.75rem 1rem;
    }
    [data-testid="stMetric"] {
        background: #FFFFFF;
        padding: 16px 20px;
        border-radius: 12px;
        border: 1px solid #E2E8F0;
        box-shadow: 0 1px 2px rgba(15, 23, 42, 0.03);
    }
    [data-testid="stMetricLabel"] {
        font-size: 0.8rem;
        font-weight: 500;
        color: #64748B;
        text-transform: uppercase;
        letter-spacing: 0.03em;
    }
    div.stDownloadButton > button[kind="primary"] {
        background-color: #4FA8BA;
        color: #FFFFFF;
        border: none;
        border-radius: 8px;
        font-weight: 600;
        padding: 0.6rem 1.2rem;
    }
    div.stDownloadButton > button[kind="primary"]:hover {
        background-color: #3E8E9E;
    }
    div.stDownloadButton > button:not([kind="primary"]) {
        border-radius: 8px;
        border: 1px solid #CBD5E1;
        font-weight: 500;
    }
    .intro {
        color: #475569;
        font-size: 0.95rem;
        margin-top: -0.4rem;
        margin-bottom: 1.5rem;
    }
    footer { visibility: hidden; }
    .sticky-nav {
        background: #FFFFFF;
        position: sticky;
        top: 0;
        z-index: 999;
        padding: 10px 0;
        margin-bottom: 16px;
        display: flex;
        gap: 10px;
        flex-wrap: nowrap;
        overflow-x: auto;
        border-bottom: 1px solid #E2E8F0;
    }
    .nav-tab {
        text-decoration: none;
        background: #FFFFFF;
        border: 1px solid #CBD5E1;
        border-radius: 10px;
        padding: 10px 18px;
        color: #0F172A;
        font-weight: 600;
        font-size: 0.95rem;
        white-space: nowrap;
        flex: 1 0 auto;
        text-align: center;
        transition: all 0.2s ease;
    }
    .nav-tab:hover {
        border-color: #4FA8BA;
        background: #F0F9FA;
    }
    .section-anchor {
        scroll-margin-top: 90px;
    }
    @media (max-width: 768px) {
        .nav-tab {
            padding: 8px 12px;
            font-size: 0.85rem;
        }
        div.stDownloadButton > button,
        div.stButton > button {
            width: 100%;
            min-height: 48px;
        }
        .block-container {
            padding-left: 1rem !important;
            padding-right: 1rem !important;
        }
    }
    </style>
    """,
    unsafe_allow_html=True,
)

# --- CABECERA CON LOGO ---
head_col1, head_col2 = st.columns([4, 1])
with head_col1:
    if LOGO_PATH.is_file():
        st.image(str(LOGO_PATH), width=170)
    st.title("Ispezione di cantiere / Site Inspection · LEED")
    st.markdown(
        '<p class="intro">Compila le verifiche, registra evidenze e azioni correttive, poi scarica il verbale in PDF o Word. / '
        "Complete the verifications, record evidence and corrective actions, then download the PDF or Word report.</p>",
        unsafe_allow_html=True,
    )
with head_col2:
    selected_insp_preview = st.session_state.get("inspectors") or []
    insp_label = ", ".join(selected_insp_preview) if selected_insp_preview else "Ispettore non selezionato"
    date_preview = st.session_state.get("inspection_date", date.today())
    date_str_preview = date_preview.strftime("%d/%m/%Y") if isinstance(date_preview, date) else ""
    st.markdown(
        f"""
        <div style="text-align:right; padding-top:16px; color:#475569; font-size:0.85rem;">
            <strong style="color:#0F172A;">{escape(insp_label)}</strong><br/>
            {escape(date_str_preview)}
        </div>
        """,
        unsafe_allow_html=True,
    )

# --- NAVIGAZIONE PRINCIPALE ---
st.markdown(
    """
    <nav class="sticky-nav">
        <a class="nav-tab" href="#dati-generali">1. Dati generali</a>
        <a class="nav-tab" href="#checklist">2. Checklist</a>
        <a class="nav-tab" href="#riepilogo-export">3. Riepilogo &amp; Export</a>
    </nav>
    """,
    unsafe_allow_html=True,
)

st.markdown('<div id="dati-generali" class="section-anchor"></div>', unsafe_allow_html=True)
st.subheader("1. Dati generali / General Info")

with st.container(border=True):
    # Riga 1: Commessa | Data ispezione | Ora inizio/fine
    r1_col1, r1_col2, r1_col3 = st.columns(3)
    with r1_col1:
        project = st.text_input("Commessa / Project Name *", key="project")
    with r1_col2:
        inspection_date = st.date_input("Data ispezione / Inspection Date", value=date.today(), format="DD/MM/YYYY", key="inspection_date")
    with r1_col3:
        col_t1, col_t2 = st.columns(2)
        with col_t1:
            start_time = st.time_input("Ora inizio / Start time", value=time(8, 0), key="start_time")
        with col_t2:
            end_time = st.time_input("Ora fine / End time", value=time(17, 0), key="end_time")

    # Riga 2: Ispettore | Titolo dell'ispettore | Email ispettore
    r2_col1, r2_col2, r2_col3 = st.columns(3)
    with r2_col1:
        selected_inspectors = st.multiselect(
            "Ispettore / Inspector(s) *",
            list(INSPECTORS_DIRECTORY.keys()),
            placeholder="Seleziona... / Select...",
            key="inspectors",
            on_change=_sync_inspector_details,
        )
    with r2_col2:
        inspector_titles = st.multiselect(
            "Titolo(i) di chi effettua l'ispezione / Inspector Title(s)",
            INSPECTOR_TITLES,
            placeholder="Seleziona... / Select...",
            key="inspector_titles",
        )
    with r2_col3:
        inspector_email = st.text_input(
            "Email ispettore / Inspector Email(s)",
            key="inspector_email",
        )

    # Riga 3: Tipo di ispezione | Indirizzo (+ Meteo) | Fase costruttiva (multipla)
    r3_col1, r3_col2, r3_col3 = st.columns(3)
    with r3_col1:
        inspection_type = st.selectbox("Tipo di ispezione / Inspection type", INSPECTION_TYPES, key="inspection_type")
    with r3_col2:
        address = st.text_input("Indirizzo / Address", key="address")
        weather = "Non disponibile / Not available"
        weather_source = ""
        geocoded_location = None
        if address.strip():
            try:
                geocoded_location = geocodificar_direccion(address.strip())
                city = geocoded_location["city"] or geocoded_location["display_name"]
                maps_url = (
                    "https://www.google.com/maps/search/?api=1"
                    f"&query={geocoded_location['lat']},{geocoded_location['lon']}"
                )
                st.caption(
                    f"Ubicación detectada: {city} — "
                    f"[Abrir en Google Maps]({maps_url})"
                )
            except WeatherLookupError as error:
                st.warning(str(error))

        if geocoded_location and isinstance(inspection_date, date):
            try:
                with st.spinner("Recupero automatico del meteo... / Fetching weather automatically..."):
                    weather_data = fetch_weather(
                        geocoded_location["lat"],
                        geocoded_location["lon"],
                        geocoded_location["city"] or geocoded_location["display_name"],
                        inspection_date.isoformat(),
                    )
                weather = weather_data["summary"]
                weather_source = weather_data["data_source"]
                weather_label = (
                    "Meteo storico stimato / Estimated historical weather"
                    if inspection_date < date.today()
                    else "Meteo previsto / Weather forecast"
                )
                st.success(f"**{weather_label}:** {weather}")
                st.caption(
                    f"Fonte / Source: Open-Meteo, {weather_source}. I dati passati sono stime "
                    "retrospettive del modello / Past data are retrospective model estimates."
                )
            except WeatherLookupError as error:
                st.warning(str(error))
        elif not address.strip():
            st.caption("Inserisci l'indirizzo per recuperare automaticamente il meteo della data selezionata. / Enter the address to automatically retrieve the weather for the selected date.")
    with r3_col3:
        selected_phases = st.multiselect(
            "Fase costruttiva / Construction Phase",
            CONSTRUCTION_PHASES,
            placeholder="Seleziona... / Select...",
            key="phase",
        )

with st.container(border=True):
    st.markdown("##### Eventi meteorici e fuoriuscite / Storm events and discharges")
    col_e1, col_e2 = st.columns([1, 2])
    with col_e1:
        storm_event = st.radio("Evento meteorico dall'ultima ispezione? / Storm event since last inspection?", ["No", "Sì / Yes"], key="storm_event", horizontal=True)
    with col_e2:
        storm_details = st.text_input("Data/ora inizio, durata (ore), mm precipitazione / Start date/time, duration (hrs), mm precipitation:", disabled=(storm_event == "No"), key="storm_details")

    col_e3, col_e4 = st.columns([1, 2])
    with col_e3:
        spill_past = st.radio("Fuoriuscita dall'ultima ispezione? / Discharges since the last inspection?", ["No", "Sì / Yes"], key="spill_past", horizontal=True)
    with col_e4:
        spill_past_details = st.text_input("Descrivere la fuoriuscita passata / Describe the past discharge:", disabled=(spill_past == "No"), key="spill_past_details")

    col_e5, col_e6 = st.columns([1, 2])
    with col_e5:
        spill_current = st.radio("Fuoriuscita al momento dell'ispezione? / Discharges at the time of inspection?", ["No", "Sì / Yes"], key="spill_current", horizontal=True)
    with col_e6:
        spill_current_details = st.text_input("Descrivere la fuoriuscita attuale / Describe the current discharge:", disabled=(spill_current == "No"), key="spill_current_details")

with st.container(border=True):
    st.markdown("##### Tipologia di Ispezione / Type of Inspection")
    st.write("Seleziona le checklist che vuoi compilare in questa sessione: / Select the checklists you want to complete in this session:")
    col1, col2, col3 = st.columns(3)
    with col1:
        esc_active = st.checkbox("ESC Inspection Checklist", value=False)
        esc_additional = False
        if esc_active:
            esc_additional = st.checkbox(ADDITIONAL_SECTION_TITLE, value=False, key="esc_additional")
    with col2:
        cdwm_active = st.checkbox("CDWM Inspection Checklist", value=False)
    with col3:
        iaq_active = st.checkbox("IAQ Inspection Checklist", value=False)

active_checklists = {}
if esc_active:
    active_checklists["ESC Inspection Checklist"] = CHECKLIST_DATA["ESC Inspection Checklist"]
    if esc_additional:
        active_checklists[ADDITIONAL_SECTION_TITLE] = CHECKLIST_DATA[ADDITIONAL_SECTION_TITLE]
if cdwm_active:
    active_checklists["CDWM Inspection Checklist"] = CHECKLIST_DATA["CDWM Inspection Checklist"]
if iaq_active:
    active_checklists["IAQ Inspection Checklist"] = CHECKLIST_DATA["IAQ Inspection Checklist"]

current_project = st.session_state.get("project", "").strip()
current_address = st.session_state.get("address", "").strip()
formatted_date_str = inspection_date.strftime("%d/%m/%Y") if isinstance(inspection_date, date) else ""

answered_count = 0
no_count = 0
applicable_count = 0
total_count = 0

st.divider()
st.markdown('<div id="checklist" class="section-anchor"></div>', unsafe_allow_html=True)
st.subheader("2. Checklist")

if not active_checklists:
    st.warning("Seleziona almeno una tipologia di ispezione nella scheda '1. Dati generali'. / Select at least one type of inspection in tab '1. Dati generali'.")
else:
    metrics_placeholder = st.empty()

    for section, questions in active_checklists.items():
        section_index = list(CHECKLIST_DATA.keys()).index(section)
        total_count += len(questions)
        with st.expander(section, expanded=True):
            for question_index, question in enumerate(questions):
                question_number = question_index + 1
                key = f"q_{section_index}_{question_index}"
                with st.container(border=True):
                    question_col, status_col1, status_col2 = st.columns([2, 1, 1])
                    with question_col:
                        st.markdown(f"**{question_number}. {question}**")
                        note = st.text_area(
                            "Note / evidenze / azione correttiva",
                            key=f"{key}_note",
                            height=68,
                            placeholder="Aggiungi riferimenti, dettagli, responsabile e scadenza se necessario.",
                        )
                    with status_col1:
                        bmp_installed = st.selectbox(
                            "BMP installata? / Installed?",
                            STATUSES,
                            key=f"{key}_bmp_inst",
                            on_change=_sync_na_maintenance,
                            args=(key,),
                        )
                    with status_col2:
                        bmp_maintenance = st.selectbox(
                            "Manutenzione? / Maintenance?",
                            STATUSES,
                            key=f"{key}_bmp_maint",
                        )

                    uploaded_photos = st.file_uploader(
                        "Foto della verifica / Verification photo",
                        type=["jpg", "jpeg", "png", "heic", "heif"],
                        accept_multiple_files=True,
                        key=f"{key}_photos",
                        help="Supporta JPG, PNG, e formati iPhone HEIC/HEIF.",
                    )
                    photos = []
                    if uploaded_photos:
                        p_cols = st.columns(min(len(uploaded_photos), 4))
                        for p_idx, uploaded_photo in enumerate(uploaded_photos):
                            photo_data = uploaded_photo.getvalue()
                            photo_name = uploaded_photo.name
                            if len(photo_data) > 10 * 1024 * 1024:
                                st.error(f"{photo_name}: supera il limite di 10 MB.")
                                continue
                            if photo_name.lower().endswith(('.heic', '.heif')) and not HEIF_SUPPORTED:
                                st.error(f"{photo_name}: libreria 'pillow-heif' non installata.")
                                continue
                            try:
                                photo_data = watermark_photo(photo_data, current_project, formatted_date_str, current_address)
                            except Exception as e:
                                st.warning(f"Impossibile elaborare {photo_name}: {e}")
                                continue
                            photos.append({"data": photo_data})
                            with p_cols[p_idx % 4]:
                                st.image(photo_data, width=180)

                st.session_state[key] = {
                    "bmp_installed": bmp_installed,
                    "bmp_maintenance": bmp_maintenance,
                    "note": note,
                    "photos": photos,
                }

                if bmp_installed != "Da verificare / TBD" or bmp_maintenance != "Da verificare / TBD":
                    answered_count += 1
                if bmp_installed != "N/A" or bmp_maintenance != "N/A":
                    applicable_count += 1
                if bmp_installed == "No" or bmp_maintenance == "Sì / Yes":
                    no_count += 1

    with metrics_placeholder.container():
        m1, m2, m3 = st.columns(3)
        m1.metric("Verifiche completate / Completed", f"{answered_count} / {total_count}")
        m2.metric("Allerte / Alerts", no_count)
        m3.metric("Verifiche applicabili / Applicable", applicable_count)
        st.progress(answered_count / total_count if total_count else 0.0)

st.divider()
st.markdown('<div id="riepilogo-export" class="section-anchor"></div>', unsafe_allow_html=True)
st.subheader("3. Riepilogo & Export / Summary")

if not active_checklists:
    st.warning("Seleziona almeno una checklist prima di esportare.")
else:
    m1, m2, m3 = st.columns(3)
    m1.metric("Verifiche completate / Completed", f"{answered_count} / {total_count}")
    m2.metric("Allerte / Alerts", no_count)
    m3.metric("Verifiche applicabili / Applicable", applicable_count)
    st.progress(answered_count / total_count if total_count else 0.0)

    with st.container(border=True):
        col_nc1, col_nc2 = st.columns(2)
        with col_nc1:
            non_compliance = st.text_area(
                "Non conformità rilevate / Non-compliance",
                key="non_compliance",
                height=130,
                placeholder="Elencare eventuali non conformità riscontrate durante l'ispezione.",
            )
        with col_nc2:
            prev_non_compliance_res = st.text_area(
                "Risoluzione non conformità rilevate precedentemente / Previous non-compliance resolution",
                key="prev_non_compliance_res",
                height=130,
                placeholder="Descrivere le azioni correttive attuate per chiudere le non conformità precedenti.",
            )

    selected_titles = st.session_state.get("inspector_titles", [])
    metadata = {
        "project": current_project or "—",
        "site": st.session_state.get("site", "").strip() or "—",
        "address": current_address or "—",
        "phase": ", ".join(selected_phases) if selected_phases else "—",
        "inspection_date": formatted_date_str or "—",
        "time_range": f"{st.session_state.get('start_time', '—')} - {st.session_state.get('end_time', '—')}",
        "inspection_type": inspection_type or "—",
        "inspector": ", ".join(selected_inspectors) if selected_inspectors else "—",
        "inspector_titles": ", ".join(selected_titles) if selected_titles else "—",
        "inspector_email": st.session_state.get("inspector_email", "").strip() or "—",
        "weather": f"{weather}\nData: {weather_source or 'N/A'}\nSource: Open-Meteo (CC BY 4.0)",
        "storm_event": f"Sì / Yes: {st.session_state.get('storm_details', '')}" if st.session_state.get('storm_event') == "Sì / Yes" else "No",
        "spill_past": f"Sì / Yes: {st.session_state.get('spill_past_details', '')}" if st.session_state.get('spill_past') == "Sì / Yes" else "No",
        "spill_current": f"Sì / Yes: {st.session_state.get('spill_current_details', '')}" if st.session_state.get('spill_current') == "Sì / Yes" else "No",
        "non_compliance": non_compliance.strip(),
        "prev_non_compliance_res": prev_non_compliance_res.strip(),
    }

    answers = {
        f"q_{list(CHECKLIST_DATA.keys()).index(section)}_{question_index}": st.session_state.get(
            f"q_{list(CHECKLIST_DATA.keys()).index(section)}_{question_index}",
            {"bmp_installed": "Da verificare / TBD", "bmp_maintenance": "Da verificare / TBD", "note": "", "photos": []},
        )
        for section, questions in active_checklists.items()
        for question_index, _ in enumerate(questions)
    }

    base_filename, validation_errors = _build_report_base_filename(
        inspection_date,
        current_project,
        active_checklists,
    )

    if validation_errors:
        st.warning(
            "Impossibile generare o scaricare i report perché "
            + ", ".join(validation_errors)
            + "."
        )
        dl_col1, dl_col2, dl_col3 = st.columns(3)
        with dl_col1:
            st.button("Scarica checklist in PDF", disabled=True, type="primary", use_container_width=True)
        with dl_col2:
            st.button("Scarica checklist in Word (.docx)", disabled=True, use_container_width=True)
        with dl_col3:
            st.button("Scarica PDF + Word (.zip)", disabled=True, use_container_width=True)
    else:
        pdf_bytes = make_pdf(metadata, answers, active_checklists)
        docx_bytes = make_docx(metadata, answers, active_checklists)

        zip_buffer = BytesIO()
        with zipfile.ZipFile(zip_buffer, "w", compression=zipfile.ZIP_DEFLATED) as archive:
            archive.writestr(f"{base_filename}.pdf", pdf_bytes)
            archive.writestr(f"{base_filename}.docx", docx_bytes)
        zip_bytes = zip_buffer.getvalue()

        dl_col1, dl_col2, dl_col3 = st.columns(3)
        with dl_col1:
            st.download_button(
                "Scarica checklist in PDF",
                data=pdf_bytes,
                file_name=f"{base_filename}.pdf",
                mime="application/pdf",
                type="primary",
                use_container_width=True,
            )
        with dl_col2:
            st.download_button(
                "Scarica checklist in Word (.docx)",
                data=docx_bytes,
                file_name=f"{base_filename}.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                use_container_width=True,
            )
        with dl_col3:
            st.download_button(
                "Scarica PDF + Word (.zip)",
                data=zip_bytes,
                file_name=f"{base_filename}.zip",
                mime="application/zip",
                use_container_width=True,
            )
