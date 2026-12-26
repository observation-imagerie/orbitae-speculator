import streamlit as st
import requests
import json
import os
import time
import math
from datetime import datetime, date, timedelta
import pandas as pd
from io import BytesIO, StringIO
import matplotlib.pyplot as plt

def generate_exports(df, prefix, metadata=None):
    """Génère les différents formats d'export avec en-tête."""
    meta = metadata or {}
    header_lines = [
        "Orbitæ Speculator — Auteur : Arnaud Fiocret ©",
        f"Instant de calcul : {meta.get('elev_dt', 'N/A')} UTC",
        f"Lieu : {meta.get('location', 'N/A')} (lat={meta.get('lat', 'N/A')}, lon={meta.get('lon', 'N/A')})",
        f"Instrumentation : {meta.get('instrument', 'N/A')}",
        f"Échantillonnage : {meta.get('sampling', 'N/A')} \"/pixel",
        "",
        "Réglages de sélection :",
        f"  Type d'objets : {meta.get('type_objets', 'N/A')}",
        f"  Numérotation : {meta.get('numbering', 'N/A')}",
        f"  Vmag min : {meta.get('vmag_min', 'N/A')}",
        f"  Vmag max : {meta.get('vmag_max', 'N/A')}",
        f"  Élévation minimale : {meta.get('elev_min', 'N/A')}°",
        f"  Azimut min : {meta.get('azi_min', 'N/A')}°",
        f"  Azimut max : {meta.get('azi_max', 'N/A')}°",
        f"  Vitesse apparente min : {meta.get('speed_min', 'N/A')} \"/min",
        f"  Vitesse apparente max : {meta.get('speed_max', 'N/A')} \"/min",
        f"  Précision astrométrique maxi : {meta.get('precision_px', 'N/A')} px",
        f"  Temps de pose maxi : {meta.get('pose_max_s', 'N/A')} s",
        f"  Nombre de captures min : {meta.get('min_captures', 'N/A')}",
        f"  Tranche de numéro : {meta.get('desig_range', 'N/A')}",
        f"  Temps total estimé de la session : {meta.get('temps_total_estime_min', 'N/A')} min",
        "",
    ]
    header_text = "\n".join(header_lines)

    # CSV
    csv_content = header_text + "\n" + df.to_csv(index=False)
    st.download_button("📥 CSV", data=csv_content.encode("utf-8"), file_name=f"{prefix}.csv", mime="text/csv")

    # JSON
    json_obj = {
        "metadata": meta,
        "objects": df.to_dict(orient="records")
    }
    json_data = json.dumps(json_obj, indent=2, ensure_ascii=False).encode("utf-8")
    st.download_button("📥 JSON", data=json_data, file_name=f"{prefix}.json", mime="application/json")

    # Texte formaté
    text_lines = header_lines + ["Liste d'observation", "=" * 60, ""]
    for _, row in df.iterrows():
        text_lines.append(f"{row.get('Désignation', '?')}  {row.get('Nom', '')}")
        vitesse = row.get('Vitesse ("/min)', '?')
        pa = row.get("PA (°)")
        pa_txt = ""
        if pa is not None and not (isinstance(pa, float) and math.isnan(pa)):
            pa_txt = f"   PA: {pa}°"
        text_lines.append(f"  Mag: {row.get('Vmag (Horizons)', '?')}   "
                          f"Élév: {row.get('Élévation (°)', '?')}°   Az: {row.get('Azimut (°)', '?')}°   "
                          f"Vit: {vitesse} \"/min{pa_txt}")
        integ = row.get("Temps d'intégration (min)", '?')
        observ = row.get("Temps d'observation (min)", '?')
        text_lines.append(f"  Pose: {row.get('Pose (s)', '?')}s   Précision: {row.get('Précision (px)', '?')} px   "
                          f"Traînée cumulée: {row.get('Traînée cumulée (px)', '?')} px   "
                          f"Mesures: {row.get('Nb mesures', '?')}   Intégration: {integ} min   Observation: {observ} min")
        text_lines.append("")
    text_data = "\n".join(text_lines).encode("utf-8")
    st.download_button("📥 Texte", data=text_data, file_name=f"{prefix}.txt", mime="text/plain")

    # Excel
    excel_buffer = BytesIO()
    with pd.ExcelWriter(excel_buffer, engine="openpyxl") as writer:
        # Feuille metadata
        meta_df = pd.DataFrame(list(meta.items()), columns=["Champ", "Valeur"])
        meta_df.to_excel(writer, index=False, sheet_name="Métadonnées")
        # Feuille données
        df.to_excel(writer, index=False, sheet_name="Observations")
    st.download_button("📥 Excel", data=excel_buffer.getvalue(), file_name=f"{prefix}.xlsx",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

# ---------------------------------------------------------------------------
# Constants & persistence
# ---------------------------------------------------------------------------
LOCATIONS_FILE = "locations.json"
INSTRUMENTS_FILE = "instruments.json"
FILTERS_FILE = "filters.json"
DOWNLOADS_FILE = "downloads.json"
DATA_DIR = "data"
MPCORB_FILE = os.path.join(DATA_DIR, "MPCORB.DAT")
COMETS_FILE = os.path.join(DATA_DIR, "AllCometEls.txt")
SCOUT_URL = "https://ssd-api.jpl.nasa.gov/scout.api"
SBWOBS_URL = "https://ssd-api.jpl.nasa.gov/sbwobs.api"

def query_scout_ephemeris(tdes, lat, lon, alt, dt_str):
    """Interroge Scout en mode éphéméride pour un objet NEOCP."""
    try:
        params = {
            "tdes": tdes,
            "eph-start": dt_str.replace(" ", "T"),
            "eph-stop": dt_str.replace(" ", "T"),
            "eph-step": "1m",
            "obs-code": "500",
        }
        r = requests.get(SCOUT_URL, params=params, timeout=30)
        r.raise_for_status()
        data = r.json()
        if "data" in data and data["data"]:
            ephem = data["data"][0] if isinstance(data["data"], list) else data["data"]
            return {
                "ra": ephem.get("ra") or ephem.get("RA"),
                "dec": ephem.get("dec") or ephem.get("Dec"),
                "elev": ephem.get("elev") or ephem.get("El"),
                "azi": ephem.get("azi") or ephem.get("Az"),
                "vmag": ephem.get("vmag") or ephem.get("V"),
                "rate": ephem.get("rate"),
            }
        return None
    except Exception:
        return None

def fetch_scout_neocp():
    """Récupère la liste actuelle des objets NEOCP via l'API JPL Scout (avec détail)."""
    try:
        r = requests.get(SCOUT_URL, timeout=30)
        r.raise_for_status()
        data = r.json()
        objects = []
        for obj in data.get("data", [])[:60]:
            tdes = obj.get("objectName") or obj.get("tdes")
            if not tdes:
                continue
            # Détail pour avoir Vmag et RA
            try:
                rd = requests.get(SCOUT_URL, params={"tdes": tdes}, timeout=15)
                if rd.status_code == 200:
                    det = rd.json()
                    objects.append({
                        "tdes": tdes,
                        "name": det.get("fullname") or tdes,
                        "vmag": det.get("Vmag"),
                        "ra": det.get("ra"),
                        "dec": det.get("dec"),
                        "elong": det.get("elong"),
                        "rate": det.get("rate"),
                        "neoScore": det.get("neoScore"),
                    })
                    time.sleep(0.15)
                    continue
            except Exception:
                pass
            objects.append({
                "tdes": tdes,
                "name": obj.get("fullname") or tdes,
                "vmag": obj.get("Vmag"),
                "ra": obj.get("ra"),
                "dec": obj.get("dec"),
                "elong": obj.get("elong"),
                "rate": obj.get("rate"),
                "neoScore": obj.get("neoScore"),
            })
        return objects
    except Exception as e:
        st.warning(f"Erreur Scout API : {e}")
        return []
    """Récupère la liste actuelle des objets NEOCP via l'API JPL Scout."""
    try:
        r = requests.get(SCOUT_URL, timeout=30)
        r.raise_for_status()
        data = r.json()
        objects = []
        for obj in data.get("data", []):
            tdes = obj.get("objectName") or obj.get("tdes")
            if tdes:
                objects.append({
                    "tdes": tdes,
                    "name": obj.get("fullname") or tdes,
                    "vmag": obj.get("vInf") or obj.get("H") or obj.get("rate"),
                })
        return objects[:80]
    except Exception as e:
        st.warning(f"Erreur Scout API : {e}")
        return []
HORIZONS_URL = "https://ssd.jpl.nasa.gov/api/horizons.api"

# URLs
MPC_ORBITS_URL = "https://minorplanetcenter.net/iau/MPCORB/MPCORB.DAT"
MPC_COMETS_URL = "https://www.minorplanetcenter.net/iau/MPCORB/AllCometEls.txt"

os.makedirs(DATA_DIR, exist_ok=True)

def load_json(filename):
    if os.path.exists(filename):
        with open(filename, "r", encoding="utf-8") as f:
            return json.load(f)
    return {}

def save_json(filename, data):
    with open(filename, "w", encoding="utf-8") as f:
        json.dump(data, f, indent=2, ensure_ascii=False)

def fetch_heavens_above_comets(lat, lon):
    """Récupère la liste des comètes observables depuis Heavens-Above."""
    try:
        url = f"https://www.heavens-above.com/Comets.aspx?lat={lat}&lng={lon}&alt=0&tz=UCT"
        r = requests.get(url, timeout=30, headers={"User-Agent": "Mozilla/5.0"})
        r.raise_for_status()
        import re
        comets = []
        # Pattern adapté à la structure réelle
        pattern = r'<a href="comet\.aspx[^"]*">([^<]+)</a></td><td[^>]*>([\d.]+)</td>.*?<td[^>]*><span[^>]*>([-\d.]+)°</span></td><td[^>]*>([\d.]+)°'
        matches = re.findall(pattern, r.text, re.DOTALL)
        for m in matches:
            name = m[0].strip()
            try:
                mag = float(m[1])
                alt = float(m[2])
                azi = float(m[3])
                if alt > 0:
                    comets.append({"name": name, "mag": mag, "alt": alt, "azi": azi})
            except:
                continue
        return comets
    except Exception as e:
        st.warning(f"Erreur Heavens-Above : {e}")
        return []

def download_file(url, dest_path, label):
    try:
        r = requests.get(url, stream=True, timeout=120)
        r.raise_for_status()
        with open(dest_path, "wb") as f:
            for chunk in r.iter_content(chunk_size=8192):
                f.write(chunk)
        downloads = load_json(DOWNLOADS_FILE)
        downloads[label] = datetime.utcnow().strftime("%Y-%m-%d %H:%M UTC")
        save_json(DOWNLOADS_FILE, downloads)
        return True, downloads[label]
    except Exception as e:
        return False, str(e)

# ---------------------------------------------------------------------------
# API functions
# ---------------------------------------------------------------------------
@st.cache_data(ttl=3600)
def query_sbwobs(lat, lon, alt, obs_date, vmag_min, vmag_max, elev_min, group, maxoutput):
    params = {
        "sb-kind": "a",
        "lat": lat,
        "lon": lon,
        "alt": alt,
        "obs-time": obs_date,
        "elev-min": elev_min,
        "optical": "true",
        "fmt-ra-dec": "true",
        "maxoutput": maxoutput,
        "output-sort": "vmag",
    }
    if group:
        params["sb-group"] = group
    if vmag_min is not None:
        params["vmag-min"] = vmag_min
    if vmag_max is not None:
        params["vmag-max"] = vmag_max

    r = requests.get(SBWOBS_URL, params=params, timeout=90)
    r.raise_for_status()
    return r.json()

def query_horizons(designation, lat, lon, alt, dt_str, is_comet=False):
    """Return dict with azi, elev, apmag, sky_motion for a precise datetime (UTC)."""
    start = dt_str
    try:
        dt = datetime.strptime(dt_str, "%Y-%m-%d %H:%M")
        stop_dt = dt + timedelta(minutes=1)
        stop = stop_dt.strftime("%Y-%m-%d %H:%M")
    except Exception:
        stop = dt_str

    # Pour les comètes, on nettoie la désignation
    cmd = designation
    if is_comet:
        # Retirer les parenthèses et espaces superflus
        cmd = designation.replace("(", "").replace(")", "").strip()

    params = {
        "format": "json",
        "COMMAND": f"'{cmd}'",
        "OBJ_DATA": "NO",
        "MAKE_EPHEM": "YES",
        "EPHEM_TYPE": "OBSERVER",
        "CENTER": "coord@399",
        "COORD_TYPE": "GEODETIC",
        "SITE_COORD": f"{lon},{lat},{alt}",
        "START_TIME": start,
        "STOP_TIME": stop,
        "STEP_SIZE": "1 m",
        "QUANTITIES": "1,4,9,47",  # RA/Dec, AZ/EL, APmag, Sky_motion
        "CSV_FORMAT": "YES",
    }
    try:
        r = requests.get(HORIZONS_URL, params=params, timeout=40)
        r.raise_for_status()
        text = r.json().get("result", "")
        start_idx = text.find("$$SOE")
        end_idx = text.find("$$EOE")
        if start_idx == -1:
            return None
        block = text[start_idx:end_idx]
        for line in block.splitlines():
            line = line.strip()
            if not line or line.startswith("$") or "Azi" in line or "Date__" in line:
                continue
            if "," in line and line[0].isdigit():
                parts = [p.strip() for p in line.split(",")]
                # date, empty, marker, RA, Dec, Azi, Elev, APmag, S-brt, Sky_motion, Sky_mot_PA, RelVel-ANG
                if len(parts) >= 10:
                    try:
                        ra = parts[3].strip()
                        dec = parts[4].strip()
                        azi = float(parts[5])
                        elev = float(parts[6])
                        apmag = float(parts[7])
                        sky = float(parts[9])
                        sky_pa = None
                        if len(parts) > 10 and parts[10]:
                            try:
                                sky_pa = float(parts[10])
                            except ValueError:
                                sky_pa = None
                        return {"ra": ra, "dec": dec, "azi": azi, "elev": elev, "apmag": apmag, "sky_motion": sky, "sky_mot_pa": sky_pa}
                    except (ValueError, IndexError):
                        continue
        return None
    except Exception as e:
        st.warning(f"Horizons error for {designation}: {e}")
        return None

def compute_sampling(focal_mm, pixel_um):
    if focal_mm <= 0 or pixel_um <= 0:
        return 0.0
    return (pixel_um / focal_mm) * 206.265

def solar_elevation_deg(lat, lon, dt_utc):
    """Élévation géométrique du centre du Soleil (degrés), sans réfraction. dt_utc naïf = UTC."""
    y, m, d = dt_utc.year, dt_utc.month, dt_utc.day
    hour = dt_utc.hour + dt_utc.minute / 60.0 + dt_utc.second / 3600.0
    if m <= 2:
        y -= 1
        m += 12
    A = int(y / 100)
    B = 2 - A + int(A / 4)
    jd = int(365.25 * (y + 4716)) + int(30.6001 * (m + 1)) + d + B - 1524.5 + hour / 24.0
    n = jd - 2451545.0
    L = (280.460 + 0.9856474 * n) % 360.0
    g = math.radians((357.528 + 0.9856003 * n) % 360.0)
    lam = math.radians((L + 1.915 * math.sin(g) + 0.020 * math.sin(2 * g)) % 360.0)
    eps = math.radians(23.439 - 0.0000004 * n)
    dec = math.asin(max(-1.0, min(1.0, math.sin(eps) * math.sin(lam))))
    ra = math.atan2(math.cos(eps) * math.sin(lam), math.cos(lam))
    gmst = (280.46061837 + 360.98564736629 * n) % 360.0
    ha = math.radians(gmst + lon) - ra
    lat_r = math.radians(lat)
    sin_alt = math.sin(lat_r) * math.sin(dec) + math.cos(lat_r) * math.cos(dec) * math.cos(ha)
    return math.degrees(math.asin(max(-1.0, min(1.0, sin_alt))))


def astronomical_night(lat, lon, base, hours):
    """Retourne les plages de nuit astronomique (Soleil ≤ −18°) et les franchissements, en heures depuis base."""
    nmin = int(hours * 60)
    elevs = [solar_elevation_deg(lat, lon, base + timedelta(minutes=m)) for m in range(nmin + 1)]
    spans = []
    crossings = []
    in_night = elevs[0] <= -18.0
    start = 0.0
    for m in range(1, nmin + 1):
        night = elevs[m] <= -18.0
        if night == in_night:
            continue
        e0, e1 = elevs[m - 1], elevs[m]
        frac = 0.0 if e1 == e0 else (-18.0 - e0) / (e1 - e0)
        frac = min(1.0, max(0.0, frac))
        x = ((m - 1) + frac) / 60.0
        crossings.append(x)
        if in_night:
            spans.append((start, x))
        else:
            start = x
        in_night = night
    if in_night:
        spans.append((start, float(hours)))
    return spans, crossings


def plot_altitude(desig, lat, lon, alt, base_dt_str, hours=6, full_name=None, is_comet=False):
    """Trace l'élévation de l'instant choisi à +N heures, avec nuit astronomique."""
    try:
        base = datetime.strptime(base_dt_str, "%Y-%m-%d %H:%M")
    except Exception:
        base = datetime.utcnow()
    times = [base + timedelta(hours=h) for h in range(0, hours + 1)]
    elevs = []
    labels = []
    for t in times:
        dt_str = t.strftime("%Y-%m-%d %H:%M")
        h = query_horizons(desig, lat, lon, alt, dt_str, is_comet=is_comet)
        elevs.append(h["elev"] if h and h.get("elev") is not None else None)
        labels.append(t.strftime("%H:%M"))
        time.sleep(0.2)

    night_spans, crossings = astronomical_night(lat, lon, base, hours)

    display_name = full_name or desig
    fig, ax = plt.subplots(figsize=(8, 4.2))
    ax.set_facecolor("#fff4c2")  # journée : Soleil au-dessus de −18°
    for i, (a, b) in enumerate(night_spans):
        ax.axvspan(a, b, facecolor="#d9d9d9", zorder=0, label="Nuit astronomique" if i == 0 else None)
    for i, x in enumerate(crossings):
        ax.axvline(x, color="red", linestyle="-", linewidth=1.3, zorder=2,
                   label="−18°" if i == 0 else None)
    ax.plot(range(len(labels)), elevs, marker="o", color="#1f77b4", zorder=3, label="Élévation")
    ax.axhline(0, color="red", linestyle="--", linewidth=0.8, zorder=3, label="Horizon")
    ax.set_xlim(0, hours)
    ax.set_xticks(range(len(labels)))
    ax.set_xticklabels(labels, rotation=45)
    ax.set_ylabel("Élévation (°)")
    ax.set_title(f"Altitude de {display_name}\n(+{hours}h à partir de {base.strftime('%H:%M')} UTC)\nOrbitæ Speculator élaboré par Arnaud Fiocret", fontsize=10)
    ax.grid(True, alpha=0.3, zorder=1)
    from matplotlib.patches import Patch
    handles, labels_leg = ax.get_legend_handles_labels()
    handles.insert(0, Patch(facecolor="#fff4c2", edgecolor="#d4c56a", label="Journée"))
    labels_leg.insert(0, "Journée")
    ax.legend(handles, labels_leg)
    plt.tight_layout()
    return fig

def find_rise_set(desig, lat, lon, alt, is_comet=False):
    """Calcule approximativement l'heure de lever et de coucher (±12 h)."""
    now = datetime.utcnow()
    samples = []
    for h in range(0, 25, 1):  # toutes les heures sur 24 h
        t = now + timedelta(hours=h)
        dt_str = t.strftime("%Y-%m-%d %H:%M")
        res = query_horizons(desig, lat, lon, alt, dt_str, is_comet=is_comet)
        elev = res["elev"] if res and res.get("elev") is not None else -90
        samples.append((t, elev))
        time.sleep(0.15)

    rise = set_ = None
    for i in range(1, len(samples)):
        prev_t, prev_e = samples[i-1]
        curr_t, curr_e = samples[i]
        if prev_e < 0 <= curr_e and rise is None:
            rise = curr_t.strftime("%H:%M")
        if prev_e >= 0 > curr_e and set_ is None:
            set_ = curr_t.strftime("%H:%M")
    return rise or "—", set_ or "—"
    """Trace l'élévation ±6 h autour de maintenant."""
    now = datetime.utcnow()
    times = [now + timedelta(hours=h) for h in range(-6, 7)]
    elevs = []
    labels = []
    for t in times:
        dt_str = t.strftime("%Y-%m-%d %H:%M")
        h = query_horizons(desig, lat, lon, alt, dt_str, is_comet=is_comet)
        elevs.append(h["elev"] if h and h.get("elev") is not None else None)
        labels.append(t.strftime("%H:%M"))
        time.sleep(0.3)

    fig, ax = plt.subplots(figsize=(8, 4))
    ax.plot(range(len(labels)), elevs, marker="o", color="#1f77b4")
    ax.axhline(0, color="red", linestyle="--", linewidth=0.8, label="Horizon")
    ax.set_xticks(range(len(labels)))
    ax.set_xticklabels(labels, rotation=45)
    ax.set_ylabel("Élévation (°)")
    ax.set_title(f"Altitude de {desig} (±6 h)")
    ax.grid(True, alpha=0.3)
    ax.legend()
    plt.tight_layout()
    return fig
    if focal_mm <= 0 or pixel_um <= 0:
        return 0.0
    return (pixel_um / focal_mm) * 206.265

# ---------------------------------------------------------------------------
# Mode hors-ligne simplifié
# ---------------------------------------------------------------------------
# ---------------------------------------------------------------------------
# Streamlit UI
# ---------------------------------------------------------------------------
st.set_page_config(page_title="Orbitæ Speculator", layout="wide")

st.title("🔭 Orbitæ Speculator")
st.markdown(
    '**Auteur : <a href="https://observation-et-imagerie.fr" target="_blank" style="color: #1f77b4; text-decoration: none;">Arnaud Fiocret</a>**',
    unsafe_allow_html=True,
)
st.markdown("Observateur des orbites — NEA, PHA, ceinture principale et comètes.")

# ---------------------------------------------------------------------------
# Sidebar - Locations
# ---------------------------------------------------------------------------
st.sidebar.header("📍 Lieux d'observation")
locations = load_json(LOCATIONS_FILE)

with st.sidebar.expander("Ajouter / modifier un lieu"):
    new_name = st.text_input("Nom du lieu", key="new_name")
    new_lat = st.number_input("Latitude", value=48.96, format="%.4f", key="new_lat")
    new_lon = st.number_input("Longitude", value=2.55, format="%.4f", key="new_lon")
    new_alt = st.number_input("Altitude (km)", value=0.08, format="%.3f", key="new_alt")
    if st.button("Enregistrer le lieu"):
        if new_name:
            locations[new_name] = {"lat": new_lat, "lon": new_lon, "alt": new_alt}
            save_json(LOCATIONS_FILE, locations)
            st.success(f"Lieu '{new_name}' enregistré")
            st.rerun()

loc_names = list(locations.keys()) or ["(aucun)"]
selected_loc_name = st.sidebar.selectbox("Lieu enregistré", loc_names)

use_manual = st.sidebar.checkbox("Utiliser des coordonnées manuelles")
if use_manual or not locations:
    lat = st.sidebar.number_input("Lat", value=48.96, format="%.4f")
    lon = st.sidebar.number_input("Lon", value=2.55, format="%.4f")
    alt = st.sidebar.number_input("Alt (km)", value=0.08, format="%.3f")
else:
    loc = locations[selected_loc_name]
    lat, lon, alt = loc["lat"], loc["lon"], loc["alt"]
    st.sidebar.caption(f"lat={lat:.4f}  lon={lon:.4f}  alt={alt:.3f} km")

# ---------------------------------------------------------------------------
# Sidebar - Instrumentation
# ---------------------------------------------------------------------------
st.sidebar.header("🔭 Instrumentation")
instruments = load_json(INSTRUMENTS_FILE)

with st.sidebar.expander("Ajouter / modifier une configuration"):
    instr_name = st.text_input("Nom de la config", key="instr_name")
    focal = st.number_input("Focale (mm)", value=1000.0, min_value=100.0, step=50.0, key="focal")
    pixel = st.number_input("Taille pixel (µm)", value=5.0, min_value=1.0, step=0.1, key="pixel")
    if st.button("Enregistrer la config"):
        if instr_name:
            instruments[instr_name] = {"focal_mm": focal, "pixel_um": pixel}
            save_json(INSTRUMENTS_FILE, instruments)
            st.success(f"Config '{instr_name}' enregistrée")
            st.rerun()

instr_names = list(instruments.keys()) or ["(manuel)"]
selected_instr = st.sidebar.selectbox("Configuration enregistrée", instr_names)

use_manual_instr = st.sidebar.checkbox("Saisie manuelle instrumentation", value=False)
if use_manual_instr or not instruments or selected_instr == "(manuel)":
    focal_mm = st.sidebar.number_input("Focale (mm)", value=1000.0, min_value=100.0, step=50.0)
    pixel_um = st.sidebar.number_input("Taille pixel (µm)", value=5.0, min_value=1.0, step=0.1)
else:
    instr = instruments[selected_instr]
    focal_mm = instr["focal_mm"]
    pixel_um = instr["pixel_um"]
    st.sidebar.caption(f"Focale={focal_mm} mm, pixel={pixel_um} µm")

sampling = compute_sampling(focal_mm, pixel_um)
st.sidebar.metric("Échantillonnage", f"{sampling:.3f} \"/pixel")

# ---------------------------------------------------------------------------
# Sidebar - Bases de données hors-ligne
# ---------------------------------------------------------------------------
st.sidebar.header("💾 Fichiers pour ASTAP")
st.sidebar.caption("Téléchargement des bases orbitales destinées à ASTAP.")
downloads = load_json(DOWNLOADS_FILE)

if st.sidebar.button("Télécharger MPCORB.DAT (astéroïdes)"):
    ok, msg = download_file(MPC_ORBITS_URL, MPCORB_FILE, "mpcorb")
    if ok:
        st.success(f"MPCORB.DAT téléchargé ({msg})")
    else:
        st.error(msg)

if st.sidebar.button("Télécharger AllCometEls.txt (comètes)"):
    ok, msg = download_file(MPC_COMETS_URL, COMETS_FILE, "comets")
    if ok:
        st.success(f"Comètes téléchargées ({msg})")
    else:
        st.error(msg)

st.sidebar.caption(f"Astéroïdes : {downloads.get('mpcorb', 'jamais')}")
st.sidebar.caption(f"Comètes : {downloads.get('comets', 'jamais')}")

# ---------------------------------------------------------------------------
# Sidebar - Filters
# ---------------------------------------------------------------------------
# Application anticipée d'une configuration (avant les widgets)
if "pending_filter_cfg" in st.session_state:
    cfg = st.session_state.pop("pending_filter_cfg")
    st.session_state["use_now_cb"] = cfg.get("use_now", True)
    st.session_state["max_objects_input"] = cfg.get("max_objects", 30)
    st.session_state["disable_filters_cb"] = cfg.get("disable_filters", True)
    st.session_state["numbering_radio"] = cfg.get("numbering", "Tous")
    st.session_state["vmag_min_input"] = cfg.get("vmag_min", 13.0)
    st.session_state["vmag_max_input"] = cfg.get("vmag_max", 19.0)
    st.session_state["elev_min_input"] = cfg.get("elev_min", 35.0)
    st.session_state["azi_min_input"] = cfg.get("azi_min", 0.0)
    st.session_state["azi_max_input"] = cfg.get("azi_max", 360.0)
    st.session_state["speed_min_input"] = cfg.get("speed_min", 0.2)
    st.session_state["speed_max_input"] = cfg.get("speed_max", 4.0)
    st.session_state["precision_select"] = cfg.get("precision_label", "2 pixels - Excellente")
    st.session_state["pose_select"] = cfg.get("pose_max_s", 30)
    st.session_state["min_captures_input"] = cfg.get("min_captures", 30)
    st.session_state["ratio_select"] = cfg.get("ratio_pct", 20)

st.sidebar.header("⚙️ Filtres")

# Instant d'observation unique
st.sidebar.subheader("Instant d'observation")
use_now = st.sidebar.checkbox("Utiliser l'heure actuelle (UTC)", value=True, key="use_now_cb")
if use_now:
    elev_dt = datetime.utcnow().strftime("%Y-%m-%d %H:%M")
else:
    elev_date = st.sidebar.date_input("Date", value=date.today(), key="custom_date")
    elev_time = st.sidebar.time_input("Heure UTC", value=datetime.utcnow().time(), key="custom_time")
    elev_dt = f"{elev_date} {elev_time.strftime('%H:%M')}"
st.sidebar.caption(f"Instant : {elev_dt} UTC")

obs_date = datetime.strptime(elev_dt, "%Y-%m-%d %H:%M").date()

# Type d'astéroïdes / comètes
type_options = {
    "Ceinture principale": None,
    "NEA (tous)": "neo",
    "PHA uniquement": "pha",
    "Comètes": "comet",
    "NEOCP (Scout)": "neocp",
}
type_label = st.sidebar.selectbox("Type d'objets", list(type_options.keys()), index=1)
group = type_options[type_label]

# Tranche de numéros de désignation
use_desig_range = st.sidebar.checkbox("Filtrer par tranche de numéro", value=False)
desig_min = st.sidebar.number_input("Numéro min", value=1, min_value=1, max_value=999999, step=1)
desig_max = st.sidebar.number_input("Numéro max", value=50000, min_value=1, max_value=999999, step=1)

max_objects = st.sidebar.number_input("Nombre max d'objets", value=30, min_value=5, max_value=150, step=5, key="max_objects_input")
disable_filters = st.sidebar.checkbox("Désactiver tous les filtres (afficher tous les objets récupérés)", value=True, key="disable_filters_cb")

numbering = st.sidebar.radio("Numérotation", ["Tous", "Numérotés uniquement", "Non-numérotés uniquement"], key="numbering_radio")

vmag_min = st.sidebar.number_input("Vmag min", value=13.0, min_value=5.0, max_value=25.0, step=0.5, key="vmag_min_input")
vmag_max = st.sidebar.number_input("Vmag max", value=19.0, min_value=5.0, max_value=25.0, step=0.5, key="vmag_max_input")

elev_min = st.sidebar.number_input("Élévation minimale (°)", value=35.0, min_value=0.0, max_value=70.0, step=1.0, key="elev_min_input")

st.sidebar.subheader("Azimut (°)")
azi_min = st.sidebar.number_input("Azimut min", value=0.0, min_value=0.0, max_value=360.0, step=5.0, key="azi_min_input")
azi_max = st.sidebar.number_input("Azimut max", value=360.0, min_value=0.0, max_value=360.0, step=5.0, key="azi_max_input")

st.sidebar.subheader("Vitesse apparente (\"/min)")
speed_min = st.sidebar.number_input("Vitesse min", value=0.2, min_value=0.0, step=0.1, key="speed_min_input")
speed_max = st.sidebar.number_input("Vitesse max", value=4.0, min_value=0.0, step=0.1, key="speed_max_input")

st.sidebar.subheader("Précision astrométrique maxi")
precision_options = {
    "1 pixel - Ultime": 1,
    "2 pixels - Excellente": 2,
    "3 pixels - Bonne": 3,
    "4 pixels - Limite": 4,
}
precision_label = st.sidebar.selectbox("Précision", list(precision_options.keys()), index=1, key="precision_select")
precision_px = precision_options[precision_label]

st.sidebar.subheader("Temps de pose maxi")
pose_options = [60, 50, 40, 30, 20, 15, 10]
pose_max_s = st.sidebar.selectbox("Pose maxi (s)", pose_options, index=3, key="pose_select")

st.sidebar.subheader("Nombre de captures mini")
min_captures = st.sidebar.number_input("Nb captures min", value=30, min_value=30, max_value=250, step=1, key="min_captures_input")

ratio_options = [5, 10, 15, 20, 25, 30, 35, 40]
ratio_pct = st.sidebar.selectbox("Ratio entre temps d'intégration et temps d'observation (%)", ratio_options, index=3, key="ratio_select")

# Configurations de filtres
st.sidebar.markdown("---")
st.sidebar.subheader("Configurations de filtres")
st.sidebar.caption("Enregistre : heure actuelle, nb max objets, désactiver filtres, numérotation, Vmag, élévation, azimut, vitesse, précision, pose maxi, captures, ratio.")
filters_cfg = load_json(FILTERS_FILE)

with st.sidebar.expander("Enregistrer la configuration actuelle"):
    cfg_name = st.text_input("Nom de la configuration", key="filter_cfg_name")
    if st.button("Enregistrer cette config", key="save_filter_cfg") and cfg_name:
        filters_cfg[cfg_name] = {
            "use_now": use_now,
            "max_objects": max_objects,
            "disable_filters": disable_filters,
            "numbering": numbering,
            "vmag_min": vmag_min,
            "vmag_max": vmag_max,
            "elev_min": elev_min,
            "azi_min": azi_min,
            "azi_max": azi_max,
            "speed_min": speed_min,
            "speed_max": speed_max,
            "precision_label": precision_label,
            "pose_max_s": pose_max_s,
            "min_captures": min_captures,
            "ratio_pct": ratio_pct,
        }
        save_json(FILTERS_FILE, filters_cfg)
        st.success(f"Configuration '{cfg_name}' enregistrée")
        st.rerun()

cfg_names = ["(aucune)"] + list(filters_cfg.keys())
selected_cfg = st.sidebar.selectbox("Charger une configuration", cfg_names, key="selected_filter_cfg")
if selected_cfg != "(aucune)" and st.sidebar.button("Appliquer cette configuration", key="apply_filter_cfg"):
    st.session_state["pending_filter_cfg"] = filters_cfg[selected_cfg]
    st.rerun()

# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------
# Boutons de recherche et d'actualisation
col_btn1, col_btn2 = st.columns(2)
with col_btn1:
    launch = st.button("🔍 Lancer la recherche", type="primary")
with col_btn2:
    refresh = st.button("🔄 Actualiser les calculs")
st.caption("« Actualiser les calculs » recalcule pose, précision, traînée, captures et temps sans re-interroger les API. "
           "Fonctionne pour : précision, pose maxi, captures, ratio, échantillonnage. "
           "Un changement de lieu ou de date/heure nécessite « Lancer la recherche ».")

if launch:
    if sampling <= 0:
        st.error("Échantillonnage invalide. Vérifiez la focale et la taille de pixel.")
        st.stop()

    # Mode en ligne
    cobs_mags = {}
    if group == "comet":
        with st.spinner("Récupération des comètes depuis Heavens-Above..."):
            ha_comets = fetch_heavens_above_comets(lat, lon)
        st.info(f"{len(ha_comets)} comètes récupérées depuis Heavens-Above.")
        rows = [[c["name"], c["name"]] for c in ha_comets[:int(max_objects)]]
        ha_data = {c["name"]: c for c in ha_comets} if ha_comets else {}
        total = len(rows)
    elif group == "neocp":
        with st.spinner("Récupération des objets NEOCP via JPL Scout..."):
            scout_objs = fetch_scout_neocp()
        st.info(f"{len(scout_objs)} objets NEOCP récupérés depuis Scout.")
        if not scout_objs:
            st.warning("Aucun objet NEOCP actuellement dans Scout.")
            st.stop()
        rows = [[o["tdes"], o["name"]] for o in scout_objs[:int(max_objects)]]
        ha_data = {}
        total = len(rows)
    else:
        with st.spinner("Interrogation de l'API SB Observability..."):
            try:
                data = query_sbwobs(
                    lat, lon, alt,
                    obs_date.isoformat(),
                    vmag_min,
                    vmag_max,
                    elev_min,
                    group,
                    int(max_objects),
                )
            except Exception as e:
                st.error(f"Erreur SB Observability : {e}")
                st.stop()
        rows = data.get("data", [])
        total = data.get("total_objects", "?")

    st.info(f"{len(rows)} objets récupérés depuis la source (avant filtres finaux)")

    if not rows:
        st.info("Aucun objet trouvé avec ces critères.")
        st.stop()

    results = []
    progress = st.progress(0)
    status = st.empty()

    for i, row in enumerate(rows):
        desig = row[0]
        name = row[1] if len(row) > 1 else row[0]

        # Filtre par tranche de numéro (indépendant de disable_filters)
        if use_desig_range and group not in ("comet", "neocp"):
            try:
                num = int(desig) if desig.isdigit() else None
                if num is None or not (desig_min <= num <= desig_max):
                    continue
            except Exception:
                continue

        # Filtre numérotés / non-numérotés (astéroïdes uniquement)
        if not disable_filters and group not in ("comet", "neocp") and numbering != "Tous":
            is_numbered = desig.isdigit() or (len(desig) <= 6 and desig[0].isdigit())
            if numbering == "Numérotés uniquement" and not is_numbered:
                continue
            if numbering == "Non-numérotés uniquement" and is_numbered:
                continue

        if group in ("comet", "neocp"):
            vmag_api = None
            ra = dec = transit = maxobs = None
        else:
            vmag_api = row[8] if len(row) > 8 else None
            ra = row[6] if len(row) > 6 else None
            dec = row[7] if len(row) > 7 else None
            transit = row[3] if len(row) > 3 else None
            maxobs = row[5] if len(row) > 5 else None

        status.text(f"Horizons {i+1}/{len(rows)} : {desig} {name[:30]}")
        progress.progress((i + 1) / len(rows))

        h = query_horizons(desig, lat, lon, alt, elev_dt, is_comet=(group in ("comet", "neocp")))
        time.sleep(0.25)

        # Secours Scout ephemeris pour NEOCP
        if group == "neocp" and h is None:
            h = query_scout_ephemeris(desig, lat, lon, alt, elev_dt)
            time.sleep(0.2)

        ha = ha_data.get(desig, {}) if group == "comet" and 'ha_data' in dir() else {}

        # Normalisation si les données viennent de Scout
        if isinstance(h, dict):
            if "elev" not in h and "El" in h:
                h["elev"] = h.get("El")
            if "azi" not in h and "Az" in h:
                h["azi"] = h.get("Az")
            if "apmag" not in h:
                h["apmag"] = h.get("vmag") or h.get("V")
            if "sky_motion" not in h:
                h["sky_motion"] = h.get("rate")

        # Priorité à Horizons, secours Heavens-Above
        azi = h["azi"] if h and h.get("azi") is not None else ha.get("azi")
        elev = h["elev"] if h and h.get("elev") is not None else ha.get("alt")
        apmag = h["apmag"] if h and h.get("apmag") is not None else ha.get("mag")
        sky = h["sky_motion"] if h else None
        sky_pa = h.get("sky_mot_pa") if h else None
        ra_precise = h.get("ra") if h else None
        dec_precise = h.get("dec") if h else None

        # Pour NEOCP, on garde l'objet même sans données Horizons
        # et on utilise les données résumé de Scout
        if group == "neocp" and (h is None or not h.get("elev")):
            scout_info = next((o for o in scout_objs if o["tdes"] == desig), {})
            results.append({
                "Désignation": desig,
                "Nom": name,
                "Lien Scout": f"https://cneos.jpl.nasa.gov/scout/#/object/{desig}",
                "Lien MPC": f"https://www.minorplanetcenter.net/iau/NEO/toconfirm_tabular.html",
                "Vmag (API)": scout_info.get("vmag"),
                "Vmag (Horizons)": None,
                "Azimut (°)": None,
                "Élévation (°)": None,
                "Vitesse (\"/min)": scout_info.get("rate"),
                "Pose (s)": None,
                "Précision (px)": None,
                "Traînée cumulée (px)": None,
                "Nb mesures": min_captures,
                "Temps obs (min)": None,
                "RA": scout_info.get("ra"),
                "Dec": scout_info.get("dec"),
                "Transit": None,
                "Max. observable": None,
                "Elongation": scout_info.get("elong"),
                "NEO Score": scout_info.get("neoScore"),
            })
            continue

        if azi is None and elev is None and apmag is None and group != "neocp":
            continue

        # Conversion sûre en float
        def to_float(val):
            try:
                return float(val) if val is not None else None
            except (ValueError, TypeError):
                return None

        elev = to_float(elev)
        azi = to_float(azi)
        sky = to_float(sky)
        sky_pa = to_float(sky_pa)
        apmag = to_float(apmag)

        # Filters — ignorés si disable_filters
        if not disable_filters:
            if group != "neocp":
                if elev is None or elev < elev_min:
                    continue
                if group != "comet":
                    if sky is None or sky < speed_min or sky > speed_max:
                        continue
                    if azi is None or not (azi_min <= azi <= azi_max):
                        continue
                else:
                    if sky is not None and (sky < speed_min or sky > speed_max):
                        continue
                    if azi is not None and not (azi_min <= azi <= azi_max):
                        continue
            else:
                if elev is not None and elev < -10:
                    continue

        # Calculs avec influence de la précision astrométrique
        # La traînée d'une capture unique ne doit pas dépasser le seuil de précision (en pixels)
        if sky is not None and sky > 0 and sampling > 0:
            # Temps de pose maximal autorisé par la contrainte de précision
            max_pose_precision_min = (precision_px * sampling) / sky
            max_pose_precision_s = max_pose_precision_min * 60.0
            # Temps de pose utilisé = le plus petit entre le max filtre et le max précision
            exposure_s = min(float(pose_max_s), max_pose_precision_s)
            # Traînée réelle obtenue avec cette pose
            trail_px = (sky * (exposure_s / 60.0)) / sampling
        else:
            exposure_s = float(pose_max_s)
            trail_px = 0.0

        # Adapter le nombre de captures pour que la traînée cumulée ≥ 12 px
        if trail_px > 0:
            num_captures = max(min_captures, math.ceil(12.0 / trail_px))
        else:
            num_captures = min_captures
        obs_time_min = (num_captures * exposure_s) / 60.0
        temps_obs = None
        if group not in ("comet", "neocp"):
            temps_obs = round(obs_time_min * (1 + ratio_pct / 100.0), 1)

        # Magnitude
        apmag = h["apmag"] if h else None

        # Lien COBS + magnitude actuelle pour les comètes
        cobs_link = None
        cobs_mag = None
        if group == "comet":
            try:
                des_clean = desig.split("(")[0].strip()
                parts = des_clean.split()
                if len(parts) >= 2 and (parts[0].startswith(("C/", "P/", "A/")) or (parts[0][0].isdigit() and "P" in parts[0])):
                    des_clean = " ".join(parts[:2]) if parts[0].startswith(("C/", "P/", "A/")) else parts[0]
                r = requests.get("https://cobs.si/api/comet.api", params={"des": des_clean}, timeout=12)
                if r.status_code == 200:
                    obj = r.json().get("object", {})
                    cid = obj.get("id")
                    cobs_mag = obj.get("current_mag")
                    if cid:
                        cobs_link = f"https://cobs.si/comet/{cid}/"
            except Exception:
                pass
            if not cobs_link:
                cobs_link = "https://cobs.si/comet/"

        results.append({
            "Désignation": desig,
            "Nom": name,
            "Lien COBS": cobs_link,
            "Vmag (COBS)": cobs_mag,
            "Vmag (API)": round(apmag, 1) if apmag is not None else None,
            "Vmag (Horizons)": round(h["apmag"], 2) if h and h.get("apmag") is not None else None,
            "Azimut (°)": round(azi, 1) if azi is not None else None,
            "Élévation (°)": round(elev, 1) if elev is not None else None,
            "Vitesse (\"/min)": round(sky, 2) if sky is not None else None,
            "PA (°)": (round(sky_pa, 1) if sky_pa is not None else None) if group in (None, "neo", "pha") else None,
            "Pose (s)": round(exposure_s, 1),
            "Précision (px)": round(trail_px, 1),
            "Traînée cumulée (px)": round(trail_px * num_captures, 1),
            "Nb mesures": num_captures,
            "Temps d'intégration (min)": round(obs_time_min, 1),
            "Temps d'observation (min)": temps_obs,
            "RA": ra_precise if ra_precise else ra,
            "Dec": dec_precise if dec_precise else dec,
            "Transit": transit,
            "Max. observable": maxobs,
        })

    progress.empty()
    status.empty()

    filter_msg = " (filtres désactivés)" if disable_filters else " après filtres (vitesse, azimut, élévation, numérotation)"
    st.success(f"{len(rows)} objets récupérés → {len(results)}{filter_msg}")

    if not results:
        st.warning("Aucun objet ne passe les filtres de vitesse et d'azimut.")
    else:
        df = pd.DataFrame(results)
        st.session_state["last_df"] = df
        st.session_state["last_prefix"] = f"nea_pha_{obs_date}_{group or 'main'}"
        st.session_state["last_results"] = results
        st.session_state["last_group"] = group
        st.session_state["last_lat"] = lat
        st.session_state["last_lon"] = lon
        st.session_state["last_alt"] = alt
        st.session_state["last_elev_dt"] = elev_dt
        st.session_state["disable_filters_active"] = disable_filters
        st.session_state["filter_elev_min"] = elev_min
        st.session_state["filter_speed_min"] = speed_min
        st.session_state["filter_speed_max"] = speed_max
        st.session_state["filter_azi_min"] = azi_min
        st.session_state["filter_azi_max"] = azi_max
        # Paramètres qui permettent une simple actualisation
        st.session_state["refreshable"] = {
            "sampling": sampling,
            "precision_px": precision_px,
            "pose_max_s": pose_max_s,
            "min_captures": min_captures,
            "ratio_pct": ratio_pct,
            "lat": lat,
            "lon": lon,
            "elev_dt": elev_dt,
        }
        st.session_state["last_metadata"] = {
            "elev_dt": elev_dt,
            "location": selected_loc_name,
            "lat": round(lat, 4),
            "lon": round(lon, 4),
            "instrument": selected_instr,
            "sampling": f"{sampling:.3f}",
            "type_objets": type_label,
            "numbering": numbering,
            "vmag_min": vmag_min,
            "vmag_max": vmag_max,
            "elev_min": elev_min,
            "azi_min": azi_min,
            "azi_max": azi_max,
            "speed_min": speed_min,
            "speed_max": speed_max,
            "precision_px": precision_px,
            "pose_max_s": pose_max_s,
            "min_captures": min_captures,
            "desig_range": f"{desig_min}-{desig_max}" if use_desig_range else "Désactivé",
        }

        st.caption(
            f"Calculs à {elev_dt} UTC. Échantillonnage = {sampling:.3f} \"/pixel. "
            f"Pose limitée par le max ({pose_max_s}s) et par la précision ({precision_px} px). "
            f"Traînée résultante ≤ {precision_px} px. Captures = {min_captures}. "
            "Aucun objet filtré sur la traînée. Sources : Heavens-Above + Horizons (comètes) / JPL SB Observability + Horizons (astéroïdes)."
        )

def apply_obs_sort(df):
    """Trie les cibles :
    1. Azimut 70° à 290° (Ouest→Est : 290 d'abord)
    2. Puis 291° → 359° → 0° → 69°
    """
    if "Azimut (°)" not in df.columns:
        return df
    def sort_key(azi):
        if pd.isna(azi):
            return (2, 999)
        try:
            azi = float(azi)
        except Exception:
            return (2, 999)
        if 70 <= azi <= 290:
            # Groupe 1 : West (290) first → East (70)
            return (0, -azi)
        else:
            # Groupe 2 : 291 → 359 puis 0 → 69
            if azi >= 291:
                return (1, azi - 291)          # 291→0, 359→68
            else:
                return (1, azi + 69)           # 0→69, 69→138
    df = df.copy()
    df["_sort"] = df["Azimut (°)"].apply(sort_key)
    return df.sort_values(by="_sort").drop(columns=["_sort"])

def display_results_table():
    """Affiche le tableau mémorisé avec cases à cocher et exports."""
    if "last_df" not in st.session_state:
        return
    df = st.session_state["last_df"].copy()
    if "Exporter" not in df.columns:
        df.insert(0, "Exporter", False)

    # Colonne Conforme quand les filtres sont désactivés
    if st.session_state.get("disable_filters_active", False):
        def is_passing(row):
            def safe_float(v):
                try:
                    return float(v) if v is not None else None
                except (ValueError, TypeError):
                    return None
            elev = safe_float(row.get("Élévation (°)"))
            sky = safe_float(row.get('Vitesse ("/min)'))
            azi = safe_float(row.get("Azimut (°)"))
            elev_ok = elev is not None and elev >= st.session_state.get("filter_elev_min", 0)
            sky_ok = sky is None or (st.session_state.get("filter_speed_min", 0) <= sky <= st.session_state.get("filter_speed_max", 999))
            azi_ok = azi is None or (st.session_state.get("filter_azi_min", 0) <= azi <= st.session_state.get("filter_azi_max", 360))
            return "✓" if (elev_ok and sky_ok and azi_ok) else ""
        df.insert(1, "Conforme aux filtres", df.apply(is_passing, axis=1))

    df_display = apply_obs_sort(df.copy())

    # Masquage de colonnes selon le type
    if st.session_state.get("last_group") == "comet":
        hide_cols = [
            "Vmag (API)", "Vmag (Horizons)", "Vitesse (\"/min)",
            "Pose (s)", "Précision (px)", "Traînée cumulée (px)",
            "Nb mesures", "Temps obs (min)", "Temps d'intégration (min)", "Temps d'observation (min)",
            "RA", "Dec", "Transit", "Max. observable", "PA (°)"
        ]
        df_display = df_display.drop(columns=[c for c in hide_cols if c in df_display.columns], errors="ignore")
    elif st.session_state.get("last_group") == "neocp":
        # Colonnes limitées pour NEOCP
        keep_cols = [
            "Exporter", "Désignation", "Nom", "Lien Scout", "Lien MPC",
            "Vmag (API)", "RA", "Dec",
            "Elongation", "NEO Score"
        ]
        df_display = df_display[[c for c in keep_cols if c in df_display.columns]]
    elif st.session_state.get("last_group") in (None, "neo", "pha"):
        # Masquer les colonnes COBS pour les astéroïdes
        hide_cols = ["Lien COBS", "Vmag (COBS)"]
        df_display = df_display.drop(columns=[c for c in hide_cols if c in df_display.columns], errors="ignore")

    edited_df = st.data_editor(
        df_display,
        use_container_width=True,
        hide_index=True,
        column_config={
            "Exporter": st.column_config.CheckboxColumn("Exporter", default=False),
            "Conforme aux filtres": st.column_config.TextColumn("Conforme aux filtres", help="✓ = respecte les filtres"),
            "Lien Scout": st.column_config.LinkColumn("Scout") if "Lien Scout" in df.columns else None,
            "Lien MPC": st.column_config.LinkColumn("MPC NEOCP") if "Lien MPC" in df.columns else None,
            "Lien COBS": st.column_config.LinkColumn("COBS") if "Lien COBS" in df.columns else None,
            "PA (°)": st.column_config.NumberColumn(
                "PA (°)",
                help="Angle de position du déplacement apparent (Horizons Sky_mot_PA) : 0° = nord, 90° = est, sens anti-horaire.",
                format="%.1f",
            ),
        },
        disabled=[c for c in df_display.columns if c != "Exporter"],
        key="results_editor",
    )

    to_export = edited_df[edited_df["Exporter"] == True].copy()
    nb_coches = len(to_export)
    if nb_coches > 0:
        st.caption(f"{nb_coches} objet(s) coché(s) pour l'export")
        to_export = to_export.drop(columns=["Exporter"], errors="ignore")
    else:
        st.caption("Aucun objet coché → tous seront exportés")
        to_export = edited_df.drop(columns=["Exporter"], errors="ignore")

    # Tri séquence déjà appliqué via apply_obs_sort
    to_export = apply_obs_sort(to_export)

    # Temps total estimé
    total_obs = None
    if "Temps d'observation (min)" in to_export.columns:
        total_obs = to_export["Temps d'observation (min)"].sum(skipna=True)
        if total_obs and total_obs > 0:
            heures = int(total_obs // 60)
            minutes = int(round(total_obs % 60))
            st.info(f"Temps total estimé de la session d'observation : {round(total_obs, 1)} min ({heures}h {minutes:02d}min)")

    prefix = st.session_state.get("last_prefix", "export")
    metadata = st.session_state.get("last_metadata", {})
    if total_obs:
        metadata = metadata.copy()
        metadata["temps_total_estime_min"] = round(total_obs, 1)
    generate_exports(to_export, prefix, metadata)

# Actualisation des calculs sans re-requête API
if refresh and "last_results" in st.session_state:
    ref = st.session_state.get("refreshable", {})
    # Vérifier si des filtres non actualisables ont changé
    changed = []
    # Ne signaler le lieu que s'il a vraiment changé
    if abs(ref.get("lat", 0) - lat) > 0.01 or abs(ref.get("lon", 0) - lon) > 0.01:
        changed.append("lieu")
    # Ne pas bloquer sur la date/heure si "heure actuelle" est utilisée
    # (elle change naturellement à chaque run)
    if not use_now and ref.get("elev_dt") != elev_dt:
        changed.append("date/heure")
    if changed:
        st.error(f"Les paramètres suivants ont changé et nécessitent une nouvelle recherche : {', '.join(changed)}")
    else:
        # Recalculer les colonnes dérivées
        results = st.session_state["last_results"]
        for r in results:
            sky = r.get("Vitesse (\"/min)")
            if sky and sky > 0 and sampling > 0:
                max_pose_precision_s = (precision_px * sampling) / sky * 60.0
                exposure_s = min(float(pose_max_s), max_pose_precision_s)
                trail_px = (sky * (exposure_s / 60.0)) / sampling
                num_cap = max(min_captures, math.ceil(12.0 / trail_px)) if trail_px > 0 else min_captures
                obs_int = (num_cap * exposure_s) / 60.0
                temps_obs = round(obs_int * (1 + ratio_pct / 100.0), 1) if st.session_state.get("last_group") not in ("comet", "neocp") else None
                r["Pose (s)"] = round(exposure_s, 1)
                r["Précision (px)"] = round(trail_px, 1)
                r["Traînée cumulée (px)"] = round(trail_px * num_cap, 1)
                r["Nb mesures"] = num_cap
                r["Temps d'intégration (min)"] = round(obs_int, 1)
                r["Temps d'observation (min)"] = temps_obs
        st.session_state["last_df"] = pd.DataFrame(results)
        st.session_state["last_results"] = results
        st.success("Calculs actualisés.")
        st.rerun()

# Affichage persistant du tableau (survit aux interactions)
display_results_table()

# Graphique d'altitude (désactivé pour comètes et NEOCP)
if ("last_results" in st.session_state and st.session_state["last_results"]
    and st.session_state.get("last_group") not in ("comet", "neocp")):
    st.subheader("Graphique d'altitude")
    results_mem = st.session_state["last_results"]
    obj_names = [f"{r['Désignation']} - {r['Nom']}" for r in results_mem]
    selected = st.selectbox("Choisir un objet", obj_names, key="alt_select")
    col1, col2, col3 = st.columns(3)
    with col1:
        btn6 = st.button("Afficher l'altitude (+6h)", key="alt_button_6")
    with col2:
        btn12 = st.button("Afficher l'altitude (+12h)", key="alt_button_12")
    with col3:
        btn18 = st.button("Afficher l'altitude (+18h)", key="alt_button_18")

    if btn6 or btn12 or btn18:
        hours = 6 if btn6 else (12 if btn12 else 18)
        desig = selected.split(" - ")[0]
        is_comet = (st.session_state.get("last_group") == "comet")
        lat_m = st.session_state.get("last_lat")
        lon_m = st.session_state.get("last_lon")
        alt_m = st.session_state.get("last_alt")
        base_dt = st.session_state.get("last_elev_dt")
        if not base_dt:
            base_dt = datetime.utcnow().strftime("%Y-%m-%d %H:%M")
        if lat_m is not None:
            with st.spinner(f"Calcul de l'altitude (+{hours}h)..."):
                fig = plot_altitude(desig, lat_m, lon_m, alt_m, base_dt, hours=hours, full_name=selected, is_comet=is_comet)
                st.pyplot(fig)
                plt.close(fig)

st.sidebar.markdown("---")
st.sidebar.markdown("**Auteur : Arnaud Fiocret**")
st.sidebar.caption("Respecter la politique de fair-use des API JPL.")
