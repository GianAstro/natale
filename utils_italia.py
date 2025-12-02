import os
import re
import swisseph as swe
import xml.etree.ElementTree as ET
import cairosvg
from docx.shared import Pt, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH

# =============== Swiss Ephemeris ===============
try:
    swe.set_ephe_path('/Users/g.bresciani/Documents/TemaNa/swisseph-master/ephe')
except Exception:
    pass

# =============== Math helpers ===============
def _norm360(x: float) -> float:
    return float(x) % 360.0

def _ang_dist(a: float, b: float) -> float:
    d = abs((_norm360(a) - _norm360(b)) % 360.0)
    return d if d <= 180.0 else 360.0 - d

# =============== Zodiac helpers ===============
def get_zodiac_sign(degree: float):
    deg = _norm360(degree)
    segni = [
        ("Ariete", 0, 30), ("Toro", 30, 60), ("Gemelli", 60, 90),
        ("Cancro", 90, 120), ("Leone", 120, 150), ("Vergine", 150, 180),
        ("Bilancia", 180, 210), ("Scorpione", 210, 240), ("Sagittario", 240, 270),
        ("Capricorno", 270, 300), ("Acquario", 300, 330), ("Pesci", 330, 360)
    ]
    for nome, start, end in segni:
        if start <= deg < end:
            return nome, deg - start
    return "Segno sconosciuto", deg

def determine_sign(lon: float) -> str:
    segni = [
        "Ariete", "Toro", "Gemelli", "Cancro", "Leone", "Vergine",
        "Bilancia", "Scorpione", "Sagittario", "Capricorno", "Acquario", "Pesci"
    ]
    return segni[int(_norm360(lon) // 30) % 12]

# =============== Core astro ===============
def calculate_houses_and_planets(
    jd_ut: float,
    latitude: float,
    longitude: float,
    node_kind: str = "mean",   # "mean" o "true"
    lilith_kind: str = "mean"  # "mean" o "osc"
):
    jd_ut = float(jd_ut); lat = float(latitude); lon = float(longitude)
    cusps_raw, ascmc = swe.houses(jd_ut, lat, lon, b'P')

    if len(cusps_raw) >= 13:
        cusps_list = [_norm360(cusps_raw[i]) for i in range(1, 13)]
    elif len(cusps_raw) == 12:
        cusps_list = [_norm360(c) for c in cusps_raw]
    else:
        raise ValueError(f"Cuspidi inattese: len={len(cusps_raw)}")
    cusps = tuple(cusps_list)

    ascendant = _norm360(ascmc[0])
    midheaven = _norm360(ascmc[1])

    flags = swe.FLG_SWIEPH | swe.FLG_SPEED
    planets = {
        'Sole': swe.SUN, 'Luna': swe.MOON, 'Mercurio': swe.MERCURY,
        'Venere': swe.VENUS, 'Marte': swe.MARS, 'Giove': swe.JUPITER,
        'Saturno': swe.SATURN, 'Urano': swe.URANUS, 'Nettuno': swe.NEPTUNE,
        'Plutone': swe.PLUTO,
    }
    planets['Nodo Nord'] = (swe.TRUE_NODE if node_kind.lower() == "true" else swe.MEAN_NODE)
    planets['Lilith'] = (swe.OSCU_APOG if lilith_kind.lower() == "osc" else swe.MEAN_APOG)
    try:
        planets['Chirone'] = swe.CHIRON
    except Exception:
        pass

    planet_positions = {}
    planet_ecl_lat = {}
    for name, pid in planets.items():
        res = swe.calc_ut(jd_ut, pid, flags)[0]  # [lon, lat, dist, speed_lon, ...]
        planet_positions[name] = _norm360(res[0])
        planet_ecl_lat[name] = float(res[1])

    if 'Sole' in planet_positions and 'Luna' in planet_positions:
        sun = planet_positions['Sole']; moon = planet_positions['Luna']
        is_day = (_norm360(sun - ascendant) < 180.0)
        fortuna = ascendant + (moon - sun) if is_day else ascendant - (moon - sun)
        planet_positions['Fortuna'] = _norm360(fortuna)

    return cusps, float(ascendant), float(midheaven), planet_positions, planet_ecl_lat

def planet_house_by_swe(jd_ut, geolat, geolon, lon_ecl, lat_ecl=0.0, hsys=b'P'):
    # Case & ARMC
    cusps_raw, ascmc = swe.houses(jd_ut, float(geolat), float(geolon), hsys)
    armc = float(ascmc[2])

    # Obliquità (eps) per house_pos
    eps = float(swe.calc_ut(jd_ut, swe.ECL_NUT)[0][0])

    # Swiss Ephemeris ha due firme diverse per house_pos:
    # 1) house_pos(armc, geolat, eps, hsys, [lon, lat])
    # 2) house_pos(armc, geolat, eps, [lon, lat], hsys)
    xpin = [float(lon_ecl), float(lat_ecl)]
    try:
        # Prova firma (1): hsys come 4° argomento, xpin come 5°
        hpos_tuple = swe.house_pos(float(armc), float(geolat), float(eps), hsys, xpin)
    except TypeError:
        # Fallback firma (2): xpin come 4° argomento, hsys come 5°
        hpos_tuple = swe.house_pos(float(armc), float(geolat), float(eps), xpin, hsys)

    # Alcune versioni ritornano un float, altre (float, ...) -> normalizza
    hpos = float(hpos_tuple[0] if isinstance(hpos_tuple, (list, tuple)) else hpos_tuple)

    # Casa 1–12
    house = int((hpos - 1.0) % 12.0) + 1
    return house, hpos


def calculate_planets_houses_and_signs_by_swe(jd_ut, geolat, geolon):
    flags = swe.FLG_SWIEPH | swe.FLG_SPEED
    planets = {
        "Sole": swe.SUN, "Luna": swe.MOON, "Mercurio": swe.MERCURY, "Venere": swe.VENUS,
        "Marte": swe.MARS, "Giove": swe.JUPITER, "Saturno": swe.SATURN,
        "Urano": swe.URANUS, "Nettuno": swe.NEPTUNE, "Plutone": swe.PLUTO
    }
    out = {}
    for pname, pid in planets.items():
        res = swe.calc_ut(float(jd_ut), pid, flags)[0]
        lon_ecl = _norm360(res[0]); lat_ecl = float(res[1])
        house, hpos = planet_house_by_swe(jd_ut, geolat, geolon, lon_ecl, lat_ecl, b'P')
        out[pname] = {
            "Longitude": lon_ecl,
            "Latitude": lat_ecl,
            "House": house,
            "HousePos": hpos,
            "Sign": determine_sign(lon_ecl),
        }
    return out

# =============== Aspects & positions ===============
def calculate_aspects(planet_positions):
    if not isinstance(planet_positions, dict) or not planet_positions:
        raise ValueError("Planet positions must be a non-empty dictionary.")

    aspects_def = {"Congiunzione": 0, "Sestile": 60, "Quadratura": 90, "Trigono": 120, "Opposizione": 180}
    tol = 3.0
    aspects = {}
    keys = list(planet_positions.keys())
    for i in range(len(keys)):
        for j in range(i + 1, len(keys)):
            p1, p2 = keys[i], keys[j]
            a = _norm360(planet_positions[p1]); b = _norm360(planet_positions[p2])
            d = abs(a - b); d = d if d <= 180.0 else 360.0 - d
            for name, ang in aspects_def.items():
                if abs(d - ang) <= tol:
                    aspects[f"{p1} - {p2}"] = name
                    break
    return aspects

def update_positions(positions):
    if not isinstance(positions, dict) or not positions:
        raise ValueError("Positions must be a non-empty dictionary.")
    out = {}
    for planet, lon in positions.items():
        lon_f = _norm360(lon)
        sign, _ = get_zodiac_sign(lon_f)
        out[planet] = {"zodiac_sign": sign, "position": lon_f}
    return out

def get_houses(cusps):
    if not isinstance(cusps, (list, tuple)) or len(cusps) != 12:
        raise ValueError("cusps deve essere una lista/tupla di 12 valori.")
    cusps = tuple(float(c) for c in cusps)
    houses_str = []
    signs = []
    for i in range(12):
        sign = determine_sign(cusps[i])
        houses_str.append(f"{i+1}: {sign}")
        signs.append(sign)
    return "\n".join(houses_str), signs

# =============== DOCX helpers ===============
def format_text_in_word(doc, texts):
    """Scrive nel DOCX i testi con tag [heading], [bold], [italic].

    Supporta sia la chiamata originale (doc, texts) sia quella invertita (texts, doc):
    se il primo argomento non sembra un documento ma il secondo sì, li inverte.
    """
    # Rileva se i parametri sono stati passati invertiti (texts, doc)
    if hasattr(texts, "add_paragraph") and not hasattr(doc, "add_paragraph"):
        doc, texts = texts, doc

    # Normalizza texts a lista
    if texts is None:
        texts = []
    if isinstance(texts, str):
        texts = [texts]

    tag_patterns = [
        (r'\[heading\](.*?)\[/heading\]', 'heading'),
        (r'\[bold\](.*?)\[/bold\]', 'bold'),
        (r'\[italic\](.*?)\[/italic\]', 'italic'),
    ]
    combined_pattern = '|'.join([p[0] for p in tag_patterns])

    for text in texts:
        text = (text or "").replace('*', '').replace('**', '').replace("——", " ")
        paragraph = doc.add_paragraph()
        paragraph.paragraph_format.line_spacing = 1.5
        default_run = paragraph.add_run()
        default_run.font.size = Pt(13)
        default_run.italic = True

        pos = 0
        while pos < len(text):
            match = re.search(combined_pattern, text[pos:])
            if match:
                if match.start() > 0:
                    normal_text = text[pos:pos + match.start()]
                    run = paragraph.add_run(normal_text)
                    run.font.size = Pt(13)
                    run.italic = True
                block = match.group(0)
                for pattern, tag_type in tag_patterns:
                    tag_match = re.match(pattern, block)
                    if tag_match:
                        content = tag_match.group(1).strip()
                        run = paragraph.add_run(content)
                        run.font.size = Pt(13)
                        if tag_type == 'heading':
                            run.bold = True
                            run.italic = False
                        elif tag_type == 'bold':
                            run.bold = True
                        elif tag_type == 'italic':
                            run.italic = True
                        pos += match.start() + len(block)
                        break
            else:
                run = paragraph.add_run(text[pos:])
                run.font.size = Pt(13)
                run.italic = True
                break

def clean_and_convert_svg(filename, doc):
    """Pulisce un SVG Kerykeion e lo converte in PNG, opzionalmente inserendolo in un Document.

    - Se `doc` è un oggetto Document, aggiunge direttamente l'immagine.
    - Se `doc` NON è un Document (es. viene passato un path string), converte solo in PNG
      e NON tenta di inserirla, così il codice chiamante non va in errore.
    """
    try:
        with open(filename, "r", encoding="utf-8") as f:
            svg_content = f.read()
    except Exception:
        return

    # Risolvi solo le CSS vars, senza rimuovere nulla di strutturale
    variables = dict(re.findall(r'--([\w-]+):\s*([^;]+);', svg_content))

    def replace_vars(m):
        var_name = m.group(1)
        return variables.get(var_name, m.group(0))

    resolved_svg = re.sub(r'var\(--([\w-]+)\)', replace_vars, svg_content)

    tmp_svg = "tmp_chart.svg"
    try:
        with open(tmp_svg, "w", encoding="utf-8") as f:
            f.write(resolved_svg)
    except Exception:
        return

    png_path = "chart.png"
    try:
        cairosvg.svg2png(url=tmp_svg, write_to=png_path, background_color="white")
        # Inserisci nel documento SOLO se `doc` è un oggetto simile a Document
        if hasattr(doc, "add_picture"):
            doc.add_picture(png_path)
            img_par = doc.paragraphs[-1]
            img_par.alignment = WD_ALIGN_PARAGRAPH.CENTER
    except Exception:
        pass
    finally:
        for f in [tmp_svg, png_path]:
            try:
                os.remove(f)
            except Exception:
                pass
# =============== Misc ===============
months_in_italian = [
    "Gennaio", "Febbraio", "Marzo", "Aprile", "Maggio", "Giugno",
    "Luglio", "Agosto", "Settembre", "Ottobre", "Novembre", "Dicembre"
]

def get_month(month_number: int) -> str:
    try:
        n = int(month_number)
    except Exception:
        return "Invalid month number"
    if 1 <= n <= 12:
        return months_in_italian[n - 1]
    return "Invalid month number"