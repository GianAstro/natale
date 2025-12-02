import os
import asyncio
import aiohttp
import time
import swisseph as swe
import pandas as pd
from datetime import datetime
import pytz
from zoneinfo import ZoneInfo
from docx import Document
from docxcompose.composer import Composer
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.shared import Inches, Pt
from timezonefinder import TimezoneFinder

from openai import OpenAI
from kerykeion import AstrologicalSubject, KerykeionChartSVG

from utils_italia import (
    calculate_houses_and_planets,
    calculate_planets_houses_and_signs_by_swe,
    update_positions,
    calculate_aspects,
    get_houses,
    format_text_in_word,
    clean_and_convert_svg,
    get_month,
)

# ---- CONFIG ----
# Imposta il path delle effemeridi Swiss Ephemeris (aggiorna se serve)
try:
    swe.set_ephe_path('/Users/g.bresciani/Documents/TemaNa/swisseph-master/ephe')
except Exception:
    pass

# OpenAI dal env (niente chiave hard-coded)
client = OpenAI(api_key=os.getenv("OPENAI_API_KEY"))
if not client.api_key:
    raise RuntimeError("OPENAI_API_KEY non impostata. Esegui: export OPENAI_API_KEY='LA_TUA_CHIAVE'")

tf = TimezoneFinder()

def normalize_lang(lang_raw: str) -> str:
    """Normalizza il codice lingua verso 'it', 'es' o 'en'."""
    if not lang_raw:
        return "it"
    l = str(lang_raw).strip().lower()
    if l.startswith("es") or "span" in l:
        return "es"
    if l.startswith("en"):
        return "en"
    return "it"


async def generate_point_async(name, astro_data, houses, aspects_str, point, lang="it", max_retries=3):
    lang = normalize_lang(lang)

    if lang == "es":
        system_message = (
            "Eres un astrólogo experto y muy detallista. "
            "Ofreces interpretaciones precisas, empáticas y emocionales de la carta natal "
            "exclusivamente en idioma español."
        )
        prompt = f"""{name}, tu viaje comienza desde tu yo consciente, y los primeros puntos de tu carta natal
revelarán con profundidad quién eres.

Aquí tienes las posiciones de tus planetas:
{astro_data}

Especifica la casa del punto según los siguientes datos (NO modifiques el BLOQUE CASAS, es vinculante):
{houses}

La interpretación de los aspectos planetarios debe ser real, usando únicamente los siguientes aspectos:
{aspects_str}

En esta sección, debes tratar el siguiente punto de tu carta natal:
{point}

La respuesta debe especificar el nombre del "aspecto astrológico". No inventes nada, describe solo lo que realmente
se deduce de la carta.

Escribe con extrema empatía, hablando directamente a {name}, con lenguaje humano, emocional y detallado.
El texto debe tener aproximadamente entre 2000 y 2100 caracteres.

La respuesta debe estar dividida en 4 párrafos:
1) interpretación de las características básicas,
2) interpretación de los aspectos planetarios,
3) interpretación de la casa,
4) resumen e integración general de los 3 puntos anteriores.

Usa estos marcadores:
- [bold] y [/bold] para negrita
- [italic] y [/italic] para cursiva
- [heading] y [/heading] para títulos.
"""
    elif lang == "en":
        system_message = (
            "You are an expert, highly detailed astrologer. "
            "Provide precise, empathetic and emotional natal chart interpretations "
            "exclusively in English."
        )
        prompt = f"""{name}, your journey begins from your conscious self, and the main points of your natal chart
will deeply reveal who you are.

Here are the positions of your planets:
{astro_data}

Specify the house of each point according to the following data (DO NOT modify the HOUSES BLOCK, it is binding):
{houses}

The interpretation of the planetary aspects must be real, using only the following aspects:
{aspects_str}

In this section, you must address the following point of your natal chart:
{point}

The answer must explicitly mention the name of each 'astrological aspect'. Do not make things up, describe only
what truly follows from the chart.

Write with deep empathy, speaking directly to {name}, in human, emotional and detailed language.
The total length should be approximately 2000–2100 characters.

The response must be divided into 4 paragraphs:
1) basic traits,
2) planetary aspects,
3) house interpretation,
4) summary and integrated overview of the previous 3 points.

Use these markers:
- [bold] and [/bold] for bold text
- [italic] and [/italic] for italics
- [heading] and [/heading] for headings.
"""
    else:
        system_message = (
            "Sei un astrologo esperto e dettagliato. "
            "Fornisci interpretazioni precise, empatiche ed emotive del tema natale "
            "esclusivamente in lingua italiana."
        )
        prompt = f"""{name}, il tuo viaggio inizia dal tuo sé conscio, e i punti principali della carta natale
riveleranno profondamente chi sei.

Ecco le posizioni dei tuoi pianeti:
{astro_data}

Specifica la casa del punto secondo i seguenti dati (NON modificare il BLOCCO CASE, è vincolante):
{houses}

L'interpretazione degli aspetti planetari deve essere reale considerando i seguenti aspetti tra i pianeti:
{aspects_str}

In questa sezione, affronterò il seguente punto della tua carta natale:
{point}

La risposta deve specificare il nome dell' "aspetto astrologico". Non fare supposizioni, dì solo le cose reali.

Scrivi con estrema empatia, parlando direttamente a {name}, usando un linguaggio umano, emotivo e dettagliato.
Assicurati che il conteggio totale dei caratteri della tua risposta sia di circa 2000-2100 caratteri.

La risposta dovrebbe essere composta da 4 paragrafi:
1) interpretazione delle caratteristiche di base,
2) interpretazione degli aspetti planetari,
3) interpretazione della casa,
4) riepilogo e interpretazione generale dei precedenti 3 punti.

Usa i seguenti marcatori:
- [bold] all'inizio e [/bold] alla fine per il testo in grassetto
- [italic] all'inizio e [/italic] alla fine per il testo in corsivo
- [heading] all'inizio e [/heading] alla fine per i titoli.
"""

    headers = {"Authorization": f"Bearer {client.api_key}", "Content-Type": "application/json"}
    payload = {
        "model": "chatgpt-4o-latest",
        "messages": [
            {"role": "system", "content": system_message},
            {"role": "user", "content": prompt}
        ],
        "temperature": 0.9
    }

    backoff = 1.0
    for attempt in range(1, max_retries+1):
        async with aiohttp.ClientSession() as session:
            async with session.post("https://api.openai.com/v1/chat/completions", headers=headers, json=payload) as resp:
                try:
                    data = await resp.json()
                except Exception:
                    text = await resp.text()
                    data = {"error": {"message": f"invalid json; raw: {text[:400]}"}}
                if resp.status == 200 and isinstance(data, dict) and "choices" in data:
                    return data["choices"][0]["message"]["content"]
                else:
                    err = data.get("error", {}).get("message", str(data)[:400])
                    print(f"[OpenAI error {attempt}/{max_retries}] {resp.status}: {err}")
        await asyncio.sleep(backoff)
        backoff *= 2
    raise RuntimeError("OpenAI non ha restituito una risposta valida dopo i tentativi.")


def generate_point16(name, astro_data, houses, aspects_str, lang="it"):
    lang = normalize_lang(lang)

    if lang == "es":
        system_message = "Eres un astrólogo experto y muy detallista. Escribe solo en español."
        prompt = f"""{name}, ahora voy a analizar los aspectos de tu carta natal.

Posiciones planetarias:
{astro_data}

Casas astrológicas:
{houses}

Aspectos:
{aspects_str}

Usa los marcadores [heading], [bold], [italic] en el texto.
"""
    elif lang == "en":
        system_message = "You are an expert, detailed astrologer. Write only in English."
        prompt = f"""{name}, now I will analyse the aspects in your natal chart.

Planetary positions:
{astro_data}

Astrological houses:
{houses}

Aspects:
{aspects_str}

Use the markers [heading], [bold], [italic] in the text.
"""
    else:
        system_message = "Sei un astrologo esperto e dettagliato. Scrivi solo in italiano."
        prompt = f"""{name}, ora analizzerò gli aspetti nel tuo tema natale.

Posizioni planetarie:
{astro_data}

Case astrologiche:
{houses}

Aspetti:
{aspects_str}

Usa i seguenti marcatori: [heading], [bold], [italic].
"""
    try:
        resp = client.chat.completions.create(
            model="chatgpt-4o-latest",
            messages=[
                {"role": "system", "content": system_message},
                {"role": "user", "content": prompt}
            ],
            temperature=0.9
        )
        return resp.choices[0].message.content
    except Exception as e:
        return f"[ERRORE OpenAI] {e}"


def generate_point17(name, astro_data, houses, aspects_str, lang="it"):
    lang = normalize_lang(lang)

    if lang == "es":
        system_message = "Eres un astrólogo experto y muy empático. Escribe solo en español."
        prompt = f"""{name}, esta sección debe ser un espacio de alivio emocional y motivación,
basado en:
Posiciones: {astro_data}
Casas: {houses}
Aspectos: {aspects_str}

Usa los marcadores [heading], [bold], [italic].
"""
    elif lang == "en":
        system_message = "You are an expert and very empathetic astrologer. Write only in English."
        prompt = f"""{name}, this section should be an emotionally soothing and encouraging space,
based on:
Positions: {astroData}
Houses: {houses}
Aspects: {aspects_str}

Use the markers [heading], [bold], [italic].
"""
    else:
        system_message = "Sei un astrologo esperto e molto empatico. Scrivi solo in italiano."
        prompt = f"""{name}, sezione di sollievo emotivo e incoraggiante, basata su:
Posizioni: {astro_data}
Case: {houses}
Aspetti: {aspects_str}
Usa i marcatori [heading], [bold], [italic].
"""
    try:
        resp = client.chat.completions.create(
            model="chatgpt-4o-latest",
            messages=[
                {"role": "system", "content": system_message},
                {"role": "user", "content": prompt}
            ],
            temperature=0.9
        )
        return resp.choices[0].message.content
    except Exception as e:
        return f"[ERRORE OpenAI] {e}"


async def main():
    # CSV separato da ';' — ora può avere le colonne opzionali tz e lang
    df = pd.read_csv('input_italia.csv', delimiter=';')

    for _, row in df.iterrows():
        name = str(row['name']).strip()
        birth_date = str(row['birth_date']).strip()
        birth_time = str(row['birth_time']).strip()
        latitude = float(row['latitude'])
        longitude = float(row['longitude'])
        city = str(row.get('city', '')).strip()
        raw_tz = row.get('tz', '')
        tz_str = str(raw_tz).strip()

        # Gestisce casi tipo NaN, None, stringhe vuote
        if tz_str.lower() in ("", "nan", "none"):
            tz_str = ""

        lang_code = normalize_lang(str(row.get('lang', 'it')))

        # Se il timezone non è specificato, prova a ricavarlo automaticamente da lat/lon
        if not tz_str:
            tz_str = tf.timezone_at(lng=longitude, lat=latitude)

        if not tz_str:
            raise RuntimeError(
            f"Impossibile determinare il timezone per {name} (lat={latitude}, lon={longitude}). "
            "Aggiungi una colonna tz nel CSV, es. Europe/Madrid."
            )


        year, month, day = map(int, birth_date.split('-'))
        hour, minute = map(int, birth_time.split(':'))

        # Datetime locale -> UTC -> JD_UT
        naive_local = datetime(year, month, day, hour, minute)
        tz = pytz.timezone(tz_str)
        local_dt = tz.localize(naive_local, is_dst=None)
        utc_dt = local_dt.astimezone(pytz.UTC)
        hour_fraction = utc_dt.hour + utc_dt.minute/60.0 + utc_dt.second/3600.0
        jd_ut = swe.julday(utc_dt.year, utc_dt.month, utc_dt.day, hour_fraction, swe.GREG_CAL)

        # ---- Calcoli corretti (Italia.py) ----
        cusps, ascendant, midheaven, planet_positions, planets_long, planets_lat = calculate_houses_and_planets(jd_ut, latitude, longitude)

        # Mappa pianeti con segno e casa via Swiss Ephemeris (house_pos)
        planets_map = calculate_planets_houses_and_signs_by_swe(jd_ut, latitude, longitude)
        # Mappa 'bloccata' delle case per ogni pianeta da passare nel prompt (vincolante)
        locked_houses = "; ".join([f"{pname}={pinfo['House']}" for pname, pinfo in planets_map.items()])

        # Dati per i prompt
        positions_deg = {k: v['Longitude'] for k, v in planets_map.items()}
        new_positions = update_positions(positions_deg)
        astro_data = "\n".join([
            f"{planet}: {data['position']:.2f}°, zodiac sign: {data['zodiac_sign']}"
            for planet, data in new_positions.items()
        ])

        houses_str, h_signs = get_houses(cusps)
        houses_for_prompt = houses_str + "\nBLOCCO CASE (vincolante): " + locked_houses

        aspects = calculate_aspects(positions_deg)
        aspects_str = "\n".join([f"{pair}: {aspect}" for pair, aspect in aspects.items()])

        # ---- Generazione 17 sezioni ----
        tasks = [
            generate_point_async(name, astro_data, houses_for_prompt, aspects_str, "1. Il tuo sé conscio (Sole)", lang_code),
            generate_point_async(name, astro_data, houses_for_prompt, aspects_str, "2. Il tuo subconscio interno (Luna)", lang_code),
            generate_point_async(name, astro_data, houses_for_prompt, aspects_str, "3. Il tuo filtro di personalità (Ascendente)", lang_code),
            generate_point_async(name, astro_data, houses_for_prompt, aspects_str, "4. Il tuo stile di comunicazione (Mercurio)", lang_code),
            generate_point_async(name, astro_data, houses_for_prompt, aspects_str, "5. Amore, valori e attrazione (Venere)", lang_code),
            generate_point_async(name, astro_data, houses_for_prompt, aspects_str, "6. Energia e azione (Marte)", lang_code),
            generate_point_async(name, astro_data, houses_for_prompt, aspects_str, "7. Fortuna ed espansione (Giove)", lang_code),
            generate_point_async(name, astro_data, houses_for_prompt, aspects_str, "8. Responsabilità e limiti (Saturno)", lang_code),
            generate_point_async(name, astro_data, houses_for_prompt, aspects_str, "9. Unicità e ribellione (Urano)", lang_code),
            generate_point_async(name, astro_data, houses_for_prompt, aspects_str, "10. Intuizione e immaginazione (Nettuno)", lang_code),
            generate_point_async(name, astro_data, houses_for_prompt, aspects_str, "11. Trasformazione profonda (Plutone)", lang_code),
            generate_point_async(name, astro_data, houses_for_prompt, aspects_str, "12. Carriera e reputazione (MC)", lang_code),
            generate_point_async(name, astro_data, houses_for_prompt, aspects_str, "13. Ferite e guarigione (Chirone)", lang_code),
            generate_point_async(name, astro_data, houses_for_prompt, aspects_str, "14. Ombra e paure primarie (Lilith)", lang_code),
            generate_point_async(name, astro_data, houses_for_prompt, aspects_str, "15. Percorso di vita (Nodo Nord)", lang_code),
        ]
        points = await asyncio.gather(*tasks)
        point16 = generate_point16(name, astro_data, houses_for_prompt, aspects_str, lang_code)
        point17 = generate_point17(name, astro_data, houses_for_prompt, aspects_str, lang_code)
        points.extend([point16, point17])

        # ---- Documenti ----
        doc_houses = Document()

        # Intro in base alla lingua, con fallback a intro.docx o documento vuoto
        intro_map = {
            "it": "intro_it.docx",
            "es": "intro_es.docx",
            "en": "intro_en.docx",
        }
        intro_filename = intro_map.get(lang_code, "intro_it.docx")

        try:
            if os.path.exists(intro_filename):
                doc_embed = Document(intro_filename)
            elif os.path.exists("intro.docx"):
                doc_embed = Document("intro.docx")
            else:
                doc_embed = Document()
        except Exception:
            doc_embed = Document()

        doc_points = Document()
        starter_doc = Document()

        # Frontespizio
        output_filename = f'/Users/g.bresciani/Documents/TemaNa/Temi/Tema Natale {name} {int(time.time())}'

        # Testi localizzati
        if lang_code == "es":
            title_main = "TU CARTA NATAL"
            title_sub = "TU CARTA ASTRAL"
            label_chart_for = "Datos de la carta para "
            label_tropical = "Zodiaco tropical"
            months_lang = {
                1: "enero", 2: "febrero", 3: "marzo", 4: "abril",
                5: "mayo", 6: "junio", 7: "julio", 8: "agosto",
                9: "septiembre", 10: "octubre", 11: "noviembre", 12: "diciembre"
            }
            month_label = months_lang.get(month, get_month(month))
        elif lang_code == "en":
            title_main = "YOUR NATAL CHART"
            title_sub = "YOUR BIRTH CHART"
            label_chart_for = "Chart data for "
            label_tropical = "Tropical zodiac"
            months_lang = {
                1: "January", 2: "February", 3: "March", 4: "April",
                5: "May", 6: "June", 7: "July", 8: "August",
                9: "September", 10: "October", 11: "November", 12: "December"
            }
            month_label = months_lang.get(month, get_month(month))
        else:
            title_main = "IL TUO TEMA NATALE"
            title_sub = "LA TUA CARTA ASTRALE"
            label_chart_for = "Dati del grafico per "
            label_tropical = "Zodiaco tropicale"
            month_label = get_month(month)

        paragraph = starter_doc.add_paragraph()
        paragraph.paragraph_format.line_spacing = 1.5
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = paragraph.add_run(name.upper())
        run.font.size = Pt(40)

        paragraph = starter_doc.add_paragraph()
        paragraph.paragraph_format.line_spacing = 1.5
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = paragraph.add_run(title_main)
        run.font.size = Pt(40)

        try:
            starter_doc.add_picture("chart_img.jpeg", width=Inches(6))
            img = starter_doc.paragraphs[1]
            img.alignment = WD_ALIGN_PARAGRAPH.CENTER
        except Exception:
            pass

        paragraph = starter_doc.add_paragraph()
        paragraph.paragraph_format.line_spacing = 1.5
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = paragraph.add_run(f"{day} {month_label} {year}")
        run.font.size = Pt(30)
        run.add_break(WD_BREAK.PAGE)

        paragraph = starter_doc.add_paragraph()
        paragraph.paragraph_format.line_spacing = 1.5
        run = paragraph.add_run(label_chart_for)
        run.italic = True
        run = paragraph.add_run(name)
        run.italic = True
        run.bold = True
        run.add_break(WD_BREAK.LINE)
        run = paragraph.add_run(f"{hour:02d}:{minute:02d}")
        run.italic = True
        run.bold = False
        run.add_break(WD_BREAK.LINE)
        run = paragraph.add_run(f"{day} {month_label} {year}")
        run.italic = True
        run.add_break(WD_BREAK.LINE)
        run = paragraph.add_run(city if city else "Località non specificata")
        run.italic = True
        run.add_break(WD_BREAK.LINE)
        run = paragraph.add_run(label_tropical)
        run.italic = True

        paragraph = starter_doc.add_paragraph()
        paragraph.paragraph_format.line_spacing = 1.5
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = paragraph.add_run(title_sub)
        run.italic = True
        run.font.size = Pt(25)

        # Ruota Kerykeion in base ai dati reali
        try:
            birth_chart = AstrologicalSubject(
                name, year, month, day, hour, minute,
                lng=longitude, lat=latitude, tz_str=tz_str, city=city or "Unknown"
            )
            birth_chart_svg = KerykeionChartSVG(birth_chart, new_output_directory=".")
            birth_chart_svg.makeSVG()
            clean_and_convert_svg(f"{name} - Natal Chart.svg", output_filename + ".docx")
        except Exception as e:
            print(f"Errore generazione Kerykeion per {name}: {e}")
            starter_doc.save(output_filename + ".docx")

        # Format testo per punti
        format_text_in_word(points, doc_points)

        # Merge finale
        starter_doc.save(output_filename + ".docx")
        final_doc = Document(output_filename + ".docx")
        composer = Composer(final_doc)
        composer.append(doc_houses)
        composer.append(doc_embed)
        composer.append(doc_points)
        composer.save(f"{output_filename}.docx")
        # Swap last image to pure SVG
        try:
            svg_path = f"{name} - Natal Chart.svg"
            out_svg_docx = swap_last_image_to_svg(f"{output_filename}.docx", svg_path)
            print(f"Sostituito grafico con SVG puro in: {out_svg_docx}")
        except Exception as e:
            print(f"[AVVISO] Non sono riuscito a inserire l'SVG puro: {e}")
        print(f"Salvato DOCX: {output_filename}.docx")


if __name__ == "__main__":
    asyncio.run(main())

# ===== Inline helper: swap last embedded image to pure SVG inside the DOCX =====
import os
from zipfile import ZipFile, ZIP_DEFLATED
from xml.etree import ElementTree as ET

def swap_last_image_to_svg(docx_path: str, svg_path: str, out_path: str | None = None) -> str:
    """
    Replaces the *last* embedded image in a DOCX with the provided SVG.
    - Adds /word/media/<newname>.svg
    - Updates word/_rels/document.xml.rels to target the SVG
    - Adds [Content_Types].xml Override for image/svg+xml
    Returns the new docx path.
    """
    if out_path is None:
        base, ext = os.path.splitext(docx_path)
        out_path = base + "_svg.docx"

    with ZipFile(docx_path, "r") as zin, ZipFile(out_path, "w", compression=ZIP_DEFLATED) as zout:
        content_types_xml = zin.read("[Content_Types].xml")
        rels_xml = zin.read("word/_rels/document.xml.rels")

        rels_root = ET.fromstring(rels_xml)
        # Find all image relationships
        image_rels = [rel for rel in rels_root.findall(".//{http://schemas.openxmlformats.org/package/2006/relationships}Relationship")
                      if rel.get("Type", "").endswith("/image")]
        if not image_rels:
            raise RuntimeError("Nessuna immagine trovata in document.xml.rels — impossibile sostituire con SVG.")
        last_rel = image_rels[-1]
        old_target = last_rel.get("Target")  # e.g., 'media/image3.png'
        basename = os.path.basename(old_target)
        base_no_ext = os.path.splitext(basename)[0]
        new_target = f"media/{base_no_ext}.svg"

        # Update rel target
        last_rel.set("Target", new_target)
        new_rels_xml = ET.tostring(rels_root, encoding="utf-8", xml_declaration=True)

        # Update content types
        ct_root = ET.fromstring(content_types_xml)
        # Add Override for the svg part if missing
        override_tag = "{http://schemas.openxmlformats.org/package/2006/content-types}Override"
        existing = [el for el in ct_root.findall(override_tag) if el.get("PartName") == f"/word/{new_target}"]
        if not existing:
            override = ET.Element(override_tag)
            override.set("PartName", f"/word/{new_target}")
            override.set("ContentType", "image/svg+xml")
            ct_root.append(override)
        new_ct_xml = ET.tostring(ct_root, encoding="utf-8", xml_declaration=True)

        # Write all existing parts, replacing edited ones
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "word/_rels/document.xml.rels":
                data = new_rels_xml
            elif item.filename == "[Content_Types].xml":
                data = new_ct_xml
            zout.writestr(item, data)

        # Add the svg file into /word/media/
        with open(svg_path, "rb") as f:
            svg_bytes = f.read()
        zout.writestr(f"word/{new_target}", svg_bytes)

    return out_path
# ===== End helper =====

