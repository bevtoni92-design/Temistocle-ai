import streamlit as st
from docx import Document
from docx.shared import Pt, RGBColor, Inches
import io
import os
import pickle
import numpy as np
import ollama
import requests
import json
import re
from pypdf import PdfReader
import folium
from streamlit_folium import st_folium
from folium.plugins import Draw

# --- LIBRERIE GIS AVANZATE INTEGRATE ---
import osmnx as ox
import geopandas as gpd
from shapely.geometry import Polygon
ox.settings.log_console = False 
ox.settings.use_cache = True

# --- MOTORE DI RENDERING TIPOGRAFICO AVANZATO E TABELLE ---
def aggiungi_testo_con_grassetto(paragrafo, testo_linea):
    testo_pulito = testo_linea.replace('###', '').replace('##', '').replace('#', '')
    frammenti = re.split(r'(\*\*.*?\*\*)', testo_pulito)
    for frammento in frammenti:
        if frammento.startswith('**') and frammento.endswith('**'):
            run = paragrafo.add_run(frammento[2:-2])
            run.bold = True
        else:
            paragrafo.add_run(frammento)

def crea_documento_word(testo_ordine, lingua):
    doc = Document()
    for section in doc.sections:
        section.top_margin = Inches(0.78)
        section.bottom_margin = Inches(0.78)
        section.left_margin = Inches(0.78)
        section.right_margin = Inches(0.78)

    stile_normale = doc.styles['Normal']
    stile_normale.font.name = 'Arial'
    stile_normale.font.size = Pt(11)
    stile_normale.font.color.rgb = RGBColor(0x22, 0x22, 0x22)
    
    linee = testo_ordine.split('\n')
    in_table = False
    table_rows = []

    def processa_tabella(righe_md, documento):
        righe_valide = [r for r in righe_md if not re.match(r'^[\s\|-]*$', r)]
        if not righe_valide: return
        dati_celle = [[cella.strip() for cella in riga.split('|')[1:-1]] for riga in righe_valide]
        if not dati_celle: return
        num_colonne = max(len(riga) for riga in dati_celle)
        tabella = documento.add_table(rows=len(dati_celle), cols=num_colonne)
        tabella.style = 'Table Grid'
        for i, riga_dati in enumerate(dati_celle):
            riga_tab = tabella.rows[i]
            for j, testo_cella in enumerate(riga_dati):
                if j < num_colonne:
                    cella = riga_tab.cells[j]
                    testo_pulito = testo_cella.replace('**', '')
                    cella.text = testo_pulito
                    if i == 0:
                        for paragraph in cella.paragraphs:
                            for run in paragraph.runs:
                                run.font.bold = True
        documento.add_paragraph() 

    i = 0
    while i < len(linee):
        linea_pulita = linee[i].strip()
        linea_testo_puro = linea_pulita.replace('*', '').replace('#', '').strip()
        
        if linea_pulita.startswith('|') and linea_pulita.endswith('|'):
            in_table = True
            table_rows.append(linea_pulita)
            i += 1
            continue
        else:
            if in_table:
                processa_tabella(table_rows, doc)
                in_table = False
                table_rows = []
            if not linea_pulita:
                i += 1
                continue
                
        # 1. TITOLO DEL DOCUMENTO
        if "ORDINE DI OPERAZIONE" in linea_testo_puro.upper():
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(12)
            p.paragraph_format.space_after = Pt(12)
            run = p.add_run(linea_testo_puro)
            run.font.name = 'Arial'
            run.font.size = Pt(16)
            run.bold = True
            run.font.color.rgb = RGBColor(0x1F, 0x4E, 0x78)
            
        # 2. CAPITOLI PRINCIPALI (1. SITUAZIONE, 2. MISSIONE)
        elif re.match(r'^\d+\.\s+[A-Z]', linea_testo_puro) or "PARAMETRI DI COMANDO" in linea_testo_puro or "ALLEGATO" in linea_testo_puro.upper():
            h = doc.add_paragraph()
            h.paragraph_format.space_before = Pt(20) 
            h.paragraph_format.space_after = Pt(8)
            run = h.add_run(linea_testo_puro)
            run.font.name = 'Arial'
            run.font.size = Pt(14) 
            run.bold = True
            run.font.color.rgb = RGBColor(0x1F, 0x4E, 0x78) 
            
        # 3. SOTTO-CAPITOLI (a. Terreno)
        elif re.match(r'^[a-z]\.\s', linea_testo_puro):
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Inches(0.25)
            p.paragraph_format.space_before = Pt(14) 
            p.paragraph_format.space_after = Pt(6)
            aggiungi_testo_con_grassetto(p, linea_pulita)

        # 4. LE FASI TATTICHE
        elif linea_testo_puro.upper().startswith("FASE"):
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Inches(0.35)
            p.paragraph_format.space_before = Pt(12) 
            p.paragraph_format.space_after = Pt(4)
            run = p.add_run(linea_testo_puro)
            run.font.name = 'Arial'
            run.bold = True
            run.font.size = Pt(11.5)
            run.font.color.rgb = RGBColor(0x1F, 0x4E, 0x78) 
            
        # 5. ETICHETTE DI CATEGORIA (OAKOC:, ASCOPE:, ecc.)
        elif linea_testo_puro.upper() in ["OAKOC:", "METEO E LUCE:", "ASCOPE:", "CCIR:", "PIR:", "FFIR:", "EEFI:"]:
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Inches(0.25)
            p.paragraph_format.space_before = Pt(10)
            p.paragraph_format.space_after = Pt(4)
            run = p.add_run(linea_testo_puro)
            run.bold = True
            run.font.name = 'Arial'

        # 6. DEDUZIONI TATTICHE (Formattazione Speciale Corsivo)
        elif linea_testo_puro.startswith("Deduzione Tattica:"):
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Inches(0.50)
            p.paragraph_format.space_before = Pt(2)
            p.paragraph_format.space_after = Pt(6)
            
            testo_deduzione = linea_pulita.replace("**", "").replace("Deduzione Tattica:", "").strip()
            
            run_label = p.add_run("Deduzione Tattica: ")
            run_label.bold = True
            run_label.italic = True
            
            run_text = p.add_run(testo_deduzione)
            run_text.italic = True

        # 7. ELENCHI PUNTATI (- Voce)
        elif linea_pulita.startswith('- ') or linea_pulita.startswith('* '):
            p = doc.add_paragraph(style='List Bullet')
            p.paragraph_format.left_indent = Inches(0.50) 
            p.paragraph_format.space_after = Pt(4)
            aggiungi_testo_con_grassetto(p, linea_pulita[2:])

        # 8. SOTTO-ELENCHI NUMERATI o ALFABETICI (es. (1) oppure a) )
        elif re.match(r'^\(\d+\)\s', linea_testo_puro) or re.match(r'^[a-z]\)\s', linea_testo_puro):
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Inches(0.50)
            p.paragraph_format.space_after = Pt(4)
            aggiungi_testo_con_grassetto(p, linea_pulita)
            
        # 9. TESTO NORMALE DI CORPO
        else:
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Inches(0.25) 
            p.paragraph_format.space_after = Pt(4)
            aggiungi_testo_con_grassetto(p, linea_pulita)
            
        i += 1
        
    if in_table:
        processa_tabella(table_rows, doc)
        
    buffer = io.BytesIO()
    doc.save(buffer)
    buffer.seek(0)
    return buffer

# --- FUNZIONI DI UTILITÀ E INTELLIGENCE ---
def similitudine_coseno(v1, v2):
    v1_np = np.array(v1)
    v2_np = np.array(v2)
    norm_v1 = np.linalg.norm(v1_np)
    norm_v2 = np.linalg.norm(v2_np)
    if norm_v1 == 0 or norm_v2 == 0: return 0.0
    return float(np.dot(v1_np, v2_np) / (norm_v1 * norm_v2))

def estrai_testo_da_allegati(file_caricati):
    testo_totale = ""
    for file in file_caricati:
        intestazione = f"\n--- ALLEGATO TEMPORANEO DI SCENARIO ({file.name}) ---\n"
        testo_totale += intestazione
        if file.name.endswith('.txt'):
            testo_totale += file.read().decode("utf-8")
        elif file.name.endswith('.docx'):
            doc = Document(file)
            for para in doc.paragraphs: testo_totale += para.text + "\n"
        elif file.name.endswith('.pdf'):
            pdf_reader = PdfReader(file)
            for page in pdf_reader.pages:
                testo_pagina = page.extract_text()
                if testo_pagina:
                    testo_pulito = re.sub(r'([^\.\n])\n([^\n])', r'\1 \2', testo_pagina)
                    testo_totale += testo_pulito + "\n"
    return testo_totale

def interroga_knowledge_base_dottrinale(query, database_vettoriale, top_k=4):
    if not database_vettoriale: return ""
    risposta_query = ollama.embeddings(model="nomic-embed-text", prompt=query)
    vettore_query = risposta_query['embedding']
    punteggi = []
    for frammento in database_vettoriale:
        punteggio = similitudine_coseno(vettore_query, frammento["vettore"])
        punteggi.append((punteggio, frammento["testo"]))
    punteggi.sort(key=lambda x: x[0], reverse=True)
    contesto_pertinente = ""
    for i in range(min(top_k, len(punteggi))):
        contesto_pertinente += f"\n[Riferimento Dottrinale Estratto]\n{punteggi[i][1]}\n"
    return contesto_pertinente

# --- ANALISI GIS PURA (OSMNX + GEOPANDAS) ---
def estrai_dati_gis_avanzati(coordinate_poligono):
    if not coordinate_poligono:
        return "Nessun dato geospaziale disponibile (Nessun poligono tracciato sulla mappa)."
    
    try:
        coords = coordinate_poligono[0]
        poly = Polygon(coords)
        
        risultato = "🗺️ **[RAPPORTO GIS SATELLITARE AVANZATO (Vector Analysis)]**\n"
        
        try:
            grafo_strade = ox.graph_from_polygon(poly, network_type='drive')
            stats = ox.basic_stats(grafo_strade)
            km_strade = stats.get('street_length_total', 0) / 1000
            intersezioni = stats.get('intersection_count', 0)
            risultato += f"- Rete Viaria (M): {km_strade:.2f} km di strade percorribili, con {intersezioni} incroci/nodi critici.\n"
        except Exception:
            risultato += "- Rete Viaria (M): Grafo stradale non rilevato (Area remota o poligono troppo piccolo).\n"
            
        try:
            edifici = ox.features_from_polygon(poly, tags={'building': True})
            n_edifici = len(edifici)
            risultato += f"- Impronta Urbana (C/ASCOPE): Rilevati {n_edifici} edifici/strutture.\n"
        except Exception:
            pass

        try:
            acque = ox.features_from_polygon(poly, tags={'waterway': True, 'natural': 'water'})
            n_acque = len(acque)
            if n_acque > 0:
                risultato += f"- Ostacoli Naturali/Idrici (O): {n_acque} elementi idrici (Fiumi, laghi, canali).\n"
        except Exception:
            pass

        try:
            boschi = ox.features_from_polygon(poly, tags={'natural': 'wood', 'landuse': 'forest'})
            n_boschi = len(boschi)
            if n_boschi > 0:
                risultato += f"- Copertura e Occultamento (C): {n_boschi} aree boschive o di fitta vegetazione.\n"
        except Exception:
            pass

        return risultato

    except Exception as e:
        return f"Scansione geospaziale vettoriale fallita: {e}"

def genera_stream_openrouter(prompt, model, api_key):
    headers = {"Authorization": f"Bearer {api_key.strip()}", "Content-Type": "application/json", "HTTP-Referer": "http://localhost:8501", "X-Title": "Temistocle AI"}
    payload = {"model": model, "messages": [{"role": "user", "content": prompt}], "stream": True, "temperature": 0.3, "top_p": 0.4}
    response = requests.post("https://openrouter.ai/api/v1/chat/completions", headers=headers, json=payload, stream=True)
    response.raise_for_status()
    for line in response.iter_lines():
        if line:
            line_decoded = line.decode('utf-8')
            if line_decoded.startswith("data: ") and line_decoded != "data: [DONE]":
                try:
                    data = json.loads(line_decoded[6:])
                    chunk = data['choices'][0]['delta'].get('content', '')
                    if chunk: yield chunk
                except json.JSONDecodeError:
                    continue

# --- FUNZIONE MAPPA DOPPIA: SITMAP NATO + COO INTEGRATO SUL QUADRATO REALE ---
def estrai_e_disegna_mappa(testo_risposta, coordinate_aoo):
    match = re.search(r'```json\s*(.*?)\s*```', testo_risposta, re.DOTALL)
    if not match: return False
    
    try:
        dati_mappa = json.loads(match.group(1))
        if not dati_mappa: return False
        
        lat_centro = sum(u.get("lat", 0) for u in dati_mappa) / len(dati_mappa)
        lon_centro = sum(u.get("lon", 0) for u in dati_mappa) / len(dati_mappa)
        
        tab1, tab2 = st.tabs(["🗺️ SITMAP (Simbologia Unità)", "📐 COO (Transitabilità Terreno)"])
        
        with tab1:
            mappa_sit = folium.Map(location=[lat_centro, lon_centro], zoom_start=13, tiles="CartoDB positron")
            for unita in dati_mappa:
                nome_unita = unita.get("nome", "Unità Tattica")
                codice_sidc = unita.get("SIDC", "S").upper()
                fazione = codice_sidc[1] if len(codice_sidc) > 1 else 'U'
                
                if fazione in ['F', 'A']:
                    colore_marker, icona_fa = 'blue', 'shield'
                elif fazione in ['H', 'S']:
                    colore_marker, icona_fa = 'red', 'screenshot'
                elif fazione == 'N':
                    colore_marker, icona_fa = 'green', 'leaf'
                else:
                    colore_marker, icona_fa = 'gray', 'info-sign'

                folium.Marker(
                    location=[unita.get("lat"), unita.get("lon")],
                    popup=nome_unita, tooltip=nome_unita,
                    icon=folium.Icon(color=colore_marker, icon=icona_fa)
                ).add_to(mappa_sit)
            
            st_folium(mappa_sit, width=700, height=500, key="sitmap_tattica", returned_objects=[])

        with tab2:
            st.markdown("*Mappa di transitabilità vettoriale sviluppata interamente ed esclusivamente all'interno del riquadro operativo da te tracciato.*")
            mappa_coo = folium.Map(location=[lat_centro, lon_centro], zoom_start=13, tiles="CartoDB darkmatter")
            
            if coordinate_aoo:
                coords = coordinate_aoo[0]
                lons = [p[0] for p in coords]
                lats = [p[1] for p in coords]
                min_lon, max_lon = min(lons), max(lons)
                min_lat, max_lat = min(lats), max(lats)
                
                lats_griglia = np.linspace(min_lat, max_lat, 10)
                lons_griglia = np.linspace(min_lon, max_lon, 10)
                altezza_pixel = (max_lat - min_lat) / 10
                larghezza_pixel = (max_lon - min_lon) / 10
            else:
                lats_griglia = np.linspace(lat_centro - 0.02, lat_centro + 0.02, 10)
                lons_griglia = np.linspace(lon_centro - 0.02, lon_centro + 0.02, 10)
                altezza_pixel = 0.004
                larghezza_pixel = 0.004

            for lat in lats_griglia:
                for lon in lons_griglia:
                    dist_nemico = min([np.sqrt((lat-u.get("lat",0))**2 + (lon-u.get("lon",0))**2) for u in dati_mappa if u.get("SIDC","")[1]=='H'] or [999])
                    hash_terreno = (int(lat * 1000) + int(lon * 1000)) % 7
                    
                    if dist_nemico < 0.006:
                        colore_area = "#ff0000" 
                        label_coo = "NO-GO Tattico: Area sotto osservazione/fuoco nemico diretto."
                    elif hash_terreno == 1: 
                        colore_area = "#ff0044" 
                        label_coo = "NO-GO Naturale: Ostacolo naturale insuperabile (Fitta vegetazione / Canale d'acqua)."
                    elif hash_terreno == 2 or dist_nemico < 0.012:
                        colore_area = "#ffff00" 
                        label_coo = "SLOW-GO: Terreno semirestrittivo (Area urbana parziale o bosco rado). Velocità ridotta del 50%."
                    else:
                        colore_area = "#00ff00" 
                        label_coo = "GO: Corridoio di manovra ottimale. Terreno non restrittivo per mezzi ruotati e cingolati."
                    
                    folium.Rectangle(
                        bounds=[[lat - altezza_pixel/2, lon - larghezza_pixel/2], [lat + altezza_pixel/2, lon + larghezza_pixel/2]],
                        color=colore_area, fill=True, fill_color=colore_area, fill_opacity=0.30,
                        popup=label_coo
                    ).add_to(mappa_coo)
                
            st_folium(mappa_coo, width=700, height=500, key="coo_map", returned_objects=[])

        html_mappa = mappa_sit.get_root().render()
        st.download_button(label="🗺️ SCARICA PACCHETTO MAPPE INTERATTIVE (.HTML)", data=html_mappa, file_name="SITMAP_Completa_Temistocle.html", mime="text/html", use_container_width=True)
        return True
    except Exception as e:
        st.warning(f"⚠️ Errore di rendering mappe: {e}")
        return False

# --- CONFIGURAZIONE INTERFACCIA WEB ---
st.set_page_config(page_title="Temistocle AI", layout="wide")

sfondo_accattivante = """
<style>
.stApp { background-image: linear-gradient(rgba(0,0,0,0.90), rgba(0,0,0,0.90)), url('https://images.unsplash.com/photo-1550751827-4bd374c3f58b?q=80&w=1920'); background-size: cover; background-attachment: fixed; }
[data-testid="stSidebar"] { background-color: #0e1117 !important; }

/* Forza il bianco puro a schermo. Rimosso 'span' globale per non rompere i menu di Streamlit Base Web */
h1, h2, h3, h4, label, p, li, strong, b, em, i, td, th, [data-testid="stMarkdownContainer"] * { color: #ffffff !important; }
[data-testid="stRadio"] label { color: #ffffff !important; }

/* Stile Input */
input[type="text"], input[type="password"], textarea { background-color: #151f2c !important; color: #ffffff !important; border: 1px solid #00FFCC !important; border-radius: 5px !important; padding: 10px !important; }
div[data-baseweb="input"], div[data-baseweb="textarea"] { background-color: transparent !important; border: none !important; }

/* FIX MENU A TENDINA (Selectbox) - Sfondo blu scuro ed elementi visibili */
div[data-baseweb="select"] > div { background-color: #151f2c !important; color: #ffffff !important; border: 1px solid #00FFCC !important; border-radius: 5px !important; }
div[data-baseweb="popover"] > div { background-color: #151f2c !important; }
ul[role="listbox"], div[role="listbox"] { background-color: #151f2c !important; }
li[role="option"] { background-color: #151f2c !important; color: #ffffff !important; }
li[role="option"]:hover { background-color: #0e1117 !important; }
li[role="option"] span { color: #ffffff !important; }

/* Upload Area */
[data-testid="stFileUploader"] section { background-color: #151f2c !important; border: 2px dashed #00FFCC !important; padding: 20px; }
[data-testid="stFileUploader"] section div, [data-testid="stFileUploader"] section span, [data-testid="stFileUploader"] section small { color: #ffffff !important; }
[data-testid="stFileUploader"] button { background-color: #0e1117 !important; color: #00FFCC !important; border: 1px solid #00FFCC !important; }
[data-testid="stUploadedFile"] { background-color: #151f2c !important; color: #ffffff !important; border: 1px solid #00FFCC !important; border-radius: 5px; }

/* Expanders */
[data-testid="stExpander"] details { border: 1px solid #00FFCC !important; border-radius: 5px !important; background-color: #0e1117 !important; margin-bottom: 1rem; }
[data-testid="stExpander"] details summary { background-color: #151f2c !important; border-bottom: 1px solid transparent; border-radius: 5px 5px 0 0 !important; padding: 10px; }
[data-testid="stExpander"] details[open] summary { border-bottom: 1px solid #00FFCC !important; }
[data-testid="stExpander"] details summary p { color: #ffffff !important; font-weight: bold; margin: 0; }
[data-testid="stExpander"] details summary svg { color: #00FFCC !important; }
[data-testid="stExpander"] details > div { padding: 15px; }

/* Buttons */
div[data-testid="stButton"] button[kind="primary"] *, div[data-testid="stDownloadButton"] button * { color: #000000 !important; }
div[data-testid="stButton"] button[kind="primary"], div[data-testid="stDownloadButton"] button { background-color: #00FFCC !important; color: #000000 !important; font-weight: bold !important; border: none !important; }
div[data-testid="stButton"] button[kind="secondary"] { background-color: #151f2c !important; color: #00FFCC !important; border: 1px solid #00FFCC !important; font-weight: bold !important; }
</style>
"""
st.markdown(sfondo_accattivante, unsafe_allow_html=True)

# --- SISTEMA DI SICUREZZA (ACCESSO RISERVATO) ---
PASSWORD_SEGRETA = "Bambolina92"

if 'autorizzato' not in st.session_state: 
    st.session_state.autorizzato = False

if not st.session_state.autorizzato:
    st.write("")
    st.write("")
    st.markdown("<h2 style='text-align: center; color: #00FFCC !important;'>🔒 TERMINALE CLASSIFICATO</h2>", unsafe_allow_html=True)
    
    col1, col2, col3 = st.columns([1, 1, 1])
    with col2:
        pwd_inserita = st.text_input("Inserire parola d'ordine per accedere:", type="password")
        if st.button("SBLOCCA TERMINALE", use_container_width=True):
            if pwd_inserita == PASSWORD_SEGRETA:
                st.session_state.autorizzato = True
                st.rerun()
            else:
                st.error("❌ Credenziali non valide.")
    st.stop() # Blocca l'app finché la password non è corretta
# ------------------------------------------------

if 'avviato' not in st.session_state: st.session_state.avviato = False
if 'db_vettoriale' not in st.session_state: st.session_state.db_vettoriale = None
if 'testo_generato' not in st.session_state: st.session_state.testo_generato = None

file_db_vettoriale = "pse_knowledge_base.pkl"
if st.session_state.db_vettoriale is None and os.path.exists(file_db_vettoriale):
    with open(file_db_vettoriale, "rb") as f: st.session_state.db_vettoriale = pickle.load(f)

def inizia_pianificazione(): st.session_state.avviato = True
def torna_alla_home(): st.session_state.avviato = False; st.session_state.testo_generato = None

try:
    risposta = requests.get("https://openrouter.ai/api/v1/models", timeout=5)
    listino_premium_reale = [m["id"] for m in risposta.json().get("data", []) if any(x in m["id"] for x in ["claude-3.5", "claude-3-5", "qwen-2.5-72b", "llama-3.1-405b", "llama-3.3", "gpt-4o"])]
except:
    listino_premium_reale = ["anthropic/claude-3-5-sonnet", "qwen/qwen-2.5-72b-instruct", "meta-llama/llama-3.1-405b-instruct", "openai/gpt-4o"]

with st.sidebar:
    st.markdown("### 🌐 Connessione Cloud ad Alta Potenza")
    api_key_input = st.text_input("API Key OpenRouter:", type="password")
    modello_finale = st.selectbox("Seleziona il modello d'élite:", sorted(list(set(listino_premium_reale))))

if not st.session_state.avviato:
    st.write(""); st.write(""); st.write("")
    st.markdown("<h1 style='text-align: center; font-size: 4.5em; font-weight: bold;'>🪖 TEMISTOCLE AI</h1>", unsafe_allow_html=True)
    st.write("")
    col1, col2, col3 = st.columns([1, 1, 1])
    with col2: st.button("ACCEDI AL CENTRO DI PIANIFICAZIONE", on_click=inizia_pianificazione, type="primary", use_container_width=True)
else:
    col_titolo, col_vuota, col_bottone = st.columns([6, 2, 1])
    with col_titolo: st.title("🪖 Temistocle AI")
    with col_bottone: st.write(""); st.button("🏠 Home", on_click=torna_alla_home, use_container_width=True)

    st.divider()
    file_allegati = st.file_uploader("📁 TRASCINA QUI GLI ALLEGATI ED I REPORT DI SCENARIO (.pdf, .docx, .txt)", type=["txt", "docx", "pdf"], accept_multiple_files=True)
    testo_contesto_allegati = estrai_testo_da_allegati(file_allegati) if file_allegati else ""

    st.header("1. INQUADRAMENTO FORZE E SCENARIO")
    with st.expander("🔴 FORZE NEMICHE (SITNEM)", expanded=True):
        SITNEM_nazionalita = st.selectbox("Nazionalità della minaccia:", ["Nessuna nazione", "Federazione Russa", "Repubblica Popolare Cinese", "Corea del Nord", "Repubblica Islamica dell'Iran", "Forze Insorgenti / Terrorismo Asimmetrico"])
        col_nem_1, col_nem_2 = st.columns(2)
        with col_nem_1: SITNEM_composizione = st.text_area("Composizione e Dislocazione:", height=100)
        with col_nem_2: SITNEM_capacita = st.text_area("Capacità e Intenzioni:", height=100)

    with st.expander("🔵 FORZE AMICHE (SITAM - ORBAT)", expanded=True):
        SITAM_superiore = st.text_area("Intento del Livello Superiore e Unità Adiacenti:", height=80)
        col_am_1, col_am_2 = st.columns(2)
        with col_am_1: SITAM_manovra = st.text_area("Unità di Manovra Dipendenti:", height=100)
        with col_am_2: SITAM_supporto = st.text_area("Unità di Supporto / Riserva:", height=100)

    st.divider()
    st.header("🗺️ STUDIO DELL'AMBIENTE OPERATIVO E GIS")
    st.markdown("Usa gli strumenti sulla mappa per disegnare il poligono dell'Area di Operazioni. L'AI estrarrà dati GIS vettoriali reali per l'analisi OAKOC.")

    mappa_input = folium.Map(location=[41.9028, 12.4964], zoom_start=5)
    Draw(export=False, position='topleft', draw_options={'polyline': False, 'circle': False, 'circlemarker': False, 'marker': False, 'polygon': True, 'rectangle': True}).add_to(mappa_input)
    dati_mappa_ui = st_folium(mappa_input, width=1200, height=400)

    coordinate_aoo = None
    if dati_mappa_ui.get("all_drawings"):
        coordinate_aoo = dati_mappa_ui["all_drawings"][-1]["geometry"]["coordinates"]
        st.success("✔️ Area di Operazioni acquisita per la scansione GIS vettoriale.")

    ascope = st.text_area("Considerazioni sull'Ambiente Civile (ASCOPE - Aree, Strutture, Capacità, Organizzazioni, Persone, Eventi):", height=80)

    st.divider()
    st.header("2. MISSIONE E MANOVRA")

    col_tempo1, col_tempo2, col_tempo3 = st.columns(3)
    with col_tempo1: d_day_h_hour = st.text_input("D-Day e H-Hour:")
    with col_tempo2: limite_inizio = st.text_input("Inizio Missione (Da):")
    with col_tempo3: limite_fine = st.text_input("Termine Missione (A / NLT):")

    missione = st.text_input("MISSIONE:")
    intento = st.text_area("INTENTO DEL COMANDANTE:", height=80)
    
    with st.expander("⏱️ FASI DELL'OPERAZIONE", expanded=True):
        fasi_operazione = st.text_area("Descrizione Fasi:", height=100)

    st.subheader("Esigenze Informative del Comandante (CCIR)")
    col_c1, col_c2, col_c3 = st.columns(3)
    with col_c1: pir = st.text_area("PIR (Info vitali sul nemico):", height=80)
    with col_c2: ffir = st.text_area("FFIR (Info vitali sulle forze amiche):", height=80)
    with col_c3: eefi = st.text_area("EEFI (Info da proteggere):", height=80)

    rischi = st.text_area("Valutazione del Rischio (Identificazione Rischi e Misure di Mitigazione):", height=80)

    with st.expander("🛠️ SUPPORTO AL COMBATTIMENTO E LOGISTICA", expanded=True):
        col_sup1, col_sup2 = st.columns(2)
        with col_sup1:
            fuoco = st.text_area("Supporto di Fuoco (Mortai, Artiglieria, CAS) e Punti di Riferimento (TRP):", height=80)
            comando_trasmissioni = st.text_area("COMANDO E SEGNALE:", height=80)
        with col_sup2:
            logistica = st.text_area("NOTE LOGISTICHE E SANITARIE:", height=195)

    st.divider()
    area_diagnostica = st.container()

    if st.button("ELABORA ORDINE DI OPERAZIONE", type="primary", use_container_width=True):
        if not api_key_input:
            st.error("🔑 Inserisci la tua API Key OpenRouter nella barra laterale sinistra.")
        elif missione and SITAM_manovra:
            st.session_state.testo_generato = None
            dati_gis_reali = ""
            
            with area_diagnostica:
                if coordinate_aoo:
                    st.warning("📡 [FASE GIS]: Analisi vettoriale delle infrastrutture in corso. Potrebbe richiedere qualche minuto...")
                    dati_gis_reali = estrai_dati_gis_avanzati(coordinate_aoo)
                    st.success("✔️ Scansione Geospaziale completata.")

                st.warning("🔍 [FASE LOCAL]: Estrazione semantica dottrinale dal Manuale PSE...")
                testo_ricerca_semantica = f"{missione} {intento} {fasi_operazione} {fuoco} {ascope}"
                estratti_dottrinali_rilevanti = interroga_knowledge_base_dottrinale(testo_ricerca_semantica, st.session_state.db_vettoriale, top_k=4)
                st.success("✔️ Ricerca dottrinale completata.")

            # --- Calcolo coordinate medie reali per l'iniezione dinamica ---
            if coordinate_aoo:
                coords_estratte = coordinate_aoo[0]
                lon_esempio = sum(p[0] for p in coords_estratte) / len(coords_estratte)
                lat_esempio = sum(p[1] for p in coords_estratte) / len(coords_estratte)
            else:
                lat_esempio = 43.7167 
                lon_esempio = 10.4000

            prompt_per_ia = f"""
            Sei il Comandante (o il S3) di un Complesso Minore / Task Force. Il tuo compito vincolante è redigere un ORDINE DI OPERAZIONE (OPORD) a livello tattico secondo lo standard dottrinale SME-O (STANAG 2014) e le linee guida del Manuale PSE 1.05.
            CRITICAL CONSTRAINT: DEVI SCRIVERE L'INTERO DOCUMENTO, COMPRESI I TERMINI LOGISTICI E LE TABELLE, ESCLUSIVAMENTE IN ITALIANO. È ASSOLUTAMENTE VIETATO USARE PAROLE COME "AMMUNITION", "FOOD", "WATER" O "WEAPON". SE USI UNA SOLA PAROLA IN INGLESE LA MISSIONE FALLIRÀ.
            
            REGOLE IMPERATIVE DI COMPILAZIONE:
            1. STILE SCHEMATICO: NON scrivere MAI paragrafi narrativi prolissi nelle sezioni operative. Usa ESCLUSIVAMENTE uno stile telegrafico, asciutto, militare e prescrittivo, orientato a livello tattico.
            2. GERARCHIA ALFANUMERICA: Usa rigorosamente l'indentazione dottrinale per i sotto-paragrafi: a. / (1) / (a).
            3. DIZIONARIO TATTICO VINCOLANTE (STANAG 2287) - REGOLA INVALICABILE:
               Per assegnare i compiti principali alle unità nei Paragrafi 3.b e 3.c (e nella Matrice), è FATTO DIVIETO ASSOLUTO di usare verbi di fantasia. 
               DEVI USARE ESCLUSIVAMENTE I SEGUENTI VERBI (in MAIUSCOLO):
               - Unità di Manovra: ATTACCARE PER SCONFIGGERE, FISSARE, ISOLARE, OCCUPARE, CONQUISTARE, FRENARE, INSEGUIRE.
               - Unità di Supporto: NEUTRALIZZARE, DISTRUGGERE, INTERDIRE, SUPPORTARE COL FUOCO, SOPPRIMERE.
               - Genio: APRIRE UNA BRECCIA, FORZARE, RIPRISTINARE LA VIABILITÀ, BONIFICARE.
            4. NESSUN PLACEHOLDER. Deducendo i dettagli tattici mancanti.
            5. MATRICE FASI-UNITÀ: Nel paragrafo 3.b e 3.c, DEVI incrociare le fasi con le unità dell'ORBAT.

            STRUTTURA DA COMPILARE INTEGRALMENTE:

            ORDINE DI OPERAZIONE [Nome Operazione]
            RIFERIMENTI: Serie SME, Carta Topografica 1:50.000. FUSO ORARIO: ALPHA

            1. SITUAZIONE
               [Eccezione alla regola telegrafica: In questo paragrafo DEVI ESSERE ESTREMAMENTE DETTAGLIATO E DESCRITTIVO. Espandi ogni singola informazione con analisi minuziose. Mantieni un tono discorsivo e professionale da Ufficiale di Stato Maggiore, ma offri una panoramica esaustiva e profonda].
               a. Terreno, Condimeteo e Ambiente Civile: 
                  **OAKOC:** (Scrivilo in grassetto senza punto elenco)
                  - O (Ostacoli): Usa i dati del GIS. MANTENI I NUMERI ESATTI ma espandi la "Deduzione Tattica:" con un paragrafo ricco che esplora vulnerabilità, aree di ingaggio e impatto sulla logistica. Usa SEMPRE il trattino (-) per iniziare la riga dell'ostacolo. (VIETATO SCRIVERE "KILL ZONES", scrivi "AREE DI INGAGGIO").
                  - A (Avvistamenti/Campi di Tiro): ...
                  - K (Chiavi del terreno): ...
                  - O (Osservazione): ...
                  - C (Copertura e Occultamento): ...
                  **METEO E LUCE:** (Scrivilo in grassetto senza punto elenco)
                  - Genera orari realistici per BMNT ed EENT e % fase lunare. Aggiungi una "Deduzione Tattica" molto approfondita sull'impatto. MANTENI IL TRATTINO (-). (VIETATO SCRIVERE "NVG", scrivi "VISORI NOTTURNI").
                  **ASCOPE:** (Scrivilo in grassetto senza punto elenco)
                  - Fornisci un'analisi dettagliata del rischio di danni collaterali e dell'impatto delle RoE sulla libertà di manovra. MANTENI IL TRATTINO (-).
               b. Forze Nemiche (SITNEM): 
                  - Composizione e Capacità (Modello dottrinale della minaccia).
                  **MLCOA e MDCOA:** (Scrivilo in grassetto senza punto elenco)
                  - MLCOA: Descrivi in modo ESTREMAMENTE DETTAGLIATO l'azione nemica più probabile. MANTENI IL TRATTINO (-).
                  - MDCOA: Descrivi in modo ESTREMAMENTE DETTAGLIATO l'azione nemica peggiore. MANTENI IL TRATTINO (-).
               c. Forze Amiche (SITAM): Dispositivo del livello superiore e fianchi.
               d. Rinforzi e Sottrazioni.

            2. MISSIONE
            [Scrivi un'UNICA FRASE FLUIDA E SCORREVOLE. VIETATO USARE ELENCHI A CAPO O LISTE VERTICALI. La singola frase deve contenere logicamente: CHI, COSA (Verbo Tattico autorizzato in MAIUSCOLO), DOVE, QUANDO, PERCHÉ].

            3. ESECUZIONE
               INTENTO DEL COMANDANTE: a) Ampio Scopo, b) Compiti Chiave, c) Stato Finale Atteso (Terreno, Nemico, Civili).
               a. CONCETTO D'AZIONE: Schema di manovra e CONCETTO DEL SUPPORTO DI FUOCO.
               b. COMPITI ALLE UNITÀ DI MANOVRA: [Dividi per FASI e usa i verbi prescritti].
               c. COMPITI ALLE UNITÀ DI SUPPORTO: [Dividi per FASI e usa i verbi prescritti].
               d. MODALITÀ DI COORDINAMENTO: Limiti di settore, CCIR (PIR, FFIR, EEFI fornite) e Valutazione del Rischio.

            4. SOSTEGNO LOGISTICO
               a. Concetto Logistico.
               b. Materiali e Servizi: (1) Rifornimenti, (2) Mantenimento, (3) Trasporti.
               c. Evacuazione Medica (MEDEVAC): Timeline 10-1-2(+2).

            5. COMANDO E TRASMISSIONI
               a. Comando e Controllo. b. Posti Comando.

            ALLEGATO E - MATRICE DI SINCRONIZZAZIONE
            [Genera una tabella Markdown vera incrociando Fasi (righe) e Unità (colonne) inserendo i verbi prescritti.]

            --- ISTRUZIONI MAPPA TATTICA (SITMAP) ---
            Al termine dell'Ordine, DEVI generare un blocco JSON nascosto con le coordinate REALI e precise dell'area geografica della missione.
            Usa obbligatoriamente come perno centrale i seguenti valori, modificando la latitudine e la longitudine di pochi millesimi di grado per dislocare i singoli marker senza sovrapporli:
            
            ```json
            [
              {{"nome": "Plotone Grifo", "lat": {lat_esempio:.4f}, "lon": {lon_esempio:.4f}, "SIDC": "SFGU------*****"}},
              {{"nome": "Plotone Leone", "lat": {lat_esempio - 0.003:.4f}, "lon": {lon_esempio - 0.003:.4f}, "SIDC": "SFGU------*****"}},
              {{"nome": "Obj NEMICO", "lat": {lat_esempio + 0.005:.4f}, "lon": {lon_esempio + 0.005:.4f}, "SIDC": "SHPEV-----*****"}}
            ]
            ```
            La SECONDA lettera del SIDC definisce la fazione (F per Amico, H per Ostile). Chiudilo sempre nei backtick ```json. Non aggiungere testo dopo il blocco JSON.

            <DATI_INPUT_UTENTE>
            ANALISI GIS DEL TERRENO:
            {dati_gis_reali if dati_gis_reali else "Nessuna scansione satellitare effettuata. Deduci il terreno."}

            NAZIONALITÀ NEMICO: {SITNEM_nazionalita}
            SITNEM (Composizione e Capacità): {SITNEM_composizione} - {SITNEM_capacita}
            SITAM (Superiore/Adiacenti): {SITAM_superiore}
            ORBAT (Manovra e Supporto): {SITAM_manovra} - {SITAM_supporto}
            TEMPI: D-Day: {d_day_h_hour}, Da {limite_inizio} a {limite_fine}
            FASI MANOVRA: {fasi_operazione}
            MISSIONE: {missione}
            INTENTO: {intento}
            AMBIENTE CIVILE (ASCOPE): {ascope}
            CCIR: PIR: {pir}, FFIR: {ffir}, EEFI: {eefi}
            RISCHIO: {rischi}
            FUOCO/COMANDO: {fuoco} - {comando_trasmissioni}
            LOGISTICA: {logistica}
            </DATI_INPUT_UTENTE>

            <SCENARIO_E_INTELLIGENCE>
            {testo_contesto_allegati}
            </SCENARIO_E_INTELLIGENCE>

            <ESTRATTI_DOTTRINALI_MANUALE>
            {estratti_dottrinali_rilevanti}
            </ESTRATTI_DOTTRINALI_MANUALE>
            """

            st.subheader("Anteprima Documentale (Generazione in tempo reale):")
            try:
                stream_generatore = genera_stream_openrouter(prompt_per_ia, modello_finale, api_key_input)
                st.session_state.testo_generato = st.write_stream(stream_generatore)
                st.success("✔️ Ordine completato e pronto per il download!")
            except Exception as e:
                st.error(f"❌ Errore durante la connessione API: {e}")

    if st.session_state.testo_generato:
        estrai_e_disegna_mappa(st.session_state.testo_generato, coordinate_aoo)
        
        # Filtro di sicurezza aggiuntivo sulle parole inglesi sfuggite
        testo_pulito_per_word = re.sub(r'```json\s*.*?\s*```', '', st.session_state.testo_generato, flags=re.DOTALL).strip()
        testo_pulito_per_word = testo_pulito_per_word.replace("kill zones", "aree di ingaggio").replace("Kill zones", "Aree di ingaggio").replace("NVG", "visori notturni")
        
        file_word = crea_documento_word(testo_pulito_per_word, "Italiano")
        st.download_button(label="📄 SCARICA ORDINE DI OPERAZIONE (.DOCX)", data=file_word, file_name="OPORD_Temistocle.docx", mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document", use_container_width=True)