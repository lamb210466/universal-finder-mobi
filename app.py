# BLOQUE 1 (PARTE 1A)
import streamlit as st, requests, pandas as pd, io, json, os, re, statistics, unicodedata
import matplotlib.pyplot as plt
import pgeocode
import countrystatecity_countries as csc
from PIL import Image
from urllib.parse import urlparse, quote
from docx import Document
from docx.shared import Inches
from deep_translator import GoogleTranslator

st.set_page_config(page_title="Universal Finder & Real Estate", page_icon="🌍", layout="wide")
st.title("🌍 Universal Finder & Real Estate")
st.caption("by **Luis Martínez Botello** & **Binder Mobi** — Plataforma Unificada OSINT & Valuación Internacional")
CFG, LOGO = "config_pro.json", "mi_logo.png"

def _d(obj):
    return obj if isinstance(obj, dict) else vars(obj)

def _norm(texto):
    if not isinstance(texto, str):
        return ""
    return ''.join(
        c for c in unicodedata.normalize('NFD', texto.lower().strip())
        if unicodedata.category(c) != 'Mn'
    )

IDIOMA_PAIS = {
    "BE": "fr", "DK": "da", "RU": "ru", "DE": "de", "FR": "fr", "IT": "it",
    "NL": "nl", "PL": "pl", "JP": "ja", "CN": "zh-CN", "KR": "ko", "BR": "pt",
    "PT": "pt", "SE": "sv", "NO": "no", "FI": "fi", "CZ": "cs", "SK": "sk",
    "HU": "hu", "GR": "el", "HR": "hr", "RS": "sr", "UA": "uk", "TR": "tr"
}

IDIOMA_PAIS_NOMBRE = {
    "Mexico": "es", "United States": "en", "Canada": "en", "Spain": "es",
    "Argentina": "es", "Colombia": "es", "Chile": "es", "Peru": "es",
    "Brazil": "pt", "United Kingdom": "en", "France": "fr", "Germany": "de",
    "Italy": "it", "Japan": "ja", "China": "zh-CN", "South Korea": "ko",
    "India": "en", "Australia": "en", "Russia": "ru", "Hungary": "hu",
    "Greece": "el", "Czech Republic": "cs", "Slovakia": "sk", "Poland": "pl",
    "Croatia": "hr", "Serbia": "sr", "Saudi Arabia": "ar", "United Arab Emirates": "ar"
}

def idioma_pais_destino(pais_nombre):
    if not pais_nombre or pais_nombre in ("🌐 Todos / No especificar", "Varios países"):
        return "es"
    if pais_nombre in IDIOMA_PAIS_NOMBRE:
        return IDIOMA_PAIS_NOMBRE[pais_nombre]
    iso = MAPA_PAISES.get(pais_nombre, "")
    return IDIOMA_PAIS.get(iso.upper(), "en") if iso else "en"

UI_LANG_MAP = {
    "Español": "es", "Inglés": "en", "Alemán": "de", "Francés": "fr",
    "Ruso": "ru", "Portugués": "pt", "Chino (Simplificado)": "zh-CN"
}

UI_DICT = {
    "tab1": {
        "es": "🔍 Universal Finder: Buscador Visual & OSINT (14 Motores)",
        "en": "🔍 Universal Finder: Visual & OSINT Search (14 Engines)",
        "de": "🔍 Universal Finder: Visuelle & OSINT-Suche (14 Suchmaschinen)",
        "fr": "🔍 Universal Finder : Recherche Visuelle & OSINT (14 Moteurs)",
        "ru": "🔍 Universal Finder: Визуальный и OSINT-поиск (14 систем)",
        "pt": "🔍 Universal Finder: Busca Visual & OSINT (14 Motores)",
        "zh-CN": "🔍 Universal Finder：视觉与开源情报搜索（14个引擎）"
    },
    "tab2": {
        "es": "📊 Real Estate & Market Study: Comparativo & Word",
        "en": "📊 Real Estate & Market Study: Comparative & Word",
        "de": "📊 Immobilien- & Marktstudie: Vergleich & Word",
        "fr": "📊 Étude Immobilière & Marché : Comparatif & Word",
        "ru": "📊 Недвижимость и анализ рынка: Сравнение и Word",
        "pt": "📊 Estudo Imobiliário & Mercado: Comparativo & Word",
        "zh-CN": "📊 房地产与市场研究：对比分析与Word报告"
    },
    "keep_btn": {
        "es": "➕ Mismos datos + agregar más información",
        "en": "➕ Keep data + add more details",
        "de": "➕ Daten behalten + mehr Details hinzufügen",
        "fr": "➕ Garder les données + ajouter des détails",
        "ru": "➕ Оставить данные + добавить детали",
        "pt": "➕ Manter dados + adicionar mais detalhes",
        "zh-CN": "➕ 保留当前数据并补充更多信息"
    },
    "clear_btn": {
        "es": "🧹 Nueva búsqueda (Limpiar todo)",
        "en": "🧹 New search (Clear all)",
        "de": "🧹 Neue Suche (Alles löschen)",
        "fr": "🧹 Nouvelle recherche (Tout effacer)",
        "ru": "🧹 Новый поиск (Очистить всё)",
        "pt": "🧹 Nova busca (Limpar tudo)",
        "zh-CN": "🧹 新搜索（全部清空）"
    },
    "cat_lbl": {
        "es": "Categoría de Búsqueda",
        "en": "Search Category",
        "de": "Suchkategorie",
        "fr": "Catégorie de recherche",
        "ru": "Категория поиска",
        "pt": "Categoria de Busca",
        "zh-CN": "搜索类别"
    },
    "quick_lbl": {
        "es": "🔎 Búsqueda rápida (sin usar los filtros — Opcional)",
        "en": "🔎 Quick search (without using filters — Optional)",
        "de": "🔎 Schnellsuche (ohne Filter — Optional)",
        "fr": "🔎 Recherche rapide (sans filtres — Optionnel)",
        "ru": "🔎 Быстрый поиск (без фильтров — Необязательно)",
        "pt": "🔎 Busca rápida (sem usar filtros — Opcional)",
        "zh-CN": "🔎 快速搜索（不使用筛选器 — 可选）"
    },
    "free_lbl": {
        "es": "✨ Buscar algo que no está en las opciones / Características libres (Opcional)",
        "en": "✨ Search something not listed / Free characteristics (Optional)",
        "de": "✨ Etwas Nicht-Gelistetes suchen / Freie Merkmale (Optional)",
        "fr": "✨ Chercher hors liste / Caractéristiques libres (Optionnel)",
        "ru": "✨ Поиск вне списка / Свободные характеристики (Необязательно)",
        "pt": "✨ Buscar algo fora das opções / Características livres (Opcional)",
        "zh-CN": "✨ 搜索未列出内容 / 自由特征描述（可选）"
    },
    "urls_btn": {
        "es": "🔗 Anexa URLs / Pon URLs donde quieras buscar también (Hasta 10)",
        "en": "🔗 Attach URLs / Add extra websites to search (Up to 10)",
        "de": "🔗 URLs anhängen / Zusätzliche Websites durchsuchen (Bis zu 10)",
        "fr": "🔗 Ajouter des URL / Sites web supplémentaires (Jusqu'à 10)",
        "ru": "🔗 Добавить URL / Дополнительные сайты для поиска (До 10)",
        "pt": "🔗 Anexar URLs / Sites extras para buscar (Até 10)",
        "zh-CN": "🔗 添加网址 / 指定额外搜索网站（最多10个）"
    },
    "run_btn": {
        "es": "🚀 Ejecutar Búsqueda Global y Rastreo OSINT",
        "en": "🚀 Run Global Search & OSINT Tracking",
        "de": "🚀 Globale Suche & OSINT-Tracking starten",
        "fr": "🚀 Lancer la Recherche Globale & OSINT",
        "ru": "🚀 Запустить глобальный поиск и OSINT",
        "pt": "🚀 Executar Busca Global e Rastreamento OSINT",
        "zh-CN": "🚀 执行全球搜索与开源情报追踪"
    }
}

def _ui(clave, fallback=""):
    cod = UI_LANG_MAP.get(st.session_state.get("idioma_sel", "Español"), "es")
    return UI_DICT.get(clave, {}).get(cod, fallback or UI_DICT.get(clave, {}).get("es", clave))

@st.cache_data(show_spinner=False)
def _traducir_geo(texto, lang):
    if not texto or not lang or lang == "en":
        return texto
    try:
        return GoogleTranslator(source="auto", target=lang).translate(str(texto))
    except Exception:
        return texto

@st.cache_data(show_spinner=False)
def cargar_geo():
    paises = [_d(p) for p in csc.get_countries()]
    mapa_p = {}
    for p in sorted(paises, key=lambda x: x.get("name", "")):
        nom, iso = p.get("name", ""), p.get("iso2", "")
        if nom and iso:
            mapa_p[nom] = iso
    return mapa_p

MAPA_PAISES = cargar_geo()

@st.cache_data(show_spinner=False)
def obtener_estados(iso_p):
    fn = getattr(csc, "get_states_of_country", getattr(csc, "get_states_by_country", None))
    if not fn:
        return {}
    ests = [_d(e) for e in fn(iso_p)]
    mapa_e = {}
    for e in sorted(ests, key=lambda x: x.get("name", "")):
        enom = e.get("name", "")
        ecod = e.get("iso2") or e.get("state_code") or ""
        if enom:
            mapa_e[enom] = ecod
    return mapa_e

@st.cache_data(show_spinner=False)
def obtener_ciudades(iso_p, cod_e):
    fn = getattr(csc, "get_cities_of_state", getattr(csc, "get_cities_by_state", None))
    if fn:
        cius = [_d(c) for c in fn(iso_p, cod_e)]
        return sorted(list(set([c.get("name", "") for c in cius if c.get("name")])))
    fn_c = getattr(csc, "get_cities_of_country", getattr(csc, "get_cities_by_country", None))
    if fn_c:
        cius = [_d(c) for c in fn_c(iso_p)]
        return sorted(list(set([c.get("name", "") for c in cius if c.get("state_code") == cod_e and c.get("name")])))
    return []

@st.cache_data(show_spinner=False)
def _cargar_df_postal(iso2):
    if not iso2:
        return None
    try:
        nomi = pgeocode.Nominatim(iso2.lower())
        df = nomi._data
        if df is None or df.empty:
            return None
        df = df.dropna(subset=["postal_code"]).copy()
        df["postal_code"] = df["postal_code"].astype(str).str.strip()
        df = df[df["postal_code"] != ""]
        return df if not df.empty else None
    except Exception:
        return None
# FIN PARTE 1A
# BLOQUE 1 (PARTE 1B - 1)
def obtener_municipios_estado(iso2, estado_nombre, estado_cod=""):
    """Combina countrystatecity-countries + base postal pgeocode para garantizar TODOS los municipios/ciudades."""
    municipios = set()
    if estado_cod:
        try:
            for c in obtener_ciudades(iso2, estado_cod):
                if c and str(c).strip():
                    municipios.add(str(c).strip())
        except Exception:
            pass

    df = _cargar_df_postal(iso2)
    if df is not None and not df.empty and estado_nombre and estado_nombre != "Todos":
        lang = IDIOMA_PAIS.get(iso2.upper())
        terminos_e = {_norm(estado_nombre), _norm(estado_nombre.split("-")[0].split(" ")[0])}
        if "mexico" in _norm(estado_nombre) and "estado" in _norm(estado_nombre):
            terminos_e.add("mexico")
        if lang:
            terminos_e.add(_norm(_traducir_geo(estado_nombre, lang)))
        terminos_e = {t for t in terminos_e if len(t) >= 3}
        if terminos_e:
            pat_e = "|".join(re.escape(t) for t in terminos_e)
            m_est = (
                df["state_name"].apply(_norm).str.contains(pat_e, na=False) |
                df["county_name"].apply(_norm).str.contains(pat_e, na=False)
            )
            sub = df[m_est] if m_est.any() else df
            for col_m in ["county_name", "community_name"]:
                if col_m in sub.columns:
                    for val in sub[col_m].dropna().astype(str):
                        vc = val.strip()
                        if vc and vc.lower() != "nan" and len(vc) > 2:
                            municipios.add(vc)

    return sorted(list(municipios))

def obtener_datos_postales_mundo(iso2, estado, ciudades_list):
    df = _cargar_df_postal(iso2)
    if df is None or df.empty:
        return {}, {}

    sub = df.copy()
    lang = IDIOMA_PAIS.get(iso2.upper())

    if estado and estado != "Todos":
        terminos_e = {_norm(estado), _norm(estado.split("-")[0].split(" ")[0])}
        if "mexico" in _norm(estado) and "estado" in _norm(estado):
            terminos_e.add("mexico")
        if lang:
            terminos_e.add(_norm(_traducir_geo(estado, lang)))
        terminos_e = {t for t in terminos_e if len(t) >= 3}
        if terminos_e:
            pat_e = "|".join(re.escape(t) for t in terminos_e)
            m_est = (
                sub["state_name"].apply(_norm).str.contains(pat_e, na=False) |
                sub["county_name"].apply(_norm).str.contains(pat_e, na=False)
            )
            if m_est.any():
                sub = sub[m_est]

    if ciudades_list:
        terminos_c = set()
        for ciu in ciudades_list:
            c_norm = _norm(ciu)
            raiz_c = c_norm.split(" de ")[0].strip()
            terminos_c.update({c_norm, raiz_c})
            if lang:
                terminos_c.add(_norm(_traducir_geo(ciu, lang)))
        terminos_c = {t for t in terminos_c if len(t) >= 3}
        if terminos_c:
            pat_c = "|".join(re.escape(t) for t in terminos_c)
            m_ciu = (
                sub["place_name"].apply(_norm).str.contains(pat_c, na=False) |
                sub["community_name"].apply(_norm).str.contains(pat_c, na=False) |
                sub["county_name"].apply(_norm).str.contains(pat_c, na=False)
            )
            if m_ciu.any():
                sub = sub[m_ciu]

    mapa_zona_cps = {}
    mapa_cp_etiqueta = {}
    for cp, grupo in sub.groupby("postal_code", sort=True):
        zonas = set()
        for col in ["place_name", "community_name", "county_name"]:
            if col in grupo.columns:
                for val in grupo[col].dropna().astype(str):
                    val_c = val.strip()
                    if val_c and val_c.lower() != "nan":
                        zonas.add(val_c)
        zonas_ord = sorted(zonas)
        primer_lugar = ""
        lugares_place = [x.strip() for x in grupo["place_name"].dropna().astype(str) if x.strip() and x.strip().lower() != "nan"]
        if lugares_place:
            primer_lugar = lugares_place[0]
        elif zonas_ord:
            primer_lugar = zonas_ord[0]
        etiqueta_cp = f"{cp} - {primer_lugar}" if primer_lugar else cp
        mapa_cp_etiqueta[cp] = etiqueta_cp

        for z in zonas_ord:
            mapa_zona_cps.setdefault(z, set()).add(etiqueta_cp)

    return mapa_zona_cps, mapa_cp_etiqueta
# FIN BLOQUE 1 (PARTE 1B - 1)
# BLOQUE 1 (PARTE 1B - 2)
def selector_ubicacion(prefijo):
    c1, c2, c3, c4, c5 = st.columns([1.15, 1.1, 1.3, 1.2, 1.2])
    lista_p = list(MAPA_PAISES.keys())
    modo_p = c1.radio("1. País", ["1 solo", "Varios países"], horizontal=True, key=f"{prefijo}_modo_pais")
    paises_elegidos = []
    if modo_p == "1 solo":
        p_sel = c1.selectbox("País:", ["🌐 Todos / No especificar"] + lista_p, index=0, label_visibility="collapsed", key=f"{prefijo}_pais")
        if p_sel != "🌐 Todos / No especificar":
            paises_elegidos = [p_sel]
    else:
        exp_p_key = f"{prefijo}_exp_pais"
        if exp_p_key not in st.session_state:
            st.session_state[exp_p_key] = True
        paises_prev = [p_it for idx_p, p_it in enumerate(lista_p) if st.session_state.get(f"{prefijo}_pchk_{idx_p}", False)]
        c1.text_input("Países:", value=f"{len(paises_prev)} países" if paises_prev else "", placeholder="", disabled=True, label_visibility="collapsed", key=f"{prefijo}_pais_cnt")
        with st.expander(f"🌍 Marcar Países a comparar ({len(lista_p)} disponibles)", expanded=st.session_state[exp_p_key]):
            bp1, bp2 = st.columns(2)
            if bp1.button("✅ OK / Listo (Cerrar países)", key=f"{prefijo}_ok_p1", type="primary", use_container_width=True):
                st.session_state[exp_p_key] = False
                st.rerun()
            if bp2.button("🧹 Limpiar países", key=f"{prefijo}_clr_p1", use_container_width=True):
                for idx_p in range(len(lista_p)):
                    st.session_state[f"{prefijo}_pchk_{idx_p}"] = False
                st.rerun()
            cols_p = st.columns(4)
            for idx_p, p_it in enumerate(lista_p):
                if cols_p[idx_p % 4].checkbox(p_it, key=f"{prefijo}_pchk_{idx_p}"):
                    paises_elegidos.append(p_it)
            if st.button("✅ OK / Listo", key=f"{prefijo}_ok_p2", type="primary"):
                st.session_state[exp_p_key] = False
                st.rerun()
        if paises_elegidos:
            st.success(f"🌍 **Países elegidos ({len(paises_elegidos)}):** {', '.join(paises_elegidos)}")

    e_sel = ""
    ciudades_elegidas, zonas_elegidas, cps_elegidos = [], [], []
    lista_c = []
    mapa_zona_cps, mapa_cp_etiqueta = {}, {}

    if len(paises_elegidos) == 1 and paises_elegidos[0] in MAPA_PAISES:
        p_unico = paises_elegidos[0]
        iso_p = MAPA_PAISES[p_unico]
        mapa_e = obtener_estados(iso_p)
        if mapa_e:
            e_sel = c2.selectbox("2. Estado / Provincia", ["Todos"] + list(mapa_e.keys()), key=f"{prefijo}_est")
            if e_sel != "Todos":
                lista_c = obtener_municipios_estado(iso_p, e_sel, mapa_e[e_sel])
                if not lista_c:
                    c_txt = c3.text_input("3. Ciudad / Municipio", placeholder="", key=f"{prefijo}_ciu_t")
                    if c_txt.strip(): ciudades_elegidas = [c_txt.strip()]
            else:
                c_txt = c3.text_input("3. Ciudad / Municipio", placeholder="", key=f"{prefijo}_ciu_t2")
                if c_txt.strip(): ciudades_elegidas = [c_txt.strip()]
        else:
            e_sel = c2.text_input("2. Estado / Provincia", placeholder="", key=f"{prefijo}_est_t")
            lista_c = obtener_municipios_estado(iso_p, e_sel, "")
            if not lista_c:
                c_txt = c3.text_input("3. Ciudad / Municipio", placeholder="", key=f"{prefijo}_ciu_t3")
                if c_txt.strip(): ciudades_elegidas = [c_txt.strip()]

        if lista_c:
            modo_c = c3.radio("3. Ciudad / Municipio", ["1 solo", "Varios / Todos"], horizontal=True, key=f"{prefijo}_modo_ciu")
            if modo_c == "1 solo":
                ciu_unica = c3.selectbox("Elige 1:", [""] + lista_c, index=0, label_visibility="collapsed", key=f"{prefijo}_ciu_1")
                if ciu_unica: ciudades_elegidas = [ciu_unica]
            else:
                exp_key = f"{prefijo}_exp_mun"
                if exp_key not in st.session_state: st.session_state[exp_key] = True
                marcados_prev = [m_it for idx_m, m_it in enumerate(lista_c) if st.session_state.get(f"{prefijo}_mchk_{idx_m}", False)]
                c3.text_input("Seleccionados:", value=f"{len(marcados_prev)} elegidos" if marcados_prev else "", placeholder="", disabled=True, label_visibility="collapsed", key=f"{prefijo}_ciu_cnt")
                with st.expander(f"☑️ Marcar casillas en {e_sel or p_unico} ({len(lista_c)} disponibles)", expanded=st.session_state[exp_key]):
                    b_top1, b_top2, b_top3 = st.columns([1.2, 1.0, 1.0])
                    if b_top1.button("✅ OK / Listo (Cerrar)", key=f"{prefijo}_ok_mun1", type="primary", use_container_width=True):
                        st.session_state[exp_key] = False; st.rerun()
                    if b_top2.button("☑️ Todos", key=f"{prefijo}_all_mun", use_container_width=True):
                        for idx_m in range(len(lista_c)): st.session_state[f"{prefijo}_mchk_{idx_m}"] = True
                        st.rerun()
                    if b_top3.button("🧹 Limpiar", key=f"{prefijo}_clr_mun", use_container_width=True):
                        for idx_m in range(len(lista_c)): st.session_state[f"{prefijo}_mchk_{idx_m}"] = False
                        st.rerun()
                    cols_m = st.columns(4)
                    ciudades_elegidas = [m_it for idx_m, m_it in enumerate(lista_c) if cols_m[idx_m % 4].checkbox(m_it, key=f"{prefijo}_mchk_{idx_m}")]
                    if st.button("✅ OK / Listo", key=f"{prefijo}_ok_mun2", type="primary"):
                        st.session_state[exp_key] = False; st.rerun()
            if ciudades_elegidas:
                st.success(f"📍 **Municipios / Ciudades elegidos ({len(ciudades_elegidas)}):** {', '.join(ciudades_elegidas)}")

        est_buscar = "" if e_sel == "Todos" else e_sel
        mapa_zona_cps, mapa_cp_etiqueta = obtener_datos_postales_mundo(iso_p, est_buscar, ciudades_elegidas)
    else:
        e_sel = c2.text_input("2. Estado / Provincia", placeholder="", key=f"{prefijo}_est_v")
        c_txt = c3.text_input("3. Ciudad / Municipio", placeholder="", key=f"{prefijo}_ciu_v")
        if c_txt.strip(): ciudades_elegidas = [c_txt.strip()]

    zonas_disponibles = sorted(list(mapa_zona_cps.keys())) if mapa_zona_cps else []
    z_manual = ""
    if zonas_disponibles:
        zonas_elegidas = c4.multiselect("4. Colonia / Zona", zonas_disponibles + ["✍️ Escribir zona manual..."], placeholder="", key=f"{prefijo}_zon_ms")
        if "✍️ Escribir zona manual..." in zonas_elegidas:
            zonas_elegidas = [z for z in zonas_elegidas if z != "✍️ Escribir zona manual..."]
            z_manual = c4.text_input("Zona manual:", placeholder="", key=f"{prefijo}_zon_man")
    else:
        z_manual = c4.text_input("4. Colonia / Zona", placeholder="", key=f"{prefijo}_zon")
    if z_manual.strip(): zonas_elegidas.append(z_manual.strip())

    cps_disponibles = sorted(list({cp for z_k in zonas_elegidas for cp in mapa_zona_cps.get(z_k, [])})) if (mapa_zona_cps and zonas_elegidas) else (sorted(list(mapa_cp_etiqueta.values())) if mapa_zona_cps else [])
    if cps_disponibles:
        cps_elegidos = c5.multiselect("5. Código Postal", cps_disponibles, placeholder="", key=f"{prefijo}_cp_ms")
    else:
        cp_txt = c5.text_input("5. Código Postal", placeholder="", key=f"{prefijo}_cp_t")
        if cp_txt.strip(): cps_elegidos = [cp_txt.strip()]

    cps_limpios = [x.split(" - ")[0].strip() for x in cps_elegidos if x.strip()]
    ciu_final = ciudades_elegidas[0] if len(ciudades_elegidas) == 1 else ("(" + " OR ".join([f'"{c.split(" de ")[0].strip()}"' for c in ciudades_elegidas]) + ")" if len(ciudades_elegidas) > 1 else "")
    cp_final = f"CP {cps_limpios[0]}" if len(cps_limpios) == 1 else ("(" + " OR ".join([f"CP {c}" for c in cps_limpios]) + ")" if len(cps_limpios) > 1 else "")
    z_final = zonas_elegidas[0] if len(zonas_elegidas) == 1 else ("(" + " OR ".join([f'"{z}"' for z in zonas_elegidas]) + ")" if len(zonas_elegidas) > 1 else "")
    pais_ret = " | ".join(paises_elegidos) if paises_elegidos else ""
    return pais_ret, ("" if e_sel == "Todos" else e_sel), ciu_final, f"{cp_final} {z_final}".strip()
# FIN BLOQUE 1 (PARTE 1B - 2)
# FIN PARTE 1B
# BLOQUE 1 (PARTE 1C - A)
def selector_filtros_inmueble(prefijo, pais_sel=""):
    with st.expander("🎛️ Más filtros inmobiliarios (Opcionales — solo se aplica lo que llenes)", expanded=False):
        st.markdown("#### 🏠 Datos Principales y Distribución")
        c1, c2, c3, c4, c5 = st.columns([1.1, 1.2, 0.9, 1.0, 1.0])
        operacion = c1.selectbox("Operación", ["Cualquiera", "Venta", "Renta", "Traspaso", "Remate"], key=f"{prefijo}_op")
        tipo_inm = c2.selectbox("Tipo de Inmueble", ["Cualquiera", "Casa", "Casa en condominio", "Departamento", "Terreno", "Bodega comercial", "Bodega industrial", "Nave industrial", "Local comercial", "Oficina", "Edificio", "Rancho", "Quinta"], key=f"{prefijo}_tipo")
        moneda = c3.selectbox("Moneda", ["Cualquiera", "MXN", "USD", "EUR", "GBP", "CAD", "JPY", "CHF", "RUB", "ZAR"], key=f"{prefijo}_mon")
        precio_min = c4.text_input("Precio Desde", placeholder="Mínimo", key=f"{prefijo}_pmin")
        precio_max = c5.text_input("Precio Hasta", placeholder="Máximo", key=f"{prefijo}_pmax")

        d1, d2, d3, d4, d5 = st.columns([1.3, 1.0, 1.0, 1.0, 1.0])
        busq_gral = d1.text_input("Búsqueda general / ID / Título", placeholder="Ingresa palabra clave...", key=f"{prefijo}_bgral")
        recamaras = d2.selectbox("Recámaras", ["Cualquiera", "Estudio", "1", "2", "3", "4+"], key=f"{prefijo}_rec")
        banos = d3.selectbox("Baños", ["Cualquiera", "1", "2", "3", "4", "5+"], key=f"{prefijo}_ban")
        estac = d4.selectbox("Estacionamientos", ["Cualquiera", "1", "2", "3", "4", "5+"], key=f"{prefijo}_estac")
        amueblado = d5.selectbox("Amueblado", ["Cualquiera", "Sí", "No"], key=f"{prefijo}_amueb")

        m1, m2, m3, m4, m5 = st.columns([1.0, 1.0, 1.0, 1.0, 1.2])
        const_desde = m1.text_input("Construcción Desde (m²)", placeholder="Desde m²", key=f"{prefijo}_cdes")
        const_hasta = m2.text_input("Construcción Hasta (m²)", placeholder="Hasta m²", key=f"{prefijo}_chas")
        terr_desde = m3.text_input("Terreno Desde (m²)", placeholder="Desde m²", key=f"{prefijo}_tdes")
        terr_hasta = m4.text_input("Terreno Hasta (m²)", placeholder="Hasta m²", key=f"{prefijo}_thas")
        antiguedad = m5.selectbox("Antigüedad", ["Cualquiera", "A estrenar / Nueva", "Hasta 5 años", "5 a 10 años", "10 a 20 años", "Más de 20 años", "En construcción"], key=f"{prefijo}_ant")

        st.divider()
        st.markdown("#### ✨ Características y Amenidades (Casillas individuales)")
        lista_car = ["Alberca", "Balcón", "Elevador", "Mascotas permitidas", "Patio", "Roof garden",
                     "Jardín", "Terraza", "Vigilancia / Seguridad", "Cuarto de servicio", "Bodega", "Aire acondicionado"]
        cols_car = st.columns(4)
        caracteristicas = [item for idx, item in enumerate(lista_car) if cols_car[idx % 4].checkbox(item, key=f"{prefijo}_car_{idx}")]

        st.divider()
        st.markdown("#### 💳 Opciones de financiamiento (Casillas individuales)")
        es_mexico = _norm(pais_sel) in ["mexico", "mx"]
        opc_fin = (
            ["Créditos bancarios", "FOVISSSTE", "INFONAVIT / COFINAVIT", "ISSFAM / Banjercito", "PEMEX", "Recursos propios / Contado"]
            if es_mexico else
            ["Créditos bancarios / Hipoteca", "Recursos propios / Contado"]
        )
        cols_fin = st.columns(3)
        financiamiento = [item for idx, item in enumerate(opc_fin) if cols_fin[idx % 3].checkbox(item, key=f"{prefijo}_fin_{idx}")]
# FIN BLOQUE 1 (PARTE 1C - A)
# BLOQUE 1 (PARTE 1C - B)
        st.divider()
        st.markdown("#### 📢 Detalles del anuncio")
        a1, a2, a3, a4, a5 = st.columns([1.0, 1.0, 1.2, 1.0, 1.0])
        solo_img = a1.selectbox("Solo con imágenes", ["Cualquiera", "Sí", "No"], key=f"{prefijo}_simg")
        tour_virt = a2.selectbox("Tour virtual", ["Cualquiera", "Sí", "No"], key=f"{prefijo}_tvirt")
        estatus = a3.selectbox("Estatus", ["Cualquiera", "Publicadas", "Incluir cerradas", "Solo cerradas"], key=f"{prefijo}_estat")
        fecha_desde = a4.date_input("Publicado Desde", value=None, key=f"{prefijo}_fdes")
        fecha_hasta = a5.date_input("Publicado Hasta", value=None, key=f"{prefijo}_fhas")

        st.divider()
        st.markdown("#### 🤝 Detalles de la Bolsa Inmobiliaria")
        b1, b2, b3, b4, b5 = st.columns([1.0, 0.9, 1.1, 1.1, 1.3])
        comision = b1.selectbox("Comisión", ["Cualquiera", "Compartida", "Comparte 50%"], key=f"{prefijo}_comis")
        exclusiva = b2.selectbox("Exclusiva", ["Cualquiera", "Sí", "No"], key=f"{prefijo}_excl")
        publicado_por = b3.selectbox("Publicado por", ["Cualquiera", "Mis colaboradores"], key=f"{prefijo}_pubpor")
        grupo = b4.text_input("Grupo / Red", placeholder="Cualquiera...", key=f"{prefijo}_grupo")
        inmobiliaria = b5.text_input("Inmobiliaria", placeholder="Nombre de inmobiliaria...", key=f"{prefijo}_inmob")

    filtros, q = {}, []
    if operacion != "Cualquiera": filtros["operacion"] = operacion; q.append(operacion)
    if tipo_inm != "Cualquiera": filtros["tipo"] = tipo_inm; q.append(tipo_inm)
    if moneda != "Cualquiera": filtros["moneda"] = moneda
    if precio_min.strip(): filtros["precio_desde"] = precio_min.strip()
    if precio_max.strip():
        filtros["precio_hasta"] = precio_max.strip()
        q.append(f"hasta {precio_max.strip()} {moneda if moneda != 'Cualquiera' else ''}".strip())
    if busq_gral.strip(): filtros["busqueda_general"] = busq_gral.strip(); q.append(busq_gral.strip())
    if recamaras != "Cualquiera": filtros["recamaras"] = recamaras; q.append("Estudio" if recamaras == "Estudio" else f"{recamaras} recamaras")
    if banos != "Cualquiera": filtros["banos"] = banos; q.append(f"{banos} banos")
    if estac != "Cualquiera": filtros["estacionamientos"] = estac; q.append(f"{estac} estacionamientos")
    if amueblado != "Cualquiera":
        filtros["amueblado"] = amueblado
        q.append("amueblado" if amueblado == "Sí" else "sin amueblar")
    if const_desde.strip(): filtros["construccion_desde"] = const_desde.strip()
    if const_hasta.strip(): filtros["construccion_hasta"] = const_hasta.strip(); q.append(f"{const_hasta.strip()} m2 construccion")
    if terr_desde.strip(): filtros["terreno_desde"] = terr_desde.strip()
    if terr_hasta.strip(): filtros["terreno_hasta"] = terr_hasta.strip(); q.append(f"{terr_hasta.strip()} m2 terreno")
    if antiguedad != "Cualquiera": filtros["antiguedad"] = antiguedad; q.append(antiguedad)
    if caracteristicas: filtros["caracteristicas"] = caracteristicas; q.extend(caracteristicas)
    if financiamiento: filtros["financiamiento"] = financiamiento; q.extend(financiamiento)
    if solo_img != "Cualquiera": filtros["solo_imagenes"] = solo_img
    if tour_virt != "Cualquiera":
        filtros["tour_virtual"] = tour_virt
        if tour_virt == "Sí": q.append("tour virtual 360")
    if estatus != "Cualquiera":
        filtros["estatus"] = estatus
        if estatus == "Solo cerradas": q.append("vendida")
    if fecha_desde: filtros["fecha_desde"] = str(fecha_desde)
    if fecha_hasta: filtros["fecha_hasta"] = str(fecha_hasta)
    if comision != "Cualquiera": filtros["comision"] = comision
    if exclusiva != "Cualquiera": filtros["exclusiva"] = exclusiva
    if publicado_por != "Cualquiera": filtros["publicado_por"] = publicado_por
    if grupo.strip(): filtros["grupo"] = grupo.strip(); q.append(grupo.strip())
    if inmobiliaria.strip(): filtros["inmobiliaria"] = inmobiliaria.strip(); q.append(inmobiliaria.strip())

    return filtros, " ".join(q).strip()

IDIOMAS_PRINCIPALES = {
    "🇪🇸 Español": ("es", "Español"),
    "🇺🇸 English (Inglés)": ("en", "Inglés"),
    "🇩🇪 Deutsch (Alemán)": ("de", "Alemán"),
    "🇫🇷 Français (Francés)": ("fr", "Francés"),
    "🇷🇺 Русский (Ruso)": ("ru", "Ruso"),
    "🇵🇹 Português (Portugués)": ("pt", "Portugués")
}

IDIOMAS_EXTRA = {
    "🌐 Usar idioma principal de arriba": None,
    "🇨🇳 Chino": "zh-CN", "🇯🇵 Japonés": "ja", "🇮🇹 Italiano": "it",
    "🇭🇺 Húngaro": "hu", "🇬🇷 Griego": "el", "🇨🇿 Checo": "cs",
    "🇸🇰 Eslovaco": "sk", "🇵🇱 Polaco": "pl", "🇭🇷 Croata": "hr",
    "🇷🇸 Serbio": "sr", "🇸🇦 Árabe": "ar"
}

def traducir(texto, destino="es"):
    if not texto or not str(texto).strip(): return texto
    try: return GoogleTranslator(source="auto", target=destino).translate(str(texto))
    except: return texto

def cargar():
    datos = {"serpapi": "", "imgbb": "", "brave": "", "mi_nombre": "", "mi_cel": "", "pass_config": ""}
    try:
        for k in datos:
            if k in st.secrets:
                datos[k] = str(st.secrets[k])
    except Exception:
        pass
    if os.path.exists(CFG):
        try:
            loc = json.load(open(CFG, "r", encoding="utf-8"))
            for k in datos:
                if loc.get(k):
                    datos[k] = loc[k]
        except Exception:
            pass
    return datos

def saldo(k):
    try:
        r = requests.get("https://serpapi." + "com/account", params={"api_key": k}, timeout=5)
        if r.status_code == 200:
            d = r.json()
            return d.get("total_searches_left", 0), d.get("this_month_usage", 0), d.get("searches_per_month", 250)
    except: pass
    return None

cfg = cargar()

col_id1, col_id2 = st.columns([2.2, 1.3])
idioma_top = col_id1.radio(
    "🌐 Idioma (Interfaz, Búsqueda y Respuestas):",
    list(IDIOMAS_PRINCIPALES.keys()),
    index=0,
    horizontal=True,
    key="radio_idioma_top"
)
cod_top, nom_ui_top = IDIOMAS_PRINCIPALES[idioma_top]
st.session_state["idioma_sel"] = nom_ui_top

with st.sidebar:
    if os.path.exists(LOGO):
        st.image(LOGO, use_container_width=True)
    s_key = cfg.get("serpapi", "")
    i_key = cfg.get("imgbb", "")
    b_key = cfg.get("brave", "")
    mi_nom = cfg.get("mi_nombre", "")
    mi_cel = cfg.get("mi_cel", "")
    clave_maestra = cfg.get("pass_config", "")

    with st.expander("🔒 Configuración y Llaves (Protegido)", expanded=False):
        desbloqueado = True
        if clave_maestra:
            pwd_ingresada = st.text_input("🔑 Contraseña de acceso:", type="password", key="pwd_cfg_lock")
            desbloqueado = (pwd_ingresada == clave_maestra)
            if pwd_ingresada and not desbloqueado:
                st.error("❌ Contraseña incorrecta")
        if desbloqueado:
            s_key = st.text_input("🔑 Llave SerpApi", value=s_key, type="password")
            i_key = st.text_input("🖼️ Llave ImgBB (Fotos)", value=i_key, type="password")
            b_key = st.text_input("🦁 Llave Brave Search (Opcional)", value=b_key, type="password")
            mi_nom = st.text_input("👤 Tu Nombre / Firma", value=mi_nom)
            mi_cel = st.text_input("📱 Tu Teléfono / Celular", value=mi_cel)
            logo_up = st.file_uploader("🏢 Subir / Cambiar Logo", type=["png", "jpg", "jpeg"])
            if logo_up:
                with open(LOGO, "wb") as f_l:
                    f_l.write(logo_up.getvalue())
                st.success("✅ Logo actualizado")
            if st.button("💾 Guardar Configuración", use_container_width=True):
                json.dump({"serpapi": s_key, "imgbb": i_key, "brave": b_key, "mi_nombre": mi_nom, "mi_cel": mi_cel, "pass_config": clave_maestra}, open(CFG, "w", encoding="utf-8"), indent=2)
                st.success("✅ Configuración guardada")
        else:
            st.info("🔐 Ingresa tu contraseña arriba para ver o editar tus llaves.")

    if s_key:
        info_s = saldo(s_key)
        if info_s:
            st.info(f"📊 **Créditos SerpApi:** `{info_s[0]}` libres / `{info_s[2]}` mes")
    idioma_extra_sel = st.selectbox("🌍 Otros idiomas de resultados (Opcional):", list(IDIOMAS_EXTRA.keys()), index=0, key="sel_idioma_extra")

cod_idioma = IDIOMAS_EXTRA[idioma_extra_sel] or cod_top

tab1, tab2, tab3 = st.tabs([
    _ui("tab1", "🔍 Universal Finder: Buscador Visual & OSINT (14 Motores)"),
    _ui("tab2", "📊 Real Estate & Market Study: Comparativo & Word"),
    "🧭 Buscador Internacional Clásico & Openverse"
])
# FIN BLOQUE 1 (PARTE 1C - B)
# FIN BLOQUE 1
# BLOQUE 2 (PARTE 1)
with tab1:
    st.subheader(_ui("tab1", "🔍 Universal Finder: Buscador Visual & OSINT (14 Motores)"))

    if st.session_state.get("limpiar_tab1_flag", False):
        for k_ss in list(st.session_state.keys()):
            if k_ss.startswith(("osint_", "pf_", "mf_", "vf_", "of_", "sf_", "tab1_new_", "up_tab1", "rec_chk_", "rx_", "ry_", "url_extra_", "tienda_chk_")) or k_ss in ["q_in_tab1", "q_free_tab1", "desc_tab1_new", "res_tab1_cache", "perf_tab1_cache", "obj_tab1_cache", "urls_extra_activas", "mostrar_urls_extra", "mostrar_alias_box"]:
                del st.session_state[k_ss]
        st.session_state["limpiar_tab1_flag"] = False

    nb1, nb2 = st.columns(2)
    if nb1.button(_ui("keep_btn", "➕ Mismos datos + agregar más información"), use_container_width=True, key="btn_mismos_datos"):
        st.info("✍️ Tus datos actuales siguen intactos abajo. Agrega la información o fotos adicionales y presiona **🚀 Ejecutar Búsqueda**.")
    if nb2.button(_ui("clear_btn", "🧹 Nueva búsqueda (Limpiar todo)"), use_container_width=True, key="btn_nueva_busq"):
        st.session_state["limpiar_tab1_flag"] = True
        st.rerun()

    c_cat, c_q = st.columns([1.2, 2.5])
    cat = c_cat.selectbox(_ui("cat_lbl", "Categoría:"), [
        "🌐 General / Todo",
        "👤 Personas / Perfiles",
        "🐾 Mascotas / Animales",
        "🏠 Inmuebles / Propiedades",
        "🚗 Vehículos / Piezas",
        "📦 Productos / Objetos",
        "🛠️ Servicios, Oficios y Profesionistas",
        "📄 Documentos / PDFs"
    ], key="osint_cat_sel")
    q_in = c_q.text_input(_ui("quick_lbl", "🔎 Búsqueda rápida (sin usar los filtros — Opcional)"), placeholder="", key="q_in_tab1")

    q_free = st.text_input(_ui("free_lbl", "✨ Buscar algo que no está en las opciones / Características libres (Opcional)"), placeholder="", key="q_free_tab1")

    if "mostrar_urls_extra" not in st.session_state:
        st.session_state["mostrar_urls_extra"] = False
    if "urls_extra_activas" not in st.session_state:
        st.session_state["urls_extra_activas"] = []

    if st.checkbox(_ui("urls_btn", "🔗 Anexa URLs / Pon URLs donde quieras buscar también (Hasta 10)"), value=st.session_state["mostrar_urls_extra"], key="chk_toggle_urls_extra"):
        st.session_state["mostrar_urls_extra"] = True
    else:
        st.session_state["mostrar_urls_extra"] = False

    if st.session_state["mostrar_urls_extra"]:
        with st.container(border=True):
            st.caption("Pega hasta 10 URLs completas de cualquier tienda o portal de México o del mundo (el sistema extrae el dominio limpio automáticamente):")
            u_c1, u_c2 = st.columns(2)
            raw_urls_tmp = []
            for idx_u in range(1, 11):
                col_u = u_c1 if idx_u <= 5 else u_c2
                u_val = col_u.text_input(f"URL / Sitio extra {idx_u}", placeholder="", key=f"url_extra_{idx_u}")
                if u_val.strip():
                    raw_urls_tmp.append(u_val.strip())
            ub1, ub2, ub3 = st.columns(3)
            if ub1.button("✅ Listo / Aplicar ligas", use_container_width=True, key="btn_urls_listo"):
                doms_limpios = []
                for ru in raw_urls_tmp:
                    ru_norm = ru if ru.startswith(("http://", "https://")) else f"https://{ru}"
                    netloc = urlparse(ru_norm).netloc.lower().replace("www.", "").strip()
                    if netloc and "." in netloc and netloc not in doms_limpios:
                        doms_limpios.append(netloc)
                st.session_state["urls_extra_activas"] = doms_limpios
                st.success(f"✅ {len(doms_limpios)} sitio(s) personalizado(s) listo(s) para buscar.")
            if ub2.button("🧹 Borrar ligas", use_container_width=True, key="btn_urls_borrar"):
                for idx_u in range(1, 11):
                    st.session_state[f"url_extra_{idx_u}"] = ""
                st.session_state["urls_extra_activas"] = []
                st.rerun()
            if ub3.button("✖️ Cerrar / Ocultar lista", use_container_width=True, key="btn_urls_cerrar"):
                st.session_state["mostrar_urls_extra"] = False
                st.rerun()

    if st.session_state.get("urls_extra_activas"):
        st.caption(f"🔗 Sitios personalizados activos ({len(st.session_state['urls_extra_activas'])}): " + ", ".join(st.session_state["urls_extra_activas"]))

    pc1, pc2 = st.columns(2)
    p_tel = pc1.text_input("📱 Teléfono / Celular / WhatsApp (Opcional)", placeholder="", key="osint_p_tel")
    p_correo = pc2.text_input("📧 Correo electrónico (Opcional)", placeholder="", key="osint_p_correo")

    # ==================== FICHA DEDICADA PARA PERSONAS / PERFILES ====================
    p_nom, p_apat, p_amat, p_emp = "", "", "", ""
    p_esc, p_plantel_esc, p_prof, p_sucursal_emp = "", "", "", ""
    p_alias_list, redes_sel = [], []
    if cat == "👤 Personas / Perfiles":
        with st.container(border=True):
            st.markdown("#### 👤 Ficha de Búsqueda de Persona (Rastreo Indexado sin entrar a redes)")
            pn1, pn2, pn3 = st.columns(3)
            p_nom = pn1.text_input("Nombre(s)", placeholder="", key="osint_p_nom")
            p_apat = pn2.text_input("Apellido Paterno", placeholder="", key="osint_p_apat")
            p_amat = pn3.text_input("Apellido Materno", placeholder="", key="osint_p_amat")

            pe1, pe2, pe3 = st.columns(3)
            p_esc = pe1.text_input("Escuela / Universidad (Opcional)", placeholder="", key="osint_p_esc")
            p_plantel_esc = pe2.text_input("Plantel / Campus Escolar (Opcional)", placeholder="", key="osint_p_plantel_esc")
            p_prof = pe3.text_input("Profesión / Carrera / Qué estudió (Opcional)", placeholder="", key="osint_p_prof")

            pw1, pw2 = st.columns(2)
            p_emp = pw1.text_input("Empresa / Lugar de Trabajo (Opcional)", placeholder="", key="osint_p_emp")
            p_sucursal_emp = pw2.text_input("Sucursal / Matriz / Planta / Área (Opcional)", placeholder="", key="osint_p_sucursal_emp")

            if "mostrar_alias_box" not in st.session_state:
                st.session_state["mostrar_alias_box"] = False
            if st.checkbox("🏷️ Alias, Apodos o @Usuarios conocidos (Hasta 7 — activar si se requiere)", value=st.session_state["mostrar_alias_box"], key="chk_toggle_alias"):
                st.session_state["mostrar_alias_box"] = True
            else:
                st.session_state["mostrar_alias_box"] = False

            if st.session_state["mostrar_alias_box"]:
                with st.container(border=True):
                    st.caption("**Alias, Apodos o @Usuarios conocidos (Hasta 7 — llena solo los que tengas):**")
                    for idx_a in range(1, 8):
                        st.text_input(f"Alias / Apodo / @Usuario {idx_a}", placeholder="", key=f"osint_al{idx_a}")
                    ab1, ab2 = st.columns(2)
                    if ab1.button("🧹 Limpiar", use_container_width=True, key="btn_alias_limpiar"):
                        for idx_a in range(1, 8):
                            st.session_state[f"osint_al{idx_a}"] = ""
                        st.rerun()
                    if ab2.button("✅ OK", type="primary", use_container_width=True, key="btn_alias_ok"):
                        st.session_state["mostrar_alias_box"] = False
                        st.rerun()

            for idx_a in range(1, 8):
                a_val = st.session_state.get(f"osint_al{idx_a}", "")
                if a_val.strip():
                    p_alias_list.append(a_val.strip())

            st.caption("**Redes Sociales a rastrear en índices públicos (Casillas individuales):**")
            r_cols = st.columns(6)
            mapa_redes_osint = [
                ("Instagram", "instagram.com", True),
                ("Facebook", "facebook.com", True),
                ("LinkedIn", "linkedin.com", True),
                ("TikTok", "tiktok.com", False),
                ("X / Twitter", "x.com", False),
                ("YouTube", "youtube.com", False)
            ]
            for idx_r, (r_nom, r_dom, r_def) in enumerate(mapa_redes_osint):
                if r_cols[idx_r].checkbox(r_nom, value=r_def, key=f"osint_red_{idx_r}"):
                    redes_sel.append((r_nom, r_dom))
# FIN BLOQUE 2 (PARTE 1)
 # BLOQUE 2 (PARTE 2)
    # ==================== MENÚ DESPLEGABLE ADAPTATIVO DE CARACTERÍSTICAS ====================
    desc_atributos = []
    if cat == "👤 Personas / Perfiles":
        with st.expander("🧬 Descripción Física y Rasgos de la Persona (Opcional — solo se usa lo que elijas)", expanded=False):
            f1, f2, f3, f4 = st.columns(4)
            p_gen = f1.selectbox("Género / Grupo", ["No especificar", "Mujer", "Hombre", "Niña / Niño", "Adulto mayor"], key="pf_gen")
            p_edad = f2.selectbox("Edad aproximada", ["No especificar", "18 a 25 años", "26 a 35 años", "36 a 45 años", "46 a 60 años", "Más de 60 años"], key="pf_edad")
            p_ojos = f3.selectbox("Color de ojos", ["No especificar", "Ojos negros", "Ojos café oscuro", "Ojos café claro / miel", "Ojos verdes", "Ojos azules", "Ojos grises"], key="pf_ojos")
            p_tez = f4.selectbox("Tono de piel / Tez", ["No especificar", "Tez blanca / clara", "Tez apiñonada / trigueña", "Tez morena clara", "Tez morena oscura", "Tez negra / afrodescendiente", "Tez asiática"], key="pf_tez")

            f5, f6, f7, f8 = st.columns(4)
            p_cab_col = f5.selectbox("Color de cabello", ["No especificar", "Cabello negro", "Cabello castaño oscuro", "Cabello castaño claro", "Cabello rubio", "Cabello pelirrojo", "Cabello canoso / blanco", "Cabello teñido / fantasía"], key="pf_ccol")
            p_cab_tip = f6.selectbox("Tipo de cabello", ["No especificar", "Cabello lacio", "Cabello ondulado", "Cabello rizado / chino", "Cabello afro", "Calvo / rapado"], key="pf_ctip")
            p_cab_lar = f7.selectbox("Largo de cabello", ["No especificar", "Cabello corto", "Cabello mediano", "Cabello largo"], key="pf_clar")
            p_barba = f8.selectbox("Vello facial", ["No especificar", "Sin barba", "Con barba corta", "Con barba larga", "Con bigote", "Barba de candado"], key="pf_barba")

            f9, f10, f11 = st.columns(3)
            p_comp = f9.selectbox("Complexión", ["No especificar", "Complexión delgada", "Complexión atlética", "Complexión media", "Complexión robusta / corpulenta"], key="pf_comp")
            p_est = f10.selectbox("Estatura aproximada", ["No especificar", "Estatura baja", "Estatura media", "Estatura alta"], key="pf_est")
            p_senas = f11.selectbox("Señas visibles", ["No especificar", "Usa lentes", "Tatuajes visibles", "Cicatriz visible", "Piercing"], key="pf_senas")

            for val_p in [p_gen, p_edad, p_ojos, p_tez, p_cab_col, p_cab_tip, p_cab_lar, p_barba, p_comp, p_est, p_senas]:
                if val_p != "No especificar":
                    desc_atributos.append(val_p)

    elif cat == "🐾 Mascotas / Animales":
        with st.expander("🐾 Características de la Mascota / Animal Legal (Opcional — si eliges 'Otros', usa las casillas de arriba)", expanded=False):
            m1, m2, m3, m4 = st.columns(4)
            m_esp = m1.selectbox("Especie (Legales / Compañía)", [
                "No especificar",
                "Perro",
                "Gato",
                "Ave ornamental / Canario / Periquito",
                "Ninfa / Agaporni / Cacatúa",
                "Loro / Guacamaya / Tucán (con registro SEMARNAT)",
                "Conejo",
                "Hámster / Jerbo",
                "Cuyo / Cobayo",
                "Hurón",
                "Chinchilla",
                "Erizo africano",
                "Pez ornamental / Acuario",
                "Tortuga terrestre / semiacuática legal",
                "Iguana / Gecko / Dragón barbudo / Camaleón",
                "Serpiente no venenosa (Pitón bola / Maicera)",
                "Caballo / Pony",
                "Cabra / Borrego / Cerdo mini pig",
                "Aves de corral (Gallina, Gallo, Pato, Ganso)",
                "Otros"
            ], key="mf_esp")
            m_raza = m2.text_input("Raza / Variedad exacta (Opcional)", placeholder="", key="mf_raza")
            m_sexo = m3.selectbox("Sexo", ["No especificar", "Macho", "Hembra"], key="mf_sexo")
            m_edad = m4.selectbox("Edad / Etapa", ["No especificar", "Cachorro / Cría", "Joven", "Adulto", "Senior / Mayor"], key="mf_edad")

            m5, m6, m7, m8 = st.columns(4)
            m_tam = m5.selectbox("Tamaño", ["No especificar", "Mini / Toy", "Chico", "Mediano", "Grande", "Gigante"], key="mf_tam")
            m_pel = m6.selectbox("Pelaje / Plumaje / Escamas", ["No especificar", "Pelo corto", "Pelo mediano", "Pelo largo", "Pelo rizado / duro", "Sin pelo", "Plumaje colorido", "Escamas / Caparazón"], key="mf_pel")
            m_col = m7.selectbox("Color principal", ["No especificar", "Negro", "Blanco", "Café / Chocolate", "Dorado / Miel", "Gris / Plata", "Atigrado", "Manchado / Bicolor", "Tricolor", "Verde / Azul / Amarillo / Rojo", "Otros"], key="mf_col")
            m_colr = m8.selectbox("Accesorios / Señas visibles", ["No especificar", "Con collar", "Con placa de identificación", "Con pechera / arnés", "Con anillo en pata (ave)", "Con microchip / tatuaje", "Sin collar / Sin accesorios", "Otros"], key="mf_colr")

            m_mot = st.selectbox("Motivo / Tipo de Búsqueda (Opcional)", ["No especificar", "Mascota extraviada / En busca de dueño", "Adopción", "Compra / Criadero legal autorizado", "Alimento / Accesorios / Veterinaria", "Otros"], key="mf_mot")

            for val_m in [m_esp, m_sexo, m_edad, m_tam, m_pel, m_col, m_colr, m_mot]:
                if val_m not in ["No especificar", "Otros"]:
                    desc_atributos.append(val_m)
            if m_raza.strip():
                desc_atributos.append(m_raza.strip())
# FIN BLOQUE 2 (PARTE 2)
# BLOQUE 2 (PARTE 3A)
    elif cat == "🚗 Vehículos / Piezas":
        st.markdown("#### 🚗 Submenús de Vehículos y Unidades (Marca 1, varias, todas menos 1 o todas en cada grupo)")
        submenus_veh = [
            ("🚗 1. Autos y Ligeros", "v_g1", [
                "Automóvil sedán", "Compacto / Hatchback", "Camioneta SUV", "Pickup / Carga ligera",
                "Coupé / Deportivo", "Convertible / Descapotable", "Minivan / Van de pasajeros", "Van de carga / Panel", "Otros"
            ]),
            ("🏍️ 2. Motos y Recreativos", "v_g2", [
                "Motocicleta", "Motoneta / Scooter", "Cuatrimoto / ATV",
                "UTV / RZR / Side by Side", "Motocarro / Trimoto de carga", "Bicicleta eléctrica / Bicimoto", "Otros"
            ]),
            ("🚛 3. Carga y Camiones", "v_g3", [
                "Camioneta 3.5 toneladas", "Camión Rabón", "Camión Torton", "Tráiler / Tractocamión",
                "Remolque / Caja seca", "Remolque refrigerado / Thermo King", "Camión de plataforma", "Camión o remolque de cama baja (Lowboy)", "Otros"
            ]),
            ("🏗️ 4. Obra, Volteo y Grúas", "v_g4", [
                "Camión de volteo / Tolva", "Camión revolvedora (Hormigonera)", "Camión cisterna (Pipa de agua / combustible)",
                "Camión grúa (con pluma / Hiab)", "Grúa de arrastre / Plataforma de auxilio", "Grúa industrial / Todo terreno", "Dúmper articulado", "Otros"
            ]),
            ("🚌 5. Transporte de Pasajeros", "v_g5", [
                "Autobús / Camión de pasajeros", "Microbús / Urvan / Sprinter", "Otros"
            ]),
            ("⛵ 6. Náutico y Embarcaciones", "v_g6", [
                "Lancha", "Yate", "Moto acuática (Jet Ski)", "Barco / Embarcación", "Velero / Catamarán", "Bote inflable / Kayak", "Otras"
            ]),
            ("🚜 7. Maquinaria Pesada y Agrícola", "v_g7", [
                "Retroexcavadora / Excavadora", "Montacargas", "Tractor agrícola",
                "Bulldozer / Motoconformadora", "Compactadora / Aplanadora", "Maquinaria pesada / Construcción", "Otras"
            ]),
            ("✈️ 8. Aéreo y Refacciones", "v_g8", [
                "Avioneta / Aeronave", "Helicóptero", "Dron industrial / Agrícola", "Refacción / Autoparte", "Otros"
            ])
        ]
        veh_tipos_sel = []
        for idx_g, (titulo_g, pref_g, lista_g) in enumerate(submenus_veh):
            with st.expander(titulo_g, expanded=(idx_g == 0)):
                bg1, bg2, _ = st.columns([1, 1, 3])
                if bg1.button("☑️ Todas", key=f"btn_all_{pref_g}", use_container_width=True):
                    for i_op in range(len(lista_g)):
                        st.session_state[f"vf_{pref_g}_{i_op}"] = True
                    st.rerun()
                if bg2.button("🧹 Limpiar", key=f"btn_clr_{pref_g}", use_container_width=True):
                    for i_op in range(len(lista_g)):
                        st.session_state[f"vf_{pref_g}_{i_op}"] = False
                    st.rerun()
                cols_vg = st.columns(4)
                for i_op, nom_op in enumerate(lista_g):
                    if cols_vg[i_op % 4].checkbox(nom_op, key=f"vf_{pref_g}_{i_op}"):
                        if nom_op not in ["Otros", "Otras"]:
                            veh_tipos_sel.append(nom_op)
        if veh_tipos_sel:
            desc_atributos.extend(veh_tipos_sel)

        with st.expander("⚙️ Especificaciones Técnicas del Vehículo (Opcional — solo se usa lo que elijas)", expanded=False):
            v1, v2, v3, v4 = st.columns(4)
            v_cond = v1.selectbox("Condición", ["No especificar", "Nuevo", "Seminuevo", "Usado", "Para reparar / Siniestrado", "Otros"], key="vf_cond")
            v_anio = v2.text_input("Año / Modelo (Opcional)", placeholder="", key="vf_anio")
            v_km = v3.text_input("Kilometraje / Horas máximo", placeholder="", key="vf_km")
            v_col = v4.selectbox("Color", ["No especificar", "Blanco", "Negro", "Gris / Plata", "Rojo", "Guinda / Vino", "Morado / Violeta", "Azul marino", "Azul claro", "Verde", "Amarillo", "Naranja", "Café / Arena", "Dorado", "Otros"], key="vf_col")

            v5, v6, v7, v8 = st.columns(4)
            v_tra = v5.selectbox("Transmisión", ["No especificar", "Automática", "Estándar / Manual", "CVT / Secuencial", "Hidrostática / Industrial", "Otras"], key="vf_tra")
            v_com = v6.selectbox("Combustible", ["No especificar", "Gasolina", "Diésel", "Híbrido", "Eléctrico", "Gas LP / Natural", "Otros"], key="vf_com")
            v_cil = v7.selectbox("Cilindros / Motor", ["No especificar", "3 cilindros", "4 cilindros", "6 cilindros", "8 cilindros", "10 / 12 cilindros", "Motor eléctrico / Industrial", "Otros"], key="vf_cil")
            v_ptas = v8.selectbox("Puertas / Cabina", ["No especificar", "2 puertas", "3 puertas", "4 puertas", "5 puertas", "Cabina sencilla", "Doble cabina", "Otras"], key="vf_ptas")

            v9, v10, v11 = st.columns(3)
            v_rin = v9.selectbox("Rines", ["No especificar", "Rines deportivos / aluminio", "Rines originales / agencia", "Rines de acero / tapones", "Doble rodado / Carga", "Otros"], key="vf_rin")
            v_tec = v10.selectbox("Techo", ["No especificar", "Con quemacocos", "Techo panorámico", "Convertible / Descapotable", "Techo normal / Toldo alto", "Otros"], key="vf_tec")
            v_int = v11.selectbox("Vestiduras / Interior", ["No especificar", "Asientos de piel / cuero", "Asientos de tela", "Gamuza / Alcántara", "Vinil / Uso rudo", "Otras"], key="vf_int")

            for val_v in [v_cond, v_col, v_tra, v_com, v_cil, v_ptas, v_rin, v_tec, v_int]:
                if val_v not in ["No especificar", "Otros", "Otras"]:
                    desc_atributos.append(val_v)
            if v_anio.strip():
                desc_atributos.append(f"Año {v_anio.strip()}")
            if v_km.strip():
                desc_atributos.append(f"hasta {v_km.strip()} km")
# FIN BLOQUE 2 (PARTE 3A)
# BLOQUE 2 (PARTE 3B-1)
    elif cat == "📦 Productos / Objetos":
        giro_prod = st.selectbox("Giro / Subcategoría del Producto:", [
            "🛒 1. General / Cocina / Hogar / Electrónica / Ropa",
            "🛠️ 2. Herramientas y Equipo de Trabajo",
            "🧱 3. Materiales de Construcción y Acabados",
            "🧵 4. Telas, Textiles y Mercería",
            "🍔 5. Comida, Alimentos, Despensa y Bebidas",
            "📦 6. Otros / No Especificado"
        ], key="of_giro")

        if giro_prod.startswith("🛒"):
            with st.expander("🛒 Constructor de Artículo General / Cocina / Hogar / Electrónica / Ropa", expanded=True):
                g1, g2, g3, g4 = st.columns(4)
                o_fam = g1.selectbox("Familia / Área", ["No especificar", "Cocina y Mesa", "Hogar y Decoración", "Electrónica y Cómputo", "Línea Blanca / Electrodomésticos", "Ropa, Calzado y Accesorios", "Deportes y Aire Libre", "Salud y Cuidado Personal", "Oficina y Papelería", "Industrial / Comercial", "Otras"], key="of_fam")
                o_art = g2.text_input("Artículo / Pieza exacta (Opcional)", placeholder="", key="of_art")
                o_sub = g3.text_input("Subtipo / Variante (Opcional)", placeholder="", key="of_sub")
                o_med = g4.text_input("Medida / Diámetro / Capacidad", placeholder="", key="of_med")

                g5, g6, g7, g8 = st.columns(4)
                o_pres = g5.selectbox("Forma de venta", ["No especificar", "Pieza individual (unidad)", "Par / Juego / Set", "Paquete / Caja", "Docena", "Mayoreo / Lote", "Otras"], key="of_pres")
                o_cond = g6.selectbox("Condición", ["No especificar", "Nuevo", "Usado / Seminuevo", "Reacondicionado", "Vintage / Colección", "Otras"], key="of_cond")
                o_col = g7.selectbox("Color principal", ["No especificar", "Plateado / Cromado", "Dorado", "Negro", "Blanco", "Gris", "Morado / Violeta", "Azul", "Rojo", "Verde", "Amarillo", "Café / Madera", "Transparente", "Multicolor", "Otros"], key="of_col")
                o_aca = g8.selectbox("Acabado / Estilo", ["No especificar", "Liso / Pulido", "Grabado / Labrado", "Mate / Satinado", "Moderno", "Clásico / Rústico", "Otros"], key="of_aca")

                st.caption("**Materiales / Componentes (Marca los que apliquen):**")
                mats_lista = ["Acero inoxidable", "Fierro fundido / Hierro", "Aluminio", "Cobre / Latón", "Teflón / Antiadherente", "Cerámica / Porcelana", "Peltré", "Vidrio / Cristal", "Madera / Bambú", "Plástico / Polímero", "Silicona", "Tela / Piel", "Otros"]
                cols_m = st.columns(4)
                for im, m_nom in enumerate(mats_lista):
                    if cols_m[im % 4].checkbox(m_nom, key=f"of_mat_{im}"):
                        if m_nom not in ["Otros", "Otras"]: desc_atributos.append(m_nom)

                st.caption("**Características específicas extra (Hasta 4 renglones opcionales):**")
                ex1, ex2 = st.columns(2)
                e_1 = ex1.text_input("Característica 1", placeholder="", key="of_ex1")
                e_2 = ex2.text_input("Característica 2", placeholder="", key="of_ex2")
                e_3 = ex1.text_input("Característica 3", placeholder="", key="of_ex3")
                e_4 = ex2.text_input("Característica 4", placeholder="", key="of_ex4")
                for v_g in [o_fam, o_pres, o_cond, o_col, o_aca]:
                    if v_g not in ["No especificar", "Otros", "Otras"]: desc_atributos.append(v_g)
                for t_g in [o_art, o_sub, o_med, e_1, e_2, e_3, e_4]:
                    if t_g.strip(): desc_atributos.append(t_g.strip())

        elif giro_prod.startswith("🛠️"):
            with st.expander("🛠️ Especificaciones de Herramientas y Equipo de Trabajo", expanded=True):
                h_lista = ["Herramienta eléctrica (taladro, rotomartillo, esmeril, sierra)", "Herramienta inalámbrica / batería", "Herramienta manual (llaves, dados, pinzas, martillos)", "Herramienta neumática / compresores", "Soldadura y corte", "Medición y nivelación (nivel láser, flexómetro)", "Equipo de seguridad / EPP", "Generadores / Plantas de luz / Hidrolavadoras", "Otras"]
                cols_h = st.columns(2)
                for ih, h_nom in enumerate(h_lista):
                    if cols_h[ih % 2].checkbox(h_nom, key=f"of_herr_{ih}"):
                        if h_nom not in ["Otros", "Otras"]: desc_atributos.append(h_nom)
                hc1, hc2, hc3 = st.columns(3)
                h_volt = hc1.selectbox("Potencia / Voltaje", ["No especificar", "110V / 120V", "220V / Trifásico", "12V Batería", "18V / 20V Batería", "Gasolina / Diésel", "Otros"], key="of_hvolt")
                h_uso = hc2.selectbox("Uso", ["No especificar", "Doméstico", "Profesional", "Industrial / Uso rudo", "Otros"], key="of_huso")
                h_pres = hc3.selectbox("Presentación", ["No especificar", "Pieza individual", "Kit / Combo con baterías", "Juego / Estuche de piezas", "Otras"], key="of_hpres")
                for vh in [h_volt, h_uso, h_pres]:
                    if vh not in ["No especificar", "Otros", "Otras"]: desc_atributos.append(vh)
# FIN BLOQUE 2 (PARTE 3B-1)
# BLOQUE 2 (PARTE 3B-2)
        elif giro_prod.startswith("🧱"):
            with st.expander("🧱 Materiales de Construcción y Acabados", expanded=True):
                mat_const = ["Cemento gris / blanco", "Mortero", "Cal / Yeso", "Grava", "Arena", "Tezontle / Tepetate", "Concreto premezclado", "Block / Tabique / Ladrillo", "Varilla corrugada", "Alambrón", "Malla electrosoldada", "Castillo armado", "Perfil PTR / Vigas IPR / Polín", "Lámina galvanizada / Acanalada / Losacero", "Piso cerámico / Porcelanato", "Pegazulejo / Boquilla", "Pintura / Impermeabilizante", "Tablaroca / Panel de yeso", "Tubería PVC / Cobre / CPVC / Tuboplus", "Cable eléctrico / Centro de carga", "Otros"]
                cols_mc = st.columns(4)
                for imc, mc_nom in enumerate(mat_const):
                    if cols_mc[imc % 4].checkbox(mc_nom, key=f"of_mc_{imc}"):
                        if mc_nom not in ["Otros", "Otras"]: desc_atributos.append(mc_nom)
                mc1, mc2 = st.columns(2)
                mc_uni = mc1.selectbox("Unidad de compra", ["No especificar", "Bulto / Saco", "Tonelada", "Metro cúbico (m³)", "Pieza / Tramo", "Rollo", "Cubeta / Galón", "Caja / m²", "Lote / Mayoreo", "Otras"], key="of_mcuni")
                mc_cal = mc2.text_input("Calibre / Medida / Resistencia (Opcional)", placeholder="", key="of_mccal")
                if mc_uni not in ["No especificar", "Otros", "Otras"]: desc_atributos.append(mc_uni)
                if mc_cal.strip(): desc_atributos.append(mc_cal.strip())

        elif giro_prod.startswith("🧵"):
            with st.expander("🧵 Telas, Textiles y Mercería", expanded=True):
                telas_l = ["Algodón / Manta", "Lino", "Mezclilla (Denim)", "Gabardina / Sarga", "Popelina / Tafetán", "Terciopelo / Pana", "Satín / Seda / Raso", "Chifón / Gasas / Organza", "Encaje / Tul", "Licra / Spandex / Punto", "Polar / Felpa / Borrega", "Microfibra / Poliéster", "Lona / Loneta / Uso rudo", "Blackout / Cortinería", "Vinipiel / Piel sintética", "Tapicería / Jacquard", "Otras"]
                cols_tl = st.columns(4)
                for itl, tl_nom in enumerate(telas_l):
                    if cols_tl[itl % 4].checkbox(tl_nom, key=f"of_tl_{itl}"):
                        if tl_nom not in ["Otros", "Otras"]: desc_atributos.append(tl_nom)
                tl1, tl2, tl3, tl4 = st.columns(4)
                tl_comp = tl1.selectbox("Composición", ["No especificar", "100% Algodón", "100% Poliéster", "Algodón-Poliéster", "Con Spandex / Elastano", "Impermeable / Antifluidos", "Ignífugo", "Otras"], key="of_tlcomp")
                tl_uni = tl2.selectbox("Unidad de venta", ["No especificar", "Por metro", "Por rollo completo", "Por kilo", "Retazo / Paquete", "Mayoreo", "Otras"], key="of_tluni")
                tl_anc = tl3.text_input("Ancho / Gramaje (Opcional)", placeholder="", key="of_tlanc")
                tl_col = tl4.text_input("Color / Estampado (Opcional)", placeholder="", key="of_tlcol")
                for vtl in [tl_comp, tl_uni]:
                    if vtl not in ["No especificar", "Otros", "Otras"]: desc_atributos.append(vtl)
                for ttl in [tl_anc, tl_col]:
                    if ttl.strip(): desc_atributos.append(ttl.strip())

        elif giro_prod.startswith("🍔"):
            with st.expander("🍔 Comida, Alimentos, Despensa y Bebidas", expanded=True):
                com_l = ["Despensa / Abarrotes", "Carnes / Pescados / Mariscos", "Frutas / Verduras / Orgánicos", "Lácteos / Quesos / Embutidos", "Panadería / Repostería", "Café / Té / Infusiones", "Botanas / Dulces / Chocolates", "Agua / Refrescos / Jugos", "Cervezas", "Vinos y Licores / Destilados", "Alimentos para Mascotas", "Comida preparada / Restaurantes / Banquetes", "Insumos / Mayoreo para negocio", "Otros"]
                cols_cm = st.columns(3)
                for icm, cm_nom in enumerate(com_l):
                    if cols_cm[icm % 3].checkbox(cm_nom, key=f"of_cm_{icm}"):
                        if cm_nom not in ["Otros", "Otras"]: desc_atributos.append(cm_nom)
                cm1, cm2, cm3 = st.columns(3)
                cm_pres = cm1.selectbox("Presentación / Unidad", ["No especificar", "Pieza / Botella / Lata", "Paquete / Six / Charola", "Caja / Cartón", "Por kilo / Granel", "Litro / Galón", "Mayoreo / Tarima", "Otras"], key="of_cmpres")
                cm_vol = cm2.text_input("Contenido / Gramaje / Volumen", placeholder="", key="of_cmvol")
                cm_die = cm3.text_input("Tipo / Dieta / Origen (Opcional)", placeholder="", key="of_cmdie")
                if cm_pres not in ["No especificar", "Otros", "Otras"]: desc_atributos.append(cm_pres)
                for tcm in [cm_vol, cm_die]:
                    if tcm.strip(): desc_atributos.append(tcm.strip())

        elif giro_prod.startswith("📦"):
            with st.expander("📦 Otros / No Especificado (Abierto)", expanded=True):
                ot1, ot2, ot3 = st.columns(3)
                ot_nom = ot1.text_input("Artículo o concepto exacto", placeholder="", key="of_otnom")
                ot_can = ot2.text_input("Presentación / Cantidad", placeholder="", key="of_otcan")
                ot_con = ot3.selectbox("Condición", ["No especificar", "Nuevo", "Usado / Seminuevo", "Reacondicionado", "Otras"], key="of_otcon")
                ot_ex = st.text_input("Características específicas (Opcional)", placeholder="", key="of_otex")
                if ot_con not in ["No especificar", "Otros", "Otras"]: desc_atributos.append(ot_con)
                for tot in [ot_nom, ot_can, ot_ex]:
                    if tot.strip(): desc_atributos.append(tot.strip())
# FIN BLOQUE 2 (PARTE 3B-2)
# BLOQUE 2 (PARTE 3C)
    elif cat == "🛠️ Servicios, Oficios y Profesionistas":
        st.markdown("#### 🛠️ Submenús de Servicios, Oficios y Profesionistas (Marca 1, varios, todos menos 1 o todos)")
        submenus_serv = [
            ("🔧 1. Oficios, Hogar y Construcción", "s_g1", [
                "Plomero / Fontanero", "Electricista", "Albañil / Maestro de obra", "Carpintero / Ebanista",
                "Herrero / Soldador", "Pintor / Impermeabilizador", "Cerrajero", "Vidriero / Aluminiero / Cancelería",
                "Yesero / Tablaroquero / Plafones", "Colocador de pisos / Azulejero", "Técnico en Aire Acondicionado / Refrigeración",
                "Técnico en Lavadoras / Refrigeradores / Línea Blanca", "Técnico en Gas / Calentadores / Boilers",
                "Jardinero / Podador", "Fumigador / Control de plagas", "Limpieza doméstica / Post-obra",
                "Mudanzas / Fletes / Cargadores", "Tapicero / Costurera", "Otros"
            ]),
            ("⚖️ 2. Profesionistas, Despachos y Salud", "s_g2", [
                "Abogado / Licenciado", "Contador / Fiscalista", "Arquitecto",
                "Ingeniero (Civil, Industrial, Sistemas, Mecánico, Eléctrico)", "Notario / Corredor Público",
                "Valuador / Perito", "Médico / Especialista", "Enfermero / Cuidador",
                "Dentista / Odontólogo", "Psicólogo / Terapeuta", "Veterinario", "Traductor / Perito traductor", "Otros"
            ]),
            ("💻 3. Servicios Técnicos, Estética, Bienestar y Eventos", "s_g3", [
                "Técnico en Cómputo / Redes / Cámaras CCTV", "Mecánico Automotriz / Eléctrico",
                "Hojalatero / Pintor Automotriz", "Diseño Gráfico / Web / Marketing",
                "Fotógrafo / Video / DJ / Eventos", "Banquetes / Meseros / Cocina",
                "Seguridad Privada / Custodia", "Maestro / Tutor / Clases particulares",
                "Chofer particular", "Masajista terapéutico / Fisioterapeuta",
                "Estilista / Barbería / Maquillaje / Uñas", "Niñera / Cuidador de adultos mayores",
                "Influencers / TikTokers / YouTubers / Creadores de contenido", "Otros"
            ])
        ]
        serv_sel = []
        for idx_s, (tit_s, pref_s, lista_s) in enumerate(submenus_serv):
            with st.expander(tit_s, expanded=(idx_s == 0)):
                bs1, bs2, _ = st.columns([1, 1, 3])
                if bs1.button("☑️ Todas", key=f"btn_all_{pref_s}", use_container_width=True):
                    for i_s in range(len(lista_s)):
                        st.session_state[f"sf_{pref_s}_{i_s}"] = True
                    st.rerun()
                if bs2.button("🧹 Limpiar", key=f"btn_clr_{pref_s}", use_container_width=True):
                    for i_s in range(len(lista_s)):
                        st.session_state[f"sf_{pref_s}_{i_s}"] = False
                    st.rerun()
                cols_sg = st.columns(3)
                for i_s, nom_s in enumerate(lista_s):
                    if cols_sg[i_s % 3].checkbox(nom_s, key=f"sf_{pref_s}_{i_s}"):
                        if nom_s not in ["Otros", "Otras"]:
                            serv_sel.append(nom_s)
        if serv_sel:
            desc_atributos.extend(serv_sel)

        sc1, sc2, sc3, sc4 = st.columns(4)
        s_esp = sc1.text_input("Especialidad / Servicio exacto (Opcional)", placeholder="", key="sf_esp")
        s_gen = sc2.selectbox("Género preferido (Opcional)", ["No especificar", "Mujer", "Hombre"], key="sf_gen")
        s_mod = sc3.selectbox("Modalidad / Disponibilidad", ["No especificar", "Urgente / 24 horas", "A domicilio / En obra", "En oficina / Consultorio", "En línea / Remoto", "Por proyecto / Presupuesto", "Otras"], key="sf_mod")
        s_ced = sc4.selectbox("Certificación / Cédula", ["No especificar", "Con cédula profesional", "Con factura / Empresa establecida", "Independiente / Particular", "Otras"], key="sf_ced")
        for vs in [s_gen, s_mod, s_ced]:
            if vs not in ["No especificar", "Otros", "Otras"]: desc_atributos.append(vs)
        if s_esp.strip(): desc_atributos.append(s_esp.strip())
# FIN BLOQUE 2 (PARTE 3C)
# BLOQUE 2 (PARTE 3D-1)
    c_marca, c_mon_c, c_pmin_c, c_pmax_c = "", "Cualquiera", "", ""
    tiendas_sel = []
    incluir_locales = True
    if cat != "👤 Personas / Perfiles":
        if "mostrar_portales_box" not in st.session_state:
            st.session_state["mostrar_portales_box"] = False
        if st.checkbox("🏪 Abrir filtros de Compra, Precios, Trato Directo y Portales / Tiendas (Opcional)", value=st.session_state["mostrar_portales_box"], key="chk_open_portales"):
            st.session_state["mostrar_portales_box"] = True
        else:
            st.session_state["mostrar_portales_box"] = False

        if st.session_state["mostrar_portales_box"]:
            with st.container(border=True):
                st.markdown("#### 🏷️ Compra, Marca, Precios y Tiendas / Portales (Todos opcionales)")
                pm1, pm2, pm3, pm4 = st.columns([1.4, 0.9, 1.0, 1.0])
                c_marca = pm1.text_input("Marca / Proveedor / Modelo", placeholder="", key="cmp_marca")
                c_mon_c = pm2.selectbox("Moneda", ["Cualquiera", "MXN", "USD", "EUR", "GBP", "CAD", "CNY"], key="cmp_mon")
                c_pmin_c = pm3.text_input("Precio / Tarifa Mínima", placeholder="", key="cmp_pmin")
                c_pmax_c = pm4.text_input("Precio / Tarifa Máxima", placeholder="", key="cmp_pmax")

                incluir_locales = st.checkbox("📍 Negocios, sucursales y especialistas cercanos (Google Maps / Local)", value=True, key="cmp_locales")
                ver_todos_grupos = st.checkbox("👁️ Mostrar TODOS los grupos de tiendas (incluso de otras categorías)", value=False, key="cmp_ver_todos_tg")

                grupos_tiendas = []
                if ver_todos_grupos or cat in ["🌐 General / Todo", "📦 Productos / Objetos", "🐾 Mascotas / Animales", "📄 Documentos / PDFs"]:
                    grupos_tiendas.extend([
                        ("🛒 1. Supermercados, Clubes y Conveniencia", "tg1", [
                            ("Walmart", "walmart.com"), ("Bodega Aurrera", "bodegaaurrera.com.mx"), ("Walmart Express", "walmartexpress.com.mx"),
                            ("Sam's Club", "sams.com.mx"), ("City Club", "cityclub.com.mx"), ("Costco", "costco.com.mx"),
                            ("Soriana", "soriana.com"), ("Chedraui", "chedraui.com.mx"), ("La Comer", "lacomer.com.mx"),
                            ("City Market / Fresko", "citymarket.com.mx"), ("H-E-B", "heb.com.mx"),
                            ("Tiendas 3B", "tiendas3b.com"), ("Tiendas Neto", "tiendasneto.com.mx"),
                            ("OXXO", "oxxo.com"), ("7-Eleven", "7-eleven.com.mx"), ("Otras", "")
                        ]),
                        ("🏬 2. Departamentales, Hogar y Tecnología", "tg2", [
                            ("Amazon", "amazon.com"), ("Mercado Libre", "mercadolibre.com"), ("Liverpool", "liverpool.com.mx"),
                            ("Sears", "sears.com.mx"), ("Palacio de Hierro", "elpalaciodehierro.com"), ("Sanborns", "sanborns.com.mx"),
                            ("Coppel", "coppel.com"), ("Suburbia", "suburbia.com.mx"), ("Elektra", "elektra.mx"),
                            ("Cyberpuerta", "cyberpuerta.mx"), ("Best Buy", "bestbuy.com"), ("Office Depot", "officedepot.com.mx"),
                            ("IKEA", "ikea.com"), ("Otras", "")
                        ]),
                        ("🧵 4. Telas, Textiles y Mercería (Las 20 mejores)", "tg4", [
                            ("Parisina", "laparisina.mx"), ("Modatelas", "modatelas.com.mx"), ("Telas Junco", "telasjunco.com"),
                            ("Telas Bayon", "telasbayon.com"), ("Arletex", "arletex.mx"), ("Central Textilera", "centraltextilera.com"),
                            ("Capital Textil", "capitaltextil.mx"), ("Fito Textil", "fitotextil.com"), ("Almacenes El Triunfo", "almaceneseltriunfo.com.mx"),
                            ("Telas MX", "telasmx.com"), ("Telas del Río", "telasdelrio.com.mx"), ("Super Nova Textil", "supernovatextil.com.mx"),
                            ("Acrópolis Textil", "acropolistextil.com.mx"), ("Telas Poncitlán", "telasponcitlan.com.mx"), ("Telas Águila", "telasaguila.com.mx"),
                            ("El Nuevo Mundo", "elnuevomundo.com.mx"), ("Fantasías Miguel", "fantasiasmiguel.com"), ("Textiles León", "textilesleon.com"),
                            ("Alibaba Textil", "alibaba.com"), ("Made-in-China Textiles", "made-in-china.com"), ("Otras", "")
                        ]),
                        ("🍷 5. Vinos, Licores y Gourmet", "tg5", [
                            ("Bodegas Alianza", "bodegasalianza.com"), ("La Europea", "laeuropea.com.mx"), ("La Castellana", "lacastellana.com"),
                            ("La Naval", "lanaval.com.mx"), ("Prissa", "prissa.mx"), ("Vinos América", "vinosamerica.com"),
                            ("Consuvino", "consuvino.com.mx"), ("Las Barricas", "lasbarricas.mx"), ("Vinolesa", "vinolesa.com"),
                            ("El Club del Gourmet", "clubdelgourmet.com.mx"), ("Vinos y Licores", "vinosylicores.com"),
                            ("Importadora Ucero", "iducero.mx"), ("Palacio de Hierro Gourmet", "elpalaciodehierro.com"), ("Liverpool Gourmet", "liverpool.com.mx"), ("Otras", "")
                        ])
                    ])
                if ver_todos_grupos or cat in ["🌐 General / Todo", "📦 Productos / Objetos", "🛠️ Servicios, Oficios y Profesionistas", "🏠 Inmuebles / Propiedades"]:
                    grupos_tiendas.append(
                        ("🛠️ 3. Ferretería, Construcción e Industria", "tg3", [
                            ("Home Depot", "homedepot.com.mx"), ("Sodimac", "sodimac.com.mx"), ("Truper / Ferreterías", "truper.com"),
                            ("Grainger México", "grainger.com.mx"), ("Casa Myers", "casamyers.com.mx"),
                            ("Construrama / Materiales", "construrama.com"), ("Comex / Pinturas", "comex.com.mx"), ("Otras", "")
                        ])
                    )
# FIN BLOQUE 2 (PARTE 3D-1)
# BLOQUE 2 (PARTE 3D-2A)
                if ver_todos_grupos or cat in ["🌐 General / Todo", "🛠️ Servicios, Oficios y Profesionistas"]:
                    grupos_tiendas.extend([
                        ("📇 6. Directorios de Servicios, Profesionistas y Eventos", "tg6", [
                            ("Habitissimo", "habitissimo.com.mx"), ("ManoExperta", "manoexperta.com"), ("A Destajo", "adestajo.com.mx"),
                            ("ServiciosMex", "serviciosmex.com"), ("Ellaburante", "ellaburante.com"), ("Thumbtack", "thumbtack.com"),
                            ("TaskRabbit", "taskrabbit.com"), ("LinkedIn", "linkedin.com"), ("Doctoralia", "doctoralia.com.mx"),
                            ("Legal-Mexico", "legal-mexico.com"), ("Abogados.com.mx", "abogados.com.mx"), ("Red Alegra Contadores", "alegra.com"),
                            ("Cédulas SEP", "cedulaprofesional.sep.gob.mx"), ("Workana", "workana.com"), ("Fiverr", "fiverr.com"),
                            ("Upwork", "upwork.com"), ("Freelancer", "freelancer.com"), ("Bodas.com.mx", "bodas.com.mx"),
                            ("Eventos.com.mx", "eventos.com.mx"), ("GigSalad", "gigsalad.com"), ("Bark.com", "bark.com"),
                            ("StarOfService", "starofservice.mx"), ("Cronoshare", "cronoshare.com.mx"), ("ModelMayhem", "modelmayhem.com"),
                            ("Backstage", "backstage.com"), ("Sección Amarilla", "seccionamarilla.com.mx"), ("DENUE INEGI", "inegi.org.mx"), ("Otros", "")
                        ]),
                        ("🎬 8. Influencers, TikTokers, YouTubers y Creadores", "tg8", [
                            ("TikTok Creator Marketplace", "tiktok.com"), ("TikTok Creative Center", "tiktok.com"),
                            ("TikTok", "tiktok.com"), ("YouTube", "youtube.com"), ("Instagram", "instagram.com"),
                            ("Modash", "modash.io"), ("HypeAuditor", "hypeauditor.com"), ("Upfluence", "upfluence.com"),
                            ("Influencity", "influencity.com"), ("Heepsy", "heepsy.com"), ("Apify", "apify.com"), ("Otras", "")
                        ])
                    ])
                if ver_todos_grupos or cat in ["🌐 General / Todo", "🚗 Vehículos / Piezas", "📦 Productos / Objetos"]:
                    grupos_tiendas.append(
                        ("🌏 7. Internacionales, Autos, Maquinaria y Náutico", "tg7", [
                            ("eBay", "ebay.com"), ("Temu", "temu.com"), ("AliExpress", "aliexpress.com"), ("Alibaba", "alibaba.com"),
                            ("Made-in-China", "made-in-china.com"), ("Shein", "shein.com.mx"), ("DHgate", "dhgate.com"),
                            ("Target", "target.com"), ("Rakuten", "rakuten.co.jp"), ("Kavak", "kavak.com"),
                            ("Seminuevos.com", "seminuevos.com"), ("Autocosmos", "autocosmos.com.mx"), ("SoloAutos", "soloautos.mx"),
                            ("TruckPaper", "truckpaper.com"), ("MachineryTrader", "machinerytrader.com"), ("YachtWorld", "yachtworld.com"), ("Otras", "")
                        ])
                    )
# FIN BLOQUE 2 (PARTE 3D-2A)
# BLOQUE 2 (PARTE 3D-2B)
                if ver_todos_grupos or cat in ["🌐 General / Todo", "🏠 Inmuebles / Propiedades"]:
                    grupos_tiendas.extend([
                        ("🏠 9. Portales Inmobiliarios Líderes y Proptechs México", "tg9", [
                            ("Inmuebles24", "inmuebles24.com"), ("Propiedades.com", "propiedades.com"), ("Vivanuncios", "vivanuncios.com.mx"),
                            ("Lamudi", "lamudi.com.mx"), ("Mercado Libre Inmuebles / Metros Cúbicos", "mercadolibre.com.mx"),
                            ("TuHabi", "tuhabi.mx"), ("Houm", "houm.com"), ("Homie", "homie.mx"), ("Mudafy", "mudafy.com.mx"),
                            ("Clau.com", "clau.com"), ("Inmowa", "inmowa.com"), ("Otros", "")
                        ]),
                        ("🔎 10. Agregadores, Franquicias y Especializados Inmuebles", "tg10", [
                            ("Trovit México", "trovit.com.mx"), ("Mitula", "mitula.mx"), ("Nuroa", "nuroa.com.mx"),
                            ("Doomos México", "doomos.com.mx"), ("Century 21 México", "century21mexico.com"), ("RE/MAX México", "remax.com.mx"),
                            ("Keller Williams México", "kwmexico.mx"), ("Coldwell Banker México", "coldwellbanker.com.mx"),
                            ("Sotheby's Realty México", "sothebysrealty.com"), ("Spot2.mx", "spot2.mx"), ("Casas y Terrenos", "casasyterrenos.com"),
                            ("EasyBroker", "easybroker.com"), ("Nocnok", "nocnok.com"), ("Facebook Marketplace", "facebook.com"), ("Otros", "")
                        ]),
                        ("🤝 11. Bolsas Inmobiliarias, CRMs y Redes MLS", "tg11", [
                            ("Tokko Broker", "tokkobroker.com"), ("Wiggot", "wiggot.com"), ("Alterestate", "alterestate.com"),
                            ("Wasi", "wasi.co"), ("Fichai", "fichai.mx"), ("WebProp", "webprop.mx"), ("MetroBrok", "metrobrok.com"),
                            ("Alfa Inmobiliaria", "alfainmobiliaria.com.mx"), ("Calme by Vicale", "calme.mx"), ("Neivor", "neivor.com"),
                            ("Bismo", "bismo.mx"), ("CloserBroker", "closerbroker.com"), ("Glassprop", "glassprop.com"),
                            ("Pulppo", "pulppo.com"), ("InmoUp", "inmoup.com"), ("2clics", "2clics.com"), ("Sumaprop", "sumaprop.com"),
                            ("Xintel", "xintel.com.ar"), ("Domus CRM", "domus.la"), ("Inmovilla", "inmovilla.com"), ("Witei", "witei.com"),
                            ("Inmoweb", "inmoweb.es"), ("HabitatSoft", "habitatsoft.com"), ("Inmogesco", "inmogesco.com"),
                            ("InmoCMS", "inmocms.com"), ("Propertybase", "propertybase.com"), ("Realtyna", "realtyna.com"),
                            ("Wise Agent", "wiseagent.com"), ("Clientify", "clientify.com"), ("Otras", "")
                        ])
                    ])

                for tit_tg, pref_tg, lista_tg in grupos_tiendas:
                    with st.expander(tit_tg, expanded=False):
                        bt1, bt2, _ = st.columns([1, 1, 3])
                        if bt1.button("☑️ Todas", key=f"btn_all_{pref_tg}", use_container_width=True):
                            for i_t in range(len(lista_tg)): st.session_state[f"tienda_chk_{pref_tg}_{i_t}"] = True
                            st.rerun()
                        if bt2.button("🧹 Limpiar", key=f"btn_clr_{pref_tg}", use_container_width=True):
                            for i_t in range(len(lista_tg)): st.session_state[f"tienda_chk_{pref_tg}_{i_t}"] = False
                            st.rerun()
                        cols_tg = st.columns(4)
                        for i_t, (t_nom, t_dom) in enumerate(lista_tg):
                            if cols_tg[i_t % 4].checkbox(t_nom, key=f"tienda_chk_{pref_tg}_{i_t}"):
                                if t_dom:
                                    tiendas_sel.append((t_nom, t_dom))

    for dom_ext in st.session_state.get("urls_extra_activas", []):
        if all(d != dom_ext for _, d in tiendas_sel):
            tiendas_sel.append((dom_ext, dom_ext))

    col_u1, col_u2 = st.columns([1.2, 2.5])
    fotos_list = []
    with col_u1:
        up_files = st.file_uploader("📤 Subir hasta 6 fotos / capturas (Opcional)", type=["jpg", "jpeg", "png", "webp"], accept_multiple_files=True, key="up_tab1_multi")
        if up_files:
            if len(up_files) > 6: st.warning("⚠️ Máximo 6 fotos permitidas; se tomarán las primeras 6.")
            cols_prev = st.columns(2)
            for idx_f, f_obj in enumerate(up_files[:6]):
                img_orig = Image.open(f_obj).convert("RGB")
                with cols_prev[idx_f % 2]:
                    with st.container(border=True):
                        st.caption(f"🖼️ **Foto {idx_f + 1}**")
                        if st.checkbox(f"Recortar #{idx_f + 1}", value=False, key=f"rec_chk_{idx_f}"):
                            w_i, h_i = img_orig.size
                            cx1, cx2 = st.slider("Ancho", 0, 100, (10, 90), key=f"rx_{idx_f}")
                            cy1, cy2 = st.slider("Alto", 0, 100, (10, 90), key=f"ry_{idx_f}")
                            img_orig = img_orig.crop((int(w_i * cx1 / 100), int(h_i * cy1 / 100), int(w_i * cx2 / 100), int(h_i * cy2 / 100)))
                        st.image(img_orig, use_container_width=True)
                        buf_i = io.BytesIO()
                        img_orig.save(buf_i, format="JPEG", quality=92)
                        fotos_list.append((f"Foto {idx_f + 1}", buf_i.getvalue()))

    with col_u2:
        st.markdown("##### 📍 Ubicación y Alcance Geográfico")
        pais_b, est_b, mun_b, col_b = selector_ubicacion("tab1_new")

    filtros_b, q_inm_b = ({}, "")
    trato_dir_b = "Ambas (Trato directo e Inmobiliarias)"
    if cat == "🏠 Inmuebles / Propiedades":
        trato_dir_b = st.radio(
            "🤝 Tipo de Operación / Vendedor en Inmuebles:",
            ["🔄 Ambas (Trato directo e Inmobiliarias — Default)", "👤 Solo Trato Directo / Dueño directo", "🏢 Solo Inmobiliarias / Asesores"],
            horizontal=True,
            key="tab1_trato_dir"
        )
        filtros_b, q_inm_b = selector_filtros_inmueble("tab1_new", pais_b)

    if q_free.strip():
        desc_atributos.insert(0, q_free.strip())
    desc_b = ", ".join(desc_atributos)

    btn_b = st.button(_ui("run_btn", "🚀 Ejecutar Búsqueda Global y Rastreo OSINT"), type="primary", use_container_width=True, key="btn_tab1_new")
# FIN BLOQUE 2 (PARTE 3D-2B)
# FIN BLOQUE 2
# BLOQUE 3 (PARTE 1)
    if btn_b:
        tiene_persona = (cat == "👤 Personas / Perfiles") and any([
            p_nom.strip(), p_apat.strip(), p_amat.strip(), p_emp.strip(),
            p_esc.strip(), p_plantel_esc.strip(), p_prof.strip(), p_sucursal_emp.strip(),
            p_tel.strip(), p_correo.strip(), len(p_alias_list) > 0
        ])
        tiene_contacto = bool(p_tel.strip() or p_correo.strip())
        if not s_key:
            st.error("⚠️ Ingresa tu llave de SerpApi en la barra lateral izquierda.")
        elif not q_in.strip() and not q_free.strip() and not fotos_list and not q_inm_b and not tiene_persona and not tiene_contacto and not desc_b:
            st.warning("⚠️ Escribe una búsqueda, llena la ficha, elige características o sube al menos 1 foto.")
        else:
            with st.spinner("Ejecutando rastreo OSINT, variantes de perfil, traducción y cálculo de Match %..."):
                imgs_subidas = []
                if fotos_list:
                    if not i_key:
                        st.warning("⚠️ Falta llave ImgBB para búsqueda visual por foto; continuando por texto.")
                    else:
                        for nom_f, bytes_f in fotos_list:
                            try:
                                r_up = requests.post("https://api.imgbb." + "com/1/upload", params={"key": i_key}, files={"image": bytes_f}, timeout=15).json()
                                u_f = r_up.get("data", {}).get("url", "")
                                if u_f:
                                    imgs_subidas.append((nom_f, u_f))
                                else:
                                    st.warning(f"⚠️ ImgBB no devolvió enlace para {nom_f}; revisa tu llave ImgBB.")
                            except Exception:
                                st.warning(f"⚠️ No se pudo subir {nom_f} a ImgBB; continuando con los demás datos.")

                ubic_b = " ".join([x for x in [col_b, mun_b, est_b, pais_b] if x]).strip()
                lang_dest = idioma_pais_destino(ubic_b) if pais_b and pais_b.lower() not in ["mexico", "méxico"] else "es"

                variantes_persona = []
                if tiene_persona or tiene_contacto:
                    nom_c = " ".join([x.strip() for x in [p_nom, p_apat, p_amat] if x.strip()])
                    if nom_c: variantes_persona.append(f'"{nom_c}"')
                    if p_nom.strip() and p_apat.strip():
                        v1 = f'"{p_nom.strip()} {p_apat.strip()}"'
                        if v1 not in variantes_persona: variantes_persona.append(v1)
                    if p_nom.strip() and p_amat.strip():
                        v2 = f'"{p_nom.strip()} {p_amat.strip()}"'
                        if v2 not in variantes_persona: variantes_persona.append(v2)
                    partes_n = p_nom.strip().split()
                    if len(partes_n) > 1 and p_apat.strip():
                        v3 = f'"{partes_n[0]} {p_apat.strip()}"'
                        if v3 not in variantes_persona: variantes_persona.append(v3)
                        v4 = f'"{partes_n[1]} {p_apat.strip()}"'
                        if v4 not in variantes_persona: variantes_persona.append(v4)
                    for al in p_alias_list:
                        v_al = f'"{al.lstrip("@")}"'
                        if v_al not in variantes_persona: variantes_persona.append(v_al)
                    if p_tel.strip():
                        tel_limpio = re.sub(r'\D', '', p_tel.strip())
                        variantes_persona.append(f'"{p_tel.strip()}"')
                        if tel_limpio and f'"{tel_limpio}"' not in variantes_persona:
                            variantes_persona.append(f'"{tel_limpio}"')
                    if p_correo.strip():
                        variantes_persona.append(f'"{p_correo.strip()}"')

                perfiles_detectados, urls_perfiles = [], set()
                if (tiene_persona or tiene_contacto) and variantes_persona:
                    or_variantes = " OR ".join(variantes_persona[:6])
                    contexto_p = " ".join([x.strip() for x in [p_esc, p_plantel_esc, p_prof, p_emp, p_sucursal_emp] if x.strip()])
                    extra_emp = f" {contexto_p}" if contexto_p else ""
                    extra_ub = f" {mun_b or est_b or pais_b}" if (mun_b or est_b or pais_b) else ""
                    redes_a_buscar = list(redes_sel)
                    if p_tel.strip():
                        redes_a_buscar.append(("WhatsApp (Índice Público)", "wa.me"))
                        redes_a_buscar.append(("WhatsApp Web", "whatsapp.com"))
                    for red_nom, red_dom in redes_a_buscar:
                        q_red = f"site:{red_dom} ({or_variantes}){extra_emp}{extra_ub}".strip()
                        try:
                            resp_r = requests.get("https://serpapi." + "com/search", params={"engine": "google", "q": q_red, "api_key": s_key, "hl": cod_idioma, "num": 20}, timeout=20)
                            res_r = resp_r.json().get("organic_results", []) if (resp_r.status_code == 200 and resp_r.text.strip()) else []
                        except Exception:
                            res_r = []
                        for it_r in res_r:
                            lk_r = it_r.get("link", "")
                            if not lk_r or lk_r in urls_perfiles:
                                continue
                            urls_perfiles.add(lk_r)
                            tit_r = it_r.get("title", "")
                            snip_r = it_r.get("snippet", "")
                            m_handle = re.findall(r'@([A-Za-z0-9._]{2,35})', f"{tit_r} {snip_r}")
                            if not m_handle:
                                path_p = urlparse(lk_r).path.strip("/").split("/")[0]
                                if path_p and path_p.lower() not in ["p", "reel", "reels", "explore", "watch", "share", "groups", "pages", "public", "in", "pub", "company"]:
                                    m_handle = [path_p]
                            handle_str = f"@{m_handle[0]}" if m_handle else "Ver enlace indexado"
                            perfiles_detectados.append({
                                "Red": red_nom,
                                "Usuario / @Handle": handle_str,
                                "Nombre Indexado": tit_r[:75],
                                "Extracto Público": snip_r[:140],
                                "Enlace Público": lk_r
                            })
# FIN BLOQUE 3 (PARTE 1)
# BLOQUE 3 (PARTE 2A - 1)
                def _serp_safe(params_dict):
                    try:
                        resp = requests.get("https://serpapi." + "com/search", params=params_dict, timeout=20)
                        if resp.status_code == 200 and resp.text.strip():
                            return resp.json()
                    except Exception:
                        pass
                    return {}

                def _extraer_precio_num(txt_p):
                    if not txt_p:
                        return 0.0
                    m_p = re.findall(r'(?:[\$€£]|MXN|USD|EUR|GBP|CAD|CNY)\s*([0-9]{1,3}(?:[.,][0-9]{3})+(?:[.,][0-9]{1,2})?|[0-9]{2,9}(?:[.,][0-9]{1,2})?)', str(txt_p))
                    if not m_p:
                        m_p = re.findall(r'([0-9]{1,3}(?:,[0-9]{3})+(?:\.[0-9]{1,2})?)', str(txt_p))
                    if m_p:
                        try:
                            return float(m_p[0].replace(",", ""))
                        except Exception:
                            return 0.0
                    return 0.0

                paises_lista_b = [x.strip() for x in pais_b.split("|") if x.strip()] if pais_b else [""]
                nom_full = " ".join([x.strip() for x in [
                    p_nom, p_apat, p_amat, p_esc, p_plantel_esc, p_prof,
                    p_emp, p_sucursal_emp, p_tel, p_correo
                ] if x.strip()])
                partes_base = [q_in.strip(), c_marca.strip(), nom_full, " ".join(p_alias_list[:2]), q_inm_b, desc_b]
                if c_mon_c != "Cualquiera": partes_base.append(c_mon_c)
                if c_pmin_c.strip(): partes_base.append(f"desde {c_pmin_c.strip()}")
                if c_pmax_c.strip(): partes_base.append(f"hasta {c_pmax_c.strip()}")

                resultados_b, vistos_b = [], {}
                def _agregar_hallazgo(titulo, snippet, link, img, motor, precio_num=0.0, precio_txt="", marca_tnd=""):
                    if not link:
                        return
                    if link in vistos_b:
                        idx_ex = vistos_b[link]
                        if motor not in resultados_b[idx_ex]["motor"]:
                            resultados_b[idx_ex]["motor"] = f"🔥 CONFIRMADA ({resultados_b[idx_ex]['motor']} + {motor})"
                        if not resultados_b[idx_ex]["img"] and img:
                            resultados_b[idx_ex]["img"] = img
                        if resultados_b[idx_ex]["precio_num"] == 0.0 and precio_num > 0:
                            resultados_b[idx_ex]["precio_num"] = precio_num
                            resultados_b[idx_ex]["precio_txt"] = precio_txt
                        return
                    p_val = precio_num if precio_num > 0 else _extraer_precio_num(f"{titulo} {snippet} {precio_txt}")
                    try:
                        pmin_f = float(re.sub(r'[^\d.]', '', c_pmin_c)) if c_pmin_c.strip() else 0.0
                        pmax_f = float(re.sub(r'[^\d.]', '', c_pmax_c)) if c_pmax_c.strip() else 0.0
                    except Exception:
                        pmin_f, pmax_f = 0.0, 0.0
                    if p_val > 0 and pmin_f > 0 and p_val < pmin_f: return
                    if p_val > 0 and pmax_f > 0 and p_val > pmax_f: return
                    vistos_b[link] = len(resultados_b)
                    resultados_b.append({
                        "titulo": titulo or "Coincidencia Detectada",
                        "snippet": snippet or "",
                        "link": link,
                        "fuente": urlparse(link).netloc,
                        "img": img or "",
                        "motor": motor,
                        "precio_num": p_val,
                        "precio_txt": precio_txt or (f"${p_val:,.2f}" if p_val > 0 else ""),
                        "marca": marca_tnd or c_marca.strip() or urlparse(link).netloc
                    })

                for nom_f, url_f in imgs_subidas:
                    data_lens = _serp_safe({"engine": "google_lens", "url": url_f, "api_key": s_key})
                    lista_lens = (data_lens.get("exact_matches", []) or []) + (data_lens.get("visual_matches", []) or []) + (data_lens.get("related_content", []) or [])
                    for vm in lista_lens[:25]:
                        pr_v = vm.get("price", {}) if isinstance(vm.get("price"), dict) else {}
                        _agregar_hallazgo(vm.get("title", "Coincidencia Visual"), vm.get("source", ""), vm.get("link", ""), vm.get("thumbnail", ""), f"{nom_f} • Google Lens", float(pr_v.get("extracted_value") or 0), pr_v.get("value", ""), vm.get("source", ""))

                    data_ydx = _serp_safe({"engine": "yandex_images", "url": url_f, "api_key": s_key})
                    lista_ydx = (data_ydx.get("image_results", []) or []) + (data_ydx.get("similar_images", []) or [])
                    for yi in lista_ydx[:25]:
                        _agregar_hallazgo(yi.get("title", "Coincidencia Yandex"), yi.get("source", ""), yi.get("link", yi.get("url", "")), yi.get("thumbnail", ""), f"{nom_f} • Yandex", 0.0, "", yi.get("source", ""))
# FIN BLOQUE 3 (PARTE 2A - 1)
# BLOQUE 3 (PARTE 2A - 2)
                q_trad_ultima = ""
                for pais_act in paises_lista_b:
                    ubic_act = " ".join([x for x in [col_b, mun_b, est_b, pais_act] if x]).strip()
                    lang_act = idioma_pais_destino(ubic_act) if pais_act and pais_act.lower() not in ["mexico", "méxico"] else "es"
                    base_act = " ".join([x for x in partes_base + [ubic_act] if x]).strip()

                    if cat == "🏠 Inmuebles / Propiedades":
                        if "Solo Trato Directo" in trato_dir_b:
                            base_act = f'{base_act} ("trato directo" OR "dueño directo" OR "particular") -inmobiliaria -"bienes raices" -"asesor inmobiliario"'.strip()
                        elif "Solo Inmobiliarias" in trato_dir_b:
                            base_act = f'{base_act} ("inmobiliaria" OR "bienes raices" OR "asesor inmobiliario")'.strip()

                    q_act = traducir(base_act, lang_act) if (base_act and lang_act != "es") else base_act
                    if cod_idioma != "es" and cod_idioma != lang_act and base_act:
                        q_act = traducir(base_act, cod_idioma)
                    q_trad_ultima = q_act or q_trad_ultima
                    if not q_act:
                        continue

                    iso_gl = MAPA_PAISES.get(pais_act, "mx").lower() if pais_act else "mx"
                    data_g = _serp_safe({"engine": "google", "q": q_act, "api_key": s_key, "gl": iso_gl, "hl": cod_idioma, "num": 25})
                    for it in data_g.get("organic_results", []):
                        _agregar_hallazgo(it.get("title", ""), it.get("snippet", ""), it.get("link", ""), it.get("thumbnail", ""), f"Google Web ({pais_act or 'Global'})")

                    if incluir_locales and cat not in ["👤 Personas / Perfiles", "🏠 Inmuebles / Propiedades"]:
                        for loc in data_g.get("local_results", {}).get("places", [])[:10]:
                            lk_loc = loc.get("links", {}).get("website") or f"https://www.google." + f"com/maps/search/?api=1&query={quote(loc.get('title', '') + ' ' + loc.get('address', ''))}"
                            det_loc = f"📍 {loc.get('address', '')} • 📞 {loc.get('phone', 'S/N')} • ⭐ {loc.get('rating', 'N/A')}"
                            _agregar_hallazgo(loc.get("title", "Negocio / Especialista"), det_loc, lk_loc, loc.get("thumbnail", ""), "📍 Local / Cercano (Maps)", 0.0, "", loc.get("title", ""))

                    if cat not in ["👤 Personas / Perfiles", "🏠 Inmuebles / Propiedades", "🛠️ Servicios, Oficios y Profesionistas"]:
                        shops = _serp_safe({"engine": "google_shopping", "q": q_act, "api_key": s_key, "gl": iso_gl, "hl": cod_idioma, "num": 20}).get("shopping_results", [])
                        for sh in shops:
                            _agregar_hallazgo(sh.get("title", ""), f"{sh.get('source', '')} • {sh.get('delivery', '')}".strip(" •"), sh.get("link", sh.get("product_link", "")), sh.get("thumbnail", ""), f"🛒 Shopping ({sh.get('source', 'Tienda')})", float(sh.get("extracted_price") or 0), sh.get("price", ""), sh.get("source", ""))

                    if tiendas_sel:
                        for idx_lote in range(0, min(len(tiendas_sel), 32), 8):
                            lote_t = tiendas_sel[idx_lote:idx_lote + 8]
                            or_tnd = " OR ".join([f"site:{dom}" for _, dom in lote_t])
                            res_tnd = _serp_safe({"engine": "google", "q": f"{q_act} ({or_tnd})", "api_key": s_key, "gl": iso_gl, "hl": cod_idioma, "num": 20}).get("organic_results", [])
                            for it_t in res_tnd:
                                _agregar_hallazgo(it_t.get("title", ""), it_t.get("snippet", ""), it_t.get("link", ""), it_t.get("thumbnail", ""), "🏪 Portal / Sitio Elegido")

                    if b_key:
                        try:
                            r_brv = requests.get("https://search.brave." + "com/res/v1/web/search", headers={"Accept": "application/json", "X-Subscription-Token": b_key}, params={"q": q_act, "count": 15}, timeout=10)
                            if r_brv.status_code == 200 and r_brv.text.strip():
                                for ib in r_brv.json().get("web", {}).get("results", []):
                                    img_b = ib.get("thumbnail", {}).get("src", "") if isinstance(ib.get("thumbnail"), dict) else ""
                                    _agregar_hallazgo(ib.get("title", ""), ib.get("description", ""), ib.get("url", ""), img_b, "Brave Search")
                        except Exception:
                            pass

                criterios_match = [c for c in (desc_atributos + [
                    c_marca, p_nom, p_apat, p_amat, p_esc, p_plantel_esc, p_prof,
                    p_emp, p_sucursal_emp, p_tel, p_correo
                ] + p_alias_list) if str(c).strip()]
                criterios_trad = [traducir(c, lang_dest) for c in criterios_match] if lang_dest != "es" else criterios_match

                for r_item in resultados_b:
                    bonus_multi = 15 if "🔥 CONFIRMADA" in r_item["motor"] else 0
                    if not criterios_match:
                        r_item["match"] = 100
                    else:
                        txt_eval = _norm(f"{r_item['titulo']} {r_item['snippet']} {r_item['marca']}")
                        hits = 0
                        for c_orig, c_tr in zip(criterios_match, criterios_trad):
                            palabras_c = [w for w in _norm(f"{c_orig} {c_tr}").split() if len(w) >= 3 and w not in ["ojos", "cabello", "tez", "color", "piel", "tipo", "con", "sin", "por", "para"]]
                            if palabras_c and any(p in txt_eval for p in palabras_c):
                                hits += 1
                        r_item["match"] = min(100, int(round((hits / len(criterios_match)) * 100)) + bonus_multi)

                resultados_b.sort(key=lambda x: x["match"], reverse=True)
                objetivo_nom = " ".join([x.strip() for x in [p_nom, p_apat, p_amat] if x.strip()]) or c_marca.strip() or (p_alias_list[0] if p_alias_list else "") or p_tel.strip() or p_correo.strip() or q_in.strip() or q_free.strip() or cat.split(" ", 1)[-1]
                st.session_state["res_tab1_cache"] = resultados_b
                st.session_state["perf_tab1_cache"] = perfiles_detectados
                st.session_state["obj_tab1_cache"] = objetivo_nom
                st.session_state["crit_tab1_cache"] = bool(criterios_match)
                st.session_state["imgs_tab1_cache"] = imgs_subidas
                st.session_state["qtrad_tab1_cache"] = q_trad_ultima or q_in or q_free
                st.session_state["guardar_auto_flag"] = True
# FIN BLOQUE 3 (PARTE 2A - 2)
# BLOQUE 3 (PARTE 2B - 1)
    res_cache = st.session_state.get("res_tab1_cache", [])
    perf_cache = st.session_state.get("perf_tab1_cache", [])
    obj_cache = st.session_state.get("obj_tab1_cache", "")
    crit_cache = st.session_state.get("crit_tab1_cache", False)
    imgs_cache = st.session_state.get("imgs_tab1_cache", [])
    qtrad_cache = st.session_state.get("qtrad_tab1_cache", "")

    if res_cache or perf_cache:
        import base64
        from datetime import datetime
        from docx.shared import Pt, RGBColor
        from docx.oxml import OxmlElement
        from docx.oxml.ns import qn

        def _add_hyperlink_docx(paragraph, url, text):
            part = paragraph.part
            rel_uri = "http://schemas.openxmlformats." + "org/officeDocument/2006/relationships/hyperlink"
            r_id = part.relate_to(url, rel_uri, is_external=True)
            hyperlink = OxmlElement('w:hyperlink')
            hyperlink.set(qn('r:id'), r_id)
            new_run = OxmlElement('w:r')
            rPr = OxmlElement('w:rPr')
            c_el = OxmlElement('w:color'); c_el.set(qn('w:val'), "0B4F6C")
            u_el = OxmlElement('w:u'); u_el.set(qn('w:val'), "single")
            sz_el = OxmlElement('w:sz'); sz_el.set(qn('w:val'), "18")
            rPr.append(c_el); rPr.append(u_el); rPr.append(sz_el)
            new_run.append(rPr)
            t_el = OxmlElement('w:t'); t_el.text = text
            new_run.append(t_el)
            hyperlink.append(new_run)
            paragraph._p.append(hyperlink)

        def _construir_reportes_osint(objetivo, perfiles, hallazgos):
            fecha_str = datetime.now().strftime("%d/%m/%Y %H:%M")
            tit_rep = f"COINCIDENCIAS ENCONTRADAS — BÚSQUEDA DE {objetivo.upper()}"

            filas_perf_html = ""
            for p in perfiles:
                filas_perf_html += f"<tr><td><b>{p['Red']}</b></td><td>{p['Usuario / @Handle']}</td><td>{p['Nombre Indexado']}</td><td>{p['Extracto Público']}</td><td><a class='btn' href='{p['Enlace Público']}' target='_blank'>🔗 Abrir Perfil</a></td></tr>"

            tarjetas_html = ""
            imgs_bytes_map = {}
            for idx_h, h in enumerate(hallazgos[:40]):
                img_tag = "<div class='noimg'>🔎 Web</div>"
                if h.get("img") and str(h["img"]).startswith("http"):
                    try:
                        ri = requests.get(h["img"], timeout=4)
                        if ri.status_code == 200 and ri.content:
                            im_p = Image.open(io.BytesIO(ri.content)).convert("RGB")
                            b_io = io.BytesIO()
                            im_p.save(b_io, format="JPEG", quality=82)
                            raw_b = b_io.getvalue()
                            imgs_bytes_map[idx_h] = raw_b
                            b64_s = base64.b64encode(raw_b).decode("utf-8")
                            img_tag = f"<img src='data:image/jpeg;base64,{b64_s}'>"
                    except Exception:
                        img_tag = f"<img src='{h['img']}'>"
                tarjetas_html += f"<div class='card'><div class='cimg'>{img_tag}</div><div class='cbody'><div class='ctit'>{h['titulo']}</div><div class='cmeta'>🌐 {h['fuente']} &bull; ⚙️ {h['motor']}</div><div class='csnip'>{h['snippet']}</div></div><div class='cact'><span class='badge'>Match {h['match']}%</span><a class='btn' href='{h['link']}' target='_blank'>🔗 Abrir Sitio</a></div></div>"

            css = "body{font-family:'Segoe UI',Calibri,sans-serif;background:#F1F5F9;color:#1E293B;padding:20px}.wrap{max-width:1050px;margin:auto;background:#FFF;border-radius:12px;padding:24px}.banner{background:linear-gradient(135deg,#0B4F6C,#2E7D32);color:#FFF;padding:20px;border-radius:10px;margin-bottom:20px}.banner h1{margin:0 0 5px 0;font-size:21px}h2{color:#0B4F6C;border-bottom:2px solid #2E7D32;padding-bottom:5px;font-size:16px}table{width:100%;border-collapse:collapse;font-size:13px}th{background:#0B4F6C;color:#FFF;padding:9px;text-align:left}td{padding:8px;border-bottom:1px solid #E2E8F0}.card{display:flex;gap:14px;align-items:center;border:1px solid #CBD5E1;border-radius:10px;padding:12px;margin-bottom:10px}.cimg{width:100px;min-width:100px;text-align:center}.cimg img{width:96px;height:96px;object-fit:cover;border-radius:8px}.noimg{background:#E2E8F0;padding:28px 8px;border-radius:8px;font-size:12px;font-weight:bold}.cbody{flex:1}.ctit{font-weight:bold;color:#0B4F6C;font-size:15px}.cmeta{font-size:12px;color:#2E7D32;font-weight:600;margin:4px 0}.csnip{font-size:13px;color:#475569}.cact{text-align:right;min-width:125px}.badge{display:inline-block;background:#E8F5E9;color:#2E7D32;font-weight:bold;padding:4px 9px;border-radius:16px;font-size:12px;margin-bottom:6px}.btn{display:inline-block;background:#0B4F6C;color:#FFF!important;text-decoration:none;padding:6px 12px;border-radius:6px;font-size:12px;font-weight:bold}"
            tbl_p = f"<h2>📱 Perfiles Indexados en Redes Públicas</h2><table><tr><th>Red</th><th>Usuario</th><th>Nombre</th><th>Extracto</th><th>Acceso</th></tr>{filas_perf_html}</table>" if perfiles else ""
            html_doc = f"<!DOCTYPE html><html lang='es'><head><meta charset='utf-8'><title>{tit_rep}</title><style>{css}</style></head><body><div class='wrap'><div class='banner'><h1>🌍 {tit_rep}</h1><p>Reporte Digital Interactivo • {fecha_str} • Universal Finder &amp; Binder Mobi</p></div>{tbl_p}<h2>📋 Coincidencias Web y Visuales ({len(hallazgos)} hallazgos)</h2>{tarjetas_html}</div></body></html>"
# FIN BLOQUE 3 (PARTE 2B - 1)
# BLOQUE 3 (PARTE 2B - 2A)
            doc_o = Document()
            sec_o = doc_o.sections[0]
            sec_o.top_margin, sec_o.bottom_margin = Inches(0.65), Inches(0.65)
            sec_o.left_margin, sec_o.right_margin = Inches(0.65), Inches(0.65)
            doc_o.styles['Normal'].font.name = 'Calibri'
            doc_o.styles['Normal'].font.size = Pt(10)

            p_tit = doc_o.add_paragraph()
            p_tit.paragraph_format.space_after = Pt(2)
            r_t1 = p_tit.add_run(f"COINCIDENCIAS ENCONTRADAS — BÚSQUEDA DE {objetivo.upper()}")
            r_t1.bold = True; r_t1.font.size = Pt(15); r_t1.font.color.rgb = RGBColor(11, 79, 108)

            p_sub = doc_o.add_paragraph()
            p_sub.paragraph_format.space_after = Pt(10)
            r_s1 = p_sub.add_run(f"Reporte Digital y Comparativo  •  Fecha: {fecha_str}")
            r_s1.bold = True; r_s1.font.size = Pt(9.5); r_s1.font.color.rgb = RGBColor(46, 125, 50)

            if perfiles:
                hp = doc_o.add_heading("Perfiles Indexados en Redes Públicas", level=2)
                hp.runs[0].font.color.rgb = RGBColor(11, 79, 108)
                tp = doc_o.add_table(rows=1, cols=4)
                for j, htxt in enumerate(["RED", "USUARIO / @HANDLE", "NOMBRE INDEXADO", "ENLACE CLICABLE"]):
                    r = tp.rows[0].cells[j].paragraphs[0].add_run(htxt)
                    r.bold = True; r.font.size = Pt(8.5); r.font.color.rgb = RGBColor(11, 79, 108)
                for p in perfiles:
                    rc = tp.add_row().cells
                    rc[0].paragraphs[0].add_run(p["Red"]).font.size = Pt(8.5)
                    r_u = rc[1].paragraphs[0].add_run(p["Usuario / @Handle"])
                    r_u.bold = True; r_u.font.size = Pt(8.5); r_u.font.color.rgb = RGBColor(46, 125, 50)
                    rc[2].paragraphs[0].add_run(p["Nombre Indexado"][:60]).font.size = Pt(8)
                    _add_hyperlink_docx(rc[3].paragraphs[0], p["Enlace Público"], "Abrir perfil")

            hh = doc_o.add_heading(f"Coincidencias y Comparativo ({len(hallazgos)} hallazgos)", level=2)
            hh.runs[0].font.color.rgb = RGBColor(11, 79, 108)
            th = doc_o.add_table(rows=1, cols=3)
            anchos_h = [Inches(1.15), Inches(4.55), Inches(1.4)]
            for j, htxt in enumerate(["FOTO", "DETALLE Y PRECIO / MARCA", "MATCH Y ENLACE"]):
                th.rows[0].cells[j].width = anchos_h[j]
                r = th.rows[0].cells[j].paragraphs[0].add_run(htxt)
                r.bold = True; r.font.size = Pt(8.5); r.font.color.rgb = RGBColor(46, 125, 50)

            for idx_h, h in enumerate(hallazgos[:40]):
                rc = th.add_row().cells
                for j in range(3): rc[j].width = anchos_h[j]
                if idx_h in imgs_bytes_map:
                    rc[0].paragraphs[0].add_run().add_picture(io.BytesIO(imgs_bytes_map[idx_h]), width=Inches(0.95))
                else:
                    rc[0].paragraphs[0].add_run("[Web]").font.size = Pt(8)
                p_b = rc[1].paragraphs[0]
                rt = p_b.add_run(f"{h['titulo']}\n")
                rt.bold = True; rt.font.size = Pt(9); rt.font.color.rgb = RGBColor(11, 79, 108)
                pr_str = f" • 💰 {h['precio_txt']}" if h.get("precio_txt") else ""
                rm = p_b.add_run(f"{h.get('marca', h['fuente'])} • {h['motor']}{pr_str}\n")
                rm.font.size = Pt(8); rm.font.color.rgb = RGBColor(46, 125, 50)
                if h["snippet"]: p_b.add_run(h["snippet"][:160]).font.size = Pt(8)
                p_a = rc[2].paragraphs[0]
                rk = p_a.add_run(f"Match: {h['match']}%\n")
                rk.bold = True; rk.font.size = Pt(9); rk.font.color.rgb = RGBColor(46, 125, 50)
                _add_hyperlink_docx(p_a, h["link"], "Abrir sitio web")

            w_buf = io.BytesIO(); doc_o.save(w_buf)
            x_buf = io.BytesIO()
            with pd.ExcelWriter(x_buf, engine="openpyxl") as xw:
                pd.DataFrame(hallazgos).drop(columns=["img"], errors="ignore").to_excel(xw, sheet_name="Coincidencias", index=False)
                if perfiles: pd.DataFrame(perfiles).to_excel(xw, sheet_name="Redes_Sociales", index=False)
            return html_doc.encode("utf-8"), w_buf.getvalue(), x_buf.getvalue()
# FIN BLOQUE 3 (PARTE 2B - 2A)
# BLOQUE 3 (PARTE 2B - 2B)
        def _guardar_en_downloads(objetivo, html_bytes, docx_bytes, xlsx_bytes, sufijo_ord=""):
            nom_limpio = re.sub(r'[\\/*?:"<>|]', '', objetivo.upper()).strip() or "GENERAL"
            carpeta_dest = os.path.join(os.path.expanduser("~"), "Downloads", f"CARPETA DE BUSQUEDA DE {nom_limpio}")
            os.makedirs(carpeta_dest, exist_ok=True)
            ts_str = datetime.now().strftime("%Y%m%d_%H%M")
            slug = nom_limpio.replace(" ", "_")[:30]
            tag = f"_{sufijo_ord}" if sufijo_ord else ""
            with open(os.path.join(carpeta_dest, f"Reporte_Digital_{slug}{tag}_{ts_str}.html"), "wb") as fh: fh.write(html_bytes)
            with open(os.path.join(carpeta_dest, f"Informe_Word_{slug}{tag}_{ts_str}.docx"), "wb") as fd: fd.write(docx_bytes)
            with open(os.path.join(carpeta_dest, f"Base_Datos_{slug}{tag}_{ts_str}.xlsx"), "wb") as fx: fx.write(xlsx_bytes)
            return carpeta_dest

        orden_sel = st.selectbox(
            "📊 Ordenar resultados por:",
            ["🎯 Mayor coincidencia (Match %)", "💲 Precio: Menor a Mayor", "💰 Precio: Mayor a Menor", "🏷️ Marca / Tienda (A - Z)", "⭐ Combinación: Marca + Menor Precio"],
            key="ord_res_tab1"
        )
        res_ord = list(res_cache)
        if orden_sel == "💲 Precio: Menor a Mayor":
            res_ord.sort(key=lambda x: (x.get("precio_num", 0) == 0, x.get("precio_num", 0)))
        elif orden_sel == "💰 Precio: Mayor a Menor":
            res_ord.sort(key=lambda x: x.get("precio_num", 0), reverse=True)
        elif orden_sel == "🏷️ Marca / Tienda (A - Z)":
            res_ord.sort(key=lambda x: _norm(x.get("marca", x.get("fuente", ""))))
        elif orden_sel == "⭐ Combinación: Marca + Menor Precio":
            res_ord.sort(key=lambda x: (_norm(x.get("marca", x.get("fuente", ""))), x.get("precio_num", 0) == 0, x.get("precio_num", 0)))

        mapa_suf = {"🎯 Mayor coincidencia (Match %)": "COINCIDENCIA", "💲 Precio: Menor a Mayor": "PRECIO_MENOR_MAYOR", "💰 Precio: Mayor a Menor": "PRECIO_MAYOR_MENOR", "🏷️ Marca / Tienda (A - Z)": "MARCA", "⭐ Combinación: Marca + Menor Precio": "MARCA_Y_PRECIO"}
        suf_act = mapa_suf.get(orden_sel, "ORDEN")

        if st.session_state.get("guardar_auto_flag", False):
            hb, db, xb = _construir_reportes_osint(obj_cache, perf_cache, res_ord)
            st.session_state["html_bytes_cache"], st.session_state["docx_bytes_cache"], st.session_state["xlsx_bytes_cache"] = hb, db, xb
            try:
                st.session_state["ruta_guardada_cache"] = _guardar_en_downloads(obj_cache, hb, db, xb, suf_act)
            except Exception:
                st.session_state["ruta_guardada_cache"] = ""
            st.session_state["guardar_auto_flag"] = False

        if st.session_state.get("ruta_guardada_cache"):
            st.success(f"📁 **Carpeta creada automáticamente en:** `{st.session_state['ruta_guardada_cache']}` (HTML clicable + Word + Excel).")

        g1, g2, g3, g4 = st.columns(4)
        slug_dl = re.sub(r'[\\/*?:"<>|]', '', obj_cache.upper()).strip().replace(" ", "_")[:25] or "BUSQUEDA"
        if g1.button(f"💾 Guardar orden ({suf_act})", use_container_width=True, key="btn_re_guardar"):
            hb, db, xb = _construir_reportes_osint(obj_cache, perf_cache, res_ord)
            st.session_state["html_bytes_cache"], st.session_state["docx_bytes_cache"], st.session_state["xlsx_bytes_cache"] = hb, db, xb
            ruta_re = _guardar_en_downloads(obj_cache, hb, db, xb, suf_act)
            st.success(f"✅ Guardado con orden **{orden_sel}** en: `{ruta_re}`")
        g2.download_button("🌐 Descargar HTML", st.session_state.get("html_bytes_cache", b""), f"Reporte_{slug_dl}_{suf_act}.html", mime="text/html", use_container_width=True)
        g3.download_button("📄 Descargar Word", st.session_state.get("docx_bytes_cache", b""), f"Informe_{slug_dl}_{suf_act}.docx", mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document", use_container_width=True)
        g4.download_button("📊 Descargar Excel", st.session_state.get("xlsx_bytes_cache", b""), f"Datos_{slug_dl}_{suf_act}.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", use_container_width=True)

        if perf_cache:
            st.success(f"🔎 Se encontraron **{len(perf_cache)} coincidencias indexadas** en redes públicas:")
            st.dataframe(pd.DataFrame(perf_cache), use_container_width=True, hide_index=True, column_config={"Enlace Público": st.column_config.LinkColumn("Abrir Perfil", display_text="🔗 Abrir Perfil")})

        if res_ord:
            st.markdown(f"### 📋 Resultados ({len(res_ord)} hallazgos — Orden: {orden_sel})")
            for r_it in res_ord[:40]:
                with st.container(border=True):
                    rc1, rc2, rc3 = st.columns([1.0, 3.3, 1.1])
                    if r_it["img"]: rc1.image(r_it["img"], use_container_width=True)
                    else: rc1.markdown("🔎 *Web*")
                    rc2.markdown(f"**{traducir(r_it['titulo'], cod_idioma)}**")
                    pr_badge = f" • 💰 **{r_it['precio_txt']}**" if r_it.get("precio_txt") else ""
                    rc2.caption(f"🏷️ {r_it.get('marca', r_it['fuente'])} • ⚙️ {r_it['motor']}{pr_badge}")
                    if r_it["snippet"]: rc2.write(traducir(r_it["snippet"], cod_idioma))
                    if crit_cache: rc3.metric("Match", f"{r_it['match']}%")
                    rc3.link_button("Abrir enlace", r_it["link"], use_container_width=True)

        if imgs_cache:
            st.markdown("#### 🧭 Lanzador Directo a los 10 Motores Visuales por Foto")
            for nom_f, url_f in imgs_cache:
                enc_u = quote(url_f, safe="")
                st.caption(f"**{nom_f}:** *(TinEye, Bing y SauceNAO cargan la foto solos; en los demás solo arrástrala)*")
                mv1, mv2 = st.columns(5), st.columns(5)
                mv1[0].link_button("👁️ TinEye", f"https://tineye." + f"com/search?url={enc_u}", use_container_width=True)
                mv1[1].link_button("🔷 Bing Visual", f"https://www.bing." + f"com/images/search?view=detailv2&iss=sbi&q=imgurl:{enc_u}", use_container_width=True)
                mv1[2].link_button("🎨 SauceNAO", f"https://saucenao." + f"com/search.php?url={enc_u}", use_container_width=True)
                mv1[3].link_button("🔎 Copyseeker", "https://copyseeker." + "net/", use_container_width=True)
                mv1[4].link_button("📌 Pinterest Lens", "https://www.pinterest." + "com/", use_container_width=True)
                mv2[0].link_button("🇨🇳 Baidu Images", "https://graph.baidu." + "com/pcpage/index?tpl_from=pc", use_container_width=True)
                mv2[1].link_button("🇨🇳 Sogou Pic", "https://pic.sogou." + "com/", use_container_width=True)
                mv2[2].link_button("🧬 Lenso.ai", "https://lenso." + "ai/", use_container_width=True)
                mv2[3].link_button("👤 PimEyes", "https://pimeyes." + "com/en", use_container_width=True)
                mv2[4].link_button("🪪 FaceCheck.ID", "https://facecheck." + "id/", use_container_width=True)

        if qtrad_cache or imgs_cache:
            q_enc = quote(qtrad_cache)
            st.markdown("#### 🌐 Rastreo Rápido en Redes Sociales y Brave Search (1 Clic)")
            os1, os2, os3, os4, os5 = st.columns(5)
            os1.link_button("📸 Instagram", f"https://www.google." + f"com/search?q=site:instagram.com+{q_enc}", use_container_width=True)
            os2.link_button("📘 Facebook", f"https://www.google." + f"com/search?q=site:facebook.com+{q_enc}", use_container_width=True)
            os3.link_button("💼 LinkedIn", f"https://www.google." + f"com/search?q=site:linkedin.com+{q_enc}", use_container_width=True)
            os4.link_button("🎵 TikTok", f"https://www.google." + f"com/search?q=site:tiktok.com+{q_enc}", use_container_width=True)
            os5.link_button("🦁 Brave Web", f"https://search.brave." + f"com/search?q={q_enc}", use_container_width=True)
# FIN BLOQUE 3 (PARTE 2B - 2B)
# FIN BLOQUE 3
# BLOQUE 4
def idioma_pais_destino(texto_ubicacion):
    p = texto_ubicacion.lower()
    mapa_global = {
        "hungria": "hu", "hungría": "hu", "hungary": "hu", "budapest": "hu", "pecs": "hu", "pécs": "hu", "szekszard": "hu", "szekszárd": "hu",
        "gyor": "hu", "győr": "hu", "balaton": "hu", "debrecen": "hu", "szeged": "hu", "baranya": "hu", "tolna": "hu",
        "belgica": "fr", "bélgica": "fr", "belgium": "fr", "bruselas": "fr", "brussels": "fr", "bruxelles": "fr", "amberes": "nl", "antwerp": "nl", "gante": "nl",
        "dinamarca": "da", "denmark": "da", "copenhague": "da", "copenhagen": "da", "kobenhavn": "da", "aarhus": "da",
        "paises bajos": "nl", "países bajos": "nl", "holanda": "nl", "netherlands": "nl", "amsterdam": "nl", "rotterdam": "nl", "la haya": "nl",
        "suecia": "sv", "sweden": "sv", "estocolmo": "sv", "stockholm": "sv", "noruega": "no", "norway": "no", "oslo": "no", "finlandia": "fi", "finland": "fi", "helsinki": "fi",
        "suiza": "de", "switzerland": "de", "zurich": "de", "zúrich": "de", "basilea": "de", "berna": "de", "ginebra": "fr", "lausana": "fr", "lugano": "it",
        "alemania": "de", "germany": "de", "berlin": "de", "munich": "de", "múnich": "de", "hamburgo": "de", "frankfurt": "de", "austria": "de", "viena": "de",
        "rusia": "ru", "russia": "ru", "moscu": "ru", "moscú": "ru", "san petersburgo": "ru", "kazan": "ru", "sochi": "ru", "novosibirsk": "ru",
        "grecia": "el", "greece": "el", "atenas": "el", "athens": "el", "tesalonica": "el", "creta": "el", "mykonos": "el", "santorini": "el",
        "chequia": "cs", "czech": "cs", "praga": "cs", "brno": "cs", "eslovaquia": "sk", "slovakia": "sk", "bratislava": "sk",
        "polonia": "pl", "poland": "pl", "varsovia": "pl", "cracovia": "pl", "croacia": "hr", "croatia": "hr", "zagreb": "hr", "split": "hr", "dubrovnik": "hr",
        "serbia": "sr", "belgrado": "sr", "novi sad": "sr", "francia": "fr", "france": "fr", "paris": "fr", "lyon": "fr", "marsella": "fr", "niza": "fr",
        "italia": "it", "italy": "it", "roma": "it", "milan": "it", "florencia": "it", "portugal": "pt", "lisboa": "pt", "brasil": "pt", "brazil": "pt",
        "china": "zh-CN", "japon": "ja", "japan": "ja", "tokio": "ja", "corea": "ko", "korea": "ko", "seul": "ko",
        "dubai": "ar", "emiratos": "ar", "arabia": "ar", "egipto": "ar"
    }
    for k, cod in mapa_global.items():
        if k in p: return cod
    return "en"
# FIN BLOQUE 4
# BLOQUE 5
with tab3:
    st.subheader("🧭 Buscador Internacional Clásico & Openverse")
    col1, col2 = st.columns([1.1, 2.2])
    with col1:
        st.markdown("**1. Fotos y Motor Visual**")
        up_t3 = st.file_uploader("Subir fotos (Opcional)", type=["jpg", "jpeg", "png", "webp"], accept_multiple_files=True, key="t3_up")
        fotos_p = []
        if up_t3:
            for idx3, f3 in enumerate(up_t3[:4]):
                b3 = io.BytesIO()
                Image.open(f3).convert("RGB").save(b3, format="JPEG", quality=90)
                fotos_p.append((f"Foto {idx3+1}", b3.getvalue()))
        motor = st.selectbox("Motor Visual", ["Ambos (Google Lens + Yandex)", "Google Lens", "Yandex Images"], key="t3_mot")
        min_c = st.slider("Resultados por motor", 5, 30, 15, key="t3_minc")
        usar_ov = st.checkbox("🟢 Incluir Openverse (Imágenes libres / CC)", value=True, key="t3_ov")
        buscar_todos_idiomas = st.checkbox("🌍 Traducir búsqueda al idioma del destino", value=True, key="t3_tr")

    with col2:
        st.markdown("**2. Filtros Internacionales y Específicos (Todos opcionales)**")
        ca, cb = st.columns(2)
        nombre = ca.text_input("Nombre / Qué buscas", placeholder="Ej. Hotel, Casa en venta, Plomero, Juan Pérez...", key="t3_nom")
        tipo = ca.text_input("Especialidad / Marca / Campus", placeholder="Ej. 4 estrellas, Urgente 24h, UVM...", key="t3_tip")
        tel = ca.text_input("Teléfono / WhatsApp", placeholder="Ej. +36 1 234 5678 / 5512345678", key="t3_tel")
        correo = cb.text_input("Correo electrónico", placeholder="Ej. contacto@empresa.com", key="t3_cor")
        url_soc = cb.text_input("URL específica / Sitio", placeholder="Ej. facebook.com", key="t3_url")
        alias_raw = cb.text_input("Alias / Nicknames (Hasta 6 por comas)", placeholder="Ej. @alias1, alias2, alias3", key="t3_ali")

        pais_busq, estado, ciudad, zona = selector_ubicacion("tab3_cls")

        filtros_inm, q_inm = ({}, "")
        if "Inmuebles" in cat:
            filtros_inm, q_inm = selector_filtros_inmueble("tab3_cls", pais_busq)

        cp1, cp2, cp3 = st.columns(3)
        p_min = cp1.number_input("Precio Mínimo", min_value=0, value=0, step=100, key="t3_pmin")
        p_max = cp2.number_input("Precio Máximo", min_value=0, value=0, step=100, key="t3_pmax")
        antig = cp3.selectbox("Antigüedad máxima", ["Cualquier fecha", "Último año (12 meses)", "Último mes", "Última semana"], key="t3_ant")

        cd1, cd2, cd3 = st.columns(3)
        edad = cd1.text_input("Edad", placeholder="Ej. 21 años", key="t3_edad")
        gen = cd2.selectbox("Género", ["No especificar", "Mujer", "Hombre", "Otro"], key="t3_gen")
        nac = cd3.text_input("Nacionalidad", placeholder="Ej. Húngaro, Mexicano", key="t3_nac")

        desc_raw = st.text_area("Descripción adicional", placeholder="Otros detalles...", height=55, key="t3_desc")
        desc = f"{desc_raw} {q_inm}".strip()
        donde = st.selectbox("3. Alcance:", ["Todo Internet (Incluye Facebook, Instagram, TikTok, X, etc.)", "📱 Solo Redes Sociales (Facebook, Instagram, TikTok, Snapchat, X, Telegram, Tumblr)", "Portales Inmobiliarios", "Solo Documentos PDF"], key="t3_donde")
        redes_esp = st.multiselect("Redes específicas (vacío = todas):", ["facebook.com", "instagram.com", "tiktok.com", "snapchat.com", "x.com", "twitter.com", "t.me", "tumblr.com", "pinterest.com", "linkedin.com", "youtube.com"], key="t3_redes") if "Solo Redes Sociales" in donde else []
# FIN BLOQUE 5
# BLOQUE 6
    def subir(b_img, k_img):
        try:
            r = requests.post("https://api.imgbb." + "com/1/upload", params={"key": k_img}, files={"image": b_img}, timeout=15).json()
            return r.get("data", {}).get("url", "")
        except Exception:
            return ""

    def pais(url_p):
        net = urlparse(url_p).netloc.lower()
        tlds = {".mx": "México", ".es": "España", ".ar": "Argentina", ".co": "Colombia", ".cl": "Chile", ".pe": "Perú", ".br": "Brasil", ".uk": "Reino Unido", ".de": "Alemania", ".fr": "Francia", ".it": "Italia", ".ru": "Rusia", ".jp": "Japón", ".cn": "China", ".hu": "Hungría", ".ca": "Canadá"}
        for ext_t, nom_t in tlds.items():
            if net.endswith(ext_t):
                return nom_t
        return "Global / .com"

    def ext_img(val_img):
        if isinstance(val_img, dict):
            return val_img.get("src", val_img.get("url", ""))
        return str(val_img) if val_img else ""

    def brave_web(q_b, k_b, lim_b=15):
        if not k_b:
            return []
        try:
            r = requests.get("https://search.brave." + "com/res/v1/web/search", headers={"Accept": "application/json", "X-Subscription-Token": k_b}, params={"q": q_b, "count": lim_b}, timeout=10)
            if r.status_code == 200 and r.text.strip():
                return r.json().get("web", {}).get("results", [])
        except Exception:
            pass
        return []

    if st.button("🚀 Ejecutar Búsqueda Internacional Unificada", type="primary", use_container_width=True, key="btn_tab3_cls"):
        if not s_key and not b_key:
            st.error("⚠️ Ingresa tu llave de SerpApi o Brave Search a la izquierda.")
        else:
            als = [a.strip() for a in alias_raw.split(",") if a.strip()][:6]
            q_al = f'"{als[0]}"' if len(als) == 1 else ("(" + " OR ".join([f'"{a}"' for a in als]) + ")" if len(als) > 1 else "")
            gv = gen if gen != "No especificar" else ""
            rp = f"{p_min}..{p_max}" if (p_min > 0 and p_max > 0) else (f"desde {p_min}" if p_min > 0 else (f"hasta {p_max}" if p_max > 0 else ""))
            d_esp = [nombre, tipo, q_al, tel, correo, url_soc, pais_busq, estado, ciudad, zona, edad, gv, nac, rp, desc]
            if not fotos_p and not any(d_esp):
                st.warning("⚠️ Sube al menos una foto o llena algún dato.")
            else:
                with st.spinner(f"Buscando en múltiples idiomas (mínimo {min_c} coincidencias)..."):
                    api = "https://serpapi." + "com/search"
                    mapa, u_sub = {}, []
                    def add_r(lk, ori, tit, fte, img="", res_s="", fec="", pre="Ver sitio", mon=""):
                        if "Solo Redes Sociales" in donde:
                            doms = redes_esp if redes_esp else ["facebook.com", "fb.com", "instagram.com", "tiktok.com", "snapchat.com", "x.com", "twitter.com", "t.me", "tumblr.com", "pinterest.com", "linkedin.com", "youtube.com"]
                            if not any(d in lk.lower() for d in doms): return
                        if lk in mapa:
                            if ori not in mapa[lk]["origen"]: mapa[lk]["origen"] = f"🔥 CONFIRMADA ({mapa[lk]['origen']} + {ori})"
                        else:
                            tit_trad = traducir(tit, cod_idioma) if tit else "Resultado"
                            mapa[lk] = {"origen": ori, "titulo": tit_trad, "enlace": lk, "fuente": fte, "img": img, "pais": pais(lk), "resol": res_s, "fecha": fec, "precio": pre, "moneda": mon}

                    for nf, bf in fotos_p:
                        if not i_key:
                            st.warning("⚠️ Falta llave ImgBB para subir foto.")
                            break
                        iu = subir(bf, i_key)
                        if not iu: continue
                        u_sub.append((nf, iu))
                        if ("Yandex" in motor or "Ambos" in motor) and s_key:
                            dy = requests.get(api, params={"engine": "yandex_images", "url": iu, "api_key": s_key}).json()
                            for it in ((dy.get("image_results", []) or []) + (dy.get("similar_images", []) or []))[:min_c]:
                                lk = it.get("link", it.get("url", "#"))
                                oi = it.get("original_image", {})
                                rs = f"{oi.get('width','')}x{oi.get('height','')}" if isinstance(oi, dict) else ""
                                add_r(lk, f"{nf} • 🇷🇺 Yandex", it.get("title", "Yandex"), it.get("source", urlparse(lk).netloc), ext_img(it.get("thumbnail", "")), rs)
                        if ("Google" in motor or "Ambos" in motor) and s_key:
                            dg = requests.get(api, params={"engine": "google_lens", "url": iu, "api_key": s_key, "hl": cod_idioma}).json()
                            for it in ((dg.get("exact_matches", []) or []) + (dg.get("visual_matches", []) or []))[:min_c]:
                                lk = it.get("link", "#")
                                pi = it.get("price", {})
                                rs = f"{it.get('width','')}x{it.get('height','')}" if it.get("width") else ""
                                add_r(lk, f"{nf} • 🌐 Lens", it.get("title", "Lens"), it.get("source", urlparse(lk).netloc), ext_img(it.get("thumbnail", "")), rs, it.get("date", ""), pi.get("extracted_value", "N/A"), pi.get("currency", ""))
# FIN BLOQUE 6
# BLOQUE 7
                    if u_sub:
                        st.subheader("🧭 Lanzador Directo a los Otros 10 Motores (1 Clic, 0 Créditos)")
                        for nf, iu in u_sub:
                            st.markdown(f"**Para {nf}:** *(TinEye, Bing y SauceNAO cargan la foto solos; en los demás solo arrástrala)*")
                            enc = quote(iu, safe="")
                            r1, r2 = st.columns(5), st.columns(5)
                            r1[0].link_button("👁️ TinEye", "https://tineye." + "com/search?url=" + enc, use_container_width=True)
                            r1[1].link_button("🔷 Bing Visual", "https://www.bing." + "com/images/search?view=detailv2&iss=sbi&form=SBIIRP&sbisrc=UrlPaste&q=imgurl:" + enc, use_container_width=True)
                            r1[2].link_button("🎨 SauceNAO", "https://saucenao." + "com/search.php?url=" + enc, use_container_width=True)
                            r1[3].link_button("🔎 Copyseeker", "https://copyseeker." + "net/", use_container_width=True)
                            r1[4].link_button("📌 Pinterest Lens", "https://www.pinterest." + "com/", use_container_width=True)
                            r2[0].link_button("🇨🇳 Baidu Images", "https://graph.baidu." + "com/pcpage/index?tpl_from=pc", use_container_width=True)
                            r2[1].link_button("🇨🇳 Sogou Pic", "https://pic.sogou." + "com/", use_container_width=True)
                            r2[2].link_button("🧬 Lenso.ai", "https://lenso." + "ai/", use_container_width=True)
                            r2[3].link_button("👤 PimEyes", "https://pimeyes." + "com/en", use_container_width=True)
                            r2[4].link_button("🪪 FaceCheck.ID", "https://facecheck." + "id/", use_container_width=True)

                    if usar_ov and (nombre or tipo or desc):
                        q_ov = quote(traducir(" ".join([x for x in [nombre, tipo, desc] if x]), "en"))
                        try:
                            for it in requests.get("https://api.openverse." + f"org/v1/images/?q={q_ov}&page_size=20", timeout=6).json().get("results", []):
                                lk = it.get("foreign_landing_url", it.get("url", "#"))
                                add_r(lk, "🟢 Openverse", it.get("title", "Openverse"), it.get("source", "Openverse"), it.get("thumbnail", ""), f"{it.get('width','')}x{it.get('height','')}", "", "Libre / CC", "Gratis")
                        except: pass
# FIN BLOQUE 7
# BLOQUE 8
                    if any(d_esp):
                        ql = [p for p in d_esp if p]
                        if "Documentos PDF" in cat or "Documentos PDF" in donde: ql.append("filetype:pdf")
                        if "Solo Redes Sociales" in donde:
                            doms = redes_esp if redes_esp else ["facebook.com", "instagram.com", "tiktok.com", "snapchat.com", "x.com", "t.me", "tumblr.com", "pinterest.com"]
                            ql.append("(" + " OR ".join([f"site:{d}" for d in doms]) + ")")
                        elif "Inmobiliarios" in donde or "Casas" in cat: ql.append("(inmuebles OR real estate OR renta OR venta)")
                        elif "Empleos" in cat: ql.append("(vacante OR job OR empleo OR sueldo)")
                        qf_base = " ".join(ql).strip()
                        consultas = [qf_base]
                        if buscar_todos_idiomas:
                            lang_dest = idioma_pais_destino(f"{pais_busq} {estado} {ciudad} {zona} {nombre}")
                            for lg in set(["en", lang_dest]):
                                q_tr = traducir(qf_base, lg)
                                if q_tr and q_tr.lower() != qf_base.lower(): consultas.append(q_tr)
                        tbs_m = {"Último año (12 meses)": "qdr:y", "Último mes": "qdr:m", "Última semana": "qdr:w"}
                        if s_key:
                            for q_actual in consultas:
                                pt = {"engine": "google", "q": q_actual, "api_key": s_key, "hl": cod_idioma, "num": min_c}
                                if antig in tbs_m: pt["tbs"] = tbs_m[antig]
                                for it in requests.get(api, params=pt).json().get("organic_results", []):
                                    snip = traducir(it.get("snippet", "")[:70], cod_idioma)
                                    add_r(it.get("link", "#"), f"🔎 Google ({cat})", it.get("title", "Resultado"), urlparse(it.get("link", "#")).netloc, "", "", it.get("date", ""), snip, "Info")
                        for it in brave_web(consultas[-1], b_key, min_c):
                            desc_b = traducir(it.get("description", "")[:70], cod_idioma)
                            add_r(it.get("url", "#"), "🦁 Brave Search", it.get("title", "Brave"), urlparse(it.get("url", "#")).netloc, "", "", it.get("age", ""), desc_b, "Info")

                    res = list(mapa.values())
                    if not res: st.info("Sin coincidencias exactas. Prueba ampliando filtros o usando los botones directos.")
                    else:
                        st.success(f"✅ {len(res)} resultados únicos unificados.")
                        cols = st.columns(3)
                        for i, it in enumerate(res):
                            with cols[i % 3]:
                                with st.container(border=True):
                                    st.caption(f"📌 **{it['origen']}**")
                                    if it["img"]: st.image(it["img"], use_container_width=True)
                                    st.markdown(f"**{it['titulo']}**")
                                    meta = f"🌐 {it['fuente']} | 📍 {it['pais']}"
                                    if it["resol"] and it["resol"] != "x": meta += f" | 📐 {it['resol']}"
                                    if it["fecha"]: meta += f" | 📅 {it['fecha']}"
                                    st.caption(meta)
                                    st.caption(f"💰 {it['moneda']} {it['precio']}")
                                    st.link_button("🔗 Abrir sitio", it["enlace"], use_container_width=True)
                        buf = io.BytesIO()
                        with pd.ExcelWriter(buf, engine="openpyxl") as w: pd.DataFrame(res).to_excel(w, index=False)
                        st.download_button("📥 Descargar Excel Completo", buf.getvalue(), "universal_finder_resultados.xlsx", key="dl_xlsx_tab3")
# FIN BLOQUE 8
# BLOQUE 9 (PARTE 1)
with tab2:
    st.subheader("📊 Real Estate & Market Study — by Luis Martínez Botello & Binder Mobi")
    cm1, cm2, cm3 = st.columns([1.0, 1.3, 1.2])
    oper = cm1.selectbox("Operación:", ["Venta", "Renta", "Contratación / Servicio"], key="t2_oper")
    cliente_m = cm2.text_input("👤 Nombre del Propietario / Cliente", placeholder="", key="t2_cli")
    asesor = cm3.text_input("🧑‍💼 Asesor Colaborador (Opcional)", placeholder="", key="t2_ase")

    with st.container(border=True):
        st.markdown("#### 🏷️ 1. Tipo de Propiedad / Estudio (Selección única)")
        cat_sel = st.radio(
            "Categoría:",
            ["🏠 Residencial", "🏪 Comercial", "🏭 Industrial", "📦 Otro"],
            horizontal=True,
            key="t2_cat_radio"
        )
        subtipos_map = {
            "🏠 Residencial": ["Casa", "Casa en condominio", "Departamento", "Habitación", "Quinta", "Rancho", "Terreno", "Villa"],
            "🏪 Comercial": ["Bodega comercial", "Casa con uso de suelo", "Edificio", "Huerta", "Local comercial", "Local en centro comercial", "Oficina", "Terreno comercial"],
            "🏭 Industrial": ["Bodega industrial", "Nave industrial", "Terreno industrial"],
            "📦 Otro": ["Servicios (Plomero, Carpintero, etc.)", "Productos / Vehículos", "Otro"]
        }
        t_est = st.radio(
            "Selecciona el tipo específico (una sola opción):",
            subtipos_map[cat_sel],
            horizontal=True,
            key="t2_subtipo_radio"
        )

    with st.container(border=True):
        st.markdown("#### 📍 2. Ubicación, Geolocalización y Medidas del Inmueble")
        pais_p, est_p, mun_p, col_p = selector_ubicacion("prop")
        calle_prop = st.text_input("🏠 Calle y Número (Exterior / Interior)", placeholder="", key="calle_prop")

        geo_lat, geo_lon, geo_link = None, None, ""
        if pais_p and pais_p in MAPA_PAISES:
            df_geo_p = _cargar_df_postal(MAPA_PAISES[pais_p])
            if df_geo_p is not None and not df_geo_p.empty:
                sub_g = df_geo_p.copy()
                if col_p:
                    c_clean_g = re.sub(r'\(?CP\s*[0-9A-Za-z\-]+(?:\s+OR\s+CP\s*[0-9A-Za-z\-]+)*\)?', '', col_p).replace('"', '').replace('(', '').replace(')', '').split(" OR ")[0].strip()
                    if c_clean_g:
                        m_g = sub_g[sub_g["place_name"].apply(_norm).str.contains(_norm(c_clean_g), na=False)]
                        if not m_g.empty: sub_g = m_g
                elif mun_p:
                    m_g = sub_g[sub_g["county_name"].apply(_norm).str.contains(_norm(mun_p.split(" de ")[0]), na=False)]
                    if not m_g.empty: sub_g = m_g
                if not sub_g["latitude"].dropna().empty:
                    geo_lat = float(sub_g["latitude"].dropna().iloc[0])
                    geo_lon = float(sub_g["longitude"].dropna().iloc[0])
                    geo_link = f"https://www.google." + f"com/maps?q={geo_lat},{geo_lon}"
                    st.caption(f"🛰️ **Geolocalización detectada:** Lat `{geo_lat:.5f}`, Lon `{geo_lon:.5f}` — [🗺️ Ver ubicación en Google Maps]({geo_link})")

        p1, p2, p3, p4, p5, p6, p7 = st.columns([1.0, 1.0, 1.0, 0.9, 0.9, 0.9, 1.1])
        m2_t = p1.number_input("m² Terreno", min_value=0, value=0, key="m2_t_prop")
        m2_c = p2.number_input("m² Construcción", min_value=0, value=0, key="m2_c_prop")
        m2_nocub = p3.number_input("Sup. no cubierta (m²)", min_value=0, value=0, key="m2_nc_prop")
        frente_p = p4.text_input("Frente (m)", placeholder="", key="frente_prop")
        fondo_p = p5.text_input("Fondo (m)", placeholder="", key="fondo_prop")
        ant_m = p6.number_input("Antigüedad (años)", min_value=0, max_value=120, value=0, key="ant_prop")
        cond_p = p7.selectbox("Condición", ["No especificar", "Nuevo / A estrenar", "Remodelado", "Buen estado", "Para remodelar"], key="cond_prop")

        tipo_piso = st.selectbox("Tipo de piso / acabado", ["No especificar", "Porcelanato", "Mármol", "Madera / Duela", "Piso laminado", "Loseta cerámica", "Concreto armado alta resistencia", "Piso epóxico industrial", "Cemento pulido"], key="tpiso_prop")

        detalles_especificos = []
        rec_prop, ban_comp = "No especificar", "No especificar"
# FIN BLOQUE 9 (PARTE 1)
# BLOQUE 9 (PARTE 2)
        if t_est in ["Casa", "Casa en condominio", "Departamento", "Habitación", "Quinta", "Rancho", "Villa", "Casa con uso de suelo", "Edificio"]:
            r1, r2, r3, r4, r5 = st.columns(5)
            rec_prop = r1.selectbox("Recámaras", ["No especificar", "Estudio", "1", "2", "3", "4", "5+"], key="rec_prop")
            ban_comp = r2.selectbox("Baños completos", ["No especificar", "1", "2", "3", "4", "5+"], help="Con regadera / tina", key="banc_prop")
            ban_med = r3.selectbox("Medios baños", ["0 (Ninguno)", "1", "2", "3+"], help="Sin regadera", key="banm_prop")
            est_prop = r4.selectbox("Estacionamientos", ["No especificar", "1", "2", "3", "4", "5+"], key="est_prop")
            nivel_piso = r5.selectbox("Cantidad de pisos / Nivel", ["No especificar", "Planta baja", "1er piso", "2do piso", "3er piso", "4to piso o superior", "Penthouse", "Una sola planta", "Dos plantas", "Tres o más niveles"], key="niv_prop")

            if rec_prop != "No especificar": detalles_especificos.append(f"{rec_prop} recámaras")
            if ban_comp != "No especificar": detalles_especificos.append(f"{ban_comp} baños completos")
            if ban_med != "0 (Ninguno)": detalles_especificos.append(f"{ban_med} medios baños")
            if est_prop != "No especificar": detalles_especificos.append(f"{est_prop} estacionamientos")
            if nivel_piso != "No especificar": detalles_especificos.append(f"en {nivel_piso}")

            if "mostrar_amen_res" not in st.session_state:
                st.session_state["mostrar_amen_res"] = False
            if st.checkbox("✨ Características y Amenidades (Activar si se requiere — Marca solo las que apliquen)", value=st.session_state["mostrar_amen_res"], key="chk_toggle_amen_res"):
                st.session_state["mostrar_amen_res"] = True
            else:
                st.session_state["mostrar_amen_res"] = False

            lista_ext = ["Balcón", "Terraza", "Roof garden", "Jardín", "Patio", "Parrilla / Asador", "Cisterna", "Riego por aspersión", "Garaje", "Estacionamiento techado", "Estacionamiento de visitas", "Facilidad para estacionarse", "Acceso a la playa", "Frente a la playa", "Frente al agua", "Vista al agua", "Vista al mar"]
            lista_int = ["Clóset", "Vestidor", "Dormitorio principal (con baño)", "Recámara en planta baja", "Estudio", "Cocina", "Cocina equipada", "Cocina integral", "Área de lavado", "Cuarto de servicio", "Conexión para lavadora", "Bodega", "Oficina"]
            lista_seg = ["Aire acondicionado", "Calefacción", "Chimenea", "Hidroneumático", "Panel solar", "Planta eléctrica", "Conmutador", "Fraccionamiento privado", "Portero", "Seguridad 12 horas", "Seguridad 24 horas", "Circuito cerrado", "Alarma", "Elevador", "Rampas", "Planta Baja", "Penthouse", "Una sola planta", "Dos plantas"]
            lista_rec = ["Alberca", "Jacuzzi", "Sauna", "Gimnasio", "Salón de usos múltiples", "Cine", "Fogatero", "Área de juegos infantiles", "Ludoteca", "Cancha de pádel", "Cancha de tenis", "Mascotas permitidas", "No se aceptan mascotas", "Permitido fumar", "Prohibido fumar"]

            if st.session_state["mostrar_amen_res"]:
                with st.container(border=True):
                    c_ext, c_int, c_seg, c_rec = st.columns(4)
                    with c_ext:
                        st.caption("**Exterior**")
                        for idx, item in enumerate(lista_ext):
                            st.checkbox(item, key=f"res_ext_{idx}")
                    with c_int:
                        st.caption("**Interior y Cocina**")
                        for idx, item in enumerate(lista_int):
                            st.checkbox(item, key=f"res_int_{idx}")
                    with c_seg:
                        st.caption("**Instalaciones y Seguridad**")
                        for idx, item in enumerate(lista_seg):
                            st.checkbox(item, key=f"res_seg_{idx}")
                    with c_rec:
                        st.caption("**Recreación y Políticas**")
                        for idx, item in enumerate(lista_rec):
                            st.checkbox(item, key=f"res_rec_{idx}")

                    am1, am2 = st.columns(2)
                    if am1.button("🧹 Limpiar", use_container_width=True, key="btn_amen_res_limpiar"):
                        for idx in range(len(lista_ext)): st.session_state[f"res_ext_{idx}"] = False
                        for idx in range(len(lista_int)): st.session_state[f"res_int_{idx}"] = False
                        for idx in range(len(lista_seg)): st.session_state[f"res_seg_{idx}"] = False
                        for idx in range(len(lista_rec)): st.session_state[f"res_rec_{idx}"] = False
                        st.rerun()
                    if am2.button("✅ OK", type="primary", use_container_width=True, key="btn_amen_res_ok"):
                        st.session_state["mostrar_amen_res"] = False
                        st.rerun()

            for idx, item in enumerate(lista_ext):
                if st.session_state.get(f"res_ext_{idx}", False): detalles_especificos.append(item)
            for idx, item in enumerate(lista_int):
                if st.session_state.get(f"res_int_{idx}", False): detalles_especificos.append(item)
            for idx, item in enumerate(lista_seg):
                if st.session_state.get(f"res_seg_{idx}", False): detalles_especificos.append(item)
            for idx, item in enumerate(lista_rec):
                if st.session_state.get(f"res_rec_{idx}", False): detalles_especificos.append(item)
# FIN BLOQUE 9 (PARTE 2)
# BLOQUE 9 (PARTE 3)
        elif t_est in ["Bodega comercial", "Bodega industrial", "Nave industrial"]:
            i1, i2, i3, i4, i5 = st.columns(5)
            altura_lib = i1.text_input("Altura libre (m)", placeholder="", key="alt_prop")
            ancho_pta = i2.text_input("Ancho portón (m)", placeholder="", key="apta_prop")
            alto_pta = i3.text_input("Alto portón (m)", placeholder="", key="hpta_prop")
            acceso_veh = i4.selectbox("Acceso vehicular", ["No especificar", "Tráiler 53 pies / Full", "Tortón", "Rabón", "Camioneta 3.5 Tons", "Solo autos / Van"], key="veh_prop")
            res_piso = i5.text_input("Resistencia piso (Ton/m²)", placeholder="", key="rpiso_prop")

            i6, i7, i8 = st.columns(3)
            inst_elec = i6.selectbox("Instalación eléctrica", ["No especificar", "Trifásica (220V / 440V)", "Trifásica con Subestación", "Bifásica", "Monofásica"], key="elec_prop")
            kva_prop = i7.text_input("Capacidad (KVA)", placeholder="", key="kva_prop")
            ban_ind = i8.selectbox("Baños / Vestidores", ["No especificar", "1 baño", "2 baños", "Batería de baños y regaderas"], key="bani_prop")

            if altura_lib.strip(): detalles_especificos.append(f"altura libre de {altura_lib.strip()}")
            if ancho_pta.strip() or alto_pta.strip(): detalles_especificos.append(f"portón de {ancho_pta.strip() or '?'} x {alto_pta.strip() or '?'}")
            if acceso_veh != "No especificar": detalles_especificos.append(f"acceso para {acceso_veh}")
            if res_piso.strip(): detalles_especificos.append(f"resistencia de piso {res_piso.strip()}")
            if inst_elec != "No especificar": detalles_especificos.append(f"instalación eléctrica {inst_elec}")
            if kva_prop.strip(): detalles_especificos.append(f"{kva_prop.strip()} contratados")
            if ban_ind != "No especificar": detalles_especificos.append(ban_ind)

            st.markdown("##### 🏭 Equipamiento Industrial (Marca solo lo que aplique)")
            lista_ind = ["Andén de carga", "Muelle de carga", "Rampa niveladora", "Rampa a nivel de piso",
                         "Patio de maniobras amplio", "Oficinas integradas", "Mezzanine", "Vigilancia / Parque industrial cerrado",
                         "Sistema contra incendios", "Cortina metálica eléctrica", "Techo termoacústico KR-18", "Planta eléctrica"]
            cols_ind = st.columns(3)
            for idx, item in enumerate(lista_ind):
                if cols_ind[idx % 3].checkbox(item, key=f"ind_chk_{idx}"): detalles_especificos.append(item)

        elif t_est in ["Local comercial", "Local en centro comercial", "Oficina"]:
            l1, l2, l3, l4 = st.columns(4)
            ubic_com = l1.selectbox("Ubicación comercial", ["No especificar", "A pie de calle / Avenida", "Esquina", "Dentro de Plaza Comercial", "Edificio Corporativo (Piso)"], key="ucom_prop")
            niv_com = l2.text_input("Piso / Nivel", placeholder="", key="nivc_prop")
            caj_com = l3.selectbox("Cajones clientes", ["No especificar", "1 a 3 cajones", "4 a 10 cajones", "Estacionamiento de plaza"], key="cajc_prop")
            ban_com = l4.selectbox("Sanitarios", ["No especificar", "1 baño privado", "2 baños", "Baños comunes de plaza/piso"], key="bancm_prop")

            if ubic_com != "No especificar": detalles_especificos.append(f"ubicado {ubic_com}")
            if niv_com.strip(): detalles_especificos.append(f"en {niv_com.strip()}")
            if caj_com != "No especificar": detalles_especificos.append(caj_com)
            if ban_com != "No especificar": detalles_especificos.append(ban_com)

            st.markdown("##### 🏪 Equipamiento Comercial / Oficina (Marca solo lo que aplique)")
            lista_com = ["A pie de calle", "En esquina", "Aparador / Vitrina", "Cortina metálica",
                         "Acceso independiente", "Rampas de acceso", "Elevador", "Uso de suelo comercial",
                         "Factibilidad alimentos", "Factibilidad alcohol", "Aire acondicionado", "Instalación trifásica",
                         "Planta eléctrica", "Conmutador", "Seguridad 24 horas", "Circuito cerrado",
                         "Alarma", "Estacionamiento de visitas", "Estacionamiento techado", "Bodega interna",
                         "Terraza comercial", "Cocineta"]
            cols_com = st.columns(3)
            for idx, item in enumerate(lista_com):
                if cols_com[idx % 3].checkbox(item, key=f"com_chk_{idx}"): detalles_especificos.append(item)

        elif t_est in ["Terreno", "Terreno comercial", "Terreno industrial", "Huerta"]:
            t1, t2, t3, t4 = st.columns(4)
            topo = t1.selectbox("Topografía", ["No especificar", "Plano", "Ascendente", "Descendente", "Irregular"], key="topo_prop")
            uso_s = t2.selectbox("Uso de suelo", ["No especificar", "Habitacional", "Comercial", "Industrial", "Mixto", "Agrícola / Ejidal"], key="uso_prop")
            reg_leg = t3.selectbox("Régimen legal", ["No especificar", "Escritura pública", "Régimen en condominio", "Ejidal / Comunal"], key="reg_prop")
            const_ex = t4.selectbox("Construcción existente", ["Sin construcción (Baldío)", "Construcción ligera / Tejabán", "Casa / Oficina aprovechable", "Bodega ligera", "Obra negra / Para demoler"], key="cex_prop")

            if topo != "No especificar": detalles_especificos.append(f"terreno {topo}")
            if uso_s != "No especificar": detalles_especificos.append(f"uso de suelo {uso_s}")
            if reg_leg != "No especificar": detalles_especificos.append(reg_leg)
            if const_ex != "Sin construcción (Baldío)": detalles_especificos.append(f"con {const_ex}")

            st.markdown("##### 🏞️ Servicios y Características del Terreno (Marca solo lo que aplique)")
            lista_ter = ["Cuenta con construcción existente", "Agua potable", "Luz / Energía eléctrica", "Drenaje",
                         "Gas natural", "Fibra óptica", "Alumbrado público", "Calle pavimentada",
                         "Banqueta y guarnición", "En esquina", "Dos frentes", "Frente a parque",
                         "Fraccionamiento privado", "Seguridad 24 horas", "Totalmente bardeado", "Cercado / Malla",
                         "Portón de acceso", "Uso de suelo mixto", "Vista panorámica", "Frente al agua / playa"]
            cols_ter = st.columns(3)
            for idx, item in enumerate(lista_ter):
                if cols_ter[idx % 3].checkbox(item, key=f"ter_chk_{idx}"): detalles_especificos.append(item)

        if frente_p.strip() or fondo_p.strip():
            detalles_especificos.insert(0, f"medidas {frente_p.strip() or '?'} frente x {fondo_p.strip() or '?'} fondo")
        if m2_nocub > 0:
            detalles_especificos.insert(0, f"{m2_nocub:,.0f} m² superficie no cubierta")
        if cond_p != "No especificar":
            detalles_especificos.append(f"condición: {cond_p}")
        if tipo_piso != "No especificar":
            detalles_especificos.append(f"piso de {tipo_piso}")

        car_m = st.text_input("Descripción adicional / Acabados especiales", placeholder="", key="desc_prop")
        if car_m.strip():
            detalles_especificos.append(car_m.strip())
        desc_completa_prop = ", ".join(detalles_especificos)
# FIN BLOQUE 9 (PARTE 3)
# BLOQUE 9 (PARTE 4)
    # ==================== SECCIÓN 3: CRITERIOS DE COMPARABLES (SIN DOBLE CAPTURA) ====================
    with st.container(border=True):
        st.markdown("#### 🔍 3. Criterios de Comparación en el Mercado")
        st.caption("Por defecto busca comparables con las **mismas características** en la **colonia de tu propiedad** y amplía automáticamente hasta **500 m a la redonda** si faltan anuncios.")

        c_opt1, c_opt2, c_opt3 = st.columns(3)
        radio_1000m = c_opt1.checkbox("🔭 Búsqueda profunda: ampliar radio hasta 1,000 m a la redonda", value=False, key="t2_rad1000")
        comparar_otra_zona = c_opt2.checkbox("🌍 Comparar contra otra colonia, ciudad o país", value=False, key="t2_comp_otra")
        incluir_remates = c_opt3.checkbox("⚖️ Incluir remates bancarios / adjudicadas", value=False, key="tab2_remates")

        trato_dir_t2 = st.radio(
            "🤝 Tipo de Operación / Vendedor en Comparables:",
            ["🔄 Ambas (Trato directo e Inmobiliarias — Default)", "👤 Solo Trato Directo / Dueño directo", "🏢 Solo Inmobiliarias / Asesores"],
            horizontal=True,
            key="t2_trato_dir"
        )

        if comparar_otra_zona:
            st.markdown("##### 📍 Ubicación destino para comparar contra tu propiedad:")
            pais_m, est_m, mun_m, col_m = selector_ubicacion("tab2")
        else:
            pais_m, est_m, mun_m, col_m = pais_p, est_p, mun_p, col_p

        filtros_m, q_inm_m = ({}, "")
        if cat_sel != "📦 Otro":
            filtros_m, q_inm_m = selector_filtros_inmueble("tab2", pais_m)

    def _colonias_cercanas_radio(pais_nom, mun_nom, col_texto, max_metros=500):
        """Busca colonias vecinas dentro de un radio en metros (500m o 1000m) usando coordenadas GPS reales."""
        iso_p = MAPA_PAISES.get(pais_nom, "")
        df_p = _cargar_df_postal(iso_p) if iso_p else None
        if df_p is None or df_p.empty or not col_texto:
            return []
        try:
            col_busq = col_texto.replace('"', '').replace('(', '').replace(')', '').split(" OR ")[0].strip()
            col_busq = re.sub(r'^CP\s*\S+\s*', '', col_busq).strip()
            if not col_busq:
                return []
            m_base = df_p[df_p["place_name"].apply(_norm).str.contains(_norm(col_busq), na=False)]
            if m_base.empty or m_base["latitude"].dropna().empty:
                return []
            lat0 = float(m_base["latitude"].dropna().iloc[0])
            lon0 = float(m_base["longitude"].dropna().iloc[0])
            sub_m = df_p.dropna(subset=["latitude", "longitude", "place_name"]).copy()
            dlat = (sub_m["latitude"] - lat0) * 111320
            dlon = (sub_m["longitude"] - lon0) * 111320 * 0.94
            sub_m["dist_m"] = (dlat**2 + dlon**2) ** 0.5
            vecinas = sub_m[(sub_m["dist_m"] > 10) & (sub_m["dist_m"] <= max_metros)].sort_values("dist_m")
            unicas = []
            for z in vecinas["place_name"].astype(str):
                z_clean = z.strip()
                if z_clean and _norm(z_clean) != _norm(col_busq) and z_clean not in unicas:
                    unicas.append(z_clean)
                if len(unicas) >= 5:
                    break
            return unicas
        except Exception:
            return []
# FIN BLOQUE 9 (PARTE 4)
# BLOQUE 9 (PARTE 5)
    if st.button("📈 Generar Estudio de Mercado y Reporte Word Ejecutivo", type="primary", use_container_width=True):
        if not s_key: st.error("⚠️ Ingresa tu llave de SerpApi a la izquierda.")
        elif not pais_m: st.warning("⚠️ Selecciona al menos el País en la ubicación.")
        else:
            radio_actual = 1000 if radio_1000m else 500
            msg_spin = f"Rastreando comparables limpios (colonia y radio {radio_actual}m), extrayendo m², fotos y armando Estudio Ejecutivo..."
            with st.spinner(msg_spin):
                es_mx = pais_m.lower() in ["mexico", "méxico"]
                lang_m = "es" if es_mx else idioma_pais_destino(f"{pais_m} {est_m} {mun_m} {col_m}")
                pref_tipo = t_est if cat_sel != "📦 Otro" else ""

                col_limpia = re.sub(r'\(?CP\s*[0-9A-Za-z\-]+(?:\s+OR\s+CP\s*[0-9A-Za-z\-]+)*\)?', '', col_m).replace('"', '').replace('(', '').replace(')', '').strip()
                mun_corto = mun_m.split(" de ")[0].strip() if mun_m else ""

                # Usar las mismas características capturadas arriba como criterios de búsqueda
                filtros_busq = []
                if rec_prop not in ["No especificar", "Estudio"]: filtros_busq.append(f"{rec_prop} recamaras")
                if ban_comp != "No especificar": filtros_busq.append(f"{ban_comp} banos")
                if "Trifásica" in desc_completa_prop: filtros_busq.append("trifasica")
                if "Tráiler" in desc_completa_prop: filtros_busq.append("trailer")
                if "Alberca" in desc_completa_prop: filtros_busq.append("alberca")
                if "Roof garden" in desc_completa_prop: filtros_busq.append("roof garden")

                if filtros_m.get("recamaras"): filtros_busq.append(f"{filtros_m['recamaras']} recamaras")
                if filtros_m.get("banos"): filtros_busq.append(f"{filtros_m['banos']} banos")
                if filtros_m.get("busqueda_general"): filtros_busq.append(filtros_m["busqueda_general"])
                if "Solo Trato Directo" in trato_dir_t2:
                    filtros_busq.append('("trato directo" OR "dueño directo" OR "particular") -inmobiliaria -"bienes raices"')
                elif "Solo Inmobiliarias" in trato_dir_t2:
                    filtros_busq.append('("inmobiliaria" OR "bienes raices" OR "asesor inmobiliario")')
                q_filt_limpio = " ".join(filtros_busq).strip()

                zona_base = " ".join([x for x in [col_limpia, mun_corto] if x]).strip() or (est_m or pais_m)
                zona_amp = " ".join([x for x in [mun_corto, est_m, ("" if es_mx else pais_m)] if x]).strip() or pais_m

                consultas_brutas = [
                    f"{pref_tipo} en {oper} {zona_base} {q_filt_limpio}".strip(),
                    f"{pref_tipo} en {oper} {zona_base}".strip()
                ]
                vecinas_radio = _colonias_cercanas_radio(pais_m, mun_m, col_m, max_metros=radio_actual)
                for vz in vecinas_radio[:3]:
                    consultas_brutas.append(f"{pref_tipo} en {oper} {vz} {mun_corto} {q_filt_limpio}".strip())
                    consultas_brutas.append(f"{pref_tipo} en {oper} {vz} {mun_corto}".strip())
                consultas_brutas.append(f"{pref_tipo} en {oper} {zona_amp}".strip())

                consultas_m = []
                for qb in consultas_brutas:
                    qt = traducir(qb, lang_m) if lang_m != "es" else qb
                    if cod_idioma != "es" and cod_idioma != lang_m:
                        qt = traducir(qb, cod_idioma)
                    if qt not in consultas_m:
                        consultas_m.append(qt)

                PALABRAS_REMATE = [
                    "remate", "remates", "remate bancario", "adjudicada", "adjudicado",
                    "recuperacion bancaria", "recuperación bancaria", "cesion de derechos",
                    "cesión de derechos", "en litigio", "foreclosure", "auction", "enchères",
                    "zwangsversteigerung", "торги", "аукцион"
                ]

                regs, enlaces_vistos = [], set()
                for qe in consultas_m:
                    if len(regs) >= 24:
                        break
                    raw_e = requests.get("https://serpapi." + "com/search", params={"engine": "google", "q": qe, "api_key": s_key, "hl": cod_idioma, "num": 40}).json().get("organic_results", [])
                    for it in raw_e:
                        lk = it.get("link", "")
                        if not lk or lk in enlaces_vistos:
                            continue
                        tit_raw = it.get("title", "")
                        snip_raw = it.get("snippet", "")
                        rich_txt = json.dumps(it.get("rich_snippet", {}), ensure_ascii=False)
                        foco_remate = f"{tit_raw} {snip_raw[:120]}".lower()

                        if not incluir_remates and any(pr in foco_remate for pr in PALABRAS_REMATE):
                            continue

                        txt = f"{tit_raw} {snip_raw} {rich_txt}"
                        txt_low = txt.lower()
                        vp = 0.0
                        mdp = re.findall(r'(?:[\$€£])?\s*([0-9]+(?:[.,][0-9]+)?)\s*(?:mdp|millones|million|mio)\b', txt_low)
                        if mdp:
                            vp = float(mdp[0].replace(",", ".")) * 1_000_000
                        else:
                            ps = re.findall(r'(?:[\$€£]|MXN|USD|EUR|BRL|HUF|CHF|PLN|CZK|RSD|RUB|DKK|SEK|NOK|CAD|AUD|R\$|kr\.?)\s*([0-9]{1,3}(?:[.,][0-9]{3})+|[0-9]{5,10})|([0-9]{1,3}(?:[.,][0-9]{3})+|[0-9]{5,10})\s*(?:MXN|USD|EUR|BRL|HUF|CHF|PLN|CZK|RSD|RUB|DKK|SEK|NOK|CAD|AUD|Ft|kr\.?)', txt)
                            if ps:
                                num_str = (ps[0][0] or ps[0][1]).replace(",", "").replace(".", "")
                                vp = float(num_str)
                        if vp >= 300:
                            enlaces_vistos.add(lk)
                            ms = re.findall(r'([0-9]{2,5}(?:[.,][0-9]+)?)\s*(?:m2|m²|mts2|mts²|mts\.?|metros|sqm|sq\.?\s?m|nm|qm)\b', txt_low)
                            vm = float(ms[0].replace(",", ".")) if ms else 0.0
                            m_rec = re.findall(r'([1-9])\s*(?:rec[aá]maras?|rec\.?|hab\.?|habitaciones|bedrooms?|chambres?)', txt_low)
                            m_ban = re.findall(r'([1-9](?:\.5)?)\s*(?:ba[ñn]os?|baths?|salles?\s+de\s+bain)', txt_low)
                            m_est = re.findall(r'([1-9])\s*(?:estac\.?|estacionamientos?|cocheras?|autos?|garages?|parking)', txt_low)
                            datos_ficha_comp = []
                            if vm > 0: datos_ficha_comp.append(f"{vm:,.0f} m²")
                            if m_rec: datos_ficha_comp.append(f"{m_rec[0]} rec.")
                            if m_ban: datos_ficha_comp.append(f"{m_ban[0]} baños")
                            if m_est: datos_ficha_comp.append(f"{m_est[0]} autos")

                            tit_t = traducir(tit_raw[:75], cod_idioma)
                            snip_t = traducir(snip_raw[:150], cod_idioma)
                            thumb = it.get("thumbnail", "")
                            regs.append({
                                "Título": tit_t, "Resumen": snip_t, "DatosFicha": " • ".join(datos_ficha_comp) if datos_ficha_comp else "Ver ficha en portal",
                                "Tipo": t_est, "Precio": vp, "m² Detectados": vm,
                                "Precio / m²": round(vp/vm, 2) if vm > 0 else 0.0,
                                "Fuente": urlparse(lk).netloc, "Enlace": lk, "Img": thumb
                            })
# FIN BLOQUE 9 (PARTE 5)
# FIN BLOQUE 9
# BLOQUE 10 (PARTE 1)
                if len(regs) < 2:
                    st.warning("Muy pocos anuncios con precio visible en esa zona. Prueba ampliando la ubicación o usando términos más generales.")
                else:
                    from datetime import datetime
                    from docx.shared import Pt, RGBColor
                    from docx.oxml import OxmlElement, parse_xml
                    from docx.oxml.ns import qn, nsdecls

                    def _celda_bg(cell, hex_color):
                        tcPr = cell._tc.get_or_add_tcPr()
                        shd = OxmlElement('w:shd')
                        shd.set(qn('w:fill'), hex_color)
                        tcPr.append(shd)

                    def _celda_pad(cell, top=90, bottom=90, left=130, right=130):
                        tcPr = cell._tc.get_or_add_tcPr()
                        tcMar = OxmlElement('w:tcMar')
                        for m, val in [('top', top), ('bottom', bottom), ('left', left), ('right', right)]:
                            node = OxmlElement(f'w:{m}')
                            node.set(qn('w:w'), str(val))
                            node.set(qn('w:type'), 'dxa')
                            tcMar.append(node)
                        tcPr.append(tcMar)

                    def _bordes_finos(table, color_hex="CBD5E1"):
                        tblPr = table._tbl.tblPr
                        borders = parse_xml(
                            f'<w:tblBorders {nsdecls("w")}>'
                            f'<w:top w:val="single" w:sz="6" w:space="0" w:color="{color_hex}"/>'
                            f'<w:bottom w:val="single" w:sz="8" w:space="0" w:color="0B4F6C"/>'
                            f'<w:insideH w:val="single" w:sz="4" w:space="0" w:color="{color_hex}"/>'
                            f'<w:left w:val="none"/><w:right w:val="none"/><w:insideV w:val="none"/>'
                            f'</w:tblBorders>'
                        )
                        tblPr.append(borders)

                    def _fila_no_partir(row):
                        trPr = row._tr.get_or_add_trPr()
                        trPr.append(OxmlElement('w:cantSplit'))

                    def _descargar_thumb(url_img):
                        if not url_img or not str(url_img).startswith("http"):
                            return None
                        try:
                            r = requests.get(url_img, timeout=4)
                            if r.status_code == 200 and r.content:
                                im = Image.open(io.BytesIO(r.content)).convert("RGB")
                                out = io.BytesIO()
                                im.save(out, format="JPEG", quality=85)
                                out.seek(0)
                                return out
                        except Exception:
                            pass
                        return None
# FIN BLOQUE 10 (PARTE 1)
# BLOQUE 10 (PARTE 2)
                    raw_z = col_m or mun_m or est_m or pais_m
                    raw_z = re.sub(r'\(?CP\s*[0-9A-Za-z\-]+(?:\s+OR\s+CP\s*[0-9A-Za-z\-]+)*\)?', '', raw_z).replace('"', '').replace('(', '').replace(')', '').strip()
                    partes_z = [p.strip().title() for p in raw_z.split(" OR ") if p.strip()]
                    if len(partes_z) > 4:
                        zona_display = f"{', '.join(partes_z[:4])} y {len(partes_z)-4} zonas más ({mun_m or est_m})"
                    elif partes_z:
                        zona_display = ", ".join(partes_z) + (f" — {mun_m}" if mun_m and mun_m.lower() not in raw_z.lower() else "")
                    else:
                        zona_display = mun_m or est_m or pais_m

                    titulo_est = desc_completa_prop or q_inm_m or t_est
                    dfm = pd.DataFrame(regs)
                    pl = dfm["Precio"].tolist()
                    med_p, mdn_p, min_p, max_p = statistics.mean(pl), statistics.median(pl), min(pl), max(pl)
                    m2_det = [x for x in dfm["m² Detectados"].tolist() if x > 0]
                    med_m2_area = statistics.median(m2_det) if m2_det else 0.0
                    m2v = [x for x in dfm["Precio / m²"].tolist() if x > 0]
                    med_m2, mdn_m2 = (statistics.mean(m2v), statistics.median(m2v)) if m2v else (0.0, 0.0)

                    val_m2_const = mdn_m2 if mdn_m2 > 0 else (mdn_p / max(m2_c, 150))
                    val_m2_terr = val_m2_const * 1.05 if m2_t > 0 else 0.0
                    tot_terr = m2_t * val_m2_terr if m2_t > 0 else 0.0
                    tot_const = m2_c * val_m2_const if m2_c > 0 else 0.0
                    suma_bruta = (tot_terr + tot_const) if (tot_terr + tot_const) > 0 else (mdn_p * 1.65)
                    prom_base = suma_bruta / 2.0 if (tot_terr > 0 and tot_const > 0) else (suma_bruta if (tot_terr > 0 or tot_const > 0) else mdn_p)
                    precio_sug_max = prom_base * 0.86
                    precio_sug_min = prom_base * 0.72

                    st.markdown(f"### 🏢 Resumen Ejecutivo — Binder Inmobiliaria Mobi ({zona_display})")
                    k1, k2, k3, k4 = st.columns(4)
                    k1.metric("Precio Medio Zona", f"${med_p:,.2f}")
                    k2.metric("Mediana de Zona", f"${mdn_p:,.2f}")
                    k3.metric("Sugerido Salida (-14%)", f"${precio_sug_max:,.2f}")
                    k4.metric("Mín. Negociación (-28%)", f"${precio_sug_min:,.2f}")

                    if med_m2 > 0 or (m2_c > 0 or m2_t > 0):
                        st.info(f"📐 **Valor m² Zona:** Media **${med_m2:,.2f}/m²** | Mediana **${mdn_m2:,.2f}/m²** | Muestra: **{len(dfm)} propiedades**")
# FIN BLOQUE 10 (PARTE 2)
# BLOQUE 10 (PARTE 3)
                    plt.rcParams.update({'font.size': 8.5})
                    fig1, ax1 = plt.subplots(figsize=(8.2, 2.8))
                    ax1.bar([f"P.{i+1}" for i in range(len(dfm))], dfm["Precio"], color="#0B4F6C", alpha=0.9, label="Precio Anunciado")
                    ax1.axhline(med_p, color="#E63946", linestyle="--", linewidth=1.4, label=f"Media (${med_p:,.0f})")
                    ax1.axhline(mdn_p, color="#2E7D32", linestyle="-.", linewidth=1.6, label=f"Mediana (${mdn_p:,.0f})")
                    ax1.set_title(f"Valores de Mercado en {zona_display[:52]} ({oper})", fontweight="bold", color="#0B4F6C")
                    ax1.spines['top'].set_visible(False); ax1.spines['right'].set_visible(False)
                    plt.xticks(rotation=35); ax1.legend(frameon=False); plt.tight_layout()
                    gb1 = io.BytesIO(); fig1.savefig(gb1, format="png", dpi=180); gb1.seek(0)

                    fig2, (axd1, axd2) = plt.subplots(1, 2, figsize=(8.2, 2.7))
                    conteo_tipos = dfm["Tipo"].value_counts()
                    colores_bm = ["#0B4F6C", "#2E7D32", "#52B788", "#1B9AAA", "#80ED99"]
                    axd1.pie(conteo_tipos.values, labels=conteo_tipos.index, autopct="%1.0f%%", startangle=140,
                             colors=colores_bm[:len(conteo_tipos)], wedgeprops=dict(width=0.42, edgecolor="white"))
                    axd1.set_title("Tipo de Propiedades en Oferta", fontweight="bold", color="#0B4F6C")

                    seg_bajo = sum(1 for x in pl if x < mdn_p * 0.85)
                    seg_med = sum(1 for x in pl if mdn_p * 0.85 <= x <= mdn_p * 1.15)
                    seg_alto = sum(1 for x in pl if x > mdn_p * 1.15)
                    vals_seg = [v for v in [seg_bajo, seg_med, seg_alto] if v > 0]
                    lbls_seg = [l for l, v in zip(["Oportunidad / Bajo", "Rango Medio Zona", "Residencial Plus"], [seg_bajo, seg_med, seg_alto]) if v > 0]
                    axd2.pie(vals_seg, labels=lbls_seg, autopct="%1.0f%%", startangle=140,
                             colors=["#2E7D32", "#0B4F6C", "#1B9AAA"][:len(vals_seg)], wedgeprops=dict(width=0.42, edgecolor="white"))
                    axd2.set_title("Distribución por Nivel de Precio", fontweight="bold", color="#0B4F6C")
                    plt.tight_layout()
                    gb2 = io.BytesIO(); fig2.savefig(gb2, format="png", dpi=180); gb2.seek(0)

                    fig3, ax3 = plt.subplots(figsize=(8.2, 2.5))
                    top_fuentes = dfm.groupby("Fuente")["Precio"].agg(["count", "mean"]).sort_values("count", ascending=False).head(8)
                    ax3.bar(top_fuentes.index, top_fuentes["count"], color="#2E7D32", width=0.45)
                    ax3.set_title(f"Canales / Portales con Mayor Oferta en {zona_display[:45]}", fontweight="bold", color="#0B4F6C")
                    ax3.set_ylabel("Propiedades")
                    ax3.spines['top'].set_visible(False); ax3.spines['right'].set_visible(False)
                    plt.xticks(rotation=20, ha="right"); plt.tight_layout()
                    gb3 = io.BytesIO(); fig3.savefig(gb3, format="png", dpi=180); gb3.seek(0)

                    gcol1, gcol2 = st.columns(2)
                    gcol1.pyplot(fig1)
                    gcol2.pyplot(fig2)
                    st.pyplot(fig3)

                    st.markdown("#### 🏘️ Comparativo de Propiedades Detectadas en la Zona")
                    for idx_r, rw in dfm.head(15).iterrows():
                        with st.container(border=True):
                            tc1, tc2, tc3 = st.columns([1.0, 3.2, 1.2])
                            if rw["Img"]:
                                tc1.image(rw["Img"], use_container_width=True)
                            else:
                                tc1.markdown("🏠 *Sin foto*")
                            tc2.markdown(f"**{rw['Título']}**")
                            tc2.caption(f"📍 {zona_display} • 🌐 {rw['Fuente']} • 📐 {rw['DatosFicha']}")
                            if rw["Resumen"]:
                                tc2.write(rw["Resumen"])
                            tc3.markdown(f"### :green[${rw['Precio']:,.0f}]")
                            if rw["Precio / m²"] > 0:
                                tc3.caption(f"${rw['Precio / m²']:,.0f} / m²")
                            tc3.link_button("Ver propiedad", rw["Enlace"], use_container_width=True)
# FIN BLOQUE 10 (PARTE 3)
# BLOQUE 10 (PARTE 4)
                    doc = Document()
                    sec = doc.sections[0]
                    sec.top_margin, sec.bottom_margin = Inches(0.85), Inches(0.75)
                    sec.left_margin, sec.right_margin = Inches(0.65), Inches(0.65)
                    sec.header_distance, sec.footer_distance = Inches(0.3), Inches(0.3)

                    normal_st = doc.styles['Normal']
                    normal_st.font.name = 'Calibri'
                    normal_st.font.size = Pt(10)
                    normal_st.font.color.rgb = RGBColor(30, 41, 59)

                    def _tr_doc(txt_d):
                        return traducir(txt_d, cod_idioma) if cod_idioma != "es" else txt_d

                    # ==================== ENCABEZADO EN TODAS LAS PÁGINAS ====================
                    hdr = sec.header
                    htbl = hdr.add_table(rows=1, cols=2, width=Inches(7.2))
                    htbl.autofit = False
                    htbl.columns[0].width, htbl.columns[1].width = Inches(3.8), Inches(3.4)
                    c_h1, c_h2 = htbl.rows[0].cells[0], htbl.rows[0].cells[1]
                    if os.path.exists(LOGO):
                        c_h1.paragraphs[0].add_run().add_picture(LOGO, width=Inches(1.55))
                    else:
                        rb = c_h1.paragraphs[0].add_run("BINDER MOBI INMOBILIARIA")
                        rb.bold = True; rb.font.size = Pt(12); rb.font.color.rgb = RGBColor(11, 79, 108)
                    pf_h = c_h2.paragraphs[0]; pf_h.alignment = 2
                    meses_es = ["ENERO","FEBRERO","MARZO","ABRIL","MAYO","JUNIO","JULIO","AGOSTO","SEPTIEMBRE","OCTUBRE","NOVIEMBRE","DICIEMBRE"]
                    hoy = datetime.now()
                    rf_h = pf_h.add_run(_tr_doc(f"ESTUDIO DE MERCADO INMOBILIARIO\n{hoy.day} de {meses_es[hoy.month-1].capitalize()} de {hoy.year}"))
                    rf_h.font.size = Pt(8.5); rf_h.font.color.rgb = RGBColor(100, 116, 139)

                    # ==================== PIE DE PÁGINA EN TODAS LAS PÁGINAS ====================
                    ftr = sec.footer
                    pf_f = ftr.paragraphs[0]; pf_f.alignment = 1
                    r_f1 = pf_f.add_run("BINDER MOBI INMOBILIARIA\n")
                    r_f1.bold = True; r_f1.font.size = Pt(7.5); r_f1.font.color.rgb = RGBColor(11, 79, 108)
                    r_f2 = pf_f.add_run(f"{mi_nom}" + (f"  |  {_tr_doc('Asesor')}: {asesor}" if asesor else "") + (f"\nCel. {mi_cel}" if mi_cel else ""))
                    r_f2.font.size = Pt(7.5); r_f2.font.color.rgb = RGBColor(100, 116, 139)

                    # ==================== SECCIÓN 1: CARTA DE OPINIÓN DE VALOR ====================
                    dest_nom = cliente_m.strip() if cliente_m.strip() else _tr_doc("Estimado(a) Propietario(a)")
                    p_dest = doc.add_paragraph()
                    p_dest.paragraph_format.space_after = Pt(6)
                    r_d1 = p_dest.add_run(f"{dest_nom}\n")
                    r_d1.bold = True; r_d1.font.size = Pt(11); r_d1.font.color.rgb = RGBColor(11, 79, 108)
                    r_d2 = p_dest.add_run(_tr_doc("P R E S E N T E"))
                    r_d2.bold = True; r_d2.font.size = Pt(9.5); r_d2.font.color.rgb = RGBColor(46, 125, 50)

                    p_intro = doc.add_paragraph()
                    p_intro.paragraph_format.space_after = Pt(6)
                    p_intro.add_run(_tr_doc(
                        f"Por medio de la presente, ponemos a su consideración el Estudio Comparativo de Mercado elaborado por "
                        f"Binder Mobi Inmobiliaria para la propiedad ubicada en {zona_display}"
                        f"{f', {mun_m}' if mun_m and mun_m.lower() not in zona_display.lower() else ''}"
                        f"{f', {est_m}' if est_m else ''} ({pais_m}). Este análisis ofrece un parámetro objetivo basado en "
                        f"comparables reales vigentes en la zona para determinar el mejor valor de {oper.lower()}."
                    ))

                    if desc_completa_prop or m2_t > 0 or m2_c > 0:
                        tbl_ficha = doc.add_table(rows=1, cols=1)
                        c_fi = tbl_ficha.rows[0].cells[0]
                        _celda_bg(c_fi, "F1F5F9"); _celda_pad(c_fi, 100, 100, 150, 150)
                        pf_fi = c_fi.paragraphs[0]
                        rf_t = pf_fi.add_run(_tr_doc("Ficha Técnica del Inmueble Analizado: "))
                        rf_t.bold = True; rf_t.font.color.rgb = RGBColor(11, 79, 108); rf_t.font.size = Pt(9.5)
                        det_m2 = f"Terreno: {m2_t:,.0f} m² • Construcción: {m2_c:,.0f} m² • " if (m2_t > 0 or m2_c > 0) else ""
                        rf_d = pf_fi.add_run(_tr_doc(f"{det_m2}{desc_completa_prop}".strip(" •")))
                        rf_d.font.size = Pt(9.5)
                        doc.add_paragraph().paragraph_format.space_after = Pt(2)
# FIN BLOQUE 10 (PARTE 4)

# BLOQUE 10 (PARTE 5)

                   # BLOQUE 10 (PARTE 5)
                    p_sug = doc.add_paragraph()
                    p_sug.paragraph_format.space_after = Pt(8)
                    p_sug.add_run(_tr_doc("Con base en el valor por metro cuadrado de la zona, Binder Mobi Inmobiliaria le sugiere promover el inmueble en "))
                    r_max = p_sug.add_run(f"${precio_sug_max:,.2f}")
                    r_max.bold = True; r_max.font.color.rgb = RGBColor(11, 79, 108)
                    p_sug.add_run(_tr_doc(", contemplando un margen de negociación ante una oferta firme de hasta "))
                    r_min = p_sug.add_run(f"${precio_sug_min:,.2f}")
                    r_min.bold = True; r_min.font.color.rgb = RGBColor(46, 125, 50)
                    p_sug.add_run(_tr_doc(" (sujeto a la decisión final del propietario)."))

                    tv = doc.add_table(rows=5, cols=6)
                    _bordes_finos(tv)
                    enc_v = [_tr_doc(x) for x in ["CONCEPTO", "SUPERFICIE", "PROMEDIO / m²", "TOTAL ESTIMADO", "SALIDA (-14%)", "NEGOCIACIÓN (-28%)"]]
                    for j, htxt in enumerate(enc_v):
                        cell = tv.rows[0].cells[j]
                        _celda_bg(cell, "0B4F6C"); _celda_pad(cell, 90, 90, 100, 100)
                        run = cell.paragraphs[0].add_run(htxt)
                        run.bold = True; run.font.size = Pt(8); run.font.color.rgb = RGBColor(255, 255, 255)

                    filas_v = [
                        [_tr_doc("Terreno"), f"{m2_t:,.0f} m²" if m2_t > 0 else "N/D", f"${val_m2_terr:,.2f}" if m2_t > 0 else "N/D", f"${tot_terr:,.2f}" if m2_t > 0 else "N/D", _tr_doc(f"Antigüedad: {ant_m} años") if ant_m > 0 else _tr_doc("Rango Comercial"), _tr_doc("Margen Cierre")],
                        [_tr_doc("Construcción"), f"{m2_c:,.0f} m²" if m2_c > 0 else "N/D", f"${val_m2_const:,.2f}", f"${tot_const:,.2f}" if m2_c > 0 else f"${mdn_p:,.2f}", _tr_doc("-14% Ajuste"), _tr_doc("-28% Ajuste")],
                        [_tr_doc("Suma Bruta"), "", "", f"${suma_bruta:,.2f}", "", ""],
                        [_tr_doc("Valor Sugerido"), "", _tr_doc("Promedio:"), f"${prom_base:,.2f}", f"${precio_sug_max:,.2f}", f"${precio_sug_min:,.2f}"]
                    ]
                    for i_f, datos_f in enumerate(filas_v, start=1):
                        _fila_no_partir(tv.rows[i_f])
                        for j_c, val_c in enumerate(datos_f):
                            c = tv.rows[i_f].cells[j_c]
                            _celda_pad(c, 75, 75, 100, 100)
                            if i_f == 4:
                                _celda_bg(c, "E8F5E9")
                            elif i_f % 2 == 1:
                                _celda_bg(c, "F8FAFC")
                            r = c.paragraphs[0].add_run(val_c)
                            r.font.size = Pt(8.5)
                            if i_f == 4 or j_c == 0:
                                r.bold = True
                            if i_f == 4 and (j_c == 4 or j_c == 5):
                                r.font.color.rgb = RGBColor(46, 125, 50)

                    # ==================== SECCIÓN 2: COMPARATIVO VISUAL CON FOTOS Y METROS ====================
                    h2 = doc.add_heading(_tr_doc(f"Comparativo de Propiedades en {zona_display}"), level=2)
                    h2.runs[0].font.color.rgb = RGBColor(11, 79, 108)
                    h2.paragraph_format.space_before = Pt(14)
                    h2.paragraph_format.keep_with_next = True

                    tc = doc.add_table(rows=1, cols=4)
                    _bordes_finos(tc)
                    anchos_tc = [Inches(1.1), Inches(3.2), Inches(1.45), Inches(1.45)]
                    for j, htxt in enumerate([_tr_doc(x) for x in ["FOTO", "PROPIEDAD Y FICHA TÉCNICA", "PRECIO / m²", "PORTAL"]]):
                        c = tc.rows[0].cells[j]
                        c.width = anchos_tc[j]
                        _celda_bg(c, "2E7D32"); _celda_pad(c, 80, 80, 90, 90)
                        r = c.paragraphs[0].add_run(htxt)
                        r.bold = True; r.font.size = Pt(8); r.font.color.rgb = RGBColor(255, 255, 255)

                    for idx_c, rw in dfm.head(14).iterrows():
                        row_obj = tc.add_row()
                        _fila_no_partir(row_obj)
                        row_c = row_obj.cells
                        for j_w in range(4):
                            row_c[j_w].width = anchos_tc[j_w]
                            _celda_pad(row_c[j_w], 70, 70, 85, 85)
                            if idx_c % 2 == 1:
                                _celda_bg(row_c[j_w], "F8FAFC")

                        img_stream = _descargar_thumb(rw["Img"])
                        if img_stream:
                            row_c[0].paragraphs[0].add_run().add_picture(img_stream, width=Inches(0.95))
                        else:
                            r_nf = row_c[0].paragraphs[0].add_run(f"[{rw['Tipo']}]")
                            r_nf.font.size = Pt(8); r_nf.font.color.rgb = RGBColor(100, 116, 139)

                        p_det = row_c[1].paragraphs[0]
                        rt0 = p_det.add_run(f"{rw['Título']}\n")
                        rt0.bold = True; rt0.font.size = Pt(8.5); rt0.font.color.rgb = RGBColor(11, 79, 108)
                        rt_f = p_det.add_run(f"{_tr_doc('Ficha')}: {rw['DatosFicha']}\n")
                        rt_f.bold = True; rt_f.font.size = Pt(8); rt_f.font.color.rgb = RGBColor(46, 125, 50)
                        if rw["Resumen"]:
                            rt1 = p_det.add_run(rw["Resumen"][:125])
                            rt1.font.size = Pt(7.5); rt1.font.color.rgb = RGBColor(71, 85, 105)

                        p_pr = row_c[2].paragraphs[0]
                        r2 = p_pr.add_run(f"${rw['Precio']:,.2f}\n")
                        r2.bold = True; r2.font.size = Pt(9); r2.font.color.rgb = RGBColor(46, 125, 50)
                        r2_m = p_pr.add_run(f"${rw['Precio / m²']:,.0f}/m²" if rw["Precio / m²"] > 0 else _tr_doc("Precio total"))
                        r2_m.font.size = Pt(7.5); r2_m.font.color.rgb = RGBColor(100, 116, 139)

                        p_fu = row_c[3].paragraphs[0]
                        r3 = p_fu.add_run(f"{rw['Fuente']}\n")
                        r3.bold = True; r3.font.size = Pt(7.5)
                        r3_u = p_fu.add_run(rw["Enlace"][:45] + ("..." if len(rw["Enlace"]) > 45 else ""))
                        r3_u.font.size = Pt(7); r3_u.font.color.rgb = RGBColor(100, 116, 139)
# FIN BLOQUE 10 (PARTE 5)
# BLOQUE 10 (PARTE 6)
                    # ==================== SECCIÓN 3: ESTADÍSTICAS Y GRÁFICAS (FLUJO CONTINUO) ====================
                    h3 = doc.add_heading(_tr_doc(f"Valores y Estadísticas de Mercado — {zona_display}"), level=2)
                    h3.runs[0].font.color.rgb = RGBColor(11, 79, 108)
                    h3.paragraph_format.space_before = Pt(14)
                    h3.paragraph_format.keep_with_next = True

                    ts = doc.add_table(rows=3, cols=4)
                    _bordes_finos(ts)
                    datos_est = [
                        [_tr_doc("Precio Medio Zona:"), f"${med_p:,.2f}", _tr_doc("Propiedades Analizadas:"), _tr_doc(f"{len(dfm)} comparables")],
                        [_tr_doc("Mediana Precio Zona:"), f"${mdn_p:,.2f}", _tr_doc("Mediana m² Detectados:"), f"{med_m2_area:,.0f} m²" if med_m2_area > 0 else "N/D"],
                        [_tr_doc("Media Precio / m²:"), f"${med_m2:,.2f}/m²" if med_m2 > 0 else "N/D", _tr_doc("Mediana Precio / m²:"), f"${mdn_m2:,.2f}/m²" if mdn_m2 > 0 else "N/D"]
                    ]
                    for i_s, fila_s in enumerate(datos_est):
                        _fila_no_partir(ts.rows[i_s])
                        for j_s, val_s in enumerate(fila_s):
                            cs = ts.rows[i_s].cells[j_s]
                            _celda_pad(cs, 75, 75, 100, 100)
                            if j_s == 1 or j_s == 3:
                                _celda_bg(cs, "F1F5F9")
                            rs = cs.paragraphs[0].add_run(val_s)
                            rs.font.size = Pt(8.5)
                            if j_s == 1 or j_s == 3:
                                rs.bold = True; rs.font.color.rgb = RGBColor(46, 125, 50)

                    p_g1 = doc.add_paragraph()
                    p_g1.paragraph_format.space_before = Pt(8)
                    p_g1.paragraph_format.keep_with_next = True
                    p_g1.add_run().add_picture(gb1, width=Inches(7.0))

                    p_g2 = doc.add_paragraph()
                    p_g2.paragraph_format.space_before = Pt(6)
                    p_g2.paragraph_format.keep_with_next = True
                    p_g2.add_run().add_picture(gb2, width=Inches(7.0))

                    p_g3 = doc.add_paragraph()
                    p_g3.paragraph_format.space_before = Pt(6)
                    p_g3.add_run().add_picture(gb3, width=Inches(7.0))

                    # ==================== SECCIÓN 4: RESUMEN ESTADÍSTICO FINAL ====================
                    h4 = doc.add_heading(_tr_doc("Resumen Comparativo y Estadístico Final"), level=2)
                    h4.runs[0].font.color.rgb = RGBColor(11, 79, 108)
                    h4.paragraph_format.space_before = Pt(12)
                    h4.paragraph_format.keep_with_next = True

                    tf = doc.add_table(rows=2, cols=6)
                    _bordes_finos(tf)
                    for j, htxt in enumerate([_tr_doc(x) for x in ["Categoría", "Muestra", "Tamaño Prom.", "Precio Promedio", "Precio Máximo", "Precio Mínimo"]]):
                        cf = tf.rows[0].cells[j]
                        _celda_bg(cf, "0B4F6C"); _celda_pad(cf, 80, 80, 90, 90)
                        rf = cf.paragraphs[0].add_run(htxt)
                        rf.bold = True; rf.font.size = Pt(8); rf.font.color.rgb = RGBColor(255, 255, 255)

                    _fila_no_partir(tf.rows[1])
                    fila_fin = [_tr_doc(t_est), _tr_doc(f"{len(dfm)} unid."), f"{med_m2_area:,.1f} m²" if med_m2_area > 0 else "N/D", f"${med_p:,.2f}", f"${max_p:,.2f}", f"${min_p:,.2f}"]
                    for j, val_f in enumerate(fila_fin):
                        cf1 = tf.rows[1].cells[j]
                        _celda_pad(cf1, 80, 80, 90, 90)
                        _celda_bg(cf1, "E8F5E9")
                        rf = cf1.paragraphs[0].add_run(val_f)
                        rf.font.size = Pt(8.5)
                        if j == 0 or j == 3:
                            rf.bold = True

                    if m2v:
                        p_end = doc.add_paragraph()
                        p_end.paragraph_format.space_before = Pt(6)
                        r_end = p_end.add_run(_tr_doc(f"Rango de valor por m² en {zona_display}: Mínimo ${min(m2v):,.2f}/m²  •  Promedio ${med_m2:,.2f}/m²  •  Máximo ${max(m2v):,.2f}/m²"))
                        r_end.font.size = Pt(8.5); r_end.font.color.rgb = RGBColor(71, 85, 105)

                    wb = io.BytesIO()
                    doc.save(wb)
                    st.download_button(
                        _tr_doc("📄 Descargar Estudio Ejecutivo Binder Mobi (.docx)"),
                        wb.getvalue(),
                        f"Estudio_Binder_Mobi_{zona_display[:30].replace(' ', '_')}.docx",
                        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                        type="primary",
                        use_container_width=True
                    )
# FIN BLOQUE 10 (PARTE 6)
# FIN BLOQUE 10
