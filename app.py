from datetime import date, datetime, timedelta
import itertools
import json
import math
import os
import threading
import time
from zoneinfo import ZoneInfo
import numpy as np
import openpyxl
import pandas as pd
import requests
import streamlit as st
import streamlit.components.v1 as components

st.set_page_config(
    page_title="Andelstravet – Bolagsspel",
    page_icon="icon.png",
    layout="wide",
)

st.markdown(
    """
    <style>
        .block-container {
        padding-top: 1.2rem !important;
        padding-bottom: 1.5rem !important;
        padding-left: 1.5rem !important;
        padding-right: 1.5rem !important;
        max-width: 100% !important;
    }
    div[data-testid="stVerticalBlock"] > div {
        gap: 0.45rem !important;
    }
    .stExpander {
        margin-bottom: 0.4rem !important;
    }
    .stDownloadButton > button {
        padding: 0.25rem 0.6rem !important;
        font-size: 13px !important;
        min-height: 2.1rem !important;
        width: 100% !important;
    }
    .stTabs [data-baseweb="tab-list"],
    div[data-baseweb="tab-list"] {
        gap: 6px !important;
    }
    .stTabs [data-baseweb="tab-list"] button,
    div[data-baseweb="tab-list"] button {
        padding: 4px 6px !important;
        font-size: 12px !important;
        white-space: nowrap !important;
    }


        @media (max-width: 768px) {
        .block-container {
            padding-left: 0.55rem !important;
            padding-right: 0.55rem !important;
            padding-top: 0.9rem !important;
        }
        h1 { font-size: 1.35rem !important; line-height: 1.25 !important; }
        h2 { font-size: 1.15rem !important; }
        h3 { font-size: 1.02rem !important; }
        [data-testid="stTable"] {
            overflow-x: auto !important;
            display: block !important;
            width: 100% !important;
        }
        table {
            font-size: 11px !important;
            white-space: nowrap !important;
        }
        th, td {
            padding: 4px 6px !important;
        }
        [data-testid="stMetricValue"] {
            font-size: 1.15rem !important;
        }
        .stButton > button, .stDownloadButton > button, .stLinkButton > a {
            min-height: 2.5rem !important;
            font-size: 13.5px !important;
        }
    }

    </style>
    """,
    unsafe_allow_html=True
)

SV_TZ = ZoneInfo("Europe/Stockholm")
ADMIN_LOSENORD = "SifferboStryktipset"
LAG_NAMN = "Andelstravet"
LAG_LANK = "https://spela.svenskaspel.se/spela-tillsammans/lag/230752-andelstravet"
CACHE_FIL = "app_historik_cache.json"
BEVAKNING_FIL = "spelfördelning_historik.json"
TORRSPEL_FIL = "torrspel_historik.json"
TORRSPEL_NIVAER = [100, 200, 300, 400, 500, 1000, 2200, 3000, 5000]
KLARA_TXT_MAPP = "klara_spel_txt"
HEADERS = {"User-Agent": "Mozilla/5.0"}
MAX_RADER_PER_FIL = 2200

def bygg_svenska_spel_txt_filer(spel_namn, omgang_nr, datum_str, rader_lista, mult=1, tid_tagg=""):
    cfg = SPEL_KONFIG[spel_namn]
    d_ren = str(datum_str or date.today().isoformat())[:10]
    unika_antal = len(rader_lista)
    tot_kr = unika_antal * int(mult)
    tid_suffix = f"_{tid_tagg}" if tid_tagg else ""

    if spel_namn == "Topptipset":
        rad_insats = int(mult) if (1 <= int(mult) <= 10) else 1
        rader_att_skriva = rader_lista if rad_insats == int(mult) else (rader_lista * int(mult))
        koppling_tagg = ",Stryk" if (str(omgang_nr).isdigit() and int(omgang_nr) < 3000) else ""
        rubrik = f"Topptipset{koppling_tagg},Omg={omgang_nr},Insats={rad_insats}"
        max_per_fil = 1000
    else:
        rader_att_skriva = rader_lista * int(mult)
        rubrik = cfg["txt_header"]
        max_per_fil = MAX_RADER_PER_FIL

    tot_rader = len(rader_att_skriva)
    antal_delar = max(1, math.ceil(tot_rader / max_per_fil))
    filer = []
    for del_idx in range(antal_delar):
        del_rader = rader_att_skriva[del_idx * max_per_fil : min((del_idx + 1) * max_per_fil, tot_rader)]
        del_suffix = "" if antal_delar == 1 else f"_del{del_idx + 1}"
        filnamn = f"{spel_namn}_omgang_{omgang_nr}_{d_ren}_{tot_kr}kr{tid_suffix}{del_suffix}.txt"
        innehall = f"{rubrik}\n" + "\n".join("E," + ",".join(list(r)) for r in del_rader)
        filer.append((filnamn, innehall, len(del_rader)))
    return filer

def spara_klara_txt_paket_pa_disk(spel_namn, omgang_nr, streck_nu, spelstopp_dt, tid_etikett):
    if not str(omgang_nr).isdigit():
        return []
    os.makedirs(KLARA_TXT_MAPP, exist_ok=True)
    d_ren = spelstopp_dt.strftime("%Y-%m-%d") if spelstopp_dt else date.today().isoformat()
    tecken_map = np.array(["1", "X", "2"])
    sparade_filer = []
    for belopp in TORRSPEL_NIVAER:
        valda_u, _ = kor_super_reducering_app(spel_namn, streck_nu, int(belopp))
        rader_str = [list(r) for r in tecken_map[valda_u]]
        txt_delar = bygg_svenska_spel_txt_filer(spel_namn, omgang_nr, d_ren, rader_str, mult=1, tid_tagg=tid_etikett)
        for fn, innehall, ant_r in txt_delar:
            sokvag = os.path.join(KLARA_TXT_MAPP, fn)
            with open(sokvag, "w", encoding="utf-8") as f_txt:
                f_txt.write(innehall)
            sparade_filer.append((fn, innehall, ant_r, belopp))
    return sparade_filer



def bygg_hogst_sannolikhet_1kr_rad(spel_namn, streck_nu):
    cfg = SPEL_KONFIG[spel_namn]
    antal_m = cfg["matcher"]
    utd_f = 0.65 if antal_m == 13 else 0.725
    tecken_map = ["1", "X", "2"]
    valda_1, _ = kor_super_reducering_app(spel_namn, streck_nu, 10)
    basta_idx = valda_1[0] if len(valda_1) > 0 else np.argmax(streck_nu[:antal_m], axis=1)
    rad_str = [tecken_map[int(i)] for i in basta_idx]
    valda_streck = streck_nu[np.arange(antal_m), basta_idx]
    sann_rad = float(np.prod(valda_streck / 100.0))
    est_utd = (1.0 / max(sann_rad, 1e-9)) * utd_f
    return rad_str, sann_rad * 100.0, est_utd

def spara_test_1kr_pa_disk(spel_namn, omgang_nr, streck_nu, spelstopp_dt):
    if not str(omgang_nr).isdigit():
        return None
    os.makedirs(KLARA_TXT_MAPP, exist_ok=True)
    d_ren = spelstopp_dt.strftime("%Y-%m-%d") if spelstopp_dt else date.today().isoformat()
    rad_str, _, _ = bygg_hogst_sannolikhet_1kr_rad(spel_namn, streck_nu)
    txt_delar = bygg_svenska_spel_txt_filer(spel_namn, omgang_nr, d_ren, [rad_str], mult=1, tid_tagg="test_1kr")
    for fn, innehall, _ in txt_delar:
        sokvag = os.path.join(KLARA_TXT_MAPP, fn)
        if not os.path.exists(sokvag):
            with open(sokvag, "w", encoding="utf-8") as f_txt:
                f_txt.write(innehall)
    return txt_delar[0] if txt_delar else None

BEVAKNING_LAS = threading.Lock()
import base64

def auto_spara_fil_till_github(filnamn):
    try:
        token = st.secrets.get("GITHUB_TOKEN", "")
        repo = st.secrets.get("GITHUB_REPO", "")
    except Exception:
        return False
    if not token or not repo or not os.path.exists(filnamn):
        return False
    try:
        url = "https://api.github." + f"com/repos/{repo}/contents/{filnamn}"
        headers = {"Authorization": f"token {token}", "Accept": "application/vnd.github.v3+json"}
        r_get = requests.get(url, headers=headers, timeout=8)
        sha = r_get.json().get("sha") if r_get.status_code == 200 else None

        with open(filnamn, "rb") as f:
            b64_data = base64.b64encode(f.read()).decode("utf-8")

        if sha and r_get.json().get("content", "").replace("\n", "") == b64_data:
            return True  # Filen är redan identisk på GitHub, hoppa över onödig commit

        payload = {
            "message": f"Auto-uppdatering av {filnamn}",
            "content": b64_data,
        }
        if sha:
            payload["sha"] = sha

        r_put = requests.put(url, headers=headers, json=payload, timeout=10)
        return r_put.status_code in (200, 201)
    except Exception:
        return False

DUNDER_TEST_CACHE_FIL = "dunder_test_historik.json"

@st.cache_data(show_spinner=False)
def berakna_historik_for_dunder_och_test(spel_namn):
    if os.path.exists(DUNDER_TEST_CACHE_FIL):
        try:
            with open(DUNDER_TEST_CACHE_FIL, "r", encoding="utf-8") as f:
                sparad = json.load(f)
            if spel_namn in sparad:
                return sparad[spel_namn]
        except Exception:
            pass

    cfg = SPEL_KONFIG[spel_namn]
    excel_fil = cfg["fil"]
    antal_m = cfg["matcher"]
    karta = {"1": 0, "X": 1, "2": 2}

    if not os.path.exists(excel_fil):
        return None

    antal_omg = 0
    test_full_traff = 0
    test_utd_traff = 0
    test_vinst_kr = 0.0
    dunder_full_traff = 0
    dunder_utd_traff = 0
    dunder_vinst_kr = 0.0

    try:
        wb = openpyxl.load_workbook(excel_fil, data_only=True, read_only=True)
        ws = wb["Historik"]
        for row in ws.iter_rows(min_row=2, values_only=True):
            if not row or len(row) < 9:
                continue
            if spel_namn == "Stryktipset":
                rad = str(row[1] or "").strip().upper()
                if len(rad) != 13:
                    continue
                s1 = [float(x) for x in str(row[6]).split(",")]
                sx = [float(x) for x in str(row[7]).split(",")]
                s2 = [float(x) for x in str(row[8]).split(",")]
                utd_map = {13: float(row[2] or 0), 12: float(row[3] or 0), 11: float(row[4] or 0), 10: float(row[5] or 0)}
            else:
                if len(row) < 11:
                    continue
                rad = str(row[2] or "").strip().upper()
                if len(rad) != antal_m:
                    continue
                s1 = [float(x) for x in str(row[8]).split(",")]
                sx = [float(x) for x in str(row[9]).split(",")]
                s2 = [float(x) for x in str(row[10]).split(",")]
                if antal_m == 13:
                    utd_map = {13: float(row[3] or 0), 12: float(row[4] or 0), 11: float(row[5] or 0), 10: float(row[6] or 0)}
                else:
                    utd_map = {8: float(row[7] or 0)}

            streck_m = np.column_stack([s1, sx, s2]).astype(np.float64)
            kand_du, snitt_ev_hist = kor_super_reducering_app(spel_namn, streck_m, 100)
            if snitt_ev_hist < cfg["ev_grans"]:
                continue
            facit_num = np.array([karta[t] for t in rad], dtype=np.uint8)
            antal_omg += 1

            fav_idx = np.argmax(streck_m[:antal_m], axis=1).astype(np.uint8)
            ratt_test = int(np.sum(fav_idx == facit_num))
            if ratt_test == antal_m:
                test_full_traff += 1
            v_test = utd_map.get(ratt_test, 0.0) if (ratt_test >= 10 or (antal_m == 8 and ratt_test == 8)) else 0.0
            if v_test > 0:
                test_utd_traff += 1
                test_vinst_kr += v_test

            valda_10 = kand_du[:10]
            traff_10 = np.sum(valda_10 == facit_num, axis=1)
            if int(np.max(traff_10)) == antal_m:
                dunder_full_traff += 1
            if antal_m == 13:
                v_du = sum(int(np.sum(traff_10 == k)) * utd_map[k] for k in (13, 12, 11, 10))
            else:
                v_du = int(np.sum(traff_10 == 8)) * utd_map[8]
            if v_du > 0:
                dunder_utd_traff += 1
                dunder_vinst_kr += v_du
        wb.close()
    except Exception:
        return None

    if antal_omg == 0:
        return None

    res = {
        "omg": antal_omg,
        "test_full": test_full_traff,
        "test_utd_ant": test_utd_traff,
        "test_roi": (test_vinst_kr / (antal_omg * 1.0)) * 100.0,
        "dunder_full": dunder_full_traff,
        "dunder_utd_ant": dunder_utd_traff,
        "dunder_roi": (dunder_vinst_kr / (antal_omg * 10.0)) * 100.0,
    }
    try:
        with BEVAKNING_LAS:
            bef = {}
            if os.path.exists(DUNDER_TEST_CACHE_FIL):
                with open(DUNDER_TEST_CACHE_FIL, "r", encoding="utf-8") as f:
                    bef = json.load(f)
            bef[spel_namn] = res
            with open(DUNDER_TEST_CACHE_FIL, "w", encoding="utf-8") as f:
                json.dump(bef, f, ensure_ascii=False)
    except Exception:
        pass
    return res


@st.cache_data(ttl=300, show_spinner=False)
def hamta_historisk_roi_och_traff(spel_namn, belopp_kr, manad_nr=None):
    bel_int = int(belopp_kr)
    if bel_int in (1, 10):
        h_dt = berakna_historik_for_dunder_och_test(spel_namn)
        if not h_dt:
            return None
        if bel_int == 1:
            return {
                "omg": h_dt["omg"],
                "full_pott": h_dt["test_full"],
                "utd_omg": h_dt["test_utd_ant"],
                "utd_pct": (h_dt["test_utd_ant"] / max(1, h_dt["omg"])) * 100.0,
                "roi": h_dt["test_roi"],
                "niva_referens": 1,
                "manad_stat": None,
            }
        return {
            "omg": h_dt["omg"],
            "full_pott": h_dt["dunder_full"],
            "utd_omg": h_dt["dunder_utd_ant"],
            "utd_pct": (h_dt["dunder_utd_ant"] / max(1, h_dt["omg"])) * 100.0,
            "roi": h_dt["dunder_roi"],
            "niva_referens": 10,
            "manad_stat": None,
        }

    cfg = SPEL_KONFIG[spel_namn]
    cache_nyckel = f"strat_v2_{spel_namn}_{bel_int}"
    sparad_dict = {}
    if os.path.exists(DUNDER_TEST_CACHE_FIL):
        try:
            with open(DUNDER_TEST_CACHE_FIL, "r", encoding="utf-8") as f:
                sparad_dict = json.load(f)
        except Exception:
            sparad_dict = {}

    poster_strat = sparad_dict.get(cache_nyckel)
    if poster_strat is None:
        excel_fil = cfg["fil"]
        antal_m = cfg["matcher"]
        karta = {"1": 0, "X": 1, "2": 2}
        if not os.path.exists(excel_fil):
            return None
        poster_strat = []
        try:
            wb = openpyxl.load_workbook(excel_fil, data_only=True, read_only=True)
            ws = wb["Historik"]
            for row in ws.iter_rows(min_row=2, values_only=True):
                if not row or len(row) < 9:
                    continue
                if spel_namn == "Stryktipset":
                    raw_d = row[0]
                    rad = str(row[1] or "").strip().upper()
                    if len(rad) != 13:
                        continue
                    s1 = [float(x) for x in str(row[6]).split(",")]
                    sx = [float(x) for x in str(row[7]).split(",")]
                    s2 = [float(x) for x in str(row[8]).split(",")]
                    utd_map = {13: float(row[2] or 0), 12: float(row[3] or 0), 11: float(row[4] or 0), 10: float(row[5] or 0)}
                    omg_val = str(row[9]).strip() if len(row) > 9 and row[9] is not None else ""
                else:
                    if len(row) < 11:
                        continue
                    raw_d = row[0]
                    omg_val = str(row[1] or "").strip()
                    rad = str(row[2] or "").strip().upper()
                    if len(rad) != antal_m:
                        continue
                    s1 = [float(x) for x in str(row[8]).split(",")]
                    sx = [float(x) for x in str(row[9]).split(",")]
                    s2 = [float(x) for x in str(row[10]).split(",")]
                    utd_map = {13: float(row[3] or 0), 12: float(row[4] or 0), 11: float(row[5] or 0), 10: float(row[6] or 0)} if antal_m == 13 else {8: float(row[7] or 0)}

                d_str = raw_d.date().isoformat() if isinstance(raw_d, datetime) else (raw_d.isoformat() if isinstance(raw_d, date) else normalisera_historik_datum(raw_d, omg_val))
                if not d_str or len(d_str) < 7:
                    continue
                m_rad = int(d_str[5:7])

                streck_m = np.column_stack([s1, sx, s2]).astype(np.float64)
                valda, snitt_ev = kor_super_reducering_app(spel_namn, streck_m, bel_int)
                ar_guld = m_rad in cfg["guld_manader"]
                ska_spelas = (snitt_ev >= cfg["ev_grans"]) or (ar_guld and snitt_ev >= (cfg["ev_grans"] - 0.08))
                if not ska_spelas:
                    continue

                facit_num = np.array([karta[t] for t in rad], dtype=np.uint8)
                traffar = np.sum(valda == facit_num, axis=1)
                v = sum(int(np.sum(traffar == k)) * utd_map[k] for k in (13, 12, 11, 10)) if antal_m == 13 else int(np.sum(traffar == 8)) * utd_map[8]
                poster_strat.append({"m": m_rad, "v": round(float(v), 2)})
            wb.close()
        except Exception:
            return None

        try:
            with BEVAKNING_LAS:
                bef = {}
                if os.path.exists(DUNDER_TEST_CACHE_FIL):
                    with open(DUNDER_TEST_CACHE_FIL, "r", encoding="utf-8") as f:
                        bef = json.load(f)
                bef[cache_nyckel] = poster_strat
                with open(DUNDER_TEST_CACHE_FIL, "w", encoding="utf-8") as f:
                    json.dump(bef, f, ensure_ascii=False)
        except Exception:
            pass

    tot_omg = len(poster_strat)
    if tot_omg == 0:
        return None

    utd_omg = sum(1 for x in poster_strat if x["v"] > 0)
    vinst_kr = sum(x["v"] for x in poster_strat)
    roi_pct = (vinst_kr / (tot_omg * bel_int)) * 100.0

    manad_info = None
    if manad_nr is not None:
        m_lista = [x for x in poster_strat if int(x["m"]) == int(manad_nr)]
        if m_lista:
            m_omg = len(m_lista)
            m_utd = sum(1 for x in m_lista if x["v"] > 0)
            m_vinst = sum(x["v"] for x in m_lista)
            manad_info = {
                "omg": m_omg,
                "utd_omg": m_utd,
                "utd_pct": (m_utd / m_omg) * 100.0,
                "roi": (m_vinst / (m_omg * bel_int)) * 100.0,
            }

    return {
        "omg": tot_omg,
        "full_pott": None,
        "utd_omg": utd_omg,
        "utd_pct": (utd_omg / tot_omg) * 100.0,
        "roi": roi_pct,
        "niva_referens": bel_int,
        "manad_stat": manad_info,
    }

SPEL_KONFIG = {
    "Stryktipset": {
        "api": "https://api.spela." + "svenskaspel.se/draw/1/stryktipset/draws",
        "fil": "villkor.xlsx",
        "sparad_json": "veckans_stryktipset.json",
        "matcher": 13,
        "ev_vikt": 2.5,
        "ev_grans": 1.25,
        "guld_manader": (9, 10, 11, 12),
        "default_budget": 2200,
        "txt_header": "Stryktipset",
        "txt_prefix": "stryktipset",
        "faktaruta": (
            "**Så har vår matematiska modell presterat på historiska Stryktipsomgångar:**\n"
            "- **Guldperioden Sep–Okt:** **411 % återbetalning** vid 2 200 kr/omg *(411 kr tillbaka per satsad 100-lapp)* | **211 %** vid 5 000 kr/omg\n"
            "- **Hösttoppen Okt–Dec:** **367 % återbetalning** vid 2 200 kr/omg | **190 %** vid 5 000 kr/omg\n"
            "- **Hela Höst & Vår (Aug–Maj):** **160 % återbetalning** vid 2 200 kr/omg\n"
            "- **Spelregel:** Vi spelar när kupongen får **🟢 GRÖNT LJUS** och vilar när den är överstreckad (**🔴 VILA**)."
        )
    },
    "Europatipset": {
        "api": "https://api.spela." + "svenskaspel.se/draw/1/europatipset/draws",
        "fil": "europatipset_historik.xlsx",
        "sparad_json": "veckans_europatipset.json",
        "matcher": 13,
        "ev_vikt": 3.0,
        "ev_grans": 1.35,
        "guld_manader": (9, 10, 11, 12),
        "default_budget": 100,
        "txt_header": "Europatipset",
        "txt_prefix": "europatipset",
        "faktaruta": (
            "**Så har vår matematiska modell (EV-vikt 3.0 + Grönt ljus-filter) presterat på 1 407 historiska Europatipsomgångar:**\n"
            "- **100 kr unika rader vid 🟢 Grönt Ljus:** **283,4 % återbetalning** *(283 kr tillbaka per satsad 100-lapp, +90 392 kr nettovinst)*!\n"
            "- **Multiplikator-tricket:** Vill bolaget spela för t.ex. **5 000 kr** lämnar vi in de **100 vassaste värderaderna × 50 kopior** istället för att spä ut med 4 900 svagare rader."
        )
    },
    "Topptipset": {
        "api": "https://api.spela." + "svenskaspel.se/draw/1/topptipsetfamily/draws",
        "fil": "topptipset_historik.xlsx",
        "sparad_json": "veckans_topptipset.json",
        "matcher": 8,
        "ev_vikt": 6.5,
        "ev_grans": 1.45,
        "guld_manader": (4, 5, 11, 12),
        "default_budget": 100,
        "txt_header": "Topptipset",
        "txt_prefix": "topptipset",
        "faktaruta": (
            "**Så har vår matematiska modell (EV-vikt 6.5 + Grönt ljus-filter) presterat på 4 159 historiska Topptipsomgångar:**\n"
            "- **Bästa månaderna vid 100 kr/omg (🟢 Grönt Ljus):** **December (352,3 % återbetalning)**, **Maj (331,9 %)**, **November (261,7 %)** och **April (149,2 %)**.\n"
            "- **Nyckelinsikt:** Eftersom bara **8 rätt** ger utdelning ger selektivt spel på **100 kr/omg** *(eller multiplikator på 100-kronorssystemet)* under **Apr–Maj & Nov–Dec** bäst utdelning."
        )
    }
}
def _hamta_utdelning_och_facit_for_cache(detalj_bas, omgang_nr, antal_m):
    utdelning = {13: 0.0, 12: 0.0, 11: 0.0, 10: 0.0, 8: 0.0}
    facit_rad = [None] * antal_m
    try:
        r_res = requests.get(f"{detalj_bas}/{omgang_nr}/result", headers=HEADERS, timeout=8)
        if r_res.status_code == 200:
            res_json = r_res.json()
            res_data = res_json.get("result", res_json) if isinstance(res_json, dict) else {}
            ev_lista = (
                res_data.get("events")
                or res_data.get("drawEvents")
                or res_data.get("sportEvents")
                or []
            )
            for idx, ev in enumerate(ev_lista[:antal_m]):
                _, tk_res = _extraktera_utfall_rekursivt(ev)
                if tk_res in ("1", "X", "2"):
                    facit_rad[idx] = tk_res
            for dist in res_data.get("distribution", []):
                namn = str(dist.get("name", ""))
                raw = str(dist.get("amount", "0")).replace(" ", "").replace(",", ".")
                try:
                    belopp = float(raw)
                except ValueError:
                    belopp = 0.0
                for n in (13, 12, 11, 10, 8):
                    if f"{n} rätt" in namn:
                        utdelning[n] = belopp
    except Exception:
        pass
    return facit_rad, utdelning

def _ladda_fran_excel_till_cache(spel_namn, cfg, nivaer, sedda_datum, max_budget):
    excel_fil = cfg["fil"]
    antal_m = cfg["matcher"]
    karta_t = {"1": 0, "X": 1, "2": 2}
    idag_str = date.today().isoformat()
    excel_poster = []

    if not os.path.exists(excel_fil):
        return excel_poster

    try:
        wb = openpyxl.load_workbook(excel_fil, data_only=True, read_only=True)
        ws = wb["Historik"]
        for row in ws.iter_rows(min_row=2, values_only=True):
            if not row or len(row) < 9:
                continue
            if spel_namn == "Stryktipset":
                raw_d = row[0]
                rad = str(row[1] or "").strip().upper()
                if len(rad) != 13:
                    continue
                s1 = [float(x) for x in str(row[6]).split(",")]
                sx = [float(x) for x in str(row[7]).split(",")]
                s2 = [float(x) for x in str(row[8]).split(",")]
                utd_map = {
                    13: float(row[2] or 0),
                    12: float(row[3] or 0),
                    11: float(row[4] or 0),
                    10: float(row[5] or 0),
                }
                omg_val = str(row[9]).strip() if len(row) > 9 and row[9] is not None else ""
            else:
                if len(row) < 11:
                    continue
                raw_d = row[0]
                omg_val = str(row[1] or "").strip()
                rad = str(row[2] or "").strip().upper()
                if len(rad) != antal_m:
                    continue
                s1 = [float(x) for x in str(row[8]).split(",")]
                sx = [float(x) for x in str(row[9]).split(",")]
                s2 = [float(x) for x in str(row[10]).split(",")]
                if antal_m == 13:
                    utd_map = {
                        13: float(row[3] or 0),
                        12: float(row[4] or 0),
                        11: float(row[5] or 0),
                        10: float(row[6] or 0),
                    }
                else:
                    utd_map = {8: float(row[7] or 0)}

            if isinstance(raw_d, datetime):
                d_str = raw_d.date().isoformat()
            elif isinstance(raw_d, date):
                d_str = raw_d.isoformat()
            else:
                d_str = normalisera_historik_datum(raw_d, omg_val)

            if not d_str or d_str < "2015-01-01" or d_str > idag_str or d_str in sedda_datum:
                continue

            streck_m = np.column_stack([s1, sx, s2]).astype(np.float64)
            valda_alla, _ = kor_super_reducering_app(spel_namn, streck_m, max_budget)
            facit_num = np.array([karta_t[t] for t in rad], dtype=np.uint8)
            traffar_alla = np.sum(valda_alla == facit_num, axis=1)

            vinster_dict = {}
            for niv in nivaer:
                tr_n = traffar_alla[:min(int(niv), len(traffar_alla))]
                if antal_m == 13:
                    v_tot = sum(int(np.sum(tr_n == k)) * utd_map[k] for k in (13, 12, 11, 10))
                else:
                    v_tot = int(np.sum(tr_n == 8)) * utd_map[8]
                vinster_dict[str(niv)] = round(float(v_tot), 2)

            omg_clean = int(omg_val) if omg_val.isdigit() else int(d_str[:4] + f"{date.fromisoformat(d_str).isocalendar()[1]:02d}")
            excel_poster.append({
                "omg": omg_clean,
                "datum": d_str,
                "manad": int(d_str[5:7]),
                "vinster": vinster_dict
            })
            sedda_datum.add(d_str)
        wb.close()
    except Exception:
        pass
    return excel_poster
def synka_avslutade_omgangar_till_cache():
    cache_data = {}
    if os.path.exists(CACHE_FIL):
        try:
            with open(CACHE_FIL, "r", encoding="utf-8") as f:
                cache_data = json.load(f)
        except Exception:
            cache_data = {}

    torr_data = las_torrspel_historik()
    bev_lista = las_bevakningshistorik()
    idag_str = date.today().isoformat()
    karta_t = {"1": 0, "X": 1, "2": 2}
    totalt_synkade = 0
    ändrat_något = False
    per_spel = {"Stryktipset": 0, "Europatipset": 0, "Topptipset": 0}

    basta_bev = {}
    for b in bev_lista:
        nyck = (b.get("spel"), str(b.get("omgang")))
        if nyck not in basta_bev or int(b.get("kvar_min", 999)) < int(basta_bev[nyck].get("kvar_min", 999)):
            basta_bev[nyck] = b

    for spel_namn, cfg in SPEL_KONFIG.items():
        antal_m = cfg["matcher"]
        detalj_bas = ("https://api.spela." + "svenskaspel.se/draw/1/topptipset/draws") if spel_namn == "Topptipset" else cfg["api"]
        sp_obj = cache_data.setdefault(
            spel_namn,
            {"nivaer": list((100, 250, 500, 1000, 2200, 5000)), "poster": []}

        )
        nivaer = sorted({int(x) for x in sp_obj.get("nivaer", [100, 250, 500, 1000, 2200, 5000])})
        sp_obj["nivaer"] = nivaer
        max_budget = max(nivaer)

        # Laga felaktiga år (t.ex. 5803-01-01 när omg=202008) och rensa ogiltiga poster
        bef_poster = []
        for p in sp_obj.get("poster", []):
            d_fix = normalisera_historik_datum(p.get("datum"), p.get("omg"))
            if not d_fix and str(p.get("omg", "")).isdigit() and len(str(p.get("omg"))) == 6:
                d_fix = normalisera_historik_datum("", p.get("omg"))
            if "2000-01-01" <= d_fix <= idag_str:
                if p.get("datum") != d_fix:
                    p["datum"] = d_fix
                    p["manad"] = int(d_fix[5:7])
                    ändrat_något = True
                bef_poster.append(p)
            else:
                ändrat_något = True

        sedda_omg = {int(p["omg"]) for p in bef_poster if str(p.get("omg")).isdigit()}

        kandidat_omg = set()
        for t_post in torr_data.values():
            if t_post.get("spel") == spel_namn and str(t_post.get("omgang")).isdigit():
                kandidat_omg.add(int(t_post["omgang"]))
        for (sp_b, omg_b) in basta_bev.keys():
            if sp_b == spel_namn and str(omg_b).isdigit():
                kandidat_omg.add(int(omg_b))

        nya_for_spel = []
        for omg_nr in sorted(kandidat_omg):
            if omg_nr in sedda_omg:
                continue

            facit_rad, utdelning = _hamta_utdelning_och_facit_for_cache(detalj_bas, omg_nr, antal_m)
            if any(t not in ("1", "X", "2") for t in facit_rad):
                continue
            if antal_m == 13 and not any(utdelning[k] > 0 for k in (13, 12, 11, 10)):
                continue
            if antal_m == 8 and utdelning[8] <= 0:
                continue

            streck_m = None
            datum_str = ""
            bev_p = basta_bev.get((spel_namn, str(omg_nr)))
            if bev_p and len(bev_p.get("streck", [])) == antal_m:
                streck_m = np.array([[m["p1"], m["px"], m["p2"]] for m in bev_p["streck"]], dtype=np.float64)
                datum_str = str(bev_p.get("spelstopp", ""))[:10]

            if streck_m is None:
                _, m_inf, str_api, _, _, stopp_dt = hamta_kupong_och_resultat(spel_namn, omg_nr, returnera_spelstopp=True)
                if len(m_inf) == antal_m:
                    streck_m = str_api
                    if stopp_dt:
                        datum_str = stopp_dt.date().isoformat()

            if not datum_str:
                t_p = torr_data.get(f"{spel_namn}_{omg_nr}", {})
                datum_str = str(t_p.get("spelstopp", ""))[:10]

            if streck_m is None or not ("2021-01-01" <= datum_str <= idag_str):
                continue

            valda_alla, snitt_ev = kor_super_reducering_app(spel_namn, streck_m, max_budget)
            facit_num = np.array([karta_t[t] for t in facit_rad], dtype=np.uint8)
            traffar_alla = np.sum(valda_alla == facit_num, axis=1)

            vinster_dict = {}
            for niv in nivaer:
                tr_n = traffar_alla[:min(int(niv), len(traffar_alla))]
                if antal_m == 13:
                    v_tot = sum(int(np.sum(tr_n == k)) * utdelning[k] for k in (13, 12, 11, 10))
                else:
                    v_tot = int(np.sum(tr_n == 8)) * utdelning[8]
                vinster_dict[str(niv)] = round(float(v_tot), 2)

            nya_for_spel.append({
                "omg": omg_nr,
                "datum": datum_str,
                "manad": int(datum_str[5:7]),
                "ev": round(float(snitt_ev), 3),
                "vinster": vinster_dict
            })
            sedda_omg.add(omg_nr)

        if nya_for_spel or ändrat_något:
            alla_p = nya_for_spel + bef_poster
            alla_p.sort(key=lambda x: normalisera_historik_datum(x.get("datum"), x.get("omg")), reverse=True)
            sp_obj["poster"] = alla_p
            per_spel[spel_namn] = len(nya_for_spel)
            totalt_synkade += len(nya_for_spel)

    if totalt_synkade > 0 or ändrat_något:
        with BEVAKNING_LAS:
            with open(CACHE_FIL, "w", encoding="utf-8") as f:
                json.dump(cache_data, f, ensure_ascii=False)
        ladda_cache.clear()

    return totalt_synkade, per_spel


def uppdatera_historik_cache_till_idag(max_nya_per_spel=350, progress_bar=None):
    synk_tot, synk_per_sp = synka_avslutade_omgangar_till_cache()
    cache_data = {}


    if os.path.exists(CACHE_FIL):
        try:
            with open(CACHE_FIL, "r", encoding="utf-8") as f:
                cache_data = json.load(f)
        except Exception:
            cache_data = {}

    karta_t = {"1": 0, "X": 1, "2": 2}
    idag_str = date.today().isoformat()
    totalt_tillagda = 0
    resultat_per_spel = {}

    for sp_idx, (spel_namn, cfg) in enumerate(SPEL_KONFIG.items()):
        antal_m = cfg["matcher"]
        sp_obj = cache_data.setdefault(spel_namn, {"nivaer": list((100, 250, 500, 1000, 2200, 5000)), "poster": []})
        nivaer = sorted({int(x) for x in sp_obj.get("nivaer", list((100, 250, 500, 1000, 2200, 5000)))})
        sp_obj["nivaer"] = nivaer
        max_budget = max(nivaer)

        bef_poster = [
            p for p in sp_obj.get("poster", [])
            if "2000-01-01" <= normalisera_historik_datum(p.get("datum"), p.get("omg")) <= idag_str
        ]
        sedda_datum = {normalisera_historik_datum(p.get("datum"), p.get("omg")) for p in bef_poster}
        sedda_omg = {int(p["omg"]) for p in bef_poster if str(p.get("omg")).isdigit() and int(p["omg"]) < 50000}

        if progress_bar is not None:
            progress_bar.progress(min(1.0, sp_idx / 3.0), text=f"Läser in Excel-historik för {spel_namn}...")

        nya_poster = _ladda_fran_excel_till_cache(spel_namn, cfg, nivaer, sedda_datum, max_budget)

        api_baser = (
            list((
                "https://api.spela." + "svenskaspel.se/draw/1/topptipset/draws",
                "https://api.spela." + "svenskaspel.se/draw/1/topptipsetextra/draws",
                "https://api.spela." + "svenskaspel.se/draw/1/topptipsetstryk/draws",
                "https://api.spela." + "svenskaspel.se/draw/1/topptipseteuropa/draws",
            ))
            if spel_namn == "Topptipset"
            else list((cfg["api"],))
        )
        for bas_idx, bas_u in enumerate(api_baser):
            start_nr = 0
            try:
                r_nu = requests.get(bas_u, headers=HEADERS, timeout=6)
                if r_nu.status_code == 200 and r_nu.json().get("draws"):
                    start_nr = int(r_nu.json()["draws"][0].get("drawNumber", 0))
                if start_nr == 0:
                    r_res = requests.get(f"{bas_u}/results", headers=HEADERS, timeout=6)
                    if r_res.status_code == 200 and r_res.json().get("results"):
                        start_nr = int(r_res.json()["results"][0].get("drawNumber", 0))
            except Exception:
                pass

            if start_nr <= 0:
                continue

            tomma_i_rad = 0
            steg_grans = 150 if spel_namn == "Topptipset" else max_nya_per_spel
            for steg in range(steg_grans):
                kand_nr = start_nr - steg
                if kand_nr <= 0:
                    break
                if (spel_namn != "Topptipset") and (kand_nr in sedda_omg):
                    continue
                if progress_bar is not None and steg % 5 == 0:
                    progress_bar.progress(
                        min(1.0, (sp_idx + (bas_idx + steg / steg_grans) / len(api_baser)) / 3.0),
                        text=f"Hämtar {spel_namn} #{kand_nr} ({len(nya_poster)} nya totalt)..."
                    )
                try:
                    r_d = requests.get(f"{bas_u}/{kand_nr}", headers=HEADERS, timeout=5)
                    if r_d.status_code != 200:
                        tomma_i_rad += 1
                        if tomma_i_rad >= 15:
                            break
                        continue
                    draw = r_d.json().get("draw", {})
                    events = draw.get("drawEvents", [])[:antal_m]
                    if len(events) < antal_m:
                        tomma_i_rad += 1
                        if tomma_i_rad >= 15:
                            break
                        continue

                    tomma_i_rad = 0
                    st_dt = tolka_spelstopp(draw.get("closeTime") or draw.get("regCloseTime"))
                    if st_dt is None:
                        continue
                    d_str = st_dt.date().isoformat()
                    if d_str > idag_str or d_str < "2021-01-01" or d_str in sedda_datum:
                        continue

                    facit_rad, utdelning = _hamta_utdelning_och_facit_for_cache(bas_u, kand_nr, antal_m)
                    if any(t not in ("1", "X", "2") for t in facit_rad):
                        continue

                    streck_m = np.zeros((antal_m, 3), dtype=np.float64)
                    for idx, ev in enumerate(events):
                        sf = ev.get("svenskaFolket", {})
                        streck_m[idx] = [float(sf.get("one", 33)), float(sf.get("x", 33)), float(sf.get("two", 34))]

                    valda_alla, _ = kor_super_reducering_app(spel_namn, streck_m, max_budget)
                    facit_num = np.array([karta_t[t] for t in facit_rad], dtype=np.uint8)
                    traffar_alla = np.sum(valda_alla == facit_num, axis=1)

                    vinster_dict = {}
                    for niv in nivaer:
                        tr_n = traffar_alla[:min(int(niv), len(traffar_alla))]
                        if antal_m == 13:
                            v_tot = sum(int(np.sum(tr_n == k)) * utdelning[k] for k in (13, 12, 11, 10))
                        else:
                            v_tot = int(np.sum(tr_n == 8)) * utdelning[8]
                        vinster_dict[str(niv)] = round(float(v_tot), 2)

                    nya_poster.append({
                        "omg": kand_nr,
                        "datum": d_str,
                        "manad": st_dt.month,
                        "vinster": vinster_dict
                    })
                    sedda_datum.add(d_str)
                    sedda_omg.add(kand_nr)
                except Exception:
                    continue

        alla_poster = nya_poster + bef_poster
        alla_poster.sort(key=lambda x: normalisera_historik_datum(x.get("datum"), x.get("omg")), reverse=True)
        sp_obj["poster"] = alla_poster
        antal_for_sp = len(nya_poster) + synk_per_sp.get(spel_namn, 0)
        resultat_per_spel[spel_namn] = antal_for_sp
        totalt_tillagda += antal_for_sp


    with open(CACHE_FIL, "w", encoding="utf-8") as f:
        json.dump(cache_data, f, ensure_ascii=False)
    ladda_cache.clear()
    return totalt_tillagda, resultat_per_spel


@st.cache_data
def ladda_cache():
    if os.path.exists(CACHE_FIL):
        with open(CACHE_FIL, "r", encoding="utf-8") as f:
            return json.load(f)
    return {}


@st.cache_data
def ladda_modell_och_grundmatris(spel_namn):
    cfg = SPEL_KONFIG[spel_namn]
    antal_m = cfg["matcher"]
    excel_fil = cfg["fil"]
    varde_kvot = np.ones((3, 101), dtype=np.float32)
    dim = antal_m + 1
    lut_1x2 = np.ones((dim, dim, dim), dtype=bool)
    lut_fms = np.ones((dim, dim, dim), dtype=bool)
    lut_sb = np.ones((45, dim), dtype=bool)
    s_low, s_high = (350.0, 650.0) if antal_m == 13 else (200.0, 420.0)
    lp_low, lp_high = (-25.0, -10.0) if antal_m == 13 else (-15.0, -5.0)

    if os.path.exists(excel_fil):
        wb = openpyxl.load_workbook(excel_fil, data_only=True, read_only=True)
        ws = wb["Historik"]
        spelade = np.zeros((3, 101), dtype=np.int32)
        vunna = np.zeros((3, 101), dtype=np.int32)
        karta = {"1": 0, "X": 1, "2": 2}
        frekv_1x2, frekv_fms = {}, {}
        lut_sb = np.zeros((45, dim), dtype=bool)
        ssum_bra, logp_bra = [], []
        for row in ws.iter_rows(min_row=2, values_only=True):
            if not row or len(row) < 9:
                continue
            if spel_namn == "Stryktipset":
                rad = str(row[1]).strip().upper()
                if len(rad) != 13:
                    continue
                s1 = [float(x) for x in str(row[6]).split(",")]
                sx = [float(x) for x in str(row[7]).split(",")]
                s2 = [float(x) for x in str(row[8]).split(",")]
                ar_bra = (float(row[2] or 0) >= 100000)
            else:
                if len(row) < 11:
                    continue
                rad = str(row[2]).strip().upper()
                if len(rad) != antal_m:
                    continue
                s1 = [float(x) for x in str(row[8]).split(",")]
                sx = [float(x) for x in str(row[9]).split(",")]
                s2 = [float(x) for x in str(row[10]).split(",")]
                ar_bra = (float(row[3] or 0) >= 50000) if antal_m == 13 else (float(row[7] or 0) >= 1500)
            for i in range(antal_m):
                triss = [s1[i], sx[i], s2[i]]
                ratt_t = karta[rad[i]]
                for t_idx in range(3):
                    p_int = min(100, max(0, int(round(triss[t_idx]))))
                    spelade[t_idx, p_int] += 1
                    if t_idx == ratt_t:
                        vunna[t_idx, p_int] += 1

            if ar_bra:
                k_1x2 = (rad.count("1"), rad.count("X"), rad.count("2"))
                frekv_1x2[k_1x2] = frekv_1x2.get(k_1x2, 0) + 1
                byten = sum(1 for i in range(antal_m - 1) if rad[i] != rad[i + 1])
                fav = mel = skr = 0
                ssum = lp = 0.0
                for i in range(antal_m):
                    t = rad[i]
                    triss = [s1[i], sx[i], s2[i]]
                    p = s1[i] if t == "1" else (sx[i] if t == "X" else s2[i])
                    ssum += p
                    lp += np.log(max(p, 1.0) / 100.0)
                    st_sort = sorted(triss, reverse=True)
                    if p == st_sort[0]:
                        fav += 1
                    elif p == st_sort[2]:
                        skr += 1
                    else:
                        mel += 1
                frekv_fms[(fav, mel, skr)] = frekv_fms.get((fav, mel, skr), 0) + 1
                lut_sb[min(44, max(0, int(ssum // 25))), byten] = True
                ssum_bra.append(ssum)
                logp_bra.append(lp)

        wb.close()
        for t_idx in range(3):
            for p in range(1, 100):
                low, high = max(1, p - 4), min(99, p + 4)
                tot_s = np.sum(spelade[t_idx, low:high + 1])
                tot_v = np.sum(vunna[t_idx, low:high + 1])
                if tot_s >= 35:
                    varde_kvot[t_idx, p] = ((tot_v / tot_s) * 100.0) / float(p)

        min_traff = 3 if antal_m == 13 else 8
        lut_1x2 = np.zeros((dim, dim, dim), dtype=bool)
        for (k1, kx, k2), antal in frekv_1x2.items():
            if antal >= min_traff:
                lut_1x2[k1, kx, k2] = True

        lut_fms = np.zeros((dim, dim, dim), dtype=bool)
        for (f, m, s), antal in frekv_fms.items():
            if antal >= min_traff:
                lut_fms[f, m, s] = True

        if ssum_bra:
            s_low, s_high = np.percentile(ssum_bra, [2.5, 97.5])
            lp_low, lp_high = np.percentile(logp_bra, [6.0, 82.0])

    godkanda_list = [r for r in itertools.product((0, 1, 2), repeat=antal_m) if lut_1x2[r.count(0), r.count(1), r.count(2)]]
    if not godkanda_list:
        godkanda_list = list(itertools.product((0, 1, 2), repeat=antal_m))
    rader_bas = np.array(godkanda_list, dtype=np.uint8)
    byten_bas = np.sum(rader_bas[:, :-1] != rader_bas[:, 1:], axis=1, dtype=np.uint8)
    return rader_bas, byten_bas, varde_kvot, lut_fms, lut_sb, float(s_low), float(s_high), float(lp_low), float(lp_high)
def kor_super_reducering_app(spel_namn, streck_m, max_budget):
    cfg = SPEL_KONFIG[spel_namn]
    antal_m = cfg["matcher"]
    ev_vikt = cfg["ev_vikt"]
    rader_bas, byten_bas, varde_kvot, lut_fms, lut_sb, s_low, s_high, lp_low, lp_high = ladda_modell_och_grundmatris(spel_namn)

    match_idx = np.arange(antal_m)
    rad_streck = streck_m[match_idx, rader_bas]
    ssum = np.sum(rad_streck, axis=1)

    min_streck_grans = 6.0 if spel_namn == "Topptipset" else 5.0
    m = (np.min(rad_streck, axis=1) > min_streck_grans) & (ssum >= s_low) & (ssum <= s_high)
    s_blk = np.clip((ssum // 25).astype(int), 0, 44)
    m &= lut_sb[s_blk, byten_bas]
    sub_rader = rader_bas[m] if np.sum(m) >= max_budget else rader_bas
    sub_streck = rad_streck[m] if np.sum(m) >= max_budget else rad_streck

    rank_m = np.argsort(np.argsort(-streck_m, axis=1), axis=1)
    rad_rank = rank_m[match_idx, sub_rader]
    fms_ok = lut_fms[np.sum(rad_rank == 0, axis=1), np.sum(rad_rank == 1, axis=1), np.sum(rad_rank == 2, axis=1)]
    kandidater = sub_rader[fms_ok] if np.sum(fms_ok) >= max_budget else sub_rader
    kand_streck = sub_streck[fms_ok] if np.sum(fms_ok) >= max_budget else sub_streck

    log_prob = np.sum(np.log(np.maximum(kand_streck, 1.0) / 100.0), axis=1)
    i_korr = (log_prob >= lp_low) & (log_prob <= lp_high)
    if np.sum(i_korr) >= max_budget:
        kandidater, kand_streck, log_prob = kandidater[i_korr], kand_streck[i_korr], log_prob[i_korr]

    p_int_matris = np.clip(np.rint(kand_streck).astype(int), 0, 100)
    ev_boost = np.sum(np.log(np.maximum(varde_kvot[kandidater, p_int_matris], 0.2)), axis=1)
    ordning = np.argsort(-(log_prob + ev_boost * ev_vikt))
    sorterade = kandidater[ordning]
    snitt_ev = float(np.mean(np.exp(ev_boost[ordning[:min(max_budget, len(ordning))]])))

    if len(sorterade) <= max_budget:
        return sorterade, snitt_ev

    skift = (np.arange(antal_m, dtype=np.uint32) * 2)
    koder = np.sum(sorterade.astype(np.uint32) << skift, axis=1)
    enkel_andringar = [np.uint32(alt << (pos * 2)) for pos in range(antal_m) for alt in (1, 2)]

    valda_idx, sedda_grannar = [], set()
    for i, kod in enumerate(koder):
        if kod not in sedda_grannar:
            valda_idx.append(i)
            sedda_grannar.add(kod)
            for mask in enkel_andringar:
                sedda_grannar.add(kod ^ mask)
            if len(valda_idx) >= max_budget:
                break

    if len(valda_idx) < max_budget:
        valda_set = set(valda_idx)
        for i in range(len(sorterade)):
            if i not in valda_set:
                valda_idx.append(i)
                if len(valda_idx) >= max_budget:
                    break
    return sorterade[valda_idx], snitt_ev
def berakna_optimal_insats_live(spel_namn, streck_m, manad_nr):
    cfg = SPEL_KONFIG[spel_namn]
    antal_m = cfg["matcher"]
    ar_guld = manad_nr in cfg["guld_manader"]
    kandidat_nivaer = [100, 250, 500, 1000, 2200, 3000, 5000] if antal_m == 13 else [100, 250, 500, 1000]

    # Kör en snabb körning på maxbeloppet eftersom de första N raderna motsvarar respektive nivå
    max_kand = max(kandidat_nivaer)
    valda_alla, _ = kor_super_reducering_app(spel_namn, streck_m, max_kand)
    if len(valda_alla) == 0:
        return 0, 1, 0.0, 0.0, "🔴 VILA", "Ingen kupongdata tillgänglig."

    rader_bas, byten_bas, varde_kvot, *_ = ladda_modell_och_grundmatris(spel_namn)
    match_idx = np.arange(antal_m)
    rad_streck_alla = streck_m[match_idx, valda_alla]
    p_int_alla = np.clip(np.rint(rad_streck_alla).astype(int), 0, 100)
    ev_per_rad = np.exp(np.sum(np.log(np.maximum(varde_kvot[valda_alla, p_int_alla], 0.2)), axis=1))
    sann_per_rad = np.prod(rad_streck_alla / 100.0, axis=1)

    utd_faktor = 0.65 if antal_m == 13 else 0.725
    basta_score = -1e9
    basta_info = None

    for niv in kandidat_nivaer:
        n_eff = min(int(niv), len(valda_alla))
        if n_eff <= 0:
            continue
        snitt_ev_n = float(np.mean(ev_per_rad[:n_eff]))
        chans_n = float(np.sum(sann_per_rad[:n_eff]))
        median_utd_n = float(np.median(1.0 / np.maximum(sann_per_rad[:n_eff], 1e-9))) * utd_faktor

        # Uppskattad förväntad ROI (%) utifrån EV, träffchans och utdelningsnivå
        utd_tak_faktor = min(1.35, max(0.55, median_utd_n / (150000.0 if antal_m == 13 else 2500.0)))
        forvantad_roi_pct = snitt_ev_n * 100.0 * (0.85 + 0.25 * utd_tak_faktor)
        if ar_guld:
            forvantad_roi_pct *= 1.12

        # Poängsätt avkastning per krona + täckningsbonus när utdelningen är hög
        score = forvantad_roi_pct + (chans_n * median_utd_n / max(niv, 1)) * 12.0
        if antal_m == 8 and niv > 250:
            score -= 18.0  # Topptipset (bara 8 rätt) straffas vid för breda system
        if spel_namn == "Europatipset" and niv > 500:
            score -= 12.0  # Europatipset presterar bäst koncentrerat + multiplikator

        if score > basta_score:
            basta_score = score
            basta_info = (niv, snitt_ev_n, forvantad_roi_pct, median_utd_n)

    opt_unika, opt_ev, est_roi, est_utd = basta_info
    _, ev_std = kor_super_reducering_app(spel_namn, streck_m, cfg["default_budget"])
    ska_spelas = (ev_std >= cfg["ev_grans"]) or (ar_guld and ev_std >= (cfg["ev_grans"] - 0.08)) or (opt_ev >= cfg["ev_grans"] + 0.05)


    if not ska_spelas:
        motivering = (
            f"Kupongen är för hårt favoritstreckad just nu (EV {opt_ev:.2f}x, ber. utdelning ca {est_utd:,.0f} kr). "
            f"Optimal insats är **0 kr (VILA)** – spara kassan!"
        ).replace(",", " ")
        return 0, 1, opt_ev, est_roi, "🔴 VILA (0 kr)", motivering

    # Föreslå multiplikator om koncentrerat 100-kronorssystem är bäst men bolaget normalt spelar större
    rek_mult = 1
    if opt_unika == 100 and spel_namn == "Europatipset":
        rek_mult = 10
        motivering = (
            f"Högst avkastning per krona fås på **100 unika rader** (EV **{opt_ev:.2f}x**, est. ROI **{est_roi:.0f} %**). "
            f"Vill bolaget satsa 1 000 kr: kör **100 rader × 10 kopior** istället för 1 000 svagare rader!"
        )
    elif opt_unika == 100 and spel_namn == "Topptipset":
        rek_mult = 5
        motivering = (
            f"Eftersom bara 8 rätt ger utdelning ger **100 unika rader** (EV **{opt_ev:.2f}x**, est. ROI **{est_roi:.0f} %**) bäst träffvärde. "
            f"Kör **100 kr** (eller **100 rader × 5 kopior = 500 kr**)."
        )
    else:
        motivering = (
            f"Kupongens streckfördelning & höga utdelningspotential (ca {est_utd:,.0f} kr) gör **{opt_unika:,} unika rader** "
            f"optimal (EV **{opt_ev:.2f}x**, est. återbetalning **{est_roi:.0f} %**)."
        ).replace(",", " ")

    return opt_unika, rek_mult, opt_ev, est_roi, f"🟢 {opt_unika:,} kr".replace(",", " "), motivering

def tolka_spelstopp(close_time_str):
    if not close_time_str:
        return None
    try:
        dt = datetime.fromisoformat(close_time_str.replace("Z", "+00:00"))
        if dt.tzinfo is None:
            dt = dt.replace(tzinfo=SV_TZ)
        return dt.astimezone(SV_TZ)
    except Exception:
        return None

def _tolka_tecken_fran_strang(text_val):
    if not text_val:
        return None
    s = str(text_val).strip().upper()
    if s in ("1", "X", "2"):
        return s
    if "-" in s or ":" in s:
        sep = "-" if "-" in s else ":"
        delar = [d.strip() for d in s.split(sep)]
        if len(delar) == 2 and delar[0].isdigit() and delar[1].isdigit():
            h, a = int(delar[0]), int(delar[1])
            return "1" if h > a else ("X" if h == a else "2")
    return None

def _extraktera_utfall_rekursivt(obj, djup=0):
    if djup > 5 or obj is None:
        return None, None
    if isinstance(obj, str):
        t = _tolka_tecken_fran_strang(obj)
        if t:
            stalln = obj.strip() if ("-" in obj or ":" in obj) else None
            return stalln, t
        return None, None
    if isinstance(obj, list):
        prio = ("FT", "FULL_TIME", "REGULAR", "CURRENT", "LIVE", "FINAL")
        for p_typ in prio:
            for item in obj:
                if isinstance(item, dict) and str(item.get("type", "")).upper() == p_typ:
                    st_res, tk_res = _extraktera_utfall_rekursivt(item, djup + 1)
                    if tk_res:
                        return st_res, tk_res
        for item in reversed(obj):
            st_res, tk_res = _extraktera_utfall_rekursivt(item, djup + 1)
            if tk_res:
                return st_res, tk_res
        return None, None
    if isinstance(obj, dict):
        for h_k, a_k in [
            ("homeScore", "awayScore"),
            ("homeGoals", "awayGoals"),
            ("homeTeamScore", "awayTeamScore"),
            ("scoreHome", "scoreAway"),
            ("home", "away"),
        ]:
            if obj.get(h_k) is not None and obj.get(a_k) is not None:
                try:
                    h, a = int(obj[h_k]), int(obj[a_k])
                    return f"{h} - {a}", ("1" if h > a else ("X" if h == a else "2"))
                except Exception:
                    pass
        parts = obj.get("participants") or obj.get("teams")
        if isinstance(parts, list) and len(parts) >= 2:
            p0, p1 = parts[0], parts[1]
            if isinstance(p0, dict) and isinstance(p1, dict):
                s0 = p0.get("score") if p0.get("score") is not None else p0.get("goals")
                s1 = p1.get("score") if p1.get("score") is not None else p1.get("goals")
                if s0 is not None and s1 is not None:
                    try:
                        h, a = int(s0), int(s1)
                        return f"{h} - {a}", ("1" if h > a else ("X" if h == a else "2"))
                    except Exception:
                        pass
        for key_namn in ("outcome", "result", "sign", "results", "score", "match", "sportEvent", "event"):
            if key_namn in obj and obj[key_namn] is not None:
                st_res, tk_res = _extraktera_utfall_rekursivt(obj[key_namn], djup + 1)
                if tk_res:
                    return st_res, tk_res
    return None, None
API_ARKIV_FIL = "api_arkiv_cache.json"

def _las_api_arkiv():
    if os.path.exists(API_ARKIV_FIL):
        try:
            with open(API_ARKIV_FIL, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            return {}
    return {}

def _spara_till_api_arkiv(spel_namn, omgang_nr, m_info, streck_m, akt_t, utd, stopp_dt):
    if not m_info or not str(omgang_nr).isdigit():
        return
    if any(t not in ("1", "X", "2") for t in akt_t):
        return  # Spara bara färdigspelade omgångar permanent
    with BEVAKNING_LAS:
        arkiv = _las_api_arkiv()
        arkiv[f"{spel_namn}_{omgang_nr}"] = {
            "omgang": int(omgang_nr),
            "matcher": m_info,
            "streck": streck_m.tolist(),
            "tecken": akt_t,
            "utdelning": {str(k): float(v) for k, v in utd.items()},
            "spelstopp": stopp_dt.isoformat() if stopp_dt else None,
        }
        with open(API_ARKIV_FIL, "w", encoding="utf-8") as f:
            json.dump(arkiv, f, ensure_ascii=False)

def hamta_kupong_och_resultat(spel_namn, omgang_nr=None, returnera_spelstopp=False, reserv_omgang=None):
    # 1. Kolla först permanent arkiv-cache & lokal Excel-historik (0 nätanrop!)
    if omgang_nr is not None and str(omgang_nr).isdigit():
        arkiv_post = _las_api_arkiv().get(f"{spel_namn}_{omgang_nr}")
        if arkiv_post:
            utd_a = {int(k): float(v) for k, v in arkiv_post.get("utdelning", {}).items()}
            st_a = tolka_spelstopp(arkiv_post.get("spelstopp"))
            s_arr = np.array(arkiv_post["streck"], dtype=np.float64)
            res_tuple = (arkiv_post["omgang"], arkiv_post["matcher"], s_arr, arkiv_post["tecken"], utd_a)
            return (*res_tuple, st_a) if returnera_spelstopp else res_tuple

        lokal_traff = _hamta_lokal_excel_detalj(spel_namn, "", str(omgang_nr))
        if lokal_traff is not None:
            o_l, m_l, s_l, a_l, u_l = lokal_traff
            return (o_l, m_l, s_l, a_l, u_l, None) if returnera_spelstopp else (o_l, m_l, s_l, a_l, u_l)
    cfg = SPEL_KONFIG[spel_namn]
    antal_m = cfg["matcher"]
    api_bas = cfg["api"]
    detalj_bas = ("https://api.spela." + "svenskaspel.se/draw/1/topptipset/draws") if spel_namn == "Topptipset" else api_bas

    draw = {}
    if omgang_nr is not None and str(omgang_nr).isdigit():
        resp = requests.get(f"{detalj_bas}/{omgang_nr}", headers=HEADERS, timeout=10)
        if resp.status_code == 200:
            draw = resp.json().get("draw", {})
    else:
        resp = requests.get(api_bas, headers=HEADERS, timeout=10)
        data = resp.json() if resp.status_code == 200 else {}
        draws_lista = data.get("draws", [])
        if spel_namn == "Topptipset":
            nu_check = datetime.now(SV_TZ)
            giltiga_topp = []
            for d in draws_lista:
                if str(d.get("drawNumber", "")).isdigit() and int(d["drawNumber"]) >= 3000:
                    st_tmp = tolka_spelstopp(d.get("closeTime") or d.get("regCloseTime"))
                    if st_tmp is not None and st_tmp > nu_check:
                        giltiga_topp.append((st_tmp, d))
            if giltiga_topp:
                giltiga_topp.sort(key=lambda x: x[0])
                draws_lista = [x[1] for x in giltiga_topp]
            else:
                draws_lista = [d for d in draws_lista if str(d.get("drawNumber", "")).isdigit() and int(d["drawNumber"]) >= 3000]
        if draws_lista:
            draw = draws_lista[0]
        elif reserv_omgang is not None and str(reserv_omgang).isdigit():
            r_backup = requests.get(f"{detalj_bas}/{reserv_omgang}", headers=HEADERS, timeout=10)
            if r_backup.status_code == 200:
                draw = r_backup.json().get("draw", {})
        if not draw:
            r_res_lista = requests.get(f"{detalj_bas}/results", headers=HEADERS, timeout=10)
            res_draws = r_res_lista.json().get("results", []) if r_res_lista.status_code == 200 else []
            if res_draws:
                senaste_nr = res_draws[0].get("drawNumber")
                r_backup = requests.get(f"{detalj_bas}/{senaste_nr}", headers=HEADERS, timeout=10)
                if r_backup.status_code == 200:
                    draw = r_backup.json().get("draw", {})

    omgang = draw.get("drawNumber", omgang_nr or (reserv_omgang if str(reserv_omgang).isdigit() else None) or "Okänd")
    spelstopp_dt = tolka_spelstopp(draw.get("closeTime") or draw.get("regCloseTime"))

    utdelning = {13: 0.0, 12: 0.0, 11: 0.0, 10: 0.0, 8: 0.0}
    facit_idx = {}
    facit_nr = {}
    facit_stallning = {}

    try:
        r_res = requests.get(f"{detalj_bas}/{omgang}/result", headers=HEADERS, timeout=10)
        if r_res.status_code == 200:
            res_json = r_res.json()
            res_data = res_json.get("result", res_json) if isinstance(res_json, dict) else {}
            ev_lista = (
                res_data.get("events")
                or res_data.get("drawEvents")
                or res_data.get("sportEvents")
                or []
            )
            for idx, ev in enumerate(ev_lista[:antal_m]):
                ev_nr = ev.get("eventNumber", idx + 1)
                st_res, tk_res = _extraktera_utfall_rekursivt(ev)
                if tk_res in ("1", "X", "2"):
                    facit_idx[idx] = tk_res
                    facit_nr[ev_nr] = tk_res
                    if st_res:
                        facit_stallning[ev_nr] = st_res

            for dist in res_data.get("distribution", []):
                namn = str(dist.get("name", ""))
                raw = str(dist.get("amount", "0")).replace(" ", "").replace(",", ".")
                try:
                    belopp = float(raw)
                except ValueError:
                    belopp = 0.0
                for n in (13, 12, 11, 10, 8):
                    if f"{n} rätt" in namn:
                        utdelning[n] = belopp
    except Exception:
        pass

    matcher_info = []
    streck_matris = np.zeros((antal_m, 3), dtype=np.float64)
    aktuella_tecken = []

    for idx, ev in enumerate(draw.get("drawEvents", [])[:antal_m]):
        ev_nr = ev.get("eventNumber", idx + 1)
        namn = ev.get("eventDescription", f"Match {ev_nr}")
        sf = ev.get("svenskaFolket", {})
        p1, px, p2 = float(sf.get("one", 33)), float(sf.get("x", 33)), float(sf.get("two", 34))
        streck_matris[idx] = [p1, px, p2]

        match_data = ev.get("match", {})
        status = match_data.get("status", ev.get("status", "Ej startad"))

        st_ev, tk_ev = _extraktera_utfall_rekursivt(ev)
        if tk_ev in ("1", "X", "2"):
            tecken = tk_ev
            resultat_str = st_ev or facit_stallning.get(ev_nr, "Slut")
        elif ev_nr in facit_nr:
            tecken = facit_nr[ev_nr]
            resultat_str = facit_stallning.get(ev_nr, "Slut")
        elif idx in facit_idx:
            tecken = facit_idx[idx]
            resultat_str = facit_stallning.get(ev_nr, "Slut")
        else:
            tecken = None
            resultat_str = "- : -"

        aktuella_tecken.append(tecken)
        matcher_info.append({
            "Match": ev_nr, "Lag": namn, "Ställning": resultat_str,
            "Tecken": tecken if tecken else "Ej startad", "Status": status,
            "1 (%)": p1, "X (%)": px, "2 (%)": p2
        })

    if matcher_info and aktuella_tecken and all(t in ("1", "X", "2") for t in aktuella_tecken):
        _spara_till_api_arkiv(spel_namn, omgang, matcher_info, streck_matris, aktuella_tecken, utdelning, spelstopp_dt)

    if returnera_spelstopp:
        return omgang, matcher_info, streck_matris, aktuella_tecken, utdelning, spelstopp_dt
    return omgang, matcher_info, streck_matris, aktuella_tecken, utdelning

def berakna_schema_intervall_min(kvar_min):
    if kvar_min is None:
        return 60, "Väntar på kupong (60 min)"
    if kvar_min <= 0:
        return None, "Spelstopp passerat"
    if kvar_min > 24 * 60:
        return 60, "Mer än 24h kvar (startar 24h före stopp)"
    if kvar_min > 2 * 60:
        return 60, "24h–2h före stopp (varje timme)"
    if kvar_min > 30:
        return 15, "2h–30 min före stopp (var 15:e min)"
    return 5, "30–0 min före stopp (var 5:e min)"

def las_bevakningshistorik():
    with BEVAKNING_LAS:
        if os.path.exists(BEVAKNING_FIL):
            try:
                with open(BEVAKNING_FIL, "r", encoding="utf-8") as f:
                    return json.load(f)
            except Exception:
                return []
        return []

def spara_bevakningspost(post):
    with BEVAKNING_LAS:
        lista = []
        if os.path.exists(BEVAKNING_FIL):
            try:
                with open(BEVAKNING_FIL, "r", encoding="utf-8") as f:
                    lista = json.load(f)
            except Exception:
                lista = []
        nyckel = (post["spel"], str(post["omgang"]), post["tidpunkt"][:16])
        if not any((x["spel"], str(x["omgang"]), x["tidpunkt"][:16]) == nyckel for x in lista):
            lista.insert(0, post)
            with open(BEVAKNING_FIL, "w", encoding="utf-8") as f:
                json.dump(lista, f, ensure_ascii=False, indent=2)

def las_torrspel_historik():
    with BEVAKNING_LAS:
        if os.path.exists(TORRSPEL_FIL):
            try:
                with open(TORRSPEL_FIL, "r", encoding="utf-8") as f:
                    return json.load(f)
            except Exception:
                return {}
        return {}

def skapa_och_spara_torrspel_for_omgang(spel_namn, omgang_nu, streck_nu, spelstopp_dt, tvinga=False, tidpunkt_etikett="5min_fore"):
    if not str(omgang_nu).isdigit():
        return None
    cfg = SPEL_KONFIG[spel_namn]
    nyckel = f"{spel_namn}_{omgang_nu}"
    befintliga = las_torrspel_historik()
    bef_post = befintliga.get(nyckel, {})

    if not tvinga and tidpunkt_etikett == "2h_fore" and "nivaer_2h" in bef_post:
        return bef_post
    if not tvinga and tidpunkt_etikett == "1h_fore" and "nivaer_1h" in bef_post:
        return bef_post
    if not tvinga and tidpunkt_etikett == "30min_fore" and "nivaer_30min" in bef_post:
        return bef_post
    if not tvinga and tidpunkt_etikett == "15min_fore" and "nivaer_15min" in bef_post:
        return bef_post
    if not tvinga and tidpunkt_etikett == "5min_fore" and bef_post.get("klar_5min"):
        return bef_post

    nu_sv = datetime.now(SV_TZ)
    tecken_map = np.array(["1", "X", "2"])
    system_per_niva = {}

    for belopp in TORRSPEL_NIVAER:
        valda_unika, snitt_ev = kor_super_reducering_app(spel_namn, streck_nu, int(belopp))
        rader_str = ["".join(r) for r in tecken_map[valda_unika]]
        system_per_niva[str(belopp)] = {
            "ev": round(float(snitt_ev), 3),
            "rader": rader_str
        }

    _, snitt_ev_std = kor_super_reducering_app(spel_namn, streck_nu, cfg["default_budget"])
    ar_guld = nu_sv.month in cfg["guld_manader"]
    ska_spelas = (snitt_ev_std >= cfg["ev_grans"]) or (ar_guld and snitt_ev_std >= (cfg["ev_grans"] - 0.08))

    post = dict(bef_post)
    post["spel"] = spel_namn
    post["omgang"] = omgang_nu
    post["spelstopp"] = spelstopp_dt.strftime("%Y-%m-%d %H:%M") if spelstopp_dt else post.get("spelstopp", "Okänd")

    if tidpunkt_etikett == "2h_fore":
        post["skapad_2h"] = nu_sv.strftime("%Y-%m-%d %H:%M")
        post["rekommendation_2h"] = "GRÖNT LJUS" if ska_spelas else "VILA"
        post["ev_standard_2h"] = round(float(snitt_ev_std), 3)
        post["nivaer_2h"] = system_per_niva
        if "nivaer" not in post:
            post["skapad"] = post["skapad_2h"]
            post["rekommendation"] = post["rekommendation_2h"]
            post["ev_standard"] = post["ev_standard_2h"]
            post["nivaer"] = system_per_niva
    elif tidpunkt_etikett == "1h_fore":
        post["skapad_1h"] = nu_sv.strftime("%Y-%m-%d %H:%M")
        post["rekommendation_1h"] = "GRÖNT LJUS" if ska_spelas else "VILA"
        post["ev_standard_1h"] = round(float(snitt_ev_std), 3)
        post["nivaer_1h"] = system_per_niva
        post["skapad"] = post["skapad_1h"]
        post["rekommendation"] = post["rekommendation_1h"]
        post["ev_standard"] = post["ev_standard_1h"]
        post["nivaer"] = system_per_niva
    elif tidpunkt_etikett == "30min_fore":
        post["skapad_30min"] = nu_sv.strftime("%Y-%m-%d %H:%M")
        post["rekommendation_30min"] = "GRÖNT LJUS" if ska_spelas else "VILA"
        post["ev_standard_30min"] = round(float(snitt_ev_std), 3)
        post["nivaer_30min"] = system_per_niva
        post["skapad"] = post["skapad_30min"]
        post["rekommendation"] = post["rekommendation_30min"]
        post["ev_standard"] = post["ev_standard_30min"]
        post["nivaer"] = system_per_niva
    else:
        post["skapad"] = nu_sv.strftime("%Y-%m-%d %H:%M")
        post["rekommendation"] = "GRÖNT LJUS" if ska_spelas else "VILA"
        post["ev_standard"] = round(float(snitt_ev_std), 3)
        post["nivaer"] = system_per_niva
        post["klar_5min"] = True


    with BEVAKNING_LAS:
        data = {}
        if os.path.exists(TORRSPEL_FIL):
            try:
                with open(TORRSPEL_FIL, "r", encoding="utf-8") as f:
                    data = json.load(f)
            except Exception:
                data = {}
        data[nyckel] = post
        with open(TORRSPEL_FIL, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False)
    return post
def kor_en_bevakningskontroll():
    nu_sv = datetime.now(SV_TZ)
    for spel_namn, cfg in SPEL_KONFIG.items():
        try:
            omgang_nu, matcher_info, streck_nu, _, _, spelstopp_dt = hamta_kupong_och_resultat(
                spel_namn, None, returnera_spelstopp=True
            )
            if not matcher_info or spelstopp_dt is None:
                continue
            kvar_sek = (spelstopp_dt - nu_sv).total_seconds()
            kvar_min = int(kvar_sek // 60)
            if kvar_sek <= 0:
                continue

            if kvar_min <= 72 * 60:
                spara_test_1kr_pa_disk(spel_namn, omgang_nu, streck_nu, spelstopp_dt)

            if kvar_min > 24 * 60:
                continue

            if 105 <= kvar_min <= 135:
                if "nivaer_2h" not in las_torrspel_historik().get(f"{spel_namn}_{omgang_nu}", {}):
                    spara_klara_txt_paket_pa_disk(spel_namn, omgang_nu, streck_nu, spelstopp_dt, "2h_fore")
                skapa_och_spara_torrspel_for_omgang(spel_namn, omgang_nu, streck_nu, spelstopp_dt, tvinga=False, tidpunkt_etikett="2h_fore")

            if 50 <= kvar_min <= 70:
                if "nivaer_1h" not in las_torrspel_historik().get(f"{spel_namn}_{omgang_nu}", {}):
                    spara_klara_txt_paket_pa_disk(spel_namn, omgang_nu, streck_nu, spelstopp_dt, "1h_fore")
                skapa_och_spara_torrspel_for_omgang(spel_namn, omgang_nu, streck_nu, spelstopp_dt, tvinga=False, tidpunkt_etikett="1h_fore")

            if 22 <= kvar_min <= 38:
                if "nivaer_30min" not in las_torrspel_historik().get(f"{spel_namn}_{omgang_nu}", {}):
                    spara_klara_txt_paket_pa_disk(spel_namn, omgang_nu, streck_nu, spelstopp_dt, "30min_fore")
                skapa_och_spara_torrspel_for_omgang(spel_namn, omgang_nu, streck_nu, spelstopp_dt, tvinga=False, tidpunkt_etikett="30min_fore")

            if 11 <= kvar_min <= 21:
                if "nivaer_15min" not in las_torrspel_historik().get(f"{spel_namn}_{omgang_nu}", {}):
                    spara_klara_txt_paket_pa_disk(spel_namn, omgang_nu, streck_nu, spelstopp_dt, "15min_fore")
                skapa_och_spara_torrspel_for_omgang(spel_namn, omgang_nu, streck_nu, spelstopp_dt, tvinga=False, tidpunkt_etikett="15min_fore")

            if 0 <= kvar_min <= 10:
                skapa_och_spara_torrspel_for_omgang(spel_namn, omgang_nu, streck_nu, spelstopp_dt, tvinga=False, tidpunkt_etikett="5min_fore")

            intervall_min, fas_txt = berakna_schema_intervall_min(kvar_min)
            historik = las_bevakningshistorik()
            senaste_for_spel = next(
                (x for x in historik if x["spel"] == spel_namn and str(x["omgang"]) == str(omgang_nu)),
                None
            )
            if senaste_for_spel is not None:
                try:
                    senaste_dt = datetime.fromisoformat(senaste_for_spel["tidpunkt"])
                    if (nu_sv - senaste_dt).total_seconds() < (intervall_min * 60 - 25):
                        continue
                except Exception:
                    pass

            antal_m = cfg["matcher"]
            budget_std = cfg["default_budget"]
            valda_unika, snitt_ev = kor_super_reducering_app(spel_namn, streck_nu, budget_std)
            rad_streck = streck_nu[np.arange(antal_m), valda_unika]
            sann = np.prod(rad_streck / 100.0, axis=1)
            chans_pct = float(np.sum(sann)) * 100.0
            utd_kr = float(np.median(1.0 / np.maximum(sann, 1e-9)) * (0.65 if antal_m == 13 else 0.725))
            ar_guld = nu_sv.month in cfg["guld_manader"]
            ska_spelas = (snitt_ev >= cfg["ev_grans"]) or (ar_guld and snitt_ev >= (cfg["ev_grans"] - 0.08))


            streck_detaljer = [
                {
                    "match": m["Match"],
                    "lag": m["Lag"],
                    "p1": m["1 (%)"],
                    "px": m["X (%)"],
                    "p2": m["2 (%)"],
                    "status": m["Status"]
                }
                for m in matcher_info
            ]

            spara_bevakningspost({
                "tidpunkt": nu_sv.isoformat(timespec="seconds"),
                "klockslag": nu_sv.strftime("%Y-%m-%d %H:%M"),
                "spel": spel_namn,
                "omgang": omgang_nu,
                "spelstopp": spelstopp_dt.strftime("%Y-%m-%d %H:%M"),
                "kvar_min": kvar_min,
                "fas": fas_txt,
                "budget_kr": budget_std,
                "ev": round(snitt_ev, 3),
                "beraknad_utd": round(utd_kr, 0),
                "vinstchans_pct": round(chans_pct, 4),
                                "rekommendation": "GRÖNT LJUS" if ska_spelas else "VILA",
                                "streck": streck_detaljer
            })
        except Exception:
            continue
    try:
        synka_avslutade_omgangar_till_cache()
    except Exception:
        pass


def bakgrunds_bevakningsloop():
    senaste_full_synk_dag = ""
    time.sleep(30)  # Låt gränssnittet ladda klart först
    try:
        _spara_uppstarts_snapshot_alla_spel()
    except Exception:
        pass
    while True:
        kor_en_bevakningskontroll()
        idag_nu = datetime.now(SV_TZ).date().isoformat()
        if senaste_full_synk_dag != idag_nu:
            try:
                uppdatera_historik_cache_till_idag(max_nya_per_spel=40)
                senaste_full_synk_dag = idag_nu
            except Exception:
                pass
        for f_auto in (CACHE_FIL, API_ARKIV_FIL, DUNDER_TEST_CACHE_FIL, BEVAKNING_FIL, TORRSPEL_FIL):
            auto_spara_fil_till_github(f_auto)
        time.sleep(60)

@st.cache_resource
def starta_bakgrundstrad():
    t = threading.Thread(target=bakgrunds_bevakningsloop, daemon=True)
    t.start()
    return True

starta_bakgrundstrad()

if st.query_params.get("cron") == "1":
    kor_en_bevakningskontroll()
    st.stop()
def bygg_bevakning_csv(historik_lista):
    rader_csv = [
        "Tidpunkt;Spel;Omgang;Spelstopp;Kvar_Min;Fas;Budget_Kr;EV;Beraknad_Utdelning;Rekommendation;Streckfordelning_1_X_2"
    ]
    for p in historik_lista:
        streck_str = " | ".join(
            f"M{m['match']}:{m['lag']}({m['p1']:.0f}/{m['px']:.0f}/{m['p2']:.0f})"
            for m in p.get("streck", [])
        )
        rader_csv.append(
            f"{p.get('klockslag','')};{p.get('spel','')};{p.get('omgang','')};{p.get('spelstopp','')};"
            f"{p.get('kvar_min','')};{p.get('fas','')};{p.get('budget_kr','')};{p.get('ev','')};"
            f"{p.get('beraknad_utd','')};{p.get('rekommendation','')};{streck_str}"
        )
    return "\ufeff" + "\n".join(rader_csv)

def spara_system_rader(spel_namn, omgang, rader_lista, mult=1):
    fil = SPEL_KONFIG[spel_namn]["sparad_json"]
    with open(fil, "w", encoding="utf-8") as f:
        json.dump({"omgang": omgang, "rader": rader_lista, "mult": mult}, f)

def las_system_rader(spel_namn):
    fil = SPEL_KONFIG[spel_namn]["sparad_json"]
    if not os.path.exists(fil):
        return None, [], 1
    with open(fil, "r", encoding="utf-8") as f:
        data = json.load(f)
        return data.get("omgang"), data.get("rader", []), int(data.get("mult", 1))
def normalisera_historik_datum(raw_datum, raw_omg=None):
    s = str(raw_datum or "").strip()[:10]
    if len(s) == 10 and s[4] == "-" and s[7] == "-":
        try:
            ar = int(s[:4])
            if 1990 <= ar <= date.today().year + 1:
                date.fromisoformat(s)
                return s
        except Exception:
            pass
    omg_s = str(raw_omg or "").strip()
    if len(omg_s) == 6 and omg_s.isdigit() and omg_s.startswith(("19", "20")):
        try:
            ar_o, v_o = int(omg_s[:4]), int(omg_s[4:])
            if 1990 <= ar_o <= date.today().year + 1 and 1 <= v_o <= 53:
                return date.fromisocalendar(ar_o, min(v_o, 52), 6).isoformat()
        except Exception:
            pass
    try:
        tal = float(str(raw_datum).strip())
        if 30000 <= tal <= 60000:
            return (date(1899, 12, 30) + timedelta(days=int(tal))).isoformat()
    except Exception:
        pass
    return ""

@st.cache_data
def _hamta_lokal_excel_detalj(spel_namn, datum_str, omg_str):
    cfg = SPEL_KONFIG[spel_namn]
    excel_fil = cfg["fil"]
    antal_m = cfg["matcher"]
    if not os.path.exists(excel_fil):
        return None
    try:
        wb = openpyxl.load_workbook(excel_fil, data_only=True, read_only=True)
        ws = wb["Historik"]
        for row in ws.iter_rows(min_row=2, values_only=True):
            if not row or len(row) < 9:
                continue
            if spel_namn == "Stryktipset":
                raw_d = row[0]
                rad = str(row[1] or "").strip().upper()
                if len(rad) != 13:
                    continue
                s1 = [float(x) for x in str(row[6]).split(",")]
                sx = [float(x) for x in str(row[7]).split(",")]
                s2 = [float(x) for x in str(row[8]).split(",")]
                utd_map = {
                    13: float(row[2] or 0),
                    12: float(row[3] or 0),
                    11: float(row[4] or 0),
                    10: float(row[5] or 0),
                    8: 0.0,
                }
                omg_val = str(row[9]).strip() if len(row) > 9 and row[9] is not None else ""
            else:
                if len(row) < 11:
                    continue
                raw_d = row[0]
                omg_val = str(row[1] or "").strip()
                rad = str(row[2] or "").strip().upper()
                if len(rad) != antal_m:
                    continue
                s1 = [float(x) for x in str(row[8]).split(",")]
                sx = [float(x) for x in str(row[9]).split(",")]
                s2 = [float(x) for x in str(row[10]).split(",")]
                utd_map = {
                    13: float(row[3] or 0) if antal_m == 13 else 0.0,
                    12: float(row[4] or 0) if antal_m == 13 else 0.0,
                    11: float(row[5] or 0) if antal_m == 13 else 0.0,
                    10: float(row[6] or 0) if antal_m == 13 else 0.0,
                    8: float(row[7] or 0) if antal_m == 8 else 0.0,
                }

            if isinstance(raw_d, datetime):
                d_s = raw_d.date().isoformat()
            elif isinstance(raw_d, date):
                d_s = raw_d.isoformat()
            else:
                d_s = normalisera_historik_datum(raw_d, omg_val)

            if (datum_str and d_s == datum_str) or (omg_str and omg_val == omg_str):
                wb.close()
                streck_m = np.column_stack([s1, sx, s2]).astype(np.float64)
                akt_rad = list(rad)
                m_info = [
                    {
                        "Match": i + 1,
                        "Lag": f"Match {i + 1} (Arkiv {d_s})",
                        "Ställning": "Arkiv",
                        "Tecken": akt_rad[i],
                        "Status": "Slut",
                        "1 (%)": s1[i],
                        "X (%)": sx[i],
                        "2 (%)": s2[i],
                    }
                    for i in range(antal_m)
                ]
                return (omg_val or omg_str), m_info, streck_m, akt_rad, utd_map
        wb.close()
    except Exception:
        pass
    return None

def hamta_omg_fran_datum_eller_nr(spel_namn, omg_varde, datum_str):
    omg_s = str(omg_varde or "").strip()
    lokal_traff = _hamta_lokal_excel_detalj(spel_namn, str(datum_str or "")[:10], omg_s)
    if lokal_traff is not None:
        return lokal_traff
    bev_lista = las_bevakningshistorik()
    bev_traffar = [b for b in bev_lista if b.get("spel") == spel_namn and str(b.get("omgang")) == omg_s and b.get("streck")]
    if bev_traffar:
        b_post = min(bev_traffar, key=lambda x: int(x.get("kvar_min", 999)))
        antal_m = SPEL_KONFIG[spel_namn]["matcher"]
        detalj_bas = ("https://api.spela." + "svenskaspel.se/draw/1/topptipset/draws") if spel_namn == "Topptipset" else SPEL_KONFIG[spel_namn]["api"]
        facit_r, utd_r = _hamta_utdelning_och_facit_for_cache(detalj_bas, omg_s, antal_m)
        streck_b = np.array([[m["p1"], m["px"], m["p2"]] for m in b_post["streck"][:antal_m]], dtype=np.float64)
        m_info_b = [
            {
                "Match": m.get("match", i + 1),
                "Lag": m.get("lag", f"Match {i + 1}"),
                "Ställning": "Slut" if i < len(facit_r) and facit_r[i] else "- : -",
                "Tecken": facit_r[i] if i < len(facit_r) and facit_r[i] else "Ej startad",
                "Status": "Slut",
                "1 (%)": m["p1"],
                "X (%)": m["px"],
                "2 (%)": m["p2"],
            }
            for i, m in enumerate(b_post["streck"][:antal_m])
        ]
        return omg_s, m_info_b, streck_b, facit_r, utd_r

    # Kolla även om streckprocent + lagnamn finns sparade lokalt i spelfördelning_historik.json
    bev_lista = las_bevakningshistorik()
    bev_traffar = [b for b in bev_lista if b.get("spel") == spel_namn and str(b.get("omgang")) == omg_s and b.get("streck")]
    if bev_traffar:
        b_post = min(bev_traffar, key=lambda x: int(x.get("kvar_min", 999)))
        antal_m = SPEL_KONFIG[spel_namn]["matcher"]
        detalj_bas = ("https://api.spela." + "svenskaspel.se/draw/1/topptipset/draws") if spel_namn == "Topptipset" else SPEL_KONFIG[spel_namn]["api"]
        facit_r, utd_r = _hamta_utdelning_och_facit_for_cache(detalj_bas, omg_s, antal_m)
        streck_b = np.array([[m["p1"], m["px"], m["p2"]] for m in b_post["streck"][:antal_m]], dtype=np.float64)
        m_info_b = [
            {
                "Match": m.get("match", i + 1),
                "Lag": m.get("lag", f"Match {i + 1}"),
                "Ställning": "Slut" if i < len(facit_r) and facit_r[i] else "- : -",
                "Tecken": facit_r[i] if i < len(facit_r) and facit_r[i] else "Ej startad",
                "Status": "Slut",
                "1 (%)": m["p1"],
                "X (%)": m["px"],
                "2 (%)": m["p2"],
            }
            for i, m in enumerate(b_post["streck"][:antal_m])
        ]
        return omg_s, m_info_b, streck_b, facit_r, utd_r


    if omg_s.isdigit() and int(omg_s) < 50000:
        return hamta_kupong_och_resultat(spel_namn, int(omg_s))
    cfg = SPEL_KONFIG[spel_namn]
    detalj_bas = ("https://api.spela." + "svenskaspel.se/draw/1/topptipset/draws") if spel_namn == "Topptipset" else cfg["api"]
    if datum_str and len(datum_str) == 10:
        try:
            mal_d = date.fromisoformat(datum_str)
            r_nu = requests.get(cfg["api"], headers=HEADERS, timeout=6)
            start_nr = 0
            if r_nu.status_code == 200 and r_nu.json().get("draws"):
                start_nr = int(r_nu.json()["draws"][0].get("drawNumber", 0))
            if start_nr == 0:
                r_res = requests.get(f"{detalj_bas}/results", headers=HEADERS, timeout=6)
                if r_res.status_code == 200 and r_res.json().get("results"):
                    start_nr = int(r_res.json()["results"][0].get("drawNumber", 0))
            if start_nr > 0:
                veckor_bak = max(0, int((date.today() - mal_d).days // 7))
                gissning = max(1, start_nr - veckor_bak)
                for kand in range(gissning + 3, max(1, gissning - 5), -1):
                    omg_k, m_k, str_k, akt_k, utd_k, st_dt = hamta_kupong_och_resultat(spel_namn, kand, returnera_spelstopp=True)
                    if m_k and st_dt and abs((st_dt.date() - mal_d).days) <= 2:
                        return omg_k, m_k, str_k, akt_k, utd_k
        except Exception:
            pass
    return omg_varde, [], np.zeros((cfg["matcher"], 3)), [], {13: 0.0, 12: 0.0, 11: 0.0, 10: 0.0, 8: 0.0}

def bygg_datum_och_kalender(cache_data, vald_period, b_stryk, b_europa, b_topp):
    budget_map = {"Stryktipset": b_stryk, "Europatipset": b_europa, "Topptipset": b_topp}
    kort_namn = {"Stryktipset": "Stryk", "Europatipset": "Europa", "Topptipset": "Topp"}
    datum_dict = {}
    max_giltigt_datum = date.today().isoformat()

    for spel, b_val in budget_map.items():
        if b_val <= 0 or spel not in cache_data:
            continue
        for post in cache_data[spel].get("poster", []):
            d_str = normalisera_historik_datum(post.get("datum"), post.get("omg"))
            if not d_str or d_str > max_giltigt_datum:
                continue



            try:
                date.fromisoformat(d_str)
            except ValueError:
                continue
            vinst = float(post["vinster"].get(str(b_val), 0.0))
            netto = vinst - b_val
            datum_dict.setdefault(d_str, []).append({
                "spel": spel, "kort": kort_namn[spel], "omg": post["omg"],
                "kost": b_val, "vinst": vinst, "netto": netto
            })

    alla_datum = sorted(datum_dict.keys(), reverse=True)
    if not alla_datum:
        return "<p>Ingen data i cache.</p>", {}, "<p>Ingen data</p>"

    if vald_period == "Senaste 12 månaderna":
        senaste_d = date.fromisoformat(alla_datum[0])
        manader_lista = []
        y, m = senaste_d.year, senaste_d.month
        for _ in range(12):
            manader_lista.append((y, m))
            m -= 1
            if m == 0:
                m = 12
                y -= 1
        manader_lista.reverse()
    else:
        valt_ar = int(vald_period)
        manader_lista = [(valt_ar, m) for m in range(1, 13)]

    man_namn = {
        1: "Jan", 2: "Feb", 3: "Mar", 4: "Apr", 5: "Maj", 6: "Jun",
        7: "Jul", 8: "Aug", 9: "Sep", 10: "Okt", 11: "Nov", 12: "Dec"
    }

    html = '<div style="overflow-x:auto; max-height:540px; border:1px solid #444; border-radius:6px;">'
    html += '<table style="width:100%; border-collapse:collapse; font-size:12px; text-align:center;">'
    html += '<thead style="position:sticky; top:0; z-index:2; background-color:#262730; color:white;"><tr>'
    html += '<th style="padding:8px; border:1px solid #444; position:sticky; left:0; background-color:#262730; z-index:3;">Dag</th>'
    for yy, mm in manader_lista:
        html += f'<th style="padding:8px; border:1px solid #444; min-width:95px;">{man_namn[mm]} {yy}</th>'
    html += '</tr></thead><tbody>'

    for dag in range(1, 32):
        html += f'<tr><td style="padding:6px; font-weight:bold; border:1px solid #ddd; position:sticky; left:0; background-color:#f0f2f6; color:#111; z-index:1;">{dag}</td>'
        for yy, mm in manader_lista:
            d_key = f"{yy:04d}-{mm:02d}-{dag:02d}"
            poster = datum_dict.get(d_key, [])
            if not poster:
                html += '<td style="padding:5px; border:1px solid #eee; color:#bbb;">-</td>'
            else:
                har_vinst = any(x["netto"] > 0 for x in poster)
                bg = "background-color:#d4edda; color:#155724;" if har_vinst else "background-color:#f8d7da; color:#721c24;"
                rader_txt = "<br>".join(f"<b>{x['kort']}</b> #{x['omg']} ({x['netto']:+,.0f})".replace(",", " ") for x in poster)
                html += f'<td style="padding:5px; border:1px solid #ccc; white-space:nowrap; {bg}">{rader_txt}</td>'
        html += '</tr>'
    html += '</tbody></table></div>'

    nedladdning_html = (
        f'<!DOCTYPE html><html lang="sv"><head><meta charset="utf-8">'
        f'<meta name="viewport" content="width=device-width, initial-scale=1">'
        f'<title>{LAG_NAMN} – Färgkodad Spelkalender</title>'
        f'<style>body{{font-family:sans-serif; padding:12px; background:#fff; color:#111;}} h2{{margin-bottom:4px;}} p{{color:#444; font-size:14px;}}</style>'
        f'</head><body><h2>⚽ {LAG_NAMN} – Spelkalender ({vald_period})</h2>'
        f'<p>Insats: Stryktipset {b_stryk} kr | Europatipset {b_europa} kr | Topptipset {b_topp} kr. Grön = minst ett spel med vinst.</p>'
        f'{html}</body></html>'
    )

    return html, datum_dict, nedladdning_html
def hamta_kommande_spelstopp_och_ics(larm_minuter_lista):
    kommande = []
    nu_sv = datetime.now(SV_TZ)
    for spel_namn in ("Stryktipset", "Europatipset", "Topptipset"):
        try:
            omg, matcher_info, _, _, _, stopp_dt = hamta_kupong_och_resultat(
                spel_namn, None, returnera_spelstopp=True
            )
            if matcher_info and stopp_dt is not None and stopp_dt > nu_sv:
                kommande.append({
                    "Spel": spel_namn,
                    "Omgång": f"#{omg}",
                    "Spelstopp": stopp_dt.strftime("%Y-%m-%d %H:%M"),
                    "Tid kvar": f"{int((stopp_dt - nu_sv).total_seconds() // 3600)} h {int(((stopp_dt - nu_sv).total_seconds() % 3600) // 60)} min",
                    "dt": stopp_dt,
                    "omg_nr": omg
                })
        except Exception:
            continue

    kommande.sort(key=lambda x: x["dt"])
    ics_rader = [
        "BEGIN:VCALENDAR",
        "VERSION:2.0",
        "PRODID:-//Andelstravet//Bolagsspel//SV",
        "CALSCALE:GREGORIAN",
        "METHOD:PUBLISH"
    ]
    nu_utc = datetime.now(ZoneInfo("UTC")).strftime("%Y%m%dT%H%M%SZ")

    for ev in kommande:
        start_utc = ev["dt"].astimezone(ZoneInfo("UTC")).strftime("%Y%m%dT%H%M%SZ")
        slut_utc = (ev["dt"] + timedelta(minutes=15)).astimezone(ZoneInfo("UTC")).strftime("%Y%m%dT%H%M%SZ")
        uid = f"andelstravet-{ev['Spel'].lower()}-{ev['omg_nr']}@svenskaspel"
        ics_rader.extend([
            "BEGIN:VEVENT",
            f"UID:{uid}",
            f"DTSTAMP:{nu_utc}",
            f"DTSTART:{start_utc}",
            f"DTEND:{slut_utc}",
            f"SUMMARY:⚽ Spelstopp {ev['Spel']} {ev['Omgång']} ({LAG_NAMN})",
            f"DESCRIPTION:Dags att lämna in systemet / köpa andel i {LAG_NAMN}!\\nÖppna laget: {LAG_LANK}",
            f"URL:{LAG_LANK}"
        ])
        for larm_min in larm_minuter_lista:
            ics_rader.extend([
                "BEGIN:VALARM",
                "ACTION:DISPLAY",
                f"DESCRIPTION:⏰ {larm_min} min kvar till spelstopp för {ev['Spel']} {ev['Omgång']} ({LAG_NAMN})!",
                f"TRIGGER:-PT{int(larm_min)}M",
                "END:VALARM"
            ])
        ics_rader.append("END:VEVENT")

    ics_rader.append("END:VCALENDAR")
    return kommande, "\r\n".join(ics_rader)
def visa_aterbetalning_och_tabell(spel_namn, cache_data, ant_andelar):
    cfg_sp = SPEL_KONFIG[spel_namn]
    st.subheader(f"🎮 {spel_namn} – Återbetalning, Prognos & Månadstabell")
    with st.expander(f"📋 FAKTARUTA: Så har {spel_namn} presterat historiskt", expanded=True):
        st.markdown(cfg_sp["faktaruta"])

    spel_cache = cache_data.get(spel_namn, {})
    tillgangliga_nivaer = sorted(spel_cache.get("nivaer", [100, 250, 500, 1000, 2200, 5000]))
    poster_lista = spel_cache.get("poster", [])

    manad_namn = {
        1: "Januari", 2: "Februari", 3: "Mars", 4: "April", 5: "Maj", 6: "Juni",
        7: "Juli", 8: "Augusti", 9: "September", 10: "Oktober", 11: "November", 12: "December"
    }

    col_b, col_p, col_extra = st.columns([1.2, 1.4, 1.4])
    with col_b:
        def_idx = tillgangliga_nivaer.index(cfg_sp["default_budget"]) if cfg_sp["default_budget"] in tillgangliga_nivaer else 0
        prov_budget = st.selectbox("Välj spelbelopp per omgång (kr):", tillgangliga_nivaer, index=def_idx, key=f"sel_b_{spel_namn}")
    with col_p:
        urval_typ = st.selectbox(
            "Urval / Historiska omgångar:",
            [
                "Alla (Hela historiken)",
                "X antal omgångar bakåt (frival)",
                "Samma månad flera år",
                "Specifik månad (senaste året)"
            ],
            index=0,
            key=f"sel_p_{spel_namn}"
        )

    urval_p = poster_lista
    with col_extra:
        if urval_typ == "X antal omgångar bakåt (frival)":
            max_o = max(1, len(poster_lista))
            ant_frival = st.number_input("Antal omgångar bakåt:", min_value=1, max_value=max_o, value=min(52, max_o), step=5, key=f"frival_{spel_namn}")
            urval_p = poster_lista[:int(ant_frival)]
        elif urval_typ == "Samma månad flera år":
            vald_m_nr = st.selectbox("Välj månad (alla år):", list(range(1, 13)), format_func=lambda m: manad_namn[m], key=f"m_flera_{spel_namn}")
            urval_p = [p for p in poster_lista if int(p.get("manad", 0)) == vald_m_nr]
        elif urval_typ == "Specifik månad (senaste året)":
            vald_m_nr = st.selectbox("Välj månad (senaste året):", list(range(1, 13)), format_func=lambda m: manad_namn[m], key=f"m_sen_{spel_namn}")
            m_poster = [p for p in poster_lista if int(p.get("manad", 0)) == vald_m_nr]
            if m_poster:
                senaste_ar = max(str(p.get("datum", ""))[:4] for p in m_poster)
                urval_p = [p for p in m_poster if str(p.get("datum", ""))[:4] == senaste_ar]
            else:
                urval_p = []
        else:
            st.caption(f"Visar samtliga **{len(poster_lista)}** sparade omgångar.")

    per_m = {m: [] for m in range(1, 13)}
    tot_k = tot_v = 0.0


    for p in urval_p:
        v = float(p["vinster"].get(str(prov_budget), 0.0))
        net = v - prov_budget
        tot_k += prov_budget
        tot_v += v
        rent_datum = normalisera_historik_datum(p.get("datum"), p.get("omg"))
        per_m[int(p["manad"])].append({
            "omg": p["omg"],
            "datum": rent_datum,
            "netto": net,
            "vinst": v,
            "vinster_alla": p.get("vinster", {})
        })

    tot_net = tot_v - tot_k
    aterbet = (tot_v / tot_k * 100.0) if tot_k > 0 else 0.0
    sum_txt = (
        f"**Summering ({spel_namn} – {len(urval_p)} omg à {prov_budget:,} kr / {prov_budget/ant_andelar:,.0f} kr per andel):** "
        f"Spelat för **{tot_k:,.0f} kr** | Vinst: **{tot_v:,.0f} kr** | Netto: **{tot_net:+,.0f} kr** | "
        f"**Återbetalning: {aterbet:.1f}% ({aterbet:.0f} kr tillbaka per satsad 100-lapp)**"
    ).replace(",", " ")
    if tot_net > 0:
        st.success("🟢 " + sum_txt)
    else:
        st.error("🔴 " + sum_txt)

    antal_spelade = len(urval_p)
    antal_utdelning = sum(1 for p in urval_p if float(p["vinster"].get(str(prov_budget), 0.0)) > 0)
    antal_nettovinst = sum(1 for p in urval_p if float(p["vinster"].get(str(prov_budget), 0.0)) > prov_budget)
    max_vinst_kr = max((float(p["vinster"].get(str(prov_budget), 0.0)) for p in urval_p), default=0.0)
    traff_utd_pct = (antal_utdelning / antal_spelade * 100.0) if antal_spelade > 0 else 0.0
    traff_netto_pct = (antal_nettovinst / antal_spelade * 100.0) if antal_spelade > 0 else 0.0

    tc1, tc2, tc3 = st.columns(3)
    tc1.metric("Träff med utdelning (≥10 / 8 rätt)", f"{traff_utd_pct:.1f} %", delta=f"{antal_utdelning} av {antal_spelade} omgångar")
    tc2.metric("Omgångar med nettovinst (+ kr)", f"{traff_netto_pct:.1f} %", delta=f"{antal_nettovinst} av {antal_spelade} omgångar")
    tc3.metric("Högsta enskilda vinst i urvalet", f"{max_vinst_kr:,.0f} kr".replace(",", " "), delta=f"{max_vinst_kr / ant_andelar:,.0f} kr/andel".replace(",", " "))
    if len(urval_p) >= 2:
        kronologisk_p = sorted(
            urval_p,
            key=lambda x: normalisera_historik_datum(x.get("datum"), x.get("omg"))
        )
        ack_netto = 0.0
        kurva_rader = []
        for idx_k, p_k in enumerate(kronologisk_p, start=1):
            v_k = float(p_k["vinster"].get(str(prov_budget), 0.0))
            ack_netto += (v_k - prov_budget)
            d_k = normalisera_historik_datum(p_k.get("datum"), p_k.get("omg")) or f"Omg {idx_k}"
            kurva_rader.append({
                "Datum": f"{d_k} (#{p_k.get('omg')})",
                "Ackumulerat netto (kr)": round(ack_netto, 0)
            })
        df_kurva = pd.DataFrame(kurva_rader).set_index("Datum")
        st.markdown(f"#### 📈 Ackumulerad nettovinst över tid ({spel_namn} – {prov_budget:,} kr/omg)".replace(",", " "))
        st.line_chart(df_kurva, height=230)

    max_k = max((len(v) for v in per_m.values()), default=0)
    m_html = '<div style="overflow-x:auto;"><table style="width:100%; border-collapse:collapse; font-size:13px; text-align:center;">'
    m_html += '<thead><tr style="background-color:#262730; color:white;"><th style="padding:8px; text-align:left; border:1px solid #444;">Månad</th>'
    m_html += '<th style="padding:8px; border:1px solid #444;">Vald insats (' + f"{prov_budget:,} kr".replace(",", " ") + ')</th>'
    m_html += '<th style="padding:8px; border:1px solid #444;">Bästa insatsnivå i månaden (samma urval)</th>'
    for ci in range(max_k):
        m_html += f'<th style="padding:8px; border:1px solid #444;">Omg {ci+1}</th>'
    m_html += '</tr></thead><tbody>'

    for m in range(1, 13):
        plist = per_m[m]
        if urval_typ in ("Samma månad flera år", "Specifik månad (senaste året)") and not plist:
            continue
        mk = len(plist) * prov_budget
        mv = sum(x["vinst"] for x in plist)
        r_pct = (mv / mk * 100.0) if mk > 0 else 0.0
        r_st = "background-color:#d4edda; color:#155724; font-weight:bold;" if r_pct >= 100.0 else ("background-color:#f8d7da; color:#721c24;" if mk > 0 else "background-color:#f0f2f6; color:#333;")
        r_tx = f"{r_pct:.1f}% ({r_pct:.0f} kr)" if mk > 0 else "-"

        basta_niv = prov_budget
        basta_pct = r_pct
        basta_tot_k = mk
        basta_tot_net = mv - mk
        for niv in tillgangliga_nivaer:
            kn = len(plist) * niv
            vn = sum(float(x["vinster_alla"].get(str(niv), 0.0)) for x in plist)
            pn = (vn / kn * 100.0) if kn > 0 else 0.0
            if kn > 0 and (pn > basta_pct + 0.05 or (abs(pn - basta_pct) <= 0.05 and niv == prov_budget)):
                basta_pct = pn
                basta_niv = niv
                basta_tot_k = kn
                basta_tot_net = vn - kn

        opt_st = "background-color:#d4edda; color:#155724; font-weight:bold;" if basta_pct >= 100.0 else ("background-color:#f8d7da; color:#721c24;" if basta_tot_k > 0 else "background-color:#f0f2f6; color:#333;")
        if basta_tot_k > 0:
            samma_mark = " ✅ (Vald)" if basta_niv == prov_budget else ""
            opt_tx = (
                f"<b>{basta_niv:,} kr/omg</b>{samma_mark} → {basta_pct:.1f}% ({basta_pct:.0f} kr)<br>"
                f"<span style='font-size:11px;'>Netto: {basta_tot_net:+,.0f} kr (Insats: {basta_tot_k:,} kr)</span>"
            ).replace(",", " ")
        else:
            opt_tx = "-"

        m_html += f'<tr><td style="padding:7px; text-align:left; font-weight:bold; border:1px solid #ddd;">{manad_namn[m]}</td>'
        m_html += f'<td style="padding:7px; border:1px solid #ddd; {r_st}">{r_tx}</td>'
        m_html += f'<td style="padding:7px; border:1px solid #ddd; white-space:nowrap; {opt_st}">{opt_tx}</td>'
        for ci in range(max_k):
            if ci < len(plist):
                it = plist[ci]
                cst = "background-color:#d4edda; color:#155724; font-weight:bold;" if it["netto"] > 0 else "background-color:#f8d7da; color:#721c24;"
                d_label = f"<span style='font-size:10px; opacity:0.85;'>{it['datum']}</span><br>" if it["datum"] else ""
                m_html += (
                    f'<td style="padding:6px; border:1px solid #ddd; white-space:nowrap; {cst}" title="Klicka för att granska omgång #{it["omg"]} ({it["datum"]})">'
                    f'<span data-spel="{spel_namn}" data-omg="{it["omg"]}" '
                    f'style="color:inherit; text-decoration:underline; font-weight:bold; cursor:pointer;">'
                    f'#{it["omg"]} 🔗</span><br>{d_label}{it["netto"]:+,.0f} kr</td>'
                ).replace(",", " ")
            else:
                m_html += '<td style="padding:6px; border:1px solid #ddd;"></td>'
        m_html += '</tr>'
    m_html += '</tbody></table></div>'
    st.caption("💡 **Tips:** Klicka på valfritt omgångsnummer (`#3911 🔗`) i tabellen ovan så väljs den automatiskt i detaljgranskningen nedan!")
    st.markdown(m_html, unsafe_allow_html=True)

    st.divider()
    st.markdown(f"### 🔍 Detaljgranska omgång från tabellen ({spel_namn})")
    alla_omg_i_urval = [p for p in urval_p if str(p.get("omg")).isdigit()]
    if alla_omg_i_urval:
        omg_nummer_lista = [int(p["omg"]) for p in alla_omg_i_urval]
        vald_granska_omg = st.selectbox(
            f"Välj eller klicka på en omgång för {spel_namn}:",
            omg_nummer_lista,
            index=0,
            format_func=lambda nr: next(
                (f"Omgång #{p['omg']} ({normalisera_historik_datum(p.get('datum'), p.get('omg'))}) – Netto {float(p['vinster'].get(str(prov_budget), 0)) - prov_budget:+,.0f} kr".replace(",", " ")
                 for p in alla_omg_i_urval if int(p["omg"]) == nr),
                f"Omgång #{nr}"
            ),
            key=f"granska_tab_{spel_namn}"
        )

        vald_p_obj = next((p for p in alla_omg_i_urval if int(p["omg"]) == int(vald_granska_omg)), None)
        if vald_p_obj:
            v_kr = float(vald_p_obj["vinster"].get(str(prov_budget), 0.0))
            n_kr = v_kr - prov_budget
            d_txt = normalisera_historik_datum(vald_p_obj.get("datum"), vald_p_obj.get("omg"))
            msg_det = (
                f"**{spel_namn} Omgång #{vald_granska_omg} ({d_txt})** | "
                f"Insats: **{prov_budget:,} kr** | Vinst: **{v_kr:,.0f} kr** | "
                f"Netto: **{n_kr:+,.0f} kr** (**{n_kr / ant_andelar:+,.0f} kr per andel**)"
            ).replace(",", " ")
            if n_kr > 0:
                st.success("🟢 " + msg_det)
            else:
                st.error("🔴 " + msg_det)

            with st.spinner(f"Hämtar matcher, facit & utdelning för {spel_namn} #{vald_granska_omg} ({d_txt})..."):
                riktigt_nr, m_inf_d, str_d, akt_d, utd_d = hamta_omg_fran_datum_eller_nr(spel_namn, vald_granska_omg, d_txt)
            if m_inf_d:
                if cfg_sp["matcher"] == 13:
                    st.info(
                        f"💵 **Utdelning #{riktigt_nr} ({d_txt}):** "
                        f"13 rätt: **{utd_d[13]:,.0f} kr** | 12 rätt: **{utd_d[12]:,.0f} kr** | "
                        f"11 rätt: **{utd_d[11]:,.0f} kr** | 10 rätt: **{utd_d[10]:,.0f} kr**".replace(",", " ")
                    )
                else:
                    st.info(f"💵 **Utdelning #{riktigt_nr} ({d_txt}):** 8 rätt: **{utd_d[8]:,.0f} kr**".replace(",", " "))

                valda_d, _ = kor_super_reducering_app(spel_namn, str_d, int(prov_budget))
                karta_d = {"1": 0, "X": 1, "2": 2}
                traff_d = np.zeros(len(valda_d), dtype=int)
                for i, tk in enumerate(akt_d):
                    if tk in karta_d:
                        traff_d += (valda_d[:, i] == karta_d[tk])
                basta_idx_d = int(np.argmax(traff_d)) if len(traff_d) > 0 else 0
                max_ratt_d = int(traff_d[basta_idx_d]) if len(traff_d) > 0 else 0
                tecken_map_d = ["1", "X", "2"]
                basta_rad_d = [tecken_map_d[x] for x in valda_d[basta_idx_d]] if len(valda_d) > 0 else ["-"] * len(m_inf_d)

                st.caption(f"🏆 **Vår bästa rad i systemet ({prov_budget:,} kr):** **{max_ratt_d} av {len(m_inf_d)} rätt**".replace(",", " "))
                st.table([
                    {
                        "Match": m["Match"],
                        "Lag": m["Lag"],
                        "1 (%)": f"{m['1 (%)']:.0f}%",
                        "X (%)": f"{m['X (%)']:.0f}%",
                        "2 (%)": f"{m['2 (%)']:.0f}%",
                        "Ställning": m["Ställning"],
                        "Facit": akt_d[i] or "-",
                        "Vår bästa rad": basta_rad_d[i],
                        "Träff": "✅" if akt_d[i] == basta_rad_d[i] else ("⏳" if akt_d[i] is None else "❌")
                    }
                    for i, m in enumerate(m_inf_d)
                ])
            else:
                st.warning(f"Svenska Spels API har inte matchdetaljer kvar för äldre arkivomgångar från {d_txt}, men vinst- och nettosiffrorna ovan kommer direkt från vår sparade historikdatabas.")

        components.html(
            f"""
            <script>
            const doc = window.parent.document;
            if (!doc._andelstravetClickBound_{spel_namn}) {{
                doc._andelstravetClickBound_{spel_namn} = true;
                doc.addEventListener('click', function(e) {{
                    const target = e.target.closest('span[data-omg][data-spel="{spel_namn}"]');
                    if (target) {{
                        const omgVal = target.getAttribute('data-omg');
                        const inp = doc.querySelector('input[aria-label="Välj eller klicka på en omgång för {spel_namn}:"]');
                        if (inp) {{
                            inp.scrollIntoView({{behavior: 'smooth', block: 'center'}});
                            inp.focus();
                            doc.execCommand('selectAll', false, null);
                            doc.execCommand('insertText', false, omgVal);
                            setTimeout(() => {{
                                const opt = doc.querySelector('li[role="option"]');
                                if (opt) opt.click();
                            }}, 180);
                        }}
                    }}
                }});
            }}
            </script>
            """,
            height=0,
        )



def visa_live_rattning_flik(spel_namn, ant_andelar):
    cfg_sp = SPEL_KONFIG[spel_namn]
    antal_m_sp = cfg_sp["matcher"]
    st.subheader(f"⚽ {spel_namn} – Live-rättning & Simulering")
    sparad_omgang, rader, sparad_mult = las_system_rader(spel_namn)
    har_inlamnat = len(rader) > 0

    if har_inlamnat:
        tot_insats_live = len(rader) * sparad_mult
        pris_per_andel = tot_insats_live / ant_andelar
        st.caption(
            f"Publicerat bolagsspel ({spel_namn}): **Omgång {sparad_omgang}** | "
            f"**{len(rader):,} unika rader × {sparad_mult} kopior = {tot_insats_live:,} kr** "
            f"(**{pris_per_andel:,.0f} kr per andel** vid {ant_andelar} andelar)".replace(",", " ")
        )
    else:
        st.info(
            f"ℹ️ Inget skarpt bolagsspel är inlämnat för **{spel_namn}** just nu – "
            f"men du kan ändå följa live-ställningen, rätta i efterhand eller simulera vad vår reducering hade gett för olika insatser!"
        )

    col_l1, col_l2 = st.columns([2.2, 1.0])
    with col_l1:
        rattningslage = st.selectbox(
            "Visningsläge:",
            [
                "📡 Live-rättning just nu (Realtid)",
                "📋 Rätta i efterhand – Hela resultatet på en gång",
                "🎯 Rätta / Simulera match för match (Steg-för-steg)"
            ],
            key=f"lage_{spel_namn}"
        )
    with col_l2:
        if rattningslage == "📡 Live-rättning just nu (Realtid)":
            st.write("")
            if st.button("🔄 Uppdatera nu", type="primary", key=f"upd_{spel_namn}"):
                st.rerun()

    if rattningslage == "📡 Live-rättning just nu (Realtid)":
        omgang_vis, matcher_info, streck_m_live, aktuella_tecken, utdelning = hamta_kupong_och_resultat(spel_namn, None, reserv_omgang=sparad_omgang)

    else:
        col_omg, col_btn = st.columns([2, 1])
        with col_omg:
            default_karta = {"Stryktipset": 2950, "Europatipset": 2720, "Topptipset": 4482}
            default_omg_live = int(sparad_omgang) if str(sparad_omgang).isdigit() else default_karta[spel_namn]
            vald_omgang = st.number_input("Omgångsnummer:", value=default_omg_live, step=1, key=f"omg_in_{spel_namn}")
        with col_btn:
            st.write("")
            st.write("")
            st.button("📥 Hämta facit", key=f"btn_fac_{spel_namn}")
        omgang_vis, matcher_info, streck_m_live, aktuella_tecken, utdelning = hamta_kupong_och_resultat(spel_namn, int(vald_omgang))

    if not matcher_info:
        st.warning(f"⚠️ Kunde inte hämta kupongdata för {spel_namn} omgång **{omgang_vis}** från Svenska Spel. Kontrollera att omgångsnumret stämmer!")
        return

    tecken_att_ratta = list(aktuella_tecken)
    sim_belopp = None
    if rattningslage == "🎯 Rätta / Simulera match för match (Steg-för-steg)":
        col_sl1, col_sl2 = st.columns([2, 1])
        with col_sl1:
            antal_avgjorda = st.slider(f"Antal spelade matcher (0 = före avspark, {antal_m_sp} = fulltid)", 0, antal_m_sp, antal_m_sp, key=f"sl_{spel_namn}")
        with col_sl2:
            sim_belopp = st.selectbox(
                "💰 Om vi skulle spelat för (kr):",
                list((100, 200, 250, 300, 500, 1000, 2200, 3000, 5000)),
                index=0 if antal_m_sp == 8 or spel_namn == "Europatipset" else 6,
                key=f"sim_bel_{spel_namn}"
            )

               
        with st.expander("🎛️ Välj tecken match för match (1 / X / 2 / Öppen)", expanded=True):
            manuella_tecken = []
            for idx in range(min(antal_m_sp, len(matcher_info))):
                lag_namn = matcher_info[idx]["Lag"]
                facit_t = aktuella_tecken[idx] if idx < antal_avgjorda else None
                alternativ = ["Öppen (Kvar)", "1", "X", "2"]
                default_idx = alternativ.index(facit_t) if facit_t in alternativ else 0
                val = st.selectbox(f"Match {idx+1}: {lag_namn}", alternativ, index=default_idx, key=f"m_sim_{spel_namn}_{idx}")
                manuella_tecken.append(None if val == "Öppen (Kvar)" else val)
            tecken_att_ratta = manuella_tecken
    def _formatera_utdelning(belopp_val):
        if belopp_val > 0:
            return f"{belopp_val:,.0f} kr".replace(",", " ")
        return "Ej fastställd"

    if antal_m_sp == 13:
        st.markdown(
            f"💵 **Utdelning per rad ({spel_namn} Omgång {omgang_vis}):** "
            f"**13 rätt:** {_formatera_utdelning(utdelning[13])} | "
            f"**12 rätt:** {_formatera_utdelning(utdelning[12])} | "
            f"**11 rätt:** {_formatera_utdelning(utdelning[11])} | "
            f"**10 rätt:** {_formatera_utdelning(utdelning[10])}"
        )
    else:
        st.markdown(
            f"💵 **Utdelning per rad ({spel_namn} Omgång {omgang_vis}):** "
            f"**8 rätt:** {_formatera_utdelning(utdelning[8])}"
        )

    if har_inlamnat:
        rader_arr = np.char.upper(np.char.strip(np.array(rader, dtype=str)))
        potentiella_ratt = np.zeros(len(rader_arr), dtype=int)
        antal_oppna = 0
        for i, tecken in enumerate(tecken_att_ratta):
            if tecken is None:
                potentiella_ratt += 1
                antal_oppna += 1
            else:
                potentiella_ratt += (rader_arr[:, i] == tecken)

        max_ratt = int(np.max(potentiella_ratt)) if len(potentiella_ratt) > 0 else 0
        antal_med_max = int(np.sum(potentiella_ratt == max_ratt)) * sparad_mult if len(potentiella_ratt) > 0 else 0

        if antal_m_sp == 13:
            k13 = int(np.sum(potentiella_ratt == 13)) * sparad_mult
            k12 = int(np.sum(potentiella_ratt == 12)) * sparad_mult
            k11 = int(np.sum(potentiella_ratt == 11)) * sparad_mult
            k10 = int(np.sum(potentiella_ratt == 10)) * sparad_mult
            c1, c2, c3, c4 = st.columns(4)
            c1.metric("13 rätt", f"{k13:,} st".replace(",", " "))
            c2.metric("12 rätt", f"{k12:,} st".replace(",", " "))
            c3.metric("11 rätt", f"{k11:,} st".replace(",", " "))
            c4.metric("10 rätt", f"{k10:,} st".replace(",", " "))

            if antal_oppna == 0:
                st.info(f"🏆 **Inlämnat spel – Som mest:** **{max_ratt} rätt** *(på {antal_med_max:,} rader)*".replace(",", " "))
            else:
                st.info(f"🎯 **Inlämnat spel – Just nu som mest möjligt:** **{max_ratt} rätt** *(på {antal_med_max:,} rader, {antal_oppna} matcher kvar)*".replace(",", " "))

            if antal_oppna == 0 and any(utdelning.values()):
                tot_v = (k13 * utdelning[13]) + (k12 * utdelning[12]) + (k11 * utdelning[11]) + (k10 * utdelning[10])
                st.success(f"💰 **Inlämnat spel – Total vinst:** {tot_v:,.0f} kr (**{tot_v / ant_andelar:,.0f} kr per andel**)".replace(",", " "))
        else:
            k8 = int(np.sum(potentiella_ratt == 8)) * sparad_mult
            st.metric("8 rätt", f"{k8:,} st".replace(",", " "))
            if antal_oppna == 0:
                st.info(f"🏆 **Inlämnat spel – Som mest:** **{max_ratt} rätt** *(på {antal_med_max:,} rader)*".replace(",", " "))
            else:
                st.info(f"🎯 **Inlämnat spel – Just nu som mest möjligt:** **{max_ratt} rätt** *(på {antal_med_max:,} rader, {antal_oppna} matcher kvar)*".replace(",", " "))
            if antal_oppna == 0 and utdelning[8] > 0:
                tot_v = k8 * utdelning[8]
                st.success(f"💰 **Inlämnat spel – Total vinst:** {tot_v:,.0f} kr (**{tot_v / ant_andelar:,.0f} kr per andel**)".replace(",", " "))

    if sim_belopp is not None:
        st.divider()
        st.markdown(f"### 🔮 Simulering: Vad hade hänt om vi spelat för **{sim_belopp:,} kr**?".replace(",", " "))
        valda_sim, ev_sim = kor_super_reducering_app(spel_namn, streck_m_live, int(sim_belopp))
        karta_s = {"1": 0, "X": 1, "2": 2}
        pot_sim = np.zeros(len(valda_sim), dtype=int)
        oppna_sim = 0
        for i, tecken in enumerate(tecken_att_ratta):
            if tecken is None:
                pot_sim += 1
                oppna_sim += 1
            else:
                pot_sim += (valda_sim[:, i] == karta_s[tecken])

        max_sim = int(np.max(pot_sim)) if len(pot_sim) > 0 else 0
        ant_max_sim = int(np.sum(pot_sim == max_sim)) if len(pot_sim) > 0 else 0
        st.caption(f"Modellens EV på denna kupong: **{ev_sim:.2f}x** | Som mest: **{max_sim} rätt** på {ant_max_sim:,} rader ({oppna_sim} matcher kvar).".replace(",", " "))

        if antal_m_sp == 13:
            s13, s12, s11, s10 = int(np.sum(pot_sim == 13)), int(np.sum(pot_sim == 12)), int(np.sum(pot_sim == 11)), int(np.sum(pot_sim == 10))
            sc1, sc2, sc3, sc4 = st.columns(4)
            sc1.metric("Sim 13 rätt", f"{s13} st")
            sc2.metric("Sim 12 rätt", f"{s12} st")
            sc3.metric("Sim 11 rätt", f"{s11} st")
            sc4.metric("Sim 10 rätt", f"{s10} st")
            if oppna_sim == 0 and any(utdelning.values()):
                v_sim = (s13 * utdelning[13]) + (s12 * utdelning[12]) + (s11 * utdelning[11]) + (s10 * utdelning[10])
                net_sim = v_sim - sim_belopp
                if net_sim > 0:
                    st.success(f"💰 **Simulerat utfall ({sim_belopp:,} kr):** Vinst **{v_sim:,.0f} kr** | Netto: **+{net_sim:,.0f} kr** (**{net_sim / ant_andelar:+,.0f} kr/andel**)".replace(",", " "))
                else:
                    st.warning(f"📉 **Simulerat utfall ({sim_belopp:,} kr):** Vinst **{v_sim:,.0f} kr** | Netto: **{net_sim:+,.0f} kr** (**{net_sim / ant_andelar:+,.0f} kr/andel**)".replace(",", " "))
        else:
            s8 = int(np.sum(pot_sim == 8))
            st.metric("Sim 8 rätt", f"{s8} st")
            if oppna_sim == 0 and utdelning[8] > 0:
                v_sim = s8 * utdelning[8]
                net_sim = v_sim - sim_belopp
                if net_sim > 0:
                    st.success(f"💰 **Simulerat utfall ({sim_belopp:,} kr):** Vinst **{v_sim:,.0f} kr** | Netto: **+{net_sim:,.0f} kr** (**{net_sim / ant_andelar:+,.0f} kr/andel**)".replace(",", " "))
                else:
                    st.warning(f"📉 **Simulerat utfall ({sim_belopp:,} kr):** Vinst **{v_sim:,.0f} kr** | Netto: **{net_sim:+,.0f} kr** (**{net_sim / ant_andelar:+,.0f} kr/andel**)".replace(",", " "))

    st.divider()
    if har_inlamnat and len(rader) > 0:
        rader_arr_vis = np.char.upper(np.char.strip(np.array(rader, dtype=str)))
        tot_unika_vis = len(rader_arr_vis)
        basta_rad_vis = list(rader_arr_vis[int(np.argmax(potentiella_ratt))])
        st.markdown(f"### 📋 Vårt spel & Matchöversikt ({spel_namn} Omgång {omgang_vis})")
        st.caption(f"Visar fördelningen på våra **{tot_unika_vis:,} unika rader** (× {sparad_mult} kopior) samt vår bästa rad just nu (**{max_ratt} rätt**).".replace(",", " "))

        tabell_rader_live = []
        for i, m in enumerate(matcher_info):
            p1_v = int(np.sum(rader_arr_vis[:, i] == "1") / tot_unika_vis * 100)
            px_v = int(np.sum(rader_arr_vis[:, i] == "X") / tot_unika_vis * 100)
            p2_v = int(np.sum(rader_arr_vis[:, i] == "2") / tot_unika_vis * 100)
            ford_txt = f"1: {p1_v}% | X: {px_v}% | 2: {p2_v}%"
            if p1_v == 100:
                ford_txt = "SPIK 1 (100%)"
            elif px_v == 100:
                ford_txt = "SPIK X (100%)"
            elif p2_v == 100:
                ford_txt = "SPIK 2 (100%)"

            facit_nu = tecken_att_ratta[i]
            basta_t = basta_rad_vis[i]
            traff_ikon = "⏳" if facit_nu is None else ("✅" if facit_nu == basta_t else "❌")

            tabell_rader_live.append({
                "Match": m["Match"],
                "Lag": m["Lag"],
                "Vårt spel (1 / X / 2)": ford_txt,
                "Vår bästa rad": basta_t,
                "Träff": traff_ikon,
                "Ställning": m["Ställning"],
                "Rättat tecken": facit_nu or "⏳ Kvar",
                "Status": m["Status"]
            })
        st.table(tabell_rader_live)

        antal_topp = min(5, tot_unika_vis)
        topp5_idx = np.argsort(-potentiella_ratt)[:antal_topp]
        with st.expander(f"🏆 Våra {antal_topp} bästa rader just nu (Uppdateras i realtid)", expanded=True):
            topp5_tabell = []
            for rank_nr, r_idx in enumerate(topp5_idx, start=1):
                rad_tecken = list(rader_arr_vis[r_idx])
                ratt_nu = int(potentiella_ratt[r_idx])
                rad_str_snygg = "  ".join(f"M{m_i + 1}:{tk}" for m_i, tk in enumerate(rad_tecken))
                topp5_tabell.append({
                    "Placering": f"#{rank_nr}",
                    "Max rätt nu": f"{ratt_nu} av {antal_m_sp} rätt",
                    "Kopior": f"{sparad_mult} st",
                    "Tecken per match": rad_str_snygg
                })
            st.table(topp5_tabell)
    else:
        st.table([{"Match": m["Match"], "Lag": m["Lag"], "Ställning": m["Ställning"], "Rättat tecken": tecken_att_ratta[i] or "⏳ Kvar", "Status": m["Status"]} for i, m in enumerate(matcher_info)])

def visa_analys_flik(ant_andelar):
    st.subheader("🔍 Analys & Lärdomar – Vad hände på kupongen?")
    st.caption("En enkel genomgång som alla kan läsa – oavsett om systemet satte full pott eller föll på mållinjen.")

    col_an1, col_an2 = st.columns([2, 1])
    with col_an1:
        analys_spel = st.selectbox("Välj spelform att analysera:", ["Stryktipset", "Europatipset", "Topptipset"], key="an_spel")
    cfg_an = SPEL_KONFIG[analys_spel]
    antal_m_an = cfg_an["matcher"]
    sp_omg, rader_sp, mult_sp = las_system_rader(analys_spel)

    with col_an2:
        default_karta_an = {"Stryktipset": 2950, "Europatipset": 2720, "Topptipset": 4482}
        default_omg = int(sp_omg) if str(sp_omg).isdigit() else default_karta_an[analys_spel]
        analys_omg = st.number_input("Omgångsnummer:", value=default_omg, step=1, key="an_omg")

    omgang_vis, matcher_info, streck_m, aktuella_tecken, utdelning = hamta_kupong_och_resultat(analys_spel, int(analys_omg))

    if not matcher_info:
        st.warning("Kunde inte hämta data för den valda omgången ännu.")
        return

    antal_klara = sum(1 for t in aktuella_tecken if t in ("1", "X", "2"))
    if antal_klara < antal_m_an:
        st.info(f"⏳ **Omgång {omgang_vis} pågår fortfarande ({antal_klara} av {antal_m_an} matcher klara).** Den fullständiga efteranalysen visas så fort alla matcher är färdigspelade!")
        return

    facit_rad = [t for t in aktuella_tecken]
    har_system = (str(sp_omg) == str(omgang_vis)) and len(rader_sp) > 0

    if har_system:
        rader_arr = np.char.upper(np.char.strip(np.array(rader_sp, dtype=str)))
        facit_arr = np.array(facit_rad, dtype=str)
        traffar = np.sum(rader_arr == facit_arr, axis=1)
        max_ratt = int(np.max(traffar))
        basta_idx = int(np.argmax(traffar))
        basta_rad = list(rader_arr[basta_idx])
    else:
        st.warning(f"Inget publicerat system hittades sparat för {analys_spel} omgång {omgang_vis}. Vi analyserar ändå själva kupongresultatet och varför omgången blev som den blev!")
        max_ratt = 0
        basta_rad = None

    st.divider()
    if har_system:
        min_vinst_grans = 10 if antal_m_an == 13 else 8
        tot_insats_an = len(rader_sp) * mult_sp

        if antal_m_an == 13:
            k13 = int(np.sum(traffar == 13)) * mult_sp
            k12 = int(np.sum(traffar == 12)) * mult_sp
            k11 = int(np.sum(traffar == 11)) * mult_sp
            k10 = int(np.sum(traffar == 10)) * mult_sp
            tot_vinst = (k13 * utdelning[13]) + (k12 * utdelning[12]) + (k11 * utdelning[11]) + (k10 * utdelning[10])
        else:
            k8 = int(np.sum(traffar == 8)) * mult_sp
            tot_vinst = k8 * utdelning[8]

        netto_an = tot_vinst - tot_insats_an

        if max_ratt == antal_m_an:
            st.success(
                f"🏆 **FULL POTT! Vi satte {max_ratt} av {antal_m_an} rätt!**\n\n"
                f"Vår matematiska modell prickade in både skrällarna och favoriterna precis som beräknat. "
                f"Total vinst blev **{tot_vinst:,.0f} kr** (**{tot_vinst / ant_andelar:,.0f} kr per andel**).".replace(",", " ")
            )
        elif max_ratt >= min_vinst_grans:
            if netto_an > 0:
                st.success(
                    f"🟢 **VINST! Som mest {max_ratt} rätt (Netto: +{netto_an:,.0f} kr)**\n\n"
                    f"Systemet nådde utdelning och gav **{tot_vinst:,.0f} kr** tillbaka på satsade **{tot_insats_an:,.0f} kr**. "
                    f"Det saknades bara **{antal_m_an - max_ratt} match(er)** för full pott!".replace(",", " ")
                )
            else:
                st.warning(
                    f"🟡 **NÄRA EN RIKTIG FULLTRÄFF – Som mest {max_ratt} rätt**\n\n"
                    f"Vi tog oss in på utdelning ({tot_vinst:,.0f} kr tillbaka), men det saknades **{antal_m_an - max_ratt} tecken** på vår bästa rad för de riktigt stora pengarna. "
                    f"Nedan ser du exakt vilka matcher som fällde oss.".replace(",", " ")
                )
        else:
            st.error(
                f"🔴 **DET SATT INTE DEN HÄR GÅNGEN – Som mest {max_ratt} av {antal_m_an} rätt**\n\n"
                f"Vår bästa rad hade **{max_ratt} rätt**, vilket betyder att vi var **{min_vinst_grans - max_ratt} rätt ifrån utdelning** (och {antal_m_an - max_ratt} rätt ifrån full pott). "
                f"Här nedanför förklarar vi på vanlig svenska vad som hände och varför!".replace(",", " ")
            )

    st.markdown("### 📖 Vad hände på kupongen? (Enkel förklaring)")

    skrallar = []
    favoriter = []
    missade_matcher = []

    for i, m in enumerate(matcher_info):
        f_t = facit_rad[i]
        p_map = {"1": m["1 (%)"], "X": m["X (%)"], "2": m["2 (%)"]}
        p_utfall = p_map[f_t]
        max_p = max(p_map.values())

        if p_utfall < 18.0:
            skrallar.append(f"**Match {m['Match']} ({m['Lag']})**: Tecken **{f_t}** var bara streckat till **{p_utfall:.0f}%** – en riktig kupongrensare!")
        elif p_utfall == max_p and p_utfall >= 55.0:
            favoriter.append(f"**Match {m['Match']} ({m['Lag']})**: Storfavoriten **{f_t}** ({p_utfall:.0f}%) höll.")

        if har_system and basta_rad is not None and basta_rad[i] != f_t:
            missade_matcher.append(
                f"**Match {m['Match']} – {m['Lag']} ({m['Ställning']})**: "
                f"Blev **{f_t}** (streckad till {p_utfall:.0f}%), men vår bästa rad hade **{basta_rad[i]}** (streckad till {p_map[basta_rad[i]]:.0f}%)."
            )

    if skrallar:
        st.markdown("**1. Oväntade skrällar som skakade kupongen:**")
        for s_txt in skrallar:
            st.markdown(f"- {s_txt}")
    else:
        st.markdown("**1. Inga jätteskrällar (<18 %):** Omgången avgjordes istället av jämna matcher och kryss snarare än en enskild superbomb.")

    if len(favoriter) >= (8 if antal_m_an == 13 else 5):
        st.markdown(f"**2. Favoritbetonad omgång:** Hela **{len(favoriter)} storfavoriter** vann, vilket gör att utdelningen pressas ner och att våra rader (som letar högre utdelning) hamnar lite snett.")
    elif len(favoriter) <= (3 if antal_m_an == 13 else 2):
        st.markdown(f"**2. Skrällomgång:** Bara **{len(favoriter)} storfavoriter** höll! När nästan alla favoriter faller samtidigt blir raden extremt svårfångad, även för matematiska modeller.")
    else:
        st.markdown(f"**2. Normal balans mellan favoriter och skrällar:** **{len(favoriter)} storfavoriter** vann, vilket i grunden är en bra profil för vårt system.")

    if har_system and missade_matcher:
        st.markdown("**3. De exakta matcherna som fällde vår bästa rad:**")
        for mm_txt in missade_matcher:
            st.markdown(f"- {mm_txt}")

    st.markdown("### 🧠 Varför valde modellen inte exakt den vinnande raden?")
    rader_bas, byten_bas, varde_kvot, lut_fms, lut_sb, s_low, s_high, lp_low, lp_high = ladda_modell_och_grundmatris(analys_spel)
    karta_t = {"1": 0, "X": 1, "2": 2}
    facit_num = [karta_t[t] for t in facit_rad]
    facit_streck = [streck_m[i, facit_num[i]] for i in range(antal_m_an)]
    ssum_facit = float(np.sum(facit_streck))
    min_streck_facit = float(np.min(facit_streck))
    byten_facit = sum(1 for i in range(antal_m_an - 1) if facit_num[i] != facit_num[i + 1])

    orsaker = []
    if min_streck_facit < 4.0:
        orsaker.append(f"En match vanns av ett lag under **4 %** ({min_streck_facit:.0f} %), vilket modellen normalt sållar bort eftersom det händer för sällan.")
    if ssum_facit < s_low:
        orsaker.append(f"Den totala strecksumman blev extremt låg (**{ssum_facit:.0f}**, normalt minst {s_low:.0f}) – det betyder att det skrällde i ovanligt många matcher samtidigt.")
    elif ssum_facit > s_high:
        orsaker.append(f"Den totala strecksumman blev väldigt hög (**{ssum_facit:.0f}**, normalt max {s_high:.0f}) – för många storfavoriter vann samtidigt.")
    if not lut_sb[min(44, max(0, int(ssum_facit // 25))), byten_facit]:
        orsaker.append(f"Kombinationen av **strecksumma ({ssum_facit:.0f})** och **{byten_facit} teckenbyten** på kupongen var historiskt sett mycket ovanlig.")

    if orsaker:
        for o_txt in orsaker:
            st.markdown(f"- {o_txt}")
    else:
        st.markdown(
            "- **Raden låg faktiskt inom våra godkända historiska ramar!** Anledningen till att den inte kom med bland våra valda rader är att "
            "vi bara spelar ett begränsat antal rader för att hålla nere insatsen per andel, och då hamnade några andra värderader precis före i kön."
        )

    st.info(
        "💡 **Slutsats & Lärdom inför nästa spel:**\n"
        "Ett reduceringssystem vinner inte varje vecka – poängen är att vi **inte spelar bort pengar på favoritomgångar med låg utdelning**, "
        "utan sparar krutet till omgångar med bra spelvärde där en enda fullträff betalar tillbaka många gånger om."
    )

def hamta_senaste_avslutade_omgangar(spel_namn, antal=15):
    cfg = SPEL_KONFIG[spel_namn]
    detalj_bas = ("https://api.spela." + "svenskaspel.se/draw/1/topptipset/draws") if spel_namn == "Topptipset" else cfg["api"]
    sedda_nr = set()
    idag_str = date.today().isoformat()
    alla_med_datum = []

    # 1. Hämta alltid de allra nyaste omgångarna från er egen lokala logg och torrspelsfil först
    for b in las_bevakningshistorik():
        if b.get("spel") == spel_namn and str(b.get("omgang", "")).isdigit():
            nr_b = int(b["omgang"])
            d_b = str(b.get("spelstopp", ""))[:10]
            if nr_b not in sedda_nr and "2020-01-01" <= d_b <= idag_str:
                sedda_nr.add(nr_b)
                alla_med_datum.append((d_b, nr_b, f"Omgång #{nr_b} ({d_b})"))

    for t_post in las_torrspel_historik().values():
        if t_post.get("spel") == spel_namn and str(t_post.get("omgang", "")).isdigit():
            nr_t = int(t_post["omgang"])
            d_t = str(t_post.get("spelstopp", ""))[:10]
            if nr_t not in sedda_nr and "2020-01-01" <= d_t <= idag_str:
                sedda_nr.add(nr_t)
                alla_med_datum.append((d_t, nr_t, f"Omgång #{nr_t} ({d_t})"))
    # 2. Läs direkt från app_historik_cache.json (0 nätanrop!)
    cache_obj = ladda_cache()
    for post in cache_obj.get(spel_namn, {}).get("poster", []):
        nr = post.get("omg")
        d_str = normalisera_historik_datum(post.get("datum"), nr)
        if str(nr).isdigit() and int(nr) < 50000 and "2020-01-01" <= d_str <= idag_str and int(nr) not in sedda_nr:
            sedda_nr.add(int(nr))
            alla_med_datum.append((d_str, int(nr), f"Omgång #{nr} ({d_str})"))
            if len(alla_med_datum) >= antal * 2:
                break

    # 3. Gör bara API-anrop om lokala filer saknar senaste veckans omgångar
    if len(alla_med_datum) < 5:
        try:
            r_nu = requests.get(cfg["api"], headers=HEADERS, timeout=6)
            if r_nu.status_code == 200:
                for d_obj in r_nu.json().get("draws", []):
                    nr = d_obj.get("drawNumber")
                    st_dt = tolka_spelstopp(d_obj.get("closeTime") or d_obj.get("regCloseTime"))
                    d_txt = st_dt.strftime("%Y-%m-%d") if st_dt else ""
                    if str(nr).isdigit() and d_txt >= "2025-01-01" and int(nr) not in sedda_nr:
                        if spel_namn == "Topptipset" and int(nr) < 3000:
                            continue
                        sedda_nr.add(int(nr))
                        alla_med_datum.append((d_txt, int(nr), f"Omgång #{nr} ({d_txt})"))
        except Exception:
            pass

    alla_med_datum.sort(key=lambda x: (x[0], x[1]), reverse=True)
    return [(nr_i, lbl_i) for _, nr_i, lbl_i in alla_med_datum[:antal]]

def visa_provspela_senaste_flik(ant_andelar):
    st.subheader("🔮 Provspela senaste kupongen – Facit & Resultat med vår reducering")
    st.caption(
        "Välj spelform, senaste omgång och valfritt spelbelopp så körs vår matematiska modell på den kupongen "
        "och visar exakt datum, utdelning, antal rätt och hur stor vinsten hade blivit!"
    )

    c_p1, c_p2, c_p3, c_p4 = st.columns([1.3, 1.7, 1.2, 1.0])
    with c_p1:
        valt_spel_p = st.selectbox("1. Välj spelform:", ["Stryktipset", "Europatipset", "Topptipset"], key="prov_spel")
    cfg_p = SPEL_KONFIG[valt_spel_p]
    antal_m_p = cfg_p["matcher"]
    max_r_p = 20000 if antal_m_p == 13 else 5000

    senaste_lista = hamta_senaste_avslutade_omgangar(valt_spel_p, antal=25)
    with c_p2:
        if senaste_lista:
            vald_omg_p = st.selectbox(
                "2. Välj omgång & datum (senaste överst):",
                [x[0] for x in senaste_lista],
                format_func=lambda nr: next((lbl for n, lbl in senaste_lista if n == nr), f"Omgång #{nr}"),
                key="prov_omg_sel"
            )
        else:
            default_karta_p = {"Stryktipset": 2950, "Europatipset": 2630, "Topptipset": 4482}
            vald_omg_p = st.number_input("2. Ange omgångsnummer:", value=default_karta_p[valt_spel_p], step=1, key="prov_omg_num")

    with c_p3:
        prov_unika_kr = st.number_input(
            "3. Unika rader (kr):",
            min_value=50,
            max_value=max_r_p,
            value=cfg_p["default_budget"],
            step=50,
            key="prov_unika"
        )
    with c_p4:
        prov_mult = st.number_input("4. Multiplikator:", min_value=1, max_value=100, value=1, step=1, key="prov_mult")

    tot_insats_p = int(prov_unika_kr) * int(prov_mult)
    with st.spinner(f"Hämtar {valt_spel_p} Omgång #{vald_omg_p} och kör reduceringen..."):
        omg_vis, matcher_info, streck_m, aktuella_tecken, utdelning, stopp_dt = hamta_kupong_och_resultat(
            valt_spel_p, int(vald_omg_p), returnera_spelstopp=True
        )
        if not matcher_info:
            st.warning("Kunde inte hämta kupongdata för vald omgång.")
            return

        valda_unika, snitt_ev_p = kor_super_reducering_app(valt_spel_p, streck_m, int(prov_unika_kr))
        manad_p = stopp_dt.month if stopp_dt else date.today().month
        datum_vis_p = stopp_dt.strftime("%Y-%m-%d %H:%M") if stopp_dt else "Okänt datum"
        ar_guld_p = manad_p in cfg_p["guld_manader"]
        ska_spelas_p = (snitt_ev_p >= cfg_p["ev_grans"]) or (ar_guld_p and snitt_ev_p >= (cfg_p["ev_grans"] - 0.08))
        signal_txt = "🟢 GRÖNT LJUS (Modellen rekommenderade spel)" if ska_spelas_p else "🔴 VILA (Modellen rekommenderade att stå över)"

    st.info(
        f"**{valt_spel_p} Omgång #{omg_vis}** | Spelstopp: **{datum_vis_p}** | "
        f"Insats: **{prov_unika_kr:,} rader × {prov_mult} = {tot_insats_p:,} kr** "
        f"(**{tot_insats_p / ant_andelar:,.0f} kr/andel**) | EV: **{snitt_ev_p:.2f}x** | Signal: **{signal_txt}**".replace(",", " ")
    )

    def _fmt_utd_p(belopp_val):
        return f"{belopp_val:,.0f} kr".replace(",", " ") if belopp_val > 0 else "Ej fastställd / Jackpot"

    potentiella_ratt = np.zeros(len(valda_unika), dtype=int)
    antal_oppna = 0
    karta_t = {"1": 0, "X": 1, "2": 2}
    for i, tecken in enumerate(aktuella_tecken):
        if tecken is None:
            potentiella_ratt += 1
            antal_oppna += 1
        else:
            potentiella_ratt += (valda_unika[:, i] == karta_t[tecken])

    max_ratt = int(np.max(potentiella_ratt)) if len(potentiella_ratt) > 0 else 0
    antal_med_max = int(np.sum(potentiella_ratt == max_ratt)) * int(prov_mult) if len(potentiella_ratt) > 0 else 0

    if antal_m_p == 13:
        k13 = int(np.sum(potentiella_ratt == 13)) * int(prov_mult)
        k12 = int(np.sum(potentiella_ratt == 12)) * int(prov_mult)
        k11 = int(np.sum(potentiella_ratt == 11)) * int(prov_mult)
        k10 = int(np.sum(potentiella_ratt == 10)) * int(prov_mult)
        c1, c2, c3, c4 = st.columns(4)
        c1.metric("13 rätt", f"{k13:,} st".replace(",", " "), delta=f"Utd: {_fmt_utd_p(utdelning[13])}")
        c2.metric("12 rätt", f"{k12:,} st".replace(",", " "), delta=f"Utd: {_fmt_utd_p(utdelning[12])}")
        c3.metric("11 rätt", f"{k11:,} st".replace(",", " "), delta=f"Utd: {_fmt_utd_p(utdelning[11])}")
        c4.metric("10 rätt", f"{k10:,} st".replace(",", " "), delta=f"Utd: {_fmt_utd_p(utdelning[10])}")

        st.markdown(
            f"💵 **Fastställd utdelning per rad ({valt_spel_p} #{omg_vis} – {datum_vis_p[:10]}):** "
            f"**13 rätt:** {_fmt_utd_p(utdelning[13])} | "
            f"**12 rätt:** {_fmt_utd_p(utdelning[12])} | "
            f"**11 rätt:** {_fmt_utd_p(utdelning[11])} | "
            f"**10 rätt:** {_fmt_utd_p(utdelning[10])}"
        )

        if antal_oppna == 0 and any(utdelning.values()):
            tot_vinst = (k13 * utdelning[13]) + (k12 * utdelning[12]) + (k11 * utdelning[11]) + (k10 * utdelning[10])
            netto_p = tot_vinst - tot_insats_p
            if netto_p > 0:
                st.success(f"💰 **VINST! Total utdelning: {tot_vinst:,.0f} kr | Nettovinst: +{netto_p:,.0f} kr ({netto_p / ant_andelar:+,.0f} kr/andel)**".replace(",", " "))
            else:
                st.error(f"📉 **Resultat: Total utdelning {tot_vinst:,.0f} kr | Netto: {netto_p:+,.0f} kr ({netto_p / ant_andelar:+,.0f} kr/andel)**".replace(",", " "))
        else:
            st.info(f"🎯 **Som mest:** **{max_ratt} rätt** *(på {antal_med_max:,} rader, {antal_oppna} matcher kvar)*".replace(",", " "))
    else:
        k8 = int(np.sum(potentiella_ratt == 8)) * int(prov_mult)
        st.metric("8 rätt", f"{k8:,} st".replace(",", " "), delta=f"Utd: {_fmt_utd_p(utdelning[8])}")
        st.markdown(
            f"💵 **Fastställd utdelning per rad ({valt_spel_p} #{omg_vis} – {datum_vis_p[:10]}):** "
            f"**8 rätt:** {_fmt_utd_p(utdelning[8])}"
        )

        if antal_oppna == 0 and utdelning[8] > 0:
            tot_vinst = k8 * utdelning[8]
            netto_p = tot_vinst - tot_insats_p
            if netto_p > 0:
                st.success(f"💰 **VINST! Total utdelning: {tot_vinst:,.0f} kr | Nettovinst: +{netto_p:,.0f} kr ({netto_p / ant_andelar:+,.0f} kr/andel)**".replace(",", " "))
            else:
                st.error(f"📉 **Resultat: Total utdelning {tot_vinst:,.0f} kr | Netto: {netto_p:+,.0f} kr ({netto_p / ant_andelar:+,.0f} kr/andel)**".replace(",", " "))
        else:
            st.info(f"🎯 **Som mest:** **{max_ratt} rätt** *(på {antal_med_max:,} rader, {antal_oppna} matcher kvar)*".replace(",", " "))

    basta_idx = int(np.argmax(potentiella_ratt))
    tecken_map = ["1", "X", "2"]
    basta_rad_str = [tecken_map[x] for x in valda_unika[basta_idx]]

    st.markdown("### 📋 Matchgenomgång & Vår bästa rad")
    st.table([
        {
            "Match": m["Match"],
            "Lag": m["Lag"],
            "Streck (1/X/2)": f"{m['1 (%)']:.0f} / {m['X (%)']:.0f} / {m['2 (%)']:.0f}%",
            "Ställning": m["Ställning"],
            "Facit": aktuella_tecken[i] or "⏳ Kvar",
            "Vår bästa rad": basta_rad_str[i],
            "Träff": "✅" if aktuella_tecken[i] == basta_rad_str[i] else ("⏳" if aktuella_tecken[i] is None else "❌")
        }
        for i, m in enumerate(matcher_info)
    ])

def visa_torrspel_flik(ant_andelar):
    st.subheader("🧪 Torrspel & Tidsanalys (2 timmar före vs 5 min före spelstopp)")
    st.caption(
        "Här samlas alla automatiska torrspel över samtliga omgångar ihop automatiskt – så du ser både total avkastning över tid "
        "och om det lönar sig att vänta till 5 minuter före spelstopp jämfört med att lämna in 2 timmar före."
    )

    torr_data = las_torrspel_historik()
    if not torr_data:
        st.info("Inga torrspel är sparade ännu. De skapas automatiskt 2 timmar före och 5 minuter före nästa spelstopp (eller via knappen under Spelläggare).")
        return

    c_t1, c_t2 = st.columns(2)
    with c_t1:
        valt_spel_t = st.selectbox("1. Välj spelform:", ["Stryktipset", "Europatipset", "Topptipset"], key="torr_spel")
    poster_for_spel = sorted(
        [v for v in torr_data.values() if v.get("spel") == valt_spel_t],
        key=lambda x: int(x["omgang"]) if str(x["omgang"]).isdigit() else 0,
        reverse=True
    )
    if not poster_for_spel:
        st.info(f"Inga torrspel sparade för {valt_spel_t} ännu.")
        return

    with c_t2:
        tillg_belopp = sorted({int(k) for p in poster_for_spel for k in p.get("nivaer", {}).keys()} or set(TORRSPEL_NIVAER))
        def_b = SPEL_KONFIG[valt_spel_t]["default_budget"]
        def_i = tillg_belopp.index(def_b) if def_b in tillg_belopp else 0
        valt_belopp = st.selectbox("2. Välj spelbelopp (kr):", tillg_belopp, index=def_i, key="torr_belopp")

    st.markdown("### 📊 Samlad totalstatistik över alla sparade omgångar")
    cfg_t = SPEL_KONFIG[valt_spel_t]
    antal_m_t = cfg_t["matcher"]

    samlade_rader_tabell = []
    tot_ins_5m = tot_vinst_5m = 0.0
    tot_ins_2h = tot_vinst_2h = 0.0
    ev_diff_lista = []
    rad_likhet_lista = []
    antal_avgjorda_omg = 0

    for p in poster_for_spel:
        omg_nr = int(p["omgang"])
        n5 = p.get("nivaer", {}).get(str(valt_belopp))
        n2 = p.get("nivaer_2h", {}).get(str(valt_belopp))
        if not n5:
            continue

        ev5 = float(n5["ev"])
        ev2 = float(n2["ev"]) if n2 else None
        if ev2 is not None:
            ev_diff_lista.append(ev5 - ev2)
            set5, set2 = set(n5["rader"]), set(n2["rader"])
            likhet_pct = (len(set5 & set2) / max(len(set5), 1)) * 100.0
            rad_likhet_lista.append(likhet_pct)
        else:
            likhet_pct = None

        _, _, _, akt_t, utd = hamta_kupong_och_resultat(valt_spel_t, omg_nr)
        klara = sum(1 for t in akt_t if t in ("1", "X", "2"))

        v5_str = v2_str = "⏳ Pågår"
        max5 = max2 = "-"
        if klara == antal_m_t:
            antal_avgjorda_omg += 1
            facit_a = np.array(akt_t, dtype=str)

            arr5 = np.array([list(r) for r in n5["rader"]], dtype=str)
            tr5 = np.sum(arr5 == facit_a, axis=1)
            max5 = f"{int(np.max(tr5))} rätt"
            if antal_m_t == 13:
                v5 = sum(int(np.sum(tr5 == k)) * utd[k] for k in (13, 12, 11, 10))
            else:
                v5 = int(np.sum(tr5 == 8)) * utd[8]
            tot_ins_5m += valt_belopp
            tot_vinst_5m += v5
            v5_str = f"{v5:,.0f} kr ({v5 - valt_belopp:+,.0f} kr)".replace(",", " ")

            if n2:
                arr2 = np.array([list(r) for r in n2["rader"]], dtype=str)
                tr2 = np.sum(arr2 == facit_a, axis=1)
                max2 = f"{int(np.max(tr2))} rätt"
                if antal_m_t == 13:
                    v2 = sum(int(np.sum(tr2 == k)) * utd[k] for k in (13, 12, 11, 10))
                else:
                    v2 = int(np.sum(tr2 == 8)) * utd[8]
                tot_ins_2h += valt_belopp
                tot_vinst_2h += v2
                v2_str = f"{v2:,.0f} kr ({v2 - valt_belopp:+,.0f} kr)".replace(",", " ")
            else:
                v2_str = "Ej mätt 2h före"

        samlade_rader_tabell.append({
            "Omgång": f"#{omg_nr}",
            "Signal": p.get("rekommendation", "VILA"),
            "EV (2h före)": f"{ev2:.2f}x" if ev2 is not None else "-",
            "EV (5m före)": f"{ev5:.2f}x",
            "EV-skillnad": f"{(ev5 - ev2):+.3f}x" if ev2 is not None else "-",
            "Radlikhet": f"{likhet_pct:.0f}%" if likhet_pct is not None else "-",
            "Bäst (2h)": max2,
            "Bäst (5m)": max5,
            "Resultat (2h före)": v2_str,
            "Resultat (5m före)": v5_str,
        })

    m_c1, m_c2, m_c3, m_c4 = st.columns(4)
    m_c1.metric("Sparade omgångar", f"{len(samlade_rader_tabell)} st ({antal_avgjorda_omg} klara)")
    m_c2.metric(
        "Netto 5 min före",
        f"{(tot_vinst_5m - tot_ins_5m):+,.0f} kr".replace(",", " "),
        delta=f"Återbet: {(tot_vinst_5m / tot_ins_5m * 100):.0f}%" if tot_ins_5m > 0 else "Väntar på resultat"
    )
    m_c3.metric(
        "Netto 2 tim före",
        f"{(tot_vinst_2h - tot_ins_2h):+,.0f} kr".replace(",", " "),
        delta=f"Återbet: {(tot_vinst_2h / tot_ins_2h * 100):.0f}%" if tot_ins_2h > 0 else "Väntar på resultat"
    )
    snitt_ev_diff = float(np.mean(ev_diff_lista)) if ev_diff_lista else 0.0
    snitt_likhet = float(np.mean(rad_likhet_lista)) if rad_likhet_lista else 0.0
    m_c4.metric(
        "Snitt EV-ändring (2h → 5m)",
        f"{snitt_ev_diff:+.3f}x",
        delta=f"Snitt radlikhet: {snitt_likhet:.0f}%" if rad_likhet_lista else "Samlar data"
    )

    if len(ev_diff_lista) >= 3:
        if abs(snitt_ev_diff) < 0.03 and snitt_likhet >= 75.0:
            st.success(
                f"✅ **Slutsats från din mätdata:** Mellan 2 timmar före och 5 minuter före spelstopp ändras EV i snitt bara med **{snitt_ev_diff:+.3f}x** "
                f"och **{snitt_likhet:.0f}%** av raderna är identiska. **Du kan lugnt lämna in redan 2 timmar före spelstopp!**"
            )
        elif snitt_ev_diff >= 0.03:
            st.warning(
                f"⏰ **Slutsats från din mätdata:** Spelvärdet (EV) stiger i snitt med **{snitt_ev_diff:+.3f}x** under de sista två timmarna "
                f"när folkets favoritstreck strömmar in. **Det lönar sig att vänta till ca 15–45 minuter före spelstopp när du kan!**"
            )
        else:
            st.info(
                f"ℹ️ **Slutsats från din mätdata:** Spelvärdet sjunker något (**{snitt_ev_diff:+.3f}x**) nära spelstopp när skarpa spelare trycker ner skrällarna. "
                f"**Att lämna in 1–2 timmar före spelstopp ger faktiskt bättre spelvärde!**"
            )
    else:
        st.info("ℹ️ Bakgrundsmotorn samlar nu automatiskt ihop både **2h före** och **5 min före** för varje omgång. Så fort minst 3 omgångar har båda mätpunkterna visas automatisk rekommendation här!")

    st.table(samlade_rader_tabell)

    st.divider()
    st.markdown("### 🔍 Detaljgranska en enskild omgång & ladda ner rader")
    omg_alternativ = [f"Omgång #{p['omgang']} ({p['spelstopp']})" for p in poster_for_spel]
    vald_omg_idx = st.selectbox("Välj omgång att granska i detalj:", range(len(omg_alternativ)), format_func=lambda i: omg_alternativ[i], key="torr_omg")
    vald_post = poster_for_spel[vald_omg_idx]

    niva_info = vald_post["nivaer"][str(valt_belopp)]
    rader_str_lista = niva_info["rader"]
    rek_txt = vald_post.get("rekommendation", "VILA")
    badge = "🟢 GRÖNT LJUS" if rek_txt == "GRÖNT LJUS" else "🔴 VILA (Ej skarpt spel)"

    st.info(
        f"**{valt_spel_t} Omgång #{vald_post['omgang']}** | Genererat: **{vald_post['skapad']}** (Spelstopp: {vald_post['spelstopp']}) | "
        f"Modellens signal: **{badge}** | Belopp: **{valt_belopp:,} kr** (**{valt_belopp / ant_andelar:,.0f} kr/andel**) | EV: **{niva_info['ev']:.2f}x**".replace(",", " ")
    )

    _, matcher_info, _, aktuella_tecken, utdelning = hamta_kupong_och_resultat(valt_spel_t, int(vald_post["omgang"]))
    rader_arr = np.array([list(r) for r in rader_str_lista], dtype=str)
    potentiella_ratt = np.zeros(len(rader_arr), dtype=int)
    antal_oppna = 0
    for i, tecken in enumerate(aktuella_tecken):
        if tecken is None:
            potentiella_ratt += 1
            antal_oppna += 1
        else:
            potentiella_ratt += (rader_arr[:, i] == tecken)

    max_ratt = int(np.max(potentiella_ratt)) if len(potentiella_ratt) > 0 else 0
    antal_med_max = int(np.sum(potentiella_ratt == max_ratt)) if len(potentiella_ratt) > 0 else 0

    if antal_m_t == 13:
        k13 = int(np.sum(potentiella_ratt == 13))
        k12 = int(np.sum(potentiella_ratt == 12))
        k11 = int(np.sum(potentiella_ratt == 11))
        k10 = int(np.sum(potentiella_ratt == 10))
        c1, c2, c3, c4 = st.columns(4)
        c1.metric("13 rätt", f"{k13:,} st".replace(",", " "))
        c2.metric("12 rätt", f"{k12:,} st".replace(",", " "))
        c3.metric("11 rätt", f"{k11:,} st".replace(",", " "))
        c4.metric("10 rätt", f"{k10:,} st".replace(",", " "))
        if antal_oppna == 0 and any(utdelning.values()):
            tot_v = (k13 * utdelning[13]) + (k12 * utdelning[12]) + (k11 * utdelning[11]) + (k10 * utdelning[10])
            netto_t = tot_v - valt_belopp
            st.success(f"💰 **Torrspelsresultat:** Vinst **{tot_v:,.0f} kr** | Netto: **{netto_t:+,.0f} kr** (**{netto_t / ant_andelar:+,.0f} kr/andel**)".replace(",", " "))
    else:
        k8 = int(np.sum(potentiella_ratt == 8))
        st.metric("8 rätt", f"{k8:,} st".replace(",", " "))
        if antal_oppna == 0 and utdelning[8] > 0:
            tot_v = k8 * utdelning[8]
            netto_t = tot_v - valt_belopp
            st.success(f"💰 **Torrspelsresultat:** Vinst **{tot_v:,.0f} kr** | Netto: **{netto_t:+,.0f} kr** (**{netto_t / ant_andelar:+,.0f} kr/andel**)".replace(",", " "))

        st.caption(f"Som mest just nu: **{max_ratt} rätt** på {antal_med_max:,} rader ({antal_oppna} matcher kvar).".replace(",", " "))
    datum_t_ren = str(vald_post.get("spelstopp", ""))[:10] or date.today().isoformat()
    tid_alternativ_t = []
    for t_kod, t_lbl in [("15min_fore", "15 min före"), ("30min_fore", "30 min före"), ("1h_fore", "1 tim före"), ("2h_fore", "2 tim före")]:
        nyck_t = f"nivaer_{t_kod.replace('_fore', '')}"
        if nyck_t in vald_post and str(valt_belopp) in vald_post[nyck_t]:
            tid_alternativ_t.append((t_kod, f"{t_lbl} ({vald_post.get('skapad_' + t_kod.replace('_fore', ''), '')})", vald_post[nyck_t][str(valt_belopp)]["rader"]))
    if not tid_alternativ_t:
        tid_alternativ_t.append(("senaste", f"Senaste ({vald_post.get('skapad', '')})", rader_str_lista))

    valt_tid_idx = st.selectbox(
        "Välj sparad tidpunkt att ladda ner som färdig .txt-fil för Svenska Spel:",
        range(len(tid_alternativ_t)),
        format_func=lambda idx: tid_alternativ_t[idx][1],
        key=f"sel_tid_dl_{valt_spel_t}_{vald_post['omgang']}_{valt_belopp}"
    )
    vald_tid_kod, _, valda_rader_dl = tid_alternativ_t[valt_tid_idx]
    t_filer = bygg_svenska_spel_txt_filer(valt_spel_t, vald_post["omgang"], datum_t_ren, valda_rader_dl, mult=1, tid_tagg=vald_tid_kod)
    tot_delar_t = len(t_filer)
    for del_ti, (f_namn_t, f_data_t, f_ant_t) in enumerate(t_filer, start=1):
        del_t_etikett = f" [Del {del_ti} av {tot_delar_t}]" if tot_delar_t > 1 else ""
        st.download_button(
            f"📥 Ladda ner {f_namn_t}{del_t_etikett} ({f_ant_t:,} rader – redo att lämna in)".replace(",", " "),
            data=f_data_t,
            file_name=f_namn_t,
            mime="text/plain",
            key=f"dl_torr_{f_namn_t}"
        )
    st.table([{"Match": m["Match"], "Lag": m["Lag"], "Ställning": m["Ställning"], "Tecken": aktuella_tecken[i] or "⏳ Kvar", "Status": m["Status"]} for i, m in enumerate(matcher_info)])
@st.cache_data(ttl=300, show_spinner=False)
def _hamta_optimal_insats_panel_cache():
    svar = []
    nu_sv = datetime.now(SV_TZ)
    for sp_opt in ("Stryktipset", "Europatipset", "Topptipset"):
        vald_omg_nr = None
        if sp_opt == "Topptipset":
            try:
                r_fam = requests.get(SPEL_KONFIG["Topptipset"]["api"], headers=HEADERS, timeout=6)
                if r_fam.status_code == 200:
                    kand_topp = []
                    for d_item in r_fam.json().get("draws", []):
                        nr_i = d_item.get("drawNumber")
                        st_i = tolka_spelstopp(d_item.get("closeTime") or d_item.get("regCloseTime"))
                        if str(nr_i).isdigit() and int(nr_i) >= 3000 and st_i is not None and st_i > nu_sv:
                            kand_topp.append((st_i, int(nr_i)))
                    if kand_topp:
                        kand_topp.sort(key=lambda x: x[0])
                        vald_omg_nr = kand_topp[0][1]
            except Exception:
                pass

        omg_o, m_o, str_o, _, _, stopp_o = hamta_kupong_och_resultat(sp_opt, vald_omg_nr, returnera_spelstopp=True)
        ar_farsk = (stopp_o is not None) and (stopp_o > nu_sv)
        if sp_opt == "Topptipset" and str(omg_o).isdigit() and int(omg_o) < 3000:
            ar_farsk = False
        if m_o and str(omg_o).isdigit() and ar_farsk:
            m_nr_o = stopp_o.month
            opt_u, opt_m, opt_ev, opt_roi, opt_badge, opt_mot = berakna_optimal_insats_live(sp_opt, str_o, m_nr_o)
            svar.append((sp_opt, omg_o, True, opt_u, opt_m, opt_ev, opt_roi, opt_badge, opt_mot))
        else:
            svar.append((sp_opt, None, False, 0, 1, 0.0, 0.0, "", ""))
    return svar
st.title(f"⚽ {LAG_NAMN} – Bolagsspel (Stryktipset, Europatipset & Topptipset)")
_aktiva_bolagsspel = []
for _sp_pub in ("Stryktipset", "Europatipset", "Topptipset"):
    _omg_pub, _rad_pub, _mult_pub = las_system_rader(_sp_pub)
    if _rad_pub and len(_rad_pub) > 0:
        _tot_pub = len(_rad_pub) * int(_mult_pub)
        _aktiva_bolagsspel.append(
            f"**{_sp_pub} #{_omg_pub}** ({len(_rad_pub):,} rader × {_mult_pub} = **{_tot_pub:,} kr**)".replace(",", " ")
        )

if _aktiva_bolagsspel:
    st.success(
        "🟢 **VECKANS SKARPA BOLAGSSPEL ÄR INLÄMNAT:** "
        + "  |  ".join(_aktiva_bolagsspel)
        + "  —  *Öppna motsvarande Live-flik nedan för att följa rättningen i realtid!*"
    )
col_top1, col_top_swish, col_top2 = st.columns([1.8, 1.1, 1.1])
with col_top1:
    st.link_button(
        f"🔗 Öppna vårt lag {LAG_NAMN} på Svenska Spel Tillsammans (Köp andel / Stående andel)",
        LAG_LANK,
        type="primary"
    )
with col_top_swish:
    qr_fil = next(
        (
            fn for fn in os.listdir(".")
            if fn.lower().endswith((".png", ".jpg", ".jpeg", ".webp"))
            and ("swish" in fn.lower() or "qr" in fn.lower())
        ),
        None
    )
    sw_c1, sw_c2 = st.columns([1, 1.5])
    with sw_c1:
        if qr_fil:
            st.image(qr_fil, width=95)
            with open(qr_fil, "rb") as f_qr:
                st.download_button(
                    "📥 Spara QR",
                    data=f_qr.read(),
                    file_name=qr_fil,
                    mime="image/png",
                    key="dl_swish_qr_btn"
                )
        else:
            st.image("https://qrserver.com", width=95)
    with sw_c2:
        st.markdown(
            '<div style="background:linear-gradient(135deg,#2bb673,#6cc24a); padding:8px 10px; border-radius:10px; color:white; line-height:1.3; margin-bottom:4px;">'
            '<div style="font-weight:700; font-size:13px;">💚 Swisha andel (10%)</div>'
            '<div style="font-size:11px; opacity:0.95;">Skanna QR, spara bild eller kopiera nr:</div>'
            '</div>',
            unsafe_allow_html=True
        )
        st.code("0704462437", language=None)

    with st.expander("💡 Optimal insats just nu utifrån aktuell spelfördelning (Alla 3 spel)", expanded=True):
        manad_namn_kort = {
            1: "Januari", 2: "Februari", 3: "Mars", 4: "April", 5: "Maj", 6: "Juni",
            7: "Juli", 8: "Augusti", 9: "September", 10: "Oktober", 11: "November", 12: "December"
        }
        akt_manad_nr = datetime.now(SV_TZ).month
        akt_manad_txt = manad_namn_kort[akt_manad_nr]

        opt_cols = st.columns(3)
        for idx_opt, rad_opt in enumerate(_hamta_optimal_insats_panel_cache()):
            sp_opt, omg_o, ar_oppen, opt_u, opt_m, opt_ev, opt_roi, opt_badge, opt_mot = rad_opt
            with opt_cols[idx_opt]:
                if ar_oppen:
                    tot_opt_kr = opt_u * opt_m
                    if opt_u == 0:
                        st.error(f"**{sp_opt} (#{omg_o}) – {opt_badge}**\n\nEV: **{opt_ev:.2f}x** (För hårt favoritstreckad)")
                    else:
                        st.success(
                            f"**{sp_opt} (#{omg_o}) – {opt_u:,} kr (×{opt_m} = {tot_opt_kr:,} kr)**\n\n"
                            f"EV: **{opt_ev:.2f}x** | Est. ROI: **{opt_roi:.0f} %**".replace(",", " ")
                        )
                    st.caption(opt_mot)
                    ref_bel = opt_u if opt_u > 0 else SPEL_KONFIG[sp_opt]["default_budget"]
                    h_stat = hamta_historisk_roi_och_traff(sp_opt, ref_bel, manad_nr=akt_manad_nr)
                    if h_stat:
                        m_st = h_stat.get("manad_stat")
                        m_del = (
                            f"\n\n🗓️ **{akt_manad_txt} ({m_st['omg']} omg):** "
                            f"Träff i **{m_st['utd_omg']} omg ({m_st['utd_pct']:.1f} %)** | "
                            f"ROI: **{m_st['roi']:.1f} %**"
                        ) if m_st else ""
                        st.caption(
                            f"📊 **Alla omgångar ({h_stat['omg']} omg vid {h_stat['niva_referens']:,} kr):** "
                            f"Träff i **{h_stat['utd_omg']} omg ({h_stat['utd_pct']:.1f} %)** | "
                            f"ROI: **{h_stat['roi']:.1f} %**{m_del}".replace(",", " ")
                        )
                else:
                    st.info(f"**{sp_opt} – Ingen öppen kupong**\n\nVäntar på nästa omgång.")
                    st.caption("Beräkningen tänds automatiskt så fort Svenska Spel släpper kupongen.")

        st.caption(
            f"ℹ️ **Så läser du siffrorna:** **EV** över `1.00x` betyder att våra valda rader har bättre spelvärde än vad Svenska Folket streckat. "
            f"**Est. ROI** är förväntad återbetalning på just den här kupongen. "
            f"**Alla omgångar** visar vad strategin gett historiskt när den haft **🟢 Grönt Ljus** på exakt samma insatsnivå, "
            f"medan **{akt_manad_txt}** visar hur just den här säsongsmånaden har gått historiskt."
        )


with col_top2:
    antal_andelar = st.number_input("Antal andelar i bolaget (Andelskalkylator):", min_value=1, max_value=100, value=10, step=1)
_meny_val = st.radio(
    "Välj vy:",
    [
        "⚽ Stryk Live",
        "⚽ Europa Live",
        "⚽ Topp Live",
        "🔮 Provspela",
        "🧪 Torrspel",
        "🔍 Analys",
        "📅 Kalender",
        "📊 Stryk Tabell",
        "📊 Europa Tabell",
        "📊 Topp Tabell",
        "❓ FAQ",
        "🔒 Spelläggare"
    ],
    horizontal=True,
    label_visibility="collapsed",
    key="huvudmeny_radio"
)
_cache_status = ladda_cache()
_status_delar = []
for _sp_s in ("Stryktipset", "Europatipset", "Topptipset"):
    _p_s = _cache_status.get(_sp_s, {}).get("poster", [])
    if _p_s:
        _sen_d = normalisera_historik_datum(_p_s[0].get("datum"), _p_s[0].get("omg")) or _p_s[0].get("datum", "-")
        _status_delar.append(f"**{_sp_s}:** #{_p_s[0].get('omg')} ({_sen_d}, {len(_p_s)} omg)")
    else:
        _status_delar.append(f"**{_sp_s}:** Saknar historik")
st.caption("📅 **Senast inlagd statistik i databasen:** " + "  |  ".join(_status_delar))
st.markdown(
    """
    <style>
    @media (max-width: 768px) {
        .stTabs [data-baseweb="tab-list"],
        div[data-baseweb="tab-list"] {
            display: grid !important;
            grid-template-columns: repeat(2, minmax(0, 1fr)) !important;
            gap: 4px !important;
            overflow: visible !important;
        }
        .stTabs [data-baseweb="tab-list"] button,
        div[data-baseweb="tab-list"] button {
            width: 100% !important;
            padding: 6px 4px !important;
            font-size: 12.5px !important;
            justify-content: center !important;
            border: 1px solid rgba(128, 128, 128, 0.25) !important;
            border-radius: 6px !important;
        }
        .stTabs [data-baseweb="tab-list"] button[aria-selected="true"] {
            border-color: #ff4b4b !important;
            background-color: rgba(255, 75, 75, 0.08) !important;
        }
        div[data-baseweb="tab-highlight"],
        div[data-baseweb="tab-border"] {
            display: none !important;
        }
    }
    </style>
    """,
    unsafe_allow_html=True
)

@st.cache_data(ttl=300, show_spinner=False)
def _spara_uppstarts_snapshot_alla_spel():
    nu_sv = datetime.now(SV_TZ)
    tid_str = nu_sv.strftime("%Y-%m-%d_%H-%M")
    tid_vis = nu_sv.strftime("%Y-%m-%d kl %H:%M")
    for sp_init in ("Stryktipset", "Europatipset", "Topptipset"):
        try:
            omg_i, m_i, str_i, _, _, stopp_i = hamta_kupong_och_resultat(sp_init, None, returnera_spelstopp=True)
            if m_i and str(omg_i).isdigit() and stopp_i is not None and stopp_i > nu_sv:
                nyckel = f"{sp_init}_{omg_i}"
                data = las_torrspel_historik()
                post = data.get(nyckel, {"spel": sp_init, "omgang": omg_i, "spelstopp": stopp_i.strftime("%Y-%m-%d %H:%M")})
                if "nivaer_oppning" not in post:
                    tecken_map = np.array(["1", "X", "2"])
                    niv_dict = {}
                    for bel in TORRSPEL_NIVAER:
                        v_u, s_ev = kor_super_reducering_app(sp_init, str_i, int(bel))
                        niv_dict[str(bel)] = {"ev": round(float(s_ev), 3), "rader": ["".join(r) for r in tecken_map[v_u]]}
                    post["skapad_oppning"] = tid_vis
                    post["tid_tagg_oppning"] = tid_str
                    post["nivaer_oppning"] = niv_dict
                    with BEVAKNING_LAS:
                        bef = las_torrspel_historik()
                        bef[nyckel] = post
                        with open(TORRSPEL_FIL, "w", encoding="utf-8") as f:
                            json.dump(bef, f, ensure_ascii=False)
        except Exception:
            continue
    return tid_vis

def _bygg_matchoversikt_for_rader(matcher_lista, rader_str_lista):
    r_arr = np.char.upper(np.char.strip(np.array(rader_str_lista, dtype=str)))
    tot_r = len(r_arr)
    tabell = []
    for i, m in enumerate(matcher_lista):
        p1_v = int(round(np.sum(r_arr[:, i] == "1") / tot_r * 100)) if tot_r > 0 else 0
        px_v = int(round(np.sum(r_arr[:, i] == "X") / tot_r * 100)) if tot_r > 0 else 0
        p2_v = int(round(np.sum(r_arr[:, i] == "2") / tot_r * 100)) if tot_r > 0 else 0
        if p1_v == 100:
            ford_txt = "SPIK 1 (100%)"
        elif px_v == 100:
            ford_txt = "SPIK X (100%)"
        elif p2_v == 100:
            ford_txt = "SPIK 2 (100%)"
        else:
            ford_txt = f"1:{p1_v}% | X:{px_v}% | 2:{p2_v}%"
        tabell.append({
            "#": m["Match"],
            "Lag": m["Lag"],
            "Vårt spel": ford_txt,
            "Spelfördelning nu": f"1:{m['1 (%)']:.0f}% | X:{m['X (%)']:.0f}% | 2:{m['2 (%)']:.0f}%"
        })
    return tabell

@st.cache_data(ttl=300, show_spinner=False)
def _hamta_dunder_och_test_cache():
    nu_sv = datetime.now(SV_TZ)
    dunder_svar = []
    for sp_dunder in ("Stryktipset", "Europatipset", "Topptipset"):
        omg_du, m_du, s_du, _, _, stopp_du = hamta_kupong_och_resultat(sp_dunder, None, returnera_spelstopp=True)
        if m_du and str(omg_du).isdigit():
            antal_m_du = SPEL_KONFIG[sp_dunder]["matcher"]
            utd_f_du = 0.65 if antal_m_du == 13 else 0.725
            kand_du, _ = kor_super_reducering_app(sp_dunder, s_du, 5000)
            _, _, varde_kvot_du, *_ = ladda_modell_och_grundmatris(sp_dunder)
            rad_str_du = s_du[np.arange(antal_m_du), kand_du]
            sann_du = np.prod(rad_str_du / 100.0, axis=1)
            est_utd_du = (1.0 / np.maximum(sann_du, 1e-9)) * utd_f_du
            p_int_du = np.clip(np.rint(rad_str_du).astype(int), 0, 100)
            ev_du = np.exp(np.sum(np.log(np.maximum(varde_kvot_du[kand_du, p_int_du], 0.2)), axis=1))

            topp_idx_du = np.arange(min(10, len(kand_du)))
            rader_10_str = [list(r) for r in np.array(["1", "X", "2"])[kand_du[topp_idx_du]]]
            d_du_ren = stopp_du.strftime("%Y-%m-%d") if stopp_du else date.today().isoformat()
            du_filer = bygg_svenska_spel_txt_filer(sp_dunder, omg_du, d_du_ren, rader_10_str, mult=1, tid_tagg="dunder_10kr")
            dunder_svar.append((sp_dunder, omg_du, True, float(np.mean(ev_du[topp_idx_du])), float(np.mean(est_utd_du[topp_idx_du])), du_filer, _bygg_matchoversikt_for_rader(m_du, rader_10_str)))
        else:
            dunder_svar.append((sp_dunder, None, False, 0.0, 0.0, [], []))

    test_svar = []
    for sp_test in ("Stryktipset", "Europatipset", "Topptipset"):
        omg_ts, m_ts, s_ts, _, _, stopp_ts = hamta_kupong_och_resultat(sp_test, None, returnera_spelstopp=True)
        if m_ts and str(omg_ts).isdigit() and stopp_ts is not None:
            kvar_tim_ts = (stopp_ts - nu_sv).total_seconds() / 3600.0
            if kvar_tim_ts <= 72.0:
                rad_1kr_str, sann_1kr_pct, est_utd_1kr = bygg_hogst_sannolikhet_1kr_rad(sp_test, s_ts)
                d_ts_ren = stopp_ts.strftime("%Y-%m-%d")
                ts_filer = bygg_svenska_spel_txt_filer(sp_test, omg_ts, d_ts_ren, [rad_1kr_str], mult=1, tid_tagg="test_1kr")
                test_svar.append((sp_test, omg_ts, "open", int(kvar_tim_ts), rad_1kr_str, sann_1kr_pct, est_utd_1kr, ts_filer, _bygg_matchoversikt_for_rader(m_ts, [rad_1kr_str])))
            else:
                test_svar.append((sp_test, omg_ts, "wait", int(kvar_tim_ts), [], 0.0, 0.0, [], []))
        else:
            test_svar.append((sp_test, None, "none", 0, [], 0.0, 0.0, [], []))
    return dunder_svar, test_svar

_dunder_cache_lista, _test_cache_lista = _hamta_dunder_och_test_cache()

with st.expander("💎 Dunderkupong 10 kr & 🧪 Testrad 1 kr (Öppet för alla – Alla 3 spel)", expanded=False):
    st.subheader("💎 Dunderkupong 10 kr – Högst utdelningspotential & EV (10 rader per spel)")
    st.caption(
        "Väljer ut de **10 rader** per spel som kombinerar **högst utdelningspotential och bäst spelvärde (EV)** på kupongen. "
        "Total insats: **10 kr per spel**."
    )
    dunder_cols_pub = st.columns(3)
    for d_idx, (sp_dunder, omg_du, har_du, snitt_ev_10, snitt_utd_10, du_filer, tab_du) in enumerate(_dunder_cache_lista):
        with dunder_cols_pub[d_idx]:
            if har_du:
                st.markdown(f"**{sp_dunder} #{omg_du}**")
                st.caption(f"Snitt-EV: **{snitt_ev_10:.2f}x** | Ber. snittutd.: **{snitt_utd_10:,.0f} kr**".replace(",", " "))
                hist_du = berakna_historik_for_dunder_och_test(sp_dunder)
                if hist_du:
                    st.caption(f"📊 Historik ({hist_du['omg']} omg): Full pott **{hist_du['dunder_full']} ggr** | Vinstträff **{hist_du['dunder_utd_ant']} omg** | ROI: **{hist_du['dunder_roi']:.0f} %**")
                for fn_du, fdata_du, ant_du in du_filer:
                    st.download_button(
                        f"📥 Ladda ner 10 kr ({ant_du} rader)",
                        data=fdata_du,
                        file_name=fn_du,
                        mime="text/plain",
                        key=f"pub_dl_dunder_{sp_dunder}_{fn_du}"
                    )
                st.table(tab_du)
            else:
                st.info(f"{sp_dunder}: Ingen öppen kupong.")

    st.divider()
    st.subheader("🧪 Testrad 1 kr – Högst sannolikhet & låg utdelning (Öppen 3 dagar före spelstopp)")
    st.caption(
        "Tar fram **1 enkelrad (1 kr)** med högst träffsannolikhet inför varje omgång så att vem som helst enkelt kan testlämna in hos Svenska Spel. "
        "Öppnar automatiskt så fort det är **72 timmar (3 dagar) eller mindre** kvar till spelstopp."
    )
    test_cols_pub = st.columns(3)
    for t_idx, (sp_test, omg_ts, status_ts, kvar_tim_ts, rad_1kr_str, sann_1kr_pct, est_utd_1kr, ts_filer, tab_ts) in enumerate(_test_cache_lista):
        with test_cols_pub[t_idx]:
            hist_ts = berakna_historik_for_dunder_och_test(sp_test)
            if status_ts == "open":
                st.markdown(f"**🟢 {sp_test} #{omg_ts}** *(Öppen – {max(0, kvar_tim_ts)}h kvar)*")
                st.caption(f"Träffchans: **{sann_1kr_pct:.4f}%** | Ber. utd: **{est_utd_1kr:,.0f} kr**".replace(",", " "))
                if hist_ts:
                    st.caption(f"📊 Historik ({hist_ts['omg']} omg): Full pott **{hist_ts['test_full']} ggr** | Utdelning **{hist_ts['test_utd_ant']} omg** | ROI: **{hist_ts['test_roi']:.0f} %**")
                st.code("E," + ",".join(rad_1kr_str), language="text")
                for fn_ts, fdata_ts, _ in ts_filer:
                    st.download_button(
                        f"📥 Ladda ner 1 kr testrad ({sp_test})",
                        data=fdata_ts,
                        file_name=fn_ts,
                        mime="text/plain",
                        key=f"pub_dl_test1kr_{sp_test}_{fn_ts}"
                    )
                st.table(tab_ts)
            elif status_ts == "wait":
                st.info(f"⏳ **{sp_test} #{omg_ts}**: Öppnar 3 dagar före spelstopp ({kvar_tim_ts}h kvar).")
                if hist_ts:
                    st.caption(f"📊 Historik ({hist_ts['omg']} omg): Full pott **{hist_ts['test_full']} ggr** | Utdelning **{hist_ts['test_utd_ant']} omg** | ROI: **{hist_ts['test_roi']:.0f} %**")
            else:
                st.info(f"{sp_test}: Ingen öppen kupong.")
if _meny_val == "⚽ Stryk Live":
    visa_live_rattning_flik("Stryktipset", antal_andelar)

elif _meny_val == "⚽ Europa Live":
    visa_live_rattning_flik("Europatipset", antal_andelar)

elif _meny_val == "⚽ Topp Live":
    visa_live_rattning_flik("Topptipset", antal_andelar)

elif _meny_val == "🔮 Provspela":
    visa_provspela_senaste_flik(antal_andelar)

elif _meny_val == "🧪 Torrspel":
    visa_torrspel_flik(antal_andelar)

elif _meny_val == "🔍 Analys":
    visa_analys_flik(antal_andelar)

elif _meny_val == "📅 Kalender":
    st.subheader("⏰ Kommande spelstopp & Larm till mobilen (iPhone / Android / Outlook)")
    st.info(
        "Ladda ner kalenderfilen (`.ics`) här nedan så läggs kommande spelstopp för **Stryktipset, Europatipset och Topptipset** "
        "in direkt i din kalender med automatiska larm – så varken andelsköpare missar att köpa eller spelläggaren glömmer att lämna in!"
    )

    larm_val = st.multiselect(
        "Välj när påminnelselarmet ska ringa före spelstopp:",
        [
            "24 timmar före (1440 min)",
            "3 timmar före (180 min)",
            "2 timmar före (120 min)",
            "1 timme före (60 min – Perfekt för inlämning)",
            "30 minuter före (30 min – Sista chansen)",
            "15 minuter före (15 min)"
        ],
        default=[
            "2 timmar före (120 min)",
            "1 timme före (60 min – Perfekt för inlämning)",
            "30 minuter före (30 min – Sista chansen)"
        ]
    )
    larm_minuter = [int(x.split("(")[1].split(" ")[0]) for x in larm_val]

    kommande_lista, ics_text = hamta_kommande_spelstopp_och_ics(larm_minuter)
    if kommande_lista:
        st.table([
            {
                "Spel": k["Spel"],
                "Omgång": k["Omgång"],
                "Spelstopp": k["Spelstopp"],
                "Tid kvar": k["Tid kvar"]
            }
            for k in kommande_lista
        ])
        st.download_button(
            "📲 Ladda ner kommande omgångar & larm till kalendern (.ics)",
            data=ics_text,
            file_name="Andelstravet_Kommande_Spelstopp.ics",
            mime="text/calendar",
            type="primary"
        )
    else:
        st.caption("Inga kommande omgångar ligger ute hos Svenska Spel just nu – återkom när nästa kupong släpps.")

    st.divider()
    st.subheader("📅 Historisk Spelkalender – Stryktipset, Europatipset & Topptipset")

    cache_obj = ladda_cache()
    max_ar_str = str(date.today().year)
    tillgangliga_ar = sorted(
        {
            str(p.get("datum", ""))[:4]
            for s in cache_obj.values()
            for p in s.get("poster", [])
            if len(str(p.get("datum", ""))) >= 4 and "2000" <= str(p.get("datum", ""))[:4] <= max_ar_str
        },
        reverse=True
    )
    period_val = ["Senaste 12 månaderna"] + tillgangliga_ar

    ck1, ck2, ck3, ck4 = st.columns(4)
    with ck1:
        kal_stryk = st.selectbox("Insats Stryktipset:", [0, 100, 250, 500, 1000, 2200, 5000], index=5)
    with ck2:
        kal_europa = st.selectbox("Insats Europatipset:", [0, 100, 250, 500, 1000, 2200, 5000], index=1)
    with ck3:
        kal_topp = st.selectbox("Insats Topptipset:", [0, 50, 100, 250, 500, 1000], index=2)
    with ck4:
        kal_period = st.selectbox("Kalenderperiod / År:", period_val, index=0)

    kal_html, datum_map, dl_html = bygg_datum_och_kalender(cache_obj, kal_period, kal_stryk, kal_europa, kal_topp)
    st.download_button(
        "📥 Ladda ner historisk spelkalender (.html)",
        data=dl_html,
        file_name=f"Andelstravet_Historik_{kal_period.replace(' ', '_')}.html",
        mime="text/html"
    )
    st.markdown(kal_html, unsafe_allow_html=True)

    st.divider()
    if datum_map:
        alla_d_sort = sorted(datum_map.keys(), reverse=True)
        valt_datum = st.selectbox(
            f"🔍 Skriv in eller välj valfritt datum ({alla_d_sort[-1]} till {alla_d_sort[0]}):",
            alla_d_sort,
            index=0
        )
        d_poster = datum_map[valt_datum]
        st.subheader(f"📊 Detaljer för {valt_datum}")
        for dp in d_poster:
            andel_kr = dp["vinst"] / antal_andelar
            rad_msg = f"**{dp['spel']} (Omgång #{dp['omg']}):** Spelat för **{dp['kost']:,} kr** | Vinst: **{dp['vinst']:,.0f} kr** | Netto: **{dp['netto']:+,.0f} kr** | Din andel (1/{antal_andelar}): **{andel_kr:,.0f} kr**".replace(",", " ")
            if dp["netto"] > 0:
                st.success("🟢 " + rad_msg)
            else:
                st.error("🔴 " + rad_msg)

elif _meny_val == "📊 Stryk Tabell":
    visa_aterbetalning_och_tabell("Stryktipset", ladda_cache(), antal_andelar)

elif _meny_val == "📊 Europa Tabell":
    visa_aterbetalning_och_tabell("Europatipset", ladda_cache(), antal_andelar)

elif _meny_val == "📊 Topp Tabell":
    visa_aterbetalning_och_tabell("Topptipset", ladda_cache(), antal_andelar)

elif _meny_val == "❓ FAQ":
    st.header("❓ Vanliga frågor (FAQ) & Så funkar vårt bolagsspel")
    st.link_button(f"🔗 Öppna vårt lag {LAG_NAMN} på Svenska Spel Tillsammans", LAG_LANK, type="primary")

    with st.expander("🔄 Kan jag automatköpa en andel så fort ni öppnar en omgång? (Steg-för-steg)", expanded=True):
        st.markdown(
            f"**Ja! Hos Svenska Spel Tillsammans kan du slå på \"Stående andel\" (prenumeration) för Stryktipset, Europatipset och Topptipset.** "
            f"Då bokas och betalas din andel helt automatiskt varje gång vi öppnar ett spel med **🟢 Grönt ljus** – och du missar aldrig en omgång.\n\n"
            f"**Så här gör du på 4 superenkla steg:**\n"
            f"1. **Gå med i laget:** Klicka på länken till **{LAG_NAMN}** (`{LAG_LANK}`) och logga in med **Mobilt BankID** *(kräver konto hos Svenska Spel och 18+ år)*.\n"
            f"2. **Välj spelform & Stående andel:** Inne på lagets sida väljer du **Stryktipset**, **Europatipset** eller **Topptipset** och klickar på **\"Stående andel\"** *(eller \"Prenumerera\")*.\n"
            f"3. **Ställ in antal andelar & maxbelopp:** Välj hur många andelar du vill ha (t.ex. 1 andel) och vilket maxbelopp du godkänner per omgång.\n"
            f"4. **Godkänn med BankID – Klart!**\n"
            f"   * **Vid 🟢 Grönt ljus:** När jag öppnar ett system för den valda spelformen bokas och betalas din andel automatiskt, och eventuella vinster betalas ut direkt till ditt spelkonto hos Svenska Spel.\n"
            f"   * **Vid 🔴 Rött ljus (Vila):** De omgångar vi står över öppnas inget spel och **0 kr** dras från ditt konto.\n"
            f"   * **Ingen bindningstid:** Du kan pausa eller stänga av din stående andel med ett enda klick när som helst."
        )

    with st.expander("🔁 Varför spelar vi ibland ett 100-kronorssystem flera gånger (t.ex. 50 kopior) istället för ett stort 5 000-kronorssystem?"):
        st.markdown(
            "* **Vi behåller de allra vassaste guldraderna:** Vår historik visar att ett koncentrerat system på **100 rader** har allra högst träffvärde och återbetalning (t.ex. **283,4 %** på Europatipset vid Grönt ljus). Om man istället köper 5 000 olika rader tvingas systemet plocka med 4 900 svagare rader som drar ner återbetalningen.\n"
            "* **Samma höga träffchans – 50 gånger större vinst:** Om andelskassan blir 5 000 kr kan vi istället lämna in det vassa 100-kronorssystemet **50 gånger** (50 × 100 kr = 5 000 kr). Sätter vi 13 rätt en omgång där utdelningen är **200 000 kr**, får vårt lag **50 × 200 000 kr = 10 000 000 kr** att dela på istället för bara 200 000 kr!\n"
            "* **Bra att veta:** Om vi är helt ensamma vinnare i Sverige delar vi potten med oss själva – men vid alla vanliga utdelningar ger multiplikatorn full utväxling på varenda kopia."
        )

    with st.expander("💡 Hur fungerar vårt system och vad betyder reducering?"):
        st.markdown(
            "Istället för att lämna in ett dyrt matematiskt system där tusentals rader är helt orealistiska jobbar vår spelmotor i **tre smarta steg**:\n"
            "1. **Sållar bort skräprader:** Tar bort rader som historiskt sett nästan aldrig inträffar samt favoritrader där utdelningen blir för låg.\n"
            "2. **Hittar undervärderade skrällar:** Jämför Svenska Folkets streckprocent med verklig historisk träffprocent för att hitta matcher där spelarna har överskattat favoriten.\n"
            "3. **Sprider raderna smart:** Ser till att våra rader täcker så många olika matchutfall som möjligt för varje satsad krona."
        )

    with st.expander("💰 Vad betyder Återbetalning (%) och kronor tillbaka per satsad 100-lapp?"):
        st.markdown(
            "* **100 % återbetalning** betyder att vi får tillbaka exakt lika mycket som vi satsade (100 kr tillbaka per satsad 100-lapp).\n"
            "* **Allt över 100 % är ren vinst i kassan:** Till exempel betyder **283 % återbetalning** att vi i snitt har fått **283 kr tillbaka för varje satsad 100-lapp** (alltså **+183 kr i ren nettovinst** per hundralapp)."
        )

    with st.expander("🚦 Varför spelar vi inte varje helg? Vad betyder Grönt och Rött ljus?"):
        st.markdown(
            "* **🟢 Grönt ljus:** Kupongen har bra spelvärde, många spännande skrällchanser och ligger i en stark utdelningsperiod – då kör vi!\n"
            "* **🔴 Rött ljus (Vila):** Favoriterna är alldeles för hårt streckade så att utdelningen blir för låg i förhållande till risken. Då sparar vi andelskassan till nästa guldomgång."
        )

    with st.expander("💬 Kan vi spela även när modellen visar Rött ljus eller önska ett eget spel?"):
        st.markdown(
            "**Absolut!** Rött ljus betyder bara att vårt ordinarie bolagsspel står över för att maximera långsiktig återbetalning.\n\n"
            "Om ni ändå är sugna på att spela i helgen – eller vill köra ett specialanpassat system på **Stryktipset**, **Europatipset** eller **Topptipset** med egen insats och egna önskemål – **hör bara av er till mig (spelläggaren)** så sätter jag ihop och öppnar ett skräddarsytt spel i **Andelstravet**!"
        )

    with st.expander("🤝 Hur fungerar andelar, insats och utbetalning av vinst?"):
        st.markdown(
            "* **Rakt av på antalet andelar:** Om ett system kostar 2 200 kr och delas på 10 andelar betalar du **220 kr** och äger exakt **10 %** av alla rader och vinster.\n"
            "* **Automatisk utbetalning:** Allt sköts via Svenska Spel Tillsammans – vinner systemet betalas din andel av vinsten ut direkt till ditt eget konto hos Svenska Spel utan krångel."
        )
    with st.expander("🧮 Hur räknar appen ut 'Optimal insats just nu' högst upp på sidan?"):
        st.markdown(
            "Varje gång sidan laddas kör modellen en snabb simulering på **100 till 5 000 rader** utifrån exakt hur Svenska Folket har streckat kupongen just nu:\n"
            "1. **Mäter spelvärdet (EV) per nivå:** De 100 allra vassaste värderaderna har alltid högst snitt-EV. Ju fler rader man lägger till, desto mer sjunker snittvärdet.\n"
            "2. **Bedömer kupongens utdelningsprofil:** Om många storfavoriter ser ut att vinna blir utdelningen låg – då lönar det sig bättre att spela **100 unika rader med multiplikator** (t.ex. 10 kopior) än att köpa 1 000 olika rader. Om kupongen däremot är öppen och skrällvänlig lönar det sig med bredare täckning (t.ex. **2 200 kr**).\n"
            "3. **Säsong & Vila-skydd:** Om omgången ligger utanför våra starka månader eller har för lågt totalt spelvärde sätter kalkylatorn **0 kr (VILA)** så att vi inte spelar bort kassan i onödan."
        )

elif _meny_val == "🔒 Spelläggare":
    st.header("🔒 Spelläggare (Skarpt spel, Multiplikator & Automatisk bevakning)")
    losen = st.text_input("Ange spelläggarlösenord", type="password")
    if losen == ADMIN_LOSENORD:
        st.success("Inloggad som spelläggare")
        if "hist_upd_msg" in st.session_state:
            st.success(st.session_state["hist_upd_msg"])

        col_h1, col_h2, col_h3 = st.columns(3)
        with col_h1:
            if st.button("🔄 Uppdatera historikdatabasen till idag", type="primary", key="btn_upd_hist_nu"):
                p_bar = st.progress(0.0, text="Hämtar nya avslutade omgångar från Svenska Spel...")
                tot_ny, per_sp = uppdatera_historik_cache_till_idag(max_nya_per_spel=25, progress_bar=p_bar)
                p_bar.empty()
                auto_spara_fil_till_github(CACHE_FIL)
                auto_spara_fil_till_github(API_ARKIV_FIL)
                st.session_state["hist_upd_msg"] = (
                    f"Klart! Lade till {tot_ny} nya omgångar "
                    f"(Stryktipset: +{per_sp.get('Stryktipset', 0)}, "
                    f"Europatipset: +{per_sp.get('Europatipset', 0)}, "
                    f"Topptipset: +{per_sp.get('Topptipset', 0)}) och synkade till GitHub!"
                )
                st.rerun()


        with col_h2:
            if os.path.exists(CACHE_FIL):
                st_c = os.stat(CACHE_FIL)
                sen_c_tid = datetime.fromtimestamp(st_c.st_mtime, SV_TZ).strftime("%Y-%m-%d %H:%M")
                with open(CACHE_FIL, "r", encoding="utf-8") as f_cache_dl:
                    cache_json_str = f_cache_dl.read()
                st.download_button(
                    f"💾 Spara app_historik_cache.json ({sen_c_tid})",
                    data=cache_json_str,
                    file_name="app_historik_cache.json",
                    mime="application/json",
                    key="dl_cache_json"
                )

        with col_h3:
            if os.path.exists(API_ARKIV_FIL):
                st_a = os.stat(API_ARKIV_FIL)
                sen_a_tid = datetime.fromtimestamp(st_a.st_mtime, SV_TZ).strftime("%Y-%m-%d %H:%M")
                with open(API_ARKIV_FIL, "r", encoding="utf-8") as f_arkiv_dl:
                    arkiv_json_str = f_arkiv_dl.read()
                st.download_button(
                    f"📦 Spara api_arkiv_cache.json ({sen_a_tid})",
                    data=arkiv_json_str,
                    file_name="api_arkiv_cache.json",
                    mime="application/json",
                    key="dl_arkiv_json"
                )
            else:
                st.caption("📦 `api_arkiv_cache.json` skapas automatiskt när en avslutad omgång hämtas.")
            if os.path.exists(DUNDER_TEST_CACHE_FIL):
                st_dt = os.stat(DUNDER_TEST_CACHE_FIL)
                sen_dt_tid = datetime.fromtimestamp(st_dt.st_mtime, SV_TZ).strftime("%Y-%m-%d %H:%M")
                with open(DUNDER_TEST_CACHE_FIL, "r", encoding="utf-8") as f_dt_dl:
                    dt_json_str = f_dt_dl.read()
                st.download_button(
                    f"💎 Spara dunder_test_historik.json ({sen_dt_tid})",
                    data=dt_json_str,
                    file_name="dunder_test_historik.json",
                    mime="application/json",
                    key="dl_dunder_test_json"
                )


        with st.expander("🩺 Diagnostik: Filer på servern, Cache-status & Svenska Spels API", expanded=False):
            if st.button("🔍 Kör API- & cache-diagnostik nu", key="btn_api_diag"):
                st.markdown("**1. Filer på servern just nu:**")
                fil_rader = []
                for fn in (CACHE_FIL, API_ARKIV_FIL, DUNDER_TEST_CACHE_FIL, BEVAKNING_FIL, TORRSPEL_FIL, "villkor.xlsx", "europatipset_historik.xlsx", "topptipset_historik.xlsx"):
                    if os.path.exists(fn):
                        st_info = os.stat(fn)
                        andra_dt = datetime.fromtimestamp(st_info.st_mtime, SV_TZ).strftime("%Y-%m-%d %H:%M")
                        fil_rader.append({"Fil": fn, "Status": "✅ Finns", "Storlek (KB)": round(st_info.st_size / 1024, 1), "Senast ändrad": andra_dt})
                    else:
                        fil_rader.append({"Fil": fn, "Status": "❌ Saknas", "Storlek (KB)": 0.0, "Senast ändrad": "-"})
                st.table(fil_rader)

                st.markdown("**2. Senaste omgång i `app_historik_cache.json` just nu:**")
                c_diag = ladda_cache()
                cache_rader = []
                for sp_d in ("Stryktipset", "Europatipset", "Topptipset"):
                    p_list = c_diag.get(sp_d, {}).get("poster", [])
                    if p_list:
                        topp = p_list[0]
                        botten = p_list[-1]
                        cache_rader.append({
                            "Spel": sp_d,
                            "Antal omgångar": len(p_list),
                            "Senaste (överst)": f"#{topp.get('omg')} ({topp.get('datum')})",
                            "Äldsta (underst)": f"#{botten.get('omg')} ({botten.get('datum')})"
                        })
                    else:
                        cache_rader.append({"Spel": sp_d, "Antal omgångar": 0, "Senaste (överst)": "-", "Äldsta (underst)": "-"})
                st.table(cache_rader)

                st.markdown("**3. Vad Svenska Spels `/results`-API returnerar just nu:**")
                api_rader = []
                for sp_d, cfg_d in SPEL_KONFIG.items():
                    det_b = ("https://api.spela." + "svenskaspel.se/draw/1/topptipset/draws") if sp_d == "Topptipset" else cfg_d["api"]
                    try:
                        r_test = requests.get(f"{det_b}/results", headers=HEADERS, timeout=6)
                        if r_test.status_code == 200:
                            res_list = r_test.json().get("results") or r_test.json().get("draws") or []
                            if res_list:
                                for item in res_list[:3]:
                                    nr_t = item.get("drawNumber")
                                    dt_t = str(item.get("closeTime") or item.get("regCloseTime") or item.get("drawDate", ""))[:16]
                                    r_chk = requests.get(f"{det_b}/{nr_t}", headers=HEADERS, timeout=5)
                                    har_sf = False
                                    if r_chk.status_code == 200:
                                        evs = r_chk.json().get("draw", {}).get("drawEvents", [])
                                        har_sf = bool(evs and evs[0].get("svenskaFolket"))
                                    api_rader.append({
                                        "Spel": sp_d,
                                        "Omgång": f"#{nr_t}",
                                        "Datum/Stopp": dt_t,
                                        "Har streckprocent i API": "✅ Ja" if har_sf else "❌ Nej (kräver bevakningslogg)"
                                    })
                            else:
                                api_rader.append({"Spel": sp_d, "Omgång": "-", "Datum/Stopp": "Tom lista", "Har streckprocent i API": "-"})
                        else:
                            api_rader.append({"Spel": sp_d, "Omgång": "-", "Datum/Stopp": f"HTTP {r_test.status_code}", "Har streckprocent i API": "-"})
                    except Exception as ex:
                        api_rader.append({"Spel": sp_d, "Omgång": "-", "Datum/Stopp": f"Fel: {ex}", "Har streckprocent i API": "-"})
                st.table(api_rader)

        admin_spel = st.selectbox("Välj spelform att generera:", ["Stryktipset", "Europatipset", "Topptipset"])
        cfg_adm = SPEL_KONFIG[admin_spel]
        antal_m_adm = cfg_adm["matcher"]
        max_r_adm = 20000 if antal_m_adm == 13 else 5000

        col_a1, col_a2 = st.columns(2)
        with col_a1:
            unika_rader_antal = st.number_input("1. Systemstorlek (antal unika rader / kr):", min_value=50, max_value=max_r_adm, value=cfg_adm["default_budget"], step=50)
        with col_a2:
            multiplikator = st.number_input("2. Multiplikator (antal kopior av spelet):", min_value=1, max_value=200, value=1, step=1)

        tot_insats_adm = int(unika_rader_antal) * int(multiplikator)
        st.info(f"💰 **Total systeminsats:** **{unika_rader_antal:,} unika rader × {multiplikator} kopior = {tot_insats_adm:,} kr**".replace(",", " "))

        with st.spinner(f"Analyserar veckans {admin_spel}-kupong & spelvärde..."):
            sp_omg_adm, _, _ = las_system_rader(admin_spel)
            omgang_nu, matcher_nu, streck_nu, _, _, spelstopp_dt = hamta_kupong_och_resultat(admin_spel, None, returnera_spelstopp=True, reserv_omgang=sp_omg_adm)
            valda_unika, snitt_ev_nu = kor_super_reducering_app(admin_spel, streck_nu, int(unika_rader_antal))
            rad_streck_nu = streck_nu[np.arange(antal_m_adm), valda_unika]
            sann_nu = np.prod(rad_streck_nu / 100.0, axis=1)
            chans_nu = float(np.sum(sann_nu)) * 100.0
            utd_nu = np.median(1.0 / np.maximum(sann_nu, 1e-9)) * (0.65 if antal_m_adm == 13 else 0.725)

            ar_guld_nu = date.today().month in cfg_adm["guld_manader"]
            ska_spelas_nu = (snitt_ev_nu >= cfg_adm["ev_grans"]) or (ar_guld_nu and snitt_ev_nu >= (cfg_adm["ev_grans"] - 0.08))

        st.subheader(f"🚦 Rekommendation för {admin_spel} Omgång {omgang_nu}")
        tillat_skapande = True

        if not matcher_nu or not str(omgang_nu).isdigit():
            st.warning(f"⚠️ Det finns ingen öppen kupong för **{admin_spel}** hos Svenska Spel just nu. Återkom när kupongen har släppts!")
            tillat_skapande = False
        elif ska_spelas_nu:
            st.success(f"🟢 **GRÖNT LJUS – SPELVÄRT!** (Spelvärdesfaktor {snitt_ev_nu:.2f}x | Beräknad utd.: ca {utd_nu:,.0f} kr | Vinstchans full pott: {chans_nu:.2f}%)".replace(",", " "))
        else:
            st.error(
                f"⛔ **STOPP! DEN HÄR OMGÅNGEN SKA VI INTE SPELA!**\n\n"
                f"Kupongen för **{admin_spel} Omgång {omgang_nu}** har för lågt spelvärde (**{snitt_ev_nu:.2f}x**) och/eller ligger utanför våra vinstmånader. "
                f"Enligt historiken ger den här typen av omgångar förlust över tid – vi rekommenderar starkt att **VILA**!"
            )
            tillat_skapande = st.checkbox("⚠️ Jag förstår varningen men vill ändå låsa upp och skapa filen manuellt (t.ex. för önskespel)")

        if tillat_skapande:
            if st.button("⚙️ Generera skarpt system & ladda ner .txt-fil(er)", type="primary"):
                tecken_map = np.array(["1", "X", "2"])
                unika_str_lista = [list(r) for r in tecken_map[valda_unika]]
                alla_kopior_lista = unika_str_lista * int(multiplikator)
                tot_rader_skarp = len(alla_kopior_lista)

                spara_system_rader(admin_spel, omgang_nu, unika_str_lista, int(multiplikator))
                st.success(f"Klart! **{tot_rader_skarp:,} rader** ({len(unika_str_lista):,} unika × {multiplikator} kopior) är nu publicerade i **Live-rättningen**!".replace(",", " "))

                datum_adm_ren = spelstopp_dt.strftime("%Y-%m-%d") if spelstopp_dt else date.today().isoformat()
                skarp_filer = bygg_svenska_spel_txt_filer(admin_spel, omgang_nu, datum_adm_ren, unika_str_lista, int(multiplikator))
                tot_delar_skarp = len(skarp_filer)
                if tot_delar_skarp > 1:
                    st.warning(f"📂 Systemet innehåller **{tot_rader_skarp:,} rader** och har automatiskt delats upp i **{tot_delar_skarp} st .txt-filer** för att följa Svenska Spels maxgräns per fil. Ladda ner och lämna in samtliga delar nedan:".replace(",", " "))
                for del_i, (filnamn, fil_innehall, ant_rad_f) in enumerate(skarp_filer, start=1):
                    del_etikett = f" [Del {del_i} av {tot_delar_skarp}]" if tot_delar_skarp > 1 else ""
                    st.download_button(
                        f"📥 Ladda ner {filnamn}{del_etikett} ({ant_rad_f:,} rader – redo att ladda upp)".replace(",", " "),
                        fil_innehall,
                        filnamn,
                        "text/plain",
                        key=f"dl_skarp_{admin_spel}_{filnamn}"
                    )

        st.divider()
        st.subheader("🚦 Direktöversikt & Automatiska .txt-filer (Alla spel & belopp)")
        st.caption(
            "Beräknas automatiskt för **Stryktipset, Europatipset och Topptipset** utan extra val. "
            "Filer skapas och sparas även automatiskt **2h, 1h, 30 min och 15 min före spelstopp** oavsett om du är online."
        )

        # 1. Snabbrad med Grön/Röd spelvärdesindikator för samtliga tre spel
        alla_spel_status = []
        for sp_namn_rad in ["Stryktipset", "Europatipset", "Topptipset"]:
            omg_rad, m_rad, s_rad, _, _, stopp_rad = hamta_kupong_och_resultat(sp_namn_rad, None, returnera_spelstopp=True)
            if m_rad and str(omg_rad).isdigit():
                _, snitt_ev_rad = kor_super_reducering_app(sp_namn_rad, s_rad, SPEL_KONFIG[sp_namn_rad]["default_budget"])
                ar_guld_rad = date.today().month in SPEL_KONFIG[sp_namn_rad]["guld_manader"]
                har_varde = (snitt_ev_rad >= SPEL_KONFIG[sp_namn_rad]["ev_grans"]) or (ar_guld_rad and snitt_ev_rad >= (SPEL_KONFIG[sp_namn_rad]["ev_grans"] - 0.08))
                alla_spel_status.append((sp_namn_rad, omg_rad, stopp_rad, m_rad, s_rad, snitt_ev_rad, har_varde))
                if har_varde:
                    st.success(f"🟢 **{sp_namn_rad} #{omg_rad}** – SPELVÄRDE (Snitt-EV: **{snitt_ev_rad:.3f}** | Spelstopp: {stopp_rad.strftime('%Y-%m-%d %H:%M') if stopp_rad else 'Okänt'})")
                else:
                    st.error(f"🔴 **{sp_namn_rad} #{omg_rad}** – LÅGT SPELVÄRDE / VILA (Snitt-EV: **{snitt_ev_rad:.3f}** | Spelstopp: {stopp_rad.strftime('%Y-%m-%d %H:%M') if stopp_rad else 'Okänt'})")
            else:
                st.warning(f"⚪ **{sp_namn_rad}** – Ingen aktiv kupong just nu.")

                # 2. Spela med valfri pott & val mellan andelsviktning och unika rader
        with st.expander("🔢 Spela med valfri pott (Välj mellan Grundsystem × multiplikator eller Unika rader)", expanded=True):
            c_dec1, c_dec2, c_dec3 = st.columns([1.2, 1.2, 1.0])
            with c_dec1:
                dec_spel = st.selectbox("Spel för valfri pott", ["Stryktipset", "Europatipset", "Topptipset"], key="dec_spel_val")
            with c_dec2:
                onskad_pott = st.number_input("Önskad total insats / sålda andelar (kr)", min_value=10, max_value=50000, value=180, step=10, key="dec_pott_val")
            with c_dec3:
                bas_nivaer = [n for n in TORRSPEL_NIVAER if n <= onskad_pott] or [100]
                vald_bas = st.selectbox("Grundsystem (rader)", bas_nivaer, index=len(bas_nivaer) - 1, key="dec_bas_val")

            tot_mal_rader = int(onskad_pott)
            dec_mult = round(tot_mal_rader / float(vald_bas), 2)
            hela_kopior = tot_mal_rader // int(vald_bas)
            extra_topprader = tot_mal_rader % int(vald_bas)

            rek_ar_viktad = dec_spel in ("Europatipset", "Topptipset")
            opt_viktad_txt = f"🎯 Viktat grundsystem: {vald_bas} rader × {dec_mult:.2f} (100 grund + {extra_topprader} topprader)" + (" ⭐ Rek." if rek_ar_viktad else "")
            opt_unika_txt = f"🌐 Bred täckning: {tot_mal_rader} helt unika rader (1×)" + (" ⭐ Rek." if not rek_ar_viktad else "")

            val_strategi = st.radio(
                "Välj radstrategi för potten:",
                [opt_viktad_txt, opt_unika_txt],
                index=0 if rek_ar_viktad else 1,
                key="dec_strategi_val"
            )

            omg_dec, m_dec, s_dec, _, _, stopp_dec = hamta_kupong_och_resultat(dec_spel, None, returnera_spelstopp=True)
            if m_dec and str(omg_dec).isdigit():
                d_dec_ren = stopp_dec.strftime("%Y-%m-%d") if stopp_dec else date.today().isoformat()
                tecken_map_dec = np.array(["1", "X", "2"])

                if val_strategi == opt_viktad_txt:
                    v_dec, snitt_ev_dec = kor_super_reducering_app(dec_spel, s_dec, int(vald_bas))
                    r_dec_bas = [list(r) for r in tecken_map_dec[v_dec]]
                    r_dec_komplett = (r_dec_bas * hela_kopior) + r_dec_bas[:extra_topprader]
                    fil_tagg = f"bas{vald_bas}_x{str(dec_mult).replace('.', '_')}"
                    st.info(
                        f"💡 **Viktat upplägg ({tot_mal_rader} kr | Snitt-EV {snitt_ev_dec:.2f}x):** "
                        f"Filen innehåller **{vald_bas} grundrader × {hela_kopior}** + de **{extra_topprader} vassaste toppraderna** = **{tot_mal_rader} rader**."
                    )
                else:
                    v_dec, snitt_ev_dec = kor_super_reducering_app(dec_spel, s_dec, tot_mal_rader)
                    r_dec_komplett = [list(r) for r in tecken_map_dec[v_dec]]
                    fil_tagg = f"unika_{tot_mal_rader}kr"
                    st.info(
                        f"💡 **Bred täckning ({tot_mal_rader} kr | Snitt-EV {snitt_ev_dec:.2f}x):** "
                        f"Filen innehåller **{len(r_dec_komplett)} helt unika rader** utan dubbletter för maximal matchtäckning."
                    )

                dec_filer = bygg_svenska_spel_txt_filer(
                    dec_spel,
                    omg_dec,
                    d_dec_ren,
                    r_dec_komplett,
                    mult=1,
                    tid_tagg=fil_tagg
                )
                for fn_d, fdata_d, ant_d in dec_filer:
                    st.download_button(
                        f"📥 Ladda ner {fn_d} ({ant_d} rader = {ant_d} kr – redo för Tillsammans)",
                        data=fdata_d,
                        file_name=fn_d,
                        mime="text/plain",
                        key=f"dl_dec_{fn_d}"
                    )
            else:
                st.warning(f"Ingen öppen kupong för {dec_spel} just nu.")


        # 2b. Testrad 1 kr – Högst sannolikhet (Öppnas & skapas automatiskt 3 dagar / 72h före spelstopp)
        with st.expander("🧪 Testrad 1 kr – Högst sannolikhet & låg utdelning (Öppen 3 dagar före spelstopp)", expanded=True):
            st.caption(
                "Tar fram **1 enkelrad (1 kr)** med högst träffsannolikhet inför varje omgång så du enkelt kan testlämna in hos Svenska Spel. "
                "Bakgrundsmotorn skapar och sparar filen automatiskt så fort det är **72 timmar (3 dagar) eller mindre** kvar till spelstopp."
            )
            test_cols = st.columns(3)
            nu_sv_admin = datetime.now(SV_TZ)
            for t_idx, sp_test in enumerate(["Stryktipset", "Europatipset", "Topptipset"]):
                with test_cols[t_idx]:
                    omg_ts, m_ts, s_ts, _, _, stopp_ts = hamta_kupong_och_resultat(sp_test, None, returnera_spelstopp=True)
                    if m_ts and str(omg_ts).isdigit() and stopp_ts is not None:
                        kvar_tim_ts = (stopp_ts - nu_sv_admin).total_seconds() / 3600.0
                        if kvar_tim_ts <= 72.0:
                            rad_1kr_str, sann_1kr_pct, est_utd_1kr = bygg_hogst_sannolikhet_1kr_rad(sp_test, s_ts)
                            d_ts_ren = stopp_ts.strftime("%Y-%m-%d")
                            ts_filer = bygg_svenska_spel_txt_filer(sp_test, omg_ts, d_ts_ren, [rad_1kr_str], mult=1, tid_tagg="test_1kr")
                            st.markdown(f"**🟢 {sp_test} #{omg_ts}** *(Öppen – {max(0, int(kvar_tim_ts))}h kvar)*")
                            st.caption(f"Träffchans: **{sann_1kr_pct:.4f}%** | Ber. utd: **{est_utd_1kr:,.0f} kr**".replace(",", " "))
                            st.code("E," + ",".join(rad_1kr_str), language="text")
                            for fn_ts, fdata_ts, _ in ts_filer:
                                st.download_button(
                                    f"📥 Ladda ner 1 kr testrad ({sp_test})",
                                    data=fdata_ts,
                                    file_name=fn_ts,
                                    mime="text/plain",
                                    key=f"dl_test1kr_{sp_test}_{fn_ts}"
                                )
                        else:
                            st.info(f"⏳ **{sp_test} #{omg_ts}**: Öppnar 3 dagar före spelstopp ({int(kvar_tim_ts)}h kvar).")
                    else:
                        st.info(f"{sp_test}: Ingen öppen kupong.")

      
                # 3. Separata rader för alla spel och alla belopp med exakt tidsstämpel
        torr_hist_alla = las_torrspel_historik()
        nu_hamtad_vis = datetime.now(SV_TZ).strftime("%Y-%m-%d kl %H:%M")
        nu_hamtad_tagg = datetime.now(SV_TZ).strftime("%Y%m%d_%H%M")

        for sp_namn_rad, omg_rad, stopp_rad, m_rad, s_rad, snitt_ev_rad, har_varde in alla_spel_status:
            status_ikon = "🟢" if har_varde else "🔴"
            torr_obj = torr_hist_alla.get(f"{sp_namn_rad}_{omg_rad}", {})
            oppning_tid = torr_obj.get("skapad_oppning", nu_hamtad_vis)

            with st.expander(
                f"{status_ikon} {sp_namn_rad} #{omg_rad} – Alla färdiga .txt-filer (100–5 000 kr) | Hämtad: {nu_hamtad_vis}",
                expanded=har_varde
            ):
                d_pkt_ren = stopp_rad.strftime("%Y-%m-%d") if stopp_rad else date.today().isoformat()

                tid_flikar = [("nu", f"🔄 Realtid just nu (Hämtad {nu_hamtad_vis})")]
                if "nivaer_oppning" in torr_obj:
                    tid_flikar.append(("oppning", f"🚀 Vid app-öppning ({oppning_tid})"))
                for t_kod, t_lbl in [("2h_fore", "2h före"), ("1h_fore", "1h före"), ("30min_fore", "30 min före"), ("15min_fore", "15 min före")]:
                    nyck_t = f"nivaer_{t_kod.replace('_fore', '')}"
                    if nyck_t in torr_obj:
                        tid_flikar.append((t_kod, f"⏰ {t_lbl} ({torr_obj.get('skapad_' + t_kod.replace('_fore', ''), '')})"))

                vald_tid_sp = st.selectbox(
                    f"Välj hämtningstillfälle för {sp_namn_rad} #{omg_rad}:",
                    [x[0] for x in tid_flikar],
                    format_func=lambda k: next((lbl for kod, lbl in tid_flikar if kod == k), k),
                    key=f"sel_tid_auto_{sp_namn_rad}_{omg_rad}"
                )

                tecken_map_pkt = np.array(["1", "X", "2"])
                cols_bel = st.columns(4)
                for b_idx, bel_p in enumerate(TORRSPEL_NIVAER):
                    if sp_namn_rad == "Topptipset" and int(bel_p) > 1000:
                        mult_p = 5 if int(bel_p) >= 3000 else 3
                        unika_mal = int(bel_p) // mult_p
                    else:
                        mult_p = 1
                        unika_mal = int(bel_p)

                    if vald_tid_sp == "nu":
                        v_unika_p, _ = kor_super_reducering_app(sp_namn_rad, s_rad, unika_mal)
                        r_str_p = [list(r) for r in tecken_map_pkt[v_unika_p]]
                        tid_tagg_p = f"hamtad_{nu_hamtad_tagg}"
                        etikett_tid = nu_hamtad_vis
                    elif vald_tid_sp == "oppning":
                        r_str_p = torr_obj.get("nivaer_oppning", {}).get(str(unika_mal), {}).get("rader", [])
                        tid_tagg_p = f"oppning_{torr_obj.get('tid_tagg_oppning', nu_hamtad_tagg)}"
                        etikett_tid = oppning_tid
                    else:
                        nyck_n = f"nivaer_{vald_tid_sp.replace('_fore', '')}"
                        r_str_p = torr_obj.get(nyck_n, {}).get(str(unika_mal), {}).get("rader", [])
                        etikett_tid = torr_obj.get(f"skapad_{vald_tid_sp.replace('_fore', '')}", vald_tid_sp)
                        tid_tagg_p = f"{vald_tid_sp}_{etikett_tid.replace(' ', '_').replace(':', '-')}"

                    if not r_str_p:
                        continue

                    pkt_filer = bygg_svenska_spel_txt_filer(sp_namn_rad, omg_rad, d_pkt_ren, r_str_p, mult=mult_p, tid_tagg=tid_tagg_p)
                    tot_delar_pkt = len(pkt_filer)
                    with cols_bel[b_idx % 4]:
                        for del_pi, (fn_p, fdata_p, ant_p) in enumerate(pkt_filer, start=1):
                            del_p_etikett = f" [{del_pi}/{tot_delar_pkt}]" if tot_delar_pkt > 1 else ""
                            insats_txt = f" ×{mult_p}" if mult_p > 1 else ""
                            st.download_button(
                                f"📥 {bel_p} kr{del_p_etikett} ({ant_p}r{insats_txt}) · {etikett_tid}",
                                data=fdata_p,
                                file_name=fn_p,
                                mime="text/plain",
                                key=f"dl_direct_{sp_namn_rad}_{omg_rad}_{fn_p}"
                            )
                hist_tab_rader = []
                for bel_h in TORRSPEL_NIVAER:
                    hs = hamta_historisk_roi_och_traff(sp_namn_rad, bel_h)
                    if hs:
                        hist_tab_rader.append({
                            "Insats": f"{bel_h:,} kr".replace(",", " "),
                            "Omgångar": f"{hs['omg']} st",
                            "Utdelningsträff": f"{hs['utd_omg']} omg ({hs['utd_pct']:.1f} %)",
                            "Historisk ROI": f"{hs['roi']:.1f} %",
                        })
                if hist_tab_rader:
                    st.dataframe(pd.DataFrame(hist_tab_rader), use_container_width=True, hide_index=True)
                # Jämförelse av spelfördelning & radändringar mellan alla sparade tidpunkter
                tillgangliga_tider = [k for k in ["2h", "1h", "30min", "15min"] if f"nivaer_{k}" in torr_obj]
                if len(tillgangliga_tider) >= 2:
                    st.markdown("#### 📊 Förändring i spelfördelning & systemrader mellan tidpunkterna")
                    jmf_rader = []
                    for t_i in range(len(tillgangliga_tider) - 1):
                        t1, t2 = tillgangliga_tider[t_i], tillgangliga_tider[t_i + 1]
                        r1 = set(tuple(r) for r in torr_obj[f"nivaer_{t1}"].get("300", {}).get("rader", []))
                        r2 = set(tuple(r) for r in torr_obj[f"nivaer_{t2}"].get("300", {}).get("rader", []))
                        gemensamma = len(r1 & r2)
                        utbytta = len(r2 - r1)
                        ev1 = torr_obj.get(f"ev_standard_{t1}", 0)
                        ev2 = torr_obj.get(f"ev_standard_{t2}", 0)
                        jmf_rader.append({
                            "Jämförelse (300 kr-systemet)": f"{t1} före → {t2} före",
                            "Behållna rader": f"{gemensamma} / {len(r2)}",
                            "Utbytta rader p.g.a. streckrörelser": f"{utbytta} st ({round(utbytta / max(1, len(r2)) * 100, 1)} %)",
                            "Snitt-EV förändring": f"{ev1:.3f} → {ev2:.3f} ({ev2 - ev1:+.3f})"
                        })
                    st.dataframe(pd.DataFrame(jmf_rader), use_container_width=True, hide_index=True)
                elif len(tillgangliga_tider) == 1:
                    st.caption(f"ℹ️ Hittills finns sparad snapshot för **{tillgangliga_tider[0]} före**. Jämförelsetabellen visas automatiskt så fort nästa tidpunkt (t.ex. 1h, 30 min eller 15 min före) har sparats.")


        st.divider()
        st.subheader("📊 Automatisk bakgrundsinsamling & Torrspel (2h före + 5 min före spelstopp)")
        st.info(
            "**Bakgrundsmotorn är aktiv dygnet runt på servern** (även när dator och mobil är avstängda) och sparar spelfördelning & EV för alla tre spelen:\n"
            "- **24 timmar till 2 timmar före spelstopp:** Varje timme (60 min) + **Jämförelsespel vid 2h före**\n"
            "- **2 timmar till 30 min före spelstopp:** Var 15:e minut\n"
            "- **30 min till 0 min före spelstopp:** Var 5:e minut + **Huvudtorrspel vid 5 min före (100–5 000 kr)**"
        )

        if st.button("🚀 SKAPA ALLA SPEL & .TXT-FILER NU (Stryktipset, Europatipset & Topptipset)", type="primary", key="btn_skapa_alla_spel_nu"):
            with st.spinner("Genererar samtliga skarpa .txt-filer (1 kr, 10 kr dunderkupong + 100–5 000 kr) för alla 3 spelen..."):
                kor_en_bevakningskontroll()
                skapade_per_spel = {}
                tecken_map_nu = np.array(["1", "X", "2"])
                for sp_akt in ("Stryktipset", "Europatipset", "Topptipset"):
                    omg_a, m_a, str_a, _, _, stopp_a = hamta_kupong_och_resultat(sp_akt, None, returnera_spelstopp=True)
                    if m_a and str(omg_a).isdigit():
                        sp_filer_lista = []
                        d_a_ren = stopp_a.strftime("%Y-%m-%d") if stopp_a else date.today().isoformat()

                        # 1. Testrad 1 kr (Högst sannolikhet)
                        res_1kr = spara_test_1kr_pa_disk(sp_akt, omg_a, str_a, stopp_a)
                        if res_1kr:
                            sp_filer_lista.append((res_1kr[0], res_1kr[1], res_1kr[2], "🧪 1 kr testrad"))

                        # 2. Dunderkupong 10 kr (Modellens topp 10 EV-rader)
                        kand_a, _ = kor_super_reducering_app(sp_akt, str_a, 10)
                        rader_10_a = [list(r) for r in tecken_map_nu[kand_a[:10]]]

                        du_filer_a = bygg_svenska_spel_txt_filer(sp_akt, omg_a, d_a_ren, rader_10_a, mult=1, tid_tagg="dunder_10kr")
                        for fn_du, inh_du, ant_du in du_filer_a:
                            os.makedirs(KLARA_TXT_MAPP, exist_ok=True)
                            with open(os.path.join(KLARA_TXT_MAPP, fn_du), "w", encoding="utf-8") as f_du:
                                f_du.write(inh_du)
                            sp_filer_lista.append((fn_du, inh_du, ant_du, "💎 10 kr dunderkupong"))

                        # 3. Samtliga belopp 100–5 000 kr
                        paket_filer = spara_klara_txt_paket_pa_disk(sp_akt, omg_a, str_a, stopp_a, "klar_nu")
                        for fn_pk, inh_pk, ant_pk, bel_pk in paket_filer:
                            sp_filer_lista.append((fn_pk, inh_pk, ant_pk, f"💰 {bel_pk} kr"))

                        # 4. Spara snapshots för tidsjämförelse
                        for t_et in ("2h_fore", "1h_fore", "30min_fore", "15min_fore"):
                            skapa_och_spara_torrspel_for_omgang(sp_akt, omg_a, str_a, stopp_a, tvinga=False, tidpunkt_etikett=t_et)

                        skapade_per_spel[f"{sp_akt} #{omg_a}"] = sp_filer_lista
                st.session_state["aktiverad_txt_per_spel"] = skapade_per_spel
            tot_antal_txt = sum(len(v) for v in skapade_per_spel.values())
            st.success(f"✅ Klart! Automatiken är aktiverad och **{tot_antal_txt} st skarpa .txt-filer** (redo att lämna in hos Svenska Spel) har skapats för samtliga spel!")

        if st.session_state.get("aktiverad_txt_per_spel"):
            for sp_rubrik, f_lista in st.session_state["aktiverad_txt_per_spel"].items():
                if not f_lista:
                    continue
                with st.expander(f"📄 Klara .txt-filer för {sp_rubrik} ({len(f_lista)} st – redo att lämna in)", expanded=True):
                    cols_txt = st.columns(3)
                    for idx_f, (fn_txt, inh_txt, ant_txt, etikett_txt) in enumerate(f_lista):
                        with cols_txt[idx_f % 3]:
                            st.download_button(
                                f"📥 {etikett_txt} ({ant_txt} rader)",
                                data=inh_txt,
                                file_name=fn_txt,
                                mime="text/plain",
                                key=f"dl_klar_txt_{fn_txt}"
                            )

        col_btn1, col_btn2 = st.columns(2)
        with col_btn1:
            if st.button("🔄 Kör manuell ögonblicksmätning nu (alla 3 spel)", key="man_bev_nu"):
                kor_en_bevakningskontroll()
                st.success("Mätning genomförd och sparad!")
            if st.button("🧪 Skapa & publicera torrspel NU för alla belopp (100–5 000 kr)", key="man_torr_nu"):
                for sp_n in ("Stryktipset", "Europatipset", "Topptipset"):
                    omg_t, m_inf_t, str_t, _, _, stopp_t = hamta_kupong_och_resultat(sp_n, None, returnera_spelstopp=True)
                    if m_inf_t and str(omg_t).isdigit():
                        skapa_och_spara_torrspel_for_omgang(sp_n, omg_t, str_t, stopp_t, tvinga=True, tidpunkt_etikett="5min_fore")
                st.success("Klart! Torrspelsfiler för 100, 300, 500, 1 000, 2 200, 3 000 och 5 000 kr är nu publicerade under fliken '🧪 Torrspel & Tidsanalys'!")
            torr_data_dl = las_torrspel_historik()
            if torr_data_dl:
                st.download_button(
                    f"💾 Ladda ner torrspel_historik.json ({len(torr_data_dl)} omgångar – spara på GitHub)",
                    data=json.dumps(torr_data_dl, ensure_ascii=False, indent=2),
                    file_name="torrspel_historik.json",
                    mime="application/json",
                    key="dl_torr_json"
                )
            else:
                st.caption("ℹ️ `torrspel_historik.json` är tom just nu – klicka på knappen **🧪 Skapa & publicera torrspel NU** ovan så skapas filen och nedladdningsknappen dyker upp direkt!")

        with col_btn2:
            filter_bev_spel = st.selectbox("Visa historik för spelform:", ["Alla spel", "Stryktipset", "Europatipset", "Topptipset"], key="filt_bev")

        bev_historik = las_bevakningshistorik()
        if bev_historik:
            omg_grupper = {}
            for p in bev_historik:
                nyck = (p["spel"], str(p["omgang"]))
                omg_grupper.setdefault(nyck, []).append(p)

            sammanfattning_rader = [
                "Spel;Omgang;Spelstopp;EV_Tidig_24h;EV_2h_Fore;EV_Sista_5m;Skillnad_2h_till_5m;Signal_2h;Signal_5m"
            ]
            for (sp_g, omg_g), lista_g in omg_grupper.items():
                lista_g.sort(key=lambda x: x["tidpunkt"])
                ev_tidig = lista_g[0]["ev"]
                ev_sista = lista_g[-1]["ev"]
                sig_sista = lista_g[-1]["rekommendation"]
                post_2h = min(lista_g, key=lambda x: abs(int(x["kvar_min"]) - 120))
                ev_2h = post_2h["ev"]
                sig_2h = post_2h["rekommendation"]
                sammanfattning_rader.append(
                    f"{sp_g};{omg_g};{lista_g[-1]['spelstopp']};{ev_tidig};{ev_2h};{ev_sista};{round(ev_sista - ev_2h, 3)};{sig_2h};{sig_sista}"
                )

            st.download_button(
                f"📊 Ladda ner färdig EV-jämförelse per omgång (2h före vs 5 min före – {len(omg_grupper)} omgångar)",
                data="\ufeff" + "\n".join(sammanfattning_rader),
                file_name=f"Andelstravet_Tidsjamforelse_{date.today().isoformat()}.csv",
                mime="text/csv",
                type="primary"
            )

            csv_data = bygg_bevakning_csv(bev_historik)
            json_data = json.dumps(bev_historik, ensure_ascii=False, indent=2)
            dl_c1, dl_c2 = st.columns(2)
            with dl_c1:
                st.download_button(
                    f"📥 Ladda ner alla enskilda mätpunkter som Excel/CSV ({len(bev_historik)} st)",
                    data=csv_data,
                    file_name=f"Andelstravet_Spelfördelning_{date.today().isoformat()}.csv",
                    mime="text/csv"
                )
            with dl_c2:
                st.download_button(
                    "📥 Ladda ner rådata (.json)",
                    data=json_data,
                    file_name=f"Andelstravet_Spelfördelning_{date.today().isoformat()}.json",
                    mime="application/json"
                )

            visade_poster = bev_historik if filter_bev_spel == "Alla spel" else [x for x in bev_historik if x["spel"] == filter_bev_spel]
            tabell_visning = [
                {
                    "Tidpunkt": x["klockslag"],
                    "Spel": x["spel"],
                    "Omgång": f"#{x['omgang']}",
                    "Spelstopp": x["spelstopp"],
                    "Kvar": f"{x['kvar_min']} min",
                    "EV": f"{x['ev']:.2f}x",
                    "Ber. utd.": f"{x['beraknad_utd']:,.0f} kr".replace(",", " "),
                    "Status": ("🟢 " if x["rekommendation"] == "GRÖNT LJUS" else "🔴 ") + x["rekommendation"]
                }
                for x in visade_poster[:60]
            ]
            st.table(tabell_visning)

            if visade_poster:
                senaste_post = visade_poster[0]
                with st.expander(f"📋 Senaste sparade streckfördelning: {senaste_post['spel']} #{senaste_post['omgang']} ({senaste_post['klockslag']})"):
                    st.table([
                        {
                            "Match": m["match"],
                            "Lag": m["lag"],
                            "1 (%)": f"{m['p1']:.0f}%",
                            "X (%)": f"{m['px']:.0f}%",
                            "2 (%)": f"{m['p2']:.0f}%"
                        }
                        for m in senaste_post.get("streck", [])
                    ])
        else:
            st.caption("Inga mätningar sparade ännu. Bakgrundstråden sparar automatiskt så fort något spel är inom 24 timmar före spelstopp (eller klicka på knappen ovan för att testa direkt).")

        st.divider()
        if st.button(f"🗑️ Rensa publicerat {admin_spel}-spel från Live-rättningen"):
            fil_sp = cfg_adm["sparad_json"]
            if os.path.exists(fil_sp):
                os.remove(fil_sp)
            st.info(f"Live-rättningen för {admin_spel} är nu tömd.")
            st.rerun()
    elif losen != "":
        st.error("Fel lösenord")

