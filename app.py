from datetime import date, timedelta
import itertools
import json
import math
import os
import numpy as np
import openpyxl
import requests
import streamlit as st

st.set_page_config(page_title="Stryktipset Bolagsspel", page_icon="🏆", layout="wide")

ADMIN_LOSENORD = "SifferboStryktipset"
SPARAD_SYSTEM_FIL = "veckans_system.json"
EXCEL_FIL = "villkor.xlsx"
API_BAS = "https://api.spela." + "svenskaspel.se/draw/1/stryktipset/draws"
HEADERS = {"User-Agent": "Mozilla/5.0"}
MAX_RADER_PER_FIL = 2200

@st.cache_data
def ladda_modell_och_grundmatris():
    varde_kvot = np.ones((3, 101), dtype=np.float32)
    lut_1x2 = np.ones((14, 14, 14), dtype=bool)
    lut_fms = np.ones((14, 14, 14), dtype=bool)
    lut_sb = np.ones((45, 14), dtype=bool)
    s_low, s_high, lp_low, lp_high = 350.0, 650.0, -25.0, -10.0
    historik_lista = []

    if os.path.exists(EXCEL_FIL):
        wb = openpyxl.load_workbook(EXCEL_FIL, data_only=True, read_only=True)
        ws = wb["Historik"]
        spelade = np.zeros((3, 101), dtype=np.int32)
        vunna = np.zeros((3, 101), dtype=np.int32)
        karta = {"1": 0, "X": 1, "2": 2}
        frekv_1x2, frekv_fms = {}, {}
        lut_sb = np.zeros((45, 14), dtype=bool)
        ssum_100k, logp_100k = [], []

        for row in ws.iter_rows(min_row=2, values_only=True):
            if not row or len(row) < 9 or not row[1]:
                continue
            rad = str(row[1]).strip().upper()
            if len(rad) != 13:
                continue
            u13 = float(row[2] or 0)
            u12 = float(row[3] or 0)
            u11 = float(row[4] or 0)
            u10 = float(row[5] or 0)
            s1 = [float(x) for x in str(row[6]).split(",")]
            sx = [float(x) for x in str(row[7]).split(",")]
            s2 = [float(x) for x in str(row[8]).split(",")]

            if u13 > 0 or u12 > 0 or u11 > 0:
                omg_val = int(row[0]) if str(row[0]).isdigit() else row[0]
                try:
                    d_obj = date(2026, 12, 5) + timedelta(days=(int(omg_val) - 4982) * 7)
                    manad_nr = d_obj.month
                    datum_str = d_obj.isoformat()
                except Exception:
                    manad_nr = 10
                    datum_str = ""
                historik_lista.append({
                    "omg": omg_val, "datum": datum_str, "manad": manad_nr,
                    "kvartal": (manad_nr - 1) // 3 + 1,
                    "rad": rad, "u13": u13, "u12": u12, "u11": u11, "u10": u10,
                    "s1": s1, "sx": sx, "s2": s2
                })

            for i in range(13):
                triss = [s1[i], sx[i], s2[i]]
                ratt_t = karta[rad[i]]
                for t_idx in range(3):
                    p_int = min(100, max(0, int(round(triss[t_idx]))))
                    spelade[t_idx, p_int] += 1
                    if t_idx == ratt_t:
                        vunna[t_idx, p_int] += 1

            if u13 >= 100000:
                k_1x2 = (rad.count("1"), rad.count("X"), rad.count("2"))
                frekv_1x2[k_1x2] = frekv_1x2.get(k_1x2, 0) + 1
                byten = sum(1 for i in range(12) if rad[i] != rad[i+1])
                fav = mel = skr = 0
                ssum = lp = 0.0
                for i in range(13):
                    t = rad[i]
                    triss = [s1[i], sx[i], s2[i]]
                    p = s1[i] if t == "1" else (sx[i] if t == "X" else s2[i])
                    ssum += p
                    lp += np.log(max(p, 1.0) / 100.0)
                    st = sorted(triss, reverse=True)
                    if p == st[0]: fav += 1
                    elif p == st[2]: skr += 1
                    else: mel += 1
                frekv_fms[(fav, mel, skr)] = frekv_fms.get((fav, mel, skr), 0) + 1
                lut_sb[min(44, max(0, int(ssum // 25))), byten] = True
                ssum_100k.append(ssum)
                logp_100k.append(lp)

        wb.close()

        for t_idx in range(3):
            for p in range(1, 100):
                low, high = max(1, p - 4), min(99, p + 4)
                tot_s = np.sum(spelade[t_idx, low:high+1])
                tot_v = np.sum(vunna[t_idx, low:high+1])
                if tot_s >= 40:
                    varde_kvot[t_idx, p] = ((tot_v / tot_s) * 100.0) / float(p)

        lut_1x2 = np.zeros((14, 14, 14), dtype=bool)
        for (k1, kx, k2), antal in frekv_1x2.items():
            if antal >= 3:
                lut_1x2[k1, kx, k2] = True

        lut_fms = np.zeros((14, 14, 14), dtype=bool)
        for (f, m, s), antal in frekv_fms.items():
            if antal >= 3:
                lut_fms[f, m, s] = True

        if ssum_100k:
            s_low, s_high = np.percentile(ssum_100k, [2.5, 97.5])
            lp_low, lp_high = np.percentile(logp_100k, [8.0, 82.0])

    godkanda_list = [
        r for r in itertools.product((0, 1, 2), repeat=13)
        if lut_1x2[r.count(0), r.count(1), r.count(2)]
    ]
    rader_bas = np.array(godkanda_list, dtype=np.uint8)
    byten_bas = np.sum(rader_bas[:, :-1] != rader_bas[:, 1:], axis=1, dtype=np.uint8)
    return rader_bas, byten_bas, varde_kvot, lut_fms, lut_sb, float(s_low), float(s_high), float(lp_low), float(lp_high), historik_lista
def kor_super_reducering_app(streck_m, max_budget):
    rader_bas, byten_bas, varde_kvot, lut_fms, lut_sb, s_low, s_high, lp_low, lp_high, _ = ladda_modell_och_grundmatris()
    match_idx = np.arange(13)
    rad_streck = streck_m[match_idx, rader_bas]
    ssum = np.sum(rad_streck, axis=1)

    m = (np.min(rad_streck, axis=1) >= 4.0) & (ssum >= s_low) & (ssum <= s_high)
    s_blk = np.clip((ssum // 25).astype(int), 0, 44)
    m &= lut_sb[s_blk, byten_bas]

    idx_sub = np.flatnonzero(m)
    if len(idx_sub) == 0:
        return rader_bas[:0], 0.0

    sub_rader = rader_bas[idx_sub]
    sub_streck = rad_streck[idx_sub]

    rank_m = np.argsort(np.argsort(-streck_m, axis=1), axis=1)
    rad_rank = rank_m[match_idx, sub_rader]
    fms_ok = lut_fms[np.sum(rad_rank == 0, axis=1), np.sum(rad_rank == 1, axis=1), np.sum(rad_rank == 2, axis=1)]

    kandidater = sub_rader[fms_ok]
    kand_streck = sub_streck[fms_ok]

    log_prob = np.sum(np.log(np.maximum(kand_streck, 1.0) / 100.0), axis=1)
    i_korridor = (log_prob >= lp_low) & (log_prob <= lp_high)
    if np.sum(i_korridor) >= max_budget:
        kandidater = kandidater[i_korridor]
        kand_streck = kand_streck[i_korridor]
        log_prob = log_prob[i_korridor]

    p_int_matris = np.clip(np.rint(kand_streck).astype(int), 0, 100)
    rad_kvoter = varde_kvot[kandidater, p_int_matris]
    ev_boost = np.sum(np.log(np.maximum(rad_kvoter, 0.2)), axis=1)

    poang = log_prob + (ev_boost * 2.5)
    ordning = np.argsort(-poang)
    sorterade = kandidater[ordning]
    snitt_ev = float(np.mean(np.exp(ev_boost[ordning[:min(max_budget, len(ordning))]])))

    if len(sorterade) <= max_budget:
        return sorterade, snitt_ev

    skift = (np.arange(13, dtype=np.uint32) * 2)
    koder = np.sum(sorterade.astype(np.uint32) << skift, axis=1)
    enkel_andringar = [np.uint32(alt << (pos * 2)) for pos in range(13) for alt in (1, 2)]

    valda_idx = []
    sedda_grannar = set()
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

def bygg_manadstabell_html(budget, filtrerade_omg_lista):
    karta = {"1": 0, "X": 1, "2": 2}
    manad_namn = {
        1: "Januari", 2: "Februari", 3: "Mars", 4: "April", 5: "Maj", 6: "Juni",
        7: "Juli", 8: "Augusti", 9: "September", 10: "Oktober", 11: "November", 12: "December"
    }
    test_nivaer = [100, 250, 500, 1000, 1500, 2200, 3000, 5000, 7500, 10000, 15000, 20000]
    if int(budget) not in test_nivaer:
        test_nivaer = sorted(test_nivaer + [int(budget)])
    max_b = max(test_nivaer)

    per_manad = {m: [] for m in range(1, 13)}
    opt_kost_manad = {m: {b: 0.0 for b in test_nivaer} for m in range(1, 13)}
    opt_vinst_manad = {m: {b: 0.0 for b in test_nivaer} for m in range(1, 13)}
    tot_kost = tot_vinst = 0.0

    for post in filtrerade_omg_lista:
        streck_m = np.column_stack((post["s1"], post["sx"], post["s2"]))
        valda_max, _ = kor_super_reducering_app(streck_m, max_b)
        ratt_arr = np.array([karta[t] for t in post["rad"]], dtype=np.uint8)
        ratt_all = np.sum(valda_max == ratt_arr, axis=1) if len(valda_max) > 0 else np.array([], dtype=int)
        m_nr = post["manad"]

        for b in test_nivaer:
            r_sub = ratt_all[:min(b, len(ratt_all))]
            kost_b = len(r_sub)
            if kost_b > 0:
                v_b = (
                    int(np.sum(r_sub == 13)) * post["u13"]
                    + int(np.sum(r_sub == 12)) * post["u12"]
                    + int(np.sum(r_sub == 11)) * post["u11"]
                    + int(np.sum(r_sub == 10)) * post["u10"]
                )
            else:
                v_b = 0.0
            opt_kost_manad[m_nr][b] += kost_b
            opt_vinst_manad[m_nr][b] += v_b
            if b == int(budget):
                netto = v_b - kost_b
                tot_kost += kost_b
                tot_vinst += v_b
                per_manad[m_nr].append({"omg": post["omg"], "netto": netto})

    max_kol = max((len(v) for v in per_manad.values()), default=0)
    html = '<div style="overflow-x:auto;"><table style="width:100%; border-collapse:collapse; font-size:13px; text-align:center;">'
    html += '<thead><tr style="background-color:#262730; color:white;">'
    html += '<th style="padding:8px; text-align:left; border:1px solid #444;">Månad</th>'
    html += f'<th style="padding:8px; border:1px solid #444;">ROI ({int(budget):,} kr)</th>'.replace(",", " ")
    html += '<th style="padding:8px; border:1px solid #444;">Optimal insats (Max 20k) &amp; Max ROI</th>'
    for c_i in range(max_kol):
        html += f'<th style="padding:8px; border:1px solid #444;">Omg {c_i + 1}</th>'
    html += '</tr></thead><tbody>'

    for m in range(1, 13):
        poster = per_manad[m]
        mk = opt_kost_manad[m][int(budget)]
        mv = opt_vinst_manad[m][int(budget)]
        roi_val = (mv / mk * 100.0) if mk > 0 else 0.0
        if mk == 0:
            roi_style = "background-color:#f0f2f6; color:#333;"
            roi_txt = "-"
        elif roi_val >= 100.0:
            roi_style = "background-color:#d4edda; color:#155724; font-weight:bold;"
            roi_txt = f"{roi_val:.1f}%"
        else:
            roi_style = "background-color:#f8d7da; color:#721c24; font-weight:bold;"
            roi_txt = f"{roi_val:.1f}%"

        # Hitta optimalt belopp upp till 20 000 kr som maximerar ROI för denna månad
        basta_b = 100
        basta_roi = -1.0
        basta_tot_k = 0.0
        basta_tot_v = 0.0
        for b in test_nivaer:
            kb = opt_kost_manad[m][b]
            vb = opt_vinst_manad[m][b]
            rb = (vb / kb * 100.0) if kb > 0 else 0.0
            if rb > basta_roi:
                basta_roi = rb
                basta_b = b
                basta_tot_k = kb
                basta_tot_v = vb

        if basta_tot_k == 0:
            opt_style = "background-color:#f0f2f6; color:#333;"
            opt_txt = "-"
        else:
            opt_netto = basta_tot_v - basta_tot_k
            opt_style = "background-color:#d4edda; color:#155724; font-weight:bold;" if basta_roi >= 100.0 else "background-color:#f8d7da; color:#721c24;"
            opt_txt = f"{basta_b:,} kr/omg -> ROI {basta_roi:.1f}%<br>Tot: {basta_tot_k:,.0f} kr ({opt_netto:+,.0f} kr)".replace(",", " ")

        html += f'<tr><td style="padding:7px; text-align:left; font-weight:bold; border:1px solid #ddd;">{manad_namn[m]}</td>'
        html += f'<td style="padding:7px; border:1px solid #ddd; {roi_style}">{roi_txt}</td>'
        html += f'<td style="padding:7px; border:1px solid #ddd; white-space:nowrap; {opt_style}">{opt_txt}</td>'

        for c_i in range(max_kol):
            if c_i < len(poster):
                p = poster[c_i]
                ar_vinst = p["netto"] > 0
                c_style = "background-color:#d4edda; color:#155724; font-weight:bold;" if ar_vinst else "background-color:#f8d7da; color:#721c24;"
                cell_txt = f"#{p['omg']}<br>{p['netto']:+,.0f} kr".replace(",", " ")
                html += f'<td style="padding:6px; border:1px solid #ddd; white-space:nowrap; {c_style}">{cell_txt}</td>'
            else:
                html += '<td style="padding:6px; border:1px solid #ddd;"></td>'
        html += '</tr>'

    html += '</tbody></table></div>'
    return html, tot_kost, tot_vinst
def hamta_kupong_och_resultat(omgang_nr=None):
    url = API_BAS if omgang_nr is None else f"{API_BAS}/{omgang_nr}"
    resp = requests.get(url, headers=HEADERS, timeout=10)
    data = resp.json()
    draw = data["draws"][0] if "draws" in data else data["draw"]
    omgang = draw.get("drawNumber", omgang_nr or "Okänd")

    utdelning = {13: 0.0, 12: 0.0, 11: 0.0, 10: 0.0}
    facit_events = {}
    try:
        r_res = requests.get(f"{API_BAS}/{omgang}/result", headers=HEADERS, timeout=10)
        if r_res.status_code == 200:
            res_data = r_res.json().get("result", {})
            for idx, ev in enumerate(res_data.get("events", [])[:13]):
                facit_events[idx] = ev.get("outcome", "").strip().upper()
            for dist in res_data.get("distribution", []):
                namn = str(dist.get("name", ""))
                raw = str(dist.get("amount", "0")).replace(" ", "").replace(",", ".")
                try:
                    belopp = float(raw)
                except ValueError:
                    belopp = 0.0
                for n in (13, 12, 11, 10):
                    if f"{n} rätt" in namn:
                        utdelning[n] = belopp
    except Exception:
        pass

    matcher_info = []
    streck_matris = np.zeros((13, 3), dtype=np.float64)
    aktuella_tecken = []

    for idx, ev in enumerate(draw.get("drawEvents", [])[:13]):
        namn = ev.get("eventDescription", f"Match {idx+1}")
        sf = ev.get("svenskaFolket", {})
        p1, px, p2 = float(sf.get("one", 33)), float(sf.get("x", 33)), float(sf.get("two", 34))
        streck_matris[idx] = [p1, px, p2]

        match_data = ev.get("match", {})
        status = match_data.get("status", "Ej startad")
        h_score = match_data.get("homeScore")
        a_score = match_data.get("awayScore")

        if h_score is not None and a_score is not None:
            h, a = int(h_score), int(a_score)
            resultat_str = f"{h} - {a}"
            tecken = "1" if h > a else ("X" if h == a else "2")
        elif idx in facit_events and facit_events[idx] in ("1", "X", "2"):
            resultat_str = "Slut"
            tecken = facit_events[idx]
            status = "Avslutad"
        else:
            resultat_str = "- : -"
            tecken = None

        aktuella_tecken.append(tecken)
        matcher_info.append({
            "Match": idx + 1, "Lag": namn, "Ställning": resultat_str,
            "Tecken": tecken if tecken else "Ej startad", "Status": status,
            "1 (%)": p1, "X (%)": px, "2 (%)": p2
        })

    return omgang, matcher_info, streck_matris, aktuella_tecken, utdelning

def spara_system_rader(omgang, rader_lista):
    with open(SPARAD_SYSTEM_FIL, "w", encoding="utf-8") as f:
        json.dump({"omgang": omgang, "rader": rader_lista}, f)

def las_system_rader():
    if not os.path.exists(SPARAD_SYSTEM_FIL):
        return None, []
    with open(SPARAD_SYSTEM_FIL, "r", encoding="utf-8") as f:
        data = json.load(f)
        return data.get("omgang"), data.get("rader", [])
flik_live, flik_prov, flik_admin = st.tabs([
    "🏆 Bolagets Live-rättning",
    "🎮 Torrkör & Utfall (Utan fil)",
    "🔒 Spelläggare (Lösenord)"
])

with flik_live:
    st.title("🏆 Bolagsspelet – Live-rättning")
    sparad_omgang, rader = las_system_rader()

    if not rader:
        st.info("Inget system är publicerat för veckans omgång ännu. Återkom före spelstopp!")
    else:
        st.caption(f"Publicerat bolagsspel: **Omgång {sparad_omgang}** | Totalt **{len(rader):,} rader**".replace(",", " "))

        rattningslage = st.radio(
            "Välj visningsläge:",
            [
                "📡 Live-rättning just nu (Realtid)",
                "📋 Rätta i efterhand – Hela resultatet på en gång",
                "🎯 Rätta / Simulera match för match (Steg-för-steg)"
            ]
        )

        if rattningslage == "📡 Live-rättning just nu (Realtid)":
            if st.button("🔄 Uppdatera ställning & rätta rader", type="primary"):
                st.rerun()
            omgang_vis, matcher_info, _, aktuella_tecken, utdelning = hamta_kupong_och_resultat(None)
        else:
            col_omg, col_btn = st.columns([2, 1])
            with col_omg:
                vald_omgang = st.number_input("Omgångsnummer:", value=int(sparad_omgang) if str(sparad_omgang).isdigit() else 4982, step=1)
            with col_btn:
                st.write("")
                st.write("")
                st.button("📥 Hämta facit")
            omgang_vis, matcher_info, _, aktuella_tecken, utdelning = hamta_kupong_och_resultat(int(vald_omgang))

        tecken_att_ratta = list(aktuella_tecken)
        if rattningslage == "🎯 Rätta / Simulera match för match (Steg-för-steg)":
            antal_avgjorda = st.slider("Antal spelade matcher (0 = före avspark, 13 = fulltid)", 0, 13, 13)
            with st.expander("🎛️ Välj tecken match för match (1 / X / 2 / Öppen)", expanded=True):
                manuella_tecken = []
                for idx in range(13):
                    lag_namn = matcher_info[idx]["Lag"]
                    facit_t = aktuella_tecken[idx] if idx < antal_avgjorda else None
                    alternativ = ["Öppen (Kvar)", "1", "X", "2"]
                    default_idx = alternativ.index(facit_t) if facit_t in alternativ else 0
                    val = st.selectbox(f"Match {idx+1}: {lag_namn}", alternativ, index=default_idx, key=f"m_sim_{idx}")
                    manuella_tecken.append(None if val == "Öppen (Kvar)" else val)
                tecken_att_ratta = manuella_tecken

        rader_arr = np.array(rader)
        potentiella_ratt = np.zeros(len(rader_arr), dtype=int)
        antal_oppna = 0
        for i, tecken in enumerate(tecken_att_ratta):
            if tecken is None:
                potentiella_ratt += 1
                antal_oppna += 1
            else:
                potentiella_ratt += (rader_arr[:, i] == tecken)

        kvar_13, kvar_12, kvar_11, kvar_10 = int(np.sum(potentiella_ratt == 13)), int(np.sum(potentiella_ratt == 12)), int(np.sum(potentiella_ratt == 11)), int(np.sum(potentiella_ratt == 10))
        st.subheader(f"📊 {'Kvarvarande vinstchans (' + str(antal_oppna) + ' matcher kvar)' if antal_oppna > 0 else 'Slutresultat (Alla 13 matcher rättade)'}")

        c1, c2, c3, c4 = st.columns(4)
        c1.metric("13 rätt", f"{kvar_13:,} st".replace(",", " "))
        c2.metric("12 rätt", f"{kvar_12:,} st".replace(",", " "))
        c3.metric("11 rätt", f"{kvar_11:,} st".replace(",", " "))
        c4.metric("10 rätt", f"{kvar_10:,} st".replace(",", " "))

        if antal_oppna == 0 and any(utdelning.values()):
            total_vinst = (kvar_13 * utdelning[13]) + (kvar_12 * utdelning[12]) + (kvar_11 * utdelning[11]) + (kvar_10 * utdelning[10])
            st.success(f"💰 **Total vinst:** {total_vinst:,.0f} kr".replace(",", " "))

        st.divider()
        st.table([{"Match": m["Match"], "Lag": m["Lag"], "Ställning": m["Ställning"], "Rättat tecken": tecken_att_ratta[i] or "⏳ Kvar", "Status": m["Status"]} for i, m in enumerate(matcher_info)])

with flik_prov:
    st.title("🎮 Torrkör & Historiskt Utfall (Utan fil)")
    st.info("Välj fiktivt spelbelopp i kr så räknas månadsvis ROI, optimalt spelbelopp (max 20 000 kr) och samtliga omgångar (grön = vinst, röd = förlust) om direkt i tabellen.")

    _, _, _, _, _, _, _, _, _, historik_lista = ladda_modell_och_grundmatris()
    historik_nyast_forst = list(reversed(historik_lista))

    col_b, col_p, col_o = st.columns([1, 1, 1])
    with col_b:
        prov_budget = st.number_input("Fiktivt spelbelopp (kr):", min_value=100, max_value=20000, value=2200, step=100)
    with col_p:
        period_val = st.selectbox(
            "Historisk period i tabellen:",
            [
                "Senaste 12 månaderna (52 omg)",
                "Senaste 2 åren (104 omg)",
                "Senaste 5 åren (260 omg)",
                "Hela historiken (Alla omg)"
            ],
            index=0
        )
    with col_o:
        omg_alternativ = ["Veckans aktuella kupong (Live & Prognos)"] + [
            f"Omgång {o['omg']} ({o['datum']})" for o in historik_nyast_forst[:260]
        ]
        vald_detalj_str = st.selectbox("Visa detaljer & matchrad för:", omg_alternativ, index=0)

    if period_val == "Senaste 12 månaderna (52 omg)":
        urval_hist = historik_nyast_forst[:52]
    elif period_val == "Senaste 2 åren (104 omg)":
        urval_hist = historik_nyast_forst[:104]
    elif period_val == "Senaste 5 åren (260 omg)":
        urval_hist = historik_nyast_forst[:260]
    else:
        urval_hist = historik_nyast_forst

    with st.spinner("Beräknar månadsvis ROI, optimal insats (max 20k) och omgångsutfall..."):
        tabell_html, tot_k_tab, tot_v_tab = bygg_manadstabell_html(int(prov_budget), urval_hist)

    tot_netto_tab = tot_v_tab - tot_k_tab
    tot_roi_tab = (tot_v_tab / tot_k_tab * 100.0) if tot_k_tab > 0 else 0.0
    sum_txt = f"**Total summering ({period_val} à {prov_budget:,} kr):** Spelat för **{tot_k_tab:,.0f} kr** | Vinst: **{tot_v_tab:,.0f} kr** | Netto: **{tot_netto_tab:+,.0f} kr** (**ROI: {tot_roi_tab:.1f}%**)".replace(",", " ")
    if tot_netto_tab > 0:
        st.success("🟢 " + sum_txt)
    else:
        st.error("🔴 " + sum_txt)

    st.subheader(f"📅 Månadsvis ROI, Optimal insats (max 20 000 kr) & Utfall per omgång vid {prov_budget:,} kr/vecka".replace(",", " "))
    st.markdown(tabell_html, unsafe_allow_html=True)
    st.divider()
    vald_nr = None
    if vald_detalj_str != "Veckans aktuella kupong (Live & Prognos)":
        vald_nr = int(vald_detalj_str.split(" ")[1])

    with st.spinner("Hämtar kupong och beräknar utfall..."):
        omgang_p, matcher_p, streck_p, tecken_p, utd_p = hamta_kupong_och_resultat(vald_nr)
        valda_p, snitt_ev_p = kor_super_reducering_app(streck_p, int(prov_budget))
        n_p = len(valda_p)
        tecken_map = np.array(["1", "X", "2"])
        valda_str_p = tecken_map[valda_p]

        rad_streck_p = streck_p[np.arange(13), valda_p]
        sannolikheter = np.prod(rad_streck_p / 100.0, axis=1)
        chans_13 = float(np.sum(sannolikheter)) * 100.0
        uppskattad_utd = np.median(1.0 / np.maximum(sannolikheter, 1e-9)) * 0.65

        try:
            omg_datum = date(2026, 12, 5) + timedelta(days=(int(omgang_p) - 4982) * 7)
            ar_guldmanad = omg_datum.month in (9, 10, 11, 12)
        except Exception:
            ar_guldmanad = True

        ska_spelas = (snitt_ev_p >= 1.15) or (ar_guldmanad and snitt_ev_p >= 1.00)

        if vald_nr is not None:
            st.subheader(f"📊 Historiskt Utfall – Omgång {omgang_p}")
        else:
            st.subheader(f"📈 Prognos & Spelvärde – Omgång {omgang_p}")
            if ska_spelas:
                st.success(f"🟢 **GRÖNT LJUS – SPELVÄRT!** (Spelvärde {snitt_ev_p:.2f}x | Beräknad 13r-utd.: ca {uppskattad_utd:,.0f} kr)".replace(",", " "))
            else:
                st.error(f"🔴 **VILA – STÅ ÖVER DENNA OMGÅNG** (Spelvärde {snitt_ev_p:.2f}x | Beräknad 13r-utd.: ca {uppskattad_utd:,.0f} kr)".replace(",", " "))

        pot_p = np.zeros(n_p, dtype=int)
        oppna_p = 0
        for i, t in enumerate(tecken_p):
            if t is None:
                pot_p += 1
                oppna_p += 1
            else:
                pot_p += (valda_str_p[:, i] == t)

        r13, r12, r11, r10 = int(np.sum(pot_p == 13)), int(np.sum(pot_p == 12)), int(np.sum(pot_p == 11)), int(np.sum(pot_p == 10))

        if oppna_p == 0 and any(utd_p.values()):
            vinst_p = (r13 * utd_p[13]) + (r12 * utd_p[12]) + (r11 * utd_p[11]) + (r10 * utd_p[10])
            netto_p = vinst_p - n_p
            if netto_p > 0:
                st.success(f"🟢 **UTFALL: VINST** | **Spelat för:** {n_p:,} kr | **Vinst:** {vinst_p:,.0f} kr | **Netto:** {netto_p:+,.0f} kr".replace(",", " "))
            else:
                st.error(f"🔴 **UTFALL: FÖRLUST** | **Spelat för:** {n_p:,} kr | **Vinst:** {vinst_p:,.0f} kr | **Netto:** {netto_p:+,.0f} kr".replace(",", " "))
        else:
            st.info(f"⏳ **PÅGÅENDE / EJ STARTAD** | **Spelat för:** {n_p:,} kr | **Vinstchans 13r:** {chans_13:.2f}%".replace(",", " "))

        c1, c2, c3, c4 = st.columns(4)
        c1.metric("13 rätt", f"{r13:,} st".replace(",", " "))
        c2.metric("12 rätt", f"{r12:,} st".replace(",", " "))
        c3.metric("11 rätt", f"{r11:,} st".replace(",", " "))
        c4.metric("10 rätt", f"{r10:,} st".replace(",", " "))

        tabell_p = []
        for idx, m in enumerate(matcher_p):
            v1 = round(np.sum(valda_p[:, idx] == 0) / n_p * 100, 0) if n_p else 0
            vx = round(np.sum(valda_p[:, idx] == 1) / n_p * 100, 0) if n_p else 0
            v2 = round(np.sum(valda_p[:, idx] == 2) / n_p * 100, 0) if n_p else 0
            tabell_p.append({
                "Match": m["Match"], "Lag": m["Lag"],
                "Svenska Folket": f"{m['1 (%)']:.0f}-{m['X (%)']:.0f}-{m['2 (%)']:.0f}%",
                "Systemfördelning": f"{v1:.0f}-{vx:.0f}-{v2:.0f}%",
                "Resultat": tecken_p[idx] if tecken_p[idx] else "⏳ Kvar"
            })
        st.table(tabell_p)

with flik_admin:
    st.header("🔒 Spelläggare (Skarpt spel & Publicering)")
    losen = st.text_input("Ange spelläggarlösenord", type="password")

    if losen == ADMIN_LOSENORD:
        st.success("Inloggad som spelläggare")
        skarp_budget = st.number_input("Veckans skarpa spelbelopp (kr):", min_value=100, max_value=20000, value=2200, step=100)

        with st.spinner("Analyserar veckans kupong & spelvärde..."):
            omgang_nu, _, streck_nu, _, _ = hamta_kupong_och_resultat(None)
            valda_skarp, snitt_ev_nu = kor_super_reducering_app(streck_nu, int(skarp_budget))
            rad_streck_nu = streck_nu[np.arange(13), valda_skarp]
            sann_nu = np.prod(rad_streck_nu / 100.0, axis=1)
            chans_13_nu = float(np.sum(sann_nu)) * 100.0
            utd_13_nu = np.median(1.0 / np.maximum(sann_nu, 1e-9)) * 0.65

            try:
                omg_datum_nu = date(2026, 12, 5) + timedelta(days=(int(omgang_nu) - 4982) * 7)
                ar_guldmanad_nu = omg_datum_nu.month in (9, 10, 11, 12)
            except Exception:
                ar_guldmanad_nu = True

            ska_spelas_nu = (snitt_ev_nu >= 1.15) or (ar_guldmanad_nu and snitt_ev_nu >= 1.00)

        st.subheader(f"🚦 Rekommendation för Omgång {omgang_nu}")
        if ska_spelas_nu:
            st.success(f"🟢 **GRÖNT LJUS – SPELVÄRT!** (Spelvärdesfaktor {snitt_ev_nu:.2f}x | Beräknad 13r-utd.: ca {utd_13_nu:,.0f} kr | Vinstchans 13r: {chans_13_nu:.2f}%)".replace(",", " "))
        else:
            st.error(f"🔴 **VILA – STÅ ÖVER DENNA OMGÅNG** (Lågt spelvärde {snitt_ev_nu:.2f}x eller svag säsongsmånad | Beräknad 13r-utd.: ca {utd_13_nu:,.0f} kr)".replace(",", " "))

        if st.button("⚙️ Generera skarpt system & ladda ner .txt-fil", type="primary"):
            kostnad = len(valda_skarp)
            tecken_map = np.array(["1", "X", "2"])
            rader_str_lista = [list(r) for r in tecken_map[valda_skarp]]
            spara_system_rader(omgang_nu, rader_str_lista)
            st.success(f"Klart! {kostnad:,} rader är nu publicerade i 'Bolagets Live-rättning'!".replace(",", " "))

            antal_filer = math.ceil(kostnad / MAX_RADER_PER_FIL)
            for del_nr in range(antal_filer):
                del_rader = tecken_map[valda_skarp[del_nr * MAX_RADER_PER_FIL : min((del_nr + 1) * MAX_RADER_PER_FIL, kostnad)]]
                filnamn = "stryktipset_system.txt" if antal_filer == 1 else f"stryktipset_del{del_nr + 1}.txt"
                fil_innehall = "Stryktipset\n" + "\n".join("E," + ",".join(r) for r in del_rader)
                st.download_button(f"📥 Ladda ner {filnamn} ({len(del_rader):,} rader)".replace(",", " "), fil_innehall, filnamn, "text/plain", key=f"dl_skarp_{del_nr}")

        st.divider()
        if st.button("🗑️ Rensa publicerat spel från Live-rättningen"):
            if os.path.exists(SPARAD_SYSTEM_FIL):
                os.remove(SPARAD_SYSTEM_FIL)
            st.info("Live-rättningen är nu tömd.")
            st.rerun()
    elif losen != "":
        st.error("Fel lösenord")
