#!/usr/bin/env python3
"""
DC Tecnica - metodo padre.

Scarica da soccer-rating.com, per tutti i campionati disponibili, le prossime
partite e la classifica casa/fuori, calcola
    segno 1 = vc + pf      segno X = nc + nf      segno 2 = pc + vf
e il pronostico di Doppia Chance, poi esporta tutto in Excel.

Uso:   python dc_tecnica.py
         1) inserisce i risultati (GC/GF) nei file DC_Tecnica_*.xlsx gia' presenti
            nella cartella, per le partite ormai giocate;
         2) crea il file nuovo con la data di oggi; se esiste gia', aggiunge in fondo
            le partite comparse sul sito dopo la sua creazione;
         3) rifa' DC_Tecnica_Archivio.xlsx, che riunisce tutte le partite gia' in
            calendario di tutti i file, con riepilogo di vincite e perdite.
            (L'archivio viene riscritto ogni volta: non metterci formule tue.)
       python dc_tecnica.py risultati FILE.xlsx   -> solo i risultati di quel file
Serve: pip install requests xlsxwriter openpyxl
"""
import datetime as dt
import glob
import html
import os
import re
import sys
import time

import requests
import xlsxwriter

BASE = "https://www.soccer-rating.com"
PAUSA = 0.4  # secondi tra una richiesta e l'altra
S = requests.Session()
S.headers["User-Agent"] = "Mozilla/5.0"


def scarica(path):
    for tentativo in range(4):
        try:
            r = S.get(BASE + path, timeout=40)
            if r.status_code == 200:
                r.encoding = r.encoding or "utf-8"
                time.sleep(PAUSA)
                return r.text
        except requests.RequestException:
            pass
        time.sleep(2 * (tentativo + 1))
    return ""


def testo(x):
    return html.unescape(re.sub(r"<[^>]+>", "", x)).replace("\xa0", " ").strip()


def leggi_classifica(h):
    """-> {id_squadra: dict(nome, casa=(g,v,n,p), fuori=(g,v,n,p))}"""
    out = {}
    for tab in re.findall(r'<table[^>]*class="ltable".*?</table>', h, flags=re.S):
        for riga in re.findall(r"<tr.*?</tr>", tab, flags=re.S):
            m0 = re.search(r'class="tdt">.*?<a href="(/[^/]+/(\d+)/)">(.*?)</a>', riga, flags=re.S)
            m = m0 and re.match(r"(.*)", m0.group(2))
            if not m:
                continue
            celle = [testo(c) for c in re.findall(r"<td[^>]*>(.*?)</td>", riga, flags=re.S)]
            # pos, squadra, forma, G V N P gol | casa G V N P gol | fuori G V N P gol | punti
            try:
                casa = tuple(int(v) for v in celle[8:12])
                fuori = tuple(int(v) for v in celle[13:17])
            except (ValueError, IndexError):
                continue
            if m.group(1) not in out:
                out[m.group(1)] = dict(nome=testo(m0.group(3)), link=m0.group(1), casa=casa, fuori=fuori)
    return out


def leggi_partite(h, oggi):
    """-> lista di dict(data, id_casa, casa, id_fuori, fuori, q1, qx, q2)"""
    m = re.search(r'<div class="oddsa" id="oddsa">(.*?)</table>', h, flags=re.S)
    if not m:
        return [], ""
    blocco = m.group(1)
    t = re.search(r'class="isliga"><font[^>]*><b>(.*?)</b>', blocco, flags=re.S)
    nome_lega = testo(t.group(1)) if t else ""
    partite = []
    for riga in re.findall(r"<tr.*?</tr>", blocco, flags=re.S):
        d = re.search(r"<td[^>]*>(\d{1,2})/(\d{1,2})", riga)
        sq = [(i, n, l) for l, i, n in re.findall(r'<a href="(/[^/]+/(\d+)/)">(.*?)</a>', riga, flags=re.S)]
        if not d or len(sq) < 2:
            continue
        g, me = int(d.group(1)), int(d.group(2))
        anno = oggi.year
        try:
            data = dt.date(anno, me, g)
            if (data - oggi).days < -180:
                data = dt.date(anno + 1, me, g)
            elif (data - oggi).days > 180:
                data = dt.date(anno - 1, me, g)
        except ValueError:
            continue
        quote = re.findall(r'<td align="center">(?:<b>)?([\d.]+)', riga)
        q = [float(x) for x in quote[-3:]] if len(quote) >= 3 else [None] * 3
        partite.append(dict(data=data, id_casa=sq[0][0], casa=testo(sq[0][1]),
                            id_fuori=sq[1][0], fuori=testo(sq[1][1]),
                            link_casa=sq[0][2], link_fuori=sq[1][2],
                            q1=q[0], qx=q[1], q2=q[2]))
    return partite, nome_lega


def formula_spoglio(n, col_esito):
    """Spoglio dal punteggio; se manca, dall'esito ricavato dalla classifica."""
    return (f'=IF(P{n}="No Bet","No Bet",IF(AND(E{n}<>"",F{n}<>""),'
            f'IF(OR(AND(P{n}="1X",E{n}>=F{n}),AND(P{n}="12",E{n}<>F{n}),AND(P{n}="X2",E{n}<=F{n})),1,0),'
            f'IF({col_esito}{n}="","",IF(ISNUMBER(SEARCH({col_esito}{n},P{n})),1,0))))')


DATA_CLASSIFICA = {}  # codice lega -> data riportata dal sito sotto la classifica


def leggi_data_classifica(h):
    i = h.find('class="ltable"')
    if i < 0:
        return None
    m = re.search(r"(\d\d)\.(\d\d)\.(\d\d)", re.sub(r'title="[^"]*"', "", h[i:]))
    try:
        return dt.date(2000 + int(m.group(3)), int(m.group(2)), int(m.group(1))) if m else None
    except ValueError:
        return None


# I 14 metodi (file Metodi.xls): filtro su segno 1 e differenza X-2; si gioca la DC del metodo padre.
# Verificati sulle 16.229 partite storiche del Foglio1: riproducono esattamente "Indovinati su Tot" del Foglio2.
METODI = {
    1: ("1 ≥ 16, X-2 da 2 a 3", lambda s1, x2: s1 >= 16 and 2 <= x2 <= 3),
    2: ("1 ≥ 16, X-2 = -6", lambda s1, x2: s1 >= 16 and x2 == -6),
    3: ("1 ≥ 16, X-2 = -7", lambda s1, x2: s1 >= 16 and x2 == -7),
    4: ("1 ≥ 16, X-2 = 0", lambda s1, x2: s1 >= 16 and x2 == 0),
    5: ("1 ≥ 16, X-2 = 3", lambda s1, x2: s1 >= 16 and x2 == 3),
    6: ("1 ≥ 16, X-2 = 2", lambda s1, x2: s1 >= 16 and x2 == 2),
    7: ("1 ≥ 16, X-2 = 7", lambda s1, x2: s1 >= 16 and x2 == 7),
    8: ("1 = 7, X-2 = -3", lambda s1, x2: s1 == 7 and x2 == -3),
    9: ("1 = 7, X-2 = -1", lambda s1, x2: s1 == 7 and x2 == -1),
    10: ("1 = 9, X-2 = -2", lambda s1, x2: s1 == 9 and x2 == -2),
    11: ("1 = 9, X-2 = 4", lambda s1, x2: s1 == 9 and x2 == 4),
    12: ("1 = 3, X-2 da -2 a 0", lambda s1, x2: s1 == 3 and -2 <= x2 <= 0),
    13: ("1 = 7 o 8, X-2 = -1", lambda s1, x2: 7 <= s1 <= 8 and x2 == -1),
    14: ("1 ≥ 25", lambda s1, x2: s1 >= 25),
}
# Foglio2 di Metodi.xls (2009-2010): (DC prese, partite totali, No Bet comprese)
METODI_STORICO = {1: (289, 340), 2: (51, 57), 3: (22, 29), 4: (3, 177), 5: (129, 147), 6: (160, 193), 7: (46, 54),
                  8: (88, 123), 9: (150, 189), 10: (50, 72), 11: (20, 32), 12: (235, 461), 13: (220, 279), 14: (64, 89)}


def metodi(s1, sx, s2):
    return [m for m, (_, f) in METODI.items() if f(s1, sx - s2)]


def testo_metodi(lista):
    # "M2 M13 " (spazio finale) per poter contare con i caratteri jolly di Excel: "*M1 *" non prende M11 o M13
    return "".join(f"M{m} " for m in lista)


def pronostico(s1, sx, s2):
    if s2 < s1 and s2 < sx:
        return "1X"
    if sx < s1 and sx < s2:
        return "12"
    if s1 < sx and s1 < s2:
        return "X2"
    return "No Bet"


# Squadre che soccer-rating tiene con due schede: una nel calendario, l'altra (con i numeri) in classifica.
# Quelle con nomi simili si abbinano da sole; per le altre si aggiunge una riga in data/squadre_abbinate.csv.
MODELLO_ABBINATE = """# SQUADRE CON DUE SCHEDE SU SOCCER-RATING
# Una riga: codice lega;nome nel calendario;nome in classifica
# (i nomi si leggono nel foglio "Senza classifica" dell'Excel del giorno e nel foglio "Classifiche")
UA1;Epicentre Kamianets-Podilskyi;Epicenter Dunaivtsi
"""
_abbinate = {}


def squadre_abbinate():
    if "righe" not in _abbinate:
        percorso = os.path.join(_abbinate.get("cartella") or os.path.dirname(os.path.abspath(__file__)),
                                "squadre_abbinate.csv")
        if not os.path.exists(percorso):
            with open(percorso, "w", encoding="utf-8") as f:
                f.write(MODELLO_ABBINATE)
        righe = {}
        with open(percorso, encoding="utf-8-sig") as f:
            for riga in f:
                pezzi = [x.strip() for x in re.split(r"[;\t]", riga.strip())]
                if len(pezzi) >= 3 and not pezzi[0].startswith("#"):
                    righe[(pezzi[0].upper(), pezzi[1].lower())] = pezzi[2].lower()
        _abbinate["righe"] = righe
    return _abbinate["righe"]


def stessa_squadra(a, b):
    """True se i due nomi indicano la stessa squadra: ogni parola significativa (4+ lettere, non numeri)
    di ciascun nome ha una parola quasi uguale nell'altro, e nessuno dei due e' una squadra B/giovanile
    se l'altro non lo e'."""
    from difflib import SequenceMatcher
    riserve = re.compile(r"\b(2|3|b|ii|iii)\s*$", re.I)  # "Kolos Kovalivka 2" e' la squadra riserve
    for t in (GIOVANILI, riserve):
        if bool(t.search(str(a))) != bool(t.search(str(b))):
            return False
    # sigle corte (PSV, AZ...) devono esserci in tutti e due; quelle di forma societaria si ignorano
    sigle = lambda n: {w for w in parole(n) if len(w) <= 3 and w.isalpha()} - {"mks", "ssd", "oaf", "bgc", "asd", "fbc", "nk", "ks", "gks"}
    if sigle(a) ^ sigle(b):
        return False
    pa = [w for w in parole(a) if len(w) >= 4 and not w.isdigit()]
    pb = [w for w in parole(b) if len(w) >= 4 and not w.isdigit()]
    if not pa or not pb:
        return False
    simile = lambda w, altre: max(SequenceMatcher(None, w, x).ratio() for x in altre) >= 0.85
    return all(simile(w, pb) for w in pa) and all(simile(w, pa) for w in pb)


def abbina_schede_doppie(codice, partite, classifica):
    """Se una squadra del calendario non e' in classifica, cerca la sua seconda scheda in classifica."""
    nel_calendario = {p["id_casa"] for p in partite} | {p["id_fuori"] for p in partite}
    liberi = {i: c for i, c in classifica.items() if i not in nel_calendario}
    manuali = squadre_abbinate()
    for p in partite:
        for lato in ("casa", "fuori"):
            if p["id_" + lato] in classifica:
                continue
            nome = p[lato]
            scelta = manuali.get((codice.upper(), str(nome).lower()))
            trovati = [i for i, c in liberi.items()
                       if (c["nome"].lower() == scelta if scelta else stessa_squadra(nome, c["nome"]))]
            if len(trovati) == 1:
                p["id_" + lato] = trovati[0]


def raccogli():
    oggi = dt.date.today()
    h = scarica("/football-country-ranking/")
    nazioni = sorted(set(re.findall(r'href="(/[A-Z][A-Za-z-]+/)"', h)))
    leghe = []  # (codice, nome, classifica, partite)
    for naz in nazioni:
        pagina = scarica(naz)
        nome_naz = naz.strip("/")
        link = sorted(set(re.findall(r'href="(/%s/[A-Za-z0-9-]+/)"' % re.escape(nome_naz), pagina)))
        if not link:
            continue
        print(f"{nome_naz}: {len(link)} campionati", flush=True)
        for l in link:
            codice = l.strip("/").split("/")[1]
            hl = scarica(l)
            if not hl:
                continue
            partite, nome = leggi_partite(hl, oggi)
            classifica = leggi_classifica(hl)
            if not nome:
                t = re.search(r"<title>(.*?)</title>", hl, flags=re.S)
                nome = testo(t.group(1)).replace(" Ratings", "") if t else codice
            DATA_CLASSIFICA[codice] = leggi_data_classifica(hl)
            abbina_schede_doppie(codice, partite, classifica)
            for p in partite:
                p["cl_del"] = DATA_CLASSIFICA[codice]
            if classifica or partite:
                leghe.append((codice, nome, classifica, partite))
    return leghe


def scrivi_foglio_partite(wb, righe, foglio="Quick Bet", archivio=False):
    """Scrive il foglio delle partite (stesse colonne A:Q del foglio originale) e il Riepilogo."""
    f_h = wb.add_format(dict(bold=True, bg_color="#1F4E78", font_color="#FFFFFF", border=1,
                             align="center", valign="vcenter", text_wrap=True))
    f_d = wb.add_format(dict(num_format="dd/mm/yyyy", align="center"))
    f_c = wb.add_format(dict(align="center"))
    f_q = wb.add_format(dict(num_format="0.00", align="center"))
    f_p = wb.add_format(dict(bold=True, align="center"))
    f_qb = wb.add_format(dict(num_format="0.00", align="center", bold=True))
    f_e = wb.add_format(dict(num_format='#,##0.00 "€";[Red]-#,##0.00 "€"', align="center"))
    f_verde = wb.add_format(dict(bg_color="#C6EFCE", font_color="#006100"))
    f_grigio = wb.add_format(dict(bg_color="#E7E6E6", font_color="#7F7F7F"))
    f_rosso = wb.add_format(dict(bg_color="#FFC7CE", font_color="#9C0006"))

    # ---------------- Quick Bet (stesse colonne A:Q del foglio originale)
    ws = wb.add_worksheet(foglio)
    testate = ["Data Incontro", "Lega", "Casa", "Fuori", "GC", "GF", "HTC", "HTF",
               "1 vc+pf", "X nc+nf", "2 pc+vf", "1-X", "X-2", "1+X+2", "1-2", "Pron", "Spoglio",
               "Quota 1", "Quota X", "Quota 2", "Quota 1X", "Quota 12", "Quota X2", "Quota DC", "Vincita/ Perdita",
               "vc", "pf", "nc", "nf", "pc", "vf", "Campionato", "Link casa", "Link fuori", "Classifica del", "Esito da classifica", "Metodi"]
    if archivio:
        testate.append("Pronostico del")
    ws.set_row(0, 30)
    ws.write_row(0, 0, testate, f_h)
    esiti = []  # (pronostico, lega, quota DC, vincita) per i valori gia' calcolati del riepilogo

    def stat(filtro):
        v = [e for e in esiti if e[3] is not None and filtro(e)]
        g, pr, ut = len(v), sum(e[5] == 1 for e in v), round(sum(e[3] for e in v), 2)
        return dict(g=g, p=pr, resa=pr / g if g else "", qm=sum(e[2] for e in v) / g if g else "",
                    punt=g * 10, utile=ut, roi=ut / (g * 10) if g else "")

    for i, p in enumerate(righe):
        r = i + 1
        n = r + 1  # numero riga Excel
        data, codice, nome = p["data"], p["codice"], p["nome"]
        vc, pf, nc, nf, pc, vf = (p[k] for k in ("vc", "pf", "nc", "nf", "pc", "vf"))
        s1, sx, s2 = vc + pf, nc + nf, pc + vf
        pron = pronostico(s1, sx, s2)
        gc, gf = p.get("gc"), p.get("gf")
        spoglio = "No Bet" if pron == "No Bet" else ""
        if pron != "No Bet" and gc is not None and gf is not None:
            spoglio = int((pron == "1X" and gc >= gf) or (pron == "12" and gc != gf) or (pron == "X2" and gc <= gf))
        elif pron != "No Bet" and p.get("esito"):
            spoglio = int(str(p["esito"]) in pron)
        for k, v in enumerate((gc, gf, p.get("htc"), p.get("htf"))):
            if v is not None:
                ws.write(r, 4 + k, v, f_c)
        ws.write_datetime(r, 0, dt.datetime.combine(data, dt.time()), f_d)
        ws.write(r, 1, codice)
        ws.write(r, 2, p["casa"])
        ws.write(r, 3, p["fuori"])
        ws.write_formula(r, 8, f"=Z{n}+AA{n}", f_c, s1)
        ws.write_formula(r, 9, f"=AB{n}+AC{n}", f_c, sx)
        ws.write_formula(r, 10, f"=AD{n}+AE{n}", f_c, s2)
        ws.write_formula(r, 11, f"=I{n}-J{n}", f_c, s1 - sx)
        ws.write_formula(r, 12, f"=J{n}-K{n}", f_c, sx - s2)
        ws.write_formula(r, 13, f"=I{n}+J{n}+K{n}", f_c, s1 + sx + s2)
        ws.write_formula(r, 14, f"=I{n}-K{n}", f_c, s1 - s2)
        ws.write_formula(
            r, 15,
            f'=IF(AND(K{n}<I{n},K{n}<J{n}),"1X",IF(AND(J{n}<I{n},J{n}<K{n}),"12",'
            f'IF(AND(I{n}<J{n},I{n}<K{n}),"X2","No Bet")))', f_p, pron)
        ws.write_formula(
            r, 16,
            formula_spoglio(n, "AJ"), f_c, spoglio)
        for k, q in enumerate((p["q1"], p["qx"], p["q2"])):
            if q:
                ws.write_number(r, 17 + k, q, f_q)
        q1, qx, q2 = p["q1"], p["qx"], p["q2"]
        dc = {}
        if q1 and qx and q2:
            dc = {"1X": q1 * qx / (q1 + qx), "12": q1 * q2 / (q1 + q2), "X2": qx * q2 / (qx + q2)}
        for k, (a, b, t) in enumerate((("R", "S", "1X"), ("R", "T", "12"), ("S", "T", "X2"))):
            ws.write_formula(r, 20 + k, f'=IF(OR({a}{n}="",{b}{n}=""),"",ROUND({a}{n}*{b}{n}/({a}{n}+{b}{n}),2))',
                             f_q, round(dc[t], 2) if dc else "")
        ws.write_formula(
            r, 23, f'=IF(P{n}="1X",U{n},IF(P{n}="12",V{n},IF(P{n}="X2",W{n},"")))',
            f_qb, round(dc[pron], 2) if dc and pron in dc else "")
        ws.write_formula(
            r, 24,
            f'=IF(OR(Q{n}="",Q{n}="No Bet",X{n}=""),"",IF(Q{n}=1,ROUND(Riepilogo!$B$1*(X{n}-1),2),-Riepilogo!$B$1))',
            f_e, "" if spoglio in ("", "No Bet") or not dc else (round(10 * (round(dc[pron], 2) - 1), 2) if spoglio else -10))
        lm = set(metodi(s1, sx, s2))
        if spoglio in (0, 1) and dc:
            esiti.append((pron, codice, round(dc[pron], 2), round(10 * (round(dc[pron], 2) - 1), 2) if spoglio else -10, lm, spoglio))
        elif pron == "No Bet":
            esiti.append((pron, codice, None, None, lm, None))
        ws.write_row(r, 25, [vc, pf, nc, nf, pc, vf], f_c)
        ws.write(r, 31, nome)
        ws.write(r, 32, p["link_casa"])
        ws.write(r, 33, p["link_fuori"])
        if p.get("cl_del"):
            ws.write_datetime(r, 34, dt.datetime.combine(p["cl_del"], dt.time()), f_d)
        if p.get("esito"):
            ws.write_string(r, 35, str(p["esito"]), f_c)
        lista_m = metodi(s1, sx, s2)
        if lista_m:
            ws.write_string(r, 36, testo_metodi(lista_m))
        if archivio and p.get("del"):
            ws.write_datetime(r, 37, dt.datetime.combine(p["del"], dt.time()), f_d)
    ult = max(len(righe), 1)
    ult_cf = max(ult, 5000)
    ws.conditional_format(1, 15, ult_cf, 15, dict(type="cell", criteria="==", value='"No Bet"', format=f_grigio))
    ws.conditional_format(1, 16, ult_cf, 16, dict(type="cell", criteria="==", value=1, format=f_verde))
    ws.conditional_format(1, 16, ult_cf, 16, dict(type="cell", criteria="==", value=0, format=f_rosso))
    ws.freeze_panes(1, 4)
    ws.autofilter(0, 0, ult, len(testate) - 1)
    ws.set_column(0, 0, 12)
    ws.set_column(1, 1, 8)
    ws.set_column(2, 3, 24)
    ws.set_column(4, 7, 5, f_c)
    ws.set_column(8, 16, 8)
    ws.set_column(17, 23, 8)
    ws.set_column(24, 24, 10)
    ws.set_column(25, 30, 4)
    ws.set_column(31, 31, 34)
    ws.set_column(32, 33, 12, None, dict(hidden=True))
    ws.set_column(34, 35, 13)
    ws.set_column(36, 36, 14)
    ws.set_column(37, 37, 13)
    ws.conditional_format(1, 24, ult_cf, 24, dict(type="cell", criteria=">", value=0, format=f_verde))
    ws.conditional_format(1, 24, ult_cf, 24, dict(type="cell", criteria="<", value=0, format=f_rosso))

    # ---------------- Riepilogo vincite/perdite
    wr = wb.add_worksheet("Riepilogo")
    f_pct = wb.add_format(dict(num_format="0.0%", align="center"))
    f_b = wb.add_format(dict(bold=True))
    wr.write(0, 0, "Puntata per partita (modificabile)", f_b)
    wr.write_number(0, 1, 10, wb.add_format(dict(num_format='#,##0.00 "€"', bold=True, bg_color="#FFF2CC", border=1)))
    wr.set_row(2, 30)
    wr.write_row(2, 0, ["Pronostico", "Giocate con risultato", "Prese", "% Resa", "Quota media",
                        "Totale puntato", "Utile / Perdita", "ROI"], f_h)
    Q = f"'{foglio}'!"
    for i, t in enumerate(("1X", "12", "X2", "Totale")):
        r = 3 + i
        n = r + 1
        st = stat((lambda e: True) if t == "Totale" else (lambda e, t=t: e[0] == t))
        if t == "Totale":
            wr.write(r, 0, t, f_b)
            wr.write_formula(r, 1, "=SUM(B4:B6)", f_c, st["g"])
            wr.write_formula(r, 2, "=SUM(C4:C6)", f_c, st["p"])
            wr.write_formula(r, 4, f'=IFERROR(AVERAGEIFS({Q}X:X,{Q}Y:Y,">-1E9"),"")', f_q, st["qm"])
            wr.write_formula(r, 6, "=SUM(G4:G6)", f_e, st["utile"])
        else:
            wr.write(r, 0, t, f_b)
            wr.write_formula(r, 1, f'=COUNTIFS({Q}P:P,A{n},{Q}Y:Y,">-1E9")', f_c, st["g"])
            wr.write_formula(r, 2, f'=COUNTIFS({Q}P:P,A{n},{Q}Q:Q,1,{Q}Y:Y,">-1E9")', f_c, st["p"])
            wr.write_formula(r, 4, f'=IFERROR(AVERAGEIFS({Q}X:X,{Q}P:P,A{n},{Q}Y:Y,">-1E9"),"")', f_q, st["qm"])
            wr.write_formula(r, 6, f'=SUMIFS({Q}Y:Y,{Q}P:P,A{n})', f_e, st["utile"])
        wr.write_formula(r, 3, f'=IF(B{n}=0,"",C{n}/B{n})', f_pct, st["resa"])
        wr.write_formula(r, 5, f"=B{n}*$B$1", f_e, st["punt"])
        wr.write_formula(r, 7, f'=IF(F{n}=0,"",G{n}/F{n})', f_pct, st["roi"])
    wr.write(8, 0, "No Bet (non giocate)", f_b)
    wr.write_formula(8, 1, f'=COUNTIF({Q}P:P,"No Bet")', f_c, sum(e[0] == "No Bet" for e in esiti))
    wr.write(10, 0, "Le quote DC sono ricavate dalle quote 1, X e 2: quota DC = (q.a x q.b) / (q.a + q.b). "
                    "La quota DC del bookmaker puo' essere un po' diversa.")
    wr.set_column(0, 0, 34)
    wr.set_column(1, 7, 13)

    if archivio:
        # ---------------- resa per campionato
        wp = wb.add_worksheet("Per campionato")
        wp.set_row(0, 30)
        wp.write_row(0, 0, ["Lega", "Campionato", "Giocate con risultato", "Prese", "% Resa",
                            "Utile / Perdita", "ROI", "No Bet"], f_h)
        leghe = sorted({(p["codice"], p["nome"]) for p in righe})
        for i, (codice, nome) in enumerate(leghe):
            n = i + 2
            wp.write(i + 1, 0, codice)
            wp.write(i + 1, 1, nome)
            st = stat(lambda e, c=codice: e[1] == c)
            wp.write_formula(i + 1, 2, f'=COUNTIFS({Q}B:B,A{n},{Q}Y:Y,">-1E9")', f_c, st["g"])
            wp.write_formula(i + 1, 3, f'=COUNTIFS({Q}B:B,A{n},{Q}Q:Q,1,{Q}Y:Y,">-1E9")', f_c, st["p"])
            wp.write_formula(i + 1, 4, f'=IF(C{n}=0,"",D{n}/C{n})', f_pct, st["resa"])
            wp.write_formula(i + 1, 5, f'=SUMIFS({Q}Y:Y,{Q}B:B,A{n})', f_e, st["utile"])
            wp.write_formula(i + 1, 6, f'=IF(C{n}=0,"",F{n}/(C{n}*Riepilogo!$B$1))', f_pct, st["roi"])
            wp.write_formula(i + 1, 7, f'=COUNTIFS({Q}B:B,A{n},{Q}P:P,"No Bet")', f_c,
                             sum(e[0] == "No Bet" and e[1] == codice for e in esiti))
        wp.freeze_panes(1, 0)
        wp.autofilter(0, 0, max(len(leghe), 1), 7)
        wp.set_column(0, 0, 8)
        wp.set_column(1, 1, 38)
        wp.set_column(2, 7, 12)

        # ---------------- resa dei 14 metodi
        wm = wb.add_worksheet("Metodi")
        wm.set_row(0, 30)
        wm.write_row(0, 0, ["Metodo", "Regola", "Partite", "No Bet", "Giocate con risultato", "Prese", "% Resa",
                            "Utile / Perdita", "ROI", "Storico 2009-10", "% storica"], f_h)
        for i, (m, (regola, _)) in enumerate(METODI.items()):
            n = i + 2
            chiave = f'"*M{m} *"'
            st = stat(lambda e, m=m: m in e[4])
            wm.write(i + 1, 0, f"Metodo {m}", f_b)
            wm.write(i + 1, 1, regola)
            wm.write_formula(i + 1, 2, f"=COUNTIFS({Q}AK:AK,{chiave})", f_c,
                             sum(1 for p in righe if m in metodi(p["vc"] + p["pf"], p["nc"] + p["nf"], p["pc"] + p["vf"])))
            wm.write_formula(i + 1, 3, f'=COUNTIFS({Q}AK:AK,{chiave},{Q}P:P,"No Bet")', f_c,
                             sum(1 for e in esiti if e[0] == "No Bet" and m in e[4]))
            wm.write_formula(i + 1, 4, f'=COUNTIFS({Q}AK:AK,{chiave},{Q}Y:Y,">-1E9")', f_c, st["g"])
            wm.write_formula(i + 1, 5, f'=COUNTIFS({Q}AK:AK,{chiave},{Q}Q:Q,1,{Q}Y:Y,">-1E9")', f_c, st["p"])
            wm.write_formula(i + 1, 6, f'=IF(E{n}=0,"",F{n}/E{n})', f_pct, st["resa"])
            wm.write_formula(i + 1, 7, f"=SUMIFS({Q}Y:Y,{Q}AK:AK,{chiave})", f_e, st["utile"])
            wm.write_formula(i + 1, 8, f'=IF(E{n}=0,"",H{n}/(E{n}*Riepilogo!$B$1))', f_pct, st["roi"])
            prese, tot = METODI_STORICO[m]
            wm.write(i + 1, 9, f"{prese} su {tot}", f_c)
            wm.write_number(i + 1, 10, prese / tot, f_pct)
        wm.write(16, 0, "Si gioca sempre la DC del metodo padre (colonna Pron). Una partita puo' rientrare in piu' metodi.")
        wm.write(17, 0, "Lo storico conta le No Bet tra le partite non prese, come nel foglio Metodi originale.")
        wm.freeze_panes(1, 1)
        wm.set_column(0, 0, 11)
        wm.set_column(1, 1, 24)
        wm.set_column(2, 10, 12)
    return f_h, f_d, f_c


def costruisci_righe(leghe):
    righe = []
    senza_dati = []
    for codice, nome, cl, partite in leghe:
        for p in partite:
            c, f = cl.get(p["id_casa"]), cl.get(p["id_fuori"])
            if not c or not f:
                senza_dati.append((p["data"], codice, p["casa"], p["fuori"], nome))
                continue
            vc, nc, pc = c["casa"][1:]
            vf, nf, pf = f["fuori"][1:]
            righe.append(dict(p, codice=codice, nome=nome, vc=vc, nc=nc, pc=pc, vf=vf, nf=nf, pf=pf))
    righe.sort(key=lambda p: (p["data"], p["codice"], p["casa"]))
    return righe, senza_dati


def scrivi_excel(leghe, percorso):
    righe, senza_dati = costruisci_righe(leghe)
    wb = xlsxwriter.Workbook(percorso)
    f_h, f_d, f_c = scrivi_foglio_partite(wb, righe)
    # ---------------- Classifiche casa/fuori
    wc = wb.add_worksheet("Classifiche")
    wc.write_row(0, 0, ["Lega", "Campionato", "Squadra", "G casa", "vc", "nc", "pc",
                        "G fuori", "vf", "nf", "pf", "Link"], f_h)
    r = 1
    for codice, nome, cl, _ in leghe:
        for sq in cl.values():
            wc.write_row(r, 0, [codice, nome, sq["nome"], *sq["casa"], *sq["fuori"], sq["link"]])
            r += 1
    wc.freeze_panes(1, 3)
    wc.autofilter(0, 0, max(r - 1, 1), 10)
    wc.set_column(0, 0, 8)
    wc.set_column(1, 1, 34)
    wc.set_column(2, 2, 26)
    wc.set_column(3, 10, 8, f_c)

    # ---------------- Campionati
    wl = wb.add_worksheet("Campionati")
    wl.write_row(0, 0, ["Lega", "Campionato", "Squadre in classifica", "Partite in programma",
                        "Classifica del"], f_h)
    for i, (codice, nome, cl, partite) in enumerate(leghe):
        wl.write_row(i + 1, 0, [codice, nome, len(cl), len(partite)])
        if DATA_CLASSIFICA.get(codice):
            wl.write_datetime(i + 1, 4, dt.datetime.combine(DATA_CLASSIFICA[codice], dt.time()), f_d)
    wl.set_column(0, 0, 8)
    wl.set_column(1, 1, 38)
    wl.set_column(2, 4, 14, f_c)
    wl.freeze_panes(1, 0)

    # ---------------- Partite scartate
    wn = wb.add_worksheet("Senza classifica")
    wn.write_row(0, 0, ["Data Incontro", "Lega", "Casa", "Fuori", "Campionato"], f_h)
    for i, (data, codice, casa, fuori, nome) in enumerate(sorted(senza_dati)):
        wn.write_datetime(i + 1, 0, dt.datetime.combine(data, dt.time()), f_d)
        wn.write_row(i + 1, 1, [codice, casa, fuori, nome])
    wn.set_column(0, 0, 12)
    wn.set_column(1, 1, 8)
    wn.set_column(2, 4, 26)
    wb.close()
    return len(righe), len(senza_dati)


def leggi_file_settimanale(percorso):
    """Rilegge le partite da un file DC_Tecnica_AAAA-MM-GG.xlsx"""
    import openpyxl
    ws = openpyxl.load_workbook(percorso)["Quick Bet"]
    t = {ws.cell(1, c).value: c for c in range(1, ws.max_column + 1)}
    campi = dict(codice="Lega", casa="Casa", fuori="Fuori", gc="GC", gf="GF", htc="HTC", htf="HTF",
                 q1="Quota 1", qx="Quota X", q2="Quota 2", vc="vc", pf="pf", nc="nc", nf="nf", pc="pc", vf="vf",
                 nome="Campionato", link_casa="Link casa", link_fuori="Link fuori")
    if any(v not in t for v in campi.values()):
        return []
    del_ = dt.datetime.strptime(re.search(r"(\d{4}-\d\d-\d\d)", os.path.basename(percorso)).group(1), "%Y-%m-%d").date()
    out = []
    for r in range(2, ws.max_row + 1):
        data = ws.cell(r, 1).value
        if not isinstance(data, dt.datetime):
            continue
        p = {k: ws.cell(r, t[v]).value for k, v in campi.items()}
        if None in (p["vc"], p["pf"], p["nc"], p["nf"], p["pc"], p["vf"], p["link_casa"], p["link_fuori"]):
            continue
        cd = ws.cell(r, t["Classifica del"]).value if "Classifica del" in t else None
        p["esito"] = ws.cell(r, t["Esito da classifica"]).value if "Esito da classifica" in t else None
        p.update(data=data.date(), cl_del=cd.date() if isinstance(cd, dt.datetime) else None, **{"del": del_})
        out.append(p)
    return out


def aggiungi_partite(percorso, leghe):
    """Aggiunge in fondo al file del giorno le partite comparse sul sito dopo la sua creazione.
    Le righe gia' presenti non vengono toccate."""
    import copy
    import openpyxl
    from openpyxl.formula.translate import Translator
    from openpyxl.utils import get_column_letter
    presenti = {}
    for p in leggi_file_settimanale(percorso):
        presenti.setdefault((p["link_casa"], p["link_fuori"]), []).append(p["data"])
    righe, _ = costruisci_righe(leghe)
    nuove = [p for p in righe
             if not any(abs((d - p["data"]).days) <= 10 for d in presenti.get((p["link_casa"], p["link_fuori"]), []))]
    if not nuove:
        return 0
    wb = openpyxl.load_workbook(percorso)
    ws = wb["Quick Bet"]
    ncol = ws.max_column
    t = {ws.cell(1, c).value: c for c in range(1, ncol + 1)}
    ultima = max(r for r in range(1, ws.max_row + 1) if ws.cell(r, 1).value is not None)
    if ultima < 2:
        return 0
    campi = {"Lega": "codice", "Casa": "casa", "Fuori": "fuori", "Quota 1": "q1", "Quota X": "qx", "Quota 2": "q2",
             "vc": "vc", "pf": "pf", "nc": "nc", "nf": "nf", "pc": "pc", "vf": "vf",
             "Campionato": "nome", "Link casa": "link_casa", "Link fuori": "link_fuori"}
    for i, p in enumerate(nuove):
        r = ultima + 1 + i
        for c in range(1, ncol + 1):
            modello, cella = ws.cell(2, c), ws.cell(r, c)
            cella._style = copy.copy(modello._style)
            if isinstance(modello.value, str) and modello.value.startswith("="):
                cella.value = Translator(modello.value, origin=modello.coordinate).translate_formula(cella.coordinate)
        ws.cell(r, 1).value = dt.datetime.combine(p["data"], dt.time())
        if "Classifica del" in t and p.get("cl_del"):
            ws.cell(r, t["Classifica del"]).value = dt.datetime.combine(p["cl_del"], dt.time())
            ws.cell(r, t["Classifica del"]).number_format = "dd/mm/yyyy"
        for testata, k in campi.items():
            if testata in t and p.get(k) is not None:
                ws.cell(r, t[testata]).value = p[k]
        if "Metodi" in t:
            lm = metodi(p["vc"] + p["pf"], p["nc"] + p["nf"], p["pc"] + p["vf"])
            ws.cell(r, t["Metodi"]).value = testo_metodi(lm) if lm else None
    ws.auto_filter.ref = f"A1:{get_column_letter(ncol)}{ultima + len(nuove)}"
    try:
        wb.save(percorso)
    except PermissionError:
        print(f"  {os.path.basename(percorso)}: chiudi il file in Excel, le partite nuove verranno aggiunte al prossimo giro")
        return 0
    return len(nuove)


def crea_archivio(cartella, cartella_archivio=None):
    """Riunisce tutti i file settimanali in DC_Tecnica_Archivio.xlsx (solo partite gia' in calendario fino a oggi).
    Se una partita compare in piu' file vale il pronostico piu' recente, cioe' con la classifica piu' aggiornata."""
    oggi = dt.date.today()
    partite = {}
    rinviate = set()
    for f in file_settimanali(cartella):
        for p in leggi_file_settimanale(f):
            if p["data"] > oggi:
                continue
            if risultato_manuale(cartella, p["data"], p["casa"], p["fuori"]) == RINVIATA:
                rinviate.add((p["data"], p["casa"], p["fuori"]))
                continue
            chiave = (p["link_casa"], p["link_fuori"])
            vecchie = partite.setdefault(chiave, [])
            for i, v in enumerate(vecchie):
                if abs((v["data"] - p["data"]).days) <= 10:
                    if p["gc"] is None and v["gc"] is not None:
                        p.update(gc=v["gc"], gf=v["gf"])
                    if not p.get("esito") and v.get("esito"):
                        p["esito"] = v["esito"]
                    vecchie[i] = p
                    break
            else:
                vecchie.append(p)
    righe = sorted((p for v in partite.values() for p in v), key=lambda p: (p["data"], p["codice"], p["casa"]))
    if rinviate:
        print(f"Partite rinviate tolte dall'archivio (risultati_manuali.csv): {len(rinviate)}")
    percorso = os.path.join(cartella_archivio or cartella, "DC_Tecnica_Archivio.xlsx")
    try:
        wb = xlsxwriter.Workbook(percorso)
        scrivi_foglio_partite(wb, righe, "Archivio", archivio=True)
        wb.close()
    except (PermissionError, xlsxwriter.exceptions.FileCreateError):
        print("  Archivio non aggiornato: chiudi DC_Tecnica_Archivio.xlsx in Excel e rilancia")
        return righe
    print(f"Archivio aggiornato: {len(righe)} partite, {sum(p['gc'] is not None or bool(p.get('esito')) for p in righe)} con risultato ->", percorso)
    return righe


def file_settimanali(cartella):
    return sorted(f for f in glob.glob(os.path.join(cartella, "DC_Tecnica_*.xlsx"))
                  if re.fullmatch(r"DC_Tecnica_\d{4}-\d\d-\d\d\.xlsx", os.path.basename(f)))


NAZIONI = ["Albania", "Andorra", "Armenia", "Austria", "Azerbaijan", "Belarus", "Belgium", "Bosnia-Herzegovina",
           "Bulgaria", "Croatia", "Cyprus", "Czech Republic", "Denmark", "England", "Estonia", "Faroe Islands", "Färöer",
           "Finland", "France", "Georgia", "Germany", "Gibraltar", "Greece", "Hungary", "Iceland", "Ireland", "Israel",
           "Italy", "Kazakhstan", "Kosovo", "Latvia", "Lithuania", "Luxembourg", "Malta", "Moldova", "Montenegro",
           "Netherlands", "North Macedonia", "Macedonia", "Northern Ireland", "Norway", "Poland", "Portugal", "Romania",
           "Russia", "San Marino", "Scotland", "Serbia", "Slovakia", "Slovenia", "Spain", "Sweden", "Switzerland",
           "Turkey", "Ukraine", "Wales"]


def nazione(campionato):
    nome = campionato or ""
    for n in sorted(NAZIONI, key=len, reverse=True):
        if nome == n or nome.startswith(n + " "):
            return n
    return nome.split(" ")[0] if nome else ""


def riga_web(p):
    """Una partita nel formato compatto letto dalla pagina web."""
    s1, sx, s2 = p["vc"] + p["pf"], p["nc"] + p["nf"], p["pc"] + p["vf"]
    pron = pronostico(s1, sx, s2)
    q1, qx, q2 = p.get("q1"), p.get("qx"), p.get("q2")
    qdc = None
    if q1 and qx and q2 and pron != "No Bet":
        a, b = {"1X": (q1, qx), "12": (q1, q2), "X2": (qx, q2)}[pron]
        qdc = round(a * b / (a + b), 2)
    gc, gf, esito = p.get("gc"), p.get("gf"), p.get("esito")
    presa = None
    if pron != "No Bet":
        if gc is not None and gf is not None:
            presa = int((pron == "1X" and gc >= gf) or (pron == "12" and gc != gf) or (pron == "X2" and gc <= gf))
        elif esito:
            presa = int(str(esito) in pron)
    return dict(d=p["data"].isoformat(), lg=p["codice"], c=p["nome"], n=nazione(p["nome"]), h=p["casa"], a=p["fuori"],
                s=[s1, sx, s2], p=pron, q=[q1, qx, q2], qdc=qdc, gc=gc, gf=gf, e=str(esito) if esito else None,
                ok=presa, m=metodi(s1, sx, s2), o=p.get("ora"), cl=p["cl_del"].isoformat() if p.get("cl_del") else None)


def ora_da_pagina(h, data, casa, fuori):
    """Orario (ora italiana) della partita casa-fuori del giorno data, dalla pagina di una squadra.
    La pagina riporta solo la prossima partita della squadra: se e' un'altra, restituisce None."""
    for nome, inizio in re.findall(r'"name":\s*"([^"]*)".{0,300}?"startDate":\s*"([^"]+)"', h, flags=re.S):
        m = re.match(r"(\d{4})-(\d\d)-(\d\d)T(\d\d):(\d\d)(?::\d\d)?([+-])(\d\d):?(\d\d)", inizio)
        if not m:
            continue
        a, me, g, hh, mm, segno, oh, om = m.groups()
        tz = dt.timezone((1 if segno == "+" else -1) * dt.timedelta(hours=int(oh), minutes=int(om)))
        quando = dt.datetime(int(a), int(me), int(g), int(hh), int(mm), tzinfo=tz)
        try:
            from zoneinfo import ZoneInfo
            quando = quando.astimezone(ZoneInfo("Europe/Rome"))
        except Exception:
            pass
        nome = html.unescape(nome).lower()
        if abs((quando.date() - data).days) <= 1 and str(casa).lower() in nome and str(fuori).lower() in nome:
            return quando.strftime("%H:%M")
    return None


def orari_partite(cartella, partite, giorni=3):
    """Aggiunge p["ora"] alle partite. Gli orari si prendono dalle pagine delle squadre per le partite
    dei prossimi giorni e si salvano in orari.json, cosi' ogni partita si cerca una volta sola."""
    import json
    percorso = os.path.join(cartella, "orari.json")
    try:
        with open(percorso, encoding="utf-8") as f:
            cache = json.load(f)
    except (OSError, ValueError):
        cache = {}
    oggi = dt.date.today()
    chiave = lambda p: f'{p["data"].isoformat()}|{p.get("link_casa")}|{p.get("link_fuori")}'
    cercate = trovate = 0
    for p in partite:
        if not p.get("link_casa") or not p.get("link_fuori"):
            p.setdefault("ora", None)
            continue
        k = chiave(p)
        v = cache.get(k)
        da_cercare = (v is None or (v.startswith("?") and v[1:] < oggi.isoformat()))
        if da_cercare and p.get("link_casa") and 0 <= (p["data"] - oggi).days < giorni:
            cercate += 1
            ora = None
            for link in (p.get("link_casa"), p.get("link_fuori")):
                if link and not ora:
                    ora = ora_da_pagina(scarica(link), p["data"], p["casa"], p["fuori"])
            cache[k] = ora or "?" + oggi.isoformat()
            trovate += bool(ora)
        v = cache.get(k)
        p["ora"] = v if v and not v.startswith("?") else None
    limite = (oggi - dt.timedelta(days=40)).isoformat()
    cache = {k: v for k, v in cache.items() if k[:10] >= limite}
    with open(percorso, "w", encoding="utf-8") as f:
        json.dump(cache, f, ensure_ascii=False, indent=0, sort_keys=True)
    if cercate:
        print(f"Orari: cercate {cercate} partite, trovati {trovate}")


def esporta_web(cartella, cartella_web, righe_archivio):
    """Scrive la pagina web: index.html, dati.js (partite e archivio) e le copie degli Excel da scaricare."""
    import json
    import shutil
    oggi = dt.date.today()
    giornalieri = file_settimanali(cartella)
    pronostici = []
    if giornalieri:
        partite = [p for p in leggi_file_settimanale(giornalieri[-1]) if p["data"] >= oggi]
        try:
            orari_partite(cartella, partite + list(righe_archivio))
        except Exception as e:  # l'orario e' un di piu': non deve mai fermare l'aggiornamento
            print("Orari non disponibili:", e)
        pronostici = [riga_web(p) for p in partite]
        pronostici.sort(key=lambda r: (r["d"], r["o"] or "99", r["lg"], r["h"]))
    try:
        from zoneinfo import ZoneInfo
        adesso = dt.datetime.now(ZoneInfo("Europe/Rome"))
    except Exception:
        adesso = dt.datetime.now()
    os.makedirs(os.path.join(cartella_web, "excel"), exist_ok=True)
    excel = []
    for f in glob.glob(os.path.join(cartella_web, "excel", "*.xlsx")):
        os.remove(f)
    for f in ([giornalieri[-1]] if giornalieri else []) + [os.path.join(cartella, "DC_Tecnica_Archivio.xlsx")]:
        if os.path.exists(f):
            shutil.copy2(f, os.path.join(cartella_web, "excel", os.path.basename(f)))
            excel.append("excel/" + os.path.basename(f))
    dati = dict(aggiornato=adesso.strftime("%d/%m/%Y %H:%M"), oggi=oggi.isoformat(), excel=excel,
                metodi={m: dict(regola=regola, storico=METODI_STORICO[m]) for m, (regola, _) in METODI.items()},
                pronostici=pronostici, archivio=[riga_web(p) for p in righe_archivio])
    with open(os.path.join(cartella_web, "dati.js"), "w", encoding="utf-8") as f:
        f.write("window.DATI = ")
        json.dump(dati, f, ensure_ascii=False, separators=(",", ":"))
        f.write(";\n")
    modello = os.path.join(os.path.dirname(os.path.abspath(__file__)), "pagina_web.html")
    if os.path.exists(modello):
        shutil.copy2(modello, os.path.join(cartella_web, "index.html"))
    print(f"Pagina web aggiornata: {len(pronostici)} pronostici, {len(dati['archivio'])} partite in archivio ->",
          os.path.join(cartella_web, "index.html"))
    try:
        invia_messaggi(cartella, pronostici, adesso)
    except Exception as e:  # il messaggio e' un di piu': non deve mai fermare l'aggiornamento
        print("Messaggio: invio non riuscito:", e)


# ---- Messaggio del mattino con le partite del giorno (Telegram e/o WhatsApp) ----
# Si attiva mettendo nei secret di GitHub:
#   Telegram:          TELEGRAM_TOKEN (dal BotFather) e TELEGRAM_CHAT_ID
#   WhatsApp (CallMeBot): CALLMEBOT_PHONE e CALLMEBOT_APIKEY
# Senza secret il messaggio semplicemente non parte.
MSG_QUOTA_MIN, MSG_QUOTA_MAX = 1.50, 1.90   # fascia di quota DC
MSG_MAX_PARTITE = 4                          # partite al massimo nel messaggio
MSG_DALLE_ORE = 7                            # il messaggio parte al primo giro dopo quest'ora
MSG_PAGINA = "https://stekal71-dev.github.io/dc-tecnica/"


def scegli_partite_messaggio(pronostici, adesso):
    """Partite di oggi non ancora iniziate con quota DC nella fascia; se sono troppe,
    tiene quelle con la quota DC piu' bassa (le piu' probabili). Ordinate per orario."""
    oggi, ora = adesso.date().isoformat(), adesso.strftime("%H:%M")
    scelte = [r for r in pronostici if r["d"] == oggi and r["p"] != "No Bet" and r["qdc"]
              and MSG_QUOTA_MIN - 1e-9 <= r["qdc"] <= MSG_QUOTA_MAX + 1e-9 and (r["o"] or "99") > ora]
    scelte = sorted(scelte, key=lambda r: r["qdc"])[:MSG_MAX_PARTITE]
    return sorted(scelte, key=lambda r: (r["o"] or "99", r["lg"], r["h"]))


def testo_messaggio(scelte, adesso, grassetto=lambda t: f"*{t}*"):
    virgola = lambda v: f"{v:.2f}".replace(".", ",")
    righe = [grassetto(f"DC Tecnica - {adesso:%d/%m}"), f"Quota DC {virgola(MSG_QUOTA_MIN)}-{virgola(MSG_QUOTA_MAX)}", ""]
    if not scelte:
        righe += ["Oggi nessuna partita in questa fascia.", ""]
    for r in scelte:
        righe += [f"{r['o'] or 'ora ?'} - {r['c']}", f"{r['h']} - {r['a']}", f"{grassetto(r['p'])} a {virgola(r['qdc'])}", ""]
    righe.append(MSG_PAGINA)
    return "\n".join(righe)


def manda_telegram(scelte, adesso):
    token, chat = os.environ.get("TELEGRAM_TOKEN", "").strip(), os.environ.get("TELEGRAM_CHAT_ID", "").strip()
    if not token or not chat:
        return None
    esc = lambda t: html.escape(str(t), quote=False)
    testo = testo_messaggio([{k: esc(v) if isinstance(v, str) else v for k, v in r.items()} for r in scelte],
                            adesso, grassetto=lambda t: f"<b>{t}</b>")
    r = requests.post(f"https://api.telegram.org/bot{token}/sendMessage", timeout=60,
                      data=dict(chat_id=chat, text=testo, parse_mode="HTML", disable_web_page_preview="true"))
    if r.status_code == 200 and r.json().get("ok"):
        return True, ""
    try:
        motivo = r.json().get("description", "")
    except ValueError:
        motivo = r.text[:200]
    return False, f"{r.status_code} {motivo}"


def manda_whatsapp(scelte, adesso):
    telefono, chiave = os.environ.get("CALLMEBOT_PHONE", "").strip(), os.environ.get("CALLMEBOT_APIKEY", "").strip()
    if not telefono or not chiave:
        return None
    r = requests.get("https://api.callmebot.com/whatsapp.php", timeout=60,
                     params=dict(phone=telefono, text=testo_messaggio(scelte, adesso), apikey=chiave))
    risposta = " ".join(re.sub(r"<[^>]+>", " ", r.text).split())
    if r.status_code == 200 and re.search(r"queued|sent", risposta, re.I):
        return True, ""
    return False, f"{r.status_code} {risposta[:200]}"


def invia_messaggi(cartella, pronostici, adesso):
    import json
    percorso = os.path.join(cartella, "messaggi_inviati.json")
    try:
        with open(percorso, encoding="utf-8") as f:
            inviati = json.load(f)
    except (OSError, ValueError):
        inviati = {}
    oggi = adesso.date().isoformat()
    scelte = None
    for nome, manda in (("Telegram", manda_telegram), ("WhatsApp", manda_whatsapp)):
        if inviati.get(nome) == oggi:
            print(f"{nome}: messaggio di oggi gia' inviato")
            continue
        if adesso.hour < MSG_DALLE_ORE:
            continue
        if scelte is None:
            scelte = scegli_partite_messaggio(pronostici, adesso)
        esito = manda(scelte, adesso)
        if esito is None:
            print(f"{nome}: non impostato (facoltativo)")
        elif esito[0]:
            inviati[nome] = oggi
            print(f"{nome}: messaggio inviato con {len(scelte)} partite")
        else:
            print(f"{nome}: invio non riuscito, risposta:", esito[1])
    with open(percorso, "w", encoding="utf-8") as f:
        json.dump(inviati, f)


_foto = {}  # data -> {link o (lega, nome): ((vc, nc, pc), (vf, nf, pf))}


def foto_da_file(percorso):
    import openpyxl
    out = {}
    wb = openpyxl.load_workbook(percorso, read_only=True)
    if "Classifiche" in wb.sheetnames:
        for r in wb["Classifiche"].iter_rows(min_row=2, values_only=True):
            if r[0] is None or None in r[3:11]:
                continue
            v = (tuple(r[4:7]), tuple(r[8:11]))
            out[(r[0], r[2])] = v
            if len(r) > 11 and r[11]:
                out[r[11]] = v
    wb.close()
    return out


def foto_da_leghe(leghe):
    out = {}
    for codice, _, cl, _ in leghe:
        for sq in cl.values():
            v = (sq["casa"][1:], sq["fuori"][1:])
            out[(codice, sq["nome"])] = v
            out[sq["link"]] = v
    return out


def fotografie(cartella, data):
    """Classifiche salvate nei file dei giorni vicini alla partita, in ordine di data."""
    out = []
    for f in file_settimanali(cartella):
        d = dt.datetime.strptime(os.path.basename(f)[11:21], "%Y-%m-%d").date()
        if abs((d - data).days) <= 15:
            if d not in _foto:
                _foto[d] = foto_da_file(f)
            out.append((d, _foto[d]))
    if "adesso" in _foto:
        out.append((dt.date.today() + dt.timedelta(days=1), _foto["adesso"]))
    return out


def esito_da_classifica(cartella, data, lega, casa, fuori, link_casa, link_fuori):
    """Confronta la classifica prima e dopo la partita: se la squadra di casa ha una partita in casa in piu'
    e l'ospite una in trasferta in piu', con esiti che combaciano, quello e' il risultato (1, X o 2)."""
    prima = None
    for d, foto in fotografie(cartella, data):
        h = foto.get(link_casa) or foto.get((lega, casa))
        a = foto.get(link_fuori) or foto.get((lega, fuori))
        if h is None or a is None:
            continue
        ora = (tuple(h[0]), tuple(a[1]))
        if d < data:  # solo classifiche salvate prima del giorno della partita
            prima = ora
            continue
        if prima is None:
            return None
        if ora == prima:
            continue
        dh = tuple(x - y for x, y in zip(ora[0], prima[0]))
        da = tuple(x - y for x, y in zip(ora[1], prima[1]))
        for segno, vh, va in (("1", (1, 0, 0), (0, 0, 1)), ("X", (0, 1, 0), (0, 1, 0)), ("2", (0, 0, 1), (1, 0, 0))):
            if dh == vh and da == va:
                return segno
        return None  # variazione non interpretabile con certezza
    return None


_pagine = {}


def risultati_squadra(link):
    """Partite giocate da una squadra -> lista di (data, in_casa, id_avversario, gc, gf)"""
    if link not in _pagine:
        h = scarica(link)
        out = []
        for riga in re.findall(r"<tr.*?</tr>", h, flags=re.S):
            m = re.search(r"<td>(\d\d)\.(\d\d)\.(\d\d)<div.*?</td><td>(.*?)</td>.*<td>(\d+):(\d+)</td></tr>",
                          riga, flags=re.S)
            if not m:
                continue
            avv = re.search(r'<a href="/[^/]+/(\d+)/"', m.group(4))
            if not avv:
                continue
            in_casa = not m.group(4).lstrip().startswith("<a")
            data = dt.date(2000 + int(m.group(3)), int(m.group(2)), int(m.group(1)))
            g1, g2 = int(m.group(5)), int(m.group(6))
            out.append((data, in_casa, avv.group(1), g1, g2))
        _pagine[link] = out
    return _pagine[link]


def cerca_risultato(data, link_casa, link_fuori):
    id_casa, id_fuori = link_casa.strip("/").split("/")[-1], link_fuori.strip("/").split("/")[-1]
    for link, in_casa, avv in ((link_casa, True, id_fuori), (link_fuori, False, id_casa)):
        for d, c, a, g1, g2 in risultati_squadra(link):
            if c == in_casa and a == avv and abs((d - data).days) <= 3:
                return g1, g2
    return None


# ---------- API-Football (facoltativa): punteggi che soccer-rating non pubblica
API_HOST = "https://v3.football.api-sports.io"
API_MAX_CHIAMATE = 12  # per giro; il piano gratuito ne consente 100 al giorno e 10 al minuto
_api = dict(chiamate=0, giorni={}, avviso=False)
PAROLE_VUOTE = {"fc", "cf", "sc", "ac", "afc", "cd", "ud", "sd", "fk", "sk", "nk", "bk", "if", "ik", "ks", "sv", "vfl", "vfb",
                "tsg", "us", "as", "ss", "ssc", "calcio", "club", "de", "la", "the", "and", "1", "fsv", "rcd", "rc", "ca", "cs",
                "sporting", "real", "athletic", "atletico", "ksc", "kaa", "krc", "kv", "rsc", "osc", "ogc", "aj", "sa", "spa", "tc", "se", "rfc", "afc", "rkav", "vv", "hhc", "sfc"}
SINONIMI = {"utd": "united", "man": "manchester", "wolves": "wolverhampton", "spurs": "tottenham", "nottm": "nottingham",
            "cp": "lisboa", "lisbon": "lisboa", "lissabon": "lisboa", "pafos": "paphos", "bucuresti": "bukarest",
            "munich": "munchen", "milan": "mailand", "rom": "roma", "seresien": "seraing", "tirol": "wattens", "maiou": "may"}
GIOVANILI = re.compile(r"\b(u\d\d|w|women|femenino|feminin|frauen|ii|iii|b|reserves?|youth|jong)\b", re.I)


def chiave_api():
    k = os.environ.get("API_FOOTBALL_KEY", "").strip()
    if not k:
        f = os.path.join(os.path.dirname(os.path.abspath(__file__)), "api_football_key.txt")
        if os.path.exists(f):
            with open(f, encoding="utf-8") as fh:
                k = fh.read().strip()
    return k


def parole(nome):
    import unicodedata
    t = unicodedata.normalize("NFKD", str(nome)).encode("ascii", "ignore").decode().lower()
    t = re.sub(r"[^a-z0-9 ]+", " ", t)
    tutte = [SINONIMI.get(x, x) for x in t.split()]
    w = [x for x in tutte if x not in PAROLE_VUOTE]
    return w or tutte


def somiglianza(a, b):
    """0..1: quanto due nomi di squadra si somigliano (es. 'Juventus Torino' / 'Juventus' -> 1)."""
    from difflib import SequenceMatcher
    A, B = parole(a), parole(b)
    if not A or not B:
        return 0.0
    for x, y in ((A, B), (B, A)):  # sigle: QPR = Queens Park Rangers
        if len(x) == 1 and 2 <= len(x[0]) <= 4 and len(y) == len(x[0]) and "".join(z[0] for z in y) == x[0]:
            return 1.0
    if len(A) > len(B):
        A, B = B, A
    return sum(max(SequenceMatcher(None, x, y).ratio() for y in B) for x in A) / len(A)


def partite_api(cartella, data):
    """Partite finite del giorno data secondo API-Football (con cache su disco), o None."""
    import json
    if data in _api["giorni"]:
        return _api["giorni"][data]
    chiave = chiave_api()
    if not chiave:
        return None
    cache_dir = os.path.join(cartella, "apifootball")
    f = os.path.join(cache_dir, f"{data.isoformat()}.json")
    adesso = dt.datetime.now()
    dati = None
    if os.path.exists(f):
        with open(f, encoding="utf-8") as fh:
            dati = json.load(fh)
        scaricato = dt.datetime.fromisoformat(dati.get("scaricato", "2000-01-01T00:00:00"))
        # rifaccio la richiesta solo se la cache e' stata presa prima della fine della giornata (e non piu' di 1 volta ogni 3 ore)
        completo = scaricato.date() > data + dt.timedelta(days=1)
        if not completo and adesso - scaricato > dt.timedelta(hours=3) and (dt.date.today() - data).days <= 7:
            dati = None
    if dati is None:
        if _api["chiamate"] >= API_MAX_CHIAMATE:
            return None
        if _api["chiamate"]:
            time.sleep(7)  # piano gratuito: massimo 10 richieste al minuto
        _api["chiamate"] += 1
        try:
            r = requests.get(API_HOST + "/fixtures", params=dict(date=data.isoformat(), timezone="Europe/Rome"),
                             headers={"x-apisports-key": chiave}, timeout=40)
            j = r.json()
        except (requests.RequestException, ValueError) as e:
            print("  API-Football non raggiungibile:", e)
            _api["giorni"][data] = None
            return None
        err = j.get("errors")
        if err:
            if not _api["avviso"]:
                print("  API-Football ha risposto con un errore:", err)
                _api["avviso"] = True
            _api["giorni"][data] = None
            return None
        partite = []
        for x in j.get("response", []):
            stato = x["fixture"]["status"]["short"]
            if stato in ("PST", "CANC"):  # rinviata o annullata
                partite.append(dict(casa=x["teams"]["home"]["name"], fuori=x["teams"]["away"]["name"],
                                    paese=x["league"].get("country"), lega=x["league"].get("name"),
                                    gc=None, gf=None, htc=None, htf=None, stato=stato))
                continue
            if stato not in ("FT", "AET", "PEN"):
                continue
            ft, ht = x["score"].get("fulltime") or {}, x["score"].get("halftime") or {}
            if ft.get("home") is None:
                continue
            partite.append(dict(casa=x["teams"]["home"]["name"], fuori=x["teams"]["away"]["name"],
                                paese=x["league"].get("country"), lega=x["league"].get("name"),
                                gc=ft["home"], gf=ft["away"], htc=ht.get("home"), htf=ht.get("away")))
        dati = dict(scaricato=adesso.isoformat(timespec="seconds"), partite=partite)
        os.makedirs(cache_dir, exist_ok=True)
        with open(f, "w", encoding="utf-8") as fh:
            json.dump(dati, fh, ensure_ascii=False, indent=0)
    _api["giorni"][data] = dati["partite"]
    return dati["partite"]


def risultato_api(cartella, data, casa, fuori, campionato):
    """(gc, gf, htc, htf) da API-Football, cercando la partita con i nomi piu' simili; None se incerto;
    RINVIATA se API-Football la da' rinviata o annullata in quella data."""
    paese = nazione(campionato).lower()
    migliore, secondo = None, 0.0
    for d in (data, data - dt.timedelta(days=1), data + dt.timedelta(days=1)):
        if d > dt.date.today():
            continue
        for x in partite_api(cartella, d) or []:
            if (GIOVANILI.search(x["casa"] + " " + x["fuori"]) and not GIOVANILI.search(f"{casa} {fuori}")) or \
                    (GIOVANILI.search(f"{casa} {fuori}") and not GIOVANILI.search(x["casa"] + " " + x["fuori"])):
                continue  # giovanili, femminili e squadre B solo con squadre dello stesso tipo
            sc, sf = somiglianza(casa, x["casa"]), somiglianza(fuori, x["fuori"])
            if sc < 0.75 or sf < 0.75:
                continue
            punti = sc + sf + (0.15 if paese and paese in str(x["paese"]).lower().replace("-", " ") else 0) - (0.1 if d != data else 0)
            if not migliore or punti > migliore[0]:
                secondo = migliore[0] if migliore else secondo
                migliore = (punti, x)
            elif punti > secondo:
                secondo = punti
        if migliore and migliore[0] >= 1.6:
            break
    if not migliore or migliore[0] < 1.6 or migliore[0] - secondo < 0.2:
        return None
    x = migliore[1]
    if x.get("stato") in ("PST", "CANC"):
        return RINVIATA
    return x["gc"], x["gf"], x["htc"], x["htf"]


_manuali = {}  # cartella -> lista dei risultati scritti a mano; "usati" -> quanti applicati

MODELLO_MANUALI = """# RISULTATI SCRITTI A MANO
# Una riga per partita: data;squadra di casa;squadra in trasferta;gol casa;gol trasferta
# I nomi come compaiono sul sito DC Tecnica (basta che si somiglino). Esempio:
# 14/12/2026;Obolon Kiev;Epicentre Kamianets-Podilskyi;3;1
# Partita rinviata: al posto dei gol scrivere rinviata (esce dall'archivio e dai conti). Esempio:
# 12/12/2026;Zamora CF;Barakaldo CF;rinviata
# Le righe che iniziano con # non contano. Un risultato scritto qui ha la precedenza su quello del sito.
"""


def leggi_manuali(cartella):
    if cartella in _manuali:
        return _manuali[cartella]
    percorso = os.path.join(cartella, "risultati_manuali.csv")
    if not os.path.exists(percorso):
        with open(percorso, "w", encoding="utf-8") as f:
            f.write(MODELLO_MANUALI)
    righe = []
    with open(percorso, encoding="utf-8-sig") as f:
        for n, riga in enumerate(f, 1):
            riga = riga.strip()
            if not riga or riga.startswith("#"):
                continue
            pezzi = [x.strip() for x in re.split(r"[;\t]", riga)]
            try:
                g, m, a = re.split(r"[/.-]", pezzi[0])
                data = dt.date(int(a) + (2000 if int(a) < 100 else 0), int(m), int(g))
                if pezzi[3].lower().startswith(("rinv", "postp")) or pezzi[3].upper() == "R":
                    righe.append((data, pezzi[1], pezzi[2], RINVIATA, None))
                else:
                    righe.append((data, pezzi[1], pezzi[2], int(pezzi[3]), int(pezzi[4])))
            except (ValueError, IndexError):
                print(f"risultati_manuali.csv, riga {n} non valida (serve data;casa;fuori;gol;gol "
                      f"oppure data;casa;fuori;rinviata): {riga}")
    _manuali[cartella] = righe
    return righe


RINVIATA = "rinviata"


def risultato_manuale(cartella, data, casa, fuori):
    """(gol casa, gol fuori) scritti a mano, RINVIATA, oppure None."""
    for d, c, f, gc, gf in leggi_manuali(cartella):
        if d == data and somiglianza(str(casa), c) >= 0.8 and somiglianza(str(fuori), f) >= 0.8:
            return RINVIATA if gc == RINVIATA else (gc, gf)
    return None


def segna_rinviata(cartella, data, casa, fuori):
    """Aggiunge la partita a risultati_manuali.csv come rinviata (se la riga e' sbagliata basta cancellarla)."""
    leggi_manuali(cartella)  # crea il file se manca
    with open(os.path.join(cartella, "risultati_manuali.csv"), "a", encoding="utf-8") as f:
        f.write(f"{data:%d/%m/%Y};{casa};{fuori};rinviata;(automatico: API-Football)\n")
    _manuali.pop(cartella, None)
    _manuali["rinviate"] = _manuali.get("rinviate", 0) + 1
    print(f"  Rinviata secondo API-Football: {data:%d/%m/%Y} {casa} - {fuori}")


def aggiorna_risultati(percorso):
    """Scrive GC/GF nelle partite gia' giocate; dove il sito non ha il punteggio, ricava 1/X/2 dalla classifica."""
    import copy
    import openpyxl
    from openpyxl.utils import get_column_letter
    cartella = os.path.dirname(os.path.abspath(percorso))
    wb = openpyxl.load_workbook(percorso)
    if "Quick Bet" not in wb.sheetnames:
        return 0, 0, 0
    ws = wb["Quick Bet"]
    testate = {ws.cell(1, c).value: c for c in range(1, ws.max_column + 1)}
    c_lc, c_lf = testate.get("Link casa"), testate.get("Link fuori")
    if not c_lc or not c_lf:
        print(f"  {os.path.basename(percorso)}: file senza colonne dei link, saltato")
        return 0, 0, 0
    c_es = testate.get("Esito da classifica")
    oggi = dt.date.today()
    trovati = da_classifica = mancanti = 0
    for r in range(2, ws.max_row + 1):
        data, lc, lf = ws.cell(r, 1).value, ws.cell(r, c_lc).value, ws.cell(r, c_lf).value
        if not isinstance(data, dt.datetime) or not lc or not lf:
            continue
        man = risultato_manuale(cartella, data.date(), ws.cell(r, 3).value, ws.cell(r, 4).value)
        if man == RINVIATA:
            continue
        if man and (ws.cell(r, 5).value, ws.cell(r, 6).value) != man:
            ws.cell(r, 5).value, ws.cell(r, 6).value = man
            trovati += 1
            _manuali["usati"] = _manuali.get("usati", 0) + 1
            continue
        if data.date() > oggi or ws.cell(r, 5).value is not None:
            continue
        ris = cerca_risultato(data.date(), lc, lf)
        if ris:
            ws.cell(r, 5).value, ws.cell(r, 6).value = ris
            trovati += 1
            continue
        if chiave_api() and (data.date() < oggi or (data.date() == oggi and dt.datetime.now().hour >= 20)):
            try:
                ris = risultato_api(cartella, data.date(), ws.cell(r, 3).value, ws.cell(r, 4).value,
                                    ws.cell(r, testate["Campionato"]).value if "Campionato" in testate else "")
            except Exception as e:  # l'API e' un di piu': non deve mai fermare l'aggiornamento
                print("  API-Football:", e)
                ris = None
            if ris == RINVIATA:
                segna_rinviata(cartella, data.date(), ws.cell(r, 3).value, ws.cell(r, 4).value)
                continue
            if ris:
                ws.cell(r, 5).value, ws.cell(r, 6).value = ris[0], ris[1]
                if ris[2] is not None:
                    ws.cell(r, 7).value, ws.cell(r, 8).value = ris[2], ris[3]
                trovati += 1
                _api["trovati"] = _api.get("trovati", 0) + 1
                continue
        if c_es and ws.cell(r, c_es).value:
            continue
        segno = esito_da_classifica(cartella, data.date(), ws.cell(r, 2).value, ws.cell(r, 3).value,
                                    ws.cell(r, 4).value, lc, lf)
        if not segno:
            mancanti += 1
            continue
        if not c_es:  # file creato da una versione precedente: aggiungo la colonna
            c_es = ws.max_column + 1
            ws.cell(1, c_es).value = "Esito da classifica"
            ws.cell(1, c_es)._style = copy.copy(ws.cell(1, 1)._style)
            ws.column_dimensions[get_column_letter(c_es)].width = 13
        ws.cell(r, c_es).value = segno
        ws.cell(r, c_es).alignment = copy.copy(ws.cell(r, 2).alignment)
        ws.cell(r, 17).value = formula_spoglio(r, get_column_letter(c_es))
        da_classifica += 1
    if trovati or da_classifica:
        try:
            wb.save(percorso)
        except PermissionError:
            print(f"  {os.path.basename(percorso)}: chiudi il file in Excel e rilancia")
            return 0, 0, mancanti
    return trovati, da_classifica, mancanti


def opzione(nome):
    """Valore di un'opzione da riga di comando, es. --dati data"""
    if nome in sys.argv:
        k = sys.argv.index(nome)
        if k + 1 < len(sys.argv):
            return os.path.abspath(sys.argv[k + 1])
    return None


if __name__ == "__main__":
    # Opzioni:  --dati CARTELLA  (dove stanno gli Excel; di default la cartella del programma)
    #           --web CARTELLA   (crea anche la pagina web in quella cartella)
    cartella = opzione("--dati") or os.path.dirname(os.path.abspath(__file__))
    cartella_web = opzione("--web")
    os.makedirs(cartella, exist_ok=True)
    _abbinate["cartella"] = cartella
    if len(sys.argv) > 2 and sys.argv[1] == "risultati":
        for f in sys.argv[2:]:
            print(f, "-> risultati inseriti / non ancora disponibili:", aggiorna_risultati(f))
        sys.exit()
    uscita = os.path.join(cartella, f"DC_Tecnica_{dt.date.today():%Y-%m-%d}.xlsx")
    print("Scarico classifiche e partite...")
    leghe = raccogli()
    _foto["adesso"] = foto_da_leghe(leghe)
    righe_ora, _ = costruisci_righe(leghe)
    if not righe_ora:
        print("\nIl sito non ha risposto (nessuna partita scaricata): file del giorno non toccato, riprovo al prossimo giro.")
    elif os.path.exists(uscita) and leggi_file_settimanale(uscita):
        n = aggiungi_partite(uscita, leghe)
        print(f"\nIl file di oggi esiste gia': {n} partite nuove aggiunte in fondo ->", uscita)
    else:
        try:
            ok, ko = scrivi_excel(leghe, uscita)
        except (PermissionError, xlsxwriter.exceptions.FileCreateError):
            print("\nChiudi il file di oggi in Excel: verra' completato al prossimo giro.")
        else:
            print(f"\nCampionati: {len(leghe)}  -  partite con pronostico: {ok}  -  scartate: {ko}")
            print("File creato:", uscita)
    print("Aggiorno i risultati...")
    for f in file_settimanali(cartella):
        t, c, m = aggiorna_risultati(f)
        print(f"  {os.path.basename(f)}: {t} punteggi inseriti, {c} esiti ricavati dalla classifica, "
              f"{m} non ancora disponibili")
    if _manuali.get("rinviate"):
        print(f"Partite rinviate trovate su API-Football: {_manuali['rinviate']} (scritte in risultati_manuali.csv)")
    if _manuali.get("usati"):
        print(f"Risultati scritti a mano: {_manuali['usati']} inseriti da risultati_manuali.csv")
    if chiave_api():
        print(f"API-Football: {_api['chiamate']} richieste, {_api.get('trovati', 0)} punteggi presi da li'")
    else:
        print("API-Football: chiave non impostata (facoltativa)")
    righe_archivio = crea_archivio(cartella)
    if cartella_web:
        esporta_web(cartella, cartella_web, righe_archivio)
