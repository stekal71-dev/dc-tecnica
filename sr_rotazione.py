"""
Classifica del momento (SOLO DA OSSERVARE).

Ogni mese cerca, tra migliaia di combinazioni (strategia, segno consigliato, range di quote SR,
giocare il consigliato o la X), le 20 che hanno reso di piu' negli ultimi 24 mesi, e registra
quanto rendono davvero nel mese dopo. Serve a vedere coi propri occhi la differenza tra
"quanto promette il passato" e "quanto mantiene il futuro".
"""
import json

import numpy as np
import pandas as pd

FINESTRA_MESI = 24
TOP = 20
MIN_TRAIN = 40
MIN_COMBO = 50
EDGES = [1.0, 1.5, 2.0, 2.5, 3.0, 3.5, 4.0, 5.0, 6.0, 8.0, 99]
XEDGES = [1.0, 3.0, 3.3, 3.6, 4.0, 5.0, 99]
CAMPI = ("own", "opp", "ox")


def leggi_storico(path):
    try:
        s = open(path, encoding="utf-8").read()
    except OSError:
        return []
    d = json.loads(s[s.index("{"):s.rindex("}") + 1])
    return [dict(zip(d["campi"], r)) for r in d["righe"]]


def _tabella(righe):
    df = pd.DataFrame(righe)
    for c in ("gh", "ga", "st", "pp", "qx"):
        df[c] = pd.to_numeric(df.get(c), errors="coerce")
    df = df[df.gh.notna() & df.pp.notna() & (df.st > 0) & df.p.isin(["1", "2"])].copy()
    sr = df.sr.apply(lambda x: (list(x) + [None] * 3)[:3] if isinstance(x, (list, tuple)) else [None] * 3)
    df["o1"] = pd.to_numeric(sr.str[0], errors="coerce")
    df["ox"] = pd.to_numeric(sr.str[1], errors="coerce")
    df["o2"] = pd.to_numeric(sr.str[2], errors="coerce")
    df["own"] = np.where(df.p == "1", df.o1, df.o2)
    df["opp"] = np.where(df.p == "1", df.o2, df.o1)
    df["m"] = pd.to_datetime(df.d).dt.to_period("M")
    df["r_pick"] = df.pp / df.st
    esito = np.where(df.gh > df.ga, "1", np.where(df.gh < df.ga, "2", "X"))
    df["r_x"] = np.where(df.qx.notna() & (df.qx > 1), np.where(esito == "X", df.qx - 1, -1.0), np.nan)
    return df.reset_index(drop=True)


def _maschere(df):
    out = {}
    strats = ["*"] + sorted(df.s.unique())
    for s_ in strats:
        ms = np.ones(len(df), bool) if s_ == "*" else (df.s == s_).values
        for p in ("1", "2"):
            mp = ms & (df.p == p).values
            if mp.sum() < MIN_COMBO:
                continue
            for campo in CAMPI:
                edges = XEDGES if campo == "ox" else EDGES
                v = df[campo].values
                for i, a in enumerate(edges):
                    for b in edges[i + 1:]:
                        m = mp & (v >= a) & (v < b)
                        if m.sum() >= MIN_COMBO:
                            out[(s_, p, campo, a, b)] = m
    return out


def _classifica(df, maschere, mese):
    mcode = df.m.values
    train = (mcode < mese) & (mcode >= mese - FINESTRA_MESI)
    cand = []
    for k, m in maschere.items():
        for gioco, col in (("pick", "r_pick"), ("X", "r_x")):
            rr = df[col].values
            mt = m & train & ~np.isnan(rr)
            n = int(mt.sum())
            if n >= MIN_TRAIN:
                cand.append((float(rr[mt].mean()), n, k, gioco))
    cand.sort(key=lambda x: -x[0])
    return cand[:TOP]


def _gioca(df, maschere, scelte, mese):
    test = df.m.values == mese
    giocate = {}
    for _, _, k, gioco in scelte:
        rr = df["r_pick" if gioco == "pick" else "r_x"].values
        for i in np.where(maschere[k] & test & ~np.isnan(rr))[0]:
            giocate[(int(i), gioco)] = float(rr[i])
    return len(giocate), sum(giocate.values())


def calcola(righe, oggi):
    """righe: partite (storico + GitHub) con i campi della pagina. oggi: 'YYYY-MM-DD'."""
    df = _tabella(righe)
    if df.empty:
        return None
    maschere = _maschere(df)
    corrente = pd.Period(oggi[:7], "M")
    storia = []
    mese = pd.Period("2021-01", "M")
    while mese <= corrente:
        scelte = _classifica(df, maschere, mese)
        if scelte:
            n, prof = _gioca(df, maschere, scelte, mese)
            storia.append({"mese": str(mese), "promesso": round(np.mean([c[0] for c in scelte]) * 100, 1),
                           "giocate": n, "profitto": round(prof, 2),
                           "reale": round(prof / n * 100, 1) if n else None, "in_corso": mese == corrente})
        mese += 1
    top = [{"s": k[0], "p": k[1], "campo": k[2], "a": k[3], "b": k[4], "gioco": g, "roi": round(r * 100, 1), "n": n}
           for r, n, k, g in _classifica(df, maschere, corrente)]
    chiuse = [x for x in storia if not x["in_corso"] and x["giocate"]]
    tot_g = sum(x["giocate"] for x in chiuse)
    tot_p = sum(x["profitto"] for x in chiuse)
    return {"mese": str(corrente), "finestra": FINESTRA_MESI, "top": top, "storia": storia,
            "totale": {"giocate": tot_g, "reale": round(tot_p / tot_g * 100, 1) if tot_g else None,
                       "promesso": round(np.mean([x["promesso"] for x in chiuse]), 1) if chiuse else None}}
