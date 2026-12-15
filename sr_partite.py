#!/usr/bin/env python3
"""
SR Partite - fa da solo quello che fa Tampermonkey, senza tenere acceso il computer.

A ogni giro:
  1. legge le partite da giocare di ogni strategia di soccer-rating (pagine pubbliche, senza login)
     e i risultati dallo storico "Last 250 Matches";
  2. cerca le quote 1X2 su BetRebels (finche' la partita non e' iniziata);
  3. per le partite che BetRebels non ha, prova API-Football (poche chiamate, la chiave e' condivisa con la DC Tecnica);
  4. manda al Google Sheet (stessa web app di Tampermonkey) le righe nuove o cambiate;
  5. con --web docs/sr scrive la pagina web (modello sr_pagina.html) con le partite e i segnali X.

Le righe hanno lo stesso formato e lo stesso codice (colonna S) di Tampermonkey:
la stessa partita non viene mai duplicata nel foglio.

Uso:  python sr_partite.py --strategie sr/strategie.txt --stato sr/stato.json
      python sr_partite.py ... --prova     (non manda niente al Google Sheet, stampa le righe)

Variabili d'ambiente (secret di GitHub):
  SR_GSHEET_URL      indirizzo della web app del Google Sheet (.../exec)
  API_FOOTBALL_KEY   chiave API-Football (facoltativa)
  SR_API_MAX         chiamate API-Football al massimo per giro (predefinito 4)
  SR_STAKE           puntata in euro per le colonne N, P, R (predefinito 250)
"""
import argparse
import datetime as dt
import html
import json
import math
import os
import re
import sys
import time
import unicodedata
from zoneinfo import ZoneInfo

import requests

TZ = ZoneInfo("Europe/Rome")
SR_BASE = "https://www.soccer-rating.com"
BR_API = "https://sb2frontend-altenar2.biahosted.com/api/widget/"
APIF_BASE = "https://v3.football.api-sports.io/"
BOOKMAKER = "Betrebels"
SOCCER_SPORT_ID = 66
KEEP_DAYS = 45
UA = {"User-Agent": "Mozilla/5.0 (X11; Linux x86_64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0 Safari/537.36"}

S = requests.Session()
S.headers.update(UA)


def now():
    return dt.datetime.now(TZ)


def iso_day(d):
    return d.strftime("%Y-%m-%d")


def it_day(iso):
    return "/".join(reversed(iso.split("-")))


def days_apart(a, b):
    return abs((dt.date.fromisoformat(a) - dt.date.fromisoformat(b)).days)


def trunc2(p):
    return math.floor(p * 100 + 1e-9) / 100


def num(s):
    try:
        return float(str(s).replace(",", "."))
    except (TypeError, ValueError):
        return None


def clean(s):
    return re.sub(r"\s+", " ", s or "").strip()


def get(url, params=None, headers=None, timeout=30):
    last = None
    for attempt in range(4):
        try:
            r = S.get(url, params=params, headers=headers, timeout=timeout)
            if r.status_code == 200:
                return r
            last = f"HTTP {r.status_code}"
        except requests.RequestException as e:
            last = str(e)
        time.sleep(2 + attempt * 3)
    raise RuntimeError(last)


# ---------------------------------------------------------------------------
# Nomi delle squadre: stessa normalizzazione di Tampermonkey (serve per lo stesso codice riga)
# ---------------------------------------------------------------------------
STOP = set("""fc fk il sc cf cd ac as ss afc ca club calcio sv if bk nk hnk sk ks ud sd rc rcd us asd ssd vfb vfl
tsv fsv spvgg kv krc rsc kaa sporting de del la el cs csm fcv ik ff aik gif osk jk pk cp sa sad esv and
athletic atletico deportivo the of""".split())
RESERVE = {"ii", "b", "u19", "u20", "u21", "u22", "u23", "reserves", "res", "futures", "jong", "primavera"}
WOMEN = {"w", "women", "femminile", "f", "ladies", "wfc", "fem", "feminino", "femenino", "frauen", "damen"}
YOUTH = {"u19", "u20", "u17", "u18"}


def tokens(name):
    s = unicodedata.normalize("NFD", name or "")
    s = re.sub("[̀-ͯ]", "", s)
    s = re.sub("[øØ]", "o", s).replace("ß", "ss")
    s = re.sub("[æÆ]", "ae", s).lower()
    s = re.sub(r"[^a-z0-9 ]+", " ", s)
    raw = [t for t in s.split() if t]
    flags = {"res": False, "women": False, "youth": False}
    toks = []
    for t in raw:
        if t in YOUTH:
            flags["youth"] = True
        if t in RESERVE:
            flags["res"] = True
            continue
        if t in WOMEN:
            flags["women"] = True
            continue
        if t in STOP or t.isdigit() or len(t) < 2:
            continue
        toks.append("united" if t == "utd" else t)
    if not toks:
        toks = [t for t in raw if len(t) > 1]
    return toks, flags


def lev(a, b):
    if a == b:
        return 0
    if not a or not b:
        return len(a) or len(b)
    prev = list(range(len(b) + 1))
    for i in range(1, len(a) + 1):
        cur = [i]
        for j in range(1, len(b) + 1):
            cur.append(min(prev[j] + 1, cur[j - 1] + 1, prev[j - 1] + (a[i - 1] != b[j - 1])))
        prev = cur
    return prev[-1]


def tok_eq(a, b):
    if a == b:
        return True
    m = min(len(a), len(b))
    if m >= 4 and (a.startswith(b) or b.startswith(a)):
        return True
    return m >= 5 and lev(a, b) <= (2 if m >= 8 else 1)


def team_score(a, b, flags=True):
    (A, fa), (B, fb) = tokens(a), tokens(b)
    if flags and fa != fb:
        return 0.0
    hit, used = 0, set()
    for x in A:
        for k, y in enumerate(B):
            if k not in used and tok_eq(x, y):
                used.add(k)
                hit += 1
                break
    denom = min(len(A), len(B)) or 1
    cover = hit / max(len(A), len(B) or 1)
    score = min(1, hit / denom) * 0.85 + cover * 0.15
    if hit < len(A) and hit < len(B):
        score *= 0.5
    return score


def same_kind(a, b):
    return tokens(a)[1] == tokens(b)[1]


def match_score(ph, pa, eh, ea, dd):
    h, a = team_score(ph, eh), team_score(pa, ea)
    if h >= 0.55 and a >= 0.55:
        return h + a - dd * 0.2
    if dd == 0 and max(h, a) >= 0.9 and same_kind(ph, eh) and same_kind(pa, ea):
        return max(h, a) + 0.3
    # stesso giorno, una squadra identica e l'altra con lo stesso nome ma scritta diversamente
    # (es. SR "FK Austria Wien II" = bookmaker "Young Violets FK Austria Wien")
    if dd == 0 and max(h, a) >= 0.9:
        altra = team_score(pa, ea, False) if h >= a else team_score(ph, eh, False)
        if altra >= 0.55:
            return max(h, a) + 0.2
    return -1


def search_terms(name):
    toks = [t for t in tokens(name)[0] if len(t) >= 3]
    return sorted(toks, key=len, reverse=True)[:2]  # sort stabile come in JavaScript


def teams_key(p):
    return " ".join(tokens(p["home"])[0]) + "|" + " ".join(tokens(p["away"])[0])


def match_key(p):
    return p["day"] + "|" + teams_key(p)


def hist_key(p, strategy):
    return strategy + "|" + match_key(p)


# ---------------------------------------------------------------------------
# soccer-rating: lettura delle pagine strategia / widget (HTML semplice, letto con espressioni regolari)
# ---------------------------------------------------------------------------
def cell_text(x):
    return clean(html.unescape(re.sub(r"<[^>]+>", " ", x)))


def tables(page):
    return re.findall(r"<table\b.*?</table>", page, flags=re.S | re.I)


def rows_of(table):
    out = []
    for tr in re.findall(r"<tr\b.*?</tr>", table, flags=re.S | re.I):
        cells = re.findall(r"<(t[dh])\b([^>]*)>(.*?)</t[dh]>", tr, flags=re.S | re.I)
        out.append([{"tag": t.lower(), "attrs": a, "html": c, "text": cell_text(c)} for t, a, c in cells])
    return out


def parse_date(s):
    m = re.search(r"\b(20\d\d)-(\d{1,2})-(\d{1,2})\b", s)   # pagine 4tips: 2026-12-13
    if m:
        try:
            return dt.date(int(m[1]), int(m[2]), int(m[3])).isoformat()
        except ValueError:
            return None
    m = re.search(r"(\d{1,2})/(\d{1,2})(?:/(\d{2,4}))?", s)
    if not m:
        return None
    d, mo = int(m[1]), int(m[2])
    t = now()
    if m[3]:
        y = 2000 + int(m[3]) if len(m[3]) == 2 else int(m[3])
    else:
        y = t.year
        if mo == 1 and t.month == 12:
            y += 1
        if mo == 12 and t.month == 1:
            y -= 1
    try:
        return dt.date(y, mo, d).isoformat()
    except ValueError:
        return None


ODD_RE = re.compile(r"^\d{1,3}\.\d{1,3}$")


def picks_table(page):
    for t in tables(page):
        rs = rows_of(t)
        if not rs:
            continue
        ths = [c["text"] for r in rs for c in r if c["tag"] == "th"]
        if "Betting Picks" in ths and "Matches" not in ths:   # salta la tabella del bilancio (pagine 4tips)
            return rs
    for t in tables(page):
        rs = rows_of(t)
        if not rs:
            continue
        head = [c["text"] for c in rs[0] if c["tag"] == "th"]
        if "1" in head and "X" in head and "2" in head and "Res" not in head and \
                not any(re.search(r"Last \d+ Matches", h) for h in head):
            return rs
    return None


def read_picks(page):
    rs = picks_table(page)
    if rs is None:
        return None
    picks = []
    for r in rs[1:]:
        tds = [c for c in r if c["tag"] == "td"]
        if len(tds) < 6:
            continue
        day = parse_date(tds[0]["text"])
        if not day:
            continue
        team_td = next((c for c in tds if len(re.findall(r"<a\b", c["html"], re.I)) >= 2), None)
        if team_td:
            teams = [cell_text(a) for a in re.findall(r"<a\b[^>]*>(.*?)</a>", team_td["html"], flags=re.S | re.I)]
            hrefs = re.findall(r"<a\b[^>]*href=\"([^\"]+)\"", team_td["html"], flags=re.I)
            last_td = team_td
        else:
            # pagine 4tips: casa e ospite in due celle separate, con un link ciascuna
            one = [c for c in tds if len(re.findall(r"<a\b", c["html"], re.I)) == 1][:2]
            if len(one) < 2:
                continue
            teams = [cell_text(re.search(r"<a\b[^>]*>(.*?)</a>", c["html"], flags=re.S | re.I)[1]) for c in one]
            hrefs = [x for c in one for x in re.findall(r"<a\b[^>]*href=\"([^\"]+)\"", c["html"], flags=re.I)[:1]]
            last_td = one[1]
        teams = [t for t in teams if t]
        if len(teams) < 2:
            continue
        after = tds[tds.index(last_td) + 1:]
        odd_tds = [c for c in after if ODD_RE.match(c["text"])][:3]
        if len(odd_tds) < 3:
            continue
        pick = ""
        bold = [i for i, c in enumerate(odd_tds) if re.search(r"<(b|strong)\b", c["html"], re.I)]
        if bold:
            pick = ["1", "X", "2"][bold[0]]
        else:
            rest = after[after.index(odd_tds[2]) + 1:]
            p = next((c for c in rest if re.fullmatch(r"[1X2]", c["text"], re.I)), None)
            if p:
                pick = p["text"].upper()
        league = next((c["text"] for c in tds if re.search(r'class="[^"]*\bnomobil\b', c["attrs"])), "") or \
            next((c["text"] for c in tds[:tds.index(last_td)] if re.fullmatch(r"[A-Z]{2,4}\d{0,2}", c["text"])), "")
        p = {"day": day, "league": league, "home": teams[0], "away": teams[1],
             "sr": [num(c["text"]) for c in odd_tds], "pick": pick}
        if len(hrefs) == 2 and all(h.startswith("/") for h in hrefs):
            p["links"] = hrefs
        picks.append(p)
    return picks


def risultato_da_squadra(h, cache):
    """Cerca il risultato nella pagina della squadra di casa su soccer-rating (per le partite
    che non compaiono nello storico di nessuna strategia, es. quelle delle pagine 4tips)."""
    d0 = dt.date.fromisoformat(h["day"])
    link = h["links"][0]
    if link not in cache:
        try:
            cache[link] = get(SR_BASE + link, timeout=60).text
        except Exception:  # noqa: BLE001
            cache[link] = ""
        time.sleep(1)
    for t in tables(cache[link]):
        for row in rows_of(t):
            tx = [c["text"] for c in row]
            j = " | ".join(tx)
            md = re.search(r"\b(\d\d)\.(\d\d)\.(\d\d)\b", j)
            rs = re.search(r"\|\s*(\d+)\s*:\s*(\d+)\s*$", j)
            tm = next((x for x in tx if " - " in x), None)
            if not (md and rs and tm):
                continue
            try:
                d = dt.date(2000 + int(md[3]), int(md[2]), int(md[1]))
            except ValueError:
                continue
            ch, ca = [re.sub(r"[↑↓]", "", x).strip() for x in tm.split(" - ", 1)]
            ch = re.sub(r"^\S+\s+[A-Z]{2,4}\d{0,2}\s+", "", ch) if re.match(r"^\d\d\.\d\d\.\d\d", ch) else ch
            if abs((d - d0).days) <= 2 and team_score(h["home"], ch) >= 0.55 and team_score(h["away"], ca) >= 0.55:
                return {"h": int(rs[1]), "a": int(rs[2]), "src": "soccer-rating squadra"}
    return None


def read_results(page):
    out = []
    for t in tables(page):
        rs = rows_of(t)
        if not rs or not any(re.search(r"Last \d+ Matches", c["text"]) for c in rs[0] if c["tag"] == "th"):
            continue
        for r in rs[1:]:
            tds = [c for c in r if c["tag"] == "td"]
            if len(tds) < 8:
                continue
            day = parse_date(tds[0]["text"])
            if not day:
                continue
            links = [cell_text(a) for c in tds for a in re.findall(r"<a\b[^>]*>(.*?)</a>", c["html"], flags=re.S | re.I)]
            links = [x for x in links if x]
            if len(links) < 2:
                continue
            res = next((c["text"] for c in tds if re.fullmatch(r"\d+\s*[:\-]\s*\d+", c["text"])), None)
            if not res:
                continue
            h, a = [int(x) for x in re.split(r"\s*[:\-]\s*", res)]
            out.append({"day": day, "home": links[0], "away": links[1], "h": h, "a": a})
        break
    return out


def page_name(page):
    m = re.search(r"<title>(.*?)</title>", page, flags=re.S | re.I)
    return clean(html.unescape(m[1])).split(" - ")[0] if m else ""


def load_strategies(path):
    out = []
    for line in open(path, encoding="utf-8"):
        line = line.strip()
        if not line or line.startswith("#"):
            continue
        m = re.match(r"^(.*?)\s*\|\s*(https?://\S+)\s*$", line) or re.match(r"^()(https?://\S+)$", line)
        if m:
            url = re.sub(r"^https?://(www\.)?soccer-rating\.com", SR_BASE, m[2])
            out.append({"name": m[1].strip(), "url": url})
    return out


# ---------------------------------------------------------------------------
# BetRebels (piattaforma Altenar)
# ---------------------------------------------------------------------------
def br_params(extra):
    off = -int(now().utcoffset().total_seconds() // 60)   # come getTimezoneOffset() del browser
    p = {"culture": "it-IT", "timezoneOffset": str(off), "integration": "betrebels", "deviceType": "1",
         "numFormat": "en-GB", "countryCode": "IT"}
    p.update(extra)
    return p


def br_get(endpoint, params):
    return get(BR_API + endpoint, params=br_params(params), headers={"Accept": "application/json"}).json()


def br_events(resp):
    comps = {c.get("id"): c.get("name") for c in resp.get("competitors") or []}
    out = []
    for e in resp.get("events") or resp.get("Events") or []:
        if e.get("sportId") not in (None, SOCCER_SPORT_ID):
            continue
        home = away = None
        ids = e.get("competitorIds") or []
        if len(ids) >= 2 and comps:
            home, away = comps.get(ids[0]), comps.get(ids[1])
        if (not home or not away) and e.get("name"):
            parts = re.split(r"\s+vs\.?\s+|\s+-\s+", e["name"], flags=re.I)
            if len(parts) == 2:
                home, away = parts
        if e.get("id") and home and away:
            out.append({"id": e["id"], "name": e.get("name") or f"{home} vs. {away}", "home": home, "away": away,
                        "start": e.get("startDate")})
    return out


def br_1x2(resp):
    markets = resp.get("markets") or []
    odds = {o.get("id"): o for o in resp.get("odds") or []}
    if not markets or not odds:
        return None

    def ok(mk):
        return mk.get("typeId") == 1 and (mk.get("desktopOddIds") or mk.get("oddIds"))
    m = next((mk for mk in markets if ok(mk) and not mk.get("isBB")), None) or next((mk for mk in markets if ok(mk)), None)
    if not m:
        return None
    ids = m.get("desktopOddIds") or m.get("oddIds") or []
    flat = []
    for x in ids:
        flat.extend(x if isinstance(x, list) else [x])
    lst = [odds[i] for i in flat if i in odds]

    def by(t, n):
        return next((o for o in lst if o.get("typeId") == t), None) or next((o for o in lst if o.get("name") == n), None)
    o1, ox, o2 = by(1, "1"), by(2, "X"), by(3, "2")
    if not (o1 and ox and o2):
        return None
    return [o1.get("price"), ox.get("price"), o2.get("price")]


def start_day(iso_start):
    return iso_day(dt.datetime.fromisoformat(iso_start.replace("Z", "+00:00")).astimezone(TZ))


_search_cache = {}


def br_find(p):
    terms = list(dict.fromkeys(search_terms(p["home"]) + search_terms(p["away"])))
    best, last_err = None, None
    for term in terms:
        try:
            if term not in _search_cache:
                _search_cache[term] = br_get("SearchEvents", {"searchString": term})
            resp = _search_cache[term]
        except Exception as e:  # noqa: BLE001
            last_err = e
            continue
        for ev in br_events(resp):
            dd = days_apart(start_day(ev["start"]), p["day"]) if ev["start"] else 0
            if dd > 1:
                continue
            sc = match_score(p["home"], p["away"], ev["home"], ev["away"], dd)
            if sc >= 0 and (not best or sc > best[1]):
                best = (ev, sc)
        if best and best[1] >= 1.6:
            break
        time.sleep(0.2)
    if not best:
        if last_err:
            raise last_err
        return None
    ev = best[0]
    det = br_get("GetEventDetails", {"eventId": str(ev["id"]), "showNonBoosts": "false"})
    return {"eventId": ev["id"], "name": ev["name"], "start": ev["start"], "odds": br_1x2(det)}


# ---------------------------------------------------------------------------
# API-Football (facoltativa): quote quando BetRebels non ha la partita, e risultati mancanti
# ---------------------------------------------------------------------------
class ApiFootball:
    def __init__(self, key, max_calls):
        self.key, self.max, self.calls, self.fixtures = key, max_calls, 0, {}

    def can(self):
        return bool(self.key) and self.calls < self.max

    def call(self, path, params):
        if not self.can():
            raise RuntimeError("limite chiamate del giro raggiunto")
        self.calls += 1
        r = S.get(APIF_BASE + path, params=params, headers={"x-apisports-key": self.key}, timeout=30)
        j = r.json()
        errs = j.get("errors")
        errs = list(errs.values()) if isinstance(errs, dict) else (errs or [])
        if errs:
            raise RuntimeError("API-Football: " + " · ".join(map(str, errs)))
        return j

    def day(self, day):
        if day not in self.fixtures:
            self.fixtures[day] = self.call("fixtures", {"date": day, "timezone": "Europe/Rome"}).get("response") or []
        return self.fixtures[day]

    @staticmethod
    def result(f):
        st = ((f.get("fixture") or {}).get("status") or {}).get("short")
        if st not in ("FT", "AET", "PEN"):
            return None
        ft = (f.get("score") or {}).get("fulltime") or {}
        h = ft.get("home") if ft.get("home") is not None else (f.get("goals") or {}).get("home")
        a = ft.get("away") if ft.get("away") is not None else (f.get("goals") or {}).get("away")
        return {"h": h, "a": a, "src": "API-Football"} if h is not None and a is not None else None

    def find(self, h, dd=0):
        best = None
        for f in self.day(h["day"]):
            sc = match_score(h["home"], h["away"], f["teams"]["home"]["name"], f["teams"]["away"]["name"], dd)
            if sc >= 0 and (not best or sc > best[1]):
                best = (f, sc)
        return best[0] if best else None

    def odds(self, fixture_id, pref="bet365"):
        books = ((self.call("odds", {"fixture": str(fixture_id)}).get("response") or [{}])[0] or {}).get("bookmakers") or []

        def one_x_two(b):
            bet = next((x for x in b.get("bets") or [] if x.get("id") == 1 or str(x.get("name", "")).lower() == "match winner"), None)
            if not bet:
                return None
            v = {x.get("value"): num(x.get("odd")) for x in bet.get("values") or []}
            o = [v.get("Home"), v.get("Draw"), v.get("Away")]
            return o if all(x and x > 1 for x in o) else None
        chosen = next((b for b in books if pref in b.get("name", "").lower() and one_x_two(b)), None) or \
            next((b for b in books if one_x_two(b)), None)
        return (one_x_two(chosen), chosen["name"]) if chosen else (None, None)


# ---------------------------------------------------------------------------
# Righe per il foglio (stesse colonne A-R di Tampermonkey)
# ---------------------------------------------------------------------------
def odds_for(h):
    br = h.get("br") or {}
    return br if br.get("odds") else None


def to_row(h, stake):
    br = odds_for(h)
    odds = br["odds"] if br else None
    pi = {"1": 0, "X": 1, "2": 2}.get(h.get("pick"))
    rh = ra = p_profit = x_profit = None
    res = h.get("res")
    if res and res.get("h") is not None and res.get("a") is not None:
        rh, ra = res["h"], res["a"]
        sign = "1" if rh > ra else "2" if rh < ra else "X"
        if odds and pi is not None and odds[pi]:
            p_profit = round(stake * (trunc2(odds[pi]) - 1), 2) if sign == h["pick"] else -stake
        if odds and odds[1]:
            x_profit = round(stake * (trunc2(odds[1]) - 1), 2) if sign == "X" else -stake
    ora = ""
    start = (h.get("br") or {}).get("start")
    if start:
        ora = dt.datetime.fromisoformat(str(start).replace("Z", "+00:00")).astimezone(TZ).strftime("%H:%M") \
            if isinstance(start, str) else dt.datetime.fromtimestamp(start / 1000, TZ).strftime("%H:%M")
    sr = (h.get("sr") or [None, None, None]) + [None] * 3
    return [it_day(h["day"]), h.get("league", ""), h["home"], h["away"], sr[0], sr[1], sr[2], h.get("pick", ""),
            h["strategy"], ora, trunc2(odds[pi]) if odds and pi is not None and odds[pi] else None, rh, ra, stake,
            (br.get("book") or BOOKMAKER) if odds else "", p_profit, trunc2(odds[1]) if odds and odds[1] else None, x_profit]


# ---------------------------------------------------------------------------
# Regola X (la stessa del foglio "Monitor X")
# ---------------------------------------------------------------------------
Q1_MIN, Q1_MAX, QX_MAX = 2.20, 4.00, 2.90


def fmt2(x):
    return f"{x:.2f}".replace(".", ",")


def regola_x(cells):
    """Restituisce (segnale, motivo): stessa logica di valuta_ e motivo_ in MonitorX.gs."""
    pick, q1, qx = cells[7], cells[10], cells[16]
    if pick != "1":
        return False, f"no: consigliato {pick or '?'}"
    if q1 is None:
        return False, "no: manca quota 1"
    if q1 < Q1_MIN or q1 > Q1_MAX:
        return False, f"no: quota 1 {fmt2(q1)} fuori da {fmt2(Q1_MIN)}–{fmt2(Q1_MAX)}"
    if qx is None or qx <= 1:
        return False, "no: manca quota X"
    if qx > QX_MAX:
        return False, f"no: quota X {fmt2(qx)} sopra {fmt2(QX_MAX)}"
    return True, ""


# Segnali registrati prima che esistesse la pagina (dal foglio Monitor X)
SEGNALI_INIZIALI = {
    "ClarencitoStrategy|2026-11-17|ethiopia|mozambique": {
        "day": "2026-11-17", "ora": "", "league": "", "home": "Ethiopia", "away": "Mozambique",
        "strategy": "ClarencitoStrategy", "q1": 2.75, "qx": 2.90, "h": 0, "a": 1},
}


def aggiorna_segnali(st, hist, stake):
    """I segnali X restano in memoria per sempre (le altre partite solo 45 giorni)."""
    seg = st.setdefault("segnali", {})
    for k, v in SEGNALI_INIZIALI.items():
        seg.setdefault(k, dict(v))
    for h in hist.values():
        if h.get("rinviata"):
            continue
        cells = to_row(h, stake)
        ok, _ = regola_x(cells)
        old = seg.get(h["hk"])
        if not ok:
            # se le quote sono cambiate prima del via e non e' piu' un segnale, lo tolgo
            if old and h["day"] >= iso_day(now()) and old.get("h") is None:
                seg.pop(h["hk"], None)
            continue
        seg[h["hk"]] = {"day": h["day"], "ora": cells[9], "league": cells[1], "home": cells[2], "away": cells[3],
                        "strategy": cells[8], "q1": cells[10], "qx": cells[16], "h": cells[11], "a": cells[12]}
    return seg


def avvisa_whatsapp(st, prova=False):
    """Manda su WhatsApp (servizio gratuito CallMeBot) le nuove partite da giocare X delle strategie scelte.
    Serve solo se ci sono i secret SR_WA_PHONE e SR_WA_APIKEY. Ogni partita viene avvisata una volta sola."""
    phone = os.environ.get("SR_WA_PHONE", "").strip().replace(" ", "")
    key = os.environ.get("SR_WA_APIKEY", "").strip()
    if not phone or not key:
        return
    scelte = {s.strip().lower() for s in os.environ.get("SR_WA_STRATEGIE", "Toky2").split(",") if s.strip()}
    today = iso_day(now())
    avvisati = st.setdefault("avvisati", {})
    for k in [k for k, d in avvisati.items() if days_apart(d, today) > 10]:
        avvisati.pop(k)
    nuove = [(k, s) for k, s in st.get("segnali", {}).items()
             if k not in avvisati and s["day"] >= today and s.get("h") is None
             and s["strategy"].lower() in scelte]
    if not nuove:
        return
    nuove.sort(key=lambda x: (x[1]["day"], x[1]["ora"] or "99:99"))
    righe = [f"{it_day(s['day'])[:5]} {s['ora'] or ''} {s['home']} - {s['away']} ({s['strategy']})\n"
             f"   quota 1 {fmt2(s['q1'])} - quota X {fmt2(s['qx'])}" for _, s in nuove]
    testo = "SR - GIOCA X\n" + "\n".join(righe) + "\nhttps://stekal71-dev.github.io/dc-tecnica/sr/"
    if prova:
        print("[prova] WhatsApp:\n" + testo)
        return
    try:
        r = S.get("https://api.callmebot.com/whatsapp.php",
                  params={"phone": phone, "text": testo, "apikey": key}, timeout=60)
        ok = r.status_code == 200 and "error" not in r.text.lower()[:300]
    except Exception as e:  # noqa: BLE001
        ok, r = False, None
        print(f"WhatsApp: errore - {e}")
    if ok:
        for k, s in nuove:
            avvisati[k] = s["day"]
        print(f"WhatsApp: avvisate {len(nuove)} partite")
    elif r is not None:
        print(f"WhatsApp: non inviato (risposta {r.status_code}), riprovo al prossimo giro")


def riga_pagina(h, stake):
    """Una partita come la mostra la pagina web (stesse colonne del foglio)."""
    c = to_row(h, stake)
    ok, motivo = regola_x(c)
    return {"d": h["day"], "o": c[9], "lg": c[1], "h": c[2], "a": c[3], "sr": h.get("sr"), "p": c[7], "s": c[8],
            "bk": c[14], "gh": c[11], "ga": c[12], "st": c[13], "k": c[10], "qx": c[16], "pp": c[15], "px": c[17], "sx": c[13],
            "x": ok, "m": motivo, "e": h.get("error", "")}


def scrivi_pagina(cartella, st, stake, nomi=()):
    """Scrive la pagina web: index.html (dal modello sr_pagina.html) e dati.js."""
    today = iso_day(now())
    righe = {k: r for k, r in st.get("archivio", {}).items() if not r.get("rinviata")}
    for k, h in st["hist"].items():
        if h.get("rinviata"):
            righe.pop(k, None)
            continue
        righe[k] = riga_pagina(h, stake)
    partite = list(righe.values())
    partite.sort(key=lambda r: (r["d"], r["o"] or "99:99", r["h"].lower(), r["s"]))
    segnali = sorted(st.get("segnali", {}).values(), key=lambda r: (r["day"], r["ora"] or "99:99", r["home"].lower()))
    dati = {"aggiornato": now().strftime("%d/%m/%Y %H:%M"), "oggi": today,
            "regola": {"q1min": Q1_MIN, "q1max": Q1_MAX, "qxmax": QX_MAX}, "strategie": list(nomi),
            "partite": partite, "segnali": segnali}
    # classifica del momento (solo da osservare): storico dal 2020 + partite di GitHub
    try:
        import sr_rotazione
        primo = min((p["d"] for p in partite), default="9999")
        storico = [r for r in sr_rotazione.leggi_storico(os.path.join(cartella, "storico.js")) if r["d"] < primo]
        dati["rotazione"] = sr_rotazione.calcola(storico + partite, today)
    except Exception as e:  # noqa: BLE001  (e' un di piu': non deve fermare la pagina)
        print(f"Classifica del momento: errore - {e}")
    os.makedirs(cartella, exist_ok=True)
    with open(os.path.join(cartella, "dati.js"), "w", encoding="utf-8") as f:
        f.write("window.DATI = " + json.dumps(dati, ensure_ascii=False, separators=(",", ":")) + ";\n")
    modello = os.path.join(os.path.dirname(os.path.abspath(__file__)), "sr_pagina.html")
    with open(modello, encoding="utf-8") as f, open(os.path.join(cartella, "index.html"), "w", encoding="utf-8") as g:
        g.write(f.read())
    print(f"Pagina web: {len(partite)} partite, {len(segnali)} segnali X")


# ---------------------------------------------------------------------------
# Giro completo
# ---------------------------------------------------------------------------
def load_state(path):
    try:
        with open(path, encoding="utf-8") as f:
            st = json.load(f)
    except (OSError, ValueError):
        st = {}
    st.setdefault("hist", {})
    st.setdefault("sent", {})
    return st


def save_state(path, st):
    limit = iso_day(now() - dt.timedelta(days=KEEP_DAYS))
    # le partite vecchie escono dalla memoria di lavoro ma restano nella pagina web (archivio)
    arch = st.setdefault("archivio", {})
    for k, h in st["hist"].items():
        if h["day"] < limit:
            arch[k] = riga_pagina(h, float(os.environ.get("SR_STAKE", "250")))
    st["hist"] = {k: h for k, h in st["hist"].items() if h["day"] >= limit}
    st["sent"] = {k: v for k, v in st["sent"].items() if k in st["hist"]}
    os.makedirs(os.path.dirname(path) or ".", exist_ok=True)
    with open(path + ".tmp", "w", encoding="utf-8") as f:
        json.dump(st, f, ensure_ascii=False, indent=0, sort_keys=True)
    os.replace(path + ".tmp", path)


def leggi_manuali(path):
    """sr/manuali.txt: dati scritti a mano per le partite che il bookmaker non ha.
    Una riga per partita:  data | casa | ospite | ora | quota 1 | quota X | quota 2 | bookmaker | risultato
    I campi vuoti lasciano quello che c'e' gia'. Risultato "rinviata": la partita esce dall'archivio."""
    out = []
    if not os.path.exists(path):
        return out
    for riga in open(path, encoding="utf-8"):
        riga = riga.strip()
        if not riga or riga.startswith("#"):
            continue
        c = [x.strip() for x in riga.split("|")] + [""] * 9
        day = parse_date(c[0])
        if not day or not c[1] or not c[2]:
            print(f"Manuali: riga non valida: {riga}")
            continue
        q = [num(x.replace(",", ".")) if x else None for x in c[4:7]]
        res = re.fullmatch(r"(\d+)\s*[-:]\s*(\d+)", c[8])
        out.append({"day": day, "home": c[1], "away": c[2], "ora": c[3] if re.fullmatch(r"\d{1,2}:\d{2}", c[3]) else "",
                    "odds": q, "book": c[7], "res": (int(res[1]), int(res[2])) if res else None,
                    "rinviata": c[8].lower() in ("rinviata", "rinviato", "rinv", "r", "postponed")})
    return out


def applica_manuali(st, manuali, stake):
    """Applica i dati manuali alle partite in memoria e a quelle gia' in archivio."""
    n = tolte = 0
    # "rinviata" e' solo un segno: se la riga viene cancellata da manuali.txt, la partita torna
    for h in st["hist"].values():
        h.pop("rinviata", None)
    for r in st.get("archivio", {}).values():
        r.pop("rinviata", None)
    for mm in manuali:
        def stessa(day, h, a):
            return day == mm["day"] and team_score(h, mm["home"]) >= 0.55 and team_score(a, mm["away"]) >= 0.55
        if mm.get("rinviata"):
            # partita rinviata: resta in memoria ma esce da pagina, archivio, Google Sheet e segnali
            # (il recupero avra' un'altra data e entrera' come partita nuova)
            for h in st["hist"].values():
                if stessa(h["day"], h["home"], h["away"]):
                    h["rinviata"] = True
                    tolte += 1
            for r in st.get("archivio", {}).values():
                if stessa(r["d"], r["h"], r["a"]):
                    r["rinviata"] = True
                    tolte += 1
            seg = st.get("segnali", {})
            for k in [k for k, s in seg.items() if stessa(s["day"], s["home"], s["away"])]:
                seg.pop(k)
            continue
        for h in st["hist"].values():
            if not stessa(h["day"], h["home"], h["away"]):
                continue
            br = dict(h.get("br") or {})
            if any(mm["odds"]):
                vecchie = br.get("odds") or [None, None, None]
                br["odds"] = [mm["odds"][i] if mm["odds"][i] else vecchie[i] for i in range(3)]
                br["book"] = mm["book"] or br.get("book") or "manuale"
            if mm["ora"]:
                hh, mi = [int(x) for x in mm["ora"].split(":")]
                d = dt.date.fromisoformat(mm["day"])
                br["start"] = dt.datetime(d.year, d.month, d.day, hh, mi, tzinfo=TZ).isoformat()
            h["br"] = br
            h.pop("error", None)
            if mm["res"]:
                h["res"] = {"h": mm["res"][0], "a": mm["res"][1], "src": "manuale"}
            n += 1
        for k, r in st.get("archivio", {}).items():
            if not stessa(r["d"], r["h"], r["a"]):
                continue
            o = mm["odds"]
            pi = {"1": 0, "X": 1, "2": 2}.get(r["p"])
            if pi is not None and o[pi]:
                r["k"] = trunc2(o[pi])
            if o[1]:
                r["qx"] = trunc2(o[1])
            if mm["book"]:
                r["bk"] = mm["book"]
            if mm["ora"]:
                r["o"] = mm["ora"]
            if mm["res"]:
                r["gh"], r["ga"] = mm["res"]
            if r.get("gh") is not None:
                seg = "1" if r["gh"] > r["ga"] else "2" if r["gh"] < r["ga"] else "X"
                if r.get("k"):
                    r["pp"] = round(stake * (r["k"] - 1), 2) if seg == r["p"] else -stake
                if r.get("qx"):
                    r["px"] = round(stake * (r["qx"] - 1), 2) if seg == "X" else -stake
            n += 1
    if manuali:
        print(f"Dati manuali: {len(manuali)} righe, {n} partite aggiornate, {tolte} rinviate tolte")


def find_same(hist, p, strategy):
    tk = teams_key(p)
    return next((h for h in hist.values() if h["strategy"] == strategy and teams_key(h) == tk and days_apart(h["day"], p["day"]) <= 2), None)


def run(args):
    st = load_state(args.stato)
    hist = st["hist"]
    today = iso_day(now())
    t0 = time.time()

    # 1) strategie
    all_picks, results, nomi = [], [], []
    for s in load_strategies(args.strategie):
        if s["name"]:
            nomi.append(s["name"].replace("%", "Percent"))
        try:
            page = get(s["url"], timeout=60).text
        except Exception as e:  # noqa: BLE001
            print(f"{s['name'] or s['url']}: errore nel caricare la pagina ({e})")
            continue
        name = (s["name"] or page_name(page) or "Strategia").replace("%", "Percent")
        results += read_results(page)
        picks = read_picks(page)
        if picks is None:
            print(f"{name}: nessuna partita da giocare")
        else:
            print(f"{name}: {len(picks)} partite da giocare")
            all_picks += [(p, name) for p in picks]
        time.sleep(1)

    added = 0
    for p, name in all_picks:
        e = hist.get(hist_key(p, name)) or find_same(hist, p, name)
        if not e:
            hk = hist_key(p, name)
            e = hist[hk] = {"hk": hk, "strategy": name, "firstSeen": int(time.time() * 1000)}
            added += 1
        e.update({"day": p["day"], "league": p["league"], "home": p["home"], "away": p["away"], "sr": p["sr"], "pick": p["pick"]})
        if p.get("links"):
            e["links"] = p["links"]
    print(f"Partite nuove: {added}")

    by_day = {}
    for x in results:
        by_day.setdefault(x["day"], []).append(x)
    got = 0
    for h in hist.values():
        if h.get("res"):
            continue

        def same(x):
            return team_score(h["home"], x["home"]) >= 0.55 and team_score(h["away"], x["away"]) >= 0.55
        d0 = dt.date.fromisoformat(h["day"])
        near = [x for k in (-1, 1) for x in by_day.get(iso_day(d0 + dt.timedelta(days=k)), [])]
        r = next((x for x in by_day.get(h["day"], []) if same(x)), None) or next((x for x in near if same(x)), None)
        if r:
            h["res"] = {"h": r["h"], "a": r["a"], "src": "soccer-rating"}
            got += 1
    print(f"Risultati da soccer-rating: {got}")

    # risultati mancanti (di solito partite viste solo nelle pagine 4tips): pagina della squadra
    cache, got = {}, 0
    ieri = iso_day(now() - dt.timedelta(days=1))
    settimana = iso_day(now() - dt.timedelta(days=10))
    for h in sorted(hist.values(), key=lambda x: x["day"], reverse=True):
        if len(cache) >= 10:
            break
        if h.get("res") or not h.get("links") or not (settimana <= h["day"] <= ieri):
            continue
        r = risultato_da_squadra(h, cache)
        if r:
            for x in hist.values():   # stessa partita anche nelle altre strategie
                if not x.get("res") and teams_key(x) == teams_key(h) and days_apart(x["day"], h["day"]) <= 2:
                    x["res"] = dict(r)
                    got += 1
    print(f"Risultati dalle pagine delle squadre: {got}")

    # 2) quote BetRebels per le partite non ancora iniziate
    def is_br(h):
        return bool(odds_for(h)) and h["br"].get("book") == BOOKMAKER

    def started(h):
        s = (h.get("br") or {}).get("start")
        return bool(s) and isinstance(s, str) and dt.datetime.fromisoformat(s.replace("Z", "+00:00")) < dt.datetime.now(dt.timezone.utc)
    # stessa partita già quotata in un'altra strategia (es. Koala e Koala 4h): copia le quote
    quotate = {}
    for h in hist.values():
        if is_br(h):
            quotate.setdefault(match_key(h), h["br"])
    for h in hist.values():
        if not odds_for(h) and match_key(h) in quotate:
            h["br"] = dict(quotate[match_key(h)])
            h.pop("error", None)

    todo = {}
    for h in hist.values():
        if is_br(h) or h["day"] < today or started(h):
            continue
        todo.setdefault(match_key(h), h)
    found = 0
    for k, p in todo.items():
        br, error = None, None
        try:
            br = br_find(p)
            if br and not br["odds"]:
                error = "quote non disponibili"
        except Exception as e:  # noqa: BLE001
            error = f"errore: {e}"
        for h in hist.values():
            if match_key(h) != k or is_br(h):
                continue
            if br and br["odds"]:
                h["br"] = dict(br, book=BOOKMAKER, at=int(time.time() * 1000))
                h.pop("error", None)
            elif not odds_for(h):
                h["error"] = error or "non trovata"
                if br and br.get("start"):
                    h["br"] = {"start": br["start"], "name": br["name"], "eventId": br["eventId"]}
        found += bool(br and br["odds"])
        time.sleep(0.25)
    print(f"BetRebels: quote trovate per {found} partite su {len(todo)} da cercare")

    # 3) API-Football: quote mancanti e risultati mancanti, con poche chiamate
    api = ApiFootball(os.environ.get("API_FOOTBALL_KEY", "").strip(), int(os.environ.get("SR_API_MAX", "4")))
    if api.key:
        seen = set()
        for h in sorted(hist.values(), key=lambda x: x["day"]):
            if odds_for(h) or h["day"] < iso_day(now() - dt.timedelta(days=3)) or not api.can():
                continue
            if h.get("apifTriedAt") and time.time() * 1000 - h["apifTriedAt"] < 6 * 3600e3:
                continue
            k = match_key(h)
            if k in seen:
                continue
            seen.add(k)
            try:
                f = api.find(h)
                odds, book = api.odds(f["fixture"]["id"]) if f and api.can() else (None, None)
            except Exception as e:  # noqa: BLE001
                print(f"API-Football: {e}")
                break
            for x in hist.values():
                if match_key(x) != k or odds_for(x):
                    continue
                x["apifTriedAt"] = int(time.time() * 1000)
                if odds:
                    x["br"] = {"odds": odds, "start": f["fixture"]["timestamp"] * 1000, "book": book,
                               "name": f"{f['teams']['home']['name']} - {f['teams']['away']['name']}"}
                    x.pop("error", None)
                if f and api.result(f) and not x.get("res"):
                    x["res"] = api.result(f)
        week = iso_day(now() - dt.timedelta(days=7))
        for h in hist.values():
            if h.get("res") or h["day"] < week or h["day"] >= today or not api.can():
                continue
            try:
                f = api.find(h)
            except Exception as e:  # noqa: BLE001
                print(f"API-Football: {e}")
                break
            if f and api.result(f):
                for x in hist.values():
                    if teams_key(x) == teams_key(h) and days_apart(x["day"], h["day"]) <= 2 and not x.get("res"):
                        x["res"] = api.result(f)
        print(f"API-Football: {api.calls} chiamate usate in questo giro")

    # 4) invio al Google Sheet
    stake = float(os.environ.get("SR_STAKE", "250"))
    applica_manuali(st, leggi_manuali(os.path.join(os.path.dirname(args.strategie) or ".", "manuali.txt")), stake)
    out, sigs = [], {}
    for h in hist.values():
        if h.get("rinviata"):
            continue
        cells = to_row(h, stake)
        sig = json.dumps(cells, ensure_ascii=False)
        sigs[h["hk"]] = sig
        if st["sent"].get(h["hk"]) != sig:
            out.append({"id": h["hk"], "day": h["day"], "cells": cells})
    out.sort(key=lambda r: (r["day"], r["cells"][9] or "99:99", r["cells"][2].lower()))
    url = os.environ.get("SR_GSHEET_URL", "").strip()
    errore_foglio = False
    if args.prova:
        print(f"[prova] righe da inviare: {len(out)}")
        for r in out[:40]:
            print("  ", r["id"], "|", " | ".join("" if c is None else str(c) for c in r["cells"]))
    elif not out:
        print("Google Sheet: gia' aggiornato")
    elif not url:
        print("Google Sheet: manca il secret SR_GSHEET_URL, non invio niente")
    else:
        try:
            r = S.post(url, data=json.dumps({"rows": out}, ensure_ascii=False).encode("utf-8"),
                       headers={"Content-Type": "text/plain;charset=utf-8"}, timeout=300)
            j = r.json()
        except Exception as e:  # noqa: BLE001
            j = {"ok": False, "error": f"risposta non valida ({e})"}
        if j.get("ok"):
            for row in out:
                st["sent"][row["id"]] = sigs[row["id"]]
            print(f"Google Sheet: {j.get('added')} nuove, {j.get('updated')} aggiornate, {j.get('removed')} doppioni tolti")
        else:
            print(f"Google Sheet: errore - {j.get('error')}")
            errore_foglio = True

    # 5) pagina web (anche se il Google Sheet non ha risposto)
    aggiorna_segnali(st, hist, stake)
    avvisa_whatsapp(st, args.prova)
    if args.web:
        try:
            scrivi_pagina(args.web, st, stake, nomi)
        except Exception as e:  # noqa: BLE001
            print(f"Pagina web: errore - {e}")

    save_state(args.stato, st)
    if errore_foglio:
        sys.exit(1)
    print(f"Fatto in {time.time() - t0:.0f} secondi. Partite in memoria: {len(hist)}")


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--strategie", default="sr/strategie.txt")
    ap.add_argument("--stato", default="sr/stato.json")
    ap.add_argument("--prova", action="store_true", help="non invia al Google Sheet, stampa le righe")
    ap.add_argument("--web", default="", help="cartella della pagina web (es. docs/sr)")
    run(ap.parse_args())
