"""BET PRO - aplicatia (Streamlit). Pornire locala: streamlit run app.py"""
import datetime as dt
import json
import math
import os
from pathlib import Path
from zoneinfo import ZoneInfo

import pandas as pd
import streamlit as st

import requests

from betpro import live, picks, scoruri
from betpro.model import label

ROOT = Path(__file__).resolve().parent
DATA = ROOT / "data"

st.set_page_config(page_title="BET PRO", page_icon="⚽", layout="wide")
st.markdown("""<style>
/* ---- aspect de aplicatie: fara elementele Streamlit ---- */
#MainMenu, footer, [data-testid="stDecoration"], [data-testid="stStatusWidget"] {display:none !important}
header[data-testid="stHeader"] {background:transparent; height:0}
.block-container {padding-top:.6rem; padding-left:.7rem; padding-right:.7rem; max-width:1100px}
div[data-testid="stMetricValue"] {font-size:1.4rem}
/* bara de sus */
.bp-bar {background:#1F388C; color:#fff; border-radius:14px; padding:12px 16px; margin-bottom:10px;
         display:flex; justify-content:space-between; align-items:center}
.bp-bar b {font-size:1.35rem; letter-spacing:.5px} .bp-bar b span {color:#FFC928}
.bp-bar small {opacity:.85}
/* tab-uri ca butoane mari */
.stTabs [data-baseweb="tab-list"] {gap:6px; overflow-x:auto; position:sticky; top:0; z-index:5;
         background:#F3F5FB; padding:4px 0}
.stTabs [data-baseweb="tab"] {background:#fff; border-radius:999px; padding:8px 14px; border:1px solid #D9DFEE;
         height:auto; white-space:nowrap}
.stTabs [aria-selected="true"] {background:#1F388C !important; color:#fff !important; border-color:#1F388C}
.stTabs [aria-selected="true"] p {color:#fff !important}
.stTabs [data-baseweb="tab-highlight"], .stTabs [data-baseweb="tab-border"] {display:none}
/* carduri */
.bp-grid {display:grid; grid-template-columns:repeat(auto-fill,minmax(280px,1fr)); gap:10px; margin:6px 0 14px}
.bp-card {background:#fff; border-radius:14px; padding:12px 14px; border:1px solid #E1E6F2;
          box-shadow:0 1px 3px rgba(20,32,61,.06)}
.bp-top {display:flex; justify-content:space-between; font-size:.78rem; color:#5B6683; gap:8px}
.bp-top span:last-child {text-align:right; overflow:hidden; text-overflow:ellipsis; white-space:nowrap; max-width:65%}
.bp-match {font-weight:700; font-size:1.02rem; margin:4px 0 8px; line-height:1.25}
.bp-row {display:flex; justify-content:space-between; align-items:center; gap:8px}
.bp-bet {background:#EAF0FF; color:#1F388C; font-weight:700; border-radius:999px; padding:4px 10px; font-size:.86rem}
.bp-odds {font-size:1.5rem; font-weight:800; color:#14203D}
.bp-odds small {font-size:.7rem; color:#5B6683; font-weight:600; display:block; text-align:right}
.bp-meta {display:flex; gap:12px; font-size:.8rem; color:#5B6683; margin-top:8px; flex-wrap:wrap}
.bp-meta b {color:#14203D}
.bp-flag {font-size:.78rem; margin-top:6px; color:#5B6683}
.bp-green {border-left:5px solid #1E9E5A} .bp-red {border-left:5px solid #E5383B} .bp-gold {border-left:5px solid #FFC928} .bp-blue {border-left:5px solid #1F388C}
.lv-min {background:#E5383B; color:#fff; border-radius:999px; padding:1px 8px; font-weight:700}
.lv-score {display:grid; grid-template-columns:1fr auto 1fr; gap:8px; align-items:center; margin:8px 0; font-weight:600}
.lv-score span:last-child {text-align:right}
.lv-score b {font-size:1.6rem; background:#14203D; color:#fff; border-radius:8px; padding:2px 10px}
.lv-chips {display:flex; flex-wrap:wrap; gap:6px}
.lv-chip {background:#F3F5FB; border:1px solid #E1E6F2; border-radius:8px; padding:4px 8px; font-size:.8rem}
.lv-chip.ok {background:#D7F5DF; border-color:#7FD88F} .lv-chip.no {background:#FBE0E3; border-color:#F4A3AD}
div[data-testid="stCheckbox"] {margin-bottom:-6px}
div[role="radiogroup"] {gap:6px; flex-wrap:wrap}
div[role="radiogroup"] label {background:#fff; border:1px solid #D9DFEE; border-radius:999px; padding:4px 12px; margin:0}
</style>""", unsafe_allow_html=True)


def _esc(x):
    import html as _h
    return _h.escape(str(x))


SORT_OPTS = ["🕒 Ora", "📈 Sansa %", "💰 Cota"]


def sort_picks(lst, how):
    if how == "📈 Sansa %":
        return sorted(lst, key=lambda c: -c["p"])
    if how == "💰 Cota":
        return sorted(lst, key=lambda c: -c["odds"])
    return sorted(lst, key=lambda c: c["match"]["kickoff"])


def cards(rows, color="bp-blue"):
    """rows: dict(ora, liga, meci, pariu, cota, sansa, extra[list of (eticheta, valoare)], flag)"""
    out = []
    for r in rows:
        meta = "".join(f"<span>{_esc(k)} <b>{_esc(v)}</b></span>" for k, v in r.get("extra", []))
        flag = f"<div class='bp-flag'>{_esc(r['flag'])}</div>" if r.get("flag") and r["flag"] not in ("-", "⏳") else ""
        out.append(f"<div class='bp-card {color}'><div class='bp-top'><span>🕒 {_esc(r['ora'])}</span>"
                   f"<span>{_esc(r['liga'])}</span></div><div class='bp-match'>{_esc(r['meci'])}</div>"
                   f"<div class='bp-row'><span class='bp-bet'>{_esc(r['pariu'])}</span>"
                   f"<span class='bp-odds'>{r['cota']}<small>cota</small></span></div>"
                   f"<div class='bp-meta'>{meta}</div>{flag}</div>")
    st.markdown("<div class='bp-grid'>" + "".join(out) + "</div>", unsafe_allow_html=True)

BUILD_MARKETS = ["O15", "O25", "O35", "GG", "H15", "A15", "O05HT", "O15HT", "O25HT", "1", "X", "2"]


@st.cache_data(ttl=120)
def load_today():
    p = DATA / "today.json"
    if not p.exists():
        return None
    return json.loads(p.read_text(encoding="utf-8"))


@st.cache_data(ttl=300)
def load_csv(name):
    p = DATA / name
    return pd.read_csv(p) if p.exists() else pd.DataFrame()


@st.cache_data(ttl=120)
def load_lineups(day):
    p = DATA / "lineups" / f"{day}.json"
    return json.loads(p.read_text(encoding="utf-8")) if p.exists() else {}


def echipe(m):
    from betpro import lineups as _lu
    return _lu.flag(load_lineups(data.get("date", "")).get(str(m["fid"])))


def lips(m):
    inj = m.get("inj") or {}
    h, a = inj.get("h") or [], inj.get("a") or []
    if not h and not a:
        return "-"
    return ("⚠️ " if len(h) + len(a) >= 3 else "") + f"{len(h)}/{len(a)}: " + ", ".join(h + a)


def pct(x):
    return None if x is None or (isinstance(x, float) and math.isnan(x)) else round(100 * x)


data = load_today()
st.markdown("<div class='bp-bar'><b>⚽ BET <span>PRO</span></b><small>" +
            (f"{data['date']} · actualizat {data['updated']}" if data else "") + "</small></div>", unsafe_allow_html=True)
if not data:
    st.warning("Inca nu sunt date. Botul ruleaza dimineata pe GitHub.")
    st.stop()
# doar meciurile pe care Betfair le are (au cote Betfair in API)
all_matches = [m for m in data["matches"] if (m.get("odds") or {}).get("best")]
_now = dt.datetime.now(ZoneInfo("Europe/London"))


def _began(m):
    """A inceput deja? (dupa ora de start, nu doar dupa ce marcheaza botul la actualizare)"""
    if m.get("started"):
        return True
    if data.get("date") != _now.strftime("%Y-%m-%d"):
        return data.get("date", "") < _now.strftime("%Y-%m-%d")
    return str(m.get("kickoff", "99:99")) <= _now.strftime("%H:%M")


matches = [m for m in all_matches if not _began(m)]   # Azi / Biletul meu: doar ce n-a inceput
st.caption(f"{len(matches)} meciuri din {data['leagues']} ligi · cote Betfair · nicio selectie nu e sigura")

tab_azi, tab_live, tab_bilet, tab_scor, tab_jurnal, tab_lotto = st.tabs(["📋 Azi", "🔴 LIVE", "🎟️ Biletul meu", "🎯 Scoruri Yankee", "📒 Jurnal", "🎱 Lotto"])

# ---------------------------------------------------------------- AZI
with tab_azi:
    sort_how = st.radio("Sorteaza dupa", SORT_OPTS, horizontal=True, key="sort_azi")
    st.subheader("⭐ TOP ale zilei")
    st.caption("3-5 pariuri simple la cota peste 2, cu sansa cea mai mare, verificate cu Pinnacle. Aceeasi miza pe fiecare. "
               "Echipe de start: ⏳ = inca neanuntate (apar cu ~1 ora inainte), ✅ = fara rotatie mare, "
               "⚠️ = o echipa are 5+ schimbari fata de meciul trecut.")
    top = sort_picks(picks.top_picks(matches), sort_how)
    if top:
        cards([dict(ora=c["match"]["kickoff"], liga=c["match"]["league"], meci=c["match"]["name"], pariu=label(c["mk"]),
                    cota=f"{c['odds']:.2f}", extra=[("Sansa", f"{pct(c['p'])}%"), ("Cota corecta", f"{1 / c['p']:.2f}"),
                                                     ("Lipsesc", lips(c["match"]))],
                    flag=echipe(c["match"])) for c in top], "bp-gold")
    else:
        st.info("Acum nu sunt 3 pariuri destul de bune peste cota 2.")
    value, suspect = picks.value_picks(matches)
    value = sort_picks(value, sort_how)
    st.subheader("Value")
    st.caption("Cota Betfair e peste cota corecta. Avantaj = sansa x cota - 1. Un pariu pe meci, miza mica si egala.")
    if value:
        cards([dict(ora=c["match"]["kickoff"], liga=c["match"]["league"], meci=c["match"]["name"], pariu=label(c["mk"]),
                    cota=f"{c['odds']:.2f}", extra=[("Sansa", f"{pct(c['p'])}%"), ("Avantaj", f"+{100 * c['edge']:.0f}%"),
                                                     ("Lipsesc", lips(c["match"]))],
                    flag=echipe(c["match"])) for c in value], "bp-green")
    else:
        st.info("Azi nu e niciun value realist.")
    if suspect:
        with st.expander(f"⚠️ Suspecte ({len(suspect)}) - avantaj prea mare, verifica echipele"):
            st.dataframe(pd.DataFrame([{
                "Ora": c["match"]["kickoff"], "Meci": c["match"]["name"], "Pariu": label(c["mk"]), "Cota": c["odds"],
                "Sansa bot %": pct(c["p_bot"]), "Sansa casei %": pct(c["p_ref"]), "Avantaj %": round(100 * c["edge"])}
                for c in suspect]), hide_index=True, width="stretch")

    st.subheader("Sigure jucabile (cota ≥ 1.25)")
    sure = sort_picks(picks.sure_picks(matches), sort_how)
    if sure:
        cards([dict(ora=c["match"]["kickoff"], liga=c["match"]["league"], meci=c["match"]["name"], pariu=label(c["mk"]),
                    cota=f"{c['odds']:.2f}", extra=[("Sansa", f"{pct(c['p'])}%"), ("Cota corecta", f"{1 / c['p']:.2f}")])
               for c in sure], "bp-blue")
    else:
        st.info("Azi nu e nimic sigur la o cota care sa merite.")

    big = picks.big_matches(matches)
    if big:
        st.subheader("Meciurile mari")
        st.caption("Cota corecta / cota Betfair. ✅ = Betfair plateste peste cota corecta.")

        def cell(v):
            if not v:
                return "-"
            p_, o_ = v
            return f"{1 / p_:.2f} / {o_:.2f}" + (" ✅" if o_ and p_ * o_ >= 1.02 else "") if o_ else f"{1 / p_:.2f} / -"
        st.dataframe(pd.DataFrame([{"Ora": r["match"]["kickoff"], "Meci": r["match"]["name"],
                                    **{k: cell(r["mk"].get(mk)) for k, mk in (("1", "1"), ("X", "X"), ("2", "2"),
                                       ("Over 2.5", "O25"), ("GG", "GG"), ("O1.5 pauza", "O15HT"))}} for r in big]),
                     hide_index=True, width="stretch")

    st.subheader("Bilete gata facute")
    for t in picks.tickets(matches):
        if not t["legs"]:
            continue
        with st.expander(f"Cota ~{t['target']:g} → {t['odds']:.2f} · iese o data din {1 / t['p']:.0f} · avantaj {t['edge']:+.0%}"):
            for c in t["legs"]:
                st.write(f"**{c['match']['kickoff']}** {c['match']['name']} — {label(c['mk'])} @ {c['odds']:.2f} ({c['p']:.0%})")

    b = picks.bombs(matches)
    if b["HTFT"] or b["CS"]:
        st.subheader("Bombe")
        st.dataframe(pd.DataFrame([{
            "Ora": c["match"]["kickoff"], "Meci": c["match"]["name"], "Pariu": label(c["mk"]), "Sansa %": pct(c["p"]),
            "Cota": c["odds"]} for k in ("HTFT", "CS") for c in b[k]]), hide_index=True, width="stretch")


# ---------------------------------------------------------------- LIVE
def api_key():
    try:
        return st.secrets["API_FOOTBALL_KEY"]
    except Exception:
        return os.environ.get("API_FOOTBALL_KEY", "")


@st.cache_data(ttl=60, show_spinner=False)
def live_fixtures(key):
    r = requests.get("https://v3.football.api-sports.io/fixtures", params={"live": "all"},
                     headers={"x-apisports-key": key}, timeout=30)
    return r.json().get("response", []) or []


@st.cache_data(ttl=90, show_spinner=False)
def live_corners(key, ids):
    out = {}
    ids = list(ids)
    for i in range(0, len(ids), 20):
        r = requests.get("https://v3.football.api-sports.io/fixtures", params={"ids": "-".join(map(str, ids[i:i + 20]))},
                         headers={"x-apisports-key": key}, timeout=30)
        for fx in r.json().get("response", []) or []:
            tot, ok = 0, False
            for tm in fx.get("statistics") or []:
                for it in tm.get("statistics") or []:
                    if it.get("type") == "Corner Kicks":
                        tot += int(it.get("value") or 0)
                        ok = True
            out[fx["fixture"]["id"]] = tot if ok else None
    return out


@st.cache_data(ttl=90, show_spinner=False)
def fixtures_by_ids(key, ids):
    out = []
    ids = list(ids)
    for i in range(0, len(ids), 20):
        r = requests.get("https://v3.football.api-sports.io/fixtures", params={"ids": "-".join(map(str, ids[i:i + 20]))},
                         headers={"x-apisports-key": key}, timeout=30)
        out += r.json().get("response", []) or []
    return out


@st.cache_data(ttl=3600, show_spinner=False)
def h2h(key, fid, last=8):
    """Meciul de azi -> echipele, apoi ultimele meciuri directe cu statistici si evenimente."""
    hdr = {"x-apisports-key": key}
    fx = requests.get("https://v3.football.api-sports.io/fixtures", params={"id": fid}, headers=hdr, timeout=30).json()
    fx = (fx.get("response") or [None])[0]
    if not fx:
        return None, []
    th, ta = fx["teams"]["home"]["id"], fx["teams"]["away"]["id"]
    res = requests.get("https://v3.football.api-sports.io/fixtures/headtohead",
                       params={"h2h": f"{th}-{ta}", "last": last, "status": "FT-AET-PEN"}, headers=hdr, timeout=30).json()
    ids = [str(x["fixture"]["id"]) for x in res.get("response") or []]
    full = []
    if ids:
        full = requests.get("https://v3.football.api-sports.io/fixtures", params={"ids": "-".join(ids)},
                            headers=hdr, timeout=30).json().get("response") or []
    return fx, sorted(full, key=lambda x: -x["fixture"]["timestamp"])


def h2h_rows(full):
    rows, goals = [], []
    for f in full:
        g, ht = f.get("goals") or {}, (f.get("score") or {}).get("halftime") or {}
        st_ = {}
        for tm in f.get("statistics") or []:
            side = "h" if tm["team"]["id"] == f["teams"]["home"]["id"] else "a"
            for it in tm.get("statistics") or []:
                st_[(side, it["type"])] = it.get("value")
        ev = f.get("events") or []
        pen = sum(1 for e in ev if e.get("type") == "Goal" and "Penalty" in (e.get("detail") or ""))
        red = sum(1 for e in ev if e.get("type") == "Card" and "Red" in (e.get("detail") or ""))
        sc = [f"{e['time']['elapsed']}' {e['player']['name']}" + (" (pen)" if "Penalty" in (e.get("detail") or "") else "")
              + (" (autogol)" if "Own" in (e.get("detail") or "") else "")
              for e in ev if e.get("type") == "Goal" and "Missed" not in (e.get("detail") or "")]
        v = lambda side, t: st_.get((side, t)) if st_.get((side, t)) is not None else "-"
        rows.append({"Data": f["fixture"]["date"][:10], "Meci": f"{f['teams']['home']['name']} - {f['teams']['away']['name']}",
                     "Scor": f"{g.get('home')}-{g.get('away')}", "Pauza": f"{ht.get('home')}-{ht.get('away')}",
                     "Cornere": f"{v('h', 'Corner Kicks')}-{v('a', 'Corner Kicks')}",
                     "Galbene": f"{v('h', 'Yellow Cards')}-{v('a', 'Yellow Cards')}", "Rosii": red, "Penalty": pen,
                     "Suturi pe poarta": f"{v('h', 'Shots on Goal')}-{v('a', 'Shots on Goal')}",
                     "Competitie": f["league"]["name"]})
        goals.append(sc)
    return rows, goals


with tab_live:
    @st.fragment(run_every="60s")
    def live_panel():
        key = api_key()
        if not key:
            st.warning("Pentru LIVE, aplicatia are nevoie de cheia API in Streamlit (Settings > Secrets).")
            return
        known = {m["fid"]: m for m in all_matches if m.get("lam")}
        try:
            fx = [f for f in live_fixtures(key) if f["fixture"]["id"] in known]
        except Exception as ex:
            st.error(f"Nu pot lua meciurile live: {ex}")
            return
        if not fx and not st.query_params.get("m", ""):
            st.info("Acum nu se joaca niciun meci analizat de bot. Pagina se actualizeaza singura la fiecare minut.")
            return
        corners = {}

        def c(p):
            if p >= 0.995:
                return "✅"
            if p <= 0.005:
                return "❌"
            return f"{p:.0%} · {1 / p:.2f}"

        def calc(f):
            st_ = f["fixture"]["status"]
            m = known[f["fixture"]["id"]]
            sc = f.get("score") or {}
            ht = sc.get("halftime") or {}
            g = f.get("goals") or {}
            cn = corners.get(f["fixture"]["id"])
            if cn is None:
                for tm in f.get("statistics") or []:
                    for it in tm.get("statistics") or []:
                        if it.get("type") == "Corner Kicks":
                            cn = (cn or 0) + int(it.get("value") or 0)
            return live.probs(m["lam"], st_.get("elapsed") or 0, st_["short"], g.get("home"), g.get("away"),
                              ht.get("home"), ht.get("away"), cn), cn

        def title(f):
            g = f.get("goals") or {}
            return f"{f['teams']['home']['name']} {g.get('home', 0)}-{g.get('away', 0)} {f['teams']['away']['name']}"

        # ---- meciurile urmarite (raman si dupa refresh, in adresa paginii)
        live_ids = {f["fixture"]["id"] for f in fx}
        try:
            marked = {int(x) for x in st.query_params.get("m", "").split(",") if x.strip().isdigit()}
        except Exception:
            marked = set()
        missing = tuple(sorted(marked - live_ids))
        extra = []
        if missing:
            try:
                extra = [f for f in fixtures_by_ids(key, missing) if f["fixture"]["id"] in known]
            except Exception:
                extra = []
        allfx = {f["fixture"]["id"]: f for f in fx + extra}
        mine_box = st.container()          # aici apar meciurile bifate

        def chip(lbl, v):
            cls = "ok" if v == "✅" else "no" if v == "❌" else ""
            return f"<span class='lv-chip {cls}'>{_esc(lbl)} <b>{_esc(v)}</b></span>"

        def live_card(f, starred):
            st_ = f["fixture"]["status"]
            g = f.get("goals") or {}
            p, _ = calc(f)
            final = st_["short"] in ("FT", "AET", "PEN")
            mn = "Final" if final else ("Pauza" if st_["short"] == "HT" else f"{int(st_.get('elapsed') or 0)}'")
            chips = "".join(chip(l, c(p[k])) for l, k in (("0.5 pauza", "O05HT"), ("1.5 pauza", "O15HT"),
                                                          ("2.5 pauza", "O25HT"), ("GG pauza", "GGHT")))
            return (f"<div class='bp-card {'bp-gold' if starred else 'bp-blue'}'>"
                    f"<div class='bp-top'><span class='lv-min'>{_esc(mn)}</span><span>{_esc(f['league']['name'])}</span></div>"
                    f"<div class='lv-score'><span>{_esc(f['teams']['home']['name'])}</span>"
                    f"<b>{g.get('home', 0)} - {g.get('away', 0)}</b><span>{_esc(f['teams']['away']['name'])}</span></div>"
                    f"<div class='lv-chips'>{chips}</div></div>")

        st.caption("Pe fiecare pariu: sansa botului acum · cota corecta (✅ iesit, ❌ pierdut). Joaca doar daca Betfair LIVE "
                   "da PESTE cota corecta. Bifeaza ⭐ la meciurile pe care le joci: urca sus. Se actualizeaza singur la minut.")
        show = [f for f in fx if f["fixture"]["status"]["short"] == "1H" or f["fixture"]["id"] in marked]
        show += [f for f in extra if f["fixture"]["id"] in marked and f not in show]
        lv_how = st.radio("Sorteaza dupa", ["🕒 Minut", "📈 Sansa 0.5 pauza", "📈 Sansa 1.5 pauza"], horizontal=True,
                          key="sort_live")
        _mk = {"📈 Sansa 0.5 pauza": "O05HT", "📈 Sansa 1.5 pauza": "O15HT"}.get(lv_how)

        def _lv_key(f):
            if _mk:
                pv = calc(f)[0][_mk]
                return (f["fixture"]["id"] not in marked, -(pv if 0.005 < pv < 0.995 else -1))
            return (f["fixture"]["id"] not in marked, -(f["fixture"]["status"].get("elapsed") or 0))
        show.sort(key=_lv_key)
        new_marked = set()
        if show:
            mine_cards = []
            for f in show:
                fid = f["fixture"]["id"]
                star = st.checkbox(f"⭐ {title(f)}", value=fid in marked, key=f"lv_{fid}")
                if star:
                    new_marked.add(fid)
                    mine_cards.append(live_card(f, True))
                else:
                    st.markdown(live_card(f, False), unsafe_allow_html=True)
            if mine_cards:
                with mine_box:
                    st.markdown("**⭐ Meciurile mele**")
                    st.markdown("<div class='bp-grid'>" + "".join(mine_cards) + "</div>", unsafe_allow_html=True)
            if new_marked != marked:
                try:
                    st.query_params["m"] = ",".join(map(str, sorted(new_marked)))
                except Exception:
                    pass
        else:
            st.info("Acum nu se joaca niciun meci analizat de bot in prima repriza.")

        # ---- Yankee: 4 meciuri din prima repriza (11 pariuri: 6 duble, 4 triple, 1 de 4)
        st.subheader("🎰 Yankee recomandat (4 meciuri)")
        LAB = {"O05HT": "Over 0.5 pauza", "O15HT": "Over 1.5 pauza", "O25HT": "Over 2.5 pauza", "GGHT": "GG pauza"}
        cand = []
        for f in fx:
            st_ = f["fixture"]["status"]
            mn = int(st_.get("elapsed") or 0)
            if st_["short"] != "1H" or mn > 32:
                continue
            pr, _ = calc(f)
            opts_ = [(mk, pr[mk]) for mk in LAB if 0.45 <= pr.get(mk, 0) <= 0.8]
            if opts_:
                mk, pv = min(opts_, key=lambda x: abs(x[1] - 0.62))
                cand.append(dict(f=f, mk=mk, p=pv, mn=mn))
        cand.sort(key=lambda c: (-c["p"], c["mn"]))
        legs = cand[:4]
        if len(legs) < 4:
            st.info("Acum nu sunt 4 meciuri potrivite in primele 30 de minute. Se reface singur la fiecare minut.")
        else:
            cards([dict(ora=f"{c_['mn']}'", liga=c_["f"]["league"]["name"], meci=title(c_["f"]), pariu=LAB[c_["mk"]],
                        cota=f"{1 / c_['p']:.2f}", extra=[("Sansa", f"{c_['p']:.0%}"), ("Joaca doar peste cota", f"{1 / c_['p']:.2f}")])
                   for c_ in legs], "bp-gold")
            from itertools import combinations, product
            ps = [c["p"] for c in legs]
            os_ = [1 / c["p"] for c in legs]
            p_any, p_all, ev = 0.0, math.prod(ps), 0.0
            for outcome in product([0, 1], repeat=4):
                pr_ = math.prod(p if w else 1 - p for p, w in zip(ps, outcome))
                won = [i for i, w in enumerate(outcome) if w]
                ret = sum(math.prod(os_[i] for i in comb) for k in (2, 3, 4) for comb in combinations(won, k))
                if len(won) >= 2:
                    p_any += pr_
                ev += pr_ * ret
            full = sum(math.prod(os_[i] for i in comb) for k in (2, 3, 4) for comb in combinations(range(4), k))
            c1, c2, c3 = st.columns(3)
            c1.metric("Prinzi macar 2 din 4", f"{p_any:.0%}")
            c2.metric("Ies toate 4", f"{p_all:.0%}")
            c3.metric("Daca ies toate (la 1 per pariu)", f"{full:.1f} unitati")
            st.caption("Yankee = 11 pariuri (6 duble + 4 triple + 1 de 4 meciuri), miza x 11. Ex: £0.50 pe pariu = £5.50 in total. "
                       "Atentie: cu 2 din 4 iei inapoi doar o parte din bani; profit faci de obicei cu 3 sau 4 din 4. "
                       "Pune-l doar daca la Betfair fiecare cota e PESTE 'cota minima'. Lista se schimba pe masura ce trec minutele.")
    live_panel()

# ---------------------------------------------------------------- BILETUL MEU
with tab_bilet:
    st.subheader("Fa-ti biletul, botul il verifica")
    st.caption("Bifeaza ✔ in tabel. Biletul se aduna in bara din stanga (pe telefon: sageata > din stanga sus) "
               "si ramai in tabel. ✅ = cota Betfair peste cota corecta, ➖ = corect, ❌ = sub.")
    st.session_state.setdefault("bilet", [])

    PIETE = {"Over 1.5": "O15", "Over 2.5": "O25", "Over 3.5": "O35", "GG": "GG", "Gazde peste 1.5": "H15",
             "Oaspeti peste 1.5": "A15", "Over 0.5 pauza": "O05HT", "Over 1.5 pauza": "O15HT", "1": "1", "X": "X", "2": "2"}
    # filtrele se aplica doar cand apesi "Afiseaza" (pe telefon nu se mai reincarca la fiecare atingere)
    with st.form("filtre_bilet", border=True):
        alese = st.multiselect("Piete", list(PIETE),
                               default=["Over 1.5", "Over 2.5", "GG", "Gazde peste 1.5", "Oaspeti peste 1.5"], key="piete")
        f2, f3 = st.columns(2)
        ora_min = f2.selectbox("De la ora", [f"{h:02d}:00" for h in range(0, 24)], index=0, key="ora_min")
        ora_max = f3.selectbox("Pana la ora", [f"{h:02d}:59" for h in range(0, 24)], index=23, key="ora_max")
        cauta = st.text_input("Cauta echipa sau liga", "", key="cauta").strip().lower()
        g1, g2 = st.columns(2)
        doar_verzi = g1.checkbox("Doar ✅", value=True, key="verzi")
        mari = g2.checkbox("Doar ligi cunoscute", value=True, key="mari",
                           help="Fara tineret, amatori, rezerve: meciuri pe care uneori nu le gasesti in aplicatia Betfair.")
        st.form_submit_button("🔍 Afiseaza", type="primary", width="stretch", key="afiseaza")

    pool = [m for m in matches if ora_min <= m["kickoff"] <= ora_max and (not mari or picks.is_known(m))]
    opts = {}
    for m in sorted(pool, key=lambda m: (m["kickoff"], m["name"])):
        for mk in [PIETE[x] for x in alese] or BUILD_MARKETS:
            bl = picks.blend(m, mk)
            o = m["odds"]["best"].get(mk)
            if not bl or not o:
                continue
            opts[f"{m['fid']}:{mk}"] = (m, mk, bl[0], o[0])
    # ce e deja pe bilet ramane cunoscut chiar daca filtrele se schimba
    for k in st.session_state["bilet"]:
        if k not in opts:
            fid, mk = k.split(":")
            m = next((x for x in matches if str(x["fid"]) == fid), None)
            if m and m["odds"]["best"].get(mk) and picks.blend(m, mk):
                opts[k] = (m, mk, picks.blend(m, mk)[0], m["odds"]["best"][mk][0])

    # ---- propune (meciurile scoase de tine nu mai revin)
    try:
        scoase = {int(x) for x in st.query_params.get("xb", "").split(",") if x.strip().isdigit()}
    except Exception:
        scoase = set()
    prop = st.session_state.get("propus", [])
    acum = set(st.session_state["bilet"])
    noi = {int(k.split(":")[0]) for k in prop if k not in acum}
    if noi - scoase:
        scoase |= noi
        try:
            st.query_params["xb"] = ",".join(map(str, sorted(scoase)))
        except Exception:
            pass
        st.session_state["propus"] = [k for k in prop if k in acum]
    with st.expander("🤖 Propune-mi un bilet", expanded=False):
        c1, c2 = st.columns(2)
        tinta = c1.number_input("Cota dorita", 1.5, 200.0, 10.0, 0.5)
        maxl = c2.number_input("Maxim meciuri", 1, 12, 6)
        if st.button("Propune", width="stretch", key="propune"):
            baza = [m for m in pool if m["fid"] not in scoase]
            t = picks.build_ticket(baza, float(tinta), int(maxl))
            if not t:
                st.warning("Nu gasesc un bilet bun la cota asta. Incearca alta cota sau mai multe meciuri.")
            else:
                st.session_state["bilet"] = [f"{c['match']['fid']}:{c['mk']}" for c in t["legs"]]
                for k, c in zip(st.session_state["bilet"], t["legs"]):
                    opts.setdefault(k, (c["match"], c["mk"], c["p"], c["odds"]))
                st.session_state["propus"] = list(st.session_state["bilet"])
                st.rerun()
        if scoase:
            c1, c2 = st.columns([3, 1])
            c1.caption(f"🚫 {len(scoase)} meciuri scoase de tine nu mai sunt propuse.")
            if c2.button("Reseteaza", width="stretch", key="reset_scoase"):
                try:
                    del st.query_params["xb"]
                except Exception:
                    pass
                st.session_state["propus"] = []
                st.rerun()

    # ---- grila mare cu bife
    rows = []
    sel = set(st.session_state["bilet"])
    for k, (m, mk, p, o) in opts.items():
        e = p * o - 1
        mark = "✅" if e >= 0.03 else ("➖" if e >= 0 else "❌")
        txt = (m["name"] + " " + m["league"]).lower()
        if k not in sel and ((doar_verzi and mark != "✅") or (cauta and cauta not in txt) or not ora_min <= m["kickoff"] <= ora_max):
            continue
        rows.append({"✔": k in sel, "Ora": m["kickoff"], "Meci": m["name"], "Pariu": label(mk), "Cota": o,
                     "Sansa %": round(100 * p), "Cota corecta": round(1 / p, 2), "": mark, "Liga": m["league"], "_k": k})
    if rows:
        gdf = pd.DataFrame(rows).sort_values(["✔", "Ora", "Meci"], ascending=[False, True, True]).reset_index(drop=True)
        ed = st.data_editor(gdf, hide_index=True, width="stretch", height=650,
                            disabled=[c for c in gdf.columns if c != "✔"],
                            column_config={"_k": None, "✔": st.column_config.CheckboxColumn("✔", width="small"),
                                           "Cota": st.column_config.NumberColumn(format="%.2f"),
                                           "Cota corecta": st.column_config.NumberColumn(format="%.2f")})
        nou = [k for k in ed.loc[ed["✔"], "_k"]]
        if set(nou) != sel:
            st.session_state["bilet"] = nou
            st.rerun()
    else:
        st.info("Niciun pariu cu filtrele astea. Scoate 'Doar ✅' sau alege alte piete.")

    # ---- meciurile directe (H2H)
    with st.expander("🔍 Meciurile directe dintre doua echipe (scoruri, goluri, cornere, cartonase, suturi)"):
        alege = {f"{m['kickoff']} {m['name']}": m["fid"] for m in sorted(pool, key=lambda m: (m["kickoff"], m["name"]))}
        if not alege:
            st.caption("Niciun meci cu filtrele de mai sus.")
        else:
            nm = st.selectbox("Meciul", list(alege), key="h2h_meci")
            key = api_key()
            if not key:
                st.warning("Lipseste cheia API in Streamlit (Settings > Secrets).")
            elif st.button("Arata meciurile directe", key="h2h_btn"):
                with st.spinner("Caut meciurile directe..."):
                    try:
                        fx, full = h2h(key, alege[nm])
                    except Exception as ex:
                        fx, full = None, []
                        st.error(f"Nu am putut lua datele: {ex}")
                if fx and not full:
                    st.info("Echipele nu s-au mai intalnit (sau API-ul nu are meciurile).")
                if full:
                    rows, goals = h2h_rows(full)
                    hdf = pd.DataFrame(rows)
                    tot = [sum(map(int, r["Scor"].split("-"))) for r in rows if "None" not in r["Scor"]]
                    gg = sum(1 for r in rows if "None" not in r["Scor"] and all(int(x) > 0 for x in r["Scor"].split("-")))
                    st.write(f"**Ultimele {len(rows)} meciuri directe:** medie {sum(tot) / max(len(tot), 1):.1f} goluri pe meci · "
                             f"Over 2.5 in {sum(t > 2 for t in tot)} din {len(tot)} · GG in {gg} din {len(tot)}")
                    st.dataframe(hdf, hide_index=True, width="stretch")
                    st.markdown("**Cine a marcat si in ce minut:**")
                    for r, gl in zip(rows, goals):
                        st.write(f"- {r['Data']} · {r['Meci']} **{r['Scor']}**: " + (", ".join(gl) if gl else "fara goluri"))
                    st.caption("Atentie: meciurile directe sunt putine si vechi (alti jucatori, alti antrenori). "
                               "Ia-le ca informatie, nu ca regula.")

    # ---- biletul, in bara laterala (nu te scoate din grila)
    with st.sidebar:
        st.header("🎟️ Biletul meu")
        bilet = [k for k in st.session_state["bilet"] if k in opts]
        if not bilet:
            st.caption("Bifeaza meciuri in tabel sau apasa 'Propune'.")
        else:
            ps, os_, fids, slabe = [], [], [], []
            for k in bilet:
                m, mk, p, o = opts[k]
                cota = st.number_input(f"{m['kickoff']} {m['name']} · {label(mk)}", 1.01, 1000.0, float(o), 0.01,
                                       key=f"cota_{k}", help=f"Sansa {p:.0%}, cota corecta {1 / p:.2f}. Schimb-o daca la tine e alta.")
                ps.append(p)
                os_.append(cota)
                fids.append(m["fid"])
                if cota < 1 / p:
                    slabe.append(f"{m['name']} ({label(mk)})")
            p_tot, o_tot = math.prod(ps), math.prod(os_)
            st.metric("Cota bilet", f"{o_tot:.2f}")
            c1, c2 = st.columns(2)
            c1.metric("Iese o data din", f"{1 / p_tot:.0f}")
            c2.metric("Avantaj", f"{p_tot * o_tot - 1:+.0%}")
            miza = st.number_input("Miza (£)", 0.1, 1000.0, 2.0, 0.5, key="miza")
            st.write(f"Castig daca iese: **£{miza * o_tot:,.2f}** · cota corecta: **{1 / p_tot:.2f}**")
            if len(set(fids)) < len(fids):
                st.error("Ai acelasi meci de doua ori pe bilet.")
            if slabe:
                st.warning("Fara value (cota sub cota corecta): " + "; ".join(slabe))
            if len(bilet) > 8:
                st.warning(f"{len(bilet)} meciuri e mult; 4-6 e mai sanatos.")
            if not slabe and len(set(fids)) == len(fids) and p_tot * o_tot > 1:
                st.success("Biletul are avantaj. Baga miza mica.")
            if st.button("🗑️ Goleste biletul", width="stretch", key="goleste"):
                st.session_state["bilet"] = []
                st.session_state["propus"] = []
                st.rerun()

# ---------------------------------------------------------------- JURNAL
with tab_jurnal:
    pk = load_csv("picks.csv")
    tk = load_csv("tickets.csv")

    def stat_cards(items):
        """items: (titlu, valoare mare, linie mica, culoare)"""
        st.markdown("<div class='bp-grid'>" + "".join(
            f"<div class='bp-card {col}'><div class='bp-top'><span>{_esc(t)}</span></div>"
            f"<div class='bp-odds' style='margin:4px 0'>{_esc(v)}</div><div class='bp-meta'>{small}</div></div>"
            for t, v, small, col in items) + "</div>", unsafe_allow_html=True)

    if pk.empty:
        st.info("Jurnalul porneste de azi. Rezultatele apar a doua zi dimineata.")
    else:
        pk["profit"] = pd.to_numeric(pk["profit"], errors="coerce")
        done = pk[pk["result"].isin(["iesit", "pierdut"])]
        st.subheader("📒 Cum merge botul")
        items = []
        for kind, nume in (("top", "⭐ TOP"), ("value", "💎 Value"), ("sigur", "🛡️ Sigure"), ("bomba HT/FT", "💣 Bombe HT/FT"),
                           ("bomba scor", "💣 Bombe scor")):
            x = done[done["kind"] == kind]
            if x.empty:
                continue
            prof = x["profit"].sum()
            won = int((x["result"] == "iesit").sum())
            clv = pd.to_numeric(x.get("clv"), errors="coerce").dropna()
            items.append((nume, f"{prof:+.1f} u", f"<span>Iesite <b>{won}/{len(x)}</b></span><span>CLV <b>"
                          + (f"{clv.mean():+.1%}" if len(clv) else "-") + "</b></span>",
                          "bp-green" if prof >= 0 else "bp-red"))
        stat_cards(items)

        st.subheader("Ultimele zile")
        days = []
        for d, x in sorted(done.groupby("date"), reverse=True)[:7]:
            prof = x["profit"].sum()
            won = int((x["result"] == "iesit").sum())
            tp = x[x["kind"] == "top"]
            days.append((d, f"{prof:+.1f} u", f"<span>Iesite <b>{won}/{len(x)}</b></span>"
                         f"<span>TOP <b>{int((tp['result'] == 'iesit').sum())}/{len(tp)}</b></span>",
                         "bp-green" if prof >= 0 else "bp-red"))
        stat_cards(days)

        last = sorted(done["date"].unique())[-1] if len(done) else None
        if last:
            st.subheader(f"Pariurile din {last}")
            x = done[(done["date"] == last) & done["kind"].isin(["top", "value", "sigur"])].sort_values("kickoff")
            cards([dict(ora=r.kickoff, liga=r.league, meci=r.match, pariu=label(r.market), cota=f"{r.odds:.2f}",
                        extra=[("Tip", r.kind), ("Rezultat", "✅ iesit" if r.result == "iesit" else "❌ pierdut"),
                               ("Profit", f"{r.profit:+.2f}")])
                   for r in x.itertuples()][:40], "bp-blue")
        with st.expander("Tot istoricul (tabel)"):
            show = pk.sort_values(["date", "kickoff"], ascending=[False, True]).head(300).copy()
            show["Piata"] = show["market"].map(label)
            show["Sansa %"] = (100 * show["p"]).round()
            show = show.rename(columns={"date": "Data", "kickoff": "Ora", "match": "Meci", "kind": "Tip", "odds": "Cota",
                                        "result": "Rezultat", "profit": "Profit", "close_odds": "Cota la start"})
            st.dataframe(show[["Data", "Ora", "Meci", "Tip", "Piata", "Sansa %", "Cota", "Cota la start", "Rezultat", "Profit"]],
                         hide_index=True, width="stretch")
    if not tk.empty:
        with st.expander("Biletele botului"):
            tk2 = tk.copy()
            tk2["Meciuri"] = tk2["legs"].map(lambda s_: " + ".join(f"{l['match']} ({label(l['market'])})" for l in json.loads(s_)))
            st.dataframe(tk2.rename(columns={"date": "Data", "target": "Tinta", "odds": "Cota", "result": "Rezultat"})
                         [["Data", "Tinta", "Cota", "Meciuri", "Rezultat"]], hide_index=True, width="stretch")

    # ---- biletele jucate de Urs (scrise de mana in data/bilete_urs.csv)
    bu = load_csv("bilete_urs.csv")
    if not bu.empty:
        st.subheader("🎟️ Biletele lui Urs (bani reali)")
        for c_ in ("miza", "incasat", "ar_fi_platit", "cota"):
            bu[c_] = pd.to_numeric(bu[c_], errors="coerce")
        items = []
        for src, g in bu.groupby("sursa", sort=False):
            kn = g.dropna(subset=["incasat"])
            prof = kn["incasat"].sum() - kn["miza"].sum()
            items.append((src, f"£{prof:+.2f}", f"<span>Pus <b>£{kn['miza'].sum():.2f}</b></span>"
                          f"<span>Incasat <b>£{kn['incasat'].sum():.2f}</b></span><span>Bilete <b>{len(g)}</b></span>",
                          "bp-green" if prof >= 0 else "bp-red"))
        stat_cards(items)
        col = {"castigat": "bp-green", "cash out": "bp-gold", "pierdut": "bp-red"}
        st.markdown("<div class='bp-grid'>" + "".join(
            f"<div class='bp-card {col.get(r.rezultat, 'bp-blue')}'><div class='bp-top'><span>{_esc(r.data)}</span>"
            f"<span>{_esc(r.sursa)}</span></div><div class='bp-match'>{_esc(r.bilet)}</div>"
            f"<div class='bp-row'><span class='bp-bet'>{_esc(r.rezultat)}</span><span class='bp-odds'>"
            f"{'£%.2f' % r.incasat if r.incasat == r.incasat else '-'}<small>din £{r.miza:.2f}</small></span></div>"
            f"<div class='bp-flag'>{_esc(r.meciuri)}</div></div>"
            for r in bu.sort_values("data", ascending=False).itertuples()) + "</div>", unsafe_allow_html=True)


# ---------------------------------------------------------------- YANKEE PE SCORURI COMBINATE
@st.cache_data(ttl=600, show_spinner="Calculez scorurile...")
def scor_candidates(updated, fids):
    ms = [m for m in matches if m["fid"] in set(fids)]
    return [dict(fid=r["match"]["fid"], kickoff=r["match"]["kickoff"], name=r["match"]["name"], league=r["match"]["league"],
                 lams=r["lams"], groups=r["groups"]) for r in scoruri.candidates(ms)]


with tab_scor:
    st.subheader("🎯 Yankee pe scoruri combinate")
    st.caption("Piata Betfair 'Correct Score Combinations' (ex. 'gazdele 2-1, 3-1 sau 4-1'). Doar ligile mari: cupele europene, Premier League, "
               "La Liga, Serie A, Bundesliga (DE si AT), Ligue 1, Liga 1, Scotia, Portugalia, Danemarca, Norvegia, Polonia, Turcia, "
               "nationale (Euro, Mondial, Nations League). Doar meciuri care n-au inceput. Botul calculeaza sansa fiecarei grupe si cota corecta; tu scrii cota Betfair.")
    st.warning("Atentie: la piata asta Betfair pune marja mare (~20%, fata de ~5% la 1X2). Joaca o grupa doar cand cota Betfair "
               "e PESTE cota corecta (verde). Yankee = 11 pariuri: 6 duble, 4 triple, 1 de 4. Cu 1 sau 0 iesite pierzi tot.")
    sc = scor_candidates(data["updated"], tuple(m["fid"] for m in matches))
    if not sc:
        st.info("Azi nu mai sunt meciuri din ligile mari care n-au inceput.")
    else:
        sc_how = st.radio("Sorteaza dupa", ["📈 Sansa %", "🕒 Ora"], horizontal=True, key="sort_scor")
        sc_show = sorted(sc[:15], key=lambda r: r["kickoff"]) if sc_how == "🕒 Ora" else sc[:15]
        cards([dict(ora=r["kickoff"], liga=r["league"], meci=r["name"], pariu=r["groups"][0][1],
                    cota=f"{1 / r['groups'][0][2]:.2f}",
                    extra=[("Sansa", f"{100 * r['groups'][0][2]:.0f}%"),
                           ("A doua", f"{r['groups'][1][1]} · {1 / r['groups'][1][2]:.2f}")]) for r in sc_show], "bp-blue")
        st.caption("Pe carduri: cota CORECTA (a botului). Joaca doar daca Betfair da peste ea.")
        names = {f"{r['kickoff']} {r['name']}": r for r in sc}
        chosen = st.multiselect("Alege 4 meciuri pentru Yankee", list(names), default=list(names)[:4], max_selections=4,
                                key="scor_sel")
        sel = []
        for nm in chosen:
            r = names[nm]
            c1, c2, c3 = st.columns([3, 1, 1])
            opts = [f"{lbl} · cota corecta {1 / p:.2f}" for _, lbl, p in r["groups"]]
            gi = c1.selectbox(nm, range(len(opts)), format_func=lambda i, o=opts: o[i], key=f"scor_g_{r['fid']}")
            p = r["groups"][gi][2]
            o = c2.number_input("Cota Betfair", min_value=0.0, value=0.0, step=0.25, key=f"scor_o_{r['fid']}")
            if o > 1:
                ok = p * o >= 1
                c3.markdown(f"{'🟢' if ok else '🔴'} **{p * o - 1:+.0%}**<br><small>avantaj</small>", unsafe_allow_html=True)
            sel.append((p, o))
        if len(sel) == 4:
            if any(o <= 1 for _, o in sel):
                st.info("Scrie cotele Betfair la toate 4 ca sa vezi cat poti castiga.")
            else:
                stake = st.number_input("Miza pe linie (£)", min_value=0.05, value=0.25, step=0.05, key="scor_stake")
                y = scoruri.yankee(sel)
                tot = y["lines"] * stake
                m1, m2, m3 = st.columns(3)
                m1.metric("Pui in total", f"£{tot:.2f}", f"11 x £{stake:.2f}")
                m2.metric("Sansa sa iesi pe plus", f"{y['p_profit']:.0%}")
                m3.metric("Castig mediu pe termen lung", f"£{(y['ev'] - y['lines']) * stake:+.2f}")
                st.dataframe(pd.DataFrame([{"Cate ies": k, "Sansa %": round(100 * v[0], 1), "Primesti £": round(v[1] * stake, 2),
                                            "Profit £": round(v[1] * stake - tot, 2)} for k, v in sorted(y["by_wins"].items())]),
                             hide_index=True, width="stretch")
                if y["ev"] < y["lines"]:
                    st.caption("🔴 Cu cotele astea, pe termen lung pierzi (cotele sunt sub cele corecte). Joaca doar de distractie.")
                else:
                    st.caption("🟢 Cotele sunt peste cele corecte: pe termen lung ar trebui sa iasa pe plus. Tot mize mici!")

        # ---- varianta 16 bilete: 2 grupe de scoruri pe fiecare din cele 4 meciuri, toate combinatiile de cate 4
        st.divider()
        st.markdown("### 🧮 16 bilete: 2 scoruri pe fiecare meci")
        st.caption("La fiecare din cele 4 meciuri alegi 2 grupe de scoruri. Se fac toate cele 16 bilete de cate 4 meciuri "
                   "(2 x 2 x 2 x 2). Daca la fiecare meci iese una din cele 2 grupe, exact un bilet e castigator. "
                   "Pe Betfair le pui ca 16 bilete separate (acumulatoare de 4).")
        if len(chosen) != 4:
            st.info("Alege mai sus exact 4 meciuri.")
        else:
            pairs = []
            for nm in chosen:
                r = names[nm]
                opts = [f"{lbl} · corecta {1 / p:.2f}" for _, lbl, p in r["groups"]]
                st.markdown(f"**{nm}**")
                ca, cb, cc, cd = st.columns([3, 1, 3, 1])
                ga = ca.selectbox("Scorul 1", range(len(opts)), index=0, format_func=lambda i, o=opts: o[i],
                                  key=f"x16_ga_{r['fid']}")
                oa = cb.number_input("Cota", min_value=0.0, value=0.0, step=0.25, key=f"x16_oa_{r['fid']}")
                gb = cc.selectbox("Scorul 2", range(len(opts)), index=1, format_func=lambda i, o=opts: o[i],
                                  key=f"x16_gb_{r['fid']}")
                ob = cd.number_input("Cota ", min_value=0.0, value=0.0, step=0.25, key=f"x16_ob_{r['fid']}")
                pairs.append([(r["groups"][ga][1], r["groups"][ga][2], oa), (r["groups"][gb][1], r["groups"][gb][2], ob)])
            if any(ga_ == gb_ for ga_, gb_ in [(p_[0][0], p_[1][0]) for p_ in pairs]):
                st.warning("La un meci ai ales de doua ori acelasi scor.")
            elif any(o <= 1 for pr in pairs for _, _, o in pr):
                st.info("Scrie toate cele 8 cote Betfair ca sa vezi biletele.")
            else:
                st16 = st.number_input("Miza pe bilet (£)", min_value=0.05, value=0.50, step=0.05, key="x16_stake")
                import itertools as _it
                tix = []
                for combo in _it.product(*pairs):
                    odds = math.prod(c[2] for c in combo)
                    prob = math.prod(c[1] for c in combo)
                    tix.append({"Bilet": " | ".join(c[0] for c in combo), "Cota": round(odds, 2),
                                "Castig £": round(odds * st16, 2), "Sansa %": round(100 * prob, 2)})
                tix.sort(key=lambda t: t["Cota"])
                tot = 16 * st16
                p_any = math.prod(pr[0][1] + pr[1][1] for pr in pairs)
                ev = sum(t["Castig £"] * t["Sansa %"] / 100 for t in tix)
                m1, m2, m3, m4 = st.columns(4)
                m1.metric("Pui in total", f"£{tot:.2f}", f"16 x £{st16:.2f}")
                m2.metric("Sansa sa iasa un bilet", f"{p_any:.1%}")
                m3.metric("Castig minim / maxim", f"£{tix[0]['Castig £']:.0f} / £{tix[-1]['Castig £']:.0f}")
                m4.metric("Castig mediu pe termen lung", f"£{ev - tot:+.2f}")
                st.dataframe(pd.DataFrame(tix), hide_index=True, width="stretch", height=600)
                st.caption("Biletul cu cota cea mai mica e cel mai probabil. Daca si cel mai mic castig e sub "
                           f"£{tot:.2f}, chiar si cand iese un bilet poti fi pe minus.")


# ---------------------------------------------------------------- LOTTO NEW YORK
with tab_lotto:
    st.subheader("🎱 New York Lotto (Betfred, 7 bile)")
    p = DATA / "lotto" / "next.json"
    if not p.exists():
        st.info("Inca nu sunt numere. Se fac joia si duminica dimineata.")
    else:
        lj = json.loads(p.read_text())
        st.caption(f"Ultima extragere ({lj['last_draw']}): {' - '.join(map(str, lj['last_nums']))} + bonus {lj['last_bonus']} · "
                   f"actualizat {lj['updated']}. Pariezi pana la 00:01, extragerea e la 01:15 (noaptea de miercuri/joi si sambata/duminica).")
        st.markdown("**Pachetul tau: 2 numere x £1 · 3 numere x 50p · 4 numere x 50p = £2 (7 Ball Draw)**")
        rows = []
        for strat, four in lj["next"].items():
            rows.append({"Strategie": strat, "2 numere (£1)": f"{four[0]} - {four[1]}",
                         "3 numere (50p)": " - ".join(map(str, four[:3])), "4 numere (50p)": " - ".join(map(str, four))})
        st.dataframe(pd.DataFrame(rows), hide_index=True, width="stretch")
        st.markdown(f"**Cum ar fi iesit din {lj['test_from']} pana azi** ({lj['backtest']['calde']['extrageri']} extrageri, £2 pe extragere):")
        st.dataframe(pd.DataFrame([{"Strategie": k, "Pus £": v["pus"], "Primit £": v["primit"], "Profit £": v["profit"],
                                    "Prinse 2": v["h2"], "Prinse 3": v["h3"], "Prinse 4": v["h4"]}
                                   for k, v in lj["backtest"].items()]), hide_index=True, width="stretch")
        st.caption("Atentie: bilele n-au memorie. O strategie iese 'pe plus' in trecut de obicei dintr-un singur castig mare norocos. "
                   "Platile Betfred sunt sub cotele corecte, deci pe termen lung casa castiga. Joaca doar bani de distractie.")
