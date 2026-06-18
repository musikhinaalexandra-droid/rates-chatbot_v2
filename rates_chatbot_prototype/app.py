from __future__ import annotations
import re
from pathlib import Path
from io import BytesIO
from typing import Any, Dict, List, Optional
import pandas as pd
import streamlit as st
from rapidfuzz import fuzz, process
import openpyxl

APP_DIR = Path(__file__).parent
WORKBOOK = APP_DIR / "Test.xlsm"

st.set_page_config(page_title="Rates Assistant", layout="wide")

# ----------------------------- Data loading -----------------------------
def clean(x):
    if x is None:
        return ""
    s = str(x).replace("\n", " ").strip()
    s = re.sub(r"\s+", " ", s)
    return s

def norm(s: str) -> str:
    s = clean(s).lower()
    s = s.replace("&", " and ")
    s = re.sub(r"[^a-z0-9]+", " ", s)
    return re.sub(r"\s+", " ", s).strip()

def normalise_banded(label: Any) -> str:
    s = clean(label)
    if not s or s == "0":
        return ""
    if norm(s) in {"mid associate", "middle associate"}:
        return "Middle Associate"
    if norm(s) == "premium partner":
        return "Premium Partner"
    return s[:1].upper() + s[1:] if s else s

def canonical_card_name(name: Any) -> str:
    """Return the user-facing canonical rate-card name.

    The workbook contains line breaks and qualifiers such as
    'Paris (Excl. Project Finance)' and 'Paris Project Finance (WWPG)'.
    Internally we normalize these so matching and table generation use the same names
    users naturally type and select.
    """
    s = clean(name)
    n = norm(s)
    mapping = {
        "paris excl project finance": "Paris",
        "paris project finance wwpg": "Paris Project Finance",
        "london private equity": "London Private Equity",
        "brussels antitrust": "Brussels Antitrust",
        "dubai and abu dhabi": "Dubai & Abu Dhabi",
        "luxembourg premium": "Luxembourg Premium",
    }
    return mapping.get(n, s)

def parse_currency_from_title(title: str, fallback="USD") -> str:
    t = clean(title).upper()
    if "LOCAL" in t:
        return "Local"
    for c in ["USD", "GBP", "EUR"]:
        if c in t:
            return c
    return fallback

@st.cache_data(show_spinner=False)
def load_data(path: str) -> Dict[str, Any]:
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    gl_records=[]
    diff_records=[]
    rank_pqe={}

    # GL blocks
    ws = wb["CY26 GL rates"]
    gl_starts=[]
    for r in range(1, ws.max_row+1):
        b=clean(ws.cell(r,2).value)
        if "Guideline Rates CY2026" in b:
            gl_starts.append(r)
    for start in gl_starts:
        block_cur = parse_currency_from_title(clean(ws.cell(start,2).value)+" "+clean(ws.cell(start,3).value), "Local")
        header_row=start+2
        currency_row=start+3
        data_start=start+4
        offices=[]
        for c in range(5, ws.max_column+1):
            office=canonical_card_name(ws.cell(header_row,c).value)
            if office:
                offices.append((c, office, clean(ws.cell(start+1,c).value), clean(ws.cell(currency_row,c).value) or block_cur))
        for r in range(data_start, min(data_start+24, ws.max_row+1)):
            detailed=clean(ws.cell(r,2).value)
            if not detailed:
                continue
            pqe=clean(ws.cell(r,3).value)
            banded=normalise_banded(ws.cell(r,4).value)
            if detailed and pqe:
                rank_pqe[norm(detailed)] = pqe
            for c, office, region, cell_cur in offices:
                val=ws.cell(r,c).value
                if val is None or clean(val)=="":
                    continue
                cur = cell_cur if block_cur == "Local" else block_cur
                gl_records.append({"source":"Guideline", "rate_card": office, "region": region, "currency": cur, "currency_group": block_cur, "detailed_rank": detailed, "pqe": pqe, "banded_rank": banded, "rate": val})

    # Differentiated blocks
    ws = wb["CY26 - Differentiated rates"]
    diff_starts=[]
    for r in range(1, ws.max_row+1):
        b=clean(ws.cell(r,2).value)
        if "Differentiated Ratecard" in b:
            diff_starts.append(r)
    for start in diff_starts:
        title=clean(ws.cell(start,2).value)+" "+clean(ws.cell(start,4).value)
        block_cur=parse_currency_from_title(title, "USD")
        header_row=start+2
        data_start=start+3
        offices=[]
        for c in range(5, 13):
            office=canonical_card_name(ws.cell(header_row,c).value)
            if office:
                offices.append((c, office))
        for r in range(data_start, min(data_start+23, ws.max_row+1)):
            detailed=clean(ws.cell(r,2).value)
            if not detailed:
                continue
            pqe=clean(ws.cell(r,3).value)
            banded=normalise_banded(ws.cell(r,4).value)
            if detailed and pqe:
                rank_pqe[norm(detailed)] = pqe
            for c, office in offices:
                val=ws.cell(r,c).value
                if val is None or clean(val)=="":
                    continue
                diff_records.append({"source":"Differentiated", "rate_card": office, "region":"", "currency": block_cur, "currency_group": block_cur, "detailed_rank": detailed, "pqe": pqe, "banded_rank": banded, "rate": val})

    # Individual
    ind=[]
    ws = wb["Individual rates"]
    headers=[clean(ws.cell(1,c).value) for c in range(1, ws.max_column+1)]
    for r in range(2, ws.max_row+1):
        row={headers[c-1]: ws.cell(r,c).value for c in range(1, ws.max_column+1)}
        if clean(row.get("Fee Earner Name")):
            ind.append(row)

    all_cards=sorted(set([r["rate_card"] for r in gl_records] + [r["rate_card"] for r in diff_records]))
    return {"gl":gl_records,"diff":diff_records,"individual":ind,"cards":all_cards,"rank_pqe":rank_pqe}

DATA = load_data(str(WORKBOOK))

# ----------------------------- Matching -----------------------------
ALIASES = {
    "london pe": "London Private Equity", "london private equity": "London Private Equity",
    "dubai": "Dubai & Abu Dhabi", "abu dhabi": "Dubai & Abu Dhabi", "dubai and abu dhabi": "Dubai & Abu Dhabi",
    "uae pe": "UAE - PE", "uae private equity": "UAE - PE",
    "regional apac": "Regional APAC", "apac regional": "Regional APAC",
    "wwpg": "WWPG", "funds": "Funds Rate Card", "funds rate card":"Funds Rate Card",
    "ce antitrust":"CE Antitrust", "regional ce":"Regional CE", "apac pe":"APAC PE/Premium", "apac premium":"APAC PE/Premium",
    "paris pf":"Paris Project Finance", "paris project finance":"Paris Project Finance",
    "brussels antitrust":"Brussels Antitrust", "amsterdam tax":"Amsterdam Tax",
    "luxemburg":"Luxembourg", "luxembrg":"Luxembourg", "luxemboug":"Luxembourg",
    "luxembourg premium":"Luxembourg Premium", "lux premium":"Luxembourg Premium",
}
COUNTRY_OPTIONS = {
    "france": ["Paris", "Paris Project Finance"], "netherlands": ["Amsterdam", "Amsterdam Tax"],
    "holland": ["Amsterdam", "Amsterdam Tax"], "belgium": ["Brussels", "Brussels Antitrust"],
    "uk": ["London", "London Private Equity"], "united kingdom": ["London", "London Private Equity"],
    "uae": ["Dubai & Abu Dhabi", "UAE - PE"], "emirates": ["Dubai & Abu Dhabi", "UAE - PE"],
}

CITY_ALIASES = {
    # city/country inference for offices that are listed by country or broader rate card
    "berlin": "Germany", "frankfurt": "Germany", "munich": "Germany", "dusseldorf": "Germany", "hamburg": "Germany",
    "madrid": "Spain", "barcelona": "Spain",
    "milan": "Italy", "rome": "Italy",
    "beijing": "China", "shanghai": "China",
    "sydney": "Australia", "perth": "Australia", "melbourne": "Australia",
    "tokyo": "Tokyo",
    "hong kong": "Hong Kong",
    "singapore": "Singapore",
    "bucharest": "Bucharest",
    "casablanca": "Casablanca",
    "istanbul": "Istanbul",
    "prague": "Prague",
    "warsaw": "Warsaw",
    "newcastle": "Newcastle",
    "luxembourg city": "Luxembourg",
}
AMBIGUOUS_BASES = {
    "amsterdam": ["Amsterdam", "Amsterdam Tax"],
    "brussels": ["Brussels", "Brussels Antitrust"],
    "london": ["London", "London Private Equity"],
    "paris": ["Paris", "Paris Project Finance"],
    "luxembourg": ["Luxembourg", "Luxembourg Premium"],
}

def available_cards(source: Optional[str]=None):
    recs = DATA['diff'] if source == 'Differentiated' else DATA['gl'] if source == 'Guideline' else DATA['gl'] + DATA['diff']
    return sorted(set(r['rate_card'] for r in recs))

def office_search_phrases(text: str) -> List[str]:
    """Return likely office fragments so fuzzy matching is not diluted by the full sentence."""
    n = norm(text)
    phrases = [text, n]
    # common patterns: rates for X, card for X, in X, office X
    for pat in [r"(?:rates?|card|rate card)\s+for\s+(.+)", r"\bfor\s+(.+)", r"\bin\s+(.+)", r"office\s+(.+)"]:
        m = re.search(pat, n)
        if m:
            frag = m.group(1)
            # strip trailing instructions that are not office names
            frag = re.split(r"\b(?:with|in|using|as|detailed|banded|discount|usd|gbp|gpb|eur|local)\b", frag)[0].strip()
            if frag:
                phrases.append(frag)
    # keep unique non-empty phrases, longest useful fragments first
    out=[]
    for ph in phrases:
        ph=clean(ph)
        if ph and ph not in out:
            out.append(ph)
    return out

def find_card(text: str, source: Optional[str]=None):
    t=norm(text)
    # all offices
    if re.search(r"\ball\s+(office|offices|rate cards?|cards)\b", t):
        return {"all_offices": True, "card": None, "options": []}
    # city aliases such as Berlin -> Germany. The workbook uses some country-level
    # rate cards, so city names need to be mapped before generic fuzzy matching.
    for k, v in sorted(CITY_ALIASES.items(), key=lambda kv: len(kv[0]), reverse=True):
        if re.search(rf"\b{re.escape(norm(k))}\b", t):
            return {"all_offices": False, "card": v, "options": []}

    # country aliases, including typo-tolerant matching.
    # A country-like typo such as "fracne" should ask Paris vs Paris Project Finance,
    # not silently fall back to the previous selected office or a random fuzzy office like Tokyo.
    for k, opts in COUNTRY_OPTIONS.items():
        if re.search(rf"\b{re.escape(k)}\b", t):
            return {"all_offices": False, "card": None, "options": opts}

    # Fuzzy city/country matching against likely office fragments only.
    city_keys = list(CITY_ALIASES.keys())
    for phrase in office_search_phrases(text):
        ph = norm(phrase)
        if len(ph) < 4:
            continue
        mt = process.extractOne(ph, city_keys, scorer=fuzz.WRatio)
        if mt and mt[1] >= 84:
            return {"all_offices": False, "card": CITY_ALIASES[mt[0]], "options": []}

    # Fuzzy country matching against likely office fragments only.
    # This catches "fracne" -> France and "netherlnds" -> Netherlands while avoiding
    # short/meaningless replies during a pending clarification.
    country_keys = list(COUNTRY_OPTIONS.keys())
    for phrase in office_search_phrases(text):
        ph = norm(phrase)
        if len(ph) < 4:
            continue
        mt = process.extractOne(ph, country_keys, scorer=fuzz.WRatio)
        if mt and mt[1] >= 82:
            return {"all_offices": False, "card": None, "options": COUNTRY_OPTIONS[mt[0]]}
    # explicit aliases first, including common typos
    for k,v in sorted(ALIASES.items(), key=lambda kv: len(kv[0]), reverse=True):
        if re.search(rf"\b{re.escape(norm(k))}\b", t):
            return {"all_offices": False, "card": v, "options": []}
    # ambiguous base only if exact-ish base and no qualifier
    for k, opts in AMBIGUOUS_BASES.items():
        if re.search(rf"\b{re.escape(k)}\b", t):
            return {"all_offices": False, "card": None, "options": opts}

    cards=available_cards(source)
    best=None
    for phrase in office_search_phrases(text):
        matches=process.extract(phrase, cards, scorer=fuzz.WRatio, limit=3)
        if not matches:
            continue
        if best is None or matches[0][1] > best[0][1]:
            best=matches
    if best:
        top=best[0]
        second_score=best[1][1] if len(best)>1 else 0
        # Accept clear typos such as "luxembrg" -> Luxembourg, but do not turn unrelated text into a random office.
        if top[1] >= 74 and (top[1] - second_score) >= 7:
            return {"all_offices": False, "card": top[0], "options": []}
        # If the typo could genuinely mean more than one related card, ask the user.
        close=[m[0] for m in best if m[1] >= 72]
        if len(close) > 1:
            return {"all_offices": False, "card": None, "options": close}
    return {"all_offices": False, "card": None, "options": []}



def split_office_items(text: str) -> List[str]:
    """Extract multiple office/country items from prompts like
    'prepare a rate card for Germany, France, UK and Hong Kong'.
    Keeps comma separators before normalising, so items do not merge together.
    """
    raw = clean(text).lower().replace("&", " and ")
    # Keep commas/semicolons as separators but normalize other punctuation to spaces.
    raw = re.sub(r"[^a-z0-9,;]+", " ", raw)
    m = re.search(r"(?:for|in)\s+(.+)$", raw)
    frag = m.group(1) if m else raw
    frag = re.split(r"\b(?:with|using|as|detailed|banded|discount|usd|gbp|gpb|eur|local|currency|currencies)\b", frag)[0]
    frag = frag.replace("united kingdom", "uk")
    parts = re.split(r"\s*,\s*|\s*;\s*|\s+and\s+", frag)
    cleaned=[]
    stop={"rate", "rates", "card", "office", "offices", "all", "for", "in", "the", "a", "an", "please", "prepare", "create", "show", "me"}
    for part in parts:
        toks=[t for t in norm(part).split() if t not in stop]
        val=" ".join(toks).strip()
        if len(val) >= 2 and val not in cleaned:
            cleaned.append(val)
    return cleaned

def find_multiple_cards(text: str, source: Optional[str]=None):
    """Resolve multi-office/country requests without stopping at the first match."""
    n = norm(text)
    items = split_office_items(text)
    if len(items) < 2 and not re.search(r",|\band\b", n):
        return {"cards": [], "pending": [], "found_any": False}
    cards=[]
    pending=[]
    for item in items:
        if not item:
            continue
        cm = find_card(item, source)
        if cm.get('all_offices'):
            return {"all_offices": True, "cards": [], "pending": [], "found_any": True}
        if cm.get('card'):
            if cm['card'] not in cards:
                cards.append(cm['card'])
        elif cm.get('options'):
            pending.append({"item": item, "options": cm['options']})
        else:
            mt = process.extractOne(item, available_cards(source), scorer=fuzz.WRatio)
            if mt and mt[1] >= 78:
                if mt[0] not in cards:
                    cards.append(mt[0])
            else:
                pending.append({"item": item, "options": []})
    return {"cards": cards, "pending": pending, "found_any": bool(cards or pending)}


def ask_next_multi_clarification():
    pending_multi = st.session_state.get('pending_multi') or []
    if not pending_multi:
        return False
    first = pending_multi[0]
    opts = first.get('options') or []
    if opts:
        st.session_state.pending={"field":"multi_card", "options":opts}
        add_message("assistant", f"For **{first.get('item')}**, which rate card should I use?", choices=opts)
    else:
        st.session_state.pending={"field":"multi_card_text", "options":[]}
        add_message("assistant", f"I couldn’t confidently match **{first.get('item')}**. Could you type the office or rate card for that one?")
    return True

def extract_discount(t: str):
    m=re.search(r"(\d+(?:\.\d+)?)\s*%", t)
    return float(m.group(1)) if m else None

def extract_currency(t: str):
    n=norm(t).upper()
    if "GPB" in n: return "GBP"
    for cur in ["USD","GBP","EUR"]:
        if re.search(rf"\b{cur}\b", n): return cur
    if "LOCAL" in n or "LOCAL CURRENCY" in n: return "Local"
    return None

def extract_card_type(t: str):
    n=norm(t)
    if "blended" in n: return "banded"  # user confirmed as typo
    if "banded" in n or "band " in n: return "banded"
    if "detailed" in n or "detail" in n: return "detailed"
    return None

def extract_source(t: str):
    n=norm(t)
    if any(x in n for x in ["differentiated", "regional", "uae pe", "apac pe", "funds"]):
        return "Differentiated"
    if any(x in n for x in ["guideline", "standard", "gl"]):
        return "Guideline"
    return None

def is_new_request(text: str):
    n=norm(text)
    if any(p in n for p in ["same", "instead", "change", "version", "now", "with discount", "apply"]):
        # could still be a new request if it names a new geography/card explicitly
        if any(word in n for word in ["france","germany","apac","amsterdam","london","dubai","all offices"]):
            return True
        return False
    return any(p in n for p in ["show", "prepare", "create", "put together", "rates for", "rate card", "what is", "find"])

def is_modification(text: str):
    n=norm(text)
    return any(p in n for p in ["same", "instead", "version", "now", "change", "apply", "with "]) and not is_new_request(text)


# Fuzzy dictionaries for rank and currency/entity matching.
# These are intentionally broad so typos do not send the assistant into the wrong workflow.
RANK_ALIASES = {
    "premium partner": "Premium Partner", "prem partner": "Premium Partner", "premimum partner": "Premium Partner",
    "equity partner": "Equity Partner", "eq partner": "Equity Partner", "equity partnr": "Equity Partner",
    "partner": "Partner", "parnter": "Partner", "partnr": "Partner", "patner": "Partner", "prtner": "Partner",
    "counsel": "Counsel", "councel": "Counsel", "council": "Counsel",
    "senior associate": "Senior Associate", "sr associate": "Senior Associate", "snr associate": "Senior Associate", "sen associate": "Senior Associate",
    "middle associate": "Middle Associate", "mid associate": "Middle Associate", "m associate": "Middle Associate",
    "junior associate": "Junior Associate", "jr associate": "Junior Associate", "jnr associate": "Junior Associate",
    "trainee": "Trainee", "trainnee": "Trainee",
    "paralegal": "Paralegal", "para legal": "Paralegal",
    "legal project manager": "Legal Project Manager", "lpm": "Legal Project Manager",
    "senior legal project manager": "Senior Legal Project Manager", "slpm": "Senior Legal Project Manager",
    "legal project analyst": "Legal Project Analysts", "legal project analysts": "Legal Project Analysts",
}

def rank_search_phrases(text: str) -> List[str]:
    """Extract likely rank fragments from natural language.

    This prevents a full sentence such as 'rate for a parnter in london' being
    fuzzily compared to rank names as a whole. We isolate 'parnter' and match it
    to Partner instead of falling back to a rate-card request.
    """
    n = norm(text)
    phrases = []
    patterns = [
        r"rate\s+for\s+(?:an?|the)?\s*(.+?)(?:\s+in\s+|\s+for\s+|$)",
        r"(?:what\s+is|whats|what's|show\s+me|give\s+me)\s+(?:an?|the)?\s*(.+?)\s+rate(?:\s+in\s+|\s+for\s+|$)",
        r"\b(.+?)\s+rate(?:\s+in\s+|\s+for\s+|$)",
    ]
    for pat in patterns:
        m = re.search(pat, n)
        if m:
            frag = m.group(1)
            frag = re.sub(r"\b(?:a|an|the|for|in|of)\b", " ", frag)
            frag = re.sub(r"\s+", " ", frag).strip()
            if frag:
                phrases.append(frag)
    # Also include compact associate forms from the whole sentence.
    m = re.search(r"(?:associate assistant|associate|assistant|assoc)\s*\d{1,2}", n)
    if m:
        phrases.insert(0, m.group(0))
    # Keep unique phrases and useful individual words for typo cases.
    words = [w for w in n.split() if len(w) >= 4 and w not in {"rate", "rates", "card", "london", "germany", "france", "paris", "office", "offices", "show", "what"}]
    for w in words:
        if w not in phrases:
            phrases.append(w)
    return phrases

# ----------------------------- Single rate lookup -----------------------------
def rank_catalog():
    detailed=[]
    banded=[]
    for r in DATA['gl'] + DATA['diff']:
        d=clean(r.get('detailed_rank'))
        b=clean(r.get('banded_rank'))
        if d and d not in detailed:
            detailed.append(d)
        if b and b not in banded:
            banded.append(b)
    return detailed, banded

def is_rate_lookup(text: str) -> bool:
    n=norm(text)
    if any(x in n for x in ['rate card', 'all offices', 'all office', 'detailed card', 'banded card']):
        return False
    # e.g. "what is a partner rate in London", "counsel rate for Germany"
    has_rank = extract_rank(text).get('rank') or extract_rank(text).get('options')
    return bool(has_rank and any(x in n for x in ['what is', "what's", 'how much', 'rate for', ' rate ', 'rates for']))

def extract_rank(text: str):
    n=norm(text)
    detailed, banded = rank_catalog()

    # specific Associate/Assistant number, including typo-friendly variants
    m=re.search(r'(?:associate assistant|associate|assistant|assoc|asociate|asst)\s*(\d{1,2})', n)
    if m:
        target=f'Associate/Assistant {m.group(1)}'
        for d in detailed:
            if norm(d)==norm(target):
                return {'rank': d, 'rank_type':'detailed', 'options': []}

    # Direct phrase/alias matching on extracted rank fragments.
    fragments = rank_search_phrases(text) + [n]
    detailed_norm = {norm(d): d for d in detailed}
    banded_norm = {norm(b): b for b in banded}

    for frag in fragments:
        nf = norm(frag)
        if not nf:
            continue
        # Exact alias hit, including common typos like parnter -> Partner.
        if nf in RANK_ALIASES:
            v = RANK_ALIASES[nf]
            rtype='banded' if norm(v) in banded_norm and norm(v) not in detailed_norm else 'detailed'
            return {'rank': v, 'rank_type':rtype, 'options': []}
        # Exact detailed rank hit.
        if nf in detailed_norm:
            return {'rank': detailed_norm[nf], 'rank_type':'detailed', 'options': []}
        # Exact banded rank hit.
        if nf in banded_norm:
            return {'rank': banded_norm[nf], 'rank_type':'banded', 'options': []}

    # Partner on its own is genuinely ambiguous only when it was typed correctly.
    # A typo like 'parnter' should be matched above/fuzzily to Partner so the assistant
    # does not fall back to asking for a detailed/banded card.
    if re.search(r'\bpartner\b', n) and not any(x in n for x in ['premium partner','equity partner']):
        return {'rank': None, 'rank_type':'detailed', 'options': ['Premium Partner','Equity Partner','Partner']}

    # Common contained aliases within the full sentence.
    for k,v in sorted(RANK_ALIASES.items(), key=lambda kv: len(kv[0]), reverse=True):
        if re.search(rf'\b{re.escape(k)}\b', n):
            rtype='banded' if norm(v) in banded_norm and norm(v) not in detailed_norm else 'detailed'
            return {'rank': v, 'rank_type':rtype, 'options': []}

    # Fuzzy rank matching against extracted fragments and aliases, not just the whole prompt.
    alias_names = list(RANK_ALIASES.keys())
    all_ranks=[('detailed', d) for d in detailed] + [('banded', b) for b in banded]
    canonical_names=[x[1] for x in all_ranks]

    best = None
    best_source = None
    for frag in fragments:
        nf = norm(frag)
        if len(nf) < 3:
            continue
        mt_alias = process.extractOne(nf, alias_names, scorer=fuzz.WRatio)
        if mt_alias and mt_alias[1] >= 84:
            score_tuple = (RANK_ALIASES[mt_alias[0]], mt_alias[1], 'alias')
            if best is None or score_tuple[1] > best[1]:
                best = score_tuple
                best_source = nf
        mt_rank = process.extractOne(nf, canonical_names, scorer=fuzz.WRatio)
        if mt_rank and mt_rank[1] >= 84:
            score_tuple = (mt_rank[0], mt_rank[1], 'rank')
            if best is None or score_tuple[1] > best[1]:
                best = score_tuple
                best_source = nf

    if best:
        name = best[0]
        rtype=next((t for t,r in all_ranks if r==name), None)
        if rtype is None:
            rtype='banded' if norm(name) in banded_norm and norm(name) not in detailed_norm else 'detailed'
        # If the user clearly typed a partner typo, return Partner. If they typed a vague
        # exact 'partner', the ambiguity branch above handles it.
        return {'rank': name, 'rank_type':rtype, 'options': []}

    # If the closest fuzzy matches are genuinely multiple, ask rather than guess.
    possible=[]
    for frag in fragments:
        if len(norm(frag)) < 3:
            continue
        mt=process.extract(frag, canonical_names, scorer=fuzz.WRatio, limit=4)
        possible.extend([m[0] for m in mt if m[1] >= 78])
    possible=list(dict.fromkeys(possible))[:5]
    if len(possible)>1:
        return {'rank': None, 'rank_type':None, 'options': possible}

    return {'rank': None, 'rank_type':None, 'options': []}

def make_single_rate_lookup(req: Dict[str,Any]) -> pd.DataFrame:
    recs=filter_records(req)
    rank=req.get('rank')
    rtype=req.get('rank_type') or 'detailed'
    disc=float(req.get('discount') or 0)
    rows=[]
    for r in recs:
        if rtype=='banded':
            if clean(r.get('banded_rank')) != rank:
                continue
        else:
            if clean(r.get('detailed_rank')) != rank:
                continue
        row={'Rate card / office': r['rate_card'], 'Rank': rank, 'Currency': r['currency'], 'Rate': r['rate']}
        if disc:
            row['Discount']=f'{disc:g}%'
            row['Discounted rate']=apply_discount_value(r['rate'], disc)
        rows.append(row)
    if not rows:
        return pd.DataFrame()
    df = pd.DataFrame(rows).drop_duplicates()
    # A single rank lookup should return one row per selected office/card and currency.
    # This guards against accidental duplicates caused by local/reporting currency blocks.
    return df.drop_duplicates(subset=["Rate card / office", "Rank", "Currency"], keep='last')

def lookup_missing_fields(req):
    miss=[]
    if not req.get('card') and not req.get('all_offices'):
        miss.append('card')
    if not req.get('rank'):
        miss.append('rank')
    if not req.get('currency'):
        miss.append('currency')
    return miss

def continue_lookup_or_generate():
    req=st.session_state.lookup_request
    miss=lookup_missing_fields(req)
    if miss:
        field=miss[0]
        if field=='card':
            prompt, opts=assistant_prompt_for('card', req, [])
        elif field=='rank':
            prompt, opts='Which rank do you mean?', req.get('rank_options') or ['Premium Partner','Equity Partner','Partner','Counsel','Senior Associate','Middle Associate','Junior Associate','Trainee','Paralegal']
        else:
            prompt, opts=assistant_prompt_for('currency', req)
        st.session_state.pending={'field':'lookup_'+field, 'options':opts}
        add_message('assistant', prompt, choices=opts)
        return
    df=make_single_rate_lookup(req)
    if df.empty:
        add_message('assistant', 'I couldn’t find that exact rate. Try another currency or rate card.')
        return
    disc=req.get('discount') or 0
    disc_text=f' with a {disc:g}% discount' if disc else ''
    add_message('assistant', f"Here’s the **{req['rank']}** rate for **{req['card']}** in **{req['currency']}**{disc_text}.", df=df)
    st.session_state.last_result=df

# ----------------------------- Generation -----------------------------
def filter_records(req: Dict[str,Any]) -> List[Dict[str,Any]]:
    source=req.get('source') or 'Guideline'
    recs = DATA['diff'] if source == 'Differentiated' else DATA['gl']
    if req.get('all_offices'):
        pass
    elif req.get('cards'):
        selected_cards = set(req.get('cards') or [])
        recs=[r for r in recs if r['rate_card'] in selected_cards]
    elif req.get('card'):
        recs=[r for r in recs if r['rate_card']==req['card']]
    if req.get('currency'):
        cur=req['currency']
        if cur == 'Local':
            # Local means the workbook's local-currency block only. Do not also
            # pick up EUR/GBP/USD reporting blocks just because the displayed
            # currency happens to match the local currency.
            recs=[r for r in recs if r['currency_group']=='Local']
        else:
            # For GL rates, currencies such as EUR/GBP/USD exist as separate
            # workbook blocks. Offices like Germany have local EUR rates as well,
            # so filtering only on displayed currency would duplicate rows.
            recs=[r for r in recs if r['currency_group']==cur]
    return recs

def apply_discount_value(rate, disc: float):
    if not disc:
        return rate
    try:
        return round(float(rate) * (1-disc/100), 2)
    except Exception:
        return rate

def make_rate_card(req: Dict[str,Any]) -> pd.DataFrame:
    recs=filter_records(req)
    typ=req.get('card_type') or 'detailed'
    disc=float(req.get('discount') or 0)

    # For all-office cards, use a matrix layout similar to the source workbook:
    # ranks down the rows and rate cards/offices across the columns. This makes
    # the Excel download immediately usable without pivoting/manipulating data.
    if req.get('all_offices') or req.get('cards'):
        rank_key = 'banded_rank' if typ == 'banded' else 'detailed_rank' 
        rank_col = 'Banded rank' if typ == 'banded' else 'Detailed rank'
        ranks=[]
        cards=[]
        currencies_by_card={}
        values={}
        for r in recs:
            rank = r.get(rank_key)
            if not rank:
                continue
            card = r.get('rate_card')
            if card not in cards:
                cards.append(card)
            if rank not in ranks:
                ranks.append(rank)
            cur = r.get('currency') or ''
            currencies_by_card.setdefault(card, cur)
            values.setdefault(rank, {})[card] = apply_discount_value(r.get('rate'), disc)

        rows=[]
        for rank in ranks:
            row={rank_col: rank}
            for card in cards:
                cur = currencies_by_card.get(card, '')
                header = f"{card} ({cur})" if cur else card
                row[header] = values.get(rank, {}).get(card, '')
            rows.append(row)
        return pd.DataFrame(rows)

    rows=[]
    for r in recs:
        if typ=='banded':
            if not r.get('banded_rank'):
                continue
            row={"Rate card / office": r['rate_card'], "Banded rank": r['banded_rank'], "Currency": r['currency'], "Rate": r['rate']}
        else:
            # detailed card: show only main detailed ranks; omit PQE per user request
            if not r.get('detailed_rank'):
                continue
            row={"Rate card / office": r['rate_card'], "Detailed rank": r['detailed_rank'], "Currency": r['currency'], "Rate": r['rate']}
        if disc:
            row["Discount"] = f"{disc:g}%"
            row["Discounted rate"] = apply_discount_value(r['rate'], disc)
        rows.append(row)
    df=pd.DataFrame(rows)
    # remove duplicate banded labels per office/currency, retaining one row per populated banded row
    if typ=='banded' and not df.empty:
        df=df.drop_duplicates(subset=["Rate card / office","Banded rank","Currency"], keep='first')
    return df

def missing_fields(req):
    miss=[]
    if not req.get('all_offices') and not req.get('card') and not req.get('cards'):
        miss.append('card')
    if not req.get('card_type'):
        miss.append('card_type')
    if not req.get('currency'):
        miss.append('currency')
    return miss

def assistant_prompt_for(field, req, options=None):
    if field=='card':
        opts=options or []
        if not opts:
            return "I couldn't confidently identify the office or rate card. Could you type the office again?", []
        return "Just checking so I pick the right rate card — which one do you mean?", opts
    if field=='card_type':
        return "Would you like a detailed rank card or a banded rank card?", ["Detailed", "Banded"]
    if field=='currency':
        return "Which currency would you like?", ["Local", "USD", "GBP", "EUR"]
    return "Can you clarify?", options or []

def answer_pqe(text: str):
    # Match Associate/Assistant 5, Associate 5, Assistant 5 etc.
    n=norm(text)
    m=re.search(r"(?:associate assistant|associate|assistant)\s*(\d{1,2})", n)
    if m:
        key=norm(f"Associate/Assistant {m.group(1)}")
        pqe=DATA['rank_pqe'].get(key)
        if pqe:
            return f"Associate/Assistant {m.group(1)} maps to **{pqe}**."
    # fuzzy rank
    ranks=list(DATA['rank_pqe'].keys())
    mt=process.extractOne(text, ranks, scorer=fuzz.WRatio)
    if mt and mt[1]>85:
        pretty=next((r['detailed_rank'] for r in DATA['gl'] if norm(r['detailed_rank'])==mt[0]), mt[0])
        return f"{pretty} maps to **{DATA['rank_pqe'][mt[0]]}**."
    return "I can help with that — which detailed rank do you mean?"

def individual_names() -> List[str]:
    return sorted({clean(r.get("Fee Earner Name")) for r in DATA.get("individual", []) if clean(r.get("Fee Earner Name"))})

def individual_query_fragments(text: str) -> List[str]:
    """Extract likely fee-earner name fragments.

    Fake/test workbooks may use very short names such as A, AA or T, so we
    cannot require a long full name. We still avoid hijacking rank lookups such
    as "a partner" by removing articles and rejecting known rank fragments.
    """
    raw = clean(text)
    n = norm(raw)
    fragments=[]
    patterns = [
        r"(?:rate|rates)\s+for\s+(.+?)(?:\s+in\s+|\s+at\s+|\s+with\s+|$)",
        r"(?:for|of)\s+(.+?)(?:\s+rate|\s+rates|\s+in\s+|\s+at\s+|$)",
        r"(?:fee\s*earner|individual|lawyer|person|named)\s+(.+?)(?:\s+in\s+|\s+at\s+|$)",
    ]
    for pat in patterns:
        m=re.search(pat, n)
        if m:
            frag=m.group(1)
            frag=re.sub(r"\b(?:a|an|the|for|of|rate|rates)\b", " ", frag)
            frag=re.sub(r"\s+", " ", frag).strip()
            if frag:
                fragments.append(frag)
    # Also include all-caps short tokens from the original text, e.g. AA.
    for tok in re.findall(r"\b[A-Z]{1,4}\b", raw):
        if tok not in {"USD", "GBP", "EUR", "PQE", "UK", "US"}:
            fragments.append(tok)
    # unique, preserving order
    out=[]
    for f in fragments:
        nf=norm(f)
        if nf and nf not in [norm(x) for x in out]:
            out.append(f)
    return out

def is_individual_query(text: str) -> bool:
    """Detect named fee-earner queries without hijacking rank/office rate lookups."""
    n = norm(text)
    if any(x in n for x in ["fee earner", "individual", "person", "lawyer", "named"]):
        return True

    # Do not treat generic rank terms as individuals.
    rank_hit = extract_rank(text)
    if rank_hit.get("rank") or rank_hit.get("options"):
        return False

    names = individual_names()
    name_norm = {norm(nm): nm for nm in names}
    # Exact short-name match from the likely name fragment, e.g. "rate for AA" or "rate for T".
    for frag in individual_query_fragments(text):
        nf=norm(frag)
        if nf in name_norm:
            return True

    # Exact contained full-name match for realistic names.
    nt = norm(text)
    for nm in names:
        nn = norm(nm)
        if len(nn) >= 3 and re.search(rf"\b{re.escape(nn)}\b", nt):
            return True
    return False

def find_individual(text: str):
    names = individual_names()
    if not names:
        return {"name": None, "options": []}
    name_norm = {norm(nm): nm for nm in names}

    # Prefer likely fee-earner fragments. This lets short fake names such as A, AA and T work
    # without allowing random office text to become an individual match.
    fragments = individual_query_fragments(text)
    for frag in fragments:
        nf=norm(frag)
        if nf in name_norm:
            return {"name": name_norm[nf], "options": []}

    # Exact full-name contained in the text.
    nt = norm(text)
    exact = [nm for nm in names if len(norm(nm)) >= 3 and re.search(rf"\b{re.escape(norm(nm))}\b", nt)]
    if len(exact) == 1:
        return {"name": exact[0], "options": []}
    if len(exact) > 1:
        return {"name": None, "options": exact[:5]}

    # Fuzzy match only the likely name fragments, not the whole sentence.
    best = None
    for phrase in fragments:
        if len(norm(phrase)) < 2:
            continue
        mt = process.extract(phrase, names, scorer=fuzz.WRatio, limit=5)
        if mt and (best is None or mt[0][1] > best[0][1]):
            best = mt
    if not best:
        return {"name": None, "options": []}
    top = best[0]
    second = best[1][1] if len(best) > 1 else 0
    if top[1] >= 84 and top[1] - second >= 6:
        return {"name": top[0], "options": []}
    close = [m[0] for m in best if m[1] >= 78]
    return {"name": None, "options": close[:5]}

def make_individual_card(name: str, currency: Optional[str], discount: float=0) -> pd.DataFrame:
    rows=[]
    for r in DATA.get("individual", []):
        if clean(r.get("Fee Earner Name")) != name:
            continue
        cur = currency or "GBP"
        if cur == "Local":
            rate = r.get("Local Rate")
            cur_label = clean(r.get("Local Currency")) or "Local"
        else:
            col = f"{cur} Rate"
            rate = r.get(col)
            cur_label = cur
        row = {
            "Fee earner": clean(r.get("Fee Earner Name")),
            "Office": clean(r.get("office Name")) or clean(r.get("Office")),
            "Practice area": clean(r.get("Practice Area")),
            "Role": clean(r.get("Role")),
            "Currency": cur_label,
            "Rate": rate,
        }
        if discount:
            row["Discount"] = f"{discount:g}%"
            try:
                row["Discounted rate"] = round(float(rate)*(1-discount/100), 2)
            except Exception:
                row["Discounted rate"] = rate
        rows.append(row)
    return pd.DataFrame(rows)



def get_individual_row(name: str) -> Optional[Dict[str, Any]]:
    for r in DATA.get("individual", []):
        if clean(r.get("Fee Earner Name")) == name:
            return r
    return None

def individual_metadata_requested(text: str) -> Optional[str]:
    """Return metadata field requested for an individual, if any.

    These questions should not ask for currency or start an office/rate-card flow.
    Examples: 'what is his rank?', 'what office is T in?', 'practice area for BB'.
    """
    n = norm(text)
    if any(x in n for x in ["practice area", "practice", "area", "sector"]):
        return "practice_area"
    if any(x in n for x in ["office", "based", "location", "where is"]):
        return "office"
    if any(x in n for x in ["role", "rank", "level", "title", "position"]):
        return "role"
    return None

def individual_metadata_name_from_text(text: str) -> Optional[str]:
    # Pronoun / same-person follow-up: use the last individual result.
    # This lets the assistant answer natural follow-ups such as:
    #   "which office is he in?", "what is her practice area?",
    #   "what is their role?", "what office is that person in?"
    n = norm(text)
    pronouns = {"his", "her", "their", "he", "she", "they", "him", "them"}
    words = set(n.split())
    if (words & pronouns) or any(p in n for p in ["that person", "this person", "same person", "that fee earner", "this fee earner", "fee earner", "individual"]):
        last = st.session_state.get("last_individual") or {}
        if last.get("name"):
            return last["name"]

    # Explicit short-name patterns not covered by rate lookup fragments.
    raw = clean(text)
    candidates = []
    pats = [
        r"(?:office|role|rank|practice area|practice|area)\s+(?:for|of)\s+(.+?)(?:\?|$)",
        r"(?:what|which)\s+(?:office|role|rank|practice area|practice|area)\s+(?:is|does)?\s*(.+?)\s*(?:in|have|\?|$)",
        r"(?:where\s+is)\s+(.+?)(?:\s+based|\?|$)",
    ]
    for pat in pats:
        m = re.search(pat, norm(raw))
        if m:
            frag = m.group(1).strip()
            frag = re.sub(r"\b(?:the|a|an|is|does|work|based|in|for|of)\b", " ", frag)
            frag = re.sub(r"\s+", " ", frag).strip()
            if frag:
                candidates.append(frag)
    # all-caps fake/test fee-earner names e.g. T, AA, BB
    for tok in re.findall(r"\b[A-Z]{1,4}\b", raw):
        if tok not in {"USD", "GBP", "EUR", "PQE", "UK", "US"}:
            candidates.append(tok)

    names = individual_names()
    name_norm = {norm(nm): nm for nm in names}
    for cand in candidates:
        nc = norm(cand)
        if nc in name_norm:
            return name_norm[nc]
    best = None
    for cand in candidates:
        if len(norm(cand)) < 1:
            continue
        mt = process.extractOne(cand, names, scorer=fuzz.WRatio)
        if mt and mt[1] >= 86:
            if best is None or mt[1] > best[1]:
                best = mt
    if best:
        return best[0]
    return None

def answer_individual_metadata(text: str) -> bool:
    field = individual_metadata_requested(text)
    if not field:
        return False
    name = individual_metadata_name_from_text(text)
    if not name:
        # If metadata was asked using pronoun but there is no previous individual, ask for name.
        if any(x in norm(text) for x in ["his", "her", "their", "role", "rank", "office", "practice"]):
            add_message("assistant", "Which fee earner do you mean?")
            return True
        return False
    row = get_individual_row(name)
    if not row:
        add_message("assistant", f"I couldn’t find **{name}** in the individual rates list.")
        return True

    office = clean(row.get("office Name")) or clean(row.get("Office"))
    practice = clean(row.get("Practice Area"))
    role = clean(row.get("Role"))
    st.session_state.last_individual = {"name": name, "office": office, "practice_area": practice, "role": role}

    if field == "office":
        add_message("assistant", f"**{name}** is in **{office}**.")
    elif field == "practice_area":
        add_message("assistant", f"**{name}** is in **{practice}**.")
    elif field == "role":
        add_message("assistant", f"**{name}** is a **{role}**.")
    return True

def add_message(role, content, df=None, choices=None):
    st.session_state.messages.append({"role":role,"content":content,"df":df,"choices":choices or []})

def reset_req():
    st.session_state.request={"source":None,"card":None,"cards":[],"all_offices":False,"card_type":None,"currency":None,"discount":0}


def modification_remove_from_last_table(text: str) -> bool:
    """Handle follow-ups like 'remove LPMs' or 'exclude Legal Project Manager'.

    This edits the most recent displayed table instead of starting a new rate-card request.
    """
    n = norm(text)
    if not any(w in n for w in ["remove", "exclude", "delete", "take out", "drop"]):
        return False
    last = st.session_state.get("last_result")
    if last is None or not isinstance(last, pd.DataFrame) or last.empty:
        add_message("assistant", "I can remove rows once there is a table to amend.")
        return True

    df = last.copy()
    original_len = len(df)

    # Identify which text column to filter. Most rate-card tables have one of these.
    rank_cols = [c for c in ["Detailed rank", "Banded rank", "Rank", "Role"] if c in df.columns]
    searchable_cols = rank_cols + [c for c in ["Rate card / office", "Office", "Practice area", "Fee earner"] if c in df.columns]

    remove_mask = pd.Series(False, index=df.index)
    label_for_response = "matching rows"

    # LPM / Legal Project Management family. In this workbook these are not fee-earner ranks
    # but rows such as Senior Legal Project Manager, Legal Project Manager, Legal Project Analysts.
    if any(x in n for x in ["lpm", "lpms", "legal project", "legal project manager", "legal project managers"]):
        label_for_response = "Legal Project Management rows"
        for col in searchable_cols:
            vals = df[col].astype(str).map(norm)
            remove_mask |= vals.str.contains("legal project", na=False)

    # If user named a specific rank/row, remove fuzzy/contains matches from the rank columns.
    if not remove_mask.any():
        # remove command words and keep the remaining target phrase
        target = re.sub(r"\b(?:can|you|please|remove|exclude|delete|drop|take|out|the|rows?|to|for|from|rate|card)\b", " ", n)
        target = re.sub(r"\s+", " ", target).strip()
        if target:
            label_for_response = target
            for col in searchable_cols:
                vals = df[col].astype(str)
                norm_vals = vals.map(norm)
                remove_mask |= norm_vals.str.contains(re.escape(target), na=False)
                # fuzzy fallback per cell
                for idx, val in vals.items():
                    if not remove_mask.loc[idx] and fuzz.WRatio(target, norm(val)) >= 86:
                        remove_mask.loc[idx] = True

    if not remove_mask.any():
        add_message("assistant", "I couldn’t see those rows in the current table. Tell me the exact row label you’d like removed.")
        return True

    new_df = df.loc[~remove_mask].reset_index(drop=True)
    removed = original_len - len(new_df)
    st.session_state.last_result = new_df
    add_message("assistant", f"Done — I removed {removed} {label_for_response} from the current table.", df=new_df)
    return True


def is_current_result_modification(text: str) -> bool:
    """Return True for short follow-ups that amend the current rate card.

    Examples: "show detailed", "banded", "same in EUR", "with 10% discount".
    These should keep the selected office/rate card and just change the requested
    format/currency/discount, rather than triggering a new office search.
    """
    n = norm(text)
    if not st.session_state.get('request'):
        return False
    req = st.session_state.request
    if not (req.get('card') or req.get('all_offices')):
        return False
    raw = norm(text)
    # If a recognisable geography/rate-card token appears, this is a new request,
    # not a modification of the previous result.
    known_geo_tokens = set([norm(c) for c in available_cards()] + list(ALIASES.keys()) + list(COUNTRY_OPTIONS.keys()) + list(CITY_ALIASES.keys()) + list(AMBIGUOUS_BASES.keys()))
    if any(re.search(rf"\b{re.escape(tok)}\b", raw) for tok in known_geo_tokens if len(tok) > 2):
        return False
    has_mod = bool(extract_card_type(text) or extract_currency(text) or extract_discount(text) is not None)
    if has_mod and len(n.split()) <= 6:
        return True
    if any(p in n for p in ['same', 'instead', 'version', 'now', 'change', 'apply']) and has_mod:
        return True
    return False

def update_from_text(text: str, force_new=False):
    if modification_remove_from_last_table(text):
        return

    # PQE lookup should not create rate card
    if "pqe" in norm(text) and "rate" not in norm(text):
        add_message("assistant", answer_pqe(text))
        return

    # Individual metadata follow-ups such as "what is his rank?" or
    # "what office is T in?" should answer from the Individual rates row,
    # not ask for currency or start an office/rate-card workflow.
    if answer_individual_metadata(text):
        return

    # Short follow-ups after a displayed table should amend the current request.
    # Example: after a London banded GBP card, "show detailed" should keep
    # London + GBP and switch only the rank basis.
    if is_current_result_modification(text):
        req = st.session_state.request
        ct = extract_card_type(text)
        if ct: req['card_type'] = ct
        cur = extract_currency(text)
        if cur: req['currency'] = cur
        disc = extract_discount(text)
        if disc is not None: req['discount'] = disc
        miss = missing_fields(req)
        if miss:
            f = miss[0]
            prompt, opts = assistant_prompt_for(f, req)
            st.session_state.pending = {"field": f, "options": opts}
            add_message("assistant", prompt, choices=opts)
            return
        df = make_rate_card(req)
        if df.empty:
            add_message("assistant", "I couldn’t find rates for that exact combination. Try another currency or rate card.")
            return
        title_card = "all offices" if req.get('all_offices') else (", ".join(req.get('cards') or []) if req.get('cards') else req.get('card'))
        disc_val = req.get('discount') or 0
        disc_text = f" with a {disc_val:g}% discount" if disc_val else ""
        add_message("assistant", f"Here’s the **{req['card_type']}** rate card for **{title_card}** in **{req['currency']}**{disc_text}.", df=df)
        st.session_state.last_result = df
        return

    # Single rank/rate lookup should not become a full rate card.
    # Example: "what is a partner rate in London?"
    if is_rate_lookup(text):
        st.session_state.lookup_request={"source": extract_source(text) or "Guideline", "card": None, "all_offices": False, "rank": None, "rank_type": None, "rank_options": [], "currency": extract_currency(text), "discount": extract_discount(text) or 0}
        r=extract_rank(text)
        if r.get('rank'):
            st.session_state.lookup_request['rank']=r['rank']
            st.session_state.lookup_request['rank_type']=r.get('rank_type') or 'detailed'
        elif r.get('options'):
            st.session_state.lookup_request['rank_options']=r['options']
        cm=find_card(text, st.session_state.lookup_request.get('source'))
        if cm.get('card'):
            st.session_state.lookup_request['card']=cm['card']
        elif cm.get('options'):
            st.session_state.pending={"field":"lookup_card", "options":cm['options']}
            add_message("assistant", "Just checking so I pick the right rate card — which one do you mean?", choices=cm['options'])
            return
        continue_lookup_or_generate()
        return

    # Individual fee-earner rate lookup. This deliberately happens before generic rate-card logic
    # so a name typo does not fall back to the previous office/card.
    if is_individual_query(text):
        ind_match = find_individual(text)
        if ind_match.get("name"):
            cur = extract_currency(text)
            disc = extract_discount(text) or 0
            # For individual fee-earner rates, do not default to GBP. The
            # Individual rates tab has separate currency columns, so ask the
            # user unless the currency was explicitly provided.
            if not cur:
                st.session_state.individual_request = {"name": ind_match["name"], "discount": disc}
                st.session_state.pending = {"field": "individual_currency", "options": ["Local", "USD", "GBP", "EUR"]}
                add_message("assistant", f"Which currency would you like for **{ind_match['name']}**?", choices=["Local", "USD", "GBP", "EUR"])
                return
            df = make_individual_card(ind_match["name"], cur, disc)
            if not df.empty:
                add_message("assistant", f"Here’s the individual rate for **{ind_match['name']}** in **{cur}**" + (f" with a {disc:g}% discount." if disc else "."), df=df)
                st.session_state.last_result=df
                row = get_individual_row(ind_match["name"])
                if row:
                    st.session_state.last_individual = {"name": ind_match["name"], "office": clean(row.get("office Name")) or clean(row.get("Office")), "practice_area": clean(row.get("Practice Area")), "role": clean(row.get("Role"))}
                return
        elif ind_match.get("options"):
            st.session_state.pending={"field":"individual", "options":ind_match["options"]}
            add_message("assistant", "I found a few possible fee earners — which one do you mean?", choices=ind_match["options"])
            return

    if force_new or is_new_request(text):
        reset_req()
    req=st.session_state.request

    src=extract_source(text)
    if src: req['source']=src
    ct=extract_card_type(text)
    if ct: req['card_type']=ct
    cur=extract_currency(text)
    if cur: req['currency']=cur
    disc=extract_discount(text)
    if disc is not None: req['discount']=disc

    # Determine source before card match where possible. Regional cards imply differentiated.
    source_for_match=req.get('source')

    # Multi-office/country requests such as "Germany, France, UK, Hong Kong"
    # should not collapse to the last/first matched office. Resolve every item and
    # clarify ambiguous ones before generating a matrix card.
    multi = find_multiple_cards(text, source_for_match)
    if multi.get('all_offices'):
        req['all_offices'] = True
        req['card'] = None
        req['cards'] = []
    elif multi.get('found_any') and (len(multi.get('cards', [])) + len(multi.get('pending', [])) > 1):
        req['cards'] = multi.get('cards', [])
        req['card'] = None
        req['all_offices'] = False
        st.session_state.pending_multi = multi.get('pending', [])
        if st.session_state.pending_multi:
            ask_next_multi_clarification()
            return

    cardmatch = {'card': None, 'options': [], 'all_offices': False}
    if not req.get('all_offices') and not req.get('cards'):
        cardmatch=find_card(text, source_for_match)
    if cardmatch.get('all_offices'):
        req['all_offices']=True; req['card']=None
    elif cardmatch.get('card'):
        req['card']=cardmatch['card']; req['all_offices']=False
        # If selected card is differentiated-only, set source
        if req['card'] in available_cards('Differentiated') and req['card'] not in available_cards('Guideline'):
            req['source']='Differentiated'
    elif cardmatch.get('options'):
        st.session_state.pending={"field":"card","options":cardmatch['options']}
        prompt, opts=assistant_prompt_for('card', req, cardmatch['options'])
        add_message("assistant", prompt, choices=opts)
        return

    # If all offices requested, default to Guideline unless user says differentiated/regional
    if not req.get('source'):
        req['source']='Guideline'

    miss=missing_fields(req)
    if miss:
        field=miss[0]
        st.session_state.pending={"field":field,"options": []}
        prompt, opts=assistant_prompt_for(field, req)
        st.session_state.pending["options"]=opts
        add_message("assistant", prompt, choices=opts)
        return
    df=make_rate_card(req)
    if df.empty:
        add_message("assistant", "I couldn’t find rates for that exact combination. Try another currency or rate card.")
        return
    title_card = "all offices" if req.get('all_offices') else (", ".join(req.get('cards') or []) if req.get('cards') else req.get('card'))
    typ=req.get('card_type')
    disc=req.get('discount') or 0
    disc_text = f" with a {disc:g}% discount" if disc else ""
    add_message("assistant", f"Here’s the **{typ}** rate card for **{title_card}** in **{req['currency']}**{disc_text}.", df=df)
    st.session_state.last_result=df


def handle_choice(choice: str):
    pending=st.session_state.get('pending') or {}
    if not pending:
        update_from_text(choice)
        return
    field=pending.get('field')
    # Choices for a single rate lookup, e.g. London/London PE, Partner level, currency.
    if str(field).startswith('lookup_'):
        req=st.session_state.lookup_request
        sub=field.replace('lookup_','')
        if sub=='card':
            req['card']=choice; req['all_offices']=False
            if choice in available_cards('Differentiated') and choice not in available_cards('Guideline'):
                req['source']='Differentiated'
        elif sub=='rank':
            req['rank']=choice
            # partner-level button choices are detailed ranks unless explicitly banded-only.
            detailed, banded = rank_catalog()
            req['rank_type']='banded' if choice in banded and choice not in detailed else 'detailed'
        elif sub=='currency':
            req['currency']=extract_currency(choice) or choice
        st.session_state.pending=None
        continue_lookup_or_generate()
        return
    req=st.session_state.request
    if field=='multi_card':
        if choice not in (req.get('cards') or []):
            req.setdefault('cards', []).append(choice)
        if choice in available_cards('Differentiated') and choice not in available_cards('Guideline'):
            req['source']='Differentiated'
        pending_multi = st.session_state.get('pending_multi') or []
        st.session_state.pending_multi = pending_multi[1:] if pending_multi else []
        st.session_state.pending=None
        if ask_next_multi_clarification():
            return
        miss=missing_fields(req)
        if miss:
            f=miss[0]
            prompt, opts=assistant_prompt_for(f, req)
            st.session_state.pending={"field":f,"options":opts}
            add_message("assistant", prompt, choices=opts)
            return
        df=make_rate_card(req)
        if df.empty:
            add_message("assistant", "I couldn’t find rates for that exact combination. Try another currency or rate card.")
            return
        title_card = ", ".join(req.get('cards') or [])
        disc=req.get('discount') or 0
        disc_text=f" with a {disc:g}% discount" if disc else ""
        add_message("assistant", f"Here’s the **{req['card_type']}** rate card for **{title_card}** in **{req['currency']}**{disc_text}.", df=df)
        st.session_state.last_result=df
        return
    if field=='multi_card_text':
        cm=find_card(choice, req.get('source'))
        if cm.get('card'):
            if cm['card'] not in (req.get('cards') or []):
                req.setdefault('cards', []).append(cm['card'])
            pending_multi = st.session_state.get('pending_multi') or []
            st.session_state.pending_multi = pending_multi[1:] if pending_multi else []
            st.session_state.pending=None
            if ask_next_multi_clarification():
                return
        elif cm.get('options'):
            st.session_state.pending={"field":"multi_card", "options":cm['options']}
            add_message("assistant", "Which one should I use?", choices=cm['options'])
            return
        else:
            add_message("assistant", "I still couldn’t match that office. Could you try the exact rate-card name?")
            return
    if field=='individual':
        # The user selected the fee earner. Ask for currency next instead of
        # defaulting to GBP, because the Individual rates tab has rate columns
        # by currency.
        disc=req.get('discount') or 0
        st.session_state.individual_request={"name": choice, "discount": disc}
        st.session_state.pending={"field":"individual_currency", "options":["Local", "USD", "GBP", "EUR"]}
        add_message("assistant", f"Which currency would you like for **{choice}**?", choices=["Local", "USD", "GBP", "EUR"])
        return
    if field=='individual_currency':
        cur=extract_currency(choice) or choice
        ind_req=st.session_state.get('individual_request') or {}
        name=ind_req.get('name')
        disc=ind_req.get('discount') or 0
        st.session_state.pending=None
        if not name:
            add_message("assistant", "Which fee earner should I use?")
            return
        df=make_individual_card(name, cur, disc)
        if df.empty:
            add_message("assistant", f"I couldn’t find an individual rate for **{name}** in **{cur}**. Try another currency.")
            return
        add_message("assistant", f"Here’s the individual rate for **{name}** in **{cur}**" + (f" with a {disc:g}% discount." if disc else "."), df=df)
        st.session_state.last_result=df
        row = get_individual_row(name)
        if row:
            st.session_state.last_individual = {"name": name, "office": clean(row.get("office Name")) or clean(row.get("Office")), "practice_area": clean(row.get("Practice Area")), "role": clean(row.get("Role"))}
        return
    if field=='card':
        req['card']=choice; req['all_offices']=False
        if choice in available_cards('Differentiated') and choice not in available_cards('Guideline'):
            req['source']='Differentiated'
    elif field=='card_type':
        req['card_type']='banded' if norm(choice).startswith('band') else 'detailed'
    elif field=='currency':
        req['currency']=extract_currency(choice) or choice
    st.session_state.pending=None
    # Continue to next field or generate
    miss=missing_fields(req)
    if miss:
        f=miss[0]
        prompt, opts=assistant_prompt_for(f, req)
        st.session_state.pending={"field":f,"options":opts}
        add_message("assistant", prompt, choices=opts)
    else:
        df=make_rate_card(req)
        if df.empty:
            add_message("assistant", "I couldn’t find rates for that exact combination. Try another currency or rate card.")
            return
        title_card = "all offices" if req.get('all_offices') else (", ".join(req.get('cards') or []) if req.get('cards') else req.get('card'))
        disc=req.get('discount') or 0
        disc_text=f" with a {disc:g}% discount" if disc else ""
        add_message("assistant", f"Here’s the **{req['card_type']}** rate card for **{title_card}** in **{req['currency']}**{disc_text}.", df=df)
        st.session_state.last_result=df

# ----------------------------- UI -----------------------------
st.title("Rates Assistant")
st.caption("Ask for a guideline rate card, differentiated rate card, individual fee-earner rate, PQE lookup, discount calculation or Excel export.")

if 'messages' not in st.session_state:
    st.session_state.messages=[]
if 'request' not in st.session_state:
    reset_req()
if 'pending' not in st.session_state:
    st.session_state.pending=None
if 'pending_multi' not in st.session_state:
    st.session_state.pending_multi=[]
if 'lookup_request' not in st.session_state:
    st.session_state.lookup_request={"source":"Guideline", "card":None, "all_offices":False, "rank":None, "rank_type":None, "rank_options":[], "currency":None, "discount":0}
if 'individual_request' not in st.session_state:
    st.session_state.individual_request={"name":None, "discount":0}
if 'last_individual' not in st.session_state:
    st.session_state.last_individual={"name":None, "office":None, "practice_area":None, "role":None}

if not st.session_state.messages:
    add_message("assistant", "Hi — tell me what you need, for example: “Prepare a banded rate card for London PE in USD with 10% discount.”")

# render messages
for idx,m in enumerate(st.session_state.messages):
    with st.chat_message(m['role']):
        st.markdown(m['content'])
        if m.get('df') is not None:
            st.dataframe(m['df'], use_container_width=True, hide_index=True)
            bio=BytesIO()
            with pd.ExcelWriter(bio, engine='openpyxl') as writer:
                m['df'].to_excel(writer, index=False, sheet_name='Rate card')
            st.download_button("Download result as Excel", bio.getvalue(), "rate_card.xlsx", key=f"dl_{idx}")
        if m.get('choices'):
            cols=st.columns(min(len(m['choices']),4))
            for i,ch in enumerate(m['choices']):
                if cols[i % len(cols)].button(ch, key=f"choice_{idx}_{i}_{ch}"):
                    add_message("user", ch)
                    handle_choice(ch)
                    st.rerun()

prompt=st.chat_input("Ask for a rate card, discount calculation or fee-earner rate…")
if prompt:
    add_message("user", prompt)
    # Individual metadata questions should override any pending currency/rate-card choice.
    # Example: after showing T's rate, "what is his rank?" should answer from memory,
    # not ask the user to choose a currency again.
    if answer_individual_metadata(prompt):
        st.session_state.pending = None
        st.rerun()
    # If a free-text answer is provided to a pending choice and matches one option, treat it as choice.
    pending=st.session_state.get('pending')
    if pending and pending.get('options'):
        opts=pending['options']
        mt=process.extractOne(prompt, opts, scorer=fuzz.WRatio)
        if mt and mt[1] >= 85:
            handle_choice(mt[0])
        elif is_new_request(prompt):
            # A complete new request should override the pending clarification.
            st.session_state.pending = None
            update_from_text(prompt, force_new=True)
        else:
            # Do not reinterpret an invalid clarification answer as a fresh office search.
            # This was causing one-letter replies such as "k" to fuzzy-match to Tokyo.
            choices = ", ".join(f"**{o}**" for o in opts)
            add_message("assistant", f"Please choose one of the options so I don’t pick the wrong rate card: {choices}.", choices=opts)
    else:
        update_from_text(prompt)
    st.rerun()
