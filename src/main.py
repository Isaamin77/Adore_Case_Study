
from __future__ import annotations

import csv
import json
import re
from collections import Counter
from dataclasses import dataclass, asdict
from pathlib import Path
from typing import Dict, List, Optional, Tuple

print(">>> USING DESIRED OUTPUT V3 (CSV + normalized amounts + improved coupon)")

#Paths 
ROOT = Path(__file__).resolve().parent.parent
DATA_DIR = ROOT / "data"
OUT_DIR = ROOT / "outputs"
OUT_DIR.mkdir(exist_ok=True)

#Readers 
def read_txt(path: Path) -> str:
    return path.read_text(encoding="utf-8", errors="ignore")

def read_docx(path: Path) -> str:
    from docx import Document  
    doc = Document(str(path))
    return "\n".join(p.text for p in doc.paragraphs)

def read_pdf(path: Path) -> str:
    import pdfplumber
    chunks = []
    with pdfplumber.open(str(path)) as pdf:
        for page in pdf.pages:
            txt = page.extract_text() or ""
            chunks.append(txt)
    return "\n".join(chunks)

READERS = {".txt": read_txt, ".pdf": read_pdf, ".docx": read_docx}

# Regex patterns 
ISIN_RE = re.compile(r"\b[A-Z]{2}[A-Z0-9]{9}\d\b")  

AMOUNT_RE = re.compile(
    r"""
    (?:
      (?P<cur>USD|EUR|GBP|AED|SAR|INR)\s*
    )?
    (?P<sym>[$€£])?
    \b
    (?P<num>(?:\d{1,3}(?:,\d{3})+|\d{4,})(?:\.\d+)?)
    \b
    (?:\s?(?P=cur))?
    """,
    re.VERBOSE,
)

DATE_RE = re.compile(
    r"\b("
    r"\d{1,2}\s?(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Sept|Oct|Nov|Dec)[a-z]*\s?\d{2,4}"
    r"|"
    r"\d{1,2}(?:-|\/)\d{1,2}(?:-|\/)\d{2,4}"
    r"|"
    r"\d{4}-\d{2}-\d{2}"
    r"|"
    r"\d{1,2}(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Sept|Oct|Nov|Dec)[a-z]*\d{2,4}"
    r")\b",
    re.IGNORECASE,
)

PCT_RE = re.compile(r"\b\d{1,2}(?:\.\d+)?\s?%\b")


TICKERISH_RE = re.compile(r"\b(?=[A-Z0-9]{2,10}\b)(?=[A-Z]*\d)(?=\d*[A-Z])[A-Z0-9]+\b")
TICKER_STOP = {
    "PDF","DOCX","TXT","ALL","ANNEX","FOR","IN","OF","AT","TERM","TERMS","SHEET",
    "SHARE","SHARES","BOARD","TIMES","CEO","ESOP","IPO","IRR","INR","IST","PHASE","XX",
    "FLOAT","BANK","TABLE","COMPANY"
}
TENOR_OR_MULT = re.compile(r"^\d{1,3}(?:[XY]|Y)$")  

# ISIN check-digit 
def isin_is_valid(isin: str) -> bool:
    expanded = "".join(str(ord(c) - 55) if c.isalpha() else c for c in isin)
    total = 0
    dbl = False
    for d in reversed(expanded):
        n = int(d)
        if dbl:
            n *= 2
            if n > 9:
                n -= 9
        total += n
        dbl = not dbl
    return total % 10 == 0

# Filename metadata 
MONTH_MAP = {
    "JAN":"Jan","FEB":"Feb","MAR":"Mar","APR":"Apr","MAY":"May","JUN":"Jun",
    "JUL":"Jul","AUG":"Aug","SEP":"Sep","SEPT":"Sep","OCT":"Oct","NOV":"Nov","DEC":"Dec"
}
FILENAME_RE = re.compile(
    r"(?P<prefix>[A-Z0-9]+)_(?P<code>[A-Z0-9]+)_(?P<day>\d{1,2})(?P<mon>[A-Za-z]{3,4})(?P<year>\d{4})",
)

def parse_from_filename(name: str) -> dict:
    out = {}
    stem = Path(name).stem
    m = FILENAME_RE.search(stem)
    if not m:
        return out
    prefix = m.group("prefix")
    code = m.group("code")
    day = m.group("day")
    mon = m.group("mon").upper()
    year = m.group("year")
    mon_std = MONTH_MAP.get(mon, mon.title()[:3])
    out["filename_code"] = code
    out["filename_maturity"] = f"{int(day)} {mon_std} {year}"
    if ISIN_RE.fullmatch(prefix) and isin_is_valid(prefix):
        out["filename_isin"] = prefix
    return out

# spaCy 
import spacy
try:
    nlp = spacy.load("en_core_web_sm")
except OSError:
    raise SystemExit(
        "spaCy model 'en_core_web_sm' is not installed.\n"
        "Run:  python -m spacy download en_core_web_sm"
    )

def clean_orgs(orgs: List[str]) -> List[str]:
    cleaned, seen = [], set()
    bad_fragments = {
        "Agreement","Board of Directors","Transaction Documents","Event of Default",
        "Right of First Refusal","Preference Shares","Share Subscription",
        "Sponsor & Key Persons","Sponsor and Key Persons","Key Persons",
        "Closing Date","Legal Counsel","ESOP","IPO","IRR",
        "Table","Company"
    }
    for o in orgs:
        s = " ".join(o.split())
        if not s or len(s) < 3 or len(s) > 80:
            continue
        if s.lower().startswith("the "):
            continue
        if any(cur in s for cur in ["USD","EUR","GBP","AED","SAR","INR","$","€","£"]):
            continue
        if any(x in s for x in bad_fragments):
            continue
        if "Sponsor" in s:
            continue
        k = s.lower()
        if k in seen:
            continue
        seen.add(k)
        cleaned.append(s)
    return cleaned

def spacy_extract(text: str) -> Dict[str, List[str]]:
    doc = nlp(text)
    orgs = [e.text for e in doc.ents if e.label_ == "ORG"]
    dates = [e.text for e in doc.ents if e.label_ == "DATE"]
    money = [e.text for e in doc.ents if e.label_ == "MONEY"]
    def dedup(seq):
        out, seen = [], set()
        for x in seq:
            k = x.strip()
            if k and k not in seen:
                seen.add(k)
                out.append(k)
        return out
    return {"ORG": dedup(clean_orgs(orgs)), "DATE": dedup(dates), "MONEY": dedup(money)}

#Regex extraction 
def regex_extract(text: str) -> Dict[str, List[str]]:
    #ISINs
    raw_isins = set(ISIN_RE.findall(text))
    isins = sorted([i for i in raw_isins if isin_is_valid(i)])

    #Dates 
    dates = sorted({m.group(0).strip() for m in DATE_RE.finditer(text)})

    #Amounts
    amounts, seen_amt = [], set()
    for m in AMOUNT_RE.finditer(text):
        val = m.group(0).strip()
        digits_only = re.sub(r"[^\d]", "", val)
        has_sym_or_code = any(tok in val for tok in ("USD","EUR","GBP","AED","SAR","INR","$","€","£"))
        has_thousand = "," in val
        large = digits_only.isdigit() and len(digits_only) >= 4  
        is_year = bool(re.fullmatch(r"(19|20)\d{2}", val))
        nonzero_present = any(ch != "0" for ch in digits_only)

        if not (has_sym_or_code or has_thousand or large):
            continue
        if is_year and not (has_sym_or_code or has_thousand):
            continue
        if not nonzero_present:
            continue
        if re.fullmatch(r"(USD|EUR|GBP|AED|SAR|INR)", val):
            continue

        if val not in seen_amt:
            seen_amt.add(val)
            amounts.append(val)

    #Percents
    pcts = sorted(set(PCT_RE.findall(text)))

    #Ticker-like codes 
    tickers = []
    for t in TICKERISH_RE.findall(text):
        if t in raw_isins or t.upper() in TICKER_STOP:
            continue
        if TENOR_OR_MULT.match(t):
            continue
        if t.isalpha() and not any(ch.isdigit() for ch in t):
            if not (2 <= len(t) <= 5):  
                continue
        tickers.append(t)
    tickers = sorted(set(tickers))

    return {
        "isins": isins,
        "dates_regex": dates,
        "amounts_regex": amounts,
        "percentages": pcts,
        "codes_like_ticker": tickers,
    }

#Coupon extraction 
def extract_coupon(text: str) -> Optional[str]:
    """
    Prefer a % within ~12 tokens of coupon/rate/interest/margin/yield.
    Else pick first reasonable % (0 < x <= 25).
    Also accept patterns like 'coupon of 5.25%' or 'fixed rate 7% p.a.'.
    """
    tokens = re.split(r"(\W+)", text)
    lower_tokens = [t.lower() for t in tokens]

    #direct windowed search
    perc_matches = [(m.start(), m.group(0)) for m in PCT_RE.finditer(text)]
    def token_index_for_charpos(pos: int) -> int:
        count = 0
        for i, t in enumerate(tokens):
            count += len(t)
            if count > pos:
                return i
        return len(tokens) - 1

    anchors = {"coupon", "rate", "interest", "margin", "yield", "p.a", "pa", "annual"}
    for pos, pct in perc_matches:
        ti = token_index_for_charpos(pos)
        left = max(0, ti - 12)
        right = min(len(tokens) - 1, ti + 12)
        win = " ".join(lower_tokens[left:right+1])
        if any(a in win for a in anchors):
            return pct

    #fallback: first reasonable percent
    for _, pct in perc_matches:
        try:
            v = float(pct.replace("%", "").strip())
            if 0 < v <= 25:
                return pct
        except:
            continue
    return None

#Date ranking 
DAY_MON_YEAR = re.compile(
    r"^\d{1,2}\s?(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Sept|Oct|Nov|Dec)[a-z]*\s?\d{2,4}$",
    re.IGNORECASE,
)
ISO_YMD = re.compile(r"^\d{4}-\d{2}-\d{2}$")
SLASHED = re.compile(r"^\d{1,2}[\/-]\d{1,2}[\/-]\d{2,4}$")
PLAIN_YEAR = re.compile(r"^(19|20)\d{2}$")
DURATION_WORDS = {"day", "days", "month", "months", "year", "years", "annual", "monthly", "fiscal"}

def pick_best_maturity(dates_regex: List[str], dates_spacy: List[str], filename_maturity: Optional[str]) -> Optional[str]:
    if filename_maturity:
        return filename_maturity
    candidates = list(dict.fromkeys(dates_regex + dates_spacy))  
    filtered = []
    for d in candidates:
        low = d.lower()
        if any(w in low for w in DURATION_WORDS):
            continue
        filtered.append(d)
    for d in filtered:
        if DAY_MON_YEAR.match(d) or ISO_YMD.match(d) or SLASHED.match(d):
            return d
    for d in filtered:
        if not PLAIN_YEAR.match(d):
            return d
    return None

#Amount normalization 
CURRENCY_CODES = ["USD", "EUR", "GBP", "AED", "SAR", "INR"]
SYMBOL_TO_CODE = {"$": "USD", "€": "EUR", "£": "GBP"}

def detect_document_currency(text: str, money_spacy: List[str]) -> Optional[str]:
    counts = Counter()

    
    for code in CURRENCY_CODES:
        for _ in re.finditer(rf"\b{code}\b", text):
            counts[code] += 1

    
    for sym, code in SYMBOL_TO_CODE.items():
        counts[code] += text.count(sym)

    
    for m in money_spacy:
        s = m.strip()
        for code in CURRENCY_CODES:
            if s.startswith(code):
                counts[code] += 2  
        if s and s[0] in SYMBOL_TO_CODE:
            counts[SYMBOL_TO_CODE[s[0]]] += 2

    if not counts:
        return None
    most_common = counts.most_common()
    
    return most_common[0][0]

def format_with_commas(num_str: str) -> str:
    #keep decimals if present
    digits = re.sub(r"[^\d.]", "", num_str)
    if digits.count(".") > 1:
        
        return num_str
    if "." in digits:
        int_part, frac = digits.split(".", 1)
        try:
            int_fmt = f"{int(int_part):,}"
            return f"{int_fmt}.{frac}"
        except:
            return num_str
    else:
        try:
            return f"{int(digits):,}"
        except:
            return num_str

def normalize_amounts_infer_currency(text: str, amounts: List[str], money_spacy: List[str]) -> List[str]:
    inferred = detect_document_currency(text, money_spacy)
    normalized = []
    seen = set()
    for val in amounts:
        has_code = any(code in val for code in CURRENCY_CODES)
        has_symbol = any(sym in val for sym in SYMBOL_TO_CODE.keys())
        
        if not has_code and not has_symbol and inferred:
            num_fmt = format_with_commas(val)
            val_norm = f"{inferred} {num_fmt}"
        else:
            val_norm = val  
        if val_norm not in seen:
            seen.add(val_norm)
            normalized.append(val_norm)
    return normalized

# Notional merge 
def choose_notional_list(amounts_regex: List[str], money_spacy: List[str]) -> List[str]:
    combined, seen = [], set()
    for lst in (amounts_regex, money_spacy):
        for a in lst:
            if a not in seen:
                seen.add(a)
                combined.append(a)
    return combined

#Issuer choice
def choose_primary_org(orgs: List[str], filename_code: Optional[str]) -> Optional[str]:
    if orgs:
        prefer = [o for o in orgs if any(k in o for k in ["Bank","Limited","Ltd","PLC","Inc","LLC","Company","Holdings","Capital","Insurance"])]
        return prefer[0] if prefer else orgs[0]
    # fallback to filename code if no ORG found
    return filename_code

#Dataclass
@dataclass
class FinalOutput:
    file_name: str
    summary: Dict[str, Optional[str] | List[str]]
    raw: Dict[str, List[str]]

    def to_json(self) -> str:
        return json.dumps(asdict(self), indent=2, ensure_ascii=False)

#Merge + build
def merge_and_build(filename: str, path: Path, text: str) -> FinalOutput:
    rex = regex_extract(text)
    spx = spacy_extract(text)
    meta = parse_from_filename(filename)

    #merge ISINs with filename
    isins = set(rex["isins"])
    if "filename_isin" in meta:
        isins.add(meta["filename_isin"])
    isins = sorted(isins)

    #merge dates with filename
    dates_regex = list(dict.fromkeys(rex["dates_regex"]))
    if meta.get("filename_maturity"):
        dates_regex = [*dates_regex, meta["filename_maturity"]]

    #normalize notionals with inferred doc currency
    merged_amounts = choose_notional_list(rex["amounts_regex"], spx["MONEY"])
    normalized_amounts = normalize_amounts_infer_currency(text, merged_amounts, spx["MONEY"])

    issuer = choose_primary_org(spx["ORG"], meta.get("filename_code"))
    maturity = pick_best_maturity(dates_regex, spx["DATE"], meta.get("filename_maturity"))
    coupon = extract_coupon(text)

    final = FinalOutput(
        file_name=filename,
        summary={
            "isin": isins[0] if isins else None,
            "issuer": issuer,
            "instrument_code": meta.get("filename_code") or (rex["codes_like_ticker"][0] if rex["codes_like_ticker"] else None),
            "maturity_date": maturity,
            "coupon": coupon,
            "notional_amounts": normalized_amounts,
        },
        raw={
            "isins": isins,
            "orgs": spx["ORG"],
            "dates": list(dict.fromkeys(dates_regex + spx["DATE"])),
            "amounts": normalized_amounts,
            "codes_like_ticker": rex["codes_like_ticker"],
            "percentages": rex["percentages"],
            "filename_code": [meta["filename_code"]] if meta.get("filename_code") else [],
            "filename_maturity": [meta["filename_maturity"]] if meta.get("filename_maturity") else [],
        },
    )
    return final

#Runner (with CSV export) 
def extract_from_file(path: Path) -> Tuple[Optional[FinalOutput], Optional[str]]:
    ext = path.suffix.lower()
    reader = READERS.get(ext)
    if not reader:
        return None, f"Skipping unsupported file type: {path.name}"
    try:
        text = reader(path)
    except Exception as e:
        return None, f"Failed to read {path.name}: {e}"
    return merge_and_build(path.name, path, text), None

def main() -> None:
    if not DATA_DIR.exists():
        print(f"Missing data folder: {DATA_DIR}")
        return

    preferred = [
        "FR001400QV82_AVMAFC_30Jun2028.txt",
        "BankABC_TermSheet_Template.pdf",
        "ZF4894_ALV_07Aug2026_physical.docx",
    ]
    targets: List[Path] = [DATA_DIR / n for n in preferred if (DATA_DIR / n).exists()]
    if not targets:
        targets = [p for p in sorted(DATA_DIR.iterdir()) if p.suffix.lower() in READERS]

    if not targets:
        print(f"No supported files found in {DATA_DIR}. Put .txt/.pdf/.docx there.")
        return

    print(f">>> Processing {len(targets)} file(s) from {DATA_DIR}...\n")

    #Collect rows for CSV
    csv_rows = []
    for path in targets:
        result, err = extract_from_file(path)
        if err:
            print(err)
            continue
        if not result:
            continue

        s = result.summary
        print(f"=== {result.file_name} ===")
        print(f"ISIN: {s['isin'] or '—'}")
        print(f"Issuer: {s['issuer'] or '—'}")
        print(f"Instrument code: {s['instrument_code'] or '—'}")
        print(f"Maturity: {s['maturity_date'] or '—'}")
        print(f"Coupon: {s['coupon'] or '—'}")
        print(f"Notional amounts: {s['notional_amounts'] if s['notional_amounts'] else '—'}\n")

        out_path = OUT_DIR / f"{Path(path).stem}.json"
        out_path.write_text(result.to_json(), encoding="utf-8")
        print(f"Saved JSON → {out_path}\n")

        csv_rows.append({
            "file_name": result.file_name,
            "isin": s["isin"] or "",
            "issuer": s["issuer"] or "",
            "instrument_code": s["instrument_code"] or "",
            "maturity_date": s["maturity_date"] or "",
            "coupon": s["coupon"] or "",
            "notional_amounts": "; ".join(s["notional_amounts"]) if s["notional_amounts"] else "",
        })

    #Write CSV
    if csv_rows:
        csv_path = OUT_DIR / "summary.csv"
        with csv_path.open("w", newline="", encoding="utf-8") as f:
            writer = csv.DictWriter(
                f,
                fieldnames=["file_name", "isin", "issuer", "instrument_code", "maturity_date", "coupon", "notional_amounts"]
            )
            writer.writeheader()
            writer.writerows(csv_rows)
        print(f"Saved CSV  → {csv_path}")

    print("Done ")

if __name__ == "__main__":
    main()
