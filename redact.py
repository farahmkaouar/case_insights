#!/usr/bin/env python3
"""
CaseLens AI local redaction helper (TEST TOOL - no production guarantee)
=======================================================================
Run this LOCALLY, before uploading any transcript. It:
  1. masks labelled identifier fields (e.g. "Email: ...", "Passport number: ...")
  2. masks structured identifiers in free text (email, phone, payment card with Luhn check,
     IBAN, keyword-anchored booking / passport / loyalty / ticket numbers, IP addresses)
  3. flags lines for MANUAL REVIEW that regex cannot handle reliably
     (names, addresses, postcodes, dates of birth, confidential / health / financial wording)
  4. re-scans the output and refuses to mark it "ready" while anything is unresolved.

Raw identifier values are never written to the log; only category, line number and a short
fingerprint (hash) so you can trace a finding without re-exposing it.

Standard library only. No network access. English + German keywords.

Usage:
    python insightflow_redact.py INPUT.txt [-o OUTPUT.txt] [--log LOG.csv]
Exit codes:
    0 = masked, no review flags      -> still do a quick human check before upload
    2 = masked, but REVIEW REQUIRED  -> resolve flagged lines by hand, then re-run
    3 = residual identifiers detected in the output -> DO NOT UPLOAD
"""
import argparse, csv, hashlib, re, sys
from pathlib import Path

# ---------- 1. Labelled fields: everything after the label is masked ----------
FIELD_LABELS = {
    "NAME":      r"(?:passenger|customer|full|first|last|sur)?\s*name|vorname|nachname|name des fluggasts",
    "EMAIL":     r"e-?mail(?: address)?|e-?mail-adresse",
    "PHONE":     r"phone(?: number)?|mobile|telephone|tel\.?|telefon(?:nummer)?|handy(?:nummer)?",
    "BOOKING":   r"booking (?:reference|ref\.?|code)|pnr|record locator|reservation (?:number|code)|buchungs(?:nummer|code|referenz)",
    "PASSPORT":  r"passport(?: number| no\.?)?|reisepass(?:nummer)?|id card(?: number)?|personalausweis(?:nummer)?",
    "CARD":      r"(?:payment |credit |debit )?card(?: test)?(?: number| no\.?)?|kreditkarte(?:nnummer)?|kartennummer",
    "LOYALTY":   r"loyalty (?:id|number)|frequent flyer(?: number| id)?|miles? (?:id|number)|vielflieger(?:nummer)?|kundennummer|customer (?:id|number)",
    "ADDRESS":   r"(?:home |postal |street )?address|anschrift|adresse|wohnort",
    "DOB":       r"date of birth|dob|birth ?date|geburtsdatum",
    "TICKET":    r"(?:e-?)?ticket (?:number|no\.?)|ticketnummer",
    "IBAN":      r"iban|bank account|kontonummer",
}
FIELD_RE = [(cat, re.compile(rf"^(\s*(?:{pat})\s*[:=]\s*)(.+)$", re.I)) for cat, pat in FIELD_LABELS.items()]

# ---------- 2. Structured patterns in free text ----------
def luhn_ok(digits: str) -> bool:
    s, alt = 0, False
    for d in reversed(digits):
        n = int(d)
        if alt:
            n *= 2
            if n > 9: n -= 9
        s += n; alt = not alt
    return s % 10 == 0

PATTERNS = [
    ("EMAIL",   re.compile(r"\b[\w.+-]+@[\w-]+(?:\.[\w-]+)+\b"), None),
    ("IBAN",    re.compile(r"\b[A-Z]{2}\d{2}(?:\s?[A-Z0-9]{4}){3,7}(?:\s?[A-Z0-9]{1,4})?\b"), None),
    ("CARD",    re.compile(r"\b(?:\d[ -]?){13,19}\b"), lambda m: luhn_ok(re.sub(r"\D", "", m.group()))),
    # phone: needs >= 8 digits so durations, prices and times ("45 minutes", "60 euros") survive
    ("PHONE",   re.compile(r"(?<![\w])(?:\+|00)?\d[\d ()./-]{6,}\d(?![\w])"),
                lambda m: len(re.sub(r"\D", "", m.group())) >= 8 and not re.fullmatch(r"\d{1,2}[./-]\d{1,2}[./-]\d{2,4}", m.group().strip())),
    ("BOOKING", re.compile(r"\b(?i:booking (?:ref(?:erence)?|code)|pnr|record locator|buchungs(?:nummer|code))\b[\s:#=.-]{0,3}((?=[A-Z0-9]*\d)[A-Z0-9]{5,8})\b(?!_)"), None),
    ("PASSPORT",re.compile(r"\b(?i:passport|reisepass)(?i: number| no\.?|nummer)?\b[\s:#=.-]{0,3}((?=[A-Z0-9-]*\d)[A-Z0-9-]{6,20})\b(?!_)"), None),
    ("LOYALTY", re.compile(r"\b(?i:loyalty|frequent flyer|vielflieger)(?i: id| number|nummer)?\b[\s:#=.-]{0,3}((?=[A-Z0-9-]*\d)[A-Z0-9-]{5,20})\b(?!_)"), None),
    ("TICKET",  re.compile(r"\b\d{3}-?\d{10}\b"), None),
    ("IP",      re.compile(r"\b(?:\d{1,3}\.){3}\d{1,3}\b"), None),
]

# ---------- 3. Review flags (not masked automatically: too many false positives) ----------
REVIEW = [
    ("NAME?",         re.compile(r"(?i)\b(?:my name is|i am called|ich heiße|mein name ist)\b|\b(?:Mr|Mrs|Ms|Dr|Herr|Frau)\.?\s+[A-ZÄÖÜ][a-zäöüß]+")),
    ("ADDRESS?",      re.compile(r"(?i)\b\d{1,4}\s+\w+(?:\s\w+)?\s(?:street|st\.|road|rd\.|lane|avenue|ave\.|way|close|drive)\b|\b\w+(?:straße|strasse|str\.|weg|platz|allee|gasse)\s+\d{1,4}\w?\b")),
    ("POSTCODE?",     re.compile(r"\b\d{5}\s+[A-ZÄÖÜ][a-zäöüß]+|\b[A-Z]{1,2}\d[A-Z\d]?\s?\d[A-Z]{2}\b")),
    ("DATE?",         re.compile(r"\b\d{1,2}[./-]\d{1,2}[./-](?:19|20)\d{2}\b")),
    ("CONFIDENTIAL?", re.compile(r"(?i)\b(?:confidential|internal only|do not share|nda|trade secret|salary|contract value|vertraulich|intern|geheim|gehalt)\b")),
    ("HEALTH?",       re.compile(r"(?i)\b(?:diagnos\w*|medication|pregnan\w*|disabilit\w*|wheelchair|illness|surgery|krankheit|behinderung|schwanger\w*|medikament\w*|rollstuhl)\b")),
    ("ID-LIKE TOKEN?", re.compile(r"\b(?=[A-Z0-9-]*[A-Z])(?=[A-Z0-9-]*\d{4})[A-Z0-9-]{6,20}\b")),
    ("ORG/ROLE?",     re.compile(r"(?i)\b(?:my (?:employer|company|client) (?:is|was)|i work (?:for|at)|ich arbeite (?:bei|für))\b")),
]

def fp(value: str) -> str:
    return hashlib.sha256(value.encode("utf-8")).hexdigest()[:8]

def redact_line(line: str, lineno: int, log: list) -> str:
    # labelled fields first
    for cat, rx in FIELD_RE:
        m = rx.match(line)
        if m and re.fullmatch(r"\[[A-Z]+_REDACTED\]", m.group(2).strip()):
            return line  # already masked
        if m:
            log.append((lineno, cat, "MASKED (labelled field)", fp(m.group(2).strip())))
            return f"{m.group(1)}[{cat}_REDACTED]"
    out = line
    for cat, rx, check in PATTERNS:
        def sub(m, cat=cat, check=check):
            if check and not check(m):
                return m.group()
            if m.lastindex:  # keyword-anchored: mask only the captured value, keep the keyword
                val = m.group(1)
                log.append((lineno, cat, "MASKED (pattern)", fp(val)))
                return m.group().replace(val, f"[{cat}_REDACTED]")
            log.append((lineno, cat, "MASKED (pattern)", fp(m.group())))
            return f"[{cat}_REDACTED]"
        out = rx.sub(sub, out)
    for cat, rx in REVIEW:
        for m in rx.finditer(out):
            if "_REDACTED]" in m.group():
                continue
            log.append((lineno, cat, "REVIEW REQUIRED", fp(m.group())))
    return out

def residual_scan(text: str) -> list:
    hits = []
    for cat, rx, check in PATTERNS:
        for m in rx.finditer(text):
            if "_REDACTED]" in m.group() or (check and not check(m)):
                continue
            if m.lastindex and "_REDACTED]" in m.group():
                continue
            hits.append(cat)
    return hits

def main():
    ap = argparse.ArgumentParser(description="Local identifier masking for CaseLens AI transcripts (test tool).")
    ap.add_argument("input"); ap.add_argument("-o", "--output"); ap.add_argument("--log")
    a = ap.parse_args()
    src = Path(a.input)
    dst = Path(a.output) if a.output else src.with_name(src.stem + "_REDACTED" + src.suffix)
    logp = Path(a.log) if a.log else src.with_name(src.stem + "_redaction_log.csv")
    log, out_lines = [], []
    for i, line in enumerate(src.read_text(encoding="utf-8").splitlines(), 1):
        out_lines.append(redact_line(line, i, log))
    text = "\n".join(out_lines) + "\n"
    residual = residual_scan(text)
    review = [r for r in log if r[2] == "REVIEW REQUIRED"]
    masked = [r for r in log if r[2].startswith("MASKED")]
    if residual:
        status = "DO NOT UPLOAD: residual identifiers detected"
    elif review:
        status = "REVIEW REQUIRED before upload"
    else:
        status = "Masked; no review flags (still do a quick human check)"
    header = (f"# CaseLens AI redaction status: {status}\n"
              f"# Masked items: {len(masked)} | Review flags: {len(review)} | Source file: {src.name}\n")
    dst.write_text(header + text, encoding="utf-8")
    with logp.open("w", newline="", encoding="utf-8") as f:
        w = csv.writer(f); w.writerow(["line", "category", "action", "value_fingerprint"]); w.writerows(log)
    print(f"Output : {dst}\nLog    : {logp}\nMasked : {len(masked)}\nReview : {len(review)}\nStatus : {status}")
    if review:
        print("Lines to review by hand:", ", ".join(sorted({str(r[0]) for r in review}, key=int)))
    sys.exit(3 if residual else 2 if review else 0)

if __name__ == "__main__":
    main()
