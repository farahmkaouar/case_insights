#!/usr/bin/env python3
"""
CaseLens AI - interview analysis and benchmark evaluation (AeroNova synthetic case)
==================================================================================
Paths are resolved relative to the project root (CaseLens-AI/), so it can be run from anywhere:

    python 03_Scripts/analysis.py analyze    # build 04_Outputs/Customer_Experience_Report.xlsx
    python 03_Scripts/analysis.py evaluate   # build 05_Evaluation/Evaluation_Report.xlsx
    python 03_Scripts/analysis.py all        # both (default)

What it does
- Parses the 20 transcripts and verifies every quotation verbatim against the stated passenger
  answer (the script stops if any quote fails).
- Builds the three-sheet consulting workbook with live Excel formulas over the coded evidence.
- Evaluates the frozen coding against 05_Evaluation/Ground_Truth.xlsx (precision/recall/F1,
  outcome, quotation and numerical accuracy).

The coded evidence (EVIDENCE, OUTCOMES) was produced BEFORE the ground truth was opened.
Do not edit it to match the reference labels: that would invalidate the evaluation.
Labeled examples (DEV-001..003) are guidance only and are not part of any statistic.

Requirements: Python 3.10+, pandas, openpyxl. Optional: LibreOffice ("soffice") so that
`evaluate` can read formula results without opening the report in Excel first.
"""
import re, sys, json, csv, shutil, hashlib, subprocess, tempfile, argparse
from pathlib import Path
import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter as CL
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.formatting.rule import ColorScaleRule, CellIsRule
from openpyxl.chart import BarChart, Reference

ROOT = Path(__file__).resolve().parent.parent
DATA = ROOT / "02_Data"
TX = DATA / "Interview_Transcripts.txt"
MD = DATA / "Segment_Metadata.csv"
REPORT = ROOT / "04_Outputs" / "Customer_Experience_Report.xlsx"
GT_FILE = ROOT / "05_Evaluation" / "Ground_Truth.xlsx"
EVAL_OUT = ROOT / "05_Evaluation" / "Evaluation_Report.xlsx"


def sha256(p):
    return hashlib.sha256(Path(p).read_bytes()).hexdigest()


def recalculated_copy(path):
    """Return a path whose formula cells carry cached values.
    openpyxl writes formulas without results; Excel computes them on open (fullCalcOnLoad).
    For headless evaluation a temporary copy is recalculated with LibreOffice, if installed."""
    wb = load_workbook(path, data_only=True)
    if wb["Executive Dashboard"]["A5"].value is not None:
        return path
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not soffice:
        sys.exit("Formula results are not cached in %s. Open it once in Excel, save it, and re-run "
                 "'evaluate' (or install LibreOffice)." % Path(path).name)
    tmp = Path(tempfile.mkdtemp())
    subprocess.run([soffice, "--headless", "--calc", "--convert-to", "xlsx", "--outdir", str(tmp), str(path)],
                   check=True, capture_output=True, timeout=180)
    return tmp / Path(path).name


# =====================================================================================
# CODED EVIDENCE (frozen before ground-truth exposure)
# =====================================================================================
# Coding of the 20 AeroNova interviews (AN-001..AN-020).
# One row per interview x canonical theme x polarity. Quotes are verified
# programmatically against the passenger answers in build.py.
# Labeled examples (DEV-001..003) were used as guidance only and are NOT included.

THEMES = [
    ("PRICE", "Pricing transparency", "Booking"),
    ("FLEX", "Ticket flexibility", "Booking"),
    ("DIGITAL", "Digital usability", "Pre-flight"),
    ("CHECKIN", "Check-in process", "Pre-flight"),
    ("BOARD", "Boarding / seating together", "Airport & departure"),
    ("COMMS", "Disruption / gate communication", "Airport & departure"),
    ("DELAY", "Flight punctuality / disruption", "Airport & departure"),
    ("COMFORT", "Cabin comfort / cleanliness", "In-flight"),
    ("CREW", "Cabin crew service", "In-flight"),
    ("BAG", "Baggage handling / allowance", "Arrival"),
    ("ACCESS", "Accessibility assistance", "Arrival"),
    ("REFUND", "Complaint / refund handling", "Post-flight"),
]

N, P = "Negative", "Positive"

EVIDENCE = [
    # AN-001
    ("AN-001", "FLEX", N, "A2", "The booking page offered a flexible fare but I couldn't see what changing to a different flight would actually cost."),
    ("AN-001", "DELAY", N, "A3", "We left almost an hour late."),
    ("AN-001", "COMMS", N, "A3", "The screen at the gate kept showing the original boarding time and nobody explained what was happening until people started asking."),
    ("AN-001", "CREW", P, "A4", "It didn't give me the hour back, but it made me feel less annoyed."),
    # AN-002
    ("AN-002", "PRICE", P, "A2", "I could see that a same-day change was included and the total amount before payment matched the confirmation. That makes me trust the pricing."),
    ("AN-002", "FLEX", P, "A2", "When my meeting ended earlier than expected, I changed flights myself and didn't have to ask our travel desk to do it."),
    ("AN-002", "DELAY", P, "A3", "We took off on time and arrived a few minutes early."),
    ("AN-002", "BOARD", P, "A3", "Boarding started in the order shown on my pass, and the gate was ready when I got there."),
    ("AN-002", "CREW", P, "A4", "The cabin team were efficient without being intrusive."),
    ("AN-002", "COMFORT", P, "A4", "The seat had enough room for me to open my laptop before departure."),
    # AN-003
    ("AN-003", "DELAY", N, "A2", "The first flight arrived late enough that I missed the onward connection."),
    ("AN-003", "COMMS", N, "A2", "The app told me to check the airport screens, but the screens did not say where I should go."),
    ("AN-003", "FLEX", N, "A3", "There was a replacement flight that evening, but I could not select it myself."),
    ("AN-003", "DIGITAL", N, "A3", "The app simply showed the old itinerary as completed."),
    ("AN-003", "COMFORT", N, "A4", "On the longer sector my seat felt cramped and the reading light didn't work."),
    ("AN-003", "REFUND", N, "A5", "I submitted everything and still had no substantive response three weeks later."),
    # AN-004
    ("AN-004", "PRICE", P, "A2", "I knew exactly what the ticket included because the booking summary showed the full price and the change conditions together. I trust that part of AeroNova's offer."),
    ("AN-004", "DELAY", N, "A3", "We were about forty minutes late because the incoming aircraft was delayed."),
    ("AN-004", "COMMS", P, "A3", "The app gave an updated departure estimate early on and the gate agent repeated it."),
    ("AN-004", "CREW", P, "A4", "They greeted everyone warmly and periodically checked on the passengers who had been stuck there for the longest time. That really softened my irritation."),
    # AN-005
    ("AN-005", "PRICE", N, "A2", "The initial fare looked reasonable, but after I selected a normal cabin bag the total jumped by nearly sixty euros."),
    ("AN-005", "CHECKIN", N, "A3", "The mobile check-in kept sending me back to the start when I entered the document details."),
    ("AN-005", "DIGITAL", N, "A3", "I tried on two devices and eventually printed my boarding pass at the airport kiosk."),
    ("AN-005", "DELAY", P, "A4", "The actual flight was punctual."),
    ("AN-005", "CREW", P, "A4", "The onboard team were friendly and brought a glass of water when I asked for one."),
    # AN-006
    ("AN-006", "FLEX", P, "A2", "I was expecting an exchange to take a phone call, but the booking page displayed alternative dates and a clear confirmation of the change."),
    ("AN-006", "BOARD", P, "A3", "We boarded without a long queue and arrived at the expected time."),
    ("AN-006", "DELAY", P, "A3", "We boarded without a long queue and arrived at the expected time."),
    ("AN-006", "COMFORT", P, "A4", "The seat was comfortable enough that I got several hours of sleep."),
    ("AN-006", "CREW", P, "A4", "The cabin attendant asked whether I preferred to eat later, rather than waking me when everyone else ate. I found that thoughtful."),
    # AN-007
    ("AN-007", "PRICE", N, "A2", "By the time I added the small suitcase and a seat the cost was almost twice as much. I felt misled, because the comparison page had made it look like the cheapest option."),
    ("AN-007", "DELAY", N, "A3", "On the way out we had to wait nearly two hours after reaching the gate."),
    ("AN-007", "COMMS", N, "A3", "There was no message explaining the new departure time."),
    ("AN-007", "COMFORT", N, "A4", "The seat pocket had crumbs and the tray table was sticky."),
    # AN-008
    ("AN-008", "PRICE", P, "A2", "It increased my trust because I could compare the total rather than just the headline fare."),
    ("AN-008", "CHECKIN", P, "A3", "Check-in was very easy on my phone."),
    ("AN-008", "DIGITAL", P, "A3", "The boarding pass appeared immediately and the gate number was visible when I opened it."),
    ("AN-008", "BOARD", P, "A3", "I arrived with time to spare and there was a clear queue."),
    ("AN-008", "CREW", P, "A4", "The cabin crew answered a question about the destination and seemed genuinely cheerful."),
    ("AN-008", "COMFORT", P, "A4", "The cabin looked clean too."),
    # AN-009
    ("AN-009", "COMFORT", N, "A2", "The seat felt narrow for a flight of that length and the entertainment screen restarted twice."),
    ("AN-009", "DELAY", N, "A3", "We departed about ninety minutes late."),
    ("AN-009", "COMMS", P, "A3", "The captain explained that a technical check was taking longer than planned, and another announcement came half an hour later."),
    ("AN-009", "CREW", P, "A4", "One of the crew noticed I couldn't get comfortable and brought an extra pillow."),
    # AN-010
    ("AN-010", "PRICE", N, "A2", "At checkout a separate charge appeared for selecting a seat, and the wording made me think the charge was required."),
    ("AN-010", "BAG", N, "A3", "My suitcase was not on the carousel when I arrived."),
    ("AN-010", "REFUND", N, "A4", "The reply told me the case was closed without explaining whether any costs would be reimbursed."),
    ("AN-010", "CREW", P, "A5", "The people on board were polite and the flight itself was fine. That does not change my overall judgment, though."),
    # AN-011
    ("AN-011", "PRICE", P, "A2", "I compared the standard and changeable tickets and could see both complete totals in one place."),
    ("AN-011", "FLEX", P, "A2", "The airline let me move the return to a later flight without a change charge because there was no fare difference."),
    ("AN-011", "DELAY", P, "A3", "The flight arrived on time."),
    ("AN-011", "COMMS", P, "A3", "A notification about a gate change came through well before boarding and I had time to move."),
    ("AN-011", "CREW", P, "A4", "The crew were friendly, and I noticed they helped a passenger find space for a small bag without making a fuss."),
    # AN-012
    ("AN-012", "PRICE", P, "A2", "The booking receipt listed every charge and I knew what I was purchasing. I think the airline is honest about that."),
    ("AN-012", "COMFORT", N, "A3", "Unfortunately the seat recline mechanism was faulty and the power outlet had no electricity."),
    ("AN-012", "CREW", P, "A4", "The attendant was sympathetic and offered a blanket."),
    ("AN-012", "REFUND", P, "A5", "Afterwards I contacted the service team and they offered a partial refund of the upgrade within a week. That seemed fair."),
    # AN-013
    ("AN-013", "PRICE", N, "A2", "I felt the original price was misleading and lost confidence in it."),
    ("AN-013", "BOARD", N, "A2", "At boarding there was no clear family queue."),
    ("AN-013", "BAG", N, "A3", "I found the size information confusing and we had to move belongings around with the children standing beside us."),
    ("AN-013", "CREW", P, "A4", "They were kind and patient."),
    # AN-014
    ("AN-014", "CHECKIN", P, "A2", "Check-in was good."),
    ("AN-014", "DIGITAL", P, "A2", "The app kept our boarding passes together, and I could show all three of them from one phone."),
    ("AN-014", "BOARD", P, "A2", "There was an announcement inviting families with younger children to board first."),
    ("AN-014", "DELAY", N, "A3", "We sat on the aircraft for about an hour without leaving."),
    ("AN-014", "COMMS", N, "A3", "There were a few announcements, but none gave us a realistic idea of how long we would be there."),
    ("AN-014", "CREW", P, "A4", "That genuinely made me feel better about the delay."),
    # AN-015
    ("AN-015", "DELAY", N, "A2", "The first flight landed late and we had to hurry through the terminal for the connection."),
    ("AN-015", "COMMS", N, "A2", "The information on the mobile pass still showed the old gate, which had changed."),
    ("AN-015", "BAG", N, "A3", "When we arrived, the children's suitcase was missing. It took two days for it to be delivered."),
    ("AN-015", "REFUND", N, "A4", "After two emails and a call I still could not get a decision on the expenses."),
    # AN-016
    ("AN-016", "PRICE", P, "A2", "We knew what was included and I trusted the total."),
    ("AN-016", "BAG", P, "A2", "The stroller was tagged at the gate and returned just outside the aircraft at our destination."),
    ("AN-016", "CHECKIN", P, "A3", "We checked in at home and the three seats were together."),
    ("AN-016", "BOARD", P, "A3", "Families were invited to board early, and there was no pressure from the queue behind us."),
    ("AN-016", "CREW", P, "A4", "The cabin team were attentive and made sure we had a little time to get organised."),
    ("AN-016", "COMFORT", P, "A4", "I found the seat and the cabin generally clean."),
    # AN-017
    ("AN-017", "DELAY", N, "A2", "On the first leg we left nearly an hour late."),
    ("AN-017", "COMMS", N, "A2", "Nobody at the gate told us whether our connections were still realistic."),
    ("AN-017", "BAG", P, "A3", "I was surprised to see my suitcase arriving at the final destination on the same flight."),
    ("AN-017", "CREW", P, "A4", "That small bit of reassurance calmed me down."),
    # AN-018
    ("AN-018", "PRICE", P, "A2", "The fare and the bag allowance were clearly displayed before I booked."),
    ("AN-018", "BAG", P, "A2", "The suitcase was delivered in good condition, which I appreciated because I had packed a few fragile souvenirs from home."),
    ("AN-018", "DELAY", P, "A3", "There was no meaningful delay."),
    ("AN-018", "CHECKIN", P, "A3", "We arrived a little ahead of schedule, and the self-service check-in kiosk was easy to use."),
    ("AN-018", "CREW", P, "A4", "I asked an attendant if they could help me find a free space for my jacket, and they did."),
    # AN-019
    ("AN-019", "PRICE", N, "A2", "I found it misleading and no longer trust the price shown at first."),
    ("AN-019", "DELAY", N, "A3", "The connection home was cancelled."),
    ("AN-019", "COMMS", P, "A3", "To be fair, the notification arrived before I left the first airport and gave a reason."),
    ("AN-019", "REFUND", N, "A4", "The hotel expense claim was still not resolved a month after I sent in the receipts."),
    ("AN-019", "CREW", P, "A5", "The cabin team were courteous and I cannot fault them. That isn't enough to win me back."),
    # AN-020
    ("AN-020", "ACCESS", N, "A2", "We had to wait nearly forty minutes for the assistance team. Nobody had confirmed when they were coming."),
    ("AN-020", "DELAY", P, "A3", "The actual flight arrived on time."),
    ("AN-020", "CREW", P, "A4", "The cabin staff stayed with us and offered water until the ground team finally came."),
]

# Interview-level outcomes (coded from explicit statements; source answer in brackets)
# overall, repeat, trust, priority, crew_mitigation, crew_detail, unmet_need, coding_note
OUTCOMES = {
    "AN-001": ("Mixed", "Yes", "Unclear", "Time & flexibility", "Explicitly reported", "Explicit mitigation (A4)",
               "Realistic departure estimate during delays (A5); change cost visible before committing (A2)",
               "A5 'would compare other carriers first' is a hedge, not an explicit condition: coded Yes."),
    "AN-002": ("Positive", "Yes", "High", "Time & flexibility", "Not reported", "Praise only",
               "Keep basics reliable rather than adding optional services (A5)", ""),
    "AN-003": ("Negative", "No", "Unclear", "Time & flexibility", "Not reported", "No crew mention",
               "Self-service rebooking after missed connection (A3); substantive claim answer (A5)",
               "Missed connection + no claim answer three weeks later."),
    "AN-004": ("Mixed", "Yes", "High", "Time & flexibility", "Explicitly reported", "Explicit mitigation (A4)",
               "Consistent proactive delay communication on every flight (A5)", ""),
    "AN-005": ("Negative", "Conditional", "Low", "Price", "Not reported", "Praise only",
               "Like-for-like total price comparison (A5)",
               "Business traveller whose stated priority is price (self-employed): counterexample to H3."),
    "AN-006": ("Positive", "Yes", "Unclear", "Time & flexibility", "Not reported", "Praise only",
               "None stated; complaint process untested (A5)", ""),
    "AN-007": ("Negative", "No", "Low", "Price", "Not reported", "No crew mention",
               "Transparent all-in fare and better delay information (A5)",
               "Already booked another airline for next trip; re-entry condition stated (A5)."),
    "AN-008": ("Positive", "Yes", "High", "Price", "Not reported", "Praise only",
               "None stated", "'Provided the route is convenient' = ordinary route availability: coded Yes."),
    "AN-009": ("Mixed", "Conditional", "Unclear", "Comfort", "Explicitly reported", "Explicit mitigation (A4)",
               "Fix cabin basics before adding new extras (A5)", ""),
    "AN-010": ("Negative", "No", "Low", "Price", "Not reported", "Explicit non-mitigation (A5)",
               "Meaningful explanation of claim decision (A4)", ""),
    "AN-011": ("Positive", "Yes", "High", "Time & flexibility", "Not reported", "Praise only",
               "Keep flexible options visible (A5)", "Leisure traveller prioritising punctuality/flexibility: counterexample to H3."),
    "AN-012": ("Mixed", "Conditional", "High", "Comfort", "Not reported", "Explicit non-mitigation (A4)",
               "Confidence that the paid seat works (A5)", "Only positive REFUND case: partial refund within a week."),
    "AN-013": ("Negative", "No", "Low", "Price", "Not reported", "Explicit non-mitigation (A4)",
               "Family bundle with seats together and bag costs upfront (A5); illustrated bag-size guide (A3)",
               "Will not book next family holiday; 'might reconsider' long-term with family bundle (A5)."),
    "AN-014": ("Mixed", "Yes", "Unclear", "Family convenience", "Explicitly reported", "Explicit mitigation (A4)",
               "Practical updates during waits incl. refreshments (A5)", ""),
    "AN-015": ("Negative", "Conditional", "Unclear", "Family convenience", "Not reported", "No crew mention",
               "One case owner and a clear decision date (A4)", "Would consider only a direct flight (A5)."),
    "AN-016": ("Positive", "Yes", "High", "Family convenience", "Not reported", "Praise only",
               "Consistent stroller/boarding process across airports (A5)", ""),
    "AN-017": ("Mixed", "Yes", "Unclear", "Route / connections", "Explicitly reported", "Explicit mitigation (A4)",
               "Connection-specific guidance on phone during disruption (A5)", "Would still use because of route (A5)."),
    "AN-018": ("Positive", "Conditional", "High", "Price", "Not reported", "Praise only",
               "None stated; cancellation handling untested (A5)",
               "Borderline: 'if the total price remains fair' treated as an explicit condition."),
    "AN-019": ("Negative", "No", "Low", "Price", "Not reported", "Explicit non-mitigation (A5)",
               "Traceable claim decision without restarting each contact (A4)", ""),
    "AN-020": ("Mixed", "Conditional", "Unclear", "Accessibility", "Not reported", "Explicit non-mitigation (A4)",
               "Named contact and confirmed assistance at both airports (A2, A5)",
               "Flight on time; delay was assistance handover (ACCESS, not DELAY)."),
}


# =====================================================================================
# 1. ANALYSIS WORKBOOK
# =====================================================================================
def build_report(OUT=REPORT, save=True):
    # ---------- 1. Parse transcripts & verify quotes ----------
    answers, cur = {}, None
    for ln, line in enumerate(open(TX, encoding="utf-8").read().splitlines(), 1):
        m = re.match(r"=== (AN-\d{3}) ===", line)
        if m: cur = m.group(1); continue
        m = re.match(r"(A\d) Passenger: (.*)", line)
        if m and cur: answers[(cur, m.group(1))] = (m.group(2), ln)
    ids = sorted({k[0] for k in answers})
    assert len(ids) == 20 and all(sum(1 for k in answers if k[0] == i) == 5 for i in ids), "coverage"

    meta = {r["interview_id"]: r for r in csv.DictReader(open(MD, encoding="utf-8-sig"))}
    assert set(meta) == set(ids)
    missing_meta = sum(1 for r in meta.values() for v in r.values() if not v.strip())

    theme = {c: (n, s) for c, n, s in THEMES}
    rows, fails = [], []
    for i, (iid, code, pol, a, q) in enumerate(EVIDENCE, 1):
        text, ln = answers[(iid, a)]
        ok = q in text
        if not ok: fails.append((iid, a, q))
        m = meta[iid]
        rows.append(dict(EvidenceID=f"E{i:03d}", InterviewID=iid, Segment=m["primary_segment"],
                         Route=m["route_type"], Itinerary=m["itinerary"], Cabin=m["cabin_class"],
                         Code=code, Theme=theme[code][0], Stage=theme[code][1], Polarity=pol,
                         Answer=a, Quote=q, Verified="Yes" if ok else "NO",
                         Source=f"01_Interview_Transcripts.txt, line {ln}"))
    ev = pd.DataFrame(rows)
    assert not fails, fails
    assert not ev.duplicated(["InterviewID", "Code", "Polarity"]).any(), "duplicate code rows"
    assert set(OUTCOMES) == set(ids)

    oc = pd.DataFrame([dict(InterviewID=k, Segment=meta[k]["primary_segment"], Frequency=meta[k]["annual_flight_trips"],
                            Route=meta[k]["route_type"], Itinerary=meta[k]["itinerary"], Cabin=meta[k]["cabin_class"],
                            Overall=v[0], Repeat=v[1], Trust=v[2], Priority=v[3], CrewMit=v[4], CrewDetail=v[5],
                            Need=v[6], Note=v[7]) for k, v in sorted(OUTCOMES.items())])
    codes = [c for c, _, _ in THEMES]
    for c in codes:
        for p, s in (("Negative", "N"), ("Positive", "P")):
            hit = set(ev[(ev.Code == c) & (ev.Polarity == p)].InterviewID)
            oc[f"{c}_{s}"] = oc.InterviewID.isin(hit).astype(int)

    # ---------- 2. Python reference statistics ----------
    S = {}
    S["neg"] = {c: int(oc[f"{c}_N"].sum()) for c in codes}
    S["pos"] = {c: int(oc[f"{c}_P"].sum()) for c in codes}
    S["overall"] = oc.Overall.value_counts().to_dict()
    S["repeat"] = oc.Repeat.value_counts().to_dict()
    S["trust"] = oc.Trust.value_counts().to_dict()
    d = oc[oc.DELAY_N == 1]; nd = oc[oc.DELAY_N == 0]
    S["H1"] = dict(dis=len(d), dis_pos=int((d.Overall == "Positive").sum()), dis_neg=int((d.Overall == "Negative").sum()),
                   nd=len(nd), nd_pos=int((nd.Overall == "Positive").sum()), nd_neg=int((nd.Overall == "Negative").sum()),
                   dis_commsN=int(d.COMMS_N.sum()), dis_commsP=int(d.COMMS_P.sum()),
                   commsN_neg=int(((d.COMMS_N == 1) & (d.Overall == "Negative")).sum()),
                   commsP_neg=int(((d.COMMS_P == 1) & (d.Overall == "Negative")).sum()))
    S["H2"] = dict(pn=S["neg"]["PRICE"], pn_low=int(((oc.PRICE_N == 1) & (oc.Trust == "Low")).sum()),
                   pp=S["pos"]["PRICE"], pp_high=int(((oc.PRICE_P == 1) & (oc.Trust == "High")).sum()),
                   pn_negall=int(((oc.PRICE_N == 1) & (oc.Overall == "Negative")).sum()))
    b = oc[oc.Segment == "Business"]; l = oc[oc.Segment == "Leisure"]
    S["H3"] = dict(b=len(b), b_tf=int((b.Priority == "Time & flexibility").sum()), l=len(l), l_tf=int((l.Priority == "Time & flexibility").sum()))
    r = oc[oc.REFUND_N == 1]; nr = oc[oc.REFUND_N == 0]
    S["H4"] = dict(rn=len(r), rn_no=int((r.Repeat == "No").sum()), rn_cond=int((r.Repeat == "Conditional").sum()),
                   nr=len(nr), nr_no=int((nr.Repeat == "No").sum()), rp=S["pos"]["REFUND"])
    S["H5"] = dict(crewP=S["pos"]["CREW"], crewN=S["neg"]["CREW"], mit=int((oc.CrewMit == "Explicitly reported").sum()),
                   nonmit=int(oc.CrewDetail.str.startswith("Explicit non").sum()))
    conn = oc[oc.Itinerary == "Connecting"]; dire = oc[oc.Itinerary == "Direct"]
    S["conn"] = dict(n=len(conn), dis=int(conn.DELAY_N.sum()), dn=len(dire), ddis=int(dire.DELAY_N.sum()))

    # ---------- 3. Workbook ----------
    F = "Arial"
    NAVY, TEAL, RED, AMBER, GREY = "1F3A5F", "2A9D8F", "C8553D", "E0A458", "F2F4F7"
    def font(**k): k.setdefault("name", F); return Font(**k)
    thin = Side(style="thin", color="D0D5DD"); BOX = Border(left=thin, right=thin, top=thin, bottom=thin)
    HDR_FILL = PatternFill("solid", fgColor=NAVY); SOFT = PatternFill("solid", fgColor=GREY)
    WRAP = Alignment(wrap_text=True, vertical="top")
    def hdr(ws, r, c, vals):
        for j, v in enumerate(vals):
            x = ws.cell(r, c + j, v); x.font = font(bold=True, color="FFFFFF", size=10); x.fill = HDR_FILL
            x.alignment = Alignment(wrap_text=True, vertical="center"); x.border = BOX
    def put(ws, r, c, v, **k):
        x = ws.cell(r, c, v); x.font = font(size=k.pop("size", 10), **{a: k.pop(a) for a in list(k) if a in ("bold", "color", "italic")})
        x.alignment = k.pop("align", WRAP); x.border = k.pop("border", BOX)
        if "fill" in k: x.fill = k.pop("fill")
        if "fmt" in k: x.number_format = k.pop("fmt")
        return x
    def title(ws, t, sub):
        ws["A1"] = t; ws["A1"].font = font(bold=True, size=16, color=NAVY)
        ws["A2"] = sub; ws["A2"].font = font(italic=True, size=9, color="555555")
    def section(ws, r, t):
        ws.cell(r, 1, t).font = font(bold=True, size=12, color=NAVY)
    def style_chart(ch):
        ch.roundedCorners = False
        if ch.legend is not None: ch.legend.overlay = False; ch.legend.position = "b"
        ch.x_axis.delete = False; ch.y_axis.delete = False

    wb = Workbook()
    dash = wb.active; dash.title = "Executive Dashboard"
    pat = wb.create_sheet("Patterns & Insights")
    em = wb.create_sheet("Evidence Matrix")
    EMQ = "'Evidence Matrix'!"

    # ----- Evidence Matrix -----
    title(em, "Evidence Matrix: coded evidence and verbatim quotes",
          "One row per interview x canonical theme x polarity (counts = unique interviewees). Quotes matched exactly against passenger answers by Python. Use the filter arrows on both tables.")
    put(em, 3, 1, f"Coverage: {len(ids)}/20 interviews parsed (5 answers each); {len(ev)} evidence rows; {int((ev.Verified=='Yes').sum())}/{len(ev)} quotes verified; metadata complete for 20/20 ({missing_meta} missing values). Labeled examples DEV-001..003 excluded from all statistics.",
        border=Border(), italic=True, size=9)
    em.merge_cells("A3:N3")
    E0 = 5
    ecols = ["Evidence ID", "Interview ID", "Segment", "Route", "Itinerary", "Cabin", "Theme code", "Theme", "Journey stage",
             "Polarity", "Source answer", "Verbatim quote", "Quote verified", "Source reference"]
    hdr(em, E0, 1, ecols)
    keys = ["EvidenceID", "InterviewID", "Segment", "Route", "Itinerary", "Cabin", "Code", "Theme", "Stage", "Polarity", "Answer", "Quote", "Verified", "Source"]
    for i, row in ev.iterrows():
        for j, k in enumerate(keys, 1):
            c = put(em, E0 + 1 + i, j, row[k])
            if k == "Polarity": c.font = font(size=10, bold=True, color=RED if row[k] == "Negative" else TEAL)
    E1 = E0 + len(ev)
    em.add_table(Table(displayName="CodedEvidence", ref=f"A{E0}:N{E1}",
                       tableStyleInfo=TableStyleInfo(name="TableStyleLight1", showRowStripes=True)))
    def er(col): return f"{EMQ}${col}${E0+1}:${col}${E1}"
    EV_ID, EV_SEG, EV_CODE, EV_POL, EV_VER = er("B"), er("C"), er("G"), er("J"), er("M")

    O0 = E1 + 4
    section(em, O0 - 1, "Interview-level outcomes (flag columns are formulas counting the coded evidence above)")
    ocols = ["Interview ID", "Segment", "Flight frequency", "Route", "Itinerary", "Cabin", "Overall sentiment", "Repeat intention",
             "Trust (pricing)", "Primary priority", "Crew mitigation", "Crew effect detail", "Explicit unmet need (source)", "Coding note"]
    flagcols = [f"{c} {s}" for c in codes for s in ("Neg", "Pos")]
    hdr(em, O0, 1, ocols + flagcols)
    okeys = ["InterviewID", "Segment", "Frequency", "Route", "Itinerary", "Cabin", "Overall", "Repeat", "Trust", "Priority", "CrewMit", "CrewDetail", "Need", "Note"]
    for i, row in oc.iterrows():
        rr = O0 + 1 + i
        for j, k in enumerate(okeys, 1): put(em, rr, j, row[k])
        for j, fc in enumerate(flagcols, len(okeys) + 1):
            c, s = fc.split(" "); pol = "Negative" if s == "Neg" else "Positive"
            put(em, rr, j, f'=IF(COUNTIFS({EV_ID},$A{rr},{EV_CODE},"{c}",{EV_POL},"{pol}")>0,1,0)', align=Alignment(horizontal="center"))
    O1 = O0 + len(oc)
    em.add_table(Table(displayName="InterviewOutcomes", ref=f"A{O0}:{CL(len(ocols)+len(flagcols))}{O1}",
                       tableStyleInfo=TableStyleInfo(name="TableStyleLight1", showRowStripes=True)))
    def orng(col): return f"{EMQ}${col}${O0+1}:${col}${O1}"
    OC = {k: orng(CL(j)) for j, k in enumerate(okeys, 1)}
    FLAG = {fc: orng(CL(j)) for j, fc in enumerate(flagcols, len(okeys) + 1)}
    for j, w in enumerate([10, 12, 14, 10, 11, 13, 10, 24, 18, 9, 9, 60, 9, 26], 1): em.column_dimensions[CL(j)].width = w
    for j in range(15, 15 + len(flagcols)): em.column_dimensions[CL(j)].width = 9
    em.freeze_panes = f"C{E0+1}"

    # ----- Executive Dashboard -----
    title(dash, "AeroNova passenger experience: interview intelligence",
          "Synthetic, fictional data | 20 scripted interviews (~3 min target each; not timed) | quota sample: 6 business, 6 leisure, 4 family, 4 VFR | exploratory, not representative | association ≠ causation")
    kpis = [("Interviews analysed", f"=COUNTA({OC['InterviewID']})", "0"),
            ("Overall positive", f'=COUNTIF({OC["Overall"]},"Positive")', "0"),
            ("Overall mixed", f'=COUNTIF({OC["Overall"]},"Mixed")', "0"),
            ("Overall negative", f'=COUNTIF({OC["Overall"]},"Negative")', "0"),
            ("Will book again: Yes", f'=COUNTIF({OC["Repeat"]},"Yes")', "0"),
            ("Conditional", f'=COUNTIF({OC["Repeat"]},"Conditional")', "0"),
            ("Will not book: No", f'=COUNTIF({OC["Repeat"]},"No")', "0"),
            ("Quotes verified", f'=COUNTIF({EV_VER},"Yes")/COUNTA({EV_VER})', "0%")]
    for j, (lab, f, fm) in enumerate(kpis):
        col = 1 + j
        put(dash, 4, col, lab, size=9, color="555555", fill=SOFT, align=Alignment(wrap_text=True, horizontal="center", vertical="center"))
        put(dash, 5, col, f, size=18, bold=True, color=NAVY, fill=SOFT, fmt=fm, align=Alignment(horizontal="center", vertical="center"))
    dash.row_dimensions[4].height = 28; dash.row_dimensions[5].height = 34

    section(dash, 7, "Top strategic takeaways (evidence → interpretation; counts are unique interviewees out of 20)")
    h1, h2, h4, h5, cn = S["H1"], S["H2"], S["H4"], S["H5"], S["conn"]
    takeaways = [
        ("1. Hidden fees break trust",
         f"EVIDENCE: {h2['pn']}/20 reported fare surprises (bag, seat, return allowance); all {h2['pn_low']} stated low pricing trust and all {h2['pn_negall']} were negative overall. All {h2['pp']} who described transparent all-in pricing stated high trust. "
         "INTERPRETATION: all-in price display is the strongest controllable trust lever in this sample."),
        ("2. Disruption is the most frequent pain; communication is the controllable part",
         f"EVIDENCE: {h1['dis']}/20 had a delay, cancellation or missed connection; {h1['dis_pos']} of them were positive overall (vs {h1['nd_pos']}/{h1['nd']} without disruption). {h1['dis_commsN']} of the {h1['dis']} described missing or unrealistic updates. "
         f"Connecting itineraries: {cn['dis']}/{cn['n']} disrupted vs {cn['ddis']}/{cn['dn']} direct (scripted sample)."),
        ("3. Claims handling drives switching intent",
         f"EVIDENCE: {h4['rn']} reported unresolved or unexplained claims; {h4['rn_no']} of them said they will not book again (vs {h4['nr_no']}/{h4['nr']} others). The one quick partial refund (AN-012) was called fair. "
         "INTERPRETATION: case ownership and decision dates matter more than the size of the payout."),
        ("4. Crew are a consistent strength but cannot offset structural failures",
         f"EVIDENCE: {h5['crewP']}/20 praised crew, none criticised them. {h5['mit']} said crew explicitly reduced their frustration (all during delays or discomfort); {h5['nonmit']} said explicitly it did not offset fees, claims, seat faults or assistance failures."),
        ("5. Segments value reliability of basics over new extras",
         f"EVIDENCE: {S['H3']['b_tf']}/{S['H3']['b']} business vs {S['H3']['l_tf']}/{S['H3']['l']} leisure travellers name time/flexibility as main priority; families need seats together and bag costs upfront (AN-013, AN-016). "
         "AN-002, AN-003, AN-009 and AN-016 explicitly prefer reliable basics to new features."),
    ]
    r = 8
    for t, body in takeaways:
        put(dash, r, 1, t, bold=True, color=NAVY, size=10); dash.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
        put(dash, r, 3, body, size=9); dash.merge_cells(start_row=r, start_column=3, end_row=r, end_column=10)
        dash.row_dimensions[r].height = 60; r += 1

    T0 = r + 1
    section(dash, T0, "Theme frequency (unique interviewees, base = 20)")
    hdr(dash, T0 + 1, 1, ["Theme code", "Theme", "Negative", "Positive", "Negative % of 20"])
    order = sorted(codes, key=lambda c: (-S["neg"][c], -S["pos"][c]))
    for i, c in enumerate(order):
        rr = T0 + 2 + i
        put(dash, rr, 1, c); put(dash, rr, 2, theme[c][0])
        put(dash, rr, 3, f'=COUNTIFS({EV_CODE},$A{rr},{EV_POL},"Negative")', fmt="0")
        put(dash, rr, 4, f'=COUNTIFS({EV_CODE},$A{rr},{EV_POL},"Positive")', fmt="0")
        put(dash, rr, 5, f"=C{rr}/$A$5" if False else f"=C{rr}/20", fmt="0%")
    T1 = T0 + 1 + len(order)
    ch = BarChart(); ch.type = "bar"; ch.grouping = "clustered"; ch.title = "Pain points vs positives by theme (participants)"
    ch.add_data(Reference(dash, min_col=3, max_col=4, min_row=T0 + 1, max_row=T1), titles_from_data=True)
    ch.set_categories(Reference(dash, min_col=1, min_row=T0 + 2, max_row=T1))
    ch.series[0].graphicalProperties.solidFill = RED; ch.series[1].graphicalProperties.solidFill = TEAL
    ch.x_axis.scaling.orientation = "maxMin"; ch.y_axis.majorGridlines = None
    ch.height, ch.width = 9.5, 15; style_chart(ch); ch.title.overlay = False
    dash.add_chart(ch, f"G{T0+1}")

    S0 = T1 + 3
    section(dash, S0, "Overall sentiment and repeat intention by segment (participants)")
    segs = ["Business", "Leisure", "Family", "Visiting friends and relatives"]
    hdr(dash, S0 + 1, 1, ["Segment", "Positive", "Mixed", "Negative", "n", "Repeat: Yes", "Conditional", "No"])
    for i, sname in enumerate(segs + ["Total"]):
        rr = S0 + 2 + i
        put(dash, rr, 1, sname, bold=(sname == "Total"))
        for j, v in enumerate(["Positive", "Mixed", "Negative"], 2):
            put(dash, rr, j, f'=COUNTIFS({OC["Segment"]},$A{rr},{OC["Overall"]},"{v}")' if sname != "Total" else f"=SUM({CL(j)}{S0+2}:{CL(j)}{rr-1})", fmt="0")
        put(dash, rr, 5, f'=COUNTIF({OC["Segment"]},$A{rr})' if sname != "Total" else f"=SUM(E{S0+2}:E{rr-1})", fmt="0")
        for j, v in enumerate(["Yes", "Conditional", "No"], 6):
            put(dash, rr, j, f'=COUNTIFS({OC["Segment"]},$A{rr},{OC["Repeat"]},"{v}")' if sname != "Total" else f"=SUM({CL(j)}{S0+2}:{CL(j)}{rr-1})", fmt="0")
    S1 = S0 + 1 + len(segs)
    for (mc, xc, ttl, cols, anchor) in [(2, 4, "Overall sentiment by segment", [TEAL, AMBER, RED], f"A{S1+3}"),
                                        (6, 8, "Repeat booking intention by segment", [TEAL, AMBER, RED], f"G{S1+3}")]:
        c2 = BarChart(); c2.type = "col"; c2.grouping = "stacked"; c2.overlap = 100; c2.title = ttl
        c2.add_data(Reference(dash, min_col=mc, max_col=xc, min_row=S0 + 1, max_row=S1), titles_from_data=True)
        c2.set_categories(Reference(dash, min_col=1, min_row=S0 + 2, max_row=S1))
        for s, col in zip(c2.series, cols): s.graphicalProperties.solidFill = col
        c2.y_axis.majorGridlines = None; c2.height, c2.width = 8, 13; style_chart(c2); c2.title.overlay = False
        dash.add_chart(c2, anchor)
    L0 = S1 + 21
    section(dash, L0, "Reading notes and limitations")
    notes = ["Evidence = coded passenger statements; Interpretation and Recommendations are labelled separately on 'Patterns & Insights'.",
             "Synthetic, scripted quota sample (n=20, 4–6 per segment): patterns are hypotheses to test, not population estimates. Intention ≠ actual retention.",
             "No operational KPIs, churn records or commercial impact estimates were supplied, so no financial impact or prioritisation by value is claimed.",
             "Absence of a theme in an interview means it was not mentioned, not that it was fine. Interviewer questions differed by interview, which shapes what was raised.",
             "Processing: 20/20 interviews and 100/100 answers parsed; 0 failures. Accuracy versus human coders and time savings have not been measured."]
    for i, n in enumerate(notes):
        put(dash, L0 + 1 + i, 1, "• " + n, size=9, border=Border()); dash.merge_cells(start_row=L0 + 1 + i, start_column=1, end_row=L0 + 1 + i, end_column=10)
    for j, w in enumerate([16, 26, 11, 11, 13, 12, 12, 12, 12, 12], 1): dash.column_dimensions[CL(j)].width = w

    # ----- Patterns & Insights -----
    title(pat, "Patterns & insights", "Heatmaps and matrices are live formulas over the Evidence Matrix. Base = interviewees in each segment (n shown).")
    P0 = 4
    section(pat, P0, "A. Segment heatmap: share of each segment reporting a NEGATIVE theme")
    hdr(pat, P0 + 1, 1, ["Theme"] + [f"{s}" for s in segs] + ["All (n=20)"])
    put(pat, P0 + 2, 1, "n (segment size)", italic=True)
    for j, sname in enumerate(segs, 2): put(pat, P0 + 2, j, f'=COUNTIF({OC["Segment"]},"{sname}")', fmt="0", italic=True)
    put(pat, P0 + 2, 6, f"=SUM(B{P0+2}:E{P0+2})", fmt="0", italic=True)
    for i, c in enumerate(order):
        rr = P0 + 3 + i
        put(pat, rr, 1, c)
        for j, sname in enumerate(segs, 2):
            put(pat, rr, j, f'=COUNTIFS({EV_CODE},$A{rr},{EV_POL},"Negative",{EV_SEG},"{sname}")/{CL(j)}${P0+2}', fmt="0%", align=Alignment(horizontal="center"))
        put(pat, rr, 6, f'=COUNTIFS({EV_CODE},$A{rr},{EV_POL},"Negative")/$F${P0+2}', fmt="0%", align=Alignment(horizontal="center"))
    P1 = P0 + 2 + len(order)
    pat.conditional_formatting.add(f"B{P0+3}:F{P1}", ColorScaleRule(start_type="num", start_value=0, start_color="FFFFFF", end_type="num", end_value=1, end_color=RED))
    # positive heatmap alongside
    hdr(pat, P0 + 1, 8, ["Theme"] + segs + ["All (n=20)"])
    section_cell = pat.cell(P0, 8, "Share reporting a POSITIVE theme"); section_cell.font = font(bold=True, size=12, color=NAVY)
    for i, c in enumerate(order):
        rr = P0 + 3 + i
        put(pat, rr, 8, c)
        for j, sname in enumerate(segs, 9):
            put(pat, rr, j, f'=COUNTIFS({EV_CODE},$H{rr},{EV_POL},"Positive",{EV_SEG},"{sname}")/{CL(j-7)}${P0+2}', fmt="0%", align=Alignment(horizontal="center"))
        put(pat, rr, 13, f'=COUNTIFS({EV_CODE},$H{rr},{EV_POL},"Positive")/$F${P0+2}', fmt="0%", align=Alignment(horizontal="center"))
    pat.conditional_formatting.add(f"I{P0+3}:M{P1}", ColorScaleRule(start_type="num", start_value=0, start_color="FFFFFF", end_type="num", end_value=1, end_color=TEAL))

    C0 = P1 + 3
    section(pat, C0, "B. Co-occurrence of NEGATIVE themes (interviewees reporting both; diagonal = theme total)")
    neg_codes = [c for c in order if S["neg"][c] > 0]
    hdr(pat, C0 + 1, 1, [""] + neg_codes)
    for i, a in enumerate(neg_codes):
        rr = C0 + 2 + i
        put(pat, rr, 1, a, bold=True)
        for j, bcode in enumerate(neg_codes, 2):
            put(pat, rr, j, f"=SUMPRODUCT({FLAG[a+' Neg']},{FLAG[bcode+' Neg']})", fmt="0", align=Alignment(horizontal="center"))
    C1 = C0 + 1 + len(neg_codes)
    pat.conditional_formatting.add(f"B{C0+2}:{CL(1+len(neg_codes))}{C1}", ColorScaleRule(start_type="num", start_value=0, start_color="FFFFFF", end_type="max", end_color=AMBER))
    put(pat, C1 + 1, 1, "Read: DELAY co-occurs most with COMMS (6), then COMFORT and REFUND (3 each); every PRICE-negative participant was negative overall. Co-occurrence is association within a scripted sample, not causation.",
        italic=True, size=9, border=Border()); pat.merge_cells(start_row=C1 + 1, start_column=1, end_row=C1 + 1, end_column=13)

    J0 = C1 + 4
    section(pat, J0, "C. Customer journey friction (unique interviewees with ≥1 negative / positive theme at each stage)")
    stages = ["Booking", "Pre-flight", "Airport & departure", "In-flight", "Arrival", "Post-flight"]
    friction_note = {"Booking": "Add-on fees revealed late; change costs unclear (AN-001)",
                     "Pre-flight": "Mobile check-in loop (AN-005); app showed stale itinerary (AN-003)",
                     "Airport & departure": "Delays without realistic estimates; connection guidance missing",
                     "In-flight": "Worn seats, broken devices, cleanliness; crew consistently praised",
                     "Arrival": "Delayed bags; assistance handover failure (AN-020)",
                     "Post-flight": "Claims closed without explanation or no decision date"}
    hdr(pat, J0 + 1, 1, ["Journey stage", "Themes", "Negative (people)", "Positive (people)", "Main friction (evidence)"])
    for i, st in enumerate(stages):
        rr = J0 + 2 + i
        sc = [c for c in codes if theme[c][1] == st]
        put(pat, rr, 1, st, bold=True); put(pat, rr, 2, ", ".join(sc))
        for j, s in ((3, "Neg"), (4, "Pos")):
            put(pat, rr, j, "=SUMPRODUCT(--((" + "+".join(FLAG[f"{c} {s}"] for c in sc) + ")>0))", fmt="0", align=Alignment(horizontal="center"))
        put(pat, rr, 5, friction_note[st], size=9); pat.merge_cells(start_row=rr, start_column=5, end_row=rr, end_column=10)
    J1 = J0 + 1 + len(stages)
    jc = BarChart(); jc.type = "col"; jc.grouping = "clustered"; jc.title = "Journey stage: negative vs positive (people)"
    jc.add_data(Reference(pat, min_col=3, max_col=4, min_row=J0 + 1, max_row=J1), titles_from_data=True)
    jc.set_categories(Reference(pat, min_col=1, min_row=J0 + 2, max_row=J1))
    jc.series[0].graphicalProperties.solidFill = RED; jc.series[1].graphicalProperties.solidFill = TEAL
    jc.y_axis.majorGridlines = None; jc.height, jc.width = 7.5, 14; style_chart(jc); jc.title.overlay = False
    pat.add_chart(jc, f"L{J0+1}")

    H0 = J1 + 4
    section(pat, H0, "D. Hypothesis assessment (exploratory; association only)")
    hdr(pat, H0 + 1, 1, ["Hypothesis", "Metric A", "Value A", "Metric B", "Value B", "Verdict", "Rationale, counterexamples and caveats"])
    O = OC; Fl = FLAG
    hyps = [
        ("H1 Disruptions & poor communication → lower satisfaction",
         "Disrupted (DELAY neg): positive overall", f'=COUNTIFS({Fl["DELAY Neg"]},1,{O["Overall"]},"Positive")&" / "&SUM({Fl["DELAY Neg"]})',
         "Not disrupted: positive overall", f'=COUNTIFS({Fl["DELAY Neg"]},0,{O["Overall"]},"Positive")&" / "&COUNTIF({Fl["DELAY Neg"]},0)',
         "Partially supported",
         f"Disruption is clearly associated with no positive overall rating. The communication part is weaker: among the disrupted, {h1['commsN_neg']}/{h1['dis_commsN']} with poor updates and {h1['commsP_neg']}/{h1['dis_commsP']} with good updates were negative overall (AN-019 negative despite good notice, driven by fees/claims). AN-014: lack of information 'more stressful than the waiting'. Small n."),
        ("H2 Hidden fees / low transparency → lower trust",
         "PRICE negative with low trust", f'=COUNTIFS({Fl["PRICE Neg"]},1,{O["Trust"]},"Low")&" / "&SUM({Fl["PRICE Neg"]})',
         "PRICE positive with high trust", f'=COUNTIFS({Fl["PRICE Pos"]},1,{O["Trust"]},"High")&" / "&SUM({Fl["PRICE Pos"]})',
         "Supported",
         "No counterexamples. Caveat: trust was coded only where explicitly linked to pricing, so the measure partly overlaps with the PRICE code itself. 8 interviewees gave no explicit trust statement (Unclear)."),
        ("H3 Business prioritise punctuality & flexibility more than leisure",
         "Business: time & flexibility priority", f'=COUNTIFS({O["Segment"]},"Business",{O["Priority"]},"Time & flexibility")&" / "&COUNTIF({O["Segment"]},"Business")',
         "Leisure: time & flexibility priority", f'=COUNTIFS({O["Segment"]},"Leisure",{O["Priority"]},"Time & flexibility")&" / "&COUNTIF({O["Segment"]},"Leisure")',
         "Supported (in this sample)",
         "Counterexamples: AN-005 (business, self-employed, price first) and AN-011 (leisure, values punctuality and flexible return). Payer (employer vs self) may matter more than trip purpose; quota of 6 per segment."),
        ("H4 Poor complaint/refund handling → lower intention to book again",
         "REFUND negative: will not book again", f'=COUNTIFS({Fl["REFUND Neg"]},1,{O["Repeat"]},"No")&" / "&SUM({Fl["REFUND Neg"]})',
         "Others: will not book again", f'=COUNTIFS({Fl["REFUND Neg"]},0,{O["Repeat"]},"No")&" / "&COUNTIF({Fl["REFUND Neg"]},0)',
         "Supported (association, confounded)",
         "The remaining REFUND-negative case (AN-015) is Conditional. All 4 also had another major failure (delay or lost bag), so the effect of claims handling cannot be isolated. AN-012's fast partial refund kept a Conditional intention. Intention ≠ actual retention."),
        ("H5 Positive crew interactions may mitigate dissatisfaction",
         "Explicit crew mitigation", f'=COUNTIF({O["CrewMit"]},"Explicitly reported")&" / "&SUM({Fl["CREW Pos"]})&" praising crew"',
         "Explicit non-mitigation", f'=COUNTIF({O["CrewDetail"]},"Explicit non*")',
         "Partially supported",
         "Mitigation reported only for in-the-moment friction (delays: AN-001, 004, 014, 017; discomfort: AN-009). All 5 were Mixed, none Negative. Crew explicitly did NOT offset fees, claims, seat faults or assistance failures (AN-010, 012, 013, 019, 020)."),
    ]
    for i, hrow in enumerate(hyps):
        rr = H0 + 2 + i
        for j, v in enumerate(hrow, 1):
            c = put(pat, rr, j, v, size=9, bold=(j in (1, 6)))
            if j == 6: c.font = font(size=9, bold=True, color=TEAL if v.startswith("Supported") else AMBER)
        pat.row_dimensions[rr].height = 80
    H1r = H0 + 1 + len(hyps)

    X0 = H1r + 3
    section(pat, X0, "E. Contradictions, outliers and low-frequency but important issues")
    hdr(pat, X0 + 1, 1, ["Type", "Observation (evidence)", "Interviews", "Why it matters (interpretation)"])
    xrows = [
        ("Contradiction", "Flexible fares: change costs unclear for one, clear and self-service for three others.", "AN-001 vs AN-002, AN-006, AN-011", "Flex product works when used; clarity of change cost at booking is inconsistent."),
        ("Contradiction", "Delay communication good in some cases, absent in others; AN-004 says it depends on who is working.", "AN-004, AN-009, AN-019 vs AN-001, AN-007, AN-014", "Suggests a process-consistency gap rather than missing capability."),
        ("Outlier", "Business traveller whose top priority is price (self-funded).", "AN-005", "Who pays may predict price sensitivity better than trip purpose."),
        ("Outlier", "Transparent pricing, yet premium seat faulty: positive trust, mixed outcome.", "AN-012", "Transparency does not compensate for product failure."),
        ("Low frequency, high impact", "Accessibility handover failure: 40-minute wait on board, no confirmation.", "AN-020", "Single case but severe; on-time flight metrics would not capture it."),
        ("Low frequency, high impact", "Missed or near-missed connections with no transfer guidance.", "AN-003, AN-015, AN-017", f"All {cn['n']} connecting itineraries were disrupted (scripted sample): hub transfer is a test priority."),
        ("Low frequency", "Delayed or missing bags leading to expense claims.", "AN-010, AN-015", "Bag failures feed directly into the claims pain point."),
        ("Untested", "Satisfied passengers note they have not tested complaint or cancellation handling.", "AN-006, AN-018", "Positive sentiment may be fragile under disruption."),
    ]
    for i, xr in enumerate(xrows):
        for j, v in enumerate(xr, 1): put(pat, X0 + 2 + i, j, v, size=9)
        pat.merge_cells(start_row=X0 + 2 + i, start_column=4, end_row=X0 + 2 + i, end_column=7)
    X1 = X0 + 1 + len(xrows)

    R0 = X1 + 3
    section(pat, R0, "F. Strategic implications and recommendations (RECOMMENDATION = consultant judgement based on the evidence cited)")
    hdr(pat, R0 + 1, 1, ["#", "Recommendation", "Evidence basis", "Segments most affected", "Confidence", "Validate next"])
    recs = [
        ("1", "Show the all-in price (bags, seats, return allowance) from the first search screen; remove wording that implies optional seat fees are mandatory.",
         f"PRICE neg {S['neg']['PRICE']}/20, all low trust and negative overall; PRICE pos {S['pos']['PRICE']}/20, all high trust.", "Leisure, Family, VFR; self-funded business", "Medium-high (consistent, no counterexamples; n small)", "A/B test all-in display vs headline fare on conversion and complaint rates."),
        ("2", "Set a disruption-communication standard: realistic departure estimate within a fixed time, consistent app/gate/screen data, connection-specific guidance pushed to phone.",
         f"DELAY neg {S['neg']['DELAY']}/20; COMMS neg {S['neg']['COMMS']}/20; positive COMMS cases still rated delays tolerable (AN-004).", "All; connecting passengers", "Medium", "Measure share of delays with first update within X minutes; link to survey CSAT."),
        ("3", "Give every claim one case owner, a committed decision date and a reasoned decision.",
         f"REFUND neg {S['neg']['REFUND']}/20, {h4['rn_no']} will not book again; quick, reasoned partial refund seen as fair (AN-012).", "Disrupted passengers, families", "Medium (confounded with original failure)", "Analyse claim cycle time vs rebooking in CRM data."),
        ("4", "Prioritise cabin basics (seat mechanics, power, lights, cleanliness) before new onboard extras.",
         f"COMFORT neg {S['neg']['COMFORT']}/20; 4 interviewees explicitly prefer reliable basics to new features.", "Long-haul, premium economy", "Medium", "Audit defect rates by fleet; check whether long-haul is over-represented."),
        ("5", "Design a family bundle (seats together, equipment, bag allowance) and keep family boarding consistent across airports; confirm accessibility assistance at both ends with a named contact.",
         "AN-013 (negative) vs AN-016 (very satisfied) differ in exactly these elements; AN-020 assistance failure.", "Family; passengers needing assistance", "Low-medium (few cases)", "Targeted interviews with families and assistance users; audit handover data."),
        ("6", "Protect existing strengths: crew service, self-service flexible changes and transparent fare pages already work.",
         f"CREW pos {S['pos']['CREW']}/20, 0 neg; FLEX pos {S['pos']['FLEX']}/20.", "All", "Medium-high", "Make sure cost cutting does not remove these."),
    ]
    for i, rr_ in enumerate(recs):
        for j, v in enumerate(rr_, 1): put(pat, R0 + 2 + i, j, v, size=9)
        pat.row_dimensions[R0 + 2 + i].height = 62
    R1 = R0 + 1 + len(recs)
    Q0 = R1 + 3
    section(pat, Q0, "G. Further research questions and missing information")
    qs = ["Do these associations hold in a larger, representative sample with real (not scripted) interviews and actual timed durations?",
          "What are the operational base rates (on-time performance, misconnect rate, bag-delay rate, claim cycle time)? None were supplied.",
          "Does stated repeat intention translate into actual rebooking? Link to booking or CRM data.",
          "Is price sensitivity driven by who pays (employer vs self) rather than trip purpose (AN-005)?",
          "What is the revenue impact of all-in pricing display (conversion vs ancillary revenue)? No commercial data supplied.",
          "How consistent is disruption communication across stations and crews (AN-004 says it depends on staff)?"]
    for i, q in enumerate(qs):
        put(pat, Q0 + 1 + i, 1, f"{i+1}. {q}", size=9, border=Border()); pat.merge_cells(start_row=Q0 + 1 + i, start_column=1, end_row=Q0 + 1 + i, end_column=10)
    for j, w in enumerate([30, 34, 14, 22, 16, 18, 60, 10, 12, 12, 12, 12, 12], 1): pat.column_dimensions[CL(j)].width = w

    for ws in (dash, pat, em):
        ws.sheet_view.showGridLines = False
        ws.page_setup.orientation = 'landscape'; ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 0; ws.sheet_properties.pageSetUpPr.fitToPage = True
    dash.sheet_properties.tabColor = NAVY; pat.sheet_properties.tabColor = TEAL; em.sheet_properties.tabColor = AMBER
    if save:
        OUT.parent.mkdir(parents=True, exist_ok=True)
        wb.calculation.fullCalcOnLoad = True
        wb.save(OUT)
        print("Saved", OUT, "| evidence rows:", len(ev), "| quotes verified:", int((ev.Verified == "Yes").sum()))
    return dict(S=S, layout=dict(T0=T0, order=order, S0=S0, segs=segs, C0=C0, neg_codes=neg_codes, J0=J0, stages=stages, H0=H0, P0=P0))



# =====================================================================================
# 2. EVALUATION AGAINST GROUND TRUTH
# =====================================================================================
def evaluate(GT=GT_FILE, ORIG=REPORT, OUT=EVAL_OUT):
    codes = [c for c, _, _ in THEMES]
    SEGS = ["Business", "Leisure", "Family", "Visiting friends and relatives"]

    # ---------- load reference ----------
    raw = pd.read_excel(GT, sheet_name=None, header=None)
    def tbl(name, key):
        df = raw[name].dropna(how="all").dropna(axis=1, how="all").reset_index(drop=True)
        i = df.index[df.iloc[:, 0] == key][0]
        t = df.iloc[i + 1:].copy(); t.columns = df.iloc[i]; return t.reset_index(drop=True)
    te = tbl("Theme Evidence", "Interview ID"); io = tbl("Interview Outcomes", "Interview ID")
    ts = tbl("Theme Summary", "Code"); sc = tbl("Segment Checks", "Code")
    assert len(te) == 94 and not te.duplicated(["Interview ID", "Theme code", "Polarity"]).any() and len(io) == 20
    REF = {(r["Interview ID"], r["Theme code"], r["Polarity"]): r for _, r in te.iterrows()}
    PRED = {(a, c, p): (s, q) for a, c, p, s, q in EVIDENCE}
    assert len(PRED) == len(EVIDENCE) == 94

    # ---------- transcripts / metadata ----------
    answers, cur = {}, None
    for ln, line in enumerate(open(TX, encoding="utf-8").read().splitlines(), 1):
        m = re.match(r"=== (AN-\d{3}) ===", line)
        if m: cur = m.group(1); continue
        m = re.match(r"(A\d) Passenger: (.*)", line)
        if m and cur: answers[(cur, m.group(1))] = (m.group(2), ln)
    meta = {r["interview_id"]: r for r in csv.DictReader(open(MD, encoding="utf-8-sig"))}
    ids = sorted(meta)

    # ---------- pair comparison ----------
    pairs = sorted(set(REF) | set(PRED))
    prow = []
    for k in pairs:
        iid, c, p = k
        prow.append(dict(iid=iid, seg=meta[iid]["primary_segment"], code=c, pol=p, inref=int(k in REF), inpred=int(k in PRED),
                         psrc=PRED[k][0] if k in PRED else "", rsrc=REF[k]["Source answer"] if k in REF else "",
                         pquote=PRED[k][1] if k in PRED else ""))
    pp = pd.DataFrame(prow)
    TP = int(((pp.inref == 1) & (pp.inpred == 1)).sum()); FP = int(((pp.inref == 0) & (pp.inpred == 1)).sum()); FN = int(((pp.inref == 1) & (pp.inpred == 0)).sum())

    # theme-level polarity agreement (interview x theme regardless of polarity)
    it_ref = {(a, c) for a, c, _ in REF}; it_pred = {(a, c) for a, c, _ in PRED}
    both_it = it_ref & it_pred
    pol_agree = sum(1 for a, c in both_it if {p for (x, y, p) in REF if (x, y) == (a, c)} == {p for (x, y, p) in PRED if (x, y) == (a, c)})

    # ---------- outcomes ----------
    NORM_STRICT = {"Time & flexibility": "Time and flexibility"}      # typography only
    NORM_SEM = {"Route / connections": "Route convenience"}           # documented semantic mapping
    orow = []
    for _, r in io.iterrows():
        iid = r["Interview ID"]; m = OUTCOMES[iid]
        pr = NORM_STRICT.get(m[3], m[3])
        orow.append(dict(iid=iid, p_seg=meta[iid]["primary_segment"], r_seg=r["Segment"],
                         p_ov=m[0], r_ov=r["Overall sentiment"], p_rep=m[1], r_rep=r["Repeat intention"],
                         p_tr=m[2], r_tr=r["Pricing trust"], p_pri=pr, p_pri_sem=NORM_SEM.get(pr, pr), r_pri=r["Primary priority"],
                         p_crew=m[4], r_crew=r["Crew mitigation"], r_src=r["Outcome source"]))
    oo = pd.DataFrame(orow)

    # ---------- quotes ----------
    qrow = []
    for i, (iid, c, p, s, q) in enumerate(EVIDENCE, 1):
        text, ln = answers[(iid, s)]
        exact = q in text
        refr = REF.get((iid, c, p))
        in_ref_text = (q in str(refr["Verbatim passenger answer"])) if refr is not None else None
        qrow.append(dict(eid=f"E{i:03d}", iid=iid, code=c, pol=p, src=s, quote=q, exact=int(exact), line=ln,
                         pair=("TP" if refr is not None else "FP"), rsrc=(refr["Source answer"] if refr is not None else ""),
                         srcok=(int(refr["Source answer"] == s) if refr is not None else ""),
                         inref=("" if in_ref_text is None else int(in_ref_text))))
    qq = pd.DataFrame(qrow)
    assert qq.exact.all()
    # Manual support review (analyst judgement, documented): quotes that support the code but rely on adjacent context
    CONTEXT = {("AN-001", "CREW"): "Refers to an attendant's actions in the previous sentence of A4; standalone the subject 'It' is implicit.",
               ("AN-013", "CREW"): "'They' = cabin crew from the previous sentence of A4.",
               ("AN-014", "CREW"): "'That' refers to the crew member's gesture in the previous sentence of A4.",
               ("AN-017", "CREW"): "'That small bit of reassurance' refers to the crew explanation in the previous sentence.",
               ("AN-018", "CHECKIN"): "Sentence also contains arrival timing; supports CHECKIN via second clause.",
               ("AN-006", "BOARD"): "Same sentence used for BOARD and DELAY; supports both.",
               ("AN-003", "DIGITAL"): "Quote is accurate but the code itself is a false positive vs reference (see Disagreements)."}
    qq["support"] = [("Supports code; needs context" if (r.iid, r.code) in CONTEXT else "Supports code (standalone)") if r.pair == "TP" else "Accurate quote; code not in reference" for r in qq.itertuples()]
    qq["note"] = [CONTEXT.get((r.iid, r.code), "") for r in qq.itertuples()]

    # ---------- numerical checks ----------
    ow = load_workbook(recalculated_copy(ORIG), data_only=True)
    L = build_report(save=False)["layout"]
    d, p = ow["Executive Dashboard"], ow["Patterns & Insights"]
    num = []
    def add(cat, item, pred, ref, src):
        num.append(dict(cat=cat, item=item, pred=pred, ref=ref, src=src))
    dash_theme = {d.cell(L["T0"] + 2 + i, 1).value: (d.cell(L["T0"] + 2 + i, 3).value, d.cell(L["T0"] + 2 + i, 4).value) for i in range(len(L["order"]))}
    tsd = {r["Code"]: r for _, r in ts.iterrows()}
    for c in codes:
        add("Theme counts", f"{c} negative respondents", dash_theme[c][0], int(tsd[c]["Negative respondents"]), "Original workbook: Executive Dashboard theme table")
        add("Theme counts", f"{c} positive respondents", dash_theme[c][1], int(tsd[c]["Positive respondents"]), "Original workbook: Executive Dashboard theme table")
        anyp = len({a for a, cc, _ in PRED if cc == c})
        add("Theme counts", f"{c} any polarity respondents", anyp, int(tsd[c]["Any polarity"]), "Computed from original coding (not displayed in workbook)")
    P0 = L["P0"]
    n_seg = {s: p.cell(P0 + 2, 2 + j).value for j, s in enumerate(SEGS)}
    for j, s in enumerate(SEGS):
        refn = int(re.search(r"n=(\d+)", [col for col in sc.columns if str(col).startswith(s if s != "Visiting friends and relatives" else "Visiting")][0]).group(1))
        add("Segment denominators", f"{s} n", n_seg[s], refn, "Original workbook: Patterns heatmap n row")
    scd = {r["Code"]: r for _, r in sc.iterrows()}
    segcol = {s: [col for col in sc.columns if str(col).startswith(s)][0] for s in SEGS}
    for i, c in enumerate(L["order"]):
        for j, s in enumerate(SEGS):
            share = p.cell(P0 + 3 + i, 2 + j).value
            add("Segment negative counts", f"{c} | {s}", int(round(share * n_seg[s])), int(scd[c][segcol[s]]), "Original workbook: segment heatmap share × n")
    for lab, col_p, col_r, vals in [("Overall sentiment", "p_ov", "r_ov", ["Positive", "Mixed", "Negative"]),
                                    ("Repeat intention", "p_rep", "r_rep", ["Yes", "Conditional", "No"]),
                                    ("Pricing trust", "p_tr", "r_tr", ["High", "Low", "Unclear"])]:
        for v in vals:
            add("Outcome distributions", f"{lab} = {v}", int((oo[col_p] == v).sum()), int((oo[col_r] == v).sum()),
                "Original workbook: KPI tiles / outcomes table")
    # derived metrics recomputed on reference labels
    rflag = {(a, c, pz) for a, c, pz in REF}
    def flag(src, a, c, pz): return int((a, c, pz) in src)
    stage = {c: s for c, _, s in THEMES}
    stages = ["Booking", "Pre-flight", "Airport & departure", "In-flight", "Arrival", "Post-flight"]
    for i, st in enumerate(stages):
        for j, (pz, lab) in enumerate((("Negative", "negative"), ("Positive", "positive"))):
            pv = p.cell(L["J0"] + 2 + i, 3 + j).value
            rv = sum(1 for a in ids if any(flag(rflag, a, c, pz) for c in codes if stage[c] == st))
            add("Journey stage counts", f"{st} {lab} people", pv, rv, "Original workbook: journey friction table")
    nc = L["neg_codes"]
    for i, a_ in enumerate(nc):
        for j, b_ in enumerate(nc):
            pv = p.cell(L["C0"] + 2 + i, 2 + j).value
            rv = sum(1 for a in ids if flag(rflag, a, a_, "Negative") and flag(rflag, a, b_, "Negative"))
            add("Co-occurrence matrix", f"{a_} × {b_}", pv, rv, "Original workbook: co-occurrence matrix")
    # hypothesis metrics using reference labels
    rov = dict(zip(oo.iid, oo.r_ov)); rrep = dict(zip(oo.iid, oo.r_rep)); rtr = dict(zip(oo.iid, oo.r_tr)); rpri = dict(zip(oo.iid, oo.r_pri)); rcrew = dict(zip(oo.iid, oo.r_crew))
    dis = [a for a in ids if flag(rflag, a, "DELAY", "Negative")]
    hyp_ref = {
        "H1 disrupted: positive overall": (f"{sum(rov[a]=='Positive' for a in dis)} / {len(dis)}"),
        "H1 not disrupted: positive overall": (f"{sum(rov[a]=='Positive' for a in ids if a not in dis)} / {20-len(dis)}"),
        "H2 PRICE negative with low trust": f"{sum(rtr[a]=='Low' for a in ids if flag(rflag,a,'PRICE','Negative'))} / {sum(flag(rflag,a,'PRICE','Negative') for a in ids)}",
        "H2 PRICE positive with high trust": f"{sum(rtr[a]=='High' for a in ids if flag(rflag,a,'PRICE','Positive'))} / {sum(flag(rflag,a,'PRICE','Positive') for a in ids)}",
        "H3 business time & flexibility priority": f"{sum(rpri[a]=='Time and flexibility' for a in ids if meta[a]['primary_segment']=='Business')} / 6",
        "H3 leisure time & flexibility priority": f"{sum(rpri[a]=='Time and flexibility' for a in ids if meta[a]['primary_segment']=='Leisure')} / 6",
        "H4 REFUND negative: will not book again": f"{sum(rrep[a]=='No' for a in ids if flag(rflag,a,'REFUND','Negative'))} / {sum(flag(rflag,a,'REFUND','Negative') for a in ids)}",
        "H4 others: will not book again": f"{sum(rrep[a]=='No' for a in ids if not flag(rflag,a,'REFUND','Negative'))} / {sum(1-flag(rflag,a,'REFUND','Negative') for a in ids)}",
        "H5 explicit crew mitigation": f"{sum(rcrew[a]=='Explicitly reported' for a in ids)} / {sum(flag(rflag,a,'CREW','Positive') for a in ids)} praising crew",
    }
    H0 = L["H0"]
    hyp_pred = {}
    for i, (k1, k2) in enumerate([("H1 disrupted: positive overall", "H1 not disrupted: positive overall"),
                                  ("H2 PRICE negative with low trust", "H2 PRICE positive with high trust"),
                                  ("H3 business time & flexibility priority", "H3 leisure time & flexibility priority"),
                                  ("H4 REFUND negative: will not book again", "H4 others: will not book again"),
                                  ("H5 explicit crew mitigation", None)]):
        hyp_pred[k1] = p.cell(H0 + 2 + i, 3).value
        if k2: hyp_pred[k2] = p.cell(H0 + 2 + i, 5).value
    for k in hyp_ref: add("Hypothesis metrics", k, str(hyp_pred[k]), hyp_ref[k], "Original workbook: hypothesis table (recomputed on reference labels)")
    nn = pd.DataFrame(num)
    nn["match"] = [int(str(a) == str(b)) for a, b in zip(nn.pred, nn.ref)]

    # ---------- python reference metrics ----------
    PY = dict(TP=TP, FP=FP, FN=FN, P=TP/(TP+FP), R=TP/(TP+FN), F1=2*TP/(2*TP+FP+FN),
              pol_agree=pol_agree, both_it=len(both_it),
              ov=int((oo.p_ov == oo.r_ov).sum()), rep=int((oo.p_rep == oo.r_rep).sum()), tr=int((oo.p_tr == oo.r_tr).sum()),
              pri=int((oo.p_pri == oo.r_pri).sum()), pri_sem=int((oo.p_pri_sem == oo.r_pri).sum()), crew=int((oo.p_crew == oo.r_crew).sum()),
              seg=int((oo.p_seg == oo.r_seg).sum()), quotes=int(qq.exact.sum()), nq=len(qq),
              num_match=int(nn.match.sum()), num_total=len(nn), num_mism=nn[nn.match == 0][["cat", "item", "pred", "ref"]].values.tolist())


    # ================= WORKBOOK =================
    F = "Arial"; NAVY, TEAL, RED, AMBER, GREY = "1F3A5F", "2A9D8F", "C8553D", "E0A458", "F2F4F7"
    thin = Side(style="thin", color="D0D5DD"); BOX = Border(left=thin, right=thin, top=thin, bottom=thin)
    def fnt(**k): k.setdefault("name", F); k.setdefault("size", 10); return Font(**k)
    WRAP = Alignment(wrap_text=True, vertical="top"); CEN = Alignment(horizontal="center", vertical="top")
    def hdr(ws, r, vals, c0=1):
        for j, v in enumerate(vals):
            x = ws.cell(r, c0 + j, v); x.font = fnt(bold=True, color="FFFFFF"); x.fill = PatternFill("solid", fgColor=NAVY)
            x.alignment = Alignment(wrap_text=True, vertical="center"); x.border = BOX
    def put(ws, r, c, v, fmt=None, align=WRAP, border=BOX, **k):
        x = ws.cell(r, c, v); x.font = fnt(**k); x.alignment = align; x.border = border
        if fmt: x.number_format = fmt
        return x
    def title(ws, t, sub):
        ws["A1"] = t; ws["A1"].font = fnt(bold=True, size=15, color=NAVY)
        ws["A2"] = sub; ws["A2"].font = fnt(italic=True, size=9, color="555555")
    def widths(ws, ws_):
        for j, w in enumerate(ws_, 1): ws.column_dimensions[CL(j)].width = w
    def table(ws, name, ref):
        ws.add_table(Table(displayName=name, ref=ref, tableStyleInfo=TableStyleInfo(name="TableStyleLight1", showRowStripes=True)))
    def good_bad(ws, rng):
        ws.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=["1"], font=Font(name=F, color=TEAL, bold=True)))
        ws.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=["0"], font=Font(name=F, color=RED, bold=True), fill=PatternFill("solid", fgColor="FBE3DE")))

    wb = Workbook()
    sm = wb.active; sm.title = "Summary"
    tm = wb.create_sheet("Theme Metrics"); pc = wb.create_sheet("Pair Comparison")
    oc = wb.create_sheet("Outcome Accuracy"); qs = wb.create_sheet("Quotation Check")
    nm = wb.create_sheet("Numerical Checks"); dg = wb.create_sheet("Disagreements"); lm = wb.create_sheet("Limitations & Method")

    # --- Pair Comparison ---
    title(pc, "Pair comparison: interview × theme × polarity", "Union of reference (94) and predicted (94) pairs. Result is a formula. Predictions are the ORIGINAL coding, unchanged.")
    hdr(pc, 4, ["Interview ID", "Segment", "Theme code", "Polarity", "In reference", "In prediction", "Result", "Pred. source answer", "Ref. source answer", "Predicted quote"])
    for i, r in enumerate(prow):
        rr = 5 + i
        for j, k in enumerate(["iid", "seg", "code", "pol", "inref", "inpred"], 1): put(pc, rr, j, r[k], align=CEN if j > 4 else WRAP)
        put(pc, rr, 7, f'=IF(AND(E{rr}=1,F{rr}=1),"TP",IF(F{rr}=1,"FP","FN"))', align=CEN, bold=True)
        put(pc, rr, 8, r["psrc"], align=CEN); put(pc, rr, 9, r["rsrc"], align=CEN); put(pc, rr, 10, r["pquote"], size=9)
    PC1 = 4 + len(prow); table(pc, "PairComparison", f"A4:J{PC1}")
    pc.conditional_formatting.add(f"G5:G{PC1}", CellIsRule(operator="notEqual", formula=['"TP"'], font=Font(name=F, color=RED, bold=True), fill=PatternFill("solid", fgColor="FBE3DE")))
    widths(pc, [11, 14, 11, 10, 10, 10, 8, 10, 10, 80]); pc.freeze_panes = "A5"
    PCR = lambda col: f"'Pair Comparison'!${col}$5:${col}${PC1}"

    # --- Theme Metrics ---
    title(tm, "Theme extraction metrics", "TP = pair in both; FP = predicted only; FN = reference only. Precision = TP/(TP+FP); Recall = TP/(TP+FN); F1 = 2PR/(P+R); N/A if denominator is 0.")
    hdr(tm, 4, ["Theme code", "Theme", "Reference pairs", "Predicted pairs", "TP", "FP", "FN", "Precision", "Recall", "F1"])
    def mrow(rr, label, name, crit):
        put(tm, rr, 1, label, bold=True); put(tm, rr, 2, name)
        put(tm, rr, 3, f"=COUNTIFS({crit},{PCR('E')},1)", "0", CEN)
        put(tm, rr, 4, f"=COUNTIFS({crit},{PCR('F')},1)", "0", CEN)
        for j, res in zip((5, 6, 7), ("TP", "FP", "FN")): put(tm, rr, j, f'=COUNTIFS({crit},{PCR("G")},"{res}")', "0", CEN)
        put(tm, rr, 8, f'=IF(E{rr}+F{rr}=0,"N/A",E{rr}/(E{rr}+F{rr}))', "0.0%", CEN)
        put(tm, rr, 9, f'=IF(E{rr}+G{rr}=0,"N/A",E{rr}/(E{rr}+G{rr}))', "0.0%", CEN)
        put(tm, rr, 10, f'=IF(OR(H{rr}="N/A",I{rr}="N/A"),"N/A",IF(H{rr}+I{rr}=0,0,2*H{rr}*I{rr}/(H{rr}+I{rr})))', "0.0%", CEN)
    for i, (c, n, _) in enumerate(THEMES):
        mrow(5 + i, c, n, f'{PCR("C")},"{c}"')
    TM1 = 4 + len(THEMES)
    mrow(TM1 + 1, "Negative", "All themes, negative polarity", f'{PCR("D")},"Negative"')
    mrow(TM1 + 2, "Positive", "All themes, positive polarity", f'{PCR("D")},"Positive"')
    mrow(TM1 + 3, "MICRO", "All pairs (micro-average)", f'{PCR("A")},"<>"')
    for j in range(1, 11): tm.cell(TM1 + 3, j).fill = PatternFill("solid", fgColor=GREY)
    put(tm, TM1 + 4, 1, "MACRO", bold=True); put(tm, TM1 + 4, 2, "Unweighted mean of the 12 theme scores")
    for j, col in ((8, "H"), (9, "I"), (10, "J")):
        put(tm, TM1 + 4, j, f"=AVERAGE({col}5:{col}{TM1})", "0.0%", CEN)
    widths(tm, [12, 32, 11, 11, 7, 7, 7, 11, 11, 11])
    ch = BarChart(); ch.type = "bar"; ch.title = "F1 by theme"; ch.add_data(Reference(tm, min_col=10, min_row=4, max_row=TM1), titles_from_data=True)
    ch.set_categories(Reference(tm, min_col=1, min_row=5, max_row=TM1)); ch.series[0].graphicalProperties.solidFill = TEAL
    ch.x_axis.scaling.orientation = "maxMin"; ch.y_axis.scaling.min = 0; ch.y_axis.scaling.max = 1; ch.y_axis.majorGridlines = None
    ch.roundedCorners = False; ch.legend = None; ch.title.overlay = False; ch.x_axis.delete = False; ch.y_axis.delete = False; ch.height, ch.width = 8, 13
    tm.add_chart(ch, "L4")
    r0 = TM1 + 7
    tm.cell(r0, 1, "Interview × theme level (ignoring polarity)").font = fnt(bold=True, size=12, color=NAVY)
    hdr(tm, r0 + 1, ["Measure", "Value", "", "Note"])
    put(tm, r0 + 2, 1, "Interview-theme pairs found by both"); put(tm, r0 + 2, 2, PY["both_it"], "0", CEN)
    put(tm, r0 + 2, 4, "Computed in Python from the pair lists")
    put(tm, r0 + 3, 1, "Of these, identical polarity set (theme polarity accuracy)"); put(tm, r0 + 3, 2, PY["pol_agree"], "0", CEN)
    put(tm, r0 + 4, 1, "Theme polarity accuracy"); put(tm, r0 + 4, 2, f"=B{r0+3}/B{r0+2}", "0.0%", CEN, bold=True)
    POLACC = f"'Theme Metrics'!B{r0+4}"

    # --- Outcome Accuracy ---
    title(oc, "Interview-level outcome accuracy", "Predicted = original coding. Match columns are formulas. Priority: strict compares labels after typographic normalisation ('&' → 'and'); semantic also maps 'Route / connections' → 'Route convenience'.")
    fields = [("Segment", "p_seg", "r_seg"), ("Overall sentiment", "p_ov", "r_ov"), ("Repeat intention", "p_rep", "r_rep"),
              ("Pricing trust", "p_tr", "r_tr"), ("Primary priority (strict)", "p_pri", "r_pri"),
              ("Primary priority (semantic)", "p_pri_sem", "r_pri"), ("Crew mitigation", "p_crew", "r_crew")]
    heads = ["Interview ID"]
    for f, _, _ in fields: heads += [f"{f}: predicted", "reference", "match"]
    hdr(oc, 4, heads)
    for i, r in oo.iterrows():
        rr = 5 + i; put(oc, rr, 1, r.iid, bold=True)
        for j, (f, a, b) in enumerate(fields):
            c = 2 + 3 * j
            put(oc, rr, c, r[a]); put(oc, rr, c + 1, r[b])
            put(oc, rr, c + 2, f"=IF({CL(c)}{rr}={CL(c+1)}{rr},1,0)", "0", CEN, bold=True)
    OC1 = 24
    for j in range(len(fields)): good_bad(oc, f"{CL(4+3*j)}5:{CL(4+3*j)}{OC1}")
    table(oc, "OutcomeComparison", f"A4:{CL(1+3*len(fields))}{OC1}")
    oc.cell(OC1 + 2, 1, "Accuracy by field").font = fnt(bold=True, size=12, color=NAVY)
    hdr(oc, OC1 + 3, ["Field", "Correct", "Total", "Accuracy"])
    ACC = {}
    for j, (f, _, _) in enumerate(fields):
        rr = OC1 + 4 + j; mc = CL(4 + 3 * j)
        put(oc, rr, 1, f, bold=True); put(oc, rr, 2, f"=SUM({mc}5:{mc}{OC1})", "0", CEN); put(oc, rr, 3, f"=COUNTA(A5:A{OC1})", "0", CEN)
        put(oc, rr, 4, f"=B{rr}/C{rr}", "0.0%", CEN, bold=True); ACC[f] = f"'Outcome Accuracy'!D{rr}"
    widths(oc, [11] + [14, 14, 7] * len(fields)); oc.freeze_panes = "B5"

    # --- Quotation Check ---
    title(qs, "Quotation accuracy", "Exact match = quote is a verbatim substring of the stated passenger answer (Python string match against 01_Interview_Transcripts.txt). Support review is analyst judgement.")
    hdr(qs, 4, ["Evidence ID", "Interview ID", "Theme code", "Polarity", "Source answer", "Quote", "Exact match (1/0)", "Transcript line",
                "Pair status vs reference", "Ref. source answer", "Same source answer", "Quote inside reference answer text", "Support review", "Note"])
    for i, r in qq.iterrows():
        rr = 5 + i
        vals = [r.eid, r.iid, r.code, r.pol, r.src, r.quote, r.exact, r.line, r.pair, r.rsrc, r.srcok, r.inref, r.support, r.note]
        for j, v in enumerate(vals, 1): put(qs, rr, j, v, size=9, align=CEN if j in (5, 7, 8, 9, 10, 11, 12) else WRAP)
    QS1 = 4 + len(qq); table(qs, "QuotationCheck", f"A4:N{QS1}"); good_bad(qs, f"G5:G{QS1}"); good_bad(qs, f"K5:L{QS1}")
    r0 = QS1 + 2
    qs.cell(r0, 1, "Quotation summary").font = fnt(bold=True, size=12, color=NAVY)
    hdr(qs, r0 + 1, ["Measure", "Count", "Base", "Rate"])
    qrows = [("Exact verbatim match to stated answer", f"=SUM(G5:G{QS1})", f"=COUNTA(A5:A{QS1})"),
             ("Same source answer as reference (TP pairs)", f"=SUM(K5:K{QS1})", f'=COUNTIF(I5:I{QS1},"TP")'),
             ("Quote contained in reference answer text (TP pairs)", f"=SUM(L5:L{QS1})", f'=COUNTIF(I5:I{QS1},"TP")'),
             ("Supports code standalone (TP pairs)", f'=COUNTIF(M5:M{QS1},"Supports code (standalone)")', f'=COUNTIF(I5:I{QS1},"TP")'),
             ("Supports code but needs adjacent context", f'=COUNTIF(M5:M{QS1},"Supports code; needs context")', f'=COUNTIF(I5:I{QS1},"TP")')]
    QACC = {}
    for i, (lab, a, b) in enumerate(qrows):
        rr = r0 + 2 + i; put(qs, rr, 1, lab, bold=True); put(qs, rr, 2, a, "0", CEN); put(qs, rr, 3, b, "0", CEN); put(qs, rr, 4, f"=B{rr}/C{rr}", "0.0%", CEN, bold=True)
        QACC[i] = f"'Quotation Check'!D{rr}"
    widths(qs, [9, 10, 10, 9, 8, 60, 9, 9, 10, 9, 9, 10, 22, 45]); qs.freeze_panes = "A5"

    # --- Numerical Checks ---
    title(nm, "Numerical accuracy", "Each number from the original workbook (or original coding) compared with the reference Theme Summary, Segment Checks, Interview Outcomes, or a value recomputed from reference labels.")
    hdr(nm, 4, ["Category", "Item", "Predicted (original)", "Reference", "Match", "Predicted value source"])
    for i, r in nn.iterrows():
        rr = 5 + i
        put(nm, rr, 1, r["cat"]); put(nm, rr, 2, r["item"]); put(nm, rr, 3, r["pred"], align=CEN); put(nm, rr, 4, r["ref"], align=CEN)
        put(nm, rr, 5, f'=IF(TEXT(C{rr},"@")=TEXT(D{rr},"@"),1,0)' if False else f"=IF(C{rr}&\"\"=D{rr}&\"\",1,0)", "0", CEN, bold=True)
        put(nm, rr, 6, r["src"], size=9)
    NM1 = 4 + len(nn); table(nm, "NumericalChecks", f"A4:F{NM1}"); good_bad(nm, f"E5:E{NM1}")
    cats = list(dict.fromkeys(nn.cat))
    r0 = NM1 + 2; nm.cell(r0, 1, "Numerical accuracy by category").font = fnt(bold=True, size=12, color=NAVY)
    hdr(nm, r0 + 1, ["Category", "Values checked", "Matching", "Accuracy"])
    for i, ccat in enumerate(cats + ["All numbers"]):
        rr = r0 + 2 + i; put(nm, rr, 1, ccat, bold=True)
        if ccat == "All numbers":
            put(nm, rr, 2, f"=SUM(B{r0+2}:B{rr-1})", "0", CEN); put(nm, rr, 3, f"=SUM(C{r0+2}:C{rr-1})", "0", CEN)
        else:
            put(nm, rr, 2, f'=COUNTIF($A$5:$A${NM1},A{rr})', "0", CEN); put(nm, rr, 3, f'=SUMIF($A$5:$A${NM1},A{rr},$E$5:$E${NM1})', "0", CEN)
        put(nm, rr, 4, f"=C{rr}/B{rr}", "0.0%", CEN, bold=True)
    NUMALL = f"'Numerical Checks'!D{r0+2+len(cats)}"; NUMROW = r0 + 2 + len(cats)
    widths(nm, [24, 44, 16, 16, 8, 52]); nm.freeze_panes = "A5"

    # --- Disagreements ---
    title(dg, "Disagreements and likely reasons", "Original coding NOT changed. 'Likely reason' is a diagnosis, not a ruling on which label is correct; the reference is a synthetic benchmark, not validated human annotation.")
    hdr(dg, 4, ["#", "Type", "Interview", "Item", "Original prediction", "Reference", "Passenger text (exact)", "Likely reason for discrepancy", "Who is arguably right", "Downstream impact in original workbook"])
    a003 = answers[("AN-003", "A3")][0]; a004 = answers[("AN-004", "A2")][0]
    dis_rows = [
        ("False positive (theme)", "AN-003", "DIGITAL Negative (A3)", "Coded", "Not coded",
         "The app simply showed the old itinerary as completed.",
         "Boundary ambiguity. I read an app showing a stale itinerary as digital usability. The reference treats the statement as part of the rebooking failure (FLEX negative, same answer) and the codebook routes operational updates away from DIGITAL. One sentence was double-coded.",
         "Defensible either way; the reference is more consistent with the codebook exclusion 'operational updates … coded separately'.",
         "DIGITAL negative 2 vs 1; DIGITAL any-polarity 4 vs 3; segment heatmap Business DIGITAL 2 vs 1; Pre-flight journey negatives 2 vs 1; 11 co-occurrence cells off by 1 (DIGITAL row, column and diagonal). No hypothesis metric affected."),
        ("False negative (theme)", "AN-004", "FLEX Positive (A2)", "Not coded", "Coded",
         a004,
         "Over-applied the labeled-example rule (DEV-001: a flexibility preference is not a change experience). AN-004 did more than state a preference: the summary showed the change conditions clearly, which the codebook explicitly includes ('cost clarity of voluntary changes'). Inconsistent with my own coding of AN-001, where UNclear change costs WERE coded FLEX negative.",
         "Reference. This is a genuine model error (internal inconsistency).",
         "FLEX positive 3 vs 4; FLEX any-polarity 5 vs 6; Recommendation 6 text says 'FLEX pos 3/20'. No hypothesis metric affected."),
        ("Outcome disagreement", "AN-018", "Repeat intention", "Conditional", "Yes",
         answers[("AN-018", "A5")][0],
         "Interpretation of 'if the total price remains fair'. I treated it as an explicit condition; the reference treats it as an ordinary/generic qualifier like route availability. I had flagged this case as borderline in the original coding notes.",
         "Ambiguous; the guide's rule ('only if an explicit barrier or condition') can be read both ways. Recommend a second annotator.",
         "Repeat intention distribution Yes 9 vs 10 and Conditional 6 vs 5 (KPI tiles, segment chart for VFR). Takeaway 3 and H4 unaffected."),
        ("Label vocabulary", "AN-017", "Primary priority", "Route / connections", "Route convenience",
         answers[("AN-017", "A1")][0],
         "Same concept, different label. The coding guide gave no closed list of priority labels, so I created my own wording.",
         "Neither (semantic match). Counted as an error under strict scoring, correct under semantic scoring.",
         "None on counts; the priority label differs in the outcomes table."),
    ]
    for i, rrow in enumerate(dis_rows):
        rr = 5 + i
        put(dg, rr, 1, i + 1, align=CEN)
        for j, v in enumerate(rrow, 2): put(dg, rr, j, v, size=9, bold=(j == 2))
        dg.row_dimensions[rr].height = 120
    DG1 = 4 + len(dis_rows)
    rr = DG1 + 2; dg.cell(rr, 1, "Not differences, but worth noting").font = fnt(bold=True, size=12, color=NAVY)
    notes = [
        "Borderline calls that DID match the reference: AN-001 repeat = Yes (hedge 'would compare other carriers first'); AN-007 and AN-013 repeat = No despite long-term re-entry conditions.",
        "H5: I listed AN-012 as an explicit non-mitigation case ('It didn't make the seat more comfortable, though'); the reference Hypothesis Guide lists AN-010, 013, 019, 020 only. Crew mitigation field itself matches (Not reported).",
        "H1: the reference guide names AN-017 as a counterexample (poor updates, mixed, would return). My H1 text cites AN-004, AN-014 and AN-019 but not AN-017 by ID; the count-based comparison is unaffected.",
        "Claims not covered by the benchmark (cannot be scored): 'all 4 connecting itineraries disrupted', 'basics over extras' (AN-002, 003, 009, 016), recommendations and confidence ratings.",
    ]
    for i, n in enumerate(notes):
        put(dg, rr + 1 + i, 1, f"• {n}", size=9, border=Border()); dg.merge_cells(start_row=rr + 1 + i, start_column=1, end_row=rr + 1 + i, end_column=10)
        dg.row_dimensions[rr + 1 + i].height = 28
    widths(dg, [4, 18, 10, 18, 14, 14, 40, 50, 32, 40])

    # --- Hypothesis review (on Limitations sheet? separate block in Disagreements) ---
    hr = rr + len(notes) + 3
    dg.cell(hr, 1, "Hypothesis review against the reference Hypothesis Guide (qualitative; a matching verdict is not scored as 'correct')").font = fnt(bold=True, size=12, color=NAVY)
    hdr(dg, hr + 1, ["", "Hypothesis", "My verdict", "", "Reference supporting IDs", "Reference counterexamples", "Did my analysis use the same evidence?", "Assessment", "", ""])
    hyrev = [
        ("H1", "Partially supported", "AN-003, AN-007, AN-015", "AN-004; AN-017", "Yes for supporting cases (all in my 'disrupted & negative' count) and AN-004. AN-017 not named under H1.", "Consistent; minor citation gap."),
        ("H2", "Supported", "AN-005, 007, 010, 013, 019", "AN-002, 008, 016 (transparent, high)", "Yes: 5/5 low and 7/7 high, Unclear reported separately (8).", "Consistent."),
        ("H3", "Supported (in this sample)", "AN-001, 002, 003, 004, 006", "AN-005; AN-011", "Yes: identical IDs and both counterexamples named.", "Consistent."),
        ("H4", "Supported (association, confounded)", "AN-003, 010, 019 (No); AN-015 (Cond.)", "AN-012", "Yes: same IDs; confounding caveat added.", "Consistent; my 'supported' is stronger wording than 'association' alone would warrant only if read causally — caveat present."),
        ("H5", "Partially supported", "AN-001, 004, 009, 014, 017", "AN-010, 013, 019, 020", "Yes: identical mitigation IDs; I also listed AN-012 as non-mitigation.", "Consistent; one extra ID."),
    ]
    for i, h in enumerate(hyrev):
        r_ = hr + 2 + i
        put(dg, r_, 1, h[0], bold=True); put(dg, r_, 2, h[0]); put(dg, r_, 3, h[1], size=9); put(dg, r_, 4, "")
        put(dg, r_, 5, h[2], size=9); put(dg, r_, 6, h[3], size=9); put(dg, r_, 7, h[4], size=9); put(dg, r_, 8, h[5], size=9)
        dg.row_dimensions[r_].height = 45
    for i, h in enumerate(["H1 Disruption & communication", "H2 Fees & trust", "H3 Business priorities", "H4 Refunds & rebooking", "H5 Crew mitigation"]):
        dg.cell(hr + 2 + i, 2).value = h

    # --- Limitations ---
    title(lm, "Limitations and method", "Read before citing any figure from this report.")
    lim = [
        ("Benchmark status", "The ground truth is a synthetic reference authored together with the scripted transcripts. It is not independent human annotation and has no inter-annotator agreement. High agreement shows consistency with the benchmark author's coding, not real-world accuracy."),
        ("Shared codebook", "The labeled examples I used come from the same author as the reference labels, which favours agreement. A different codebook or annotator could produce lower scores."),
        ("Scripted, clean data", "Transcripts are short, grammatical and written to contain codable statements. Real interviews (noise, hedging, cross-talk, ASR errors, German) will likely score lower."),
        ("Small sample", "94 reference pairs and 20 interviews: one error moves recall by ~1 point and an outcome field by 5 points. Per-theme scores on 1–6 pairs are unstable; no confidence intervals are reported."),
        ("Exposure", "The ground truth was shown to me only after the original workbook was delivered. The original coding file and workbook are unchanged (SHA-256 recorded below)."),
        ("What is not evaluated", "Recommendations, interpretations, confidence ratings, chart design and the unbenchmarked patterns (connecting itineraries, 'basics over extras'). The quote support review is my own judgement."),
        ("Time savings", "Not measured. No manual-coding time baseline was supplied."),
        ("Strict vs semantic", "Priority is reported both ways because the guide had no closed label list. All other fields are strict exact matches; unclassified values would count as errors (there were none)."),
    ]
    hdr(lm, 4, ["Topic", "Limitation"])
    for i, (a, b) in enumerate(lim):
        put(lm, 5 + i, 1, a, bold=True); put(lm, 5 + i, 2, b, size=9); lm.row_dimensions[5 + i].height = 42
    r_ = 5 + len(lim) + 2
    lm.cell(r_, 1, "Method").font = fnt(bold=True, size=12, color=NAVY)
    meth = ["Predictions: the coded evidence in analysis.py (94 theme-polarity rows, 20 outcome rows) and 04_Outputs/Customer_Experience_Report.xlsx. The coding was frozen before the ground truth was opened and was not changed afterwards.",
            "Pairs deduplicated on (interview ID, theme code, polarity). No emergent themes were produced, so no mapping was needed.",
            "Metrics in this workbook are Excel formulas over the Pair Comparison, Outcome Accuracy, Quotation Check and Numerical Checks sheets; all were cross-checked against an independent Python computation.",
            "Exact-match quote check and 'quote inside reference answer' were computed in Python (string containment); results stored as 1/0.",
            f"Integrity (SHA-256) at evaluation time: Customer_Experience_Report.xlsx = {sha256(ORIG)}; analysis.py = {sha256(Path(__file__))}"]
    for i, m in enumerate(meth):
        put(lm, r_ + 1 + i, 1, f"{i+1}.", align=CEN); put(lm, r_ + 1 + i, 2, m, size=9); lm.row_dimensions[r_ + 1 + i].height = 30
    widths(lm, [20, 120])

    # --- Summary ---
    title(sm, "CaseLens AI evaluation vs synthetic ground truth: AeroNova 20 interviews",
          "Original analysis evaluated as delivered (no re-coding). Reference = synthetic benchmark, not validated human annotation. All figures are live formulas over the detail sheets.")
    hdr(sm, 4, ["Metric", "Result", "Detail / base"])
    MIC = TM1 + 3
    srows = [
        ("Interview processing coverage", "=20/20", "20/20 interviews and 100/100 passenger answers parsed; 0 failures", "0%"),
        ("Theme extraction precision (micro)", f"='Theme Metrics'!H{MIC}", f"=\"TP \"&'Theme Metrics'!E{MIC}&\", FP \"&'Theme Metrics'!F{MIC}", "0.0%"),
        ("Theme extraction recall (micro)", f"='Theme Metrics'!I{MIC}", f"=\"TP \"&'Theme Metrics'!E{MIC}&\", FN \"&'Theme Metrics'!G{MIC}&\" of \"&'Theme Metrics'!C{MIC}&\" reference pairs\"", "0.0%"),
        ("Theme extraction F1 (micro)", f"='Theme Metrics'!J{MIC}", "2PR/(P+R) over all 94 reference pairs", "0.0%"),
        ("Theme extraction F1 (macro)", f"='Theme Metrics'!J{MIC+1}", "Unweighted mean of per-theme F1", "0.0%"),
        ("Sentiment accuracy: overall sentiment", f"={ACC['Overall sentiment']}", "Interview-level Positive / Mixed / Negative, n=20", "0.0%"),
        ("Sentiment accuracy: theme polarity", f"={POLACC}", "Interview-theme pairs found by both, same polarity", "0.0%"),
        ("Outcome: segment", f"={ACC['Segment']}", "From metadata", "0.0%"),
        ("Outcome: repeat intention", f"={ACC['Repeat intention']}", "AN-018 differs (Conditional vs Yes)", "0.0%"),
        ("Outcome: pricing trust", f"={ACC['Pricing trust']}", "", "0.0%"),
        ("Outcome: primary priority (strict)", f"={ACC['Primary priority (strict)']}", "AN-017 label wording differs", "0.0%"),
        ("Outcome: primary priority (semantic)", f"={ACC['Primary priority (semantic)']}", "'Route / connections' = 'Route convenience'", "0.0%"),
        ("Outcome: crew mitigation", f"={ACC['Crew mitigation']}", "", "0.0%"),
        ("Quotation accuracy (exact verbatim)", f"={QACC[0]}", "Every quote matched to the stated AN-ID and answer", "0.0%"),
        ("Quotes from same answer as reference", f"={QACC[1]}", "TP pairs only", "0.0%"),
        ("Quotes supporting code standalone", f"={QACC[3]}", "Remainder support the code with adjacent context (manual review)", "0.0%"),
        ("Numerical accuracy (all checks)", f"={NUMALL}", f"='Numerical Checks'!C{NUMROW}&\" of \"&'Numerical Checks'!B{NUMROW}&\" values match\"", "0.0%"),
    ]
    for i, (a, b, c, f) in enumerate(srows):
        rr = 5 + i
        put(sm, rr, 1, a, bold=True); put(sm, rr, 2, b, f, CEN, bold=True, size=11, color=NAVY); put(sm, rr, 3, c, size=9)
    SM1 = 4 + len(srows)
    sm.conditional_formatting.add(f"B6:B{SM1}", CellIsRule(operator="lessThan", formula=["0.95"], fill=PatternFill("solid", fgColor="FCEFD9")))
    r_ = SM1 + 2
    sm.cell(r_, 1, "Key findings").font = fnt(bold=True, size=12, color=NAVY)
    kf = [
        f"Theme extraction: {TP} of 94 reference pairs found, 1 false positive (AN-003 DIGITAL−) and 1 false negative (AN-004 FLEX+). Precision and recall {PY['P']:.1%}.",
        "The false negative is a genuine error: I applied the labeled-example rule too strictly and coded unclear change terms (AN-001) but not clear ones (AN-004).",
        "Interview-level outcomes: overall sentiment, trust and crew mitigation all 20/20; repeat intention 19/20 (AN-018, a case I had flagged as borderline); priority 19/20 strict, 20/20 semantic.",
        "All 94 quotes are exact verbatim matches, all from the same answer the reference used. 6 of the 93 matching-pair quotes need the preceding sentence to show what they refer to.",
        f"Numerical accuracy {PY['num_match']}/{PY['num_total']}: every mismatch traces back to the two theme errors or the AN-018 call. No hypothesis metric or headline takeaway changes.",
        "Caution: this benchmark was written by the same author as the coding guide and the transcripts. Treat the scores as consistency with that author, not real-world accuracy.",
    ]
    for i, k in enumerate(kf):
        put(sm, r_ + 1 + i, 1, f"• {k}", size=9, border=Border()); sm.merge_cells(start_row=r_ + 1 + i, start_column=1, end_row=r_ + 1 + i, end_column=3)
        sm.row_dimensions[r_ + 1 + i].height = 30
    widths(sm, [40, 14, 80])

    for ws in wb:
        ws.sheet_view.showGridLines = False
        ws.page_setup.orientation = "landscape"; ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 0; ws.sheet_properties.pageSetUpPr.fitToPage = True
    wb.save(OUT)
    OUT.parent.mkdir(parents=True, exist_ok=True)
    wb.calculation.fullCalcOnLoad = True
    wb.save(OUT)
    print("Saved", OUT)
    return PY



def main():
    ap = argparse.ArgumentParser(description="CaseLens AI analysis and evaluation")
    ap.add_argument("command", nargs="?", default="all", choices=["analyze", "evaluate", "all"])
    a = ap.parse_args()
    if a.command in ("analyze", "all"):
        build_report()
    if a.command in ("evaluate", "all"):
        if not GT_FILE.exists():
            sys.exit("Ground truth not found: %s" % GT_FILE)
        py = evaluate()
        print("Theme P/R/F1: %.1f%% / %.1f%% / %.1f%% | numbers matching: %s/%s" %
              (py["P"] * 100, py["R"] * 100, py["F1"] * 100, py["num_match"], py["num_total"]))


if __name__ == "__main__":
    main()
