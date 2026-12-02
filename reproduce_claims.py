"""Recompute the participant counts reported in the paper from the study materials.

The script only reads the two spreadsheets in study_materials/, exactly as they
were released with the paper. It never writes to them.

  coded_response_matrix_H_G_ids.xlsx   answers and codes, one row per participant
  codebook.xlsx                        sheet "Revision codes" (entryway tier,
                                       stay setting, pre-stay disclosure)

The code audit corrections (codebook.xlsx, sheet "Audit corrections") and the
counts that were made by reading answers are written out below as named rules,
so every step from the data to each number is visible in this file.

For each value the script prints the number stated in the paper, the number
computed from the data, and PASS or FAIL, and writes the same table to
results/claims_report.md. Exit code is 0 only if every value matches.

Usage:
    pip install -r requirements.txt
    python3 scripts/reproduce_claims.py
"""
import sys
from pathlib import Path

import openpyxl  # pinned in requirements.txt

ROOT = Path(__file__).resolve().parent.parent
MATERIALS = ROOT / "study_materials"
RESULTS = ROOT / "results"


def cell(v):
    return "" if v is None else str(v)


# ---------------------------------------------------------------------------
# 1. Load the coded response matrix
# ---------------------------------------------------------------------------
# Each question occupies two columns: "<Q>. <question text> [answer]" and
# "<Q> [code]". Both are indexed by the short question id (H-Q5, G-Q19, ...).
MATRIX = openpyxl.load_workbook(MATERIALS / "coded_response_matrix_H_G_ids.xlsx",
                                read_only=True)


def load_matrix(sheet):
    rows = [[cell(v) for v in r] for r in MATRIX[sheet].iter_rows(values_only=True)
            if any(v is not None for v in r)]
    header, body = rows[0], rows[1:]
    qcol = {h.split(".")[0]: i for i, h in enumerate(header) if h.endswith("[answer]")}
    return {r[0]: {q: (r[i].strip(), r[i + 1].strip()) for q, i in qcol.items()}
            for r in body}


HOSTS = load_matrix("Hosts")
GUESTS = load_matrix("Guests")

# Cells excluded as transcription errors (identical long answers, red cells,
# sheet "Data notes"). They are removed before any count.
EXCLUDED_CELLS = {
    ("H12", "H-Q21"), ("H13", "H-Q21"),
    ("H13", "H-Q26"), ("H14", "H-Q26"),
    ("G19", "G-Q25"), ("G22", "G-Q25"),
}


def answer(pid, q):
    if (pid, q) in EXCLUDED_CELLS:
        return ""
    table = HOSTS if pid.startswith("H") else GUESTS
    return table[pid][q][0]


def code(pid, q):
    """Recorded code, normalised for case, stray brackets and spacing."""
    if (pid, q) in EXCLUDED_CELLS:
        return ""
    table = HOSTS if pid.startswith("H") else GUESTS
    c = table[pid][q][1]
    if c in ("", "/", "-", "None"):
        return ""
    return " ".join(c.strip("()").split()).lower()


def ids_with_code(pids, q, *codes):
    wanted = {c.lower() for c in codes}
    return [p for p in pids if code(p, q) in wanted]


HOST_IDS = list(HOSTS)
GUEST_IDS = list(GUESTS)

# ---------------------------------------------------------------------------
# 2. Revision codes (entryway tier for hosts, setting and disclosure for guests)
# ---------------------------------------------------------------------------
CODEBOOK = openpyxl.load_workbook(MATERIALS / "codebook.xlsx", read_only=True)
rev_rows = [[cell(v) for v in r] for r in CODEBOOK["Revision codes"].iter_rows(values_only=True)]
HOST_REV, GUEST_REV = {}, {}
for r in rev_rows:
    if r and r[0][:1] == "H" and r[0][1:].isdigit():
        HOST_REV[r[0]] = {"placement": r[1], "tier": r[2], "basis": r[3]}
    elif r and r[0][:1] == "G" and r[0][1:].isdigit():
        GUEST_REV[r[0]] = {"setting": r[1], "group": r[2], "prestay": r[3]}

assert len(HOST_REV) == 17 and len(GUEST_REV) == 23

CAMERA_OWNERS = [p for p in HOST_IDS
                 if HOST_REV[p]["placement"] not in ("No devices", "No cameras")]
DEVICE_OWNERS = [p for p in HOST_IDS if HOST_REV[p]["placement"] != "No devices"]
COMMERCIAL = [g for g in GUEST_IDS if GUEST_REV[g]["group"] == "Commercial STR"]
FRIEND_REL = [g for g in GUEST_IDS if GUEST_REV[g]["group"] == "Friend or relative"]
OTHER = [g for g in GUEST_IDS if GUEST_REV[g]["group"] == "Other"]

# ---------------------------------------------------------------------------
# 3. Audit corrections (codebook.xlsx, sheet "Audit corrections")
# ---------------------------------------------------------------------------
REACTIVE_TO_BEFORE_BOOKING = {"H3", "H4", "H15"}   # H-Q19
NO_DEVICES_EXCLUDED_FROM_Q15 = {"H8"}              # H-Q15
UNCODED_NO_CONCERN = {"G14", "G22", "G23"}         # G-Q19
UNCODED_NOT_TRANSPARENT = {"G7"}                   # G-Q14

# ---------------------------------------------------------------------------
# 4. Counts made by reading answers (no single recorded code)
# ---------------------------------------------------------------------------
# Each entry: participants, the question their answers come from, and the rule.
THEME = {
    # H-Q19 code cell blank; both answers describe mentioning devices in the
    # description before booking.
    "host_disclosure_before_arrival_uncoded": ["H6", "H7"],
    # H-Q13/H-Q14: a guest asked about something the guest cannot observe:
    # whether a camera is on (H1, H10), records audio (H5), where data is
    # stored (H6), who can access footage (H10), what cameras record (H16),
    # whether a camera is live or watched (H17).
    "host_asked_about_unobservable_state": ["H1", "H5", "H6", "H10", "H16", "H17"],
    # H-Q15: listing describes smart features but names no camera.
    "host_listing_omits_camera": ["H6", "H12"],
    # G-Q12: read the listing or house rules and found no mention of devices.
    "guest_read_listing_no_device_mention": ["G5", "G15", "G21"],
    # G-Q12: found a mention too brief or vague to use.
    "guest_read_listing_unusable_mention": ["G17", "G18", "G19", "G22"],
    # G-Q14: coded clear pre-stay disclosure, but says cameras were not clearly named.
    "guest_clear_disclosure_camera_left_out": ["G20", "G23"],
    # G-Q20: names a camera inside the dwelling or one the guest cannot see.
    # G10's "cameras inside the building" is the hallway camera (G-Q23), not counted.
    "guest_main_concern_indoor_or_hidden_camera": ["G5", "G6", "G7", "G8", "G11", "G19"],
    # G-Q20: names Alexa (a voice assistant).
    "guest_main_concern_voice_assistant": ["G2", "G13", "G15", "G18"],
    # G-Q23: protective action taken by speaking to the host or owner.
    "guest_action_raised_with_host": ["G10", "G15", "G19"],
    # G-Q13: instruction received only after asking.
    "guest_received_instruction_after_asking": ["G14"],
    # G-Q26 code cell blank; the answer asks hosts to clearly inform guests.
    "guest_supports_stricter_rules_uncoded": ["G13"],
    # G-Q26: asks for a ban on cameras inside the property or in family
    # sitting areas. G7, G15, G16 share one short note-form answer (yellow).
    "guest_volunteered_indoor_camera_ban": ["G5", "G6", "G7", "G8", "G15", "G16", "G19"],
}


def theme(name, among=None):
    ids = THEME[name]
    return [p for p in ids if among is None or p in among]


# ---------------------------------------------------------------------------
# 5. Claims
# ---------------------------------------------------------------------------
CLAIMS = []  # (id, paper location, description, expected, computed)

# Where each group of values appears in the published paper (section numbers
# of the camera-ready version; App. = appendix).
LOCATION = {
    "S1": "Abstract; Sec. 3", "S2": "Abstract; Sec. 3", "S3": "Sec. 3; Sec. 3.1",
    "S4": "Sec. 3.1", "S5": "Sec. 3.1; Sec. 4.1.1", "S6": "Sec. 3.1; App. B",
    "S7": "Sec. 3.1", "S8": "Sec. 3.1", "S9": "Sec. 3.1", "S10": "Sec. 3.1",
    "S11": "Sec. 3.1", "S12": "Sec. 3.1; Sec. 3.3",
    "P1": "Sec. 4.1.1", "P2": "Sec. 4.1.2; App. B", "P3": "Sec. 1.1; Sec. 4.1.3; App. A",
    "D1": "Abstract; Sec. 4.2.1; App. B", "D2": "Sec. 4.2.2; App. B",
    "D3": "Sec. 1; App. B; App. C", "D4": "Sec. 4.2.5; App. B; App. C",
    "D5": "Sec. 4.2.2; App. C", "D6": "App. B; App. C",
    "D7": "Abstract; Sec. 1; Sec. 4.2.3", "D8": "App. B; App. C", "D9": "App. C; App. D",
    "D10": "Sec. 4.2.3; App. B", "D11": "Sec. 4.2.4; App. B; App. C", "D12": "Sec. 4.2.3; App. B",
    "C1": "Sec. 4.2.7; App. B", "C2": "Sec. 4.2.7; App. B; App. C", "C3": "Sec. 4.2.7; App. B; App. C",
    "C4": "Sec. 4.4",
    "V1": "Sec. 1; Sec. 4.2.8; App. B", "V2": "Sec. 1; Sec. 4.2.8; App. B", "V3": "Sec. 4.2.8; App. B",
    "A1": "Sec. 4.2.9; Sec. 4.4; App. B; App. C",
    "R1": "Sec. 4.2.10; App. B", "R2": "Sec. 3.2; App. B", "R3": "App. B; App. C",
    "R4": "Sec. 4.2.10; App. B", "R5": "App. B; App. C", "R6": "App. B", "R7": "App. B",
}


def claim(cid, where, text, expected, computed):
    CLAIMS.append((cid, LOCATION[cid], text, expected, computed))


def n(x):
    return len(x)


def starts_yes(s):
    return s.lower().startswith("yes")


def starts_no(s):
    return s.lower().startswith("no")


# --- Sample -----------------------------------------------------------------
claim("S1", "Abstract, Sec. 3", "Hosts interviewed", 17, n(HOST_IDS))
claim("S2", "Abstract, Sec. 3", "Guests interviewed", 23, n(GUEST_IDS))
claim("S3", "Sec. 3, 3.1", "Hosts operating from a private residence (H-Q4)", 9,
      n(ids_with_code(HOST_IDS, "H-Q4", "Private residence")))
claim("S4", "Sec. 3.1", "Hosts operating an investment property (H-Q4)", 8,
      n(ids_with_code(HOST_IDS, "H-Q4", "Investment property")))
claim("S5", "Sec. 3.1, 4.1", "Hosts with cameras", 14, n(CAMERA_OWNERS))
claim("S6", "Sec. 3.1, App. table", "Hosts with no smart devices (H4, H8)", 2,
      n(HOST_IDS) - n(DEVICE_OWNERS))
claim("S7", "Sec. 3.1", "Hosts with devices but no cameras (H7)", 1,
      n(DEVICE_OWNERS) - n(CAMERA_OWNERS))
for band, exp in (("20-30", 7), ("30-40", 5), ("40-50", 5)):
    claim("S8", "Sec. 3.1", f"Hosts in age band {band} (H-Q2)", exp,
          sum(answer(p, "H-Q2") == band for p in HOST_IDS))
# G4 recorded "20-31", read as the 20-30 band; four guests gave an exact age.
g_band = {g: ("20-30" if answer(g, "G-Q2") in ("20-30", "20-31") else
              "40-50" if answer(g, "G-Q2") == "40-50" else "exact")
          for g in GUEST_IDS}
claim("S9", "Sec. 3.1", "Guests in age band 20-30 (G-Q2)", 16,
      sum(v == "20-30" for v in g_band.values()))
claim("S9", "Sec. 3.1", "Guests in age band 40-50 (G-Q2)", 3,
      sum(v == "40-50" for v in g_band.values()))
claim("S9", "Sec. 3.1", "Guests giving an exact age (G-Q2)", 4,
      sum(v == "exact" for v in g_band.values()))
h_edu = [answer(p, "H-Q3").lower() for p in HOST_IDS]
claim("S10", "Sec. 3.1", "Hosts with a bachelor's degree (H-Q3)", 15,
      sum(e.startswith("bach") for e in h_edu))
claim("S10", "Sec. 3.1", "Hosts with a master's degree (H3)", 1,
      sum(e.startswith("master") for e in h_edu))
claim("S10", "Sec. 3.1", "Hosts with a high school qualification (H2)", 1,
      sum(e.startswith("high school") for e in h_edu))
g_edu = [answer(g, "G-Q3").lower() for g in GUEST_IDS]
claim("S11", "Sec. 3.1", "Guests with a bachelor's degree (G-Q3)", 13,
      sum(e.startswith("bachelor") for e in g_edu))
claim("S11", "Sec. 3.1", "Guests who are university students (G-Q3)", 9,
      sum(e.startswith("university student") for e in g_edu))
claim("S11", "Sec. 3.1", "Guests with a master's degree (G10)", 1,
      sum(e.startswith("master") for e in g_edu))
claim("S12", "Sec. 3.1, 3.4", "Guests whose stay was a commercial STR", 13, n(COMMERCIAL))
claim("S12", "Sec. 3.1, 4.6", "Guests whose stay was a friend's or relative's home", 6, n(FRIEND_REL))
claim("S12", "Sec. 3.1", "Guests in another or unspecified setting", 4, n(OTHER))

# --- RQ1: what hosts deploy and where ----------------------------------------
claim("P1", "Sec. 4.1", "Hosts citing security alone as motivation (H-Q5)", 6,
      n(ids_with_code(HOST_IDS, "H-Q5", "Security")))
claim("P1", "Sec. 4.1", "Hosts citing security and comfort (H-Q5)", 8,
      n(ids_with_code(HOST_IDS, "H-Q5", "Comfort-Security")))
claim("P1", "Sec. 4.1", "Hosts citing comfort alone, H7 (H-Q5)", 1,
      n(ids_with_code(HOST_IDS, "H-Q5", "Comfort")))
for grp, exp in (("Exterior", 5), ("Shared circulation", 4), ("Interior living areas", 5)):
    claim("P2", "Sec. 4.1, App. host codes", f"Camera owners, placement group: {grp}", exp,
          sum(HOST_REV[p]["placement"] == grp for p in CAMERA_OWNERS))
strict = [p for p in CAMERA_OWNERS if HOST_REV[p]["tier"] == "Strict"]
entry_path = [p for p in CAMERA_OWNERS if HOST_REV[p]["tier"] in ("Strict", "Entry path")]
claim("P3", "Intro, Sec. 4.1, Discussion", "Camera owners with a camera at the entryway, strict tier (of 14)", 12, n(strict))
claim("P3", "App. participants", "Strict tier excludes exactly H1 and H5", "H1,H5",
      ",".join(p for p in CAMERA_OWNERS if p not in strict))
claim("P3", "Sec. 4.1, App.", "Strict tier without hosts who described devices as a set (of 14)", 8,
      n([p for p in strict if HOST_REV[p]["basis"] != "Devices described as a set"]))
claim("P3", "Sec. 4.1, App.", "Camera owners with a camera on the entry path (of 14)", 14, n(entry_path))

# --- RQ2: disclosure, host side -----------------------------------------------
claim("D1", "Abstract, Sec. 4.2", "Hosts naming early or clear disclosure as preventive (H-Q29)", 17,
      n(ids_with_code(HOST_IDS, "H-Q29", "Early disclosure")))
claim("D2", "Sec. 4.2", "Hosts naming transparency as a consideration (H-Q16)", 9,
      n(ids_with_code(HOST_IDS, "H-Q16", "Transparency")))
claim("D2", "Sec. 4.2", "Hosts disclosing partially or situationally (H-Q16)", 6,
      n(ids_with_code(HOST_IDS, "H-Q16", "Partial disclosure")))
listing_raw = ids_with_code(HOST_IDS, "H-Q15", "disclosure", "Listed")
listing = [p for p in listing_raw if p not in NO_DEVICES_EXCLUDED_FROM_Q15 and p in DEVICE_OWNERS]
claim("D3", "Intro, App. host codes", "Device-owning hosts describing devices in a listing or contract (of 15)", 10, n(listing))
claim("D3", "App. host codes", "  same, as originally coded (before audit)", 11, n(listing_raw))
claim("D3", "App. host codes", "Hosts with no listing disclosure (H-Q15)", 4,
      n(ids_with_code(HOST_IDS, "H-Q15", "No disclosure")))
reactive_raw = ids_with_code(HOST_IDS, "H-Q19", "reactive disclosure")
reactive = [p for p in reactive_raw if p not in REACTIVE_TO_BEFORE_BOOKING]
before = (ids_with_code(HOST_IDS, "H-Q19", "Listing")
          + sorted(REACTIVE_TO_BEFORE_BOOKING) + theme("host_disclosure_before_arrival_uncoded"))
claim("D4", "Sec. 4.2, Tables", "Hosts who wait to be asked (H-Q19, after audit; of 15 device owners)", 6,
      n([p for p in reactive if p in DEVICE_OWNERS]))
claim("D4", "App. host codes", "  same, as originally coded", 9, n(reactive_raw))
claim("D4", "App. host codes", "Hosts disclosing in the listing or before arrival (H-Q19)", 10, n(set(before)))
claim("D4", "App. host codes", "  same, as originally coded", 5, n(ids_with_code(HOST_IDS, "H-Q19", "Listing")))
claim("D5", "Sec. 4.2, Table", "Camera owners whose listing names no camera (H6, H12)", 2,
      n(theme("host_listing_omits_camera", CAMERA_OWNERS)))
claim("D6", "App. host codes", "Hosts whose guests raised SHDs directly (H-Q13; of 15 device owners)", 14,
      n(ids_with_code(DEVICE_OWNERS, "H-Q13", "Guest concern")))

# --- RQ2: disclosure, guest side ----------------------------------------------
pre = {g: GUEST_REV[g]["prestay"] for g in GUEST_IDS}
none_c = [g for g in COMMERCIAL if pre[g] == "None"]
unus_c = [g for g in COMMERCIAL if pre[g] == "Present but unusable"]
clear_c = [g for g in COMMERCIAL if pre[g] == "Clear"]
claim("D7", "Abstract, Intro, Sec. 4.2", "Commercial-STR guests with no usable pre-stay disclosure (of 13)", 9,
      n(none_c) + n(unus_c))
claim("D7", "Intro, Sec. 4.2", "  of which told nothing", 7, n(none_c))
claim("D7", "Intro, Sec. 4.2", "  of which present but unusable (G17, G19)", 2, n(unus_c))
claim("D7", "Sec. 4.2", "Commercial-STR guests with clear disclosure (G2, G13, G20, G23)", 4, n(clear_c))
applicable = [g for g in GUEST_IDS if pre[g] != "Not applicable"]
claim("D8", "Table (side by side)", "All guests with no usable pre-stay disclosure (of 22 applicable)", 18,
      sum(pre[g] in ("None", "Present but unusable") for g in applicable))
claim("D8", "App. guest codes", "All guests, pre-stay disclosure none (revised)", 13, sum(pre[g] == "None" for g in GUEST_IDS))
claim("D8", "App. guest codes", "  none, as originally coded (G-Q10)", 17,
      n(ids_with_code(GUEST_IDS, "G-Q10", "Lack of transparency")))
claim("D8", "App. guest codes", "All guests, present but unusable (revised)", 5,
      sum(pre[g] == "Present but unusable" for g in GUEST_IDS))
claim("D8", "App. guest codes", "All guests, clear (revised)", 4, sum(pre[g] == "Clear" for g in GUEST_IDS))
claim("D8", "App. guest codes", "  partial, as originally coded (G10)", 1,
      n(ids_with_code(GUEST_IDS, "G-Q10", "almost Clear transparency")))
claim("D9", "Sec. 4.2, Table", "Commercial-STR guests with clear disclosure who say the camera was left out", 2,
      n(theme("guest_clear_disclosure_camera_left_out", clear_c)))


def transparent(g):
    if g in UNCODED_NOT_TRANSPARENT:
        return "no"
    return {"lack of transparency": "no", "partial transparency": "partially",
            "clear transparency": "yes"}.get(code(g, "G-Q14"), "")


for lab, e_c, e_all in (("no", 9, 16), ("partially", 2, 3), ("yes", 2, 4)):
    claim("D10", "Sec. 4.2", f"Host transparent enough: {lab}, commercial STR (of 13)", e_c,
          sum(transparent(g) == lab for g in COMMERCIAL))
    claim("D10", "Sec. 4.2, App.", f"Host transparent enough: {lab}, all guests", e_all,
          sum(transparent(g) == lab for g in GUEST_IDS))
claim("D10", "App. guest codes", "  'no' as originally coded (G-Q14)", 15,
      n(ids_with_code(GUEST_IDS, "G-Q14", "Lack of transparency")))
read_none = theme("guest_read_listing_no_device_mention")
read_unus = theme("guest_read_listing_unusable_mention")
claim("D11", "Sec. 4.2, Table", "Guests who read listing or rules without learning what was installed", 7,
      n(read_none) + n(read_unus))
claim("D11", "App. guest codes", "  found no mention of devices", 3, n(read_none))
claim("D11", "App. guest codes", "  found a mention they could not use", 4, n(read_unus))
claim("D11", "Sec. 4.2", "  of the seven, commercial-STR stays (G5, G15, G17, G19, G21)", 5,
      n([g for g in read_none + read_unus if g in COMMERCIAL]))
claim("D12", "Sec. 4.2, App.", "Guests who recognized smart devices (G-Q7)", 22,
      sum(starts_yes(answer(g, "G-Q7")) for g in GUEST_IDS))

# --- Concern -----------------------------------------------------------------
concern = [g for g in ids_with_code(GUEST_IDS, "G-Q19", "Privacy concern")]
no_concern = ids_with_code(GUEST_IDS, "G-Q19", "No Privacy concern") + sorted(UNCODED_NO_CONCERN)
claim("C1", "Sec. 4.3, App.", "Guests reporting privacy concern (G-Q19)", 17, n(concern))
claim("C1", "Sec. 4.3", "Commercial-STR guests reporting privacy concern (of 13)", 11,
      n([g for g in concern if g in COMMERCIAL]))
claim("C1", "Sec. 4.3, App.", "Guests with no privacy concern (after audit)", 6, n(no_concern))
claim("C1", "App. guest codes", "  as originally coded", 3,
      n(ids_with_code(GUEST_IDS, "G-Q19", "No Privacy concern")))
claim("C2", "Sec. 4.3, App.", "Guests naming an indoor or hidden camera as main concern (G-Q20)", 6,
      n(theme("guest_main_concern_indoor_or_hidden_camera")))
claim("C2", "Table (side by side)", "  commercial-STR guests (of 13)", 4,
      n(theme("guest_main_concern_indoor_or_hidden_camera", COMMERCIAL)))
claim("C3", "Sec. 4.3, Tables", "Guests naming a voice assistant as main concern (G-Q20)", 4,
      n(theme("guest_main_concern_voice_assistant")))
claim("C4", "Sec. 4.6", "Friend or relative guests with no privacy concern (of 6)", 4,
      n([g for g in no_concern if g in FRIEND_REL]))
claim("C4", "Sec. 4.6", "  same, without G18 (of 5)", 4,
      n([g for g in no_concern if g in FRIEND_REL and g != "G18"]))
claim("C4", "Sec. 4.6", "Commercial-STR guests with no privacy concern (of 13)", 2,
      n([g for g in no_concern if g in COMMERCIAL]))

# --- Verifiability -------------------------------------------------------------
no_instr = [g for g in GUEST_IDS if starts_no(answer(g, "G-Q13"))]
claim("V1", "Intro, Sec. 4.4", "Guests who received no instruction on using or disabling devices (G-Q13)", 16, n(no_instr))
claim("V1", "Intro, Sec. 4.4", "  commercial-STR guests (of 13)", 10, n([g for g in no_instr if g in COMMERCIAL]))
claim("V1", "Sec. 4.4", "Guests who received some instruction", 7, n(GUEST_IDS) - n(no_instr))
claim("V1", "Sec. 4.4", "  of whom only after asking (G14)", 1, n(theme("guest_received_instruction_after_asking")))
claim("V2", "Intro, Sec. 4.4", "Hosts reporting guest questions about unobservable states", 6,
      n(theme("host_asked_about_unobservable_state")))
incident = [p for p in HOST_IDS if code(p, "H-Q24")]
claim("V3", "Sec. 4.4, App.", "Hosts reporting an actual incident (H-Q24)", 4, n(incident))
claim("V3", "Sec. 4.4, App.", "  guest suspected interior monitoring, host regards as unfounded", 3,
      n(ids_with_code(incident, "H-Q24", "Misunderstand")))

# --- Guest actions ---------------------------------------------------------------
acted = ids_with_code(GUEST_IDS, "G-Q23", "Protective action")
host_route = theme("guest_action_raised_with_host")
claim("A1", "Sec. 4.5, App.", "Guests who took protective action (G-Q23)", 11, n(acted))
claim("A1", "Sec. 4.5", "  commercial-STR guests (of 13)", 8, n([g for g in acted if g in COMMERCIAL]))
claim("A1", "Sec. 4.5, App.", "  acted alone", 8, n([g for g in acted if g not in host_route]))
claim("A1", "Sec. 4.5, App.", "  raised it with the host", 3, n([g for g in host_route if g in acted]))
claim("A1", "Table (side by side)", "  raised it with the host, commercial STR (of 13)", 2,
      n([g for g in host_route if g in acted and g in COMMERCIAL]))
claim("A1", "Sec. 4.6", "Friend or relative guests who took protective action (G4)", 1,
      n([g for g in acted if g in FRIEND_REL]))

# --- Rules ------------------------------------------------------------------------
rules = ids_with_code(GUEST_IDS, "G-Q26", "Support for stricter disclosure rules")
rules_all = rules + theme("guest_supports_stricter_rules_uncoded")
claim("R1", "Sec. 4.5, App.", "Guests supporting stricter rules (G-Q26)", 22, n(rules_all))
claim("R1", "App. guest codes", "  as originally coded", 21, n(rules))
claim("R1", "Sec. 4.5", "  commercial-STR guests (of 13)", 13, n([g for g in rules_all if g in COMMERCIAL]))
ban = theme("guest_volunteered_indoor_camera_ban")
claim("R2", "Sec. 3.3, App.", "Guests volunteering a ban on indoor cameras", 7, n(ban))
claim("R2", "Sec. 3.3", "  without the short note-form answer of G7, G15, G16", 4,
      n([g for g in ban if g not in ("G7", "G15", "G16")]))
want = ids_with_code(GUEST_IDS, "G-Q24", "prior disclosure")
claim("R3", "Table (side by side), App.", "Guests wanting disclosure before booking or arrival (G-Q24)", 21, n(want))
claim("R3", "Table (side by side)", "  commercial-STR guests (of 13)", 13, n([g for g in want if g in COMMERCIAL]))
claim("R4", "Sec. 4.5, App.", "Hosts wanting clear platform rules (H-Q28)", 12,
      n(ids_with_code(HOST_IDS, "H-Q28", "Clear guidelines")))
claim("R4", "Sec. 4.5, App.", "Hosts wanting guidance on access without sharing credentials (H1, H13)", 2,
      n(ids_with_code(HOST_IDS, "H-Q28", "Avoid sharing credentials")))
claim("R5", "Table, App.", "Hosts preferring guests to raise concerns directly (H-Q27)", 10,
      n(ids_with_code(HOST_IDS, "H-Q27", "Guests should ask")))
claim("R6", "App. host codes", "Management: no guest-specific adjustment (H-Q10)", 10,
      n(ids_with_code(HOST_IDS, "H-Q10", "No guest-specific adjustments")))
claim("R6", "App. host codes", "Management: remote monitoring (H-Q10)", 2,
      n(ids_with_code(HOST_IDS, "H-Q10", "Remote-Monitor")))
claim("R6", "App. host codes", "Management: host-controlled, no guest access (H-Q10)", 1,
      n(ids_with_code(HOST_IDS, "H-Q10", "Host controlled")))
claim("R7", "App. host codes", "Hosts naming hacking or unauthorized access as a drawback (H-Q21)", 4,
      n(ids_with_code(HOST_IDS, "H-Q21", "Privacy & hacking concerns")))

# ---------------------------------------------------------------------------
# 6. Report
# ---------------------------------------------------------------------------


def main():
    RESULTS.mkdir(exist_ok=True)
    lines = ["| Claim | Paper location | Description | Paper | Data | Result |",
             "|---|---|---|---|---|---|"]
    fails = 0
    for cid, where, text, exp, got in CLAIMS:
        ok = exp == got
        fails += not ok
        status = "PASS" if ok else "FAIL"
        print(f"{status}  {cid:4} {text[:78]:78} paper={exp!s:6} data={got}")
        lines.append(f"| {cid} | {where} | {text.strip()} | {exp} | {got} | {status} |")
    summary = f"{len(CLAIMS) - fails} of {len(CLAIMS)} values match the paper."
    print("\n" + summary)
    (RESULTS / "claims_report.md").write_text(
        "# Reproduced counts\n\n" + summary + "\n\n" + "\n".join(lines) + "\n",
        encoding="utf-8")
    print(f"Report written to {(RESULTS / 'claims_report.md').relative_to(ROOT)}")
    sys.exit(1 if fails else 0)


if __name__ == "__main__":
    main()
