"""
generate_cuesheet.py
Generates a realistic BMI cue sheet Excel file with intentionally missing/incomplete data.
Run once: python generate_cuesheet.py
"""

from openpyxl import Workbook
from openpyxl.styles import (
    PatternFill, Font, Alignment, Border, Side, GradientFill
)
from openpyxl.utils import get_column_letter

OUTPUT_FILE = "BMI_Cuesheet_Demo.xlsx"

# ── Colour palette ─────────────────────────────────────────────────────────────
PURPLE_DARK  = "1C0B40"
PURPLE_MID   = "2D1066"
PURPLE_LIGHT = "4A2882"
PURPLE_PALE  = "EDE8F8"
GOLD         = "C9A227"
GOLD_LIGHT   = "FFF8E0"
WHITE        = "FFFFFF"
LIGHT_GREY   = "F9F7FF"
MED_GREY     = "DDD5F5"
YELLOW       = "FFF8E0"   # missing-data highlight
ORANGE       = "EDE8F8"   # partial-data highlight

def fill(hex_color):
    return PatternFill(fill_type="solid", fgColor=hex_color)

def border(style="thin"):
    s = Side(style=style)
    return Border(left=s, right=s, top=s, bottom=s)

def font(bold=False, color=WHITE, size=11):
    return Font(bold=bold, color=color, size=size, name="Calibri")


# ── Cue data ───────────────────────────────────────────────────────────────────
# Exactly two exception rows:
#   CQ013 – Title + ISWC present, Composer + Publisher missing  → agent scores 100%
#   CQ014 – All metadata missing                                → agent scores <30%
CUES = [
    # (Cue#, Title, Composer(s), Publisher(s), ISWC, Usage, Timing, Notes)
    ("CQ001", "Midnight in Manhattan",  "James Caldwell",    "Stellar Music Publishing",  "T-123.456.789-0", "BG", "0:45", "Complete entry"),
    ("CQ002", "Falling Stars",          "Maria Rodriguez",   "Moonbeam Songs LLC",        "T-234.567.890-1", "FG", "2:15", "Complete entry"),
    ("CQ003", "Rhythm of the Rain",     "David Kim",         "Pacific Coast Music",       "T-345.678.901-2", "BG", "0:30", "Complete entry"),
    ("CQ004", "Blue Morning",           "Sarah Mitchell",    "Daybreak Publishing",       "T-456.789.012-3", "BG", "0:55", "Complete entry"),
    ("CQ005", "Last Dance Tonight",     "Tony Bianchi",      "La Bella Music Group",      "T-567.890.123-4", "FG", "3:22", "Complete entry"),
    ("CQ006", "City Lights",            "Emma Chen",         "Horizon Songs",             "T-678.901.234-5", "BG", "0:48", "Complete entry"),
    ("CQ007", "Running Free",           "Marcus Williams",   "Freebird Publishing",       "T-456.123.789-0", "BG", "1:15", "Complete entry"),
    ("CQ008", "Ocean Drive",            "Lisa Fernandez",    "Pacific Shores Music",      "T-789.012.345-6", "FG", "2:48", "Complete entry"),
    ("CQ009", "Haunted Hours",          "Robert Nakamura",   "Night Owl Music",           "T-012.890.567-3", "BG", "1:30", "Complete entry"),
    ("CQ010", "Golden Days",            "Priya Sharma",      "Lotus Publishing",          "T-012.345.678-9", "TH", "1:00", "Complete entry"),
    ("CQ011", "Neon City",              "Alex Torres",       "Urban Pulse Music",         "T-123.890.456-7", "BG", "0:35", "Complete entry"),
    ("CQ012", "Westside Theme",         "James Caldwell",    "Stellar Music Publishing",  "T-890.123.456-7", "TH", "1:30", "Show theme – complete entry"),
    # ── EXCEPTION 1: Title + ISWC submitted; Composer & Publisher omitted ──────
    # Agent expected confidence: 100%  (exact title + definitive ISWC match)
    ("CQ013", "Sweet Surrender",        "",                  "",                          "T-901.234.567-8", "FG", "4:10", "⚠ Missing: composer, publisher — title & ISWC uniquely identify the work"),
    # ── EXCEPTION 2: No metadata at all — completely unidentified cue ──────────
    # Agent expected confidence: <30%  (nothing to match against)
    ("CQ014", "",                       "",                  "",                          "",                "BG", "0:20", "⚠ Unknown cue — no metadata submitted by production company"),
]

HEADERS = ["Cue #", "Title", "Composer(s)", "Publisher(s)", "ISWC", "Usage", "Timing", "Notes"]
COL_WIDTHS = [9, 28, 24, 28, 20, 9, 9, 44]


def is_exception(row):
    """Return True if the row has any missing data fields (cols 1-4)."""
    title, composer, publisher, iswc = row[1], row[2], row[3], row[4]
    return any(v.strip() in ("", "???") for v in [title, composer, publisher, iswc])


def build_workbook():
    wb = Workbook()
    ws = wb.active
    ws.title = "Cue Sheet"

    # ── Set column widths ──────────────────────────────────────────────────────
    for i, w in enumerate(COL_WIDTHS, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w

    # ── Row 1: BMI Banner ──────────────────────────────────────────────────────
    ws.merge_cells("A1:H1")
    c = ws["A1"]
    c.value = "BMI  ·  BROADCAST MUSIC, INC."
    c.fill = fill(PURPLE_DARK)
    c.font = Font(bold=True, color=WHITE, size=16, name="Calibri")
    c.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 36

    # ── Row 2: Sub-banner ─────────────────────────────────────────────────────
    ws.merge_cells("A2:H2")
    c = ws["A2"]
    c.value = "MUSIC CUE SHEET  |  Performing Rights Administration"
    c.fill = fill(PURPLE_MID)
    c.font = Font(bold=False, color=WHITE, size=11, name="Calibri")
    c.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[2].height = 22

    # ── Rows 3-9: Production metadata ─────────────────────────────────────────
    meta = [
        ("Show Title:",          "Westside Chronicles"),
        ("Episode:",             "S05E03 – \"The Last Goodbye\""),
        ("Network / Platform:",  "Apex Entertainment Network"),
        ("Air Date:",            "March 15, 2026"),
        ("Total Running Time:",  "42:30"),
        ("Production Company:",  "Apex Studios LLC"),
        ("Submitted By:",        "M. Torres  |  music@apexstudios.com"),
    ]
    label_font = Font(bold=True, color=PURPLE_MID, size=10, name="Calibri")
    value_font = Font(bold=False, color="212121", size=10, name="Calibri")

    for row_idx, (label, value) in enumerate(meta, start=3):
        ws.row_dimensions[row_idx].height = 18
        lc = ws.cell(row=row_idx, column=1, value=label)
        lc.font = label_font
        lc.fill = fill(LIGHT_GREY)
        lc.alignment = Alignment(horizontal="right", vertical="center")

        ws.merge_cells(f"B{row_idx}:H{row_idx}")
        vc = ws.cell(row=row_idx, column=2, value=value)
        vc.font = value_font
        vc.fill = fill(WHITE)
        vc.alignment = Alignment(horizontal="left", vertical="center")

    # ── Row 10: Spacer ─────────────────────────────────────────────────────────
    ws.row_dimensions[10].height = 8

    # ── Row 11: Column headers ─────────────────────────────────────────────────
    for col_idx, header in enumerate(HEADERS, start=1):
        c = ws.cell(row=11, column=col_idx, value=header)
        c.fill = fill(PURPLE_LIGHT)
        c.font = Font(bold=True, color=WHITE, size=10, name="Calibri")
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = border()
    ws.row_dimensions[11].height = 22

    # ── Rows 12-26: Cue data ───────────────────────────────────────────────────
    usage_labels = {"BG": "Background", "FG": "Foreground", "TH": "Theme", "VI": "Visual Vocal"}

    for row_offset, cue in enumerate(CUES):
        r = 12 + row_offset
        ws.row_dimensions[r].height = 20
        exception = is_exception(cue)
        row_bg = LIGHT_GREY if row_offset % 2 == 0 else WHITE

        for col_idx, value in enumerate(cue, start=1):
            c = ws.cell(row=r, column=col_idx, value=value)
            c.border = border()
            c.alignment = Alignment(horizontal="center" if col_idx in (1, 6, 7) else "left",
                                    vertical="center", wrap_text=True)
            c.font = Font(color="212121", size=10, name="Calibri")

            # Expand usage code to label
            if col_idx == 6:
                c.value = usage_labels.get(value, value)

            # Highlight missing cells
            if col_idx in (2, 3, 4, 5) and str(value).strip() in ("", "???"):
                c.fill = fill(GOLD_LIGHT)
                c.value = "— MISSING —"
                c.font = Font(color="7C4DBC", size=10, italic=True, name="Calibri")
            else:
                c.fill = fill(row_bg)

        # Notes column (8) — purple tint bg if exception
        notes_cell = ws.cell(row=r, column=8)
        if exception:
            notes_cell.fill = fill(PURPLE_PALE)
            notes_cell.font = Font(color=PURPLE_LIGHT, size=9, italic=True, name="Calibri")
        else:
            notes_cell.font = Font(color="388E3C", size=9, name="Calibri")

    # ── Footer ────────────────────────────────────────────────────────────────
    footer_row = 12 + len(CUES) + 1
    ws.merge_cells(f"A{footer_row}:H{footer_row}")
    fc = ws.cell(row=footer_row, column=1,
                 value="CONFIDENTIAL – For BMI Rights Administration Use Only  |  © 2026 Broadcast Music, Inc.")
    fc.fill = fill(PURPLE_DARK)
    fc.font = Font(bold=False, color=WHITE, size=9, name="Calibri")
    fc.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[footer_row].height = 18

    # ── Freeze panes below header ──────────────────────────────────────────────
    ws.freeze_panes = "A12"

    return wb


if __name__ == "__main__":
    wb = build_workbook()
    wb.save(OUTPUT_FILE)
    exceptions = sum(1 for c in CUES if is_exception(c))
    print(f"✓ Generated '{OUTPUT_FILE}'")
    print(f"  {len(CUES)} cues total  |  {exceptions} flagged as exceptions")
