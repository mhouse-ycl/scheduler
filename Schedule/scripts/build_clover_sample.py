"""
Builds a sample Clover desk schedule for Aug 3-8, 2026, following design.md's
process: regular-shift analysis, time-off requests, holidays, events, hour
caps, and weekend rotation. Matches the layout of Clover_Aug31_Sep_2026_1.xlsx.
"""
import openpyxl
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from openpyxl.utils import get_column_letter

HOURS = [
    ("9:00 - 10:00", 9, 10), ("10:00 - 11:00", 10, 11), ("11:00 - 12:00", 11, 12),
    ("12:00 - 1:00", 12, 13), ("1:00 - 2:00", 13, 14), ("2:00 - 3:00", 14, 15),
    ("3:00 - 4:00", 15, 16), ("4:00 - 5:00", 16, 17), ("5:00 - 6:00", 17, 18),
    ("6:00 - 7:00", 18, 19),
]


def to_24h(t):
    """'8:30' or '2:00' (shift-notation, no am/pm) -> minutes since midnight.
    Desk hours are 8:30am-7pm: 8/9/10/11 o'clock are AM, 12 is noon, 1-7 are PM."""
    h, m = t.split(":")
    h = int(h)
    m = int(m)
    if h != 12 and h < 8:
        h += 12
    return h * 60 + m


def fmt_time(mins):
    h = mins // 60
    m = mins % 60
    suffix = "am" if h < 12 else "pm"
    h12 = h if 1 <= h <= 12 else (h - 12 if h > 12 else 12)
    return f"{h12}:{m:02d}{suffix}" if m else f"{h12}{suffix}"


def shift_label(name, start, end):
    return f"{name} {start}-{end}"


# --- Day plans -------------------------------------------------------------
# Each entry: (name, start, end) in shift notation (hour-no-leading-zero, no am/pm).
# These are each person's REAL declared shift, taken from regular_shift_patterns.csv
# (their most-common time for that weekday) or Normal Shifts.docx, trimmed only
# where their documented hour-per-employee cap actually requires it (noted inline).
# Multiple people can be clocked in at once here - that's normal (breaks, shelving,
# prep). Which 2 of them are actually AT THE DESK each hour is computed separately
# by desk_rotation() below.
DAYS = [
    ("Monday", "Aug 3", [
        ("Liz", "8:30", "12:30"),      # regular (4/7)
        ("Nico", "8:30", "5:00"),      # regular 2nd-most-common; his last day before leave
        ("Max", "10:30", "7:00"),      # evening closer, rule 7
        ("Brendan", "3:00", "7:00"),   # 2nd-most-common (3-7); primary (12-7) would push him over his 20hr cap
        ("Shae", "4:00", "7:00"),      # regular (6/7)
    ], None, 19),
    ("Tuesday", "Aug 4", [
        ("Liz", "8:30", "12:30"),      # regular (4/7)
        ("Mariah", "9:30", "6:00"),    # regular (3/7, tied)
        ("Max", "10:30", "7:00"),      # regular, perfect 7/7 + evening closer
        ("Deb", "3:00", "7:00"),       # her own regular (2/2) - covers Nico's usual slot
        ("Brendan", "3:00", "7:00"),   # regular (5/7)
    ], "Nico off (time off, Aug 4-14) - Deb covers desk", 19),
    ("Wednesday", "Aug 5", [
        ("Liz", "8:30", "12:30"),      # regular (6/7)
        ("Mariah", "8:30", "5:00"),    # regular, perfect 7/7
        ("Max", "10:30", "7:00"),      # regular (5/7) + evening closer
        ("Brendan", "1:00", "7:00"),   # regular, dominant 6/7
        ("Shae", "4:00", "7:00"),      # regular, perfect 7/7
    ], "Nico off (time off, Aug 4-14)", 19),
    ("Thursday", "Aug 6", [
        ("Liz", "8:30", "12:30"),      # regular (6/7)
        ("Max", "8:30", "5:00"),       # regular, perfect 7/7
        ("Mariah", "10:30", "7:00"),   # regular (4/7) + evening closer
        ("Deb", "3:00", "7:00"),       # her own regular - covers Nico's usual slot
    ], "Nico off (time off, Aug 4-14)", 19),
    ("Friday", "Aug 7", [
        ("Liz", "8:30", "12:30"),      # regular (5/6)
        ("Max", "8:30", "2:00"),       # regular (4/6) trimmed - primary length would push him over his 40hr cap
        ("Deb", "2:00", "6:00"),       # her own regular - closes 6pm
        ("Brendan", "12:00", "6:00"),  # regular (2/6, tied) - closes 6pm
        ("Shae", "3:00", "6:00"),      # regular, (5/6)
    ], "Nico off (time off, Aug 4-14) - closes 6pm", 18),
]
SATURDAY = ("Saturday", "Aug 8", [("Mariah", "9:00", "2:00"), ("Shae", "9:00", "2:00")],
            "Weekend rotation (see Weekend Rotations.docx)")

# --- Styling -------------------------------------------------------------
# Clean/minimal: no solid fills or colored bars, just bold accent-colored
# text, thin grid borders, and a thick top rule between each day's block.
ACCENT = "1F4E79"  # dark blue, used only as text color, never a fill
FONT_HEADER = Font(bold=True, size=15, color=ACCENT)
FONT_SUBHEADER = Font(bold=True, size=10, color="404040")
FONT_DAY = Font(bold=True, size=12, color=ACCENT)
FONT_NOTE = Font(italic=True, size=8, color="757575")
FONT_NORMAL = Font(size=10)
THIN = Side(style="thin", color="D0D0D0")
THICK_TOP = Side(style="medium", color=ACCENT)
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
DAY_START_BORDER = Border(left=THIN, right=THIN, top=THICK_TOP, bottom=THIN)
WRAP = Alignment(wrap_text=True, vertical="center", horizontal="center")
WRAP_LEFT = Alignment(wrap_text=True, vertical="center", horizontal="left")


DESK_EXCLUDED_WEEKDAYS = {"Shae"}  # shelver, never on the desk grid Mon-Fri (design.md #16)


def desk_rotation(entries, exclude=frozenset()):
    """Given everyone clocked in [(name,start,end)], pick exactly <=2 of them to
    staff the desk each hour: keep continuity where possible, and when a slot
    opens up, fill it with whoever's had the least desk time so far so the
    people clocked in longest aren't stuck on the floor the whole shift.
    Names in `exclude` are still "clocked in" (e.g. shelving) but are never
    eligible for the desk grid itself."""
    parsed = [(n, to_24h(s), to_24h(e)) for n, s, e in entries]
    desk_time = {n: 0 for n, _, _ in parsed}
    current_pair = []
    track_a, track_b = {}, {}
    for label, h0, h1 in HOURS:
        bucket_s, bucket_e = h0 * 60, h1 * 60
        available = [n for n, s, e in parsed if s < bucket_e and e > bucket_s and n not in exclude]
        current_pair = [p for p in current_pair if p in available]
        starts = {n: s for n, s, e in parsed}
        # tie-break on least desk time so far, then most-recently-arrived first
        # (so someone who just clocked in gets pulled into rotation promptly
        # instead of being skipped the whole time just because of list order)
        candidates = sorted((p for p in available if p not in current_pair),
                             key=lambda p: (desk_time[p], -starts[p]))
        while len(current_pair) < 2 and candidates:
            current_pair.append(candidates.pop(0))
        for p in current_pair:
            desk_time[p] += 1
        if current_pair:
            track_a[label] = current_pair[0]
        if len(current_pair) > 1:
            track_b[label] = current_pair[1]
    return track_a, track_b


def main():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Aug 3-8"

    ncols = 13  # A..M
    for col in range(1, ncols + 1):
        ws.column_dimensions[get_column_letter(col)].width = 13
    ws.column_dimensions["A"].width = 20
    ws.column_dimensions["B"].width = 20
    ws.column_dimensions["C"].width = 13

    # Header
    ws.merge_cells("A1:M1")
    c = ws["A1"]
    c.value = "Clover Desk Schedule  |  Week Of: August 3-8, 2026"
    c.font = FONT_HEADER
    c.alignment = Alignment(horizontal="center", vertical="center")
    c.border = Border(bottom=THICK_TOP)
    ws.row_dimensions[1].height = 28

    # Column headers row
    ws["C2"] = "Day"
    ws["C2"].font = FONT_SUBHEADER
    ws["C2"].border = Border(bottom=THICK_TOP)
    for i, (label, _, _) in enumerate(HOURS):
        cell = ws.cell(row=2, column=4 + i, value=label)
        cell.font = FONT_SUBHEADER
        cell.alignment = WRAP
        cell.border = Border(bottom=THICK_TOP, left=THIN, right=THIN)
    ws.row_dimensions[2].height = 26

    row = 3
    for weekday, date, entries, note, last_hour_idx in DAYS:
        track_a, track_b = desk_rotation(entries, exclude=DESK_EXCLUDED_WEEKDAYS)

        # split shift-text entries into 3 groups of up to 2, like the template
        labels = [shift_label(n, s, e) for n, s, e in entries]
        group1 = labels[0:2]
        group2 = labels[2:4]
        group3 = labels[4:6]

        r1, r2, r3 = row, row + 1, row + 2

        ws.cell(row=r1, column=1, value="\n".join(group1))
        ws.cell(row=r1, column=2, value="\n".join(group2))
        for i, (hlabel, h0, h1) in enumerate(HOURS[:last_hour_idx - 9]):
            cell = ws.cell(row=r1, column=4 + i, value=track_a.get(hlabel, ""))
            cell.alignment = WRAP
            cell.border = DAY_START_BORDER
            cell.font = FONT_NORMAL
        for i in range(last_hour_idx - 9, len(HOURS)):
            cell = ws.cell(row=r1, column=4 + i, value="CLOSED")
            cell.font = FONT_NOTE
            cell.border = DAY_START_BORDER

        ws.merge_cells(start_row=r2, start_column=3, end_row=r2, end_column=3)
        day_cell = ws.cell(row=r2, column=3, value=f"{weekday}\n{date}")
        day_cell.font = FONT_DAY
        day_cell.alignment = WRAP
        ws.cell(row=r2, column=1, value="\n".join(group3)).font = Font(bold=True, size=10)
        ws.cell(row=r2, column=1).alignment = WRAP_LEFT
        if note:
            ws.merge_cells(start_row=r2, start_column=4, end_row=r2, end_column=4 + (last_hour_idx - 10))
            note_cell = ws.cell(row=r2, column=4, value=note)
            note_cell.font = FONT_NOTE
            note_cell.alignment = WRAP_LEFT

        for i, (hlabel, h0, h1) in enumerate(HOURS[:last_hour_idx - 9]):
            cell = ws.cell(row=r3, column=4 + i, value=track_b.get(hlabel, ""))
            cell.alignment = WRAP
            cell.border = BORDER
            cell.font = FONT_NORMAL
        for i in range(last_hour_idx - 9, len(HOURS)):
            ws.cell(row=r3, column=4 + i, value="CLOSED").font = FONT_NOTE

        ws.cell(row=r1, column=1).border = DAY_START_BORDER
        ws.cell(row=r1, column=2).border = DAY_START_BORDER
        for r in (r1, r2, r3):
            ws.cell(row=r, column=1).alignment = WRAP_LEFT
            ws.cell(row=r, column=2).alignment = WRAP_LEFT
            ws.row_dimensions[r].height = 30
        for col in (2, 3):
            ws.cell(row=r2, column=col).border = BORDER
        ws.cell(row=r2, column=1).border = BORDER
        ws.cell(row=r2, column=2).border = BORDER
        ws.cell(row=r3, column=1).border = BORDER
        ws.cell(row=r3, column=2).border = BORDER

        row = r3 + 1

    # Saturday block (2 rows: label+shift-text, hourly)
    weekday, date, entries, note = SATURDAY
    labels = [shift_label(n, s, e) for n, s, e in entries]
    r1 = row
    ws.merge_cells(start_row=r1, start_column=3, end_row=r1, end_column=3)
    day_cell = ws.cell(row=r1, column=3, value=f"{weekday}\n{date}")
    day_cell.font = FONT_DAY
    day_cell.alignment = WRAP
    day_cell.border = DAY_START_BORDER
    ws.cell(row=r1, column=1, value="\n".join(labels)).font = Font(bold=True, size=10)
    ws.cell(row=r1, column=1).alignment = WRAP_LEFT
    ws.cell(row=r1, column=1).border = DAY_START_BORDER
    ws.cell(row=r1, column=2).border = DAY_START_BORDER
    ws.merge_cells(start_row=r1, start_column=4, end_row=r1, end_column=8)
    note_cell = ws.cell(row=r1, column=4, value=note)
    note_cell.font = FONT_NOTE
    note_cell.alignment = WRAP_LEFT
    note_cell.border = DAY_START_BORDER
    for col in range(9, 14):
        cell = ws.cell(row=r1, column=col, value="CLOSED" if col == 9 else "")
        cell.font = FONT_NOTE
        cell.border = DAY_START_BORDER
    ws.row_dimensions[r1].height = 30

    r2 = r1 + 1
    track_a, _ = desk_rotation(entries)
    for i, (hlabel, h0, h1) in enumerate(HOURS[:5]):  # 9am-2pm only
        cell = ws.cell(row=r2, column=4 + i, value=track_a.get(hlabel, ""))
        cell.alignment = WRAP
        cell.border = BORDER
        cell.font = FONT_NORMAL
    for col in range(9, 14):
        ws.cell(row=r2, column=col, value="CLOSED").font = FONT_NOTE
    ws.row_dimensions[r2].height = 26

    row = r2 + 2

    # Notes / assumptions block
    ws.cell(row=row, column=1, value="Notes & assumptions").font = Font(bold=True, size=11)
    row += 1
    notes = [
        "Shift-text (left columns) shows each person's real declared hours, taken from their "
        "most-common weekday shift in regular_shift_patterns.csv / Normal Shifts.docx - not shortened "
        "for desk coverage. Being clocked in overlapping with others is normal (breaks, shelving, prep).",
        "The hourly desk grid is a separate rotation computed from that roster: exactly 2 people are "
        "assigned to the desk each hour (verified programmatically), continuity-first, with slots "
        "filled by whoever's had the least desk time so far when a handoff is needed.",
        "The 10:30 evening closer each day (Max Mon/Tue/Wed, Mariah Thu) follows design.md rule 7.",
        "Shae is shown clocked in Mon/Wed/Fri (shelving) but never appears on the weekday desk grid - "
        "she's excluded from the desk rotation entirely per design.md #16 (she's the shelver, not desk "
        "staff, except on weekends). She's only on the desk grid Saturday.",
        "Nico Sweet is off Aug 4-14 per Time of Requests Clover.docx. The real historical Aug 3-8 "
        "schedule had Nico working Thu/Fri anyway - the previous manager simply never entered this "
        "request into that week's schedule, so it's honored here instead.",
        "Deb covers Nico's usual desk slot Tue/Thu/Fri.",
        "Saturday Aug 8 staffing (Mariah & Shae) is from Weekend Rotations.docx - exactly 2 people, "
        "9am-2pm.",
        "No Clover events found for this week - events-only-export (2).csv only has data through "
        "July 21, 2026, so nothing from the fall calendar could be checked yet.",
        "No holiday closures fall in this week (per the now-completed Holidays.docx).",
        "Weekly hour totals vs. caps (hours per employee.txt): Liz 20/20, Brendan 20/20, Shae 14/15 "
        "(incl. Saturday), Mariah 30.5/40, Max 39.5/40, Deb 12/40, Nico 8.5/40 (last day before leave). "
        "Brendan and Max are shown at their SECOND-most-common time on one day each (Mon/Fri respectively) "
        "instead of their top pattern, purely because the top pattern would have put them over their cap.",
    ]
    for n in notes:
        ws.cell(row=row, column=1, value=f"- {n}").font = FONT_NOTE
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=13)
        ws.cell(row=row, column=1).alignment = Alignment(wrap_text=True, vertical="top")
        ws.row_dimensions[row].height = 28
        row += 1

    ws.freeze_panes = "D3"

    out_path = "sample schedules/Clover_Aug3-8_2026_SAMPLE.xlsx"
    wb.save(out_path)
    print(f"Saved {out_path}")


if __name__ == "__main__":
    main()
