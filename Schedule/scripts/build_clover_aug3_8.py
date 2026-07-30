"""
Builds the real Clover desk schedule for Aug 3-8, 2026, following design.md's
process, sourced from the current (files/ folder, updated Jul 30 2026) copies of
Normal Shifts.docx, Weekend Rotations.docx, Time of Requests Clover.docx,
Holidays.docx, hours per employee.txt, and operating hours.txt.

Decisions confirmed with the manager while building this week:
- Mariah is OFF Monday (per "Time off for Weekend Rotation" table - she's on
  the Aug 8 Saturday rotation), overriding the "Normal Shift (With a Weekend
  Rotation)" table's unchanged 10:30-7 entry for her.
- Max's ~8.5h open-to-close shifts include an unpaid 30-min lunch like most
  full-day staff, so his actual worked total is 8h/day x5 = 40h, exactly his
  cap (not 42.5h as a literal reading of the clock-span implies).
- Deb is on medical leave and does not work this week at all (previously she
  filled Nico's absence; that fallback no longer exists).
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
    h, m = t.split(":")
    h = int(h)
    m = int(m)
    if h != 12 and h < 8:
        h += 12
    return h * 60 + m


def shift_label(name, start, end):
    return f"{name} {start}-{end}"


# --- Day plans -------------------------------------------------------------
# Sourced directly from files/Normal Shifts.docx's "Normal Shifts (Without a
# Weekend Rotation)" table, with Nico limited to Monday only (time off Aug
# 4-14 per Time of Requests Clover.docx) and Mariah OFF Monday (weekend
# rotation day-off, confirmed with manager). Deb does not appear - medical
# leave. Shae is clocked in but excluded from the desk grid Mon-Fri except
# the Monday 5-7pm emergency (design.md #16).
DAYS = [
    ("Monday", "Aug 3", [
        ("Liz", "8:30", "12:30"),
        ("Nico", "8:30", "5:00"),      # last day before Aug 4-14 leave
        ("Max", "8:30", "5:00"),
        ("Brendan", "3:00", "7:00"),
        ("Shae", "4:00", "7:00"),      # shelving 4-5, desk emergency 5-7 (see note)
    ], "Mariah off (weekend-rotation day off, Aug 8 Saturday). Nico's last day before time off (Aug 4-14).", 19),
    ("Tuesday", "Aug 4", [
        ("Liz", "8:30", "12:30"),
        ("Mariah", "8:30", "5:00"),
        ("Max", "10:30", "7:00"),
        ("Brendan", "3:00", "7:00"),
    ], "Nico off (time off, Aug 4-14). Deb does not work (medical leave).", 19),
    ("Wednesday", "Aug 5", [
        ("Liz", "8:30", "12:30"),
        ("Mariah", "8:30", "5:00"),
        ("Max", "10:30", "7:00"),
        ("Brendan", "3:00", "7:00"),
        ("Shae", "4:00", "7:00"),
    ], "Nico off (time off, Aug 4-14).", 19),
    ("Thursday", "Aug 6", [
        ("Liz", "8:30", "12:30"),
        ("Max", "8:30", "5:00"),
        ("Mariah", "10:30", "7:00"),
        ("Brendan", "3:00", "7:00"),
    ], "Nico off (time off, Aug 4-14).", 19),
    ("Friday", "Aug 7", [
        ("Liz", "8:30", "12:30"),
        ("Mariah", "8:30", "5:00"),
        ("Max", "9:30", "6:00"),
        ("Brendan", "2:00", "6:00"),
        ("Shae", "3:00", "6:00"),
    ], "Nico off (time off, Aug 4-14). Branch closes 6pm Fridays.", 18),
]
SATURDAY = ("Saturday", "Aug 8", [("Mariah", "9:00", "2:00"), ("Shae", "9:00", "2:00")],
            "Weekend rotation (Weekend Rotations.docx: Aug 8 - Mariah and Shae).")

# --- Styling -------------------------------------------------------------
ACCENT = "1F4E79"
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


def desk_rotation(entries, exclude=frozenset(), emergency_fill=None):
    """Pick exactly <=2 people to staff the desk each hour: keep continuity
    where possible, and when a slot opens up, fill it with whoever's had the
    least desk time so far (ties broken by declared order in `entries`, not
    raw clock-in time - two people both available since the bucket's start
    must tie, even if one's clock-in minute is later than the other's within
    that same hour). Names in `exclude` are still "clocked in" but not
    eligible for the desk grid. `emergency_fill` is an optional {hour_label: name}
    override applied after the fact for hours where nobody else is available
    (design.md #16's documented emergency exception for Shae)."""
    parsed = [(n, to_24h(s), to_24h(e)) for n, s, e in entries]
    order_index = {n: i for i, (n, _, _) in enumerate(parsed)}
    desk_time = {n: 0 for n, _, _ in parsed}
    current_pair = []
    track_a, track_b = {}, {}
    for label, h0, h1 in HOURS:
        bucket_s, bucket_e = h0 * 60, h1 * 60
        available = [n for n, s, e in parsed if s < bucket_e and e > bucket_s and n not in exclude]
        current_pair = [p for p in current_pair if p in available]
        candidates = sorted((p for p in available if p not in current_pair),
                             key=lambda p: (desk_time[p], order_index[p]))
        while len(current_pair) < 2 and candidates:
            current_pair.append(candidates.pop(0))
        for p in current_pair:
            desk_time[p] += 1
        if current_pair:
            track_a[label] = current_pair[0]
        if len(current_pair) > 1:
            track_b[label] = current_pair[1]
    if emergency_fill:
        for label, name in emergency_fill.items():
            if label not in track_b:
                track_b[label] = name
    return track_a, track_b


def main():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Aug 3-8"

    ncols = 13
    for col in range(1, ncols + 1):
        ws.column_dimensions[get_column_letter(col)].width = 13
    ws.column_dimensions["A"].width = 20
    ws.column_dimensions["B"].width = 20
    ws.column_dimensions["C"].width = 13

    ws.merge_cells("A1:M1")
    c = ws["A1"]
    c.value = "Clover Desk Schedule  |  Week Of: August 3-8, 2026"
    c.font = FONT_HEADER
    c.alignment = Alignment(horizontal="center", vertical="center")
    c.border = Border(bottom=THICK_TOP)
    ws.row_dimensions[1].height = 28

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
        emergency = {"5:00 - 6:00": "Shae", "6:00 - 7:00": "Shae"} if weekday == "Monday" else None
        track_a, track_b = desk_rotation(entries, exclude=DESK_EXCLUDED_WEEKDAYS, emergency_fill=emergency)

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
            if weekday == "Monday" and hlabel in ("5:00 - 6:00", "6:00 - 7:00"):
                cell.font = Font(size=10, italic=True, color="B85C00")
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

    # Saturday block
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
    for i, (hlabel, h0, h1) in enumerate(HOURS[:5]):
        cell = ws.cell(row=r2, column=4 + i, value=track_a.get(hlabel, ""))
        cell.alignment = WRAP
        cell.border = BORDER
        cell.font = FONT_NORMAL
    for col in range(9, 14):
        ws.cell(row=r2, column=col, value="CLOSED").font = FONT_NOTE
    ws.row_dimensions[r2].height = 26

    row = r2 + 2

    ws.cell(row=row, column=1, value="Notes & assumptions").font = Font(bold=True, size=11)
    row += 1
    notes = [
        "Built from the current (Jul 30, 2026) versions of Normal Shifts.docx, Weekend Rotations.docx, "
        "Time of Requests Clover.docx, and Holidays.docx in the files/ folder - this is the first week "
        "built against the newly-completed Normal Shifts grid (previously only Monday was filled in for "
        "most staff).",
        "Mariah is OFF Monday: she's on the Aug 8 Saturday rotation, and 'Time off for Weekend Rotation' "
        "says she gets Monday off for it (this overrides the 'Normal Shift With a Weekend Rotation' "
        "table, which still showed her working 10:30-7 Monday - confirmed with manager which to follow).",
        "Max's shift totals (8:30-5, 10:30-7, etc. = 8.5h span) are logged as 8h actual worked/day "
        "(30-min unpaid lunch, same as other full-day staff) - 40h for the week, exactly at his cap. "
        "Friday defaulted to the earlier of his two documented options (9:30-6, matching the branch's "
        "6pm Friday close) since no evening 'DND' program is in the events export for this week.",
        "Deb does not appear this week - she's on medical leave. She previously covered Nico's absence, "
        "but Tue-Fri desk coverage stays at 2 people every hour without her (Liz/Mariah/Max/Brendan cover "
        "it), so no replacement was needed for that.",
        "Nico works only Monday (his last day before Aug 4-14 time off, per Time of Requests Clover.docx). "
        "His Monday shift is 'program dependent' per Normal Shifts.docx, but the events export has no "
        "Clover program data past July 21, 2026, so his standard 8:30-5 was used.",
        "MONDAY 5-7pm has only Brendan clocked in for the desk (Mariah off, Nico/Max end at 5, Shae "
        "normally excluded weekdays) - shown in orange. Per design.md #16's emergency exception, Shae "
        "(already clocked in 4-7 for shelving) was placed on the desk for those two hours instead of "
        "shelving. This adds no extra hours for her - it's a reassignment of time she's already clocked in.",
        "Shae's Saturday rotation (Aug 8) would nominally warrant +3h added elsewhere per design.md 6.1's "
        "'8-hour equivalent day' rule for part-time staff, but adding it would push her to 17h against "
        "her 15h cap - the cap takes precedence, so it was not applied. Her week totals 14h (9 weekday + "
        "5 Saturday). Flagging for manager review in case the +3h is meant to be approved separately.",
        "No Clover events fall in this week - the events export only has data through July 21, 2026.",
        "No holiday closures fall in this week.",
        "Weekly hour totals vs. caps: Liz 20/20, Brendan 20/20, Max 40/40, Mariah 37/40, Shae 14/15, "
        "Nico 8/40 (last day before leave). Deb: not scheduled (medical leave).",
    ]
    for n in notes:
        ws.cell(row=row, column=1, value=f"- {n}").font = FONT_NOTE
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=13)
        ws.cell(row=row, column=1).alignment = Alignment(wrap_text=True, vertical="top")
        ws.row_dimensions[row].height = 30
        row += 1

    ws.freeze_panes = "D3"

    out_path = "Clover_Aug3-8_2026.xlsx"
    wb.save(out_path)
    print(f"Saved {out_path}")


if __name__ == "__main__":
    main()
