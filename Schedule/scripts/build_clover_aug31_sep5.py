"""
Builds the real Clover desk schedule for Aug 31-Sept 5, 2026 ("first week of
September"), following design.md's process, sourced from reference documents/
(the manager's designated current source as of Aug 3, 2026).

Data notes:
- reference documents/Normal Shifts.docx was just updated with Martin's row
  (Mon: not on desk, Tue: work from home, Wed-Fri: 8:30-4:30) but still has
  the older, incomplete weekday grid for Brendan/Mariah/Max/Nico (only Monday
  filled in) - missing the fuller Tue-Fri data that files/Normal Shifts.docx
  has (used for the Aug 3-8 week). Merged here: fuller weekday data for
  existing staff + Martin's new row, rather than losing either.
- No staff have approved time off this week (Nico's Sept 7-15 and Mariah's
  Sept 28-Oct 6 requests both start after this week ends).
- Saturday Sept 5 is a Labor Day closure (Holidays.docx: "Labor Day: Saturday,
  September 5, 2026 - Monday, September 7, 2026") - the library is closed, so
  the Weekend Rotations.docx "Sept 5 - Brendan and Shae" entry is moot.
- No Clover events fall in this window (events export only has data through
  July 21, 2026).
- UPDATED Aug 5: design.md #32 was edited to add Deb's actual availability
  ("in no earlier than 12:00 noon", "most nights", sample "12:30-4:30",
  max 1hr at the desk at a time, must leave by 2:30pm on Sept 1 specifically).
  This supersedes the earlier "assumed still on medical leave" placeholder -
  Deb is now scheduled Mon-Fri, 12:30-4:30 (12:30-2:30 Tuesday only, per her
  2:30 leave constraint). Her own suggested 12:30 start happens to exactly
  fill the previously-unresolved 1-3pm/1-2pm midday gap (see ALGORITHM.md
  "Known, currently-unresolved structural limits" #1) where only 2 full-day
  people were ever clocked in - now a 3rd short-shift person is present there.
- Martin is NOT scheduled this week: design.md #24 says "never more than
  needed," and this week is fully staffed (6 people incl. Deb) with nobody on
  time off, so 2-person coverage is comfortably met without him. His
  documented availability (Wed-Fri 8:30-4:30, in-building) is preserved in
  this file's comments for whenever he IS needed.
- UPDATED Aug 6: design.md picked up #33-35 since this script was first
  built. All three are now implemented:
    #33 (Mariah's 1pm lunch) - she's hard-excluded from the desk during the
      "1:00 - 2:00" hour every day, via HOUR_EXCLUSIONS. Checked the roster:
      at least 2 other people are always clocked in during that hour on
      every day this week, so this doesn't create a coverage gap.
    #34 (never pair Nico + Brendan) - enforced via AVOID_PAIR in
      desk_rotation(). Checked the roster: every hour where both are clocked
      in simultaneously also has a third person available, so this is
      satisfiable with zero forced overrides this week (logged separately
      from the #23 emergency overrides if that ever changes on a future,
      thinner-staffed week).
    #35 (spread hours, ~4h not 5-6h, except Liz/Brendan) - DAILY_TARGET
      dropped from 5 to 4 for this build. This directly resolves the
      #29/#31 tension ALGORITHM.md already flagged for well-staffed weeks
      (#31's "prefer 5-6h" was judged to apply mainly to short-staffed weeks
      like Aug 3-8 - #35 now makes that explicit for a fully-staffed week
      like this one). Aug 3-8's script is untouched - it's short-staffed,
      where #31 still governs.
"""
from collections import defaultdict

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
# Sourced from files/Normal Shifts.docx's fuller "Normal Shifts (Without a
# Weekend Rotation)" table (Brendan/Mariah/Max/Nico all 5 days) - nobody has
# time off this week, so everyone works their full documented pattern.
DAYS = [
    ("Monday", "Aug 31", [
        ("Liz", "8:30", "12:30"),
        ("Nico", "8:30", "5:00"),      # * program-dependent Monday per doc; no event data available
        ("Max", "8:30", "5:00"),
        ("Mariah", "10:30", "7:00"),
        ("Brendan", "3:00", "7:00"),
        ("Shae", "4:00", "7:00"),
        ("Deb", "12:30", "4:30"),      # design.md #32: no earlier than noon, max 1hr/desk-block
    ], "Fully staffed - nobody on time off this week. Martin not scheduled (rule 24, not needed).", 19),
    ("Tuesday", "Sept 1", [
        ("Liz", "8:30", "12:30"),
        ("Max", "10:30", "7:00"),
        ("Mariah", "8:30", "5:00"),
        ("Nico", "8:30", "5:00"),
        ("Brendan", "3:00", "7:00"),
        ("Deb", "12:30", "2:30"),      # design.md #32: must leave by 2:30pm today specifically
    ], "Martin works from home Tuesdays (not on-site, not scheduled). Deb leaves at 2:30 today (design.md #32).", 19),
    ("Wednesday", "Sept 2", [
        ("Liz", "8:30", "12:30"),
        ("Mariah", "8:30", "5:00"),
        ("Nico", "10:30", "7:00"),
        ("Max", "10:30", "7:00"),
        ("Brendan", "3:00", "7:00"),
        ("Shae", "4:00", "7:00"),
        ("Deb", "12:30", "4:30"),
    ], "Martin in-building 8:30-4:30 but not scheduled - fully covered without him (rule 24).", 19),
    ("Thursday", "Sept 3", [
        ("Liz", "8:30", "12:30"),
        ("Nico", "10:30", "7:00"),
        ("Max", "8:30", "5:00"),
        ("Mariah", "10:30", "7:00"),
        ("Brendan", "3:00", "7:00"),
        ("Deb", "12:30", "4:30"),
    ], "Martin in-building 8:30-4:30 but not scheduled - fully covered without him (rule 24).", 19),
    ("Friday", "Sept 4", [
        ("Liz", "8:30", "12:30"),
        ("Max", "9:30", "6:00"),
        ("Mariah", "8:30", "5:00"),
        ("Nico", "8:30", "5:00"),
        ("Brendan", "2:00", "6:00"),
        ("Shae", "3:00", "6:00"),
        ("Deb", "12:30", "4:30"),
    ], "Branch closes 6pm Fridays. Martin not scheduled (rule 27: avoid late Fridays for him anyway).", 18),
]
SATURDAY_CLOSED = ("Saturday", "Sept 5", "CLOSED - Labor Day weekend (Holidays.docx: Sept 5-7)")

# --- Styling -------------------------------------------------------------
ACCENT = "1F4E79"
FONT_HEADER = Font(bold=True, size=15, color=ACCENT)
FONT_SUBHEADER = Font(bold=True, size=10, color="404040")
FONT_DAY = Font(bold=True, size=12, color=ACCENT)
FONT_NOTE = Font(italic=True, size=8, color="757575")
FONT_NORMAL = Font(size=10)
THIN = Side(style="thin", color="D0D0D0")
THICK_TOP = Side(style="thick", color=ACCENT)
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
DAY_START_BORDER = Border(left=THIN, right=THIN, top=THICK_TOP, bottom=THIN)
WRAP = Alignment(wrap_text=True, vertical="center", horizontal="center")
WRAP_LEFT = Alignment(wrap_text=True, vertical="center", horizontal="left")
SPACER_ROW_HEIGHT = 8


DESK_EXCLUDED_WEEKDAYS = {"Shae"}  # shelver, never on the desk grid Mon-Fri (design.md #16)
HOUR_EXCLUSIONS = {"1:00 - 2:00": {"Mariah"}}  # design.md #33: Mariah's lunch
AVOID_PAIR = {"Nico", "Brendan"}  # design.md #34: never schedule these two together

MAX_CONSECUTIVE = 2
DAILY_CAP = 6
DAILY_TARGET = 4  # design.md #35: spread to ~4h, not 5-6h, on a well-staffed week (was 5)
FULL_DAY_THRESHOLD_MIN = 4 * 60
MIN_DESK_HOURS = 2  # design.md #28: anyone with a shift that day works >=2 desk hours (except Shae)
BRENDAN_SOFT_CAP = 3  # design.md #30: give Brendan an hour off desk when possible (soft - see below)
DEB_CAP = 1  # design.md #32: no more than 1 hour at the desk at a time


def desk_rotation(entries, exclude=frozenset(), emergency_fill=None, hours=HOURS):
    """See ALGORITHM.md for the full write-up. Picks exactly <=2 people for
    the desk each hour: full-day staff (shift > FULL_DAY_THRESHOLD_MIN) are
    capped at MAX_CONSECUTIVE hours in a row (1-hour break to return);
    Brendan gets a softer BRENDAN_SOFT_CAP (design.md #30 - "an hour off when
    possible") using the same eligible/fallback machinery, so he's only kept
    past it if nobody else can fill the slot; other short-shift staff (Liz)
    have no cap and work their whole shift as one block. Everyone capped at
    DAILY_CAP total hours/day, preferring whoever's under DAILY_TARGET (design.
    md #31 - avoid settling full-day staff at just 4h). A 1-hour lookahead
    rests a full-day person before an unavoidable forced-coverage hour (only
    <=2 people clocked in, no relief coming) so whoever enters that stretch
    starts fresh rather than already mid-block - without this, someone could
    get dragged through their normal block AND the forced stretch back to
    back. If the break/cap would still leave the desk short of 2 people, it's
    overridden as a last resort and recorded in `overrides`.

    Candidate ties (equal desk_time so far) are broken by whoever has the
    LEAST remaining availability left today, not by declaration order -
    someone whose window is about to close (e.g. a shift ending at 5pm while
    the desk stays open til 7) needs to be prioritized now or they'll never
    catch up, while someone with hours still open later can afford to wait.
    Without this, whoever has an exclusive claim on the evening (the only
    full-day person still there after 5pm) ends up hoarding hours while
    someone whose shift ends earlier gets crowded out to the bare minimum -
    this was a real bug found the first time this ran with a 5-person day
    (design.md #29 - equal hours). Callers should still rotate the declared
    order of same-length-shift staff (Nico/Max/Mariah) day to day as a
    last-resort tiebreak for the rare case remaining availability also ties."""
    parsed = [(n, to_24h(s), to_24h(e)) for n, s, e in entries]
    order_index = {n: i for i, (n, _, _) in enumerate(parsed)}
    full_day = {n for n, s, e in parsed if (e - s) > FULL_DAY_THRESHOLD_MIN}
    cap_for = {}
    for n, s, e in parsed:
        if n in full_day:
            cap_for[n] = MAX_CONSECUTIVE
        elif n == "Brendan":
            cap_for[n] = BRENDAN_SOFT_CAP
        elif n == "Deb":
            cap_for[n] = DEB_CAP
        else:
            cap_for[n] = 99
    desk_time = {n: 0 for n, _, _ in parsed}
    consec = {n: 0 for n, _, _ in parsed}
    current_pair = []
    track_a, track_b = {}, {}
    overrides = []
    pair_overrides = []

    avail_by_hour = []
    for label, h0, h1 in hours:
        bucket_s, bucket_e = h0 * 60, h1 * 60
        hour_excluded = exclude | HOUR_EXCLUSIONS.get(label, frozenset())
        avail_by_hour.append({n for n, s, e in parsed if s < bucket_e and e > bucket_s and n not in hour_excluded})

    remaining_avail = []
    for idx in range(len(hours)):
        remaining_avail.append({n: sum(1 for j in range(idx, len(hours)) if n in avail_by_hour[j])
                                 for n in order_index})

    for idx, (label, h0, h1) in enumerate(hours):
        available = avail_by_hour[idx]
        danger_next = False
        if idx + 1 < len(avail_by_hour) and len(available) > 2:
            nxt = avail_by_hour[idx + 1]
            nxt_full_day = [n for n in nxt if n in full_day]
            if 0 < len(nxt) <= 2 and len(nxt_full_day) == len(nxt):
                danger_next = True
        eligible = [n for n in available if desk_time[n] < DAILY_CAP and consec[n] < cap_for[n]]
        kept = [p for p in current_pair if p in eligible]
        forced_rest = set()
        if danger_next:
            for p in list(kept):
                if p in full_day and consec[p] > 0:
                    alt = [n for n in eligible if n in full_day and n != p and consec[n] == 0]
                    if alt:
                        kept.remove(p)
                        forced_rest.add(p)
        def partner_of(p):
            return next(iter(AVOID_PAIR - {p}), None) if p in AVOID_PAIR else None

        def drop_partner(options, already):
            blocked = {partner_of(p) for p in already if partner_of(p)}
            return [n for n in options if n not in blocked]

        pool = drop_partner([p for p in eligible if p not in kept and p not in forced_rest], kept)
        candidates = sorted(pool, key=lambda p: (desk_time[p] >= DAILY_TARGET, desk_time[p],
                                                  remaining_avail[idx][p], order_index[p]))
        current_pair = kept
        while len(current_pair) < 2 and candidates:
            pick = candidates.pop(0)
            current_pair.append(pick)
            candidates = drop_partner(candidates, current_pair)
        if len(current_pair) < 2:
            fallback = sorted((n for n in available if n not in current_pair),
                               key=lambda p: (desk_time[p], order_index[p]))
            fallback = drop_partner(fallback, current_pair)
            while len(current_pair) < 2 and fallback:
                p = fallback.pop(0)
                current_pair.append(p)
                overrides.append((label, p))
                fallback = drop_partner(fallback, current_pair)
            if len(current_pair) < 2:
                # design.md #34 truly unavoidable: no non-partner left at all.
                last_resort = sorted((n for n in available if n not in current_pair),
                                      key=lambda p: (desk_time[p], order_index[p]))
                while len(current_pair) < 2 and last_resort:
                    p = last_resort.pop(0)
                    current_pair.append(p)
                    overrides.append((label, p))
                    pair_overrides.append((label, p))
        for n in available:
            if n in current_pair:
                desk_time[n] += 1
                consec[n] += 1
            else:
                consec[n] = 0
        if current_pair:
            track_a[label] = current_pair[0]
        if len(current_pair) > 1:
            track_b[label] = current_pair[1]
    if emergency_fill:
        for label, name in emergency_fill.items():
            if label not in track_b:
                track_b[label] = name
    return track_a, track_b, desk_time, overrides, pair_overrides


def main():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Aug 31-Sept 5"

    ncols = 13
    for col in range(1, ncols + 1):
        ws.column_dimensions[get_column_letter(col)].width = 13
    ws.column_dimensions["A"].width = 20
    ws.column_dimensions["B"].width = 20
    ws.column_dimensions["C"].width = 13

    ws.merge_cells("A1:M1")
    c = ws["A1"]
    c.value = "Clover Desk Schedule  |  Week Of: August 31 - September 5, 2026"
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
    all_overrides = []
    all_pair_overrides = []
    all_desk_totals = {}
    all_min_violations = []
    for weekday, date, entries, note, last_hour_idx in DAYS:
        day_hours = HOURS[:last_hour_idx - 9]
        track_a, track_b, desk_time, overrides, pair_overrides = desk_rotation(
            entries, exclude=DESK_EXCLUDED_WEEKDAYS, hours=day_hours)
        all_overrides.extend((weekday, label, name) for label, name in overrides)
        all_pair_overrides.extend((weekday, label, name) for label, name in pair_overrides)
        all_desk_totals[weekday] = desk_time
        for n, s, e in entries:
            if n in DESK_EXCLUDED_WEEKDAYS:
                continue
            if desk_time.get(n, 0) < MIN_DESK_HOURS:
                all_min_violations.append((weekday, n, desk_time.get(n, 0)))

        labels = [shift_label(n, s, e) for n, s, e in entries]
        group1 = labels[0:2]
        group2 = labels[2:4]
        group3 = labels[4:6]
        group4 = labels[6:8]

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
        if group4:
            ws.cell(row=r2, column=2, value="\n".join(group4)).font = Font(bold=True, size=10)
            ws.cell(row=r2, column=2).alignment = WRAP_LEFT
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

        spacer_row = r3 + 1
        ws.row_dimensions[spacer_row].height = SPACER_ROW_HEIGHT
        row = spacer_row + 1

    # Saturday block - CLOSED (Labor Day)
    weekday, date, closed_note = SATURDAY_CLOSED
    r1 = row
    ws.merge_cells(start_row=r1, start_column=3, end_row=r1, end_column=3)
    day_cell = ws.cell(row=r1, column=3, value=f"{weekday}\n{date}")
    day_cell.font = FONT_DAY
    day_cell.alignment = WRAP
    day_cell.border = DAY_START_BORDER
    ws.cell(row=r1, column=1, value="").border = DAY_START_BORDER
    ws.cell(row=r1, column=2).border = DAY_START_BORDER
    ws.merge_cells(start_row=r1, start_column=4, end_row=r1, end_column=13)
    note_cell = ws.cell(row=r1, column=4, value=closed_note)
    note_cell.font = Font(italic=True, size=10, bold=True, color="B00000")
    note_cell.alignment = Alignment(horizontal="center", vertical="center")
    note_cell.border = DAY_START_BORDER
    ws.row_dimensions[r1].height = 30

    row = r1 + 2

    ws.cell(row=row, column=1, value="Notes & assumptions").font = Font(bold=True, size=11)
    row += 1
    notes = [
        "Built from reference documents/ (the manager's designated current source as of Aug 3, 2026), "
        "merged with the fuller Tue-Fri weekday grid from files/Normal Shifts.docx - reference documents/"
        "Normal Shifts.docx has Martin's new row but still had the older, mostly-blank weekday grid for "
        "Brendan/Mariah/Max/Nico, so that fuller data was kept rather than lost.",
        "Nobody has approved time off this week - Nico's Sept 7-15 request and Mariah's Sept 28-Oct 6 "
        "request both start after this week ends. Full weekday roster (Liz/Mariah/Max/Nico/Brendan, plus "
        "Deb midday) every day, which comfortably covers 2-person desk coverage without any forced "
        "overrides or emergency exceptions (unlike the Aug 3-8 week, which was short-staffed).",
        "SATURDAY SEPT 5 IS CLOSED for Labor Day weekend (Holidays.docx: 'Labor Day: Saturday, September "
        "5, 2026 - Monday, September 7, 2026'). The Weekend Rotations.docx entry for that date "
        "('Sept 5 - Brendan and Shae') does not apply - the branch is closed, so no one works.",
        "Martin is NOT scheduled this week. design.md #24 says he should help with desk coverage 'never "
        "more than needed' - since this week is fully staffed with nobody on time off, 2-person coverage "
        "is met on every day without him, so he wasn't needed. His documented availability this week "
        "(per the newly-updated Normal Shifts.docx): Monday not on desk, Tuesday works from home, "
        "Wed-Fri in-building 8:30-4:30. If a future week is short-staffed, he can be added for up to ~1 "
        "hour Wed-Fri (design.md #24), never Mon/Tue, never during board meetings, and not late on "
        "Fridays (design.md #25/27).",
        "Deb is scheduled Mon-Fri 12:30-4:30 (design.md #32, updated Aug 5: 'in no earlier than 12:00 "
        "noon', 'most nights', sample '12:30-4:30 to help cover lunches', max 1 hour at the desk at a "
        "time). Tuesday is 12:30-2:30 only, per her explicit 'needs to leave by 2:30 on September 1st' "
        "constraint. Her 12:30 start fills the previously-unresolved midday gap (Liz leaves 12:30, "
        "Brendan doesn't start until 3pm/2pm Fri) with a 3rd short-shift person for the first time.",
        "Deb's 1-hour-at-a-time cap means she needs roughly 3+ clocked hours to bank 2 solid desk hours "
        "(1 on, 1 off, 1 on) - on Tuesday her 2-hour window can only fit 1 desk hour under that cap, so a "
        "design.md #28 shortfall there is expected, not a bug (her #32 leave-by-2:30 constraint trumps "
        "#28's 2-hour minimum, same as #17's time-off-trumps-normal-schedule precedent).",
        "Nico's Monday shift is 'program dependent' per Normal Shifts.docx, but the events export has no "
        "Clover program data past July 21, 2026, so his standard 8:30-5 was used (same assumption as the "
        "Aug 3-8 week).",
        "Max's Friday shift defaulted to the earlier of his two documented options (9:30-6, matching the "
        "branch's 6pm Friday close) since no evening 'DND' program is in the events export for this week.",
        "No Clover events or holiday closures fall within Mon-Fri this week (Labor Day only affects "
        "Saturday, per above).",
        "design.md #28 (new): everyone with a shift that day works at least 2 desk hours (except Shae, "
        "who's emergency/Saturday-only). Verified below.",
        "design.md #33 (new): Mariah is hard-excluded from the desk during the 1:00-2:00 hour every day "
        "(her usual lunch time). Checked the roster first - at least 2 other people are clocked in during "
        "that hour every day this week, so this didn't require any override.",
        "design.md #34 (new): Nico and Brendan are never paired together on the desk. Checked the roster "
        "first - every hour where both are clocked in simultaneously also has a third person available, "
        "so this was fully satisfiable with zero forced overrides this week (see below if that changed).",
        "design.md #35 (new): target desk hours per person dropped from 5 to 4 for this build, since this "
        "week is fully staffed (resolves the #29/#31 tension ALGORITHM.md already flagged - #31's 'prefer "
        "5-6h' is judged to apply mainly to short-staffed weeks like Aug 3-8, not this one). Liz and "
        "Brendan are exempt per #35's own wording (Liz has no cap; Brendan keeps his separate #30 soft "
        "cap of 3).",
    ]
    if all_pair_overrides:
        notes.append(
            "WARNING - #34 violation: Nico and Brendan had to be paired together (no third person was "
            "available): " +
            "; ".join(f"{day} {label} ({name} forced in)" for day, label, name in all_pair_overrides) +
            ". Investigate before publishing this schedule."
        )
    if all_min_violations:
        notes.append(
            "WARNING - #28 violation: " +
            "; ".join(f"{day} {n} only got {h}h" for day, n, h in all_min_violations) +
            ". Investigate before publishing this schedule."
        )
    else:
        notes.append("Verified: nobody with a shift this week got less than 2 desk hours that day.")
    uneven_days = []
    for day, totals in all_desk_totals.items():
        vals = {n: h for n, h in totals.items() if h and n not in DESK_EXCLUDED_WEEKDAYS}
        if vals and max(vals.values()) - min(vals.values()) >= 2:
            lo = min(vals, key=vals.get)
            hi = max(vals, key=vals.get)
            uneven_days.append(f"{day}: {lo} {vals[lo]}h vs {hi} {vals[hi]}h")
    if uneven_days:
        notes.append(
            "WORTH REVIEWING - design.md #29 ('try to give staff equal number of hours on desk') isn't "
            "fully met on: " + "; ".join(uneven_days) + ". Both ends still satisfy the hard floor (2h, "
            "#28) and ceiling (6h, #20) - this is the greedy same-desk-time-wins tiebreak losing ground "
            "when a same-shift-length peer (Nico/Max/Mariah) falls behind early and Deb/Brendan's lower "
            "banked hours keep winning the recovery slots before the trailing person's shift ends. A fix "
            "was tested (prioritize by remaining clock-in time before desk-time) but it just shifted the "
            "shortfall onto Brendan instead (and dropped him below the #28 floor on Friday), so it wasn't "
            "adopted. Flagging for a manual look rather than silently shipping either version.",
        )
    notes.append(
        "Daily desk totals this week: " +
        "; ".join(f"{day} - " + ", ".join(f"{n} {h}h" for n, h in sorted(totals.items(), key=lambda x: -x[1]) if h)
                  for day, totals in all_desk_totals.items()) + "."
    )
    if all_overrides:
        by_day = defaultdict(list)
        for day, label, name in all_overrides:
            by_day[day].append(f"{name} ({label})")
        notes.append(
            "The 2-hour rule couldn't be fully honored in a few spots (design.md #23's own 'unless it's "
            "an emergency' carve-out): " +
            "; ".join(f"{day}: {', '.join(items)}" for day, items in by_day.items()) + "."
        )
    else:
        notes.append("No emergency overrides were needed this week - full staffing made clean 2-hour "
                      "rotation possible every day.")
    cap_overages = {day: [(n, h) for n, h in totals.items() if h > DAILY_CAP]
                    for day, totals in all_desk_totals.items()}
    cap_overages = {d: v for d, v in cap_overages.items() if v}
    if cap_overages:
        notes.append(
            "Daily desk-hour cap (6h) is exceeded on a few days: " +
            "; ".join(f"{day} - " + ", ".join(f"{n} {h}h" for n, h in items) for day, items in cap_overages.items()) +
            "."
        )
    for n in notes:
        ws.cell(row=row, column=1, value=f"- {n}").font = FONT_NOTE
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=13)
        ws.cell(row=row, column=1).alignment = Alignment(wrap_text=True, vertical="top")
        ws.row_dimensions[row].height = 30
        row += 1

    ws.freeze_panes = "D3"

    out_path = "sample schedules/Clover_Aug31-Sept5_2026.xlsx"
    wb.save(out_path)
    print(f"Saved {out_path}")


if __name__ == "__main__":
    main()
