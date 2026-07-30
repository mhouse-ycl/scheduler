# Desk-rotation algorithm - implementation notes

This is a technical reference for `scripts/build_clover_aug3_8.py`, kept
separate from `design.md` (the manager's requirements doc). `design.md` says
*what* the schedule should satisfy; this file records *how* the code tries to
satisfy it, the decisions made along the way, and where it structurally can't.

## Source of truth for rules

- `design.md` - the manager's numbered requirements. Re-read it before
  building any new week; it has changed mid-project before (rules got added/
  renumbered), and past decisions were superseded by later edits (see
  "Decisions log" below - e.g. #19 settled something that used to be a
  flagged open question).
- `files/` folder - the **current** copies of the source docs (Normal
  Shifts.docx, Weekend Rotations.docx, Time of Requests Clover.docx,
  Holidays.docx, hours/operating-hours .txt). The root copies of these same
  filenames (directly in `Schedule/`) are **stale duplicates** left over from
  an earlier pass - always read from `files/`, not the root copy. This
  duplication has caused real confusion once already (manager looked at a
  root copy and saw incomplete data, doubted a correct number built from
  `files/`). Consider deleting the root duplicates once confirmed unneeded.
- `Weekly Schedule (1).xlsx` - historical actual schedules (7 weeks). Not an
  input to the DAYS data, but the reference for how desk hours should be
  *distributed* (see "Why the 2-hour rule" below) - this is what design.md
  #22 points at.

## What the algorithm does (`desk_rotation()`)

Goal: for a given day's clocked-in roster `[(name, start, end), ...]`, assign
exactly 2 people to the desk every open hour, such that:

1. **Coverage**: every hour has 2 people (never more, per design.md #13).
2. **2-hour cap** (design.md #23): "full-day" staff (shift longer than
   `FULL_DAY_THRESHOLD_MIN` = 4h) never work more than `MAX_CONSECUTIVE` (2)
   hours on the desk in a row without at least a 1-hour break.
3. **Short-shift exemption** (confirmed with manager): staff whose *entire*
   shift is <=4h (Liz, Brendan) are NOT subject to the 2-hour cap - they work
   their whole shift as one continuous block, matching how they've always
   appeared in the historical schedule (never split up there either).
4. **Daily total target** (design.md #20): `DAILY_TARGET` (5) is a soft
   preference, `DAILY_CAP` (6) is a hard ceiling - candidates under target are
   preferred over candidates at/above it.
5. **Emergency carve-out** (design.md #23's own "unless it's an emergency"):
   if honoring #2 or #4 would leave the desk with fewer than 2 people
   (nobody else is clocked in to swap in), the rule is overridden as a last
   resort. Every such hour is recorded in `overrides` and surfaced in the
   generated notes so the manager sees exactly where and why.

### The lookahead fix (the bug the manager caught)

First version of the algorithm just tracked "current pair, keep them if still
eligible, else pick from eligible candidates." That's not enough: it lets
someone finish a normal 2-hour block and then get dragged straight into an
unavoidable "only 2 people clocked in" stretch immediately after, with no
break between - e.g. Monday: Max naturally worked 11-1 (his first 2-hour
block), and then 1-3pm is a stretch where *only* Nico and Max are clocked in
(Liz has left at 12:30, Brendan doesn't start until 3) - so the algorithm just
kept Max going, giving him 11am-3pm straight, a 4-hour run.

Fix: **one-hour lookahead**. Before finalizing this hour's pair, check
whether the *next* hour will be a forced/no-alternative hour for full-day
staff (available set next hour has 1-2 people and all of them are full-day
staff - i.e., no short-shift relief is coming). If so, and if *this* hour
still has a real 3rd-person alternative (`len(available) > 2`), rest whoever
in the current pair is full-day and already mid-block (`consec > 0`),
provided a fresh full-day alternative (`consec == 0`) exists to take their
place. This person is excluded from being re-picked that same hour (the
`forced_rest` set) - otherwise the normal desk-time-based sort would just
grab them right back, since they'd have low accumulated hours.

Important detail: the lookahead only fires when `len(available) > 2` *this*
hour. Without that guard it kept re-triggering on every hour *inside* the
forced stretch too (where resting is impossible anyway, since only 2 people
exist), producing a pointless "rest then immediately fallback-override back
in" cycle that didn't help and just added noise to the override log.

Result: the worst-case consecutive run drops from 4 hours to 3 (1 hour over
the 2-hour ideal, unavoidable given only 2 people are ever clocked in during
that stretch), and it's now roughly balanced between whoever's on duty
instead of one person absorbing the whole gap alone.

### Why a 2-hour cap only for "full-day" staff, not everyone

`Weekly Schedule (1).xlsx` (7 historical weeks) was parsed and analyzed
directly (see conversation history / can be re-derived with openpyxl - no
saved script for this specific analysis, it was done ad hoc). Findings:
- Liz: always one continuous 3-4h block, every single week observed. Her
  whole shift is that block - never split.
- Brendan: usually one continuous ~4h block; on the rare day his total ran
  5-6h, it *was* split.
- Mariah / Max / Nico (whoever's clocked ~8.5h that day): consistently
  rotated in ~2-hour blocks with 1-hour breaks between, landing at 4-6h
  total/day despite being clocked in 8+ hours.

So the 2-hour/break pattern is real, but it's a property of *full-day* staff
specifically, not a blanket rule - confirmed explicitly with the manager
rather than assumed.

## Known, currently-unresolved structural limits

These come from the actual clocked shift times in `Normal Shifts.docx`, not
from the algorithm - they can't be fixed by scheduling logic, only by
changing someone's actual hours in that source doc:

1. **1-3pm gap (Mon-Thu) / 1-2pm gap (Fri)**: Liz leaves at 12:30, Brendan
   doesn't start until 3pm (2pm Friday). During that window only 2 full-day
   people are clocked in at all, so the 2-hour cap is unavoidably violated by
   1 hour for whoever's on duty then (see lookahead fix above for why it's
   only 1 hour over, not more).
2. **Evening handoff overage**: on days where one full-day person's shift
   ends at 5pm but the desk needs staffing until 7pm (or 6pm Friday), and
   Brendan's shift doesn't fully cover the gap, the remaining full-day person
   can exceed `DAILY_CAP` by an hour (e.g. hit 7h instead of 6h) - there's
   nobody left to hand off to. The build script detects this
   (`cap_overages`) and adds an explicit note when it happens; as of the
   current lookahead-fixed algorithm this hasn't recurred for the Aug 3-8
   week (all totals landed at <=6h), but it can reappear on other weeks with
   a different roster.
3. **12-2 lunch-break rule (design.md #21)**: intended so everyone spanning
   12-2 gets an actual off-desk break in that specific window. Given the same
   1-3pm gap above, it's mathematically impossible for *both* people caught
   in that gap to get a break inside 12-2 specifically (there's only one
   hour, 12-1, where a 3rd person - Liz - is still present to provide relief;
   1-2pm structurally requires both). The algorithm doesn't special-case this
   separately from the general 2-hour-cap/lookahead machinery - in practice,
   whichever person the lookahead rests during the 12-1 hour gets their break
   inside the 12-2 window; the other does not. This hasn't been separately
   flagged in the generated notes - worth adding if the manager wants it
   called out explicitly per-person per-day.

## Decisions log (things confirmed with the manager, don't re-litigate)

- Deb is on medical leave - not scheduled at all, no fallback coverage needed
  (Tue-Fri desk coverage holds without her).
- Mariah is OFF Monday Aug 3 specifically (weekend-rotation day off for
  working the Aug 8 Saturday), per the "Time off for Weekend Rotation" table
  - overriding the "Normal Shift (With a Weekend Rotation)" table, which still
  showed her working that day (the two tables disagreed; manager picked the
  Time-off table).
- Max/full-day staff's ~8.5h clock-span shifts include an unpaid 30-min lunch
  (design.md #18) - actual worked/desk-eligible time is 8h, not 8.5h, for cap
  purposes.
- Shae working a Saturday rotation does NOT add +3h elsewhere in her week
  (design.md #19, settled - this used to be an open question flagged for
  review before #19 was added to design.md).
- Shae is excluded from the desk grid Mon-Fri (design.md #16) except a
  documented one-off emergency (Monday 5-7pm, Aug 3-8 week, when nobody else
  was clocked in) - she was already clocked in for shelving those hours
  anyway, so it added no extra hours for her.
- The 2-hour cap (design.md #23) applies only to full-day staff, not
  short-shift staff like Liz/Brendan (see "Why a 2-hour cap" above).
- On the 1-3pm/1-2pm forced-overlap windows, the manager's call was to treat
  it as design.md #23's own "emergency" exception and keep 2-person coverage,
  rather than let the desk run with only 1 person.

## If building a future week

1. Re-read `design.md` fresh - don't assume prior rules still apply verbatim.
2. Read `files/Normal Shifts.docx` (not the root copy) for base shift times,
   `files/Weekend Rotations.docx` for that week's Saturday pair, `files/Time
   of Requests Clover.docx` for time off, `files/Holidays.docx` for closures,
   and the events export for any program conflicts (design.md #5).
3. Build the `DAYS` list by hand from those sources (the script does not
   parse the docx files at runtime - it's a hardcoded per-week data
   structure, reviewed and confirmed line-by-line rather than auto-generated,
   because too many of the inputs require human judgment calls - see the
   Decisions log above for how many required a direct question to the
   manager rather than a mechanical read of the source doc).
4. Reuse `desk_rotation()` unchanged unless a new structural edge case shows
   up (like the lookahead bug did) - if the output ever shows someone with
   more than `MAX_CONSECUTIVE + 1` consecutive hours, that's a bug, not an
   acceptable emergency exception, and needs the same kind of investigation
   as the lookahead fix.
