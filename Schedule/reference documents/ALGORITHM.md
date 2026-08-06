# Desk-rotation algorithm - implementation notes

This is a technical reference for `scripts/build_clover_aug3_8.py`, kept
separate from `design.md` (the manager's requirements doc). `design.md` says
*what* the schedule should satisfy; this file records *how* the code tries to
satisfy it, the decisions made along the way, and where it structurally can't.

## Source of truth for rules

- `design.md` - the manager's numbered requirements. Re-read it before
  building any new week; it has changed mid-project several times (rules got
  added/renumbered), and past decisions were superseded by later edits (see
  "Decisions log" below - e.g. #19 settled something that used to be a
  flagged open question, and #29-31 changed the balancing logic entirely).
- **As of Aug 3, 2026, `reference documents/` (this folder) is the manager's
  designated current source** - it holds `design.md`, this file, and its own
  copies of the shift docs. The older `files/` folder (dated Jul 30) and the
  even-older root duplicates are both superseded, EXCEPT: watch for partial
  syncs. When this folder's `Normal Shifts.docx` was first updated with
  Martin's row (Aug 3), the *rest* of that same table (Brendan/Mariah/Max/
  Nico's Tue-Fri hours) had reverted to an older, mostly-blank version, while
  `files/Normal Shifts.docx` still had the fuller data. The Aug 31-Sept 5
  week was built by merging the two - Martin's row from `reference
  documents/`, everyone else's fuller weekday grid from `files/`. **Always
  diff a freshly-updated doc against the previous version before trusting
  it's complete** - a sync/edit can silently drop data that was previously
  correct elsewhere.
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

### Fairness: the remaining-availability tiebreak (design.md #29)

design.md #29 ("try to give staff equal number of hours on desk during a
daily shift") exposed a real fairness bug the first time a 5-person day was
built (Aug 31-Sept 5 week, which - unlike Aug 3-8 - had nobody on time off).
Candidate ties (equal desk_time so far) were being broken by fixed
declaration order in the `DAYS` list, which systematically favored whoever
was listed first/second among same-length-shift competitors (e.g. Nico was
listed last among Nico/Max/Mariah on 4 of 5 days, and kept losing ties to
whoever was listed before him).

Worse than the raw tiebreak bias: on a day where two full-day people
(Mariah/Nico) share an identical 8:30-5 window while a third (Max) is
clocked in later and later (10:30-7, i.e. still there after 5pm when the
other two are long gone), Max ends up with an *exclusive* claim on every
evening hour - nobody else COULD take those slots. That inflates his total
regardless of tiebreaks, while Mariah and Nico are stuck splitting a smaller
shared pool between just the two of them, with no way to catch up once their
shift ends. First attempt at fixing this (prioritize full-day staff over
Liz/Brendan generally) made things worse - it pushed Liz down to 2 desk hours
some days despite her whole shift being a natural desk block, and reopened
overrides that the lookahead fix had already resolved. That approach was
reverted.

**Actual fix**: break ties by whoever has the **least remaining availability
left today** (a suffix count: how many more hours from now until end of day
is this person even clocked in), not declaration order. Someone whose window
closes soon needs to be scheduled now or they'll never get their fair share;
someone with more hours still ahead (including guaranteed future territory,
like Max's solo evening claim) can afford to wait one more hour. This -
combined with still rotating the declared order of Nico/Max/Mariah day to
day as a last-resort tiebreak for the rare double-tie - brought a previously
lopsided day (one person at 2h, another at 6-7h) down to everyone landing
within 3-5h of each other.

### Brendan's soft cap (design.md #30)

design.md #30: "give Brendan an hour off to work on off-desk duties when
possible." Brendan's whole shift is only ~4h, so he was originally grouped
with Liz under the "short-shift, no cap, work the whole block" exemption.
That's now wrong for him specifically (Liz is unaffected - #30 only names
Brendan). Implementation: `BRENDAN_SOFT_CAP = 3` reuses the exact same
eligible/fallback machinery as the full-day 2-hour cap, just with a personal
threshold of 3 instead of 2 - after 3 consecutive hours he becomes
ineligible and the algorithm looks for someone else, but if nobody else is
available (fallback/override), he's pulled back in anyway. This gives "when
possible" semantics for free: the break only actually happens when the
roster allows it, exactly matching the rule's own wording.

### Tension between #29/#31 and the reality of a 5-person day

design.md #31 says avoid settling Nico/Max/Mariah at exactly 4 desk-hours,
preferring 5-6h "unless necessary." But #29 (equal hours) and a fully-staffed
5-person day pull in the opposite direction: with Liz (4h fixed), Brendan
(~3h after his soft-cap break), and three full-day people splitting the
remainder, the fair/balanced split for the Aug 31-Sept 5 week landed most
full-day people at 4-5h, not consistently 5-6h. This isn't a bug - #29's own
even-split goal and #31's push toward more hours are in direct tension once
there are enough staff to actually cover the day without anyone needing to
carry extra hours. Treat #31 as applying mainly to *short-staffed* weeks
(like Aug 3-8, where full-day people naturally had to carry more) rather than
forcing hours up artificially on a well-staffed week just to hit a number.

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
- **Martin** (the manager himself, design.md #24-27) also helps cover desk
  shifts: never Mon/Tue, max ~1 hour unless necessary, never during board
  meetings (dated list in design.md #25), more when staff are on vacation but
  still less than everyone else, and avoid scheduling him late on Fridays (he
  works extra hours during the week and uses Friday to pay himself back). His
  actual availability comes from his own row in `reference documents/Normal
  Shifts.docx` (added Aug 3: Monday not on desk, Tuesday work-from-home,
  Wed-Fri 8:30-4:30 in-building). For the Aug 31-Sept 5 week he was **not**
  scheduled at all - the week was fully staffed with nobody on time off, so
  2-person coverage was already met without him, and #24 says "never more
  than needed." Only add him when the roster genuinely needs the extra hour.
- Deb's medical leave is an assumption carried forward week to week, not
  reconfirmed each time - it was established for Aug 3-8 and just carried
  into Aug 31-Sept 5 without asking again. Flag this explicitly in the notes
  every time until it's either confirmed resolved or contradicted.

## If building a future week

1. Re-read `design.md` fresh - don't assume prior rules still apply verbatim.
   It has grown new rules multiple times already (most recently #29-31, and
   #24-27 about Martin before that) - always check for new numbered items at
   the bottom before building.
2. Read `reference documents/Normal Shifts.docx` for base shift times (check
   it's actually complete - see the partial-sync warning above; diff against
   `files/Normal Shifts.docx` if anything looks blank that shouldn't be),
   `Weekend Rotations.docx` for that week's Saturday pair, `Time of Requests
   Clover.docx` for time off, `Holidays.docx` for closures, and the events
   export for any program conflicts (design.md #5). Also check the Board
   Meeting Schedule embedded in design.md #25 for any date inside the target
   week, if Martin might be scheduled.
3. Build the `DAYS` list by hand from those sources (the script does not
   parse the docx files at runtime - it's a hardcoded per-week data
   structure, reviewed and confirmed line-by-line rather than auto-generated,
   because too many of the inputs require human judgment calls - see the
   Decisions log above for how many required a direct question to the
   manager rather than a mechanical read of the source doc). Rotate the
   declared order of Nico/Max/Mariah (or whichever full-day staff are working
   that day) across the days of the week - it's the last-resort tiebreak, see
   the fairness section above.
4. Reuse `desk_rotation()` unchanged unless a new structural edge case shows
   up (like the lookahead bug or the fairness bug did) - if the output ever
   shows someone with more than `MAX_CONSECUTIVE + 1` consecutive hours, or
   someone at the bare `MIN_DESK_HOURS` minimum while another full-day person
   is well above target, that's a bug, not an acceptable emergency exception,
   and needs the same kind of investigation as those two fixes.
5. Decide whether Martin is actually needed this week (see Decisions log) -
   default to NOT scheduling him unless the roster is short-staffed.
