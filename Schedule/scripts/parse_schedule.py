import re
import csv
from collections import defaultdict, Counter
import openpyxl

WEEKDAYS = {"Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday"}

# Matches: "Name 8:30-1:30", "Name 8:30-5", "Name 10:30-7", "Name Off", "Name off-BDAY!!!"
SHIFT_RE = re.compile(
    r"([A-Za-z][A-Za-z .]*?)\s+"
    r"(Off\b[^\n]*|(\d{1,2}(?::\d{2})?)\s*-\s*(\d{1,2}(?::\d{2})?))",
    re.IGNORECASE,
)


def norm_time(t):
    if ":" not in t:
        t = t + ":00"
    return t


def parse_cell(text):
    """Return list of (name, start, end) or (name, 'Off') tuples found in a cell's text."""
    results = []
    if not text:
        return results
    # Some cells cram multiple entries on one line separated by extra spaces; newline-split first
    for line in re.split(r"[\n\r]+", text):
        line = line.strip()
        if not line:
            continue
        for m in SHIFT_RE.finditer(line):
            name = m.group(1).strip()
            # filter out junk matches where "name" captured is actually something odd
            if len(name) > 20:
                continue
            offpart = m.group(2)
            if offpart.lower().startswith("off"):
                results.append((name, "Off", None))
            else:
                start, end = m.group(3), m.group(4)
                results.append((name, norm_time(start), norm_time(end)))
    return results


TEMP_FILL_INS = {"jd", "merica", "vicky", "matt"}


def main():
    wb = openpyxl.load_workbook("Weekly Schedule (1).xlsx", data_only=True)
    records = []  # week, weekday, name, start, end

    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        rows = list(ws.iter_rows())

        def label_at(idx):
            if 0 <= idx < len(rows):
                v = rows[idx][2].value
                if isinstance(v, str) and v.strip() in WEEKDAYS:
                    return v.strip()
            return None

        last_seen_label = None
        for i, row in enumerate(rows):
            own_label = label_at(i)
            if own_label:
                last_seen_label = own_label

            # Determine which weekday this row's shift text belongs to:
            # each day is laid out as [morning shift row, label row, afternoon
            # shift row]; a shift row with no label of its own belongs to the
            # label on the *next* row if present (it's that day's morning
            # shift), otherwise to the most recently seen label (afternoon
            # shift, or a later row still within that day's block).
            if own_label:
                row_day = own_label
            else:
                next_label = label_at(i + 1)
                row_day = next_label if next_label else last_seen_label

            for col_idx in (0, 1):  # columns A and B hold shift text
                cell = row[col_idx]
                if cell.value and isinstance(cell.value, str):
                    for name, start, end in parse_cell(cell.value):
                        if not row_day or row_day == "Saturday":
                            # Saturday has no named shift-text in this sheet;
                            # it's governed by the separate weekend rotation.
                            # Any row_day == Saturday here is a lookahead
                            # mis-assignment of a stray note, not real data.
                            continue
                        if name.lower() in TEMP_FILL_INS:
                            continue
                        records.append((sheet_name, row_day, name, start, end))

    # Write raw records
    with open("shift_records_raw.csv", "w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        writer.writerow(["Week", "Weekday", "Staff", "Start", "End"])
        for r in records:
            writer.writerow(r)

    # Aggregate to find regular/recurring shift patterns per staff per weekday
    pattern_counts = defaultdict(Counter)  # (staff, weekday) -> Counter of (start,end)
    for _week, weekday, name, start, end in records:
        key = (name, weekday)
        pattern_counts[key][(start, end)] += 1

    weekday_order = ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"]

    rows_out = []
    for (name, weekday), counter in pattern_counts.items():
        total_weeks = sum(counter.values())
        most_common_shift, freq = counter.most_common(1)[0]
        start, end = most_common_shift
        rows_out.append({
            "Staff": name,
            "Weekday": weekday,
            "Most Common Shift": f"{start}-{end}" if end else start,
            "Weeks Worked This Shift": freq,
            "Total Weeks On Schedule": total_weeks,
            "Consistency": f"{freq}/{total_weeks}",
            "All Variants": "; ".join(f"{s}-{e} x{c}" if e else f"{s} x{c}" for (s, e), c in counter.most_common()),
        })

    rows_out.sort(key=lambda r: (r["Staff"].lower(), weekday_order.index(r["Weekday"]) if r["Weekday"] in weekday_order else 99))

    with open("regular_shift_patterns.csv", "w", newline="", encoding="utf-8") as f:
        fieldnames = ["Staff", "Weekday", "Most Common Shift", "Weeks Worked This Shift",
                      "Total Weeks On Schedule", "Consistency", "All Variants"]
        writer = csv.DictWriter(f, fieldnames=fieldnames)
        writer.writeheader()
        for r in rows_out:
            writer.writerow(r)

    print(f"Parsed {len(records)} shift entries across {len(wb.sheetnames)} weeks.")
    print(f"Found {len(rows_out)} staff/weekday combinations.")
    print("Wrote shift_records_raw.csv and regular_shift_patterns.csv")

    # --- Comparison against Normal Shifts.docx (Table 1: without a weekend rotation) ---
    import docx

    d = docx.Document("Normal Shifts.docx")
    doc_table = d.tables[0]
    headers = [c.text.strip() for c in doc_table.rows[0].cells]
    documented = {}  # (staff, weekday) -> documented shift text
    for row in doc_table.rows[1:]:
        cells = [c.text.strip() for c in row.cells]
        staff = cells[0]
        for weekday, val in zip(headers[1:], cells[1:]):
            if val:
                documented[(staff, weekday)] = val

    def norm_for_compare(s):
        if not s:
            return ""
        s = s.strip()
        if s.lower().startswith("off"):
            return "off"
        return re.sub(r":00\b", "", s)  # "8:30-5:00" and "8:30-5" should compare equal

    all_keys = set(documented.keys()) | {(r["Staff"], r["Weekday"]) for r in rows_out}
    observed_lookup = {(r["Staff"], r["Weekday"]): r for r in rows_out}

    comparison_rows = []
    for staff in sorted({k[0] for k in all_keys}, key=str.lower):
        for weekday in weekday_order[:5]:  # doc only covers Mon-Fri
            key = (staff, weekday)
            if key not in all_keys:
                continue
            doc_val = documented.get(key, "")
            obs = observed_lookup.get(key)
            obs_val = obs["Most Common Shift"] if obs else ""
            consistency = obs["Consistency"] if obs else ""
            variants = obs["All Variants"] if obs else ""

            if doc_val and obs_val:
                status = "Match" if norm_for_compare(doc_val) == norm_for_compare(obs_val) else "Differs"
            elif doc_val and not obs_val:
                # Staff never appears that weekday in 7 weeks of data. If the
                # doc says "Off" that's consistent (days off usually aren't
                # written into a cell at all); otherwise the documented shift
                # never actually showed up.
                status = "Match (never scheduled, consistent with Off)" if doc_val.lower().startswith("off") else "Documented only (not observed)"
            elif obs_val and not doc_val:
                status = "Observed only (undocumented)"
            else:
                status = ""

            comparison_rows.append({
                "Staff": staff,
                "Weekday": weekday,
                "Documented (Normal Shifts.docx)": doc_val,
                "Observed Most Common": obs_val,
                "Status": status,
                "Consistency": consistency,
                "All Observed Variants": variants,
            })

    with open("shift_pattern_comparison.csv", "w", newline="", encoding="utf-8") as f:
        fieldnames = ["Staff", "Weekday", "Documented (Normal Shifts.docx)", "Observed Most Common",
                      "Status", "Consistency", "All Observed Variants"]
        writer = csv.DictWriter(f, fieldnames=fieldnames)
        writer.writeheader()
        for r in comparison_rows:
            writer.writerow(r)

    print(f"Wrote shift_pattern_comparison.csv ({len(comparison_rows)} rows)")


if __name__ == "__main__":
    main()
