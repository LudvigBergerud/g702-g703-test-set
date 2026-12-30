"""Writes data/ from the invented projects below. Needs openpyxl. Run: python make.py"""
import csv, json, re, shutil, zipfile
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path
import openpyxl

HERE = Path(__file__).parent
DATA = HERE / "data"
CENT = Decimal("0.01")
SUMMARY, SCHEDULE = "G702 Summary", "G703 Schedule"


def money(x):
    return Decimal(str(x)).quantize(CENT, ROUND_HALF_UP)


# Each project: name, contractor, application number, period to, retainage rate now, rate last month, lines, planted error.
# Each line: item, description, C scheduled value, D previous work, E work this period, F stored now, stored last month.
# Item numbers that start with CO are change orders. The planted error: (check that fails, item, field, new value, note).
# The new value is worked out from the right value x and the form so far.
PROJECTS = [
    ("Invented School Gym Floor", "Example Flooring Co.", 1, "2026-03-31", 10, 10, [
        ("1", "Mobilization and submittals", 4200, 0, 4200, 0, 0),
        ("2", "Floor demolition", 11800, 0, 11800, 0, 0),
        ("3", "Slab grinding and leveling", 16500, 0, 9900, 0, 0),
        ("4", "Maple flooring", 58000, 0, 0, 40600, 0),
        ("5", "Installation and sanding", 37250, 0, 0, 0, 0),
        ("6", "Game lines and finish", 12400, 0, 0, 0, 0),
        ("7", "Cleanup and closeout", 2350, 0, 0, 0, 0),
    ], ("row_percent", "3", "percent_complete", lambda x, f: "66.00", "The percent complete was typed as 66 instead of 60.")),
    ("Invented Office Fit-Out", "Example Drywall Co.", 3, "2026-04-30", 10, 10, [
        ("1", "Mobilization", 3500, 3500, 0, 0, 0),
        ("2", "Metal framing", 64200, 51360, 12840, 0, 0),
        ("3", "Drywall board", 48900, 19560, 14670, 6200, 8000),
        ("4", "Taping and finishing", 39700, 3970, 11910, 0, 0),
        ("5", "Acoustic ceilings", 52300, 0, 5230, 15690, 0),
        ("6", "Door frames", 14600, 7300, 7300, 0, 0),
        ("7", "Touch-up", 5800, 0, 0, 0, 0),
    ], ("row_total", "3", "g_total", lambda x, f: "40340", "Two digits of column G changed places: 40,430 became 40,340.")),
    ("Invented Clinic", "Example Plumbing Co.", 5, "2026-05-31", 5, 5, [
        ("1", "Permits and mobilization", 6750, 6750, 0, 0, 0),
        ("2", "Underground rough-in", 42380.5, 42380.5, 0, 0, 0),
        ("3", "Above ground rough-in", 71640, 57312, 14328, 0, 0),
        ("4", "Water heaters", 18925.75, 0, 18925.75, 0, 18925.75),
        ("5", "Fixtures", 33480, 0, 8370, 12555, 0),
        ("6", "Medical gas piping", 57900, 23160, 14475, 4250.25, 0),
        ("7", "Testing", 9300, 0, 1860, 0, 0),
        ("8", "Closeout documents", 2500, 0, 0, 0, 0),
    ], ("row_balance", "6", "h_balance", lambda x, f: x + money("4250.25"), "The balance leaves out the stored materials: it is C less D and E, not C less G.")),
    ("Invented Warehouse", "Example Electrical Co.", 2, "2026-06-30", 10, 10, [
        ("1", "Mobilization", 5000, 5000, 0, 0, 0),
        ("2", "Site lighting", 38400, 11520, 15360, 0, 0),
        ("3", "Switchgear", 92500, 0, 27750, 46250, 27750),
        ("4", "Branch wiring", 118600, 23720, 35580, 0, 0),
        ("5", "Light fixtures", 67300, 0, 0, 20190, 0),
        ("6", "Fire alarm", 44750, 4475, 8950, 0, 0),
        ("7", "Testing and commissioning", 12900, 0, 0, 0, 0),
        ("CO1", "Loading dock heaters", 16400, 0, 6560, 0, 0),
    ], ("column_total", "", "total_g", lambda x, f: x - 6560, "The total of column G leaves out the last line, the change order.")),
    ("Invented Bus Depot", "Example Concrete Co.", 4, "2026-07-31", 10, 10, [
        ("1", "Mobilization", 9500, 9500, 0, 0, 0),
        ("2", "Excavation and base", 63250, 63250, 0, 0, 0),
        ("3", "Formwork", 54000, 40500, 8100, 0, 0),
        ("4", "Reinforcing steel", 71800, 50260, 10770, 3590, 5000),
        ("5", "Slab on grade", 128400, 64200, 38520, 0, 0),
        ("6", "Curbs and walks", 36900, 0, 11070, 0, 0),
        ("7", "Sealing and joints", 14150, 0, 0, 0, 0),
        ("CO1", "Extra footing", 8700, 8700, 0, 0, 0),
        ("CO2", "Credit for deleted ramp", -6300, 0, -6300, 0, 0),
    ], ("column_c_to_line_3", "6", "c_scheduled_value", lambda x, f: "39600", "Two digits of one scheduled value changed places, so column C no longer adds up to Line 3.")),
    ("Invented Library Wing", "Example Masonry Co.", 6, "2026-08-31", 5, 5, [
        ("1", "Mobilization", 7200, 7200, 0, 0, 0),
        ("2", "Scaffolding", 28600, 22880, 2860, 0, 0),
        ("3", "Concrete block", 96400, 77120, 14460, 0, 0),
        ("4", "Face brick", 143500, 57400, 43050, 21525, 14350),
        ("5", "Cast stone trim", 31750, 6350, 9525, 0, 0),
        ("6", "Grout and reinforcing", 24300, 17010, 4860, 0, 0),
        ("7", "Cleaning and pointing", 18250, 0, 0, 0, 0),
        ("8", "Expansion joints", 6900, 1380, 2070, 0, 0),
    ], ("column_g_to_line_4", "", "line_4_completed_and_stored", lambda x, f: x - 21525, "Line 4 leaves out the stored materials: it is the total of D and E, not of G.")),
    ("Invented Fire Station", "Example Heating and Cooling Co.", 3, "2026-05-31", 10, 10, [
        ("1", "Mobilization and drawings", 8400, 8400, 0, 0, 0),
        ("2", "Rooftop units", 124000, 0, 124000, 0, 124000),
        ("3", "Ductwork", 86500, 34600, 25950, 0, 0),
        ("4", "Duct insulation", 22700, 2270, 6810, 0, 0),
        ("5", "Grilles and diffusers", 15900, 0, 7950, 0, 0),
        ("6", "Controls", 41300, 0, 4130, 0, 0),
        ("7", "Test and balance", 11250, 0, 0, 0, 0),
        ("8", "Owner training", 3100, 0, 0, 0, 0),
    ], ("retainage_on_work", "", "line_5a_retainage_on_work", lambda x, f: x / 2, "The form says 10 percent retainage, but Line 5a holds 5 percent.")),
    ("Invented Parking Garage", "Example Waterproofing Co.", 7, "2026-09-30", 5, 5, [
        ("1", "Mobilization", 6000, 6000, 0, 0, 0),
        ("2", "Surface preparation", 47600, 47600, 0, 0, 0),
        ("3", "Crack repair", 29350, 26415, 2935, 0, 0),
        ("4", "Traffic coating, level 1", 84200, 84200, 0, 0, 0),
        ("5", "Traffic coating, level 2", 84200, 42100, 33680, 0, 0),
        ("6", "Traffic coating, level 3", 88750, 0, 26625, 17750, 0),
        ("7", "Joint sealant", 21480, 10740, 4296, 0, 0),
        ("8", "Striping", 7900, 0, 0, 0, 0),
        ("CO1", "Extra crack repair", 12400, 12400, 0, 0, 0),
        ("CO2", "Drain covers", 3950, 0, 3950, 0, 0),
        ("CO3", "Credit for deleted stair coating", -5400, -5400, 0, 0, 0),
    ], ("change_orders_to_line_2", "", "change_order_deductions", lambda x, f: "4500", "The change order list says 4,500 in deductions. The credit is 5,400, and Line 2 has it right.")),
    ("Invented Community Pool", "Example Tile Co.", 4, "2026-06-30", 10, 10, [
        ("1", "Mobilization", 4800, 4800, 0, 0, 0),
        ("2", "Waterproof membrane", 39600, 39600, 0, 0, 0),
        ("3", "Mortar bed", 27300, 21840, 5460, 0, 0),
        ("4", "Pool tile", 88450, 17690, 35380, 13267.5, 0),
        ("5", "Deck tile", 52100, 0, 10420, 0, 0),
        ("6", "Coping", 19850, 3970, 7940, 0, 0),
        ("7", "Grouting", 23700, 0, 2370, 0, 0),
        ("8", "Final cleaning", 3600, 0, 0, 0, 0),
    ], ("line_7_previous", "", "line_7_previous_certificates", lambda x, f: x / Decimal("0.9"), "Line 7 holds Line 4 of the previous application, before retainage. It should be its Line 6.")),
    ("Invented Dormitory", "Example Painting Co.", 2, "2026-07-31", 10, 10, [
        ("1", "Mobilization", 2900, 2900, 0, 0, 0),
        ("2", "Surface preparation", 31200, 15600, 9360, 0, 0),
        ("3", "Primer", 26400, 9240, 5280, 0, 0),
        ("4", "Walls, two coats", 74800, 7480, 14960, 3740, 0),
        ("5", "Doors and trim", 28650, 0, 2865, 0, 0),
        ("6", "Stair rails", 9700, 0, 0, 0, 0),
        ("7", "Touch-up", 6350, 0, 0, 0, 0),
    ], ("column_d_previous", "3", "d_previous", lambda x, f: x + 3000, "Column D is 3,000 more than D plus E on the previous application.")),
    ("Invented Museum Storage", "Example Steel Co.", 8, "2026-10-31", 0, 10, [
        ("1", "Shop drawings", 12500, 12500, 0, 0, 0),
        ("2", "Structural steel", 186300, 186300, 0, 0, 0),
        ("3", "Metal deck", 54750, 54750, 0, 0, 0),
        ("4", "Stairs and rails", 38200, 36290, 1910, 0, 0),
        ("5", "Field welding", 29600, 29600, 0, 0, 0),
        ("6", "Touch-up paint", 8650, 7785, 865, 0, 0),
        ("CO1", "Added lintels", 5150, 5150, 0, 0, 0),
    ], ("line_8_payment_due", "", "line_8_current_payment_due", lambda x, f: "36102.50", "Two digits of the payment due changed places: 36,012.50 became 36,102.50.")),
    ("Invented Water Plant", "Example Pipeline Co.", 5, "2026-08-31", 10, 10, [
        ("1", "Mobilization and bonds", 22400, 22400, 0, 0, 0),
        ("2", "Trenching", 96350, 86715, 9635, 0, 0),
        ("3", "12 inch pipe", 212800, 127680, 42560, 21280, 30000),
        ("4", "8 inch pipe", 87450, 34980, 26235, 8745, 0),
        ("5", "Valves", 64900, 19470, 12980, 12980, 12980),
        ("6", "Fittings", 38275.5, 11482.65, 7655.1, 0, 0),
        ("7", "Thrust blocks", 14600, 5840, 2920, 0, 0),
        ("8", "Tie-ins", 45000, 0, 9000, 0, 0),
        ("9", "Pressure testing", 18700, 0, 0, 0, 0),
        ("10", "Disinfection", 11250, 0, 0, 0, 0),
        ("11", "Backfill and compaction", 73900, 36950, 14780, 0, 0),
        ("12", "Pavement repair", 52300, 0, 0, 0, 0),
        ("13", "Record drawings", 6500, 0, 0, 0, 0),
        ("CO1", "Rock excavation", 31850.25, 31850.25, 0, 0, 0),
    ], ("line_9_balance", "", "line_9_balance_to_finish", lambda x, f: x - f["line_5_retainage"], "Line 9 is Line 3 less Line 4. The retainage still to come is left out.")),
]
# The pairs whose wrong form comes first, so that a form's number does not give the answer away.
WRONG_FIRST = {2, 3, 5, 8, 9, 12}


def build(project, planted=None):
    """The form's flat fields, its lines, and (right value, wrong value). Everything after the wrong figure follows from it."""
    name, contractor, number, period, rate, old_rate, rows, _ = project
    _, bad_item, bad_field, wrong, _ = planted or ("", "", None, None, "")
    form, seen = {}, []

    def put(field, value, item="", into=None):
        value = money(value)
        if field == bad_field and item == bad_item:
            right, value = value, money(wrong(value, form))
            seen.extend([right, value])
        (form if into is None else into)[field] = value
        return value

    form.update(project=name, contractor=f"{contractor} (invented)", owner="Example General Contractor (invented)",
                application_no=number, period_to=period, currency="USD")
    lines = []
    for item, text, c, d, e, f, _ in rows:
        line = {"item_no": item, "description": text}
        c, d, e, f = (put(k, v, item, line) for k, v in
                      (("c_scheduled_value", c), ("d_previous", d), ("e_this_period", e), ("f_stored", f)))
        g = put("g_total", d + e + f, item, line)
        put("percent_complete", g / c * 100, item, line)
        put("h_balance", c - g, item, line)
        line["previous_d_plus_e"] = money(rows[len(lines)][3])
        lines.append(line)
    total = {k[0]: put(f"total_{k[0]}", sum(x[k] for x in lines)) for k in
             ("c_scheduled_value", "d_previous", "e_this_period", "f_stored", "g_total", "h_balance")}

    orders = [money(r[2]) for r in rows if r[0].startswith("CO")]
    put("change_order_additions", sum(x for x in orders if x > 0))
    put("change_order_deductions", -sum(x for x in orders if x < 0))
    one = put("line_1_original_contract_sum", sum(money(r[2]) for r in rows) - sum(orders))
    three = put("line_3_contract_sum_to_date", one + put("line_2_net_change_orders", sum(orders)))
    four = put("line_4_completed_and_stored", total["g"])
    form["retainage_rate_percent"] = money(rate)
    five = put("line_5_retainage", put("line_5a_retainage_on_work", (total["d"] + total["e"]) * rate / 100)
               + put("line_5b_retainage_on_stored", total["f"] * rate / 100))
    six = put("line_6_earned_less_retainage", four - five)
    work, stored = (sum(money(r[i]) for r in rows) for i in (3, 6))
    form["previous_line_6"] = work + stored - money(work * old_rate / 100) - money(stored * old_rate / 100)
    seven = put("line_7_previous_certificates", form["previous_line_6"])
    put("line_8_current_payment_due", six - seven)
    put("line_9_balance_to_finish", three - six)
    return form, lines, seen


SUMMARY_ROWS = {7: "line_1_original_contract_sum", 8: "line_2_net_change_orders", 9: "line_3_contract_sum_to_date",
                10: "line_4_completed_and_stored", 12: "line_5a_retainage_on_work", 13: "line_5b_retainage_on_stored",
                14: "line_5_retainage", 15: "line_6_earned_less_retainage", 16: "line_7_previous_certificates",
                17: "line_8_current_payment_due", 18: "line_9_balance_to_finish"}
LINE_COLUMNS = {"C": "c_scheduled_value", "D": "d_previous", "E": "e_this_period", "F": "f_stored", "G": "g_total", "H": "h_balance"}


def write_excel(path, form, lines, planted):
    """The figures typed into PayAppCheck's free form. Formulas stay formulas; only the planted figure is typed over one."""
    wb = openpyxl.load_workbook(HERE / "blank-form.xlsx")
    summary, schedule = wb[SUMMARY], wb[SCHEDULE]
    shown = {SUMMARY: {}, SCHEDULE: {}}  # what each formula works out to, saved beside it for readers that do not calculate
    _, bad_item, bad_field, *_ = planted or ("", "", None)

    def fill(ws, cell, value, typed_over):
        shown[ws.title][cell] = value
        if ws[cell].data_type != "f" or typed_over:
            ws[cell] = value

    for row, key in enumerate(("project", "contractor", "owner", "application_no", "period_to"), 2):
        summary[f"B{row}"] = form[key]
    summary["B11"] = float(form["retainage_rate_percent"] / 100)
    for row, key in SUMMARY_ROWS.items():
        fill(summary, f"B{row}", float(form[key]), key == bad_field)
    blank = dict.fromkeys(LINE_COLUMNS.values())
    for row in range(2, 17):
        line = lines[row - 2] if row - 2 < len(lines) else blank
        bad = line is not blank and line["item_no"] == bad_item
        if line is not blank:
            schedule[f"A{row}"], schedule[f"B{row}"] = line["item_no"], line["description"]
        for col, key in LINE_COLUMNS.items():
            if line is not blank or col in "GH":
                fill(schedule, f"{col}{row}", float(line[key] or 0), bad and key == bad_field)
        typed_percent = bad and bad_field == "percent_complete"
        fill(schedule, f"I{row}", 0.0 if line is blank else
             float(line["percent_complete"] / 100) if typed_percent else float(line["g_total"] / line["c_scheduled_value"]), typed_percent)
        shown[SCHEDULE][f"J{row}"] = 0.0 if line is blank else float(line["d_previous"] + line["e_this_period"])
    for col, key in LINE_COLUMNS.items():
        fill(schedule, f"{col}18", float(form[f"total_{key[0]}"]), f"total_{key[0]}" == bad_field)
    shown[SCHEDULE]["I18"] = float(form["total_g"] / form["total_c"])
    shown[SCHEDULE]["J18"] = float(sum(x["d_previous"] + x["e_this_period"] for x in lines))

    extra = wb.create_sheet("Other figures")
    for r in [("Invented test data. AIA-style layout, not affiliated with the AIA.",),
              ("Change orders, additions", float(form["change_order_additions"])),
              ("Change orders, deductions", float(form["change_order_deductions"])),
              ("Line 6 of the previous application", float(form["previous_line_6"])),
              ("D plus E on the previous application, by item",),
              *((x["item_no"], float(x["previous_d_plus_e"])) for x in lines)]:
        extra.append(r)
    extra.column_dimensions["A"].width, extra.column_dimensions["B"].width = 48, 16
    for (cell,) in extra["B1:B20"]:
        cell.number_format = "#,##0.00"
    wb.properties.creator = "PayAppCheck"
    wb.save(path)

    # openpyxl saves a formula without its result, so a reader that does not calculate would see blanks.
    # shortcut: the form's own check row (A19 and B19) stays without a saved result, a spreadsheet program fills it on opening.
    parts = {f"xl/worksheets/sheet{i}.xml": shown.get(ws.title, {}) for i, ws in enumerate(wb.worksheets, 1)}
    with zipfile.ZipFile(path) as z:
        files = {n: z.read(n) for n in z.namelist()}
    with zipfile.ZipFile(path, "w") as z:
        for n, body in files.items():
            if parts.get(n):
                body = re.sub(r'(<c r="([A-Z]+\d+)"[^>]*><f>[^<]*</f>)<v\s*(?:/>|></v>)',
                              lambda m: f"{m[1]}<v>{parts[n][m[2]]!r}</v>" if m[2] in parts[n] else m[0], body.decode()).encode()
            elif n == "docProps/core.xml":
                body = re.sub(rb"\d{4}-\d\d-\d\dT[\d:]+Z", b"2026-12-30T00:00:00Z", body)
            z.writestr(zipfile.ZipInfo(n), body, zipfile.ZIP_DEFLATED)  # ZipInfo without a date: the same bytes on every run


def write_csv(name, rows):
    with open(DATA / name, "w", newline="", encoding="utf-8") as f:
        w = csv.DictWriter(f, list(rows[0]), lineterminator="\n")
        w.writeheader()
        w.writerows(rows)


def main():
    shutil.rmtree(DATA, ignore_errors=True)
    for folder in ("json", "csv", "excel"):
        (DATA / folder).mkdir(parents=True)
    all_forms, all_lines, labels = [], [], []
    for n, project in enumerate(PROJECTS, 1):
        ids = [f"form-{2 * n - 1:02}", f"form-{2 * n:02}"]
        for form_id, planted in zip(ids, (project[7], None) if n in WRONG_FIRST else (None, project[7])):
            form, lines, seen = build(project, planted)
            assert len(seen) == (2 if planted else 0), form_id
            all_forms.append({"form_id": form_id, **form})
            all_lines += [{"form_id": form_id, **x} for x in lines]
            check, item, field, _, note = planted or ("", "", "", None, "")
            # The totals of C and Line 3 are what disagree there, not one line: the item only says where the slip was made.
            labels.append({"form_id": form_id, "ties": "no" if planted else "yes", "twin": ids[form_id == ids[0]],
                           "check_that_fails": check, "item_no": item, "wrong_field": field,
                           "printed": seen[1] if planted else "", "correct": seen[0] if planted else "", "what_happened": note})
            body = {"form_id": form_id, **form, "lines": lines}
            text = json.dumps(body, indent=2, default=float)
            (DATA / "json" / f"{form_id}.json").write_text(text + "\n", encoding="utf-8", newline="\n")
            write_excel(DATA / "excel" / f"{form_id}.xlsx", form, lines, planted)
            write_csv(f"csv/{form_id}.csv", [{"item_no": item, "field": k, "value": v} for item, part in
                                             (("", form), *((x["item_no"], x) for x in lines)) for k, v in part.items() if k != "item_no"])
    write_csv("forms.csv", all_forms)
    write_csv("lines.csv", all_lines)
    write_csv("labels.csv", labels)


if __name__ == "__main__":
    main()
