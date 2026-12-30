"""Proves the labels: every right form ties, every wrong form fails one check, the one in labels.csv.

Run: python check.py      Only Python itself is needed. With openpyxl installed the Excel files are read too.
The arithmetic is explained in DATA.md."""
import csv, json, sys
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path

DATA = Path(__file__).parent / "data"
COLUMNS = ("c_scheduled_value", "d_previous", "e_this_period", "f_stored", "g_total", "h_balance")


def cents(x):
    return x.quantize(Decimal("0.01"), ROUND_HALF_UP)


def failed_checks(f):
    """The checks that do not hold, as (name, item number, printed, worked out)."""
    pairs = []
    for x in f["lines"]:
        c, d, e, stored, g, h = (x[k] for k in COLUMNS)
        pairs += [("row_total", x["item_no"], g, d + e + stored),
                  ("row_percent", x["item_no"], x["percent_complete"], cents(g / c * 100)),
                  ("row_balance", x["item_no"], h, c - g),
                  ("column_d_previous", x["item_no"], d, x["previous_d_plus_e"])]
    pairs += [("column_total", "", f["total_" + k[0]], sum(x[k] for x in f["lines"])) for k in COLUMNS]
    rate = f["retainage_rate_percent"] / 100
    pairs += [
        ("change_orders_to_line_2", "", f["change_order_additions"] - f["change_order_deductions"], f["line_2_net_change_orders"]),
        ("line_3_contract_sum", "", f["line_3_contract_sum_to_date"], f["line_1_original_contract_sum"] + f["line_2_net_change_orders"]),
        ("column_c_to_line_3", "", f["total_c"], f["line_3_contract_sum_to_date"]),
        ("column_g_to_line_4", "", f["line_4_completed_and_stored"], f["total_g"]),
        ("retainage_on_work", "", f["line_5a_retainage_on_work"], cents((f["total_d"] + f["total_e"]) * rate)),
        ("retainage_on_stored", "", f["line_5b_retainage_on_stored"], cents(f["total_f"] * rate)),
        ("line_5_retainage", "", f["line_5_retainage"], f["line_5a_retainage_on_work"] + f["line_5b_retainage_on_stored"]),
        ("line_6_earned", "", f["line_6_earned_less_retainage"], f["line_4_completed_and_stored"] - f["line_5_retainage"]),
        ("line_7_previous", "", f["line_7_previous_certificates"], f["previous_line_6"]),
        ("line_8_payment_due", "", f["line_8_current_payment_due"], f["line_6_earned_less_retainage"] - f["line_7_previous_certificates"]),
        ("line_9_balance", "", f["line_9_balance_to_finish"], f["line_3_contract_sum_to_date"] - f["line_6_earned_less_retainage"]),
    ]
    return [p for p in pairs if p[2] != p[3]]


def rows(name):
    with open(DATA / name, newline="", encoding="utf-8") as f:
        return list(csv.DictReader(f))


def same(text, value):
    return text == value if isinstance(value, str) else Decimal(text) == value


def load(name):
    return json.loads((DATA / "json" / f"{name}.json").read_text(encoding="utf-8"), parse_float=Decimal, parse_int=Decimal)


def label_is_true(label, form):
    """The form holds the wrong figure the label names, and its twin holds the right one."""
    if label["ties"] == "yes":
        return True
    def figure(f):
        place = next(x for x in f["lines"] if x["item_no"] == label["item_no"]) if label["item_no"] else f
        return place[label["wrong_field"]]
    printed, correct = Decimal(label["printed"]), Decimal(label["correct"])
    return printed != correct and figure(form) == printed and figure(load(label["twin"])) == correct


def excel_matches(form):
    import openpyxl
    book = openpyxl.load_workbook(DATA / "excel" / f"{form['form_id']}.xlsx", data_only=True)
    summary, schedule, other = book["G702 Summary"], book["G703 Schedule"], book["Other figures"]
    seen = [(summary[f"B{r}"].value, form[k]) for r, k in
            zip((7, 8, 9, 10, 12, 13, 14, 15, 16, 17, 18), (k for k in form if k.startswith("line_") and k != "lines"))]
    for r, x in enumerate(form["lines"], 2):
        seen += [(schedule.cell(r, c).value, x[k]) for c, k in enumerate(COLUMNS, 3)]
        seen += [(schedule[f"I{r}"].value * 100, x["percent_complete"]), (other[f"B{r + 4}"].value, x["previous_d_plus_e"])]
    seen += [(schedule.cell(18, c).value, form["total_" + k[0]]) for c, k in enumerate(COLUMNS, 3)]
    seen += [(other[f"B{r}"].value, form[k]) for r, k in
             ((2, "change_order_additions"), (3, "change_order_deductions"), (4, "previous_line_6"))]
    return all(cents(Decimal(repr(a))) == b for a, b in seen)


def main():
    try:
        import openpyxl  # noqa: F401
        excel = True
    except ImportError:
        excel = False
    csv_forms, csv_lines, bad = {r["form_id"]: r for r in rows("forms.csv")}, rows("lines.csv"), 0
    labels = rows("labels.csv")
    for label in labels:
        name = label["form_id"]
        form = load(name)
        found = failed_checks(form)
        # A scheduled value that is wrong shows in the total of column C, so that check carries no item number.
        item = "" if label["check_that_fails"] == "column_c_to_line_3" else label["item_no"]
        wanted = [] if label["ties"] == "yes" else [(label["check_that_fails"], item)]
        ok = [p[:2] for p in found] == wanted and label_is_true(label, form)
        ok &= all(same(csv_forms[name][k], v) for k, v in form.items() if k != "lines")
        mine = [r for r in csv_lines if r["form_id"] == name]
        ok &= len(mine) == len(form["lines"]) and all(same(r[k], v) for r, x in zip(mine, form["lines"]) for k, v in x.items())
        parts = [("", form), *((x["item_no"], x) for x in form["lines"])]
        flat = {(r["item_no"], r["field"]): r["value"] for r in rows(f"csv/{name}.csv")}
        figures = {(i, k): v for i, part in parts for k, v in part.items() if k not in ("item_no", "form_id", "lines")}
        ok &= flat.keys() == figures.keys() and all(same(flat[k], v) for k, v in figures.items())
        ok &= not excel or excel_matches(form)
        bad += not ok
        told = "ties" if not found else "; ".join(f"{c}{' item ' + i if i else ''}: printed {a:,.2f}, worked out {b:,.2f}" for c, i, a, b in found)
        print(f"{'ok ' if ok else 'BAD'} {name}  {told}")
    print(f"{len(labels) - bad} of {len(labels)} forms are as labelled. Excel files {'read' if excel else 'not read, openpyxl is missing'}.")
    return bad


if __name__ == "__main__":
    sys.exit(1 if main() else 0)
