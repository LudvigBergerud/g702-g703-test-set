"""Writes index.html, the page for the set, from the files in data/. Run after make.py: python make_page.py"""
import csv, json
from html import escape
from pathlib import Path

HERE = Path(__file__).parent
SITE = "https://ludvigbergerud.github.io/g702-g703-test-set/"
REPO = "https://github.com/LudvigBergerud/g702-g703-test-set"
ZIP = f"{REPO}/archive/refs/heads/main.zip"
TITLE = "G702/G703 test set: 24 invented pay applications"
ABOUT = ("Free test data for software that reads or checks AIA-style G702/G703 pay applications. "
         "12 forms add up, 12 hold one labelled mistake. JSON, CSV and Excel.")
# The name in labels.csv, the rule in words. The last four have no planted mistake.
RULES = {
    "row_total": "G = D + E + F, on each line",
    "row_percent": "Percent complete = G divided by C, on each line",
    "row_balance": "H = C minus G, on each line",
    "column_d_previous": "D = last month's D + E, on each line",
    "column_total": "Each column total = the sum of its lines",
    "column_c_to_line_3": "Total of column C = Line 3",
    "column_g_to_line_4": "Total of column G = Line 4",
    "change_orders_to_line_2": "Line 2 = change order additions minus deductions",
    "retainage_on_work": "Line 5a = retainage rate times the totals of D and E",
    "line_7_previous": "Line 7 = Line 6 of the previous application",
    "line_8_payment_due": "Line 8 = Line 6 minus Line 7",
    "line_9_balance": "Line 9 = Line 3 minus Line 6",
    "line_3_contract_sum": "Line 3 = Line 1 + Line 2",
    "retainage_on_stored": "Line 5b = retainage rate times the total of F",
    "line_5_retainage": "Line 5 = Line 5a + Line 5b",
    "line_6_earned": "Line 6 = Line 4 minus Line 5",
}


def read(name):
    with open(HERE / "data" / name, newline="", encoding="utf-8") as f:
        return list(csv.DictReader(f))


def show(amount):
    return f"{float(amount):,.2f}"


def holds(form, lines):
    """What a right form has in it that a program can trip over."""
    has = lambda k: float(form[k]) != 0
    found = ["a first application"] if form["application_no"] == "1" else []
    if has("total_f"):
        found.append("stored materials")
    if has("change_order_additions"):
        found.append("change orders up and down" if has("change_order_deductions") else "a change order")
    if any(not x[k].endswith(".00") for x in lines for k in ("c_scheduled_value", "d_previous", "e_this_period", "f_stored")):
        found.append("amounts with cents")
    found.append(f"{float(form['retainage_rate_percent']):g} percent retainage" if has("retainage_rate_percent")
                 else "a last application with all retainage released")
    text = ", ".join(found)
    return f"Must raise no alarm. {text[0].upper()}{text[1:]}."


def table_row(label, form, lines):
    name, wrong = label["form_id"], label["ties"] == "no"
    unit = "%" if label["wrong_field"] == "percent_complete" else ""
    figures = (f'<span class="was">Says <b>{show(label["printed"])}{unit}</b></span> '
               f'<span class="is">Should be <b>{show(label["correct"])}{unit}</b></span>') if wrong else '<span class="none">All figures right</span>'
    where = f'Line item {label["item_no"]}. ' if label["item_no"] else ""
    tests = (f'<span class="rule">{escape(RULES[label["check_that_fails"]])}</span> {where}{escape(label["what_happened"])}'
             if wrong else escape(holds(form, lines)))
    files = " ".join(f'<a href="data/{folder}/{name}.{end}" download aria-label="{name} as {text}">{text}</a>'
                     for folder, end, text in (("json", "json", "JSON"), ("csv", "csv", "CSV"), ("excel", "xlsx", "Excel")))
    twin = label["twin"]
    return f"""<tr id="{name}" class="{'wrong' if wrong else 'right'}">
<th scope="row">{name}<small>{escape(form['project'])}, application {form['application_no']}, {len(lines)} lines. <span>Twin: <a href="#{twin}">{twin}</a></span></small></th>
<td class="state">{'One mistake' if wrong else 'Adds up'}</td>
<td class="tests">{tests}</td>
<td class="figures">{figures}</td>
<td class="files">{files}</td>
</tr>"""


def main():
    labels, forms, lines = read("labels.csv"), {f["form_id"]: f for f in read("forms.csv")}, {}
    for x in read("lines.csv"):
        lines.setdefault(x["form_id"], []).append(x)
    rows = "\n".join(table_row(x, forms[x["form_id"]], lines[x["form_id"]]) for x in labels)
    broken_in = {x["check_that_fails"]: x["form_id"] for x in labels if x["ties"] == "no"}
    rules = "\n".join(f'<tr><td>{escape(text)}</td><td>' + (f'<a href="#{broken_in[k]}">{broken_in[k]}</a>' if k in broken_in else "No mistake planted")
                      + "</td></tr>" for k, text in RULES.items())
    sample = next(x for x in labels if x["check_that_fails"] == "row_total")
    line = next(x for x in lines[sample["form_id"]] if x["item_no"] == sample["item_no"])
    data = {
        "@context": "https://schema.org", "@type": "Dataset", "name": TITLE, "description": ABOUT + " All projects, companies and amounts are invented.",
        "url": SITE, "sameAs": REPO, "license": "https://creativecommons.org/licenses/by/4.0/", "isAccessibleForFree": True,
        "datePublished": "2026-12-30", "inLanguage": "en",
        "creator": {"@type": "Organization", "name": "PayAppCheck", "url": "https://payappcheck.com/"},
        "keywords": ["G702", "G703", "pay application", "construction billing", "retainage", "synthetic data", "document AI", "test data"],
        "distribution": [{"@type": "DataDownload", "name": n, "encodingFormat": t, "contentUrl": u} for n, t, u in (
            ("Everything", "application/zip", ZIP), ("Summary of each form", "text/csv", SITE + "data/forms.csv"),
            ("Lines of work", "text/csv", SITE + "data/lines.csv"), ("Answers", "text/csv", SITE + "data/labels.csv"))],
    }
    page = f"""<!doctype html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>{TITLE}</title>
<meta name="description" content="{ABOUT}">
<link rel="canonical" href="{SITE}">
<meta property="og:title" content="{TITLE}">
<meta property="og:description" content="{ABOUT}">
<meta property="og:type" content="website">
<meta property="og:url" content="{SITE}">
<link rel="icon" href="data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 16 16'%3E%3Crect width='16' height='16' rx='3' fill='%23173f5f'/%3E%3Cpath d='M4 5h8M4 8h8M4 11h5' stroke='%23fff' stroke-width='1.5'/%3E%3C/svg%3E">
<script type="application/ld+json">{json.dumps(data)}</script>
<style>
:root {{ color-scheme: light; --ink: #1b2733; --soft: #51606e; --rule: #d5dde4; --sheet: #f3f6f8; --blue: #17507a; --bad: #a32018; --good: #1d6a41; }}
* {{ box-sizing: border-box; }}
html {{ scroll-behavior: smooth; -webkit-text-size-adjust: 100%; }}
body {{ margin: 0; color: var(--ink); background: #fff; font: 17px/1.55 "Segoe UI", system-ui, -apple-system, Roboto, "Helvetica Neue", Arial, sans-serif; }}
header, main, footer {{ max-width: 1160px; margin: 0 auto; padding: 0 20px; }}
header {{ padding-top: 44px; display: grid; gap: 32px; }}
h1 {{ font-size: clamp(30px, 4.4vw, 46px); line-height: 1.12; letter-spacing: -.015em; margin: 0 0 16px; text-wrap: balance; }}
h2 {{ font-size: 25px; line-height: 1.25; margin: 60px 0 10px; }}
p, li {{ max-width: 68ch; }}
p {{ margin: 0 0 14px; }}
.lead {{ font-size: 20px; line-height: 1.5; }}
.soft, small {{ color: var(--soft); }}
a {{ color: var(--blue); text-underline-offset: 3px; }}
a:focus-visible {{ outline: 3px solid #f0a830; outline-offset: 2px; border-radius: 3px; }}
.go {{ display: flex; flex-wrap: wrap; gap: 10px 22px; align-items: center; margin: 22px 0 0; }}
.go a:first-child {{ background: var(--blue); color: #fff; text-decoration: none; padding: 12px 20px; border-radius: 6px; font-weight: 600; }}
.go a:first-child:hover {{ background: #103c5c; }}
table {{ border-collapse: collapse; width: 100%; font-variant-numeric: tabular-nums; }}
th, td {{ text-align: left; vertical-align: top; padding: 12px 14px 12px 0; border-top: 1px solid var(--rule); }}
thead th {{ border-top: 0; font-size: 14px; color: var(--soft); font-weight: 600; }}
.sample {{ background: var(--sheet); border-radius: 8px; padding: 18px 20px; align-self: start; }}
.sample caption {{ text-align: left; font-weight: 600; padding-bottom: 8px; }}
.sample th, .sample td {{ padding: 7px 0; }}
.sample td {{ text-align: right; }}
.sample th {{ font-weight: 400; }}
.sample p {{ margin: 12px 0 0; font-size: 15px; }}
#forms {{ font-size: 16px; }}
#forms tr[id] {{ scroll-margin-top: 12px; }}
#forms tr:target {{ background: #fff6df; }}
#forms th[scope=row] {{ width: 25%; }}
#forms small {{ display: block; font-weight: 400; font-size: 14px; line-height: 1.45; margin-top: 2px; }}
#forms small span {{ white-space: nowrap; }}
.state {{ white-space: nowrap; font-weight: 600; }}
.wrong .state, .was b {{ color: var(--bad); }}
.right .state, .is b {{ color: var(--good); }}
.rule {{ display: block; font-weight: 600; }}
.figures span {{ display: block; white-space: nowrap; }}
.none {{ color: var(--soft); }}
.files {{ white-space: nowrap; }}
.files a {{ display: inline-block; padding: 2px 0; margin-right: 10px; }}
pre {{ background: var(--sheet); border-radius: 8px; padding: 16px 18px; margin: 0 0 14px; max-width: 760px; font: 15px/1.5 Consolas, ui-monospace, Menlo, monospace; white-space: pre-wrap; overflow-wrap: anywhere; }}
code {{ font: .93em Consolas, ui-monospace, Menlo, monospace; overflow-wrap: anywhere; }}
.pair {{ display: grid; gap: 0 48px; }}
footer {{ margin-top: 64px; padding: 24px 20px 48px; border-top: 1px solid var(--rule); }}
@media (min-width: 900px) {{
  header {{ grid-template-columns: 1.5fr 1fr; gap: 56px; padding-top: 64px; }}
  .pair {{ grid-template-columns: 1fr 1fr; }}
}}
@media (max-width: 899px) {{
  #forms thead {{ position: absolute; width: 1px; height: 1px; overflow: hidden; clip-path: inset(50%); }}
  #forms, #forms tbody, #forms tr, #forms th[scope=row], #forms td {{ display: block; width: auto; }}
  #forms tr {{ border-top: 1px solid var(--rule); padding: 16px 0; }}
  #forms th, #forms td {{ border: 0; padding: 0 0 6px; }}
  .figures .none {{ display: none; }}
  .files a {{ padding: 8px 14px 8px 0; margin-right: 8px; }}
}}
@media (prefers-reduced-motion: reduce) {{ html {{ scroll-behavior: auto; }} }}
</style>
</head>
<body>
<header>
<div>
<h1>{TITLE}</h1>
<p class="lead">Free test data for software that reads or checks US construction pay applications. 12 forms add up. 12 hold one planted mistake, with the answer written down.</p>
<p>Every project, company and amount is invented. AIA-style, not affiliated with the AIA.</p>
<p class="go"><a href="{ZIP}">Download everything</a> <a href="{REPO}">See it on GitHub</a></p>
</div>
<div class="sample">
<table>
<caption>One planted mistake: {sample['form_id']}, line {sample['item_no']}</caption>
<tr><th scope="row">D, work from before</th><td>{show(line['d_previous'])}</td></tr>
<tr><th scope="row">E, work this period</th><td>{show(line['e_this_period'])}</td></tr>
<tr><th scope="row">F, stored materials</th><td>{show(line['f_stored'])}</td></tr>
<tr><th scope="row">G on the form</th><td class="was"><b>{show(sample['printed'])}</b></td></tr>
<tr><th scope="row">G should be</th><td class="is"><b>{show(sample['correct'])}</b></td></tr>
</table>
<p>Two digits changed places. Does your program find it?</p>
</div>
</header>
<main>
<h2>The 24 forms</h2>
<p>The forms come in pairs. Both twins are the same project, and only one of them has a mistake. The figures after a mistake follow from it, as they do in a spreadsheet, so exactly one rule breaks on each wrong form.</p>
<table id="forms">
<thead><tr><th scope="col">Form</th><th scope="col">Result</th><th scope="col">What it tests</th><th scope="col">The figure</th><th scope="col">Files</th></tr></thead>
<tbody>
{rows}
</tbody>
</table>

<h2>How to test with it</h2>
<ol>
<li>Give your program the Excel or JSON file of each form. The answer is not in the JSON.</li>
<li>To score a reader, compare what it read with the CSV file. It holds one printed figure in each row: the item number, the name of the field and the value.</li>
<li>To score a checker, compare what it reports with <a href="data/labels.csv" download>labels.csv</a>. A perfect score is 12 mistakes found and no alarm on the 12 right forms.</li>
</ol>
<p>In the Excel files, the sheet <code>Other figures</code> holds the change orders and the previous application. The mistakes in form-15, form-17 and form-20 can only be proved with it. The Excel form also has a check row under Line 9 that gives some answers away. Leave that row out if your program reads text.</p>

<h2>The rules, and the form that breaks each one</h2>
<p>The letters are columns of the G703, the lines are lines of the G702. Every field is explained in <a href="{REPO}/blob/main/DATA.md">DATA.md</a>.</p>
<table>
<thead><tr><th scope="col">Rule</th><th scope="col">Broken in</th></tr></thead>
<tbody>
{rules}
</tbody>
</table>

<h2>All forms in one file</h2>
<ul>
<li><a href="data/forms.csv" download>forms.csv</a>: one row for each form, with the summary and the column totals</li>
<li><a href="data/lines.csv" download>lines.csv</a>: one row for each line of work</li>
<li><a href="data/labels.csv" download>labels.csv</a>: the answers</li>
<li><a href="blank-form.xlsx" download>blank-form.xlsx</a>: the Excel form without figures</li>
</ul>

<h2>Prove it yourself</h2>
<pre>git clone {REPO}
cd g702-g703-test-set
python check.py</pre>
<p><code>check.py</code> works out every figure again. It finds nothing wrong on the 12 right forms, and on the other 12 only the mistake in <code>labels.csv</code>. It needs nothing but Python. With openpyxl installed it reads the Excel files too.</p>

<h2>What is not in it</h2>
<p>No PDF files, no scans and no odd layouts. The forms are small, {min(map(len, lines.values()))} to {max(map(len, lines.values()))} lines. We chose the mistakes, so the set says nothing about how often each one happens in real life.</p>

<div class="pair">
<section>
<h2>Licence</h2>
<p>The data and the Excel files are under <a href="https://creativecommons.org/licenses/by/4.0/">CC BY 4.0</a>. Use them for anything, and name PayAppCheck as the source. The scripts are free to use without conditions (CC0).</p>
</section>
<section>
<h2>How to cite</h2>
<p>PayAppCheck (2026). <cite>{TITLE}</cite> [Data set]. {SITE}</p>
</section>
</div>
</main>
<footer>
<p>Made by <a href="https://payappcheck.com/">PayAppCheck</a>. We make and sell software for these forms. There is a <a href="https://payappcheck.com/guides/g702-g703-excel-template">free G702/G703 Excel template</a> and a <a href="https://payappcheck.com/check">pay application checker</a>.</p>
<p class="soft">The forms and the scripts were made with help from an AI tool, and check.py works out every figure again. AIA-style, not affiliated with the AIA. Test data, not legal or accounting advice.</p>
</footer>
</body>
</html>
"""
    (HERE / "index.html").write_text(page, encoding="utf-8", newline="\n")


if __name__ == "__main__":
    main()
