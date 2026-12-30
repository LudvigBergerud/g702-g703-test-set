# The fields, and how the numbers hang together

Amounts are US dollars with cents. Read them as decimals, not as floating point numbers. In the CSV and JSON files the names are the same.

## How the numbers hang together

**Each line of work (G703).** The columns have letters.

* G = D + E + F. Work from before, plus work this period, plus materials stored now.
* Percent complete = G divided by C. This column has no letter.
* H = C minus G. What is left of the line.
* D = last month's D plus last month's E, for the same line. What was new last month is old this month. Stored materials are not in it.

**The totals row.** The total of each column, C to H, is the sum of its lines.

**The summary (G702).** The lines have numbers.

* Line 3 = Line 1 + Line 2. The first contract, plus or minus the change orders.
* Line 2 = change order additions minus change order deductions.
* Line 4 = the total of column G.
* Line 5 = Line 5a + Line 5b. The part held back, called retainage. 5a is the rate times the total of D and E. 5b is the rate times the total of F.
* Line 6 = Line 4 minus Line 5.
* Line 7 = Line 6 of the previous application.
* Line 8 = Line 6 minus Line 7. The payment due now.
* Line 9 = Line 3 minus Line 6. What is left to pay, with the retainage.

**Between the two forms.** The total of column C = Line 3. The total of column G = Line 4.

Half a cent is rounded up. Percent complete has two decimals.

## Fields for each form (`forms.csv`, and the top level of each JSON file)

| Field | Meaning |
|---|---|
| `form_id` | `form-01` to `form-24` |
| `project`, `contractor`, `owner` | Invented names. The owner is whoever the form is billed to |
| `application_no`, `period_to`, `currency` | Number in the series, last day of the period, always USD |
| `total_c` to `total_h` | The printed totals row |
| `change_order_additions`, `change_order_deductions` | The change order list, both as positive amounts |
| `line_1_original_contract_sum` to `line_9_balance_to_finish` | The printed summary |
| `retainage_rate_percent` | 10 means 10 percent. One rate for the whole form |
| `previous_line_6` | Line 6 of the previous application. 0 on a first application |

## Fields for each line (`lines.csv`, and `lines` in each JSON file)

| Field | Meaning |
|---|---|
| `item_no`, `description` | Item number (`CO1` and so on is a change order) and the work |
| `c_scheduled_value` | C, the agreed price of the line. Below zero for a credit |
| `d_previous` | D, work from previous applications |
| `e_this_period` | E, work this period |
| `f_stored` | F, materials stored now, not yet in D or E |
| `g_total` | G, completed and stored to date |
| `percent_complete` | 60 means 60 percent |
| `h_balance` | H, balance to finish |
| `previous_d_plus_e` | D + E of this line on the previous application |

Some forms also have a column I, for retainage line by line. It is not used here, because each form holds one rate for the whole contract.

## One form in one CSV file (`data/csv/`)

One printed figure in each row, for comparing with what a program has read.

| Field | Meaning |
|---|---|
| `item_no` | The line of work. Empty for the summary, the totals and the names |
| `field` | The name of the field, as above |
| `value` | What the form says |

## The answers (`labels.csv`)

| Field | Meaning |
|---|---|
| `ties` | `yes` or `no` |
| `twin` | The other form of the same project |
| `check_that_fails` | The one check in `check.py` that does not hold |
| `item_no` | The line with the mistake, if it is on a line |
| `wrong_field`, `printed`, `correct` | The wrong figure, and what it should be |
| `what_happened` | The mistake in one sentence |

| `check_that_fails` | Form |
|---|---|
| `row_percent` | `form-02` |
| `row_total` | `form-03` |
| `row_balance` | `form-05` |
| `column_total` | `form-08` |
| `column_c_to_line_3` | `form-09` |
| `column_g_to_line_4` | `form-12` |
| `retainage_on_work` | `form-14` |
| `change_orders_to_line_2` | `form-15` |
| `line_7_previous` | `form-17` |
| `column_d_previous` | `form-20` |
| `line_8_payment_due` | `form-22` |
| `line_9_balance` | `form-23` |

`check.py` also tests Line 3, Line 5, Line 5b and Line 6. No mistake is planted there.

The figures after a mistake follow from it, as they do in a spreadsheet. If G is wrong on a line, the total of G and Line 4 are worked out from the wrong G. So exactly one check fails on each wrong form. A program that compares more things than `check.py` can report a second one beside it. That is not a false alarm.

Every planted mistake in money is larger than one dollar, and the wrong percent in `form-02` is 6 points off, so a program that forgives rounding should find them too.

## The Excel files

* Formulas are kept. Where the mistake stands in a formula cell, the wrong figure is typed over the formula.
* The sheet `Other figures` holds what this Excel form has no room for: the change order additions and deductions, which a real G702 shows in its change order summary, and the figures from the previous application. The mistakes in forms 15, 17 and 20 can only be proved with it.
* The form has a check row of its own under Line 9. It is filled when a spreadsheet program opens the file, and it gives some of the answers away. Leave it out if you test a program that reads text.
