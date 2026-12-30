# Pay application test set: 24 invented G702/G703 forms

US contractors bill every month with two linked forms: a summary, usually called the G702, and a continuation sheet with one row for each part of the work, usually called the G703. The figures on them depend on each other. One wrong figure can send the whole bill back.

This is a small set for testing anything that reads or checks such forms: a parser, a spreadsheet, a script or an AI model. There are 12 invented projects and two forms for each. One adds up. Its twin holds one planted mistake, and `labels.csv` says which figure is wrong, what it should be, and which check fails.

Everything here is made up. No project, company or amount is real. The layout is AIA-style. It is not an AIA form, and we are not affiliated with the AIA.

The set has [a page of its own](https://ludvigbergerud.github.io/g702-g703-test-set/) with every form, what it tests and its files.

## What is in it

| File | What it holds |
|---|---|
| `data/json/` | One file for each form, without the answer |
| `data/csv/` | One file for each form, one printed figure in each row |
| `data/excel/` | The same forms, typed into a free Excel form |
| `data/forms.csv` | One row for each form: the summary and the column totals |
| `data/lines.csv` | One row for each line of work |
| `data/labels.csv` | The answers |
| `DATA.md` | Every field, and how the numbers hang together |
| `check.py` | Proves that the answers are right |

## Prove it

```
python check.py
```

It works out every figure again. It must find nothing wrong on the 12 right forms, and on the other 12 only the mistake in `labels.csv`. It needs nothing but Python. If openpyxl is installed, it reads the Excel files too.

`make.py` writes the whole `data` folder again, and `make_page.py` writes `index.html` from it.

## What it is not

The forms are small, 7 to 14 lines, and clean. There are no scans, no photos and no odd layouts. The mistakes were chosen by us. They say nothing about how often each one happens in real life.

## Who made it

PayAppCheck. We make and sell software for these forms, so we have an interest in them. The forms and the scripts were made with help from an AI tool, and `check.py` works out every figure again. The blank form is our [free G702/G703 Excel template](https://payappcheck.com/guides/g702-g703-excel-template). If you have a real one to check, there is a [pay application checker](https://payappcheck.com/check).

## Licence

The data, the Excel files and `blank-form.xlsx` are under [CC BY 4.0](https://creativecommons.org/licenses/by/4.0/): use it for anything, and name PayAppCheck as the source. The scripts are free to use without conditions (CC0). This is test data, not legal or accounting advice.
