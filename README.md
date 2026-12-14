# excel-boq-automation

Pricing a bill of quantities in Excel by hand is mostly copying: quantities
and rates go in, amounts get typed or pasted, subtotals get summed, then
contingency and GST get worked out on the summary page. Every copy is a
chance to paste a value where a formula should be, and then the total
quietly stops updating when a rate changes.

I built this to take that copying away. It reads a priced BOQ from a CSV
file and writes a formatted Excel workbook where every amount, subtotal
and total is a live formula. Change a rate in Excel and the grand total
moves. Nothing is pasted as a value except the quantities, the rates, and
the two percentage inputs.

## What it does

- **One sheet per trade, plus Cover and Summary.** Each trade sheet has
  item, description, unit, quantity, rate, amount and status columns,
  with a subtotal at the bottom. The Summary pulls each subtotal across
  with a formula, so there is one source of truth per trade.
- **Live formulas everywhere.** An amount cell holds
  `=IF(E5="","",ROUND(D5*E5,2))`, not a number. Subtotals are `SUM`
  over the item amounts. Contingency and GST are formulas driven by two
  named inputs, `ContingencyPct` and `GSTPct`, which sit in yellow cells
  on the Summary sheet.
- **Unpriced items are flagged, not hidden.** Leave the rate blank in the
  CSV and the item shows as Unpriced on its sheet, stays out of the
  subtotal, and the Summary notes how many unpriced items each section
  has. A rate of 0 is different: that means priced at nil, included
  elsewhere, and it counts as priced.
- **Formatting that is ready to send.** Header shading, borders, SGD
  number formats, yellow input cells, frozen header rows, filters,
  print titles, A4 fit-to-width page setup and page numbers in the
  footer. Trade sheets print landscape, Cover and Summary portrait.
- **A cover sheet with the total in words.** Tender summaries state the
  total in words as well as figures, so the cover does both. The words
  are written when the file is built, and the cover says plainly that if
  you change rates afterwards you need to rebuild or update that line.
- **A checker.** `check` reads a built workbook back and verifies every
  amount formula, every subtotal range, the Summary links and the named
  inputs against the CSV it came from. It cannot read computed totals
  out of the file, because openpyxl writes formulas without cached
  results, so it checks the formulas and reports the total they will
  produce.
- **Forgiving CSV input.** Column aliases (`qty`, `price`, `section`,
  `desc` and friends), thousands separators and `SGD` prefixes in numbers
  are accepted. Blank trade, description, unit or quantity, negative
  numbers and non-numeric rates are errors that name the line.

## The sample

`data/sample_boq.csv` is a made up BOQ for the same fictional project I
use in my other repos: a 4-storey residential block, 48 units. It is an
extract, not a whole BOQ: 30 items across 6 trades, and one item,
kitchen cabinets, deliberately left unpriced so the flagging shows.

With 5% contingency and 9% GST (the Singapore rate), the totals are:

| Section | SGD |
| --- | ---: |
| Preliminaries | 338,656.00 |
| Substructure | 410,074.90 |
| Concrete works | 515,731.28 |
| Masonry and walls | 326,849.62 |
| Finishes | 474,173.64 |
| Services | 1,417,920.00 |
| Subtotal | 3,483,405.44 |
| Contingency 5% | 174,170.27 |
| Total before GST | 3,657,575.71 |
| GST 9% | 329,181.81 |
| Grand total | 3,986,757.52 |

In words: three million nine hundred eighty-six thousand seven hundred
fifty-seven Singapore dollars and fifty-two cents only. Services is the
biggest section because it carries two passenger lifts at SGD 168,000
each plus per-unit electrical, plumbing and air conditioning for 48
units. The ready-built workbook is in `examples/sample_priced_boq.xlsx`
and the same totals are in `examples/sample_totals.txt`.

## How to run it

You need Python 3.10 or newer and openpyxl.

```bash
pip install -r requirements.txt

# Build the sample workbook
python -m excel_boq_automation build data/sample_boq.csv \
  -o priced_boq.xlsx \
  --project "Proposed 4-storey residential block, 48 units (sample)"

# Check the workbook against its CSV
python -m excel_boq_automation check data/sample_boq.csv priced_boq.xlsx

# Print totals without building anything
python -m excel_boq_automation totals data/sample_boq.csv

# Start your own BOQ from a template
python -m excel_boq_automation template my_boq.csv
```

Options: `--contingency` and `--gst` take percentages (defaults 5 and 9),
`--project` sets the title on the cover and sheets, and `--date` sets the
cover date as YYYY-MM-DD. Bad input exits with code 2 and says which line
is wrong. A failed check exits with code 1 and lists every problem.

The CSV needs a header row. The full form is:

```csv
trade,ref,description,unit,quantity,rate
Concrete works,3.02,Grade 32 concrete in suspended slabs,m3,583.20,168.50
Finishes,5.06,Kitchen cabinets and worktop per unit,no,48,
```

## How it is put together

- `excel_boq_automation/model.py` reads the CSV and does the money maths
  in Decimal, rounding each line to cents the same way the Excel formula
  does, so the printed totals match what Excel will show.
- `excel_boq_automation/builder.py` writes the workbook with openpyxl:
  trade sheets, Summary, Cover, styles, print setup, named ranges.
- `excel_boq_automation/verify.py` is the checker described above.
- `excel_boq_automation/words.py` turns the grand total into words.
- `excel_boq_automation/cli.py` is the command line.
- `scripts/make_examples.py` rebuilds the example workbook and totals.

## Tests

```bash
python -m unittest discover -s tests
# or, with pytest installed:
python -m pytest
```

30 tests, all passing. They cover CSV parsing and its error cases, the
totals chain, sheet naming (banned characters, 31 character limit,
duplicate and reserved names), the formulas and formatting in the built
workbook, the checker catching a tampered formula, the number-to-words
conversion, and the CLI round trip.

One bug the tests caught while I was building this: the contingency and
GST input cells originally sat in rows that the total rows were later
written over, so the grand total formula replaced the contingency input.
The workbook looked fine and the checker passed, because the named range
still existed, it just pointed at a formula. There is a regression test
now that reads the input cells back and checks they still hold 5 and 9.

## Honest limits

- This builds a priced BOQ workbook. It does not measure quantities, pick
  rates, or check a rate against the market. The sample rates are made
  up for a fictional project.
- The total in words is fixed at build time, as noted on the cover. Excel
  has no built-in number-to-words function, so it cannot update itself.
- Amounts round per line to cents, then subtotals sum the rounded lines.
  That is the usual BOQ convention, but it means a subtotal can differ by
  a cent or two from rounding the unrounded sum.
- One currency, SGD formatting. The GST rate is an input, so another
  rate or another tax works, but the labels still say GST.
- Very long trade names are truncated to fit Excel's 31 character sheet
  name limit. The full name still shows in the sheet title and Summary.
- The checker verifies formulas against the CSV. It does not open the
  file in Excel, so it cannot promise Excel will not complain about
  something else. The sample workbook is built by the same code path the
  tests exercise.

## Licence

MIT. See LICENSE.
