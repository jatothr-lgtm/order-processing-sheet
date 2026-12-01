# Order Processing Sheet

**How much was ordered per Group this month?**

A static page that takes the **Proj vs SO** file and the month's **fill rate
report** and returns the *Orders Placed* sheet: one row per Group, one column
per month, in kg, with Grand Total Kgs and Grand Total Tons underneath.

Everything runs in the browser. No file is uploaded, there is no backend and
nothing is stored anywhere except master edits, which stay in the browser that
made them.

## Inputs

| Slot | Required columns | Notes |
|---|---|---|
| **1 · Proj vs SO** | `Month`, `Year`, `Item Group`, `item_parent`, `SO Qty` | Any number of months. Only the fill rate's month is used. |
| **2 · Fill rate** | `Sales Order Date`, `Stock Qty in KGS`, `Item Group`, `NEW MIS ITEM GROUP`, `Parent Item`, `Item Name` | The month comes from `Sales Order Date`. |
| **3 · Previous output** *(optional)* | An Orders Placed sheet: `Group` in column A, months across that row | Its history is kept and the new month is added (or replaces that month if already there). |

`.xlsx`, `.xlsm`, `.xls` and `.csv` are accepted. The header row is found
anywhere in the first 15 rows, column names are matched ignoring case, spaces
and underscores, and a workbook that holds both the Proj vs SO and fill rate
tabs fills both slots at once. When several sheets match, the largest is taken
and the others are offered in a dropdown.

Dates are read from the raw Excel serial in UTC. Text dates may be
`2026-09-30`, `30-09-2026`, `30/09/2026` (day first), `30-Sep-2026` or `Sep-26`.
A fill-rate line with kg but no readable `Sales Order Date` cannot be placed in
a month; those are left out and reported with their kg.

## The calculation

The month is the fill rate's month. Proj vs SO is read for that same month.

Beside the month, the Orders Placed sheet carries three more columns for the
month computed now — **`Proj vs SO kg`**, **`Fill rate kg`** and **`Maximum`** —
so each Group shows what both files say about it and the larger of the two next
to the figure the sheet reports. A dash means that file has no rule for the
Group: Gifting has no fill-rate rule, the pack-size rows have no Proj vs SO
mapping. `Maximum` is a live `MAX()` of the two cells, and all three total by
`SUM` under the Group rows. For October the Grand Total is 9,88,816 kg against a
Maximum of 9,89,346 — the 530 kg gap is Dried Fruits, where the fill rate counts
a few apricot and fig lines that Proj vs SO files elsewhere.

Both sides are worked out for every Group and **`Source` is a preference, not an
either/or**. A Group set to *Proj vs SO* takes `SO Qty` and drops to its
fill-rate rule only for a month Proj vs SO cannot answer — no mapping row, no
rows matched, or the month missing from the file altogether. A Group set to
*Fill Rate* does the reverse. The figure says which side answered it: hover a
cell for both numbers, and the **Workings** sheet has a column each for
`Proj vs SO kg`, `Fill rate kg` and `Answered by`.

Since SO kgs are what this sheet reports, every Group that Proj vs SO can answer
is set to *Proj vs SO*. Only the **pack-size rows** stay on the fill rate, because
Proj vs SO carries no pack size at all.

Grouping is deliberately generous: a Group takes every label that belongs to it
rather than the narrowest one, and a range with no natural home gets a Group of
its own (Other Snack Mixes) rather than being left out. Seeds is the clearest case — Other Seeds, Chia
Seeds *and* Seed Mix, plus the roasted seed snacks, which Proj vs SO files under
Savoury Mixes while the fill rate files them under its own Item Group `Seeds`
along with the rest of the range. Seed Mix keeps its own row too, so it is both
inside Seeds and under it. Almonds takes Roasted Almonds the same way, and
Dried Fruits takes the Masala Cranberry packs.

Whatever no Group claims goes into **`Others (not in any Group)`**, a row the
page adds after the Groups and counts in the Grand Total. It is computed, never
listed in the master, so a label nobody has written a rule for yet still lands
in the sheet instead of disappearing. With the October files:

| | kg |
|---|---|
| Group rows + `Others` | 9,20,850 — the Proj vs SO file's own total, to the gram |
| + Seed Mix inside Seeds | 29,279 |
| + the pack-size rows inside their parents | 38,687 |
| **Grand Total** | **9,88,816** |

**The Proj vs SO side** sums `SO Qty` over the Proj vs SO rows for that month whose
`Item Group` or `item_parent` matches the Group's mapping rows. A row that
matches more than one mapping row of the same Group counts once.

**The fill-rate side** sums `Stock Qty in KGS` over the fill-rate lines that match
**every** filled filter column (`Item Group`, `NEW MIS ITEM GROUP`, `Parent Item`,
`Item Name contains`). A cell listing several values separated by commas matches
**any** of them. Text is compared ignoring case and extra spaces, so
`Trail mix` matches `Trail Mix` and `Satva Mix ` matches `Satva Mix`.

**Item Name contains:** a number (`16` or `16 g`) means a pack size: that number
followed by g / gm / gms / gram, and not part of a bigger number. So
`Pillow Pouch 16 g` and `16g-Ladi` count, while `Pouch 160 g` and `1.16 g` do
not. Any other text is a plain "contains".

**Grand Total Kgs** is a plain `SUM` of every Group row and **Grand Total Tons**
is `ROUND(kg / 1000, 0)`, as in the history. The size rows sit inside their parent
row and are counted again in the total. For example, Makhana Roasted 20 g is
also in Makhana Roasted.

Values are kept unrounded (to the gram) and displayed as whole kg, so the total
is exact. Months carried over from a previous output keep the totals they had
there. A few of those were taken before rounding and differ from the sum of
their rows by a kg or two.

### The default master

Built from the `ops` and `ops nm1` tabs of the working file, with these
decisions:

| Group | Source | Rule |
|---|---|---|
| Berry Mix, Seed Mix | Proj vs SO | `Item Group` **or** `item_parent` = the Group (listed under both in `ops nm1`) |
| Dates, Munchies, Raisins, Pistachio, Walnut | Proj vs SO | `Item Group` = the Group |
| Almonds | Proj vs SO | `Item Group` in Almonds, Roasted Almonds — else NEW MIS ITEM GROUP in the same two |
| Dry Fruit Combo, Satva Mix, Trail mix, Mexican Peri Peri Snack Mix | Proj vs SO | `item_parent` = the Group |
| Gifting | Proj vs SO | `Item Group` = Gifting Range |
| Seeds | Proj vs SO | `Item Group` in Other Seeds, Chia Seeds, Seed Mix **or** `item_parent` in Roasted & Salted Pumpkin Seeds, Salted Edamame, Roasted Edamame Garlic & Soy — else NEW MIS ITEM GROUP in the first three |
| Desserts | Proj vs SO | `Item Group` in Healthy Desserts, Date Melts — else Item Group = Desserts |
| Apricot | Proj vs SO | `Item Group` = Apricots — else NEW MIS ITEM GROUP = Apricots |
| Fig | Proj vs SO | `Item Group` = Figs — else NEW MIS ITEM GROUP = Figs |
| Cashewnut Retail | Proj vs SO | `Item Group` = Cashew — else Item Group = Cashewnut and Parent Item in Premium W320 / Popular W400 / Premium W240 |
| Cashewnut Roasted | Proj vs SO | `Item Group` = Roasted & Flavoured Cashew — else Item Group = Cashewnut and Parent Item in Roasted and Salted Cashew (+ Airlines), Roasted Thai Chilli Cashew — **includes** the 50 g packs |
| Makhana Retail | Proj vs SO | `Item Group` = Makhana Raw — else NEW MIS ITEM GROUP = Makhana Raw |
| Makhana Roasted | Proj vs SO | `Item Group` = Roasted & Flavoured Makhana — else the same in NEW MIS ITEM GROUP — **all** sizes |
| Nut Mix | Proj vs SO | `item_parent` in Protein Nut Mix - Airlines, Nut Mix - Airlines — else the same Parent Items |
| Premium Panchmeva | Proj vs SO | `item_parent` in Premium Panchmewa Superfood (+ Airlines, + IRCTC) — else the same Parent Items |
| Tropical Savoury Snack Mix | Proj vs SO | `item_parent` = Tropical Savoury Mix — else Parent Item in Tropical Savoury Snack Mix / Tropical Savoury Mix |
| Dried Fruits | Proj vs SO | `Item Group` = Cranberries, `item_parent` in Masala Cranberry (+ Airlines) — else Item Group = Dried Fruits |
| Cashewnut Roasted 50 g | Fill Rate | NEW MIS ITEM GROUP = Roasted & Flavoured Cashew and Item Name has 50 g |
| Makhana Roasted 14 / 16 / 20 / 51 / 55 / 57 g | Fill Rate | Roasted & Flavoured Makhana and Item Name has that size |
| Other Snack Mixes | Proj vs SO | `item_parent` in Smokey BBQ Party Mix (+ Airlines), Fruit and Nut Mix, Sweet and Salty Mix, Falhari Mix, Protein Snack Mix Peri Peri / Salt & Vinegar — else the same Parent Items |
| Premium Nuts, Dry Fruit Mix Combo 18 g, Oudh Paan Snack Mix, Makhana Pasta | — | no rule, so 0 |
| Others (not in any Group) | Proj vs SO | everything the rows above do not claim — added by the page, not the master |

Fill-rate lines are included whatever their Workflow State or SO Status.

Corrections to `ops` as written:

- `Cashewnut` is an *Item Group* value in the fill rate. NEW MIS ITEM GROUP says `Cashew`.
- `Roasted & Flavoured Cashew` is a *NEW MIS ITEM GROUP* value, not a Parent Item.
- Proj vs SO's `Item Group` column uses the fill rate's **NEW MIS ITEM GROUP**
  vocabulary (`Healthy Desserts`, `Other Seeds`, `Gifting Range`, `Trail Mixes`,
  `Savoury Mixes`…), not the fill rate's own `Item Group` vocabulary. Gifting is
  therefore `Item Group = Gifting Range`; the `item_parent` column holds a stray
  one-row `Gifting` worth 1 kg, which is what the mapping used to match.
- The fill rate's Parent Item is `Tropical Savoury Snack Mix`, while Proj vs SO
  calls the same thing `Tropical Savoury Mix`; both are listed.
- `Premium Panchmewa Superfood - IRCTC` is a Parent Item of its own and belongs
  to Premium Panchmeva.

The "Roasted & Flavoured Makhana" written against Walnut, Mexican Peri Peri
Snack Mix and Seed Mix in `ops` is ignored: those Groups come from Proj vs SO.

### Coverage — why the Grand Total is not the fill rate's total

The Grand Total is a sum of the Group rows, not the fill rate's own total, and
three things separate them:

- **Proj vs SO Groups report SO Qty**, not fill-rate kg, so their lines leave the
  fill-rate total and come back as a slightly different figure.
- **Some rows are counted twice** on purpose: a size row sits inside its parent
  (Makhana Roasted 20 g is also in Makhana Roasted), and Seed Mix is inside
  Seeds as well as having its own row. That pushes the total up.
- **Lines no Group covers drop out.** A Parent Item renamed upstream, or a range
  nobody has a row for, simply vanishes — and looks exactly like a month with no
  sales.

The third one used to be silent, so nothing drops out any more: it goes into the
`Others (not in any Group)` row, which is counted in the Grand Total.

Under the output table, **`Others (not in any Group)` — breakup** lists that row
item by item, with a column for each file and a third for the larger of the two:

| Item Group | Parent Item | Proj vs SO kg | Fill rate kg | Maximum |
|---|---|---|---|---|

Inside that, **`n items inside, by Item Code`** folds out the items themselves —
Item Code, the full item name with its pack size, its Parent Item, and the same
three number columns. Item Code is the key there: both files carry it and it is
identical in the two (`Dry Fruit Mix_15-30191`), so an item lines up across them
whatever its name says. It is read when the file has it, so an export without an
Item Code column still works, just without that level.

At the label level, Parent Item is the key, because Proj vs SO's `item_parent`
and the fill rate's `Parent Item` are the same labels; the Item Group beside it is Proj vs SO's,
which is the fill rate's NEW MIS ITEM GROUP vocabulary, so one column serves
both files. An item only one file has still gets a line, with a dash against the
other — which is how a line that exists in orders but not in the fill rate, or
the other way round, shows itself. The row's own figure comes from one side
(Proj vs SO unless the month is only in the fill rate); the Maximum column is
there to be compared against it.

Both tables go to the output workbook as the **Coverage** sheet, with the row
counts from each file and the fill rate's three-way split underneath. Beside
it, **Pivot - Proj vs SO** and **Pivot - Fill Rate** hold each input file as it
is — every Item Group with its parents underneath, its own kg and row count, and
the Group that label is mapped to — so a Group can be read against its source
without opening the raw report. Each pivot's Grand Total is that file's own
total: 9,20,850 kg of SO Qty and 9,00,977 kg of Stock Qty in KGS for October.

A Group whose figure is far below the kg the fill rate carries under that
Group's own name also raises a check: that is what a mapping pointing at the
wrong column looks like.

The two columns are kept apart on purpose: a Proj vs SO mapping on `Item Group`
is checked against the fill rate's NEW MIS ITEM GROUP and one on `item_parent`
against Parent Item. NEW MIS "Roasted Almonds" sits inside Item Group "Almonds"
in the fill rate but is an Item Group of its own in Proj vs SO, so a looser
match would quietly hide it.

That is how **Roasted Almonds** was found: Smokey Almonds - Airlines and Roasted
and Salted Almonds, ~5,900 kg a month that the Almonds row excluded because
Proj vs SO files them under their own Item Group. They are folded into Almonds,
whose two sides now agree to within 115 kg (40,377 against 40,262 for Oct 2026).

As of Oct 2026 `Others (not in any Group)` is empty: the snack mixes that used to
sit in it — Smokey BBQ Party Mix (+ Airlines), Fruit and Nut Mix, Sweet and
Salty Mix, Falhari Mix and the two Protein Snack Mixes, ~6,500 kg — now have
their own **Other Snack Mixes** row. The residual row stays in the sheet at 0:
it is there for the next label nobody has thought of, not for a known gap.

## The master is editable

The **Master** tab has two tables: *Groups* (output rows, their order, source
and fill-rate filters) and *Proj vs SO mapping*. Edits apply at once and are
kept in that browser. **Download master** saves them as an `.xlsx` and **Upload
master** loads one back. Every output file also carries the master it was built
with, so an output can be uploaded as a master too. **Reset to default** returns
to [`master.js`](master.js); change that file to change the default for everyone.

Mistakes are flagged rather than turned into a silent 0:

- a filter value that appears nowhere in the uploaded file
- a Proj vs SO Group with no mapping
- a mapping that points at a missing Group
- a Group listed twice

## The output workbook

| Sheet | What it holds |
|---|---|
| **Orders Placed** | The Sheet1 layout: title, year labels, `Group` with `mmm-yy` months, one row per Group, then `Proj vs SO kg`, `Fill rate kg` and `Maximum` for the month computed now, with Grand Total Kgs (`SUM`) and Tons (`ROUND`) under every column |
| **Workings** | Each Group's rule, which side answered it, both sides' kg and the unrounded kg used |
| **Pivot - Proj vs SO** | That file as it is: `Item Group` → `item_parent` with SO Qty, row counts and the Group each label is mapped to |
| **Pivot - Fill Rate** | The same for the fill rate: `Item Group` → `NEW MIS ITEM GROUP` → `Parent Item` with Stock Qty in KGS |
| **Coverage** | `Others (not in any Group)` by label and by Item Code — each file's kg, the larger of the two, each file's row count — and the fill rate's three-way split |
| **Notes** | The files and sheets used, and every check raised on screen |
| **Master - Groups**, **Master - Proj vs SO** | The master used for this output |

## Files

| File | Role |
|---|---|
| `index.html` | The page |
| `calc.js` | Reading the inputs and the calculation. No DOM, so the same file is checked in Node |
| `master.js` | The default master |
| `reader.js` | Web Worker that parses workbooks off the main thread (≈45,000 fill-rate lines takes a few seconds). If it cannot start, the page parses on the main thread with the same code |
| `app.js` | Slots, master editor, preview, Excel export |
| `styles.css` | Light and dark |

[SheetJS](https://sheetjs.com) 0.18.5 reads and ExcelJS 4.4.0 writes, both from
cdnjs.

## Deploying

Static: no build, no dependencies, no environment variables.

On Vercel, import this repository with Framework Preset **Other**, no build
command, no output directory and the repository root as the root.
`vercel.json` sets the cache and security headers. Any static host works the
same way: serve the files as they are.

`styles.css`, `calc.js` and the worker load by relative path. If the app is
served under a sub-path and opened without its trailing slash, the page adds the
slash so those files still resolve.

Locally, serve the folder (for example `python3 -m http.server`) and open it.
The worker does not start from `file://`, but the page still works there,
parsing on the main thread.
