# Weekly presentation: his deck, filled from the workbook

The Weekly Presentation tab and the Export button show one thing: Mohamed's own
25-slide WBR deck, with the numbers, labels, status colours and insight text of
the workbook he last uploaded.

Nothing is redrawn. The locked PowerPoint in the owner-only Drive folder **is** the deck - his
layout, fonts, pictures, charts and tables - and the build opens it, writes the
workbook's values into it and saves it. Geometry cannot drift, because it is
never rebuilt.

## How a run goes (`.github/workflows/wbr.yml`)

1. `pull/fetch_wbr.py` downloads the newest `KFG_WBR_Data` workbook from Drive
   and writes `/tmp/WBR.xlsx.json` beside it (name, Drive modified time, id).
2. `wbr/fill.py` fills the template:
   - metric rows, labels, targets, weeks and MTD from the Overview block
   - the KPI cards, the GCA cards, the calls/sales/OPs/FTE/WhatsApp tables
   - the AHT, GCA, conversion and quality tables and charts
   - the per-interval day table and the error-per-brand tables
   - the status colours as a fill+text pair, from each number, its target and
     the metric's direction
   - the insight sentences, written from the same workbook values
3. `pull/wbr_publish_pptx.py` publishes the file as row id = 2 of
   `public.wbr_deck` (Export reads it).
4. `wbr/pack_deck.py` renders that same file (LibreOffice -> PDF -> one JPEG per
   slide) into one self-contained page, published as row id = 1 (the tab reads
   it). The tab and the Export can never disagree: one is rendered from the
   other.

## What the build refuses

It exits non-zero and publishes nothing when:

- the template file is not the one it is locked to (`TEMPLATE_SHA256`) or its
  per-slide shape counts differ (`SHAPE_COUNTS`);
- the sheet's metric rows and the rows the deck draws differ (it names the
  missing labels);
- the sheet's KPI cards or dated day rows and the deck's differ;
- any status cell's fill or text colour disagrees with the number, its target
  and the metric's direction (`verify_colours`).

## Changing the deck

Upload the replacement privately and update the template secret and locked input digest, then update
`TEMPLATE_SHA256` and `SHAPE_COUNTS` in `fill.py` to match. If the new file adds
or moves a value, add it to the matching `sNN_*` function in `fill.py`; the
guards will say which slot no longer lines up.

The older HTML builder was removed. `gen_deck.py` remains because the final
Deck blocks step still calls it to write `wbr_blocks` and `wbr_meta`.
