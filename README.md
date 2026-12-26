# KFG Ops dashboard

One page that shows the numbers in Mohamed's workbook, **KFG-Raw Data**, with no
figure of its own. Every number on it is read from that workbook, and nothing on
the page is allowed to invent, complete or compensate for anything the workbook
does not say.

## The page

`app.html` is the whole page. It is served by GitHub Pages at
https://mohamedfawzy-analytics.github.io/kfg-ops/app.html and reads its tables
from Supabase. It has four levels: Project, AM, TL and Agent. The day picker
filters every level; the period ends on the **last date in the GCA Target tab**,
not on the newest date anywhere in the workbook.

When the latest pull or the live reads cannot be verified, the dashboard hides
its figures. It does not ship a saved dashboard snapshot. The Weekly
Presentation is published separately from `KFG_WBR_Data.xlsx`.

The optional `Target`, `Targets`, or `تارجت` tab in the raw workbook has
`Metric` and `Target` headers on row 1. It must contain these nine rows:

| Metric | Unit | Default without the tab |
| --- | --- | ---: |
| AHT | seconds | 150 |
| GCA | % of each brand's AOV target | 100 |
| FTE | percent | 99 |
| Hold % | percent | 3 |
| Adherence | percent | 95 |
| Conformance | percent | 99 |
| Absenteeism | percent | 5 |
| Avg Responded Per Reply | seconds | 100 |
| Avg First Respond | seconds | 30 |

Use plain numbers or Excel percent cells for the percentage rows. The tab
sets dashboard thresholds and colours; it does not change how any figure is
calculated. Leave the per-day brand inputs in `GCA Target` unchanged. If this
tab exists but is incomplete or invalid, the pull stops and names the problem.

## Where the pull comes from

`.github/workflows/pull.yml` runs when he asks for it: his Refresh button dispatches
it, and nothing else does. It fetches the workbook from Drive and then runs one job
per table, each with its own timeout, so a slow table can only fail itself. Each importer lives in `pull/`:

| Table | Importer | Sheet tab |
| --- | --- | --- |
| Calls, AHT, hold, short calls per agent per day | `pull/agent_import.py` | Perf (calls, hold, logged, DN, short) and AHT (talk time, calls answered) |
| Brand orders, sales, GCA target | `pull/import_brand.py` | the brand tabs (Pizza Hut, Burger King, Kababji & FleyFley, Taco Bell, Subway, APB) |
| AHT by brand | `pull/brand_aht_import.py` | AHT |
| FTE per queue | `pull/fte_import.py` | FTE |
| Workforce: absence, adherence, conformance, occupancy | `pull/workforce_import.py` | Workforce |
| Operators: mistakes and cost | `pull/op_import.py` | the OB tabs |
| WhatsApp reply times | `pull/wa_import.py` | WhatsApp |
| Who reports to whom | `pull/roster_import.py` | Master Sheet |

The roster is the Master Sheet and only the Master Sheet: a person's name, team
leader and account manager are written from it on every pull, in place. The pull
never deletes a person and never invents a manager. If the sheet leaves someone
without a manager, the page shows them where the sheet puts them and the manager
level simply does not add up to the project until the sheet is corrected.

## His rules, as a gate

`pull/rules_test.py` holds every rule he has stated as a test, named in his own
terms. The `His rules` job runs it **before** any importer, and every importer
waits for it. If one rule fails the run stops: nothing is written, and the job
says which rule broke. After the importers run, `pull/gate.py` compares each
table's cards with the workbook; a mismatch keeps the last verified set instead
of publishing a wrong number.

So a change to the page or to the pull reaches him only if all thirteen rules
pass and every table's cards match the workbook.

## The rules themselves

1. Every sheet is joined on Login ID, never on a name.
2. GCA leaves out any order that also sits in the brand's OB tab.
3. GCA counts only Closed orders from Call Center (Default).
4. GCA counts one order once, at its highest subtotal.
5. AHT leaves CDM out of the numerator and the denominator.
6. AHT per skillset family matches his own figures.
7. FTE is per queue, 1 - L.H / (Required x 8), with no combined figure.
8. GCA is per brand, never one overall figure.
9. A brand with no calls on a day shows a dash, never the previous day's number.
10. AHT by brand follows his grouping: PH carries WS, KB carries FF, APB carries IHOP, SB is its own line.
11. Lower is better for AHT and the WhatsApp reply times, higher for GCA and FTE.
12. The published figures still equal the numbers he sent.
13. No agent or team leader carries orders the brand total does not have.

## Deployment inputs and diagnostics

The known-reference fixture and the PowerPoint template are owner-only Drive files, not part of this repository or its Pages build. Actions reads their locators from repository secrets, verifies the files against the locked input digests, and stops if it cannot confirm them. Public Actions output and issues give pass/fail status; private database diagnostics retain the details for up to seven days, with a bounded total size. Apply `db/private_diagnostics.sql` as the existing workflow database owner and verify it is inaccessible to ordinary site users before enabling the replacement workflows.
