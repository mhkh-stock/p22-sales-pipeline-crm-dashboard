# P22 — Sales Pipeline / CRM Dashboard: Full Documentation

I am Muhammad Hashir. I built this project as a sample delivery for a service I offer sales teams and small software companies: take one CRM deals export and answer, in numbers, where next month's revenue is, where deals leak out of the funnel, which reps, product lines, and sources actually close, why deals were lost, and what the next two months should bring.

This document explains the whole project in order. It covers the problem, the data, the build, the calculations, the checks, and the limits. Every number in this document comes from the code or the sample data in this repo. I checked each number before writing it.

One warning first. The company in this sample, "CitySoft Solutions", is fictional. All 156 deals are SAMPLE data. I generated them with a script in this repo. No real company, sales rep, or customer is involved. The analysis method is the real product here. The numbers only prove that the method works.

## 1. Overview

This project turns a file of CRM deals into a sales pipeline dashboard and forecast.

The input is one CSV file. Each row is one deal, with its created date, close or expected close date, rep, product line, source, current stage, lost stage and reason where relevant, and deal value. The outputs are:

- A 2-page PDF report with the headline, the funnel and its biggest leak, the rep leaderboard, a month-by-month table, a two-month forecast, product and source tables, lost reasons, and 4 recommendations.
- An Excel workbook with 8 sheets and live formulas, so the team can re-run it on next month's CRM export.
- A markdown findings report and a machine-readable JSON summary with every figure.
- Seven processed CSV files: all deals as read, plus summaries by stage, rep, month, product line, source, and lost reason.
- Two charts: the funnel by stage reached, and deals created with revenue won by created month.

The sample covers 6 months, Thursday 1 January to Tuesday 30 June 2026, which is 181 days. There are 156 deals across 6 reps, 5 product lines, and 4 sources. The snapshot date is 30 June 2026: 115 deals are closed and 41 are still open.

The key design choice is that every number is recomputed from the deals file. Nothing in the report is typed by hand. The funnel conversions, the win rates, the forecast, and even the names inside the recommendations are calculated from the data, so the same scripts follow whatever file they are built on.

The second design choice is that the same logic exists two ways, and the two must agree. The Python in `src/analyze.py` and the workbook's live formulas both compute the same totals from the same raw file. `src/checks.py` runs 2,636 checks across the raw data, the JSON, the processed CSV files, the markdown report, a LibreOffice recalculation of the workbook, the PDF, and the charts. A mistake in either path shows up as a failure.

There are honest exceptions to "nothing is typed". The company name "CitySoft Solutions" and the SAMPLE labels are written into the scripts. The stage probabilities are fixed planning weights. Section 12 states these plainly.

The tools are plain on purpose:

- Python 3.12 with openpyxl 3.1.2 for the workbook, reportlab 5.0.1 for the PDF, and matplotlib 3.8.4 for the charts, pinned in `requirements.txt`.
- CSV data from a CRM export. The scripts never log in to any CRM.
- LibreOffice and `pdfinfo` are needed only to run the checks, as section 9 explains.

There is no server, no database, no paid service, and no external API in this project.

## 2. Business problem

A sales manager watches total pipeline value. That one number cannot tell them whether revenue is stuck at qualification, dying in negotiation, carried by one rep, or coming from one source. It also cannot tell them how much of next month is already in the pipe.

So the manager guesses. The guess usually fixes the wrong thing: more leads when the real leak is negotiation, or pressure on every rep when one rep and one source explain the gap. Meanwhile the answer sits in the CRM export nobody has time to analyse properly.

The business question behind this project is:

> "Where is my next month's revenue?"

That gave me five requirements for the build:

1. **Show the funnel with conversion at every step.** Not just how many deals sit in each stage today, but how many reached each stage, and name the biggest leak.
2. **Show win rate overall and per rep, product, and source.** With deal counts beside every rate, so a rate on a small base is not mistaken for a lead to copy.
3. **Show average deal size and sales cycle.** A hard product line with big tickets is a different problem from an easy one with small tickets.
4. **Rank why deals were lost.** By count and by money, because the two rankings differ.
5. **Forecast next month deal by deal.** From expected close dates, with a run-rate beside it so the forecast can be checked, not just believed.

One more requirement sits under all five: the client must be able to re-run it. That is why the workbook carries live formulas instead of pasted values, and why every definition is stated in the workbook's Method sheet.

## 3. What it delivers

The deliverables are a 2-page PDF report and a live Excel workbook, backed by a markdown report, a JSON summary, seven processed CSV files, and two charts. Unlike some of my projects, the PDF, workbook, and charts are committed to this GitHub repo, so a buyer can see the finished delivery before ordering. Section 13 lists every file. The only local-only file is the LibreOffice recalculation copy the checks create.

**The PDF report** (`outputs/pipeline_report.pdf`, 2 pages, A4) carries, in order:

- **Headline.** 156 deals, PKR 117,175,000 total pipeline, 41 open deals worth PKR 31,925,000 (weighted PKR 16,441,250), 40 won of 115 closed (34.78%), PKR 26,135,000 revenue won, average deal PKR 751,122, average sales cycle 58.7 days for won deals.
- **The answer in one line.** July 2026's pipeline-based forecast is PKR 13,080,000 from 27 open deals, against a PKR 8,496,667 monthly run-rate. Weighted open pipeline covers 1.94x one month's won revenue.
- **Funnel chart and table.** 156 reached Lead, 141 Qualified, 112 Proposal, 77 Negotiation, 40 Won. Biggest leak: Negotiation to Won at 51.95%.
- **Rep leaderboard.** Bilal Ahmed leads on revenue won at PKR 6,625,000. Usman Tariq has the lowest win rate among reps with 10+ closed deals, 29.41%.
- **Month-by-month chart and table**, by created month, with the maturity warning in the data notes.
- **Forecast table.** July 2026 PKR 13,080,000 weighted, August 2026 PKR 3,361,250.
- **Product line and source tables.** ERP Implementation is hardest at 21.05% win rate. Website is the best source at 43.59%, LinkedIn the worst at 20.00%.
- **Lost reasons table.** Price too high leads on count with 19 lost deals. Timing — not now leads on money at PKR 13,100,000.
- **4 recommendations**, each built from the computed numbers.
- **Method note.** The definitions and the SAMPLE warning, stated in the report itself.

**The Excel workbook** (`outputs/pipeline_report_SAMPLE.xlsx`) has 8 sheets: Dashboard, Pipeline, Reps, Monthly Trend, Stages, Breakdown, Forecast, and Method. The Dashboard holds 19 KPI formulas plus top rep, lowest win rate, best source, worst product line, and biggest leak, all live over the Pipeline sheet. Section 8 describes each sheet.

**The markdown report** (`outputs/pipeline_report.md`) holds the same findings as text tables, including won revenue by close month and weighted open pipeline per rep, which the PDF only summarises.

**The JSON summary** (`outputs/summary.json`) holds every figure in machine-readable form: headline KPIs, funnel, stage snapshot, reps, months, products, sources, lost reasons, lost-at-stage counts, won revenue by close month, run-rate, forecast, coverage, and the 4 actions. The PDF is built from this file.

**The processed CSV files** (`data/processed/`) hold all 156 deals as read, plus one summary file each for stage, rep, month, product line, source, and lost reason.

**Checks.** `src/checks.py` runs 2,636 checks. All 2,636 pass on the sample, both as-is and after a clean-copy rebuild. Section 9 lists what they cover.

**Package note.** `PACKAGE-NOTE.md` describes how I sell this as a service, with three tiers. That file is about the offer, not the build, so I only mention it here and in the file list.

What this project does not deliver is just as clear. It does not run the client's CRM or talk to their customers. It does not change prices or discount rules. It is not a live dashboard that updates itself. Section 12 covers these limits in full.

## 4. Data

The data file is `data/raw/deals_SAMPLE.csv`. It is in this repo. It holds 156 SAMPLE deals for the fictional company CitySoft Solutions, created between 7 January and 29 June 2026, on 99 distinct days inside the 181-day window. Closed deals closed between 15 February and 30 June 2026. Open deals carry expected close dates from 1 July to 28 August 2026.

I generated the file with `src/generate_data.py`. The script uses random seed 20261118. Re-running it reproduces the identical CSV. I verified this in a clean copy: the regenerated file is byte-identical to the one in the repo. Anyone can regenerate the data and get the same numbers I report here.

The generator is built to behave the way a real pipeline usually behaves, so the analysis has a realistic shape to find. The design, stated openly:

- **Each deal walks the stages.** Lead to Qualified to Proposal to Negotiation, then Won or Lost. Dwell time per stage is drawn from a range: Lead 7–14 days, Qualified 10–20, Proposal 12–25, Negotiation 10–20. At each stage boundary the deal advances with probability 0.90, 0.88, 0.85, and 0.82 respectively, or is lost at that stage with a recorded reason.
- **A deal still walking at 30 June 2026 is open.** Its expected close date is drawn from the remaining dwell times. So the July and August forecast comes from expected close dates in the data, not from a typed number.
- **Win propensity differs by rep, product, and source on purpose.** Ayesha Khan has the highest rep propensity at 0.58 and Daniyal Raza the lowest at 0.24. ERP Implementation deals are the biggest and hardest to win. Referral has the highest source propensity at 0.52 and Cold Outreach the lowest at 0.26. The three propensities are averaged, scaled, and capped to give each deal its win probability at the final step.
- **Deal values differ by product line.** ERP Implementation runs PKR 800,000–2,400,000, down to Digital Marketing at PKR 100,000–400,000, rounded to the nearest PKR 5,000. In the sample, values run from PKR 115,000 to PKR 2,275,000, with a median of PKR 597,500.
- **Lost reasons depend on stage.** Early losses are mostly silence and timing. Late losses are mostly price and competitor. That is why the lost-reason ranking has a story.
- **Created dates tilt upward.** More deals are created later in the half year, which is why May and June cohorts are large and mostly still open.

I state the generator's shape openly for a reason. Propensity is the design, not the result. On only 156 deals the realised rates differ: Daniyal Raza, the lowest-propensity rep, actually shows the highest realised win rate, 55.56% on just 9 closed deals. Website is the best realised source at 43.59%, not Referral. The report always quotes realised rates, never propensities. On a real client's export, the pattern will be whatever their data says, and the same code will report it.

The CSV has 17 columns:

| Column | Meaning |
|---|---|
| `deal_id` | Deal key, DL-0001 to DL-0156. Unique. |
| `created_date` | Date the deal entered the pipe, `YYYY-MM-DD`. |
| `month` | Created month key, `YYYY-MM`. Always matches the created date prefix. |
| `close_date` | Date the deal closed Won or Lost. Empty for open deals. |
| `expected_close_date` | Expected close date. Open deals only. Its month is the forecast month. |
| `rep` | One of 6 sales reps. |
| `product_line` | One of ERP Implementation, Cloud Migration, Mobile App, Website Development, Digital Marketing. |
| `source` | One of Referral, Website, LinkedIn, Cold Outreach. |
| `stage` | Current or final stage: Lead, Qualified, Proposal, Negotiation, Won, or Lost. |
| `lost_at_stage` | Stage the deal was lost at. Empty unless Lost. |
| `lost_reason` | One of 6 reasons. Empty unless Lost. |
| `deal_value_pkr` | Deal value in PKR, integer, always positive in the sample. |
| `probability_pct` | Stage probability: Lead 10, Qualified 25, Proposal 50, Negotiation 75, Won 100, Lost 0. |
| `weighted_value_pkr` | Deal value times probability, rounded. |
| `sales_cycle_days` | Close date minus created date. Closed deals only. |
| `is_closed` | 1 if Won or Lost, 0 if still open. |
| `is_won` | 1 if Won, 0 otherwise. |

Totals across the 156 deals, recomputed from the CSV: PKR 117,175,000 total pipeline, 41 open deals worth PKR 31,925,000 with weighted value PKR 16,441,250, 115 closed, 40 won (34.78% of closed), 75 lost, PKR 26,135,000 revenue won, PKR 59,115,000 value lost. Average deal PKR 751,121.79. Average won deal PKR 653,375. Average sales cycle 58.7 days for won deals, 44.6 days for all closed, and 37.0 days for lost deals. Won cycles run 46–74 days. The current-stage snapshot is 2 Lead, 9 Qualified, 18 Proposal, 12 Negotiation, 40 Won, and 75 Lost.

The processed files in `data/processed/` are derived from this file by `src/analyze.py`: `deals_enriched.csv` with all 156 deals, and six summary files with 6 stage rows, 6 rep rows, 6 month rows, 5 product rows, 4 source rows, and 6 lost-reason rows. One honest note: `deals_enriched.csv` is byte-identical to the raw file. The analysis reads the deals and writes them back unchanged. The enrichment is in the summary files, not in that file.

`data/README.md` in this repo holds the data dictionary and the known quirks. This section repeats the essentials so the document stands alone.

For a real client, I replace this CSV with their CRM export in the same 17 columns and skip the generator. Group lists for reps, products, sources, months, and lost reasons are derived from the file itself, so a new value is included, never silently dropped. The company name and SAMPLE labels still need updating, and the checks pin the sample's values. Sections 10 and 12 explain this plainly.

## 5. Architecture / pipeline

The pipeline has five small scripts. Each script does one job.

```text
src/generate_data.py ──▶ data/raw/deals_SAMPLE.csv
        (seed 20261118)             │
                                    ▼
                             src/analyze.py ──▶ data/processed/*.csv (7 files)
                                    │            outputs/summary.json
                                    │            outputs/pipeline_report.md
                                    ▼
                        src/build_workbook.py ──▶ outputs/pipeline_
                                    │             report_SAMPLE.xlsx
                                    │             (8 sheets, live formulas)
                                    ▼
                        src/build_report.py ──▶ outputs/funnel_stage.png
                                                outputs/monthly_trend.png
                                                outputs/pipeline_report.pdf
                                                (2 pages)
src/checks.py ──▶ 2,636 checks over the data, JSON, CSVs, markdown,
                  LibreOffice workbook recalc, PDF, and charts
```

**Step 1: generate.** `src/generate_data.py` writes the SAMPLE CSV and prints the deal count, closed, won, open, and total pipeline. It is only needed to reproduce the sample. A real client's export takes its place, and this step is skipped. It must be skipped: run on a client file placed at the same path, it would overwrite the client's export with sample data.

**Step 2: analyse.** `src/analyze.py` reads the raw CSV and recomputes every figure: headline KPIs, the funnel and biggest leak, the stage snapshot, breakdowns by rep, month, product, and source, lost reasons, won revenue by close month, the run-rate, the forecast, coverage, and the 4 recommendations. It writes the seven processed CSV files, `outputs/summary.json`, and `outputs/pipeline_report.md`. It prints the headline as a quick sanity check.

**Step 3: build the workbook.** `src/build_workbook.py` reads the raw CSV and builds the 8-sheet workbook. The Pipeline sheet holds the deals. Every other sheet is live formulas over it. Section 8 describes the sheets.

**Step 4: build the report.** `src/build_report.py` reads `outputs/summary.json`, draws the two charts with matplotlib, and assembles the 2-page PDF with reportlab. It does not read the raw CSV itself. The JSON is its single source, so the PDF can never disagree with the analysis.

**Step 5: check.** `src/checks.py` recomputes everything from the raw CSV and compares the JSON, the processed CSV files, the markdown report, a LibreOffice recalculation of the workbook, the PDF, and the charts against that recompute. It runs the LibreOffice recalc itself on every run, so the check count is stable. It exits with a failure code if any check fails. Section 9 gives the details.

One design point runs through the build. The report text is assembled from computed values, not typed around them. The headline figures, the tables, the forecast month names, and the names and numbers inside the recommendations all come from variables the scripts calculated from the CSV. If the data changes, the report changes with it. The checks even scan the source for hard-coded sample phrases, so a typed-in label cannot creep back in.

There are honest exceptions, and I name them here rather than bury them. The company name "CitySoft Solutions", the SAMPLE labels, and the chart titles are written into the scripts. The stage probabilities are fixed. Some recommendation advice wording is fixed, with the names and numbers computed. Section 12 repeats this.

## 6. Database design

This project has no database and no SQL. I state that plainly instead of dressing up a flat file as a schema. The `.gitignore` mentions database files only as a general rule that rebuildable databases are never committed. No script here creates one.

The data model is one flat table, held three ways:

- **The raw CSV** (`data/raw/deals_SAMPLE.csv`) is the source of truth. One row per deal, 156 rows, 17 columns as listed in section 4. `deal_id` is the key. It is unique, and the checks enforce the DL-0001 to DL-0156 form on the sample.
- **The processed CSV files** (`data/processed/`) are the summary tables. Each summary row is one group: a stage, rep, month, product line, source, or lost reason, with the same measure columns. The group name is the key in each file.
- **The workbook Pipeline sheet** is the same deal table inside Excel: 156 deal rows in 20 columns. The first 17 columns mirror the CSV. Three helper columns are added by formula: `reached_qualified`, `reached_proposal`, and `reached_negotiation`, each 1 or 0. Those helpers are what make the funnel computable with simple sums.

Relationships are by value, not by foreign key. A deal's `rep`, `product_line`, `source`, and `month` values join it to its summary rows. There are no dimension tables. The group lists are derived from the distinct values in the file, with known sample values keeping their order and any new value appended, so a real client's new rep or product is never dropped from a breakdown.

Derived columns follow fixed rules, stated in section 7: `probability_pct` from stage, `weighted_value_pkr` from value and probability, `sales_cycle_days` from the two dates, `is_closed` and `is_won` from stage. In the CSV these arrive as values. In the workbook, weighted value, `is_closed`, `is_won`, and the reached helpers are live formulas, while probability and sales cycle stay values copied from the file. Section 12 notes what that means when a user edits the sheet by hand.

The checks enforce the shape in the data itself: valid stage, known rep, product, and source on the sample, month matching created date, positive value, probability matching stage, weighted value matching its formula, and the date and flag rules for won, lost, and open deals, row by row. A bad file fails the checks loudly instead of producing a quiet wrong report. The honest cost of no database is that nothing stops a bad file from being analysed in the first place. The analysis trusts the derived columns it is given. The checks are the guard, and they must be run.

## 7. Transformation & analysis logic

This section lists every calculation the scripts make, so the logic can be checked against the CSV.

### Definitions

- **Win rate = 100 × won / closed.** Open deals are not in the denominator. A deal still in the pipe has not been won or lost yet. Overall: 40 / 115 = 34.78%.
- **Weighted pipeline = deal value × stage probability.** Probabilities are planning weights: Lead 10%, Qualified 25%, Proposal 50%, Negotiation 75%, Won 100%, Lost 0%. They are not measured close rates. The workbook shows the unweighted value next to every weighted value so the reader can see both. Open weighted pipeline is PKR 16,441,250 on PKR 31,925,000 unweighted.
- **Sales cycle = close date − created date, in days,** for closed deals only. Open deals have no cycle yet. Won average 58.7 days, all-closed average 44.6 days, lost average 37.0 days. Deals that die, die faster than deals that win.
- **Average deal size** is total pipeline divided by deal count, PKR 751,121.79 overall. Average won deal size is revenue won divided by won deals, PKR 653,375.

### The funnel

A deal "reached" a stage if its current stage is that stage or later, or it was lost at that stage or later. Won deals reached every stage. Conversion is reached this stage divided by reached the previous stage. The biggest leak is the step with the lowest conversion.

| Stage reached | Deals | Conversion from previous | Share of all deals |
|---|---|---|---|
| Lead | 156 | 100.00% | 100.00% |
| Qualified | 141 | 90.38% | 90.38% |
| Proposal | 112 | 79.43% | 71.79% |
| Negotiation | 77 | 68.75% | 49.36% |
| Won | 40 | 51.95% | 25.64% |

Lost at stage: Lead 13, Qualified 20, Proposal 17, Negotiation 25. Those four counts sum to the 75 lost deals.

One reading warning belongs here, not buried in section 12. The Negotiation to Won conversion of 51.95% counts the 12 deals still sitting in Negotiation as not yet won. Of the 65 deals that reached Negotiation and have decided, 40 won and 25 lost, which is 61.5% of decided deals. Both numbers are true. They answer different questions. The funnel conversion is the right leak comparison across steps, because every step is measured the same way at the snapshot. It is not the final close rate of the negotiation cohort, which will rise as those 12 deals decide.

### Breakdowns

For every group — overall, each rep, each created month, each product line, each source — the analysis computes the same set: deals, pipeline value, open deals and value, weighted open, closed, won, lost, win rate, revenue won, value lost, average deal size, average won deal size, and average cycles. One shared function computes all of them, so no group is calculated differently from another.

Reps are ranked by revenue won for the leaderboard. The lowest-win-rate ranking only includes reps with 10+ closed deals, because small bases are noisy. Daniyal Raza's 55.56% sits on 9 closed deals and is excluded from that ranking. Usman Tariq is lowest among the ranked reps at 29.41%, 5 of 17 closed. Sana Malik has the best win rate among ranked reps at 36.84% and also holds the biggest weighted open pipeline, PKR 5,150,000.

Products and sources are ranked by win rate in the report tables. In the workbook, best source and worst product line are also picked by win rate, but only among groups with 10+ closed deals. On this sample every product and source has at least 18 closed deals, so the two rankings agree. On a smaller client file they could differ, and section 12 notes it.

Lost reasons are ranked by lost-deal count, with value lost beside the count. Price too high leads on count, 19 deals and PKR 11,930,000. Timing — not now leads on money, 16 deals and PKR 13,100,000. The report shows both columns so neither ranking hides.

### Months, run-rate, and forecast

Monthly trend is by created month. Win rate by created month is only meaningful for mature cohorts. Deals created in May and June 2026 mostly have not had time to close: June has 3 of 19 closed and 0 won so far, May 20 of 44 closed with 1 won. Their win rates read 0.00% and 5.00%. The mature cohorts, January to April, all win at 40–45%. Judging the team on June's created-month win rate would be judging deals that have not finished.

Won revenue by close month tells the real trend: January PKR 0, February PKR 0, March PKR 645,000, April PKR 4,620,000, May PKR 10,440,000, June PKR 10,430,000. No deals were won in January or February because a won deal needs 46–74 days in this sample. The first closes land in March.

The **run-rate** is average monthly revenue won over the last 3 created months in the file, April to June 2026 by close month: (4,620,000 + 10,440,000 + 10,430,000) / 3 = PKR 8,496,667 per month.

The **pipeline forecast** is the weighted value of open deals whose expected close date falls in the month. July 2026: 27 open deals, PKR 20,570,000 unweighted, PKR 13,080,000 weighted. Twelve of those 27 are already in Negotiation and 14 in Proposal, which is why the weighted figure is high. August 2026: 14 open deals, PKR 11,355,000 unweighted, PKR 3,361,250 weighted, mostly earlier-stage deals. No open deal is expected after August, because expected dates come from remaining dwell time after the 30 June snapshot. August being smaller is a horizon effect, not a demand drop.

**Pipeline coverage** is weighted open pipeline divided by run-rate: 16,441,250 / 8,496,667 = 1.94x. The open pipe already holds almost two months of typical winning.

### The four recommendations

The recommendations are built from the computed numbers, in this order:

1. **Fix the biggest leak step.** The lowest-conversion funnel step, with its rate and counts, plus how many deals were lost at Lead or Qualified. In the sample: Negotiation to Won at 51.95%, 40 of 77, and 33 deals lost at Lead or Qualified.
2. **Coach the lowest-win-rate rep.** Among reps with 10+ closed deals, against the top rep by revenue. In the sample: Usman Tariq at 29.41% against Bilal Ahmed at 33.33% with PKR 6,625,000 won. If no rep has 10+ closed deals, the recommendation says so and advises coaching on stage discipline instead of ranking noise.
3. **Attack the top lost reason.** By count, with its share of losses and value lost. In the sample: Price too high, 19 deals, 25.33% of losses, PKR 11,930,000. The advice sentence changes if the top reason is not price.
4. **Push the forecast month's pipeline.** Open deals expected, weighted forecast, run-rate, and coverage. In the sample: 27 deals, PKR 13,080,000 against PKR 8,496,667, coverage 1.94x.

The names, months, and numbers are computed. Some advice wording around them is fixed, as sections 5 and 12 state.

### The same logic in the workbook

The workbook computes the same totals with live formulas. Pipeline helpers derive weighted value with `ROUND`, `is_closed` and `is_won` from stage, and the three reached flags from stage and lost-at-stage. Group sheets use `COUNTIF`, `COUNTIFS`, `SUMIF`, `SUMIFS`, and `AVERAGEIFS` over Pipeline. The Stages sheet sums the reached helpers for the funnel and picks the biggest leak with `INDEX`, `MATCH`, and `MIN`. The Dashboard picks top rep with `INDEX` and `MATCH` on `MAX`, and lowest win rate, best source, and worst product line with `MINIFS` and `MAXIFS`, written with the `_xlfn.` prefix so both Excel and LibreOffice calculate them. The plain form shows an error in LibreOffice. Forecast and close-month tables match dates by month prefix with wildcard criteria such as `"2026-07*"`, which works because dates are stored as `YYYY-MM-DD` text.

## 8. Outputs

The project produces ten output files. All ten are in this GitHub repo, including the binaries, so the finished delivery can be seen before ordering. One more file exists in my local copy only: the LibreOffice recalculation copy the checks create. I state which is which for every file.

**In this repo:**

- **`outputs/pipeline_report.pdf`** — the deliverable. 2 pages, A4, about 108 KB. Headline, answer in one line, funnel chart and table, rep leaderboard, monthly chart and table, forecast, product and source tables, lost reasons, 4 recommendations, and method note. I confirmed the page count from the file itself.
- **`outputs/pipeline_report_SAMPLE.xlsx`** — the working report, about 39 KB. Eight sheets:
  - *Dashboard* — 19 KPI formulas (deals, pipeline, open and weighted open, closed, won, lost, win rate, revenue won, value lost, average deal sizes, average cycles, two forecast months, run-rate, coverage), then top rep, lowest win rate, best source, worst product line, and biggest leak, each with its value.
  - *Pipeline* — all 156 deals in 20 columns: the 17 input columns plus 3 reached-stage helper formulas. Weighted value, `is_closed`, and `is_won` are live formulas. Header row frozen.
  - *Reps* — 6 reps, 16 measure columns, live `COUNTIFS` / `SUMIFS` / `AVERAGEIFS` over Pipeline.
  - *Monthly Trend* — 6 created months in the same shape, plus won revenue by close month for the last 4 months, the run-rate, and a revenue-won-by-created-month bar chart.
  - *Stages* — the funnel with conversions and biggest leak, the current-stage snapshot with totals, and a deals-by-current-stage bar chart.
  - *Breakdown* — product lines and sources in the same 16-column shape.
  - *Forecast* — open deals, open value, and weighted forecast by expected close month, plus run-rate, weighted open pipeline, and coverage.
  - *Method* — how to read the workbook, the definitions, the maturity and small-base warnings, and how to re-verify.
- **`outputs/pipeline_report.md`** — the findings report as markdown. Headline, funnel, rep, month, close-month, forecast, product, source, and lost-reason tables, then the 4 recommendations.
- **`outputs/summary.json`** — the machine-readable summary. Every figure in the PDF, plus stage snapshot, lost-at-stage counts, and close-month revenue. The PDF is built from this file.
- **`outputs/funnel_stage.png`** — horizontal bar chart of deals that reached each stage, 1200 × 510 pixels. The same chart is embedded in the PDF.
- **`outputs/monthly_trend.png`** — deals created as bars and revenue won by created month as a line, 1200 × 510 pixels. Also embedded in the PDF. Read it with the maturity warning: May and June revenue by created month is near zero because those deals have not closed yet, not because selling stopped.
- **Seven processed CSV files** in `data/processed/` — `deals_enriched.csv` (156 deals, identical to the raw file), `stage_summary.csv` (6 rows), `rep_summary.csv` (6 rows), `monthly_summary.csv` (6 rows), `product_summary.csv` (5 rows), `source_summary.csv` (4 rows), and `lost_reason_summary.csv` (6 rows). These sit under `data/`, but they are outputs of the analysis, so I list them here as well as in the file structure.

**Built locally, not in this repo:**

- **`outputs/.recalc/pipeline_report_SAMPLE.xlsx`** — a LibreOffice-recalculated copy of the workbook. The checks create it on every run so they can read calculated formula values. The `.gitignore` excludes it. It is a verification artefact, not a deliverable.

Two gaps in the outputs, stated plainly. The PDF rep leaderboard has no weighted-open column, so Sana Malik's PKR 5,150,000 weighted open pipeline, the largest of any rep, appears only in the markdown report, the JSON, and the workbook. And the PDF has no current-stage snapshot table. That lives in the JSON, the stage summary CSV, and the workbook Stages sheet.

## 9. Data-quality checks

`src/checks.py` holds 2,636 checks. I ran it on the sample and all 2,636 pass. I also rebuilt the whole project from a clean copy without the binary outputs — generate, analyse, build workbook, build report — and all 2,636 checks passed there too. In that rebuild the regenerated raw CSV, all seven processed CSV files, the JSON, and the markdown report came out byte-identical to the copies in this repo. The rebuilt PDF, workbook, and charts differ in bytes, as binary files with timestamps and rendering metadata do, but the PDF is still 2 pages and every check on their contents passes.

The expected values are recomputed from the raw CSV at the top of the script, and every other artefact is compared against that recompute. The count is large because most checks run per deal row. That is deliberate: a single bad row fails by deal ID, not as a vague total mismatch.

The checks fall into seven groups.

**Raw file shape and per-row integrity (2,182 checks).** 156 deals. Columns exact and in order. Deal IDs unique and in DL-0001 to DL-0156 order. Then, for every one of the 156 deals: stage valid, rep, product, and source known, month matching created date, created date inside January to June 2026, value positive, probability matching stage, weighted value matching its formula, the won, lost, and open rules for flags, dates, lost fields, and reasons, sales cycle matching close minus created, and close date on or after created date.

**JSON summary (212 checks).** Every headline figure matches the recompute: deals, pipeline, open, weighted open, closed, won, lost, win rate, revenue won, value lost, average deal sizes, and average cycles. Funnel stages, reached counts, conversions, biggest leak step and rate, and monotonic decrease. Won plus lost equals closed, open plus closed equals total, weighted open not above open value. Four actions, naming the leak and the top lost reason. Run-rate as the April to June average and coverage from it. Each forecast month's deals, open value, and weighted value. Every rep, month, product, and source group matches the recompute, and each grouping sums back to the same headline totals. A regression check confirms the breakdowns cover every distinct value in the raw file, so a new rep, product, source, month, or lost reason can never be silently dropped. Stage snapshot and lost-reason sums reconcile to the totals.

**Processed CSV files (17 checks).** The enriched file has 156 rows and matching weighted sum. Each summary file has the right row count, and its deals and revenue won sum to the totals. Stage and lost-reason files have 6 rows each, and lost deals sum to 75.

**Markdown report (6 checks).** The report contains the deal count, total pipeline, revenue won, win rate, biggest leak step, and first forecast month, as recomputed.

**Workbook recalculation (193 checks).** The checks run LibreOffice themselves to recalculate the workbook, then read values, not formulas. The 8 sheet names in order. No error value anywhere in any sheet. All 19 Dashboard KPIs, plus top rep, lowest win rate, best source, worst product line, biggest leak, and leak rate. Every Pipeline weighted value, `is_closed`, and `is_won` against the CSV, and the reached-helper sums against the funnel. Stages funnel counts, conversions, leak label, and snapshot totals per stage. Reps and Monthly Trend rows against the JSON, Breakdown product and source rows, Forecast months, run-rate, weighted open, and coverage, and Monthly Trend close-month revenue and run-rate.

**PDF and charts (9 checks).** The PDF exists, is over 50 KB, and has exactly 2 pages by `pdfinfo`. Each chart exists, is a real PNG by its file signature, and is over 10 KB.

**README and package-note agreement (14 checks).** Both files exist, carry the deal count, win rate, revenue won, first forecast figure, and the SAMPLE label, and say the company is fictional. Three final checks confirm the generated-output scripts contain no hard-coded sample phrases, and that the README and package note state the exact check count, 2,636. If a check is ever added or removed, those fail until the stated count is updated.

What the checks do not cover, I should state. They pin the SAMPLE's expected values: 156 deals, the six rep names, January to June 2026, the April to June run-rate window, fixed Dashboard and sheet row positions, and a second forecast month. On a real client's file they fail by design until those expected values are updated. They need the built files: on a fresh clone the workbook, PDF, and charts are in the repo, but if they are deleted the checks crash instead of reporting cleanly, and without LibreOffice and `pdfinfo` installed the workbook and PDF checks cannot run. They check that the PDF exists, has 2 pages, and is large enough. They do not read every number in the PDF. And the markdown check looks for six key strings, not every table cell. The deep verification is on the data, the JSON, and the workbook formulas, which is where a wrong number would start.

## 10. How to run / reproduce

From a fresh clone of this repo, five steps reproduce the sample:

1. Clone the repo and move into its folder: `git clone https://github.com/mhkh-stock/p22-sales-pipeline-crm-dashboard` then `cd p22-sales-pipeline-crm-dashboard`. The clone already contains the raw SAMPLE CSV, the processed CSV files, the JSON, the markdown report, the workbook, the charts, and the 2-page PDF.
2. Install the pinned dependencies: `python3 -m pip install -r requirements.txt` (openpyxl 3.1.2, reportlab 5.0.1, matplotlib 3.8.4, verified with Python 3.12). The matplotlib pin matters: the older 3.6.3 has no Python 3.12 wheel, so a fresh install on Python 3.12 fails. The file says why.
3. Regenerate the SAMPLE data and run the pipeline: `python3 src/generate_data.py`, then `python3 src/analyze.py`, then `python3 src/build_workbook.py`, then `python3 src/build_report.py`. Seed 20261118 makes the CSV identical to the one in the repo. This rebuilds the processed files, the JSON, the markdown report, the 8-sheet workbook, the two charts, and the 2-page PDF.
4. Run the checks: `python3 src/checks.py`. Expect "2636/2636 checks passed" and "ALL CHECKS PASSED". The checks recalculate the workbook in LibreOffice themselves, so LibreOffice must be installed, and they use the `pdfinfo` tool to count PDF pages, so that must be installed too. The README's reproduce list does not mention these two tools. I state them here so a failure on a machine without them is not a surprise.
5. Open `outputs/pipeline_report.pdf`. The headline shows 156 deals, 34.78% win rate, and the July 2026 forecast of PKR 13,080,000. Then open the workbook Dashboard and change a deal value on Pipeline. The KPIs move, because they are live formulas.

For a real client, replace `data/raw/deals_SAMPLE.csv` with their CRM export in the same 17 columns and skip `generate_data.py`. Never run the generator on a client file at that path. It would overwrite the export with sample data. Then update the written-in sample values before trusting the outputs: the company name and SAMPLE labels in `src/analyze.py`, `src/build_workbook.py`, and `src/build_report.py`, and the expected values in `src/checks.py`. Until the checks' expected values are updated, they will fail on client data by design. That failure is the reminder to update them, not a sign the analysis is wrong. Group lists, months, and forecast months need no updating. They are derived from the file.

The workbook also needs care on a real file. Weighted value, `is_closed`, `is_won`, and the reached helpers are formulas, but probability, sales cycle, and dates are values copied from the CSV. Editing a deal's stage on Pipeline does not update its probability or cycle. Formula ranges cover exactly the rows the builder wrote, 156 deals in the sample, so rows added by hand below the data fall outside every formula. The honest route for next month is to export the new file and rebuild, or paste new deals inside the existing rows and check the ranges.

## 11. Results

These results describe the SAMPLE data. They show what the analysis surfaces. They are not claims about any real company, and the generator was shaped so these patterns could appear, as section 4 states openly.

**Next month is already mostly in the pipe.** July 2026's pipeline-based forecast is PKR 13,080,000 weighted from 27 open deals, against a PKR 8,496,667 monthly run-rate. Weighted open pipeline is PKR 16,441,250, which is 1.94x one month's won revenue. July depends on closing what is already in the pipe, not on finding new leads. That is recommendation 4, and it is the direct answer to the business question.

**The leak is at the end, not the start.** The early funnel is healthy: 90.38% of leads get qualified and 79.43% of qualified deals reach Proposal. Then conversion falls to 68.75% into Negotiation and 51.95% from Negotiation to Won. Only 40 of the 77 deals that reached Negotiation are won so far, with 25 lost there and 12 still open. Price objections dominate those late losses. Fixing negotiation discipline and price handling reaches further than buying more leads. That is recommendation 1. The 33 deals lost at Lead or Qualified are the second target: tighten qualification before spending on later stages.

**Revenue is carried by volume, and the next month runs through a different rep.** Bilal Ahmed leads on revenue won, PKR 6,625,000 from 12 wins, because he carries the most deals, 44. His win rate is 33.33%, near the team average. Sana Malik wins at 36.84%, the best among reps with 10+ closed, and holds the biggest weighted open pipeline at PKR 5,150,000. Usman Tariq is lowest at 29.41% with the second-biggest average deal size, PKR 862,273, so his losses are expensive. Coaching him first, paired with Bilal on live deals, is recommendation 2. Daniyal Raza's 55.56% is five wins on 9 closed deals. It is noise, not a lead to copy, and the report says so by ranking only reps with 10+ closed.

**The hardest product brings the most revenue.** ERP Implementation wins only 21.05% of closed deals, 4 of 19, but at an average deal of PKR 1,638,200 it still brings in the most revenue won, PKR 6,960,000, and the most value lost, PKR 25,150,000. Website Development is the volume engine: 40 deals, 48.39% win rate, PKR 5,395,000 won. Digital Marketing is small and weak: 28 deals, 28.00% win rate, PKR 2,070,000 won. The product decision is not "drop ERP". It is "protect ERP negotiations", because each one is worth more than four Website deals.

**Website leads fill the pipe with deals that close. LinkedIn fills it with deals that do not.** Website is the best source on both rate and revenue: 54 deals, 43.59% win rate, PKR 12,285,000 won, almost half of all revenue won. LinkedIn brings 41 deals but wins only 20.00%, PKR 3,455,000. Referral, designed with the highest propensity, realised 38.46%. Cold Outreach realised 35.00% with the biggest average won deal, PKR 905,714. Spend should follow Website and referral quality before LinkedIn volume.

**Price kills on count, timing kills on money.** Price too high is the top lost reason by count: 19 deals, 25.33% of losses, PKR 11,930,000. Timing — not now is top by money: 16 deals, PKR 13,100,000. Those timing deals may come back. They are not dead in the same way. A written price-objection script and discount-approval rule before the next negotiation is recommendation 3, and a dated follow-up list for the timing deals is the quiet second win.

**The trend is real, and the young cohorts must not be misread.** Won revenue by close month rose from PKR 645,000 in March to PKR 10,440,000 in May and PKR 10,430,000 in June. Created-month win rates for May and June read 5.00% and 0.00% only because those deals have not had time to close. The mature January to April cohorts win at 40–45%. August's forecast, PKR 3,361,250 from 14 deals, is smaller because no open deal is expected after August at the snapshot. It is a horizon effect. New deals created in July will refill it.

**The analysis held up two ways.** All 2,636 checks pass, as-is and after a clean rebuild. The Python and the workbook formulas agree on every total after a LibreOffice recalculation, with zero error values.

If this were a real client's report, my reading would be: protect the 12 July negotiations first, because July's number lives there; coach Usman Tariq on price handling with Bilal beside him; put the discount-approval rule in writing before the next ERP negotiation; shift effort from LinkedIn volume to Website and referral quality; and work the 16 timing losses as a follow-up list, not as dead deals. The next question would be whether expected close dates in the CRM are honest, because the whole forecast rests on them. Deal data alone cannot answer that, and I would not pretend it can.

## 12. Limitations & honest notes

I keep this section blunt. A client should know the edges before paying, not after.

- **SAMPLE data only.** CitySoft Solutions is fictional. The 156 deals are generated, seed 20261118, with rep, product, source, stage, and lost-reason effects built into the generator. The findings show the method working. They are not evidence about any real company.
- **Stage probabilities are planning weights, not measured close rates.** Lead 10%, Qualified 25%, Proposal 50%, Negotiation 75% are the team's standard weights. The weighted forecast is only as honest as those weights and the expected close dates. If July deals slip, July lands closer to the PKR 8,496,667 run-rate. The report shows unweighted value beside every weighted value so the reader can judge.
- **The funnel is a snapshot, not a cohort history.** There are no stage-entry dates, so stage duration cannot be measured, and open deals count as reached but not yet converted. Negotiation to Won reads 51.95% at the snapshot and 61.5% among decided deals. A CRM with stage history would support a true cohort funnel. This export does not.
- **Created-month win rates punish young cohorts.** May and June read near zero because their deals are still open. The report warns about this, but a reader who only scans the monthly table can still misread it. The monthly chart plots revenue won by created month, so May and June also look like a collapse that did not happen. Close-month revenue is the honest trend, and it is in the markdown report and workbook.
- **Small bases are noisy.** Daniyal Raza's 55.56% is 5 wins on 9 closed deals. The lowest-win-rate ranking excludes reps under 10 closed deals, and counts sit beside every rate, but product, source, and month rates have no such guard in the Python report. The workbook's best-source and worst-product cells do apply the 10+ rule. On a small client file the two could name different winners.
- **The analysis trusts derived columns.** `probability_pct`, `weighted_value_pkr`, `sales_cycle_days`, `is_closed`, `is_won`, and `month` are read from the CSV, not recomputed from stage and dates. If a client's export carries a wrong probability or cycle, the analysis uses it. The checks catch that on the sample, row by row, but only if they are run and their expected values updated.
- **Sample values are written into the scripts.** The company name, SAMPLE labels, and chart titles are constants. The period label is derived from the first and last created months, and assumes those months are the reporting period. The run-rate uses the last 3 created months. If a client file has a gap month, or wins closing after the last created month, the run-rate window follows the created months, not the calendar. Forecast months are whatever expected-close months appear, including a past month if the CRM dates are stale. The Dashboard shows only the first two forecast months.
- **The generator can destroy a client file.** `src/generate_data.py` overwrites `data/raw/deals_SAMPLE.csv` without asking. On a client engagement it must never be run after the export is placed there. The README says to skip it. I repeat it here because the cost of the mistake is the client's data.
- **Workbook edits are only partly live.** Weighted value, flags, and reached helpers are formulas. Probability, sales cycle, and dates are values, stored as text in `YYYY-MM-DD` form. Changing a stage does not update probability or cycle. Formula ranges are fixed at build time, 156 deals in the sample. New reps, products, sources, or months pasted into Pipeline do not get summary rows. Rebuild from the new export instead.
- **Ties go to the first row.** Top rep, lowest win rate, best source, worst product, and biggest leak all take the first match on a tie, in both Python and the workbook. A tie is reported as a single winner. Counts beside the values let the reader spot it.
- **Lost reasons are only as honest as the CRM.** The ranking counts what reps logged. "Price too high" can hide a weak proposal, and "Timing — not now" can hide a polite no. The report ranks the logged reasons. It cannot audit them.
- **No activity, cost, or margin data.** The export has no calls, emails, ad spend, discount given, or delivery cost. So the report can say LinkedIn wins least, but not what a LinkedIn deal costs to win, and it can say ERP revenue is biggest, but not whether ERP margin is. Source and product decisions should sit beside spend and margin data.
- **Checks pin the sample and need extra tools.** Expected values are the sample's numbers and sheet positions. LibreOffice and `pdfinfo` must be installed, which the README reproduce list does not mention. Deleted output files make the checks crash rather than fail cleanly. The PDF check confirms pages and size, not every number inside.
- **No CRM connection.** The client exports their deals. If the export is incomplete, or expected close dates are not maintained, the report and forecast are incomplete in the same places.
- **Pinned chart library.** `requirements.txt` pins matplotlib 3.8.4, a release with a Python 3.12 wheel. The older 3.6.3 pin fails to install on Python 3.12. The pin is deliberate and the file says why.

None of these limits break the core promise. The manager learns where next month's revenue is, where deals leak, who and what actually closes, why deals were lost, and what to fix first, with every number traceable to the deals file. The limits mark where this project ends and a bigger engagement would begin.

## 13. File structure

The repo on GitHub holds 25 files, including this document. I checked the repo contents directly before writing this list. The PDF, workbook, and charts are committed, so the finished delivery is visible in the repo. One more file exists in my local copy only: the LibreOffice recalculation copy. I mark it local-only below so the list is honest about both places.

```text
p22-sales-pipeline-crm-dashboard/
├── README.md                  Project summary, headline numbers,
│                              and reproduce steps
├── DOCUMENTATION.md           This document
├── PACKAGE-NOTE.md            Service tiers and what is not included
├── LICENSE                    Licence file
├── requirements.txt           openpyxl, reportlab, matplotlib, pinned
├── .gitignore                 Python, database, and recalc-copy rules
├── data/
│   ├── README.md              Data dictionary and known quirks
│   ├── raw/
│   │   └── deals_SAMPLE.csv   156 SAMPLE deals, Jan–Jun 2026
│   └── processed/
│       ├── deals_enriched.csv     All 156 deals as read
│       ├── stage_summary.csv      6 current-stage rows
│       ├── rep_summary.csv        6 rep rows
│       ├── monthly_summary.csv    6 created-month rows
│       ├── product_summary.csv    5 product-line rows
│       ├── source_summary.csv     4 source rows
│       └── lost_reason_summary.csv 6 lost-reason rows
├── outputs/
│   ├── pipeline_report.pdf    The deliverable: 2-page report
│   ├── pipeline_report_SAMPLE.xlsx
│   │                          8-sheet live-formula workbook
│   ├── pipeline_report.md     Findings report, all tables
│   ├── summary.json           Machine-readable summary
│   ├── funnel_stage.png       Funnel chart by stage reached
│   ├── monthly_trend.png      Monthly deals and revenue chart
│   └── .recalc/
│       └── pipeline_report_SAMPLE.xlsx
│                              LibreOffice recalculated copy for
│                              the checks (local-only)
└── src/
    ├── generate_data.py       Writes the SAMPLE CSV, seed 20261118
    ├── analyze.py             Recomputes every number; writes the
    │                          processed CSVs, JSON, and markdown
    ├── build_workbook.py      Builds the 8-sheet workbook with
    │                          live formulas
    ├── build_report.py        Builds the charts and 2-page PDF
    │                          from summary.json
    └── checks.py              2,636 checks over data, JSON, CSVs,
                               markdown, workbook recalc, PDF,
                               and charts
```
