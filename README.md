# Beyond the Balance Sheet

**Integrated three-statement financial modelling and financial performance analysis of Coffee Day Enterprises Limited (Cafe Coffee Day)**

Prepared by Roshani S

Historical period: FY2018 to FY2026. Forecast: FY2027 to FY2029. Main tool: Microsoft Excel.

**Skills shown:** financial modelling in Excel, linked financial statements, forecasting, working capital, ratio analysis, scenario and sensitivity analysis, model checks.

**Additional case study:** financial distress, the MACEL receivable and a turnaround plan.

[![Cover slide](assets/slide_preview.png)](pdf/Coffee_Day_Presentation.pdf)

**Start here:** [slides (PDF)](pdf/Coffee_Day_Presentation.pdf) | [report (PDF)](pdf/Coffee_Day_Analyst_Report.pdf) | [Excel model](Coffee_Day_Financial_Model.xlsx)

## Main question

Coffee Day Enterprises reported a profit after tax (PAT) of Rs 210 crore in FY26 and reduced its borrowings from Rs 7,213 crore in FY19 to Rs 579 crore in FY26, a reduction of approximately 92%. However, the reduction in debt does not necessarily indicate a complete financial recovery.

**Has the company really recovered?**

## Main findings

| | FY19 | FY24 | FY26 |
|---|---|---|---|
| Revenue (Rs cr) | 4,264 | 1,013 | 1,116 |
| EBITDA margin | 13.5% | 16.5% | 12.1% |
| Profit before exceptional items (Rs cr) | 28 | 111 | (48) |
| Borrowings (Rs cr) | 7,213 | 1,159 | 579 |
| Equity excluding MACEL dues (Rs cr) | 2,300 | (140) | (98) |

1. **The cafes make operating money.** FY26 EBITDA was Rs 136 crore, and margin improved in the first half of FY27.
2. **FY26 PAT is mostly one-off.** Before exceptional items there was a loss of Rs 48 crore.
3. **The biggest risk is one receivable.** The consolidated balance sheet carries Rs 3,254 crore due from MACEL, a promoter-linked company. That is more than total equity. Total dues, including those owed to a joint venture, are Rs 3,357 crore.
4. **In all three FY29 scenarios modelled, operating cash generation is insufficient to cover the assumed debt service.** FY29 debt service coverage (DSCR) is 0.66x (Base), 0.15x (Downside) and 0.58x (Recovery). The Base case needs Rs 30 crore of outside money.
5. **With four actions, Base DSCR would be about 1.06x after tax** (0.66x before the plan, 1.21x before tax on the savings). This depends on completing a loan settlement that is not fully funded and on meeting every cost target.

**Comparability:** FY19 is not fully comparable with later years. Sical Logistics, Way2Wealth and Global Village left the group, and FY19 revenue of Rs 4,264 crore was later restated to Rs 3,569 crore for discontinued businesses. This project uses the figure first reported. EBITDA margins before and after FY20 are also not directly comparable, because lease accounting (Ind AS 116) moved most rent out of EBITDA. EBITDA less lease payments, a measure used in this project and not a standard one, was about Rs 54 crore in FY26, against EBITDA of Rs 136 crore.

## Files

| File | Contents |
|---|---|
| [Coffee_Day_Financial_Model.xlsx](Coffee_Day_Financial_Model.xlsx) | The Excel model, in three sections (see below) |
| [Coffee_Day_Analyst_Report.docx](Coffee_Day_Analyst_Report.docx) | Analyst report: one-page summary, ten finding-led sections, references and a nine-year appendix |
| [Coffee_Day_Presentation.pptx](Coffee_Day_Presentation.pptx) | 15-slide animated presentation with speaker notes |
| [pdf/](pdf) | PDF copies of the report, slides and dashboard |
| [scripts/](scripts) | Python and JavaScript used to build the files |

## How the workbook is organised

| Section | Sheets |
|---|---|
| 1. Main financial model | Dashboard, Income_Statement, Balance_Sheet, Cash_Flow, Assumptions, Model_Base, Scenarios, Checks |
| 2. Supporting schedules | Ratios (12 main ratios), Half_Year_Build, Other_Data, Model_Downside, Model_Recovery, Sources |
| 3. Additional case study | Timeline, Distress, Red_Flags, Turnaround |

## What is reported and what is assumed

| Type | What it covers |
|---|---|
| Reported | FY18 to FY26 annual reports and the first half of FY27 (unaudited) |
| My estimates | Second half of FY27, FY28 and FY29 in the Base, Downside and Recovery cases |
| My targets | The four turnaround actions |
| Hypothetical tests | MACEL write-off and partial recovery of the land advance |

None of the forecasts or targets is company guidance.

## Using the Excel model

- Change the scenario in the yellow cell on the **Dashboard** (Base, Downside or Recovery).
- Change any yellow cell in **Assumptions**. The three statements and charts update.
- Example: change FY28 and FY29 Base growth from 6% to 4%. FY29 EBITDA falls from Rs 185 crore to Rs 178 crore, and the funding need rises from Rs 30 crore to Rs 36 crore.
- Look at **Checks**. Arithmetic should say `ALL OK`. The funding test is separate: `FUNDING REQUIRED` is a finding, not an error.

## Charts

![Equity with and without MACEL dues](assets/equity_macel.png)
![Borrowings](assets/borrowings.png)
![Scenarios](assets/scenarios.png)

## Data and limitations

- Data comes from the company's annual reports (FY18 to FY26) and its unaudited half-year results to September 2026. Page references are in the workbook.
- The FY20 to FY26 accounts are audited financial statements that carry a **disclaimer of opinion**. This is not the same as unaudited accounts: the auditors reported on them, but could not obtain enough evidence to give an opinion. The numbers are therefore not assured. The checks in the workbook test arithmetic, not the accuracy of the company's figures.
- FY27 is H1 actual (unaudited) plus an H2 forecast.
- Forecast tax is a simple 25.17% of profit before tax, with no tax in a loss year. Old tax losses are ignored, so the real tax bill may be lower.
- External funding in the model is unarranged. No lender has agreed to it.
- The two sensitivity tables are illustrative. They do not rerun the full model.
- FY28 and FY29 loan repayments are assumptions, because the repayment plan of Coffee Day Global is not public.
- This is an independent student project based on public filings. It is not affiliated with or endorsed by Coffee Day Enterprises, and it is not investment advice.

## Rebuilding the files

```
pip install openpyxl python-docx matplotlib
npm install pptxgenjs
python scripts/source_data.py       # checks the data against reported totals
python scripts/build_workbook.py
python scripts/finish_workbook.py Coffee_Day_Financial_Model.xlsx    # then open the file in Excel and save it, so values are calculated
python scripts/build_report.py      # then export to PDF, run update_contents.py on it, and build again if page numbers changed
python scripts/export_values.py
python scripts/export_deck_data.py       # reads the slide figures from the workbook
python scripts/build_slide_art.py        # draws the slide backgrounds from workbook figures
node scripts/build_presentation.js
python scripts/animate_presentation.py   # adds fonts, transitions and animations
```
