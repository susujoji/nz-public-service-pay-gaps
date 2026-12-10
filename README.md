# NZ Public Service Pay Gaps

An Excel analysis of gender and ethnic pay gaps across New Zealand Public Service agencies, using official Workforce Data from Te Kawa Mataaho Public Service Commission (PSC).

**Workbook:** [`outputs/NZ_Public_Service_Pay_Gaps.xlsx`](outputs/NZ_Public_Service_Pay_Gaps.xlsx)

![Dashboard](images/dashboard.png)

## The question

Which Public Service agencies have the largest gender pay gaps, and are gender and ethnic pay gaps in the Public Service closing?

## Key findings (as at 30 June 2026)

- **The Public Service gender pay gap is 5.2%,** the lowest since records began in 2000. It has fallen by **13.3 percentage points**, from 18.6% in 2000, and dropped 0.7 points in the last year.
- **Gaps vary widely between agencies:** from **22.5% at Crown Law** and 20.1% at Defence down to **-5.5% at the Social Investment Agency**, where women are paid more on average than men.
- **25 of the 35 agencies that report a gap sit above the Public Service figure.** The overall gap is lower because some very large agencies have small or negative gaps: Corrections (-3.5%, 11,442 staff) and Oranga Tamariki (-5.3%, 4,899 staff).
- **Ethnic pay gaps are larger than the gender gap:** the Pacific pay gap is 16.6%, the Asian pay gap 12.7% and the Māori pay gap 4.8%. The Māori gap has more than halved since 2000 (13.0%).
- **Gender and ethnicity combine:** Pacific women have the lowest average salary ($89,000), compared with $115,900 for European men.
- **On a median basis** the Public Service gap (2.6%) is half the gap for the whole NZ workforce (5.3%, Stats NZ).

## Method

1. **Data:** I downloaded four CSV files from PSC's 2026 Workforce Data release (listed below) and kept them unchanged in `data/raw/` and on the `Raw_Data` sheet.
2. **Cleaning (Python, pandas):** I stacked them into one tidy table of 1,095 rows (one row per year / agency / gap type) and put it on `Clean_Data` as an Excel Table. Every step is recorded with its reason on the `Cleaning_Log` sheet. Suppressed values are flagged, not deleted.
3. **Analysis (Excel formulas):** every number on the analysis sheets is a live formula that reads `Clean_Data` through named ranges. The formulas include `AVERAGEIFS`, `SUMIFS`, `COUNTIFS`, `INDEX/MATCH`, `RANK.EQ` with a `COUNTIF` tie-break, and `IF`/`IFERROR`. The agency ranking re-sorts itself if the data changes.
4. **Presentation:** conditional formatting (a colour scale on gaps, with agencies above the Public Service gap highlighted), a dashboard with three headline figures and four charts, and a hand-built pivot table (`My_Pivot`).
5. **Checks:** `src/check_workbook.py` recalculates the workbook in LibreOffice. It confirms there are no formula errors (`#REF!`, `#DIV/0!`, `#N/A` etc.) and compares 11 figures with those PSC publishes. Ten match. One differs, explained below.

| Sheet | What it shows |
|---|---|
| About | Purpose, source, definitions, limitations |
| Raw_Data | The four source files, untouched |
| Clean_Data | Tidy tables `tblPayGaps` and `tblEthnicSalary` |
| Cleaning_Log | 15 cleaning steps, each with its reason |
| Agency_Gaps | 2026 gender pay gap by agency, ranked |
| Trends | Gender (mean and median) and ethnic pay gaps, 2000 to 2026 |
| Dashboard | Headline figures and charts |
| My_Pivot | Pivot table: average pay gap by agency size |

## How the pay gap is calculated

PSC defines the gender pay gap as *(average salary for men - average salary for women) / average salary for men*. Ethnic pay gaps compare a group with everyone not in that group (for example, Māori with non-Māori). PSC's headline measure uses the mean, not the median, because the mean picks up the effect of very high and very low salaries.

## Limitations

- **A pay gap is not the same as unequal pay for equal work.** It compares all women with all men, so it largely reflects who works in which occupations and at what level.
- **Small agencies are volatile.** In an agency of 74 people, a couple of senior appointments can move the gap by several points.
- **Four small agencies have suppressed gaps** (fewer than 60 staff each), and agencies are created and merged over time.
- **Unweighted averages:** averaging agency gaps treats every agency equally regardless of size. The Public Service total is the weighted figure.
- **One discrepancy with PSC's web page:** the page says agency gaps range "from 20.3% at Crown Law". Both PSC data files give Crown Law **22.5%** for 2026, and 20.1% is Defence's figure. This workbook uses the data files.

## Data source

Te Kawa Mataaho Public Service Commission, *Public Service Workforce Data 2026* (as at 30 June 2026). Accessed 10 December 2026.

- Pay gaps: <https://www.publicservice.govt.nz/data/workforce-data/remuneration-pay/pay-gaps>
- Data drilldown: <https://www.publicservice.govt.nz/data/workforce-data/data-drilldown>

| File | Used for |
|---|---|
| `Data-Drilldown.csv` | Agency gender pay gap, headcount, salary, % women |
| `GPG-in-PS-and-NZ.csv` | Median gender pay gap, Public Service and NZ workforce |
| `Ethnic-pay-gaps-trends.csv` | Māori, Pacific and Asian pay gaps |
| `Ethnic-Pay-gaps.csv` | Average salary by ethnicity and gender |
| `GPG-by-occupation-and-age-group.csv` | Cross-check of the Public Service total only |
| `Diversity-table-by-agency.csv` | Cross-check of the Crown Law figure only |

## Rebuild it

```bash
pip install -r requirements.txt
python src/build_workbook.py     # writes outputs/NZ_Public_Service_Pay_Gaps.xlsx
python src/check_workbook.py     # needs LibreOffice; checks errors and PSC figures
```

The workbook is set to recalculate fully when opened in Excel.

---

Evin Toheriri · Data Science student (minors in AI and Māori Studies), Victoria University of Wellington · [LinkedIn](https://www.linkedin.com/in/evin-toheriri-3709573a8/)
