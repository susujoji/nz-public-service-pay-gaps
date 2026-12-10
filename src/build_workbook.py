"""Build outputs/NZ_Public_Service_Pay_Gaps.xlsx from the PSC CSV files in data/raw.

Python is only used to load and tidy the source data and to lay out the
workbook. Every figure on the analysis sheets (Agency_Gaps, Trends,
Dashboard) is an Excel formula that reads from the Clean_Data sheet, so the
workbook recalculates in Excel.

Run from the project root:
    python src/build_workbook.py
"""

from datetime import date
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.formatting.rule import ColorScaleRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.table import Table, TableStyleInfo

ROOT = Path(__file__).resolve().parents[1]
RAW = ROOT / "data" / "raw"
OUT = ROOT / "outputs" / "NZ_Public_Service_Pay_Gaps.xlsx"

DATE_ACCESSED = date(2026, 12, 10)
BASE_URL = "https://www.publicservice.govt.nz"
PAY_GAPS_PAGE = BASE_URL + "/data/workforce-data/remuneration-pay/pay-gaps"
DRILLDOWN_PAGE = BASE_URL + "/data/workforce-data/data-drilldown"
FILE_URL = BASE_URL + "/assets/Census/Workforce-Data-CSV-files-2026/"

# Formats and styles
PCT = "0.0%"
PCT2 = "0.00%"
NZD = '"$"#,##0'
INT = "#,##0"
PP = '+0.0" pp";-0.0" pp";0.0" pp"'
NAVY = "1F3A5F"
TEAL = "2A7F8E"
LIGHT = "EEF3F7"
HEAD_FONT = Font(bold=True, color="FFFFFF")
HEAD_FILL = PatternFill("solid", fgColor=NAVY)
TITLE_FONT = Font(bold=True, size=16, color=NAVY)
SUB_FONT = Font(italic=True, size=10, color="595959")
BOLD = Font(bold=True)
THIN = Side(style="thin", color="BFBFBF")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
WRAP = Alignment(wrap_text=True, vertical="top")


def read(name):
    # utf-8-sig strips the byte order mark at the start of each PSC file
    return pd.read_csv(RAW / name, encoding="utf-8-sig")


def header_row(ws, row, labels, col=1):
    for i, label in enumerate(labels):
        c = ws.cell(row=row, column=col + i, value=label)
        c.font = HEAD_FONT
        c.fill = HEAD_FILL
        c.alignment = Alignment(wrap_text=True, vertical="center")


def title(ws, text, subtitle=None):
    ws["A1"] = text
    ws["A1"].font = TITLE_FONT
    if subtitle:
        ws["A2"] = subtitle
        ws["A2"].font = SUB_FONT


def widths(ws, mapping):
    for col, w in mapping.items():
        ws.column_dimensions[col].width = w


def blank(v):
    return None if pd.isna(v) else v


# ---------------------------------------------------------------------------
# 1. Load and clean (every step is recorded in the cleaning log)
# ---------------------------------------------------------------------------
log = []


def step(source, action, reason, rows=None):
    log.append((len(log) + 1, source, action, reason, rows))


drill_raw = read("Data-Drilldown.csv")
median_raw = read("GPG-in-PS-and-NZ.csv")
ethtrend_raw = read("Ethnic-pay-gaps-trends.csv")
ethsal_raw = read("Ethnic-Pay-gaps.csv")
occ_raw = read("GPG-by-occupation-and-age-group.csv")

step("All files", "Read CSVs as UTF-8 with byte order mark removed",
     "Without this the first column name starts with a hidden character and lookups fail")

# --- Agency data (Data-Drilldown.csv)
keep = {"Year": "Year", "Org Acronym": "Acronym", "Org Name": "Agency",
        "Headcount": "Headcount", "Average Salary": "Average_Salary",
        "Gender Pay Gap": "Pay_Gap", "Percent Female": "Percent_Female",
        "PercentWomeninSnrMgmt": "Women_Senior_Mgmt"}
drill = drill_raw[list(keep)].rename(columns=keep)
step("Data-Drilldown.csv", f"Kept 8 of {drill_raw.shape[1]} columns and gave them short names",
     "Only pay, size and gender mix are needed; leave, turnover etc. are out of scope", len(drill))

dups = drill.duplicated(["Year", "Acronym"]).sum()
step("Data-Drilldown.csv", f"Checked for duplicate agency-year rows: {dups} found",
     "Each agency should appear once per year", len(drill))

empty = drill["Headcount"].isna() & drill["Pay_Gap"].isna()
empty_list = ", ".join(f"{a} {y}" for a, y in drill.loc[empty, ["Acronym", "Year"]].values)
drill = drill[~empty].copy()
step("Data-Drilldown.csv", f"Removed {int(empty.sum())} rows with no data at all ({empty_list})",
     "Agencies listed but with every value blank (newly formed or disestablished)", len(drill))

drill["Level"] = drill["Acronym"].map(lambda a: "Public Service" if a == "PS" else "Agency")
step("Data-Drilldown.csv", "Labelled the 'PS' rows as Level = 'Public Service'; all others 'Agency'",
     "The PS row is the whole Public Service total and must not be ranked or averaged with agencies",
     int((drill["Level"] == "Public Service").sum()))

suppressed = drill["Pay_Gap"].isna()
step("Data-Drilldown.csv", f"Flagged {int(suppressed.sum())} rows with a blank pay gap as Gap_Reported = 'No' (kept, not deleted)",
     "PSC leaves values blank when suppressed for confidentiality (small agencies); "
     "keeping them shows which agencies are missing", len(drill))

drill["Gap_Type"] = "Gender (mean)"
drill["Comparison"] = "Women vs men"
drill["Source_File"] = "Data-Drilldown.csv"

# Cross-check the PS row against the occupation file (All occupations, All ages)
occ_all = occ_raw[(occ_raw["HRC Occupational Group 2"] == "All") & (occ_raw["AGE_GROUP_2"] == "All")].copy()
occ_all["Year"] = occ_all["SURVEY_DATE"].str[:4].astype(int)
chk = occ_all.merge(drill[drill["Level"] == "Public Service"][["Year", "Pay_Gap"]], on="Year")
max_diff = (chk["GenderPayGap"] - chk["Pay_Gap"]).abs().max()
step("GPG-by-occupation-and-age-group.csv",
     f"Verified the Public Service gender pay gap against this file for {len(chk)} years "
     f"(largest difference {max_diff * 100:.4f} percentage points); file not loaded into the workbook",
     "Independent check that the agency file's total is PSC's official mean pay gap")

# --- Median gender pay gap (GPG-in-PS-and-NZ.csv)
med = median_raw.rename(columns={"SurveyDate": "Year", "GPG": "Level", "MedianGPG": "Pay_Gap"})
med["Agency"] = med["Level"]
med["Acronym"] = med["Level"].map({"Public Service": "PS", "NZ workforce": "NZ"})
med["Gap_Type"] = "Gender (median)"
med["Comparison"] = "Women vs men"
med["Source_File"] = "GPG-in-PS-and-NZ.csv"
step("GPG-in-PS-and-NZ.csv", "Renamed columns; the 'GPG' column (Public Service / NZ workforce) became Level and Agency",
     "The original column name was misleading: it holds the population, not the gap", len(med))

# --- Ethnic pay gaps over time (Ethnic-pay-gaps-trends.csv): wide to long
eth = ethtrend_raw.melt(id_vars="SURVEY_YEAR", var_name="col", value_name="Pay_Gap")
eth["Year"] = eth["SURVEY_YEAR"].str[:4].astype(int)
names = {"MaoriPayGap": ("Māori", "Māori vs non-Māori"),
         "PacificPayGap": ("Pacific", "Pacific vs non-Pacific"),
         "AsianPayGap": ("Asian", "Asian vs non-Asian")}
eth["Gap_Type"] = eth["col"].map(lambda c: names[c][0])
eth["Comparison"] = eth["col"].map(lambda c: names[c][1])
eth["Level"] = "Public Service"
eth["Agency"] = "Public Service"
eth["Acronym"] = "PS"
eth["Source_File"] = "Ethnic-pay-gaps-trends.csv"
step("Ethnic-pay-gaps-trends.csv", "Reshaped from wide (one column per ethnic group) to long (one row per year and group)",
     "A tidy layout lets one AVERAGEIFS formula pull any group", len(eth))
step("Ethnic-pay-gaps-trends.csv", "Converted dates such as 2026-06-30 to the year 2026",
     "All PSC workforce data is as at 30 June, so year alone is unambiguous", len(eth))

cols = ["Year", "Level", "Agency", "Acronym", "Gap_Type", "Comparison", "Pay_Gap",
        "Headcount", "Average_Salary", "Percent_Female", "Women_Senior_Mgmt", "Source_File"]
clean = pd.concat([drill, med, eth], ignore_index=True)[cols]
clean["Gap_Reported"] = clean["Pay_Gap"].notna().map({True: "Yes", False: "No"})
clean = clean.sort_values(["Gap_Type", "Year", "Level", "Agency"]).reset_index(drop=True)
step("Combined", "Stacked the three gap tables into one tidy table (one row per year / agency / gap type)",
     "Single source for every formula and for the pivot table", len(clean))

bad = clean["Pay_Gap"].dropna().pipe(lambda s: ((s < -1) | (s > 1)).sum())
step("Combined", f"Checked all pay gaps are proportions between -100% and 100%: {bad} out of range",
     "Catches values stored as whole percentages (e.g. 5.2 instead of 0.052)", len(clean))
step("Combined", "Added a calculated Size_Band column in Excel (Small < 250, Medium 250-999, Large 1,000+ staff)",
     "Lets you compare pay gaps by agency size in the pivot table", len(clean))

# --- Average salary by ethnicity and gender (Ethnic-Pay-gaps.csv)
es = ethsal_raw.copy()
es["Year"] = es["SURVEY_YEAR"].str[:4].astype(int)
es[["Ethnicity", "Gender"]] = es["Factor"].str.split("_", expand=True)
es["Ethnicity"] = es["Ethnicity"].replace({"Maori": "Māori"})
es["Gender"] = es["Gender"].replace({"Female": "Women", "Male": "Men"})
es = es.rename(columns={"CurrentYear": "Average_Salary"})[["Year", "Ethnicity", "Gender", "Average_Salary"]]
step("Ethnic-Pay-gaps.csv", "Split 'Maori_Female' style labels into Ethnicity and Gender columns; restored the macron in Māori",
     "Two clean columns can be used as lookup criteria", len(es))
step("Ethnic-Pay-gaps.csv", "Dropped the PCentChg and Difference columns",
     "Year-on-year change can be recalculated; not needed for the pay gap analysis", len(es))

latest = int(clean["Year"].max())
latest_agencies = (clean[(clean["Year"] == latest) & (clean["Level"] == "Agency")]
                   .sort_values("Agency")[["Agency"]].reset_index(drop=True))
n_agencies = len(latest_agencies)
n_reported = int(clean[(clean["Year"] == latest) & (clean["Level"] == "Agency")]["Pay_Gap"].notna().sum())

# ---------------------------------------------------------------------------
# 2. Workbook
# ---------------------------------------------------------------------------
wb = Workbook()
about = wb.active
about.title = "About"
ws_raw = wb.create_sheet("Raw_Data")
ws_clean = wb.create_sheet("Clean_Data")
ws_log = wb.create_sheet("Cleaning_Log")
ws_ag = wb.create_sheet("Agency_Gaps")
ws_tr = wb.create_sheet("Trends")
ws_db = wb.create_sheet("Dashboard")
ws_pv = wb.create_sheet("My_Pivot")


def add_name(name, ref):
    wb.defined_names[name] = DefinedName(name, attr_text=ref)


# ---- Raw_Data: the four source files used, side by side, values untouched
title(ws_raw, "Raw data (untouched source files)",
      "Exactly as downloaded from PSC. Blank cells are blank in the source. Do not edit; Clean_Data is built from these.")
col = 1
for name, df in [("Data-Drilldown.csv", drill_raw), ("GPG-in-PS-and-NZ.csv", median_raw),
                 ("Ethnic-pay-gaps-trends.csv", ethtrend_raw), ("Ethnic-Pay-gaps.csv", ethsal_raw)]:
    c = ws_raw.cell(row=4, column=col, value=f"{name}  ({FILE_URL}{name})")
    c.font = BOLD
    header_row(ws_raw, 5, list(df.columns), col)
    for r, rec in enumerate(df.itertuples(index=False), start=6):
        for j, v in enumerate(rec):
            ws_raw.cell(row=r, column=col + j, value=blank(v))
    for j in range(df.shape[1]):
        ws_raw.column_dimensions[get_column_letter(col + j)].width = 14
    col += df.shape[1] + 1
ws_raw.freeze_panes = "A6"

# ---- Clean_Data: Excel Table + named ranges used by every formula
title(ws_clean, "Clean data: one row per year / agency / gap type",
      "Built by src/build_workbook.py from Raw_Data. See Cleaning_Log for every step. Pay_Gap is a proportion (0.052 = 5.2%).")
clean_cols = cols + ["Gap_Reported", "Size_Band"]
HR = 4  # header row
header_row(ws_clean, HR, clean_cols)
first, last = HR + 1, HR + len(clean)
size_col = get_column_letter(len(clean_cols))
hc = get_column_letter(clean_cols.index("Headcount") + 1)
for r, rec in enumerate(clean.itertuples(index=False), start=first):
    for j, v in enumerate(rec, start=1):
        ws_clean.cell(row=r, column=j, value=blank(v))
    ws_clean.cell(row=r, column=len(clean_cols),
                  value=f'=IF({hc}{r}="","",IF({hc}{r}<250,"Small (<250)",IF({hc}{r}<1000,"Medium (250-999)","Large (1,000+)")))')
fmt = {"Pay_Gap": PCT, "Headcount": INT, "Average_Salary": NZD, "Percent_Female": PCT, "Women_Senior_Mgmt": PCT}
for name, f in fmt.items():
    L = get_column_letter(clean_cols.index(name) + 1)
    for r in range(first, last + 1):
        ws_clean[f"{L}{r}"].number_format = f
tab = Table(displayName="tblPayGaps", ref=f"A{HR}:{size_col}{last}")
tab.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
ws_clean.add_table(tab)

short = {"Year": "cd_Year", "Level": "cd_Level", "Agency": "cd_Agency", "Gap_Type": "cd_GapType",
         "Pay_Gap": "cd_PayGap", "Headcount": "cd_Headcount", "Average_Salary": "cd_Salary",
         "Percent_Female": "cd_PctFemale", "Acronym": "cd_Acronym", "Gap_Reported": "cd_Reported",
         "Size_Band": "cd_SizeBand"}
for name, nm in short.items():
    L = get_column_letter(clean_cols.index(name) + 1)
    add_name(nm, f"Clean_Data!${L}${first}:${L}${last}")

# Second table: salary by ethnicity and gender
ec = len(clean_cols) + 2
header_row(ws_clean, HR, list(es.columns), ec)
for r, rec in enumerate(es.itertuples(index=False), start=first):
    for j, v in enumerate(rec):
        ws_clean.cell(row=r, column=ec + j, value=v)
    ws_clean.cell(row=r, column=ec + 3).number_format = NZD
e_last = HR + len(es)
etab = Table(displayName="tblEthnicSalary",
             ref=f"{get_column_letter(ec)}{HR}:{get_column_letter(ec + 3)}{e_last}")
etab.tableStyleInfo = TableStyleInfo(name="TableStyleMedium4", showRowStripes=True)
ws_clean.add_table(etab)
for j, nm in enumerate(["es_Year", "es_Ethnicity", "es_Gender", "es_Salary"]):
    L = get_column_letter(ec + j)
    add_name(nm, f"Clean_Data!${L}${first}:${L}${e_last}")
ws_clean.freeze_panes = f"A{first}"
for j, name in enumerate(clean_cols, start=1):
    ws_clean.column_dimensions[get_column_letter(j)].width = {"Agency": 38, "Comparison": 22, "Source_File": 26,
                                                              "Size_Band": 18, "Gap_Type": 16}.get(name, 13)
ws_clean.column_dimensions[get_column_letter(ec + 1)].width = 12

# ---- Cleaning_Log
title(ws_log, "Cleaning log", "Every change made between Raw_Data and Clean_Data, in order.")
header_row(ws_log, 4, ["Step", "Source", "What was done", "Why", "Rows after step"])
for r, rec in enumerate(log, start=5):
    for j, v in enumerate(rec, start=1):
        c = ws_log.cell(row=r, column=j, value=v)
        c.alignment = WRAP
widths(ws_log, {"A": 6, "B": 26, "C": 60, "D": 60, "E": 12})
ws_log.freeze_panes = "A5"

# ---- Agency_Gaps
title(ws_ag, "Gender pay gap by agency, latest year",
      "Ranked from largest to smallest gap. All values are formulas reading Clean_Data. "
      "Negative gap = women paid more on average than men.")
ws_ag["A3"] = "Latest year"
ws_ag["B3"] = "=MAX(cd_Year)"
ws_ag["D3"] = "Public Service gap"
ws_ag["E3"] = '=AVERAGEIFS(cd_PayGap,cd_Year,$B$3,cd_Level,"Public Service",cd_GapType,"Gender (mean)")'
ws_ag["E3"].number_format = PCT
ws_ag["G3"] = "Agencies with a gap reported"
ws_ag["I3"] = "=COUNT(M6:M100)"
for a in ("A3", "D3", "G3"):
    ws_ag[a].font = BOLD
add_name("LatestYear", "Agency_Gaps!$B$3")
add_name("PSGap", "Agency_Gaps!$E$3")

disp = ["Rank", "Agency", "Gender pay gap", "Gap vs Public Service", "Headcount", "Average salary",
        "% women", "Size band", "Above Public Service gap?"]
header_row(ws_ag, 5, disp)
# Working block (columns K onward): agencies in alphabetical order, looked up from Clean_Data
work = ["Agency (A-Z)", "Gap reported?", "Gap", "Rank", "Sort key"]
header_row(ws_ag, 5, work, 11)
ws_ag["K4"] = "Working: lookups in alphabetical order (feeds the ranked table)"
ws_ag["K4"].font = SUB_FONT
for i, agency in enumerate(latest_agencies["Agency"], start=6):
    ws_ag[f"K{i}"] = agency
    ws_ag[f"L{i}"] = f'=IF(COUNTIFS(cd_Agency,K{i},cd_Year,LatestYear,cd_GapType,"Gender (mean)",cd_Reported,"Yes")>0,"Yes","No")'
    ws_ag[f"M{i}"] = f'=IF(L{i}="Yes",AVERAGEIFS(cd_PayGap,cd_Agency,K{i},cd_Year,LatestYear,cd_GapType,"Gender (mean)"),"")'
    ws_ag[f"M{i}"].number_format = PCT
    # RANK.EQ plus COUNTIF breaks any ties so every agency gets a unique position
    ws_ag[f"N{i}"] = f'=IF(L{i}="Yes",_xlfn.RANK.EQ(M{i},$M$6:$M${5 + n_agencies},0)+COUNTIF($M$6:M{i},M{i})-1,"")'
    ws_ag[f"O{i}"] = f'=IF(L{i}="Yes",N{i},$I$3+COUNTIF($L$6:L{i},"No"))'
for i in range(1, n_agencies + 1):
    r = 5 + i
    m = f"MATCH({i},$O$6:$O${5 + n_agencies},0)"
    ws_ag[f"A{r}"] = f'=IF({i}<=$I$3,{i},"-")'
    ws_ag[f"B{r}"] = f"=INDEX($K$6:$K${5 + n_agencies},{m})"
    ws_ag[f"C{r}"] = f'=IF({i}<=$I$3,INDEX($M$6:$M${5 + n_agencies},{m}),"Suppressed")'
    ws_ag[f"D{r}"] = f'=IF(ISNUMBER(C{r}),(C{r}-PSGap)*100,"")'
    look = 'cd_Agency,B{r},cd_Year,LatestYear,cd_GapType,"Gender (mean)"'.format(r=r)
    ws_ag[f"E{r}"] = f"=SUMIFS(cd_Headcount,{look})"
    ws_ag[f"F{r}"] = f'=IFERROR(AVERAGEIFS(cd_Salary,{look}),"")'
    ws_ag[f"G{r}"] = f'=IFERROR(AVERAGEIFS(cd_PctFemale,{look}),"")'
    ws_ag[f"H{r}"] = f'=IF(E{r}<250,"Small (<250)",IF(E{r}<1000,"Medium (250-999)","Large (1,000+)"))'
    ws_ag[f"I{r}"] = f'=IF(ISNUMBER(C{r}),IF(C{r}>PSGap,"Yes","No"),"")'
    for c, f in zip("CDEFG", [PCT, PP, INT, NZD, PCT]):
        ws_ag[f"{c}{r}"].number_format = f
    for c in "ABCDEFGHI":
        ws_ag[f"{c}{r}"].border = BOX
end = 5 + n_agencies
ws_ag.conditional_formatting.add(
    f"C6:C{end}", ColorScaleRule(start_type="min", start_color="63BE7B", mid_type="num", mid_value=0,
                                 mid_color="FFFFFF", end_type="max", end_color="F8696B"))
ws_ag.conditional_formatting.add(
    f"I6:I{end}", FormulaRule(formula=[f'$I6="Yes"'], font=Font(bold=True, color="9C0006"),
                              fill=PatternFill("solid", fgColor="FFC7CE")))
ws_ag.conditional_formatting.add(
    f"A6:I{end}", FormulaRule(formula=['$C6="Suppressed"'], font=Font(italic=True, color="808080")))
widths(ws_ag, {"A": 7, "B": 40, "C": 14, "D": 14, "E": 11, "F": 14, "G": 10, "H": 17, "I": 14,
               "J": 3, "K": 40, "L": 10, "M": 9, "N": 7, "O": 9})
ws_ag.freeze_panes = "C6"
ws_ag[f"A{end + 2}"] = ("Suppressed = PSC did not publish a gap for this agency (too few staff to protect "
                        "confidentiality). Gap vs Public Service is in percentage points (pp).")
ws_ag[f"A{end + 2}"].font = SUB_FONT

# ---- Trends
years = sorted(clean["Year"].unique())
ny = len(years)
title(ws_tr, "Pay gaps over time, Public Service",
      "All values are formulas reading Clean_Data. Mean gaps are PSC's headline measure; median shown for comparison with Stats NZ.")
tr_head = ["Year", "Gender gap (mean)", "Change on previous year", "Gender gap (median)",
           "NZ workforce gender gap (median)", "Māori pay gap", "Pacific pay gap", "Asian pay gap"]
header_row(ws_tr, 4, tr_head)
spec = {"B": ("Public Service", "Gender (mean)"), "D": ("Public Service", "Gender (median)"),
        "E": ("NZ workforce", "Gender (median)"), "F": ("Public Service", "Māori"),
        "G": ("Public Service", "Pacific"), "H": ("Public Service", "Asian")}
for i in range(ny):
    r = 5 + i
    ws_tr[f"A{r}"] = "=MIN(cd_Year)" if i == 0 else f"=A{r - 1}+1"
    for c, (lvl, gt) in spec.items():
        crit = f'cd_Year,$A{r},cd_Level,"{lvl}",cd_GapType,"{gt}"'
        ws_tr[f"{c}{r}"] = f'=IF(COUNTIFS({crit},cd_Reported,"Yes")=0,"",AVERAGEIFS(cd_PayGap,{crit}))'
        ws_tr[f"{c}{r}"].number_format = PCT
    ws_tr[f"C{r}"] = "" if i == 0 else f"=(B{r}-B{r - 1})*100"
    ws_tr[f"C{r}"].number_format = PP
tr_end = 4 + ny
ws_tr.conditional_formatting.add(
    f"C6:C{tr_end}", FormulaRule(formula=["$C6<0"], font=Font(color="006100")))
ws_tr.conditional_formatting.add(
    f"C6:C{tr_end}", FormulaRule(formula=["$C6>0"], font=Font(color="9C0006")))
widths(ws_tr, {"A": 8, "B": 13, "C": 13, "D": 13, "E": 15, "F": 12, "G": 12, "H": 12, "I": 3,
               "J": 14, "K": 13, "L": 13, "M": 15})
ws_tr.freeze_panes = "B5"

# Average salary by ethnicity and gender, latest year
ws_tr["J4"] = "Average salary by ethnicity and gender, latest year"
ws_tr["J4"].font = BOLD
header_row(ws_tr, 5, ["Ethnicity", "Women", "Men", "Gender gap within group"], 10)
for k, eth_name in enumerate(["European", "Māori", "Asian", "Pacific"]):
    r = 6 + k
    ws_tr[f"J{r}"] = eth_name
    for c, g in (("K", "Women"), ("L", "Men")):
        ws_tr[f"{c}{r}"] = f'=SUMIFS(es_Salary,es_Year,LatestYear,es_Ethnicity,$J{r},es_Gender,"{g}")'
        ws_tr[f"{c}{r}"].number_format = NZD
    ws_tr[f"M{r}"] = f"=IF(L{r}=0,\"\",(L{r}-K{r})/L{r})"
    ws_tr[f"M{r}"].number_format = PCT
ws_tr["J11"] = "Gender gap within group = (men's average - women's average) / men's average"
ws_tr["J11"].font = SUB_FONT

# ---- Dashboard
title(ws_db, "NZ Public Service pay gaps: dashboard",
      "Source: Te Kawa Mataaho Public Service Commission, Workforce Data (as at 30 June). Figures update from the formulas.")
ws_db["A3"] = "Latest year:"
ws_db["B3"] = "=LatestYear"
ws_db["A3"].font = BOLD
ws_db["B3"].font = BOLD
ws_db["B3"].alignment = Alignment(horizontal="left")
latest_row = f"MATCH(LatestYear,Trends!$A$5:$A${tr_end},0)"
kpis = [
    ("B", "Public Service gender pay gap",
     f"=INDEX(Trends!$B$5:$B${tr_end},{latest_row})", PCT,
     f'="Mean pay; "&TEXT(INDEX(Trends!$C$5:$C${tr_end},{latest_row}),"+0.0;-0.0")&" pp on previous year"'),
    ("F", "Fall in gender pay gap since first year",
     f"=(Trends!$B$5-INDEX(Trends!$B$5:$B${tr_end},{latest_row}))*100", '0.0" pp"',
     f'="From "&TEXT(Trends!$B$5,"0.0%")&" in "&Trends!$A$5'),
    ("J", "Māori pay gap",
     f"=INDEX(Trends!$F$5:$F${tr_end},{latest_row})", PCT,
     f'="Pacific "&TEXT(INDEX(Trends!$G$5:$G${tr_end},{latest_row}),"0.0%")&", Asian "&TEXT(INDEX(Trends!$H$5:$H${tr_end},{latest_row}),"0.0%")'),
]
card_fill = PatternFill("solid", fgColor=LIGHT)
for c, label, formula, f, note in kpis:
    ci = ws_db[c + "5"].column
    c2 = get_column_letter(ci + 2)
    for rr in (5, 6, 7):
        ws_db.merge_cells(f"{c}{rr}:{c2}{rr}")
        for k in range(3):
            ws_db.cell(row=rr, column=ci + k).fill = card_fill
    ws_db[f"{c}5"] = label
    ws_db[f"{c}5"].font = Font(bold=True, color=NAVY)
    ws_db[f"{c}6"] = formula
    ws_db[f"{c}6"].number_format = f
    ws_db[f"{c}6"].font = Font(bold=True, size=26, color=TEAL)
    ws_db[f"{c}7"] = note
    ws_db[f"{c}7"].font = SUB_FONT
    for rr in (5, 6, 7):
        ws_db[f"{c}{rr}"].alignment = Alignment(horizontal="center", vertical="center")
ws_db.row_dimensions[6].height = 42
for k in range(1, 14):
    ws_db.column_dimensions[get_column_letter(k)].width = 11
ws_db.column_dimensions["A"].width = 13

cats = Reference(ws_tr, min_col=1, min_row=5, max_row=tr_end)

ch1 = LineChart()
ch1.title = "Public Service gender pay gap"
ch1.y_axis.title = "Pay gap"
ch1.y_axis.number_format = "0%"
for colno in (2, 4, 5):
    ch1.add_data(Reference(ws_tr, min_col=colno, min_row=4, max_row=tr_end), titles_from_data=True)
ch1.set_categories(cats)
ch1.height, ch1.width = 8, 16
ch1.legend.position = "b"
ws_db.add_chart(ch1, "A9")

ch2 = LineChart()
ch2.title = "Ethnic pay gaps, Public Service"
ch2.y_axis.title = "Pay gap"
ch2.y_axis.number_format = "0%"
for colno in (6, 7, 8):
    ch2.add_data(Reference(ws_tr, min_col=colno, min_row=4, max_row=tr_end), titles_from_data=True)
ch2.set_categories(cats)
ch2.height, ch2.width = 8, 16
ch2.legend.position = "b"
ws_db.add_chart(ch2, "H9")

ch3 = BarChart()
ch3.type = "bar"
ch3.title = f"Gender pay gap by agency ({n_reported} agencies reporting)"
ch3.add_data(Reference(ws_ag, min_col=3, min_row=5, max_row=5 + n_reported), titles_from_data=True)
ch3.set_categories(Reference(ws_ag, min_col=2, min_row=6, max_row=5 + n_reported))
ch3.x_axis.scaling.orientation = "maxMin"  # largest gap at the top
ch3.y_axis.number_format = "0%"
ch3.x_axis.tickLblPos = "low"  # agency names sit left of the chart, clear of negative bars
ch3.x_axis.tickLblSkip = 1  # show every agency name
ch3.legend = None
ch3.height, ch3.width = 20, 16
ws_db.add_chart(ch3, "A26")

ch4 = BarChart()
ch4.type = "col"
ch4.title = "Average salary by ethnicity and gender, latest year"
ch4.add_data(Reference(ws_tr, min_col=11, max_col=12, min_row=5, max_row=9), titles_from_data=True)
ch4.set_categories(Reference(ws_tr, min_col=10, min_row=6, max_row=9))
ch4.y_axis.number_format = '"$"#,##0'
ch4.height, ch4.width = 8, 16
ch4.legend.position = "b"
ws_db.add_chart(ch4, "H26")

for ch in (ch1, ch2, ch3, ch4):
    ch.x_axis.delete = False  # openpyxl 3.1 hides axes in Excel unless told otherwise
    ch.y_axis.delete = False
for ch in (ch1, ch2):
    for series in ch.series:
        series.smooth = False  # straight lines between years: smoothing would invent values

# ---- My_Pivot (left for the analyst to build by hand)
title(ws_pv, "My pivot table (build this yourself in Excel)",
      "Question: is the gender pay gap bigger in small, medium or large agencies?")
steps = [
    "Go to Clean_Data and click any cell inside the blue table (tblPayGaps).",
    "Insert > PivotTable > From Table/Range. Check the range says tblPayGaps. Choose 'Existing worksheet', click cell A12 on this sheet, then OK.",
    "Drag Year, Level and Gap_Type into Filters. Set Year = latest year, Level = Agency, Gap_Type = Gender (mean).",
    "Drag Size_Band into Rows.",
    "Drag Pay_Gap into Values. Click it > Value Field Settings > Average. Number Format > Percentage, 1 decimal place.",
    "Drag Agency into Values as well (it becomes 'Count of Agency'), so you can see how many agencies sit behind each average.",
    "Click inside the pivot > PivotTable Analyze > PivotChart > Clustered Column > OK. Give it the title 'Average gender pay gap by agency size'.",
    "Optional: drag Year out of Filters and into Columns to see how each size band has changed over time.",
]
for i, s in enumerate(steps, start=1):
    ws_pv[f"A{3 + i}"] = i
    ws_pv[f"B{3 + i}"] = s
    ws_pv[f"B{3 + i}"].alignment = WRAP
ws_pv["A12"] = "(pivot table goes here)"
ws_pv["A12"].font = SUB_FONT
widths(ws_pv, {"A": 6, "B": 110})

# ---- About
title(about, "NZ Public Service Pay Gaps", "An Excel analysis of gender and ethnic pay gaps across New Zealand Public Service agencies.")
rows = [
    ("Purpose", "To show how gender and ethnic pay gaps differ between Public Service agencies and how they have changed "
                "since 2000, using only published official data."),
    ("Question", "Which agencies have the largest gender pay gaps, and is the Public Service gap closing?"),
    ("Data source", "Te Kawa Mataaho Public Service Commission (PSC), Public Service Workforce Data 2026."),
    ("Pay gaps page", PAY_GAPS_PAGE),
    ("Data drilldown page", DRILLDOWN_PAGE),
    ("Date accessed", DATE_ACCESSED.strftime("%d %B %Y")),
    ("Data date", "All figures are as at 30 June each year, 2000 to 2026."),
    ("", ""),
    ("DEFINITIONS", ""),
    ("Gender pay gap", "(Average salary for men - average salary for women) / average salary for men. "
                       "5.2% means women are paid 5.2% less than men on average. A negative gap means women are paid more on average."),
    ("Ethnic pay gap", "(Average salary of people not in the group - average salary of the group) / average salary of people not in the group. "
                       "e.g. the Māori pay gap compares Māori with non-Māori employees."),
    ("Mean vs median", "Mean = the average. Median = the middle salary. PSC's headline uses the mean because it picks up the effect of "
                       "very high and very low salaries, where women have historically been over- or under-represented. Stats NZ uses the "
                       "median for the whole NZ workforce, so the median is shown for comparison."),
    ("pp", "Percentage points: the difference between two percentages (5.9% to 5.2% is a fall of 0.7 pp)."),
    ("Size band", "Small = fewer than 250 staff, Medium = 250 to 999, Large = 1,000 or more (headcount)."),
    ("", ""),
    ("SHEETS", ""),
    ("Raw_Data", "The four source files exactly as downloaded."),
    ("Clean_Data", "Tidy table tblPayGaps (one row per year / agency / gap type) and tblEthnicSalary."),
    ("Cleaning_Log", "Every cleaning step, with the reason."),
    ("Agency_Gaps", "Gender pay gap by agency for the latest year, ranked with formulas."),
    ("Trends", "Public Service gender and ethnic pay gaps over time."),
    ("Dashboard", "Headline numbers and charts."),
    ("My_Pivot", "Instructions for a pivot table and pivot chart built by hand."),
    ("", ""),
    ("LIMITATIONS", ""),
    ("Raw gap, not equal pay", "A pay gap compares average pay of all women with all men. It does not compare people doing the same job, so it "
                               "is not a measure of unequal pay for equal work. Much of the gap reflects occupational segregation "
                               "(women in lower-paid occupations) and seniority."),
    ("Suppressed values", "PSC leaves small-agency values blank to protect confidentiality (or because they are 0%). "
                          "These agencies are shown as 'Suppressed' and are not ranked."),
    ("Small agencies", "In agencies with fewer than about 250 staff, a few senior appointments can swing the gap by several points. "
                       "Treat their rankings with care."),
    ("Agency changes", "Agencies are created, merged and renamed over time, so not every agency has a full 2000-2026 history. "
                       "Agency names are PSC's short names from the drilldown file."),
    ("Ethnicity", "Ethnic groups overlap (people can identify with more than one), so ethnic gaps cannot be added together."),
    ("Unweighted averages", "An average of agency gaps treats a 74-person agency the same as an 11,000-person one. "
                            "The Public Service total row is the properly weighted figure."),
    ("Source discrepancy", "PSC's pay gaps web page says agency gaps range from 20.3% at Crown Law. Both PSC data files give Crown Law "
                           "22.5% for 2026 (Defence is 20.1%). This workbook uses the data files."),
]
for i, (k, v) in enumerate(rows, start=4):
    about[f"A{i}"] = k
    about[f"B{i}"] = v
    about[f"A{i}"].font = BOLD
    about[f"A{i}"].alignment = Alignment(vertical="top")
    about[f"B{i}"].alignment = WRAP
    if k.isupper():
        about[f"A{i}"].font = Font(bold=True, color=TEAL)
    if v.startswith("http"):
        about[f"B{i}"].hyperlink = v
        about[f"B{i}"].font = Font(color="0563C1", underline="single")
credit_row = 4 + len(rows) + 1
about[f"A{credit_row}"] = "Author"
about[f"A{credit_row}"].font = Font(bold=True, color=TEAL)
about[f"B{credit_row}"] = ("Evin Toheriri · Data Science student (minors in AI and Māori Studies), "
                           "Victoria University of Wellington · LinkedIn")
about[f"B{credit_row}"].hyperlink = "https://www.linkedin.com/in/evin-toheriri-3709573a8/"
about[f"B{credit_row}"].font = Font(color="0563C1", underline="single")
widths(about, {"A": 24, "B": 110})

for ws in wb.worksheets:
    ws.sheet_view.showGridLines = ws.title in ("Raw_Data", "Clean_Data")
    ws.sheet_properties.tabColor = {"About": NAVY, "Dashboard": TEAL, "My_Pivot": "F4B183"}.get(ws.title, "A6A6A6")

wb.calculation.fullCalcOnLoad = True  # Excel recalculates every formula on opening
OUT.parent.mkdir(exist_ok=True)
wb.save(OUT)
print(f"Saved {OUT.relative_to(ROOT)}: {len(clean)} clean rows, {n_agencies} agencies in {latest} "
      f"({n_reported} with a reported gap), {len(log)} cleaning steps")
