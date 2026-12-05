"""The Call List sheet: every scorable account in call order, with its flag as a formula.

Python writes the account's facts (ID, country, order days, last order, usual
gap, synthetic owner). Days since last order, the overdue ratio, the flag and
the revenue columns are formulas over AsOfDate, MinGap, OverdueThreshold and
the Data sheet, so they move when a reader changes an Assumptions cell.
"""

from __future__ import annotations

from openpyxl.formatting.rule import FormulaRule
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

from .bookinputs import BookInputs
from .owners import ALL_OWNERS, OWNER_LABEL, OWNERS, owner_for
from .sheetstyle import BOLD, DATE_FMT, FLAG_FILL, FLAG_FONT, INPUT_FILL, MONEY_FMT, define_name, header_row, title

CALL_FIRST_ROW = 5  # header on row 4


CALL_COLUMNS = [
    # header, width, named range
    ("Rank", 6, None),
    ("Customer ID", 12, "CallCustomer"),
    ("Country", 18, "CallCountry"),
    ("Order days", 9, "CallOrders"),
    ("Last order", 12, "CallLastOrder"),
    ("Usual gap (days, median)", 12, "CallUsualGap"),
    ("Days since last order", 11, "CallDaysSince"),
    ("Overdue ratio", 10, "CallRatio"),
    ("Flag", 11, "CallFlag"),
    ("Revenue last 12 months (GBP)", 15, "CallRevenue12m"),
    ("Revenue at risk (GBP)", 15, "CallAtRisk"),
    (OWNER_LABEL, 20, "CallOwner"),
]
CALL_LAST_COL = get_column_letter(len(CALL_COLUMNS))


def add_call_list_sheet(wb: Workbook, inputs: BookInputs) -> int:
    ws = wb.create_sheet("Call List")
    title(ws, "Call list: accounts past their own usual ordering gap")
    ws["A2"] = "Overdue accounts"
    ws["C2"] = '=COUNTIF(CallFlag,"OVERDUE")'
    ws["E2"] = "Revenue at risk"
    ws["F2"] = "=SUM(CallAtRisk)"
    ws["F2"].number_format = MONEY_FMT
    ws["H2"] = "Threshold"
    ws["I2"] = "=OverdueThreshold"
    # Owner filter: pick one synthetic owner to see that owner's share of the totals.
    ws["A3"] = "Owner filter (synthetic)"
    ws["C3"] = ALL_OWNERS
    ws["C3"].fill = INPUT_FILL
    define_name(wb, "OwnerFilter", ws.title, "$C$3")
    choices = DataValidation(type="list", formula1='"' + ",".join((ALL_OWNERS, *OWNERS)) + '"',
                             allow_blank=False)
    choices.add("C3")
    ws.add_data_validation(choices)
    ws["E3"] = "Owner's revenue at risk"
    ws["F3"] = '=IF(OwnerFilter="All",SUM(CallAtRisk),SUMIFS(CallAtRisk,CallOwner,OwnerFilter))'
    ws["F3"].number_format = MONEY_FMT
    ws["H3"] = "Owner's overdue"
    ws["I3"] = ('=IF(OwnerFilter="All",COUNTIF(CallFlag,"OVERDUE"),'
                'COUNTIFS(CallFlag,"OVERDUE",CallOwner,OwnerFilter))')
    ws["K3"] = OWNER_LABEL + ": made-up names, see Notes."
    for ref in ("A2", "E2", "H2", "A3", "E3", "H3"):
        ws[ref].font = BOLD

    header_row(ws, 4, [c[0] for c in CALL_COLUMNS], [c[1] for c in CALL_COLUMNS])
    ws.row_dimensions[4].height = 45
    for i, a in enumerate(inputs.accounts):
        r = CALL_FIRST_ROW + i
        ws.cell(row=r, column=1, value=i + 1)
        ws.cell(row=r, column=2, value=a.customer_id)
        ws.cell(row=r, column=3, value=a.country)
        ws.cell(row=r, column=4, value=a.orders)
        ws.cell(row=r, column=5, value=a.last_order).number_format = DATE_FMT
        ws.cell(row=r, column=6, value=a.median_gap_days).number_format = "0.0"
        ws.cell(row=r, column=7, value=f"=AsOfDate-E{r}").number_format = "0"
        ws.cell(row=r, column=8, value=f'=IF(MAX(F{r},MinGap)>0,G{r}/MAX(F{r},MinGap),"")').number_format = "0.00"
        ws.cell(row=r, column=9, value=f'=IF(H{r}>=OverdueThreshold,"OVERDUE","")')
        ws.cell(row=r, column=10, value=(
            f'=SUMIFS(DataRevenue,DataCustomer,B{r},'
            f'DataMonth,">="&WindowStart,DataMonth,"<="&AsOfDate)'
        )).number_format = MONEY_FMT
        ws.cell(row=r, column=11, value=f'=IF(I{r}="OVERDUE",J{r},0)').number_format = MONEY_FMT
        ws.cell(row=r, column=12, value=owner_for(a.customer_id))
    last = CALL_FIRST_ROW + len(inputs.accounts) - 1
    for col, (_, _, name) in enumerate(CALL_COLUMNS, start=1):
        if name:
            letter = get_column_letter(col)
            define_name(wb, name, ws.title, f"${letter}${CALL_FIRST_ROW}:${letter}${last}")
    ws.freeze_panes = f"C{CALL_FIRST_ROW}"
    ws.auto_filter.ref = f"A4:{CALL_LAST_COL}{last}"
    if inputs.accounts:
        # Shade the whole row of every OVERDUE account; it follows the threshold.
        ws.conditional_formatting.add(
            f"A{CALL_FIRST_ROW}:{CALL_LAST_COL}{last}",
            FormulaRule(formula=[f'$I{CALL_FIRST_ROW}="OVERDUE"'], fill=FLAG_FILL, font=FLAG_FONT))
    return last
