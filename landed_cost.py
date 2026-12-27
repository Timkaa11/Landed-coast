import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font

duty_rate = 0.05
vat_rate = 0.12


def calculate(quotes):
    quotes = quotes.copy()

    quotes['goods_value'] = quotes['quantity'] * quotes['unit_price']

    rates_to_kzt = {
        'CNY': 69.06,
        'USD': 463.57,
        'KZT': 1
    }

    quotes["fx_to_kzt"] = quotes["currency"].map(rates_to_kzt)
    quotes["goods_value_kzt"] = quotes["goods_value"] * quotes["fx_to_kzt"]

    quotes['total_kg'] = quotes['unit_weight_kg'] * quotes['quantity']
    quotes['total_cbm'] = (
        quotes['length_cm'] * quotes['width_cm'] * quotes['height_cm'] / 1_000_000
    ) * quotes['quantity']

    freight_per_kg_usd = 0.85
    freight_per_cbm_usd = 95.00
    usd_to_kzt = rates_to_kzt['USD']

    quotes['freight_by_kg_kzt'] = quotes['total_kg'] * freight_per_kg_usd * usd_to_kzt
    quotes['freight_by_cbm_kzt'] = quotes['total_cbm'] * freight_per_cbm_usd * usd_to_kzt
    quotes['freight_kzt'] = quotes[['freight_by_kg_kzt', 'freight_by_cbm_kzt']].max(axis=1)

    quotes['freight_due_kzt'] = quotes['freight_kzt']
    quotes.loc[quotes['incoterm'] == "CIF", "freight_due_kzt"] = 0

    insurance_rate = 0.003
    quotes['insurance_kzt'] = quotes['goods_value_kzt'] * insurance_rate
    quotes.loc[quotes['incoterm'] == "CIF", "insurance_kzt"] = 0

    quotes['customs_value_kzt'] = (quotes['goods_value_kzt'] + quotes['freight_due_kzt'] + quotes['insurance_kzt'])
    quotes['duty_kzt'] = quotes['customs_value_kzt'] * duty_rate
    quotes['vat_kzt'] = (quotes['customs_value_kzt'] + quotes['duty_kzt']) * vat_rate

    quotes['fixed_fees_kzt'] = (180 + 250) * usd_to_kzt

    quotes['total_landed_cost_kzt'] = (
        quotes['customs_value_kzt']
        + quotes['duty_kzt']
        + quotes['vat_kzt']
        + quotes['fixed_fees_kzt']
    )
    quotes['landed_per_unit_kzt'] = quotes['total_landed_cost_kzt'] / quotes['quantity']

    ranked = quotes.sort_values('landed_per_unit_kzt').reset_index(drop=True)
    ranked['rank'] = ranked.index + 1
    return ranked


def save_workbook(ranked, path):
    wb = Workbook()

    assumptions = wb.active
    assumptions.title = 'Assumptions'
    assumptions.append(['Parameter', 'Value'])
    assumptions.append(['Duty Rate', duty_rate])
    assumptions.append(['VAT Rate', vat_rate])
    assumptions['B2'].number_format = '0.00%'
    assumptions['B3'].number_format = '0.00%'

    ws = wb.create_sheet('Comparison')
    headers = [
        'supplier', 'incoterm', 'quantity', 'Goods (KZT)',
        'Freight (KZT)', 'Insurance (KZT)', 'Customs Value (KZT)',
        'Duty (KZT)', 'VAT (KZT)', 'Fixed Fees (KZT)', 'Total Landed Cost (KZT)', 'Landed Cost per Unit (KZT)'
    ]
    ws.append(headers)

    for i, row in ranked.iterrows():
        r = i + 2
        ws.append([
            row['supplier'],
            row['incoterm'],
            row['quantity'],
            round(row['goods_value_kzt'], 2),
            round(row['freight_due_kzt'], 2),
            round(row['insurance_kzt'], 2),
            f"=D{r}+E{r}+F{r}",
            f"=G{r}*Assumptions!$B$2",
            f"=(G{r}+H{r})*Assumptions!$B$3",
            round(row['fixed_fees_kzt'], 2),
            f"=G{r}+H{r}+I{r}+J{r}",
            f"=K{r}/C{r}"
        ])

    for sheet in (assumptions, ws):
        for cell in sheet[1]:
            cell.font = Font(bold=True)
        for col in sheet.columns:
            col_letter = col[0].column_letter
            sheet.column_dimensions[col_letter].width = 18

    for row in ws.iter_rows(min_row=2, min_col=4, max_col=12):
        for cell in row:
            cell.number_format = '#,##0.00'

    wb.save(path)


if __name__ == "__main__":
    quotes = pd.read_csv('sample_quotes.csv')
    ranked = calculate(quotes)
    save_workbook(ranked, 'comparison.xlsx')
    print("Comparison saved to 'comparison.xlsx'")
    print(ranked[['rank', 'supplier', 'incoterm', 'landed_per_unit_kzt']].to_string(index=False))
