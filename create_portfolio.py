import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side, numbers
from openpyxl.utils import get_column_letter

wb = openpyxl.Workbook()

# ── Data ──
stocks = [
    ("AAPL",  46,  261.00,  236.25435),
    ("AMZN",  67,  238.44,  214.10030),
    ("BOXX", 444,  116.31,  116.05606),
    ("BRKU", 211,   21.86,   24.19280),
    ("COST",   9,  999.45,  979.81667),
    ("DDM",  172,   55.70,   52.25936),
    ("GOOGL", 45,  317.80,  219.24111),
    ("GRNY", 470,   24.99,   25.02906),
    ("IBKR", 117,   71.00,   55.94966),
    ("ICE",   66,  158.00,  166.82106),
    ("ITOCY",570,   12.81,   11.70437),
    ("LLY",    9,  940.06,  750.76111),
    ("MAR",   25,  354.97,  263.16000),
    ("MCD",   39,  305.60,  315.65692),
    ("META",  15,  630.41,  690.55000),
    ("MSFU", 116,   23.10,   23.37974),
    ("MSTR",  55,  128.76,  226.91091),
    ("NFLX", 125,  103.21,  101.87712),
    ("NVDA",  74,  188.27,  168.14743),
    ("NVDX", 400,   16.13,   16.61302),
    ("PEP",   46,  157.25,  142.64217),
    ("QQQ",   24,  612.49,  596.42222),
    ("RACE",  22,  357.00,  412.34773),
    ("SPGI",  27,  416.60,  470.27444),
    ("SSO",   66,   56.60,   57.56273),
    ("TQQQ", 878,   49.40,   31.86717),
    ("TSM",   41,  370.90,  257.91049),
    ("V",     36,  304.10,  325.85389),
    ("VOO",   40,  625.45,  607.73050),
]

sectors = {
    # Information Technology
    "AAPL":  "Information Technology",
    "NVDA":  "Information Technology",
    "TSM":   "Information Technology",
    "MSTR":  "Information Technology",
    # Communication Services
    "GOOGL": "Communication Services",
    "META":  "Communication Services",
    "NFLX":  "Communication Services",
    # Consumer Discretionary
    "AMZN":  "Consumer Discretionary",
    "MAR":   "Consumer Discretionary",
    "MCD":   "Consumer Discretionary",
    "RACE":  "Consumer Discretionary",
    # Consumer Staples
    "COST":  "Consumer Staples",
    "PEP":   "Consumer Staples",
    # Financials
    "IBKR":  "Financials",
    "ICE":   "Financials",
    "SPGI":  "Financials",
    "V":     "Financials",
    # Healthcare
    "LLY":   "Healthcare",
    # Industrials
    "ITOCY": "Industrials",
    # ETF – Index
    "QQQ":   "ETF - Index",
    "VOO":   "ETF - Index",
    # ETF – Leveraged
    "DDM":   "ETF - Leveraged",
    "SSO":   "ETF - Leveraged",
    "TQQQ":  "ETF - Leveraged",
    "MSFU":  "ETF - Leveraged (MSFT)",
    "NVDX":  "ETF - Leveraged (NVDA)",
    # ETF – Other
    "BOXX":  "ETF - Fixed Income",
    "BRKU":  "ETF - Equity (BRK)",
    "GRNY":  "ETF - Thematic",
}

# ── Styles ──
header_font = Font(name="Calibri", bold=True, color="FFFFFF", size=11)
header_fill = PatternFill(start_color="2F5496", end_color="2F5496", fill_type="solid")
header_align = Alignment(horizontal="center", vertical="center")
money_fmt = '#,##0.00'
pct_fmt = '0.00%'
num_fmt = '#,##0'
thin_border = Border(
    left=Side(style="thin"), right=Side(style="thin"),
    top=Side(style="thin"), bottom=Side(style="thin"),
)
total_font = Font(name="Calibri", bold=True, size=11)
total_fill = PatternFill(start_color="D9E2F3", end_color="D9E2F3", fill_type="solid")

green_font = Font(name="Calibri", color="006100")
green_fill = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
red_font = Font(name="Calibri", color="9C0006")
red_fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")

# =============================================
# Sheet 1: Portfolio Detail
# =============================================
ws = wb.active
ws.title = "Portfolio Detail"

headers = ["代號 (Symbol)", "股數 (Shares)", "現價 (Price)", "單位成本 (Unit Cost)",
           "持貨成本 (Total Cost)", "市值 (Market Value)", "損益 (P&L)", "損益% (P&L%)", "Sector"]
for col, h in enumerate(headers, 1):
    cell = ws.cell(row=1, column=col, value=h)
    cell.font = header_font
    cell.fill = header_fill
    cell.alignment = header_align
    cell.border = thin_border

for i, (sym, shares, price, unit_cost) in enumerate(stocks, 2):
    total_cost = shares * unit_cost
    market_val = shares * price
    pnl = market_val - total_cost
    pnl_pct = pnl / total_cost if total_cost != 0 else 0
    sector = sectors.get(sym, "Unknown")

    ws.cell(row=i, column=1, value=sym).font = Font(bold=True)
    ws.cell(row=i, column=2, value=shares).number_format = num_fmt
    ws.cell(row=i, column=3, value=price).number_format = money_fmt
    ws.cell(row=i, column=4, value=unit_cost).number_format = money_fmt
    ws.cell(row=i, column=5, value=total_cost).number_format = money_fmt
    ws.cell(row=i, column=6, value=market_val).number_format = money_fmt
    ws.cell(row=i, column=7, value=pnl).number_format = money_fmt
    ws.cell(row=i, column=8, value=pnl_pct).number_format = pct_fmt

    # Colour P&L
    pnl_cell = ws.cell(row=i, column=7)
    pct_cell = ws.cell(row=i, column=8)
    if pnl >= 0:
        pnl_cell.font = green_font; pnl_cell.fill = green_fill
        pct_cell.font = green_font; pct_cell.fill = green_fill
    else:
        pnl_cell.font = red_font; pnl_cell.fill = red_fill
        pct_cell.font = red_font; pct_cell.fill = red_fill

    ws.cell(row=i, column=9, value=sector)

    for col in range(1, 10):
        ws.cell(row=i, column=col).border = thin_border

# Totals row
total_row = len(stocks) + 2
ws.cell(row=total_row, column=1, value="Total").font = total_font
for col in range(1, 10):
    ws.cell(row=total_row, column=col).fill = total_fill
    ws.cell(row=total_row, column=col).border = thin_border
    ws.cell(row=total_row, column=col).font = total_font

total_cost_all = sum(s[1] * s[3] for s in stocks)
total_mv_all = sum(s[1] * s[2] for s in stocks)
total_pnl_all = total_mv_all - total_cost_all
total_pnl_pct = total_pnl_all / total_cost_all if total_cost_all != 0 else 0

ws.cell(row=total_row, column=2, value=sum(s[1] for s in stocks)).number_format = num_fmt
ws.cell(row=total_row, column=5, value=total_cost_all).number_format = money_fmt
ws.cell(row=total_row, column=6, value=total_mv_all).number_format = money_fmt
ws.cell(row=total_row, column=7, value=total_pnl_all).number_format = money_fmt
ws.cell(row=total_row, column=8, value=total_pnl_pct).number_format = pct_fmt

# Column widths
col_widths = [18, 14, 14, 16, 18, 18, 16, 12, 28]
for i, w in enumerate(col_widths, 1):
    ws.column_dimensions[get_column_letter(i)].width = w

# =============================================
# Sheet 2: By Sector
# =============================================
ws2 = wb.create_sheet("By Sector")

# Group data by sector
from collections import OrderedDict
sector_groups = OrderedDict()
for sym, shares, price, unit_cost in stocks:
    sec = sectors.get(sym, "Unknown")
    if sec not in sector_groups:
        sector_groups[sec] = []
    sector_groups[sec].append((sym, shares, price, unit_cost))

row = 1
sector_headers = ["代號 (Symbol)", "股數 (Shares)", "現價 (Price)", "單位成本 (Unit Cost)",
                  "持貨成本 (Total Cost)", "市值 (Market Value)", "損益 (P&L)", "損益% (P&L%)"]

sector_colors = {
    "Information Technology": "4472C4",
    "Communication Services": "ED7D31",
    "Consumer Discretionary": "A5A5A5",
    "Consumer Staples": "FFC000",
    "Financials": "5B9BD5",
    "Healthcare": "70AD47",
    "Industrials": "264478",
    "ETF - Index": "9B59B6",
    "ETF - Leveraged": "E74C3C",
    "ETF - Leveraged (MSFT)": "E74C3C",
    "ETF - Leveraged (NVDA)": "E74C3C",
    "ETF - Fixed Income": "1ABC9C",
    "ETF - Equity (BRK)": "1ABC9C",
    "ETF - Thematic": "1ABC9C",
}

for sec_name, sec_stocks in sector_groups.items():
    # Sector title row
    fill_color = sector_colors.get(sec_name, "2F5496")
    sec_fill = PatternFill(start_color=fill_color, end_color=fill_color, fill_type="solid")
    cell = ws2.cell(row=row, column=1, value=sec_name)
    cell.font = Font(name="Calibri", bold=True, color="FFFFFF", size=12)
    cell.fill = sec_fill
    for c in range(1, 9):
        ws2.cell(row=row, column=c).fill = sec_fill
        ws2.cell(row=row, column=c).border = thin_border
    ws2.merge_cells(start_row=row, start_column=1, end_row=row, end_column=8)
    row += 1

    # Headers
    for col, h in enumerate(sector_headers, 1):
        cell = ws2.cell(row=row, column=col, value=h)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_align
        cell.border = thin_border
    row += 1

    sec_total_cost = 0
    sec_total_mv = 0
    for sym, shares, price, unit_cost in sec_stocks:
        tc = shares * unit_cost
        mv = shares * price
        pnl = mv - tc
        pnl_pct = pnl / tc if tc != 0 else 0
        sec_total_cost += tc
        sec_total_mv += mv

        ws2.cell(row=row, column=1, value=sym).font = Font(bold=True)
        ws2.cell(row=row, column=2, value=shares).number_format = num_fmt
        ws2.cell(row=row, column=3, value=price).number_format = money_fmt
        ws2.cell(row=row, column=4, value=unit_cost).number_format = money_fmt
        ws2.cell(row=row, column=5, value=tc).number_format = money_fmt
        ws2.cell(row=row, column=6, value=mv).number_format = money_fmt
        ws2.cell(row=row, column=7, value=pnl).number_format = money_fmt
        ws2.cell(row=row, column=8, value=pnl_pct).number_format = pct_fmt

        pnl_cell = ws2.cell(row=row, column=7)
        pct_cell = ws2.cell(row=row, column=8)
        if pnl >= 0:
            pnl_cell.font = green_font; pnl_cell.fill = green_fill
            pct_cell.font = green_font; pct_cell.fill = green_fill
        else:
            pnl_cell.font = red_font; pnl_cell.fill = red_fill
            pct_cell.font = red_font; pct_cell.fill = red_fill

        for c in range(1, 9):
            ws2.cell(row=row, column=c).border = thin_border
        row += 1

    # Sector subtotal
    sec_pnl = sec_total_mv - sec_total_cost
    sec_pnl_pct = sec_pnl / sec_total_cost if sec_total_cost != 0 else 0
    ws2.cell(row=row, column=1, value="Subtotal").font = total_font
    ws2.cell(row=row, column=5, value=sec_total_cost).number_format = money_fmt
    ws2.cell(row=row, column=6, value=sec_total_mv).number_format = money_fmt
    ws2.cell(row=row, column=7, value=sec_pnl).number_format = money_fmt
    ws2.cell(row=row, column=8, value=sec_pnl_pct).number_format = pct_fmt
    for c in range(1, 9):
        ws2.cell(row=row, column=c).fill = total_fill
        ws2.cell(row=row, column=c).border = thin_border
        ws2.cell(row=row, column=c).font = total_font
    row += 2  # blank row between sectors

# Column widths for sheet 2
for i, w in enumerate(col_widths[:8], 1):
    ws2.column_dimensions[get_column_letter(i)].width = w

# ── Save ──
filepath = "/home/user/stock5000/stock_portfolio.xlsx"
wb.save(filepath)

# ── Print summary ──
print(f"Excel saved to: {filepath}")
print(f"\n{'='*50}")
print(f"  Total Holdings Cost:  ${total_cost_all:,.2f}")
print(f"  Total Market Value:   ${total_mv_all:,.2f}")
print(f"  Total P&L:            ${total_pnl_all:,.2f}")
print(f"  Total P&L%:           {total_pnl_pct:.2%}")
print(f"{'='*50}")
print(f"\nSector breakdown:")
for sec_name, sec_stocks in sector_groups.items():
    sec_cost = sum(s[1]*s[3] for s in sec_stocks)
    sec_mv = sum(s[1]*s[2] for s in sec_stocks)
    sec_pnl = sec_mv - sec_cost
    pct = sec_cost / total_cost_all * 100
    print(f"  {sec_name:30s}  Cost: ${sec_cost:>12,.2f}  ({pct:5.1f}%)  P&L: ${sec_pnl:>10,.2f}")
