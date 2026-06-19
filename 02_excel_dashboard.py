# ============================================================
#  Supermarket Sales — Automated Excel Dashboard
#  Data: supermarket_sales.csv (1,000 rows, Jan–Mar 2019)
#  Output: Supermarket_Sales_Dashboard.xlsx
#  Skills: Pandas, Matplotlib, openpyxl, data storytelling
# ============================================================

import pandas as pd
import matplotlib.pyplot as plt
import matplotlib.ticker as mticker
import seaborn as sns
import openpyxl
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.drawing.image import Image as XLImage
from openpyxl.utils import get_column_letter
from openpyxl.utils.dataframe import dataframe_to_rows
import os
import warnings

warnings.filterwarnings("ignore")
sns.set_theme(style="whitegrid")
plt.rcParams["font.family"] = "DejaVu Sans"

# ── Paths ────────────────────────────────────────────────────
DATA_FILE   = r"d:\Freelance\data\supermarket_sales.csv"
OUTPUT_FILE = r"d:\Freelance\data\Supermarket_Sales_Dashboard.xlsx"
IMG_DIR     = r"d:\Freelance\data\dashboard_imgs"
os.makedirs(IMG_DIR, exist_ok=True)

# ─────────────────────────────────────────────────────────────
#  STEP 1 — Load & prepare data
# ─────────────────────────────────────────────────────────────
print("Loading data …")
df = pd.read_csv(DATA_FILE)
df["Date"]       = pd.to_datetime(df["Date"])
df["Month_Num"]  = df["Date"].dt.month
df["Month_Name"] = df["Date"].dt.strftime("%b")

# Summary aggregations
total_revenue     = df["Total"].sum()
total_orders      = len(df)
avg_rating        = df["Rating"].mean()
best_branch_name  = df.groupby("Branch")["Total"].sum().idxmax()
best_branch_city  = df[df["Branch"] == best_branch_name]["City"].iloc[0]
best_product      = df.groupby("Product line")["Total"].sum().idxmax()

by_product = (
    df.groupby("Product line")
    .agg(Revenue=("Total", "sum"), Orders=("Invoice ID", "count"))
    .round(2)
    .sort_values("Revenue", ascending=False)
    .reset_index()
)
by_branch = (
    df.groupby(["Branch", "City"])
    .agg(Revenue=("Total", "sum"), Orders=("Invoice ID", "count"),
         Avg_Rating=("Rating", "mean"))
    .round(2)
    .reset_index()
    .sort_values("Branch")
)
by_payment = (
    df.groupby("Payment")
    .agg(Revenue=("Total", "sum"), Orders=("Invoice ID", "count"))
    .round(2)
    .reset_index()
    .sort_values("Revenue", ascending=False)
)
monthly = (
    df.groupby(["Month_Num", "Month_Name"])
    .agg(Revenue=("Total", "sum"), Orders=("Invoice ID", "count"))
    .round(2)
    .reset_index()
    .sort_values("Month_Num")
)
by_gender = (
    df.groupby("Gender")
    .agg(Revenue=("Total", "sum"), Orders=("Invoice ID", "count"))
    .round(2)
    .reset_index()
)
by_customer = (
    df.groupby("Customer type")
    .agg(Revenue=("Total", "sum"), Orders=("Invoice ID", "count"))
    .round(2)
    .reset_index()
)
by_product_gender = (
    df.groupby(["Product line", "Gender"])["Total"]
    .sum()
    .round(2)
    .unstack()
    .reset_index()
)

# ─────────────────────────────────────────────────────────────
#  STEP 2 — Build charts (PNG → embed in Excel)
# ─────────────────────────────────────────────────────────────
print("Generating charts …")

BLUE   = "#1565C0"
GREEN  = "#2E7D32"
ORANGE = "#E65100"
PURPLE = "#6A1B9A"
TEAL   = "#00695C"

# ── Chart 1: Revenue by Product Line (horizontal bar)
fig, ax = plt.subplots(figsize=(8, 4.8))
bar_colors = [BLUE if i == 0 else "#90CAF9" for i in range(len(by_product))]
bars = ax.barh(by_product["Product line"], by_product["Revenue"],
               color=bar_colors, edgecolor="white", height=0.6)
ax.xaxis.set_major_formatter(mticker.FuncFormatter(lambda x, _: f"${x/1000:.0f}K"))
ax.set_title("Revenue by Product Line", fontsize=13, fontweight="bold", pad=10)
ax.set_xlabel("Revenue (USD)")
ax.invert_yaxis()
for bar in bars:
    ax.text(bar.get_width() + 200, bar.get_y() + bar.get_height() / 2,
            f"${bar.get_width():,.0f}", va="center", fontsize=8.5, color="#333")
ax.spines["top"].set_visible(False)
ax.spines["right"].set_visible(False)
plt.tight_layout()
c1 = os.path.join(IMG_DIR, "c1_product.png")
plt.savefig(c1, dpi=150, bbox_inches="tight", facecolor="white")
plt.close()

# ── Chart 2: Monthly Revenue Trend (line + area)
fig, ax = plt.subplots(figsize=(7, 4))
x = range(len(monthly))
ax.plot(x, monthly["Revenue"], marker="o", linewidth=2.5,
        color=ORANGE, markersize=9, markerfacecolor="white", markeredgewidth=2.5)
ax.fill_between(x, monthly["Revenue"], alpha=0.13, color=ORANGE)
ax.set_xticks(list(x))
ax.set_xticklabels(monthly["Month_Name"], fontsize=12)
ax.yaxis.set_major_formatter(mticker.FuncFormatter(lambda v, _: f"${v/1000:.0f}K"))
ax.set_title("Monthly Revenue Trend", fontsize=13, fontweight="bold", pad=10)
ax.set_ylabel("Revenue (USD)")
for idx, row in enumerate(monthly.itertuples()):
    ax.annotate(f"${row.Revenue:,.0f}",
                xy=(idx, row.Revenue),
                xytext=(0, 10), textcoords="offset points",
                ha="center", fontsize=9, fontweight="bold", color=ORANGE)
ax.spines["top"].set_visible(False)
ax.spines["right"].set_visible(False)
plt.tight_layout()
c2 = os.path.join(IMG_DIR, "c2_monthly.png")
plt.savefig(c2, dpi=150, bbox_inches="tight", facecolor="white")
plt.close()

# ── Chart 3: Payment Method (donut)
fig, ax = plt.subplots(figsize=(5.5, 4.5))
wedge_colors = [GREEN, "#43A047", "#81C784"]
wedges, texts, autotexts = ax.pie(
    by_payment["Revenue"],
    labels=by_payment["Payment"],
    colors=wedge_colors,
    autopct="%1.1f%%",
    startangle=90,
    wedgeprops=dict(width=0.52, edgecolor="white", linewidth=2),
    textprops={"fontsize": 10},
)
for at in autotexts:
    at.set_fontweight("bold")
ax.set_title("Payment Method Share", fontsize=13, fontweight="bold", pad=10)
plt.tight_layout()
c3 = os.path.join(IMG_DIR, "c3_payment.png")
plt.savefig(c3, dpi=150, bbox_inches="tight", facecolor="white")
plt.close()

# ── Chart 4: Revenue by Branch (grouped with rating)
fig, ax = plt.subplots(figsize=(6.5, 4))
branch_labels = [f"Branch {b}\n({c})" for b, c in
                 zip(by_branch["Branch"], by_branch["City"])]
bar_colors_b = [PURPLE, "#8E24AA", "#AB47BC"]
bars = ax.bar(branch_labels, by_branch["Revenue"],
              color=bar_colors_b, width=0.5, edgecolor="white")
ax.yaxis.set_major_formatter(mticker.FuncFormatter(lambda v, _: f"${v/1000:.0f}K"))
ax.set_title("Revenue by Branch", fontsize=13, fontweight="bold", pad=10)
ax.set_ylabel("Revenue (USD)")
for bar, row in zip(bars, by_branch.itertuples()):
    ax.text(bar.get_x() + bar.get_width() / 2, bar.get_height() + 150,
            f"${row.Revenue:,.0f}\n★ {row.Avg_Rating:.1f}",
            ha="center", fontsize=8.5, fontweight="bold", color="#333")
ax.spines["top"].set_visible(False)
ax.spines["right"].set_visible(False)
plt.tight_layout()
c4 = os.path.join(IMG_DIR, "c4_branch.png")
plt.savefig(c4, dpi=150, bbox_inches="tight", facecolor="white")
plt.close()

# ── Chart 5: Revenue by Product & Gender (grouped bar)
fig, ax = plt.subplots(figsize=(9, 4.5))
x = range(len(by_product_gender))
width = 0.38
male_rev   = by_product_gender["Male"]
female_rev = by_product_gender["Female"]
ax.bar([i - width/2 for i in x], male_rev,   width=width, label="Male",   color=BLUE,  edgecolor="white")
ax.bar([i + width/2 for i in x], female_rev, width=width, label="Female", color=TEAL, edgecolor="white")
ax.set_xticks(list(x))
ax.set_xticklabels(by_product_gender["Product line"],
                   rotation=18, ha="right", fontsize=8.5)
ax.yaxis.set_major_formatter(mticker.FuncFormatter(lambda v, _: f"${v/1000:.0f}K"))
ax.set_title("Revenue by Product Line & Gender", fontsize=13, fontweight="bold", pad=10)
ax.set_ylabel("Revenue (USD)")
ax.legend(fontsize=10)
ax.spines["top"].set_visible(False)
ax.spines["right"].set_visible(False)
plt.tight_layout()
c5 = os.path.join(IMG_DIR, "c5_gender.png")
plt.savefig(c5, dpi=150, bbox_inches="tight", facecolor="white")
plt.close()

print("  5 charts saved.")

# ─────────────────────────────────────────────────────────────
#  STEP 3 — Build Excel Workbook
# ─────────────────────────────────────────────────────────────
print("Building Excel workbook …")

wb = Workbook()
wb.remove(wb.active)

# ── Style helpers ─────────────────────────────────────────────
C_BLUE_D  = "1565C0"
C_BLUE_L  = "EBF3FF"
C_GREEN   = "2E7D32"
C_ORANGE  = "E65100"
C_PURPLE  = "6A1B9A"
C_TEAL    = "00695C"
C_WHITE   = "FFFFFF"
C_GREY_L  = "F5F7FA"
C_GREY_B  = "CFD8DC"
C_TEXT    = "212121"
C_HEADER  = "ECEFF1"

def sfill(c): return PatternFill("solid", fgColor=c)
def sfont(bold=False, size=11, color=C_TEXT, italic=False):
    return Font(bold=bold, size=size, color=color, italic=italic, name="Calibri")
def salign(h="center", v="center", wrap=False, indent=0):
    return Alignment(horizontal=h, vertical=v, wrap_text=wrap, indent=indent)
def sborder(color=C_GREY_B):
    s = Side(style="thin", color=color)
    return Border(left=s, right=s, top=s, bottom=s)

def kpi_card(ws, row, col, title, value, sub, color, w=3, h=5):
    """Draw a KPI card using merged cells."""
    end_col = col + w - 1
    # title row
    ws.merge_cells(start_row=row, start_column=col, end_row=row, end_column=end_col)
    c = ws.cell(row=row, column=col, value=title)
    c.fill = sfill(color); c.font = sfont(bold=True, size=9, color=C_WHITE)
    c.alignment = salign()
    # value rows
    ws.merge_cells(start_row=row+1, start_column=col, end_row=row+h-2, end_column=end_col)
    c2 = ws.cell(row=row+1, column=col, value=value)
    c2.fill = sfill(C_WHITE); c2.font = sfont(bold=True, size=17, color=color)
    c2.alignment = salign()
    # sub label
    ws.merge_cells(start_row=row+h-1, start_column=col, end_row=row+h-1, end_column=end_col)
    c3 = ws.cell(row=row+h-1, column=col, value=sub)
    c3.fill = sfill(C_GREY_L); c3.font = sfont(size=8, color="757575", italic=True)
    c3.alignment = salign()

def write_table(ws, df_table, start_row, start_col, title_color=C_BLUE_D):
    """Write a styled dataframe table."""
    cols = list(df_table.columns)
    # header
    for j, col_name in enumerate(cols):
        c = ws.cell(row=start_row, column=start_col + j, value=col_name)
        c.fill = sfill(title_color)
        c.font = sfont(bold=True, size=10, color=C_WHITE)
        c.alignment = salign()
        c.border = sborder()
    # rows
    for i, row_data in enumerate(df_table.itertuples(index=False), start=1):
        bg = C_WHITE if i % 2 == 0 else C_GREY_L
        for j, val in enumerate(row_data):
            c = ws.cell(row=start_row + i, column=start_col + j, value=val)
            c.fill = sfill(bg)
            c.font = sfont(size=10)
            c.alignment = salign()
            c.border = sborder()

# ═══════════════════════════════════════════════════════════
#  SHEET 1: Dashboard
# ═══════════════════════════════════════════════════════════
ws = wb.create_sheet("Dashboard")
ws.sheet_view.showGridLines = False
ws.sheet_view.zoomScale = 85

# Column widths (18 columns)
for col_idx in range(1, 20):
    ws.column_dimensions[get_column_letter(col_idx)].width = 12
# Row heights
for r in range(1, 65):
    ws.row_dimensions[r].height = 20

# ── Title bar (rows 1–3)
ws.merge_cells("A1:R3")
tc = ws["A1"]
tc.value = "SUPERMARKET SALES DASHBOARD   |   Jan – Mar 2019   |   Branches: Yangon · Mandalay · Naypyitaw"
tc.fill = sfill(C_BLUE_D)
tc.font = sfont(bold=True, size=15, color=C_WHITE)
tc.alignment = salign()
ws.row_dimensions[1].height = 14
ws.row_dimensions[2].height = 22
ws.row_dimensions[3].height = 14

# ── KPI Cards (rows 4–9, 5 cards across 15 columns)
kpi_data = [
    ("TOTAL REVENUE",      f"${total_revenue:,.0f}", "Jan – Mar 2019",            C_BLUE_D, 1),
    ("TOTAL TRANSACTIONS", f"{total_orders:,}",       "Across 3 branches",          C_GREEN,  4),
    ("AVG CUSTOMER RATING",f"{avg_rating:.2f} / 10",  "Based on all transactions",  C_ORANGE, 7),
    ("TOP BRANCH",         f"Branch {best_branch_name}", f"{best_branch_city}",     C_PURPLE, 10),
    ("TOP PRODUCT LINE",   best_product[:22],           "Highest revenue category",  C_TEAL,  13),
]
ws.row_dimensions[4].height = 8  # top padding
for title, value, sub, color, col in kpi_data:
    kpi_card(ws, 5, col, title, value, sub, color, w=3, h=5)

# ── Spacer row
ws.row_dimensions[10].height = 10

# ── Section label: charts
def section_label(ws, cell, text, color=C_BLUE_D):
    c = ws[cell]
    c.value = text
    c.fill = sfill(C_BLUE_L)
    c.font = sfont(bold=True, size=10, color=color)
    c.alignment = salign(h="left", indent=1)

# Chart section headers
ws.merge_cells("A11:I11")
section_label(ws, "A11", "  Revenue by Product Line")
ws.merge_cells("J11:R11")
section_label(ws, "J11", "  Monthly Revenue Trend")
ws.merge_cells("A29:I29")
section_label(ws, "A29", "  Payment Method Share")
ws.merge_cells("J29:R29")
section_label(ws, "J29", "  Revenue by Branch")
ws.merge_cells("A47:R47")
section_label(ws, "A47", "  Revenue by Product Line & Gender")

# ── Embed chart images
def embed(ws, path, anchor, w_px, h_px):
    img = XLImage(path)
    img.width  = w_px
    img.height = h_px
    ws.add_image(img, anchor)

embed(ws, c1, "A12",  480, 288)   # product line
embed(ws, c2, "J12",  420, 288)   # monthly trend
embed(ws, c3, "A30",  330, 270)   # payment donut
embed(ws, c4, "J30",  390, 270)   # branch
embed(ws, c5, "A48",  780, 270)   # gender breakdown

# ─────────────────────────────────────────────────────────────
#  SHEET 2: Summary Tables
# ─────────────────────────────────────────────────────────────
ws2 = wb.create_sheet("Summary Tables")
ws2.sheet_view.showGridLines = False

# Set widths
for col_idx in range(1, 15):
    ws2.column_dimensions[get_column_letter(col_idx)].width = 22
for r in range(1, 80):
    ws2.row_dimensions[r].height = 18

# Title
ws2.merge_cells("A1:G2")
t = ws2["A1"]
t.value = "Summary Tables — Supermarket Sales Jan–Mar 2019"
t.fill = sfill(C_BLUE_D)
t.font = sfont(bold=True, size=13, color=C_WHITE)
t.alignment = salign()

def table_title(ws, cell, text, merge_end, color=C_BLUE_D):
    ws.merge_cells(f"{cell}:{merge_end}")
    c = ws[cell]
    c.value = text
    c.fill = sfill(color)
    c.font = sfont(bold=True, size=11, color=C_WHITE)
    c.alignment = salign()

# Table 1: by Product Line
table_title(ws2, "A4", "Revenue by Product Line", "C4", C_BLUE_D)
write_table(ws2, by_product[["Product line", "Revenue", "Orders"]], 5, 1, C_BLUE_D)

# Table 2: by Branch
table_title(ws2, "E4", "Revenue by Branch", "H4", C_PURPLE)
write_table(ws2, by_branch.rename(columns={"Avg_Rating": "Avg Rating"}), 5, 5, C_PURPLE)

# Table 3: by Payment
table_title(ws2, "A14", "Revenue by Payment Method", "C14", C_GREEN)
write_table(ws2, by_payment[["Payment", "Revenue", "Orders"]], 15, 1, C_GREEN)

# Table 4: Monthly Summary
table_title(ws2, "E14", "Monthly Revenue Summary", "H14", C_ORANGE)
write_table(ws2, monthly[["Month_Name", "Revenue", "Orders"]].rename(
    columns={"Month_Name": "Month"}), 15, 5, C_ORANGE)

# Table 5: by Customer Type
table_title(ws2, "A21", "Revenue by Customer Type", "C21", C_TEAL)
write_table(ws2, by_customer, 22, 1, C_TEAL)

# Table 6: by Gender
table_title(ws2, "E21", "Revenue by Gender", "G21", C_TEAL)
write_table(ws2, by_gender, 22, 5, C_TEAL)

# ─────────────────────────────────────────────────────────────
#  SHEET 3: Raw Data
# ─────────────────────────────────────────────────────────────
ws3 = wb.create_sheet("Raw Data")
ws3.freeze_panes = "A2"

# Header row
headers = list(df.columns)
for j, h_name in enumerate(headers, start=1):
    c = ws3.cell(row=1, column=j, value=h_name)
    c.fill = sfill(C_BLUE_D)
    c.font = sfont(bold=True, size=10, color=C_WHITE)
    c.alignment = salign()
    c.border = sborder()
    ws3.column_dimensions[get_column_letter(j)].width = max(len(h_name) + 2, 12)

# Data rows
for i, row_data in enumerate(df.itertuples(index=False), start=2):
    bg = C_WHITE if i % 2 == 0 else C_GREY_L
    for j, val in enumerate(row_data, start=1):
        c = ws3.cell(row=i, column=j)
        if hasattr(val, "date"):
            c.value = val.date()
        else:
            c.value = val
        c.fill = sfill(bg)
        c.font = sfont(size=9)
        c.alignment = salign(h="left", v="center")
        c.border = sborder("E0E0E0")

# ─────────────────────────────────────────────────────────────
#  Save
# ─────────────────────────────────────────────────────────────
wb.active = ws  # open on Dashboard
wb.save(OUTPUT_FILE)

size_mb = os.path.getsize(OUTPUT_FILE) / 1024 / 1024
print(f"\nDone! Excel file saved:")
print(f"  Path  : {OUTPUT_FILE}")
print(f"  Size  : {size_mb:.1f} MB")
print(f"  Sheets: Dashboard | Summary Tables | Raw Data")
print(f"\nKPI Summary:")
print(f"  Total Revenue   : ${total_revenue:,.2f}")
print(f"  Total Orders    : {total_orders:,}")
print(f"  Avg Rating      : {avg_rating:.2f} / 10")
print(f"  Top Branch      : {best_branch_name} - {best_branch_city}")
print(f"  Top Product     : {best_product}")
