# -*- coding: utf-8 -*-
"""
Created on Thu Jan 22 12:07:26 2026

@author: BalasundaramL
"""

# ============================================================
# One Excel report with:
#   • Summary sheet (hyperlinks to each Channel/UID sheet)
#   • One sheet per channel and/or per uid:
#       - Data table (starts at row 3 to leave space for "Back" link)
#       - Summary block (Cost/Profit @ MROI=1, ROI, Method)
#       - Plot (Profit vs Cost with ROI & MROI on secondary axis)
#       - Legend outside, bottom, horizontal
#       - Title: "Channel: {name} - Profit Vs Cost Curve" or "UID: {name} - ..."
#       - "◀ Back to Summary" button-like hyperlink in cell A1
# Output Excel is saved in the SAME folder as the input file.
# ============================================================
from pathlib import Path
from io import BytesIO
import json

import numpy as np
import pandas as pd
import matplotlib.pyplot as plt

from PIL import Image as PILImage
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ------------------ USER SETTINGS ------------------
# If using a raw string (r"..."), don't end it with a single backslash.
INPUT_DIR  = Path(r"C:\Users\BalasundaramL\Music\Automation\Saturation curve")
INPUT_FILE = "Total_radio_repair.csv"  # Can be .csv or .json
# ---------------------------------------------------

plt.rcParams.update({
    "figure.dpi": 150,
    "axes.titlesize": 11,
    "axes.labelsize": 10,
    "legend.fontsize": 9,
})

# ------------------ FILE LOADING ------------------
def load_json_to_dataframe(json_path):
    """
    Load a JSON file where each key maps to an array of values.
    Convert it to a pandas DataFrame where each key becomes a column.
    """
    with open(json_path, 'r', encoding='utf-8') as f:
        data = json.load(f)
    
    # Create DataFrame from the dict of arrays
    df = pd.DataFrame(data)
    return df

def load_input_file(file_path):
    """
    Load either CSV or JSON file and return as DataFrame.
    Auto-detects format based on file extension.
    """
    if file_path.suffix.lower() == '.json':
        df = load_json_to_dataframe(file_path)
    elif file_path.suffix.lower() == '.csv':
        df = pd.read_csv(file_path)
    else:
        raise ValueError(f"Unsupported file format: {file_path.suffix}. Use .csv or .json")
    
    return df

# ------------------ HELPERS ------------------
def sanitize_sheet_name(name: str) -> str:
    """Make a valid (<=31 chars) Excel sheet name (strip invalid chars)."""
    bad = set(r'[]:*?/\\')
    cleaned = "".join(ch for ch in str(name) if ch not in bad)
    if len(cleaned) == 0:
        cleaned = "Sheet"
    return cleaned[:31]

def ensure_unique_sheet_name(base_name: str, existing: set) -> str:
    """
    Ensure sheet name uniqueness in the workbook.
    Keeps the name as-is if unique; otherwise appends " (2)", " (3)", ...
    """
    name = base_name
    n = 2
    while name in existing:
        suffix = f" ({n})"
        # Respect 31-char Excel limit
        name = (base_name[: (31 - len(suffix))] + suffix) if len(base_name) + len(suffix) > 31 else base_name + suffix
        n += 1
    existing.add(name)
    return name

def find_cost_profit_at_mroi1(cost, profit, mroi, mroi_right=None):
    """
    Compute Cost & Profit at MROI=1.
    - Interpolates between the first adjacent pair that straddles 1.
    - If MROI never reaches 1, extrapolates using edge segment:
        * all >1 -> extrapolate RIGHT (last two points)
        * all <1 -> extrapolate LEFT  (first two points)
    Returns: (x_star, p_star, roi_star, method, (i, j))
    """
    c = np.asarray(cost, float)
    p = np.asarray(profit, float)
    m = np.asarray(mroi, float)

    # Build a working MROI series minimizing NaNs
    m_work = m.copy()
    if mroi_right is not None:
        mr = np.asarray(mroi_right, float)
        if np.isnan(m_work[0]) and len(mr) > 0 and not np.isnan(mr[0]):
            m_work[0] = mr[0]
    # Fill trailing NaN with previous value if possible (keep series contiguous)
    if len(m_work) >= 2 and np.isnan(m_work[-1]) and not np.isnan(m_work[-2]):
        m_work[-1] = m_work[-2]

    valid = ~np.isnan(m_work)
    c, p, m_work = c[valid], p[valid], m_work[valid]

    # Sort by cost (defensive)
    order = np.argsort(c)
    c, p, m_work = c[order], p[order], m_work[order]

    if len(c) < 2:
        return np.nan, np.nan, np.nan, "insufficient_points", None

    # Exact MROI=1 row?
    eq_idx = np.where(np.isclose(m_work, 1.0, atol=1e-12))[0]
    if len(eq_idx) > 0:
        j = int(eq_idx[0])
        return c[j], p[j], p[j] / c[j], "exact_point", (j, j)

    # First crossing around 1
    cross_idx = None
    for i in range(len(c) - 1):
        a, b = m_work[i], m_work[i + 1]
        if (a > 1 and b < 1) or (a < 1 and b > 1):
            cross_idx = i
            break

    def interp(i, j):
        x1, x2 = c[i], c[j]
        m1, m2 = m_work[i], m_work[j]
        if np.isclose(m2, m1):
            x_star = (x1 + x2) / 2.0
        else:
            x_star = x1 + (1 - m1) * (x2 - x1) / (m2 - m1)
        # Profit at x*
        p1, p2 = p[i], p[j]
        if np.isclose(x2, x1):
            p_star = (p1 + p2) / 2.0
        else:
            p_star = p1 + (x_star - x1) * (p2 - p1) / (x2 - x1)
        return x_star, p_star

    if cross_idx is not None:
        x_star, p_star = interp(cross_idx, cross_idx + 1)
        return x_star, p_star, p_star / x_star, "interpolate", (cross_idx, cross_idx + 1)

    # No internal crossing: extrapolate at edges
    if np.all(m_work > 1):
        i, j = len(c) - 2, len(c) - 1  # right edge
        x_star, p_star = interp(i, j)
        return x_star, p_star, p_star / x_star, "extrapolate_right", (i, j)
    elif np.all(m_work < 1):
        i, j = 0, 1  # left edge
        x_star, p_star = interp(i, j)
        return x_star, p_star, p_star / x_star, "extrapolate_left", (i, j)

    # Fallback (rare)
    j = int(np.argmin(np.abs(m_work - 1)))
    return c[j], p[j], p[j] / c[j], "nearest_point", (j, j)

def build_plot(df_group, x_star, p_star, title):
    """
    Returns a PNG bytes buffer for the group plot:
    - Profit vs Cost (primary)
    - ROI & MROI (secondary)
    - Annotation at MROI=1 (1-decimal)
    - Legend at bottom outside, horizontal
    - Title per provided 'title'
    """
    df_group = df_group.sort_values("cost")
    x = df_group["cost"].to_numpy()
    y = df_group["profit"].to_numpy()
    roi = df_group["roi"].to_numpy()
    mroi = df_group["marginalroi"].to_numpy()

    fig, ax1 = plt.subplots(figsize=(8.2, 4.8))

    # Primary axis: Profit vs Cost
    l_profit, = ax1.plot(x, y, marker="o", color="#1f77b4", label="Profit")
    ax1.set_xlabel("Cost")
    ax1.set_ylabel("Profit", color="#1f77b4")
    ax1.tick_params(axis="y", labelcolor="#1f77b4")

    # Make sure MROI=1 point shows in bounds
    if np.isfinite(x_star) and np.isfinite(p_star):
        x_min, x_max = np.min(x), np.max(x)
        y_min, y_max = np.min(y), np.max(y)
        x_min = min(x_min, x_star)
        x_max = max(x_max, x_star)
        y_min = min(y_min, p_star)
        y_max = max(y_max, p_star)
        ax1.set_xlim(x_min * 0.98, x_max * 1.02)
        ax1.set_ylim(y_min * 0.98, y_max * 1.02)

        ax1.scatter([x_star], [p_star], color="black", zorder=5)
        ax1.axvline(x_star, color="gray", linestyle=":", linewidth=1)
        ax1.annotate(f"Cost={x_star:,.1f}\nProfit={p_star:,.1f}",
                     xy=(x_star, p_star), xytext=(10, 10), textcoords="offset points",
                     bbox=dict(boxstyle="round,pad=0.3", fc="white", ec="gray", alpha=0.9))

    # Secondary axis: ROI & MROI
    ax2 = ax1.twinx()
    l_roi,  = ax2.plot(x, roi,  color="#2ca02c", linestyle="--", marker="^", label="ROI")
    l_mroi, = ax2.plot(x, mroi, color="#ff7f0e", linestyle="-", marker="s", label="MROI")
    l_one   = ax2.axhline(1, color="red", linestyle="--", linewidth=1, label="MROI=1")
    ax2.set_ylabel("ROI / MROI")

    # Title
    fig.suptitle(title)

    # Legend OUTSIDE bottom, horizontal
    handles = [l_profit, l_roi, l_mroi, l_one]
    labels  = [h.get_label() for h in handles]
    fig.subplots_adjust(bottom=0.26, top=0.88)  # more bottom margin for legend
    fig.legend(handles, labels,
               loc="lower center",
               bbox_to_anchor=(0.5, 0.03),
               ncol=4,
               frameon=False)

    buf = BytesIO()
    # Leave space for legend & title
    fig.tight_layout(rect=[0, 0.10, 1, 0.92])
    fig.savefig(buf, format="png", dpi=150)
    plt.close(fig)
    buf.seek(0)
    return buf

def style_back_button_cell(ws, cell_addr, summary_sheet_name):
    """
    Make a 'button-like' cell at the top linking back to Summary.
    """
    cell = ws[cell_addr]
    cell.value = "◀ Back to Summary"
    # Internal hyperlink needs the # and quoted sheet name if spaces
    cell.hyperlink = f"#'{summary_sheet_name}'!A1"
    cell.font = Font(color="0563C1", bold=True, underline="single")
    cell.alignment = Alignment(horizontal="center", vertical="center")
    cell.fill = PatternFill("solid", fgColor="DDEBF7")  # light blue
    thick = Side(style="thin", color="4F81BD")
    cell.border = Border(left=thick, right=thick, top=thick, bottom=thick)
    # Widen column A a bit for the button
    ws.column_dimensions["A"].width = 24
    # Keep header visible while scrolling
    ws.freeze_panes = "A4"  # since table starts at row 3 (header on row 3)

def write_summary(ws, start_row, pairs):
    """Write key-value summary rows; return next row index."""
    row = start_row
    for label, value in pairs:
        ws.cell(row=row, column=1, value=label)
        ws.cell(row=row, column=2, value=value)
        row += 1
    ws.column_dimensions[get_column_letter(1)].width = 24
    ws.column_dimensions[get_column_letter(2)].width = 18
    return row

def process_dimension(df, group_col, writer, used_sheet_names, summary_list, summary_sheet_name):
    """
    Create one sheet per unique value in group_col ('channel' or 'uid'):
      - write table (starting row 3)
      - compute Cost/Profit at MROI=1
      - embed plot (legend outside)
      - add summary block
      - add 'Back to Summary' button at A1
    Also record info for the Summary sheet (summary_list).
    """
    if group_col not in df.columns:
        return 0  # skip silently if not present

    count = 0
    for key, df_group in df.groupby(group_col):
        df_group = df_group.sort_values("cost").reset_index(drop=True)

        # Compute Cost/Profit at MROI=1
        x_star, p_star, roi_star, method, _ = find_cost_profit_at_mroi1(
            df_group["cost"].to_numpy(),
            df_group["profit"].to_numpy(),
            df_group["marginalroi"].to_numpy(),
            df_group["marginalroi_right"].to_numpy() if "marginalroi_right" in df_group.columns else None
        )

        # Sheet name:
        raw_name = str(key)
        sheet_base = sanitize_sheet_name(raw_name)
        sheet_name = ensure_unique_sheet_name(sheet_base, used_sheet_names)

        # Write table (start at row=3 for space for the back link at row=1)
        startrow = 2  # zero-based offset ⇒ header in Excel row 3
        df_group.to_excel(writer, sheet_name=sheet_name, index=False, startrow=startrow)
        ws = writer.sheets[sheet_name]

        # Back to summary "button"
        style_back_button_cell(ws, "A1", summary_sheet_name)

        # Summary block (after the table)
        last_data_row = startrow + len(df_group)  # header row at startrow, last data row index = startrow + len(df)
        summary_start_row = last_data_row + 3
        summary_pairs = [
            ("Cost at MROI = 1", None if not np.isfinite(x_star) else float(f"{x_star:.1f}")),
            ("Profit at MROI = 1", None if not np.isfinite(p_star) else float(f"{p_star:.1f}")),
            ("ROI at that point", None if not np.isfinite(roi_star) else float(f"{roi_star:.3f}")),
            ("Method", method),
        ]
        next_row = write_summary(ws, summary_start_row, summary_pairs)

        # Plot
        title_prefix = "Channel" if group_col == "channel" else "UID"
        title = f"{title_prefix}: {raw_name} - Profit Vs Cost Curve"
        buf = build_plot(df_group, x_star, p_star, title=title)
        pil_img = PILImage.open(buf)
        xl_img = XLImage(pil_img)

        # Embed image one row after the summary
        anchor_cell = f"A{next_row + 1}"
        ws.add_image(xl_img, anchor_cell)

        # Keep track for Summary sheet
        summary_list.append({
            "type": group_col.capitalize(),  # "Channel" or "Uid"
            "name": raw_name,
            "sheet": sheet_name,             # actual (maybe de-duped) sheet name
            "cost_at_mroi1": None if not np.isfinite(x_star) else float(f"{x_star:.1f}"),
            "profit_at_mroi1": None if not np.isfinite(p_star) else float(f"{p_star:.1f}"),
            "roi_at_point": None if not np.isfinite(roi_star) else float(f"{roi_star:.3f}"),
            "method": method,
        })

        count += 1
    return count

# ------------------ MAIN ------------------
def main():
    in_path = INPUT_DIR / INPUT_FILE
    if not in_path.exists():
        raise FileNotFoundError(f"Input file not found: {in_path}")

    # Output Excel in the SAME folder
    out_xlsx = INPUT_DIR / f"{Path(INPUT_FILE).stem}_channel_uid_report.xlsx"

    # Load data (auto-detects JSON or CSV)
    df = load_input_file(in_path)
    
    # Normalize column names
    df.columns = [c.strip().strip('"') for c in df.columns]

    # Coerce numerics
    for col in ["profit", "cost", "roi", "marginalroi", "marginalroi_right"]:
        if col in df.columns:
            df[col] = pd.to_numeric(df[col], errors="coerce")

    # Basic validation
    required = {"cost", "profit", "roi", "marginalroi"}
    missing = required - set(df.columns)
    if missing:
        raise ValueError(f"Missing required columns: {missing}")

    with pd.ExcelWriter(out_xlsx, engine="openpyxl") as writer:
        used_sheet_names = set()
        summary_entries = []

        # Create Summary sheet placeholder first (so we know its name)
        summary_sheet_name = "Summary"
        summary_sheet_name = ensure_unique_sheet_name(summary_sheet_name, used_sheet_names)
        # write an empty frame first; we'll fill & style later
        pd.DataFrame({"_": []}).to_excel(writer, sheet_name=summary_sheet_name, index=False)
        ws_summary = writer.sheets[summary_sheet_name]

        # Generate CHANNEL sheets
        n_channel = process_dimension(df, "channel", writer, used_sheet_names, summary_entries, summary_sheet_name)
        # Generate UID sheets
        n_uid     = process_dimension(df, "uid",     writer, used_sheet_names, summary_entries, summary_sheet_name)

        if n_channel == 0 and n_uid == 0:
            raise ValueError("Neither 'channel' nor 'uid' column was found in the input file.")

        # ----- Build the Summary sheet -----
        # Clean the placeholder content
        ws_summary.delete_rows(1, ws_summary.max_row)

        # Build a DataFrame with both Channel and UID sections
        df_summary = pd.DataFrame(summary_entries)

        # Write Channels section (if any)
        current_row = 1
        if (df_summary["type"] == "Channel").any():
            ws_summary.cell(row=current_row, column=1, value="Channels").font = Font(bold=True, size=12)
            current_row += 1
            cols = ["name", "sheet", "cost_at_mroi1", "profit_at_mroi1", "roi_at_point", "method"]
            headers = ["Channel", "Sheet", "Cost@MROI=1", "Profit@MROI=1", "ROI@Point", "Method"]
            # Write headers
            for j, h in enumerate(headers, start=1):
                cell = ws_summary.cell(row=current_row, column=j, value=h)
                cell.font = Font(bold=True)
            current_row += 1

            for row in df_summary[df_summary["type"] == "Channel"][cols].itertuples(index=False):
                name, sheet, cst, prf, roi, mth = row
                ws_summary.cell(row=current_row, column=1, value=name)
                link_cell = ws_summary.cell(row=current_row, column=2, value=sheet)
                # hyperlink to sheet top-left
                link_cell.hyperlink = f"#'{sheet}'!A1"
                link_cell.font = Font(color="0563C1", underline="single")
                ws_summary.cell(row=current_row, column=3, value=cst)
                ws_summary.cell(row=current_row, column=4, value=prf)
                ws_summary.cell(row=current_row, column=5, value=roi)
                ws_summary.cell(row=current_row, column=6, value=mth)
                current_row += 1

            current_row += 2  # spacer

        # Write UIDs section (if any)
        if (df_summary["type"] == "Uid").any():
            ws_summary.cell(row=current_row, column=1, value="UIDs").font = Font(bold=True, size=12)
            current_row += 1
            cols = ["name", "sheet", "cost_at_mroi1", "profit_at_mroi1", "roi_at_point", "method"]
            headers = ["UID", "Sheet", "Cost@MROI=1", "Profit@MROI=1", "ROI@Point", "Method"]
            for j, h in enumerate(headers, start=1):
                cell = ws_summary.cell(row=current_row, column=j, value=h)
                cell.font = Font(bold=True)
            current_row += 1

            for row in df_summary[df_summary["type"] == "Uid"][cols].itertuples(index=False):
                name, sheet, cst, prf, roi, mth = row
                ws_summary.cell(row=current_row, column=1, value=name)
                link_cell = ws_summary.cell(row=current_row, column=2, value=sheet)
                link_cell.hyperlink = f"#'{sheet}'!A1"
                link_cell.font = Font(color="0563C1", underline="single")
                ws_summary.cell(row=current_row, column=3, value=cst)
                ws_summary.cell(row=current_row, column=4, value=prf)
                ws_summary.cell(row=current_row, column=5, value=roi)
                ws_summary.cell(row=current_row, column=6, value=mth)
                current_row += 1

        # Autosize-ish a few columns
        for col_idx in range(1, 7):
            ws_summary.column_dimensions[get_column_letter(col_idx)].width = [24, 24, 16, 18, 12, 16][col_idx-1]
        ws_summary.freeze_panes = "A3"

    # Export converted data to CSV
    out_csv = INPUT_DIR / f"{Path(INPUT_FILE).stem}_converted.csv"
    df.to_csv(out_csv, index=False, encoding='utf-8')
    
    print(f"Done. Excel created at: {out_xlsx.resolve()}")
    print(f"CSV created at: {out_csv.resolve()}")

if __name__ == "__main__":
    main()
