"""BCMAP signature heatmap: Breakpoint-coordinate heatmap and six-region
summary for one junction signature across replicates.

Input: BCMAP_signature_splitter workbooks of one signature group, from
replicates of the same experiment.

Normalization: each replicate is divided by its total breakpoint reads of
all three groups, so values are fractions of all breakpoint reads, not
of the selected signature.

Regions:
    C        : -1 <= x <= 1 and -1 <= y <= 1
    UR_0to10 : 0 <= x <= 10 and 0 <= y <= 10, excluding C
    UR_outer : x >= 0 and y >= 0, excluding C and UR_0to10
    UL       : x < 0 and y >= 0, excluding C
    LR       : x >= 0 and y < 0, excluding C
    LL       : x < 0 and y < 0, excluding C

Output: <name>.xlsx, <name>.png and <name>.svg

Requirements:
    pip install pandas numpy matplotlib openpyxl
"""

import os
import re
import traceback
import tkinter as tk
from tkinter import filedialog, messagebox


# =========================
# GUI
# =========================
class BreakpointGUI(tk.Tk):
    def __init__(self):
        super().__init__()

        self.title("Signature Heatmap (Original Breakpoint Total)")
        self.geometry("700x520")
        self.resizable(False, False)

        self.files = []

        tk.Label(self, text="Input Excel files", font=("Arial", 12, "bold")).pack(pady=5)
        tk.Button(self, text="Select Files (Add)", command=self.add_files).pack(pady=5)

        self.file_list = tk.Listbox(self, width=90, height=10)
        self.file_list.pack(pady=5)

        tk.Label(self, text="Output file name (no extension)", font=("Arial", 12, "bold")).pack(pady=10)
        self.out_entry = tk.Entry(self, width=40, font=("Arial", 11))
        self.out_entry.insert(0, "BP6R_")
        self.out_entry.pack()

        self.status = tk.StringVar()
        self.status.set("Idle")
        tk.Label(self, textvariable=self.status, fg="blue").pack(pady=10)

        btn_frame = tk.Frame(self)
        btn_frame.pack(pady=15)
        tk.Button(btn_frame, text="Start Analysis", width=15, command=self.run).grid(row=0, column=0, padx=10)
        tk.Button(btn_frame, text="Cancel", width=15, command=self.destroy).grid(row=0, column=1, padx=10)

    def add_files(self):
        paths = filedialog.askopenfilenames(
            title="Select Excel Files",
            filetypes=[("Excel files", "*.xlsx *.xlsm")]
        )
        for p in paths:
            if p not in self.files:
                self.files.append(p)
                self.file_list.insert(tk.END, p)

    def set_status(self, text):
        self.status.set(text)
        self.update_idletasks()

    def run(self):
        if not self.files:
            messagebox.showerror("Error", "No input files selected")
            return

        out_name = self.out_entry.get().strip()
        if not out_name:
            messagebox.showerror("Error", "Please enter an output file name")
            return

        save_dir = filedialog.askdirectory(title="Select output folder")
        if not save_dir:
            return

        try:
            self.set_status("Analyzing...")
            out_xlsx, out_png, out_svg = analyze_and_plot(self.files, save_dir, out_name)
            self.set_status("Done")
            messagebox.showinfo(
                "Complete",
                f"Analysis completed successfully.\n\n"
                f"Excel:\n{out_xlsx}\n\n"
                f"PNG:\n{out_png}\n\n"
                f"SVG:\n{out_svg}"
            )
        except Exception:
            self.set_status("Error")
            messagebox.showerror("Error", traceback.format_exc())


# =========================
# Analysis and plotting
# =========================
def analyze_and_plot(files, save_dir, out_basename):
    import numpy as np
    import pandas as pd
    import matplotlib as mpl
    import matplotlib.pyplot as plt
    from matplotlib.colors import LinearSegmentedColormap, PowerNorm
    from matplotlib.patches import Rectangle

    # =========================
    # Settings for editing in Illustrator
    # =========================
    # Keep text as text in the SVG instead of outlining it
    mpl.rcParams["svg.fonttype"] = "none"

    # Use Arial as the font
    mpl.rcParams["font.family"] = "Arial"

    # Keeps text editable if PDF/EPS export is added later
    mpl.rcParams["pdf.fonttype"] = 42
    mpl.rcParams["ps.fonttype"] = 42

    X_MIN, X_MAX = -10, 40
    Y_MIN, Y_MAX = -10, 40

    XS = [-11] + list(range(X_MIN, X_MAX + 1)) + [41]
    YS = [41] + list(range(Y_MAX, Y_MIN - 1, -1)) + [-11]

    # =========================
    # SunsetColors
    # =========================
    sunsetcolors = LinearSegmentedColormap.from_list(
        "sunsetcolors",
        [
            (1.00, 1.00, 1.00),   # white
            (1.00, 0.97, 0.85),   # light yellow
            (1.00, 0.85, 0.40),   # yellow
            (1.00, 0.65, 0.20),   # orange
            (0.85, 0.25, 0.20),   # red
            (0.55, 0.20, 0.55),   # purple
            (0.25, 0.00, 0.25),   # dark purple
            (0.00, 0.00, 0.00),   # black
        ],
        N=256
    )

    # =========================
    # Nonlinear normalization
    # midpoint 0.075 -> gamma=0.5, vmax=0.3
    # =========================
    norm = PowerNorm(
        gamma=0.5,
        vmin=0.0,
        vmax=0.3,
        clip=True
    )

    def bin_int(v):
        v = int(float(v))
        if v < X_MIN:
            return -11
        if v > X_MAX:
            return 41
        return v

    def extract_last_number(path):
        nums = re.findall(r"(\d+)", os.path.basename(path))
        return nums[-1] if nums else "data"

    out_xlsx = os.path.join(save_dir, f"{out_basename}.xlsx")
    out_png = os.path.join(save_dir, f"{out_basename}.png")
    out_svg = os.path.join(save_dir, f"{out_basename}.svg")

    ratio_tables = []
    tags = []
    used_tags = set()

    inputs = []
    signature = None
    records = []
    for path in files:
        with pd.ExcelFile(path) as workbook:
            if "Normalization" not in workbook.sheet_names:
                raise ValueError(f"{path}: regenerate this workbook with BCMAP_signature_splitter.py")
            meta = workbook.parse("Normalization")
            if len(meta) != 1:
                raise ValueError(f"{path}: expected one Normalization row")
            row = meta.iloc[0]
            group = row["signature"]
            if signature is not None and group != signature:
                raise ValueError("Select replicates of a single signature.")
            signature = group
            denominator = row["original_breakpoint_reads"]
            data = workbook.parse("Breakpoint_Dist")
            count = data["total"].sum()
            if (not np.isfinite(denominator) or denominator < 0 or denominator < count
                    or count != row["signature_breakpoint_reads"]):
                raise ValueError(f"{path}: inconsistent breakpoint counts")
            records.append({"file": os.path.basename(path), "signature": group,
                            "signature_breakpoint_reads": count, "original_breakpoint_reads": denominator,
                            "included_in_mean": denominator > 0})
            if denominator > 0:
                inputs.append((path, data, denominator))
    if not inputs:
        raise ValueError("No replicate has a positive original breakpoint read total.")

    # ---------- Excel output ----------
    with pd.ExcelWriter(out_xlsx, engine="openpyxl") as writer:
        # Process each file
        pd.DataFrame(records).to_excel(writer, sheet_name="Normalization", index=False)
        for f, df, denominator in inputs:
            abs_table = pd.DataFrame(0, index=YS, columns=XS)

            for _, r in df.iterrows():
                abs_table.loc[bin_int(r["y"]), bin_int(r["x"])] += float(r["total"])

            total = abs_table.values.sum()
            ratio = abs_table / denominator

            # Ensure sheet names stay unique even if multiple files share
            # the same trailing number in their filename (or none at all,
            # which would otherwise collide on the "data" fallback tag).
            tag = extract_last_number(f)
            base_tag = tag
            suffix = 2
            while tag in used_tags:
                tag = f"{base_tag}_{suffix}"
                suffix += 1
            used_tags.add(tag)
            tags.append(tag)
            ratio_tables.append(ratio)

            # Absolute-count and ratio tabs for each file
            abs_table.to_excel(writer, sheet_name=tag, startrow=1)
            writer.sheets[tag]["A1"] = total
            ratio.to_excel(writer, sheet_name=f"{tag}_ratio", startrow=1)

        # summary (averaged ratio)
        summary = sum(ratio_tables) / len(ratio_tables)
        summary.to_excel(writer, sheet_name="summary", startrow=1)

        # =========================
        # region tab
        # Derived from each file's ratio table ("<tag>_ratio")
        # Shows per-file values by region, plus Mean/SD
        # =========================
        REGION_NAMES = ["C", "UR_0to10", "UR_outer", "UL", "LR", "LL"]

        def compute_regions_from_ratio(ratio_df):
            # ratio_df: index=YS(y), columns=XS(x)
            vals = {k: 0.0 for k in REGION_NAMES}

            for y in YS:
                for x in XS:
                    v = float(ratio_df.loc[y, x])
                    in_C = (-1 <= x <= 1) and (-1 <= y <= 1)

                    if in_C:
                        vals["C"] += v
                    elif 0 <= x <= 10 and 0 <= y <= 10:
                        vals["UR_0to10"] += v
                    else:
                        if (x >= 0) and (y >= 0):
                            vals["UR_outer"] += v
                        elif (x < 0) and (y >= 0):
                            vals["UL"] += v
                        elif (x >= 0) and (y < 0):
                            vals["LR"] += v
                        else:
                            vals["LL"] += v

            return vals

        # Collect region values for each file
        per_file_region = {
            tag: compute_regions_from_ratio(ratio_tables[i])
            for i, tag in enumerate(tags)
        }

        # region_df: rows = Region, columns = each file + Mean + SD
        region_rows = []
        for rname in REGION_NAMES:
            row = {"Region": f"Region {rname}"}
            values = []

            for tag in tags:
                val = float(per_file_region[tag][rname])
                row[tag] = val
                values.append(val)

            # Mean and SD (sample SD with ddof=1; SD=0 if only one file)
            row["Mean"] = float(np.mean(values)) if len(values) > 0 else 0.0
            row["SD"] = float(np.std(values, ddof=1)) if len(values) > 1 else 0.0

            region_rows.append(row)

        region_df = pd.DataFrame(region_rows)

        # For reference: sum check (per file & Mean)
        check_row = {"Region": "Sum(check)"}
        for tag in tags:
            check_row[tag] = float(sum(per_file_region[tag].values()))
        check_row["Mean"] = float(np.mean([check_row[tag] for tag in tags])) if len(tags) else 0.0
        check_row["SD"] = ""

        region_df = pd.concat([region_df, pd.DataFrame([check_row])], ignore_index=True)
        region_df.to_excel(writer, sheet_name="region", index=False)
        for cells in writer.sheets["region"].iter_rows(min_row=2, min_col=2):
            for cell in cells:
                cell.number_format = "0.0%"

    # ---------- Heatmap ----------
    plot_data = summary.loc[YS, XS].values

    # Fixed layout: keeps the heatmap itself from shrinking even if
    # font sizes increase
    fig = plt.figure(figsize=(8, 8))

    # [left, bottom, width, height]: fractions of the full figure
    # Keep the heatmap itself square
    # Give cax the same bottom/height as ax so the colorbar height
    # matches the heatmap
    # Shift the heatmap + colorbar as a unit toward the left
    # Keep the gap between them, and leave enough margin on the right
    # so the colorbar tick labels are not cut off
    heatmap_left = 0.12
    heatmap_bottom = 0.18
    heatmap_size = 0.68

    cbar_gap = 0.03
    cbar_left = heatmap_left + heatmap_size + cbar_gap
    cbar_width = 0.035

    ax = fig.add_axes([heatmap_left, heatmap_bottom, heatmap_size, heatmap_size])
    cax = fig.add_axes([cbar_left, heatmap_bottom, cbar_width, heatmap_size])

    im = ax.imshow(plot_data, cmap=sunsetcolors, norm=norm, origin="upper")

    ticks = [-10, 0, 10, 20, 30, 40]
    ax.set_xticks([XS.index(v) for v in ticks])
    ax.set_yticks([YS.index(v) for v in ticks])

    # Tick label font size is 24 pt
    ax.set_xticklabels(ticks, fontsize=24)
    ax.set_yticklabels(ticks, fontsize=24)

    ax.tick_params(length=15, width=1.5)
    for s in ax.spines.values():
        s.set_linewidth(3)

    # x=0 / y=0 (solid line + fine dashed line)
    zx = XS.index(0)
    zy = YS.index(0)
    ax.axvline(zx - 0.5, color="black", linewidth=1.5)
    ax.axvline(zx + 0.5, color="black", linewidth=1.5, linestyle=(0, (2, 2)))
    ax.axhline(zy + 0.5, color="black", linewidth=1.5)
    ax.axhline(zy - 0.5, color="black", linewidth=1.5, linestyle=(0, (2, 2)))

    # -11/-10 and 40/41 boundaries
    ax.axvline(XS.index(-11) + 0.5, color="black", linewidth=1)
    ax.axvline(XS.index(41) - 0.5, color="black", linewidth=1)
    ax.axhline(YS.index(41) + 0.5, color="black", linewidth=1)
    ax.axhline(YS.index(-11) - 0.5, color="black", linewidth=1)

    # Blue box (-1 <= x,y <= 1)
    x1 = XS.index(-1)
    x2 = XS.index(1)
    y1 = YS.index(1)
    y2 = YS.index(-1)
    ax.add_patch(Rectangle(
        (x1 - 0.5, y1 - 0.5),
        x2 - x1 + 1,
        y2 - y1 + 1,
        fill=False,
        edgecolor="blue",
        linewidth=2
    ))

    # Follow the outer edges of the included cells, leaving the blue center intact.
    left, right = XS.index(0) - 0.5, XS.index(10) + 0.5
    top, bottom = YS.index(10) - 0.5, YS.index(0) + 0.5
    notch_x, notch_y = XS.index(1) + 0.5, YS.index(1) - 0.5
    ax.plot([left, right, right, notch_x, notch_x, left, left],
            [top, top, bottom, bottom, notch_y, notch_y, top],
            color="teal", linewidth=1.5, zorder=2)

    # Colorbar: the underlying values stay as ratios, but the tick
    # labels shown are those values multiplied by 100
    cbar = plt.colorbar(im, cax=cax)
    cbar.set_ticks([0.3, 0.25, 0.2, 0.15, 0.1, 0.05, 0.01, 0.0])
    cbar.set_ticklabels(["≥30", "25", "20", "15", "10", "5", "1", "0"])
    cbar.ax.tick_params(labelsize=24, length=15, width=1.5)

    # Save both PNG and SVG
    plt.savefig(out_png, dpi=300, bbox_inches="tight", pad_inches=0.05)
    plt.savefig(out_svg, format="svg", bbox_inches="tight", pad_inches=0.05)

    plt.close()

    return out_xlsx, out_png, out_svg


if __name__ == "__main__":
    app = BreakpointGUI()
    app.mainloop()
