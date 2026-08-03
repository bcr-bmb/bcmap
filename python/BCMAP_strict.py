"""
BCMAP_strict: A pipeline that classifies the junction signatures of
large deletion joints arising from two spatially separated DNA damage
sites. Classification is based on microhomology length and the
presence or absence of insertions, using amplicon-sequencing CIGAR
data. It supports batch processing of multiple input files that share
the same offset value (k), defined as the number of base pairs between
two damage sites.

Microhomology search: This version (BCMAP_strict) requires a fully
exact, mismatch-free match when extending the microhomology region
outward from the breakpoint (see search_mh_strict). A single mismatch
immediately stops the extension. This differs from BCMAP,
which tolerates a limited number of internal mismatches while
extending the match (see search_mh_logic in that file). Use this
version alongside BCMAP to check the robustness of the
analysis: when the two versions show the same overall trend, the
results are not highly sensitive to whether internal mismatches are
tolerated during microhomology extension.

Input: An Excel file (the post-analysis output from CrispRVariants)
with a single sheet, with the following layout:
    - Cell D2          : reference sequence
    - Column A (row 3+): CIGAR string, e.g. "-2422:1D,-2302:3I,-2302:2304N"
                          N = large deletion, I = insertion,
                          D = small deletion
    - Column B (row 3+): read count for that CIGAR/sequence combination
    - Column D (row 3+): observed read sequence

Output: One "<input filename>_Strict_Analyzed.xlsx" file per input
file, containing the following sheets:
    - Debug_All_Leads     : per-row classification detail
    - Signature_Dist      : read count totals by junction signature
    - Breakpoint_Dist     : read count totals by breakpoint coordinates
                            (x, y)
    - MH_Length_Dist      : read count totals by microhomology length
    - Deletion_Length_Dist: read count totals by deletion length

Note: To summarize the results from all output files into a single
file, use the accompanying BCMAP_strict_summary_macro.xlsm.

Requirements:
    pip install pandas openpyxl xlsxwriter
"""

import pandas as pd
import openpyxl
import tkinter as tk
from tkinter import filedialog, simpledialog, messagebox
import os
import re

def parse_cigar_complex(cigar_str):
    try:
        s = str(cigar_str).strip()
        events = s.split(',')
        n_list, i_list, d_list = [], [], []
        for e in events:
            match = re.search(r'(-?\d+):(\d+)([NID])', e.strip())
            if match:
                pos, size, flag = int(match.group(1)), int(match.group(2)), match.group(3)
                if flag == 'N': n_list.append((pos, size))
                elif flag == 'I': i_list.append((pos, size))
                elif flag == 'D': d_list.append((pos, size))
        return n_list, i_list, d_list
    except Exception: return [], [], []

def search_mh_strict(target_seq, query_seq):
    """
    Performs strict microhomology search.
    Returns the matching sequence and its length from the start without allowing mismatches.
    """
    limit = min(len(target_seq), len(query_seq))
    match_len = 0
    for i in range(limit):
        if target_seq[i] == query_seq[i]:
            match_len += 1
        else:
            break
    res_seq = query_seq[:match_len]
    return res_seq, match_len

def complement_seq(seq):
    """A<->T, G<->C transformation"""
    tab = str.maketrans("ATGCatgc", "TACGtacg")
    return seq.translate(tab)


def process_file(f_path, k_val, strand, save_dir):
    """Run the full junction-signature analysis for a single Excel file and
    write '<name>_Strict_Analyzed.xlsx' into save_dir. Returns the output path."""
    # Load the reference sequence (D2) and the per-row CIGAR/count/sequence data
    wb = openpyxl.load_workbook(f_path, data_only=True, read_only=True)
    ws = wb.active; raw_d2 = ws['D2'].value; wb.close()
    if raw_d2 is None or str(raw_d2).strip() == "":
        raise ValueError("No sequence found in cell D2.")
    orig_seq = str(raw_d2).upper().strip()

    df = pd.read_excel(f_path, usecols=[0, 1, 3], skiprows=2, header=None, engine='openpyxl')
    df.columns = ['cigar', 'total', 'seq']
    if df.empty:
        raise ValueError("No data rows found below row 3.")
    results = []; orig_rev = orig_seq[::-1]

    for idx, row in df.iterrows():
        res = {
            'Row': idx+3, 'CIGAR': str(row['cigar']), 'sig': 'Error', 'total': 0,
            'x': None, 'y': None, 'mh_len': 0, 'mh_seq': '',
            'MH_on_Gene (5-3)': '',
            'n_len': 0, 'Reason': ''
        }
        try:
            t = int(row['total']); res['total'] = t
            # Reads with count < 10 are excluded as likely PCR-error
            # artifacts. The threshold of 10 is an empirical cutoff,
            # not statistically derived.
            if t < 10: res['Reason'] = 'Count < 10'; results.append(res); continue
        except Exception: res['Reason'] = 'Total error'; results.append(res); continue

        # Parse the CIGAR string and skip rows without exactly one large deletion
        n_l, i_l, d_l = parse_cigar_complex(row['cigar'])
        if not n_l: res['sig']='Error'; res['Reason']='No N'; results.append(res); continue
        if len(n_l) > 1: res['sig']='Atypical'; res['Reason']='Multiple N-ops in CIGAR'; results.append(res); continue

        # Locate the large-deletion ('N') block within the observed sequence
        ln, m = n_l[0]
        seq_rev = str(row['seq']).upper().strip()[::-1]
        # The code below assumes that seq_rev contains exactly one
        # contiguous run of 'N' characters, and that this run of 'N'
        # characters marks the large deletion recorded in the CIGAR
        # string (Column A). This assumption is safe for the following
        # reason: CrispRVariants generates the CIGAR string and the
        # observed sequence (Column D) from the same read alignment.
        # When the CIGAR string contains exactly one N entry, the
        # large deletion is always written as one unbroken run of 'N'
        # characters in the observed sequence. When the large deletion
        # is interrupted by other bases (for example "NNNATGNNN"
        # instead of "NNNNNNNNN"), CrispRVariants records the large
        # deletion as two or more separate N entries in the CIGAR
        # string instead of one. The code above already excludes CIGAR
        # strings with more than one N entry (see "if len(n_l) > 1:",
        # which sets sig to 'Atypical'). Therefore, a CIGAR string with
        # exactly one N entry is guaranteed to correspond to one
        # unbroken run of 'N' characters in the observed sequence.
        n_idx = [i for i, c in enumerate(seq_rev) if c == 'N']
        if not n_idx: res['sig']='Error'; res['Reason']='No N in seq'; results.append(res); continue

        z_s, z_e = n_idx[0], n_idx[-1]

        # Classify as Junction Insertion if an insertion sits exactly at the deletion boundary
        if any(p == ln or p == ln + m for p, sz in i_l):
            # If the large-deletion 'N' block touches either edge of the
            # observed sequence, the read may not fully span the deletion,
            # so the CIGAR-reported deletion boundaries ('ln', 'm') cannot
            # be trusted as the true boundaries. Record n_len, x, and y as
            # None for these rows so they are excluded from
            # Deletion_Length_Dist and Breakpoint_Dist, while still being
            # counted normally in Signature_Dist.
            edge_touch = (z_s == 0 or z_e == len(seq_rev) - 1)
            res.update({
                'sig': 'Junction Insertion', 'mh_len': 0, 'mh_seq': '-',
                'MH_on_Gene (5-3)': '-',
                'n_len': None if edge_touch else m, 'Reason': 'Success',
                'x': None if edge_touch else ln + m,
                'y': None if edge_touch else -ln - k_val
            })
            results.append(res); continue

        if z_s == 0 or z_e == len(seq_rev)-1: res['sig']='Other'; res['Reason']='Ns at edge'; results.append(res); continue

        # If the observed sequence contains a stray 'N' that is not part
        # of the large deletion (for example, from a low-quality base
        # call inside an insertion that does not sit at the deletion
        # boundary), the span from the first 'N' to the last 'N' will be
        # longer than the deletion size 'm' reported by the CIGAR string.
        # Reject any row where the two do not match.
        if z_e - z_s + 1 != m: res['sig']='Other'; res['Reason']='N span does not match CIGAR deletion length'; results.append(res); continue

        # Map the deletion boundary from read coordinates to reference
        # coordinates, and extract the deleted region plus its flanking sequences
        a = sum(sz for p, sz in i_l if ln + m + 1 <= p <= ln + m + z_s)
        b = sum(sz for p, sz in d_l if ln + m + 1 <= p <= ln + m + z_s)
        u, v = z_s - a + b, z_e - a + b
        if u < 0 or v >= len(orig_rev): res['sig']='Other'; res['Reason']='Range error'; results.append(res); continue

        s3p, n_s, s5p = seq_rev[0:z_s], orig_rev[u:v+1], seq_rev[z_e+1:]
        if len(s3p) <= 4 or len(n_s) <= 4 or len(s5p) <= 4:
            res['sig']='Other'; res['Reason']='Short frag (<=4)'; results.append(res); continue

        # Search for microhomology on both sides of the deletion
        mh5_s, mh5_l = search_mh_strict(n_s, s5p)
        mh3_s_raw, mh3_l = search_mh_strict(n_s[::-1], s3p[::-1])
        mh3_s = mh3_s_raw[::-1]

        mh_l = mh5_l + mh3_l
        mh_s = mh3_s + mh5_s

        # Convert the microhomology sequence to the gene's sense-strand,
        # 5'->3' orientation for display
        if strand == "sense":
            mh_on_gene = mh_s[::-1]
        else:
            mh_on_gene = complement_seq(mh_s)

        # Classify the junction signature by microhomology length
        if mh_l == 0: sig = "BJ"
        elif mh_l == 1: sig = "1-bpj"
        elif mh_l <= 5: sig = f"{mh_l}-bpj"
        else: sig = ">5-bpj"

        # Record the classification, sequences, and breakpoint coordinates for this row
        res.update({
            'sig': sig, 'mh_len': mh_l, 'mh_seq': mh_s,
            'MH_on_Gene (5-3)': mh_on_gene,
            'n_len': m, 'Reason': 'Success',
            'x': ln + m - mh5_l, 'y': -ln - k_val - mh3_l
        })
        results.append(res)

    # Write per-row results and summary distributions to the output Excel file
    res_df = pd.DataFrame(results)
    out_name = os.path.splitext(os.path.basename(f_path))[0] + "_Strict_Analyzed.xlsx"
    out_p = os.path.join(save_dir, out_name)

    with pd.ExcelWriter(out_p, engine='xlsxwriter') as writer:
        res_df.to_excel(writer, sheet_name='Debug_All_Leads', index=False)  # per-row detail
        sig_order = ["BJ", "1-bpj", "2-bpj", "3-bpj", "4-bpj", "5-bpj", ">5-bpj", "Junction Insertion", "Atypical", "Other", "Error"]
        res_df.groupby('sig', observed=False)['total'].sum().reindex(sig_order).fillna(0).to_excel(writer, sheet_name='Signature_Dist')  # counts by signature
        valid = res_df.dropna(subset=['x']).copy()
        if not valid.empty:
            valid.groupby(['x', 'y'], observed=False)['total'].sum().reset_index().to_excel(writer, sheet_name='Breakpoint_Dist', index=False)  # counts by (x, y)
        mh_t = res_df[res_df['sig'].str.contains('bpj|BJ', na=False)].copy()
        if not mh_t.empty:
            mh_t.loc[:, 'cat'] = pd.cut(mh_t['mh_len'], bins=[-1,0,1,2,3,4,5,6,7,8,9,999], labels=["0","1","2","3","4","5","6","7","8","9",">=10"])
            mh_t.groupby('cat', observed=False)['total'].sum().to_excel(writer, sheet_name='MH_Length_Dist')  # counts by MH length
        if not valid.empty:
            # This study focuses on deletions in the 2306-2350 bp range,
            # so bins are set at 10-bp resolution across 2251-2460 bp;
            # everything below/above that span is lumped coarsely. These
            # bin edges reflect this study's deletion size range of
            # interest, not the amplicon design, and must be adjusted
            # for other deletion size ranges.
            n_bins = [0, 2250] + list(range(2260, 2461, 10)) + [999999]
            n_labels = ["<=2250"] + [f"{i-9}-{i}" for i in range(2260, 2461, 10)] + [">=2461"]
            valid.loc[:, 'cat'] = pd.cut(valid['n_len'], bins=n_bins, labels=n_labels, include_lowest=True)
            valid.groupby('cat', observed=False)['total'].sum().to_excel(writer, sheet_name='Deletion_Length_Dist')  # counts by deletion length

    return out_p


def main():
    root = tk.Tk(); root.withdraw()
    try:
        # Prompt for input Excel file(s)
        f_paths = filedialog.askopenfilenames(title="Select Excel File(s)", filetypes=[("Excel", "*.xlsx")])
        if not f_paths: return

        # Prompt for the offset value (k)
        k_val = simpledialog.askinteger("Input", "Enter offset value (k) - applied to all selected files:", minvalue=0)
        if k_val is None: return

        # Prompt for reference strand orientation (sense/anti)
        strand = simpledialog.askstring("Input", "Ref seq: sense or anti? (applied to all selected files)", initialvalue="sense")
        if strand not in ["sense", "anti"]:
            messagebox.showwarning("Warning", "Please enter 'sense' or 'anti'. Processing cancelled.")
            return

        # Prompt for the output folder
        save_dir = filedialog.askdirectory(title="Select output folder")
        if not save_dir: return

        # Process each selected file and collect successes/failures
        done, failed = [], []
        for f_path in f_paths:
            try:
                out_p = process_file(f_path, k_val, strand, save_dir)
                done.append(out_p)
            except Exception as e:
                failed.append(f"{os.path.basename(f_path)}: {e}")

        # Report the outcome to the user
        summary = f"{len(done)} file(s) analyzed successfully."
        if failed:
            summary += "\n\nFailed:\n" + "\n".join(failed)
            messagebox.showwarning("Completed with errors", summary)
        else:
            messagebox.showinfo("Complete", summary)
    except Exception as e: messagebox.showerror("Error", f"Detail: {str(e)}")

if __name__ == "__main__": main()
