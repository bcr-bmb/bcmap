"""
BCMAP signature splitter: A variant of BCMAP that analyzes original
CrispRVariants workbooks and generates separate output files for three
junction-signature categories. Each Normalization sheet retains the
sample's total read count across all breakpoint-coordinate bins before
splitting. Process together only inputs with the same offset (k), defined
as the number of base pairs between the two damage sites.

Microhomology search: This version of BCMAP tolerates a limited
number of internal mismatches (see search_mh_logic). This differs from
BCMAP_strict, which requires a fully exact, mismatch-free match and
stops extension at the first mismatch (see search_mh_strict in that
file). The two versions are not interchangeable: the same input can
yield a different microhomology length and signature classification
depending on which version processes it.

Input: An Excel file (the post-analysis output from CrispRVariants)
with a single sheet, with the following layout:
    - Cell D2          : reference sequence
    - Column A (row 3+): CIGAR string, e.g. "-2422:1D,-2302:3I,-2302:2304N"
                          N = large deletion, I = insertion,
                          D = small deletion
    - Column B (row 3+): read count for that CIGAR/sequence combination
    - Column D (row 3+): observed read sequence

Output: Three workbooks per input:
    BJ_1bp_<input>.xlsx    : blunt joining / 1-bp overlap
    MH_<input>.xlsx        : >=2-bp MH without mismatches and
                             >=3-bp MH with mismatches
    Insertion_<input>.xlsx : junction insertion
Error, Atypical and Other entries are not included. The Normalization
sheet holds the breakpoint read total of all three groups, used by
BCMAP_signature_heatmap. Input files must have distinct base names.
Each Breakpoint_Dist sheet contains x, y and total for that group. A
header-only sheet indicates no mapped reads; include that workbook in the
heatmap as long as its original_breakpoint_reads is positive.
Insertion has no MH-length distribution.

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

def search_mh_logic(target_seq, query_seq):
    """
    This function performs mismatch-tolerant microhomology (MH) search.
    It was inspired by structural studies of DNA polymerase theta
    (Pol theta) and its microhomology selection preferences.

    Basis for the window size (5 bases) and mismatch handling:
      - Zahn et al., Nat Struct Mol Biol (2015), doi:10.1038/nsmb.2993
        Pol theta contacts the primer-strand phosphate backbone
        across the first ~5 nt from the 3' terminus (n-1 to n-5),
        supporting a short window adjacent to the junction.
      - Li et al., Nat Commun (2025), doi:10.1038/s41467-025-61258-3
        This study defined coordinates P1-P6, numbered from the 3' end
        toward the 5' direction. High-throughput sequencing of a large
        oligonucleotide pool showed that match frequency declined
        progressively from P1 to P5 (approximately 0.93, 0.83, 0.66,
        0.55, and 0.5). A match closer to P1 carried greater weight,
        indicating that this is the position Pol theta relies on most
        strongly when selecting a microhomology. P6 was excluded from
        the per-position frequency analysis because it was fixed as G
        in the library, so match frequencies were reported only for
        P1-P5. This function therefore uses a 5-character window
        corresponding to P1-P5.

    Match-density threshold:
      Li et al. also reported that combinations in which P1 matched,
      along with at least two of the remaining four positions, were
      selected significantly more often than expected by chance -
      corresponding to 3 or more matches out of 5 (a ratio of
      3/5 = 0.6). This function, however, does not require P1
      specifically to match; any case with 3 or more matches out of 5
      is treated as a genuine MH signal (this corresponds to the
      m_count check).

    Why XMMXX / MXMXX are treated as special cases:
      Among all patterns with exactly 2 matches out of 5, only MMXXX,
      MXMXX, and XMMXX have matches confined to the first 3
      (highest-weight, terminus-proximal) positions. In these cases,
      the match rate within just those 3 positions is 2/3 (~0.67) -
      which exceeds the 0.6 threshold, even though the match rate
      across the full 5-character window (2/5) does not.
      Note that MMXXX requires no special handling: it is correctly
      captured (length 2, no mismatches) by the fallback logic that
      strictly extends the match up to the first mismatch.
    """
    limit = min(len(target_seq), len(query_seq))
    if limit < 5: return "", 0
    pattern = "".join(["M" if target_seq[i] == query_seq[i] else "X" for i in range(5)])
    m_count = pattern.count("M")
    res_seq = ""; res_len = 0
    if m_count >= 3:
        temp_list = []
        for i in range(limit):
            is_match = (target_seq[i] == query_seq[i])
            char = query_seq[i].upper() if is_match else query_seq[i].lower()
            temp_list.append(char)
            if i >= 5 and not is_match: break
        last_m_idx = -1
        for i, c in enumerate(temp_list):
            if c.isupper(): last_m_idx = i
        if last_m_idx != -1:
            res_seq = "".join(temp_list[:last_m_idx + 1]); res_len = len(res_seq)
    else:
        if pattern == "XXXXX": res_seq, res_len = "", 0
        elif pattern in ["XMMXX", "MXMXX"]:
            res_seq = "".join([query_seq[i].upper() if pattern[i]=="M" else query_seq[i].lower() for i in range(3)])
            res_len = 3
        else:
            temp_list = []; last_m_idx = -1
            for i in range(limit):
                if target_seq[i] == query_seq[i]:
                    temp_list.append(query_seq[i].upper()); last_m_idx = i
                else: break
            if last_m_idx != -1:
                res_seq = "".join(temp_list[:last_m_idx + 1]); res_len = len(res_seq)
    return res_seq, res_len

def complement_seq(seq):
    """A<->T, G<->C transformation"""
    tab = str.maketrans("ATGCatgc", "TACGtacg")
    return seq.translate(tab)


BJ = 'Blunt joining / 1-bp overlap'
MH = 'Microhomology'
INS = 'Insertion'
SIGNATURE_GROUPS = {
    'BJ/1-bpj': BJ,
    '>=2-bpj w/o M': MH,
    '>=3-bpj w M': MH,
    'Junction Insertion': INS,
}


def write_distribution(writer, sheet, rows, keys):
    counts = rows.groupby(keys, observed=False)['total'].sum().reset_index()
    counts.to_excel(writer, sheet_name=sheet, index=False)


def process_file(f_path, k_val, strand, save_dir):
    """Analyze one input and return its three signature workbook paths."""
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
            'x': None, 'y': None, 'mh_len': 0,
            'mh_seq': '', 'mh3p_seq': '', 'mh5p_seq': '',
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
                'mh3p_seq': '-', 'mh5p_seq': '-', 'MH_on_Gene (5-3)': '-',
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
        mh5_s, mh5_l = search_mh_logic(n_s, s5p)
        mh3_s_raw, mh3_l = search_mh_logic(n_s[::-1], s3p[::-1])
        mh3_s = mh3_s_raw[::-1]

        mh_l = mh5_l + mh3_l
        mh_s = mh3_s + mh5_s

        # Convert the microhomology sequence to the gene's sense-strand,
        # 5'->3' orientation for display
        if strand == "sense":
            mh_on_gene = mh_s[::-1]
        else:
            mh_on_gene = complement_seq(mh_s)

        # Classify the junction signature by microhomology length and mismatch content
        if mh_l <= 1: sig = "BJ/1-bpj"
        elif mh_l >= 2 and (not mh_s or mh_s.isupper()): sig = ">=2-bpj w/o M"
        elif mh_l >= 3 and not mh_s.isupper(): sig = ">=3-bpj w M"
        else: sig = "Other"

        # Record the classification, sequences, and breakpoint coordinates for this row
        res.update({
            'sig': sig, 'mh_len': mh_l, 'mh_seq': mh_s,
            'mh3p_seq': mh3_s, 'mh5p_seq': mh5_s,
            'MH_on_Gene (5-3)': mh_on_gene,
            'n_len': m, 'Reason': 'Success',
            'x': ln + m - mh5_l, 'y': -ln - k_val - mh3_l
        })
        results.append(res)

    # Write one workbook per signature group
    res_df = pd.DataFrame(results)
    res_df["signature_group"] = res_df["sig"].map(SIGNATURE_GROUPS)
    stem = os.path.splitext(os.path.basename(f_path))[0]
    original_total = int(res_df.dropna(subset=['x', 'y'])['total'].sum())
    outputs = []
    for group, prefix in ((BJ, 'BJ_1bp'), (MH, 'MH'), (INS, 'Insertion')):
        details = res_df.loc[res_df['signature_group'].eq(group)].copy()
        mapped = details.dropna(subset=['x', 'y']).copy()
        path = os.path.join(save_dir, f'{prefix}_{stem}.xlsx')
        with pd.ExcelWriter(path, engine='xlsxwriter') as writer:
            if group == INS:
                details['mh_len'] = 'N/A'
            details.to_excel(writer, sheet_name='Details', index=False, freeze_panes=(1, 0))
            pd.DataFrame([{
                'signature': prefix,
                'original_breakpoint_reads': original_total,
                'signature_breakpoint_reads': int(mapped['total'].sum()),
            }]).to_excel(writer, sheet_name='Normalization', index=False)
            write_distribution(writer, 'Signature_Dist', details, ['sig'])
            write_distribution(writer, 'Breakpoint_Dist', mapped, ['x', 'y'])
            mapped['cat'] = pd.cut(
                mapped['n_len'], bins=[0, 2250, *range(2260, 2461, 10), float('inf')],
                labels=['<=2250', *[f'{i-9}-{i}' for i in range(2260, 2461, 10)], '>=2461'],
                include_lowest=True,
            )
            write_distribution(writer, 'Deletion_Length_Dist', mapped, ['cat'])
            if group != INS:
                details['cat'] = pd.cut(
                    details['mh_len'], bins=[*range(-1, 10), float('inf')],
                    labels=[*map(str, range(10)), '>=10'],
                )
                write_distribution(writer, 'MH_Length_Dist', details, ['cat'])
        outputs.append(path)
    return outputs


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
        stems = [os.path.splitext(os.path.basename(path))[0].casefold() for path in f_paths]
        if len(set(stems)) != len(stems):
            raise ValueError("Inputs must have distinct base names to save to the same folder.")
        done, failed = [], []
        for f_path in f_paths:
            try:
                out_p = process_file(f_path, k_val, strand, save_dir)
                done.extend(out_p)
            except Exception as e:
                failed.append(f"{os.path.basename(f_path)}: {e}")

        # Report the outcome to the user
        summary = f"{len(done)} signature workbook(s) written."
        if failed:
            summary += "\n\nFailed:\n" + "\n".join(failed)
            messagebox.showwarning("Completed with errors", summary)
        else:
            messagebox.showinfo("Complete", summary)
    except Exception as e: messagebox.showerror("Error", f"Detail: {str(e)}")

if __name__ == "__main__": main()
