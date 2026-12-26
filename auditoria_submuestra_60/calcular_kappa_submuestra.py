"""Compute inter-rater agreement between blinded human audit (60 x 44) and assisted CLAIM 2024 ratings.

Usage:
    python calcular_kappa_submuestra.py
"""

from collections import Counter
import csv
from pathlib import Path
import openpyxl

SCRIPT_DIR = Path(__file__).resolve().parent
XLSX_PATH = SCRIPT_DIR / "Plantilla_Auditoria_Ciega_CLAIM_60.xlsx"
CLAIM_CSV = SCRIPT_DIR.parent / "data" / "CLAIM_609_item_ratings.csv"

OUT_SUMMARY = SCRIPT_DIR / "resultados_kappa_submuestra_60.csv"
OUT_DIFFS = SCRIPT_DIR / "discrepancias_submuestra_60.csv"

VALID_5 = ["Yes", "Partial", "Not reported", "Not applicable", "Unclear"]
ORDINAL_MAP = {"Not reported": 0, "Partial": 1, "Yes": 2}


def cohen_kappa_unweighted(pairs, categories):
    n = len(pairs)
    if n == 0:
        return None
    po = sum(1 for a, b in pairs if a == b) / n
    ca = Counter(a for a, _ in pairs)
    cb = Counter(b for _, b in pairs)
    pe = sum((ca[c] / n) * (cb[c] / n) for c in categories)
    if abs(1.0 - pe) < 1e-12:
        return 1.0 if abs(po - 1.0) < 1e-12 else 0.0
    return (po - pe) / (1.0 - pe)


def cohen_kappa_linear_weighted(pairs_num, k=3):
    n = len(pairs_num)
    if n == 0:
        return None
    obs = [[0] * k for _ in range(k)]
    row_sum = [0] * k
    col_sum = [0] * k
    for a, b in pairs_num:
        obs[a][b] += 1
        row_sum[a] += 1
        col_sum[b] += 1
    po_w = 0.0
    pe_w = 0.0
    for i in range(k):
        for j in range(k):
            w = 1.0 - abs(i - j) / (k - 1)
            po_w += w * (obs[i][j] / n)
            pe_w += w * ((row_sum[i] / n) * (col_sum[j] / n))
    if abs(1.0 - pe_w) < 1e-12:
        return 1.0 if abs(po_w - 1.0) < 1e-12 else 0.0
    return (po_w - pe_w) / (1.0 - pe_w)


def main():
    if not XLSX_PATH.exists():
        raise FileNotFoundError(f"Workbook not found: {XLSX_PATH}")
    if not CLAIM_CSV.exists():
        raise FileNotFoundError(f"Reference CLAIM CSV not found: {CLAIM_CSV}")

    # Load reference assisted CLAIM ratings
    ref = {}
    with open(CLAIM_CSV, encoding="utf-8-sig") as f:
        for row in csv.DictReader(f):
            sid = row["Study ID"].strip()
            item = int(row["Item"].strip())
            ref[(sid, item)] = (row["Rating"].strip(), row["Topic"].strip(), row["Page or section"].strip())

    # Load blinded human ratings from sheet Evaluacion_Ciega_60x44
    wb = openpyxl.load_workbook(XLSX_PATH, data_only=True)
    ws = wb["Evaluacion_Ciega_60x44"]

    all_pairs = []
    applicable_pairs = []
    ordinal_pairs = []
    na_unclear_pairs = []
    per_item = {i: [] for i in range(1, 45)}
    diffs = []
    missing = 0

    for r_idx in range(3, ws.max_row + 1):
        sid = ws.cell(r_idx, 1).value
        if not sid:
            continue
        sid = str(sid).strip()
        for item_num in range(1, 45):
            human_raw = ws.cell(r_idx, 4 + item_num).value
            if human_raw is None or str(human_raw).strip() == "":
                missing += 1
                continue
            human = str(human_raw).strip()
            if human not in VALID_5:
                raise ValueError(f"Invalid rating {human!r} at {sid} Item {item_num}")
            assisted, topic, locator = ref[(sid, item_num)]
            pair = (human, assisted)
            all_pairs.append(pair)
            per_item[item_num].append(pair)
            if human != "Not applicable" and assisted != "Not applicable":
                applicable_pairs.append(pair)
            if human in ORDINAL_MAP and assisted in ORDINAL_MAP:
                ordinal_pairs.append((ORDINAL_MAP[human], ORDINAL_MAP[assisted]))
            if human in ("Not applicable", "Unclear") or assisted in ("Not applicable", "Unclear"):
                na_unclear_pairs.append(pair)
            if human != assisted:
                diffs.append({
                    "Study ID": sid,
                    "Item": item_num,
                    "Topic": topic,
                    "Human_Blind_Rating": human,
                    "Assisted_CLAIM_Rating": assisted,
                    "Assisted_Locator": locator,
                })

    n = len(all_pairs)
    print(f"Rated pairs loaded: {n} (missing blank cells: {missing})")
    if n == 0:
        print("No completed ratings found yet in Evaluacion_Ciega_60x44. Fill the sheet and re-run.")
        return

    exact_all = 100.0 * sum(1 for a, b in all_pairs if a == b) / n
    kappa_unw = cohen_kappa_unweighted(all_pairs, VALID_5)

    n_app = len(applicable_pairs)
    exact_app = 100.0 * sum(1 for a, b in applicable_pairs if a == b) / n_app if n_app else 0.0

    n_ord = len(ordinal_pairs)
    kappa_lin = cohen_kappa_linear_weighted(ordinal_pairs, k=3) if n_ord else None

    n_na = len(na_unclear_pairs)
    exact_na = 100.0 * sum(1 for a, b in na_unclear_pairs if a == b) / n_na if n_na else 0.0

    print(f"\n=== OVERALL AGREEMENT (n={n} study-item pairs) ===")
    print(f"Exact agreement (all 5 categories):        {exact_all:.2f}%")
    print(f"Exact agreement (applicable, n={n_app}):    {exact_app:.2f}%")
    print(f"Exact agreement (NA/Unclear, n={n_na}):     {exact_na:.2f}%")
    print(f"Unweighted Cohen's kappa (5 categories):   {kappa_unw:.4f}")
    if kappa_lin is not None:
        print(f"Linearly weighted kappa (NR=0/P=1/Y=2, n={n_ord}): {kappa_lin:.4f}")

    # Confusion matrix
    print("\n=== CONFUSION MATRIX (Rows=Human Blind, Cols=Assisted CLAIM) ===")
    header = "Human \\ Assisted".ljust(18) + "".join(c[:10].rjust(12) for c in VALID_5)
    print(header)
    cm = Counter(all_pairs)
    for rh in VALID_5:
        line = rh.ljust(18) + "".join(str(cm[(rh, ca)]).rjust(12) for ca in VALID_5)
        print(line)

    # Export summary CSV (global + per-item)
    summary_rows = [
        {"Level": "GLOBAL", "Item": "ALL", "n_pairs": n, "Exact_Agreement_pct": f"{exact_all:.2f}",
         "Unweighted_Kappa": f"{kappa_unw:.4f}",
         "Linear_Weighted_Kappa_3lvl": f"{kappa_lin:.4f}" if kappa_lin is not None else "N/A",
         "Discrepancies": len(diffs)},
    ]
    for i in range(1, 45):
        plist = per_item[i]
        if not plist:
            continue
        agree = 100.0 * sum(1 for a, b in plist if a == b) / len(plist)
        ku = cohen_kappa_unweighted(plist, VALID_5)
        ord_i = [(ORDINAL_MAP[a], ORDINAL_MAP[b]) for a, b in plist if a in ORDINAL_MAP and b in ORDINAL_MAP]
        kl = cohen_kappa_linear_weighted(ord_i, k=3) if ord_i else None
        summary_rows.append({
            "Level": "ITEM",
            "Item": str(i),
            "n_pairs": len(plist),
            "Exact_Agreement_pct": f"{agree:.2f}",
            "Unweighted_Kappa": f"{ku:.4f}",
            "Linear_Weighted_Kappa_3lvl": f"{kl:.4f}" if kl is not None else "N/A",
            "Discrepancies": sum(1 for a, b in plist if a != b),
        })

    with open(OUT_SUMMARY, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.DictWriter(f, fieldnames=list(summary_rows[0].keys()))
        w.writeheader()
        w.writerows(summary_rows)

    with open(OUT_DIFFS, "w", encoding="utf-8-sig", newline="") as f:
        cols = ["Study ID", "Item", "Topic", "Human_Blind_Rating", "Assisted_CLAIM_Rating", "Assisted_Locator"]
        w = csv.DictWriter(f, fieldnames=cols)
        w.writeheader()
        w.writerows(diffs)

    print(f"\nExported summary: {OUT_SUMMARY}")
    print(f"Exported discrepancies ({len(diffs)}): {OUT_DIFFS}")


if __name__ == "__main__":
    main()
