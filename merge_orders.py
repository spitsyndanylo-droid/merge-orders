#!/usr/bin/env python3
"""
merge_orders.py
---------------
Links Packlink shipment rows to eBay order rows by email address,
then writes a combined CSV.

Run the script and a window will open asking for both files and the output name.

Requires:  pip install tkinterdnd2
"""

import os
import sys
from typing import Any, Optional

import pandas as pd

# ─────────────────────────────────────────────────────────────────────────────
# CONFIGURATION – edit these lists to control which columns appear in the output
# Use the exact column names from each source file.
# Set a list to None to include ALL columns from that source.
# ─────────────────────────────────────────────────────────────────────────────

PACKLINK_COLUMNS = [
    "reference",
    "creation_date",
    "recipient_name",
    "recipient_surname",
    # "recipient_email",
    # "recipient_country_code",
    # "recipient_zipcode",
    # "service_name",
    # "carrier_name",
    # "total_price",
    # "status",
    # "tracking_reference",
]

EBAY_COLUMNS = [
    # "Sales Record Number",
    "Order Number",
    # "Buyer Name",
    # "Buyer Email",
    # "Ship To Address 1",
    # "Ship To City",
    # "Ship To Zip",
    # "Ship To Country",
    "Item Title",
    "Quantity",
    "Sold For",
    "Total Price",
    "Sale Date",
    # "Paid On Date",
]

# ─────────────────────────────────────────────────────────────────────────────
# Column names used for the join (do not change unless your files differ)
# ─────────────────────────────────────────────────────────────────────────────

PACKLINK_EMAIL_COL = "recipient_email"
EBAY_EMAIL_COL     = "Buyer Email"


# ─────────────────────────────────────────────────────────────────────────────
# GUI
# ─────────────────────────────────────────────────────────────────────────────

def run_gui():
    """Open a drag-and-drop window; return (packlink_path, ebay_path, output_path)."""
    try:
        from tkinterdnd2 import TkinterDnD, DND_FILES  # type: ignore[import-untyped]
    except ImportError:
        import tkinter as tk
        from tkinter import messagebox
        _r = tk.Tk()
        _r.withdraw()
        messagebox.showerror(
            "Missing package",
            "Please install tkinterdnd2 first by running this in your terminal:\n\n"
            "  pip install tkinterdnd2",
        )
        _r.destroy()
        sys.exit(1)

    import tkinter as tk
    from tkinter import filedialog, messagebox

    BG        = "#ffffff"
    DROP_BG   = "#f5f7fa"
    DROP_ACT  = "#ddeeff"
    BORDER    = "#c8d0da"
    GREEN     = "#2d7a2d"
    BLUE      = "#3a7bd5"
    FONT_SM   = ("Helvetica", 11)
    FONT_HINT = ("Helvetica", 9)

    paths     = {"packlink": "", "ebay": ""}
    out_name  = {"value": "merged_orders"}
    confirmed = {"ok": False}

    root = TkinterDnD.Tk()
    root.title("Merge Orders")
    root.configure(bg=BG)
    root.resizable(False, False)

    tk.Label(root, text="Merge Orders", font=("Helvetica", 16, "bold"),
             bg=BG, fg="#222").pack(pady=(20, 4))
    tk.Label(root, text="Drop your CSV files below, or click a box to browse.",
             font=FONT_SM, fg="#666", bg=BG).pack(pady=(0, 16))

    def make_drop_zone(parent, title, key):
        frame = tk.Frame(parent, bg=BG)
        frame.pack(fill="x", padx=30, pady=(0, 12))

        tk.Label(frame, text=title, font=("Helvetica", 12, "bold"),
                 bg=BG, fg="#333", anchor="w").pack(fill="x")

        canvas = tk.Canvas(frame, bg=DROP_BG, highlightthickness=1,
                           highlightbackground=BORDER, height=64, cursor="hand2")
        canvas.pack(fill="x", pady=(4, 0))

        lbl = tk.Label(canvas, text="Drop file here  —  or click to browse",
                       font=FONT_SM, fg="#999", bg=DROP_BG)
        lbl.place(relx=0.5, rely=0.5, anchor="center")

        def set_path(raw):
            path = raw.strip()
            if path.startswith("{") and path.endswith("}"):
                path = path[1:-1]
            paths[key] = path
            lbl.config(text=f"✓  {os.path.basename(path)}", fg=GREEN, bg=DROP_BG)
            canvas.config(bg=DROP_BG, highlightbackground="#6db96d")

        def on_drop(event):
            set_path(event.data)

        def on_enter(*_: Any) -> None:
            canvas.config(bg=DROP_ACT, highlightbackground=BLUE)
            lbl.config(bg=DROP_ACT)

        def on_leave(*_: Any) -> None:
            canvas.config(bg=DROP_BG, highlightbackground=BORDER)
            lbl.config(bg=DROP_BG)

        def on_click(*_: Any) -> None:
            p = filedialog.askopenfilename(
                title=f"Select {title}",
                filetypes=[("CSV files", "*.csv"), ("All files", "*")],
            )
            if p:
                set_path(p)

        for widget in (canvas, lbl):
            w: Any = widget  # tkinterdnd2 adds these methods at runtime; Pylance doesn't know about them
            w.drop_target_register(DND_FILES)
            w.dnd_bind("<<Drop>>", on_drop)
            w.dnd_bind("<<DragEnter>>", on_enter)
            w.dnd_bind("<<DragLeave>>", on_leave)
            w.bind("<Button-1>", on_click)

    make_drop_zone(root, "Packlink CSV", "packlink")
    make_drop_zone(root, "eBay CSV",     "ebay")

    # ── Output filename ───────────────────────────────────────────────────────
    out_frame = tk.Frame(root, bg=BG)
    out_frame.pack(fill="x", padx=30, pady=(4, 0))

    tk.Label(out_frame, text="Output filename", font=("Helvetica", 12, "bold"),
             bg=BG, fg="#333", anchor="w").pack(fill="x")

    out_var = tk.StringVar(value="merged_orders")
    entry = tk.Entry(out_frame, textvariable=out_var, font=FONT_SM,
                     bd=1, relief="solid", insertbackground="#333")
    entry.pack(fill="x", pady=(4, 2), ipady=7)

    tk.Label(out_frame,
             text=".csv will be added automatically  ·  file is saved next to your Packlink file",
             font=FONT_HINT, fg="#aaa", bg=BG, anchor="w").pack(fill="x")

    # ── Run button ────────────────────────────────────────────────────────────
    def on_run():
        if not paths["packlink"]:
            messagebox.showwarning("Missing file", "Please provide the Packlink CSV file.")
            return
        if not paths["ebay"]:
            messagebox.showwarning("Missing file", "Please provide the eBay CSV file.")
            return
        name = out_var.get().strip()
        if not name:
            messagebox.showwarning("Missing name", "Please enter a name for the output file.")
            return
        out_name["value"] = name if name.endswith(".csv") else name + ".csv"
        confirmed["ok"] = True
        root.destroy()

    tk.Button(
        root, text="Run Merge",
        font=("Helvetica", 13, "bold"),
        bg=BLUE, fg="white",
        activebackground="#2a5db0", activeforeground="white",
        bd=0, padx=24, pady=10, cursor="hand2",
        command=on_run,
    ).pack(pady=(20, 24))

    root.mainloop()

    if not confirmed["ok"]:
        sys.exit(0)

    out_dir     = os.path.dirname(paths["packlink"])
    output_path = os.path.join(out_dir, out_name["value"])
    return paths["packlink"], paths["ebay"], output_path


# ─────────────────────────────────────────────────────────────────────────────
# Helpers
# ─────────────────────────────────────────────────────────────────────────────

def load_packlink(path: str) -> pd.DataFrame:
    """Load a Packlink shipments CSV (semicolon-separated)."""
    df = pd.read_csv(path, sep=";", dtype=str)
    df.columns = df.columns.str.strip()
    return df


def load_ebay(path: str) -> pd.DataFrame:
    """Load an eBay orders CSV (comma-separated, header on row 1, blank row 2)."""
    df = pd.read_csv(path, header=1, skiprows=[2], dtype=str, encoding="utf-8-sig")
    df.columns = df.columns.str.strip()
    df.dropna(how="all", inplace=True)
    if "Sales Record Number" in df.columns:
        numeric = pd.to_numeric(df["Sales Record Number"], errors="coerce")
        if isinstance(numeric, pd.Series):
            df = df.loc[numeric.notna()].copy()  # type: ignore[assignment]
    return df


def select_columns(df: pd.DataFrame, wanted: Optional[list], label: str) -> pd.DataFrame:
    """Return only the requested columns; warn about any that are missing."""
    if wanted is None:
        return df
    missing = [c for c in wanted if c not in df.columns]
    if missing:
        print(f"  ⚠  {label}: these columns were not found and will be skipped: {missing}")
    available = [c for c in wanted if c in df.columns]
    return df[available].copy()  # type: ignore[return-value]


def normalize_email(series: pd.Series) -> pd.Series:
    return series.str.strip().str.lower()


# ─────────────────────────────────────────────────────────────────────────────
# Main
# ─────────────────────────────────────────────────────────────────────────────

def main():
    packlink_path, ebay_path, output_path = run_gui()

    print(f"Loading Packlink file : {packlink_path}")
    packlink = load_packlink(packlink_path)
    print(f"  → {len(packlink)} shipment rows")

    print(f"Loading eBay file     : {ebay_path}")
    ebay = load_ebay(ebay_path)
    print(f"  → {len(ebay)} order rows")

    # ── Select the desired columns (keep join key columns regardless) ─────────
    pl_cols = list(dict.fromkeys(
        ([PACKLINK_EMAIL_COL] if PACKLINK_EMAIL_COL not in (PACKLINK_COLUMNS or []) else [])
        + (PACKLINK_COLUMNS or list(packlink.columns))
    ))
    ebay_cols = list(dict.fromkeys(
        ([EBAY_EMAIL_COL] if EBAY_EMAIL_COL not in (EBAY_COLUMNS or []) else [])
        + (EBAY_COLUMNS or list(ebay.columns))
    ))

    pl_subset   = select_columns(packlink, pl_cols,   "Packlink")
    ebay_subset = select_columns(ebay,     ebay_cols, "eBay")

    # ── Build a lookup: normalised email → eBay row ───────────────────────────
    ebay_subset = ebay_subset.copy()
    ebay_subset["_email_key"] = normalize_email(ebay_subset[EBAY_EMAIL_COL])
    ebay_lookup = ebay_subset.set_index("_email_key")

    # ── Merge: walk Packlink rows in original order ───────────────────────────
    pl_subset = pl_subset.copy()
    pl_subset["_email_key"] = normalize_email(pl_subset[PACKLINK_EMAIL_COL])

    pl_rename   = {c: f"packlink_{c}" for c in pl_subset.columns if c != "_email_key"}
    ebay_rename = {c: f"ebay_{c}"     for c in ebay_subset.columns if c != "_email_key"}

    pl_out   = pl_subset.rename(columns=pl_rename)
    ebay_out = ebay_subset.drop(columns=["_email_key"]).rename(columns=ebay_rename)

    matched_ebay_keys = set()
    result_rows = []

    for _, pl_row in pl_out.iterrows():
        key = pl_row["_email_key"]
        if key in ebay_lookup.index:
            matched_ebay_keys.add(key)
            ebay_row = ebay_lookup.loc[[key]].iloc[0]  # always a single row even if email appears twice
            ebay_row = ebay_row.rename(lambda c: f"ebay_{c}" if not c.startswith("ebay_") else c)
            combined = pd.concat([pl_row.drop("_email_key"), ebay_row])
        else:
            blank = pd.Series({c: "" for c in ebay_out.columns})
            combined = pd.concat([pl_row.drop("_email_key"), blank])
        result_rows.append(combined)

    matched_df = pd.DataFrame(result_rows) if result_rows else pd.DataFrame()

    # ── Unmatched eBay orders (append at the bottom) ──────────────────────────
    unmatched_ebay = ebay_subset[~ebay_subset["_email_key"].isin(matched_ebay_keys)].copy()
    unmatched_rows = []
    for _, eb_row in unmatched_ebay.iterrows():
        blank_pl = pd.Series({c: "" for c in pl_out.drop(columns=["_email_key"]).columns})
        eb_renamed = eb_row.drop("_email_key").rename(
            lambda c: f"ebay_{c}" if not c.startswith("ebay_") else c
        )
        combined = pd.concat([blank_pl, eb_renamed])
        unmatched_rows.append(combined)

    unmatched_df = pd.DataFrame(unmatched_rows) if unmatched_rows else pd.DataFrame()

    # ── Combine and write ─────────────────────────────────────────────────────
    final = pd.concat([matched_df, unmatched_df], ignore_index=True)
    final.to_csv(output_path, index=False)

    # ── Summary ───────────────────────────────────────────────────────────────
    matched_count = sum(1 for r in result_rows
                        if any(str(v) for k, v in r.items() if k.startswith("ebay_")))
    unmatched_pl  = len(packlink) - matched_count
    unmatched_eb  = len(unmatched_rows)

    print()
    print("─" * 50)
    print(f"  Packlink rows          : {len(packlink)}")
    print(f"  eBay orders            : {len(ebay)}")
    print(f"  Matched                : {matched_count}")
    print(f"  Packlink without match : {unmatched_pl}")
    print(f"  eBay without match     : {unmatched_eb}")
    print(f"  Output written to      : {output_path}")
    print("─" * 50)


if __name__ == "__main__":
    main()
