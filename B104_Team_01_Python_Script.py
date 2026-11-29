"""CSCI/ISAT B104 - Computer Programming Techniques, Practices, and Tools
Team 01 | Fall 2026
Team members: Gabriel Dotterweich and Landon Akins

2025 Youth Risk Behavior Survey (YRBS) Data Analysis Project
Research question: Is riding with a driver who has been drinking alcohol (Q8)
associated with missing school due to feeling unsafe (Q13)?

Setup: Place YRBS_2025.csv next to this .py file. The CSV must contain Q8 and
Q13, and optionally Q1 (age), Q2 (sex), Q3 (grade), BMI, etc.
Alternatively, place the original XXH2025_YRBS_Data.mdb beside the script.
Reading Access directly requires Windows + the Microsoft Access ODBC driver
and the optional Python package pyodbc. Exporting the XXHq table to CSV is
usually simpler.

Install dependencies: pip install pandas numpy scipy matplotlib
Run: python B104_Team_01_YRBS_Analysis.py
CLI test/report: python B104_Team_01_YRBS_Analysis.py --no-gui
Optional file: python B104_Team_01_YRBS_Analysis.py --data "path/to/data.csv"

Descriptive exploratory statistics only: unweighted Pearson r, Spearman rho,
and a chi-square test. The CDC's complex sample design is not incorporated
into the ordinary test p-values, so do not claim nationally representative
survey-design-adjusted inferential significance from this program.
"""
from __future__ import annotations

import argparse
from pathlib import Path
import sys
import traceback

import numpy as np
import pandas as pd
from scipy.stats import pearsonr, spearmanr, chi2_contingency
import matplotlib.pyplot as plt

PROJECT_DIR = Path(__file__).resolve().parent
OUTPUT_DIR = PROJECT_DIR / "YRBS_Outputs"
AGE_LABELS = {1: "12 or younger", 2: "13", 3: "14", 4: "15",
              5: "16", 6: "17", 7: "18 or older"}
SEX_LABELS = {1: "Female", 2: "Male"}
GRADE_LABELS = {1: "9th grade", 2: "10th grade", 3: "11th grade",
                4: "12th grade", 5: "Other/ungraded"}


def find_data_file(explicit_file=None):
    """Use an explicit path or look for a CSV / Access file in the script folder."""
    if explicit_file:
        path = Path(explicit_file).expanduser().resolve()
        if not path.is_file():
            raise FileNotFoundError(f"Selected file does not exist: {path}")
        return path
    for file_name in ("YRBS_2025.csv", "XXH2025_YRBS_Data.mdb",
                      "XXH2025_YRBS_Data(1).mdb"):
        path = PROJECT_DIR / file_name
        if path.is_file():
            return path
    raise FileNotFoundError(
        "Data file not found. Put YRBS_2025.csv or XXH2025_YRBS_Data.mdb "
        "in the same folder as this Python script, or use --data FILE."
    )


def load_data(file_path=None):
    """Read the selected CSV, or XXHq from Access on systems with an ODBC driver."""
    path = find_data_file(file_path)
    suffix = path.suffix.lower()
    if suffix == ".csv":
        data = pd.read_csv(path, low_memory=False)
    elif suffix in (".mdb", ".accdb"):
        try:
            import pyodbc
        except ImportError as error:
            raise RuntimeError(
                "Access requires the optional pyodbc package and Microsoft "
                "Access ODBC driver. Alternatively, open the database in "
                "Microsoft Access and export table XXHq to YRBS_2025.csv."
            ) from error
        driver = next((d for d in pyodbc.drivers()
                       if "Microsoft Access Driver" in d), None)
        if driver is None:
            raise RuntimeError(
                "Microsoft Access ODBC driver was not found on this computer. "
                "Export Access table XXHq to YRBS_2025.csv instead."
            )
        conn = pyodbc.connect(f"DRIVER={{{driver}}};DBQ={path};", autocommit=True)
        try:
            cursor = conn.cursor()
            cursor.execute("SELECT * FROM [XXHq]")
            columns = [field[0] for field in cursor.description]
            data = pd.DataFrame.from_records(cursor.fetchall(), columns=columns)
        finally:
            conn.close()
    else:
        raise ValueError("Choose a CSV, MDB, or ACCDB file.")
    data.columns = data.columns.astype(str).str.strip().str.lower()
    if data.columns.duplicated().any():
        raise ValueError("Dataset has duplicate column names after normalization.")
    print(f"Data source: {path.name}\nSurvey records loaded: {len(data):,}")
    return data


def code_responses(values, max_code):
    """Handle Access letters (A-E) and CSV numeric responses (1-5)."""
    raw = values.astype("string").str.strip().str.upper()
    # Access columns can be A/B/C or 1/2/3; missing / unknown -> NaN.
    letters = {chr(65 + idx): idx + 1 for idx in range(max_code)}
    numeric = pd.to_numeric(raw, errors="coerce").fillna(raw.map(letters))
    return numeric.where(numeric.between(1, max_code)).astype(float)


def prepare_data(data):
    """Validate Q8 and Q13 while retaining demographic columns for grouping."""
    if not {"q8", "q13"}.issubset(data.columns):
        missing = sorted({"q8", "q13"} - set(data.columns))
        raise ValueError(f"Required questionnaire columns missing: {', '.join(missing)}")
    clean = data.copy()
    for name in ("q8", "q13"):
        clean[name] = code_responses(clean[name], 5)
    for name, max_code in (("q1", 7), ("q2", 2), ("q3", 5)):
        if name in clean:
            clean[name] = code_responses(clean[name], max_code)
    clean = clean.dropna(subset=["q8", "q13"]).copy()
    print(f"Valid paired Q8 and Q13 answers: {len(clean):,}")
    if clean.empty:
        raise ValueError("There are no valid paired Q8/Q13 responses.")
    return clean


def calculate_statistics(group):
    """Return descriptive statistics, with N/A for insufficient subgroup data."""
    n = int(len(group))
    stats = {"N": n, "Pearson_r": np.nan, "Pearson_p": np.nan,
             "Spearman_rho": np.nan, "Spearman_p": np.nan,
             "Chi_square": np.nan, "Chi_square_p": np.nan}
    if n < 3 or group.q8.nunique() < 2 or group.q13.nunique() < 2:
        return stats
    x = group["q8"].astype(float)
    y = group["q13"].astype(float)
    stats["Pearson_r"], stats["Pearson_p"] = map(float, pearsonr(x, y))
    stats["Spearman_rho"], stats["Spearman_p"] = map(float, spearmanr(x, y))
    contingency = pd.crosstab(x, y)
    if contingency.shape[0] > 1 and contingency.shape[1] > 1:
        try:
            result = chi2_contingency(contingency, correction=False)
            stats["Chi_square"] = float(result.statistic)
            stats["Chi_square_p"] = float(result.pvalue)
        except ValueError:
            pass
    return stats


def build_results(clean):
    """Compute overall and demographic correlations using the same valid pairs."""
    rows = []

    def add(kind, name, group):
        rows.append({"Demographic": kind, "Group": name, **calculate_statistics(group)})

    add("Overall", "All students", clean)
    if "q2" in clean:
        for code, label in SEX_LABELS.items():
            add("Sex", label, clean.loc[clean.q2 == code])
    if "q1" in clean:
        for code, label in AGE_LABELS.items():
            add("Age", label, clean.loc[clean.q1 == code])
        add("Age comparison", "16 or younger", clean.loc[clean.q1 <= 5])
        add("Age comparison", "17 or older", clean.loc[clean.q1 >= 6])
    if "q3" in clean:
        for code, label in GRADE_LABELS.items():
            add("Grade", label, clean.loc[clean.q3 == code])
    if "bmi" in clean:
        bmi = pd.to_numeric(clean.bmi, errors="coerce").where(lambda s: s.between(10, 80))
        add("BMI", "Below 25", clean.loc[bmi < 25])
        add("BMI", "25 or higher", clean.loc[bmi >= 25])
    return pd.DataFrame(rows)


def p_format(value):
    if pd.isna(value):
        return "N/A"
    return "< 0.0001" if value < 0.0001 else f"{value:.4f}"


def format_results(results, category=None):
    selected = results if category is None else results.loc[results.Demographic == category]
    if selected.empty:
        return f"No results for {category}. Required demographic column may be missing."
    lines = ["TEAM 01 | 2025 YRBS | Q8 vs Q13",
             "Unweighted exploratory analysis (not survey-design-adjusted)", "=" * 66]
    prior = None
    for _, row in selected.iterrows():
        if row.Demographic != prior:
            prior = row.Demographic
            lines += ["", prior.upper(), "-" * 45]
        if pd.isna(row.Pearson_r):
            text = "r = N/A (not enough variation or observations)"
        else:
            text = (f"Pearson r = {row.Pearson_r:+.4f} (p {p_format(row.Pearson_p)}); "
                    f"Spearman rho = {row.Spearman_rho:+.4f}")
        lines += [f"{row.Group} | n = {int(row.N):,}", f"   {text}"]
    lines += ["", "INTERPRETATION", "Positive r means higher Q8 response codes tend to",
              "accompany higher Q13 response codes. Correlation is not causation.",
              "Since response options are ordinal, Spearman rho is a useful check.",
              "Ordinary p-values ignore YRBS weights, strata and clusters."]
    return "\n".join(lines)


def save_results(results):
    OUTPUT_DIR.mkdir(exist_ok=True)
    csv_path = OUTPUT_DIR / "YRBS_Correlation_Results.csv"
    text_path = OUTPUT_DIR / "YRBS_Correlation_Results.txt"
    results.to_csv(csv_path, index=False, float_format="%.6g")
    text_path.write_text(format_results(results), encoding="utf-8")
    return csv_path, text_path


def graph_group_correlations(results, category, save=False):
    """Show or save grouped correlations without treating missing values as zero."""
    data = results.loc[(results.Demographic == category) & results.Pearson_r.notna()].copy()
    # Avoid presenting very sparse group correlations as reliable chart features.
    data = data.loc[data.N >= 30]
    if data.empty:
        raise ValueError(f"No reliable {category.lower()} group correlations for chart.")
    fig, ax = plt.subplots(figsize=(9, 5.5))
    pos = np.arange(len(data))
    ax.bar(pos, data.Pearson_r, color="#117b91", width=0.63)
    ax.axhline(0, color="#293443", lw=1)
    ax.set_xticks(pos, data.Group.tolist(), rotation=17, ha="right")
    ax.set_ylabel("Pearson correlation (r)")
    ax.set_title(f"Q8 vs Q13 | Correlation by {category.lower()}", fontweight="bold")
    bound = min(1.0, max(.12, float(np.max(np.abs(data.Pearson_r))) * 1.3))
    ax.set_ylim(-bound, bound)
    for index, (r, n) in enumerate(zip(data.Pearson_r, data.N)):
        ax.annotate(f"r={r:+.3f}\nn={int(n):,}",
                    (index, r), ha="center", va="bottom" if r >= 0 else "top",
                    xytext=(0, 4 if r >= 0 else -4),
                    textcoords="offset points", fontsize=9)
    fig.tight_layout()
    if save:
        OUTPUT_DIR.mkdir(exist_ok=True)
        path = OUTPUT_DIR / f"YRBS_Correlation_By_{category}.png"
        fig.savefig(path, dpi=180, bbox_inches="tight")
        plt.close(fig)
        return path
    plt.show()
    plt.close(fig)


def graph_risk_rates(clean, save=False):
    """Plot proportion of students absent 1+ days (Q13>1) per Q8 category."""
    labels = ["0", "1", "2-3", "4-5", "6+"]
    rates, counts = [], []
    for code in range(1, 6):
        group = clean.loc[clean.q8 == code]
        counts.append(len(group))
        rates.append(float((group.q13 > 1).mean() * 100) if len(group) else np.nan)
    fig, ax = plt.subplots(figsize=(9, 5.5))
    x = np.arange(5)
    ax.bar(x, rates, color="#d99730", width=.65)
    ax.set_xticks(x, labels)
    ax.set_xlabel("Q8: times riding with a drinking driver in last 30 days")
    ax.set_ylabel("Missed school because of safety concern (%)")
    ax.set_title("Q13: Missed school 1+ day, by Q8 response", fontweight="bold")
    ymax = max((r for r in rates if np.isfinite(r)), default=10)
    ax.set_ylim(0, max(10, ymax * 1.25))
    for i, (rate, count) in enumerate(zip(rates, counts)):
        if np.isfinite(rate):
            ax.text(i, rate + ymax * .03, f"{rate:.1f}%\n(n={count:,})",
                    ha="center", fontsize=9)
    fig.tight_layout()
    if save:
        OUTPUT_DIR.mkdir(exist_ok=True)
        path = OUTPUT_DIR / "YRBS_Missed_School_By_Q8.png"
        fig.savefig(path, dpi=180, bbox_inches="tight")
        plt.close(fig)
        return path
    plt.show()
    plt.close(fig)


def create_gui(clean, results):
    """Tkinter interface: every button reuses the loaded analysis, no restart."""
    import tkinter as tk
    from tkinter import ttk, messagebox

    window = tk.Tk()
    window.title("CSCI/ISAT B104 | Team 01 | 2025 YRBS Analysis")
    window.geometry("920x730")
    window.minsize(710, 550)
    window.configure(background="#edf3f6")

    main = ttk.Frame(window, padding=14)
    main.pack(fill="both", expand=True)
    ttk.Label(main, text="YRBS Data Analysis: Q8 and Q13",
              font=("Arial", 19, "bold")).pack(anchor="w", pady=(4, 5))
    ttk.Label(main,
              text="Do riding with a drinking driver and safety-related absences occur together?"
              ).pack(anchor="w", pady=(0, 14))
    buttons = ttk.Frame(main)
    buttons.pack(fill="x", pady=(0, 14))
    area = ttk.Frame(main)
    area.pack(fill="both", expand=True)
    display = tk.Text(area, font=("Consolas", 10), wrap="word", padx=12, pady=12)
    scroll = ttk.Scrollbar(area, orient="vertical", command=display.yview)
    display.configure(yscrollcommand=scroll.set)
    display.pack(side="left", fill="both", expand=True)
    scroll.pack(side="right", fill="y")

    def show(category=None):
        display.delete("1.0", "end")
        display.insert("end", format_results(results, category))
        display.see("1.0")

    def safely(func):
        try:
            func()
        except Exception as exc:
            messagebox.showerror("Analysis error", str(exc), parent=window)

    actions = [
        ("Overall r", lambda: show("Overall")),
        ("By Sex", lambda: show("Sex")),
        ("By Age", lambda: show("Age")),
        ("By Grade", lambda: show("Grade")),
        ("All Results", lambda: show()),
        ("Graph: Sex", lambda: graph_group_correlations(results, "Sex")),
        ("Graph: Age", lambda: graph_group_correlations(results, "Age")),
        ("Graph: Q8 vs Absence", lambda: graph_risk_rates(clean)),
    ]
    for i, (label, callback) in enumerate(actions):
        ttk.Button(buttons, text=label, width=21,
                   command=lambda f=callback: safely(f)).grid(
                       row=i // 4, column=i % 4, padx=4, pady=4, sticky="ew")
    for i in range(4):
        buttons.columnconfigure(i, weight=1)
    footer = ttk.Frame(main)
    footer.pack(fill="x", pady=(12, 0))

    def export_charts():
        paths = []
        for category in ("Sex", "Age"):
            try:
                paths.append(graph_group_correlations(results, category, save=True))
            except ValueError:
                pass
        paths.append(graph_risk_rates(clean, save=True))
        messagebox.showinfo("Charts saved", "\n".join(map(str, paths)), parent=window)

    ttk.Button(footer, text="Save Graphs as PNG", command=lambda: safely(export_charts)).pack(side="left")
    ttk.Label(footer, text=f"Valid pairs: {len(clean):,}  |  Results saved to YRBS_Outputs").pack(
        side="left", padx=15)
    ttk.Button(footer, text="Exit", command=window.destroy).pack(side="right")
    show("Overall")
    window.mainloop()


def main(argv=None):
    parser = argparse.ArgumentParser(description="Team 01 YRBS Q8/Q13 analysis")
    parser.add_argument("--data", help="Path to the YRBS CSV or Access MDB")
    parser.add_argument("--no-gui", action="store_true", help="Print and export without opening the GUI")
    args = parser.parse_args(argv)
    try:
        raw = load_data(args.data)
        clean = prepare_data(raw)
        results = build_results(clean)
        for path in save_results(results):
            print(f"Saved: {path}")
        print(format_results(results))
        if not args.no_gui:
            create_gui(clean, results)
        return 0
    except Exception as exc:
        print(f"YRBS analysis error: {exc}", file=sys.stderr)
        if not args.no_gui:
            try:
                import tkinter as tk
                from tkinter import messagebox
                popup = tk.Tk()
                popup.withdraw()
                messagebox.showerror("YRBS analysis error", str(exc))
                popup.destroy()
            except Exception:
                pass
        return 1


if __name__ == "__main__":
    sys.exit(main())
