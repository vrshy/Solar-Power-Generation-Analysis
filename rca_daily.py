"""
Solar Plant Performance & Underperformance Analysis  (step 2: root-cause view)

Run AFTER solar_kpis.py (it reads the CSVs in the "output" folder).

What it does:
  1. Picks the inverters flagged by solar_kpis.py (largest energy loss first).
  2. Draws their DAILY PR index and availability against the other inverters.
  3. Describes the pattern in plain words: step change, gradual decline,
     persistently low, or outage days. These are hypotheses, not proof.

Output (folder "output"):
    rca_daily.png        chart for your README / dashboard
    rca_findings.csv     one line of findings per flagged inverter

Run:  python rca_daily.py
Needs: pandas, numpy, matplotlib   (pip install pandas numpy matplotlib)
"""

from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.dates as mdates
import matplotlib.pyplot as plt
import numpy as np
import pandas as pd

OUT_DIR = Path("output")
MAX_INVERTERS = 3          # chart stays readable with 3 highlighted inverters
MIN_DAYS = 8               # need this many days to describe a pattern
OUTAGE_DAY_AVAIL = 0.90    # a day below 90% availability counts as an outage day

# Colours: first three slots of a colour-blind-safe palette + neutral chrome
SURFACE = "#fcfcfb"
INK = "#0b0b0b"
INK_2 = "#52514e"
MUTED = "#898781"
GRID = "#e1e0d9"
BASELINE = "#c3c2b7"
SERIES = ["#2a78d6", "#eb6834", "#1baf7a"]


def classify(g):
    """Describe one inverter's daily PR-index pattern in plain words."""
    g = g.sort_values("date").dropna(subset=["pr_index"]).reset_index(drop=True)
    notes = []

    outage_days = g.loc[g["availability"] < OUTAGE_DAY_AVAIL, "date"]
    if len(outage_days):
        shown = ", ".join(d.strftime("%d %b") for d in outage_days.head(5))
        more = "" if len(outage_days) <= 5 else f" (+{len(outage_days) - 5} more)"
        notes.append(f"Outage days (availability below {OUTAGE_DAY_AVAIL:.0%}): {shown}{more}")

    n = len(g)
    if n < MIN_DAYS:
        notes.append(f"Only {n} usable days, too few to describe a trend")
        return "; ".join(notes)

    y = g["pr_index"].to_numpy()
    x = np.arange(n)

    # Straight-line fit vs best single step change
    slope, intercept = np.polyfit(x, y, 1)
    sse_line = float(((y - (slope * x + intercept)) ** 2).sum())

    best_k, best_sse = None, np.inf
    for k in range(3, n - 2):
        sse = float(((y[:k] - y[:k].mean()) ** 2).sum() + ((y[k:] - y[k:].mean()) ** 2).sum())
        if sse < best_sse:
            best_k, best_sse = k, sse
    before, after = y[:best_k].mean(), y[best_k:].mean()
    step_size = after - before
    total_drift = slope * (n - 1)

    if best_sse < 0.7 * sse_line and step_size < -0.03:
        when = g.loc[best_k, "date"].strftime("%d %b")
        notes.append(f"Step change around {when}: PR index {before:.2f} before, {after:.2f} after "
                     f"(consistent with a fault or an event, check alarm logs)")
    elif total_drift < -0.03:
        notes.append(f"Gradual decline: PR index drifts down about {abs(total_drift):.2f} over "
                     f"{n} days (consistent with soiling building up)")
    elif y.mean() < 0.97:
        notes.append(f"Persistently low from the start: average PR index {y.mean():.2f} "
                     f"(consistent with shading, a string fault or a configuration issue)")
    else:
        notes.append("No clear pattern in the daily PR index")
    return "; ".join(notes)


def style_axis(ax):
    ax.set_facecolor(SURFACE)
    for side in ("top", "right"):
        ax.spines[side].set_visible(False)
    for side in ("left", "bottom"):
        ax.spines[side].set_color(BASELINE)
    ax.tick_params(colors=MUTED, labelsize=9, length=3)
    ax.grid(axis="y", color=GRID, linewidth=0.8)
    ax.set_axisbelow(True)


def main():
    daily = pd.read_csv(OUT_DIR / "inverter_daily_kpis.csv", parse_dates=["date"])
    summary = pd.read_csv(OUT_DIR / "inverter_summary.csv")

    flagged = (summary[summary["likely_cause"] != "OK"]
               .sort_values("total_loss_kwh", ascending=False)
               .head(MAX_INVERTERS)["SOURCE_KEY"].tolist())
    if not flagged:
        print("No flagged inverters in inverter_summary.csv. Nothing to plot.")
        return

    # PR index per day: inverter PR divided by that day's median inverter PR
    daily["pr_index"] = (daily["performance_ratio"]
                         / daily.groupby("date")["performance_ratio"].transform("median"))

    peers = daily[~daily["SOURCE_KEY"].isin(flagged)]
    peer_pr = peers.groupby("date")["pr_index"].agg(["min", "max"])
    peer_av = peers.groupby("date")["availability"].agg(["min", "max"])

    # ---- chart ----
    fig, axes = plt.subplots(2, 1, figsize=(10.5, 7), sharex=True, facecolor=SURFACE)
    panels = [
        (axes[0], "pr_index", peer_pr, "PR index (1.00 = median inverter that day)"),
        (axes[1], "availability", peer_av, "Availability (share of daylight intervals)"),
    ]
    for ax, col, band, ylabel in panels:
        style_axis(ax)
        ax.fill_between(band.index, band["min"], band["max"], color=GRID, linewidth=0,
                        label="Other inverters (min to max)")
        if col == "pr_index":
            ax.axhline(1.0, color=BASELINE, linewidth=1)
        for i, key in enumerate(flagged):
            g = daily[daily["SOURCE_KEY"] == key].sort_values("date")
            ax.plot(g["date"], g[col], color=SERIES[i], linewidth=2, label=key)
            last = g.dropna(subset=[col]).iloc[-1]
            ax.annotate(key[:6] + "...", (last["date"], last[col]), xytext=(6, 0),
                        textcoords="offset points", va="center", fontsize=8.5,
                        color=INK_2, annotation_clip=False)
        ax.set_ylabel(ylabel, color=INK_2, fontsize=9)
        if col == "availability":
            ax.yaxis.set_major_formatter(matplotlib.ticker.PercentFormatter(1.0, decimals=0))
            lowest = min(band["min"].min(), daily[daily["SOURCE_KEY"].isin(flagged)]["availability"].min())
            ax.set_ylim(max(0.0, min(0.95, lowest - 0.01)), 1.005)  # availability cannot exceed 100%

    axes[0].legend(loc="lower left", frameon=False, fontsize=9, labelcolor=INK_2, ncol=2)
    axes[1].xaxis.set_major_formatter(mdates.DateFormatter("%d %b"))
    fig.suptitle("Flagged inverters vs the rest of the plant, day by day",
                 x=0.07, ha="left", fontsize=13, color=INK)
    fig.subplots_adjust(left=0.09, right=0.88, top=0.92, bottom=0.07, hspace=0.12)
    fig.savefig(OUT_DIR / "rca_daily.png", dpi=160, facecolor=SURFACE)
    plt.close(fig)

    # ---- findings ----
    rows = []
    for key in flagged:
        text = classify(daily[daily["SOURCE_KEY"] == key])
        cause = summary.loc[summary["SOURCE_KEY"] == key, "likely_cause"].iloc[0]
        rows.append({"SOURCE_KEY": key, "flag_from_summary": cause, "daily_pattern": text})
    findings = pd.DataFrame(rows)
    findings.to_csv(OUT_DIR / "rca_findings.csv", index=False)

    print("=== Root-cause findings (hypotheses, not proof) ===")
    for r in rows:
        print(f"\n{r['SOURCE_KEY']}\n  Flag    : {r['flag_from_summary']}\n  Pattern : {r['daily_pattern']}")
    print(f"\nSaved: {(OUT_DIR / 'rca_daily.png').resolve()}")


if __name__ == "__main__":
    main()
