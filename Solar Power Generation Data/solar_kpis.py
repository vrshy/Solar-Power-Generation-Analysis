"""
Solar Plant Performance & Underperformance Analysis  (step 1: KPI engine)

Input  (put both files in a folder called "data" next to this script):
    Plant_1_Generation_Data.csv
    Plant_1_Weather_Sensor_Data.csv
    (Kaggle: "Solar Power Generation Data" - change PLANT to 2 for the second plant)

Output (folder "output"):
    inverter_daily_kpis.csv   one row per inverter per day  -> use in SQL / Power BI
    inverter_summary.csv      one row per inverter, with a likely cause
    plant_daily_kpis.csv      one row per day for the whole plant

Run:  python solar_kpis.py
Needs: pandas, numpy   (pip install pandas numpy)
"""

from pathlib import Path

import numpy as np
import pandas as pd

# ----------------------------------------------------------------------------
# SETTINGS  (every assumption lives here, so you can state it in your README)
# ----------------------------------------------------------------------------
PLANT = 1
DATA_DIR = Path("data")
OUT_DIR = Path("output")

INTERVAL_H = 0.25            # data is every 15 minutes = 0.25 hour
DAYLIGHT_IRR = 0.05          # kW/m2: below this we treat the interval as night
TARIFF_INR_PER_KWH = 4.0     # ASSUMPTION: change it and state it in your README
MIN_DAILY_REF_YIELD = 1.0    # ignore PR on very cloudy days (< 1 kWh/m2)

AVAIL_LIMIT = 0.95           # availability below 95% -> flag outages
AVAIL_GAP = 0.005            # or 0.5 points below the median inverter -> flag downtime
CAPACITY_KWP_OVERRIDE = None # real nameplate capacity (kWp) if you know it; else estimated
EFF_GAP = 0.02               # efficiency 2 points below the median -> flag
PR_GAP = 0.03                # PR 3 points below the median -> flag


# ----------------------------------------------------------------------------
# 1. LOAD AND CLEAN
# ----------------------------------------------------------------------------
def load_data():
    gen_file = DATA_DIR / f"Plant_{PLANT}_Generation_Data.csv"
    wx_file = DATA_DIR / f"Plant_{PLANT}_Weather_Sensor_Data.csv"

    gen = pd.read_csv(gen_file)
    wx = pd.read_csv(wx_file)

    need_gen = {"DATE_TIME", "SOURCE_KEY", "DC_POWER", "AC_POWER"}
    need_wx = {"DATE_TIME", "IRRADIATION", "AMBIENT_TEMPERATURE", "MODULE_TEMPERATURE"}
    if not need_gen.issubset(gen.columns):
        raise SystemExit(f"Generation file is missing columns: {need_gen - set(gen.columns)}\n"
                         f"Columns found: {list(gen.columns)}")
    if not need_wx.issubset(wx.columns):
        raise SystemExit(f"Weather file is missing columns: {need_wx - set(wx.columns)}\n"
                         f"Columns found: {list(wx.columns)}")

    # Generation file uses day-first dates (15-05-2020 00:00); weather uses ISO dates.
    gen["DATE_TIME"] = pd.to_datetime(gen["DATE_TIME"], dayfirst=True, errors="coerce")
    wx["DATE_TIME"] = pd.to_datetime(wx["DATE_TIME"], errors="coerce")
    gen = gen.dropna(subset=["DATE_TIME"])
    wx = wx.dropna(subset=["DATE_TIME"]).drop_duplicates("DATE_TIME")

    # Known quirk in some Kaggle plants: DC power is ~10x too large.
    # If AC/DC while producing is far below a realistic inverter efficiency, rescale.
    prod = gen[(gen["AC_POWER"] > 0) & (gen["DC_POWER"] > 0)]
    if len(prod) and (prod["AC_POWER"] / prod["DC_POWER"]).median() < 0.2:
        print("NOTE: DC_POWER looks ~10x too large (AC/DC << 1). Dividing DC by 10.")
        gen["DC_POWER"] = gen["DC_POWER"] / 10

    return gen, wx


# ----------------------------------------------------------------------------
# 2. BUILD A FULL TIME x INVERTER GRID (so missing rows count as downtime)
# ----------------------------------------------------------------------------
def build_grid(gen, wx):
    daylight_times = wx.loc[wx["IRRADIATION"] > DAYLIGHT_IRR, "DATE_TIME"]
    inverters = sorted(gen["SOURCE_KEY"].unique())

    grid = pd.MultiIndex.from_product(
        [daylight_times, inverters], names=["DATE_TIME", "SOURCE_KEY"]
    ).to_frame(index=False)

    df = (
        grid.merge(gen[["DATE_TIME", "SOURCE_KEY", "DC_POWER", "AC_POWER"]],
                   on=["DATE_TIME", "SOURCE_KEY"], how="left")
            .merge(wx[["DATE_TIME", "IRRADIATION", "AMBIENT_TEMPERATURE", "MODULE_TEMPERATURE"]],
                   on="DATE_TIME", how="left")
    )
    df["producing"] = df["AC_POWER"].fillna(0) > 0     # missing row = not producing
    df["AC_POWER"] = df["AC_POWER"].fillna(0)
    df["DC_POWER"] = df["DC_POWER"].fillna(0)
    df["date"] = df["DATE_TIME"].dt.date
    return df, len(inverters)


# ----------------------------------------------------------------------------
# 3. KPIs
# ----------------------------------------------------------------------------
def compute_kpis(df, n_inv):
    # ASSUMPTION: the dataset has no nameplate capacity, so we estimate it from the
    # 99th percentile of the plant's total DC power (kW). State this in your README.
    plant_dc = df.groupby("DATE_TIME")["DC_POWER"].sum()
    cap_plant_kwp = CAPACITY_KWP_OVERRIDE or plant_dc.quantile(0.99)
    cap_inv_kwp = cap_plant_kwp / n_inv
    print(f"Estimated plant capacity: {cap_plant_kwp:,.0f} kWp "
          f"({cap_inv_kwp:,.1f} kWp per inverter, {n_inv} inverters)  <- ASSUMPTION")

    # Expected output = median of all inverters at the same time (peer comparison)
    df["peer_median_kw"] = df.groupby("DATE_TIME")["AC_POWER"].transform("median")
    df["loss_kwh"] = (df["peer_median_kw"] - df["AC_POWER"]).clip(lower=0) * INTERVAL_H

    df["energy_kwh"] = df["AC_POWER"] * INTERVAL_H
    df["ref_h"] = df["IRRADIATION"] * INTERVAL_H           # hours at 1 kW/m2
    df["ac_prod"] = np.where(df["producing"], df["AC_POWER"], 0.0)
    df["dc_prod"] = np.where(df["producing"], df["DC_POWER"], 0.0)

    daily = (
        df.groupby(["date", "SOURCE_KEY"])
          .agg(energy_kwh=("energy_kwh", "sum"),
               reference_yield_h=("ref_h", "sum"),
               availability=("producing", "mean"),
               ac_prod=("ac_prod", "sum"),
               dc_prod=("dc_prod", "sum"),
               loss_kwh=("loss_kwh", "sum"),
               avg_module_temp_c=("MODULE_TEMPERATURE", "mean"))
          .reset_index()
    )
    daily["final_yield_h"] = daily["energy_kwh"] / cap_inv_kwp
    daily["performance_ratio"] = np.where(
        daily["reference_yield_h"] >= MIN_DAILY_REF_YIELD,
        daily["final_yield_h"] / daily["reference_yield_h"], np.nan)
    daily["inverter_efficiency"] = daily["ac_prod"] / daily["dc_prod"].replace(0, np.nan)
    daily["revenue_loss_inr"] = daily["loss_kwh"] * TARIFF_INR_PER_KWH
    daily = daily.drop(columns=["ac_prod", "dc_prod"])

    # Plant level per day
    plant = (
        daily.groupby("date")
             .agg(energy_kwh=("energy_kwh", "sum"),
                  reference_yield_h=("reference_yield_h", "first"),
                  availability=("availability", "mean"),
                  loss_kwh=("loss_kwh", "sum"),
                  revenue_loss_inr=("revenue_loss_inr", "sum"))
             .reset_index()
    )
    plant["performance_ratio"] = np.where(
        plant["reference_yield_h"] >= MIN_DAILY_REF_YIELD,
        plant["energy_kwh"] / cap_plant_kwp / plant["reference_yield_h"], np.nan)

    # Inverter summary + likely cause
    summary = (
        daily.groupby("SOURCE_KEY")
             .agg(total_energy_kwh=("energy_kwh", "sum"),
                  avg_pr=("performance_ratio", "mean"),
                  avg_availability=("availability", "mean"),
                  avg_efficiency=("inverter_efficiency", "mean"),
                  total_loss_kwh=("loss_kwh", "sum"),
                  revenue_loss_inr=("revenue_loss_inr", "sum"))
             .reset_index()
    )
    med_pr = summary["avg_pr"].median()
    med_eff = summary["avg_efficiency"].median()
    med_av = summary["avg_availability"].median()

    # PR index: 1.00 = the median inverter. Safer than absolute PR, because the
    # plant capacity is only an estimate (absolute PR can come out above 100%).
    summary["pr_index"] = summary["avg_pr"] / med_pr

    def likely_cause(r):
        causes = []
        if r["avg_availability"] < AVAIL_LIMIT or r["avg_availability"] < med_av - AVAIL_GAP:
            causes.append("Downtime below peers")
        if r["avg_efficiency"] < med_eff - EFF_GAP:
            causes.append("Low inverter efficiency")
        if r["avg_pr"] < med_pr - PR_GAP:
            causes.append("Low yield (check soiling, shading, string faults)")
        return "; ".join(causes) if causes else "OK"

    summary["likely_cause"] = summary.apply(likely_cause, axis=1)
    summary = summary.sort_values("total_loss_kwh", ascending=False)
    return daily, plant, summary


# ----------------------------------------------------------------------------
# 4. RUN
# ----------------------------------------------------------------------------
def main():
    gen, wx = load_data()
    df, n_inv = build_grid(gen, wx)
    daily, plant, summary = compute_kpis(df, n_inv)

    OUT_DIR.mkdir(exist_ok=True)
    daily.to_csv(OUT_DIR / "inverter_daily_kpis.csv", index=False)
    plant.to_csv(OUT_DIR / "plant_daily_kpis.csv", index=False)
    summary.to_csv(OUT_DIR / "inverter_summary.csv", index=False)

    print("\n=== Plant KPIs ===")
    print(f"Days analysed        : {plant['date'].nunique()}")
    print(f"Average PR (est.)    : {plant['performance_ratio'].mean():.1%}  "
          f"(depends on the capacity assumption - compare inverters with pr_index)")
    print(f"Average availability : {plant['availability'].mean():.1%}")
    print(f"Total energy         : {plant['energy_kwh'].sum():,.0f} kWh")
    print(f"Energy lost vs peers : {plant['loss_kwh'].sum():,.0f} kWh "
          f"(~Rs {plant['revenue_loss_inr'].sum():,.0f} at Rs {TARIFF_INR_PER_KWH}/kWh)")

    print("\n=== Top 5 inverters by energy loss ===")
    cols = ["SOURCE_KEY", "avg_pr", "pr_index", "avg_availability", "avg_efficiency",
            "total_loss_kwh", "likely_cause"]
    print(summary[cols].head(5).to_string(index=False, float_format=lambda x: f"{x:,.3f}"))
    print(f"\nFiles saved in: {OUT_DIR.resolve()}")


if __name__ == "__main__":
    main()
