"""
Runs the queries in solar_queries.sql on your output CSVs (SQLite, in memory).

Put this file and solar_queries.sql next to your "output" folder, then:
    python run_sql.py        # all queries
    python run_sql.py 5      # only Q5
Needs: pandas
"""

import re
import sqlite3
import sys
from pathlib import Path

import pandas as pd

OUT_DIR = Path("output")
SQL_FILE = Path(__file__).with_name("solar_queries.sql")

TABLES = {
    "inverter_daily": "inverter_daily_kpis.csv",
    "inverter_summary": "inverter_summary.csv",
    "plant_daily": "plant_daily_kpis.csv",
}


def main():
    con = sqlite3.connect(":memory:")
    for table, file in TABLES.items():
        df = pd.read_csv(OUT_DIR / file)
        if "date" in df.columns:
            df["date"] = pd.to_datetime(df["date"]).dt.strftime("%Y-%m-%d")
        df.to_sql(table, con, index=False)

    text = SQL_FILE.read_text()
    blocks = re.split(r"(?m)^-- (?=Q\d+:)", text)[1:]
    wanted = sys.argv[1] if len(sys.argv) > 1 else None

    pd.set_option("display.width", 220)
    pd.set_option("display.max_columns", 30)
    for block in blocks:
        title, _, rest = block.partition("\n")
        number = title.split(":")[0].lstrip("Q")
        if wanted and number != wanted:
            continue
        # keep only the SQL (drop comment lines)
        sql = "\n".join(l for l in rest.splitlines() if not l.strip().startswith("--"))
        print(f"\n=== {title.strip()} ===")
        print(pd.read_sql_query(sql, con).to_string(index=False))


if __name__ == "__main__":
    main()
