import re
import sys
import pandas as pd
from pathlib import Path
from loguru import logger

if getattr(sys, 'frozen', False):
    BASE_DIR = Path(sys.executable).parent
else:
    BASE_DIR = Path(__file__).resolve().parent

RPA_FILE = BASE_DIR.parent / "RPA" / "RpaBank_report.txt"
PINDODO_FILE = BASE_DIR.parent / "PINDODO" / "Pindodo_report.txt"
RESULT_FILE = BASE_DIR.parent / "Результат" / "result.xlsx"

# =========================
# CONFIG
# =========================

REQUIRED_COLUMNS = ["datetime", "amount", "currency", "card", "terminal"]


# =========================
# RPA PARSER
# =========================

pattern = re.compile(
    r"""
    ^\d+\s+
    (?P<index>\d+)\s+
    (?P<datetime>\d{8})id(?P<transaction_id>\d+)\s+
    (?P<amount>\d+\.\d{2})
    (?P<currency>[A-Z]{3})
    (?P<card>\d{6})\s+
    (?P<terminal>\d+)
    """,
    re.VERBOSE
)


def load_rpa_transactions(path: str) -> pd.DataFrame:
    rows = []

    with open(path, "r", encoding="utf-8") as f:
        for line in f:
            m = pattern.match(line.strip())
            if m:
                rows.append(m.groupdict())

    return pd.DataFrame(rows)


# =========================
# PINDODO PARSER
# =========================

TRASH = {
    '2025-06-26,',
    'Total348.48 EUR',
    'Total for 2025-06-26:'
}


def load_pindodo_transactions(path: str) -> pd.DataFrame:
    with open(path, "r", encoding="utf-8") as f:
        blocks = f.read().split("-----")

    records = []

    for block in blocks:
        if "Bank" not in block:
            continue

        record = {}

        for line in block.splitlines():
            line = line.strip()

            if not line or any(t in line for t in TRASH):
                continue

            parts = line.split()
            if len(parts) < 2:
                continue

            key = " ".join(parts[:-1])
            value = parts[-1]

            record[key] = value

        if record:
            records.append(record)

    return pd.DataFrame(records)


# =========================
# NORMALIZATION
# =========================

def normalize_rpa_transactions(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()

    df["datetime"] = pd.to_datetime(df["datetime"]).dt.strftime("%Y-%m-%d")
    df["amount"] = df["amount"].astype(float).round(2)

    return df


def normalize_pindodo_transactions(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()

    df = df.rename(columns={
        "Transaction Date": "datetime",
        "Transaction Amount": "amount",
        "Transaction Currency": "currency",
        "Retrieval Reference Number": "card",
        "Card Acceptor Terminal ID": "terminal"
    })

    df["datetime"] = pd.to_datetime(df["datetime"]).dt.strftime("%Y-%m-%d")
    df["amount"] = df["amount"].astype(float).round(2)

    return df


# =========================
# VALIDATION (PRO STYLE)
# =========================

def validate_schema(df: pd.DataFrame, name: str):
    missing = [c for c in REQUIRED_COLUMNS if c not in df.columns]

    if missing:
        raise ValueError(f"[{name}] Missing columns: {missing}")


# =========================
# KEY BUILDER
# =========================

def build_match_key(df: pd.DataFrame) -> pd.Series:
    validate_schema(df, "build_key")

    return (
        df["datetime"].astype(str).str.strip() + "|" +
        df["amount"].astype(str).str.strip() + "|" +
        df["currency"].astype(str).str.strip() + "|" +
        df["card"].astype(str).str.strip() + "|" +
        df["terminal"].astype(str).str.strip()
    )


# =========================
# RECONCILIATION
# =========================

def reconcile_transactions(rpa_df: pd.DataFrame, pin_df: pd.DataFrame):

    rpa_df = rpa_df.copy()
    pin_df = pin_df.copy()

    rpa_df["key"] = build_match_key(rpa_df)
    pin_df["key"] = build_match_key(pin_df)

    success = rpa_df[rpa_df["key"].isin(pin_df["key"])]
    rpa_fail = rpa_df[~rpa_df["key"].isin(pin_df["key"])]
    pin_fail = pin_df[~pin_df["key"].isin(rpa_df["key"])]

    logger.info(f"Success: {len(success)}")
    logger.info(f"RPA fail: {len(rpa_fail)}")
    logger.info(f"PINDODO fail: {len(pin_fail)}")

    return success, rpa_fail, pin_fail


# =========================
# EXPORT
# =========================
def export_to_excel(success, rpa_fail, pin_fail):
    RESULT_FILE.parent.mkdir(parents=True, exist_ok=True)

    with pd.ExcelWriter(RESULT_FILE, engine="openpyxl") as writer:
        success.to_excel(writer, sheet_name="Успешные", index=False)
        rpa_fail.to_excel(writer, sheet_name="RpaBank_неуспешные", index=False)
        pin_fail.to_excel(writer, sheet_name="Pindodo_неуспешные", index=False)


# =========================
# MAIN PIPELINE
# =========================

if __name__ == "__main__":

    logger.info("ETL START")

    rpa = load_rpa_transactions(RPA_FILE)
    pin = load_pindodo_transactions(PINDODO_FILE)

    rpa = normalize_rpa_transactions(rpa)
    pin = normalize_pindodo_transactions(pin)

    validate_schema(rpa, "RPA")
    validate_schema(pin, "PINDODO")

    success, rpa_fail, pin_fail = reconcile_transactions(rpa, pin)

    export_to_excel(success, rpa_fail, pin_fail)

    logger.info("ETL DONE")