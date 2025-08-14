import os
import random
import pandas as pd

# ---------- Paths ----------
INPUT_FOLDER = os.path.join("inputs")
TRIGGER_FILE = os.path.join(INPUT_FOLDER, "trigger_data.xlsx")
CLIENT_FILE  = os.path.join(INPUT_FOLDER, "client_recharge.xlsx")

# ---------- Operator maps & helpers ----------
OP_CODE_TO_NAME = {
    "GP": "GrameenPhone",
    "RB": "Robi",
    "BL": "Banglalink",
    "AT": "Airtel",
}

def map_operator_name_from_code(code: str) -> str:
    c = str(code).strip().upper()
    return OP_CODE_TO_NAME.get(c, c)

def correct_phone_number(raw) -> str:
    """
    Excel-like logic you shared:
      if empty => ""
      if startswith '8' => keep as-is
      if startswith '0' => prepend '88'
      if startswith '1' => prepend '880'
      else => 'Unknown Format'
    """
    if pd.isna(raw):
        return ""
    s = str(raw).strip()
    if s == "":
        return ""
    first = s[0]
    if first == "8":
        return s
    if first == "0":
        return "88" + s
    if first == "1":
        return "880" + s
    return "Unknown Format"

def detect_telco_from_corrected_msisdn(msisdn: str) -> str:
    """
    Derive telco **code** based on corrected MSISDN prefix:
      88017 -> GP
      88018 -> RB
      88019 -> BL
      88016 -> AT
    If no match, return 'UNKNOWN' (row will not match any trigger and still be processed for other rules).
    """
    if not isinstance(msisdn, str):
        return "UNKNOWN"
    if msisdn.startswith("88017"):
        return "GP"
    if msisdn.startswith("88018"):
        return "RB"
    if msisdn.startswith("88019"):
        return "BL"
    if msisdn.startswith("88016"):
        return "AT"
    return "UNKNOWN"

def round_to_5(x):
    return int(round(x / 5.0) * 5)

def apply_gp_special(amount: int, telco_code: str) -> int:
    """
    Only for GP: cannot recharge 816–829 ranges.
    Rules:
      820 -> 815
      825 -> 830
    """
    if str(telco_code).strip().upper() == "GP":
        if amount == 820:
            return 815
        if amount == 825:
            return 830
    return amount

# ---------- IO ----------
def fetch_trigger_data():
    df = pd.read_excel(TRIGGER_FILE)
    df["Telco"] = df["Telco"].astype(str).str.strip().str.upper()
    return df

def fetch_client_data():
    """
    Client file now has only: Number, Amount
    - Keep Number as TEXT (prevent .0)
    - Build Corrected Phone Number
    - Derive Telco code from corrected phone number
    - Remove rows where Number is blank after correction
    """
    df = pd.read_excel(CLIENT_FILE, dtype={"Number": str})
    # sanitize Number text (remove any trailing .0 if present in old data)
    df["Number"] = df["Number"].fillna("").astype(str).str.strip().str.replace(r"\.0$", "", regex=True)

    # build corrected phone
    df["Corrected Phone Number"] = df["Number"].apply(correct_phone_number)

    # remove rows with no valid number
    df = df[df["Corrected Phone Number"] != ""].copy()
    df = df[df["Corrected Phone Number"] != "Unknown Format"].copy()

    # derive Telco code from corrected number
    df["Telco"] = df["Corrected Phone Number"].apply(detect_telco_from_corrected_msisdn)

    # normalize Amount to numeric
    df["Amount"] = pd.to_numeric(df["Amount"], errors="coerce").fillna(0)

    return df

# ---------- Matching / adjustment loop ----------
def has_trigger_match(df, trigger_df):
    """Return True if any (Telco, Amount) in df exists in trigger list."""
    # Speed up by merging on Telco+Amount instead of row-by-row filter
    left = df[["Telco", "Amount"]].copy()
    right = trigger_df[["Telco", "Amount"]].copy()
    merged = left.merge(right, on=["Telco", "Amount"], how="inner")
    return not merged.empty

def adjust_trigger_matches(df, trigger_df):
    """Modify rows that match triggers by ±1 or ±2."""
    # Efficient join to find indices to tweak
    to_match = df.reset_index()[["index", "Telco", "Amount"]]
    trig = trigger_df[["Telco", "Amount"]]
    matched_idx = to_match.merge(trig, on=["Telco", "Amount"], how="inner")["index"].tolist()

    for i in matched_idx:
        change = random.choice([-2, -1, 1, 2])
        df.at[i, "Amount"] = df.at[i, "Amount"] + change
    return df

def distribute_difference(df, diff):
    """Distribute diff across random rows in ±1/2 chunks across many rows."""
    if diff == 0:
        return df

    direction = 1 if diff > 0 else -1
    remaining = abs(diff)

    indices = list(df.index)
    random.shuffle(indices)

    # Keep cycling until diff is consumed
    while remaining > 0:
        if not indices:
            indices = list(df.index)
            random.shuffle(indices)
        i = indices.pop()
        step = min(remaining, random.choice([1, 2]))
        df.at[i, "Amount"] = df.at[i, "Amount"] + (direction * step)
        remaining -= step

    return df

# ---------- Main pipeline ----------
def process_recharges():
    trigger_df = fetch_trigger_data()
    df = fetch_client_data()

    # preserve original total
    total_original = df["Amount"].sum()

    # round to nearest 5
    df["Amount"] = df["Amount"].apply(round_to_5).astype(int)


    # loop until no trigger-match AND total matches
    while has_trigger_match(df, trigger_df) or round(df["Amount"].sum()) != total_original:
        # GP special 820->815, 825->830
        df["Amount"] = df.apply(lambda r: apply_gp_special(r["Amount"], r["Telco"]), axis=1)

        # Business rules: <13 -> 0, 13..19 -> 20
        df["Amount"] = df["Amount"].apply(lambda x: 0 if x < 13 else (20 if x < 20 else x))

        # drop zero rows
        df = df[df["Amount"] != 0].copy()
        total_now = df["Amount"].sum()
        diff = round(total_original - total_now)
        if diff != 0:
            df = distribute_difference(df, diff)
        df = adjust_trigger_matches(df, trigger_df)

    # ---- Post-processing rules ----

    # Output columns & naming
    df["Operator Name"] = df["Telco"].apply(map_operator_name_from_code)
    df["Connection Type"] = "postpaid"

    # Final output selection
    out_cols = [
        "Corrected Phone Number",
        "Connection Type",
        "Operator Name",
        "Amount",
    ]
    df_out = df[out_cols].copy()

    # Save
    output_dir = os.path.join(os.path.dirname(os.path.dirname(__file__)), "outputs")
    os.makedirs(output_dir, exist_ok=True)
    output_file = os.path.join(output_dir, "adjusted_recharges.xlsx")
    df_out.to_excel(output_file, index=False)

    return output_file
