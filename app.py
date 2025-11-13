import streamlit as st
import pandas as pd
import numpy as np
from io import BytesIO
from datetime import datetime
from openpyxl import load_workbook
from openpyxl.styles import PatternFill


# ---------------------------------------------------------
#  STREAMLIT CONFIG
# ---------------------------------------------------------
st.set_page_config(page_title="Smart Entry Range (Top 15)", page_icon="📈", layout="wide")
st.title("📈 SMART ENTRY RANGE + LADDER + RR COLOR (Top 15)")


# ---------------------------------------------------------
#  UTIL FUNCTIONS
# ---------------------------------------------------------
def to_num(x):
    if pd.isna(x):
        return np.nan
    s = str(x).replace("Rp", "").replace("IDR", "").replace(",", "").replace(".JK", "")
    try:
        return float(s)
    except:
        return np.nan


def read_any(uploaded_file):
    name = uploaded_file.name.lower()
    if name.endswith(".csv"):
        try:
            return pd.read_csv(uploaded_file)
        except:
            uploaded_file.seek(0)
            return pd.read_csv(uploaded_file, sep=";")
    return pd.read_excel(uploaded_file)


def norm_cols(df):
    df.columns = [str(c).lower().strip() for c in df.columns]
    return df


def canonical_label(name):
    n = name.lower()
    if "1 week" in n or "1w" in n:
        return "ff1w"
    if "1 month" in n or "1m" in n:
        return "ff1m"
    if "bandar" in n:
        return "bandar"
    if "frequency" in n:
        return "frequency"
    if "high" in n and "volume" in n or "hvb" in n:
        return "hvb"
    if "reversal" in n or "revesal" in n:
        return "reversal"
    return "other"


def ceil(x, t):
    return np.ceil(x / t) * t


def floor(x, t):
    return np.floor(x / t) * t


# ---------------------------------------------------------
#  SIDEBAR
# ---------------------------------------------------------
with st.sidebar:
    st.markdown("### 📝 Petunjuk")
    st.markdown("""
    1. Upload **6 file** (CSV/XLSX):  
       - 1W Flow  
       - 1M Flow  
       - Bandar  
       - Frequency  
       - HVB  
       - Reversal  
    2. Pastikan ada kolom **ticker** (kolom pertama) & **price**  
    3. Klik **Proses**  
    4. Download Excel hasil analisa
    """)


# ---------------------------------------------------------
#  FILE UPLOADER
# ---------------------------------------------------------
uploaded_files = st.file_uploader(
    "⬆️ Upload 6 file:", accept_multiple_files=True
)

tick = 1
risk = {"Scalping": 0.01, "Intraday": 0.02, "Swing": 0.035}
rr_mult = {"Scalping": 2.5, "Intraday": 2.5, "Swing": 3.0}


# ---------------------------------------------------------
#  SMART RANGE CALCULATION
# ---------------------------------------------------------
def smart_range_row(r):
    cat = r["category"]
    px = r["price"]
    rng = max(px * 0.02, 5)

    if cat == "Scalping":
        low, high = ceil(px * 1.01, tick), ceil(px * 1.015, tick)
        et = "Breakout Range"
        stop = floor(low * (1 - risk[cat]), tick)

    elif cat == "Intraday":
        low, high = ceil(px * 0.99, tick), ceil(px * 1.01, tick)
        et = "Retest Range"
        stop = floor(low - 0.3 * rng, tick)

    else:
        low, high = ceil(px * 0.98, tick), ceil(px * 0.995, tick)
        et = "MA20 Pullback"
        stop = floor(low * (1 - risk[cat]), tick)

    mid = (low + high) / 2
    target = ceil(mid + (mid - stop) * rr_mult[cat], tick)
    rr = round((target - mid) / (mid - stop), 2) if (mid - stop) != 0 else np.nan
    ladder = f"40%@{int(low)} | 20%@{int(low + (high - low) * 0.33)} | 25%@{int(low + (high - low) * 0.66)} | 15%@{int(high)}"

    return pd.Series({
        "entry_low": low,
        "entry_high": high,
        "entry_mid": mid,
        "stop": stop,
        "target": target,
        "RR": rr,
        "entry_type": et,
        "ladder": ladder
    })


# ---------------------------------------------------------
#  COLOR RR IN EXCEL
# ---------------------------------------------------------
def color_rr_excel(df, sheet_name="Sheet1"):
    buf = BytesIO()

    with pd.ExcelWriter(buf, engine="openpyxl") as w:
        df.to_excel(w, index=False, sheet_name=sheet_name)

    buf.seek(0)
    wb = load_workbook(buf)
    ws = wb.active

    rr_col = None
    for i, cell in enumerate(ws[1], start=1):
        if cell.value == "RR":
            rr_col = i
            break

    if rr_col:
        for row in ws.iter_rows(min_row=2, min_col=rr_col, max_col=rr_col):
            for c in row:
                if c.value is None:
                    continue
                if c.value >= 2:
                    c.fill = PatternFill(start_color="C6EFCE", fill_type="solid")  # green
                elif c.value >= 1.5:
                    c.fill = PatternFill(start_color="FFF2CC", fill_type="solid")  # yellow
                else:
                    c.fill = PatternFill(start_color="F4CCCC", fill_type="solid")  # red

    out = BytesIO()
    wb.save(out)
    out.seek(0)
    return out


# ---------------------------------------------------------
#  MAIN PROCESS
# ---------------------------------------------------------
if st.button("🚀 Proses") and uploaded_files:

    dfs = []
    signals = {k: set() for k in ["ff1w", "ff1m", "bandar", "frequency", "hvb", "reversal"]}

    for f in uploaded_files:
        df = read_any(f)
        df = norm_cols(df)

        label = canonical_label(f.name)

        if "price" not in df.columns:
            continue

        first_col = df.columns[0]
        df["ticker"] = df[first_col].astype(str).str.upper().str.replace(".JK", "", regex=False)
        df["price"] = df["price"].map(to_num)

        dfs.append(df[["ticker", "price"]])

        if label in signals:
            signals[label] |= set(df["ticker"])

    if not dfs:
        st.error("❌ Tidak ada file yang memiliki kolom 'price'")
        st.stop()

    raw = pd.concat(dfs, ignore_index=True).dropna(subset=["ticker", "price"])
    agg = raw.groupby("ticker", as_index=False).agg({"price": "median"})

    sig = pd.DataFrame({"ticker": agg["ticker"]})
    for k in signals:
        sig[k] = sig["ticker"].isin(signals[k]).astype(int)

    sig["signal_count"] = sig[list(signals.keys())].sum(axis=1)

    def infer_cat(r):
        if r["frequency"] and r["hvb"]:
            return "Scalping"
        if r["frequency"] or r["hvb"]:
            return "Intraday"
        if r["ff1w"] or r["ff1m"] or r["bandar"] or r["reversal"]:
            return "Swing"
        return "Watchlist"

    sig["category"] = sig.apply(infer_cat, axis=1)
    base = sig.merge(agg, on="ticker", how="left")
    base = base[base["category"] != "Watchlist"].copy()

    plan = pd.concat([base, base.apply(smart_range_row, axis=1)], axis=1)
    plan["score"] = plan["signal_count"] + plan["RR"]

    top15 = plan.sort_values(["score", "RR"], ascending=[False, False]).head(15)

    st.success("✅ Selesai diproses!")
    st.subheader("📊 TOP 15 SMART ENTRY RANGE")
    st.dataframe(
        top15[["ticker", "category", "entry_type", "entry_low", "entry_high", "target", "stop", "RR"]],
        use_container_width=True
    )

    ts = datetime.now().strftime("%Y%m%d_%H%M")
    st.download_button("💾 Download Top15.xlsx", color_rr_excel(top15, "Top15"),
                       file_name=f"Top15_{ts}.xlsx")
    st.download_button("💾 Download All.xlsx", color_rr_excel(plan, "All"),
                       file_name=f"All_{ts}.xlsx")

else:
    st.info("Silakan upload file dan klik **Proses**.")
