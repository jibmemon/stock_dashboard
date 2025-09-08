## Seems working Code 6-9-25 
import streamlit as st
import sqlite3
import pandas as pd
import numpy as np
import plotly.express as px
from io import BytesIO
from datetime import datetime
import json

DB_FILE = "portfolio.db"

# ---------- DB helpers ----------
def init_db():
    conn = sqlite3.connect(DB_FILE)
    cur = conn.cursor()
    cur.execute("""
        CREATE TABLE IF NOT EXISTS users (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            username TEXT UNIQUE,
            password TEXT
        )
    """)
    cur.execute("""
        CREATE TABLE IF NOT EXISTS transactions (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            user_id INTEGER,
            tx_date TEXT,
            ticker TEXT,
            quantity REAL,
            price REAL,
            commission REAL,
            type TEXT,
            FOREIGN KEY(user_id) REFERENCES users(id)
        )
    """)
    cur.execute("""
        CREATE TABLE IF NOT EXISTS market_prices (
            user_id INTEGER,
            ticker TEXT,
            price REAL,
            updated TEXT,
            PRIMARY KEY(user_id,ticker)
        )
    """)
    conn.commit()
    conn.close()


def get_conn():
    return sqlite3.connect(DB_FILE)

# ---------- Portfolio calculation (FIFO realized) ----------
def calculate_portfolio(transactions: pd.DataFrame, market_prices: dict = None):
    cols = ["Ticker","Quantity","Avg Cost","Market Price","Market Value","Invested","Unrealized P/L","Realized P/L","Total P/L"]
    if transactions is None or transactions.empty:
        return pd.DataFrame(columns=cols), {"Total Invested":0.0,"Market Value":0.0,"Unrealized P/L":0.0,"Realized P/L":0.0,"Overall P/L":0.0}, pd.DataFrame()

    tx = transactions.copy()
    tx["Ticker"] = tx["Ticker"].astype(str).str.upper().str.strip()
    tx["Type"] = tx["Type"].astype(str).str.capitalize().str.strip()
    tx["Quantity"] = pd.to_numeric(tx["Quantity"], errors="coerce").fillna(0.0)
    tx["Price"] = pd.to_numeric(tx["Price"], errors="coerce").fillna(0.0)
    tx["Commission"] = pd.to_numeric(tx.get("Commission",0.0), errors="coerce").fillna(0.0)
    if "tx_date" in tx.columns:
        try:
            tx["tx_date"] = pd.to_datetime(tx["tx_date"])
            tx = tx.sort_values("tx_date").reset_index(drop=True)
        except Exception:
            tx = tx.reset_index(drop=True)
    else:
        tx = tx.reset_index(drop=True)

    holdings = {}
    ledger_rows = []

    for _, r in tx.iterrows():
        t = r["Ticker"]
        qty = float(r["Quantity"])
        px = float(r["Price"])
        comm = float(r["Commission"])
        typ = r["Type"]
        tx_date = r.get("tx_date", None)

        if t not in holdings:
            holdings[t] = {"lots": [], "realized": 0.0, "last_price": None}

        if pd.notna(px) and px != 0:
            holdings[t]["last_price"] = px

        realized = 0.0
        if typ == "Buy":
            comm_per_share = comm / qty if qty != 0 else 0.0
            cost_per_share = px + comm_per_share
            holdings[t]["lots"].append([qty, cost_per_share])
            ledger_qty = qty
        elif typ == "Sell":
            remaining = qty
            proceeds = px * qty - comm
            cost_removed = 0.0
            while remaining > 0 and holdings[t]["lots"]:
                lot_qty, lot_cost = holdings[t]["lots"][0]
                take = min(remaining, lot_qty)
                cost_removed += take * lot_cost
                lot_qty -= take
                remaining -= take
                if lot_qty <= 1e-9:
                    holdings[t]["lots"].pop(0)
                else:
                    holdings[t]["lots"][0][0] = lot_qty
            realized = proceeds - cost_removed
            holdings[t]["realized"] += realized
            ledger_qty = -qty
        else:
            ledger_qty = qty

        ledger_rows.append({
            "tx_date": tx_date,
            "Ticker": t,
            "Type": typ,
            "Quantity": ledger_qty,
            "Price": px,
            "Commission": comm,
            "Realized P/L": round(realized, 2)
        })

    rows = []
    for t, d in holdings.items():
        lots = d["lots"]
        total_qty = sum(l[0] for l in lots)
        invested = sum(l[0] * l[1] for l in lots)
        avg_cost = (invested / total_qty) if total_qty > 0 else 0.0
        market_price = d["last_price"] if (d["last_price"] is not None and d["last_price"] > 0) else avg_cost

        if market_prices and t in market_prices:
            try:
                market_price = float(market_prices[t])
            except Exception:
                pass

        market_value = total_qty * market_price
        unreal = market_value - invested
        realized = d["realized"]
        total_pl = unreal + realized
        rows.append({
            "Ticker": t,
            "Quantity": round(total_qty, 2),
            "Avg Cost": round(avg_cost, 2),
            "Market Price": round(market_price, 2),
            "Market Value": round(market_value, 2),
            "Invested": round(invested, 2),
            "Unrealized P/L": round(unreal, 2),
            "Realized P/L": round(realized, 2),
            "Total P/L": round(total_pl, 2)
        })

    pf = pd.DataFrame(rows, columns=cols)
    for c in cols:
        if c not in pf.columns:
            pf[c] = []

    total_invested = float(pf["Invested"].sum()) if not pf.empty else 0.0
    total_market = float(pf["Market Value"].sum()) if not pf.empty else 0.0
    overall_unreal = float(pf["Unrealized P/L"].sum()) if not pf.empty else 0.0
    overall_real = float(pf["Realized P/L"].sum()) if not pf.empty else 0.0
    overall_total = overall_unreal + overall_real
    summary = {
        "Total Invested": round(total_invested, 2),
        "Market Value": round(total_market, 2),
        "Unrealized P/L": round(overall_unreal, 2),
        "Realized P/L": round(overall_real, 2),
        "Overall P/L": round(overall_total, 2)
    }

    ledger_df = pd.DataFrame(ledger_rows)
    if not ledger_df.empty:
        ledger_df = ledger_df.sort_values("tx_date").reset_index(drop=True)

    return pf, summary, ledger_df

# ---------- Export helpers ----------
def to_csv_bytes(df: pd.DataFrame):
    return df.to_csv(index=False).encode("utf-8")

def to_xlsx_bytes(df: pd.DataFrame):
    buff = BytesIO()
    with pd.ExcelWriter(buff, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Ledger")
    buff.seek(0)
    return buff.read()

# ---------- Utilities ----------
def parse_market_json_text(raw_text: str):
    try:
        obj = json.loads(raw_text)
    except Exception as e:
        return None, f"Invalid JSON: {e}"
    mapping = {}
    if isinstance(obj, dict):
        for k, v in obj.items():
            try:
                mapping[str(k).upper().strip()] = float(v)
            except Exception:
                continue
    elif isinstance(obj, list):
        for item in obj:
            if not isinstance(item, dict):
                continue
            key = None
            for cand in ("ticker","Ticker","symbol","Symbol","t"):
                if cand in item:
                    key = item[cand]
                    break
            price = None
            for cand in ("price","Price","last_price","market_price","MarketPrice"):
                if cand in item:
                    price = item[cand]
                    break
            if key is None or price is None:
                ks = list(item.keys())
                if len(ks) >= 2:
                    key = item.get(ks[0])
                    price = item.get(ks[1])
            if key is not None and price is not None:
                try:
                    mapping[str(key).upper().strip()] = float(price)
                except Exception:
                    continue
    else:
        return None, "Unsupported JSON structure. Provide a dict or list of {ticker,price} objects."
    if not mapping:
        return None, "No valid ticker->price pairs found."
    return mapping, None

# ---------- App ----------
def main():
    st.set_page_config(page_title="Portfolio Dashboard", layout="wide")
    st.title("📊 Portfolio Dashboard v 11-6925-F by Jibran A. Memon")

    init_db()
    conn = get_conn()
    cur = conn.cursor()

    # --- Authentication ---
    st.sidebar.header("Account")
    mode = st.sidebar.selectbox("Mode", ["Login", "Register"]) 
    if mode == "Register":
        username = st.sidebar.text_input("New username", key="reg_user")
        password = st.sidebar.text_input("New password", type="password", key="reg_pass")
        if st.sidebar.button("Create account"):
            if not username or not password:
                st.sidebar.error("Provide username & password")
            else:
                try:
                    cur.execute("INSERT INTO users(username,password) VALUES(?,?)", (username, password))
                    conn.commit()
                    st.sidebar.success("Registered. Switch to Login.")
                except sqlite3.IntegrityError:
                    st.sidebar.error("Username exists.")
        st.stop()

    st.sidebar.subheader("Login")
    user = st.sidebar.text_input("Username", key="login_user")
    pwd = st.sidebar.text_input("Password", type="password", key="login_pass")
    if st.sidebar.button("Login"):
        row = cur.execute("SELECT id,username FROM users WHERE username=? AND password=?", (user, pwd)).fetchone()
        if row:
            st.session_state["user_id"] = row[0]
            st.session_state["username"] = row[1]
            st.sidebar.success(f"Welcome {row[1]}")
        else:
            st.sidebar.error("Invalid credentials")

    if "user_id" not in st.session_state:
        st.info("Please login or register (sidebar).")
        conn.close()
        return

    st.sidebar.markdown(f"👤 **{st.session_state['username']}**")
    if st.sidebar.button("Logout"):
        st.session_state.pop("user_id", None)
        st.session_state.pop("username", None)
        st.rerun()

    # --- Market rates import (JSON) ---
    st.sidebar.header("Market Rates (JSON)")

    # Offer downloadable template: try to generate from user's tickers (DB), else provide sample
    user_tickers = [r[0] for r in cur.execute("SELECT DISTINCT UPPER(ticker) FROM transactions WHERE user_id=?", (st.session_state["user_id"],)).fetchall()]
    if user_tickers:
        sample_mapping = {tk: None for tk in user_tickers}
    else:
        sample_mapping = {"OGDC": 95.5, "HBL": 102.3, "ENGRO": 230.75}

    if st.sidebar.button("📥 Download market_rates_template.json"):
        tmp = json.dumps(sample_mapping, indent=2)
        st.sidebar.download_button("Download JSON", tmp.encode("utf-8"), "market_rates_template.json", "application/json")

    json_file = st.sidebar.file_uploader("Upload JSON (ticker->price)", type=["json"], key="market_rates_file")
    uploaded_market_rates = None
    if json_file is not None:
        try:
            raw = json_file.read()
            if isinstance(raw, bytes):
                raw = raw.decode("utf-8")
            mapping, err = parse_market_json_text(raw)
            if err:
                st.sidebar.error(err)
            else:
                uploaded_market_rates = mapping
                st.sidebar.success("Market rates parsed successfully (preview below)")
                st.sidebar.dataframe(pd.DataFrame(list(mapping.items()), columns=["Ticker","Price"]))
                if st.sidebar.button("Apply rates (temporary)"):
                    st.session_state["market_rates_tmp"] = mapping
                    st.sidebar.success("Applied rates to session.")
                    st.rerun()
                if st.sidebar.button("Save rates to DB"):
                    now = datetime.now().isoformat()
                    for tk, pr in mapping.items():
                        try:
                            cur.execute("INSERT OR REPLACE INTO market_prices (user_id,ticker,price,updated) VALUES (?,?,?,?)", (st.session_state["user_id"], tk.upper().strip(), float(pr), now))
                        except Exception as e:
                            st.sidebar.error(f"Failed to save {tk}: {e}")
                    conn.commit()
                    if "market_rates_tmp" in st.session_state:
                        st.session_state.pop("market_rates_tmp")
                    st.sidebar.success("Saved rates to DB.")
                    st.rerun()
        except Exception as e:
            st.sidebar.error(f"Failed to read JSON: {e}")

    # Load DB-saved rates and merge with session tmp (session overrides DB)
    db_rates = dict(cur.execute("SELECT ticker, price FROM market_prices WHERE user_id=?", (st.session_state["user_id"],)).fetchall())
    final_rates = {k.upper().strip(): float(v) for k, v in db_rates.items()} if db_rates else {}
    tmp = st.session_state.get("market_rates_tmp")
    if tmp:
        for k, v in tmp.items():
            final_rates[k.upper().strip()] = float(v)

    # --- Transaction form ---
    st.subheader("➕ Add Transaction")
    with st.form("tx_form", clear_on_submit=True):
        tx_date = st.date_input("Date", value=datetime.today())
        c1, c2, c3 = st.columns([2,1,1])
        ticker = c1.text_input("Ticker (e.g. OGDC)").upper().strip()
        quantity = c2.number_input("Quantity", min_value=0.0, value=1.0, step=1.0, format="%.2f")
        price = c3.number_input("Price (per share)", min_value=0.0, value=0.0, step=0.01, format="%.2f")
        c4, c5 = st.columns([1,1])
        commission = c4.number_input("Commission (total)", min_value=0.0, value=0.0, step=0.01, format="%.2f")
        tx_type = c5.selectbox("Type", ["Buy", "Sell"])
        submit = st.form_submit_button("Save")
        if submit:
            if not ticker:
                st.error("Ticker required")
            else:
                cur.execute(
                    "INSERT INTO transactions (user_id, tx_date, ticker, quantity, price, commission, type) VALUES (?,?,?,?,?,?,?)",
                    (st.session_state["user_id"], str(tx_date), ticker, float(quantity), float(price), float(commission), tx_type)
                )
                conn.commit()
                st.success("Transaction saved")
                st.rerun()

    # --- Import Transactions (CSV/Excel) ---
    st.subheader("📤 Import Transactions (CSV/Excel)")
    # Template download for transactions
    template_df = pd.DataFrame(columns=["tx_date","ticker","quantity","price","commission","type"])
    tcol1, tcol2 = st.columns([1,1])
    with tcol1:
        st.download_button("📥 Download Template (CSV)", template_df.to_csv(index=False).encode("utf-8"), "transactions_template.csv", "text/csv")
    with tcol2:
        try:
            buff = BytesIO()
            with pd.ExcelWriter(buff, engine="openpyxl") as writer:
                template_df.to_excel(writer, index=False, sheet_name="Template")
            buff.seek(0)
            st.download_button("📥 Download Template (Excel)", buff.read(), "transactions_template.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        except Exception:
            st.warning("Install openpyxl to enable Excel template download.")

    imp_file = st.file_uploader("Upload transactions file (CSV or Excel)", type=["csv","xlsx"], key="imp_file")
    if imp_file is not None:
        try:
            if imp_file.name.lower().endswith(".csv"):
                imp_df = pd.read_csv(imp_file)
            else:
                imp_df = pd.read_excel(imp_file)

            # Auto-map columns
            col_map = {
                "date": "tx_date", "tx_date": "tx_date", "transaction_date": "tx_date",
                "ticker": "ticker", "symbol": "ticker", "stock": "ticker",
                "quantity": "quantity", "qty": "quantity", "shares": "quantity",
                "price": "price", "rate": "price",
                "commission": "commission", "brokerage": "commission", "fee": "commission",
                "type": "type", "transaction_type": "type", "action": "type"
            }
            new_cols = {}
            for c in imp_df.columns:
                key = c.strip().lower()
                if key in col_map:
                    new_cols[c] = col_map[key]
            imp_df = imp_df.rename(columns=new_cols)

            st.write("### Preview Uploaded Data (after mapping)")
            st.dataframe(imp_df.head())

            required_cols = {"tx_date","ticker","quantity","price","commission","type"}
            if not required_cols.issubset(set(imp_df.columns)):
                st.error(f"Missing required columns after mapping. Needed: {required_cols}")
            else:
                if st.button("✅ Import into Database", key="import_confirm"):
                    inserted, skipped = 0, 0
                    for _, r in imp_df.iterrows():
                        try:
                            tx_date = str(r["tx_date"]) if pd.notna(r["tx_date"]) else ""
                            ticker = str(r["ticker"]).upper().strip()
                            qty = float(r["quantity"]) if pd.notna(r["quantity"]) else 0.0
                            price = float(r["price"]) if pd.notna(r["price"]) else 0.0
                            comm = float(r.get("commission", 0)) if pd.notna(r.get("commission", 0)) else 0.0
                            tx_type = str(r["type"]).capitalize().strip()

                            # duplicate check
                            cur.execute(
                                "SELECT COUNT(*) FROM transactions WHERE user_id=? AND tx_date=? AND ticker=? AND quantity=? AND price=? AND type=?",
                                (st.session_state["user_id"], tx_date, ticker, qty, price, tx_type)
                            )
                            exists = cur.fetchone()[0]

                            if exists == 0:
                                cur.execute(
                                    "INSERT INTO transactions (user_id, tx_date, ticker, quantity, price, commission, type) VALUES (?,?,?,?,?,?,?)",
                                    (st.session_state["user_id"], tx_date, ticker, qty, price, comm, tx_type)
                                )
                                inserted += 1
                            else:
                                skipped += 1
                        except Exception as e:
                            st.warning(f"Skipped row due to error: {e}")

                    conn.commit()
                    st.success(f"✅ Import completed: {inserted} new, {skipped} skipped as duplicates.")
                    st.rerun()
        except Exception as e:
            st.error(f"Failed to read file: {e}")

    # --- Load transactions ---
    tx_df = pd.read_sql_query(
        "SELECT tx_date, ticker as Ticker, quantity as Quantity, price as Price, commission as Commission, type as Type FROM transactions WHERE user_id=? ORDER BY tx_date",
        conn, params=(st.session_state["user_id"],)
    )

    # --- Compute portfolio + ledger ---
    pf, summary, ledger_df = calculate_portfolio(tx_df, final_rates)

    # --- Summary ---
    st.subheader("Portfolio Summary")
    total_inv = summary.get("Total Invested", 0.0)
    total_mv = summary.get("Market Value", 0.0)
    unreal = summary.get("Unrealized P/L", 0.0)
    realized = summary.get("Realized P/L", 0.0)
    overall = summary.get("Overall P/L", unreal + realized)
    pl_color = "green" if overall >= 0 else "red"

    st.markdown(f"""
    **Total Invested:** Rs {total_inv:,.2f}  

    **Market Value:** Rs {total_mv:,.2f}  

    **Unrealized P/L:** <span style='color:{"green" if unreal>=0 else "red"};'>Rs {unreal:,.2f}</span>  

    **Realized P/L:** <span style='color:{"green" if realized>=0 else "red"};'>Rs {realized:,.2f}</span>  

    **Overall:** <span style='color:{pl_color};'><b>Rs {overall:,.2f}</b></span>
    """, unsafe_allow_html=True)

    # --- Charts ---
    if not pf.empty:
        c1, c2 = st.columns(2)
        with c1:
            st.subheader("Allocation (Pie)")
            alloc = pf[pf["Market Value"] > 0][["Ticker","Market Value"]]
            if not alloc.empty:
                fig = px.pie(alloc, names="Ticker", values="Market Value", hole=0.35, title="Allocation by Market Value")
                fig.update_traces(textposition="outside", textinfo="percent+label")
                st.plotly_chart(fig, use_container_width=True)
        with c2:
            st.subheader("P/L by Ticker")
            pl_df = pf.melt(id_vars=["Ticker"], value_vars=["Unrealized P/L","Realized P/L"])
            fig2 = px.bar(pl_df, x="Ticker", y="value", color="variable", barmode="group", title="P/L Distribution")
            st.plotly_chart(fig2, use_container_width=True)
    else:
        st.info("No holdings yet. Add buy transactions to populate portfolio.")

    # --- Holdings table ---
    st.subheader("Holdings (Unrealized & Realized)")
    if not pf.empty:
        fmt_map = {
            "Quantity":"{:.2f}", "Avg Cost":"{:.2f}", "Market Price":"{:.2f}", "Market Value":"{:.2f}",
            "Invested":"{:.2f}", "Unrealized P/L":"{:.2f}", "Realized P/L":"{:.2f}", "Total P/L":"{:.2f}"
        }
        def color_pl(v):
            try:
                vv = float(v)
                return "color: green" if vv > 0 else "color: red" if vv < 0 else ""
            except Exception:
                return ""
        sty = pf.style.format(fmt_map).applymap(color_pl, subset=[c for c in pf.columns if "P/L" in c])
        st.dataframe(sty, use_container_width=True)
    else:
        st.info("No holdings to display.")

    # --- Drilldown ---
    tickers = list(pf["Ticker"].unique()) if ("Ticker" in pf.columns and not pf.empty) else []
    if tickers:
        st.subheader("🔍 Drilldown")
        selected = st.selectbox("Select ticker to view transactions", [""] + tickers)
        if selected:
            st.write(f"Transactions for {selected}:")
            st.dataframe(tx_df[tx_df["Ticker"] == selected].style.format({"Quantity":"{:.2f}","Price":"{:.2f}","Commission":"{:.2f}"}), use_container_width=True)

    # --- Ledger & downloads ---
    st.subheader("Recent Transactions (Ledger)")
    if not ledger_df.empty:
        st.dataframe(ledger_df.tail(20).style.format({"Quantity":"{:.2f}","Price":"{:.2f}","Commission":"{:.2f}","Realized P/L":"{:.2f}"}), use_container_width=True)

        csv_bytes = to_csv_bytes(ledger_df)
        st.download_button("📥 Download Ledger (CSV)", csv_bytes, "ledger.csv", "text/csv")

        try:
            xlsx_bytes = to_xlsx_bytes(ledger_df)
            st.download_button("📥 Download Ledger (Excel)", xlsx_bytes, "ledger.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        except Exception:
            st.warning("Excel export unavailable — install openpyxl (`pip install openpyxl`) to enable this feature.")
    else:
        st.info("No ledger entries yet.")

    conn.close()

if __name__ == "__main__":
    main()
