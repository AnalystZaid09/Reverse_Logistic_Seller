import streamlit as st
import pandas as pd
import io

st.set_page_config(
    page_title="Amazon Reverse Logistic Seller Report",
    page_icon="📦",
    layout="wide"
)

# ── Custom CSS ────────────────────────────────────────────────────────────────
st.markdown("""
<style>
    .main-header {
        background: linear-gradient(90deg, #FF9900, #232F3E);
        padding: 18px 24px;
        border-radius: 10px;
        color: white;
        margin-bottom: 20px;
    }
    .main-header h1 { margin: 0; font-size: 26px; }
    .main-header p  { margin: 4px 0 0; font-size: 13px; opacity: 0.85; }

    .metric-card {
        background: #f8f9fa;
        border: 1px solid #e0e0e0;
        border-radius: 8px;
        padding: 14px 18px;
        text-align: center;
    }
    .metric-card .value { font-size: 22px; font-weight: 700; color: #232F3E; }
    .metric-card .label { font-size: 12px; color: #666; margin-top: 2px; }

    .stDownloadButton > button {
        background-color: #FF9900 !important;
        color: white !important;
        border: none !important;
        border-radius: 6px !important;
        font-weight: 600 !important;
    }
    .stDownloadButton > button:hover {
        background-color: #e68900 !important;
    }
    .step-label {
        font-size: 12px;
        font-weight: 700;
        color: #FF9900;
        text-transform: uppercase;
        letter-spacing: 0.5px;
        margin-bottom: 4px;
    }
</style>
""", unsafe_allow_html=True)

# ── Header ────────────────────────────────────────────────────────────────────
st.markdown("""
<div class="main-header">
    <h1>📦 Amazon Reverse Logistic Seller Report Generator</h1>
    <p>Upload your source files to auto-generate Orders, Refunds, Returns & Brand Logistics reports</p>
</div>
""", unsafe_allow_html=True)

# ── Helper functions ──────────────────────────────────────────────────────────
def to_excel_bytes(dfs: dict) -> bytes:
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        for sheet, df in dfs.items():
            df.to_excel(writer, sheet_name=sheet[:31], index=False)
    return buf.getvalue()

def to_csv_bytes(df: pd.DataFrame) -> bytes:
    return df.to_csv(index=False).encode("utf-8")

def download_row(df, csv_name, xlsx_name, sheet_name, key_prefix):
    c1, c2 = st.columns(2)
    with c1:
        st.download_button(
            "⬇️ Download CSV",
            to_csv_bytes(df),
            csv_name, "text/csv",
            key=f"{key_prefix}_csv",
            use_container_width=True
        )
    with c2:
        st.download_button(
            "⬇️ Download Excel",
            to_excel_bytes({sheet_name: df}),
            xlsx_name,
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            key=f"{key_prefix}_xlsx",
            use_container_width=True
        )

# ── Sidebar – File Uploaders ──────────────────────────────────────────────────
with st.sidebar:
    st.markdown("## 📁 Upload Files")
    st.markdown("All **4 files** are required.")
    st.markdown("---")

    st.markdown('<div class="step-label">Step 1 – Transaction Data</div>', unsafe_allow_html=True)
    transaction_file = st.file_uploader("Unified Transaction Report (CSV)", type=["csv"], key="txn")

    st.markdown('<div class="step-label">Step 2 – Returns Reconciliation</div>', unsafe_allow_html=True)
    returns_file = st.file_uploader("QWTT Returns Reconciliation (CSV)", type=["csv"], key="ret")

    st.markdown('<div class="step-label">Step 3 – Product Master</div>', unsafe_allow_html=True)
    pm_file = st.file_uploader("PM Master File (XLSX)", type=["xlsx"], key="pm")

    st.markdown('<div class="step-label">Step 4 – Working Sheet</div>', unsafe_allow_html=True)
    ws_file = st.file_uploader("Working Sheet 2 (XLSX)", type=["xlsx"], key="ws")

    st.markdown("---")
    all_uploaded = all([transaction_file, returns_file, pm_file, ws_file])
    if all_uploaded:
        st.success("✅ All files uploaded!")
    else:
        missing = []
        if not transaction_file: missing.append("Transaction CSV")
        if not returns_file:     missing.append("Returns CSV")
        if not pm_file:          missing.append("PM Master XLSX")
        if not ws_file:          missing.append("Working Sheet XLSX")
        for m in missing:
            st.warning(f"⚠️ Missing: {m}")

# ── Main Processing ───────────────────────────────────────────────────────────
if all_uploaded:
    with st.spinner("⚙️ Processing all files — please wait…"):
        try:
            # ── 1. Load Transaction CSV ──────────────────────────────────────
            df = pd.read_csv(
                transaction_file,
                skiprows=13,
                thousands=",",
                low_memory=False,
            )

            # ── 2. Orders Pivot ──────────────────────────────────────────────
            df_orders = df[df["type"] == "Order"].copy()
            df_orders = df_orders[df_orders["product sales"] != 0]
            df_orders = df_orders.sort_values("order id", ascending=True)
            df_orders["order id"] = df_orders["order id"].astype(str)
            df_orders["Sku"]      = df_orders["Sku"].astype(str)
            df_orders["Con"]      = df_orders["order id"] + df_orders["Sku"]

            pivot_orders = pd.pivot_table(
                df_orders,
                index="Con",
                values=["quantity", "total"],
                aggfunc="sum",
                margins=True,
                margins_name="Grand Total",
            ).reset_index()
            pivot_orders.columns.name = None
            pivot_orders = pivot_orders.sort_index()
            pivot_orders["total"] = pivot_orders["total"].round(2)

            # ── 3. Refunds Pivot ─────────────────────────────────────────────
            df_refunds = df[df["type"] == "Refund"].copy()
            df_refunds = df_refunds[df_refunds["product sales"] != 0]
            df_refunds = df_refunds.sort_values("order id", ascending=True)
            df_refunds["order id"] = df_refunds["order id"].astype(str)
            df_refunds["Sku"]      = df_refunds["Sku"].astype(str)
            df_refunds["Con"]      = df_refunds["order id"] + df_refunds["Sku"]

            pivot_refunds = pd.pivot_table(
                df_refunds,
                index="Con",
                values=["quantity", "total"],
                aggfunc="sum",
                margins=True,
                margins_name="Grand Total",
            ).reset_index()
            pivot_refunds.columns.name = None
            pivot_refunds = pivot_refunds.sort_index()
            pivot_refunds["total"] = pivot_refunds["total"].round(2)

            # ── 4. Returns Reconciliation ────────────────────────────────────
            df_returns = pd.read_csv(returns_file, low_memory=False)

            # Select columns & deduplicate
            df_sel = df_returns[["Customer Order ID", "Shipment ID", "mSKU", "Units"]].copy()
            df_sel = df_sel.drop_duplicates(
                subset=["Customer Order ID", "Shipment ID", "mSKU", "Units"],
                keep="first"
            ).reset_index(drop=True)

            df_sel = df_sel.rename(columns={"mSKU": "Sku"})

            # Con key
            df_sel["Customer Order ID"] = df_sel["Customer Order ID"].astype(str)
            df_sel["Sku"]               = df_sel["Sku"].astype(str)
            df_sel["Con"]               = df_sel["Customer Order ID"] + df_sel["Sku"]

            # Merge return-date
            df_returns["Customer Order ID"] = df_returns["Customer Order ID"].astype(str)
            df_sel = df_sel.merge(
                df_returns[["Customer Order ID", "Pick -up date"]],
                on="Customer Order ID", how="left"
            ).rename(columns={"Pick -up date": "return-date"})

            # Sort & deduplicate
            df_sel = (
                df_sel
                .sort_values("return-date", na_position="last")
                .drop_duplicates(
                    subset=["Customer Order ID", "Shipment ID", "Sku", "Units"],
                    keep="first"
                )
                .reset_index(drop=True)
            )

            # Merge ASIN from returns (dedup by mSKU)
            df_returns["mSKU"] = df_returns["mSKU"].astype(str)
            df_ret_dedup_sku   = df_returns.drop_duplicates(subset="mSKU", keep="first")
            df_sel = df_sel.merge(
                df_ret_dedup_sku[["mSKU", "ASIN"]],
                left_on="Sku", right_on="mSKU", how="left"
            ).rename(columns={"ASIN": "asin"}).drop(columns=["mSKU"])

            # Merge FNSKU (SKU column, dedup by ASIN)
            df_returns["ASIN"] = df_returns["ASIN"].astype(str)
            df_sel["asin"]     = df_sel["asin"].astype(str)
            df_ret_dedup_asin  = df_returns.drop_duplicates(subset="ASIN", keep="first")
            df_sel = df_sel.merge(
                df_ret_dedup_asin[["ASIN", "SKU"]],
                left_on="asin", right_on="ASIN", how="left"
            ).rename(columns={"SKU": "fnsku"}).drop(columns=["ASIN"])

            # ── 5. PM – Product Name ─────────────────────────────────────────
            pm = pd.read_excel(pm_file)
            pm_lookup = pm.iloc[:, [0, 7]].drop_duplicates().copy()
            pm_lookup.columns = ["ASIN", "Product Name"]
            pm_lookup["ASIN"] = pm_lookup["ASIN"].astype(str)

            df_sel = df_sel.merge(
                pm_lookup, left_on="asin", right_on="ASIN", how="left"
            ).drop(columns=["ASIN"])

            df_sel["fulfillment-center-id"] = "QWTT"

            # ── 6. Working Sheet – Return Type ───────────────────────────────
            ws = pd.read_excel(ws_file, sheet_name="Bluk Return Upload Snaphire")
            ws_lookup = ws.iloc[:, [0, 6]].drop_duplicates().copy()
            ws_lookup.columns = ["Order ID", "Return Type"]
            ws_lookup["Order ID"] = ws_lookup["Order ID"].astype(str)

            df_sel = df_sel.merge(
                ws_lookup, left_on="Customer Order ID", right_on="Order ID", how="left"
            ).drop(columns=["Order ID"])

            # ── 7. Merge Order Payment ───────────────────────────────────────
            pivot_orders["Con"] = pivot_orders["Con"].astype(str)
            df_sel["Con"]       = df_sel["Con"].astype(str)
            df_sel = df_sel.merge(pivot_orders, on="Con", how="left")
            df_sel = df_sel.rename(columns={"total": "Order Payment"})

            # ── 8. Merge Refund Payment ──────────────────────────────────────
            pivot_refunds = pivot_refunds.rename(columns={"total": "Refund Payment"})
            pivot_refunds["Con"] = pivot_refunds["Con"].astype(str)
            df_sel = df_sel.merge(pivot_refunds, on="Con", how="left")

            # Drop duplicate quantity columns
            drop_cols = [c for c in ["quantity_x", "quantity_y"] if c in df_sel.columns]
            df_sel = df_sel.drop(columns=drop_cols)

            # ── 9. Reverse Logistic Charges (exact notebook logic) ───────────
            df_sel["Reverse Logistic Charges"] = (
                df_sel["Order Payment"] + df_sel["Refund Payment"]
            )

            # Step 1: Order Payment NaN → zero BOTH
            df_sel.loc[
                df_sel["Order Payment"].isna(),
                ["Order Payment", "Refund Payment"]
            ] = 0

            # Step 2: Refund Payment NaN → zero BOTH
            df_sel.loc[
                df_sel["Refund Payment"].isna(),
                ["Refund Payment", "Order Payment"]
            ] = 0

            # Ensure numeric & recalculate
            df_sel["Order Payment"]  = pd.to_numeric(df_sel["Order Payment"],  errors="coerce").fillna(0)
            df_sel["Refund Payment"] = pd.to_numeric(df_sel["Refund Payment"], errors="coerce").fillna(0)
            df_sel["Reverse Logistic Charges"] = (
                df_sel["Order Payment"] + df_sel["Refund Payment"]
            )

            # Scale positive charges × 25%
            mask = df_sel["Reverse Logistic Charges"] > 0
            df_sel.loc[mask, "Reverse Logistic Charges"] = (
                df_sel.loc[mask, "Reverse Logistic Charges"] * 0.25
            )

            # ── 10. PM – Brand & Brand Manager ──────────────────────────────
            pm["ASIN"]     = pm["ASIN"].astype(str).str.strip()
            df_sel["asin"] = df_sel["asin"].astype(str).str.strip()
            lookup_pm = pm[["ASIN", "Brand", "Brand Manager"]].copy()

            df_sel = df_sel.merge(
                lookup_pm, left_on="asin", right_on="ASIN", how="left"
            )
            df_sel.drop(columns=["ASIN"], inplace=True, errors="ignore")

            # ── 11. Brand-wise Reverse Logistics Pivot ───────────────────────
            pivot_brand = pd.pivot_table(
                df_sel,
                index="Brand",
                values="Reverse Logistic Charges",
                aggfunc="sum",
                margins=True,
                margins_name="Grand Total",
            ).reset_index()
            pivot_brand.columns.name = None
            pivot_brand["Reverse Logistic Charges"] = pivot_brand["Reverse Logistic Charges"].round(2)

            processing_ok = True

        except Exception as e:
            st.error(f"❌ Processing error: {e}")
            import traceback
            st.code(traceback.format_exc())
            processing_ok = False

    # ── Display Results ───────────────────────────────────────────────────────
    if processing_ok:
        st.success("✅ All reports generated successfully!")

        # Summary metrics
        st.markdown("### 📊 Summary")
        m1, m2, m3, m4 = st.columns(4)
        with m1:
            st.markdown(f"""<div class="metric-card">
                <div class="value">{len(pivot_orders)-1:,}</div>
                <div class="label">Order Rows</div>
            </div>""", unsafe_allow_html=True)
        with m2:
            st.markdown(f"""<div class="metric-card">
                <div class="value">{len(pivot_refunds)-1:,}</div>
                <div class="label">Refund Rows</div>
            </div>""", unsafe_allow_html=True)
        with m3:
            st.markdown(f"""<div class="metric-card">
                <div class="value">{len(df_sel):,}</div>
                <div class="label">Return Rows</div>
            </div>""", unsafe_allow_html=True)
        with m4:
            total_rlc = df_sel["Reverse Logistic Charges"].sum()
            st.markdown(f"""<div class="metric-card">
                <div class="value">₹{total_rlc:,.2f}</div>
                <div class="label">Total Reverse Logistics</div>
            </div>""", unsafe_allow_html=True)

        st.markdown("---")

        # Tabs
        tab1, tab2, tab3, tab4 = st.tabs([
            "📋 Orders Pivot",
            "↩️ Refunds Pivot",
            "🔄 Returns Analysis",
            "🏷️ Brand Reverse Logistics"
        ])

        with tab1:
            st.subheader(f"Orders Pivot  ·  {len(pivot_orders)-1:,} rows + Grand Total")
            st.dataframe(pivot_orders, use_container_width=True, height=420)
            download_row(pivot_orders, "pivot_orders.csv", "pivot_orders.xlsx",
                         "Orders Pivot", "ord")

        with tab2:
            st.subheader(f"Refunds Pivot  ·  {len(pivot_refunds)-1:,} rows + Grand Total")
            st.dataframe(pivot_refunds, use_container_width=True, height=420)
            download_row(pivot_refunds, "pivot_refunds.csv", "pivot_refunds.xlsx",
                         "Refunds Pivot", "ref")

        with tab3:
            st.subheader(f"Returns Analysis  ·  {len(df_sel):,} rows")

            fc1, fc2, fc3 = st.columns(3)
            with fc1:
                brands = ["All"] + sorted(df_sel["Brand"].dropna().unique().tolist())
                sel_brand = st.selectbox("Filter by Brand", brands, key="f_brand")
            with fc2:
                rt_vals = ["All"] + sorted(df_sel["Return Type"].dropna().unique().tolist())
                sel_rt = st.selectbox("Filter by Return Type", rt_vals, key="f_rt")
            with fc3:
                bm_vals = ["All"] + sorted(df_sel["Brand Manager"].dropna().unique().tolist())
                sel_bm = st.selectbox("Filter by Brand Manager", bm_vals, key="f_bm")

            view = df_sel.copy()
            if sel_brand != "All": view = view[view["Brand"] == sel_brand]
            if sel_rt    != "All": view = view[view["Return Type"] == sel_rt]
            if sel_bm    != "All": view = view[view["Brand Manager"] == sel_bm]

            st.caption(f"Showing {len(view):,} of {len(df_sel):,} rows")
            st.dataframe(view, use_container_width=True, height=420)
            download_row(df_sel, "returns_analysis.csv", "returns_analysis.xlsx",
                         "Returns Analysis", "ret")

        with tab4:
            st.subheader("Brand-wise Reverse Logistic Charges")
            st.dataframe(pivot_brand, use_container_width=True, height=480)
            download_row(pivot_brand, "brand_reverse_logistics.csv",
                         "brand_reverse_logistics.xlsx",
                         "Brand Reverse Logistics", "brnd")

        # Download All
        st.markdown("---")
        st.markdown("### 📥 Download All Reports in One File")
        all_xlsx = to_excel_bytes({
            "Orders Pivot":            pivot_orders,
            "Refunds Pivot":           pivot_refunds,
            "Returns Analysis":        df_sel,
            "Brand Reverse Logistics": pivot_brand,
        })
        st.download_button(
            "⬇️ Download All Reports (Single Excel — 4 Sheets)",
            all_xlsx,
            "all_amazon_reports.xlsx",
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )

else:
    # Landing page
    st.info("👈 Upload all 4 files in the sidebar to generate your reports.")
    st.markdown("---")
    st.markdown("### 📂 Required Files")

    c1, c2 = st.columns(2)
    with c1:
        st.markdown("""
**1. Unified Transaction Report** *(CSV)*
Amazon Unified Transaction export — first 11 metadata rows skipped automatically.

**2. QWTT Returns Reconciliation** *(CSV)*
Must have: `Customer Order ID`, `Shipment ID`, `mSKU`, `Units`, `Pick -up date`, `ASIN`, `SKU`
        """)
    with c2:
        st.markdown("""
**3. PM Master File** *(XLSX)*
Column 1 = ASIN, Column 8 = Product Name; also needs `Brand` & `Brand Manager`.

**4. Working Sheet 2** *(XLSX)*
Sheet name: `Bluk Return Upload Snaphire`
Column 1 = Order ID, Column 7 = Return Type
        """)

    st.markdown("---")
    st.markdown("### 📊 What Gets Generated")
    r1, r2, r3, r4 = st.columns(4)
    with r1:
        st.markdown("**📋 Orders Pivot**\nQty & Total per Con key (Order ID + SKU)")
    with r2:
        st.markdown("**↩️ Refunds Pivot**\nQty & Total for all refund rows")
    with r3:
        st.markdown("**🔄 Returns Analysis**\nFull returns with payments, RLC, Brand & Manager")
    with r4:

        st.markdown("**🏷️ Brand Reverse Logistics**\nBrand-wise sum of Reverse Logistic Charges")
