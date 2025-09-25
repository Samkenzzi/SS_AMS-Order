
import io, re, os, yaml, datetime as dt
import pandas as pd
import streamlit as st

st.set_page_config(page_title="Shaver Shop → AMS Converter", page_icon="🧾", layout="wide")

def norm(col):
    return re.sub(r'[^a-z0-9]+','_', str(col).strip().lower()).strip('_')

def guess_cols(df_cols_norm):
    def pick(cols_norm, *cands):
        for cand in cands:
            for k,v in cols_norm.items():
                if v == cand:
                    return k
        return None
    return {
        "store": pick(df_cols_norm, "store","store_code","storeid","store_id","store_no","store_number","storecode","location_code"),
        "sku":   pick(df_cols_norm, "sku","item","item_code","product_code","productid","product_id","barcode","upc","ean"),
        "qty":   pick(df_cols_norm, "qty","quantity","order_qty","ordered_qty","units","pcs","units_ordered"),
        "po":    pick(df_cols_norm, "po","po_number","purchase_order","order_no","order_number"),
        "date":  pick(df_cols_norm, "date","order_date","invoice_date","delivery_date","ship_date"),
        "stock_qty": pick(df_cols_norm, "on_hand","onhand","qty_on_hand","quantity_on_hand","stock_on_hand","soh","stock","available","avail_qty","available_qty")
    }

def read_first_sheet(file):
    """Read the first sheet from an uploaded Excel file.
    Uses xlrd for legacy .xls (requires xlrd==1.2.0) and openpyxl for .xlsx.
    """
    fname = getattr(file, "name", "") or ""
    if fname.lower().endswith(".xls"):
        # legacy Excel 97-2003
        return pd.read_excel(file, sheet_name=0, engine="xlrd")
    else:
        # .xlsx (default engine: openpyxl)
        return pd.read_excel(file, sheet_name=0)

def build_output(invoice, stores, invoice_overrides, stores_overrides, target_cols, aliases):
    invoice_cols_norm = {c: norm(c) for c in invoice.columns}
    stores_cols_norm  = {c: norm(c) for c in stores.columns}
    inv_guess = guess_cols(invoice_cols_norm)

    # Apply sidebar overrides
    inv_store = invoice_overrides.get("store") or inv_guess["store"]
    inv_sku   = invoice_overrides.get("sku") or inv_guess["sku"]
    inv_qty   = invoice_overrides.get("qty") or inv_guess["qty"]
    inv_po    = invoice_overrides.get("po") or inv_guess["po"]
    inv_date  = invoice_overrides.get("date") or inv_guess["date"]

    st_guess = {
        "store": stores_overrides.get("store") or next((k for k,v in stores_cols_norm.items() if v in {"store","store_code","storeid","store_id","store_no","store_number","storecode","location_code"}), None),
        "name":  stores_overrides.get("name") or next((k for k,v in stores_cols_norm.items() if v in {"store_name","name"}), None),
        "addr1": stores_overrides.get("addr1") or next((k for k,v in stores_cols_norm.items() if v in {"address1","address_line_1","address"}), None),
        "addr2": stores_overrides.get("addr2") or next((k for k,v in stores_cols_norm.items() if v in {"address2","address_line_2","address_2"}), None),
        "city":  stores_overrides.get("city") or next((k for k,v in stores_cols_norm.items() if v in {"city","suburb","town"}), None),
        "state": stores_overrides.get("state") or next((k for k,v in stores_cols_norm.items() if v in {"state","region","province"}), None),
        "postcode": stores_overrides.get("postcode") or next((k for k,v in stores_cols_norm.items() if v in {"postcode","post_code","zip","zipcode"}), None),
        "contact": stores_overrides.get("contact") or next((k for k,v in stores_cols_norm.items() if v in {"contact","contact_name","attn","attention"}), None),
        "phone": stores_overrides.get("phone") or next((k for k,v in stores_cols_norm.items() if v in {"phone","telephone","tel"}), None),
    }

    df = invoice.copy()
    # Create helper columns
    df["_store_key"] = df[inv_store].astype(str).str.strip() if inv_store in df.columns else ""
    df["_sku"]  = df[inv_sku].astype(str).str.strip() if inv_sku in df.columns else ""
    df["_qty"]  = pd.to_numeric(df[inv_qty], errors="coerce") if inv_qty in df.columns else None
    df["_po"]   = df[inv_po].astype(str).str.strip() if inv_po in df.columns else ""
    if inv_date in df.columns:
        df["_date"] = pd.to_datetime(df[inv_date], errors="coerce").dt.date

    st_df = stores.copy()
    st_df["_store_key"] = st_df[st_guess["store"]].astype(str).str.strip() if st_guess["store"] in st_df.columns else ""
    keep_cols = [c for c in [st_guess.get("name"), st_guess.get("addr1"), st_guess.get("addr2"),
                              st_guess.get("city"), st_guess.get("state"), st_guess.get("postcode"),
                              st_guess.get("contact"), st_guess.get("phone")] if c]
    st_small = st_df[["_store_key"] + keep_cols].drop_duplicates("_store_key")

    merged = df.merge(st_small, on="_store_key", how="left", suffixes=("","_store"))

    # Build output frame
    merged_norm = {c: norm(c) for c in merged.columns}
    out = pd.DataFrame(columns=target_cols)

    for col in out.columns:
        # explicit alias mapping first
        if aliases and col in aliases and aliases[col] in merged.columns:
            out[col] = merged[aliases[col]]
            continue

        n = norm(col)
        # direct normalized match
        src = next((c for c,v in merged_norm.items() if v == n), None)
        if src is not None:
            out[col] = merged[src]
            continue

        # special fallbacks
        if n in {"po","po_number","purchase_order"} and "_po" in merged:
            out[col] = merged["_po"]
        elif n in {"order_date","ship_date","delivery_date","date"} and "_date" in merged:
            out[col] = merged["_date"]
        elif n in {"quantity","qty","qty_ordered","units"} and "_qty" in merged and isinstance(merged.get("_qty"), pd.Series):
            out[col] = merged["_qty"]
        elif n in {"sku","item","item_code","product_code"} and "_sku" in merged:
            out[col] = merged["_sku"]
        elif n in {"store","store_code","store_id","store_number"}:
            out[col] = merged["_store_key"]
        elif n in {"ship_to_name","attention"} and st_guess.get("name"):
            out[col] = merged[st_guess["name"]]
        elif n in {"ship_to_address1","address1","ship_address_1"} and st_guess.get("addr1"):
            out[col] = merged[st_guess["addr1"]]
        elif n in {"ship_to_address2","address2","ship_address_2"} and st_guess.get("addr2"):
            out[col] = merged[st_guess["addr2"]]
        elif n in {"ship_to_city","city"} and st_guess.get("city"):
            out[col] = merged[st_guess["city"]]
        elif n in {"ship_to_state","state","region"} and st_guess.get("state"):
            out[col] = merged[st_guess["state"]]
        elif n in {"ship_to_postcode","postcode","zip"} and st_guess.get("postcode"):
            out[col] = merged[st_guess["postcode"]]

    out = out[target_cols]

    return out, merged, {"invoice_key": inv_store, "stores_key": st_guess["store"]}

def validate_core(out_df, merged):
    validations = {}

    # Core critical validations: store joins + ship-to completeness
    store_cols_in_merged = [c for c in merged.columns if c.endswith('_store')]
    if store_cols_in_merged:
        row_has_any_store_data = merged[store_cols_in_merged].notna().any(axis=1)
        unknown_mask = merged["_store_key"].astype(str).str.len().gt(0) & (~row_has_any_store_data)
        validations["unknown_store_rows"] = merged.loc[unknown_mask].copy()
        validations["unknown_store_count"] = int(unknown_mask.sum())
        validations["unknown_store_codes"] = sorted(merged.loc[unknown_mask, "_store_key"].dropna().astype(str).unique().tolist())
    else:
        validations["unknown_store_rows"] = pd.DataFrame()
        validations["unknown_store_count"] = 0
        validations["unknown_store_codes"] = []

    must_have_fields = [c for c in ["Ship To Name","Ship To Address1","Ship To City","Ship To State","Ship To Postcode"] if c in out_df.columns]
    if must_have_fields:
        miss_mask = out_df[must_have_fields].isna() | (out_df[must_have_fields].astype(str).str.strip() == "")
        missing_any = miss_mask.any(axis=1)
        validations["missing_address_rows"] = out_df.loc[missing_any].copy()
        validations["missing_address_count"] = int(missing_any.sum())
        validations["missing_fields_used"] = must_have_fields
    else:
        validations["missing_address_rows"] = pd.DataFrame()
        validations["missing_address_count"] = 0
        validations["missing_fields_used"] = []

    return validations

def validate_stock(invoice, stock_df, stock_overrides):
    """
    Returns a dict with:
      - missing_sku_rows, missing_sku_count, missing_skus
      - qty_mismatch_rows, qty_mismatch_count
    """
    if stock_df is None:
        return {
            "missing_sku_rows": pd.DataFrame(),
            "missing_sku_count": 0,
            "missing_skus": [],
            "qty_mismatch_rows": pd.DataFrame(),
            "qty_mismatch_count": 0
        }

    def _norm_cols(df):
        return {c: norm(c) for c in df.columns}

    inv_cols_norm = _norm_cols(invoice)
    st_cols_norm = _norm_cols(stock_df)
    sku_col = stock_overrides.get("sku") or next((k for k,v in inv_cols_norm.items() if v in {"sku","item","item_code","product_code","barcode","upc","ean"}), None)
    qty_col = stock_overrides.get("qty") or next((k for k,v in inv_cols_norm.items() if v in {"qty","quantity","order_qty","ordered_qty","units","pcs","units_ordered"}), None)

    stock_sku_col = stock_overrides.get("stock_sku") or next((k for k,v in st_cols_norm.items() if v in {"sku","item","item_code","product_code","barcode","upc","ean"}), None)
    stock_desc_col = stock_overrides.get("stock_desc") or next((k for k,v in st_cols_norm.items() if "desc" in v or v in {"product_name","name","title"}), None)
    stock_qty_col = stock_overrides.get("stock_qty") or next((k for k,v in st_cols_norm.items() if v in {"on_hand","onhand","qty_on_hand","quantity_on_hand","stock_on_hand","soh","stock","available","avail_qty","available_qty"}), None)

    if not (sku_col and qty_col and stock_sku_col and stock_qty_col):
        # Cannot validate
        return {
            "missing_sku_rows": pd.DataFrame(),
            "missing_sku_count": 0,
            "missing_skus": [],
            "qty_mismatch_rows": pd.DataFrame(),
            "qty_mismatch_count": 0
        }

    inv = invoice.copy()
    inv["_sku"] = inv[sku_col].astype(str).str.strip()
    inv["_qty"] = pd.to_numeric(inv[qty_col], errors="coerce").fillna(0)

    stock = stock_df.copy()
    stock["_sku"] = stock[stock_sku_col].astype(str).str.strip()
    stock["_on_hand"] = pd.to_numeric(stock[stock_qty_col], errors="coerce").fillna(0)
    if stock_desc_col and stock_desc_col in stock.columns:
        stock["_desc"] = stock[stock_desc_col].astype(str)
    else:
        stock["_desc"] = ""

    # Aggregate order quantity by SKU
    inv_sku_agg = inv.groupby("_sku", dropna=False)["_qty"].sum().reset_index().rename(columns={"_qty":"_ordered_qty"})
    merged = inv_sku_agg.merge(stock[["_sku","_on_hand","_desc"]], on="_sku", how="left")

    missing_mask = merged["_on_hand"].isna()
    qty_mismatch_mask = (~missing_mask) & (merged["_ordered_qty"] > merged["_on_hand"])

    out = {
        "missing_sku_rows": merged.loc[missing_mask].copy(),
        "missing_sku_count": int(missing_mask.sum()),
        "missing_skus": merged.loc[missing_mask, "_sku"].dropna().astype(str).unique().tolist(),
        "qty_mismatch_rows": merged.loc[qty_mismatch_mask].copy(),
        "qty_mismatch_count": int(qty_mismatch_mask.sum()),
        "columns_used": {
            "invoice_sku": sku_col, "invoice_qty": qty_col,
            "stock_sku": stock_sku_col, "stock_qty": stock_qty_col, "stock_desc": stock_desc_col
        }
    }
    return out

# --- UI ---
st.title("🧾 Shaver Shop → AMS Order Template")
st.caption("Upload the monthly Shaver Shop invoice and the Store Listing, then download a ready-to-send AMS template. (Optional: upload Stock Report for SKU/on-hand checks.)")

with st.sidebar:
    st.header("⚙️ Settings")
    st.write("Use these overrides if the auto-detected columns are wrong.")

    # Optional mapping.yaml load
    default_mapping = {}
    try:
        with open("mapping.yaml","r",encoding="utf-8") as f:
            default_mapping = yaml.safe_load(f) or {}
    except FileNotFoundError:
        default_mapping = {}

    target_cols = default_mapping.get("target_columns") or []
    aliases = default_mapping.get("aliases") or {}

    st.subheader("Target Columns")
    st.write(f"{len(target_cols)} columns in target AMS schema.")
    if not target_cols:
        st.warning("No target columns configured. Upload a template in the main pane to extract columns, or update mapping.yaml.")

    st.subheader("Overrides: Invoice fields")
    inv_sample = st.session_state.get("inv_sample_cols", [])
    stores_sample = st.session_state.get("stores_sample_cols", [])
    stock_sample = st.session_state.get("stock_sample_cols", [])

    inv_store = st.selectbox("Invoice: Store code column", options=[""] + inv_sample, index=0)
    inv_sku   = st.selectbox("Invoice: SKU column", options=[""] + inv_sample, index=0)
    inv_qty   = st.selectbox("Invoice: Quantity column", options=[""] + inv_sample, index=0)
    inv_po    = st.selectbox("Invoice: PO column", options=[""] + inv_sample, index=0)
    inv_date  = st.selectbox("Invoice: Date column", options=[""] + inv_sample, index=0)

    st.subheader("Overrides: Store Listing fields")
    st_store = st.selectbox("Stores: Store code column", options=[""] + stores_sample, index=0)
    st_name  = st.selectbox("Stores: Store name column", options=[""] + stores_sample, index=0)
    st_addr1 = st.selectbox("Stores: Address 1", options=[""] + stores_sample, index=0)
    st_addr2 = st.selectbox("Stores: Address 2", options=[""] + stores_sample, index=0)
    st_city  = st.selectbox("Stores: City", options=[""] + stores_sample, index=0)
    st_state = st.selectbox("Stores: State", options=[""] + stores_sample, index=0)
    st_post  = st.selectbox("Stores: Postcode", options=[""] + stores_sample, index=0)
    st_contact = st.selectbox("Stores: Contact", options=[""] + stores_sample, index=0)
    st_phone = st.selectbox("Stores: Phone", options=[""] + stores_sample, index=0)

    st.subheader("Overrides: Stock Report fields (optional)")
    stock_sku = st.selectbox("Stock: SKU column", options=[""] + stock_sample, index=0)
    stock_desc = st.selectbox("Stock: Description column", options=[""] + stock_sample, index=0)
    stock_qty = st.selectbox("Stock: On-hand qty column", options=[""] + stock_sample, index=0)

    # Editable aliases as YAML
    st.subheader("Aliases (advanced)")
    alias_text = st.text_area("Explicit mapping (YAML) e.g.  Ship To Name: Store Name", value=yaml.safe_dump(aliases, sort_keys=True), height=150)
    try:
        aliases = yaml.safe_load(alias_text) or {}
    except Exception as e:
        st.error(f"Invalid YAML in aliases: {e}")
        aliases = {}

# Main uploaders
col1, col2, col3 = st.columns([1.2,1.2,1.2])
with col1:
    invoice_file = st.file_uploader("📥 Invoice (Excel)", type=["xls","xlsx"])
    if invoice_file:
        inv_df = read_first_sheet(invoice_file)
        st.session_state["inv_sample_cols"] = list(map(str, inv_df.columns))
        st.dataframe(inv_df.head(10), use_container_width=True)
with col2:
    stores_file = st.file_uploader("🏬 Store Listing (Excel)", type=["xls","xlsx"])
    if stores_file:
        st_df = read_first_sheet(stores_file)
        st.session_state["stores_sample_cols"] = list(map(str, st_df.columns))
        st.dataframe(st_df.head(10), use_container_width=True)
with col3:
    template_file = st.file_uploader("🎯 (Optional) AMS Template to extract target columns", type=["xls","xlsx"])
    if template_file:
        tmpl = read_first_sheet(template_file)
        st.success(f"Loaded {len(tmpl.columns)} target columns")
        target_cols = list(map(str, tmpl.columns))

st.markdown("---")
stock_file = st.file_uploader("📦 (Optional) Stock Report (for SKU/on-hand checks)", type=["xls","xlsx"])
if stock_file:
    stock_df = read_first_sheet(stock_file)
    st.session_state["stock_sample_cols"] = list(map(str, stock_df.columns))
    st.dataframe(stock_df.head(10), use_container_width=True)
else:
    stock_df = None

if st.button("🚀 Generate AMS Template", type="primary", disabled=not(invoice_file and stores_file and target_cols)):
    try:
        inv_df = read_first_sheet(invoice_file)
        st_df = read_first_sheet(stores_file)
        out_df, merged, keys = build_output(
            inv_df, st_df,
            {"store": inv_store or None, "sku": inv_sku or None, "qty": inv_qty or None, "po": inv_po or None, "date": inv_date or None},
            {"store": st_store or None, "name": st_name or None, "addr1": st_addr1 or None, "addr2": st_addr2 or None, "city": st_city or None, "state": st_state or None, "postcode": st_post or None, "contact": st_contact or None, "phone": st_phone or None},
            target_cols, aliases
        )

        # --- Validations ---
        core = validate_core(out_df, merged)

        stock_overrides = {
            "sku": inv_sku or None,
            "qty": inv_qty or None,
            "stock_sku": stock_sku or None,
            "stock_desc": stock_desc or None,
            "stock_qty": stock_qty or None,
        }
        stock_val = validate_stock(inv_df, stock_df, stock_overrides) if stock_df is not None else {
            "missing_sku_rows": pd.DataFrame(), "missing_sku_count": 0, "missing_skus": [],
            "qty_mismatch_rows": pd.DataFrame(), "qty_mismatch_count": 0, "columns_used": {}
        }

        unmatched = core.get("unknown_store_count", 0)
        missing_addr_cnt = core.get("missing_address_count", 0)
        allow_download = (unmatched == 0 and missing_addr_cnt == 0)

        sku_missing = stock_val.get("missing_sku_count", 0)
        qty_mismatch = stock_val.get("qty_mismatch_count", 0)

        # --- Validation Summary ---
        st.subheader("Validation Summary")
        b1, b2, b3, b4, b5 = st.columns([1,1,1,1,2])
        b1.markdown(f"### {'✅' if unmatched==0 else '⚠️'} Unknown stores: **{unmatched}**")
        b2.markdown(f"### {'✅' if missing_addr_cnt==0 else '⚠️'} Missing ship-to: **{missing_addr_cnt}**")
        b3.markdown(f"### {'✅' if sku_missing==0 else '⚠️'} SKUs not in stock: **{sku_missing}**")
        b4.markdown(f"### {'✅' if qty_mismatch==0 else '⚠️'} Qty > On-hand: **{qty_mismatch}**")
        b5.markdown(f"**Keys:** Invoice → `{keys['invoice_key']}` &nbsp;&nbsp; Stores → `{keys['stores_key']}`")

        if not allow_download:
            st.error("Critical validation issues detected (unknown stores and/or missing ship-to). Fix these to enable the AMS download.")
        if sku_missing or qty_mismatch:
            st.warning("Stock checks found issues. These do **not** block download, but you should review them.")

        st.subheader("Preview (first 20 rows)")
        st.dataframe(out_df.head(20), use_container_width=True)

        with st.expander("🔎 Validation details"):
            st.markdown("**Checks performed:**")
            fields_used = core.get("missing_fields_used", [])
            st.markdown("- Unknown store codes (invoice store key not found in store listing)")
            st.markdown(f"- Missing Ship-To fields: {', '.join(fields_used) if fields_used else '—'}")
            st.markdown("- SKU not found in Stock Report (by SKU only; description differences are ignored)")
            st.markdown("- Ordered quantity greater than on-hand (aggregated per SKU)")

            # Core: Unknown store codes
            unk_rows = core.get("unknown_store_rows")
            if isinstance(unk_rows, pd.DataFrame) and not unk_rows.empty:
                st.markdown(f"**Unknown store codes:** {', '.join(core.get('unknown_store_codes', [])) or '—'}")
                st.dataframe(unk_rows.head(50), use_container_width=True)
                csv1 = unk_rows.to_csv(index=False).encode("utf-8")
                st.download_button("⬇️ Download unknown-store rows (CSV)", data=csv1, file_name="validation_unknown_stores.csv", mime="text/csv")
            else:
                st.info("No unknown store codes found. ✅")

            # Core: Missing address rows
            miss_rows = core.get("missing_address_rows")
            if isinstance(miss_rows, pd.DataFrame) and not miss_rows.empty:
                st.markdown("**Rows with missing Ship-To fields (subset of output):**")
                st.dataframe(miss_rows.head(50), use_container_width=True)
                csv2 = miss_rows.to_csv(index=False).encode("utf-8")
                st.download_button("⬇️ Download missing-address rows (CSV)", data=csv2, file_name="validation_missing_addresses.csv", mime="text/csv")
            else:
                st.info("No missing address issues found. ✅")

            # Stock: Missing SKUs
            ms_rows = stock_val.get("missing_sku_rows")
            if isinstance(ms_rows, pd.DataFrame) and not ms_rows.empty:
                st.markdown("**SKUs on invoice not found in Stock Report (aggregated):**")
                st.dataframe(ms_rows.head(50), use_container_width=True)
                csv3 = ms_rows.to_csv(index=False).encode("utf-8")
                st.download_button("⬇️ Download missing-SKU rows (CSV)", data=csv3, file_name="validation_missing_skus.csv", mime="text/csv")
            elif stock_df is None:
                st.info("Stock Report not provided — SKU/on-hand checks skipped.")
            else:
                st.info("No missing SKUs found in Stock Report. ✅")

            # Stock: Qty mismatches
            qm_rows = stock_val.get("qty_mismatch_rows")
            if isinstance(qm_rows, pd.DataFrame) and not qm_rows.empty:
                st.markdown("**SKU order quantity exceeds on-hand (aggregated per SKU):**")
                st.dataframe(qm_rows.head(50), use_container_width=True)
                csv4 = qm_rows.to_csv(index=False).encode("utf-8")
                st.download_button("⬇️ Download qty-mismatch rows (CSV)", data=csv4, file_name="validation_qty_mismatch.csv", mime="text/csv")
            elif stock_df is not None:
                st.info("No quantity-on-hand issues detected. ✅")

        # Download as Excel (only if no critical errors)
        if allow_download:
            bio = io.BytesIO()
            with pd.ExcelWriter(bio, engine="xlsxwriter") as writer:
                out_df.to_excel(writer, index=False, sheet_name="AMS_Template")
                merged.head(100).to_excel(writer, index=False, sheet_name="Diagnostics")
            bio.seek(0)
            fname = f"AMS_Output_{dt.date.today().isoformat()}.xlsx"
            st.download_button("⬇️ Download AMS Excel", data=bio, file_name=fname, mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        else:
            st.info("Once critical validation is all clear (0 issues), the **Download AMS Excel** button will appear here.")

        # Save updated aliases back to mapping.yaml (if running locally)
        try:
            with open("mapping.yaml","w",encoding="utf-8") as f:
                yaml.safe_dump({"target_columns": target_cols, "aliases": aliases}, f, sort_keys=True, allow_unicode=True)
        except Exception:
            pass

    except Exception as e:
        st.exception(e)

st.caption("Tip: For the Stock Report, only **SKU** and **On-hand quantity** are required. Description is optional and shown for context. Description differences between invoice and stock files are ignored.")
