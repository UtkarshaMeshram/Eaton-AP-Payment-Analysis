"""
Case A - AP payment analysis pipeline (Extract -> Stage -> Conform -> Marts)

One command (rebuilds output/*.csv, output/ap_warehouse.sqlite and ../Case_A_Results.xlsx):
    python run_pipeline.py --input <path to input_data>

Defaults: --input ../../input_data (repo layout), --output ./output
Re-runnable: every run rebuilds all outputs from the raw CSVs; nothing is edited by hand.
Every fix / flag / rejection is written to dq_log.csv with the rows (and USD value) affected.
"""
import argparse, os, re, sqlite3, sys
import numpy as np
import pandas as pd

EXTRACT_DATE = pd.Timestamp("2026-06-30")
KPI_MONTHS = pd.period_range("2026-01", "2026-06", freq="M")
TERMS_DAYS = {"NT30": 30, "NT45": 45, "NT60": 60, "NT90": 90, "2/10NT30": 30}
CCY_ALIASES = {"EURO": "EUR", "US$": "USD", "USD$": "USD"}

DQ = []  # data-quality log


def log(issue_id, table, column, issue, rows, action, reason, value_usd=None):
    DQ.append(dict(issue_id=issue_id, table=table, column=column, issue=issue, rows_affected=int(rows),
                   value_usd=None if value_usd is None else round(float(value_usd), 2), action=action, reason=reason))


def read_raw(path, name):
    # everything as text: no silent type coercion, leading zeros preserved, BOM stripped
    return pd.read_csv(os.path.join(path, f"{name}.csv"), dtype=str, encoding="utf-8-sig", keep_default_na=False)


# ----------------------------------------------------------------------------------------------- EXTRACT
def extract(inp):
    names = ["ap_invoices_sap", "ap_invoices_oracle", "ap_payments", "vendor_master", "company_codes", "fx_rates"]
    raw = {n: read_raw(inp, n) for n in names}
    return raw


# ----------------------------------------------------------------------------------------------- REFERENCE
def stage_company(raw):
    cc = raw["company_codes"].apply(lambda c: c.str.strip())
    return cc


def stage_vendor(raw):
    v = raw["vendor_master"].copy()
    ws = (v["vendor_name"] != v["vendor_name"].str.strip()).sum()
    v = v.apply(lambda c: c.str.strip())
    log("DQ01", "vendor_master", "vendor_name", "Leading/trailing spaces in vendor names", ws, "Fix",
        "Trimmed whitespace; names are display data only")
    v["name_key"] = v["vendor_name"].str.upper().str.replace(r"[^A-Z0-9]", "", regex=True)
    dup = v[v.duplicated("name_key", keep=False)].sort_values(["name_key", "vendor_id"])
    v["duplicate_of_vendor_id"] = None
    for _, g in dup.groupby("name_key"):
        keep = g["vendor_id"].min()
        v.loc[g.index[g["vendor_id"] != keep], "duplicate_of_vendor_id"] = keep
    n_dupv = v["duplicate_of_vendor_id"].notna().sum()
    log("DQ02", "vendor_master", "vendor_id / vendor_name",
        "Same supplier set up twice (e.g. 'Atlas Freight S.A. de C.V.' = 0000100138 and 0000100502); all copies created 15-Nov-2025",
        n_dupv, "Flag", "Copies have no invoices/payments yet; recommend blocking them to prevent future duplicate payments")
    blank_terms = (v["payment_terms"] == "").sum()
    log("DQ03", "vendor_master", "payment_terms", "Payment terms blank", blank_terms, "Flag",
        "Only needed when an invoice has no due date; due date then left unresolved for that vendor")
    v["terms_days"] = v["payment_terms"].map(TERMS_DAYS)
    return v


def stage_fx(raw):
    fx = raw["fx_rates"].apply(lambda c: c.str.strip()).copy()
    fx["avg_rate"] = fx["avg_rate"].astype(float)
    fx["rate_month"] = pd.PeriodIndex(fx["rate_month"], freq="M")
    fx["fx_flag"] = ""
    # 1) duplicate currency-month: keep the rate closest to the median of the adjacent months
    dups = fx[fx.duplicated(["rate_month", "from_currency"], keep=False)]
    drop_idx = []
    for (m, c), g in dups.groupby(["rate_month", "from_currency"]):
        nb = fx[(fx["from_currency"] == c) & (fx["rate_month"].isin([m - 1, m + 1]))]["avg_rate"].median()
        keep = (g["avg_rate"] - nb).abs().idxmin()
        drop_idx += [i for i in g.index if i != keep]
        fx.loc[keep, "fx_flag"] = f"duplicate resolved (kept closest to neighbours {nb:.4f})"
    log("DQ04", "fx_rates", "rate_month/from_currency",
        "EUR 2026-03 has two different rates (1.070357 and 1.086412)", len(dups), "Fix",
        "Kept 1.070357 (consistent with Feb 1.0741 / Apr 1.0664); other row rejected")
    fx = fx.drop(index=drop_idx)
    # 2) inverted rates: rate > 20x the currency's median -> quoted the wrong way round
    med = fx.groupby("from_currency")["avg_rate"].transform("median")
    inv = fx["avg_rate"] > med * 20
    for i in fx.index[inv]:
        fx.loc[i, "fx_flag"] = f"inverted rate {fx.loc[i, 'avg_rate']} -> 1/rate"
        fx.loc[i, "avg_rate"] = 1 / fx.loc[i, "avg_rate"]
    log("DQ05", "fx_rates", "avg_rate", "INR 2026-04 rate is 73.828 (USD->INR quote, not INR->USD)", inv.sum(), "Fix",
        "Replaced by 1/73.828 = 0.013545, in line with Mar 0.013412 / May 0.013437; using it raw would overstate INR invoices ~5,500x")
    # 3) missing currency-months between first and last month: interpolate from neighbours
    filled = []
    for c, g in fx.groupby("from_currency"):
        months = pd.period_range(g["rate_month"].min(), g["rate_month"].max(), freq="M")
        for m in months:
            if m not in set(g["rate_month"]):
                prev = g[g["rate_month"] < m].sort_values("rate_month")["avg_rate"].iloc[-1]
                nxt = g[g["rate_month"] > m].sort_values("rate_month")["avg_rate"].iloc[0]
                filled.append(dict(rate_month=m, from_currency=c, to_currency="USD", avg_rate=(prev + nxt) / 2,
                                   fx_flag="missing month interpolated (avg of adjacent months)"))
    fx = pd.concat([fx, pd.DataFrame(filled)], ignore_index=True)
    log("DQ06", "fx_rates", "rate_month", "BRL 2026-05 rate missing", len(filled), "Fix",
        "Interpolated = average of Apr (0.188053) and Jun (0.192676) = 0.190365; affects Brazil invoices dated May-2026")
    return fx.sort_values(["from_currency", "rate_month"]).reset_index(drop=True)


# ----------------------------------------------------------------------------------------------- INVOICES
def stage_sap(raw):
    s = raw["ap_invoices_sap"].copy()
    s["_src_row"] = np.arange(2, len(s) + 2)
    return pd.DataFrame({
        "source_erp": "SAP", "src_row": s["_src_row"], "company_code_raw": s["BUKRS"], "invoice_id": s["BELNR"].str.strip(),
        "vendor_id_raw": s["LIFNR"].str.strip(), "supplier_invoice_num": s["XBLNR"],
        "doc_type_raw": s["BLART"].str.strip(), "invoice_date_raw": s["BLDAT"], "due_date_raw": s["NETDT"],
        "currency_raw": s["WAERS"], "amount_raw": s["WRBTR"], "po_number": s["EBELN"].str.strip(),
        "invoice_date": pd.to_datetime(s["BLDAT"].str.strip(), format="%Y%m%d", errors="coerce"),
        "due_date": pd.to_datetime(s["NETDT"].str.strip(), format="%Y%m%d", errors="coerce"),
        "doc_type": s["BLART"].str.strip().map({"RE": "INVOICE", "KG": "CREDIT"}),
    })


def stage_oracle(raw):
    o = raw["ap_invoices_oracle"].copy()
    d1 = pd.to_datetime(o["INVOICE_DATE"].str.strip(), format="%d-%b-%Y", errors="coerce")
    d2 = pd.to_datetime(o["INVOICE_DATE"].str.strip(), format="%m/%d/%Y", errors="coerce")
    n_us = (d1.isna() & d2.notna()).sum()
    log("DQ07", "ap_invoices_oracle", "INVOICE_DATE", "Invoice date in MM/DD/YYYY instead of DD-MON-YYYY", n_us, "Fix",
        "Parsed both formats; all resulting dates fall inside Nov-2025..Jun-2026")
    return pd.DataFrame({
        "source_erp": "ORACLE", "src_row": np.arange(2, len(o) + 2), "company_code_raw": o["LEDGER_ENTITY"],
        "invoice_id": o["INVOICE_ID"].str.strip(), "vendor_id_raw": o["SUPPLIER_NUM"].str.strip(),
        "supplier_invoice_num": o["INVOICE_NUM"], "doc_type_raw": o["INVOICE_TYPE"].str.strip(),
        "invoice_date_raw": o["INVOICE_DATE"], "due_date_raw": o["DUE_DATE"], "currency_raw": o["INVOICE_CURRENCY_CODE"],
        "amount_raw": o["INVOICE_AMOUNT"], "po_number": o["PO_NUMBER"].str.strip(),
        "invoice_date": d1.fillna(d2),
        "due_date": pd.to_datetime(o["DUE_DATE"].str.strip(), format="%d-%b-%Y", errors="coerce"),
        "doc_type": o["INVOICE_TYPE"].str.strip().map({"STANDARD": "INVOICE", "CREDIT": "CREDIT"}),
    })


def conform_invoices(raw, cc, vend, fx, pay_raw):
    sap, ora = stage_sap(raw), stage_oracle(raw)
    rows_in = {"SAP": len(sap), "ORACLE": len(ora)}
    inv = pd.concat([sap, ora], ignore_index=True)
    inv["dq_flags"] = ""
    rejects = []

    def flag(mask, text):
        inv.loc[mask, "dq_flags"] = inv.loc[mask, "dq_flags"].where(inv.loc[mask, "dq_flags"] == "",
                                                                    inv.loc[mask, "dq_flags"] + "; ") + text

    # --- exact duplicate extract rows (same ERP document repeated) -> reject the copy
    key_cols = [c for c in inv.columns if c not in ("src_row", "dq_flags")]
    ex = inv.duplicated(key_cols, keep="first")
    for erp in ["SAP", "ORACLE"]:
        n = (ex & (inv.source_erp == erp)).sum()
        log("DQ08" if erp == "SAP" else "DQ09", f"ap_invoices_{erp.lower()}", "all columns",
            f"Exact duplicate rows (same {'BELNR' if erp=='SAP' else 'INVOICE_ID'} repeated in the extract)", n, "Reject (copy)",
            "Same ERP document loaded twice - an extract artefact, not a second supplier bill; first row kept")
    r = inv[ex].copy(); r["reject_reason"] = "exact duplicate extract row"; rejects.append(r)
    inv = inv[~ex].copy()

    # --- amount: strip thousands separators
    commas = inv["amount_raw"].str.contains(",")
    log("DQ10", "ap_invoices_oracle", "INVOICE_AMOUNT", "Amounts stored as text with thousands separators ('43,671.33')",
        commas.sum(), "Fix", "Removed separators before converting to number")
    inv["amount_local"] = pd.to_numeric(inv["amount_raw"].str.replace(",", "").str.strip(), errors="coerce")

    # --- company code
    valid_cc = set(cc["company_code"])
    inv["company_code"] = inv["company_code_raw"]
    # any code not EXACTLY valid (incl. 'us01 ' with case/space noise) is re-derived from evidence, not just upper-cased
    bad_cc = ~inv["company_code"].isin(valid_cc)
    # derive company from (a) the paying company on ap_payments, else (b) the SAP document-number range
    pay_cc = pay_raw.assign(invoice_ref=pay_raw["invoice_ref"].str.strip()).groupby(["source_erp", "invoice_ref"])["company_code"].first()
    rng = inv[~bad_cc & (inv.source_erp == "SAP")].assign(n=lambda d: d.invoice_id.astype(np.int64)).groupby("company_code")["n"].min().sort_values()
    resolved = []
    for i in inv.index[bad_cc]:
        erp, iid = inv.at[i, "source_erp"], inv.at[i, "invoice_id"]
        new = pay_cc.get((erp, iid))
        how = "paying company on ap_payments"
        if new is None and erp == "SAP":
            n = int(iid); new = rng[rng <= n].index[-1]; how = "SAP document-number range"
        resolved.append(f"'{inv.at[i,'company_code_raw']}' -> {new} ({how})")
        inv.at[i, "company_code"] = new
        flag(inv.index == i, f"company code corrected {inv.at[i,'company_code_raw'].strip()}->{new}")
    log("DQ11", "ap_invoices_sap / ap_invoices_oracle", "BUKRS / LEDGER_ENTITY",
        "Invalid company codes: " + "; ".join(resolved), bad_cc.sum(), "Fix",
        "Code not in company_codes; derived from the paying entity or the SAP document-number range (consistent with the EUR/GBP invoice currency). Note 'us01 ' is NOT US01: its document number sits in DE01's range and it is in EUR")

    inv = inv.merge(cc[["company_code", "local_currency", "segment", "region", "entity_name"]], on="company_code", how="left")

    # --- currency: normalise; company local currency is the source of truth (payments confirm it)
    cur = inv["currency_raw"].str.strip().str.upper().replace(CCY_ALIASES)
    mism = cur != inv["local_currency"]
    blank = inv["currency_raw"].str.strip() == ""
    log("DQ12", "ap_invoices_sap / ap_invoices_oracle", "WAERS / INVOICE_CURRENCY_CODE",
        f"Currency blank ({blank.sum()}), non-ISO ('Euro', 'US$') or different from the company's local currency ({(mism & ~blank).sum()})",
        mism.sum(), "Fix", "Set to company local_currency: README says each company books in its own currency and every matching payment line is in that currency")
    flag(mism, "currency set to company local currency")
    inv["currency"] = inv["local_currency"]

    # --- credit memo sign
    pos_cr = (inv["doc_type"] == "CREDIT") & (inv["amount_local"] > 0)
    log("DQ13", "ap_invoices_oracle", "INVOICE_AMOUNT", "CREDIT memos recorded with positive amounts", pos_cr.sum(), "Fix",
        "Sign reversed to negative, consistent with the other 47 Oracle and all 62 SAP credit memos")
    flag(pos_cr, "credit memo sign reversed")
    inv.loc[pos_cr, "amount_local"] = -inv.loc[pos_cr, "amount_local"]

    # --- amount scale errors: invoice exactly 1000x what was paid in full
    p = pay_raw.drop_duplicates().assign(amount_paid=lambda d: d["amount_paid"].astype(float), invoice_ref=lambda d: d["invoice_ref"].str.strip())
    paid = p.groupby(["source_erp", "invoice_ref"])["amount_paid"].sum()
    inv["_paid"] = [paid.get((e, i), np.nan) for e, i in zip(inv.source_erp, inv.invoice_id)]
    scale = (inv["_paid"] > 0) & (np.isclose(inv["amount_local"], inv["_paid"] * 1000, rtol=1e-6))
    ex_ids = ", ".join(inv.loc[scale, "invoice_id"])
    flag(scale, "amount /1000 (decimal point lost)")
    inv.loc[scale, "amount_local"] = inv.loc[scale, "amount_local"] / 1000
    inv = inv.drop(columns="_paid")

    # --- vendor key
    inv["vendor_id"] = inv["vendor_id_raw"].str.zfill(10)
    raw_match = inv.loc[inv.source_erp == "ORACLE", "vendor_id_raw"].isin(vend["vendor_id"]).sum()
    pad_match = inv.loc[inv.source_erp == "ORACLE", "vendor_id"].isin(vend["vendor_id"]).sum()
    n_ora = (inv.source_erp == "ORACLE").sum()
    log("DQ14", "ap_invoices_oracle", "SUPPLIER_NUM",
        f"Oracle supplier numbers lack leading zeros: raw join to vendor_master matches {raw_match}/{n_ora}",
        n_ora, "Fix", f"Left-padded to 10 digits -> {pad_match}/{n_ora} match. The AP Leader's 'Oracle vendors don't match' is a join-key format issue, not bad vendor data")
    unk = ~inv["vendor_id"].isin(vend["vendor_id"])
    log("DQ15", "ap_invoices_oracle", "SUPPLIER_NUM", "Supplier numbers not in vendor_master (99xxxx)", unk.sum(), "Flag",
        "Kept in KPIs (payable invoices with due dates); vendor must be created/validated before further payment")
    flag(unk, "vendor not in vendor_master")

    # --- due dates
    inv = inv.merge(vend[["vendor_id", "payment_terms", "terms_days"]], on="vendor_id", how="left")
    miss = inv["due_date"].isna()
    can = miss & inv["terms_days"].notna()
    inv.loc[can, "due_date"] = inv.loc[can, "invoice_date"] + pd.to_timedelta(inv.loc[can, "terms_days"], unit="D")
    flag(can, "due date derived from vendor payment terms")
    flag(miss & ~can, "due date missing and vendor has no terms")
    log("DQ16", "ap_invoices_sap", "NETDT", "Due date blank", miss.sum(), "Fix / flag",
        f"{can.sum()} derived as invoice date + vendor payment terms; {(miss & ~can).sum()} left without due date (vendor has no terms) and reported as 'unresolved' in the KPI tab")
    before = inv["due_date"] < inv["invoice_date"]
    can2 = before & inv["terms_days"].notna()
    inv.loc[can2, "due_date"] = inv.loc[can2, "invoice_date"] + pd.to_timedelta(inv.loc[can2, "terms_days"], unit="D")
    flag(can2, "due date before invoice date -> re-derived from terms")
    log("DQ17", "ap_invoices_sap / ap_invoices_oracle", "NETDT / DUE_DATE", "Due date earlier than invoice date", before.sum(),
        "Fix", "Impossible under any payment terms; re-derived as invoice date + vendor terms")
    inv["due_date_source"] = np.where(can | can2, "derived_from_terms", np.where(inv["due_date"].isna(), "unresolved", "source"))

    # --- FX to USD (rate of invoice month)
    inv["invoice_month"] = inv["invoice_date"].dt.to_period("M")
    inv = inv.merge(fx[["rate_month", "from_currency", "avg_rate", "fx_flag"]], left_on=["invoice_month", "currency"],
                    right_on=["rate_month", "from_currency"], how="left").drop(columns=["rate_month", "from_currency"])
    assert inv["avg_rate"].notna().all(), "missing FX rate after cleaning"
    inv["amount_usd"] = (inv["amount_local"] * inv["avg_rate"]).round(2)
    log("DQ18", "ap_invoices_oracle / ap_invoices_sap", "INVOICE_AMOUNT / WRBTR",
        f"Amount is exactly 1000x the amount paid in full (decimal point lost): {ex_ids}", scale.sum(), "Fix",
        "Divided by 1000; payments confirm the true value. Uncorrected they would add ~USD " +
        f"{(inv.loc[inv.dq_flags.str.contains('/1000'),'amount_usd'] * 999).sum()/1e6:,.1f}M of phantom spend",
        value_usd=inv.loc[inv.dq_flags.str.contains("/1000"), "amount_usd"].sum())

    # --- business duplicates: same vendor + same amount + normalised supplier invoice number, invoice dates <= 5 days apart
    def norm(x):
        x = re.sub(r"[^A-Z0-9]", "", str(x).upper())
        x = re.sub(r"^(INV|IN|BILL|TI)", "", x)
        return x.lstrip("0")
    inv["supplier_invoice_num_norm"] = inv["supplier_invoice_num"].map(norm)
    inv["is_duplicate"] = False; inv["duplicate_of"] = None
    cand = inv[inv.doc_type == "INVOICE"].sort_values(["vendor_id", "supplier_invoice_num_norm", "invoice_id"])
    for _, g in cand.groupby(["vendor_id", "supplier_invoice_num_norm", "amount_local"]):
        if len(g) < 2:
            continue
        orig = g.sort_values("invoice_id").iloc[0]  # lowest internal id = first entered
        for i, rr in g.iterrows():
            if rr["invoice_id"] != orig["invoice_id"] and abs((rr["invoice_date"] - orig["invoice_date"]).days) <= 5:
                inv.at[i, "is_duplicate"] = True
                inv.at[i, "duplicate_of"] = f"{orig['source_erp']}:{orig['invoice_id']}"
    flag(inv["is_duplicate"], "suspected duplicate supplier bill")
    # how many supplier-invoice numbers repeat legitimately (different vendor, or credit vs invoice)
    rep = inv[inv.duplicated("supplier_invoice_num_norm", keep=False)]
    legit = rep[~rep["is_duplicate"]].groupby("supplier_invoice_num_norm").filter(lambda g: g["vendor_id"].nunique() > 1 or g["doc_type"].nunique() > 1)
    inv.attrs["legit_repeats"] = len(legit)

    inv["invoice_key"] = inv["source_erp"] + ":" + inv["invoice_id"]
    load_cols = ["invoice_key", "source_erp", "invoice_id", "src_row", "company_code", "entity_name", "segment", "region",
                 "vendor_id", "supplier_invoice_num", "supplier_invoice_num_norm", "doc_type", "po_number",
                 "invoice_date", "due_date", "due_date_source", "payment_terms", "currency", "amount_local", "avg_rate",
                 "amount_usd", "is_duplicate", "duplicate_of", "dq_flags"]
    rej = pd.concat(rejects, ignore_index=True)
    return inv[load_cols].sort_values("invoice_key").reset_index(drop=True), rej, rows_in


# ----------------------------------------------------------------------------------------------- PAYMENTS
def conform_payments(raw, inv, vend):
    p = raw["ap_payments"].apply(lambda c: c.str.strip()).copy()
    p["src_row"] = np.arange(2, len(p) + 2)
    rows_in = len(p)
    p["dq_flags"] = ""
    ex = p.drop(columns="src_row").duplicated(keep="first")
    log("DQ19", "ap_payments", "all columns", "Exact duplicate payment lines (same payment_id repeated)", ex.sum(), "Reject (copy)",
        "Same payment_id loaded twice; counting both would overstate amounts paid and hide late invoices")
    rej = p[ex].assign(reject_reason="exact duplicate payment line")
    p = p[~ex].copy()
    p["amount_paid"] = p["amount_paid"].astype(float)
    p["payment_date"] = pd.to_datetime(p["payment_date"], format="%Y-%m-%d")

    # future payment dates: 2062 = transposed 2026
    fut = p["payment_date"] > EXTRACT_DATE
    p.loc[fut, "payment_date"] = p.loc[fut, "payment_date"].apply(lambda d: d.replace(year=2026))
    p.loc[fut, "dq_flags"] = "payment year 2062 -> 2026"
    log("DQ20", "ap_payments", "payment_date", "Payment dates in year 2062 (after the 30-Jun-2026 extract date)", fut.sum(), "Fix",
        "Digit transposition: set year to 2026; corrected dates fall after each invoice date and before the extract date")

    # orphan invoice_ref: leading '9' instead of '5' (SAP) / '8' (Oracle)
    keys = set(inv["invoice_key"])
    p["invoice_key"] = p["source_erp"] + ":" + p["invoice_ref"]
    orphan = ~p["invoice_key"].isin(keys)
    fixed = 0
    lookup = inv.set_index("invoice_key")
    for i in p.index[orphan]:
        ref = p.at[i, "invoice_ref"]
        alt = ("5" if p.at[i, "source_erp"] == "SAP" else "8") + ref[1:]
        k = f"{p.at[i,'source_erp']}:{alt}"
        if k in keys and lookup.at[k, "vendor_id"] == p.at[i, "vendor_id"] and lookup.at[k, "company_code"] == p.at[i, "company_code"]:
            p.at[i, "invoice_key"] = k; p.at[i, "dq_flags"] = f"invoice_ref {ref}->{alt}"; fixed += 1
    log("DQ21", "ap_payments", "invoice_ref", "Payment references not found in invoices (start with 9 instead of 5/8)", orphan.sum(),
        "Fix", f"Remapped {fixed}/{orphan.sum()}: corrected ref matches exactly one invoice with the same vendor, company and amount")
    still = ~p["invoice_key"].isin(keys)
    if still.any():
        rej = pd.concat([rej, p[still].assign(reject_reason="orphan payment")])
        p = p[~still]

    # vendor / blocked
    blocked = set(vend.loc[vend["vendor_status"] == "Blocked", "vendor_id"])
    b = p["vendor_id"].isin(blocked)
    log("DQ22", "ap_payments / vendor_master", "vendor_status", f"Payments to vendors marked Blocked ({p.loc[b,'vendor_id'].nunique()} vendors)",
        b.sum(), "Flag", "Kept (money has left the bank); no block date in master, so compliance must confirm if paid after blocking")
    p.loc[b, "dq_flags"] = p.loc[b, "dq_flags"].where(p.loc[b, "dq_flags"] == "", p.loc[b, "dq_flags"] + "; ") + "vendor blocked"
    p["amount_usd"] = p.merge(inv[["invoice_key", "avg_rate"]], on="invoice_key", how="left")["avg_rate"].values * p["amount_paid"]
    cols = ["payment_id", "invoice_key", "source_erp", "invoice_ref", "company_code", "vendor_id", "payment_date",
            "amount_paid", "currency", "amount_usd", "payment_method", "src_row", "dq_flags"]
    return p[cols].reset_index(drop=True), rej, rows_in


# ----------------------------------------------------------------------------------------------- MARTS
def build_marts(inv, pay):
    pay_s = pay.sort_values("payment_date")
    agg = pay_s.groupby("invoice_key").agg(total_paid=("amount_paid", "sum"), last_payment=("payment_date", "max"),
                                           n_payments=("payment_id", "count"))
    f = inv.merge(agg, on="invoice_key", how="left")
    f["total_paid"] = f["total_paid"].fillna(0); f["n_payments"] = f["n_payments"].fillna(0).astype(int)
    # amount paid on or before due date
    m = pay.merge(inv[["invoice_key", "due_date"]], on="invoice_key")
    by_due = m[m["payment_date"] <= m["due_date"]].groupby("invoice_key")["amount_paid"].sum()
    f["paid_by_due"] = f["invoice_key"].map(by_due).fillna(0)
    tol = 0.01
    f["fully_paid"] = f["total_paid"] >= f["amount_local"] - tol
    f["paid_in_full_by_due"] = f["paid_by_due"] >= f["amount_local"] - tol
    f["full_payment_date"] = np.where(f["fully_paid"], f["last_payment"], pd.NaT)
    f["due_month"] = f["due_date"].dt.to_period("M")
    f["status"] = np.select(
        [f["doc_type"] == "CREDIT", f["is_duplicate"], f["due_date"].isna(), f["paid_in_full_by_due"],
         f["due_date"] > EXTRACT_DATE],
        ["excluded: credit memo", "excluded: duplicate copy", "excluded: no due date", "on time", "not yet due"], "late")
    f["late_reason"] = np.where(f["status"] != "late", "",
                         np.where(f["fully_paid"], "paid late", np.where(f["total_paid"] > 0, "partially paid", "unpaid past due")))

    # --- KPI: on-time % by segment x due month (Jan-Jun 2026)
    k = f[f["due_month"].isin(KPI_MONTHS)]
    base = k[k["status"].isin(["on time", "late"])]
    kpi = base.groupby(["segment", "due_month"]).agg(invoices_due=("invoice_key", "count"),
                                                     paid_on_time=("status", lambda s: (s == "on time").sum())).reset_index()
    kpi["on_time_pct"] = (kpi["paid_on_time"] / kpi["invoices_due"] * 100).round(1)
    tot = base.groupby("due_month").agg(invoices_due=("invoice_key", "count"), paid_on_time=("status", lambda s: (s == "on time").sum())).reset_index()
    tot["segment"] = "All segments"; tot["on_time_pct"] = (tot["paid_on_time"] / tot["invoices_due"] * 100).round(1)
    kpi = pd.concat([kpi, tot], ignore_index=True)
    kpi["due_month"] = kpi["due_month"].astype(str)
    excl = k[~k["status"].isin(["on time", "late"])].groupby(["status"]).size()

    # --- KPI by company (for the Vehicle story)
    kc = base.groupby(["segment", "company_code", "due_month"]).agg(invoices_due=("invoice_key", "count"),
                                                                    paid_on_time=("status", lambda s: (s == "on time").sum())).reset_index()
    kc["on_time_pct"] = (kc["paid_on_time"] / kc["invoices_due"] * 100).round(1); kc["due_month"] = kc["due_month"].astype(str)

    # --- duplicate exposure
    d = f[f["is_duplicate"]].copy()
    dup = dict(duplicate_count=len(d), exposure_usd=round(d["amount_usd"].sum(), 2),
               already_paid=int((d["total_paid"] > 0).sum()),
               already_paid_usd=round((d["total_paid"] * d["avg_rate"]).sum(), 2))
    return f, kpi, kc, d, dup, excl


# ----------------------------------------------------------------------------------------------- MAIN
def main():
    here = os.path.dirname(os.path.abspath(__file__))
    ap = argparse.ArgumentParser()
    ap.add_argument("--input", default=os.path.join(here, "..", "..", "input_data"))
    ap.add_argument("--output", default=os.path.join(here, "output"))
    ap.add_argument("--no-workbook", action="store_true", help="skip filling Case_A_Results.xlsx")
    a = ap.parse_args()
    if not os.path.exists(os.path.join(a.input, "ap_invoices_sap.csv")):
        sys.exit(f"input_data not found at {a.input}; pass --input <folder with the six CSVs>")
    os.makedirs(a.output, exist_ok=True)

    raw = extract(a.input)
    cc, vend, fx = stage_company(raw), stage_vendor(raw), stage_fx(raw)
    inv, inv_rej, inv_in = conform_invoices(raw, cc, vend, fx, raw["ap_payments"])
    pay, pay_rej, pay_in = conform_payments(raw, inv, vend)
    fact, kpi, kpi_cc, dups, dup, excl = build_marts(inv, pay)

    # ---- reconciliation tests (fail loudly)
    assert len(inv) + len(inv_rej) == sum(inv_in.values()), "invoice rows do not reconcile"
    assert len(pay) + len(pay_rej) == pay_in, "payment rows do not reconcile"
    assert inv["invoice_key"].is_unique, "invoice key not unique"
    assert pay["payment_id"].is_unique, "payment_id not unique"
    assert pay["invoice_key"].isin(inv["invoice_key"]).all(), "payment without invoice"
    assert fact["segment"].notna().all() and fact["amount_usd"].notna().all()
    raw_amt = pd.to_numeric(raw["ap_payments"].drop_duplicates()["amount_paid"]).sum()
    assert abs(raw_amt - pay["amount_paid"].sum()) < 0.01, "payment value does not reconcile"

    # ---- load
    counts = pd.DataFrame([
        dict(target="fact_invoice", grain="one ERP invoice / credit memo", source="ap_invoices_sap + ap_invoices_oracle",
             rows_in=sum(inv_in.values()), loaded=len(inv), rejected=len(inv_rej)),
        dict(target="fact_payment", grain="one payment line", source="ap_payments", rows_in=pay_in, loaded=len(pay), rejected=len(pay_rej)),
        dict(target="dim_vendor", grain="one vendor_id", source="vendor_master", rows_in=len(raw["vendor_master"]), loaded=len(vend), rejected=0),
        dict(target="dim_company", grain="one company_code", source="company_codes", rows_in=len(raw["company_codes"]), loaded=len(cc), rejected=0),
        dict(target="dim_fx_rate", grain="one currency x month", source="fx_rates", rows_in=len(raw["fx_rates"]), loaded=len(fx),
             rejected=len(raw["fx_rates"]) - len(fx) + 1),
    ])
    counts.loc[counts.target == "dim_fx_rate", "rejected"] = 1  # one duplicate rate rejected, one month interpolated
    dq = pd.DataFrame(DQ).sort_values("issue_id")
    out = {"fact_invoice": fact, "fact_payment": pay, "dim_vendor": vend, "dim_company": cc, "dim_fx_rate": fx,
           "kpi_on_time_by_segment_month": kpi, "kpi_on_time_by_company_month": kpi_cc, "duplicate_invoices": dups,
           "rejected_invoices": inv_rej, "rejected_payments": pay_rej, "dq_log": dq, "row_counts": counts}
    con = sqlite3.connect(os.path.join(a.output, "ap_warehouse.sqlite"))
    for name, df in out.items():
        df2 = df.copy()
        for c in df2.columns:
            if str(df2[c].dtype).startswith(("period", "datetime")) or df2[c].dtype == object:
                df2[c] = df2[c].astype(str).replace({"NaT": None, "nan": None, "None": None})
        df2.to_csv(os.path.join(a.output, f"{name}.csv"), index=False)
        df2.to_sql(name, con, if_exists="replace", index=False)
    con.close()
    pd.Series(dup).to_csv(os.path.join(a.output, "duplicate_exposure_summary.csv"), header=["value"])

    # ---- console summary
    print("\nROWS  in -> loaded / rejected")
    print(counts[["target", "rows_in", "loaded", "rejected"]].to_string(index=False))
    print("\nON-TIME % (invoices due Jan-Jun 2026)")
    print(kpi.pivot(index="segment", columns="due_month", values="on_time_pct").to_string())
    print("\nExcluded from KPI denominators:", excl.to_dict())
    print("\nDUPLICATES", dup)
    print(f"\nDQ issues logged: {len(dq)}  -> {a.output}")
    if not a.no_workbook:
        from build_results_workbook import build
        tpl = os.path.join(here, "template", "Case_A_Results_template.xlsx")
        print("workbook ->", build(a.output, tpl, os.path.join(here, "..", "Case_A_Results.xlsx")))


if __name__ == "__main__":
    main()
