"""Reference implementation of the two Power Query queries, for checking the M output.

Usage:  python tools/reference_pipeline.py sample/Config.xlsx sample/Input expected_output.csv
Reads the config tables and the statements, applies the same rules and prints the control totals.
"""
import sys, csv, glob, os
import openpyxl

def table(wb, name):
    ws = wb[name]
    rows = list(ws.values)
    head = rows[0]
    return [dict(zip(head, r)) for r in rows[1:] if any(v is not None for v in r)]

def txt(x): return "" if x is None else str(x).strip()
def norm(x): return txt(x).upper()

def main(cfg_path, input_dir, out_path):
    cfg = openpyxl.load_workbook(cfg_path)
    T = {n: table(cfg, n) for n in cfg.sheetnames}
    ccys = [norm(c) for c in txt({r["Parameter"]: r["Value"] for r in T["InputSettings"]}["Currencies"]).split(",")]
    rules = sorted(T["TypeRules"], key=lambda r: r["Priority"])
    smap = [dict(r, Key=norm(r["Bank Security Text"])) for r in T["SecurityMap"] if txt(r["ISIN"]) and norm(r["Status"]) == "ACTIVE"]
    overrides, master, cash = T["TransactionOverrides"], T["PortfolioMaster"], T["CashAccounts"]
    fx_over = T["FXOverrides"]
    portfolio = T["PortfolioConfig"][0]

    # --- Transactions query
    tx = []
    for path in sorted(glob.glob(os.path.join(input_dir, "*.xlsx"))):
        ccy = norm(os.path.basename(path)[:3])
        if ccy not in ccys or os.path.basename(path).startswith("~$"): continue
        ws = openpyxl.load_workbook(path).worksheets[0]
        rows = list(ws.values); head = rows[0]
        for r in rows[1:]:
            d = dict(zip(head, r))
            if d["Value Date"] is None or not txt(d["Order Id"]): continue
            d["Currency"] = ccy; tx.append(d)
    seen = set()
    for d in tx:
        k = (d["Order Id"], d["Currency"], d["Text"], d["Debit amount"], d["Amount credited"])
        if k in seen: raise SystemExit("Repeated transactions in the statements.")
        seen.add(k)

    def classify(d):
        o = [x for x in overrides if txt(x["Order Id"]) == txt(d["Order Id"])]
        if len(o) > 1: return "To Check"
        if len(o) == 1: return txt(o[0]["Type"])
        t = norm(d["Text"])
        for r in rules:
            m, p = norm(r["Match method"]), norm(r["Pattern"])
            if (m == "STARTS WITH" and t.startswith(p)) or (m == "CONTAINS" and p in t) or m == "FALLBACK":
                return txt(r["Type"])
        return "To Check"

    def quantity(d):
        toks = txt(d["Text"]).split()
        if not toks: return None
        tok = (toks[1] if len(toks) > 1 else "") if norm(toks[0]) in ccys else toks[0]
        try: return float(tok.replace(",", ""))
        except ValueError: return None

    def security(d):
        t = txt(d["Text"]); u = t.upper(); toks = t.split(); ty = d["Type"]
        if u.startswith("REDEMPTION "): return t[11:].strip()
        if ty == "Dividend Cash": return t[13:].strip()
        if ty == "Interest": return t[8:].strip()
        if ty == "FX Spot": return t.split("(")[1].split(" ")[0] if "(" in t else "FX Spot"
        if ty == "Security Transaction" and d["Quantity"] is not None:
            return " ".join(toks[2 if norm(toks[0]) in ccys else 1:])
        if ty == "Security Transaction": return t
        return None

    def isin(sec):
        k = norm(sec)
        if not k: return None
        c = [m for m in smap if m["Key"] == k] or [m for m in smap if m["Key"] in k]
        if not c: return None
        best = max(len(m["Key"]) for m in c)
        s = {txt(m["ISIN"]) for m in c if len(m["Key"]) == best}
        return s.pop() if len(s) == 1 else "To Check"

    for d in tx:
        d["Type"] = classify(d)
        d["Quantity"] = quantity(d) if d["Type"] == "Security Transaction" else None
        d["Security"] = security(d)
        d["ISIN"] = isin(d["Security"])
    tx.sort(key=lambda d: (d["Currency"]))
    tx.sort(key=lambda d: (d["Value Date"], d["Order Id"]), reverse=True)

    # --- Import_Query
    UNRES = dict(Name="To Check", ID="To Check", Asset="To Check", Divisor=1)
    def cashrec(c):
        r = [x for x in cash if txt(x["Currency"]) == txt(c)]
        return dict(Name=r[0]["Cash Account"], ID=r[0]["Entity ID"], Asset="Currency", Divisor=1) if len(r) == 1 and isinstance(r[0]["Entity ID"], (int, float)) else UNRES
    def holding(key):
        f = [x for x in master if txt(x["Lookup Key"]) == txt(key) and txt(key) not in ("", "To Check")]
        if not f: return UNRES
        top = [x for x in f if x["Priority"] == max(y["Priority"] for y in f)]
        ids = {x["Entity ID"] for x in top}
        return dict(Name=top[0]["Name"], ID=top[0]["Entity ID"], Asset=top[0]["Asset Type"], Divisor=top[0]["Unit Divisor"]) if len(ids) == 1 else UNRES
    present = lambda x: x is not None and txt(x) != ""
    out = []
    for r in tx:
        oid, tt, ccy = txt(r["Order Id"]), txt(r["Type"]), txt(r["Currency"])
        o = [x for x in overrides if txt(x["Order Id"]) == oid]
        pending = len(o) == 1 and "PENDING" in txt(o[0]["Scope"]).upper()
        isfx = tt == "FX Spot"
        iscash = tt in ("FX Spot", "Interest Expense", "Interest Income", "Fee", "Cash Transfer")
        H = UNRES if pending else cashrec(ccy) if iscash else holding(r["ISIN"])
        if tt == "Security Transaction": ty = "Buy" if present(r["Debit amount"]) else "Sell" if present(r["Amount credited"]) else "To Check"
        elif isfx: ty = "Foreign Exchange"
        elif tt == "Dividend Cash": ty = "Dividend"
        elif tt == "Interest": ty = "Dividend" if H["Asset"] in ("Bond", "Fund") else "Interest Income"
        elif tt == "Fee": ty = "Account Fee"
        elif tt in ("Buy", "Sell", "Interest Expense", "Interest Income", "Account Fee"): ty = tt
        else: ty = "To Check"
        deb = [x for x in tx if txt(x["Order Id"]) == oid and present(x["Debit amount"])]
        cre = [x for x in tx if txt(x["Order Id"]) == oid and present(x["Amount credited"])]
        f = [x for x in fx_over if txt(x["Order Id"]) == oid]
        amount = abs(deb[0]["Debit amount"] if isfx and len(deb) == 1 else r["Debit amount"] if present(r["Debit amount"]) else r["Amount credited"] if present(r["Amount credited"]) else 0)
        if not isfx: oc = ""
        elif not present(r["Debit amount"]): oc = "DELETE" if len(deb) == 1 else "To Check"
        elif len(cre) == 1: oc = txt(cre[0]["Currency"])
        elif len(f) == 1: oc = txt(f[0]["Other Currency"])
        else: oc = "To Check"
        ocash = "DELETE" if oc == "DELETE" else "" if not isfx else cashrec(oc)["Name"]
        if not isfx: ou = ""
        elif oc == "DELETE": ou = "DELETE"
        elif ocash == "To Check": ou = "To Check"
        elif len(cre) == 1: ou = abs(cre[0]["Amount credited"])
        elif len(f) == 1: ou = abs(f[0]["Other Units"])
        else: ou = "To Check"
        if isfx: units = amount
        elif pending and ty in ("Buy", "Sell"): units = "To Check"
        elif present(r["Quantity"]): units = abs(r["Quantity"]) / H["Divisor"]
        elif ty in ("Buy", "Sell"): units = "To Check"
        else: units = ""
        out.append([portfolio["Name"], portfolio["Entity ID"], H["Name"], H["ID"], H["Asset"], ty, r["Value Date"].date().isoformat(),
                    amount, units, cashrec(ccy)["Name"], ccy, r["Text"], ou, ocash, oc, 0])
    cols = ["Portfolio","Portfolio ID","Instrument","Instrument ID","Instrument Type","Type","Date","Amount","Units","Cash Account","Currency","Comments","Other Units","Other Cash Account","Other Currency","Fee"]
    with open(out_path, "w", newline="", encoding="utf-8") as fh:
        w = csv.writer(fh); w.writerow(cols); w.writerows(out)

    # --- Control totals
    to_check = sum(1 for r in out for v in r if v == "To Check")
    delete = sum(1 for r in out if r[12] == "DELETE")
    clean = [r for r in out if "To Check" not in r and "DELETE" not in r]
    print(f"Transactions consolidated : {len(tx)}")
    print(f"'To Check' occurrences    : {to_check}  (must be 0 before import)")
    print(f"DELETE rows (not imported): {delete}")
    print(f"Rows without alerts       : {len(clean)} of {len(out) - delete} importable")

if __name__ == "__main__":
    main(*sys.argv[1:4])
