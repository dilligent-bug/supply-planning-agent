"""Validate the master + transaction Excel templates and load them into SQLite.

Usage (from the repo root, venv active):
    python -m src.db.import_excel
    python -m src.db.import_excel --master path/to/master.xlsx --transaction path/to/txn.xlsx

Nothing is written to the database unless there are zero errors. Warnings never block the load.
"""
from __future__ import annotations

import argparse
import datetime as dt
import sqlite3
import sys
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[2]
TEMPLATE_VERSION = "1.0"
DEFAULT_MASTER = ROOT / "data" / "templates" / "master_data_pharma_v1.0.xlsx"
DEFAULT_TXN = ROOT / "data" / "templates" / "transaction_data_pharma_v1.0.xlsx"
DEFAULT_DB = ROOT / "data" / "db" / "planning.db"


def col(kind, req=True, enum=None, lo=None, hi=None):
    return {"kind": kind, "req": req, "enum": enum, "lo": lo, "hi": hi}


# ---------------------------------------------------------------- schema
MASTER = {
    "item": {"key": ["sku"], "cols": {
        "sku": col("id"), "description": col("str"), "type": col("str", enum={"FG", "CMP"}),
        "family": col("str"), "abc": col("str", enum={"A", "B", "C"}), "uom": col("str"),
        "unit_cost": col("num", lo=0), "price": col("num", False, lo=0),
        "min_lot_size": col("num", False, lo=0), "max_lot_size": col("num", False, lo=0)}},
    "location": {"key": ["loc_id"], "cols": {
        "loc_id": col("id"), "name": col("str"), "type": col("str", enum={"PLANT", "DC"}), "region": col("str")}},
    "supplier": {"key": ["supplier_id"], "cols": {
        "supplier_id": col("id"), "name": col("str"), "category": col("str"),
        "reliability_pct": col("num", lo=0, hi=100), "avg_delay_days": col("num", lo=0), "currency": col("str")}},
    "supplier_item": {"key": ["supplier_id", "sku"], "cols": {
        "supplier_id": col("id"), "sku": col("id"), "description": col("str", False), "price": col("num", lo=0),
        "moq": col("num", lo=0), "lot_multiple": col("num", lo=1), "lead_time_days": col("int", lo=0)}},
    "lane": {"key": ["lane_id"], "cols": {
        "lane_id": col("id"), "from_loc": col("id"), "to_loc": col("id"),
        "mode": col("str", enum={"ROAD", "AIR", "SEA", "RAIL"}),
        "transit_days": col("int", lo=0), "cost_per_unit": col("num", lo=0)}},
    "sourcing_rule": {"key": ["sku", "to_loc", "rule_type", "source"], "cols": {
        "sku": col("id"), "to_loc": col("id"), "rule_type": col("str", enum={"BUY", "MAKE", "TRANSFER"}),
        "source": col("id"), "lead_time_days": col("int", lo=0), "priority": col("int", lo=1)}},
    "bom": {"key": ["parent_sku", "child_sku"], "cols": {
        "parent_sku": col("id"), "child_sku": col("id"), "qty_per": col("num", lo=0), "scrap_pct": col("num", lo=0, hi=100)}},
    "resource": {"key": ["resource_id"], "cols": {
        "resource_id": col("id"), "plant": col("id"), "name": col("str"),
        "weekly_capacity_hrs": col("num", lo=0), "efficiency_pct": col("num", lo=0, hi=100)}},
    "routing": {"key": ["sku", "resource_id"], "cols": {
        "sku": col("id"), "resource_id": col("id"), "hrs_per_unit": col("num", lo=0)}},
    "planning_params": {"key": ["sku", "loc_id"], "cols": {
        "sku": col("id"), "loc_id": col("id"), "safety_stock": col("num", lo=0), "lot_size": col("num", lo=1),
        "min_order": col("num", lo=0), "frozen_weeks": col("int", lo=0)}},
    "calendar": {"key": ["week_id"], "cols": {
        "week_id": col("id"), "week_start": col("date"), "working_days": col("int", lo=0, hi=7)}},
}

TXN = {
    "inventory": {"key": ["sku", "loc_id", "snapshot_date"], "cols": {
        "sku": col("id"), "loc_id": col("id"), "on_hand": col("num", lo=0), "snapshot_date": col("date")}},
    "purchase_order": {"key": ["po_id"], "cols": {
        "po_id": col("id"), "sku": col("id"), "supplier_id": col("id"), "qty": col("num", lo=0),
        "due_date": col("date"), "status": col("str", enum={"OPEN", "CONFIRMED", "DELAYED", "RECEIVED"})}},
    "work_order": {"key": ["wo_id"], "cols": {
        "wo_id": col("id"), "sku": col("id"), "plant": col("id"), "qty": col("num", lo=0), "due_date": col("date"),
        "status": col("str", enum={"PLANNED", "RELEASED", "IN_PROGRESS", "COMPLETE"})}},
    "customer_order": {"key": ["order_id"], "cols": {
        "order_id": col("id"), "sku": col("id"), "loc_id": col("id"), "qty": col("num", lo=0),
        "due_date": col("date"), "priority": col("int", lo=1, hi=5), "revenue": col("num", lo=0)}},
    "forecast": {"key": ["sku", "loc_id", "week_id"], "cols": {
        "sku": col("id"), "loc_id": col("id"), "week_id": col("id"), "qty": col("num", lo=0), "prior_qty": col("num", lo=0)}},
}

FOREIGN_KEYS = [  # (table, column, ref_table, ref_column)
    ("supplier_item", "supplier_id", "supplier", "supplier_id"), ("supplier_item", "sku", "item", "sku"),
    ("lane", "from_loc", "location", "loc_id"), ("lane", "to_loc", "location", "loc_id"),
    ("sourcing_rule", "sku", "item", "sku"), ("sourcing_rule", "to_loc", "location", "loc_id"),
    ("bom", "parent_sku", "item", "sku"), ("bom", "child_sku", "item", "sku"),
    ("resource", "plant", "location", "loc_id"), ("routing", "sku", "item", "sku"),
    ("routing", "resource_id", "resource", "resource_id"),
    ("planning_params", "sku", "item", "sku"), ("planning_params", "loc_id", "location", "loc_id"),
    ("inventory", "sku", "item", "sku"), ("inventory", "loc_id", "location", "loc_id"),
    ("purchase_order", "sku", "item", "sku"), ("purchase_order", "supplier_id", "supplier", "supplier_id"),
    ("work_order", "sku", "item", "sku"), ("work_order", "plant", "location", "loc_id"),
    ("customer_order", "sku", "item", "sku"), ("customer_order", "loc_id", "location", "loc_id"),
    ("forecast", "sku", "item", "sku"), ("forecast", "loc_id", "location", "loc_id"),
    ("forecast", "week_id", "calendar", "week_id"),
]


# ---------------------------------------------------------------- reporting
class Report:
    def __init__(self):
        self.errors, self.warnings = [], []

    def err(self, book, sheet, row, msg):
        self.errors.append(f"[{book}] {sheet}{f' row {row}' if row else ''}: {msg}")

    def warn(self, book, sheet, row, msg):
        self.warnings.append(f"[{book}] {sheet}{f' row {row}' if row else ''}: {msg}")


# ---------------------------------------------------------------- reading
def is_blank(v):
    return v is None or (isinstance(v, str) and not v.strip())


def convert(v, name, s):
    if is_blank(v):
        if s["req"]:
            raise ValueError(f"'{name}' is required but empty (if the cell holds a formula, open the file in Excel and save it)")
        return None
    kind = s["kind"]
    if kind == "id":
        if isinstance(v, float) and v.is_integer():
            v = int(v)
        return str(v).strip()
    if kind == "str":
        out = str(v).strip()
        if s["enum"]:
            out = out.upper()
            if out not in s["enum"]:
                raise ValueError(f"'{name}' must be one of {sorted(s['enum'])}, got {v!r}")
        return out
    if kind in ("num", "int"):
        try:
            f = float(v)
        except (TypeError, ValueError):
            raise ValueError(f"'{name}' must be a number, got {v!r}")
        if kind == "int":
            if not f.is_integer():
                raise ValueError(f"'{name}' must be a whole number, got {v!r}")
            f = int(f)
        if s["lo"] is not None and f < s["lo"]:
            raise ValueError(f"'{name}' must be >= {s['lo']}, got {v!r}")
        if s["hi"] is not None and f > s["hi"]:
            raise ValueError(f"'{name}' must be <= {s['hi']}, got {v!r}")
        return f
    if kind == "date":
        if isinstance(v, dt.datetime):
            return v.date().isoformat()
        if isinstance(v, dt.date):
            return v.isoformat()
        try:
            return pd.to_datetime(str(v)).date().isoformat()
        except Exception:
            raise ValueError(f"'{name}' must be a date, got {v!r}")
    raise ValueError(f"unknown kind {kind}")


def read_config(wb, book, expected_type, rep):
    cfg = {}
    if "Config" not in wb.sheetnames:
        rep.err(book, "Config", None, "sheet is missing")
        return cfg
    for row in wb["Config"].iter_rows(min_row=2, values_only=True):
        if row and not is_blank(row[0]):
            cfg[str(row[0]).strip()] = row[1]
    if str(cfg.get("template_version")) != TEMPLATE_VERSION:
        rep.err(book, "Config", None, f"template_version must be {TEMPLATE_VERSION}, got {cfg.get('template_version')!r}")
    if str(cfg.get("template_type", "")).upper() != expected_type:
        rep.err(book, "Config", None, f"template_type must be {expected_type}, got {cfg.get('template_type')!r} (wrong workbook?)")
    return cfg


def read_book(path, schema, book, expected_type, rep):
    if not Path(path).exists():
        rep.err(book, "file", None, f"not found: {path}")
        return {}, {}
    wb = load_workbook(path, data_only=True)  # cached values, so formulas saved by Excel are fine
    cfg = read_config(wb, book, expected_type, rep)
    tables = {}
    for name, spec in schema.items():
        if name not in wb.sheetnames:
            rep.err(book, name, None, "sheet is missing")
            continue
        rows = list(wb[name].iter_rows(values_only=True))
        header = [str(h).strip() if h is not None else None for h in (rows[0] if rows else [])]
        idx = {h: i for i, h in enumerate(header) if h}
        missing = [c for c, s in spec["cols"].items() if s["req"] and c not in idx]
        if missing:
            rep.err(book, name, 1, f"missing required column(s): {missing}")
            continue
        extras = [h for h in idx if h not in spec["cols"]]
        if extras:
            rep.warn(book, name, 1, f"extra column(s) ignored: {extras}")
        records = []
        for n, row in enumerate(rows[1:], start=2):
            raw = {c: (row[idx[c]] if c in idx and idx[c] < len(row) else None) for c in spec["cols"]}
            if all(is_blank(v) for v in raw.values()):
                continue
            rec = {"_row": n}
            for c, s in spec["cols"].items():
                try:
                    rec[c] = convert(raw[c], c, s)
                except ValueError as e:
                    rep.err(book, name, n, str(e))
                    rec[c] = None
            records.append(rec)
        df = pd.DataFrame(records, columns=["_row"] + list(spec["cols"]))
        if df.empty:
            rep.warn(book, name, None, "sheet has no data rows")
        dups = df[df.duplicated(spec["key"], keep=False) & df[spec["key"]].notna().all(axis=1)]
        for _, r in dups.iterrows():
            rep.err(book, name, int(r["_row"]), f"duplicate key {tuple(r[k] for k in spec['key'])}")
        tables[name] = df
    return tables, cfg


# ---------------------------------------------------------------- cross-checks
def book_of(table):
    return "master" if table in MASTER else "transaction"


def check_foreign_keys(T, rep):
    for table, c, ref, rc in FOREIGN_KEYS:
        if table not in T or ref not in T:
            continue
        valid = set(T[ref][rc].dropna())
        for _, r in T[table].iterrows():
            if r[c] is not None and r[c] not in valid:
                rep.err(book_of(table), table, int(r["_row"]), f"{c} '{r[c]}' not found in {ref}.{rc}")


def check_master_logic(T, cfg, rep):
    need = ["item", "location", "supplier", "supplier_item", "lane", "sourcing_rule", "bom", "routing", "planning_params", "calendar"]
    if any(n not in T for n in need):
        return
    item, sr, bom = T["item"], T["sourcing_rule"], T["bom"]
    fg = set(item[item.type == "FG"].sku)
    cmp_ = set(item[item.type == "CMP"].sku)
    si = {(r.supplier_id, r.sku): r for r in T["supplier_item"].itertuples()}
    lanes = {(r.from_loc, r.to_loc): r for r in T["lane"].itertuples()}
    loc_type = dict(zip(T["location"].loc_id, T["location"].type))

    for r in sr.itertuples():
        if r.rule_type == "BUY":
            s = si.get((r.source, r.sku))
            if s is None:
                rep.err("master", "sourcing_rule", r._1, f"BUY {r.sku} from '{r.source}' has no matching row in supplier_item")
            elif s.lead_time_days != r.lead_time_days:
                rep.warn("master", "sourcing_rule", r._1, f"lead time {r.lead_time_days} differs from supplier_item ({s.lead_time_days})")
        elif r.rule_type == "TRANSFER":
            ln = lanes.get((r.source, r.to_loc))
            if ln is None:
                rep.err("master", "sourcing_rule", r._1, f"TRANSFER {r.source} -> {r.to_loc} has no lane")
            elif ln.transit_days != r.lead_time_days:
                rep.warn("master", "sourcing_rule", r._1, f"lead time {r.lead_time_days} differs from lane transit_days ({ln.transit_days})")
        elif r.rule_type == "MAKE":
            if loc_type.get(r.to_loc) != "PLANT":
                rep.warn("master", "sourcing_rule", r._1, f"MAKE at '{r.to_loc}' which is not a PLANT")

    make = set(sr[sr.rule_type == "MAKE"].sku)
    buy = set(sr[sr.rule_type == "BUY"].sku)
    for sku in sorted(fg):
        if sku not in make:
            rep.err("master", "sourcing_rule", None, f"finished good {sku} has no MAKE rule")
        if sku not in set(bom.parent_sku):
            rep.err("master", "bom", None, f"finished good {sku} has no BOM")
        if sku not in set(T["routing"].sku):
            rep.err("master", "routing", None, f"finished good {sku} has no routing")
    for r in bom.itertuples():
        if r.parent_sku not in fg:
            rep.warn("master", "bom", r._1, f"parent {r.parent_sku} is not a finished good")
        if r.child_sku not in cmp_:
            rep.warn("master", "bom", r._1, f"child {r.child_sku} is not a component")
    for sku in sorted(set(bom.child_sku) & cmp_):
        if sku not in buy:
            rep.err("master", "sourcing_rule", None, f"component {sku} is used in a BOM but has no BUY rule")
    for r in item.itertuples():
        if pd.notna(r.min_lot_size) and pd.notna(r.max_lot_size) and r.min_lot_size > r.max_lot_size:
            rep.err("master", "item", r._1, f"min_lot_size {r.min_lot_size} > max_lot_size {r.max_lot_size}")
        if r.type == "FG" and pd.notna(r.price) and r.price < r.unit_cost:
            rep.warn("master", "item", r._1, f"price {r.price} is below unit_cost {r.unit_cost}")

    pp = set(zip(T["planning_params"].sku, T["planning_params"].loc_id))
    for r in sr[sr.rule_type == "TRANSFER"].itertuples():
        if (r.sku, r.to_loc) not in pp:
            rep.warn("master", "planning_params", None, f"no planning_params for {r.sku} at {r.to_loc}")
    no_pp = sorted(c for c in cmp_ if c not in set(T["planning_params"].sku))
    if no_pp:
        rep.warn("master", "planning_params", None, f"{len(no_pp)} component(s) have no planning_params (safety stock will be assumed 0): {no_pp}")

    cal = T["calendar"].sort_values("week_start")
    starts = pd.to_datetime(cal.week_start)
    for r, d in zip(cal.itertuples(), starts):
        if d.weekday() != 0:
            rep.warn("master", "calendar", r._1, f"{r.week_id} starts on a {d.day_name()}, not a Monday")
    gaps = starts.diff().dropna().dt.days
    if (gaps != 7).any():
        rep.warn("master", "calendar", None, "weeks are not spaced exactly 7 days apart")
    horizon = cfg.get("horizon_weeks")
    if horizon is not None and int(horizon) != len(cal):
        rep.warn("master", "Config", None, f"horizon_weeks={horizon} but calendar has {len(cal)} weeks")
    start = cfg.get("planning_start_date")
    if start is not None and len(cal) and pd.to_datetime(start).date() != starts.iloc[0].date():
        rep.warn("master", "Config", None, f"planning_start_date {pd.to_datetime(start).date()} differs from first calendar week {starts.iloc[0].date()}")


def check_transaction_logic(T, rep):
    if "item" not in T:
        return
    price = dict(zip(T["item"].sku, T["item"].price))
    lots = {r.sku: (r.min_lot_size, r.max_lot_size) for r in T["item"].itertuples()}
    si = {(r.supplier_id, r.sku): r for r in T["supplier_item"].itertuples()} if "supplier_item" in T else {}
    if "purchase_order" in T:
        for r in T["purchase_order"].itertuples():
            s = si.get((r.supplier_id, r.sku))
            if s is None:
                rep.warn("transaction", "purchase_order", r._1, f"{r.supplier_id} is not a listed supplier of {r.sku}")
                continue
            if pd.isna(r.qty):
                continue
            if r.qty < s.moq:
                rep.warn("transaction", "purchase_order", r._1, f"qty {r.qty:g} is below MOQ {s.moq:g}")
            if s.lot_multiple and r.qty % s.lot_multiple:
                rep.warn("transaction", "purchase_order", r._1, f"qty {r.qty:g} is not a multiple of {s.lot_multiple:g}")
    if "work_order" in T:
        for r in T["work_order"].itertuples():
            lo, hi = lots.get(r.sku, (None, None))
            if pd.isna(r.qty):
                continue
            if pd.notna(lo) and r.qty < lo or pd.notna(hi) and r.qty > hi:
                rep.warn("transaction", "work_order", r._1, f"qty {r.qty:g} is outside lot limits {lo:g}-{hi:g}")
    if "customer_order" in T:
        for r in T["customer_order"].itertuples():
            p = price.get(r.sku)
            if pd.isna(r.qty) or pd.isna(r.revenue):
                continue
            if p and abs(r.revenue - r.qty * p) > 0.01 * r.qty * p:
                rep.warn("transaction", "customer_order", r._1, f"revenue {r.revenue:g} differs from qty x price ({r.qty * p:g})")
    if "forecast" in T and "calendar" in T and "planning_params" in T:
        weeks = set(T["calendar"].week_id)
        have = T["forecast"].groupby(["sku", "loc_id"]).week_id.apply(set)
        for (sku, loc), w in have.items():
            if weeks - w:
                rep.warn("transaction", "forecast", None, f"{sku} at {loc} has no forecast for {sorted(weeks - w)}")


# ---------------------------------------------------------------- load
def write_db(M, X, cfg_m, cfg_x, db_path):
    db_path = Path(db_path)
    db_path.parent.mkdir(parents=True, exist_ok=True)
    if db_path.exists():
        db_path.unlink()
    with sqlite3.connect(db_path) as conn:
        for tables in (M, X):
            for name, df in tables.items():
                out = df.drop(columns="_row")
                for c, s in (MASTER.get(name) or TXN[name])["cols"].items():
                    if s["kind"] == "int":
                        out[c] = out[c].astype("Int64")
                out.to_sql(name, conn, index=False)
                print(f"  loaded {name:16s}{len(out):4d} rows")
        meta = [("master", k, str(v)) for k, v in cfg_m.items()] + [("transaction", k, str(v)) for k, v in cfg_x.items()]
        pd.DataFrame(meta, columns=["workbook", "key", "value"]).to_sql("config", conn, index=False)
    print(f"\nDatabase written to {db_path}")


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--master", default=str(DEFAULT_MASTER))
    ap.add_argument("--transaction", default=str(DEFAULT_TXN))
    ap.add_argument("--db", default=str(DEFAULT_DB))
    a = ap.parse_args(argv)

    rep = Report()
    M, cfg_m = read_book(a.master, MASTER, "master", "MASTER", rep)
    X, cfg_x = read_book(a.transaction, TXN, "transaction", "TRANSACTION", rep)
    T = {**M, **X}
    check_foreign_keys(T, rep)
    check_master_logic(M, cfg_m, rep)
    check_transaction_logic(T, rep)

    for line in rep.errors:
        print("ERROR", line)
    for line in rep.warnings:
        print("WARN ", line)
    print(f"\n{len(rep.errors)} error(s), {len(rep.warnings)} warning(s)")
    if rep.errors:
        print("Fix the errors and run again. Database NOT written.")
        return 1
    write_db(M, X, cfg_m, cfg_x, a.db)
    return 0


if __name__ == "__main__":
    sys.exit(main())