#!/usr/bin/env python3
"""
Product catalogue updater
=========================
Updates a Product Excel (catalogue) from a Farmer Extract Excel (delivery sheet):

  * Sale Price  -> overwritten with the farmer's Sale Price
  * MRP         -> overwritten with the farmer's MRP
  * Stock       -> existing stock + delivered quantity

Products are matched by name with fuzzy matching (spelling, word order, extra
words, Hindi/English synonyms), then the right size variant is picked using the
pack size. Anything uncertain is NOT updated - it is sent to a Manual Review
sheet instead. Products that are not in the catalogue are reported as new.

Only the three target cells of a matched row are written. Every other cell,
style, column width and filter of the workbook is left as it was, and this is
re-checked after saving.

Usage:
    python update_products.py --products "Product Details XL.xls" \
                              --farmer "Farmer Extract XL.xls" --out output

Run `python update_products.py -h` for all options.
"""
from __future__ import annotations

import argparse
import csv
import hashlib
import json
import math
import re
import sys
import unicodedata
import warnings
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from rapidfuzz import fuzz

HERE = Path(__file__).resolve().parent
# openpyxl warns about an Excel extension it does not need; it is harmless here
warnings.filterwarnings("ignore", message="Unknown extension is not supported")


# --------------------------------------------------------------------------- #
# Small helpers
# --------------------------------------------------------------------------- #
def load_config(path: Path) -> dict:
    with open(path, encoding="utf-8") as f:
        return json.load(f)


def to_number(value):
    """Turn '₹ 1,050', ' 55 ', '30rs', 45 into a float. Returns None if not a usable number."""
    if value is None:
        return None
    if isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        return None if (isinstance(value, float) and math.isnan(value)) else float(value)
    text = str(value).strip().lower().replace(",", "")
    text = re.sub(r"(₹|rs\.?|inr)", "", text).strip()
    if text in {"", "-", "na", "n/a", "nan", "none", "null"}:
        return None
    m = re.fullmatch(r"-?\d+(\.\d+)?", text)
    return float(text) if m else None


def clean_number_for_cell(x: float):
    """Write 55 instead of 55.0 when the value is whole."""
    return int(x) if float(x).is_integer() else round(x, 2)


def ascii_text(text: str) -> str:
    """Lower-case, drop Devanagari / accents / symbols, keep letters, digits and '/'."""
    text = unicodedata.normalize("NFKD", str(text or ""))
    text = "".join(ch for ch in text if ord(ch) < 128)
    return text.lower()


def find_header(ws, wanted: dict, max_scan: int = 10):
    """Locate the header row and map logical column names -> column index (1-based)."""
    for r in range(1, min(ws.max_row, max_scan) + 1):
        headers = {}
        for c in range(1, ws.max_column + 1):
            v = ws.cell(r, c).value
            if v is not None:
                headers[re.sub(r"\s+", " ", str(v).strip().lower())] = c
        mapping = {}
        for key, aliases in wanted.items():
            for a in aliases:
                if a.lower() in headers:
                    mapping[key] = headers[a.lower()]
                    break
        if len(mapping) >= max(3, len(wanted) // 2):
            return r, mapping
    raise ValueError(f"Could not find a header row in sheet '{ws.title}'.")


def open_workbook(path: Path, data_only: bool = False):
    """
    Open .xlsx / .xlsm and also '.xls' files that are really xlsx inside (as in this
    assignment). A genuine old binary .xls is converted in memory (values only).
    """
    with open(path, "rb") as f:
        magic = f.read(4)
    if magic[:2] == b"PK":  # zip container = xlsx, whatever the extension says
        with open(path, "rb") as f:
            # data_only=True gives the saved result of formulas (e.g. Count of Pack = D2/G2)
            return openpyxl.load_workbook(f, data_only=data_only), False
    # Legacy binary .xls
    import xlrd  # noqa: WPS433

    book = xlrd.open_workbook(str(path))
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for sh in book.sheets():
        ws = wb.create_sheet(sh.name)
        for r in range(sh.nrows):
            for c in range(sh.ncols):
                ws.cell(r + 1, c + 1, sh.cell_value(r, c))
    return wb, True


def sha256_of(path: Path) -> str:
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


# --------------------------------------------------------------------------- #
# Name normalisation
# --------------------------------------------------------------------------- #
class NameNormaliser:
    def __init__(self, cfg: dict):
        self.noise_words = set(cfg["noise_words"])
        self.generic_words = set(cfg["generic_words"])
        self.noise_patterns = [re.compile(p, re.I) for p in cfg["noise_patterns"]]
        # longest phrases first so "phool gobhi" wins over "gobhi"
        self.synonyms = sorted(cfg["synonyms"].items(), key=lambda kv: -len(kv[0]))

    @staticmethod
    def _singular(tok: str) -> str:
        if len(tok) > 4 and tok.endswith("ies"):
            return tok[:-3] + "y"
        if len(tok) > 4 and tok.endswith("ves"):
            return tok[:-3] + "f"          # leaves -> leaf
        if len(tok) > 3 and tok.endswith("es") and tok[-3] in "sxz":
            return tok[:-2]
        if len(tok) > 3 and tok.endswith("s") and not tok.endswith("ss"):
            return tok[:-1]                # bananas -> banana
        return tok

    def tokens(self, text: str) -> list[str]:
        text = ascii_text(text)
        for p in self.noise_patterns:
            text = p.sub(" ", text)
        text = re.sub(r"[^a-z0-9 ]+", " ", text)
        toks = []
        for t in text.split():
            if t in self.noise_words or t.isdigit():
                continue
            toks.append(self._singular(t))
        return toks

    def norm(self, text: str) -> str:
        return " ".join(self.tokens(text))

    def with_synonyms(self, norm_text: str) -> str:
        out = f" {norm_text} "
        for k, v in self.synonyms:
            out = re.sub(rf"\b{re.escape(self.norm(k))}\b", self.norm(v), out)
        return re.sub(r"\s+", " ", out).strip()

    def aliases(self, raw_name: str) -> set[str]:
        """
        All the ways a catalogue/farmer name can be written:
        'Palak / Spinach - Natural' -> {'palak spinach', 'palak', 'spinach'}
        'Raw Banana (For Curry) - Natural' -> {'raw banana for curry', 'raw banana'}
        """
        raw = str(raw_name or "")
        names = {raw, re.sub(r"\([^)]*\)", " ", raw)}  # with and without brackets
        for n in list(names):
            for part in re.split(r"/", n):
                names.add(part)
        out = set()
        for n in names:
            base = self.norm(n)
            if base:
                out.add(base)
                out.add(self.with_synonyms(base))
        return {a for a in out if a}

    def core_tokens(self, norm_text: str) -> set[str]:
        return {t for t in norm_text.split() if t not in self.generic_words and len(t) > 2}


def name_score(a: str, b: str) -> float:
    """Blend of order-insensitive measures. token_sort punishes extra words,
    token_set rewards one name containing the other."""
    return 0.6 * fuzz.token_sort_ratio(a, b) + 0.4 * fuzz.token_set_ratio(a, b)


# --------------------------------------------------------------------------- #
# Pack sizes and units
# --------------------------------------------------------------------------- #
@dataclass
class Size:
    dim: str | None                 # 'weight_g' | 'volume_ml' | 'count' | None
    value: float | None             # in base units (g / ml / count)
    low: float | None = None        # weight range for "Piece (450-550 gm)" items
    high: float | None = None
    text: str = ""

    def describe(self):
        if self.dim is None or self.value is None:
            return "unknown"
        unit = {"weight_g": "g", "volume_ml": "ml", "count": "unit(s)"}[self.dim]
        rng = f" (~{self.low:g}-{self.high:g} g)" if self.low else ""
        return f"{self.value:g} {unit}{rng}"


class Units:
    def __init__(self, cfg: dict):
        self.table = {}
        for dim, mapping in cfg["units"].items():
            for name, factor in mapping.items():
                self.table[name] = (dim, factor)

    def lookup(self, unit_text):
        u = re.sub(r"[^a-z]", "", ascii_text(unit_text))
        if u in self.table:
            return self.table[u]
        if u.endswith("s") and u[:-1] in self.table:
            return self.table[u[:-1]]
        return None, None

    def size(self, qty, unit_text) -> Size:
        unit_raw = str(unit_text or "")
        # unit cells like '250gm' carry the number themselves
        m = re.fullmatch(r"\s*(\d+(?:\.\d+)?)\s*([A-Za-z]+)\s*", unit_raw)
        if m:
            qty, unit_raw = float(m.group(1)), m.group(2)
        dim, factor = self.lookup(unit_raw)
        q = to_number(qty)
        if dim is None or q is None:
            return Size(None, None, text=f"{qty} {unit_text}")
        return Size(dim, q * factor, text=f"{qty:g} {unit_raw}" if isinstance(qty, float) else f"{qty} {unit_raw}")

    @staticmethod
    def weight_hint(text) -> tuple[float, float] | None:
        """'450-550 gm', 'Approx 500 - 600 gm', '950-1050gm', '1 kg' -> (low_g, high_g)"""
        t = ascii_text(text)
        m = re.search(r"(\d+(?:\.\d+)?)\s*(?:-|to)\s*(\d+(?:\.\d+)?)\s*(kg|gm|g)\b", t)
        if m:
            f = 1000 if m.group(3) == "kg" else 1
            return float(m.group(1)) * f, float(m.group(2)) * f
        m = re.search(r"(\d+(?:\.\d+)?)\s*(kg|gm|g)\b", t)
        if m:
            f = 1000 if m.group(2) == "kg" else 1
            v = float(m.group(1)) * f
            return v, v
        return None


def sizes_match(farmer: Size, cat: Size, tol: float) -> bool:
    if farmer.value is None or cat.value is None:
        return False
    if farmer.dim == cat.dim:
        return abs(farmer.value - cat.value) <= tol * max(cat.value, 1e-9)
    if farmer.dim == "weight_g" and cat.dim == "count" and cat.low:
        return cat.low * (1 - tol) <= farmer.value <= cat.high * (1 + tol)
    return False


# --------------------------------------------------------------------------- #
# Data records
# --------------------------------------------------------------------------- #
@dataclass
class CatRow:
    excel_row: int
    parent: str
    child: str
    item_code: str
    sale_price: float | None
    mrp: float | None
    stock: float | None
    size: Size
    category: str
    sub_category: str


@dataclass
class FarmerRow:
    excel_row: int
    name: str
    category: str
    delivered: float | None
    unit: str
    pack_size: float | None
    pack_count: float | None
    sale_price: float | None
    mrp: float | None
    pack: Size = None
    raw: dict = field(default_factory=dict)


@dataclass
class Candidate:
    parent: str
    score: float
    rows: list
    notes: list


# --------------------------------------------------------------------------- #
# Main engine
# --------------------------------------------------------------------------- #
class Updater:
    def __init__(self, cfg: dict, stock_mode: str):
        self.cfg = cfg
        self.m = cfg["matching"]
        self.stock_mode = stock_mode
        self.normer = NameNormaliser(cfg)
        self.units = Units(cfg)
        self.issues: list[dict] = []
        self.produce_farmer = {c.lower() for c in cfg["produce_categories"]["farmer"]}
        self.produce_cat = {c.lower() for c in cfg["produce_categories"]["catalogue"]}
        self.inactive = {c.lower() for c in self.m["inactive_category_names"]}

    def issue(self, source, row, product, problem, action):
        self.issues.append({"Source": source, "Excel Row": row, "Product": product,
                            "Problem": problem, "Action Taken": action})

    # ---------- reading ----------
    def read_catalogue(self, ws):
        hdr_row, cols = find_header(ws, self.cfg["product_columns"])
        for need in ("parent_name", "sale_price", "mrp", "stock"):
            if need not in cols:
                raise ValueError(f"Product file: required column '{need}' not found.")
        self.cat_cols, self.cat_header_row = cols, hdr_row
        rows = []
        get = lambda r, k: ws.cell(r, cols[k]).value if k in cols else None  # noqa: E731
        for r in range(hdr_row + 1, ws.max_row + 1):
            parent = get(r, "parent_name")
            if parent is None or str(parent).strip() == "":
                if any(ws.cell(r, c).value not in (None, "") for c in range(1, ws.max_column + 1)):
                    self.issue("Product", r, "", "Row has no product name", "Ignored for matching")
                continue
            child = str(get(r, "child_name") or "").strip()
            size = self.units.size(get(r, "pack_qty"), get(r, "pack_unit"))
            hint = self.units.weight_hint(child)
            if size.dim == "count" and hint:
                size.low, size.high = hint
            stock = to_number(get(r, "stock"))
            if stock is None:
                self.issue("Product", r, parent, f"Stock is missing/non-numeric ({get(r, 'stock')!r})",
                           "Treated as 0 if this row gets updated")
            rows.append(CatRow(r, str(parent).strip(), child, str(get(r, "item_code") or "").strip(),
                               to_number(get(r, "sale_price")), to_number(get(r, "mrp")), stock, size,
                               str(get(r, "category") or ""), str(get(r, "sub_category") or "")))
        # data-quality notes on the catalogue itself
        seen = {}
        for row in rows:
            if row.item_code:
                seen.setdefault(row.item_code, []).append(row.excel_row)
        for code, where in seen.items():
            if len(where) > 1:
                self.issue("Product", ", ".join(map(str, where)), code,
                           "Duplicate item_code in catalogue", "Kept as is; such rows are sent to review if matched")
        # group by normalised parent name
        self.groups: dict[str, list[CatRow]] = {}
        for row in rows:
            self.groups.setdefault(self.normer.norm(row.parent) or row.parent.lower(), []).append(row)
        self.group_aliases = {}
        for key, grp in self.groups.items():
            al = set()
            for row in grp:
                al |= self.normer.aliases(row.parent)
            self.group_aliases[key] = al
        self.cat_rows = rows
        return rows

    def read_farmer(self, ws):
        hdr_row, cols = find_header(ws, self.cfg["farmer_columns"])
        if "name" not in cols:
            raise ValueError("Farmer file: product name column not found.")
        get = lambda r, k: ws.cell(r, cols[k]).value if k in cols else None  # noqa: E731
        out = []
        for r in range(hdr_row + 1, ws.max_row + 1):
            name = get(r, "name")
            values = [ws.cell(r, c).value for c in range(1, ws.max_column + 1)]
            if all(v in (None, "") for v in values):
                continue
            if name is None or str(name).strip() == "":
                self.issue("Farmer", r, "", "Product name is blank", "Row skipped")
                continue
            fr = FarmerRow(r, str(name).strip(), str(get(r, "category") or "").strip(),
                           to_number(get(r, "delivered_qty")), str(get(r, "unit") or "").strip(),
                           to_number(get(r, "pack_size")), to_number(get(r, "pack_count")),
                           to_number(get(r, "sale_price")), to_number(get(r, "mrp")),
                           raw={ws.cell(hdr_row, c).value: ws.cell(r, c).value for c in range(1, ws.max_column + 1)})
            # validate numbers
            for attr, label in (("delivered", "Delivered quantity"), ("sale_price", "Sale Price"),
                                ("mrp", "MRP"), ("pack_size", "Pack Size"), ("pack_count", "Count of Pack")):
                v = getattr(fr, attr)
                raw_v = get(r, {"delivered": "delivered_qty"}.get(attr, attr))
                formula = self._farmer_formulas.cell(r, cols[{"delivered": "delivered_qty"}.get(attr, attr)]).value \
                    if {"delivered": "delivered_qty"}.get(attr, attr) in cols else None
                if v is None and isinstance(formula, str) and formula.startswith("="):
                    self.issue("Farmer", r, fr.name, f"{label} formula {formula} has no saved result",
                               "Value ignored - open and save the file in Excel, then re-run")
                elif v is None and raw_v not in (None, ""):
                    self.issue("Farmer", r, fr.name, f"{label} is not a number ({raw_v!r})", "Value ignored")
                elif v is None and attr in ("delivered", "sale_price", "mrp"):
                    self.issue("Farmer", r, fr.name, f"{label} is missing",
                               "Stock not changed" if attr == "delivered" else f"Existing {label} kept")
                if v is not None and v < 0:
                    self.issue("Farmer", r, fr.name, f"{label} is negative ({v:g})", "Value ignored")
                    setattr(fr, attr, None)
            fr.pack = self.units.size(fr.pack_size if fr.pack_size is not None else 1, fr.unit)
            if fr.pack.dim is None:
                self.issue("Farmer", r, fr.name, f"Unknown unit '{fr.unit}'", "Pack size cannot be checked")
            out.append(fr)
        return out

    # ---------- matching ----------
    def score_group(self, fr: FarmerRow, key: str) -> Candidate:
        grp = self.groups[key]
        f_aliases = self.normer.aliases(fr.name)
        best, best_pair = 0.0, ("", "")
        for fa in f_aliases:
            for ca in self.group_aliases[key]:
                s = name_score(fa, ca)
                if s > best:
                    best, best_pair = s, (fa, ca)
        notes = []
        # the "important" words of the farmer name must exist in the catalogue name
        # (stops 'Mint Leaves' matching 'Mango Leaves', 'Cauliflower' matching 'Banana Flower')
        core = self.normer.core_tokens(best_pair[0])
        if core:
            c_tokens = set(" ".join(self.group_aliases[key]).split())
            found = sum(1 for t in core
                        if max((fuzz.ratio(t, c) for c in c_tokens), default=0) >= self.m["core_token_min_similarity"])
            if found / len(core) < 0.5:
                best = min(best, self.m["missing_core_token_cap"])
                notes.append("key word missing")
            elif found < len(core):
                best -= 10
                notes.append("one key word differs")
        # category sanity check (e.g. 'Beetroot' vs 'Beetroot Kanji drink')
        f_cat = fr.category.lower()
        cats = {(r.category.lower(), r.sub_category.lower()) for r in grp}
        active = any(c not in self.inactive for c, _ in cats)
        if f_cat in self.produce_farmer and active:
            if not any(c in self.produce_cat or s in self.produce_cat for c, s in cats if c not in self.inactive):
                best -= self.m["category_mismatch_penalty"]
                notes.append("category differs")
        # unit dimension sanity check (kg vs ml)
        dims = {r.size.dim for r in grp}
        if fr.pack.dim in ("weight_g", "volume_ml") and dims and fr.pack.dim not in dims and \
                not (fr.pack.dim == "weight_g" and any(r.size.low for r in grp)) and \
                not (fr.pack.dim == "weight_g" and "count" in dims):
            best -= self.m["unit_mismatch_penalty"]
            notes.append("unit type differs")
        if active:
            best += self.m["active_listing_bonus"]
        return Candidate(grp[0].parent, max(0.0, min(100.0, best)), grp, notes)

    def ranked_candidates(self, fr: FarmerRow) -> list[Candidate]:
        cands = [self.score_group(fr, k) for k in self.groups]
        cands.sort(key=lambda c: -c.score)
        return cands

    def pick_variant(self, fr: FarmerRow, cand: Candidate):
        """Return (row, reason). row is None when the size can't be resolved safely."""
        tol = self.m["pack_size_tolerance"]
        hits = [r for r in cand.rows if sizes_match(fr.pack, r.size, tol)]
        if len(hits) == 1:
            return hits[0], ""
        if len(hits) > 1:
            return None, "several catalogue rows have the same pack size: " + \
                ", ".join(f"row {r.excel_row}" for r in hits)
        # no exact size: a single count-type variant (Piece/Bundle) is still safe
        if len(cand.rows) == 1 and fr.pack.dim == "count" and cand.rows[0].size.dim == "count":
            return cand.rows[0], "pack type differs (count units) but only one variant exists"
        sizes = "; ".join(f"{r.child or '-'} = {r.size.describe()}" for r in cand.rows)
        return None, f"no variant with pack size {fr.pack.describe()} (catalogue has: {sizes})"

    def stock_to_add(self, fr: FarmerRow, row: CatRow):
        """Returns (amount, note, ok)."""
        if self.stock_mode == "raw":
            if fr.delivered is None:
                return 0, "delivered quantity missing", True
            return fr.delivered, "raw delivered quantity", True
        # packs mode: express the delivery in units of this catalogue variant
        if fr.delivered is not None and fr.pack.dim:
            dim, factor = self.units.lookup(fr.unit)
            delivered_base = fr.delivered * factor
            per_pack = row.size.value
            if row.size.dim == "count" and fr.pack.dim == "weight_g" and row.size.low:
                per_pack = (row.size.low + row.size.high) / 2
            if fr.pack.dim == "count" and row.size.dim == "count":
                per_pack = fr.pack.value  # e.g. 1 bundle per pack
            if per_pack:
                packs = delivered_base / per_pack
                note = f"{fr.delivered:g} {fr.unit} = {packs:g} pack(s)"
                if fr.pack_count is not None and abs(fr.pack_count - packs) > 0.01:
                    note += f"; farmer 'Count of Pack' says {fr.pack_count:g}"
                    self.issue("Farmer", fr.excel_row, fr.name,
                               f"Delivered {fr.delivered:g} {fr.unit} / pack {fr.pack.describe()} "
                               f"does not equal Count of Pack {fr.pack_count:g}", "Used computed packs")
                if abs(packs - round(packs)) > 0.01:
                    return packs, note + " (not a whole number of packs)", False
                return round(packs), note, True
        if fr.pack_count is not None:
            return fr.pack_count, "delivered missing - used Count of Pack", True
        return 0, "delivered quantity missing - stock unchanged", True

    # ---------- run ----------
    def run(self, product_path, farmer_path, out_dir, overrides, dry_run=False):
        wb, converted = open_workbook(product_path)              # keeps formulas -> written back
        values_wb, _ = open_workbook(product_path, data_only=True)  # formula results -> used for reading
        ws = wb.worksheets[0]
        if converted:
            self.issue("Product", "-", product_path.name, "Legacy .xls file converted",
                       "Output is .xlsx; original cell styling could not be carried over")
        fwb, _ = open_workbook(farmer_path, data_only=True)
        fws = fwb.worksheets[0]
        fwb_formulas, _ = open_workbook(farmer_path)
        self._farmer_formulas = fwb_formulas.worksheets[0]

        self.read_catalogue(values_wb.worksheets[0])
        farmer_rows = self.read_farmer(fws)
        by_code = {}
        for r in self.cat_rows:
            by_code.setdefault(r.item_code.lower(), []).append(r)

        updated, review, unmatched = [], [], []
        touched: dict[int, dict] = {}   # excel_row -> info of what we wrote

        for fr in farmer_rows:
            cands = self.ranked_candidates(fr)
            top = cands[0] if cands else None
            runner = cands[1] if len(cands) > 1 else None
            ov = overrides.get(self.normer.norm(fr.name))
            reasons, chosen_row, match_how = [], None, ""

            if ov:
                action = ov["action"]
                if action == "SKIP":
                    self.issue("Farmer", fr.excel_row, fr.name, "Skipped by overrides file", "Not processed")
                    continue
                if action == "NEW":
                    unmatched.append(self._unmatched_record(fr, top, "Marked NEW in overrides file"))
                    continue
                rows = by_code.get(ov["item_code"].lower(), [])
                if len(rows) == 1:
                    chosen_row, match_how = rows[0], "Manual (overrides file)"
                    top = Candidate(rows[0].parent, 100.0, rows, ["confirmed manually"])
                else:
                    reasons.append(f"override item_code '{ov['item_code']}' matches {len(rows)} rows")

            if chosen_row is None and not reasons:
                if top is None or top.score < self.m["review_score"]:
                    unmatched.append(self._unmatched_record(fr, top, "No catalogue product is similar enough"))
                    continue
                if top.score < self.m["auto_match_score"]:
                    reasons.append(f"name similarity only {top.score:.0f}%")
                if runner and top.score - runner.score < self.m["min_margin_over_runner_up"] \
                        and runner.score >= self.m["review_score"]:
                    reasons.append(f"close second option '{runner.parent}' ({runner.score:.0f}%)")
                row, why = self.pick_variant(fr, top)
                if row is None:
                    reasons.append(why)
                elif why:
                    top.notes.append(why)
                chosen_row, match_how = row, "Automatic"

            # price sanity
            if fr.sale_price is not None and fr.mrp is not None and fr.sale_price > fr.mrp:
                reasons.append(f"Sale Price {fr.sale_price:g} is higher than MRP {fr.mrp:g}")
            if chosen_row is not None and fr.sale_price is None and fr.mrp is None and fr.delivered is None \
                    and fr.pack_count is None:
                reasons.append("farmer row has no price or quantity values")

            add, stock_note, ok = (0, "", True)
            if chosen_row is not None and not reasons:
                add, stock_note, ok = self.stock_to_add(fr, chosen_row)
                if not ok:
                    reasons.append(stock_note)

            if reasons or chosen_row is None:
                review.append(self._review_record(fr, cands[:3], reasons))
                continue

            # ---- apply ----
            row = chosen_row
            info = touched.setdefault(row.excel_row, {
                "old_price": row.sale_price, "old_mrp": row.mrp,
                "old_stock": row.stock if row.stock is not None else 0, "added": 0,
                "new_price": row.sale_price, "new_mrp": row.mrp, "sources": []})
            if info["sources"]:
                self.issue("Farmer", fr.excel_row, fr.name,
                           f"Second delivery line for the same catalogue row {row.excel_row}",
                           "Quantities added together; last price used")
            if fr.sale_price is not None:
                info["new_price"] = fr.sale_price
            if fr.mrp is not None:
                info["new_mrp"] = fr.mrp
            info["added"] += add
            info["sources"].append(fr.name)
            updated.append({
                "Farmer Product": fr.name,
                "Matched Product": row.parent,
                "Variant": row.child or "-",
                "Item Code": row.item_code,
                "Catalogue Row": row.excel_row,
                "Match Type": match_how,
                "Confidence %": round(top.score, 1),
                "Old Sale Price": row.sale_price, "New Sale Price": info["new_price"],
                "Old MRP": row.mrp, "New MRP": info["new_mrp"],
                "Old Stock": info["old_stock"], "Stock Added": add,
                "New Stock": info["old_stock"] + info["added"],
                "Notes": "; ".join(filter(None, [stock_note] + top.notes)),
            })

        # write the 3 target cells only
        c = self.cat_cols
        for r, info in touched.items():
            ws.cell(r, c["sale_price"]).value = clean_number_for_cell(info["new_price"]) \
                if info["new_price"] is not None else ws.cell(r, c["sale_price"]).value
            ws.cell(r, c["mrp"]).value = clean_number_for_cell(info["new_mrp"]) \
                if info["new_mrp"] is not None else ws.cell(r, c["mrp"]).value
            ws.cell(r, c["stock"]).value = clean_number_for_cell(info["old_stock"] + info["added"])

        out_dir.mkdir(parents=True, exist_ok=True)
        stamp = datetime.now().strftime("%Y%m%d_%H%M")
        out_products = out_dir / f"{product_path.stem} - Updated.xlsx"
        out_report = out_dir / f"Match Report {stamp}.xlsx"
        summary = {
            "Run time": datetime.now().strftime("%Y-%m-%d %H:%M"),
            "Product file": product_path.name,
            "Farmer file": farmer_path.name,
            "Stock mode": self.stock_mode,
            "Catalogue rows": len(self.cat_rows),
            "Farmer rows": len(farmer_rows),
            "Updated automatically / via overrides": len(updated),
            "Sent to manual review (not updated)": len(review),
            "Unmatched / new products (not updated)": len(unmatched),
            "Data issues logged": len(self.issues),
        }
        if not dry_run:
            wb.save(out_products)
            changed = verify_only_targets_changed(product_path, out_products, set(touched),
                                                  {c["sale_price"], c["mrp"], c["stock"]})
            summary["Integrity check"] = f"PASSED - {changed} cell(s) changed, all in Sale Price/MRP/Stock"
            summary["Updated product file"] = out_products.name
        write_report(out_report, summary, updated, review, unmatched, self.issues)
        return summary, out_products, out_report

    # ---------- report rows ----------
    def _review_record(self, fr, cands, reasons):
        rec = {"Farmer Row": fr.excel_row, "Farmer Product": fr.name, "Category": fr.category,
               "Delivered": fr.delivered, "Unit": fr.unit, "Pack Size": fr.pack_size,
               "Sale Price": fr.sale_price, "MRP": fr.mrp, "Why review": "; ".join(reasons)}
        for i, cd in enumerate(cands, 1):
            variants = " | ".join(f"{r.child or '-'} [{r.item_code}, row {r.excel_row}]" for r in cd.rows[:4])
            rec[f"Option {i}"] = f"{cd.parent} ({cd.score:.0f}%) -> {variants}"
        rec["Confirm item_code (fill & re-run)"] = ""
        return rec

    def _unmatched_record(self, fr, top, reason):
        return {"Farmer Row": fr.excel_row, "Farmer Product": fr.name, "Category": fr.category,
                "Delivered": fr.delivered, "Unit": fr.unit, "Pack Size": fr.pack_size,
                "Count of Pack": fr.pack_count, "Sale Price": fr.sale_price, "MRP": fr.mrp,
                "Reason": reason,
                "Closest catalogue name": f"{top.parent} ({top.score:.0f}%)" if top else "-"}


# --------------------------------------------------------------------------- #
# Integrity check + report writer
# --------------------------------------------------------------------------- #
def verify_only_targets_changed(original: Path, updated: Path, rows: set, cols: set) -> int:
    a, _ = open_workbook(original)
    b, _ = open_workbook(updated)
    changed = 0
    for wa, wb_ in zip(a.worksheets, b.worksheets):
        max_r = max(wa.max_row, wb_.max_row)
        max_c = max(wa.max_column, wb_.max_column)
        for r in range(1, max_r + 1):
            for c in range(1, max_c + 1):
                va, vb = wa.cell(r, c).value, wb_.cell(r, c).value
                if va != vb:
                    if r in rows and c in cols:
                        changed += 1
                    else:
                        raise RuntimeError(f"Integrity check failed: unexpected change at "
                                           f"{wa.title}!{get_column_letter(c)}{r}")
    return changed


def write_report(path: Path, summary, updated, review, unmatched, issues):
    wb = openpyxl.Workbook()
    head_fill = PatternFill("solid", fgColor="1F4E78")
    head_font = Font(bold=True, color="FFFFFF")

    def sheet(title, records, empty_msg, fill=None):
        ws = wb.create_sheet(title)
        if not records:
            ws["A1"] = empty_msg
            return
        cols = list(records[0].keys())
        for rec in records:
            for k in rec:
                if k not in cols:
                    cols.append(k)
        ws.append(cols)
        for rec in records:
            ws.append([rec.get(k) for k in cols])
        for cell in ws[1]:
            cell.fill, cell.font = head_fill, head_font
            cell.alignment = Alignment(wrap_text=True, vertical="center")
        for i, col in enumerate(cols, 1):
            longest = max([len(str(col))] + [len(str(r.get(col) or "")) for r in records])
            ws.column_dimensions[get_column_letter(i)].width = min(max(12, longest + 2), 60)
        if fill:
            for row in ws.iter_rows(min_row=2):
                for cell in row:
                    cell.fill = PatternFill("solid", fgColor=fill)
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions

    ws = wb.active
    ws.title = "Summary"
    ws.append(["Item", "Value"])
    for k, v in summary.items():
        ws.append([k, v])
    for cell in ws[1]:
        cell.fill, cell.font = head_fill, head_font
    ws.column_dimensions["A"].width = 42
    ws.column_dimensions["B"].width = 70

    sheet("Updated", updated, "No products were updated.", "E2EFDA")
    sheet("Manual Review", review, "Nothing needs review.", "FFF2CC")
    sheet("Unmatched - New Products", unmatched, "Every farmer product was found in the catalogue.", "FCE4D6")
    sheet("Data Issues", issues, "No data issues found.")
    wb.save(path)


def load_overrides(path: Path | None, normer: NameNormaliser) -> dict:
    """overrides.csv columns: farmer_product_name, item_code, action (MATCH / NEW / SKIP)."""
    if not path or not path.exists():
        return {}
    out = {}
    with open(path, encoding="utf-8-sig", newline="") as f:
        for row in csv.DictReader(f):
            name = (row.get("farmer_product_name") or "").strip()
            if not name or name.startswith("#"):
                continue
            action = (row.get("action") or "MATCH").strip().upper()
            out[normer.norm(name)] = {"item_code": (row.get("item_code") or "").strip(), "action": action}
    return out


# --------------------------------------------------------------------------- #
# CLI
# --------------------------------------------------------------------------- #
def main(argv=None):
    p = argparse.ArgumentParser(description="Update the Product Excel from a Farmer Extract Excel.")
    p.add_argument("--products", type=Path, help="Product catalogue Excel (default: auto-find in ./input)")
    p.add_argument("--farmer", type=Path, help="Farmer extract Excel (default: auto-find in ./input)")
    p.add_argument("--input-dir", type=Path, default=Path("input"),
                   help="Folder searched when --products/--farmer are not given")
    p.add_argument("--out", type=Path, default=Path("output"), help="Output folder (default: output)")
    p.add_argument("--config", type=Path, default=HERE / "config.json")
    p.add_argument("--overrides", type=Path, default=HERE / "overrides.csv",
                   help="CSV of manual decisions from earlier review (optional)")
    p.add_argument("--stock-mode", choices=["packs", "raw"], help="Overrides stock_mode in config")
    p.add_argument("--dry-run", action="store_true", help="Only write the report, not the updated file")
    p.add_argument("--force", action="store_true", help="Allow re-processing a farmer file already applied")
    args = p.parse_args(argv)

    # zero-typing mode: drop the two files into ./input and just run the script
    if args.products is None or args.farmer is None:
        files = sorted(f for f in args.input_dir.glob("*.xls*") if not f.name.startswith("~$")) \
            if args.input_dir.exists() else []
        if args.products is None:
            args.products = next((f for f in files if "product" in f.name.lower()), None)
        if args.farmer is None:
            args.farmer = next((f for f in files if "farmer" in f.name.lower()), None)
        if args.products is None or args.farmer is None:
            sys.exit(f"Give --products and --farmer, or put files with 'product' and 'farmer' "
                     f"in their names into the '{args.input_dir}' folder.")

    for f in (args.products, args.farmer):
        if not f.exists():
            sys.exit(f"File not found: {f}")
    cfg = load_config(args.config)
    stock_mode = args.stock_mode or cfg.get("stock_mode", "packs")

    # guard against adding the same delivery twice
    log_path = args.out / ".processed_extracts.json"
    log = json.loads(log_path.read_text()) if log_path.exists() else {}
    digest = sha256_of(args.farmer)
    if digest in log and not args.force and not args.dry_run:
        sys.exit(f"This farmer extract was already applied on {log[digest]['when']} "
                 f"(output: {log[digest]['output']}). Use --force to apply it again.")

    up = Updater(cfg, stock_mode)
    overrides = load_overrides(args.overrides, up.normer)
    summary, out_products, out_report = up.run(args.products, args.farmer, args.out, overrides, args.dry_run)

    if not args.dry_run:
        log[digest] = {"when": summary["Run time"], "file": args.farmer.name, "output": out_products.name}
        log_path.write_text(json.dumps(log, indent=2))

    print("\n".join(f"{k:<42} {v}" for k, v in summary.items()))
    print(f"\nReport: {out_report}")
    if not args.dry_run:
        print(f"Updated file: {out_products}")


if __name__ == "__main__":
    main()
