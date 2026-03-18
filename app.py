
# Load Builder — Streamlit App (2–3 coils per load)
# ------------------------------------------------------------------------------
# What this is:
# - A hosted web app you can deploy on Streamlit Community Cloud (free).
# - Lets users paste or upload Excel/CSV/TSV data with these exact columns:
#       Ship To Attention, Lot Serial Number, Description 1, Location, Quantity
# - Builds the fewest loads under your rules:
#     * Use all coils
#     * 2–3 coils per load (single only if exactly one coil remains after best effort)
#     * Max 36,287 kg per load (adjustable in the sidebar)
#     * At most one coil per load with width < 700 mm
#     * HOT priority first; then earlier windows; packing favors 3-coil loads
#     * "Ship Together-n" items must be on the same load
#     * NEW: Also group plain "Ship Together" (no number), e.g., "F-SHIP TOGETHER".
#            Plain groups are keyed by the window token (e.g., F vs F2 are distinct).
# - Outputs a results table, per-load details, and a CSV download.
#
# Data handling: This app does not persist any data. Inputs are processed in-memory,
# and downloads are served from memory. No files are written to disk.
#
# ------------------------------------------------------------------------------
# How to deploy on Streamlit Community Cloud (no installs on user PCs):
# 1) Create a new GitHub repository (public or private).
# 2) Add two files:
#    - app.py  (this file)
#    - requirements.txt  with the following three lines:
#         streamlit>=1.31
#         pandas>=2.0
#         openpyxl>=3.1
# 3) Go to https://streamlit.io/cloud (login with GitHub), click "New app",
#    select your repo, branch (main), and file path "app.py", then Deploy.
# 4) Share the app URL with your team. They open the URL in a browser, paste or
#    upload the data, click Optimize, then view/print or download the CSV.
#
# Optional: You can restrict access to users in your domain with Streamlit Cloud
# "Secrets" and "Access control" features (on paid tiers) if needed later.
# ------------------------------------------------------------------------------

import io
import re
from dataclasses import dataclass, field
from typing import List, Optional, Tuple, Dict

import pandas as pd
import streamlit as st

# ----------------------------
# App configuration
# ----------------------------
APP_TITLE = "Load Builder"
DEFAULT_MAX_LOAD_WEIGHT = 36287.0  # kg
MIN_COILS_PER_LOAD = 2
MAX_COILS_PER_LOAD = 3
UNDER_WIDTH_THRESHOLD = 700  # mm (strictly less than 700 counts toward the "under-700" limit)

REQUIRED_COLS = ["Ship To Attention", "Lot Serial Number", "Description 1", "Location", "Quantity"]

# ----------------------------
# Parsing helpers
# ----------------------------
def parse_weight_kg(qty) -> float:
    """Parse weight string like '8,340.00' or numeric into float kg."""
    if pd.isna(qty):
        return 0.0
    s = str(qty).strip().replace(",", "")
    try:
        return float(s)
    except ValueError:
        return 0.0


def parse_width_mm(spec: str) -> Optional[int]:
    """
    Parse width from Description 1 as the number after the last 'X'.
    Example: 'GA SCGA 1.60 X 1048' -> 1048
    Accepts commas and decimals, returns rounded int.
    """
    if pd.isna(spec):
        return None
    txt = str(spec)
    matches = re.findall(r"[Xx]\s*([0-9][0-9,\.]*)", txt)
    if not matches:
        return None
    raw = matches[-1].replace(",", "")
    try:
        return int(round(float(raw)))
    except ValueError:
        return None


WINDOW_ORDER_MAP = {ch: idx for idx, ch in enumerate(list("ABCDEFGH"), start=1)}


def parse_window_cell(cell: str) -> Dict:
    """
    Extract attributes from 'Ship To Attention' value.
    Recognizes:
      - HOT / Hot (highest priority)
      - EXTRA / Extra (low priority)
      - A2..H2 (1st shift windows) and A..H (2nd shift windows)
      - 'Ship Together-<n>' (numbered group) and plain 'Ship Together' (no number)
        Plain groups are keyed by the detected window token (e.g., 'F' vs 'F2').
    Returns a dict with:
      is_hot, is_extra, group_tag (e.g., 'ST-1' or 'ST-PLAIN-F'/'ST-PLAIN-F2'),
      window_letter (A..H or None), window_order (0..8 or 999/1000), label (original text).
    """
    if pd.isna(cell):
        cell = ""
    raw = str(cell).strip()
    up = raw.upper()

    is_hot = "HOT" in up
    is_extra = "EXTRA" in up

    # Detect window token
    # Prefer "([A-H])2" (1st shift like B2); else single letter A..H (2nd shift)
    window_letter = None
    window_is_shift2 = False
    m2 = re.search(r"\b([A-H])2\b", up)
    if m2:
        window_letter = m2.group(1)
        window_is_shift2 = True
    else:
        m1 = re.search(r"\b([A-H])\b", up)
        if m1:
            window_letter = m1.group(1)

    # Ship Together groups:
    # 1) Numbered: "Ship Together-<n>" → ST-<n>
    # 2) Plain: contains "Ship Together" with no number → ST-PLAIN-<token> where token is 'A'..'H' or 'A2'..'H2'
    grp = None
    mnum = re.search(r"SHIP\s*TOGETHER\s*[- ]?\s*(\d+)", up, flags=re.IGNORECASE)
    if mnum:
        grp = f"ST-{mnum.group(1)}"
    elif "SHIP TOGETHER" in up:
        token = None
        if window_letter:
            token = f"{window_letter}{'2' if window_is_shift2 else ''}"
        grp = f"ST-PLAIN-{token or 'GEN'}"

    if is_hot:
        window_order = 0  # force to top
    elif is_extra:
        window_order = 1000
    else:
        window_order = WINDOW_ORDER_MAP.get(window_letter, 999)

    return dict(
        is_hot=is_hot,
        is_extra=is_extra,
        group_tag=grp,
        window_letter=window_letter,
        window_order=window_order,
        label=raw,
    )


# ----------------------------
# Data structures
# ----------------------------
@dataclass
class Coil:
    lot: str
    width_mm: int
    weight_kg: float
    location: str
    window_label: str
    window_order: int
    is_hot: bool
    is_extra: bool
    is_under_700: bool
    group_tag: Optional[str] = None


@dataclass
class Unit:
    """
    A packable unit: either a single coil or a Ship Together group (2–3 coils).
    """
    coils: List[Coil] = field(default_factory=list)

    @property
    def count(self) -> int:
        return len(self.coils)

    @property
    def weight(self) -> float:
        return sum(c.weight_kg for c in self.coils)

    @property
    def under700_count(self) -> int:
        return sum(1 for c in self.coils if c.is_under_700)

    @property
    def is_hot(self) -> bool:
        return any(c.is_hot for c in self.coils)

    @property
    def is_extra(self) -> bool:
        return all(c.is_extra for c in self.coils)

    @property
    def window_order(self) -> int:
        return min((c.window_order for c in self.coils), default=999)

    @property
    def group_tag(self) -> Optional[str]:
        tags = {c.group_tag for c in self.coils if c.group_tag}
        return next(iter(tags)) if tags else None


@dataclass
class Load:
    items: List[Coil] = field(default_factory=list)

    @property
    def total_weight(self) -> float:
        return sum(c.weight_kg for c in self.items)

    @property
    def coil_count(self) -> int:
        return len(self.items)

    @property
    def under700_count(self) -> int:
        return sum(1 for c in self.items if c.is_under_700)


# ----------------------------
# Packing logic (heuristic)
# ----------------------------
def validate_groups(units: List[Unit], max_weight: float) -> Tuple[bool, List[str]]:
    errors = []
    ok = True
    for u in units:
        if u.count > MAX_COILS_PER_LOAD:
            ok = False
            errors.append(
                f"Ship Together group with lots {[c.lot for c in u.coils]} has {u.count} coils (max 3)."
            )
        if u.weight > max_weight:
            ok = False
            errors.append(
                f"Ship Together group with lots {[c.lot for c in u.coils]} exceeds max load weight "
                f"({u.weight:.0f} kg > {int(max_weight)} kg)."
            )
        if u.under700_count > 1:
            ok = False
            errors.append(
                f"Ship Together group with lots {[c.lot for c in u.coils]} has {u.under700_count} coils under 700 mm (max 1)."
            )
    return ok, errors


def can_place(unit: Unit, load: Load, max_weight: float) -> bool:
    if load.coil_count + unit.count > MAX_COILS_PER_LOAD:
        return False
    if load.total_weight + unit.weight > max_weight + 1e-6:
        return False
    if load.under700_count + unit.under700_count > 1:
        return False
    return True


def place_unit(unit: Unit, loads: List[Load], max_weight: float):
    """
    Greedy placement:
    - Try to place into an existing load while:
        * Achieving 3 coils where possible
        * Using weight capacity efficiently (lower remaining capacity after placement)
      Otherwise open a new load.
    """
    best_idx = None
    best_key = None

    for i, ld in enumerate(loads):
        if not can_place(unit, ld, max_weight):
            continue
        new_count = ld.coil_count + unit.count
        remaining_w = max_weight - (ld.total_weight + unit.weight)
        # Primary: get to 3 coils; Secondary: pack tightly (lower remaining weight)
        key = (abs(3 - new_count), remaining_w)
        if best_key is None or key < best_key:
            best_key = key
            best_idx = i

    if best_idx is None:
        new_ld = Load(items=[])
        new_ld.items.extend(unit.coils)
        loads.append(new_ld)
    else:
        loads[best_idx].items.extend(unit.coils)


def eliminate_singleton_if_possible(loads: List[Load], max_weight: float):
    """
    Try to remove any 1-coil load by moving that single coil into a 2-coil load if feasible.
    """
    if len(loads) <= 1:
        return

    i = 0
    while i < len(loads):
        ld = loads[i]
        if ld.coil_count == 1:
            single = ld.items[0]
            moved = False
            for j, other in enumerate(loads):
                if i == j:
                    continue
                if other.coil_count >= MAX_COILS_PER_LOAD:
                    continue
                if other.total_weight + single.weight_kg > max_weight + 1e-6:
                    continue
                if other.under700_count + (1 if single.is_under_700 else 0) > 1:
                    continue
                other.items.append(single)
                del loads[i]
                moved = True
                break
            if not moved:
                i += 1
        else:
            i += 1


def coalesce_two_loads_if_possible(loads: List[Load], max_weight: float) -> bool:
    """
    Attempt to reduce total loads by merging a 2-coil load with a 1-coil load where feasible.
    Returns True if a merge happened.
    """
    n = len(loads)
    if n < 2:
        return False

    one_idxs = [i for i, l in enumerate(loads) if l.coil_count == 1]
    two_idxs = [i for i, l in enumerate(loads) if l.coil_count == 2]

    for i in one_idxs:
        for j in two_idxs:
            if i == j:
                continue
            candidate = loads[i].items[0]
            other = loads[j]
            if other.total_weight + candidate.weight_kg <= max_weight + 1e-6 and \
               other.under700_count + (1 if candidate.is_under_700 else 0) <= 1:
                other.items.append(candidate)
                del loads[i]
                return True

    # Try merging two singletons into an existing 1-coil or 2-coil load (forming 3)
    if len(one_idxs) >= 2:
        i, j = one_idxs[:2]
        if i == j:
            return False
        for k, base in enumerate(loads):
            if k in {i, j}:
                continue
            if base.coil_count >= MAX_COILS_PER_LOAD:
                continue
            candidates = loads[i].items + loads[j].items
            new_count = base.coil_count + len(candidates)
            if new_count > MAX_COILS_PER_LOAD:
                continue
            new_weight = base.total_weight + sum(c.weight_kg for c in candidates)
            if new_weight > max_weight + 1e-6:
                continue
            new_under700 = base.under700_count + sum(1 for c in candidates if c.is_under_700)
            if new_under700 > 1:
                continue
            base.items.extend(candidates)
            for idx in sorted([i, j], reverse=True):
                del loads[idx]
            return True

    return False


def build_units(coils: List[Coil], max_weight: float) -> Tuple[List[Unit], List[str]]:
    groups: Dict[str, List[Coil]] = {}
    singles: List[Coil] = []

    for c in coils:
        if c.group_tag:
            groups.setdefault(c.group_tag, []).append(c)
        else:
            singles.append(c)

    units: List[Unit] = [Unit(coils=v) for v in groups.values()] + [Unit(coils=[c]) for c in singles]

    ok, errs = validate_groups(units, max_weight)
    return units, errs


def sort_units_for_priority(units: List[Unit]) -> List[Unit]:
    """
    Priority order:
    1) HOT first (is_hot True)
    2) Earlier windows first (lower window_order)
    3) Heavier units first (helps minimize number of loads via FFD)
    4) Larger unit size first (groups before singles if same weight)
    """
    def key(u: Unit):
        return (0 if u.is_hot else 1, u.window_order, -u.weight, -u.count)
    return sorted(units, key=key)


def optimize_loads(units: List[Unit], max_weight: float) -> List[Load]:
    loads: List[Load] = []

    for u in units:
        place_unit(u, loads, max_weight)

    # Clean-up: try to remove singletons
    eliminate_singleton_if_possible(loads, max_weight)

    # Reduce total loads via merges
    improved = True
    while improved:
        improved = coalesce_two_loads_if_possible(loads, max_weight)

    return loads


# ----------------------------
# UI helpers
# ----------------------------
def read_input_dataframe(input_mode: str, paste_text: str, uploaded_file) -> Optional[pd.DataFrame]:
    """
    Return a dataframe with the required columns, or None if not provided/invalid.
    """
    if input_mode == "Example":
        return pd.read_csv(io.StringIO(EXAMPLE_TSV), sep="\t", dtype=str)

    if input_mode == "Paste":
        txt = (paste_text or "").strip()
        if not txt:
            return None
        # Try tabs, then commas
        for sep in ["\t", ","]:
            try:
                df = pd.read_csv(io.StringIO(txt), sep=sep, dtype=str, engine="python")
                df.columns = [c.strip() for c in df.columns]
                return df
            except Exception:
                pass
        # Last resort
        try:
            df = pd.read_csv(io.StringIO(txt), dtype=str, engine="python")
            df.columns = [c.strip() for c in df.columns]
            return df
        except Exception:
            return None

    # Upload
    if uploaded_file is None:
        return None
    name = (uploaded_file.name or "").lower()
    try:
        if name.endswith((".xlsx", ".xls")):
            df = pd.read_excel(uploaded_file, dtype=str)
        else:
            # Try comma first, fallback to tab
            try:
                df = pd.read_csv(uploaded_file, dtype=str)
            except Exception:
                uploaded_file.seek(0)
                df = pd.read_csv(uploaded_file, sep="\t", dtype=str, engine="python")
        df.columns = [str(c).strip() for c in df.columns]
        return df
    except Exception:
        return None


def prepare_coils_from_df(df: pd.DataFrame) -> Tuple[List[Coil], List[str]]:
    missing = [c for c in REQUIRED_COLS if c not in df.columns]
    if missing:
        return [], [f"Missing expected columns: {missing}. Please include headers exactly as shown."]

    df2 = df[REQUIRED_COLS].copy()
    coils: List[Coil] = []
    errs: List[str] = []

    for idx, row in df2.iterrows():
        window_cell = str(row["Ship To Attention"]) if pd.notna(row["Ship To Attention"]) else ""
        lot = str(row["Lot Serial Number"]).strip()
        spec = row["Description 1"]
        location = str(row["Location"]).strip()
        qty = row["Quantity"]

        info = parse_window_cell(window_cell)
        width = parse_width_mm(spec)
        weight = parse_weight_kg(qty)

        if width is None:
            errs.append(f"Row {idx+1} lot {lot}: could not parse width from Description 1 = '{spec}'")
            continue
        if weight <= 0:
            errs.append(f"Row {idx+1} lot {lot}: invalid Quantity '{qty}'")
            continue

        coil = Coil(
            lot=lot,
            width_mm=width,
            weight_kg=weight,
            location=location,
            window_label=info["label"],
            window_order=info["window_order"],
            is_hot=info["is_hot"],
            is_extra=info["is_extra"],
            is_under_700=(width < UNDER_WIDTH_THRESHOLD),
            group_tag=info["group_tag"],
        )
        coils.append(coil)

    return coils, errs


# ----------------------------
# Example data for quick testing (1st shift sample)
# ----------------------------
EXAMPLE_TSV = """Ship To Attention\tLot Serial Number\tDescription 1\tLocation\tQuantity
B2\tTE6B10071\tHR SPH440-OD 2.60 X 519\tG163B\t8,340.00
B2\tTB6C11014\tGA SCGA340BH-45AG 0.65 X 826\tD002A\t7,660.00
B2\tTB6B16084\tGA SCGA270D-45V 0.90 X 852\tD022A\t11,160.00
D2\tTA6B12019\tGA SCGA440-45 1.40 X 1670\tD028A\t14,574.00
D2\tTF6B25004\tHR SPH780FC-OD 2.60 X 540\tD049A\t5,138.00
D2\tTF6B25005\tHR SPH780FC-OD 2.60 X 540\tD047A\t5,140.00
E2\tTE6B21044\tGA SCGA270D-45 0.65 X 1030\tD009A\t7,557.00
E2\tTB6B10036\tGA SCGA270D-45 0.60 X 925\tD004A\t16,110.00
E2\tTA6A08020\tGA SCGA440-45 2.00 X 597\tF524B\t7,610.00
F2\tTB6B13012\tGA SCGA270D-45V-BG 0.70 X 1427\tD011A\t10,880.00
F2\tTE6B23024\tGA SCGA440-45 1.00 X 1350\tD010A\t19,736.00
H2\tTE6B21027\tGA SCGA440-45 2.00 X 1077\tD022A\t18,647.00
H2\tTE6B21046\tGA SCGA270D-45 0.65 X 1030\tD021A\t8,899.00
H2\tTB6B10026\tGA SCGA590DU-45 1.10 X 904\tE011A\t7,750.00
H2\tTB6B10039\tGA SCGA590DU-45 1.10 X 904\tE011A\t7,780.00
H2\tTB6B21013\tGA SCGA270D-45V 0.65 X 865\tD006A\t14,360.00
H2\tTE6B16063\tGA SCGA590DU-45 1.80 X 774\tE006A\t8,190.00
H2\tTE6B16064\tGA SCGA590DU-45 1.80 X 774\tE006A\t8,190.00
H2\tTA6B25033\tGA SCGA440-45 2.00 X 1125\tD005A\t17,309.00
"""


# ----------------------------
# Streamlit App
# ----------------------------
st.set_page_config(page_title=APP_TITLE, layout="wide")
st.title(APP_TITLE)

with st.sidebar:
    st.header("Settings")
    max_load_weight = st.number_input(
        "Max load weight (kg)",
        min_value=1000.0,
        max_value=100000.0,
        value=DEFAULT_MAX_LOAD_WEIGHT,
        step=10.0,
        format="%.0f",
        help="Total weight limit per truck/load."
    )
    st.caption("Rules: 2–3 coils/load; at most one coil with width < 700 mm per load; Ship Together items stay together (numbered or plain); HOT first.")

st.markdown("Provide your data using one of the methods below, then click Optimize.")

# Input method
method = st.radio("Input method", ["Paste", "Upload", "Example"], horizontal=True)

paste_help = "Paste rows copied from Excel including the header. Expected columns: Ship To Attention, Lot Serial Number, Description 1, Location, Quantity"
paste_text = ""
uploaded_file = None

if method == "Paste":
    with st.expander("Paste data (tab-separated with headers)", expanded=True):
        st.caption(paste_help)
        paste_text = st.text_area("Paste here:", height=200, value="")
        st.markdown("Tip: You can also copy the example below into the box to test.")
        with st.expander("Example input (click to view/copy)", expanded=False):
            st.code(EXAMPLE_TSV, language="text")
elif method == "Upload":
    with st.expander("Upload file", expanded=True):
        st.caption("Upload a CSV/TSV or Excel (.xlsx/.xls) file containing the required columns.")
        uploaded_file = st.file_uploader("Choose file", type=["csv", "tsv", "xlsx", "xls"])
else:
    st.info("Using built-in example data. Switch to Paste or Upload for real runs.")

# Action button
run = st.button("Optimize", type="primary")

if run:
    # Read dataframe
    df = read_input_dataframe(method, paste_text, uploaded_file)
    if df is None or df.empty:
        st.error("No data found. Please paste data with the header row, upload a file, or choose Example.")
        st.stop()

    # Normalize headers
    df.columns = [str(c).strip() for c in df.columns]

    # Validate required columns
    missing_cols = [c for c in REQUIRED_COLS if c not in df.columns]
    if missing_cols:
        st.error(f"Missing expected columns: {missing_cols}. Please include headers exactly as shown.")
        st.stop()

    # Parse into internal Coil objects
    coils, parse_errs = prepare_coils_from_df(df)
    if parse_errs:
        st.error("Some rows could not be parsed. Please fix and retry:\n" + "\n".join(parse_errs))
        st.stop()

    # Build units (group Ship Together) and validate
    units, group_errs = build_units(coils, max_load_weight)
    if group_errs:
        st.error("Ship Together validation errors:\n" + "\n".join(group_errs))
        st.stop()

    # Sort by priority and optimize
    units_sorted = sort_units_for_priority(units)
    loads = optimize_loads(units_sorted, max_load_weight)

    # Prepare output dataframe
    out_rows = []
    for i, ld in enumerate(loads, start=1):
        for c in ld.items:
            out_rows.append(
                dict(
                    LoadID=i,
                    LotSerialNumber=c.lot,
                    WidthMM=c.width_mm,
                    WeightKG=round(c.weight_kg, 2),
                    Location=c.location,
                    Window=c.window_label,
                    Priority=("HOT" if c.is_hot else ("EXTRA" if c.is_extra else c.window_label)),
                )
            )
    out_df = pd.DataFrame(out_rows, columns=["LoadID", "LotSerialNumber", "WidthMM", "WeightKG", "Location", "Window", "Priority"])

    # Summary
    st.subheader("Results")
    total_loads = len(loads)
    total_coils = len(coils)
    st.write(f"Total coils: {total_coils}  |  Total loads: {total_loads}")

    # Singleton warning (per your rule, allow exactly one only if unavoidable)
    singles = [i for i, l in enumerate(loads, start=1) if l.coil_count == 1]
    if singles:
        if len(singles) == 1:
            st.info(f"One single-coil load remains (Load {singles[0]}). This is allowed only when exactly one coil cannot be paired/trioed.")
        else:
            st.warning(f"{len(singles)} single-coil loads remain. Review constraints; this should be rare.")

    # Display per-load details
    for i, ld in enumerate(loads, start=1):
        with st.expander(f"Load {i}: {ld.coil_count} coils, {ld.total_weight:.0f} kg, under-700 count: {ld.under700_count}", expanded=False):
            show = pd.DataFrame(
                [
                    dict(
                        LotSerialNumber=c.lot,
                        WidthMM=c.width_mm,
                        WeightKG=round(c.weight_kg, 2),
                        Location=c.location,
                        Window=c.window_label,
                        Priority=("HOT" if c.is_hot else ("EXTRA" if c.is_extra else c.window_label)),
                    )
                    for c in ld.items
                ]
            )
            st.dataframe(show, use_container_width=True, hide_index=True)

    # Flat view (print-friendly table)
    st.subheader("All assigned coils")
    st.dataframe(out_df, use_container_width=True, hide_index=True)

    # CSV download (in-memory, no server storage)
    csv_bytes = out_df.to_csv(index=False).encode("utf-8")
    st.download_button(
        label="Download CSV",
        data=csv_bytes,
        file_name="optimized_loads.csv",
        mime="text/csv",
    )

    # Optional: simple HTML export for printing (kept in-memory)
    with st.expander("Print-friendly HTML (optional)", expanded=False):
        html_table = out_df.to_html(index=False)
        html_doc = f"<!doctype html><html><head><meta charset='utf-8'><title>{APP_TITLE} Results</title><style>body{{font-family:Arial, sans-serif}} table{{border-collapse:collapse;width:100%}} th,td{{border:1px solid #999;padding:6px 8px}} th{{background:#f0f0f0}}</style></head><body><h2>{APP_TITLE} Results</h2>{html_table}</body></html>"
        st.download_button(
            label="Download print-friendly HTML",
            data=html_doc.encode("utf-8"),
            file_name="load_builder_results.html",
            mime="text/html",
        )

else:
    # Helpful guidance before running
    st.markdown(
        "- Expected columns (header row required): Ship To Attention, Lot Serial Number, Description 1, Location, Quantity\n"
        "- Width is parsed as the number after the last 'X' in Description 1 (e.g., '... X 1048' → 1048).\n"
        "- 'Ship Together-<n>' in Ship To Attention keeps matching items on the same load.\n"
        "- Plain 'Ship Together' (no number) is also grouped by window token (e.g., F or F2).\n"
        "- HOT has highest priority; earlier windows are preferred; the algorithm packs tightly to reduce total loads."
    )
