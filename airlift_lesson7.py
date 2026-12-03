"""
airlift_lesson7.py  -  Stalingrad airlift: ONE map (who held the land, by date) with the charts under it

Put these two files in the SAME folder:
    airlift_lesson7.py           (this script)
    airlift_database.xlsx        (ALL the data: one sheet per table; see its README sheet)

HOW TO RUN: IDLE > File > New File > paste > Save As airlift_lesson7.py > F5
Needs: pandas, numpy, plotly
Sections: 1-8 data and model (3b: capacity inputs from Hayward), 10 aircraft chart, 12-15 places and map helpers,
16-18 bread, supply gaps, ammunition (data), 19 units named in TIK, 19b control points,
22 the map (unit symbols, pocket outlines, fronts) and chart figures (pocket outlines from the pocket_estimates sheet: Osprey Map 59 and a German pocket map), 23 one page with everything, 21 order of battle
"""

# ----------------------------------------------------------------------
# 1. SETUP AND SETTINGS
# ----------------------------------------------------------------------
import os
import re
import glob
import textwrap
import numpy as np
import pandas as pd

pd.set_option("display.width", 220)
pd.set_option("display.max_columns", None)
pd.set_option("display.max_colwidth", 60)
pd.set_option("display.float_format", "{:.2f}".format)

HERE = os.path.dirname(os.path.abspath(__file__))
HOME = os.path.expanduser("~")

# ---- TEXT HELPERS: Title Case for chart text, full (wrapped) hover text ----
SMALL_WORDS = {"a", "an", "and", "as", "at", "but", "by", "for", "from", "in", "of", "on",
               "or", "the", "to", "vs", "vs.", "per", "with", "via"}
UNIT_WORDS = {"t", "g", "kg", "km", "m3", "mi"}      # stay lowercase after a number: 100 t

def tc(text):
    """Title Case: 'full supply' -> 'Full Supply', "paulus's request" -> "Paulus's Request".
    Small words (of, to, per...) stay lowercase in the middle; words with digits, capitals inside
    (TIK, VIII, S02) or a slash (t/day) are left alone. Safe to run twice."""
    if not isinstance(text, str):
        return text
    parts = re.split(r"(<[^>]+>|\s+|[|:;,()\[\]=])", text)
    out, start, prev_num = [], True, False
    for p in parts:
        if p == "" or p.startswith("<") or p.isspace():
            out.append(p)
            continue
        if len(p) == 1 and p in "|:;,()[]=":
            out.append(p)
            if p in "|:;([":
                start = True
            continue
        if (re.search(r"\d", p) or "/" in p or p[1:] != p[1:].lower()
                or (p.lower() in UNIT_WORDS and prev_num)):
            new = p
        elif p.lower() in SMALL_WORDS and not start:
            new = p.lower()
        else:
            new = "-".join(w[:1].upper() + w[1:] for w in p.split("-"))
        out.append(new)
        start = False
        prev_num = bool(re.fullmatch(r"[\d.,\-\u2013]+", p))
    return "".join(out)

def cap(value, short=40):
    """For hover values: short labels get Title Case, long sentences just get a capital first letter."""
    if value is None or (isinstance(value, float) and np.isnan(value)):
        return ""
    t = str(value).strip()
    if not t:
        return t
    return tc(t) if len(t) <= short else t[0].upper() + t[1:]

def cap_col(series):
    return series.map(cap)

def wrap_hover(text, width=80):
    """Break long hover lines so the whole text shows (no cut-off)."""
    segs = str(text).split("<br>")
    return "<br>".join("<br>".join(textwrap.wrap(g, width)) if len(re.sub(r"<[^>]+>", "", g)) > width else g
                       for g in segs)

def tc_label(text, long_sentence=90):
    """Chart labels get Title Case; a long sentence (a note) only gets a capital first letter."""
    if not isinstance(text, str):
        return text
    plain = re.sub(r"<[^>]+>", "", text)
    return tc(text) if len(plain) <= long_sentence else text[:1].upper() + text[1:]

def polish(fig):
    """Last step for every chart: Title Case all titles, axis titles, legend names and notes,
    and make hover boxes show the full text (the '...' came from Plotly's 15-letter limit on names)."""
    try:
        lay = fig.layout
        if isinstance(lay.title.text, str):
            lay.title.text = tc_label(lay.title.text)
        for ax in ("xaxis", "yaxis"):
            t = getattr(lay, ax).title.text
            if isinstance(t, str):
                getattr(lay, ax).title.text = tc_label(t)
        for a in lay.annotations:
            if isinstance(a.text, str):
                a.text = tc_label(a.text)
        for t in fig.data:
            if isinstance(t.name, str):
                t.name = tc_label(t.name)
        for fr in fig.frames:
            for t in fr.data:
                if isinstance(t.name, str):
                    t.name = tc_label(t.name)
        fig.update_layout(hoverlabel=dict(namelength=-1, align="left", bgcolor="white"))
    except Exception as e:
        print("Could not finish styling one chart:", e)
    return fig

# ---- SOURCE PRIORITY: when Hayward and another source report the same thing, Hayward comes first ----
HAYWARD_IDS = ["S01", "S02"]          # Hayward, Stopped at Stalingrad (and his earlier work in the table)
TIK_IDS = ["S11", "S12"]              # TIKhistory video episodes

def source_priority(source_id):
    """0 = Hayward, 1 = every other source, 2 = TIK."""
    if source_id in HAYWARD_IDS:
        return 0
    return 2 if source_id in TIK_IDS else 1

def best_source_rows(frame, keys):
    """For each key (e.g. date), keep only the rows from the highest-priority source that has one."""
    prio = frame["source_id"].map(source_priority)
    best = prio.groupby([frame[k] for k in keys]).transform("min")
    return frame[prio == best]

REQ_MIN = 300       # t/day bare minimum
SCENARIOS = {       # S = serviceability, Z = sorties/day, X = tons/sortie
    "pessimistic": {"S": 0.20, "Z": 1.0, "X": 1.5},
    "central":     {"S": 0.30, "Z": 1.5, "X": 1.6},
    "optimistic":  {"S": 0.38, "Z": 2.0, "X": 2.0},   # S and X are overwritten below from Hayward's figures; Z stays an assumption
}

# ----------------------------------------------------------------------
# 2. FIND AND LOAD THE MASTER DATABASE
# ----------------------------------------------------------------------
def find_file(name):
    """Look next to this script first, then Desktop (including a OneDrive
    Desktop on Windows), Documents, Downloads (and one folder level inside each)."""
    candidates = [os.path.join(HERE, name), os.path.join(HOME, "Desktop", name)]
    # Windows work computers often keep the Desktop inside a OneDrive folder
    candidates += sorted(glob.glob(os.path.join(HOME, "OneDrive*", "Desktop", name)))
    for base in ("Desktop", "Documents", "Downloads"):
        candidates += sorted(glob.glob(os.path.join(HOME, base, name)))
        candidates += sorted(glob.glob(os.path.join(HOME, base, "*", name)))
    for path in candidates:
        if os.path.exists(path):
            return path
    return None

# ALL the data lives in ONE Excel workbook, one sheet per table (see its README sheet).
DB_PATH = find_file("airlift_database.xlsx")
if DB_PATH is None:
    raise FileNotFoundError("Could not find airlift_database.xlsx. Put it in the "
                            "same folder as this script.")
print("Using database:", DB_PATH)

# The columns this script reads from each sheet. A workbook that lacks any of them is out of step with the script
# (the script and the workbook are a matched pair), so stop at once with a list instead of a KeyError halfway through.
REQUIRED_COLUMNS = {
    "coast_sea": ["feature_id", "vertex_order", "lat", "lon", "source_id"],
    "control_points": ["place_id", "place_name", "lat", "lon", "date_start", "date_end", "event", "controller_after", "statement",
                       "evidence_ref", "confidence", "on_map", "tier"],
    "country_status": ["iso3", "name", "status_1942", "source_id", "colour_hex", "colour_rule", "parent_or_occupier", "colour_note"],
    "hayward_maps": ["map_page", "feature_id", "geometry", "vertex_order", "status", "lat", "lon", "confidence", "georef_error", "source_id"],
    "master": ["record_id", "category", "variable", "date_start", "date_end", "value_low", "value_high", "value_text", "unit",
               "source_id", "page_ref", "tier", "confidence", "conflict_flag"],
    "orbat": ["unit", "nation", "level", "commander_named", "statement", "refs", "source_id", "tier"],
    "palette": ["key", "hex"],
    "places": ["place_id", "name_en", "name_de", "type", "lat", "lon", "km_to_pitomnik", "role", "airlift_role", "date_from",
               "date_lost_low", "source_refs", "is_rail_point"],
    "pocket_estimates": ["pocket_id", "date_from", "date_to", "description", "vertex_order", "lat", "lon", "basis", "confidence", "source_id"],
    "sources": ["id", "tier", "author"],
    "supply": ["record_id", "commodity", "kind", "variable", "date_start", "date_end", "value_low", "value_high", "unit", "value_text",
               "source_id", "page_ref", "tier", "conflict_flag"],
    "town_labels": ["name_en", "lat", "lon", "kind", "basis"],
    "unit_mentions": ["mention_id", "episode", "timestamp", "unit", "context", "level", "nation_guess", "source_id", "tier"],
    "unit_positions": ["nation", "unit_name", "label", "echelon", "symbol", "date_from", "date_to", "lat", "lon", "position_basis",
                       "source_id", "source_ref", "confidence"],
}

def check_workbook():
    """Compare the workbook's sheet headers with REQUIRED_COLUMNS and stop with one clear message listing every gap."""
    with pd.ExcelFile(DB_PATH) as xl:
        problems = []
        for sheet, cols in REQUIRED_COLUMNS.items():
            if sheet not in xl.sheet_names:
                problems.append("  sheet '%s' is missing" % sheet)
                continue
            have = set(pd.read_excel(xl, sheet_name=sheet, nrows=0).columns)
            missing = [c for c in cols if c not in have]
            if missing:
                problems.append("  sheet '%s' lacks: %s" % (sheet, ", ".join(missing)))
    if problems:
        raise SystemExit("The workbook does not match this script:\n" + "\n".join(problems) +
                         "\nWorkbook used: %s\nUse the workbook that goes with this script (keep them in the same folder)." % DB_PATH)
check_workbook()

def read_table(sheet, **kwargs):
    """Read one sheet of the workbook as a table."""
    return pd.read_excel(DB_PATH, sheet_name=sheet, **kwargs)

master = read_table("master", parse_dates=["date_start", "date_end"])
print("Records:", len(master))

# ----------------------------------------------------------------------
# 3. BUILD THE DAILY TABLE AND THE FLEET ANCHORS FROM THE DATABASE
# ----------------------------------------------------------------------
daily = master[master["category"] == "daily"]

def pick(variable, low_name, high_name):
    """One variable's low/high values by date, as a small table."""
    sub = daily[daily["variable"] == variable]
    return sub[["date_start", "value_low", "value_high"]].rename(
        columns={"date_start": "date", "value_low": low_name, "value_high": high_name})

df = pd.DataFrame({"date": sorted(daily["date_start"].unique())})
df = df.merge(pick("aircraft_sent", "aircraft_low", "aircraft_high"), on="date", how="left")
df = df.merge(pick("tons_delivered", "tons_low", "tons_high"), on="date", how="left")

# ---- HAYWARD FIRST: on any day where Hayward gives a tonnage, his figure is the one we plot ----
# (the other source's figure moves to the hover box as 'also reported'). Hayward-only days are added.
hay = master[master["source_id"].isin(HAYWARD_IDS) & (master["variable"] == "tons_delivered") &
             master["category"].isin(["daily", "daily_alt"])]
hay_by_day = hay.groupby("date_start").agg(
    h_low=("value_low", "min"), h_high=("value_high", "max"),
    h_src=("source_id", lambda x: ", ".join(sorted(set(x)))),
    h_page=("page_ref", lambda x: "; ".join(dict.fromkeys(x))),
    h_flag=("conflict_flag", lambda x: " / ".join(dict.fromkeys(x.dropna()))))
new_days = hay_by_day.index.difference(df["date"])
df = pd.concat([df, pd.DataFrame({"date": new_days})]).sort_values("date").reset_index(drop=True)
df = df.merge(hay_by_day, left_on="date", right_index=True, how="left")
has_h = df["h_low"].notna()
df["other_low"] = df["tons_low"].where(has_h)
df["other_high"] = df["tons_high"].where(has_h)
df.loc[has_h, "tons_low"] = df.loc[has_h, "h_low"]
df.loc[has_h, "tons_high"] = df.loc[has_h, "h_high"]
print("\nDays where Hayward's tonnage is used first:", int(has_h.sum()),
      "| of which another source also had a figure:", int(df["other_low"].notna().sum()))

# Fleet anchors: dated fleet counts from the database (we use value_high)
FLEET_VARIABLES = ["transports_on_strength", "transports_available"]
anchors = master[(master["category"] == "fleet") &
                 (master["variable"].isin(FLEET_VARIABLES))]
anchors = best_source_rows(anchors, ["date_start"])      # Hayward first on any shared date
anchors = anchors.sort_values("date_start")[
    ["date_start", "value_high", "variable", "source_id", "page_ref", "conflict_flag"]]
print("\nFleet anchors read from the database:")
print(anchors.to_string(index=False))

def fleet_on(dates):
    """Straight-line fleet estimate between anchors; NaN outside them."""
    x = dates.map(pd.Timestamp.toordinal).to_numpy(dtype=float)
    xp = anchors["date_start"].map(pd.Timestamp.toordinal).to_numpy(dtype=float)
    fp = anchors["value_high"].to_numpy(dtype=float)
    return np.interp(x, xp, fp, left=np.nan, right=np.nan)

df["fleet"] = fleet_on(df["date"])

# ----------------------------------------------------------------------
# 3b. CALIBRATION: replace assumed S and X with Hayward's own figures wherever the database has them
#     S = share of transports serviceable, X = tons per sortie. Z (sorties per aircraft per day) stays an ASSUMPTION.
# ----------------------------------------------------------------------
def _hv(variable, source="S02"):
    sub = master[(master["variable"] == variable) & (master["source_id"] == source)]
    return None if sub.empty else float(sub["value_high"].iloc[0])

_ju_op, _ju_on = _hv("ju52_operational"), _hv("ju52_fleet_on_strength")
_he_op, _he_on = _hv("he111_operational"), _hv("he111_on_strength")
_cal = {
    ("pessimistic", "S"): (None if _hv("transport_operational_rate_milch_arrival") is None else _hv("transport_operational_rate_milch_arrival") / 100,
                           "Hayward p.300: transport operational rate 20% when Milch arrived (16-27 Jan)"),
    ("central", "S"):     (None if None in (_ju_op, _ju_on, _he_op, _he_on) else (_ju_op + _he_op) / (_ju_on + _he_on),
                           "Hayward p.290: 16 Jan, Ju 52 42 of 140 and He 111 41 of 140 operational (p.322-323 gives 30.6% on 31 Jan)"),
    ("optimistic", "S"):  (None if _hv("transport_operational_rate_pre_airlift") is None else _hv("transport_operational_rate_pre_airlift") / 100,
                           "Hayward p.247: transport operational rate 40% before the airlift (28 Jun-24 Nov)"),
    ("pessimistic", "X"): (_hv("ju52_payload_realistic", "S11"), "TIK E39 (Pickert): realistic Ju 52 payload 1.5 t (tier 3)"),
    ("central", "X"):     (None if None in (_hv("ju52_payload_nominal", "S13"), _hv("air_supply_container_payload_share_of_nominal"))
                           else _hv("ju52_payload_nominal", "S13") * _hv("air_supply_container_payload_share_of_nominal"),
                           "S13 nominal Ju 52 payload 2.5 t x Hayward p.240-241 (n.65): container payload about two-thirds of nominal"),
    ("optimistic", "X"):  (_hv("ju52_payload_nominal", "S22"), "S22: Ju 52 payload 2.0 t (tier 3)"),
}
print("\nCapacity model inputs (S and X from the database; Z is an assumption):")
for (scen, key), (val, why) in _cal.items():
    if val is not None:
        SCENARIOS[scen][key] = round(val, 3)
    print("  %-12s %s = %.3f  %s" % (scen, key, SCENARIOS[scen][key], why if val is not None else "(assumed: database value not found)"))
print("  Z (sorties per aircraft per day): 1.0 / 1.5 / 2.0 are ASSUMPTIONS; TIK E39 gives a maximum of 2, Hayward p.258 gives a 2-4 hour turnaround in the pocket.")

# ----------------------------------------------------------------------
# 4. CAPACITY MODEL
# ----------------------------------------------------------------------
def aircraft_needed(R, X, Z, S):
    flying = R / (X * Z)
    assigned = flying / S
    return flying, assigned

def lift_capacity(fleet, S, Z, X):
    return fleet * S * Z * X

for name, p in SCENARIOS.items():
    df["cap_" + name] = lift_capacity(df["fleet"], p["S"], p["Z"], p["X"])

df["sent_share_low"] = df["aircraft_low"] / df["fleet"]
df["sent_share_high"] = df["aircraft_high"] / df["fleet"]
df["util_low"] = df["tons_low"] / df["cap_central"]
df["util_high"] = df["tons_high"] / df["cap_central"]

# ----------------------------------------------------------------------
# 5. CAPACITY vs DELIVERED
# ----------------------------------------------------------------------
cols = ["date", "fleet", "cap_pessimistic", "cap_central", "cap_optimistic",
        "tons_low", "tons_high", "util_low", "util_high"]
window = df[df["fleet"].notna()]
print("\nCapacity vs delivered (tons/day), days with a fleet estimate:")
print(window[cols].to_string(index=False))

print("\nAverages over the %d days with a fleet estimate:" % len(window))
for name in SCENARIOS:
    print("  capacity %-12s %6.0f t/day" % (name, window["cap_" + name].mean()))
print("  delivered (low-high)    %6.0f to %.0f t/day"
      % (window["tons_low"].mean(), window["tons_high"].mean()))

print("\nFleet needed for the 300 t minimum, by scenario (assigned aircraft):")
for name, p in SCENARIOS.items():
    flying, assigned = aircraft_needed(REQ_MIN, p["X"], p["Z"], p["S"])
    print("  %-12s %4.0f flying, %4.0f assigned" % (name, flying, assigned))

# ----------------------------------------------------------------------
# 6. WHAT IS IN THE DATABASE
# ----------------------------------------------------------------------
print("\nRecords by source and category:")
print(master.groupby(["source_id", "category"]).size().to_string())

if True:
    bib = read_table("sources")
    used = master["source_id"].value_counts().rename("records")
    ledger = bib.set_index("id").join(used, how="inner")
    print("\nSources used in the database:")
    print(ledger[["tier", "author", "records"]].to_string())

print("\nRecords flagged as conflicts or ranges:")
flagged = master[master["conflict_flag"].notna()]
print(flagged[["record_id", "variable", "date_start", "source_id",
               "page_ref", "conflict_flag"]].to_string(index=False))

# ----------------------------------------------------------------------
# 7. THE SUPPLY STAGES
#    on strength > serviceable > sent > sorties flown > sorties landed > tons
# ----------------------------------------------------------------------
# MODEL (not data): serviceable aircraft = fleet x S ; sorties possible = serviceable x Z
for name, p in SCENARIOS.items():
    df["serviceable_" + name] = df["fleet"] * p["S"]
    df["sorties_possible_" + name] = df["serviceable_" + name] * p["Z"]

print("\nModelled serviceable aircraft and sorties possible per day (MODEL, not data):")
print(df[df["fleet"].notna()][["date", "fleet", "serviceable_pessimistic", "serviceable_central",
      "serviceable_optimistic", "sorties_possible_central", "aircraft_low", "aircraft_high"]].to_string(index=False))

STAGE_VARIABLES = ["transports_on_strength", "transports_available",
                   "transport_serviceability_pct", "operational_rate_transports",
                   "max_sorties_per_aircraft_day", "sorties_flown", "sorties_landed"]
stages = master[master["variable"].isin(STAGE_VARIABLES)]
print("\nStage records in the database:")
print(stages.sort_values(["variable", "date_start"])[["record_id", "variable", "date_start",
      "value_low", "value_high", "unit", "source_id", "conflict_flag"]].to_string(index=False))

# Each source's sorties go with ITS OWN tons total:
# S22 uses the 8,350 t total (71 days); S25 only counts 3,294.8 t (its table).
TOTALS = {"S22": (8350.0, 71), "S25": (3294.8, 71)}
print("\nImplied by the period sortie totals (each source with its own tons total):")
for _, r in master[master["variable"].isin(["sorties_flown", "sorties_landed"])].iterrows():
    if r["source_id"] not in TOTALS:   # e.g. S02 Luftflotte 4 sortie counts have no airlift tons total
        continue
    tons, days = TOTALS[r["source_id"]]
    n = r["value_high"]
    print("  %s %-14s %5.0f sorties: %4.1f per day, %.2f t per sortie (%.0f t)"
          % (r["source_id"], r["variable"], n, n / days, tons / n, tons))

# ----------------------------------------------------------------------
# 8. AIRCRAFT SENT vs TONS: ARE THE COUNTS AIRCRAFT OR SORTIES?
# ----------------------------------------------------------------------
df["tons_per_aircraft_low"] = df["tons_low"] / df["aircraft_high"]
df["tons_per_aircraft_high"] = df["tons_high"] / df["aircraft_low"]
print("\nTons per aircraft sent (low-high):")
print(df[["date", "aircraft_low", "aircraft_high", "tons_low", "tons_high",
          "tons_per_aircraft_low", "tons_per_aircraft_high"]].dropna(subset=["tons_low"]).to_string(index=False))

# ----------------------------------------------------------------------
# 8a. HOVER COLUMNS: bring the source of each daily tons figure into df
# ----------------------------------------------------------------------
src = daily[daily["variable"] == "tons_delivered"][["date_start", "source_id", "page_ref", "conflict_flag"]]
src = src.rename(columns={"date_start": "date"})
df = df.merge(src, on="date", how="left")
# where Hayward's figure was used, show Hayward as the source and keep the other figure for the hover
def _range(lo, hi):
    return "%.0f t" % lo if lo == hi else "%.0f-%.0f t" % (lo, hi)
other = [("%s (%s): %s" % (a, b, _range(lo, hi)) if pd.notna(lo) else None)
         for a, b, lo, hi in zip(df["source_id"], df["page_ref"], df["other_low"], df["other_high"])]
df["other_source"] = pd.Series(other, index=df.index)
df.loc[has_h, ["source_id", "page_ref", "conflict_flag"]] = df.loc[has_h, ["h_src", "h_page", "h_flag"]].to_numpy()

# ----------------------------------------------------------------------
# 8b. HOVER TEXT: what shows up when you point at a dot
# ----------------------------------------------------------------------
df["hover"] = (df["date"].dt.strftime("%d %b %Y")
               + "<br>Source: " + df["source_id"].fillna("") + " (" + df["page_ref"].fillna("") + ")"
               + df["other_source"].map(lambda t: "<br>Also Reported: " + t if isinstance(t, str) else "")
               + "<br>Flag: " + cap_col(df["conflict_flag"].fillna("none"))).map(wrap_hover)

import plotly.graph_objects as go

# Colours for nations and zones (approximations of Hearts of Iron 4 map colours; editable in the palette sheet)
_pal = read_table("palette")
PAL = dict(zip(_pal["key"], _pal["hex"]))

# ----------------------------------------------------------------------
# 10. CHART 2: AIRCRAFT SENT vs MODELLED SERVICEABLE FLEET
# ----------------------------------------------------------------------
fig2 = go.Figure()
fig2.add_trace(go.Bar(x=df["date"], y=df["aircraft_high"],
                      name="Aircraft sent (high)", text=df["hover"], hoverinfo="text"))
fig2.add_trace(go.Scatter(x=df["date"], y=df["serviceable_central"], mode="lines",
                          name="Serviceable aircraft (central model, not data)"))
fig2.update_layout(
    title="Aircraft Sent vs Modelled Serviceable Fleet (Preliminary)",
    xaxis_title="Date",
    yaxis_title="Aircraft per day",
    template="plotly_white",
    height=600,
    legend=dict(orientation="h", yanchor="top", y=-0.2, xanchor="left", x=0),
)
fig2.add_annotation(
    text="Note: 'aircraft sent' may count flights rather than aircraft; the line is fleet x 30% serviceability (a model).",
    xref="paper", yref="paper", x=0, y=-0.35, showarrow=False, align="left")
polish(fig2).write_html(os.path.join(HERE, "airlift_chart2.html"))

# ---- SUPPLY TABLE (loaded early so the map titles can use it) ----
supply = read_table("supply", parse_dates=["date_start", "date_end"])

def latest_value(variable, day):
    """The most recent record for this variable on or before the day, or None."""
    sub = supply[(supply["variable"] == variable) &
                 (supply["date_start"] <= pd.Timestamp(day))].copy()
    if sub.empty:
        return None
    sub["_p"] = sub["source_id"].map(source_priority)
    # latest date wins; on the same date Hayward is placed last so .iloc[-1] picks him
    sub = sub.sort_values(["date_start", "_p"], ascending=[True, False], kind="stable")
    return sub.iloc[-1]

# ----------------------------------------------------------------------
# 12. THE PLACE TABLE
# ----------------------------------------------------------------------
places = read_table("places")
print("\nPlaces loaded:", len(places))
print(places[["place_id", "name_en", "type", "lat", "lon", "km_to_pitomnik"]].to_string(index=False))

# ----------------------------------------------------------------------
# 13. THE MAP
# ----------------------------------------------------------------------

# Hover text: what shows when you point at a place
on_map = places.dropna(subset=["lat", "lon"]).copy()
print("Places with coordinates:", len(on_map))
on_map["hover"] = ("<b>" + on_map["name_en"] + "</b> (" + on_map["name_de"] + ")"
                   + "<br>" + cap_col(on_map["role"].fillna(""))
                   + "<br>Airlift: " + cap_col(on_map["airlift_role"].fillna("none recorded"))
                   + "<br>Lost: " + cap_col(on_map["date_lost_low"].fillna("not recorded"))
                   + "<br>Source: " + on_map["source_refs"].fillna("")).map(wrap_hover)

# The state of each place on a given day
on_map["from_dt"] = pd.to_datetime(on_map["date_from"])
on_map["lost_dt"] = pd.to_datetime(on_map["date_lost_low"])

def status_on(day):
    """'not yet in use', 'active' or 'lost' for every place on that day."""
    day = pd.Timestamp(day)
    status = pd.Series("active", index=on_map.index)
    status[on_map["from_dt"].notna() & (on_map["from_dt"] > day)] = "not yet in use"
    status[on_map["lost_dt"].notna() & (on_map["lost_dt"] <= day)] = "lost"
    return status

for day in ["1942-11-25", "1942-12-26", "1943-01-18"]:
    print(day, status_on(day).value_counts().to_dict())

# One colour and one legend entry per type of place
TYPES = {
    "airfield_pocket": ("Airfield inside the pocket", "red"),
    "airfield_outside": ("Airfield outside the pocket", "blue"),
    "city": ("City", "black"),
    "town_bridge": ("Town / river crossing", "green"),
    }

# ---- RAIL POINTS: drawn as red squares-sized markers, separate from airfields ----
rail_pts = on_map[on_map["is_rail_point"] == True]
print("Rail points with coordinates:", len(rail_pts), "of 2 (Chir station, Rychkov bridge)")

def rail_trace(day):
    """One trace for the rail points: red while usable, black once lost."""
    status = status_on(day)
    colours = ["black" if status[i] == "lost" else "red" for i in rail_pts.index]
    return go.Scattergeo(lat=rail_pts["lat"], lon=rail_pts["lon"], mode="markers+text",
        marker=dict(size=16, color=colours), text=rail_pts["name_en"], textposition="bottom right",
        hovertext=rail_pts["hover"], hoverinfo="text", name="Rail Points (Red = in Use, Black = Lost)", showlegend=False)

# 14 MAP ON ONE DAY
STATUS_STYLE = {
    "active": ("In Use", "green"),
    "not yet in use": ("Not Yet in Use", "lightgrey"),
    "lost": ("Lost or Abandoned", "black"),
    }

# Only the Places That Have a Start Date or a Loss Date
dated = on_map[on_map["from_dt"].notna() | on_map["lost_dt"].notna()]

TEXTPOS = {"Pitomnik": "middle left", "Gumrak": "top center", "Stalingradskiy": "middle right", "Basargino": "bottom center", "Karpovka (airstrip)": "bottom left",
           "Tusov": "top left", "Tatsinskaya": "bottom left", "Morozovsk": "top center", "Oblivskaya": "top center", "Zverevo": "bottom center",
           "Novocherkassk": "bottom center", "Salsk": "bottom right", "Kotelnikovo": "bottom right", "Voroshilovgrad": "top center", "Stalino": "top center", "Zaporozhye": "top center"}
def traces_for(day):
    """The airfield layers for one day: one layer per state. Airfields are the main subject of the map, so they are large and labelled."""
    status = status_on(day)
    traces = []
    for state, (label, colour) in STATUS_STYLE.items():
        group = dated[status[dated.index] == state]
        traces.append(go.Scattergeo(
            lat=group["lat"], lon=group["lon"], mode="markers+text", text=group["name_en"], textposition=[TEXTPOS.get(n, "top center") for n in group["name_en"]],
            textfont=dict(size=11, color="#111111"),
            marker=dict(size=17 if state != "lost" else 15, color=colour, symbol="circle" if state != "lost" else "x",
                        line=dict(width=2, color="black")),
            hovertext=group["hover"], hoverinfo="text", name="Airfield: " + label, showlegend=(state != "not yet in use")))
    return traces

#15 MAP WITH A DATE SLIDER
days = pd.date_range("1942-11-19", "1943-02-03")

# The day's numbers, as one line of text for the map title
by_date = df.set_index("date")

def day_summary(d):
    """The day's delivery and capacity, read from the daily table."""
    text = d.strftime("%d %b %Y")
    if d in by_date.index and pd.notna(by_date.loc[d, "tons_low"]):
        row = by_date.loc[d]
        if row["tons_low"] == row["tons_high"]:
            text += " | delivered %.0f t" % row["tons_low"]
        else:
            text += " | delivered %.0f-%.0f t" % (row["tons_low"], row["tons_high"])
        if pd.notna(row["cap_central"]):
            text += " | central capacity %.0f t" % row["cap_central"]
    else:
        text += " | no daily delivery figure"
    ration = latest_value("food_ration_bread_g", d)
    if ration is not None:
        text += " | bread ration %.0f g (as of %s)" % (ration["value_high"], ration["date_start"].strftime("%d %b"))
    return tc(text + " | minimum need %d t | %s" % (REQ_MIN, zone_note(d)))

# The routes flown on a given day: every open hub to the pocket airfield in use
HUB_IDS = ["L004", "L005", "L008", "L009", "L018", "L019", "L020", "L010"]
POCKET_ORDER = ["L002", "L003", "L015"] # Pitomnik, then Gumrak, then Stalingradskiy

ROUTE_BUCKETS = [("Route: 100% or More of the 300 t Minimum", "#0b7a75"),
                 ("Route: 50-99% of the Minimum", "#f2a900"),
                 ("Route: Under 50% of the Minimum", "#e66100"),
                 ("Route: No Daily Figure", "#9a9a9a")]
try:                                          # arrowheads along the routes (needs a recent Plotly; skipped if not supported)
    go.Scattergeo(marker=dict(symbol="arrow", angleref="previous"))
    _ARROW = dict(symbol="arrow", angleref="previous")
except Exception:
    _ARROW = dict(symbol="triangle-up")

def route_traces(day):
    """Four layers, always in the same order; only one has lines on a given day. Line thickness = tons delivered that day
    (shared across the open routes); colour = share of the 300 t/day bare minimum. Each route runs hub -> the pocket airfield in use."""
    status = status_on(day)
    ids = on_map["place_id"]
    segs = []
    open_fields = [p for p in POCKET_ORDER if status[ids == p].iloc[0] == "active"]
    if open_fields:
        dest = on_map[ids == open_fields[0]].iloc[0]
        for h in HUB_IDS:
            if status[ids == h].iloc[0] == "active":
                hub = on_map[ids == h].iloc[0]
                segs.append((hub["lat"], hub["lon"], dest["lat"], dest["lon"]))
    tons = None
    if day in by_date.index and pd.notna(by_date.loc[day, "tons_high"]):
        tons = float(by_date.loc[day, "tons_high"])
    if tons is None:
        bucket, width = 3, 2.0
    else:
        ratio = tons / REQ_MIN
        bucket = 0 if ratio >= 1 else (1 if ratio >= 0.5 else 2)
        width = float(np.clip(tons / max(len(segs), 1) / 10.0, 2.0, 7.0))
    out = []
    for b, (name, colour) in enumerate(ROUTE_BUCKETS):
        lat, lon, size = [], [], []
        if b == bucket:
            for a0, o0, a1, o1 in segs:
                for f in (0.0, 0.62, 1.0):
                    lat.append(a0 + f * (a1 - a0)); lon.append(o0 + f * (o1 - o0))
                size += [0, width + 9, 0]
                lat.append(None); lon.append(None); size.append(0)
        out.append(go.Scattergeo(lat=lat, lon=lon, mode="lines+markers", line=dict(width=width, color=colour),
                                 marker=dict(size=size, color=colour, **_ARROW), hoverinfo="skip", name=name, legendgroup="routes", opacity=0.8))
    return out

def airlift_card(d):
    """The big on-map readout of the airlift for the selected day."""
    status = status_on(d)
    ids = on_map["place_id"]
    open_p = [on_map[ids == p].iloc[0]["name_en"] for p in POCKET_ORDER if status[ids == p].iloc[0] == "active"]
    if d in by_date.index and pd.notna(by_date.loc[d, "tons_low"]):
        lo, hi = float(by_date.loc[d, "tons_low"]), float(by_date.loc[d, "tons_high"])
        if lo == hi:
            line = "Delivered: %.0f t = %.0f%% of the 300 t/day bare minimum" % (hi, 100 * hi / REQ_MIN)
        else:
            line = "Delivered: %.0f-%.0f t = %.0f-%.0f%% of the 300 t/day bare minimum" % (lo, hi, 100 * lo / REQ_MIN, 100 * hi / REQ_MIN)
    else:
        line = "No daily delivery figure for this date"
    text = "<b>The Airlift, %s</b><br>%s<br>Pocket airfields open: %s" % (d.strftime("%d %b %Y"), line, ", ".join(open_p) or "none (supplies by air drop only)")
    return dict(text=text, xref="paper", yref="paper", x=0.01, y=0.99, xanchor="left", yanchor="top", showarrow=False, align="left",
                bgcolor="rgba(255,255,255,0.92)", bordercolor="#333333", borderwidth=1, borderpad=8, font=dict(size=14))

# ----------------------------------------------------------------------
# 16. SUPPLY BY CATEGORY
# ----------------------------------------------------------------------
# (the supply table is loaded earlier, just before the place table)
print("\nSupply records:", len(supply))
print(supply.groupby(["commodity", "kind"]).size())

# The bread ration, in date order
bread = supply[supply["variable"] == "food_ration_bread_g"].copy()
bread = best_source_rows(bread, ["date_start"]).sort_values("date_start")     # Hayward first on a shared date
print("\nBread ration records:")
print(bread[["date_start", "value_low", "value_high", "page_ref", "conflict_flag"]].to_string(index=False))

# Hover text: date, what the source says, where it comes from
bread["hover"] = (bread["date_start"].dt.strftime("%d %b %Y")
                  + "<br>" + cap_col(bread["value_text"].fillna(""))
                  + "<br>Source: " + bread["source_id"] + " (" + bread["page_ref"] + ")"
                  + "<br>Flag: " + cap_col(bread["conflict_flag"].fillna("none"))).map(wrap_hover)

# ----------------------------------------------------------------------
# 17. SUPPLY GAPS: WHAT WE HAVE, BY COMMODITY AND KIND
# ----------------------------------------------------------------------
# The grid: how many records in each box. A 0 is a gap in our data.
grid = supply.groupby(["commodity", "kind"]).size().unstack(fill_value=0)
print("\nSupply records by commodity and kind (0 = gap):")
print(grid)

SHOW = ["commodity", "variable", "date_start", "value_low", "value_high",
        "unit", "source_id", "page_ref"]

print("\nREQUIREMENTS:")
req = supply[supply["kind"] == "requirement"].sort_values(["commodity", "date_start"])
print(req[SHOW].to_string(index=False))

print("\nDELIVERED:")
dlv = supply[supply["kind"] == "delivered"].sort_values(["commodity", "date_start"])
print(dlv[SHOW].to_string(index=False))

# Which commodities have a requirement, a delivered figure, or both?
has_req = set(req["commodity"])
has_dlv = set(dlv["commodity"])
print("\nCommodity check:")
for c in sorted(set(supply["commodity"])):
    print("  %-14s requirement: %-3s delivered: %-3s" % (
        c, "yes" if c in has_req else "NO", "yes" if c in has_dlv else "NO"))

# Save a checklist of the gaps for the library trip
rows = []
for c in sorted(set(supply["commodity"])):
    for k in ["requirement", "stock", "consumption", "delivered"]:
        n = int(grid.loc[c, k]) if (c in grid.index and k in grid.columns) else 0
        rows.append({"commodity": c, "kind": k, "records": n,
                     "gap": "yes" if n == 0 else "", "found_in_book": ""})
gaps = pd.DataFrame(rows)
gaps.to_csv(os.path.join(HERE, "supply_gaps.csv"), index=False)
print("\nSaved supply_gaps.csv (", int((gaps["gap"] == "yes").sum()), "gaps )")

# ----------------------------------------------------------------------
# 18. CHART 5: AMMUNITION STOCK AS A SHARE OF NEED (about 20 Dec 1942)
# ----------------------------------------------------------------------
ammo = supply[supply["variable"].str.startswith("ammunition_stock_pct")].copy()
ammo = best_source_rows(ammo, ["variable"])                                  # Hayward first for each ammunition type
ammo["label"] = ammo["variable"].str.replace("ammunition_stock_pct_of_need_", "", regex=False).map(tc)

ammo["hover"] = (ammo["label"]
                 + "<br>" + cap_col(ammo["value_text"].fillna(""))
                 + "<br>Range: " + ammo["value_low"].astype(int).astype(str)
                 + " to " + ammo["value_high"].astype(int).astype(str) + " % of Need"
                 + "<br>Source: " + ammo["source_id"] + " (" + ammo["page_ref"] + ")").map(wrap_hover)

# ----------------------------------------------------------------------
# 19. UNITS NAMED IN THE TIK EPISODES (first look at troop dispositions)
# ----------------------------------------------------------------------
units = read_table("unit_mentions")
print("\nUnit mentions:", len(units), "| different units:", units["unit"].nunique())
print(units["nation_guess"].value_counts())

# How often each unit is named in each episode
EPISODES = ["E30", "E38", "E39", "E40", "E41", "E42", "E43", "E44", "E45", "E46"]
counts = (units.groupby(["unit", "nation_guess", "level", "episode"]).size()
               .reset_index(name="mentions"))
total = counts.groupby("unit")["mentions"].sum().sort_values(ascending=False)
print("\nMost-mentioned units:")
print(total.head(15))

# Keep corps and armies named at least 4 times, so the chart stays readable
BIG = counts[counts["level"].isin(["army", "corps"]) &
             counts["unit"].map(total).ge(4)].copy()
BIG["hover"] = (BIG["unit"] + " (" + BIG["nation_guess"] + ")"
                + "<br>Episode " + BIG["episode"]
                + "<br>Mentions: " + BIG["mentions"].astype(str)).map(wrap_hover)

# (the TIK-mention bubble chart was removed: units are now drawn as geolocated symbols on the map, see unit_positions)

# One unit's mentions with the original sentence, for checking
def mentions_of(name):
    sub = units[units["unit"] == name]
    print(sub[["mention_id", "episode", "timestamp", "context"]].to_string(index=False))

mentions_of("57th Panzer Corps")

# ----------------------------------------------------------------------
# 19b. CONTROL POINTS: WHO CERTAINLY HELD WHAT, BY DATE (not a front line)
# ----------------------------------------------------------------------
cp = read_table("control_points", parse_dates=["date_start", "date_end"])
cp_map = cp[cp["on_map"] == "yes"].copy()        # only rows with coordinates
print("\nControl points:", len(cp), "| on the map:", len(cp_map))
print("Not plottable yet (no coordinates):", sorted(set(cp[cp["on_map"] != "yes"]["place_name"])))

# colour by who held the place AFTER the event
CP_COLOURS = {"Soviet": PAL["Soviet"], "Axis": PAL["German"], "Axis (abandoned)": "#A9ADB1", "unstated": "#C9A227"}

def control_trace(day):
    # for each place, take the latest event whose start date is on or before this day
    known = cp_map[cp_map["date_start"] <= day].sort_values("date_start")
    latest = known.groupby("place_id").tail(1)
    if len(latest) == 0:
        return go.Scattergeo(lat=[], lon=[], mode="markers", name="Control Points", showlegend=False)
    hover = [wrap_hover("%s<br>%s (%s to %s)<br>%s<br>%s<br>Confidence: %s" % (
        r["place_name"], cap(r["event"]), r["date_start"].date(), r["date_end"].date(),
        cap(r["statement"]), r["evidence_ref"], cap(r["confidence"]))) for _, r in latest.iterrows()]
    return go.Scattergeo(
        lat=latest["lat"], lon=latest["lon"], mode="markers",
        marker=dict(size=7, symbol="circle", opacity=0.7, color=[CP_COLOURS.get(c, "black") for c in latest["controller_after"]]),
        text=hover, hoverinfo="text", name="Control Points (Latest Event per Place)", showlegend=False)

# ----------------------------------------------------------------------
# 22. THE MERGED MAP AND CHART PAGE
#     ONE map (date slider) coloured by who held the land, with the charts under it and a date marker that moves with the slider.
# ----------------------------------------------------------------------
from plotly.subplots import make_subplots

# ---- 22a. Land grid: every land cell is classified German-held or Soviet-held for each date ----
def _pip(lat, lon, poly):
    """Point-in-polygon for many points at once (ray casting). poly = array of (lat, lon)."""
    inside = np.zeros(len(lat), dtype=bool)
    j = len(poly) - 1
    for i in range(len(poly)):
        yi, xi, yj, xj = poly[i, 0], poly[i, 1], poly[j, 0], poly[j, 1]
        crosses = ((yi > lat) != (yj > lat)) & (lon < (xj - xi) * (lat - yi) / (yj - yi + 1e-12) + xi)
        inside ^= crosses
        j = i
    return inside

# ---- The coastline: real, from Natural Earth (public domain, source W05), cut to the map window and stored in the coast_sea sheet.
#      The sea is painted over the red and grey land fill, so the colours stop exactly at the coast (they used to bleed onto the sea).
coast = read_table("coast_sea")
def _rings(prefix):
    return {k: g.sort_values("vertex_order")[["lat", "lon"]].to_numpy(dtype=float) for k, g in coast.groupby("feature_id") if k.startswith(prefix)}
WATER = list(_rings("water_").values()) + list(_rings("caspian_water").values())      # sea areas inside the window, closed along the window edge
SHORES = list(_rings("coast_").values()) + list(_rings("caspian_coast").values())     # the shore lines only
COAST_WIN = (42.2, 56.0, 29.0, 55.0)           # lat0, lat1, lon0, lon1 of the window that carries the red/grey fill and the sea
_LR = {}
def on_land(lats, lons):
    """True where a point is on land (real coastline; a 5 km raster is built the first time it is needed). Outside the window: assumed land."""
    if "r" not in _LR:
        la = np.arange(COAST_WIN[0], COAST_WIN[1], 0.05); lo = np.arange(COAST_WIN[2], COAST_WIN[3], 0.05)
        LA, LO = np.meshgrid(la, lo, indexing="ij")
        wet = np.zeros(LA.size, dtype=bool)
        for ring in WATER:
            wet |= _pip(LA.ravel(), LO.ravel(), ring)
        _LR["r"] = (~wet.reshape(LA.shape), la[0], lo[0])
    r, la0, lo0 = _LR["r"]
    i = np.clip(np.round((np.asarray(lats, dtype=float) - la0) / 0.05).astype(int), 0, r.shape[0] - 1)
    j = np.clip(np.round((np.asarray(lons, dtype=float) - lo0) / 0.05).astype(int), 0, r.shape[1] - 1)
    return r[i, j]

def _densify(pts, step=0.5):
    """Add points along long straight edges (map polygons use great-circle edges, so long edges would bow)."""
    out = []
    for a_, b_ in zip(pts, np.vstack([pts[1:], pts[:1]])):
        n = max(int(np.ceil(np.hypot(*(b_ - a_)) / step)), 1)
        out += [a_ + (b_ - a_) * k / n for k in range(n)]
    return np.array(out)

def _geo_ring(pts, clockwise=True):
    """GeoJSON ring [lon, lat], closed. Plotly's vector map reads clockwise outer rings as the polygon itself and counter-clockwise ones as 'everything else'."""
    xy = [[round(float(lo), 4), round(float(la), 4)] for la, lo in pts]
    if xy[0] != xy[-1]:
        xy.append(xy[0])
    area = 0.5 * sum(xy[i][0] * xy[i + 1][1] - xy[i + 1][0] * xy[i][1] for i in range(len(xy) - 1))
    if (area < 0) != clockwise:
        xy.reverse()
    return xy

# Front lines (Hayward Map 7). The German-held side is WEST/SOUTH of each line; the line is closed over the sea and the west edge.
hm_all = read_table("hayward_maps")
# Vertices whose status starts with "EXCLUDED" stay in the workbook for the record but are left off the map
# (the 16 Dec line's stretch into the pocket, which drew a German-held corridor that did not exist).
hm_excluded = hm_all["status"].astype(str).str.startswith("EXCLUDED")
hm7 = hm_all[(hm_all["map_page"] == 277) & ~hm_excluded]
print("Front-line vertices excluded from the map: %d" % int((hm_excluded & (hm_all["map_page"] == 277)).sum()))
def front_line(*feature_ids):
    parts = [hm7[hm7["feature_id"] == f].sort_values("vertex_order")[["lat", "lon"]].to_numpy(dtype=float) for f in feature_ids]
    return np.vstack(parts)

F_DEC16 = "front_1942-12-16_full_Voronezh_to_Stalingrad_to_Novorossiisk"
FRONTS = [  # (first day it applies, label, polygon line)
    ("1942-11-19", "16 Dec 1942 line (no earlier dated line yet)", front_line(F_DEC16)),
    ("1942-12-16", "16 Dec 1942 line (next dated line is 19 Jan)", front_line(F_DEC16)),
    ("1943-01-19", "19 Jan 1943 line", front_line("front_1943-01-19_ASSUMED_north_extension", "front_1943-01-19_traced")),
    ("1943-02-01", "1 Feb 1943 line", front_line("front_1943-02-01_ASSUMED_north_extension", "front_1943-02-01_traced")),
]
W_LAT0, W_LAT1, W_LON0, W_LON1 = COAST_WIN
ZONE_LON0 = 30.5       # west edge of the red/grey fill: east of Moldova and Romania, so the fill never covers another country
def _close(line):
    """The German-held side of a front line (west of it), closed inside the map window; the sea is painted over later."""
    return np.vstack([line, [W_LAT0, line[-1, 1]], [W_LAT0, ZONE_LON0], [W_LAT1, ZONE_LON0], [W_LAT1, line[0, 1]]])
def _close_soviet(line):
    """The Soviet-held side of a front line (east of it), closed inside the map window."""
    return np.vstack([line, [W_LAT0, line[-1, 1]], [W_LAT0, W_LON1], [W_LAT1, W_LON1], [W_LAT1, line[0, 1]]])
front_starts = [pd.Timestamp(f[0]) for f in FRONTS]

# Estimated pocket outlines (sheet pocket_estimates): drawn as German-held and outlined
pk = read_table("pocket_estimates")
POCKETS = {}
for pid, g in pk.groupby("pocket_id", sort=False):
    g = g.sort_values("vertex_order")
    POCKETS[pid] = dict(d0=pd.Timestamp(g["date_from"].iloc[0]), d1=pd.Timestamp(g["date_to"].iloc[0]),
                        pts=g[["lat", "lon"]].to_numpy(dtype=float), name=g["description"].iloc[0], basis=g["basis"].iloc[0], conf=g["confidence"].iloc[0])
def active_pockets(d):
    return [p for p in POCKETS.values() if p["d0"] <= d <= p["d1"]]

def front_index(d):
    k = 0
    for i, s in enumerate(front_starts):
        if s <= d:
            k = i
    return k

def zone_note(d):
    note = "Front: " + FRONTS[front_index(d)][1]
    if active_pockets(d):
        note += "; pocket outline traced or estimated, see hover"
    return note

# Colours (approximations of Hearts of Iron 4 map colours; see the palette sheet)
COUNTRY_OP = 0.65        # opacity of the country colours
LAND = "#f1eee6"
def _blend(hex_, op=COUNTRY_OP, base=LAND):
    """The colour you see when hex_ is drawn at opacity op over the plain land colour."""
    a = [int(hex_[i:i + 2], 16) for i in (1, 3, 5)]; b = [int(base[i:i + 2], 16) for i in (1, 3, 5)]
    return "#%02x%02x%02x" % tuple(int(round(op * x + (1 - op) * y)) for x, y in zip(a, b))
_cs0 = read_table("country_status").set_index("iso3")
# The red/grey fill is OPAQUE and uses exactly the colour the country layer shows for Russia (Soviet) and Ukraine (German-occupied),
# so it blends into the country fill at the edges of the map window (no visible box when you zoom out).
RED, GREY = _blend(_cs0.loc["RUS", "colour_hex"]), _blend(_cs0.loc["UKR", "colour_hex"])
def zone_state(d):
    return (front_index(d), tuple(k for k, p in POCKETS.items() if p["d0"] <= d <= p["d1"]))
def _zid(state, kind):
    return "%s_%d_%s" % (kind, state[0], "-".join(state[1]) or "none")
ZONE_STATES = sorted({zone_state(d) for d in days})

def _feature(fid, polys):
    return {"type": "Feature", "id": fid, "geometry": {"type": "MultiPolygon", "coordinates": polys}}

def _zone_geojson():
    """One shape per state of the front: Soviet red (east of the line), German grey (west of the line plus the pockets), and a cut-out of the pockets
    in the plain land colour (so the red does not show through where a pocket lies east of the front line). Everything stays inside the map window."""
    feats = []
    for fi in sorted({st[0] for st in ZONE_STATES}):
        feats.append(_feature("sov_%d" % fi, [[_geo_ring(_densify(_close_soviet(FRONTS[fi][2]), 0.5), True)]]))
    for st in ZONE_STATES:
        ger = [[_geo_ring(_densify(_close(FRONTS[st[0]][2]), 0.5), True)]] + [[_geo_ring(POCKETS[k]["pts"], True)] for k in st[1]]
        feats.append(_feature(_zid(st, "ger"), ger))
        if st[1]:
            feats.append(_feature(_zid(st, "cut"), [[_geo_ring(POCKETS[k]["pts"], True)] for k in st[1]]))
    return {"type": "FeatureCollection", "features": feats}
ZONE_GEOJSON = _zone_geojson()

def _choro(locs, colour, opacity, geojson=None, line=0):
    kw = dict(locations=locs, z=[1] * len(locs), zmin=0, zmax=1, colorscale=[[0, colour], [1, colour]], showscale=False,
              marker_opacity=opacity, marker_line_width=line, hoverinfo="skip", showlegend=False)
    if geojson is not None:
        kw["geojson"] = geojson
    return go.Choropleth(**kw)

def zone_traces(d, first=False):
    """Three fixed-colour layers (so the colours cannot swap): Soviet-held land in red, a cut-out of the pockets in the plain land colour, and German-held land in grey.
    The shapes are real polygons (not blocks) and the sea is painted over them afterwards, so nothing bleeds onto the water."""
    st = zone_state(d)
    gj = ZONE_GEOJSON if first else None
    return [_choro(["sov_%d" % st[0]], RED, 1.0, gj),
            _choro([_zid(st, "cut")] if st[1] else [], GREY, 1.0, gj),      # pockets, drawn as German-held over the Soviet fill
            _choro([_zid(st, "ger")], GREY, 1.0, gj)]

SEA = "#cfe0ee"
def sea_traces():
    """The sea, painted over the land fill (opaque), plus the coast line drawn on top."""
    gj = {"type": "FeatureCollection", "features": [_feature("sea", [[_geo_ring(_densify(r_, 1.0), True)] for r_ in WATER])]}
    lat, lon = [], []
    for ring in SHORES:
        lat += list(ring[:, 0]) + [None]; lon += list(ring[:, 1]) + [None]
    return [go.Choropleth(locations=["sea"], z=[1], zmin=0, zmax=1, geojson=gj, colorscale=[[0, SEA], [1, SEA]], showscale=False,
                          marker_opacity=1.0, marker_line_width=0, hoverinfo="skip", showlegend=False, name="Sea (Natural Earth Coastline)"),
            go.Scattergeo(lat=lat, lon=lon, mode="lines", line=dict(width=1, color="#556b86"), hoverinfo="skip", showlegend=False, name="Coast (Natural Earth)")]

# ---- Country colours (outside the traced front): who controlled each country, Nov 1942 - Feb 1943 (approximate, modern borders; country_status sheet) ----
cstat = read_table("country_status")
def country_traces():
    """ONE trace for all countries (was about 40): z is the index of each country's colour in a stepped colour scale. One trace is much faster to redraw on every slider step."""
    cols = list(dict.fromkeys(cstat["colour_hex"]))
    idx = {c: i for i, c in enumerate(cols)}
    n = max(len(cols) - 1, 1)
    scale = []
    for i, c in enumerate(cols):
        scale += [[i / n, c]] if len(cols) > 1 else [[0, c], [1, c]]
    hov = [wrap_hover("<b>%s</b><br>Status, Nov 1942 to Feb 1943: %s (approximate, modern borders)<br>Colour rule: %s%s. Source: W06 (Colours of Iron chart)%s%s" % (
        nm, st, rule, (" (" + par + ")") if par else "", "" if rule in ("own", "colony", "occupied") else "; not in the chart screenshots, fallback colour",
        ("<br>" + note) if note else "")) for nm, st, rule, par, note in zip(cstat["name"], cstat["status_1942"], cstat["colour_rule"],
                                                                         cstat["parent_or_occupier"].fillna(""), cstat["colour_note"].fillna(""))]
    return [go.Choropleth(locations=cstat["iso3"].tolist(), locationmode="ISO-3", z=[idx[c] for c in cstat["colour_hex"]], zmin=0, zmax=n,
                          colorscale=scale, showscale=False, marker_opacity=COUNTRY_OP, marker_line_color="#8a8f95", marker_line_width=0.4,
                          showlegend=False, name="Country Colours (Colours of Iron Chart)", hovertext=hov, hoverinfo="text")]

RING_RED = "#7a0f0f"      # Soviet encirclement ring: darker than the Soviet-held fill so it reads as a line, not as land
def pocket_traces(d):
    """The pocket, drawn so it reads as a pocket at any zoom: a thick dark-red Soviet encirclement ring along the pocket edge,
    the German-held pocket boundary in black on top of it, and a label. Always three traces (empty before 23 Nov), so every frame matches."""
    lats, lons, hov = [], [], []
    pockets = active_pockets(d)
    for p in pockets:
        pts = np.vstack([p["pts"], p["pts"][:1]])
        text = wrap_hover("<b>Sixth Army Pocket: German-Held, Surrounded By Soviet Forces</b><br>%s<br>Basis: %s<br>Confidence: %s"
                          % (cap(p["name"], 90), cap(p["basis"], 400), cap(p["conf"], 200)))
        lats += list(pts[:, 0]) + [None]; lons += list(pts[:, 1]) + [None]; hov += [text] * len(pts) + [None]
    ring = go.Scattergeo(lat=lats, lon=lons, mode="lines", line=dict(width=7, color=RING_RED), hoverinfo="skip",
                         name="Soviet Encirclement Ring (Along The Pocket Edge)", legendgroup="ring", showlegend=True)
    edge = go.Scattergeo(lat=lats, lon=lons, mode="lines", line=dict(width=2.5, color="#111111"), hovertext=hov, hoverinfo="text",
                         name="Sixth Army Pocket Boundary (German-Held; Traced, See Hover)", legendgroup="edge", showlegend=True)
    if pockets:
        big = max(pockets, key=lambda p: len(p["pts"]))
        lab_lat, lab_lon = [float(big["pts"][:, 0].max()) + 0.07], [float(big["pts"][:, 1].mean())]
        lab = ["<b>Sixth Army Pocket</b><br>Encircled 23 Nov 1942"]
    else:
        lab_lat, lab_lon, lab = [], [], []
    label = go.Scattergeo(lat=lab_lat, lon=lab_lon, mode="text", text=lab, textfont=dict(size=13, color="#111111"),
                          textposition="top center", hoverinfo="skip", showlegend=False, name="Pocket Label")
    return [ring, edge, label]


# ---- 22a2. UNIT SYMBOLS: NATO-style boxes drawn in map coordinates, so they sit on the map like a battle map ----
UNITS = read_table("unit_positions", parse_dates=["date_from", "date_to"])
UNIT_SIZE = {"army group": (0.42, 0.22), "front": (0.42, 0.22), "army": (0.36, 0.19), "corps": (0.16, 0.09), "division": (0.10, 0.055), "brigade": (0.07, 0.04)}
# (UNIT_SIZE is no longer used for drawing: boxes are now fixed-size screen markers, see SIZE_PX)
ECHELON_MARK = {"army group": "XXXXX", "front": "XXXXX", "army": "XXXX", "corps": "XXX", "division": "XX", "brigade": "X", "regiment": "III"}
UNIT_NATIONS = ["German", "Romanian", "Italian", "Hungarian", "Soviet"]

def _box(lat, lon, ech):
    w, h = UNIT_SIZE[ech][0] / 2, UNIT_SIZE[ech][1] / 2
    return [(lat - h, lon - w), (lat - h, lon + w), (lat + h, lon + w), (lat + h, lon - w), (lat - h, lon - w)]

def _glyph(sym, lat, lon, ech):
    """Line segments of the NATO unit-type symbol inside the box (each segment is a list of (lat, lon))."""
    w, h = UNIT_SIZE[ech][0] / 2, UNIT_SIZE[ech][1] / 2
    X = [[(lat - h, lon - w), (lat + h, lon + w)], [(lat - h, lon + w), (lat + h, lon - w)]]
    if sym == "infantry":
        return X
    if sym == "motorized":
        return X + [[(lat - h, lon), (lat + h, lon)]]
    if sym == "cavalry":
        return [X[0]]
    if sym == "jaeger":                  # light infantry: approximated as the infantry X plus a base line
        return X + [[(lat - h * 0.55, lon - w), (lat - h * 0.55, lon + w)]]
    if sym == "armor":
        t = np.linspace(0, 2 * np.pi, 25)
        return [[(lat + 0.62 * h * np.sin(a), lon + 0.82 * w * np.cos(a)) for a in t]]
    return []

# ---- Side check: no Axis unit on Soviet-held land and no Soviet unit on German-held land (exact polygons, not the grid) ----
def german_held(lats, lons, d):
    """True where a point is German-held on day d: west/south of that day's front line, or inside an active pocket outline."""
    lats, lons = np.asarray(lats, dtype=float), np.asarray(lons, dtype=float)
    g = _pip(lats, lons, _close(FRONTS[front_index(d)][2]))
    for pk_ in active_pockets(d):
        g = g | _pip(lats, lons, pk_["pts"])
    return g

def _days_of(r):
    ds = list(pd.date_range(r["date_from"], r["date_to"], freq="3D")) + [r["date_to"]]
    return ds

def _ok_on_side(lats, lons, wants_german, days_):
    ok = np.ones(len(lats), dtype=bool)
    for d in days_:
        ok &= (german_held(lats, lons, d) == wants_german)
    return ok & on_land(lats, lons)

def put_units_on_own_side(units_):
    """Rule: no Axis unit on Soviet-held land and no Soviet unit on German-held land, on any day it is shown.
    - Units read from the German pocket map (source W03) keep their position; they are shown only on the days when that position
      lies inside the traced pocket (the outline shrinks from 9 Jan to 31 Jan), so a unit can drop off the map when the pocket shrinks past it.
    - All other units (Hayward Map 7 boxes, Military History Now boxes) are moved to the nearest land point on their own side of the front,
      keeping a margin from the line. The drawn position stays in orig_lat/orig_lon; moved_km says how far it moved."""
    rows = []
    for _, r in units_.iterrows():
        r = r.copy()
        had_orig = "orig_lat" in r.index and pd.notna(r["orig_lat"])      # rows already processed (saved in the workbook) keep their original position
        prior_km = float(r["moved_km"]) if "moved_km" in r.index and pd.notna(r["moved_km"]) else 0.0
        prior_note = r["window_note"] if "window_note" in r.index and isinstance(r["window_note"], str) else ""
        if not had_orig:
            r["orig_lat"], r["orig_lon"] = r["lat"], r["lon"]
        r["moved_km"], r["window_note"] = prior_km, prior_note
        wants_german = r["nation"] != "Soviet"
        if r["source_id"] == "W03":
            days_all = list(pd.date_range(r["date_from"], r["date_to"]))
            valid = [bool(german_held([r["lat"]], [r["lon"]], d)[0]) == wants_german for d in days_all]
            if not any(valid):          # traced position falls just outside the traced outline: nudge it (at most about 17 km) to where it is inside on the most days
                la, lo = np.meshgrid(np.arange(r["lat"] - 0.15, r["lat"] + 0.151, 0.01), np.arange(r["lon"] - 0.25, r["lon"] + 0.251, 0.015), indexing="ij")
                la, lo = la.ravel(), lo.ravel()
                score = sum((german_held(la, lo, d) == wants_german).astype(int) for d in days_all[::2])
                km = np.hypot((la - r["lat"]) * 111.0, (lo - r["lon"]) * 111.0 * np.cos(np.radians(r["lat"])))
                if score.max() > 0:
                    cand = np.where(score == score.max())[0]
                    k = cand[np.argmin(km[cand])]
                    r["lat"], r["lon"], r["moved_km"] = round(float(la[k]), 4), round(float(lo[k]), 4), round(float(km[k]) + (prior_km if had_orig else 0.0), 0)
                    valid = [bool(german_held([r["lat"]], [r["lon"]], d)[0]) == wants_german for d in days_all]
            run = []
            for d, v in zip(days_all + [None], valid + [False]):
                if v:
                    run.append(d)
                elif run:
                    rr = r.copy(); rr["date_from"], rr["date_to"] = run[0], run[-1]
                    if (run[0], run[-1]) != (r["date_from"], r["date_to"]):
                        rr["window_note"] = "Shown only while this position lies inside the traced pocket (the outline shrinks)"
                    elif prior_note:
                        rr["window_note"] = prior_note
                    rows.append(rr); run = []
            if not any(valid):
                print("  No day inside the pocket for", r["unit_name"], "- dropped")
            continue
        days_ = _days_of(r)
        if not _ok_on_side(np.array([r["lat"]]), np.array([r["lon"]]), wants_german, days_)[0]:
            la, lo = np.meshgrid(np.arange(r["lat"] - 4, r["lat"] + 4, 0.04), np.arange(r["lon"] - 6, r["lon"] + 6, 0.06), indexing="ij")
            la, lo = la.ravel(), lo.ravel()
            for mla, mlo in ((0.15, 0.25), (0.07, 0.12), (0.0, 0.0)):       # margin from the line, relaxed only if nothing fits
                ok = _ok_on_side(la, lo, wants_german, days_)
                for dla, dlo in ((mla, 0), (-mla, 0), (0, mlo), (0, -mlo)):
                    if mla > 0:
                        ok &= _ok_on_side(la + dla, lo + dlo, wants_german, days_)
                if ok.any():
                    break
            if ok.any():
                km = np.hypot((la - r["lat"]) * 111.0, (lo - r["lon"]) * 111.0 * np.cos(np.radians(r["lat"])))
                k = np.where(ok)[0][np.argmin(km[ok])]
                r["lat"], r["lon"], r["moved_km"] = round(float(la[k]), 4), round(float(lo[k]), 4), round(float(km[k]) + (prior_km if had_orig else 0.0), 0)
            else:
                print("  Could not find a valid spot for", r["unit_name"])
        rows.append(r)
    out = pd.DataFrame(rows).reset_index(drop=True)
    return out

UNITS = put_units_on_own_side(UNITS)
_mv = UNITS[UNITS["moved_km"] > 0]
print("\nUnits moved to their own side of the front: %d of %d rows" % (len(_mv), len(UNITS)))
for _, r in _mv.iterrows():
    print("  %-30s %-9s moved %4.0f km  (drawn at %.2f, %.2f)" % (r["unit_name"], r["nation"], r["moved_km"], r["orig_lat"], r["orig_lon"]))
print("Pocket units shown for part of their window only: %d rows" % int((UNITS["window_note"] != "").sum()))

def units_on(d):
    return UNITS[(UNITS["date_from"] <= d) & (UNITS["date_to"] >= d)]

SIZE_PX = {"army group": 15, "front": 15, "army": 14, "corps": 11, "division": 9, "brigade": 8}   # box size on screen, in pixels, at every zoom

def unit_traces(d):
    """Twelve traces, always in the same order: five national box layers (each with number and hover), five symbol layers, echelon marks.
    Every unit gets a box that keeps the same screen size when you zoom; bigger boxes are bigger formations."""
    act = units_on(d)
    act = act.assign(px=act["echelon"].map(SIZE_PX).astype(float))
    out = []
    for nation in UNIT_NATIONS:
        g = act[act["nation"] == nation]
        hov = [wrap_hover("<b>%s</b> (%s, %s)<br>Shown %s to %s<br>Position: %s%s<br>Source: %s (%s)<br>Confidence: %s" % (
            r["unit_name"], r["nation"], r["echelon"], r["date_from"].strftime("%d %b %Y"), r["date_to"].strftime("%d %b %Y"),
            cap(r["position_basis"], 60),
            (("<br>Moved %.0f km from the drawn position (%.2f N, %.2f E) to keep it on its own side of the mapped front" % (r["moved_km"], r["orig_lat"], r["orig_lon"])) if r["moved_km"] > 0 else "")
            + (("<br>" + r["window_note"]) if r["window_note"] else ""),
            r["source_id"], r["source_ref"], cap(r["confidence"], 60))) for _, r in g.iterrows()]
        out.append(go.Scattergeo(lat=g["lat"], lon=g["lon"], mode="markers+text", text=g["label"].astype(str), textposition="bottom center",
                                 textfont=dict(size=8, color="#555555"), hovertext=hov, hoverinfo="text",
                                 marker=dict(symbol="square", size=g["px"].tolist(), color=PAL[nation], opacity=1, line=dict(width=1.2, color=("#f5f5f5" if sum(int(PAL[nation][i:i+2],16) for i in (1,3,5)) < 330 else "#222222"))),
                                 name="Units: " + nation, legendgroup="units_" + nation, showlegend=False))      # colours are the nation colours from the palette sheet; no legend entry
    # unit-type marks drawn over the boxes (infantry X; motorized X + vertical bar; armour ellipse; cavalry slash; Jaeger X + horizontal bar)
    def overlay(symbols, sym_name, scale=1.0):
        g = act[act["symbol"].isin(symbols)]
        return go.Scattergeo(lat=g["lat"], lon=g["lon"], mode="markers", hoverinfo="skip", showlegend=False,
                             marker=dict(symbol=sym_name, size=(g["px"] * scale).tolist(), color="#ffffff", opacity=1, line=dict(width=1.2, color="#ffffff")))
    out.append(overlay(["infantry", "motorized", "jaeger"], "x-thin"))
    out.append(overlay(["motorized"], "line-ns"))
    out.append(overlay(["jaeger"], "line-ew"))
    out.append(overlay(["armor"], "circle-open", 0.8))
    out.append(overlay(["cavalry"], "line-ne"))
    out.append(go.Scattergeo(lat=act["lat"], lon=act["lon"], mode="markers+text", text=act["echelon"].map(ECHELON_MARK), textposition="top center",
                             textfont=dict(size=7, color="#777777"), hoverinfo="skip", showlegend=False,
                             marker=dict(size=act["px"].tolist(), opacity=0)))
    return out

# ---- 22b. Static map layers ----
def static_map_traces(kind="airlift"):
    """kind="airlift": flight paths, bases, places; kind="units": fronts and town names. Both get the fronts."""
    out = sea_traces()
    # Hayward fronts and airlift paths
    styles = {"front_1942-12-16": ("Main Front: German-Held West, Soviet-Held East (Hayward Map 7)", "#222222", 3),
              "front_1943-01-19_traced": ("Hayward: Front 19 Jan 1943 (Traced, Low Confidence)", "#1F3A93", 1.5),
              "front_1943-02-01_traced": ("Hayward: Front 1 Feb 1943 (Traced, Low Confidence)", "#8B5A2B", 1.5),
              "ASSUMED": ("Assumed Continuation to Map Edge (Not Drawn by Hayward)", "#999999", 1),
              "airlift_path": ("Hayward: Airlift Flight Paths (Source Map, Dashed)", "#333333", 2)}
    shown = set()
    for nm_, col_ in (("German-Held (Grey)", GREY), ("Soviet-Held (Red)", RED)):
        out.append(go.Scattergeo(lat=[None], lon=[None], mode="markers", marker=dict(symbol="square", size=14, color=col_, line=dict(color="#333333", width=1)),
                                 name=nm_, showlegend=True, hoverinfo="skip"))
    for fid, g in hm7[hm7["geometry"] == "LineString"].sort_values(["feature_id", "vertex_order"]).groupby("feature_id", sort=False):
        key = next((k for k in styles if k in fid), None)
        if key is None:
            continue
        name, colour, width = styles[key]
        if kind == "airlift" and key not in ("front_1942-12-16", "airlift_path"):
            continue                           # airlift map: only the 16 Dec front as context
        if kind == "units" and key == "airlift_path":
            continue                           # units map: no flight paths
        f0 = g.iloc[0]
        hov = wrap_hover("<b>%s</b><br>Hayward 1998, Map 7, p. 277 (S02)<br>Digitised by eye; confidence: %s<br>Map fit error about %s km (schematic map)"
                         % (tc(fid), cap(f0["confidence"]), f0["georef_error"]))
        out.append(go.Scattergeo(lat=g["lat"], lon=g["lon"], mode="lines", line=dict(width=width, color=colour, dash="dash" if key == "airlift_path" else "solid"), name=name,
                                 legendgroup=name, showlegend=(key in ("front_1942-12-16", "airlift_path") and name not in shown), hovertext=hov, hoverinfo="text"))
        shown.add(name)
    # (Hayward's airlift-base discs are not drawn: they sit exactly on the airfields shown above and only hid them; their hover text is in the places sheet)
    # Other places with coordinates but no dates
    undated = on_map[~on_map.index.isin(dated.index)]
    if kind == "units":
        undated = undated.iloc[0:0]
    out.append(go.Scattergeo(lat=undated["lat"], lon=undated["lon"], mode="markers", marker=dict(size=8, color="#444444"),
        hovertext=undated["hover"], hoverinfo="text", name="Other Places (No Dates)", showlegend=False))
    # English place names
    tl = read_table("town_labels")
    if kind == "airlift":
        shown_names = {n.lower()[:6] for n in dated["name_en"]}
        tl = tl[~tl["name_en"].str.lower().str[:6].isin(shown_names)]
    out.append(go.Scattergeo(lat=tl["lat"], lon=tl["lon"], mode="text", text=tl["name_en"], textfont=dict(size=9, color="#777777"),
        hoverinfo="skip", name="Place Names (English, Hayward's Spellings)", showlegend=False))
    return out

# ---- 22c. Chart panels ----
DEMAND_ROWS = []
for var, label in {"required_minimum": "Bare Minimum", "required_goering_promise": "Goering's Promise",
                   "required_paulus": "Paulus's Request", "required_full_supply_range": "Full Supply (Isaev)"}.items():
    cands = master[master["variable"] == var]
    r = cands.assign(_p=cands["source_id"].map(source_priority)).sort_values("_p", kind="stable").iloc[0]
    amount = "%.0f" % r["value_low"] if r["value_low"] == r["value_high"] else "%.0f-%.0f" % (r["value_low"], r["value_high"])
    DEMAND_ROWS.append((r["value_low"], r["value_high"], "%s t/day: %s [%s %s]" % (amount, label, r["source_id"], r["page_ref"])))

X_RANGE = ["1942-11-15", "1943-02-05"]
Y_TONS = float(max([df["tons_high"].max(), df["cap_optimistic"].max()] + [d[1] for d in DEMAND_ROWS])) * 1.08
Y_UTIL = float(np.nanmax([df["util_high"].max() * 100, 110])) * 1.05
Y_BREAD = float(bread["value_high"].max()) * 1.1

def add_chart_panels(fig, r0):
    """Static chart traces on rows r0..r0+3 of fig; returns the traces that carry the legend2 legend."""
    L = dict(legend="legend2")
    def add(t, row, **kw):
        t.update(**L)
        fig.add_trace(t, row=row, col=1)
    add(go.Scatter(x=df["date"], y=df["tons_high"], mode="lines+markers", name="Delivered (High Estimate)", text=df["hover"], hoverinfo="text"), r0)
    add(go.Scatter(x=df["date"], y=df["tons_low"], mode="lines+markers", name="Delivered (Low Estimate)", text=df["hover"], hoverinfo="text"), r0)
    add(go.Scatter(x=df["date"], y=df["cap_pessimistic"], mode="lines", line=dict(width=0), showlegend=False, hoverinfo="skip"), r0)
    add(go.Scatter(x=df["date"], y=df["cap_optimistic"], mode="lines", line=dict(width=0), fill="tonexty",
                   name="Capacity Range (Pessimistic to Optimistic)", hoverinfo="skip"), r0)
    add(go.Scatter(x=df["date"], y=df["cap_central"], mode="lines", line=dict(dash="dot"), name="Capacity, Central Scenario",
                   text=["Central capacity %.0f t (fleet x S x Z x X)" % v if pd.notna(v) else "" for v in df["cap_central"]], hoverinfo="text"), r0)
    for lo, hi, text in DEMAND_ROWS:
        if lo == hi:
            fig.add_hline(y=lo, line_dash="dash", annotation_text=text, annotation_position="top left" if lo >= 600 else "bottom left", annotation_font_size=10, row=r0, col=1)
        else:
            fig.add_hrect(y0=lo, y1=hi, fillcolor="red", opacity=0.08, line_width=0, annotation_text=text, annotation_position="top left", annotation_font_size=10, row=r0, col=1)
    fig.add_vrect(x0="1942-12-16", x1="1943-01-10", fillcolor="grey", opacity=0.15, line_width=0,
                  annotation_text="Sparse Daily Data (Hayward Only, 24-31 Dec)", annotation_position="inside bottom", annotation_font_size=10, row=r0, col=1)
    add(go.Scatter(x=df["date"], y=df["util_high"] * 100, mode="lines+markers", name="Utilization (High Estimate)", text=df["hover"], hoverinfo="text"), r0 + 1)
    add(go.Scatter(x=df["date"], y=df["util_low"] * 100, mode="lines+markers", name="Utilization (Low Estimate)", text=df["hover"], hoverinfo="text"), r0 + 1)
    fig.add_hline(y=100, line_dash="dash", annotation_text="100% of Central Capacity", annotation_position="top left", row=r0 + 1, col=1)
    add(go.Scatter(x=bread["date_start"], y=bread["value_high"], mode="lines+markers", name="Bread Ration (Grams per Man per Day)",
                   text=bread["hover"], hoverinfo="text"), r0 + 2)
    add(go.Bar(x=ammo["label"], y=ammo["value_high"], text=ammo["hover"], hoverinfo="text",
               name="Ammunition on Hand (% of Need, Upper End of Range)",
               error_y=dict(type="data", symmetric=False, array=[0] * len(ammo), arrayminus=(ammo["value_high"] - ammo["value_low"]).tolist())), r0 + 3)
    fig.add_hline(y=100, line_dash="dash", annotation_text="100% of Need", annotation_position="top left", row=r0 + 3, col=1)
    for k, (title, rng) in enumerate([("Tons per Day", [0, Y_TONS]), ("% of Capacity", [0, Y_UTIL]),
                                      ("Grams per Man per Day", [0, Y_BREAD]), ("% of Need", [0, 110])]):
        fig.update_yaxes(title_text=title, range=rng, row=r0 + k, col=1)
        if k < 3:
            fig.update_xaxes(range=X_RANGE, title_text="Date" if k == 2 else None, row=r0 + k, col=1)
    fig.update_xaxes(title_text="Type of Ammunition", row=r0 + 3, col=1)

def marker_traces(d, first=False):
    """Vertical line at the selected date on the three time charts."""
    out = []
    for k, ymax in enumerate([Y_TONS, Y_UTIL, Y_BREAD]):
        out.append(go.Scatter(x=[d, d], y=[0, ymax], mode="lines", line=dict(color="black", width=2, dash="dash"),
                              name="Selected Date" if first and k == 0 else None, showlegend=bool(first and k == 0),
                              hoverinfo="skip", legend="legend2"))
    return out

# ---- 22d. Build: ONE map (date slider) and ONE chart figure; a little script on the page moves the chart date marker with the slider ----
def dynamic_traces(d, first=False, kind="airlift"):
    if kind == "units":
        return zone_traces(d, first) + unit_traces(d) + pocket_traces(d) + [control_trace(d)]
    return zone_traces(d, first) + pocket_traces(d) + traces_for(d) + [rail_trace(d)] + route_traces(d)

START_I = next(i for i, d in enumerate(days) if active_pockets(d))   # the page opens on the first day of the pocket (23 Nov 1942), not 19 Nov
START_DAY = days[START_I]
steps = [dict(method="animate", label=d.strftime("%d %b"),
              args=[[d.strftime("%Y-%m-%d")], dict(mode="immediate", frame=dict(duration=0, redraw=True), transition=dict(duration=0))])
         for d in days]

def map_title(d):
    return day_summary(d).replace(" | Minimum Need", "<br>Minimum Need")

def units_title(d):
    n = len(units_on(d))
    return tc("%s | %d unit symbols shown | %s" % (d.strftime("%d %b %Y"), n, zone_note(d)))

def build_map(kind="airlift"):
    """kind="airlift": the airlift (routes, airfields, flight paths) with zones and fronts as context. kind="units": zones, fronts and unit symbols only."""
    fig = go.Figure()
    dyn_idx = []
    for t in country_traces():
        fig.add_trace(t)
    for t in dynamic_traces(START_DAY, first=True, kind=kind):
        dyn_idx.append(len(fig.data)); fig.add_trace(t)
    for t in static_map_traces(kind):
        fig.add_trace(t)
    ttl = map_title if kind == "airlift" else units_title
    if kind == "airlift":
        fig.frames = [go.Frame(data=dynamic_traces(d, kind=kind), traces=dyn_idx, name=d.strftime("%Y-%m-%d"), layout=go.Layout(title_text=ttl(d), annotations=[airlift_card(d)])) for d in days]
        fig.update_layout(annotations=[airlift_card(START_DAY)])
    else:
        fig.frames = [go.Frame(data=dynamic_traces(d, kind=kind), traces=dyn_idx, name=d.strftime("%Y-%m-%d"), layout=go.Layout(title_text=ttl(d))) for d in days]
    fig.update_geos(projection_type="mercator", lonaxis_range=[36.0, 47.5], lataxis_range=[44.6, 51.4], resolution=110,
                    showland=True, landcolor="#f1eee6", showocean=True, oceancolor="#cfe0ee", showlakes=True, lakecolor="#cfe0ee",
                    showrivers=True, rivercolor="#7fa8cf", riverwidth=1, showcoastlines=True, coastlinecolor="#556b86", coastlinewidth=1,
                    showcountries=False, bgcolor="white")
    fig.update_layout(dragmode="pan", uirevision="keep",   # uirevision: zoom and pan stay put when the date slider moves
        
        updatemenus=[dict(type="dropdown", direction="down", x=0.0, xanchor="left", y=1.0, yanchor="bottom", showactive=True,
            buttons=[dict(label="View: Whole Theatre", method="relayout", args=[{"geo.lonaxis.range": [36.0, 47.5], "geo.lataxis.range": [44.6, 51.4]}]),
                     dict(label="View: Stalingrad Pocket", method="relayout", args=[{"geo.lonaxis.range": [43.2, 44.9], "geo.lataxis.range": [48.35, 49.1]}]),
                     dict(label="View: Don Bend and Chir", method="relayout", args=[{"geo.lonaxis.range": [40.5, 44.9], "geo.lataxis.range": [47.2, 49.6]}])])],
        title=dict(text=ttl(START_DAY), x=0.01, xanchor="left", y=0.985, yanchor="top"),
        margin=dict(t=150, r=300, l=10, b=120), template="plotly_white", height=980,
        legend=dict(orientation="v", x=1.01, xanchor="left", y=1, yanchor="top", font=dict(size=11)),
        sliders=[dict(active=START_I, steps=steps, currentvalue=dict(prefix="Date: "), pad=dict(t=25), x=0, len=1.0, y=0, yanchor="top", xanchor="left")])
    return fig

def build_charts():
    fc = make_subplots(rows=4, cols=1, vertical_spacing=0.085, row_heights=[0.31, 0.23, 0.23, 0.23],
        subplot_titles=("Tons per Day: Delivered vs Capacity vs Need", "Utilization: Delivered as % of Central Capacity",
                        "6th Army Bread Ration", "Ammunition on Hand, % of Need (About 20 Dec 1942)"))
    add_chart_panels(fc, 1)
    first_marker = len(fc.layout.shapes)
    for k in range(3):
        ax = "" if k == 0 else str(k + 1)
        fc.add_shape(type="line", x0=START_DAY.strftime("%Y-%m-%d"), x1=START_DAY.strftime("%Y-%m-%d"), y0=0, y1=1, xref="x" + ax, yref="y" + ax + " domain",
                     line=dict(color="black", width=2, dash="dash"))
    fc.update_layout(template="plotly_white", height=1900, margin=dict(t=70, r=360, l=80, b=60),
                     legend2=dict(orientation="v", x=1.01, xanchor="left", y=1, yanchor="top"))
    return fc, first_marker

MAP_FIG = build_map("airlift")
UNITS_FIG = build_map("units")
CHART_FIG, CH_IDX = build_charts()
print("Plotly version:", __import__("plotly").__version__, "| map traces:", len(MAP_FIG.data), "| unit symbols on 5 Jan 1943:", len(units_on(pd.Timestamp("1943-01-05"))))

SYNC_JS = """
var m = document.getElementById('{plot_id}');
function moveMarker(name) {
  var c = document.getElementById('chart_div');
  if (!c || !c.data) { return; }
  var upd = {};
  for (var i = 0; i < 3; i++) { upd['shapes[' + (FIRST + i) + '].x0'] = name; upd['shapes[' + (FIRST + i) + '].x1'] = name; }
  Plotly.relayout(c, upd);
}
/* DATE LOCK: the date (and so the map) changes ONLY when you drag or click the slider under the map. */
var held = false, lastUser = 'START', lastIdx = STARTIDX, fixing = false;
function overSlider(ev) { return ev.target && ev.target.closest && ev.target.closest('.slider-container'); }
m.addEventListener('mousedown', function (ev) { if (overSlider(ev)) { held = true; } }, true);
m.addEventListener('touchstart', function (ev) { if (overSlider(ev)) { held = true; } }, true);
window.addEventListener('mouseup', function () { setTimeout(function () { held = false; }, 400); });
window.addEventListener('touchend', function () { setTimeout(function () { held = false; }, 400); });
m.on('plotly_sliderchange', function (e) {
  if (!held) { return; }
  lastUser = e.step.args[0][0]; lastIdx = e.slider.active; moveMarker(lastUser);
});
m.on('plotly_animatingframe', function (e) {
  if (held || fixing) { moveMarker(e.name); return; }
  if (e.name !== lastUser) {            // something other than the slider tried to change the date: put it back
    fixing = true;
    Plotly.animate(m, [lastUser], {mode: 'immediate', frame: {duration: 0, redraw: true}, transition: {duration: 0}})
      .then(function () { return Plotly.relayout(m, {'sliders[0].active': lastIdx}); })
      .then(function () { moveMarker(lastUser); fixing = false; }, function () { fixing = false; });
  } else { moveMarker(e.name); }
});
""".replace("FIRST", str(CH_IDX)).replace("STARTIDX", str(START_I)).replace("START", START_DAY.strftime("%Y-%m-%d"))

def dashboard_html(first_js="cdn"):
    """Page order: the airlift map (the thesis), the charts, then the separate map of units. Sliding either map's date moves the dashed line on the charts."""
    mp = polish(MAP_FIG).to_html(full_html=False, include_plotlyjs=first_js, div_id="map_div", post_script=SYNC_JS, config=dict(scrollZoom=True))
    mu = polish(UNITS_FIG).to_html(full_html=False, include_plotlyjs=False, div_id="units_div", post_script=SYNC_JS, config=dict(scrollZoom=True))
    ch = polish(CHART_FIG).to_html(full_html=False, include_plotlyjs=False, div_id="chart_div")
    return ("<h2>Map 1: The Airlift (Date Slider)</h2><p>Slide the date: line thickness = tons delivered that day, colour = share of the 300 t/day bare minimum; "
            "arrows run from the airfields outside the pocket to the pocket airfield in use. Grey and red land and the front line are context only. Use the menu above the map to jump to the pocket, scroll to zoom and drag to pan.</p>" + mp +
            "<p style='font-size:90%;color:#444'><b>Also on the map (hover for source and confidence):</b> big orange discs = Hayward's airlift bases (Map 7, p. 277); "
            "black outline = the pocket (Osprey Map 59 and a German pocket map); small dots = control points; grey names = places (Hayward's spellings).</p>"
            "<h2>Charts</h2><p>Tons delivered vs capacity vs need, utilization, bread ration and ammunition. The dashed line follows the date slider of either map.</p>" + ch +
            "<h2>Map 2: Who Held the Land, and the Units (Date Slider)</h2><p>Units are NATO-style boxes in nation colours (charcoal German, maroon Soviet, pink Hungarian, green Italian, blue Romanian; Colours of Iron chart). "
            "Axis units are always on German-held land and Soviet units on Soviet-held land; a unit whose drawn position fell on the wrong side of our traced front was moved to the nearest point on its own side "
            "(the hover box says how far). Divisions are small, so zoom in.</p>" + mu)


# ----------------------------------------------------------------------
# 23. THE PAGES
# ----------------------------------------------------------------------
NOTES = ("<p><b>How to read the map.</b> Grey = German-held, red = Soviet-held (the Colours of Iron chart colours; the fill is opaque inside the map window and matches the country colours outside it). The dividing line is Hayward's front "
         "for 16 Dec 1942, 19 Jan 1943 or 1 Feb 1943 (Map 7, p. 277); between those dates the last dated line is shown, so mid-December to mid-January is "
         "<i>not</i> a measured front. Pocket outlines for 9-31 Jan are traced from Osprey Map 59 (Kirchubel 2016); 23 Nov-8 Jan and the northern group (26 Jan-2 Feb) are traced from a German pocket map on facingstalingrad.com (source W03; position error about 4-6 km; earlier dates use the 9 Jan shape). The two maps agree on the 9 Jan outline (overlap 80%). The coast is Natural Earth 10m (public domain, W05; today's coastline). Country colours follow the Colours of Iron chart (W06): colonies take the parent's colour, occupied countries the occupier's lighter shade; countries missing from the chart screenshots use flagged fallback colours (country_status sheet).</p>"
         "<p><b>Unit symbols.</b> Boxes are NATO-style and keep the same size on screen at every zoom (a bigger box = a bigger formation): colour = nation (charcoal German, maroon Soviet, pink Hungarian, green Italian, blue Romanian; hover for the name), white cross = infantry, cross with a vertical bar = motorized, ellipse = armour, cross with a base line = Jaeger (light infantry, approximate), "
         "empty box = headquarters (army, corps, front). The X marks above the box give the size (XX division, XXX corps, XXXX army, XXXXX army group or front); the number is the unit number. "
         "Positions come from the unit_positions sheet (Hayward Map 7, a German pocket map, Military History Now Map D); each row says how the position was read. Hover for the source and confidence. "
         "Coverage is partial: more battle maps will add units.</p>"
         "<p><b>Capacity model.</b> capacity = fleet x serviceability (S) x sorties per aircraft per day (Z) x tons per sortie (X). S and X come from Hayward "
         "where the database has them; Z is an assumption. Delivery figures use Hayward first; other sources are shown as 'also reported'.</p>")
def page(body):
    return ("<html><head><meta charset='utf-8'><title>Stalingrad Airlift</title></head>"
            "<body style='font-family:sans-serif;max-width:1500px;margin:auto;padding:20px'>"
            "<h1>The Stalingrad Airlift, Nov 1942 to Feb 1943 (preliminary)</h1>" + NOTES + body + "</body></html>")
with open(os.path.join(HERE, "airlift_dashboard.html"), "w", encoding="utf-8") as f:
    f.write(page(dashboard_html("cdn")))
print("Saved airlift_dashboard.html (map with unit symbols, charts under it)")
with open(os.path.join(HERE, "airlift_all.html"), "w", encoding="utf-8") as f:
    f.write(page(dashboard_html("cdn") + "<h2>Aircraft Sent vs Serviceable Fleet (Supporting)</h2><p>Aircraft counts against the modelled fleet (a model, not data).</p>"
                 + polish(fig2).to_html(full_html=False, include_plotlyjs=False)))
print("Saved airlift_all.html")


try:
    import webbrowser
    webbrowser.open('file://' + os.path.join(HERE, 'airlift_all.html'))
except Exception:
    pass

# ----------------------------------------------------------------------
# 21. ORDER OF BATTLE (curated from the TIK episodes)
# ----------------------------------------------------------------------
orbat = read_table("orbat")
print("\nOrder of battle records:", len(orbat))
print(orbat.groupby(["nation", "level"]).size())

for nation_name in ["German", "Romanian", "Italian", "Hungarian", "Soviet"]:
    sub = orbat[orbat["nation"] == nation_name]
    print("\n" + nation_name.upper() + " FORMATIONS (" + str(len(sub)) + ")")
    for _, r in sub.iterrows():
        cmd = " (" + r["commander_named"] + ")" if pd.notna(r["commander_named"]) else ""
        print("  %-26s%s: %s [%s]" % (r["unit"], cmd, r["statement"], r["refs"]))
