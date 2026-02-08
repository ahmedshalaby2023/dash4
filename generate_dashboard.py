#!/usr/bin/env python3
"""
═══════════════════════════════════════════════════════════════
  PERFORMANCE INTELLIGENCE DASHBOARD GENERATOR
  Reads the monthly Excel data file and outputs dashboard.jsx
═══════════════════════════════════════════════════════════════

USAGE:
    python generate_dashboard.py <excel_file>

EXAMPLES:
    python generate_dashboard.py FebView05Feb26.xlsb
    python generate_dashboard.py MarView05Mar26.xlsx

REQUIREMENTS:
    pip install pandas openpyxl pyxlsb

NOTES:
    - Accepts .xlsb or .xlsx files
    - If .xlsb fails, the script auto-converts to .xlsx via LibreOffice
    - Output: dashboard.jsx in the same directory as the input file
    - The Data sheet must have these columns (prefix changes by month):
        Brand, Family, Region, City, class_code, ItemName,
        <Mon>26 Target Vol, MTD Target Vol, MTD Act Vol,
        <Mon>26 Target NSV, MTD Target NSV, MTD Act Disc,
        MTD Act Val, MTD Act NSV, Yesterday Vol, Yesterday Val,
        Jan26 Act Vol, Jan26 Act NSV, On-Hand
    - The Brand sheet row 0 must have: Report Day, W.Days, Days Gone, Month %
"""

import sys, os, json, re, subprocess
from datetime import datetime
from pathlib import Path

import pandas as pd

# ──────────────────────────────────────────────
#  CONFIG
# ──────────────────────────────────────────────
EXCLUDED_CHANNELS = {
    "(blank)", "EMPLOYEES", "FAC SALES", "FOREIGN",
    "MEATLAND_2", "OTHER", "OTHER_ACS", "VAN SALE",
}
TOP_SKU_COUNT = 20
TOP_CITY_COUNT = 10
MIN_CHANNEL_VOL = -1  # include channels even with 0 vol if they have target


# ──────────────────────────────────────────────
#  LOAD EXCEL
# ──────────────────────────────────────────────
def load_excel(filepath):
    """Load Excel file, converting .xlsb → .xlsx if needed."""
    fp = Path(filepath)
    if not fp.exists():
        print(f"ERROR: File not found: {fp}")
        sys.exit(1)

    if fp.suffix.lower() == ".xlsb":
        try:
            data = pd.read_excel(fp, sheet_name="Data", engine="pyxlsb")
            brand_meta = pd.read_excel(fp, sheet_name="Brand", engine="pyxlsb", header=None)
            return data, brand_meta, fp
        except Exception:
            print("pyxlsb failed, converting to xlsx via LibreOffice...")
            subprocess.run(
                ["libreoffice", "--headless", "--convert-to", "xlsx", str(fp)],
                capture_output=True, cwd=str(fp.parent),
            )
            fp = fp.with_suffix(".xlsx")

    data = pd.read_excel(fp, sheet_name="Data")
    brand_meta = pd.read_excel(fp, sheet_name="Brand", header=None)
    return data, brand_meta, fp


# ──────────────────────────────────────────────
#  DETECT COLUMNS (month-agnostic)
# ──────────────────────────────────────────────
def detect_columns(df):
    """Find the month-prefixed column names dynamically."""
    cols = list(df.columns)

    # Find the current month target vol column (e.g. "Feb26 Target Vol")
    cur_tgt_vol = [c for c in cols if re.match(r"[A-Z][a-z]+26 Target Vol", c) and "Jan" not in c]
    if not cur_tgt_vol:
        # fallback: any column matching pattern
        cur_tgt_vol = [c for c in cols if "Target Vol" in c and "MTD" not in c and "Jan" not in c]
    cur_tgt_vol = cur_tgt_vol[0] if cur_tgt_vol else None

    cur_tgt_nsv = [c for c in cols if re.match(r"[A-Z][a-z]+26 Target NSV", c) and "Jan" not in c]
    if not cur_tgt_nsv:
        cur_tgt_nsv = [c for c in cols if "Target NSV" in c and "MTD" not in c and "Jan" not in c]
    cur_tgt_nsv = cur_tgt_nsv[0] if cur_tgt_nsv else None

    # Previous month actuals (Jan26 for Feb file, Feb26 for Mar file, etc.)
    prev_act_vol = [c for c in cols if re.match(r"[A-Z][a-z]+26 Act Vol", c)]
    prev_act_vol = prev_act_vol[0] if prev_act_vol else None

    prev_act_nsv = [c for c in cols if re.match(r"[A-Z][a-z]+26 Act NSV", c)]
    prev_act_nsv = prev_act_nsv[0] if prev_act_nsv else None

    # Extract month name from the current target column
    month_prefix = ""
    if cur_tgt_vol:
        m = re.match(r"([A-Z][a-z]+)", cur_tgt_vol)
        if m:
            month_prefix = m.group(1)

    return {
        "cur_tgt_vol": cur_tgt_vol,
        "cur_tgt_nsv": cur_tgt_nsv,
        "prev_act_vol": prev_act_vol,
        "prev_act_nsv": prev_act_nsv,
        "month_prefix": month_prefix,
    }


# ──────────────────────────────────────────────
#  EXTRACT METADATA FROM BRAND SHEET
# ──────────────────────────────────────────────
MONTH_NAMES = {
    "Jan": "January", "Feb": "February", "Mar": "March", "Apr": "April",
    "May": "May", "Jun": "June", "Jul": "July", "Aug": "August",
    "Sep": "September", "Oct": "October", "Nov": "November", "Dec": "December",
}


def extract_meta(brand_meta, df, col_map):
    """Build the META object from Brand sheet + Data aggregation."""
    # Brand sheet row 1 (0-indexed) has the values
    row = brand_meta.iloc[1]

    report_day = row.iloc[2]  # Report Day
    if isinstance(report_day, datetime):
        report_day_str = report_day.strftime("%d %b")
    else:
        report_day_str = str(report_day)

    working_days = int(row.iloc[3]) if pd.notna(row.iloc[3]) else 24
    days_gone = int(row.iloc[4]) if pd.notna(row.iloc[4]) else 0
    month_pct = float(row.iloc[6]) if pd.notna(row.iloc[6]) else 0

    month_start = brand_meta.iloc[1].iloc[0]
    if isinstance(month_start, datetime):
        year = month_start.year
        month_full = month_start.strftime("%B")
    else:
        month_full = MONTH_NAMES.get(col_map["month_prefix"], col_map["month_prefix"])
        year = 2026

    # Aggregates from Data sheet
    feb_tgt_vol = int(round(df[col_map["cur_tgt_vol"]].sum())) if col_map["cur_tgt_vol"] else 0
    mtd_vol = int(round(df["MTD Act Vol"].sum()))
    mtd_tgt_vol = int(round(df["MTD Target Vol"].sum()))
    mtd_nsv = int(round(df["MTD Act NSV"].sum()))
    mtd_tgt_nsv = int(round(df["MTD Target NSV"].sum()))
    y_vol = int(round(df["Yesterday Vol"].sum()))
    y_val = int(round(df["Yesterday Val"].sum()))

    prev_vol = int(round(df[col_map["prev_act_vol"]].sum())) if col_map["prev_act_vol"] else mtd_vol
    prev_nsv = int(round(df[col_map["prev_act_nsv"]].sum())) if col_map["prev_act_nsv"] else mtd_nsv

    on_hand = int(round(df["On-Hand"].sum()))
    total_disc = df["MTD Act Disc"].sum()
    total_val = df["MTD Act Val"].sum()
    gtn = round(total_disc / total_val * 100, 1) if total_val else 0

    return {
        "reportDay": report_day_str,
        "workingDays": f"{days_gone} / {working_days}",
        "monthPct": f"{month_pct*100:.1f}%",
        "febTargetVol": feb_tgt_vol,
        "mtdVol": mtd_vol,
        "mtdTargetVol": mtd_tgt_vol,
        "mtdNSV": mtd_nsv,
        "mtdTargetNSV": mtd_tgt_nsv,
        "yesterdayVol": y_vol,
        "yesterdayVal": y_val,
        "jan26ActVol": prev_vol,
        "jan26ActNSV": prev_nsv,
        "onHand": on_hand,
        "gtn": gtn,
        "monthYear": f"{month_full} {year}",
    }


# ──────────────────────────────────────────────
#  AGGREGATION HELPERS
# ──────────────────────────────────────────────
def clean_df(df):
    """Filter out rows with Brand=0 or NaN, Family=0, and City='Factory'."""
    df = df.copy()
    df = df[df["Brand"].notna() & (df["Brand"] != 0)]
    df = df[df["Family"].apply(lambda x: pd.notna(x) and x != 0 and str(x) != "0")]
    df = df[df["City"] != "Factory"]
    return df


def agg_group(df, group_col, sort_col="vol"):
    """Aggregate vol/tgt/nsv/nsvTgt by a group column, sorted descending."""
    g = df.groupby(group_col, dropna=False).agg(
        vol=("MTD Act Vol", "sum"),
        tgt=("MTD Target Vol", "sum"),
        nsv=("MTD Act NSV", "sum"),
        nsvTgt=("MTD Target NSV", "sum"),
    ).reset_index()
    g = g.rename(columns={group_col: "name"})
    g = g.sort_values(sort_col, ascending=False).reset_index(drop=True)
    for c in ["vol", "tgt", "nsv", "nsvTgt"]:
        g[c] = g[c].round(0).astype(int)
    return g


def build_brand_data(df):
    """Brand data includes yesterday vol/val."""
    g = df.groupby("Brand").agg(
        vol=("MTD Act Vol", "sum"),
        tgt=("MTD Target Vol", "sum"),
        nsv=("MTD Act NSV", "sum"),
        nsvTgt=("MTD Target NSV", "sum"),
        yVol=("Yesterday Vol", "sum"),
        yVal=("Yesterday Val", "sum"),
    ).reset_index().rename(columns={"Brand": "name"})
    g = g.sort_values("vol", ascending=False).reset_index(drop=True)
    # Exclude brands with 0 vol and 0 target (like Granty)
    g = g[(g["vol"] != 0) | (g["tgt"] != 0)]
    for c in ["vol", "tgt", "nsv", "nsvTgt", "yVol", "yVal"]:
        g[c] = g[c].round(0).astype(int)
    return g


def build_channel_data(df):
    """Channel data, excluding internal/zero channels."""
    g = df.groupby("class_code").agg(
        vol=("MTD Act Vol", "sum"),
        tgt=("MTD Target Vol", "sum"),
        nsv=("MTD Act NSV", "sum"),
        nsvTgt=("MTD Target NSV", "sum"),
    ).reset_index().rename(columns={"class_code": "name"})
    g = g[~g["name"].isin(EXCLUDED_CHANNELS)]
    g = g[(g["vol"] != 0) | (g["tgt"] > 0)]
    g = g.sort_values("vol", ascending=False).reset_index(drop=True)
    for c in ["vol", "tgt", "nsv", "nsvTgt"]:
        g[c] = g[c].round(0).astype(int)
    return g


def build_city_data(df):
    """Top cities by volume, excluding Factory."""
    g = agg_group(df, "City")
    g = g[g["name"] != "Factory"]
    g = g.head(TOP_CITY_COUNT)
    return g[["name", "vol", "tgt", "nsv"]]


def build_sku_data(df):
    """Top SKUs aggregated by ItemName+Brand+Family+Region."""
    g = df.groupby(["ItemName", "Brand", "Family", "Region"]).agg(
        vol=("MTD Act Vol", "sum"),
        tgt=("MTD Target Vol", "sum"),
        nsv=("MTD Act NSV", "sum"),
    ).reset_index()
    g = g.sort_values("vol", ascending=False).head(TOP_SKU_COUNT).reset_index(drop=True)
    for c in ["vol", "tgt", "nsv"]:
        g[c] = g[c].round(0).astype(int)
    records = []
    for _, r in g.iterrows():
        records.append({
            "sku": r["ItemName"],
            "brand": r["Brand"],
            "family": r["Family"],
            "region": r["Region"],
            "vol": int(r["vol"]),
            "tgt": int(r["tgt"]),
            "nsv": int(r["nsv"]),
        })
    return records


# ──────────────────────────────────────────────
#  JSX TEMPLATE
# ──────────────────────────────────────────────
def to_json_records(df, cols=None):
    """Convert dataframe to list of dicts for JSON embedding."""
    if cols:
        df = df[cols]
    return df.to_dict(orient="records")


def generate_jsx(meta, brand, region, family, channel, city, skus, source_file):
    """Produce the full dashboard.jsx string."""
    now = datetime.now().strftime("%Y-%m-%d")

    # JSON data lines
    j = json.dumps
    brand_json = j(to_json_records(brand), ensure_ascii=False)
    region_json = j(to_json_records(region), ensure_ascii=False)
    family_json = j(to_json_records(family), ensure_ascii=False)
    channel_json = j(to_json_records(channel), ensure_ascii=False)
    city_json = j(to_json_records(city), ensure_ascii=False)
    sku_json = j(skus, ensure_ascii=False)

    # Build META JS object
    meta_lines = []
    for k, v in meta.items():
        if isinstance(v, str):
            meta_lines.append(f'  {k}: "{v}",')
        elif isinstance(v, float):
            meta_lines.append(f"  {k}: {v},")
        else:
            meta_lines.append(f"  {k}: {v},")
    meta_js = "{\n" + "\n".join(meta_lines) + "\n}"

    # The JSX template — everything after the data declarations is static
    return f'''import {{ useState, useMemo }} from "react";
import {{ BarChart, Bar, XAxis, YAxis, Tooltip, ResponsiveContainer, Cell }} from "recharts";

/* ═══════════════════════════════════════════════════
   PERFORMANCE INTELLIGENCE DASHBOARD
   Auto-generated from {source_file}
   Generated: {now}
   ═══════════════════════════════════════════════════ */

const META = {meta_js};

const brandData = {brand_json};
const regionData = {region_json};
const familyData = {family_json};
const channelData = {channel_json};
const cityData = {city_json};
const topSKUs = {sku_json};

/* ═══ HELPERS ═══ */
const fmt = (n) => {{
  if (Math.abs(n) >= 1e6) return (n/1e6).toFixed(1) + "M";
  if (Math.abs(n) >= 1e3) return (n/1e3).toFixed(1) + "K";
  return n.toFixed(0);
}};
const achPct = (a, t) => (!t ? 0 : (a/t)*100 - 100);
const pctColor = (v) => v > 0 ? "#10b981" : v < -40 ? "#ef4444" : v < 0 ? "#f59e0b" : "#94a3b8";

const T = {{
  bg: "#060b18", card: "rgba(15,23,42,0.85)", border: "rgba(51,65,85,0.5)",
  accent: "#3b82f6", accentSoft: "rgba(59,130,246,0.12)",
  green: "#10b981", red: "#ef4444", amber: "#f59e0b",
  text: "#f1f5f9", muted: "#94a3b8", dim: "#475569",
}};
const CC = ["#3b82f6","#8b5cf6","#ec4899","#10b981","#f59e0b","#ef4444","#06b6d4","#f97316","#a78bfa","#fb923c","#22d3ee","#f472b6","#84cc16"];

/* ═══ SUB-COMPONENTS ═══ */
const AchBadge = ({{ val }}) => {{
  const v = typeof val === "number" ? val : 0;
  return (
    <span style={{{{
      display:"inline-block", padding:"3px 10px", borderRadius:20, fontSize:11, fontWeight:700,
      color: pctColor(v), background: pctColor(v)+"18", minWidth:58, textAlign:"center",
    }}}}>
      {{v > 0 ? "+" : ""}}{{v.toFixed(1)}}%
    </span>
  );
}};

const KpiCard = ({{ icon, label, value, sub, subColor }}) => (
  <div style={{{{
    background:T.card, border:`1px solid ${{T.border}}`, borderRadius:14,
    padding:"18px 20px", flex:"1 1 0", minWidth:150, backdropFilter:"blur(12px)",
  }}}}>
    <div style={{{{ display:"flex", alignItems:"center", gap:7, marginBottom:5 }}}}>
      <span style={{{{ fontSize:15, opacity:0.7 }}}}>{{icon}}</span>
      <span style={{{{ fontSize:10, fontWeight:700, textTransform:"uppercase", letterSpacing:1.2, color:T.muted }}}}>{{label}}</span>
    </div>
    <div style={{{{ fontSize:26, fontWeight:700, color:T.text, letterSpacing:-0.5 }}}}>{{value}}</div>
    {{sub && <div style={{{{ fontSize:11, fontWeight:600, color:subColor||T.muted, marginTop:3 }}}}>{{sub}}</div>}}
  </div>
);

const DataRow = ({{ name, vol, tgt, idx }}) => {{
  const pct = achPct(vol, tgt);
  const barW = tgt > 0 ? Math.min((vol/tgt)*100, 100) : 0;
  return (
    <div style={{{{
      display:"flex", alignItems:"center", padding:"9px 16px", borderRadius:8,
      background: idx%2===0 ? "transparent" : "rgba(255,255,255,0.02)",
    }}}}>
      <span style={{{{ fontSize:12, fontWeight:500, flex:"0 0 130px", minWidth:80, whiteSpace:"nowrap", overflow:"hidden", textOverflow:"ellipsis" }}}}>{{name}}</span>
      <div style={{{{ flex:1, margin:"0 14px", height:6, borderRadius:3, background:"rgba(255,255,255,0.06)", overflow:"hidden" }}}}>
        <div style={{{{ height:"100%", width:`${{barW}}%`, borderRadius:3, background:pctColor(pct), opacity:0.7, transition:"width 0.5s ease" }}}} />
      </div>
      <span style={{{{ fontSize:12, fontWeight:600, color:T.muted, width:65, textAlign:"right", marginRight:12 }}}}>{{fmt(vol)}}</span>
      <AchBadge val={{pct}} />
    </div>
  );
}};

const SectionCard = ({{ title, subtitle, children, style: s }}) => (
  <div style={{{{
    background:T.card, border:`1px solid ${{T.border}}`, borderRadius:16,
    overflow:"hidden", backdropFilter:"blur(12px)", ...s,
  }}}}>
    <div style={{{{
      padding:"16px 20px 12px", borderBottom:`1px solid ${{T.border}}`,
      display:"flex", justifyContent:"space-between", alignItems:"baseline",
    }}}}>
      <span style={{{{ fontSize:13, fontWeight:700, letterSpacing:0.3 }}}}>{{title}}</span>
      {{subtitle && <span style={{{{ fontSize:10, color:T.dim }}}}>{{subtitle}}</span>}}
    </div>
    <div style={{{{ padding:"6px 4px" }}}}>{{children}}</div>
  </div>
);

const TabBtn = ({{ label, active, onClick }}) => (
  <button onClick={{onClick}} style={{{{
    padding:"7px 18px", borderRadius:8, border:"none", fontSize:12, fontWeight:600, cursor:"pointer",
    background: active ? T.accent : "transparent", color: active ? "#fff" : T.muted,
    transition:"all 0.15s",
  }}}}>{{label}}</button>
);

const FilterChip = ({{ label, active, onClick }}) => (
  <button onClick={{onClick}} style={{{{
    padding:"4px 13px", borderRadius:20, fontSize:11, fontWeight:600, cursor:"pointer",
    border:`1px solid ${{active ? T.accent : T.border}}`,
    background: active ? T.accentSoft : "transparent",
    color: active ? T.accent : T.muted, transition:"all 0.15s",
  }}}}>{{label}}</button>
);

const CTip = ({{ active, payload, label }}) => {{
  if (!active || !payload?.length) return null;
  return (
    <div style={{{{ background:"#1e293b", border:`1px solid ${{T.border}}`, borderRadius:10, padding:"10px 14px", fontSize:11, color:T.text }}}}>
      <div style={{{{ fontWeight:700, marginBottom:4 }}}}>{{label}}</div>
      {{payload.map((p,i) => <div key={{i}} style={{{{ color:p.color||T.muted }}}}>{{p.name}}: {{fmt(p.value)}}</div>)}}
    </div>
  );
}};

/* ═══ MAIN DASHBOARD ═══ */
export default function Dashboard() {{
  const [tab, setTab] = useState("overview");
  const [brandFilter, setBrandFilter] = useState("All");
  const [regionFilter, setRegionFilter] = useState("All");
  const [familyFilter, setFamilyFilter] = useState("All");

  const filteredSku = useMemo(() => topSKUs.filter(
    (s) => (brandFilter==="All"||s.brand===brandFilter) &&
           (regionFilter==="All"||s.region===regionFilter) &&
           (familyFilter==="All"||s.family===familyFilter)
  ), [brandFilter, regionFilter, familyFilter]);

  const allBrands = ["All", ...new Set(topSKUs.map(s=>s.brand))];
  const allRegions = ["All", ...new Set(topSKUs.map(s=>s.region))];
  const allFamilies = ["All", ...new Set(topSKUs.map(s=>s.family))];
  const hasFilter = brandFilter!=="All"||regionFilter!=="All"||familyFilter!=="All";

  const mtdVolPct = achPct(META.mtdVol, META.mtdTargetVol);
  const mtdNsvPct = achPct(META.mtdNSV, META.mtdTargetNSV);

  return (
    <div style={{{{
      minHeight:"100vh",
      background:`linear-gradient(145deg, ${{T.bg}} 0%, #0c1528 50%, #0a1020 100%)`,
      color:T.text, fontFamily:"'Inter','SF Pro Display',-apple-system,system-ui,sans-serif",
    }}}}>
      <div style={{{{ position:"fixed", top:-200, right:-200, width:600, height:600, background:"radial-gradient(circle, rgba(59,130,246,0.06) 0%, transparent 70%)", pointerEvents:"none" }}}} />
      <div style={{{{ position:"fixed", bottom:-300, left:-200, width:700, height:700, background:"radial-gradient(circle, rgba(16,185,129,0.04) 0%, transparent 70%)", pointerEvents:"none" }}}} />

      <div style={{{{ position:"relative", zIndex:1, maxWidth:1300, margin:"0 auto", padding:"0 24px" }}}}>

        {{/* HEADER */}}
        <div style={{{{ paddingTop:28, paddingBottom:20 }}}}>
          <div style={{{{ display:"flex", justifyContent:"space-between", alignItems:"flex-start", flexWrap:"wrap", gap:16 }}}}>
            <div>
              <div style={{{{ fontSize:10, fontWeight:700, letterSpacing:3, color:T.accent, textTransform:"uppercase", marginBottom:5 }}}}>Performance Intelligence</div>
              <h1 style={{{{ fontSize:24, fontWeight:800, margin:0, letterSpacing:-0.5 }}}}>
                {{META.monthYear}}
                <span style={{{{ fontSize:14, fontWeight:400, color:T.muted, marginLeft:12 }}}}>Interactive Sales Dashboard</span>
              </h1>
            </div>
            <div style={{{{ display:"flex", gap:10, flexWrap:"wrap" }}}}>
              {{[
                {{ l:"Report Day", v:META.reportDay }},
                {{ l:"Working Days", v:META.workingDays }},
                {{ l:"Month %", v:META.monthPct }},
              ].map((d) => (
                <div key={{d.l}} style={{{{ background:T.card, border:`1px solid ${{T.border}}`, borderRadius:10, padding:"7px 14px", textAlign:"center" }}}}>
                  <div style={{{{ fontSize:8, fontWeight:700, letterSpacing:1.2, color:T.dim, textTransform:"uppercase" }}}}>{{d.l}}</div>
                  <div style={{{{ fontSize:14, fontWeight:700, marginTop:2 }}}}>{{d.v}}</div>
                </div>
              ))}}
              <div style={{{{
                background: hasFilter ? T.accentSoft : T.card,
                border:`1px solid ${{hasFilter ? T.accent : T.border}}`,
                borderRadius:10, padding:"7px 14px", textAlign:"center",
              }}}}>
                <div style={{{{ fontSize:8, fontWeight:700, letterSpacing:1.2, color:T.dim, textTransform:"uppercase" }}}}>Active Filters</div>
                <div style={{{{ fontSize:12, fontWeight:600, color:hasFilter?T.accent:T.muted, marginTop:2 }}}}>
                  {{hasFilter ? [brandFilter,regionFilter,familyFilter].filter(f=>f!=="All").join(" · ") : "None"}}
                </div>
              </div>
            </div>
          </div>
          <div style={{{{ display:"flex", gap:4, marginTop:20, background:"rgba(15,23,42,0.6)", borderRadius:10, padding:4, width:"fit-content", border:`1px solid ${{T.border}}` }}}}>
            {{[{{id:"overview",l:"Overview"}},{{id:"channels",l:"Channel View"}},{{id:"detail",l:"Family / SKU Detail Tables"}}].map((t) =>
              <TabBtn key={{t.id}} label={{t.l}} active={{tab===t.id}} onClick={{()=>setTab(t.id)}} />
            )}}
          </div>
        </div>

        {{/* KPI ROW */}}
        <div style={{{{ display:"flex", gap:12, flexWrap:"wrap", marginBottom:20 }}}}>
          <KpiCard icon="🎯" label="Feb Target Vol" value={{fmt(META.febTargetVol)}} sub="Full month" />
          <KpiCard icon="📊" label="MTD Volume" value={{fmt(META.mtdVol)}} sub={{`${{mtdVolPct.toFixed(1)}}% vs tgt`}} subColor={{T.amber}} />
          <KpiCard icon="💰" label="MTD NSV" value={{fmt(META.mtdNSV)}} sub={{`${{mtdNsvPct.toFixed(1)}}% vs tgt`}} subColor={{T.amber}} />
          <KpiCard icon="📅" label="Yesterday" value={{fmt(META.yesterdayVol)}} sub={{`Val: ${{fmt(META.yesterdayVal)}}`}} />
          <KpiCard icon="📈" label="Jan 26 Actual" value={{fmt(META.jan26ActVol)}} sub={{`NSV: ${{fmt(META.jan26ActNSV)}}`}} />
          <KpiCard icon="📦" label="On-Hand" value={{fmt(META.onHand)}} sub={{`GTN: ${{META.gtn}}%`}} />
        </div>

        {{/* ═══ OVERVIEW TAB ═══ */}}
        {{tab === "overview" && (
          <>
            <div style={{{{ display:"flex", gap:14, flexWrap:"wrap", marginBottom:20 }}}}>
              <SectionCard title="Volume by Brand" subtitle="VOL · ACH%" style={{{{ flex:"1 1 280px" }}}}>
                {{brandData.map((d,i) => <DataRow key={{d.name}} name={{d.name}} vol={{d.vol}} tgt={{d.tgt}} idx={{i}} />)}}
              </SectionCard>
              <SectionCard title="Volume by Region" subtitle="VOL · ACH%" style={{{{ flex:"1 1 280px" }}}}>
                {{regionData.map((d,i) => <DataRow key={{d.name}} name={{d.name}} vol={{d.vol}} tgt={{d.tgt}} idx={{i}} />)}}
              </SectionCard>
              <SectionCard title="Volume by Family" subtitle="VOL · ACH%" style={{{{ flex:"1 1 280px" }}}}>
                {{familyData.slice(0,8).map((d,i) => <DataRow key={{d.name}} name={{d.name}} vol={{d.vol}} tgt={{d.tgt}} idx={{i}} />)}}
              </SectionCard>
            </div>
            <div style={{{{ display:"flex", gap:14, flexWrap:"wrap", marginBottom:28 }}}}>
              <div style={{{{ flex:"1 1 420px", background:T.card, border:`1px solid ${{T.border}}`, borderRadius:16, padding:"18px 18px 10px" }}}}>
                <div style={{{{ fontSize:13, fontWeight:700, marginBottom:14 }}}}>Brand Volume Breakdown</div>
                <ResponsiveContainer width="100%" height={{200}}>
                  <BarChart data={{brandData.filter(d=>d.vol>0)}} layout="vertical" barSize={{18}}>
                    <XAxis type="number" tick={{{{ fill:T.dim, fontSize:10 }}}} axisLine={{false}} tickLine={{false}} tickFormatter={{fmt}} />
                    <YAxis type="category" dataKey="name" tick={{{{ fill:T.muted, fontSize:11 }}}} axisLine={{false}} tickLine={{false}} width={{80}} />
                    <Tooltip content={{<CTip />}} />
                    <Bar dataKey="vol" name="Volume" radius={{[0,6,6,0]}}>
                      {{brandData.filter(d=>d.vol>0).map((d,i) => {{
                        const p = achPct(d.vol,d.tgt);
                        return <Cell key={{i}} fill={{p>=0?T.green:p>-40?T.accent:T.red}} fillOpacity={{0.8}} />;
                      }})}}
                    </Bar>
                  </BarChart>
                </ResponsiveContainer>
              </div>
              <div style={{{{ flex:"1 1 420px", background:T.card, border:`1px solid ${{T.border}}`, borderRadius:16, padding:"18px 18px 10px" }}}}>
                <div style={{{{ fontSize:13, fontWeight:700, marginBottom:14 }}}}>Region Volume Breakdown</div>
                <ResponsiveContainer width="100%" height={{200}}>
                  <BarChart data={{regionData}} barSize={{32}}>
                    <XAxis dataKey="name" tick={{{{ fill:T.muted, fontSize:11 }}}} axisLine={{false}} tickLine={{false}} />
                    <YAxis tick={{{{ fill:T.dim, fontSize:10 }}}} axisLine={{false}} tickLine={{false}} tickFormatter={{fmt}} />
                    <Tooltip content={{<CTip />}} />
                    <Bar dataKey="vol" name="Volume" radius={{[6,6,0,0]}}>
                      {{regionData.map((d,i) => {{
                        const p = achPct(d.vol,d.tgt);
                        return <Cell key={{i}} fill={{p>=0?T.green:p>-40?T.accent:T.red}} fillOpacity={{0.8}} />;
                      }})}}
                    </Bar>
                  </BarChart>
                </ResponsiveContainer>
              </div>
            </div>
            <SectionCard title="Volume by City" subtitle="VOL · ACH%" style={{{{ marginBottom:28 }}}}>
              <div style={{{{ display:"grid", gridTemplateColumns:"repeat(auto-fill, minmax(280px, 1fr))" }}}}>
                {{cityData.map((d,i) => <DataRow key={{d.name}} name={{d.name}} vol={{d.vol}} tgt={{d.tgt}} idx={{i}} />)}}
              </div>
            </SectionCard>
          </>
        )}}

        {{/* ═══ CHANNELS TAB ═══ */}}
        {{tab === "channels" && (
          <div style={{{{ marginBottom:28 }}}}>
            <SectionCard title="Channel Performance" subtitle="VOL · ACH% · NSV">
              <div style={{{{ padding:"4px 16px" }}}}>
                <div style={{{{ display:"grid", gridTemplateColumns:"2fr 1fr 1fr 1fr 1fr", padding:"10px 0", borderBottom:`1px solid ${{T.border}}`, fontSize:9, fontWeight:700, letterSpacing:1, textTransform:"uppercase", color:T.dim }}}}>
                  <span>Channel</span><span style={{{{ textAlign:"right" }}}}>Volume</span>
                  <span style={{{{ textAlign:"center" }}}}>Vol Ach%</span><span style={{{{ textAlign:"right" }}}}>NSV</span>
                  <span style={{{{ textAlign:"center" }}}}>NSV Ach%</span>
                </div>
                {{channelData.map((d,i) => {{
                  const vp = achPct(d.vol,d.tgt);
                  const np = achPct(d.nsv,d.nsvTgt);
                  return (
                    <div key={{d.name}} style={{{{
                      display:"grid", gridTemplateColumns:"2fr 1fr 1fr 1fr 1fr",
                      padding:"11px 0", borderBottom:i<channelData.length-1?"1px solid rgba(255,255,255,0.03)":"none",
                      alignItems:"center",
                    }}}}>
                      <span style={{{{ fontSize:12, fontWeight:600 }}}}>{{d.name}}</span>
                      <span style={{{{ fontSize:12, fontWeight:600, color:T.muted, textAlign:"right" }}}}>{{fmt(d.vol)}}</span>
                      <span style={{{{ textAlign:"center" }}}}><AchBadge val={{vp}} /></span>
                      <span style={{{{ fontSize:12, fontWeight:600, color:T.muted, textAlign:"right" }}}}>{{fmt(d.nsv)}}</span>
                      <span style={{{{ textAlign:"center" }}}}><AchBadge val={{np}} /></span>
                    </div>
                  );
                }})}}
              </div>
            </SectionCard>
            <div style={{{{ marginTop:14, background:T.card, border:`1px solid ${{T.border}}`, borderRadius:16, padding:18 }}}}>
              <div style={{{{ fontSize:13, fontWeight:700, marginBottom:14 }}}}>Volume by Channel</div>
              <ResponsiveContainer width="100%" height={{240}}>
                <BarChart data={{channelData}} barSize={{30}}>
                  <XAxis dataKey="name" tick={{{{ fill:T.muted, fontSize:9 }}}} axisLine={{false}} tickLine={{false}} angle={{-20}} textAnchor="end" height={{50}} />
                  <YAxis tick={{{{ fill:T.dim, fontSize:10 }}}} axisLine={{false}} tickLine={{false}} tickFormatter={{fmt}} />
                  <Tooltip content={{<CTip />}} />
                  <Bar dataKey="vol" name="Volume" radius={{[6,6,0,0]}}>
                    {{channelData.map((_,i) => <Cell key={{i}} fill={{CC[i%CC.length]}} fillOpacity={{0.8}} />)}}
                  </Bar>
                </BarChart>
              </ResponsiveContainer>
            </div>
          </div>
        )}}

        {{/* ═══ DETAIL TAB ═══ */}}
        {{tab === "detail" && (
          <div style={{{{ marginBottom:28 }}}}>
            <div style={{{{ display:"flex", gap:20, flexWrap:"wrap", marginBottom:14, background:T.card, border:`1px solid ${{T.border}}`, borderRadius:14, padding:"14px 18px" }}}}>
              <div>
                <div style={{{{ fontSize:9, fontWeight:700, letterSpacing:1, textTransform:"uppercase", color:T.dim, marginBottom:6 }}}}>Brand</div>
                <div style={{{{ display:"flex", gap:5, flexWrap:"wrap" }}}}>
                  {{allBrands.map(b => <FilterChip key={{b}} label={{b}} active={{brandFilter===b}} onClick={{()=>setBrandFilter(b)}} />)}}
                </div>
              </div>
              <div>
                <div style={{{{ fontSize:9, fontWeight:700, letterSpacing:1, textTransform:"uppercase", color:T.dim, marginBottom:6 }}}}>Region</div>
                <div style={{{{ display:"flex", gap:5, flexWrap:"wrap" }}}}>
                  {{allRegions.map(r => <FilterChip key={{r}} label={{r}} active={{regionFilter===r}} onClick={{()=>setRegionFilter(r)}} />)}}
                </div>
              </div>
              <div>
                <div style={{{{ fontSize:9, fontWeight:700, letterSpacing:1, textTransform:"uppercase", color:T.dim, marginBottom:6 }}}}>Family</div>
                <div style={{{{ display:"flex", gap:5, flexWrap:"wrap" }}}}>
                  {{allFamilies.map(f => <FilterChip key={{f}} label={{f}} active={{familyFilter===f}} onClick={{()=>setFamilyFilter(f)}} />)}}
                </div>
              </div>
            </div>
            <SectionCard title="Family Volume Summary" subtitle="All families" style={{{{ marginBottom:14 }}}}>
              <div style={{{{ padding:"4px 16px" }}}}>
                <div style={{{{ display:"grid", gridTemplateColumns:"2fr 1fr 1fr 1fr", padding:"10px 0", borderBottom:`1px solid ${{T.border}}`, fontSize:9, fontWeight:700, letterSpacing:1, textTransform:"uppercase", color:T.dim }}}}>
                  <span>Family</span><span style={{{{ textAlign:"right" }}}}>Volume</span>
                  <span style={{{{ textAlign:"center" }}}}>Vol Ach%</span><span style={{{{ textAlign:"right" }}}}>NSV</span>
                </div>
                {{familyData.map((d,i) => {{
                  const vp = achPct(d.vol,d.tgt);
                  return (
                    <div key={{d.name}} style={{{{
                      display:"grid", gridTemplateColumns:"2fr 1fr 1fr 1fr",
                      padding:"10px 0", borderBottom:i<familyData.length-1?"1px solid rgba(255,255,255,0.03)":"none", alignItems:"center",
                    }}}}>
                      <span style={{{{ fontSize:12, fontWeight:600 }}}}>{{d.name}}</span>
                      <span style={{{{ fontSize:12, fontWeight:600, color:T.muted, textAlign:"right" }}}}>{{fmt(d.vol)}}</span>
                      <span style={{{{ textAlign:"center" }}}}><AchBadge val={{vp}} /></span>
                      <span style={{{{ fontSize:12, fontWeight:600, color:T.muted, textAlign:"right" }}}}>{{fmt(d.nsv)}}</span>
                    </div>
                  );
                }})}}
              </div>
            </SectionCard>
            <div style={{{{ background:T.card, border:`1px solid ${{T.border}}`, borderRadius:16, overflow:"hidden" }}}}>
              <div style={{{{ padding:"16px 20px", borderBottom:`1px solid ${{T.border}}`, display:"flex", justifyContent:"space-between", alignItems:"center" }}}}>
                <span style={{{{ fontSize:13, fontWeight:700 }}}}>Top SKU Detail</span>
                <span style={{{{ fontSize:11, color:T.dim }}}}>{{filteredSku.length}} items</span>
              </div>
              <div style={{{{ overflowX:"auto" }}}}>
                <table style={{{{ width:"100%", borderCollapse:"collapse", fontSize:12 }}}}>
                  <thead>
                    <tr style={{{{ borderBottom:`1px solid ${{T.border}}` }}}}>
                      {{["SKU","Brand","Family","Region","Volume","ACH%","NSV"].map(h => (
                        <th key={{h}} style={{{{
                          padding:"11px 14px",
                          textAlign: h==="Volume"||h==="NSV"?"right":h==="ACH%"?"center":"left",
                          fontSize:9, fontWeight:700, letterSpacing:1, textTransform:"uppercase", color:T.dim,
                        }}}}>{{h}}</th>
                      ))}}
                    </tr>
                  </thead>
                  <tbody>
                    {{filteredSku.map((s,i) => {{
                      const vp = achPct(s.vol,s.tgt);
                      return (
                        <tr key={{i}} style={{{{
                          borderBottom:"1px solid rgba(255,255,255,0.03)",
                          background:i%2===0?"transparent":"rgba(255,255,255,0.015)",
                        }}}}>
                          <td style={{{{ padding:"10px 14px", fontWeight:600, direction:"rtl", textAlign:"left" }}}}>{{s.sku}}</td>
                          <td style={{{{ padding:"10px 14px", color:T.muted }}}}>{{s.brand}}</td>
                          <td style={{{{ padding:"10px 14px", color:T.muted }}}}>{{s.family}}</td>
                          <td style={{{{ padding:"10px 14px", color:T.muted }}}}>{{s.region}}</td>
                          <td style={{{{ padding:"10px 14px", textAlign:"right", fontWeight:600 }}}}>{{fmt(s.vol)}}</td>
                          <td style={{{{ padding:"10px 14px", textAlign:"center" }}}}><AchBadge val={{vp}} /></td>
                          <td style={{{{ padding:"10px 14px", textAlign:"right", fontWeight:600, color:T.muted }}}}>{{fmt(s.nsv)}}</td>
                        </tr>
                      );
                    }})}}
                  </tbody>
                </table>
              </div>
            </div>
          </div>
        )}}

        <div style={{{{ textAlign:"center", padding:"18px 0 28px", fontSize:10, color:T.dim, borderTop:`1px solid ${{T.border}}` }}}}>
          Performance Intelligence · {{META.monthYear}} · Data as of {{META.reportDay}}
        </div>
      </div>
    </div>
  );
}}
'''


# ──────────────────────────────────────────────
#  MAIN
# ──────────────────────────────────────────────
def main():
    if len(sys.argv) < 2:
        print("Usage: python generate_dashboard.py <excel_file>")
        print("Example: python generate_dashboard.py FebView05Feb26.xlsb")
        sys.exit(1)

    filepath = sys.argv[1]
    print(f"Reading {filepath}...")

    df, brand_meta, resolved_path = load_excel(filepath)
    col_map = detect_columns(df)
    print(f"Detected month: {col_map['month_prefix']}")
    print(f"  Current target vol col: {col_map['cur_tgt_vol']}")
    print(f"  Previous actuals col:   {col_map['prev_act_vol']}")

    # Compute On-Hand from raw data (includes Factory inventory)
    df_raw = df.copy()
    df_raw = df_raw[df_raw["Brand"].notna() & (df_raw["Brand"] != 0)]
    on_hand_total = int(round(df_raw["On-Hand"].sum()))

    df = clean_df(df)
    print(f"Data rows after cleaning: {len(df)}")

    meta = extract_meta(brand_meta, df, col_map)
    meta["onHand"] = on_hand_total  # override with full inventory
    print(f"  MTD Vol: {meta['mtdVol']:,}  |  Target: {meta['mtdTargetVol']:,}")

    brand = build_brand_data(df)
    region = agg_group(df, "Region")
    family = agg_group(df, "Family")
    channel = build_channel_data(df)
    city = build_city_data(df)
    skus = build_sku_data(df)

    print(f"  Brands: {len(brand)}  Regions: {len(region)}  Families: {len(family)}")
    print(f"  Channels: {len(channel)}  Cities: {len(city)}  SKUs: {len(skus)}")

    source_name = Path(filepath).name
    jsx = generate_jsx(meta, brand, region, family, channel, city, skus, source_name)

    out_path = Path(filepath).parent / "dashboard.jsx"
    out_path.write_text(jsx, encoding="utf-8")
    print(f"\n✅ Generated: {out_path}")
    print(f"   Size: {len(jsx):,} bytes")
    print(f"   Copy this file into Claude as a .jsx artifact to render the dashboard.")


if __name__ == "__main__":
    main()
