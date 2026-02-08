import { useState, useMemo } from "react";
import { BarChart, Bar, XAxis, YAxis, Tooltip, ResponsiveContainer, Cell } from "recharts";

/* ═══════════════════════════════════════════════════
   PERFORMANCE INTELLIGENCE DASHBOARD
   Auto-generated from FebView05Feb26.xlsb
   Generated: 2026-02-07
   ═══════════════════════════════════════════════════ */

const META = {
  reportDay: "06 Feb",
  workingDays: "5 / 24",
  monthPct: "20.8%",
  febTargetVol: 2206000,
  mtdVol: 239133,
  mtdTargetVol: 367667,
  mtdNSV: 54055184,
  mtdTargetNSV: 76231324,
  yesterdayVol: 72427,
  yesterdayVal: 19756771,
  jan26ActVol: 239133,
  jan26ActNSV: 54055184,
  onHand: 1677056,
  gtn: 17.9,
  monthYear: "February 2026",
};

const brandData = [{"name": "Atyab", "vol": 175228, "tgt": 268161, "nsv": 43969285, "nsvTgt": 62098263, "yVol": 54439, "yVal": 16474256}, {"name": "Chicketita", "vol": 45135, "tgt": 63834, "nsv": 7459211, "nsvTgt": 9382389, "yVol": 13620, "yVal": 2562280}, {"name": "Meatland", "vol": 13569, "tgt": 24507, "nsv": 2073576, "nsvTgt": 3683646, "yVol": 2877, "yVal": 541485}, {"name": "Foraty", "vol": 5200, "tgt": 11164, "nsv": 553112, "nsvTgt": 1067026, "yVol": 1492, "yVal": 178750}];
const regionData = [{"name": "Cairo", "vol": 127108, "tgt": 181690, "nsv": 30659108, "nsvTgt": 40085458}, {"name": "UE", "vol": 41037, "tgt": 34708, "nsv": 8455517, "nsvTgt": 6920869}, {"name": "Alex", "vol": 36686, "tgt": 65685, "nsv": 8246353, "nsvTgt": 12859538}, {"name": "Delta", "vol": 30495, "tgt": 75004, "nsv": 6071231, "nsvTgt": 14456627}, {"name": "Canal", "vol": 3807, "tgt": 10580, "nsv": 622974, "nsvTgt": 1908832}];
const familyData = [{"name": "Strips", "vol": 68486, "tgt": 92433, "nsv": 18630909, "nsvTgt": 23389678}, {"name": "Chilled Luncheon", "vol": 40590, "tgt": 102933, "nsv": 8618956, "nsvTgt": 20756467}, {"name": "Burger", "vol": 36880, "tgt": 47680, "nsv": 7286251, "nsvTgt": 8662700}, {"name": "Pane", "vol": 33178, "tgt": 49202, "nsv": 6219648, "nsvTgt": 8159190}, {"name": "Hot Dog", "vol": 10831, "tgt": 13766, "nsv": 2242982, "nsvTgt": 2616767}, {"name": "Whole Chicken", "vol": 10732, "tgt": 11345, "nsv": 1998183, "nsvTgt": 1953896}, {"name": "Nuggets", "vol": 10235, "tgt": 12955, "nsv": 2718459, "nsvTgt": 3253044}, {"name": "Bone-in", "vol": 8143, "tgt": 9129, "nsv": 1283912, "nsvTgt": 1335007}, {"name": "Dry Luncheon", "vol": 4319, "tgt": 7480, "nsv": 417281, "nsvTgt": 805591}, {"name": "Kofta", "vol": 4295, "tgt": 4209, "nsv": 971383, "nsvTgt": 846059}, {"name": "Sausages", "vol": 4190, "tgt": 4044, "nsv": 1016321, "nsvTgt": 916262}, {"name": "Premium Deli", "vol": 2545, "tgt": 2309, "nsv": 961796, "nsvTgt": 766399}, {"name": "Shish", "vol": 1691, "tgt": 3036, "nsv": 707703, "nsvTgt": 1106180}, {"name": "Chunks", "vol": 1189, "tgt": 1386, "nsv": 355160, "nsvTgt": 392811}, {"name": "Fillet", "vol": 812, "tgt": 609, "nsv": 390270, "nsvTgt": 274290}, {"name": "Beefy", "vol": 662, "tgt": 4528, "nsv": 108643, "nsvTgt": 743530}, {"name": "Minced ", "vol": 402, "tgt": 464, "nsv": 149734, "nsvTgt": 183377}, {"name": "Bobs", "vol": 0, "tgt": 0, "nsv": 0, "nsvTgt": 0}, {"name": "Shawrma", "vol": -47, "tgt": 158, "nsv": -22407, "nsvTgt": 70077}];
const channelData = [{"name": "HM", "vol": 56959, "tgt": 105927, "nsv": 13947508, "nsvTgt": 21328392}, {"name": "WHOLESALE", "vol": 48678, "tgt": 80029, "nsv": 9429951, "nsvTgt": 15093306}, {"name": "LG", "vol": 48123, "tgt": 52704, "nsv": 11570643, "nsvTgt": 12302565}, {"name": "CATERING", "vol": 31514, "tgt": 49831, "nsv": 6039170, "nsvTgt": 9032286}, {"name": "CHAINS", "vol": 25580, "tgt": 37684, "nsv": 6472062, "nsvTgt": 9363116}, {"name": "RETAILS", "vol": 19946, "tgt": 22139, "nsv": 4915272, "nsvTgt": 5205875}, {"name": "AGENTS, DISTRIBUTORS", "vol": 4317, "tgt": 9375, "nsv": 892925, "nsvTgt": 2065091}, {"name": "RESTAURANTS", "vol": 2721, "tgt": 5460, "nsv": 511666, "nsvTgt": 966725}, {"name": "REGIONS", "vol": 664, "tgt": 0, "nsv": 192513, "nsvTgt": 0}, {"name": "MEATLAND_3", "vol": 460, "tgt": 197, "nsv": 61370, "nsvTgt": 26774}, {"name": "MEATLAND_4", "vol": 169, "tgt": 3, "nsv": 21815, "nsvTgt": 396}];
const cityData = [{"name": "Cairo", "vol": 127108, "tgt": 181690, "nsv": 30659108}, {"name": "Alex", "vol": 36686, "tgt": 65685, "nsv": 8246353}, {"name": "Assuit", "vol": 13141, "tgt": 8332, "nsv": 2634976}, {"name": "Qenna", "vol": 11119, "tgt": 10700, "nsv": 2204153}, {"name": "Mansoura", "vol": 10878, "tgt": 24820, "nsv": 1988219}, {"name": "Sharkia", "vol": 9977, "tgt": 28894, "nsv": 2055515}, {"name": "Tanta", "vol": 9640, "tgt": 21290, "nsv": 2027497}, {"name": "Hurghada", "vol": 8443, "tgt": 8112, "nsv": 1663013}, {"name": "Sohag", "vol": 8334, "tgt": 7565, "nsv": 1953375}, {"name": "Ismailia", "vol": 3807, "tgt": 10580, "nsv": 622974}];
const topSKUs = [{"sku": "لانشون بيف قوالب 2 كجم قالب", "brand": "Atyab", "family": "Chilled Luncheon", "region": "Alex", "vol": 9800, "tgt": 30496, "nsv": 1630776}, {"sku": "استربس 1 ك عادى علبة", "brand": "Atyab", "family": "Strips", "region": "Cairo", "vol": 9365, "tgt": 12336, "nsv": 2767035}, {"sku": "لانشون اطياب سادة 5 كجم قالب", "brand": "Atyab", "family": "Chilled Luncheon", "region": "Cairo", "vol": 7257, "tgt": 25401, "nsv": 1647245}, {"sku": "استربس 1 ك حار علبة", "brand": "Atyab", "family": "Strips", "region": "Cairo", "vol": 5822, "tgt": 6301, "nsv": 1721861}, {"sku": "استربس 400 جم عادى علبة", "brand": "Atyab", "family": "Strips", "region": "Cairo", "vol": 5526, "tgt": 6931, "nsv": 1780575}, {"sku": "برجر بقرى تشيكيتيتا 1 ك كيس", "brand": "Chicketita", "family": "Burger", "region": "Cairo", "vol": 5159, "tgt": 7440, "nsv": 767791}, {"sku": "جناح 700 جم تشيكيتيتا عادى كيس", "brand": "Chicketita", "family": "Bone-in", "region": "UE", "vol": 4253, "tgt": 3235, "nsv": 646679}, {"sku": "برجر بقرى تشيكيتيتا جامبو 1.5 ك كيس", "brand": "Chicketita", "family": "Burger", "region": "Cairo", "vol": 3688, "tgt": 4659, "nsv": 562921}, {"sku": "دجاج مقلى عادى تشيكيتيتا كيس", "brand": "Chicketita", "family": "Whole Chicken", "region": "Cairo", "vol": 3542, "tgt": 2259, "nsv": 647545}, {"sku": "برجر اطياب كاترنج 1 ك 20 قرص كيس", "brand": "Atyab", "family": "Burger", "region": "Cairo", "vol": 3391, "tgt": 5172, "nsv": 642458}, {"sku": "استربس 400 جم حار علبة", "brand": "Atyab", "family": "Strips", "region": "Cairo", "vol": 3361, "tgt": 4161, "nsv": 1078827}, {"sku": "ستربس أطياب حار 1 كجم - مطاعم كيس", "brand": "Atyab", "family": "Strips", "region": "Cairo", "vol": 3307, "tgt": 3521, "nsv": 596583}, {"sku": "برجر اطياب 1 ك 20 قرص كيس", "brand": "Atyab", "family": "Burger", "region": "Cairo", "vol": 3148, "tgt": 3095, "nsv": 717772}, {"sku": "ناجتس 1 ك عادى علبة", "brand": "Atyab", "family": "Nuggets", "region": "Cairo", "vol": 3045, "tgt": 3446, "nsv": 810242}, {"sku": "بانية كاترنج 1 ك عادى كيس", "brand": "Atyab", "family": "Pane", "region": "UE", "vol": 2870, "tgt": 1608, "nsv": 529014}, {"sku": "استربس كاترنج 1 ك عادى كيس", "brand": "Atyab", "family": "Strips", "region": "Alex", "vol": 2724, "tgt": 2076, "nsv": 747572}, {"sku": "ستربس أطياب عادى 1 كجم - مطاعم كيس", "brand": "Atyab", "family": "Strips", "region": "Cairo", "vol": 2595, "tgt": 3764, "nsv": 468138}, {"sku": "استربس 400 جم عادى علبة", "brand": "Atyab", "family": "Strips", "region": "Alex", "vol": 2439, "tgt": 1874, "nsv": 760197}, {"sku": "لانشون اطياب سادة 5 كجم قالب", "brand": "Atyab", "family": "Chilled Luncheon", "region": "UE", "vol": 2430, "tgt": 2889, "nsv": 550057}, {"sku": "لانشون اطياب فلفل 5 كجم قالب", "brand": "Atyab", "family": "Chilled Luncheon", "region": "Cairo", "vol": 2390, "tgt": 2926, "nsv": 541032}];

/* ═══ HELPERS ═══ */
const fmt = (n) => {
  if (Math.abs(n) >= 1e6) return (n/1e6).toFixed(1) + "M";
  if (Math.abs(n) >= 1e3) return (n/1e3).toFixed(1) + "K";
  return n.toFixed(0);
};
const achPct = (a, t) => (!t ? 0 : (a/t)*100 - 100);
const pctColor = (v) => v > 0 ? "#10b981" : v < -40 ? "#ef4444" : v < 0 ? "#f59e0b" : "#94a3b8";

const T = {
  bg: "#060b18", card: "rgba(15,23,42,0.85)", border: "rgba(51,65,85,0.5)",
  accent: "#3b82f6", accentSoft: "rgba(59,130,246,0.12)",
  green: "#10b981", red: "#ef4444", amber: "#f59e0b",
  text: "#f1f5f9", muted: "#94a3b8", dim: "#475569",
};
const CC = ["#3b82f6","#8b5cf6","#ec4899","#10b981","#f59e0b","#ef4444","#06b6d4","#f97316","#a78bfa","#fb923c","#22d3ee","#f472b6","#84cc16"];

/* ═══ SUB-COMPONENTS ═══ */
const AchBadge = ({ val }) => {
  const v = typeof val === "number" ? val : 0;
  return (
    <span style={{
      display:"inline-block", padding:"3px 10px", borderRadius:20, fontSize:11, fontWeight:700,
      color: pctColor(v), background: pctColor(v)+"18", minWidth:58, textAlign:"center",
    }}>
      {v > 0 ? "+" : ""}{v.toFixed(1)}%
    </span>
  );
};

const KpiCard = ({ icon, label, value, sub, subColor }) => (
  <div style={{
    background:T.card, border:`1px solid ${T.border}`, borderRadius:14,
    padding:"18px 20px", flex:"1 1 0", minWidth:150, backdropFilter:"blur(12px)",
  }}>
    <div style={{ display:"flex", alignItems:"center", gap:7, marginBottom:5 }}>
      <span style={{ fontSize:15, opacity:0.7 }}>{icon}</span>
      <span style={{ fontSize:10, fontWeight:700, textTransform:"uppercase", letterSpacing:1.2, color:T.muted }}>{label}</span>
    </div>
    <div style={{ fontSize:26, fontWeight:700, color:T.text, letterSpacing:-0.5 }}>{value}</div>
    {sub && <div style={{ fontSize:11, fontWeight:600, color:subColor||T.muted, marginTop:3 }}>{sub}</div>}
  </div>
);

const DataRow = ({ name, vol, tgt, idx }) => {
  const pct = achPct(vol, tgt);
  const barW = tgt > 0 ? Math.min((vol/tgt)*100, 100) : 0;
  return (
    <div style={{
      display:"flex", alignItems:"center", padding:"9px 16px", borderRadius:8,
      background: idx%2===0 ? "transparent" : "rgba(255,255,255,0.02)",
    }}>
      <span style={{ fontSize:12, fontWeight:500, flex:"0 0 130px", minWidth:80, whiteSpace:"nowrap", overflow:"hidden", textOverflow:"ellipsis" }}>{name}</span>
      <div style={{ flex:1, margin:"0 14px", height:6, borderRadius:3, background:"rgba(255,255,255,0.06)", overflow:"hidden" }}>
        <div style={{ height:"100%", width:`${barW}%`, borderRadius:3, background:pctColor(pct), opacity:0.7, transition:"width 0.5s ease" }} />
      </div>
      <span style={{ fontSize:12, fontWeight:600, color:T.muted, width:65, textAlign:"right", marginRight:12 }}>{fmt(vol)}</span>
      <AchBadge val={pct} />
    </div>
  );
};

const SectionCard = ({ title, subtitle, children, style: s }) => (
  <div style={{
    background:T.card, border:`1px solid ${T.border}`, borderRadius:16,
    overflow:"hidden", backdropFilter:"blur(12px)", ...s,
  }}>
    <div style={{
      padding:"16px 20px 12px", borderBottom:`1px solid ${T.border}`,
      display:"flex", justifyContent:"space-between", alignItems:"baseline",
    }}>
      <span style={{ fontSize:13, fontWeight:700, letterSpacing:0.3 }}>{title}</span>
      {subtitle && <span style={{ fontSize:10, color:T.dim }}>{subtitle}</span>}
    </div>
    <div style={{ padding:"6px 4px" }}>{children}</div>
  </div>
);

const TabBtn = ({ label, active, onClick }) => (
  <button onClick={onClick} style={{
    padding:"7px 18px", borderRadius:8, border:"none", fontSize:12, fontWeight:600, cursor:"pointer",
    background: active ? T.accent : "transparent", color: active ? "#fff" : T.muted,
    transition:"all 0.15s",
  }}>{label}</button>
);

const FilterChip = ({ label, active, onClick }) => (
  <button onClick={onClick} style={{
    padding:"4px 13px", borderRadius:20, fontSize:11, fontWeight:600, cursor:"pointer",
    border:`1px solid ${active ? T.accent : T.border}`,
    background: active ? T.accentSoft : "transparent",
    color: active ? T.accent : T.muted, transition:"all 0.15s",
  }}>{label}</button>
);

const CTip = ({ active, payload, label }) => {
  if (!active || !payload?.length) return null;
  return (
    <div style={{ background:"#1e293b", border:`1px solid ${T.border}`, borderRadius:10, padding:"10px 14px", fontSize:11, color:T.text }}>
      <div style={{ fontWeight:700, marginBottom:4 }}>{label}</div>
      {payload.map((p,i) => <div key={i} style={{ color:p.color||T.muted }}>{p.name}: {fmt(p.value)}</div>)}
    </div>
  );
};

/* ═══ MAIN DASHBOARD ═══ */
export default function Dashboard() {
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
    <div style={{
      minHeight:"100vh",
      background:`linear-gradient(145deg, ${T.bg} 0%, #0c1528 50%, #0a1020 100%)`,
      color:T.text, fontFamily:"'Inter','SF Pro Display',-apple-system,system-ui,sans-serif",
    }}>
      <div style={{ position:"fixed", top:-200, right:-200, width:600, height:600, background:"radial-gradient(circle, rgba(59,130,246,0.06) 0%, transparent 70%)", pointerEvents:"none" }} />
      <div style={{ position:"fixed", bottom:-300, left:-200, width:700, height:700, background:"radial-gradient(circle, rgba(16,185,129,0.04) 0%, transparent 70%)", pointerEvents:"none" }} />

      <div style={{ position:"relative", zIndex:1, maxWidth:1300, margin:"0 auto", padding:"0 24px" }}>

        {/* HEADER */}
        <div style={{ paddingTop:28, paddingBottom:20 }}>
          <div style={{ display:"flex", justifyContent:"space-between", alignItems:"flex-start", flexWrap:"wrap", gap:16 }}>
            <div>
              <div style={{ fontSize:10, fontWeight:700, letterSpacing:3, color:T.accent, textTransform:"uppercase", marginBottom:5 }}>Performance Intelligence</div>
              <h1 style={{ fontSize:24, fontWeight:800, margin:0, letterSpacing:-0.5 }}>
                {META.monthYear}
                <span style={{ fontSize:14, fontWeight:400, color:T.muted, marginLeft:12 }}>Interactive Sales Dashboard</span>
              </h1>
            </div>
            <div style={{ display:"flex", gap:10, flexWrap:"wrap" }}>
              {[
                { l:"Report Day", v:META.reportDay },
                { l:"Working Days", v:META.workingDays },
                { l:"Month %", v:META.monthPct },
              ].map((d) => (
                <div key={d.l} style={{ background:T.card, border:`1px solid ${T.border}`, borderRadius:10, padding:"7px 14px", textAlign:"center" }}>
                  <div style={{ fontSize:8, fontWeight:700, letterSpacing:1.2, color:T.dim, textTransform:"uppercase" }}>{d.l}</div>
                  <div style={{ fontSize:14, fontWeight:700, marginTop:2 }}>{d.v}</div>
                </div>
              ))}
              <div style={{
                background: hasFilter ? T.accentSoft : T.card,
                border:`1px solid ${hasFilter ? T.accent : T.border}`,
                borderRadius:10, padding:"7px 14px", textAlign:"center",
              }}>
                <div style={{ fontSize:8, fontWeight:700, letterSpacing:1.2, color:T.dim, textTransform:"uppercase" }}>Active Filters</div>
                <div style={{ fontSize:12, fontWeight:600, color:hasFilter?T.accent:T.muted, marginTop:2 }}>
                  {hasFilter ? [brandFilter,regionFilter,familyFilter].filter(f=>f!=="All").join(" · ") : "None"}
                </div>
              </div>
            </div>
          </div>
          <div style={{ display:"flex", gap:4, marginTop:20, background:"rgba(15,23,42,0.6)", borderRadius:10, padding:4, width:"fit-content", border:`1px solid ${T.border}` }}>
            {[{id:"overview",l:"Overview"},{id:"channels",l:"Channel View"},{id:"detail",l:"Family / SKU Detail Tables"}].map((t) =>
              <TabBtn key={t.id} label={t.l} active={tab===t.id} onClick={()=>setTab(t.id)} />
            )}
          </div>
        </div>

        {/* KPI ROW */}
        <div style={{ display:"flex", gap:12, flexWrap:"wrap", marginBottom:20 }}>
          <KpiCard icon="🎯" label="Feb Target Vol" value={fmt(META.febTargetVol)} sub="Full month" />
          <KpiCard icon="📊" label="MTD Volume" value={fmt(META.mtdVol)} sub={`${mtdVolPct.toFixed(1)}% vs tgt`} subColor={T.amber} />
          <KpiCard icon="💰" label="MTD NSV" value={fmt(META.mtdNSV)} sub={`${mtdNsvPct.toFixed(1)}% vs tgt`} subColor={T.amber} />
          <KpiCard icon="📅" label="Yesterday" value={fmt(META.yesterdayVol)} sub={`Val: ${fmt(META.yesterdayVal)}`} />
          <KpiCard icon="📈" label="Jan 26 Actual" value={fmt(META.jan26ActVol)} sub={`NSV: ${fmt(META.jan26ActNSV)}`} />
          <KpiCard icon="📦" label="On-Hand" value={fmt(META.onHand)} sub={`GTN: ${META.gtn}%`} />
        </div>

        {/* ═══ OVERVIEW TAB ═══ */}
        {tab === "overview" && (
          <>
            <div style={{ display:"flex", gap:14, flexWrap:"wrap", marginBottom:20 }}>
              <SectionCard title="Volume by Brand" subtitle="VOL · ACH%" style={{ flex:"1 1 280px" }}>
                {brandData.map((d,i) => <DataRow key={d.name} name={d.name} vol={d.vol} tgt={d.tgt} idx={i} />)}
              </SectionCard>
              <SectionCard title="Volume by Region" subtitle="VOL · ACH%" style={{ flex:"1 1 280px" }}>
                {regionData.map((d,i) => <DataRow key={d.name} name={d.name} vol={d.vol} tgt={d.tgt} idx={i} />)}
              </SectionCard>
              <SectionCard title="Volume by Family" subtitle="VOL · ACH%" style={{ flex:"1 1 280px" }}>
                {familyData.slice(0,8).map((d,i) => <DataRow key={d.name} name={d.name} vol={d.vol} tgt={d.tgt} idx={i} />)}
              </SectionCard>
            </div>
            <div style={{ display:"flex", gap:14, flexWrap:"wrap", marginBottom:28 }}>
              <div style={{ flex:"1 1 420px", background:T.card, border:`1px solid ${T.border}`, borderRadius:16, padding:"18px 18px 10px" }}>
                <div style={{ fontSize:13, fontWeight:700, marginBottom:14 }}>Brand Volume Breakdown</div>
                <ResponsiveContainer width="100%" height={200}>
                  <BarChart data={brandData.filter(d=>d.vol>0)} layout="vertical" barSize={18}>
                    <XAxis type="number" tick={{ fill:T.dim, fontSize:10 }} axisLine={false} tickLine={false} tickFormatter={fmt} />
                    <YAxis type="category" dataKey="name" tick={{ fill:T.muted, fontSize:11 }} axisLine={false} tickLine={false} width={80} />
                    <Tooltip content={<CTip />} />
                    <Bar dataKey="vol" name="Volume" radius={[0,6,6,0]}>
                      {brandData.filter(d=>d.vol>0).map((d,i) => {
                        const p = achPct(d.vol,d.tgt);
                        return <Cell key={i} fill={p>=0?T.green:p>-40?T.accent:T.red} fillOpacity={0.8} />;
                      })}
                    </Bar>
                  </BarChart>
                </ResponsiveContainer>
              </div>
              <div style={{ flex:"1 1 420px", background:T.card, border:`1px solid ${T.border}`, borderRadius:16, padding:"18px 18px 10px" }}>
                <div style={{ fontSize:13, fontWeight:700, marginBottom:14 }}>Region Volume Breakdown</div>
                <ResponsiveContainer width="100%" height={200}>
                  <BarChart data={regionData} barSize={32}>
                    <XAxis dataKey="name" tick={{ fill:T.muted, fontSize:11 }} axisLine={false} tickLine={false} />
                    <YAxis tick={{ fill:T.dim, fontSize:10 }} axisLine={false} tickLine={false} tickFormatter={fmt} />
                    <Tooltip content={<CTip />} />
                    <Bar dataKey="vol" name="Volume" radius={[6,6,0,0]}>
                      {regionData.map((d,i) => {
                        const p = achPct(d.vol,d.tgt);
                        return <Cell key={i} fill={p>=0?T.green:p>-40?T.accent:T.red} fillOpacity={0.8} />;
                      })}
                    </Bar>
                  </BarChart>
                </ResponsiveContainer>
              </div>
            </div>
            <SectionCard title="Volume by City" subtitle="VOL · ACH%" style={{ marginBottom:28 }}>
              <div style={{ display:"grid", gridTemplateColumns:"repeat(auto-fill, minmax(280px, 1fr))" }}>
                {cityData.map((d,i) => <DataRow key={d.name} name={d.name} vol={d.vol} tgt={d.tgt} idx={i} />)}
              </div>
            </SectionCard>
          </>
        )}

        {/* ═══ CHANNELS TAB ═══ */}
        {tab === "channels" && (
          <div style={{ marginBottom:28 }}>
            <SectionCard title="Channel Performance" subtitle="VOL · ACH% · NSV">
              <div style={{ padding:"4px 16px" }}>
                <div style={{ display:"grid", gridTemplateColumns:"2fr 1fr 1fr 1fr 1fr", padding:"10px 0", borderBottom:`1px solid ${T.border}`, fontSize:9, fontWeight:700, letterSpacing:1, textTransform:"uppercase", color:T.dim }}>
                  <span>Channel</span><span style={{ textAlign:"right" }}>Volume</span>
                  <span style={{ textAlign:"center" }}>Vol Ach%</span><span style={{ textAlign:"right" }}>NSV</span>
                  <span style={{ textAlign:"center" }}>NSV Ach%</span>
                </div>
                {channelData.map((d,i) => {
                  const vp = achPct(d.vol,d.tgt);
                  const np = achPct(d.nsv,d.nsvTgt);
                  return (
                    <div key={d.name} style={{
                      display:"grid", gridTemplateColumns:"2fr 1fr 1fr 1fr 1fr",
                      padding:"11px 0", borderBottom:i<channelData.length-1?"1px solid rgba(255,255,255,0.03)":"none",
                      alignItems:"center",
                    }}>
                      <span style={{ fontSize:12, fontWeight:600 }}>{d.name}</span>
                      <span style={{ fontSize:12, fontWeight:600, color:T.muted, textAlign:"right" }}>{fmt(d.vol)}</span>
                      <span style={{ textAlign:"center" }}><AchBadge val={vp} /></span>
                      <span style={{ fontSize:12, fontWeight:600, color:T.muted, textAlign:"right" }}>{fmt(d.nsv)}</span>
                      <span style={{ textAlign:"center" }}><AchBadge val={np} /></span>
                    </div>
                  );
                })}
              </div>
            </SectionCard>
            <div style={{ marginTop:14, background:T.card, border:`1px solid ${T.border}`, borderRadius:16, padding:18 }}>
              <div style={{ fontSize:13, fontWeight:700, marginBottom:14 }}>Volume by Channel</div>
              <ResponsiveContainer width="100%" height={240}>
                <BarChart data={channelData} barSize={30}>
                  <XAxis dataKey="name" tick={{ fill:T.muted, fontSize:9 }} axisLine={false} tickLine={false} angle={-20} textAnchor="end" height={50} />
                  <YAxis tick={{ fill:T.dim, fontSize:10 }} axisLine={false} tickLine={false} tickFormatter={fmt} />
                  <Tooltip content={<CTip />} />
                  <Bar dataKey="vol" name="Volume" radius={[6,6,0,0]}>
                    {channelData.map((_,i) => <Cell key={i} fill={CC[i%CC.length]} fillOpacity={0.8} />)}
                  </Bar>
                </BarChart>
              </ResponsiveContainer>
            </div>
          </div>
        )}

        {/* ═══ DETAIL TAB ═══ */}
        {tab === "detail" && (
          <div style={{ marginBottom:28 }}>
            <div style={{ display:"flex", gap:20, flexWrap:"wrap", marginBottom:14, background:T.card, border:`1px solid ${T.border}`, borderRadius:14, padding:"14px 18px" }}>
              <div>
                <div style={{ fontSize:9, fontWeight:700, letterSpacing:1, textTransform:"uppercase", color:T.dim, marginBottom:6 }}>Brand</div>
                <div style={{ display:"flex", gap:5, flexWrap:"wrap" }}>
                  {allBrands.map(b => <FilterChip key={b} label={b} active={brandFilter===b} onClick={()=>setBrandFilter(b)} />)}
                </div>
              </div>
              <div>
                <div style={{ fontSize:9, fontWeight:700, letterSpacing:1, textTransform:"uppercase", color:T.dim, marginBottom:6 }}>Region</div>
                <div style={{ display:"flex", gap:5, flexWrap:"wrap" }}>
                  {allRegions.map(r => <FilterChip key={r} label={r} active={regionFilter===r} onClick={()=>setRegionFilter(r)} />)}
                </div>
              </div>
              <div>
                <div style={{ fontSize:9, fontWeight:700, letterSpacing:1, textTransform:"uppercase", color:T.dim, marginBottom:6 }}>Family</div>
                <div style={{ display:"flex", gap:5, flexWrap:"wrap" }}>
                  {allFamilies.map(f => <FilterChip key={f} label={f} active={familyFilter===f} onClick={()=>setFamilyFilter(f)} />)}
                </div>
              </div>
            </div>
            <SectionCard title="Family Volume Summary" subtitle="All families" style={{ marginBottom:14 }}>
              <div style={{ padding:"4px 16px" }}>
                <div style={{ display:"grid", gridTemplateColumns:"2fr 1fr 1fr 1fr", padding:"10px 0", borderBottom:`1px solid ${T.border}`, fontSize:9, fontWeight:700, letterSpacing:1, textTransform:"uppercase", color:T.dim }}>
                  <span>Family</span><span style={{ textAlign:"right" }}>Volume</span>
                  <span style={{ textAlign:"center" }}>Vol Ach%</span><span style={{ textAlign:"right" }}>NSV</span>
                </div>
                {familyData.map((d,i) => {
                  const vp = achPct(d.vol,d.tgt);
                  return (
                    <div key={d.name} style={{
                      display:"grid", gridTemplateColumns:"2fr 1fr 1fr 1fr",
                      padding:"10px 0", borderBottom:i<familyData.length-1?"1px solid rgba(255,255,255,0.03)":"none", alignItems:"center",
                    }}>
                      <span style={{ fontSize:12, fontWeight:600 }}>{d.name}</span>
                      <span style={{ fontSize:12, fontWeight:600, color:T.muted, textAlign:"right" }}>{fmt(d.vol)}</span>
                      <span style={{ textAlign:"center" }}><AchBadge val={vp} /></span>
                      <span style={{ fontSize:12, fontWeight:600, color:T.muted, textAlign:"right" }}>{fmt(d.nsv)}</span>
                    </div>
                  );
                })}
              </div>
            </SectionCard>
            <div style={{ background:T.card, border:`1px solid ${T.border}`, borderRadius:16, overflow:"hidden" }}>
              <div style={{ padding:"16px 20px", borderBottom:`1px solid ${T.border}`, display:"flex", justifyContent:"space-between", alignItems:"center" }}>
                <span style={{ fontSize:13, fontWeight:700 }}>Top SKU Detail</span>
                <span style={{ fontSize:11, color:T.dim }}>{filteredSku.length} items</span>
              </div>
              <div style={{ overflowX:"auto" }}>
                <table style={{ width:"100%", borderCollapse:"collapse", fontSize:12 }}>
                  <thead>
                    <tr style={{ borderBottom:`1px solid ${T.border}` }}>
                      {["SKU","Brand","Family","Region","Volume","ACH%","NSV"].map(h => (
                        <th key={h} style={{
                          padding:"11px 14px",
                          textAlign: h==="Volume"||h==="NSV"?"right":h==="ACH%"?"center":"left",
                          fontSize:9, fontWeight:700, letterSpacing:1, textTransform:"uppercase", color:T.dim,
                        }}>{h}</th>
                      ))}
                    </tr>
                  </thead>
                  <tbody>
                    {filteredSku.map((s,i) => {
                      const vp = achPct(s.vol,s.tgt);
                      return (
                        <tr key={i} style={{
                          borderBottom:"1px solid rgba(255,255,255,0.03)",
                          background:i%2===0?"transparent":"rgba(255,255,255,0.015)",
                        }}>
                          <td style={{ padding:"10px 14px", fontWeight:600, direction:"rtl", textAlign:"left" }}>{s.sku}</td>
                          <td style={{ padding:"10px 14px", color:T.muted }}>{s.brand}</td>
                          <td style={{ padding:"10px 14px", color:T.muted }}>{s.family}</td>
                          <td style={{ padding:"10px 14px", color:T.muted }}>{s.region}</td>
                          <td style={{ padding:"10px 14px", textAlign:"right", fontWeight:600 }}>{fmt(s.vol)}</td>
                          <td style={{ padding:"10px 14px", textAlign:"center" }}><AchBadge val={vp} /></td>
                          <td style={{ padding:"10px 14px", textAlign:"right", fontWeight:600, color:T.muted }}>{fmt(s.nsv)}</td>
                        </tr>
                      );
                    })}
                  </tbody>
                </table>
              </div>
            </div>
          </div>
        )}

        <div style={{ textAlign:"center", padding:"18px 0 28px", fontSize:10, color:T.dim, borderTop:`1px solid ${T.border}` }}>
          Performance Intelligence · {META.monthYear} · Data as of {META.reportDay}
        </div>
      </div>
    </div>
  );
}
