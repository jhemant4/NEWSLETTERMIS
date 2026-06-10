import { useState, useRef, useCallback } from "react";
import * as XLSX from "xlsx";
import {
  BarChart, Bar, LineChart, Line, XAxis, YAxis, CartesianGrid,
  Tooltip, Legend, ResponsiveContainer, ComposedChart, Area,
  RadialBarChart, RadialBar, Cell, PieChart, Pie
} from "recharts";

// ─── BRAND CONFIG (swap logo URL and testimonial here monthly) ────────────────
const BRAND = {
  logo: null, // Set to a URL string to show logo, e.g. "https://..."
  primaryColor: "#1A3A5C",
  accentColor: "#E8A020",
  successColor: "#16A34A",
  warningColor: "#DC2626",
  dsaName: "",
};

const CBO_TESTIMONIAL = {
  name: "Syed Imtiaz Ahmed",
  title: "Chief Business Officer",
  message: `Dear Partners,

It is with immense pride that I reflect on the journey we've undertaken together this quarter. The numbers speak for themselves — but behind every digit is a team that refused to settle for ordinary.

Q4 FY'26 was a testament to what focused execution looks like. We closed the year with extraordinary momentum, and the early signals from Q1 FY'27 confirm that this is not a peak — it is a new baseline.

To every business head, every field executive, and every partner who pushed boundaries: this newsletter is a celebration of your work. Let us carry this energy into the months ahead, staying hungry, staying disciplined, and staying connected to the people we serve.

Together, we are building something that will define the next chapter of this organisation.`,
  month: "June 2026",
};

// ─── 6-MONTH SCOPE: Q4 FY26 (Jan/Feb/Mar) + Q1 FY27 (Apr/May) ───────────────
const SIX_MONTHS = ["Jan", "Feb", "Mar", "Apr'26", "May'26"];
const SIX_MONTHS_LABELS = ["Jan '26", "Feb '26", "Mar '26", "Apr '26", "May '26"];
const SIX_MONTHS_SHORT = ["Jan", "Feb", "Mar", "Apr", "May"];

// ─── PARSE EXCEL ─────────────────────────────────────────────────────────────
function parseExcel(buffer) {
  const wb = XLSX.read(buffer, { type: "array" });
  const data = {};

  // AOP and Contest
  const aopWs = wb.Sheets["AOP and Contest Update"];
  if (aopWs) {
    const rows = XLSX.utils.sheet_to_json(aopWs, { header: 1, defval: null });
    const dsaName = rows[3]?.[0] || "DSA Partner";
    const fy26 = { aop1: rows[3]?.[1], aop2: rows[3]?.[2], actual: rows[3]?.[3] };
    const jfm = { k1: rows[8]?.[1], k2: rows[8]?.[2], actual: rows[8]?.[3] };
    const shikhar = { k1: rows[8]?.[6], k2: rows[8]?.[7], actual: rows[8]?.[8] };
    const fy27ytd = { apr: rows[13]?.[1], may: rows[13]?.[2], ytd: rows[13]?.[3] };
    const aopBudget = { aop1: rows[14]?.[1], aop2: rows[14]?.[2] };
    data.aop = { dsaName, fy26, jfm, shikhar, fy27ytd, aopBudget };
  }

  // Business Heads
  const bhWs = wb.Sheets["DSA Business Heads"];
  if (bhWs) {
    const rows = XLSX.utils.sheet_to_json(bhWs, { header: 1, defval: null });
    const heads = [];
    for (let i = 1; i < rows.length; i++) {
      if (rows[i][0] && typeof rows[i][0] === "string" && rows[i][3]) {
        heads.push({ name: rows[i][0], hl: rows[i][1] || 0, msme: rows[i][2] || 0, total: rows[i][3] });
      }
    }
    data.businessHeads = heads;
  }

  // Biz Trend — extract 6 months
  const btWs = wb.Sheets["Biz Trend"];
  if (btWs) {
    const rows = XLSX.utils.sheet_to_json(btWs, { header: 1, defval: null });
    const monthMap = {};
    for (let i = 2; i < rows.length; i++) {
      if (rows[i][0]) monthMap[rows[i][0]] = { fy25: rows[i][1], fy26: rows[i][2], fy27: rows[i][3] };
    }
    // Q4 FY26: Jan, Feb, Mar (fy26 column) | Q1 FY27: Apr, May (fy27 column)
    data.bizTrend = [
      { month: "Jan '26", value: monthMap["Jan"]?.fy26 || 0 },
      { month: "Feb '26", value: monthMap["Feb"]?.fy26 || 0 },
      { month: "Mar '26", value: monthMap["Mar"]?.fy26 || 0 },
      { month: "Apr '26", value: monthMap["Apr"]?.fy27 || 0 },
      { month: "May '26", value: monthMap["May"]?.fy27 || 0 },
    ];
  }

  // Growth in HL and LAP — 6 months
  const growthWs = wb.Sheets["Growth in HL and LAP"];
  if (growthWs) {
    const rows = XLSX.utils.sheet_to_json(growthWs, { header: 1, defval: null });
    const monthMap = {};
    for (let i = 2; i < rows.length; i++) {
      if (rows[i][0] && typeof rows[i][0] === "string") {
        monthMap[rows[i][0]] = {
          hlFy25: rows[i][1], hlFy26: rows[i][2],
          lapFy25: rows[i][7], lapFy26: rows[i][8],
          totalFy25: rows[i][13], totalFy26: rows[i][14],
        };
      }
    }
    data.growth = [
      { month: "Jan '26", hl: monthMap["Jan"]?.hlFy26 || 0, lap: monthMap["Jan"]?.lapFy26 || 0, hlPrev: monthMap["Jan"]?.hlFy25 || 0, lapPrev: monthMap["Jan"]?.lapFy25 || 0 },
      { month: "Feb '26", hl: monthMap["Feb"]?.hlFy26 || 0, lap: monthMap["Feb"]?.lapFy26 || 0, hlPrev: monthMap["Feb"]?.hlFy25 || 0, lapPrev: monthMap["Feb"]?.lapFy25 || 0 },
      { month: "Mar '26", hl: monthMap["Mar"]?.hlFy26 || 0, lap: monthMap["Mar"]?.lapFy26 || 0, hlPrev: monthMap["Mar"]?.hlFy25 || 0, lapPrev: monthMap["Mar"]?.lapFy25 || 0 },
      { month: "Apr '26", hl: monthMap["Apr"]?.hlFy26 || 0, lap: monthMap["Apr"]?.lapFy26 || 0, hlPrev: monthMap["Apr"]?.hlFy25 || 0, lapPrev: monthMap["Apr"]?.lapFy25 || 0 },
      { month: "May '26", hl: monthMap["May"]?.hlFy26 || 0, lap: monthMap["May"]?.lapFy26 || 0, hlPrev: monthMap["May"]?.hlFy25 || 0, lapPrev: monthMap["May"]?.lapFy25 || 0 },
    ];
  }

  // Branch Login & Disb — 6 months
  const loginWs = wb.Sheets["Branch Login and Disb Actv"];
  if (loginWs) {
    const rows = XLSX.utils.sheet_to_json(loginWs, { header: 1, defval: null });
    const monthMap = {};
    for (let i = 2; i < rows.length; i++) {
      if (rows[i][0]) monthMap[String(rows[i][0])] = { login: rows[i][1], disb: rows[i][2] };
    }
    data.loginDisb = [
      { month: "Jan '26", login: monthMap["Jan"]?.login || 0, disb: monthMap["Jan"]?.disb || 0 },
      { month: "Feb '26", login: monthMap["Feb"]?.login || 0, disb: monthMap["Feb"]?.disb || 0 },
      { month: "Mar '26", login: monthMap["Mar"]?.login || 0, disb: monthMap["Mar"]?.disb || 0 },
      { month: "Apr '26", login: monthMap["Apr'26"]?.login || 0, disb: monthMap["Apr'26"]?.disb || 0 },
      { month: "May '26", login: monthMap["May'26"]?.login || 0, disb: monthMap["May'26"]?.disb || 0 },
    ];
  }

  // HV Disb — 6 months (Jan–May from FY26 data)
  const hvWs = wb.Sheets["HV Disb Contri"];
  if (hvWs) {
    const rows = XLSX.utils.sheet_to_json(hvWs, { header: 1, defval: null });
    const monthMap = {};
    for (let i = 2; i < rows.length; i++) {
      if (rows[i][0]) monthMap[rows[i][0]] = { count: rows[i][1], value: rows[i][2] };
    }
    data.hvDisb = [
      { month: "Jan '26", count: monthMap["Jan"]?.count || 0, value: monthMap["Jan"]?.value || 0 },
      { month: "Feb '26", count: monthMap["Feb"]?.count || 0, value: monthMap["Feb"]?.value || 0 },
      { month: "Mar '26", count: monthMap["Mar"]?.count || 0, value: monthMap["Mar"]?.value || 0 },
      { month: "Apr '26", count: monthMap["Apr"]?.count || 0, value: monthMap["Apr"]?.value || 0 },
      { month: "May '26", count: monthMap["May"]?.count || 0, value: monthMap["May"]?.value || 0 },
    ];
  }

  // Visits — 6 months
  const visitWs = wb.Sheets["Visits"];
  if (visitWs) {
    const rows = XLSX.utils.sheet_to_json(visitWs, { header: 1, defval: null });
    const monthMap = {};
    for (let i = 2; i < rows.length; i++) {
      if (rows[i][0]) monthMap[rows[i][0]] = { fy25: rows[i][1], fy26: rows[i][2], fy27: rows[i][3] };
    }
    data.visits = [
      { month: "Jan '26", visits: monthMap["Jan"]?.fy26 || 0 },
      { month: "Feb '26", visits: monthMap["Feb"]?.fy26 || 0 },
      { month: "Mar '26", visits: monthMap["Mar"]?.fy26 || 0 },
      { month: "Apr '26", visits: monthMap["Apr"]?.fy27 || 0 },
      { month: "May '26", visits: monthMap["May"]?.fy27 || 0 },
    ];
  }

  // CH Tier A/B vs C/D/E — 6 months
  const chWs = wb.Sheets["CH in C,D,E"];
  if (chWs) {
    const rows = XLSX.utils.sheet_to_json(chWs, { header: 1, defval: null });
    const monthMap = {};
    for (let i = 2; i < rows.length; i++) {
      if (rows[i][0] && typeof rows[i][0] === "string") {
        monthMap[rows[i][0]] = { abCount: rows[i][1], abAmt: rows[i][2], cdeCount: rows[i][3], cdeAmt: rows[i][4] };
      }
    }
    data.chTier = [
      { month: "Jan '26", tierAB: monthMap["Jan"]?.abAmt || 0, tierCDE: monthMap["Jan"]?.cdeAmt || 0 },
      { month: "Feb '26", tierAB: monthMap["Feb"]?.abAmt || 0, tierCDE: monthMap["Feb"]?.cdeAmt || 0 },
      { month: "Mar '26", tierAB: monthMap["Mar"]?.abAmt || 0, tierCDE: monthMap["Mar"]?.cdeAmt || 0 },
      { month: "Apr '26", tierAB: monthMap["Apr"]?.abAmt || 0, tierCDE: monthMap["Apr"]?.cdeAmt || 0 },
      { month: "May '26", tierAB: monthMap["May"]?.abAmt || 0, tierCDE: monthMap["May"]?.cdeAmt || 0 },
    ];
  }

  // Top Locations
  const locWs = wb.Sheets["Top 15 Locations"];
  if (locWs) {
    const rows = XLSX.utils.sheet_to_json(locWs, { header: 1, defval: null });
    const locs = [];
    for (let i = 1; i < rows.length; i++) {
      if (rows[i][0] && rows[i][1] && rows[i][2]) {
        locs.push({ state: rows[i][0], city: rows[i][1], amount: rows[i][2] });
      }
    }
    data.locations = locs;
  }

  // FY27 AOP Targets
  const aopTgtWs = wb.Sheets["FY'27 AOP Targets"];
  if (aopTgtWs) {
    const rows = XLSX.utils.sheet_to_json(aopTgtWs, { header: 1, defval: null });
    if (rows[2]) {
      // headers in row 1: DSA, AOP1, AOP2, Apr, May, Jun ...
      data.fy27Targets = {
        aop1Annual: rows[2][1],
        aop2Annual: rows[2][2],
        monthly: [
          { month: "Apr '26", aop1: rows[2][3], aop2: rows[2][15] },
          { month: "May '26", aop1: rows[2][4], aop2: rows[2][16] },
          { month: "Jun '26", aop1: rows[2][5], aop2: rows[2][17] },
        ],
      };
    }
  }

  return data;
}

// ─── UTILITY ─────────────────────────────────────────────────────────────────
const fmt = (n, dec = 1) => n ? `₹${Number(n).toFixed(dec)}Cr` : "—";
const fmtN = (n) => n ? Number(n).toFixed(1) : "—";
const pct = (a, b) => b ? `${(((a - b) / b) * 100).toFixed(1)}%` : "—";
const sum = (arr, key) => arr.reduce((s, r) => s + (r[key] || 0), 0);

const COLORS = ["#1A3A5C", "#E8A020", "#16A34A", "#7C3AED", "#DC2626", "#0EA5E9", "#F59E0B", "#10B981"];

// ─── REUSABLE COMPONENTS ─────────────────────────────────────────────────────
const KPICard = ({ label, value, sub, color = "#1A3A5C", trend }) => (
  <div style={{
    background: "#fff", borderRadius: 12, padding: "18px 20px",
    borderLeft: `4px solid ${color}`, boxShadow: "0 2px 12px rgba(0,0,0,0.07)",
    minWidth: 0,
  }}>
    <div style={{ fontSize: 11, color: "#64748B", fontWeight: 600, textTransform: "uppercase", letterSpacing: "0.06em", marginBottom: 6 }}>{label}</div>
    <div style={{ fontSize: 26, fontWeight: 800, color: "#0F172A", lineHeight: 1 }}>{value}</div>
    {sub && <div style={{ fontSize: 12, color: "#94A3B8", marginTop: 5 }}>{sub}</div>}
    {trend && <div style={{ fontSize: 12, color: trend.startsWith("+") ? "#16A34A" : "#DC2626", marginTop: 4, fontWeight: 600 }}>{trend}</div>}
  </div>
);

const SectionHeader = ({ icon, title, subtitle, accent = "#E8A020" }) => (
  <div style={{ marginBottom: 24, paddingBottom: 14, borderBottom: `2px solid ${accent}` }}>
    <div style={{ display: "flex", alignItems: "center", gap: 10 }}>
      <span style={{ fontSize: 22 }}>{icon}</span>
      <div>
        <h2 style={{ margin: 0, fontSize: 20, fontWeight: 800, color: "#1A3A5C", letterSpacing: "-0.02em" }}>{title}</h2>
        {subtitle && <p style={{ margin: "3px 0 0", fontSize: 13, color: "#64748B" }}>{subtitle}</p>}
      </div>
    </div>
  </div>
);

const ChartCard = ({ title, children, fullWidth }) => (
  <div style={{
    background: "#fff", borderRadius: 12, padding: "20px 20px 12px",
    boxShadow: "0 2px 12px rgba(0,0,0,0.07)",
    gridColumn: fullWidth ? "1 / -1" : undefined,
  }}>
    <div style={{ fontSize: 12, fontWeight: 700, color: "#475569", textTransform: "uppercase", letterSpacing: "0.07em", marginBottom: 14 }}>{title}</div>
    {children}
  </div>
);

// ─── SECTIONS ─────────────────────────────────────────────────────────────────

function LeadersDeskSection({ dsaName }) {
  return (
    <div style={{ maxWidth: 860, margin: "0 auto" }}>
      <SectionHeader icon="✉️" title="From the Leader's Desk" subtitle={`A message to our valued partner — ${dsaName}`} />
      <div style={{
        background: "linear-gradient(135deg, #1A3A5C 0%, #0F2744 100%)",
        borderRadius: 16, padding: "40px 48px", color: "#fff",
        position: "relative", overflow: "hidden",
      }}>
        {/* Decorative circles */}
        <div style={{ position: "absolute", top: -40, right: -40, width: 180, height: 180, borderRadius: "50%", background: "rgba(232,160,32,0.12)" }} />
        <div style={{ position: "absolute", bottom: -20, left: -20, width: 120, height: 120, borderRadius: "50%", background: "rgba(255,255,255,0.05)" }} />

        <div style={{ display: "flex", gap: 36, alignItems: "flex-start", position: "relative" }}>
          {/* Avatar */}
          <div style={{ flexShrink: 0 }}>
            <div style={{
              width: 80, height: 80, borderRadius: "50%",
              background: "linear-gradient(135deg, #E8A020, #F59E0B)",
              display: "flex", alignItems: "center", justifyContent: "center",
              fontSize: 28, fontWeight: 800, color: "#1A3A5C",
              border: "3px solid rgba(255,255,255,0.2)",
            }}>
              {CBO_TESTIMONIAL.name.split(" ").map(w => w[0]).join("").slice(0, 2)}
            </div>
            <div style={{ textAlign: "center", marginTop: 8 }}>
              <div style={{ fontSize: 11, fontWeight: 700, color: "#E8A020" }}>CBO</div>
            </div>
          </div>

          {/* Message */}
          <div style={{ flex: 1 }}>
            <div style={{ fontSize: 13, color: "#94A3B8", marginBottom: 16, fontStyle: "italic" }}>
              {CBO_TESTIMONIAL.month} Edition
            </div>
            {CBO_TESTIMONIAL.message.split("\n\n").map((para, i) => (
              <p key={i} style={{
                margin: "0 0 14px", fontSize: 14.5, lineHeight: 1.75,
                color: i === 0 ? "#E8A020" : "rgba(255,255,255,0.9)",
                fontWeight: i === 0 ? 600 : 400,
              }}>{para}</p>
            ))}
            <div style={{ marginTop: 24, borderTop: "1px solid rgba(255,255,255,0.15)", paddingTop: 16 }}>
              <div style={{ fontSize: 16, fontWeight: 800, color: "#fff" }}>{CBO_TESTIMONIAL.name}</div>
              <div style={{ fontSize: 12, color: "#94A3B8", marginTop: 3 }}>{CBO_TESTIMONIAL.title}</div>
            </div>
          </div>
        </div>
      </div>

      {/* Quote highlight */}
      <div style={{
        marginTop: 20, padding: "16px 24px",
        background: "linear-gradient(90deg, #FFF7ED, #FFFBF5)",
        borderLeft: "4px solid #E8A020", borderRadius: "0 10px 10px 0",
      }}>
        <p style={{ margin: 0, fontSize: 14, fontStyle: "italic", color: "#92400E", fontWeight: 500 }}>
          "This is not a peak — it is a new baseline. Let us carry this energy into the months ahead."
        </p>
      </div>
    </div>
  );
}

function WhatWentWellSection({ data }) {
  const { aop, businessHeads, growth, bizTrend } = data;

  // AOP achievement %
  const fy26Pct = aop?.fy26 ? ((aop.fy26.actual / aop.fy26.aop2) * 100).toFixed(1) : 0;
  const jfmPct = aop?.jfm ? ((aop.jfm.actual / aop.jfm.k2) * 100).toFixed(1) : 0;
  const shikharPct = aop?.shikhar ? ((aop.shikhar.actual / aop.shikhar.k2) * 100).toFixed(1) : 0;

  const lapGrowthData = growth?.map(g => ({
    month: g.month,
    "LAP FY'26": +g.lap.toFixed(1),
    "LAP FY'25": +g.lapPrev.toFixed(1),
  })) || [];

  const contestData = [
    { name: "JFM Contest", target: aop?.jfm?.k2 || 0, actual: +(aop?.jfm?.actual || 0).toFixed(1) },
    { name: "Shikhar Contest", target: aop?.shikhar?.k2 || 0, actual: +(aop?.shikhar?.actual || 0).toFixed(1) },
  ];

  return (
    <div>
      <SectionHeader icon="🏆" title="What Went Well" subtitle="Celebrating wins across AOP, contests & product performance" accent="#16A34A" />

      {/* AOP KPIs */}
      <div style={{ display: "grid", gridTemplateColumns: "repeat(4, 1fr)", gap: 14, marginBottom: 24 }}>
        <KPICard label="FY'26 Actual" value={fmt(aop?.fy26?.actual)} sub={`Target: ${fmt(aop?.fy26?.aop2)}`} color="#16A34A" trend={`+${fy26Pct}% of AOP`} />
        <KPICard label="JFM Contest" value={fmt(aop?.jfm?.actual)} sub={`Kicker: ${fmt(aop?.jfm?.k2)}`} color="#E8A020" trend={`${jfmPct}% achieved`} />
        <KPICard label="Shikhar Contest" value={fmt(aop?.shikhar?.actual)} sub={`Kicker: ${fmt(aop?.shikhar?.k2)}`} color="#7C3AED" trend={`${shikharPct}% achieved`} />
        <KPICard label="FY'27 YTD" value={fmt(aop?.fy27ytd?.ytd)} sub="Apr + May '26" color="#0EA5E9" trend={`Budget: ${fmt(aop?.aopBudget?.aop1)}`} />
      </div>

      <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 18, marginBottom: 24 }}>
        {/* Contest performance */}
        <ChartCard title="Contest Achievement vs Target (₹ Cr)">
          <ResponsiveContainer width="100%" height={220}>
            <BarChart data={contestData} barCategoryGap="30%">
              <CartesianGrid strokeDasharray="3 3" stroke="#F1F5F9" />
              <XAxis dataKey="name" tick={{ fontSize: 12 }} />
              <YAxis tick={{ fontSize: 11 }} />
              <Tooltip formatter={(v) => `₹${v} Cr`} />
              <Legend />
              <Bar dataKey="target" fill="#CBD5E1" name="Target" radius={[4, 4, 0, 0]} />
              <Bar dataKey="actual" fill="#16A34A" name="Actual" radius={[4, 4, 0, 0]} />
            </BarChart>
          </ResponsiveContainer>
        </ChartCard>

        {/* LAP Growth */}
        <ChartCard title="LAP Product Growth — 6 Month Trend (₹ Cr)">
          <ResponsiveContainer width="100%" height={220}>
            <ComposedChart data={lapGrowthData}>
              <CartesianGrid strokeDasharray="3 3" stroke="#F1F5F9" />
              <XAxis dataKey="month" tick={{ fontSize: 10 }} />
              <YAxis tick={{ fontSize: 11 }} />
              <Tooltip formatter={(v) => `₹${v} Cr`} />
              <Legend />
              <Bar dataKey="LAP FY'25" fill="#CBD5E1" radius={[3, 3, 0, 0]} />
              <Bar dataKey="LAP FY'26" fill="#7C3AED" radius={[3, 3, 0, 0]} />
              <Line type="monotone" dataKey="LAP FY'26" stroke="#E8A020" strokeWidth={2} dot={false} />
            </ComposedChart>
          </ResponsiveContainer>
        </ChartCard>
      </div>

      {/* Business Heads Leaderboard */}
      <ChartCard title="🎖 Celebrating DSA Business Heads — Top Contributors (₹ Cr)" fullWidth>
        <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 20 }}>
          <div>
            {businessHeads?.slice(0, 6).map((bh, i) => (
              <div key={i} style={{
                display: "flex", alignItems: "center", gap: 12, padding: "10px 0",
                borderBottom: "1px solid #F1F5F9",
              }}>
                <div style={{
                  width: 32, height: 32, borderRadius: "50%", flexShrink: 0,
                  background: i === 0 ? "#E8A020" : i === 1 ? "#94A3B8" : i === 2 ? "#CD7F32" : "#EFF6FF",
                  display: "flex", alignItems: "center", justifyContent: "center",
                  fontSize: 13, fontWeight: 800,
                  color: i < 3 ? "#fff" : "#1A3A5C",
                }}>
                  {i === 0 ? "🥇" : i === 1 ? "🥈" : i === 2 ? "🥉" : i + 1}
                </div>
                <div style={{ flex: 1, minWidth: 0 }}>
                  <div style={{ fontSize: 13, fontWeight: 600, color: "#0F172A", whiteSpace: "nowrap", overflow: "hidden", textOverflow: "ellipsis" }}>{bh.name}</div>
                  <div style={{ fontSize: 11, color: "#64748B" }}>HL: ₹{fmtN(bh.hl)}Cr &nbsp;|&nbsp; MSME: ₹{fmtN(bh.msme)}Cr</div>
                </div>
                <div style={{ fontSize: 15, fontWeight: 800, color: "#1A3A5C", whiteSpace: "nowrap" }}>₹{fmtN(bh.total)}Cr</div>
              </div>
            ))}
          </div>
          <div>
            <ResponsiveContainer width="100%" height={240}>
              <BarChart data={businessHeads?.slice(0, 6).map(b => ({ name: b.name.split(" ")[0], HL: +fmtN(b.hl), MSME: +fmtN(b.msme) }))} layout="vertical" barCategoryGap="20%">
                <CartesianGrid strokeDasharray="3 3" stroke="#F1F5F9" />
                <XAxis type="number" tick={{ fontSize: 10 }} />
                <YAxis type="category" dataKey="name" tick={{ fontSize: 11 }} width={60} />
                <Tooltip formatter={(v) => `₹${v} Cr`} />
                <Legend />
                <Bar dataKey="HL" fill="#1A3A5C" stackId="a" radius={[0, 0, 0, 0]} />
                <Bar dataKey="MSME" fill="#E8A020" stackId="a" radius={[0, 3, 3, 0]} />
              </BarChart>
            </ResponsiveContainer>
          </div>
        </div>
      </ChartCard>
    </div>
  );
}

function WhatCouldBeBetterSection({ data }) {
  const { loginDisb, growth, hvDisb, chTier } = data;

  const hlGrowthData = growth?.map(g => ({
    month: g.month,
    "HL FY'26": +g.hl.toFixed(1),
    "HL FY'25": +g.hlPrev.toFixed(1),
    "Growth %": +(((g.hl - g.hlPrev) / g.hlPrev) * 100).toFixed(1),
  })) || [];

  const convRate = loginDisb?.map(d => ({
    month: d.month,
    "Conversion %": d.login > 0 ? +((d.disb / d.login) * 100).toFixed(1) : 0,
    Login: d.login,
    Disb: d.disb,
  })) || [];

  return (
    <div>
      <SectionHeader icon="📈" title="What Could Be Better" subtitle="Improvement areas across 6 months — Q4 FY'26 + Q1 FY'27" accent="#DC2626" />

      <div style={{ display: "grid", gridTemplateColumns: "repeat(4, 1fr)", gap: 14, marginBottom: 24 }}>
        <KPICard label="6M Total Logins" value={sum(loginDisb || [], "login")} sub="Branch activations" color="#0EA5E9" />
        <KPICard label="6M Total Disb" value={sum(loginDisb || [], "disb")} sub="Sanctioned cases" color="#E8A020" />
        <KPICard label="Avg Conversion" value={`${(loginDisb?.reduce((s, d) => s + (d.login > 0 ? (d.disb / d.login) * 100 : 0), 0) / (loginDisb?.length || 1)).toFixed(1)}%`} sub="Login → Disbursal" color="#DC2626" />
        <KPICard label="HV Disbursals" value={sum(hvDisb || [], "count")} sub=">₹1Cr cases (6M)" color="#7C3AED" />
      </div>

      <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 18, marginBottom: 18 }}>
        {/* Branch Login vs Disb */}
        <ChartCard title="Branch Login & Disbursal Activation">
          <ResponsiveContainer width="100%" height={210}>
            <ComposedChart data={loginDisb}>
              <CartesianGrid strokeDasharray="3 3" stroke="#F1F5F9" />
              <XAxis dataKey="month" tick={{ fontSize: 10 }} />
              <YAxis tick={{ fontSize: 11 }} />
              <Tooltip />
              <Legend />
              <Bar dataKey="login" fill="#1A3A5C" name="Logins" radius={[4, 4, 0, 0]} />
              <Bar dataKey="disb" fill="#E8A020" name="Disbursals" radius={[4, 4, 0, 0]} />
              <Line type="monotone" dataKey="login" stroke="#0EA5E9" strokeWidth={2} dot={{ r: 3 }} name="Login Trend" />
            </ComposedChart>
          </ResponsiveContainer>
        </ChartCard>

        {/* Conversion Rate */}
        <ChartCard title="Conversion Rate — Login to Disbursal (%)">
          <ResponsiveContainer width="100%" height={210}>
            <ComposedChart data={convRate}>
              <CartesianGrid strokeDasharray="3 3" stroke="#F1F5F9" />
              <XAxis dataKey="month" tick={{ fontSize: 10 }} />
              <YAxis tick={{ fontSize: 11 }} domain={[0, 100]} unit="%" />
              <Tooltip formatter={(v, n) => n === "Conversion %" ? `${v}%` : v} />
              <Area type="monotone" dataKey="Conversion %" fill="#FEF3C7" stroke="#E8A020" strokeWidth={2} />
              <Line type="monotone" dataKey="Conversion %" stroke="#DC2626" strokeWidth={2.5} dot={{ r: 4, fill: "#DC2626" }} />
            </ComposedChart>
          </ResponsiveContainer>
        </ChartCard>

        {/* YOY HL Growth */}
        <ChartCard title="YOY Growth — HL Product (₹ Cr)">
          <ResponsiveContainer width="100%" height={210}>
            <ComposedChart data={hlGrowthData}>
              <CartesianGrid strokeDasharray="3 3" stroke="#F1F5F9" />
              <XAxis dataKey="month" tick={{ fontSize: 10 }} />
              <YAxis yAxisId="left" tick={{ fontSize: 11 }} />
              <YAxis yAxisId="right" orientation="right" tick={{ fontSize: 10 }} unit="%" />
              <Tooltip />
              <Legend />
              <Bar yAxisId="left" dataKey="HL FY'25" fill="#E2E8F0" radius={[3, 3, 0, 0]} />
              <Bar yAxisId="left" dataKey="HL FY'26" fill="#1A3A5C" radius={[3, 3, 0, 0]} />
              <Line yAxisId="right" type="monotone" dataKey="Growth %" stroke="#E8A020" strokeWidth={2} dot={{ r: 3 }} />
            </ComposedChart>
          </ResponsiveContainer>
        </ChartCard>

        {/* High Value Disb */}
        <ChartCard title="High Value Disbursement Contribution (>₹1Cr)">
          <ResponsiveContainer width="100%" height={210}>
            <ComposedChart data={hvDisb}>
              <CartesianGrid strokeDasharray="3 3" stroke="#F1F5F9" />
              <XAxis dataKey="month" tick={{ fontSize: 10 }} />
              <YAxis yAxisId="left" tick={{ fontSize: 11 }} />
              <YAxis yAxisId="right" orientation="right" tick={{ fontSize: 10 }} />
              <Tooltip />
              <Legend />
              <Bar yAxisId="left" dataKey="value" fill="#7C3AED" name="Value (₹Cr)" radius={[4, 4, 0, 0]} />
              <Line yAxisId="right" type="monotone" dataKey="count" stroke="#E8A020" strokeWidth={2} dot={{ r: 4 }} name="Count" />
            </ComposedChart>
          </ResponsiveContainer>
        </ChartCard>
      </div>

      {/* Tier C/D/E */}
      <ChartCard title="Tier C, D & E Branches — Cheque Handover vs Tier A & B (₹ Cr)" fullWidth>
        <div style={{ display: "grid", gridTemplateColumns: "2fr 1fr", gap: 24, alignItems: "center" }}>
          <ResponsiveContainer width="100%" height={220}>
            <BarChart data={chTier} barCategoryGap="25%">
              <CartesianGrid strokeDasharray="3 3" stroke="#F1F5F9" />
              <XAxis dataKey="month" tick={{ fontSize: 10 }} />
              <YAxis tick={{ fontSize: 11 }} />
              <Tooltip formatter={(v) => `₹${v.toFixed(1)} Cr`} />
              <Legend />
              <Bar dataKey="tierAB" fill="#1A3A5C" name="Tier A & B" radius={[3, 3, 0, 0]} />
              <Bar dataKey="tierCDE" fill="#DC2626" name="Tier C/D/E" radius={[3, 3, 0, 0]} />
            </BarChart>
          </ResponsiveContainer>
          <div>
            {(() => {
              const totalAB = sum(chTier || [], "tierAB");
              const totalCDE = sum(chTier || [], "tierCDE");
              const total = totalAB + totalCDE;
              return (
                <div>
                  <div style={{ marginBottom: 12 }}>
                    <div style={{ fontSize: 12, color: "#64748B", marginBottom: 4 }}>Tier A & B Share</div>
                    <div style={{ fontSize: 22, fontWeight: 800, color: "#1A3A5C" }}>{total > 0 ? ((totalAB / total) * 100).toFixed(1) : 0}%</div>
                    <div style={{ fontSize: 12, color: "#64748B" }}>₹{totalAB.toFixed(1)} Cr</div>
                  </div>
                  <div style={{ width: "100%", height: 8, background: "#F1F5F9", borderRadius: 4, overflow: "hidden", marginBottom: 12 }}>
                    <div style={{ width: `${total > 0 ? (totalAB / total) * 100 : 0}%`, height: "100%", background: "#1A3A5C", borderRadius: 4 }} />
                  </div>
                  <div style={{ marginBottom: 12 }}>
                    <div style={{ fontSize: 12, color: "#64748B", marginBottom: 4 }}>Tier C/D/E Share</div>
                    <div style={{ fontSize: 22, fontWeight: 800, color: "#DC2626" }}>{total > 0 ? ((totalCDE / total) * 100).toFixed(1) : 0}%</div>
                    <div style={{ fontSize: 12, color: "#64748B" }}>₹{totalCDE.toFixed(1)} Cr</div>
                  </div>
                  <div style={{ padding: "10px 14px", background: "#FFF1F2", borderRadius: 8, fontSize: 12, color: "#991B1B" }}>
                    ⚠️ Tier C/D/E activation needs focus
                  </div>
                </div>
              );
            })()}
          </div>
        </div>
      </ChartCard>
    </div>
  );
}

function DisbursalMarketSection({ data }) {
  const { bizTrend, growth } = data;

  const overallData = bizTrend?.map(d => ({ ...d, prev: 0 })) || [];

  const hlLapData = growth?.map(g => ({
    month: g.month,
    HL: +g.hl.toFixed(1),
    LAP: +g.lap.toFixed(1),
    Total: +(g.hl + g.lap).toFixed(1),
  })) || [];

  const totalHL = sum(growth || [], "hl");
  const totalLAP = sum(growth || [], "lap");

  return (
    <div>
      <SectionHeader icon="📊" title="Disbursal Market Share & Growth" subtitle="HL & LAP risk-adjusted performance • Archana's Section" accent="#7C3AED" />

      <div style={{ display: "grid", gridTemplateColumns: "repeat(4, 1fr)", gap: 14, marginBottom: 24 }}>
        <KPICard label="6M HL Disbursal" value={`₹${totalHL.toFixed(1)}Cr`} color="#1A3A5C" />
        <KPICard label="6M LAP Disbursal" value={`₹${totalLAP.toFixed(1)}Cr`} color="#7C3AED" />
        <KPICard label="HL : LAP Mix" value={`${((totalHL / (totalHL + totalLAP)) * 100).toFixed(0)}:${((totalLAP / (totalHL + totalLAP)) * 100).toFixed(0)}`} sub="Portfolio balance" color="#E8A020" />
        <KPICard label="6M Total Volume" value={`₹${(totalHL + totalLAP).toFixed(1)}Cr`} color="#16A34A" />
      </div>

      <div style={{ display: "grid", gridTemplateColumns: "3fr 2fr", gap: 18, marginBottom: 18 }}>
        <ChartCard title="Overall Disbursal Trend — 6 Months (₹ Cr)">
          <ResponsiveContainer width="100%" height={230}>
            <ComposedChart data={bizTrend}>
              <defs>
                <linearGradient id="disbGrad" x1="0" y1="0" x2="0" y2="1">
                  <stop offset="5%" stopColor="#1A3A5C" stopOpacity={0.2} />
                  <stop offset="95%" stopColor="#1A3A5C" stopOpacity={0} />
                </linearGradient>
              </defs>
              <CartesianGrid strokeDasharray="3 3" stroke="#F1F5F9" />
              <XAxis dataKey="month" tick={{ fontSize: 10 }} />
              <YAxis tick={{ fontSize: 11 }} />
              <Tooltip formatter={(v) => `₹${v.toFixed(1)} Cr`} />
              <Area type="monotone" dataKey="value" fill="url(#disbGrad)" stroke="#1A3A5C" strokeWidth={0} />
              <Line type="monotone" dataKey="value" stroke="#1A3A5C" strokeWidth={3} dot={{ r: 5, fill: "#E8A020", strokeWidth: 2, stroke: "#fff" }} name="Disbursal" />
            </ComposedChart>
          </ResponsiveContainer>
        </ChartCard>

        {/* HL vs LAP Pie */}
        <ChartCard title="Portfolio Mix — HL vs LAP">
          <div style={{ display: "flex", flexDirection: "column", alignItems: "center", justifyContent: "center", height: 230 }}>
            <ResponsiveContainer width="100%" height={170}>
              <PieChart>
                <Pie data={[{ name: "HL", value: +totalHL.toFixed(1) }, { name: "LAP", value: +totalLAP.toFixed(1) }]}
                  cx="50%" cy="50%" innerRadius={45} outerRadius={75} paddingAngle={3} dataKey="value">
                  <Cell fill="#1A3A5C" />
                  <Cell fill="#7C3AED" />
                </Pie>
                <Tooltip formatter={(v) => `₹${v.toFixed(1)} Cr`} />
                <Legend />
              </PieChart>
            </ResponsiveContainer>
          </div>
        </ChartCard>
      </div>

      <ChartCard title="HL vs LAP Monthly Split — 6 Month View (₹ Cr)" fullWidth>
        <ResponsiveContainer width="100%" height={230}>
          <ComposedChart data={hlLapData}>
            <CartesianGrid strokeDasharray="3 3" stroke="#F1F5F9" />
            <XAxis dataKey="month" tick={{ fontSize: 11 }} />
            <YAxis tick={{ fontSize: 11 }} />
            <Tooltip formatter={(v) => `₹${v} Cr`} />
            <Legend />
            <Bar dataKey="HL" fill="#1A3A5C" stackId="a" radius={[0, 0, 0, 0]} />
            <Bar dataKey="LAP" fill="#7C3AED" stackId="a" radius={[3, 3, 0, 0]} />
            <Line type="monotone" dataKey="Total" stroke="#E8A020" strokeWidth={2.5} dot={{ r: 4 }} />
          </ComposedChart>
        </ResponsiveContainer>
      </ChartCard>
    </div>
  );
}

function OperationsSection({ data }) {
  const { visits, loginDisb, locations } = data;

  const top5 = locations?.slice(0, 5) || [];
  const bottom5 = locations?.slice(-5).reverse() || [];

  // State aggregation
  const stateMap = {};
  locations?.forEach(l => {
    stateMap[l.state] = (stateMap[l.state] || 0) + l.amount;
  });
  const stateData = Object.entries(stateMap).map(([state, amount]) => ({ state: state.length > 10 ? state.slice(0, 10) + "." : state, amount: +amount.toFixed(2) }))
    .sort((a, b) => b.amount - a.amount).slice(0, 8);

  return (
    <div>
      <SectionHeader icon="🗺️" title="Visits, Logins, Disbursals & Locations" subtitle="Operational footprint — 6 month view" accent="#0EA5E9" />

      <div style={{ display: "grid", gridTemplateColumns: "repeat(4, 1fr)", gap: 14, marginBottom: 24 }}>
        <KPICard label="Total Visits (6M)" value={sum(visits || [], "visits").toLocaleString()} sub="Sampark engagements" color="#0EA5E9" />
        <KPICard label="Total Logins (6M)" value={sum(loginDisb || [], "login").toLocaleString()} color="#1A3A5C" />
        <KPICard label="Total Disbursals (6M)" value={sum(loginDisb || [], "disb").toLocaleString()} color="#16A34A" />
        <KPICard label="Top City" value={locations?.[0]?.city || "—"} sub={`₹${locations?.[0]?.amount?.toFixed(2)}Cr`} color="#E8A020" />
      </div>

      <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 18, marginBottom: 18 }}>
        {/* Visits trend */}
        <ChartCard title="Visit (Sampark) Engagement Trend">
          <ResponsiveContainer width="100%" height={210}>
            <ComposedChart data={visits}>
              <defs>
                <linearGradient id="visitGrad" x1="0" y1="0" x2="0" y2="1">
                  <stop offset="5%" stopColor="#0EA5E9" stopOpacity={0.25} />
                  <stop offset="95%" stopColor="#0EA5E9" stopOpacity={0} />
                </linearGradient>
              </defs>
              <CartesianGrid strokeDasharray="3 3" stroke="#F1F5F9" />
              <XAxis dataKey="month" tick={{ fontSize: 10 }} />
              <YAxis tick={{ fontSize: 11 }} />
              <Tooltip />
              <Area type="monotone" dataKey="visits" fill="url(#visitGrad)" stroke="#0EA5E9" strokeWidth={2.5} dot={{ r: 4, fill: "#0EA5E9" }} name="Visits" />
            </ComposedChart>
          </ResponsiveContainer>
        </ChartCard>

        {/* Login vs Disb trend */}
        <ChartCard title="Login vs Disbursal Count Trend">
          <ResponsiveContainer width="100%" height={210}>
            <LineChart data={loginDisb}>
              <CartesianGrid strokeDasharray="3 3" stroke="#F1F5F9" />
              <XAxis dataKey="month" tick={{ fontSize: 10 }} />
              <YAxis tick={{ fontSize: 11 }} />
              <Tooltip />
              <Legend />
              <Line type="monotone" dataKey="login" stroke="#1A3A5C" strokeWidth={2.5} dot={{ r: 4 }} name="Logins" />
              <Line type="monotone" dataKey="disb" stroke="#16A34A" strokeWidth={2.5} dot={{ r: 4 }} name="Disbursals" />
            </LineChart>
          </ResponsiveContainer>
        </ChartCard>
      </div>

      <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr 1fr", gap: 18 }}>
        {/* Top 5 cities */}
        <ChartCard title="🏙 Top 5 Cities">
          {top5.map((loc, i) => (
            <div key={i} style={{ display: "flex", justifyContent: "space-between", alignItems: "center", padding: "8px 0", borderBottom: "1px solid #F1F5F9" }}>
              <div>
                <div style={{ fontSize: 13, fontWeight: 600, color: "#0F172A" }}>{loc.city}</div>
                <div style={{ fontSize: 11, color: "#94A3B8" }}>{loc.state}</div>
              </div>
              <div style={{ fontSize: 13, fontWeight: 700, color: "#16A34A" }}>₹{loc.amount.toFixed(2)}Cr</div>
            </div>
          ))}
        </ChartCard>

        {/* Bottom 5 cities */}
        <ChartCard title="📍 Focus Cities (Lower Volume)">
          {bottom5.map((loc, i) => (
            <div key={i} style={{ display: "flex", justifyContent: "space-between", alignItems: "center", padding: "8px 0", borderBottom: "1px solid #F1F5F9" }}>
              <div>
                <div style={{ fontSize: 13, fontWeight: 600, color: "#0F172A" }}>{loc.city}</div>
                <div style={{ fontSize: 11, color: "#94A3B8" }}>{loc.state}</div>
              </div>
              <div style={{ fontSize: 13, fontWeight: 700, color: "#E8A020" }}>₹{loc.amount.toFixed(2)}Cr</div>
            </div>
          ))}
        </ChartCard>

        {/* State wise */}
        <ChartCard title="State-wise Distribution (₹ Cr)">
          <ResponsiveContainer width="100%" height={220}>
            <BarChart data={stateData} layout="vertical" barCategoryGap="20%">
              <XAxis type="number" tick={{ fontSize: 9 }} />
              <YAxis type="category" dataKey="state" tick={{ fontSize: 10 }} width={72} />
              <Tooltip formatter={(v) => `₹${v} Cr`} />
              <Bar dataKey="amount" radius={[0, 4, 4, 0]}>
                {stateData.map((_, i) => <Cell key={i} fill={COLORS[i % COLORS.length]} />)}
              </Bar>
            </BarChart>
          </ResponsiveContainer>
        </ChartCard>
      </div>
    </div>
  );
}

function GoalsSection({ data }) {
  const { fy27Targets, aop, bizTrend, growth } = data;

  const targets = fy27Targets?.monthly || [];

  // Expected YOY full year — project from current run rate
  const totalSix = sum(bizTrend || [], "value");
  const projectedFY27 = totalSix > 0 ? (totalSix / 2) * 12 : 0;

  const goalCards = [
    { label: "June '26 AOP 1 Target", value: `₹${fy27Targets?.monthly?.[2]?.aop1?.toFixed(0) || "—"}Cr`, icon: "🎯", color: "#1A3A5C" },
    { label: "June '26 AOP 2 Target", value: `₹${fy27Targets?.monthly?.[2]?.aop2?.toFixed(0) || "—"}Cr`, icon: "🚀", color: "#7C3AED" },
    { label: "FY'27 Annual AOP 1", value: `₹${fy27Targets?.aop1Annual?.toFixed(0) || "—"}Cr`, icon: "📅", color: "#16A34A" },
    { label: "FY'27 Annual AOP 2", value: `₹${fy27Targets?.aop2Annual?.toFixed(0) || "—"}Cr`, icon: "💎", color: "#E8A020" },
  ];

  const targetChartData = [
    { month: "Apr '26", actual: bizTrend?.[3]?.value || 0, aop1: targets[0]?.aop1 || 0, aop2: targets[0]?.aop2 || 0 },
    { month: "May '26", actual: bizTrend?.[4]?.value || 0, aop1: targets[1]?.aop1 || 0, aop2: targets[1]?.aop2 || 0 },
    { month: "Jun '26", actual: null, aop1: targets[2]?.aop1 || 0, aop2: targets[2]?.aop2 || 0 },
  ];

  return (
    <div>
      <SectionHeader icon="🎯" title="Goals for June & FY'27 Outlook" subtitle="Targets, projections & expected full-year trajectory" accent="#16A34A" />

      <div style={{ display: "grid", gridTemplateColumns: "repeat(4, 1fr)", gap: 14, marginBottom: 24 }}>
        {goalCards.map((g, i) => (
          <div key={i} style={{
            background: "linear-gradient(135deg, #fff 60%, #F8FAFC)",
            borderRadius: 12, padding: "18px 20px",
            borderTop: `4px solid ${g.color}`,
            boxShadow: "0 2px 12px rgba(0,0,0,0.07)",
          }}>
            <div style={{ fontSize: 22, marginBottom: 8 }}>{g.icon}</div>
            <div style={{ fontSize: 11, color: "#64748B", fontWeight: 600, textTransform: "uppercase", letterSpacing: "0.06em", marginBottom: 6 }}>{g.label}</div>
            <div style={{ fontSize: 26, fontWeight: 800, color: g.color }}>{g.value}</div>
          </div>
        ))}
      </div>

      <div style={{ display: "grid", gridTemplateColumns: "3fr 2fr", gap: 18, marginBottom: 18 }}>
        {/* Target vs Actual */}
        <ChartCard title="Q1 FY'27 — Actual vs AOP Targets (₹ Cr)">
          <ResponsiveContainer width="100%" height={230}>
            <ComposedChart data={targetChartData}>
              <CartesianGrid strokeDasharray="3 3" stroke="#F1F5F9" />
              <XAxis dataKey="month" tick={{ fontSize: 11 }} />
              <YAxis tick={{ fontSize: 11 }} />
              <Tooltip formatter={(v) => v != null ? `₹${Number(v).toFixed(1)} Cr` : "Upcoming"} />
              <Legend />
              <Bar dataKey="aop1" fill="#CBD5E1" name="AOP 1 Target" radius={[3, 3, 0, 0]} />
              <Bar dataKey="aop2" fill="#E2E8F0" name="AOP 2 Target" radius={[3, 3, 0, 0]} />
              <Line type="monotone" dataKey="actual" stroke="#16A34A" strokeWidth={3} dot={{ r: 5, fill: "#16A34A" }} name="Actual" connectNulls={false} strokeDasharray="0" />
            </ComposedChart>
          </ResponsiveContainer>
        </ChartCard>

        {/* Projection card */}
        <ChartCard title="FY'27 Full Year Projection">
          <div style={{ padding: "12px 0" }}>
            <div style={{ textAlign: "center", marginBottom: 20 }}>
              <div style={{ fontSize: 11, color: "#64748B", fontWeight: 600, textTransform: "uppercase", letterSpacing: "0.06em" }}>Projected Annual Run Rate</div>
              <div style={{ fontSize: 36, fontWeight: 900, color: "#16A34A", margin: "8px 0" }}>₹{projectedFY27.toFixed(0)}Cr</div>
              <div style={{ fontSize: 12, color: "#94A3B8" }}>Based on 6M avg × 12</div>
            </div>
            <div style={{ display: "flex", flexDirection: "column", gap: 10 }}>
              {[
                { label: "AOP 1 Budget", value: fy27Targets?.aop1Annual, color: "#1A3A5C" },
                { label: "AOP 2 Budget", value: fy27Targets?.aop2Annual, color: "#7C3AED" },
              ].map((item, i) => (
                <div key={i}>
                  <div style={{ display: "flex", justifyContent: "space-between", marginBottom: 4 }}>
                    <span style={{ fontSize: 12, color: "#64748B" }}>{item.label}</span>
                    <span style={{ fontSize: 12, fontWeight: 700, color: item.color }}>₹{item.value}Cr</span>
                  </div>
                  <div style={{ height: 8, background: "#F1F5F9", borderRadius: 4, overflow: "hidden" }}>
                    <div style={{
                      width: `${Math.min(100, (projectedFY27 / (item.value || 1)) * 100)}%`,
                      height: "100%", background: item.color, borderRadius: 4,
                      transition: "width 0.6s ease",
                    }} />
                  </div>
                  <div style={{ fontSize: 11, color: "#94A3B8", marginTop: 3 }}>
                    {((projectedFY27 / (item.value || 1)) * 100).toFixed(1)}% tracking
                  </div>
                </div>
              ))}
            </div>
          </div>
        </ChartCard>
      </div>

      {/* Monthly targets table */}
      <ChartCard title="Monthly Target Schedule — FY'27 AOP" fullWidth>
        <div style={{ overflowX: "auto" }}>
          <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 13 }}>
            <thead>
              <tr style={{ background: "#F8FAFC" }}>
                {["Month", "AOP 1 Target (₹Cr)", "AOP 2 Target (₹Cr)", "Status"].map(h => (
                  <th key={h} style={{ padding: "10px 16px", textAlign: "left", fontWeight: 700, color: "#475569", fontSize: 11, textTransform: "uppercase", letterSpacing: "0.05em" }}>{h}</th>
                ))}
              </tr>
            </thead>
            <tbody>
              {targets.map((t, i) => {
                const actual = i === 0 ? bizTrend?.[3]?.value : i === 1 ? bizTrend?.[4]?.value : null;
                const achieved = actual != null && actual >= t.aop1;
                return (
                  <tr key={i} style={{ borderBottom: "1px solid #F1F5F9" }}>
                    <td style={{ padding: "10px 16px", fontWeight: 600, color: "#0F172A" }}>{t.month}</td>
                    <td style={{ padding: "10px 16px", color: "#1A3A5C", fontWeight: 600 }}>₹{t.aop1?.toFixed(1)}</td>
                    <td style={{ padding: "10px 16px", color: "#7C3AED", fontWeight: 600 }}>₹{t.aop2?.toFixed(1)}</td>
                    <td style={{ padding: "10px 16px" }}>
                      {actual != null ? (
                        <span style={{
                          padding: "3px 10px", borderRadius: 20, fontSize: 11, fontWeight: 700,
                          background: achieved ? "#DCFCE7" : "#FEF3C7",
                          color: achieved ? "#16A34A" : "#D97706",
                        }}>
                          {achieved ? "✅ On Track" : `₹${actual.toFixed(1)}Cr Actual`}
                        </span>
                      ) : (
                        <span style={{ padding: "3px 10px", borderRadius: 20, fontSize: 11, fontWeight: 700, background: "#EFF6FF", color: "#3B82F6" }}>
                          🎯 Upcoming
                        </span>
                      )}
                    </td>
                  </tr>
                );
              })}
            </tbody>
          </table>
        </div>
      </ChartCard>
    </div>
  );
}

// ─── MAIN APP ─────────────────────────────────────────────────────────────────
const NAV_ITEMS = [
  { id: "leaders", icon: "✉️", label: "From the Leader's Desk" },
  { id: "well", icon: "🏆", label: "What Went Well" },
  { id: "better", icon: "📈", label: "What Could Be Better" },
  { id: "market", icon: "📊", label: "Market Share & Growth" },
  { id: "operations", icon: "🗺️", label: "Visits & Locations" },
  { id: "goals", icon: "🎯", label: "Goals & Targets" },
];

export default function Newsletter() {
  const [excelData, setExcelData] = useState(null);
  const [dsaName, setDsaName] = useState("");
  const [activeSection, setActiveSection] = useState("leaders");
  const [loading, setLoading] = useState(false);
  const [exporting, setExporting] = useState(false);
  const contentRef = useRef(null);
  const fileInputRef = useRef(null);

  const handleFile = useCallback((e) => {
    const file = e.target.files[0];
    if (!file) return;
    setLoading(true);
    const reader = new FileReader();
    reader.onload = (ev) => {
      try {
        const parsed = parseExcel(new Uint8Array(ev.target.result));
        setExcelData(parsed);
        setDsaName(parsed.aop?.dsaName || "DSA Partner");
      } catch (err) {
        alert("Error reading Excel file: " + err.message);
      } finally {
        setLoading(false);
      }
    };
    reader.readAsArrayBuffer(file);
  }, []);

  const handleExport = useCallback(() => {
    setExporting(true);
    setTimeout(() => {
      window.print();
      setExporting(false);
    }, 300);
  }, []);

  const renderSection = () => {
    if (!excelData) return null;
    switch (activeSection) {
      case "leaders": return <LeadersDeskSection dsaName={dsaName} />;
      case "well": return <WhatWentWellSection data={excelData} />;
      case "better": return <WhatCouldBeBetterSection data={excelData} />;
      case "market": return <DisbursalMarketSection data={excelData} />;
      case "operations": return <OperationsSection data={excelData} />;
      case "goals": return <GoalsSection data={excelData} />;
      default: return null;
    }
  };

  return (
    <>
      <style>{`
        @import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700;800;900&display=swap');
        * { box-sizing: border-box; margin: 0; padding: 0; }
        body { font-family: 'Inter', sans-serif; background: #F1F5F9; }

        @media print {
          .no-print { display: none !important; }
          .print-content { margin: 0 !important; padding: 20px !important; background: #fff !important; }
          body { background: #fff !important; }
          * { -webkit-print-color-adjust: exact !important; print-color-adjust: exact !important; }
        }
      `}</style>

      <div style={{ display: "flex", minHeight: "100vh", fontFamily: "'Inter', sans-serif" }}>

        {/* ── SIDEBAR ── */}
        <div className="no-print" style={{
          width: 260, background: "#0F2744", color: "#fff",
          display: "flex", flexDirection: "column",
          position: "fixed", top: 0, left: 0, bottom: 0, zIndex: 100,
          overflowY: "auto",
        }}>
          {/* Logo area */}
          <div style={{ padding: "24px 20px 20px", borderBottom: "1px solid rgba(255,255,255,0.1)" }}>
            {BRAND.logo ? (
              <img src={BRAND.logo} alt="Logo" style={{ height: 40, marginBottom: 12 }} />
            ) : (
              <div style={{
                width: 44, height: 44, borderRadius: 10,
                background: "linear-gradient(135deg, #E8A020, #F59E0B)",
                display: "flex", alignItems: "center", justifyContent: "center",
                fontSize: 20, fontWeight: 900, color: "#1A3A5C", marginBottom: 12,
              }}>U</div>
            )}
            <div style={{ fontSize: 14, fontWeight: 800, color: "#fff", lineHeight: 1.2 }}>DSA Newsletter</div>
            <div style={{ fontSize: 11, color: "#94A3B8", marginTop: 3 }}>June 2026 Edition</div>
          </div>

          {/* DSA Name */}
          {dsaName && (
            <div style={{ padding: "12px 20px", background: "rgba(232,160,32,0.15)", borderBottom: "1px solid rgba(255,255,255,0.08)" }}>
              <div style={{ fontSize: 10, color: "#94A3B8", textTransform: "uppercase", letterSpacing: "0.08em" }}>DSA Partner</div>
              <div style={{ fontSize: 14, fontWeight: 700, color: "#E8A020", marginTop: 2 }}>{dsaName}</div>
            </div>
          )}

          {/* Nav */}
          <nav style={{ flex: 1, padding: "12px 0" }}>
            {NAV_ITEMS.map(item => (
              <button key={item.id} onClick={() => setActiveSection(item.id)}
                disabled={!excelData}
                style={{
                  width: "100%", background: activeSection === item.id ? "rgba(232,160,32,0.2)" : "transparent",
                  border: "none", cursor: excelData ? "pointer" : "not-allowed",
                  borderLeft: `3px solid ${activeSection === item.id ? "#E8A020" : "transparent"}`,
                  padding: "12px 20px", textAlign: "left", display: "flex", alignItems: "center", gap: 10,
                  transition: "all 0.15s",
                  opacity: excelData ? 1 : 0.4,
                }}>
                <span style={{ fontSize: 16 }}>{item.icon}</span>
                <span style={{ fontSize: 13, fontWeight: activeSection === item.id ? 700 : 500, color: activeSection === item.id ? "#E8A020" : "#CBD5E1", lineHeight: 1.3 }}>
                  {item.label}
                </span>
              </button>
            ))}
          </nav>

          {/* Upload + Export */}
          <div style={{ padding: "16px 20px", borderTop: "1px solid rgba(255,255,255,0.1)", display: "flex", flexDirection: "column", gap: 10 }}>
            <input ref={fileInputRef} type="file" accept=".xlsx,.xls" onChange={handleFile} style={{ display: "none" }} />
            <button onClick={() => fileInputRef.current?.click()}
              style={{
                width: "100%", padding: "10px 0", borderRadius: 8,
                background: "rgba(255,255,255,0.1)", border: "1px solid rgba(255,255,255,0.2)",
                color: "#fff", fontSize: 13, fontWeight: 600, cursor: "pointer",
                display: "flex", alignItems: "center", justifyContent: "center", gap: 6,
              }}>
              {loading ? "⏳ Loading..." : "📂 Upload Excel"}
            </button>
            <button onClick={handleExport} disabled={!excelData || exporting}
              style={{
                width: "100%", padding: "10px 0", borderRadius: 8,
                background: excelData ? "linear-gradient(135deg, #E8A020, #F59E0B)" : "rgba(255,255,255,0.1)",
                border: "none", color: excelData ? "#0F2744" : "#94A3B8",
                fontSize: 13, fontWeight: 700, cursor: excelData ? "pointer" : "not-allowed",
                display: "flex", alignItems: "center", justifyContent: "center", gap: 6,
              }}>
              {exporting ? "⏳ Exporting..." : "📄 Export PDF"}
            </button>
          </div>
        </div>

        {/* ── MAIN CONTENT ── */}
        <div style={{ marginLeft: 260, flex: 1, minHeight: "100vh" }}>

          {/* Header bar */}
          <div className="no-print" style={{
            background: "#fff", borderBottom: "1px solid #E2E8F0",
            padding: "14px 32px", display: "flex", justifyContent: "space-between", alignItems: "center",
            position: "sticky", top: 0, zIndex: 50,
          }}>
            <div>
              <div style={{ fontSize: 18, fontWeight: 800, color: "#0F172A" }}>
                {NAV_ITEMS.find(n => n.id === activeSection)?.icon} {NAV_ITEMS.find(n => n.id === activeSection)?.label}
              </div>
              {dsaName && <div style={{ fontSize: 12, color: "#64748B" }}>{dsaName} — Q4 FY'26 + Q1 FY'27</div>}
            </div>
            <div style={{ fontSize: 12, color: "#94A3B8" }}>Data scope: Jan–May 2026 (6 months)</div>
          </div>

          {/* Content */}
          <div ref={contentRef} className="print-content" style={{ padding: "32px", maxWidth: 1200, margin: "0 auto" }}>

            {!excelData ? (
              /* Upload prompt */
              <div style={{
                display: "flex", flexDirection: "column", alignItems: "center", justifyContent: "center",
                minHeight: "70vh", textAlign: "center",
              }}>
                <div style={{
                  width: 100, height: 100, borderRadius: "50%",
                  background: "linear-gradient(135deg, #EFF6FF, #DBEAFE)",
                  display: "flex", alignItems: "center", justifyContent: "center",
                  fontSize: 40, marginBottom: 24,
                }}>📊</div>
                <h2 style={{ fontSize: 24, fontWeight: 800, color: "#0F172A", marginBottom: 10 }}>Upload Your DSA Excel File</h2>
                <p style={{ fontSize: 14, color: "#64748B", maxWidth: 380, lineHeight: 1.7, marginBottom: 28 }}>
                  Upload the monthly Excel report (same format as always) to generate the newsletter. The app will automatically parse all sheets and populate the visualizations.
                </p>
                <button onClick={() => fileInputRef.current?.click()}
                  style={{
                    padding: "14px 32px", borderRadius: 10,
                    background: "linear-gradient(135deg, #1A3A5C, #0F2744)",
                    border: "none", color: "#fff", fontSize: 15, fontWeight: 700, cursor: "pointer",
                    display: "flex", alignItems: "center", gap: 8,
                  }}>
                  📂 Upload Excel File
                </button>
                <p style={{ fontSize: 12, color: "#94A3B8", marginTop: 16 }}>Supports .xlsx and .xls formats</p>
              </div>
            ) : (
              renderSection()
            )}
          </div>
        </div>
      </div>
    </>
  );
}
