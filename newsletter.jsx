import { useState, useRef, useCallback } from "react";
import * as XLSX from "xlsx";
import {
  BarChart, Bar, LineChart, Line, XAxis, YAxis, CartesianGrid,
  Tooltip, Legend, ResponsiveContainer, ComposedChart, Area,
  Cell, PieChart, Pie, LabelList
} from "recharts";

// ─── BRAND CONFIG ─────────────────────────────────────────────────────────────
const BRAND = { logo: null };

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

// ─── PARSE EXCEL ──────────────────────────────────────────────────────────────
function parseExcel(buffer) {
  const wb = XLSX.read(buffer, { type: "array" });
  const data = {};

  const aopWs = wb.Sheets["AOP and Contest Update"];
  if (aopWs) {
    const rows = XLSX.utils.sheet_to_json(aopWs, { header: 1, defval: null });
    data.aop = {
      dsaName: rows[3]?.[0] || "DSA Partner",
      fy26: { aop1: rows[3]?.[1], aop2: rows[3]?.[2], actual: rows[3]?.[3] },
      jfm: { k1: rows[8]?.[1], k2: rows[8]?.[2], actual: rows[8]?.[3] },
      shikhar: { k1: rows[8]?.[6], k2: rows[8]?.[7], actual: rows[8]?.[8] },
      fy27ytd: { apr: rows[13]?.[1], may: rows[13]?.[2], ytd: rows[13]?.[3] },
      aopBudget: { aop1: rows[14]?.[1], aop2: rows[14]?.[2] },
    };
  }

  const bhWs = wb.Sheets["DSA Business Heads"];
  if (bhWs) {
    const rows = XLSX.utils.sheet_to_json(bhWs, { header: 1, defval: null });
    const heads = [];
    for (let i = 1; i < rows.length; i++) {
      if (rows[i][0] && typeof rows[i][0] === "string" && rows[i][3])
        heads.push({ name: rows[i][0], hl: rows[i][1] || 0, msme: rows[i][2] || 0, total: rows[i][3] });
    }
    data.businessHeads = heads;
  }

  const btWs = wb.Sheets["Biz Trend"];
  if (btWs) {
    const rows = XLSX.utils.sheet_to_json(btWs, { header: 1, defval: null });
    const mm = {};
    for (let i = 2; i < rows.length; i++) if (rows[i][0]) mm[rows[i][0]] = { fy26: rows[i][2], fy27: rows[i][3] };
    data.bizTrend = [
      { month: "Jan", value: +(mm["Jan"]?.fy26 || 0).toFixed(1) },
      { month: "Feb", value: +(mm["Feb"]?.fy26 || 0).toFixed(1) },
      { month: "Mar", value: +(mm["Mar"]?.fy26 || 0).toFixed(1) },
      { month: "Apr", value: +(mm["Apr"]?.fy27 || 0).toFixed(1) },
      { month: "May", value: +(mm["May"]?.fy27 || 0).toFixed(1) },
    ];
  }

  const growthWs = wb.Sheets["Growth in HL and LAP"];
  if (growthWs) {
    const rows = XLSX.utils.sheet_to_json(growthWs, { header: 1, defval: null });
    const mm = {};
    for (let i = 2; i < rows.length; i++)
      if (rows[i][0] && typeof rows[i][0] === "string")
        mm[rows[i][0]] = { hlFy25: rows[i][1], hlFy26: rows[i][2], lapFy25: rows[i][7], lapFy26: rows[i][8] };
    data.growth = ["Jan","Feb","Mar","Apr","May"].map(m => ({
      month: m, hl: +(mm[m]?.hlFy26||0).toFixed(1), lap: +(mm[m]?.lapFy26||0).toFixed(1),
      hlPrev: +(mm[m]?.hlFy25||0).toFixed(1), lapPrev: +(mm[m]?.lapFy25||0).toFixed(1),
    }));
  }

  const loginWs = wb.Sheets["Branch Login and Disb Actv"];
  if (loginWs) {
    const rows = XLSX.utils.sheet_to_json(loginWs, { header: 1, defval: null });
    const mm = {};
    for (let i = 2; i < rows.length; i++) if (rows[i][0]) mm[String(rows[i][0])] = { login: rows[i][1], disb: rows[i][2] };
    data.loginDisb = [
      { month: "Jan", login: mm["Jan"]?.login||0, disb: mm["Jan"]?.disb||0 },
      { month: "Feb", login: mm["Feb"]?.login||0, disb: mm["Feb"]?.disb||0 },
      { month: "Mar", login: mm["Mar"]?.login||0, disb: mm["Mar"]?.disb||0 },
      { month: "Apr", login: mm["Apr'26"]?.login||0, disb: mm["Apr'26"]?.disb||0 },
      { month: "May", login: mm["May'26"]?.login||0, disb: mm["May'26"]?.disb||0 },
    ];
  }

  const hvWs = wb.Sheets["HV Disb Contri"];
  if (hvWs) {
    const rows = XLSX.utils.sheet_to_json(hvWs, { header: 1, defval: null });
    const mm = {};
    for (let i = 2; i < rows.length; i++) if (rows[i][0]) mm[rows[i][0]] = { count: rows[i][1], value: rows[i][2] };
    data.hvDisb = ["Jan","Feb","Mar","Apr","May"].map(m => ({
      month: m, count: mm[m]?.count||0, value: +(mm[m]?.value||0).toFixed(1),
    }));
  }

  const visitWs = wb.Sheets["Visits"];
  if (visitWs) {
    const rows = XLSX.utils.sheet_to_json(visitWs, { header: 1, defval: null });
    const mm = {};
    for (let i = 2; i < rows.length; i++) if (rows[i][0]) mm[rows[i][0]] = { fy26: rows[i][2], fy27: rows[i][3] };
    data.visits = [
      { month: "Jan", visits: mm["Jan"]?.fy26||0 },
      { month: "Feb", visits: mm["Feb"]?.fy26||0 },
      { month: "Mar", visits: mm["Mar"]?.fy26||0 },
      { month: "Apr", visits: mm["Apr"]?.fy27||0 },
      { month: "May", visits: mm["May"]?.fy27||0 },
    ];
  }

  const chWs = wb.Sheets["CH in C,D,E"];
  if (chWs) {
    const rows = XLSX.utils.sheet_to_json(chWs, { header: 1, defval: null });
    const mm = {};
    for (let i = 2; i < rows.length; i++)
      if (rows[i][0] && typeof rows[i][0] === "string")
        mm[rows[i][0]] = { abAmt: rows[i][2], cdeAmt: rows[i][4] };
    data.chTier = ["Jan","Feb","Mar","Apr","May"].map(m => ({
      month: m, ab: +(mm[m]?.abAmt||0).toFixed(1), cde: +(mm[m]?.cdeAmt||0).toFixed(1),
    }));
  }

  const locWs = wb.Sheets["Top 15 Locations"];
  if (locWs) {
    const rows = XLSX.utils.sheet_to_json(locWs, { header: 1, defval: null });
    data.locations = rows.slice(1).filter(r => r[0] && r[1] && r[2])
      .map(r => ({ state: r[0], city: r[1], amount: +Number(r[2]).toFixed(2) }));
  }

  const aopTgtWs = wb.Sheets["FY'27 AOP Targets"];
  if (aopTgtWs) {
    const rows = XLSX.utils.sheet_to_json(aopTgtWs, { header: 1, defval: null });
    if (rows[2]) {
      data.fy27Targets = {
        aop1Annual: rows[2][1], aop2Annual: rows[2][2],
        monthly: [
          { month: "Apr", aop1: rows[2][3], aop2: rows[2][15] },
          { month: "May", aop1: rows[2][4], aop2: rows[2][16] },
          { month: "Jun", aop1: rows[2][5], aop2: rows[2][17] },
        ],
      };
    }
  }
  return data;
}

// ─── UTILITIES ────────────────────────────────────────────────────────────────
const sum = (arr, key) => arr.reduce((s, r) => s + (r[key] || 0), 0);
const fmtCr = (n) => `₹${Number(n).toFixed(1)}Cr`;
const COLORS = ["#1A3A5C","#E8A020","#16A34A","#7C3AED","#DC2626","#0EA5E9","#F59E0B","#10B981"];

// custom label for bars
const BarLabel = ({ x, y, width, value, unit = "" }) => {
  if (!value) return null;
  return <text x={x + width / 2} y={y - 4} fill="#374151" textAnchor="middle" fontSize={10} fontWeight={600}>{value}{unit}</text>;
};

// Insight box below each chart
const Insights = ({ items, color = "#1A3A5C" }) => (
  <div style={{ marginTop: 10, display: "flex", gap: 8, flexWrap: "wrap" }}>
    {items.map((ins, i) => (
      <div key={i} style={{
        flex: "1 1 0", minWidth: 160, background: i === 0 ? "#EFF6FF" : i === 1 ? "#FFF7ED" : "#F0FDF4",
        borderRadius: 8, padding: "8px 12px", borderLeft: `3px solid ${i === 0 ? "#3B82F6" : i === 1 ? "#E8A020" : "#16A34A"}`,
      }}>
        <div style={{ fontSize: 10, fontWeight: 700, color: i === 0 ? "#1D4ED8" : i === 1 ? "#92400E" : "#166534", textTransform: "uppercase", letterSpacing: "0.05em", marginBottom: 2 }}>
          {ins.label}
        </div>
        <div style={{ fontSize: 11, color: "#374151", lineHeight: 1.4 }}>{ins.text}</div>
      </div>
    ))}
  </div>
);

// KPI card
const KPI = ({ label, value, sub, color = "#1A3A5C" }) => (
  <div style={{ background: "#fff", borderRadius: 10, padding: "14px 16px", borderLeft: `4px solid ${color}`, boxShadow: "0 1px 8px rgba(0,0,0,0.07)" }}>
    <div style={{ fontSize: 10, color: "#64748B", fontWeight: 600, textTransform: "uppercase", letterSpacing: "0.06em", marginBottom: 4 }}>{label}</div>
    <div style={{ fontSize: 22, fontWeight: 800, color: "#0F172A", lineHeight: 1 }}>{value}</div>
    {sub && <div style={{ fontSize: 11, color: "#94A3B8", marginTop: 4 }}>{sub}</div>}
  </div>
);

// Chart wrapper card
const Card = ({ title, children, span2 }) => (
  <div style={{ background: "#fff", borderRadius: 10, padding: "16px 16px 12px", boxShadow: "0 1px 8px rgba(0,0,0,0.07)", gridColumn: span2 ? "1 / -1" : undefined }}>
    <div style={{ fontSize: 11, fontWeight: 700, color: "#475569", textTransform: "uppercase", letterSpacing: "0.07em", marginBottom: 12 }}>{title}</div>
    {children}
  </div>
);

const SectionTitle = ({ icon, title, sub, accent = "#E8A020" }) => (
  <div style={{ marginBottom: 20, paddingBottom: 12, borderBottom: `2px solid ${accent}` }}>
    <div style={{ display: "flex", alignItems: "center", gap: 8 }}>
      <span style={{ fontSize: 20 }}>{icon}</span>
      <div>
        <h2 style={{ margin: 0, fontSize: 18, fontWeight: 800, color: "#1A3A5C" }}>{title}</h2>
        {sub && <p style={{ margin: "2px 0 0", fontSize: 12, color: "#64748B" }}>{sub}</p>}
      </div>
    </div>
  </div>
);

// ─── SECTION 1: LEADER'S DESK ─────────────────────────────────────────────────
function LeadersDeskSection({ dsaName }) {
  return (
    <div>
      <SectionTitle icon="✉️" title="From the Leader's Desk" sub={`Personal message to ${dsaName} — June 2026 Edition`} />
      <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 20 }}>
        {/* Left: message card */}
        <div style={{
          background: "linear-gradient(135deg, #1A3A5C 0%, #0F2744 100%)",
          borderRadius: 14, padding: "32px 36px", color: "#fff", position: "relative", overflow: "hidden",
        }}>
          <div style={{ position: "absolute", top: -30, right: -30, width: 140, height: 140, borderRadius: "50%", background: "rgba(232,160,32,0.12)" }} />
          <div style={{ display: "flex", gap: 20, alignItems: "flex-start", position: "relative" }}>
            <div style={{ flexShrink: 0, textAlign: "center" }}>
              <div style={{
                width: 64, height: 64, borderRadius: "50%",
                background: "linear-gradient(135deg, #E8A020, #F59E0B)",
                display: "flex", alignItems: "center", justifyContent: "center",
                fontSize: 22, fontWeight: 800, color: "#1A3A5C", border: "3px solid rgba(255,255,255,0.2)",
              }}>
                {CBO_TESTIMONIAL.name.split(" ").map(w => w[0]).join("").slice(0, 2)}
              </div>
              <div style={{ fontSize: 10, fontWeight: 700, color: "#E8A020", marginTop: 5 }}>CBO</div>
            </div>
            <div style={{ flex: 1 }}>
              <div style={{ fontSize: 11, color: "#94A3B8", marginBottom: 12, fontStyle: "italic" }}>{CBO_TESTIMONIAL.month} Edition</div>
              {CBO_TESTIMONIAL.message.split("\n\n").map((para, i) => (
                <p key={i} style={{ margin: "0 0 10px", fontSize: 13, lineHeight: 1.7, color: i === 0 ? "#E8A020" : "rgba(255,255,255,0.88)", fontWeight: i === 0 ? 600 : 400 }}>{para}</p>
              ))}
              <div style={{ marginTop: 16, borderTop: "1px solid rgba(255,255,255,0.15)", paddingTop: 12 }}>
                <div style={{ fontSize: 14, fontWeight: 800, color: "#fff" }}>{CBO_TESTIMONIAL.name}</div>
                <div style={{ fontSize: 11, color: "#94A3B8", marginTop: 2 }}>{CBO_TESTIMONIAL.title}</div>
              </div>
            </div>
          </div>
        </div>

        {/* Right: highlights */}
        <div style={{ display: "flex", flexDirection: "column", gap: 14 }}>
          <div style={{ padding: "16px 20px", background: "#FFF7ED", borderLeft: "4px solid #E8A020", borderRadius: "0 10px 10px 0" }}>
            <div style={{ fontSize: 11, fontWeight: 700, color: "#92400E", textTransform: "uppercase", letterSpacing: "0.06em", marginBottom: 6 }}>Key Quote</div>
            <p style={{ margin: 0, fontSize: 13, fontStyle: "italic", color: "#78350F", lineHeight: 1.6 }}>
              "This is not a peak — it is a new baseline."
            </p>
          </div>
          <div style={{ padding: "16px 20px", background: "#F0FDF4", borderLeft: "4px solid #16A34A", borderRadius: "0 10px 10px 0" }}>
            <div style={{ fontSize: 11, fontWeight: 700, color: "#166534", textTransform: "uppercase", letterSpacing: "0.06em", marginBottom: 6 }}>Period Covered</div>
            <div style={{ fontSize: 13, color: "#14532D" }}>Q4 FY'26 (Jan–Mar) + Q1 FY'27 (Apr–May)</div>
            <div style={{ fontSize: 12, color: "#22C55E", fontWeight: 600, marginTop: 4 }}>6-Month Performance Review</div>
          </div>
          <div style={{ padding: "16px 20px", background: "#EFF6FF", borderLeft: "4px solid #3B82F6", borderRadius: "0 10px 10px 0" }}>
            <div style={{ fontSize: 11, fontWeight: 700, color: "#1D4ED8", textTransform: "uppercase", letterSpacing: "0.06em", marginBottom: 6 }}>Newsletter Sections</div>
            {["What Went Well","What Could Be Better","Market Share & Growth","Visits & Locations","Goals for June"].map((s, i) => (
              <div key={i} style={{ fontSize: 12, color: "#1E40AF", padding: "3px 0", borderBottom: i < 4 ? "1px solid #DBEAFE" : "none" }}>
                {i + 1}. {s}
              </div>
            ))}
          </div>
        </div>
      </div>
    </div>
  );
}

// ─── SECTION 2: WHAT WENT WELL ────────────────────────────────────────────────
function WhatWentWellSection({ data }) {
  const { aop, businessHeads, growth, bizTrend } = data;
  const fy26Pct = aop?.fy26 ? ((aop.fy26.actual / aop.fy26.aop2) * 100).toFixed(1) : 0;
  const jfmPct = aop?.jfm ? ((aop.jfm.actual / aop.jfm.k2) * 100).toFixed(1) : 0;
  const shikharPct = aop?.shikhar ? ((aop.shikhar.actual / aop.shikhar.k2) * 100).toFixed(1) : 0;

  const contestData = [
    { name: "JFM Contest", Target: +(aop?.jfm?.k2||0).toFixed(1), Actual: +(aop?.jfm?.actual||0).toFixed(1) },
    { name: "Shikhar", Target: +(aop?.shikhar?.k2||0).toFixed(1), Actual: +(aop?.shikhar?.actual||0).toFixed(1) },
    { name: "FY'26 AOP", Target: +(aop?.fy26?.aop2||0).toFixed(1), Actual: +(aop?.fy26?.actual||0).toFixed(1) },
  ];

  const lapData = growth?.map(g => ({ month: g.month, "LAP FY'26": g.lap, "LAP FY'25": g.lapPrev })) || [];
  const topHeads = businessHeads?.slice(0, 5) || [];

  return (
    <div>
      <SectionTitle icon="🏆" title="What Went Well" sub="AOP, contests & LAP performance — Q4 FY'26 + Q1 FY'27" accent="#16A34A" />
      <div style={{ display: "grid", gridTemplateColumns: "repeat(4, 1fr)", gap: 12, marginBottom: 16 }}>
        <KPI label="FY'26 Actual" value={fmtCr(aop?.fy26?.actual)} sub={`${fy26Pct}% of AOP target`} color="#16A34A" />
        <KPI label="JFM Contest" value={fmtCr(aop?.jfm?.actual)} sub={`${jfmPct}% of kicker`} color="#E8A020" />
        <KPI label="Shikhar Contest" value={fmtCr(aop?.shikhar?.actual)} sub={`${shikharPct}% of kicker`} color="#7C3AED" />
        <KPI label="FY'27 YTD" value={fmtCr(aop?.fy27ytd?.ytd)} sub="Apr + May '26 combined" color="#0EA5E9" />
      </div>

      <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 16, marginBottom: 16 }}>
        <Card title="Contest Achievement vs Target (₹ Cr)">
          <ResponsiveContainer width="100%" height={180}>
            <BarChart data={contestData} barCategoryGap="30%">
              <CartesianGrid strokeDasharray="3 3" stroke="#F1F5F9" />
              <XAxis dataKey="name" tick={{ fontSize: 11 }} />
              <YAxis hide />
              <Tooltip formatter={v => `₹${v} Cr`} />
              <Legend iconSize={10} wrapperStyle={{ fontSize: 11 }} />
              <Bar dataKey="Target" fill="#CBD5E1" radius={[4,4,0,0]}>
                <LabelList dataKey="Target" position="top" formatter={v => `₹${v}`} style={{ fontSize: 10, fill: "#64748B", fontWeight: 600 }} />
              </Bar>
              <Bar dataKey="Actual" fill="#16A34A" radius={[4,4,0,0]}>
                <LabelList dataKey="Actual" position="top" formatter={v => `₹${v}`} style={{ fontSize: 10, fill: "#16A34A", fontWeight: 700 }} />
              </Bar>
            </BarChart>
          </ResponsiveContainer>
          <Insights items={[
            { label: "FY'26 Beat", text: `Delivered ₹${(aop?.fy26?.actual||0).toFixed(0)}Cr vs ₹${aop?.fy26?.aop2}Cr AOP — ${fy26Pct}% achievement` },
            { label: "JFM Strong", text: `JFM contest at ${jfmPct}% of kicker — solid Q4 finish` },
            { label: "Shikhar Win", text: `Shikhar at ${shikharPct}% — exceeded Q2 kicker target` },
          ]} />
        </Card>

        <Card title="LAP Product Growth — 6 Month Trend (₹ Cr)">
          <ResponsiveContainer width="100%" height={180}>
            <BarChart data={lapData} barCategoryGap="25%">
              <CartesianGrid strokeDasharray="3 3" stroke="#F1F5F9" />
              <XAxis dataKey="month" tick={{ fontSize: 11 }} />
              <YAxis hide />
              <Tooltip formatter={v => `₹${v} Cr`} />
              <Legend iconSize={10} wrapperStyle={{ fontSize: 11 }} />
              <Bar dataKey="LAP FY'25" fill="#E2E8F0" radius={[3,3,0,0]}>
                <LabelList dataKey="LAP FY'25" position="top" formatter={v => `₹${v}`} style={{ fontSize: 9, fill: "#94A3B8" }} />
              </Bar>
              <Bar dataKey="LAP FY'26" fill="#7C3AED" radius={[3,3,0,0]}>
                <LabelList dataKey="LAP FY'26" position="top" formatter={v => `₹${v}`} style={{ fontSize: 9, fill: "#7C3AED", fontWeight: 700 }} />
              </Bar>
            </BarChart>
          </ResponsiveContainer>
          <Insights items={[
            { label: "Best Month", text: `Mar was peak LAP month at ₹${growth?.find(g=>g.month==="Mar")?.lap?.toFixed(1)}Cr — highest in 6 months` },
            { label: "YOY Growth", text: `LAP FY'26 consistently 2-3x FY'25 across all months` },
            { label: "Momentum", text: "Apr–May FY'27 maintaining positive LAP trajectory" },
          ]} />
        </Card>
      </div>

      {/* Business Heads */}
      <Card title="🎖 DSA Business Heads — Top Contributors (₹ Cr)" span2>
        <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 20 }}>
          <div>
            {topHeads.map((bh, i) => (
              <div key={i} style={{ display: "flex", alignItems: "center", gap: 10, padding: "8px 0", borderBottom: "1px solid #F1F5F9" }}>
                <div style={{
                  width: 28, height: 28, borderRadius: "50%", flexShrink: 0,
                  background: i === 0 ? "#E8A020" : i === 1 ? "#94A3B8" : i === 2 ? "#CD7F32" : "#EFF6FF",
                  display: "flex", alignItems: "center", justifyContent: "center",
                  fontSize: i < 3 ? 14 : 11, fontWeight: 800, color: i < 3 ? "#fff" : "#1A3A5C",
                }}>
                  {i < 3 ? ["🥇","🥈","🥉"][i] : i + 1}
                </div>
                <div style={{ flex: 1, minWidth: 0 }}>
                  <div style={{ fontSize: 12, fontWeight: 600, color: "#0F172A", overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>{bh.name}</div>
                  <div style={{ fontSize: 10, color: "#64748B" }}>HL: ₹{(bh.hl).toFixed(1)}Cr &nbsp;|&nbsp; MSME: ₹{(bh.msme).toFixed(1)}Cr</div>
                </div>
                <div style={{ fontSize: 14, fontWeight: 800, color: "#1A3A5C" }}>₹{Number(bh.total).toFixed(1)}Cr</div>
              </div>
            ))}
          </div>
          <ResponsiveContainer width="100%" height={180}>
            <BarChart data={topHeads.map(b => ({ name: b.name.split(" ")[0], HL: +b.hl.toFixed(1), MSME: +b.msme.toFixed(1) }))} layout="vertical" barCategoryGap="20%">
              <CartesianGrid strokeDasharray="3 3" stroke="#F1F5F9" />
              <XAxis type="number" hide />
              <YAxis type="category" dataKey="name" tick={{ fontSize: 10 }} width={55} />
              <Tooltip formatter={v => `₹${v} Cr`} />
              <Legend iconSize={10} wrapperStyle={{ fontSize: 11 }} />
              <Bar dataKey="HL" fill="#1A3A5C" stackId="a">
                <LabelList dataKey="HL" position="insideRight" formatter={v => v > 0 ? `₹${v}` : ""} style={{ fontSize: 9, fill: "#fff", fontWeight: 600 }} />
              </Bar>
              <Bar dataKey="MSME" fill="#E8A020" stackId="a" radius={[0,3,3,0]}>
                <LabelList dataKey="MSME" position="insideRight" formatter={v => v > 0 ? `₹${v}` : ""} style={{ fontSize: 9, fill: "#78350F", fontWeight: 600 }} />
              </Bar>
            </BarChart>
          </ResponsiveContainer>
        </div>
        <Insights items={[
          { label: "Leader", text: `${businessHeads?.[0]?.name} tops at ₹${Number(businessHeads?.[0]?.total).toFixed(1)}Cr — commanding lead over #2` },
          { label: "MSME Heavy", text: "Top contributors are predominantly MSME-driven — HL growth opportunity exists" },
          { label: "Top 3 Share", text: `Top 3 BHs account for ~${businessHeads ? (((businessHeads.slice(0,3).reduce((s,b)=>s+b.total,0)) / businessHeads.reduce((s,b)=>s+b.total,0))*100).toFixed(0) : "—"}% of total portfolio` },
        ]} />
      </Card>
    </div>
  );
}

// ─── SECTION 3: WHAT COULD BE BETTER ─────────────────────────────────────────
function WhatCouldBeBetterSection({ data }) {
  const { loginDisb, growth, hvDisb, chTier } = data;

  const avgConv = loginDisb?.reduce((s, d) => s + (d.login > 0 ? (d.disb / d.login) * 100 : 0), 0) / (loginDisb?.length || 1);

  const hlData = growth?.map(g => ({
    month: g.month, "HL FY'25": g.hlPrev, "HL FY'26": g.hl,
    "Growth%": g.hlPrev > 0 ? +((( g.hl - g.hlPrev) / g.hlPrev)*100).toFixed(0) : 0,
  })) || [];

  const convData = loginDisb?.map(d => ({
    month: d.month,
    Login: d.login, Disb: d.disb,
    "Conv%": d.login > 0 ? +((d.disb / d.login)*100).toFixed(1) : 0,
  })) || [];

  const totalAB = sum(chTier||[], "ab");
  const totalCDE = sum(chTier||[], "cde");

  return (
    <div>
      <SectionTitle icon="⚠️" title="What Could Be Better" sub="Improvement areas: logins, conversion, HL growth, HV disbursals, Tier C/D/E" accent="#DC2626" />
      <div style={{ display: "grid", gridTemplateColumns: "repeat(4, 1fr)", gap: 12, marginBottom: 16 }}>
        <KPI label="6M Total Logins" value={sum(loginDisb||[], "login")} sub="Branch-level activations" color="#0EA5E9" />
        <KPI label="6M Disbursals" value={sum(loginDisb||[], "disb")} sub="Sanctioned cases" color="#E8A020" />
        <KPI label="Avg Conversion" value={`${avgConv.toFixed(1)}%`} sub="Login → Disbursal rate" color="#DC2626" />
        <KPI label="HV Cases (6M)" value={sum(hvDisb||[], "count")} sub=">₹1Cr disbursals" color="#7C3AED" />
      </div>

      <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 16, marginBottom: 16 }}>
        {/* Login vs Disb */}
        <Card title="Branch Login & Disbursal — Monthly Count">
          <ResponsiveContainer width="100%" height={175}>
            <BarChart data={convData} barCategoryGap="25%">
              <CartesianGrid strokeDasharray="3 3" stroke="#F1F5F9" />
              <XAxis dataKey="month" tick={{ fontSize: 11 }} />
              <YAxis hide />
              <Tooltip />
              <Legend iconSize={10} wrapperStyle={{ fontSize: 11 }} />
              <Bar dataKey="Login" fill="#1A3A5C" radius={[3,3,0,0]}>
                <LabelList dataKey="Login" position="top" style={{ fontSize: 10, fill: "#1A3A5C", fontWeight: 700 }} />
              </Bar>
              <Bar dataKey="Disb" fill="#E8A020" radius={[3,3,0,0]}>
                <LabelList dataKey="Disb" position="top" style={{ fontSize: 10, fill: "#92400E", fontWeight: 700 }} />
              </Bar>
            </BarChart>
          </ResponsiveContainer>
          <Insights items={[
            { label: "Gap", text: `Avg ${(sum(loginDisb||[],"login")/(loginDisb?.length||1)).toFixed(0)} logins vs ${(sum(loginDisb||[],"disb")/(loginDisb?.length||1)).toFixed(0)} disbursals/month — conversion gap is real` },
            { label: "Apr–May Drop", text: "Disbursal count dipped sharply in Apr–May; login volume maintained" },
            { label: "Action", text: "Push spot sanctions and faster credit processing to close the gap" },
          ]} />
        </Card>

        {/* Conversion % */}
        <Card title="Conversion Rate — Login to Disbursal (%)">
          <ResponsiveContainer width="100%" height={175}>
            <BarChart data={convData} barCategoryGap="40%">
              <CartesianGrid strokeDasharray="3 3" stroke="#F1F5F9" />
              <XAxis dataKey="month" tick={{ fontSize: 11 }} />
              <YAxis hide />
              <Tooltip formatter={(v, n) => n === "Conv%" ? `${v}%` : v} />
              <Bar dataKey="Conv%" radius={[5,5,0,0]}>
                {convData.map((d, i) => <Cell key={i} fill={d["Conv%"] < 60 ? "#DC2626" : d["Conv%"] < 75 ? "#E8A020" : "#16A34A"} />)}
                <LabelList dataKey="Conv%" position="top" formatter={v => `${v}%`} style={{ fontSize: 11, fontWeight: 700 }} />
              </Bar>
            </BarChart>
          </ResponsiveContainer>
          <Insights items={[
            { label: "Trend", text: `Avg conversion at ${avgConv.toFixed(1)}% — industry benchmark is typically 75%+` },
            { label: "Best Month", text: `${convData.reduce((best, d) => d["Conv%"] > best["Conv%"] ? d : best, convData[0] || {})?.month} had highest conversion — replicate that approach` },
            { label: "May Concern", text: `May conversion dropped sharply — requires immediate review of pending files` },
          ]} />
        </Card>

        {/* HL YOY */}
        <Card title="YOY HL Growth — FY'25 vs FY'26 (₹ Cr)">
          <ResponsiveContainer width="100%" height={175}>
            <BarChart data={hlData} barCategoryGap="25%">
              <CartesianGrid strokeDasharray="3 3" stroke="#F1F5F9" />
              <XAxis dataKey="month" tick={{ fontSize: 11 }} />
              <YAxis hide />
              <Tooltip formatter={v => typeof v === "number" && v > 50 ? `₹${v}Cr` : `${v}%`} />
              <Legend iconSize={10} wrapperStyle={{ fontSize: 11 }} />
              <Bar dataKey="HL FY'25" fill="#E2E8F0" radius={[3,3,0,0]}>
                <LabelList dataKey="HL FY'25" position="top" formatter={v => `₹${v}`} style={{ fontSize: 9, fill: "#94A3B8" }} />
              </Bar>
              <Bar dataKey="HL FY'26" fill="#1A3A5C" radius={[3,3,0,0]}>
                <LabelList dataKey="HL FY'26" position="top" formatter={v => `₹${v}`} style={{ fontSize: 9, fill: "#1A3A5C", fontWeight: 700 }} />
              </Bar>
            </BarChart>
          </ResponsiveContainer>
          <Insights items={[
            { label: "Mar Spike", text: `Mar HL at ₹${growth?.find(g=>g.month==="Mar")?.hl?.toFixed(1)}Cr — exceptional Q4 close, but not yet replicated in FY'27` },
            { label: "April Reset", text: "Apr FY'27 HL reset lower — Q1 ramp-up needed urgently" },
            { label: "Focus Area", text: "HL growth % lags LAP — targeted training and sourcing push required" },
          ]} />
        </Card>

        {/* HV Disb */}
        <Card title="High Value Disbursals (>₹1Cr) — Count & Value">
          <ResponsiveContainer width="100%" height={175}>
            <BarChart data={hvDisb} barCategoryGap="30%">
              <CartesianGrid strokeDasharray="3 3" stroke="#F1F5F9" />
              <XAxis dataKey="month" tick={{ fontSize: 11 }} />
              <YAxis hide />
              <Tooltip />
              <Legend iconSize={10} wrapperStyle={{ fontSize: 11 }} />
              <Bar dataKey="count" fill="#7C3AED" name="# Cases" radius={[3,3,0,0]}>
                <LabelList dataKey="count" position="top" style={{ fontSize: 10, fill: "#7C3AED", fontWeight: 700 }} />
              </Bar>
              <Bar dataKey="value" fill="#E8A020" name="Value ₹Cr" radius={[3,3,0,0]}>
                <LabelList dataKey="value" position="top" formatter={v => `₹${v}`} style={{ fontSize: 9, fill: "#92400E", fontWeight: 600 }} />
              </Bar>
            </BarChart>
          </ResponsiveContainer>
          <Insights items={[
            { label: "Mar Peak", text: `30 HV cases in Mar worth ₹35Cr — best month by far, driven by year-end push` },
            { label: "Post-Mar Drop", text: "Apr–May HV cases near zero — pipeline rebuild critical for June" },
            { label: "Avg Ticket", text: `6M avg ticket: ₹${(sum(hvDisb||[],"value")/(sum(hvDisb||[],"count")||1)).toFixed(2)}Cr per HV case` },
          ]} />
        </Card>
      </div>

      {/* Tier */}
      <Card title="Tier C/D/E vs A/B — Cheque Handover Amount (₹ Cr)" span2>
        <div style={{ display: "grid", gridTemplateColumns: "3fr 1fr", gap: 20, alignItems: "center" }}>
          <ResponsiveContainer width="100%" height={175}>
            <BarChart data={chTier} barCategoryGap="25%">
              <CartesianGrid strokeDasharray="3 3" stroke="#F1F5F9" />
              <XAxis dataKey="month" tick={{ fontSize: 11 }} />
              <YAxis hide />
              <Tooltip formatter={v => `₹${v}Cr`} />
              <Legend iconSize={10} wrapperStyle={{ fontSize: 11 }} />
              <Bar dataKey="ab" fill="#1A3A5C" name="Tier A & B" radius={[3,3,0,0]}>
                <LabelList dataKey="ab" position="top" formatter={v => `₹${v}`} style={{ fontSize: 9, fill: "#1A3A5C", fontWeight: 700 }} />
              </Bar>
              <Bar dataKey="cde" fill="#DC2626" name="Tier C/D/E" radius={[3,3,0,0]}>
                <LabelList dataKey="cde" position="top" formatter={v => `₹${v}`} style={{ fontSize: 9, fill: "#DC2626", fontWeight: 700 }} />
              </Bar>
            </BarChart>
          </ResponsiveContainer>
          <div>
            <div style={{ marginBottom: 12 }}>
              <div style={{ fontSize: 11, color: "#64748B" }}>Tier A & B (6M)</div>
              <div style={{ fontSize: 18, fontWeight: 800, color: "#1A3A5C" }}>₹{totalAB.toFixed(1)}Cr</div>
              <div style={{ fontSize: 11, fontWeight: 600, color: "#64748B" }}>{((totalAB/(totalAB+totalCDE))*100).toFixed(1)}% share</div>
            </div>
            <div style={{ marginBottom: 12 }}>
              <div style={{ fontSize: 11, color: "#64748B" }}>Tier C/D/E (6M)</div>
              <div style={{ fontSize: 18, fontWeight: 800, color: "#DC2626" }}>₹{totalCDE.toFixed(1)}Cr</div>
              <div style={{ fontSize: 11, fontWeight: 600, color: "#DC2626" }}>{((totalCDE/(totalAB+totalCDE))*100).toFixed(1)}% share</div>
            </div>
            <div style={{ padding: "8px 10px", background: "#FFF1F2", borderRadius: 6, fontSize: 11, color: "#991B1B" }}>
              ⚠️ Tier C/D/E needs activation focus
            </div>
          </div>
        </div>
        <Insights items={[
          { label: "Skewed", text: `Tier A&B dominates at ${((totalAB/(totalAB+totalCDE))*100).toFixed(0)}% — Tier C/D/E branches underpenetrated` },
          { label: "Mar Outlier", text: "Mar saw massive Tier A/B surge — Tier C/D/E couldn't match the pace" },
          { label: "Opportunity", text: "Activating Tier C/D/E branches could add 30–40% incremental volume" },
        ]} />
      </Card>
    </div>
  );
}

// ─── SECTION 4: MARKET SHARE & GROWTH ────────────────────────────────────────
function DisbursalMarketSection({ data }) {
  const { bizTrend, growth } = data;
  const totalHL = sum(growth||[], "hl");
  const totalLAP = sum(growth||[], "lap");
  const totalVol = totalHL + totalLAP;

  const hlLapData = growth?.map(g => ({
    month: g.month, HL: g.hl, LAP: g.lap, Total: +(g.hl + g.lap).toFixed(1),
  })) || [];

  const pieData = [
    { name: "Home Loan (HL)", value: +totalHL.toFixed(1) },
    { name: "LAP", value: +totalLAP.toFixed(1) },
  ];

  return (
    <div>
      <SectionTitle icon="📊" title="Disbursal Market Share & Growth" sub="HL & LAP portfolio analysis — Archana's Section" accent="#7C3AED" />
      <div style={{ display: "grid", gridTemplateColumns: "repeat(4, 1fr)", gap: 12, marginBottom: 16 }}>
        <KPI label="6M HL Volume" value={`₹${totalHL.toFixed(1)}Cr`} color="#1A3A5C" />
        <KPI label="6M LAP Volume" value={`₹${totalLAP.toFixed(1)}Cr`} color="#7C3AED" />
        <KPI label="HL : LAP Mix" value={`${((totalHL/totalVol)*100).toFixed(0)}:${((totalLAP/totalVol)*100).toFixed(0)}`} sub="Portfolio split" color="#E8A020" />
        <KPI label="Total 6M Volume" value={`₹${totalVol.toFixed(1)}Cr`} color="#16A34A" />
      </div>

      <div style={{ display: "grid", gridTemplateColumns: "3fr 2fr", gap: 16, marginBottom: 16 }}>
        <Card title="Overall Disbursal Trend — 6 Months (₹ Cr)">
          <ResponsiveContainer width="100%" height={195}>
            <ComposedChart data={bizTrend}>
              <defs>
                <linearGradient id="dg" x1="0" y1="0" x2="0" y2="1">
                  <stop offset="5%" stopColor="#1A3A5C" stopOpacity={0.18} />
                  <stop offset="95%" stopColor="#1A3A5C" stopOpacity={0} />
                </linearGradient>
              </defs>
              <CartesianGrid strokeDasharray="3 3" stroke="#F1F5F9" />
              <XAxis dataKey="month" tick={{ fontSize: 11 }} />
              <YAxis hide />
              <Tooltip formatter={v => `₹${v}Cr`} />
              <Area type="monotone" dataKey="value" fill="url(#dg)" stroke="none" />
              <Line type="monotone" dataKey="value" stroke="#1A3A5C" strokeWidth={3} dot={{ r: 5, fill: "#E8A020", strokeWidth: 2, stroke: "#fff" }} name="Disbursal ₹Cr">
                <LabelList dataKey="value" position="top" formatter={v => `₹${v}`} style={{ fontSize: 10, fill: "#1A3A5C", fontWeight: 700 }} />
              </Line>
            </ComposedChart>
          </ResponsiveContainer>
          <Insights items={[
            { label: "Mar Peak", text: `Mar at ₹${bizTrend?.find(b=>b.month==="Mar")?.value}Cr — single month record in 6M window` },
            { label: "FY'27 Start", text: `Apr ₹${bizTrend?.find(b=>b.month==="Apr")?.value}Cr → May ₹${bizTrend?.find(b=>b.month==="May")?.value}Cr — healthy ramp in Q1` },
            { label: "Run Rate", text: `6M avg ₹${(sum(bizTrend||[],"value")/(bizTrend?.length||1)).toFixed(1)}Cr/month — annualised ₹${((sum(bizTrend||[],"value")/(bizTrend?.length||1))*12).toFixed(0)}Cr` },
          ]} />
        </Card>

        <Card title="Portfolio Mix — HL vs LAP">
          <div style={{ display: "flex", flexDirection: "column", alignItems: "center" }}>
            <ResponsiveContainer width="100%" height={175}>
              <PieChart>
                <Pie data={pieData} cx="50%" cy="50%" innerRadius={45} outerRadius={70} paddingAngle={4} dataKey="value"
                  label={({ name, value }) => `${name}: ₹${value}Cr`} labelLine={false}>
                  <Cell fill="#1A3A5C" />
                  <Cell fill="#7C3AED" />
                </Pie>
                <Tooltip formatter={v => `₹${v}Cr`} />
              </PieChart>
            </ResponsiveContainer>
          </div>
          <Insights items={[
            { label: "LAP Dominant", text: `LAP at ${((totalLAP/totalVol)*100).toFixed(0)}% — over-indexed vs typical industry mix` },
            { label: "HL Opportunity", text: `HL under-represented at ${((totalHL/totalVol)*100).toFixed(0)}% — room to grow` },
          ]} />
        </Card>
      </div>

      <Card title="HL vs LAP Monthly Volume — Stacked (₹ Cr)" span2>
        <ResponsiveContainer width="100%" height={185}>
          <ComposedChart data={hlLapData}>
            <CartesianGrid strokeDasharray="3 3" stroke="#F1F5F9" />
            <XAxis dataKey="month" tick={{ fontSize: 11 }} />
            <YAxis hide />
            <Tooltip formatter={v => `₹${v}Cr`} />
            <Legend iconSize={10} wrapperStyle={{ fontSize: 11 }} />
            <Bar dataKey="HL" fill="#1A3A5C" stackId="a">
              <LabelList dataKey="HL" position="insideTop" formatter={v => `₹${v}`} style={{ fontSize: 9, fill: "#fff", fontWeight: 600 }} />
            </Bar>
            <Bar dataKey="LAP" fill="#7C3AED" stackId="a" radius={[3,3,0,0]}>
              <LabelList dataKey="LAP" position="insideTop" formatter={v => `₹${v}`} style={{ fontSize: 9, fill: "#fff", fontWeight: 600 }} />
            </Bar>
            <Line type="monotone" dataKey="Total" stroke="#E8A020" strokeWidth={2.5} dot={{ r: 4 }} name="Total">
              <LabelList dataKey="Total" position="top" formatter={v => `₹${v}`} style={{ fontSize: 10, fill: "#92400E", fontWeight: 700 }} />
            </Line>
          </ComposedChart>
        </ResponsiveContainer>
        <Insights items={[
          { label: "Peak Mar", text: `Combined ₹${hlLapData.find(d=>d.month==="Mar")?.Total}Cr in Mar — both HL and LAP contributed` },
          { label: "LAP Growth Engine", text: "LAP is the primary growth driver; HL is consistent but lower velocity" },
          { label: "Q1 FY'27", text: `May total ₹${hlLapData.find(d=>d.month==="May")?.Total}Cr — recovering from Apr reset` },
        ]} />
      </Card>
    </div>
  );
}

// ─── SECTION 5: VISITS & LOCATIONS ───────────────────────────────────────────
function OperationsSection({ data }) {
  const { visits, loginDisb, locations } = data;
  const top5 = locations?.slice(0, 5) || [];
  const bottom5 = locations?.slice(-5).reverse() || [];

  const stateMap = {};
  locations?.forEach(l => { stateMap[l.state] = (stateMap[l.state] || 0) + l.amount; });
  const stateData = Object.entries(stateMap)
    .map(([state, amount]) => ({ state: state.length > 9 ? state.slice(0, 9) + "." : state, amount: +amount.toFixed(1) }))
    .sort((a, b) => b.amount - a.amount).slice(0, 7);

  const opsData = visits?.map((v, i) => ({
    month: v.month, Visits: v.visits,
    Login: loginDisb?.[i]?.login || 0, Disb: loginDisb?.[i]?.disb || 0,
  })) || [];

  return (
    <div>
      <SectionTitle icon="🗺️" title="Visits, Logins, Disbursals & Locations" sub="Operational footprint across 6 months" accent="#0EA5E9" />
      <div style={{ display: "grid", gridTemplateColumns: "repeat(4, 1fr)", gap: 12, marginBottom: 16 }}>
        <KPI label="Total Visits (6M)" value={sum(visits||[],"visits").toLocaleString()} sub="Sampark engagements" color="#0EA5E9" />
        <KPI label="Total Logins (6M)" value={sum(loginDisb||[],"login").toLocaleString()} color="#1A3A5C" />
        <KPI label="Total Disbursals (6M)" value={sum(loginDisb||[],"disb").toLocaleString()} color="#16A34A" />
        <KPI label="Top City" value={locations?.[0]?.city||"—"} sub={`₹${locations?.[0]?.amount?.toFixed(2)}Cr`} color="#E8A020" />
      </div>

      <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 16, marginBottom: 16 }}>
        <Card title="Sampark Visit Engagement — Monthly Trend">
          <ResponsiveContainer width="100%" height={175}>
            <BarChart data={visits} barCategoryGap="35%">
              <CartesianGrid strokeDasharray="3 3" stroke="#F1F5F9" />
              <XAxis dataKey="month" tick={{ fontSize: 11 }} />
              <YAxis hide />
              <Tooltip />
              <Bar dataKey="visits" name="Visits" radius={[5,5,0,0]}>
                {visits?.map((_, i) => <Cell key={i} fill={COLORS[i % 4]} />)}
                <LabelList dataKey="visits" position="top" style={{ fontSize: 10, fontWeight: 700 }} />
              </Bar>
            </BarChart>
          </ResponsiveContainer>
          <Insights items={[
            { label: "Strong Growth", text: `FY'27 visits surging — Apr 1,770 → May 2,715 (+53% month-on-month)` },
            { label: "Engagement Up", text: "FY'26 avg 1,900/month vs FY'25 avg 1,100/month — consistent engagement growth" },
            { label: "May Peak", text: "May '27 is the highest visit count in the 6M window — field team in full swing" },
          ]} />
        </Card>

        <Card title="Login vs Disbursal vs Visits — Combined View">
          <ResponsiveContainer width="100%" height={175}>
            <BarChart data={opsData} barCategoryGap="20%">
              <CartesianGrid strokeDasharray="3 3" stroke="#F1F5F9" />
              <XAxis dataKey="month" tick={{ fontSize: 11 }} />
              <YAxis hide />
              <Tooltip />
              <Legend iconSize={10} wrapperStyle={{ fontSize: 11 }} />
              <Bar dataKey="Login" fill="#1A3A5C" radius={[3,3,0,0]}>
                <LabelList dataKey="Login" position="top" style={{ fontSize: 9, fill: "#1A3A5C", fontWeight: 700 }} />
              </Bar>
              <Bar dataKey="Disb" fill="#16A34A" radius={[3,3,0,0]}>
                <LabelList dataKey="Disb" position="top" style={{ fontSize: 9, fill: "#16A34A", fontWeight: 700 }} />
              </Bar>
            </BarChart>
          </ResponsiveContainer>
          <Insights items={[
            { label: "Mar Best", text: `Mar had ${loginDisb?.find(d=>d.month==="Mar")?.login||0} logins — highest in 6 months` },
            { label: "Apr–May Dip", text: "Disbursals dipped in Apr–May despite steady logins — processing lag concern" },
            { label: "Balance", text: "Mar and Feb show best login-to-disbursal balance in the period" },
          ]} />
        </Card>
      </div>

      <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr 1fr", gap: 16 }}>
        <Card title="🏙 Top 5 Cities by Volume">
          {top5.map((loc, i) => (
            <div key={i} style={{ display: "flex", justifyContent: "space-between", alignItems: "center", padding: "7px 0", borderBottom: "1px solid #F1F5F9" }}>
              <div>
                <div style={{ fontSize: 12, fontWeight: 600, color: "#0F172A" }}>{loc.city}</div>
                <div style={{ fontSize: 10, color: "#94A3B8" }}>{loc.state}</div>
              </div>
              <div style={{ fontSize: 12, fontWeight: 800, color: "#16A34A" }}>₹{loc.amount}Cr</div>
            </div>
          ))}
          <Insights items={[
            { label: "NCR Dominates", text: "Delhi + Gurugram account for largest share — strong NCR presence" },
          ]} />
        </Card>

        <Card title="📍 Focus Cities (Low Volume)">
          {bottom5.map((loc, i) => (
            <div key={i} style={{ display: "flex", justifyContent: "space-between", alignItems: "center", padding: "7px 0", borderBottom: "1px solid #F1F5F9" }}>
              <div>
                <div style={{ fontSize: 12, fontWeight: 600, color: "#0F172A" }}>{loc.city}</div>
                <div style={{ fontSize: 10, color: "#94A3B8" }}>{loc.state}</div>
              </div>
              <div style={{ fontSize: 12, fontWeight: 800, color: "#E8A020" }}>₹{loc.amount}Cr</div>
            </div>
          ))}
          <Insights items={[
            { label: "Growth Zones", text: "These cities have headroom — targeted activation could 2-3x their contribution" },
          ]} />
        </Card>

        <Card title="State-wise Distribution (₹ Cr)">
          <ResponsiveContainer width="100%" height={175}>
            <BarChart data={stateData} layout="vertical" barCategoryGap="20%">
              <XAxis type="number" hide />
              <YAxis type="category" dataKey="state" tick={{ fontSize: 10 }} width={65} />
              <Tooltip formatter={v => `₹${v}Cr`} />
              <Bar dataKey="amount" radius={[0,4,4,0]}>
                {stateData.map((_, i) => <Cell key={i} fill={COLORS[i % COLORS.length]} />)}
                <LabelList dataKey="amount" position="right" formatter={v => `₹${v}`} style={{ fontSize: 9, fontWeight: 700 }} />
              </Bar>
            </BarChart>
          </ResponsiveContainer>
          <Insights items={[
            { label: "Concentration", text: "Top 3 states contribute majority — geographic diversification needed" },
          ]} />
        </Card>
      </div>
    </div>
  );
}

// ─── SECTION 6: GOALS & TARGETS ───────────────────────────────────────────────
function GoalsSection({ data }) {
  const { fy27Targets, bizTrend } = data;
  const targets = fy27Targets?.monthly || [];
  const avgMonthly = sum(bizTrend||[], "value") / (bizTrend?.length || 1);
  const projectedFY27 = +(avgMonthly * 12).toFixed(0);

  const trackData = [
    { month: "Apr", Actual: bizTrend?.find(b=>b.month==="Apr")?.value || 0, "AOP 1": targets[0]?.aop1 || 0, "AOP 2": targets[0]?.aop2 || 0 },
    { month: "May", Actual: bizTrend?.find(b=>b.month==="May")?.value || 0, "AOP 1": targets[1]?.aop1 || 0, "AOP 2": targets[1]?.aop2 || 0 },
    { month: "Jun (Target)", Actual: null, "AOP 1": targets[2]?.aop1 || 0, "AOP 2": targets[2]?.aop2 || 0 },
  ];

  const aprActual = bizTrend?.find(b=>b.month==="Apr")?.value || 0;
  const mayActual = bizTrend?.find(b=>b.month==="May")?.value || 0;
  const aprAop1 = targets[0]?.aop1 || 1;
  const mayAop1 = targets[1]?.aop1 || 1;

  return (
    <div>
      <SectionTitle icon="🎯" title="Goals for June & FY'27 Outlook" sub="Monthly targets, projections & full-year trajectory" accent="#16A34A" />

      <div style={{ display: "grid", gridTemplateColumns: "repeat(4, 1fr)", gap: 12, marginBottom: 16 }}>
        <div style={{ background: "linear-gradient(135deg, #1A3A5C, #0F2744)", borderRadius: 10, padding: "14px 16px", color: "#fff" }}>
          <div style={{ fontSize: 10, color: "#94A3B8", textTransform: "uppercase", letterSpacing: "0.06em", marginBottom: 4 }}>June AOP 1 Target</div>
          <div style={{ fontSize: 24, fontWeight: 900 }}>₹{targets[2]?.aop1?.toFixed(0)||"—"}Cr</div>
          <div style={{ fontSize: 11, color: "#94A3B8", marginTop: 4 }}>Monthly stretch goal</div>
        </div>
        <div style={{ background: "linear-gradient(135deg, #7C3AED, #5B21B6)", borderRadius: 10, padding: "14px 16px", color: "#fff" }}>
          <div style={{ fontSize: 10, color: "#C4B5FD", textTransform: "uppercase", letterSpacing: "0.06em", marginBottom: 4 }}>June AOP 2 Target</div>
          <div style={{ fontSize: 24, fontWeight: 900 }}>₹{targets[2]?.aop2?.toFixed(0)||"—"}Cr</div>
          <div style={{ fontSize: 11, color: "#C4B5FD", marginTop: 4 }}>Aspirational target</div>
        </div>
        <div style={{ background: "linear-gradient(135deg, #16A34A, #15803D)", borderRadius: 10, padding: "14px 16px", color: "#fff" }}>
          <div style={{ fontSize: 10, color: "#BBF7D0", textTransform: "uppercase", letterSpacing: "0.06em", marginBottom: 4 }}>FY'27 AOP 1 Annual</div>
          <div style={{ fontSize: 24, fontWeight: 900 }}>₹{fy27Targets?.aop1Annual?.toFixed(0)||"—"}Cr</div>
          <div style={{ fontSize: 11, color: "#BBF7D0", marginTop: 4 }}>Full year budget</div>
        </div>
        <div style={{ background: "linear-gradient(135deg, #E8A020, #D97706)", borderRadius: 10, padding: "14px 16px", color: "#fff" }}>
          <div style={{ fontSize: 10, color: "#FEF3C7", textTransform: "uppercase", letterSpacing: "0.06em", marginBottom: 4 }}>Projected Run Rate</div>
          <div style={{ fontSize: 24, fontWeight: 900 }}>₹{projectedFY27}Cr</div>
          <div style={{ fontSize: 11, color: "#FEF3C7", marginTop: 4 }}>Annualised 6M avg × 12</div>
        </div>
      </div>

      <div style={{ display: "grid", gridTemplateColumns: "3fr 2fr", gap: 16, marginBottom: 16 }}>
        <Card title="Q1 FY'27 Actuals vs AOP Targets (₹ Cr)">
          <ResponsiveContainer width="100%" height={195}>
            <BarChart data={trackData} barCategoryGap="25%">
              <CartesianGrid strokeDasharray="3 3" stroke="#F1F5F9" />
              <XAxis dataKey="month" tick={{ fontSize: 11 }} />
              <YAxis hide />
              <Tooltip formatter={v => v != null ? `₹${Number(v).toFixed(1)}Cr` : "Upcoming"} />
              <Legend iconSize={10} wrapperStyle={{ fontSize: 11 }} />
              <Bar dataKey="AOP 1" fill="#CBD5E1" radius={[3,3,0,0]}>
                <LabelList dataKey="AOP 1" position="top" formatter={v => `₹${v}`} style={{ fontSize: 9, fill: "#64748B" }} />
              </Bar>
              <Bar dataKey="AOP 2" fill="#E2E8F0" radius={[3,3,0,0]}>
                <LabelList dataKey="AOP 2" position="top" formatter={v => `₹${v}`} style={{ fontSize: 9, fill: "#94A3B8" }} />
              </Bar>
              <Bar dataKey="Actual" fill="#16A34A" radius={[3,3,0,0]}>
                <LabelList dataKey="Actual" position="top" formatter={v => v != null ? `₹${v}` : "TBD"} style={{ fontSize: 10, fill: "#16A34A", fontWeight: 700 }} />
              </Bar>
            </BarChart>
          </ResponsiveContainer>
          <Insights items={[
            { label: "Apr Tracking", text: `₹${aprActual}Cr vs ₹${aprAop1}Cr AOP1 — ${((aprActual/aprAop1)*100).toFixed(0)}% of target achieved` },
            { label: "May Tracking", text: `₹${mayActual}Cr vs ₹${mayAop1}Cr AOP1 — ${((mayActual/mayAop1)*100).toFixed(0)}% of target achieved` },
            { label: "June Push", text: `Need ₹${targets[2]?.aop1?.toFixed(0)}Cr in June to stay on AOP1 pace — strong pipeline critical` },
          ]} />
        </Card>

        {/* Progress bars */}
        <Card title="FY'27 Annual Tracking">
          <div style={{ paddingTop: 8 }}>
            {[
              { label: "AOP 1 Tracking", budget: fy27Targets?.aop1Annual, color: "#1A3A5C" },
              { label: "AOP 2 Tracking", budget: fy27Targets?.aop2Annual, color: "#7C3AED" },
            ].map((item, i) => {
              const pct = Math.min(100, (projectedFY27 / (item.budget || 1)) * 100);
              return (
                <div key={i} style={{ marginBottom: 20 }}>
                  <div style={{ display: "flex", justifyContent: "space-between", marginBottom: 5 }}>
                    <span style={{ fontSize: 11, fontWeight: 600, color: "#64748B" }}>{item.label}</span>
                    <span style={{ fontSize: 11, fontWeight: 700, color: item.color }}>₹{item.budget}Cr</span>
                  </div>
                  <div style={{ height: 10, background: "#F1F5F9", borderRadius: 5, overflow: "hidden", marginBottom: 4 }}>
                    <div style={{ width: `${pct}%`, height: "100%", background: `linear-gradient(90deg, ${item.color}, ${item.color}99)`, borderRadius: 5 }} />
                  </div>
                  <div style={{ fontSize: 11, color: "#94A3B8" }}>{pct.toFixed(1)}% run rate tracking</div>
                </div>
              );
            })}
            <div style={{ marginTop: 16, padding: "10px 12px", background: "#F0FDF4", borderRadius: 8 }}>
              <div style={{ fontSize: 11, fontWeight: 700, color: "#166534", marginBottom: 3 }}>Projected FY'27</div>
              <div style={{ fontSize: 20, fontWeight: 900, color: "#16A34A" }}>₹{projectedFY27}Cr</div>
              <div style={{ fontSize: 10, color: "#22C55E" }}>Based on 6M average × 12</div>
            </div>
          </div>
        </Card>
      </div>

      {/* Monthly targets table */}
      <Card title="June 2026 — Monthly Target Schedule" span2>
        <table style={{ width: "100%", borderCollapse: "collapse", fontSize: 12 }}>
          <thead>
            <tr style={{ background: "#F8FAFC" }}>
              {["Month","AOP 1 Target","AOP 2 Target","Actual Achieved","vs AOP 1"].map(h => (
                <th key={h} style={{ padding: "9px 14px", textAlign: "left", fontWeight: 700, color: "#475569", fontSize: 10, textTransform: "uppercase", letterSpacing: "0.05em" }}>{h}</th>
              ))}
            </tr>
          </thead>
          <tbody>
            {targets.map((t, i) => {
              const actual = i === 0 ? (bizTrend?.find(b=>b.month==="Apr")?.value || null)
                           : i === 1 ? (bizTrend?.find(b=>b.month==="May")?.value || null) : null;
              const onTrack = actual != null && actual >= t.aop1;
              return (
                <tr key={i} style={{ borderBottom: "1px solid #F1F5F9" }}>
                  <td style={{ padding: "9px 14px", fontWeight: 700, color: "#0F172A" }}>{t.month}</td>
                  <td style={{ padding: "9px 14px", color: "#1A3A5C", fontWeight: 600 }}>₹{t.aop1?.toFixed(1)}Cr</td>
                  <td style={{ padding: "9px 14px", color: "#7C3AED", fontWeight: 600 }}>₹{t.aop2?.toFixed(1)}Cr</td>
                  <td style={{ padding: "9px 14px", fontWeight: 700, color: actual ? "#0F172A" : "#94A3B8" }}>
                    {actual != null ? `₹${actual.toFixed(1)}Cr` : "—"}
                  </td>
                  <td style={{ padding: "9px 14px" }}>
                    {actual != null ? (
                      <span style={{ padding: "3px 10px", borderRadius: 20, fontSize: 10, fontWeight: 700, background: onTrack ? "#DCFCE7" : "#FEF3C7", color: onTrack ? "#16A34A" : "#D97706" }}>
                        {onTrack ? "✅ On Track" : `${((actual/t.aop1)*100).toFixed(0)}% — Needs Push`}
                      </span>
                    ) : (
                      <span style={{ padding: "3px 10px", borderRadius: 20, fontSize: 10, fontWeight: 700, background: "#EFF6FF", color: "#3B82F6" }}>🎯 Upcoming</span>
                    )}
                  </td>
                </tr>
              );
            })}
          </tbody>
        </table>
        <Insights items={[
          { label: "June Priority", text: `Must hit ₹${targets[2]?.aop1?.toFixed(0)}Cr (AOP1) or ₹${targets[2]?.aop2?.toFixed(0)}Cr (AOP2) — plan backwards from there` },
          { label: "YTD Gap", text: `If Jun hits AOP1, FY'27 Q1 closes at ~₹${((aprActual||0)+(mayActual||0)+(targets[2]?.aop1||0)).toFixed(0)}Cr total` },
          { label: "Annual Pace", text: `On current run rate, FY'27 projects to ₹${projectedFY27}Cr — ${((projectedFY27/(fy27Targets?.aop1Annual||1))*100).toFixed(0)}% of AOP1` },
        ]} />
      </Card>
    </div>
  );
}

// ─── NAV & APP ────────────────────────────────────────────────────────────────
const NAV = [
  { id: "leaders",    icon: "✉️",  label: "Leader's Desk" },
  { id: "well",       icon: "🏆",  label: "What Went Well" },
  { id: "better",     icon: "⚠️",  label: "Could Be Better" },
  { id: "market",     icon: "📊",  label: "Market & Growth" },
  { id: "operations", icon: "🗺️",  label: "Visits & Locations" },
  { id: "goals",      icon: "🎯",  label: "Goals & Targets" },
];

export default function Newsletter() {
  const [excelData, setExcelData] = useState(null);
  const [dsaName, setDsaName]     = useState("");
  const [active, setActive]       = useState("leaders");
  const [loading, setLoading]     = useState(false);
  const [exporting, setExporting] = useState(false);
  const fileRef = useRef(null);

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
        alert("Error reading file: " + err.message);
      } finally { setLoading(false); }
    };
    reader.readAsArrayBuffer(file);
  }, []);

  const handleExport = useCallback(() => {
    setExporting(true);
    // Give React time to render the hidden full-report div before printing
    setTimeout(() => { window.print(); setExporting(false); }, 600);
  }, []);

  const renderSection = () => {
    if (!excelData) return null;
    const props = { data: excelData, dsaName };
    switch (active) {
      case "leaders":    return <LeadersDeskSection {...props} />;
      case "well":       return <WhatWentWellSection {...props} />;
      case "better":     return <WhatCouldBeBetterSection {...props} />;
      case "market":     return <DisbursalMarketSection {...props} />;
      case "operations": return <OperationsSection {...props} />;
      case "goals":      return <GoalsSection {...props} />;
      default: return null;
    }
  };

  return (
    <>
      <style>{`
        @import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700;800;900&display=swap');
        *, *::before, *::after { box-sizing: border-box; margin: 0; padding: 0; }
        body { font-family: 'Inter', sans-serif; background: #F1F5F9; }
        .full-report-print { display: none; }
        @media print {
          .no-print { display: none !important; }
          .print-wrap { display: none !important; }
          .full-report-print { display: block !important; }
          body { background: #fff !important; font-size: 11px !important; }
          * { -webkit-print-color-adjust: exact !important; print-color-adjust: exact !important; }
          @page { margin: 10mm; size: A4 landscape; }
          .print-section { page-break-after: always; break-after: page; padding: 20px 28px; background: #fff; }
          .print-section:last-child { page-break-after: avoid; break-after: avoid; }
        }
      `}</style>

      <div style={{ display: "flex", minHeight: "100vh" }}>
        {/* SIDEBAR */}
        <div className="no-print" style={{
          width: 220, background: "#0F2744", color: "#fff",
          display: "flex", flexDirection: "column",
          position: "fixed", top: 0, left: 0, bottom: 0, zIndex: 100, overflowY: "auto",
        }}>
          <div style={{ padding: "20px 16px 16px", borderBottom: "1px solid rgba(255,255,255,0.1)" }}>
            {BRAND.logo
              ? <img src={BRAND.logo} alt="Logo" style={{ height: 36, marginBottom: 10 }} />
              : <div style={{ width: 40, height: 40, borderRadius: 8, background: "linear-gradient(135deg,#E8A020,#F59E0B)", display: "flex", alignItems: "center", justifyContent: "center", fontSize: 18, fontWeight: 900, color: "#1A3A5C", marginBottom: 10 }}>U</div>
            }
            <div style={{ fontSize: 13, fontWeight: 800, color: "#fff" }}>DSA Newsletter</div>
            <div style={{ fontSize: 10, color: "#94A3B8", marginTop: 2 }}>June 2026 Edition</div>
          </div>

          {dsaName && (
            <div style={{ padding: "10px 16px", background: "rgba(232,160,32,0.15)", borderBottom: "1px solid rgba(255,255,255,0.08)" }}>
              <div style={{ fontSize: 9, color: "#94A3B8", textTransform: "uppercase", letterSpacing: "0.08em" }}>DSA Partner</div>
              <div style={{ fontSize: 13, fontWeight: 700, color: "#E8A020", marginTop: 1 }}>{dsaName}</div>
            </div>
          )}

          <nav style={{ flex: 1, padding: "10px 0" }}>
            {NAV.map(item => (
              <button key={item.id} onClick={() => setActive(item.id)} disabled={!excelData}
                style={{
                  width: "100%", background: active === item.id ? "rgba(232,160,32,0.2)" : "transparent",
                  border: "none", cursor: excelData ? "pointer" : "not-allowed",
                  borderLeft: `3px solid ${active === item.id ? "#E8A020" : "transparent"}`,
                  padding: "11px 16px", textAlign: "left", display: "flex", alignItems: "center", gap: 9,
                  opacity: excelData ? 1 : 0.4, transition: "all 0.15s",
                }}>
                <span style={{ fontSize: 15 }}>{item.icon}</span>
                <span style={{ fontSize: 12, fontWeight: active === item.id ? 700 : 500, color: active === item.id ? "#E8A020" : "#CBD5E1", lineHeight: 1.3 }}>
                  {item.label}
                </span>
              </button>
            ))}
          </nav>

          <div style={{ padding: "14px 16px", borderTop: "1px solid rgba(255,255,255,0.1)", display: "flex", flexDirection: "column", gap: 8 }}>
            <input ref={fileRef} type="file" accept=".xlsx,.xls" onChange={handleFile} style={{ display: "none" }} />
            <button onClick={() => fileRef.current?.click()} style={{ width: "100%", padding: "9px 0", borderRadius: 7, background: "rgba(255,255,255,0.1)", border: "1px solid rgba(255,255,255,0.2)", color: "#fff", fontSize: 12, fontWeight: 600, cursor: "pointer" }}>
              {loading ? "⏳ Loading..." : "📂 Upload Excel"}
            </button>
            <button onClick={handleExport} disabled={!excelData || exporting} style={{ width: "100%", padding: "9px 0", borderRadius: 7, background: excelData ? "linear-gradient(135deg,#E8A020,#F59E0B)" : "rgba(255,255,255,0.1)", border: "none", color: excelData ? "#0F2744" : "#94A3B8", fontSize: 12, fontWeight: 700, cursor: excelData ? "pointer" : "not-allowed" }}>
              {exporting ? "⏳ Exporting..." : "📄 Export PDF"}
            </button>
          </div>
        </div>

        {/* FULL REPORT — hidden on screen, shown only on print — all 6 sections */}
        {excelData && (
          <div className="full-report-print">
            {/* Cover banner */}
            <div style={{ background: "linear-gradient(135deg,#1A3A5C,#0F2744)", padding: "28px 36px", display: "flex", justifyContent: "space-between", alignItems: "center" }}>
              <div>
                <div style={{ fontSize: 11, color: "#94A3B8", textTransform: "uppercase", letterSpacing: "0.1em", marginBottom: 6 }}>DSA Performance Newsletter</div>
                <div style={{ fontSize: 28, fontWeight: 900, color: "#fff" }}>{dsaName}</div>
                <div style={{ fontSize: 14, color: "#E8A020", marginTop: 4, fontWeight: 600 }}>Q4 FY'26 + Q1 FY'27 — Jan to May 2026 • 6-Month Review</div>
              </div>
              <div style={{ textAlign: "right" }}>
                {BRAND.logo
                  ? <img src={BRAND.logo} alt="Logo" style={{ height: 48, marginBottom: 8 }} />
                  : <div style={{ width: 56, height: 56, borderRadius: 12, background: "linear-gradient(135deg,#E8A020,#F59E0B)", display: "flex", alignItems: "center", justifyContent: "center", fontSize: 24, fontWeight: 900, color: "#1A3A5C", marginLeft: "auto", marginBottom: 8 }}>U</div>
                }
                <div style={{ fontSize: 12, color: "#94A3B8" }}>June 2026 Edition</div>
                <div style={{ fontSize: 11, color: "#64748B", marginTop: 2 }}>Prepared for: {dsaName}</div>
              </div>
            </div>

            {/* Section 1 */}
            <div className="print-section">
              <div style={{ display: "flex", alignItems: "center", gap: 8, padding: "8px 12px", background: "#F8FAFC", borderLeft: "4px solid #E8A020", borderRadius: "0 6px 6px 0", marginBottom: 16 }}>
                <span style={{ fontSize: 14 }}>✉️</span>
                <span style={{ fontSize: 13, fontWeight: 800, color: "#1A3A5C" }}>Section 1 — From the Leader's Desk</span>
              </div>
              <LeadersDeskSection dsaName={dsaName} data={excelData} />
            </div>

            {/* Section 2 */}
            <div className="print-section">
              <div style={{ display: "flex", alignItems: "center", gap: 8, padding: "8px 12px", background: "#F0FDF4", borderLeft: "4px solid #16A34A", borderRadius: "0 6px 6px 0", marginBottom: 16 }}>
                <span style={{ fontSize: 14 }}>🏆</span>
                <span style={{ fontSize: 13, fontWeight: 800, color: "#166534" }}>Section 2 — What Went Well</span>
              </div>
              <WhatWentWellSection data={excelData} />
            </div>

            {/* Section 3 */}
            <div className="print-section">
              <div style={{ display: "flex", alignItems: "center", gap: 8, padding: "8px 12px", background: "#FFF1F2", borderLeft: "4px solid #DC2626", borderRadius: "0 6px 6px 0", marginBottom: 16 }}>
                <span style={{ fontSize: 14 }}>⚠️</span>
                <span style={{ fontSize: 13, fontWeight: 800, color: "#991B1B" }}>Section 3 — What Could Be Better</span>
              </div>
              <WhatCouldBeBetterSection data={excelData} />
            </div>

            {/* Section 4 */}
            <div className="print-section">
              <div style={{ display: "flex", alignItems: "center", gap: 8, padding: "8px 12px", background: "#F5F3FF", borderLeft: "4px solid #7C3AED", borderRadius: "0 6px 6px 0", marginBottom: 16 }}>
                <span style={{ fontSize: 14 }}>📊</span>
                <span style={{ fontSize: 13, fontWeight: 800, color: "#5B21B6" }}>Section 4 — Disbursal Market Share & Growth</span>
              </div>
              <DisbursalMarketSection data={excelData} />
            </div>

            {/* Section 5 */}
            <div className="print-section">
              <div style={{ display: "flex", alignItems: "center", gap: 8, padding: "8px 12px", background: "#EFF6FF", borderLeft: "4px solid #0EA5E9", borderRadius: "0 6px 6px 0", marginBottom: 16 }}>
                <span style={{ fontSize: 14 }}>🗺️</span>
                <span style={{ fontSize: 13, fontWeight: 800, color: "#0369A1" }}>Section 5 — Visits, Logins, Disbursals & Locations</span>
              </div>
              <OperationsSection data={excelData} />
            </div>

            {/* Section 6 */}
            <div className="print-section">
              <div style={{ display: "flex", alignItems: "center", gap: 8, padding: "8px 12px", background: "#F0FDF4", borderLeft: "4px solid #16A34A", borderRadius: "0 6px 6px 0", marginBottom: 16 }}>
                <span style={{ fontSize: 14 }}>🎯</span>
                <span style={{ fontSize: 13, fontWeight: 800, color: "#166534" }}>Section 6 — Goals for June & FY'27 Outlook</span>
              </div>
              <GoalsSection data={excelData} />
            </div>

            {/* Footer */}
            <div style={{ padding: "16px 28px", background: "#0F2744", display: "flex", justifyContent: "space-between", alignItems: "center" }}>
              <div style={{ fontSize: 11, color: "#64748B" }}>Confidential — For internal use only</div>
              <div style={{ fontSize: 11, color: "#94A3B8" }}>{dsaName} • June 2026 Newsletter • Q4 FY'26 + Q1 FY'27</div>
              <div style={{ fontSize: 11, color: "#64748B" }}>Prepared by: Business Intelligence Team</div>
            </div>
          </div>
        )}

        {/* MAIN */}
        <div className="print-wrap" style={{ marginLeft: 220, flex: 1 }}>
          <div className="no-print" style={{ background: "#fff", borderBottom: "1px solid #E2E8F0", padding: "12px 28px", display: "flex", justifyContent: "space-between", alignItems: "center", position: "sticky", top: 0, zIndex: 50 }}>
            <div>
              <div style={{ fontSize: 16, fontWeight: 800, color: "#0F172A" }}>
                {NAV.find(n => n.id === active)?.icon} {NAV.find(n => n.id === active)?.label}
              </div>
              {dsaName && <div style={{ fontSize: 11, color: "#64748B" }}>{dsaName} — Q4 FY'26 + Q1 FY'27 (6 months)</div>}
            </div>
            <div style={{ fontSize: 11, color: "#94A3B8" }}>Jan–May 2026 data scope</div>
          </div>

          <div className="print-area" style={{ padding: "24px 28px", maxWidth: 1140, margin: "0 auto" }}>
            {!excelData ? (
              <div style={{ display: "flex", flexDirection: "column", alignItems: "center", justifyContent: "center", minHeight: "70vh", textAlign: "center" }}>
                <div style={{ width: 90, height: 90, borderRadius: "50%", background: "linear-gradient(135deg,#EFF6FF,#DBEAFE)", display: "flex", alignItems: "center", justifyContent: "center", fontSize: 36, marginBottom: 20 }}>📊</div>
                <h2 style={{ fontSize: 22, fontWeight: 800, color: "#0F172A", marginBottom: 8 }}>Upload Your DSA Excel File</h2>
                <p style={{ fontSize: 13, color: "#64748B", maxWidth: 360, lineHeight: 1.7, marginBottom: 24 }}>
                  Upload the monthly Excel report to auto-populate all 6 newsletter sections with charts, insights, and targets.
                </p>
                <button onClick={() => fileRef.current?.click()} style={{ padding: "12px 28px", borderRadius: 9, background: "linear-gradient(135deg,#1A3A5C,#0F2744)", border: "none", color: "#fff", fontSize: 14, fontWeight: 700, cursor: "pointer" }}>
                  📂 Upload Excel File
                </button>
                <p style={{ fontSize: 11, color: "#94A3B8", marginTop: 12 }}>Supports .xlsx and .xls formats</p>
              </div>
            ) : renderSection()}
          </div>
        </div>
      </div>
    </>
  );
}
