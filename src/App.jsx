import { useState, useCallback, useEffect, useRef, Component } from "react";
import * as XLSX from "xlsx";
import { supabase, crearClientAlta } from "./supabase";

const TODAY = new Date().toISOString().slice(0, 10);

// ── Dades locals (en producció, substituir per Supabase) ───────────────────


// ── Utils ──────────────────────────────────────────────────────────────────
function dias(d1, d2) { return Math.max(0, Math.round((new Date(d2) - new Date(d1)) / 86400000)); }

function calcStats(lot) {
  const tCE = lot.entrades.reduce((s, e) => s + e.caps, 0);
  const tPE = lot.entrades.reduce((s, e) => s + e.pesKg, 0);
  const tCS = lot.sortides.reduce((s, e) => s + e.caps, 0);
  const tPS = lot.sortides.reduce((s, e) => s + e.pesKg, 0);
  const tB  = lot.baixes.reduce((s, b) => s + b.caps, 0);
  const cap = tCE - tB - tCS;
  const pct = tCE > 0 ? parseFloat(((tB / tCE) * 100).toFixed(1)) : 0;
  const d0  = lot.entrades.length > 0 ? lot.entrades.reduce((m, e) => e.data < m ? e.data : m, lot.entrades[0].data) : TODAY;
  const d1  = lot.estat === "tancat" && lot.sortides.length > 0 ? lot.sortides.reduce((m, s) => s.data > m ? s.data : m, lot.sortides[0].data) : TODAY;
  const die = dias(d0, d1);
  const pem = tCE > 0 ? parseFloat((tPE / tCE).toFixed(1)) : 0;
  const psm = tCS > 0 ? parseFloat((tPS / tCS).toFixed(1)) : null;
  const gKg = psm ? parseFloat((psm - pem).toFixed(1)) : null;
  const gmd = gKg && die > 0 ? Math.round(gKg / die * 1000) : null;
  return { tCE, tPE, tCS, tPS, tB, cap, pct, die, pem, psm, gKg, gmd };
}

function detectarAlertes(lot, granjaName, fase) {
  if (lot.estat === "tancat" || !lot.entrades.length) return [];
  const st = calcStats(lot); const als = [];
  const b7 = lot.baixes.filter(b => dias(b.data, TODAY) <= 7).reduce((s, b) => s + b.caps, 0);
  const b3 = lot.baixes.filter(b => dias(b.data, TODAY) <= 3).reduce((s, b) => s + b.caps, 0);
  if (b3 >= 3) als.push({ nivell: "alerta", regla: "pic3", lot: lot.nom, granja: granjaName, fase, msg: `${b3} baixes en 3 dies`, detall: "Possible brot agut. Revisar immediatament." });
  else if (b7 >= 5) als.push({ nivell: "alerta", regla: "pic7", lot: lot.nom, granja: granjaName, fase, msg: `${b7} baixes en 7 dies`, detall: "Increment elevat. Inspecció veterinària." });
  else if (b7 >= 3) als.push({ nivell: "avis", regla: "avis7", lot: lot.nom, granja: granjaName, fase, msg: `${b7} baixes en 7 dies`, detall: "Vigilar evolució." });
  if (st.pct >= 5) als.push({ nivell: "alerta", regla: "mort5", lot: lot.nom, granja: granjaName, fase, msg: `Mortalitat ${st.pct}%`, detall: "Supera el 5%. Revisió urgent." });
  else if (st.pct >= 3) als.push({ nivell: "avis", regla: "mort3", lot: lot.nom, granja: granjaName, fase, msg: `Mortalitat ${st.pct}%`, detall: "Supera el 3%. Mantenir vigilància." });
  return als;
}

function heatColor(p) {
  if (p === 0) return { bg: "#e1f5ee", color: "#085041" };
  if (p < 1)  return { bg: "#c0dd97", color: "#27500A" };
  if (p < 2)  return { bg: "#eaf3de", color: "#3B6D11" };
  if (p < 3)  return { bg: "#faeeda", color: "#633806" };
  if (p < 4)  return { bg: "#FAC775", color: "#412402" };
  if (p < 5)  return { bg: "#F09595", color: "#501313" };
  return { bg: "#E24B4A", color: "#fff" };
}
const bdg = e => e === "obert" ? { bg: "#e1f5ee", color: "#0f6e56", text: "Obert" } : { bg: "#f1efe8", color: "#5f5e5a", text: "Tancat" };
// Contorn segons mortalitat: verd (0%) → vermell (>=7%)
function vorColorMort(pct) {
  const t = Math.max(0, Math.min(1, (pct || 0) / 7));
  const r = Math.round(16 + (226 - 16) * t);
  const g = Math.round(185 + (75 - 185) * t);
  const b = Math.round(129 + (74 - 129) * t);
  return `rgb(${r}, ${g}, ${b})`;
}
// Data d'inici d'un lot (primera entrada); "" si no en té
function dataIniciLot(l) {
  if (!l.entrades || !l.entrades.length) return "";
  return l.entrades.reduce((m, e) => (e.data < m ? e.data : m), l.entrades[0].data);
}
// Pes teòric per porc = pes mig entrada + GMD teòric × dies / 1000; null si falten dades
function pesTeoricLot(l) {
  const st = calcStats(l);
  if (!l.gmdTeoric || !st.pem) return null;
  return st.pem + l.gmdTeoric * st.die / 1000;
}
// GMD de referència d'una fase: mitjana del GMD REAL dels lots tancats (pesats a entrada i sortida)
function gmdRefDeFase(data, fase) {
  const gmds = (data[fase] || []).flatMap(g => (g && g.lots) || [])
    .filter(l => l && l.estat === "tancat")
    .map(l => calcStats(l).gmd)
    .filter(g => g != null && g > 0);
  return gmds.length ? Math.round(gmds.reduce((a, b) => a + b, 0) / gmds.length) : null;
}
// Pes estimat per porc d'un lot: pes mig entrada + GMD × dies / 1000.
// GMD: real (si el lot és tancat i té pesos) > teòric del lot > referència de la fase (extrapolat).
function pesEstimatLot(l, gmdRef) {
  const st = calcStats(l);
  if (!st.pem) return null; // sense pes d'entrada no es pot estimar
  const gmd = (st.gmd && st.gmd > 0) ? st.gmd : (l.gmdTeoric || gmdRef);
  if (!gmd) return null;
  return { perPorc: st.pem + gmd * st.die / 1000, gmd, font: (st.gmd && st.gmd > 0) ? "real" : (l.gmdTeoric ? "teòric" : "estimat") };
}

function MiniGraficBaixes({ lot, color }) {
  if (!lot.baixes.length) return null;
  const sorted = [...lot.baixes].sort((a, b) => a.data.localeCompare(b.data));
  const d0 = lot.entrades.length > 0
    ? lot.entrades.reduce((m, e) => e.data < m ? e.data : m, lot.entrades[0].data)
    : sorted[0].data;
  const dEnd = lot.estat === "tancat" && lot.sortides.length > 0
    ? lot.sortides.reduce((m, s) => s.data > m ? s.data : m, lot.sortides[0].data)
    : TODAY;
  const totalDies = Math.max(dias(d0, dEnd), 1);
  const maxB = sorted.reduce((s, b) => s + b.caps, 0);
  if (maxB === 0) return null;

  const W = 300; const H = 44; const pad = 2;
  const tx = d => pad + Math.min(d, totalDies) / totalDies * (W - 2 * pad);
  const ty = v => H - pad - (v / maxB) * (H - 2 * pad);

  let acum = 0;
  const pts = [[0, 0]];
  for (const b of sorted) {
    const d = dias(d0, b.data);
    pts.push([d, acum]);
    acum += b.caps;
    pts.push([d, acum]);
  }
  pts.push([totalDies, acum]);

  const line = pts.map(([d, v]) => `${tx(d)},${ty(v)}`).join(" ");
  const area = `${tx(0)},${H} ` + pts.map(([d, v]) => `${tx(d)},${ty(v)}`).join(" ") + ` ${tx(totalDies)},${H}`;
  const uid = "g" + lot.id.replace(/-/g, "").slice(0, 8);
  // Marques de l'eix X: números de dia en passos setmanals (7 dies); s'eixampla en lots molt llargs
  const setmanes = Math.ceil(totalDies / 7);
  const step = setmanes <= 10 ? 7 : setmanes <= 20 ? 14 : setmanes <= 40 ? 28 : 56;
  const dies = [];
  for (let d = 0; d <= totalDies; d += step) dies.push(d);
  if (totalDies - dies[dies.length - 1] < step * 0.5) dies[dies.length - 1] = totalDies; else dies.push(totalDies);

  return (
    <div style={{ marginTop: 10, borderTop: "1px solid #f0f0f0", paddingTop: 8 }}>
      <div style={{ fontSize: 10, color: "#aaa", marginBottom: 3, display: "flex", justifyContent: "space-between" }}>
        <span>Baixes acumulades</span>
        <span style={{ fontWeight: 600, color }}>{maxB} total</span>
      </div>
      <svg viewBox={`0 0 ${W} ${H}`} style={{ width: "100%", height: 44, display: "block" }} preserveAspectRatio="none">
        <defs>
          <linearGradient id={uid} x1="0" y1="0" x2="0" y2="1">
            <stop offset="0%" stopColor={color} stopOpacity="0.25" />
            <stop offset="100%" stopColor={color} stopOpacity="0.03" />
          </linearGradient>
        </defs>
        {dies.map((d, i) => <line key={i} x1={tx(d)} y1={0} x2={tx(d)} y2={H} stroke="#000" strokeOpacity="0.05" strokeWidth="1" />)}
        <polygon points={area} fill={`url(#${uid})`} />
        <polyline points={line} fill="none" stroke={color} strokeWidth="2" strokeLinejoin="round" strokeLinecap="round" />
      </svg>
      <div style={{ position: "relative", height: 13, marginTop: 2 }}>
        {dies.map((d, i) => {
          const pos = tx(d) / W * 100;
          const st = i === 0 ? { left: 0 } : i === dies.length - 1 ? { right: 0 } : { left: pos + "%", transform: "translateX(-50%)" };
          return <span key={i} style={{ position: "absolute", top: 0, fontSize: 9, color: "#bbb", whiteSpace: "nowrap", ...st }}>{d}</span>;
        })}
      </div>
      <div style={{ fontSize: 8, color: "#ccc", textAlign: "center", marginTop: 1 }}>dia de vida del lot</div>
    </div>
  );
}

const FASES = {
  desmamats:  { key: "desmamats",  label: "Desmamats",   emoji: "🍼", color: "#ec4899", bgLight: "#fdf2f8", colorDark: "#9d174d", pesRang: "0–5 kg" },
  transicio:  { key: "transicio",  label: "Transició",   emoji: "🐣", color: "#6366f1", bgLight: "#eef2ff", colorDark: "#3730a3", pesRang: "5–25 kg" },
  preengreix: { key: "preengreix", label: "Pre-engreix", emoji: "🐖", color: "#f59e0b", bgLight: "#fffbeb", colorDark: "#92400e", pesRang: "25–50 kg" },
  engreix:    { key: "engreix",    label: "Engreix",     emoji: "🐷", color: "#10b981", bgLight: "#ecfdf5", colorDark: "#065f46", pesRang: "50–110 kg" },
  mares:      { key: "mares",      label: "Mares",       emoji: "🐗", color: "#f43f5e", bgLight: "#fff1f2", colorDark: "#881337", pesRang: "110–250 kg" }
};

function destiOptions(fase) {
  if (fase === "transicio") return [
    { value: "nouTransicio",  label: "Nou lot de transició" },
    { value: "nouPreengreix", label: "Nou lot de pre-engreix" },
    { value: "nouEngreix",    label: "Nou lot d'engreix (directe)" },
    { value: "lot",           label: "Lot existent" },
    { value: "altre",         label: "Altre" },
  ];
  if (fase === "preengreix") return [
    { value: "nouPreengreix", label: "Nou lot de pre-engreix" },
    { value: "nouEngreix",  label: "Nou lot d'engreix" },
    { value: "autoRep",     label: "Mares / Reposició (Auto)" },
    { value: "escorxador",  label: "Escorxador" },
    { value: "lot",         label: "Lot existent" },
    { value: "altre",       label: "Altre" },
  ];
  if (fase === "engreix") return [
    { value: "autoRep",     label: "Mares / Reposició (Auto)" },
    { value: "escorxador",  label: "Escorxador" },
    { value: "lot",         label: "Lot existent" },
    { value: "altre",       label: "Altre" },
  ];
  return [
    { value: "escorxador", label: "Escorxador" },
    { value: "lot",        label: "Lot existent" },
    { value: "altre",      label: "Altre" },
  ];
}
function defaultDesti(fase) {
  if (fase === "transicio")  return "nouPreengreix";
  if (fase === "preengreix") return "nouEngreix";
  return "escorxador";
}

// ── Supabase DB ────────────────────────────────────────────────────────────
async function carregarTot() {
  const [{ data: gDB }, { data: lDB }, { data: eDB }, { data: sDB }, { data: bDB }, { data: tDB }, { data: dDB }, xDB, aDB] = await Promise.all([
    supabase.from("granges").select("*"),
    supabase.from("lots").select("*"),
    supabase.from("entrades").select("*"),
    supabase.from("sortides").select("*"),
    supabase.from("baixes").select("*"),
    supabase.from("tractaments").select("*"),
    supabase.from("desmamats").select("*").order("created_at", { ascending: false }),
    supabase.from("explotacions").select("*").order("nom").then(r => r, () => ({ data: [] })),
    supabase.from("admins").select("email").then(r => r, () => ({ data: [] })),
  ]);
  const result = { transicio: [], preengreix: [], engreix: [], mares: [], desmamats: dDB || [], explotacions: (xDB && xDB.data) || [], admins: (aDB && aDB.data) || [] };
  for (const g of (gDB || [])) {
    const lots = (lDB || []).filter(l => l.granja_id === g.id).map(l => ({
      id: l.id, nom: l.nom, estat: l.estat, gmdTeoric: l.gmd_teoric || null, parentLotId: l.parent_lot_id || null,
      entrades:    (eDB || []).filter(e => e.lot_id === l.id).map(e => ({ id: e.id, data: e.data, caps: e.caps, pesKg: e.pes_kg, origen: e.origen })),
      sortides:    (sDB || []).filter(s => s.lot_id === l.id).map(s => ({ id: s.id, data: s.data, caps: s.caps, pesKg: s.pes_kg, tipusDesti: s.tipus_desti, desti: s.desti })),
      baixes:      (bDB || []).filter(b => b.lot_id === l.id).map(b => ({ id: b.id, data: b.data, caps: b.caps, causa: b.causa, pesKg: b.pes_kg || 0 })),
      tractaments: (tDB || []).filter(t => t.lot_id === l.id).map(t => ({ id: t.id, data: t.data, medicament: t.medicament, recepta: t.recepta, identificacio: t.identificacio, caps: t.caps })),
    }));
    if (result[g.fase]) result[g.fase].push({ id: g.id, nom: g.nom, lots });
  }
  return result;
}

// ── CSV ────────────────────────────────────────────────────────────────────
function esc(v) { const s = String(v ?? ""); return s.includes(",") || s.includes('"') || s.includes("\n") ? `"${s.replace(/"/g, '""')}"` : "" + s; }
function rowCsv(arr) { return arr.map(esc).join(","); }
// Parteix una línia CSV en cel·les respectant les cometes
function parseCsvLine(line) {
  const cells = []; let cur = ""; let inQ = false;
  for (let i = 0; i < line.length; i++) {
    const c = line[i];
    if (inQ) {
      if (c === '"') { if (line[i + 1] === '"') { cur += '"'; i++; } else inQ = false; }
      else cur += c;
    } else {
      if (c === '"') inQ = true;
      else if (c === ",") { cells.push(cur); cur = ""; }
      else cur += c;
    }
  }
  cells.push(cur);
  return cells;
}
// Agrupa les línies CSV en seccions { titol, header, rows }
function csvToSeccions(lines) {
  const seccions = []; let actual = null;
  lines.forEach(l => {
    const m = l.replace(/^﻿/, "").match(/^=== (.+) ===$/);
    if (m) { actual = { titol: m[1], header: null, rows: [] }; seccions.push(actual); }
    else if (actual) {
      const cells = parseCsvLine(l);
      if (!actual.header) actual.header = cells;
      else actual.rows.push(cells);
    }
  });
  return seccions;
}
// Construeix les seccions estructurades (header + files de cel·les tipades) segons els filtres
function buildSeccions(data, filtres) {
  const { fases, estat, tipusRegistre, dataIni, dataFi } = filtres;
  const ok = l => estat === "tots" || (estat === "obert" && l.estat === "obert") || (estat === "tancat" && l.estat === "tancat");
  const dins = d => (!dataIni || (d && d >= dataIni)) && (!dataFi || (d && d <= dataFi));
  const lotEnRang = l => (!dataIni && !dataFi) || [...l.entrades, ...l.sortides, ...l.baixes, ...(l.tractaments || [])].some(x => dins(x.data));
  const r2 = n => Math.round(n * 100) / 100;
  const ordenar = arr => arr.sort((a, b) => (b.d || "").localeCompare(a.d || "")).map(x => x.row);
  const seccions = [];
  if (tipusRegistre.includes("resum")) {
    const rows = [];
    fases.forEach(f => {
      const gmdRef = gmdRefDeFase(data, f);
      (data[f] || []).forEach(g => g.lots.filter(ok).filter(lotEnRang).forEach(l => {
        const st = calcStats(l);
        const d0 = l.entrades.length > 0 ? l.entrades.reduce((m, e) => e.data < m ? e.data : m, l.entrades[0].data) : "";
        const pe = pesEstimatLot(l, gmdRef);
        const pEstPorc = pe ? r2(pe.perPorc) : "";
        const pEstTot = (pe && st.cap > 0) ? Math.round(pe.perPorc * st.cap) : "";
        rows.push({ d: d0, row: [FASES[f].label, g.nom, l.nom, l.estat === "obert" ? "Obert" : "Tancat", d0, st.die, st.tCE, st.cap, st.tCS, st.tB, st.pct, st.pem, st.psm ?? "", st.gKg ?? "", st.gmd ?? "", pEstPorc, pEstTot] });
      }));
    });
    seccions.push({ titol: "Resum de lots", header: ["Fase", "Granja", "Lot", "Estat", "Data inici", "Dies", "Caps entrada", "Caps actuals", "Caps sortits", "Baixes", "% Mortalitat", "Pes entrada mig", "Pes sortida mig", "Guany/cap", "GMD", "Pes estimat/porc", "Pes estimat total"], rows: ordenar(rows) });
  }
  if (tipusRegistre.includes("entrades")) {
    const rows = [];
    fases.forEach(f => (data[f] || []).forEach(g => g.lots.filter(ok).forEach(l => l.entrades.filter(e => dins(e.data)).forEach(e => rows.push({ d: e.data, row: [FASES[f].label, g.nom, l.nom, l.estat === "obert" ? "Obert" : "Tancat", e.data, e.caps, e.pesKg, e.caps ? r2(e.pesKg / e.caps) : "", e.origen || ""] })))));
    seccions.push({ titol: "Entrades", header: ["Fase", "Granja", "Lot", "Estat", "Data", "Caps", "Pes total (kg)", "Pes mig (kg/cap)", "Origen"], rows: ordenar(rows) });
  }
  if (tipusRegistre.includes("sortides")) {
    const rows = [];
    fases.forEach(f => (data[f] || []).forEach(g => g.lots.filter(ok).forEach(l => l.sortides.filter(s => dins(s.data)).forEach(s => rows.push({ d: s.data, row: [FASES[f].label, g.nom, l.nom, l.estat === "obert" ? "Obert" : "Tancat", s.data, s.caps, s.pesKg, s.caps ? r2(s.pesKg / s.caps) : "", s.tipusDesti || "", s.desti || ""] })))));
    seccions.push({ titol: "Sortides", header: ["Fase", "Granja", "Lot", "Estat", "Data", "Caps", "Pes total (kg)", "Pes mig (kg/cap)", "Tipus destí", "Destí"], rows: ordenar(rows) });
  }
  if (tipusRegistre.includes("baixes")) {
    const rows = [];
    fases.forEach(f => (data[f] || []).forEach(g => g.lots.filter(ok).forEach(l => {
      const tCE = l.entrades.reduce((s, e) => s + e.caps, 0); let bAcum = 0;
      [...l.baixes].sort((a, b) => a.data.localeCompare(b.data)).forEach(b => {
        bAcum += b.caps;
        if (!dins(b.data)) return; // el % acumulat es calcula sobre totes, però només exportem les del rang
        rows.push({ d: b.data, row: [FASES[f].label, g.nom, l.nom, l.estat === "obert" ? "Obert" : "Tancat", b.data, b.caps, b.pesKg || "", (b.pesKg && b.caps) ? r2(b.pesKg / b.caps) : "", b.causa || "", tCE > 0 ? r2((bAcum / tCE) * 100) : ""] });
      });
    })));
    seccions.push({ titol: "Baixes", header: ["Fase", "Granja", "Lot", "Estat", "Data", "Caps", "Pes total (kg)", "Pes mig (kg/cap)", "Causa", "% Mort acumulada"], rows: ordenar(rows) });
  }
  if (tipusRegistre.includes("tractaments")) {
    const rows = [];
    fases.forEach(f => (data[f] || []).forEach(g => g.lots.filter(ok).forEach(l => (l.tractaments || []).filter(t => dins(t.data)).forEach(t => rows.push({ d: t.data, row: [FASES[f].label, g.nom, l.nom, l.estat === "obert" ? "Obert" : "Tancat", t.data, t.medicament || "", t.recepta || "", t.identificacio || "", t.caps || ""] })))));
    seccions.push({ titol: "Tractaments", header: ["Fase", "Granja", "Lot", "Estat", "Data", "Medicament", "Recepta", "Animals tractats", "Caps"], rows: ordenar(rows) });
  }
  return seccions;
}
// CSV (per a Google Sheets o compatibilitat), amb BOM
function seccionsToCsv(seccions) {
  const lines = [];
  seccions.forEach(sec => {
    lines.push("=== " + sec.titol.toUpperCase() + " ===");
    lines.push(rowCsv(sec.header));
    sec.rows.forEach(r => lines.push(rowCsv(r)));
    lines.push("");
  });
  return "﻿" + lines.join("\n");
}
// Excel real (.xlsx): un full per secció, amb columnes i números de debò
function downloadXlsx(seccions, nom) {
  const wb = XLSX.utils.book_new();
  const usats = {};
  (seccions.length ? seccions : [{ titol: "Sense dades", header: ["Sense dades"], rows: [] }]).forEach(sec => {
    const ws = XLSX.utils.aoa_to_sheet([sec.header, ...sec.rows]);
    ws["!cols"] = sec.header.map((h, i) => ({ wch: Math.min(40, Math.max(String(h).length + 2, ...sec.rows.map(r => String(r[i] ?? "").length + 2), 8)) }));
    let name = (sec.titol || "Full").slice(0, 31).replace(/[\\/?*[\]:]/g, " ");
    if (usats[name]) { name = name.slice(0, 28) + " " + (++usats[name]); } else usats[name] = 1;
    XLSX.utils.book_append_sheet(wb, ws, name);
  });
  XLSX.writeFile(wb, nom);
}
function buildCsv(data, filtres) {
  const { fases, estat, tipusRegistre, dataIni, dataFi } = filtres;
  const ok = l => estat === "tots" || (estat === "obert" && l.estat === "obert") || (estat === "tancat" && l.estat === "tancat");
  const dins = d => (!dataIni || (d && d >= dataIni)) && (!dataFi || (d && d <= dataFi));
  const lotEnRang = l => (!dataIni && !dataFi) || [...l.entrades, ...l.sortides, ...l.baixes, ...(l.tractaments || [])].some(x => dins(x.data));
  const lines = [];
  // Ordena per data, de la més recent a la més antiga (les sense data, al final)
  const ordenarDesc = arr => arr.sort((a, b) => (b.d || "").localeCompare(a.d || "")).map(x => x.r);
  if (tipusRegistre.includes("resum")) {
    lines.push("=== RESUM DE LOTS ===");
    lines.push(rowCsv(["Fase", "Granja", "Lot", "Estat", "Data inici", "Dies", "Caps entrada", "Caps actuals", "Caps sortits", "Baixes", "% Mortalitat", "Pes entrada mig", "Pes sortida mig", "Guany/cap", "GMD"]));
    const rows = [];
    fases.forEach(f => data[f].forEach(g => g.lots.filter(ok).filter(lotEnRang).forEach(l => {
      const st = calcStats(l);
      const d0 = l.entrades.length > 0 ? l.entrades.reduce((m, e) => e.data < m ? e.data : m, l.entrades[0].data) : "";
      rows.push({ d: d0, r: rowCsv([FASES[f].label, g.nom, l.nom, l.estat === "obert" ? "Obert" : "Tancat", d0, st.die, st.tCE, st.cap, st.tCS, st.tB, st.pct + "%", st.pem, st.psm ?? "", st.gKg ?? "", st.gmd ?? ""]) });
    })));
    ordenarDesc(rows).forEach(r => lines.push(r));
    lines.push("");
  }
  if (tipusRegistre.includes("entrades")) {
    lines.push("=== ENTRADES ===");
    lines.push(rowCsv(["Fase", "Granja", "Lot", "Estat", "Data", "Caps", "Pes total (kg)", "Pes mig (kg/cap)", "Origen"]));
    const rows = [];
    fases.forEach(f => data[f].forEach(g => g.lots.filter(ok).forEach(l => l.entrades.filter(e => dins(e.data)).forEach(e => rows.push({ d: e.data, r: rowCsv([FASES[f].label, g.nom, l.nom, l.estat === "obert" ? "Obert" : "Tancat", e.data, e.caps, e.pesKg, (e.pesKg / e.caps).toFixed(2), e.origen]) })))));
    ordenarDesc(rows).forEach(r => lines.push(r));
    lines.push("");
  }
  if (tipusRegistre.includes("sortides")) {
    lines.push("=== SORTIDES ===");
    lines.push(rowCsv(["Fase", "Granja", "Lot", "Estat", "Data", "Caps", "Pes total (kg)", "Pes mig (kg/cap)", "Tipus destí", "Destí"]));
    const rows = [];
    fases.forEach(f => data[f].forEach(g => g.lots.filter(ok).forEach(l => l.sortides.filter(s => dins(s.data)).forEach(s => rows.push({ d: s.data, r: rowCsv([FASES[f].label, g.nom, l.nom, l.estat === "obert" ? "Obert" : "Tancat", s.data, s.caps, s.pesKg, (s.pesKg / s.caps).toFixed(2), s.tipusDesti, s.desti]) })))));
    ordenarDesc(rows).forEach(r => lines.push(r));
    lines.push("");
  }
  if (tipusRegistre.includes("baixes")) {
    lines.push("=== BAIXES ===");
    lines.push(rowCsv(["Fase", "Granja", "Lot", "Estat", "Data", "Caps", "Causa", "% Mort acumulada"]));
    const rows = [];
    fases.forEach(f => data[f].forEach(g => g.lots.filter(ok).forEach(l => {
      const tCE = l.entrades.reduce((s, e) => s + e.caps, 0); let bAcum = 0;
      // El % acumulat es calcula en ordre cronològic ascendent dins el lot
      [...l.baixes].sort((a, b) => a.data.localeCompare(b.data)).forEach(b => {
        bAcum += b.caps;
        if (!dins(b.data)) return; // el % acumulat es calcula sobre totes, però només exportem les del rang
        rows.push({ d: b.data, r: rowCsv([FASES[f].label, g.nom, l.nom, l.estat === "obert" ? "Obert" : "Tancat", b.data, b.caps, b.causa, tCE > 0 ? ((bAcum / tCE) * 100).toFixed(1) + "%" : ""]) });
      });
    })));
    ordenarDesc(rows).forEach(r => lines.push(r));
    lines.push("");
  }
  if (tipusRegistre.includes("tractaments")) {
    lines.push("=== TRACTAMENTS ===");
    lines.push(rowCsv(["Fase", "Granja", "Lot", "Estat", "Data", "Medicament", "Recepta", "Animals tractats", "Caps"]));
    const rows = [];
    fases.forEach(f => data[f].forEach(g => g.lots.filter(ok).forEach(l => (l.tractaments || []).filter(t => dins(t.data)).forEach(t => rows.push({ d: t.data, r: rowCsv([FASES[f].label, g.nom, l.nom, l.estat === "obert" ? "Obert" : "Tancat", t.data, t.medicament, t.recepta, t.identificacio, t.caps || ""]) })))));
    ordenarDesc(rows).forEach(r => lines.push(r));
    lines.push("");
  }
  return "\uFEFF" + lines.join("\n");
}
function downloadCsv(csv, nom) {
  const blob = new Blob([csv], { type: "text/csv;charset=utf-8;" });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a"); a.href = url; a.download = nom; a.click(); URL.revokeObjectURL(url);
}

// ── Exportació ─────────────────────────────────────────────────────────────
function AnalisiExport({ data, filtEstat, dataIni, dataFi, onObrirLot }) {
  const [metrica, setMetrica] = useState("escorxadorPorcs");
  const [mesSel, setMesSel] = useState(null);
  const [periode, setPeriode] = useState("mes");
  const [acumulat, setAcumulat] = useState(false);
  const [granjaExp, setGranjaExp] = useState(null);
  const [pesObjectiu, setPesObjectiu] = useState(120);
  const ok = l => filtEstat === "tots" || (filtEstat === "obert" && l.estat === "obert") || (filtEstat === "tancat" && l.estat === "tancat");
  const dins = d => (!dataIni || (d && d >= dataIni)) && (!dataFi || (d && d <= dataFi));
  const grupGranja = nom => { const parts = String(nom || "").trim().split(/\s+/).filter(p => !/^gr\.?$/i.test(p)); return (parts[0] || nom || "").trim() || nom; };

  const METRIQUES = [
    { key: "escorxadorPorcs", label: "🥓 Porcs a escorxador", color: "#E24B4A", fases: ["transicio", "preengreix", "engreix"], font: "sortides", filtra: s => s.tipusDesti === "escorxador" },
    { key: "truges",          label: "🐖 Truges a escorxador", color: "#8b5cf6", fases: ["mares"],                              font: "sortides", filtra: s => s.tipusDesti === "escorxador" },
    { key: "reposicio",       label: "♻️ Reposició (a mares)",  color: "#0ea5e9", fases: ["mares"], font: "entrades", lotFiltra: l => /reposici/i.test(l.nom || "") },
    { key: "baixes",          label: "💀 Baixes",               color: "#64748b", fases: ["transicio", "preengreix", "engreix", "mares"], font: "baixes" },
  ];
  const m = METRIQUES.find(x => x.key === metrica);

  const regs = [];
  m.fases.forEach(f => (data[f] || []).forEach(g => g.lots.filter(ok).filter(l => m.lotFiltra ? m.lotFiltra(l) : true).forEach(l => {
    const arr = (m.font === "baixes" ? l.baixes : m.font === "entrades" ? l.entrades : l.sortides) || [];
    arr.filter(x => dins(x.data)).filter(x => m.filtra ? m.filtra(x) : true).forEach(x => regs.push({ data: x.data, caps: x.caps || 0, kg: x.pesKg || 0, grup: grupGranja(g.nom), granja: g.nom, granjaId: g.id, lot: l.nom || "—", lotId: l.id, fase: f }));
  })));

  const totCaps = regs.reduce((s, r) => s + r.caps, 0);
  const totKg = regs.reduce((s, r) => s + r.kg, 0);
  const pesMig = totCaps > 0 ? totKg / totCaps : 0;

  const dilluns = s => { const [y, mo, da] = s.slice(0, 10).split("-").map(Number); const d = new Date(y, mo - 1, da); const wd = (d.getDay() + 6) % 7; d.setDate(d.getDate() - wd); const p = n => String(n).padStart(2, "0"); return d.getFullYear() + "-" + p(d.getMonth() + 1) + "-" + p(d.getDate()); };
  const clauPeriode = s => { if (!s) return ""; if (periode === "dia") return s.slice(0, 10); if (periode === "setmana") return dilluns(s); if (periode === "any") return s.slice(0, 4); return s.slice(0, 7); };
  const fmtMes = k => {
    if (periode === "any") return k;
    if (periode === "mes") { const [y, mo] = k.split("-"); return mo + "/" + y.slice(2); }
    const [y, mo, da] = k.split("-"); return da + "/" + mo + (periode === "setmana" ? "" : "/" + y.slice(2));
  };
  const mesos = {};
  regs.forEach(r => { const k = clauPeriode(r.data); if (!k) return; (mesos[k] = mesos[k] || { caps: 0, kg: 0 }); mesos[k].caps += r.caps; mesos[k].kg += r.kg; });
  const presents = Object.keys(mesos).sort();
  const seqPeriodes = (first, last) => {
    const out = []; const p = n => String(n).padStart(2, "0");
    if (periode === "any") { for (let y = +first; y <= +last; y++) out.push(String(y)); return out; }
    if (periode === "mes") { let [y, mo] = first.split("-").map(Number); const [ly, lmo] = last.split("-").map(Number); while (y < ly || (y === ly && mo <= lmo)) { out.push(y + "-" + p(mo)); mo++; if (mo > 12) { mo = 1; y++; } } return out; }
    const step = periode === "setmana" ? 7 : 1;
    let [y, mo, da] = first.split("-").map(Number); const d = new Date(y, mo - 1, da);
    const [ly, lmo, lda] = last.split("-").map(Number); const end = new Date(ly, lmo - 1, lda);
    while (d <= end) { out.push(d.getFullYear() + "-" + p(d.getMonth() + 1) + "-" + p(d.getDate())); d.setDate(d.getDate() + step); }
    return out;
  };
  // Si hi ha rang de dates, estenem l'eix fins als extrems del rang
  const primera = dataIni ? clauPeriode(dataIni) : presents[0];
  const ultima = dataFi ? clauPeriode(dataFi) : presents[presents.length - 1];
  const clausMes = presents.length ? seqPeriodes(primera, ultima) : [];
  const maxCaps = Math.max(1, ...clausMes.map(k => (mesos[k] || {}).caps || 0));
  const stepLbl = Math.max(1, Math.ceil(clausMes.length / 14));
  // Acumulat (per veure pendents)
  let acc = 0; const cum = clausMes.map(k => { acc += (mesos[k] || {}).caps || 0; return acc; });
  const maxCum = Math.max(1, acc);
  const lblPeriode = { dia: "Per dia", setmana: "Per setmana", mes: "Per mes", any: "Per any" }[periode];

  const grups = {};
  regs.forEach(r => { grups[r.grup] = grups[r.grup] || { caps: 0, kg: 0 }; grups[r.grup].caps += r.caps; grups[r.grup].kg += r.kg; });
  const clausGrup = Object.keys(grups).sort((a, b) => grups[b].caps - grups[a].caps);

  const kpi = (lbl, val, color) => (
    <div style={{ flex: 1, background: "#0f172a", borderRadius: 12, padding: "11px 10px", textAlign: "center" }}>
      <div style={{ fontSize: 10, color: "rgba(255,255,255,0.5)", marginBottom: 4 }}>{lbl}</div>
      <div style={{ fontSize: 17, fontWeight: 700, color: color || "#fff" }}>{val}</div>
    </div>
  );

  return (
    <div style={{ marginBottom: 20, background: "#f8fafc", border: "1px solid #e2e8f0", borderRadius: 16, padding: "14px 12px" }}>
      <div style={{ display: "flex", gap: 7, flexWrap: "wrap", marginBottom: 14 }}>
        {METRIQUES.map(x => (
          <button key={x.key} onClick={() => { setMetrica(x.key); setMesSel(null); }} style={{ border: `1.5px solid ${metrica === x.key ? x.color : "#e0e0e0"}`, borderRadius: 20, padding: "6px 12px", background: metrica === x.key ? `${x.color}18` : "#fff", color: metrica === x.key ? x.color : "#888", fontSize: 12, fontWeight: metrica === x.key ? 700 : 500, cursor: "pointer" }}>{x.label}</button>
        ))}
      </div>

      {regs.length === 0 ? (
        <div style={{ textAlign: "center", color: "#94a3b8", fontSize: 13, padding: "24px 0" }}>Sense dades per aquesta mètrica{(dataIni || dataFi) ? " en aquest rang" : ""}.</div>
      ) : (<>
        <div style={{ display: "flex", gap: 8, marginBottom: 14 }}>
          {kpi("Caps", totCaps.toLocaleString("ca-ES"), m.color)}
          {kpi(m.key === "baixes" ? "Kg (estimats)" : "Pes total (kg)", Math.round(totKg).toLocaleString("ca-ES"))}
          {kpi("Pes mig", (pesMig > 0 ? pesMig.toFixed(1) : "—") + " kg")}
        </div>

        <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 8, gap: 8, flexWrap: "wrap" }}>
          <div style={{ fontSize: 11, fontWeight: 700, color: "#64748b", textTransform: "uppercase", letterSpacing: "0.05em" }}>{lblPeriode}{acumulat ? " · acumulat" : ""} (caps)</div>
          <div style={{ display: "flex", gap: 4, background: "#eef2f7", borderRadius: 9, padding: 3 }}>
            {[["dia", "Dies"], ["setmana", "Setm."], ["mes", "Mesos"], ["any", "Anys"]].map(([k, lbl]) => (
              <button key={k} onClick={() => { setPeriode(k); setMesSel(null); }} style={{ border: "none", borderRadius: 7, padding: "5px 9px", background: periode === k ? "#fff" : "transparent", color: periode === k ? "#1D9E75" : "#64748b", fontSize: 11, fontWeight: periode === k ? 700 : 500, cursor: "pointer", boxShadow: periode === k ? "0 1px 2px rgba(0,0,0,0.1)" : "none" }}>{lbl}</button>
            ))}
          </div>
        </div>
        <div style={{ display: "flex", gap: 4, background: "#eef2f7", borderRadius: 9, padding: 3, marginBottom: 10, width: "fit-content" }}>
          {[["periode", "Per període"], ["acumulat", "Acumulat"]].map(([k, lbl]) => {
            const act = (k === "acumulat") === acumulat;
            return <button key={k} onClick={() => { setAcumulat(k === "acumulat"); setMesSel(null); }} style={{ border: "none", borderRadius: 7, padding: "5px 11px", background: act ? "#fff" : "transparent", color: act ? m.color : "#64748b", fontSize: 11, fontWeight: act ? 700 : 500, cursor: "pointer", boxShadow: act ? "0 1px 2px rgba(0,0,0,0.1)" : "none" }}>{lbl}</button>;
          })}
        </div>

        {acumulat ? (() => {
          const stepX = 26, padL = 14, padR = 14, padT = 14, padB = 22, H = 150;
          const innerH = H - padT - padB, n = clausMes.length;
          const W = Math.max(padL + padR, padL + padR + (n - 1) * stepX);
          const X = i => padL + i * stepX;
          const Y = val => padT + innerH * (1 - val / maxCum);
          const baseY = padT + innerH;
          const linePts = cum.map((val, i) => `${X(i)},${Y(val)}`).join(" ");
          const area = n > 0 ? `M ${X(0)},${baseY} L ${cum.map((val, i) => `${X(i)},${Y(val)}`).join(" L ")} L ${X(n - 1)},${baseY} Z` : "";
          return (
            <div style={{ overflowX: "auto", marginBottom: 6 }}>
              <svg width={W} height={H} style={{ display: "block" }}>
                {area && <path d={area} fill={m.color + "1f"} />}
                <polyline points={linePts} fill="none" stroke={m.color} strokeWidth="2.5" strokeLinejoin="round" strokeLinecap="round" />
                {clausMes.map((k, i) => {
                  const sel = mesSel === k;
                  return (
                    <g key={k}>
                      {sel && <circle cx={X(i)} cy={Y(cum[i])} r="4.5" fill={m.color} />}
                      <rect x={X(i) - stepX / 2} y={padT} width={stepX} height={innerH} fill="transparent" style={{ cursor: "pointer" }} onClick={() => setMesSel(sel ? null : k)} />
                      {(i % stepLbl === 0 || sel) && <text x={X(i)} y={H - 6} textAnchor="middle" fontSize="9" fill={sel ? m.color : "#94a3b8"} fontWeight={sel ? 700 : 400}>{fmtMes(k)}</text>}
                    </g>
                  );
                })}
              </svg>
            </div>
          );
        })() : (
          <div style={{ display: "flex", alignItems: "flex-end", gap: 6, height: 150, overflowX: "auto", padding: "0 2px", marginBottom: 6 }}>
            {clausMes.map((k, i) => {
              const v = mesos[k] || { caps: 0, kg: 0 }; const h = Math.round((v.caps / maxCaps) * 110); const sel = mesSel === k;
              const buit = v.caps === 0; const mostraLbl = sel || i % stepLbl === 0;
              return (
                <div key={k} onClick={() => { if (!buit) setMesSel(sel ? null : k); }} style={{ display: "flex", flexDirection: "column", alignItems: "center", cursor: buit ? "default" : "pointer", minWidth: 20, flexShrink: 0 }}>
                  <div style={{ fontSize: 10, fontWeight: 700, color: sel ? m.color : "#94a3b8", marginBottom: 3, height: 13 }}>{buit ? "" : v.caps}</div>
                  <div style={{ width: 18, height: buit ? 2 : Math.max(3, h), background: buit ? "#e2e8f0" : (sel ? m.color : m.color + "99"), borderRadius: "5px 5px 0 0" }} />
                  <div style={{ fontSize: 9, color: sel ? m.color : "#94a3b8", marginTop: 4, fontWeight: sel ? 700 : 400, height: 11, whiteSpace: "nowrap" }}>{mostraLbl ? fmtMes(k) : ""}</div>
                </div>
              );
            })}
          </div>
        )}

        {mesSel && (() => {
          const v = mesos[mesSel] || { caps: 0, kg: 0 };
          const idx = clausMes.indexOf(mesSel);
          const regsSel = regs.filter(r => clauPeriode(r.data) === mesSel);
          const nOps = regsSel.length;
          // Desglossament desplegable: granja → lots
          const perG = {};
          regsSel.forEach(r => {
            const o = perG[r.granjaId] = perG[r.granjaId] || { nom: r.granja, caps: 0, kg: 0, lots: {} };
            o.caps += r.caps; o.kg += r.kg;
            const lo = o.lots[r.lotId] = o.lots[r.lotId] || { nom: r.lot, fase: r.fase, caps: 0, kg: 0 };
            lo.caps += r.caps; lo.kg += r.kg;
          });
          const gKeys = Object.keys(perG).sort((a, b) => perG[b].caps - perG[a].caps);
          // Variació respecte al període anterior (no buit)
          let prevIdx = idx - 1; while (prevIdx >= 0 && (mesos[clausMes[prevIdx]] || {}).caps === undefined) prevIdx--;
          const prevCaps = prevIdx >= 0 ? (mesos[clausMes[prevIdx]] || { caps: 0 }).caps : null;
          const delta = (prevCaps !== null && !acumulat) ? v.caps - prevCaps : null;
          const deltaPct = (delta !== null && prevCaps > 0) ? Math.round((delta / prevCaps) * 100) : null;
          const pm = v.caps > 0 && v.kg > 0 ? (v.kg / v.caps).toFixed(1) : null;
          return (
            <div style={{ background: "#fff", border: `1.5px solid ${m.color}55`, borderRadius: 12, padding: "12px 14px", marginBottom: 12, fontSize: 12, color: "#334155" }}>
              <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 8 }}>
                <strong style={{ color: m.color, fontSize: 14 }}>{fmtMes(mesSel)}</strong>
                <span style={{ fontSize: 10, color: "#94a3b8" }}>{nOps} {nOps === 1 ? "operació" : "operacions"}</span>
              </div>
              <div style={{ display: "flex", gap: 8, marginBottom: acumulat || gKeys.length || lKeys.length ? 10 : 0, flexWrap: "wrap" }}>
                <span style={{ background: `${m.color}15`, color: m.color, borderRadius: 7, padding: "4px 9px", fontWeight: 700 }}>{v.caps.toLocaleString("ca-ES")} caps</span>
                {v.kg > 0 && <span style={{ background: "#f1f5f9", borderRadius: 7, padding: "4px 9px" }}>{Math.round(v.kg).toLocaleString("ca-ES")} kg</span>}
                {pm && <span style={{ background: "#f1f5f9", borderRadius: 7, padding: "4px 9px" }}>{pm} kg/cap</span>}
                {acumulat && idx >= 0 && <span style={{ background: "#f1f5f9", borderRadius: 7, padding: "4px 9px" }}>acumulat: {cum[idx].toLocaleString("ca-ES")}</span>}
                {delta !== null && (
                  <span style={{ background: delta > 0 ? "#dcfce7" : delta < 0 ? "#fee2e2" : "#f1f5f9", color: delta > 0 ? "#15803d" : delta < 0 ? "#b91c1c" : "#64748b", borderRadius: 7, padding: "4px 9px", fontWeight: 600 }}>
                    {delta > 0 ? "▲" : delta < 0 ? "▼" : "="} {delta > 0 ? "+" : ""}{delta}{deltaPct !== null ? ` (${deltaPct > 0 ? "+" : ""}${deltaPct}%)` : ""} vs anterior
                  </span>
                )}
              </div>
              {gKeys.length > 0 && (
                <div>
                  <div style={{ fontSize: 10, fontWeight: 700, color: "#94a3b8", textTransform: "uppercase", letterSpacing: "0.04em", marginBottom: 6 }}>Granja › lot (toca per desplegar)</div>
                  <div style={{ display: "flex", flexDirection: "column", gap: 6 }}>
                    {gKeys.map(gid => {
                      const g = perG[gid]; const obert = granjaExp === gid;
                      const lKeys = Object.keys(g.lots).sort((a, b) => g.lots[b].caps - g.lots[a].caps);
                      return (
                        <div key={gid} style={{ border: "1px solid #eef2f7", borderRadius: 10, overflow: "hidden" }}>
                          <div onClick={() => setGranjaExp(obert ? null : gid)} style={{ display: "flex", alignItems: "center", gap: 8, padding: "8px 11px", background: obert ? `${m.color}0d` : "#fafbfc", cursor: "pointer" }}>
                            <span style={{ fontSize: 10, color: "#94a3b8", width: 10 }}>{obert ? "▾" : "▸"}</span>
                            <span style={{ flex: 1, fontWeight: 600 }}>{g.nom}</span>
                            <span style={{ fontWeight: 700, color: m.color }}>{g.caps} caps</span>
                            {g.kg > 0 && <span style={{ fontSize: 11, color: "#94a3b8" }}>{Math.round(g.kg).toLocaleString("ca-ES")} kg</span>}
                          </div>
                          {obert && (
                            <div style={{ padding: "4px 6px 6px" }}>
                              {lKeys.map(lid => {
                                const l = g.lots[lid];
                                return (
                                  <div key={lid} onClick={() => onObrirLot && onObrirLot(l.fase, gid, lid)} style={{ display: "flex", alignItems: "center", gap: 8, padding: "7px 8px", borderRadius: 8, cursor: onObrirLot ? "pointer" : "default" }}>
                                    <span style={{ flex: 1, overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>{l.nom}</span>
                                    <span style={{ fontWeight: 600, whiteSpace: "nowrap" }}>{l.caps} caps{l.kg > 0 ? ` · ${Math.round(l.kg).toLocaleString("ca-ES")} kg` : ""}</span>
                                    {onObrirLot && <span style={{ color: m.color, fontWeight: 700 }}>›</span>}
                                  </div>
                                );
                              })}
                              {onObrirLot && <div style={{ fontSize: 10, color: "#94a3b8", padding: "2px 8px 0" }}>Toca un lot per obrir-ne la fitxa.</div>}
                            </div>
                          )}
                        </div>
                      );
                    })}
                  </div>
                </div>
              )}
            </div>
          );
        })()}

        {clausGrup.length > 1 && (<>
          <div style={{ fontSize: 11, fontWeight: 700, color: "#64748b", textTransform: "uppercase", letterSpacing: "0.05em", margin: "4px 0 8px" }}>Per granja</div>
          <div style={{ display: "flex", flexDirection: "column", gap: 6 }}>
            {clausGrup.map(g => (
              <div key={g} style={{ display: "flex", alignItems: "center", gap: 10, background: "#fff", border: "1px solid #eef2f7", borderRadius: 10, padding: "8px 12px" }}>
                <div style={{ flex: 1, fontSize: 13, fontWeight: 600, color: "#334155" }}>{g}</div>
                <div style={{ fontSize: 13, fontWeight: 700, color: m.color }}>{grups[g].caps} caps</div>
                <div style={{ fontSize: 11, color: "#94a3b8" }}>{Math.round(grups[g].kg).toLocaleString("ca-ES")} kg</div>
              </div>
            ))}
          </div>
        </>)}
      </>)}

      {(() => {
        const gmdEng = gmdRefDeFase(data, "engreix");
        const ready = (data.engreix || []).flatMap(g => g.lots.filter(l => l.estat === "obert").map(l => ({ l, g })))
          .map(({ l, g }) => {
            const st = calcStats(l);
            if (st.cap <= 0) return null;
            const est = pesEstimatLot(l, gmdEng);
            const pes = est ? est.perPorc : null;
            const gmd = est ? est.gmd : null;
            const pct = pes ? pes / pesObjectiu : 0;
            const dies = (pes != null && pes >= pesObjectiu) ? 0 : (pes != null && gmd > 0 ? Math.ceil((pesObjectiu - pes) / (gmd / 1000)) : null);
            return { id: l.id, nom: l.nom, granja: g.nom, granjaId: g.id, caps: st.cap, pes, gmd, pct, dies, kg: pes != null ? Math.round(pes * st.cap) : null, font: est ? est.font : null };
          }).filter(Boolean).sort((a, b) => (b.pct || 0) - (a.pct || 0));
        const colFor = p => p >= 1 ? "#1D9E75" : p >= 0.9 ? "#f59e0b" : "#94a3b8";
        const etaTxt = d => d == null ? "—" : d === 0 ? "a punt ✓" : d <= 14 ? `~${d} dies` : `~${Math.round(d / 7)} setm.`;
        return (
          <div style={{ marginTop: 18, paddingTop: 16, borderTop: "1px solid #e2e8f0" }}>
            <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 4, gap: 8, flexWrap: "wrap" }}>
              <div style={{ fontSize: 13, fontWeight: 700, color: "#334155" }}>🥓 Lots a punt per escorxador</div>
              <label style={{ fontSize: 11, color: "#64748b", display: "flex", alignItems: "center", gap: 6 }}>
                Pes objectiu
                <input type="number" inputMode="numeric" value={pesObjectiu} onChange={e => setPesObjectiu(Math.max(1, parseInt(e.target.value) || 0))} style={{ width: 56, padding: "5px 7px", border: "1.5px solid #e0e0e0", borderRadius: 8, fontSize: 12, textAlign: "right", color: "#0f172a", background: "#fff" }} /> kg
              </label>
            </div>
            <div style={{ fontSize: 11, color: "#94a3b8", marginBottom: 10 }}>Lots d'engreix oberts, ordenats per proximitat al pes de venda (pes estimat avui).</div>
            {ready.length === 0 ? (
              <div style={{ textAlign: "center", color: "#94a3b8", fontSize: 13, padding: "16px 0" }}>Cap lot d'engreix obert amb animals.</div>
            ) : (
              <div style={{ display: "flex", flexDirection: "column", gap: 8 }}>
                {ready.map(r => {
                  const col = colFor(r.pct); const w = Math.min(100, Math.round((r.pct || 0) * 100));
                  return (
                    <div key={r.id} onClick={() => onObrirLot && onObrirLot("engreix", r.granjaId, r.id)} style={{ background: "#fff", border: "1px solid #eef2f7", borderRadius: 12, padding: "10px 12px", cursor: onObrirLot ? "pointer" : "default" }}>
                      <div style={{ display: "flex", alignItems: "center", gap: 8, marginBottom: 6 }}>
                        <div style={{ flex: 1, minWidth: 0 }}>
                          <div style={{ fontSize: 13, fontWeight: 700, color: "#0f172a", overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>{r.nom}</div>
                          <div style={{ fontSize: 11, color: "#94a3b8" }}>{r.granja} · {r.caps} caps{r.kg != null ? ` · ~${r.kg.toLocaleString("ca-ES")} kg tot.` : ""}</div>
                        </div>
                        <div style={{ textAlign: "right" }}>
                          <div style={{ fontSize: 14, fontWeight: 700, color: col }}>{r.pes != null ? r.pes.toFixed(1) + " kg" : "—"}</div>
                          <div style={{ fontSize: 11, fontWeight: 600, color: col }}>{etaTxt(r.dies)}</div>
                        </div>
                      </div>
                      <div style={{ height: 7, background: "#f1f5f9", borderRadius: 5, overflow: "hidden" }}>
                        <div style={{ width: w + "%", height: "100%", background: col, borderRadius: 5 }} />
                      </div>
                    </div>
                  );
                })}
              </div>
            )}
            <div style={{ fontSize: 10, color: "#cbd5e1", marginTop: 8 }}>Pes estimat = pes d'entrada + GMD × dies. Dies fins a l'objectiu segons el GMD del lot (real &gt; teòric &gt; mitjana de la fase).</div>
          </div>
        );
      })()}

      <div style={{ fontSize: 11, color: "#aaa", marginTop: 12 }}>Els gràfics fan servir el filtre d'estat i el rang de dates. La mètrica ja tria la fase corresponent (p. ex. «Truges» mira les Mares).</div>
    </div>
  );
}

function PantallaExportacio({ data, onLogout, onObrirLot }) {
  const [filtFases, setFiltFases] = useState(["transicio", "preengreix", "engreix", "mares"]);
  const [filtEstat, setFiltEstat] = useState("tots");
  const [filtTipus, setFiltTipus] = useState(["resum", "entrades", "sortides", "baixes", "tractaments"]);
  const [preview, setPreview] = useState(false);
  const [grafics, setGrafics] = useState(false);
  const [dataIni, setDataIni] = useState("");
  const [dataFi, setDataFi] = useState("");
  const toggleFase = f => setFiltFases(v => v.includes(f) ? v.filter(x => x !== f) : [...v, f]);
  const toggleTipus = t => setFiltTipus(v => v.includes(t) ? v.filter(x => x !== t) : [...v, t]);
  const ok = l => filtEstat === "tots" || (filtEstat === "obert" && l.estat === "obert") || (filtEstat === "tancat" && l.estat === "tancat");
  const dins = d => (!dataIni || (d && d >= dataIni)) && (!dataFi || (d && d <= dataFi));
  const lotEnRang = l => (!dataIni && !dataFi) || [...l.entrades, ...l.sortides, ...l.baixes, ...(l.tractaments || [])].some(x => dins(x.data));
  const nLots = filtFases.flatMap(f => data[f].flatMap(g => g.lots.filter(ok).filter(lotEnRang))).length;
  const nE = filtFases.flatMap(f => data[f].flatMap(g => g.lots.filter(ok).flatMap(l => l.entrades.filter(e => dins(e.data))))).length;
  const nS = filtFases.flatMap(f => data[f].flatMap(g => g.lots.filter(ok).flatMap(l => l.sortides.filter(s => dins(s.data))))).length;
  const nB = filtFases.flatMap(f => data[f].flatMap(g => g.lots.filter(ok).flatMap(l => l.baixes.filter(b => dins(b.data))))).length;
  const nT = filtFases.flatMap(f => data[f].flatMap(g => g.lots.filter(ok).flatMap(l => (l.tractaments || []).filter(t => dins(t.data))))).length;
  const compt = { resum: nLots, entrades: nE, sortides: nS, baixes: nB, tractaments: nT };
  const seccions = buildSeccions(data, { fases: filtFases, estat: filtEstat, tipusRegistre: filtTipus, dataIni, dataFi });
  const pill = (actiu, color = "#1D9E75") => ({ border: `1.5px solid ${actiu ? color : "#e0e0e0"}`, borderRadius: 20, padding: "7px 14px", background: actiu ? `${color}18` : "transparent", color: actiu ? color : "#888", fontSize: 13, fontWeight: actiu ? 600 : 400, cursor: "pointer" });
  return (
    <div style={{ flex: 1, overflowY: "auto", padding: "16px 14px 100px" }}>
      <div style={{ fontSize: 18, fontWeight: 700, marginBottom: 4 }}>Exportació</div>
      <div style={{ fontSize: 13, color: "#888", marginBottom: 20 }}>Filtra i descarrega el CSV compatible amb Excel i Google Sheets.</div>
      <div style={{ marginBottom: 18 }}>
        <div style={{ fontSize: 12, fontWeight: 700, color: "#555", textTransform: "uppercase", letterSpacing: "0.06em", marginBottom: 10 }}>Fase</div>
        <div style={{ display: "flex", gap: 8, flexWrap: "wrap" }}>
          {Object.values(FASES).filter(f => f.key !== "desmamats").map(f => <button key={f.key} onClick={() => toggleFase(f.key)} style={pill(filtFases.includes(f.key), f.color)}>{f.emoji} {f.label}</button>)}
        </div>
      </div>
      <div style={{ marginBottom: 18 }}>
        <div style={{ fontSize: 12, fontWeight: 700, color: "#555", textTransform: "uppercase", letterSpacing: "0.06em", marginBottom: 10 }}>Estat del lot</div>
        <div style={{ display: "flex", gap: 8 }}>
          {[["tots", "Tots"], ["obert", "Oberts"], ["tancat", "Tancats"]].map(([k, lbl]) => <button key={k} onClick={() => setFiltEstat(k)} style={pill(filtEstat === k)}>{lbl}</button>)}
        </div>
      </div>
      <div style={{ marginBottom: 18 }}>
        <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 10 }}>
          <div style={{ fontSize: 12, fontWeight: 700, color: "#555", textTransform: "uppercase", letterSpacing: "0.06em" }}>Rang de dates (opcional)</div>
          {(dataIni || dataFi) && <button onClick={() => { setDataIni(""); setDataFi(""); }} style={{ border: "none", background: "transparent", color: "#1D9E75", fontSize: 12, fontWeight: 600, cursor: "pointer", padding: 0 }}>Netejar</button>}
        </div>
        <div style={{ display: "flex", gap: 8 }}>
          <div style={{ flex: 1 }}>
            <label style={{ fontSize: 11, color: "#888", display: "block", marginBottom: 4 }}>Des de</label>
            <input type="date" value={dataIni} max={dataFi || undefined} onChange={e => setDataIni(e.target.value)} style={{ width: "100%", padding: "10px", border: "1.5px solid #e0e0e0", borderRadius: 10, fontSize: 14, boxSizing: "border-box", color: "#0f172a", background: "#fff" }} />
          </div>
          <div style={{ flex: 1 }}>
            <label style={{ fontSize: 11, color: "#888", display: "block", marginBottom: 4 }}>Fins a</label>
            <input type="date" value={dataFi} min={dataIni || undefined} onChange={e => setDataFi(e.target.value)} style={{ width: "100%", padding: "10px", border: "1.5px solid #e0e0e0", borderRadius: 10, fontSize: 14, boxSizing: "border-box", color: "#0f172a", background: "#fff" }} />
          </div>
        </div>
        <div style={{ fontSize: 11, color: "#aaa", marginTop: 6 }}>Filtra entrades, sortides, baixes i tractaments per data. Si es deixa buit, s'exporta tot.</div>
      </div>
      <div style={{ marginBottom: 20 }}>
        <div style={{ fontSize: 12, fontWeight: 700, color: "#555", textTransform: "uppercase", letterSpacing: "0.06em", marginBottom: 10 }}>Tipus de registre</div>
        <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 8 }}>
          {[["resum", "📋 Resum lots"], ["entrades", "📥 Entrades"], ["sortides", "📤 Sortides"], ["baixes", "💀 Baixes"], ["tractaments", "💊 Tractaments"]].map(([k, lbl]) => (
            <button key={k} onClick={() => toggleTipus(k)} style={{ ...pill(filtTipus.includes(k)), display: "flex", alignItems: "center", justifyContent: "space-between", gap: 6 }}>
              <span>{lbl}</span>
              <span style={{ fontSize: 11, background: filtTipus.includes(k) ? "rgba(29,158,117,0.15)" : "#f5f5f5", borderRadius: 10, padding: "1px 7px", color: filtTipus.includes(k) ? "#1D9E75" : "#aaa" }}>{compt[k]}</span>
            </button>
          ))}
        </div>
      </div>
      <button onClick={() => setGrafics(v => !v)} style={{ width: "100%", padding: "11px", border: "1.5px solid " + (grafics ? "#1D9E75" : "#ddd"), borderRadius: 12, background: grafics ? "rgba(29,158,117,0.08)" : "transparent", fontSize: 13, fontWeight: 600, color: grafics ? "#1D9E75" : "#555", cursor: "pointer", marginBottom: 10 }}>
        {grafics ? "▲ Amagar gràfics" : "📊 Veure gràfics i anàlisi"}
      </button>
      {grafics && <AnalisiExport data={data} filtEstat={filtEstat} dataIni={dataIni} dataFi={dataFi} onObrirLot={onObrirLot} />}
      <button onClick={() => setPreview(v => !v)} style={{ width: "100%", padding: "11px", border: "1.5px solid #ddd", borderRadius: 12, background: "transparent", fontSize: 13, color: "#555", cursor: "pointer", marginBottom: 10 }}>
        {preview ? "▲ Amagar previsualització" : "▼ Previsualitzar dades"}
      </button>
      {preview && (
        <div style={{ marginBottom: 14, display: "flex", flexDirection: "column", gap: 16 }}>
          {seccions.map((sec, si) => {
            const visibles = sec.rows.slice(0, 30);
            return (
              <div key={si} style={{ background: "#1e293b", borderRadius: 12, overflow: "hidden" }}>
                <div style={{ padding: "9px 12px", fontSize: 12, fontWeight: 700, color: "#fff", background: "rgba(255,255,255,0.06)", display: "flex", justifyContent: "space-between", alignItems: "center" }}>
                  <span>{sec.titol}</span>
                  <span style={{ fontSize: 11, fontWeight: 400, color: "rgba(255,255,255,0.5)" }}>{sec.rows.length} {sec.rows.length === 1 ? "registre" : "registres"}</span>
                </div>
                <div style={{ overflowX: "auto" }}>
                  <table style={{ borderCollapse: "collapse", width: "100%", fontSize: 11, color: "rgba(255,255,255,0.85)" }}>
                    <thead>
                      <tr>{(sec.header || []).map((h, hi) => <th key={hi} style={{ textAlign: "left", padding: "6px 10px", whiteSpace: "nowrap", fontWeight: 600, color: "rgba(255,255,255,0.6)", borderBottom: "1px solid rgba(255,255,255,0.12)", position: "sticky", top: 0, background: "#1e293b" }}>{h}</th>)}</tr>
                    </thead>
                    <tbody>
                      {visibles.map((row, ri) => (
                        <tr key={ri} style={{ background: ri % 2 ? "rgba(255,255,255,0.03)" : "transparent" }}>
                          {row.map((c, ci) => <td key={ci} style={{ padding: "5px 10px", whiteSpace: "nowrap", borderBottom: "1px solid rgba(255,255,255,0.05)" }}>{c}</td>)}
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
                {sec.rows.length > 30 && <div style={{ padding: "7px 12px", fontSize: 11, color: "rgba(255,255,255,0.45)" }}>… i {sec.rows.length - 30} registres més (es descarregaran tots)</div>}
              </div>
            );
          })}
        </div>
      )}
      {(() => {
        const habilitat = filtFases.length > 0 && filtTipus.length > 0;
        const nomBase = "granges_" + ((dataIni || dataFi) ? ((dataIni || "inici") + "_" + (dataFi || "avui")) : TODAY);
        return (<>
          <button onClick={() => downloadXlsx(seccions, nomBase + ".xlsx")} disabled={!habilitat}
            style={{ width: "100%", padding: "16px", background: habilitat ? "#1D6F42" : "#ccc", border: "none", borderRadius: 14, fontSize: 16, fontWeight: 700, color: "#fff", cursor: habilitat ? "pointer" : "default", marginBottom: 10, display: "flex", alignItems: "center", justifyContent: "center", gap: 10 }}>
            <span style={{ fontSize: 20 }}>📊</span> Descarregar Excel (.xlsx)
          </button>
          <button onClick={() => downloadCsv(seccionsToCsv(seccions), nomBase + ".csv")} disabled={!habilitat}
            style={{ width: "100%", padding: "13px", background: "transparent", border: "1.5px solid " + (habilitat ? "#1D9E75" : "#ccc"), borderRadius: 14, fontSize: 14, fontWeight: 600, color: habilitat ? "#1D9E75" : "#ccc", cursor: habilitat ? "pointer" : "default", marginBottom: 10, display: "flex", alignItems: "center", justifyContent: "center", gap: 8 }}>
            <span style={{ fontSize: 16 }}>⬇️</span> Descarregar CSV (Google Sheets)
          </button>
        </>);
      })()}
      <div style={{ background: "#EEF4FF", borderRadius: 12, padding: "12px 14px", fontSize: 12, color: "#555", lineHeight: 1.5, marginBottom: 20 }}>
        <div style={{ fontWeight: 600, marginBottom: 4, color: "#1A4DB0" }}>💡 Com obrir-ho</div>
        <div><strong>Excel:</strong> toca "Descarregar Excel (.xlsx)" i obre el fitxer — ja surt amb les columnes separades.</div>
        <div style={{ marginTop: 3 }}><strong>Google Sheets:</strong> pots fer servir el CSV i pujar-lo a Drive.</div>
      </div>
      <button onClick={onLogout} style={{ width: "100%", padding: "14px", background: "transparent", border: "1.5px solid #e2e8f0", borderRadius: 14, fontSize: 15, fontWeight: 600, color: "#94a3b8", cursor: "pointer" }}>🔒 Tancar sessió</button>
    </div>
  );
}

// ── Calculadora pesada ─────────────────────────────────────────────────────
const PESADA_KEY = "pesada_draft";
function CalculadoraPesada({ onConfirm, onCancel, capsTotal }) {
  const [viatges, setViatges] = useState(() => {
    try { const s = JSON.parse(localStorage.getItem(PESADA_KEY)); if (s?.viatges?.length) return s.viatges; } catch {}
    return [{ id: 1, brut: "", tara: "", caps: "" }];
  });
  const [modePes, setModePes] = useState(() => {
    try { const s = JSON.parse(localStorage.getItem(PESADA_KEY)); if (s?.modePes) return s.modePes; } catch {}
    return "viatge";
  });
  const [capsPerMostra, setCapsPerMostra] = useState(() => {
    try { const s = JSON.parse(localStorage.getItem(PESADA_KEY)); if (s?.capsPerMostra) return s.capsPerMostra; } catch {}
    return capsTotal ? String(capsTotal) : "";
  });
  const [recuperat, setRecuperat] = useState(() => {
    try { const s = JSON.parse(localStorage.getItem(PESADA_KEY)); return !!(s?.viatges?.length && s.viatges.some(v => v.brut)); } catch {}
    return false;
  });

  useEffect(() => {
    localStorage.setItem(PESADA_KEY, JSON.stringify({ viatges, modePes, capsPerMostra }));
  }, [viatges, modePes, capsPerMostra]);

  const neteja = () => localStorage.removeItem(PESADA_KEY);
  const addV = () => setViatges(v => [...v, { id: Date.now(), brut: "", tara: "", caps: "" }]);
  const updV = (id, k, val) => setViatges(v => v.map(x => x.id !== id ? x : { ...x, [k]: val }));
  const delV = id => setViatges(v => v.filter(x => x.id !== id));
  const valids = viatges.filter(v => parseFloat(v.brut) > 0);
  const pesNet = valids.reduce((s, v) => s + (parseFloat(v.brut) - (parseFloat(v.tara) || 0)), 0);
  const capsPesats = valids.reduce((s, v) => s + (parseInt(v.caps) || 0), 0);
  const pesMig = capsPesats > 0 ? pesNet / capsPesats : 0;
  const capsExt = parseInt(capsPerMostra) || 0;
  const pesExt = modePes === "mostra" && pesMig > 0 && capsExt > 0 ? pesMig * capsExt : null;
  const pesFinal = modePes === "mostra" && pesExt ? pesExt : pesNet;
  const capsFinals = modePes === "mostra" ? capsExt : (capsPesats > 0 ? capsPesats : (capsTotal || 0));
  const inp = { width: "100%", padding: "12px 10px", border: "1.5px solid var(--modal-border)", borderRadius: 10, fontSize: 15, background: "var(--modal-surface)", color: "#fff", boxSizing: "border-box" };
  const lbl = { fontSize: 12, fontWeight: 600, color: "rgba(255,255,255,0.6)", display: "block", marginBottom: 4 };
  return (
    <div style={{ position: "fixed", inset: 0, zIndex: 300, display: "flex", flexDirection: "column", justifyContent: "flex-end", background: "rgba(0,0,0,0.75)" }}>
      <div style={{ background: "#1a1a2e", borderRadius: "20px 20px 0 0", padding: "20px 16px 32px", maxHeight: "92vh", overflowY: "auto" }}>
        <div style={{ width: 40, height: 4, background: "rgba(255,255,255,0.3)", borderRadius: 2, margin: "0 auto 14px" }} />
        <div style={{ fontSize: 19, fontWeight: 700, color: "#fff", marginBottom: 4 }}>⚖️ Calculadora de pesada</div>
        <div style={{ fontSize: 13, color: "rgba(255,255,255,0.5)", marginBottom: recuperat ? 8 : 14 }}>Anota cada viatge. El pes net es calcula sol.</div>
        {recuperat && (
          <div style={{ background: "rgba(245,158,11,0.15)", border: "1px solid rgba(245,158,11,0.4)", borderRadius: 10, padding: "10px 14px", marginBottom: 14, display: "flex", alignItems: "center", gap: 10 }}>
            <span style={{ fontSize: 18 }}>🔄</span>
            <div>
              <div style={{ fontSize: 13, fontWeight: 600, color: "#f59e0b" }}>Pesada recuperada</div>
              <div style={{ fontSize: 12, color: "rgba(255,255,255,0.5)" }}>S'han recuperat els viatges anteriors.</div>
            </div>
            <button onClick={() => { setViatges([{ id: Date.now(), brut: "", tara: "", caps: "" }]); setRecuperat(false); }} style={{ marginLeft: "auto", border: "none", background: "transparent", color: "rgba(255,255,255,0.4)", fontSize: 12, cursor: "pointer", padding: "4px 8px" }}>Descartar</button>
          </div>
        )}
        <div style={{ display: "flex", gap: 8, marginBottom: 16 }}>
          {[["viatge", "Pesada completa"], ["mostra", "Per mostreig"]].map(([k, t]) => (
            <button key={k} onClick={() => setModePes(k)} style={{ flex: 1, padding: "10px", border: `1.5px solid ${modePes === k ? "#1D9E75" : "#444"}`, borderRadius: 12, background: modePes === k ? "rgba(29,158,117,0.2)" : "transparent", color: modePes === k ? "#1D9E75" : "rgba(255,255,255,0.5)", fontSize: 13, fontWeight: 600, cursor: "pointer" }}>{t}</button>
          ))}
        </div>
        {viatges.map((v, i) => (
          <div key={v.id} style={{ background: "rgba(255,255,255,0.05)", borderRadius: 14, padding: "12px", marginBottom: 10, border: "1px solid #333" }}>
            <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 10 }}>
              <span style={{ fontSize: 13, fontWeight: 700, color: "rgba(255,255,255,0.8)" }}>Viatge {i + 1}</span>
              {viatges.length > 1 && <button onClick={() => delV(v.id)} style={{ border: "none", background: "transparent", color: "#E24B4A", fontSize: 20, cursor: "pointer" }}>×</button>}
            </div>
            <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 8, marginBottom: 8 }}>
              <div><label style={lbl}>Pes brut (kg)</label><input type="number" inputMode="decimal" placeholder="Ex: 2450" value={v.brut} onChange={e => updV(v.id, "brut", e.target.value)} style={inp} /></div>
              <div><label style={lbl}>Tara (kg)</label><input type="number" inputMode="decimal" placeholder="Ex: 1800" value={v.tara} onChange={e => updV(v.id, "tara", e.target.value)} style={inp} /></div>
            </div>
            <div><label style={lbl}>{modePes === "mostra" ? "Animals mostrejats" : "Caps en aquest viatge"}</label><input type="number" inputMode="numeric" placeholder="Nombre de caps" value={v.caps} onChange={e => updV(v.id, "caps", e.target.value)} style={inp} /></div>
            {parseFloat(v.brut) > 0 && <div style={{ marginTop: 8, fontSize: 13, color: "#1D9E75", fontWeight: 600 }}>Net: {(parseFloat(v.brut) - (parseFloat(v.tara) || 0)).toFixed(0)} kg{parseInt(v.caps) > 0 && <span style={{ color: "rgba(255,255,255,0.45)", fontWeight: 400 }}> · {((parseFloat(v.brut) - (parseFloat(v.tara) || 0)) / parseInt(v.caps)).toFixed(1)} kg/cap</span>}</div>}
          </div>
        ))}
        <button onClick={addV} style={{ width: "100%", padding: "12px", border: "1.5px dashed #444", borderRadius: 12, background: "transparent", color: "rgba(255,255,255,0.5)", fontSize: 14, cursor: "pointer", marginBottom: 14 }}>+ Afegir viatge</button>
        {modePes === "mostra" && (
          <div style={{ background: "rgba(29,158,117,0.1)", border: "1px solid rgba(29,158,117,0.3)", borderRadius: 12, padding: "12px 14px", marginBottom: 14 }}>
            <div style={{ fontSize: 13, color: "#a0f0d0", fontWeight: 600, marginBottom: 8 }}>Extrapolació per mostreig</div>
            <div style={{ fontSize: 13, color: "rgba(255,255,255,0.6)", marginBottom: 10 }}>Pes mig: <strong style={{ color: "#1D9E75" }}>{pesMig > 0 ? pesMig.toFixed(2) + " kg/cap" : "—"}</strong></div>
            <label style={lbl}>Caps totals reals del lot</label>
            <input type="number" inputMode="numeric" value={capsPerMostra} onChange={e => setCapsPerMostra(e.target.value)} placeholder={capsTotal ? "Ex: " + capsTotal : "Caps totals"} style={inp} />
            {pesExt && <div style={{ marginTop: 8, fontSize: 13, color: "#a0f0d0" }}>Pes extrapol·lat: <strong>{pesExt.toFixed(0)} kg</strong></div>}
          </div>
        )}
        {pesNet > 0 && (
          <div style={{ background: "rgba(29,158,117,0.15)", border: "1px solid rgba(29,158,117,0.4)", borderRadius: 14, padding: "14px", marginBottom: 16 }}>
            <div style={{ fontSize: 11, fontWeight: 600, color: "rgba(255,255,255,0.5)", marginBottom: 8, textTransform: "uppercase", letterSpacing: "0.06em" }}>Resultat final</div>
            <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr 1fr", gap: 8, textAlign: "center" }}>
              <div><div style={{ fontSize: 11, color: "rgba(255,255,255,0.45)", marginBottom: 3 }}>Pes net total</div><div style={{ fontSize: 17, fontWeight: 700, color: "#1D9E75" }}>{pesFinal.toFixed(0)} kg</div></div>
              <div><div style={{ fontSize: 11, color: "rgba(255,255,255,0.45)", marginBottom: 3 }}>Caps</div><div style={{ fontSize: 17, fontWeight: 700, color: "#fff" }}>{capsFinals || "—"}</div></div>
              <div><div style={{ fontSize: 11, color: "rgba(255,255,255,0.45)", marginBottom: 3 }}>Pes mig</div><div style={{ fontSize: 17, fontWeight: 700, color: "#fff" }}>{capsFinals > 0 ? (pesFinal / capsFinals).toFixed(1) : "—"} kg</div></div>
            </div>
          </div>
        )}
        <button onClick={() => { if (!pesNet) return; neteja(); onConfirm({ pesKg: pesFinal.toFixed(0), caps: capsFinals || "" }); }} style={{ width: "100%", padding: "15px", background: "#1D9E75", border: "none", borderRadius: 14, fontSize: 16, fontWeight: 600, color: "#fff", cursor: "pointer", marginBottom: 10, opacity: pesNet > 0 ? 1 : 0.4 }}>Usar aquests valors</button>
        <button onClick={() => { neteja(); onCancel(); }} style={{ width: "100%", padding: "13px", background: "transparent", border: "none", fontSize: 15, color: "rgba(255,255,255,0.5)", cursor: "pointer" }}>Cancel·lar</button>
      </div>
    </div>
  );
}

// ── Modal formulari ────────────────────────────────────────────────────────
function ModalForm({ title, fields, onConfirm, onCancel, confirmLabel, confirmColor, extraContent, capsActuals }) {
  const [vals, setVals] = useState(() => { const i = {}; fields.forEach(f => { i[f.key] = f.default || ""; }); return i; });
  const [mostraPesada, setMostraPesada] = useState(false);
  const ambPes = fields.some(f => f.key === "pesKg");
  return (<>
    {mostraPesada && <CalculadoraPesada capsTotal={parseInt(vals.caps) || capsActuals || 0} onCancel={() => setMostraPesada(false)} onConfirm={({ pesKg, caps }) => { setVals(v => ({ ...v, pesKg, ...(caps ? { caps } : {}) })); setMostraPesada(false); }} />}
    <div style={{ position: "fixed", inset: 0, zIndex: 200, display: "flex", flexDirection: "column", justifyContent: "flex-end", background: "rgba(0,0,0,0.75)" }}>
      <div style={{ background: "#1e293b", borderRadius: "20px 20px 0 0", padding: "20px 16px 32px", maxHeight: "90vh", overflowY: "auto" }}>
        <div style={{ width: 40, height: 4, background: "rgba(255,255,255,0.3)", borderRadius: 2, margin: "0 auto 16px" }} />
        <div style={{ fontSize: 19, fontWeight: 700, marginBottom: 16, color: "#fff" }}>{title}</div>
        {ambPes && (
          <button onClick={() => setMostraPesada(true)} style={{ width: "100%", padding: "14px", border: "2px solid #1D9E75", borderRadius: 14, background: "rgba(29,158,117,0.2)", color: "#1D9E75", fontSize: 15, fontWeight: 700, cursor: "pointer", marginBottom: 18, display: "flex", alignItems: "center", justifyContent: "center", gap: 10 }}>
            <span style={{ fontSize: 22 }}>⚖️</span> Calculadora de pesada
          </button>
        )}
        {fields.map(f => (
          <div key={f.key} style={{ marginBottom: 16 }}>
            <label style={{ fontSize: 15, fontWeight: 600, color: "#fff", display: "block", marginBottom: 7 }}>{f.label}</label>
            {f.type === "select"
              ? <select value={vals[f.key]} onChange={e => setVals(v => ({ ...v, [f.key]: e.target.value }))} style={{ width: "100%", padding: "13px 12px", border: "1.5px solid var(--modal-border)", borderRadius: 12, fontSize: 15, background: "var(--modal-surface)", color: "#fff", boxSizing: "border-box" }}>{f.options.map(o => <option key={o.value} value={o.value} style={{ background: "#293548", color: "#fff" }}>{o.label}</option>)}</select>
              : <input type={f.type} value={vals[f.key]} placeholder={f.placeholder || ""} inputMode={f.inputMode} onChange={e => setVals(v => ({ ...v, [f.key]: e.target.value }))} style={{ width: "100%", padding: "13px 12px", border: "1.5px solid var(--modal-border)", borderRadius: 12, fontSize: 15, background: "var(--modal-surface)", color: "#fff", boxSizing: "border-box" }} />
            }
          </div>
        ))}
        {extraContent && extraContent(vals, setVals)}
        {ambPes && vals.pesKg && vals.caps && (
          <div style={{ background: "rgba(29,158,117,0.12)", border: "1px solid rgba(29,158,117,0.25)", borderRadius: 10, padding: "10px 14px", marginBottom: 12, fontSize: 13, color: "#a0f0d0" }}>
            Pes mig: <strong>{(parseFloat(vals.pesKg) / parseInt(vals.caps)).toFixed(1)} kg/cap</strong>
          </div>
        )}
        <button onClick={() => onConfirm(vals)} style={{ width: "100%", padding: "15px", background: confirmColor || "#1D9E75", border: "none", borderRadius: 14, fontSize: 16, fontWeight: 600, color: "#fff", cursor: "pointer", marginTop: 6 }}>{confirmLabel}</button>
        <button onClick={onCancel} style={{ width: "100%", padding: "14px", background: "transparent", border: "none", fontSize: 15, color: "rgba(255,255,255,0.6)", cursor: "pointer", marginTop: 8 }}>Cancel·lar</button>
      </div>
    </div>
  </>);
}

// ── Tasques ────────────────────────────────────────────────────────────────
function PantallaTasques() {
  const [tasques, setTasques] = useState([]);
  const [text, setText] = useState("");
  const [carregant, setCarregant] = useState(true);
  const [autor, setAutor] = useState("");
  const [mostrarFetes, setMostrarFetes] = useState(false);

  const carregar = useCallback(async () => {
    const { data } = await supabase.from("tasques").select("*").order("created_at", { ascending: false });
    setTasques(data || []); setCarregant(false);
  }, []);

  useEffect(() => {
    carregar();
    supabase.auth.getUser().then(({ data: { user } }) => setAutor(user?.email || ""));
    const sub = supabase.channel("rt_tasques")
      .on("postgres_changes", { event: "*", schema: "public", table: "tasques" }, carregar)
      .subscribe();
    return () => supabase.removeChannel(sub);
  }, [carregar]);

  const afegir = async () => {
    if (!text.trim()) return;
    await supabase.from("tasques").insert({ text: text.trim(), feta: false, data: TODAY, autor });
    setText("");
  };

  const toggleFeta = async (id, feta) => {
    await supabase.from("tasques").update({ feta: !feta }).eq("id", id);
  };

  const eliminar = async id => {
    await supabase.from("tasques").delete().eq("id", id);
  };

  const pendents = tasques.filter(t => !t.feta);
  const fetes = tasques.filter(t => t.feta);

  const TarjetaTasca = ({ t }) => (
    <div style={{ background: t.feta ? "#f8fafc" : "#fff", border: "1px solid " + (t.feta ? "#e2e8f0" : "#d1fae5"), borderRadius: 14, padding: "14px", marginBottom: 10, display: "flex", gap: 12, alignItems: "flex-start" }}>
      <button onClick={() => toggleFeta(t.id, t.feta)} style={{ flexShrink: 0, marginTop: 2, width: 24, height: 24, borderRadius: 6, border: "2px solid " + (t.feta ? "#10b981" : "#cbd5e1"), background: t.feta ? "#10b981" : "transparent", cursor: "pointer", display: "flex", alignItems: "center", justifyContent: "center", fontSize: 14, color: "#fff" }}>
        {t.feta ? "✓" : ""}
      </button>
      <div style={{ flex: 1, minWidth: 0 }}>
        <div style={{ fontSize: 15, color: t.feta ? "#94a3b8" : "#0f172a", lineHeight: 1.5, textDecoration: t.feta ? "line-through" : "none", whiteSpace: "pre-wrap", wordBreak: "break-word" }}>{t.text}</div>
        <div style={{ fontSize: 11, color: "#aaa", marginTop: 5, display: "flex", gap: 8 }}>
          <span>{t.data}</span>
          {t.autor && <span>· {t.autor.split("@")[0]}</span>}
        </div>
      </div>
      {t.feta && (
        <button onClick={() => eliminar(t.id)} style={{ flexShrink: 0, border: "none", background: "transparent", color: "#fca5a5", fontSize: 16, cursor: "pointer", padding: 2 }}>🗑️</button>
      )}
    </div>
  );

  return (
    <div style={{ flex: 1, overflowY: "auto", padding: "16px 14px 100px" }}>
      <div style={{ display: "flex", justifyContent: "space-between", alignItems: "baseline", marginBottom: 4 }}>
        <div style={{ fontSize: 18, fontWeight: 700 }}>Tasques</div>
        {pendents.length > 0 && <div style={{ fontSize: 12, fontWeight: 600, color: "#10b981", background: "#d1fae5", borderRadius: 20, padding: "3px 10px" }}>{pendents.length} pendents</div>}
      </div>
      <div style={{ fontSize: 13, color: "#888", marginBottom: 16 }}>Llista compartida entre tots els empleats · s'actualitza en temps real</div>

      {/* Nova tasca */}
      <div style={{ background: "#f8fafc", border: "1.5px solid #e2e8f0", borderRadius: 14, padding: "14px", marginBottom: 20 }}>
        <textarea value={text} onChange={e => setText(e.target.value)} onKeyDown={e => { if (e.key === "Enter" && !e.shiftKey) { e.preventDefault(); afegir(); } }} placeholder="Nova tasca… (Enter per guardar)" rows={2} style={{ width: "100%", border: "none", background: "transparent", fontSize: 15, color: "#0f172a", resize: "none", outline: "none", fontFamily: "var(--font-sans)", boxSizing: "border-box" }} />
        <div style={{ display: "flex", justifyContent: "flex-end", marginTop: 4 }}>
          <button onClick={afegir} disabled={!text.trim()} style={{ padding: "8px 20px", background: text.trim() ? "#10b981" : "#e2e8f0", border: "none", borderRadius: 10, fontSize: 14, fontWeight: 600, color: text.trim() ? "#fff" : "#aaa", cursor: text.trim() ? "pointer" : "default" }}>Afegir</button>
        </div>
      </div>

      {/* Pendents */}
      {carregant ? (
        <div style={{ textAlign: "center", color: "#aaa", fontSize: 14, marginTop: 32 }}>Carregant…</div>
      ) : pendents.length === 0 && fetes.length === 0 ? (
        <div style={{ textAlign: "center", color: "#bbb", fontSize: 14, marginTop: 48 }}>✅<br /><br />Cap tasca pendent.<br />Bona feina!</div>
      ) : (
        <>
          {pendents.length === 0 && <div style={{ textAlign: "center", color: "#10b981", fontSize: 14, marginBottom: 20, fontWeight: 600 }}>✅ Totes les tasques fetes!</div>}
          {pendents.map(t => <TarjetaTasca key={t.id} t={t} />)}

          {/* Fetes */}
          {fetes.length > 0 && (
            <div style={{ marginTop: 8 }}>
              <button onClick={() => setMostrarFetes(v => !v)} style={{ background: "transparent", border: "none", fontSize: 13, color: "#94a3b8", cursor: "pointer", padding: "6px 0", display: "flex", alignItems: "center", gap: 6, marginBottom: 10 }}>
                <span>{mostrarFetes ? "▾" : "▸"}</span> Fetes ({fetes.length})
              </button>
              {mostrarFetes && fetes.map(t => <TarjetaTasca key={t.id} t={t} />)}
            </div>
          )}
        </>
      )}
    </div>
  );
}

// ── Alertes ────────────────────────────────────────────────────────────────
function PantallaAlertes({ data, onLotClick, dismissed, onDismiss }) {
  const totes = Object.entries(data).filter(([f]) => ["transicio", "preengreix", "engreix", "mares"].includes(f)).flatMap(([f, gs]) => gs.flatMap(g => g.lots.flatMap(l => detectarAlertes(l, g.nom, f))));
  const noves = totes.filter(a => !dismissed.has(`${a.fase}-${a.granja}-${a.lot}-${a.regla}`));
  return (
    <div style={{ padding: "16px 12px", overflowY: "auto", flex: 1 }}>
      <div style={{ fontSize: 18, fontWeight: 600, marginBottom: 4 }}>Alertes</div>
      <div style={{ fontSize: 13, color: "#888", marginBottom: 16 }}>{noves.length === 0 ? "Tot correcte" : "Lots que requereixen atenció"}</div>
      {noves.length === 0 && <div style={{ textAlign: "center", padding: "48px 0", color: "#aaa" }}><div style={{ fontSize: 48, marginBottom: 12 }}>✅</div><div style={{ fontSize: 15 }}>Cap alerta activa</div></div>}
      {noves.map((a, i) => {
        const crit = a.nivell === "alerta";
        return (
          <div key={i} style={{ background: crit ? "#FCEBEB" : "#FAEEDA", border: `1px solid ${crit ? "#F7C1C1" : "#FAC775"}`, borderRadius: 14, padding: "14px", marginBottom: 10 }}>
            <div style={{ display: "flex", justifyContent: "space-between", alignItems: "flex-start" }}>
              <div style={{ flex: 1 }}>
                <div style={{ display: "flex", alignItems: "center", gap: 8, marginBottom: 6 }}>
                  <span style={{ fontSize: 18 }}>{crit ? "🔴" : "🟡"}</span>
                  <span style={{ fontWeight: 600, fontSize: 14, color: crit ? "#A32D2D" : "#633806" }}>{a.lot}</span>
                  <span style={{ fontSize: 11, background: "rgba(0,0,0,0.08)", borderRadius: 6, padding: "1px 7px" }}>{FASES[a.fase].label}</span>
                </div>
                <div style={{ fontSize: 13, color: "#555", marginBottom: 2 }}>📍 {a.granja}</div>
                <div style={{ fontSize: 14, fontWeight: 500, color: crit ? "#A32D2D" : "#633806", marginBottom: 3 }}>{a.msg}</div>
                <div style={{ fontSize: 12, color: "#777" }}>{a.detall}</div>
              </div>
              <button onClick={() => onDismiss(a)} style={{ border: "none", background: "transparent", fontSize: 20, color: "#aaa", cursor: "pointer", padding: "0 0 0 8px" }}>×</button>
            </div>
            <button onClick={() => onLotClick(a)} style={{ marginTop: 10, width: "100%", padding: "9px", border: `1px solid ${crit ? "#F7C1C1" : "#FAC775"}`, borderRadius: 10, background: "transparent", fontSize: 13, fontWeight: 500, color: crit ? "#A32D2D" : "#633806", cursor: "pointer" }}>Veure lot →</button>
          </div>
        );
      })}
    </div>
  );
}

// ── Login ──────────────────────────────────────────────────────────────────
function PantallaLogin() {
  const [email, setEmail] = useState("");
  const [contrasenya, setContrasenya] = useState("");
  const [error, setError] = useState("");
  const [mostrar, setMostrar] = useState(false);
  const [carregant, setCarregant] = useState(false);
  const handleLogin = async () => {
    if (!email || !contrasenya) return;
    setCarregant(true); setError("");
    const { error: err } = await supabase.auth.signInWithPassword({ email: email.trim(), password: contrasenya });
    setCarregant(false);
    if (err) { setError("Correu o contrasenya incorrectes"); setTimeout(() => setError(""), 3000); }
  };
  const inp = { width: "100%", padding: "14px 12px", border: "1.5px solid #e2e8f0", borderRadius: 12, fontSize: 16, background: "#fff", color: "#0f172a", boxSizing: "border-box", outline: "none", fontFamily: "var(--font-sans)" };
  return (
    <div style={{ height: "100vh", display: "flex", flexDirection: "column", alignItems: "center", justifyContent: "center", background: "linear-gradient(135deg, #0f172a 0%, #1e3a5f 100%)", padding: "0 24px", fontFamily: "var(--font-sans)" }}>
      <div style={{ width: "100%", maxWidth: 360, background: "#fff", borderRadius: 24, padding: "40px 32px", boxShadow: "0 24px 60px rgba(0,0,0,0.3)" }}>
        <div style={{ textAlign: "center", marginBottom: 32 }}>
          <div style={{ fontSize: 48, marginBottom: 12 }}>🐷</div>
          <div style={{ fontSize: 22, fontWeight: 700, color: "#0f172a", marginBottom: 4 }}>Control de Granges</div>
          <div style={{ fontSize: 13, color: "#94a3b8" }}>Inicia sessió per continuar</div>
        </div>
        <div style={{ marginBottom: 14 }}>
          <label style={{ fontSize: 13, fontWeight: 600, color: "#475569", display: "block", marginBottom: 6 }}>Correu electrònic</label>
          <input type="email" value={email} onChange={e => { setEmail(e.target.value); setError(""); }} onKeyDown={e => e.key === "Enter" && handleLogin()} placeholder="correu@exemple.com" autoCapitalize="none" autoComplete="email" style={inp} />
        </div>
        <div style={{ marginBottom: 24 }}>
          <label style={{ fontSize: 13, fontWeight: 600, color: "#475569", display: "block", marginBottom: 6 }}>Contrasenya</label>
          <div style={{ position: "relative" }}>
            <input type={mostrar ? "text" : "password"} value={contrasenya} onChange={e => { setContrasenya(e.target.value); setError(""); }} onKeyDown={e => e.key === "Enter" && handleLogin()} placeholder="Contrasenya" autoComplete="current-password" style={{ ...inp, paddingRight: 48 }} />
            <button onClick={() => setMostrar(v => !v)} style={{ position: "absolute", right: 12, top: "50%", transform: "translateY(-50%)", border: "none", background: "transparent", color: "#94a3b8", fontSize: 18, cursor: "pointer", padding: 0 }}>{mostrar ? "🙈" : "👁️"}</button>
          </div>
        </div>
        {error && <div style={{ background: "#fef2f2", border: "1px solid #fecaca", borderRadius: 10, padding: "10px 14px", fontSize: 13, color: "#dc2626", marginBottom: 16, textAlign: "center" }}>{error}</div>}
        <button onClick={handleLogin} disabled={carregant} style={{ width: "100%", padding: "15px", background: carregant ? "#6ee7b7" : "#10b981", border: "none", borderRadius: 14, fontSize: 16, fontWeight: 700, color: "#fff", cursor: carregant ? "default" : "pointer", letterSpacing: "0.02em" }}>{carregant ? "Entrant…" : "Entrar"}</button>
      </div>
    </div>
  );
}

// ── Traçabilitat ───────────────────────────────────────────────────────────
function PantallaTracabilitat({ data, onLotClick }) {
  const fasesOrdre = ["desmamats", "transicio", "preengreix", "engreix", "mares"];

  const totsLots = fasesOrdre.slice(1).flatMap(f =>
    (data[f] || []).flatMap(g => g.lots.map(l => ({ ...l, fase: f, granjaNom: g.nom, granjaId: g.id })))
  );
  const lotById = Object.fromEntries(totsLots.map(l => [l.id, l]));
  const gmdRefPerFase = {}; ["transicio", "preengreix", "engreix", "mares"].forEach(f => { gmdRefPerFase[f] = gmdRefDeFase(data, f); });

  const lotsPerFase = {
    desmamats: (data.desmamats || []),
    transicio:  (data.transicio  || []).flatMap(g => g.lots.map(l => ({ ...l, fase: "transicio",  granjaNom: g.nom, granjaId: g.id }))),
    preengreix: (data.preengreix || []).flatMap(g => g.lots.map(l => ({ ...l, fase: "preengreix", granjaNom: g.nom, granjaId: g.id }))),
    engreix:    (data.engreix    || []).flatMap(g => g.lots.map(l => ({ ...l, fase: "engreix",    granjaNom: g.nom, granjaId: g.id }))),
    mares:      (data.mares      || []).flatMap(g => g.lots.map(l => ({ ...l, fase: "mares",      granjaNom: g.nom, granjaId: g.id }))),
  };

  // Selecció i llinatge (avantpassats + descendents)
  const [selId, setSelId] = useState(null);
  const desmamats = data.desmamats || [];
  const desmByLot = {}; desmamats.forEach(d => { if (d.lot_id) desmByLot[d.lot_id] = d.id; });
  const parentOf = id => { const lot = lotById[id]; if (lot) { if (lot.parentLotId) return lot.parentLotId; if (desmByLot[id]) return desmByLot[id]; } return null; };
  const childrenOf = id => { const kids = totsLots.filter(x => x.parentLotId === id).map(x => x.id); const d = desmamats.find(x => x.id === id); if (d && d.lot_id) kids.push(d.lot_id); return kids; };
  const traça = new Set();
  if (selId) {
    traça.add(selId);
    let cur = selId; while (true) { const p = parentOf(cur); if (!p || traça.has(p)) break; traça.add(p); cur = p; }
    const stack = [selId]; while (stack.length) { const id = stack.pop(); childrenOf(id).forEach(k => { if (!traça.has(k)) { traça.add(k); stack.push(k); } }); }
  }
  const enTr = id => !selId || traça.has(id);   // ressaltat / normal
  const opac = id => (selId && !traça.has(id)) ? 0.35 : 1;
  const selNom = selId ? (lotById[selId]?.nom || (desmamats.find(d => d.id === selId)?.granja + " (desmamats)") || "") : "";

  // Desplaçar la traça perquè es vegi sencera (del primer avantpassat ressaltat)
  const scrollRef = useRef(null);
  const primerTraçaRef = useRef(null);
  useEffect(() => {
    if (selId && primerTraçaRef.current) {
      primerTraçaRef.current.scrollIntoView({ behavior: "smooth", inline: "start", block: "nearest" });
    }
  }, [selId]);
  // Índex de fase del primer element de la traça (per saber quina targeta és la d'ancoratge)
  let faseAncora = null;
  if (selId) {
    for (const f of fasesOrdre) {
      const arr = lotsPerFase[f];
      if (arr.some(x => traça.has(x.id))) { faseAncora = f; break; }
    }
  }
  const esAncora = (f, id) => selId && f === faseAncora && traça.has(id) &&
    lotsPerFase[f].find(x => traça.has(x.id))?.id === id;

  return (
    <div style={{ flex: 1, overflowY: "auto", paddingBottom: 80 }}>
      <div style={{ padding: "12px 16px 8px" }}>
        <div style={{ fontSize: 20, fontWeight: 700, marginBottom: 2 }}>Traçabilitat</div>
        {selId
          ? <div style={{ fontSize: 13, color: "#0891b2", marginBottom: 12, fontWeight: 600, cursor: "pointer" }} onClick={() => setSelId(null)}>Traça de «{selNom}» ressaltada · toca aquí o el lot per treure-la ✕</div>
          : <div style={{ fontSize: 13, color: "#888", marginBottom: 12 }}>Toca un lot per ressaltar tota la seva traça · desplaça horitzontalment</div>}
      </div>
      <div ref={scrollRef} style={{ overflowX: "auto", paddingBottom: 12 }}>
        <div style={{ display: "flex", gap: 0, padding: "0 12px", minWidth: "max-content", alignItems: "flex-start" }}>
          {fasesOrdre.map((f, fi) => {
            const info = FASES[f];
            const lots = lotsPerFase[f];
            const isLast = fi === fasesOrdre.length - 1;
            return (
              <div key={f} style={{ display: "flex", alignItems: "flex-start" }}>
                <div style={{ width: 155 }}>
                  <div style={{ background: info.bgLight, borderRadius: 10, padding: "7px 10px", marginBottom: 10, display: "flex", alignItems: "center", gap: 6, border: `1px solid ${info.color}33` }}>
                    <span style={{ fontSize: 15 }}>{info.emoji}</span>
                    <span style={{ fontSize: 12, fontWeight: 700, color: info.colorDark }}>{info.label}</span>
                    <span style={{ fontSize: 10, color: info.color, marginLeft: "auto" }}>{lots.length}</span>
                  </div>
                  {lots.length === 0 && (
                    <div style={{ fontSize: 11, color: "#ccc", textAlign: "center", padding: "20px 0" }}>Sense lots</div>
                  )}
                  {f === "desmamats" ? lots.map(d => {
                    const garArr = Array.isArray(d.garrins) ? d.garrins : [];
                    const tG = garArr.reduce((s, g) => s + (g || 0), 0);
                    const tT = garArr.filter(g => g > 0).length;
                    return (
                      <div key={d.id} ref={esAncora("desmamats", d.id) ? primerTraçaRef : null} onClick={() => setSelId(selId === d.id ? null : d.id)} style={{ background: enTr(d.id) && selId ? info.bgLight : "#fff", borderRadius: 12, padding: "10px 12px", marginBottom: 8, border: `${enTr(d.id) && selId ? 2 : 1.5}px solid ${enTr(d.id) && selId ? info.color : info.color + "33"}`, boxShadow: "var(--shadow-sm)", opacity: opac(d.id), cursor: "pointer" }}>
                        <div style={{ fontSize: 12, fontWeight: 700, color: info.colorDark, marginBottom: 2 }}>{d.granja}</div>
                        <div style={{ fontSize: 10, color: "#aaa", marginBottom: 4 }}>{d.data}</div>
                        <div style={{ fontSize: 11, color: "#555" }}>{tT} truges · {tG} garrins</div>
                        {d.lot_id && <div style={{ fontSize: 10, color: FASES.transicio.color, marginTop: 4, fontWeight: 600 }}>→ Transició</div>}
                      </div>
                    );
                  }) : lots.map(l => {
                    const st = calcStats(l);
                    const pare = l.parentLotId ? lotById[l.parentLotId] : null;
                    const fills = totsLots.filter(x => x.parentLotId === l.id);
                    const b = bdg(l.estat);
                    const faseFill = fills[0] ? FASES[fills[0].fase] : null;
                    const hi = enTr(l.id) && selId;
                    const estW = st.psm == null ? pesEstimatLot(l, gmdRefPerFase[l.fase]) : null;
                    return (
                      <div key={l.id} ref={esAncora(f, l.id) ? primerTraçaRef : null} onClick={() => setSelId(selId === l.id ? null : l.id)} style={{ background: hi ? info.bgLight : "#fff", borderRadius: 12, padding: "10px 12px", marginBottom: 8, border: `${hi ? 2 : 1.5}px solid ${hi ? info.color : (l.estat === "obert" ? info.color + "55" : "#e2e8f0")}`, boxShadow: hi ? `0 0 0 2px ${info.color}22` : "var(--shadow-sm)", opacity: opac(l.id), cursor: "pointer" }}>
                        <div style={{ display: "flex", justifyContent: "space-between", alignItems: "flex-start", marginBottom: 3 }}>
                          <div style={{ fontSize: 12, fontWeight: 700, color: info.colorDark, wordBreak: "break-all", flex: 1 }}>{l.nom}</div>
                          <span style={{ fontSize: 9, background: b.bg, color: b.color, borderRadius: 4, padding: "1px 5px", flexShrink: 0, marginLeft: 4 }}>{b.text}</span>
                        </div>
                        <div style={{ fontSize: 10, color: "#888", marginBottom: 4 }}>{l.granjaNom}</div>
                        <div style={{ fontSize: 11, color: "#555" }}>{st.cap} caps · {st.tB} baixes</div>
                        {st.psm != null
                          ? <div style={{ fontSize: 10, color: info.colorDark, marginTop: 3, fontWeight: 600 }}>⚖️ Pes mig sortida: {st.psm} kg{st.tCS ? ` · ${st.tCS} venuts` : ""}</div>
                          : estW && <div style={{ fontSize: 10, color: "#94a3b8", marginTop: 3 }}>⚖️ Pes est.: {estW.perPorc.toFixed(1)} kg/cap</div>}
                        {pare && <div style={{ fontSize: 10, color: "#aaa", marginTop: 4 }}>← {pare.nom}</div>}
                        {fills.length > 0 && <div style={{ fontSize: 10, color: faseFill?.color || "#888", marginTop: 2, fontWeight: 600 }}>→ {fills.map(c => c.nom).join(", ")}</div>}
                        {selId === l.id && onLotClick && (
                          <button onClick={e => { e.stopPropagation(); onLotClick(l.fase, l.granjaId, l.id); }} style={{ width: "100%", marginTop: 8, padding: "7px", border: `1.5px solid ${info.color}`, borderRadius: 9, background: "#fff", color: info.colorDark, fontSize: 11, fontWeight: 700, cursor: "pointer" }}>Obrir fitxa →</button>
                        )}
                      </div>
                    );
                  })}
                </div>
                {!isLast && (
                  <div style={{ display: "flex", flexDirection: "column", alignItems: "center", paddingTop: 40, width: 24, flexShrink: 0 }}>
                    <div style={{ fontSize: 14, color: "#ddd" }}>›</div>
                  </div>
                )}
              </div>
            );
          })}
        </div>
      </div>
    </div>
  );
}

// ── Desmamats ──────────────────────────────────────────────────────────────
function PantallaDesmamats({ registres, grangesTransicio, onGuardar, onCrearLot, toast, explotacionsMares = [] }) {
  const fc = FASES.desmamats;
  // Pes dels garrins desmamats (kg): de l'entrada del lot de transició enllaçat (origen "Desmamats")
  const totsTrLots = (grangesTransicio || []).flatMap(g => g.lots || []);
  const pesDesmamada = r => { if (!r || !r.lot_id) return 0; const l = totsTrLots.find(x => x.id === r.lot_id); return l ? (l.entrades || []).filter(e => e.origen === "Desmamats").reduce((s, e) => s + (e.pesKg || 0), 0) : 0; };
  const [metricaDes, setMetricaDes] = useState("gartruja");
  const [puntSel, setPuntSel] = useState(null);
  const [vista, setVista] = useState("llista");
  const [seleccionat, setSeleccionat] = useState(null);
  const [granja, setGranja] = useState("");
  const [dataDes, setDataDes] = useState(TODAY);
  const [truges, setTruges] = useState([{ id: 1, garrins: "" }]);
  const [nomLot, setNomLot] = useState("");
  const [granjaDestiId, setGranjaDestiId] = useState("");
  const [pesDes, setPesDes] = useState("");
  const [desantLot, setDesantLot] = useState(false);
  const [desant, setDesant] = useState(false);
  const [mostraPesada, setMostraPesada] = useState(false);
  const [mode, setMode] = useState("truja"); // "truja" | "rapid"
  const [qTruges, setQTruges] = useState("");
  const [qGarrins, setQGarrins] = useState("");
  const [qNomLot, setQNomLot] = useState("");
  const [qGranjaDesti, setQGranjaDesti] = useState("");
  const [qPesMode, setQPesMode] = useState("total"); // "total" | "garri"
  const [qPes, setQPes] = useState("");

  const totalTruges = truges.filter(t => parseInt(t.garrins) > 0).length;
  const totalGarrins = truges.reduce((s, t) => s + (parseInt(t.garrins) || 0), 0);
  const mittana = totalTruges > 0 ? (totalGarrins / totalTruges).toFixed(1) : "—";

  const resetNou = () => { setGranja(""); setDataDes(TODAY); setTruges([{ id: 1, garrins: "" }]); setQTruges(""); setQGarrins(""); setQNomLot(""); setQGranjaDesti(""); setQPes(""); setQPesMode("total"); };
  const afegirTruja = () => setTruges(v => [...v, { id: Date.now(), garrins: "" }]);
  const updTruja = (id, val) => setTruges(v => v.map(t => t.id !== id ? t : { ...t, garrins: val }));
  const elimTruja = id => setTruges(v => v.length > 1 ? v.filter(t => t.id !== id) : v);

  const guardar = async () => {
    if (!granja) { toast("Indica la granja", "avis"); return; }
    if (totalGarrins === 0) { toast("Afegeix almenys un garri", "avis"); return; }
    setDesant(true);
    await onGuardar({ granja, data: dataDes, garrins: truges.map(t => parseInt(t.garrins) || 0) });
    setDesant(false);
    setVista("llista");
    resetNou();
  };

  const nQT = parseInt(qTruges) || 0;
  const nQG = parseInt(qGarrins) || 0;
  const qMitjana = nQT > 0 ? (nQG / nQT).toFixed(1) : "—";
  const qPesTotal = qPesMode === "garri" ? (parseFloat(qPes) || 0) * nQG : (parseFloat(qPes) || 0);
  const qVolLot = !!(qNomLot && qGranjaDesti);

  const guardarRapid = async () => {
    if (!granja) { toast("Indica la granja", "avis"); return; }
    if (nQT <= 0) { toast("Indica el nombre de truges", "avis"); return; }
    if (nQG <= 0) { toast("Indica el nombre de garrins", "avis"); return; }
    // Distribueix els garrins de manera uniforme entre les truges
    const base = Math.floor(nQG / nQT); let resta = nQG - base * nQT;
    const garrins = Array.from({ length: nQT }, () => { const extra = resta > 0 ? 1 : 0; if (resta > 0) resta--; return base + extra; });
    setDesant(true);
    const id = await onGuardar({ granja, data: dataDes, garrins });
    if (qVolLot && id) {
      await onCrearLot({ desmamatsId: id, nomLot: qNomLot, granjaDestiId: qGranjaDesti, totalGarrins: nQG, data: dataDes, pesKg: String(qPesTotal) });
    }
    setDesant(false);
    setVista("llista");
    resetNou();
  };

  const inp = { width: "100%", padding: "12px", border: "1.5px solid #e2e8f0", borderRadius: 12, fontSize: 15, background: "#fff", color: "#0f172a", boxSizing: "border-box" };

  if (vista === "nou") return (
    <div style={{ flex: 1, overflowY: "auto", paddingBottom: 100 }}>
      <div style={{ padding: "12px 16px 8px" }}>
        <button onClick={() => { setVista("llista"); resetNou(); }} style={{ border: "none", background: "transparent", fontSize: 13, color: fc.color, padding: "0 0 6px", cursor: "pointer" }}>← Enrere</button>
        <div style={{ fontSize: 20, fontWeight: 700, marginBottom: 4 }}>Nova desmamada</div>
        <div style={{ fontSize: 13, color: "#888", marginBottom: 16 }}>{mode === "rapid" ? "Apunta els totals sense entrar truja per truja." : "Anota els garrins per cada truja desmamada."}</div>
      </div>
      <div style={{ padding: "0 16px" }}>
        <div style={{ marginBottom: 14 }}>
          <label style={{ fontSize: 13, fontWeight: 600, color: "#475569", display: "block", marginBottom: 6 }}>Data</label>
          <input type="date" value={dataDes} onChange={e => setDataDes(e.target.value)} style={inp} />
        </div>
        <div style={{ marginBottom: 20 }}>
          <label style={{ fontSize: 13, fontWeight: 600, color: "#475569", display: "block", marginBottom: 6 }}>Granja on es desmama (Fase 1 · Mares)</label>
          {explotacionsMares.length > 0 ? (
            <>
              <select value={granja} onChange={e => setGranja(e.target.value)} style={inp}>
                <option value="">— Selecciona la granja —</option>
                {explotacionsMares.map(e => <option key={e.id} value={e.nom}>{e.nom}</option>)}
              </select>
              <div style={{ fontSize: 11, color: "#94a3b8", marginTop: 6 }}>Només granges amb Fase 1 (Mares). El destí dels garrins es tria després, en crear el lot de transició.</div>
            </>
          ) : (
            <>
              <input type="text" value={granja} onChange={e => setGranja(e.target.value)} placeholder="Ex: Granja Can Puig" style={inp} />
              <div style={{ fontSize: 11, color: "#94a3b8", marginTop: 6 }}>Consell: configura les teves granges a ⚙️ Configuració i marca-hi la Fase 1 (Mares) perquè aquí només surtin les que poden desmamar.</div>
            </>
          )}
        </div>
        <div style={{ display: "flex", gap: 8, marginBottom: 18, background: "#f1f5f9", borderRadius: 12, padding: 4 }}>
          {[["truja", "Per truja"], ["rapid", "Ràpid"]].map(([k, lbl]) => (
            <button key={k} onClick={() => setMode(k)} style={{ flex: 1, padding: "9px", border: "none", borderRadius: 9, background: mode === k ? "#fff" : "transparent", color: mode === k ? fc.colorDark : "#64748b", fontSize: 13, fontWeight: mode === k ? 700 : 500, cursor: "pointer", boxShadow: mode === k ? "0 1px 3px rgba(0,0,0,0.1)" : "none" }}>{lbl}</button>
          ))}
        </div>
        {mode === "truja" && <>
        <div style={{ marginBottom: 12 }}>
          <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 10 }}>
            <label style={{ fontSize: 13, fontWeight: 600, color: "#475569" }}>Truges desmamades</label>
            <span style={{ fontSize: 12, color: "#888" }}>{truges.length} truges</span>
          </div>
          {truges.map((t, i) => (
            <div key={t.id} style={{ display: "flex", alignItems: "center", gap: 8, marginBottom: 8 }}>
              <span style={{ fontSize: 13, color: "#aaa", minWidth: 22, textAlign: "right" }}>{i + 1}.</span>
              <input type="number" inputMode="numeric" min="0" value={t.garrins} onChange={e => updTruja(t.id, e.target.value)} placeholder="Garrins" style={{ ...inp, flex: 1 }} />
              <span style={{ fontSize: 12, color: "#888", whiteSpace: "nowrap" }}>gar.</span>
              <button onClick={() => elimTruja(t.id)} style={{ border: "none", background: "transparent", color: "#ddd", fontSize: 22, cursor: "pointer", padding: "0 2px", lineHeight: 1 }}>×</button>
            </div>
          ))}
          <button onClick={afegirTruja} style={{ width: "100%", padding: "12px", border: "1.5px dashed #e2e8f0", borderRadius: 12, background: "transparent", fontSize: 14, color: "#888", cursor: "pointer", marginTop: 4 }}>+ Afegir truja</button>
        </div>
        {totalGarrins > 0 && (
          <div style={{ background: fc.bgLight, border: `1px solid ${fc.color}44`, borderRadius: 14, padding: "16px", marginBottom: 20 }}>
            <div style={{ fontSize: 11, fontWeight: 700, color: fc.colorDark, marginBottom: 10, textTransform: "uppercase", letterSpacing: "0.06em" }}>Resum actual</div>
            <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr 1fr", gap: 8, textAlign: "center" }}>
              <div><div style={{ fontSize: 11, color: "#888", marginBottom: 3 }}>Truges</div><div style={{ fontSize: 22, fontWeight: 700, color: fc.colorDark }}>{totalTruges}</div></div>
              <div><div style={{ fontSize: 11, color: "#888", marginBottom: 3 }}>Garrins</div><div style={{ fontSize: 22, fontWeight: 700, color: fc.colorDark }}>{totalGarrins}</div></div>
              <div><div style={{ fontSize: 11, color: "#888", marginBottom: 3 }}>Mitj./truja</div><div style={{ fontSize: 22, fontWeight: 700, color: fc.colorDark }}>{mittana}</div></div>
            </div>
          </div>
        )}
        <button onClick={guardar} disabled={desant} style={{ width: "100%", padding: "15px", background: fc.color, border: "none", borderRadius: 14, fontSize: 16, fontWeight: 600, color: "#fff", cursor: "pointer", opacity: desant ? 0.6 : 1, marginBottom: 10 }}>
          {desant ? "Guardant..." : "Guardar desmamada"}
        </button>
        </>}
        {mode === "rapid" && <>
        <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 10, marginBottom: 14 }}>
          <div>
            <label style={{ fontSize: 13, fontWeight: 600, color: "#475569", display: "block", marginBottom: 6 }}>Núm. truges</label>
            <input type="number" inputMode="numeric" min="0" value={qTruges} onChange={e => setQTruges(e.target.value)} placeholder="Ex: 24" style={inp} />
          </div>
          <div>
            <label style={{ fontSize: 13, fontWeight: 600, color: "#475569", display: "block", marginBottom: 6 }}>Garrins totals</label>
            <input type="number" inputMode="numeric" min="0" value={qGarrins} onChange={e => setQGarrins(e.target.value)} placeholder="Ex: 280" style={inp} />
          </div>
        </div>
        {nQG > 0 && nQT > 0 && (
          <div style={{ background: fc.bgLight, border: `1px solid ${fc.color}44`, borderRadius: 14, padding: "14px", marginBottom: 16, textAlign: "center" }}>
            <span style={{ fontSize: 13, color: fc.colorDark, fontWeight: 600 }}>{nQG} garrins · {nQT} truges · {qMitjana} garrins/truja</span>
          </div>
        )}
        <div style={{ borderTop: "1px solid #e2e8f0", paddingTop: 16, marginBottom: 4 }}>
          <div style={{ fontSize: 13, fontWeight: 700, color: FASES.transicio.colorDark, marginBottom: 4 }}>{FASES.transicio.emoji} Crear lot de Transició (opcional)</div>
          <div style={{ fontSize: 12, color: "#888", marginBottom: 12 }}>Si omples el nom i la granja, es crearà el lot enllaçat amb aquesta desmamada.</div>
          <div style={{ marginBottom: 12 }}>
            <label style={{ fontSize: 13, fontWeight: 600, color: "#475569", display: "block", marginBottom: 6 }}>Nom del lot</label>
            <input type="text" value={qNomLot} onChange={e => setQNomLot(e.target.value)} placeholder={"Ex: LT" + dataDes.slice(8,10) + dataDes.slice(5,7) + dataDes.slice(2,4) + "S"} style={inp} />
          </div>
          <div style={{ marginBottom: 12 }}>
            <label style={{ fontSize: 13, fontWeight: 600, color: "#475569", display: "block", marginBottom: 6 }}>Granja de destí (Transició)</label>
            <select value={qGranjaDesti} onChange={e => setQGranjaDesti(e.target.value)} style={inp}>
              <option value="" style={{ background: "#293548", color: "#fff" }}>— Selecciona una granja —</option>
              {grangesTransicio.map(g => <option key={g.id} value={g.id} style={{ background: "#293548", color: "#fff" }}>{g.nom}</option>)}
            </select>
          </div>
          <div style={{ marginBottom: 8 }}>
            <label style={{ fontSize: 13, fontWeight: 600, color: "#475569", display: "block", marginBottom: 6 }}>Pes (opcional)</label>
            <div style={{ display: "flex", gap: 8, marginBottom: 8 }}>
              {[["total", "Pes total (kg)"], ["garri", "Pes per garri (kg)"]].map(([k, lbl]) => (
                <button key={k} onClick={() => setQPesMode(k)} style={{ flex: 1, padding: "8px", border: "1.5px solid " + (qPesMode === k ? "#1D9E75" : "#e2e8f0"), borderRadius: 10, background: qPesMode === k ? "rgba(29,158,117,0.08)" : "#fff", color: qPesMode === k ? "#1D9E75" : "#64748b", fontSize: 12, fontWeight: qPesMode === k ? 700 : 500, cursor: "pointer" }}>{lbl}</button>
              ))}
            </div>
            <input type="number" inputMode="decimal" value={qPes} onChange={e => setQPes(e.target.value)} placeholder={qPesMode === "garri" ? "kg per garri" : "kg totals"} style={inp} />
            {qPes && nQG > 0 && <div style={{ fontSize: 12, color: "#1D9E75", marginTop: 4, fontWeight: 600 }}>{qPesMode === "garri" ? `Pes total: ${qPesTotal.toFixed(1)} kg` : `Pes mig: ${(qPesTotal / nQG).toFixed(1)} kg/garri`}</div>}
          </div>
        </div>
        <button onClick={guardarRapid} disabled={desant} style={{ width: "100%", padding: "15px", background: fc.color, border: "none", borderRadius: 14, fontSize: 16, fontWeight: 600, color: "#fff", cursor: "pointer", opacity: desant ? 0.6 : 1, marginTop: 12, marginBottom: 10 }}>
          {desant ? "Guardant..." : qVolLot ? "Guardar desmamada i crear lot" : "Guardar desmamada"}
        </button>
        </>}
        <button onClick={() => { setVista("llista"); resetNou(); }} style={{ width: "100%", padding: "13px", background: "transparent", border: "none", fontSize: 15, color: "#888", cursor: "pointer" }}>Cancel·lar</button>
      </div>
    </div>
  );

  if (vista === "detall" && seleccionat) {
    const rec = registres.find(r => r.id === seleccionat);
    if (!rec) { setVista("llista"); return null; }
    const garArr = Array.isArray(rec.garrins) ? rec.garrins : [];
    const tT = garArr.filter(g => g > 0).length;
    const tG = garArr.reduce((s, g) => s + (g || 0), 0);
    const mit = tT > 0 ? (tG / tT).toFixed(1) : "—";
    const kg = pesDesmamada(rec);
    return (<>
      <div style={{ flex: 1, overflowY: "auto", paddingBottom: 80 }}>
        <div style={{ padding: "12px 16px 8px" }}>
          <button onClick={() => { setVista("llista"); setDesantLot(false); }} style={{ border: "none", background: "transparent", fontSize: 13, color: fc.color, padding: "0 0 6px", cursor: "pointer" }}>← Desmamats</button>
          <div style={{ fontSize: 20, fontWeight: 700 }}>Desmamada</div>
          <div style={{ fontSize: 13, color: "#888" }}>{rec.granja} · {rec.data}</div>
        </div>
        <div style={{ padding: "0 16px" }}>
          <div style={{ background: fc.bgLight, border: `1px solid ${fc.color}44`, borderRadius: 14, padding: "16px", marginBottom: 16 }}>
            <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr 1fr", gap: 8, textAlign: "center" }}>
              <div><div style={{ fontSize: 11, color: "#888", marginBottom: 3 }}>Truges</div><div style={{ fontSize: 24, fontWeight: 700, color: fc.colorDark }}>{tT}</div></div>
              <div><div style={{ fontSize: 11, color: "#888", marginBottom: 3 }}>Garrins</div><div style={{ fontSize: 24, fontWeight: 700, color: fc.colorDark }}>{tG}</div></div>
              <div><div style={{ fontSize: 11, color: "#888", marginBottom: 3 }}>Mitj./truja</div><div style={{ fontSize: 24, fontWeight: 700, color: fc.colorDark }}>{mit}</div></div>
            </div>
            {kg > 0 && (
              <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr 1fr", gap: 8, textAlign: "center", marginTop: 14, paddingTop: 14, borderTop: `1px solid ${fc.color}33` }}>
                <div><div style={{ fontSize: 11, color: "#888", marginBottom: 3 }}>kg/garrí</div><div style={{ fontSize: 20, fontWeight: 700, color: fc.colorDark }}>{tG > 0 ? (kg / tG).toFixed(2) : "—"}</div></div>
                <div><div style={{ fontSize: 11, color: "#888", marginBottom: 3 }}>kg/truja</div><div style={{ fontSize: 20, fontWeight: 700, color: fc.colorDark }}>{tT > 0 ? (kg / tT).toFixed(1) : "—"}</div></div>
                <div><div style={{ fontSize: 11, color: "#888", marginBottom: 3 }}>kg totals</div><div style={{ fontSize: 20, fontWeight: 700, color: fc.colorDark }}>{Math.round(kg).toLocaleString()}</div></div>
              </div>
            )}
          </div>
          <div style={{ marginBottom: 16 }}>
            <div style={{ fontSize: 13, fontWeight: 600, color: "#475569", marginBottom: 10 }}>Detall per truja</div>
            {garArr.map((g, i) => (
              <div key={i} style={{ display: "flex", justifyContent: "space-between", alignItems: "center", padding: "10px 14px", background: "#fff", borderRadius: 10, marginBottom: 6, border: "1px solid #f0f0f0" }}>
                <span style={{ fontSize: 13, color: "#888" }}>Truja {i + 1}</span>
                <span style={{ fontSize: 14, fontWeight: 700, color: g > 0 ? fc.colorDark : "#ccc" }}>{g > 0 ? g + " garrins" : "—"}</span>
              </div>
            ))}
          </div>
          {rec.lot_id ? (
            <div style={{ background: "#ecfdf5", border: "1px solid #6ee7b7", borderRadius: 14, padding: "16px", textAlign: "center" }}>
              <div style={{ fontSize: 20, marginBottom: 6 }}>✅</div>
              <div style={{ fontSize: 14, fontWeight: 600, color: "#065f46" }}>Lot de Transició ja creat</div>
              <div style={{ fontSize: 12, color: "#6b7280", marginTop: 4 }}>Aquests garrins ja estan assignats a un lot de transició.</div>
            </div>
          ) : !desantLot ? (
            <button onClick={() => { setNomLot("LT" + rec.data.slice(8,10) + rec.data.slice(5,7) + rec.data.slice(2,4) + "S"); setGranjaDestiId(""); setPesDes(""); setDesantLot(true); }} style={{ width: "100%", padding: "15px", background: FASES.transicio.color, border: "none", borderRadius: 14, fontSize: 15, fontWeight: 600, color: "#fff", cursor: "pointer", display: "flex", alignItems: "center", justifyContent: "center", gap: 10 }}>
              <span style={{ fontSize: 20 }}>{FASES.transicio.emoji}</span> Crear lot de Transició
            </button>
          ) : (
            <div style={{ background: "#fff", border: "1.5px solid #e2e8f0", borderRadius: 14, padding: "16px" }}>
              <div style={{ fontSize: 16, fontWeight: 700, marginBottom: 14, color: FASES.transicio.colorDark }}>{FASES.transicio.emoji} Crear lot de Transició</div>
              <div style={{ background: FASES.transicio.bgLight, borderRadius: 12, padding: "12px 14px", marginBottom: 16, textAlign: "center" }}>
                <div style={{ fontSize: 12, color: "#888", marginBottom: 2 }}>Caps a assignar</div>
                <div style={{ fontSize: 28, fontWeight: 700, color: FASES.transicio.colorDark }}>{tG}</div>
                <div style={{ fontSize: 12, color: "#888" }}>garrins</div>
              </div>
              <div style={{ marginBottom: 12 }}>
                <label style={{ fontSize: 13, fontWeight: 600, color: "#475569", display: "block", marginBottom: 6 }}>Nom del lot</label>
                <input type="text" value={nomLot} onChange={e => setNomLot(e.target.value)} style={inp} />
              </div>
              <div style={{ marginBottom: 12 }}>
                <label style={{ fontSize: 13, fontWeight: 600, color: "#475569", display: "block", marginBottom: 6 }}>Granja de destí (Transició)</label>
                <select value={granjaDestiId} onChange={e => setGranjaDestiId(e.target.value)} style={{ ...inp }}>
                  <option value="" style={{ background: "#293548", color: "#fff" }}>— Selecciona una granja —</option>
                  {grangesTransicio.map(g => <option key={g.id} value={g.id} style={{ background: "#293548", color: "#fff" }}>{g.nom}</option>)}
                </select>
              </div>
              <div style={{ marginBottom: 16 }}>
                <label style={{ fontSize: 13, fontWeight: 600, color: "#475569", display: "block", marginBottom: 6 }}>Pes total entrada (kg) — opcional</label>
                <button onClick={() => setMostraPesada(true)} style={{ width: "100%", padding: "13px", border: "2px solid #1D9E75", borderRadius: 12, background: "rgba(29,158,117,0.08)", color: "#1D9E75", fontSize: 14, fontWeight: 700, cursor: "pointer", marginBottom: 8, display: "flex", alignItems: "center", justifyContent: "center", gap: 8 }}>
                  <span style={{ fontSize: 18 }}>⚖️</span> Calculadora de pesada
                </button>
                <input type="number" inputMode="decimal" value={pesDes} onChange={e => setPesDes(e.target.value)} placeholder="O escriu el pes directament (kg)" style={inp} />
                {pesDes && tG > 0 && <div style={{ fontSize: 12, color: "#1D9E75", marginTop: 4, fontWeight: 600 }}>Pes mig: {(parseFloat(pesDes) / tG).toFixed(1)} kg/garri</div>}
              </div>
              <button onClick={async () => {
                if (!nomLot || !granjaDestiId) { toast("Omple el nom i la granja", "avis"); return; }
                await onCrearLot({ desmamatsId: rec.id, nomLot, granjaDestiId, totalGarrins: tG, data: rec.data, pesKg: pesDes || "0" });
                setDesantLot(false);
                setVista("llista");
              }} style={{ width: "100%", padding: "15px", background: FASES.transicio.color, border: "none", borderRadius: 14, fontSize: 15, fontWeight: 600, color: "#fff", cursor: "pointer", marginBottom: 10 }}>
                Crear lot 🐣
              </button>
              <button onClick={() => setDesantLot(false)} style={{ width: "100%", padding: "13px", background: "transparent", border: "none", fontSize: 14, color: "#888", cursor: "pointer" }}>Enrere</button>
            </div>
          )}
        </div>
      </div>
      {mostraPesada && <CalculadoraPesada capsTotal={tG} onCancel={() => setMostraPesada(false)} onConfirm={({ pesKg }) => { setPesDes(pesKg); setMostraPesada(false); }} />}
    </>);
  }

  return (
    <div style={{ flex: 1, overflowY: "auto", paddingBottom: 80 }}>
      <div style={{ padding: "12px 16px 8px" }}>
        <div style={{ fontSize: 20, fontWeight: 700, marginBottom: 2 }}>Desmamats</div>
        <div style={{ fontSize: 13, color: "#888", marginBottom: 16 }}>Registres de garrins per truja</div>
      </div>
      <div style={{ padding: "0 12px" }}>
        {(() => {
          const META = { gartruja: { lbl: "garrins/truja", dec: 1, color: "#10b981" }, garri: { lbl: "kg/garrí", dec: 2, color: "#ec4899" }, truja: { lbl: "kg/truja", dec: 1, color: "#8b5cf6" }, total: { lbl: "kg totals", dec: 0, color: "#0891b2" } };
          const punts = [...registres].map(r => {
            const g = Array.isArray(r.garrins) ? r.garrins : [];
            const tT = g.filter(x => x > 0).length; const tG = g.reduce((s, x) => s + (x || 0), 0); const kg = pesDesmamada(r);
            return { data: r.data, gartruja: tT > 0 ? tG / tT : 0, garri: tG > 0 ? kg / tG : 0, truja: tT > 0 ? kg / tT : 0, total: kg };
          }).filter(p => p[metricaDes] > 0).sort((a, b) => (a.data || "").localeCompare(b.data || ""));
          if (punts.length < 2) return null;
          const m = META[metricaDes];
          const vals = punts.map(p => p[metricaDes]);
          const mn = Math.min(...vals), mx = Math.max(...vals), rng = (mx - mn) || 1;
          const CW = 320, CH = 150, padL = 34, padR = 10, padT = 12, padB = 22, n = punts.length;
          const tx = i => padL + i * (CW - padL - padR) / Math.max(n - 1, 1);
          const ty = v => padT + (1 - (v - mn) / rng) * (CH - padT - padB);
          const line = vals.map((v, i) => `${tx(i)},${ty(v)}`).join(" ");
          const lblInt = Math.ceil(n / 6);
          const sel = (puntSel != null && puntSel < n) ? puntSel : null;
          return (
            <div style={{ background: "#fff", borderRadius: 16, padding: "14px 12px 10px", marginBottom: 14, border: "1px solid #e2e8f0", boxShadow: "var(--shadow-sm)" }}>
              <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 10 }}>
                <div style={{ fontSize: 13, fontWeight: 800, color: "#0f172a", textTransform: "uppercase", letterSpacing: "0.04em" }}>Tendència desmamats</div>
                <div style={{ textAlign: "right" }}>
                  <div style={{ fontSize: 16, fontWeight: 800, color: m.color }}>{(sel != null ? vals[sel] : vals[vals.length - 1]).toFixed(m.dec)} <span style={{ fontSize: 11, color: "#94a3b8", fontWeight: 500 }}>{m.lbl}</span></div>
                  <div style={{ fontSize: 10, color: "#94a3b8" }}>{sel != null ? punts[sel].data : "últim"}</div>
                </div>
              </div>
              <div style={{ display: "flex", gap: 6, marginBottom: 10, flexWrap: "wrap" }}>
                {Object.entries(META).map(([k, v]) => <button key={k} onClick={() => { setMetricaDes(k); setPuntSel(null); }} style={{ flex: "1 1 45%", padding: "6px", borderRadius: 9, border: "1.5px solid " + (metricaDes === k ? v.color : "#e2e8f0"), background: metricaDes === k ? v.color + "18" : "#fff", color: metricaDes === k ? v.color : "#64748b", fontSize: 12, fontWeight: metricaDes === k ? 700 : 500, cursor: "pointer" }}>{v.lbl}</button>)}
              </div>
              <svg viewBox={`0 0 ${CW} ${CH}`} style={{ width: "100%", height: CH, display: "block" }} preserveAspectRatio="none">
                {[0, 0.5, 1].map(r => { const v = mn + rng * r; return (<g key={r}><line x1={padL} y1={ty(v)} x2={CW - padR} y2={ty(v)} stroke="#f1f5f9" strokeWidth="1" /><text x={padL - 4} y={ty(v) + 3} fontSize="8" fill="#cbd5e1" textAnchor="end">{v.toFixed(m.dec)}</text></g>); })}
                <polygon points={`${tx(0)},${ty(mn)} ${line} ${tx(n - 1)},${ty(mn)}`} fill={m.color} opacity="0.08" />
                <polyline points={line} fill="none" stroke={m.color} strokeWidth="2.5" strokeLinejoin="round" strokeLinecap="round" />
                {sel != null && <line x1={tx(sel)} y1={padT} x2={tx(sel)} y2={CH - padB} stroke={m.color} strokeWidth="1" strokeDasharray="3 3" opacity="0.5" />}
                {vals.map((v, i) => <circle key={i} cx={tx(i)} cy={ty(v)} r={sel === i ? 4.5 : 2.6} fill={sel === i ? m.color : "#fff"} stroke={m.color} strokeWidth="1.5" />)}
                {punts.map((p, i) => i % lblInt === 0 ? <text key={i} x={tx(i)} y={CH - 4} fontSize="8" fill="#94a3b8" textAnchor="middle">{(p.data || "").slice(5)}</text> : null)}
                {vals.map((v, i) => <circle key={"hit" + i} cx={tx(i)} cy={ty(v)} r="12" fill="transparent" style={{ cursor: "pointer" }} onClick={() => setPuntSel(i === sel ? null : i)} />)}
              </svg>
              <div style={{ fontSize: 9, color: "#cbd5e1", marginTop: 4, textAlign: "center" }}>Toca un punt per veure'n el valor</div>
            </div>
          );
        })()}
        {registres.length === 0 && (
          <div style={{ textAlign: "center", padding: "40px 0", color: "#aaa" }}>
            <div style={{ fontSize: 48, marginBottom: 10 }}>🍼</div>
            <div style={{ fontSize: 15 }}>Cap registre de desmamats</div>
            <div style={{ fontSize: 13, marginTop: 4 }}>Toca el botó per afegir el primer</div>
          </div>
        )}
        {registres.map(r => {
          const garArr = Array.isArray(r.garrins) ? r.garrins : [];
          const tT = garArr.filter(g => g > 0).length;
          const tG = garArr.reduce((s, g) => s + (g || 0), 0);
          const mit = tT > 0 ? (tG / tT).toFixed(1) : "—";
          const kg = pesDesmamada(r);
          return (
            <div key={r.id} onClick={() => { setSeleccionat(r.id); setDesantLot(false); setVista("detall"); }} style={{ background: "#fff", borderRadius: 16, padding: "16px", marginBottom: 10, cursor: "pointer", border: `1.5px solid ${r.lot_id ? "#6ee7b7" : "transparent"}`, boxShadow: "var(--shadow-sm)" }}>
              <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 4 }}>
                <div style={{ fontWeight: 700, fontSize: 15 }}>{r.granja}</div>
                {r.lot_id && <span style={{ fontSize: 11, background: "#ecfdf5", color: "#065f46", borderRadius: 8, padding: "2px 8px", fontWeight: 600 }}>✓ Lot creat</span>}
              </div>
              <div style={{ fontSize: 12, color: "#888", marginBottom: 8 }}>{r.data}</div>
              <div style={{ display: "flex", gap: 16, fontSize: 13, marginBottom: kg > 0 ? 8 : 0 }}>
                <span style={{ color: fc.colorDark, fontWeight: 600 }}>{tT} truges</span>
                <span style={{ color: fc.colorDark, fontWeight: 600 }}>{tG} garrins</span>
                <span style={{ color: "#888" }}>{mit}/truja</span>
              </div>
              {kg > 0 && (
                <div style={{ display: "flex", gap: 8, flexWrap: "wrap" }}>
                  <span style={{ fontSize: 12, fontWeight: 700, background: fc.bgLight, color: fc.colorDark, borderRadius: 8, padding: "3px 9px" }}>{tG > 0 ? (kg / tG).toFixed(2) : "—"} kg/garrí</span>
                  <span style={{ fontSize: 12, fontWeight: 700, background: fc.bgLight, color: fc.colorDark, borderRadius: 8, padding: "3px 9px" }}>{tT > 0 ? (kg / tT).toFixed(1) : "—"} kg/truja</span>
                  <span style={{ fontSize: 12, fontWeight: 700, background: fc.bgLight, color: fc.colorDark, borderRadius: 8, padding: "3px 9px" }}>{Math.round(kg).toLocaleString()} kg totals</span>
                </div>
              )}
            </div>
          );
        })}
        <button onClick={() => { resetNou(); setVista("nou"); }} style={{ width: "100%", padding: "14px", background: "#fff", border: `1.5px dashed ${fc.color}`, borderRadius: 14, fontSize: 15, fontWeight: 600, color: fc.colorDark, cursor: "pointer" }}>
          + Nova desmamada
        </button>
      </div>
    </div>
  );
}

// ── Barrera d'errors: evita la pantalla en blanc i mostra què ha fallat ──────
class ErrorBoundary extends Component {
  constructor(props) { super(props); this.state = { err: null }; }
  static getDerivedStateFromError(err) { return { err }; }
  componentDidCatch(err, info) { console.error("Error de l'app:", err, info); }
  render() {
    if (this.state.err) {
      return (
        <div style={{ padding: 20, fontFamily: "sans-serif", maxWidth: 480, margin: "0 auto" }}>
          <div style={{ fontSize: 40, marginBottom: 8 }}>⚠️</div>
          <h3 style={{ margin: "0 0 8px" }}>S'ha produït un error</h3>
          <div style={{ fontSize: 13, color: "#555", marginBottom: 12 }}>Fes una captura d'aquest missatge i envia-la:</div>
          <pre style={{ whiteSpace: "pre-wrap", wordBreak: "break-word", fontSize: 11, color: "#b00020", background: "#fff1f1", border: "1px solid #f7c1c1", borderRadius: 10, padding: 12 }}>{String((this.state.err && this.state.err.stack) || this.state.err)}</pre>
          <button onClick={() => location.reload()} style={{ marginTop: 12, width: "100%", padding: 14, background: "#0891b2", color: "#fff", border: "none", borderRadius: 12, fontSize: 15, fontWeight: 700, cursor: "pointer" }}>Recarregar</button>
        </div>
      );
    }
    return this.props.children;
  }
}

// ── App ────────────────────────────────────────────────────────────────────
export default function App() {
  const [logat, setLogat] = useState(null); // null=comprovant, false=no logat, true=logat
  useEffect(() => {
    supabase.auth.getSession().then(({ data: { session } }) => setLogat(!!session));
    const { data: { subscription } } = supabase.auth.onAuthStateChange((_e, session) => setLogat(!!session));
    return () => subscription.unsubscribe();
  }, []);
  if (logat === null) return (
    <div style={{ height: "100vh", display: "flex", alignItems: "center", justifyContent: "center", background: "linear-gradient(135deg, #0f172a 0%, #1e3a5f 100%)" }}>
      <div style={{ fontSize: 40 }}>🐷</div>
    </div>
  );
  if (!logat) return <PantallaLogin />;
  return <ErrorBoundary><AppInterna /></ErrorBoundary>;
}

function ModalEliminar({ item, onConfirm, onCancel }) {
  const [pwd, setPwd] = useState("");
  const [error, setError] = useState(false);
  const [carregant, setCarregant] = useState(false);
  const tipusLabel = item.tipus === "granja" ? "granja" : "lot";

  const confirmar = async () => {
    setCarregant(true);
    const { data: { session } } = await supabase.auth.getSession();
    if (!session) { setError(true); setCarregant(false); setTimeout(() => setError(false), 2000); return; }
    const { error: err } = await supabase.auth.signInWithPassword({ email: session.user.email, password: pwd });
    setCarregant(false);
    if (!err) { onConfirm(); }
    else { setError(true); setTimeout(() => setError(false), 2000); }
  };

  return (
    <div style={{ position: "fixed", inset: 0, zIndex: 250, display: "flex", flexDirection: "column", justifyContent: "flex-end", background: "rgba(0,0,0,0.7)" }}>
      <div style={{ background: "#1e293b", borderRadius: "20px 20px 0 0", padding: "24px 16px 32px" }}>
        <div style={{ width: 40, height: 4, background: "rgba(255,255,255,0.3)", borderRadius: 2, margin: "0 auto 20px" }} />
        <div style={{ fontSize: 22, marginBottom: 6, textAlign: "center" }}>🗑️</div>
        <div style={{ fontSize: 18, fontWeight: 700, marginBottom: 6, color: "#fff", textAlign: "center" }}>Eliminar {tipusLabel}</div>
        <div style={{ fontSize: 14, color: "rgba(255,255,255,0.5)", marginBottom: 4, textAlign: "center" }}>«{item.nom}»</div>
        <div style={{ fontSize: 13, color: "#E24B4A", marginBottom: 20, textAlign: "center" }}>Aquesta acció és permanent i no es pot desfer.</div>
        <div style={{ marginBottom: 20 }}>
          <label style={{ fontSize: 13, color: "rgba(255,255,255,0.6)", display: "block", marginBottom: 6 }}>Confirma la teva contrasenya</label>
          <input type="password" value={pwd} onChange={e => setPwd(e.target.value)} onKeyDown={e => e.key === "Enter" && confirmar()} placeholder="Contrasenya" autoComplete="current-password" style={{ width: "100%", padding: "13px 12px", border: "1.5px solid " + (error ? "#E24B4A" : "#444"), borderRadius: 12, fontSize: 15, background: "var(--modal-surface)", color: "#fff", boxSizing: "border-box" }} />
        </div>
        {error && <div style={{ background: "#FCEBEB", borderRadius: 10, padding: "10px", fontSize: 13, color: "#A32D2D", marginBottom: 14, textAlign: "center" }}>Contrasenya incorrecta</div>}
        <button onClick={confirmar} disabled={carregant} style={{ width: "100%", padding: "15px", background: carregant ? "#f87171" : "#E24B4A", border: "none", borderRadius: 14, fontSize: 16, fontWeight: 600, color: "#fff", cursor: carregant ? "default" : "pointer", marginBottom: 10 }}>{carregant ? "Verificant…" : "Eliminar definitivament"}</button>
        <button onClick={onCancel} style={{ width: "100%", padding: "14px", background: "transparent", border: "none", fontSize: 15, color: "rgba(255,255,255,0.5)", cursor: "pointer" }}>Cancel·lar</button>
      </div>
    </div>
  );
}

// ── SIP Consultors ─────────────────────────────────────────────────────────
function PantallaSIP({ data, toast }) {
  const MESOS = ['Gener','Febrer','Març','Abril','Maig','Juny','Juliol','Agost','Setembre','Octubre','Novembre','Desembre'];
  const now = new Date(TODAY);
  const [mes, setMes] = useState(now.getMonth() === 0 ? 12 : now.getMonth());
  const [any, setAny] = useState(now.getMonth() === 0 ? now.getFullYear() - 1 : now.getFullYear());
  const [obertes, setObertes] = useState({});
  const toggleFila = id => setObertes(o => ({ ...o, [id]: !o[id] }));
  const [granjaSIP, setGranjaSIP] = useState("totes");
  const grupGranja = nom => { const parts = String(nom || "").trim().split(/\s+/).filter(p => !/^gr\.?$/i.test(p)); return (parts[0] || nom || "").trim() || nom; };
  const gOk = g => granjaSIP === "totes" || grupGranja(g.nom) === granjaSIP;
  // Llista oficial d'explotacions + qualsevol grup deduït de dades existents (perquè res quedi ocult)
  const grupsGranjaSIP = [...new Set([
    ...(data.explotacions || []).map(e => e.nom),
    ...["mares", "transicio", "preengreix", "engreix"].flatMap(f => (data[f] || []).map(g => grupGranja(g.nom))),
  ])].sort();

  const pad = n => String(n).padStart(2, '0');
  const storageKey = `sip_${any}_${pad(mes)}`;
  const [manual, setManual] = useState(() => { try { return JSON.parse(localStorage.getItem(storageKey) || '{}'); } catch { return {}; } });
  useEffect(() => { try { setManual(JSON.parse(localStorage.getItem(storageKey) || '{}')); } catch { setManual({}); } }, [storageKey]);
  const setM = (key, val) => setManual(m => ({ ...m, [key]: val }));

  // Límits del mes
  const start = `${any}-${pad(mes)}-01`;
  const nextM = mes === 12 ? `${any + 1}-01-01` : `${any}-${pad(mes + 1)}-01`;
  const during = items => (items || []).filter(x => x.data >= start && x.data < nextM);
  const capsAt = (lot, cutoff) => {
    const e = lot.entrades.filter(x => x.data < cutoff).reduce((s, x) => s + x.caps, 0);
    const s = lot.sortides.filter(x => x.data < cutoff).reduce((s, x) => s + x.caps, 0);
    const b = lot.baixes.filter(x => x.data < cutoff).reduce((s, x) => s + x.caps, 0);
    return Math.max(0, e - s - b);
  };
  const granjesF = f => (data[f] || []).filter(gOk);
  const lotsOf = f => granjesF(f).flatMap(g => g.lots);
  const calc = lots => ({
    inici: lots.reduce((s, l) => s + capsAt(l, start), 0),
    final: lots.reduce((s, l) => s + capsAt(l, nextM), 0),
    entCaps: lots.reduce((s, l) => s + during(l.entrades).reduce((ss, e) => ss + e.caps, 0), 0),
    entKg:   lots.reduce((s, l) => s + during(l.entrades).reduce((ss, e) => ss + (e.pesKg || 0), 0), 0),
    sorCaps: lots.reduce((s, l) => s + during(l.sortides).reduce((ss, x) => ss + x.caps, 0), 0),
    sorKg:   lots.reduce((s, l) => s + during(l.sortides).reduce((ss, x) => ss + (x.pesKg || 0), 0), 0),
    baixes:  lots.reduce((s, l) => s + during(l.baixes).reduce((ss, b) => ss + b.caps, 0), 0),
  });

  // Cada fase és un bloc tancat: NOMÉS es compten els moviments que creuen la frontera de la fase.
  // Els moviments interns (transició→transició, o pre-engreix↔engreix) NO es tornen a comptar.
  const ambGranja = f => granjesF(f).flatMap(g => g.lots.map(l => ({ ...l, _granja: g.nom })));
  const trLots = ambGranja('transicio');
  const peAll = [...ambGranja('preengreix'), ...ambGranja('engreix')];
  const trLotNoms = new Set(trLots.map(l => l.nom));
  const f3LotNoms = new Set(peAll.map(l => l.nom));
  const origenLot = e => (String(e.origen || '').split(' / ')[1] || '').trim();
  // Entrada que ve de fora de la fase (origen NO és un lot de la mateixa fase)
  const trEntExtern = e => !trLotNoms.has(origenLot(e));
  const f3EntExtern = e => !f3LotNoms.has(origenLot(e));
  // Sortida que va fora de la fase (destí NO és un lot de la mateixa fase)
  const trSorExtern = s => !(s.tipusDesti === 'nouTransicio' || (s.tipusDesti === 'lot' && /\[Transici/i.test(s.desti || '')));
  const f3SorExtern = s => !(s.tipusDesti === 'nouPreengreix' || s.tipusDesti === 'nouEngreix' || (s.tipusDesti === 'lot' && /\[(Pre-engreix|Engreix)\]/i.test(s.desti || '')));
  const blocFlux = (lots, entOk, sorOk) => {
    const ent = [], sor = [], bai = [], iniciL = [], finalL = [];
    lots.forEach(l => {
      const ref = (l._granja ? l._granja + " / " : "") + l.nom;
      during(l.entrades).filter(entOk).forEach(e => ent.push({ ref, data: e.data, caps: e.caps, kg: e.pesKg || 0, nota: e.origen || "" }));
      during(l.sortides).filter(sorOk).forEach(x => sor.push({ ref, data: x.data, caps: x.caps, kg: x.pesKg || 0, nota: x.desti || "" }));
      during(l.baixes).forEach(b => bai.push({ ref, data: b.data, caps: b.caps, kg: b.pesKg || 0, nota: b.causa || "" }));
      const ci = capsAt(l, start); if (ci) iniciL.push({ ref, caps: ci, kg: 0, nota: "" });
      const cf = capsAt(l, nextM); if (cf) finalL.push({ ref, caps: cf, kg: 0, nota: "" });
    });
    const sc = arr => arr.reduce((a, x) => a + x.caps, 0);
    const sk = arr => arr.reduce((a, x) => a + (x.kg || 0), 0);
    return {
      inici: sc(iniciL), final: sc(finalL), entCaps: sc(ent), entKg: sk(ent), sorCaps: sc(sor), sorKg: sk(sor), baixes: sc(bai),
      det: { inici: iniciL, final: finalL, ent, sor, bai },
    };
  };
  const tr = blocFlux(trLots, trEntExtern, trSorExtern);
  const pe = blocFlux(peAll, f3EntExtern, f3SorExtern);
  const maresLots = lotsOf('mares');
  const mr = calc(maresLots);
  const desmamatsMes = (data.desmamats || []).filter(d => d.data >= start && d.data < nextM && (granjaSIP === "totes" || grupGranja(d.granja) === granjaSIP));
  const garDes = desmamatsMes.reduce((s, d) => s + (Array.isArray(d.garrins) ? d.garrins : []).reduce((ss, g) => ss + (g || 0), 0), 0);
  const deslletaments = desmamatsMes.reduce((s, d) => s + (Array.isArray(d.garrins) ? d.garrins : []).filter(g => g > 0).length, 0);
  // Pes dels garrins desmamats: es lliga a la desmamada pel seu lot enllaçat (no a la granja destí),
  // perquè el pes segueixi la granja on s'ha desmamat, igual que el nombre de garrins.
  const totsTrLots = (data.transicio || []).flatMap(g => g.lots);
  const pesLotDesmamat = lotId => { const l = totsTrLots.find(x => x.id === lotId); return l ? l.entrades.filter(e => e.origen === "Desmamats").reduce((s, e) => s + (e.pesKg || 0), 0) : 0; };
  const desPesKg = desmamatsMes.reduce((s, d) => s + (d.lot_id ? pesLotDesmamat(d.lot_id) : 0), 0);
  const desDetall = desmamatsMes.map(d => { const g = Array.isArray(d.garrins) ? d.garrins : []; const caps = g.reduce((s, x) => s + (x || 0), 0); const kg = d.lot_id ? pesLotDesmamat(d.lot_id) : 0; return { ref: d.granja || "Desmamada", data: d.data, caps, kg, nota: g.filter(x => x > 0).length + " truges" }; }).filter(x => x.caps > 0);
  const mrEscorxCaps = maresLots.reduce((s, l) => s + during(l.sortides).filter(x => x.tipusDesti === 'escorxador').reduce((ss, x) => ss + x.caps, 0), 0);
  const mrEscorxKg   = maresLots.reduce((s, l) => s + during(l.sortides).filter(x => x.tipusDesti === 'escorxador').reduce((ss, x) => ss + (x.pesKg || 0), 0), 0);
  // Cens Mares: separem Productives vs Reposició vs No productives per nom de lot
  const isReposicio   = l => /reposici/i.test(l.nom);
  const isNoProductiv = l => /no.?product/i.test(l.nom);
  const isProductiva  = l => !isReposicio(l) && !isNoProductiv(l);
  // Futures: només lots de reposició; distingim compra externa vs autorep per l'origen de l'entrada
  // Autorep = l'entrada prové d'una sortida d'un lot propi d'engreix/preengreix (origen = "Granja / Lot")
  const reposicioLots = maresLots.filter(isReposicio);
  const propiGranjaNames = new Set([...granjesF('engreix'), ...granjesF('preengreix')].map(g => g.nom));
  const propiLotNoms     = new Set([...lotsOf('engreix'), ...lotsOf('preengreix')].map(l => l.nom));
  const esAutoRep = e => {
    if (!e.origen) return false;
    const parts = String(e.origen).split(' / ');
    return propiGranjaNames.has((parts[0] || '').trim()) || propiLotNoms.has((parts[1] || '').trim());
  };
  const futAutorepCaps = reposicioLots.reduce((s, l) => s + during(l.entrades).filter(esAutoRep).reduce((ss, e) => ss + e.caps, 0), 0);
  const futCompCaps    = reposicioLots.reduce((s, l) => s + during(l.entrades).filter(e => !esAutoRep(e)).reduce((ss, e) => ss + e.caps, 0), 0);
  const capsAtEnd = l => capsAt(l, nextM);
  const mrFinalPresents    = maresLots.reduce((s, l) => s + capsAtEnd(l), 0);
  const mrFinalProductives = maresLots.filter(isProductiva).reduce((s, l) => s + capsAtEnd(l), 0);
  const mrIniciPresents    = maresLots.reduce((s, l) => s + capsAt(l, start), 0);

  const guardar = () => { localStorage.setItem(storageKey, JSON.stringify(manual)); toast("Dades guardades ✓"); };

  const exportarCSV = () => {
    const m = manual; const f = v => (v != null && v !== '') ? String(v) : '';
    const r = (lbl, q, p) => `"${lbl}","${f(q)}","${f(p)}"`;
    const n0 = v => (v && v > 0) ? Math.round(v) : '';
    const lines = [
      `"INFORME SIP — ${MESOS[mes-1]} ${any}"`,
      `"","Quantitat","Pes Total (kg)"`,
      '"MARES"',
      r('Garrins desmamats', n0(garDes), n0(desPesKg)),
      r('Garrins nascuts vius', f(m.garNasc),''),
      r('Parts', f(m.parts),''),
      r('Deslletaments (truges destetades)', n0(deslletaments),''),
      r('Cens FINAL MES (Productives)', n0(mrFinalProductives),''),
      r('Cens INI MES (Presents)', n0(mrIniciPresents),''),
      r('Futures — compra (granja externa)', n0(futCompCaps),''),
      r('Futures — autorep (engreix propi)', n0(futAutorepCaps),''),
      r('Mares → escorxador (venda)', n0(mrEscorxCaps), n0(mrEscorxKg)),
      r('Pinso Lactants','',f(m.pinsoLactKg)),
      r('Pinso Gestants','',f(m.pinsoGestKg)),
      r('Dosis / Cubricions', f(m.dosis),''),
      r('Verros', f(m.verros),''),
      r('Pinso Garrins paridera','',f(m.pinsoPariKg)),
      '"TRANSICIÓ"',
      r('Existències inici de mes', n0(tr.inici),''),
      r('Animals entrats durant el mes', n0(tr.entCaps), n0(tr.entKg)),
      r('Animals sortits durant el mes', n0(tr.sorCaps), n0(tr.sorKg)),
      r('Existències finals de mes', n0(tr.final),''),
      r('Baixes durant el mes', n0(tr.baixes),''),
      '"PREENGREIX + ENGREIX"',
      r('Existències inici de mes', n0(pe.inici),''),
      r('Animals entrats durant el mes', n0(pe.entCaps), n0(pe.entKg)),
      r('Animals sortits durant el mes', n0(pe.sorCaps), n0(pe.sorKg)),
      r('Existències finals de mes', n0(pe.final),''),
      r('Baixes durant el mes', n0(pe.baixes),''),
    ];
    const blob = new Blob(['﻿' + lines.join('\n')], { type: 'text/csv;charset=utf-8;' });
    const url = URL.createObjectURL(blob); const a = document.createElement('a');
    a.href = url; a.download = `SIP_${any}_${pad(mes)}.csv`; a.click(); URL.revokeObjectURL(url);
    toast('Informe SIP exportat ✓');
  };

  // Helpers de render
  const autoC = { padding: '9px 5px 9px 0', fontSize: 13, color: '#0c4a6e', fontWeight: 700, textAlign: 'right' };
  const autoVal = v => (v && v > 0) ? Math.round(v).toLocaleString() : <span style={{ color: '#cbd5e1' }}>—</span>;
  const inpStyle = { width: '100%', border: 'none', background: 'transparent', fontSize: 13, textAlign: 'right', color: '#1e293b', padding: '2px 0', outline: 'none', fontFamily: 'inherit' };
  const Inp = ({ k, ph }) => <input type="number" inputMode="decimal" value={manual[k] || ''} onChange={e => setM(k, e.target.value)} placeholder={ph || '0'} style={inpStyle} />;
  const tdA = (v, extra={}) => <td style={{ ...autoC, ...extra }}>{autoVal(v)}</td>;
  // Valor amb 2 decimals (per a pes mig)
  const autoVal2 = v => (v && v > 0) ? Number(v).toLocaleString(undefined, { minimumFractionDigits: 2, maximumFractionDigits: 2 }) : <span style={{ color: '#cbd5e1' }}>—</span>;
  const tdA2 = (v, extra={}) => <td style={{ ...autoC, ...extra }}>{autoVal2(v)}</td>;
  const tdM = (k, ph) => <td style={{ padding: '5px 6px 5px 0', textAlign: 'right' }}><Inp k={k} ph={ph} /></td>;
  const tdEmpty = () => <td style={{ padding: '8px 6px', textAlign: 'right', color: '#e2e8f0', fontSize: 11 }}>—</td>;
  const labelTd = (txt, auto) => <td style={{ padding: '9px 10px', fontSize: 12, color: auto ? '#0c4a6e' : '#374151', display: 'flex', alignItems: 'center', gap: 5 }}>
    {auto && <span style={{ width: 6, height: 6, borderRadius: '50%', background: '#0891b2', flexShrink: 0, display: 'inline-block' }} />}
    {txt}
  </td>;

  const pesMig = (kg, caps) => (kg > 0 && caps > 0) ? parseFloat((kg / caps).toFixed(2)) : null;
  const SecHead = ({ t }) => (
    <tr style={{ background: '#0891b2' }}>
      <td colSpan={4} style={{ padding: '8px 12px', fontWeight: 800, fontSize: 13, color: '#fff', letterSpacing: '0.04em' }}>{t}</td>
    </tr>
  );
  const ColHead = () => (
    <tr style={{ background: '#e0f2fe', borderBottom: '2px solid #bae6fd' }}>
      {['CONCEPTE', 'QUANT.', 'PES (kg)', 'PES MIG'].map((h, i) => (
        <td key={h} style={{ padding: '7px 5px 7px ' + (i===0?'10px':'0'), fontSize: 10, fontWeight: 700, color: '#0369a1', textAlign: i===0?'left':'right', width: i===0?'52%':'16%' }}>{h}</td>
      ))}
    </tr>
  );
  const rowBorder = { borderBottom: '1px solid #f1f5f9' };
  // Sub-fila amb el desglossament (d'on surten els valors)
  const DetallSub = ({ det }) => (
    <tr>
      <td colSpan={4} style={{ padding: 0, background: '#f8fafc' }}>
        <div style={{ padding: '4px 12px 8px' }}>
          {(!det || det.length === 0)
            ? <div style={{ fontSize: 11, color: '#94a3b8', padding: '4px 0' }}>Sense moviments aquest mes.</div>
            : [...det].sort((a, b) => (b.data || '').localeCompare(a.data || '')).map((d, i) => (
              <div key={i} style={{ display: 'flex', justifyContent: 'space-between', gap: 10, fontSize: 11, color: '#475569', padding: '4px 0', borderBottom: '1px solid #eef2f7' }}>
                <span style={{ flex: 1, minWidth: 0 }}>
                  <span style={{ fontWeight: 600, color: '#0f172a' }}>{d.ref}</span>
                  {d.data && <span style={{ color: '#94a3b8' }}> · {d.data}</span>}
                  {d.nota && <span style={{ color: '#94a3b8' }}> · {d.nota}</span>}
                </span>
                <span style={{ whiteSpace: 'nowrap', fontWeight: 700, color: '#0c4a6e' }}>{d.caps.toLocaleString()} caps{d.kg ? ' · ' + Math.round(d.kg).toLocaleString() + ' kg' : ''}{d.kg && d.caps ? <span style={{ color: '#0891b2' }}> · {(d.kg / d.caps).toFixed(2)} kg/cap</span> : ''}</span>
              </div>
            ))}
        </div>
      </td>
    </tr>
  );
  // Fila automàtica, expansible si es passa un id + detall
  const AutoRow = ({ label, q, p, pm, id, detall }) => {
    const exp = !!(id && detall);
    const open = exp && obertes[id];
    return (<>
      <tr onClick={exp ? () => toggleFila(id) : undefined} style={{ ...rowBorder, background: open ? 'rgba(8,145,178,0.10)' : 'rgba(8,145,178,0.04)', cursor: exp ? 'pointer' : 'default' }}>
        <td style={{ padding: '9px 10px', fontSize: 12, color: '#0c4a6e', display: 'flex', alignItems: 'center', gap: 5 }}>
          <span style={{ width: 6, height: 6, borderRadius: '50%', background: '#0891b2', flexShrink: 0, display: 'inline-block' }} />
          {label}
          {exp && <span style={{ marginLeft: 3, fontSize: 9, color: '#0891b2' }}>{open ? '▾' : '▸'}</span>}
        </td>
        {tdA(q)}{p != null ? tdA(p) : tdEmpty()}{pm != null ? tdA2(pm) : tdEmpty()}
      </tr>
      {open && <DetallSub det={detall} />}
    </>);
  };
  const MixedRow = AutoRow;
  const ManualRow = ({ label, qk, pk }) => (
    <tr style={{ ...rowBorder, background: '#fffdf0' }}>
      {labelTd(label, false)}
      <td style={{ padding: '5px 4px 5px 0', textAlign: 'right' }}>{qk ? <Inp k={qk} /> : <span style={{ color: '#e2e8f0', fontSize: 11 }}>—</span>}</td>
      <td style={{ padding: '5px 4px 5px 0', textAlign: 'right' }}>{pk ? <Inp k={pk} ph="kg" /> : <span style={{ color: '#e2e8f0', fontSize: 11 }}>—</span>}</td>
      {tdEmpty()}
    </tr>
  );

  return (
    <div style={{ flex: 1, overflowY: 'auto', paddingBottom: 80, background: '#f8fafc' }}>
      <div style={{ background: '#0891b2', padding: '14px 16px 12px' }}>
        <div style={{ fontSize: 18, fontWeight: 800, color: '#fff' }}>SIP Consultors</div>
        <div style={{ fontSize: 12, color: 'rgba(255,255,255,0.8)', marginTop: 2 }}>Informe mensual de dades productives</div>
      </div>

      {/* Selector de mes */}
      <div style={{ padding: '10px 12px', background: '#fff', borderBottom: '1px solid #e2e8f0', display: 'flex', gap: 8 }}>
        <select value={mes} onChange={e => setMes(Number(e.target.value))} style={{ flex: 1, padding: '8px 10px', borderRadius: 10, border: '1.5px solid #e2e8f0', fontSize: 14, background: '#f8fafc' }}>
          {MESOS.map((m, i) => <option key={i+1} value={i+1}>{m}</option>)}
        </select>
        <select value={any} onChange={e => setAny(Number(e.target.value))} style={{ width: 88, padding: '8px 10px', borderRadius: 10, border: '1.5px solid #e2e8f0', fontSize: 14, background: '#f8fafc' }}>
          {[2024, 2025, 2026, 2027].map(y => <option key={y} value={y}>{y}</option>)}
        </select>
      </div>

      {/* Selector de granja */}
      {grupsGranjaSIP.length > 1 && (
        <div style={{ padding: '8px 12px', background: '#fff', borderBottom: '1px solid #e2e8f0', display: 'flex', gap: 6, flexWrap: 'wrap', alignItems: 'center' }}>
          <span style={{ fontSize: 11, color: '#64748b', fontWeight: 600, marginRight: 2 }}>Granja:</span>
          {['totes', ...grupsGranjaSIP].map(gr => {
            const actiu = granjaSIP === gr;
            return <button key={gr} onClick={() => setGranjaSIP(gr)} style={{ fontSize: 12, fontWeight: actiu ? 700 : 500, color: actiu ? '#fff' : '#0369a1', background: actiu ? '#0891b2' : '#e0f2fe', border: 'none', borderRadius: 16, padding: '5px 13px', cursor: 'pointer' }}>{gr === 'totes' ? 'Totes' : gr}</button>;
          })}
        </div>
      )}

      {/* Llegenda */}
      <div style={{ display: 'flex', gap: 14, padding: '8px 14px', fontSize: 10, color: '#64748b', background: '#fff', borderBottom: '1px solid #f1f5f9' }}>
        <span style={{ display: 'flex', alignItems: 'center', gap: 5 }}><span style={{ width: 8, height: 8, borderRadius: '50%', background: '#0891b2', display: 'inline-block' }} /> Calculat automàticament</span>
        <span style={{ display: 'flex', alignItems: 'center', gap: 5 }}><span style={{ width: 8, height: 8, background: '#fef9c3', border: '1px solid #ca8a04', borderRadius: 2, display: 'inline-block' }} /> Entrada manual</span>
        <span style={{ display: 'flex', alignItems: 'center', gap: 5 }}><span style={{ fontSize: 9, fontWeight: 700, color: '#0891b2' }}>PM</span> = kg/cap</span>
      </div>

      {/* Taula */}
      <div style={{ margin: '12px 10px 0', borderRadius: 14, overflow: 'hidden', border: '1px solid #e2e8f0', boxShadow: '0 1px 4px rgba(0,0,0,0.04)' }}>
        <table style={{ width: '100%', borderCollapse: 'collapse' }}>
          <tbody>
            <SecHead t="MARES" />
            <ColHead />
            <AutoRow  label="Garrins desmamats" q={garDes} p={desPesKg || null} pm={pesMig(desPesKg, garDes)} id="mr-des" detall={desDetall} />
            <ManualRow label="Garrins nascuts vius" qk="garNasc" />
            <ManualRow label="Parts" qk="parts" />
            <AutoRow   label="Deslletaments (truges destetades)" q={deslletaments} />
            <AutoRow  label="Cens final de mes (Productives)" q={mrFinalProductives} />
            <AutoRow  label="Cens inici de mes (Presents)" q={mrIniciPresents} />
            <AutoRow   label="Futures — compra (granja externa)" q={futCompCaps} />
            <AutoRow   label="Futures — autorep (engreix propi)" q={futAutorepCaps} />
            <MixedRow  label="Mares → escorxador (venda)" q={mrEscorxCaps} p={mrEscorxKg} pm={pesMig(mrEscorxKg, mrEscorxCaps)} />
            <AutoRow   label="Cens final de mes (Presents)" q={mrFinalPresents} />
            <ManualRow label="Pinso Lactants" pk="pinsoLactKg" />
            <ManualRow label="Pinso Gestants" pk="pinsoGestKg" />
            <ManualRow label="Dosis / Cubricions" qk="dosis" />
            <ManualRow label="Verros" qk="verros" />
            <ManualRow label="Pinso Garrins paridera" pk="pinsoPariKg" />

            <SecHead t="TRANSICIÓ" />
            <ColHead />
            <AutoRow  label="Existències inici de mes" q={tr.inici} id="tr-ini" detall={tr.det.inici} />
            <AutoRow  label="Animals entrats durant el mes" q={tr.entCaps} p={tr.entKg} pm={pesMig(tr.entKg, tr.entCaps)} id="tr-ent" detall={tr.det.ent} />
            <AutoRow  label="Animals sortits durant el mes" q={tr.sorCaps} p={tr.sorKg} pm={pesMig(tr.sorKg, tr.sorCaps)} id="tr-sor" detall={tr.det.sor} />
            <AutoRow  label="Existències finals de mes" q={tr.final} id="tr-fin" detall={tr.det.final} />
            <AutoRow  label="Baixes durant el mes" q={tr.baixes} id="tr-bai" detall={tr.det.bai} />

            <SecHead t="PRE-ENGREIX + ENGREIX" />
            <ColHead />
            <AutoRow  label="Existències inici de mes" q={pe.inici} id="pe-ini" detall={pe.det.inici} />
            <AutoRow  label="Animals entrats durant el mes" q={pe.entCaps} p={pe.entKg} pm={pesMig(pe.entKg, pe.entCaps)} id="pe-ent" detall={pe.det.ent} />
            <AutoRow  label="Animals sortits durant el mes" q={pe.sorCaps} p={pe.sorKg} pm={pesMig(pe.sorKg, pe.sorCaps)} id="pe-sor" detall={pe.det.sor} />
            <AutoRow  label="Existències finals de mes" q={pe.final} id="pe-fin" detall={pe.det.final} />
            <AutoRow  label="Baixes durant el mes" q={pe.baixes} id="pe-bai" detall={pe.det.bai} />
          </tbody>
        </table>
      </div>

      {/* Botons */}
      <div style={{ padding: '14px 10px 16px', display: 'flex', gap: 10 }}>
        <button onClick={guardar} style={{ flex: 1, padding: '14px', background: '#0891b2', border: 'none', borderRadius: 14, fontSize: 15, fontWeight: 700, color: '#fff', cursor: 'pointer' }}>💾 Guardar</button>
        <button onClick={exportarCSV} style={{ flex: 1, padding: '14px', background: '#1D9E75', border: 'none', borderRadius: 14, fontSize: 15, fontWeight: 700, color: '#fff', cursor: 'pointer' }}>📊 Exportar CSV</button>
      </div>
    </div>
  );
}

// ── Dashboard ──────────────────────────────────────────────────────────────
const ESCALES_GRAF = [
  { key: "1s",  label: "1 setm.",  N: 1,  tipus: "s" },
  { key: "2s",  label: "2 setm.",  N: 2,  tipus: "s" },
  { key: "3s",  label: "3 setm.",  N: 3,  tipus: "s" },
  { key: "4s",  label: "4 setm.",  N: 4,  tipus: "s" },
  { key: "8s",  label: "8 setm.",  N: 8,  tipus: "s" },
  { key: "12s", label: "12 setm.", N: 12, tipus: "s" },
  { key: "6m",  label: "6 mesos",  N: 6,  tipus: "m" },
  { key: "12m", label: "12 mesos", N: 12, tipus: "m" },
];
const MESOS_CURT = ["Gen","Feb","Mar","Abr","Mai","Jun","Jul","Ago","Set","Oct","Nov","Des"];
function isoWeek(date) {
  const d = new Date(date); d.setHours(0,0,0,0);
  d.setDate(d.getDate() + 3 - (d.getDay() + 6) % 7);
  const w1 = new Date(d.getFullYear(), 0, 4);
  return 1 + Math.round(((d - w1) / 86400000 - 3 + (w1.getDay() + 6) % 7) / 7);
}

function PantallaDashboard({ data, totesAlertes, dismissed, onLotClick }) {
  const fasesOrdre = ["transicio", "preengreix", "engreix", "mares"];
  const [escala, setEscala] = useState("1s");
  const [fasesVis, setFasesVis] = useState({ transicio: true, preengreix: true, engreix: true, mares: true });
  const [tempVis, setTempVis] = useState(true);
  const [tempByDay, setTempByDay] = useState({}); // { 'YYYY-MM-DD': { mean, min, max } }
  const [granjaVis, setGranjaVis] = useState("totes");
  const [bucketSel, setBucketSel] = useState(null);
  const [faseDetall, setFaseDetall] = useState(null); // fase desplegada dins el detall d'un bucket
  const [existFase, setExistFase] = useState(null); // fase desplegada a la taula d'existències
  const [existGranja, setExistGranja] = useState(null); // granja desplegada dins una fase
  const GEO_LAT = 41.765, GEO_LON = 1.519; // La Molsosa (Solsonès)

  // Agrupa granges pel propietari (primer mot del nom, ignorant "Gr")
  const grupGranja = nom => {
    const parts = String(nom || "").trim().split(/\s+/).filter(p => !/^gr\.?$/i.test(p));
    return (parts[0] || nom || "").trim() || nom;
  };
  // Llista oficial d'explotacions + qualsevol grup deduït de dades existents (perquè res quedi ocult)
  const grupsGranja = [...new Set([
    ...(data.explotacions || []).map(e => e.nom),
    ...fasesOrdre.flatMap(f => (data[f] || []).map(g => grupGranja(g.nom))),
  ])].sort();
  const granjaOk = g => granjaVis === "totes" || grupGranja(g.nom) === granjaVis;

  // Calculs per fase
  const statsPerFase = fasesOrdre.map(f => {
    const lots = (data[f] || []).flatMap(g => g.lots);
    const oberts = lots.filter(l => l.estat === "obert");
    const caps = oberts.reduce((s, l) => s + calcStats(l).cap, 0);
    const tCE = oberts.reduce((s, l) => s + calcStats(l).tCE, 0);
    const tB  = oberts.reduce((s, l) => s + calcStats(l).tB, 0);
    const baixes7 = oberts.reduce((s, l) => s + l.baixes.filter(b => dias(b.data, TODAY) <= 7).reduce((ss, b) => ss + b.caps, 0), 0);
    const mort = tCE > 0 ? parseFloat(((tB / tCE) * 100).toFixed(1)) : null;
    return { f, info: FASES[f], nLots: oberts.length, caps, baixes7, mort };
  });

  // Gràfic: buckets dinàmics per escala
  const escCfg = ESCALES_GRAF.find(e => e.key === escala) || ESCALES_GRAF[1];
  const { N, tipus } = escCfg;
  // Interval d'etiquetes per a vistes diàries (evitar saturació)
  const lblInterval = N <= 2 ? 1 : N === 3 ? 2 : 3;
  const buckets = (tipus === "s" && N <= 4)
    ? Array.from({ length: N * 7 }, (_, i) => {
        const totalDies = N * 7;
        const msAgo = (totalDies - 1 - i) * 86400000;
        const s = new Date(new Date(TODAY) - msAgo);
        const e = new Date(s.getTime() + 86400000);
        const lbl = i % lblInterval === 0 ? String(s.getDate()) : "";
        return { start: s.toISOString().slice(0, 10), end: e.toISOString().slice(0, 10), lbl, we: [0, 6].includes(s.getDay()) };
      })
    : tipus === "s"
    ? Array.from({ length: N }, (_, i) => {
        const msAgo = (N - 1 - i) * 7 * 86400000;
        const s = new Date(new Date(TODAY) - msAgo);
        const e = new Date(new Date(TODAY) - msAgo + 7 * 86400000);
        return { start: s.toISOString().slice(0, 10), end: e.toISOString().slice(0, 10), lbl: `S${isoWeek(s)}`, we: false };
      })
    : Array.from({ length: N }, (_, i) => {
        const d = new Date(TODAY); d.setDate(1); d.setMonth(d.getMonth() - (N - 1 - i));
        const start = d.toISOString().slice(0, 10);
        const e2 = new Date(d); e2.setMonth(e2.getMonth() + 1);
        return { start, end: e2.toISOString().slice(0, 10), lbl: MESOS_CURT[d.getMonth()], we: false };
      });

  const weeklyPerFase = fasesOrdre.map(f => {
    const lots = (data[f] || []).filter(granjaOk).flatMap(g => g.lots);
    const vals = buckets.map(({ start, end }) =>
      lots.reduce((s, l) => s + l.baixes.filter(b => b.data >= start && b.data < end).reduce((ss, b) => ss + b.caps, 0), 0)
    );
    return { f, info: FASES[f], vals };
  });

  const visPerFase = weeklyPerFase.filter(d => fasesVis[d.f]);
  const maxVal = Math.max(1, ...visPerFase.flatMap(d => d.vals));
  const CW = 300; const CH = 150;
  const padL = 26; const padB = 16; const padT = 10;
  const padR = tempVis ? 22 : 6;
  const nPts = buckets.length;
  const tx = i => padL + i * (CW - padL - padR) / Math.max(nPts - 1, 1);
  const ty = v => padT + (1 - v / maxVal) * (CH - padT - padB);

  // Enriquiment gràfic: totals i tendència vs període anterior
  const fasaTotals = weeklyPerFase.map(d => ({ ...d, tot: d.vals.reduce((s, v) => s + v, 0) }));
  const periodeTotal = fasaTotals.filter(d => fasesVis[d.f]).reduce((s, d) => s + d.tot, 0);
  const winStart = buckets[0]?.start; const winEnd = buckets[buckets.length - 1]?.end;
  const durMs = (winStart && winEnd) ? (new Date(winEnd) - new Date(winStart)) : 0;
  const prevStart = winStart ? new Date(new Date(winStart) - durMs).toISOString().slice(0, 10) : null;
  const prevTotal = (prevStart && winStart) ? fasesOrdre.filter(f => fasesVis[f]).reduce((s, f) =>
    s + (data[f] || []).filter(granjaOk).flatMap(g => g.lots).reduce((ss, l) =>
      ss + l.baixes.filter(b => b.data >= prevStart && b.data < winStart).reduce((sss, b) => sss + b.caps, 0), 0), 0) : 0;
  const trendPct = prevTotal > 0 ? Math.round(((periodeTotal - prevTotal) / prevTotal) * 100) : null;
  const showDots = nPts <= 14;
  const bSel = (bucketSel != null && bucketSel < nPts) ? bucketSel : null; // bucket seleccionat al gràfic

  // Temperatura: descarrega la mitjana diària d'Open-Meteo per al rang visible
  useEffect(() => {
    if (!winStart || !winEnd) return;
    const endExcl = new Date(new Date(winEnd) - 86400000).toISOString().slice(0, 10);
    const dayDiff = Math.round((new Date(TODAY) - new Date(winStart)) / 86400000);
    const daily = "temperature_2m_mean,temperature_2m_min,temperature_2m_max";
    const url = dayDiff <= 92
      ? `https://api.open-meteo.com/v1/forecast?latitude=${GEO_LAT}&longitude=${GEO_LON}&daily=${daily}&past_days=${Math.min(92, Math.max(1, dayDiff))}&forecast_days=1&timezone=Europe%2FMadrid`
      : `https://archive-api.open-meteo.com/v1/archive?latitude=${GEO_LAT}&longitude=${GEO_LON}&start_date=${winStart}&end_date=${endExcl}&daily=${daily}&timezone=Europe%2FMadrid`;
    let cancelled = false;
    fetch(url).then(r => r.json()).then(j => {
      if (cancelled || !j.daily || !j.daily.time) return;
      const map = {};
      j.daily.time.forEach((d, i) => { map[d] = { mean: j.daily.temperature_2m_mean[i], min: j.daily.temperature_2m_min[i], max: j.daily.temperature_2m_max[i] }; });
      setTempByDay(prev => ({ ...prev, ...map }));
    }).catch(() => {});
    return () => { cancelled = true; };
  }, [winStart, winEnd]);

  // Temperatura per bucket: mitjana de mean/min/max dels dies dins el rang
  const avgArr = a => a.length ? a.reduce((s, v) => s + v, 0) / a.length : null;
  const tempAgg = buckets.map(({ start, end }) => {
    const ms = [], mn = [], mx = []; let d = new Date(start); const e = new Date(end);
    while (d < e) { const t = tempByDay[d.toISOString().slice(0, 10)]; if (t) { if (t.mean != null) ms.push(t.mean); if (t.min != null) mn.push(t.min); if (t.max != null) mx.push(t.max); } d = new Date(d.getTime() + 86400000); }
    return { mean: avgArr(ms), min: avgArr(mn), max: avgArr(mx) };
  });
  const tempVals = tempAgg.map(t => t.mean);
  const tempPresent = tempVals.some(v => v != null);
  const showTemp = tempVis && tempPresent;
  const tAll = tempAgg.flatMap(t => [t.min, t.mean, t.max]).filter(v => v != null);
  const tMin = tAll.length ? Math.min(...tAll) : 0;
  const tMax = tAll.length ? Math.max(...tAll) : 1;
  const tRange = (tMax - tMin) || 1;
  const tty = v => padT + (1 - (v - tMin) / tRange) * (CH - padT - padB);

  // Lots en risc (alertes crítiques no descartades)
  const lotsRisc = fasesOrdre.flatMap(f =>
    (data[f] || []).flatMap(g => g.lots.flatMap(l => {
      const als = detectarAlertes(l, g.nom, f).filter(a => a.nivell === "alerta" && !dismissed.has(`${f}-${g.nom}-${l.nom}-${a.regla}`));
      return als.length ? [{ lot: l, granja: g, f, als }] : [];
    }))
  );

  // Totals globals (per capçalera)
  const totalCaps = statsPerFase.reduce((s, x) => s + x.caps, 0);
  const totalBaixes7 = statsPerFase.reduce((s, x) => s + x.baixes7, 0);
  const totalLots = statsPerFase.reduce((s, x) => s + x.nLots, 0);

  return (
    <div style={{ flex: 1, overflowY: "auto", paddingBottom: 80, background: "#f8fafc" }}>
      {/* Títol */}
      <div style={{ padding: "14px 16px 12px", background: "#fff", borderBottom: "1px solid #e2e8f0" }}>
        <div style={{ fontSize: 20, fontWeight: 800, color: "#0f172a" }}>Tauler de control</div>
        <div style={{ fontSize: 12, color: "#94a3b8", marginTop: 2 }}>Visió global · actualitzat ara</div>
      </div>

      {/* Pills resum global */}
      <div style={{ display: "flex", gap: 8, padding: "12px 12px 0", overflowX: "auto" }}>
        {[
          { lbl: "Caps vius", val: totalCaps.toLocaleString(), color: "#0f172a", bg: "#fff" },
          { lbl: "Lots oberts", val: totalLots, color: "#6366f1", bg: "#eef2ff" },
          { lbl: "Baixes 7d", val: totalBaixes7 || "—", color: totalBaixes7 > 0 ? "#E24B4A" : "#94a3b8", bg: totalBaixes7 > 0 ? "#fff1f1" : "#fff" },
          { lbl: "Alertes", val: lotsRisc.length || "—", color: lotsRisc.length > 0 ? "#E24B4A" : "#94a3b8", bg: lotsRisc.length > 0 ? "#FCEBEB" : "#fff" },
        ].map(({ lbl, val, color, bg }) => (
          <div key={lbl} style={{ flexShrink: 0, background: bg, borderRadius: 12, padding: "10px 14px", border: "1px solid #e2e8f0", minWidth: 80, textAlign: "center" }}>
            <div style={{ fontSize: 18, fontWeight: 800, color }}>{val}</div>
            <div style={{ fontSize: 10, color: "#94a3b8", marginTop: 2, whiteSpace: "nowrap" }}>{lbl}</div>
          </div>
        ))}
      </div>

      {/* Bloc 1: Taula per fase */}
      <div style={{ margin: "12px 12px 0" }}>
        <div style={{ fontSize: 12, fontWeight: 700, color: "#64748b", marginBottom: 8, textTransform: "uppercase", letterSpacing: "0.05em" }}>Per fase</div>
        <div style={{ background: "#fff", borderRadius: 16, overflow: "hidden", border: "1px solid #e2e8f0", boxShadow: "0 1px 4px rgba(0,0,0,0.04)" }}>
          {/* Header taula */}
          <div style={{ display: "grid", gridTemplateColumns: "1fr 60px 42px 58px 46px", padding: "8px 14px", background: "#f8fafc", borderBottom: "1px solid #e2e8f0" }}>
            {["FASE", "CAPS", "LOTS", "MORT%", "7D↓"].map((h, i) => (
              <div key={h} style={{ fontSize: 9, fontWeight: 700, color: "#94a3b8", textAlign: i === 0 ? "left" : "right" }}>{h}</div>
            ))}
          </div>
          {/* Files */}
          {statsPerFase.map(({ f, info, nLots, caps, baixes7, mort }, i) => {
            const hc = mort !== null && mort > 0 ? heatColor(mort) : null;
            const isLast = i === statsPerFase.length - 1;
            const obertF = existFase === f;
            const granjesFase = obertF ? (data[f] || []).map(g => { const ob = g.lots.filter(l => l.estat === "obert"); return { g, ob, caps: ob.reduce((s, l) => s + calcStats(l).cap, 0) }; }).filter(x => x.ob.length > 0).sort((a, b) => b.caps - a.caps) : [];
            return (
              <div key={f}>
              <div onClick={() => { setExistFase(obertF ? null : f); setExistGranja(null); }} style={{ display: "grid", gridTemplateColumns: "1fr 60px 42px 58px 46px", padding: "13px 14px", borderBottom: (isLast && !obertF) ? "none" : "1px solid #f1f5f9", alignItems: "center", cursor: "pointer", background: obertF ? "#f8fafc" : "transparent" }}>
                {/* Fase */}
                <div style={{ display: "flex", alignItems: "center", gap: 7 }}>
                  <div style={{ width: 28, height: 28, borderRadius: 8, background: info.bgLight, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 14, border: `1px solid ${info.color}33` }}>
                    {info.emoji}
                  </div>
                  <div>
                    <div style={{ fontSize: 12, fontWeight: 700, color: info.colorDark }}>{info.label} <span style={{ color: "#cbd5e1", fontSize: 10 }}>{obertF ? "▾" : "▸"}</span></div>
                    <div style={{ fontSize: 10, color: "#94a3b8" }}>{info.pesRang}</div>
                  </div>
                </div>
                {/* Caps */}
                <div style={{ fontSize: 15, fontWeight: 800, textAlign: "right", color: caps > 0 ? "#0f172a" : "#cbd5e1" }}>
                  {caps > 0 ? caps.toLocaleString() : "—"}
                </div>
                {/* Lots */}
                <div style={{ fontSize: 13, textAlign: "right", fontWeight: 600, color: nLots > 0 ? info.color : "#cbd5e1" }}>
                  {nLots || "—"}
                </div>
                {/* Mortalitat */}
                <div style={{ textAlign: "right" }}>
                  {hc ? (
                    <span style={{ fontSize: 11, fontWeight: 700, background: hc.bg, color: hc.color, borderRadius: 6, padding: "3px 7px" }}>{mort}%</span>
                  ) : mort === 0 ? (
                    <span style={{ fontSize: 11, color: "#10b981", fontWeight: 700 }}>0%</span>
                  ) : <span style={{ fontSize: 11, color: "#cbd5e1" }}>—</span>}
                </div>
                {/* Baixes 7d */}
                <div style={{ fontSize: 14, fontWeight: 700, textAlign: "right", color: baixes7 > 0 ? "#E24B4A" : "#cbd5e1" }}>
                  {baixes7 > 0 ? baixes7 : "—"}
                </div>
              </div>
              {obertF && (
                <div style={{ background: "#f8fafc", borderBottom: isLast ? "none" : "1px solid #f1f5f9", padding: "2px 10px 8px" }}>
                  {granjesFase.length === 0 ? <div style={{ fontSize: 11, color: "#94a3b8", padding: "6px 4px" }}>Sense lots oberts</div> : granjesFase.map(({ g, ob, caps: gcaps }) => {
                    const obG = existGranja === g.id;
                    return (
                      <div key={g.id} style={{ marginBottom: 3 }}>
                        <button onClick={() => setExistGranja(obG ? null : g.id)} style={{ display: "flex", width: "100%", justifyContent: "space-between", alignItems: "center", background: obG ? "#eef2ff" : "#fff", border: "1px solid #e2e8f0", borderRadius: 8, padding: "7px 10px", cursor: "pointer" }}>
                          <span style={{ fontSize: 12, fontWeight: 600, color: "#334155" }}><span style={{ color: "#94a3b8", fontSize: 10 }}>{obG ? "▾" : "▸"}</span> {g.nom} <span style={{ fontSize: 10, color: "#94a3b8", fontWeight: 400 }}>· {ob.length} lot{ob.length !== 1 ? "s" : ""}</span></span>
                          <span style={{ fontSize: 13, fontWeight: 800, color: info.colorDark }}>{gcaps.toLocaleString()}</span>
                        </button>
                        {obG && <div style={{ paddingLeft: 8, marginTop: 2 }}>
                          {ob.map(l => { const c = calcStats(l).cap; return (
                            <div key={l.id} onClick={() => onLotClick(f, g.id, l.id)} style={{ display: "flex", justifyContent: "space-between", alignItems: "center", fontSize: 12, color: "#475569", padding: "6px 8px", cursor: "pointer", borderBottom: "1px solid #eef2f7" }}>
                              <span>{l.nom} <span style={{ color: "#94a3b8" }}>→</span></span><strong style={{ color: "#0f172a" }}>{c.toLocaleString()}</strong>
                            </div>
                          ); })}
                        </div>}
                      </div>
                    );
                  })}
                </div>
              )}
              </div>
            );
          })}
        </div>
      </div>

      {/* Bloc 2: Gràfic de tendència */}
      <div style={{ margin: "20px 12px 0" }}>
        <div style={{ marginBottom: 12 }}>
          <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 8 }}>
            <div style={{ fontSize: 13, fontWeight: 800, color: "#0f172a", textTransform: "uppercase", letterSpacing: "0.04em" }}>Tendència de baixes</div>
            <div style={{ fontSize: 12, fontWeight: 700, color: "#6366f1", background: "#eef2ff", borderRadius: 8, padding: "3px 10px" }}>{escCfg.label}</div>
          </div>
          <input type="range" min={0} max={ESCALES_GRAF.length - 1} step={1}
            value={ESCALES_GRAF.findIndex(e => e.key === escala)}
            onChange={e => { setEscala(ESCALES_GRAF[Number(e.target.value)].key); setBucketSel(null); setFaseDetall(null); }}
            style={{ width: "100%", accentColor: "#6366f1", cursor: "pointer", margin: 0 }} />
          <div style={{ display: "flex", justifyContent: "space-between", marginTop: 1 }}>
            <span style={{ fontSize: 9, color: "#cbd5e1" }}>{ESCALES_GRAF[0].label}</span>
            <span style={{ fontSize: 9, color: "#cbd5e1" }}>{ESCALES_GRAF[ESCALES_GRAF.length - 1].label}</span>
          </div>
          {grupsGranja.length > 1 && (
            <div style={{ display: "flex", gap: 6, flexWrap: "wrap", marginTop: 10 }}>
              {["totes", ...grupsGranja].map(gr => {
                const actiu = granjaVis === gr;
                return (
                  <button key={gr} onClick={() => setGranjaVis(gr)} style={{ fontSize: 11, fontWeight: actiu ? 700 : 500, color: actiu ? "#3730a3" : "#64748b", background: actiu ? "#eef2ff" : "#f8fafc", border: "1px solid " + (actiu ? "#c7d2fe" : "#e2e8f0"), borderRadius: 16, padding: "4px 12px", cursor: "pointer" }}>
                    {gr === "totes" ? "Totes les granges" : gr}
                  </button>
                );
              })}
            </div>
          )}
        </div>
        <div style={{ background: "#fff", borderRadius: 16, padding: "16px 14px 12px", border: "1px solid #e2e8f0", boxShadow: "0 2px 10px rgba(15,23,42,0.06)" }}>
          {/* Capçalera amb total del període i tendència */}
          <div style={{ display: "flex", alignItems: "flex-end", justifyContent: "space-between", marginBottom: 12 }}>
            <div>
              <div style={{ fontSize: 30, fontWeight: 800, color: "#0f172a", lineHeight: 1 }}>{periodeTotal.toLocaleString()}</div>
              <div style={{ fontSize: 11, color: "#94a3b8", marginTop: 3 }}>baixes · {escCfg.label}</div>
            </div>
            {trendPct !== null && (
              <div style={{ display: "flex", alignItems: "center", gap: 5, background: trendPct > 0 ? "#fef2f2" : trendPct < 0 ? "#f0fdf4" : "#f8fafc", borderRadius: 9, padding: "5px 10px" }}>
                <span style={{ fontSize: 13, fontWeight: 800, color: trendPct > 0 ? "#E24B4A" : trendPct < 0 ? "#10b981" : "#94a3b8" }}>
                  {trendPct > 0 ? "▲" : trendPct < 0 ? "▼" : "="} {Math.abs(trendPct)}%
                </span>
                <span style={{ fontSize: 9, color: "#94a3b8", maxWidth: 60, lineHeight: 1.1 }}>vs període anterior</span>
              </div>
            )}
          </div>
          {maxVal <= 1 ? (
            <div style={{ textAlign: "center", padding: "26px 0", color: "#cbd5e1", fontSize: 13 }}>Sense dades de baixes recents 🟢</div>
          ) : (
            <>
              <svg viewBox={`0 0 ${CW} ${CH}`} style={{ width: "100%", height: CH, display: "block" }} preserveAspectRatio="none">
                <defs>
                  {weeklyPerFase.map(({ f, info }) => (
                    <linearGradient key={f} id={`grad-${f}`} x1="0" y1="0" x2="0" y2="1">
                      <stop offset="0%" stopColor={info.color} stopOpacity="0.18" />
                      <stop offset="100%" stopColor={info.color} stopOpacity="0" />
                    </linearGradient>
                  ))}
                </defs>
                {/* Marca subtil de caps de setmana (només vista diària) */}
                {buckets.map((b, i) => b.we && (
                  <rect key={`we-${i}`} x={tx(i) - (CW - padL - padR) / Math.max(nPts - 1, 1) / 2} y={padT} width={(CW - padL - padR) / Math.max(nPts - 1, 1)} height={CH - padT - padB} fill="#6366f1" opacity="0.05" />
                ))}
                {/* Grid horitzontal + etiquetes eix Y */}
                {[...new Set([0, 0.2, 0.4, 0.6, 0.8, 1].map(r => Math.round(maxVal * r)))].map(val => (
                  <g key={val}>
                    <line x1={padL} y1={ty(val)} x2={CW - padR} y2={ty(val)} stroke="#f1f5f9" strokeWidth="1" />
                    <text x={padL - 4} y={ty(val) + 3} fontSize="8" fill="#cbd5e1" textAnchor="end">{val}</text>
                  </g>
                ))}
                {/* Àrees + línies per fase (només les visibles) */}
                {weeklyPerFase.filter(d => fasesVis[d.f]).map(({ f, info, vals }) => {
                  const line = vals.map((v, i) => `${tx(i)},${ty(v)}`).join(" ");
                  const area = `${tx(0)},${ty(0)} ${line} ${tx(nPts - 1)},${ty(0)}`;
                  return (
                    <g key={f}>
                      <polygon points={area} fill={`url(#grad-${f})`} />
                      <polyline points={line} fill="none" stroke={info.color} strokeWidth="2.5" strokeLinejoin="round" strokeLinecap="round" />
                      {showDots && vals.map((v, i) => v > 0 && <circle key={i} cx={tx(i)} cy={ty(v)} r="2.4" fill="#fff" stroke={info.color} strokeWidth="1.5" />)}
                    </g>
                  );
                })}
                {/* Temperatura (eix dret °C): banda mín–màx + línia mitjana */}
                {showTemp && (() => {
                  const lineOf = key => tempAgg.map((t, i) => t[key] == null ? null : `${tx(i)},${tty(t[key])}`).filter(Boolean).join(" ");
                  const maxArr = tempAgg.map((t, i) => t.max == null ? null : [i, t.max]).filter(Boolean);
                  const minArr = tempAgg.map((t, i) => t.min == null ? null : [i, t.min]).filter(Boolean);
                  const band = [...maxArr, ...minArr.slice().reverse()].map(([i, v]) => `${tx(i)},${tty(v)}`).join(" ");
                  return (
                    <g>
                      {maxArr.length > 1 && <polygon points={band} fill="#0ea5e9" opacity="0.10" />}
                      <polyline points={lineOf("max")} fill="none" stroke="#0ea5e9" strokeWidth="1" opacity="0.45" strokeDasharray="2 2" />
                      <polyline points={lineOf("min")} fill="none" stroke="#0ea5e9" strokeWidth="1" opacity="0.45" strokeDasharray="2 2" />
                      <polyline points={lineOf("mean")} fill="none" stroke="#0ea5e9" strokeWidth="2" strokeDasharray="4 3" strokeLinejoin="round" strokeLinecap="round" />
                      {showDots && tempAgg.map((t, i) => t.mean != null && <circle key={`t-${i}`} cx={tx(i)} cy={tty(t.mean)} r="2" fill="#0ea5e9" />)}
                      {[...new Set([0, 0.25, 0.5, 0.75, 1].map(r => Math.round(tMin + r * (tMax - tMin))))].map(val => (
                        <text key={val} x={CW - padR + 3} y={tty(val) + 3} fontSize="8" fill="#0ea5e9" textAnchor="start">{val}°</text>
                      ))}
                    </g>
                  );
                })()}
                {/* Guia vertical del bucket seleccionat + punts destacats */}
                {bSel != null && <line x1={tx(bSel)} y1={padT} x2={tx(bSel)} y2={CH - padB} stroke="#0f172a" strokeWidth="1" strokeDasharray="3 3" opacity="0.35" />}
                {bSel != null && weeklyPerFase.filter(d => fasesVis[d.f]).map(({ f, info, vals }) => vals[bSel] > 0 && <circle key={`sel-${f}`} cx={tx(bSel)} cy={ty(vals[bSel])} r="4" fill={info.color} stroke="#fff" strokeWidth="1.5" />)}
                {/* Eix X labels */}
                {buckets.map((b, i) => (
                  <text key={i} x={tx(i)} y={CH - 2} fontSize="8" fill="#94a3b8" textAnchor="middle">{b.lbl}</text>
                ))}
                {/* Àrees de toc per bucket (transparents) */}
                {buckets.map((b, i) => {
                  const w = (CW - padL - padR) / Math.max(nPts - 1, 1);
                  return <rect key={`hit-${i}`} x={tx(i) - w / 2} y={padT} width={w} height={CH - padT - padB} fill="transparent" style={{ cursor: "pointer" }} onClick={() => { setBucketSel(i === bSel ? null : i); setFaseDetall(null); }} />;
                })}
              </svg>
              {/* Detall del bucket seleccionat */}
              {bSel != null && (() => {
                const b = buckets[bSel];
                const periode = b.start === b.end ? b.start : (b.start + " → " + new Date(new Date(b.end) - 86400000).toISOString().slice(0, 10));
                const fasesB = weeklyPerFase.filter(d => fasesVis[d.f] && d.vals[bSel] > 0);
                const totB = fasesB.reduce((s, d) => s + d.vals[bSel], 0);
                const t = tempAgg[bSel];
                return (
                  <div style={{ marginTop: 10, background: "#f8fafc", border: "1px solid #e2e8f0", borderRadius: 10, padding: "10px 12px" }}>
                    <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: fasesB.length ? 6 : 0 }}>
                      <span style={{ fontSize: 11, color: "#64748b", fontWeight: 600 }}>{periode}</span>
                      <span style={{ fontSize: 14, fontWeight: 800, color: totB > 0 ? "#E24B4A" : "#94a3b8" }}>{totB} {totB === 1 ? "baixa" : "baixes"}</span>
                    </div>
                    {fasesB.length > 0 && <div style={{ display: "flex", flexDirection: "column", gap: 2 }}>
                      {fasesB.map(d => {
                        const obert = faseDetall === d.f;
                        const lotsB = obert ? (data[d.f] || []).filter(granjaOk).flatMap(g => g.lots.map(l => ({ granja: g.nom, nom: l.nom, caps: l.baixes.filter(x => x.data >= b.start && x.data < b.end).reduce((s, x) => s + x.caps, 0) }))).filter(x => x.caps > 0).sort((a, c) => c.caps - a.caps) : [];
                        return (
                          <div key={d.f}>
                            <button onClick={() => setFaseDetall(obert ? null : d.f)} style={{ display: "flex", alignItems: "center", justifyContent: "space-between", width: "100%", background: "transparent", border: "none", padding: "3px 0", cursor: "pointer" }}>
                              <span style={{ fontSize: 11, color: "#475569" }}><span style={{ display: "inline-block", width: 8, height: 8, borderRadius: "50%", background: d.info.color, marginRight: 5 }} />{d.info.label} <span style={{ color: "#94a3b8", fontSize: 9 }}>{obert ? "▾" : "▸"}</span></span>
                              <strong style={{ fontSize: 12, color: d.info.colorDark }}>{d.vals[bSel]}</strong>
                            </button>
                            {obert && <div style={{ paddingLeft: 13, marginBottom: 2 }}>
                              {lotsB.length === 0 ? <div style={{ fontSize: 10, color: "#94a3b8" }}>Sense detall de lot</div> : lotsB.map((x, i) => (
                                <div key={i} style={{ display: "flex", justifyContent: "space-between", gap: 8, fontSize: 11, color: "#64748b", padding: "2px 0", borderBottom: "1px solid #eef2f7" }}>
                                  <span>{x.granja} / {x.nom}</span><strong style={{ color: "#E24B4A" }}>{x.caps}</strong>
                                </div>
                              ))}
                            </div>}
                          </div>
                        );
                      })}
                    </div>}
                    {showTemp && t && t.mean != null && <div style={{ fontSize: 11, color: "#0369a1", marginTop: 6 }}>🌡️ Temp: {t.mean.toFixed(1)}° (mín {t.min != null ? t.min.toFixed(0) : "—"}° · màx {t.max != null ? t.max.toFixed(0) : "—"}°)</div>}
                  </div>
                );
              })()}
              {/* Llegenda amb total per fase — toca per mostrar/amagar */}
              <div style={{ display: "flex", gap: 10, flexWrap: "wrap", marginTop: 12 }}>
                {fasaTotals.map(({ f, info, tot }) => {
                  const vis = fasesVis[f];
                  return (
                    <button key={f} onClick={() => setFasesVis(v => ({ ...v, [f]: !v[f] }))} style={{ display: "flex", alignItems: "center", gap: 6, background: vis ? "#f8fafc" : "transparent", border: "1px solid " + (vis ? "#e2e8f0" : "#f1f5f9"), borderRadius: 8, padding: "4px 9px", cursor: "pointer", opacity: vis ? 1 : 0.45 }}>
                      <div style={{ width: 12, height: 3, background: info.color, borderRadius: 2 }} />
                      <span style={{ fontSize: 10, color: "#64748b", textDecoration: vis ? "none" : "line-through" }}>{info.label}</span>
                      <span style={{ fontSize: 11, fontWeight: 800, color: tot > 0 ? info.colorDark : "#cbd5e1" }}>{tot}</span>
                    </button>
                  );
                })}
                {tempPresent && (
                  <button onClick={() => setTempVis(v => !v)} style={{ display: "flex", alignItems: "center", gap: 6, background: tempVis ? "#f0f9ff" : "transparent", border: "1px solid " + (tempVis ? "#bae6fd" : "#f1f5f9"), borderRadius: 8, padding: "4px 9px", cursor: "pointer", opacity: tempVis ? 1 : 0.45 }}>
                    <div style={{ width: 12, height: 0, borderTop: "2px dashed #0ea5e9" }} />
                    <span style={{ fontSize: 10, color: "#0369a1", textDecoration: tempVis ? "none" : "line-through" }}>Temp. mín·mitj·màx (°C)</span>
                  </button>
                )}
              </div>
              <div style={{ fontSize: 9, color: "#cbd5e1", marginTop: 6 }}>Toca un punt del gràfic per veure'n els valors · toca una fase o la temperatura per mostrar-la o amagar-la · temperatura de La Molsosa (Open-Meteo)</div>
            </>
          )}
        </div>
      </div>

      {/* Bloc 3: Lots en risc */}
      {lotsRisc.length > 0 && (
        <div style={{ margin: "16px 12px 0" }}>
          <div style={{ fontSize: 12, fontWeight: 700, color: "#64748b", marginBottom: 8, textTransform: "uppercase", letterSpacing: "0.05em" }}>Lots en risc</div>
          {lotsRisc.map(({ lot, granja, f, als }) => (
            <div key={lot.id} onClick={() => onLotClick(f, granja.id, lot.id)} style={{ background: "#fff", borderRadius: 14, padding: "12px 14px", marginBottom: 8, border: "1.5px solid #fca5a5", cursor: "pointer", boxShadow: "0 1px 4px rgba(0,0,0,0.04)" }}>
              <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 4 }}>
                <div style={{ fontWeight: 700, fontSize: 14 }}>{lot.nom}</div>
                <span style={{ fontSize: 10, background: FASES[f].bgLight, color: FASES[f].colorDark, borderRadius: 6, padding: "2px 8px", fontWeight: 700 }}>{FASES[f].emoji} {FASES[f].label}</span>
              </div>
              <div style={{ fontSize: 11, color: "#94a3b8", marginBottom: 6 }}>{granja.nom}</div>
              {als.map((a, i) => (
                <div key={i} style={{ fontSize: 12, color: "#dc2626", fontWeight: 500 }}>⚠ {a.msg} — {a.detall}</div>
              ))}
            </div>
          ))}
        </div>
      )}

      <div style={{ height: 12 }} />
    </div>
  );
}

// ── Configuració ───────────────────────────────────────────────────────────
function PantallaConfig({ explotacions, onSave, onDelete, onCrearUsuari, esAdmin }) {
  const FASES_CFG = [["te_mares", "Mares", "🐗"], ["te_transicio", "Transició", "🐣"], ["te_preengreix", "Pre-engreix", "🐖"], ["te_engreix", "Engreix", "🐷"]];
  const buida = { nom: "", te_mares: false, te_transicio: false, te_preengreix: false, te_engreix: false };
  const [edit, setEdit] = useState(null); // objecte en edició (nou o existent)
  const [usEmail, setUsEmail] = useState("");
  const [usPwd, setUsPwd] = useState("");
  const [usMostra, setUsMostra] = useState(false);
  const [usCreant, setUsCreant] = useState(false);
  const desar = async () => {
    if (!edit.nom || !edit.nom.trim()) return;
    await onSave({ ...edit, nom: edit.nom.trim() });
    setEdit(null);
  };
  const crearUsuari = async () => {
    setUsCreant(true);
    const ok = await onCrearUsuari({ email: usEmail, password: usPwd });
    setUsCreant(false);
    if (ok) { setUsEmail(""); setUsPwd(""); setUsMostra(false); }
  };
  const chip = (on) => ({ display: "flex", alignItems: "center", gap: 6, padding: "8px 12px", borderRadius: 10, border: "1.5px solid " + (on ? "#0891b2" : "#e2e8f0"), background: on ? "rgba(8,145,178,0.08)" : "#fff", color: on ? "#0369a1" : "#64748b", fontSize: 13, fontWeight: on ? 700 : 500, cursor: "pointer" });
  const inp = { width: "100%", padding: "12px", border: "1.5px solid #e2e8f0", borderRadius: 12, fontSize: 15, background: "#fff", color: "#0f172a", boxSizing: "border-box" };
  const fasesText = e => FASES_CFG.filter(([k]) => e[k]).map(([, l]) => l).join(" · ") || "Cap fase seleccionada";
  return (
    <div style={{ flex: 1, overflowY: "auto", padding: "16px 14px 100px" }}>
      <div style={{ fontSize: 18, fontWeight: 700, marginBottom: 4 }}>Configuració</div>
      <div style={{ fontSize: 13, color: "#888", marginBottom: 20 }}>Defineix amb quines granges treballes i quines fases té cada una. S'utilitzen per proposar-les en anotar dades i per als filtres.</div>

      {explotacions.map(e => (
        <div key={e.id} style={{ background: "#fff", borderRadius: 14, padding: "14px", marginBottom: 10, border: "1px solid #e2e8f0", boxShadow: "var(--shadow-sm)" }}>
          {edit && edit.id === e.id ? (
            <div>
              <input type="text" value={edit.nom} onChange={ev => setEdit(v => ({ ...v, nom: ev.target.value }))} placeholder="Nom de la granja" style={{ ...inp, marginBottom: 10 }} />
              <div style={{ display: "flex", gap: 8, flexWrap: "wrap", marginBottom: 12 }}>
                {FASES_CFG.map(([k, l, em]) => <button key={k} onClick={() => setEdit(v => ({ ...v, [k]: !v[k] }))} style={chip(edit[k])}>{em} {l}</button>)}
              </div>
              <div style={{ display: "flex", gap: 8 }}>
                <button onClick={desar} style={{ flex: 1, padding: "11px", border: "none", borderRadius: 10, background: "#0891b2", color: "#fff", fontWeight: 700, fontSize: 14, cursor: "pointer" }}>Desar</button>
                <button onClick={() => setEdit(null)} style={{ flex: 1, padding: "11px", border: "1.5px solid #e2e8f0", borderRadius: 10, background: "#fff", color: "#64748b", fontSize: 14, cursor: "pointer" }}>Cancel·lar</button>
              </div>
            </div>
          ) : (
            <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center" }}>
              <div>
                <div style={{ fontWeight: 700, fontSize: 15, marginBottom: 3 }}>{e.nom}</div>
                <div style={{ fontSize: 12, color: "#0891b2" }}>{fasesText(e)}</div>
              </div>
              <div style={{ display: "flex", gap: 4 }}>
                <button onClick={() => setEdit({ ...e })} style={{ border: "none", background: "transparent", fontSize: 16, cursor: "pointer", padding: "4px 6px" }} title="Editar">✏️</button>
                <button onClick={() => { if (confirm("Eliminar «" + e.nom + "»?")) onDelete(e.id); }} style={{ border: "none", background: "transparent", fontSize: 16, cursor: "pointer", padding: "4px 6px", color: "#ccc" }} title="Eliminar">🗑️</button>
              </div>
            </div>
          )}
        </div>
      ))}

      {edit && !edit.id ? (
        <div style={{ background: "#fff", borderRadius: 14, padding: "14px", marginBottom: 10, border: "1.5px solid #0891b2" }}>
          <input type="text" value={edit.nom} onChange={ev => setEdit(v => ({ ...v, nom: ev.target.value }))} placeholder="Nom de la granja (ex: Vilaseca, Rojas)" style={{ ...inp, marginBottom: 10 }} autoFocus />
          <div style={{ display: "flex", gap: 8, flexWrap: "wrap", marginBottom: 12 }}>
            {FASES_CFG.map(([k, l, em]) => <button key={k} onClick={() => setEdit(v => ({ ...v, [k]: !v[k] }))} style={chip(edit[k])}>{em} {l}</button>)}
          </div>
          <div style={{ display: "flex", gap: 8 }}>
            <button onClick={desar} style={{ flex: 1, padding: "11px", border: "none", borderRadius: 10, background: "#0891b2", color: "#fff", fontWeight: 700, fontSize: 14, cursor: "pointer" }}>Crear</button>
            <button onClick={() => setEdit(null)} style={{ flex: 1, padding: "11px", border: "1.5px solid #e2e8f0", borderRadius: 10, background: "#fff", color: "#64748b", fontSize: 14, cursor: "pointer" }}>Cancel·lar</button>
          </div>
        </div>
      ) : (
        <button onClick={() => setEdit({ ...buida })} style={{ width: "100%", padding: "14px", background: "#fff", border: "1.5px dashed #0891b2", borderRadius: 14, fontSize: 15, fontWeight: 600, color: "#0369a1", cursor: "pointer" }}>+ Afegir granja</button>
      )}

      {explotacions.length === 0 && !edit && (
        <div style={{ textAlign: "center", padding: "24px 0", color: "#aaa", fontSize: 13 }}>Encara no has configurat cap granja.</div>
      )}

      {/* Treballadors / Usuaris — només per a administradors */}
      {esAdmin && (
      <div style={{ marginTop: 28, paddingTop: 20, borderTop: "1px solid #e2e8f0" }}>
        <div style={{ fontSize: 16, fontWeight: 700, marginBottom: 4 }}>Treballadors</div>
        <div style={{ fontSize: 13, color: "#888", marginBottom: 16 }}>Dóna d'alta un usuari perquè pugui entrar a l'app amb el seu correu i contrasenya.</div>
        <div style={{ background: "#fff", borderRadius: 14, padding: "14px", border: "1px solid #e2e8f0", boxShadow: "var(--shadow-sm)" }}>
          <label style={{ fontSize: 13, fontWeight: 600, color: "#475569", display: "block", marginBottom: 6 }}>Correu electrònic</label>
          <input type="email" value={usEmail} onChange={e => setUsEmail(e.target.value)} placeholder="treballador@exemple.com" autoCapitalize="none" autoComplete="off" style={{ ...inp, marginBottom: 12 }} />
          <label style={{ fontSize: 13, fontWeight: 600, color: "#475569", display: "block", marginBottom: 6 }}>Contrasenya inicial</label>
          <div style={{ position: "relative", marginBottom: 6 }}>
            <input type={usMostra ? "text" : "password"} value={usPwd} onChange={e => setUsPwd(e.target.value)} placeholder="Mínim 6 caràcters" autoComplete="new-password" style={{ ...inp, paddingRight: 44 }} />
            <button type="button" onClick={() => setUsMostra(v => !v)} style={{ position: "absolute", right: 8, top: "50%", transform: "translateY(-50%)", border: "none", background: "transparent", fontSize: 16, cursor: "pointer" }}>{usMostra ? "🙈" : "👁️"}</button>
          </div>
          <div style={{ fontSize: 11, color: "#94a3b8", marginBottom: 14 }}>El treballador podrà canviar-la després. Tots els usuaris veuen les mateixes dades.</div>
          <button onClick={crearUsuari} disabled={usCreant} style={{ width: "100%", padding: "13px", background: usCreant ? "#94a3b8" : "#0891b2", border: "none", borderRadius: 12, fontSize: 15, fontWeight: 700, color: "#fff", cursor: usCreant ? "default" : "pointer" }}>{usCreant ? "Creant…" : "Crear usuari"}</button>
        </div>
      </div>
      )}
    </div>
  );
}

function AppInterna() {
  const [fase, setFase] = useState("engreix");
  const [data, setData] = useState({ transicio: [], preengreix: [], engreix: [], mares: [], desmamats: [] });
  const [carregant, setCarregant] = useState(true);
  const [nav, setNav] = useState("global");
  const [granjaId, setGranjaId] = useState(null);
  const [lotId, setLotId] = useState(null);
  const [tabLot, setTabLot] = useState("resum");
  const [modal, setModal] = useState(null);
  const [dismissed, setDismissed] = useState(new Set());
  const [toasts, setToasts] = useState([]);
  const [showFaseMenu, setShowFaseMenu] = useState(false);
  const [confirmTancar, setConfirmTancar] = useState(false);
  const [sortidaPendent, setSortidaPendent] = useState(() => {
    try { const s = localStorage.getItem("cg_sortida_pendent"); return s ? JSON.parse(s) : null; } catch { return null; }
  });
  const [confirmarEliminar, setConfirmarEliminar] = useState(null);
  const [editantEntrada, setEditantEntrada] = useState(null);
  const [editantBaixa, setEditantBaixa] = useState(null);
  const [editantSortida, setEditantSortida] = useState(null);
  const [editantTractament, setEditantTractament] = useState(null);
  const [ordreLots, setOrdreLots] = useState("antiguitat");
  const [userEmail, setUserEmail] = useState("");
  useEffect(() => { supabase.auth.getUser().then(({ data }) => setUserEmail((data?.user?.email || "").toLowerCase())).catch(() => {}); }, []);
  const esAdmin = (data.admins || []).some(a => (a.email || "").toLowerCase() === userEmail && userEmail);

  useEffect(() => {
    carregarTot().then(d => { setData(d); setCarregant(false); }).catch(() => setCarregant(false));
  }, []);

  useEffect(() => {
    if (sortidaPendent) localStorage.setItem("cg_sortida_pendent", JSON.stringify(sortidaPendent));
    else localStorage.removeItem("cg_sortida_pendent");
  }, [sortidaPendent]);

  useEffect(() => {
    const taules = ["granges", "lots", "entrades", "sortides", "baixes", "tractaments", "desmamats", "explotacions"];
    const subs = taules.map(t =>
      supabase.channel("rt_" + t)
        .on("postgres_changes", { event: "*", schema: "public", table: t }, () => {
          carregarTot().then(setData).catch(() => {});
        })
        .subscribe()
    );
    return () => subs.forEach(s => supabase.removeChannel(s));
  }, []);

  const toast = useCallback((msg, t = "ok") => {
    const id = Date.now(); setToasts(ts => [...ts, { id, msg, t }]);
    setTimeout(() => setToasts(ts => ts.filter(x => x.id !== id)), 3500);
  }, []);

  const granges = (fase !== "desmamats" ? data[fase] : []) || [];
  const gmdRefFase = gmdRefDeFase(data, fase); // GMD mitjà dels lots tancats de la fase (per estimar pesos)
  const granja = granges.find(g => g.id === granjaId);
  const lot = granja?.lots.find(l => l.id === lotId);
  const stats = lot ? calcStats(lot) : null;
  const fc = FASES[fase];

  const totesAlertes = Object.entries(data).filter(([f]) => ["transicio", "preengreix", "engreix", "mares"].includes(f)).flatMap(([f, gs]) => gs.flatMap(g => g.lots.flatMap(l => detectarAlertes(l, g.nom, f))));
  const novesAlertes = totesAlertes.filter(a => !dismissed.has(`${a.fase}-${a.granja}-${a.lot}-${a.regla}`));
  const nCrit = novesAlertes.filter(a => a.nivell === "alerta").length;

  const lotsActius = granges.flatMap(g => g.lots.filter(l => l.estat === "obert").map(l => ({ ...l, _gnom: g.nom, _gid: g.id })));
  const lotsPerDesti = Object.keys(FASES).filter(f => f !== "desmamats").flatMap(f =>
    (data[f] || []).flatMap(g => g.lots.filter(l => l.estat === "obert" && !(f === fase && g.id === granjaId && l.id === lotId))
      .map(l => ({ value: String(l.id), label: "[" + FASES[f].label + "] " + g.nom + " / " + l.nom })))
  );
  // Lots origen possibles per autoreposició (engreix/preengreix oberts)
  const lotsAutoRep = ["engreix", "preengreix"].flatMap(f =>
    (data[f] || []).flatMap(g => g.lots.filter(l => l.estat === "obert")
      .map(l => ({ value: String(l.id), label: "[" + FASES[f].label + "] " + g.nom + " / " + l.nom, origen: g.nom + " / " + l.nom })))
  );
  const esLotReposicio = fase === "mares" && /reposici/i.test(lot?.nom || "");
  const goLot = (gid, lid) => { setGranjaId(gid); setLotId(lid); setTabLot("resum"); setNav("lots"); };

  // Esborra un lot i tots els seus registres dependents (entrades, sortides, baixes, tractaments)
  const esborraLotComplet = async (id) => {
    // Desvincula referències que impedirien l'esborrat
    await supabase.from("desmamats").update({ lot_id: null }).eq("lot_id", id);
    await supabase.from("lots").update({ parent_lot_id: null }).eq("parent_lot_id", id);
    // Esborra els fills
    for (const t of ["entrades", "sortides", "baixes", "tractaments"]) {
      const { error } = await supabase.from(t).delete().eq("lot_id", id);
      if (error) return error;
    }
    const { error } = await supabase.from("lots").delete().eq("id", id);
    return error;
  };

  const handleEliminar = async () => {
    if (!confirmarEliminar) return;
    if (confirmarEliminar.tipus === "granja") {
      const g = granges.find(x => x.id === confirmarEliminar.id);
      for (const l of (g?.lots || [])) {
        const err = await esborraLotComplet(l.id);
        if (err) { toast("Error en eliminar el lot " + l.nom + " ❌", "alerta"); return; }
      }
      const { error } = await supabase.from("granges").delete().eq("id", confirmarEliminar.id);
      if (error) { toast("Error en eliminar la granja ❌", "alerta"); return; }
      setGranjaId(null); setLotId(null);
    } else {
      const err = await esborraLotComplet(confirmarEliminar.id);
      if (err) { toast("Error en eliminar el lot ❌", "alerta"); return; }
      setLotId(null);
    }
    const newData = await carregarTot(); setData(newData);
    toast("Eliminat correctament ✓"); setConfirmarEliminar(null);
  };

  const handleEntrada = async vals => {
    if (!vals.data || !vals.caps) return;
    const caps = parseInt(vals.caps);
    let pesKg = parseFloat(vals.pesKg) || 0;
    if (!pesKg && vals.pesPorc && caps > 0) pesKg = Math.round(parseFloat(vals.pesPorc) * caps * 10) / 10;
    // Autoreposició: entrada a Reposició sense marcar "compra externa" → cal lot d'origen + sortida
    const esAutorep = esLotReposicio && vals.compraExterna === false;
    let origen = vals.origen || "";
    if (esAutorep) {
      const src = lotsAutoRep.find(x => x.value === vals.autoRepLot);
      if (!src) { toast("Selecciona el lot d'origen d'autoreposició ❌", "alerta"); return; }
      origen = src.origen;
      const { error: sErr } = await supabase.from("sortides").insert({ lot_id: vals.autoRepLot, data: vals.data, caps, pes_kg: pesKg, tipus_desti: "lot", desti: (granja?.nom || "") + " / " + (lot?.nom || "") + " (Auto)" });
      if (sErr) { toast("Error en registrar la sortida d'origen ❌", "alerta"); return; }
    }
    const { error } = await supabase.from("entrades").insert({ lot_id: lotId, data: vals.data, caps, pes_kg: pesKg, origen });
    if (error) { toast("Error en guardar ❌", "alerta"); return; }
    if (esAutorep) { const newData = await carregarTot(); setData(newData); }
    toast(esAutorep ? "Entrada d'autoreposició i sortida d'origen registrades ✓" : "Entrada registrada ✓"); setModal(null);
  };

  const handleSortida = async vals => {
    if (!vals.data) { toast("Falta la data ❌", "alerta"); return; }
    if (!vals.caps) { toast("Falta el nombre de caps ❌", "alerta"); return; }
    const caps = parseInt(vals.caps);
    let pesKg = parseFloat(vals.pesKg) || 0;
    if (!pesKg && vals.pesPorc && caps > 0) pesKg = Math.round(parseFloat(vals.pesPorc) * caps * 10) / 10;
    if (!pesKg) { toast("Falta el pes: omple pes/porc o pes total ❌", "alerta"); return; }
    // autoRep: la sortida va a la Reposició existent (autoreposició) → entrada automàtica
    let destiLotId = vals.tipusDesti === "lot" ? vals.destiLot : null;
    let deLabel;
    if (vals.tipusDesti === "autoRep") {
      const repLot = (data['mares'] || []).flatMap(g => (g.lots || []).filter(l => l.estat === "obert" && /reposici/i.test(l.nom)).map(l => ({ id: l.id, nom: l.nom, granja: g.nom })))[0];
      if (!repLot) { toast("No s'ha trobat cap lot de Reposició obert ❌", "alerta"); return; }
      destiLotId = repLot.id;
      deLabel = repLot.granja + " / " + repLot.nom + " (Auto)";
    } else {
      deLabel = vals.tipusDesti === "lot" ? lotsPerDesti.find(x => x.value === vals.destiLot)?.label || "" : vals.desti || "";
    }
    const { error } = await supabase.from("sortides").insert({ lot_id: lotId, data: vals.data, caps, pes_kg: pesKg, tipus_desti: vals.tipusDesti, desti: deLabel });
    if (error) { toast("Error en guardar ❌", "alerta"); return; }
    if (destiLotId) {
      const origenNom = (granja?.nom || "") + " / " + (lot?.nom || "");
      await supabase.from("entrades").insert({ lot_id: destiLotId, data: vals.data, caps, pes_kg: pesKg, origen: origenNom });
      const newData = await carregarTot(); setData(newData);
      toast("Sortida registrada i entrada creada al lot destí ✓"); setModal(null);
    } else {
      toast("Sortida registrada ✓"); setModal(null);
    }
    const nouFaseMap = { nouTransicio: "transicio", nouPreengreix: "preengreix", nouEngreix: "engreix", nouMares: "mares" };
    if (nouFaseMap[vals.tipusDesti]) {
      const faseDesti = nouFaseMap[vals.tipusDesti];
      setSortidaPendent({ data: vals.data, caps, pesKg, origenNom: (granja?.nom || "") + " / " + (lot?.nom || ""), faseDesti, parentLotId: lotId });
    }
  };

  const handleBaixa = async vals => {
    if (!vals.data || !vals.caps || parseInt(vals.caps) < 1) return;
    const caps = parseInt(vals.caps);
    let pesKg = parseFloat(vals.pesKg) || 0;
    if (!pesKg && vals.pesPorc && caps > 0) pesKg = Math.round(parseFloat(vals.pesPorc) * caps * 10) / 10;
    const { error } = await supabase.from("baixes").insert({ lot_id: lotId, data: vals.data, caps, causa: vals.causa || "", pes_kg: pesKg || null });
    if (error) { toast("Error en guardar ❌", "alerta"); return; }
    toast("Baixa registrada ✓"); setModal(null);
  };

  const handleTractament = async vals => {
    if (!vals.data || !vals.medicament) return;
    const { error } = await supabase.from("tractaments").insert({ lot_id: lotId, data: vals.data, medicament: vals.medicament, recepta: vals.recepta || "", identificacio: vals.identificacio || "Corral infermeria", caps: parseInt(vals.caps) || 0 });
    if (error) { toast("Error en guardar ❌", "alerta"); return; }
    toast("Tractament registrat ✓"); setModal(null);
  };

  const handleNouLot = async vals => {
    if (!vals.nom || !vals.caps) return;
    const { data: lotData, error: lotErr } = await supabase.from("lots").insert({ granja_id: granjaId, nom: vals.nom, fase, estat: "obert", gmd_teoric: parseInt(vals.gmdTeoric) || null }).select().single();
    if (lotErr) { toast("Error en crear lot ❌", "alerta"); return; }
    await supabase.from("entrades").insert({ lot_id: lotData.id, data: vals.data, caps: parseInt(vals.caps), pes_kg: parseFloat(vals.pesKg) || 0, origen: vals.origen || "" });
    const newData = await carregarTot(); setData(newData);
    toast("Lot creat ✓"); setModal(null); setLotId(lotData.id);
  };

  const handleNovaGranja = async vals => {
    if (!vals.nom) return;
    const { data: gData, error } = await supabase.from("granges").insert({ nom: vals.nom, fase }).select().single();
    if (error) { toast("Error en crear granja ❌", "alerta"); return; }
    const newData = await carregarTot(); setData(newData);
    toast("Granja creada ✓"); setModal(null); setGranjaId(gData.id);
  };

  const handleGuardarExplotacio = async (exp) => {
    const payload = { nom: exp.nom, te_mares: !!exp.te_mares, te_transicio: !!exp.te_transicio, te_preengreix: !!exp.te_preengreix, te_engreix: !!exp.te_engreix };
    const { error } = exp.id
      ? await supabase.from("explotacions").update(payload).eq("id", exp.id)
      : await supabase.from("explotacions").insert(payload);
    if (error) { toast("Error en desar la configuració ❌", "alerta"); return; }
    const newData = await carregarTot(); setData(newData);
    toast("Configuració desada ✓");
  };
  const handleEliminarExplotacio = async (id) => {
    const { error } = await supabase.from("explotacions").delete().eq("id", id);
    if (error) { toast("Error en eliminar ❌", "alerta"); return; }
    const newData = await carregarTot(); setData(newData);
    toast("Granja eliminada de la configuració");
  };

  // Crea un usuari (treballador) sense alterar la sessió de l'administrador
  const handleCrearUsuari = async ({ email, password }) => {
    if (!esAdmin) { toast("Només un administrador pot crear usuaris ❌", "alerta"); return false; }
    const correu = (email || "").trim().toLowerCase();
    if (!correu || !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(correu)) { toast("Correu no vàlid ❌", "alerta"); return false; }
    if (!password || password.length < 6) { toast("La contrasenya ha de tenir almenys 6 caràcters ❌", "alerta"); return false; }
    const client = crearClientAlta();
    const { data: res, error } = await client.auth.signUp({ email: correu, password });
    if (error) { toast("Error: " + error.message, "alerta"); return false; }
    if (res && res.user && !res.session) {
      toast("Usuari creat. Cal confirmar el correu abans d'entrar ✓");
      return true;
    }
    toast("Usuari creat ✓ Ja pot entrar");
    return true;
  };

  const handleTancarLot = async () => {
    if (stats && stats.cap !== 0) {
      toast("No es pot tancar: queden " + stats.cap + " caps. Ha de ser 0 ❌", "alerta");
      return;
    }
    await supabase.from("lots").update({ estat: "tancat" }).eq("id", lotId);
    setConfirmTancar(false); toast("Lot tancat ✓");
  };

  const handleReobrirLot = async () => {
    const { error } = await supabase.from("lots").update({ estat: "obert" }).eq("id", lotId);
    if (error) { toast("Error en reobrir el lot ❌", "alerta"); return; }
    toast("Lot reobert ✓");
  };

  const handleEditarLot = async vals => {
    if (!vals.nom) return;
    await supabase.from("lots").update({ nom: vals.nom, gmd_teoric: parseInt(vals.gmdTeoric) || null }).eq("id", lotId);
    const newData = await carregarTot(); setData(newData);
    toast("Lot actualitzat ✓"); setModal(null);
  };

  const handleEditarEntrada = async vals => {
    if (!vals.caps) return;
    const caps = parseInt(vals.caps);
    let pesKg = parseFloat(vals.pesKg) || 0;
    if (!pesKg && vals.pesPorc && caps > 0) pesKg = Math.round(parseFloat(vals.pesPorc) * caps * 10) / 10;
    await supabase.from("entrades").update({ data: vals.data || editantEntrada.data, caps, pes_kg: pesKg }).eq("id", editantEntrada.id);
    const newData = await carregarTot(); setData(newData);
    toast("Entrada actualitzada ✓"); setModal(null); setEditantEntrada(null);
  };

  const handleEliminarEntrada = async () => {
    await supabase.from("entrades").delete().eq("id", editantEntrada.id);
    const newData = await carregarTot(); setData(newData);
    toast("Entrada eliminada ✓"); setModal(null); setEditantEntrada(null);
  };

  const handleEditarBaixa = async vals => {
    if (!vals.data || !vals.caps || parseInt(vals.caps) < 1) return;
    const caps = parseInt(vals.caps);
    let pesKg = parseFloat(vals.pesKg) || 0;
    if (!pesKg && vals.pesPorc && caps > 0) pesKg = Math.round(parseFloat(vals.pesPorc) * caps * 10) / 10;
    await supabase.from("baixes").update({ data: vals.data, caps, causa: vals.causa || "", pes_kg: pesKg || null }).eq("id", editantBaixa.id);
    const newData = await carregarTot(); setData(newData);
    toast("Baixa actualitzada ✓"); setModal(null); setEditantBaixa(null);
  };

  const handleEliminarBaixa = async () => {
    await supabase.from("baixes").delete().eq("id", editantBaixa.id);
    const newData = await carregarTot(); setData(newData);
    toast("Baixa eliminada ✓"); setModal(null); setEditantBaixa(null);
  };

  const handleEditarSortida = async vals => {
    if (!vals.data || !vals.caps || parseInt(vals.caps) < 1) return;
    const caps = parseInt(vals.caps);
    let pesKg = parseFloat(vals.pesKg) || 0;
    if (!pesKg && vals.pesPorc && caps > 0) pesKg = Math.round(parseFloat(vals.pesPorc) * caps * 10) / 10;
    await supabase.from("sortides").update({ data: vals.data, caps, pes_kg: pesKg }).eq("id", editantSortida.id);
    const newData = await carregarTot(); setData(newData);
    toast("Sortida actualitzada ✓"); setModal(null); setEditantSortida(null);
  };

  const handleEliminarSortida = async () => {
    await supabase.from("sortides").delete().eq("id", editantSortida.id);
    const newData = await carregarTot(); setData(newData);
    toast("Sortida eliminada ✓"); setModal(null); setEditantSortida(null);
  };

  const handleEditarTractament = async vals => {
    if (!vals.data || !vals.medicament) return;
    await supabase.from("tractaments").update({ data: vals.data, medicament: vals.medicament, recepta: vals.recepta || "", identificacio: vals.identificacio || "Corral infermeria", caps: parseInt(vals.caps) || 0 }).eq("id", editantTractament.id);
    const newData = await carregarTot(); setData(newData);
    toast("Tractament actualitzat ✓"); setModal(null); setEditantTractament(null);
  };

  const handleEliminarTractament = async () => {
    await supabase.from("tractaments").delete().eq("id", editantTractament.id);
    const newData = await carregarTot(); setData(newData);
    toast("Tractament eliminat ✓"); setModal(null); setEditantTractament(null);
  };

  const handleGuardarDesmamats = async ({ granja, data: dataDes, garrins }) => {
    const { data: rec, error } = await supabase.from("desmamats").insert({ granja, data: dataDes, garrins }).select().single();
    if (error) { toast("Error en guardar ❌", "alerta"); return null; }
    const newData = await carregarTot(); setData(newData);
    toast("Desmamada guardada ✓");
    return rec?.id || null;
  };

  const handleCrearLotFromDesmamats = async ({ desmamatsId, nomLot, granjaDestiId, totalGarrins, data: dataDes, pesKg }) => {
    const { data: lotData, error: lotErr } = await supabase.from("lots")
      .insert({ granja_id: granjaDestiId, nom: nomLot, fase: "transicio", estat: "obert" })
      .select().single();
    if (lotErr) { toast("Error en crear lot ❌", "alerta"); return; }
    await supabase.from("entrades").insert({ lot_id: lotData.id, data: dataDes, caps: totalGarrins, pes_kg: parseFloat(pesKg) || 0, origen: "Desmamats" });
    await supabase.from("desmamats").update({ lot_id: lotData.id }).eq("id", desmamatsId);
    const newData = await carregarTot(); setData(newData);
    toast("Lot de Transició creat! 🐣");
  };

  // ── Detall lot ─────────────────────────────────────────────────────────
  const LotDetall = () => {
    if (!lot || !stats) return null;
    const als = detectarAlertes(lot, granja.nom, fase);
    const hc = heatColor(stats.pct);
    const tracts = lot.tractaments || [];
    return (
      <div style={{ flex: 1, overflowY: "auto", paddingBottom: 80 }}>
        <div style={{ padding: "12px 16px 0" }}>
          <button onClick={() => setLotId(null)} style={{ border: "none", background: "transparent", fontSize: 13, color: fc.color, padding: "0 0 8px", cursor: "pointer" }}>← {granja.nom}</button>
          <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", marginBottom: 4 }}>
            <div style={{ display: "flex", alignItems: "center", gap: 8 }}>
              <div style={{ fontSize: 20, fontWeight: 700 }}>{lot.nom}</div>
              {lot.estat === "obert" && <button onClick={() => setModal("editarLot")} style={{ border: "none", background: "transparent", color: "#bbb", fontSize: 14, cursor: "pointer", padding: 0 }} title="Editar lot">✏️</button>}
            </div>
            <span style={{ fontSize: 12, background: bdg(lot.estat).bg, color: bdg(lot.estat).color, borderRadius: 8, padding: "3px 10px" }}>{bdg(lot.estat).text}</span>
          </div>
          <div style={{ fontSize: 13, color: "#888", marginBottom: 12 }}>{fc.emoji} {fc.label} · {stats.die} dies actius</div>
        </div>
        {als.map((a, i) => (
          <div key={i} style={{ margin: "0 12px 10px", background: a.nivell === "alerta" ? "#FCEBEB" : "#FAEEDA", border: `1px solid ${a.nivell === "alerta" ? "#F7C1C1" : "#FAC775"}`, borderRadius: 12, padding: "12px 14px", display: "flex", gap: 10, alignItems: "flex-start" }}>
            <span style={{ fontSize: 20 }}>{a.nivell === "alerta" ? "🔴" : "🟡"}</span>
            <div><div style={{ fontWeight: 600, fontSize: 13, color: a.nivell === "alerta" ? "#A32D2D" : "#633806" }}>{a.msg}</div><div style={{ fontSize: 12, color: "#777", marginTop: 2 }}>{a.detall}</div></div>
          </div>
        ))}
        <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 10, padding: "0 12px 12px" }}>
          {(() => {
            const pe = pesEstimatLot(lot, gmdRefFase);
            return [{ lbl: "Caps actuals", val: stats.cap, col: "#378ADD" }, { lbl: "% Mortalitat", val: stats.pct + "%", col: hc.color, bg: hc.bg }, { lbl: "Caps entrats", val: stats.tCE, col: "#1D9E75" }, { lbl: "Baixes", val: stats.tB, col: "#E24B4A" }, { lbl: "Caps sortits", val: stats.tCS, col: "#BA7517" }, { lbl: "Dies actius", val: stats.die, col: "#7F77DD" }, ...(pe ? [{ lbl: pe.font === "estimat" ? "Pes estimat/porc" : "Pes teòric/porc", val: "~" + Math.round(pe.perPorc) + " kg", col: "#ec4899", title: `GMD ${pe.font} ${pe.gmd} g/dia · entrada ${stats.pem} kg` }] : []), ...(pe && stats.cap > 0 ? [{ lbl: "Pes estimat total", val: "~" + Math.round(pe.perPorc * stats.cap).toLocaleString() + " kg", col: "#db2777" }] : []), ...(stats.gmd ? [{ lbl: "GMD real", val: stats.gmd + "g", col: "#0F6E56" }] : []), ...(stats.gKg ? [{ lbl: "Guany/cap", val: stats.gKg + " kg", col: "#1D9E75" }] : [])];
          })().map(({ lbl, val, col, bg, title }) => {
            const fosc = col === "#fff";
            return (
            <div key={lbl} title={title || ""} style={{ background: bg || "var(--color-background-secondary)", borderRadius: 14, padding: "14px", borderLeft: fosc ? "none" : "4px solid " + col }}>
              <div style={{ fontSize: 11, color: fosc ? "rgba(255,255,255,0.75)" : "#888", marginBottom: 4 }}>{lbl}</div>
              <div style={{ fontSize: 22, fontWeight: 700, color: col }}>{val}</div>
            </div>
            );
          })}
        </div>
        <div style={{ display: "flex", borderBottom: "1px solid #f0f0f0", margin: "0 12px", overflowX: "auto" }}>
          {[["resum", "Resum"], ["entrades", "Entrades (" + lot.entrades.length + ")"], ["sortides", "Sortides (" + lot.sortides.length + ")"], ["baixes", "Baixes (" + stats.tB + ")"], ["tractaments", "Tractaments (" + tracts.length + ")"]].map(([k, lbl]) => (
            <button key={k} onClick={() => setTabLot(k)} style={{ border: "none", background: "transparent", borderBottom: tabLot === k ? "3px solid " + fc.color : "3px solid transparent", padding: "10px 14px", cursor: "pointer", fontSize: 13, fontWeight: tabLot === k ? 600 : 400, color: tabLot === k ? fc.color : "#888", whiteSpace: "nowrap" }}>{lbl}</button>
          ))}
        </div>
        <div style={{ padding: "12px 12px 0" }}>
          {tabLot === "resum" && (
            <div>
              {lot.entrades.map((e, i) => (<div key={e.id} style={{ background: "var(--color-background-secondary)", borderRadius: 12, padding: "12px 14px", marginBottom: 8 }}><div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 4 }}><span style={{ fontWeight: 600, fontSize: 14 }}>Entrada {i + 1}</span><div style={{ display: "flex", alignItems: "center", gap: 8 }}><span style={{ fontSize: 12, color: "#888" }}>{e.data}</span>{lot.estat === "obert" && <button onClick={() => { setEditantEntrada(e); setModal("editarEntrada"); }} style={{ border: "none", background: "transparent", color: "#bbb", fontSize: 14, cursor: "pointer", padding: 0 }} title="Editar">✏️</button>}</div></div><div style={{ fontSize: 13, color: "#555" }}>{e.caps} caps · {e.pesKg > 0 ? `${e.pesKg.toLocaleString()} kg · ${(e.pesKg / e.caps).toFixed(1)} kg/cap` : <span style={{ color: "#f59e0b", fontWeight: 600 }}>Pes pendent ⚠️</span>}</div>{e.origen && <div style={{ fontSize: 12, color: "#888", marginTop: 3 }}>📦 {e.origen}</div>}</div>))}
              {lot.sortides.map((e, i) => (<div key={e.id} style={{ background: "var(--color-background-secondary)", borderRadius: 12, padding: "12px 14px", marginBottom: 8 }}><div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 4 }}><span style={{ fontWeight: 600, fontSize: 14 }}>Sortida {i + 1}</span><span style={{ fontSize: 12, color: "#888" }}>{e.data}</span></div><div style={{ fontSize: 13, color: "#555" }}>{e.caps} caps · {e.pesKg.toLocaleString()} kg · {(e.pesKg / e.caps).toFixed(1)} kg/cap</div>{e.desti && <div style={{ fontSize: 12, color: "#888", marginTop: 3 }}>📍 {e.desti}</div>}</div>))}
              {lot.baixes.length > 0 && <div style={{ background: "#FFF5F5", borderRadius: 12, padding: "12px 14px", marginBottom: 8 }}><div style={{ fontWeight: 600, fontSize: 14, marginBottom: 6, color: "#E24B4A" }}>Baixes ({stats.tB} caps)</div>{lot.baixes.slice(-3).map(b => (<div key={b.id} style={{ fontSize: 13, color: "#555", padding: "4px 0", borderBottom: "1px solid #FFE0E0" }}>{b.data} · {b.caps} caps{b.causa ? " · " + b.causa : ""}</div>))}{lot.baixes.length > 3 && <div style={{ fontSize: 12, color: "#888", marginTop: 4 }}>+{lot.baixes.length - 3} més</div>}</div>}
              {tracts.length > 0 && <div style={{ background: "#F0F4FF", borderRadius: 12, padding: "12px 14px", marginBottom: 8 }}><div style={{ fontWeight: 600, fontSize: 14, marginBottom: 6, color: "#1A4DB0" }}>Tractaments ({tracts.length})</div>{tracts.slice(-2).map(t => (<div key={t.id} style={{ fontSize: 13, color: "#555", padding: "4px 0", borderBottom: "1px solid #D0DCFF" }}>💊 {t.data} · {t.medicament}</div>))}{tracts.length > 2 && <div style={{ fontSize: 12, color: "#888", marginTop: 4 }}>+{tracts.length - 2} més</div>}</div>}
            </div>
          )}
          {tabLot === "entrades" && lot.entrades.map((e, i) => (<div key={e.id} style={{ background: "var(--color-background-secondary)", borderRadius: 12, padding: "14px", marginBottom: 8 }}><div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 4 }}><span style={{ fontWeight: 600 }}>Entrada {i + 1}</span><div style={{ display: "flex", alignItems: "center", gap: 8 }}><span style={{ fontSize: 12, color: "#888" }}>{e.data}</span>{lot.estat === "obert" && <button onClick={() => { setEditantEntrada(e); setModal("editarEntrada"); }} style={{ border: "none", background: "transparent", color: "#aaa", fontSize: 15, cursor: "pointer", padding: "0 2px" }} title="Editar entrada">✏️</button>}</div></div><div style={{ fontSize: 14, fontWeight: 500, marginBottom: 2 }}>{e.caps} caps</div><div style={{ fontSize: 13, color: "#555" }}>{e.pesKg > 0 ? `${e.pesKg.toLocaleString()} kg · ${(e.pesKg / e.caps).toFixed(1)} kg/cap` : <span style={{ color: "#f59e0b" }}>Pes pendent</span>}</div>{e.origen && <div style={{ fontSize: 12, color: "#888", marginTop: 4 }}>📦 {e.origen}</div>}</div>))}
          {tabLot === "sortides" && (lot.sortides.length === 0 ? <div style={{ textAlign: "center", padding: "32px 0", color: "#aaa", fontSize: 14 }}>Sense sortides</div> : lot.sortides.map((e, i) => (<div key={e.id} style={{ background: "var(--color-background-secondary)", borderRadius: 12, padding: "14px", marginBottom: 8 }}><div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 4 }}><span style={{ fontWeight: 600 }}>Sortida {i + 1}</span><div style={{ display: "flex", alignItems: "center", gap: 8 }}><span style={{ fontSize: 12, color: "#888" }}>{e.data}</span>{lot.estat === "obert" && <button onClick={() => { setEditantSortida(e); setModal("editarSortida"); }} style={{ border: "none", background: "transparent", color: "#aaa", fontSize: 15, cursor: "pointer", padding: "0 2px" }} title="Editar o eliminar sortida">✏️</button>}</div></div><div style={{ fontSize: 14, fontWeight: 500, marginBottom: 2 }}>{e.caps} caps</div><div style={{ fontSize: 13, color: "#555" }}>{e.pesKg.toLocaleString()} kg · {(e.pesKg / e.caps).toFixed(1)} kg/cap</div>{e.desti && <div style={{ fontSize: 12, color: "#888", marginTop: 4 }}>📍 {e.desti}</div>}</div>)))}
          {tabLot === "baixes" && (lot.baixes.length === 0 ? <div style={{ textAlign: "center", padding: "32px 0", color: "#aaa", fontSize: 14 }}>Sense baixes</div> : [...lot.baixes].reverse().map(b => (<div key={b.id} style={{ background: "#FFF5F5", borderRadius: 12, padding: "14px", marginBottom: 8 }}><div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 4 }}><span style={{ fontWeight: 600, color: "#E24B4A" }}>{b.caps} cap{b.caps > 1 ? "s" : ""}{b.pesKg > 0 ? " · " + b.pesKg.toLocaleString() + " kg" : ""}</span><div style={{ display: "flex", alignItems: "center", gap: 8 }}><span style={{ fontSize: 12, color: "#888" }}>{b.data}</span>{lot.estat === "obert" && <button onClick={() => { setEditantBaixa(b); setModal("editarBaixa"); }} style={{ border: "none", background: "transparent", color: "#bbb", fontSize: 15, cursor: "pointer", padding: "0 2px" }} title="Editar o eliminar baixa">✏️</button>}</div></div>{b.pesKg > 0 && b.caps > 0 && <div style={{ fontSize: 12, color: "#888", marginBottom: 2 }}>{(b.pesKg / b.caps).toFixed(1)} kg/animal</div>}{b.causa && <div style={{ fontSize: 13, color: "#555" }}>Causa: {b.causa}</div>}</div>)))}
          {tabLot === "tractaments" && (tracts.length === 0 ? <div style={{ textAlign: "center", padding: "32px 0", color: "#aaa", fontSize: 14 }}>Sense tractaments</div> : [...tracts].reverse().map(t => (<div key={t.id} style={{ background: "#F0F4FF", borderRadius: 12, padding: "14px", marginBottom: 8, border: "1px solid #D0DCFF" }}><div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 6 }}><span style={{ fontWeight: 700, fontSize: 14, color: "#1A4DB0" }}>💊 {t.medicament}</span><div style={{ display: "flex", alignItems: "center", gap: 8 }}><span style={{ fontSize: 12, color: "#888" }}>{t.data}</span>{lot.estat === "obert" && <button onClick={() => { setEditantTractament(t); setModal("editarTractament"); }} style={{ border: "none", background: "transparent", color: "#aaa", fontSize: 15, cursor: "pointer", padding: "0 2px" }} title="Editar o eliminar tractament">✏️</button>}</div></div>{t.recepta && <div style={{ fontSize: 12, color: "#555", marginBottom: 3 }}>📋 Recepta: <strong>{t.recepta}</strong></div>}<div style={{ fontSize: 12, color: "#555" }}>🐷 {t.identificacio}{t.caps > 0 ? " (" + t.caps + " caps)" : ""}</div></div>)))}
        </div>
        {lot.estat === "obert" && (
          <div style={{ padding: "16px 12px", display: "flex", flexDirection: "column", gap: 10 }}>
            <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 10 }}>
              <button onClick={() => setModal("entrada")} style={{ padding: "14px", background: fc.bgLight, border: "none", borderRadius: 14, fontSize: 15, fontWeight: 600, color: fc.colorDark, cursor: "pointer" }}>+ Entrada</button>
              <button onClick={() => setModal("sortida")} style={{ padding: "14px", background: "#EEF4FF", border: "none", borderRadius: 14, fontSize: 15, fontWeight: 600, color: "#1A4DB0", cursor: "pointer" }}>+ Sortida</button>
            </div>
            <button onClick={() => setModal("baixa")} style={{ padding: "14px", background: "#FFF0F0", border: "none", borderRadius: 14, fontSize: 15, fontWeight: 600, color: "#C0392B", cursor: "pointer" }}>+ Registrar baixa</button>
            <button onClick={() => setModal("tractament")} style={{ padding: "14px", background: "#EEF4FF", border: "none", borderRadius: 14, fontSize: 15, fontWeight: 600, color: "#1A4DB0", cursor: "pointer" }}>+ Registrar tractament</button>
            <button onClick={() => setConfirmTancar(true)} style={{ padding: "13px", background: "transparent", border: "1.5px solid #E24B4A", borderRadius: 14, fontSize: 14, color: "#E24B4A", cursor: "pointer" }}>Tancar lot</button>
          </div>
        )}
        {lot.estat === "tancat" && (
          <div style={{ padding: "16px 12px" }}>
            <button onClick={handleReobrirLot} style={{ width: "100%", padding: "14px", background: "rgba(29,158,117,0.08)", border: "1.5px solid #1D9E75", borderRadius: 14, fontSize: 15, fontWeight: 600, color: "#1D9E75", cursor: "pointer" }}>🔓 Reobrir lot</button>
            <div style={{ fontSize: 12, color: "#94a3b8", marginTop: 8, textAlign: "center" }}>Torna a obrir el lot per afegir moviments (p. ex. una sortida oblidada cap a reposició).</div>
          </div>
        )}
      </div>
    );
  };

  const LlistaLots = () => (
    <div style={{ flex: 1, overflowY: "auto", paddingBottom: 80 }}>
      <div style={{ padding: "12px 16px 8px" }}>
        {granjaId ? <><button onClick={() => setGranjaId(null)} style={{ border: "none", background: "transparent", fontSize: 13, color: fc.color, padding: "0 0 6px", cursor: "pointer" }}>← Totes les granges</button><div style={{ fontSize: 20, fontWeight: 700 }}>{granja?.nom}</div></> : <div style={{ fontSize: 20, fontWeight: 700 }}>Granges</div>}
      </div>
      {!granjaId && granges.map(g => {
        const lotsO = g.lots.filter(l => l.estat === "obert").length;
        const alsG = g.lots.flatMap(l => detectarAlertes(l, g.nom, fase));
        const critG = alsG.some(a => a.nivell === "alerta"); const avisG = alsG.some(a => a.nivell === "avis");
        return (<div key={g.id} style={{ margin: "0 12px 10px", background: "var(--color-background-secondary)", borderRadius: 16, padding: "16px", boxShadow: "var(--shadow-sm)", border: "1.5px solid " + (critG ? "#F7C1C1" : avisG ? "#FAC775" : "transparent") }}>
          <div onClick={() => setGranjaId(g.id)} style={{ cursor: "pointer" }}>
            <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 6 }}>
              <div style={{ fontWeight: 700, fontSize: 16 }}>{g.nom}</div>
              <div style={{ display: "flex", gap: 6, alignItems: "center" }}>
                {critG && <span style={{ fontSize: 11, background: "#FCEBEB", color: "#A32D2D", borderRadius: 8, padding: "2px 8px", fontWeight: 600 }}>ALERTA</span>}
                {!critG && avisG && <span style={{ fontSize: 11, background: "#FAEEDA", color: "#633806", borderRadius: 8, padding: "2px 8px", fontWeight: 600 }}>AVÍS</span>}
              </div>
            </div>
            <div style={{ fontSize: 13, color: "#888" }}>{g.lots.length} lots · {lotsO} obert{lotsO !== 1 ? "s" : ""}</div>
          </div>
          <div style={{ marginTop: 10, display: "flex", justifyContent: "flex-end" }}>
            <button onClick={e => { e.stopPropagation(); setConfirmarEliminar({ tipus: "granja", id: g.id, nom: g.nom }); }} style={{ border: "none", background: "transparent", color: "#ccc", fontSize: 18, cursor: "pointer", padding: "2px 6px" }} title="Eliminar granja">🗑️</button>
          </div>
        </div>);
      })}
      {granjaId && granja && granja.lots.length > 0 && (() => {
        const opcions = [["antiguitat", "Antiguitat"], ["mortalitat", "Mortalitat"], ["pesteoric", "Pes estimat"], ["nom", "Nom"], ["caps", "Caps"]];
        return (
          <div style={{ display: "flex", gap: 6, flexWrap: "wrap", padding: "0 12px 10px", alignItems: "center" }}>
            <span style={{ fontSize: 11, color: "#94a3b8", fontWeight: 600 }}>Ordena:</span>
            {opcions.map(([k, lbl]) => {
              const actiu = ordreLots === k;
              return <button key={k} onClick={() => setOrdreLots(k)} style={{ fontSize: 11, fontWeight: actiu ? 700 : 500, color: actiu ? fc.colorDark : "#64748b", background: actiu ? fc.bgLight : "#f8fafc", border: "1px solid " + (actiu ? fc.color + "55" : "#e2e8f0"), borderRadius: 16, padding: "4px 11px", cursor: "pointer" }}>{lbl}</button>;
            })}
          </div>
        );
      })()}
      {granjaId && granja && [...granja.lots].sort((a, b) => {
        const ac = a.estat === "tancat" ? 1 : 0, bc = b.estat === "tancat" ? 1 : 0;
        if (ac !== bc) return ac - bc; // tancats sempre al final
        if (ordreLots === "mortalitat") return calcStats(b).pct - calcStats(a).pct;
        if (ordreLots === "pesteoric") { const pa = pesEstimatLot(a, gmdRefFase)?.perPorc ?? null, pb = pesEstimatLot(b, gmdRefFase)?.perPorc ?? null; if (pa == null && pb == null) return 0; if (pa == null) return 1; if (pb == null) return -1; return pb - pa; }
        if (ordreLots === "nom") return String(a.nom).localeCompare(String(b.nom));
        if (ordreLots === "caps") return calcStats(b).cap - calcStats(a).cap;
        return dataIniciLot(b).localeCompare(dataIniciLot(a)); // antiguitat: més noves primer, més velles al final
      }).map(l => {
        const st = calcStats(l); const hc = heatColor(st.pct); const b = bdg(l.estat);
        const als = detectarAlertes(l, granja.nom, fase);
        const crit = als.some(a => a.nivell === "alerta"); const avis = als.some(a => a.nivell === "avis");
        const vor = l.estat === "tancat" ? "#cbd5e1" : vorColorMort(st.pct);
        const pe = pesEstimatLot(l, gmdRefFase);
        return (<div key={l.id} style={{ margin: "0 12px 10px", background: "var(--color-background-secondary)", borderRadius: 16, padding: "16px", border: "2px solid " + vor }}>
          <div onClick={() => { setLotId(l.id); setTabLot("resum"); }} style={{ cursor: "pointer" }}>
            <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 6 }}>
              <div style={{ fontWeight: 700, fontSize: 16 }}>{l.nom}</div>
              <div style={{ display: "flex", gap: 6, alignItems: "center" }}>
                {crit && <span style={{ fontSize: 11, background: "#FCEBEB", color: "#A32D2D", borderRadius: 8, padding: "2px 8px", fontWeight: 600 }}>ALERTA</span>}
                {!crit && avis && <span style={{ fontSize: 11, background: "#FAEEDA", color: "#633806", borderRadius: 8, padding: "2px 8px", fontWeight: 600 }}>AVÍS</span>}
                <span style={{ fontSize: 11, background: b.bg, color: b.color, borderRadius: 8, padding: "3px 10px" }}>{b.text}</span>
              </div>
            </div>
            <div style={{ display: "flex", gap: 14, fontSize: 12, color: "#94a3b8", marginBottom: 10 }}><span>🐷 {st.tCE} entrats</span><span>📅 {st.die} dies</span><span>📉 {st.tB} baixes</span></div>
            <div style={{ display: "flex", alignItems: "flex-end", justifyContent: "space-between", gap: 10 }}>
              <div>
                <div style={{ fontSize: 28, fontWeight: 800, color: "#0f172a", lineHeight: 1 }}>{st.cap.toLocaleString()}</div>
                <div style={{ fontSize: 11, color: "#94a3b8", marginTop: 2 }}>caps actuals</div>
              </div>
              <div style={{ display: "flex", flexDirection: "column", alignItems: "flex-end", gap: 6 }}>
                <span style={{ background: hc.bg, color: hc.color, borderRadius: 8, padding: "3px 11px", fontWeight: 700, fontSize: 13 }}>Mort. {st.pct}%</span>
                {pe && <span style={{ background: "#fdf2f8", color: "#9d174d", borderRadius: 8, padding: "3px 11px", fontWeight: 700, fontSize: 13 }} title={`GMD ${pe.font} ${pe.gmd} g/dia · pes entrada ${st.pem} kg/cap`}>⚖️ ~{Math.round(pe.perPorc)} kg/cap{st.cap > 0 ? " · " + Math.round(pe.perPorc * st.cap).toLocaleString() + " kg" : ""}</span>}
              </div>
            </div>
            {pe && pe.font === "estimat" && <div style={{ fontSize: 10, color: "#cbd5e1", marginTop: 4 }}>Pes estimat amb el GMD mitjà dels lots tancats d'aquesta fase</div>}
            <MiniGraficBaixes lot={l} color={fc.color} />
          </div>
          <div style={{ marginTop: 10, display: "flex", justifyContent: "flex-end" }}>
            <button onClick={e => { e.stopPropagation(); setConfirmarEliminar({ tipus: "lot", id: l.id, nom: l.nom }); }} style={{ border: "none", background: "transparent", color: "#ccc", fontSize: 18, cursor: "pointer", padding: "2px 6px" }} title="Eliminar lot">🗑️</button>
          </div>
        </div>);
      })}
      {granjaId && <div style={{ padding: "4px 12px" }}><button onClick={() => setModal("nouLot")} style={{ width: "100%", padding: "14px", background: fc.bgLight, border: "1.5px dashed " + fc.color, borderRadius: 14, fontSize: 15, fontWeight: 600, color: fc.colorDark, cursor: "pointer" }}>+ Nou lot</button></div>}
      {!granjaId && <div style={{ padding: "4px 12px" }}><button onClick={() => setModal("novaGranja")} style={{ width: "100%", padding: "14px", background: "var(--color-background-secondary)", border: "1.5px dashed #ccc", borderRadius: 14, fontSize: 15, fontWeight: 500, color: "#888", cursor: "pointer" }}>+ Nova granja</button></div>}
    </div>
  );

  const VistaGlobal = () => {
    const tots = lotsActius;
    const tCap = tots.reduce((s, l) => s + calcStats(l).cap, 0);
    const tBx = tots.reduce((s, l) => s + calcStats(l).tB, 0);
    const avgM = tots.length > 0 ? (tots.reduce((s, l) => s + calcStats(l).pct, 0) / tots.length).toFixed(1) : 0;
    return (
      <div style={{ flex: 1, overflowY: "auto", padding: "12px 12px 80px" }}>
        <div style={{ fontSize: 18, fontWeight: 700, marginBottom: 4 }}>Resum global</div>
        <div style={{ fontSize: 13, color: "#888", marginBottom: 14 }}>{fc.emoji} Fase {fc.label} · {tots.length} lots actius</div>
        <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 10, marginBottom: 16 }}>
          {[["Lots actius", tots.length, fc.color], ["Caps totals", tCap.toLocaleString(), "#1D9E75"], ["Baixes totals", tBx, "#E24B4A"], ["Mort. mitjana", avgM + "%", "#BA7517"]].map(([lbl, val, col]) => (
            <div key={lbl} style={{ background: "var(--color-background-secondary)", borderRadius: 14, padding: "14px", borderLeft: "4px solid " + col }}><div style={{ fontSize: 11, color: "#888", marginBottom: 4 }}>{lbl}</div><div style={{ fontSize: 22, fontWeight: 700, color: col }}>{val}</div></div>
          ))}
        </div>
        {tots.sort((a, b) => calcStats(b).pct - calcStats(a).pct).map(l => {
          const st = calcStats(l); const hc = heatColor(st.pct);
          const crit = detectarAlertes(l, l._gnom, fase).some(a => a.nivell === "alerta");
          return (<div key={l.id} onClick={() => goLot(l._gid, l.id)} style={{ background: "var(--color-background-secondary)", borderRadius: 14, padding: "14px", marginBottom: 8, cursor: "pointer", border: "1.5px solid " + (crit ? "#F7C1C1" : "transparent") }}>
            <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 4 }}>
              <div><span style={{ fontWeight: 600, fontSize: 14 }}>{l.nom}</span><span style={{ fontSize: 12, color: "#888", marginLeft: 8 }}>{l._gnom}</span></div>
              <span style={{ background: hc.bg, color: hc.color, borderRadius: 8, padding: "4px 12px", fontWeight: 700, fontSize: 14 }}>{st.pct}%</span>
            </div>
            <div style={{ fontSize: 13, color: "#888" }}>{st.cap} caps · {st.die} dies · {st.tB} baixes{crit ? " 🔴" : ""}</div>
          </div>);
        })}
      </div>
    );
  };

  if (carregant) return (
    <div style={{ height: "100vh", display: "flex", flexDirection: "column", alignItems: "center", justifyContent: "center", background: "#1e293b" }}>
      <div style={{ fontSize: 52, marginBottom: 16 }}>🐷</div>
      <div style={{ fontSize: 16, color: "rgba(255,255,255,0.6)" }}>Carregant dades...</div>
    </div>
  );

  return (
    <div style={{ fontFamily: "var(--font-sans),-apple-system,BlinkMacSystemFont,sans-serif", fontSize: 14, color: "var(--color-text-primary)", display: "flex", flexDirection: "column", height: "100vh", maxWidth: 480, margin: "0 auto", position: "relative", overflow: "hidden" }}>
      <div style={{ position: "fixed", bottom: 80, left: "50%", transform: "translateX(-50%)", zIndex: 300, display: "flex", flexDirection: "column", gap: 6, pointerEvents: "none", width: "90%", maxWidth: 400 }}>
        {toasts.map(t => (<div key={t.id} style={{ background: t.t === "alerta" ? "#FCEBEB" : t.t === "avis" ? "#FAEEDA" : "#1D9E75", color: t.t === "alerta" ? "#A32D2D" : t.t === "avis" ? "#633806" : "#fff", borderRadius: 12, padding: "12px 18px", fontSize: 14, fontWeight: 500, textAlign: "center", boxShadow: "0 4px 20px rgba(0,0,0,0.15)" }}>{t.msg}</div>))}
      </div>
      {nav !== "global" && (
        <div style={{ background: "#fff", borderBottom: "1px solid #e2e8f0", padding: "12px 16px", display: "flex", alignItems: "center", justifyContent: "space-between", flexShrink: 0, boxShadow: "0 2px 8px rgba(0,0,0,0.04)" }}>
          <button onClick={() => setShowFaseMenu(v => !v)} style={{ display: "flex", alignItems: "center", gap: 8, border: "none", background: "var(--color-background-secondary)", borderRadius: 12, padding: "8px 14px", cursor: "pointer" }}>
            <span style={{ fontSize: 18 }}>{fc.emoji}</span>
            <span style={{ fontWeight: 700, fontSize: 15, color: fc.color }}>{fc.label}</span>
            <span style={{ fontSize: 11, color: "#aaa" }}>▼</span>
          </button>
          <button onClick={() => setNav("alertes")} style={{ position: "relative", border: "none", background: nCrit > 0 ? "#FCEBEB" : "var(--color-background-secondary)", borderRadius: 12, padding: "8px 14px", cursor: "pointer", display: "flex", alignItems: "center", gap: 6 }}>
            <span style={{ fontSize: 18 }}>🔔</span>
            {novesAlertes.length > 0 && <span style={{ position: "absolute", top: 4, right: 4, width: 18, height: 18, background: nCrit > 0 ? "#E24B4A" : "#BA7517", color: "#fff", borderRadius: "50%", fontSize: 11, fontWeight: 700, display: "flex", alignItems: "center", justifyContent: "center" }}>{novesAlertes.length}</span>}
          </button>
        </div>
      )}
      {showFaseMenu && (
        <div style={{ position: "absolute", top: 60, left: 12, right: 12, background: "#fff", borderRadius: 16, boxShadow: "0 8px 30px rgba(0,0,0,0.25)", zIndex: 150, padding: 8 }}>
          {Object.values(FASES).map(f => (
            <button key={f.key} onClick={() => { setFase(f.key); setGranjaId(null); setLotId(null); setNav("lots"); setShowFaseMenu(false); }} style={{ width: "100%", display: "flex", alignItems: "center", gap: 14, padding: "14px 16px", border: "none", background: fase === f.key ? f.bgLight : "transparent", borderRadius: 12, cursor: "pointer", marginBottom: 4 }}>
              <span style={{ fontSize: 28 }}>{f.emoji}</span>
              <div style={{ textAlign: "left" }}><div style={{ fontWeight: 700, fontSize: 16, color: fase === f.key ? f.colorDark : "var(--color-text-primary)" }}>{f.label}</div><div style={{ fontSize: 12, color: "#888" }}>{f.pesRang}</div></div>
              {fase === f.key && <span style={{ marginLeft: "auto", color: f.color, fontSize: 18 }}>✓</span>}
            </button>
          ))}
          <div style={{ borderTop: "1px solid #f1f5f9", marginTop: 4, paddingTop: 4 }}>
            <button onClick={() => { setNav("config"); setShowFaseMenu(false); }} style={{ width: "100%", display: "flex", alignItems: "center", gap: 14, padding: "14px 16px", border: "none", background: nav === "config" ? "#e0f2fe" : "transparent", borderRadius: 12, cursor: "pointer" }}>
              <span style={{ fontSize: 28 }}>⚙️</span>
              <div style={{ textAlign: "left" }}><div style={{ fontWeight: 700, fontSize: 16, color: "#0369a1" }}>Configuració</div><div style={{ fontSize: 12, color: "#888" }}>Granges i fases</div></div>
            </button>
          </div>
        </div>
      )}
      <div style={{ flex: 1, overflow: "hidden", display: "flex", flexDirection: "column" }} onClick={() => showFaseMenu && setShowFaseMenu(false)}>
        {nav === "notes" && <PantallaTasques />}
        {nav === "alertes" && <PantallaAlertes data={data} dismissed={dismissed} onDismiss={a => setDismissed(s => new Set([...s, `${a.fase}-${a.granja}-${a.lot}-${a.regla}`]))} onLotClick={a => { const g = (data[a.fase] || []).find(g => g.nom === a.granja); if (g) { setFase(a.fase); setGranjaId(g.id); const l = g.lots.find(l => l.nom === a.lot); if (l) { setLotId(l.id); setTabLot("resum"); setNav("lots"); } } }} />}
        {nav === "global" && <PantallaDashboard data={data} totesAlertes={totesAlertes} dismissed={dismissed} onLotClick={(f, gid, lid) => { setFase(f); if (gid) { setGranjaId(gid); setLotId(lid || null); setTabLot("resum"); } setNav("lots"); }} />}
        {nav === "lots" && !lotId && fase !== "desmamats" && <LlistaLots />}
        {nav === "lots" && !lotId && fase === "desmamats" && <PantallaDesmamats registres={data.desmamats || []} grangesTransicio={data.transicio || []} onGuardar={handleGuardarDesmamats} onCrearLot={handleCrearLotFromDesmamats} toast={toast} explotacionsMares={(data.explotacions || []).filter(e => e.te_mares)} />}
        {nav === "lots" && lotId && fase !== "desmamats" && <LotDetall />}
        {nav === "exportacio" && <PantallaExportacio data={data} onLogout={() => supabase.auth.signOut()} onObrirLot={(f, gid, lid) => { if (f) setFase(f); if (gid) { setGranjaId(gid); setLotId(lid || null); setTabLot("resum"); } setNav("lots"); }} />}
        {nav === "tracabilitat" && <PantallaTracabilitat data={data} onLotClick={(f, gid, lid) => { if (f) setFase(f); if (gid) { setGranjaId(gid); setLotId(lid || null); setTabLot("resum"); } setNav("lots"); }} />}
        {nav === "sip" && <PantallaSIP data={data} toast={toast} />}
        {nav === "config" && <PantallaConfig explotacions={data.explotacions || []} onSave={handleGuardarExplotacio} onDelete={handleEliminarExplotacio} onCrearUsuari={handleCrearUsuari} esAdmin={esAdmin} />}
      </div>
      <div style={{ position: "fixed", bottom: 0, left: "50%", transform: "translateX(-50%)", width: "100%", maxWidth: 480, background: "#fff", borderTop: "1px solid #e2e8f0", display: "flex", zIndex: 100, boxShadow: "0 -4px 16px rgba(0,0,0,0.06)" }}>
        {[["global", "📊", "Inici"], ["lots", "🏠", "Lots"], ["notes", "✅", "Tasques"], ["tracabilitat", "🔗", "Traça"], ["sip", "📋", "SIP"], ["exportacio", "📤", "Exportar"]].map(([k, icon, lbl]) => (
          <button key={k} onClick={() => { setNav(k); if (k === "lots") setLotId(null); }} style={{ flex: 1, padding: "10px 0 14px", border: "none", background: "transparent", cursor: "pointer", display: "flex", flexDirection: "column", alignItems: "center", gap: 3 }}>
            <span style={{ fontSize: 20, position: "relative" }}>{icon}</span>
            <span style={{ fontSize: 10, color: nav === k ? fc.color : "#aaa", fontWeight: nav === k ? 700 : 400 }}>{lbl}</span>
          </button>
        ))}
      </div>

      {modal === "entrada" && <ModalForm title="Nova entrada" confirmLabel="Registrar entrada" confirmColor={fc.color} capsActuals={stats?.tCE}
        fields={[{ key: "data", label: "Data", type: "date", default: TODAY }, { key: "caps", label: "Caps", type: "number", inputMode: "numeric", placeholder: "Nombre de porcs" }, { key: "pesPorc", label: "Pes/porc (kg)", type: "number", inputMode: "decimal", placeholder: "Ex: 6.5" }, { key: "pesKg", label: "Pes total (kg) — opcional si has posat pes/porc", type: "number", inputMode: "decimal" }, { key: "origen", label: "Origen (opcional)", type: "text", placeholder: fase === "transicio" ? "Ex: Maternitat Mas Colell" : fase === "preengreix" ? "Ex: Lot de transició" : "Ex: Proveïdor Germans Puig" }]}
        extraContent={(vals, setVals) => {
          const caps = parseInt(vals.caps) || 0;
          const pp = parseFloat(vals.pesPorc) || 0;
          const pt = parseFloat(vals.pesKg) || 0;
          const esExterna = vals.compraExterna !== false; // per defecte marcat (compra externa)
          return (
            <div>
              {pp > 0 && caps > 0 && !pt && <div style={{ marginBottom: 12, padding: "10px 14px", background: "rgba(29,158,117,0.15)", borderRadius: 10, fontSize: 13, color: "#a0f0d0" }}>→ Pes total calculat: <strong>{(pp * caps).toFixed(1)} kg</strong></div>}
              {pt > 0 && caps > 0 && <div style={{ marginBottom: 12, padding: "10px 14px", background: "rgba(255,255,255,0.07)", borderRadius: 10, fontSize: 13, color: "rgba(255,255,255,0.55)" }}>→ Pes/porc: <strong style={{ color: "rgba(255,255,255,0.85)" }}>{(pt / caps).toFixed(2)} kg/porc</strong></div>}
              {esLotReposicio && <div style={{ marginBottom: 14, background: "rgba(255,255,255,0.05)", borderRadius: 12, padding: "12px 14px", border: "1px solid var(--modal-border)" }}>
                <label style={{ display: "flex", alignItems: "center", gap: 10, cursor: "pointer", fontSize: 14, fontWeight: 600, color: "#fff" }}>
                  <input type="checkbox" checked={esExterna} onChange={e => setVals(v => ({ ...v, compraExterna: e.target.checked }))} style={{ width: 18, height: 18 }} />
                  Compra de granja externa
                </label>
                {!esExterna && <div style={{ marginTop: 12 }}>
                  <label style={{ fontSize: 13, fontWeight: 600, color: "#a0f0d0", display: "block", marginBottom: 7 }}>Són animals d'autoreposició — identifica el lot d'origen</label>
                  <select value={vals.autoRepLot || ""} onChange={e => setVals(v => ({ ...v, autoRepLot: e.target.value }))} style={{ width: "100%", padding: "13px 12px", border: "1.5px solid var(--modal-border)", borderRadius: 12, fontSize: 14, background: "var(--modal-surface)", color: "#fff", boxSizing: "border-box" }}>
                    <option value="" style={{ background: "#293548", color: "#fff" }}>— Selecciona el lot d'origen —</option>
                    {lotsAutoRep.map(o => <option key={o.value} value={o.value} style={{ background: "#293548", color: "#fff" }}>{o.label}</option>)}
                  </select>
                  <div style={{ marginTop: 8, fontSize: 12, color: "rgba(255,255,255,0.5)" }}>Es registrarà també la sortida corresponent del lot d'origen.</div>
                </div>}
              </div>}
            </div>
          );
        }}
        onConfirm={handleEntrada} onCancel={() => setModal(null)} />}

      {modal === "sortida" && <ModalForm title="Nova sortida" confirmLabel="Registrar sortida" confirmColor="#1A4DB0" capsActuals={stats?.cap}
        fields={[{ key: "data", label: "Data", type: "date", default: TODAY }, { key: "caps", label: "Caps", type: "number", inputMode: "numeric" }, { key: "pesPorc", label: "Pes/porc (kg)", type: "number", inputMode: "decimal", placeholder: "Ex: 95.0" }, { key: "pesKg", label: "Pes total (kg) — opcional si has posat pes/porc", type: "number", inputMode: "decimal" }, { key: "tipusDesti", label: "Tipus de destí", type: "select", default: defaultDesti(fase), options: destiOptions(fase) }]}
        extraContent={(vals, setVals) => {
          const caps = parseInt(vals.caps) || 0;
          const pp = parseFloat(vals.pesPorc) || 0;
          const pt = parseFloat(vals.pesKg) || 0;
          return (
            <div>
              {pp > 0 && caps > 0 && !pt && <div style={{ marginBottom: 12, padding: "10px 14px", background: "rgba(29,158,117,0.15)", borderRadius: 10, fontSize: 13, color: "#a0f0d0" }}>→ Pes total calculat: <strong>{(pp * caps).toFixed(1)} kg</strong></div>}
              {pt > 0 && caps > 0 && <div style={{ marginBottom: 12, padding: "10px 14px", background: "rgba(255,255,255,0.07)", borderRadius: 10, fontSize: 13, color: "rgba(255,255,255,0.55)" }}>→ Pes/porc: <strong style={{ color: "rgba(255,255,255,0.85)" }}>{(pt / caps).toFixed(2)} kg/porc</strong></div>}
              {(vals.tipusDesti === "nouTransicio" || vals.tipusDesti === "nouPreengreix" || vals.tipusDesti === "nouEngreix") && <div style={{ marginBottom: 14, background: "rgba(29,158,117,0.15)", borderRadius: 12, padding: "12px 14px", border: "1px solid rgba(29,158,117,0.3)" }}><div style={{ fontSize: 13, color: "#a0f0d0", fontWeight: 600, marginBottom: 4 }}>✨ Flux automàtic</div><div style={{ fontSize: 12, color: "rgba(255,255,255,0.6)" }}>{vals.tipusDesti === "nouTransicio" ? "Podràs crear un nou lot de transició (a aquesta o una altra granja)." : vals.tipusDesti === "nouPreengreix" ? "Podràs crear un nou lot de pre-engreix (a aquesta o una altra granja)." : "Podràs crear un nou lot d'engreix (a aquesta o una altra granja)."}</div></div>}
              {vals.tipusDesti === "lot" && <div style={{ marginBottom: 14 }}><label style={{ fontSize: 15, fontWeight: 600, color: "#fff", display: "block", marginBottom: 7 }}>Lot de destí</label><select value={vals.destiLot || ""} onChange={e => setVals(v => ({ ...v, destiLot: e.target.value }))} style={{ width: "100%", padding: "13px 12px", border: "1.5px solid var(--modal-border)", borderRadius: 12, fontSize: 14, background: "var(--modal-surface)", color: "#fff", boxSizing: "border-box" }}><option value="" style={{ background: "#293548", color: "#fff" }}>— Selecciona —</option>{lotsPerDesti.map(o => <option key={o.value} value={o.value} style={{ background: "#293548", color: "#fff" }}>{o.label}</option>)}</select></div>}
              {(vals.tipusDesti === "escorxador" || vals.tipusDesti === "altre") && <div style={{ marginBottom: 14 }}><label style={{ fontSize: 15, fontWeight: 600, color: "#fff", display: "block", marginBottom: 7 }}>{vals.tipusDesti === "escorxador" ? "Nom escorxador (opcional)" : "Destí (opcional)"}</label><input type="text" value={vals.desti || ""} onChange={e => setVals(v => ({ ...v, desti: e.target.value }))} placeholder={vals.tipusDesti === "escorxador" ? "Ex: Escorxador Girona" : "Ex: Venda directa"} style={{ width: "100%", padding: "13px 12px", border: "1.5px solid var(--modal-border)", borderRadius: 12, fontSize: 15, background: "var(--modal-surface)", color: "#fff", boxSizing: "border-box" }} /></div>}
            </div>
          );
        }}
        onConfirm={handleSortida} onCancel={() => setModal(null)} />}

      {modal === "baixa" && (() => {
        const pe = lot ? pesEstimatLot(lot, gmdRefFase) : null;
        const defPorc = pe ? String(Math.round(pe.perPorc)) : "";
        return <ModalForm title="Registrar baixa" confirmLabel="Confirmar baixa" confirmColor="#C0392B"
          fields={[
            { key: "data", label: "Data", type: "date", default: TODAY },
            { key: "caps", label: "Caps", type: "number", inputMode: "numeric", placeholder: "Quants animals?" },
            { key: "pesPorc", label: "Pes/animal (kg)" + (pe ? " — estimat, editable" : ""), type: "number", inputMode: "decimal", default: defPorc, placeholder: "Ex: 95" },
            { key: "pesKg", label: "Pes total (kg) — opcional si has posat pes/animal", type: "number", inputMode: "decimal" },
            { key: "causa", label: "Causa (opcional)", type: "text", placeholder: "Ex: Diarrea, Respiratòria..." },
          ]}
          extraContent={(vals) => {
            const caps = parseInt(vals.caps) || 0;
            const pp = parseFloat(vals.pesPorc) || 0;
            const pt = parseFloat(vals.pesKg) || 0;
            const totalCalc = pt || (pp * caps);
            return (
              <div>
                {pe && <div style={{ marginBottom: 12, padding: "10px 14px", background: "rgba(236,72,153,0.15)", borderRadius: 10, fontSize: 12, color: "#f9a8d4" }}>Pes estimat: <strong>~{Math.round(pe.perPorc)} kg/animal</strong> (GMD {pe.font} {pe.gmd} g/dia). Ja ve posat, però pots canviar-lo.</div>}
                {totalCalc > 0 && caps > 0 && <div style={{ marginBottom: 4, padding: "10px 14px", background: "rgba(255,255,255,0.07)", borderRadius: 10, fontSize: 13, color: "rgba(255,255,255,0.7)" }}>→ Pes total de la baixa: <strong style={{ color: "#fff" }}>{totalCalc.toFixed(1)} kg</strong></div>}
              </div>
            );
          }}
          onConfirm={handleBaixa} onCancel={() => setModal(null)} />;
      })()}

      {modal === "tractament" && <ModalForm title="Registrar tractament" confirmLabel="Guardar tractament" confirmColor="#1A4DB0" fields={[{ key: "data", label: "Data", type: "date", default: TODAY }, { key: "medicament", label: "Nom comercial del medicament", type: "text", placeholder: "Ex: Amoxicil·lina 150mg" }, { key: "recepta", label: "Número de recepta", type: "text", placeholder: "Ex: REC-2026-00123" }, { key: "caps", label: "Nombre d'animals tractats (opcional)", type: "number", inputMode: "numeric", placeholder: "Ex: 12" }, { key: "identificacio", label: "Identificació dels animals", type: "text", placeholder: "Corral infermeria", default: "Corral infermeria" }]} onConfirm={handleTractament} onCancel={() => setModal(null)} />}

      {modal === "nouLot" && <ModalForm title="Nou lot" confirmLabel="Crear lot" confirmColor={fc.color} fields={[{ key: "nom", label: "Nom del lot", type: "text", placeholder: "Ex: LT150526S3", default: "L" + (fase === "transicio" ? "T" : fase === "preengreix" ? "P" : "E") + TODAY.slice(8,10) + TODAY.slice(5,7) + TODAY.slice(2,4) + "S" }, { key: "data", label: "Data entrada", type: "date", default: TODAY }, { key: "caps", label: "Caps d'entrada", type: "number", inputMode: "numeric" }, { key: "pesKg", label: "Pes total entrada (kg) — opcional", type: "number", inputMode: "decimal" }, { key: "gmdTeoric", label: "GMD teòric (g/dia) — opcional", type: "number", inputMode: "numeric", placeholder: "Ex: 350" }, { key: "origen", label: "Origen (opcional)", type: "text", placeholder: fase === "transicio" ? "Ex: Maternitat Mas Colell" : fase === "preengreix" ? "Ex: Lot de transició" : "Ex: Proveïdor Germans Puig" }]} onConfirm={handleNouLot} onCancel={() => setModal(null)} />}

      {modal === "editarLot" && lot && <ModalForm title="Editar lot" confirmLabel="Guardar canvis" confirmColor={fc.color}
        fields={[{ key: "nom", label: "Nom del lot", type: "text", default: lot.nom }, { key: "gmdTeoric", label: "GMD teòric (g/dia)", type: "number", inputMode: "numeric", placeholder: "Ex: 350", default: lot.gmdTeoric ? String(lot.gmdTeoric) : "" }]}
        onConfirm={handleEditarLot} onCancel={() => setModal(null)} />}

      {modal === "editarEntrada" && editantEntrada && <ModalForm title="Editar entrada" confirmLabel="Guardar canvis" confirmColor={fc.color} capsActuals={editantEntrada.caps}
        fields={[{ key: "data", label: "Data", type: "date", default: editantEntrada.data }, { key: "caps", label: "Caps", type: "number", inputMode: "numeric", default: String(editantEntrada.caps) }, { key: "pesPorc", label: "Pes/porc (kg)", type: "number", inputMode: "decimal", placeholder: "Ex: 6.5" }, { key: "pesKg", label: "Pes total (kg) — opcional si has posat pes/porc", type: "number", inputMode: "decimal", default: editantEntrada.pesKg > 0 ? String(editantEntrada.pesKg) : "" }]}
        extraContent={(vals, setVals) => {
          const caps = parseInt(vals.caps) || 0;
          const pp = parseFloat(vals.pesPorc) || 0;
          const pt = parseFloat(vals.pesKg) || 0;
          return (
            <div>
              {pp > 0 && caps > 0 && !pt && <div style={{ marginBottom: 12, padding: "10px 14px", background: "rgba(29,158,117,0.15)", borderRadius: 10, fontSize: 13, color: "#a0f0d0" }}>→ Pes total calculat: <strong>{(pp * caps).toFixed(1)} kg</strong></div>}
              {pt > 0 && caps > 0 && <div style={{ marginBottom: 12, padding: "10px 14px", background: "rgba(255,255,255,0.07)", borderRadius: 10, fontSize: 13, color: "rgba(255,255,255,0.55)" }}>→ Pes/porc: <strong style={{ color: "rgba(255,255,255,0.85)" }}>{(pt / caps).toFixed(2)} kg/porc</strong></div>}
              <div style={{ marginTop: 4, marginBottom: 4 }}>
                {!vals._confirmDel
                  ? <button type="button" onClick={() => setVals(v => ({ ...v, _confirmDel: true }))} style={{ width: "100%", padding: "12px", border: "1.5px solid #E24B4A", borderRadius: 12, background: "transparent", color: "#E24B4A", fontSize: 14, fontWeight: 600, cursor: "pointer" }}>🗑️ Eliminar aquesta entrada</button>
                  : <div style={{ background: "rgba(226,75,74,0.12)", border: "1px solid rgba(226,75,74,0.4)", borderRadius: 12, padding: "12px 14px" }}>
                      <div style={{ fontSize: 13, color: "#fca5a5", marginBottom: 10 }}>Segur que vols eliminar aquesta entrada? Aquesta acció no es pot desfer.</div>
                      <div style={{ display: "flex", gap: 8 }}>
                        <button type="button" onClick={handleEliminarEntrada} style={{ flex: 1, padding: "11px", border: "none", borderRadius: 10, background: "#E24B4A", color: "#fff", fontSize: 14, fontWeight: 700, cursor: "pointer" }}>Sí, eliminar</button>
                        <button type="button" onClick={() => setVals(v => ({ ...v, _confirmDel: false }))} style={{ flex: 1, padding: "11px", border: "1.5px solid var(--modal-border)", borderRadius: 10, background: "transparent", color: "rgba(255,255,255,0.6)", fontSize: 14, cursor: "pointer" }}>No</button>
                      </div>
                    </div>}
              </div>
            </div>
          );
        }}
        onConfirm={handleEditarEntrada} onCancel={() => { setModal(null); setEditantEntrada(null); }} />}

      {modal === "editarBaixa" && editantBaixa && <ModalForm title="Editar baixa" confirmLabel="Guardar canvis" confirmColor="#C0392B"
        fields={[{ key: "data", label: "Data", type: "date", default: editantBaixa.data }, { key: "caps", label: "Caps", type: "number", inputMode: "numeric", default: String(editantBaixa.caps) }, { key: "pesPorc", label: "Pes/animal (kg)", type: "number", inputMode: "decimal", placeholder: "Ex: 95" }, { key: "pesKg", label: "Pes total (kg) — opcional si has posat pes/animal", type: "number", inputMode: "decimal", default: editantBaixa.pesKg > 0 ? String(editantBaixa.pesKg) : "" }, { key: "causa", label: "Causa (opcional)", type: "text", default: editantBaixa.causa || "" }]}
        extraContent={(vals, setVals) => (
          <div style={{ marginTop: 4, marginBottom: 4 }}>
            {!vals._confirmDel
              ? <button type="button" onClick={() => setVals(v => ({ ...v, _confirmDel: true }))} style={{ width: "100%", padding: "12px", border: "1.5px solid #E24B4A", borderRadius: 12, background: "transparent", color: "#E24B4A", fontSize: 14, fontWeight: 600, cursor: "pointer" }}>🗑️ Eliminar aquesta baixa</button>
              : <div style={{ background: "rgba(226,75,74,0.12)", border: "1px solid rgba(226,75,74,0.4)", borderRadius: 12, padding: "12px 14px" }}>
                  <div style={{ fontSize: 13, color: "#fca5a5", marginBottom: 10 }}>Segur que vols eliminar aquesta baixa? Aquesta acció no es pot desfer.</div>
                  <div style={{ display: "flex", gap: 8 }}>
                    <button type="button" onClick={handleEliminarBaixa} style={{ flex: 1, padding: "11px", border: "none", borderRadius: 10, background: "#E24B4A", color: "#fff", fontSize: 14, fontWeight: 700, cursor: "pointer" }}>Sí, eliminar</button>
                    <button type="button" onClick={() => setVals(v => ({ ...v, _confirmDel: false }))} style={{ flex: 1, padding: "11px", border: "1.5px solid var(--modal-border)", borderRadius: 10, background: "transparent", color: "rgba(255,255,255,0.6)", fontSize: 14, cursor: "pointer" }}>No</button>
                  </div>
                </div>}
          </div>
        )}
        onConfirm={handleEditarBaixa} onCancel={() => { setModal(null); setEditantBaixa(null); }} />}

      {modal === "editarSortida" && editantSortida && <ModalForm title="Editar sortida" confirmLabel="Guardar canvis" confirmColor="#1A4DB0" capsActuals={editantSortida.caps}
        fields={[{ key: "data", label: "Data", type: "date", default: editantSortida.data }, { key: "caps", label: "Caps", type: "number", inputMode: "numeric", default: String(editantSortida.caps) }, { key: "pesPorc", label: "Pes/porc (kg)", type: "number", inputMode: "decimal", placeholder: "Ex: 95.0" }, { key: "pesKg", label: "Pes total (kg) — opcional si has posat pes/porc", type: "number", inputMode: "decimal", default: editantSortida.pesKg > 0 ? String(editantSortida.pesKg) : "" }]}
        extraContent={(vals, setVals) => (
          <div style={{ marginTop: 4, marginBottom: 4 }}>
            {(editantSortida.tipusDesti === "lot" || editantSortida.tipusDesti === "autoRep") && <div style={{ marginBottom: 12, padding: "10px 14px", background: "rgba(245,158,11,0.12)", border: "1px solid rgba(245,158,11,0.35)", borderRadius: 10, fontSize: 12, color: "#fcd34d" }}>⚠️ Aquesta sortida va generar una entrada automàtica al lot destí. Si la modifiques o elimines, recorda corregir també l'entrada del lot destí.</div>}
            {!vals._confirmDel
              ? <button type="button" onClick={() => setVals(v => ({ ...v, _confirmDel: true }))} style={{ width: "100%", padding: "12px", border: "1.5px solid #E24B4A", borderRadius: 12, background: "transparent", color: "#E24B4A", fontSize: 14, fontWeight: 600, cursor: "pointer" }}>🗑️ Eliminar aquesta sortida</button>
              : <div style={{ background: "rgba(226,75,74,0.12)", border: "1px solid rgba(226,75,74,0.4)", borderRadius: 12, padding: "12px 14px" }}>
                  <div style={{ fontSize: 13, color: "#fca5a5", marginBottom: 10 }}>Segur que vols eliminar aquesta sortida? Aquesta acció no es pot desfer.</div>
                  <div style={{ display: "flex", gap: 8 }}>
                    <button type="button" onClick={handleEliminarSortida} style={{ flex: 1, padding: "11px", border: "none", borderRadius: 10, background: "#E24B4A", color: "#fff", fontSize: 14, fontWeight: 700, cursor: "pointer" }}>Sí, eliminar</button>
                    <button type="button" onClick={() => setVals(v => ({ ...v, _confirmDel: false }))} style={{ flex: 1, padding: "11px", border: "1.5px solid var(--modal-border)", borderRadius: 10, background: "transparent", color: "rgba(255,255,255,0.6)", fontSize: 14, cursor: "pointer" }}>No</button>
                  </div>
                </div>}
          </div>
        )}
        onConfirm={handleEditarSortida} onCancel={() => { setModal(null); setEditantSortida(null); }} />}

      {modal === "editarTractament" && editantTractament && <ModalForm title="Editar tractament" confirmLabel="Guardar canvis" confirmColor="#1A4DB0"
        fields={[{ key: "data", label: "Data", type: "date", default: editantTractament.data }, { key: "medicament", label: "Nom comercial del medicament", type: "text", default: editantTractament.medicament }, { key: "recepta", label: "Número de recepta", type: "text", default: editantTractament.recepta || "" }, { key: "caps", label: "Nombre d'animals tractats (opcional)", type: "number", inputMode: "numeric", default: editantTractament.caps ? String(editantTractament.caps) : "" }, { key: "identificacio", label: "Identificació dels animals", type: "text", default: editantTractament.identificacio || "Corral infermeria" }]}
        extraContent={(vals, setVals) => (
          <div style={{ marginTop: 4, marginBottom: 4 }}>
            {!vals._confirmDel
              ? <button type="button" onClick={() => setVals(v => ({ ...v, _confirmDel: true }))} style={{ width: "100%", padding: "12px", border: "1.5px solid #E24B4A", borderRadius: 12, background: "transparent", color: "#E24B4A", fontSize: 14, fontWeight: 600, cursor: "pointer" }}>🗑️ Eliminar aquest tractament</button>
              : <div style={{ background: "rgba(226,75,74,0.12)", border: "1px solid rgba(226,75,74,0.4)", borderRadius: 12, padding: "12px 14px" }}>
                  <div style={{ fontSize: 13, color: "#fca5a5", marginBottom: 10 }}>Segur que vols eliminar aquest tractament? Aquesta acció no es pot desfer.</div>
                  <div style={{ display: "flex", gap: 8 }}>
                    <button type="button" onClick={handleEliminarTractament} style={{ flex: 1, padding: "11px", border: "none", borderRadius: 10, background: "#E24B4A", color: "#fff", fontSize: 14, fontWeight: 700, cursor: "pointer" }}>Sí, eliminar</button>
                    <button type="button" onClick={() => setVals(v => ({ ...v, _confirmDel: false }))} style={{ flex: 1, padding: "11px", border: "1.5px solid var(--modal-border)", borderRadius: 10, background: "transparent", color: "rgba(255,255,255,0.6)", fontSize: 14, cursor: "pointer" }}>No</button>
                  </div>
                </div>}
          </div>
        )}
        onConfirm={handleEditarTractament} onCancel={() => { setModal(null); setEditantTractament(null); }} />}

      {modal === "novaGranja" && <ModalForm title="Nova granja" confirmLabel="Crear granja" confirmColor={fc.color} fields={[{ key: "nom", label: "Nom de la granja", type: "text", placeholder: "Ex: Granja Can Puig" }]}
        extraContent={(vals, setVals) => {
          const camp = "te_" + fase;
          const suggerides = (data.explotacions || []).filter(e => e[camp]);
          if (!suggerides.length) return null;
          return (
            <div style={{ marginBottom: 4 }}>
              <div style={{ fontSize: 13, color: "rgba(255,255,255,0.6)", marginBottom: 8 }}>Granges configurades amb {fc.label}:</div>
              <div style={{ display: "flex", gap: 8, flexWrap: "wrap" }}>
                {suggerides.map(e => <button key={e.id} type="button" onClick={() => setVals(v => ({ ...v, nom: e.nom }))} style={{ padding: "8px 14px", borderRadius: 20, border: "1.5px solid " + (vals.nom === e.nom ? fc.color : "var(--modal-border)"), background: vals.nom === e.nom ? fc.color + "22" : "transparent", color: "#fff", fontSize: 14, fontWeight: 600, cursor: "pointer" }}>{e.nom}</button>)}
              </div>
            </div>
          );
        }}
        onConfirm={handleNovaGranja} onCancel={() => setModal(null)} />}

      {sortidaPendent && (() => {
        const fd = sortidaPendent.faseDesti;
        const fcDesti = FASES[fd];
        return (
          <div style={{ position: "fixed", inset: 0, zIndex: 200, display: "flex", flexDirection: "column", justifyContent: "flex-end", background: "rgba(0,0,0,0.75)" }}>
            <div style={{ background: "#1e293b", borderRadius: "20px 20px 0 0", padding: "20px 16px 32px", maxHeight: "90vh", overflowY: "auto" }}>
              <div style={{ width: 40, height: 4, background: "rgba(255,255,255,0.3)", borderRadius: 2, margin: "0 auto 16px" }} />
              <div style={{ fontSize: 11, fontWeight: 600, color: fcDesti.color, letterSpacing: "0.08em", textTransform: "uppercase", marginBottom: 6 }}>Flux automàtic {fcDesti.emoji}</div>
              <div style={{ fontSize: 19, fontWeight: 700, color: "#fff", marginBottom: 6 }}>Crear lot de {fcDesti.label}</div>
              <div style={{ fontSize: 13, color: "rgba(255,255,255,0.55)", marginBottom: 20 }}>Caps, pes i data ja venen de la sortida anterior.</div>
              <div style={{ background: fcDesti.color + "22", border: "1px solid " + fcDesti.color + "55", borderRadius: 12, padding: "12px 14px", marginBottom: 20, display: "flex", gap: 16, flexWrap: "wrap" }}>
                {[["Caps", sortidaPendent.caps], ["Pes total", sortidaPendent.pesKg + " kg"], ["Pes mig", (sortidaPendent.pesKg / sortidaPendent.caps).toFixed(1) + " kg"], ["Data", sortidaPendent.data]].map(([lbl, val]) => (<div key={lbl} style={{ textAlign: "center" }}><div style={{ fontSize: 11, color: "rgba(255,255,255,0.5)", marginBottom: 2 }}>{lbl}</div><div style={{ fontSize: 16, fontWeight: 700, color: fcDesti.color }}>{val}</div></div>))}
              </div>
              <div style={{ marginBottom: 14 }}><label style={{ fontSize: 15, fontWeight: 600, color: "#fff", display: "block", marginBottom: 7 }}>Nom del nou lot de {fcDesti.label}</label><input type="text" placeholder={"Ex: " + (fd === "preengreix" ? "Pre" : "Lot") + " C-26"} value={sortidaPendent.nomLot || ""} onChange={e => setSortidaPendent(p => ({ ...p, nomLot: e.target.value }))} style={{ width: "100%", padding: "13px 12px", border: "1.5px solid var(--modal-border)", borderRadius: 12, fontSize: 15, background: "var(--modal-surface)", color: "#fff", boxSizing: "border-box" }} /></div>
              <div style={{ marginBottom: 20 }}><label style={{ fontSize: 15, fontWeight: 600, color: "#fff", display: "block", marginBottom: 7 }}>Granja de destí</label>
                <select value={sortidaPendent.granjaDestiId || ""} onChange={e => setSortidaPendent(p => ({ ...p, granjaDestiId: e.target.value }))} style={{ width: "100%", padding: "13px 12px", border: "1.5px solid var(--modal-border)", borderRadius: 12, fontSize: 15, background: "var(--modal-surface)", color: "#fff", boxSizing: "border-box" }}>
                  <option value="" style={{ background: "#293548", color: "#fff" }}>— Selecciona una granja —</option>
                  {(data[fd] || []).map(g => <option key={g.id} value={g.id} style={{ background: "#293548", color: "#fff" }}>{g.nom}</option>)}
                </select>
              </div>
              <button onClick={async () => {
                if (!sortidaPendent.nomLot || !sortidaPendent.granjaDestiId) { toast("Omple el nom i la granja", "avis"); return; }
                const { data: lotData, error: lotErr } = await supabase.from("lots").insert({ granja_id: sortidaPendent.granjaDestiId, nom: sortidaPendent.nomLot, fase: fd, estat: "obert", parent_lot_id: sortidaPendent.parentLotId || null }).select().single();
                if (lotErr) { toast("Error en crear lot ❌", "alerta"); return; }
                await supabase.from("entrades").insert({ lot_id: lotData.id, data: sortidaPendent.data, caps: sortidaPendent.caps, pes_kg: sortidaPendent.pesKg, origen: sortidaPendent.origenNom });
                const newData = await carregarTot(); setData(newData);
                toast("Lot de " + fcDesti.label + " creat! " + fcDesti.emoji); setSortidaPendent(null);
              }} style={{ width: "100%", padding: "15px", background: fcDesti.color, border: "none", borderRadius: 14, fontSize: 16, fontWeight: 600, color: "#fff", cursor: "pointer", marginBottom: 10 }}>
                Crear lot de {fcDesti.label}
              </button>
              <button onClick={() => setSortidaPendent(null)} style={{ width: "100%", padding: "14px", background: "transparent", border: "none", fontSize: 15, color: "rgba(255,255,255,0.5)", cursor: "pointer" }}>Ara no</button>
            </div>
          </div>
        );
      })()}

      {confirmTancar && (
        <div style={{ position: "fixed", inset: 0, zIndex: 200, display: "flex", flexDirection: "column", justifyContent: "flex-end", background: "rgba(0,0,0,0.75)" }}>
          <div style={{ background: "#1e293b", borderRadius: "20px 20px 0 0", padding: "24px 16px 32px" }}>
            <div style={{ width: 40, height: 4, background: "rgba(255,255,255,0.3)", borderRadius: 2, margin: "0 auto 20px" }} />
            <div style={{ fontSize: 18, fontWeight: 700, marginBottom: 8, color: "#fff" }}>Tancar lot?</div>
            {stats && stats.cap !== 0 ? (
              <>
                <div style={{ background: "rgba(226,75,74,0.15)", border: "1px solid rgba(226,75,74,0.4)", borderRadius: 12, padding: "14px", marginBottom: 20 }}>
                  <div style={{ fontSize: 15, fontWeight: 700, color: "#fca5a5", marginBottom: 6 }}>⚠️ No es pot tancar: queden {stats.cap} caps</div>
                  <div style={{ fontSize: 13, color: "rgba(255,255,255,0.7)", lineHeight: 1.5 }}>
                    {stats.cap > 0
                      ? "Un lot només es pot tancar quan les existències són 0. Registra la sortida (venda/trasllat) o les baixes d'aquests " + stats.cap + " animals abans de tancar."
                      : "Hi ha un descquadre de " + stats.cap + " caps (s'han registrat sortides o baixes de més). Revisa i corregeix els moviments abans de tancar."}
                  </div>
                </div>
                <button onClick={() => { setConfirmTancar(false); setModal("sortida"); }} style={{ width: "100%", padding: "14px", background: "#1A4DB0", border: "none", borderRadius: 14, fontSize: 15, fontWeight: 600, color: "#fff", cursor: "pointer", marginBottom: 10 }}>Registrar sortida</button>
                <button onClick={() => setConfirmTancar(false)} style={{ width: "100%", padding: "14px", background: "transparent", border: "none", fontSize: 15, color: "rgba(255,255,255,0.5)", cursor: "pointer" }}>Tornar</button>
              </>
            ) : (
              <>
                <div style={{ fontSize: 14, color: "rgba(255,255,255,0.6)", marginBottom: 24 }}>Existències a 0 ✓. Un cop tancat no es podran afegir més registres al lot.</div>
                <button onClick={handleTancarLot} style={{ width: "100%", padding: "15px", background: "#E24B4A", border: "none", borderRadius: 14, fontSize: 16, fontWeight: 600, color: "#fff", cursor: "pointer", marginBottom: 10 }}>Confirmar tancament</button>
                <button onClick={() => setConfirmTancar(false)} style={{ width: "100%", padding: "14px", background: "transparent", border: "none", fontSize: 15, color: "rgba(255,255,255,0.5)", cursor: "pointer" }}>Cancel·lar</button>
              </>
            )}
          </div>
        </div>
      )}

      {confirmarEliminar && <ModalEliminar item={confirmarEliminar} onConfirm={handleEliminar} onCancel={() => setConfirmarEliminar(null)} />}
    </div>
  );
}
