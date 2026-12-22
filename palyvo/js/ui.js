// HTML-фрагменти карток, KPI і попереднього перегляду (перенесено з ui.py).
import * as C from "./core.js?v=20261222c";

export const esc = (s) => String(s ?? "").replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));

export const STATUS_TXT = { ok: "● Заповнено", part: "◐ Заповнено частково", warn: "⚠ Пального не вистачило — списано наявне",
  err: "⛔ Помилка в показниках", empty: "○ Не заповнено" };

export function splitName(name) {
  const p = String(name || "").trim().split(/\s+/);
  if (p.length > 1 && /\d/.test(p[p.length - 1])) return [p.slice(0, -1).join(" "), p[p.length - 1]];
  return [name || "", ""];
}
const fmtNum = (x) => C.fmtC(C.toC(x));

export function idHtml(v, status, srcTitle = "") {
  let [model, plate] = v.kind === "water" ? [`🚤 ${C.vehName(v)}`, ""] : v.plate ? [v.name || "", String(v.plate).trim()] : splitName(v.name);
  if (C.isMoto(v)) model = `🚜 ${model}`;
  const head = plate
    ? `<div class='model'>${esc(model)}</div><div class='fr-plate'><div class='ua'><i></i>UA</div><div class='n'>${esc(plate)}</div></div>`
    : `<div class='fr-name'>${esc(model) || "—"}</div>`;
  const rate = C.isWater(v) ? `${fmtNum(v.rate)} л/мотогод` : `${fmtNum(v.rate)} л/100 км`;
  let chips = `<span class='fr-chip y'>${rate}${C.isDual(v) && Number(v.rate_gas) > 0 ? ` · газ ${fmtNum(v.rate_gas)}` : ""}</span>`;
  if (v.fuel) chips += `<span class='fr-chip'>${esc(v.fuel)}</span>`;
  const sub = [v.service ? `служба: ${v.service}` : "", v.month_norm_km ? `норма ${C.isWater(v) ? "роботи" : "пробігу"} ${C.fmtRun(v, v.month_norm_km)} ${C.runUnit(v)}/міс` : ""].filter(Boolean).join(" · ");
  return `<div class='fr-id'>${head}<div class='fr-chips'>${chips}</div><div class='fr-sub'>${sub}</div>` +
    `<div class='fr-st ${status}'>${STATUS_TXT[status]}</div></div>`;
}

export function kmHtml(v, r) {
  const norm = v.month_norm_km || 0;
  if (!r.km && !norm) return "";
  const pct = norm ? (r.km / norm) * 100 : 0;
  const right = norm ? `${Math.round(pct)}% від норми ${C.fmtRun(v, norm)} ${C.runUnit(v)}` : "";
  const over = pct > 100;
  const bar = over ? "linear-gradient(90deg,#0ea5e9,#f59e0b)" : "linear-gradient(90deg,#0ea5e9,#22d3ee)";
  return `<div class='fr-km'><div class='t'><span>${C.isWater(v) ? "Робота за місяць" : "Пробіг за місяць"} <b>${C.fmtRun(v, r.km)} ${C.runUnit(v)}</b></span>` +
    `<span style='color:${over ? "#fbbf24" : "#cbd5e1"}'>${right}</span></div>` +
    `<div class='b'><i style='width:${Math.min(pct, 100).toFixed(0)}%;background:${bar}'></i></div></div>`;
}

export function tankHtml(r, status) {
  if (status === "empty") {
    return "<div class='fr-tank-wrap'><div class='fr-tank'><div class='fr-ring' style='--p:0%'><div>⛽</div></div>" +
      "<div><div class='lb'>Залишок у баку<br>на кінець</div><div class='v' style='color:#94a3b8'>— <small>л</small></div></div></div></div>";
  }
  const avail = r.startC + r.issuedC;
  const p = avail > 0 ? (r.endC / avail) * 100 : 0;
  const sp = avail > 0 ? (r.startC / avail) * 100 : 0;
  return `<div class='fr-tank-wrap'><div class='fr-tank'><div class='fr-ring' style='--p:${p.toFixed(1)}%'><div>⛽</div></div>` +
    `<div><div class='lb'>Залишок у баку<br>на кінець</div><div class='v'>${C.fmtC(r.endC)} <small>л</small></div></div></div>` +
    `<div class='fr-flow'><i style='width:${sp.toFixed(1)}%;background:#38bdf8'></i><i style='width:${(100 - sp).toFixed(1)}%;background:#22c55e'></i></div>` +
    `<div class='fr-leg'><span><span class='fr-dot' style='background:#38bdf8'></span>було <b>${C.fmtC(r.startC)}</b></span>` +
    `<span><span class='fr-dot' style='background:#22c55e'></span>видано <b>${C.fmtC(r.issuedC)}</b></span>` +
    `<span><span class='fr-dot' style='background:#f97316'></span>витрачено <b>${C.fmtC(r.consC)}</b></span>` +
    `<span><span class='fr-dot' style='background:#facc15'></span>лишилось <b>${C.fmtC(r.endC)}</b></span></div></div>`;
}

export function noteHtml(v, r, e) {
  const m = (r.sources || []).find((x) => x.id === r.mainId);
  const src = m ? C.sourceTitle(m) : "";
  const used = (r.sources || []).filter((x) => (r.consBy[x.id] || 0) > 0);
  if (!r.empty && used.length > 1) {
    const parts = used.map((x) => `${C.fmtC(r.consBy[x.id])} — ${esc(C.sourceTitle(x))}`).join("; ");
    return `${r.capped ? `За нормою ${C.fmtC(r.normC)} л, списано наявне` : e.manual ? "Витрачено вручну" : "Витрачено за нормою"} <b>${C.fmtC(r.consC)} л</b>${e.split ? " (розподіл вручну)" : ""}: ${parts}`;
  }
  if (!src) {
    const how = "без основного джерела — між джерелами пропорційно до наявного";
    if (r.empty) return `Витрата рахується за нормою · ${how}`;
    return `${e.manual ? "Витрачено вручну" : r.capped ? "Списано наявне" : "Витрачено за нормою"} <b>${C.fmtC(r.consC)} л</b> · ${how}`;
  }
  if (r.empty) return `Витрата рахується за нормою · списання на ${src}`;
  if (e.manual) return `Витрачено вручну <b>${C.fmtC(r.consC)} л</b> · за нормою ${C.fmtC(r.normC)} л · на ${src}`;
  if (r.capped) return `За нормою <b>${C.fmtC(r.normC)} л</b>, в наявності <b>${C.fmtC(r.consC)} л</b> · списано наявне на ${src}`;
  return `Витрачено за нормою <b>${C.fmtC(r.consC)} л</b> · списано на ${src}`;
}

export function msgsHtml(r) {
  return r.errors.map((m) => `<div class='fr-msg e'>⛔ ${esc(m)}</div>`).join("") +
    r.warnings.filter((m) => !m.startsWith("За нормою потрібно")).map((m) => `<div class='fr-msg w'>⚠️ ${esc(m)}</div>`).join("");
}

export function kpiHtml(rows, statuses, monthLabel) {
  const t = C.totals(rows);
  const n = rows.length;
  const done = statuses.filter((s) => s === "ok" || s === "warn").length;
  const left = rows.filter((r, i) => !["ok", "warn"].includes(statuses[i])).map((r) => C.vehName(r.vehicle));
  const pct = n ? (done / n) * 100 : 0;
  const leftTxt = left.length ? "Не заповнено: " + left.map(esc).join(", ") : "Усі авто заповнено ✓";
  const tile = (icon, bg, glow, label, value, unit, color = "#f8fafc") =>
    `<div class='fr-k'><div class='glow' style='background:${glow}'></div><div class='l'><span class='ic' style='background:${bg}'>${icon}</span>${label}</div>` +
    `<div class='v' style='color:${color}'>${value} <small>${unit}</small></div></div>`;
  return "<div class='fr-kpis'>" +
    `<div class='fr-k'><div class='l'><span class='ic' style='background:rgba(245,158,11,.15)'>✓</span>Готовність реєстру · ${esc(monthLabel)}</div>` +
    `<div class='v'>${done} <small>з ${n} авто</small></div><div class='bar'><i style='width:${pct.toFixed(0)}%'></i></div><div class='s'>${leftTxt}</div></div>` +
    tile("🛣", "rgba(14,165,233,.15)", "#0ea5e9", "Пробіг", C.fmtKm(t.km), "км") +
    tile("⛽", "rgba(34,197,94,.15)", "#22c55e", "Видано", C.fmtC(t.issuedC), "л") +
    tile("🔥", "rgba(249,115,22,.15)", "#f97316", "Витрачено", C.fmtC(t.consC), "л") +
    tile("🛢", "rgba(250,204,21,.15)", "#facc15", "Залишок у баках", C.fmtC(t.endC), "л", "#facc15") + "</div>" +
    `<div class='fr-eq'>Баланс місяця: <b>${C.fmtC(t.startC)}</b> на початок <span class='op'>+</span><b>${C.fmtC(t.issuedC)}</b> видано ` +
    `<span class='op'>−</span><b>${C.fmtC(t.consC)}</b> витрачено<span class='op'>=</span><b class='rs'>${C.fmtC(t.endC)} л</b> у баках` +
    `<span style='color:#64748b'>· графа «Залишок на кінець», рядок «Всього»</span></div>`;
}

export function previewHtml(rows, settings = {}, sources = rows.sources || []) {
  const lay = C.registerLayout(rows, sources, settings);
  const legacy = !!sources.legacy;
  const nI = lay.iss.length, nC = lay.cons.length + (lay.blago ? 1 : 0);
  const th = (t, attrs = "") => `<th${attrs}>${esc(t)}</th>`;
  const h = [`<table class='fr-tbl'><tr>${th("№ п/п", " rowspan=2")}${th("Підрозділ", " rowspan=2")}${th("Марка, днз", " rowspan=2")}` +
    `${th("Місячна норма пробігу (км)", " rowspan=2")}${th("Пробіг за звітний місяць (км)", " rowspan=2")}` +
    `${th("Залишок на початок місяця, (л)", " colspan=2")}${th("Видано палива (л)", ` colspan=${nI + 1}`)}` +
    `${th("Витрачено палива згідно пробігу, (л)", ` colspan=${nC + 1}`)}${th("Залишок на кінець місяця, (л)", " colspan=2")}</tr><tr>` +
    th("л") + th("вид") + lay.iss.map((x) => th(C.sourceTitle(x))).join("") + th("Всього") +
    lay.cons.map((x) => th(C.sourceTitle(x))).join("") + (lay.blago ? th("благо") : "") + th("Всього") + th("л") + th("Вид") + "</tr>",
  "<tr class='num'>" + Array.from({ length: lay.total }, (_, i) => `<td>${i + 1}</td>`).join("") + "</tr>"];
  const u = esc(settings.unit || "");
  const totRow = (label, rr) => {
    const t = C.totals(rr);
    const tc = [C.fmtC(t.startC), "", ...lay.iss.map((x) => C.fmtC(t.issued[x.id] || 0, true)), C.fmtC(t.issuedC),
      ...lay.cons.map((x) => C.fmtC(t.consBy[x.id] || 0, true)), ...(lay.blago ? [""] : []), C.fmtC(t.consC), C.fmtC(t.endC), ""];
    h.push(`<tr class='tot'><td colspan=5>${esc(label)}</td>` + tc.map((c) => `<td>${c}</td>`).join("") + "</tr>");
  };
  const breakdown = (rr) => {
    if (!settings.reg_breakdown || legacy) return;
    for (const b of C.balanceBreakdown(rr, settings)) {
      const tc = [C.fmtC(b.startC), esc(b.label), ...lay.iss.map((x) => C.fmtC(b.iss[x.id] || 0, true)), C.fmtC(b.issuedC),
        ...lay.cons.map((x) => C.fmtC(b.cons[x.id] || 0, true)), ...(lay.blago ? [""] : []), C.fmtC(b.consC), C.fmtC(b.endC), esc(b.label)];
      h.push(`<tr class='sub'><td colspan=5></td>` + tc.map((c) => `<td>${c}</td>`).join("") + "</tr>");
    }
  };
  const groups = C.registerGroups(rows, settings);
  groups.forEach((g) => { g.rows.forEach((r, i) => row(r, i)); if (g.title) { totRow(`Всього (${g.title})`, g.rows); breakdown(g.rows); } });
  totRow(groups.length > 1 ? "Разом" : "Всього", rows);
  if (groups.length === 1 && !groups[0].title) breakdown(rows);
  h.push("</table>");
  return h.join("");
  function row(r, i) {
    const v = r.vehicle;
    const startVid = legacy ? esc(C.legacyStartVid(r)) : esc(C.balanceText(r, "start", settings));
    let endVid = legacy ? esc((v.fuel || "")) : esc(C.balanceText(r, "end", settings));
    if (legacy && v.mvo_text) endVid += "<br>МВО " + esc(v.mvo_text);
    const cells = [i + 1, u, esc(C.vehName(v)), C.fmtRun(v, v.month_norm_km) || "", C.fmtRun(v, r.km) + (C.isWater(v) ? " м/г" : ""), C.fmtC(r.startC), startVid,
      ...lay.iss.map((x) => C.fmtC(r.issued[x.id] || 0, true)), `<b>${C.fmtC(r.issuedC)}</b>`,
      ...lay.cons.map((x) => C.fmtC(r.consBy[x.id] || 0, true)), ...(lay.blago ? [""] : []), `<b>${C.fmtC(r.consC)}</b>`,
      C.fmtC(r.endC), endVid];
    h.push("<tr>" + cells.map((c) => `<td>${c}</td>`).join("") + "</tr>");
  }
}
