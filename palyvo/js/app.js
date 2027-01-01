// Портал «Списання пального для МВО» — односторінковий застосунок (GitHub Pages + Firebase).
import * as C from "./core.js?v=20270101a";
import * as U from "./ui.js?v=20270101a";
import { litresWords } from "./words.js?v=20270101a";
import { buildRegister, buildAct, buildStock } from "./docs.js?v=20270101a";
import { buildCzRegister, czForm } from "./cz.js?v=20270101a";
import { buildRegisterXlsx } from "./xlsxreg.js?v=20270101a";
import * as ST from "./stock.js?v=20270101a";
import { FIREBASE_CONFIG, ADMIN_EMAIL } from "./config.js?v=20270101a";
import * as X from "./crypto.js?v=20270101a";
import { qrSvg } from "../vendor/qrcode.js?v=20270101a";
import { buildXlsx } from "./xlsx.js?v=20270101a";
import { buildFleetRows, FLEET_WIDTHS, nextYm, dmy } from "./fleet_export.js?v=20270101a";

const $app = document.getElementById("app");
const esc = U.esc;
const params = new URLSearchParams(location.search);
const DEMO = params.has("demo");
let store = null;

const state = { authUser: null, me: null, unitId: null, units: [], flash: null, setupDone: null,
  mfa: null, adminPriv: null, keys: {}, adminKeyReady: null };
// ключі в пам'яті вкладки скидаються при виході
function forgetSessionKeys() { state.keys = {}; state.adminPriv = null; state.supPriv = null; state.dispPriv = null; state.dispPub = undefined; state.dispCat = null; }
const keyCacheId = (unitId) => `${DEMO ? "demo" : FIREBASE_CONFIG.projectId}:${state.authUser?.uid}:${unitId}`;

// ============================================================ утиліти
// дрібні позначки в браузері (без них усе працює так само, лише з додатковими читаннями)
function lsGet(k) { try { return JSON.parse(localStorage.getItem(k) || "null"); } catch { return null; } }
function lsSet(k, v) { try { localStorage.setItem(k, JSON.stringify(v)); } catch { /* немає сховища */ } }
// пошук: малі літери, латинські двійники → кирилиця, без дефісів/апострофів, пробіли — одинарні
const LAT2CYR = { a: "а", b: "в", c: "с", e: "е", h: "н", i: "і", k: "к", m: "м", o: "о", p: "р", t: "т", x: "х", y: "у" };
function searchNorm(t) {
  return String(t || "").toLowerCase().replace(/[abcehikmoptxy]/g, (ch) => LAT2CYR[ch]).replace(/['’`ʼ]/g, "").replace(/[-–_.\/]+/g, " ").replace(/\s+/g, " ").trim();
}
function flash(type, text) { state.flash = [type, text]; }
function go(hash) { if (location.hash === hash) render(); else location.hash = hash; }
function route() {
  const h = location.hash.replace(/^#\/?/, "");
  const [path, qs] = h.split("?");
  return { path: path || "", q: new URLSearchParams(qs || "") };
}
function busy(on) { document.body.classList.toggle("busy", !!on); }
async function download(doc, filename) {
  const blob = await window.docx.Packer.toBlob(doc);
  const a = document.createElement("a");
  a.href = URL.createObjectURL(blob); a.download = filename; document.body.appendChild(a); a.click();
  setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 1500);
}
const firstOf = (k) => { const [y, m] = C.parseYm(k); return new Date(y, m - 1, 1); };
function downloadBytes(bytes, filename, mime) {
  const a = document.createElement("a");
  a.href = URL.createObjectURL(new Blob([bytes], { type: mime })); a.download = filename; document.body.appendChild(a); a.click();
  setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 1500);
}
function pwProblem(pw) {
  if (pw.length < 8) return "Пароль має містити щонайменше 8 символів.";
  if (/^\d+$/.test(pw) || /^[^\d]+$/.test(pw)) return "Пароль має містити і літери, і цифри.";
  return null;
}
const isAdmin = () => state.me && state.me.role === "admin" && state.me.status === "active";
// ukr.net — листи Firebase часто не доходять (жорсткий антиспам-фільтр)
const BAD_MAIL = /@ukr\.net$/i;
// диспетчер може мати ще й кабінет підрозділу (unit_id) — тоді «#/disp» — режим диспетчера, решта сторінок — кабінет
const dispUnit = () => !!(state.me && state.me.role === "dispatcher" && state.me.unit_id);
const isDisp = () => state.me && state.me.role === "dispatcher" && state.me.status === "active" && !(dispUnit() && state.dmode === "unit");
const isPogSup = () => state.me && (state.me.role === "pogsup" || state.me.role === "distsup") && state.me.status === "active";
const ROLE_UA = { user: "користувач", admin: "адміністратор", dispatcher: "диспетчер", pogsup: "керівництво ПОГ", distsup: "керівництво Полтавського району" };
const years = () => { const y = new Date().getFullYear(); const a = []; for (let i = 2024; i <= y + 1; i++) a.push(i); return a; };
function monthPicker(ym, base) {
  const [y, m] = C.parseYm(ym);
  return `<form class="row js-month" data-base="${base}">
    <label class="f">Звітний місяць<select name="m">${C.MONTHS_UA.map((n, i) => `<option value="${i + 1}" ${i + 1 === m ? "selected" : ""}>${n[0].toUpperCase() + n.slice(1)}</option>`).join("")}</select></label>
    <label class="f">Рік<select name="y">${years().map((yy) => `<option ${yy === y ? "selected" : ""}>${yy}</option>`).join("")}</select></label></form>`;
}
function bindMonthPicker() {
  document.querySelectorAll(".js-month").forEach((f) => f.addEventListener("change", () => {
    go(`${f.dataset.base}?ym=${C.ymKey(f.y.value, f.m.value)}`);
  }));
}
function currentYm(q) {
  const ym = q.get("ym");
  if (ym && /^\d{4}-\d{2}$/.test(ym)) { sessionStorage.setItem("ym", ym); return ym; }
  return sessionStorage.getItem("ym") || C.defaultMonth();
}

// ============================================================ каркас
function shell(content, { nav = true } = {}) {
  const me = state.me; const p = route().path;
  const unit = state.units.find((u) => u.id === state.unitId);
  const unitChip = "";  // назва підрозділу — у віконці користувача праворуч угорі
  const whoUnit = unit && me && me.status === "active" && !isDisp() && !isPogSup() ? `<div class="who-unit">${esc(unit.name)}</div>` : "";
  const role = isAdmin() ? "адміністратор" : isDisp() ? "диспетчер" : dispUnit() ? "диспетчер · кабінет" : isPogSup() ? ROLE_UA[me.role] : "";
  const IC = {
    user: `<svg viewBox="0 0 24 24" width="22" height="22" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round"><circle cx="12" cy="8" r="4"/><path d="M4 21c0-4 3.6-7 8-7s8 3 8 7"/></svg>`,
    key: `<svg viewBox="0 0 24 24" width="14" height="14" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round"><circle cx="15" cy="9" r="5"/><path d="M11.5 12.5 4 20m2-2 2 2"/></svg>`,
    out: `<svg viewBox="0 0 24 24" width="14" height="14" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M14 4H6a2 2 0 0 0-2 2v12a2 2 0 0 0 2 2h8"/><path d="M10 12h10m-3-3 3 3-3 3"/></svg>` };
  const curU = state.units.find((u) => u.id === state.unitId);
  // перемикач: окремі вкладки «Підрозділи», «ПОГ», «Окремі кабінети» — кожна зі своїм лічильником і пошуком
  const uGrp = (u) => (u.kind !== "pog" ? "unit" : u.solo ? "solo" : "pog");
  const uSorted = [...state.units].sort((a, b) => a.name.localeCompare(b.name, "uk"));
  const uCnt = { unit: 0, pog: 0, solo: 0 }; uSorted.forEach((u) => uCnt[uGrp(u)]++);
  const uTab0 = curU ? uGrp(curU) : "unit";
  const switcher = isAdmin() && state.units.length > 1 ? `<div class="usw js-usw">
      <button type="button" class="usw-btn js-usw-btn" title="Працювати з підрозділом"><span>${esc(curU ? curU.name : "Оберіть підрозділ")}${curU && curU.kind === "pog" ? (curU.solo ? " · окремий кабінет" : " · ПОГ") : ""}</span><span class="usw-ch">▾</span></button>
      <div class="usw-pop" hidden><div class="usw-tabs">${[["unit", "Підрозділи"], ["pog", "👮 ПОГ"], ["solo", "Окремі кабінети"]].filter(([k]) => k === "unit" || uCnt[k])
          .map(([k, t]) => `<button type="button" class="usw-tab ${k === uTab0 ? "on" : ""}" data-g="${k}">${t} <b>${uCnt[k]}</b></button>`).join("")}</div>
        <input class="usw-q" type="search" placeholder="🔍 Пошук…" autocomplete="off">
        <div class="usw-list">${uSorted.map((u) =>
          `<button type="button" class="usw-it ${u.id === state.unitId ? "on" : ""}" data-id="${u.id}" data-g="${uGrp(u)}">${esc(u.name)}${u.kind === "pog" ? `<span class="usw-sub"> · ${esc(u.parent_name || "—")}</span>` : ""}</button>`).join("")}</div>
        <div class="usw-none muted" hidden>Нічого не знайдено</div></div></div>` : "";
  const tab = (h, icon, label, extra = "") => `<a href="#/${h}" class="tile ${p === h || p.startsWith(h + "/") || (h === "entry" && !p) ? "on" : ""}">
    <span class="ti">${icon}</span><span class="tl">${label}${extra}</span><span class="chev">›</span></a>`;
  const pending = isAdmin() && state.pendingCount ? `<span class="badge">${state.pendingCount}</span>` : "";
  const stats = isAdmin() && state.userStats ? `<div class="who-stats">${statsHtml()}</div>` : "";
  content = String(content).replace(/<h2 class="display">((?:\p{Extended_Pictographic}|[✓✍])\uFE0F?)\s*/gu, '<h2 class="display ttl"><span class="ico">$1</span>');
  $app.innerHTML = `
  <header class="hero"><div class="wrap">
    <div class="topbar"><div class="logo"><img src="img/hub_icon_small.png" alt=""></div>
      <div class="brand"><div class="bname"><span class="display">UGI-Analytics</span>
        <span class="online ${navigator.onLine ? "" : "off"}"><i></i><b>${navigator.onLine ? "ON-LINE" : "OFF-LINE"}</b></span></div>
        <small>Управління головної інспекції ГУНП в Полтавській області</small></div>
      <div class="sp"></div>
      ${state.authUser ? `<div class="who"><div class="who-av">${IC.user}</div><div class="who-main">
        <div class="who-top"><b>${esc(me?.full_name || state.authUser.email)}</b>${role ? `<span class="who-role">${role}</span>` : ""}</div>
        ${whoUnit}${stats}
        <div class="who-links">${me && me.status === "active" ? `<a href="#/password">${IC.key} Змінити пароль</a><span class="who-sep"></span>` : ""}<a href="#" class="js-logout">${IC.out} Вийти</a></div></div></div>` : ""}
    </div>
    <div class="title-row"><h1 class="display"><span>Списання пального</span> <span>для <em>МВО</em></span></h1>
      <div class="chips">${unitChip}${switcher}
      ${DEMO ? `<span class="chip" style="border-color:#f87171;color:#fecaca">ДЕМО-РЕЖИМ · дані не зберігаються</span>` : ""}</div></div>
    ${nav && isDisp() ? `<nav class="tiles">${tab("disp", "🧮", "Диспетчер · перевірка розрахунку")}${dispUnit() ? tab("entry", "🏢", "Кабінет підрозділу") : ""}</nav>` : ""}
    ${nav && isPogSup() ? `<nav class="tiles">${me.role === "distsup" ? tab("distsup", "🏛", "Полтавський район") : tab("pogsup", "👮", "ПОГ області")}</nav>` : ""}
    ${nav && me && me.status === "active" && !isDisp() && !isPogSup() ? `<nav class="tiles">
      ${tab("entry", "💧", "Введення даних")}${tab("report", "📋", "Звіт і акти")}${tab("stock", "📦", "Одержане пальне <small style=\"opacity:.75;font-weight:600\">(бета версія)</small>")}${tab("fleet", "🚙", "Автопарк і реквізити")}${tab("archive", "📁", "Архів")}
      ${isAdmin() ? tab("disp", "🧮", "Режим диспетчера") + tab("admin", "🛡️", "Адміністрування", pending) : dispUnit() ? tab("disp", "🧮", "Режим диспетчера") : ""}</nav>` : ""}
  </div></header>
  <main class="wrap">${state.flash ? `<div class="flash ${state.flash[0]}">${esc(state.flash[1])}</div>` : ""}${content}</main>`;
  state.flash = null;
  $app.querySelector(".js-logout")?.addEventListener("click", async (e) => { e.preventDefault(); forgetSessionKeys(); await store.signOut(); go("#/login"); });
  const usw = $app.querySelector(".js-usw");
  if (usw) {
    const pop = usw.querySelector(".usw-pop"), q = usw.querySelector(".usw-q"), items = [...usw.querySelectorAll(".usw-it")];
    const norm = (t) => String(t).toLowerCase().replace(/['’`ʼ]/g, "").replace(/\s+/g, " ");
    let grp = usw.querySelector(".usw-tab.on")?.dataset.g || "unit";
    const filter = () => {
      const w = norm(q.value).trim().split(" ").filter(Boolean); let n = 0, first = true;
      for (const it of items) { const ok = it.dataset.g === grp && w.every((x) => norm(it.textContent).includes(x)); it.hidden = !ok; it.classList.toggle("hl", ok && first); if (ok) { n++; first = false; } }
      // у поточній вкладці нічого — підказати, де знайшлося
      const other = n ? [] : [...usw.querySelectorAll(".usw-tab")].filter((t) => t.dataset.g !== grp && w.length && items.some((it) => it.dataset.g === t.dataset.g && w.every((x) => norm(it.textContent).includes(x))));
      const none = usw.querySelector(".usw-none"); none.hidden = n > 0;
      none.textContent = other.length ? `Тут немає — є у вкладці «${other.map((t) => t.firstChild.textContent.trim()).join("», «")}»` : "Нічого не знайдено";
    };
    usw.querySelectorAll(".usw-tab").forEach((t) => t.addEventListener("click", () => {
      grp = t.dataset.g; usw.querySelectorAll(".usw-tab").forEach((x) => x.classList.toggle("on", x === t)); filter(); q.focus();
    }));
    const pick = (id) => { pop.hidden = true; if (!id || id === state.unitId) return; state.unitId = id; sessionStorage.setItem("unitCtx", id); render(); };
    const close = (e) => { if (!usw.contains(e.target)) { pop.hidden = true; document.removeEventListener("mousedown", close); } };
    usw.querySelector(".js-usw-btn").addEventListener("click", () => {
      pop.hidden = !pop.hidden;
      if (!pop.hidden) { q.value = ""; filter(); q.focus(); usw.querySelector(".usw-it.on")?.scrollIntoView({ block: "nearest" }); document.addEventListener("mousedown", close); }
    });
    q.addEventListener("input", filter);
    q.addEventListener("keydown", (e) => {
      const vis = items.filter((i) => !i.hidden), cur = vis.findIndex((i) => i.classList.contains("hl"));
      if (e.key === "Escape") pop.hidden = true;
      else if (e.key === "Enter") { e.preventDefault(); pick((vis[cur] || vis[0])?.dataset.id); }
      else if (e.key === "ArrowDown" || e.key === "ArrowUp") {
        e.preventDefault(); if (!vis.length) return;
        const nx = vis[(cur + (e.key === "ArrowDown" ? 1 : -1) + vis.length) % vis.length];
        items.forEach((i) => i.classList.remove("hl")); nx.classList.add("hl"); nx.scrollIntoView({ block: "nearest" });
      }
    });
    items.forEach((it) => it.addEventListener("click", () => pick(it.dataset.id)));
  }
}
function authCard(inner, width = 460) { return `<div class="auth" style="max-width:${width}px"><div class="panel">${inner}</div></div>`; }

// ============================================================ сторінки входу
function pageNotConfigured() {
  shell(authCard(`<h2 class="display">⚙️ Портал ще не налаштовано</h2>
    <p>Не заповнено параметри Firebase у файлі <code>js/config.js</code>.</p>
    <p class="muted">Для перегляду інтерфейсу без бази відкрийте <a href="?demo=1">демо-режим</a>.</p>`), { nav: false });
}

function pageLogin() {
  shell(authCard(`<h2 class="display">🔑 Вхід до порталу</h2>
    <form class="js-login" autocomplete="on">
      <label class="f">E-mail<input name="email" type="email" required autofocus autocomplete="username"></label>
      <label class="f">Пароль<input name="pw" type="password" required autocomplete="current-password"></label>
      <button class="btn primary">Увійти</button>
    </form>
    <p class="muted" style="margin-top:16px"><a href="#/forgot">Забули пароль?</a></p>
    <p class="muted">Немає облікового запису? <a href="#/register">Подати заявку на реєстрацію</a> — після підтвердження адміністратором ви зможете працювати.</p>`), { nav: false });
  $app.querySelector(".js-login").addEventListener("submit", async (e) => {
    e.preventDefault(); const f = e.target; busy(true);
    try { await store.signIn(f.email.value, f.pw.value); }
    catch (err) { if (err.code === "mfa-required") return pageMfaCode(); flash("err", store.errUa(err)); pageLogin(); }
    finally { busy(false); }
  });
}

// другий крок входу — код із телефона
function pageMfaCode() {
  shell(authCard(`<h2 class="display">🔐 Код із телефона</h2>
    <p class="muted">Відкрийте на телефоні застосунок-автентифікатор (Google Authenticator / Microsoft Authenticator) і введіть
      6-значний код для «Palyvo MVO».</p>
    <form class="js-mfa" autocomplete="off"><label class="f">Код<input name="code" inputmode="numeric" pattern="[0-9 ]{6,7}" maxlength="7" required autofocus
      autocomplete="one-time-code" style="font-size:24px;letter-spacing:6px;text-align:center"></label>
      <button class="btn primary">Увійти</button></form>
    ${(() => { const h = store.mfaHints ? store.mfaHints() : []; if (!h.length) return "";
      const d = (t) => { const x = new Date(t); return isNaN(x) ? "—" : x.toLocaleString("uk-UA", { dateStyle: "short", timeStyle: "short" }); };
      return `<p class="muted" style="margin-top:12px;font-size:.85rem">До облікового запису прив'язано застосунків: <b>${h.length}</b>
        (${h.map((x) => d(x.time)).join("; ")}). ${h.length > 1 ? "Підходить код з будь-якого з них." : ""}
        Якщо код не приймається — увімкніть на телефоні автоматичні дату й час і введіть свіжий код (не в останні секунди).</p>`; })()}
    <p class="muted" style="margin-top:14px"><a href="#/login" class="js-back">← Інший обліковий запис</a></p>`), { nav: false });
  $app.querySelector(".js-mfa").addEventListener("submit", async (e) => {
    e.preventDefault(); busy(true);
    try { await store.finishMfaSignIn(e.target.code.value); }
    catch (err) { flash("err", store.errUa(err)); if (String(err.message).includes("застаріла")) pageLogin(); else pageMfaCode(); }
    finally { busy(false); }
  });
  $app.querySelector(".js-back").addEventListener("click", (e) => { e.preventDefault(); pageLogin(); });
}

function pageForgot() {
  shell(authCard(`<h2 class="display">✉️ Відновлення пароля</h2>
    <p class="muted">Вкажіть e-mail, з яким реєструвалися, — надішлемо лист із посиланням для встановлення нового пароля.</p>
    <form class="js-forgot"><label class="f">E-mail<input name="email" type="email" required></label>
      <button class="btn primary">Надіслати лист</button></form>
    <p class="muted" style="margin-top:14px"><a href="#/login">← До входу</a></p>`), { nav: false });
  $app.querySelector(".js-forgot").addEventListener("submit", async (e) => {
    e.preventDefault(); busy(true);
    try { await store.resetPassword(e.target.email.value); flash("ok", "Якщо такий e-mail зареєстровано — лист надіслано. Перевірте також «Спам»."); go("#/login"); }
    catch (err) { flash("err", store.errUa(err)); pageForgot(); } finally { busy(false); }
  });
}

function profileFields(p = {}) {
  return `<label class="f">Підрозділ *<input name="unit" required value="${esc(p.requested_unit || "")}" placeholder="напр. Миргородський РВП ГУНП"></label>
    <label style="display:flex;gap:8px;align-items:center;margin:-4px 0 10px"><input type="checkbox" name="pog" ${p.pog_req ? "checked" : ""}> Я — поліцейський офіцер громади (ПОГ): звітую окремо за свій автомобіль</label>
    <label class="f">Прізвище, ім'я, по батькові *<input name="full_name" required value="${esc(p.full_name || "")}"></label>
    <div class="two"><label class="f">Посада *<input name="position" required value="${esc(p.position || "")}"></label>
      <label class="f">Телефон<input name="phone" value="${esc(p.phone || "")}"></label></div>`;
}
const readProfile = (f) => ({ requested_unit: f.unit.value.trim(), pog_req: !!(f.pog && f.pog.checked), full_name: f.full_name.value.trim(), position: f.position.value.trim(), phone: f.phone.value.trim() });

function pageRegister() {
  shell(authCard(`<h2 class="display">📝 Заявка на реєстрацію</h2>
    <p class="muted">Після підтвердження адміністратором ви отримаєте доступ до шаблону свого підрозділу.</p>
    <form class="js-reg" autocomplete="off">${profileFields()}
      <label class="f">E-mail * (буде логіном; на нього приходить лист для відновлення пароля)<input name="email" type="email" required autocomplete="username"></label>
      <div class="js-mailwarn flash err" style="display:none;margin:-4px 0 10px">⚠️ На скриньки <b>@ukr.net</b> листи порталу часто взагалі не доходять —
        їх блокує поштовий фільтр. Без листа не вийде підтвердити пошту й відновити пароль. Краще вкажіть <b>Gmail</b>.</div>
      <div class="note">Вкажіть <b>особисту пошту</b>, бажано <b>Gmail</b>. <mark>Не службову @police.gov.ua</mark>: захист службової пошти
        автоматично відкриває посилання з листів і через це скасовує прив'язку телефона для входу з кодом.
        <mark>Не бажано @ukr.net</mark>: листи порталу туди часто взагалі не доходять. На будь-яку пошту лист може потрапити в «Спам» — перевіряйте цю папку.</div>
      <div class="two"><label class="f">Пароль * (від 8 символів, літери й цифри)<input name="pw" type="password" required minlength="8" autocomplete="new-password"></label>
        <label class="f">Повторіть пароль *<input name="pw2" type="password" required minlength="8" autocomplete="new-password"></label></div>
      <button class="btn primary">Надіслати заявку</button></form>
    <p class="muted" style="margin-top:14px"><a href="#/login">← Повернутися до входу</a></p>`, 620), { nav: false });
  // попередження одразу під час введення адреси
  const mailIn = $app.querySelector(".js-reg [name=email]"), mailWarn = $app.querySelector(".js-mailwarn");
  mailIn.addEventListener("input", () => { mailWarn.style.display = BAD_MAIL.test(mailIn.value.trim()) ? "" : "none"; });
  $app.querySelector(".js-reg").addEventListener("submit", async (e) => {
    e.preventDefault(); const f = e.target;
    if (f.pw.value !== f.pw2.value) { flash("err", "Паролі не збігаються."); return pageRegister(); }
    const pp = pwProblem(f.pw.value); if (pp) { flash("err", pp); return pageRegister(); }
    if (/police\.gov\.ua$/i.test(f.email.value.trim())) { flash("err", "Службова пошта @police.gov.ua не підходить для порталу — вкажіть особисту, бажано Gmail."); return pageRegister(); }
    if (BAD_MAIL.test(f.email.value.trim()) && !confirm("На пошту @ukr.net листи порталу часто не доходять — тоді не вийде підтвердити пошту й відновити пароль.\n\nРекомендуємо вказати Gmail. Все одно продовжити з цією адресою?")) return;
    const prof = readProfile(f); busy(true);
    try {
      state.registering = true;
      await store.signUp(f.email.value, f.pw.value);
      await store.createMyProfile(prof);
      await store.sendVerify().catch(() => {});
      state.registering = false;
      await onAuthChanged(store.currentUser());
    } catch (err) { state.registering = false; flash("err", store.errUa(err)); pageRegister(); } finally { busy(false); }
  });
}

function pagePending() {
  shell(authCard(`<h2 class="display">⏳ Заявку надіслано</h2>
    <p>Адміністратор перевірить її та прив'яже ваш обліковий запис до підрозділу <b>${esc(state.me.requested_unit)}</b>.
      Після підтвердження оновіть сторінку — відкриється робоча частина порталу.</p>
    <div class="note">Під час першого входу після підтвердження портал попросить прив'язати телефон (застосунок Google Authenticator або Microsoft Authenticator) — це робиться один раз.</div>
    ${state.mfa && !state.mfa.emailVerified ? `<div class="flash info">✉️ Ми надіслали лист на <b>${esc(state.authUser.email)}</b> — перейдіть за посиланням у ньому,
      щоб підтвердити e-mail (перевірте й «Спам»). Без цього не вдасться налаштувати вхід із кодом із телефона.
      <br><button class="btn sm js-resend" style="margin-top:8px">Надіслати лист ще раз</button></div>` : ""}
    <button class="btn sky js-reload">🔄 Перевірити ще раз</button>`), { nav: false });
  $app.querySelector(".js-reload").addEventListener("click", async () => { await store.reloadUser().catch(() => {}); onAuthChanged(store.currentUser()); });
  $app.querySelector(".js-resend")?.addEventListener("click", async () => {
    try { await store.sendVerify(); flash("ok", "Лист надіслано ще раз."); } catch (err) { flash("err", store.errUa(err)); } pagePending();
  });
}

function pageBlocked() {
  shell(authCard(`<h2 class="display">⛔ Доступ закрито</h2>
    <p>Обліковий запис ${state.me.status === "rejected" ? "відхилено" : "заблоковано"}. Зверніться до адміністратора порталу.</p>`), { nav: false });
}

function pageNoProfile() {
  shell(authCard(`<h2 class="display">👤 Профіль не знайдено</h2>
    <p class="muted">Ваш обліковий запис видалено або заявку ще не створено. Можете подати заявку повторно.</p>
    <form class="js-reapply">${profileFields()}<button class="btn primary">Подати заявку</button></form>`, 620), { nav: false });
  $app.querySelector(".js-reapply").addEventListener("submit", async (e) => {
    e.preventDefault(); busy(true);
    try { await store.createMyProfile(readProfile(e.target)); await onAuthChanged(store.currentUser()); }
    catch (err) { flash("err", store.errUa(err)); pageNoProfile(); } finally { busy(false); }
  });
}

// Перший запуск: 1) обліковий запис адміністратора → 2) підтвердження e-mail → 3) підрозділ і ключ адміністратора
function pageSetup() {
  const lockedEmail = ADMIN_EMAIL && !DEMO ? ADMIN_EMAIL : "";
  const steps = (n) => `<p class="muted">Крок ${n} з 3 · далі — вхід із кодом із телефона</p>`;
  if (!state.authUser) {
    shell(authCard(`<h2 class="display">🚀 Перший запуск порталу</h2>${steps(1)}
      <p class="muted">Створіть обліковий запис адміністратора області${lockedEmail ? ` (лише для <b>${esc(lockedEmail)}</b>)` : ""}.</p>
      <form class="js-setup1" autocomplete="off">
        <label class="f">E-mail адміністратора<input name="email" type="email" required value="${esc(lockedEmail)}" ${lockedEmail ? "readonly" : ""}></label>
        <div class="two"><label class="f">Пароль (від 8 символів, літери й цифри)<input name="pw" type="password" required minlength="8"></label>
          <label class="f">Повторіть пароль<input name="pw2" type="password" required minlength="8"></label></div>
        <button class="btn primary">Далі</button></form>`, 640), { nav: false });
    $app.querySelector(".js-setup1").addEventListener("submit", async (e) => {
      e.preventDefault(); const f = e.target;
      if (f.pw.value !== f.pw2.value) { flash("err", "Паролі не збігаються."); return pageSetup(); }
      const pp = pwProblem(f.pw.value); if (pp) { flash("err", pp); return pageSetup(); }
      busy(true);
      try {
        try { await store.signUp(f.email.value, f.pw.value); await store.sendVerify().catch(() => {}); }
        catch (err) { if (err.code === "auth/email-already-in-use") await store.signIn(f.email.value, f.pw.value); else throw err; }
      } catch (err) { if (err.code === "mfa-required") return pageMfaCode(); flash("err", store.errUa(err)); pageSetup(); } finally { busy(false); }
    });
    return;
  }
  if (!state.mfa || !state.mfa.emailVerified) {
    shell(authCard(`<h2 class="display">✉️ Підтвердіть e-mail</h2>${steps(2)}
      <p>Ми надіслали лист на <b>${esc(state.authUser.email)}</b>. Відкрийте його та перейдіть за посиланням (перевірте й «Спам»),
        потім поверніться сюди й натисніть «Я підтвердив».</p>
      <div class="row"><button class="btn primary js-done">✓ Я підтвердив</button><button class="btn js-resend">Надіслати лист ще раз</button></div>
      <p class="muted" style="margin-top:14px"><a href="#" class="js-out">Вийти</a></p>`, 560), { nav: false });
    $app.querySelector(".js-done").addEventListener("click", async () => {
      busy(true);
      try { const ok = await store.reloadUser(); state.mfa = await store.mfaState(); if (!ok) flash("err", "E-mail ще не підтверджено — перейдіть за посиланням у листі."); }
      catch (err) { flash("err", store.errUa(err)); } finally { busy(false); }
      pageSetup();
    });
    $app.querySelector(".js-resend").addEventListener("click", async () => {
      try { await store.sendVerify(); flash("ok", "Лист надіслано ще раз."); } catch (err) { flash("err", store.errUa(err)); } pageSetup();
    });
    $app.querySelector(".js-out").addEventListener("click", async (e) => { e.preventDefault(); await store.signOut(); });
    return;
  }
  shell(authCard(`<h2 class="display">🛡️ Підрозділ і ключ адміністратора</h2>${steps(3)}
    <form class="js-setup" autocomplete="off">
      <label class="f">Ваш підрозділ<input name="unit" required value="УГІ ГУНП"></label>
      <div class="two"><label class="f">ПІБ<input name="full_name" required></label><label class="f">Посада<input name="position"></label></div>
      <div class="note">🔐 <b>Ключ адміністратора</b> — окрема фраза (не пароль від входу). Нею ви відкриваєте зведення
        по області й відновлюєте ключі підрозділів, якщо ті їх забудуть. Її не знає ніхто, крім вас, і її <b>неможливо відновити</b>:
        запишіть на папері й зберігайте як ключ від сейфа.</div>
      <div class="two"><label class="f">Ключ адміністратора (від 10 символів, краще фраза)<input name="ak" type="password" required minlength="10"></label>
        <label class="f">Повторіть ключ адміністратора<input name="ak2" type="password" required minlength="10"></label></div>
      <label style="display:flex;gap:8px;align-items:center;margin:10px 0"><input type="checkbox" name="ok" required> Я записав ключ адміністратора й зберігатиму його окремо від пароля</label>
      <button class="btn primary">Створити портал</button></form>`, 680), { nav: false });
  $app.querySelector(".js-setup").addEventListener("submit", async (e) => {
    e.preventDefault(); const f = e.target;
    if (f.ak.value !== f.ak2.value) { flash("err", "Ключі адміністратора не збігаються."); return pageSetup(); }
    const kp = X.passProblem(f.ak.value, "Ключ адміністратора"); if (kp) { flash("err", kp); return pageSetup(); }
    busy(true);
    try {
      const unitName = f.unit.value.trim();
      const settings = { ...C.DEFAULT_SETTINGS, dept: unitName, unit: unitName, act_owner: unitName, compiler: C.shortName(f.full_name.value) };
      const keys = await X.newAdminKeys(f.ak.value);
      await store.reloadUser().catch(() => {});
      await store.bootstrapAdmin({ full_name: f.full_name.value.trim(), position: f.position.value.trim(), phone: "", requested_unit: unitName },
        unitName, settings, keys);
      state.setupDone = true;
      flash("ok", "Портал створено. Залишилось налаштувати вхід із кодом із телефона.");
      await onAuthChanged(store.currentUser());
    } catch (err) { flash("err", store.errUa(err)); pageSetup(); } finally { busy(false); }
  });
}

// Обов'язковий двофакторний вхід: підтвердження e-mail → прив'язка застосунку-автентифікатора на телефоні
function pageMfaSetup(stage = {}) {
  const m = state.mfa || {};
  const out = `<p class="muted" style="margin-top:14px"><a href="#" class="js-out">Вийти</a></p>`;
  const bindOut = () => $app.querySelector(".js-out")?.addEventListener("click", async (e) => { e.preventDefault(); forgetSessionKeys(); await store.signOut(); });
  if (!m.emailVerified) {
    shell(authCard(`<h2 class="display">🔐 Захищений вхід · крок 1 з 2</h2>
      <p>Для роботи з порталом потрібен вхід із кодом із телефона. Спочатку підтвердіть e-mail <b>${esc(state.authUser.email)}</b>:
        натисніть «Надіслати лист», відкрийте лист і перейдіть за посиланням, потім натисніть «Я підтвердив».</p>
      <div class="row"><button class="btn sky js-send">✉️ Надіслати лист</button><button class="btn primary js-done">✓ Я підтвердив</button></div>${out}`, 560), { nav: false });
    $app.querySelector(".js-send").addEventListener("click", async () => {
      try { await store.sendVerify(); flash("ok", "Лист надіслано. Перевірте також «Спам»."); } catch (err) { flash("err", store.errUa(err)); } pageMfaSetup();
    });
    $app.querySelector(".js-done").addEventListener("click", async () => {
      busy(true);
      try { const ok = await store.reloadUser(); state.mfa = await store.mfaState(); if (!ok) flash("err", "E-mail ще не підтверджено — перейдіть за посиланням у листі."); }
      catch (err) { flash("err", store.errUa(err)); } finally { busy(false); }
      render();
    });
    return bindOut();
  }
  if (m.enrolled && !m.session) {
    // телефон уже прив'язано, а цей браузер пам'ятає старий вхід без коду — виходимо й просимо увійти з кодом
    flash("info", "Вхід із кодом для цього облікового запису вже налаштовано. Введіть пароль — далі портал попросить 6-значний код із телефона.");
    forgetSessionKeys(); store.signOut();
    return;
  }
  if (stage.needPw) {
    shell(authCard(`<h2 class="display">🔐 Підтвердіть пароль</h2>
      <p class="muted">З міркувань безпеки перед налаштуванням ще раз введіть пароль від порталу.</p>
      <form class="js-re"><label class="f">Пароль<input name="pw" type="password" required autofocus></label><button class="btn primary">Далі</button></form>${out}`), { nav: false });
    $app.querySelector(".js-re").addEventListener("submit", async (e) => {
      e.preventDefault(); busy(true);
      try { await store.reauth(e.target.pw.value); pageMfaSetup({ start: true }); } catch (err) { flash("err", store.errUa(err)); pageMfaSetup({ needPw: true }); } finally { busy(false); }
    });
    return bindOut();
  }
  if (!stage.secret) {
    shell(authCard(`<h2 class="display">🔐 Захищений вхід · крок 2 з 2</h2>
      <p>Встановіть на службовий або особистий смартфон безкоштовний застосунок <b>Google Authenticator</b> або <b>Microsoft Authenticator</b>
        (Google Play / App Store). Він щохвилини показує новий 6-значний код, який портал питатиме після пароля.</p>
      <div class="note">Це робиться <b>один раз</b> — під час першого входу. Надалі після пароля портал питатиме лише 6-значний код із застосунку.</div>
      <p class="muted">Інтернет на телефоні для кодів не потрібен.</p>
      <button class="btn primary js-start">Застосунок встановлено — показати QR-код</button>${out}`, 560), { nav: false });
    const start = async () => {
      busy(true);
      try { const sec = await store.startTotp(); pageMfaSetup({ secret: sec }); }
      catch (err) { if (err.code === "auth/requires-recent-login") return pageMfaSetup({ needPw: true }); flash("err", store.errUa(err)); pageMfaSetup(); }
      finally { busy(false); }
    };
    $app.querySelector(".js-start").addEventListener("click", start);
    if (stage.start) start();
    return bindOut();
  }
  const keyGroups = String(stage.secret.key).replace(/(.{4})/g, "$1 ").trim();
  shell(authCard(`<h2 class="display">🔐 Прив'яжіть телефон</h2>
    <ol style="line-height:1.7;padding-left:20px"><li>У застосунку натисніть «+» → «Сканувати QR-код» і наведіть камеру на код нижче.</li>
      <li>Введіть 6 цифр, які з'явилися в застосунку, і натисніть «Підтвердити».</li></ol>
    <div style="text-align:center;margin:12px 0"><div style="display:inline-block;padding:8px;background:#fff;border-radius:12px">${qrSvg(stage.secret.uri, 5)}</div></div>
    <p class="muted" style="text-align:center">Не сканується? Додайте вручну — назва «Palyvo MVO», ключ:<br><code style="font-size:15px;user-select:all">${esc(keyGroups)}</code></p>
    <form class="js-enroll" autocomplete="off"><label class="f">Код із застосунку<input name="code" inputmode="numeric" maxlength="7" required autofocus
      autocomplete="one-time-code" style="font-size:24px;letter-spacing:6px;text-align:center"></label>
      <button class="btn primary">Підтвердити</button></form>${out}`, 560), { nav: false });
  $app.querySelector(".js-enroll").addEventListener("submit", async (e) => {
    e.preventDefault(); busy(true);
    try {
      await store.finishTotp(e.target.code.value);
      state.mfa = await store.mfaState();
      store.log("mfa_enroll", "");
      if (state.mfa.session) { flash("ok", "Вхід із кодом налаштовано ✓"); await onAuthChanged(store.currentUser()); }
      else { flash("ok", "Вхід із кодом налаштовано ✓ Увійдіть ще раз: пароль, потім код із телефона."); forgetSessionKeys(); await store.signOut(); }
    } catch (err) { flash("err", store.errUa(err)); pageMfaSetup(stage); } finally { busy(false); }
  });
  bindOut();
}

// База ще працює за старими правилами доступу (без розділу для ключа адміністратора)
function pageRulesOld() {
  shell(authCard(`<h2 class="display">⚠️ Правила бази не оновлено</h2>
    <p>Вхід із кодом працює, але база Firestore ще працює за <b>старими правилами доступу</b>, тому портал не може створити ключ адміністратора.</p>
    <ol style="line-height:1.7;padding-left:20px"><li>Відкрийте console.firebase.google.com → проєкт <b>palyvo-mvo</b> → <b>Firestore Database</b> → вкладка <b>Rules</b>.</li>
      <li>Видаліть увесь текст і вставте вміст файлу <b>Правила_Firestore.txt</b> (найновішого).</li>
      <li>Натисніть <b>Publish</b>, зачекайте хвилину й натисніть кнопку нижче.</li></ol>
    <button class="btn primary js-recheck">🔄 Перевірити ще раз</button>`, 620));
  $app.querySelector(".js-recheck").addEventListener("click", () => onAuthChanged(store.currentUser()));
}

// Ключ адміністратора, якщо портал створено ще версією без шифрування
function pageAdminKeyCreate() {
  shell(authCard(`<h2 class="display">🛡️ Створіть ключ адміністратора</h2>
    <p>Портал переведено на шифрування даних. Залишилось створити <b>ключ адміністратора</b> — окрему фразу (не пароль від входу).
      Нею ви відкриваєте зведення по області й встановлюєте новий ключ підрозділу, якщо той його забуде.</p>
    <div class="note">Ключ адміністратора знаєте лише ви, і його <mark>неможливо відновити</mark>: запишіть на папері
      й зберігайте окремо від пароля, як ключ від сейфа.</div>
    <form class="js-akcreate" autocomplete="off">
      <div class="two"><label class="f">Ключ адміністратора (від 10 символів, краще фраза)<input name="ak" type="password" required minlength="10"></label>
        <label class="f">Повторіть ключ<input name="ak2" type="password" required minlength="10"></label></div>
      <label style="display:flex;gap:8px;align-items:center;margin:10px 0"><input type="checkbox" name="ok" required> Я записав ключ адміністратора й зберігатиму його окремо від пароля</label>
      <button class="btn primary">Створити ключ</button></form>`, 640));
  $app.querySelector(".js-akcreate").addEventListener("submit", async (e) => {
    e.preventDefault(); const f = e.target;
    if (f.ak.value !== f.ak2.value) { flash("err", "Ключі не збігаються."); return pageAdminKeyCreate(); }
    const kp = X.passProblem(f.ak.value, "Ключ адміністратора"); if (kp) { flash("err", kp); return pageAdminKeyCreate(); }
    busy(true);
    try {
      await store.createAdminKeys(await X.newAdminKeys(f.ak.value));
      state.adminKeyReady = true; store.log("admin_key_create", "");
      flash("ok", "Ключ адміністратора створено. Тепер створіть ключ свого підрозділу.");
      render();
    } catch (err) { flash("err", store.errUa(err)); pageAdminKeyCreate(); } finally { busy(false); }
  });
}

function pagePassword() {
  shell(authCard(`<h2 class="display">🔒 Зміна пароля</h2>
    <form class="js-pw"><label class="f">Поточний пароль<input name="old" type="password" required></label>
      <label class="f">Новий пароль (від 8 символів, літери й цифри)<input name="n1" type="password" required minlength="8"></label>
      <label class="f">Повторіть новий пароль<input name="n2" type="password" required minlength="8"></label>
      <button class="btn primary">Зберегти</button></form>
    ${isAdmin() ? `<hr style="border-color:rgba(148,163,184,.25);margin:22px 0"><h2 class="display">🛡️ Зміна ключа адміністратора</h2>
      <form class="js-akchange" autocomplete="off"><label class="f">Поточний ключ адміністратора<input name="old" type="password" required></label>
        <label class="f">Новий ключ (від 10 символів)<input name="n1" type="password" required minlength="10"></label>
        <label class="f">Повторіть новий ключ<input name="n2" type="password" required minlength="10"></label>
        <button class="btn sky">Змінити ключ адміністратора</button></form>` : ""}`));
  $app.querySelector(".js-akchange")?.addEventListener("submit", async (e) => {
    e.preventDefault(); const f = e.target;
    if (f.n1.value !== f.n2.value) { flash("err", "Нові ключі не збігаються."); return pagePassword(); }
    const kp = X.passProblem(f.n1.value, "Ключ адміністратора"); if (kp) { flash("err", kp); return pagePassword(); }
    busy(true);
    try { await store.setAdminPriv(await X.rewrapAdmin(await store.getAdminPriv(), f.old.value, f.n1.value)); store.log("admin_key_change", ""); flash("ok", "Ключ адміністратора змінено. Запишіть новий ключ."); go("#/entry"); }
    catch (err) { flash("err", store.errUa(err)); pagePassword(); } finally { busy(false); }
  });
  $app.querySelector(".js-pw").addEventListener("submit", async (e) => {
    e.preventDefault(); const f = e.target;
    if (f.n1.value !== f.n2.value) { flash("err", "Нові паролі не збігаються."); return pagePassword(); }
    const pp = pwProblem(f.n1.value); if (pp) { flash("err", pp); return pagePassword(); }
    busy(true);
    try { await store.changePassword(f.old.value, f.n1.value); flash("ok", "Пароль змінено."); go("#/entry"); }
    catch (err) { flash("err", store.errUa(err)); pagePassword(); } finally { busy(false); }
  });
}

// ============================================================ дані підрозділу (з розшифруванням)
class NeedKey extends Error { constructor(mode, unit) { super("need-key"); this.code = "need-key"; this.mode = mode; this.unit = unit; } }

// ключ даних підрозділу: з пам'яті вкладки → з цього комп'ютера → ключем адміністратора (якщо відкрито)
async function getUnitKey(u) {
  if (state.keys[u.id]) return state.keys[u.id];
  const cached = await X.keyCache.get(keyCacheId(u.id));
  if (cached) { state.keys[u.id] = cached; return cached; }
  if (isAdmin() && state.adminPriv && u.crypto && u.crypto.admin) {
    const dk = await X.unwrapByAdmin(u.crypto.admin, state.adminPriv);
    state.keys[u.id] = dk; return dk;
  }
  return null;
}
async function decUnit(u, dk) {
  const data = u.enc ? await X.decJson(dk, u.enc, X.aadUnit(u.id)) : { settings: u.settings || {}, vehicles: [] };
  u.settings = { ...C.DEFAULT_SETTINGS, ...(data.settings || {}), profile: u.profile || "", azs_first: !!u.azs_first };
  u.vehicles = (data.vehicles || []).map(C.normalizeVehicle);
  u.dk = dk;
  return u;
}
async function loadUnit(id = state.unitId) {
  const u = await store.getUnit(id);
  if (!u) return null;
  if (!u.crypto) throw new NeedKey("init", u);
  const dk = await getUnitKey(u);
  if (!dk) throw new NeedKey("unlock", u);
  const unit = await decUnit(u, dk);
  publishCatalog(unit);
  if (unit.kind === "pog") ensurePogKey(unit); else publishPogSeeds(unit);
  return unit;
}
// ПОГ: власна пара ключів — підрозділ шифрує нею копію своїх реквізитів і комісії
function ensurePogKey(unit) {
  // один раз на сесію (паралельні завантаження сторінки не створюють різних ключів)
  state.pogKeyJob = state.pogKeyJob || {};
  if (!state.pogKeyJob[unit.id]) state.pogKeyJob[unit.id] = ensurePogKeyNow(unit).finally(() => { setTimeout(() => { delete state.pogKeyJob[unit.id]; }, 0); });
  return state.pogKeyJob[unit.id].then((k) => { if (k) unit.pogkey = k; return k; });
}
async function ensurePogKeyNow(unit) {
  try {
    const fresh = await store.getUnit(unit.id);
    if (fresh && fresh.pogkey) unit.pogkey = fresh.pogkey;
    if (!unit.pogkey) {
      unit.pogkey = await X.newPogKeys(unit.dk, X.aadPogKey(unit.id));
      await store.updateUnit(unit.id, { pogkey: unit.pogkey });
    }
    if (state.pogKeyPub !== unit.id + "|" + unit.parent_id) {
      await store.savePogKey(unit.id, { parent_id: unit.parent_id || "", spki: unit.pogkey.spki, kid: unit.pogkey.kid });
      state.pogKeyPub = unit.id + "|" + unit.parent_id;
    }
    return unit.pogkey;
  } catch (err) { console.warn("Ключ ПОГ не оновлено:", err && err.message); return null; }
}
// підрозділ (або адміністратор) — копія реквізитів і комісії для своїх ПОГ, зашифрована ключем кожного ПОГ
async function publishPogSeeds(unit, settings = unit.settings) {
  try {
    if (isDisp() || unit.kind === "pog") return;
    // ключі ПОГ підрозділу — раз на 30 хв за сесію; уже надіслані реквізити пам'ятаються в браузері
    state.pogKeysC = state.pogKeysC || {};
    let kc = state.pogKeysC[unit.id];
    if (!kc || Date.now() - kc.t > 30 * 60e3) kc = state.pogKeysC[unit.id] = { t: Date.now(), keys: await store.listPogKeys(unit.id) };
    const keys = kc.keys; if (!keys.length) return;
    ensureInbox(unit);   // ключ підрозділу для частки ПОГ (пальне МВО підрозділу)
    const seed = C.pickSeed(settings); state.seedH = state.seedH || lsGet("palyvo-seedH") || {};
    for (const k of keys) {
      const h = await X.sha256(k.kid + "|" + unit.id + "|" + JSON.stringify(seed));
      if (state.seedH[k.pog_id] === h) continue;
      const sealed = await X.sealForDisp(seed, { spki: k.spki, kid: k.kid }, X.aadPogSeed(k.pog_id));
      await store.savePogSeed(k.pog_id, { ...sealed, h, parent_id: unit.id });
      state.seedH[k.pog_id] = h; lsSet("palyvo-seedH", state.seedH);
    }
  } catch (err) { console.warn("Реквізити для ПОГ не оновлено:", err && err.message); }
}
// довідник авто для диспетчера: лише назва, норма, пальне (без показників за місяці);
// публікується, коли змінився довідник або ключ диспетчера
async function publishCatalog(unit) {
  try {
    if (isDisp()) return;
    if (state.dispPub === undefined) state.dispPub = await store.getDispPub();
    const pub = state.dispPub; if (!pub) return;
    const cat = { unit: unit.kind === "pog" ? `${unit.parent_name || ""} · ${unit.name}` : unit.name, org: unit.settings.org || "", vehicles: unit.vehicles.filter((v) => v.active !== false)
      .map((v) => ({ id: v.id, name: C.vehName(v), rate: v.rate, month_norm_km: v.month_norm_km, fuel: v.fuel, ...(C.isWater(v) ? { kind: v.kind } : {}) })) };
    const h = await X.sha256(pub.kid + "|" + JSON.stringify(cat));
    // уже звіряли в цьому браузері — без читання з сервера (економія квоти)
    state.catH = state.catH || lsGet("palyvo-catH") || {};
    if (state.catH[unit.id] === h) return;
    const cur = await store.getFleetCat(unit.id);
    if (!cur || cur.h !== h) {
      const sealed = await X.sealForDisp(cat, pub, X.aadFleet(unit.id));
      await store.saveFleetCat(unit.id, { ...sealed, h, unit_name: unit.name, n: cat.vehicles.length });
    }
    state.catH[unit.id] = h; lsSet("palyvo-catH", state.catH);
  } catch (err) { console.warn("Довідник для диспетчера не оновлено:", err && err.message); }
}
// перенесення залишку на новий місяць: у ЦЗ — короткий вид як у реєстрі ЦЗ («т», «50/н+20/т»), без прізвищ МВО
const carryOpt = (unit) => (unit.profile === "cz" ? { endText: (r) => czForm(r, "end") } : {});
// щойно прочитаний запис місяця (для запису одразу після читання — без повторного читання з сервера)
const monthRaw = new Map();
async function readMonth(unit, ym) {
  const m = await store.getMonth(unit.id, ym);
  monthRaw.set(unit.id + "/" + ym, { m, t: Date.now() });
  if (!m) return null;
  return m.enc ? { ...m, ...(await X.decJson(unit.dk, m.enc, X.aadMonth(unit.id, ym))) } : m;
}
// скільки авто мають внесені дані (для журналу версій)
const filledN = (entries) => Object.values(entries || {}).filter((e) => e && ["odo_start", "odo_end", "fuel_start", "consumed_manual"].some((k) => e[k] !== undefined && e[k] !== "" && e[k] !== null)
  || Object.values((e && e.iss) || {}).some((x) => x !== "" && x != null)).length;
async function writeMonth(unit, ym, data, extra = {}) {
  // поточний запис читаємо обов'язково: не вдалося прочитати (мережа) — не пишемо взагалі
  const k0 = unit.id + "/" + ym, hit = monthRaw.get(k0); monthRaw.delete(k0);
  const raw = hit && Date.now() - hit.t < 4000 ? hit.m : await store.getMonth(unit.id, ym);
  const cur = raw ? (raw.enc ? { ...raw, ...(await X.decJson(unit.dk, raw.enc, X.aadMonth(unit.id, ym))) } : raw) : null;
  // накладні «Додатка 2» живуть у тому ж записі місяця — збереження карток авто їх не затирає
  if (!("stock" in data) && cur && cur.stock) data = { ...data, stock: cur.stock };
  // примітка до реєстру (ЦЗ) — у тому ж записі місяця; збереження карток її не чіпає
  if (!("notes" in data) && cur && cur.notes) data = { ...data, notes: cur.notes };
  // попередня версія — у журнал версій: якщо карток із даними стає менше, і не частіше ніж раз на 10 хв
  if (raw && raw.enc) {
    const was = filledN(cur.entries), now = filledN(data.entries), k = unit.id + "/" + ym;
    state.histAt = state.histAt || {};
    if (now < was || Date.now() - (state.histAt[k] || 0) > 30 * 60e3) {
      try { await store.saveHist(unit.id, { ym, enc: raw.enc, n: was, src_at: raw.updated_at || "" }); state.histAt[k] = Date.now(); }
      catch (err) { console.warn("Версію місяця не збережено:", err && err.message); }
    }
  }
  await store.saveMonth(unit.id, ym, await X.encJson(unit.dk, data, X.aadMonth(unit.id, ym)), extra);
}
async function listMonthsDec(unit) {
  const ms = await store.listMonths(unit.id);
  return Promise.all(ms.map(async (m) => (m.enc ? { ...m, ...(await X.decJson(unit.dk, m.enc, X.aadMonth(unit.id, m.ym))) } : m)));
}
async function writeUnit(unit, settings, vehicles) {
  await store.saveUnitData(unit.id, await X.encJson(unit.dk, { settings, vehicles }, X.aadUnit(unit.id)), vehicles.filter((v) => v.active !== false).length);
  await publishCatalog({ ...unit, settings, vehicles: vehicles.map(C.normalizeVehicle) });
  if (unit.kind !== "pog") await publishPogSeeds(unit, settings);
}
async function rememberKey(unitId, dk, remember) {
  const locked = await X.lockDown(dk);
  state.keys[unitId] = locked;
  if (remember) await X.keyCache.put(keyCacheId(unitId), locked);
}
// --- ПОГ ↔ підрозділ: пальне, видане ПОГ від МВО підрозділу, списує підрозділ.
// Підрозділ має пару ключів (unit.pogkey; відкритий — у unitinbox), ПОГ шифрує ним свою «частку МВО підрозділу» за місяць.
async function ensureInbox(unit) {
  try {
    if (unit.kind === "pog" || isDisp()) return;
    if (!unit.pogkey) {
      const fresh = await store.getUnit(unit.id);
      unit.pogkey = (fresh && fresh.pogkey) || await X.newPogKeys(unit.dk, X.aadPogKey(unit.id));
      if (!(fresh && fresh.pogkey)) await store.updateUnit(unit.id, { pogkey: unit.pogkey });
    }
    const pubC = lsGet("palyvo-inbox") || {};
    if (pubC[unit.id] !== unit.pogkey.kid) {
      await store.saveUnitInbox(unit.id, { spki: unit.pogkey.spki, kid: unit.pogkey.kid });
      pubC[unit.id] = unit.pogkey.kid; lsSet("palyvo-inbox", pubC);
    }
  } catch (err) { console.warn("Ключ підрозділу для ПОГ не створено:", err && err.message); }
}
// ПОГ: надіслати підрозділу частку місяця (авто, пробіг, джерела МВО підрозділу: залишки, видане, витрачене)
async function publishShare(unit, ym, rows) {
  try {
    if (unit.kind !== "pog" || !unit.parent_id) return;
    const part = rows.filter((r) => !r.shared && C.hasParentPart(r)).map((r) => C.splitPart(r, true))
      .filter((p) => p.startC || p.issuedC || p.consC || p.endC);
    const st0 = state.shareH = state.shareH || lsGet("palyvo-shareH") || {};
    const k = unit.id + "_" + ym;
    if (!part.length && !st0[k]) return;
    const pub = await store.getUnitInbox(unit.parent_id);
    if (!pub) { console.warn("Підрозділ ще не має ключа для частки ПОГ"); return; }
    const data = { pog_name: unit.name, rows: part.map((p) => ({
      vid: p.vehicle.id, vehicle: { name: p.vehicle.name, plate: p.vehicle.plate || "", fuel: p.vehicle.fuel, rate: p.vehicle.rate, month_norm_km: p.vehicle.month_norm_km, kind: p.vehicle.kind || "" },
      km: p.km, sources: p.sources.map((x) => ({ id: x.id, fuel: x.fuel, form: x.form, supplier: x.supplier, mvo: x.mvo, label: x.label })),
      startBy: p.startBy, issued: p.issued, consBy: p.consBy, endBy: p.endBy })) };
    const h = await X.sha256(pub.kid + "|" + JSON.stringify(data));
    if (st0[k] === h) return;
    const sealed = await X.sealForDisp(data, { spki: pub.spki, kid: pub.kid }, `pogshare:${unit.parent_id}:${ym}`);
    await store.savePogShare(k, { ...sealed, h, parent_id: unit.parent_id, pog_id: unit.id, ym });
    st0[k] = h; lsSet("palyvo-shareH", st0);
  } catch (err) { console.warn("Частку для підрозділу не надіслано:", err && err.message); }
}
// підрозділ: частки своїх ПОГ за місяць → рядки реєстру й актів (лише перегляд), джерела — підрозділу
async function sharedRows(unit, ym, sources) {
  if (unit.kind === "pog" || !unit.pogkey) return [];
  state.shareC = state.shareC || {};
  const ck = unit.id + "/" + ym, c = state.shareC[ck];
  let docs;
  if (c && Date.now() - c.t < 120e3) docs = c.docs;
  else { try { docs = await store.listPogShares(unit.id, ym); } catch { return []; } state.shareC[ck] = { t: Date.now(), docs }; }
  if (!docs.length) return [];
  let priv; try { priv = await X.openPogPriv(unit.dk, unit.pogkey, X.aadPogKey(unit.id)); } catch { return []; }
  const n = (t) => String(t || "").toLowerCase().replace(/\s+/g, " ").trim();
  const out = [];
  for (const d of docs) {
    let data; try { data = await X.openForDisp(d, priv, `pogshare:${unit.id}:${ym}`); } catch { continue; }
    for (const x of data.rows || []) {
      // джерело ПОГ → джерело підрозділу (вид, форма, постачальник, МВО); не знайшли — окрема колонка
      const map = {}, srcs = [];
      for (const ps of x.sources) {
        const cand = sources.filter((s) => n(s.form) === n(ps.form) && (!ps.mvo || !s.mvo || n(s.mvo) === n(ps.mvo)));
        const hit = cand.find((s) => n(s.fuel) === n(ps.fuel) && n(s.supplier) === n(ps.supplier)) || cand.find((s) => !s.fuel || !ps.fuel || n(s.fuel) === n(ps.fuel)) || cand[0];
        const t = hit || { ...ps, id: "pog:" + ps.id, parent_mvo: false };
        map[ps.id] = t.id; if (!srcs.includes(t)) srcs.push(t);
      }
      const re = (o) => { const r = {}; for (const [id, v] of Object.entries(o || {})) r[map[id]] = (r[map[id]] || 0) + v; return r; };
      const sum = (o) => Object.values(o).reduce((a, v) => a + v, 0);
      const startBy = re(x.startBy), issued = re(x.issued), consBy = re(x.consBy), endBy = re(x.endBy);
      const vehicle = C.normalizeVehicle({ ...x.vehicle, id: `pog:${d.pog_id}:${x.vid}`, name: `${x.vehicle.name} (${data.pog_name || "ПОГ"})`, active: true });
      out.push({ vehicle, entry: {}, sources: srcs, mainId: null, km: x.km, normC: sum(consBy), consC: sum(consBy), startC: sum(startBy), issuedC: sum(issued), endC: sum(endBy),
        startBy, issued, consBy, endBy, keep: [], errors: [], warnings: [], empty: false, startSplit: true, shared: true, dual: false, xferC: 0, startParts: [] });
    }
  }
  return out;
}
async function monthState(unit, ym) {
  const saved = await readMonth(unit, ym);
  let entries, carried = null;
  const sources = C.monthSources(unit.settings, saved && saved.sources);
  if (saved) entries = saved.entries || {};
  else {
    const prev = await readMonth(unit, C.prevYm(ym));
    const prevSources = C.monthSources(unit.settings, prev && prev.sources, true);
    entries = prev ? C.carryOver(unit.vehicles, { entries: prev.entries || {}, snapshot: prev.snapshot || {}, frozen: prev.closed ? prev.frozen : null }, sources, prevSources, carryOpt(unit)) : {};
    if (prev) carried = C.prevYm(ym);
  }
  const vehicles = C.monthVehicles(unit.vehicles, { entries, snapshot: (saved && saved.snapshot) || {} }, sources);
  const shared = await sharedRows(unit, ym, sources);
  return { saved, entries, carried, vehicles, sources, shared };
}
async function rowsFor(unit, ym) { return (await monthView(unit, ym)).rows; }
// керівництво ПОГ: ключ даних кабінету ПОГ загортається відкритим ключем керівництва (лише для кабінетів ПОГ)
async function wrapForPogSup(unitId, dk, pub) {
  pub = pub || await store.getPogSupPub(); if (!pub) return false;
  const w = await X.wrapForAdmin(dk, pub);
  await store.updateUnit(unitId, { supwrap: { ...w, kid: pub.kid } });
  return true;
}
// Полтавський район: «Полтавський РУП (ГУНП)» і підрозділи, назва яких закінчується на «ПРУП» / «ПРУП ГУНП» / «Полтавського РУП (ГУНП)»
const isDistName = (name) => /полтавськ\S*\s+руп/i.test(name || "") || /(^|[\s«"(])пруп(\s+гунп)?[\s»")]*$/i.test(String(name || "").trim());
const isPoltavaDist = (u) => u && u.kind !== "pog" && isDistName(u.name);
// керівництво району бачить лише ПОГ, що служать у підрозділах району (авто самих підрозділів — ні)
const isDistPog = (u, regular) => {
  if (!u || u.kind !== "pog" || u.solo) return false;
  const par = (regular || []).find((x) => x.id === u.parent_id);
  return isDistName(par ? par.name : u.parent_name);
};
// адміністратор: позначити ПОГ району (dist) і загорнути їхні ключі для керівництва району; з підрозділів позначку знімаємо
async function syncDistSupAccess(regular, pogs, users) {
  if (!state.adminPriv) return 0;
  const pub = await store.getDistSupPub(); let n = 0; const errs = [];
  for (const u of [...regular, ...pogs]) try {
    const inD = isDistPog(u, regular);
    if (!inD) { if (u.dist || u.dswrap) { await store.updateUnit(u.id, { dist: "", dswrap: null }); u.dist = ""; u.dswrap = null; n++; } continue; }
    const upd = {};
    if (u.dist !== "poltava") upd.dist = "poltava";
    if (pub && u.crypto && u.crypto.admin && (!u.dswrap || u.dswrap.kid !== pub.kid)) {
      const dk = await X.unwrapByAdmin(u.crypto.admin, state.adminPriv, true);
      upd.dswrap = { ...(await X.wrapForAdmin(dk, pub)), kid: pub.kid };
    }
    if (Object.keys(upd).length) { await store.updateUnit(u.id, upd); Object.assign(u, upd); n++; }
  } catch (err) { errs.push(`${u.name}: ${store.errUa(err)}`); }
  // користувачі ПОГ району — позначка dist, щоб керівництво району бачило, хто це (ПІБ, посада, телефон)
  const distIds = new Set(pogs.filter((u) => isDistPog(u, regular)).map((u) => u.id));
  for (const x of users || []) try {
    const want = distIds.has(x.unit_id) ? "poltava" : "";
    if ((x.dist || "") !== want) { await store.updateUser(x.uid, { dist: want }); x.dist = want; n++; }
  } catch (err) { errs.push(`${x.full_name || x.email}: ${store.errUa(err)}`); }
  state.distSyncErr = errs;
  return n;
}
// адміністратор: відкрити кабінети ПОГ для керівництва ПОГ і позначити користувачів-ПОГ
async function syncPogSupAccess(pogs, users) {
  if (!state.adminPriv) return 0;
  const pub = await store.getPogSupPub(); let n = 0;
  for (const u of pogs) {
    if (u.solo) continue;                                        // окремий кабінет працівника — не ПОГ
    if (pub && u.crypto && u.crypto.admin && (!u.supwrap || u.supwrap.kid !== pub.kid)) {
      const dk = await X.unwrapByAdmin(u.crypto.admin, state.adminPriv, true);
      await wrapForPogSup(u.id, dk, pub); n++;
    }
  }
  for (const x of users) if (!x.pog && pogs.some((u) => u.id === x.unit_id && !u.solo)) await store.updateUser(x.uid, { pog: true });
  return n;
}
// реквізити підрозділу (для копіювання до кабінету ПОГ) — адміністратор розшифровує своїм ключем
async function parentSettings(parent) {
  const fresh = await store.getUnit(parent.id);
  if (!fresh) throw new Error("Підрозділ не знайдено.");
  if (!fresh.crypto) return { ...C.DEFAULT_SETTINGS, ...(fresh.settings || {}) };
  return (await decUnit(fresh, await getUnitKey(fresh))).settings;
}
// місяць для перегляду й документів: закритий — зі знімка (як у день закриття), відкритий — розрахунок за поточними даними
// джерела місяця + окремі колонки для частки ПОГ, яких немає серед джерел підрозділу
function withShared(sources, shared) {
  const extra = []; for (const r of shared || []) for (const x of r.sources) if (!sources.some((s) => s.id === x.id) && !extra.some((e) => e.id === x.id)) extra.push(x);
  if (!extra.length) return sources;
  const out = [...sources, ...extra]; for (const k of ["legacy", "issuedFirst", "azsFirst", "issFirstScope"]) out[k] = sources[k]; return out;
}
function viewOf(unit, st) {
  const fz = st.saved && st.saved.closed && st.saved.frozen;
  if (fz) { const rows = C.frozenRows(fz); rows.notes = fz.notes || st.saved.notes || []; return { st, rows, S: { ...C.DEFAULT_SETTINGS, ...fz.settings }, acts: fz.acts, closed: st.saved }; }
  const rows = [...st.vehicles.map((v) => C.calcRow(v, st.entries[v.id], st.sources)), ...(st.shared || [])];
  rows.sources = withShared(st.sources, st.shared); rows.notes = (st.saved && st.saved.notes) || [];
  return { st, rows, S: unit.settings, acts: C.actList(rows, unit.settings), closed: null };
}
async function monthView(unit, ym) { return viewOf(unit, await monthState(unit, ym)); }
// ------------------------------------------------------------ «Додаток 2»: накладні МВО
async function carriedStock(unit, ym) {
  const pym = C.prevYm(ym); const prev = await readMonth(unit, pym); if (!prev) return null;
  if (prev.closed && prev.frozen && prev.frozen.stock) return ST.carryStock(prev.frozen.stock);
  if (!prev.stock) return null;
  const pv = await monthView(unit, pym);
  return ST.carryStock(ST.calcStock(prev.stock, pv.rows, pv.rows.sources, pv.S, pym));
}
/** Звіт «Додаток 2» місяця: {res, stock, carried, frozen}. Закритий місяць — зі знімка. */
async function stockOf(unit, ym, v) {
  const fz = v.closed && v.closed.frozen && v.closed.frozen.stock;
  if (fz) return { res: fz, stock: null, carried: false, frozen: true };
  let stock = v.st.saved && v.st.saved.stock, carried = false;
  if (!stock) { stock = await carriedStock(unit, ym); carried = !!(stock && stock.lines.length); }
  stock = stock || { lines: [] };
  const res = ST.calcStock(stock, v.rows, v.rows.sources, v.S, ym);
  res.issTotalNo = C.registerLayout(v.rows, v.rows.sources, v.S).issTotalNo;
  return { res, stock, carried, frozen: false };
}
const stockFile = (ym) => `Додаток_2_Звіт_про_одержане_і_видане_пальне_${ym}.docx`;
const closedNote = (m) => `🔒 Місяць закрито ${esc(m.closed_at || "")}${m.closed_name ? " · " + esc(m.closed_name) : ""} — дані й документи не змінюються`;
// закрити місяць: знімок джерел, реквізитів, авто і готових результатів
async function closeMonth(unit, ym) {
  const v = await monthView(unit, ym);
  const st = v.st;
  const frozen = C.freezeMonth(v.rows, unit.settings, st.sources);
  const so = await stockOf(unit, ym, v);
  if (so.res.lines.length) frozen.stock = JSON.parse(JSON.stringify(so.res));
  if (st.saved && st.saved.notes && st.saved.notes.length) frozen.notes = st.saved.notes;
  const snapshot = Object.fromEntries(st.vehicles.map((x) => [x.id, x]));
  // відкрито в базі лише позначку «закрито» (для правил доступу); хто й коли закрив — у зашифрованих даних
  await writeMonth(unit, ym, { entries: st.entries, snapshot, sources: st.sources.map((x) => ({ ...x })), frozen,
    closed_at: new Date().toLocaleString("sv-SE").slice(0, 16), closed_name: state.me.full_name || state.authUser.email }, { closed: true });
  store.log("month_close", ym, unit.id);
}
async function reopenMonth(unit, ym) {
  const m = await readMonth(unit, ym);
  await writeMonth(unit, ym, { entries: m.entries || {}, snapshot: m.snapshot || {}, sources: m.sources || [] });
  store.log("month_reopen", ym, unit.id);
}

// ------------------------------------------------------------ ключ підрозділу: створення / введення
const rememberBox = `<label style="display:flex;gap:8px;align-items:center;margin:10px 0"><input type="checkbox" name="remember" checked>
  Запам'ятати ключ на цьому комп'ютері (не ставте на чужому чи спільному комп'ютері)</label>`;
function adminKeyForm(note = "") {
  return `<form class="js-akey panel" style="background:rgba(2,6,23,.45)" autocomplete="off"><h3>🔐 Ключ адміністратора</h3>
    <p class="muted">${note || "Потрібен, щоб відкривати дані підрозділів. Діє до закриття вкладки або виходу."}</p>
    <div class="row"><label class="f" style="flex:1;min-width:260px">Ключ адміністратора<input name="ak" type="password" required></label>
      <button class="btn primary">Відкрити</button></div></form>`;
}
function bindAdminKeyForm(after) {
  $app.querySelector(".js-akey")?.addEventListener("submit", async (e) => {
    e.preventDefault(); busy(true);
    try { state.adminPriv = await X.unlockAdmin(await store.getAdminPriv(), e.target.ak.value); store.log("admin_key_open", ""); flash("ok", "Ключ адміністратора відкрито."); }
    catch (err) { flash("err", store.errUa(err)); } finally { busy(false); }
    after ? after() : render();
  });
}
function pageUnitKey(mode, u) {
  const mine = state.me.unit_id === u.id;
  if (mode === "init") {
    shell(`<div class="auth" style="max-width:680px"><div class="panel"><h2 class="display">🔑 Створіть ключ підрозділу</h2>
      <div class="note"><p><b class="hl">${esc(u.name)}</b> <i>(автопарк, реквізити, показники за місяці)</i> шифруються ще у вашому браузері — у базі
        вони лежать як незрозумілий набір символів. Відкрити їх можна лише <b>ключем підрозділу</b>.</p>
      <ul><li>Придумайте фразу з кількох слів (від 10 символів), наприклад <i>«Лубни-пальне-синій-кіт»</i>.</li>
        <li>Передайте її колегам свого підрозділу особисто чи службовим порядком — <mark>не через пошту чи месенджери</mark>.</li>
        <li>Кожен колега введе її один раз на своєму комп'ютері.</li>
        <li>Якщо ключ забудуть усі — адміністратор порталу зможе встановити новий, дані не загубляться.</li></ul></div>
      ${mine ? "" : `<div class="flash info">Ви створюєте ключ для чужого підрозділу — не забудьте передати його цьому підрозділу.</div>`}
      <form class="js-kinit" autocomplete="off"><div class="two">
        <label class="f">Ключ підрозділу<input name="k1" type="password" required minlength="10"></label>
        <label class="f">Повторіть ключ<input name="k2" type="password" required minlength="10"></label></div>${rememberBox}
        <button class="btn primary">Створити ключ і продовжити</button></form></div></div>`);
    $app.querySelector(".js-kinit").addEventListener("submit", async (e) => {
      e.preventDefault(); const f = e.target;
      if (f.k1.value !== f.k2.value) { flash("err", "Ключі не збігаються."); return pageUnitKey(mode, u); }
      const kp = X.passProblem(f.k1.value, "Ключ підрозділу"); if (kp) { flash("err", kp); return pageUnitKey(mode, u); }
      busy(true);
      try {
        const pub = await store.getAdminPub();
        const dk = await X.newDataKey();
        const cryptoObj = { v: 1, pass: await X.wrapWithPass(dk, f.k1.value, X.aadPass(u.id)), admin: await X.wrapForAdmin(dk, pub) };
        const enc = await X.encJson(dk, { settings: { ...C.DEFAULT_SETTINGS, ...(u.settings || {}) }, vehicles: u.vehicles || [] }, X.aadUnit(u.id));
        await store.initUnitCrypto(u.id, cryptoObj, enc, (u.vehicles || []).length);
        if (u.kind === "pog" && !u.solo) await wrapForPogSup(u.id, dk).catch(() => {});
        await rememberKey(u.id, dk, f.remember.checked);
        store.log("unit_key_create", "", u.id);
        flash("ok", "Ключ підрозділу створено. Дані підрозділу тепер шифруються.");
        render();
      } catch (err) {
        if (err.code === "already-init") { flash("info", "Колега вже створив ключ цього підрозділу — введіть його."); return render(); }
        flash("err", store.errUa(err)); pageUnitKey(mode, u);
      } finally { busy(false); }
    });
    return;
  }
  shell(`<div class="auth" style="max-width:620px"><div class="panel"><h2 class="display">🔑 Ключ підрозділу</h2>
    <div class="note"><p>Дані підрозділу <b class="hl">${esc(u.name)}</b> зашифровано. Введіть ключ підрозділу — його знають ваші колеги, які працюють із порталом.</p></div>
    <form class="js-kopen" autocomplete="off"><label class="f">Ключ підрозділу<input name="k" type="password" required autofocus></label>${rememberBox}
      <button class="btn primary">Відкрити</button></form>
    <p class="muted" style="margin-top:12px">Ніхто не пам'ятає ключ? Зверніться до адміністратора порталу — він встановить новий ключ, дані збережуться.</p></div>
    ${isAdmin() ? adminKeyForm("Як адміністратор ви можете відкрити будь-який підрозділ своїм ключем адміністратора.") : ""}</div>`);
  $app.querySelector(".js-kopen").addEventListener("submit", async (e) => {
    e.preventDefault(); const f = e.target; busy(true);
    try {
      // ключ часто копіюють із месенджера з пробілом/переносом на краях — пробуємо і як введено, і без них
      const raw = f.k.value, clean = raw.replace(/\u00a0/g, " ").trim();
      // завжди свіжий запис підрозділу: якщо адміністратор щойно встановив новий ключ, а сторінка відкрита давно
      const fresh = await store.getUnit(u.id).catch(() => null); if (fresh && fresh.crypto) u = fresh;
      let dk;
      try { dk = await X.unwrapWithPass(u.crypto.pass, raw, X.aadPass(u.id)); }
      catch (e1) { if (clean === raw || e1.code !== "wrong-key") throw e1; dk = await X.unwrapWithPass(u.crypto.pass, clean, X.aadPass(u.id)); }
      await rememberKey(u.id, dk, f.remember.checked);
      render();
    } catch (err) { flash("err", store.errUa(err)); pageUnitKey(mode, u); } finally { busy(false); }
  });
  bindAdminKeyForm();
}

// ============================================================ введення даних
// реєстр «Додаток 6»: звичайний — Word; кабінет у режимі ЦЗ — Excel (як реєстр ЦЗ)
// fmt "xlsx" — звичайний підрозділ у Excel (той самий вигляд, що й Word)
const XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
async function downloadRegister(unit, settings, ym, rows, sources, fmt) {
  // ПОГ: пальне від МВО підрозділу списує підрозділ — у реєстрі ПОГ лише власне пальне
  if (unit.kind === "pog" && rows.some(C.hasParentPart)) {
    const own = rows.map((r) => (C.hasParentPart(r) ? C.splitPart(r, false) : r));
    own.notes = rows.notes; sources = sources.filter((x) => !C.isParentSrc(x)); own.sources = sources; rows = own;
  }
  if (fmt === "xlsx" && unit.profile !== "cz") { downloadBytes(buildRegisterXlsx(settings, ym, rows, sources), `Додаток_6_Реєстр_пального_${ym}.xlsx`, XLSX_MIME); return; }
  if (unit.profile === "cz") {
    downloadBytes(buildCzRegister({ ...settings, profile: "cz" }, ym, rows, sources), `Додаток_6_Реєстр_ЦЗ_${ym}.xlsx`,
      "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet");
  } else await download(buildRegister(window.docx, settings, ym, rows, sources), `Додаток_6_Реєстр_пального_${ym}.docx`);
}
const regLabel = (unit) => (unit.profile === "cz" ? "(Excel)" : "(Word)");
async function pageEntry(q) {
  const unit = await loadUnit();
  if (!unit) return shell(`<div class="panel">Підрозділ не знайдено.</div>`);
  if (!unit.vehicles.length) return go("#/fleet?new=1");
  const ym = currentYm(q);
  const st = await monthState(unit, ym);
  if (st.saved && st.saved.closed && st.saved.frozen) {
    // закритий місяць — лише перегляд (як у день закриття)
    const v = viewOf(unit, st);
    shell(`<div class="row" style="justify-content:space-between;margin-top:14px">${monthPicker(ym, "#/entry")}
        <div style="flex:1;min-width:280px"><div class="flash ok" style="margin:0">${closedNote(st.saved)}</div></div></div>
      <div id="kpi"></div>
      <div class="panel"><h2>${esc(v.S.title)} за ${C.monthTitle(ym)}</h2><div class="tblwrap">${U.previewHtml(v.rows, v.S, v.rows.sources)}</div>
        <div class="row" style="margin-top:12px"><a class="btn sky" href="#/report?ym=${ym}">🧾 Реєстр і акти</a>
          ${isAdmin() ? `<button class="btn js-reopen">🔓 Відкрити для змін</button>` : `<span class="muted">Змінити закритий місяць може лише адміністратор.</span>`}</div></div>`);
    bindMonthPicker();
    $app.querySelector("#kpi").innerHTML = U.kpiHtml(v.rows, v.rows.map((r) => C.statusOf(r, r.entry || {})), C.MONTHS_UA[C.parseYm(ym)[1] - 1]);
    $app.querySelector(".js-reopen")?.addEventListener("click", async () => {
      if (!confirm(`Відкрити ${C.monthTitle(ym)} для змін?`)) return;
      busy(true); try { await reopenMonth(unit, ym); flash("ok", "Місяць відкрито для змін. Після виправлень закрийте його знову на сторінці «Звіт і акти»."); } catch (err) { flash("err", store.errUa(err)); } finally { busy(false); }
      render();
    });
    return;
  }
  const entries = st.entries;
  const SRC = st.sources;
  // діагностика (лише якщо ввімкнено вручну в цій вкладці): дані відкритого місяця для перевірки розрахунку
  try { if (sessionStorage.getItem("palyvo-dbg") === "1") window.__palyvoDbg = { SRC, entries, vehicles: st.vehicles, settings: unit.settings }; } catch { /* */ }
  const simple = !!SRC.legacy;          // стандартні джерела: картка як раніше
  const inp = (name, val, ph, step = "0.01", cls = "") => `<input type="number" inputmode="decimal" min="0" step="${step}" name="${name}" placeholder="${ph}" value="${val ?? ""}"${cls ? ` class="${cls}"` : ""}>`;
  const lv = (c) => (c ? C.cToNum(c) : "");
  const RU = (v) => (C.isWater(v) ? "мотогод" : "км"), RS = (v) => (C.isWater(v) ? "0.01" : "1");
  const mainTitle = (r) => { const m = r.sources.find((x) => x.id === r.mainId); return m ? C.sourceTitle(m) : ""; };
  const tiles = (v, r, e) => {
    if (simple) {
      return `<div class="f4">${r.sources.map((x) => `<div><label title="${esc(C.sourceTitle(x))}">${esc(C.sourceTitle(x))}</label>${inp("iss." + x.id, lv(r.issued[x.id]), "—")}</div>`).join("")}</div>`;
    }
    // інші активні джерела (інший вид пального) — сховані, відкриваються кнопкою
    const extra = SRC.filter((x) => x.active && !r.sources.some((y) => y.id === x.id));
    return `<div class="srcs">${[...r.sources, ...extra].map((x) => `<div class="srct${x.id === r.mainId ? " main" : ""}${r.sources.includes(x) ? "" : " extra"}" data-sid="${x.id}">
        <div class="st" title="${esc(C.sourceTitle(x))}">${esc(C.sourceTitle(x))}${x.id === r.mainId ? ` <span class="mb">основне</span>` : ""}</div>
        <div class="sr"><div><label>Видано</label>${inp("iss." + x.id, lv(r.issued[x.id]), "—")}</div>
          <div class="sp"><label>Початок</label><b class="js-s">${C.fmtC(r.startBy[x.id] || 0)}</b></div></div>
        <div class="sc"><span>Витрачено <b class="js-c">${C.fmtC(r.consBy[x.id] || 0)}</b>${inp("cons." + x.id, e.split && e.cons ? e.cons[x.id] : lv(r.consBy[x.id]), "0", "0.01", "js-ci")}</span>
          <span>Кінець <b class="js-e">${C.fmtC(r.endBy[x.id] || 0)}</b></span></div></div>`).join("")}</div>
      ${extra.length ? `<button type="button" class="btn sm js-more" style="margin-top:6px">＋ інші джерела (${extra.length}) — з іншим видом пального</button>` : ""}
      ${endTxt(r, e)}`;
  };
  // довільний опис залишку (напр. БКС: «125 А-95 с/к UKRNAFTA Мосійченко + 197 … Левошко») — для авто, де кілька МВО
  const multiMvo = (r) => !simple && new Set([...C.vehicleMvos(r.sources), ...C.vehicleMvos(SRC.filter((x) => x.active))]).size > 1;
  const txt = (name, val, ph, rows = 2) => `<textarea name="${name}" rows="${rows}" placeholder="${esc(ph)}" class="vtxt">${esc(val || "")}</textarea>`;
  const startTxt = (r, e) => (true ? `<div class="mvo" style="margin-top:6px"><label title="Що стоїть у графі «вид» залишку на початок у «Додатку 6» — пишіть як потрібно">Вид залишку на початок / МВО (довільно)</label>
      ${txt("start_text", e.start_text, "напр. 125 А-95 с/к UKRNAFTA Мосійченко + 197 А-95 BVS Левошко", 3)}</div>` : "");
  const endTxt = (r, e) => (multiMvo(r) || e.end_text ? `<div class="mvo endt"><label title="Якщо порожньо — рахується автоматично за джерелами">Вид залишку на кінець / МВО (довільно; якщо порожньо — автоматично)</label>
      ${txt("end_text", e.end_text, C.balanceText({ ...r, entry: { ...e, end_text: "" } }, "end", unit.settings))}</div>` : "");
  // «з якого джерела залишок на початок» (налаштування підрозділу) — щоб витрата із залишку йшла в потрібну колонку
  const pick = !!unit.settings.start_pick;
  const startSrc = (r, e) => {
    if (!pick) return "";
    const mapKeys = Object.entries(e.start || {}).filter(([, x]) => Number(x) > 0).map(([k]) => k);
    const cur = e.start_src || (mapKeys.length === 1 ? mapKeys[0] : "");
    const opts = [...r.sources, ...SRC.filter((x) => x.active && !r.sources.includes(x))];
    return `<div class="mvo" style="margin-top:6px"><label>Залишок на початок — з якого джерела</label><select name="start_src" class="ssrc">
      <option value="">— визначити автоматично —</option>
      ${opts.map((x) => `<option value="${x.id}" ${x.id === cur ? "selected" : ""}>${esc(C.sourceTitle(x))}</option>`).join("")}</select></div>`;
  };
  const cards = st.vehicles.map((v) => {
    const e = entries[v.id] || {};
    const r = C.calcRow(v, e, SRC); const s = C.statusOf(r, e);
    return `<div class="frc ${s}${e.split ? " split" : ""}" data-vid="${v.id}"><span class="saving">збережено ✓</span><div class="grid${simple ? "" : " ext"}">
      <div class="js-id">${U.idHtml(v, s, mainTitle(r))}</div>
      <div><div class="fr-h">Пробіг і залишок на початок</div>${simple ? `<div class="f3">
        <div><label>Початок, ${RU(v)}</label>${inp("odo_start", e.odo_start, RU(v), RS(v))}</div>
        <div><label>Кінець, ${RU(v)}</label>${inp("odo_end", e.odo_end, RU(v), RS(v))}</div>
        <div><label>Залишок, л</label>${pick ? inp("fuel_start", lv(r.startC), "л") : inp("start." + r.mainId, lv(r.startC), "л")}</div></div>${startSrc(r, e)}` : `<div class="f3">
        <div><label>Початок, ${RU(v)}</label>${inp("odo_start", e.odo_start, RU(v), RS(v))}</div>
        <div><label>Кінець, ${RU(v)}</label>${inp("odo_end", e.odo_end, RU(v), RS(v))}</div>
        <div><label>${r.dual ? "Залишок бенз., л" : "Залишок, л"}</label>${inp("fuel_start", lv(r.dual ? C.dualParts(r)[0].startC : r.startC), "л")}</div></div>${r.dual ? `<div class="f3" style="margin-top:6px">
        <div></div><div>${Number(v.rate_gas) > 0 ? `<label title="Скільки з пробігу за місяць пройдено на газу (за дорожніми листами). Решта — на бензині. Норма на газу ${String(v.rate_gas).replace(".", ",")} л/100 км">з них на газу, км</label>${inp("km_gas", e.km_gas ?? "", "км")}` : ""}</div><div><label title="Авто «Газ/бенз»: залишок газу на початок — у реєстрі окремим рядком">Залишок газу, л</label>${inp("fuel_start_gas", lv(C.dualParts(r)[1].startC), "л")}</div></div>` : ""}${startSrc(r, e)}${startTxt(r, e)}`}
        <div class="js-km">${r.empty ? "" : U.kmHtml(v, r)}</div></div>
      <div><div class="fr-h">${simple ? "Видано палива, л" : "Пальне за джерелами, л"}</div>${tiles(v, r, e)}
        ${unit.profile === "cz" ? `<div class="f3" style="margin-top:6px"><div><label title="Пальне, передане з іншого ТЗ (додається до виданого); якщо з цього авто передали — з мінусом">Передано з ТЗ на ТЗ, л</label>
          <input type="number" inputmode="decimal" step="0.01" name="xfer" placeholder="0 (з мінусом — передано з цього авто)" value="${e.xfer ?? ""}"></div></div>` : ""}
        <div class="notes"><div class="fr-note js-note">${U.noteHtml(v, r, e)}</div>
          <div class="manual"><label style="display:flex;gap:6px;align-items:center;margin:0;color:#cbd5e1"><input type="checkbox" name="manual" ${e.manual ? "checked" : ""}> ввести витрату вручну</label>
            <input type="number" inputmode="decimal" min="0" step="0.01" name="consumed_manual" placeholder="витрачено, л" value="${e.consumed_manual ?? ""}" ${e.manual ? "" : 'style="display:none"'}>
            ${simple || SRC.legacy ? "" : (() => { const def = C.issFirstFor(SRC, v) ? "1" : "0"; const on = (e.iss_first || v.iss_first || def) === "1";
              return `<label style="display:flex;gap:6px;align-items:center;margin:0;color:#cbd5e1" title="Для цього авто: спершу списувати видане за місяць, потім залишок (у підрозділі за замовчуванням — ${def === "1" ? "спочатку видане" : "спочатку залишок"})"><input type="checkbox" name="iss_first" data-def="${def}" ${on ? "checked" : ""}> спочатку видане${(e.iss_first && e.iss_first !== def) ? ` <span class="pill info" style="font-size:.7rem">інакше, ніж у підрозділі</span>` : ""}</label>`; })()}
            ${simple || r.sources.length < 2 ? "" : `<label style="display:flex;gap:6px;align-items:center;margin:0;color:#cbd5e1" title="Вказати, скільки витрачено з кожного джерела (МВО)"><input type="checkbox" name="split" ${e.split ? "checked" : ""}> розподілити витрату вручну</label>`}</div></div></div>
      <div class="js-tank">${U.tankHtml(r, s)}</div></div>
      <div class="js-msgs">${U.msgsHtml(r)}</div></div>`;
  }).join("");
  const info = st.carried ? `<div class="flash info" style="margin:0">↪️ Новий місяць: пробіг і залишок на початок перенесено з кінця ${C.monthTitle(st.carried)}. Введіть пробіг на кінець і видане пальне.</div>`
    : st.saved ? `<div class="flash ok" style="margin:0">💾 Дані за ${C.monthTitle(ym)} збережено · зміни зберігаються автоматично${st.saved.updated_at ? " · останнє збереження " + esc(st.saved.updated_at) : ""}</div>`
      : `<div class="flash info" style="margin:0">📝 Новий місяць без попередніх даних — заповніть початкові показники.</div>`;
  const hasPrev = !!(await store.getMonth(unit.id, C.prevYm(ym)));  // лише факт наявності — без розшифрування
  shell(`<div class="row" style="justify-content:space-between;margin-top:14px">${monthPicker(ym, "#/entry")}<div style="flex:1;min-width:280px">${info}</div></div>
    <div id="kpi"></div>
    <button class="btn sm js-hist" style="float:right" title="Попередні збережені версії даних цього місяця — відновити картки, які стали порожніми">🕘 Попередні версії</button><div class="js-histbox"></div>
    ${hasPrev ? `<button class="btn sm js-prev">↪️ Підтягнути пробіг і залишок на початок з ${C.monthTitle(C.prevYm(ym))}</button>` : ""}
    ${st.vehicles.length > 10 ? `<div class="vsearch"><input type="search" class="js-vq" placeholder="🔍 Пошук авто: марка або номер (напр. «туксон», «1111»)…" autocomplete="off">
      <select class="js-vf"><option value="">усі авто</option><option value="empty">не заповнені</option><option value="part">заповнені частково</option><option value="err">з помилками</option><option value="done">заповнені</option></select>
      <span class="muted js-vn"></span></div>` : ""}
    <div style="margin-top:14px">${cards}</div>
    ${unit.profile === "cz" ? `<div class="panel js-notes"><h2>📝 Примітка до реєстру</h2>
      <p class="muted" style="margin-top:-4px">Рядки підуть у «Примітку» реєстру Excel: марка, номер, кількість, вид і текст. Зберігаються разом з місяцем — після змін і повторного вивантаження нічого не треба вписувати знову. Виберіть авто зі списку — марка й номер підставляться самі.</p>
      <div class="tblwrap"><table class="edit"><thead><tr><th style="min-width:170px">Авто</th><th>Марка ТЗ</th><th>Номер</th><th>К-сть</th><th>Вид</th><th style="min-width:320px">Текст примітки</th><th></th></tr></thead><tbody class="js-nbody"></tbody></table></div>
      <div class="row" style="margin-top:8px;gap:8px"><button class="btn sm js-nadd">➕ Рядок</button><button class="btn sm js-nprev">↪️ Підтягнути примітку з попереднього місяця</button><span class="muted js-nstate"></span></div></div>` : ""}
    <div class="stickybar"><button class="btn primary js-reg">📥 Реєстр «Додаток 6» ${regLabel(unit)}</button>${unit.profile === "cz" ? "" : `<button class="btn js-regx" title="Той самий реєстр у форматі Excel">📊 Реєстр у Excel</button>`}
      <a class="btn sky" href="#/report?ym=${ym}">🧾 Акти списання та перегляд</a>
      <span class="muted js-savestate">Дані зберігаються автоматично після кожної зміни.</span></div>`);
  bindMonthPicker();

  const cardEls = [...$app.querySelectorAll(".frc")];
  // --- примітка до реєстру (ЦЗ): довільна кількість рядків, зберігається в записі місяця
  const nbody = $app.querySelector(".js-nbody");
  if (nbody) {
    let notes = ((st.saved && st.saved.notes) || []).map((x) => ({ ...x }));
    const nstate = $app.querySelector(".js-nstate");
    const vehAll = [...unit.vehicles];
    const vOpt = (cur) => `<option value="">— вручну —</option>` + vehAll.map((v) => `<option value="${esc(v.id)}" ${v.id === cur ? "selected" : ""}>${esc(C.vehName(v))}${v.active === false ? " (неактивне)" : ""}</option>`).join("");
    let ntimer = null;
    const saveNotes = async () => {
      try {
        nstate.textContent = "Збереження…";
        const cur = await readMonth(unit, ym);
        const clean = notes.filter((x) => [x.name, x.plate, x.qty, x.kind, x.text].some((y) => String(y ?? "").trim()));
        await writeMonth(unit, ym, { entries: cur ? cur.entries || {} : { ...entries }, snapshot: cur ? cur.snapshot || {} : Object.fromEntries(st.vehicles.map((v) => [v.id, v])),
          sources: cur ? cur.sources || SRC : SRC.map((x) => ({ ...x })), notes: clean });
        st.saved = { ...(st.saved || {}), notes: clean };
        nstate.textContent = "Примітку збережено ✓ " + new Date().toLocaleTimeString("uk-UA");
      } catch (err) { nstate.textContent = "⚠️ Примітку не збережено: " + store.errUa(err); }
    };
    const nsched = () => { clearTimeout(ntimer); nstate.textContent = "…"; ntimer = setTimeout(saveNotes, 1200); };
    const paintN = () => {
      nbody.innerHTML = "";
      notes.forEach((nt, i) => {
        const tr = document.createElement("tr");
        tr.innerHTML = `<td><select class="js-nv">${vOpt(nt.vid)}</select></td>
          <td><input data-n="name" value="${esc(nt.name || "")}" style="width:130px"></td>
          <td><input data-n="plate" value="${esc(nt.plate || "")}" style="width:80px"></td>
          <td><input data-n="qty" value="${esc(nt.qty ?? "")}" style="width:60px" placeholder="л"></td>
          <td><input data-n="kind" value="${esc(nt.kind || "")}" style="width:110px" placeholder="т, н, см/к…"></td>
          <td><textarea data-n="text" rows="2" style="width:100%;min-width:300px" placeholder="напр. Передана до ЦЗ з МРВП наказ №2231 від 24.09.2026 р">${esc(nt.text || "")}</textarea></td>
          <td style="white-space:nowrap"><button class="btn sm js-nup" title="Вище">▲</button><button class="btn sm js-ndn" title="Нижче">▼</button><button class="btn sm danger js-ndel" title="Видалити рядок">🗑</button></td>`;
        tr.querySelectorAll("[data-n]").forEach((inp) => inp.addEventListener("input", () => { nt[inp.dataset.n] = inp.value; nsched(); }));
        tr.querySelector(".js-nv").addEventListener("change", (ev) => {
          const v = vehAll.find((x) => x.id === ev.target.value); nt.vid = v ? v.id : "";
          if (v) { const pl = String(v.plate || "").trim(); nt.name = pl ? v.name : C.vehName(v).replace(/\s*\S*\d\S*\s*$/, "") || v.name; nt.plate = pl || (C.vehName(v).match(/\S*\d\S*\s*$/) || [""])[0].trim(); }
          paintN(); nsched();
        });
        tr.querySelector(".js-ndel").addEventListener("click", () => { notes.splice(i, 1); paintN(); nsched(); });
        tr.querySelector(".js-nup").addEventListener("click", () => { if (i) { [notes[i - 1], notes[i]] = [notes[i], notes[i - 1]]; paintN(); nsched(); } });
        tr.querySelector(".js-ndn").addEventListener("click", () => { if (i < notes.length - 1) { [notes[i + 1], notes[i]] = [notes[i], notes[i + 1]]; paintN(); nsched(); } });
        nbody.appendChild(tr);
      });
      if (!notes.length) nbody.innerHTML = `<tr><td colspan="7" class="muted">Приміток ще немає. «➕ Рядок» — додати; у реєстрі тоді буде стільки рядків, скільки тут.</td></tr>`;
    };
    $app.querySelector(".js-nadd").addEventListener("click", () => { notes.push({ vid: "", name: "", plate: "", qty: "", kind: "", text: "" }); paintN(); nbody.querySelector("tr:last-child select")?.focus(); });
    $app.querySelector(".js-nprev").addEventListener("click", async () => {
      try {
        const pm = await readMonth(unit, C.prevYm(ym));
        const pn = (pm && ((pm.closed && pm.frozen && pm.frozen.notes) || pm.notes)) || [];
        if (!pn.length) { alert("У попередньому місяці примітки немає."); return; }
        if (notes.length && !confirm(`Додати ${pn.length} рядк(ів) примітки з ${C.monthTitle(C.prevYm(ym))} до наявних?`)) return;
        notes.push(...pn.map((x) => ({ ...x }))); paintN(); nsched();
      } catch (err) { alert("Не вдалося: " + store.errUa(err)); }
    });
    paintN();
  }
  // пошук і фільтр карток (підрозділи з понад 10 авто)
  const vq = $app.querySelector(".js-vq");
  if (vq) {
    const vf = $app.querySelector(".js-vf"), vn = $app.querySelector(".js-vn");
    const norm = (t) => String(t || "").toLowerCase().replace(/['’`ʼ]/g, "").replace(/[\s-]+/g, " ");
    const vmapQ = Object.fromEntries(st.vehicles.map((v) => [v.id, norm(C.vehName(v) + " " + v.name + " " + (v.plate || "") + " " + (v.service || ""))]));
    const applyV = () => {
      const w = norm(vq.value).trim().split(" ").filter(Boolean), f = vf.value; let n = 0;
      for (const c of cardEls) {
        const st0 = ["empty", "part", "err", "warn", "ok"].find((k) => c.classList.contains(k)) || "";
        const okF = !f || (f === "done" ? st0 === "ok" || st0 === "warn" : st0 === f);
        const ok = okF && w.every((x) => vmapQ[c.dataset.vid].includes(x) || vmapQ[c.dataset.vid].replace(/ /g, "").includes(x));
        c.hidden = !ok; if (ok) n++;
      }
      vn.textContent = w.length || f ? `показано ${n} з ${cardEls.length}` : "";
    };
    vq.addEventListener("input", applyV); vf.addEventListener("change", applyV);
    vq.addEventListener("keydown", (ev) => { if (ev.key === "Escape") { vq.value = ""; applyV(); } });
  }
  const vmap = Object.fromEntries(st.vehicles.map((v) => [v.id, v]));
  const readCard = (card) => {
    const e = { start: {}, iss: {}, cons: {}, start_mvo: {} };
    card.querySelectorAll("input[name], textarea[name], select[name]").forEach((i) => {
      let val = i.type === "checkbox" ? i.checked : i.value;
      if (i.name === "iss_first") val = (i.checked ? "1" : "0") === i.dataset.def ? "" : (i.checked ? "1" : "0");
      const dot = i.name.indexOf(".");
      if (dot > 0) e[i.name.slice(0, dot)][i.name.slice(dot + 1)] = val; else e[i.name] = val;
    });
    return C.cleanEntry(e);
  };
  const calc = (v) => C.calcRow(v, entries[v.id], SRC);
  const refreshKpi = () => {
    const rows = st.vehicles.map(calc);
    const sts = rows.map((r, i) => C.statusOf(r, entries[st.vehicles[i].id] || {}));
    $app.querySelector("#kpi").innerHTML = U.kpiHtml(rows, sts, C.MONTHS_UA[C.parseYm(ym)[1] - 1]);
  };
  const refreshCard = (card) => {
    const v = vmap[card.dataset.vid]; const e = entries[v.id] || {};
    const r = calc(v); const s = C.statusOf(r, e);
    card.className = "frc " + s + (e.split ? " split" : "") + (card.classList.contains("showall") ? " showall" : "");
    card.querySelector(".js-id").innerHTML = U.idHtml(v, s, mainTitle(r));
    card.querySelector(".js-km").innerHTML = r.empty ? "" : U.kmHtml(v, r);
    card.querySelector(".js-note").innerHTML = U.noteHtml(v, r, e);
    card.querySelector(".js-tank").innerHTML = U.tankHtml(r, s);
    card.querySelector(".js-msgs").innerHTML = U.msgsHtml(r);
    const et = card.querySelector("[name=end_text]"); if (et) et.placeholder = C.balanceText({ ...r, entry: { ...e, end_text: "" } }, "end", unit.settings);
    card.querySelectorAll(".srct").forEach((t) => {
      const id = t.dataset.sid;
      t.querySelector(".js-c").textContent = C.fmtC(r.consBy[id] || 0);
      t.querySelector(".js-e").textContent = C.fmtC(r.endBy[id] || 0);
      t.querySelector(".js-s").textContent = C.fmtC(r.startBy[id] || 0);
      t.classList.toggle("neg", (r.endBy[id] || 0) < 0);
    });
  };
  let timer = null; let dirtyCards = new Set();
  const saveNow = async () => {
    const touched = [...dirtyCards]; dirtyCards = new Set();
    const ss = $app.querySelector(".js-savestate");
    try {
      // місяць могли щойно закрити (в іншій вкладці чи кнопкою на «Звіті») — тоді не перезаписуємо
      // не вдалося прочитати свіжі дані — не зберігаємо (інакше можна затерти чужі картки); спробуємо ще раз
      let cur;
      try { cur = await readMonth(unit, ym); }
      catch (err) { touched.forEach((c) => dirtyCards.add(c)); if (ss) ss.textContent = "⚠️ Немає зв'язку — зміни ще не збережено, повторна спроба…"; clearTimeout(timer); timer = setTimeout(saveNow, 5000); return; }
      if (cur && cur.closed) { if (ss) ss.textContent = "🔒 Місяць закрито — зміни не збережено"; return; }
      // одночасна робота кількох працівників: беремо свіжі картки з сервера й міняємо лише ті, які редагували тут,
      // щоб відкрита давно сторінка не затерла чужі дані
      const ids = new Set(touched.map((c) => c.dataset.vid));
      // місяця ще немає на сервері — зберігаємо все, що на сторінці (у т.ч. перенесене з попереднього місяця)
      const merged = cur ? { ...(cur.entries || {}) } : { ...entries };
      for (const id of ids) { if (entries[id] === undefined) delete merged[id]; else merged[id] = entries[id]; }
      let others = 0;
      for (const [id, e] of Object.entries(merged)) {
        if (ids.has(id)) continue;
        if (JSON.stringify(entries[id] || null) !== JSON.stringify(e)) { entries[id] = e; others++; }
      }
      const snapshot = { ...((cur && cur.snapshot) || {}), ...Object.fromEntries(st.vehicles.map((v) => [v.id, v])) };
      await writeMonth(unit, ym, { entries: merged, snapshot, sources: SRC.map((x) => ({ ...x })) });
      if (unit.kind === "pog") { clearTimeout(state.shareT); state.shareT = setTimeout(() => publishShare(unit, ym, st.vehicles.map(calc)), 4000); }

      touched.forEach((c) => { const s = c.querySelector(".saving"); s.classList.add("on"); setTimeout(() => s.classList.remove("on"), 1200); });
      if (ss) ss.textContent = others ? `Збережено ✓ ${new Date().toLocaleTimeString("uk-UA")} · ⚠️ хтось інший заповнив ще ${others} авто — їх не затерто; оновіть сторінку (F5), щоб побачити`
        : "Збережено ✓ " + new Date().toLocaleTimeString("uk-UA");
      if (others) refreshKpi();
    } catch (err) { touched.forEach((c) => dirtyCards.add(c)); if (ss) ss.textContent = "⚠️ Не збережено: " + store.errUa(err); alert("Не вдалося зберегти: " + store.errUa(err)); }
  };
  const schedule = (card, ms) => { dirtyCards.add(card); clearTimeout(timer); timer = setTimeout(saveNow, ms); };
  // при переході на іншу сторінку — зберегти негайно (а не через таймер після переходу)
  state.flushEntry = () => { if (dirtyCards.size) { clearTimeout(timer); return saveNow(); } };
  cardEls.forEach((card) => {
    card.querySelector(".js-more")?.addEventListener("click", (ev) => {
      const on = card.classList.toggle("showall");
      ev.target.textContent = on ? "－ сховати інші джерела" : ev.target.dataset.t;
    });
    const mb = card.querySelector(".js-more"); if (mb) mb.dataset.t = mb.textContent;
    card.querySelectorAll("input, textarea, select[name]").forEach((inp) => {
      const mark = () => { if (inp.type !== "checkbox") inp.classList.toggle("filled", inp.value !== ""); };
      mark();
      const onChange = (ms) => {
        mark();
        if (inp.name === "manual") card.querySelector("[name=consumed_manual]").style.display = inp.checked ? "" : "none";
        if (inp.name === "split" && inp.checked) {
          // ручний розподіл стартує з поточного автоматичного
          const r = calc(vmap[card.dataset.vid]);
          card.querySelectorAll(".js-ci").forEach((ci) => { const id = ci.name.slice(5); ci.value = r.consBy[id] ? C.cToNum(r.consBy[id]) : ""; });
        }
        entries[card.dataset.vid] = readCard(card); refreshCard(card); refreshKpi(); schedule(card, ms);
      };
      inp.addEventListener("input", () => onChange(800));
      inp.addEventListener("change", () => onChange(200));
    });
  });
  refreshKpi();
  $app.querySelector(".js-prev")?.addEventListener("click", async () => {
    if (!confirm("Перезаписати «Пробіг на початок» і «Залишок на початок» значеннями на кінець попереднього місяця?")) return;
    const prev = await readMonth(unit, C.prevYm(ym));
    const co = C.carryOver(unit.vehicles, { entries: prev.entries || {}, snapshot: prev.snapshot || {}, frozen: prev.closed ? prev.frozen : null }, SRC, C.monthSources(unit.settings, prev.sources, true), carryOpt(unit));
    let needRender = false;
    for (const card of cardEls) {
      const e = co[card.dataset.vid]; if (!e) continue;
      card.querySelector("[name=odo_start]").value = e.odo_start ?? "";
      card.querySelectorAll("input[name^='start.']").forEach((i) => { const id = i.name.slice(6); i.value = e.start && e.start[id] ? e.start[id] : ""; });
      const fs = card.querySelector("[name=fuel_start]"); if (fs) fs.value = e.fuel_start ?? (Object.values(e.start || {}).reduce((a, b) => a + b, 0) || "");
      const fg = card.querySelector("[name=fuel_start_gas]"); if (fg) fg.value = e.fuel_start_gas ?? "";
      const ss = card.querySelector("[name=start_src]"); if (ss) { const ks = Object.keys(e.start || {}).filter((k) => e.start[k] > 0); ss.value = e.start_src || (ks.length === 1 ? ks[0] : ""); }
      const stx = card.querySelector("[name=start_text]"); if (stx) stx.value = e.start_text || "";
      if (simple) { const i = card.querySelector("input[name^='start.']"); if (i) i.value = Object.values(e.start || {}).reduce((a, b) => a + b, 0) || ""; }
      card.querySelectorAll("input, textarea").forEach((i) => { if (i.type !== "checkbox") i.classList.toggle("filled", i.value !== ""); });
      entries[card.dataset.vid] = readCard(card);
      // поля опису залишку на картці могло не бути (одна МВО) — опис форми (с/к, т, АЗС) переносимо напряму
      if (!stx) { if (e.start_text) { entries[card.dataset.vid].start_text = e.start_text; needRender = true; } else delete entries[card.dataset.vid].start_text; }
      refreshCard(card); dirtyCards.add(card);
    }
    refreshKpi(); await saveNow();
    if (needRender) render();
  });
  $app.querySelector(".js-hist").addEventListener("click", async () => {
    const box = $app.querySelector(".js-histbox");
    if (box.innerHTML) { box.innerHTML = ""; return; }
    box.innerHTML = `<div class="panel"><p class="muted">Завантаження…</p></div>`;
    let hs = [];
    try { hs = await store.listHist(unit.id, ym); } catch (err) { box.innerHTML = `<div class="panel"><p class="muted">⚠️ ${esc(store.errUa(err))}</p></div>`; return; }
    const curN = filledN(entries);
    box.innerHTML = `<div class="panel"><h2>🕘 Попередні версії · ${C.monthTitle(ym)}</h2>
      <p class="muted">Зараз заповнено карток: <b>${curN}</b>. «Відновити» повертає дані лише в ті картки, які зараз порожні; заповнені зараз картки не змінюються.</p>
      ${hs.length ? `<table class="list"><thead><tr><th>Версія від</th><th>Карток із даними</th><th></th></tr></thead><tbody>${hs.map((h) =>
        `<tr><td>${esc((h.src_at || h.saved_at || "").replace("T", " ").slice(0, 19))}</td><td>${h.n ?? "?"}</td><td><button class="btn sm primary js-hrest" data-id="${esc(h.id)}">Відновити порожні картки</button></td></tr>`).join("")}</tbody></table>`
        : `<p class="muted">Збережених версій ще немає (журнал версій ведеться з 24.11.2026).</p>`}</div>`;
    box.querySelectorAll(".js-hrest").forEach((b) => b.addEventListener("click", async () => {
      const h = hs.find((x) => x.id === b.dataset.id); if (!h) return;
      try {
        clearTimeout(timer); if (dirtyCards.size) await saveNow();
        const old = await X.decJson(unit.dk, h.enc, X.aadMonth(unit.id, ym));
        const cur = await readMonth(unit, ym);
        const now = { ...((cur && cur.entries) || {}) };
        let n = 0;
        for (const [vid, e] of Object.entries(old.entries || {})) if (filledN({ x: e }) && !filledN({ x: now[vid] })) { now[vid] = e; n++; }
        if (!n) { alert("У цій версії немає даних для порожніх зараз карток."); return; }
        if (!confirm(`Відновити дані в ${n} картках, які зараз порожні?`)) return;
        await writeMonth(unit, ym, { entries: now, snapshot: { ...(old.snapshot || {}), ...((cur && cur.snapshot) || {}) }, sources: (cur && cur.sources) || old.sources || [] });
        store.log("month_restore", `${ym} · ${n} авто з версії ${h.src_at || h.saved_at}`, unit.id);
        flash("ok", `Відновлено дані ${n} авто.`); render();
      } catch (err) { alert("Не вдалося відновити: " + store.errUa(err)); }
    }));
  });
  $app.querySelectorAll(".js-reg, .js-regx").forEach((b) => b.addEventListener("click", async () => {
    clearTimeout(timer); if (dirtyCards.size) await saveNow();
    const rows = [...st.vehicles.map(calc), ...(st.shared || [])]; rows.notes = (st.saved && st.saved.notes) || [];
    const srcs = withShared(SRC, st.shared); rows.sources = srcs;
    await downloadRegister(unit, unit.settings, ym, rows, srcs, b.classList.contains("js-regx") ? "xlsx" : "");
    if (unit.kind === "pog") publishShare(unit, ym, rows);
    store.log("doc_register", ym, unit.id);
  }));
  window.onbeforeunload = () => (dirtyCards.size ? "Є незбережені зміни" : undefined);
}

// ============================================================ диспетчер
// Бачить лише довідник авто всіх підрозділів і рахує витрату на своєму екрані: нічого не зберігається і не змінюється.
async function pageDisp(q) {
  // адміністратор дивиться режим диспетчера своїм ключем адміністратора (довідники — прямо з даних підрозділів)
  if (isAdmin()) {
    if (!state.adminPriv) {
      shell(adminKeyForm("Режим диспетчера: щоб показати авто всіх підрозділів, введіть ключ адміністратора."));
      bindAdminKeyForm(); return;
    }
    if (!state.dispCat || q.get("reload")) {
      const units = await store.listUnits(); const cats = []; let stale = 0;
      for (const u of units) {
        if (!u.crypto) { stale++; continue; }
        try { const unit = await decUnit(u, await getUnitKey(u)); publishCatalog(unit);
          cats.push({ unit_id: u.id, unit: u.name, org: unit.settings.org, vehicles: unit.vehicles.filter((v) => v.active !== false).map((v) => ({ ...v, name: C.vehName(v) })) }); }
        catch { stale++; }
      }
      state.dispCat = { cats, stale };
    }
    return dispView(q);
  }
  const pub = await store.getDispPub();
  const cacheId = pub ? `${DEMO ? "demo" : FIREBASE_CONFIG.projectId}:${state.authUser.uid}:disp:${pub.kid}` : "";
  if (!pub) {
    shell(`<div class="auth" style="max-width:640px"><div class="panel"><h2 class="display">🔑 Створіть ключ диспетчера</h2>
      <div class="note"><p>Довідники авто підрозділів зашифровані. Ключ диспетчера — це фраза, якою відкриваються <b>лише довідники авто</b> (назва, норма, пальне).
        Показників підрозділів за місяці диспетчер не бачить.</p><p>Ключ знаєте лише ви (та інші диспетчери, яким ви його передасте). Адміністратор його не бачить; якщо ключ забуто — він скидає його, і ви створюєте новий.</p></div>
      <form class="js-dnew" autocomplete="off"><label class="f">Ключ диспетчера (від 10 символів, краще фраза)<input name="k1" type="password" required></label>
        <label class="f">Повторіть<input name="k2" type="password" required></label>${rememberBox}<button class="btn primary">Створити ключ</button></form></div></div>`);
    $app.querySelector(".js-dnew").addEventListener("submit", async (e) => {
      e.preventDefault(); const f = e.target;
      const prob = X.passProblem(f.k1.value, "Ключ диспетчера"); if (prob) { flash("err", prob); return render(); }
      if (f.k1.value !== f.k2.value) { flash("err", "Ключі не збігаються."); return render(); }
      busy(true);
      try {
        const keys = await X.newDispKeys(f.k1.value);
        await store.createDispKeys(keys);
        const priv = await X.unlockDisp(keys.priv, f.k1.value); state.dispPriv = priv;
        if (f.remember.checked) await X.keyCache.put(`${DEMO ? "demo" : FIREBASE_CONFIG.projectId}:${state.authUser.uid}:disp:${keys.pub.kid}`, priv);
        store.log("disp_key_create", ""); flash("ok", "Ключ диспетчера створено. Довідники авто з'являться, коли підрозділи відкриють портал (або адміністратор відкриє «Зведення по області»).");
      } catch (err) { flash("err", store.errUa(err)); } finally { busy(false); }
      render();
    });
    return;
  }
  if (!state.dispPriv) state.dispPriv = await X.keyCache.get(cacheId);
  if (!state.dispPriv) {
    shell(`<div class="auth" style="max-width:560px"><div class="panel"><h2 class="display">🔑 Ключ диспетчера</h2>
      <p class="muted">Довідники авто зашифровані. Введіть ключ диспетчера.</p>
      <form class="js-dopen" autocomplete="off"><label class="f">Ключ диспетчера<input name="k" type="password" required autofocus></label>${rememberBox}
        <button class="btn primary">Відкрити</button></form>
      <p class="muted" style="margin-top:12px">Ніхто не пам'ятає ключ? Адміністратор може його скинути — тоді створите новий.</p></div></div>`);
    $app.querySelector(".js-dopen").addEventListener("submit", async (e) => {
      e.preventDefault(); const f = e.target; busy(true);
      try {
        const priv = await X.unlockDisp(await store.getDispPriv(), f.k.value); state.dispPriv = priv;
        if (f.remember.checked) await X.keyCache.put(cacheId, priv);
      } catch (err) { flash("err", store.errUa(err)); } finally { busy(false); }
      render();
    });
    return;
  }
  // довідники всіх підрозділів
  if (!state.dispCat || q.get("reload")) {
    const docs = await store.listFleetCats();
    const cats = [];
    let stale = 0;
    for (const d of docs) {
      if (d.kid !== pub.kid) { stale++; continue; }
      try { const c = await X.openForDisp(d, state.dispPriv, X.aadFleet(d.unit_id)); cats.push({ unit_id: d.unit_id, unit: c.unit || d.unit_name, org: c.org, vehicles: c.vehicles || [], updated: d.updated_at }); }
      catch { stale++; }
    }
    cats.sort((a, b) => a.unit.localeCompare(b.unit, "uk"));
    state.dispCat = { cats, stale };
  }
  return dispView(q);
}
function dispView(q) {
  const { cats, stale } = state.dispCat;
  const all = cats.flatMap((c) => c.vehicles.map((v) => ({ ...v, unit: c.unit, unit_id: c.unit_id })));
  const sel = q.get("v") ? all.find((v) => `${v.unit_id}:${v.id}` === q.get("v")) : null;
  const rowHtml = (v) => `<tr class="js-pick ${sel && sel === v ? "on" : ""}" data-k="${esc(v.unit_id + ":" + v.id)}" data-s="${esc(searchNorm(v.name + " " + v.unit + " " + (v.fuel || "")))}">
    <td><b>${esc(v.name)}</b></td><td class="muted">${esc(v.unit)}</td><td>${esc(v.fuel || "")}</td><td class="num">${esc(String(v.rate ?? ""))}</td></tr>`;
  const calc = sel ? `<div class="panel disp-calc"><h2>🧮 ${esc(sel.name)} <span class="muted" style="font-size:.9rem">· ${esc(sel.unit)}</span></h2>
    <p class="muted">Розрахунок лише на цьому екрані — нікуди не зберігається і не змінює даних підрозділу.</p>
    <form class="js-dcalc grid-calc" autocomplete="off">
      <label class="f">Пробіг на початок, км<input name="odo_start" type="number" min="0" step="1"></label>
      <label class="f">Пробіг на кінець, км<input name="odo_end" type="number" min="0" step="1"></label>
      <label class="f">Норма, л/100 км<input name="rate" type="number" min="0" step="0.01" value="${esc(String(sel.rate ?? ""))}"></label>
      <label class="f">Залишок на початок, л<input name="fuel_start" type="number" min="0" step="0.01"></label>
      <label class="f">Видано, л <span class="muted">(можна кілька: 10+15+11,25)</span><input name="issued" type="text" inputmode="decimal" autocomplete="off" placeholder="10+15+11,25+58">
        <span class="js-isum muted" style="font-size:.85rem;margin-top:3px"></span></label>
    </form>
    <div class="js-dres disp-res"></div>
    <button class="btn sm js-dclear">Очистити</button></div>` : "";
  shell(`<div class="panel" style="margin-top:14px"><h2 class="display">🧮 Перевірка розрахунку</h2>
      ${isAdmin() ? `<p class="muted">Ви бачите те саме, що диспетчер: лише довідник авто й розрахунок на екрані.</p>` : ""}
      <div class="row" style="justify-content:space-between"><input class="js-dq" placeholder="🔍 номер, марка або підрозділ" style="min-width:300px;flex:1;max-width:520px">
        <span class="muted">Авто: <b>${all.length}</b> · підрозділів: <b>${cats.length}</b>${stale ? ` · ще не оновлено: ${stale}` : ""} <a href="#/disp?reload=1" class="btn sm">⟳ Оновити</a></span></div>
      ${all.length ? "" : `<div class="flash info" style="margin-top:10px">Довідників авто ще немає. Вони з'являються, коли хтось із підрозділу відкриває портал (або адміністратор відкриває «Зведення по області»).</div>`}
    </div>
    ${calc}
    <div class="panel"><div class="tblwrap" style="max-height:${sel ? 360 : 640}px;overflow:auto"><table class="list js-dlist"><thead><tr><th>Авто</th><th>Підрозділ</th><th>Пальне</th><th class="num">Норма, л/100 км</th></tr></thead>
      <tbody>${all.map(rowHtml).join("")}</tbody></table></div></div>`);
  const qi = $app.querySelector(".js-dq");
  // номер — без пробілів і дефісів, латиниця = кирилиця (BI = ВІ): «1915», «ВІ 1915», «bi1915ck», «19-15» знайдуть те саме
  const filter = () => { const w = searchNorm(qi.value).split(" ").filter(Boolean);
    $app.querySelectorAll(".js-pick").forEach((tr) => { const d = tr.dataset.s, dj = d.replace(/ /g, "");
      tr.style.display = !w.length || w.every((x) => d.includes(x) || dj.includes(x)) ? "" : "none"; }); };
  qi.value = sessionStorage.getItem("dispQ") || ""; filter();
  qi.addEventListener("input", () => { sessionStorage.setItem("dispQ", qi.value); filter(); });
  $app.querySelectorAll(".js-pick").forEach((tr) => tr.addEventListener("click", () => go(`#/disp?v=${encodeURIComponent(tr.dataset.k)}`)));
  if (sel) {
    const f = $app.querySelector(".js-dcalc"), res = $app.querySelector(".js-dres");
    const run = () => {
      const val = (n) => f[n].value;
      const v = { ...sel, rate: val("rate"), winter_pct: 0, source: "smk" };
      // «10+15+11,25» → сума; неправильні частини підсвічуються
      const parts = val("issued").split(/[+;\n]/).map((x) => x.trim().replace(/\s/g, "").replace(",", ".")).filter(Boolean);
      const bad = parts.filter((x) => !/^\d+(\.\d+)?$/.test(x));
      const issuedSum = parts.filter((x) => !bad.includes(x)).reduce((a, x) => a + C.toC(x), 0);
      f.issued.classList.toggle("bad", bad.length > 0);
      $app.querySelector(".js-isum").innerHTML = bad.length ? `⚠️ не число: ${esc(bad.join(", "))}`
        : parts.length > 1 ? `${parts.length} видач · разом <b style="color:#facc15">${C.fmtC(issuedSum)} л</b>` : "";
      const r = C.calcRow(v, { odo_start: val("odo_start"), odo_end: val("odo_end"), fuel_start: val("fuel_start"), smk: issuedSum / 100 }, C.unitSources({}));
      const coef = 1;
      res.innerHTML = r.empty && !r.km ? `<p class="muted">Введіть пробіг на початок і кінець.</p>` : `<div class="disp-kv">
        <div><span>${C.isWater(v) ? "Робота" : "Пробіг"}</span><b>${C.fmtRun(v, r.km)} ${C.runUnit(v)}</b></div>
        <div><span>Норма витрати</span><b>${C.fmtC(C.toC(val("rate")))} л/100 км</b></div>
        <div><span>За нормою (точно)</span><b>${C.fmtC(r.normExactC)} л</b></div>
        <div class="hl"><span>${r.hasFrac ? "Витрата (є соті — без округлення)" : "Витрата (округлено до цілих)"}</span><b>${C.fmtC(r.consC)} л</b></div>
        <div><span>Залишок на початок + видано</span><b>${C.fmtC(r.startC)} + ${C.fmtC(r.issuedC)} л</b></div>
        <div class="hl"><span>Залишок на кінець</span><b>${C.fmtC(r.endC)} л</b></div></div>${U.msgsHtml(r)}
        <p class="muted" style="margin-top:6px">${C.fmtRun(v, r.km)} ${C.runUnit(v)} × ${esc(val("rate") || "0")} ${C.isWater(v) ? "л/мотогод" : "л/100 км"}${coef !== 1 ? ` × ${coef.toFixed(2).replace(".", ",")}` : ""} = ${C.fmtC(r.normExactC)} л → ${C.fmtC(r.normC)} л</p>`;
    };
    f.addEventListener("input", run); run();
    $app.querySelector(".js-dclear").addEventListener("click", () => { ["odo_start", "odo_end", "fuel_start", "issued"].forEach((n) => { f[n].value = ""; }); f.rate.value = sel.rate ?? ""; run(); });
    f.odo_start.focus();
  }
}

// ============================================================ керівництво ПОГ
// Бачить кабінети всіх ПОГ області: хто зареєструвався, автомобіль, показники за місяць, документи. Лише перегляд.
// Керівництво району (distsup): те саме, але бачить звичайні підрозділи свого району (Полтавський РУП і підрозділи «… ПРУП»).
const SUPS = {
  pogsup: { route: "#/pogsup", ico: "👮", key: "Ключ керівництва ПОГ", keyGen: "ключа керівництва ПОГ", what: "кабінети ПОГ", whatAll: "ПОГ області", col: "ПОГ", wrap: "supwrap",
    pub: () => store.getPogSupPub(), priv: () => store.getPogSupPriv(), create: (k) => store.createPogSupKeys(k),
    list: async () => (await store.listPogUnits()).filter((u) => !u.solo), users: () => store.listPogUsers(), tab: "«ПОГ»" },
  distsup: { route: "#/distsup", ico: "🏛", key: "Ключ керівництва Полтавського району", keyGen: "ключа керівництва району", what: "кабінети ПОГ Полтавського району", whatAll: "ПОГ Полтавського району", col: "ПОГ", wrap: "dswrap",
    pub: () => store.getDistSupPub(), priv: () => store.getDistSupPriv(), create: (k) => store.createDistSupKeys(k),
    list: async () => (await store.listDistUnits()).filter((u) => u.kind === "pog" && !u.solo), users: () => store.listDistUsers().catch(() => []), tab: "«Підрозділи» або «ПОГ»" },
};
async function pagePogSup(q) {
  const role = state.me.role === "distsup" ? "distsup" : "pogsup"; const SP = SUPS[role];
  const pub = await SP.pub();
  const proj = DEMO ? "demo" : FIREBASE_CONFIG.projectId;
  const cacheId = pub ? `${proj}:${state.authUser.uid}:${role}:${pub.kid}` : "";
  if (!pub) {
    shell(`<div class="auth" style="max-width:640px"><div class="panel"><h2 class="display">🔑 Створіть ${SP.key.toLowerCase()}</h2>
      <div class="note"><p>Дані зашифровані. ${SP.key} — фраза, якою відкриваються <b>лише ${SP.what}</b> (для перегляду).
        Дані інших підрозділів цим ключем не відкриваються.</p><p>Ключ знаєте лише ви (та колеги, яким ви його передасте особисто). Адміністратор його не бачить;
        якщо ключ забуто — він скидає його, і ви створюєте новий.</p></div>
      <form class="js-snew" autocomplete="off"><label class="f">${SP.key} (від 10 символів, краще фраза)<input name="k1" type="password" required></label>
        <label class="f">Повторіть<input name="k2" type="password" required></label>${rememberBox}<button class="btn primary">Створити ключ</button></form></div></div>`);
    $app.querySelector(".js-snew").addEventListener("submit", async (e) => {
      e.preventDefault(); const f = e.target;
      const prob = X.passProblem(f.k1.value, SP.key); if (prob) { flash("err", prob); return render(); }
      if (f.k1.value !== f.k2.value) { flash("err", "Ключі не збігаються."); return render(); }
      busy(true);
      try {
        const keys = await X.newDispKeys(f.k1.value);
        await SP.create(keys);
        const priv = await X.unlockDisp(keys.priv, f.k1.value); state.supPriv = priv;
        if (f.remember.checked) await X.keyCache.put(`${proj}:${state.authUser.uid}:${role}:${keys.pub.kid}`, priv);
        store.log(role + "_key_create", "");
        flash("ok", `Ключ створено. ${SP.what[0].toUpperCase() + SP.what.slice(1)} відкриються для перегляду, щойно адміністратор відкриє вкладку ${SP.tab} зі своїм ключем.`);
      } catch (err) { flash("err", store.errUa(err)); } finally { busy(false); }
      render();
    });
    return;
  }
  if (!state.supPriv) state.supPriv = await X.keyCache.get(cacheId);
  if (!state.supPriv) {
    shell(`<div class="auth" style="max-width:560px"><div class="panel"><h2 class="display">🔑 ${SP.key}</h2>
      <p class="muted">Дані зашифровані. Введіть ${SP.key.toLowerCase()}.</p>
      <form class="js-sopen" autocomplete="off"><label class="f">${SP.key}<input name="k" type="password" required autofocus></label>${rememberBox}
        <button class="btn primary">Відкрити</button></form>
      <p class="muted" style="margin-top:12px">Ніхто не пам'ятає ключ? Адміністратор може його скинути — тоді створите новий.</p></div></div>`);
    $app.querySelector(".js-sopen").addEventListener("submit", async (e) => {
      e.preventDefault(); const f = e.target; busy(true);
      try {
        const priv = await X.unlockDisp(await SP.priv(), f.k.value); state.supPriv = priv;
        if (f.remember.checked) await X.keyCache.put(cacheId, priv);
      } catch (err) { flash("err", String(err.message || "").includes("диспетчера") ? `Невірний ${SP.key.toLowerCase()}.` : store.errUa(err)); } finally { busy(false); }
      render();
    });
    return;
  }
  const ym = currentYm(q);
  let [units, users] = await Promise.all([SP.list(), SP.users()]);   // керівництво ПОГ не бачить окремих кабінетів працівників (не ПОГ)
  units.sort((a, b) => String(a.parent_name || "").localeCompare(String(b.parent_name || ""), "uk") || a.name.localeCompare(b.name, "uk"));
  const recs = await Promise.all(units.map(async (u) => {
    const people = users.filter((x) => x.unit_id === u.id);
    if (!u.crypto || !u[SP.wrap] || u[SP.wrap].kid !== pub.kid) return { u, people, closedAccess: true };
    try {
      const dk = await X.unwrapByAdmin(u[SP.wrap], state.supPriv);
      const unit = await decUnit(u, dk);
      const v = await monthView(unit, ym);
      const sts = v.rows.map((r) => C.statusOf(r, r.entry || {}));
      return { u, unit, people, v, t: C.totals(v.rows), n: v.rows.length, done: sts.filter((x) => x === "ok" || x === "warn").length, err: sts.filter((x) => x === "err").length };
    } catch (err) { return { u, people, closedAccess: true, error: err.message }; }
  }));
  const pend = users.filter((x) => x.status === "pending" && x.pog_req);
  const sel = q.get("u") ? recs.find((r) => r.u.id === q.get("u") && r.v) : null;
  const person = (x) => `<b>${esc(x.full_name || "—")}</b>${x.position ? `, ${esc(x.position)}` : ""}${x.phone ? `<br><span class="muted">${esc(x.phone)}</span>` : ""}
    <br><span class="muted">${esc(x.email || "")} · ${x.status === "active" ? "активний" : x.status === "blocked" ? "заблокований" : esc(x.status || "")}${x.last_login ? " · вхід " + esc(String(x.last_login).slice(0, 16).replace("T", " ")) : ""}</span>`;
  const ready = recs.filter((r) => r.v), filled = ready.filter((r) => r.n && r.done === r.n).length;
  const sum = (k) => ready.reduce((a, r) => a + (r.t ? r.t[k] : 0), 0);
  let detail = "";
  if (sel) {
    const { v, unit } = sel;
    detail = `<div class="panel"><h2>${esc(unit.name)} <span class="muted" style="font-size:.9rem">· ${unit.parent_name ? esc(unit.parent_name) + " · " : ""}${C.monthTitle(ym)}</span></h2>
      ${v.closed ? `<div class="flash ok">${closedNote(v.closed)}</div>` : ""}
      <p class="muted">Автомобіль: <b>${esc(unit.vehicles.map((x) => `${x.name} (${x.fuel || "—"}, ${x.rate ?? "—"} л/100 км)`).join("; ") || "—")}</b> ·
        джерела: ${esc((v.rows.sources || []).filter((x) => x.active !== false).map((x) => C.sourceTitle(x)).join(", "))}</p>
      <div class="tblwrap">${U.previewHtml(v.rows, v.S, v.rows.sources)}</div>
      <div class="row" style="margin-top:12px"><button class="btn sky js-sreg">📥 «Додаток 6» (Word)</button>
        ${v.acts.filter((a) => a.lines.length).map((a, i) => `<button class="btn js-sact" data-i="${v.acts.indexOf(a)}">📥 Акт «${esc(a.title)}» — ${C.fmtC(a.lines.reduce((x, l) => x + l.qtyC, 0))} л</button>`).join("")}
        <a class="btn sm" href="${SP.route}?ym=${ym}">← до списку</a></div></div>`;
  }
  shell(`<div class="row" style="justify-content:space-between;margin-top:14px">${monthPicker(ym, SP.route)}</div>
    ${detail}
    <div class="panel"><h2 class="display">${SP.ico} ${SP.whatAll} за ${C.monthTitle(ym)}</h2>
      <p class="muted">Лише перегляд. ${SP.col}: <b>${units.length}</b> · заповнили місяць: <b>${filled}</b> з ${ready.length} · видано <b>${C.fmtC(sum("issuedC"))} л</b> ·
        витрачено <b>${C.fmtC(sum("consC"))} л</b> · залишок <b>${C.fmtC(sum("endC"))} л</b>${pend.length ? ` · очікують підтвердження: <b>${pend.length}</b>` : ""}</p>
      <input class="js-sq" placeholder="🔍 ПІБ, підрозділ, авто" style="min-width:280px;max-width:460px;margin-bottom:10px">
      <div class="tblwrap"><table class="list js-slist"><thead><tr><th>${SP.col}</th><th>Підрозділ</th><th>Користувач</th><th>Автомобіль</th><th>Заповнено</th>
        <th class="num">Пробіг, км</th><th class="num">Видано, л</th><th class="num">Витрачено, л</th><th class="num">Залишок, л</th><th></th></tr></thead><tbody>
      ${recs.map((r) => `<tr data-s="${esc([r.u.name, r.u.parent_name, ...r.people.map((x) => x.full_name), ...(r.unit ? r.unit.vehicles.map((x) => x.name) : [])].join(" ").toLowerCase())}">
        <td><b>${esc(r.u.name)}</b></td><td>${esc(r.u.parent_name || "—")}</td><td>${r.people.map(person).join("<hr style='opacity:.15'>") || "—"}</td>
        ${r.v ? `<td>${esc(r.unit.vehicles.map((x) => x.name).join(", ") || "—")}</td>
          <td>${r.n === 0 ? `<span class="pill mut">немає авто</span>` : r.done === r.n ? `<span class="pill ok">${r.done}/${r.n}</span>` : `<span class="pill ${r.err ? "err" : "warn"}">${r.done}/${r.n}</span>`}${r.v.closed ? " 🔒" : ""}</td>
          <td class="num">${C.fmtKm(r.t.km)}</td><td class="num">${C.fmtC(r.t.issuedC)}</td><td class="num">${C.fmtC(r.t.consC)}</td><td class="num">${C.fmtC(r.t.endC)}</td>
          <td><a class="btn sm" href="${SP.route}?ym=${ym}&u=${r.u.id}">Детально →</a></td>`
        : `<td colspan="7"><span class="muted">${!r.u.crypto ? "ключ кабінету ще не створено" : `ще не відкрито для керівництва — відкриється, коли адміністратор зайде на вкладку ${SP.tab} зі своїм ключем`}</span></td>`}</tr>`).join("")}
      </tbody></table></div>
      ${pend.length ? `<h3 style="margin-top:16px">Заявки ПОГ, що очікують підтвердження адміністратором</h3>
        <table class="list"><tbody>${pend.map((x) => `<tr><td>${person(x)}</td><td>вказаний підрозділ: ${esc(x.requested_unit || "—")}</td><td class="muted">подано ${esc(x.created_at || "")}</td></tr>`).join("")}</tbody></table>` : ""}
    </div>`);
  bindMonthPicker();
  const qi = $app.querySelector(".js-sq");
  qi.addEventListener("input", () => { const t = qi.value.trim().toLowerCase(); $app.querySelectorAll(".js-slist tbody tr").forEach((tr) => { tr.style.display = !t || tr.dataset.s.includes(t) ? "" : "none"; }); });
  if (sel) {
    const { v, unit } = sel;
    $app.querySelector(".js-sreg").addEventListener("click", async () => {
      await download(buildRegister(window.docx, v.S, ym, v.rows, v.rows.sources), `Додаток_6_${unit.name.replace(/\s+/g, "_")}_${ym}.docx`); store.log(role + "_doc_register", ym, unit.id);
    });
    $app.querySelectorAll(".js-sact").forEach((b) => b.addEventListener("click", async () => {
      const a = v.acts[Number(b.dataset.i)];
      await download(buildAct(window.docx, v.S, ym, a), actFileName(a, ym).replace("Акт_списання", `Акт_списання_${unit.name.replace(/\s+/g, "_")}`)); store.log(role + "_doc_act", ym, unit.id);
    }));
  }
}

// ============================================================ одержане пальне («Додаток № 2»)
async function pageStock(q) {
  const unit = await loadUnit();
  if (!unit) return shell(`<div class="panel">Підрозділ не знайдено.</div>`);
  if (!unit.vehicles.length) return go("#/fleet?new=1");
  const ym = currentYm(q);
  const v = await monthView(unit, ym);
  const so = await stockOf(unit, ym, v);
  const ro = so.frozen;                                   // закритий місяць — лише перегляд
  const stock = { lines: (so.stock ? so.stock.lines : []).map(ST.normalizeLine) };
  const SRCS = v.rows.sources;
  const GEN = ["січня", "лютого", "березня", "квітня", "травня", "червня", "липня", "серпня", "вересня", "жовтня", "листопада", "грудня"];
  const [py, pm] = C.parseYm(C.prevYm(ym)); const prevTitle = `${GEN[pm - 1]} ${py}`;
  const hasPrev = !ro && !!(await store.getMonth(unit.id, C.prevYm(ym)));
  let res = so.res, showAll = false, timer = null;
  const recalc = () => { res = ST.calcStock(stock, v.rows, SRCS, v.S, ym); res.issTotalNo = so.res.issTotalNo; };
  const issued = ST.issuedFromRows(v.rows, v.S);
  const keyOf = (l) => ST.stockKey(l.src, l.fuel);
  const fuelsOfVehicles = [...new Set(v.rows.map((r) => r.vehicle.fuel).filter(Boolean))];
  // блоки: джерело + вид пального (з рухом, з накладними або всі — «показати всі джерела»)
  const blocks = () => {
    const m = new Map();
    const add = (src, fuel) => { const k = ST.stockKey(src.id, fuel); if (!m.has(k)) m.set(k, { k, src, fuel }); };
    for (const l of (ro ? res.lines : stock.lines)) {
      add(SRCS.find((x) => x.id === l.src) || { id: l.src, fuel: l.fuel, form: l.form, supplier: l.supplier, mvo: l.mvo }, l.fuel);
    }
    for (const it of issued.values()) add(it.src, it.fuel);
    if (showAll && !ro) for (const s of SRCS.filter((x) => x.active !== false)) {
      for (const f of (s.fuel ? [s.fuel] : fuelsOfVehicles)) add(s, f);
    }
    const ord = new Map(SRCS.map((s, i) => [s.id, i]));
    return [...m.values()].sort((a, b) => ((ord.get(a.src.id) ?? 99) - (ord.get(b.src.id) ?? 99)) || ST.fuelName(a.fuel).localeCompare(ST.fuelName(b.fuel)));
  };
  const blockTitle = (b) => {
    const f = C.sourceFor(b.src, { fuel: b.fuel }, v.S);
    return `${esc([ST.fuelName(b.fuel), ST.formWord(f.form), f.supplier].filter(Boolean).join(" "))}${f.mvo ? ` <span class="muted">· МВО ${esc(f.mvo)}</span>` : ""}`;
  };
  const z = (c) => C.fmtC(c);
  const head = (b) => {
    const iss = (issued.get(b.k) || { c: 0 }).c;
    if (res.lines.some((l) => l.pass && keyOf(l) === b.k) || (!iss && stock.lines.some((l) => keyOf(l) === b.k && (ST.isPass(l.doc) || ST.isPass(l.mvo)))))
      return `<span>видано за реєстром: <b>${z(iss)} л</b></span> <span class="pill ok">Петрунь: одержано = видано, однією відомістю — накладні не потрібні</span>`;
    const miss = res.lines.filter((l) => l.missing && keyOf(l) === b.k).reduce((a, l) => a + l.issC, 0);
    const ls = res.lines.filter((l) => keyOf(l) === b.k && !l.missing);
    const end = ls.reduce((a, l) => a + l.endC, 0);
    return `<span>видано за реєстром: <b>${z(iss)} л</b></span> · <span>залишок на кінець: <b>${z(end)} л</b></span>
      ${miss ? `<span class="pill err">не покрито накладними ${z(miss)} л</span>` : iss ? `<span class="pill ok">✓ покрито</span>` : ""}`;
  };
  // перенести накладну в інше джерело того ж пального (напр. субвенцію: налив окремо від талонів)
  const mvOpts = (l) => {
    const alt = SRCS.filter((x) => x.active !== false && x.id !== l.src && (!x.fuel || C.normFuel(x.fuel) === C.normFuel(l.fuel)));
    if (!alt.length) return "";
    return `<div style="margin-top:4px"><select class="js-mv" title="Перенести накладну до іншого джерела — тоді на неї списуватиметься видане саме з того джерела" style="font-size:.75rem;padding:2px 6px;max-width:260px">
      <option value="">↔ перенести в інше джерело…</option>${alt.map((x) => `<option value="${esc(x.id)}">${esc(C.sourceTitle(x))}</option>`).join("")}</select></div>`;
  };
  // видане поза реєстром авто (генератори, іншому підрозділу, відрядженим)
  const extRows = (l) => {
    if (!Array.isArray(l.ext)) l.ext = ST.extOf(l); delete l.oth; delete l.oth_note;
    return l.ext.map((e, i) => `<div class="row" data-ei="${i}" style="gap:4px;margin-bottom:3px;flex-wrap:nowrap;justify-content:flex-end">
      <select data-e="k" style="width:auto;font-size:.72rem;padding:2px 4px">${Object.entries(ST.EXT_KINDS).map(([k, t]) => `<option value="${k}" ${e.k === k ? "selected" : ""}>${{ gen: "генератори", unit: "іншому підрозділу", sec: "відрядженим", other: "інше" }[k]}</option>`).join("")}</select>
      <input data-e="q" type="number" min="0" step="0.01" value="${e.q || ""}" placeholder="л" style="width:62px;font-size:.75rem;padding:2px 4px">
      <input data-e="n" value="${esc(e.n || "")}" placeholder="кому / документ" style="width:120px;font-size:.72rem;padding:2px 4px">
      <button class="btn sm danger js-extdel" style="padding:1px 5px" title="Прибрати">✕</button></div>`).join("");
  };
  const lineRow = (l) => {
    const r = res.lines.find((x) => x.id === l.id) || { issC: 0, endC: 0 };
    if (ro) return `<tr><td>${esc(l.doc)}${l.carried ? ` <span class="pill mut">з ${prevTitle}</span>` : ""}</td><td>${esc(ST.formWord(l.form))}</td><td class="num">${z(l.startC)}</td><td class="num">${z(l.recvC)}</td>
      <td class="num">${z(l.issC)}</td><td class="num"><b>${z(l.endC)}</b></td><td>${l.reserve ? `в наливі / резерв${l.note ? ": " + esc(l.note) : ""}` : ""}</td>${res.mvoCol ? "" : `<td>${esc(l.nominal)}</td>`}<td></td></tr>`;
    return `<tr data-id="${l.id}"><td><input data-f="doc" value="${esc(l.doc)}" placeholder="в.н. № від дд.мм.рррр, або від кого" style="min-width:230px">
        <div style="margin-top:4px"><input data-f="supplier" list="stksup" value="${esc(l.supplier)}" class="${C.supplierNorm(l.supplier) === null ? "need" : ""}"
          placeholder="постачальник — за потреби" title="Постачальник (UKRNAFTA, WOG, OKKO, BVS…). Заповнюється за потреби, не обов'язково: потрапляє в назву рядка Додатку 2" style="min-width:230px;font-size:.8rem;padding:3px 8px">
          <div class="muted js-supn" style="font-size:.7rem">${C.supplierNorm(l.supplier) === null ? "⚠️ невідомий постачальник — оберіть зі списку" : "за потреби, не обов'язково"}</div></div>
        ${l.carried ? `<div class="muted" style="font-size:.75rem">↪️ залишок з ${prevTitle}</div>` : ""}${mvOpts(l)}</td>
      <td><select data-f="form" class="${l.form ? "" : "need"}" title="Що одержано за накладною — від цього залежать графи 5–6 і колонки «талони (с/к)» / «літри»">
        <option value="" ${l.form ? "" : "selected"}>— оберіть —</option>${ST.LINE_FORMS.filter(([v]) => v === l.form || ["талони", "с/к", "АЗС налив", "Субвенція", "Благо"].includes(v) || SRCS.some((x) => x.form === v))
          .map(([v, t]) => `<option value="${v}" ${v === l.form ? "selected" : ""}>${t}</option>`).join("")}</select></td>
      <td><input data-f="start" type="number" min="0" step="0.01" value="${l.start || ""}" ${l.carried ? `readonly title="Перенесено з ${prevTitle} — змінюється в тому місяці"` : `placeholder="0"`} style="width:90px"></td>
      <td><input data-f="recv" type="number" min="0" step="0.01" value="${l.recv || ""}" placeholder="0" style="width:90px"></td>
      <td class="num" style="white-space:nowrap">${l.iss_m !== undefined
        ? `<input data-f="iss_m" type="number" min="0" step="0.01" value="${l.iss_m}" style="width:80px;border-color:#fbbf24" title="Видано з цієї накладної — вручну"><button class="btn sm js-isa" title="Повернути автоматичний розподіл" style="margin-left:4px">↺</button><div class="muted" style="font-size:.7rem">вручну</div>`
        : `<span class="js-iss">${z(r.issC)}</span> <button class="btn sm js-ism" title="Вказати вручну, скільки видано саме з цієї накладної (решту видачі Портал розпише на інші накладні сам)" style="padding:2px 6px">✎</button>`}
        <div class="js-ext" style="margin-top:4px">${extRows(l)}<button class="btn sm js-extadd" style="padding:2px 6px;font-size:.72rem" title="Видано з цієї накладної не на авто реєстру: генератори, іншому підрозділу, відрядженим на авто іншого підрозділу. Віднімається із залишку накладної, у Додатку 2 — окремим рядком; на реєстр і акти не впливає">+ видано поза реєстром</button></div></td><td class="num"><b class="js-end">${z(r.endC)}</b></td>
      <td><label style="display:flex;gap:6px;align-items:center;white-space:nowrap"><input type="checkbox" data-f="reserve" ${l.reserve ? "checked" : ""}> в наливі / резерв</label>
        <input data-f="note" value="${esc(l.note)}" placeholder="примітка у графу 14" style="width:150px;${l.reserve ? "" : "display:none"}"></td>
      ${res.mvoCol ? "" : `<td><input data-f="nominal" value="${esc(l.nominal)}" placeholder="—" style="width:60px"></td>`}
      <td><button class="btn sm danger js-dl" title="Прибрати накладну">🗑</button></td></tr>`;
  };
  const blockHtml = (b) => {
    const ls = (ro ? res.lines.filter((l) => !l.missing) : stock.lines).filter((l) => keyOf(l) === b.k);
    return `<div class="panel stk" data-k="${esc(b.k)}"><div class="row" style="justify-content:space-between;align-items:baseline">
        <h3 style="margin:0">${blockTitle(b)}</h3><div class="js-bh">${head(b)}</div></div>
      ${ls.length ? `<div class="tblwrap"><table class="list"><thead><tr><th>Накладна (№, дата) або від кого</th><th>Вид</th><th class="num">На початок, л</th><th class="num">Одержано, л</th>
        <th class="num">Видано, л</th><th class="num">На кінець, л</th><th>Залишок</th>${res.mvoCol ? "" : "<th>Номінал</th>"}<th></th></tr></thead>
        <tbody>${ls.map(lineRow).join("")}</tbody></table></div>` : `<p class="muted" style="margin:8px 0">Накладних ще немає.</p>`}
      ${ro ? "" : `<button class="btn sm js-add" data-k="${esc(b.k)}">➕ Накладна</button>`}</div>`;
  };
  const kpiHtml = () => res.groups.map((g) => `<div class="panel" style="flex:1;min-width:250px;margin:0"><h3 style="margin:0 0 6px">${esc(g.title)}</h3>
      <div class="muted">на початок <b>${z(g.tot.sT + g.tot.sL)}</b> · одержано <b>${z(g.tot.rT + g.tot.rL)}</b> · видано <b>${z(g.tot.iT + g.tot.iL)}</b> · на кінець <b>${z(g.tot.eT + g.tot.eL)}</b> л</div></div>`).join("")
    || `<p class="muted">Ще немає ні накладних, ні виданого за реєстром.</p>`;
  const msgsHtml = () => [...res.errors.map((t) => `<div class="flash err" style="margin:6px 0">${esc(t)}</div>`), ...res.warnings.map((t) => `<div class="flash warn" style="margin:6px 0">${esc(t)}</div>`)].join("");
  const intro = ro ? `<div class="flash ok" style="margin:0">${closedNote(v.closed)}</div>`
    : so.carried ? `<div class="flash info" style="margin:0">↪️ Накладні з залишком перенесено з ${prevTitle}. Додайте накладні, одержані цього місяця.</div>`
      : !stock.lines.length ? `<div class="flash info" style="margin:0">📝 Перший місяць: один раз внесіть накладні, з яких ще є залишок (резерви, «в наливі»), — далі вони переноситимуться самі. Потім додайте накладні, одержані цього місяця.</div>`
        : `<div class="flash ok" style="margin:0">💾 Зміни зберігаються автоматично.</div>`;
  shell(`<div class="row" style="justify-content:space-between;margin-top:14px">${monthPicker(ym, "#/stock")}<div style="flex:1;min-width:280px">${intro}</div></div>
    <datalist id="stksup">${C.SUPPLIERS.filter((x) => x !== "Інше").map((x) => `<option value="${x}">`).join("")}</datalist><div class="panel"><h2>📦 Одержане і видане пальне за ${C.monthTitle(ym)}</h2>
      <p class="muted">Вносьте лише накладні: № і дату (або від кого отримано) та скільки одержано. «Видано» береться з «Введення даних» і розписується на накладні того ж джерела —
        спершу робочі (від старішої), потім позначені «в наливі / резерв». Залишки переходять на наступний місяць разом із номерами накладних.</p>
      <div class="row js-kpi" style="gap:10px;align-items:stretch">${kpiHtml()}</div><div class="js-msgs">${msgsHtml()}</div>
      ${!ro ? `<div class="row" style="margin-top:10px">${hasPrev ? `<button class="btn sm js-prevst">↪️ Підтягнути залишки з ${prevTitle}</button>` : ""}
        <label style="display:flex;gap:8px;align-items:center"><input type="checkbox" class="js-all"> показати всі джерела</label></div>` : ""}</div>
    <div class="js-blocks"></div>
    <div class="stickybar"><button class="btn primary js-doc2">📥 Звіт «Додаток № 2» (Word)</button>
      <a class="btn sky" href="#/report?ym=${ym}">🧾 Реєстр і акти</a><span class="muted js-savestate"></span></div>`);
  bindMonthPicker();
  const $b = $app.querySelector(".js-blocks");
  const refresh = () => {
    recalc();
    $b.querySelectorAll("tr[data-id]").forEach((tr) => { const r = res.lines.find((x) => x.id === tr.dataset.id); if (!r) return;
      const is = tr.querySelector(".js-iss"); if (is) is.textContent = z(r.issC); tr.querySelector(".js-end").textContent = z(r.endC); });
    $b.querySelectorAll(".stk").forEach((el) => { const b = blocks().find((x) => x.k === el.dataset.k); if (b) el.querySelector(".js-bh").innerHTML = head(b); });
    $app.querySelector(".js-kpi").innerHTML = kpiHtml(); $app.querySelector(".js-msgs").innerHTML = msgsHtml();
  };
  const save = async () => {
    timer = null; const ss = $app.querySelector(".js-savestate");
    try {
      const cur = await readMonth(unit, ym);
      if (cur && cur.closed) { if (ss) ss.textContent = "🔒 Місяць закрито — зміни не збережено"; return; }
      const base = cur ? { entries: cur.entries || {}, snapshot: cur.snapshot || {}, sources: cur.sources || [] }
        : { entries: v.st.entries, snapshot: Object.fromEntries(v.st.vehicles.map((x) => [x.id, x])), sources: v.st.sources.map((x) => ({ ...x })) };
      await writeMonth(unit, ym, { ...base, stock: { lines: stock.lines.map(ST.normalizeLine) } });
      if (ss) ss.textContent = "Збережено ✓ " + new Date().toLocaleTimeString("uk-UA");
    } catch (err) { touched.forEach((c) => dirtyCards.add(c)); if (ss) ss.textContent = "⚠️ Не збережено: " + store.errUa(err); alert("Не вдалося зберегти: " + store.errUa(err)); }
  };
  const schedule = (ms = 700) => { clearTimeout(timer); timer = setTimeout(save, ms); };
  state.flushEntry = () => { if (timer) { clearTimeout(timer); timer = null; return save(); } };
  const paint = () => {
    recalc();
    const bs = blocks();
    $b.innerHTML = bs.length ? bs.map(blockHtml).join("") : `<div class="panel muted">Джерел із рухом немає. Увімкніть «показати всі джерела», щоб додати накладну.</div>`;
    if (ro) return;
    $b.querySelectorAll("tr[data-id]").forEach((tr) => {
      const l = stock.lines.find((x) => x.id === tr.dataset.id);
      tr.querySelectorAll("[data-f]").forEach((i) => {
        const on = (e) => {
          const f = i.dataset.f;
          l[f] = i.type === "checkbox" ? i.checked : f === "start" || f === "recv" ? (Number(String(i.value).replace(",", ".")) || 0)
            : f === "iss_m" ? (String(i.value).trim() === "" ? 0 : Number(String(i.value).replace(",", ".")) || 0) : i.value;
          if (f === "reserve") tr.querySelector("[data-f=note]").style.display = i.checked ? "" : "none";
          if (f === "form") i.classList.toggle("need", !i.value);
          if (f === "supplier") {
            // «укрнафта» → UKRNAFTA, «вог» → WOG…; невідомий — підсвічуємо, але не забороняємо
            const n = C.supplierNorm(i.value);
            if (n && n !== i.value.trim() && (e.type === "change")) { i.value = n; l.supplier = n; }
            i.classList.toggle("need", n === null);
            const h = tr.querySelector(".js-supn"); if (h) h.textContent = n === null ? "⚠️ невідомий постачальник — оберіть зі списку" : "за потреби, не обов'язково";
          }
          if (f === "reserve" && i.checked && !l.note) { l.note = "в наливі"; tr.querySelector("[data-f=note]").value = l.note; }
          refresh(); schedule();
        };
        i.addEventListener("input", on); i.addEventListener("change", on);
      });
      const extBox = tr.querySelector(".js-ext");
      const bindExt = () => {
        extBox.querySelectorAll("[data-ei]").forEach((row) => {
          const e = l.ext[+row.dataset.ei];
          row.querySelectorAll("[data-e]").forEach((inp) => inp.addEventListener(inp.tagName === "SELECT" ? "change" : "input", () => {
            e[inp.dataset.e] = inp.dataset.e === "q" ? (Number(String(inp.value).replace(",", ".")) || 0) : inp.value; refresh(); schedule();
          }));
          row.querySelector(".js-extdel").addEventListener("click", () => { l.ext.splice(+row.dataset.ei, 1); paint(); schedule(200); });
        });
      };
      bindExt();
      extBox.querySelector(".js-extadd").addEventListener("click", () => { l.ext.push({ k: "unit", q: 0, n: "" }); paint(); $b.querySelector(`tr[data-id="${l.id}"] [data-ei="${l.ext.length - 1}"] [data-e=q]`)?.focus(); });
      tr.querySelector(".js-ism")?.addEventListener("click", () => {
        const r = res.lines.find((x) => x.id === l.id); l.iss_m = r ? r.issC / 100 : 0; paint(); schedule(200);
        $b.querySelector(`tr[data-id="${l.id}"] [data-f=iss_m]`)?.select();
      });
      tr.querySelector(".js-isa")?.addEventListener("click", () => { delete l.iss_m; paint(); schedule(200); });
      tr.querySelector(".js-mv")?.addEventListener("change", (ev) => {
        const ns = SRCS.find((x) => x.id === ev.target.value); if (!ns) return;
        const nl = ST.lineFromSource(ns, l.fuel, {});
        Object.assign(l, { src: ns.id, supplier: nl.supplier, mvo: nl.mvo }); if (nl.subv) l.subv = true; else delete l.subv;
        $app.querySelector(".js-all") && ($app.querySelector(".js-all").checked = true); showAll = true;
        paint(); schedule(200); const ss = $app.querySelector(".js-savestate"); if (ss) ss.textContent = `Накладну «${l.doc || "без номера"}» перенесено до «${C.sourceTitle(ns)}»`;
      });
      tr.querySelector(".js-dl").addEventListener("click", () => {
        if (!confirm(l.carried ? "Прибрати накладну з залишком, перенесену з минулого місяця?" : "Прибрати накладну?")) return;
        stock.lines.splice(stock.lines.indexOf(l), 1); paint(); schedule(200);
      });
    });
    $b.querySelectorAll(".js-add").forEach((btn) => btn.addEventListener("click", () => {
      const b = blocks().find((x) => x.k === btn.dataset.k);
      const l = ST.lineFromSource(b.src, b.fuel, { fuel: C.sourceFor(b.src, { fuel: b.fuel }, v.S).fuel, form: "" });
      stock.lines.push(l); paint();
      $b.querySelector(`tr[data-id="${l.id}"] [data-f=doc]`)?.focus();
    }));
  };
  paint();
  if (so.carried) schedule(300);                      // перенесене одразу зберігаємо в новому місяці
  $app.querySelector(".js-all")?.addEventListener("change", (e) => { showAll = e.target.checked; paint(); });
  $app.querySelector(".js-prevst")?.addEventListener("click", async () => {
    if (!confirm(`Замінити перенесені залишки за накладними на актуальні з кінця ${prevTitle}? Накладні, внесені в цьому місяці, лишаться.`)) return;
    const c = await carriedStock(unit, ym);
    if (!c) return alert(`За ${C.monthTitle(C.prevYm(ym))} накладних не внесено.`);
    stock.lines = [...c.lines, ...stock.lines.filter((l) => !l.carried)]; paint(); schedule(100);
  });
  $app.querySelector(".js-doc2").addEventListener("click", async () => {
    clearTimeout(timer); if (!ro) await save();
    await download(buildStock(window.docx, v.S, ym, res, res.issTotalNo), stockFile(ym)); store.log("doc_stock", ym, unit.id);
  });
}

// ============================================================ звіт і акти
async function pageReport(q) {
  const unit = await loadUnit();
  if (!unit) return shell(`<div class="panel">Підрозділ не знайдено.</div>`);
  const ym = currentYm(q);
  const view = await monthView(unit, ym);
  const { rows, S, closed } = view;
  if (unit.kind === "pog" && !closed) publishShare(unit, ym, rows);
  const nErr = rows.reduce((a, r) => a + r.errors.length, 0);
  const lay = C.registerLayout(rows, rows.sources, S);
  const actList = view.acts;
  const acts = actList.map((a, i) => {
    const tot = a.lines.reduce((x, l) => x + l.qtyC, 0);
    return `<div class="act"><h3>Акт «${esc(a.title)}»</h3><div class="big">${C.fmtC(tot)} л</div>
      ${a.lines.length ? `<ul>${a.lines.map((l) => `<li>${esc([l.fuel, l.form, l.supplier].filter(Boolean).join(" "))}${l.moto ? ` · ${esc(l.moto)}` : ""} — ${C.fmtC(l.qtyC)} л${l.moto ? ` = <b>${C.fmtKg(l.kg)} кг</b> (× ${C.fmtKg(C.KG_PER_L)})` : ""}${l.mvo ? ` (МВО ${esc(l.mvo)})` : ""}</li>`).join("")}</ul>
        <p class="muted">«${litresWords(tot)}»</p><button class="btn sky js-act" data-i="${i}">📥 Завантажити акт (Word)</button>`
        : `<p class="muted">Немає пального до списання.</p>`}</div>`;
  }).join("");
  const multi = actList.some((a) => a.perMvo);
  const so = await stockOf(unit, ym, view);
  const sr = so.res, z = (c) => C.fmtC(c);
  const stockPanel = `<div class="panel"><h2>📦 Звіт про одержане і видане пальне («Додаток № 2»)</h2>
    ${sr.lines.length ? `<div class="row" style="gap:10px;align-items:stretch">${sr.groups.map((g) => `<div class="act" style="flex:1;min-width:240px"><h3>${esc(g.title)}</h3>
        <p class="muted" style="margin:0">на початок <b>${z(g.tot.sT + g.tot.sL)}</b> · одержано <b>${z(g.tot.rT + g.tot.rL)}</b> · видано <b>${z(g.tot.iT + g.tot.iL)}</b> · на кінець <b>${z(g.tot.eT + g.tot.eL)}</b> л</p></div>`).join("")}</div>
      ${sr.errors.map((t) => `<div class="flash err" style="margin:6px 0">${esc(t)}</div>`).join("")}
      <div class="row" style="margin-top:10px"><button class="btn primary js-doc2">📥 Завантажити «Додаток № 2» (Word)</button><a class="btn" href="#/stock?ym=${ym}">📦 Накладні</a></div>`
      : `<p class="muted">Накладні за ${C.monthTitle(ym)} ще не внесено.</p><a class="btn sky" href="#/stock?ym=${ym}">📦 Внести накладні</a>`}</div>`;
  shell(`<div style="margin-top:14px">${monthPicker(ym, "#/report")}</div>
    <div class="panel"><h2>${esc(S.title)} за ${C.monthTitle(ym)}</h2>
      ${closed ? `<div class="flash ok">${closedNote(closed)}${isAdmin() ? ` <button class="btn sm js-reopen" style="margin-left:8px">🔓 Відкрити для змін</button>` : " · змінити може лише адміністратор"}</div>`
        : rows.length ? `<div class="row" style="justify-content:space-between;margin-bottom:8px"><span class="muted">Коли реєстр і акти здано — закрийте місяць: пізніші зміни джерел, авто й правил його не змінять.</span>
          <button class="btn sm js-close" ${nErr ? "disabled title='Спершу виправте помилки'" : ""}>🔒 Закрити місяць</button></div>` : ""}
      ${nErr ? `<div class="flash err">У даних є помилки (${nErr}) — перевірте картки на вкладці «Введення даних».</div>` : ""}
      ${rows.length ? `<div class="tblwrap">${U.previewHtml(rows, S, rows.sources)}</div>
        <p class="muted">* дані графи № ${lay.issTotalNo} повинні відповідати даним граф № 11, 12 звіту про одержане і видане пальне.<br>
          * дані графи № ${lay.consTotalNo} повинні відповідати кількості пального в акті списання.<br>
          Підпис особи, яка склала реєстр: ${esc([S.compiler, S.compiler2, S.compiler3].filter((x) => String(x || "").trim()).join(", ") || "— (вкажіть у «Автопарк і реквізити»)")}</p>
        <button class="btn primary js-reg">📥 Завантажити реєстр «Додаток 6» ${regLabel(unit)}</button>${unit.profile === "cz" ? "" : ` <button class="btn js-regx">📊 Реєстр у Excel</button>`}` : `<p class="muted">Немає даних за цей місяць.</p>`}</div>
    <div class="panel"><h2>🧾 Акти списання пального</h2>
      <p class="muted">Окремі акти: «Талони + см/к» (талони, смарт-картки) та «АЗС» (АЗС ГУНП талони, АЗС налив)${multi ? " — і окремо на кожну МВО (підписує вся комісія та ця МВО)" : ""}.
        ${rows.sources.legacy ? "Витрата авто розноситься між ними пропорційно до виданого за місяць; якщо нічого не видано — за основним джерелом списання."
          : "Кількість у акті — це витрачене з відповідних джерел (графи «Витрачено»)."}
        Номер, дати, ціна й сума лишаються порожніми.</p><div class="acts">${acts}</div></div>${stockPanel}`);
  bindMonthPicker();
  $app.querySelector(".js-close")?.addEventListener("click", async () => {
    const sw = !sr.lines.length ? "\n\nУвага: накладні («Додаток № 2») за цей місяць не внесено."
      : sr.errors.length ? `\n\nУвага: у «Додатку № 2» є розбіжності (${sr.errors.length}) — видане не покрите накладними.` : "";
    if (!confirm(`Закрити ${C.monthTitle(ym)}? Дані й документи місяця зафіксуються; змінити їх зможе лише адміністратор.${sw}`)) return;
    busy(true); try { await closeMonth(unit, ym); flash("ok", "Місяць закрито."); } catch (err) { flash("err", store.errUa(err)); } finally { busy(false); }
    render();
  });
  $app.querySelector(".js-reopen")?.addEventListener("click", async () => {
    if (!confirm(`Відкрити ${C.monthTitle(ym)} для змін? Місяць знову рахуватиметься за поточними джерелами, авто й правилами.`)) return;
    busy(true); try { await reopenMonth(unit, ym); flash("ok", "Місяць відкрито для змін. Після виправлень закрийте його знову."); } catch (err) { flash("err", store.errUa(err)); } finally { busy(false); }
    render();
  });
  $app.querySelectorAll(".js-reg, .js-regx").forEach((b) => b.addEventListener("click", async () => {
    await downloadRegister(unit, S, ym, rows, rows.sources, b.classList.contains("js-regx") ? "xlsx" : ""); store.log("doc_register", ym, unit.id);
  }));
  $app.querySelector(".js-doc2")?.addEventListener("click", async () => {
    await download(buildStock(window.docx, S, ym, sr, sr.issTotalNo), stockFile(ym)); store.log("doc_stock", ym, unit.id);
  });
  $app.querySelectorAll(".js-act").forEach((b) => b.addEventListener("click", async () => {
    const a = actList[Number(b.dataset.i)];
    await download(buildAct(window.docx, S, ym, a), actFileName(a, ym));
    store.log("doc_act", `${a.group}${a.mvo ? " " + a.mvo : ""} ${ym}`, unit.id);
  }));
}
const actFileName = (a, ym) => `Акт_списання_${a.file || (C.ACT_GROUPS[a.group] || {}).file || "Акт"}${a.perMvo && a.mvo ? "_" + String(a.mvo).replace(/[^\p{L}\d]+/gu, "_") : ""}_${ym}.docx`;

// ============================================================ архів
async function pageArchive() {
  const unit = await loadUnit();
  if (!unit) return shell(`<div class="panel">Підрозділ не знайдено.</div>`);
  const months = (await listMonthsDec(unit)).reverse();
  const recs = months.map((m) => {
    const sources = C.monthSources(unit.settings, m.sources);
    const vehicles = C.monthVehicles(unit.vehicles, { entries: m.entries || {}, snapshot: m.snapshot || {} }, sources);
    const v = viewOf(unit, { saved: m, entries: m.entries || {}, vehicles, sources });
    const fz = v.closed && v.closed.frozen && v.closed.frozen.stock;
    let stk = fz || null;
    if (!stk && m.stock && m.stock.lines && m.stock.lines.length) {
      stk = ST.calcStock(m.stock, v.rows, v.rows.sources, v.S, m.ym); stk.issTotalNo = C.registerLayout(v.rows, v.rows.sources, v.S).issTotalNo;
    }
    return { ym: m.ym, rows: v.rows, S: v.S, t: C.totals(v.rows), acts: v.acts.filter((a) => a.lines.length), closed: v.closed, stk };
  });
  shell(`<div class="panel"><h2>🗂️ Архів місяців</h2>${recs.length ? `<table class="list"><thead><tr><th>Місяць</th><th class="num">Авто</th>
    <th class="num">Пробіг, км</th><th class="num">Видано, л</th><th class="num">Витрачено, л</th><th class="num">Залишок, л</th><th>Документи</th></tr></thead><tbody>
    ${recs.map((r) => `<tr><td><a href="#/entry?ym=${r.ym}">${C.monthTitle(r.ym)}</a>${r.closed ? ` <span class="pill ok" title="${esc(r.closed.closed_at || "")}">🔒 закрито</span>` : ""}</td><td class="num">${r.rows.length}</td><td class="num">${C.fmtKm(r.t.km)}</td>
      <td class="num">${C.fmtC(r.t.issuedC)}</td><td class="num">${C.fmtC(r.t.consC)}</td><td class="num">${C.fmtC(r.t.endC)}</td>
      <td><button class="btn sm js-doc" data-ym="${r.ym}" data-k="reg">Реєстр</button>${unit.profile === "cz" ? "" : `<button class="btn sm js-doc" data-ym="${r.ym}" data-k="regx">Реєстр Excel</button>`}
        ${r.acts.map((a, i) => `<button class="btn sm js-doc" data-ym="${r.ym}" data-k="${i}">Акт «${esc(a.title)}»</button>`).join(" ")}
        ${r.stk ? `<button class="btn sm js-doc" data-ym="${r.ym}" data-k="stk">Додаток 2</button>` : ""}</td></tr>`).join("")}
    </tbody></table>` : `<p class="muted">Збережених місяців ще немає.</p>`}</div>`);
  $app.querySelectorAll(".js-doc").forEach((b) => b.addEventListener("click", async () => {
    const r = recs.find((x) => x.ym === b.dataset.ym); const k = b.dataset.k;
    if (k === "reg" || k === "regx") await downloadRegister(unit, r.S, r.ym, r.rows, r.rows.sources, k === "regx" ? "xlsx" : "");
    else if (k === "stk") await download(buildStock(window.docx, r.S, r.ym, r.stk, r.stk.issTotalNo), stockFile(r.ym));
    else { const a = r.acts[Number(k)]; await download(buildAct(window.docx, r.S, r.ym, a), actFileName(a, r.ym)); }
  }));
}

// ============================================================ автопарк і реквізити
async function pageFleet() {
  const unit = await loadUnit();
  if (!unit) return shell(`<div class="panel">Підрозділ не знайдено.</div>`);
  const onboarding = !unit.vehicles.length;
  const s = unit.settings;
  const pog = unit.kind === "pog";
  const cz = unit.profile === "cz";
  const water = !!unit.water || cz || unit.vehicles.some(C.isWater);
  const f = (k, label, cls = "") => `<label class="f ${cls}">${label}<input data-k="${k}" value="${esc(s[k] ?? "")}"></label>`;
  shell(`${onboarding ? `<div class="panel" style="border-color:rgba(250,204,21,.5);background:linear-gradient(120deg,rgba(8,145,178,.25),rgba(55,48,163,.25))">
      <h2 class="display">👋 Вітаємо! ${pog ? "Додайте свій службовий автомобіль" : "Створіть автопарк свого підрозділу"}</h2>
      <p>Це перший вхід для підрозділу <b>${esc(unit.name)}</b> — автопарк ще порожній. Додайте службові авто (марка, модель і номер,
        норма витрати, вид пального), перевірте реквізити бланків і склад комісії для акта списання, а потім натисніть
        <b>«Зберегти шаблон підрозділу»</b>. Після цього відкриється введення даних за місяць.</p>
      <p class="muted">Шаблон створюється один раз: колеги з вашого підрозділу, які зареєструються пізніше, одразу побачать цей автопарк.</p></div>` : ""}
    ${pog ? `<div class="panel" style="border-color:rgba(56,189,248,.45)"><h2>${unit.solo ? "👤 Окремий кабінет працівника" : "👮 Поліцейський офіцер громади"}</h2>
      <p>Ваш кабінет належить до підрозділу <b>${esc(unit.parent_name || "—")}</b>. Ви — окрема МВО: тут лише ваш автомобіль, ваші джерела пального й ваші «Додаток 6» та акт.
        Реквізити бланків і склад комісії скопійовано з підрозділу; змінювати їх можна тут — це не змінює реквізитів підрозділу.</p>
      <div class="row"><button class="btn sm js-seedreq">🔄 Взяти реквізити й комісію з підрозділу</button>
        <span class="muted">Замінить реквізити бланків і склад комісії на актуальні з підрозділу; автомобіль і джерела пального не зміняться.</span></div></div>` : ""}
    <div class="panel"><h2>${pog ? "🚗 Мій автомобіль" : "🚗 Автопарк підрозділу"}</h2>
      <p class="muted">Шаблон вашого автопарку: усі місяці беруть авто звідси. Авто, яке тимчасово не звітує, краще не видаляти, а зняти «Активне» —
        історія місяців збережеться. «Марка, ДНЗ» пишіть як у звіті, номер — останнім словом (напр. <i>Peugeot 301 1825</i>).</p>
      <div class="tblwrap"><table class="edit" id="veh"><thead><tr>${cz ? `<th title="Служба (підрозділ апарату), за якою закріплене авто — колонка «Підрозділ» реєстру і рядок у «Зведенні по області»">Служба</th>` : ""}${water ? `<th title="Авто — пробіг у км, норма л/100 км; водний транспорт і техніка (трактор) — робота в мотогодинах, норма л на 1 мотогодину">Тип</th>` : ""}<th style="min-width:200px">${cz ? "Марка ТЗ" : "Марка, ДНЗ"}</th>${cz ? "<th>Номерний знак</th>" : ""}<th>Норма, л/100 км${water ? "<br><small>(водний — л/мотогод)</small>" : ""}</th>
        <th>Норма пробігу, км/міс${water ? "<br><small>(водний — мотогод/міс)</small>" : ""}</th><th>Вид пального</th><th class="col-mvo" style="min-width:170px">МВО</th><th>Активне</th><th></th></tr></thead><tbody></tbody></table></div>
      <button class="btn sm js-addveh" style="margin-top:10px">${pog && unit.vehicles.length ? "➕ Додати ще авто (якщо за вами закріплено кілька)" : "➕ Додати авто"}</button>
      <datalist id="fuels"><option value="А-95"><option value="А-92"><option value="ДП"><option value="Газ/бенз"></datalist>
      <datalist id="suppliers">${C.SUPPLIERS.map((x) => `<option value="${x}">`).join("")}</datalist>
      ${cz ? `<datalist id="czsvc">${[...new Set(["ЦЗ", "Керівництво", "УПД", "УКЗ", "УЛМТЗ", "ТЦ", "УІАП", "ВК", "ВПЗ", "УОАЗОР", "ЗК", "СОЗДМТТО", "УФЗБО", ...unit.vehicles.map((v) => v.service).filter(Boolean)])].map((x) => `<option value="${esc(x)}">`).join("")}</datalist>` : ""}</div>
    <div class="panel"><h2>⛽ Джерела пального</h2>
      <p class="muted">Звідки підрозділ отримує пальне: кожне джерело — окрема колонка «Видано» й «Витрачено» в «Додатку 6» і окремий залишок у баку.
        Невеликим підрозділам досить стандартних джерел. Якщо пальне видають кілька МВО, різні АЗС чи постачальники — увімкніть свої джерела.</p>
      <div class="row" style="gap:18px;margin-bottom:10px">
        <label style="display:flex;gap:8px;align-items:center"><input type="radio" name="srcmode" value="std" ${(s.sources && s.sources.length) || (pog && !s.sources) ? "" : "checked"}> Стандартні (АЗС ГУНП талони, Талони, см/к, АЗС налив)</label>
        <label style="display:flex;gap:8px;align-items:center"><input type="radio" name="srcmode" value="custom" ${(s.sources && s.sources.length) || (pog && !s.sources) ? "checked" : ""}> Свої джерела (кілька МВО, АЗС, постачальників)</label></div>${cz ? `<button class="btn sm sky js-czsrc" style="margin:6px 0 4px" title="Талони, т/н, налив, налив/з, см/к, Ярошенко/Кузнівенко, ОВА — як колонки реєстру ЦЗ">🏢 Джерела як у реєстрі ЦЗ</button>` : ""}
      <label style="display:flex;gap:8px;align-items:center;margin-bottom:10px" title="У картці авто біля залишку на початок з'явиться вибір джерела — витрата із залишку піде в колонку цього джерела"><input type="checkbox" class="js-spick" ${s.start_pick ? "checked" : ""}> вказувати, з якого джерела залишок на початок</label>
      <label style="display:flex;gap:8px;align-items:center;margin-bottom:10px" title="У «Додатку 6»: спершу бензинові авто й рядок «Всього», потім дизельні й «Всього», в кінці «Разом»"><input type="checkbox" class="js-byfuel" ${s.reg_by_fuel ? "checked" : ""}> «Додаток 6»: розділяти авто за видом пального (бензин / дизель) з підсумками</label>
      <label style="display:flex;gap:8px;align-items:center;margin-bottom:10px" title="Під рядком «Всього» — окремі рядки: залишок на початок, видано, витрачено й залишок на кінець за кожним видом (с/к, талони…) і МВО"><input type="checkbox" class="js-breakdown" ${s.reg_breakdown ? "checked" : ""}> «Додаток 6»: під «Всього» — розбивка залишків і руху за видом та МВО</label>
      <div class="js-srcbox">
        <div class="tblwrap"><table class="edit" id="srcs"><thead><tr><th>Вид пального</th><th>Форма</th><th>Постачальник</th><th>МВО</th>
          <th style="min-width:220px">Назва колонки в реєстрі</th>${cz ? `<th title="У який акт списання ЦЗ іде пальне з цього джерела">Акт (ЦЗ)</th>` : `<th title="Субвенція / благодійна допомога — окремий акт списання з назвою джерела">Субвенція</th>`}<th>Активне</th><th></th></tr></thead><tbody></tbody></table></div>
        <button class="btn sm js-addsrc" style="margin-top:10px">➕ Додати джерело</button>
        <p class="muted" style="margin-top:8px">Порожній «Вид пального» — джерело для всіх авто. Порожня «Назва колонки» складається сама: «А-95 с/к UKRNAFTA Мосійченко».
          «Субвенція» — пальне з цього джерела списується окремим актом із назвою джерела (для BVS і назв зі словами «субвенція», «благо» галочка ставиться сама).
          Акти списання: с/к і талони — акт «Талони + см/к», АЗС ГУНП талони й АЗС налив — акт «АЗС»; якщо МВО кілька — окремий акт на кожну.</p></div>
      <h3 style="margin-top:14px">«Додаток 6»</h3>
      <div class="row" style="gap:18px">
        <label class="f">Колонки джерел<select data-k="reg_columns"><option value="all" ${s.reg_columns === "used" ? "" : "selected"}>усі налаштовані джерела</option>
          <option value="used" ${s.reg_columns === "used" ? "selected" : ""}>лише ті, по яких у місяці був рух</option></select></label>
        <label style="display:flex;gap:8px;align-items:center"><input type="checkbox" class="js-blago" ${s.show_blago === false ? "" : "checked"}> колонка «благо» у «Витрачено»</label>
        <label style="display:flex;gap:8px;align-items:center" title="Інакше — спочатку залишок на початок, потім видане"><input type="checkbox" class="js-isfirst" ${s.cons_issued_first ? "checked" : ""}> списувати спочатку видане за місяць, потім залишок
          <select class="js-isscope" style="width:auto;margin-left:6px" title="Для яких авто діє правило">
            ${[["all", "для всіх авто"], ["dp", "лише ДП"], ["benz", "лише бензин"]].map(([k, t]) => `<option value="${k}" ${(s.iss_first_scope || "all") === k ? "selected" : ""}>${t}</option>`).join("")}</select></label></div></div>
    <div class="panel"><h2>📄 Реквізити бланків</h2><div class="form-grid">
      ${f("org", "Установа (шапка ліворуч)")}${f("dept", "Підрозділ (другий рядок шапки)")}${f("unit", "Графа 2 «Підрозділ» у реєстрі")}
      ${f("title", "Назва реєстру (без «за … року»)", "w2")}${f("appendix", "Номер додатка")}${f("compiler", "Особа, яка склала реєстр (ПІБ для підпису)")}
      ${f("compiler2", "Ще підписує реєстр — МВО 2 (за потреби)")}${f("compiler3", "Ще підписує реєстр — МВО 3 (за потреби)")}</div>
      <h3 style="margin-top:14px">📦 Звіт про одержане і видане пальне («Додаток № 2»)</h3><div class="form-grid">
      ${f("stock_compiler", "«Звіт склав» — ПІБ (якщо порожньо — хто склав реєстр)")}${f("stock_check", "«Звірку з дорожніми листами провів» — посада, звання, ПІБ", "w2")}
      <label class="f">Графа 5 «Номенклатурний номер»<select data-k="stock_mvo_col">
        ${[["auto", "автоматично (кілька МВО — МВО, одна — вид)"], ["1", "МВО (графа 6 — вид)"], ["0", "вид: талони / с/к / налив (графа 6 — номінал)"]]
          .map(([v, t]) => `<option value="${v}" ${String(s.stock_mvo_col ?? "auto") === v ? "selected" : ""}>${t}</option>`).join("")}</select></label></div></div>
    <div class="panel"><h2>🧾 Акт списання (типова форма № З-2)</h2><div class="form-grid">
      ${f("edrpou", "Код за ЄДРПОУ")}${f("act_approver_title", "«Затверджую» — посада")}${f("act_approver", "«Затверджую» — ПІБ")}
      ${f("act_owner", "За ким закріплені ТЗ (у тексті акта)")}${f("act_order", "Ким призначена комісія (наказ)", "w2")}
      <label class="f w2">Голова комісії — посада, звання, ПІБ (родовий відмінок)<textarea data-k="act_chair_full" rows="2">${esc(s.act_chair_full)}</textarea></label>
      ${f("act_chair", "Голова комісії — ПІБ для підпису")}</div>
      <h3 style="margin-top:16px">Члени комісії</h3>
      <table class="edit" id="mem"><thead><tr><th>Посада, звання, ПІБ (родовий відмінок)</th><th style="width:220px">ПІБ для підпису</th><th style="width:40px"></th></tr></thead><tbody></tbody></table>
      <button class="btn sm js-addmem" style="margin-top:10px">➕ Додати члена комісії</button></div>
    <div class="panel"><h2>🔐 Ключ підрозділу</h2>
      <p class="muted">Дані підрозділу зашифровано ключем підрозділу. Змінюйте ключ, якщо його міг дізнатися сторонній або з підрозділу
        звільнився працівник (доступ до порталу йому також закриває адміністратор), — після зміни повідомте новий ключ колегам. Кнопка «Забути» прибирає ключ із цього комп'ютера (наступного разу його треба буде ввести).</p>
      <form class="js-kchange row" autocomplete="off">
        <label class="f">Поточний ключ<input name="old" type="password" required></label>
        <label class="f">Новий ключ (від 10 символів)<input name="n1" type="password" required minlength="10"></label>
        <label class="f">Повторіть новий ключ<input name="n2" type="password" required minlength="10"></label>
        <button class="btn sky">Змінити ключ</button></form>
      <button class="btn sm danger js-kforget" style="margin-top:10px">Забути ключ на цьому комп'ютері</button></div>
    <div class="stickybar"><button class="btn primary js-save">💾 Зберегти шаблон підрозділу</button><span class="muted js-st"></span></div>`);
  $app.querySelector(".js-kchange").addEventListener("submit", async (e) => {
    e.preventDefault(); const f = e.target;
    if (f.n1.value !== f.n2.value) { flash("err", "Нові ключі не збігаються."); return render(); }
    const kp = X.passProblem(f.n1.value, "Ключ підрозділу"); if (kp) { flash("err", kp); return render(); }
    busy(true);
    try {
      const fresh = await store.getUnit(unit.id);
      const dk = await X.unwrapWithPass(fresh.crypto.pass, f.old.value, X.aadPass(unit.id), true);
      await store.setUnitPass(unit.id, await X.wrapWithPass(dk, f.n1.value, X.aadPass(unit.id)));
      store.log("unit_key_change", "", unit.id);
      flash("ok", "Ключ підрозділу змінено. Колеги, які вже ввели ключ на своїх комп'ютерах, працюють далі; на новому комп'ютері знадобиться новий ключ.");
    } catch (err) { flash("err", store.errUa(err)); } finally { busy(false); }
    render();
  });
  $app.querySelector(".js-kforget").addEventListener("click", async () => {
    if (!confirm("Прибрати ключ підрозділу з цього комп'ютера? Наступного разу його доведеться ввести.")) return;
    await X.keyCache.del(keyCacheId(unit.id)); delete state.keys[unit.id];
    flash("ok", "Ключ прибрано з цього комп'ютера."); render();
  });

  const vbody = $app.querySelector("#veh tbody"), mbody = $app.querySelector("#mem tbody");
  const addVeh = (v) => {
    const tr = document.createElement("tr"); tr.dataset.id = v.id || C.newId();
    tr.innerHTML = `${cz ? `<td><input data-f="service" list="czsvc" value="${esc(v.service || "")}" placeholder="ЦЗ" style="width:110px"></td>` : ""}${water ? `<td><select data-f="kind"><option value="" ${C.isWater(v) ? "" : "selected"}>🚗 авто</option><option value="water" ${v.kind === "water" ? "selected" : ""}>🚤 водний</option><option value="moto" ${v.kind === "moto" ? "selected" : ""}>🚜 техніка (мотогод.)</option></select></td>` : ""}<td><input data-f="name" value="${esc(v.name)}" placeholder="${cz ? "Марка" : "Марка модель номер"}"></td>
      ${cz ? `<td><input data-f="plate" value="${esc(v.plate || "")}" placeholder="1714" style="width:110px"></td>` : ""}
      <td><input data-f="rate" type="number" step="0.1" min="0" value="${v.rate ?? ""}" title="Норма витрати (для «Газ/бенз» — на бензині)">
        <input data-f="rate_gas" type="number" step="0.1" min="0" value="${v.rate_gas || ""}" placeholder="на газу" title="«Газ/бенз»: норма витрати на газу, л/100 км"
          style="margin-top:4px;border-color:#7dd3fc;${C.isDual(v) ? "" : "display:none"}"></td>
      <td><input data-f="month_norm_km" type="number" step="${C.isWater(v) ? "0.1" : "10"}" min="0" value="${v.month_norm_km ?? (C.isWater(v) ? "" : 2640)}"></td>
      <td><input data-f="fuel" list="fuels" value="${esc(v.fuel ?? "А-95")}"></td>
      <td class="col-mvo"><div class="mvopick"><input data-f="mvo_text" value="${esc(v.mvo_text)}" placeholder="за замовчуванням — хто склав" title="Можна кілька МВО через кому"><button type="button" class="btn sm js-mvo" title="Вибрати одну або кілька МВО">▾</button><div class="mvomenu"></div></div></td>
      <td class="c"><input data-f="active" type="checkbox" ${v.active === false ? "" : "checked"}><input type="hidden" data-f="source" data-cur="${esc(v.source || "smk")}" value="${C.NO_MAIN}"></td>
      <td style="white-space:nowrap"><button class="btn sm js-up" title="Вище в списку">▲</button><button class="btn sm js-down" title="Нижче в списку">▼</button>
        <button class="btn sm danger js-del" title="Видалити з довідника">🗑</button></td>`;
    tr.querySelector(".js-del").addEventListener("click", () => { if (confirm("Видалити авто з довідника?")) tr.remove(); });
    // «Газ/бенз» — друге поле норми (на газу)
    { const fi = tr.querySelector("[data-f=fuel]"), rg = tr.querySelector("[data-f=rate_gas]");
      const tg = () => { rg.style.display = C.isDual({ fuel: fi.value }) ? "" : "none"; }; fi.addEventListener("input", tg); fi.addEventListener("change", tg); }
    // порядок авто в довіднику = порядок карток, реєстру й актів (зберігається кнопкою «Зберегти»)
    const flashRow = () => { tr.classList.add("moved"); setTimeout(() => tr.classList.remove("moved"), 600); };
    tr.querySelector(".js-up").addEventListener("click", () => { const p = tr.previousElementSibling; if (p) { p.before(tr); flashRow(); } });
    tr.querySelector(".js-down").addEventListener("click", () => { const n = tr.nextElementSibling; if (n) { n.after(tr); flashRow(); } });
    bindMvoPick(tr);
    vbody.appendChild(tr);
  };
  // вибір кількох МВО для авто: прізвища з інших авто, джерел і «хто склав»
  const mvoParts = (t) => String(t || "").split(/[,;]/).map((x) => x.trim()).filter(Boolean);
  const knownMvos = () => {
    const out = new Set();
    vbody.querySelectorAll("[data-f=mvo_text]").forEach((i) => mvoParts(i.value).forEach((x) => out.add(x)));
    const comp = $app.querySelector("[data-k=compiler]"); mvoParts(comp && comp.value).forEach((x) => out.add(x));
    [...sbody.querySelectorAll("[data-f=mvo]")].forEach((i) => { const x = i.value.trim(); if (x && ![...out].some((y) => y.startsWith(x))) out.add(x); });
    return [...out].sort((a, b) => a.localeCompare(b, "uk"));
  };
  function bindMvoPick(tr) {
    const inpM = tr.querySelector("[data-f=mvo_text]"), menu = tr.querySelector(".mvomenu");
    tr.querySelector(".js-mvo").addEventListener("click", () => {
      if (menu.classList.toggle("on")) {
        const cur = mvoParts(inpM.value);
        menu.innerHTML = knownMvos().map((x) => `<label><input type="checkbox" value="${esc(x)}" ${cur.includes(x) ? "checked" : ""}> ${esc(x)}</label>`).join("") ||
          `<span class="muted">Впишіть прізвище в поле</span>`;
        menu.querySelectorAll("input").forEach((c) => c.addEventListener("change", () => {
          const now = mvoParts(inpM.value).filter((x) => x !== c.value);
          if (c.checked) now.push(c.value);
          inpM.value = now.join(", ");
        }));
      }
    });
    document.addEventListener("click", (ev) => { if (!tr.contains(ev.target)) menu.classList.remove("on"); });
  }
  const addMem = (m) => {
    const tr = document.createElement("tr");
    tr.innerHTML = `<td><input data-f="full" value="${esc(m.full)}" placeholder="начальника … капітана поліції Прізвища І.Б."></td>
      <td><input data-f="short" value="${esc(m.short)}" placeholder="Прізвище І.Б."></td><td><button class="btn sm danger">🗑</button></td>`;
    tr.querySelector("button").addEventListener("click", () => tr.remove());
    mbody.appendChild(tr);
  };
  // --- джерела пального
  const sbody = $app.querySelector("#srcs tbody");
  const addSrc = (x) => {
    const tr = document.createElement("tr"); tr.dataset.id = x.id || C.normalizeSource({}).id;
    tr.innerHTML = `<td><input data-f="fuel" list="fuels" value="${esc(x.fuel)}" placeholder="будь-який" style="width:90px"></td>
      <td><select data-f="form">${C.FORMS.map((fm) => `<option ${fm === (x.form || "с/к") ? "selected" : ""}>${esc(fm)}</option>`).join("")}</select></td>
      <td><input data-f="supplier" list="suppliers" value="${esc(x.supplier)}" placeholder="необов'язково" style="width:120px"></td>
      <td><input data-f="mvo" value="${esc(x.mvo)}" placeholder="з картки авто" style="width:140px"></td>
      <td><input data-f="label" value="${esc(C.LEGACY_SOURCES.some((l) => l.id === x.id && l.label === x.label) ? "" : x.label)}" placeholder="${esc(C.sourceTitle({ ...x, label: "" }))}"></td>
      ${cz ? `<td><select data-f="cz_act">${Object.entries(C.CZ_ACTS).map(([k, t]) => `<option value="${k}" ${C.czActOf(x) === k ? "selected" : ""}>${esc(t)}</option>`).join("")}</select></td>`
        : `<td class="c"><input data-f="subv" type="checkbox" ${C.isSubv(x) ? "checked" : ""} title="Окремий акт списання (субвенція / благо)">${unit.kind === "pog"
          ? `<label style="display:block;font-size:.72rem;white-space:nowrap;margin-top:4px" title="Пальне видав МВО підрозділу — його списує підрозділ: у реєстрі й акті ПОГ цього джерела немає, частка автоматично йде в реєстр і акт підрозділу"><input data-f="parent_mvo" type="checkbox" ${x.parent_mvo ? "checked" : ""}> від МВО підрозділу</label>` : ""}</td>`}
      <td class="c"><input data-f="active" type="checkbox" ${x.active === false ? "" : "checked"}></td>
      <td><button class="btn sm danger js-del" title="Прибрати джерело">🗑</button></td>`;
    const sv = tr.querySelector("[data-f=subv]");
    if (sv) {
      sv.addEventListener("change", () => { tr.dataset.svt = "1"; });
      tr.querySelectorAll("[data-f=supplier],[data-f=label]").forEach((i) => i.addEventListener("input", () => {
        if (!tr.dataset.svt && x.subv === undefined) sv.checked = C.autoSubv({ supplier: tr.querySelector("[data-f=supplier]").value, label: tr.querySelector("[data-f=label]").value });
      }));
    }
    tr.querySelector(".js-del").addEventListener("click", () => { if (confirm("Прибрати джерело? Дані минулих місяців збережуться.")) { tr.remove(); refreshSrcSelects(); } });
    tr.querySelectorAll("input,select").forEach((i) => i.addEventListener("input", () => {
      tr.querySelector("[data-f=label]").placeholder = C.sourceTitle({ ...readSrc(tr), label: "" }); refreshSrcSelects(); }));
    sbody.appendChild(tr);
  };
  const readSrc = (tr) => { const x = { id: tr.dataset.id }; tr.querySelectorAll("[data-f]").forEach((i) => { x[i.dataset.f] = i.type === "checkbox" ? i.checked : i.value.trim(); }); return C.normalizeSource(x); };
  const custom = () => $app.querySelector("input[name=srcmode]:checked").value === "custom";
  const currentSources = () => (custom() ? [...sbody.querySelectorAll("tr")].map(readSrc) : C.unitSources({}));
  function refreshSrcSelects() {
    const list = currentSources().filter((x) => x.active);
    // «Основне джерело» в автопарку не показуємо: свої джерела — витрата розподіляється автоматично («різні»);
    // стандартні джерела — лишається збережене (за замовчуванням с/к), куди йде залишок, не описаний вручну
    vbody.querySelectorAll("input[type=hidden][data-f=source]").forEach((h) => {
      const cur = h.dataset.cur || "smk";
      h.value = cz || custom() ? C.NO_MAIN : (list.some((x) => x.id === cur) ? cur : "smk");
    });
    vbody.querySelectorAll("select[data-f=source]").forEach((sel) => {
      if (!sel.dataset.b) { sel.dataset.b = 1; sel.addEventListener("change", () => { sel.dataset.cur = sel.value; }); }
      let cur = sel.dataset.cur;            // вибір користувача (а не те, що браузер вибрав за замовчуванням)
      if (custom() && !list.some((x) => x.id === cur)) cur = C.NO_MAIN;   // за замовчуванням — «різні»
      sel.innerHTML = list.map((x) => `<option value="${x.id}" ${x.id === cur ? "selected" : ""}>${esc(C.sourceTitle(x))}</option>`).join("") +
        (custom() && list.length ? `<option value="${C.NO_MAIN}" ${cur === C.NO_MAIN ? "selected" : ""}>— різні (без основного) —</option>` : "");
    });
  }
  (s.sources && s.sources.length ? C.unitSources(s) : C.LEGACY_SOURCES.map((l) => ({ ...l }))).forEach(addSrc);
  // свої джерела: МВО визначаються джерелами (хто видавав / чий залишок) — колонку МВО авто ховаємо
  const toggleBox = () => { $app.querySelector(".js-srcbox").style.display = custom() ? "" : "none"; $app.querySelector("#veh").classList.toggle("custom", custom()); refreshSrcSelects(); };
  $app.querySelectorAll("input[name=srcmode]").forEach((r) => r.addEventListener("change", toggleBox));
  $app.querySelector(".js-addsrc").addEventListener("click", () => { addSrc({ form: "с/к" }); refreshSrcSelects(); });
  $app.querySelector(".js-czsrc")?.addEventListener("click", () => {
    if (sbody.querySelectorAll("tr").length && !confirm("Замінити джерела на набір реєстру ЦЗ (талони, т/н, налив, налив/з, см/к, Ярошенко/Кузнівенко, ОВА)? МВО допишіть самі.")) return;
    const cm = $app.querySelector("input[name=srcmode][value=custom]"); if (cm && !cm.checked) { cm.checked = true; cm.dispatchEvent(new Event("change", { bubbles: true })); }
    sbody.innerHTML = "";
    for (const [form, label, mvo, a] of [["талони", "талони", "", "ts"], ["талони", "т/н", "", "ts"], ["АЗС налив", "налив", "", "nal"], ["АЗС налив", "налив/з", "", "nalz"],
      ["с/к", "см/к", "", "ts"], ["с/к", "Ярошенко/Кузнівенко", "Ярошенко", "ts"], ["с/к", "Ярошенко/Кузнівенко", "Кузнівенко", "ts"], ["Налив ОВА", "ОВА", "", "ova"]])
      addSrc(C.normalizeSource({ form, label, mvo, cz_act: a, fuel: "" }));
    refreshSrcSelects();
  });

  unit.vehicles.forEach(addVeh); if (!unit.vehicles.length) addVeh({});
  toggleBox();
  (s.act_members || []).forEach(addMem);
  $app.querySelector(".js-addveh").addEventListener("click", () => {
    addVeh({}); refreshSrcSelects();
  });
  $app.querySelector(".js-seedreq")?.addEventListener("click", async () => {
    if (!confirm("Замінити реквізити бланків і склад комісії на актуальні з підрозділу?")) return;
    busy(true);
    try {
      await ensurePogKey(unit);
      const seed = await store.getPogSeed(unit.id);
      if (!seed || !unit.pogkey || seed.kid !== unit.pogkey.kid || seed.parent_id !== unit.parent_id) {
        flash("info", "Реквізити підрозділу ще не надійшли: вони оновлюються, коли хтось із працівників підрозділу відкриває портал (або адміністратор — «Зведення по області»). Спробуйте пізніше.");
      } else {
        const priv = await X.openPogPriv(unit.dk, unit.pogkey, X.aadPogKey(unit.id));
        const fromParent = await X.openForDisp(seed, priv, X.aadPogSeed(unit.id));
        await writeUnit(unit, { ...unit.settings, ...C.pickSeed(fromParent) }, unit.vehicles);
        store.log("pog_seed_self", unit.parent_name || "", unit.id);
        flash("ok", `Реквізити й комісію взято з підрозділу (стан на ${String(seed.updated_at || "").slice(0, 16).replace("T", " ")}).`);
      }
    } catch (err) { flash("err", store.errUa(err)); } finally { busy(false); }
    render();
  });
  $app.querySelector(".js-addmem").addEventListener("click", () => addMem({}));
  $app.querySelector(".js-save").addEventListener("click", async () => {
    const settings = { ...s };
    $app.querySelectorAll("[data-k]").forEach((i) => { settings[i.dataset.k] = i.value.trim(); });
    settings.show_blago = $app.querySelector(".js-blago").checked;
    delete settings.start_by_mvo;
    settings.cons_issued_first = $app.querySelector(".js-isfirst").checked;
    settings.iss_first_scope = $app.querySelector(".js-isscope").value;
    delete settings.iss_first_split; delete settings.iss_first_dp; delete settings.iss_first_benz;
    settings.start_pick = $app.querySelector(".js-spick").checked;
    settings.reg_by_fuel = $app.querySelector(".js-byfuel").checked;
    settings.reg_breakdown = $app.querySelector(".js-breakdown").checked;
    if (custom()) {
      const list = [...sbody.querySelectorAll("tr")].map(readSrc);
      if (!list.length) { flash("err", "Додайте хоча б одне джерело пального або оберіть стандартні."); return render(); }
      settings.sources = list;
    } else delete settings.sources;
    settings.act_members = [...mbody.querySelectorAll("tr")].map((tr) => ({ full: tr.querySelector("[data-f=full]").value.trim(),
      short: tr.querySelector("[data-f=short]").value.trim() })).filter((m) => m.full || m.short);
    const vehicles = [...vbody.querySelectorAll("tr")].map((tr) => {
      const v = { id: tr.dataset.id };
      tr.querySelectorAll("[data-f]").forEach((i) => { v[i.dataset.f] = i.type === "checkbox" ? i.checked : i.value; });
      if (!String(v.mvo_text || "").trim()) v.mvo_text = settings.compiler || "";
      return C.normalizeVehicle(v);
    }).filter((v) => v.name);
    const st = $app.querySelector(".js-st"); st.textContent = "Збереження…"; busy(true);
    try {
      await writeUnit(unit, settings, vehicles);
      store.log("fleet_save", `${vehicles.length} авто`, unit.id);
      flash("ok", "Шаблон підрозділу збережено.");
      go(onboarding && vehicles.length ? "#/entry" : "#/fleet");
    } catch (err) { st.textContent = "⚠️ " + store.errUa(err); } finally { busy(false); }
  });
}

// ============================================================ адміністрування
// ------------------------------------------------------------ випадаючий список із пошуком (на місці <select>)
function searchSelect(sel) {
  if (!sel || sel.dataset.ss) return; sel.dataset.ss = "1";
  const box = document.createElement("div"); box.className = "usw usw-inline";
  const opts = [...sel.options].map((o) => ({ v: o.value, t: o.textContent }));
  const label = () => (opts.find((o) => o.v === sel.value) || { t: "—" }).t;
  box.innerHTML = `<button type="button" class="usw-btn"><span></span><span class="usw-ch">▾</span></button>
    <div class="usw-pop" hidden><input class="usw-q" type="search" placeholder="🔍 Пошук підрозділу…" autocomplete="off"><div class="usw-list">${opts.map((o) =>
      `<button type="button" class="usw-it" data-v="${esc(o.v)}">${esc(o.t)}</button>`).join("")}</div><div class="usw-none muted" hidden>Нічого не знайдено</div></div>`;
  sel.hidden = true; sel.after(box);
  const btn = box.querySelector(".usw-btn"), pop = box.querySelector(".usw-pop"), q = box.querySelector(".usw-q"), items = [...box.querySelectorAll(".usw-it")];
  const sync = () => { btn.firstElementChild.textContent = label(); items.forEach((i) => i.classList.toggle("on", i.dataset.v === sel.value)); };
  const norm = (t) => String(t).toLowerCase().replace(/['’`ʼ]/g, "").replace(/\s+/g, " ");
  const filter = () => {
    const w = norm(q.value).trim().split(" ").filter(Boolean); let n = 0;
    for (const it of items) { const ok = w.every((x) => norm(it.textContent).includes(x)); it.hidden = !ok; it.classList.toggle("hl", ok && !n); if (ok) n++; }
    box.querySelector(".usw-none").hidden = n > 0;
  };
  // список має бути поверх сусідніх карток (у них власний шар через backdrop-filter) — піднімаємо предків, поки список відкритий
  const lifts = () => { const a = []; for (let el = box.parentElement; el && el !== document.body; el = el.parentElement) if (el.matches(".panel, tr, td, .tblwrap")) a.push(el); return a; };
  const lift = (on) => lifts().forEach((el) => el.classList.toggle("usw-lift", on));
  const close = (e) => { if (!box.contains(e.target)) { pop.hidden = true; lift(false); document.removeEventListener("mousedown", close); } };
  const pick = (v) => { pop.hidden = true; lift(false); if (v == null) return; if (v !== sel.value) { sel.value = v; sync(); sel.dispatchEvent(new Event("change", { bubbles: true })); } };
  btn.addEventListener("click", () => {
    pop.hidden = !pop.hidden; lift(!pop.hidden);
    if (!pop.hidden) { q.value = ""; filter(); q.focus(); box.querySelector(".usw-it.on")?.scrollIntoView({ block: "nearest" }); document.addEventListener("mousedown", close); }
  });
  q.addEventListener("input", filter);
  q.addEventListener("keydown", (e) => {
    const vis = items.filter((i) => !i.hidden), cur = vis.findIndex((i) => i.classList.contains("hl"));
    if (e.key === "Escape") { pop.hidden = true; lift(false); }
    else if (e.key === "Enter") { e.preventDefault(); pick((vis[cur] || vis[0])?.dataset.v); }
    else if (e.key === "ArrowDown" || e.key === "ArrowUp") {
      e.preventDefault(); if (!vis.length) return;
      const nx = vis[(cur + (e.key === "ArrowDown" ? 1 : -1) + vis.length) % vis.length];
      items.forEach((i) => i.classList.remove("hl")); nx.classList.add("hl"); nx.scrollIntoView({ block: "nearest" });
    }
  });
  items.forEach((it) => it.addEventListener("click", () => pick(it.dataset.v)));
  sync();
}
async function pageAdmin(sub, q) {
  if (!isAdmin()) return go("#/entry");
  const tab = sub || "requests";
  const [users, units] = await Promise.all([store.listUsers(), store.listUnits()]);
  state.units = units; setUserStats(users);
  const unitName = (id) => { const x = units.find((u) => u.id === id); return x ? (x.kind === "pog" ? `${x.name}${x.solo ? " · окремий кабінет" : ""} (${x.parent_name || "—"})` : x.name) : "—"; };
  const regular = units.filter((u) => u.kind !== "pog"), pogs = units.filter((u) => u.kind === "pog");
  const usersIn = (id) => users.filter((u) => u.unit_id === id).length;
  const tabs = `<nav class="tabs" style="margin-top:16px">
    ${[["requests", "Заявки", state.pendingCount], ["users", "Користувачі"], ["units", `Підрозділи (${regular.length})`], ["pog", `👮 ПОГ (${pogs.length})`], ["summary", "📊 Зведення по області"], ["audit", "Журнал дій"]]
      .map(([k, l, b]) => `<a href="#/admin/${k}" class="${tab === k ? "on" : ""}">${l}${b ? `<span class="badge">${b}</span>` : ""}</a>`).join("")}</nav>`;
  let body = "";
  const pogCabs = units.filter((x) => x.kind === "pog").sort((a, b) => a.name.localeCompare(b.name, "uk"));
  // повторна реєстрація: наявний кабінет з тим самим прізвищем (без користувача) — вибрати одразу
  const cabFor = (u) => { const sn = C.shortName(u.full_name).toLowerCase(), last = String(u.full_name || "").trim().split(/\s+/)[0].toLowerCase();
    const free = pogCabs.filter((x) => !users.some((y) => y.uid !== u.uid && y.unit_id === x.id && y.status === "active"));
    return free.find((x) => x.name.toLowerCase() === `пог ${sn}` || x.name.toLowerCase() === sn) || (last.length > 2 ? free.find((x) => x.name.toLowerCase().includes(last)) : null) || null; };
  const unitOptions = (sel) => regular.map((u) => `<option value="${u.id}" ${u.id === sel ? "selected" : ""}>${esc(u.name)}</option>`).join("");

  if (tab === "requests") {
    const pend = users.filter((u) => u.status === "pending");
    body = `<div class="panel"><h2>Заявки на реєстрацію</h2>${pend.length ? "" : `<p class="muted">Нових заявок немає.</p>`}
      ${pend.some((u) => u.pog_req) && !state.adminPriv ? adminKeyForm("Для ПОГ реквізити й комісія копіюються з підрозділу — для цього потрібен ключ адміністратора.") : ""}
      ${pend.map((u) => {
        const match = regular.find((x) => x.name.toLowerCase() === String(u.requested_unit || "").toLowerCase());
        return `<div class="panel" style="background:rgba(2,6,23,.45)" data-uid="${u.uid}">
          <div><b>${esc(u.full_name)}</b> · ${esc(u.position)}${u.phone ? " · " + esc(u.phone) : ""}<br>
            <span class="muted">${esc(u.email)} · вказаний підрозділ: <b>${esc(u.requested_unit)}</b>${u.pog_req ? ` · <span class="pill info">👮 ПОГ</span>` : ""} · подано ${esc(u.created_at || "")}</span></div>
          <div class="row" style="margin-top:10px">
            <label class="f">Прив'язати до підрозділу<select class="js-unitsel"><option value="new" ${match || cabFor(u) ? "" : "selected"}>➕ Створити новий підрозділ</option>${unitOptions(match?.id)}${pogCabs.length ? `<optgroup label="Наявні кабінети ПОГ / окремі (повторна реєстрація)">${pogCabs.map((x) =>
              `<option value="${x.id}" ${cabFor(u) === x ? "selected" : ""}>${x.solo ? "👤" : "👮"} ${esc(x.name)} · ${esc(x.parent_name || "—")}</option>`).join("")}</optgroup>` : ""}</select></label>
            <label class="f js-newname" ${match || cabFor(u) ? 'style="display:none"' : ""}>Назва нового підрозділу<input value="${esc(u.requested_unit)}"></label>
            <label class="f">Роль<select class="js-role"><option value="user" ${u.pog_req ? "" : "selected"}>Користувач підрозділу</option><option value="pog" ${u.pog_req ? "selected" : ""}>ПОГ — окремий кабінет у складі підрозділу</option><option value="dispatcher">Диспетчер (перевірка розрахунків, уся область)</option><option value="pogsup">Керівництво ПОГ (перегляд кабінетів усіх ПОГ області)</option><option value="distsup">Керівництво Полтавського району (перегляд Полтавського РУП і підрозділів «… ПРУП»)</option><option value="admin">Адміністратор</option></select></label>
            <button class="btn primary js-approve">✓ Підтвердити</button></div>
          <div style="margin-top:8px"><button class="btn sm danger js-reject">✕ Відхилити</button> <button class="btn sm danger js-udel">🗑 Видалити заявку</button></div></div>`;
      }).join("")}</div>`;
  } else if (tab === "users") {
    const list = users.filter((u) => u.status !== "pending").sort((a, b) => unitName(a.unit_id).localeCompare(unitName(b.unit_id), "uk"));
    body = `<div class="panel"><h2>Користувачі</h2>
      <div class="row ufilter" style="gap:10px;margin-bottom:12px">
        <input class="js-uq" placeholder="🔍 ПІБ, e-mail, посада, телефон" style="flex:1;min-width:240px;max-width:420px">
        <select class="js-urole"><option value="">усі ролі</option>${Object.entries(ROLE_UA).map(([k, l]) => `<option value="${k}">${l}</option>`).join("")}<option value="pog">👮 ПОГ</option></select>
        <select class="js-uunit"><option value="">усі підрозділи</option><option value="-">без підрозділу</option>${regular.map((x) => `<option value="${x.id}">${esc(x.name)}</option>`).join("")}</select>
        <select class="js-ust"><option value="">усі статуси</option><option value="active">активні</option><option value="blocked">заблоковані</option><option value="rejected">відхилені</option></select>
        <span class="muted js-ucount"></span></div>
      <table class="list"><thead><tr><th>ПІБ / посада</th><th>E-mail</th><th>Підрозділ і роль</th><th>Статус</th><th>Останній вхід</th><th>Дії</th></tr></thead><tbody>
      ${list.map((u) => `<tr data-uid="${u.uid}" data-pog="${pogs.some((x) => x.id === u.unit_id) ? 1 : 0}" data-role="${esc(u.role || "user")}" data-unit="${esc((() => { const x = units.find((y) => y.id === u.unit_id); return x ? (x.kind === "pog" ? x.parent_id : x.id) : "-"; })())}" data-st="${esc(u.status)}"
        data-s="${esc([u.full_name, u.email, u.position, u.phone, unitName(u.unit_id)].join(" ").toLowerCase())}"><td><b>${esc(u.full_name)}</b><br><span class="muted">${esc(u.position)}${u.phone ? " · " + esc(u.phone) : ""}</span></td>
        <td>${esc(u.email)}</td>
        <td>${pogs.some((x) => x.id === u.unit_id) ? `<span class="pill info">${pogs.find((x) => x.id === u.unit_id).solo ? "👤 окремий кабінет" : "👮 ПОГ"}</span> ${esc(unitName(u.unit_id))}<br><span class="muted">переведення — на вкладці «ПОГ»</span>
          <details style="margin-top:4px"><summary class="muted" style="cursor:pointer">↩️ Не ПОГ — зробити працівником підрозділу</summary>
          <div class="row" style="gap:6px;margin-top:6px"><select class="js-unitsel">${unitOptions(pogs.find((x) => x.id === u.unit_id).parent_id)}</select>
          <select class="js-role">${[...Object.entries(ROLE_UA), ["dispunit", "диспетчер + кабінет підрозділу"]].map(([k, l]) => `<option value="${k}" ${k === "user" ? "selected" : ""}>${l}</option>`).join("")}</select>
          <button class="btn sm js-usave" data-frompog="${esc(u.unit_id)}">Зберегти</button></div></details>`
          : `<div class="row" style="gap:6px"><select class="js-unitsel">${unitOptions(u.unit_id)}</select>
          <select class="js-role">${[...Object.entries(ROLE_UA), ["dispunit", "диспетчер + кабінет підрозділу"]].map(([k, l]) => {
            const on = k === "dispunit" ? u.role === "dispatcher" && !!u.unit_id : u.role === k && !(k === "dispatcher" && u.unit_id);
            return `<option value="${k}" ${on ? "selected" : ""}>${l}</option>`; }).join("")}</select>
          <button class="btn sm js-usave">Зберегти</button></div>`}</td>
        <td>${u.status === "active" ? `<span class="pill ok">активний</span>` : u.status === "blocked" ? `<span class="pill err">заблокований</span>` : `<span class="pill mut">${esc(u.status)}</span>`}</td>
        <td class="muted">${esc(u.last_login || "—")}</td>
        <td><button class="btn sm js-ureset">✉️ Лист для скидання пароля</button>
          ${u.status === "active" && (u.role || "user") === "user" && regular.some((x) => x.id === u.unit_id) ? `<button class="btn sm js-usolo" title="Окремий кабінет у складі підрозділу: свій ключ, своє авто, свої документи; інших авто підрозділу не бачить (як ПОГ, але не ПОГ)">👤 Окремий кабінет</button>` : ""}
          ${u.uid !== state.authUser.uid ? `${u.status === "active" ? `<button class="btn sm danger js-ublock">Заблокувати</button>` : `<button class="btn sm js-uunblock">Розблокувати</button>`}
          <button class="btn sm danger js-udel">🗑 Видалити</button>` : ""}</td></tr>`).join("")}</tbody></table>
      <p class="muted">Видалення прибирає профіль і доступ до даних. Якщо людина знову увійде зі своїм e-mail, портал запропонує подати нову заявку.</p>
      <h3 style="margin-top:18px">🧮 Диспетчер</h3>
      <p class="muted">Диспетчер бачить лише довідник авто всіх підрозділів (назва, норма, пальне) і рахує витрату на своєму екрані — показників підрозділів він не бачить і нічого в них не змінює.
        Ключ диспетчера створює перший диспетчер; якщо його забули — скиньте, і диспетчер створить новий (довідники підрозділів оновляться, коли їх відкриють).</p>
      <div class="row" style="gap:8px;align-items:center">
        <button class="btn sm js-dsetshow">🔑 ${(await store.getDispPub().catch(() => null)) ? "Змінити ключ диспетчера" : "Встановити ключ диспетчера"}</button>
        ${(await store.getDispPub().catch(() => null)) ? `<button class="btn sm danger js-dispreset">Скинути ключ диспетчера</button>` : `<span class="muted">Ключ диспетчера ще не створено.</span>`}</div>
      <form class="js-dset row" hidden autocomplete="off" style="margin-top:8px;gap:8px">
        <input name="n1" type="password" placeholder="новий ключ диспетчера (від 10 символів)" required minlength="10">
        <input name="n2" type="password" placeholder="повторіть ключ" required minlength="10">
        <button class="btn sm primary">Зберегти новий ключ</button></form>
      <p class="muted" style="margin-top:6px">Новий ключ замінює старий для всіх диспетчерів — передайте його їм особисто. Довідники авто оновляться, коли підрозділи відкриють портал
        або коли ви відкриєте «Зведення по області» з ключем адміністратора.</p></div>`;
  } else if (tab === "units") {
    const dsPub = await store.getDistSupPub().catch(() => null);
    if (state.adminPriv) { try { await syncDistSupAccess(regular, pogs, users); } catch (err) { state.distSyncErr = [store.errUa(err)]; } }
    const dist = pogs.filter((u) => isDistPog(u, regular)), distParents = regular.filter(isPoltavaDist);
    body = `<div class="panel"><h2>🏛 Керівництво Полтавського району</h2>
      <p class="muted">Підрозділи району: ${distParents.map((u) => esc(u.name)).join(", ") || "—"}.</p>
      <p class="muted">Бачить (лише перегляд) кабінети ПОГ цих підрозділів — авто самих підрозділів не бачить: ${dist.length ? dist.map((u) => `<b>${esc(u.name)}</b>${!dsPub ? "" : u.dswrap && u.dswrap.kid === dsPub.kid ? " ✓" : u.crypto ? " <span class='muted'>(відкриється з ключем адміністратора)</span>" : " <span class='muted'>(ключ підрозділу ще не створено)</span>"}`).join(", ") : "— у підрозділах району ще немає ПОГ"}.
        До району належать «Полтавський РУП (ГУНП)» і підрозділи, назва яких закінчується на «ПРУП», «ПРУП ГУНП» або «Полтавського РУП (ГУНП)».</p>
      ${state.adminPriv ? "" : `<p class="muted">Відкрийте ключ адміністратора, щоб нові ПОГ району відкрилися для керівництва.</p>`}
      ${state.adminPriv && state.distSyncErr && state.distSyncErr.length ? `<div class="flash err">Не вдалося відкрити для керівництва району: ${esc(state.distSyncErr.join("; "))}</div>` : ""}
      ${dsPub ? `<button class="btn sm danger js-dsreset">Скинути ключ керівництва району</button>` : `<span class="muted">Ключ керівництва району ще не створено — його створить користувач із цією роллю при першому вході.</span>`}</div>
    <div class="panel"><h2>Підрозділи</h2><div class="row" style="margin-bottom:14px">
      <label class="f">Новий підрозділ<input class="js-newunit" placeholder="напр. Кременчуцьке РУП ГУНП" style="min-width:320px"></label><button class="btn sky js-ucreate">➕ Створити</button></div>
      <div class="row" style="margin-bottom:10px"><input class="js-ufind" type="search" placeholder="🔍 Пошук підрозділу…" style="min-width:320px" autocomplete="off">
        <span class="muted js-ufound"></span></div>
      ${state.adminPriv ? "" : adminKeyForm("Відкрийте ключ адміністратора, щоб встановлювати новий ключ підрозділу, який його забув.")}
      <table class="list"><thead><tr><th>Назва</th><th class="num">Користувачів</th><th class="num">Авто</th><th>Шифрування</th><th>Дії</th></tr></thead><tbody>
      ${regular.map((u) => `<tr data-id="${u.id}"><td><div class="row" style="gap:6px"><input class="js-uname" value="${esc(u.name)}" style="min-width:300px"><button class="btn sm js-urename">Перейменувати</button></div></td>
        <td class="num">${usersIn(u.id)}</td><td class="num">${u.n_vehicles ?? 0}</td>
        <td>${u.crypto ? `<span class="pill ok">🔒 увімкнено</span>` : `<span class="pill mut">ключ ще не створено</span>`}</td>
        <td><button class="btn sm js-open">Відкрити як підрозділ →</button> <button class="btn sm danger js-unitdel">🗑 Видалити</button>
          <label class="muted" style="display:inline-flex;gap:6px;align-items:center;margin-left:8px" title="Особливий режим ЦЗ: служби авто, «передано з ТЗ на ТЗ», реєстр у Excel, свої акти"><input type="checkbox" class="js-cz" ${u.profile === "cz" ? "checked" : ""}> режим ЦЗ</label>
          <label class="muted" style="display:inline-flex;gap:6px;align-items:center;margin-left:8px" title="Водний транспорт (катери): у автопарку можна обрати тип «водний» — робота в мотогодинах, норма л/мотогод"><input type="checkbox" class="js-water" ${u.water ? "checked" : ""}> водний транспорт</label>
          <label class="muted" style="display:inline-flex;gap:6px;align-items:center;margin-left:8px" title="Порядок списання: спершу все з АЗС (талони АЗС ГУНП, АЗС налив) і загального фонду (з/ф), потім інші джерела"><input type="checkbox" class="js-azsf" ${u.azs_first ? "checked" : ""}> спершу АЗС і з/ф</label>
          ${u.crypto && state.adminPriv ? `<button class="btn sm js-rkshow">🔑 Новий ключ підрозділу</button>
          <form class="js-rk row" hidden autocomplete="off" style="margin-top:8px"><input name="n1" type="password" placeholder="новий ключ (від 10 символів)" required minlength="10">
            <input name="n2" type="password" placeholder="повторіть" required minlength="10"><button class="btn sm primary">Встановити</button></form>` : ""}</td></tr>`).join("")}
      </tbody></table></div>`;
  } else if (tab === "pog") {
    const supPub = await store.getPogSupPub().catch(() => null);
    if (state.adminPriv) {
      try { await syncDistSupAccess(regular, pogs, users); } catch (err) { state.distSyncErr = [store.errUa(err)]; }
      try { const n = await syncPogSupAccess(pogs, users); if (n) { const fresh = await store.listUnits(); pogs.splice(0, pogs.length, ...fresh.filter((u) => u.kind === "pog")); } }
      catch (err) { console.warn(err); }
    }
    body = `<div class="panel"><h2>👮 Поліцейські офіцери громад</h2>
      <p class="muted">ПОГ — окрема МВО зі своїм автомобілем, ключем і документами. У «Зведенні по області» їхні авто зараховуються до підрозділу, де ПОГ проходить службу.
        Перевести ПОГ до іншого підрозділу може лише адміністратор. Реквізити й комісія копіюються з підрозділу ключем адміністратора.</p>
      ${state.adminPriv ? "" : adminKeyForm("Щоб копіювати реквізити підрозділу до кабінету ПОГ, введіть ключ адміністратора.")}
      ${pogs.length ? `<table class="list"><thead><tr><th>ПОГ</th><th>Підрозділ</th><th>Користувач</th><th class="num">Авто</th><th>Шифрування</th><th>Керівництво ПОГ</th><th>Дії</th></tr></thead><tbody>
      ${pogs.map((u) => `<tr data-id="${u.id}"><td><b>${esc(u.name)}</b>${u.solo ? ` <span class="pill mut" title="Окремий кабінет працівника — не ПОГ; керівництво ПОГ його не бачить">окремий кабінет</span>` : ""}</td>
        <td><div class="row" style="gap:6px"><select class="js-pparent">${regular.map((x) => `<option value="${x.id}" ${x.id === u.parent_id ? "selected" : ""}>${esc(x.name)}</option>`).join("")}</select>
          <button class="btn sm js-ptransfer">Перевести</button></div></td>
        <td>${users.filter((x) => x.unit_id === u.id).map((x) => esc(x.full_name)).join("<br>") || "—"}</td><td class="num">${u.n_vehicles ?? 0}</td>
        <td>${u.crypto ? `<span class="pill ok">🔒 увімкнено</span>` : `<span class="pill mut">ключ ще не створено</span>`}</td>
        <td>${!supPub ? `<span class="muted">ключ не створено</span>` : u.supwrap && u.supwrap.kid === supPub.kid ? `<span class="pill ok">👁 бачить</span>` : `<span class="pill mut">${u.crypto ? "відкриється з ключем адміністратора" : "після ключа ПОГ"}</span>`}</td>
        <td>${u.crypto && state.adminPriv ? `<button class="btn sm js-pseed">🔄 Скопіювати реквізити з підрозділу</button> ` : ""}<button class="btn sm js-open">Відкрити →</button>
           <button class="btn sm danger js-unitdel">🗑 Видалити</button>
          ${u.crypto && state.adminPriv ? `<button class="btn sm js-rkshow">🔑 Новий ключ кабінету</button>
          <form class="js-rk row" hidden autocomplete="off" style="margin-top:8px"><input name="n1" type="password" placeholder="новий ключ (від 10 символів)" required minlength="10">
            <input name="n2" type="password" placeholder="повторіть" required minlength="10"><button class="btn sm primary">Встановити</button></form>` : ""}</td></tr>`).join("")}</tbody></table>`
        : `<p class="muted">ПОГ ще немає. Вони з'являються, коли ви підтверджуєте заявку з роллю «ПОГ».</p>`}
      <h3 style="margin-top:18px">👁 Керівництво ПОГ</h3>
      <p class="muted">Роль «керівництво ПОГ» бачить кабінети всіх ПОГ області (хто зареєструвався, автомобіль, показники, документи) — лише для перегляду.
        Кабінети ПОГ відкриваються для керівництва окремим ключем керівництва ПОГ, який створює перший користувач з цією роллю; доступ до вже наявних кабінетів
        надається автоматично, коли ви відкриваєте цю вкладку з ключем адміністратора.</p>
      ${supPub ? `<button class="btn sm danger js-supreset">Скинути ключ керівництва ПОГ</button>` : `<span class="muted">Ключ керівництва ПОГ ще не створено.</span>`}</div>`;
  } else if (tab === "summary" && !state.adminPriv) {
    body = adminKeyForm("Зведення по області формується з даних усіх підрозділів, а вони зашифровані. Введіть ключ адміністратора.");
  } else if (tab === "summary") {
    const ym = currentYm(q);
    let rowsSum = await Promise.all(units.map(async (u) => {
      if (!u.crypto) return { u, n: 0, done: 0, err: 0, t: null };
      const unit = await decUnit(u, await getUnitKey(u));
      publishCatalog(unit);
      if (unit.kind !== "pog") publishPogSeeds(unit);
      const st = await monthState(unit, ym);
      // для вивантаження в Excel (модуль хабу «Пробіг і пальне»): збережений місяць або перенесений з попереднього показник на початок
      const m = st.saved;
      const view = viewOf(unit, st);
      const exp = view.closed ? { org: view.S.org, unit: u.name, vehicles: view.rows.map((r) => r.vehicle), entries: Object.fromEntries(view.rows.map((r) => [r.vehicle.id, r.entry])) }
        : { org: unit.settings.org, unit: u.name, vehicles: st.vehicles, entries: st.entries };
      if (!m) return { u, n: unit.vehicles.filter((v) => v.active).length, done: 0, err: 0, t: null, exp };
      const rows = view.rows;
      const sts = rows.map((r) => C.statusOf(r, r.entry || {}));
      const res = { u, n: rows.length, done: sts.filter((s) => s === "ok" || s === "warn").length, err: sts.filter((s) => s === "err").length, t: C.totals(rows),
        updated: m.updated_at, exp, closed: !!view.closed };
      // режим ЦЗ: авто служб апарату (УПД, УКЗ, Керівництво…) — окремими умовними рядками за службою
      if (u.profile === "cz") {
        const svcOf = (v) => String((v && v.service) || "").trim() || "ЦЗ";
        const groups = new Map();
        rows.forEach((r, i) => { const k = svcOf(r.vehicle); if (!groups.has(k)) groups.set(k, []); groups.get(k).push([r, sts[i]]); });
        if (groups.size > 1 || !groups.has("ЦЗ")) {
          const own = groups.get("ЦЗ") || [];
          const pack = (arr) => ({ n: arr.length, done: arr.filter(([, x]) => x === "ok" || x === "warn").length, err: arr.filter(([, x]) => x === "err").length, t: C.totals(arr.map(([r]) => r)) });
          const ids = (arr) => new Set(arr.map(([r]) => r.vehicle.id));
          const expOf = (arr) => { const k = ids(arr); return exp ? { ...exp, vehicles: exp.vehicles.filter((v) => k.has(v.id)) } : exp; };
          const out = [{ ...res, ...pack(own), exp: expOf(own) }];
          for (const [k, arr] of [...groups.entries()].filter(([k]) => k !== "ЦЗ").sort((a, b) => a[0].localeCompare(b[0], "uk")))
            out.push({ u: { id: `${u.id}:${k}`, name: k, kind: "svc" }, svcOf: u.name, ...pack(arr), updated: m.updated_at, exp: expOf(arr) && { ...expOf(arr), unit: k }, closed: !!view.closed });
          return out;
        }
      }
      return res;
    }));
    rowsSum = rowsSum.flat();
    // ПОГ — у залік підрозділу, де проходять службу (і окремим списком нижче)
    const allRows = rowsSum;
    const byId = Object.fromEntries(allRows.map((r) => [r.u.id, r]));
    const pogRows = allRows.filter((r) => r.u.kind === "pog");
    for (const r of pogRows) {
      const p = byId[r.u.parent_id]; r.parentName = p ? p.u.name : (r.u.parent_name || "—");
      if (r.exp) r.exp = { ...r.exp, unit: r.parentName };          // у модулі хабу — у складі свого підрозділу
      if (!p) continue;
      p.n += r.n; p.done += r.done; p.err += r.err; p.qx = (p.qx || "") + " " + r.u.name; if (r.u.solo) p.soloN = (p.soloN || 0) + 1; else p.pogN = (p.pogN || 0) + 1;
      if (r.t) { p.t = p.t ? { ...p.t } : {}; for (const [k, v] of Object.entries(r.t)) if (typeof v === "number") p.t[k] = (p.t[k] || 0) + v; }
    }
    rowsSum = allRows.filter((r) => r.u.kind !== "pog" || !byId[r.u.parent_id]);
    state.lastSummary = { ym, rowsSum, all: allRows };
    const sum = (k) => rowsSum.reduce((a, r) => a + (r.t ? r.t[k] : 0), 0);
    body = `<div class="panel"><div class="row" style="margin-bottom:12px">${monthPicker(ym, "#/admin/summary")}<button class="btn sm js-sumdoc">📥 Зведення у Word</button>
        <button class="btn sm sky js-fleetxl" data-kind="end" title="Показники на початок і на кінець місяця — для модуля «Пробіг і пальне автопарку» в хабі">📊 Excel для модуля пробігу · на ${dmy(firstOf(nextYm(ym)))}</button>
        <button class="btn sm js-fleetxl" data-kind="start" title="Лише показники на початок місяця — коли файлу за попередній місяць ще немає">Зріз на початок · ${dmy(firstOf(ym))}</button>
        ${pogRows.length ? `<button class="btn sm js-pogdoc" title="ПОГ і окремі кабінети — окремим файлом Word: хто, у якому підрозділі, заповнення, видано, витрачено, залишок">👮 ПОГ у Word</button>
        <button class="btn sm sky js-fleetxl" data-kind="end" data-pog="1" title="Лише авто ПОГ і окремих кабінетів — окремим файлом Excel для модуля «Пробіг і пальне автопарку»">👮 ПОГ в Excel · на ${dmy(firstOf(nextYm(ym)))}</button>` : ""}</div>
      <h2>Зведення по області за ${C.monthTitle(ym)}</h2>
      <p class="muted">Повністю заповнили: <b>${rowsSum.filter((r) => r.n && r.done === r.n).length}</b> з ${rowsSum.length} підрозділів${pogRows.length ? ` · ПОГ: <b>${pogRows.filter((r) => !r.u.solo).length}</b>${pogRows.some((r) => r.u.solo) ? `, окремих кабінетів: <b>${pogRows.filter((r) => r.u.solo).length}</b>` : ""} (їхні авто враховано у своїх підрозділах)` : ""} ·
        видано <b>${C.fmtC(sum("issuedC"))} л</b> · витрачено <b>${C.fmtC(sum("consC"))} л</b> · залишок у баках <b>${C.fmtC(sum("endC"))} л</b></p>
      <div class="row" style="margin:6px 0 10px;gap:8px;align-items:center"><input type="search" class="js-sumq" placeholder="🔍 Пошук підрозділу (або прізвища ПОГ)…" autocomplete="off" style="max-width:360px">
        <select class="js-sumf" style="max-width:230px"><option value="">усі</option><option value="none">не почали (0 з …)</option><option value="part">заповнили частково</option><option value="notfull">не заповнили повністю</option><option value="full">заповнили повністю</option><option value="err">з помилками</option></select>
        <span class="muted js-sumn"></span></div>
      <table class="list js-sumtbl"><thead><tr><th>Підрозділ</th><th>Заповнено</th><th class="num">Пробіг, км</th><th class="num">Видано, л</th><th class="num">Витрачено, л</th><th class="num">Залишок, л</th><th>Оновлено</th></tr></thead><tbody>
      ${rowsSum.map((r) => `<tr data-q="${esc((r.u.name + " " + (r.svcOf || "") + (r.qx || "")).toLowerCase())}" data-st="${!r.n ? "empty" : r.done === r.n ? "full" : r.done ? "part" : "none"}${r.err ? " err" : ""}"><td>${esc(r.u.name)}${r.svcOf ? ` <span class="muted" title="Умовний підрозділ: авто служби, які веде ${esc(r.svcOf)}">· веде ${esc(r.svcOf)}</span>` : ""}${r.pogN ? ` <span class="muted" title="Авто ПОГ зараховано до підрозділу">· у т.ч. ПОГ: ${r.pogN}</span>` : ""}${r.soloN ? ` <span class="muted" title="Авто з окремих кабінетів працівників зараховано до підрозділу">· у т.ч. окремі кабінети: ${r.soloN}</span>` : ""}</td><td>${r.n === 0 ? `<span class="pill mut">немає авто</span>` : r.done === r.n ? `<span class="pill ok">${r.done}/${r.n}</span>`
        : r.done ? `<span class="pill warn">${r.done}/${r.n}</span>` : `<span class="pill err">0/${r.n}</span>`}${r.err ? ` <span class="pill err">помилок: ${r.err}</span>` : ""}</td>
        <td class="num">${r.t ? C.fmtKm(r.t.km) : "0"}</td><td class="num">${r.t ? C.fmtC(r.t.issuedC) : "0"}</td><td class="num">${r.t ? C.fmtC(r.t.consC) : "0"}</td>
        <td class="num">${r.t ? C.fmtC(r.t.endC) : "0"}</td><td class="muted">${esc(r.updated || "—")}${r.closed ? " · 🔒" : ""}</td></tr>`).join("")}</tbody></table>
      ${pogRows.some((r) => !r.u.solo) ? `<h2 style="margin-top:18px">👮 ПОГ області</h2><p class="muted">Уже враховані в рядках своїх підрозділів вище.</p>
      <table class="list"><thead><tr><th>ПОГ</th><th>Підрозділ</th><th>Заповнено</th><th class="num">Пробіг, км</th><th class="num">Видано, л</th><th class="num">Витрачено, л</th><th class="num">Залишок, л</th><th>Оновлено</th></tr></thead><tbody>
      ${pogRows.filter((r) => !r.u.solo).map((r) => `<tr><td>${esc(r.u.name)}</td><td>${esc(r.parentName)}</td><td>${r.n === 0 ? `<span class="pill mut">немає авто</span>` : r.done === r.n ? `<span class="pill ok">${r.done}/${r.n}</span>` : `<span class="pill err">${r.done}/${r.n}</span>`}</td>
        <td class="num">${r.t ? C.fmtKm(r.t.km) : "0"}</td><td class="num">${r.t ? C.fmtC(r.t.issuedC) : "0"}</td><td class="num">${r.t ? C.fmtC(r.t.consC) : "0"}</td>
        <td class="num">${r.t ? C.fmtC(r.t.endC) : "0"}</td><td class="muted">${esc(r.updated || "—")}${r.closed ? " · 🔒" : ""}</td></tr>`).join("")}</tbody></table>` : ""}</div>`;
  } else if (tab === "audit") {
    const audit = await store.listAudit(200);
    body = `<div class="panel"><h2>Журнал дій (останні 200)</h2><table class="list"><thead><tr><th>Час</th><th>Користувач</th><th>Підрозділ</th><th>Дія</th><th>Деталі</th></tr></thead><tbody>
      ${audit.map((a) => `<tr><td class="muted">${esc(a.ts)}</td><td>${esc(a.email || "")}</td><td>${esc(a.unit_id ? unitName(a.unit_id) : "—")}</td><td>${esc(a.action)}</td><td class="muted">${esc(a.details)}</td></tr>`).join("")}</tbody></table></div>`;
  }
  shell(tabs + body);
  bindMonthPicker();
  bindAdminKeyForm();
  const act = async (fn, okMsg) => { busy(true); try { await fn(); if (okMsg) flash("ok", okMsg); } catch (err) { flash("err", store.errUa(err)); } finally { busy(false); render(); } };

  $app.querySelectorAll(".js-unitsel, .js-pparent").forEach(searchSelect);
  $app.querySelectorAll(".js-water").forEach((c) => c.addEventListener("change", () => {
    const id = c.closest("[data-id]").dataset.id;
    act(async () => { await store.updateUnit(id, { water: c.checked }); store.log("unit_profile", `${unitName(id)}: водний транспорт ${c.checked ? "увімкнено" : "вимкнено"}`); },
      c.checked ? "Водний транспорт увімкнено." : "Водний транспорт вимкнено.");
  }));
  $app.querySelectorAll(".js-azsf").forEach((c) => c.addEventListener("change", () => {
    const id = c.closest("[data-id]").dataset.id;
    act(async () => { await store.updateUnit(id, { azs_first: c.checked }); store.log("unit_profile", `${unitName(id)}: спершу АЗС і з/ф ${c.checked ? "увімкнено" : "вимкнено"}`); },
      c.checked ? "Списання спершу з АЗС і з/ф увімкнено." : "Вимкнено: звичайний порядок списання.");
  }));
  $app.querySelectorAll(".js-cz").forEach((c) => c.addEventListener("change", () => {
    const id = c.closest("[data-id]").dataset.id;
    act(async () => { await store.updateUnit(id, { profile: c.checked ? "cz" : "" }); store.log("unit_profile", `${unitName(id)}: ${c.checked ? "режим ЦЗ" : "звичайний"}`); },
      c.checked ? "Увімкнено режим ЦЗ." : "Режим ЦЗ вимкнено.");
  }));
  const uf = $app.querySelector(".js-ufind");
  if (uf) uf.addEventListener("input", () => {
    const nm = (t) => String(t).toLowerCase().replace(/['’`ʼ]/g, "");
    const w = nm(uf.value).trim().split(/\s+/).filter(Boolean); let n = 0;
    const rows = [...$app.querySelectorAll("table.list tbody tr[data-id]")].filter((tr) => tr.querySelector(".js-uname"));
    for (const tr of rows) { const ok = w.every((x) => nm(tr.querySelector(".js-uname").value).includes(x)); tr.hidden = !ok; if (ok) n++; }
    $app.querySelector(".js-ufound").textContent = w.length ? `знайдено: ${n} з ${rows.length}` : "";
  });
  $app.querySelectorAll(".js-unitsel").forEach((s) => s.addEventListener("change", () => {
    const nn = s.closest("[data-uid]").querySelector(".js-newname"); if (nn) nn.style.display = s.value === "new" ? "" : "none";
  }));
  $app.querySelectorAll(".js-approve").forEach((b) => b.addEventListener("click", () => act(async () => {
    const box = b.closest("[data-uid]"); const uid = box.dataset.uid; const u = users.find((x) => x.uid === uid);
    let unitId = box.querySelector(".js-unitsel").value;
    const role = box.querySelector(".js-role").value;
    if (role === "dispatcher" || role === "pogsup" || role === "distsup") {
      // диспетчер / керівництво ПОГ не належать підрозділу і не бачать його даних
      await store.updateUser(uid, { status: "active", unit_id: "", role });
      store.log("approve", `${u.full_name} → ${ROLE_UA[role]}`); return;
    }
    // повторна реєстрація ПОГ / працівника з окремим кабінетом — прив'язати до наявного кабінету (з його авто й даними)
    const cab = units.find((x) => x.id === unitId && x.kind === "pog");
    if (cab) {
      await store.updateUser(uid, { status: "active", unit_id: cab.id, role: "user", ...(cab.solo ? {} : { pog: true }) });
      store.log("approve", `${u.full_name} → наявний кабінет «${cab.name}»`, cab.id); return;
    }
    if (role === "pog") {
      // ПОГ: окремий кабінет (свій ключ, своє авто) у складі підрозділу; реквізити й комісія — копія з підрозділу
      const parent = regular.find((x) => x.id === unitId);
      if (!parent) throw new Error("Для ПОГ оберіть наявний підрозділ, де він проходить службу.");
      if (!state.adminPriv) throw new Error("Введіть ключ адміністратора вгорі — потрібен, щоб скопіювати реквізити підрозділу.");
      const ps = await parentSettings(parent);
      const id = await store.createUnit(`ПОГ ${C.shortName(u.full_name)}`, { ...C.DEFAULT_SETTINGS, ...C.pickSeed(ps), compiler: C.shortName(u.full_name) },
        { kind: "pog", parent_id: parent.id, parent_name: parent.name });
      await store.updateUser(uid, { status: "active", unit_id: id, role: "user", pog: true });
      store.log("approve", `${u.full_name} → ПОГ (${parent.name})`, id); return;
    }
    if (unitId === "new") {
      const name = box.querySelector(".js-newname input").value.trim(); if (!name) throw new Error("Вкажіть назву нового підрозділу.");
      const ex = units.find((x) => x.name.toLowerCase() === name.toLowerCase());
      unitId = ex ? ex.id : await store.createUnit(name, { ...C.DEFAULT_SETTINGS, dept: name, unit: name, act_owner: name, compiler: C.shortName(u.full_name) });
    }
    await store.updateUser(uid, { status: "active", unit_id: unitId, role });
    store.log("approve", `${u.full_name} → ${unitName(unitId) === "—" ? "новий підрозділ" : unitName(unitId)}`, unitId);
  }, "Заявку підтверджено.")));
  $app.querySelectorAll(".js-reject").forEach((b) => b.addEventListener("click", () => {
    if (!confirm("Відхилити заявку?")) return;
    act(() => store.updateUser(b.closest("[data-uid]").dataset.uid, { status: "rejected" }), "Заявку відхилено.");
  }));
  $app.querySelectorAll(".js-udel").forEach((b) => b.addEventListener("click", () => {
    if (!confirm("Видалити користувача (заявку) остаточно? Дані підрозділу залишаться.")) return;
    const uid = b.closest("[data-uid]").dataset.uid; const u = users.find((x) => x.uid === uid);
    act(async () => { await store.deleteUser(uid); store.log("user_delete", `${u.full_name} (${u.email})`); }, "Користувача видалено.");
  }));
  $app.querySelectorAll(".js-usave").forEach((b) => b.addEventListener("click", () => {
    const tr = b.closest("[data-uid]"); const uid = tr.dataset.uid; const role = tr.querySelector(".js-role").value;
    if (uid === state.authUser.uid && role !== "admin") { flash("err", "Не можна зняти роль адміністратора із себе."); return render(); }
    // «диспетчер + кабінет підрозділу» — роль диспетчера і доступ до кабінету вибраного підрозділу
    // з кабінету ПОГ / окремого — у звичайний підрозділ: знімаємо позначку ПОГ; порожній кабінет можна одразу видалити
    const fromPog = b.dataset.frompog;
    const upd = role === "dispunit" ? { unit_id: tr.querySelector(".js-unitsel").value, role: "dispatcher" }
      : { unit_id: role === "dispatcher" || role === "pogsup" || role === "distsup" ? "" : tr.querySelector(".js-unitsel").value, role };
    if (fromPog) upd.pog = false;
    act(async () => {
      await store.updateUser(uid, upd);
      if (fromPog) {
        const cab = units.find((x) => x.id === fromPog);
        store.log("user_role", `${tr.querySelector("b")?.textContent || uid}: з кабінету «${cab ? cab.name : fromPog}» → ${unitName(upd.unit_id) || "без підрозділу"} (${ROLE_UA[upd.role] || upd.role})`);
        const others = (await store.listUsers()).some((x) => x.uid !== uid && x.unit_id === fromPog);
        if (cab && !others && confirm(`Кабінет «${cab.name}» тепер нікому не належить. Видалити його разом з даними (авто, місяці)? Це не можна скасувати.`)) {
          await store.deleteUnit(fromPog); store.log("unit_delete", cab.name);
        }
      }
    }, role === "dispunit" ? "Користувача оновлено: диспетчер + кабінет підрозділу." : "Користувача оновлено.");
  }));
  // пошук і фільтри користувачів (запам'ятовуються на час вкладки)
  const uq = $app.querySelector(".js-uq");
  if (uq) {
    const ctl = { q: uq, role: $app.querySelector(".js-urole"), unit: $app.querySelector(".js-uunit"), st: $app.querySelector(".js-ust") };
    let saved = {}; try { saved = JSON.parse(sessionStorage.getItem("ufilter") || "{}"); } catch { /* */ }
    for (const k in ctl) ctl[k].value = saved[k] || "";
    searchSelect(ctl.unit);
    const apply = () => {
      const t = ctl.q.value.trim().toLowerCase(); let n = 0, all = 0;
      $app.querySelectorAll("tr[data-uid]").forEach((tr) => {
        all++;
        const ok = (!t || tr.dataset.s.includes(t)) && (!ctl.role.value || (ctl.role.value === "pog" ? tr.dataset.pog === "1" : tr.dataset.role === ctl.role.value))
          && (!ctl.unit.value || tr.dataset.unit === ctl.unit.value) && (!ctl.st.value || tr.dataset.st === ctl.st.value);
        tr.style.display = ok ? "" : "none"; if (ok) n++;
      });
      $app.querySelector(".js-ucount").textContent = n === all ? `усього: ${all}` : `знайдено: ${n} з ${all}`;
      try { sessionStorage.setItem("ufilter", JSON.stringify(Object.fromEntries(Object.entries(ctl).map(([k, el]) => [k, el.value])))); } catch { /* */ }
    };
    Object.values(ctl).forEach((el) => el.addEventListener(el === ctl.q ? "input" : "change", apply)); apply();
  }
  $app.querySelector(".js-dsetshow")?.addEventListener("click", () => { const f = $app.querySelector(".js-dset"); f.hidden = !f.hidden; if (!f.hidden) f.n1.focus(); });
  $app.querySelector(".js-dset")?.addEventListener("submit", (e) => {
    e.preventDefault(); const f = e.target;
    const k1 = f.n1.value.replace(/\u00a0/g, " ").trim(), k2 = f.n2.value.replace(/\u00a0/g, " ").trim();
    if (k1 !== k2) { flash("err", "Ключі не збігаються."); return render(); }
    const prob = X.passProblem(k1, "Ключ диспетчера"); if (prob) { flash("err", prob); return render(); }
    if (!confirm("Встановити новий ключ диспетчера? Старий ключ перестане діяти для всіх диспетчерів.")) return;
    act(async () => {
      const keys = await X.newDispKeys(k1);
      if (await store.getDispPub().catch(() => null)) await store.resetDispKeys();
      await store.createDispKeys(keys); state.dispPub = undefined; store.log("disp_key_set", "адміністратор");
    }, "Новий ключ диспетчера встановлено. Передайте його диспетчерам особисто; для оновлення довідників відкрийте «Зведення по області».");
  });
  $app.querySelector(".js-dispreset")?.addEventListener("click", () => {
    if (!confirm("Скинути ключ диспетчера? Диспетчер створить новий, а довідники авто оновляться, коли підрозділи відкриють портал (або ви відкриєте «Зведення по області»).")) return;
    act(async () => { await store.resetDispKeys(); state.dispPub = undefined; store.log("disp_key_reset", ""); }, "Ключ диспетчера скинуто.");
  });
  $app.querySelectorAll(".js-usolo").forEach((b) => b.addEventListener("click", () => {
    const uid = b.closest("[data-uid]").dataset.uid, u = users.find((x) => x.uid === uid);
    const parent = regular.find((x) => x.id === u.unit_id);
    if (!parent) { flash("err", "Користувач не прив'язаний до підрозділу."); return render(); }
    if (!state.adminPriv) { flash("err", "Введіть ключ адміністратора (вкладка «Зведення по області» або «ПОГ») — потрібен, щоб скопіювати реквізити підрозділу."); return render(); }
    if (!confirm(`Створити для ${u.full_name} окремий кабінет у складі «${parent.name}»?\n\n• свій ключ (створить сам під час наступного входу), своє авто, свої «Додаток 6» та акт;\n• інших авто підрозділу він більше не бачитиме;\n• реквізити й комісія скопіюються з підрозділу;\n• у «Зведенні по області» його авто рахуються в «${parent.name}».`)) return;
    act(async () => {
      const ps = await parentSettings(parent);
      const id = await store.createUnit(C.shortName(u.full_name), { ...C.DEFAULT_SETTINGS, ...C.pickSeed(ps), compiler: C.shortName(u.full_name) },
        { kind: "pog", solo: true, parent_id: parent.id, parent_name: parent.name });
      await store.updateUser(uid, { unit_id: id, role: "user" });
      store.log("unit_solo", `${u.full_name} → окремий кабінет (${parent.name})`, id);
    }, `Окремий кабінет для ${u.full_name} створено. Під час наступного входу він створить свій ключ і додасть авто.`);
  }));
  $app.querySelectorAll(".js-ublock").forEach((b) => b.addEventListener("click", () => { if (confirm("Заблокувати користувача?")) act(() => store.updateUser(b.closest("[data-uid]").dataset.uid, { status: "blocked" }), "Заблоковано."); }));
  $app.querySelectorAll(".js-uunblock").forEach((b) => b.addEventListener("click", () => act(() => store.updateUser(b.closest("[data-uid]").dataset.uid, { status: "active" }), "Розблоковано.")));
  $app.querySelectorAll(".js-ureset").forEach((b) => b.addEventListener("click", () => {
    const u = users.find((x) => x.uid === b.closest("[data-uid]").dataset.uid);
    act(() => store.resetPassword(u.email), `Лист для встановлення нового пароля надіслано на ${u.email}.`);
  }));
  $app.querySelector(".js-ucreate")?.addEventListener("click", () => {
    const name = $app.querySelector(".js-newunit").value.trim(); if (!name) return;
    if (units.some((u) => u.name.toLowerCase() === name.toLowerCase())) { flash("err", "Така назва вже існує."); return render(); }
    act(() => store.createUnit(name, { ...C.DEFAULT_SETTINGS, dept: name, unit: name, act_owner: name }), `Підрозділ «${name}» створено.`);
  });
  $app.querySelectorAll(".js-urename").forEach((b) => b.addEventListener("click", () => {
    const tr = b.closest("[data-id]"); act(() => store.updateUnit(tr.dataset.id, { name: tr.querySelector(".js-uname").value.trim() }), "Назву змінено.");
  }));
  $app.querySelectorAll(".js-rkshow").forEach((b) => b.addEventListener("click", () => { const f = b.parentElement.querySelector(".js-rk"); f.hidden = !f.hidden; }));
  $app.querySelectorAll(".js-rk").forEach((f) => f.addEventListener("submit", (e) => {
    e.preventDefault();
    f.n1.value = f.n1.value.replace(/\u00a0/g, " ").trim(); f.n2.value = f.n2.value.replace(/\u00a0/g, " ").trim();   // без пробілів на краях
    if (f.n1.value !== f.n2.value) { flash("err", "Ключі не збігаються."); return render(); }
    const kp = X.passProblem(f.n1.value, "Ключ підрозділу"); if (kp) { flash("err", kp); return render(); }
    const id = f.closest("[data-id]").dataset.id;
    act(async () => {
      const u = await store.getUnit(id);
      const dk = await X.unwrapByAdmin(u.crypto.admin, state.adminPriv, true);
      await store.setUnitPass(id, await X.wrapWithPass(dk, f.n1.value, X.aadPass(id)));
      store.log("unit_key_reset", unitName(id), id);
    }, `Новий ключ підрозділу «${unitName(id)}» встановлено. Передайте його підрозділу особисто.`);
  }));
  $app.querySelector(".js-dsreset")?.addEventListener("click", () => {
    if (!confirm("Скинути ключ керівництва Полтавського району? Керівництво створить новий; доступ відновиться, коли ви відкриєте вкладку «Підрозділи» з ключем адміністратора.")) return;
    act(async () => { await store.resetDistSupKeys(); store.log("distsup_key_reset", ""); }, "Ключ керівництва району скинуто.");
  });
  $app.querySelector(".js-supreset")?.addEventListener("click", () => {
    if (!confirm("Скинути ключ керівництва ПОГ? Керівництво створить новий; доступ до кабінетів ПОГ відновиться, коли ви відкриєте цю вкладку з ключем адміністратора.")) return;
    act(async () => { await store.resetPogSupKeys(); store.log("pogsup_key_reset", ""); }, "Ключ керівництва ПОГ скинуто.");
  });
  $app.querySelectorAll(".js-ptransfer").forEach((b) => b.addEventListener("click", () => {
    const tr = b.closest("[data-id]"); const id = tr.dataset.id; const pid = tr.querySelector(".js-pparent").value; const parent = regular.find((x) => x.id === pid);
    if (!parent || pid === pogs.find((x) => x.id === id)?.parent_id) return;
    if (!confirm(`Перевести ${unitName(id)} до підрозділу «${parent.name}»? Реквізити й комісію після цього варто скопіювати з нового підрозділу.`)) return;
    act(async () => { await store.updateUnit(id, { parent_id: pid, parent_name: parent.name }); store.log("pog_transfer", parent.name, id); }, `ПОГ переведено до «${parent.name}».`);
  }));
  $app.querySelectorAll(".js-pseed").forEach((b) => b.addEventListener("click", () => {
    const id = b.closest("[data-id]").dataset.id; const pu = pogs.find((x) => x.id === id); const parent = regular.find((x) => x.id === pu.parent_id);
    if (!parent) { flash("err", "Підрозділ ПОГ не знайдено — спершу переведіть ПОГ до наявного підрозділу."); return render(); }
    act(async () => {
      const unit = await decUnit(await store.getUnit(id), await getUnitKey(pu));
      const ps = await parentSettings(parent);
      await writeUnit(unit, { ...unit.settings, ...C.pickSeed(ps) }, unit.vehicles);
      await store.updateUnit(id, { seed_req: false });
      store.log("pog_seed", parent.name, id);
    }, "Реквізити й комісію скопійовано з підрозділу.");
  }));
  $app.querySelectorAll(".js-open").forEach((b) => b.addEventListener("click", () => {
    state.unitId = b.closest("[data-id]").dataset.id; sessionStorage.setItem("unitCtx", state.unitId); go("#/entry");
  }));
  $app.querySelectorAll(".js-unitdel").forEach((b) => b.addEventListener("click", () => {
    const id = b.closest("[data-id]").dataset.id, name = unitName(id);
    const ppl = users.filter((x) => x.unit_id === id), kids = pogs.filter((x) => x.parent_id === id);
    const extra = [ppl.length ? `• користувачів, прив'язаних до підрозділу: ${ppl.length} (${ppl.map((x) => x.full_name || x.email).join(", ")}) — їх буде відв'язано, доступ до даних вони втратять` : "",
      kids.length ? `• ПОГ цього підрозділу: ${kids.length} — їхні кабінети НЕ видаляються (за потреби видаліть або переведіть окремо)` : ""].filter(Boolean).join("\n");
    if (!confirm(`Видалити підрозділ «${name}» повністю — разом з ключем, автопарком і всіма місяцями? Це незворотно.${extra ? "\n\n" + extra : ""}`)) return;
    const typed = prompt(`Для підтвердження введіть назву підрозділу:\n${name}`);
    if (typed === null) return;
    if (typed.trim().toLowerCase() !== String(name).trim().toLowerCase()) { flash("err", "Назву введено неправильно — підрозділ не видалено."); return render(); }
    act(async () => {
      for (const x of ppl) await store.updateUser(x.uid, { unit_id: "" });
      await store.deleteUnit(id); store.log("unit_delete", `${name}${ppl.length ? ` (відв'язано користувачів: ${ppl.length})` : ""}`);
      if (state.me.unit_id === id) state.me.unit_id = "";
      if (state.unitId === id) { state.unitId = (state.units.find((x) => x.id !== id && x.kind !== "pog") || {}).id || null; sessionStorage.setItem("unitCtx", state.unitId || ""); }
    }, `Підрозділ «${name}» видалено.`);
  }));
  $app.querySelectorAll(".js-fleetxl").forEach((b) => b.addEventListener("click", () => {
    const { ym, all } = state.lastSummary;
    const pog = b.dataset.pog === "1";
    const src = pog ? all.filter((r) => r.u.kind === "pog") : all;
    // окремий файл ПОГ: у графі підрозділу — «Підрозділ · ПОГ Прізвище», щоб було видно, чий це автомобіль
    const items = src.filter((r) => r.exp).map((r) => (pog ? { ...r.exp, unit: `${r.parentName || "—"} · ${r.u.solo ? "" : "ПОГ "}${r.u.name}` } : r.exp));
    const skipped = src.filter((r) => !r.exp).map((r) => r.u.name);
    const { rows, date, stats } = buildFleetRows(items, ym, b.dataset.kind);
    downloadBytes(buildXlsx(rows, { sheet: pog ? "ПОГ" : "Портал_МВО", headerRows: 2, widths: FLEET_WIDTHS }), `${pog ? "Пробіг_ПОГ" : "Пробіг_МВО"}_на_${dmy(date)}.xlsx`,
      "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet");
    store.log("fleet_xlsx", `${pog ? "pog " : ""}${b.dataset.kind} ${ym}: ${stats.cars} авто`);
    if (skipped.length) { flash("info", `У файл не потрапили підрозділи без ключа шифрування: ${skipped.join(", ")}.`); render(); }
  }));
  const sumTbl = $app.querySelector(".js-sumtbl");
  if (sumTbl) {
    const q = $app.querySelector(".js-sumq"), f = $app.querySelector(".js-sumf"), cnt = $app.querySelector(".js-sumn");
    const rows = [...sumTbl.querySelectorAll("tbody tr")];
    const norm = (t) => String(t).toLowerCase().replace(/['’`ʼ]/g, "").replace(/\s+/g, " ");
    const apply = () => {
      const w = norm(q.value).trim().split(" ").filter(Boolean), fv = f.value; let n = 0;
      for (const tr of rows) {
        const st = tr.dataset.st.split(" ");
        const okF = !fv || (fv === "notfull" ? st[0] === "part" || st[0] === "none" : st.includes(fv));
        const ok = okF && w.every((x) => norm(tr.dataset.q).includes(x));
        tr.hidden = !ok; if (ok) n++;
      }
      cnt.textContent = w.length || fv ? `показано ${n} з ${rows.length}` : "";
    };
    q.addEventListener("input", apply); f.addEventListener("change", apply);
  }
  $app.querySelector(".js-sumdoc")?.addEventListener("click", async () => {
    const D = window.docx; const { ym, rowsSum } = state.lastSummary;
    const cellP = (t, bold = false) => new D.TableCell({ children: [new D.Paragraph({ children: [new D.TextRun({ text: String(t), bold, font: "Times New Roman", size: 22 })] })] });
    const rowsDoc = [new D.TableRow({ tableHeader: true, children: ["№", "Підрозділ", "Авто", "Заповнено", "Видано, л", "Витрачено, л", "Залишок, л"].map((h) => cellP(h, true)) }),
      ...rowsSum.map((r, i) => new D.TableRow({ children: [i + 1, r.u.name, r.n, `${r.done}/${r.n}`, r.t ? C.fmtC(r.t.issuedC) : "0", r.t ? C.fmtC(r.t.consC) : "0", r.t ? C.fmtC(r.t.endC) : "0"].map((x) => cellP(x)) }))];
    const doc = new D.Document({ sections: [{ children: [
      new D.Paragraph({ children: [new D.TextRun({ text: `Зведення про видане та витрачене пальне по підрозділах за ${C.monthTitle(ym)}`, bold: true, font: "Times New Roman", size: 26 })], spacing: { after: 200 } }),
      new D.Table({ rows: rowsDoc, width: { size: 100, type: D.WidthType.PERCENTAGE } })] }] });
    await download(doc, `Зведення_пального_${ym}.docx`);
  });
  $app.querySelector(".js-pogdoc")?.addEventListener("click", async () => {
    const D = window.docx; const { ym, all } = state.lastSummary;
    const pogs = all.filter((r) => r.u.kind === "pog")
      .sort((a, b) => String(a.parentName || "").localeCompare(String(b.parentName || ""), "uk") || String(a.u.name).localeCompare(String(b.u.name), "uk"));
    const cellP = (t, bold = false) => new D.TableCell({ children: [new D.Paragraph({ children: [new D.TextRun({ text: String(t), bold, font: "Times New Roman", size: 22 })] })] });
    const tot = (k) => pogs.reduce((a, r) => a + (r.t ? r.t[k] : 0), 0);
    const rowsDoc = [new D.TableRow({ tableHeader: true, children: ["№", "ПОГ / кабінет", "Підрозділ", "Авто", "Заповнено", "Видано, л", "Витрачено, л", "Залишок, л"].map((h) => cellP(h, true)) }),
      ...pogs.map((r, i) => new D.TableRow({ children: [i + 1, (r.u.solo ? "" : "ПОГ ") + r.u.name, r.parentName || "—", r.n, `${r.done}/${r.n}`,
        r.t ? C.fmtC(r.t.issuedC) : "0", r.t ? C.fmtC(r.t.consC) : "0", r.t ? C.fmtC(r.t.endC) : "0"].map((x) => cellP(x)) })),
      new D.TableRow({ children: ["", "Разом", "", pogs.reduce((a, r) => a + r.n, 0), `${pogs.reduce((a, r) => a + r.done, 0)}/${pogs.reduce((a, r) => a + r.n, 0)}`,
        C.fmtC(tot("issuedC")), C.fmtC(tot("consC")), C.fmtC(tot("endC"))].map((x) => cellP(x, true)) })];
    const doc = new D.Document({ sections: [{ children: [
      new D.Paragraph({ children: [new D.TextRun({ text: `Зведення про видане та витрачене пальне ПОГ за ${C.monthTitle(ym)}`, bold: true, font: "Times New Roman", size: 26 })], spacing: { after: 200 } }),
      new D.Table({ rows: rowsDoc, width: { size: 100, type: D.WidthType.PERCENTAGE } })] }] });
    await download(doc, `Зведення_ПОГ_${ym}.docx`);
  });
}

// ============================================================ присутність на сайті й лічильник користувачів
const BEAT_MS = 10 * 60 * 1000, ONLINE_MS = 12 * 60 * 1000;   // рідше — менше записів у безкоштовній квоті Firestore
let beatTimer = null, statsTimer = null, lastBeat = 0;
function beat() { if (document.visibilityState !== "visible") return; lastBeat = Date.now(); store.heartbeat(); }
function onVisible() { if (document.visibilityState === "visible" && Date.now() - lastBeat > BEAT_MS) { beat(); if (isAdmin()) refreshStats(); } }
function startPresence() {
  stopPresence(); beat();
  beatTimer = setInterval(beat, BEAT_MS);
  document.addEventListener("visibilitychange", onVisible);
  if (state.me && state.me.role === "admin") statsTimer = setInterval(() => { if (document.visibilityState === "visible") refreshStats(); }, BEAT_MS);
}
function stopPresence() { clearInterval(beatTimer); clearInterval(statsTimer); beatTimer = statsTimer = null; document.removeEventListener("visibilitychange", onVisible); }
function setUserStats(users) {
  const now = Date.now();
  const active = users.filter((u) => u.status === "active");
  const online = active.filter((u) => now - store.seenMs(u.last_seen) < ONLINE_MS || u.uid === state.authUser?.uid);
  state.pendingCount = users.filter((u) => u.status === "pending").length;
  state.userStats = { active: active.length, pending: state.pendingCount, online: online.map((u) => ({ name: u.full_name || u.email, unit: u.unit_id })) };
}
// лічильник у шапці адміністратора: не весь список користувачів, а лише онлайн + кількості (дешево для квоти Firestore)
async function refreshStats() {
  try {
    if (!store.userStatsLite) { setUserStats(await store.listUsers()); }
    else {
      const x = await store.userStatsLite(ONLINE_MS);
      state.pendingCount = x.pending;
      state.userStats = { active: x.active, pending: x.pending, online: x.online.filter((u) => u.status === "active").map((u) => ({ name: u.full_name || u.email, unit: u.unit_id })) };
    }
  } catch { return; }
  const el = document.querySelector(".who-stats"); if (el) el.innerHTML = statsHtml();
}
function statsHtml() {
  const s = state.userStats; if (!s) return "";
  const uname = (id) => state.units.find((u) => u.id === id)?.name || "";
  const list = s.online.map((o) => `<li><b>${esc(o.name)}</b>${uname(o.unit) ? `<span>${esc(uname(o.unit))}</span>` : ""}</li>`).join("");
  const ppl = `<svg viewBox="0 0 24 24" width="17" height="17" fill="currentColor"><circle cx="12" cy="8" r="3.4"/><circle cx="5.5" cy="9.5" r="2.6"/><circle cx="18.5" cy="9.5" r="2.6"/><path d="M5.5 20c0-3.6 2.9-6 6.5-6s6.5 2.4 6.5 6z"/><path d="M0.5 19c0-2.6 1.8-4.4 4.4-4.6-.9 1.3-1.4 2.9-1.4 4.6zM23.5 19c0-2.6-1.8-4.4-4.4-4.6.9 1.3 1.4 2.9 1.4 4.6z"/></svg>`;
  return `<span class="ppl" title="Активних користувачів">${ppl}<b>${s.active}</b></span>${s.pending ? `<span class="dot">•</span><a href="#/admin/requests">заявок: ${s.pending}</a>` : ""}
    <span class="dot">•</span><span class="on"><i></i>${s.online.length} онлайн</span><div class="pop"><div class="ph">Зараз на сайті</div><ul>${list}</ul></div>`;
}

// ============================================================ маршрутизатор
async function render() {
  const { path, q } = route();
  if (!store) return pageNotConfigured();
  if (state.setupDone === null) state.setupDone = await store.setupDone().catch(() => true);
  if (!state.authUser) {
    if (!state.setupDone) return pageSetup();
    if (path === "register") return pageRegister();
    if (path === "forgot") return pageForgot();
    return pageLogin();
  }
  if (!state.me) return state.setupDone ? pageNoProfile() : pageSetup();
  if (state.me.status === "pending") return pagePending();
  if (state.me.status !== "active") return pageBlocked();
  if (store.mfaRequired && !(state.mfa && state.mfa.session)) return pageMfaSetup();
  if (isAdmin() && state.adminKeyReady === "rules") return pageRulesOld();
  if (isAdmin() && state.adminKeyReady === false) return pageAdminKeyCreate();
  busy(true);
  try {
    const [p1, p2] = path.split("/");
    if (dispUnit() && p1 !== "password") state.dmode = p1 === "disp" ? "disp" : "unit";
    if (p1 === "password") return pagePassword();
    if (isDisp() || (isAdmin() && p1 === "disp")) return await pageDisp(q);
    if (isPogSup()) return await pagePogSup(q);
    if (p1 === "report") return await pageReport(q);
    if (p1 === "stock") return await pageStock(q);
    if (p1 === "fleet") return await pageFleet(q);
    if (p1 === "archive") return await pageArchive(q);
    if (p1 === "admin") return await pageAdmin(p2, q);
    return await pageEntry(q);
  } catch (err) {
    if (err && err.code === "need-key") return pageUnitKey(err.mode, err.unit);
    console.error(err);
    shell(`<div class="panel"><h2>Помилка</h2><p>${esc(store.errUa(err))}</p><button class="btn" onclick="location.reload()">Оновити сторінку</button></div>`);
  } finally { busy(false); }
}

async function onAuthChanged(user) {
  if (state.registering) return;
  state.authUser = user; state.me = null; state.mfa = null;
  if (!user) { forgetSessionKeys(); stopPresence(); }
  if (user) {
    try { state.me = await store.getMe(); } catch (err) { state.me = null; }
    try { state.mfa = await store.mfaState(); } catch (err) { state.mfa = null; }
    if (state.me && state.me.status === "active" && (!store.mfaRequired || (state.mfa && state.mfa.session))) {
      store.touchLogin(); startPresence();
      if (state.me.role === "admin") {
        state.adminKeyReady = await store.hasAdminKey().catch((e) => (e && e.code === "permission-denied" ? "rules" : true));
        state.units = await store.listUnits().catch(() => []);
        setUserStats(await store.listUsers().catch(() => []));
        const ctx = sessionStorage.getItem("unitCtx");
        state.unitId = ctx && state.units.some((u) => u.id === ctx) ? ctx : state.me.unit_id;
      } else if ((state.me.role === "dispatcher" && !state.me.unit_id) || state.me.role === "pogsup" || state.me.role === "distsup") {
        state.unitId = null; state.units = [];
      } else {
        state.unitId = state.me.unit_id;
        const u = await store.getUnit(state.me.unit_id).catch(() => null);
        state.units = u ? [u] : [];
      }
    }
  }
  const pth = route().path;
  if (!user && !["login", "register", "forgot"].includes(pth)) { location.hash = "#/login"; return; }
  if (user && ["login", "register", "forgot", ""].includes(pth)) { location.hash = state.me && state.me.role === "dispatcher" ? "#/disp" : state.me && state.me.role === "pogsup" ? "#/pogsup" : state.me && state.me.role === "distsup" ? "#/distsup" : "#/entry"; return; }
  render();
}

// ============================================================ старт
(async () => {
  try {
    if (DEMO) store = (await import("./store-mock.js?v=20270101a")).createStore();
    else if (FIREBASE_CONFIG && FIREBASE_CONFIG.apiKey) store = (await import("./store-firebase.js?v=20270101a")).createStore(FIREBASE_CONFIG);
  } catch (err) {
    $app.innerHTML = `<div class="wrap"><div class="panel"><h2>Не вдалося завантажити портал</h2><p>${esc(err.message)}</p></div></div>`;
    return;
  }
  if (!store) return render();
  window.addEventListener("hashchange", async () => {
    window.onbeforeunload = null;
    const f = state.flushEntry; state.flushEntry = null;
    if (f) { try { await f(); } catch { /* */ } }
    render();
  });
  const net = () => { const el = document.querySelector(".online"); if (!el) return; el.classList.toggle("off", !navigator.onLine); el.querySelector("b").textContent = navigator.onLine ? "ON-LINE" : "OFF-LINE"; };
  window.addEventListener("online", net); window.addEventListener("offline", net);
  store.onAuth(onAuthChanged);
})();
