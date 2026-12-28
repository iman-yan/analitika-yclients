/* ==========================================================================
   Аналитика YCLIENTS v 3.0 — Frontend Controller (Vanilla ES6, zero deps)
   ========================================================================== */

let STATE = null;
let ACTIVE_VIEW = "shift";
let REPORT_SUBTAB = "addons";  // addons | goods | growth | reviews | personal | pace_net
let ACTIVE_TOOL = "";          // "" (3x3 hub) | race | sprint | duels | bingo | thermo | hof | coaching | simulator | a4
let YEARLY_SUBTAB = "chart";   // chart | marathon
let RACE_SUBTAB = "monday";    // monday | summary | announce | config
let SETTINGS_SUBTAB = "general"; // general | telegram | exclusions | backups
let SVC_SUBTAB = "catalog";    // catalog | bonuses | rules
let LAST_UPDATE_INFO = null;
let DISMISSED_LOCAL_UPD = "";
let INITIAL_VIEW_APPLIED = false;
let SVC_CAT_FILTER = "all";    // all | main | complex | addon
let SVC_SEARCH = "";
let SVC_DRAFT = null;          // working copy of services catalog for inline editing
let SHOW_TG_TOKEN = false;
let PERSONAL_MASTER = "";
let PERSONAL_MODE = "full";   // full | achievements | money | profile
let BINGO_MASTER = "";
let COACHING_MASTER = "";
let DUEL_DRAFT = { title: "Дуэли недели 1-на-1", mode: "duel", metric: "dopy_qty", prize: "1 000 ₽ победителю пары", pairs_text: "" };
let CURRENT_PNG_TOKEN = "";
let CURRENT_PNG_TITLE = "";

// Draft state for Easy Money form
const SPRINT_DRAFT = {
  title: "Easy Money: 10 восков за день",
  mode: "easy_personal",
  metric: "selected_services",
  target: "10",
  prize: "1 000 ₽ или обед",
  note: "Только сегодня (за смену)",
  selected_services: [],
};

const EXCEL_ICON_SVG = `<svg width="15" height="15" viewBox="0 0 24 24" fill="none"><rect x="3" y="3" width="18" height="18" rx="4" fill="#1D6F42"/><path d="M8.5 8.5L15.5 15.5M15.5 8.5L8.5 15.5" stroke="#fff" stroke-width="2.2" stroke-linecap="round"/></svg>`;
const TG_ICON_SVG = `<svg class="tg-ico" viewBox="0 0 24 24" fill="none"><circle class="tg-ico-ring" cx="12" cy="12" r="11" fill="#229ED9"/><path d="M17.3 7.6L15.1 17.5c-.16.72-.6.9-1.22.56l-3.36-2.48-1.62 1.56c-.18.18-.33.33-.68.33l.24-3.42 6.23-5.63c.27-.24-.06-.38-.42-.14L6.57 13.1 3.25 12.06c-.72-.22-.74-.72.15-1.07l12.97-5c.6-.22 1.12.14.93 1.61z" fill="#FFFFFF"/></svg>`;

function appleIco(key, cls = "apple-ico") {
  return `<img class="${cls}" src="/icons/${key}.png" alt="" />`;
}
function esc(s) {
  return String(s == null ? "" : s)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

function fmtRub(v) {
  const n = Number(v || 0);
  return Math.round(n).toString().replace(/\B(?=(\d{3})+(?!\d))/g, " ") + " ₽";
}

let DP_TOAST_ACTIVE = false;
function showToast(msg, isErr = false) {
  const pill = document.getElementById("dynamic-pill");
  const txt = document.getElementById("dp-text");
  const dot = document.getElementById("dp-dot");
  if (pill && txt && dot) {
    DP_TOAST_ACTIVE = true;
    txt.textContent = String(msg || "");
    dot.className = "dp-dot" + (isErr ? " err" : "");
    pill.classList.add("is-toast");
    pill.classList.toggle("is-err", !!isErr);
    clearTimeout(window._toastTimer);
    window._toastTimer = setTimeout(() => {
      DP_TOAST_ACTIVE = false;
      pill.classList.remove("is-toast", "is-err");
      renderDynamicPill();
    }, isErr ? 3600 : 2700);
    return;
  }
  const el = document.getElementById("toast");
  if (el) {
    el.textContent = msg;
    el.className = "toast show" + (isErr ? " err" : "");
    clearTimeout(window._toastTimer);
    window._toastTimer = setTimeout(() => el.classList.remove("show"), 2600);
  }
}

function applyWallpaper(wp) {
  const clean = ["cobalt", "sunset", "aurora", "obsidian", "minimal"].includes(wp) ? wp : "cobalt";
  document.body.setAttribute("data-wallpaper", clean);
}

async function setLiquidWallpaper(wp) {
  applyWallpaper(wp);
  try {
    await apiPost("/api/settings/save", { liquid_wallpaper: wp });
    if (STATE) {
      STATE.liquid_wallpaper = wp;
      if (STATE.settings_full) STATE.settings_full.liquid_wallpaper = wp;
    }
    if (ACTIVE_VIEW === "settings") renderActiveView();
    const names = { cobalt: "Жидкий кобальт", sunset: "Персиковый закат", aurora: "Северное сияние", obsidian: "Графит / Неон", minimal: "Классика (без волн)" };
    showToast(`Стиль стекла: ${names[wp] || wp}`);
  } catch (e) { showToast(e.message, true); }
}

function renderDynamicPill() {
  if (DP_TOAST_ACTIVE || !STATE) return;
  const txt = document.getElementById("dp-text");
  const dot = document.getElementById("dp-dot");
  if (!txt || !dot) return;

  const sh = STATE.shift || {};
  const nc = sh.new_clients || {};
  const sp = (STATE.motivation || {}).sprint;
  const fresh = (STATE.files || {}).dynamics_fresh || { state: "empty" };
  const kpd = STATE.totals && STATE.totals.avg_kpd ? Number(STATE.totals.avg_kpd).toFixed(2) : null;

  if (sp && sp.active) {
    dot.className = "dp-dot game";
    const spTitle = String(sp.sprint.title || "Игра смены").split(":")[0].slice(0, 26);
    txt.textContent = `⚡ ${spTitle}  •  Новых: ${nc.today_total || 0}  •  Отзывов: ${sh.today_reviews_count || 0}`;
  } else if (STATE.local_update && STATE.local_update.version) {
    dot.className = "dp-dot";
    txt.textContent = `🚀 Найдена v ${STATE.local_update.version} в Загрузках  •  Новых: ${nc.today_total || 0}`;
  } else {
    dot.className = "dp-dot" + (fresh.state === "empty" || fresh.state === "stale" ? " warn" : "");
    const parts = [`Новых сегодня: ${nc.today_total || 0}`, `Отзывов: ${sh.today_reviews_count || 0}`];
    if (kpd) parts.push(`КПД ${kpd}`);
    txt.textContent = parts.join("  •  ");
  }
}

function onDynamicPillClick() {
  if (DP_TOAST_ACTIVE) return;
  const sp = (STATE && STATE.motivation) ? STATE.motivation.sprint : null;
  if (STATE && STATE.local_update && STATE.local_update.path) {
    installLocalDetectedUpdate();
    return;
  }
  if (sp && sp.active && ACTIVE_VIEW === "shift") {
    switchView("tools", "sprint");
    return;
  }
  switchView(ACTIVE_VIEW === "shift" ? "main" : "shift");
}

async function apiGet(path) {
  const res = await fetch(path, { cache: "no-store" });
  return await res.json();
}

async function apiPost(path, body = {}) {
  const res = await fetch(path, {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify(body),
  });
  const data = await res.json();
  if (!res.ok || data.error) {
    throw new Error(data.error || "Ошибка запроса");
  }
  return data;
}

async function copyText(txt, toastMsg = "Скопировано в буфер обмена") {
  if (!txt) return;
  try {
    await navigator.clipboard.writeText(txt);
    showToast(toastMsg);
  } catch {
    const ta = document.createElement("textarea");
    ta.value = txt;
    document.body.appendChild(ta);
    ta.select();
    document.execCommand("copy");
    document.body.removeChild(ta);
    showToast(toastMsg);
  }
}

function openModal(id) {
  document.getElementById(id).classList.add("open");
}

function closeModal(id) {
  document.getElementById(id).classList.remove("open");
}

async function refreshState() {
  try {
    STATE = await apiGet("/api/state");
    applyTheme(STATE.theme);
    applyWallpaper(STATE.liquid_wallpaper || "cobalt");
    if (!INITIAL_VIEW_APPLIED) {
      INITIAL_VIEW_APPLIED = true;
      ACTIVE_VIEW = (STATE.settings && STATE.settings.start_on_shift_tab === false) ? "main" : "shift";
    }
    renderSidebar();
    renderActiveView();
    renderDynamicPill();
  } catch (e) {
    showToast("Ошибка загрузки состояния: " + e.message, true);
  }
}

function applyTheme(theme) {
  if (theme === "light") document.body.classList.add("theme-light");
  else document.body.classList.remove("theme-light");
}

/* ---- Sidebar ---- */
function renderSidebar() {
  document.getElementById("sb-ver").textContent = "v 3.2.8";
  document.getElementById("sb-salon").textContent = STATE.salon_name || "YCLIENTS Studio";

  const acc = getAccessInfo();
  document.querySelectorAll("#main-nav .nav-btn").forEach((btn) => {
    btn.classList.toggle("active", btn.dataset.view === ACTIVE_VIEW);
    const oldLk = btn.querySelector(".nav-lock-tag");
    if (oldLk) oldLk.remove();
    const needsDir = btn.dataset.view === "yearly" || btn.dataset.view === "services";
    if (acc.pin_enabled && needsDir && !acc.can_director) {
      const sp = document.createElement("span");
      sp.className = "nav-lock-tag";
      sp.textContent = "🔒";
      btn.appendChild(sp);
    }
  });

  // 3-Role Switcher Widget (v 3.2.7)
  const rb = document.getElementById("sidebar-role-box");
  if (rb) {
    if (!acc.pin_enabled) {
      rb.innerHTML = `
        <div class="sb-role-info" onclick="switchView('settings', 'access')" data-tip="Права доступа (3 роли)|Сейчас открыт полный доступ. Нажмите, чтобы включить роли Администратор / Управляющий / Руководитель.">
          <span class="sb-role-dot role-owner"></span>
          <span class="sb-role-name">🔓 Полный доступ</span>
        </div>
        <div class="sb-role-actions">
          <button type="button" class="sb-role-btn" onclick="switchView('settings', 'access')">Права</button>
        </div>`;
    } else if (acc.role === "admin") {
      rb.innerHTML = `
        <div class="sb-role-info" onclick="openRoleUnlockModal()" data-tip="Режим Администратора|Скрыты Разбор 1-на-1, Личные (+₽), Симулятор, Динамика за год, Услуги, Telegram и Бэкапы. Нажмите, чтобы войти по PIN.">
          <span class="sb-role-dot role-admin"></span>
          <span class="sb-role-name">📋 Администратор</span>
        </div>
        <div class="sb-role-actions">
          <button type="button" class="sb-role-btn" onclick="openRoleUnlockModal()" data-tip="Войти как Управляющий или Руководитель">Войти 🔑</button>
        </div>`;
    } else if (acc.role === "director") {
      rb.innerHTML = `
        <div class="sb-role-info" onclick="switchView('settings', 'access')" data-tip="Режим Управляющего|Открыты Разбор 1-на-1, Личные (+₽), Симулятор, Динамика за год и Услуги. Telegram, Бэкапы и PIN — только для Руководителя.">
          <span class="sb-role-dot role-director"></span>
          <span class="sb-role-name">💼 Управляющий</span>
        </div>
        <div class="sb-role-actions">
          <button type="button" class="sb-role-btn" onclick="openRoleUnlockModal('owner')" data-tip="Войти как Руководитель (полный доступ)">👑</button>
          <button type="button" class="sb-role-btn" onclick="lockPinNow()" data-tip="Вернуться в режим Администратора">🔒</button>
        </div>`;
    } else {
      rb.innerHTML = `
        <div class="sb-role-info" onclick="switchView('settings', 'access')" data-tip="Режим Руководителя|Открыт полный доступ ко всем разделам и настройкам прав.">
          <span class="sb-role-dot role-owner"></span>
          <span class="sb-role-name">👑 Руководитель</span>
        </div>
        <div class="sb-role-actions">
          <button type="button" class="sb-role-btn" onclick="lockPinNow()" data-tip="Вернуться в режим Администратора|Закроет конфиденциальные разделы до следующего ввода PIN.">🔒 Админ</button>
        </div>`;
    }
  }
  const addBrBtn = document.getElementById("btn-add-branch");
  if (addBrBtn) addBrBtn.style.display = acc.can_owner ? "" : "none";

  // Branches
  const bl = document.getElementById("branch-list");
  bl.innerHTML = (STATE.branches || [])
    .map((b) => {
      const act = b.id === STATE.active_branch_id;
      return `<button class="branch-item ${act ? "active" : ""}" onclick="switchBranch('${esc(b.id)}')">
        <span class="branch-dot">${act ? "✓" : "•"}</span>
        <span>${esc(b.name)}</span>
      </button>`;
    })
    .join("");

  // 3 Live Meters (clickable quick-jump widgets, v 3.2.6)
  const ml = document.getElementById("sidebar-meters");
  ml.innerHTML = (STATE.sidebar_meters || [])
    .map((m) => {
      const targetView = m.view || (m.label === "Термометр" ? "tools" : (m.label === "Загрузка" ? "races" : (m.label === "Отзывы 5★" ? "reports" : "main")));
      const targetSub = m.subtab !== undefined ? m.subtab : (m.label === "Термометр" ? "thermo" : (m.label === "Отзывы 5★" ? "reviews" : ""));
      const isAct = (ACTIVE_VIEW === targetView) && (
        !targetSub ||
        (targetView === "tools" && ACTIVE_TOOL === targetSub) ||
        (targetView === "reports" && REPORT_SUBTAB === targetSub) ||
        (targetView === "races" && RACE_SUBTAB === targetSub)
      );
      const tip = m.tip || `${m.label}|Нажмите, чтобы открыть раздел.`;
      return `<button type="button" class="meter-row ${isAct ? "is-active" : ""}" onclick="onSidebarMeterClick('${esc(targetView)}', '${esc(targetSub)}')" data-tip="${esc(tip)}">
        <div class="meter-head">
          <span class="meter-lbl">${esc(m.label)}</span>
          <span class="meter-val-wrap"><span class="meter-val">${esc(m.value)}</span><span class="meter-arrow" aria-hidden="true">›</span></span>
        </div>
        <div class="meter-track">
          <div class="meter-fill ${esc(m.tone || "accent")}" style="width:${Math.max(4, Math.min(100, m.pct || 0))}%"></div>
        </div>
      </button>`;
    })
    .join("");
}

/* ---- Main Router ---- */
function renderActiveView() {
  const root = document.getElementById("main-area");
  let restoreManual = null;
  const ae = document.activeElement;
  if (ACTIVE_VIEW === "main" && ae && ae.classList && ae.classList.contains("js-manual-in")) {
    const typed = ae.value !== ae.defaultValue;
    restoreManual = {
      field: ae.dataset.field,
      idx: ae.dataset.idx,
      typed,
      val: typed ? ae.value : null,
    };
  }
  if (ACTIVE_VIEW === "shift") root.innerHTML = renderShiftView();
  else if (ACTIVE_VIEW === "main") root.innerHTML = renderMainView();
  else if (ACTIVE_VIEW === "reports") root.innerHTML = renderReportsView();
  else if (ACTIVE_VIEW === "tools") root.innerHTML = renderToolsView();
  else if (ACTIVE_VIEW === "races") root.innerHTML = renderRacesView();
  else if (ACTIVE_VIEW === "yearly") root.innerHTML = renderYearlyView();
  else if (ACTIVE_VIEW === "services") root.innerHTML = renderServicesView();
  else if (ACTIVE_VIEW === "settings") root.innerHTML = renderSettingsView();
  bindDynamicInputs();
  if (restoreManual) {
    const el = document.querySelector(`.js-manual-in[data-field="${restoreManual.field}"][data-idx="${restoreManual.idx}"]`);
    if (el && !el.disabled) {
      el.focus({ preventScroll: true });
      if (restoreManual.typed && restoreManual.val !== null) {
        el.value = restoreManual.val;
        const pos = el.value.length;
        try { el.setSelectionRange(pos, pos); } catch (_) {}
      } else {
        try { el.select(); } catch (_) {}
      }
    }
  }
}

function renderPeriodSelect() {
  const pers = STATE.periods || [];
  if (!pers.length) return "";
  return `<select class="select-pill" onchange="setPeriod(this.value)">
    ${pers.map((p) => `<option value="${esc(p)}" ${p === STATE.selected_period ? "selected" : ""}>${esc(p)}</option>`).join("")}
  </select>`;
}

function renderHero(kickerExtra, titleText, primaryBtnHtml, extraBtnsHtml = "") {
  const fresh = STATE.files.dynamics_fresh || { text: "не выбран", state: "empty" };
  const isDark = STATE.theme !== "light";
  const openXl = !!STATE.open_after_save;
  return `<section class="hero">
    <div class="hero-kicker">
      <span>${esc(STATE.salon_name || STATE.active_branch_name)}</span>
      <span>•</span>
      <span class="fresh-pill ${esc(fresh.state)}">${STATE.files.dynamics ? "✓ " + esc(fresh.text) : "файл .xls не загружен"}</span>
      ${kickerExtra ? `<span>•</span><span>${kickerExtra}</span>` : ""}
    </div>
    <div class="hero-title-row">
      <h1 class="hero-title">${esc(titleText)}</h1>
      ${renderPeriodSelect()}
    </div>
    <div class="hero-controls">
      <div class="hero-actions-left">
        ${primaryBtnHtml}
        ${extraBtnsHtml}
      </div>
      <div class="hero-toggles-right">
        <label class="ios-toggle-wrap" onclick="toggleTheme()" data-tip="Переключить тему|Мгновенно меняет оформление между светлой и тёмной темой.">
          <span>Тёмная тема</span>
          <span class="ios-switch ${isDark ? "on" : ""}"></span>
        </label>
        <label class="ios-toggle-wrap" onclick="toggleOpenExcel()" data-tip="Автооткрытие отчётов|Если включено, готовые Excel, Word и PDF файлы откроются сразу после сохранения.">
          <span>Открывать Excel</span>
          <span class="ios-switch ${openXl ? "on" : ""}"></span>
        </label>
      </div>
    </div>
  </section>`;
}

/* ==========================================================================
   VIEW 1: ОТЧЁТ И КПД
   ========================================================================== */
function renderMainView() {
  const m = STATE.main;
  const t = m.totals;
  const hero = renderHero(
    esc(STATE.pulse.days_label),
    STATE.selected_period || "Отчёт и КПД",
    `<button class="btn-primary-pill" onclick="loadLatestXls()" data-tip="Подхватить свежий .xls|Автоматически находит самые новые выгрузки YCLIENTS (динамику и возвращаемость) в папке «Загрузки».">${appleIco("bolt")} Подхватить свежий .xls</button>`,
    `<button class="btn-ghost-pill" onclick="browseFile('dynamics')" data-tip="Динамика по сотрудникам (.xls)|Выбрать вручную выгрузку YCLIENTS «Динамика по сотрудникам» из любой папки.">📂 Динамика</button>
     <button class="btn-ghost-pill" onclick="browseFile('retention')" data-tip="Статистика возвращаемости (.xls)|Загрузить выгрузку возвращаемости клиентов за 3 месяца для расчёта % возвращаемости.">${appleIco("yearly")} Возвращаемость</button>
     <button class="btn-ghost-pill" onclick="openReportsFolder()" data-tip="Папка «Отчеты»|Открыть папку с готовыми Excel-отчётами в Проводнике Windows.">📁 Отчеты</button>`
  );

  const kpiTot = Number(t.kpi_total || 0);
  const kpiNorm = Number(t.kpi_in_norm || 0);
  const kpiBad = Number(t.kpi_bad || 0);
  const kpiColor = kpiTot === 0 ? "var(--fg)" : (kpiBad === 0 ? "var(--good)" : (kpiNorm > 0 ? "var(--warn)" : "var(--bad)"));
  const kpiStrip = `<div class="kpi-strip kpi-strip-5">
    <div class="kpi-cell">
      <div class="kpi-lbl">Средний КПД салона</div>
      <div class="kpi-val">${t.avg_kpd > 0 ? t.avg_kpd.toFixed(2) : "—"}</div>
      <div class="kpi-sub">Норма ≥ ${STATE.thresholds.kpd_min.toFixed(2)} • Отл. ≥ ${STATE.thresholds.kpd_good.toFixed(2)}</div>
      <button class="kpi-link" onclick="openPreviewPng('summary')">PNG итогов →</button>
    </div>
    <div class="kpi-cell">
      <div class="kpi-lbl">Контроль KPI</div>
      <div class="kpi-val" style="color:${kpiColor}">${kpiTot > 0 ? `${kpiNorm} / ${kpiTot} (${t.kpi_pct}%)` : "—"}</div>
      <div class="kpi-sub">${kpiTot > 0 ? `Отл.: ${t.kpi_good || 0} • Норма: ${t.kpi_ok || 0} • Ниже: ${kpiBad}` : "Введите «Завершённых» для KPI"}</div>
      <button class="kpi-link" onclick="switchView('services', 'bonuses')">Пороги KPI →</button>
    </div>
    <div class="kpi-cell">
      <div class="kpi-lbl">Доп. услуги (₽)</div>
      <div class="kpi-val">${fmtRub(t.dopy_sum)}</div>
      <div class="kpi-sub">Активных мастеров: ${t.active_count}</div>
      <button class="kpi-link" onclick="switchView('reports', 'addons')">Доска допов →</button>
    </div>
    <div class="kpi-cell">
      <div class="kpi-lbl">Косметика (полка)</div>
      <div class="kpi-val">${fmtRub(t.goods_sum)}</div>
      <div class="kpi-sub">${STATE.files.retention ? "Возвр.: " + (t.avg_ret != null ? t.avg_ret + "%" : "—") : "Возвращаемость не загружена"}</div>
      <button class="kpi-link" onclick="switchView('reports', 'goods')">Доска товаров →</button>
    </div>
    <div class="kpi-cell">
      <div class="kpi-lbl">Завершённые записи</div>
      <div class="kpi-val">${t.completed > 0 ? t.completed : "—"}</div>
      <div class="kpi-sub">В .xls: ${t.xls_records} • <a href="#" onclick="event.preventDefault();openNewClientsLogModal()" style="color:inherit;text-decoration:underline dotted;" data-tip="Журнал фактических новых клиентов|Открыть журнал новых клиентов с датой, временем и сверкой с YCLIENTS.">Новых: ${t.new_clients}</a></div>
      <button class="kpi-link" onclick="exportExcel('kpd', true)">Сохранить Excel как... →</button>
    </div>
  </div>`;

  let tblBody = "";
  if (!m.rows.length) {
    tblBody = `<div class="empty-state">
      <h3>Загрузите выгрузку «Динамика по сотрудникам (.xls)»</h3>
      <p>Нажмите <b>${appleIco("bolt")} Подхватить свежий .xls</b> выше — программа найдёт последний файл в папке «Загрузки».</p>
    </div>`;
  } else {
    tblBody = `<div class="table-wrap"><table class="v3-table">
      <thead>
        <tr>
          <th>Мастер</th>
          <th class="ctr" data-tip="Записей в выгрузке .xls|Общее число записей из файла «Динамика по сотрудникам» (включая отменённые или незавершённые).">В .xls</th>
          <th class="ctr" data-tip="Где взять «Завершённых» в YCLIENTS|YCLIENTS → Аналитика → Основные показатели → выбрать нужный период → выбрать мастера → блок «Завершённых». Это фактическое число обслуженных клиентов (в .xls не выгружается). Кликайте в ячейку, двигайтесь стрелками ↑↓←→ или вставьте столбец из Excel через Ctrl+V." onclick="openHelpModal()" style="cursor:pointer;">Завершённых<span class="th-help-dot">?</span></th>
          <th class="ctr" data-tip="Фактические новые клиенты|Автоматически заполняется с вкладки «Смена» (кнопка «+1 Новый» с датой и временем для сверки с YCLIENTS) или вводится вручную.">Новых<span class="th-help-dot">?</span></th>
          <th class="num">Допы (₽)</th>
          <th class="num">Товары (₽)</th>
          <th class="ctr">КПД</th>
          <th class="ctr">Возвращ.</th>
          <th class="ctr">Отпуск</th>
        </tr>
      </thead>
      <tbody>
        ${m.rows.map((r, idx) => {
          const dk = r.delta_kpd != null ? ` (${r.delta_kpd >= 0 ? "+" : ""}${r.delta_kpd.toFixed(2)})` : "";
          const kpdHtml = r.skipped
            ? `<span class="badge muted">отпуск</span>`
            : r.kpd != null
              ? `<span class="badge ${r.kpd_state}" data-tip="${esc(r.name + ' · КПД ' + r.kpd.toFixed(2) + '|' + r.kpd_tip)}">${r.kpd.toFixed(2)}${dk}</span>`
              : `<span class="badge muted" data-tip="${esc(r.name + '|' + r.kpd_tip)}">—</span>`;
          const retHtml = r.ret_pct != null && !r.skipped
            ? `<span class="badge ${r.ret_state}">${Math.round(r.ret_pct)}%</span>`
            : `<span style="color:var(--muted)">—</span>`;
          return `<tr class="${r.skipped ? "is-skipped" : ""}">
            <td class="name-strong">${esc(r.name)}</td>
            <td class="ctr">${r.xls_records}</td>
            <td class="ctr">
              <input class="cell-input js-manual-in" data-name="${esc(r.name)}" data-field="completed" data-idx="${idx}"
                value="${r.completed != null ? r.completed : ""}" placeholder="0" ${r.skipped ? "disabled" : ""} />
            </td>
            <td class="ctr">
              <input class="cell-input js-manual-in" data-name="${esc(r.name)}" data-field="new_clients" data-idx="${idx}"
                value="${r.new_clients || 0}" ${r.skipped ? "disabled" : ""} />
            </td>
            <td class="num">${r.skipped ? "—" : fmtRub(r.dopy_sum)}</td>
            <td class="num">${r.skipped || r.goods_sum <= 0 ? "—" : fmtRub(r.goods_sum)}</td>
            <td class="ctr">${kpdHtml}</td>
            <td class="ctr">${retHtml}</td>
            <td class="ctr">
              <input type="checkbox" ${r.skipped ? "checked" : ""} onchange="updateManual('${esc(r.name)}','skipped',this.checked)" />
            </td>
          </tr>`;
        }).join("")}
      </tbody>
      <tfoot>
        <tr>
          <td>ИТОГО / СР. (${t.active_count} маст.)</td>
          <td class="ctr">${t.xls_records}</td>
          <td class="ctr">${t.completed || "—"}</td>
          <td class="ctr">${t.new_clients}</td>
          <td class="num">${fmtRub(t.dopy_sum)}</td>
          <td class="num">${t.goods_sum > 0 ? fmtRub(t.goods_sum) : "—"}</td>
          <td class="ctr">${t.avg_kpd > 0 ? "ср. " + t.avg_kpd.toFixed(2) : "—"}</td>
          <td class="ctr">${t.avg_ret != null ? "ср. " + Math.round(t.avg_ret) + "%" : "—"}</td>
          <td></td>
        </tr>
      </tfoot>
    </table></div>`;
  }

  const unk = STATE.unknown_services || [];
  const unkBanner = unk.length ? `<div class="alert-banner">
    <span>⚠ В выгрузке найдены новые услуги (${unk.length} шт.), которых нет в каталоге: ${esc(unk.slice(0, 3).join(", "))}${unk.length > 3 ? "…" : ""}</span>
    <div class="card-toolbar-group">
      <button class="btn-primary-pill" style="padding:6px 14px;font-size:12.5px;" onclick="quickAddUnknownServices()">+ Добавить в каталог</button>
      <button class="btn-ghost-pill" style="padding:6px 12px;font-size:12.5px;" onclick="switchView('services')">Открыть каталог</button>
    </div>
  </div>` : "";

  const locUpd = STATE.local_update;
  const updBanner = (locUpd && locUpd.filename && DISMISSED_LOCAL_UPD !== locUpd.filename) ? `<div class="update-banner">
    <span>🚀 В «Загрузках» найдена новая версия <b>v ${esc(locUpd.version)}</b> (${esc(locUpd.filename)}, ${esc(locUpd.size_label || "")})</span>
    <div class="card-toolbar-group">
      <button class="btn-primary-pill" style="padding:6px 14px;font-size:12.5px;" onclick="installLocalDetectedUpdate()">⚡ Установить v ${esc(locUpd.version)}</button>
      <button class="btn-ghost-pill" style="padding:6px 10px;font-size:12px;" onclick="dismissLocalUpdateBanner()" title="Скрыть уведомление">✕</button>
    </div>
  </div>` : "";

  return `${hero}
    ${updBanner}
    ${unkBanner}
    <section class="glass-card">${kpiStrip}</section>
    <section class="glass-card">
      <div class="card-toolbar">
        <div class="name-strong" style="display:flex;align-items:center;gap:8px;flex-wrap:wrap;">
          <span>Показатели мастеров • Ctrl+V из Excel</span>
          <button type="button" class="inline-help-link" onclick="openHelpModal()" data-tip="Где брать «Завершённых»|YCLIENTS → Аналитика → Основные показатели → выбрать период → выбрать мастера → блок «Завершённых».">? Где брать «Завершённых»</button>
        </div>
        <div class="card-toolbar-group">
          <button class="btn-ghost-pill" onclick="openPreviewPng('summary')" data-tip="PNG итогов месяца|Открывает предпросмотр итоговой карточки с копированием (Ctrl+C) и отправкой в чат.">${appleIco("picture")} PNG итогов</button>
          <button class="btn-ghost-pill" onclick="sendSimpleTg('summary')" data-tip="Итоги в рабочий чат|Отправляет итоговую PNG-карточку месяца в общий рабочий чат Telegram.">${TG_ICON_SVG} Итоги в TG</button>
          <button class="btn-ghost-pill" onclick="sendLeadershipExcel('all', true)" data-tip="Отчёт КПД руководству и управляющему|Обновляет Excel-таблицу КПД и отправляет её в Telegram всем контактам с ролями «Руководитель» и «Управляющий» (для разбора на собрании).">${TG_ICON_SVG} КПД руководству</button>
          <button class="btn-ghost-pill" onclick="openCloseMonthModal()" data-tip="Мастер «Закрыть месяц» (Ctrl+M)|Пошаговый чеклист: проверка опечаток, итоговый Excel, рассылка в чат, руководству/управляющему и личка мастерам.">${appleIco("check")} Закрыть месяц</button>
          <button class="btn-excel-pill" onclick="exportExcel('kpd', false)" data-tip="Выгрузить в Excel (.xlsx)|Формирует полный отчёт КПД (Сводка А4, Допы, Топы, Точки роста, Отзывы) и сохраняет месяц в историю.">${EXCEL_ICON_SVG} Выгрузить в Excel</button>
        </div>
      </div>
      ${tblBody}
    </section>`;
}

/* ==========================================================================
   VIEW 1: СМЕНА (ПУЛЬТ АДМИНИСТРАТОРА НА ВЕСЬ ДЕНЬ — v 3.0.7)
   ========================================================================== */
function renderShiftView() {
  const sh = STATE.shift || {};
  const nc = sh.new_clients || { today_total: 0, month_total: 0, table_total: 0, today_entries: [], entries: [], by_master: [], has_mismatch: false };
  const rb = (STATE.motivation || {}).reviews || {};
  const sp = (STATE.motivation || {}).sprint;
  const th = (STATE.tools || {}).thermometer;
  const masters = sh.masters || [];
  const revParts = (STATE.motivation || {}).reviews_participants || masters;
  const revPlats = (STATE.motivation || {}).reviews_platforms || ["Яндекс", "2ГИС", "Google", "YCLIENTS"];
  const todayReviews = sh.today_reviews || [];
  const focusSvcs = sh.focus_services || [];
  const focusMasters = sh.focus_masters || [];
  const presets = (STATE.motivation || {}).sprint_presets || [];

  const dayWord = sh.is_calendar_today ? "Сегодня" : "Смена за";
  const hero = renderHero(
    `${dayWord} ${sh.today_label || ""} • Пульт администратора на смену`,
    "Смена",
    `<button class="btn-primary-pill" onclick="loadLatestXls()" data-tip="Обновить .xls|Подхватывает свежую выгрузку YCLIENTS из папки «Загрузки».">${appleIco("bolt")} Обновить .xls</button>`,
    `<button class="btn-ghost-pill" onclick="openShiftEveningModal()" data-tip="Вечерний итог смены в Telegram|Показывает готовый пост за выбранную дату (новые клиенты, отзывы 5★, статус игры и все участники + PNG игры).">${TG_ICON_SVG} Итог смены (${esc((sh.today_label || "").slice(0, 5))})</button>
     <button class="btn-ghost-pill" onclick="openNewClientsLogModal()" data-tip="Журнал новых клиентов|Полный список фактических новых клиентов за месяц с датой, временем и сверкой с YCLIENTS.">${appleIco("scroll")} Журнал новых (${nc.month_total || 0})</button>
     <input class="v3-input" type="date" value="${esc(sh.today_iso || "")}" onchange="setShiftDate(this.value, false)" style="width:136px;padding:6px 10px;font-size:12px;border-radius:999px;" data-tip="Дата рабочей смены|Выберите дату, за которую ведётся учёт и формируется вечерний итог (удобно при закрытии смены после полуночи)." />`
  );

  const locUpd = STATE.local_update;
  const updBanner = (locUpd && locUpd.filename && DISMISSED_LOCAL_UPD !== locUpd.filename) ? `<div class="update-banner">
    <span>🚀 В «Загрузках» найдена новая версия <b>v ${esc(locUpd.version)}</b> (${esc(locUpd.filename)}, ${esc(locUpd.size_label || "")})</span>
    <div class="card-toolbar-group">
      <button class="btn-primary-pill" style="padding:6px 14px;font-size:12.5px;" onclick="installLocalDetectedUpdate()">⚡ Установить v ${esc(locUpd.version)}</button>
      <button class="btn-ghost-pill" style="padding:6px 10px;font-size:12px;" onclick="dismissLocalUpdateBanner()" title="Скрыть уведомление">✕</button>
    </div>
  </div>` : "";

  const thPct = th ? Math.min(100, Math.round((th.overall_pct || 0) * 100)) : 0;
  const spActive = !!(sp && sp.active);

  const pulseStrip = `<div class="kpi-strip">
    <div class="kpi-tile">
      <div class="kpi-label">Новых сегодня (факт)</div>
      <div class="kpi-value">${nc.today_total || 0}</div>
      <div class="kpi-sub">За месяц в журнале: ${nc.month_total || 0} (в КПД: ${nc.table_total || 0})</div>
      <button class="kpi-link" onclick="openNewClientsLogModal()">Журнал и сверка →</button>
    </div>
    <div class="kpi-tile">
      <div class="kpi-label">Отзывов 5★ сегодня</div>
      <div class="kpi-value">${sh.today_reviews_count || 0}</div>
      <div class="kpi-sub">Всего за месяц: ${rb.total_reviews || 0} шт.</div>
      <button class="kpi-link" onclick="openReviewsLogModal()">Журнал отзывов →</button>
    </div>
    <div class="kpi-tile">
      <div class="kpi-label">Термометр месяца</div>
      <div class="kpi-value">${th ? `${th.current} / ${th.max_target}` : "—"}</div>
      <div class="kpi-sub">${th ? `Выполнено ${thPct}% командной цели` : "Загрузите .xls"}</div>
      <button class="kpi-link" onclick="switchView('tools', 'thermo')">Открыть термометр →</button>
    </div>
    <div class="kpi-tile">
      <div class="kpi-label">Игра смены</div>
      <div class="kpi-value" style="font-size:18px;line-height:1.25;">${spActive ? esc((sp.sprint.title || "Активна").slice(0, 26)) : "Не запущена"}</div>
      <div class="kpi-sub">${spActive ? ("Приз: " + esc(sp.sprint.prize || "—")) : "Можно крутануть рулетку дня"}</div>
      <button class="kpi-link" onclick="switchView('tools', 'sprint')">Игры и Блиц →</button>
    </div>
  </div>`;

  const ncTodayFeed = (nc.today_entries || []).length
    ? `<div class="shift-feed">${nc.today_entries.map((e) => `<div class="shift-feed-item">
        <div class="shift-feed-main">
          <span class="shift-time-pill">${esc(e.time || "—")}</span>
          <span class="name-strong">${esc(e.master)}</span>
          ${e.note ? `<span style="color:var(--muted);">· ${esc(e.note)}</span>` : ""}
        </div>
        <button class="btn-ghost-pill" style="padding:2px 8px;font-size:11px;" onclick="deleteNewClientEntry('${esc(e.id)}')" data-tip="Удалить запись и откатить −1">✕</button>
      </div>`).join("")}</div>`
    : `<div style="font-size:12.2px;color:var(--muted);padding:8px 2px;">Сегодня новых клиентов ещё не фиксировали. Добавьте первого гостя выше — счётчик в таблице КПД обновится автоматически.</div>`;

  const ncCard = `<section class="glass-card" style="gap:12px;">
    <div class="shift-card-hdr">
      <div>
        <div class="name-strong" style="font-size:15px;">👥 Фактические новые клиенты</div>
        <div style="font-size:11.8px;color:var(--muted);margin-top:2px;">Фиксация за смену с временем визита для сверки с YCLIENTS</div>
      </div>
      <div class="card-toolbar-group">
        ${nc.has_mismatch ? `<button class="badge warn" style="border:none;cursor:pointer;" onclick="openNewClientsLogModal()" data-tip="Расхождение с таблицей КПД|В таблице КПД и в журнале разные цифры — откройте журнал, чтобы сверить или синхронизировать.">⚠ Сверка</button>` : ""}
        <span class="badge ok">Сегодня: ${nc.today_total || 0}</span>
      </div>
    </div>
    <div class="shift-form-row">
      <select class="select-pill" id="sh-nc-master" style="min-width:138px;flex:1;">
        ${masters.length ? masters.map((m) => `<option value="${esc(m)}">${esc(m)}</option>`).join("") : `<option value="">Загрузите .xls</option>`}
      </select>
      <input class="v3-input" id="sh-nc-note" placeholder="Имя / 4 цифры тел. (опц.)" style="flex:1.25;min-width:145px;" />
    </div>
    <div class="shift-form-row">
      <input class="v3-input" type="date" id="sh-nc-date" value="${esc(sh.today_iso || "")}" style="width:136px;padding:6px 9px;font-size:12px;" data-tip="Дата визита (по умолчанию сегодня)" />
      <input class="v3-input" type="time" id="sh-nc-time" value="${esc(sh.now_time || "")}" style="width:94px;padding:6px 9px;font-size:12px;" data-tip="Время визита (можно поправить, если вносите позже)" />
      <button class="btn-primary-pill" style="padding:7px 14px;" onclick="addShiftNewClient()" data-tip="Зафиксировать нового клиента|Записывает дату, время и заметку в журнал и сразу делает +1 в колонке «Новых» на вкладке КПД.">+1 Новый</button>
      <button class="btn-ghost-pill" style="padding:7px 11px;" onclick="decrementShiftNewClient()" data-tip="Откатить −1|Удаляет последнюю запись нового клиента у выбранного мастера.">−1</button>
      <button class="btn-ghost-pill" style="padding:7px 11px;" onclick="openNewClientsLogModal()" data-tip="Полный журнал за месяц">${appleIco("scroll")} ${nc.month_total || 0}</button>
    </div>
    <div style="border-top:1px solid var(--border-subtle);padding-top:10px;display:flex;flex-direction:column;gap:7px;">
      <div style="font-size:11.5px;font-weight:700;color:var(--muted);text-transform:uppercase;letter-spacing:0.04em;">Сегодня (${sh.today_label || ""})</div>
      ${ncTodayFeed}
    </div>
  </section>`;

  const revTodayFeed = todayReviews.length
    ? `<div class="shift-feed">${todayReviews.map((e) => `<div class="shift-feed-item">
        <div class="shift-feed-main">
          <span class="badge ok" style="font-size:11px;">${esc(e.platform || "Отзыв")}</span>
          <span class="name-strong">${esc(e.person)}</span>
          ${e.comment ? `<span style="color:var(--muted);">· ${esc(e.comment)}</span>` : ""}
        </div>
        <button class="btn-ghost-pill" style="padding:2px 8px;font-size:11px;" onclick="deleteReviewEntry('${esc(e.id)}')" data-tip="Удалить отзыв">✕</button>
      </div>`).join("")}</div>`
    : `<div style="font-size:12.2px;color:var(--muted);padding:8px 2px;">Сегодня отзывов 5★ ещё не записано. Участвуют и мастера, и администраторы!</div>`;

  const revCard = `<section class="glass-card" style="gap:12px;">
    <div class="shift-card-hdr">
      <div>
        <div class="name-strong" style="font-size:15px;">⭐ Отзывы 5★ за смену</div>
        <div style="font-size:11.8px;color:var(--muted);margin-top:2px;">Единая база с рейтингом «Сводки → Отзывы 5★» и Excel</div>
      </div>
      <span class="badge ok">Сегодня: ${sh.today_reviews_count || 0}</span>
    </div>
    <div class="shift-form-row">
      <select class="select-pill" id="sh-rev-person" style="min-width:138px;flex:1;">
        ${revParts.map((n) => `<option value="${esc(n)}">${esc(n)}</option>`).join("")}
      </select>
      <select class="select-pill" id="sh-rev-plat" style="width:118px;">
        ${revPlats.map((p) => `<option value="${esc(p)}">${esc(p)}</option>`).join("")}
      </select>
    </div>
    <div class="shift-form-row">
      <input class="v3-input" id="sh-rev-comm" placeholder="Заметка / гость (опц.)" style="flex:1;min-width:140px;" />
      <button class="btn-primary-pill" style="padding:7px 14px;" onclick="addShiftReview()" data-tip="Записать отзыв 5★|Мгновенно добавляет +1 отзыв в общий рейтинг месяца.">${appleIco("star")} +1 Отзыв</button>
      <button class="btn-ghost-pill" style="padding:7px 11px;" onclick="decrementShiftReview()" data-tip="Откатить −1|Удаляет последний отзыв выбранного сотрудника за текущий месяц.">−1</button>
      <button class="btn-ghost-pill" style="padding:7px 11px;" onclick="openReviewsLogModal()" data-tip="Полный журнал отзывов">${appleIco("scroll")} ${rb.total_reviews || 0}</button>
    </div>
    <div style="border-top:1px solid var(--border-subtle);padding-top:10px;display:flex;flex-direction:column;gap:7px;">
      <div style="font-size:11.5px;font-weight:700;color:var(--muted);text-transform:uppercase;letter-spacing:0.04em;">Сегодня (${sh.today_label || ""})</div>
      ${revTodayFeed}
    </div>
  </section>`;

  let gameCardBody = "";
  if (spActive) {
    const topRows = (sp.rows || []).slice(0, 5);
    gameCardBody = `
      <div style="font-size:13px;font-weight:700;color:var(--fg);">⚡ ${esc(sp.sprint.title)}</div>
      <div style="font-size:12px;color:var(--muted);">Старт: ${esc(sp.sprint.started_at)} • Приз: ${esc(sp.sprint.prize || "—")}</div>
      <div class="table-wrap"><table class="v3-table">
        <thead><tr><th>Сотрудник</th><th class="ctr">За игру</th><th>Статус</th></tr></thead>
        <tbody>${topRows.map((r) => `<tr>
          <td class="name-strong">${esc(r.name)}</td>
          <td class="ctr"><span class="badge ${r.won ? "good" : (r.delta > 0 ? "ok" : "muted")}">+${r.delta}</span></td>
          <td style="font-size:11.8px;">${esc(r.status_text)}</td>
        </tr>`).join("")}</tbody>
      </table></div>
      <div class="card-toolbar-group">
        <button class="btn-ghost-pill" style="padding:6px 12px;font-size:12px;" onclick="openPreviewPng('sprint')">${appleIco("picture")} PNG-карточка</button>
        <button class="btn-ghost-pill" style="padding:6px 12px;font-size:12px;" onclick="sendMotTg('sprint', 'sprint')">${TG_ICON_SVG} Итоги в TG</button>
        <button class="btn-ghost-pill" style="padding:6px 12px;font-size:12px;" onclick="switchView('tools', 'sprint')">Управление →</button>
      </div>`;
  } else {
    gameCardBody = `
      <div style="font-size:12.5px;color:var(--muted);line-height:1.45;">
        Сейчас игра смены не запущена. Выберите быстрый формат или крутаните рулетку дня — программа подберёт цель и текст анонса в рабочий чат.
      </div>
      <div class="card-toolbar-group" style="flex-wrap:wrap;">
        ${presets.slice(0, 4).map((pr, idx) => `<button class="btn-ghost-pill" style="padding:6px 11px;font-size:12px;" onclick="applySprintPresetAndOpen(${idx})">${esc((pr.emoji || "⚡") + " " + pr.btn_label)}</button>`).join("")}
      </div>
      <div class="card-toolbar-group">
        <button class="btn-primary-pill" style="padding:7px 14px;font-size:12.5px;" onclick="spinRouletteAndOpen()">${appleIco("dice")} Крутить рулетку дня</button>
        <button class="btn-ghost-pill" style="padding:7px 12px;font-size:12.5px;" onclick="switchView('tools', 'sprint')">Все 8 игр →</button>
      </div>`;
  }

  const gameCard = `<section class="glass-card" style="gap:10px;">
    <div class="shift-card-hdr">
      <div class="name-strong" style="font-size:15px;">🎮 Игра смены</div>
      <span class="badge ${spActive ? "good" : "muted"}">${spActive ? "Активна" : "Готово к старту"}</span>
    </div>
    ${gameCardBody}
  </section>`;

  const focusCard = `<section class="glass-card" style="gap:10px;">
    <div class="shift-card-hdr">
      <div class="name-strong" style="font-size:15px;">🎯 Фокус смены для админа</div>
      <button class="kpi-link" style="margin-top:0;" onclick="switchView('tools', 'race')">Полная шпаргалка →</button>
    </div>
    ${focusSvcs.length ? `<div style="font-size:11.5px;font-weight:700;color:var(--muted);text-transform:uppercase;letter-spacing:0.04em;">Какие допы предлагать гостям сегодня</div>
      <div class="shift-focus-list">${focusSvcs.map((s) => `<div class="shift-focus-row">
        <div>
          <div class="name-strong">${esc(s.name)}</div>
          <div style="font-size:11.2px;color:var(--muted);">${s.price > 0 ? fmtRub(s.price) + " • " : ""}${esc(s.status_clean || "Точка роста")}</div>
        </div>
        ${s.potential_rub > 0 ? `<span class="badge ok">+${fmtRub(s.potential_rub)}</span>` : `<span class="badge warn">Фокус</span>`}
      </div>`).join("")}</div>` : `<div style="font-size:12.2px;color:var(--muted);">Загрузите свежий .xls — здесь появятся 3 доп. услуги с максимальным потенциалом.</div>`}
    ${focusMasters.length ? `<div style="font-size:11.5px;font-weight:700;color:var(--muted);text-transform:uppercase;letter-spacing:0.04em;margin-top:2px;">Кого поддержать на смене</div>
      <div class="shift-focus-list">${focusMasters.map((m) => `<div class="shift-focus-row">
        <div>
          <div class="name-strong">${esc(m.name)}</div>
          <div style="font-size:11.2px;color:var(--muted);">${esc(m.hint)}</div>
        </div>
        ${m.kpd != null ? `<span class="badge bad">${m.kpd.toFixed(2)}</span>` : `<span class="badge warn">0 допов</span>`}
      </div>`).join("")}</div>` : ""}
  </section>`;

  return `${hero}
    ${updBanner}
    <section class="glass-card">${pulseStrip}</section>
    <div class="shift-grid-2">${ncCard}${revCard}</div>
    <div class="shift-grid-2">${gameCard}${focusCard}</div>`;
}

async function addShiftNewClient() {
  const master = document.getElementById("sh-nc-master")?.value || "";
  if (!master) return showToast("Сначала загрузите .xls или выберите мастера", true);
  const note = document.getElementById("sh-nc-note")?.value || "";
  const date = document.getElementById("sh-nc-date")?.value || "";
  const time = document.getElementById("sh-nc-time")?.value || "";
  try {
    const r = await apiPost("/api/new-clients/add", { master, date, time, note });
    if (!r.ok) return showToast(r.error || "Ошибка записи", true);
    showToast(`+1 новый клиент записан для ${master} (${r.entry.time})!`);
    await refreshState();
  } catch (e) { showToast(e.message, true); }
}

async function decrementShiftNewClient() {
  const master = document.getElementById("sh-nc-master")?.value || "";
  if (!master) return showToast("Выберите мастера", true);
  try {
    const r = await apiPost("/api/new-clients/decrement", { master });
    if (!r.ok) return showToast(r.error || "Нет записей для отката", true);
    showToast(`−1 новый клиент откачен у ${master}`);
    await refreshState();
  } catch (e) { showToast(e.message, true); }
}

async function deleteNewClientEntry(id) {
  try {
    const r = await apiPost("/api/new-clients/delete", { id });
    if (r.ok) showToast(`Запись удалена${r.master ? " (" + r.master + " −1)" : ""}`);
    await refreshState();
    if (document.getElementById("info-modal")?.classList.contains("open") &&
        (document.getElementById("info-modal-title")?.textContent || "").includes("новых клиентов")) {
      openNewClientsLogModal();
    }
  } catch (e) { showToast(e.message, true); }
}

async function syncNewClientsFromLog() {
  if (!confirm("Пересчитать всю колонку «Новых» в таблице КПД строго по фактическому журналу за этот период?")) return;
  try {
    await apiPost("/api/new-clients/sync-from-log", {});
    showToast("Колонка «Новых» синхронизирована с журналом!");
    await refreshState();
    openNewClientsLogModal();
  } catch (e) { showToast(e.message, true); }
}

function openNewClientsLogModal() {
  const nc = (STATE.shift || {}).new_clients || { entries: [], by_master: [], month_total: 0, table_total: 0, has_mismatch: false };
  const entries = nc.entries || [];
  const byM = (nc.by_master || []).filter((r) => r.log_count > 0 || r.table_count > 0);
  const fmtD = (iso) => (iso && iso.length === 10 && iso[4] === "-") ? `${iso.slice(8, 10)}.${iso.slice(5, 7)}.${iso.slice(0, 4)}` : (iso || "—");

  const sumHtml = byM.length ? `<div class="table-wrap" style="margin-bottom:12px;"><table class="v3-table">
    <thead><tr><th>Мастер</th><th class="ctr">По журналу</th><th class="ctr">В таблице КПД</th><th class="ctr">Сверка</th></tr></thead>
    <tbody>${byM.map((r) => `<tr>
      <td class="name-strong">${esc(r.master)}</td>
      <td class="ctr">${r.log_count}</td>
      <td class="ctr">${r.table_count}</td>
      <td class="ctr"><span class="badge ${r.mismatch ? "warn" : "good"}">${r.mismatch ? "Расхождение" : "Совпадает ✓"}</span></td>
    </tr>`).join("")}</tbody>
  </table></div>` : "";

  const logHtml = entries.length
    ? `<div class="table-wrap" style="max-height:42vh;overflow-y:auto;"><table class="v3-table">
        <thead><tr><th class="ctr">Дата</th><th class="ctr">Время</th><th>Мастер</th><th>Заметка / Сверка с YCLIENTS</th><th class="ctr"></th></tr></thead>
        <tbody>${entries.map((e) => `<tr>
          <td class="ctr" style="color:var(--muted);font-size:12px;">${esc(fmtD(e.date))}</td>
          <td class="ctr"><span class="shift-time-pill">${esc(e.time || "—")}</span></td>
          <td class="name-strong">${esc(e.master)}</td>
          <td style="font-size:12px;color:var(--muted);">${esc(e.note || "—")}</td>
          <td class="ctr"><button class="btn-ghost-pill" style="padding:3px 8px;font-size:11px;" onclick="deleteNewClientEntry('${esc(e.id)}')">✕</button></td>
        </tr>`).join("")}</tbody>
      </table></div>`
    : `<div class="empty-state"><h3>Журнал новых клиентов пуст</h3><p>Фиксируйте фактических новых гостей на вкладке «Смена» — здесь соберётся таблица с датой и временем для сверки с YCLIENTS.</p></div>`;

  document.getElementById("info-modal-title").textContent = `📜 Журнал фактических новых клиентов — ${STATE.selected_period || "месяц"} (${entries.length} шт.)`;
  document.getElementById("info-modal-body").innerHTML = `${sumHtml}${logHtml}`;
  document.getElementById("info-modal-foot").innerHTML = `
    <div class="card-toolbar-group">
      ${nc.has_mismatch ? `<button class="btn-primary-pill" onclick="syncNewClientsFromLog()" data-tip="Выровнять таблицу КПД|Заменит значения в колонке «Новых» точными цифрами из этого журнала.">↻ Синхронизировать с таблицей КПД</button>` : ""}
    </div>
    <button class="btn-ghost-pill" onclick="closeModal('info-modal')">Закрыть</button>`;
  openModal("info-modal");
}

async function addShiftReview() {
  const person = document.getElementById("sh-rev-person")?.value || "";
  const platform = document.getElementById("sh-rev-plat")?.value || "Яндекс";
  const comment = document.getElementById("sh-rev-comm")?.value || "";
  if (!person) return showToast("Выберите сотрудника", true);
  try {
    await apiPost("/api/reviews/add", { person, platform, comment, date: (STATE.shift || {}).today_iso || "" });
    showToast(`+1 отзыв 5★ записан для ${person}!`);
    await refreshState();
  } catch (e) { showToast(e.message, true); }
}

async function decrementShiftReview() {
  const person = document.getElementById("sh-rev-person")?.value || "";
  if (!person) return showToast("Выберите сотрудника", true);
  try {
    const r = await apiPost("/api/reviews/decrement", { person });
    if (!r.ok) return showToast(r.error || "У сотрудника нет отзывов за этот период", true);
    showToast(`−1 отзыв откачен у ${person}`);
    await refreshState();
  } catch (e) { showToast(e.message, true); }
}

async function setShiftDate(isoDate, reopenEveningModal = false) {
  try {
    const r = await apiPost("/api/shift/set-date", { date: isoDate || "" });
    if (!r.ok) return showToast(r.error || "Не удалось изменить дату смены", true);
    await refreshState();
    if (reopenEveningModal) openShiftEveningModal();
  } catch (e) { showToast(e.message, true); }
}

function openShiftEveningModal() {
  const sh = STATE.shift || {};
  const sp = (STATE.motivation || {}).sprint;
  const hasGame = !!(sp && sp.active);
  const isYest = sh.today_iso && sh.today_iso === sh.calendar_yesterday_iso;
  const isTod = sh.today_iso && sh.today_iso === sh.calendar_today_iso;

  document.getElementById("info-modal-title").textContent = `🌙 Итог смены — ${sh.today_label || "сегодня"}`;
  document.getElementById("info-modal-body").innerHTML = `
    <div style="display:flex;flex-direction:column;gap:11px;">
      <div class="card-toolbar" style="flex-wrap:wrap;gap:8px;">
        <div style="display:flex;align-items:center;gap:6px;flex-wrap:wrap;">
          <span style="font-size:12px;color:var(--muted);font-weight:600;">Дата смены:</span>
          <input class="v3-input" type="date" id="shift-ev-date" value="${esc(sh.today_iso || "")}" onchange="setShiftDate(this.value, true)" style="width:142px;padding:5px 9px;font-size:12px;" />
          <button class="tool-chip ${isYest ? "active" : ""}" onclick="setShiftDate('${esc(sh.calendar_yesterday_iso || "")}', true)">Вчера (${esc((sh.calendar_yesterday_label || "").slice(0, 5))})</button>
          <button class="tool-chip ${isTod ? "active" : ""}" onclick="setShiftDate('${esc(sh.calendar_today_iso || "")}', true)">Сегодня (${esc((sh.calendar_today_label || "").slice(0, 5))})</button>
        </div>
        ${hasGame ? `<label style="display:flex;align-items:center;gap:7px;font-size:12.2px;font-weight:600;cursor:pointer;">
          <input type="checkbox" id="shift-ev-with-png" checked />
          <span>Прикрепить PNG-карточку игры</span>
        </label>` : ""}
      </div>
      <textarea class="v3-textarea" id="shift-evening-txt" style="min-height:255px;">${esc(sh.evening_summary_text || "")}</textarea>
    </div>`;
  document.getElementById("info-modal-foot").innerHTML = `
    <div class="card-toolbar-group">
      <button class="btn-primary-pill" onclick="sendShiftEveningTg()">${TG_ICON_SVG} Отправить в рабочий чат</button>
      <button class="btn-ghost-pill" onclick="copyText(document.getElementById('shift-evening-txt').value)">📋 Копировать</button>
      ${hasGame ? `<button class="btn-ghost-pill" onclick="openPreviewPng('sprint')">${appleIco("picture")} Предпросмотр PNG</button>` : ""}
    </div>
    <button class="btn-ghost-pill" onclick="closeModal('info-modal')">Закрыть</button>`;
  openModal("info-modal");
}

async function sendShiftEveningTg() {
  const text = (document.getElementById("shift-evening-txt")?.value || "").trim();
  if (!text) return showToast("Текст пуст", true);
  const withGamePng = !!document.getElementById("shift-ev-with-png")?.checked;
  try {
    const r = await apiPost("/api/shift/send-evening", { text, with_game_png: withGamePng });
    if (r.ok) {
      closeModal("info-modal");
      showToast(withGamePng ? "Итоги смены + PNG игры отправлены в рабочий чат!" : "Итоги смены отправлены в рабочий чат Telegram!");
    } else {
      showToast(r.error || "Ошибка отправки", true);
    }
  } catch (e) { showToast(e.message, true); }
}

function applySprintPresetAndOpen(idx) {
  applySprintPreset(idx);
  switchView("tools", "sprint");
}

async function spinRouletteAndOpen() {
  switchView("tools", "sprint");
  await spinRoulette();
}

/* ==========================================================================
   VIEW 2: МОТИВАЦИЯ (with Silvex Segmented Pill Bar!)
   ========================================================================== */
function renderReportsView() {
  const mot = STATE.motivation;
  const tools = STATE.tools;
  const hero = renderHero(
    esc(STATE.pulse.thermo_label),
    "Сводки и отчёты",
    `<button class="btn-primary-pill" onclick="loadLatestXls()" data-tip="Обновить .xls|Подхватывает самую свежую выгрузку YCLIENTS из «Загрузок» и пересчитывает все доски.">${appleIco("bolt")} Обновить .xls</button>`,
    `<button class="btn-ghost-pill" onclick="openShelfAnalysisModal()" data-tip="Разбор полки (.xls)|Загружает кастомный отчёт «Анализ продаж товаров»: отделяет косметику от кофе и сертификатов, считает ассортимент и бренды.">${appleIco("bag")} Разбор полки (.xls)</button>`
  );

  const tabs = [
    ["addons", "Доска допов"],
    ["goods", "Товары и полка"],
    ["growth", "Точки роста"],
    ["reviews", "Отзывы 5★"],
    ["personal", "Личные (+₽)" + (getAccessInfo().can_director ? "" : " 🔒")],
    ["pace_net", "Темп и сеть"],
  ];

  const segBar = `<div class="segmented-bar">
    ${tabs.map(([id, lbl]) => `<button class="seg-pill ${REPORT_SUBTAB === id ? "active" : ""}" onclick="setReportSubtab('${id}')">${lbl}</button>`).join("")}
  </div>`;

  let bodyHtml = "";
  if (REPORT_SUBTAB === "addons") bodyHtml = renderMotAddons(mot.addons);
  else if (REPORT_SUBTAB === "goods") bodyHtml = renderMotGoods(mot.goods);
  else if (REPORT_SUBTAB === "growth") bodyHtml = renderMotGrowth(mot.growth);
  else if (REPORT_SUBTAB === "reviews") bodyHtml = renderMotReviews(mot.reviews);
  else if (REPORT_SUBTAB === "personal") bodyHtml = renderToolPersonal(tools.personal || []);
  else if (REPORT_SUBTAB === "pace_net") bodyHtml = renderReportPaceNet(tools.pace, tools.battle);

  return `${hero}
    <section class="glass-card">
      ${segBar}
      ${bodyHtml}
    </section>`;
}

function renderMotAddons(b) {
  if (!b) return `<div class="empty-state"><h3>Нет данных</h3><p>Нажмите «⚡ Обновить .xls» выше.</p></div>`;
  const lead = b.rows && b.rows[0] ? b.rows[0] : null;
  return `
    <div class="kpi-strip">
      <div class="kpi-cell">
        <div class="kpi-lbl">Заруба месяца</div>
        <div class="kpi-val" style="font-size:17px;">${esc((b.challenge || {}).title || "Доп. услуги")}</div>
        <div class="kpi-sub">Услуг в зачёте: ${(b.challenge || {}).services_count || (b.addon_services || []).length || 0}</div>
      </div>
      <div class="kpi-cell">
        <div class="kpi-lbl">Итого допов</div>
        <div class="kpi-val">${b.total_dopy} шт.</div>
        <div class="kpi-sub">${fmtRub(b.total_dopy_sum)} • конв. ${(b.salon_pct_dopy * 100).toFixed(1)}%</div>
      </div>
      <div class="kpi-cell">
        <div class="kpi-lbl">Лидер зарубы</div>
        <div class="kpi-val" style="color:var(--good)">${lead ? esc(lead.master) : "—"}</div>
        <div class="kpi-sub">${lead ? `${lead.total_dopy} шт. (${(lead.pct_dopy * 100).toFixed(1)}%)` : ""}</div>
      </div>
      <div class="kpi-cell">
        <div class="kpi-lbl">Быстрые действия</div>
        <div class="card-toolbar-group" style="margin-top:4px;">
          <button class="kpi-link" onclick="openPreviewPng('addons')">PNG рейтинг</button>
          <span style="color:var(--muted)">·</span>
          <button class="kpi-link" onclick="openPreviewPng('addons_detail')">PNG матрица</button>
        </div>
        <div class="card-toolbar-group" style="margin-top:4px;">
          <button class="kpi-link" onclick="copyMotText('addons')">Копировать</button>
          <span style="color:var(--muted)">·</span>
          <button class="kpi-link" onclick="exportExcel('addons', true)">Excel</button>
        </div>
      </div>
    </div>
    <div class="table-wrap"><table class="v3-table">
      <thead><tr><th class="ctr">#</th><th>Мастер</th><th class="ctr">Допов</th><th class="num">Сумма</th><th class="ctr">Конв. %</th><th class="num">Товары</th><th>Расшифровка</th></tr></thead>
      <tbody>
        ${(b.rows || []).map((r, i) => `<tr>
          <td class="ctr">${r.rank || "—"}</td>
          <td class="name-strong">${esc(r.master)}</td>
          <td class="ctr"><span class="badge ${i === 0 && r.total_dopy > 0 ? "good" : "ok"}">${r.total_dopy} шт.</span></td>
          <td class="num">${fmtRub(r.dopy_sum)}</td>
          <td class="ctr">${(r.pct_dopy * 100).toFixed(1)}%</td>
          <td class="num">${r.goods_sum > 0 ? fmtRub(r.goods_sum) : "—"}</td>
          <td style="font-size:12px;color:var(--muted)">${esc(r.breakdown_text || "—")}</td>
        </tr>`).join("")}
      </tbody>
    </table></div>
    <div class="card-toolbar">
      <div class="card-toolbar-group">
        <button class="btn-primary-pill" onclick="sendMotTg('addons', 'addons')" data-tip="Отправить в рабочий чат|Публикует рейтинг допов и брендированную PNG-карточку в рабочий чат Telegram.">${TG_ICON_SVG} В рабочий чат (+PNG)</button>
        <button class="btn-ghost-pill" onclick="openPreviewPng('addons_detail')" data-tip="PNG детализация|Матрица «Мастер × Каждая услуга» с подсветкой нулей — удобно для доски в стаффе.">${appleIco("picture")} PNG детализация</button>
        <button class="btn-ghost-pill" onclick="copyMotText('addons')" data-tip="Скопировать текст|Копирует готовую текстовую сводку по допам в буфер обмена.">📋 Скопировать текст</button>
        <button class="btn-ghost-pill" onclick="openChallengeConfigModal()" data-tip="Настроить зарубу месяца|Выбор пресета услуг, название, приз, база расчёта % и постер анонса старта.">${appleIco("settings")} Настроить зарубу</button>
      </div>
      <button class="btn-excel-pill" onclick="exportExcel('addons', true)" data-tip="Выгрузить допы в Excel|Сохраняет сводку и полную матрицу доп. услуг в файл .xlsx.">${EXCEL_ICON_SVG} Выгрузить в Excel</button>
    </div>`;
}

function renderMotGoods(gb) {
  if (!gb) return `<div class="empty-state"><h3>Нет данных</h3><p>Загрузите выгрузку .xls.</p></div>`;
  return `
    <div class="kpi-strip">
      <div class="kpi-cell">
        <div class="kpi-lbl">Продажи косметики</div>
        <div class="kpi-val">${fmtRub(gb.total_goods_sum)}</div>
        <div class="kpi-sub">${gb.total_goods_qty} шт. • ср. ${fmtRub(gb.salon_avg_item)}</div>
      </div>
      <div class="kpi-cell">
        <div class="kpi-lbl">КПД продаж салона</div>
        <div class="kpi-val" style="color:var(--good)">${Math.round(gb.salon_sales_kpd || 0)} ₽/г.</div>
        <div class="kpi-sub">Средние продажи на 1 гостя</div>
      </div>
      <div class="kpi-cell">
        <div class="kpi-lbl">Лидер полки</div>
        <div class="kpi-val">${gb.leader_sum ? esc(gb.leader_sum.master) : "—"}</div>
        <div class="kpi-sub">${gb.leader_sum ? fmtRub(gb.leader_sum.goods_sum) : "Нет продаж"}</div>
      </div>
      <div class="kpi-cell">
        <div class="kpi-lbl">Кастомная выгрузка</div>
        <div class="kpi-sub">Ассортимент по сотрудникам и брендам</div>
        <button class="kpi-link" onclick="openShelfAnalysisModal()">Открыть «Разбор полки (.xls)» →</button>
      </div>
    </div>
    <div class="table-wrap"><table class="v3-table">
      <thead><tr><th class="ctr">#</th><th>Мастер</th><th class="num">Продажи</th><th class="num">КПД прод.</th><th class="ctr">Шт.</th><th class="ctr">Доля</th><th>Статус</th></tr></thead>
      <tbody>
        ${(gb.rows || []).map((r, i) => `<tr>
          <td class="ctr">${i + 1}</td>
          <td class="name-strong">${esc(r.master)}</td>
          <td class="num">${fmtRub(r.goods_sum)}</td>
          <td class="num"><span class="badge ${r.sales_kpd > 0 ? "ok" : "muted"}">${Math.round(r.sales_kpd || 0)} ₽/г.</span></td>
          <td class="ctr">${r.goods_qty}</td>
          <td class="ctr">${Math.round((r.share_pct || 0) * 100)}%</td>
          <td style="color:var(--muted)">${esc(r.status_text)}</td>
        </tr>`).join("")}
      </tbody>
    </table></div>
    <div class="card-toolbar">
      <div class="card-toolbar-group">
        <button class="btn-primary-pill" onclick="sendMotTg('goods', 'goods')" data-tip="Отправить сводку товаров|Публикует рейтинг продаж косметики и PNG-таблицу в рабочий чат.">${TG_ICON_SVG} В рабочий чат (+PNG)</button>
        <button class="btn-ghost-pill" onclick="openPreviewPng('goods')" data-tip="PNG для доски|Открывает предпросмотр карточки продаж косметики с копированием Ctrl+C.">${appleIco("picture")} PNG для доски</button>
        <button class="btn-ghost-pill" onclick="copyMotText('goods')" data-tip="Копировать сводку|Копирует рейтинг продаж товаров и КПД продаж (₽/гость) в буфер обмена.">📋 Копировать</button>
      </div>
      <div class="card-toolbar-group">
        <button class="btn-ghost-pill" onclick="openShelfAnalysisModal()" data-tip="Разбор полки (.xls)|Открывает кастомную выгрузку товаров с разбивкой по сотрудникам и брендам.">${appleIco("bag")} Разбор полки (.xls)</button>
        <button class="btn-excel-pill" onclick="exportExcel('goods', true)" data-tip="Выгрузить товары в Excel|Сохраняет таблицу продаж косметики и прогресс планов в .xlsx.">${EXCEL_ICON_SVG} Выгрузить в Excel</button>
      </div>
    </div>`;
}

function renderMotGrowth(dg) {
  if (!dg) return `<div class="empty-state"><h3>Нет данных</h3><p>Загрузите выгрузку .xls.</p></div>`;
  const stMap = { sleep: "bad", drop: "warn", gap: "ok", low: "warn", ok: "good" };
  return `
    <div class="kpi-strip">
      <div class="kpi-cell"><div class="kpi-lbl">Спят (0 продаж)</div><div class="kpi-val" style="color:var(--bad)">${dg.sleeping_count}</div><div class="kpi-sub">Услуг без продаж</div></div>
      <div class="kpi-cell"><div class="kpi-lbl">Просели к прошл. мес.</div><div class="kpi-val" style="color:var(--warn)">${dg.dropped_count}</div><div class="kpi-sub">Падение объёма</div></div>
      <div class="kpi-cell"><div class="kpi-lbl">Разрыв в команде</div><div class="kpi-val" style="color:var(--accent-link)">${dg.gap_count}</div><div class="kpi-sub">Лидер делает, остальные нет</div></div>
      <div class="kpi-cell"><div class="kpi-lbl">Потенциал ТОП-3</div><div class="kpi-val" style="color:var(--good)">+${fmtRub(dg.top3_potential_rub)}</div><div class="kpi-sub">Реальный резерв выручки</div></div>
    </div>
    <div class="table-wrap"><table class="v3-table">
      <thead><tr><th>Статус</th><th>Услуга</th><th class="num">Цена</th><th class="ctr">Продаж</th><th class="ctr">Мастера</th><th>Лидер vs остальные</th><th class="num">Потенциал</th></tr></thead>
      <tbody>
        ${(dg.rows || []).map((r) => `<tr>
          <td><span class="badge ${stMap[r.status] || "muted"}">${esc(r.status_clean || r.status_label)}</span></td>
          <td class="name-strong">${esc(r.short_name || r.service)}</td>
          <td class="num">${fmtRub(r.price)}</td>
          <td class="ctr">${r.total_qty}</td>
          <td class="ctr">${r.selling_masters}/${r.active_masters}</td>
          <td style="font-size:12px;color:var(--muted)">${esc(r.leader_gap_text)}</td>
          <td class="num" style="font-weight:700;color:var(--good)">+${fmtRub(r.potential_rub)}</td>
        </tr>`).join("")}
      </tbody>
    </table></div>
    <div class="card-toolbar">
      <div class="card-toolbar-group">
        <button class="btn-primary-pill" onclick="sendMotTg('growth', 'growth')" data-tip="Отправить «Точки роста»|Отправляет пост с проседающими услугами и PNG-карточку потенциала в рабочий чат.">${TG_ICON_SVG} В рабочий чат (+PNG)</button>
        <button class="btn-ghost-pill" onclick="openPreviewPng('growth')" data-tip="PNG-карточка|Предпросмотр карточки с потенциалом в рублях по спящим и просевшим услугам.">${appleIco("picture")} PNG-карточка</button>
        <button class="btn-ghost-pill" onclick="copyMotText('growth')" data-tip="Скопировать текст|Копирует диагностику точек роста для чата или планёрки.">📋 Скопировать</button>
      </div>
      <button class="btn-excel-pill" onclick="exportExcel('growth', true)" data-tip="Выгрузить в Excel (2 листа)|Сохраняет таблицу потенциала и матрицу нулей по каждому мастеру.">${EXCEL_ICON_SVG} Выгрузить в Excel</button>
    </div>`;
}

function renderMotRace(rc) {
  if (!rc) return `<div class="empty-state"><h3>Нет данных</h3><p>Загрузите выгрузку .xls.</p></div>`;
  return `
    <div class="card-toolbar">
      <div class="card-toolbar-group">
        <span style="color:var(--muted);font-size:12.5px;">Стиль сводки:</span>
        <select class="select-pill" onchange="setMotOption('race_style', this.value)">
          <option value="drive" ${STATE.motivation.race_style === "drive" ? "selected" : ""}>Спортивный / драйвовый</option>
          <option value="support" ${STATE.motivation.race_style === "support" ? "selected" : ""}>Поддерживающий</option>
          <option value="finish" ${STATE.motivation.race_style === "finish" ? "selected" : ""}>Финишный / праздничный</option>
        </select>
      </div>
      <button class="btn-ghost-pill" onclick="saveCheckpoint()" data-tip="Зафиксировать чекпоинт|Запоминает текущие цифры допов и товаров, чтобы в следующей сводке показать прирост за последние дни.">📌 Зафиксировать чекпоинт</button>
    </div>
    <div class="dual-grid">
      <div style="display:flex;flex-direction:column;gap:8px;">
        <div class="name-strong">Пост-гонка для рабочего чата</div>
        <textarea class="v3-textarea" id="txt-race-team">${esc(rc.team_text || "")}</textarea>
        <div class="card-toolbar-group">
          <button class="btn-primary-pill" onclick="sendCustomTg('txt-race-team', 'work', 'addons')">${TG_ICON_SVG} В рабочий чат (+PNG)</button>
          <button class="btn-ghost-pill" onclick="copyText(document.getElementById('txt-race-team').value)">📋 Копировать</button>
        </div>
      </div>
      <div style="display:flex;flex-direction:column;gap:8px;">
        <div class="name-strong">Приватная шпаргалка админу на смену</div>
        <textarea class="v3-textarea" id="txt-race-admin">${esc(rc.admin_text || "")}</textarea>
        <div class="card-toolbar-group">
          <button class="btn-ghost-pill" onclick="sendCustomTg('txt-race-admin', 'admins', '')">${TG_ICON_SVG} Админам в личку</button>
          <button class="btn-ghost-pill" onclick="copyText(document.getElementById('txt-race-admin').value)">📋 Копировать</button>
        </div>
      </div>
    </div>`;
}

function renderMotReviews(rb) {
  const parts = STATE.motivation.reviews_participants || [];
  const plats = STATE.motivation.reviews_platforms || ["Яндекс", "2ГИС", "Google", "YCLIENTS"];
  return `
    <div class="card-toolbar">
      <div class="card-toolbar-group">
        <select class="select-pill" id="rev-person">${parts.map((n) => `<option value="${esc(n)}">${esc(n)}</option>`).join("")}</select>
        <select class="select-pill" id="rev-plat">${plats.map((p) => `<option value="${esc(p)}">${esc(p)}</option>`).join("")}</select>
        <input class="v3-input" id="rev-comm" placeholder="Заметка (опц.)" style="width:180px;" />
        <button class="btn-primary-pill" onclick="addQuickReview()" data-tip="Записать отзыв 5★|Мгновенно добавляет +1 отзыв выбранному мастеру или администратору и пересчитывает рейтинг.">${appleIco("star")} +1 Отзыв</button>
        <button class="btn-ghost-pill" onclick="decrementReview()" data-tip="Откатить отзыв|Удаляет последний записанный отзыв выбранного сотрудника за текущий период.">−1</button>
      </div>
      <div class="card-toolbar-group">
        <button class="kpi-link" style="margin-top:0;" onclick="switchView('services', 'bonuses')" data-tip="Бонус за 1 отзыв 5★|Настроить сумму выплаты за каждый отзыв в разделе «Услуги и КПД → Премии и планы».">${(STATE.reviews_bonus_per || 0) > 0 ? "Бонус: " + fmtRub(STATE.reviews_bonus_per) + " →" : "Бонус за отзыв →"}</button>
        <div class="badge ok">Всего: ${rb ? rb.total_reviews : 0} шт.</div>
      </div>
    </div>
    <div class="table-wrap"><table class="v3-table">
      <thead><tr><th class="ctr">#</th><th>Сотрудник</th><th class="ctr">Роль</th><th class="ctr">Всего</th><th class="ctr">Яндекс</th><th class="ctr">2ГИС</th><th class="num">Бонус</th></tr></thead>
      <tbody>
        ${((rb && rb.rows) || []).map((r, i) => `<tr>
          <td class="ctr">${r.rank || "—"}</td>
          <td class="name-strong">${esc(r.name)}</td>
          <td class="ctr"><span class="badge ${r.role === "admin" ? "ok" : "muted"}">${esc(r.role_label)}</span></td>
          <td class="ctr"><span class="badge ${i === 0 && r.total > 0 ? "good" : "muted"}">${r.total} шт.</span></td>
          <td class="ctr">${r.yandex}</td>
          <td class="ctr">${r.dgis}</td>
          <td class="num">${r.bonus_rub > 0 ? fmtRub(r.bonus_rub) : "—"}</td>
        </tr>`).join("")}
      </tbody>
    </table></div>
    <div class="card-toolbar">
      <div class="card-toolbar-group">
        <button class="btn-primary-pill" onclick="sendMotTg('reviews', 'reviews')" data-tip="Отправить рейтинг отзывов|Публикует рейтинг отзывов (мастера + админы) и PNG-таблицу в рабочий чат.">${TG_ICON_SVG} В рабочий чат (+PNG)</button>
        <button class="btn-ghost-pill" onclick="openPreviewPng('reviews')" data-tip="PNG-рейтинг отзывов|Открывает предпросмотр карточки отзывов с копированием Ctrl+C.">${appleIco("picture")} PNG-рейтинг</button>
        <button class="btn-ghost-pill" onclick="copyMotText('reviews')" data-tip="Копировать текст|Копирует сводку отзывов по площадкам в буфер обмена.">📋 Копировать</button>
        <button class="btn-ghost-pill" onclick="openReviewsLogModal()" data-tip="Журнал всех отзывов|Список всех записанных отзывов за месяц с датой, заметкой и возможностью удалить ошибочную запись.">${appleIco("scroll")} Журнал (${(STATE.reviews_log || []).length})</button>
      </div>
      <button class="btn-excel-pill" onclick="exportExcel('reviews', true)" data-tip="Выгрузить отзывы в Excel|Сохраняет рейтинг и подробный журнал всех отзывов в .xlsx.">${EXCEL_ICON_SVG} Выгрузить в Excel</button>
    </div>`;
}

function renderMotSprint(sp) {
  const presets = STATE.motivation.sprint_presets || [];
  let activeTbl = `<div class="empty-state"><h3>Нет активной игры смены</h3><p>Выберите игру выше или нажмите <b>🎲 Крутить рулетку</b>, затем «Зафиксировать старт».</p></div>`;
  if (sp && sp.active) {
    activeTbl = `<div class="card-toolbar">
      <div class="name-strong">⚡ Активна игра: ${esc(sp.sprint.title)} • Старт ${esc(sp.sprint.started_at)} • Приз: ${esc(sp.sprint.prize || "—")}</div>
      <div class="card-toolbar-group">
        <button class="btn-ghost-pill" onclick="openPreviewPng('sprint')">${appleIco("picture")} PNG-карточка</button>
        <button class="btn-ghost-pill" onclick="sendMotTg('sprint', 'sprint')">${TG_ICON_SVG} Итоги в TG</button>
        <button class="btn-ghost-pill" onclick="finishSprint()">✓ В архив</button>
      </div>
    </div>
    <div class="table-wrap"><table class="v3-table">
      <thead><tr><th class="ctr">#</th><th>Сотрудник</th><th class="ctr">На старте</th><th class="ctr">Сейчас</th><th class="ctr">За игру</th><th>Статус</th></tr></thead>
      <tbody>
        ${(sp.rows || []).map((r, i) => `<tr>
          <td class="ctr">${r.delta > 0 ? i + 1 : "—"}</td>
          <td class="name-strong">${esc(r.name)}</td>
          <td class="ctr">${r.start_val}</td>
          <td class="ctr">${r.now_val}</td>
          <td class="ctr"><span class="badge ${r.won ? "good" : (r.delta > 0 ? "ok" : "muted")}">+${r.delta}</span></td>
          <td>${esc(r.status_text)}</td>
        </tr>`).join("")}
      </tbody>
    </table></div>`;
  }

  const metricOpts = [
    ["dopy_qty", "Доп. услуги (шт.)"],
    ["dopy_sum", "Сумма допов (₽)"],
    ["goods_qty", "Товары с витрины (шт.)"],
    ["goods_sum", "Сумма товаров (₽)"],
    ["reviews_qty", "Отзывы 5★ (шт.)"],
    ["selected_services", "Конкретная услуга (воск / точка роста)"],
  ];

  return `
    <div class="card-toolbar">
      <div class="section-subhdr">Готовые игры смены (клик — подставить условия)</div>
      <button class="btn-primary-pill" onclick="spinRoulette()" data-tip="Рулетка дня|Случайно выбирает игру смены с акцентом на спящие услуги из «Точек роста».">${appleIco("dice")} Крутить рулетку дня</button>
    </div>
    <div class="games-preset-grid">
      ${presets.map((pr, idx) => `<button class="game-preset-card ${SPRINT_DRAFT.title === pr.title ? "active" : ""}" onclick="applySprintPreset(${idx})" data-tip="${esc(pr.title + '|' + (pr.note || pr.tagline || ''))}">
        <span class="game-preset-name"><span>${esc(pr.emoji || "⚡")}</span><span>${esc(pr.btn_label)}</span></span>
        <span class="game-preset-tag">${esc(pr.tagline || pr.note || "")}</span>
      </button>`).join("")}
    </div>
    <div class="form-grid-3">
      <div class="form-field"><label>Название игры</label><input class="v3-input" id="sp-title" value="${esc(SPRINT_DRAFT.title)}" /></div>
      <div class="form-field"><label>Приз</label><input class="v3-input" id="sp-prize" value="${esc(SPRINT_DRAFT.prize)}" /></div>
      <div class="form-field"><label>Цель / порог (шт. или ₽, 0 для гонки)</label><input class="v3-input" id="sp-target" value="${esc(SPRINT_DRAFT.target)}" /></div>
      <div class="form-field"><label>Формат игры</label>
        <select class="select-pill" id="sp-mode" style="width:100%;">
          <option value="easy_personal" ${SPRINT_DRAFT.mode === "easy_personal" ? "selected" : ""}>Личный порог («сделал N → забрал приз»)</option>
          <option value="easy_team" ${SPRINT_DRAFT.mode === "easy_team" ? "selected" : ""}>Командный замес (общая цель смены)</option>
          <option value="race" ${SPRINT_DRAFT.mode === "race" ? "selected" : ""}>Блиц-гонка (победитель забирает всё)</option>
        </select>
      </div>
      <div class="form-field"><label>Что считаем (метрика)</label>
        <select class="select-pill" id="sp-metric" style="width:100%;" onchange="SPRINT_DRAFT.metric = this.value">
          ${metricOpts.map(([mv, ml]) => `<option value="${mv}" ${SPRINT_DRAFT.metric === mv ? "selected" : ""}>${ml}</option>`).join("")}
        </select>
      </div>
      <div class="form-field"><label>Комментарий / срок (для поста в TG)</label><input class="v3-input" id="sp-note" value="${esc(SPRINT_DRAFT.note || "")}" placeholder="Только сегодня (за смену)" /></div>
    </div>
    <div class="card-toolbar-group">
      <button class="btn-primary-pill" onclick="startSprint(false)">⚡ Зафиксировать старт</button>
      <button class="btn-ghost-pill" onclick="startSprint(true)">${TG_ICON_SVG} Старт + Анонс в TG</button>
    </div>
    ${activeTbl}`;
}

/* ==========================================================================
   VIEW 3: ЗАЕЗДЫ МЕСЯЦА
   ========================================================================== */
function renderRacesView() {
  const rd = STATE.red_races.data;
  const hero = renderHero(
    "4 параллельных зачёта («и», а не «или»)",
    "Заезды месяца",
    `<button class="btn-primary-pill" onclick="browseFile('occupancy')" data-tip="Заполненность (.xls)|Автоматически заполняет смены барберов, взвешенную загрузку салона (%) для админов и часы простоя.">${appleIco("calendar")} Заполненность (.xls)</button>`,
    `<button class="btn-ghost-pill" onclick="browseFile('sales', true)" data-tip="Ассортимент (.xls)|Подсчитывает разные позиции косметики по каждому барберу (без сертификатов и кофе) из кастомной выгрузки.">${appleIco("bag")} Ассортимент (.xls)</button>
     <button class="btn-ghost-pill" onclick="openPreviewPng('red_monday')" data-tip="PNG-таблица заездов|Понедельничный срез всех 4 зачётов и Командного котла в виде PNG.">${appleIco("picture")} PNG-таблица</button>`
  );

  if (!rd) return `${hero}<section class="glass-card"><div class="empty-state"><h3>Нет загруженной выгрузки</h3><p>Перейдите на «Отчёт и КПД» и подхватите свежий .xls.</p></div></section>`;

  const sal = rd.salon;
  const adm = rd.admins;
  const pot = rd.team_pot;

  const seg = `<div class="segmented-bar">
    <button class="seg-pill ${RACE_SUBTAB === "monday" ? "active" : ""}" onclick="setRaceSubtab('monday')">Понедельничная таблица</button>
    <button class="seg-pill ${RACE_SUBTAB === "summary" ? "active" : ""}" onclick="setRaceSubtab('summary')">Итоги месяца (7 блоков)${getAccessInfo().can_director ? "" : " 🔒"}</button>
    <button class="seg-pill ${RACE_SUBTAB === "announce" ? "active" : ""}" onclick="setRaceSubtab('announce')">Анонс старта</button>
    <button class="seg-pill ${RACE_SUBTAB === "config" ? "active" : ""}" onclick="setRaceSubtab('config')">Параметры и смены</button>
  </div>`;

  let inner = "";
  if (RACE_SUBTAB === "monday") {
    inner = `
      <div class="kpi-strip">
        <div class="kpi-cell"><div class="kpi-lbl">КПД команды</div><div class="kpi-val">${sal.kpd.toFixed(2)}</div><div class="kpi-sub">План ≥ ${rd.config.kpd_plan.toFixed(1)}</div></div>
        <div class="kpi-cell"><div class="kpi-lbl">% Премиалок</div><div class="kpi-val">${sal.prem_pct.toFixed(1)}%</div><div class="kpi-sub">${sal.prem_cnt} шт.</div></div>
        <div class="kpi-cell"><div class="kpi-lbl">Заезд 4 · Админы</div><div class="kpi-val" style="color:${adm.done ? "var(--good)" : "var(--fg)"}">${adm.load_pct != null ? adm.load_pct.toFixed(1) + "%" : "—"}</div><div class="kpi-sub">${esc((adm.names || []).join(", ") || "Загрузите «Заполненность»")}</div></div>
        <div class="kpi-cell"><div class="kpi-lbl">Командный котёл</div><div class="kpi-val" style="color:${pot.unlocked ? "var(--good)" : "var(--warn)"}">${pot.unlocked ? "ОТКРЫТ!" : (pot.revenue_actual != null ? fmtRub(pot.revenue_actual) : "В процессе")}</div><div class="kpi-sub">${pot.revenue_actual != null ? `Цель: ${fmtRub(pot.revenue_target)} • ` : ""}Чек ${fmtRub(pot.avg_check_actual)}</div></div>
      </div>
      <div class="table-wrap"><table class="v3-table">
        <thead><tr><th>Барбер</th><th class="ctr">КПД</th><th class="ctr">Премиалки</th><th class="num">Полка</th><th class="ctr">Смены</th><th class="ctr">Заполн.</th><th class="ctr">Ассорт.</th><th>Призы / статус</th></tr></thead>
        <tbody>
          ${(rd.rows || []).map((r) => `<tr>
            <td class="name-strong">${esc(r.master)}</td>
            <td class="ctr"><span class="badge ${!r.eligible ? "bad" : (r.kpd >= rd.config.kpd_min_first ? "good" : "ok")}">${r.completed > 0 ? r.kpd.toFixed(2) : "—"}</span></td>
            <td class="ctr">${r.prem_pct.toFixed(1)}% (${r.prem_cnt})</td>
            <td class="num">${fmtRub(r.goods_sum)}</td>
            <td class="ctr">${r.shifts || "—"}</td>
            <td class="ctr">${r.occ_pct != null ? r.occ_pct.toFixed(1) + "%" : "—"}</td>
            <td class="ctr">${r.skus || "—"}</td>
            <td>${!r.eligible ? `<span class="badge bad">${esc(r.disq_reason)}</span>` : (r.total_prize > 0 ? `<span class="badge good">+${fmtRub(r.total_prize)}</span>` : `<span style="color:var(--muted)">в игре</span>`)}</td>
          </tr>`).join("")}
        </tbody>
      </table></div>
      <div class="card-toolbar">
        <div class="card-toolbar-group">
          <button class="btn-primary-pill" onclick="sendRedMondayTg()">${TG_ICON_SVG} Пост + PNG в TG</button>
          <button class="btn-ghost-pill" onclick="openPreviewPng('red_monday')">${appleIco("picture")} PNG-таблица</button>
          <button class="btn-ghost-pill" onclick="copyText(STATE.red_races.monday_text, 'Понедельничный срез скопирован')">📋 Копировать</button>
        </div>
      </div>`;
  } else if (RACE_SUBTAB === "config") {
    inner = renderRacesConfigTab(rd);
  } else if (RACE_SUBTAB === "summary" && !getAccessInfo().can_director) {
    inner = renderPinLockGate("Итоги месяца (7 блоков)", "director");
  } else {
    const isSum = RACE_SUBTAB === "summary";
    const taId = isSum ? "txt-red-sum" : "txt-red-ann";
    const val = isSum ? STATE.red_races.summary_text : STATE.red_races.announce_text;
    inner = `
      <textarea class="v3-textarea" id="${taId}" style="min-height:330px;">${esc(val)}</textarea>
      <div class="card-toolbar">
        <div class="card-toolbar-group">
          <button class="btn-primary-pill" onclick="sendCustomTg('${taId}', 'work', '')">${TG_ICON_SVG} Отправить в Telegram</button>
          <button class="btn-ghost-pill" onclick="exportDocx('${isSum ? "summary" : "announce"}', '${taId}')">📄 Сохранить в Word (.docx)</button>
          <button class="btn-ghost-pill" onclick="copyText(document.getElementById('${taId}').value)">📋 Копировать</button>
        </div>
      </div>`;
  }

  return `${hero}<section class="glass-card">${seg}${inner}</section>`;
}

/* ==========================================================================
   VIEW 4: ДИНАМИКА ЗА ГОД (Interactive SVG Bar Chart)
   ========================================================================== */
function renderYearlyView() {
  if (!getAccessInfo().can_director) {
    const heroLock = renderHero("Конфиденциальная годовая статистика и листы выручки мастеров", "Динамика за год", `<button class="btn-primary-pill" onclick="focusPinUnlockInput()">🔑 Ввести PIN-код</button>`, "");
    return `${heroLock}<section class="glass-card">${renderPinLockGate("Динамика за год", "director")}</section>`;
  }
  const rows = STATE.yearly || [];
  const mar = (STATE.tools || {}).marathon;
  const hero = renderHero(
    `Сохранённых месяцев в истории: ${rows.length}`,
    "Динамика за год",
    `<button class="btn-excel-pill" onclick="exportExcel('yearly', true)" data-tip="Выгрузить год в Excel|Сохраняет всю годовую историю по месяцам и мастерам в книгу .xlsx.">${EXCEL_ICON_SVG} Выгрузить в Excel</button>`,
    `<button class="btn-ghost-pill" onclick="importYearlyFromXlsx()" data-tip="Собрать из .xlsx|Сканирует папку «Отчеты» и подтягивает старые готовые Excel-отчёты КПД в годовую историю.">📂 Собрать из .xlsx</button>`
    + (mar ? ` <button class="btn-ghost-pill" onclick="openPreviewPng('marathon')" data-tip="PNG марафона|Карточка сводного марафона за 2–3 месяца для рабочего чата.">🏆 PNG марафона</button>` : "")
  );

  const seg = `<div class="segmented-bar">
    <button class="seg-pill ${YEARLY_SUBTAB === "chart" ? "active" : ""}" onclick="setYearlySubtab('chart')">График по месяцам</button>
    <button class="seg-pill ${YEARLY_SUBTAB === "marathon" ? "active" : ""}" onclick="setYearlySubtab('marathon')">Марафон 2–3 мес.</button>
  </div>`;

  let body = "";
  if (YEARLY_SUBTAB === "marathon") {
    if (!mar) {
      body = `<div class="empty-state"><h3>Марафон пока недоступен</h3><p>Сформируйте хотя бы один месячный отчёт, чтобы запустить сводный марафон.</p></div>`;
    } else {
      body = `
        <div class="card-toolbar">
          <div class="name-strong">🏆 ${esc(mar.title)} (${esc(mar.periods_label)}) • Приз: ${esc(mar.prize)}</div>
          <div class="card-toolbar-group">
            <select class="select-pill" onchange="setMarathonMetric(this.value)">
              <option value="total_sum" ${mar.metric === "total_sum" ? "selected" : ""}>Допы + Товары (₽)</option>
              <option value="dopy_sum" ${mar.metric === "dopy_sum" ? "selected" : ""}>Сумма допов (₽)</option>
              <option value="total_dopy" ${mar.metric === "total_dopy" ? "selected" : ""}>Кол-во допов (шт.)</option>
              <option value="goods_sum" ${mar.metric === "goods_sum" ? "selected" : ""}>Косметика (₽)</option>
              <option value="avg_kpd" ${mar.metric === "avg_kpd" ? "selected" : ""}>Средний КПД</option>
            </select>
            <button class="btn-primary-pill" onclick="openPreviewPng('marathon')">🖼 PNG марафона</button>
            <button class="btn-ghost-pill" onclick="copyText(STATE.tools.marathon.text, 'Марафон скопирован')">📋 Копировать</button>
          </div>
        </div>
        <div class="table-wrap"><table class="v3-table">
          <thead><tr><th class="ctr">#</th><th>Мастер</th><th class="ctr">Мес.</th><th class="num">Итог</th><th>Разбивка по месяцам</th></tr></thead>
          <tbody>${(mar.rows || []).map((r) => `<tr>
            <td class="ctr">${r.rank || "—"}</td>
            <td class="name-strong">${esc(r.master)}</td>
            <td class="ctr">${r.months}</td>
            <td class="num"><span class="badge ${r.rank === 1 ? "good" : "ok"}">${esc(r.score_disp)}</span></td>
            <td style="font-size:12px;color:var(--muted)">${esc(r.breakdown)}</td>
          </tr>`).join("")}</tbody>
        </table></div>`;
    }
  } else {
    let chartSvg = `<div class="empty-state"><h3>История пока пуста</h3><p>Сформируйте первый отчёт Excel на вкладке «Отчёт и КПД» — месяц автоматически запишется в историю.</p></div>`;
    if (rows.length) {
      const W = 820, H = 180, padL = 36, padR = 16, padT = 22, padB = 28;
      const maxK = Math.max(1.8, ...rows.map((r) => r.kpd || 0));
      const step = (W - padL - padR) / rows.length;
      const barW = Math.min(46, Math.max(18, step * 0.54));
      const bars = rows.map((r, i) => {
        const h = Math.max(4, ((r.kpd || 0) / maxK) * (H - padT - padB));
        const x = padL + i * step + (step - barW) / 2;
        const y = H - padB - h;
        return `<g>
          <rect x="${x.toFixed(1)}" y="${y.toFixed(1)}" width="${barW.toFixed(1)}" height="${h.toFixed(1)}" rx="7" fill="url(#v3BarGrad)" />
          <text x="${(x + barW / 2).toFixed(1)}" y="${(y - 6).toFixed(1)}" text-anchor="middle" fill="var(--fg)" font-size="11" font-weight="700">${r.kpd.toFixed(2)}</text>
          <text x="${(x + barW / 2).toFixed(1)}" y="${H - 8}" text-anchor="middle" fill="var(--muted)" font-size="11">${esc(r.short_label)}</text>
        </g>`;
      }).join("");
      chartSvg = `<div class="chart-box"><svg viewBox="0 0 ${W} ${H}" width="100%" height="100%">
        <defs><linearGradient id="v3BarGrad" x1="0" y1="0" x2="0" y2="1"><stop offset="0%" stop-color="#5D7BFF"/><stop offset="100%" stop-color="#3757FF"/></linearGradient></defs>
        ${bars}
      </svg></div>`;
    }
    body = `
      <div class="name-strong">Динамика среднего КПД салона по месяцам</div>
      ${chartSvg}
      ${rows.length ? `<div class="table-wrap"><table class="v3-table">
        <thead><tr><th>Период</th><th class="ctr">КПД ср.</th><th class="num">Допы (₽)</th><th class="num">Товары (₽)</th><th class="ctr">Возвращ.</th><th class="ctr">Мастеров</th></tr></thead>
        <tbody>
          ${rows.map((r) => `<tr>
            <td class="name-strong">${esc(r.period)}</td>
            <td class="ctr"><span class="badge ${r.kpd >= STATE.thresholds.kpd_good ? "good" : (r.kpd < STATE.thresholds.kpd_min ? "bad" : "ok")}">${r.kpd.toFixed(2)}</span></td>
            <td class="num">${fmtRub(r.dopy_sum)}</td>
            <td class="num">${fmtRub(r.goods_sum)}</td>
            <td class="ctr">${r.ret_pct != null ? Math.round(r.ret_pct) + "%" : "—"}</td>
            <td class="ctr">${r.masters_cnt}</td>
          </tr>`).join("")}
        </tbody>
      </table></div>` : ""}`;
  }

  return `${hero}<section class="glass-card">${seg}${body}</section>`;
}

/* ==========================================================================
   VIEW 5: НАСТРОЙКИ
   ========================================================================== */
/* ==========================================================================
   VIEW 5: УСЛУГИ И КПД (ПОЛНЫЙ РЕДАКТОР КАТАЛОГА)
   ========================================================================== */
function _ensureSvcDraft() {
  if (!SVC_DRAFT) {
    SVC_DRAFT = (STATE.services_catalog || []).map((s) => ({ ...s }));
  }
  return SVC_DRAFT;
}

function renderServicesView() {
  if (!getAccessInfo().can_director) {
    const heroLock = renderHero("Каталог услуг, пороги KPI и формулы премий", "Услуги и КПД", `<button class="btn-primary-pill" onclick="focusPinUnlockInput()">🔑 Ввести PIN-код</button>`, "");
    return `${heroLock}<section class="glass-card">${renderPinLockGate("Услуги и КПД", "director")}</section>`;
  }
  const list = _ensureSvcDraft();
  const unk = STATE.unknown_services || [];
  const sf = STATE.settings_full || {};
  const isBonuses = SVC_SUBTAB === "bonuses";
  const isRules = SVC_SUBTAB === "rules";
  const aliasCnt = Object.keys(sf.service_aliases || {}).length;
  const ignCnt = (sf.ignored_services || []).length;

  const hero = isBonuses
    ? renderHero(
        "Пороги КПД и возвращаемости, формулы листа «Премии» в Excel и бонус за отзывы",
        "Услуги и КПД",
        `<button class="btn-ghost-pill" id="btn-save-svc-bonuses" onclick="saveBonusesSettings()" data-tip="Сохранить нормы и премии|Загорается при изменении любого порога или формулы премии.">${appleIco("check")} Сохранить нормы и премии</button>`,
        ""
      )
    : isRules
      ? renderHero(
          `Алиасов: ${aliasCnt} • Игнорируемых услуг: ${ignCnt}`,
          "Услуги и КПД",
          `<button class="btn-primary-pill" onclick="saveServiceRules()" data-tip="Перечитать выгрузку|Применяет правила алиасов и исключений и пересчитывает текущий .xls.">${appleIco("check")} Применить правила</button>`,
          ""
        )
      : renderHero(
          `Всего услуг в каталоге: ${list.length}`,
          "Услуги и КПД",
          `<button class="btn-ghost-pill ${_isSvcCatalogDirty() ? "btn-save-dirty" : ""}" id="btn-save-svc-catalog" onclick="saveServicesCatalog()" data-tip="Сохранить каталог|Загорается при редактировании названия, категории, веса КПД, допов или цены.">${appleIco("check")} Сохранить каталог</button>`,
          `<button class="btn-ghost-pill" onclick="addNewServiceRow()" data-tip="Добавить услугу|Добавляет новую строку в каталог услуг.">+ Добавить услугу</button>
           ${unk.length ? `<button class="btn-ghost-pill" onclick="quickAddUnknownServices()" data-tip="Импорт новых услуг из .xls|Добавляет ${unk.length} новых услуг из текущего файла динамики.">⚡ Подтянуть из .xls (${unk.length})</button>` : ""}
           <button class="btn-ghost-pill" onclick="resetServicesDefault()" data-tip="Сброс каталога|Восстанавливает стандартный набор услуг и коэффициентов по умолчанию.">↺ По умолчанию</button>`
        );

  const mainSeg = `<div class="segmented-bar">
    <button class="seg-pill ${!isBonuses && !isRules ? "active" : ""}" onclick="setSvcSubtab('catalog')">Каталог услуг (${list.length})</button>
    <button class="seg-pill ${isBonuses ? "active" : ""}" onclick="setSvcSubtab('bonuses')">Нормы и премии</button>
    <button class="seg-pill ${isRules ? "active" : ""}" onclick="setSvcSubtab('rules')">Алиасы и игнор</button>
  </div>`;

  if (isBonuses) {
    return `${hero}
      <section class="glass-card">
        ${mainSeg}
        ${renderSetBonuses(sf)}
      </section>`;
  }

  if (isRules) {
    return `${hero}
      <section class="glass-card">
        ${mainSeg}
        ${renderServiceRulesTab(sf, list)}
      </section>`;
  }

  const q = SVC_SEARCH.trim().toLowerCase();
  const filtered = list
    .map((s, idx) => ({ s, idx }))
    .filter(({ s }) => (SVC_CAT_FILTER === "all" || s.category === SVC_CAT_FILTER) && (!q || String(s.name || "").toLowerCase().includes(q)));

  const cnts = {
    all: list.length,
    main: list.filter((x) => x.category === "main").length,
    complex: list.filter((x) => x.category === "complex").length,
    addon: list.filter((x) => x.category === "addon").length,
  };

  return `${hero}
    <section class="glass-card">
      <div class="card-toolbar">
        ${mainSeg}
        <input class="v3-input" id="svc-search-in" value="${esc(SVC_SEARCH)}" placeholder="🔍 Поиск услуги..." style="width:230px;" oninput="onSvcSearch(this.value)" />
      </div>
      <div class="card-toolbar-group">
        <button class="tool-chip ${SVC_CAT_FILTER === "all" ? "active" : ""}" onclick="setSvcCat('all')">Все (${cnts.all})</button>
        <button class="tool-chip ${SVC_CAT_FILTER === "main" ? "active" : ""}" onclick="setSvcCat('main')">Основные (${cnts.main})</button>
        <button class="tool-chip ${SVC_CAT_FILTER === "complex" ? "active" : ""}" onclick="setSvcCat('complex')">Комплексы (${cnts.complex})</button>
        <button class="tool-chip ${SVC_CAT_FILTER === "addon" ? "active" : ""}" onclick="setSvcCat('addon')">Доп. услуги (${cnts.addon})</button>
      </div>
      <div class="table-wrap" style="max-height:445px;overflow-y:auto;">
        <table class="v3-table">
          <thead>
            <tr>
              <th>Название услуги (как в YCLIENTS)</th>
              <th class="ctr">Категория</th>
              <th class="ctr">В КПД</th>
              <th class="ctr">Вес КПД</th>
              <th class="ctr">Допов (шт.)</th>
              <th class="ctr">Цена (₽)</th>
              <th class="ctr"></th>
            </tr>
          </thead>
          <tbody>
            ${filtered.map(({ s, idx }) => `<tr>
              <td><input class="svc-input-name" value="${esc(s.name)}" oninput="updateSvcDraft(${idx}, 'name', this.value, this)" onchange="updateSvcDraft(${idx}, 'name', this.value, this)" /></td>
              <td class="ctr">
                <select class="svc-select" onchange="updateSvcDraft(${idx}, 'category', this.value, this)">
                  <option value="main" ${s.category === "main" ? "selected" : ""}>Основная</option>
                  <option value="complex" ${s.category === "complex" ? "selected" : ""}>Комплекс</option>
                  <option value="addon" ${s.category === "addon" ? "selected" : ""}>Доп. услуга</option>
                </select>
              </td>
              <td class="ctr"><input type="checkbox" ${s.include_in_kpd !== false ? "checked" : ""} onchange="updateSvcDraft(${idx}, 'include_in_kpd', this.checked, this)" /></td>
              <td class="ctr"><input class="svc-input-sm" value="${s.kpi_weight ?? 1}" oninput="updateSvcDraft(${idx}, 'kpi_weight', this.value, this)" onchange="updateSvcDraft(${idx}, 'kpi_weight', this.value, this)" /></td>
              <td class="ctr"><input class="svc-input-sm" value="${s.dopy_count ?? 0}" oninput="updateSvcDraft(${idx}, 'dopy_count', this.value, this)" onchange="updateSvcDraft(${idx}, 'dopy_count', this.value, this)" /></td>
              <td class="ctr"><input class="svc-input-sm" value="${s.price ?? 0}" oninput="updateSvcDraft(${idx}, 'price', this.value, this)" onchange="updateSvcDraft(${idx}, 'price', this.value, this)" /></td>
              <td class="ctr"><button class="btn-ghost-pill" style="padding:4px 8px;font-size:11px;" onclick="deleteSvcRow(${idx})" data-tip="Удалить услугу из каталога">✕</button></td>
            </tr>`).join("")}
          </tbody>
        </table>
      </div>
    </section>`;
}

function setSvcCat(c) { SVC_CAT_FILTER = c; renderActiveView(); }
function onSvcSearch(v) { SVC_SEARCH = v; renderActiveView(); const el = document.getElementById("svc-search-in"); if (el) { el.focus(); el.setSelectionRange(v.length, v.length); } }
function _isSvcCatalogDirty() {
  if (!SVC_DRAFT) return false;
  const orig = (STATE && STATE.services_catalog) ? STATE.services_catalog : [];
  if (SVC_DRAFT.length !== orig.length) return true;
  for (let i = 0; i < SVC_DRAFT.length; i++) {
    const a = SVC_DRAFT[i] || {};
    const b = orig[i] || {};
    if (String(a.name || "").trim() !== String(b.name || "").trim()) return true;
    if (String(a.category || "main") !== String(b.category || "main")) return true;
    if ((a.include_in_kpd !== false) !== (b.include_in_kpd !== false)) return true;
    if (Number(a.kpi_weight ?? 1) !== Number(b.kpi_weight ?? 1)) return true;
    if (Number(a.dopy_count ?? 0) !== Number(b.dopy_count ?? 0)) return true;
    if (Number(a.price ?? 0) !== Number(b.price ?? 0)) return true;
  }
  return false;
}

function syncSvcCatalogSaveBtn() {
  const btn = document.getElementById("btn-save-svc-catalog");
  if (btn) btn.classList.toggle("btn-save-dirty", _isSvcCatalogDirty());
}

function updateSvcDraft(idx, field, val, el) {
  const list = _ensureSvcDraft();
  if (!list[idx]) return;
  if (field === "include_in_kpd") list[idx][field] = !!val;
  else if (field === "kpi_weight" || field === "dopy_count" || field === "price") {
    list[idx][field] = Number(String(val || 0).replace(/\s+/g, "").replace(",", ".")) || 0;
  } else {
    list[idx][field] = String(val || "");
  }
  if (el) {
    const orig = ((STATE && STATE.services_catalog) || [])[idx];
    let changed = !orig;
    if (orig) {
      if (field === "include_in_kpd") changed = (list[idx][field] !== false) !== (orig[field] !== false);
      else if (field === "kpi_weight" || field === "dopy_count" || field === "price") changed = Number(list[idx][field]) !== Number(orig[field] ?? (field === "kpi_weight" ? 1 : 0));
      else changed = String(list[idx][field] || "").trim() !== String(orig[field] || "").trim();
    }
    el.classList.toggle("input-dirty", changed);
  }
  syncSvcCatalogSaveBtn();
}
function addNewServiceRow() {
  const list = _ensureSvcDraft();
  list.unshift({ name: "Новая доп. услуга", category: "addon", include_in_kpd: true, kpi_weight: 1, dopy_count: 1, price: 500 });
  SVC_CAT_FILTER = "all";
  SVC_SEARCH = "";
  renderActiveView();
}
function deleteSvcRow(idx) {
  const list = _ensureSvcDraft();
  list.splice(idx, 1);
  renderActiveView();
}
async function saveServicesCatalog() {
  try {
    const r = await apiPost("/api/services/save", { services: _ensureSvcDraft() });
    SVC_DRAFT = null;
    showToast(`Каталог сохранён (${r.count} услуг)!`);
    await refreshState();
  } catch (e) { showToast(e.message, true); }
}
async function quickAddUnknownServices() {
  try {
    const r = await apiPost("/api/services/add-unknown", {});
    SVC_DRAFT = null;
    showToast(r.added > 0 ? `Добавлено новых услуг в каталог: ${r.added}` : "Новых услуг не найдено");
    await refreshState();
  } catch (e) { showToast(e.message, true); }
}
async function resetServicesDefault() {
  if (!confirm("Сбросить каталог услуг и цен к заводским настройкам?")) return;
  try {
    await apiPost("/api/services/reset-default", {});
    SVC_DRAFT = null;
    showToast("Каталог восстановлен по умолчанию");
    await refreshState();
  } catch (e) { showToast(e.message, true); }
}

function renderServiceRulesTab(sf, catalogList) {
  const aliases = Object.entries(sf.service_aliases || {});
  const ignored = sf.ignored_services || [];
  const catNames = (catalogList || []).map((s) => s.name).filter(Boolean);
  return `
    <div style="display:flex;flex-direction:column;gap:12px;">
      <div class="section-subhdr">1. Алиасы (переименования услуг из YCLIENTS)</div>
      <div style="font-size:12px;color:var(--muted);">Если услугу в YCLIENTS переименовали, свяжите старое название с актуальным из каталога — статистика объединится автоматически.</div>
      <div style="display:flex;gap:8px;flex-wrap:wrap;">
        <input class="v3-input" id="alias-old" placeholder="Старое название в .xls" style="flex:1;min-width:210px;" />
        <input class="v3-input" id="alias-new" list="svc-cat-datalist" placeholder="Актуальное название из каталога" style="flex:1;min-width:210px;" />
        <datalist id="svc-cat-datalist">${catNames.map((n) => `<option value="${esc(n)}"></option>`).join("")}</datalist>
        <button class="btn-primary-pill" style="padding:8px 16px;" onclick="addServiceAlias()">+ Добавить алиас</button>
      </div>
      <div class="table-wrap" style="max-height:220px;overflow-y:auto;"><table class="v3-table">
        <thead><tr><th>Название в выгрузке YCLIENTS</th><th>Объединять с услугой из каталога</th><th class="ctr"></th></tr></thead>
        <tbody>
          ${aliases.length ? aliases.map(([k, v]) => `<tr>
            <td style="color:var(--muted);">${esc(k)}</td>
            <td class="name-strong">→ ${esc(v)}</td>
            <td class="ctr"><button class="btn-ghost-pill" style="padding:4px 9px;font-size:11px;" data-key="${esc(k)}" onclick="removeServiceAlias(this.dataset.key)">Удалить</button></td>
          </tr>`).join("") : `<tr><td colspan="3" style="text-align:center;color:var(--muted);padding:14px;">Пользовательских алиасов пока нет.</td></tr>`}
        </tbody>
      </table></div>
    </div>

    <div style="border-top:1px solid var(--border-subtle);padding-top:14px;display:flex;flex-direction:column;gap:10px;">
      <div class="section-subhdr">2. Игнорируемые услуги (полностью пропускаются при разборе .xls)</div>
      <div style="font-size:12px;color:var(--muted);">Служебные позиции вроде «Чаевые» или «Сертификат» не попадают в КПД и не вызывают предупреждение о новых услугах.</div>
      <div style="display:flex;gap:8px;flex-wrap:wrap;">
        <input class="v3-input" id="ign-new-name" placeholder="Название услуги для пропуска (напр. Чаевые)" style="width:310px;" />
        <button class="btn-primary-pill" style="padding:8px 16px;" onclick="addIgnoredService()">+ Игнорировать</button>
      </div>
      <div class="chip-list">
        ${ignored.length ? ignored.map((nm) => `<span class="excl-chip">${esc(nm)} <button data-name="${esc(nm)}" onclick="removeIgnoredService(this.dataset.name)" title="Убрать из игнора">✕</button></span>`).join("") : `<span style="color:var(--muted);">Список игнорируемых услуг пуст.</span>`}
      </div>
    </div>`;
}

async function addServiceAlias() {
  const oldN = (document.getElementById("alias-old")?.value || "").trim();
  const newN = (document.getElementById("alias-new")?.value || "").trim();
  if (!oldN || !newN) return showToast("Заполните оба поля алиаса", true);
  const cur = { ...((STATE.settings_full || {}).service_aliases || {}) };
  cur[oldN] = newN;
  try {
    await apiPost("/api/services/rules/save", { service_aliases: cur });
    showToast(`Алиас добавлен: «${oldN}» → «${newN}»`);
    await refreshState();
  } catch (e) { showToast(e.message, true); }
}

async function removeServiceAlias(oldN) {
  const cur = { ...((STATE.settings_full || {}).service_aliases || {}) };
  delete cur[oldN];
  try {
    await apiPost("/api/services/rules/save", { service_aliases: cur });
    showToast(`Алиас «${oldN}» удалён`);
    await refreshState();
  } catch (e) { showToast(e.message, true); }
}

async function addIgnoredService() {
  const nm = (document.getElementById("ign-new-name")?.value || "").trim();
  if (!nm) return;
  const cur = [...((STATE.settings_full || {}).ignored_services || [])];
  if (!cur.includes(nm)) cur.push(nm);
  try {
    await apiPost("/api/services/rules/save", { ignored_services: cur });
    showToast(`Услуга «${nm}» добавлена в игнор`);
    await refreshState();
  } catch (e) { showToast(e.message, true); }
}

async function removeIgnoredService(nm) {
  const cur = ((STATE.settings_full || {}).ignored_services || []).filter((x) => x !== nm);
  try {
    await apiPost("/api/services/rules/save", { ignored_services: cur });
    showToast(`Услуга «${nm}» убрана из игнора`);
    await refreshState();
  } catch (e) { showToast(e.message, true); }
}

async function saveServiceRules() {
  try {
    await apiPost("/api/services/rules/save", {
      service_aliases: (STATE.settings_full || {}).service_aliases || {},
      ignored_services: (STATE.settings_full || {}).ignored_services || [],
    });
    showToast("Правила применены и выгрузка пересчитана!");
    await refreshState();
  } catch (e) { showToast(e.message, true); }
}

/* ==========================================================================
   ЗАЕЗДЫ МЕСЯЦА — ВКЛАДКА 4: ПАРАМЕТРЫ И СМЕНЫ
   ========================================================================== */
function renderRacesConfigTab(rd) {
  const ed = STATE.red_races_edit || {};
  const pin = ed.period_inputs || {};
  const cfg = ed.config || rd.config || {};
  const masters = (rd.rows || []).map((r) => r.master);
  const shifts = pin.shifts || {};
  const skus = pin.skus || {};

  return `
    <div class="card-toolbar">
      <div class="name-strong">1. Данные за период «${esc(STATE.selected_period)}»</div>
      <button class="btn-ghost-pill" id="btn-save-red-races" onclick="saveRedRacesConfig()" data-tip="Сохранить параметры заездов|Загорается зелёным при изменении смен, ассортимента или правил.">✓ Сохранить и пересчитать</button>
    </div>
    <div class="form-grid">
      <div class="form-field"><label>Загрузка филиала % (для Заезда 4 Админов)</label><input class="v3-input" id="rr-load" value="${pin.admin_load_pct != null ? pin.admin_load_pct : ""}" placeholder="Напр. 85.5" /></div>
      <div class="form-field"><label>Факт выручки (₽, пусто = авто из .xls)</label><input class="v3-input" id="rr-rev" value="${pin.revenue_override != null ? Math.round(pin.revenue_override) : ""}" placeholder="Напр. 1305000" /></div>
      <div class="form-field"><label>Комментарий месяца (блок 1 итогов)</label><input class="v3-input" id="rr-comm" value="${esc(pin.month_comment || "")}" placeholder="Опционально" /></div>
      <div class="form-field"><label>3 фокуса на следующий месяц (опц.)</label><input class="v3-input" id="rr-foc" value="${esc(pin.next_month_focus || "")}" placeholder="Опционально" /></div>
    </div>
    ${masters.length ? `<div class="table-wrap"><table class="v3-table">
      <thead><tr><th>Барбер</th><th class="ctr">Отработано смен (0 = норма)</th><th class="ctr">Ассортимент (разных поз. косметики)</th></tr></thead>
      <tbody>${masters.map((sn) => `<tr>
        <td class="name-strong">${esc(sn)}</td>
        <td class="ctr"><input class="cell-input js-rr-shift" data-master="${esc(sn)}" value="${shifts[sn] || ""}" placeholder="0" /></td>
        <td class="ctr"><input class="cell-input js-rr-sku" data-master="${esc(sn)}" value="${skus[sn] || ""}" placeholder="0" /></td>
      </tr>`).join("")}</tbody>
    </table></div>` : ""}
    <div style="border-top:1px solid var(--border-subtle);padding-top:12px;">
      <div class="name-strong" style="margin-bottom:8px;">2. Постоянные правила и призовой фонд заездов</div>
      <div class="form-grid-3">
        <div class="form-field"><label>Название гонки</label><input class="v3-input" id="rrc-title" value="${esc(cfg.race_title || "")}" /></div>
        <div class="form-field"><label>План КПД команды</label><input class="v3-input" id="rrc-kplan" value="${cfg.kpd_plan ?? 1.5}" /></div>
        <div class="form-field"><label>Мин. КПД для 1-го места</label><input class="v3-input" id="rrc-kfirst" value="${cfg.kpd_min_first ?? 1.5}" /></div>
        <div class="form-field"><label>Стоп-порог КПД (дисквал.)</label><input class="v3-input" id="rrc-kstop" value="${cfg.kpd_stop_min ?? 1.3}" /></div>
        <div class="form-field"><label>Мин. смен для 100% приза</label><input class="v3-input" id="rrc-shifts" value="${cfg.min_shifts_full_prize ?? 12}" /></div>
        <div class="form-field"><label>Мин. % Премиалок (1-е место)</label><input class="v3-input" id="rrc-prem1" value="${cfg.prem_min_first_pct ?? 15}" /></div>
        <div class="form-field"><label>Цель загрузки админов (%)</label><input class="v3-input" id="rrc-aload" value="${cfg.admin_load_target_pct ?? 85}" /></div>
        <div class="form-field"><label>Приз каждому админу (₽)</label><input class="v3-input" id="rrc-aprize" value="${cfg.admin_prize_each ?? 2000}" /></div>
        <div class="form-field"><label>Приз «Ассортимент» (₽)</label><input class="v3-input" id="rrc-assort" value="${cfg.assortment_prize ?? 2000}" /></div>
        <div class="form-field"><label>Котёл: цель выручки (₽)</label><input class="v3-input" id="rrc-potrev" value="${cfg.team_pot_revenue_target ?? 1500000}" /></div>
        <div class="form-field"><label>Котёл: цель ср. чека (₽)</label><input class="v3-input" id="rrc-potchk" value="${cfg.team_pot_avg_check_target ?? 2200}" /></div>
        <div class="form-field"><label>Сумма в командный котёл (₽)</label><input class="v3-input" id="rrc-potamt" value="${cfg.team_pot_amount ?? 15000}" /></div>
      </div>
    </div>`;
}

async function saveRedRacesConfig() {
  try {
    const shifts = {}, skus = {};
    document.querySelectorAll(".js-rr-shift").forEach((el) => { if (el.value.trim()) shifts[el.dataset.master] = el.value.trim(); });
    document.querySelectorAll(".js-rr-sku").forEach((el) => { if (el.value.trim()) skus[el.dataset.master] = el.value.trim(); });
    await apiPost("/api/red-races/save", {
      period_inputs: {
        admin_load_pct: document.getElementById("rr-load").value,
        revenue_override: document.getElementById("rr-rev").value,
        month_comment: document.getElementById("rr-comm").value,
        next_month_focus: document.getElementById("rr-foc").value,
        shifts, skus,
      },
      config: {
        race_title: document.getElementById("rrc-title").value,
        kpd_plan: document.getElementById("rrc-kplan").value,
        kpd_min_first: document.getElementById("rrc-kfirst").value,
        kpd_stop_min: document.getElementById("rrc-kstop").value,
        min_shifts_full_prize: document.getElementById("rrc-shifts").value,
        prem_min_first_pct: document.getElementById("rrc-prem1").value,
        admin_load_target_pct: document.getElementById("rrc-aload").value,
        admin_prize_each: document.getElementById("rrc-aprize").value,
        assortment_prize: document.getElementById("rrc-assort").value,
        team_pot_revenue_target: document.getElementById("rrc-potrev").value,
        team_pot_avg_check_target: document.getElementById("rrc-potchk").value,
        team_pot_amount: document.getElementById("rrc-potamt").value,
      },
    });
    showToast("Параметры «Заездов месяца» сохранены!");
    await refreshState();
  } catch (e) { showToast(e.message, true); }
}

/* ==========================================================================
   VIEW 6: НАСТРОЙКИ (ПОЛНЫЙ 5-ВКЛАДОЧНЫЙ ЦЕНТР УПРАВЛЕНИЯ)
   ========================================================================== */
function setSettingsSubtab(id) {
  if (id === SETTINGS_SUBTAB) return;
  _guardUnsavedBefore(() => { SETTINGS_SUBTAB = id; renderActiveView(); });
}

function renderSettingsView() {
  const sf = STATE.settings_full || {};
  const sec = sf.security || { pin_enabled: false, locked: false, unlocked: true };
  if (SETTINGS_SUBTAB === "bonuses") SETTINGS_SUBTAB = "general";
  const isAbout = SETTINGS_SUBTAB === "about";
  const isPinTab = SETTINGS_SUBTAB === "telegram" || SETTINGS_SUBTAB === "backups" || SETTINGS_SUBTAB === "exclusions";
  const isAccessTab = SETTINGS_SUBTAB === "access";
  const isTabLocked = isPinTab && !sec.can_owner;

  const primaryHeroBtn = isAbout
    ? `<button class="btn-primary-pill" onclick="checkGithubUpdates()" data-tip="Проверить обновления|Сверяет текущую версию с последним релизом на GitHub.">${appleIco("refresh")} Проверить обновления</button>`
    : isTabLocked
      ? `<button class="btn-primary-pill" onclick="focusPinUnlockInput()">🔓 Введите PIN Руководителя</button>`
      : isAccessTab
        ? (sec.pin_enabled && sec.role !== "admin"
            ? `<button class="btn-primary-pill" onclick="lockPinNow()">🔒 Вернуться в режим Админа</button>`
            : `<button class="btn-primary-pill" onclick="${sec.pin_enabled ? "openRoleUnlockModal()" : "openSetPinModal(false)"}">${sec.pin_enabled ? "🔑 Войти по PIN" : "🔒 Включить защиту ролей"}</button>`)
        : `<button class="btn-ghost-pill" id="btn-save-settings" onclick="saveCurrentSettingsTab()" data-tip="Сохранить изменения|Загорается зелёным при изменении настроек текущего раздела.">${appleIco("check")} Сохранить настройки</button>`;
  const secondaryHeroBtns = isAbout
    ? `<button class="btn-ghost-pill" onclick="installUpdateFromFile()" data-tip="Обновить из файла (.zip)|Выберите скачанный архив Analitika_YCLIENTS_v3.x.x.zip — программа сама сделает бэкап, обновит файлы и сохранит все .json-базы.">📦 Обновить из файла (.zip)</button>
       <button class="btn-ghost-pill" onclick="openVersionHistoryModal()" data-tip="История версий|Показывает список изменений по версиям программы.">${appleIco("scroll")} История версий</button>`
    : (sec.pin_enabled && !sec.locked && isPinTab)
      ? `<button class="btn-ghost-pill" onclick="lockPinNow()" data-tip="Заблокировать Telegram и Бэкапы|Снова закроет эти два раздела PIN-кодом.">🔒 Заблокировать</button>`
      : "";

  const hero = renderHero(
    isAbout ? `Версия v ${STATE.version} • Разработчик ${sf.developer_name || "Iman Yanturin"}` : (STATE.settings.tg_configured ? "Telegram-бот подключён ✓" : "Telegram-бот не настроен"),
    "Настройки",
    primaryHeroBtn,
    secondaryHeroBtns
  );

  const lockTag = sec.pin_enabled ? (sec.locked ? " 🔒" : " 🔓") : "";
  const tabs = [
    ["general", "Основные и бренд"],
    ["access", "Доступ и роли" + (sec.pin_enabled ? " 🔐" : "")],
    ["telegram", "Telegram и контакты" + lockTag],
    ["exclusions", "Сотрудники" + lockTag],
    ["backups", "Бэкапы" + lockTag],
    ["about", "О программе"],
  ];
  const seg = `<div class="segmented-bar">
    ${tabs.map(([id, lbl]) => `<button class="seg-pill ${SETTINGS_SUBTAB === id ? "active" : ""}" onclick="setSettingsSubtab('${id}')">${lbl}</button>`).join("")}
  </div>`;

  let body = "";
  if (SETTINGS_SUBTAB === "general") body = renderSetGeneral(sf);
  else if (SETTINGS_SUBTAB === "access") body = renderSetAccess(sf);
  else if (SETTINGS_SUBTAB === "telegram") body = renderSetTelegram(sf);
  else if (SETTINGS_SUBTAB === "exclusions") body = renderSetExclusions(sf);
  else if (SETTINGS_SUBTAB === "backups") body = renderSetBackups(sf);
  else if (SETTINGS_SUBTAB === "about") body = renderSetAbout(sf);

  return `${hero}<section class="glass-card">${seg}${body}</section>`;
}

function renderSetGeneral(sf) {
  const rs = sf.report_sheets || {};
  const br = sf.branding || {};
  const curWp = sf.liquid_wallpaper || STATE.liquid_wallpaper || "cobalt";
  const wpOpts = [
    ["cobalt", "Жидкий кобальт"],
    ["sunset", "Персиковый закат"],
    ["aurora", "Северное сияние"],
    ["obsidian", "Графит / Неон"],
    ["minimal", "Классика"],
  ];
  return `
    <div style="display:flex;flex-direction:column;gap:8px;padding-bottom:12px;border-bottom:1px solid var(--border-subtle);">
      <div style="display:flex;align-items:center;justify-content:space-between;gap:8px;">
        <div class="section-subhdr">Стиль Liquid Glass и живые обои (мгновенное переключение)</div>
        <span style="font-size:11.5px;color:var(--muted);">Командная палитра: Ctrl+K</span>
      </div>
      <div class="wp-swatch-grid">
        ${wpOpts.map(([id, lbl]) => `<button type="button" class="wp-swatch ${curWp === id ? "active" : ""}" onclick="setLiquidWallpaper('${id}')">
          <span class="wp-preview wp-${id}"></span>
          <span class="wp-label">${lbl}</span>
        </button>`).join("")}
      </div>
    </div>
    <div class="form-grid">
      <div class="form-field"><label>Название заведения</label><input class="v3-input" id="set-salon" value="${esc(sf.salon_name || "")}" placeholder="Например: RED" /></div>
      <div class="form-field"><label>Цветовая тема PNG-карточек</label>
        <select class="select-pill" id="set-brand" style="width:100%;">
          ${(sf.branding_presets || []).map((bp) => `<option value="${esc(bp.id)}" ${bp.id === br.preset ? "selected" : ""}>${esc(bp.label)}</option>`).join("")}
        </select>
      </div>
      <div class="form-field"><label>Слоган на полосе PNG-карточек (опц.)</label><input class="v3-input" id="set-tagline" value="${esc(br.tagline || "")}" placeholder="Например: Сильный сервис каждый день" /></div>
      <div class="form-field"><label>Логотип для PNG и листа А4</label>
        <div style="display:flex;gap:6px;">
          <input class="v3-input" id="set-logo" value="${esc(br.logo_path || "")}" placeholder="Не выбран" style="flex:1;" />
          <button class="btn-ghost-pill" style="padding:6px 12px;" onclick="pickBrandLogo()" data-tip="Выбрать файл логотипа (PNG/JPG)">📂</button>
        </div>
      </div>
      <div class="form-field" style="grid-column: 1 / -1;"><label>Папка «Загрузки» (откуда кнопка «Подхватить свежий .xls» ищет выгрузки YCLIENTS)</label>
        <div style="display:flex;gap:6px;">
          <input class="v3-input" id="set-dl-dir" value="${esc(sf.downloads_dir || "")}" placeholder="Автоопределение: ${esc(sf.effective_downloads_dir || "")}" style="flex:1;" />
          <button class="btn-ghost-pill" style="padding:6px 12px;" onclick="pickDownloadsDir()" data-tip="Выбрать папку «Загрузки»|Укажите вручную папку, куда браузер сохраняет файлы .xls на этом ПК (например, внутри OneDrive).">📂 Выбрать папку</button>
          ${sf.downloads_dir ? `<button class="btn-ghost-pill" style="padding:6px 11px;" onclick="resetDownloadsDir()" data-tip="Сбросить на автоопределение Windows">↺ Авто</button>` : ""}
        </div>
      </div>
    </div>
    <div style="border-top:1px solid var(--border-subtle);padding-top:12px;display:flex;flex-direction:column;gap:8px;">
      <div class="name-strong">Стартовый экран и состав итогового отчёта Excel (.xlsx)</div>
      <label style="display:flex;align-items:center;gap:8px;cursor:pointer;font-weight:600;"><input type="checkbox" id="set-start-shift" ${sf.start_on_shift_tab !== false ? "checked" : ""}/> Запускать программу сразу на вкладке «Смена» (если снять — откроется «Отчёт и КПД»)</label>
      <label style="display:flex;align-items:center;gap:8px;cursor:pointer;"><input type="checkbox" id="set-rs-sum" ${rs.include_summary_sheet !== false ? "checked" : ""}/> Лист «Сводка» (дашборд руководителя на 1 альбомную страницу А4 с диаграммой)</label>
      <label style="display:flex;align-items:center;gap:8px;cursor:pointer;"><input type="checkbox" id="set-rs-gr" ${rs.include_growth_sheet !== false ? "checked" : ""}/> Лист «Точки роста» (спящие и просевшие услуги с потенциалом в ₽)</label>
      <label style="display:flex;align-items:center;gap:8px;cursor:pointer;"><input type="checkbox" id="set-rs-rev" ${rs.include_reviews_sheet !== false ? "checked" : ""}/> Лист «Отзывы» (автоматически, если за месяц есть отзывы)</label>
      <label style="display:flex;align-items:center;gap:8px;cursor:pointer;"><input type="checkbox" id="set-rs-nc" ${rs.include_new_clients_sheet !== false ? "checked" : ""}/> Лист «Новые клиенты» (сводка и журнал фактических новых клиентов с датой и временем)</label>
    </div>`;
}

function getAccessInfo() {
  const a = (STATE && (STATE.access || (STATE.settings_full && STATE.settings_full.security))) || {};
  return {
    pin_enabled: !!a.pin_enabled,
    director_pin_enabled: !!a.director_pin_enabled,
    role: a.role || "owner",
    role_label: a.role_label || "Руководитель",
    can_director: a.can_director !== undefined ? !!a.can_director : true,
    can_owner: a.can_owner !== undefined ? !!a.can_owner : true,
    locked: !!a.locked,
  };
}

function renderPinLockGate(sectionTitle, minRole = "owner") {
  const isDir = minRole === "director";
  const whoTxt = isDir ? "Управляющему и Руководителю" : "только Руководителю";
  const descTxt = isDir
    ? "Этот раздел содержит конфиденциальные финансовые показатели (выручку, расчёт премий или прайс) и скрыт от роли «Администратор». Введите PIN Управляющего или Руководителя, чтобы открыть доступ."
    : "Токен Telegram-бота, контакты, бэкапы, филиалы и настройка PIN-кодов доступны только Руководителю. Введите главный PIN Руководителя.";
  return `
    <div class="pin-lock-card">
      <div class="pin-lock-ico">🔒</div>
      <div class="name-strong" style="font-size:16px;">Раздел «${esc(sectionTitle)}» доступен ${whoTxt}</div>
      <div style="font-size:12.5px;color:var(--muted);max-width:480px;">${descTxt}</div>
      <div class="pin-unlock-row">
        <input class="v3-input pin-input" type="password" id="pin-unlock-in" placeholder="••••" autocomplete="off" onkeydown="onPinUnlockKeydown(event)" />
        <button class="btn-primary-pill" onclick="unlockPinNow()">🔓 Войти по PIN</button>
      </div>
    </div>`;
}

function renderPinSecurityBar(sf) {
  const sec = (sf && sf.security) || getAccessInfo();
  return `
    <div class="pin-sec-bar">
      <div>
        <div class="name-strong" style="font-size:13px;">${sec.pin_enabled ? `🔐 Права доступа включены · Текущая роль: ${esc(sec.role_label)}` : "🔓 Защита ролей (PIN) выключена"}</div>
        <div style="font-size:11.6px;color:var(--muted);">Управляйте PIN-кодами Руководителя и Управляющего на вкладке «Настройки → Доступ и роли».</div>
      </div>
      <div class="card-toolbar-group">
        ${sec.pin_enabled ? `<button class="btn-ghost-pill" style="padding:6px 12px;font-size:12px;" onclick="lockPinNow()">🔒 В режим Админа</button>` : ""}
        <button class="btn-ghost-pill" style="padding:6px 12px;font-size:12px;" onclick="setSettingsSubtab('access')">⚙ Доступ и роли</button>
      </div>
    </div>`;
}

function renderSetAccess(sf) {
  const sec = (sf && sf.security) || getAccessInfo();
  const canEdit = sec.can_owner;
  const roleIcon = sec.role === "owner" ? "👑" : (sec.role === "director" ? "💼" : "📋");

  const matrix = [
    ["Смена (новые клиенты, отзывы 5★, игра смены, итог дня)", true, true, true],
    ["Отчёт и КПД (загрузка .xls, ввод завершённых/новых, сводка)", true, true, true],
    ["Сводки (Допы, Товары, Точки роста, Отзывы) и Инструменты (игры, Бинго, Термометр, А4)", true, true, true],
    ["Заезды месяца (понедельничная таблица, смены и ассортимент)", "Без выручки котла", true, true],
    ["Разбор 1-на-1 (личная выручка, ₽/смену, журнал бесед, PNG)", false, true, true],
    ["Сводки → Личные (+₽) и Симулятор «Что если»", false, true, true],
    ["Динамика за год (графики, марафон и годовой Excel по мастерам)", false, true, true],
    ["Заезды месяца → 7-блочные итоги и выручка Командного котла", false, true, true],
    ["Услуги и КПД (правка прайса, порогов KPI и формул премий)", false, true, true],
    ["Настройки → Telegram-бот, Контакты, Бэкапы, Сотрудники, Филиалы и смена PIN", false, false, true],
  ];
  const cell = (v) => v === true ? `<span class="role-matrix-ok">✅</span>` : (v === false ? `<span class="role-matrix-no">🔒</span>` : `<span style="font-size:11.5px;color:var(--muted);">${esc(v)}</span>`);

  return `
    <div class="inline-banner ${sec.pin_enabled ? "good" : ""}">
      ${sec.pin_enabled
        ? `🔐 Разграничение прав активно • Сейчас: <b>${roleIcon} ${esc(sec.role_label)}</b>. При следующем запуске программа автоматически откроется в режиме «📋 Администратор».`
        : `🔓 Сейчас открыт полный доступ без паролей. Установите главный PIN Руководителя ниже — и конфиденциальные разделы (включая «Разбор 1-на-1») автоматически закроются от роли «Администратор».`}
    </div>

    <div class="role-cards-grid">
      <div class="role-pin-card">
        <div class="name-strong" style="font-size:14px;">👑 PIN Руководителя (главный)</div>
        <div style="font-size:12px;color:var(--muted);line-height:1.45;">
          Полный доступ ко всем разделам, включая Telegram-бота, бэкапы, филиалы и настройку прав.
        </div>
        <div style="font-size:12px;font-weight:700;color:${sec.pin_enabled ? "var(--good)" : "var(--muted)"};">
          ${sec.pin_enabled ? "✓ Установлен и активен" : "Не установлен"}
        </div>
        <div class="card-toolbar-group" style="margin-top:4px;">
          ${!sec.pin_enabled
            ? `<button class="btn-primary-pill" style="padding:7px 14px;font-size:12px;" onclick="openSetPinModal(false)">🔒 Установить PIN Руководителя</button>`
            : canEdit
              ? `<button class="btn-ghost-pill" style="padding:6px 12px;font-size:12px;" onclick="openSetPinModal(true)">🔑 Сменить PIN</button>
                 <button class="btn-ghost-pill" style="padding:6px 12px;font-size:12px;" onclick="openDisablePinModal()">Отключить защиту</button>`
              : `<button class="btn-primary-pill" style="padding:7px 14px;font-size:12px;" onclick="openRoleUnlockModal('owner')">🔑 Войти как Руководитель</button>`}
        </div>
      </div>

      <div class="role-pin-card">
        <div class="name-strong" style="font-size:14px;">💼 PIN Управляющего (опционально)</div>
        <div style="font-size:12px;color:var(--muted);line-height:1.45;">
          Открывает «Разбор 1-на-1», «Личные (+₽)», «Симулятор», «Динамику за год» и «Услуги», оставляя Telegram-токен и Бэкапы закрытыми.
        </div>
        <div style="font-size:12px;font-weight:700;color:${sec.director_pin_enabled ? "var(--good)" : "var(--muted)"};">
          ${sec.director_pin_enabled ? "✓ Установлен (отдельный PIN)" : (sec.pin_enabled ? "Не задан (вход только по PIN Руководителя)" : "Станет доступен после установки PIN Руководителя")}
        </div>
        <div class="card-toolbar-group" style="margin-top:4px;">
          ${sec.pin_enabled && canEdit
            ? `<button class="btn-primary-pill" style="padding:7px 14px;font-size:12px;" onclick="openSetDirectorPinModal(${sec.director_pin_enabled ? "true" : "false"})">${sec.director_pin_enabled ? "🔑 Сменить PIN Управляющего" : "+ Задать PIN Управляющего"}</button>`
              + (sec.director_pin_enabled ? ` <button class="btn-ghost-pill" style="padding:6px 12px;font-size:12px;" onclick="disableDirectorPinNow()">Убрать</button>` : "")
            : (!sec.pin_enabled ? `<span style="font-size:11.5px;color:var(--muted);">Сначала задайте PIN слева</span>` : `<span style="font-size:11.5px;color:var(--muted);">Изменение доступно только Руководителю</span>`)}
        </div>
      </div>
    </div>

    <div class="table-wrap"><table class="v3-table">
      <thead><tr><th>Раздел и возможности</th><th class="ctr">📋 Админ</th><th class="ctr">💼 Управляющий</th><th class="ctr">👑 Руководитель</th></tr></thead>
      <tbody>
        ${matrix.map(([lbl, a, d, o]) => `<tr><td>${esc(lbl)}</td><td class="ctr">${cell(a)}</td><td class="ctr">${cell(d)}</td><td class="ctr">${cell(o)}</td></tr>`).join("")}
      </tbody>
    </table></div>`;
}

function renderSetTelegram(sf) {
  if (sf.security && sf.security.locked) return renderPinLockGate("Telegram и контакты");
  const tg = sf.telegram || {};
  const contacts = sf.telegram_contacts || [];
  const roleLbl = { manager: "👑 Руководитель", director: "💼 Управляющий", admin: "📋 Администратор", master: "✂ Мастер" };
  return `
    <div class="form-grid-3">
      <div class="form-field"><label>Токен Telegram-бота (от @BotFather)</label>
        <div style="display:flex;gap:6px;">
          <input class="v3-input" type="${SHOW_TG_TOKEN ? "text" : "password"}" id="tg-token" value="${esc(tg.bot_token || "")}" style="flex:1;" placeholder="123456:ABC..." />
          <button class="btn-ghost-pill" style="padding:6px 10px;" onclick="toggleShowTgToken()" data-tip="Показать / скрыть токен">👁</button>
        </div>
      </div>
      <div class="form-field"><label>ID рабочего чата (группы)</label><input class="v3-input" id="tg-chat" value="${esc(tg.chat_id || "")}" placeholder="-100..." /></div>
      <div class="form-field"><label>ID темы / топика (если есть темы)</label><input class="v3-input" id="tg-thread" value="${esc(tg.thread_id || "")}" placeholder="Опционально" /></div>
    </div>
    <div class="card-toolbar-group">
      <button class="btn-ghost-pill" onclick="tgCheckBot()">🔍 Проверить бота</button>
      <button class="btn-ghost-pill" onclick="tgDiscoverChats()">📡 Найти чаты автоматически</button>
      <button class="btn-ghost-pill" onclick="tgSendTest()">${TG_ICON_SVG} Отправить тест в чат</button>
      <button class="btn-ghost-pill" onclick="openTgLogModal()" data-tip="Журнал отправок Telegram|История последних рассылок: дата, тип отчёта, период и получатели.">${appleIco("scroll")} Журнал отправок (${(sf.telegram_log || []).length})</button>
    </div>
    <div style="border-top:1px solid var(--border-subtle);padding-top:12px;display:flex;flex-direction:column;gap:10px;">
      <div class="name-strong">Контакты для личной рассылки (руководители, управляющие, админы и мастера)</div>
      <div style="display:flex;gap:8px;flex-wrap:wrap;">
        <input class="v3-input" id="tgc-name" placeholder="Имя (как в YCLIENTS)" style="width:190px;" />
        <select class="select-pill" id="tgc-role">
          <option value="master">✂ Мастер</option>
          <option value="admin">📋 Администратор</option>
          <option value="director">💼 Управляющий</option>
          <option value="manager">👑 Руководитель</option>
        </select>
        <input class="v3-input" id="tgc-id" placeholder="Telegram Chat ID (цифры)" style="width:190px;" />
        <button class="btn-primary-pill" style="padding:8px 16px;" onclick="tgAddContact()">+ Добавить контакт</button>
      </div>
      <div class="table-wrap"><table class="v3-table">
        <thead><tr><th>Имя</th><th class="ctr">Роль</th><th class="ctr">Chat ID</th><th class="ctr">Действия</th></tr></thead>
        <tbody>
          ${contacts.length ? contacts.map((c) => `<tr>
            <td class="name-strong">${esc(c.name)}</td>
            <td class="ctr">
              <select class="svc-select" onchange="tgChangeRole('${esc(c.name)}','${esc(c.role)}',this.value)">
                <option value="manager" ${c.role === "manager" ? "selected" : ""}>${roleLbl.manager}</option>
                <option value="director" ${c.role === "director" ? "selected" : ""}>${roleLbl.director}</option>
                <option value="admin" ${c.role === "admin" ? "selected" : ""}>${roleLbl.admin}</option>
                <option value="master" ${c.role === "master" ? "selected" : ""}>${roleLbl.master}</option>
              </select>
            </td>
            <td class="ctr" style="font-family:monospace;">${esc(c.chat_id)}</td>
            <td class="ctr">
              <div class="card-toolbar-group" style="justify-content:center;gap:5px;">
                <button class="btn-ghost-pill" style="padding:4px 9px;font-size:11px;" onclick="tgSendContactTest('${esc(c.name)}','${esc(c.chat_id)}')" data-tip="Тест в личку|Отправляет тестовое сообщение этому контакту в Telegram.">Тест</button>
                <button class="btn-ghost-pill" style="padding:4px 9px;font-size:11px;" onclick="tgDeleteContact('${esc(c.name)}','${esc(c.role)}')">Удалить</button>
              </div>
            </td>
          </tr>`).join("") : `<tr><td colspan="4" style="text-align:center;color:var(--muted);padding:16px;">Контактов пока нет. Нажмите «Найти чаты автоматически» после того, как сотрудники напишут боту /start.</td></tr>`}
        </tbody>
      </table></div>
    </div>
    ${renderPinSecurityBar(sf)}`;
}

function renderSetBonuses(sf) {
  const b = sf.bonuses || {};
  return `
    <div style="display:flex;flex-direction:column;gap:10px;padding-bottom:12px;border-bottom:1px solid var(--border-subtle);">
      <div class="section-subhdr">Пороги КПД и возвращаемости (цветовая подсветка в таблицах и Excel)</div>
      <div class="form-grid" style="grid-template-columns:repeat(4, minmax(0, 1fr));gap:10px 12px;">
        <div class="form-field"><label>КПД: минимум (красный)</label><input class="v3-input" id="set-kmin" value="${sf.kpd_min_threshold ?? 1.3}" /></div>
        <div class="form-field"><label>КПД: отлично (зелёный)</label><input class="v3-input" id="set-kgood" value="${sf.kpd_good_threshold ?? 1.5}" /></div>
        <div class="form-field"><label>Возвращаемость: мин. %</label><input class="v3-input" id="set-rmin" value="${sf.retention_min_threshold_pct ?? 50}" /></div>
        <div class="form-field"><label>Возвращаемость: отл. %</label><input class="v3-input" id="set-rgood" value="${sf.retention_good_threshold_pct ?? 65}" /></div>
      </div>
    </div>
    <label style="display:flex;align-items:center;gap:10px;font-weight:700;cursor:pointer;">
      <input type="checkbox" id="bon-enabled" ${b.enabled ? "checked" : ""} />
      <span>Включить расчёт премий (добавляет лист «Премии» в итоговый Excel и расчёт выгоды в личные карточки)</span>
    </label>
    <div class="form-grid-3">
      <div class="form-field"><label>Ступень 1: мин. КПД</label><input class="v3-input" id="bon-t1k" value="${b.tier1_min_kpd ?? 1.3}" /></div>
      <div class="form-field"><label>Ступень 1: % от суммы допов</label><input class="v3-input" id="bon-t1p" value="${b.tier1_dopy_pct ?? 5}" /></div>
      <div class="form-field"><label>Бонус за 1 отзыв 5★ (₽)</label><input class="v3-input" id="bon-rev" value="${sf.reviews_bonus_per ?? 0}" /></div>
      <div class="form-field"><label>Ступень 2: мин. КПД</label><input class="v3-input" id="bon-t2k" value="${b.tier2_min_kpd ?? 1.5}" /></div>
      <div class="form-field"><label>Ступень 2: % от суммы допов</label><input class="v3-input" id="bon-t2p" value="${b.tier2_dopy_pct ?? 10}" /></div>
      <div class="form-field"><label>% премии с продаж товаров</label><input class="v3-input" id="bon-gp" value="${b.goods_pct ?? 0}" /></div>
      <div class="form-field"><label>Бонус лидеру КПД (₽)</label><input class="v3-input" id="bon-lk" value="${b.leader_kpd_bonus ?? 0}" /></div>
      <div class="form-field"><label>Бонус лидеру допов (₽)</label><input class="v3-input" id="bon-ld" value="${b.leader_dopy_bonus ?? 0}" /></div>
      <div class="form-field"><label>План салона: допы (₽) / бонус (₽)</label>
        <div style="display:flex;gap:6px;">
          <input class="v3-input" id="bon-tdg" value="${b.team_dopy_goal ?? 0}" style="width:50%;" placeholder="План" />
          <input class="v3-input" id="bon-tdb" value="${b.team_dopy_bonus ?? 0}" style="width:50%;" placeholder="Бонус" />
        </div>
      </div>
      <div class="form-field"><label>План салона: товары (₽) / бонус (₽)</label>
        <div style="display:flex;gap:6px;">
          <input class="v3-input" id="bon-tgg" value="${b.team_goods_goal ?? 0}" style="width:50%;" placeholder="План" />
          <input class="v3-input" id="bon-tgb" value="${b.team_goods_bonus ?? 0}" style="width:50%;" placeholder="Бонус" />
        </div>
      </div>
      <div class="form-field"><label>Личный план товаров (₽) / бонус (₽)</label>
        <div style="display:flex;gap:6px;align-items:center;">
          <input type="checkbox" id="bon-gben" ${b.goods_bonus_enabled ? "checked" : ""} />
          <input class="v3-input" id="bon-gbmin" value="${b.goods_min_sales ?? 50000}" style="width:45%;" />
          <input class="v3-input" id="bon-gbamt" value="${b.goods_bonus_amount ?? 20000}" style="width:45%;" />
        </div>
      </div>
      <div class="form-field"><label>За возвращаемость ≥ % / бонус (₽)</label>
        <div style="display:flex;gap:6px;align-items:center;">
          <input type="checkbox" id="bon-rben" ${b.retention_bonus_enabled ? "checked" : ""} />
          <input class="v3-input" id="bon-rbmin" value="${b.retention_min_pct ?? 65}" style="width:40%;" />
          <input class="v3-input" id="bon-rbamt" value="${b.retention_bonus_amount ?? 1500}" style="width:50%;" />
        </div>
      </div>
    </div>`;
}

function renderSetExclusions(sf) {
  if (sf.security && !sf.security.can_owner) return renderPinLockGate("Сотрудники", "owner");
  const excl = sf.excluded_staff || [];
  return `
    <div class="inline-banner">Скрытые сотрудники автоматически исключаются из всех таблиц КПД, досок мотивации, рейтингов и Excel-отчётов (например, администраторы или уволенные мастера).</div>
    <div style="display:flex;gap:8px;">
      <input class="v3-input" id="excl-new-name" placeholder="Имя сотрудника (как в YCLIENTS)" style="width:280px;" />
      <button class="btn-primary-pill" style="padding:8px 16px;" onclick="addExcludedStaff()">+ Скрыть сотрудника</button>
    </div>
    <div class="chip-list">
      ${excl.length ? excl.map((nm) => `<span class="excl-chip">${esc(nm)} <button onclick="removeExcludedStaff('${esc(nm)}')" title="Вернуть в расчёт">✕</button></span>`).join("") : `<span style="color:var(--muted);">Список исключений пуст.</span>`}
    </div>`;
}

function renderSetBackups(sf) {
  if (sf.security && sf.security.locked) return renderPinLockGate("Бэкапы");
  const ab = sf.auto_backup || {};
  const bks = sf.backups || [];
  return `
    <div class="card-toolbar">
      <div class="card-toolbar-group">
        <button class="btn-primary-pill" onclick="createBackupZip(false)" data-tip="Бэкап баз (.zip)|Сохраняет все настройки, каталог услуг, историю и контакты в один ZIP-файл.">💾 Создать бэкап баз (.zip)</button>
        <button class="btn-ghost-pill" onclick="createBackupZip(true)" data-tip="Полный бэкап|Сохраняет базы данных вместе с папкой готовых Excel-отчётов.">📦 Полный бэкап (+ отчёты)</button>
        <button class="btn-ghost-pill" onclick="restoreBackupZip('')" data-tip="Восстановить из файла|Выбрать любой .zip-бэкап вручную и восстановить базы данных.">♻ Восстановить из .zip...</button>
      </div>
      <label style="display:flex;align-items:center;gap:7px;cursor:pointer;font-size:12.5px;"><input type="checkbox" id="ab-en" ${ab.enabled !== false ? "checked" : ""} /> Автобэкап при создании отчётов</label>
    </div>
    <label style="display:flex;align-items:center;gap:8px;cursor:pointer;font-size:12px;color:var(--muted);">
      <input type="checkbox" id="bk-inc-secrets" />
      <span>Включить токен Telegram-бота в ручной бэкап (удобно при переносе программы в новую чистую папку или на другой ПК)</span>
    </label>
    ${bks.length ? `<div class="table-wrap" style="max-height:380px;overflow-y:auto;"><table class="v3-table">
      <thead><tr><th>Последний автобэкап</th><th class="ctr">Дата</th><th class="ctr">Размер</th><th class="ctr">Восстановление</th></tr></thead>
      <tbody>${bks.slice(0, 12).map((b) => `<tr>
        <td class="name-strong">${esc(b.name || "")}</td>
        <td class="ctr" style="color:var(--muted);font-size:12px;">${esc(b.date_label || "—")}</td>
        <td class="ctr" style="color:var(--muted);font-size:12px;">${esc(b.size_label || "—")}</td>
        <td class="ctr"><button class="btn-ghost-pill" style="padding:4px 11px;font-size:11.5px;" data-path="${esc(b.path || "")}" onclick="restoreBackupZip(this.dataset.path)">Восстановить</button></td>
      </tr>`).join("")}</tbody>
    </table></div>` : `<div style="color:var(--muted);font-size:12.5px;">Автобэкапы появятся в папке Backups после первого формирования отчёта.</div>`}
    ${renderPinSecurityBar(sf)}`;
}

function renderSetAbout(sf) {
  const devName = sf.developer_name || "Iman Yanturin";
  const devTg = sf.developer_tg || "@imanuil";
  const devUrl = sf.developer_tg_url || "https://t.me/imanuil";
  const dUrl = (sf.donate_url || "").trim();
  const repo = sf.github_repo || "iman-yan/analitika-yclients";
  const locUpd = STATE.local_update;
  const locUpdBanner = locUpd ? `<div class="update-banner">
      <div>
        <div>🚀 В «Загрузках» найден архив новой версии <b>v ${esc(locUpd.version)}</b></div>
        <div style="font-size:11.8px;color:var(--muted);font-weight:500;margin-top:2px;">${esc(locUpd.filename)} (${esc(locUpd.size_label || "")}) • Перед заменой автоматически создастся бэкап .json-баз.</div>
      </div>
      <button class="btn-primary-pill" style="padding:7px 16px;font-size:12.5px;" onclick="installLocalDetectedUpdate()">⚡ Установить v ${esc(locUpd.version)} сейчас</button>
    </div>` : "";
  return `
    ${locUpdBanner}
    <div class="about-dev-card">
      <div class="card-toolbar">
        <div>
          <div class="name-strong" style="font-size:15px;">Аналитика YCLIENTS · v ${esc(STATE.version)}</div>
          <div style="font-size:12.2px;color:var(--muted);margin-top:3px;">
            Настольное приложение для расчёта КПД, мотивации команды, годовой аналитики и рассылок в Telegram из выгрузок YCLIENTS.
          </div>
          <div style="font-size:12px;color:var(--muted);margin-top:4px;">
            Разработчик: <b style="color:var(--fg);">${esc(devName)}</b> (${esc(devTg)}) • GitHub: <span style="font-family:monospace;">${esc(repo)}</span>
          </div>
        </div>
        <div class="card-toolbar-group">
          <button class="btn-ghost-pill" onclick="openExternalUrl('https://github.com/${esc(repo)}')" data-tip="Открыть репозиторий на GitHub">GitHub ↗</button>
          <button class="btn-ghost-pill" onclick="openVersionHistoryModal()" data-tip="История версий|Показывает список всех изменений по версиям.">${appleIco("scroll")} История версий</button>
        </div>
      </div>
    </div>

    <div class="about-qr-grid">
      <div class="about-qr-card">
        <div class="about-qr-thumb">
          <img src="/contact_qr.png" alt="QR-код Telegram ${esc(devTg)}" />
          <span>Telegram • ${esc(devTg)}</span>
        </div>
        <div class="about-qr-body">
          <div class="about-qr-title">Связаться с разработчиком</div>
          <div class="about-qr-desc">
            Идеи, пожелания по новым отчётам, вопросы по настройке или сообщение об ошибке — наведите камеру телефона или напишите напрямую.
          </div>
          <div class="about-qr-actions">
            <button class="btn-primary-pill" style="padding:7px 14px;font-size:12.2px;" onclick="openExternalUrl('${esc(devUrl)}')" data-tip="Открыть Telegram|Перейти в личный чат с ${esc(devTg)}.">${TG_ICON_SVG} Написать ${esc(devTg)}</button>
            <button class="btn-ghost-pill" style="padding:7px 13px;font-size:12.2px;" onclick="openFeedbackModal()" data-tip="Форма обратной связи|Написать обращение прямо из программы с прикреплением техданных.">Форма связи</button>
          </div>
        </div>
      </div>

      <div class="about-qr-card">
        <div class="about-qr-thumb">
          <img src="/donate_qr.png" alt="QR-код СБП Ozon Банк" />
          <span>СБП • Ozon Банк</span>
        </div>
        <div class="about-qr-body">
          <div class="about-qr-title">Поддержать разработчика ☕</div>
          <div class="about-qr-desc">
            Если программа экономит время и помогает поднимать КПД команды — можно поблагодарить автора через СБП любого банка по QR-коду или ссылке.
          </div>
          <div class="about-qr-actions">
            ${dUrl ? `<button class="btn-donate-pill" style="padding:7px 14px;font-size:12.2px;" onclick="openExternalUrl('${esc(dUrl)}')" data-tip="Открыть СБП (Ozon Банк)">☕ Открыть СБП</button>
            <button class="btn-ghost-pill" style="padding:7px 13px;font-size:12.2px;" onclick="copyText('${esc(dUrl)}', 'Ссылка СБП скопирована!')" data-tip="Скопировать ссылку СБП">📋 Ссылка</button>` : ""}
          </div>
        </div>
      </div>
    </div>

    ${renderInstallStatsCard(sf)}`;
}

async function saveBonusesSettings() {
  try {
    await apiPost("/api/settings/save", {
      kpd_min_threshold: Number(document.getElementById("set-kmin").value.replace(",", ".")),
      kpd_good_threshold: Number(document.getElementById("set-kgood").value.replace(",", ".")),
      retention_min_threshold_pct: Number(document.getElementById("set-rmin").value.replace(",", ".")),
      retention_good_threshold_pct: Number(document.getElementById("set-rgood").value.replace(",", ".")),
      reviews_bonus_per: document.getElementById("bon-rev").value,
      bonuses: {
        enabled: document.getElementById("bon-enabled").checked,
        tier1_min_kpd: document.getElementById("bon-t1k").value,
        tier1_dopy_pct: document.getElementById("bon-t1p").value,
        tier2_min_kpd: document.getElementById("bon-t2k").value,
        tier2_dopy_pct: document.getElementById("bon-t2p").value,
        goods_pct: document.getElementById("bon-gp").value,
        leader_kpd_bonus: document.getElementById("bon-lk").value,
        leader_dopy_bonus: document.getElementById("bon-ld").value,
        team_dopy_goal: document.getElementById("bon-tdg").value,
        team_dopy_bonus: document.getElementById("bon-tdb").value,
        team_goods_goal: document.getElementById("bon-tgg").value,
        team_goods_bonus: document.getElementById("bon-tgb").value,
        goods_bonus_enabled: document.getElementById("bon-gben").checked,
        goods_min_sales: document.getElementById("bon-gbmin").value,
        goods_bonus_amount: document.getElementById("bon-gbamt").value,
        retention_bonus_enabled: document.getElementById("bon-rben").checked,
        retention_min_pct: document.getElementById("bon-rbmin").value,
        retention_bonus_amount: document.getElementById("bon-rbamt").value,
      },
    });
    showToast("Нормы, премии и планы сохранены!");
    await refreshState();
  } catch (e) { showToast(e.message, true); }
}

async function saveCurrentSettingsTab() {
  try {
    if (SETTINGS_SUBTAB === "general") {
      await apiPost("/api/settings/save", {
        salon_name: document.getElementById("set-salon").value,
        brand_preset: document.getElementById("set-brand").value,
        brand_tagline: document.getElementById("set-tagline").value,
        brand_logo_path: document.getElementById("set-logo").value,
        downloads_dir: document.getElementById("set-dl-dir")?.value ?? "",
        start_on_shift_tab: !!document.getElementById("set-start-shift")?.checked,
        report_sheets: {
          include_summary_sheet: document.getElementById("set-rs-sum").checked,
          include_growth_sheet: document.getElementById("set-rs-gr").checked,
          include_reviews_sheet: document.getElementById("set-rs-rev").checked,
          include_new_clients_sheet: !!document.getElementById("set-rs-nc")?.checked,
        },
      });
    } else if (SETTINGS_SUBTAB === "telegram") {
      await apiPost("/api/telegram/save-config", {
        bot_token: document.getElementById("tg-token").value,
        chat_id: document.getElementById("tg-chat").value,
        thread_id: document.getElementById("tg-thread").value,
      });
    } else if (SETTINGS_SUBTAB === "bonuses") {
      await apiPost("/api/settings/save", {
        reviews_bonus_per: document.getElementById("bon-rev").value,
        bonuses: {
          enabled: document.getElementById("bon-enabled").checked,
          tier1_min_kpd: document.getElementById("bon-t1k").value,
          tier1_dopy_pct: document.getElementById("bon-t1p").value,
          tier2_min_kpd: document.getElementById("bon-t2k").value,
          tier2_dopy_pct: document.getElementById("bon-t2p").value,
          goods_pct: document.getElementById("bon-gp").value,
          leader_kpd_bonus: document.getElementById("bon-lk").value,
          leader_dopy_bonus: document.getElementById("bon-ld").value,
          team_dopy_goal: document.getElementById("bon-tdg").value,
          team_dopy_bonus: document.getElementById("bon-tdb").value,
          team_goods_goal: document.getElementById("bon-tgg").value,
          team_goods_bonus: document.getElementById("bon-tgb").value,
          goods_bonus_enabled: document.getElementById("bon-gben").checked,
          goods_min_sales: document.getElementById("bon-gbmin").value,
          goods_bonus_amount: document.getElementById("bon-gbamt").value,
          retention_bonus_enabled: document.getElementById("bon-rben").checked,
          retention_min_pct: document.getElementById("bon-rbmin").value,
          retention_bonus_amount: document.getElementById("bon-rbamt").value,
        },
      });
    } else if (SETTINGS_SUBTAB === "backups") {
      await apiPost("/api/settings/save", {
        auto_backup: { enabled: document.getElementById("ab-en").checked, on_report: document.getElementById("ab-en").checked },
      });
    }
    showToast("Настройки сохранены!");
    await refreshState();
  } catch (e) { showToast(e.message, true); }
}

function toggleShowTgToken() { SHOW_TG_TOKEN = !SHOW_TG_TOKEN; renderActiveView(); }
async function pickBrandLogo() {
  try {
    const r = await apiPost("/api/branding/pick-logo", {});
    if (!r.cancelled) { showToast("Логотип обновлён!"); await refreshState(); }
  } catch (e) { showToast(e.message, true); }
}
async function pickDownloadsDir() {
  try {
    const r = await apiPost("/api/settings/pick-downloads", {});
    if (!r.cancelled) { showToast(`Папка «Загрузки» обновлена: ${r.downloads_dir}`); await refreshState(); }
  } catch (e) { showToast(e.message, true); }
}
async function resetDownloadsDir() {
  try {
    await apiPost("/api/settings/save", { downloads_dir: "" });
    showToast("Включено автоопределение системной папки «Загрузки»");
    await refreshState();
  } catch (e) { showToast(e.message, true); }
}
async function tgCheckBot() {
  try {
    const r = await apiPost("/api/telegram/check-bot", { bot_token: document.getElementById("tg-token")?.value });
    showToast(r.ok ? `Бот активен: @${r.username || r.first_name || "OK"}` : (r.error || "Ошибка токена"), !r.ok);
  } catch (e) { showToast(e.message, true); }
}
async function tgDiscoverChats() {
  try {
    const r = await apiPost("/api/telegram/discover", { bot_token: document.getElementById("tg-token")?.value });
    const chats = r.chats || [];
    if (!chats.length) return showToast("Новых чатов не найдено — напишите боту /start", true);
    document.getElementById("info-modal-title").textContent = `Найденные чаты Telegram (${chats.length})`;
    document.getElementById("info-modal-body").innerHTML = `<div class="table-wrap"><table class="v3-table">
      <thead><tr><th>Название / Имя</th><th class="ctr">Тип</th><th class="ctr">Chat ID</th><th class="ctr">Подставить</th></tr></thead>
      <tbody>${chats.map((c) => `<tr>
        <td class="name-strong">${esc(c.title || c.name || "")}</td>
        <td class="ctr">${esc(c.type || "")}</td>
        <td class="ctr" style="font-family:monospace;">${esc(c.chat_id)}</td>
        <td class="ctr"><button class="btn-ghost-pill" style="padding:4px 10px;font-size:11.5px;" onclick="copyText('${esc(c.chat_id)}', 'Chat ID скопирован!')">Копировать ID</button></td>
      </tr>`).join("")}</tbody></table></div>`;
    document.getElementById("info-modal-foot").innerHTML = `<span></span><button class="btn-ghost-pill" onclick="closeModal('info-modal')">Закрыть</button>`;
    openModal("info-modal");
  } catch (e) { showToast(e.message, true); }
}
async function tgSendTest() {
  try {
    const r = await apiPost("/api/telegram/test", {
      bot_token: document.getElementById("tg-token")?.value,
      chat_id: document.getElementById("tg-chat")?.value,
      thread_id: document.getElementById("tg-thread")?.value,
    });
    showToast(r.ok ? "Тестовое сообщение отправлено!" : (r.error || "Ошибка отправки"), !r.ok);
  } catch (e) { showToast(e.message, true); }
}
async function tgAddContact() {
  try {
    await apiPost("/api/telegram/contact/upsert", {
      name: document.getElementById("tgc-name").value,
      role: document.getElementById("tgc-role").value,
      chat_id: document.getElementById("tgc-id").value,
    });
    showToast("Контакт сохранён!");
    await refreshState();
  } catch (e) { showToast(e.message, true); }
}
async function tgSendContactTest(nm, cid) {
  try {
    const r = await apiPost("/api/telegram/test", {
      bot_token: document.getElementById("tg-token")?.value,
      chat_id: cid,
      contact_name: nm,
    });
    showToast(r.ok ? `Тест отправлен → ${nm}` : (r.error || "Ошибка отправки"), !r.ok);
  } catch (e) { showToast(e.message, true); }
}

async function tgDeleteContact(nm, role) {
  await apiPost("/api/telegram/contact/delete", { name: nm, role });
  showToast(`Контакт «${nm}» удалён`);
  await refreshState();
}
async function tgChangeRole(nm, oldR, newR) {
  await apiPost("/api/telegram/contact/role", { name: nm, old_role: oldR, new_role: newR });
  showToast("Роль обновлена");
  await refreshState();
}
async function addExcludedStaff() {
  const nm = (document.getElementById("excl-new-name")?.value || "").trim();
  if (!nm) return;
  const cur = [...(STATE.settings_full.excluded_staff || [])];
  if (!cur.includes(nm)) cur.push(nm);
  await apiPost("/api/settings/save", { excluded_staff: cur });
  showToast(`Сотрудник «${nm}» скрыт из расчётов`);
  await refreshState();
}
async function removeExcludedStaff(nm) {
  const cur = (STATE.settings_full.excluded_staff || []).filter((x) => x !== nm);
  await apiPost("/api/settings/save", { excluded_staff: cur });
  showToast(`Сотрудник «${nm}» возвращён в расчёт`);
  await refreshState();
}
async function createBackupZip(incRep) {
  const incSec = !!document.getElementById("bk-inc-secrets")?.checked;
  try {
    const r = await apiPost("/api/backup/create", { include_reports: !!incRep, include_secrets: incSec });
    if (!r.cancelled) showToast(`Бэкап создан: ${r.filename} (${r.count} файлов)`);
  } catch (e) { showToast(e.message, true); }
}
async function restoreBackupZip(path) {
  if (!confirm("Восстановить базы данных из бэкапа? Текущие настройки будут заменены.")) return;
  try {
    const r = await apiPost("/api/backup/restore", { path });
    if (!r.cancelled) { SVC_DRAFT = null; showToast(`Восстановлено файлов: ${r.count}`); await refreshState(); }
  } catch (e) { showToast(e.message, true); }
}
function openTgLogModal() {
  const logs = (STATE.settings_full || {}).telegram_log || [];
  document.getElementById("info-modal-title").textContent = `📜 Журнал отправок в Telegram (${logs.length})`;
  document.getElementById("info-modal-body").innerHTML = logs.length
    ? `<div class="table-wrap" style="max-height:58vh;overflow-y:auto;"><table class="v3-table">
        <thead><tr><th>Дата</th><th>Тип отправки</th><th>Период</th><th>Получатели</th><th>Формат</th></tr></thead>
        <tbody>${logs.map((x) => `<tr>
          <td style="color:var(--muted);font-size:12px;white-space:nowrap;">${esc(x.display_ts || x.date || "")}</td>
          <td class="name-strong">${esc(x.kind || "Отправка")}</td>
          <td style="font-size:12px;">${esc(x.period || "—")}</td>
          <td style="font-size:12px;">${esc((x.targets || []).join(", "))}</td>
          <td style="font-size:12px;color:var(--muted);">${esc(x.details || "—")}</td>
        </tr>`).join("")}</tbody>
      </table></div>`
    : `<div class="empty-state"><h3>Журнал отправок пуст</h3><p>Здесь будут фиксироваться все успешные отправки отчётов и карточек в Telegram.</p></div>`;
  document.getElementById("info-modal-foot").innerHTML = `
    <div class="card-toolbar-group">
      ${logs.length ? `<button class="btn-ghost-pill" onclick="clearTgLog()">🗑 Очистить журнал</button>` : ""}
    </div>
    <button class="btn-ghost-pill" onclick="closeModal('info-modal')">Закрыть</button>`;
  openModal("info-modal");
}

async function clearTgLog() {
  if (!confirm("Очистить журнал отправок Telegram?")) return;
  try {
    await apiPost("/api/telegram/log/clear", {});
    showToast("Журнал отправок очищен");
    await refreshState();
    openTgLogModal();
  } catch (e) { showToast(e.message, true); }
}

async function checkGithubUpdates() {
  try {
    showToast("Проверяю релизы на GitHub...");
    const r = await apiPost("/api/update/check", {});
    const u = r.update || {};
    LAST_UPDATE_INFO = u;
    if (u.has_update) {
      openUpdateAvailableModal(u);
    } else if (u.error) {
      showToast(u.error, true);
    } else {
      showToast(`Установлена актуальная версия v ${u.current_version || STATE.version} ✓`);
    }
  } catch (e) { showToast(e.message, true); }
}

function openUpdateAvailableModal(u) {
  const szMb = u.asset_size ? ` (${(u.asset_size / (1024 * 1024)).toFixed(2)} МБ)` : "";
  document.getElementById("info-modal-title").textContent = `🚀 Доступно обновление — v ${u.latest_version}`;
  document.getElementById("info-modal-body").innerHTML = `
    <div style="display:flex;flex-direction:column;gap:12px;">
      <div class="inline-banner good">
        Текущая версия: <b>v ${esc(u.current_version || STATE.version)}</b> → Новая версия: <b>v ${esc(u.latest_version)}</b>${u.published_at ? " от " + esc(u.published_at) : ""}
      </div>
      <div id="upd-err-box" style="display:none;" class="inline-banner bad"></div>
      ${u.asset_name ? `<div style="font-size:12.5px;color:var(--muted);">Файл релиза: <b style="color:var(--fg);">${esc(u.asset_name)}</b>${esc(szMb)}. Перед установкой автоматически создастся бэкап всех .json-баз.</div>` : ""}
      <pre class="selectable" style="margin:0;white-space:pre-wrap;background:var(--seg-bg);border:1px solid var(--border);border-radius:12px;padding:12px;font-family:inherit;font-size:12.5px;max-height:42vh;overflow-y:auto;">${esc(u.notes || "Описание релиза не указано.")}</pre>
    </div>`;
  document.getElementById("info-modal-foot").innerHTML = `
    <div class="card-toolbar-group">
      ${u.download_url ? `<button class="btn-primary-pill" id="btn-install-upd" onclick="installGithubUpdate()">⬇ Скачать с GitHub</button>` : ""}
      ${STATE.local_update ? `<button class="btn-primary-pill" onclick="installLocalDetectedUpdate()">⚡ Установить найденную v ${esc(STATE.local_update.version)}</button>` : ""}
      <button class="btn-ghost-pill" onclick="installUpdateFromFile()" data-tip="Установить из скачанного архива|Открывает папку «Загрузки» для ручного выбора .zip-архива.">📦 Из файла (.zip)...</button>
      ${u.html_url ? `<button class="btn-ghost-pill" onclick="openExternalUrl('${esc(u.html_url)}')">GitHub ↗</button>` : ""}
    </div>
    <button class="btn-ghost-pill" onclick="closeModal('info-modal')">Позже</button>`;
  openModal("info-modal");
}

function _showUpdateSuccessModal(count, sourceLabel) {
  document.getElementById("info-modal-title").textContent = "✅ Обновление установлено";
  document.getElementById("info-modal-body").innerHTML = `
    <div class="inline-banner good">
      Обновление успешно установлено (${esc(sourceLabel)}, обновлено файлов: ${count || 0})! Перед заменой создан автобэкап; все ваши базы .json, настройки, филиалы и отчёты сохранены. Перезапустите программу, чтобы применить новую версию.
    </div>`;
  document.getElementById("info-modal-foot").innerHTML = `
    <div class="card-toolbar-group">
      <button class="btn-primary-pill" onclick="restartAppNow()">↻ Перезапустить программу сейчас</button>
    </div>
    <button class="btn-ghost-pill" onclick="closeModal('info-modal')">Позже</button>`;
  openModal("info-modal");
}

async function installGithubUpdate() {
  const u = LAST_UPDATE_INFO || {};
  const btn = document.getElementById("btn-install-upd");
  const errBox = document.getElementById("upd-err-box");
  if (errBox) errBox.style.display = "none";
  if (btn) { btn.disabled = true; btn.textContent = "⏳ Скачиваю и устанавливаю..."; }
  try {
    const r = await apiPost("/api/update/install", {
      download_url: u.download_url || "",
      asset_name: u.asset_name || "",
      asset_type: u.asset_type || "zip",
    });
    if (!r.ok) {
      if (btn) { btn.disabled = false; btn.textContent = "⬇ Скачать с GitHub"; }
      if (errBox) {
        errBox.textContent = `${r.error || "Не удалось скачать с GitHub"} — вы можете скачать .zip в браузере (кнопка «GitHub ↗») и нажать «📦 Из файла (.zip)...».`;
        errBox.style.display = "block";
      }
      return showToast(r.error || "Ошибка установки обновления", true);
    }
    if (r.restarting) {
      showToast("Обновление установлено — перезапускаю приложение...");
      return;
    }
    _showUpdateSuccessModal(r.count, "с GitHub");
    showToast(`Обновление установлено (${r.count || 0} файлов)!`);
  } catch (e) {
    if (btn) { btn.disabled = false; btn.textContent = "⬇ Скачать с GitHub"; }
    if (errBox) {
      errBox.textContent = `${e.message} — скачайте .zip в браузере (кнопка «GitHub ↗») и нажмите «📦 Из файла (.zip)...».`;
      errBox.style.display = "block";
    }
    showToast(e.message, true);
  }
}

function dismissLocalUpdateBanner() {
  if (STATE.local_update && STATE.local_update.filename) {
    DISMISSED_LOCAL_UPD = STATE.local_update.filename;
  }
  renderActiveView();
}

async function installLocalDetectedUpdate() {
  const lu = STATE.local_update;
  if (!lu || !lu.path) return installUpdateFromFile();
  try {
    showToast(`Устанавливаю обновление v ${lu.version} из «${lu.filename}»...`);
    const r = await apiPost("/api/update/install-file", { path: lu.path });
    if (!r.ok) return showToast(r.error || "Не удалось установить обновление", true);
    if (r.restarting) {
      showToast(`Обновление v ${lu.version} установлено — перезапускаю...`);
      return;
    }
    _showUpdateSuccessModal(r.count, `v ${lu.version} (${lu.filename})`);
    showToast(`Обновление v ${lu.version} установлено!`);
  } catch (e) { showToast(e.message, true); }
}

async function installUpdateFromFile() {
  try {
    const r = await apiPost("/api/update/install-file", {});
    if (r.cancelled) return;
    if (!r.ok) return showToast(r.error || "Не удалось установить обновление из файла", true);
    if (r.restarting) {
      showToast(`Обновление из ${r.filename || "файла"} установлено — перезапускаю...`);
      return;
    }
    _showUpdateSuccessModal(r.count, r.filename || "из архива .zip");
    showToast(`Обновление из «${r.filename || "файла"}» установлено!`);
  } catch (e) { showToast(e.message, true); }
}

async function restartAppNow() {
  try {
    showToast("Перезапускаю Аналитику...");
    await apiPost("/api/app/restart", {});
  } catch (e) { showToast(e.message, true); }
}
function openVersionHistoryModal() {
  document.getElementById("info-modal-title").textContent = "История версий — Аналитика YCLIENTS";
  document.getElementById("info-modal-body").innerHTML = `<pre class="selectable" style="margin:0;white-space:pre-wrap;background:var(--seg-bg);border:1px solid var(--border);border-radius:12px;padding:12px;font-family:inherit;font-size:12.5px;max-height:60vh;overflow-y:auto;">${esc((STATE.settings_full || {}).version_history || "")}</pre>`;
  document.getElementById("info-modal-foot").innerHTML = `<span></span><button class="btn-ghost-pill" onclick="closeModal('info-modal')">Закрыть</button>`;
  openModal("info-modal");
}

async function openExternalUrl(url) {
  try {
    await apiPost("/api/open-url", { url });
  } catch (e) { showToast(e.message, true); }
}

function openFeedbackModal() {
  const sf = STATE.settings_full || {};
  const defSender = sf.salon_name || STATE.active_branch_name || "";
  document.getElementById("info-modal-title").textContent = `Связаться с разработчиком — ${sf.developer_tg || "@imanuil"}`;
  document.getElementById("info-modal-body").innerHTML = `
    <div style="display:flex;flex-direction:column;gap:12px;">
      <div class="form-grid">
        <div class="form-field"><label>Тема обращения</label>
          <select class="select-pill" id="fb-topic" style="width:100%;">
            <option value="💡 Идея / предложение">💡 Идея / предложение</option>
            <option value="🐞 Сообщить об ошибке">🐞 Сообщить об ошибке</option>
            <option value="❓ Вопрос по работе">❓ Вопрос по работе</option>
          </select>
        </div>
        <div class="form-field"><label>Филиал / ваше имя</label>
          <input class="v3-input" id="fb-sender" value="${esc(defSender)}" placeholder="Например: RED / Иман" />
        </div>
      </div>
      <div class="form-field">
        <label>Сообщение</label>
        <textarea class="v3-textarea" id="fb-msg" style="min-height:130px;" placeholder="Опишите идею, вопрос или что именно пошло не так..."></textarea>
      </div>
      <label style="display:flex;align-items:center;gap:8px;cursor:pointer;font-size:12.5px;">
        <input type="checkbox" id="fb-sys" checked />
        <span>Прикрепить технические данные (версия v ${esc(STATE.version)}, период и филиал)</span>
      </label>
    </div>`;
  document.getElementById("info-modal-foot").innerHTML = `
    <div class="card-toolbar-group">
      <button class="btn-primary-pill" onclick="openFeedbackTgDirect()">${TG_ICON_SVG} Открыть ${esc(sf.developer_tg || "@imanuil")} (текст скопируется)</button>
      <button class="btn-ghost-pill" onclick="sendFeedbackViaBot()">Отправить через бота</button>
    </div>
    <button class="btn-ghost-pill" onclick="closeModal('info-modal')">Закрыть</button>`;
  openModal("info-modal");
  setTimeout(() => document.getElementById("fb-msg")?.focus(), 40);
}

function _buildFeedbackText() {
  const topic = document.getElementById("fb-topic")?.value || "Обращение";
  const sender = (document.getElementById("fb-sender")?.value || "").trim();
  const msg = (document.getElementById("fb-msg")?.value || "").trim();
  const incSys = document.getElementById("fb-sys")?.checked;
  const lines = [`💬 ${topic}`];
  if (sender) lines.push(`От: ${sender}`);
  if (msg) { lines.push(""); lines.push(msg); }
  if (incSys) {
    lines.push("");
    lines.push(`--- Аналитика v ${STATE.version} | Период: ${STATE.selected_period || "—"}`);
  }
  return lines.join("\n");
}

async function openFeedbackTgDirect() {
  const sf = STATE.settings_full || {};
  const msg = (document.getElementById("fb-msg")?.value || "").trim();
  if (msg) await copyText(_buildFeedbackText(), "Текст скопирован — просто вставьте в диалог Telegram!");
  await openExternalUrl(sf.developer_tg_url || "https://t.me/imanuil");
}

async function sendFeedbackViaBot() {
  const msg = (document.getElementById("fb-msg")?.value || "").trim();
  if (!msg) return showToast("Введите текст сообщения", true);
  try {
    const r = await apiPost("/api/feedback/send", {
      topic: document.getElementById("fb-topic").value,
      sender: document.getElementById("fb-sender").value,
      message: msg,
      include_sys: document.getElementById("fb-sys").checked,
    });
    if (r.ok) {
      closeModal("info-modal");
      showToast("Сообщение отправлено разработчику через бота!");
    } else {
      if (r.formatted) await copyText(r.formatted, "Текст скопирован в буфер");
      showToast(r.error || "Не удалось отправить через бота", true);
    }
  } catch (e) { showToast(e.message, true); }
}

function openDonateModal() {
  const sf = STATE.settings_full || {};
  const dUrl = (sf.donate_url || "").trim();
  document.getElementById("info-modal-title").textContent = "☕ Поддержать разработчика";
  document.getElementById("info-modal-body").innerHTML = dUrl
    ? `<div class="donate-layout">
        <div class="donate-qr-box">
          <img src="/donate_qr.png" alt="QR-код СБП" />
          <div class="donate-qr-cap">СБП • Ozon Банк</div>
        </div>
        <div class="donate-info">
          <div class="inline-banner">
            Аналитика YCLIENTS развивается как независимый проект для барбершопов и салонов красоты. Если программа экономит время и помогает поднимать КПД команды — можно поблагодарить автора через СБП ☕
          </div>
          <div style="font-size:12.5px;color:var(--muted);line-height:1.45;">
            Наведите камеру телефона на QR-код слева (работает с любым банком через СБП) или откройте ссылку напрямую в браузере.
          </div>
          <div class="form-field">
            <label>Прямая ссылка СБП (Ozon Банк)</label>
            <div style="display:flex;gap:8px;align-items:center;">
              <input class="v3-input" value="${esc(dUrl)}" readonly style="flex:1;font-size:12px;" />
              <button class="btn-ghost-pill" onclick="copyText('${esc(dUrl)}', 'Ссылка СБП скопирована!')">📋 Копировать</button>
            </div>
          </div>
        </div>
      </div>`
    : `<div class="inline-banner">Ссылка для поддержки проекта не указана.</div>`;

  document.getElementById("info-modal-foot").innerHTML = `
    <div class="card-toolbar-group">
      ${dUrl
        ? `<button class="btn-donate-pill" onclick="openExternalUrl('${esc(dUrl)}')">☕ Открыть СБП (Ozon Банк)</button>`
        : ""
      }
      <button class="btn-ghost-pill" onclick="openFeedbackModal()">${TG_ICON_SVG} Написать ${esc(sf.developer_tg || "@imanuil")}</button>
    </div>
    <button class="btn-ghost-pill" onclick="closeModal('info-modal')">Закрыть</button>`;
  openModal("info-modal");
}

/* ==========================================================================
   MODALS: ЗАКРЫТЬ МЕСЯЦ (CTRL+M), НАСТРОИТЬ ЗАРУБУ, ЖУРНАЛ ОТЗЫВОВ
   ========================================================================== */
function openCloseMonthModal() {
  const cm = STATE.close_month || {};
  const s1Ok = cm.active_masters > 0 && !(cm.missing || []).length && !(cm.warnings || []).length;
  const s1Desc = !cm.active_masters
    ? "Загрузите выгрузку «Динамика по сотрудникам (.xls)»."
    : (cm.missing || []).length
      ? `Не заполнены завершённые записи: ${(cm.missing || []).join(", ")}`
      : (cm.warnings || []).length
        ? `Проверьте опечатку: ${cm.warnings[0]}`
        : `Все ${cm.active_masters} мастеров заполнены без опечаток ✓`;

  document.getElementById("info-modal-title").textContent = `✓ Мастер «Закрыть месяц» — ${STATE.selected_period || "период"}`;
  document.getElementById("info-modal-body").innerHTML = `
    <div style="display:flex;flex-direction:column;gap:10px;">
      <div class="step-card ${s1Ok ? "done" : ""}">
        <div class="step-info"><div class="step-title">1. Проверка данных и опечаток</div><div class="step-desc">${esc(s1Desc)}</div></div>
        <span class="badge ${s1Ok ? "good" : "warn"}">${s1Ok ? "Готово" : "Проверить"}</span>
      </div>
      <div class="step-card ${cm.xlsx_exists ? "done" : ""}">
        <div class="step-info"><div class="step-title">2. Сформировать итоговый Excel (.xlsx)</div><div class="step-desc">${cm.xlsx_exists ? "Файл готов: " + esc(cm.xlsx_name) : "Создаст книгу КПД, запишет месяц в историю и сделает автобэкап."}</div></div>
        <button class="btn-excel-pill" style="padding:7px 14px;" onclick="closeMonthRunExcel()">${EXCEL_ICON_SVG} ${cm.xlsx_exists ? "Пересобрать" : "Выгрузить"}</button>
      </div>
      <div class="step-card">
        <div class="step-info"><div class="step-title">3. Опубликовать итоги + PNG в рабочий чат</div><div class="step-desc">Отправит итоговую карточку месяца в общий чат салона.</div></div>
        <button class="btn-ghost-pill" onclick="sendSimpleTg('summary')">${TG_ICON_SVG} В рабочий чат</button>
      </div>
      <div class="step-card">
        <div class="step-info"><div class="step-title">4. Отправить полный Excel руководству и управляющему</div><div class="step-desc">Руководителей: ${cm.managers_count || 0} • Управляющих: ${cm.directors_count || 0} (таблица КПД для собрания).</div></div>
        <div class="card-toolbar-group">
          ${(cm.directors_count || 0) > 0 ? `<button class="btn-ghost-pill" onclick="sendLeadershipExcel('directors', false)" data-tip="Отправить только управляющему|Пришлёт Excel-таблицу КПД контактам с ролью «💼 Управляющий».">${TG_ICON_SVG} Управляющему</button>` : ""}
          <button class="btn-ghost-pill" onclick="sendLeadershipExcel('all', false)" data-tip="Отправить руководству и управляющему|Пришлёт полный Excel-отчёт КПД всем руководителям и управляющим.">${TG_ICON_SVG} Всем (${cm.leadership_count || 0})</button>
        </div>
      </div>
      <div class="step-card">
        <div class="step-info"><div class="step-title">5. Личные достижения и выгода мастерам</div><div class="step-desc">Перейти в «Сводки → Личные (+₽)» для персональной рассылки.</div></div>
        <button class="btn-ghost-pill" onclick="closeModal('info-modal'); switchView('reports', 'personal')">Открыть личные →</button>
      </div>
    </div>`;
  document.getElementById("info-modal-foot").innerHTML = `<span></span><button class="btn-ghost-pill" onclick="closeModal('info-modal')">Закрыть</button>`;
  openModal("info-modal");
}
async function closeMonthRunExcel() {
  await exportExcel("kpd", false);
  openCloseMonthModal();
}
async function sendLeadershipExcel(scope = "all", rebuild = false) {
  const cm = STATE.close_month || {};
  const mgrCnt = Number(cm.managers_count || 0);
  const dirCnt = Number(cm.directors_count || 0);
  const recLbl = scope === "directors"
    ? `💼 Управляющий (${dirCnt} конт.)`
    : scope === "managers"
      ? `👑 Руководитель (${mgrCnt} конт.)`
      : `👑 Руководитель (${mgrCnt}) + 💼 Управляющий (${dirCnt})`;
  const perName = STATE.selected_period || "текущий период";
  openTgConfirmModal({
    title: "Отправка Excel-отчёта КПД руководству",
    recipientLabel: recLbl,
    attachmentLabel: `📊 КПД сотрудников (${perName}).xlsx${rebuild ? " (будет пересобран)" : ""}`,
    text: `Будет отправлен итоговый Excel-файл КПД за период «${perName}» со всеми включёнными листами (Сводка, Точки роста, Отзывы, Новые клиенты) в личку указанным получателям.`,
    editable: false,
    onConfirm: async () => {
      showToast(rebuild ? "Обновляю Excel КПД и отправляю в Telegram..." : "Отправляю Excel-отчёт КПД в Telegram...");
      const r = await apiPost("/api/close-month/send-managers-excel", { scope, rebuild });
      const who = scope === "directors" ? "управляющему" : (scope === "managers" ? "руководителям" : "руководству и управляющему");
      showToast(r.ok ? `Отчёт КПД (.xlsx) отправлен ${who} (${r.sent}/${r.total})!` : (r.error || "Ошибка отправки"), !r.ok);
      return !!r.ok;
    },
  });
}
async function closeMonthSendManagers() { return sendLeadershipExcel("all", false); }

function openChallengeConfigModal() {
  const ch = STATE.challenge_cfg || {};
  const presets = STATE.challenge_presets || [];
  document.getElementById("info-modal-title").textContent = "⚙ Настроить зарубу / фокус месяца";
  document.getElementById("info-modal-body").innerHTML = `
    <div class="form-grid">
      <div class="form-field"><label>Пресет услуг в зачёте</label>
        <select class="select-pill" id="ch-preset" style="width:100%;">
          ${presets.map((p) => `<option value="${esc(p.id)}" ${p.id === ch.preset_id ? "selected" : ""}>${esc(p.label)}</option>`).join("")}
        </select>
      </div>
      <div class="form-field"><label>Оценка победителя</label>
        <select class="select-pill" id="ch-metric" style="width:100%;">
          <option value="qty" ${ch.metric === "qty" ? "selected" : ""}>По количеству (шт.)</option>
          <option value="pct" ${ch.metric === "pct" ? "selected" : ""}>По проценту (%)</option>
          <option value="sum" ${ch.metric === "sum" ? "selected" : ""}>По сумме (₽)</option>
        </select>
      </div>
      <div class="form-field"><label>Своё название зарубы (опц.)</label><input class="v3-input" id="ch-title" value="${esc(ch.title || "")}" placeholder="По умолчанию — название пресета" /></div>
      <div class="form-field"><label>Приз победителю</label><input class="v3-input" id="ch-prize" value="${esc(ch.prize || "")}" placeholder="Напр. 3 000 ₽ или ужин" /></div>
      <div class="form-field"><label>База расчёта конверсии (%)</label>
        <select class="select-pill" id="ch-base" style="width:100%;">
          <option value="xls_records" ${ch.pct_base === "xls_records" ? "selected" : ""}>Записи в .xls</option>
          <option value="main_and_complex" ${ch.pct_base === "main_and_complex" ? "selected" : ""}>Основные услуги и комплексы</option>
          <option value="completed" ${ch.pct_base === "completed" ? "selected" : ""}>Завершённые записи</option>
        </select>
      </div>
      <div class="form-field"><label>Мин. визитов для допуска</label><input class="v3-input" id="ch-minv" value="${ch.min_visits ?? 0}" /></div>
    </div>
    <label style="display:flex;align-items:center;gap:8px;margin-top:10px;cursor:pointer;">
      <input type="checkbox" id="ch-mult" ${ch.use_dopy_multipliers !== false ? "checked" : ""} />
      <span>Учитывать коэффициенты допов (например, PREMIUM Комплекс = ×3 допа)</span>
    </label>`;
  document.getElementById("info-modal-foot").innerHTML = `
    <div class="card-toolbar-group">
      <button class="btn-primary-pill" onclick="saveChallengeCfg()">${appleIco("check")} Сохранить зарубу</button>
      <button class="btn-ghost-pill" onclick="openPreviewPng('challenge_poster')">${appleIco("picture")} Постер анонса</button>
      <button class="btn-ghost-pill" onclick="copyChallengeAnnounce()">${appleIco("megaphone")} Копировать анонс</button>
    </div>
    <button class="btn-ghost-pill" onclick="closeModal('info-modal')">Закрыть</button>`;
  openModal("info-modal");
}
async function saveChallengeCfg() {
  try {
    await apiPost("/api/challenge/save", {
      preset_id: document.getElementById("ch-preset").value,
      metric: document.getElementById("ch-metric").value,
      title: document.getElementById("ch-title").value,
      prize: document.getElementById("ch-prize").value,
      pct_base: document.getElementById("ch-base").value,
      min_visits: Number(document.getElementById("ch-minv").value || 0),
      use_dopy_multipliers: document.getElementById("ch-mult").checked,
    });
    closeModal("info-modal");
    showToast("Настройки зарубы сохранены!");
    await refreshState();
  } catch (e) { showToast(e.message, true); }
}
async function copyChallengeAnnounce() {
  try {
    const r = await apiPost("/api/challenge/announce-text", {});
    await copyText(r.text, "Текст анонса старта скопирован!");
  } catch (e) { showToast(e.message, true); }
}

function openReviewsLogModal() {
  const entries = STATE.reviews_log || [];
  document.getElementById("info-modal-title").textContent = `📜 Журнал отзывов — ${STATE.selected_period || "месяц"} (${entries.length} шт.)`;
  document.getElementById("info-modal-body").innerHTML = entries.length
    ? `<div class="table-wrap"><table class="v3-table">
        <thead><tr><th>Дата</th><th>Сотрудник</th><th class="ctr">Роль</th><th class="ctr">Площадка</th><th>Заметка</th><th class="ctr"></th></tr></thead>
        <tbody>${entries.map((e) => `<tr>
          <td style="color:var(--muted);font-size:12px;">${esc(e.date || e.ts || "")}</td>
          <td class="name-strong">${esc(e.person)}</td>
          <td class="ctr"><span class="badge ${e.role === "admin" ? "ok" : "muted"}">${e.role === "admin" ? "Админ" : "Мастер"}</span></td>
          <td class="ctr">${esc(e.platform)}</td>
          <td style="font-size:12px;color:var(--muted)">${esc(e.comment || "—")}</td>
          <td class="ctr"><button class="btn-ghost-pill" style="padding:3px 8px;font-size:11px;" onclick="deleteReviewEntry('${esc(e.id)}')">✕</button></td>
        </tr>`).join("")}</tbody></table></div>`
    : `<div class="empty-state"><h3>Журнал пуст</h3><p>За этот период отзывов ещё не записано.</p></div>`;
  document.getElementById("info-modal-foot").innerHTML = `<span></span><button class="btn-ghost-pill" onclick="closeModal('info-modal')">Закрыть</button>`;
  openModal("info-modal");
}
async function deleteReviewEntry(id) {
  await apiPost("/api/reviews/delete", { id });
  showToast("Запись отзыва удалена");
  await refreshState();
  openReviewsLogModal();
}
async function importYearlyFromXlsx() {
  try {
    const r = await apiPost("/api/yearly/import-xlsx", {});
    const imp = r.imported || {};
    showToast(`Собрано из .xlsx: добавлено ${imp.added || 0} мес. (пропущено ${imp.skipped || 0})`);
    await refreshState();
  } catch (e) { showToast(e.message, true); }
}

/* ==========================================================================
   ACTIONS & EVENT BINDINGS
   ========================================================================== */
function _bindSelectAllOnFocus(el) {
  if (!el || el.dataset.selBound === "1") return;
  el.dataset.selBound = "1";
  let selectOnMouseUp = false;
  el.addEventListener("focus", () => {
    selectOnMouseUp = true;
    try { el.select(); } catch (_) {}
  });
  el.addEventListener("mouseup", (e) => {
    if (selectOnMouseUp) {
      e.preventDefault();
      selectOnMouseUp = false;
      try { el.select(); } catch (_) {}
    }
  });
  el.addEventListener("blur", () => {
    selectOnMouseUp = false;
  });
}

function _isAllSelected(el) {
  try {
    const len = String(el.value || "").length;
    return len === 0 || (el.selectionStart === 0 && el.selectionEnd === len);
  } catch (_) {
    return true;
  }
}

function _findManualCell(field, startIdx, step) {
  const all = Array.from(document.querySelectorAll(`.js-manual-in[data-field="${field}"]`))
    .filter((x) => !x.disabled)
    .sort((a, b) => Number(a.dataset.idx) - Number(b.dataset.idx));
  if (step === 0) {
    return all.find((x) => Number(x.dataset.idx) === startIdx) || null;
  }
  if (step > 0) {
    return all.find((x) => Number(x.dataset.idx) > startIdx) || null;
  }
  for (let i = all.length - 1; i >= 0; i--) {
    if (Number(all[i].dataset.idx) < startIdx) return all[i];
  }
  return null;
}

function _moveAndSelectCell(curEl, targetEl) {
  if (targetEl && targetEl !== curEl) {
    targetEl.focus();
    try { targetEl.select(); } catch (_) {}
  } else if (!targetEl && curEl) {
    curEl.blur();
  }
}

function bindDynamicInputs() {
  document.querySelectorAll(".js-manual-in").forEach((inp) => {
    _bindSelectAllOnFocus(inp);
    inp.addEventListener("change", () => updateManual(inp.dataset.name, inp.dataset.field, inp.value));
    inp.addEventListener("keydown", (e) => {
      const idx = Number(inp.dataset.idx);
      const fld = inp.dataset.field;
      if (e.key === "Enter") {
        e.preventDefault();
        const nextEl = _findManualCell(fld, idx, e.shiftKey ? -1 : 1);
        _moveAndSelectCell(inp, nextEl);
      } else if (e.key === "ArrowDown") {
        e.preventDefault();
        const nextEl = _findManualCell(fld, idx, 1);
        if (nextEl) _moveAndSelectCell(inp, nextEl);
      } else if (e.key === "ArrowUp") {
        e.preventDefault();
        const prevEl = _findManualCell(fld, idx, -1);
        if (prevEl) _moveAndSelectCell(inp, prevEl);
      } else if (e.key === "ArrowRight") {
        const atEnd = _isAllSelected(inp) || (inp.selectionStart === String(inp.value || "").length);
        if (atEnd && fld === "completed") {
          const rightEl = _findManualCell("new_clients", idx, 0);
          if (rightEl) {
            e.preventDefault();
            _moveAndSelectCell(inp, rightEl);
          }
        }
      } else if (e.key === "ArrowLeft") {
        const atStart = _isAllSelected(inp) || (inp.selectionEnd === 0);
        if (atStart && fld === "new_clients") {
          const leftEl = _findManualCell("completed", idx, 0);
          if (leftEl) {
            e.preventDefault();
            _moveAndSelectCell(inp, leftEl);
          }
        }
      }
    });
    inp.addEventListener("paste", async (e) => {
      const txt = (e.clipboardData || window.clipboardData).getData("text");
      if (txt && /[\n\r\t;]/.test(txt)) {
        e.preventDefault();
        try {
          const r = await apiPost("/api/paste-column", { text: txt, col: inp.dataset.field, start_index: Number(inp.dataset.idx) });
          showToast(`Вставлено строк из буфера: ${r.filled}`);
          await refreshState();
        } catch (err) { showToast(err.message, true); }
      }
    });
  });

  // Select-all on focus & arrow navigation for Red Races shift/SKU table
  const rrShifts = Array.from(document.querySelectorAll(".js-rr-shift"));
  const rrSkus = Array.from(document.querySelectorAll(".js-rr-sku"));
  [rrShifts, rrSkus].forEach((col, cIdx) => {
    col.forEach((inp, rIdx) => {
      _bindSelectAllOnFocus(inp);
      inp.addEventListener("keydown", (e) => {
        if (e.key === "ArrowDown" || (e.key === "Enter" && !e.shiftKey)) {
          const t = col[rIdx + 1];
          if (t) { e.preventDefault(); _moveAndSelectCell(inp, t); }
        } else if (e.key === "ArrowUp" || (e.key === "Enter" && e.shiftKey)) {
          const t = col[rIdx - 1];
          if (t) { e.preventDefault(); _moveAndSelectCell(inp, t); }
        } else if (e.key === "ArrowRight" && cIdx === 0 && (_isAllSelected(inp) || inp.selectionStart === String(inp.value || "").length)) {
          const t = rrSkus[rIdx];
          if (t) { e.preventDefault(); _moveAndSelectCell(inp, t); }
        } else if (e.key === "ArrowLeft" && cIdx === 1 && (_isAllSelected(inp) || inp.selectionEnd === 0)) {
          const t = rrShifts[rIdx];
          if (t) { e.preventDefault(); _moveAndSelectCell(inp, t); }
        }
      });
    });
  });

  // Select-all on focus for numeric inputs in Services catalog & Thermometer targets
  document.querySelectorAll(".svc-input-sm, #th-t-0, #th-t-1, #th-t-2").forEach(_bindSelectAllOnFocus);

  // v 3.1.6: Live dirty-state watchers for Save buttons
  _watchDirtyForm(
    "#th-t-0, #th-t-1, #th-t-2, #th-r-0, #th-r-1, #th-r-2, #th-title, #th-metric",
    "btn-save-thermo"
  );
  _watchDirtyForm(
    "#set-kmin, #set-kgood, #set-rmin, #set-rgood, #bon-enabled, #bon-t1k, #bon-t1p, #bon-rev, #bon-t2k, #bon-t2p, #bon-gp, #bon-lk, #bon-ld, #bon-tdg, #bon-tdb, #bon-tgg, #bon-tgb, #bon-gben, #bon-gbmin, #bon-gbamt, #bon-rben, #bon-rbmin, #bon-rbamt",
    "btn-save-svc-bonuses"
  );
  _watchDirtyForm(
    "#rr-load, #rr-rev, #rr-comm, #rr-foc, .js-rr-shift, .js-rr-sku, #rrc-title, #rrc-kplan, #rrc-kfirst, #rrc-kstop, #rrc-shifts, #rrc-prem1, #rrc-aload, #rrc-aprize, #rrc-assort, #rrc-potrev, #rrc-potchk, #rrc-potamt",
    "btn-save-red-races"
  );
  _watchDirtyForm(
    "#set-salon, #set-brand, #set-tagline, #set-logo, #set-dl-dir, #set-start-shift, #set-rs-sum, #set-rs-gr, #set-rs-rev, #set-rs-nc, #tg-token, #tg-chat, #tg-thread, #ab-en",
    "btn-save-settings"
  );
  syncSvcCatalogSaveBtn();
}

function _readControlVal(el) {
  if (!el) return "";
  if (el.type === "checkbox" || el.type === "radio") return el.checked ? "1" : "0";
  return String(el.value ?? "").trim();
}

function _watchDirtyForm(selector, btnId) {
  const btn = document.getElementById(btnId);
  if (!btn) return;
  const controls = Array.from(document.querySelectorAll(selector));
  if (!controls.length) return;
  const snap = controls.map(_readControlVal);
  const check = () => {
    let dirty = false;
    controls.forEach((el, i) => {
      const changed = _readControlVal(el) !== snap[i];
      if (changed) dirty = true;
      if (el.type !== "checkbox" && el.type !== "radio") {
        el.classList.toggle("input-dirty", changed);
      }
    });
    btn.classList.toggle("btn-save-dirty", dirty);
  };
  controls.forEach((el) => {
    el.addEventListener("input", check);
    el.addEventListener("change", check);
  });
}

let PENDING_NAV_ACTION = null;

function _getActiveDirtyContext() {
  const specs = [
    { id: "btn-save-thermo", label: "Термометр (ступени и награды)", save: () => saveThermoCfg() },
    { id: "btn-save-svc-catalog", label: "Услуги и КПД → Каталог услуг", save: () => saveServicesCatalog(), discard: () => { SVC_DRAFT = null; } },
    { id: "btn-save-svc-bonuses", label: "Услуги и КПД → Нормы и премии", save: () => saveBonusesSettings() },
    { id: "btn-save-red-races", label: "Заезды месяца → Параметры и смены", save: () => saveRedRacesConfig() },
    { id: "btn-save-settings", label: "Настройки", save: () => saveCurrentSettingsTab() },
  ];
  for (const sp of specs) {
    const btn = document.getElementById(sp.id);
    if (btn && btn.classList.contains("btn-save-dirty")) return sp;
  }
  return null;
}

function _guardUnsavedBefore(actionFn) {
  const dirty = _getActiveDirtyContext();
  if (!dirty) {
    actionFn();
    return;
  }
  PENDING_NAV_ACTION = { dirty, run: actionFn };
  document.getElementById("info-modal-title").textContent = "💾 Сохранить изменения?";
  document.getElementById("info-modal-body").innerHTML = `
    <div style="display:flex;flex-direction:column;gap:10px;">
      <div class="inline-banner">В разделе <b>«${esc(dirty.label)}»</b> есть несохранённые изменения.</div>
      <div style="font-size:12.5px;color:var(--muted);">Если перейти сейчас без сохранения, внесённые правки на этой вкладке будут потеряны.</div>
    </div>`;
  document.getElementById("info-modal-foot").innerHTML = `
    <div class="card-toolbar-group">
      <button class="btn-primary-pill" onclick="confirmUnsavedSaveAndGo()">💾 Сохранить и перейти</button>
      <button class="btn-ghost-pill" onclick="confirmUnsavedDiscardAndGo()">Не сохранять</button>
    </div>
    <button class="btn-ghost-pill" onclick="cancelUnsavedNav()">Остаться</button>`;
  openModal("info-modal");
}

async function confirmUnsavedSaveAndGo() {
  const pend = PENDING_NAV_ACTION;
  PENDING_NAV_ACTION = null;
  closeModal("info-modal");
  if (!pend) return;
  try {
    await pend.dirty.save();
  } catch (e) {
    showToast(e.message || "Ошибка сохранения", true);
    return;
  }
  pend.run();
}

function confirmUnsavedDiscardAndGo() {
  const pend = PENDING_NAV_ACTION;
  PENDING_NAV_ACTION = null;
  closeModal("info-modal");
  if (!pend) return;
  if (pend.dirty && typeof pend.dirty.discard === "function") pend.dirty.discard();
  pend.run();
}

function cancelUnsavedNav() {
  PENDING_NAV_ACTION = null;
  closeModal("info-modal");
}

function _doSwitchView(view, subtab = null) {
  ACTIVE_VIEW = view;
  if (view === "reports" && subtab) REPORT_SUBTAB = subtab;
  if (view === "tools") ACTIVE_TOOL = subtab || "";
  if (view === "races" && subtab) RACE_SUBTAB = subtab;
  if (view === "yearly" && subtab) YEARLY_SUBTAB = subtab;
  if (view === "services" && subtab) SVC_SUBTAB = subtab;
  if (view === "settings" && subtab) SETTINGS_SUBTAB = subtab;
  renderSidebar();
  renderActiveView();
  renderDynamicPill();
  const ma = document.getElementById("main-area");
  if (ma) {
    ma.classList.remove("lg-view-anim");
    void ma.offsetWidth;
    ma.classList.add("lg-view-anim");
  }
}

function switchView(view, subtab = null) {
  if (view === ACTIVE_VIEW && !subtab) return;
  _guardUnsavedBefore(() => _doSwitchView(view, subtab));
}
function setSvcSubtab(id) {
  if (id === SVC_SUBTAB) return;
  _guardUnsavedBefore(() => { SVC_SUBTAB = id; renderActiveView(); });
}
function setReportSubtab(id) { REPORT_SUBTAB = id; renderActiveView(); }
function setYearlySubtab(id) { YEARLY_SUBTAB = id; renderActiveView(); }
function openTool(id) {
  if (id === ACTIVE_TOOL) return;
  _guardUnsavedBefore(() => { ACTIVE_TOOL = id; renderActiveView(); });
}
function setRaceSubtab(id) {
  if (id === RACE_SUBTAB) return;
  _guardUnsavedBefore(() => { RACE_SUBTAB = id; renderActiveView(); });
}

async function setPeriod(per) {
  await apiPost("/api/set-period", { period: per });
  await refreshState();
}

async function setMotOption(key, val) {
  await apiPost("/api/mot/options", { [key]: val });
  await refreshState();
}

async function loadLatestXls() {
  try {
    const r = await apiPost("/api/load-latest");
    showToast(r.message || "Обновлено", !r.ok);
    await refreshState();
  } catch (e) { showToast(e.message, true); }
}

async function browseFile(kind, applyToRaces = false) {
  try {
    const r = await apiPost("/api/browse-file", { kind, apply_to_races: applyToRaces });
    if (r.cancelled) return;
    if (kind === "occupancy" && r.occupancy) {
      showToast(`Заполненность загружена: ${r.occupancy.salon_occupancy_pct}%`);
    } else if (kind === "sales" && r.sales) {
      showToast(applyToRaces ? "Ассортимент перенесён в «Заезды месяца»!" : `Загружено: ${r.sales.filename}`);
    } else {
      showToast(`Загружен файл: ${r.filename || "OK"}`);
    }
    await refreshState();
  } catch (e) { showToast(e.message, true); }
}

async function updateManual(name, field, value) {
  try {
    await apiPost("/api/update-manual", { name, field, value });
    await refreshState();
  } catch (e) { showToast(e.message, true); }
}

async function exportExcel(kind, askPath) {
  try {
    const r = await apiPost("/api/export/excel", { kind, ask_path: !!askPath });
    if (!r.cancelled) showToast(`Excel готов: ${r.filename}`);
    await refreshState();
  } catch (e) { showToast(e.message, true); }
}

async function exportDocx(kind, taId) {
  try {
    const text = document.getElementById(taId).value;
    const r = await apiPost("/api/export/docx", { kind, text });
    if (!r.cancelled) showToast(`Word сохранён: ${r.filename}`);
  } catch (e) { showToast(e.message, true); }
}

async function openPreviewPng(kind, master = "") {
  try {
    const r = await apiPost("/api/preview/png", { kind, master });
    CURRENT_PNG_TOKEN = r.token;
    CURRENT_PNG_TITLE = r.title;
    document.getElementById("png-modal-title").textContent = r.title;
    document.getElementById("png-modal-img").src = r.data_url;
    openModal("png-modal");
  } catch (e) { showToast(e.message, true); }
}

async function copyMotText(kind) {
  try {
    const r = await apiPost("/api/mot/copy-text", { kind });
    await copyText(r.text, "Текст скопирован в буфер обмена");
  } catch (e) { showToast(e.message, true); }
}

async function sendMotTg(kind, pngKind) {
  try {
    const rTxt = await apiPost("/api/mot/copy-text", { kind });
    openTgConfirmModal({
      title: "Предпросмотр отправки в рабочий чат",
      recipientLabel: "Рабочий чат Telegram",
      text: rTxt.text || "",
      pngKind: pngKind || "",
      onConfirm: async (finalText) => {
        const r = await apiPost("/api/telegram/send", { target: "work", text: finalText, png_kind: pngKind || undefined });
        showToast(r.ok ? "Отправлено в рабочий чат Telegram!" : (r.error || "Ошибка отправки"), !r.ok);
        return !!r.ok;
      },
    });
  } catch (e) { showToast(e.message, true); }
}

async function sendSimpleTg(pngKind) {
  openTgConfirmModal({
    title: "Предпросмотр отправки итогов",
    recipientLabel: "Рабочий чат Telegram",
    text: `📊 Итоги месяца — ${STATE.selected_period}`,
    pngKind: pngKind || "",
    onConfirm: async (finalText) => {
      const r = await apiPost("/api/telegram/send", { target: "work", text: finalText, png_kind: pngKind || undefined });
      showToast(r.ok ? "Итоги отправлены в рабочий чат!" : (r.error || "Ошибка"), !r.ok);
      return !!r.ok;
    },
  });
}

async function sendCustomTg(taId, target, pngKind) {
  const text = (document.getElementById(taId)?.value || "");
  const recLbl = target === "admins" ? "Администраторы (в личку)" : "Рабочий чат Telegram";
  openTgConfirmModal({
    title: "Предпросмотр отправки в Telegram",
    recipientLabel: recLbl,
    text,
    pngKind: pngKind || "",
    onConfirm: async (finalText) => {
      const r = await apiPost("/api/telegram/send", { target, text: finalText, png_kind: pngKind || undefined });
      showToast(r.ok ? "Отправлено в Telegram!" : (r.error || "Ошибка"), !r.ok);
      return !!r.ok;
    },
  });
}

async function sendRedMondayTg() {
  openTgConfirmModal({
    title: "Понедельничный срез «Заезды месяца»",
    recipientLabel: "Рабочий чат Telegram",
    text: (STATE.red_races && STATE.red_races.monday_text) || "",
    pngKind: "red_monday",
    onConfirm: async (finalText) => {
      const r = await apiPost("/api/telegram/send", { target: "work", text: finalText, png_kind: "red_monday" });
      showToast(r.ok ? "Понедельничный срез + PNG отправлены!" : (r.error || "Ошибка"), !r.ok);
      return !!r.ok;
    },
  });
}

async function decrementReview() {
  const person = document.getElementById("rev-person")?.value;
  if (!person) return;
  try {
    const r = await apiPost("/api/reviews/decrement", { person });
    if (r.ok) {
      showToast(`−1 отзыв → ${person}`);
      await refreshState();
    } else {
      showToast("Нет отзывов для отката", true);
    }
  } catch (e) { showToast(e.message, true); }
}

async function addQuickReview() {
  const person = document.getElementById("rev-person").value;
  const platform = document.getElementById("rev-plat").value;
  const comment = document.getElementById("rev-comm").value;
  if (!person) return;
  await apiPost("/api/reviews/add", { person, platform, comment });
  showToast(`+1 отзыв (${platform}) → ${person}`);
  await refreshState();
}

async function saveCheckpoint() {
  await apiPost("/api/race/checkpoint");
  showToast("Чекпоинт гонки сохранён!");
  await refreshState();
}

function applySprintPreset(idx) {
  const pr = (STATE.motivation.sprint_presets || [])[idx];
  if (!pr) return;
  Object.assign(SPRINT_DRAFT, {
    title: pr.title, mode: pr.mode, metric: pr.metric,
    target: String(pr.target ?? 0), prize: pr.prize, note: pr.note || "",
    selected_services: [], service_keywords: pr.service_keywords || [],
  });
  renderActiveView();
}

async function spinRoulette() {
  try {
    const r = await apiPost("/api/sprint/roulette");
    const pk = r.picked;
    Object.assign(SPRINT_DRAFT, {
      title: pk.title, mode: pk.mode, metric: pk.metric,
      target: pk.target ? String(pk.target) : "", prize: pk.prize,
      note: pk.note, selected_services: pk.selected_services || [],
    });
    renderActiveView();
    showToast("🎲 Рулетка выбрала: " + pk.title);
  } catch (e) { showToast(e.message, true); }
}

async function startSprint(announce) {
  try {
    const payload = {
      title: document.getElementById("sp-title").value.trim(),
      prize: document.getElementById("sp-prize").value.trim(),
      mode: document.getElementById("sp-mode").value,
      metric: document.getElementById("sp-metric")?.value || SPRINT_DRAFT.metric,
      target: Number(String(document.getElementById("sp-target").value || 0).replace(/\s+/g, "").replace(",", ".")),
      note: document.getElementById("sp-note")?.value.trim() || SPRINT_DRAFT.note,
      selected_services: SPRINT_DRAFT.selected_services || [],
      service_keywords: SPRINT_DRAFT.service_keywords || [],
    };
    await apiPost("/api/sprint/start", payload);
    showToast("Старт квеста зафиксирован!");
    await refreshState();
    if (announce) {
      const rTxt = await apiPost("/api/mot/copy-text", { kind: "sprint", mode: "start" });
      await apiPost("/api/telegram/send", { target: "work", text: rTxt.text });
      showToast("Анонс старта отправлен в Telegram!");
    }
  } catch (e) { showToast(e.message, true); }
}

async function finishSprint() {
  await apiPost("/api/sprint/finish");
  showToast("Квест завершён и перенесён в архив");
  await refreshState();
}

async function switchBranch(id) {
  _guardUnsavedBefore(async () => {
    SVC_DRAFT = null;
    await apiPost("/api/branch/switch", { id });
    showToast("Филиал переключён");
    await refreshState();
  });
}

async function toggleTheme() {
  const next = STATE.theme === "dark" ? "light" : "dark";
  applyTheme(next);
  await apiPost("/api/settings/save", { theme: next });
  await refreshState();
}

async function toggleOpenExcel() {
  await apiPost("/api/settings/save", { open_after_save: !STATE.open_after_save });
  await refreshState();
}

async function openReportsFolder() { await apiPost("/api/open-folder"); }

/* ---- Modals: Shelf Analysis, Admin Guide, YCLIENTS Help, Add Branch ---- */
function openShelfAnalysisModal() {
  const sa = STATE.motivation.sales_analysis;
  document.getElementById("info-modal-title").textContent = "Разбор полки и ассортимент";
  let body = `<div class="card-toolbar" style="margin-bottom:12px;">
    <button class="btn-primary-pill" onclick="pickShelfFile()">🛍 Выбрать файл продаж (.xls)</button>
    ${sa ? `<div class="card-toolbar-group">
      <button class="btn-ghost-pill" onclick="openPreviewPng('sales_analysis')">${appleIco("picture")} PNG-карточка</button>
      <button class="btn-ghost-pill" onclick="copyMotText('sales_analysis')">📋 Копировать</button>
    </div>` : ""}
  </div>`;
  if (!sa) {
    body += `<div class="empty-state"><h3>Загрузите кастомную выгрузку «Анализ продаж товаров (.xls)»</h3><p>Отделит косметику от сертификатов и кофе, покажет ассортимент по сотрудникам и топ брендов.</p></div>`;
  } else {
    const cos = sa.by_category.cosmetics;
    body += `<div class="kpi-strip" style="margin-bottom:12px;">
      <div class="kpi-cell"><div class="kpi-lbl">Косметика (полка)</div><div class="kpi-val">${fmtRub(cos.revenue)}</div><div class="kpi-sub">${cos.sku_count} поз. • ${cos.qty} шт.</div></div>
      <div class="kpi-cell"><div class="kpi-lbl">Топ бренд</div><div class="kpi-val">${(sa.by_brand && sa.by_brand[0]) ? esc(sa.by_brand[0].brand) : "—"}</div><div class="kpi-sub">${(sa.by_brand && sa.by_brand[0]) ? fmtRub(sa.by_brand[0].revenue) : ""}</div></div>
      <div class="kpi-cell"><div class="kpi-lbl">Сертификаты</div><div class="kpi-val">${fmtRub(sa.by_category.certificates.revenue)}</div><div class="kpi-sub">${sa.by_category.certificates.qty} шт. (вне полки)</div></div>
      <div class="kpi-cell"><div class="kpi-lbl">Кофе / бар</div><div class="kpi-val">${fmtRub(sa.by_category.bar.revenue)}</div><div class="kpi-sub">${sa.by_category.bar.qty} шт.</div></div>
    </div>`;
    if (sa.staff_rows && sa.staff_rows.length) {
      body += `<div class="table-wrap"><table class="v3-table">
        <thead><tr><th class="ctr">#</th><th>Сотрудник</th><th class="ctr">Роль</th><th class="ctr">Позиций</th><th class="num">Выручка</th><th>Проданные позиции</th></tr></thead>
        <tbody>${sa.staff_rows.map((r, i) => `<tr>
          <td class="ctr">${i + 1}</td><td class="name-strong">${esc(r.name)}</td>
          <td class="ctr"><span class="badge ${r.role === "admin" ? "ok" : "muted"}">${esc(r.role_label)}</span></td>
          <td class="ctr"><span class="badge good">${r.sku_count} поз.</span></td>
          <td class="num">${fmtRub(r.revenue)}</td>
          <td style="font-size:12px;color:var(--muted)">${esc((r.items_list || []).join(", "))}</td>
        </tr>`).join("")}</tbody></table></div>`;
    }
  }
  document.getElementById("info-modal-body").innerHTML = body;
  document.getElementById("info-modal-foot").innerHTML = `<button class="btn-ghost-pill" onclick="openHelpModal()">❓ Как настроить выгрузку?</button><button class="btn-ghost-pill" onclick="closeModal('info-modal')">Закрыть</button>`;
  openModal("info-modal");
}

async function pickShelfFile() {
  await browseFile("sales", true);
  openShelfAnalysisModal();
}

function openAdminGuideModal() {
  document.getElementById("info-modal-title").textContent = "Гид админа — ритм смены, игры и инструменты";
  const g = STATE.guides || {};
  const presets = (STATE.motivation && STATE.motivation.sprint_presets) ? STATE.motivation.sprint_presets : [];
  const modeMap = { easy_personal: "Личный порог", easy_team: "Командный замес", race: "Блиц-гонка" };

  const rhythmHtml = (g.admin_rhythm || []).map(([h, items]) => `<div style="margin-bottom:12px;"><div class="name-strong" style="color:var(--accent-link);margin-bottom:4px;">${esc(h)}</div>${items.map((it) => `<div style="margin-left:8px;color:var(--fg-soft);margin-bottom:2px;">${esc(it)}</div>`).join("")}</div>`).join("");

  const gamesHtml = presets.length ? `
    <div style="margin-top:14px;">
      <div class="name-strong" style="color:var(--accent-link);margin-bottom:6px;">🎮 Шпаргалка по 8 играм смены («Инструменты → Игры и Блиц»)</div>
      <div class="table-wrap"><table class="v3-table">
        <thead><tr><th>Игра</th><th class="ctr">Формат</th><th>Суть / цель</th><th>Приз по умолчанию</th></tr></thead>
        <tbody>${presets.map((pr) => `<tr>
          <td class="name-strong" style="white-space:nowrap;">${esc((pr.emoji || "⚡") + " " + pr.btn_label)}</td>
          <td class="ctr"><span class="badge ${pr.mode === "easy_team" ? "good" : (pr.mode === "race" ? "warn" : "ok")}">${esc(modeMap[pr.mode] || pr.mode)}</span></td>
          <td style="font-size:12px;">${esc(pr.tagline || pr.title)}</td>
          <td style="font-size:12px;color:var(--muted);">${esc(pr.prize || "—")}</td>
        </tr>`).join("")}</tbody>
      </table></div>
    </div>` : "";

  const catHtml = `
    <div style="margin-top:14px;">
      <div class="name-strong" style="color:var(--accent-link);margin-bottom:6px;">📌 Справочник всех разделов и инструментов</div>
      <div class="table-wrap"><table class="v3-table">
        <thead><tr><th>Инструмент</th><th>Когда</th><th>Назначение</th></tr></thead>
        <tbody>${(g.admin_catalog || []).map((c) => `<tr><td class="name-strong">${esc(c.name)}</td><td style="color:var(--accent-link);font-size:12px;">${esc(c.when)}</td><td style="font-size:12px;">${esc(c.desc)}</td></tr>`).join("")}</tbody>
      </table></div>
    </div>`;

  document.getElementById("info-modal-body").innerHTML = rhythmHtml + gamesHtml + catHtml;
  document.getElementById("info-modal-foot").innerHTML = `
    <div class="card-toolbar-group">
      <button class="btn-primary-pill" onclick="copyText(STATE.guides.admin_copy_text, 'Памятка для нового админа скопирована!')">📋 Скопировать памятку для нового админа</button>
      <button class="btn-ghost-pill" onclick="closeModal('info-modal'); switchView('tools', 'sprint')">🎮 Открыть игры смены →</button>
    </div>
    <button class="btn-ghost-pill" onclick="closeModal('info-modal')">Закрыть</button>`;
  openModal("info-modal");
}

function openHelpModal() {
  document.getElementById("info-modal-title").textContent = "Справка YCLIENTS — где брать данные и выгрузки";
  document.getElementById("info-modal-body").innerHTML = `
    <div style="display:flex;flex-direction:column;gap:14px;color:var(--fg-soft);">
      <div class="inline-banner">
        <div class="name-strong" style="color:var(--accent-link);margin-bottom:4px;">👤 Завершённые записи (колонка «Завершённых» в «Отчёт и КПД»)</div>
        <div><b>YCLIENTS → Аналитика → Основные показатели → выбрать нужный период → выбрать мастера → блок «Завершённых»</b>.</div>
        <div style="font-size:12px;color:var(--muted);margin-top:4px;font-weight:500;">Этот показатель YCLIENTS не выгружает в .xls, поэтому он вводится вручную (клик сразу выделяет число, работают стрелки ↑↓←→ и вставка столбца Ctrl+V из Excel).</div>
      </div>
      <div><div class="name-strong" style="color:var(--accent-link);">1. Динамика по сотрудникам (.xls — основной файл)</div>YCLIENTS → Аналитика → Отчёты → По сотрудникам в динамике → Выбрать период → Выгрузить в Excel.</div>
      <div><div class="name-strong" style="color:var(--accent-link);">2. Статистика возвращаемости (.xls)</div>YCLIENTS → Аналитика → Отчёты → Возвращаемость → Период 3 месяца → Выгрузить в Excel.</div>
      <div><div class="name-strong" style="color:var(--accent-link);">3. Заполненность (.xls — смены, загрузка % и ₽/смену)</div>YCLIENTS → Аналитика → Отчёты (Новое) → Заполненность → Скачать (↓) → загрузить в «Заезды месяца». Количество смен автоматически подтянется также в <b>«Разбор 1-на-1»</b> (среднедневная выручка) и в персональные листы <b>годового Excel («Динамика за год»)</b>.</div>
      <div><div class="name-strong" style="color:var(--accent-link);">4. Фактические новые клиенты (выгрузка не нужна)</div>Отмечайте новых гостей по ходу дня на вкладке <b>«Смена»</b> кнопкой «+1 Новый» (с временем и заметкой) — цифры сами попадут в колонку «Новых», в расчёт постоянных/новых в «Разборе 1-на-1» и в лист Excel «Новые клиенты» для сверки с YCLIENTS.</div>
      <div><div class="name-strong" style="color:var(--accent-link);">5. Кастомная выгрузка «Анализ продаж товаров» (.xls)</div><pre class="selectable" style="white-space:pre-wrap;background:var(--seg-bg);border:1px solid var(--border);padding:12px;border-radius:12px;font-family:inherit;font-size:12.5px;margin-top:6px;">${esc(STATE.guides.custom_goods_guide)}</pre></div>
    </div>`;
  document.getElementById("info-modal-foot").innerHTML = `<button class="btn-primary-pill" onclick="copyText(STATE.guides.custom_goods_guide, 'Инструкция кастомной выгрузки скопирована!')">📋 Скопировать памятку</button><button class="btn-ghost-pill" onclick="closeModal('info-modal')">Закрыть</button>`;
  openModal("info-modal");
}

function openAddBranchModal() {
  document.getElementById("info-modal-title").textContent = "Добавить филиал";
  document.getElementById("info-modal-body").innerHTML = `
    <div class="form-field">
      <label>Название нового филиала</label>
      <input class="v3-input" id="new-branch-name" placeholder="Например: Филиал на Поле" />
      <div style="font-size:12px;color:var(--muted);margin-top:6px;">Каталог услуг и базовые настройки автоматически скопируются из текущего филиала.</div>
    </div>`;
  document.getElementById("info-modal-foot").innerHTML = `<span></span><div class="card-toolbar-group">
    <button class="btn-ghost-pill" onclick="closeModal('info-modal')">Отмена</button>
    <button class="btn-primary-pill" onclick="confirmAddBranch()">+ Создать филиал</button>
  </div>`;
  openModal("info-modal");
  setTimeout(() => document.getElementById("new-branch-name")?.focus(), 40);
}

async function confirmAddBranch() {
  const nm = (document.getElementById("new-branch-name")?.value || "").trim();
  if (!nm) return;
  try {
    await apiPost("/api/branch/create", { name: nm });
    closeModal("info-modal");
    showToast(`Филиал «${nm}» создан!`);
    await refreshState();
  } catch (e) { showToast(e.message, true); }
}


/* ==========================================================================
   VIEW 2.5: ИНСТРУМЕНТЫ (ALL 9 PORTED V2 TOOLS IN SILVEX STYLE!)
   ========================================================================== */
function renderToolsView() {
  const t = STATE.tools;
  const mot = STATE.motivation;
  const hero = renderHero(
    "Игры, коучинг, планёрки и печать для команды",
    "Инструменты",
    `<button class="btn-primary-pill" onclick="openWeeklyWizardModal()" data-tip="Мастер недели (рассылка за 1 минуту)|Пакетная отправка понедельника/среды: обновляет .xls, шлёт посты + PNG в чат и приватную шпаргалку админам.">${appleIco("rocket")} Мастер недели</button>`,
    `<button class="btn-ghost-pill" onclick="loadLatestXls()" data-tip="Обновить .xls|Подхватывает самую новую выгрузку динамики из папки «Загрузки».">${appleIco("bolt")} Обновить .xls</button>`
  );

  // Live statuses for the 3x3 Tool Hub cards
  const th = t.thermometer;
  const thPct = th ? Math.min(100, Math.round((th.overall_pct || 0) * 100)) : 0;
  const spAct = mot.sprint && mot.sprint.active;
  const dlAct = t.duels && t.duels.active;
  const maxBingo = (t.bingos || []).reduce((mx, x) => Math.max(mx, x.done_count || 0), 0);
  const attnCnt = (t.coaching || []).filter((x) => x.needs_attention).length;
  const hofCnt = (t.hof && t.hof.nominations ? t.hof.nominations.length : 0);
  const simGain = t.simulator ? t.simulator.extra_rev : 0;
  const leadName = mot.addons && mot.addons.rows && mot.addons.rows[0] ? mot.addons.rows[0].master : "";

  const catalog = [
    {
      id: "race", icon: "fire", title: "Гонка и админу",
      desc: "Пост-гонка для рабочего чата, приватная шпаргалка админу на смену и фиксация чекпоинта.",
      badge: leadName ? `Лидер: ${leadName}` : "Сводка смены", badgeTone: "ok",
    },
    {
      id: "sprint", icon: "bolt", title: "Игры и Блиц",
      desc: "No Pain No Gain, No Money No Honey, Easy Money, All In, King of the Hill + рулетка дня.",
      badge: spAct ? "Идёт игра" : "8 игр смены", badgeTone: spAct ? "good" : "muted",
    },
    {
      id: "duels", icon: "duels", title: "Дуэли / Дуэты",
      desc: "Недельные битвы 1-на-1 или дуэты «сильный + новичок» с автоподбором пар.",
      badge: dlAct ? "Идут дуэли" : "Автоподбор пар", badgeTone: dlAct ? "good" : "muted",
    },
    {
      id: "bingo", icon: "bingo", title: "Бинго 3×3",
      desc: "9 автопроверяемых целей для каждого мастера: линия — бонус, все 9 — суперприз.",
      badge: `Макс: ${maxBingo}/9`, badgeTone: maxBingo >= 5 ? "good" : "ok",
    },
    {
      id: "thermo", icon: "thermo", title: "Термометр",
      desc: "Общая шкала прогресса салона к 3 ступеням командных наград + PNG для чата.",
      badge: th ? `${th.current}/${th.max_target} (${thPct}%)` : "3 ступени", badgeTone: thPct >= 80 ? "good" : "ok",
    },
    {
      id: "hof", icon: "medal", title: "Аллея славы",
      desc: "Номинации месяца (Прорыв, Снайпер допов, Король витрины, Отзывы) + открытка PNG.",
      badge: `${hofCnt} номинаций`, badgeTone: "ok",
    },
    {
      id: "coaching", icon: "coaching", title: "Разбор 1-на-1" + (getAccessInfo().can_director ? "" : " 🔒"),
      desc: "Личная выручка, ₽/смену, сравнение услуг с салоном, 2 задачи со скриптами и журнал бесед.",
      badge: !getAccessInfo().can_director ? "🔒 Упр. / Рук." : (attnCnt > 0 ? `${attnCnt} на разбор` : "Все в норме"),
      badgeTone: !getAccessInfo().can_director ? "muted" : (attnCnt > 0 ? "bad" : "good"),
    },
    {
      id: "simulator", icon: "sliders", title: "Симулятор «Что если»" + (getAccessInfo().can_director ? "" : " 🔒"),
      desc: "3 живых ползунка для планёрки: рост выручки, командного котла и премии каждого мастера.",
      badge: !getAccessInfo().can_director ? "🔒 Упр. / Рук." : (simGain > 0 ? `+${fmtRub(simGain)}` : "Планёрка"),
      badgeTone: !getAccessInfo().can_director ? "muted" : (simGain > 0 ? "good" : "ok"),
    },
    {
      id: "a4", icon: "printer", title: "Лист А4 (в стафф)",
      desc: "Печатная страница А4 (PDF и PNG) на стену: рейтинги, термометр и 5 правил КПД.",
      badge: "PDF / PNG", badgeTone: "muted",
    },
  ];

  // Mode A: 3x3 Tool Hub Showcase Grid
  if (!ACTIVE_TOOL) {
    return `${hero}
      <div class="tools-hub-grid">
        ${catalog.map((c) => `<button class="tool-hub-card" onclick="openTool('${c.id}')">
          <div class="tool-hub-top">
            <span class="tool-hub-ico">${appleIco(c.icon, "apple-ico-hub")}</span>
            <span class="badge ${c.badgeTone}">${esc(c.badge)}</span>
          </div>
          <div class="tool-hub-title">${esc(c.title)}</div>
          <div class="tool-hub-desc">${esc(c.desc)}</div>
        </button>`).join("")}
      </div>`;
  }

  // Mode B: Opened Tool with clean flat top bar (← Все инструменты + compact quick chips, NO bulky oval!)
  const curMeta = catalog.find((c) => c.id === ACTIVE_TOOL) || catalog[0];
  let inner = "";
  if (ACTIVE_TOOL === "race") inner = renderMotRace(mot.race);
  else if (ACTIVE_TOOL === "sprint") inner = renderMotSprint(mot.sprint);
  else if (ACTIVE_TOOL === "duels") inner = renderToolDuels(t.duels, t.duels_archive || []);
  else if (ACTIVE_TOOL === "bingo") inner = renderToolBingo(t.bingos || []);
  else if (ACTIVE_TOOL === "thermo") inner = renderToolThermo(t.thermometer, t.thermometer_cfg);
  else if (ACTIVE_TOOL === "hof") inner = renderToolHof(t.hof);
  else if (ACTIVE_TOOL === "coaching") inner = renderToolCoaching(t.coaching || []);
  else if (ACTIVE_TOOL === "simulator") inner = renderToolSimulator(t.simulator);
  else if (ACTIVE_TOOL === "a4") inner = renderToolA4(t.a4);

  return `${hero}
    <section class="glass-card">
      <div class="tool-open-bar">
        <div class="tool-back-group">
          <button class="btn-ghost-pill" style="padding:6px 12px;" onclick="openTool('')">← Все инструменты</button>
          <span class="tool-current-title" style="display:inline-flex;align-items:center;gap:7px;">${appleIco(curMeta.icon)} ${esc(curMeta.title)}</span>
        </div>
        <div class="tool-quick-chips">
          ${catalog.map((c) => `<button class="tool-chip ${ACTIVE_TOOL === c.id ? "active" : ""}" onclick="openTool('${c.id}')" data-tip="${esc(c.title)}" style="display:inline-flex;align-items:center;gap:5px;">${appleIco(c.icon)} ${esc(c.title.split(" ")[0])}</button>`).join("")}
        </div>
      </div>
      ${inner}
    </section>`;
}

function renderToolPersonal(list) {
  if (!getAccessInfo().can_director) return renderPinLockGate("Личные (+₽)", "director");
  if (!list.length) return `<div class="empty-state"><h3>Нет загруженных мастеров</h3><p>Нажмите «⚡ Обновить .xls».</p></div>`;
  if (!PERSONAL_MASTER || !list.some((x) => x.master === PERSONAL_MASTER)) PERSONAL_MASTER = list[0].master;
  const cur = list.find((x) => x.master === PERSONAL_MASTER) || list[0];

  const msgMap = {
    full: cur.message,
    achievements: cur.achievements_message,
    money: cur.money_message,
    profile: cur.profile_message,
  };
  const activeText = msgMap[PERSONAL_MODE] || cur.message;
  const badges = (cur.profile_achievements && cur.profile_achievements.badges) || [];

  return `
    <div class="master-pills">
      ${list.map((c) => `<button class="master-pill ${c.master === cur.master ? "active" : ""}" onclick="selectPersonalMaster('${esc(c.master)}')">
        ${esc(c.master)}${c.kpd != null ? " · " + c.kpd.toFixed(2) : ""}
      </button>`).join("")}
    </div>
    ${cur.goal_banner ? `<div class="inline-banner ${cur.kpd != null && cur.kpd < STATE.thresholds.kpd_min ? "bad" : "good"}">${esc(cur.goal_banner)}</div>` : ""}
    <div class="card-toolbar">
      <div class="segmented-bar">
        <button class="seg-pill ${PERSONAL_MODE === "full" ? "active" : ""}" onclick="setPersonalMode('full')">Полный разбор</button>
        <button class="seg-pill ${PERSONAL_MODE === "achievements" ? "active" : ""}" onclick="setPersonalMode('achievements')">Достижения</button>
        <button class="seg-pill ${PERSONAL_MODE === "money" ? "active" : ""}" onclick="setPersonalMode('money')">Выгода (₽)</button>
        <button class="seg-pill ${PERSONAL_MODE === "profile" ? "active" : ""}" onclick="setPersonalMode('profile')">Профиль и значки (${(cur.profile_achievements || {}).unlocked_count || 0}/10)</button>
      </div>
      <span class="badge ${cur.tg_linked ? "good" : "muted"}">${cur.tg_linked ? "TG привязан (ID " + esc(cur.tg_id) + ")" : "TG не привязан"}</span>
    </div>
    ${PERSONAL_MODE === "profile" && badges.length ? `<div class="ach-pills">
      ${badges.map((b) => `<span class="ach-pill ${b.unlocked ? "unlocked" : ""}" title="${esc(b.desc + " — " + b.progress)}">${b.unlocked ? b.emoji : "🔒"} ${esc(b.title)}</span>`).join("")}
    </div>` : ""}
    <textarea class="v3-textarea" id="txt-personal-dm" style="min-height:240px;">${esc(activeText)}</textarea>
    <div class="card-toolbar">
      <div class="card-toolbar-group">
        <button class="btn-primary-pill" onclick="sendMasterDm('txt-personal-dm', '${esc(cur.master)}', 'personal')" data-tip="Отправить в личку|Отправляет выбранный текст и личную PNG-карточку напрямую мастеру в Telegram.">${TG_ICON_SVG} В личку ${esc(cur.master)} (+PNG)</button>
        <button class="btn-ghost-pill" onclick="openPreviewPng('personal', '${esc(cur.master)}')" data-tip="Личная PNG-карточка|Предпросмотр персональной карточки достижений, выгоды и значков мастера.">🖼 Предпросмотр PNG</button>
        <button class="btn-ghost-pill" onclick="copyText(document.getElementById('txt-personal-dm').value)" data-tip="Копировать текст|Копирует личное сообщение в буфер обмена.">📋 Копировать</button>
      </div>
      <button class="kpi-link" style="margin-top:0;" onclick="switchView('services', 'bonuses')" data-tip="Премии и планы|Перейти к настройке процентов с допов, планов и правил расчёта выгоды (₽).">Правила премий →</button>
    </div>`;
}
function selectPersonalMaster(m) { PERSONAL_MASTER = m; renderActiveView(); }
function setPersonalMode(m) { PERSONAL_MODE = m; renderActiveView(); }

function renderToolBingo(list) {
  if (!list.length) return `<div class="empty-state"><h3>Нет данных для Бинго</h3><p>Загрузите выгрузку .xls.</p></div>`;
  if (!BINGO_MASTER || !list.some((x) => x.master === BINGO_MASTER)) BINGO_MASTER = list[0].master;
  const b = list.find((x) => x.master === BINGO_MASTER) || list[0];

  return `
    <div class="master-pills">
      ${list.map((x) => `<button class="master-pill ${x.master === b.master ? "active" : ""}" onclick="selectBingoMaster('${esc(x.master)}')">
        ${esc(x.master)} (${x.done_count}/9)
      </button>`).join("")}
    </div>
    <div class="kpi-strip">
      <div class="kpi-cell"><div class="kpi-lbl">Закрыто ячеек</div><div class="kpi-val">${b.done_count} / 9</div><div class="kpi-sub">Автопроверка из .xls</div></div>
      <div class="kpi-cell"><div class="kpi-lbl">Линий (3 в ряд)</div><div class="kpi-val" style="color:${b.lines_count > 0 ? "var(--good)" : "var(--fg)"}">${b.lines_count}</div><div class="kpi-sub">Приз за линию: ${esc(b.line_prize || "бонус")}</div></div>
      <div class="kpi-cell"><div class="kpi-lbl">Полное Бинго (9/9)</div><div class="kpi-val" style="color:${b.full_bingo ? "var(--good)" : "var(--muted)"}">${b.full_bingo ? "СОБРАНО!" : "в процессе"}</div><div class="kpi-sub">Суперприз: ${esc(b.full_prize || "суперприз")}</div></div>
      <div class="kpi-cell"><div class="kpi-lbl">Telegram</div><div class="kpi-sub">${b.tg_linked ? "Личный ID привязан ✓" : "Нет личного ID"}</div><button class="kpi-link" onclick="openPreviewPng('bingo', '${esc(b.master)}')">Открыть PNG-карточку →</button></div>
    </div>
    <div class="bingo-grid">
      ${(b.cells || []).map((c) => `<div class="bingo-cell ${c.done ? "done" : ""}">
        <div class="bingo-cell-top">
          <div class="bingo-title">${esc(c.title)}</div>
          <span class="bingo-check">${c.done ? "✓" : "·"}</span>
        </div>
        <div class="bingo-prog">${c.done ? "Выполнено: " : "Сейчас: "}${esc(c.progress)}</div>
      </div>`).join("")}
    </div>
    <div class="card-toolbar">
      <div class="card-toolbar-group">
        <button class="btn-primary-pill" onclick="sendBingoDm('${esc(b.master)}')">${TG_ICON_SVG} Отправить Бинго в личку (+PNG)</button>
        <button class="btn-ghost-pill" onclick="openPreviewPng('bingo', '${esc(b.master)}')">🖼 PNG Бинго 3×3</button>
        <button class="btn-ghost-pill" onclick="copyText(STATE.tools.bingos.find(x=>x.master==='${esc(b.master)}').text, 'Бинго скопировано')">📋 Копировать текст</button>
      </div>
    </div>`;
}
function selectBingoMaster(m) { BINGO_MASTER = m; renderActiveView(); }

function renderToolThermo(th, cfg) {
  if (!th) return `<div class="empty-state"><h3>Нет данных</h3></div>`;
  const fv = (v) => th.is_rub ? fmtRub(v) : `${Math.round(v)} шт.`;
  const pct = Math.min(100, Math.round((th.overall_pct || 0) * 100));
  const lvs = (cfg && cfg.levels) || th.levels || [];
  return `
    <div class="card-toolbar">
      <div>
        <div class="name-strong" style="font-size:16px;">${appleIco("thermo")} ${esc(th.title)}</div>
        <div style="color:var(--muted);font-size:12.5px;">Сейчас: <b>${fv(th.current)}</b> из <b>${fv(th.max_target)}</b> (${pct}%) • Открыто ступеней: ${th.unlocked_count} из 3</div>
      </div>
      <div class="card-toolbar-group">
        <button class="btn-primary-pill" onclick="sendMotTg('thermo', 'thermo')">${TG_ICON_SVG} В рабочий чат (+PNG)</button>
        <button class="btn-ghost-pill" onclick="openPreviewPng('thermo')">🖼 PNG термометра</button>
        <button class="btn-ghost-pill" onclick="copyMotText('thermo')">📋 Копировать</button>
      </div>
    </div>
    <div class="thermo-bar-wrap"><div class="thermo-bar-fill" style="width:${Math.max(3, pct)}%"></div></div>
    <div class="milestone-grid">
      ${(th.levels || []).map((lv, idx) => `<div class="milestone-card ${lv.reached ? "done" : ""}">
        <div class="card-toolbar">
          <span class="badge ${lv.reached ? "good" : "muted"}">Ступень ${lv.index}</span>
          <span style="font-weight:700;color:var(--fg)">${fv(lv.target)}</span>
        </div>
        <div class="name-strong">${esc(lv.reward)}</div>
        <div style="font-size:11.5px;color:${lv.reached ? "var(--good)" : "var(--muted)"}">${lv.reached ? "✅ Разблокировано!" : "Осталось: " + fv(lv.remaining)}</div>
        <div style="display:flex;gap:6px;margin-top:6px;">
          <input class="v3-input" id="th-t-${idx}" value="${(lvs[idx] || lv).target}" style="width:82px;padding:5px 8px;font-size:12px;" title="Цель" />
          <input class="v3-input" id="th-r-${idx}" value="${esc((lvs[idx] || lv).reward)}" style="flex:1;padding:5px 8px;font-size:12px;" title="Награда" />
        </div>
      </div>`).join("")}
    </div>
    <div class="card-toolbar">
      <div class="card-toolbar-group">
        <input class="v3-input" id="th-title" value="${esc(th.title)}" style="width:260px;" />
        <select class="select-pill" id="th-metric">
          <option value="dopy_qty" ${th.metric === "dopy_qty" ? "selected" : ""}>Допы по зарубе (шт.)</option>
          <option value="dopy_sum" ${th.metric === "dopy_sum" ? "selected" : ""}>Сумма допов (₽)</option>
          <option value="goods_sum" ${th.metric === "goods_sum" ? "selected" : ""}>Продажи товаров (₽)</option>
          <option value="reviews_qty" ${th.metric === "reviews_qty" ? "selected" : ""}>Отзывы 5★ (шт.)</option>
        </select>
        <button class="btn-ghost-pill" id="btn-save-thermo" onclick="saveThermoCfg()" data-tip="Сохранить ступени термометра|Загорается зелёным при изменении целей, наград, названия или метрики.">✓ Сохранить ступени</button>
      </div>
    </div>`;
}

function renderToolHof(hof) {
  if (!hof || !(hof.nominations || []).length) return `<div class="empty-state"><h3>Нет номинаций</h3><p>Загрузите выгрузку .xls и введите завершённые записи.</p></div>`;
  return `
    <div class="hof-grid">
      ${hof.nominations.map((n) => `<div class="hof-card" style="--hof-accent:${esc(n.accent || "#5D7BFF")}">
        <div class="hof-kicker"><span>${esc(n.emoji || "🏅")}</span><span>${esc(n.title)}</span></div>
        <div class="hof-winner">${esc(n.winner)}</div>
        <div class="hof-metric">${esc(n.metric)}</div>
        <div class="hof-detail">${esc(n.detail)}</div>
      </div>`).join("")}
    </div>
    <div class="card-toolbar">
      <div class="card-toolbar-group">
        <button class="btn-primary-pill" onclick="sendHofTg()">${TG_ICON_SVG} Опубликовать в чате (+Открытка PNG)</button>
        <button class="btn-ghost-pill" onclick="openPreviewPng('hof')">🖼 Открытка PNG</button>
        <button class="btn-ghost-pill" onclick="copyText(STATE.tools.hof.text, 'Аллея славы скопирована')">📋 Копировать текст</button>
      </div>
    </div>`;
}

function renderToolDuels(dl, arch) {
  let activeHtml = `<div class="empty-state"><h3>Активных дуэлей нет</h3><p>Нажмите <b>Автоподбор пар</b> и затем <b>Зафиксировать старт</b>.</p></div>`;
  if (dl && dl.active) {
    activeHtml = `
      <div class="card-toolbar">
        <div class="name-strong">⚔ Активно: ${esc(dl.duel.title)} (${esc(dl.metric_label)}) • Старт ${esc(dl.duel.started_at)}</div>
        <div class="card-toolbar-group">
          <button class="btn-ghost-pill" onclick="openPreviewPng('duels')">${appleIco("picture")} PNG-карточка</button>
          <button class="btn-ghost-pill" onclick="sendMotTg('duels', 'duels')">${TG_ICON_SVG} Итоги в TG</button>
          <button class="btn-ghost-pill" onclick="finishDuels()">✓ В архив</button>
        </div>
      </div>
      <div class="table-wrap"><table class="v3-table">
        <thead><tr><th class="ctr">#</th><th>Пара / Дуэт</th><th class="ctr">Счёт</th><th>Статус / вклад</th></tr></thead>
        <tbody>${(dl.groups || []).map((g) => `<tr>
          <td class="ctr">${g.rank}</td>
          <td class="name-strong">${esc(g.label)}</td>
          <td class="ctr"><span class="badge ok">${esc(g.score_text)}</span></td>
          <td style="color:var(--muted)">${esc(g.detail_text)}</td>
        </tr>`).join("")}</tbody>
      </table></div>`;
  }
  return `
    <div class="form-grid">
      <div class="form-field"><label>Название битвы</label><input class="v3-input" id="dl-title" value="${esc(DUEL_DRAFT.title)}" /></div>
      <div class="form-field"><label>Приз</label><input class="v3-input" id="dl-prize" value="${esc(DUEL_DRAFT.prize)}" /></div>
      <div class="form-field"><label>Формат</label>
        <select class="select-pill" id="dl-mode" style="width:100%;" onchange="autoFillDuelPairs()">
          <option value="duel" ${DUEL_DRAFT.mode === "duel" ? "selected" : ""}>Дуэли 1-на-1 (равный против равного)</option>
          <option value="duo" ${DUEL_DRAFT.mode === "duo" ? "selected" : ""}>Командные дуэты (сильный + новичок, общий счёт)</option>
        </select>
      </div>
      <div class="form-field"><label>Показатель</label>
        <select class="select-pill" id="dl-metric" style="width:100%;" onchange="autoFillDuelPairs()">
          <option value="dopy_qty" ${DUEL_DRAFT.metric === "dopy_qty" ? "selected" : ""}>Допы по зарубе (шт.)</option>
          <option value="dopy_sum" ${DUEL_DRAFT.metric === "dopy_sum" ? "selected" : ""}>Сумма допов (₽)</option>
          <option value="goods_sum" ${DUEL_DRAFT.metric === "goods_sum" ? "selected" : ""}>Продажи косметики (₽)</option>
          <option value="reviews_qty" ${DUEL_DRAFT.metric === "reviews_qty" ? "selected" : ""}>Отзывы (шт.)</option>
        </select>
      </div>
    </div>
    <div class="form-field">
      <label>Пары (1 строка = 1 пара, имена через запятую)</label>
      <textarea class="v3-textarea" id="dl-pairs" style="min-height:76px;">${esc(DUEL_DRAFT.pairs_text)}</textarea>
    </div>
    <div class="card-toolbar-group">
      <button class="btn-ghost-pill" onclick="autoFillDuelPairs()" data-tip="Автоподбор пар|Автоматически делит мастеров на равные пары (1-на-1) или сбалансированные дуэты «сильный + новичок».">${appleIco("dice")} Автоподбор пар</button>
      <button class="btn-primary-pill" onclick="startDuels(false)" data-tip="Зафиксировать старт|Сохраняет стартовые значения каждого участника, чтобы считать честный прирост за неделю.">${appleIco("duels")} Зафиксировать старт</button>
      <button class="btn-ghost-pill" onclick="startDuels(true)" data-tip="Старт + Анонс в TG|Фиксирует старт и сразу отправляет объявление пар в рабочий чат Telegram.">${TG_ICON_SVG} Старт + Анонс в TG</button>
    </div>
    ${activeHtml}`;
}

function renderToolCoaching(list) {
  if (!getAccessInfo().can_director) return renderPinLockGate("Разбор 1-на-1", "director");
  if (!list.length) return `<div class="empty-state"><h3>Нет данных</h3><p>Загрузите выгрузку .xls.</p></div>`;
  if (!COACHING_MASTER || !list.some((x) => x.master === COACHING_MASTER)) COACHING_MASTER = list[0].master;
  const rev = list.find((x) => x.master === COACHING_MASTER) || list[0];

  return `
    <div class="master-pills">
      ${list.map((c) => `<button class="master-pill ${c.master === rev.master ? "active" : ""} ${c.needs_attention ? "warn-dot" : ""}" onclick="selectCoachingMaster('${esc(c.master)}')">
        ${esc(c.master)} (${c.completed > 0 ? c.kpd.toFixed(2) : "—"})
      </button>`).join("")}
    </div>
    <div class="inline-banner ${rev.needs_attention ? "bad" : "good"}">
      ${esc(rev.master)} • КПД ${rev.completed > 0 ? rev.kpd.toFixed(2) : "—"} (салон: ${rev.salon_avg_kpd.toFixed(2)}) • Визитов: ${rev.base_visits} • ${rev.needs_attention ? "НУЖЕН СПОКОЙНЫЙ РАЗБОР ЗАПИСЕЙ" : "В рабочем темпе"}
    </div>
    <div style="display:flex;align-items:center;justify-content:space-between;gap:8px;flex-wrap:wrap;margin-top:2px;">
      <span class="section-subhdr">🔒 Личные показатели (конфиденциально — только для разбора 1-на-1, не уходят в общий чат)</span>
      ${!rev.shifts ? `<button class="inline-help-link" onclick="switchView('races', 'config')" data-tip="Указать смены|Загрузите «Заполненность (.xls)» или введите смены в «Заездах месяца», чтобы рассчитывалась среднедневная выручка.">+ Указать смены для ₽/день →</button>` : ""}
    </div>
    <div class="kpi-strip">
      <div class="kpi-cell">
        <div class="kpi-lbl">Общая выручка</div>
        <div class="kpi-val">${rev.total_revenue > 0 ? fmtRub(rev.total_revenue) : "—"}</div>
        <div class="kpi-sub">${rev.total_revenue > 0 ? `Услуги: ${fmtRub(rev.services_revenue || 0)} • Товары: ${fmtRub(rev.goods_sum || 0)}` : "Нет данных о выручке в .xls"}</div>
      </div>
      <div class="kpi-cell">
        <div class="kpi-lbl">Среднедневная выручка</div>
        <div class="kpi-val">${rev.shifts > 0 && rev.avg_daily_revenue > 0 ? fmtRub(rev.avg_daily_revenue) : "—"}</div>
        <div class="kpi-sub">${rev.shifts > 0 ? `За ${rev.shifts} смен (₽ в смену)` : "Смены не указаны (Заезды → Смены)"}</div>
      </div>
      <div class="kpi-cell">
        <div class="kpi-lbl">Средний чек</div>
        <div class="kpi-val">${rev.avg_check > 0 ? fmtRub(rev.avg_check) : "—"}</div>
        <div class="kpi-sub">${rev.avg_service_check > 0 ? `По услугам (без товаров): ${fmtRub(rev.avg_service_check)}` : "Общий средний чек"}</div>
      </div>
      <div class="kpi-cell">
        <div class="kpi-lbl">Постоянные / Новые клиенты</div>
        <div class="kpi-val">${rev.returning_clients ?? 0} <span style="font-size:13px;font-weight:600;color:var(--muted);">/ ${rev.new_clients ?? 0} нов.</span></div>
        <div class="kpi-sub">${rev.ret_pct != null ? `Возвращаемость: ${Math.round(rev.ret_pct * 100)}% • Записей в .xls: ${rev.xls_records || 0}` : `Доля постоянных: ${rev.returning_share_pct || 0}% • В .xls: ${rev.xls_records || 0}`}</div>
      </div>
    </div>
    <div class="table-wrap"><table class="v3-table">
      <thead><tr><th>Категория</th><th>Мастер vs Салон</th><th class="ctr">У мастера</th><th class="ctr">Салон ср.</th><th>Оценка</th></tr></thead>
      <tbody>
        ${(rev.comparisons || []).map((c) => {
          const maxV = Math.max(c.master_rate, c.salon_rate, 1);
          const mw = Math.round((c.master_rate / maxV) * 100);
          const sw = Math.round((c.salon_rate / maxV) * 100);
          const stCls = c.status === "strong" ? "good" : (c.status === "zero" ? "bad" : (c.status === "lag" ? "warn" : "ok"));
          return `<tr>
            <td class="name-strong">${esc(c.label)}</td>
            <td><div class="cmp-bars"><div class="cmp-track"><div class="cmp-fill-m ${c.status}" style="width:${mw}%"></div></div><div class="cmp-track" style="height:4px;"><div class="cmp-fill-s" style="width:${sw}%"></div></div></div></td>
            <td class="ctr">${esc(c.master_disp)}</td>
            <td class="ctr" style="color:var(--muted)">${esc(c.salon_disp)}</td>
            <td><span class="badge ${stCls}">${esc(c.status_text)}</span></td>
          </tr>`;
        }).join("")}
      </tbody>
    </table></div>
    <div class="dual-grid">
      <div style="display:flex;flex-direction:column;gap:8px;">
        <div class="name-strong">🎯 2 фокус-задачи на ближайшие 2 недели</div>
        ${(rev.tasks || []).map((t, i) => `<div style="background:var(--seg-bg);border:1px solid var(--border);border-radius:12px;padding:10px 12px;">
          <div style="font-weight:600;color:var(--fg);">${i + 1}. ${esc(t.goal)}</div>
          ${t.script ? `<div style="font-size:12px;color:var(--muted);margin-top:4px;">💬 «${esc(t.script)}»</div>` : ""}
        </div>`).join("")}
        <div class="card-toolbar-group" style="margin-top:4px;">
          <button class="btn-primary-pill" onclick="sendCoachingDm('${esc(rev.master)}')">${TG_ICON_SVG} В личку (+PNG)</button>
          <button class="btn-ghost-pill" onclick="openPreviewPng('coaching', '${esc(rev.master)}')">🖼 PNG разбора</button>
          <button class="btn-ghost-pill" onclick="copyText(STATE.tools.coaching.find(x=>x.master==='${esc(rev.master)}').text, 'Разбор 1-на-1 скопирован')">📋 Копировать</button>
        </div>
      </div>
      <div style="display:flex;flex-direction:column;gap:8px;">
        <div class="name-strong">📝 Журнал договорённостей (сохраняется между месяцами)</div>
        <div style="display:flex;gap:6px;">
          <input class="v3-input" id="coach-note-txt" placeholder="Записать договорённость..." style="flex:1;" />
          <input class="v3-input" id="coach-note-due" value="через 2 недели" style="width:118px;" />
          <button class="btn-primary-pill" style="padding:8px 14px;" onclick="addCoachNote('${esc(rev.master)}', ${rev.kpd})">+</button>
        </div>
        <div style="display:flex;flex-direction:column;gap:6px;max-height:170px;overflow-y:auto;">
          ${(rev.notes || []).length ? rev.notes.map((n) => `<div style="display:flex;align-items:center;justify-content:space-between;gap:8px;background:var(--seg-bg);border:1px solid var(--border);border-radius:10px;padding:7px 10px;font-size:12px;">
            <label style="display:flex;align-items:center;gap:7px;cursor:pointer;flex:1;${n.done ? "text-decoration:line-through;opacity:0.55;" : ""}">
              <input type="checkbox" ${n.done ? "checked" : ""} onchange="toggleCoachNote('${esc(n.id)}')" />
              <span><b>[${esc(n.date)} · ${Number(n.kpd_at_talk || 0).toFixed(2)}]</b> ${esc(n.text)}</span>
            </label>
            <button class="btn-ghost-pill" style="padding:3px 8px;font-size:11px;" onclick="deleteCoachNote('${esc(n.id)}')">✕</button>
          </div>`).join("") : `<div style="color:var(--muted);font-size:12px;padding:8px 0;">Пока нет записей по этому мастеру.</div>`}
        </div>
      </div>
    </div>`;
}
function selectCoachingMaster(m) { COACHING_MASTER = m; renderActiveView(); }

function renderToolSimulator(sim) {
  if (!getAccessInfo().can_director) return renderPinLockGate("Симулятор «Что если»", "director");
  if (!sim) return `<div class="empty-state"><h3>Нет данных для симулятора</h3><p>Загрузите выгрузку .xls.</p></div>`;
  return `
    <div>
      <div class="slider-row">
        <span class="name-strong">1. Средний КПД салона</span>
        <input type="range" class="v3-range" id="sim-kpd" min="1.00" max="2.10" step="0.02" value="${sim.sim_kpd}" oninput="onSimSlide()" />
        <span style="text-align:right;font-weight:700;color:var(--accent-link)" id="sim-kpd-lbl">${sim.cur_kpd.toFixed(2)} → ${sim.sim_kpd.toFixed(2)}</span>
      </div>
      <div class="slider-row">
        <span class="name-strong">2. Доля премиалок (%)</span>
        <input type="range" class="v3-range" id="sim-prem" min="0" max="45" step="1" value="${sim.sim_prem_pct}" oninput="onSimSlide()" />
        <span style="text-align:right;font-weight:700;color:var(--accent-link)" id="sim-prem-lbl">${sim.cur_prem_pct.toFixed(1)}% → ${sim.sim_prem_pct.toFixed(1)}%</span>
      </div>
      <div class="slider-row">
        <span class="name-strong">3. Косметика на гостя (₽)</span>
        <input type="range" class="v3-range" id="sim-sales" min="0" max="400" step="5" value="${sim.sim_sales_kpd}" oninput="onSimSlide()" />
        <span style="text-align:right;font-weight:700;color:var(--accent-link)" id="sim-sales-lbl">${Math.round(sim.cur_sales_kpd)} ₽ → ${Math.round(sim.sim_sales_kpd)} ₽</span>
      </div>
    </div>
    <div id="sim-results-box">${renderSimResultsInner(sim)}</div>
    <div class="card-toolbar">
      <div class="card-toolbar-group">
        <button class="btn-primary-pill" onclick="openPreviewPng('simulator')">🖼 PNG-слайд для планёрки</button>
        <button class="btn-ghost-pill" onclick="sendSimTg()">${TG_ICON_SVG} Отправить в чат</button>
        <button class="btn-ghost-pill" onclick="copyText(STATE.tools.simulator.text, 'Расчёт симулятора скопирован')">📋 Копировать</button>
      </div>
    </div>`;
}

function renderSimResultsInner(sim) {
  const frs = (v) => (v > 0 ? "+" : "") + fmtRub(v);
  return `
    <div class="kpi-strip" style="margin-bottom:12px;">
      <div class="kpi-cell"><div class="kpi-lbl">Прирост выручки салона</div><div class="kpi-val" style="color:${sim.extra_rev >= 0 ? "var(--good)" : "var(--bad)"}">${frs(sim.extra_rev)}</div><div class="kpi-sub">Итого: ${fmtRub(sim.sim_rev)}</div></div>
      <div class="kpi-cell"><div class="kpi-lbl">Новый средний чек</div><div class="kpi-val">${fmtRub(sim.sim_avg_check)}</div><div class="kpi-sub">Было: ${fmtRub(sim.cur_avg_check)}</div></div>
      <div class="kpi-cell"><div class="kpi-lbl">Нагрузка на 1 мастера</div><div class="kpi-val" style="color:var(--warn)">+${Math.max(0, sim.dopy_per_shift).toFixed(1)} доп.</div><div class="kpi-sub">в среднем за 1 смену</div></div>
      <div class="kpi-cell"><div class="kpi-lbl">Командный котёл</div><div class="kpi-val" style="color:${sim.pot_now_open ? "var(--good)" : "var(--muted)"}">${sim.pot_now_open ? "ОТКРЫТ!" : fmtRub(sim.pot_rev_target)}</div><div class="kpi-sub">${sim.pot_now_open ? "+" + fmtRub(sim.pot_amount) + " в котёл!" : "порог выручки"}</div></div>
    </div>
    <div class="table-wrap"><table class="v3-table">
      <thead><tr><th>Мастер</th><th class="ctr">КПД (было → станет)</th><th class="num">Премия сейчас</th><th class="num">При новых цифрах</th><th class="num">Прирост в карман</th></tr></thead>
      <tbody>
        ${(sim.master_rows || []).map((mr) => `<tr>
          <td class="name-strong">${esc(mr.master)}</td>
          <td class="ctr">${mr.cur_kpd.toFixed(2)} → <b>${mr.new_kpd.toFixed(2)}</b></td>
          <td class="num">${fmtRub(mr.cur_payout)}</td>
          <td class="num">${fmtRub(mr.new_payout)}</td>
          <td class="num"><span class="badge ${mr.gain > 0 ? "good" : "muted"}">${frs(mr.gain)}</span></td>
        </tr>`).join("")}
      </tbody>
    </table></div>`;
}

function renderToolA4(a4) {
  const thm = (a4 && a4.theme) || "light";
  const rules = (a4 && a4.rules) || [];
  return `
    <div class="card-toolbar">
      <div class="segmented-bar">
        <button class="seg-pill ${thm === "light" ? "active" : ""}" onclick="setA4Theme('light')">☀ Светлый (для принтера)</button>
        <button class="seg-pill ${thm === "dark" ? "active" : ""}" onclick="setA4Theme('dark')">🌙 Тёмный (студийный постер)</button>
      </div>
      <span style="color:var(--muted);font-size:12.5px;">Формат А4 (150 DPI): логотип, заруба, термометр, полка, отзывы и 5 правил КПД</span>
    </div>
    <div class="form-field">
      <label>Нижний блок «5 правил КПД» (1 строка = 1 правило)</label>
      <textarea class="v3-textarea" id="a4-rules-txt" style="min-height:135px;">${esc(rules.join("\n"))}</textarea>
    </div>
    <div class="card-toolbar-group">
      <button class="btn-primary-pill" onclick="previewA4Png()" data-tip="Предпросмотр листа А4|Показывает готовую страницу для стены в комнате отдыха (с копированием Ctrl+C).">${appleIco("picture")} Предпросмотр листа А4 (PNG)</button>
      <button class="btn-ghost-pill" onclick="saveA4Pdf()" data-tip="Сохранить PDF|Экспортирует готовую страницу формата А4 в PDF для печати на принтере.">${appleIco("printer")} Сохранить PDF для печати</button>
      <button class="btn-ghost-pill" onclick="sendA4Tg()" data-tip="Отправить в Telegram|Отправляет лист А4 картинкой в рабочий чат или на печать администратору.">${TG_ICON_SVG} Отправить в Telegram</button>
    </div>`;
}

function renderReportPaceNet(pace, bt) {
  const paceHtml = pace
    ? `<div style="display:flex;flex-direction:column;gap:8px;">
        <div class="card-toolbar">
          <div class="name-strong">📈 Темп месяца (${pace.days_elapsed} из ${pace.days_in_month} дн., осталось ${pace.days_left})</div>
          <button class="btn-ghost-pill" onclick="copyText(STATE.tools.pace.summary_text, 'Прогноз темпа скопирован')">📋 Копировать прогноз</button>
        </div>
        <pre class="selectable" style="margin:0;white-space:pre-wrap;background:var(--seg-bg);border:1px solid var(--border);border-radius:12px;padding:12px 14px;font-family:inherit;font-size:12.5px;max-height:220px;overflow-y:auto;">${esc(pace.summary_text)}</pre>
      </div>`
    : `<div style="color:var(--muted)">Загрузите .xls для прогноза темпа месяца.</div>`;

  const btRows = (bt && bt.rows) || [];
  const btHtml = `<div style="display:flex;flex-direction:column;gap:8px;">
    <div class="card-toolbar">
      <div class="name-strong">🏢 Битва филиалов (${btRows.length} точ.)</div>
      <div class="card-toolbar-group">
        <button class="btn-ghost-pill" onclick="openPreviewPng('battle')">🖼 PNG сети</button>
        <button class="btn-excel-pill" onclick="exportExcel('network', true)">${EXCEL_ICON_SVG} Выгрузить в Excel</button>
      </div>
    </div>
    ${btRows.length ? `<div class="table-wrap"><table class="v3-table">
      <thead><tr><th class="ctr">#</th><th>Филиал</th><th class="ctr">Мастеров</th><th class="ctr">Ср. КПД</th><th class="num">Допы / маст.</th><th class="num">КПД прод.</th></tr></thead>
      <tbody>${btRows.map((r, i) => `<tr>
        <td class="ctr">${i + 1}</td>
        <td class="name-strong">${esc(r.branch_name || r.name)}</td>
        <td class="ctr">${r.masters_count || 0}</td>
        <td class="ctr"><span class="badge ${i === 0 ? "good" : "ok"}">${Number(r.avg_kpd || 0).toFixed(2)}</span></td>
        <td class="num">${fmtRub(r.dopy_per_master || 0)}</td>
        <td class="num">${Math.round(r.sales_kpd || 0)} ₽/г.</td>
      </tr>`).join("")}</tbody>
    </table></div>` : `<div style="color:var(--muted);font-size:12.5px;">Добавьте второй филиал слева в сайдбаре, чтобы сравнивать точки сети.</div>`}
  </div>`;

  return `${paceHtml}<div style="border-top:1px solid var(--border-subtle);padding-top:14px;">${btHtml}</div>`;
}

async function sendMasterDm(taId, masterName, pngKind) {
  const text = (document.getElementById(taId)?.value || "");
  openTgConfirmModal({
    title: `Личное сообщение — ${masterName}`,
    recipientLabel: `Личка Telegram: ${masterName}`,
    text,
    pngKind: pngKind || "",
    pngMaster: masterName,
    onConfirm: async (finalText) => {
      const r = await apiPost("/api/telegram/send", { target: "master", master: masterName, text: finalText, png_kind: pngKind || undefined });
      showToast(r.ok ? `Отправлено в личку ${masterName}!` : (r.error || "Ошибка"), !r.ok);
      return !!r.ok;
    },
  });
}

async function sendBingoDm(masterName) {
  const b = (STATE.tools.bingos || []).find((x) => x.master === masterName);
  openTgConfirmModal({
    title: `Бинго 3×3 — ${masterName}`,
    recipientLabel: `Личка Telegram: ${masterName}`,
    text: b ? b.text : "",
    pngKind: "bingo",
    pngMaster: masterName,
    onConfirm: async (finalText) => {
      const r = await apiPost("/api/telegram/send", { target: "master", master: masterName, text: finalText, png_kind: "bingo" });
      showToast(r.ok ? `Бинго 3×3 отправлено ${masterName}!` : (r.error || "Ошибка"), !r.ok);
      return !!r.ok;
    },
  });
}

async function saveThermoCfg() {
  try {
    const levels = [0, 1, 2].map((i) => ({
      target: document.getElementById(`th-t-${i}`).value,
      reward: document.getElementById(`th-r-${i}`).value,
    }));
    await apiPost("/api/tools/thermo/save", {
      title: document.getElementById("th-title").value,
      metric: document.getElementById("th-metric").value,
      levels,
    });
    showToast("Настройки термометра сохранены!");
    await refreshState();
  } catch (e) { showToast(e.message, true); }
}

async function sendHofTg() {
  openTgConfirmModal({
    title: "Аллея славы (номинации месяца)",
    recipientLabel: "Рабочий чат Telegram",
    text: (STATE.tools && STATE.tools.hof && STATE.tools.hof.text) || "",
    pngKind: "hof",
    onConfirm: async (finalText) => {
      const r = await apiPost("/api/telegram/send", { target: "work", text: finalText, png_kind: "hof" });
      showToast(r.ok ? "Аллея славы + открытка отправлены!" : (r.error || "Ошибка"), !r.ok);
      return !!r.ok;
    },
  });
}

async function autoFillDuelPairs() {
  const mode = document.getElementById("dl-mode")?.value || DUEL_DRAFT.mode;
  const metric = document.getElementById("dl-metric")?.value || DUEL_DRAFT.metric;
  DUEL_DRAFT.mode = mode;
  DUEL_DRAFT.metric = metric;
  DUEL_DRAFT.title = mode === "duo" ? "Битва командных дуэтов" : "Дуэли недели 1-на-1";
  DUEL_DRAFT.prize = mode === "duo" ? "2 000 ₽ на пару-победителя" : "1 000 ₽ победителю пары";
  try {
    const r = await apiPost("/api/tools/duels/autopairs", { mode, metric });
    DUEL_DRAFT.pairs_text = r.pairs_text || "";
    renderActiveView();
    showToast("Пары подобраны автоматически!");
  } catch (e) { showToast(e.message, true); }
}

async function startDuels(announce) {
  try {
    DUEL_DRAFT.title = document.getElementById("dl-title").value.trim();
    DUEL_DRAFT.prize = document.getElementById("dl-prize").value.trim();
    DUEL_DRAFT.mode = document.getElementById("dl-mode").value;
    DUEL_DRAFT.metric = document.getElementById("dl-metric").value;
    DUEL_DRAFT.pairs_text = document.getElementById("dl-pairs").value;
    await apiPost("/api/tools/duels/start", DUEL_DRAFT);
    showToast("Старт дуэлей зафиксирован!");
    await refreshState();
    if (announce) {
      const rTxt = await apiPost("/api/mot/copy-text", { kind: "duels", mode: "start" });
      openTgConfirmModal({
        title: "Анонс старта дуэлей / дуэтов",
        recipientLabel: "Рабочий чат Telegram",
        text: rTxt.text || "",
        onConfirm: async (finalText) => {
          const r = await apiPost("/api/telegram/send", { target: "work", text: finalText });
          showToast(r.ok ? "Анонс дуэлей отправлен в Telegram!" : (r.error || "Ошибка"), !r.ok);
          return !!r.ok;
        },
      });
    }
  } catch (e) { showToast(e.message, true); }
}

async function finishDuels() {
  await apiPost("/api/tools/duels/finish");
  showToast("Итоги дуэлей перенесены в архив");
  await refreshState();
}

async function addCoachNote(masterName, kpdVal) {
  const txt = (document.getElementById("coach-note-txt")?.value || "").trim();
  const due = (document.getElementById("coach-note-due")?.value || "").trim();
  if (!txt) return showToast("Введите текст договорённости", true);
  try {
    await apiPost("/api/tools/coaching/note/add", { master: masterName, kpd: kpdVal, text: txt, due });
    showToast("Договорённость сохранена!");
    await refreshState();
  } catch (e) { showToast(e.message, true); }
}
async function toggleCoachNote(id) { await apiPost("/api/tools/coaching/note/toggle", { id }); await refreshState(); }
async function deleteCoachNote(id) { await apiPost("/api/tools/coaching/note/delete", { id }); await refreshState(); }

async function sendCoachingDm(masterName) {
  const rev = (STATE.tools.coaching || []).find((x) => x.master === masterName);
  openTgConfirmModal({
    title: `Разбор 1-на-1 — ${masterName}`,
    recipientLabel: `Личка Telegram: ${masterName}`,
    text: rev ? rev.text : "",
    pngKind: "coaching",
    pngMaster: masterName,
    onConfirm: async (finalText) => {
      const r = await apiPost("/api/telegram/send", { target: "master", master: masterName, text: finalText, png_kind: "coaching" });
      showToast(r.ok ? `Разбор 1-на-1 отправлен ${masterName}!` : (r.error || "Ошибка"), !r.ok);
      return !!r.ok;
    },
  });
}

let _simTimer = null;
function onSimSlide() {
  const k = Number(document.getElementById("sim-kpd").value);
  const pr = Number(document.getElementById("sim-prem").value);
  const sl = Number(document.getElementById("sim-sales").value);
  const cur = STATE.tools.simulator;
  if (cur) {
    document.getElementById("sim-kpd-lbl").textContent = `${cur.cur_kpd.toFixed(2)} → ${k.toFixed(2)}`;
    document.getElementById("sim-prem-lbl").textContent = `${cur.cur_prem_pct.toFixed(1)}% → ${pr.toFixed(1)}%`;
    document.getElementById("sim-sales-lbl").textContent = `${Math.round(cur.cur_sales_kpd)} ₽ → ${Math.round(sl)} ₽`;
  }
  clearTimeout(_simTimer);
  _simTimer = setTimeout(async () => {
    try {
      const r = await apiPost("/api/tools/simulator", { kpd: k, prem: pr, sales: sl });
      if (r.simulator) {
        STATE.tools.simulator = r.simulator;
        const box = document.getElementById("sim-results-box");
        if (box) box.innerHTML = renderSimResultsInner(r.simulator);
      }
    } catch {}
  }, 60);
}

async function sendSimTg() {
  openTgConfirmModal({
    title: "Симулятор «Что если» (слайд для планёрки)",
    recipientLabel: "Рабочий чат Telegram",
    text: (STATE.tools && STATE.tools.simulator && STATE.tools.simulator.text) || "",
    pngKind: "simulator",
    onConfirm: async (finalText) => {
      const r = await apiPost("/api/telegram/send", { target: "work", text: finalText, png_kind: "simulator" });
      showToast(r.ok ? "Слайд симулятора отправлен в чат!" : (r.error || "Ошибка"), !r.ok);
      return !!r.ok;
    },
  });
}

async function setA4Theme(thm) {
  await apiPost("/api/tools/a4/config", { theme: thm });
  await refreshState();
}

function _getA4RulesFromUi() {
  return (document.getElementById("a4-rules-txt")?.value || "").split("\n").map((s) => s.trim()).filter(Boolean).slice(0, 5);
}

async function previewA4Png() {
  await apiPost("/api/tools/a4/config", { rules: _getA4RulesFromUi() });
  await openPreviewPng("a4");
}

async function saveA4Pdf() {
  try {
    const r = await apiPost("/api/tools/a4/pdf", { rules: _getA4RulesFromUi() });
    if (!r.cancelled) showToast(`PDF сохранён: ${r.filename}`);
  } catch (e) { showToast(e.message, true); }
}

async function sendA4Tg() {
  try {
    await apiPost("/api/tools/a4/config", { rules: _getA4RulesFromUi() });
    openTgConfirmModal({
      title: "Лист А4 (доска мотивации в стафф)",
      recipientLabel: "Рабочий чат Telegram",
      text: `🖨 Доска мотивации А4 — ${STATE.selected_period}`,
      pngKind: "a4",
      onConfirm: async (finalText) => {
        const r = await apiPost("/api/telegram/send", { target: "work", text: "", png_kind: "a4", png_caption: finalText || `🖨 Доска мотивации А4 — ${STATE.selected_period}` });
        showToast(r.ok ? "Лист А4 отправлен в рабочий чат!" : (r.error || "Ошибка"), !r.ok);
        return !!r.ok;
      },
    });
  } catch (e) { showToast(e.message, true); }
}

async function setMarathonMetric(m) {
  await apiPost("/api/tools/marathon/config", { metric: m });
  await refreshState();
}

function openWeeklyWizardModal() {
  document.getElementById("info-modal-title").textContent = "🚀 Мастер недели — рассылка понедельника / среды за 1 минуту";
  document.getElementById("info-modal-body").innerHTML = `
    <div style="display:flex;flex-direction:column;gap:12px;">
      <div class="inline-banner">Текущий файл: <b>${esc(STATE.files.dynamics || "не загружен")}</b> • Период: <b>${esc(STATE.selected_period || "—")}</b></div>
      <div><button class="btn-ghost-pill" onclick="weeklyRefreshXls()">⚡ Шаг 1. Подхватить свежий .xls из «Загрузок»</button></div>
      <div style="display:flex;flex-direction:column;gap:8px;padding:12px;background:var(--seg-bg);border:1px solid var(--border);border-radius:14px;">
        <div class="name-strong">Шаг 2. Выберите пакет отправки:</div>
        <label style="display:flex;align-items:center;gap:8px;cursor:pointer;"><input type="checkbox" id="wk-race" checked /> В рабочий чат: Сводка-гонка месяца</label>
        <label style="display:flex;align-items:center;gap:8px;cursor:pointer;"><input type="checkbox" id="wk-monday" /> В рабочий чат: Понедельничная таблица «Заезды месяца»</label>
        <label style="display:flex;align-items:center;gap:8px;cursor:pointer;"><input type="checkbox" id="wk-thermo" checked /> В рабочий чат: Командный термометр</label>
        <label style="display:flex;align-items:center;gap:8px;cursor:pointer;"><input type="checkbox" id="wk-admin" checked /> Админам в личку: Приватная «Шпаргалка на смену»</label>
        <label style="display:flex;align-items:center;gap:8px;cursor:pointer;"><input type="checkbox" id="wk-png" checked /> Прикреплять брендированные PNG-карточки</label>
        <label style="display:flex;align-items:center;gap:8px;cursor:pointer;"><input type="checkbox" id="wk-cp" checked /> Обновить чекпоинт после отправки</label>
      </div>
    </div>`;
  document.getElementById("info-modal-foot").innerHTML = `
    <button class="btn-primary-pill" onclick="runWeeklyWizard()">${TG_ICON_SVG} Запустить рассылку недели сейчас</button>
    <button class="btn-ghost-pill" onclick="closeModal('info-modal')">Закрыть</button>`;
  openModal("info-modal");
}

async function weeklyRefreshXls() {
  await loadLatestXls();
  openWeeklyWizardModal();
}

async function runWeeklyWizard() {
  try {
    const r = await apiPost("/api/tools/weekly/run", {
      send_race: document.getElementById("wk-race").checked,
      send_monday: document.getElementById("wk-monday").checked,
      send_thermo: document.getElementById("wk-thermo").checked,
      send_admin: document.getElementById("wk-admin").checked,
      with_png: document.getElementById("wk-png").checked,
      save_checkpoint: document.getElementById("wk-cp").checked,
    });
    if (r.ok) {
      closeModal("info-modal");
      showToast(`Рассылка недели выполнена (отправлено блоков: ${r.sent_blocks})!`);
      await refreshState();
    } else {
      showToast((r.errors || []).join("; ") || "Ошибка рассылки", true);
    }
  } catch (e) { showToast(e.message, true); }
}


/* ---- Instant Floating Tooltip Engine (delegated for all dynamic buttons) ---- */
function initTooltips() {
  const tipEl = document.getElementById("v3-tooltip");
  if (!tipEl) return;
  let activeTarget = null;
  let showTimer = null;

  function hideTip() {
    clearTimeout(showTimer);
    activeTarget = null;
    tipEl.classList.remove("show");
  }

  function positionTip(target) {
    const rect = target.getBoundingClientRect();
    const tw = tipEl.offsetWidth || 220;
    const th = tipEl.offsetHeight || 44;
    let left = rect.left + rect.width / 2 - tw / 2;
    let top = rect.bottom + 9;
    if (left < 10) left = 10;
    if (left + tw > window.innerWidth - 10) left = window.innerWidth - tw - 10;
    if (top + th > window.innerHeight - 10) {
      top = rect.top - th - 9;
    }
    if (top < 10) top = 10;
    tipEl.style.left = Math.round(left) + "px";
    tipEl.style.top = Math.round(top) + "px";
  }

  document.addEventListener("mouseover", (e) => {
    const el = e.target && e.target.closest ? e.target.closest("[data-tip]") : null;
    if (!el || el === activeTarget) return;
    hideTip();
    const raw = (el.getAttribute("data-tip") || "").trim();
    if (!raw) return;
    activeTarget = el;
    const parts = raw.split("|");
    if (parts.length >= 2) {
      tipEl.innerHTML = `<div class="v3-tooltip-title">${esc(parts[0])}</div><div class="v3-tooltip-desc">${esc(parts.slice(1).join(" "))}</div>`;
    } else {
      tipEl.innerHTML = `<div class="v3-tooltip-desc">${esc(raw)}</div>`;
    }
    showTimer = setTimeout(() => {
      if (activeTarget !== el) return;
      positionTip(el);
      tipEl.classList.add("show");
    }, 260);
  });

  document.addEventListener("mouseout", (e) => {
    if (!activeTarget) return;
    const rel = e.relatedTarget;
    if (rel && activeTarget.contains(rel)) return;
    hideTip();
  });

  document.addEventListener("mousedown", hideTip);
  document.addEventListener("scroll", hideTip, true);
  window.addEventListener("blur", hideTip);
}

/* ---- Global Listeners ---- */
document.addEventListener("DOMContentLoaded", () => {
  document.querySelectorAll("#main-nav .nav-btn").forEach((btn) => {
    btn.addEventListener("click", () => switchView(btn.dataset.view));
  });
  document.getElementById("btn-add-branch").addEventListener("click", openAddBranchModal);
  document.getElementById("btn-open-guide").addEventListener("click", openAdminGuideModal);
  document.getElementById("btn-open-help").addEventListener("click", openHelpModal);

  document.getElementById("btn-png-copy").addEventListener("click", async () => {
    try {
      const r = await apiPost("/api/png/copy", { token: CURRENT_PNG_TOKEN });
      showToast(r.message || "Скопировано!", !r.ok);
    } catch (e) { showToast(e.message, true); }
  });
  document.getElementById("btn-png-save").addEventListener("click", async () => {
    try {
      const r = await apiPost("/api/png/save", { token: CURRENT_PNG_TOKEN });
      if (!r.cancelled) showToast(`PNG сохранён: ${r.filename}`);
    } catch (e) { showToast(e.message, true); }
  });
  document.getElementById("btn-png-tg").addEventListener("click", () => {
    const imgSrc = document.getElementById("png-modal-img")?.src || "";
    openTgConfirmModal({
      title: "Отправка PNG-карточки в рабочий чат",
      recipientLabel: "Рабочий чат Telegram",
      text: CURRENT_PNG_TITLE || "",
      pngDataUrl: imgSrc,
      attachmentLabel: "🖼 PNG-карточка (подпись ниже)",
      onConfirm: async (finalText) => {
        const r = await apiPost("/api/telegram/send", { target: "work", text: "", png_token: CURRENT_PNG_TOKEN, png_caption: finalText || CURRENT_PNG_TITLE });
        showToast(r.ok ? "PNG отправлена в рабочий чат!" : (r.error || "Ошибка"), !r.ok);
        return !!r.ok;
      },
    });
  });

  document.addEventListener("keydown", (e) => {
    if ((e.ctrlKey || e.metaKey) && (e.code === "KeyK")) {
      e.preventDefault();
      if (document.getElementById("cmd-modal")?.classList.contains("open")) closeCmdPalette();
      else openCmdPalette();
      return;
    }
    if (e.key === "Escape") {
      if (document.getElementById("cmd-modal")?.classList.contains("open")) {
        closeCmdPalette();
      } else if (document.getElementById("tg-confirm-modal")?.classList.contains("open")) {
        closeTgConfirmModal();
      } else if (document.getElementById("png-modal")?.classList.contains("open")) {
        closeModal("png-modal");
      } else if (document.getElementById("info-modal")?.classList.contains("open")) {
        closeModal("info-modal");
      }
    }
    if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === "c" && document.getElementById("png-modal").classList.contains("open")) {
      document.getElementById("btn-png-copy").click();
    }
    if ((e.ctrlKey || e.metaKey) && (e.code === "KeyE")) {
      e.preventDefault();
      exportExcel("kpd", false);
    }
    if ((e.ctrlKey || e.metaKey) && (e.code === "KeyM")) {
      e.preventDefault();
      openCloseMonthModal();
    }
    if (e.key === "F5") {
      e.preventDefault();
      loadLatestXls();
    }
  });

  initTooltips();
  refreshState();
});


/* ==========================================================================
   v 3.1.0 — LIQUID GLASS COMMAND PALETTE (Ctrl+K — "Type what you mean")
   ========================================================================== */
let CMD_ITEMS = [];
let CMD_ACTIVE_IDX = 0;

function _buildCmdCatalog() {
  const items = [
    // Разделы
    { group: "Разделы", ico: "🕒", title: "Смена (пульт администратора)", sub: "Новые клиенты, отзывы 5★, игра смены и фокус дня", keys: "смена админ пульт новый клиент отзыв", run: () => switchView("shift") },
    { group: "Разделы", ico: "▶", title: "Отчёт и КПД", sub: "Таблица мастеров, загрузка .xls и итоговый Excel", keys: "отчет кпд таблица главная xls", run: () => switchView("main") },
    { group: "Разделы", ico: "📊", title: "Сводки → Доска допов", sub: "Рейтинг доп. услуг и заруба месяца", keys: "допы доска заруба сводки", run: () => switchView("reports", "addons") },
    { group: "Разделы", ico: "🧴", title: "Сводки → Косметика (полка)", sub: "Продажи товаров с витрины", keys: "косметика товары полка витрина", run: () => switchView("reports", "goods") },
    { group: "Разделы", ico: "📈", title: "Сводки → Точки роста", sub: "Спящие и просевшие услуги с потенциалом в ₽", keys: "точки роста просевшие потенциал", run: () => switchView("reports", "growth") },
    { group: "Разделы", ico: "⭐", title: "Сводки → Отзывы 5★", sub: "Рейтинг отзывов мастеров и админов", keys: "отзывы рейтинг яндекс 2гис", run: () => switchView("reports", "reviews") },
    { group: "Разделы", ico: "💸", title: "Сводки → Личные (+₽)", sub: "Персональные карточки достижений и выгоды мастерам", keys: "личные выгода карточки премии личка", run: () => switchView("reports", "personal") },
    { group: "Разделы", ico: "🏁", title: "Заезды месяца", sub: "4 зачёта, смены, ассортимент и Командный котёл", keys: "заезды котел смены понедельник", run: () => switchView("races") },
    { group: "Разделы", ico: "📉", title: "Динамика за год", sub: "График КПД по месяцам и марафон", keys: "год динамика график марафон история", run: () => switchView("yearly") },
    { group: "Разделы", ico: "✂", title: "Услуги и КПД → Каталог услуг", sub: "Коэффициенты КПД, допы и цены", keys: "услуги каталог цены веса", run: () => switchView("services", "catalog") },
    { group: "Разделы", ico: "🏆", title: "Услуги и КПД → Нормы и премии", sub: "Пороги КПД/возвращаемости, формулы выплат и бонус за отзыв", keys: "нормы пороги премии планы бонус", run: () => switchView("services", "bonuses") },
    { group: "Разделы", ico: "🔀", title: "Услуги и КПД → Алиасы и игнор", sub: "Переименования и исключения услуг из .xls", keys: "алиасы игнор чаевые", run: () => switchView("services", "rules") },
    { group: "Разделы", ico: "⚙", title: "Настройки → Основные и бренд", sub: "Название, обои Liquid Glass, папка «Загрузки»", keys: "настройки бренд загрузки логотип обои", run: () => switchView("settings", "general") },
    { group: "Разделы", ico: TG_ICON_SVG, title: "Настройки → Telegram и контакты", sub: "Токен бота, роли (руководитель, управляющий, админ, мастер) и журнал", keys: "telegram телеграм бот контакты управляющий журнал", run: () => switchView("settings", "telegram") },
    { group: "Разделы", ico: "💾", title: "Настройки → Бэкапы", sub: "Создать или восстановить резервную копию .zip", keys: "бэкап бекап резервная копия zip", run: () => switchView("settings", "backups") },
    { group: "Разделы", ico: "ℹ", title: "Настройки → О программе", sub: "Обновления с GitHub / из файла, QR-коды связи и СБП", keys: "о программе обновления github донат qr", run: () => switchView("settings", "about") },

    // Инструменты
    { group: "Инструменты", ico: "🔥", title: "Инструменты → Гонка и шпаргалка админу", sub: "Пост-гонка в чат и приватная шпаргалка на смену", keys: "гонка шпаргалка админу", run: () => switchView("tools", "race") },
    { group: "Инструменты", ico: "⚡", title: "Инструменты → Игры и Блиц", sub: "No Pain No Gain, No Money No Honey, Easy Money, All In, Рулетка", keys: "игры блиц easy money no pain no gain honey all in king wolf pack ауф рулетка", run: () => switchView("tools", "sprint") },
    { group: "Инструменты", ico: "⚔", title: "Инструменты → Дуэли / Дуэты", sub: "Недельные битвы 1-на-1 или пары «сильный + новичок»", keys: "дуэли дуэты пары", run: () => switchView("tools", "duels") },
    { group: "Инструменты", ico: "🎯", title: "Инструменты → Бинго 3×3", sub: "9 автопроверяемых целей для каждого мастера", keys: "бинго 3x3 цели", run: () => switchView("tools", "bingo") },
    { group: "Инструменты", ico: "🎯", title: "Инструменты → Термометр", sub: "Шкала командного прогресса к 3 ступеням наград", keys: "термометр команда цель", run: () => switchView("tools", "thermo") },
    { group: "Инструменты", ico: "👑", title: "Инструменты → Аллея славы", sub: "Номинации и рекорды месяца", keys: "аллея славы рекорды номинации", run: () => switchView("tools", "hof") },
    { group: "Инструменты", ico: "💬", title: "Инструменты → Разбор 1-на-1", sub: "Коучинг-карточка и план развития для каждого мастера", keys: "разбор 1-на-1 коучинг беседа", run: () => switchView("tools", "coaching") },
    { group: "Инструменты", ico: "🧮", title: "Инструменты → Симулятор «Что если»", sub: "Расчёт прироста выручки и зарплаты при росте КПД", keys: "симулятор что если расчет выручка", run: () => switchView("tools", "simulator") },
    { group: "Инструменты", ico: "🖨", title: "Инструменты → Лист А4 в стафф", sub: "Печатная сводная доска в PDF / PNG", keys: "лист а4 печать pdf стафф", run: () => switchView("tools", "a4") },

    // Быстрые действия
    { group: "Быстрые действия", ico: "⚡", title: "Подхватить свежий .xls из «Загрузок»", sub: "Автопоиск в системных Загрузках и OneDrive (F5)", keys: "подхватить обновить xls загрузки onedrive", run: () => loadLatestXls() },
    { group: "Быстрые действия", ico: "📊", title: "Выгрузить итоговый Excel КПД (.xlsx)", sub: "Сформировать книгу со Сводкой, Допами, Отзывами и Новыми (Ctrl+E)", keys: "выгрузить excel xlsx кпд", run: () => exportExcel("kpd", false) },
    { group: "Быстрые действия", ico: "💼", title: "Отправить Excel КПД руководству и управляющему", sub: "Сразу в личку ролям Руководитель и Управляющий", keys: "отправить кпд руководству управляющему собрание", run: () => sendLeadershipExcel("all", true) },
    { group: "Быстрые действия", ico: "✅", title: "Открыть мастер «Закрыть месяц»", sub: "Пошаговый чеклист закрытия периода (Ctrl+M)", keys: "закрыть месяц мастер чеклист", run: () => openCloseMonthModal() },
    { group: "Быстрые действия", ico: "🌙", title: "Отправить вечерний итог смены в Telegram", sub: "Новые клиенты, отзывы 5★ и игра за сегодня", keys: "итог смены вечерний телеграм", run: () => openShiftEveningModal() },
    { group: "Быстрые действия", ico: "📜", title: "Открыть журнал фактических новых клиентов", sub: "Таблица по датам и времени для сверки с YCLIENTS", keys: "журнал новых клиентов сверка yclients", run: () => openNewClientsLogModal() },
    { group: "Быстрые действия", ico: "🎲", title: "Крутить рулетку дня (случайная игра смены)", sub: "Выберет игру с акцентом на точки роста", keys: "крутить рулетку случайная игра", run: () => spinRouletteAndOpen() },
    { group: "Быстрые действия", ico: "🚀", title: "Запустить «Мастер недели»", sub: "Пакетная рассылка понедельника/среды за 1 минуту", keys: "мастер недели пакетная рассылка", run: () => openWeeklyWizardModal() },
    { group: "Быстрые действия", ico: "🌗", title: "Переключить тему (Тёмная / Светлая)", sub: "Мгновенная смена оформления", keys: "тема темная светлая dark light", run: () => toggleTheme() },
    { group: "Быстрые действия", ico: "🎨", title: "Стиль стекла: Жидкий кобальт", sub: "Глубокие сине-фиолетовые волны Liquid Glass", keys: "обои стиль кобальт синий liquid glass", run: () => setLiquidWallpaper("cobalt") },
    { group: "Быстрые действия", ico: "🌅", title: "Стиль стекла: Персиковый закат", sub: "Тёплые кораллово-золотистые волны", keys: "обои стиль закат персиковый теплый", run: () => setLiquidWallpaper("sunset") },
    { group: "Быстрые действия", ico: "🌌", title: "Стиль стекла: Северное сияние", sub: "Изумрудно-бирюзовые волны", keys: "обои стиль северное сияние бирюзовый", run: () => setLiquidWallpaper("aurora") },
    { group: "Быстрые действия", ico: "🔄", title: "Проверить обновления на GitHub", sub: "Поиск нового релиза и автоустановка", keys: "проверить обновления github релиз", run: () => checkGithubUpdates() },
    { group: "Быстрые действия", ico: "📦", title: "Обновить программу из файла (.zip)", sub: "Установить скачанный архив с автобэкапом баз", keys: "обновить из файла zip локально", run: () => installUpdateFromFile() },
  ];

  // Динамические действия для каждого мастера из текущего .xls!
  const rows = (STATE && STATE.table && STATE.table.rows) ? STATE.table.rows : [];
  for (const r of rows) {
    if (!r || !r.name) continue;
    const nm = r.name;
    items.push({
      group: "Мастера",
      ico: "👤",
      title: `Личная карточка (+₽) — ${nm}`,
      sub: `КПД: ${r.kpd != null ? r.kpd.toFixed(2) : "—"} • Допы: ${fmtRub(r.dopy_sum || 0)}`,
      keys: `мастер личная карточка ${nm}`,
      run: () => { PERSONAL_MASTER = nm; switchView("reports", "personal"); },
    });
    items.push({
      group: "Мастера",
      ico: "💬",
      title: `Разбор 1-на-1 — ${nm}`,
      sub: "Коучинг-карточка и персональный фокус",
      keys: `мастер разбор коучинг ${nm}`,
      run: () => { COACHING_MASTER = nm; switchView("tools", "coaching"); },
    });
    items.push({
      group: "Мастера",
      ico: "➕",
      title: `+1 Новый клиент (факт) — ${nm}`,
      sub: "Зафиксировать нового гостя на текущее время в журнал смены",
      keys: `новый клиент факт добавить ${nm}`,
      run: async () => {
        try {
          const res = await apiPost("/api/new-clients/add", { master: nm });
          if (res.ok) { showToast(`+1 новый клиент записан для ${nm} (${res.entry.time})!`); await refreshState(); }
        } catch (e) { showToast(e.message, true); }
      },
    });
  }
  return items;
}

function openCmdPalette() {
  const modal = document.getElementById("cmd-modal");
  const inp = document.getElementById("cmd-input");
  if (!modal || !inp) return;
  modal.classList.add("open");
  inp.value = "";
  CMD_ACTIVE_IDX = 0;
  onCmdInput("");
  setTimeout(() => inp.focus(), 20);
}

function closeCmdPalette() {
  const modal = document.getElementById("cmd-modal");
  if (modal) modal.classList.remove("open");
}

function onCmdInput(rawQ) {
  const q = String(rawQ || "").trim().toLowerCase();
  const all = _buildCmdCatalog();
  if (!q) {
    CMD_ITEMS = all.slice(0, 14);
  } else {
    const tokens = q.split(/\s+/).filter(Boolean);
    CMD_ITEMS = all.filter((it) => {
      const hay = `${it.title} ${it.sub} ${it.keys} ${it.group}`.toLowerCase();
      return tokens.every((t) => hay.includes(t));
    }).slice(0, 18);
  }
  CMD_ACTIVE_IDX = 0;
  renderCmdPaletteList();
}

function renderCmdPaletteList() {
  const box = document.getElementById("cmd-list");
  if (!box) return;
  if (!CMD_ITEMS.length) {
    box.innerHTML = `<div style="padding:24px;text-align:center;color:var(--muted);font-size:13px;">Ничего не найдено — попробуйте ввести «смена», «excel», «игры» или имя мастера</div>`;
    return;
  }
  let html = "";
  let lastGroup = "";
  CMD_ITEMS.forEach((it, idx) => {
    if (it.group !== lastGroup) {
      lastGroup = it.group;
      html += `<div class="cmd-group-lbl">${esc(it.group)}</div>`;
    }
    html += `<button type="button" class="cmd-item ${idx === CMD_ACTIVE_IDX ? "active" : ""}" data-cmd-idx="${idx}" onmouseenter="CMD_ACTIVE_IDX=${idx};highlightCmdItem()" onclick="execCmdItem(${idx})">
      <div class="cmd-item-left">
        <span class="cmd-item-ico">${it.ico}</span>
        <div style="min-width:0;">
          <div class="cmd-item-title">${esc(it.title)}</div>
          <div class="cmd-item-sub">${esc(it.sub)}</div>
        </div>
      </div>
      <span class="cmd-item-tag">Enter ↵</span>
    </button>`;
  });
  box.innerHTML = html;
}

function highlightCmdItem() {
  document.querySelectorAll("#cmd-list .cmd-item").forEach((el) => {
    const active = Number(el.dataset.cmdIdx) === CMD_ACTIVE_IDX;
    el.classList.toggle("active", active);
    if (active) el.scrollIntoView({ block: "nearest" });
  });
}

function onCmdKeydown(e) {
  if (e.key === "ArrowDown") {
    e.preventDefault();
    if (CMD_ITEMS.length) { CMD_ACTIVE_IDX = (CMD_ACTIVE_IDX + 1) % CMD_ITEMS.length; highlightCmdItem(); }
  } else if (e.key === "ArrowUp") {
    e.preventDefault();
    if (CMD_ITEMS.length) { CMD_ACTIVE_IDX = (CMD_ACTIVE_IDX - 1 + CMD_ITEMS.length) % CMD_ITEMS.length; highlightCmdItem(); }
  } else if (e.key === "Enter") {
    e.preventDefault();
    if (CMD_ITEMS.length) execCmdItem(CMD_ACTIVE_IDX);
  }
}

function execCmdItem(idx) {
  const it = CMD_ITEMS[idx];
  closeCmdPalette();
  if (it && typeof it.run === "function") it.run();
}

function onCmdBackdropClick(e) { if (e && e.target === e.currentTarget) closeCmdPalette(); }


/* ==========================================================================
   v 3.2.0 — PIN Security Handlers (Settings -> Telegram & Backups)
   ========================================================================== */
function focusPinUnlockInput() {
  const el = document.getElementById("pin-unlock-in");
  if (el) el.focus();
}
function onPinUnlockKeydown(e) { if (e && e.key === "Enter") unlockPinNow(); }
function onPinSetKeydown(e) { if (e && e.key === "Enter") submitSetPin(); }
function onPinDisableKeydown(e) { if (e && e.key === "Enter") submitDisablePin(); }
function onPinModalUnlockKeydown(e) { if (e && e.key === "Enter") unlockPinNow("pin-modal-unlock-in", true); }
function onPinDirKeydown(e) { if (e && e.key === "Enter") submitSetDirectorPin(); }

async function unlockPinNow(inputId = "pin-unlock-in", closeModalAfter = false) {
  const inp = document.getElementById(inputId);
  const pin = (inp?.value || "").trim();
  if (!pin) return showToast("Введите PIN-код", true);
  try {
    const r = await apiPost("/api/security/unlock", { pin });
    if (!r.ok) {
      if (inp) { inp.value = ""; inp.focus(); }
      return showToast(r.error || "Неверный PIN-код", true);
    }
    if (closeModalAfter) closeModal("info-modal");
    const ico = r.role === "owner" ? "👑" : "💼";
    showToast(`Открыт режим: ${ico} ${r.role_label || "Руководитель"} 🔓`);
    await refreshState();
  } catch (e) {
    if (inp) { inp.value = ""; inp.focus(); }
    showToast(e.message, true);
  }
}

function openRoleUnlockModal(targetHint = "") {
  const isOwn = targetHint === "owner";
  document.getElementById("info-modal-title").textContent = isOwn ? "👑 Вход в режим Руководителя" : "🔑 Смена роли доступа (PIN)";
  document.getElementById("info-modal-body").innerHTML = `
    <div style="display:flex;flex-direction:column;gap:10px;">
      <div style="font-size:12.5px;color:var(--muted);">
        ${isOwn
          ? "Введите главный <b>PIN Руководителя</b> для доступа к настройкам Telegram, Бэкапам, Филиалам и управлению правами."
          : "Введите <b>PIN Управляющего</b> (откроет Разбор 1-на-1, Личные +₽, Симулятор, Динамику за год и Услуги) или <b>PIN Руководителя</b> (полный доступ)."}
      </div>
      <input class="v3-input pin-input" type="password" id="pin-modal-unlock-in" placeholder="••••" autocomplete="off" onkeydown="onPinModalUnlockKeydown(event)" />
    </div>`;
  document.getElementById("info-modal-foot").innerHTML = `
    <button class="btn-primary-pill" onclick="unlockPinNow('pin-modal-unlock-in', true)">🔓 Войти</button>
    <button class="btn-ghost-pill" onclick="closeModal('info-modal')">Отмена</button>`;
  openModal("info-modal");
  setTimeout(() => document.getElementById("pin-modal-unlock-in")?.focus(), 40);
}

async function lockPinNow() {
  try {
    await apiPost("/api/security/lock", {});
    SHOW_TG_TOKEN = false;
    showToast("Включён режим 📋 Администратора — конфиденциальные разделы скрыты 🔒");
    await refreshState();
  } catch (e) { showToast(e.message, true); }
}

function openSetDirectorPinModal(isChange = false) {
  document.getElementById("info-modal-title").textContent = isChange ? "🔑 Сменить PIN Управляющего" : "💼 Установить PIN Управляющего";
  document.getElementById("info-modal-body").innerHTML = `
    <div style="display:flex;flex-direction:column;gap:10px;">
      <div style="font-size:12.5px;color:var(--muted);">
        По этому PIN-коду Управляющий сможет открывать <b>«Разбор 1-на-1»</b>, <b>«Личные (+₽)»</b>, <b>«Симулятор»</b>, <b>«Динамику за год»</b> и <b>«Услуги»</b>, не имея доступа к токену Telegram-бота, Бэкапам и смене PIN.
      </div>
      <div class="form-grid">
        <div class="form-field"><label>PIN Управляющего (4–12 символов)</label><input class="v3-input" type="password" id="pin-dir-1" placeholder="Например: 2580" autocomplete="off" /></div>
        <div class="form-field"><label>Повторите PIN</label><input class="v3-input" type="password" id="pin-dir-2" placeholder="Повторите PIN" autocomplete="off" onkeydown="onPinDirKeydown(event)" /></div>
      </div>
    </div>`;
  document.getElementById("info-modal-foot").innerHTML = `
    <button class="btn-primary-pill" onclick="submitSetDirectorPin()">💼 Сохранить PIN Управляющего</button>
    <button class="btn-ghost-pill" onclick="closeModal('info-modal')">Отмена</button>`;
  openModal("info-modal");
  setTimeout(() => document.getElementById("pin-dir-1")?.focus(), 40);
}

async function submitSetDirectorPin() {
  const p1 = (document.getElementById("pin-dir-1")?.value || "").trim();
  const p2 = (document.getElementById("pin-dir-2")?.value || "").trim();
  if (p1.length < 4 || p1.length > 12) return showToast("PIN-код должен быть от 4 до 12 символов", true);
  if (p1 !== p2) return showToast("Введённые PIN-коды не совпадают", true);
  try {
    const r = await apiPost("/api/security/set-director-pin", { new_pin: p1 });
    if (!r.ok) return showToast(r.error || "Ошибка сохранения PIN", true);
    closeModal("info-modal");
    showToast("PIN Управляющего сохранён! 💼");
    await refreshState();
  } catch (e) { showToast(e.message, true); }
}

async function disableDirectorPinNow() {
  if (!confirm("Убрать отдельный PIN Управляющего? Входить в закрытые разделы можно будет только по PIN Руководителя.")) return;
  try {
    const r = await apiPost("/api/security/disable-director-pin", {});
    if (!r.ok) return showToast(r.error || "Ошибка", true);
    showToast("PIN Управляющего отключён");
    await refreshState();
  } catch (e) { showToast(e.message, true); }
}

function openSetPinModal(isChange = false) {
  document.getElementById("info-modal-title").textContent = isChange ? "🔑 Сменить PIN-код" : "🔒 Установить PIN-код";
  document.getElementById("info-modal-body").innerHTML = `
    <div style="display:flex;flex-direction:column;gap:10px;">
      <div style="font-size:12.5px;color:var(--muted);">
        Главный PIN Руководителя включит разграничение прав: при запуске программа откроется в режиме <b>📋 Администратора</b> (без «Разбора 1-на-1», «Личных +₽», «Симулятора», «Динамики за год», «Услуг», Telegram и Бэкапов). Позже здесь же можно задать отдельный PIN для Управляющего.
      </div>
      <div class="form-grid">
        <div class="form-field"><label>Новый PIN-код (4–12 символов)</label><input class="v3-input" type="password" id="pin-new-1" placeholder="Например: 4820" autocomplete="off" /></div>
        <div class="form-field"><label>Повторите PIN-код</label><input class="v3-input" type="password" id="pin-new-2" placeholder="Повторите PIN" autocomplete="off" onkeydown="onPinSetKeydown(event)" /></div>
      </div>
    </div>`;
  document.getElementById("info-modal-foot").innerHTML = `
    <button class="btn-primary-pill" onclick="submitSetPin()">🔒 Сохранить PIN-код</button>
    <button class="btn-ghost-pill" onclick="closeModal('info-modal')">Отмена</button>`;
  openModal("info-modal");
  setTimeout(() => document.getElementById("pin-new-1")?.focus(), 40);
}

async function submitSetPin() {
  const p1 = (document.getElementById("pin-new-1")?.value || "").trim();
  const p2 = (document.getElementById("pin-new-2")?.value || "").trim();
  if (p1.length < 4 || p1.length > 12) return showToast("PIN-код должен быть от 4 до 12 символов", true);
  if (p1 !== p2) return showToast("Введённые PIN-коды не совпадают", true);
  try {
    const r = await apiPost("/api/security/set-pin", { new_pin: p1 });
    if (!r.ok) return showToast(r.error || "Ошибка сохранения PIN", true);
    closeModal("info-modal");
    showToast("PIN Руководителя сохранён! Права доступа по ролям включены 🔐");
    await refreshState();
  } catch (e) { showToast(e.message, true); }
}

function openDisablePinModal() {
  document.getElementById("info-modal-title").textContent = "🔓 Отключить защиту PIN-кодом";
  document.getElementById("info-modal-body").innerHTML = `
    <div style="display:flex;flex-direction:column;gap:10px;">
      <div style="font-size:12.5px;color:var(--muted);">Введите текущий PIN-код для подтверждения отключения защиты:</div>
      <input class="v3-input pin-input" type="password" id="pin-dis-in" placeholder="••••" autocomplete="off" onkeydown="onPinDisableKeydown(event)" />
    </div>`;
  document.getElementById("info-modal-foot").innerHTML = `
    <button class="btn-primary-pill" onclick="submitDisablePin()">Отключить PIN</button>
    <button class="btn-ghost-pill" onclick="closeModal('info-modal')">Отмена</button>`;
  openModal("info-modal");
  setTimeout(() => document.getElementById("pin-dis-in")?.focus(), 40);
}

async function submitDisablePin() {
  const pin = (document.getElementById("pin-dis-in")?.value || "").trim();
  if (!pin) return showToast("Введите текущий PIN-код", true);
  try {
    const r = await apiPost("/api/security/disable-pin", { pin });
    if (!r.ok) return showToast(r.error || "Неверный PIN-код", true);
    closeModal("info-modal");
    showToast("Защита PIN-кодом отключена");
    await refreshState();
  } catch (e) { showToast(e.message, true); }
}


/* ==========================================================================
   v 3.2.2 — Universal Telegram Preview & Confirm Modal (Anti-Misclick Guard)
   ========================================================================== */
let TG_CONFIRM_CTX = null;

function onTgConfirmBackdropClick(e) {
  if (e && e.target === e.currentTarget) closeTgConfirmModal();
}

function closeTgConfirmModal() {
  TG_CONFIRM_CTX = null;
  const m = document.getElementById("tg-confirm-modal");
  if (m) m.classList.remove("open");
}

function openTgConfirmModal(opts) {
  const cfg = opts || {};
  TG_CONFIRM_CTX = cfg;
  const titleEl = document.getElementById("tg-confirm-title");
  const bodyEl = document.getElementById("tg-confirm-body");
  const btnEl = document.getElementById("btn-tg-confirm-send");
  if (!titleEl || !bodyEl) return;

  titleEl.innerHTML = `${TG_ICON_SVG} <span>${esc(cfg.title || "Предпросмотр отправки в Telegram")}</span>`;
  if (btnEl) {
    btnEl.disabled = false;
    btnEl.innerHTML = `${TG_ICON_SVG} Подтвердить и отправить`;
  }

  const editable = cfg.editable !== false;
  const hasPng = !!(cfg.pngKind || cfg.pngDataUrl);
  const attLbl = cfg.attachmentLabel || (hasPng ? "🖼 Прикрепится PNG-карточка" : "");

  bodyEl.innerHTML = `
    <div style="display:flex;flex-direction:column;gap:11px;">
      <div class="tg-confirm-meta">
        <span style="color:var(--muted);font-weight:600;">Кому:</span>
        <span class="tg-confirm-pill">${esc(cfg.recipientLabel || "Рабочий чат Telegram")}</span>
        ${attLbl ? `<span class="tg-confirm-pill att">${esc(attLbl)}</span>` : ""}
      </div>
      ${hasPng ? `<div class="tg-confirm-thumb-wrap" id="tg-confirm-thumb">
        ${cfg.pngDataUrl
          ? `<img src="${cfg.pngDataUrl}" alt="Предпросмотр PNG" />`
          : `<span style="font-size:12px;color:#94A3B8;">Загрузка предпросмотра PNG-карточки...</span>`}
      </div>` : ""}
      ${editable
        ? `<div style="display:flex;flex-direction:column;gap:5px;">
             <div style="font-size:11.8px;color:var(--muted);font-weight:600;">Текст сообщения (можно проверить и поправить перед отправкой):</div>
             <textarea class="v3-textarea" id="tg-confirm-txt" style="min-height:${hasPng ? "155px" : "215px"};">${esc(cfg.text || "")}</textarea>
           </div>`
        : `<div class="inline-banner">${esc(cfg.text || "")}</div>`}
    </div>`;

  const m = document.getElementById("tg-confirm-modal");
  if (m) m.classList.add("open");

  if (cfg.pngKind && !cfg.pngDataUrl) {
    const reqCtx = cfg;
    apiPost("/api/preview/png", { kind: cfg.pngKind, master: cfg.pngMaster || "" })
      .then((res) => {
        if (TG_CONFIRM_CTX !== reqCtx) return;
        const wrap = document.getElementById("tg-confirm-thumb");
        if (wrap && res && res.data_url) {
          wrap.innerHTML = `<img src="${res.data_url}" alt="Предпросмотр PNG" />`;
        } else if (wrap) {
          wrap.innerHTML = `<span style="font-size:12px;color:#94A3B8;">PNG-карточка сформируется при отправке</span>`;
        }
      })
      .catch(() => {
        if (TG_CONFIRM_CTX !== reqCtx) return;
        const wrap = document.getElementById("tg-confirm-thumb");
        if (wrap) wrap.innerHTML = `<span style="font-size:12px;color:#94A3B8;">PNG-карточка сформируется при отправке</span>`;
      });
  }
}

async function execTgConfirmSend() {
  const ctx = TG_CONFIRM_CTX;
  if (!ctx || typeof ctx.onConfirm !== "function") return;
  const btnEl = document.getElementById("btn-tg-confirm-send");
  const ta = document.getElementById("tg-confirm-txt");
  const finalText = ta ? ta.value : (ctx.text || "");
  if (btnEl) {
    btnEl.disabled = true;
    btnEl.textContent = "Отправка...";
  }
  try {
    const ok = await ctx.onConfirm(finalText);
    if (ok !== false) closeTgConfirmModal();
    else if (btnEl) { btnEl.disabled = false; btnEl.innerHTML = `${TG_ICON_SVG} Подтвердить и отправить`; }
  } catch (e) {
    showToast(e.message || "Ошибка отправки", true);
    if (btnEl) { btnEl.disabled = false; btnEl.innerHTML = `${TG_ICON_SVG} Подтвердить и отправить`; }
  }
}


/* ==========================================================================
   v 3.2.4 — Anonymous Install Counter & Interactive Russia Regions Map
   ========================================================================== */
let STATS_MAP_TAB = "regions";
let STATS_CFG_OPEN = false;
let STATS_AUTO_TRIGGERED = false;

const COUNTRY_NAMES_RU = {
  RU: "Россия", KZ: "Казахстан", BY: "Беларусь", UZ: "Узбекистан", AM: "Армения",
  GE: "Грузия", KG: "Киргизия", AZ: "Азербайджан", TJ: "Таджикистан", MD: "Молдова",
  UA: "Украина", DE: "Германия", US: "США", NL: "Нидерланды", TR: "Турция",
  AE: "ОАЭ", RS: "Сербия", PL: "Польша", FR: "Франция", GB: "Великобритания",
  FI: "Финляндия", EE: "Эстония", LV: "Латвия", LT: "Литва", IL: "Израиль",
};

function _ruHeatLevel(cnt) {
  const n = Number(cnt || 0);
  if (n <= 0) return 0;
  if (n <= 4) return 1;
  if (n <= 19) return 2;
  if (n <= 49) return 3;
  if (n <= 99) return 4;
  if (n <= 499) return 5;
  return 6;
}

function _fmtCountSp(n) {
  return String(Math.round(Number(n || 0))).replace(/\B(?=(\d{3})+(?!\d))/g, " ");
}

function setStatsMapTab(tab) {
  STATS_MAP_TAB = tab === "countries" ? "countries" : "regions";
  renderActiveView();
}

function toggleStatsCfgDrawer() {
  STATS_CFG_OPEN = !STATS_CFG_OPEN;
  renderActiveView();
}

async function _silentRefreshStatsIfLoading() {
  if (STATS_AUTO_TRIGGERED) return;
  STATS_AUTO_TRIGGERED = true;
  try {
    const r = await apiPost("/api/stats/refresh", { ping: false });
    if (r && r.stats && STATE && STATE.settings_full) {
      STATE.settings_full.install_stats = r.stats;
      if (ACTIVE_VIEW === "settings" && SETTINGS_SUBTAB === "about") renderActiveView();
    }
  } catch (_) {}
}

async function refreshInstallStatsNow() {
  try {
    showToast("Обновляю статистику установок...");
    const r = await apiPost("/api/stats/refresh", { ping: true });
    if (r.stats && STATE && STATE.settings_full) {
      STATE.settings_full.install_stats = r.stats;
    }
    renderActiveView();
    if (r.stats && r.stats.mode === "live") {
      showToast(`Статистика обновлена: ${_fmtCountSp(r.stats.total)} установок`);
    } else {
      showToast((r.stats && r.stats.error) || "Не удалось обновить статистику", true);
    }
  } catch (e) { showToast(e.message, true); }
}

async function toggleTelemetryEnabled(checked) {
  try {
    const r = await apiPost("/api/stats/config", { enabled: !!checked });
    if (STATE && STATE.settings_full) {
      STATE.settings_full.telemetry = r.telemetry;
      STATE.settings_full.install_stats = r.stats;
    }
    showToast(checked ? "Анонимная статистика установок включена" : "Отправка анонимной статистики отключена");
    renderActiveView();
  } catch (e) { showToast(e.message, true); }
}

async function saveTelemetryEndpoint() {
  const ep = (document.getElementById("tel-endpoint-in")?.value || "").trim();
  try {
    showToast("Подключаюсь к серверу статистики...");
    const r = await apiPost("/api/stats/config", { endpoint: ep });
    if (STATE && STATE.settings_full) {
      STATE.settings_full.telemetry = r.telemetry;
      STATE.settings_full.install_stats = r.stats;
    }
    if (r.stats && r.stats.mode === "live") {
      STATS_CFG_OPEN = false;
      showToast(`Сервер статистики подключён! Установок: ${_fmtCountSp(r.stats.total)}`);
    } else {
      showToast((r.stats && r.stats.error) || "Сервер не ответил — проверьте URL Cloudflare Worker", true);
    }
    renderActiveView();
  } catch (e) { showToast(e.message, true); }
}

function renderInstallStatsCard(sf) {
  const st = (sf && sf.install_stats) || { mode: "loading", total: 0, russia_total: 0, regions: {}, countries: {}, github_downloads: 0 };
  if (st.mode === "loading") _silentRefreshStatsIfLoading();
  const tCfg = (sf && sf.telemetry) || { enabled: true, endpoint: "" };
  const isLive = st.mode === "live";
  const regCounts = st.regions || {};
  const ctrCounts = st.countries || {};
  const ghDl = Number(st.github_downloads || 0);
  const mapArr = Array.isArray(window.RU_MAP_DATA) ? window.RU_MAP_DATA : [];

  const regNameByCode = {};
  mapArr.forEach((r) => { regNameByCode[r.c] = r.n; });

  const regRanked = Object.entries(regCounts)
    .map(([code, cnt]) => ({ code, name: regNameByCode[code] || code, count: Number(cnt || 0) }))
    .filter((x) => x.count > 0)
    .sort((a, b) => b.count - a.count || a.name.localeCompare(b.name, "ru"));

  const ctrRanked = Object.entries(ctrCounts)
    .map(([code, cnt]) => ({ code, name: COUNTRY_NAMES_RU[code] || code, count: Number(cnt || 0) }))
    .filter((x) => x.count > 0)
    .sort((a, b) => b.count - a.count || a.name.localeCompare(b.name, "ru"));

  const activeList = STATS_MAP_TAB === "countries" ? ctrRanked.slice(0, 10) : regRanked.slice(0, 10);
  const maxVal = activeList.length ? Math.max(1, activeList[0].count) : 1;

  const mapSvgHtml = mapArr.length
    ? `<svg class="ru-map-svg" viewBox="0 0 760 410" role="img" aria-label="Карта установок по регионам России">
        ${mapArr.map((r) => {
          const c = Number(regCounts[r.c] || 0);
          const lvl = _ruHeatLevel(c);
          const tip = `${r.n}|Установок: ${c > 0 ? _fmtCountSp(c) : "пока нет"}`;
          return `<path class="ru-reg${lvl > 0 ? " lvl-" + lvl : ""}" d="${r.d}" data-tip="${esc(tip)}"></path>`;
        }).join("")}
      </svg>`
    : `<div style="padding:52px 16px;text-align:center;color:var(--muted);font-size:12.5px;">Карта регионов России загружается...</div>`;

  const headlineHtml = isLive
    ? `<span>Аналитика YCLIENTS установлена на</span><span class="stats-big-num">${_fmtCountSp(st.total)}</span><span>компьютерах</span>`
    : st.mode === "loading"
      ? `<span>Загрузка статистики установок...</span>`
      : ghDl > 0
        ? `<span>Скачиваний релизов на GitHub:</span><span class="stats-big-num">${_fmtCountSp(ghDl)}</span>`
        : `<span>Обезличенная география установок</span><span class="badge muted">нет связи с сервером</span>`;

  const topListHtml = activeList.length
    ? activeList.map((it, idx) => {
        const pct = Math.max(4, Math.round((it.count / maxVal) * 100));
        return `<div class="stats-top-row">
          <div class="stats-top-line">
            <span class="stats-top-rank">${idx + 1}</span>
            <span class="stats-top-name" title="${esc(it.name)}">${esc(it.name)}</span>
            <span class="stats-top-val">${_fmtCountSp(it.count)}</span>
          </div>
          <div class="stats-top-track"><div class="stats-top-fill" style="width:${pct}%"></div></div>
        </div>`;
      }).join("")
    : `<div style="padding:14px 12px;border-radius:12px;background:var(--seg-bg);border:1px solid var(--lg-rim);font-size:12px;color:var(--muted);line-height:1.5;">
        ${isLive
          ? "Пока нет активных установок в выбранной категории — нажмите ↻ чтобы обновить счётчик."
          : (st.error ? esc(st.error) : "Ожидание ответа сервера статистики...")}
      </div>`;

  return `
    <div class="stats-map-card">
      <div class="stats-map-head">
        <div class="stats-big-title">${headlineHtml}</div>
        <div class="card-toolbar-group">
          <div class="segmented-bar" style="padding:3px;">
            <button class="seg-pill ${STATS_MAP_TAB === "regions" ? "active" : ""}" style="padding:5px 12px;font-size:12px;" onclick="setStatsMapTab('regions')">Регионы России</button>
            <button class="seg-pill ${STATS_MAP_TAB === "countries" ? "active" : ""}" style="padding:5px 12px;font-size:12px;" onclick="setStatsMapTab('countries')">Страны</button>
          </div>
          <button class="btn-ghost-pill" style="padding:6px 11px;font-size:12px;" onclick="refreshInstallStatsNow()" data-tip="Обновить счётчик|Отправить анонимный пинг и обновить карту установок.">↻</button>
        </div>
      </div>

      <div class="stats-map-grid">
        <div class="ru-map-stage">
          ${mapSvgHtml}
          <div class="ru-map-legend">
            <span class="ru-leg-item"><span class="ru-leg-box lvl-1"></span>1–4</span>
            <span class="ru-leg-item"><span class="ru-leg-box lvl-2"></span>5–19</span>
            <span class="ru-leg-item"><span class="ru-leg-box lvl-3"></span>20–49</span>
            <span class="ru-leg-item"><span class="ru-leg-box lvl-4"></span>50–99</span>
            <span class="ru-leg-item"><span class="ru-leg-box lvl-5"></span>100–499</span>
            <span class="ru-leg-item"><span class="ru-leg-box lvl-6"></span>500+</span>
          </div>
        </div>

        <div class="stats-top-col">
          <div class="stats-top-hdr">${STATS_MAP_TAB === "countries" ? "Топ стран" : "Больше всего установок"}</div>
          ${topListHtml}
          <div style="font-size:11.2px;color:var(--muted);margin-top:4px;">
            ${isLive
              ? `Всего в России на карте: <b>${_fmtCountSp(st.russia_total || 0)}</b>` + (ghDl > 0 ? ` • Скачиваний GitHub: <b>${_fmtCountSp(ghDl)}</b>` : "")
              : (ghDl > 0 ? `Скачиваний релизов на GitHub: <b>${_fmtCountSp(ghDl)}</b>` : "")}
          </div>
        </div>
      </div>

      ${STATS_CFG_OPEN ? `<div class="stats-cfg-drawer">
        <input class="v3-input" id="tel-endpoint-in" value="${esc(tCfg.endpoint || "")}" placeholder="https://analitika-stats.iman-anubis.workers.dev" style="flex:1;min-width:240px;" />
        <button class="btn-primary-pill" style="padding:7px 14px;font-size:12px;" onclick="saveTelemetryEndpoint()">Подключить и проверить</button>
      </div>` : ""}

      <div class="stats-foot-bar">
        <label style="display:flex;align-items:center;gap:7px;cursor:pointer;">
          <input type="checkbox" ${tCfg.enabled !== false ? "checked" : ""} onchange="toggleTelemetryEnabled(this.checked)" />
          <span>Отправлять анонимную статистику установок (только случайный ID и версия — без IP и данных салона)</span>
        </label>
        <button type="button" class="inline-help-link" onclick="toggleStatsCfgDrawer()" data-tip="Настройка сервера статистики|Адрес Cloudflare Worker для живой карты установок.">⚙ Сервер статистики</button>
      </div>
    </div>`;
}

function onSidebarMeterClick(view, subtab) { switchView(view || "main", subtab || null); }
