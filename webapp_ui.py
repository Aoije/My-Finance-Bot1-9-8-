"""Интерфейс Telegram Mini App."""
WEBAPP_HTML = r'''<!doctype html>
<html lang="ru">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1, viewport-fit=cover">
<title>My Finance</title>
<script src="https://telegram.org/js/telegram-web-app.js"></script>
<style>
:root {
  color-scheme: light;
  --bg: var(--tg-theme-bg-color, #ffffff);
  --text: var(--tg-theme-text-color, #191919);
  --hint: var(--tg-theme-hint-color, #666666);
  --card: var(--tg-theme-secondary-bg-color, #f3f4f6);
  --accent: #257de0;
  --danger: #ec4647;
  --line: rgba(128, 128, 128, 0.25);
}
@media (prefers-color-scheme: dark) {
  :root:not([data-theme="light"]) {
    color-scheme: dark;
    --bg: var(--tg-theme-bg-color, #191919);
    --text: var(--tg-theme-text-color, #efefef);
    --hint: var(--tg-theme-hint-color, #9c9c9c);
    --card: var(--tg-theme-secondary-bg-color, #262626);
    --accent: #338ced;
  }
}
:root[data-theme="dark"] {
  color-scheme: dark;
  --accent: #338ced;
}
* { box-sizing: border-box; }
body {
  margin: 0;
  background: var(--bg);
  color: var(--text);
  font: 15px/1.4 -apple-system, "Segoe UI", Roboto, system-ui, sans-serif;
  -webkit-text-size-adjust: 100%;
}
main { max-width: 560px; margin: 0 auto; padding: 12px 16px 40px; }
h2 { font-size: 16px; margin: 26px 0 10px; }
.hint { color: var(--hint); font-size: 13px; }
.tabs { display: flex; gap: 6px; overflow-x: auto; padding-bottom: 4px; scrollbar-width: none; }
.tabs::-webkit-scrollbar { display: none; }
.tab {
  flex: none; border: 0; border-radius: 999px; padding: 7px 14px;
  background: var(--card); color: var(--text); font: inherit; cursor: pointer;
}
.tab[aria-selected="true"] { background: var(--accent); color: #fff; }
.label { margin: 12px 0 0; font-size: 18px; font-weight: 600; }
.kpis { display: grid; grid-template-columns: 1fr 1fr; gap: 10px; margin-top: 12px; }
.kpi { background: var(--card); border-radius: 14px; padding: 12px 14px; }
.kpi.wide { grid-column: 1 / -1; }
.kpi .v { font-size: 20px; font-weight: 700; margin-top: 2px; word-break: break-word; }
.row { margin: 10px 0; }
.row .top { display: flex; justify-content: space-between; gap: 12px; }
.row .name { overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
.row .val { flex: none; font-variant-numeric: tabular-nums; }
.track { height: 8px; border-radius: 4px; background: var(--card); margin-top: 5px; overflow: hidden; }
.fill { height: 100%; border-radius: 4px; background: var(--accent); }
.fill.over { background: var(--danger); }
.card { background: var(--card); border-radius: 14px; padding: 12px; }
svg { display: block; width: 100%; height: auto; }
svg text { fill: var(--hint); font-size: 10px; }
.heat { display: grid; grid-template-columns: 22px repeat(24, 1fr); gap: 2px; align-items: center; }
.heat .d { font-size: 10px; color: var(--hint); }
.heat .c { aspect-ratio: 1; border-radius: 3px; background: var(--accent); cursor: pointer; }
.heat .h { font-size: 8px; color: var(--hint); text-align: center; }
.tx { display: flex; justify-content: space-between; gap: 12px; padding: 9px 0; border-bottom: 1px solid var(--line); }
.tx:last-child { border-bottom: 0; }
.tx .l { min-width: 0; }
.tx .cat { overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
.tx .amt { flex: none; font-variant-numeric: tabular-nums; font-weight: 600; }
.msg { text-align: center; color: var(--hint); padding: 40px 12px; }
#tip {
  position: fixed; z-index: 10; display: none; pointer-events: none;
  background: var(--text); color: var(--bg); border-radius: 8px;
  padding: 5px 9px; font-size: 12px; max-width: 80vw;
}
</style>
</head>
<body>
<main>
  <div class="tabs" id="tabs" role="tablist"></div>
  <div id="app"><div class="msg">Загрузка…</div></div>
</main>
<div id="tip"></div>
<script>
const tg = window.Telegram && window.Telegram.WebApp;
if (tg) {
  tg.ready();
  tg.expand();
  document.documentElement.dataset.theme = tg.colorScheme === "dark" ? "dark" : "light";
}

const TABS = [
  ["week", "Неделя"], ["month", "Месяц"], ["prevmonth", "Прошлый"],
  ["year", "Год"], ["12m", "12 мес."], ["90d", "90 дней"],
];
const WD = ["Пн", "Вт", "Ср", "Чт", "Пт", "Сб", "Вс"];
const KINDS = { income: "Доход", expense: "Расход", saving: "Накопление" };
const NS = "http://www.w3.org/2000/svg";

const el = (tag, attrs = {}, ...kids) => {
  const e = document.createElement(tag);
  for (const [k, v] of Object.entries(attrs)) {
    if (k === "class") e.className = v;
    else if (k === "style") e.style.cssText = v;
    else if (k.startsWith("on")) e[k] = v;
    else e.setAttribute(k, v);
  }
  for (const c of kids.flat()) if (c != null) e.append(c.nodeType ? c : document.createTextNode(String(c)));
  return e;
};
const svg = (tag, attrs = {}, text) => {
  const e = document.createElementNS(NS, tag);
  for (const [k, v] of Object.entries(attrs)) e.setAttribute(k, v);
  if (text != null) e.textContent = text;
  return e;
};
const fmt = (n) => Number(n).toLocaleString("ru-RU", { maximumFractionDigits: 2 });
const money = (n, cur) => fmt(n) + " " + cur;

let period = "month";
try { period = localStorage.getItem("period") || "month"; } catch (e) {}
if (!TABS.some((t) => t[0] === period)) period = "month";

// ---- подсказка
const tip = document.getElementById("tip");
function showTip(text, x, y) {
  tip.textContent = text;
  tip.style.display = "block";
  const w = tip.offsetWidth;
  tip.style.left = Math.max(8, Math.min(innerWidth - w - 8, x - w / 2)) + "px";
  tip.style.top = Math.max(8, y - 44) + "px";
}
document.addEventListener("click", (e) => {
  if (!e.target.closest("[data-tip]")) tip.style.display = "none";
});
function bindTip(node, text) {
  node.setAttribute("data-tip", "1");
  const show = (e) => {
    const r = node.getBoundingClientRect();
    showTip(text, r.left + r.width / 2, r.top);
  };
  node.addEventListener("click", show);
  node.addEventListener("mouseenter", show);
  node.addEventListener("mouseleave", () => (tip.style.display = "none"));
}

// ---- вкладки
const tabsEl = document.getElementById("tabs");
function renderTabs() {
  tabsEl.replaceChildren(...TABS.map(([k, t]) =>
    el("button", {
      class: "tab", role: "tab", "aria-selected": String(k === period),
      onclick: () => { period = k; try { localStorage.setItem("period", k); } catch (e) {} renderTabs(); load(); },
    }, t)));
}

// ---- блоки
function change(cur, prev) {
  if (!prev) return cur ? "раньше было 0" : "";
  const p = ((cur - prev) / prev) * 100;
  return (p > 0 ? "↑ " : "↓ ") + Math.abs(p).toFixed(1) + "% к прошлому периоду";
}

function kpis(d) {
  const net = d.income - d.expense;
  const kpi = (name, value, sub, wide) =>
    el("div", { class: "kpi" + (wide ? " wide" : "") },
      el("div", { class: "hint" }, name),
      el("div", { class: "v" }, value),
      sub ? el("div", { class: "hint" }, sub) : null);
  return el("div", { class: "kpis" },
    kpi("Доходы", money(d.income, d.currency), change(d.income, d.prev_income)),
    kpi("Расходы", money(d.expense, d.currency), change(d.expense, d.prev_expense)),
    kpi("Итог периода", (net > 0 ? "+" : "") + money(net, d.currency),
        "Свободно сейчас: " + money(d.free, d.currency), true));
}

function categories(d) {
  const box = el("div");
  if (!d.categories.length) return el("p", { class: "hint" }, "Расходов за период нет.");
  const max = d.categories[0].amount || 1;
  for (const c of d.categories.slice(0, 8)) {
    const share = d.expense ? (c.amount / d.expense) * 100 : 0;
    box.append(el("div", { class: "row" },
      el("div", { class: "top" },
        el("span", { class: "name" }, c.name),
        el("span", { class: "val" }, money(c.amount, d.currency) + " · " + share.toFixed(0) + "%")),
      el("div", { class: "track" }, el("div", { class: "fill", style: "width:" + (c.amount / max) * 100 + "%" }))));
  }
  return box;
}

function bars(d) {
  const s = d.series, n = s.values.length;
  const W = 340, H = 170, top = 16, bottom = 20;
  const max = Math.max(...s.values, 1);
  const root = svg("svg", { viewBox: `0 0 ${W} ${H}`, role: "img", "aria-label": "Расходы по времени" });
  const slot = W / n, bw = Math.max(2, slot * 0.66);
  root.append(svg("text", { x: 0, y: 10 }, "макс. " + fmt(max) + " " + d.currency));
  root.append(svg("line", { x1: 0, x2: W, y1: H - bottom, y2: H - bottom, stroke: "var(--line)" }));
  const step = Math.max(1, Math.ceil(n / 8));
  s.values.forEach((v, i) => {
    const h = (v / max) * (H - top - bottom);
    const x = i * slot + (slot - bw) / 2;
    if (v > 0) root.append(svg("rect", { x, y: H - bottom - h, width: bw, height: h, rx: Math.min(3, bw / 2), fill: "var(--accent)" }));
    if (i % step === 0) root.append(svg("text", { x: i * slot + slot / 2, y: H - 5, "text-anchor": "middle" }, s.labels[i]));
    const hit = svg("rect", { x: i * slot, y: 0, width: slot, height: H - bottom, fill: "transparent" });
    bindTip(hit, s.titles[i] + ": " + money(v, d.currency));
    root.append(hit);
  });
  return el("div", { class: "card" }, root);
}

function heat(d) {
  const max = Math.max(1, ...d.heat.flat());
  const grid = el("div", { class: "heat" });
  grid.append(el("span"));
  for (let h = 0; h < 24; h++) grid.append(el("span", { class: "h" }, h % 3 === 0 ? String(h) : ""));
  d.heat.forEach((row, wd) => {
    grid.append(el("span", { class: "d" }, WD[wd]));
    row.forEach((v, h) => {
      const c = el("div", { class: "c", style: "opacity:" + (v > 0 ? 0.15 + 0.85 * (v / max) : 0.06) });
      bindTip(c, `${WD[wd]}, ${h}:00 · ${money(v, d.currency)}`);
      grid.append(c);
    });
  });
  const byWd = d.heat.map((r) => r.reduce((a, b) => a + b, 0));
  const byH = Array.from({ length: 24 }, (_, h) => d.heat.reduce((a, r) => a + r[h], 0));
  const total = byWd.reduce((a, b) => a + b, 0);
  let text = "Расходов за период нет.";
  if (total > 0) {
    const wd = byWd.indexOf(Math.max(...byWd)), hr = byH.indexOf(Math.max(...byH));
    text = `Больше всего тратишь в ${WD[wd].toLowerCase()} (${money(byWd[wd], d.currency)}) и в ${hr}:00–${hr + 1}:00 (${money(byH[hr], d.currency)}).`;
  }
  return el("div", {}, el("div", { class: "card" }, grid), el("p", { class: "hint" }, text));
}

function progress(items, cur, empty) {
  if (!items.length) return el("p", { class: "hint" }, empty);
  const box = el("div");
  for (const it of items) {
    const pct = it.limit ? (it.spent / it.limit) * 100 : 0;
    box.append(el("div", { class: "row" },
      el("div", { class: "top" },
        el("span", { class: "name" }, it.name),
        el("span", { class: "val" }, `${fmt(it.spent)} / ${fmt(it.limit)} ${cur} · ${pct.toFixed(0)}%` + (it.warn && it.status ? " · " + it.status : ""))),
      el("div", { class: "track" }, el("div", { class: "fill" + (it.warn && it.status === "превышен" ? " over" : ""), style: "width:" + Math.min(100, pct) + "%" }))));
  }
  return box;
}

function recent(d) {
  if (!d.recent.length) return el("p", { class: "hint" }, "Операций за период нет.");
  const box = el("div", { class: "card" });
  for (const t of d.recent) {
    const sign = t.kind === "income" ? "+" : t.kind === "expense" ? "−" : "→";
    box.append(el("div", { class: "tx" },
      el("div", { class: "l" },
        el("div", { class: "cat" }, t.category),
        el("div", { class: "hint" }, t.date + (t.note ? " · " + t.note : ""))),
      el("div", { class: "amt" }, sign + fmt(Math.abs(t.amount)) + " " + d.currency)));
  }
  return box;
}

function render(d) {
  const app = document.getElementById("app");
  app.replaceChildren(
    el("p", { class: "label" }, d.label),
    kpis(d),
    el("h2", {}, "Расходы по категориям"), categories(d),
    el("h2", {}, "Динамика расходов"), bars(d),
    el("h2", {}, "Когда ты тратишь"), heat(d),
    el("h2", {}, "Бюджеты на этот месяц"),
    progress(d.budgets.map((b) => ({ name: b.category, spent: b.spent, limit: b.limit, status: b.status, warn: true })), d.currency, "Бюджеты не заданы."),
    el("h2", {}, "Цели накоплений"),
    progress(d.goals.map((g) => ({ name: g.title, spent: g.saved, limit: g.target, warn: false })), d.currency, "Целей пока нет."),
    el("h2", {}, "Последние операции"), recent(d));
}

function message(text) {
  document.getElementById("app").replaceChildren(el("div", { class: "msg" }, text));
}

let token = 0;
async function load() {
  const mine = ++token;
  message("Загрузка…");
  try {
    const r = await fetch("/api/data?period=" + encodeURIComponent(period), {
      headers: { "X-Init-Data": (tg && tg.initData) || "" },
    });
    if (mine !== token) return;
    if (r.status === 401) return message("Открой приложение из Telegram: кнопка меню бота или команда /app.");
    if (r.status === 403) return message("Сначала настрой бота: отправь ему /start.");
    if (!r.ok) throw new Error(r.status);
    render(await r.json());
  } catch (e) {
    if (mine === token) message("Не удалось загрузить данные. Проверь, что бот запущен, и попробуй ещё раз.");
  }
}

renderTabs();
load();
</script>
</body>
</html>
'''
