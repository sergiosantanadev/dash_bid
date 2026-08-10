
import "./styles.css";
import Chart from "chart.js/auto";
import Papa from "papaparse";
import * as XLSX from "xlsx";
import { buildGoalsIndex, matchGoalsToProduction, normalizeKey } from "./data.js";

const app = document.querySelector("#app");

app.innerHTML = `
<header class="bg-slate-900/80 backdrop-blur-md border-b border-slate-800 sticky top-0 z-50 px-4 sm:px-6 py-3.5 flex flex-wrap justify-between items-center gap-4">
  <div class="flex items-start space-x-3">
    <div class="p-2.5 bg-gradient-to-tr from-indigo-600 to-violet-500 rounded-xl shadow-lg shadow-indigo-500/20">
      <svg class="w-5 h-5 text-white" fill="none" stroke="currentColor" viewBox="0 0 24 24" aria-hidden="true">
        <path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M16 8v8m-4-5v5m-4-2v2m-2 4h12a2 2 0 002-2V6a2 2 0 00-2-2H6a2 2 0 00-2 2v12a2 2 0 002 2h12a2 2 0 002-2V6a2 2 0 00-2-2h-5.586a1 1 0 00-.707.293L7.293 8.293A1 1 0 007 9v10a2 2 0 002 2h8a2 2 0 002-2V8z"/>
      </svg>
    </div>
    <div class="flex flex-col">
      <div class="flex items-center gap-2">
        <h1 class="text-lg font-bold text-slate-100 tracking-tight">Dashboard Operacional - BID</h1>
        <span id="badge-status" class="hidden text-[10px] font-semibold bg-emerald-500/10 text-emerald-400 border border-emerald-500/20 px-2 py-0.5 rounded-full">Ativo</span>
      </div>
      <span class="text-[10px] font-medium text-slate-400 mt-0.5">Monitoramento e Gestão de Produção Assistencial</span>
    </div>
  </div>

  <div class="flex flex-wrap items-start gap-2">
    <div id="export-buttons" class="hidden flex flex-col items-center gap-1 no-print">
      <button id="btn-export-excel" type="button" class="h-9 bg-emerald-600/20 hover:bg-emerald-600/30 text-emerald-300 border border-emerald-500/30 font-medium text-xs px-3.5 rounded-lg shadow-sm transition flex items-center gap-2">
        <span aria-hidden="true">↓</span><span>Excel</span>
      </button>
      <span class="text-[9px] whitespace-nowrap min-h-[12px] opacity-0" aria-hidden="true">placeholder</span>
    </div>

    <div class="flex flex-col items-center gap-1 no-print">
      <label class="h-9 cursor-pointer bg-indigo-600 hover:bg-indigo-500 text-white font-medium text-xs px-4 rounded-lg shadow transition flex items-center gap-2">
        <span>↑</span><span id="upload-btn-text">Importar CSV</span>
        <input type="file" id="csv-file-input" accept=".csv,text/csv" class="hidden" />
      </label>
      <span id="upload-production-date" class="text-[9px] text-slate-500 whitespace-nowrap min-h-[12px]">Não carregado</span>
    </div>

    <div class="flex flex-col items-center gap-1 no-print">
      <label class="h-9 cursor-pointer bg-violet-600/20 hover:bg-violet-600/30 text-violet-200 border border-violet-500/40 font-medium text-xs px-4 rounded-lg shadow transition flex items-center gap-2">
        <span>¤</span><span id="upload-goals-btn-text">Importar Metas CNV</span>
        <input type="file" id="goals-file-input" accept=".csv,text/csv" class="hidden" />
      </label>
      <span id="upload-goals-date" class="text-[9px] text-slate-500 whitespace-nowrap min-h-[12px]">Não carregado</span>
    </div>
  </div>
</header>

<main id="dashboard-content" class="flex-1 p-4 sm:p-6 w-full max-w-none space-y-6 overflow-y-auto">
  <div id="app-message" class="hidden rounded-xl border px-4 py-3 text-xs" role="alert" aria-live="polite"></div>

  <div id="welcome-banner" class="bg-slate-900/50 border border-slate-800/80 rounded-2xl p-12 text-center flex flex-col items-center justify-center space-y-4 my-12">
    <div class="p-4 bg-indigo-500/10 border border-indigo-500/20 rounded-2xl text-indigo-400">
      <svg class="w-12 h-12" fill="none" stroke="currentColor" viewBox="0 0 24 24" aria-hidden="true"><path stroke-linecap="round" stroke-linejoin="round" stroke-width="1.5" d="M9 17v-2m3 2v-4m3 4v-6m2 10H7a2 2 0 01-2-2V5a2 2 0 012-2h5.586a1 1 0 01.707.293l5.414 5.414a1 1 0 01.293.707V19a2 2 0 01-2 2z"/></svg>
    </div>
    <div class="max-w-md">
      <h2 class="text-xl font-bold text-slate-100">Nenhum dado carregado</h2>
      <p class="text-sm text-slate-400 mt-1">Carregue um arquivo CSV de produção para visualizar o dashboard.</p>
    </div>
  </div>

  <section id="filter-section" class="hidden bg-slate-900 border border-slate-800 rounded-2xl p-5 shadow-xl space-y-4">
    <div class="flex flex-wrap items-center justify-between gap-4 pb-3 border-b border-slate-800">
      <div class="flex items-center space-x-2">
        <span class="text-indigo-400">⌕</span>
        <span class="text-xs font-semibold uppercase tracking-wider text-slate-300">Filtros de Análise</span>
        <span id="record-count" class="text-[11px] bg-slate-800 text-slate-400 px-2 py-0.5 rounded-full border border-slate-700">0 registros</span>
      </div>
      <button id="btn-reset-filters" type="button" class="no-print text-xs text-slate-400 hover:text-indigo-400 font-medium flex items-center gap-1 transition">↻ Limpar Filtros</button>
    </div>
    <div class="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-4">
      <div><label for="filter-unidade" class="block text-[11px] font-semibold uppercase text-slate-400 mb-1.5">Unidade</label><select id="filter-unidade" class="w-full bg-slate-950 border border-slate-800 rounded-xl px-3 py-2 text-xs text-slate-200 focus:outline-none focus:border-indigo-500"></select></div>
      <div><label for="filter-competencia" class="block text-[11px] font-semibold uppercase text-slate-400 mb-1.5">Mês / Competência</label><select id="filter-competencia" class="w-full bg-slate-950 border border-slate-800 rounded-xl px-3 py-2 text-xs text-slate-200 focus:outline-none focus:border-indigo-500"></select></div>
      <div><label for="filter-bid" class="block text-[11px] font-semibold uppercase text-slate-400 mb-1.5">Categoria (BID)</label><select id="filter-bid" class="w-full bg-slate-950 border border-slate-800 rounded-xl px-3 py-2 text-xs text-slate-200 focus:outline-none focus:border-indigo-500"></select></div>
      <div><label for="filter-especialidade" class="block text-[11px] font-semibold uppercase text-slate-400 mb-1.5">Especialidade</label><select id="filter-especialidade" class="w-full bg-slate-950 border border-slate-800 rounded-xl px-3 py-2 text-xs text-slate-200 focus:outline-none focus:border-indigo-500"></select></div>
    </div>
  </section>

  <section id="kpi-section" class="hidden grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-5">
    ${[
      ["Total Produção", "kpi-total", "Volume acumulado no filtro", "M13 7h8m0 0v8m0-8l-8 8-4-4-6 6"],
      ["Média Semanal", "kpi-weekly-avg", "Média por semana ativa", "M12 8v4l3 3m6-3a9 9 0 11-18 0 9 9 0 0118 0z"],
      ["Especialidades", "kpi-especialidades", "Serviços catalogados", "M19 11H5m14 0a2 2 0 012 2v6a2 2 0 01-2 2H5a2 2 0 01-2-2v-6a2 2 0 012-2m14 0V9a2 2 0 00-2-2M5 11V9a2 2 0 012-2m0 0V5a2 2 0 012-2h6a2 2 0 012 2v2M7 7h10"],
      ["Categorias (BID)", "kpi-bids", "Grupamentos ativos", "M7 7h.01M7 3h5c.512 0 1.024.195 1.414.586l7 7a2 2 0 010 2.828l-7 7a2 2 0 01-2.828 0l-7-7A1.994 1.994 0 013 12V7a4 4 0 014-4z"],
      ["Meta CNV / BID", "kpi-goal", "Importe as metas para comparar", "M15 12a3 3 0 11-6 0 3 3 0 016 0z M19 12a7 7 0 11-14 0 7 7 0 0114 0z", "kpi-goal-caption"],
      ["Atingimento da Meta", "kpi-goal-percent", "Produção em relação à meta", "M9 12l2 2 4-4m6 2a9 9 0 11-18 0 9 9 0 0118 0z"],
      ["Status da Meta", "kpi-goal-status", "Aguardando importação", "M13 16h-1v-4h-1m1-4h.01M21 12a9 9 0 11-18 0 9 9 0 0118 0z", "kpi-goal-difference"]
    ].map(([title, id, caption, icon, captionId]) => `
      <div class="bg-slate-900 border border-slate-800/80 rounded-2xl p-5 relative overflow-hidden shadow-sm">
        <div class="flex items-center justify-between">
          <span class="text-xs font-semibold uppercase tracking-wider text-slate-400">${title}</span>
          <span class="p-2 bg-indigo-500/10 text-indigo-400 rounded-xl border border-indigo-500/20">
            <svg class="w-4 h-4" fill="none" stroke="currentColor" viewBox="0 0 24 24" aria-hidden="true">
              <path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="${icon}"/>
            </svg>
          </span>
        </div>
        <h3 id="${id}" class="text-3xl font-extrabold text-slate-100 mt-3 tracking-tight">${id.startsWith("kpi-goal") ? "--" : "0"}</h3>
        <p id="${captionId || ""}" class="text-[11px] text-slate-500 mt-1">${caption}</p>
      </div>`).join("")}
  </section>

  <section id="charts-section" class="hidden grid grid-cols-1 lg:grid-cols-12 gap-6">
    <div class="bg-slate-900 border border-slate-800/80 rounded-2xl p-5 shadow-sm lg:col-span-12">
      <div class="flex items-center justify-between mb-4"><h2 id="weekly-chart-title" class="text-xs font-bold uppercase tracking-wider text-slate-300">Evolução por Semana</h2><span id="weekly-chart-subtitle" class="text-[11px] text-slate-500">Análise Semanal</span></div>
      <div class="relative h-72"><canvas id="chart-weekly"></canvas></div>
    </div>
    <div class="bg-slate-900 border border-slate-800/80 rounded-2xl p-5 shadow-sm lg:col-span-12">
      <div class="flex items-center justify-between mb-4"><h2 class="text-xs font-bold uppercase tracking-wider text-slate-300">Top 10 Especialidades Mais Demandadas</h2><span class="text-[11px] text-slate-500">Volume Total</span></div>
      <div class="relative h-80"><canvas id="chart-especialidades"></canvas></div>
    </div>
  </section>
</main>
`;

let rawData = [];
let goalsData = [];
let weeklyChart = null;
let espChart = null;

const $ = (selector) => document.querySelector(selector);
const fileInput = $("#csv-file-input");
const goalsFileInput = $("#goals-file-input");
const welcomeBanner = $("#welcome-banner");
const filterSection = $("#filter-section");
const kpiSection = $("#kpi-section");
const chartsSection = $("#charts-section");
const exportButtons = $("#export-buttons");
const badgeStatus = $("#badge-status");
const recordCount = $("#record-count");
const filterUnidade = $("#filter-unidade");
const filterCompetencia = $("#filter-competencia");
const filterBid = $("#filter-bid");
const filterEspecialidade = $("#filter-especialidade");
const btnResetFilters = $("#btn-reset-filters");
const btnExportExcel = $("#btn-export-excel");
const messageEl = $("#app-message");

Chart.defaults.color = "#94a3b8";
Chart.defaults.borderColor = "#1e293b";

const formatNum = (n) => new Intl.NumberFormat("pt-BR").format(n || 0);

const showMessage = (text, type = "error") => {
  messageEl.textContent = text;
  messageEl.className = `rounded-xl border px-4 py-3 text-xs ${
    type === "success"
      ? "bg-emerald-500/10 border-emerald-500/20 text-emerald-300"
      : "bg-rose-500/10 border-rose-500/20 text-rose-300"
  }`;
  messageEl.classList.remove("hidden");
  window.clearTimeout(showMessage.timer);
  showMessage.timer = window.setTimeout(() => messageEl.classList.add("hidden"), 6000);
};

const formatUploadDateTime = (date = new Date()) =>
  date.toLocaleString("pt-BR", {
    day: "2-digit", month: "2-digit", year: "numeric",
    hour: "2-digit", minute: "2-digit", second: "2-digit"
  });

const parseNum = (value) => {
  if (value === null || value === undefined || value === "") return 0;
  if (typeof value === "number") return Number.isFinite(value) ? value : 0;

  let cleaned = String(value).trim().replace(/\s/g, "").replace(/[R$%]/g, "");
  if (!cleaned) return 0;

  const comma = cleaned.lastIndexOf(",");
  const dot = cleaned.lastIndexOf(".");

  if (comma > -1 && dot > -1) {
    cleaned = comma > dot
      ? cleaned.replace(/\./g, "").replace(",", ".")
      : cleaned.replace(/,/g, "");
  } else if (comma > -1) {
    const digits = cleaned.length - comma - 1;
    cleaned = digits === 3 ? cleaned.replace(/,/g, "") : cleaned.replace(",", ".");
  } else if (dot > -1) {
    const digits = cleaned.length - dot - 1;
    cleaned = digits === 3 ? cleaned.replace(/\./g, "") : cleaned;
  }

  const parsed = Number(cleaned);
  return Number.isFinite(parsed) ? parsed : 0;
};

const getValue = (row, keyName) => {
  const wanted = normalizeKey(keyName);
  const entry = Object.entries(row).find(([key]) => normalizeKey(key) === wanted);
  return entry?.[1] ?? "";
};

const firstValue = (row, names) => {
  for (const name of names) {
    const value = getValue(row, name);
    if (String(value).trim() !== "") return value;
  }
  return "";
};

const parseCompetencia = (value) => {
  const text = String(value ?? "").trim();
  const match = text.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (!match) {
    const monthYear = text.match(/^(\d{1,2})[\/-](\d{4})$/);
    if (monthYear) {
      const month = Number(monthYear[1]);
      const year = Number(monthYear[2]);
      const monthNames = ["Janeiro","Fevereiro","Março","Abril","Maio","Junho","Julho","Agosto","Setembro","Outubro","Novembro","Dezembro"];
      return { month, year, sort: Number(`${year}${String(month).padStart(2,"0")}`), label: `${monthNames[month - 1] ?? text} ${year}` };
    }
    return { month: null, year: null, sort: Number.MAX_SAFE_INTEGER, label: text };
  }
  const month = Number(match[2]);
  const year = Number(match[3]);
  const monthNames = ["Janeiro","Fevereiro","Março","Abril","Maio","Junho","Julho","Agosto","Setembro","Outubro","Novembro","Dezembro"];
  return { month, year, sort: Number(`${year}${String(month).padStart(2,"0")}`), label: `${monthNames[month - 1] ?? text} ${year}` };
};

const validateHeaders = (fields = [], requiredGroups = []) => {
  const normalized = new Set(fields.map(normalizeKey));
  return requiredGroups
    .filter(group => !group.some(name => normalized.has(normalizeKey(name))))
    .map(group => group.join(" / "));
};

const normalizeProductionRow = (row) => {
  const competenciaRaw = String(firstValue(row, ["COMPETENCIA","MES"]) || "").trim();
  const competencia = parseCompetencia(competenciaRaw);
  const semanas = [1,2,3,4,5].map(n => parseNum(getValue(row, `SEMANA ${n}`)));
  const providedTotal = parseNum(getValue(row, "TOTAL"));
  const calculatedTotal = semanas.reduce((sum, value) => sum + value, 0);

  return {
    unidade: String(firstValue(row, ["UNIDADE"]) || "").trim(),
    cnv: String(firstValue(row, ["CNV","UNIDADE"]) || "").trim(),
    bid: String(firstValue(row, ["BID","CATEGORIA"]) || "").trim(),
    especialidade: String(firstValue(row, ["ESPECIALIDADE"]) || "").trim(),
    semana1: semanas[0],
    semana2: semanas[1],
    semana3: semanas[2],
    semana4: semanas[3],
    semana5: semanas[4],
    total: providedTotal > 0 ? providedTotal : calculatedTotal,
    competenciaRaw,
    competenciaMes: competencia.label,
    competenciaSort: competencia.sort
  };
};

const setDashboardVisible = () => {
  welcomeBanner.classList.add("hidden");
  filterSection.classList.remove("hidden");
  kpiSection.classList.remove("hidden");
  chartsSection.classList.remove("hidden");
  exportButtons.classList.remove("hidden");
  badgeStatus.classList.remove("hidden");
};

const populateDropdown = (selectEl, items, placeholder, preserve = true) => {
  const previous = preserve ? selectEl.value : "ALL";
  const unique = [...new Set(items.filter(v => String(v).trim() !== ""))]
    .sort((a,b) => String(a).localeCompare(String(b), "pt-BR", { sensitivity: "base" }));

  selectEl.innerHTML = "";
  const first = new Option(placeholder, "ALL");
  selectEl.add(first);

  unique.forEach(item => selectEl.add(new Option(item, item)));
  selectEl.value = unique.includes(previous) ? previous : "ALL";
};

const getUniqueValues = (key) => rawData.map(item => item[key]);

const updateCompetenciaDropdown = () => {
  const previous = filterCompetencia.value;
  const map = new Map();
  rawData.forEach(item => {
    if (item.competenciaMes && !map.has(item.competenciaMes)) map.set(item.competenciaMes, item.competenciaSort);
  });
  const sorted = [...map.entries()].sort((a,b) => a[1] - b[1]);
  filterCompetencia.innerHTML = "";
  filterCompetencia.add(new Option("Todos os Meses", "ALL"));
  sorted.forEach(([label]) => filterCompetencia.add(new Option(label, label)));
  filterCompetencia.value = [...map.keys()].includes(previous) ? previous : "ALL";
};

const updateBidDropdown = () => {
  const unidade = filterUnidade.value;
  const esp = filterEspecialidade.value;
  const competencia = filterCompetencia.value;

  const items = rawData.filter(item =>
    (unidade === "ALL" || item.unidade === unidade) &&
    (esp === "ALL" || item.especialidade === esp) &&
    (competencia === "ALL" || item.competenciaMes === competencia)
  );
  populateDropdown(filterBid, items.map(i => i.bid), "Todas as Categorias");
};

const updateEspecialidadeDropdown = () => {
  const unidade = filterUnidade.value;
  const bid = filterBid.value;
  const competencia = filterCompetencia.value;

  const items = rawData.filter(item =>
    (unidade === "ALL" || item.unidade === unidade) &&
    (bid === "ALL" || item.bid === bid) &&
    (competencia === "ALL" || item.competenciaMes === competencia)
  );
  populateDropdown(filterEspecialidade, items.map(i => i.especialidade), "Todas as Especialidades");
};

const initFilters = () => {
  populateDropdown(filterUnidade, getUniqueValues("unidade"), "Todas as Unidades", false);
  updateCompetenciaDropdown();
  updateBidDropdown();
  updateEspecialidadeDropdown();
};

const getFilteredData = () => {
  const unidade = filterUnidade.value;
  const competencia = filterCompetencia.value;
  const bid = filterBid.value;
  const esp = filterEspecialidade.value;

  return rawData.filter(item =>
    (unidade === "ALL" || item.unidade === unidade) &&
    (competencia === "ALL" || item.competenciaMes === competencia) &&
    (bid === "ALL" || item.bid === bid) &&
    (esp === "ALL" || item.especialidade === esp)
  );
};

const updateGoalKpis = (data, total) => {
  const goalEl = $("#kpi-goal");
  const goalCaption = $("#kpi-goal-caption");
  const percentEl = $("#kpi-goal-percent");
  const statusEl = $("#kpi-goal-status");
  const differenceEl = $("#kpi-goal-difference");

  if (!goalsData.length) {
    goalEl.textContent = percentEl.textContent = "--";
    goalCaption.textContent = "Importe as metas para comparar";
    statusEl.textContent = "Sem metas";
    differenceEl.textContent = "Aguardando importação";
    statusEl.className = "text-2xl font-extrabold text-slate-400 mt-3 tracking-tight";
    return;
  }

  let goalMatch;
  try {
    goalMatch = matchGoalsToProduction(data, goalsData);
  } catch (error) {
    goalEl.textContent = percentEl.textContent = "--";
    goalCaption.textContent = "Arquivo de metas com duplicidade";
    statusEl.textContent = "Dados inconsistentes";
    differenceEl.textContent = "Revise as metas repetidas";
    statusEl.className = "text-2xl font-extrabold text-rose-400 mt-3 tracking-tight";
    showMessage(error.message);
    return;
  }

  const matchingGoals = goalMatch.matched;
  if (!matchingGoals.length) {
    goalEl.textContent = percentEl.textContent = "--";
    goalCaption.textContent = "Nenhuma meta para o filtro";
    statusEl.textContent = "Sem meta";
    differenceEl.textContent = "Verifique CNV e BID do arquivo";
    statusEl.className = "text-2xl font-extrabold text-amber-400 mt-3 tracking-tight";
    return;
  }

  const goalTotal = matchingGoals.reduce((sum, goal) => sum + goal.meta, 0);
  const missingGoalCount = goalMatch.unmatchedProductionKeyCount;
  const hasUsableGoal = goalTotal > 0 && missingGoalCount === 0;

  if (!hasUsableGoal) {
    goalEl.textContent = goalTotal > 0 ? formatNum(goalTotal) : "--";
    goalCaption.textContent = missingGoalCount
      ? `${missingGoalCount} combinação(ões) sem meta no filtro`
      : "Nenhuma meta válida para o filtro";
    percentEl.textContent = "--";
    statusEl.textContent = "Sem meta";
    differenceEl.textContent = "Cadastre a meta CNV / BID para calcular o atingimento";
    statusEl.className = "text-2xl font-extrabold text-amber-400 mt-3 tracking-tight";
    return;
  }

  const percent = goalTotal > 0 ? total / goalTotal * 100 : 0;
  const difference = total - goalTotal;
  const status = difference >= 0 ? (difference === 0 ? "Meta atingida" : "Acima da meta") : "Abaixo da meta";

  goalEl.textContent = formatNum(goalTotal);
  goalCaption.textContent = `${matchingGoals.length} de ${goalMatch.productionKeyCount} meta(s) CNV / BID aplicada(s)`;
  percentEl.textContent = `${percent.toLocaleString("pt-BR", { maximumFractionDigits: 1 })}%`;
  statusEl.textContent = status;
  differenceEl.textContent = `${difference >= 0 ? "+" : ""}${formatNum(difference)} em relação à meta`;
  statusEl.className = `text-2xl font-extrabold mt-3 tracking-tight ${difference >= 0 ? "text-emerald-400" : "text-rose-400"}`;
};

const updateDashboard = () => {
  const data = getFilteredData();
  recordCount.textContent = `${data.length} de ${rawData.length} registros`;

  const total = data.reduce((sum, item) => sum + item.total, 0);
  const weekTotals = [1,2,3,4,5].map(week => data.reduce((sum, item) => sum + item[`semana${week}`], 0));

  const activeWeekKeys = new Set();
  data.forEach(item => {
    [1,2,3,4,5].forEach(week => {
      if (item[`semana${week}`] > 0) activeWeekKeys.add(`${item.competenciaRaw}::${week}`);
    });
  });
  const weeklyAvg = activeWeekKeys.size ? total / activeWeekKeys.size : 0;

  $("#kpi-total").textContent = formatNum(total);
  $("#kpi-weekly-avg").textContent = formatNum(Math.round(weeklyAvg));
  $("#kpi-especialidades").textContent = formatNum(new Set(data.map(d => d.especialidade).filter(Boolean)).size);
  $("#kpi-bids").textContent = formatNum(new Set(data.map(d => d.bid).filter(Boolean)).size);

  updateGoalKpis(data, total);
  renderEvolutionChart(data, weekTotals);
  renderEspecialidadesChart(data);
};

const renderEvolutionChart = (data, weekTotals) => {
  const canvas = $("#chart-weekly");
  if (weeklyChart) weeklyChart.destroy();

  const isAllMonths = filterCompetencia.value === "ALL";
  let labels;
  let values;

  if (isAllMonths) {
    const monthTotals = new Map();
    data.forEach(item => {
      monthTotals.set(item.competenciaMes, (monthTotals.get(item.competenciaMes) || 0) + item.total);
    });

    const order = new Map(rawData.map(item => [item.competenciaMes, item.competenciaSort]));
    const entries = [...monthTotals.entries()].sort((a,b) => (order.get(a[0]) ?? 0) - (order.get(b[0]) ?? 0));
    labels = entries.map(([label]) => label);
    values = entries.map(([,value]) => value);
    $("#weekly-chart-title").textContent = "Evolução da Produção por Mês";
    $("#weekly-chart-subtitle").textContent = "Visão Geral dos Meses";
  } else {
    labels = ["Semana 1","Semana 2","Semana 3","Semana 4","Semana 5"];
    values = weekTotals;
    $("#weekly-chart-title").textContent = "Evolução de Atendimentos por Semana";
    $("#weekly-chart-subtitle").textContent = filterCompetencia.value;
  }

  const ctx = canvas.getContext("2d");
  const gradient = ctx.createLinearGradient(0,0,0,250);
  gradient.addColorStop(0,"rgba(99,102,241,.35)");
  gradient.addColorStop(1,"rgba(99,102,241,0)");

  weeklyChart = new Chart(ctx, {
    type:"line",
    data:{ labels, datasets:[{
      label:"Volume Total", data:values, borderColor:"#818cf8", borderWidth:3,
      backgroundColor:gradient, fill:true, tension:.3,
      pointBackgroundColor:"#818cf8", pointBorderColor:"#0f172a", pointBorderWidth:2,
      pointRadius:5, pointHoverRadius:7
    }]},
    options:{
      responsive:true, maintainAspectRatio:false,
      plugins:{legend:{display:false}},
      scales:{y:{beginAtZero:true,grid:{color:"#1e293b"}},x:{grid:{display:false}}}
    }
  });
};

const renderEspecialidadesChart = (data) => {
  if (espChart) espChart.destroy();

  const totals = new Map();
  data.forEach(item => totals.set(item.especialidade, (totals.get(item.especialidade) || 0) + item.total));

  const sorted = [...totals.entries()]
    .filter(([name]) => name)
    .sort((a,b) => b[1] - a[1])
    .slice(0,10);

  espChart = new Chart($("#chart-especialidades").getContext("2d"), {
    type:"bar",
    data:{labels:sorted.map(([name]) => name),datasets:[{
      label:"Atendimentos",data:sorted.map(([,value])=>value),
      backgroundColor:"#38bdf8",hoverBackgroundColor:"#0284c7",borderRadius:6
    }]},
    options:{
      indexAxis:"y",responsive:true,maintainAspectRatio:false,
      plugins:{legend:{display:false}},
      scales:{x:{beginAtZero:true,grid:{color:"#1e293b"}},y:{grid:{display:false}}}
    }
  });
};

const parseProductionFile = (file) => new Promise((resolve,reject) => {
  Papa.parse(file,{
    header:true,skipEmptyLines:"greedy",encoding:"UTF-8",dynamicTyping:false,
    complete: results => {
      if (results.errors?.length) {
        const fatal = results.errors.filter(e => e.type === "Delimiter" || e.type === "Quotes");
        if (fatal.length) return reject(new Error(`CSV inválido: ${fatal[0].message}`));
      }

      const missing = validateHeaders(results.meta.fields, [
        ["UNIDADE"], ["ESPECIALIDADE"], ["COMPETENCIA","MES"], ["BID", "CATEGORIA"]
      ]);
      if (missing.length) {
        return reject(new Error(`Colunas obrigatórias não encontradas: ${missing.join(", ")}.`));
      }

      const rows = results.data.map(normalizeProductionRow)
        .filter(item => item.especialidade || item.total > 0);

      const invalidJoinRows = rows.filter(item => !item.cnv || !item.bid);
      if (invalidJoinRows.length) {
        return reject(new Error(`${invalidJoinRows.length} registro(s) de produção sem CNV/UNIDADE ou BID/CATEGORIA para cruzar com as metas.`));
      }

      if (!rows.length) return reject(new Error("O CSV não possui registros válidos."));
      resolve(rows);
    },
    error: error => reject(error)
  });
});

const parseGoalsFile = (file) => new Promise((resolve,reject) => {
  Papa.parse(file,{
    header:true,skipEmptyLines:"greedy",encoding:"UTF-8",dynamicTyping:false,
    complete: results => {
      const missing = validateHeaders(results.meta.fields, [
        ["CNV","UNIDADE"], ["BID","CATEGORIA"], ["META","METAS","VALOR META"]
      ]);
      if (missing.length) return reject(new Error(`Colunas de metas não encontradas: ${missing.join(", ")}.`));

      const rows = results.data.map(row => ({
        cnv:String(firstValue(row,["CNV","UNIDADE"]) || "").trim(),
        bid:String(firstValue(row,["BID","CATEGORIA"]) || "").trim(),
        meta:parseNum(firstValue(row,["META","METAS","VALOR META"]))
      })).filter(item => item.cnv && item.bid);

      buildGoalsIndex(rows);

      if (!rows.length) return reject(new Error("O CSV de metas não possui registros válidos."));
      resolve(rows);
    },
    error:error => reject(error)
  });
});

fileInput.addEventListener("change", async (event) => {
  const file = event.target.files?.[0];
  if (!file) return;

  $("#upload-btn-text").textContent = "Carregando...";
  try {
    rawData = await parseProductionFile(file);
    setDashboardVisible();
    initFilters();
    updateDashboard();
    $("#upload-btn-text").textContent = "Alterar CSV";
    $("#upload-production-date").textContent = `Atualizado: ${formatUploadDateTime()}`;
    showMessage(`${rawData.length} registros carregados com sucesso.`, "success");
  } catch (error) {
    rawData = [];
    $("#upload-btn-text").textContent = "Importar CSV";
    showMessage(error.message || "Não foi possível ler o CSV.");
  } finally {
    event.target.value = "";
  }
});

goalsFileInput.addEventListener("change", async (event) => {
  const file = event.target.files?.[0];
  if (!file) return;

  $("#upload-goals-btn-text").textContent = "Carregando...";
  try {
    goalsData = await parseGoalsFile(file);
    $("#upload-goals-btn-text").textContent = "Alterar Metas CNV";
    $("#upload-goals-date").textContent = `Atualizado: ${formatUploadDateTime()}`;
    if (rawData.length) updateDashboard();
    showMessage(`${goalsData.length} metas carregadas com sucesso.`, "success");
  } catch (error) {
    $("#upload-goals-btn-text").textContent = "Importar Metas CNV";
    showMessage(error.message || "Não foi possível ler o CSV de metas.");
  } finally {
    event.target.value = "";
  }
});

filterUnidade.addEventListener("change", () => {
  updateBidDropdown();
  updateEspecialidadeDropdown();
  updateDashboard();
});

filterBid.addEventListener("change", () => {
  updateEspecialidadeDropdown();
  updateDashboard();
});

filterEspecialidade.addEventListener("change", () => {
  updateBidDropdown();
  updateDashboard();
});

filterCompetencia.addEventListener("change", () => {
  updateBidDropdown();
  updateEspecialidadeDropdown();
  updateDashboard();
});

btnResetFilters.addEventListener("click", () => {
  filterUnidade.value = "ALL";
  filterCompetencia.value = "ALL";
  filterBid.value = "ALL";
  filterEspecialidade.value = "ALL";
  updateBidDropdown();
  updateEspecialidadeDropdown();
  updateDashboard();
});

btnExportExcel.addEventListener("click", () => {
  const data = getFilteredData();
  if (!data.length) {
    showMessage("Não há dados para exportar.");
    return;
  }

  const exportRows = data.map(item => ({
    UNIDADE:item.unidade,
    CNV:item.cnv,
    BID:item.bid,
    ESPECIALIDADE:item.especialidade,
    COMPETENCIA:item.competenciaRaw,
    "SEMANA 1":item.semana1,
    "SEMANA 2":item.semana2,
    "SEMANA 3":item.semana3,
    "SEMANA 4":item.semana4,
    "SEMANA 5":item.semana5,
    TOTAL:item.total
  }));

  const ws = XLSX.utils.json_to_sheet(exportRows);
  ws["!cols"] = [
    {wch:22},{wch:16},{wch:18},{wch:32},{wch:16},
    {wch:12},{wch:12},{wch:12},{wch:12},{wch:12},{wch:14}
  ];
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, "Dados");
  XLSX.writeFile(wb, `dashboard_operacional_${new Date().toISOString().slice(0,10)}.xlsx`);
});
