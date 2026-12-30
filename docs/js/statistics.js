import { $, clearError, formatNumber, setLoading, show, showError } from "./ui.js";
import { createPythonRuntime } from "./python-runtime.js";

const COLORS = ["#005ca9", "#1687d1", "#55a8e2", "#2f855a", "#71b882", "#d97706", "#e7a943", "#7c5cbf", "#ad8ee0", "#be5c69", "#3d7a8f", "#7f8c4b"];
const HEAT_POS_STOPS = [[255, 255, 255], [220, 252, 231], [134, 239, 172], [34, 197, 94], [21, 128, 61]];
const HEAT_NEG_STOPS = [[255, 255, 255], [254, 226, 226], [252, 165, 165], [239, 68, 68], [153, 27, 27]];
const HEAT_ZERO = "#ffffff";
const HEAT_NONE = "#e2e8f0";
const SHORT_MONTHS = ["janv.", "févr.", "mars", "avr.", "mai", "juin", "juil.", "août", "sept.", "oct.", "nov.", "déc."];
const CITY_COLLATOR = new Intl.Collator("fr-FR", { sensitivity: "base" });
const METRICS = {
  clients: { label: "Porteurs touchés", unit: "porteurs", format: (value) => formatNumber(value) },
  revenue: { label: "CA porteurs", unit: "€", format: (value) => new Intl.NumberFormat("fr-FR", { style: "currency", currency: "EUR", maximumFractionDigits: 0 }).format(value) },
};
const state = { runtime: createPythonRuntime(), report: null, metric: "clients", selectedEntity: null, heatmapMode: "mom" };

function updateCurrentDateTime() {
  $("currentDateTime").textContent = new Intl.DateTimeFormat("fr-FR", { dateStyle: "medium", timeStyle: "short" }).format(new Date());
}

function selectedSeries() {
  const start = Math.min(Number($("windowStart").value), Number($("windowEnd").value));
  const end = Math.max(Number($("windowStart").value), Number($("windowEnd").value));
  const metric = state.report.metrics[state.metric];
  return {
    periods: state.report.periods.slice(start, end + 1),
    cities: metric.cities.map((city) => ({ key: city.key, city: city.city, values: city.values.slice(start, end + 1) })),
    totals: metric.totals.slice(start, end + 1),
    start,
    end,
  };
}

function updateWindowHighlight() {
  const max = Math.max(1, state.report.periods.length - 1);
  const start = Math.min(Number($("windowStart").value), Number($("windowEnd").value));
  const end = Math.max(Number($("windowStart").value), Number($("windowEnd").value));
  const trackWidth = $("windowHighlight").parentElement.clientWidth || 0;
  const usable = Math.max(0, trackWidth - 16);
  $("windowHighlight").style.left = `${8 + (start / max) * usable}px`;
  $("windowHighlight").style.width = `${((end - start) / max) * usable}px`;
  const endOnTop = start === end && end === 0;
  $("windowStart").style.zIndex = endOnTop ? "3" : "4";
  $("windowEnd").style.zIndex = endOnTop ? "4" : "3";
}

function comparisonPeriod(data) {
  if (state.heatmapMode === "yoy") {
    const last = state.report.periods[data.end];
    const index = state.report.periods.findIndex((period) => period.year === last.year - 1 && period.month === last.month);
    return index < 0 ? null : { index, label: state.report.periods[index].label };
  }
  return data.end === 0 ? null : { index: data.end - 1, label: state.report.periods[data.end - 1].label };
}

function esc(value) {
  return String(value).replace(/[&<>"']/g, (character) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#039;" })[character]);
}

function renderAreaChart(data) {
  const svg = $("areaChart");
  const tooltip = $("chartTooltip");
  const shell = $("chartShell");
  const width = 960;
  const height = 360;
  const margin = { top: 18, right: 20, bottom: 46, left: 66 };
  const chartWidth = width - margin.left - margin.right;
  const chartHeight = height - margin.top - margin.bottom;
  const count = data.periods.length;
  const maximum = Math.max(...data.totals, 1);
  const zoom = Number($("yZoom").value);
  const visibleSpan = maximum / zoom;
  const minVisible = (maximum - visibleSpan) * (Number($("yPan").value) / 100);
  const maxVisible = minVisible + visibleSpan;
  const scrollTrack = $("chartScrollTrack");
  const scrollThumb = $("chartScrollThumb");
  const thumbSize = Math.max(14, (100 / zoom));
  scrollTrack.classList.toggle("hidden", zoom === 1);
  scrollThumb.style.height = `${thumbSize}%`;
  scrollThumb.style.top = `${(Number($("yPan").value) / 100) * (100 - thumbSize)}%`;
  const x = (index) => margin.left + (count === 1 ? chartWidth / 2 : (index * chartWidth) / (count - 1));
  const y = (value) => margin.top + chartHeight - ((value - minVisible) / visibleSpan) * chartHeight;
  const grid = Array.from({ length: 5 }, (_, index) => {
    const value = minVisible + (visibleSpan * index) / 4;
    const position = y(value);
    return `<line x1="${margin.left}" y1="${position}" x2="${width - margin.right}" y2="${position}" stroke="#dbe7f0" stroke-width="1" /><text x="${margin.left - 10}" y="${position + 4}" text-anchor="end" fill="#64748b" font-size="11">${esc(formatNumber(Math.round(value)))}</text>`;
  }).join("");
  const upper = Array(count).fill(0);
  const areas = data.cities.map((city, cityIndex) => {
    const lower = [...upper];
    city.values.forEach((value, index) => { upper[index] += value; });
    const topPoints = city.values.map((_, index) => `${x(index)},${y(upper[index])}`).join(" ");
    const bottomPoints = city.values.map((_, index) => `${x(index)},${y(lower[index])}`).reverse().join(" ");
    const opacity = state.selectedEntity && state.selectedEntity !== city.key ? "0.10" : "0.82";
    return `<polygon points="${topPoints} ${bottomPoints}" fill="${COLORS[cityIndex % COLORS.length]}" fill-opacity="${opacity}" />`;
  }).join("");
  const labelStep = Math.max(1, Math.ceil(count / 7));
  const labels = data.periods.map((period, index) => index % labelStep === 0 || index === count - 1 ? `<text x="${x(index)}" y="${height - 16}" text-anchor="middle" fill="#64748b" font-size="11">${esc(period.label)}</text>` : "").join("");
  svg.setAttribute("viewBox", `0 0 ${width} ${height}`);
  svg.innerHTML = `<defs><clipPath id="chartViewport"><rect x="${margin.left}" y="${margin.top}" width="${chartWidth}" height="${chartHeight}" /></clipPath></defs><rect width="${width}" height="${height}" fill="#ffffff" />${grid}<g clip-path="url(#chartViewport)">${areas}</g><line x1="${margin.left}" y1="${y(0)}" x2="${width - margin.right}" y2="${y(0)}" stroke="#a9c0d0" stroke-width="1" />${labels}<line id="hoverGuide" class="hidden" y1="${margin.top}" y2="${margin.top + chartHeight}" stroke="#102033" stroke-width="1" stroke-dasharray="4 4" />`;
  $("chartLegend").innerHTML = data.cities.map((city, index) => `<button class="legend-item ${state.selectedEntity === city.key ? "legend-item--selected" : ""}" type="button" data-entity-key="${esc(city.key)}" aria-pressed="${state.selectedEntity === city.key}"><i class="h-2 w-2 shrink-0" style="background:${COLORS[index % COLORS.length]}"></i>${esc(city.city)}</button>`).join("");

  const guide = $("hoverGuide");
  svg.onpointermove = (event) => {
    const rect = svg.getBoundingClientRect();
    const pointX = ((event.clientX - rect.left) / rect.width) * width;
    const pointY = ((event.clientY - rect.top) / rect.height) * height;
    const nearest = count === 1 ? 0 : Math.max(0, Math.min(count - 1, Math.round(((pointX - margin.left) / chartWidth) * (count - 1))));
    if (pointX < margin.left || pointX > width - margin.right || pointY < margin.top || pointY > margin.top + chartHeight) {
      tooltip.classList.add("hidden");
      guide.classList.add("hidden");
      return;
    }
    const valueAtPointer = minVisible + ((margin.top + chartHeight - pointY) / chartHeight) * visibleSpan;
    let cumulative = 0;
    let hoveredCity = null;
    for (const city of data.cities) {
      const next = cumulative + city.values[nearest];
      if (valueAtPointer >= cumulative && valueAtPointer <= next && city.values[nearest] > 0) {
        hoveredCity = city;
        break;
      }
      cumulative = next;
    }
    guide.setAttribute("x1", String(x(nearest)));
    guide.setAttribute("x2", String(x(nearest)));
    guide.classList.remove("hidden");
    const shellRect = shell.getBoundingClientRect();
    tooltip.style.left = `${Math.min(event.clientX - shellRect.left + 14, shell.clientWidth - 190)}px`;
    tooltip.style.top = `${Math.max(8, event.clientY - shellRect.top - 16)}px`;
    const metric = METRICS[state.metric];
    tooltip.innerHTML = `<p class="font-semibold text-slate-800">${esc(data.periods[nearest].label)}</p>${hoveredCity ? `<p class="mt-1 text-slate-600">${esc(hoveredCity.city)}</p><strong class="text-brand-700">${metric.format(hoveredCity.values[nearest])} ${metric.unit}</strong>` : `<p class="mt-1 text-slate-600">Total : <strong>${metric.format(data.totals[nearest])}</strong></p>`}`;
    tooltip.classList.remove("hidden");
  };
  svg.onpointerleave = () => {
    tooltip.classList.add("hidden");
    guide.classList.add("hidden");
  };
}

function renderRanking(element, rows, trend, emptyMessage, metric) {
  element.innerHTML = rows.length ? rows.map((row, index) => `<li class="flex items-center justify-between gap-4 px-4 py-3"><div class="min-w-0"><span class="mr-3 inline-block w-5 text-xs font-bold text-slate-400">${index + 1}</span><strong class="text-sm font-medium">${esc(row.city)}</strong></div><span class="shrink-0 text-sm font-semibold ${trend === "up" ? "text-emerald-700" : "text-red-700"}">${trend === "up" ? "+" : ""}${metric.format(row.change)}</span></li>`).join("") : `<li class="px-4 py-5 text-sm text-slate-500">${emptyMessage}</li>`;
}

function heatColor(ratio, stops) {
  const scaled = Math.max(0, Math.min(1, ratio)) * (stops.length - 1);
  const index = Math.min(stops.length - 2, Math.floor(scaled));
  const blend = scaled - index;
  const channels = stops[index].map((from, channel) => Math.round(from + (stops[index + 1][channel] - from) * blend));
  return `rgb(${channels.join(", ")})`;
}

function quantile(sorted, probability) {
  const position = (sorted.length - 1) * probability;
  const lower = Math.floor(position);
  const upper = Math.ceil(position);
  return sorted[lower] + (sorted[upper] - sorted[lower]) * (position - lower);
}

function deltaColor(change, reference) {
  if (change === null) return HEAT_NONE;
  if (change === 0) return HEAT_ZERO;
  return heatColor(Math.log1p(Math.abs(change)) / Math.log1p(reference), change > 0 ? HEAT_POS_STOPS : HEAT_NEG_STOPS);
}

function shortPeriod(period) {
  return `${SHORT_MONTHS[period.month - 1]} ${String(period.year).slice(-2)}`;
}

function heatmapDelta(data, city, index, fullValues, periodIndexByKey, start) {
  const period = data.periods[index];
  if (state.heatmapMode === "yoy") {
    const previousIndex = periodIndexByKey.get(`${period.year - 1}-${period.month}`);
    if (previousIndex === undefined) return null;
    return { change: city.values[index] - fullValues[previousIndex], previousLabel: state.report.periods[previousIndex].label };
  }
  if (index === 0) return null;
  return { change: city.values[index] - city.values[index - 1], previousLabel: data.periods[index - 1].label };
}

function renderHeatmap(data) {
  const table = $("heatmapTable");
  const tooltip = $("heatmapTooltip");
  const section = table.closest("section");
  const metric = METRICS[state.metric];
  tooltip.classList.add("hidden");
  $("heatmapModeButton").textContent = state.heatmapMode === "mom" ? "MoM · mois précédent ⇄" : "YoY · même mois N-1 ⇄";
  const rows = [...data.cities].sort((a, b) => CITY_COLLATOR.compare(a.city, b.city));
  const fullValues = new Map(state.report.metrics[state.metric].cities.map((city) => [city.key, city.values]));
  const periodIndexByKey = new Map(state.report.periods.map((period, index) => [`${period.year}-${period.month}`, index]));
  const start = state.report.periods.length - data.periods.length;
  const deltas = rows.map((city) => city.values.map((_, index) => heatmapDelta(data, city, index, fullValues.get(city.key), periodIndexByKey, start)));
  const magnitudes = deltas.flat().filter((delta) => delta !== null).map((delta) => Math.abs(delta.change)).sort((a, b) => a - b);
  const reference = Math.max(1, quantile(magnitudes, 0.95));
  const header = `<thead><tr><th class="heatmap-th-city heatmap-th-month">Ville / secteur</th>${data.periods.map((period) => `<th class="heatmap-th-month" title="${esc(period.label)}">${esc(shortPeriod(period))}</th>`).join("")}</tr></thead>`;
  const body = rows.map((city, rowIndex) => {
    const dimmed = state.selectedEntity && state.selectedEntity !== city.key;
    const selected = state.selectedEntity === city.key;
    const className = `heatmap-row${dimmed ? " heatmap-row--dimmed" : ""}${selected ? " heatmap-row--selected" : ""}`;
    const cells = city.values.map((value, index) => {
      const delta = deltas[rowIndex][index];
      const color = deltaColor(delta ? delta.change : null, reference);
      const detail = !delta ? "Sans référence" : `Écart vs ${delta.previousLabel} : ${delta.change >= 0 ? "+" : ""}${metric.format(delta.change)} ${metric.unit}`;
      const label = `${city.city} · ${data.periods[index].label} : ${metric.format(value)} ${metric.unit} · ${detail}`;
      return `<td class="heatmap-cell" style="background:${color}" data-period-index="${index}" aria-label="${esc(label)}"></td>`;
    }).join("");
    return `<tr class="${className}" data-city-key="${esc(city.key)}"><th class="heatmap-td-city font-normal" scope="row">${esc(city.city)}</th>${cells}</tr>`;
  }).join("");
  table.innerHTML = `${header}<tbody>${body}</tbody>`;

  table.onpointermove = (event) => {
    const cell = event.target.closest("td.heatmap-cell");
    if (!cell) {
      tooltip.classList.add("hidden");
      return;
    }
    const row = cell.closest("tr");
    const periodIndex = Number(cell.dataset.periodIndex);
    const rowIndex = rows.findIndex((item) => item.key === row.dataset.cityKey);
    const city = rows[rowIndex];
    const value = city.values[periodIndex];
    const delta = deltas[rowIndex][periodIndex];
    const deltaLine = !delta
      ? `<p class="mt-1 text-slate-500">${state.heatmapMode === "yoy" ? "Année précédente absente" : "Référence hors fenêtre"}</p>`
      : `<p class="mt-1 text-slate-500">${esc(delta.previousLabel)} : <strong class="text-slate-800">${delta.change >= 0 ? "+" : ""}${metric.format(delta.change)} ${metric.unit}</strong></p>`;
    tooltip.innerHTML = `<p class="font-semibold text-slate-800">${esc(city.city)} · ${esc(data.periods[periodIndex].label)}</p><strong class="mt-1 block text-brand-700">${metric.format(value)} ${metric.unit}</strong>${deltaLine}`;
    const rect = section.getBoundingClientRect();
    tooltip.style.left = `${Math.min(event.clientX - rect.left + 14, section.clientWidth - 200)}px`;
    tooltip.style.top = `${Math.max(8, event.clientY - rect.top - 16)}px`;
    tooltip.classList.remove("hidden");
  };
  table.onpointerleave = () => tooltip.classList.add("hidden");
  table.onclick = (event) => {
    const row = event.target.closest("tr[data-city-key]");
    if (!row) return;
    state.selectedEntity = state.selectedEntity === row.dataset.cityKey ? null : row.dataset.cityKey;
    renderDashboard();
  };
}

function renderDashboard() {
  updateWindowHighlight();
  const data = selectedSeries();
  const metric = METRICS[state.metric];
  const fullCities = state.report.metrics[state.metric].cities;
  const fullValues = new Map(fullCities.map((city) => [city.key, city.values]));
  const comparison = comparisonPeriod(data);
  const latestTotal = data.totals.at(-1) || 0;
  const previousTotal = comparison ? fullCities.reduce((sum, city) => sum + (city.values[comparison.index] || 0), 0) : null;
  const change = comparison ? latestTotal - previousTotal : null;
  const comparisonLabel = state.heatmapMode === "mom" ? "Écart vs mois précédent" : "Écart vs même mois N-1";
  const changeText = change === null ? "—" : `${change > 0 ? "+" : ""}${metric.format(change)}`;
  const changeColor = change === null ? "text-slate-400" : change === 0 ? "text-slate-700" : change > 0 ? "text-emerald-700" : "text-red-700";
  const comparedLabel = comparison ? `${data.periods.at(-1).label} vs ${comparison.label}` : "Comparaison indisponible";
  $("monthWindowLabel").textContent = `${data.periods.length} mois`;
  $("windowPeriod").textContent = `${data.periods[0].label} — ${data.periods.at(-1).label}`;
  $("metricTitle").textContent = metric.label;
  $("metricDescription").textContent = state.metric === "clients" ? "Porteurs par commune ou sous-ensemble" : "Chiffre d’affaires porteurs par commune ou sous-ensemble";
  $("dashboardStats").innerHTML = `<article class="p-4"><p class="text-xs text-slate-500">${metric.label} · ${data.periods.at(-1).label}</p><strong class="mt-1 block text-3xl font-bold tracking-tight text-brand-700">${metric.format(latestTotal)}</strong></article><article class="p-4"><p class="text-xs text-slate-500">${comparisonLabel}</p><strong class="mt-1 block text-3xl font-bold tracking-tight ${changeColor}">${changeText}</strong><p class="mt-1 text-xs text-slate-500">${comparedLabel}</p></article><article class="p-4"><p class="text-xs text-slate-500">Villes / secteurs suivis</p><strong class="mt-1 block text-3xl font-bold tracking-tight text-brand-700">${formatNumber(data.cities.length)}</strong></article><article class="p-4"><p class="text-xs text-slate-500">Navigation du graphique</p><p class="mt-1 text-xs leading-5 text-slate-600">Cliquez une ville dans la légende pour la mettre en évidence.</p></article>`;
  renderAreaChart(data);
  renderHeatmap(data);
  const changes = comparison ? data.cities.map((city) => ({ city: city.city, change: city.values.at(-1) - (fullValues.get(city.key)[comparison.index] || 0) })) : [];
  $("gainersPeriod").textContent = comparedLabel;
  $("losersPeriod").textContent = comparedLabel;
  renderRanking($("gainers"), changes.filter((row) => row.change > 0).sort((a, b) => b.change - a.change).slice(0, 10), "up", "Aucune hausse sur cette période.", metric);
  renderRanking($("losers"), changes.filter((row) => row.change < 0).sort((a, b) => a.change - b.change).slice(0, 10), "down", "Aucune baisse sur cette période.", metric);
}

async function loadFile(file) {
  clearError();
  if (!file?.name?.toLowerCase().endsWith(".xlsx")) {
    showError(new Error("Veuillez sélectionner un fichier Gestion clients au format .xlsx."));
    return;
  }
  try {
    await state.runtime.ensureReady();
    setLoading(true, "Analyse des statistiques", "Lecture de l’historique du fichier Gestion clients.", 45);
    await state.runtime.writeMasterFile(file);
    state.report = await state.runtime.dashboard({ master_path: "/tmp/master.xlsx" });
    state.metric = "clients";
    state.selectedEntity = null;
    $("metricSelect").value = state.metric;
    $("statisticsFileName").textContent = file.name;
    const lastIndex = String(state.report.periods.length - 1);
    $("windowStart").max = lastIndex;
    $("windowEnd").max = lastIndex;
    $("windowStart").value = "0";
    $("windowEnd").value = lastIndex;
    show($("statisticsEmpty"), false);
    show($("statisticsDashboard"));
    renderDashboard();
    setLoading(true, "Statistiques prêtes", "Les graphiques ont été calculés localement.", 100);
  } catch (error) {
    showError(error);
  } finally {
    setLoading(false);
  }
}

$("statisticsInput").addEventListener("change", () => loadFile($("statisticsInput").files[0]));
$("statisticsClear").addEventListener("click", () => {
  $("statisticsInput").value = "";
  state.report = null;
  show($("statisticsDashboard"), false);
  show($("statisticsEmpty"));
  clearError();
});
$("statisticsDropzone").addEventListener("dragover", (event) => { event.preventDefault(); $("statisticsDropzone").classList.add("border-brand-500", "bg-brand-50"); });
$("statisticsDropzone").addEventListener("dragleave", () => $("statisticsDropzone").classList.remove("border-brand-500", "bg-brand-50"));
$("statisticsDropzone").addEventListener("drop", (event) => { event.preventDefault(); $("statisticsDropzone").classList.remove("border-brand-500", "bg-brand-50"); loadFile(event.dataTransfer.files[0]); });
$("windowStart").addEventListener("input", () => {
  $("windowStart").value = String(Math.min(Number($("windowStart").value), Number($("windowEnd").value)));
  renderDashboard();
});
$("windowEnd").addEventListener("input", () => {
  $("windowEnd").value = String(Math.max(Number($("windowEnd").value), Number($("windowStart").value)));
  renderDashboard();
});
window.addEventListener("resize", () => {
  if (state.report) updateWindowHighlight();
});
$("metricSelect").addEventListener("change", () => {
  state.metric = $("metricSelect").value;
  state.selectedEntity = null;
  renderDashboard();
});
$("chartLegend").addEventListener("click", (event) => {
  const item = event.target.closest("button[data-entity-key]");
  if (!item) return;
  state.selectedEntity = state.selectedEntity === item.dataset.entityKey ? null : item.dataset.entityKey;
  renderDashboard();
});
$("heatmapModeButton").addEventListener("click", () => {
  state.heatmapMode = state.heatmapMode === "mom" ? "yoy" : "mom";
  renderDashboard();
});
const heatmapHelp = $("heatmapHelp");
const heatmapHelpPanel = $("heatmapHelpPanel");
function toggleHeatmapHelp(visible) {
  show(heatmapHelpPanel, visible);
  heatmapHelp.setAttribute("aria-expanded", String(visible));
}
heatmapHelp.addEventListener("click", (event) => {
  event.stopPropagation();
  toggleHeatmapHelp(heatmapHelpPanel.classList.contains("hidden"));
});
document.addEventListener("click", (event) => {
  if (!heatmapHelpPanel.classList.contains("hidden") && !event.target.closest("#heatmapHelp, #heatmapHelpPanel")) toggleHeatmapHelp(false);
});
document.addEventListener("keydown", (event) => {
  if (event.key === "Escape") toggleHeatmapHelp(false);
});
$("yZoom").addEventListener("input", () => {
  const zoom = Number($("yZoom").value);
  $("yZoomLabel").textContent = `${Math.round(zoom * 100)} %`;
  if (zoom === 1) $("yPan").value = "0";
  renderDashboard();
});
$("yPan").addEventListener("input", renderDashboard);
$("chartShell").addEventListener("wheel", (event) => {
  if (Number($("yZoom").value) === 1) return;
  event.preventDefault();
  $("yPan").value = String(Math.max(0, Math.min(100, Number($("yPan").value) + Math.sign(event.deltaY) * 8)));
  renderDashboard();
}, { passive: false });
$("chartScrollTrack").addEventListener("pointerdown", (event) => {
  if (Number($("yZoom").value) === 1) return;
  const track = $("chartScrollTrack");
  const updatePan = (pointerEvent) => {
    const rect = track.getBoundingClientRect();
    $("yPan").value = String(Math.max(0, Math.min(100, ((pointerEvent.clientY - rect.top) / rect.height) * 100)));
    renderDashboard();
  };
  updatePan(event);
  const stop = () => window.removeEventListener("pointermove", updatePan);
  window.addEventListener("pointermove", updatePan);
  window.addEventListener("pointerup", stop, { once: true });
});
updateCurrentDateTime();
window.setInterval(updateCurrentDateTime, 30_000);
state.runtime.ensureReady().catch(showError).finally(() => setLoading(false));
