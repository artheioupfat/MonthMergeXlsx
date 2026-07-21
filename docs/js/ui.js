export const $ = (id) => document.getElementById(id);

export function show(element, visible = true) {
  element.classList.toggle("hidden", !visible);
}

export function setLoading(visible, title = "Préparation…", text = "Chargement du moteur de traitement.", progress = 0) {
  $("loadingTitle").textContent = title;
  $("loadingText").textContent = text;
  $("loadingPercent").textContent = `${progress} %`;
  $("loadingProgress").style.width = `${progress}%`;
  $("loadingProgress").parentElement.setAttribute("aria-valuenow", String(progress));
  show($("loadingPanel"), visible);
}

export function showError(error) {
  const panel = $("errorPanel");
  panel.className = "border-l-4 border-red-600 bg-red-50 px-4 py-3 text-sm text-red-800";
  panel.textContent = `Impossible de traiter les fichiers : ${error?.message || String(error)}`;
  show(panel);
}

export function clearError() {
  show($("errorPanel"), false);
}

export function stat(number, label) {
  return `<article class="bg-white p-3"><strong class="block text-3xl font-bold tracking-tight text-brand-700">${number}</strong><span class="mt-1 block text-xs leading-4 text-slate-500">${label}</span></article>`;
}

export function formatNumber(value) {
  return value === null || value === undefined ? "—" : new Intl.NumberFormat("fr-FR", { maximumFractionDigits: 2 }).format(value);
}

export function renderIssues(issues, onChange) {
  const panel = $("reviewPanel");
  if (!issues.length) {
    panel.innerHTML = "";
    return;
  }
  const items = issues.map((issue) => {
    const title = `${issue.city}${issue.zone ? ` · ${issue.zone}` : ""}`;
    if (issue.type === "choice") {
      const options = issue.candidates.map((candidate) => `<option value="${candidate.sourceRow}">${candidate.city} · ${candidate.zone || "Commune non irisée"} — ${formatNumber(candidate.households)} ménages</option>`).join("");
      return `<article class="border-t border-orange-200 p-4 review-item" data-master-row="${issue.masterRow}" data-type="choice"><div class="mb-3 flex items-start justify-between gap-4"><div><h3 class="font-semibold">${title}</h3><p class="mt-1 text-sm text-slate-600">${issue.reason}</p></div><span class="border border-orange-300 bg-orange-100 px-2 py-1 text-[11px] font-bold uppercase tracking-wide text-orange-800">Choix requis</span></div><select class="w-full border border-slate-300 bg-white px-3 py-2.5 text-sm focus:border-brand-500 focus:outline-none focus:ring-2 focus:ring-brand-100" aria-label="Correspondance pour ${title}"><option value="">Sélectionnez une ligne…</option>${options}</select></article>`;
    }
    return `<article class="border-t border-orange-200 p-4 review-item" data-master-row="${issue.masterRow}" data-type="manual"><div class="mb-3 flex items-start justify-between gap-4"><div><h3 class="font-semibold">${title}</h3><p class="mt-1 text-sm text-slate-600">${issue.reason}</p></div><span class="border border-orange-300 bg-orange-100 px-2 py-1 text-[11px] font-bold uppercase tracking-wide text-orange-800">Saisie requise</span></div><div class="grid gap-3 sm:grid-cols-3"><label class="grid gap-1 text-xs font-medium text-slate-600">Ménages<input class="border border-slate-300 px-3 py-2 text-sm focus:border-brand-500 focus:outline-none focus:ring-2 focus:ring-brand-100" required name="households" inputmode="decimal" placeholder="ex. 945" /></label><label class="grid gap-1 text-xs font-medium text-slate-600">Porteurs<input class="border border-slate-300 px-3 py-2 text-sm focus:border-brand-500 focus:outline-none focus:ring-2 focus:ring-brand-100" required name="clients" inputmode="decimal" placeholder="ex. 51" /></label><label class="grid gap-1 text-xs font-medium text-slate-600">CA porteurs<input class="border border-slate-300 px-3 py-2 text-sm focus:border-brand-500 focus:outline-none focus:ring-2 focus:ring-brand-100" required name="revenue" inputmode="decimal" placeholder="ex. 12450,50" /></label><label class="grid gap-1 text-xs font-medium text-slate-600">Taux de pénétration<input class="border border-slate-300 px-3 py-2 text-sm focus:border-brand-500 focus:outline-none focus:ring-2 focus:ring-brand-100" required name="rate" inputmode="decimal" placeholder="ex. 2,5" /></label><label class="grid gap-1 text-xs font-medium text-slate-600 sm:col-span-2">Part du CA global (%)<input class="border border-slate-300 px-3 py-2 text-sm focus:border-brand-500 focus:outline-none focus:ring-2 focus:ring-brand-100" required name="share" inputmode="decimal" placeholder="ex. 0,22" /></label></div></article>`;
  }).join("");
  panel.innerHTML = `<section class="mt-4 border border-orange-200 bg-orange-50/50"><div class="border-l-4 border-orange-500 p-4"><p class="text-xs font-bold uppercase tracking-[0.15em] text-orange-600">Contrôle requis</p><h2 class="mt-1 text-lg font-semibold tracking-tight">${issues.length} ligne${issues.length > 1 ? "s" : ""} à confirmer</h2></div>${items}</section>`;
  panel.querySelectorAll("select, input").forEach((field) => field.addEventListener("input", onChange));
}

export function renderExistingWarning(report) {
  $("reviewPanel").innerHTML = `<section class="relative mt-4 w-full border-l-4 border-orange-500 bg-orange-50 px-5 py-4 text-orange-900"><h2 class="mb-1 font-semibold leading-none tracking-tight">Mois déjà intégré</h2><p class="text-sm opacity-80">${report.populatedRows} ligne${report.populatedRows > 1 ? "s" : ""} existante${report.populatedRows > 1 ? "s" : ""}.</p></section>`;
}

export function buildResolutions(report) {
  const resolutions = [...report.resolutions];
  const unresolved = [];
  document.querySelectorAll(".review-item").forEach((item) => {
    const masterRow = Number(item.dataset.masterRow);
    if (item.dataset.type === "choice") {
      const sourceRow = Number(item.querySelector("select").value);
      if (!sourceRow) unresolved.push(masterRow);
      else resolutions.push({ masterRow, type: "source", sourceRow });
      return;
    }
    const values = {};
    let complete = true;
    item.querySelectorAll("input").forEach((input) => {
      const parsed = Number(input.value.trim().replace(",", "."));
      if (!input.value.trim() || !Number.isFinite(parsed)) complete = false;
      values[input.name] = parsed;
    });
    if (!complete) unresolved.push(masterRow);
    else resolutions.push({ masterRow, type: "manual", ...values });
  });
  return { resolutions, unresolved };
}
