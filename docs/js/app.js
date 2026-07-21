const state = { masterFile: null, sourceFile: null, pyodide: null, pythonLoaded: false, pythonReadyPromise: null, report: null, downloadUrl: null, operation: null };

const $ = (id) => document.getElementById(id);
const masterInput = $("masterInput");
const sourceInput = $("sourceInput");
const analyseButton = $("analyseButton");
const generateButton = $("generateButton");
const actionDescription = $("actionDescription");
const periodInput = $("periodInput");
const monthGrid = $("monthGrid");
const calendarYear = $("calendarYear");
const monthNames = ["Janvier", "Février", "Mars", "Avril", "Mai", "Juin", "Juillet", "Août", "Septembre", "Octobre", "Novembre", "Décembre"];
let displayedYear = new Date().getFullYear();

function show(element, visible = true) { element.classList.toggle("hidden", !visible); }
function setLoading(visible, title = "Préparation…", text = "Chargement du moteur de traitement.", progress = 0) {
  $("loadingTitle").textContent = title;
  $("loadingText").textContent = text;
  $("loadingPercent").textContent = `${progress} %`;
  $("loadingProgress").style.width = `${progress}%`;
  $("loadingProgress").parentElement.setAttribute("aria-valuenow", String(progress));
  show($("loadingPanel"), visible);
}
function showError(error) {
  const message = error?.message || String(error);
  const panel = $("errorPanel");
  panel.className = "mt-5 rounded-lg border border-red-200 bg-red-50 p-4 text-sm text-red-700";
  panel.textContent = `Impossible de traiter les fichiers : ${message}`;
  show(panel);
}
function clearError() { show($("errorPanel"), false); }
function updateStartButton() {
  const hasPeriod = Boolean(periodInput.value);
  const ready = hasPeriod && state.masterFile && state.sourceFile;
  analyseButton.disabled = !ready;
  actionDescription.textContent = !hasPeriod ? "Sélectionnez un mois." : ready ? "Prêt à analyser." : "Ajoutez les deux fichiers.";
}

function resetReport() {
  state.report = null;
  if (state.downloadUrl) URL.revokeObjectURL(state.downloadUrl);
  state.downloadUrl = null;
  $("reviewPanel").innerHTML = "";
  show($("results"), false);
  show($("downloadPanel"), false);
}

function renderMonthPicker() {
  calendarYear.textContent = displayedYear;
  const selected = periodInput.value;
  monthGrid.innerHTML = monthNames.map((name, index) => {
    const value = `${displayedYear}-${String(index + 1).padStart(2, "0")}`;
    const style = value === selected
      ? "border-brand-600 bg-brand-600 text-white shadow-sm"
      : "border-slate-200 bg-white text-slate-600 hover:border-brand-300 hover:bg-brand-50";
    return `<button class="rounded-md border px-2 py-2 text-xs font-semibold transition focus:outline-none focus:ring-2 focus:ring-brand-500 ${style}" type="button" data-period="${value}" aria-pressed="${value === selected}">${name}</button>`;
  }).join("");
}

function choosePeriod(value) {
  periodInput.value = value;
  clearError();
  resetReport();
  renderMonthPicker();
  updateStartButton();
}
function isXlsx(file) { return file && file.name.toLowerCase().endsWith(".xlsx"); }

function attachUpload(kind) {
  const input = kind === "master" ? masterInput : sourceInput;
  const dropzone = $(kind === "master" ? "masterDropzone" : "sourceDropzone");
  const fileName = $(kind === "master" ? "masterFileName" : "sourceFileName");
  const card = $(kind === "master" ? "masterCard" : "sourceCard");
  const clearButton = $(kind === "master" ? "masterClearButton" : "sourceClearButton");
  const accept = (file) => {
    clearError();
    if (!isXlsx(file)) { showError(new Error("Veuillez sélectionner un fichier au format .xlsx.")); return; }
    state[`${kind}File`] = file;
    fileName.textContent = `✓ ${file.name}`;
    card.classList.add("border-emerald-400", "ring-1", "ring-emerald-100");
    fileName.classList.add("font-medium", "text-emerald-700");
    show(clearButton);
    resetReport();
    updateStartButton();
  };
  const clear = () => {
    state[`${kind}File`] = null;
    input.value = "";
    fileName.textContent = "Aucun fichier sélectionné";
    card.classList.remove("border-emerald-400", "ring-1", "ring-emerald-100");
    fileName.classList.remove("font-medium", "text-emerald-700");
    show(clearButton, false);
    clearError();
    resetReport();
    updateStartButton();
  };
  input.addEventListener("change", () => accept(input.files[0]));
  ["dragenter", "dragover"].forEach((eventName) => dropzone.addEventListener(eventName, (event) => { event.preventDefault(); dropzone.classList.add("border-brand-500", "bg-brand-50"); }));
  ["dragleave", "drop"].forEach((eventName) => dropzone.addEventListener(eventName, (event) => { event.preventDefault(); dropzone.classList.remove("border-brand-500", "bg-brand-50"); }));
  dropzone.addEventListener("drop", (event) => accept(event.dataTransfer.files[0]));
  clearButton.addEventListener("click", clear);
}

async function ensurePython() {
  if (state.pythonLoaded) return;
  if (state.pythonReadyPromise) return state.pythonReadyPromise;
  state.pythonReadyPromise = (async () => {
    if (!window.loadPyodide) throw new Error("Pyodide n’a pas pu être chargé. Vérifiez votre connexion internet, puis réessayez.");
    setLoading(true, "Préparation du site", "Chargement de Pyodide.", 10);
    state.pyodide = await window.loadPyodide({ indexURL: "https://cdn.jsdelivr.net/pyodide/v0.27.7/full/" });
    setLoading(true, "Préparation du site", "Initialisation de Python.", 40);
    await state.pyodide.loadPackage("micropip");
    setLoading(true, "Préparation du site", "Chargement du module Excel.", 60);
    await state.pyodide.runPythonAsync("import micropip\nawait micropip.install('openpyxl')");
    setLoading(true, "Préparation du site", "Chargement des règles de traitement.", 85);
    const pythonCode = await (await fetch("python/processor.py")).text();
    await state.pyodide.runPythonAsync(pythonCode);
    state.pythonLoaded = true;
    setLoading(true, "Préparation terminée", "Le traitement est prêt.", 100);
  })();
  try {
    await state.pythonReadyPromise;
  } catch (error) {
    state.pyodide = null;
    state.pythonReadyPromise = null;
    throw error;
  }
}

async function writeFilesToPython() {
  state.pyodide.FS.writeFile("/tmp/master.xlsx", new Uint8Array(await state.masterFile.arrayBuffer()));
  state.pyodide.FS.writeFile("/tmp/source.xlsx", new Uint8Array(await state.sourceFile.arrayBuffer()));
}

async function callPython(payload) {
  state.pyodide.globals.set("REQUEST_JSON", JSON.stringify(payload));
  const response = await state.pyodide.runPythonAsync("process_request(REQUEST_JSON)");
  return JSON.parse(response);
}

function selectedPeriod() {
  const [year, month] = periodInput.value.split("-").map(Number);
  return { year, month };
}

function stat(number, label) { return `<article class="rounded-xl border border-slate-200 bg-white p-5 shadow-sm"><strong class="block font-serif text-4xl tracking-tight text-brand-700">${number}</strong><span class="mt-1 block text-sm leading-5 text-slate-500">${label}</span></article>`; }
function number(value) { return value === null || value === undefined ? "—" : new Intl.NumberFormat("fr-FR", { maximumFractionDigits: 2 }).format(value); }

function renderIssues(issues) {
  const panel = $("reviewPanel");
  if (!issues.length) { panel.innerHTML = ""; return; }
  const items = issues.map((issue) => {
    const title = `${issue.city}${issue.zone ? ` · ${issue.zone}` : ""}`;
    if (issue.type === "choice") {
      const options = issue.candidates.map((candidate) => `<option value="${candidate.sourceRow}">${candidate.city} · ${candidate.zone || "Commune non irisée"} — ${number(candidate.households)} ménages</option>`).join("");
      return `<article class="border-t border-amber-100 p-5" data-master-row="${issue.masterRow}" data-type="choice"><div class="mb-4 flex items-start justify-between gap-4"><div><h3 class="font-semibold">${title}</h3><p class="mt-1 text-sm text-slate-600">${issue.reason}</p></div><span class="rounded-full bg-amber-100 px-2.5 py-1 text-[11px] font-bold uppercase tracking-wide text-amber-800">Choix requis</span></div><select class="w-full rounded-lg border border-slate-300 bg-white px-3 py-2.5 text-sm focus:border-brand-500 focus:outline-none focus:ring-2 focus:ring-brand-100" aria-label="Correspondance pour ${title}"><option value="">Sélectionnez une ligne…</option>${options}</select></article>`;
    }
    return `<article class="border-t border-amber-100 p-5" data-master-row="${issue.masterRow}" data-type="manual"><div class="mb-4 flex items-start justify-between gap-4"><div><h3 class="font-semibold">${title}</h3><p class="mt-1 text-sm text-slate-600">${issue.reason}</p></div><span class="rounded-full bg-amber-100 px-2.5 py-1 text-[11px] font-bold uppercase tracking-wide text-amber-800">Saisie requise</span></div><div class="grid gap-3 sm:grid-cols-3"><label class="grid gap-1 text-xs font-medium text-slate-600">Ménages<input class="rounded-lg border border-slate-300 px-3 py-2 text-sm focus:border-brand-500 focus:outline-none focus:ring-2 focus:ring-brand-100" required name="households" inputmode="decimal" placeholder="ex. 945" /></label><label class="grid gap-1 text-xs font-medium text-slate-600">Porteurs<input class="rounded-lg border border-slate-300 px-3 py-2 text-sm focus:border-brand-500 focus:outline-none focus:ring-2 focus:ring-brand-100" required name="clients" inputmode="decimal" placeholder="ex. 51" /></label><label class="grid gap-1 text-xs font-medium text-slate-600">CA porteurs<input class="rounded-lg border border-slate-300 px-3 py-2 text-sm focus:border-brand-500 focus:outline-none focus:ring-2 focus:ring-brand-100" required name="revenue" inputmode="decimal" placeholder="ex. 12450,50" /></label><label class="grid gap-1 text-xs font-medium text-slate-600">Taux de pénétration<input class="rounded-lg border border-slate-300 px-3 py-2 text-sm focus:border-brand-500 focus:outline-none focus:ring-2 focus:ring-brand-100" required name="rate" inputmode="decimal" placeholder="ex. 0,071" /></label><label class="grid gap-1 text-xs font-medium text-slate-600 sm:col-span-2">Part du CA global (%)<input class="rounded-lg border border-slate-300 px-3 py-2 text-sm focus:border-brand-500 focus:outline-none focus:ring-2 focus:ring-brand-100" required name="share" inputmode="decimal" placeholder="ex. 0,22" /></label></div></article>`;
  }).join("");
  panel.innerHTML = `<section class="mt-6 overflow-hidden rounded-2xl border border-orange-200 bg-orange-50/50"><div class="p-5"><p class="text-xs font-bold uppercase tracking-[0.15em] text-orange-600">Contrôle requis</p><h2 class="mt-1 text-xl font-semibold tracking-tight">${issues.length} ligne${issues.length > 1 ? "s" : ""} à confirmer</h2></div>${items}</section>`;
  panel.querySelectorAll("select, input").forEach((field) => field.addEventListener("input", updateGenerateButton));
}

function renderExistingWarning(report) {
  $("reviewPanel").innerHTML = `<section class="relative mt-6 w-full rounded-lg border border-orange-200 bg-orange-50 p-5 pl-12 text-orange-900"><svg class="absolute left-4 top-4 h-5 w-5 text-orange-600" xmlns="http://www.w3.org/2000/svg" fill="none" viewBox="0 0 24 24" stroke="currentColor" stroke-width="1.8"><path stroke-linecap="round" stroke-linejoin="round" d="M12 9v3.75m-9.303 3.376c-.866 1.5.217 3.374 1.948 3.374h14.71c1.73 0 2.813-1.874 1.948-3.374L13.949 3.378c-.866-1.5-3.032-1.5-3.898 0L2.697 16.126zM12 15.75h.007v.008H12v-.008z" /></svg><h2 class="mb-1 font-semibold leading-none tracking-tight">Mois déjà intégré</h2><p class="text-sm opacity-80">${report.populatedRows} ligne${report.populatedRows > 1 ? "s" : ""} existante${report.populatedRows > 1 ? "s" : ""}.</p></section>`;
}

function buildResolutions() {
  const resolutions = [...state.report.resolutions];
  const unresolved = [];
  document.querySelectorAll(".review-item").forEach((item) => {
    const masterRow = Number(item.dataset.masterRow);
    if (item.dataset.type === "choice") {
      const sourceRow = Number(item.querySelector("select").value);
      if (!sourceRow) { unresolved.push(masterRow); return; }
      resolutions.push({ masterRow, type: "source", sourceRow });
      return;
    }
    const values = {};
    let complete = true;
    item.querySelectorAll("input").forEach((input) => {
      const parsed = Number(input.value.trim().replace(",", "."));
      if (!input.value.trim() || !Number.isFinite(parsed)) complete = false;
      values[input.name] = parsed;
    });
    if (!complete) { unresolved.push(masterRow); return; }
    resolutions.push({ masterRow, type: "manual", ...values });
  });
  return { resolutions, unresolved };
}

function updateGenerateButton() {
  if (!state.report) return;
  if (state.report.periodStatus === "existing") {
    generateButton.disabled = true;
    $("generateDescription").textContent = "La génération est bloquée : cette période existe déjà dans le fichier Mère.";
    return;
  }
  const { unresolved } = buildResolutions();
  generateButton.disabled = unresolved.length > 0;
  $("generateDescription").textContent = unresolved.length ? `${unresolved.length} ligne${unresolved.length > 1 ? "s à compléter" : " à compléter"}.` : "Prêt.";
}

analyseButton.addEventListener("click", async () => {
  clearError(); show($("downloadPanel"), false); analyseButton.disabled = true; state.operation = "analyse";
  try {
    await ensurePython();
    setLoading(true, "Analyse des fichiers", "Lecture des fichiers Excel.", 20);
    await writeFilesToPython();
    setLoading(true, "Analyse des fichiers", "Recherche des villes et des correspondances.", 60);
    state.report = await callPython({ action: "analyse", master_path: "/tmp/master.xlsx", source_path: "/tmp/source.xlsx", selected_year: selectedPeriod().year, selected_month: selectedPeriod().month });
    setLoading(true, "Analyse terminée", "Résultats prêts.", 100);
    $("periodTitle").textContent = state.report.periodLabel;
    const summary = state.report.summary;
    if (state.report.periodStatus === "existing") {
      $("stats").innerHTML = stat(summary.masterZones, "zones du fichier Mère") + stat(state.report.populatedRows, "lignes déjà intégrées") + stat(summary.sourceZones, "zones dans le nouvel export");
      renderExistingWarning(state.report);
    } else {
      $("stats").innerHTML = stat(summary.masterZones, "zones du fichier Mère") + stat(summary.automatic, "lignes reconnues automatiquement") + stat(summary.needsReview, "lignes à confirmer");
      renderIssues(state.report.issues);
    }
    show($("results"));
    updateGenerateButton();
  } catch (error) { showError(error); }
  finally { setLoading(false); state.operation = null; updateStartButton(); }
});

generateButton.addEventListener("click", async () => {
  const { resolutions, unresolved } = buildResolutions();
  if (unresolved.length) { updateGenerateButton(); return; }
  clearError(); generateButton.disabled = true; state.operation = "generate";
  try {
    setLoading(true, "Génération du fichier", "Mise à jour des données et des formules.", 30);
    const result = await callPython({ action: "generate", master_path: "/tmp/master.xlsx", source_path: "/tmp/source.xlsx", resolution_data: resolutions, selected_year: selectedPeriod().year, selected_month: selectedPeriod().month });
    setLoading(true, "Génération du fichier", "Préparation du téléchargement.", 85);
    if (state.downloadUrl) URL.revokeObjectURL(state.downloadUrl);
    const bytes = state.pyodide.FS.readFile(result.outputPath);
    state.downloadUrl = URL.createObjectURL(new Blob([bytes], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" }));
    const link = $("downloadLink"); link.href = state.downloadUrl; link.download = result.fileName;
    $("downloadDescription").textContent = `${result.written} lignes ont été mises à jour pour ${result.periodLabel}.`;
    show($("downloadPanel"));
    setLoading(true, "Génération terminée", "Le fichier est prêt à télécharger.", 100);
  } catch (error) { showError(error); updateGenerateButton(); }
  finally { setLoading(false); state.operation = null; }
});

attachUpload("master");
attachUpload("source");
$("calendarPrevious").addEventListener("click", () => { displayedYear -= 1; renderMonthPicker(); });
$("calendarNext").addEventListener("click", () => { displayedYear += 1; renderMonthPicker(); });
monthGrid.addEventListener("click", (event) => {
  const button = event.target.closest("button[data-period]");
  if (button) choosePeriod(button.dataset.period);
});
renderMonthPicker();
ensurePython()
  .catch(showError)
  .finally(() => {
    if (!state.operation) setLoading(false);
    updateStartButton();
  });
