import { $, buildResolutions, clearError, renderExistingWarning, renderIssues, setLoading, show, showError, stat } from "./ui.js";
import { createPythonRuntime } from "./python-runtime.js";

const state = {
  masterFile: null,
  sourceFile: null,
  report: null,
  downloadUrl: null,
  operation: null,
  runtime: createPythonRuntime(),
};

const monthNames = ["Janvier", "Février", "Mars", "Avril", "Mai", "Juin", "Juillet", "Août", "Septembre", "Octobre", "Novembre", "Décembre"];
let displayedYear = new Date().getFullYear();

function updateCurrentDateTime() {
  $("currentDateTime").textContent = new Intl.DateTimeFormat("fr-FR", {
    dateStyle: "medium", timeStyle: "short",
  }).format(new Date());
}

function selectedPeriod() {
  const [year, month] = $("periodInput").value.split("-").map(Number);
  return { selected_year: year, selected_month: month };
}

function updateStartButton() {
  const ready = Boolean($("periodInput").value && state.masterFile && state.sourceFile);
  $("analyseButton").disabled = !ready;
  $("actionDescription").textContent = !$("periodInput").value ? "Sélectionnez un mois." : ready ? "Prêt à analyser." : "Ajoutez les deux fichiers.";
}

function resetReport() {
  state.report = null;
  if (state.downloadUrl) URL.revokeObjectURL(state.downloadUrl);
  state.downloadUrl = null;
  $("reviewPanel").innerHTML = "";
  show($("results"), false);
  show($("downloadPanel"), false);
  show($("analysisPlaceholder"));
}

function renderMonthPicker() {
  $("calendarYear").textContent = displayedYear;
  const selected = $("periodInput").value;
  $("monthGrid").innerHTML = monthNames.map((name, index) => {
    const value = `${displayedYear}-${String(index + 1).padStart(2, "0")}`;
    const style = value === selected ? "bg-brand-600 text-white" : "bg-white text-slate-600 hover:bg-brand-50 hover:text-brand-700";
    return `<button class="px-2 py-2 text-xs font-semibold transition focus:outline-none focus:ring-2 focus:ring-inset focus:ring-brand-500 ${style}" type="button" data-period="${value}" aria-pressed="${value === selected}">${name}</button>`;
  }).join("");
}

function choosePeriod(value) {
  $("periodInput").value = value;
  clearError();
  resetReport();
  renderMonthPicker();
  updateStartButton();
}

function attachUpload(kind) {
  const input = $(kind === "master" ? "masterInput" : "sourceInput");
  const dropzone = $(kind === "master" ? "masterDropzone" : "sourceDropzone");
  const selectedFile = $(kind === "master" ? "masterSelectedFile" : "sourceSelectedFile");
  const fileName = $(kind === "master" ? "masterFileName" : "sourceFileName");
  const card = $(kind === "master" ? "masterCard" : "sourceCard");
  const clearButton = $(kind === "master" ? "masterClearButton" : "sourceClearButton");
  const accept = (file) => {
    clearError();
    if (!file?.name?.toLowerCase().endsWith(".xlsx")) {
      showError(new Error("Veuillez sélectionner un fichier au format .xlsx."));
      return;
    }
    state[`${kind}File`] = file;
    fileName.textContent = file.name;
    card.classList.add("border-emerald-400", "ring-1", "ring-emerald-100");
    show(dropzone, false);
    show(selectedFile);
    resetReport();
    updateStartButton();
  };
  const clear = () => {
    state[`${kind}File`] = null;
    input.value = "";
    fileName.textContent = "";
    card.classList.remove("border-emerald-400", "ring-1", "ring-emerald-100");
    show(selectedFile, false);
    show(dropzone);
    clearError();
    resetReport();
    updateStartButton();
  };
  input.addEventListener("change", () => accept(input.files[0]));
  ["dragenter", "dragover"].forEach((eventName) => dropzone.addEventListener(eventName, (event) => {
    event.preventDefault();
    dropzone.classList.add("border-brand-500", "bg-brand-50");
  }));
  ["dragleave", "drop"].forEach((eventName) => dropzone.addEventListener(eventName, (event) => {
    event.preventDefault();
    dropzone.classList.remove("border-brand-500", "bg-brand-50");
  }));
  dropzone.addEventListener("drop", (event) => accept(event.dataTransfer.files[0]));
  clearButton.addEventListener("click", clear);
}

function updateGenerateButton() {
  if (!state.report) return;
  if (state.report.periodStatus === "existing") {
    $("generateButton").disabled = true;
    $("generateDescription").textContent = "La génération est bloquée : cette période existe déjà dans le fichier Mère.";
    return;
  }
  const { unresolved } = buildResolutions(state.report);
  $("generateButton").disabled = unresolved.length > 0;
  $("generateDescription").textContent = unresolved.length ? `${unresolved.length} ligne${unresolved.length > 1 ? "s à compléter" : " à compléter"}.` : "Prêt.";
}

async function analyseFiles() {
  clearError();
  $("analyseButton").disabled = true;
  state.operation = "analyse";
  try {
    await state.runtime.ensureReady();
    setLoading(true, "Analyse des fichiers", "Lecture des fichiers Excel.", 20);
    await state.runtime.writeFiles(state.masterFile, state.sourceFile);
    setLoading(true, "Analyse des fichiers", "Recherche des villes et des correspondances.", 60);
    state.report = await state.runtime.call({ action: "analyse", master_path: "/tmp/master.xlsx", source_path: "/tmp/source.xlsx", ...selectedPeriod() });
    $("periodTitle").textContent = state.report.periodLabel;
    const summary = state.report.summary;
    if (state.report.periodStatus === "existing") {
      $("stats").innerHTML = stat(summary.masterZones, "zones du fichier Mère") + stat(state.report.populatedRows, "lignes déjà intégrées") + stat(summary.sourceZones, "zones dans le nouvel export");
      renderExistingWarning(state.report);
    } else {
      $("stats").innerHTML = stat(summary.masterZones, "zones du fichier Mère") + stat(summary.automatic, "lignes reconnues automatiquement") + stat(summary.needsReview, "lignes à confirmer");
      renderIssues(state.report.issues, updateGenerateButton);
    }
    setLoading(true, "Analyse terminée", "Résultats prêts.", 100);
    show($("analysisPlaceholder"), false);
    show($("results"));
    updateGenerateButton();
  } catch (error) {
    showError(error);
  } finally {
    setLoading(false);
    state.operation = null;
    updateStartButton();
  }
}

async function generateFile() {
  const { resolutions, unresolved } = buildResolutions(state.report);
  if (unresolved.length) return updateGenerateButton();
  clearError();
  $("generateButton").disabled = true;
  state.operation = "generate";
  try {
    setLoading(true, "Génération du fichier", "Mise à jour des données et des formules.", 30);
    const result = await state.runtime.call({ action: "generate", master_path: "/tmp/master.xlsx", source_path: "/tmp/source.xlsx", resolution_data: resolutions, ...selectedPeriod() });
    setLoading(true, "Génération du fichier", "Préparation du téléchargement.", 85);
    if (state.downloadUrl) URL.revokeObjectURL(state.downloadUrl);
    state.downloadUrl = URL.createObjectURL(new Blob([state.runtime.readOutput(result.outputPath)], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" }));
    $("downloadLink").href = state.downloadUrl;
    $("downloadLink").download = result.fileName;
    $("downloadDescription").textContent = `${result.written} lignes ont été mises à jour pour ${result.periodLabel}.`;
    show($("downloadPanel"));
    setLoading(true, "Génération terminée", "Le fichier est prêt à télécharger.", 100);
  } catch (error) {
    showError(error);
    updateGenerateButton();
  } finally {
    setLoading(false);
    state.operation = null;
  }
}

attachUpload("master");
attachUpload("source");
$("analyseButton").addEventListener("click", analyseFiles);
$("generateButton").addEventListener("click", generateFile);
$("calendarPrevious").addEventListener("click", () => { displayedYear -= 1; renderMonthPicker(); });
$("calendarNext").addEventListener("click", () => { displayedYear += 1; renderMonthPicker(); });
$("monthGrid").addEventListener("click", (event) => {
  const button = event.target.closest("button[data-period]");
  if (button) choosePeriod(button.dataset.period);
});
renderMonthPicker();
updateCurrentDateTime();
window.setInterval(updateCurrentDateTime, 30_000);
state.runtime.ensureReady().catch(showError).finally(() => {
  if (!state.operation) setLoading(false);
  updateStartButton();
});
