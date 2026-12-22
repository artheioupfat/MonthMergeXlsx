import { setLoading } from "./ui.js";

const PYODIDE_INDEX = "https://cdn.jsdelivr.net/pyodide/v0.27.7/full/";
const PYTHON_MODULES = ["workbook_schema.py", "processor.py", "dashboard.py"];

async function fetchText(path) {
  const response = await fetch(path);
  if (!response.ok) throw new Error(`Ressource introuvable : ${path}`);
  return response.text();
}

export function createPythonRuntime() {
  let pyodide = null;
  let readyPromise = null;

  async function ensureReady() {
    if (readyPromise) return readyPromise;
    readyPromise = (async () => {
      if (!window.loadPyodide) throw new Error("Pyodide n’a pas pu être chargé. Vérifiez votre connexion internet, puis réessayez.");
      setLoading(true, "Préparation du site", "Chargement de Pyodide.", 10);
      pyodide = await window.loadPyodide({ indexURL: PYODIDE_INDEX });
      setLoading(true, "Préparation du site", "Initialisation de Python.", 40);
      await pyodide.loadPackage("micropip");
      setLoading(true, "Préparation du site", "Chargement du module Excel.", 60);
      await pyodide.runPythonAsync("import micropip\nawait micropip.install('openpyxl')");
      setLoading(true, "Préparation du site", "Chargement des règles de traitement.", 85);
      const [schemaCode, processorCode, dashboardCode] = await Promise.all(PYTHON_MODULES.map((file) => fetchText(`python/${file}`)));
      pyodide.FS.writeFile("/tmp/workbook_schema.py", schemaCode);
      await pyodide.runPythonAsync("import sys\nsys.path.insert(0, '/tmp')");
      await pyodide.runPythonAsync(processorCode);
      await pyodide.runPythonAsync(dashboardCode);
      setLoading(true, "Préparation terminée", "Le traitement est prêt.", 100);
    })();
    try {
      await readyPromise;
    } catch (error) {
      pyodide = null;
      readyPromise = null;
      throw error;
    }
  }

  async function writeFiles(masterFile, sourceFile) {
    pyodide.FS.writeFile("/tmp/master.xlsx", new Uint8Array(await masterFile.arrayBuffer()));
    pyodide.FS.writeFile("/tmp/source.xlsx", new Uint8Array(await sourceFile.arrayBuffer()));
  }

  async function writeMasterFile(masterFile) {
    pyodide.FS.writeFile("/tmp/master.xlsx", new Uint8Array(await masterFile.arrayBuffer()));
  }

  async function call(payload) {
    pyodide.globals.set("REQUEST_JSON", JSON.stringify(payload));
    return JSON.parse(await pyodide.runPythonAsync("process_request(REQUEST_JSON)"));
  }

  async function dashboard(payload) {
    pyodide.globals.set("DASHBOARD_REQUEST_JSON", JSON.stringify(payload));
    return JSON.parse(await pyodide.runPythonAsync("dashboard_request(DASHBOARD_REQUEST_JSON)"));
  }

  function readOutput(path) {
    return pyodide.FS.readFile(path);
  }

  return { ensureReady, writeFiles, writeMasterFile, call, dashboard, readOutput };
}
