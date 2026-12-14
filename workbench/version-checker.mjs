(() => {

const sampleScope = "https://demo.sharepoint.example/sites/sandbox/test-documents";
const sampleWorkbook = "Customer document versions.xlsx";
const samples = { scope: sampleScope, checked: "2026-12-12T10:00:00Z", truncated: false, files: [
  ["drawing", "System drawing.pdf", 4],
  ["interface", "Interface specification.docx", 7, true],
  ["notes", "Verification matrix.xlsx", 2],
  ["kickoff", "Review kickoff.pptx", 3],
  ["wiring", "Wiring diagram.tiff", 5, true],
  ["service", "Service policy.pdf", 2],
  ["logistics", "Logistics schedule.xlsx", 3, true],
  ["software", "Software constraints.docx", 4],
  ["packaging", "Packaging instructions.pptx", 2],
  ["label", "Product label scan.tiff", 3]
].map(([key, fileName, revision, changed]) => ({
  key, fileName, modified: changed ? "2026-12-11T12:15:00Z" : "2026-12-10T09:00:00Z",
  version: `"${key},${revision}"`
})) };
const sampleBaseline = { scope: sampleScope, checked: "2026-12-11T10:00:00Z", files: [
  ...samples.files.map(file => file.modified === "2026-12-11T12:15:00Z" ? {
    ...file, modified: "2026-12-10T09:00:00Z",
    version: file.version.replace(/(\d+)"$/, (_, revision) => `${Number(revision) - 1}"`)
  } : file)
] };

function compareVersions(current, baseline) {
  const prior = new Map((baseline?.files ?? []).filter(file => file.key).map(file => [file.key, file]));
  const sameScope = baseline?.scope === current.scope;
  const seen = new Set();
  const result = current.files.map(file => {
    if (file.key) seen.add(file.key);
    const saved = sameScope && file.key ? prior.get(file.key) : null;
    const row = { ...file, baselineVersion: saved?.version ?? "", baselineModified: saved?.modified ?? "", status: "Needs verification", reason: "" };
    if (!baseline) row.reason = "No baseline snapshot loaded.";
    else if (!sameScope) row.reason = "Baseline belongs to a different source folder.";
    else if (!saved) {
      if (file.key && !baseline.truncated) {
        row.status = "Added";
        row.reason = "Document ID is new to this baseline.";
      } else row.reason = "No matching document ID in the baseline.";
    }
    else {
      const currentTime = Date.parse(file.modified);
      const oldTime = Date.parse(saved.modified);
      if (file.version && saved.version && file.version === saved.version &&
          (!Number.isFinite(currentTime) || !Number.isFinite(oldTime) || currentTime === oldTime)) {
        row.status = "Unchanged";
        row.reason = "ETag matches the saved baseline.";
      } else if (file.version && saved.version && file.version !== saved.version) {
        row.status = "Changed";
        row.reason = currentTime > oldTime ? "ETag changed and modified time is later." : "ETag changed since the baseline.";
      } else if ((!file.version || !saved.version) && Number.isFinite(currentTime) && Number.isFinite(oldTime) && currentTime !== oldTime) {
        row.status = "Changed";
        row.reason = "Modified time differs. ETag comparison is unavailable.";
      } else row.reason = "Available metadata cannot establish the version order.";
    }
    return row;
  });
  if (sameScope) {
    for (const [key, file] of prior) {
      if (!seen.has(key)) result.push({
        ...file, modified: "", version: "", baselineModified: file.modified, baselineVersion: file.version, status: "Needs verification",
        reason: "Baseline file was not returned by the current listing."
      });
    }
  }
  return result;
}

function node(tag, value = "") {
  const el = document.createElement(tag);
  el.textContent = value;
  return el;
}

function createTable(headers, rows, label, statusIndex = -1) {
  const table = node("table");
  table.setAttribute("aria-label", label);
  for (const label of headers) {
    const cell = node("th", label);
    cell.scope = "col";
    (table.tHead?.rows[0] ?? table.createTHead().insertRow()).append(cell);
  }
  const body = table.createTBody();
  for (const values of rows) {
    const tr = body.insertRow();
    const state = values[statusIndex];
    if (["Unchanged", "Changed", "Added", "Needs verification"].includes(state)) {
      tr.className = "version-row " + state.toLowerCase().replaceAll(" ", "-");
    }
    for (const [index, value] of values.entries()) {
      const cell = tr.insertCell();
      cell.textContent = value || "—";
      if (index === statusIndex) cell.className = "version-status";
    }
  }
  return table;
}

function download(name, type, content) {
  const url = URL.createObjectURL(new Blob([content], { type }));
  const link = node("a");
  link.href = url;
  link.download = name;
  link.click();
  setTimeout(() => URL.revokeObjectURL(url), 30000);
}

const reportHeaders = ["File name", "Previous checked (UTC)", "Previous modified (UTC)", "Previous ETag",
  "Current checked (UTC)", "Current modified (UTC)", "Current ETag", "Status", "Reason"];
const reportValues = (row, current, baseline) => [row.fileName, baseline?.scope === current.scope ? baseline.checked : "", row.baselineModified,
  row.baselineVersion, current.checked, row.modified, row.version, row.status, row.reason];
const summary = rows => ["Unchanged", "Changed", "Added", "Needs verification"]
  .map(status => status + ": " + rows.filter(row => row.status === status).length).join(" · ");

function readSnapshot(raw) {
  const value = JSON.parse(raw);
  if (!value || typeof value.scope !== "string" || !value.scope || !Array.isArray(value.files) || value.files.length > 1000 ||
      value.files.some(file => !file || ["key", "fileName", "modified", "version"].some(field => typeof file[field] !== "string")) ||
      new Set(value.files.filter(file => file.key).map(file => file.key)).size !== value.files.filter(file => file.key).length) {
    throw new Error("Invalid snapshot. Use a JSON snapshot exported by the version checker.");
  }
  return { ...value, checked: typeof value.checked === "string" ? value.checked : "" };
}

const storageKey = "requirement-assistant-test-version-scans-v1";
function readHistory() {
  try {
    const entries = JSON.parse(localStorage.getItem(storageKey) ?? "[]");
    return Array.isArray(entries) ? entries.map(entry => readSnapshot(JSON.stringify(entry))) : [];
  } catch { return []; }
}

function initializeVersionChecker() {
  const byId = id => document.getElementById(id);
  byId("version-live").hidden = false;
  const scene = byId("version-scene");
  const demoLink = byId("version-example-link");
  const buttons = [...document.querySelectorAll("[data-version-stage]")];
  const play = byId("version-play");
  const report = byId("version-results");
  const status = byId("version-status");
  const exportButton = byId("version-export");
  const saveButton = byId("version-save");
  const changedOnly = byId("version-changed");
  const historyView = byId("version-history");
  const historyLabel = byId("version-history-label");
  const comparison = compareVersions(samples, sampleBaseline);
  const history = readHistory();
  let sampleHistory = [];
  let step = 0, timer, current = history.at(-1), baseline, storageUnavailable = false;
  if (current) baseline = history.slice(0, -1).findLast(scan => scan.scope === current.scope);

  function show(index) {
    step = index;
    buttons.forEach((button, i) => {
      if (i === index) button.setAttribute("aria-current", "step");
      else button.removeAttribute("aria-current");
    });
    const heading = buttons[index].lastChild.textContent.trim();
    const title = node("div");
    title.className = "version-frame-title";
    const scan = index <= 2 ? sampleBaseline : samples;
    title.append(node("strong", heading), node("small", index >= 1 && index <= 3 ? "Checked " + scan.checked.replace("T", " ").replace("Z", " UTC") : ""));
    byId("version-snapshot-label").textContent = ["Test folder", "Ten files listed", "Excel created · Simulated", "Same Excel reopened · Simulated", "Ten files compared by ID", "Excel updated · Simulated"][index];
    scene.replaceChildren(title);
    scene.append(node("p", [
      "Paste the example folder link to scan ten PDF, Excel, Word, PowerPoint, and TIFF files.",
      "Read the name and current metadata of each of the ten files.",
      `Automatically create ${sampleWorkbook} in SharePoint with the first dated scan.`,
      `Scan the folder again and reopen ${sampleWorkbook} from SharePoint to read the previous scan.`,
      "Match each file by its ID. Highlight changed rows in red and unchanged rows in green.",
      `Save the highlighted comparison and both dated scans back to ${sampleWorkbook} in the same folder.`
    ][index]));
    const preview = node("div");
    preview.className = "inventory-preview version-preview";
    if (index >= 1 && index <= 3) preview.append(createTable(["File name", "Modified (UTC)", "ETag"],
      scan.files.map(file => [file.fileName, file.modified, file.version]), heading));
    if (index >= 4) preview.append(createTable(reportHeaders, comparison.map(row => reportValues(row, samples, sampleBaseline)), heading, 7));
    if (index > 0) scene.append(preview);
    if (index === 1 || index === 3) scene.append(node("small", "ETag is SharePoint’s label for a file’s current state. The modified time helps determine which scan found a newer state."));
    if (index === 5) scene.append(node("p", summary(comparison)),
      node("p", "Load the sample comparison below to download the Excel workbook with both scans."));
  }

  function pasteDemoLink() {
    demoLink.value = sampleScope;
    if (!matchMedia("(prefers-reduced-motion: reduce)").matches) {
      demoLink.animate([{backgroundColor:"#dce7ff"}, {backgroundColor:"#f7f9fd"}], 650);
    }
  }

  function stop() {
    clearInterval(timer);
    timer = undefined;
    play.textContent = step === buttons.length - 1 ? "Replay comparison" : "Play comparison";
  }
  buttons.forEach((button, index) => button.addEventListener("click", () => {
    if (!demoLink.value || index === 0) pasteDemoLink();
    show(index); stop();
  }));
  play.addEventListener("click", () => {
    if (timer !== undefined) { stop(); return; }
    if (step === buttons.length - 1) { show(0); pasteDemoLink(); }
    else if (!demoLink.value) pasteDemoLink();
    play.textContent = "Pause comparison";
    timer = setInterval(() => {
      show(step + 1);
      if (step === buttons.length - 1) stop();
    }, 3500);
  });
  document.addEventListener("version-view-closed", stop);
  show(0);

  function update() {
    report.replaceChildren();
    const visibleHistory = current?.scope === sampleScope ? sampleHistory : history;
    historyLabel.textContent = "Scan history (" + visibleHistory.length + ")";
    historyView.replaceChildren(visibleHistory.length
      ? createTable(["Checked (UTC)", "Source folder", "File name", "Modified (UTC)", "ETag"],
        visibleHistory.flatMap(scan => scan.files.map(file => [scan.checked, scan.scope, file.fileName, file.modified, file.version])),
        "Dated file snapshots") : node("p", "No scans saved yet."));
    saveButton.disabled = !current || current.truncated;
    exportButton.disabled = !current;
    if (!current) return;
    const rows = compareVersions(current, baseline);
    const displayed = changedOnly.checked ? rows.filter(row => row.status === "Changed") : rows;
    report.append(createTable(reportHeaders, displayed.map(row => reportValues(row, current, baseline)), "Version comparison results", 7));
    status.textContent = (current.scope === sampleScope ? "Sample comparison · " : "") + summary(rows) +
      (current.truncated ? " · Listing incomplete. Open a smaller folder before saving a baseline." : "") +
      (storageUnavailable ? " · Browser storage is unavailable or full. Download the workbook to keep this scan." : "");
  }
  byId("version-sample").addEventListener("click", () => {
    sampleHistory = [sampleBaseline, samples];
    current = samples; baseline = sampleBaseline; update();
  });
  const sampleScan = byId("version-scan-sample");
  sampleScan.addEventListener("click", () => {
    if (sampleHistory.length !== 1) {
      sampleHistory = [sampleBaseline];
      current = sampleBaseline;
      baseline = null;
      update();
      status.textContent = "First sample scan saved. Scan again to compare the ten files.";
      sampleScan.textContent = "Scan sample folder again";
      return;
    }
    sampleHistory.push(samples);
    current = samples;
    baseline = sampleBaseline;
    update();
    sampleScan.textContent = "Restart sample scans";
  });
  changedOnly.addEventListener("change", update);
  globalThis.recordVersionScan = async ({ workbook, ...scan }, post) => {
    let remoteHistory;
    if (workbook) {
      remoteHistory = [];
      if (workbook.existing) {
        try {
          const archive = await JSZip.loadAsync(workbook.existing, { base64: true });
          const snapshots = JSON.parse(await archive.file("ra-version-snapshots.json").async("string"));
          if (!Array.isArray(snapshots) || !snapshots.length) throw new Error();
          remoteHistory = snapshots.map(snapshot => readSnapshot(JSON.stringify(snapshot)));
          if (!remoteHistory.every(item => item.scope === scan.scope && !item.truncated)) throw new Error();
        } catch {
          throw new Error("The existing Excel file has no usable scan history for this folder. It was left untouched.");
        }
      }
      const previous = remoteHistory.at(-1);
      remoteHistory.push(scan);
      const bytes = await buildWorkbook(scan, previous, remoteHistory, true);
      const data = await new Promise((resolve, reject) => {
        const reader = new FileReader();
        reader.onload = () => resolve(reader.result.split(",")[1]);
        reader.onerror = reject;
        reader.readAsDataURL(new Blob([bytes]));
      });
      await post("/api/sharepoint/version-workbook", { requestId: workbook.requestId, data });
      baseline = previous;
      const otherFolders = history.filter(item => item.scope !== scan.scope);
      history.splice(0, history.length, ...otherFolders, ...remoteHistory);
    } else {
      baseline = history.findLast(item => item.scope === scan.scope) ?? (baseline?.scope === scan.scope ? baseline : null);
      history.push(scan);
    }
    current = scan;
    try { localStorage.setItem(storageKey, JSON.stringify(history)); storageUnavailable = false; }
    catch { storageUnavailable = true; }
    update();
    if (workbook) status.textContent += " · Saved in SharePoint: " + sampleWorkbook;
  };
  document.addEventListener("version-files-unavailable", () => {
    current = null; update(); status.textContent = "Needs verification · Current SharePoint metadata could not be read.";
  });
  const picker = byId("version-baseline");
  picker.addEventListener("change", async () => {
    const file = picker.files[0];
    picker.value = "";
    if (!file) return;
    try {
      if (file.size > 1024 * 1024) throw new Error("Snapshot is too large.");
      baseline = readSnapshot(await file.text());
      update();
      if (!current) status.textContent = "Baseline loaded. Read the current metadata from the same folder.";
    } catch (error) {
      status.textContent = error instanceof SyntaxError ? "Invalid baseline JSON." : error.message;
    }
  });
  saveButton.addEventListener("click", () => {
    if (current && !current.truncated) download("sharepoint-baseline.json", "application/json",
      JSON.stringify({ scope: current.scope, checked: current.checked, files: current.files }, null, 2));
  });
  function buildWorkbook(current, baseline, scans, includeSnapshots = false) {
      const rows = compareVersions(current, baseline);
      return versionWorkbook({
        name: "Comparison", headers: reportHeaders, statusColumn: 7,
        rows: rows.map(row => reportValues(row, current, baseline))
      }, {
        name: "Scan History", statusColumn: -1,
        headers: ["Checked (UTC)", "Source folder", "File name", "Modified (UTC)", "ETag", "Stable document ID", "Scan coverage"],
        rows: scans.flatMap(scan => scan.files.map(file =>
          [scan.checked, scan.scope, file.fileName, file.modified, file.version, file.key, scan.truncated ? "Partial" : "Listed"]))
      }, includeSnapshots ? scans : undefined);
  }
  exportButton.addEventListener("click", async () => {
    if (!current) return;
    const scans = new Map((current.scope === sampleScope ? sampleHistory :
      [baseline, ...history, current].filter(Boolean))
      .map(scan => [JSON.stringify([scan.scope, scan.checked]), scan]));
    exportButton.disabled = true;
    try {
      const workbook = await buildWorkbook(current, baseline, [...scans.values()]);
      download(current.scope === sampleScope ? sampleWorkbook : "sharepoint-version-history.xlsx",
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", workbook);
    } catch { status.textContent = "Could not generate the Excel workbook."; }
    finally { exportButton.disabled = !current; }
  });
  update();
}

initializeVersionChecker();
})();
