import { post } from "./connection-ui.mjs?demo=2";
import { readDocumentText, readTeamWorkbook } from "./document-text.mjs";

const priorities = ["High", "Medium", "Low"];
const cloudLimit = 8 * 1024 * 1024;
const cloudFormats = /\.(pdf|docx|xlsx|pptx|tiff?)$/i;
const countMatches = (text, match) => text.split(match).length - 1;
const readBase64 = file => new Promise((resolve, reject) => {
  const reader = new FileReader();
  reader.onload = () => resolve(String(reader.result).split(",")[1]);
  reader.onerror = reject;
  reader.readAsDataURL(file);
});
const samples = [
  ["Thermal Limits", "Thermal", "Medium"], ["Cooling Validation", "Thermal", "Medium"],
  ["Diagnostic Events", "Diagnostics", "High"], ["Service Logs", "Diagnostics", "Low"],
  ["Operator Display", "Interface", "Medium"], ["Control Panel Layout", "Interface", "Low"],
  ["Power Supply", "Electrical", "High"], ["Connector Pinout", "Electrical", "Medium"],
  ["Safety Checklist", "Safety", "High"], ["Shutdown Procedure", "Safety", "High"],
  ["Acceptance Plan", "Validation", "Medium"], ["Inspection Report", "Validation", "Low"]
];

function csvRecords(text) {
  const records = [];
  let row = [], field = "", quoted = false;
  for (let i = 0; i < text.length; i++) {
    const c = text[i];
    if (quoted) {
      if (c === '"' && text[i + 1] === '"') { field += '"'; i++; }
      else if (c === '"') quoted = false;
      else field += c;
    } else if (c === '"' && !field) quoted = true;
    else if (c === ",") { row.push(field); field = ""; }
    else if (c === "\r" || c === "\n") {
      if (c === "\r" && text[i + 1] === "\n") i++;
      records.push([...row, field]);
      row = []; field = "";
    } else field += c;
  }
  if (quoted) throw new Error("The mapping CSV contains an unclosed quote.");
  if (row.length || field) records.push([...row, field]);
  return records.filter(record => record.some(value => value.trim()));
}

function csvCell(value) {
  const safe = /^[\s\uFEFF]*[=+\-@＝＋－＠]|^[\t\r\n]/u.test(value) ? "'" + value : value;
  return '"' + safe.replaceAll('"', '""') + '"';
}

function make(tag, text = "") {
  const element = document.createElement(tag);
  element.textContent = text;
  return element;
}

export function initializeOrganizer(aiState) {
  const byId = id => document.getElementById(id);
  const status = byId("inventory-status");
  const table = byId("inventory-table");
  const body = table.tBodies[0];
  const exportButton = byId("inventory-export");
  const ai = byId("inventory-ai");
  const consent = byId("inventory-consent");
  const browserDemo = location.origin !== "http://127.0.0.1:8765";
  const mappingText = byId("mapping-text");
  const rules = [];
  let mapping = new Map(), rows = [], sequence = 0, ruleSequence = 0, pending = false;
  const key = value => value.trim().toLowerCase();

  function resolved(row) {
    const matching = rules.filter(rule => {
      if (rule.kind === "type") return key(row.fileName.split(".").at(-1)) === rule.match;
      if (rule.kind === "content") return countMatches(key(row.text ?? ""), rule.match) >= rule.minimum ||
        row.suggestion?.matchedKeywords?.includes(rule.id);
      return key(row.title).includes(rule.match);
    });
    const scope = row.scope.trim() || matching.find(rule => rule.scope)?.scope || row.suggestion?.scope || "";
    const priority = row.priority || matching.find(rule => rule.priority)?.priority || row.suggestion?.priority || "";
    return { scope, priority, reviewer: row.reviewer.trim() || mapping.get(key(scope)) || row.suggestion?.reviewer || "" };
  }

  function updateButtons() {
    exportButton.disabled = !rows.length;
    ai.disabled = !aiState().ready || pending || (browserDemo ? !rows.length :
      !consent.checked || !rows.some(row => row.file && cloudFormats.test(row.file.name) && row.file.size <= cloudLimit));
  }

  function render() {
    table.hidden = !rows.length;
    body.replaceChildren(...rows.map((row, index) => {
      const tr = make("tr");
      const fields = ["title", "link", "extraction", "suggestion", "scope", "priority", "reviewer"];
      const labels = ["Title", "Original link", "Local extraction", "AI suggestion", "Scope override", "Priority override", "Reviewer override"];
      const effective = new Map();
      const refresh = () => {
        const values = resolved(row);
        for (const [field, output] of effective) output.textContent = "Result: " + (values[field] || "Unassigned");
        updateButtons();
      };
      fields.forEach((field, position) => {
        const cell = make("td");
        tr.append(cell);
        if (field === "extraction") {
          cell.textContent = row.extraction ?? "Metadata only";
          if (row.text) {
            const details = make("details");
            details.append(make("summary", "Preview extracted text"), make("div", row.text.slice(0, 900)));
            cell.append(details);
          }
          return;
        }
        if (field === "suggestion") {
          cell.textContent = row.suggestion
            ? (row.sample ? "Sample: " : "") + [row.suggestion.scope, row.suggestion.priority, row.suggestion.reviewer].filter(Boolean).join(" · ")
            : "No suggestion";
          return;
        }
        const control = make(field === "priority" ? "select" : "input");
        if (field === "priority") {
          const blank = make("option", "Use rule / AI");
          blank.value = "";
          control.append(blank, ...priorities.map(value => make("option", value)));
        }
        control.value = row[field];
        control.setAttribute("aria-label", labels[position] + " " + (index + 1));
        cell.append(control);
        if (field === "title") cell.append(make("small", row.fileName));
        if (field === "scope" || field === "priority" || field === "reviewer") {
          const result = make("small");
          effective.set(field, result);
          cell.append(result);
        }
        control.addEventListener("input", () => { row[field] = control.value; refresh(); });
      });
      refresh();
      return tr;
    }));
    updateButtons();
  }

  function add(files) {
    for (const file of files) rows.push({ scope: "", priority: "", reviewer: "", ...file, id: ++sequence });
    status.textContent = rows.length + " documents in the inventory.";
    render();
    if (browserDemo && aiState().ready) generateDemoSuggestions();
  }
  function generateDemoSuggestions() {
    if (!rows.length) return;
    for (const row of rows) {
      const match = samples.find(([title]) => title === row.title);
      row.suggestion = match ? { scope: match[1], priority: match[2] } :
        { scope: row.scope || "Review needed", priority: row.priority || "Medium" };
      row.sample = true;
    }
    status.textContent = rows.length + " synthetic AI suggestions shown beside the documents. Rules and manual overrides still take priority. No files were sent.";
    render();
  }
  if (browserDemo) document.addEventListener("demo-ai-connected", generateDemoSuggestions);

  byId("inventory-example").addEventListener("click", () => {
    rows = rows.filter(row => !row.demo);
    add(samples.map(([title, scope, priority], index) => {
      const extension = ["pdf", "xlsx", "docx", "pptx", "tiff"][index % 5];
      return {
      title, fileName: title + "." + extension, link: "https://demo.sharepoint.example/Test/" + encodeURIComponent(title) + "." + extension,
      extraction: "Synthetic metadata",
      demo: true, sample: false, suggestion: null
    }; }));
  });
  byId("inventory-local").addEventListener("change", async event => {
    const files = [...event.target.files];
    event.target.value = "";
    event.target.disabled = true;
    status.textContent = "Reading supported document text locally…";
    try {
      const entries = [];
      for (const file of files) {
        const extracted = await readDocumentText(file);
        const extraction = file.size > cloudLimit ? extracted.extraction + " · exceeds the 8 MB cloud limit" : extracted.extraction;
        const existing = rows.find(row => row.link && !row.demo && !row.file && row.fileName === file.name);
        if (existing) Object.assign(existing, extracted, { file, extraction });
        else entries.push({ title: file.name, fileName: file.name, link: "", ...extracted, file, extraction });
      }
      add(entries);
    } finally { event.target.disabled = false; }
  });
  document.addEventListener("inventory-files", event => add(event.detail));

  const renderRules = () => byId("inventory-rules").replaceChildren(...rules.map((rule, index) => {
    const item = make("li", rule.kind + ": “" + rule.label + "”" +
      (rule.kind === "content" ? " × " + rule.minimum : "") + " → " + [rule.scope, rule.priority].filter(Boolean).join(" · ") + " ");
    const remove = make("button", "Remove");
    remove.type = "button";
    remove.className = "button";
    remove.addEventListener("click", () => { rules.splice(index, 1); renderRules(); render(); });
    item.append(remove);
    return item;
  }));
  byId("rule-add").addEventListener("click", () => {
    const label = byId("rule-match").value.trim();
    const kind = byId("rule-kind").value;
    const scope = byId("rule-scope").value.trim();
    const priority = byId("rule-priority").value;
    if (!label || (!scope && !priority)) {
      status.textContent = "Enter a rule match and a Scope or Priority.";
      return;
    }
    const minimum = Math.min(100, Math.max(1, Math.floor(Number(byId("rule-minimum").value)) || 1));
    const match = kind === "type" ? key(label).replace(/^\./, "") : key(label);
    if (!match) { status.textContent = "Enter a file extension for the file type rule."; return; }
    rules.push({ id: ++ruleSequence, kind, match, minimum, label, scope, priority });
    renderRules();
    render();
    status.textContent = "Rule applied to the inventory.";
  });
  function applyMapping(recordsFromWorkbook) {
    try {
      const [header, ...records] = recordsFromWorkbook ?? csvRecords(mappingText.value.replace(/^\uFEFF/, ""));
      const scopeAt = header?.findIndex(value => key(value) === "scope") ?? -1;
      const reviewerAt = header?.findIndex(value => key(value) === "reviewer") ?? -1;
      if (scopeAt < 0 || reviewerAt < 0) throw new Error("Use a CSV with Scope and Reviewer headers.");
      const next = new Map();
      for (const fields of records) {
        const scope = fields[scopeAt]?.trim();
        const reviewer = fields[reviewerAt]?.trim();
        if (!scope || !reviewer) throw new Error("Each mapping row needs both a Scope and a Reviewer.");
        if (next.has(key(scope))) throw new Error("Each Scope can appear once in the mapping.");
        next.set(key(scope), reviewer);
      }
      mapping = next;
      render();
      status.textContent = mapping.size + " team mappings applied.";
    } catch (error) { status.textContent = error.message; }
  }
  byId("mapping-apply").addEventListener("click", () => applyMapping());
  byId("mapping-add").addEventListener("click", () => {
    const scope = byId("mapping-scope").value.trim();
    const reviewer = byId("mapping-reviewer").value.trim();
    if (!scope || !reviewer) { status.textContent = "Enter both a Scope and a Reviewer."; return; }
    mapping.set(key(scope), reviewer);
    const quote = value => '"' + value.replaceAll('"', '""') + '"';
    mappingText.value = "Scope,Reviewer\n" + [...mapping].map(row => row.map(quote).join(",")).join("\n");
    render();
    status.textContent = "Reviewer saved for " + scope + ".";
  });
  byId("mapping-file").addEventListener("change", async event => {
    const file = event.target.files[0];
    if (!file) return;
    try {
      if (/\.xlsx$/i.test(file.name)) {
        const records = (await readTeamWorkbook(file)).filter(row => row.some(value => value.trim()));
        mappingText.value = records.map(row => row.map(value => '"' + value.replaceAll('"', '""') + '"').join(",")).join("\n");
        applyMapping(records);
      } else { mappingText.value = await file.text(); applyMapping(); }
    } catch { status.textContent = "Could not read the team mapping file."; }
    event.target.value = "";
  });
  ai.addEventListener("click", async () => {
    if (ai.disabled) return;
    if (browserDemo) {
      generateDemoSuggestions();
      return;
    }
    const eligible = rows.filter(row => row.title.trim() && row.file && cloudFormats.test(row.file.name) && row.file.size <= cloudLimit);
    const titles = new Map(eligible.map(row => [row.id, row.title]));
    const batches = [];
    for (const row of eligible) {
      const current = batches.at(-1);
      if (!current || current.rows.length >= 12 || current.bytes + row.file.size > cloudLimit) {
        batches.push({ rows: [row], bytes: row.file.size });
      } else { current.rows.push(row); current.bytes += row.file.size; }
    }
    consent.checked = false;
    pending = true;
    updateButtons();
    status.textContent = "Sending " + eligible.length + " test documents for content analysis…";
    let completed = 0;
    try {
      for (const { rows: batch } of batches) {
        const result = await post("/api/openai/organize", {
        consent: true,
        guidance: Object.fromEntries(["scope", "priority", "reviewer"].map(field => [field, byId("guidance-" + field).value.trim()])),
        team: [...mapping].map(([scope, reviewer]) => ({ scope, reviewer })),
        keywords: rules.filter(rule => rule.kind === "content").map(rule => ({ id: rule.id, keyword: rule.label, minimum: rule.minimum })),
        documents: await Promise.all(batch.map(async row => ({ id: row.id, name: row.file.name, data: await readBase64(row.file) }))),
        rows: batch.map(row => ({
          id: row.id, text: (row.title + (row.text ? "\n" + row.text : "")).slice(0, 900), classification: ""
        }))
        });
        for (const suggestion of result.suggestions) {
          const row = rows.find(item => item.id === suggestion.id);
          if (row && row.title === titles.get(row.id)) { row.suggestion = suggestion; row.sample = false; }
        }
        completed += batch.length;
      }
      status.textContent = completed + " documents analyzed. Rules and manual overrides remain in effect.";
    } catch (error) { status.textContent = (completed ? completed + " documents analyzed before the error. " : "") + error.message; }
    finally { pending = false; render(); }
  });
  consent.addEventListener("change", updateButtons);
  document.addEventListener("inventory-ai-changed", updateButtons);
  exportButton.addEventListener("click", () => {
    const header = ["Title", "File Name", "Original SharePoint Link", "Scope", "Priority", "Reviewer"];
    const values = rows.map(row => {
      const result = resolved(row);
      return [row.title, row.fileName, row.link, result.scope, result.priority, result.reviewer];
    });
    const csv = "\uFEFF" + [header, ...values].map(line => line.map(csvCell).join(",")).join("\r\n");
    const url = URL.createObjectURL(new Blob([csv], { type: "text/csv;charset=utf-8" }));
    const link = make("a");
    link.href = url;
    link.download = "customer-document-inventory.csv";
    link.click();
    setTimeout(() => URL.revokeObjectURL(url), 30000);
  });
}
