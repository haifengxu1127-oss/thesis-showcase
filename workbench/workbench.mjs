import { eligible, exportCsv, inspectPdf, workItemTypes } from "./review.mjs?demo=2";
import { initializeConnections, post } from "./connection-ui.mjs?demo=2";
import { initializeOrganizer } from "./organizer.mjs?demo=2";

const picker = document.getElementById("files");
const chooseFiles = document.getElementById("choose-files");
const samplePdf = document.getElementById("sample-pdf");
const status = document.getElementById("status");
const results = document.getElementById("results");
const navigation = document.getElementById("documents");
const review = document.getElementById("review");
const sourcePreview = document.getElementById("source-preview");
const sourceFrame = document.getElementById("source-pdf-frame");
const sourceTitle = document.getElementById("source-preview-title");
const documents = [];
let selected;
chooseFiles.addEventListener("click", () => picker.click());
document.getElementById("close-source-preview").addEventListener("click", () => sourcePreview.close());
sourcePreview.addEventListener("close", () => sourceFrame.removeAttribute("src"));

function element(tag, text, className) {
  const node = document.createElement(tag);
  if (text) node.textContent = text;
  if (className) node.className = className;
  return node;
}

function button(text, onClick, className = "button") {
  const control = element("button", text, className);
  control.type = "button";
  control.addEventListener("click", onClick);
  return control;
}

function selectOption(value) {
  const option = element("option", value);
  option.value = value;
  return option;
}

function documentSummary(doc) {
  if (doc.error) return "Could not read PDF";
  if (!doc.rows.length) return "No readable text";
  return doc.pages.length + (doc.pages.length === 1 ? " page" : " pages") + " · " +
    doc.rows.length + (doc.rows.length === 1 ? " draft item" : " draft items");
}

function renderDocuments() {
  results.hidden = !documents.length;
  navigation.replaceChildren(...documents.map(doc => {
    const control = button(doc.name, () => {
      selected = doc;
      renderDocuments();
      navigation.querySelector('[aria-current="true"]')?.focus();
    });
    control.append(element("small", documentSummary(doc)));
    if (doc === selected) control.setAttribute("aria-current", "true");
    return control;
  }));
  if (selected) renderReview(selected);
}

function previewPage(doc, page, label = "Page " + page) {
  return button(label, () => {
    sourceTitle.textContent = doc.name + " · Page " + page;
    sourceFrame.src = doc.url + "#page=" + page;
    sourcePreview.showModal();
  }, "page-link");
}

function download(doc) {
  const link = document.createElement("a");
  const url = URL.createObjectURL(new Blob([exportCsv(doc)], { type: "text/csv;charset=utf-8" }));
  link.href = url;
  link.download = doc.name.replace(/\.pdf$/i, "") + "-reviewed.csv";
  link.click();
  setTimeout(() => URL.revokeObjectURL(url), 30000);
}

function makeRow(doc, row, updateCount) {
  const tr = element("tr");
  const source = element("td");
  source.append(previewPage(doc, row.page));
  const type = element("select");
  type.setAttribute("aria-label", "Work item type for item " + row.id);
  type.append(...workItemTypes.map(selectOption));
  type.value = row.type;
  const classification = element("input", "", "classification");
  classification.setAttribute("aria-label", "Classification for item " + row.id);
  classification.value = row.classification;
  const reference = element("input", "", "ref");
  reference.setAttribute("aria-label", "Customer Reference ID for item " + row.id);
  reference.value = row.reference;
  const text = element("textarea");
  text.setAttribute("aria-label", "Content for item " + row.id);
  text.value = row.text;
  const reviewed = element("input");
  reviewed.type = "checkbox";
  reviewed.setAttribute("aria-label", "Mark item " + row.id + " reviewed");

  const cells = [source, element("td"), element("td"), element("td"), element("td"), element("td")];
  cells[1].append(type);
  if (row.suggestion) {
    cells[1].append(
      element("small", (location.origin === "http://127.0.0.1:8765" ? "OpenAI suggestion: " : "Sample AI suggestion: ") + row.suggestion, "ai-suggestion"),
      button("Apply suggestion", () => {
        type.value = row.suggestion;
        revise();
      })
    );
  }
  cells[2].append(classification);
  cells[3].append(reference);
  const origin = element("small");
  cells[3].append(origin);
  cells[4].append(text);
  cells[5].append(reviewed);
  tr.append(...cells);

  function sync() {
    const heading = row.type === "Heading";
    classification.disabled = heading;
    reference.disabled = heading;
    classification.value = heading ? "" : row.classification;
    reference.value = heading ? "" : row.reference;
    origin.textContent = row.originalId ? "Source ID: " + row.originalId : heading ? "" : "Generated from page";
    reviewed.disabled = !eligible(row);
    reviewed.checked = row.reviewed;
    updateCount();
  }
  function revise() {
    row.type = type.value;
    if (row.type !== "Heading" && !classification.disabled) {
      row.classification = classification.value;
      row.reference = reference.value;
    }
    row.text = text.value;
    row.reviewed = false;
    sync();
  }
  type.addEventListener("change", revise);
  classification.addEventListener("change", revise);
  reference.addEventListener("change", revise);
  text.addEventListener("change", revise);
  reviewed.addEventListener("change", () => {
    row.reviewed = reviewed.checked && eligible(row);
    updateCount();
  });
  sync();
  return tr;
}

function aiPanel(doc) {
  const section = element("details", "", "ai");
  if (location.origin !== "http://127.0.0.1:8765") {
    section.append(element("summary", "GitHub Copilot · sample suggestions"),
      element("p", "Use Preview AI connection above to show sample suggestions beside the work items. No document text is sent."));
    return section;
  }
  section.open = Boolean(doc.aiOpen);
  section.addEventListener("toggle", () => { doc.aiOpen = section.open; });
  const ai = connections.ai();
  const candidates = doc.rows.filter(row => !row.reviewed && !row.suggestion && row.text.trim()).slice(0, 24);
  const consent = element("input");
  consent.type = "checkbox";
  const label = element("label", "", "confirm-line");
  label.append(consent, document.createTextNode("These excerpts contain no company data. I authorize sending them to OpenAI."));
  const info = element("p", doc.aiStatus ?? (ai.ready
    ? "OpenAI model: " + ai.model
    : "Test an OpenAI API key in Cloud AI settings to enable this action."));
  info.setAttribute("role", "status");
  const run = button("Run AI", suggestTypes, "button primary");
  const note = element("p", "Run AI sends up to 24 unreviewed excerpts from this PDF to OpenAI, with up to 900 characters per excerpt. It does not send the PDF itself.");
  section.append(element("summary", "Optional cloud AI · OpenAI"), note, label, run, info);
  function sync() {
    consent.disabled = !ai.ready || Boolean(doc.aiBusy) || !candidates.length;
    run.disabled = consent.disabled || !consent.checked;
  }
  async function suggestTypes() {
    if (!consent.checked || !ai.ready || doc.aiBusy) return;
    const originals = new Map(candidates.map(row => [row.id, { text: row.text, classification: row.classification, type: row.type }]));
    doc.aiBusy = true;
    doc.aiStatus = "Waiting for " + ai.model + " to suggest work item types…";
    info.textContent = doc.aiStatus;
    sync();
    try {
      const result = await post("/api/openai/run", { consent: true, rows: candidates.map(row => ({
        id: row.id, text: row.text.slice(0, 900), classification: row.classification.slice(0, 160)
      })) });
      for (const suggestion of result.suggestions) {
        const row = candidates.find(item => item.id === suggestion.id);
        const original = originals.get(suggestion.id);
        if (row && original && !row.reviewed && row.text === original.text &&
            row.classification === original.classification && row.type === original.type) row.suggestion = suggestion.type;
      }
      doc.aiStatus = "Suggested types are ready. Apply any suggestion you agree with.";
    } catch (error) {
      doc.aiStatus = error.message || "OpenAI did not return usable suggestions.";
    } finally {
      doc.aiBusy = false;
      if (selected === doc) renderReview(doc);
    }
  }
  consent.addEventListener("change", sync);
  sync();
  return section;
}
function renderReview(doc) {
  const title = element("div", "", "review-top");
  title.append(element("h2", doc.name), previewPage(doc, 1, "Open source PDF"));
  review.replaceChildren(title);
  if (doc.error) {
    review.append(element("p", doc.error, "warning"));
    return;
  }
  const empty = doc.pages.filter(page => !page.error && !page.text.trim()).map(page => page.number);
  const unreadable = doc.pages.filter(page => page.error).map(page => page.number);
  if (empty.length) review.append(element("p", "No text layer on page(s) " + empty.join(", ") + ". These pages need OCR or manual review.", "warning"));
  if (unreadable.length) review.append(element("p", "Could not read page(s) " + unreadable.join(", ") + ".", "warning"));
  if (!doc.rows.length) return;
  const toolbar = element("div", "", "tools");
  const count = element("p");
  count.setAttribute("role", "status");
  const save = button("Download reviewed CSV", () => download(doc), "button primary");
  toolbar.append(count, save);
  const updateCount = () => {
    const reviewed = doc.rows.filter(row => row.reviewed && eligible(row)).length;
    count.textContent = reviewed + " / " + doc.rows.length + " items marked reviewed";
    save.disabled = reviewed === 0;
  };
  const scroller = element("div", "", "table-scroll");
  const table = element("table");
  const head = element("thead");
  const headers = element("tr");
  for (const label of ["Source", "Work Item Type", "Classification", "Customer Reference ID", "Content", "Reviewed"]) {
    const cell = element("th", label);
    cell.scope = "col";
    headers.append(cell);
  }
  head.append(headers);
  const body = element("tbody");
  body.append(...doc.rows.map(row => makeRow(doc, row, updateCount)));
  table.append(element("caption", "Editable draft · Verify against the source before export"), head, body);
  scroller.append(table);
  const raw = element("details", "", "raw");
  raw.append(element("summary", "Extracted page text"));
  for (const page of doc.pages) {
    const title = element("h3");
    title.append(previewPage(doc, page.number));
    raw.append(title, element("pre", page.error || page.text || "No readable text."));
  }
  review.append(toolbar, aiPanel(doc), scroller, raw);
}

async function loadFiles(files) {
  if (!files.length) return;
  if (picker.disabled) throw new Error("Wait for the current PDF batch to finish.");
  picker.disabled = true;
  chooseFiles.disabled = true;
  samplePdf.disabled = true;
  for (const [index, file] of files.entries()) {
    status.textContent = "Reading file " + (index + 1) + " of " + files.length + " locally…";
    const doc = { name: file.name, url: URL.createObjectURL(file), rows: [], pages: [] };
    try {
      const result = await inspectPdf(file);
      doc.pages = result.pages;
      doc.rows = result.rows.map((row, id) => ({ ...row, id: id + 1, initialReference: row.reference }));
    } catch (error) {
      doc.error = error?.name === "PasswordException"
        ? "This PDF needs a password. Add an unlocked copy to the workbench."
        : "This PDF could not be opened. Check the file format or try a fresh copy.";
    }
    documents.push(doc);
    selected ??= doc;
    renderDocuments();
  }
  picker.value = "";
  picker.disabled = false;
  chooseFiles.disabled = false;
  samplePdf.disabled = false;
  status.textContent = documents.length === 1 ? "1 document loaded for review."
    : documents.length + " documents loaded for separate review.";
}
picker.addEventListener("change", () => loadFiles([...picker.files]));
samplePdf.addEventListener("click", async () => {
  const contents = "BT /F1 20 Tf 55 740 Td (System requirements) Tj /F1 11 Tf 0 -35 Td " +
    "(INFO-006 The unit operates indoors.) Tj 0 -28 Td " +
    "(FUNCTION-REQUIREMENT-007 The unit shall log a high-temperature alarm.) Tj ET";
  const objects = [
    "<< /Type /Catalog /Pages 2 0 R >>",
    "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
    "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Resources << /Font << /F1 4 0 R >> >> /Contents 5 0 R >>",
    "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>",
    `<< /Length ${contents.length} >>\nstream\n${contents}\nendstream`
  ];
  let pdf = "%PDF-1.4\n";
  const offsets = objects.map((object, index) => {
    const offset = pdf.length;
    pdf += `${index + 1} 0 obj\n${object}\nendobj\n`;
    return String(offset).padStart(10, "0") + " 00000 n \n";
  });
  const xref = pdf.length;
  pdf += `xref\n0 6\n0000000000 65535 f \n${offsets.join("")}trailer\n<< /Size 6 /Root 1 0 R >>\nstartxref\n${xref}\n%%EOF\n`;
  await loadFiles([new File([pdf], "Sample system requirements.pdf", {type:"application/pdf"})]);
  selected = documents.at(-1);
  if (location.origin !== "http://127.0.0.1:8765" && selected.error) {
    selected.error = "";
    selected.pages = [{ number: 1, text: "System requirements\nINFO-006 The unit operates indoors.\nFUNCTION-REQUIREMENT-007 The unit shall log a high-temperature alarm." }];
    selected.rows = [
      { id: 1, page: 1, type: "Heading", text: "System requirements", classification: "", reference: "", originalId: "", reviewed: false },
      { id: 2, page: 1, type: "Information", text: "The unit operates indoors.", classification: "INFO", reference: "006", originalId: "INFO-006", reviewed: false },
      { id: 3, page: 1, type: "Stakeholder Description", text: "The unit shall log a high-temperature alarm.", classification: "FUNCTION-REQUIREMENT", reference: "007", originalId: "FUNCTION-REQUIREMENT-007", reviewed: false }
    ];
  }
  if (location.origin !== "http://127.0.0.1:8765" && connections.ai().ready) showDemoSuggestions(selected);
  renderDocuments();
});
const connections = initializeConnections(loadFiles, () => {
  if (selected?.rows.length) renderReview(selected);
  document.dispatchEvent(new Event("inventory-ai-changed"));
});
function showDemoSuggestions(doc) {
  if (!doc?.rows.length) return;
  for (const row of doc.rows) {
    if (row.reviewed || !row.text.trim()) continue;
    row.suggestion = row.type === "Heading" ? "Heading" :
      row.classification.toUpperCase() === "INFO" ? "Information" : "Stakeholder Description";
  }
  doc.aiStatus = "Synthetic AI suggestions shown beside the work items. No text was sent.";
  renderReview(doc);
}
document.addEventListener("demo-ai-connected", () => {
  if (location.origin === "http://127.0.0.1:8765") return;
  if (selected) showDemoSuggestions(selected);
  else samplePdf.click();
});
initializeOrganizer(connections.ai);
