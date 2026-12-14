import JSZip from "./vendor/jszip.mjs";
import { inspectPdf } from "./review.mjs?demo=3";

const xmlLimit = 2 * 1024 * 1024;
const textLimit = 12000;
const nodes = (root, name) => [...root.getElementsByTagNameNS("*", name)];

async function xmlPart(zip, path) {
  const file = zip.file(path);
  if (!file) return null;
  const bytes = await new Promise((resolve, reject) => {
    const stream = file.internalStream("uint8array");
    const chunks = [];
    let length = 0;
    stream.on("data", chunk => {
      length += chunk.length;
      if (length > xmlLimit) {
        stream.pause();
        reject(new Error("XML part too large"));
      } else chunks.push(chunk);
    }).on("error", reject).on("end", () => resolve(chunks)).resume();
  });
  const decoder = new TextDecoder();
  const value = bytes.map(chunk => decoder.decode(chunk, { stream: true })).join("") + decoder.decode();
  if (/<!DOCTYPE/i.test(value)) throw new Error("Unsupported XML");
  const document = new DOMParser().parseFromString(value, "application/xml");
  if (nodes(document, "parsererror").length) throw new Error("Invalid XML");
  return document;
}

async function workbookRows(zip, maxSheets) {
  const shared = await xmlPart(zip, "xl/sharedStrings.xml");
  const strings = shared ? nodes(shared, "si").map(si => nodes(si, "t").map(t => t.textContent).join("")) : [];
  const sheets = Object.keys(zip.files).filter(path => /^xl\/worksheets\/sheet\d+\.xml$/.test(path)).sort();
  if (!sheets.length) throw new Error("Missing worksheets");
  const records = [];
  for (const path of sheets.slice(0, maxSheets)) {
    const sheet = await xmlPart(zip, path);
    for (const row of nodes(sheet, "row")) {
      records.push(nodes(row, "c").map(cell => {
        const value = nodes(cell, "v")[0]?.textContent ?? "";
        const kind = cell.getAttribute("t");
        if (kind === "s") return strings[Number(value)] ?? "";
        if (kind === "inlineStr") return nodes(cell, "t").map(t => t.textContent).join("");
        return value;
      }));
      if (records.length >= 1000) return records;
    }
  }
  return records;
}

export async function readTeamWorkbook(file) {
  if (file.size > 8 * 1024 * 1024) throw new Error("Workbook too large");
  return workbookRows(await JSZip.loadAsync(await file.arrayBuffer()), 1);
}

async function officeText(file, extension) {
  const zip = await JSZip.loadAsync(await file.arrayBuffer());
  if (extension === "docx") {
    const doc = await xmlPart(zip, "word/document.xml");
    if (!doc) throw new Error("Missing Word document");
    return nodes(doc, "p").map(p => nodes(p, "t").map(t => t.textContent).join("")).join("\n");
  }
  if (extension === "pptx") {
    const slides = Object.keys(zip.files).filter(path => /^ppt\/slides\/slide\d+\.xml$/.test(path))
      .sort((a, b) => a.localeCompare(b, undefined, { numeric: true }));
    const excerpts = [];
    for (const slide of slides.slice(0, 30)) {
      const doc = await xmlPart(zip, slide);
      excerpts.push(nodes(doc, "t").map(t => t.textContent).join(" "));
    }
    return excerpts.join("\n");
  }
  return (await workbookRows(zip, 10)).map(row => row.filter(Boolean).join(" | ")).join("\n");
}

export async function readDocumentText(file) {
  const extension = file.name.split(".").at(-1).toLowerCase();
  if (["tif", "tiff"].includes(extension)) return { text: "", extraction: "TIFF converts to page images on this PC after consent" };
  if (!["pdf", "docx", "xlsx", "pptx"].includes(extension)) return { text: "", extraction: "File format unavailable for cloud analysis" };
  if (file.size > 30 * 1024 * 1024) return { text: "", extraction: "File exceeds the 30 MB extraction limit" };
  try {
    let text, note;
    if (extension === "pdf") {
      const { pages } = await inspectPdf(file);
      text = pages.map(page => page.text ?? "").join("\n");
      if (pages.some(page => !page.text?.trim())) note = "Local PDF text · some pages need OCR or review";
    } else text = await officeText(file, extension);
    text = text.trim();
    return text ? { text: text.slice(0, textLimit), extraction: note ?? "Text extracted locally" }
      : { text: "", extraction: extension === "pdf" ? "No PDF text layer · OCR or review" : "No readable text · manual review" };
  } catch {
    return { text: "", extraction: "Could not extract text · manual review" };
  }
}
