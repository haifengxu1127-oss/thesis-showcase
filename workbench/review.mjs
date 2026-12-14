import { getDocument, GlobalWorkerOptions } from "./vendor/pdf.min.mjs";

const vendorUrl = path => new URL(path, import.meta.url).href;
GlobalWorkerOptions.workerSrc = vendorUrl("./vendor/pdf.worker.min.mjs");
if (typeof Worker !== "undefined") {
  GlobalWorkerOptions.workerPort = new Worker(vendorUrl("./vendor/pdf.worker.min.mjs"), { type: "module" });
}
export const workItemTypes = ["Heading", "Information", "Stakeholder Description", "Review needed"];

const knownReference = /\b(?:INFO|PROJECT|FUNCTION-REQUIREMENT|NON-FUNCTIONAL-REQUIREMENT)-[A-Z0-9]*\d[A-Z0-9]*\b/i;
const edgeReference = /^(?:[A-Z][A-Z0-9]*(?:-[A-Z][A-Z0-9]*)*-[A-Z0-9]*\d[A-Z0-9]*)(?=\s|[:|]|$)|\b(?:[A-Z][A-Z0-9]*(?:-[A-Z][A-Z0-9]*)*-[A-Z0-9]*\d[A-Z0-9]*)$/;

function splitReference(text) {
  const found = text.match(knownReference) ?? text.match(edgeReference);
  if (!found) return { reference: "", text };
  const reference = found[0];
  const content = (text.slice(0, found.index) + " " + text.slice(found.index + reference.length))
    .replace(/\s{2,}/g, " ").trim().replace(/^[\s:|]+|[\s:|]+$/g, "");
  return { reference, text: content };
}

function pageLines(items) {
  // Use the PDF's text stream order. Group nearby tokens on the same baseline.
  const lines = [];
  let line;
  for (const item of items) {
    if (typeof item.str !== "string" || !item.str.trim()) continue;
    const [, , , verticalScale, x, y] = item.transform;
    const size = Math.max(1, item.height || Math.abs(verticalScale) || 10);
    if (!line || Math.abs(y - line.y) > 2 || x < line.lastX - 2 || x - line.endX > 155) {
      line = { text: "", y, x, lastX: x, endX: x, size };
      lines.push(line);
    }
    line.text = (line.text + " " + item.str.trim()).trim();
    line.size = Math.max(line.size, size);
    line.lastX = x;
    line.endX = x + (item.width || 0);
    if (item.hasEOL) line = null;
  }
  return lines;
}

function draftPage(lines, page) {
  const sizes = lines.map(line => line.size).sort((a, b) => a - b);
  const typical = sizes[Math.floor((sizes.length - 1) / 2)] ?? 10;
  const items = lines.map(line => {
    const piece = splitReference(line.text);
    const heading = !piece.reference && line.text.length <= 110 && !/[.!?;]$/.test(line.text) &&
      (line.size >= typical * 1.24 || /^(chapter|section)\s+\d+\b/i.test(line.text));
    return { ...line, ...piece, heading };
  });
  // A line with only an ID can sit above or below the associated paragraph.
  for (const [index, item] of items.entries()) {
    if (!item.reference || item.text) continue;
    const candidates = [items[index - 1], items[index + 1]].filter(candidate =>
      candidate?.text && !candidate.heading && !candidate.reference && Math.abs(candidate.y - item.y) <= item.size * 3);
    candidates.sort((a, b) => Math.abs(a.y - item.y) - Math.abs(b.y - item.y));
    if (candidates.length) {
      candidates[0].reference = item.reference;
      item.consumed = true;
    }
  }
  const blocks = [];
  for (const item of items) {
    if (item.consumed) continue;
    const previous = blocks.at(-1);
    const content = item.text || item.reference;
    if (previous && !previous.heading && !item.heading && !item.reference && previous.text.length < 950 &&
        !/[.!?;]$/.test(previous.text) && previous.y - item.y > 0 &&
        previous.y - item.y <= Math.max(previous.size, item.size) * 1.45 && Math.abs(previous.x - item.x) < 18) {
      previous.text += " " + content;
      previous.y = item.y;
    } else {
      blocks.push({ ...item, text: content });
    }
  }
  let generatedCount = 0;
  return blocks.map((block, index) => {
    const split = block.reference.lastIndexOf("-");
    const originalId = block.reference;
    const classification = split < 0 ? "" : originalId.slice(0, split);
    const prefix = classification.toUpperCase();
    let type = "Review needed";
    if (block.heading) type = "Heading";
    else if (prefix === "INFO") type = "Information";
    else if (["PROJECT", "FUNCTION-REQUIREMENT", "NON-FUNCTIONAL-REQUIREMENT"].includes(prefix)) type = "Stakeholder Description";
    const occurrence = originalId || block.heading ? 0 : ++generatedCount;
    const suffix = block.heading ? "-heading" + (index + 1) : occurrence > 1 ? "-" + occurrence : "";
    const generatedId = "Customer PDF-page" + page + suffix;
    return {
      page, type, text: block.text, originalId,
      reference: originalId ? originalId.slice(split + 1) : generatedId,
      classification: originalId ? classification : "Page reference",
      generated: !originalId, reviewed: false
    };
  });
}

export async function inspectPdf(file) {
  const task = getDocument({
    data: new Uint8Array(await file.arrayBuffer()),
    cMapUrl: vendorUrl("./vendor/cmaps/"), cMapPacked: true,
    standardFontDataUrl: vendorUrl("./vendor/standard_fonts/"),
    isEvalSupported: false, useWasm: false, stopAtErrors: true
  });
  const pages = [];
  const rows = [];
  try {
    const document = await task.promise;
    for (let number = 1; number <= document.numPages; number++) {
      try {
        const page = await document.getPage(number);
        const content = await page.getTextContent();
        const lines = pageLines(content.items);
        pages.push({ number, text: lines.map(line => line.text).join("\n") });
        rows.push(...draftPage(lines, number));
        page.cleanup();
      } catch {
        pages.push({ number, error: "This page could not be read." });
      }
    }
    return { pages, rows };
  } finally {
    await task.destroy();
  }
}

export function eligible(row) {
  return row.type !== "Review needed" && Boolean(row.text.trim()) &&
    (row.type === "Heading" || Boolean(row.reference.trim()));
}

function csvCell(value) {
  const text = String(value ?? "");
  // Stop spreadsheet formula execution when a CSV is opened in Excel.
  const safe = /^[\s\uFEFF]*[=+\-@＝＋－＠]|^[\t\r\n]/u.test(text) ? "'" + text : text;
  return '"' + safe.replaceAll('"', '""') + '"';
}

export function exportCsv(doc) {
  const header = ["Work Item Type", "Classification / Extra Attribute", "Customer Reference ID",
    "Original Customer Reference ID", "Stakeholder Description", "Source File", "Source Page", "ID Origin"];
  const rows = doc.rows.filter(row => row.reviewed && eligible(row)).map(row => {
    const heading = row.type === "Heading";
    return [row.type, heading ? "" : row.classification, heading ? "" : row.reference,
      row.originalId, row.text, doc.name, row.page,
      heading ? "" : row.reference !== row.initialReference ? "Edited in review" : row.generated ? "Generated from page" : "Source ID suffix"];
  });
  return "\uFEFF" + [header, ...rows].map(row => row.map(csvCell).join(",")).join("\r\n") + "\r\n";
}
