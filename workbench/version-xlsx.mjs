(() => {

const xml = value => String(value ?? "").replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, "")
  .replace(/[&<>"']/g, char => ({ "&":"&amp;", "<":"&lt;", ">":"&gt;", '"':"&quot;", "'":"&apos;" }[char]));
const ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const packageRel = "http://schemas.openxmlformats.org/package/2006/relationships";
const column = index => index < 26 ? String.fromCharCode(65 + index) : column(Math.floor(index / 26) - 1) + column(index % 26);

function worksheet(headers, rows, statusColumn) {
  const end = column(headers.length - 1) + (rows.length + 1);
  const rowXml = [headers, ...rows].map((row, i) => {
    const status = i && statusColumn >= 0 ? row[statusColumn] : "";
    const style = i === 0 ? 1 : status === "Unchanged" ? 2 : status === "Changed" || status === "Added" ? 3 : status === "Needs verification" ? 4 : 0;
    return '<row r="' + (i + 1) + '">' + row.map((value, j) =>
      '<c r="' + column(j) + (i + 1) + '" s="' + style +
      '" t="inlineStr"><is><t xml:space="preserve">' + xml(value) + '</t></is></c>'
    ).join("") + '</row>';
  }).join("");
  return '<worksheet xmlns="' + ns + '"><dimension ref="A1:' + end + '"/><sheetViews><sheetView workbookViewId="0">' +
    '<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews><cols>' +
    headers.map((header, i) => '<col min="' + (i + 1) + '" max="' + (i + 1) + '" width="' +
      (/file|folder|reason/i.test(header) ? 38 : 25) + '" customWidth="1"/>').join("") +
    '</cols><sheetData>' + rowXml + '</sheetData><autoFilter ref="A1:' + end + '"/></worksheet>';
}

globalThis.versionWorkbook = async function versionWorkbook(comparison, history, snapshots) {
  const archive = new JSZip();
  const sheets = [comparison, history];
  archive.file("[Content_Types].xml", '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>' +
    (snapshots ? '<Default Extension="json" ContentType="application/json"/>' : '') +
    '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
    '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' +
    sheets.map((_, i) => '<Override PartName="/xl/worksheets/sheet' + (i + 1) + '.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>').join("") + '</Types>');
  archive.file("_rels/.rels", '<Relationships xmlns="' + packageRel + '"><Relationship Id="rId1" Type="' + rel +
    '/officeDocument" Target="xl/workbook.xml"/></Relationships>');
  archive.file("xl/workbook.xml", '<workbook xmlns="' + ns + '" xmlns:r="' + rel + '"><sheets>' +
    sheets.map((sheet, i) => '<sheet name="' + xml(sheet.name) + '" sheetId="' + (i + 1) + '" r:id="rId' + (i + 1) + '"/>').join("") + '</sheets></workbook>');
  archive.file("xl/_rels/workbook.xml.rels", '<Relationships xmlns="' + packageRel + '">' +
    sheets.map((_, i) => '<Relationship Id="rId' + (i + 1) + '" Type="' + rel + '/worksheet" Target="worksheets/sheet' + (i + 1) + '.xml"/>').join("") +
    '<Relationship Id="rId3" Type="' + rel + '/styles" Target="styles.xml"/></Relationships>');
  archive.file("xl/styles.xml", '<styleSheet xmlns="' + ns + '"><fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><name val="Calibri"/></font></fonts>' +
    '<fills count="6"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>' +
    ["FFDCE8F9", "FFCDEFD8", "FFF8CBCB", "FFFFEDD0"].map(color =>
      '<fill><patternFill patternType="solid"><fgColor rgb="' + color + '"/><bgColor indexed="64"/></patternFill></fill>').join("") +
    '</fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>' +
    '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="5">' +
    [0,2,3,4,5].map((fill, i) => '<xf numFmtId="0" fontId="' + (i ? 1 : 0) + '" fillId="' + fill +
      '" borderId="0" xfId="0" applyFont="1" applyFill="1"/>').join("") +
    '</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>');
  sheets.forEach((sheet, i) => archive.file("xl/worksheets/sheet" + (i + 1) + ".xml", worksheet(sheet.headers, sheet.rows, sheet.statusColumn)));
  if (snapshots) archive.file("ra-version-snapshots.json", JSON.stringify(snapshots));
  return archive.generateAsync({ type: "uint8array", compression: "DEFLATE" });
};
})();
