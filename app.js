/* Excel ID Comparator – compares two versions of a spreadsheet record by
   record, matched by a unique ID. Everything runs in the browser. */
"use strict";

/* ---------- Settings ---------- */

const MAX_ROWS_SHOWN = 500;
const SKIP_SHEETS = new Set(["about", "readme", "info", "metadata", "codebook"]);
const ID_NAMES = /^(id|ppn|epn|isbn|issn|zdb[-_ ]?id|doi|key|nr\.?|no\.?|nummer|number|identifier|kennung|inventarnummer|inventory number)$/i;
const ID_WORD = /(^|[^a-z])id([^a-z]|$)|ppn|isbn|issn/i;

/* ---------- Reading files ---------- */

async function readWorkbook(file) {
  const buf = new Uint8Array(await file.arrayBuffer());
  const isZip = buf[0] === 0x50 && buf[1] === 0x4b;
  const isOle = buf[0] === 0xd0 && buf[1] === 0xcf;
  if (isOle) throw new Error(`${file.name} is an old Excel file (.xls). Please save it as .xlsx and try again.`);
  if (isZip) return readXlsx(buf);
  return [{ name: file.name.replace(/\.[^.]+$/, ""), rows: parseCsv(decodeText(buf)) }];
}

function decodeText(buf) {
  try { return new TextDecoder("utf-8", { fatal: true }).decode(buf); }
  catch { return new TextDecoder("windows-1252").decode(buf); }
}

async function unzip(buf) {
  const view = new DataView(buf.buffer, buf.byteOffset, buf.byteLength);
  let eocd = -1;
  for (let i = buf.length - 22; i >= Math.max(0, buf.length - 65557); i--) {
    if (view.getUint32(i, true) === 0x06054b50) { eocd = i; break; }
  }
  if (eocd < 0) throw new Error("The file is not a valid Excel file.");
  const count = view.getUint16(eocd + 10, true);
  let p = view.getUint32(eocd + 16, true);
  const files = {};
  for (let n = 0; n < count; n++) {
    const method = view.getUint16(p + 10, true);
    const size = view.getUint32(p + 20, true);
    const nameLen = view.getUint16(p + 28, true);
    const extraLen = view.getUint16(p + 30, true);
    const commentLen = view.getUint16(p + 32, true);
    const local = view.getUint32(p + 42, true);
    const name = new TextDecoder().decode(buf.subarray(p + 46, p + 46 + nameLen));
    files[name] = { method, size, local };
    p += 46 + nameLen + extraLen + commentLen;
  }
  return async (name) => {
    const f = files[name];
    if (!f) return null;
    const start = f.local + 30 + view.getUint16(f.local + 26, true) + view.getUint16(f.local + 28, true);
    const data = buf.subarray(start, start + f.size);
    if (f.method === 0) return new TextDecoder().decode(data);
    const stream = new Blob([data]).stream().pipeThrough(new DecompressionStream("deflate-raw"));
    return await new Response(stream).text();
  };
}

function xml(text) { return new DOMParser().parseFromString(text, "application/xml"); }
function tags(node, name) { return Array.from(node.getElementsByTagNameNS("*", name)); }
const REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

async function readXlsx(buf) {
  const get = await unzip(buf);
  const wbText = await get("xl/workbook.xml");
  if (!wbText) throw new Error("The file is not a valid Excel file.");
  const wb = xml(wbText);
  const rels = xml(await get("xl/_rels/workbook.xml.rels"));
  const sstText = await get("xl/sharedStrings.xml");
  const shared = sstText ? tags(xml(sstText), "si").map(si =>
    tags(si, "t").filter(t => t.parentNode.localName !== "rPh").map(t => t.textContent).join("")) : [];
  const sheets = [];
  for (const s of tags(wb, "sheet")) {
    const rid = s.getAttribute("r:id") || s.getAttributeNS(REL_NS, "id");
    const rel = tags(rels, "Relationship").find(r => r.getAttribute("Id") === rid);
    if (!rel) continue;
    let target = rel.getAttribute("Target").replace(/^\//, "");
    if (!target.startsWith("xl/")) target = "xl/" + target;
    const text = await get(target);
    if (!text) continue;
    sheets.push({ name: s.getAttribute("name"), rows: readSheet(xml(text), shared) });
  }
  if (!sheets.length) throw new Error("The Excel file contains no worksheet.");
  return sheets;
}

function readSheet(sheet, shared) {
  const rows = [];
  let nextRow = 0;
  for (const row of tags(sheet, "row")) {
    const rAttr = row.getAttribute("r");
    const rowIdx = rAttr ? Number(rAttr) - 1 : nextRow;
    nextRow = rowIdx + 1;
    const r = [];
    let next = 0;
    for (const c of tags(row, "c")) {
      const ref = c.getAttribute("r");
      const col = ref ? colIndex(ref) : next;
      next = col + 1;
      const type = c.getAttribute("t");
      const v = tags(c, "v")[0];
      let value = "";
      if (type === "s") value = shared[Number(v?.textContent)] ?? "";
      else if (type === "inlineStr") value = tags(c, "t").map(t => t.textContent).join("");
      else if (type === "b") value = v?.textContent === "1" ? "TRUE" : "FALSE";
      else if (v) value = v.textContent;
      r[col] = value;
    }
    rows[rowIdx] = Array.from(r, x => (x ?? "").toString());
  }
  return Array.from(rows, r => r || []);
}

function colIndex(ref) {
  const letters = ref.match(/^[A-Z]+/)[0];
  let n = 0;
  for (const ch of letters) n = n * 26 + ch.charCodeAt(0) - 64;
  return n - 1;
}

function colLetter(i) {
  let s = "";
  for (i += 1; i > 0; i = Math.floor((i - 1) / 26)) s = String.fromCharCode(65 + (i - 1) % 26) + s;
  return s;
}

function parseCsv(text) {
  text = text.replace(/^\uFEFF/, "");
  const firstLine = text.split(/\r?\n/, 1)[0];
  const counts = { ";": 0, ",": 0, "\t": 0 };
  for (const ch of firstLine) if (ch in counts) counts[ch]++;
  const sep = Object.keys(counts).reduce((a, b) => counts[b] > counts[a] ? b : a, ";");
  const rows = [];
  let row = [], field = "", quoted = false;
  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    if (quoted) {
      if (ch === '"' && text[i + 1] === '"') { field += '"'; i++; }
      else if (ch === '"') quoted = false;
      else field += ch;
    } else if (ch === '"') quoted = true;
    else if (ch === sep) { row.push(field); field = ""; }
    else if (ch === "\n" || ch === "\r") {
      if (ch === "\r" && text[i + 1] === "\n") i++;
      row.push(field); rows.push(row); row = []; field = "";
    } else field += ch;
  }
  if (field || row.length) { row.push(field); rows.push(row); }
  return rows;
}

/* ---------- Turning rows into a table ---------- */

function isEmptyRow(r) { return !r || r.every(v => String(v ?? "").trim() === ""); }

function toTable(rows) {
  const h = rows.findIndex(r => !isEmptyRow(r));
  if (h < 0) return null;
  const width = Math.max(...rows.map(r => r.length));
  const seen = new Map();
  const headers = [];
  for (let i = 0; i < width; i++) {
    let name = String(rows[h][i] ?? "").trim() || `Column ${colLetter(i)}`;
    const n = (seen.get(name) || 0) + 1;
    seen.set(name, n);
    if (n > 1) name = `${name} (${n})`;
    headers.push(name);
  }
  const records = [];
  for (let i = h + 1; i < rows.length; i++) {
    if (isEmptyRow(rows[i])) continue;
    records.push({ rowNum: i + 1, cells: headers.map((_, c) => String(rows[i][c] ?? "")) });
  }
  return { headers, headerRow: h + 1, records };
}

function pickSheet(sheets) {
  const i = sheets.findIndex(s => !SKIP_SHEETS.has(s.name.toLowerCase()) &&
    s.rows.filter(r => !isEmptyRow(r)).length > 1);
  return i < 0 ? 0 : i;
}

function guessIdColumn(common, oldT, newT) {
  const byName = common.find(n => ID_NAMES.test(n.trim()));
  if (byName) return byName;
  const byWord = common.find(n => ID_WORD.test(n));
  if (byWord) return byWord;
  const unique = common.find(n => isUniqueColumn(oldT, n) && isUniqueColumn(newT, n));
  return unique || common[0];
}

function isUniqueColumn(t, name) {
  const i = t.headers.indexOf(name);
  const values = t.records.map(r => r.cells[i].trim());
  return values.length > 0 && values.every(v => v !== "") && new Set(values).size === values.length;
}

/* ---------- Comparing ---------- */

function makeNorm(opts) {
  return (v) => {
    let s = String(v ?? "");
    if (opts.spaces) s = s.replace(/\s+/g, " ").trim();
    if (opts.ignoreCase) s = s.toLocaleLowerCase();
    return s;
  };
}

function indexRecords(t, idIdx, norm) {
  const map = new Map();
  const duplicates = [];
  let withoutId = 0;
  for (const rec of t.records) {
    const raw = rec.cells[idIdx].trim();
    if (!raw) { withoutId++; continue; }
    const key = norm(raw);
    if (map.has(key)) { duplicates.push(raw); continue; }
    map.set(key, { id: raw, rec });
  }
  return { map, duplicates, withoutId };
}

function compareTables(oldT, newT, idName, opts) {
  const norm = makeNorm(opts);
  const oIdx = oldT.headers.indexOf(idName);
  const nIdx = newT.headers.indexOf(idName);
  const oldIndex = indexRecords(oldT, oIdx, norm);
  const newIndex = indexRecords(newT, nIdx, norm);

  const columns = newT.headers
    .map((name, iNew) => ({ name, iNew, iOld: oldT.headers.indexOf(name) }))
    .filter(c => c.iOld >= 0 && c.name !== idName);
  const addedColumns = newT.headers.filter(h => !oldT.headers.includes(h));
  const removedColumns = oldT.headers.filter(h => !newT.headers.includes(h));

  const changed = [], added = [], removed = [];
  let unchanged = 0;
  for (const [key, { id, rec }] of newIndex.map) {
    const before = oldIndex.map.get(key);
    if (!before) { added.push({ id, rec }); continue; }
    const diffs = [];
    for (const c of columns) {
      const a = before.rec.cells[c.iOld], b = rec.cells[c.iNew];
      if (norm(a) !== norm(b)) diffs.push({ column: c.name, iNew: c.iNew, old: a, new: b });
    }
    if (diffs.length) changed.push({ id, rec, oldRec: before.rec, diffs });
    else unchanged++;
  }
  for (const [key, { id, rec }] of oldIndex.map) {
    if (!newIndex.map.has(key)) removed.push({ id, rec });
  }
  return {
    idName, oIdx, nIdx, columns, addedColumns, removedColumns,
    changed, added, removed, unchanged,
    oldCount: oldIndex.map.size, newCount: newIndex.map.size,
    duplicatesOld: oldIndex.duplicates, duplicatesNew: newIndex.duplicates,
    withoutIdOld: oldIndex.withoutId, withoutIdNew: newIndex.withoutId,
  };
}

/* ---------- Writing the report (.xlsx) ---------- */

const CRC_TABLE = (() => {
  const t = new Uint32Array(256);
  for (let n = 0; n < 256; n++) {
    let c = n;
    for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    t[n] = c >>> 0;
  }
  return t;
})();

function crc32(data) {
  let c = 0xffffffff;
  for (let i = 0; i < data.length; i++) c = CRC_TABLE[(c ^ data[i]) & 0xff] ^ (c >>> 8);
  return (c ^ 0xffffffff) >>> 0;
}

function zip(entries) {
  const enc = new TextEncoder();
  const parts = [], central = [];
  let offset = 0;
  for (const { name, text } of entries) {
    const nameBytes = enc.encode(name);
    const data = enc.encode(text);
    const crc = crc32(data);
    const local = new DataView(new ArrayBuffer(30));
    local.setUint32(0, 0x04034b50, true);
    local.setUint16(4, 20, true);
    local.setUint16(6, 0x0800, true);
    local.setUint32(14, crc, true);
    local.setUint32(18, data.length, true);
    local.setUint32(22, data.length, true);
    local.setUint16(26, nameBytes.length, true);
    parts.push(new Uint8Array(local.buffer), nameBytes, data);
    const cd = new DataView(new ArrayBuffer(46));
    cd.setUint32(0, 0x02014b50, true);
    cd.setUint16(4, 20, true);
    cd.setUint16(6, 20, true);
    cd.setUint16(8, 0x0800, true);
    cd.setUint32(16, crc, true);
    cd.setUint32(20, data.length, true);
    cd.setUint32(24, data.length, true);
    cd.setUint16(28, nameBytes.length, true);
    cd.setUint32(42, offset, true);
    central.push(new Uint8Array(cd.buffer), nameBytes);
    offset += 30 + nameBytes.length + data.length;
  }
  const cdSize = central.reduce((s, p) => s + p.length, 0);
  const end = new DataView(new ArrayBuffer(22));
  end.setUint32(0, 0x06054b50, true);
  end.setUint16(8, entries.length, true);
  end.setUint16(10, entries.length, true);
  end.setUint32(12, cdSize, true);
  end.setUint32(16, offset, true);
  return new Blob([...parts, ...central, new Uint8Array(end.buffer)],
    { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
}

function esc(s) {
  return String(s)
    .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]/g, "")
    .replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
}

/* Style ids in styles.xml */
const S = { plain: 0, header: 1, changed: 2, added: 3, removed: 4, title: 5, label: 6 };

const STYLES_XML = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<fonts count="6">
<font><sz val="11"/><name val="Calibri"/><family val="2"/></font>
<font><b/><sz val="11"/><name val="Calibri"/><family val="2"/></font>
<font><b/><sz val="11"/><color rgb="FFB42318"/><name val="Calibri"/><family val="2"/></font>
<font><sz val="11"/><color rgb="FF027A48"/><name val="Calibri"/><family val="2"/></font>
<font><sz val="11"/><color rgb="FFB45309"/><name val="Calibri"/><family val="2"/></font>
<font><b/><sz val="14"/><name val="Calibri"/><family val="2"/></font>
</fonts>
<fills count="6">
<fill><patternFill patternType="none"/></fill>
<fill><patternFill patternType="gray125"/></fill>
<fill><patternFill patternType="solid"><fgColor rgb="FFFDECEA"/><bgColor indexed="64"/></patternFill></fill>
<fill><patternFill patternType="solid"><fgColor rgb="FFECFDF3"/><bgColor indexed="64"/></patternFill></fill>
<fill><patternFill patternType="solid"><fgColor rgb="FFFFF8DC"/><bgColor indexed="64"/></patternFill></fill>
<fill><patternFill patternType="solid"><fgColor rgb="FFF2F2F2"/><bgColor indexed="64"/></patternFill></fill>
</fills>
<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
<cellXfs count="7">
<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
<xf numFmtId="0" fontId="1" fillId="5" borderId="0" xfId="0" applyFont="1" applyFill="1"/>
<xf numFmtId="0" fontId="2" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/>
<xf numFmtId="0" fontId="3" fillId="3" borderId="0" xfId="0" applyFont="1" applyFill="1"/>
<xf numFmtId="0" fontId="4" fillId="4" borderId="0" xfId="0" applyFont="1" applyFill="1"/>
<xf numFmtId="0" fontId="5" fillId="0" borderId="0" xfId="0" applyFont="1"/>
<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/>
</cellXfs>
<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>
</styleSheet>`;

const NUMBER = /^-?(0|[1-9]\d{0,14})(\.\d+)?$/;

function cellXml(ref, value, style) {
  const s = style ? ` s="${style}"` : "";
  if (typeof value === "number") return `<c r="${ref}"${s}><v>${value}</v></c>`;
  const text = String(value ?? "");
  if (text === "") return style ? `<c r="${ref}"${s}/>` : "";
  if (NUMBER.test(text) && text.length <= 15) return `<c r="${ref}"${s}><v>${text}</v></c>`;
  const space = /^\s|\s$|\n/.test(text) ? ' xml:space="preserve"' : "";
  return `<c r="${ref}"${s} t="inlineStr"><is><t${space}>${esc(text)}</t></is></c>`;
}

/* A sheet is { name, rows: [[{v, s}]], widths: [], freeze: bool, filter: bool } */
function sheetXml(sheet) {
  const width = Math.max(1, ...sheet.rows.map(r => r.length));
  const rows = sheet.rows.map((r, i) => {
    const cells = r.map((c, j) => cellXml(colLetter(j) + (i + 1), c.v, c.s)).join("");
    return `<row r="${i + 1}">${cells}</row>`;
  }).join("");
  const cols = sheet.widths?.length ? `<cols>${sheet.widths.map((w, i) =>
    `<col min="${i + 1}" max="${i + 1}" width="${w}" customWidth="1"/>`).join("")}</cols>` : "";
  const view = sheet.freeze
    ? `<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>`
    : `<sheetViews><sheetView workbookViewId="0"/></sheetViews>`;
  const filter = sheet.filter && sheet.rows.length > 1
    ? `<autoFilter ref="A1:${colLetter(width - 1)}${sheet.rows.length}"/>` : "";
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="${REL_NS}">${view}<sheetFormatPr defaultRowHeight="15"/>${cols}<sheetData>${rows}</sheetData>${filter}</worksheet>`;
}

function buildXlsx(sheets) {
  const names = sheets.map(s => s.name.replace(/[\[\]:*?/\\]/g, " ").slice(0, 31));
  const defined = sheets.map((s, i) => s.filter && s.rows.length > 1
    ? `<definedName name="_xlnm._FilterDatabase" localSheetId="${i}" hidden="1">'${esc(names[i].replace(/'/g, "''"))}'!$A$1:$${colLetter(Math.max(1, ...s.rows.map(r => r.length)) - 1)}$${s.rows.length}</definedName>`
    : "").join("");
  const entries = [
    { name: "[Content_Types].xml", text: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>${sheets.map((_, i) => `<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`).join("")}</Types>` },
    { name: "_rels/.rels", text: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>` },
    { name: "xl/workbook.xml", text: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="${REL_NS}"><bookViews><workbookView/></bookViews><sheets>${names.map((n, i) => `<sheet name="${esc(n)}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`).join("")}</sheets>${defined ? `<definedNames>${defined}</definedNames>` : ""}</workbook>` },
    { name: "xl/_rels/workbook.xml.rels", text: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${sheets.map((_, i) => `<Relationship Id="rId${i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`).join("")}<Relationship Id="rId${sheets.length + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>` },
    { name: "xl/styles.xml", text: STYLES_XML },
    ...sheets.map((s, i) => ({ name: `xl/worksheets/sheet${i + 1}.xml`, text: sheetXml(s) })),
  ];
  return zip(entries);
}

function widthsFor(rows, max = 60) {
  const w = [];
  for (const r of rows.slice(0, 300)) {
    r.forEach((c, i) => {
      const len = Math.max(...String(c.v ?? "").split("\n").map(l => l.length));
      w[i] = Math.max(w[i] || 8, Math.min(max, len + 2));
    });
  }
  return Array.from(w, x => x || 10);
}

function buildReport(res, ctx) {
  const P = (v, s = 0) => ({ v, s });
  const H = (v) => ({ v, s: S.header });

  const summary = [
    [P("Excel ID comparison", S.title)],
    [],
    [P("Old version", S.label), P(ctx.oldName)],
    [P("New version", S.label), P(ctx.newName)],
    [P("Sheets", S.label), P(`${ctx.oldSheet} / ${ctx.newSheet}`)],
    [P("ID column", S.label), P(res.idName)],
    [P("Ignore extra spaces", S.label), P(ctx.opts.spaces ? "yes" : "no")],
    [P("Ignore upper and lower case", S.label), P(ctx.opts.ignoreCase ? "yes" : "no")],
    [P("Created", S.label), P(ctx.created)],
    [],
    [P("Result", S.label)],
    [P("Changed records", S.changed), P(res.changed.length)],
    [P("Changed values", S.changed), P(res.changed.reduce((n, c) => n + c.diffs.length, 0))],
    [P("New records", S.added), P(res.added.length)],
    [P("Removed records", S.removed), P(res.removed.length)],
    [P("Unchanged records", S.label), P(res.unchanged)],
    [P("Records in old version", S.label), P(res.oldCount)],
    [P("Records in new version", S.label), P(res.newCount)],
  ];
  const notes = warningTexts(res);
  if (notes.length) {
    summary.push([], [P("Notes", S.label)]);
    for (const n of notes) summary.push([P(n)]);
  }
  summary.push([], [P("Sheets in this report", S.label)],
    [P("Changes"), P("Every changed value with its old and new content")],
    [P("New version"), P("The new file with a comparison column; changed values in red, new records in green")],
    [P("Removed"), P("Records that are in the old version only")]);

  const changes = [[H(res.idName), H("Column"), H("Old value"), H("New value")]];
  for (const c of res.changed) {
    for (const d of c.diffs) changes.push([P(c.id), P(d.column), P(d.old), P(d.new, S.changed)]);
  }

  const status = new Map();
  for (const c of res.changed) status.set(c.rec, { label: "Changed", cols: new Set(c.diffs.map(d => d.iNew)) });
  for (const a of res.added) status.set(a.rec, { label: "New" });
  const full = [[H("Comparison"), ...ctx.newT.headers.map(H)]];
  for (const rec of ctx.newT.records) {
    const st = status.get(rec);
    const label = st?.label || (rec.cells[res.nIdx].trim() ? "Unchanged" : "No ID");
    const rowStyle = label === "New" ? S.added : 0;
    full.push([P(label, label === "Changed" ? S.changed : rowStyle),
      ...rec.cells.map((v, i) => P(v, st?.cols?.has(i) ? S.changed : rowStyle))]);
  }

  const removed = [ctx.oldT.headers.map(H)];
  for (const r of res.removed) removed.push(r.rec.cells.map(v => P(v, S.removed)));

  const fullWidths = widthsFor(full, 40);
  return buildXlsx([
    { name: "Summary", rows: summary, widths: [30, 70] },
    { name: "Changes", rows: changes, widths: widthsFor(changes), freeze: true, filter: true },
    { name: "New version", rows: full, widths: fullWidths, freeze: true, filter: true },
    { name: "Removed", rows: removed, widths: widthsFor(removed, 40), freeze: true, filter: true },
  ]);
}

/* ---------- Messages ---------- */

function plural(n, one, many) { return `${n.toLocaleString("en")} ${n === 1 ? one : many}`; }

function examples(list) {
  const shown = list.slice(0, 5).join(", ");
  return list.length > 5 ? `${shown} …` : shown;
}

function warningTexts(res) {
  const out = [];
  if (res.duplicatesOld.length) out.push(`The old version has ${plural(res.duplicatesOld.length, "duplicate ID", "duplicate IDs")} (${examples(res.duplicatesOld)}). Only the first row with each ID was compared.`);
  if (res.duplicatesNew.length) out.push(`The new version has ${plural(res.duplicatesNew.length, "duplicate ID", "duplicate IDs")} (${examples(res.duplicatesNew)}). Only the first row with each ID was compared.`);
  if (res.withoutIdOld) out.push(`${plural(res.withoutIdOld, "row", "rows")} in the old version ${res.withoutIdOld === 1 ? "has" : "have"} no ID and ${res.withoutIdOld === 1 ? "was" : "were"} skipped.`);
  if (res.withoutIdNew) out.push(`${plural(res.withoutIdNew, "row", "rows")} in the new version ${res.withoutIdNew === 1 ? "has" : "have"} no ID and ${res.withoutIdNew === 1 ? "was" : "were"} skipped.`);
  if (res.addedColumns.length) out.push(`Columns only in the new version, not compared: ${res.addedColumns.join(", ")}.`);
  if (res.removedColumns.length) out.push(`Columns only in the old version, not compared: ${res.removedColumns.join(", ")}.`);
  return out;
}

/* ---------- Page ---------- */

const $ = (id) => document.getElementById(id);
const state = { old: null, new: null, result: null, tab: "changed" };

function setStatus(text, kind = "") {
  const el = $("file-status");
  el.textContent = text;
  el.className = "status" + (kind ? " " + kind : "");
}

async function loadFile(which, file) {
  if (!file) return;
  setStatus(`Reading ${file.name} …`);
  try {
    const sheets = await readWorkbook(file);
    state[which] = { name: file.name, sheets, sheetIndex: pickSheet(sheets) };
    $(`name-${which}`).textContent = file.name;
    $(`drop-${which}`).classList.add("loaded");
    setStatus("");
    setupSettings();
  } catch (err) {
    state[which] = null;
    $(`name-${which}`).textContent = "";
    $(`drop-${which}`).classList.remove("loaded");
    setStatus(err.message || String(err), "error");
    $("step-settings").hidden = true;
    $("step-result").hidden = true;
  }
}

function fillSelect(select, options, selected) {
  select.replaceChildren(...options.map((label, i) => {
    const o = document.createElement("option");
    o.value = String(i);
    o.textContent = label;
    o.selected = i === selected;
    return o;
  }));
}

function currentTable(which) {
  const f = state[which];
  return toTable(f.sheets[f.sheetIndex].rows);
}

function setupSettings(keepId = false) {
  if (!state.old || !state.new) return;
  for (const which of ["old", "new"]) {
    const f = state[which];
    $(`sheet-${which}-wrap`).hidden = f.sheets.length < 2;
    fillSelect($(`sheet-${which}`), f.sheets.map(s => s.name), f.sheetIndex);
  }
  const oldT = currentTable("old"), newT = currentTable("new");
  $("step-settings").hidden = false;
  if (!oldT || !newT) {
    setStatus(`The ${!oldT ? "old" : "new"} version contains no data.`, "error");
    $("step-result").hidden = true;
    return;
  }
  const common = newT.headers.filter(h => oldT.headers.includes(h));
  if (!common.length) {
    setStatus("The two files have no column names in common, so they cannot be compared. Check that both files have column names in the first row.", "error");
    $("id-column").replaceChildren();
    $("step-result").hidden = true;
    return;
  }
  setStatus("");
  const sel = $("id-column");
  const previous = keepId ? sel.selectedOptions[0]?.textContent : null;
  const chosen = previous && common.includes(previous) ? previous : guessIdColumn(common, oldT, newT);
  fillSelect(sel, common, common.indexOf(chosen));
  state.common = common;
  run();
}

function run() {
  const oldT = currentTable("old"), newT = currentTable("new");
  if (!oldT || !newT || !state.common) return;
  const idName = state.common[Number($("id-column").value)];
  const opts = { spaces: $("opt-spaces").checked, ignoreCase: $("opt-case").checked };
  state.result = compareTables(oldT, newT, idName, opts);
  state.ctx = {
    oldT, newT, opts,
    oldName: state.old.name, newName: state.new.name,
    oldSheet: state.old.sheets[state.old.sheetIndex].name,
    newSheet: state.new.sheets[state.new.sheetIndex].name,
  };
  renderResult();
}

function el(tag, attrs = {}, ...children) {
  const e = document.createElement(tag);
  for (const [k, v] of Object.entries(attrs)) {
    if (k === "class") e.className = v; else e.setAttribute(k, v);
  }
  for (const c of children) e.append(c);
  return e;
}

function renderResult() {
  const res = state.result;
  $("step-result").hidden = false;
  const values = res.changed.reduce((n, c) => n + c.diffs.length, 0);
  $("summary").replaceChildren(
    count("changed", res.changed.length, res.changed.length === 1 ? "changed record" : "changed records"),
    count("new", res.added.length, res.added.length === 1 ? "new record" : "new records"),
    count("removed", res.removed.length, res.removed.length === 1 ? "removed record" : "removed records"),
    count("", res.unchanged, "unchanged"),
  );
  if (values > res.changed.length) {
    $("summary").firstChild.querySelector("span").textContent += ` (${plural(values, "value", "values")})`;
  }
  $("warnings").replaceChildren(...warningTexts(res).map(t => el("p", { class: "status warn" }, t)));

  const tabs = [
    ["changed", `Changed (${res.changed.length})`],
    ["new", `New (${res.added.length})`],
    ["removed", `Removed (${res.removed.length})`],
  ];
  $("tabs").replaceChildren(...tabs.map(([key, label]) => {
    const b = el("button", { type: "button", role: "tab", "aria-selected": String(state.tab === key) }, label);
    b.addEventListener("click", () => { state.tab = key; renderResult(); });
    return b;
  }));
  renderTable();
}

function count(kind, n, label) {
  return el("div", { class: "count " + kind }, el("b", {}, n.toLocaleString("en")), el("span", {}, label));
}

function valueCell(cls, v) {
  const empty = String(v ?? "").trim() === "";
  return el("td", { class: cls + (empty ? " empty-val" : "") }, empty ? "empty" : v);
}

function renderTable() {
  const res = state.result, ctx = state.ctx;
  const wrap = $("result-table");
  let table, total;
  if (state.tab === "changed") {
    total = res.changed.length;
    table = el("table", {}, el("thead", {}, el("tr", {},
      el("th", {}, res.idName), el("th", {}, "Column"), el("th", {}, "Old value"), el("th", {}, "New value"))));
    const body = el("tbody");
    for (const c of res.changed.slice(0, MAX_ROWS_SHOWN)) {
      c.diffs.forEach((d, i) => {
        body.append(el("tr", i === 0 ? { class: "group-start" } : {},
          el("td", { class: "id" }, i === 0 ? c.id : ""), el("td", {}, d.column),
          valueCell("old", d.old), valueCell("newval", d.new)));
      });
    }
    table.append(body);
  } else {
    const list = state.tab === "new" ? res.added : res.removed;
    const headers = state.tab === "new" ? ctx.newT.headers : ctx.oldT.headers;
    const idIdx = state.tab === "new" ? res.nIdx : res.oIdx;
    total = list.length;
    const order = [idIdx, ...headers.map((_, i) => i).filter(i => i !== idIdx)];
    table = el("table", { class: state.tab === "new" ? "new-rows" : "removed-rows" },
      el("thead", {}, el("tr", {}, ...order.map(i => el("th", {}, headers[i])))));
    const body = el("tbody");
    for (const r of list.slice(0, MAX_ROWS_SHOWN)) {
      body.append(el("tr", {}, ...order.map((i, k) => el("td", k === 0 ? { class: "id" } : {}, r.rec.cells[i]))));
    }
    table.append(body);
  }
  if (total === 0) {
    const what = { changed: "changed", new: "new", removed: "removed" }[state.tab];
    wrap.replaceChildren(el("p", { class: "empty-note" }, `No ${what} records.`));
  } else {
    wrap.replaceChildren(table);
  }
  $("result-note").textContent = total > MAX_ROWS_SHOWN
    ? `Showing the first ${MAX_ROWS_SHOWN.toLocaleString("en")} of ${total.toLocaleString("en")} records. The report contains all of them.`
    : "";
}

function download() {
  const now = new Date();
  const pad = (n) => String(n).padStart(2, "0");
  const date = `${now.getFullYear()}-${pad(now.getMonth() + 1)}-${pad(now.getDate())}`;
  const created = `${date} ${pad(now.getHours())}:${pad(now.getMinutes())}`;
  const blob = buildReport(state.result, { ...state.ctx, created });
  const base = state.new.name.replace(/\.[^.]+$/, "").replace(/[^\p{L}\p{N} ._-]/gu, "").trim() || "file";
  const a = el("a", { href: URL.createObjectURL(blob), download: `comparison ${base} ${date}.xlsx` });
  document.body.append(a);
  a.click();
  setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 1000);
}

function init() {
  for (const which of ["old", "new"]) {
    const input = $(`file-${which}`), drop = $(`drop-${which}`);
    input.addEventListener("change", () => loadFile(which, input.files[0]));
    drop.addEventListener("dragover", (e) => { e.preventDefault(); drop.classList.add("over"); });
    drop.addEventListener("dragleave", () => drop.classList.remove("over"));
    drop.addEventListener("drop", (e) => {
      e.preventDefault();
      drop.classList.remove("over");
      loadFile(which, e.dataTransfer.files[0]);
    });
    $(`sheet-${which}`).addEventListener("change", (e) => {
      state[which].sheetIndex = Number(e.target.value);
      setupSettings(true);
    });
  }
  $("id-column").addEventListener("change", run);
  $("opt-spaces").addEventListener("change", run);
  $("opt-case").addEventListener("change", run);
  $("download").addEventListener("click", download);
}

if (typeof document !== "undefined") init();
