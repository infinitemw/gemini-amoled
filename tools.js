const $ = (id) => document.getElementById(id);
let loadedXlsx = null, lastPickedFiles = [], lastImageFile = null, lastPdfFile = null, lastExcelError = '';
let pyodideInst = null;
const loadedScripts = new Set();

const CDN = {
  pdfjs: 'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.min.js',
  pdfWorker: 'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js',
  pdflib: 'https://cdn.jsdelivr.net/npm/pdf-lib@1.17.1/dist/pdf-lib.min.js',
  jspdf: 'https://cdnjs.cloudflare.com/ajax/libs/jspdf/2.5.1/jspdf.umd.min.js',
  hf: 'https://cdn.jsdelivr.net/npm/hyperformula/dist/hyperformula.full.min.js',
  docx: 'https://cdn.jsdelivr.net/npm/docx@8.5.0/build/index.umd.js',
  mammoth: 'https://cdnjs.cloudflare.com/ajax/libs/mammoth/1.13.1/mammoth.browser.min.js',
  pptx: 'https://cdn.jsdelivr.net/npm/pptxgenjs@3.12.0/dist/pptxgen.bundle.js',
  mermaid: 'https://cdn.jsdelivr.net/npm/mermaid@11/dist/mermaid.min.js',
  yaml: 'https://cdn.jsdelivr.net/npm/js-yaml@4.1.0/dist/js-yaml.min.js',
  qr: 'https://cdnjs.cloudflare.com/ajax/libs/qrcodejs/1.0.0/qrcode.min.js',
  diff: 'https://cdnjs.cloudflare.com/ajax/libs/jsdiff/5.1.0/diff.min.js',
  hljs: 'https://cdnjs.cloudflare.com/ajax/libs/highlight.js/11.9.0/highlight.min.js',
  sql: 'https://cdnjs.cloudflare.com/ajax/libs/sql.js/1.6.2/sql-wasm.js',
  ocr: 'https://cdn.jsdelivr.net/npm/tesseract.js@5/dist/tesseract.min.js',
  py: 'https://cdn.jsdelivr.net/pyodide/v0.27.4/full/pyodide.js'
};

function loadScriptOnce(url) {
  if (loadedScripts.has(url)) return Promise.resolve();
  return new Promise((res, rej) => {
    const s = document.createElement('script');
    s.src = url;
    s.onload = () => { loadedScripts.add(url); res(); };
    s.onerror = () => rej(new Error('Failed to load ' + url));
    document.head.appendChild(s);
  });
}

const LOGIC_AND_PROTOCOL = `---
[Reasoning & Output Protocol]
1. Adaptive Top-Down Reasoning (Whole -> Details):
- For simple/casual questions, answer concisely without fluff.
- For technical, coding, math/accounting, or file-editing tasks: FIRST inspect the entire structure, global constraints, hidden columns/rows, print areas, RTL/LTR direction, formulas, and edge cases; plan the architecture cleanly; then verify the final output end-to-end.
2. Output Format:
- Excel (.xlsx) edits/creation: put complete browser JavaScript inside a \`\`\`exceljs block using pre-loaded variables: workbook, ExcelJS, ws (sheet 1), copyColumnsBlock(ws, fromCol, toCol, fromRow, toRow, destStartCol), unhideCols(ws, fromCol, toCol). No import/require/fs/writeFile.
- CRITICAL Excel A4 Print / PDF Rules:
  1. ALWAYS use Portrait A4 (paperSize: 9, orientation: 'portrait') unless asked for Landscape.
  2. Clear ws.pageSetup.scale (undefined), set fitToPage: true, fitToWidth: 1, fitToHeight: 0 (set 1 ONLY for short single-page sheets <=45 rows), horizontalCentered: true, margins: { left: 0.15, right: 0.15, top: 0.2, bottom: 0.2, header: 0.08, footer: 0.1 }.
  3. DO NOT insert manual addPageBreak() inside multi-section sheets unless separating an embedded image/standalone sheet.
  4. Keep columns wide enough so single Persian words and large numbers NEVER wrap mid-word, and set exact ws.pageSetup.printArea.
- Multi-file projects (for Termux unzip): wrap each file strictly as:
=== FILE: relative/path/to/file.ext ===
<full file content>
=== END FILE ===
- Interactive web tools/charts: put a complete self-contained \`\`\`html block (or \`\`\`mermaid for diagrams).
- Word/PowerPoint: output clean structured Markdown (or \`\`\`docxjs / \`\`\`pptxgen code).`;

function showToast(msg) {
  const t = $('toast'); t.textContent = msg; t.classList.remove('hidden');
  clearTimeout(showToast._t); showToast._t = setTimeout(() => t.classList.add('hidden'), 2600);
}
function downloadBlob(blob, filename) {
  const url = URL.createObjectURL(blob), a = document.createElement('a');
  a.href = url; a.download = filename; a.click();
  setTimeout(() => URL.revokeObjectURL(url), 1200);
}
function bufToBase64(buf) {
  const bytes = new Uint8Array(buf);
  let bin = '';
  for (let i = 0; i < bytes.length; i += 8192) bin += String.fromCharCode(...bytes.subarray(i, i + 8192));
  return btoa(bin);
}
function argbToCss(argb, fallback) {
  if (!argb || typeof argb !== 'string') return fallback;
  if (argb.length === 8) return argb.startsWith('00') ? fallback : '#' + argb.slice(2);
  return argb.length === 6 ? '#' + argb : fallback;
}
function colToNum(letter) {
  let n = 0;
  for (const ch of letter.toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64);
  return n;
}
function numToCol(n) {
  let s = '';
  while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); }
  return s;
}
function shiftFormulaCols(formula, colOffset) {
  return formula.replace(/(\$?)([A-Z]{1,3})(\$?\d+)/g, (m, d1, col, row) => d1 === '$' ? m : numToCol(Math.max(1, colToNum(col) + colOffset)) + row);
}
function unhideCols(ws, fromCol, toCol) {
  const s = typeof fromCol === 'string' ? colToNum(fromCol) : fromCol, e = typeof toCol === 'string' ? colToNum(toCol) : toCol;
  for (let c = s; c <= e; c++) ws.getColumn(c).hidden = false;
}
function copyColumnsBlock(ws, fromCol, toCol, fromRow, toRow, destStartCol) {
  const sCol = typeof fromCol === 'string' ? colToNum(fromCol) : fromCol, eCol = typeof toCol === 'string' ? colToNum(toCol) : toCol, dCol = typeof destStartCol === 'string' ? colToNum(destStartCol) : destStartCol, offset = dCol - sCol;
  for (let c = sCol; c <= eCol; c++) { const dc = ws.getColumn(c + offset); dc.hidden = false; dc.width = ws.getColumn(c).width || 14; }
  for (let r = fromRow; r <= toRow; r++) {
    const srcRow = ws.getRow(r); srcRow.hidden = false;
    for (let c = sCol; c <= eCol; c++) {
      const sc = srcRow.getCell(c), dc = srcRow.getCell(c + offset);
      if (sc.style) dc.style = JSON.parse(JSON.stringify(sc.style));
      if (sc.value && typeof sc.value === 'object' && sc.value.formula) dc.value = { formula: shiftFormulaCols(sc.value.formula, offset) };
      else dc.value = sc.value;
    }
  }
  for (const m of [...(ws.model?.merges || [])]) {
    const mt = m.match(/^([A-Z]+)(\d+):([A-Z]+)(\d+)$/); if (!mt) continue;
    const c1 = colToNum(mt[1]), r1 = +mt[2], c2 = colToNum(mt[3]), r2 = +mt[4];
    if (c1 >= sCol && c2 <= eCol && r1 >= fromRow && r2 <= toRow) {
      const nr = `${numToCol(c1 + offset)}${r1}:${numToCol(c2 + offset)}${r2}`;
      try { ws.unMergeCells(nr); } catch {}
      try { ws.mergeCells(nr); } catch {}
    }
  }
}
function resolveCellFormula(ws, cell) {
  const v = cell.value;
  if (!v || typeof v !== 'object') return null;
  if (typeof v.formula === 'string' && v.formula) return { formula: v.formula, result: v.result };
  if (typeof v.sharedFormula === 'string' && v.sharedFormula) {
    let f = '';
    try {
      const master = ws.getCell(v.sharedFormula), mf = master?.value?.formula;
      if (mf) {
        const dr = cell.row - master.row, dc = cell.col - master.col;
        f = mf.replace(/"[^"]*"|(\$?)([A-Z]{1,3})(\$?)(\d+)/g, (m, cA, col, rA, row) => {
          if (m.startsWith('"')) return m;
          const nc = cA ? col : numToCol(Math.max(1, colToNum(col) + dc));
          const nr = rA ? row : Math.max(1, +row + dr);
          return `${cA}${nc}${rA}${nr}`;
        });
      }
    } catch {}
    return { formula: f || 'SHARED', result: v.result };
  }
  return null;
}

async function inspectXlsx(buf, fileName) {
  let out = `[FILE TYPE: Excel .xlsx | Name: ${fileName}]\n`;
  if (!window.ExcelJS) {
    const wb2 = window.XLSX.read(buf, { type: 'array' });
    wb2.SheetNames.forEach((n) => { out += `\n--- Sheet: ${n} ---\n${window.XLSX.utils.sheet_to_csv(wb2.Sheets[n])}\n`; });
    return out;
  }
  const wb = new window.ExcelJS.Workbook();
  await wb.xlsx.load(buf.slice(0));
  out += `TotalSheets: ${wb.worksheets.length}\n`;
  for (let idx = 0; idx < wb.worksheets.length; idx++) {
    const ws = wb.worksheets[idx], v0 = ws.views?.[0] || {}, ps = ws.pageSetup || {}, mg = ps.margins || {};
    out += `\n=== Sheet ${idx + 1}: "${ws.name}" (rows:${ws.rowCount}, cols:${ws.columnCount}, RTL:${!!v0.rightToLeft}, gridLines:${v0.showGridLines !== false}, freeze:${v0.xSplit || 0}x${v0.ySplit || 0}) ===\n`;
    out += `PageSetup: paper=${ps.paperSize || 'auto'}, orient=${ps.orientation || 'auto'}, fitToPage=${!!ps.fitToPage}, fitW=${ps.fitToWidth ?? '-'}, fitH=${ps.fitToHeight ?? '-'}, scale=${ps.scale ?? '-'}, printArea=${ps.printArea || 'none'}, margins=${mg.left ?? '-'}/${mg.right ?? '-'}/${mg.top ?? '-'}/${mg.bottom ?? '-'}\n`;
    const hiddenCols = [], widths = [];
    for (let c = 1; c <= 60; c++) {
      const col = ws.getColumn(c);
      if (col.hidden) hiddenCols.push(col.letter);
      if (c <= Math.max(ws.columnCount || 16, 26)) widths.push(`${col.letter}:${Math.round(col.width || 9)}${col.hidden ? '(H)' : ''}`);
    }
    if (hiddenCols.length) out += `HIDDEN_COLUMNS (1..60): ${hiddenCols.join(', ')}\n`;
    out += `ColWidths: ${widths.join(', ')}\n`;
    const hiddenRows = [];
    for (let r = 1; r <= Math.min(ws.rowCount, 1500); r++) if (ws.getRow(r).hidden) hiddenRows.push(r);
    if (hiddenRows.length) out += `HIDDEN_ROWS: ${hiddenRows.join(', ')}\n`;
    try {
      const imgs = typeof ws.getImages === 'function' ? ws.getImages() : [];
      if (imgs.length) {
        const locs = imgs.map((im, ii) => {
          const tl = im.range?.tl || {}, br = im.range?.br || {};
          return `Img${ii + 1}:${numToCol(Math.floor(tl.nativeCol ?? tl.col ?? 0) + 1)}${Math.floor(tl.nativeRow ?? tl.row ?? 0) + 1}:${numToCol(Math.floor(br.nativeCol ?? br.col ?? 0) + 1)}${Math.floor(br.nativeRow ?? br.row ?? 0) + 1}`;
        });
        out += `EmbeddedImages: ${locs.join(', ')}\n`;
      }
    } catch {}
    const merges = ws.model?.merges || [];
    if (merges.length) out += `Merges (${merges.length}): ${merges.join(', ')}\n`;
    const fonts = new Set(), fmts = new Set(), maxR = Math.min(ws.rowCount, 1500), maxC = Math.min(ws.columnCount || 26, 40);
    for (let r = 1; r <= maxR; r++) {
      const row = ws.getRow(r), cells = [];
      for (let c = 1; c <= maxC; c++) {
        const cell = row.getCell(c);
        if (cell.master && cell.master.address !== cell.address) continue;
        if (cell.font?.name) fonts.add(`${cell.font.name} ${cell.font.size || ''}pt${cell.font.bold ? ' B' : ''}`);
        if (cell.numFmt && cell.numFmt !== 'General') fmts.add(cell.numFmt);
        const v = cell.value;
        if (v !== null && v !== undefined && v !== '') {
          let s = '';
          const rf = resolveCellFormula(ws, cell);
          if (rf) s = `=${rf.formula}(${rf.result ?? ''})`;
          else if (typeof v === 'object' && Array.isArray(v.richText)) s = v.richText.map((t) => t.text || '').join('');
          else if (typeof v === 'object') s = String(v.text ?? v.result ?? '');
          else s = String(v);
          const meta = [];
          if (cell.fill?.fgColor?.argb && cell.fill.fgColor.argb !== 'FFFFFFFF') meta.push(`bg:${cell.fill.fgColor.argb}`);
          if (cell.font?.bold) meta.push('B');
          if (cell.alignment?.wrapText) meta.push('w');
          if (cell.border?.top || cell.border?.left) meta.push('b');
          cells.push(`${cell.address}:${s}${meta.length ? `[${meta.join(',')}]` : ''}`);
        }
      }
      if (cells.length) out += `R${r}${row.height ? `(h:${Math.round(row.height)})` : ''}: ${cells.join(' | ')}\n`;
    }
    if (fonts.size) out += `FontsUsed: ${[...fonts].slice(0, 12).join(' | ')}\n`;
    if (fmts.size) out += `NumberFormats: ${[...fmts].slice(0, 12).join(' | ')}\n`;
  }
  return out;
}

async function inspectArchive(buf, fileName, pathFilter) {
  if (!window.JSZip) return 'JSZip not loaded.';
  const zip = await window.JSZip.loadAsync(buf), entries = Object.values(zip.files).filter((f) => !f.dir);
  let out = `[ARCHIVE: ${fileName} | Total files: ${entries.length}]\nFile Tree:\n` + entries.slice(0, 260).map((f) => `- ${f.name}`).join('\n') + (entries.length > 260 ? `\n...(+${entries.length - 260} more)` : '') + '\n\n';
  const textExts = /\.(txt|md|json|properties|gradle|kts|kt|java|js|ts|jsx|tsx|html|css|scss|svg|yml|yaml|sh|sql|csv|version|xml|pro|cfg|ini)$/i;
  let budget = 140000;
  for (const entry of entries) {
    if (pathFilter && !entry.name.toLowerCase().includes(pathFilter.toLowerCase())) continue;
    if (!textExts.test(entry.name) && !entry.name.startsWith('META-INF/')) continue;
    if (budget <= 0) break;
    const u8 = await entry.async('uint8array');
    if (u8.slice(0, 800).includes(0)) { out += `--- ${entry.name}: [Compiled Binary (${u8.length} bytes)] ---\n`; continue; }
    const str = new TextDecoder('utf-8', { fatal: false }).decode(u8).slice(0, 25000);
    const block = `=== FILE: ${entry.name} ===\n${str}\n=== END FILE ===\n\n`;
    out += block; budget -= block.length;
  }
  return out;
}

async function inspectDocx(buf, fileName) {
  await loadScriptOnce(CDN.mammoth);
  const res = await window.mammoth.extractRawText({ arrayBuffer: buf });
  return `[WORD .docx: ${fileName}]\n${res.value.slice(0, 140000)}\n`;
}

async function inspectSqlite(buf, fileName) {
  showToast('Loading SQLite engine...');
  await loadScriptOnce(CDN.sql);
  const SQL = await window.initSqlJs({ locateFile: (f) => `https://cdnjs.cloudflare.com/ajax/libs/sql.js/1.6.2/${f}` });
  const db = new SQL.Database(new Uint8Array(buf));
  let out = `[SQLITE DATABASE: ${fileName}]\n`;
  const tbls = db.exec("SELECT name, sql FROM sqlite_master WHERE type='table'");
  if (!tbls.length) { db.close(); return out + '(No tables)\n'; }
  for (const row of tbls[0].values) {
    const name = row[0], ddl = row[1];
    out += `\n=== Table: ${name} ===\nSchema: ${ddl}\n`;
    try {
      const res = db.exec(`SELECT * FROM "${String(name).replace(/"/g, '""')}" LIMIT 40`);
      if (res.length) { out += res[0].columns.join(' | ') + '\n'; res[0].values.forEach((r) => { out += r.join(' | ') + '\n'; }); }
    } catch {}
  }
  db.close();
  return out.slice(0, 140000);
}

async function inspectPdf(buf, fileName) {
  await loadScriptOnce(CDN.pdfjs);
  window.pdfjsLib.GlobalWorkerOptions.workerSrc = CDN.pdfWorker;
  const pdf = await window.pdfjsLib.getDocument({ data: new Uint8Array(buf) }).promise;
  let out = `[PDF: ${fileName} | Pages: ${pdf.numPages}]\n`;
  for (let p = 1; p <= Math.min(pdf.numPages, 60); p++) {
    const tc = await (await pdf.getPage(p)).getTextContent();
    out += `\n--- Page ${p} ---\n${tc.items.map((i) => i.str).join(' ').replace(/\s+/g, ' ').trim()}\n`;
  }
  return out;
}

async function runInspect(files) {
  lastPickedFiles = Array.from(files);
  const filter = $('zipFilterInput').value.trim(), badges = $('inspectBadges');
  badges.innerHTML = ''; badges.classList.remove('hidden');
  $('zipFilterWrap').classList.add('hidden'); $('quickMediaActions').classList.add('hidden');
  ['quickImgOcrBtn', 'quickImgPdfBtn', 'quickImgCompressBtn', 'quickPdfPptxBtn'].forEach((id) => $(id).classList.add('hidden'));
  lastImageFile = null; lastPdfFile = null;

  let combined = '';
  for (const file of lastPickedFiles) {
    const ext = file.name.split('.').pop().toLowerCase();
    const pill = document.createElement('span'); pill.className = 'pill'; pill.textContent = `${file.name} (${(file.size / 1024).toFixed(1)} KB)`;
    badges.appendChild(pill);
    if (ext === 'xlsx') {
      const buf = await file.arrayBuffer();
      loadedXlsx = { name: file.name, buffer: buf.slice(0) };
      $('baseXlsxStatus').textContent = `Base: ${file.name}`;
      combined += await inspectXlsx(buf, file.name) + '\n';
    } else if (['xls', 'ods', 'csv'].includes(ext)) {
      const buf = await file.arrayBuffer(), wb = window.XLSX.read(buf, { type: 'array' });
      combined += `[Spreadsheet: ${file.name}]\n`;
      wb.SheetNames.forEach((n) => { combined += `--- ${n} ---\n${window.XLSX.utils.sheet_to_csv(wb.Sheets[n])}\n`; });
    } else if (ext === 'docx') {
      combined += await inspectDocx(await file.arrayBuffer(), file.name) + '\n';
    } else if (['db', 'sqlite', 'sqlite3'].includes(ext)) {
      combined += await inspectSqlite(await file.arrayBuffer(), file.name) + '\n';
    } else if (['apk', 'zip', 'aab', 'jar'].includes(ext)) {
      $('zipFilterWrap').classList.remove('hidden');
      combined += await inspectArchive(await file.arrayBuffer(), file.name, filter) + '\n';
    } else if (ext === 'pdf') {
      lastPdfFile = file; $('quickMediaActions').classList.remove('hidden'); $('quickPdfPptxBtn').classList.remove('hidden');
      combined += await inspectPdf(await file.arrayBuffer(), file.name) + '\n';
    } else if (file.type.startsWith('image/')) {
      lastImageFile = file; $('quickMediaActions').classList.remove('hidden');
      ['quickImgOcrBtn', 'quickImgPdfBtn', 'quickImgCompressBtn'].forEach((id) => $(id).classList.remove('hidden'));
      const dims = await new Promise((res) => { const img = new Image(), u = URL.createObjectURL(file); img.onload = () => { URL.revokeObjectURL(u); res(`${img.naturalWidth}x${img.naturalHeight}`); }; img.onerror = () => res('unknown'); img.src = u; });
      combined += `[Image: ${file.name} | ${dims} | ${(file.size / 1024).toFixed(1)} KB — attach image directly in AI Studio or tap OCR above]\n`;
    } else {
      combined += `=== FILE: ${file.name} ===\n${(await file.text()).slice(0, 120000)}\n=== END FILE ===\n\n`;
    }
  }
  updateInspectBox(combined);
}

function updateInspectBox(rawBody) {
  updateInspectBox._raw = rawBody;
  const finalTxt = $('includeLogicToggle').checked ? (rawBody.trim() + '\n\n' + LOGIC_AND_PROTOCOL) : rawBody.trim();
  $('inspectOutput').value = finalTxt;
  $('inspectStats').textContent = `${finalTxt.length.toLocaleString()} chars (~${Math.round(finalTxt.length / 3.8).toLocaleString()} tokens)`;
}

function parseProjectFiles(text) {
  const files = [], used = new Set();
  const addFile = (path, content) => {
    let p = path.trim().replace(/^\/+/, '').replace(/[`*"':]/g, '');
    if (!p) return;
    let c = content.replace(/^\s*```[\w-]*\r?\n/, '').replace(/\r?\n```\s*$/, '');
    while (used.has(p)) p = 'dup-' + p;
    used.add(p); files.push({ path: p, content: c });
  };
  const markerRe = /===\s*FILE:\s*([^\n=]+?)\s*===\r?\n([\s\S]*?)(?=(?:\r?\n===\s*END FILE\s*===|\r?\n===\s*FILE:|$))/g;
  let m;
  while ((m = markerRe.exec(text)) !== null) addFile(m[1], m[2]);
  if (!files.length) {
    const codeRe = /(?:^|\n)(?:[*#`\s]*([\w./-]+\.[a-z0-9]{1,8})[*`:\s]*\n)?```([\w-]*)\r?\n([\s\S]*?)```/gi;
    let idx = 0;
    while ((m = codeRe.exec(text)) !== null) {
      idx++; let path = m[1] || ''; const lang = (m[2] || 'txt').toLowerCase(), body = m[3] || '';
      if (!path) {
        const cm = (body.split('\n')[0] || '').match(/^(?:\/\/|#|<!--|\/\*)\s*([\w./-]+\.[a-z0-9]{1,8})/i);
        if (cm) path = cm[1];
      }
      if (!path) path = `file-${idx}.${({ python:'py', javascript:'js', typescript:'ts', kotlin:'kt', markdown:'md', exceljs:'js' }[lang] || lang)}`;
      addFile(path, body);
    }
  }
  return files;
}

function extractCodeByLang(text, langs) {
  const re = /```([\w-]*)\r?\n([\s\S]*?)```/gi;
  let m, fallback = '';
  while ((m = re.exec(text)) !== null) {
    const l = (m[1] || '').toLowerCase();
    if (langs.includes(l)) return m[2];
    if (!fallback && (l === 'js' || l === 'javascript')) fallback = m[2];
  }
  if (langs.includes('exceljs') && /(workbook|ExcelJS|copyColumnsBlock|unhideCols|getWorksheet|getCell|getColumn)\b/.test(text)) return text;
  return fallback;
}

function analyzeBuildText() {
  const txt = $('buildInput').value, proj = parseProjectFiles(txt);
  const hasExcel = !!extractCodeByLang(txt, ['exceljs']), hasTables = /^\s*\|.+\|\s*$/m.test(txt), hasMermaid = /```mermaid/i.test(txt);
  const tags = [];
  if (hasExcel) tags.push('ExcelJS script');
  if (proj.length) tags.push(`${proj.length} file(s) for ZIP`);
  if (hasTables) tags.push('Markdown table(s)');
  if (hasMermaid) tags.push('Mermaid diagram');
  $('buildDetected').textContent = tags.length ? 'Detected: ' + tags.join(' · ') : 'Paste AI Studio response below';
  $('zipFilesList').innerHTML = proj.length ? proj.map((f) => `• ${f.path} (${f.content.length} chars)`).join('<br>') : '';
}

async function buildZipBundle() {
  if (!window.JSZip) return showToast('JSZip not loaded');
  const files = parseProjectFiles($('buildInput').value);
  if (!files.length) return showToast('No files or code blocks detected');
  const zip = new window.JSZip();
  files.forEach((f) => zip.file(f.path, f.content));
  let zipName = $('zipNameInput').value.trim() || 'Project.zip';
  if (!zipName.endsWith('.zip')) zipName += '.zip';
  localStorage.setItem('tools_last_zipname', zipName);
  downloadBlob(await zip.generateAsync({ type: 'blob' }), zipName);
  $('termuxCmdWrap').classList.remove('hidden');
  $('termuxCmdBox').textContent = `unzip -o ~/storage/downloads/${zipName} && git add -A && git commit -m "update" && git push`;
  showToast(`Downloaded ${zipName} (${files.length} files)`);
}

async function runExcelScript() {
  if (!window.ExcelJS) return showToast('ExcelJS not loaded');
  let code = extractCodeByLang($('buildInput').value, ['exceljs', 'js', 'javascript']);
  if (!code) return showToast('No exceljs or js code block found');
  code = code.replace(/^\s*(?:import|const|let|var)\s+.*(?:require\(['"]exceljs['"]\)|from\s+['"]exceljs['"]).*;?\s*$/gm, '');
  $('excelErrorBox').classList.add('hidden');
  try {
    const wb = new window.ExcelJS.Workbook();
    if (loadedXlsx?.buffer) await wb.xlsx.load(loadedXlsx.buffer.slice(0));
    const AsyncFn = Object.getPrototypeOf(async function () {}).constructor;
    const customName = await (new AsyncFn('workbook', 'ExcelJS', 'ws', 'copyColumnsBlock', 'unhideCols', `{\n${code}\n}`))(wb, window.ExcelJS, wb.worksheets[0], copyColumnsBlock, unhideCols);
    wb.worksheets.forEach((s) => { if (s.pageSetup?.fitToPage && s.properties) s.properties.outlineProperties = undefined; });
    const outBuf = await wb.xlsx.writeBuffer();
    const base = loadedXlsx?.name ? loadedXlsx.name.replace(/\.xlsx$/i, '-edited.xlsx') : `output-${Date.now()}.xlsx`;
    const fileName = (typeof customName === 'string' && customName.trim()) ? (customName.endsWith('.xlsx') ? customName.trim() : customName.trim() + '.xlsx') : base;
    downloadBlob(new Blob([outBuf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }), fileName);
    showToast(`Downloaded ${fileName}`);
  } catch (err) {
    lastExcelError = err.message;
    $('excelErrorText').textContent = 'ExcelJS Error: ' + err.message;
    $('excelErrorBox').classList.remove('hidden');
  }
}

async function excelToPdfPrint() {
  if (!window.ExcelJS) return showToast('ExcelJS not loaded');
  let code = extractCodeByLang($('buildInput').value, ['exceljs', 'js', 'javascript']);
  if (!loadedXlsx?.buffer && !code) return showToast('Load an .xlsx file or paste an ExcelJS script first');
  $('excelErrorBox').classList.add('hidden');
  try {
    if (!window.HyperFormula) await loadScriptOnce(CDN.hf).catch(() => {});
    const wb = new window.ExcelJS.Workbook();
    if (loadedXlsx?.buffer) await wb.xlsx.load(loadedXlsx.buffer.slice(0));
    if (code) {
      code = code.replace(/^\s*(?:import|const|let|var)\s+.*(?:require\(['"]exceljs['"]\)|from\s+['"]exceljs['"]).*;?\s*$/gm, '');
      const AsyncFn = Object.getPrototypeOf(async function () {}).constructor;
      await (new AsyncFn('workbook', 'ExcelJS', 'ws', 'copyColumnsBlock', 'unhideCols', `{\n${code}\n}`))(wb, window.ExcelJS, wb.worksheets[0], copyColumnsBlock, unhideCols);
    }
    let hf = null;
    if (window.HyperFormula) {
      try {
        const sheetsData = {};
        wb.worksheets.forEach((ws) => {
          const rows = [];
          for (let r = 1; r <= Math.min(ws.rowCount || 1, 800); r++) {
            const row = [];
            for (let c = 1; c <= Math.min(ws.columnCount || 1, 50); c++) {
              const cell = ws.getRow(r).getCell(c), rf = resolveCellFormula(ws, cell);
              if (rf && rf.formula && rf.formula !== 'SHARED') row.push('=' + rf.formula);
              else if (cell.value && typeof cell.value === 'object' && Array.isArray(cell.value.richText)) row.push(cell.value.richText.map((t) => t.text || '').join(''));
              else if (cell.value && typeof cell.value === 'object') row.push(cell.value.result ?? cell.value.text ?? null);
              else row.push(cell.value ?? null);
            }
            rows.push(row);
          }
          sheetsData[ws.name] = rows;
        });
        hf = window.HyperFormula.buildFromSheets(sheetsData, { licenseKey: 'gpl-v3' });
      } catch {}
    }

    let landCount = 0, portCount = 0;
    wb.worksheets.forEach((ws) => { if (ws.pageSetup?.orientation === 'landscape') landCount++; else portCount++; });
    const mainOrient = landCount > portCount ? 'landscape' : 'portrait';
    let pgStyle = $('xlDynamicPage') || Object.assign(document.head.appendChild(document.createElement('style')), { id: 'xlDynamicPage' });
    pgStyle.textContent = `@media print { @page { size: A4 ${mainOrient}; margin: 4mm; } }`;

    let html = '';
    wb.worksheets.forEach((ws, sIdx) => {
      const isRTL = !!ws.views?.[0]?.rightToLeft, orient = ws.pageSetup?.orientation === 'landscape' ? 'landscape' : (ws.pageSetup?.orientation === 'portrait' ? 'portrait' : mainOrient);
      let minR = 1, minC = 1, maxR = 1, maxC = 1;
      const paMatch = /^([A-Z]+)(\d+):([A-Z]+)(\d+)$/i.exec((ws.pageSetup?.printArea || '').split(',')[0].trim());
      if (paMatch) { minC = colToNum(paMatch[1]); minR = +paMatch[2]; maxC = colToNum(paMatch[3]); maxR = +paMatch[4]; }
      else {
        minR = ws.rowCount || 1; minC = ws.columnCount || 1; let found = false;
        for (let r = 1; r <= ws.rowCount; r++) {
          if (ws.getRow(r).hidden) continue;
          for (let c = 1; c <= Math.min(ws.columnCount || 26, 40); c++) {
            const v = ws.getRow(r).getCell(c).value;
            if (!ws.getColumn(c).hidden && v !== null && v !== undefined && v !== '') {
              found = true; if (r < minR) minR = r; if (c < minC) minC = c; if (r > maxR) maxR = r; if (c > maxC) maxC = c;
            }
          }
        }
        if (!found) { minR = 1; minC = 1; }
      }

      const imgsList = [];
      try {
        (ws.getImages ? ws.getImages() : []).forEach((im) => {
          const r1 = Math.floor(im.range?.tl?.nativeRow ?? im.range?.tl?.row ?? 0) + 1;
          const c1 = Math.floor(im.range?.tl?.nativeCol ?? im.range?.tl?.col ?? 0) + 1;
          const r2 = Math.ceil(im.range?.br?.nativeRow ?? im.range?.br?.row ?? r1) + 1;
          const c2 = Math.ceil(im.range?.br?.nativeCol ?? im.range?.br?.col ?? c1) + 1;
          const imgObj = wb.getImage(im.imageId);
          if (!imgObj?.buffer) return;
          imgsList.push({ r1, c1, r2, c2, src: `data:${imgObj.extension === 'png' ? 'image/png' : 'image/jpeg'};base64,${bufToBase64(imgObj.buffer)}` });
          if (r2 > maxR) maxR = r2;
        });
      } catch {}

      const imgStarts = new Map(), imgSkip = new Set(), fullImgAtRow = new Map();
      imgsList.forEach((im) => {
        let sideData = false;
        for (let r = im.r1; r <= Math.min(im.r2, maxR); r++) {
          for (let c = minC; c <= maxC; c++) {
            if (c >= im.c1 && c <= im.c2) continue;
            const v = ws.getRow(r).getCell(c).value;
            if (v !== null && v !== undefined && String(v).trim() !== '') { sideData = true; break; }
          }
          if (sideData) break;
        }
        if (sideData && im.c1 >= minC && im.c2 <= maxC) {
          imgStarts.set(`${im.r1}:${im.c1}`, im);
          for (let rr = im.r1; rr <= im.r2; rr++) for (let cc = im.c1; cc <= im.c2; cc++) if (rr !== im.r1 || cc !== im.c1) imgSkip.add(`${rr}:${cc}`);
        } else {
          if (!fullImgAtRow.has(im.r1)) fullImgAtRow.set(im.r1, []);
          fullImgAtRow.get(im.r1).push(im.src);
        }
      });

      while (maxR > minR && !fullImgAtRow.has(maxR) && !imgsList.some((im) => im.r2 >= maxR)) {
        let hasV = false;
        for (let c = minC; c <= maxC; c++) { const v = ws.getRow(maxR).getCell(c).value; if (v !== null && v !== undefined && String(v).trim() !== '') { hasV = true; break; } }
        if (hasV) break; maxR--;
      }

      const mergeMap = new Map(), skipSet = new Set(imgSkip);
      (ws.model?.merges || []).forEach((m) => {
        const mt = m.match(/^([A-Z]+)(\d+):([A-Z]+)(\d+)$/); if (!mt) return;
        const c1 = colToNum(mt[1]), r1 = +mt[2], c2 = colToNum(mt[3]), r2 = +mt[4];
        if (r2 < minR || r1 > maxR || c2 < minC || c1 > maxC) return;
        const sr1 = Math.max(r1, minR), sc1 = Math.max(c1, minC), er2 = Math.min(r2, maxR), ec2 = Math.min(c2, maxC);
        if (!imgSkip.has(`${sr1}:${sc1}`)) mergeMap.set(`${sr1}:${sc1}`, { rs: er2 - sr1 + 1, cs: ec2 - sc1 + 1 });
        for (let rr = sr1; rr <= er2; rr++) for (let cc = sc1; cc <= ec2; cc++) if (rr !== sr1 || cc !== sc1) skipSet.add(`${rr}:${cc}`);
      });

      const visibleCols = []; let totalW = 0;
      for (let c = minC; c <= maxC; c++) { if (ws.getColumn(c).hidden) continue; const w = ws.getColumn(c).width || 10; visibleCols.push({ c, w }); totalW += w; }
      if (!visibleCols.length) return;
      let scale = Math.min(1.12, (orient === 'landscape' ? 1090 : 760) / Math.max(200, totalW * 7.6));
      if (ws.pageSetup?.fitToPage && ws.pageSetup?.fitToHeight >= 1) {
        let estH = 0;
        for (let r = minR; r <= maxR; r++) {
          if (!ws.getRow(r).hidden) estH += (ws.getRow(r).height || 18) * 1.33 * scale;
          if (fullImgAtRow.has(r)) estH += fullImgAtRow.get(r).length * 260;
        }
        const targetH = (orient === 'landscape' ? 720 : 1040) * ws.pageSetup.fitToHeight;
        if (estH > targetH) scale *= (targetH / estH) * 0.94;
      }

      const rowHasContent = (r) => {
        if (fullImgAtRow.has(r)) return true;
        for (const vc of visibleCols) {
          if (imgStarts.has(`${r}:${vc.c}`)) return true;
          const v = ws.getRow(r).getCell(vc.c).value;
          if (v !== null && v !== undefined && String(v).trim() !== '') return true;
        }
        return false;
      };

      const blocks = []; let curBlock = [];
      for (let r = minR; r <= maxR; r++) {
        const ro = ws.getRow(r);
        if (ro.hidden && !fullImgAtRow.has(r)) continue;
        if (rowHasContent(r)) curBlock.push(r);
        else { if (curBlock.length) { blocks.push(curBlock); curBlock = []; } blocks.push([r]); }
      }
      if (curBlock.length) blocks.push(curBlock);

      html += `<div style="${sIdx > 0 ? 'break-before:page;page-break-before:always;' : ''}"><table class="xl-sheet" dir="${isRTL ? 'rtl' : 'ltr'}"><colgroup>`;
      visibleCols.forEach((vc) => { html += `<col style="width:${((vc.w / (totalW || 1)) * 100).toFixed(2)}%">`; });
      html += `</colgroup>`;

      blocks.forEach((blk) => {
        const keepTogether = blk.length > 1 && blk.length <= 16 && !blk.some((r) => fullImgAtRow.has(r));
        html += `<tbody${keepTogether ? ' style="break-inside:avoid;page-break-inside:avoid;"' : ''}>`;
        blk.forEach((r) => {
          const rowObj = ws.getRow(r);
          if (fullImgAtRow.has(r)) fullImgAtRow.get(r).forEach((src) => { html += `<tr style="break-inside:avoid;"><td colspan="${visibleCols.length}" class="xl-img-wrap"><img src="${src}"></td></tr>`; });
          if (rowObj.hidden) return;
          const trStyle = rowObj.height ? `height:${(rowObj.height * 1.33 * scale).toFixed(1)}px;` : '';
          html += `<tr style="${trStyle}break-inside:avoid;">`;
          for (const vc of visibleCols) {
            const c = vc.c, sideIm = imgStarts.get(`${r}:${c}`);
            if (sideIm) {
              const rs = sideIm.r2 - sideIm.r1 + 1, cs = visibleCols.filter((x) => x.c >= sideIm.c1 && x.c <= sideIm.c2).length;
              html += `<td rowspan="${rs}" colspan="${cs}" class="xl-img-wrap" style="vertical-align:top;"><img src="${sideIm.src}" style="max-height:110mm;"></td>`;
              continue;
            }
            if (skipSet.has(`${r}:${c}`)) continue;
            const cell = rowObj.getCell(c), mg = mergeMap.get(`${r}:${c}`), rf = resolveCellFormula(ws, cell);
            let val = '';
            if (rf) {
              let calc = rf.result;
              if (hf && rf.formula && rf.formula !== 'SHARED') { try { const hv = hf.getCellValue({ sheet: hf.getSheetId(ws.name), col: c - 1, row: r - 1 }); if (hv !== null && hv !== undefined && typeof hv !== 'object') calc = hv; } catch {} }
              val = calc ?? '';
            } else if (cell.value !== null && cell.value !== undefined) {
              if (typeof cell.value === 'object' && Array.isArray(cell.value.richText)) val = cell.value.richText.map((t) => t.text || '').join('');
              else if (typeof cell.value === 'object') val = cell.value.result ?? cell.value.text ?? '';
              else val = cell.value;
            }
            if (typeof val === 'number' && cell.numFmt && cell.numFmt.includes('#,##0')) val = val.toLocaleString('en-US');
            const strVal = String(val), isMathOrNum = /^[\d\s,.\/*+\-=()<>%A-Za-z]+$/.test(strVal) && !/[\u0600-\u06FF]/.test(strVal);
            const bg = cell.fill?.type === 'pattern' ? argbToCss(cell.fill.fgColor?.argb, '') : '';
            let fg = argbToCss(cell.font?.color?.argb, '#000000');
            if (!bg && fg.toLowerCase() === '#ffffff') fg = '#000000';
            const fPx = Math.max(7.5, (cell.font?.size || 11) * 1.33 * scale).toFixed(1);
            const bdr = (cell.border?.top || cell.border?.left || cell.border?.bottom || cell.border?.right) ? '1px solid #444' : 'none';
            const st = `background:${bg || 'transparent'};color:${fg};border:${bdr};font-weight:${cell.font?.bold ? 700 : 400};font-size:${fPx}px;text-align:${cell.alignment?.horizontal || (isRTL ? 'right' : 'left')};padding:1px 3px;overflow-wrap:normal;word-break:normal;`;
            html += `<td${mg ? ` rowspan="${mg.rs}" colspan="${mg.cs}"` : ''}${isMathOrNum ? ' dir="ltr"' : ''} style="${st}">${strVal.replace(/</g, '&lt;').replace(/\n/g, '<br>')}</td>`;
          }
          html += `</tr>`;
        });
        html += `</tbody>`;
      });
      html += `</table></div>`;
    });

    if (!html.trim()) return showToast('Sheet is empty');
    $('printArea').innerHTML = html;
    const domImgs = Array.from($('printArea').querySelectorAll('img'));
    await Promise.all(domImgs.map((im) => im.complete ? Promise.resolve() : new Promise((r) => { im.onload = r; im.onerror = r; })));
    await new Promise((r) => requestAnimationFrame(() => setTimeout(r, 150)));
    window.print();
  } catch (err) {
    lastExcelError = err.message; $('excelErrorText').textContent = 'Excel Error: ' + err.message; $('excelErrorBox').classList.remove('hidden');
  }
}

function parseMarkdownTables(md) {
  const lines = md.split(/\r?\n/), tables = []; let cur = [];
  const flush = () => {
    if (cur.length >= 2 && /^\s*\|?[\s:-]+\|/.test(cur[1])) {
      const rows = cur.filter((_, i) => i !== 1).map((l) => l.replace(/^\s*\||\|\s*$/g, '').split('|').map((c) => c.trim()));
      if (rows.length) tables.push(rows);
    }
    cur = [];
  };
  for (const l of lines) { if (l.trim().includes('|')) cur.push(l); else flush(); }
  flush(); return tables;
}

function exportTables(asCsv) {
  const txt = $('buildInput').value, tables = parseMarkdownTables(txt);
  if (asCsv) {
    if (!tables.length) return showToast('No Markdown table found');
    const csv = '\uFEFF' + tables[0].map((r) => r.map((v) => `"${v.replace(/"/g, '""')}"`).join(',')).join('\n');
    return downloadBlob(new Blob([csv], { type: 'text/csv;charset=utf-8' }), `table-${Date.now()}.csv`);
  }
  const wb = window.XLSX.utils.book_new();
  if (tables.length) {
    tables.forEach((aoa, i) => {
      const ws = window.XLSX.utils.aoa_to_sheet(aoa);
      if (aoa.some((r) => r.some((c) => /[\u0600-\u06FF]/.test(c)))) ws['!views'] = [{ rightToLeft: true }];
      window.XLSX.utils.book_append_sheet(wb, ws, `Sheet${i + 1}`);
    });
    window.XLSX.writeFile(wb, `tables-${Date.now()}.xlsx`); return showToast('Excel created from tables');
  }
  const jsonCode = extractCodeByLang(txt, ['json']);
  if (jsonCode) {
    try { const arr = JSON.parse(jsonCode); if (Array.isArray(arr)) { const ws = window.XLSX.utils.json_to_sheet(arr); ws['!views'] = [{ rightToLeft: true }]; window.XLSX.utils.book_append_sheet(wb, ws, 'Data'); window.XLSX.writeFile(wb, `data-${Date.now()}.xlsx`); return showToast('Excel created from JSON'); } } catch {}
  }
  showToast('No Markdown tables or JSON arrays found');
}

async function buildWordDoc() {
  const txt = $('buildInput').value.trim(); if (!txt) return showToast('Paste text or docxjs code first');
  showToast('Loading Word engine...');
  await loadScriptOnce(CDN.docx);
  const code = extractCodeByLang(txt, ['docxjs', 'docx']);
  if (code) {
    try { const doc = await (new (Object.getPrototypeOf(async function () {}).constructor)('docx', code))(window.docx); return downloadBlob(await window.docx.Packer.toBlob(doc), `document-${Date.now()}.docx`); }
    catch (e) { return showToast('docxjs error: ' + e.message); }
  }
  const { Document, Packer, Paragraph, TextRun, HeadingLevel } = window.docx;
  const children = txt.split(/\r?\n/).map((line) => {
    const clean = line.replace(/\*\*/g, ''), isRTL = /[\u0600-\u06FF]/.test(clean), hMatch = clean.match(/^(#{1,3})\s+(.*)/);
    if (hMatch) return new Paragraph({ heading: hMatch[1].length === 1 ? HeadingLevel.HEADING_1 : hMatch[1].length === 2 ? HeadingLevel.HEADING_2 : HeadingLevel.HEADING_3, bidirectional: isRTL, children: [new TextRun({ text: hMatch[2], rightToLeft: isRTL })] });
    const bullet = clean.match(/^[-*]\s+(.*)/);
    return new Paragraph({ bullet: bullet ? { level: 0 } : undefined, bidirectional: isRTL, children: [new TextRun({ text: bullet ? bullet[1] : clean, rightToLeft: isRTL })] });
  });
  downloadBlob(await Packer.toBlob(new Document({ sections: [{ children }] })), `document-${Date.now()}.docx`);
  showToast('Word (.docx) downloaded');
}

async function buildPptxDoc() {
  const txt = $('buildInput').value.trim(); if (!txt) return showToast('Paste content or pptxgen code first');
  showToast('Loading PPTX engine...');
  await loadScriptOnce(CDN.pptx);
  const code = extractCodeByLang(txt, ['pptxgen', 'pptx']);
  if (code) {
    try { const pptx = new window.PptxGenJS(); await (new (Object.getPrototypeOf(async function () {}).constructor)('pptx', 'PptxGenJS', code))(pptx, window.PptxGenJS); await pptx.writeFile({ fileName: `presentation-${Date.now()}.pptx` }); return showToast('PowerPoint downloaded'); }
    catch (e) { return showToast('pptxgen error: ' + e.message); }
  }
  const pptx = new window.PptxGenJS();
  txt.split(/\n(?=##?\s|---\s*$)/m).filter((s) => s.trim()).forEach((sec) => {
    const lines = sec.replace(/^---\s*/, '').trim().split(/\r?\n/), title = lines[0].replace(/^#+\s*/, '').replace(/\*\*/g, ''), body = lines.slice(1).join('\n').replace(/\*\*/g, '').trim(), isRTL = /[\u0600-\u06FF]/.test(sec), slide = pptx.addSlide();
    slide.background = { color: '0F172A' };
    slide.addText(title, { x: 0.6, y: 0.5, w: 8.8, h: 1, fontSize: 24, bold: true, color: '93C5FD', align: isRTL ? 'right' : 'left', rtlMode: isRTL });
    if (body) slide.addText(body, { x: 0.6, y: 1.6, w: 8.8, h: 3.6, fontSize: 15, color: 'F3F4F6', align: isRTL ? 'right' : 'left', rtlMode: isRTL, valign: 'top' });
  });
  await pptx.writeFile({ fileName: `slides-${Date.now()}.pptx` });
  showToast('PowerPoint (.pptx) downloaded');
}

async function buildPrintablePdf() {
  const txt = $('buildInput').value.trim(); if (!txt) return showToast('Paste Markdown or text first');
  let html = window.marked && window.DOMPurify ? window.DOMPurify.sanitize(window.marked.parse(txt)) : `<pre>${txt}</pre>`;
  if (window.katex) html = html.replace(/\$\$([\s\S]+?)\$\$|\$([^$\n]+?)\$/g, (m, d1, d2) => { try { return window.katex.renderToString((d1 || d2).trim(), { displayMode: !!d1, throwOnError: false }); } catch { return m; } });
  const pa = $('printArea'); pa.innerHTML = html;
  pa.querySelectorAll('p,li,h1,h2,h3,table').forEach((el) => el.setAttribute('dir', /[\u0600-\u06FF]/.test(el.textContent) ? 'rtl' : 'ltr'));
  if (pa.querySelector('pre code')) { await loadScriptOnce(CDN.hljs).catch(() => {}); if (window.hljs) pa.querySelectorAll('pre code').forEach((b) => window.hljs.highlightElement(b)); }
  await new Promise((r) => requestAnimationFrame(() => setTimeout(r, 120)));
  window.print();
}

function initPdfStudio() {
  let pdfSrcBytes = null, pdfJsDoc = null, pdfFileName = 'document.pdf', totalPages = 0, deletedPages = new Set();
  const getKept = () => { const a = []; for (let p = 1; p <= totalPages; p++) if (!deletedPages.has(p)) a.push(p); return a; };
  const updateKept = () => { $('pdfKeptCount').textContent = `${getKept().length} / ${totalPages} kept`; };
  const updateGuide = () => {
    const t = +$('cropTop').value, b = +$('cropBottom').value, l = +$('cropLeft').value, r = +$('cropRight').value;
    $('lblCropTop').textContent = t; $('lblCropBottom').textContent = b; $('lblCropLeft').textContent = l; $('lblCropRight').textContent = r;
    Object.assign($('pdfCropGuide').style, { top: t + '%', bottom: b + '%', left: l + '%', right: r + '%' });
  };
  const renderCropPreview = async () => {
    if (!pdfJsDoc) return;
    const page = await pdfJsDoc.getPage(Number($('cropPreviewPageSelect').value || 1)), vp = page.getViewport({ scale: 0.8 }), c = $('pdfCropCanvas');
    c.width = vp.width; c.height = vp.height; await page.render({ canvasContext: c.getContext('2d'), viewport: vp }).promise; updateGuide();
  };
  const renderThumbs = async () => {
    const grid = $('pdfPagesGrid'), sel = $('cropPreviewPageSelect'); grid.innerHTML = ''; sel.innerHTML = '';
    for (let p = 1; p <= totalPages; p++) {
      const opt = document.createElement('option'); opt.value = p; opt.textContent = `Page ${p}`; sel.appendChild(opt);
      const card = document.createElement('div'); card.className = 'pdf-page-card' + (deletedPages.has(p) ? ' deleted' : '');
      const canvas = document.createElement('canvas'), foot = document.createElement('div'); foot.className = 'pdf-page-foot';
      foot.innerHTML = `<span>P.${p}</span><button class="pdf-del-btn" type="button">🗑</button>`;
      foot.querySelector('button').onclick = () => { if (deletedPages.has(p)) deletedPages.delete(p); else deletedPages.add(p); card.classList.toggle('deleted', deletedPages.has(p)); updateKept(); };
      card.append(canvas, foot); grid.appendChild(card);
      pdfJsDoc.getPage(p).then((pg) => { const vp = pg.getViewport({ scale: 0.25 }); canvas.width = vp.width; canvas.height = vp.height; pg.render({ canvasContext: canvas.getContext('2d'), viewport: vp }); });
    }
    updateKept(); renderCropPreview();
  };
  const applyCrop = (page, tPct, bPct, lPct, rPct) => {
    if (!tPct && !bPct && !lPct && !rPct) return;
    const box = page.getCropBox() || page.getMediaBox(), rot = (((page.getRotation()?.angle || 0) % 360) + 360) % 360;
    let uT = tPct, uB = bPct, uL = lPct, uR = rPct;
    if (rot === 90) { uL = tPct; uR = bPct; uB = lPct; uT = rPct; }
    else if (rot === 180) { uT = bPct; uB = tPct; uL = rPct; uR = lPct; }
    else if (rot === 270) { uR = tPct; uL = bPct; uT = lPct; uB = rPct; }
    const nx = box.x + (uL / 100) * box.width, ny = box.y + (uB / 100) * box.height;
    const nw = Math.max(20, box.width * (1 - (uL + uR) / 100)), nh = Math.max(20, box.height * (1 - (uT + uB) / 100));
    page.setCropBox(nx, ny, nw, nh); page.setMediaBox(nx, ny, nw, nh);
  };
  const buildSplits = async () => {
    if (!pdfSrcBytes || !window.PDFLib) return showToast('Load a PDF first');
    const groups = $('pdfRangeInput').value.trim().split(',').map((g) => {
      const pages = [];
      g.split('+').forEach((tok) => { const m = tok.trim().match(/^(\d+)(?:\s*-\s*(\d+))?$/); if (!m) return; const a = +m[1], b = m[2] ? +m[2] : a; for (let p = Math.min(a, b); p <= Math.max(a, b); p++) if (p >= 1 && p <= totalPages) pages.push(p); });
      return pages;
    }).filter((g) => g.length);
    if (!groups.length) return showToast('Invalid page ranges');
    const t = +$('cropTop').value, b = +$('cropBottom').value, l = +$('cropLeft').value, r = +$('cropRight').value;
    if (t + b >= 95 || l + r >= 95) return showToast('Crop values too large');
    const outBox = $('pdfOutputList'); outBox.innerHTML = '<span class="muted">Building...</span>';
    const srcDoc = await window.PDFLib.PDFDocument.load(pdfSrcBytes), built = [], base = pdfFileName.replace(/\.pdf$/i, '');
    for (let i = 0; i < groups.length; i++) {
      const doc = await window.PDFLib.PDFDocument.create(), copied = await doc.copyPages(srcDoc, groups[i].map((p) => p - 1));
      copied.forEach((pg) => { applyCrop(pg, t, b, l, r); doc.addPage(pg); });
      built.push({ name: `${base}-part${i + 1}.pdf`, bytes: await doc.save(), count: groups[i].length });
    }
    outBox.innerHTML = '';
    built.forEach((f, idx) => { const btn = document.createElement('button'); btn.className = 'btn green sm'; btn.textContent = `⬇ Part ${idx + 1} (${f.count}p)`; btn.onclick = () => downloadBlob(new Blob([f.bytes], { type: 'application/pdf' }), f.name); outBox.appendChild(btn); });
    if (built.length > 1 && window.JSZip) {
      const zb = document.createElement('button'); zb.className = 'btn primary sm'; zb.textContent = '📦 All (.zip)';
      zb.onclick = async () => { const z = new window.JSZip(); built.forEach((f) => z.file(f.name, f.bytes)); downloadBlob(await z.generateAsync({ type: 'blob' }), `${base}-parts.zip`); };
      outBox.appendChild(zb);
    }
    showToast(`Ready: ${built.length} PDF(s)`);
  };
  const splitN = (n) => {
    const kept = getKept(); if (!kept.length) return showToast('No kept pages');
    const groups = [], base = Math.floor(kept.length / n), rem = kept.length % n; let idx = 0;
    for (let i = 0; i < n; i++) {
      const size = base + (i < rem ? 1 : 0);
      if (size > 0) {
        const ch = kept.slice(idx, idx + size); idx += size;
        const runs = []; let s = ch[0], e = ch[0];
        for (let j = 1; j < ch.length; j++) { if (ch[j] === e + 1) e = ch[j]; else { runs.push(s === e ? `${s}` : `${s}-${e}`); s = e = ch[j]; } }
        runs.push(s === e ? `${s}` : `${s}-${e}`); groups.push(runs.join('+'));
      }
    }
    $('pdfRangeInput').value = groups.join(', '); buildSplits();
  };

  $('pickPdfEditBtn').onclick = async () => { await Promise.all([loadScriptOnce(CDN.pdfjs), loadScriptOnce(CDN.pdflib)]); $('pdfEditInput').click(); };
  $('pdfEditInput').onchange = async (e) => {
    const f = e.target.files?.[0]; e.target.value = ''; if (!f) return;
    pdfFileName = f.name; pdfSrcBytes = new Uint8Array(await f.arrayBuffer());
    window.pdfjsLib.GlobalWorkerOptions.workerSrc = CDN.pdfWorker;
    pdfJsDoc = await window.pdfjsLib.getDocument({ data: pdfSrcBytes.slice() }).promise;
    totalPages = pdfJsDoc.numPages; deletedPages.clear();
    $('pdfEditInfo').textContent = `${f.name} (${totalPages} pages)`; $('pdfWorkspace').classList.remove('hidden'); $('pdfOutputList').innerHTML = ''; $('pdfRangeInput').value = `1-${totalPages}`;
    await renderThumbs();
  };
  $('mergePdfsBtn').onclick = async () => { await loadScriptOnce(CDN.pdflib); $('pdfMergeInput').click(); };
  $('pdfMergeInput').onchange = async (e) => {
    const files = Array.from(e.target.files || []); e.target.value = ''; if (files.length < 2) return showToast('Pick at least 2 PDFs');
    showToast('Merging PDFs...');
    const merged = await window.PDFLib.PDFDocument.create();
    for (const f of files) { const src = await window.PDFLib.PDFDocument.load(await f.arrayBuffer()); (await merged.copyPages(src, src.getPageIndices())).forEach((p) => merged.addPage(p)); }
    downloadBlob(new Blob([await merged.save()], { type: 'application/pdf' }), `merged-${Date.now()}.pdf`);
    showToast('Merged PDF downloaded');
  };
  $('pdfRestoreAllBtn').onclick = () => { deletedPages.clear(); document.querySelectorAll('.pdf-page-card').forEach((c) => c.classList.remove('deleted')); updateKept(); };
  ['cropTop', 'cropBottom', 'cropLeft', 'cropRight'].forEach((id) => { $(id).oninput = updateGuide; });
  $('cropPreviewPageSelect').onchange = renderCropPreview;
  $('resetCropBtn').onclick = () => { ['cropTop', 'cropBottom', 'cropLeft', 'cropRight'].forEach((id) => { $(id).value = 0; }); updateGuide(); };
  $('split3Btn').onclick = () => splitN(3); $('split2Btn').onclick = () => splitN(2); $('export1PdfBtn').onclick = () => splitN(1); $('buildSplitPdfsBtn').onclick = buildSplits;
}

document.addEventListener('DOMContentLoaded', () => {
  const savedZip = localStorage.getItem('tools_last_zipname'); if (savedZip) $('zipNameInput').value = savedZip;
  document.querySelectorAll('.tab-btn').forEach((btn) => {
    btn.onclick = () => { document.querySelectorAll('.tab-btn, .tab-panel').forEach((x) => x.classList.remove('active')); btn.classList.add('active'); $('tab-' + btn.dataset.tab).classList.add('active'); };
  });
  $('pickFileBtn').onclick = () => $('inspectFileInput').click();
  $('inspectFileInput').onchange = (e) => { if (e.target.files?.length) runInspect(e.target.files); e.target.value = ''; };
  $('rescanBtn').onclick = () => { if (lastPickedFiles.length) runInspect(lastPickedFiles); };
  $('includeLogicToggle').onchange = () => { if (updateInspectBox._raw) updateInspectBox(updateInspectBox._raw); };
  $('clearInspectBtn').onclick = () => { lastPickedFiles = []; $('inspectOutput').value = ''; $('inspectBadges').classList.add('hidden'); $('inspectStats').textContent = 'Cleared'; };
  $('copyInspectBtn').onclick = () => { navigator.clipboard.writeText($('inspectOutput').value); showToast('Copied for AI Studio'); };

  $('quickImgOcrBtn').onclick = async () => {
    if (!lastImageFile) return;
    $('inspectStats').textContent = 'Loading OCR engine (FA+EN)...';
    try {
      await loadScriptOnce(CDN.ocr);
      const worker = await window.Tesseract.createWorker('fas+eng');
      const { data: { text } } = await worker.recognize(lastImageFile);
      await worker.terminate();
      updateInspectBox(`[OCR Extracted from ${lastImageFile.name}]\n${text.trim()}`);
      showToast('OCR complete');
    } catch (e) { showToast('OCR error: ' + e.message); }
  };
  $('quickImgPdfBtn').onclick = async () => {
    if (!lastImageFile) return;
    await loadScriptOnce(CDN.jspdf);
    const img = new Image(), u = URL.createObjectURL(lastImageFile);
    img.onload = () => { URL.revokeObjectURL(u); const pdf = new window.jspdf.jsPDF({ orientation: img.width > img.height ? 'l' : 'p', unit: 'px', format: [img.width, img.height] }); pdf.addImage(img, 'JPEG', 0, 0, img.width, img.height); pdf.save(lastImageFile.name.replace(/\.\w+$/, '.pdf')); };
    img.src = u;
  };
  $('quickImgCompressBtn').onclick = () => {
    if (!lastImageFile) return;
    const img = new Image(), u = URL.createObjectURL(lastImageFile);
    img.onload = () => { URL.revokeObjectURL(u); const c = document.createElement('canvas'), max = 1600; let w = img.width, h = img.height; if (w > max || h > max) { const s = max / Math.max(w, h); w = Math.round(w * s); h = Math.round(h * s); } c.width = w; c.height = h; c.getContext('2d').drawImage(img, 0, 0, w, h); c.toBlob((b) => downloadBlob(b, 'compressed-' + lastImageFile.name.replace(/\.\w+$/, '.jpg')), 'image/jpeg', 0.82); };
    img.src = u;
  };
  $('quickPdfPptxBtn').onclick = async () => {
    if (!lastPdfFile) return;
    showToast('Converting PDF pages to slides...');
    await Promise.all([loadScriptOnce(CDN.pdfjs), loadScriptOnce(CDN.pptx)]);
    window.pdfjsLib.GlobalWorkerOptions.workerSrc = CDN.pdfWorker;
    const pdf = await window.pdfjsLib.getDocument({ data: new Uint8Array(await lastPdfFile.arrayBuffer()) }).promise, pptx = new window.PptxGenJS();
    const vp1 = (await pdf.getPage(1)).getViewport({ scale: 1 });
    pptx.defineLayout({ name: 'PDF', width: Math.min(56, vp1.width / 72), height: Math.min(56, vp1.height / 72) }); pptx.layout = 'PDF';
    for (let p = 1; p <= Math.min(pdf.numPages, 35); p++) { const vp = (await pdf.getPage(p)).getViewport({ scale: 1.5 }), c = document.createElement('canvas'); c.width = vp.width; c.height = vp.height; await (await pdf.getPage(p)).render({ canvasContext: c.getContext('2d'), viewport: vp }).promise; pptx.addSlide().addImage({ data: c.toDataURL('image/jpeg', 0.88), x: 0, y: 0, w: '100%', h: '100%' }); }
    await pptx.writeFile({ fileName: lastPdfFile.name.replace(/\.pdf$/i, '.pptx') });
  };

  $('pasteBuildBtn').onclick = async () => { try { $('buildInput').value = await navigator.clipboard.readText(); analyzeBuildText(); } catch { showToast('Paste manually'); } };
  $('clearBuildBtn').onclick = () => { $('buildInput').value = ''; $('excelErrorBox').classList.add('hidden'); analyzeBuildText(); };
  let analyzeT = null;
  $('buildInput').oninput = () => { clearTimeout(analyzeT); analyzeT = setTimeout(analyzeBuildText, 250); };
  $('buildZipBtn').onclick = buildZipBundle;
  $('copyTermuxCmdBtn').onclick = () => { navigator.clipboard.writeText($('termuxCmdBox').textContent); showToast('Copied'); };
  $('pickBaseXlsxBtn').onclick = () => $('baseXlsxInput').click();
  $('baseXlsxInput').onchange = async (e) => { const f = e.target.files?.[0]; if (!f) return; loadedXlsx = { name: f.name, buffer: await f.arrayBuffer() }; $('baseXlsxStatus').textContent = `Base: ${f.name}`; showToast('Base Excel loaded'); };
  $('runExcelBtn').onclick = runExcelScript;
  $('excelToPdfBtn').onclick = excelToPdfPrint;
  $('copyExcelErrBtn').onclick = () => { navigator.clipboard.writeText(`ExcelJS error:\n${lastExcelError}\nFix inside \`\`\`exceljs.`); showToast('Error copied'); };
  $('exportTablesXlsxBtn').onclick = () => exportTables(false);
  $('exportTablesCsvBtn').onclick = () => exportTables(true);
  $('buildDocxBtn').onclick = buildWordDoc;
  $('buildPptxBtn').onclick = buildPptxDoc;
  $('buildPdfBtn').onclick = buildPrintablePdf;
  $('buildMdBtn').onclick = () => downloadBlob(new Blob([$('buildInput').value], { type: 'text/markdown;charset=utf-8' }), `output-${Date.now()}.md`);
  $('renderMermaidBtn').onclick = async () => {
    await loadScriptOnce(CDN.mermaid);
    const code = extractCodeByLang($('buildInput').value, ['mermaid']) || $('buildInput').value.trim();
    if (!code) return showToast('No mermaid diagram found');
    try {
      window.mermaid.initialize({ startOnLoad: false, theme: 'dark' });
      const { svg } = await window.mermaid.render('m_' + Date.now(), code);
      const html = `<!doctype html><html><body style="margin:0;background:#000;display:grid;place-items:center;min-height:100vh;">${svg}</body></html>`;
      $('artifactInput').value = html; $('artifactFrame').srcdoc = html;
      document.querySelector('.tab-btn[data-tab="artifact"]').click();
    } catch (e) { showToast('Mermaid error: ' + e.message); }
  };

  const frame = $('artifactFrame');
  frame.srcdoc = '<!doctype html><html><body style="margin:0;background:#000;color:#666;font-family:system-ui,sans-serif;display:grid;place-items:center;height:100vh;font-size:13px">Paste HTML / Game / Canvas / SVG / Chart code above and tap Run</body></html>';
  $('pullHtmlBtn').onclick = () => { const h = extractCodeByLang($('buildInput').value, ['html', 'htm']); if (!h) return showToast('No HTML found'); $('artifactInput').value = h; frame.srcdoc = h; };
  $('runArtifactBtn').onclick = () => { frame.srcdoc = $('artifactInput').value; };
  $('fullscreenArtifactBtn').onclick = () => $('artifactFrameWrap').classList.toggle('fullscreen');
  $('downloadHtmlBtn').onclick = () => downloadBlob(new Blob([$('artifactInput').value], { type: 'text/html;charset=utf-8' }), `artifact-${Date.now()}.html`);
  $('recordCanvasBtn').onclick = () => {
    try {
      const canvas = frame.contentDocument?.querySelector('canvas');
      if (!canvas?.captureStream) return showToast('No <canvas> found');
      const rec = new MediaRecorder(canvas.captureStream(30), { mimeType: 'video/webm' }), chunks = [];
      rec.ondataavailable = (e) => { if (e.data.size) chunks.push(e.data); };
      rec.onstop = () => { downloadBlob(new Blob(chunks, { type: 'video/webm' }), `anim-${Date.now()}.webm`); $('recordCanvasBtn').textContent = '🎬 Record (5s)'; showToast('Video downloaded'); };
      rec.start(); $('recordCanvasBtn').textContent = '⏺ Recording...'; setTimeout(() => rec.stop(), 5000);
    } catch (e) { showToast('Record error: ' + e.message); }
  };
  $('svgPngBtn').onclick = () => {
    const m = $('artifactInput').value.match(/<svg[\s\S]*?<\/svg>/i); if (!m) return showToast('No <svg> found');
    const url = URL.createObjectURL(new Blob([m[0]], { type: 'image/svg+xml;charset=utf-8' })), img = new Image();
    img.onload = () => { const c = document.createElement('canvas'); c.width = (img.width || 512) * 2; c.height = (img.height || 512) * 2; c.getContext('2d').drawImage(img, 0, 0, c.width, c.height); c.toBlob((b) => downloadBlob(b, `svg-${Date.now()}.png`), 'image/png'); URL.revokeObjectURL(url); };
    img.src = url;
  };

  $('copyStandaloneLogicBtn').onclick = () => { navigator.clipboard.writeText(LOGIC_AND_PROTOCOL); showToast('Copied'); };
  $('runPyBtn').onclick = async () => {
    const out = $('pyOutput'), dl = $('pyDownloads'); out.classList.remove('hidden'); dl.innerHTML = '';
    try {
      if (!pyodideInst) {
        $('pyStatus').textContent = 'Loading Python (~15MB)...';
        await loadScriptOnce(CDN.py);
        pyodideInst = await window.loadPyodide({ indexURL: 'https://cdn.jsdelivr.net/pyodide/v0.27.4/full/' });
        try { pyodideInst.FS.mkdirTree('/workspace'); } catch {}
        $('pyStatus').textContent = 'Python ready';
      }
      if (loadedXlsx?.buffer) pyodideInst.FS.writeFile('/workspace/' + loadedXlsx.name, new Uint8Array(loadedXlsx.buffer));
      const logs = [];
      pyodideInst.setStdout({ batched: (s) => logs.push(s) });
      pyodideInst.setStderr({ batched: (s) => logs.push('[ERR] ' + s) });
      const code = $('pyInput').value;
      await pyodideInst.loadPackagesFromImports(code);
      const res = await pyodideInst.runPythonAsync(code);
      if (res !== undefined) logs.push(String(res));
      out.textContent = logs.join('\n') || '(Done)';
      pyodideInst.FS.readdir('/workspace').filter((f) => f !== '.' && f !== '..' && f !== loadedXlsx?.name).forEach((f) => {
        const b = document.createElement('button'); b.className = 'btn green sm'; b.textContent = '⬇ ' + f;
        b.onclick = () => downloadBlob(new Blob([pyodideInst.FS.readFile('/workspace/' + f)]), f);
        dl.appendChild(b);
      });
    } catch (e) { out.textContent = 'Error: ' + e.message; }
  };
  $('runDiffBtn').onclick = async () => {
    await loadScriptOnce(CDN.diff);
    const d = $('diffOut'); d.classList.remove('hidden'); d.innerHTML = '';
    window.Diff.diffLines($('diffOld').value, $('diffNew').value).forEach((part) => {
      const span = document.createElement('div');
      span.className = part.added ? 'diff-add' : part.removed ? 'diff-rem' : '';
      span.textContent = (part.added ? '+ ' : part.removed ? '- ' : '  ') + part.value;
      d.appendChild(span);
    });
  };
  $('jsonPrettyBtn').onclick = () => { try { $('jsonInput').value = JSON.stringify(JSON.parse($('jsonInput').value), null, 2); showToast('Valid JSON'); } catch (e) { showToast('Invalid JSON: ' + e.message); } };
  $('jsonMinBtn').onclick = () => { try { $('jsonInput').value = JSON.stringify(JSON.parse($('jsonInput').value)); } catch (e) { showToast('Invalid JSON'); } };
  $('jsonToYamlBtn').onclick = async () => { await loadScriptOnce(CDN.yaml); try { $('jsonInput').value = window.jsyaml.dump(JSON.parse($('jsonInput').value)); } catch (e) { showToast(e.message); } };
  $('yamlToJsonBtn').onclick = async () => { await loadScriptOnce(CDN.yaml); try { $('jsonInput').value = JSON.stringify(window.jsyaml.load($('jsonInput').value), null, 2); } catch (e) { showToast(e.message); } };
  $('makeQrBtn').onclick = async () => {
    await loadScriptOnce(CDN.qr);
    const val = $('qrInput').value.trim(), box = $('qrBox'); if (!val) return;
    box.innerHTML = ''; box.classList.remove('hidden');
    new window.QRCode(box, { text: val, width: 180, height: 180 });
  };
  $('b64EncBtn').onclick = () => { $('b64Input').value = btoa(unescape(encodeURIComponent($('b64Input').value))); };
  $('b64DecBtn').onclick = () => { try { $('b64Input').value = decodeURIComponent(escape(atob($('b64Input').value.trim()))); } catch { showToast('Invalid Base64'); } };
  initPdfStudio();
});

excelToPdfPrint = async function () {
  if (!window.ExcelJS) return showToast('ExcelJS not loaded');
  let code = extractCodeByLang($('buildInput').value, ['exceljs', 'js', 'javascript']);
  if (!loadedXlsx?.buffer && !code) return showToast('Load an .xlsx file or paste an ExcelJS script first');
  $('excelErrorBox').classList.add('hidden');
  try {
    const wb = new window.ExcelJS.Workbook();
    if (loadedXlsx?.buffer) await wb.xlsx.load(loadedXlsx.buffer.slice(0));
    if (code) {
      code = code.replace(/^\s*(?:import|const|let|var)\s+.*(?:require\(['"]exceljs['"]\)|from\s+['"]exceljs['"]).*;?\s*$/gm, '');
      const AsyncFn = Object.getPrototypeOf(async function () {}).constructor;
      await (new AsyncFn('workbook', 'ExcelJS', 'ws', 'copyColumnsBlock', 'unhideCols', `{\n${code}\n}`))(wb, window.ExcelJS, wb.worksheets[0], copyColumnsBlock, unhideCols);
    }
    let hf = null;
    if (window.HyperFormula) {
      try {
        const sheetsData = {};
        wb.worksheets.forEach((ws) => {
          const rows = [];
          for (let r = 1; r <= Math.min(ws.rowCount || 1, 800); r++) {
            const row = [];
            for (let c = 1; c <= Math.min(ws.columnCount || 1, 50); c++) {
              const cell = ws.getRow(r).getCell(c), rf = resolveCellFormula(ws, cell);
              if (rf && rf.formula && rf.formula !== 'SHARED') row.push('=' + rf.formula);
              else if (cell.value && typeof cell.value === 'object' && Array.isArray(cell.value.richText)) row.push(cell.value.richText.map((t) => t.text || '').join(''));
              else if (cell.value && typeof cell.value === 'object') row.push(cell.value.result ?? cell.value.text ?? null);
              else row.push(cell.value ?? null);
            }
            rows.push(row);
          }
          sheetsData[ws.name] = rows;
        });
        hf = window.HyperFormula.buildFromSheets(sheetsData, { licenseKey: 'gpl-v3' });
      } catch {}
    }

    let landCount = 0, portCount = 0;
    wb.worksheets.forEach((ws) => { if (ws.pageSetup?.orientation === 'landscape') landCount++; else portCount++; });
    const mainOrient = landCount > portCount ? 'landscape' : 'portrait';

    const measureHost = document.createElement('div');
    measureHost.style.cssText = 'position:fixed;left:-9999px;top:0;visibility:hidden;background:#fff;color:#000;';
    document.body.appendChild(measureHost);

    let allSheetsHtml = '';
    wb.worksheets.forEach((ws, sIdx) => {
      const isRTL = !!ws.views?.[0]?.rightToLeft, orient = ws.pageSetup?.orientation === 'landscape' ? 'landscape' : (ws.pageSetup?.orientation === 'portrait' ? 'portrait' : mainOrient);
      let minR = 1, minC = 1, maxR = 1, maxC = 1;
      const paMatch = /^([A-Z]+)(\d+):([A-Z]+)(\d+)$/i.exec((ws.pageSetup?.printArea || '').split(',')[0].trim());
      if (paMatch) { minC = colToNum(paMatch[1]); minR = +paMatch[2]; maxC = colToNum(paMatch[3]); maxR = +paMatch[4]; }
      else {
        minR = ws.rowCount || 1; minC = ws.columnCount || 1; let found = false;
        for (let r = 1; r <= ws.rowCount; r++) {
          if (ws.getRow(r).hidden) continue;
          for (let c = 1; c <= Math.min(ws.columnCount || 26, 40); c++) {
            if (!ws.getColumn(c).hidden && ws.getRow(r).getCell(c).value !== null && ws.getRow(r).getCell(c).value !== undefined && ws.getRow(r).getCell(c).value !== '') {
              found = true; if (r < minR) minR = r; if (c < minC) minC = c; if (r > maxR) maxR = r; if (c > maxC) maxC = c;
            }
          }
        }
        if (!found) { minR = 1; minC = 1; }
      }
      const imgByRow = new Map();
      try {
        (ws.getImages ? ws.getImages() : []).forEach((im) => {
          const r1 = Math.floor(im.range?.tl?.nativeRow ?? im.range?.tl?.row ?? 0) + 1, imgObj = wb.getImage(im.imageId);
          if (!imgObj?.buffer) return;
          if (!imgByRow.has(r1)) imgByRow.set(r1, []);
          imgByRow.get(r1).push(`data:${imgObj.extension === 'png' ? 'image/png' : 'image/jpeg'};base64,${bufToBase64(imgObj.buffer)}`);
          if (r1 > maxR) maxR = r1;
        });
      } catch {}
      while (maxR > minR && !imgByRow.has(maxR)) {
        let hasV = false;
        for (let c = minC; c <= maxC; c++) { const v = ws.getRow(maxR).getCell(c).value; if (v !== null && v !== undefined && String(v).trim() !== '') { hasV = true; break; } }
        if (hasV) break; maxR--;
      }
      const mergeMap = new Map(), skipSet = new Set();
      (ws.model?.merges || []).forEach((m) => {
        const mt = m.match(/^([A-Z]+)(\d+):([A-Z]+)(\d+)$/); if (!mt) return;
        const c1 = colToNum(mt[1]), r1 = +mt[2], c2 = colToNum(mt[3]), r2 = +mt[4];
        if (r2 < minR || r1 > maxR || c2 < minC || c1 > maxC) return;
        const sr1 = Math.max(r1, minR), sc1 = Math.max(c1, minC), er2 = Math.min(r2, maxR), ec2 = Math.min(c2, maxC);
        mergeMap.set(`${sr1}:${sc1}`, { rs: er2 - sr1 + 1, cs: ec2 - sc1 + 1 });
        for (let rr = sr1; rr <= er2; rr++) for (let cc = sc1; cc <= ec2; cc++) if (rr !== sr1 || cc !== sc1) skipSet.add(`${rr}:${cc}`);
      });
      const visibleCols = []; let totalW = 0;
      for (let c = minC; c <= maxC; c++) { if (ws.getColumn(c).hidden) continue; const w = ws.getColumn(c).width || 10; visibleCols.push({ c, w }); totalW += w; }
      const targetPxW = orient === 'landscape' ? 1090 : 760;
      const scale = Math.min(1.12, targetPxW / Math.max(200, totalW * 7.6));

      let tbl = `<table class="xl-sheet" dir="${isRTL ? 'rtl' : 'ltr'}" style="width:100%;border-collapse:collapse;table-layout:fixed;"><colgroup>`;
      visibleCols.forEach((vc) => { tbl += `<col style="width:${((vc.w / (totalW || 1)) * 100).toFixed(2)}%">`; });
      tbl += `</colgroup><tbody>`;
      for (let r = minR; r <= maxR; r++) {
        const rowObj = ws.getRow(r);
        if (rowObj.hidden && !imgByRow.has(r)) continue;
        if (imgByRow.has(r)) imgByRow.get(r).forEach((src) => { tbl += `<tr style="break-inside:avoid;"><td colspan="${visibleCols.length}" class="xl-img-wrap"><img src="${src}" style="max-width:100%;max-height:230mm;"></td></tr>`; });
        if (rowObj.hidden) continue;
        const trStyle = rowObj.height ? `height:${(rowObj.height * 1.33 * scale).toFixed(1)}px;` : '';
        tbl += `<tr style="${trStyle}break-inside:avoid;">`;
        for (const vc of visibleCols) {
          const c = vc.c; if (skipSet.has(`${r}:${c}`)) continue;
          const cell = rowObj.getCell(c), mg = mergeMap.get(`${r}:${c}`), rf = resolveCellFormula(ws, cell);
          let val = '';
          if (rf) {
            let calc = rf.result;
            if (hf && rf.formula && rf.formula !== 'SHARED') { try { const hv = hf.getCellValue({ sheet: hf.getSheetId(ws.name), col: c - 1, row: r - 1 }); if (hv !== null && hv !== undefined && typeof hv !== 'object') calc = hv; } catch {} }
            val = calc ?? '';
          } else if (cell.value !== null && cell.value !== undefined) {
            if (typeof cell.value === 'object' && Array.isArray(cell.value.richText)) val = cell.value.richText.map((t) => t.text || '').join('');
            else if (typeof cell.value === 'object') val = cell.value.result ?? cell.value.text ?? '';
            else val = cell.value;
          }
          if (typeof val === 'number' && cell.numFmt && cell.numFmt.includes('#,##0')) val = val.toLocaleString('en-US');
          const strVal = String(val), isShort = !strVal.includes(' ') && strVal.length <= 16;
          const bg = cell.fill?.type === 'pattern' ? argbToCss(cell.fill.fgColor?.argb, '') : '', fg = argbToCss(cell.font?.color?.argb, '#000000');
          const fPx = Math.max(7.5, (cell.font?.size || 11) * 1.33 * scale).toFixed(1);
          const bdr = (cell.border?.top || cell.border?.left || cell.border?.bottom || cell.border?.right) ? '1px solid #444' : 'none';
          const wrapCss = isShort ? 'white-space:nowrap;overflow-wrap:normal;' : 'overflow-wrap:break-word;';
          const st = `background:${bg || 'transparent'};color:${fg};border:${bdr};font-weight:${cell.font?.bold ? 700 : 400};font-size:${fPx}px;text-align:${cell.alignment?.horizontal || (isRTL ? 'right' : 'left')};padding:1px 3px;${wrapCss}`;
          tbl += `<td${mg ? ` rowspan="${mg.rs}" colspan="${mg.cs}"` : ''} style="${st}">${strVal.replace(/</g, '&lt;').replace(/\n/g, '<br>')}</td>`;
        }
        tbl += `</tr>`;
      }
      tbl += `</tbody></table>`;

      measureHost.style.width = targetPxW + 'px';
      measureHost.innerHTML = tbl;
      const realH = measureHost.scrollHeight;
      const pageH = orient === 'landscape' ? 730 : 1060;
      const exactPages = realH / pageH;
      let zoom = 1;
      if (ws.pageSetup?.fitToPage && ws.pageSetup?.fitToHeight >= 1) {
        const targetH = pageH * ws.pageSetup.fitToHeight;
        if (realH > targetH) zoom = (targetH / realH) * 0.96;
      } else if (exactPages > 1.02) {
        const rem = exactPages - Math.floor(exactPages);
        if (rem > 0 && rem <= 0.42) zoom = (Math.floor(exactPages) * pageH / realH) * 0.96;
      }
      allSheetsHtml += `<div style="${sIdx > 0 ? 'break-before:page;page-break-before:always;' : ''}zoom:${zoom.toFixed(3)};-webkit-print-color-adjust:exact;print-color-adjust:exact;">${tbl}</div>`;
    });
    measureHost.remove();

    const fullDoc = `<!doctype html><html><head><meta charset="utf-8"><link href="https://fonts.googleapis.com/css2?family=Vazirmatn:wght@400;700&display=swap" rel="stylesheet"><style>@page{size:A4 ${mainOrient};margin:4mm;}body{margin:0;background:#fff;color:#000;font-family:'Vazirmatn',Tahoma,sans-serif;}td{vertical-align:middle;line-height:1.35;}.xl-img-wrap{text-align:center;padding:4px 0;}.pbar{padding:8px;background:#111;color:#fff;text-align:center;}@media print{.pbar{display:none;}}</style></head><body><div class="pbar"><button onclick="window.print()" style="padding:8px 16px;font-size:14px;">🖨 Save as PDF</button></div>${allSheetsHtml}<script>setTimeout(()=>window.print(),450);</script></body></html>`;
    const blobUrl = URL.createObjectURL(new Blob([fullDoc], { type: 'text/html;charset=utf-8' }));
    const pop = window.open(blobUrl, '_blank');
    if (!pop) {
      let pgStyle = $('xlDynamicPage') || Object.assign(document.head.appendChild(document.createElement('style')), { id: 'xlDynamicPage' });
      pgStyle.textContent = `@media print { @page { size: A4 ${mainOrient}; margin: 4mm; } }`;
      $('printArea').innerHTML = allSheetsHtml;
      setTimeout(() => window.print(), 350);
    }
  } catch (err) {
    lastExcelError = err.message; $('excelErrorText').textContent = 'Excel Error: ' + err.message; $('excelErrorBox').classList.remove('hidden');
  }
};

if ($('excelToPdfBtn')) $('excelToPdfBtn').onclick = excelToPdfPrint;

document.addEventListener('DOMContentLoaded', () => {
  const t = document.querySelector('.topbar .title');
  if (t) t.textContent = 'AI Studio Toolbox · v19';
});

excelToPdfPrint = async function () {
  if (!window.ExcelJS) return showToast('ExcelJS not loaded');
  let code = extractCodeByLang($('buildInput').value, ['exceljs', 'js', 'javascript']);
  if (!loadedXlsx?.buffer && !code) return showToast('Load an .xlsx file or paste an ExcelJS script first');
  $('excelErrorBox').classList.add('hidden');
  const oldLink = $('openPrintTabBtn'); if (oldLink) oldLink.remove();

  try {
    const wb = new window.ExcelJS.Workbook();
    if (loadedXlsx?.buffer) await wb.xlsx.load(loadedXlsx.buffer.slice(0));
    if (code) {
      code = code.replace(/^\s*(?:import|const|let|var)\s+.*(?:require\(['"]exceljs['"]\)|from\s+['"]exceljs['"]).*;?\s*$/gm, '');
      const AsyncFn = Object.getPrototypeOf(async function () {}).constructor;
      await (new AsyncFn('workbook', 'ExcelJS', 'ws', 'copyColumnsBlock', 'unhideCols', `{\n${code}\n}`))(wb, window.ExcelJS, wb.worksheets[0], copyColumnsBlock, unhideCols);
    }

    let hf = null;
    if (window.HyperFormula) {
      try {
        const sheetsData = {};
        wb.worksheets.forEach((ws) => {
          const rows = [];
          for (let r = 1; r <= Math.min(ws.rowCount || 1, 800); r++) {
            const row = [];
            for (let c = 1; c <= Math.min(ws.columnCount || 1, 50); c++) {
              const cell = ws.getRow(r).getCell(c), rf = resolveCellFormula(ws, cell);
              if (rf && rf.formula && rf.formula !== 'SHARED') row.push('=' + rf.formula);
              else if (cell.value && typeof cell.value === 'object' && Array.isArray(cell.value.richText)) row.push(cell.value.richText.map((t) => t.text || '').join(''));
              else if (cell.value && typeof cell.value === 'object') row.push(cell.value.result ?? cell.value.text ?? null);
              else row.push(cell.value ?? null);
            }
            rows.push(row);
          }
          sheetsData[ws.name] = rows;
        });
        hf = window.HyperFormula.buildFromSheets(sheetsData, { licenseKey: 'gpl-v3' });
      } catch {}
    }

    let landCount = 0, portCount = 0;
    wb.worksheets.forEach((ws) => { if (ws.pageSetup?.orientation === 'landscape') landCount++; else portCount++; });
    const mainOrient = landCount > portCount ? 'landscape' : 'portrait';
    const measureHost = document.createElement('div');
    measureHost.style.cssText = 'position:fixed;left:-9999px;top:0;visibility:hidden;background:#fff;color:#000;font-family:Tahoma,sans-serif;';
    document.body.appendChild(measureHost);

    let allSheetsHtml = '';
    wb.worksheets.forEach((ws, sIdx) => {
      const isRTL = !!ws.views?.[0]?.rightToLeft;
      const orient = ws.pageSetup?.orientation === 'landscape' ? 'landscape' : (ws.pageSetup?.orientation === 'portrait' ? 'portrait' : mainOrient);
      let minR = 1, minC = 1, maxR = 1, maxC = 1;
      const paMatch = /^([A-Z]+)(\d+):([A-Z]+)(\d+)$/i.exec((ws.pageSetup?.printArea || '').split(',')[0].trim());
      if (paMatch) { minC = colToNum(paMatch[1]); minR = +paMatch[2]; maxC = colToNum(paMatch[3]); maxR = +paMatch[4]; }
      else {
        minR = ws.rowCount || 1; minC = ws.columnCount || 1; let found = false;
        for (let r = 1; r <= ws.rowCount; r++) {
          if (ws.getRow(r).hidden) continue;
          for (let c = 1; c <= Math.min(ws.columnCount || 26, 40); c++) {
            const v = ws.getRow(r).getCell(c).value;
            if (!ws.getColumn(c).hidden && v !== null && v !== undefined && v !== '') {
              found = true; if (r < minR) minR = r; if (c < minC) minC = c; if (r > maxR) maxR = r; if (c > maxC) maxC = c;
            }
          }
        }
        if (!found) { minR = 1; minC = 1; }
      }

      const imgByRow = new Map();
      try {
        (ws.getImages ? ws.getImages() : []).forEach((im) => {
          const r1 = Math.floor(im.range?.tl?.nativeRow ?? im.range?.tl?.row ?? 0) + 1, imgObj = wb.getImage(im.imageId);
          if (!imgObj?.buffer) return;
          if (!imgByRow.has(r1)) imgByRow.set(r1, []);
          imgByRow.get(r1).push(`data:${imgObj.extension === 'png' ? 'image/png' : 'image/jpeg'};base64,${bufToBase64(imgObj.buffer)}`);
          if (r1 > maxR) maxR = r1;
        });
      } catch {}
      while (maxR > minR && !imgByRow.has(maxR)) {
        let hasV = false;
        for (let c = minC; c <= maxC; c++) { const v = ws.getRow(maxR).getCell(c).value; if (v !== null && v !== undefined && String(v).trim() !== '') { hasV = true; break; } }
        if (hasV) break; maxR--;
      }

      const mergeMap = new Map(), skipSet = new Set();
      (ws.model?.merges || []).forEach((m) => {
        const mt = m.match(/^([A-Z]+)(\d+):([A-Z]+)(\d+)$/); if (!mt) return;
        const c1 = colToNum(mt[1]), r1 = +mt[2], c2 = colToNum(mt[3]), r2 = +mt[4];
        if (r2 < minR || r1 > maxR || c2 < minC || c1 > maxC) return;
        const sr1 = Math.max(r1, minR), sc1 = Math.max(c1, minC), er2 = Math.min(r2, maxR), ec2 = Math.min(c2, maxC);
        mergeMap.set(`${sr1}:${sc1}`, { rs: er2 - sr1 + 1, cs: ec2 - sc1 + 1 });
        for (let rr = sr1; rr <= er2; rr++) for (let cc = sc1; cc <= ec2; cc++) if (rr !== sr1 || cc !== sc1) skipSet.add(`${rr}:${cc}`);
      });

      const visibleCols = []; let totalW = 0;
      for (let c = minC; c <= maxC; c++) { if (ws.getColumn(c).hidden) continue; const w = ws.getColumn(c).width || 10; visibleCols.push({ c, w }); totalW += w; }
      const targetPxW = orient === 'landscape' ? 1085 : 755;
      const baseScale = Math.min(1.12, targetPxW / Math.max(200, totalW * 7.6));

      const buildTable = (sc) => {
        let tbl = `<table dir="${isRTL ? 'rtl' : 'ltr'}" style="width:100%;border-collapse:collapse;table-layout:fixed;"><colgroup>`;
        visibleCols.forEach((vc) => { tbl += `<col style="width:${((vc.w / (totalW || 1)) * 100).toFixed(2)}%">`; });
        tbl += `</colgroup><tbody>`;
        for (let r = minR; r <= maxR; r++) {
          const rowObj = ws.getRow(r);
          if (rowObj.hidden && !imgByRow.has(r)) continue;
          if (imgByRow.has(r)) imgByRow.get(r).forEach((src) => { tbl += `<tr style="break-inside:avoid;"><td colspan="${visibleCols.length}" style="text-align:center;padding:3px 0;"><img src="${src}" style="max-width:100%;max-height:${Math.round(220 * Math.min(1, sc / baseScale))}mm;"></td></tr>`; });
          if (rowObj.hidden) continue;
          const rhPt = rowObj.height;
          const trH = rhPt ? `height:${(rhPt * 1.28 * sc).toFixed(1)}px;` : '';
          tbl += `<tr style="${trH}break-inside:avoid;">`;
          for (const vc of visibleCols) {
            const c = vc.c; if (skipSet.has(`${r}:${c}`)) continue;
            const cell = rowObj.getCell(c), mg = mergeMap.get(`${r}:${c}`), rf = resolveCellFormula(ws, cell);
            let val = '';
            if (rf) {
              let calc = rf.result;
              if (hf && rf.formula && rf.formula !== 'SHARED') { try { const hv = hf.getCellValue({ sheet: hf.getSheetId(ws.name), col: c - 1, row: r - 1 }); if (hv !== null && hv !== undefined && typeof hv !== 'object') calc = hv; } catch {} }
              val = calc ?? '';
            } else if (cell.value !== null && cell.value !== undefined) {
              if (typeof cell.value === 'object' && Array.isArray(cell.value.richText)) val = cell.value.richText.map((t) => t.text || '').join('');
              else if (typeof cell.value === 'object') val = cell.value.result ?? cell.value.text ?? '';
              else val = cell.value;
            }
            if (typeof val === 'number' && cell.numFmt && cell.numFmt.includes('#,##0')) val = val.toLocaleString('en-US');
            const strVal = String(val), isShort = !strVal.includes(' ') && strVal.length <= 16;
            const bg = cell.fill?.type === 'pattern' ? argbToCss(cell.fill.fgColor?.argb, '') : '', fg = argbToCss(cell.font?.color?.argb, '#000000');
            const fPx = Math.max(6.5, (cell.font?.size || 11) * 1.28 * sc).toFixed(1);
            const bdr = (cell.border?.top || cell.border?.left || cell.border?.bottom || cell.border?.right) ? '1px solid #444' : 'none';
            const wrapCss = isShort ? 'white-space:nowrap;overflow-wrap:normal;' : 'overflow-wrap:break-word;';
            const pad = Math.max(0.5, 1.5 * (sc / baseScale)).toFixed(1);
            const st = `background:${bg || 'transparent'};color:${fg};border:${bdr};font-weight:${cell.font?.bold ? 700 : 400};font-size:${fPx}px;text-align:${cell.alignment?.horizontal || (isRTL ? 'right' : 'left')};padding:${pad}px 3px;line-height:1.28;${wrapCss}`;
            tbl += `<td${mg ? ` rowspan="${mg.rs}" colspan="${mg.cs}"` : ''} style="${st}">${strVal.replace(/</g, '&lt;').replace(/\n/g, '<br>')}</td>`;
          }
          tbl += `</tr>`;
        }
        return tbl + `</tbody></table>`;
      };

      let finalTbl = buildTable(baseScale);
      measureHost.style.width = targetPxW + 'px';
      measureHost.innerHTML = finalTbl;
      const realH = measureHost.scrollHeight;
      const pageH = orient === 'landscape' ? 660 : 950;
      const exactPages = realH / pageH;

      let targetPages = 0;
      if (ws.pageSetup?.fitToPage && ws.pageSetup?.fitToHeight >= 1 && exactPages > ws.pageSetup.fitToHeight) {
        targetPages = ws.pageSetup.fitToHeight;
      } else if (exactPages > 1.02 && (exactPages - Math.floor(exactPages)) <= 0.48) {
        targetPages = Math.floor(exactPages);
      }

      if (targetPages >= 1) {
        let low = 0.35, high = 1.0, bestTbl = finalTbl;
        for (let step = 0; step < 5; step++) {
          const mid = (low + high) / 2;
          const tryTbl = buildTable(baseScale * mid);
          measureHost.innerHTML = tryTbl;
          if (measureHost.scrollHeight <= pageH * targetPages * 0.96) {
            bestTbl = tryTbl;
            low = mid;
          } else {
            high = mid;
          }
        }
        finalTbl = bestTbl;
      }

      allSheetsHtml += `<div class="sheet-wrap" style="${sIdx > 0 ? 'break-before:page;page-break-before:always;' : ''}-webkit-print-color-adjust:exact;print-color-adjust:exact;">${finalTbl}</div>`;
    });
    measureHost.remove();

    const fullDoc = `<!doctype html><html><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><link href="https://fonts.googleapis.com/css2?family=Vazirmatn:wght@400;700&display=swap" rel="stylesheet"><style>@page{size:A4 ${mainOrient};margin:4mm;}body{margin:0;background:#fff;color:#000;font-family:'Vazirmatn',Tahoma,sans-serif;}td{vertical-align:middle;}.pbar{position:sticky;top:0;z-index:99;padding:8px;background:#111;color:#fff;display:flex;gap:8px;justify-content:center;align-items:center;font-family:sans-serif;}.pbar button{padding:7px 12px;border-radius:8px;border:1px solid #333;background:#222;color:#fff;font-size:13px;cursor:pointer;}.pbar .go{background:#16a34a;border-color:#16a34a;font-weight:700;}@media print{.pbar{display:none;}}</style></head><body><div class="pbar"><button class="go" onclick="window.print()">🖨 Save as PDF</button><button onclick="adj(0.94)">➖ -6%</button><button onclick="adj(1.06)">➕ +6%</button></div><div id="root">${allSheetsHtml}</div><script>function adj(f){document.querySelectorAll('#root td').forEach(td=>{const s=parseFloat(getComputedStyle(td).fontSize)||11;td.style.fontSize=(s*f).toFixed(1)+'px';});document.querySelectorAll('#root tr').forEach(tr=>{if(tr.style.height)tr.style.height=(parseFloat(tr.style.height)*f).toFixed(1)+'px';});}<\/script></body></html>`;
    const blobUrl = URL.createObjectURL(new Blob([fullDoc], { type: 'text/html;charset=utf-8' }));

    const linkBtn = document.createElement('a');
    linkBtn.id = 'openPrintTabBtn';
    linkBtn.href = blobUrl;
    linkBtn.target = '_blank';
    linkBtn.className = 'btn green';
    linkBtn.textContent = '↗️ Open A4 Print Preview (Tap to Save PDF)';
    $('excelToPdfBtn').after(linkBtn);

    const pop = window.open(blobUrl, '_blank');
    if (pop) showToast('Print preview tab opened');
    else showToast('Tap the green "Open A4 Print Preview" button');
  } catch (err) {
    lastExcelError = err.message;
    $('excelErrorText').textContent = 'Excel Error: ' + err.message;
    $('excelErrorBox').classList.remove('hidden');
  }
};

if ($('excelToPdfBtn')) $('excelToPdfBtn').onclick = excelToPdfPrint;
