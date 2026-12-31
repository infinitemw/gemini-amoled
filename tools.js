const $ = (id) => document.getElementById(id);
let loadedXlsx = null;
let lastPickedFiles = [];
let lastImageFile = null;
let lastPdfFile = null;
let lastExcelError = '';

const LOGIC_AND_PROTOCOL = `---
[Reasoning & Output Protocol]
1. Adaptive Top-Down Reasoning (Whole -> Details):
- For simple/casual questions, answer concisely without fluff.
- For technical, coding, math/accounting, or file-editing tasks: FIRST inspect the entire structure, global constraints, hidden columns/rows, print areas, RTL/LTR direction, formulas, and edge cases; plan the architecture cleanly; then verify the final output end-to-end.
2. Output Format (so the companion toolbox turns your output into real files):
- Excel (.xlsx) edits/creation: put complete browser JavaScript inside a \`\`\`exceljs block using pre-loaded variables: workbook, ExcelJS, ws (sheet 1), copyColumnsBlock(ws, fromCol, toCol, fromRow, toRow, destStartCol), unhideCols(ws, fromCol, toCol). Always unhide hidden destination columns, copy/set widths, preserve or expand ws.pageSetup.printArea, and for single-page A4 set ws.pageSetup = { ...ws.pageSetup, paperSize: 9, fitToPage: true, fitToWidth: 1, fitToHeight: 1 }. No import/require/fs/writeFile.
- Multi-file code/Android/Web projects (for Termux unzip): wrap each file strictly as:
=== FILE: relative/path/to/file.ext ===
<full file content>
=== END FILE ===
- Interactive web tools/charts: put a complete self-contained \`\`\`html block.
- Word/PowerPoint: output clean structured Markdown (or \`\`\`docxjs / \`\`\`pptxgen code).`;

function showToast(msg) {
  const t = $('toast');
  t.textContent = msg;
  t.classList.remove('hidden');
  clearTimeout(showToast._t);
  showToast._t = setTimeout(() => t.classList.add('hidden'), 2600);
}

function downloadBlob(blob, filename) {
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url; a.download = filename; a.click();
  setTimeout(() => URL.revokeObjectURL(url), 1200);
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
  const s = typeof fromCol === 'string' ? colToNum(fromCol) : fromCol;
  const e = typeof toCol === 'string' ? colToNum(toCol) : toCol;
  for (let c = s; c <= e; c++) ws.getColumn(c).hidden = false;
}
function copyColumnsBlock(ws, fromCol, toCol, fromRow, toRow, destStartCol) {
  const sCol = typeof fromCol === 'string' ? colToNum(fromCol) : fromCol;
  const eCol = typeof toCol === 'string' ? colToNum(toCol) : toCol;
  const dCol = typeof destStartCol === 'string' ? colToNum(destStartCol) : destStartCol;
  const offset = dCol - sCol;
  for (let c = sCol; c <= eCol; c++) {
    const dc = ws.getColumn(c + offset);
    dc.hidden = false;
    dc.width = ws.getColumn(c).width || 14;
  }
  for (let r = fromRow; r <= toRow; r++) {
    const srcRow = ws.getRow(r);
    srcRow.hidden = false;
    for (let c = sCol; c <= eCol; c++) {
      const sc = srcRow.getCell(c), dc = srcRow.getCell(c + offset);
      if (sc.style) dc.style = JSON.parse(JSON.stringify(sc.style));
      if (sc.value && typeof sc.value === 'object' && sc.value.formula) {
        dc.value = { formula: shiftFormulaCols(sc.value.formula, offset) };
      } else dc.value = sc.value;
    }
  }
  const merges = [...(ws.model?.merges || [])];
  for (const m of merges) {
    const match = m.match(/^([A-Z]+)(\d+):([A-Z]+)(\d+)$/);
    if (!match) continue;
    const c1 = colToNum(match[1]), r1 = +match[2], c2 = colToNum(match[3]), r2 = +match[4];
    if (c1 >= sCol && c2 <= eCol && r1 >= fromRow && r2 <= toRow) {
      const nr = `${numToCol(c1 + offset)}${r1}:${numToCol(c2 + offset)}${r2}`;
      try { ws.unMergeCells(nr); } catch {}
      try { ws.mergeCells(nr); } catch {}
    }
  }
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
  wb.worksheets.forEach((ws, idx) => {
    const v0 = ws.views?.[0] || {}, ps = ws.pageSetup || {}, mg = ps.margins || {};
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
    for (let r = 1; r <= Math.min(ws.rowCount, 180); r++) if (ws.getRow(r).hidden) hiddenRows.push(r);
    if (hiddenRows.length) out += `HIDDEN_ROWS: ${hiddenRows.join(', ')}\n`;
    const merges = ws.model?.merges || [];
    if (merges.length) out += `Merges: ${merges.slice(0, 120).join(', ')}\n`;
    const fonts = new Set(), fmts = new Set();
    for (let r = 1; r <= Math.min(ws.rowCount, 140); r++) {
      const row = ws.getRow(r), cells = [];
      for (let c = 1; c <= Math.min(ws.columnCount || 24, 36); c++) {
        const cell = row.getCell(c);
        if (cell.master && cell.master.address !== cell.address) continue;
        if (cell.font?.name) fonts.add(`${cell.font.name} ${cell.font.size || ''}pt${cell.font.bold ? ' bold' : ''}`);
        if (cell.numFmt && cell.numFmt !== 'General') fmts.add(cell.numFmt);
        const v = cell.value;
        if (v !== null && v !== undefined && v !== '') {
          let s = '';
          if (typeof v === 'object' && v.formula) s = `=${v.formula}(res:${v.result ?? ''})`;
          else if (typeof v === 'object' && v.richText) s = v.richText.map((t) => t.text).join('');
          else s = String(v);
          const meta = [];
          if (cell.fill?.fgColor?.argb) meta.push(`bg:${cell.fill.fgColor.argb}`);
          if (cell.font?.bold) meta.push('B');
          if (cell.alignment?.wrapText) meta.push('wrap');
          if (cell.border?.top || cell.border?.left) meta.push('brd');
          cells.push(`${cell.address}:${s}${meta.length ? `[${meta.join(',')}]` : ''}`);
        }
      }
      if (cells.length) out += `R${r}${row.height ? `(h:${Math.round(row.height)})` : ''}: ${cells.join(' | ')}\n`;
    }
    if (fonts.size) out += `FontsUsed: ${[...fonts].slice(0, 10).join(' | ')}\n`;
    if (fmts.size) out += `NumberFormats: ${[...fmts].slice(0, 10).join(' | ')}\n`;
  });
  return out;
}

async function inspectArchive(buf, fileName, pathFilter) {
  if (!window.JSZip) return 'JSZip not loaded.';
  const zip = await window.JSZip.loadAsync(buf);
  const entries = Object.values(zip.files).filter((f) => !f.dir);
  let out = `[ARCHIVE: ${fileName} | Total files: ${entries.length}]\n`;
  out += 'File Tree:\n' + entries.slice(0, 250).map((f) => `- ${f.name}`).join('\n') + (entries.length > 250 ? `\n...(+${entries.length - 250} more)` : '') + '\n\n';
  const textExts = /\.(txt|md|json|properties|gradle|kts|kt|java|js|ts|jsx|tsx|html|css|scss|svg|yml|yaml|sh|sql|csv|version|xml|pro|cfg|ini)$/i;
  let budget = 140000;
  for (const entry of entries) {
    if (pathFilter && !entry.name.toLowerCase().includes(pathFilter.toLowerCase())) continue;
    if (!textExts.test(entry.name) && !entry.name.startsWith('META-INF/')) continue;
    if (budget <= 0) break;
    const u8 = await entry.async('uint8array');
    const sample = u8.slice(0, 800);
    if (sample.includes(0)) {
      out += `--- ${entry.name}: [Compiled Binary / Non-UTF8 (${u8.length} bytes)] ---\n`;
      continue;
    }
    const str = new TextDecoder('utf-8', { fatal: false }).decode(u8).slice(0, 25000);
    const block = `=== FILE: ${entry.name} ===\n${str}\n=== END FILE ===\n\n`;
    out += block;
    budget -= block.length;
  }
  return out;
}

async function inspectPdf(buf, fileName) {
  if (!window.pdfjsLib) return 'PDF.js not loaded.';
  window.pdfjsLib.GlobalWorkerOptions.workerSrc = 'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js';
  const pdf = await window.pdfjsLib.getDocument({ data: new Uint8Array(buf) }).promise;
  let out = `[PDF: ${fileName} | Pages: ${pdf.numPages}]\n`;
  for (let p = 1; p <= Math.min(pdf.numPages, 60); p++) {
    const page = await pdf.getPage(p);
    const tc = await page.getTextContent();
    const txt = tc.items.map((i) => i.str).join(' ').replace(/\s+/g, ' ').trim();
    out += `\n--- Page ${p} ---\n${txt}\n`;
  }
  return out;
}

async function runInspect(files) {
  lastPickedFiles = Array.from(files);
  const filter = $('zipFilterInput').value.trim();
  const badges = $('inspectBadges');
  badges.innerHTML = '';
  badges.classList.remove('hidden');
  $('zipFilterWrap').classList.add('hidden');
  $('quickMediaActions').classList.add('hidden');
  $('quickImgPdfBtn').classList.add('hidden');
  $('quickImgCompressBtn').classList.add('hidden');
  $('quickPdfPptxBtn').classList.add('hidden');
  lastImageFile = null; lastPdfFile = null;

  let combined = '';
  for (const file of lastPickedFiles) {
    const ext = file.name.split('.').pop().toLowerCase();
    const pill = document.createElement('span');
    pill.className = 'pill';
    pill.textContent = `${file.name} (${(file.size / 1024).toFixed(1)} KB)`;
    badges.appendChild(pill);

    if (ext === 'xlsx') {
      const buf = await file.arrayBuffer();
      loadedXlsx = { name: file.name, buffer: buf.slice(0) };
      $('baseXlsxStatus').textContent = `Base: ${file.name}`;
      combined += await inspectXlsx(buf, file.name) + '\n';
    } else if (['xls', 'ods', 'csv'].includes(ext)) {
      const buf = await file.arrayBuffer();
      const wb = window.XLSX.read(buf, { type: 'array' });
      combined += `[Spreadsheet: ${file.name}]\n`;
      wb.SheetNames.forEach((n) => { combined += `--- ${n} ---\n${window.XLSX.utils.sheet_to_csv(wb.Sheets[n])}\n`; });
    } else if (['apk', 'zip', 'aab', 'jar'].includes(ext)) {
      $('zipFilterWrap').classList.remove('hidden');
      const buf = await file.arrayBuffer();
      combined += await inspectArchive(buf, file.name, filter) + '\n';
    } else if (ext === 'pdf') {
      lastPdfFile = file;
      $('quickMediaActions').classList.remove('hidden');
      $('quickPdfPptxBtn').classList.remove('hidden');
      const buf = await file.arrayBuffer();
      combined += await inspectPdf(buf, file.name) + '\n';
    } else if (file.type.startsWith('image/')) {
      lastImageFile = file;
      $('quickMediaActions').classList.remove('hidden');
      $('quickImgPdfBtn').classList.remove('hidden');
      $('quickImgCompressBtn').classList.remove('hidden');
      const dims = await new Promise((res) => {
        const img = new Image(), u = URL.createObjectURL(file);
        img.onload = () => { URL.revokeObjectURL(u); res(`${img.naturalWidth}x${img.naturalHeight}`); };
        img.onerror = () => res('unknown');
        img.src = u;
      });
      combined += `[Image: ${file.name} | Resolution: ${dims} | Size: ${(file.size / 1024).toFixed(1)} KB — attach image directly in AI Studio too]\n`;
    } else {
      const txt = await file.text();
      combined += `=== FILE: ${file.name} ===\n${txt.slice(0, 120000)}\n=== END FILE ===\n\n`;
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
  const files = [];
  const used = new Set();
  const addFile = (path, content) => {
    let p = path.trim().replace(/^\/+/, '').replace(/[`*"':]/g, '');
    if (!p) return;
    let c = content.replace(/^\s*```[\w-]*\r?\n/, '').replace(/\r?\n```\s*$/, '');
    while (used.has(p)) p = 'dup-' + p;
    used.add(p);
    files.push({ path: p, content: c });
  };

  const markerRe = /===\s*FILE:\s*([^\n=]+?)\s*===\r?\n([\s\S]*?)(?=(?:\r?\n===\s*END FILE\s*===|\r?\n===\s*FILE:|$))/g;
  let m;
  while ((m = markerRe.exec(text)) !== null) addFile(m[1], m[2]);

  if (!files.length) {
    const codeRe = /(?:^|\n)(?:[*#`\s]*([\w./-]+\.[a-z0-9]{1,8})[*`:\s]*\n)?```([\w-]*)\r?\n([\s\S]*?)```/gi;
    let idx = 0;
    while ((m = codeRe.exec(text)) !== null) {
      idx++;
      let path = m[1] || '';
      const lang = (m[2] || 'txt').toLowerCase();
      const body = m[3] || '';
      if (!path) {
        const first = body.split('\n')[0] || '';
        const cm = first.match(/^(?:\/\/|#|<!--|\/\*)\s*([\w./-]+\.[a-z0-9]{1,8})/i);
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
  return fallback;
}

function analyzeBuildText() {
  const txt = $('buildInput').value;
  const proj = parseProjectFiles(txt);
  const hasExcel = !!extractCodeByLang(txt, ['exceljs']);
  const hasTables = /^\s*\|.+\|\s*$/m.test(txt);
  const tags = [];
  if (proj.length) tags.push(`${proj.length} file(s) for ZIP`);
  if (hasExcel) tags.push('ExcelJS script');
  if (hasTables) tags.push('Markdown table(s)');
  $('buildDetected').textContent = tags.length ? 'Detected: ' + tags.join(' · ') : 'Paste AI Studio response below';
  $('zipFilesList').innerHTML = proj.length ? proj.map((f) => `• ${f.path} (${f.content.length} chars)`).join('<br>') : '';
}

async function buildZipBundle() {
  if (!window.JSZip) return showToast('JSZip not loaded');
  const files = parseProjectFiles($('buildInput').value);
  if (!files.length) return showToast('No === FILE: === or code blocks detected');
  const zip = new window.JSZip();
  files.forEach((f) => zip.file(f.path, f.content));
  let zipName = $('zipNameInput').value.trim() || 'Project.zip';
  if (!zipName.endsWith('.zip')) zipName += '.zip';
  localStorage.setItem('tools_last_zipname', zipName);
  const blob = await zip.generateAsync({ type: 'blob' });
  downloadBlob(blob, zipName);
  $('termuxCmdWrap').classList.remove('hidden');
  $('termuxCmdBox').textContent = `unzip -o ~/storage/downloads/${zipName} && git add -A && git commit -m "update" && git push`;
  showToast(`Downloaded ${zipName} (${files.length} files)`);
}

async function runExcelScript() {
  if (!window.ExcelJS) return showToast('ExcelJS not loaded');
  const code = extractCodeByLang($('buildInput').value, ['exceljs', 'js', 'javascript']);
  if (!code) return showToast('No exceljs or js code block found');
  $('excelErrorBox').classList.add('hidden');
  try {
    const wb = new window.ExcelJS.Workbook();
    if (loadedXlsx?.buffer) await wb.xlsx.load(loadedXlsx.buffer.slice(0));
    const AsyncFn = Object.getPrototypeOf(async function () {}).constructor;
    const fn = new AsyncFn('workbook', 'ExcelJS', 'ws', 'copyColumnsBlock', 'unhideCols', code);
    const customName = await fn(wb, window.ExcelJS, wb.worksheets[0], copyColumnsBlock, unhideCols);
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

function parseMarkdownTables(md) {
  const lines = md.split(/\r?\n/), tables = [];
  let cur = [];
  const flush = () => {
    if (cur.length >= 2 && /^\s*\|?[\s:-]+\|/.test(cur[1])) {
      const rows = cur.filter((_, i) => i !== 1).map((l) => l.replace(/^\s*\||\|\s*$/g, '').split('|').map((c) => c.trim()));
      if (rows.length) tables.push(rows);
    }
    cur = [];
  };
  for (const l of lines) {
    if (l.trim().includes('|')) cur.push(l);
    else flush();
  }
  flush();
  return tables;
}

function exportTables(asCsv) {
  const txt = $('buildInput').value;
  const tables = parseMarkdownTables(txt);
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
    window.XLSX.writeFile(wb, `tables-${Date.now()}.xlsx`);
    return showToast('Excel created from tables');
  }
  const jsonCode = extractCodeByLang(txt, ['json']);
  if (jsonCode) {
    try {
      const arr = JSON.parse(jsonCode);
      if (Array.isArray(arr)) {
        const ws = window.XLSX.utils.json_to_sheet(arr);
        ws['!views'] = [{ rightToLeft: true }];
        window.XLSX.utils.book_append_sheet(wb, ws, 'Data');
        window.XLSX.writeFile(wb, `data-${Date.now()}.xlsx`);
        return showToast('Excel created from JSON');
      }
    } catch {}
  }
  showToast('No Markdown tables or JSON arrays found');
}

async function buildWordDoc() {
  if (!window.docx) return showToast('docx library not loaded');
  const txt = $('buildInput').value.trim();
  if (!txt) return showToast('Paste text or docxjs code first');
  const code = extractCodeByLang(txt, ['docxjs', 'docx']);
  if (code) {
    try {
      const AsyncFn = Object.getPrototypeOf(async function () {}).constructor;
      const fn = new AsyncFn('docx', code);
      const doc = await fn(window.docx);
      const blob = await window.docx.Packer.toBlob(doc);
      return downloadBlob(blob, `document-${Date.now()}.docx`);
    } catch (e) { return showToast('docxjs error: ' + e.message); }
  }
  const { Document, Packer, Paragraph, TextRun, HeadingLevel } = window.docx;
  const children = txt.split(/\r?\n/).map((line) => {
    const clean = line.replace(/\*\*/g, '');
    const isRTL = /[\u0600-\u06FF]/.test(clean);
    const hMatch = clean.match(/^(#{1,3})\s+(.*)/);
    if (hMatch) {
      const lv = hMatch[1].length === 1 ? HeadingLevel.HEADING_1 : hMatch[1].length === 2 ? HeadingLevel.HEADING_2 : HeadingLevel.HEADING_3;
      return new Paragraph({ heading: lv, bidirectional: isRTL, children: [new TextRun({ text: hMatch[2], rightToLeft: isRTL })] });
    }
    const bullet = clean.match(/^[-*]\s+(.*)/);
    return new Paragraph({
      bullet: bullet ? { level: 0 } : undefined,
      bidirectional: isRTL,
      children: [new TextRun({ text: bullet ? bullet[1] : clean, rightToLeft: isRTL })]
    });
  });
  const doc = new Document({ sections: [{ children }] });
  const blob = await Packer.toBlob(doc);
  downloadBlob(blob, `document-${Date.now()}.docx`);
  showToast('Word (.docx) downloaded');
}

async function buildPptxDoc() {
  if (!window.PptxGenJS) return showToast('PptxGenJS not loaded');
  const txt = $('buildInput').value.trim();
  if (!txt) return showToast('Paste content or pptxgen code first');
  const code = extractCodeByLang(txt, ['pptxgen', 'pptx']);
  if (code) {
    try {
      const pptx = new window.PptxGenJS();
      const AsyncFn = Object.getPrototypeOf(async function () {}).constructor;
      const fn = new AsyncFn('pptx', 'PptxGenJS', code);
      await fn(pptx, window.PptxGenJS);
      await pptx.writeFile({ fileName: `presentation-${Date.now()}.pptx` });
      return showToast('PowerPoint downloaded');
    } catch (e) { return showToast('pptxgen error: ' + e.message); }
  }
  const pptx = new window.PptxGenJS();
  const sections = txt.split(/\n(?=##?\s|---\s*$)/m).filter((s) => s.trim());
  sections.forEach((sec) => {
    const lines = sec.replace(/^---\s*/, '').trim().split(/\r?\n/);
    const title = lines[0].replace(/^#+\s*/, '').replace(/\*\*/g, '');
    const body = lines.slice(1).join('\n').replace(/\*\*/g, '').trim();
    const isRTL = /[\u0600-\u06FF]/.test(sec);
    const slide = pptx.addSlide();
    slide.background = { color: '0F172A' };
    slide.addText(title, { x: 0.6, y: 0.5, w: 8.8, h: 1, fontSize: 24, bold: true, color: '93C5FD', align: isRTL ? 'right' : 'left', rtlMode: isRTL });
    if (body) slide.addText(body, { x: 0.6, y: 1.6, w: 8.8, h: 3.6, fontSize: 15, color: 'F3F4F6', align: isRTL ? 'right' : 'left', rtlMode: isRTL, valign: 'top' });
  });
  await pptx.writeFile({ fileName: `slides-${Date.now()}.pptx` });
  showToast('PowerPoint (.pptx) downloaded');
}

function buildPrintablePdf() {
  const txt = $('buildInput').value.trim();
  if (!txt) return showToast('Paste Markdown or text first');
  let html = window.marked && window.DOMPurify ? window.DOMPurify.sanitize(window.marked.parse(txt)) : `<pre>${txt}</pre>`;
  if (window.katex) {
    html = html.replace(/\$\$([\s\S]+?)\$\$|\$([^$\n]+?)\$/g, (m, d1, d2) => {
      try { return window.katex.renderToString((d1 || d2).trim(), { displayMode: !!d1, throwOnError: false }); } catch { return m; }
    });
  }
  const pa = $('printArea');
  pa.innerHTML = html;
  pa.querySelectorAll('p,li,h1,h2,h3,table').forEach((el) => el.setAttribute('dir', /[\u0600-\u06FF]/.test(el.textContent) ? 'rtl' : 'ltr'));
  window.print();
}

document.addEventListener('DOMContentLoaded', () => {
  const savedZip = localStorage.getItem('tools_last_zipname');
  if (savedZip) $('zipNameInput').value = savedZip;

  document.querySelectorAll('.tab-btn').forEach((btn) => {
    btn.onclick = () => {
      document.querySelectorAll('.tab-btn, .tab-panel').forEach((x) => x.classList.remove('active'));
      btn.classList.add('active');
      $('tab-' + btn.dataset.tab).classList.add('active');
    };
  });

  $('pickFileBtn').onclick = () => $('inspectFileInput').click();
  $('inspectFileInput').onchange = (e) => { if (e.target.files?.length) runInspect(e.target.files); e.target.value = ''; };
  $('rescanBtn').onclick = () => { if (lastPickedFiles.length) runInspect(lastPickedFiles); };
  $('includeLogicToggle').onchange = () => { if (updateInspectBox._raw) updateInspectBox(updateInspectBox._raw); };
  $('clearInspectBtn').onclick = () => { lastPickedFiles = []; $('inspectOutput').value = ''; $('inspectBadges').classList.add('hidden'); $('inspectStats').textContent = 'Cleared'; };
  $('copyInspectBtn').onclick = () => { navigator.clipboard.writeText($('inspectOutput').value); showToast('Copied full inspection for AI Studio'); };

  $('quickImgPdfBtn').onclick = async () => {
    if (!lastImageFile || !window.jspdf) return;
    const img = new Image(), u = URL.createObjectURL(lastImageFile);
    img.onload = () => {
      URL.revokeObjectURL(u);
      const orient = img.width > img.height ? 'l' : 'p';
      const pdf = new window.jspdf.jsPDF({ orientation: orient, unit: 'px', format: [img.width, img.height] });
      pdf.addImage(img, 'JPEG', 0, 0, img.width, img.height);
      pdf.save(lastImageFile.name.replace(/\.\w+$/, '.pdf'));
      showToast('Image converted to PDF');
    };
    img.src = u;
  };

  $('quickImgCompressBtn').onclick = () => {
    if (!lastImageFile) return;
    const img = new Image(), u = URL.createObjectURL(lastImageFile);
    img.onload = () => {
      URL.revokeObjectURL(u);
      const c = document.createElement('canvas'), max = 1600;
      let w = img.width, h = img.height;
      if (w > max || h > max) { const s = max / Math.max(w, h); w = Math.round(w * s); h = Math.round(h * s); }
      c.width = w; c.height = h;
      c.getContext('2d').drawImage(img, 0, 0, w, h);
      c.toBlob((b) => downloadBlob(b, 'compressed-' + lastImageFile.name.replace(/\.\w+$/, '.jpg')), 'image/jpeg', 0.82);
    };
    img.src = u;
  };

  $('quickPdfPptxBtn').onclick = async () => {
    if (!lastPdfFile || !window.pdfjsLib || !window.PptxGenJS) return;
    showToast('Converting PDF pages to slides...');
    window.pdfjsLib.GlobalWorkerOptions.workerSrc = 'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js';
    const pdf = await window.pdfjsLib.getDocument({ data: new Uint8Array(await lastPdfFile.arrayBuffer()) }).promise;
    const pptx = new window.PptxGenJS();
    const vp1 = (await pdf.getPage(1)).getViewport({ scale: 1 });
    pptx.defineLayout({ name: 'PDF', width: Math.min(56, vp1.width / 72), height: Math.min(56, vp1.height / 72) });
    pptx.layout = 'PDF';
    for (let p = 1; p <= Math.min(pdf.numPages, 35); p++) {
      const page = await pdf.getPage(p), vp = page.getViewport({ scale: 1.5 });
      const c = document.createElement('canvas'); c.width = vp.width; c.height = vp.height;
      await page.render({ canvasContext: c.getContext('2d'), viewport: vp }).promise;
      pptx.addSlide().addImage({ data: c.toDataURL('image/jpeg', 0.88), x: 0, y: 0, w: '100%', h: '100%' });
    }
    await pptx.writeFile({ fileName: lastPdfFile.name.replace(/\.pdf$/i, '.pptx') });
    showToast('PDF converted to PowerPoint');
  };

  $('pasteBuildBtn').onclick = async () => {
    try { $('buildInput').value = await navigator.clipboard.readText(); analyzeBuildText(); }
    catch { showToast('Tap inside the box and paste manually'); }
  };
  $('clearBuildBtn').onclick = () => { $('buildInput').value = ''; $('excelErrorBox').classList.add('hidden'); analyzeBuildText(); };
  $('buildInput').oninput = analyzeBuildText;
  $('buildZipBtn').onclick = buildZipBundle;
  $('copyTermuxCmdBtn').onclick = () => { navigator.clipboard.writeText($('termuxCmdBox').textContent); showToast('Termux command copied'); };

  $('pickBaseXlsxBtn').onclick = () => $('baseXlsxInput').click();
  $('baseXlsxInput').onchange = async (e) => {
    const f = e.target.files?.[0];
    if (!f) return;
    loadedXlsx = { name: f.name, buffer: await f.arrayBuffer() };
    $('baseXlsxStatus').textContent = `Base: ${f.name}`;
    showToast('Base Excel loaded');
  };
  $('runExcelBtn').onclick = runExcelScript;
  $('copyExcelErrBtn').onclick = () => { navigator.clipboard.writeText(`ExcelJS script threw this error:\n${lastExcelError}\nInspect full sheet structure and fix inside \`\`\`exceljs.`); showToast('Error copied'); };
  $('exportTablesXlsxBtn').onclick = () => exportTables(false);
  $('exportTablesCsvBtn').onclick = () => exportTables(true);
  $('buildDocxBtn').onclick = buildWordDoc;
  $('buildPptxBtn').onclick = buildPptxDoc;
  $('buildPdfBtn').onclick = buildPrintablePdf;
  $('buildMdBtn').onclick = () => downloadBlob(new Blob([$('buildInput').value], { type: 'text/markdown;charset=utf-8' }), `output-${Date.now()}.md`);

  $('pullHtmlBtn').onclick = () => {
    const html = extractCodeByLang($('buildInput').value, ['html', 'htm']);
    if (!html) return showToast('No HTML code found in Build tab');
    $('artifactInput').value = html;
    $('artifactFrame').srcdoc = html;
  };
  $('runArtifactBtn').onclick = () => { $('artifactFrame').srcdoc = $('artifactInput').value; };
  $('fullscreenArtifactBtn').onclick = () => $('artifactFrameWrap').classList.toggle('fullscreen');
  $('downloadHtmlBtn').onclick = () => downloadBlob(new Blob([$('artifactInput').value], { type: 'text/html;charset=utf-8' }), `artifact-${Date.now()}.html`);

  $('copyStandaloneLogicBtn').onclick = () => { navigator.clipboard.writeText(LOGIC_AND_PROTOCOL); showToast('Logic & protocol prompt copied'); };
  $('jsonPrettyBtn').onclick = () => { try { $('jsonInput').value = JSON.stringify(JSON.parse($('jsonInput').value), null, 2); showToast('Valid JSON'); } catch (e) { showToast('Invalid JSON: ' + e.message); } };
  $('jsonMinBtn').onclick = () => { try { $('jsonInput').value = JSON.stringify(JSON.parse($('jsonInput').value)); } catch (e) { showToast('Invalid JSON: ' + e.message); } };
  $('b64EncBtn').onclick = () => { $('b64Input').value = btoa(unescape(encodeURIComponent($('b64Input').value))); };
  $('b64DecBtn').onclick = () => { try { $('b64Input').value = decodeURIComponent(escape(atob($('b64Input').value.trim()))); } catch { showToast('Invalid Base64'); } };
});

const _origExtractCode = extractCodeByLang;
extractCodeByLang = function (text, langs) {
  const found = _origExtractCode(text, langs);
  if (found) return found;
  if (langs.includes('exceljs') && /(workbook|ExcelJS|copyColumnsBlock|unhideCols|getWorksheet|getCell|getColumn)\b/.test(text)) {
    return text;
  }
  return '';
};

analyzeBuildText = function () {
  const txt = $('buildInput').value;
  const proj = parseProjectFiles(txt);
  const hasExcel = !!extractCodeByLang(txt, ['exceljs']);
  const hasTables = /^\s*\|.+\|\s*$/m.test(txt);
  const tags = [];
  if (hasExcel) tags.push('ExcelJS script');
  if (proj.length) tags.push(`${proj.length} file(s) for ZIP`);
  if (hasTables) tags.push('Markdown table(s)');
  $('buildDetected').textContent = tags.length ? 'Detected: ' + tags.join(' · ') : 'Paste AI Studio response below';
  $('zipFilesList').innerHTML = proj.length ? proj.map((f) => `• ${f.path} (${f.content.length} chars)`).join('<br>') : '';
};

runExcelScript = async function () {
  if (!window.ExcelJS) return showToast('ExcelJS not loaded');
  let code = extractCodeByLang($('buildInput').value, ['exceljs', 'js', 'javascript']);
  if (!code) return showToast('No exceljs or js code block found');
  code = code.replace(/^\s*(?:import|const|let|var)\s+.*(?:require\(['"]exceljs['"]\)|from\s+['"]exceljs['"]).*;?\s*$/gm, '');
  $('excelErrorBox').classList.add('hidden');
  try {
    const wb = new window.ExcelJS.Workbook();
    if (loadedXlsx?.buffer) await wb.xlsx.load(loadedXlsx.buffer.slice(0));
    const AsyncFn = Object.getPrototypeOf(async function () {}).constructor;
    const fn = new AsyncFn('workbook', 'ExcelJS', 'ws', 'copyColumnsBlock', 'unhideCols', `{\n${code}\n}`);
    const customName = await fn(wb, window.ExcelJS, wb.worksheets[0], copyColumnsBlock, unhideCols);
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
};

document.addEventListener('DOMContentLoaded', () => {
  const frame = $('artifactFrame');
  if (frame && !frame.getAttribute('srcdoc')) {
    frame.srcdoc = '<!doctype html><html><body style="margin:0;background:#000;color:#666;font-family:system-ui,sans-serif;display:grid;place-items:center;height:100vh;font-size:13px">Paste HTML / Game / Canvas / SVG code above and tap Run</body></html>';
  }

  const runBtn = $('runArtifactBtn');
  if (runBtn && !$('recordCanvasBtn')) {
    const recBtn = document.createElement('button');
    recBtn.id = 'recordCanvasBtn';
    recBtn.className = 'btn sm';
    recBtn.textContent = '🎬 Record (5s)';
    recBtn.onclick = () => {
      try {
        const doc = frame.contentDocument;
        const canvas = doc?.querySelector('canvas');
        if (!canvas || !canvas.captureStream) return showToast('No <canvas> animation found in preview');
        const stream = canvas.captureStream(30);
        const rec = new MediaRecorder(stream, { mimeType: 'video/webm' });
        const chunks = [];
        rec.ondataavailable = (e) => { if (e.data.size) chunks.push(e.data); };
        rec.onstop = () => {
          downloadBlob(new Blob(chunks, { type: 'video/webm' }), `animation-${Date.now()}.webm`);
          recBtn.textContent = '🎬 Record (5s)';
          showToast('Video (.webm) downloaded');
        };
        rec.start();
        recBtn.textContent = '⏺ Recording...';
        setTimeout(() => rec.stop(), 5000);
      } catch (e) { showToast('Record error: ' + e.message); }
    };

    const svgBtn = document.createElement('button');
    svgBtn.id = 'svgPngBtn';
    svgBtn.className = 'btn sm';
    svgBtn.textContent = '🖼 SVG → PNG';
    svgBtn.onclick = () => {
      const src = $('artifactInput').value;
      const m = src.match(/<svg[\s\S]*?<\/svg>/i);
      if (!m) return showToast('No <svg> found in code');
      const blob = new Blob([m[0]], { type: 'image/svg+xml;charset=utf-8' });
      const url = URL.createObjectURL(blob);
      const img = new Image();
      img.onload = () => {
        const c = document.createElement('canvas');
        c.width = (img.width || 512) * 2;
        c.height = (img.height || 512) * 2;
        c.getContext('2d').drawImage(img, 0, 0, c.width, c.height);
        c.toBlob((b) => downloadBlob(b, `graphic-${Date.now()}.png`), 'image/png');
        URL.revokeObjectURL(url);
        showToast('PNG downloaded');
      };
      img.src = url;
    };

    runBtn.after(svgBtn);
    runBtn.after(recBtn);
  }
});

(function initPdfStudio() {
  let pdfSrcBytes = null;
  let pdfJsDoc = null;
  let pdfFileName = 'document.pdf';
  let totalPages = 0;
  let deletedPages = new Set();

  function getKeptPages() {
    const arr = [];
    for (let p = 1; p <= totalPages; p++) if (!deletedPages.has(p)) arr.push(p);
    return arr;
  }

  function updateKeptBadge() {
    const kept = getKeptPages();
    $('pdfKeptCount').textContent = `${kept.length} / ${totalPages} kept`;
  }

  function updateCropGuide() {
    const t = +$('cropTop').value, b = +$('cropBottom').value, l = +$('cropLeft').value, r = +$('cropRight').value;
    $('lblCropTop').textContent = t;
    $('lblCropBottom').textContent = b;
    $('lblCropLeft').textContent = l;
    $('lblCropRight').textContent = r;
    const g = $('pdfCropGuide');
    g.style.top = t + '%';
    g.style.bottom = b + '%';
    g.style.left = l + '%';
    g.style.right = r + '%';
  }

  async function renderCropPreview() {
    if (!pdfJsDoc) return;
    const pNum = Number($('cropPreviewPageSelect').value || 1);
    const page = await pdfJsDoc.getPage(pNum);
    const vp = page.getViewport({ scale: 0.8 });
    const c = $('pdfCropCanvas');
    c.width = vp.width;
    c.height = vp.height;
    await page.render({ canvasContext: c.getContext('2d'), viewport: vp }).promise;
    updateCropGuide();
  }

  async function renderThumbnails() {
    const grid = $('pdfPagesGrid');
    grid.innerHTML = '';
    const sel = $('cropPreviewPageSelect');
    sel.innerHTML = '';
    for (let p = 1; p <= totalPages; p++) {
      const opt = document.createElement('option');
      opt.value = p; opt.textContent = `Page ${p}`;
      sel.appendChild(opt);

      const card = document.createElement('div');
      card.className = 'pdf-page-card' + (deletedPages.has(p) ? ' deleted' : '');
      const canvas = document.createElement('canvas');
      const foot = document.createElement('div');
      foot.className = 'pdf-page-foot';
      foot.innerHTML = `<span>P.${p}</span><button class="pdf-del-btn" type="button">🗑</button>`;
      foot.querySelector('button').onclick = () => {
        if (deletedPages.has(p)) deletedPages.delete(p);
        else deletedPages.add(p);
        card.classList.toggle('deleted', deletedPages.has(p));
        updateKeptBadge();
      };
      card.append(canvas, foot);
      grid.appendChild(card);

      pdfJsDoc.getPage(p).then((page) => {
        const vp = page.getViewport({ scale: 0.25 });
        canvas.width = vp.width; canvas.height = vp.height;
        page.render({ canvasContext: canvas.getContext('2d'), viewport: vp });
      });
    }
    updateKeptBadge();
    renderCropPreview();
  }

  function applyCropToPage(page, tPct, bPct, lPct, rPct) {
    if (!tPct && !bPct && !lPct && !rPct) return;
    const box = page.getCropBox() || page.getMediaBox();
    const rot = (((page.getRotation()?.angle || 0) % 360) + 360) % 360;
    let uT = tPct, uB = bPct, uL = lPct, uR = rPct;
    if (rot === 90) { uL = tPct; uR = bPct; uB = lPct; uT = rPct; }
    else if (rot === 180) { uT = bPct; uB = tPct; uL = rPct; uR = lPct; }
    else if (rot === 270) { uR = tPct; uL = bPct; uT = lPct; uB = rPct; }
    const nx = box.x + (uL / 100) * box.width;
    const ny = box.y + (uB / 100) * box.height;
    const nw = Math.max(20, box.width * (1 - (uL + uR) / 100));
    const nh = Math.max(20, box.height * (1 - (uT + uB) / 100));
    page.setCropBox(nx, ny, nw, nh);
    page.setMediaBox(nx, ny, nw, nh);
  }

  function pagesToRangeStr(arr) {
    if (!arr.length) return '';
    const parts = [];
    let s = arr[0], e = arr[0];
    for (let i = 1; i < arr.length; i++) {
      if (arr[i] === e + 1) e = arr[i];
      else { parts.push(s === e ? `${s}` : `${s}-${e}`); s = e = arr[i]; }
    }
    parts.push(s === e ? `${s}` : `${s}-${e}`);
    return parts.join('-').includes(',') ? parts.join('+') : parts.join(',');
  }

  function fillSplitIntoN(n) {
    const kept = getKeptPages();
    if (!kept.length) return showToast('No kept pages selected');
    const groups = [];
    const base = Math.floor(kept.length / n), rem = kept.length % n;
    let idx = 0;
    for (let i = 0; i < n; i++) {
      const size = base + (i < rem ? 1 : 0);
      if (size > 0) {
        const chunk = kept.slice(idx, idx + size);
        idx += size;
        const runs = [];
        let s = chunk[0], e = chunk[0];
        for (let j = 1; j < chunk.length; j++) {
          if (chunk[j] === e + 1) e = chunk[j];
          else { runs.push(s === e ? `${s}` : `${s}-${e}`); s = e = chunk[j]; }
        }
        runs.push(s === e ? `${s}` : `${s}-${e}`);
        groups.push(runs.join('+'));
      }
    }
    $('pdfRangeInput').value = groups.join(', ');
    buildSplitPdfs();
  }

  function parseGroups(str) {
    return str.split(',').map((g) => {
      const pages = [];
      g.split('+').forEach((tok) => {
        const m = tok.trim().match(/^(\d+)(?:\s*-\s*(\d+))?$/);
        if (!m) return;
        const a = +m[1], b = m[2] ? +m[2] : a;
        for (let p = Math.min(a, b); p <= Math.max(a, b); p++) {
          if (p >= 1 && p <= totalPages) pages.push(p);
        }
      });
      return pages;
    }).filter((g) => g.length > 0);
  }

  async function buildSplitPdfs() {
    if (!pdfSrcBytes || !window.PDFLib) return showToast('Load a PDF first');
    const rangeStr = $('pdfRangeInput').value.trim();
    if (!rangeStr) return showToast('Enter ranges or tap Split 3 Parts');
    const groups = parseGroups(rangeStr);
    if (!groups.length) return showToast('Invalid page ranges');

    const t = +$('cropTop').value, b = +$('cropBottom').value, l = +$('cropLeft').value, r = +$('cropRight').value;
    if (t + b >= 95 || l + r >= 95) return showToast('Crop values too large');

    const outBox = $('pdfOutputList');
    outBox.innerHTML = '<span class="muted">Building PDFs...</span>';
    const srcDoc = await window.PDFLib.PDFDocument.load(pdfSrcBytes);
    const builtFiles = [];
    const baseName = pdfFileName.replace(/\.pdf$/i, '');

    for (let i = 0; i < groups.length; i++) {
      const newDoc = await window.PDFLib.PDFDocument.create();
      const copied = await newDoc.copyPages(srcDoc, groups[i].map((p) => p - 1));
      copied.forEach((pg) => {
        applyCropToPage(pg, t, b, l, r);
        newDoc.addPage(pg);
      });
      const bytes = await newDoc.save();
      const name = `${baseName}-part${i + 1}.pdf`;
      builtFiles.push({ name, bytes });
    }

    outBox.innerHTML = '';
    builtFiles.forEach((f, idx) => {
      const btn = document.createElement('button');
      btn.className = 'btn green sm';
      btn.textContent = `⬇ Part ${idx + 1} (${groups[idx].length}p)`;
      btn.onclick = () => downloadBlob(new Blob([f.bytes], { type: 'application/pdf' }), f.name);
      outBox.appendChild(btn);
    });

    if (builtFiles.length > 1 && window.JSZip) {
      const zipBtn = document.createElement('button');
      zipBtn.className = 'btn primary sm';
      zipBtn.textContent = '📦 Download All (.zip)';
      zipBtn.onclick = async () => {
        const zip = new window.JSZip();
        builtFiles.forEach((f) => zip.file(f.name, f.bytes));
        downloadBlob(await zip.generateAsync({ type: 'blob' }), `${baseName}-parts.zip`);
      };
      outBox.appendChild(zipBtn);
    }
    showToast(`Ready: ${builtFiles.length} PDF file(s)`);
  }

  document.addEventListener('DOMContentLoaded', () => {
    $('pickPdfEditBtn').onclick = () => $('pdfEditInput').click();
    $('pdfEditInput').onchange = async (e) => {
      const file = e.target.files?.[0];
      e.target.value = '';
      if (!file) return;
      if (!window.pdfjsLib || !window.PDFLib) return showToast('PDF libraries still loading');
      pdfFileName = file.name;
      pdfSrcBytes = new Uint8Array(await file.arrayBuffer());
      window.pdfjsLib.GlobalWorkerOptions.workerSrc = 'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js';
      pdfJsDoc = await window.pdfjsLib.getDocument({ data: pdfSrcBytes.slice() }).promise;
      totalPages = pdfJsDoc.numPages;
      deletedPages.clear();
      $('pdfEditInfo').textContent = `${file.name} (${totalPages} pages)`;
      $('pdfWorkspace').classList.remove('hidden');
      $('pdfOutputList').innerHTML = '';
      $('pdfRangeInput').value = `1-${totalPages}`;
      await renderThumbnails();
    };

    $('pdfRestoreAllBtn').onclick = () => {
      deletedPages.clear();
      document.querySelectorAll('.pdf-page-card').forEach((c) => c.classList.remove('deleted'));
      updateKeptBadge();
    };
    ['cropTop', 'cropBottom', 'cropLeft', 'cropRight'].forEach((id) => {
      $(id).oninput = updateCropGuide;
    });
    $('cropPreviewPageSelect').onchange = renderCropPreview;
    $('resetCropBtn').onclick = () => {
      ['cropTop', 'cropBottom', 'cropLeft', 'cropRight'].forEach((id) => { $(id).value = 0; });
      updateCropGuide();
    };
    $('split3Btn').onclick = () => fillSplitIntoN(3);
    $('split2Btn').onclick = () => fillSplitIntoN(2);
    $('export1PdfBtn').onclick = () => fillSplitIntoN(1);
    $('buildSplitPdfsBtn').onclick = buildSplitPdfs;
  });
})();

(function installApkAnalyzer() {
  const utf8Dec = new TextDecoder('utf-8', { fatal: false });
  const utf16Dec = new TextDecoder('utf-16le', { fatal: false });

  function readResStringPool(dv, poolOff) {
    const out = [];
    try {
      if (dv.getUint16(poolOff, true) !== 0x0001) return out;
      const hdr = dv.getUint16(poolOff + 2, true);
      const count = Math.min(dv.getUint32(poolOff + 8, true), 20000);
      const flags = dv.getUint32(poolOff + 16, true);
      const strStart = dv.getUint32(poolOff + 20, true);
      const isUtf8 = (flags & 0x100) !== 0;
      for (let i = 0; i < count; i++) {
        let p = poolOff + strStart + dv.getUint32(poolOff + hdr + i * 4, true);
        if (p < 0 || p >= dv.byteLength - 2) { out.push(''); continue; }
        if (isUtf8) {
          if (dv.getUint8(p++) & 0x80) p++;
          let len = dv.getUint8(p++);
          if (len & 0x80) len = ((len & 0x7f) << 8) | dv.getUint8(p++);
          len = Math.min(len, dv.byteLength - p);
          out.push(len > 0 ? utf8Dec.decode(new Uint8Array(dv.buffer, dv.byteOffset + p, len)) : '');
        } else {
          let len = dv.getUint16(p, true); p += 2;
          if (len & 0x8000) { len = ((len & 0x7fff) << 16) | dv.getUint16(p, true); p += 2; }
          const bytes = Math.min(len * 2, dv.byteLength - p);
          out.push(bytes > 0 ? utf16Dec.decode(new Uint8Array(dv.buffer, dv.byteOffset + p, bytes)) : '');
        }
      }
    } catch {}
    return out;
  }

  function decodeAXML(u8) {
    try {
      const dv = new DataView(u8.buffer, u8.byteOffset, u8.byteLength);
      if (u8.length < 16 || dv.getUint16(0, true) !== 0x0003) return '';
      let pos = dv.getUint16(2, true), strings = [], xml = '', depth = 0;
      while (pos + 8 <= u8.length) {
        const type = dv.getUint16(pos, true);
        const hdr = dv.getUint16(pos + 2, true);
        const size = dv.getUint32(pos + 4, true);
        if (size < 8 || pos + size > u8.length) break;
        if (type === 0x0001) {
          strings = readResStringPool(dv, pos);
        } else if (type === 0x0102 && pos + 36 <= u8.length) {
          const nameIdx = dv.getInt32(pos + 20, true);
          const attrStart = dv.getUint16(pos + 24, true);
          const attrSize = dv.getUint16(pos + 26, true);
          const attrCount = dv.getUint16(pos + 28, true);
          const tag = strings[nameIdx] || 'tag';
          let attrs = '', ap = pos + 16 + attrStart;
          for (let a = 0; a < attrCount && ap + attrSize <= pos + size; a++) {
            const an = strings[dv.getInt32(ap + 4, true)] || 'attr';
            const rv = dv.getInt32(ap + 8, true);
            const dt = dv.getUint8(ap + 15);
            const data = dv.getInt32(ap + 16, true);
            let val = '';
            if (rv >= 0 && strings[rv] !== undefined) val = strings[rv];
            else if (dt === 3 && strings[data] !== undefined) val = strings[data];
            else if (dt === 0x12) val = data !== 0 ? 'true' : 'false';
            else if (dt === 1) val = `@0x${(data >>> 0).toString(16)}`;
            else val = String(data);
            attrs += ` ${an}="${val}"`;
            ap += attrSize;
          }
          xml += `${'  '.repeat(depth)}<${tag}${attrs}>\n`;
          depth++;
        } else if (type === 0x0103 && pos + 24 <= u8.length) {
          depth = Math.max(0, depth - 1);
          const tag = strings[dv.getInt32(pos + 20, true)] || 'tag';
          xml += `${'  '.repeat(depth)}</${tag}>\n`;
        }
        pos += size;
      }
      return xml.trim();
    } catch { return ''; }
  }

  function decodeArscStrings(u8) {
    try {
      const dv = new DataView(u8.buffer, u8.byteOffset, u8.byteLength);
      if (u8.length < 24 || dv.getUint16(0, true) !== 0x0002) return [];
      const hdr = dv.getUint16(2, true);
      const pool = readResStringPool(dv, hdr);
      return pool.filter((s) => s && s.length >= 3 && s.length <= 180 && !s.startsWith('res/') && !/\x00/.test(s));
    } catch { return []; }
  }

  function parseDex(u8, pkgName) {
    const res = { appClasses: [], libs: new Set(), urls: [], interesting: [] };
    try {
      if (u8.length < 112 || u8[0] !== 0x64 || u8[1] !== 0x65 || u8[2] !== 0x78) return res;
      const dv = new DataView(u8.buffer, u8.byteOffset, u8.byteLength);
      const strSize = dv.getUint32(56, true), strOff = dv.getUint32(60, true);
      const typeOff = dv.getUint32(68, true);
      const clsSize = dv.getUint32(96, true), clsOff = dv.getUint32(100, true);

      const getStr = (idx) => {
        if (idx < 0 || idx >= strSize) return '';
        let p = dv.getUint32(strOff + idx * 4, true);
        if (p >= u8.length) return '';
        while (p < u8.length && (u8[p++] & 0x80)) {}
        let end = p;
        while (end < u8.length && end - p < 600 && u8[end] !== 0) end++;
        return utf8Dec.decode(u8.subarray(p, end));
      };

      const libPrefixes = /^(android\.|androidx\.|kotlin\.|kotlinx\.|java\.|javax\.|dalvik\.|sun\.|com\.google\.|com\.android\.|okhttp3\.|okio\.|retrofit2\.|org\.json\.|org\.apache\.|org\.intellij\.|org\.jetbrains\.)/;
      const pkgPrefix = pkgName ? pkgName.split('.').slice(0, 2).join('.') + '.' : '';

      for (let i = 0; i < Math.min(clsSize, 8000); i++) {
        const typeIdx = dv.getUint32(clsOff + i * 32, true);
        const desc = getStr(dv.getUint32(typeOff + typeIdx * 4, true));
        if (!desc.startsWith('L')) continue;
        const name = desc.slice(1, -1).replace(/\//g, '.');
        if (libPrefixes.test(name)) {
          res.libs.add(name.split('.').slice(0, 2).join('.'));
        } else if (!pkgPrefix || name.startsWith(pkgPrefix) || !name.includes('$')) {
          if (res.appClasses.length < 350) res.appClasses.push(name);
        }
      }

      const urlSet = new Set(), strSet = new Set();
      for (let i = 0; i < Math.min(strSize, 50000); i++) {
        const s = getStr(i);
        if (!s || s.length < 5 || s.length > 220) continue;
        if (/^(https?|wss?|vless|vmess|trojan):\/\/[^\s]+/i.test(s)) {
          if (urlSet.size < 120) urlSet.add(s);
        } else if (!s.startsWith('L') && !s.includes(' ') && /^[a-zA-Z0-9._:/?=&-]{6,90}$/.test(s) && (s.includes('/') || s.includes('api') || s.includes('token') || s.includes('key'))) {
          if (strSet.size < 80 && !libPrefixes.test(s)) strSet.add(s);
        }
      }
      res.urls = [...urlSet];
      res.interesting = [...strSet];
    } catch {}
    return res;
  }

  const _origInspectArchive = inspectArchive;
  inspectArchive = async function (buf, fileName, pathFilter) {
    const isApk = /\.apk$/i.test(fileName);
    if (!isApk || !window.JSZip) return _origInspectArchive(buf, fileName, pathFilter);

    const zip = await window.JSZip.loadAsync(buf);
    const entries = Object.values(zip.files).filter((f) => !f.dir);
    let out = `[APK DEEP ANALYSIS: ${fileName} | Total entries: ${entries.length}]\n\n`;

    // 1. Framework & native libs detection
    const names = entries.map((e) => e.name);
    const archs = [...new Set(names.filter((n) => n.startsWith('lib/')).map((n) => n.split('/')[1]))];
    const frameworks = [];
    if (names.some((n) => n.includes('libflutter.so'))) frameworks.push('Flutter');
    if (names.some((n) => n.includes('libreactnativejni.so') || n.includes('index.android.bundle'))) frameworks.push('React Native');
    if (names.some((n) => n.startsWith('assets/public/') || n.startsWith('assets/www/'))) frameworks.push('Capacitor/Cordova WebView');
    if (names.some((n) => n.startsWith('classes') && n.endsWith('.dex'))) frameworks.push('Android DEX (Java/Kotlin)');
    out += `Frameworks: ${frameworks.join(', ') || 'Unknown'} | Native ABIs: ${archs.join(', ') || 'None'}\n`;
    const soFiles = names.filter((n) => n.endsWith('.so')).slice(0, 40);
    if (soFiles.length) out += `Native .so libs: ${soFiles.join(', ')}\n`;

    // 2. Decode Binary AndroidManifest.xml
    let pkgName = '';
    const mf = zip.file('AndroidManifest.xml');
    if (mf) {
      const mfBytes = await mf.async('uint8array');
      const xml = mfBytes.slice(0, 200).includes(0) ? decodeAXML(mfBytes) : utf8Dec.decode(mfBytes);
      if (xml) {
        const pm = xml.match(/package="([^"]+)"/);
        if (pm) pkgName = pm[1];
        out += `\n=== DECODED AndroidManifest.xml ===\n${xml.slice(0, 35000)}\n=== END MANIFEST ===\n`;
      }
    }

    // 3. Parse classes*.dex
    const dexEntries = entries.filter((e) => /^classes\d*\.dex$/i.test(e.name)).slice(0, 4);
    for (const de of dexEntries) {
      const dBytes = await de.async('uint8array');
      const info = parseDex(dBytes, pkgName);
      out += `\n=== ${de.name} (${(dBytes.length / 1024).toFixed(0)} KB) ===\n`;
      if (info.libs.size) out += `SDKs/Libs: ${[...info.libs].join(', ')}\n`;
      if (info.appClasses.length) out += `App Classes (${info.appClasses.length}):\n${info.appClasses.join('\n')}\n`;
      if (info.urls.length) out += `URLs/Endpoints found:\n${info.urls.join('\n')}\n`;
      if (info.interesting.length) out += `Key Paths/Tokens:\n${info.interesting.join(', ')}\n`;
    }

    // 4. Parse resources.arsc readable strings
    const arsc = zip.file('resources.arsc');
    if (arsc) {
      const aBytes = await arsc.async('uint8array');
      const strs = decodeArscStrings(aBytes);
      if (strs.length) out += `\n=== APP STRINGS (from resources.arsc) ===\n${strs.slice(0, 250).join(' | ')}\n`;
    }

    // 5. Readable assets / META-INF / filtered files
    out += `\n=== READABLE ASSETS & FILES ===\n`;
    const baseText = await _origInspectArchive(buf, fileName, pathFilter || 'assets/');
    out += baseText.slice(0, 45000);
    return out.slice(0, 145000);
  };
})();

inspectXlsx = async function (buf, fileName) {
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
    const ws = wb.worksheets[idx];
    const v0 = ws.views?.[0] || {}, ps = ws.pageSetup || {}, mg = ps.margins || {};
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
        const imgLocs = imgs.map((im, ii) => {
          const tl = im.range?.tl || {}, br = im.range?.br || {};
          const c1 = numToCol(Math.floor(tl.nativeCol ?? tl.col ?? 0) + 1);
          const r1 = Math.floor(tl.nativeRow ?? tl.row ?? 0) + 1;
          const c2 = numToCol(Math.floor(br.nativeCol ?? br.col ?? 0) + 1);
          const r2 = Math.floor(br.nativeRow ?? br.row ?? 0) + 1;
          return `Img${ii + 1}:${c1}${r1}:${c2}${r2}`;
        });
        out += `EmbeddedImages: ${imgLocs.join(', ')}\n`;
      }
    } catch {}

    const merges = ws.model?.merges || [];
    if (merges.length) out += `Merges (${merges.length}): ${merges.join(', ')}\n`;

    const fonts = new Set(), fmts = new Set();
    const maxR = Math.min(ws.rowCount, 1500);
    const maxC = Math.min(ws.columnCount || 26, 40);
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
          if (typeof v === 'object' && v.formula) s = `=${v.formula}(${v.result ?? ''})`;
          else if (typeof v === 'object' && v.richText) s = v.richText.map((t) => t.text).join('');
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
};

const LOGIC_AND_PROTOCOL_V2 = `---
[Reasoning & Output Protocol]
1. Adaptive Top-Down Reasoning (Whole -> Details):
- For simple/casual questions, answer concisely without fluff.
- For technical, coding, math/accounting, or file-editing tasks: FIRST inspect the entire structure, global constraints, hidden columns/rows, print areas, RTL/LTR direction, formulas, and edge cases; plan the architecture cleanly; then verify the final output end-to-end.
2. Output Format (so the companion toolbox turns your output into real files):
- Excel (.xlsx) edits/creation: put complete browser JavaScript inside a \`\`\`exceljs block using pre-loaded variables: workbook, ExcelJS, ws (sheet 1), copyColumnsBlock(ws, fromCol, toCol, fromRow, toRow, destStartCol), unhideCols(ws, fromCol, toCol). Always unhide hidden destination columns, copy/set widths, and do NOT use import/require/fs/writeFile.
- CRITICAL Excel A4 Print / PDF Optimization Rules (when user asks to organize/prepare Excel for A4 printing or PDF):
  1. Never leave small scale like 33% or wide 0.7" margins! Clear ws.pageSetup.scale (set undefined), set fitToPage: true, fitToWidth: 1, fitToHeight: 0 (unless explicitly asked for 1 total page), horizontalCentered: true, paperSize: 9 (A4), and tight margins: { left: 0.15, right: 0.15, top: 0.2, bottom: 0.2, header: 0.1, footer: 0.1 }.
  2. Trim empty outer columns or pull stray wide columns closer so content fills A4 width cleanly without shrinking fonts; set exact ws.pageSetup.printArea covering only used content.
  3. Add ws.getRow(r).addPageBreak() between logical examples/sections so tables never split awkwardly across pages.
  4. Enable alignment.wrapText = true on long text cells and set readable row heights and font sizes (10-12pt body).
- Multi-file code/Android/Web projects (for Termux unzip): wrap each file strictly as:
=== FILE: relative/path/to/file.ext ===
<full file content>
=== END FILE ===
- Interactive web tools/charts: put a complete self-contained \`\`\`html block.
- Word/PowerPoint: output clean structured Markdown (or \`\`\`docxjs / \`\`\`pptxgen code).`;

updateInspectBox = function (rawBody) {
  updateInspectBox._raw = rawBody;
  const finalTxt = $('includeLogicToggle').checked ? (rawBody.trim() + '\n\n' + LOGIC_AND_PROTOCOL_V2) : rawBody.trim();
  $('inspectOutput').value = finalTxt;
  $('inspectStats').textContent = `${finalTxt.length.toLocaleString()} chars (~${Math.round(finalTxt.length / 3.8).toLocaleString()} tokens)`;
};

function argbToCss(argb, fallback) {
  if (!argb || typeof argb !== 'string') return fallback;
  if (argb.length === 8) {
    if (argb.startsWith('00')) return fallback;
    return '#' + argb.slice(2);
  }
  return argb.length === 6 ? '#' + argb : fallback;
}

function bufToBase64(buf) {
  const bytes = new Uint8Array(buf);
  let bin = '';
  for (let i = 0; i < bytes.length; i += 8192) {
    bin += String.fromCharCode(...bytes.subarray(i, i + 8192));
  }
  return btoa(bin);
}

async function excelToPdfPrint() {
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
      const fn = new AsyncFn('workbook', 'ExcelJS', 'ws', 'copyColumnsBlock', 'unhideCols', `{\n${code}\n}`);
      await fn(wb, window.ExcelJS, wb.worksheets[0], copyColumnsBlock, unhideCols);
    }

    let hf = null;
    if (window.HyperFormula) {
      try {
        const sheetsData = {};
        wb.worksheets.forEach((ws) => {
          const rows = [];
          const maxR = Math.min(ws.rowCount || 1, 800), maxC = Math.min(ws.columnCount || 1, 50);
          for (let r = 1; r <= maxR; r++) {
            const row = [];
            for (let c = 1; c <= maxC; c++) {
              const v = ws.getRow(r).getCell(c).value;
              if (v && typeof v === 'object' && v.formula) row.push('=' + v.formula);
              else if (v && typeof v === 'object' && v.richText) row.push(v.richText.map((t) => t.text).join(''));
              else row.push(v ?? null);
            }
            rows.push(row);
          }
          sheetsData[ws.name] = rows;
        });
        hf = window.HyperFormula.buildFromSheets(sheetsData, { licenseKey: 'gpl-v3' });
      } catch {}
    }

    let html = '';
    wb.worksheets.forEach((ws, sIdx) => {
      const isRTL = !!ws.views?.[0]?.rightToLeft;
      let maxC = 1, maxR = 1;
      for (let r = 1; r <= ws.rowCount; r++) {
        const row = ws.getRow(r);
        if (row.hidden) continue;
        for (let c = 1; c <= Math.min(ws.columnCount || 26, 40); c++) {
          if (ws.getColumn(c).hidden) continue;
          const v = row.getCell(c).value;
          if (v !== null && v !== undefined && v !== '') {
            if (r > maxR) maxR = r;
            if (c > maxC) maxC = c;
          }
        }
      }

      const mergeMap = new Map(), skipSet = new Set();
      (ws.model?.merges || []).forEach((m) => {
        const mt = m.match(/^([A-Z]+)(\d+):([A-Z]+)(\d+)$/);
        if (!mt) return;
        const c1 = colToNum(mt[1]), r1 = +mt[2], c2 = colToNum(mt[3]), r2 = +mt[4];
        if (r1 > maxR || c1 > maxC) return;
        mergeMap.set(`${r1}:${c1}`, { rs: r2 - r1 + 1, cs: c2 - c1 + 1 });
        for (let rr = r1; rr <= r2; rr++) for (let cc = c1; cc <= c2; cc++) {
          if (rr !== r1 || cc !== c1) skipSet.add(`${rr}:${cc}`);
        }
      });

      const imgByRow = new Map();
      try {
        (ws.getImages ? ws.getImages() : []).forEach((im) => {
          const r1 = Math.floor(im.range?.tl?.nativeRow ?? im.range?.tl?.row ?? 0) + 1;
          const imgObj = wb.getImage(im.imageId);
          if (!imgObj?.buffer) return;
          const b64 = bufToBase64(imgObj.buffer);
          const mime = imgObj.extension === 'png' ? 'image/png' : 'image/jpeg';
          if (!imgByRow.has(r1)) imgByRow.set(r1, []);
          imgByRow.get(r1).push(`data:${mime};base64,${b64}`);
        });
      } catch {}

      const visibleCols = [];
      let totalW = 0;
      for (let c = 1; c <= maxC; c++) {
        if (ws.getColumn(c).hidden) continue;
        const w = ws.getColumn(c).width || 10;
        visibleCols.push({ c, w });
        totalW += w;
      }

      const breakSet = new Set((ws.rowBreaks || []).map((b) => b.id));
      html += `<div class="${sIdx > 0 ? 'xl-break' : ''}">`;
      html += `<div class="xl-sheet-title" dir="${isRTL ? 'rtl' : 'ltr'}">${ws.name}</div>`;
      html += `<table class="xl-sheet" dir="${isRTL ? 'rtl' : 'ltr'}"><colgroup>`;
      visibleCols.forEach((vc) => { html += `<col style="width:${((vc.w / (totalW || 1)) * 100).toFixed(2)}%">`; });
      html += `</colgroup><tbody>`;

      for (let r = 1; r <= maxR; r++) {
        if (ws.getRow(r).hidden) continue;
        if (imgByRow.has(r)) {
          imgByRow.get(r).forEach((src) => {
            html += `<tr><td colspan="${visibleCols.length}" class="xl-img-wrap"><img src="${src}"></td></tr>`;
          });
        }
        html += `<tr${breakSet.has(r) ? ' class="xl-break"' : ''}>`;
        for (const vc of visibleCols) {
          const c = vc.c;
          if (skipSet.has(`${r}:${c}`)) continue;
          const cell = ws.getRow(r).getCell(c);
          const mg = mergeMap.get(`${r}:${c}`);
          let val = '';
          const rawV = cell.value;
          if (rawV !== null && rawV !== undefined) {
            if (typeof rawV === 'object' && rawV.formula) {
              let calc = rawV.result;
              if (hf) {
                try {
                  const sid = hf.getSheetId(ws.name);
                  const hv = hf.getCellValue({ sheet: sid, col: c - 1, row: r - 1 });
                  if (hv !== null && hv !== undefined && typeof hv !== 'object') calc = hv;
                } catch {}
              }
              val = calc ?? '';
            } else if (typeof rawV === 'object' && rawV.richText) {
              val = rawV.richText.map((t) => t.text).join('');
            } else val = rawV;
          }
          if (typeof val === 'number' && cell.numFmt && cell.numFmt.includes('#,##0')) {
            val = val.toLocaleString('en-US');
          }
          const bg = cell.fill?.type === 'pattern' ? argbToCss(cell.fill.fgColor?.argb, '') : '';
          const fg = argbToCss(cell.font?.color?.argb, '#000000');
          const bdr = (cell.border?.top || cell.border?.left || cell.border?.bottom || cell.border?.right) ? '1px solid #444' : 'none';
          const fw = cell.font?.bold ? '700' : '400';
          const align = cell.alignment?.horizontal || (isRTL ? 'right' : 'left');
          const st = `background:${bg || 'transparent'};color:${fg};border:${bdr};font-weight:${fw};text-align:${align};`;
          html += `<td${mg ? ` rowspan="${mg.rs}" colspan="${mg.cs}"` : ''} style="${st}">${String(val).replace(/</g, '&lt;').replace(/\n/g, '<br>')}</td>`;
        }
        html += `</tr>`;
      }
      html += `</tbody></table></div>`;
    });

    $('printArea').innerHTML = html;
    window.print();
  } catch (err) {
    lastExcelError = err.message;
    $('excelErrorText').textContent = 'Excel Error: ' + err.message;
    $('excelErrorBox').classList.remove('hidden');
  }
}

document.addEventListener('DOMContentLoaded', () => {
  $('copyStandaloneLogicBtn').onclick = () => {
    navigator.clipboard.writeText(LOGIC_AND_PROTOCOL_V2);
    showToast('Logic & A4 Protocol copied');
  };
  if ($('excelToPdfBtn')) $('excelToPdfBtn').onclick = excelToPdfPrint;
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
      const fn = new AsyncFn('workbook', 'ExcelJS', 'ws', 'copyColumnsBlock', 'unhideCols', `{\n${code}\n}`);
      await fn(wb, window.ExcelJS, wb.worksheets[0], copyColumnsBlock, unhideCols);
    }

    let hf = null;
    if (window.HyperFormula) {
      try {
        const sheetsData = {};
        wb.worksheets.forEach((ws) => {
          const rows = [];
          const maxR = Math.min(ws.rowCount || 1, 800), maxC = Math.min(ws.columnCount || 1, 50);
          for (let r = 1; r <= maxR; r++) {
            const row = [];
            for (let c = 1; c <= maxC; c++) {
              const v = ws.getRow(r).getCell(c).value;
              if (v && typeof v === 'object' && v.formula) row.push('=' + v.formula);
              else if (v && typeof v === 'object' && v.richText) row.push(v.richText.map((t) => t.text).join(''));
              else row.push(v ?? null);
            }
            rows.push(row);
          }
          sheetsData[ws.name] = rows;
        });
        hf = window.HyperFormula.buildFromSheets(sheetsData, { licenseKey: 'gpl-v3' });
      } catch {}
    }

    let landCount = 0, portCount = 0;
    wb.worksheets.forEach((ws) => {
      if (ws.pageSetup?.orientation === 'landscape') landCount++;
      else portCount++;
    });
    const mainOrient = landCount >= portCount ? 'landscape' : 'portrait';
    let pgStyle = $('xlDynamicPage');
    if (!pgStyle) {
      pgStyle = document.createElement('style');
      pgStyle.id = 'xlDynamicPage';
      document.head.appendChild(pgStyle);
    }
    pgStyle.textContent = `@media print { @page { size: A4 ${mainOrient}; margin: 5mm; } @page port { size: A4 portrait; margin: 5mm; } @page land { size: A4 landscape; margin: 5mm; } }`;

    let html = '';
    wb.worksheets.forEach((ws, sIdx) => {
      const isRTL = !!ws.views?.[0]?.rightToLeft;
      const orient = ws.pageSetup?.orientation === 'landscape' ? 'landscape' : (ws.pageSetup?.orientation === 'portrait' ? 'portrait' : mainOrient);
      let minR = 1, minC = 1, maxR = 1, maxC = 1;
      const pa = (ws.pageSetup?.printArea || '').split(',')[0].trim();
      const paMatch = /^([A-Z]+)(\d+):([A-Z]+)(\d+)$/i.exec(pa);
      if (paMatch) {
        minC = colToNum(paMatch[1]); minR = +paMatch[2];
        maxC = colToNum(paMatch[3]); maxR = +paMatch[4];
      } else {
        minR = ws.rowCount || 1; minC = ws.columnCount || 1;
        let foundAny = false;
        for (let r = 1; r <= ws.rowCount; r++) {
          const row = ws.getRow(r);
          if (row.hidden) continue;
          for (let c = 1; c <= Math.min(ws.columnCount || 26, 40); c++) {
            if (ws.getColumn(c).hidden) continue;
            const v = row.getCell(c).value;
            if (v !== null && v !== undefined && v !== '') {
              foundAny = true;
              if (r < minR) minR = r;
              if (c < minC) minC = c;
              if (r > maxR) maxR = r;
              if (c > maxC) maxC = c;
            }
          }
        }
        if (!foundAny) { minR = 1; minC = 1; }
      }

      const mergeMap = new Map(), skipSet = new Set();
      (ws.model?.merges || []).forEach((m) => {
        const mt = m.match(/^([A-Z]+)(\d+):([A-Z]+)(\d+)$/);
        if (!mt) return;
        const c1 = colToNum(mt[1]), r1 = +mt[2], c2 = colToNum(mt[3]), r2 = +mt[4];
        if (r2 < minR || r1 > maxR || c2 < minC || c1 > maxC) return;
        const sr1 = Math.max(r1, minR), sc1 = Math.max(c1, minC);
        const er2 = Math.min(r2, maxR), ec2 = Math.min(c2, maxC);
        mergeMap.set(`${sr1}:${sc1}`, { rs: er2 - sr1 + 1, cs: ec2 - sc1 + 1 });
        for (let rr = sr1; rr <= er2; rr++) for (let cc = sc1; cc <= ec2; cc++) {
          if (rr !== sr1 || cc !== sc1) skipSet.add(`${rr}:${cc}`);
        }
      });

      const imgByRow = new Map();
      try {
        (ws.getImages ? ws.getImages() : []).forEach((im) => {
          const r1 = Math.floor(im.range?.tl?.nativeRow ?? im.range?.tl?.row ?? 0) + 1;
          const imgObj = wb.getImage(im.imageId);
          if (!imgObj?.buffer) return;
          const b64 = bufToBase64(imgObj.buffer);
          const mime = imgObj.extension === 'png' ? 'image/png' : 'image/jpeg';
          if (!imgByRow.has(r1)) imgByRow.set(r1, []);
          imgByRow.get(r1).push(`data:${mime};base64,${b64}`);
        });
      } catch {}

      const visibleCols = [];
      let totalW = 0;
      for (let c = minC; c <= maxC; c++) {
        if (ws.getColumn(c).hidden) continue;
        const w = ws.getColumn(c).width || 10;
        visibleCols.push({ c, w });
        totalW += w;
      }

      const targetPxW = orient === 'landscape' ? 1080 : 750;
      const scale = Math.min(1.15, targetPxW / Math.max(200, totalW * 7.6));
      const breakSet = new Set((ws.rowBreaks || []).map((b) => b.id));

      html += `<div style="${sIdx > 0 ? 'break-before:page;page-break-before:always;' : ''}page:${orient === 'landscape' ? 'land' : 'port'};">`;
      html += `<table class="xl-sheet" dir="${isRTL ? 'rtl' : 'ltr'}"><colgroup>`;
      visibleCols.forEach((vc) => { html += `<col style="width:${((vc.w / (totalW || 1)) * 100).toFixed(2)}%">`; });
      html += `</colgroup><tbody>`;

      for (let r = minR; r <= maxR; r++) {
        const rowObj = ws.getRow(r);
        if (rowObj.hidden) continue;
        if (imgByRow.has(r)) {
          imgByRow.get(r).forEach((src) => {
            html += `<tr><td colspan="${visibleCols.length}" class="xl-img-wrap"><img src="${src}"></td></tr>`;
          });
        }
        const rhPt = rowObj.height;
        const trStyle = rhPt ? `height:${(rhPt * 1.33 * scale).toFixed(1)}px;` : '';
        html += `<tr style="${trStyle}"${breakSet.has(r) ? ' class="xl-break"' : ''}>`;
        for (const vc of visibleCols) {
          const c = vc.c;
          if (skipSet.has(`${r}:${c}`)) continue;
          const cell = rowObj.getCell(c);
          const mg = mergeMap.get(`${r}:${c}`);
          let val = '';
          const rawV = cell.value;
          if (rawV !== null && rawV !== undefined) {
            if (typeof rawV === 'object' && rawV.formula) {
              let calc = rawV.result;
              if (hf) {
                try {
                  const sid = hf.getSheetId(ws.name);
                  const hv = hf.getCellValue({ sheet: sid, col: c - 1, row: r - 1 });
                  if (hv !== null && hv !== undefined && typeof hv !== 'object') calc = hv;
                } catch {}
              }
              val = calc ?? '';
            } else if (typeof rawV === 'object' && rawV.richText) {
              val = rawV.richText.map((t) => t.text).join('');
            } else val = rawV;
          }
          if (typeof val === 'number' && cell.numFmt && cell.numFmt.includes('#,##0')) {
            val = val.toLocaleString('en-US');
          }
          const bg = cell.fill?.type === 'pattern' ? argbToCss(cell.fill.fgColor?.argb, '') : '';
          const fg = argbToCss(cell.font?.color?.argb, '#000000');
          const fPt = cell.font?.size || 11;
          const fPx = Math.max(8, fPt * 1.33 * scale).toFixed(1);
          const bdr = (cell.border?.top || cell.border?.left || cell.border?.bottom || cell.border?.right) ? '1px solid #444' : 'none';
          const fw = cell.font?.bold ? '700' : '400';
          const align = cell.alignment?.horizontal || (isRTL ? 'right' : 'left');
          const st = `background:${bg || 'transparent'};color:${fg};border:${bdr};font-weight:${fw};font-size:${fPx}px;text-align:${align};padding:1px 3px;`;
          html += `<td${mg ? ` rowspan="${mg.rs}" colspan="${mg.cs}"` : ''} style="${st}">${String(val).replace(/</g, '&lt;').replace(/\n/g, '<br>')}</td>`;
        }
        html += `</tr>`;
      }
      html += `</tbody></table></div>`;
    });

    $('printArea').innerHTML = html;
    window.print();
  } catch (err) {
    lastExcelError = err.message;
    $('excelErrorText').textContent = 'Excel Error: ' + err.message;
    $('excelErrorBox').classList.remove('hidden');
  }
};

if ($('excelToPdfBtn')) $('excelToPdfBtn').onclick = excelToPdfPrint;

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
      const fn = new AsyncFn('workbook', 'ExcelJS', 'ws', 'copyColumnsBlock', 'unhideCols', `{\n${code}\n}`);
      await fn(wb, window.ExcelJS, wb.worksheets[0], copyColumnsBlock, unhideCols);
    }

    let hf = null;
    if (window.HyperFormula) {
      try {
        const sheetsData = {};
        wb.worksheets.forEach((ws) => {
          const rows = [];
          const maxR = Math.min(ws.rowCount || 1, 800), maxC = Math.min(ws.columnCount || 1, 50);
          for (let r = 1; r <= maxR; r++) {
            const row = [];
            for (let c = 1; c <= maxC; c++) {
              const v = ws.getRow(r).getCell(c).value;
              if (v && typeof v === 'object' && v.formula) row.push('=' + v.formula);
              else if (v && typeof v === 'object' && v.richText) row.push(v.richText.map((t) => t.text).join(''));
              else row.push(v ?? null);
            }
            rows.push(row);
          }
          sheetsData[ws.name] = rows;
        });
        hf = window.HyperFormula.buildFromSheets(sheetsData, { licenseKey: 'gpl-v3' });
      } catch {}
    }

    let landCount = 0, portCount = 0;
    wb.worksheets.forEach((ws) => {
      if (ws.pageSetup?.orientation === 'landscape') landCount++;
      else portCount++;
    });
    const mainOrient = landCount >= portCount ? 'landscape' : 'portrait';
    let pgStyle = $('xlDynamicPage');
    if (!pgStyle) {
      pgStyle = document.createElement('style');
      pgStyle.id = 'xlDynamicPage';
      document.head.appendChild(pgStyle);
    }
    pgStyle.textContent = `@media print { @page { size: A4 ${mainOrient}; margin: 5mm; } @page port { size: A4 portrait; margin: 5mm; } @page land { size: A4 landscape; margin: 5mm; } }`;

    let html = '';
    wb.worksheets.forEach((ws, sIdx) => {
      const isRTL = !!ws.views?.[0]?.rightToLeft;
      const orient = ws.pageSetup?.orientation === 'landscape' ? 'landscape' : (ws.pageSetup?.orientation === 'portrait' ? 'portrait' : mainOrient);
      let minR = 1, minC = 1, maxR = 1, maxC = 1;
      const pa = (ws.pageSetup?.printArea || '').split(',')[0].trim();
      const paMatch = /^([A-Z]+)(\d+):([A-Z]+)(\d+)$/i.exec(pa);
      if (paMatch) {
        minC = colToNum(paMatch[1]); minR = +paMatch[2];
        maxC = colToNum(paMatch[3]); maxR = +paMatch[4];
      } else {
        minR = ws.rowCount || 1; minC = ws.columnCount || 1;
        let foundAny = false;
        for (let r = 1; r <= ws.rowCount; r++) {
          const row = ws.getRow(r);
          if (row.hidden) continue;
          for (let c = 1; c <= Math.min(ws.columnCount || 26, 40); c++) {
            if (ws.getColumn(c).hidden) continue;
            const v = row.getCell(c).value;
            if (v !== null && v !== undefined && v !== '') {
              foundAny = true;
              if (r < minR) minR = r;
              if (c < minC) minC = c;
              if (r > maxR) maxR = r;
              if (c > maxC) maxC = c;
            }
          }
        }
        if (!foundAny) { minR = 1; minC = 1; }
      }

      const mergeMap = new Map(), skipSet = new Set();
      (ws.model?.merges || []).forEach((m) => {
        const mt = m.match(/^([A-Z]+)(\d+):([A-Z]+)(\d+)$/);
        if (!mt) return;
        const c1 = colToNum(mt[1]), r1 = +mt[2], c2 = colToNum(mt[3]), r2 = +mt[4];
        if (r2 < minR || r1 > maxR || c2 < minC || c1 > maxC) return;
        const sr1 = Math.max(r1, minR), sc1 = Math.max(c1, minC);
        const er2 = Math.min(r2, maxR), ec2 = Math.min(c2, maxC);
        mergeMap.set(`${sr1}:${sc1}`, { rs: er2 - sr1 + 1, cs: ec2 - sc1 + 1 });
        for (let rr = sr1; rr <= er2; rr++) for (let cc = sc1; cc <= ec2; cc++) {
          if (rr !== sr1 || cc !== sc1) skipSet.add(`${rr}:${cc}`);
        }
      });

      const imgByRow = new Map();
      try {
        (ws.getImages ? ws.getImages() : []).forEach((im) => {
          const r1 = Math.floor(im.range?.tl?.nativeRow ?? im.range?.tl?.row ?? 0) + 1;
          const imgObj = wb.getImage(im.imageId);
          if (!imgObj?.buffer) return;
          const b64 = bufToBase64(imgObj.buffer);
          const mime = imgObj.extension === 'png' ? 'image/png' : 'image/jpeg';
          if (!imgByRow.has(r1)) imgByRow.set(r1, []);
          imgByRow.get(r1).push(`data:${mime};base64,${b64}`);
        });
      } catch {}

      const visibleCols = [];
      let totalW = 0;
      for (let c = minC; c <= maxC; c++) {
        if (ws.getColumn(c).hidden) continue;
        const w = ws.getColumn(c).width || 10;
        visibleCols.push({ c, w });
        totalW += w;
      }

      const targetPxW = orient === 'landscape' ? 1080 : 750;
      const scale = Math.min(1.15, targetPxW / Math.max(200, totalW * 7.6));
      const breakSet = new Set((ws.rowBreaks || []).map((b) => b.id));

      html += `<div style="${sIdx > 0 ? 'break-before:page;page-break-before:always;' : ''}page:${orient === 'landscape' ? 'land' : 'port'};">`;
      html += `<table class="xl-sheet" dir="${isRTL ? 'rtl' : 'ltr'}"><colgroup>`;
      visibleCols.forEach((vc) => { html += `<col style="width:${((vc.w / (totalW || 1)) * 100).toFixed(2)}%">`; });
      html += `</colgroup><tbody>`;

      for (let r = minR; r <= maxR; r++) {
        const rowObj = ws.getRow(r);
        if (rowObj.hidden) continue;
        if (imgByRow.has(r)) {
          imgByRow.get(r).forEach((src) => {
            html += `<tr><td colspan="${visibleCols.length}" class="xl-img-wrap"><img src="${src}"></td></tr>`;
          });
        }
        const rhPt = rowObj.height;
        const trStyle = rhPt ? `height:${(rhPt * 1.33 * scale).toFixed(1)}px;` : '';
        html += `<tr style="${trStyle}"${breakSet.has(r) ? ' class="xl-break"' : ''}>`;
        for (const vc of visibleCols) {
          const c = vc.c;
          if (skipSet.has(`${r}:${c}`)) continue;
          const cell = rowObj.getCell(c);
          const mg = mergeMap.get(`${r}:${c}`);
          let val = '';
          const rawV = cell.value;
          if (rawV !== null && rawV !== undefined) {
            if (typeof rawV === 'object' && rawV.formula) {
              let calc = rawV.result;
              if (hf) {
                try {
                  const sid = hf.getSheetId(ws.name);
                  const hv = hf.getCellValue({ sheet: sid, col: c - 1, row: r - 1 });
                  if (hv !== null && hv !== undefined && typeof hv !== 'object') calc = hv;
                } catch {}
              }
              val = calc ?? '';
            } else if (typeof rawV === 'object' && rawV.richText) {
              val = rawV.richText.map((t) => t.text).join('');
            } else val = rawV;
          }
          if (typeof val === 'number' && cell.numFmt && cell.numFmt.includes('#,##0')) {
            val = val.toLocaleString('en-US');
          }
          const bg = cell.fill?.type === 'pattern' ? argbToCss(cell.fill.fgColor?.argb, '') : '';
          const fg = argbToCss(cell.font?.color?.argb, '#000000');
          const fPt = cell.font?.size || 11;
          const fPx = Math.max(8, fPt * 1.33 * scale).toFixed(1);
          const bdr = (cell.border?.top || cell.border?.left || cell.border?.bottom || cell.border?.right) ? '1px solid #444' : 'none';
          const fw = cell.font?.bold ? '700' : '400';
          const align = cell.alignment?.horizontal || (isRTL ? 'right' : 'left');
          const st = `background:${bg || 'transparent'};color:${fg};border:${bdr};font-weight:${fw};font-size:${fPx}px;text-align:${align};padding:1px 3px;`;
          html += `<td${mg ? ` rowspan="${mg.rs}" colspan="${mg.cs}"` : ''} style="${st}">${String(val).replace(/</g, '&lt;').replace(/\n/g, '<br>')}</td>`;
        }
        html += `</tr>`;
      }
      html += `</tbody></table></div>`;
    });

    $('printArea').innerHTML = html;
    window.print();
  } catch (err) {
    lastExcelError = err.message;
    $('excelErrorText').textContent = 'Excel Error: ' + err.message;
    $('excelErrorBox').classList.remove('hidden');
  }
};

if ($('excelToPdfBtn')) $('excelToPdfBtn').onclick = excelToPdfPrint;

const LOGIC_AND_PROTOCOL_V3 = `---
[Reasoning & Output Protocol]
1. Adaptive Top-Down Reasoning (Whole -> Details):
- For simple/casual questions, answer concisely without fluff.
- For technical, coding, math/accounting, or file-editing tasks: FIRST inspect the entire structure, global constraints, hidden columns/rows, print areas, RTL/LTR direction, formulas, and edge cases; plan the architecture cleanly; then verify the final output end-to-end.
2. Output Format (so the companion toolbox turns your output into real files):
- Excel (.xlsx) edits/creation: put complete browser JavaScript inside a \`\`\`exceljs block using pre-loaded variables: workbook, ExcelJS, ws (sheet 1), copyColumnsBlock(ws, fromCol, toCol, fromRow, toRow, destStartCol), unhideCols(ws, fromCol, toCol). Always unhide hidden destination columns, copy/set widths, and do NOT use import/require/fs/writeFile.
- CRITICAL Excel A4 Print / PDF Optimization Rules (when user asks to organize/prepare Excel for A4 printing or PDF):
  1. ALWAYS use Portrait A4 (paperSize: 9, orientation: 'portrait') by default unless the user explicitly asks for Landscape!
  2. Never leave small scale like 33% or wide 0.7" margins! Clear ws.pageSetup.scale (set undefined), set fitToPage: true, fitToWidth: 1, fitToHeight: 0, horizontalCentered: true, and tight margins: { left: 0.15, right: 0.15, top: 0.2, bottom: 0.2, header: 0.1, footer: 0.1 }.
  3. Fill 85-95% of each Portrait A4 page vertically! NEVER put forced addPageBreak() every 15-25 rows (that leaves half-empty pages). Only add a page break when a single page is already full (~45-55 normal rows on Portrait A4) to prevent splitting a table in half.
  4. Trim empty outer columns or pull stray wide columns closer, set exact ws.pageSetup.printArea, enable alignment.wrapText = true on long text, and use readable font sizes (11-13pt body).
- Multi-file code/Android/Web projects (for Termux unzip): wrap each file strictly as:
=== FILE: relative/path/to/file.ext ===
<full file content>
=== END FILE ===
- Interactive web tools/charts: put a complete self-contained \`\`\`html block.
- Word/PowerPoint: output clean structured Markdown (or \`\`\`docxjs / \`\`\`pptxgen code).`;

updateInspectBox = function (rawBody) {
  updateInspectBox._raw = rawBody;
  const finalTxt = $('includeLogicToggle').checked ? (rawBody.trim() + '\n\n' + LOGIC_AND_PROTOCOL_V3) : rawBody.trim();
  $('inspectOutput').value = finalTxt;
  $('inspectStats').textContent = `${finalTxt.length.toLocaleString()} chars (~${Math.round(finalTxt.length / 3.8).toLocaleString()} tokens)`;
};

document.addEventListener('DOMContentLoaded', () => {
  $('copyStandaloneLogicBtn').onclick = () => {
    navigator.clipboard.writeText(LOGIC_AND_PROTOCOL_V3);
    showToast('Logic & Portrait A4 Protocol copied');
  };
});

function resolveCellFormula(ws, cell) {
  const v = cell.value;
  if (!v || typeof v !== 'object') return null;
  if (typeof v.formula === 'string' && v.formula) return { formula: v.formula, result: v.result };
  if (typeof v.sharedFormula === 'string' && v.sharedFormula) {
    let f = '';
    try {
      const master = ws.getCell(v.sharedFormula);
      const mf = master?.value?.formula;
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

const LOGIC_AND_PROTOCOL_V4 = `---
[Reasoning & Output Protocol]
1. Adaptive Top-Down Reasoning (Whole -> Details):
- For simple/casual questions, answer concisely without fluff.
- For technical, coding, math/accounting, or file-editing tasks: FIRST inspect the entire structure, global constraints, hidden columns/rows, print areas, RTL/LTR direction, formulas, and edge cases; plan the architecture cleanly; then verify the final output end-to-end.
2. Output Format:
- Excel (.xlsx) edits/creation: put complete browser JavaScript inside a \`\`\`exceljs block using pre-loaded variables: workbook, ExcelJS, ws (sheet 1), copyColumnsBlock(ws, fromCol, toCol, fromRow, toRow, destStartCol), unhideCols(ws, fromCol, toCol). No import/require/fs/writeFile.
- CRITICAL Excel A4 Print / PDF Rules:
  1. ALWAYS use Portrait A4 (paperSize: 9, orientation: 'portrait') unless asked for Landscape.
  2. Clear ws.pageSetup.scale (undefined), set fitToPage: true, fitToWidth: 1, fitToHeight: 0 (set 1 ONLY for short single-page sheets <=45 rows), horizontalCentered: true, margins: { left: 0.15, right: 0.15, top: 0.2, bottom: 0.2, header: 0.08, footer: 0.1 }.
  3. DO NOT insert manual addPageBreak() inside multi-section sheets unless separating an embedded image/standalone sheet — let pages flow naturally 90% full so no half-empty pages occur!
  4. Keep columns wide enough so single Persian words (like نامساعد) and large numbers (200,000,000) NEVER wrap mid-word, and set exact ws.pageSetup.printArea.
- Multi-file projects (for Termux unzip): wrap each file as === FILE: path === ... === END FILE ===.
- Interactive web tools/charts: put a complete self-contained \`\`\`html block.`;

updateInspectBox = function (rawBody) {
  updateInspectBox._raw = rawBody;
  const finalTxt = $('includeLogicToggle').checked ? (rawBody.trim() + '\n\n' + LOGIC_AND_PROTOCOL_V4) : rawBody.trim();
  $('inspectOutput').value = finalTxt;
  $('inspectStats').textContent = `${finalTxt.length.toLocaleString()} chars (~${Math.round(finalTxt.length / 3.8).toLocaleString()} tokens)`;
};

inspectXlsx = async function (buf, fileName) {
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
    const ws = wb.worksheets[idx];
    const v0 = ws.views?.[0] || {}, ps = ws.pageSetup || {}, mg = ps.margins || {};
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
        const imgLocs = imgs.map((im, ii) => {
          const tl = im.range?.tl || {}, br = im.range?.br || {};
          const c1 = numToCol(Math.floor(tl.nativeCol ?? tl.col ?? 0) + 1);
          const r1 = Math.floor(tl.nativeRow ?? tl.row ?? 0) + 1;
          const c2 = numToCol(Math.floor(br.nativeCol ?? br.col ?? 0) + 1);
          const r2 = Math.floor(br.nativeRow ?? br.row ?? 0) + 1;
          return `Img${ii + 1}:${c1}${r1}:${c2}${r2}`;
        });
        out += `EmbeddedImages: ${imgLocs.join(', ')}\n`;
      }
    } catch {}

    const merges = ws.model?.merges || [];
    if (merges.length) out += `Merges (${merges.length}): ${merges.join(', ')}\n`;

    const fonts = new Set(), fmts = new Set();
    const maxR = Math.min(ws.rowCount, 1500), maxC = Math.min(ws.columnCount || 26, 40);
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
};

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
      const fn = new AsyncFn('workbook', 'ExcelJS', 'ws', 'copyColumnsBlock', 'unhideCols', `{\n${code}\n}`);
      await fn(wb, window.ExcelJS, wb.worksheets[0], copyColumnsBlock, unhideCols);
    }

    let hf = null;
    if (window.HyperFormula) {
      try {
        const sheetsData = {};
        wb.worksheets.forEach((ws) => {
          const rows = [];
          const maxR = Math.min(ws.rowCount || 1, 800), maxC = Math.min(ws.columnCount || 1, 50);
          for (let r = 1; r <= maxR; r++) {
            const row = [];
            for (let c = 1; c <= maxC; c++) {
              const cell = ws.getRow(r).getCell(c);
              const rf = resolveCellFormula(ws, cell);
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
    wb.worksheets.forEach((ws) => {
      if (ws.pageSetup?.orientation === 'landscape') landCount++;
      else portCount++;
    });
    const mainOrient = landCount > portCount ? 'landscape' : 'portrait';
    let pgStyle = $('xlDynamicPage');
    if (!pgStyle) {
      pgStyle = document.createElement('style');
      pgStyle.id = 'xlDynamicPage';
      document.head.appendChild(pgStyle);
    }
    pgStyle.textContent = `@media print { @page { size: A4 ${mainOrient}; margin: 4mm; } @page port { size: A4 portrait; margin: 4mm; } @page land { size: A4 landscape; margin: 4mm; } }`;

    let html = '';
    wb.worksheets.forEach((ws, sIdx) => {
      const isRTL = !!ws.views?.[0]?.rightToLeft;
      const orient = ws.pageSetup?.orientation === 'landscape' ? 'landscape' : (ws.pageSetup?.orientation === 'portrait' ? 'portrait' : mainOrient);
      let minR = 1, minC = 1, maxR = 1, maxC = 1;
      const pa = (ws.pageSetup?.printArea || '').split(',')[0].trim();
      const paMatch = /^([A-Z]+)(\d+):([A-Z]+)(\d+)$/i.exec(pa);
      if (paMatch) {
        minC = colToNum(paMatch[1]); minR = +paMatch[2];
        maxC = colToNum(paMatch[3]); maxR = +paMatch[4];
      } else {
        minR = ws.rowCount || 1; minC = ws.columnCount || 1;
        let foundAny = false;
        for (let r = 1; r <= ws.rowCount; r++) {
          const row = ws.getRow(r);
          if (row.hidden) continue;
          for (let c = 1; c <= Math.min(ws.columnCount || 26, 40); c++) {
            if (ws.getColumn(c).hidden) continue;
            const v = row.getCell(c).value;
            if (v !== null && v !== undefined && v !== '') {
              foundAny = true;
              if (r < minR) minR = r;
              if (c < minC) minC = c;
              if (r > maxR) maxR = r;
              if (c > maxC) maxC = c;
            }
          }
        }
        if (!foundAny) { minR = 1; minC = 1; }
      }

      const imgByRow = new Map();
      try {
        (ws.getImages ? ws.getImages() : []).forEach((im) => {
          const r1 = Math.floor(im.range?.tl?.nativeRow ?? im.range?.tl?.row ?? 0) + 1;
          const imgObj = wb.getImage(im.imageId);
          if (!imgObj?.buffer) return;
          const b64 = bufToBase64(imgObj.buffer);
          const mime = imgObj.extension === 'png' ? 'image/png' : 'image/jpeg';
          if (!imgByRow.has(r1)) imgByRow.set(r1, []);
          imgByRow.get(r1).push(`data:${mime};base64,${b64}`);
          if (r1 > maxR) maxR = r1;
        });
      } catch {}

      while (maxR > minR && !imgByRow.has(maxR)) {
        const row = ws.getRow(maxR);
        let hasV = false;
        for (let c = minC; c <= maxC; c++) {
          const v = row.getCell(c).value;
          if (v !== null && v !== undefined && String(v).trim() !== '') { hasV = true; break; }
        }
        if (hasV) break;
        maxR--;
      }

      const mergeMap = new Map(), skipSet = new Set();
      (ws.model?.merges || []).forEach((m) => {
        const mt = m.match(/^([A-Z]+)(\d+):([A-Z]+)(\d+)$/);
        if (!mt) return;
        const c1 = colToNum(mt[1]), r1 = +mt[2], c2 = colToNum(mt[3]), r2 = +mt[4];
        if (r2 < minR || r1 > maxR || c2 < minC || c1 > maxC) return;
        const sr1 = Math.max(r1, minR), sc1 = Math.max(c1, minC);
        const er2 = Math.min(r2, maxR), ec2 = Math.min(c2, maxC);
        mergeMap.set(`${sr1}:${sc1}`, { rs: er2 - sr1 + 1, cs: ec2 - sc1 + 1 });
        for (let rr = sr1; rr <= er2; rr++) for (let cc = sc1; cc <= ec2; cc++) {
          if (rr !== sr1 || cc !== sc1) skipSet.add(`${rr}:${cc}`);
        }
      });

      const visibleCols = [];
      let totalW = 0;
      for (let c = minC; c <= maxC; c++) {
        if (ws.getColumn(c).hidden) continue;
        const w = ws.getColumn(c).width || 10;
        visibleCols.push({ c, w });
        totalW += w;
      }

      const targetPxW = orient === 'landscape' ? 1090 : 760;
      let scale = Math.min(1.12, targetPxW / Math.max(200, totalW * 7.6));

      if (ws.pageSetup?.fitToPage && ws.pageSetup?.fitToHeight >= 1) {
        let estH = 0;
        for (let r = minR; r <= maxR; r++) {
          const ro = ws.getRow(r);
          if (!ro.hidden) estH += (ro.height || 18) * 1.33 * scale;
          if (imgByRow.has(r)) estH += imgByRow.get(r).length * 260;
        }
        const targetH = (orient === 'landscape' ? 720 : 1040) * ws.pageSetup.fitToHeight;
        if (estH > targetH) scale *= (targetH / estH) * 0.94;
      }

      const breakSet = new Set((ws.rowBreaks || []).map((b) => b.id));
      html += `<div style="${sIdx > 0 ? 'break-before:page;page-break-before:always;' : ''}page:${orient === 'landscape' ? 'land' : 'port'};">`;
      html += `<table class="xl-sheet" dir="${isRTL ? 'rtl' : 'ltr'}"><colgroup>`;
      visibleCols.forEach((vc) => { html += `<col style="width:${((vc.w / (totalW || 1)) * 100).toFixed(2)}%">`; });
      html += `</colgroup><tbody>`;

      for (let r = minR; r <= maxR; r++) {
        const rowObj = ws.getRow(r);
        if (rowObj.hidden && !imgByRow.has(r)) continue;
        if (imgByRow.has(r)) {
          imgByRow.get(r).forEach((src) => {
            html += `<tr style="break-inside:avoid;"><td colspan="${visibleCols.length}" class="xl-img-wrap"><img src="${src}"></td></tr>`;
          });
        }
        if (rowObj.hidden) continue;
        const rhPt = rowObj.height;
        const trStyle = rhPt ? `height:${(rhPt * 1.33 * scale).toFixed(1)}px;` : '';
        const doBreak = breakSet.has(r) && r < maxR - 1;
        html += `<tr style="${trStyle}break-inside:avoid;"${doBreak ? ' class="xl-break"' : ''}>`;
        for (const vc of visibleCols) {
          const c = vc.c;
          if (skipSet.has(`${r}:${c}`)) continue;
          const cell = rowObj.getCell(c);
          const mg = mergeMap.get(`${r}:${c}`);
          let val = '';
          const rawV = cell.value;
          const rf = resolveCellFormula(ws, cell);
          if (rf) {
            let calc = rf.result;
            if (hf && rf.formula && rf.formula !== 'SHARED') {
              try {
                const sid = hf.getSheetId(ws.name);
                const hv = hf.getCellValue({ sheet: sid, col: c - 1, row: r - 1 });
                if (hv !== null && hv !== undefined && typeof hv !== 'object') calc = hv;
              } catch {}
            }
            val = calc ?? '';
          } else if (rawV !== null && rawV !== undefined) {
            if (typeof rawV === 'object' && Array.isArray(rawV.richText)) val = rawV.richText.map((t) => t.text || '').join('');
            else if (typeof rawV === 'object') val = rawV.result ?? rawV.text ?? '';
            else val = rawV;
          }
          if (typeof val === 'number' && cell.numFmt && cell.numFmt.includes('#,##0')) {
            val = val.toLocaleString('en-US');
          }
          const strVal = String(val);
          const isShortToken = !strVal.includes(' ') && strVal.length <= 16;
          const bg = cell.fill?.type === 'pattern' ? argbToCss(cell.fill.fgColor?.argb, '') : '';
          const fg = argbToCss(cell.font?.color?.argb, '#000000');
          const fPt = cell.font?.size || 11;
          const fPx = Math.max(7.5, fPt * 1.33 * scale).toFixed(1);
          const bdr = (cell.border?.top || cell.border?.left || cell.border?.bottom || cell.border?.right) ? '1px solid #444' : 'none';
          const fw = cell.font?.bold ? '700' : '400';
          const align = cell.alignment?.horizontal || (isRTL ? 'right' : 'left');
          const wrapCss = isShortToken ? 'white-space:nowrap;overflow-wrap:normal;' : 'overflow-wrap:break-word;';
          const st = `background:${bg || 'transparent'};color:${fg};border:${bdr};font-weight:${fw};font-size:${fPx}px;text-align:${align};padding:1px 3px;${wrapCss}`;
          html += `<td${mg ? ` rowspan="${mg.rs}" colspan="${mg.cs}"` : ''} style="${st}">${strVal.replace(/</g, '&lt;').replace(/\n/g, '<br>')}</td>`;
        }
        html += `</tr>`;
      }
      html += `</tbody></table></div>`;
    });

    $('printArea').innerHTML = html;
    window.print();
  } catch (err) {
    lastExcelError = err.message;
    $('excelErrorText').textContent = 'Excel Error: ' + err.message;
    $('excelErrorBox').classList.remove('hidden');
  }
};

document.addEventListener('DOMContentLoaded', () => {
  $('copyStandaloneLogicBtn').onclick = () => {
    navigator.clipboard.writeText(LOGIC_AND_PROTOCOL_V4);
    showToast('Logic & A4 Protocol copied');
  };
  if ($('excelToPdfBtn')) $('excelToPdfBtn').onclick = excelToPdfPrint;
});
