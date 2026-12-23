const STORAGE_SETTINGS = 'gemini_amoled_settings_v2';
const STORAGE_CHATS = 'gemini_amoled_chats_v1';

const defaultSettings = {
  apiKey: '',
  model: 'gemini-helium',
  customModel: '',
  thinkingLevel: '',
  useSearch: false,
  serperKey: '',
  temperature: 0.7,
  memory: '',
  systemPrompt: ''
};

let settings = { ...loadJSON(STORAGE_SETTINGS, defaultSettings) };
if (!settings.apiKey) {
  const old = loadJSON('gemini_amoled_settings_v1', null);
  if (old?.apiKey) settings = { ...defaultSettings, ...old };
}
let chats = loadJSON(STORAGE_CHATS, []);
if (!Array.isArray(chats)) chats = [];
let currentChatId = chats[0]?.id || null;
let pendingAttachments = [];
let sessionMediaMap = new Map();
let lastUploadedXlsx = null;
let activeXhr = null;
let streamAborted = false;
let userScrolledUp = false;

const $ = (id) => document.getElementById(id);

function loadJSON(key, fallback) {
  try {
    const raw = localStorage.getItem(key);
    if (!raw) return structuredClone(fallback);
    const parsed = JSON.parse(raw);
    return Array.isArray(fallback) ? parsed : { ...fallback, ...parsed };
  } catch { return structuredClone(fallback); }
}

function saveSettings() {
  try { localStorage.setItem(STORAGE_SETTINGS, JSON.stringify(settings)); } catch {}
}
function saveChats() {
  const clean = chats.slice(0, 40).map((c) => ({
    ...c,
    usage: c.usage || null,
    messages: c.messages.map((m) => ({
      id: m.id, role: m.role, text: m.text, thought: m.thought || '',
      thinkSeconds: m.thinkSeconds || '', sources: m.sources || [],
      attachmentsMeta: m.attachmentsMeta || [], savedTextParts: m.savedTextParts || []
    }))
  }));
  try { localStorage.setItem(STORAGE_CHATS, JSON.stringify(clean)); } catch { showToast('Browser storage full'); }
}

function getActiveModel() {
  return settings.model === 'custom' ? (settings.customModel.trim() || 'gemini-helium') : settings.model;
}

function showToast(msg) {
  const t = $('toast');
  t.textContent = msg;
  t.classList.remove('hidden');
  clearTimeout(showToast._t);
  showToast._t = setTimeout(() => t.classList.add('hidden'), 2800);
}

function setProgress(pct, label) {
  $('progressWrap').classList.remove('hidden');
  $('progressText').textContent = label || 'Processing...';
  const clamped = Math.max(0, Math.min(100, Math.round(pct)));
  $('progressPct').textContent = clamped + '%';
  $('progressFill').style.width = clamped + '%';
}
function hideProgress() {
  $('progressWrap').classList.add('hidden');
  $('progressFill').style.width = '0%';
}

function escapeHtml(str) {
  return String(str).replace(/[&<>"']/g, (c) => ({ '&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;' }[c]));
}

function renderMarkdown(md) {
  if (!md) return '';
  if (window.marked && window.DOMPurify) {
    window.marked.setOptions({ gfm: true, breaks: true });
    return window.DOMPurify.sanitize(window.marked.parse(md), { ADD_ATTR: ['target', 'rel'] });
  }
  return `<pre style="white-space:pre-wrap">${escapeHtml(md)}</pre>`;
}

function formatTokens(n) {
  if (!n) return '0';
  if (n >= 1000) return (n / 1000).toFixed(1) + 'K';
  return String(n);
}

function updateTokenBadge() {
  const chat = getChat();
  const u = chat?.usage;
  if (u?.totalTokenCount) {
    $('tokenBadge').textContent = `${formatTokens(u.totalTokenCount)} / 1M`;
  } else {
    const chars = (chat?.messages || []).reduce((acc, m) => acc + (m.text?.length || 0) + (m.savedTextParts || []).reduce((a, p) => a + (p.text?.length || 0), 0), 0);
    $('tokenBadge').textContent = chars ? `~${formatTokens(Math.round(chars / 3.5))} / 1M` : '0 / 1M';
  }
}

function getChat() {
  return chats.find((c) => c.id === currentChatId) || null;
}

function createNewChat() {
  const id = 'c_' + Date.now();
  chats.unshift({ id, title: 'New Chat', messages: [], usage: null });
  currentChatId = id;
  userScrolledUp = false;
  saveChats();
  renderChatList();
  renderMessages();
  updateTokenBadge();
  closeSidebar();
}

function renderChatList() {
  const list = $('chatList');
  list.innerHTML = '';
  chats.forEach((c) => {
    const row = document.createElement('div');
    row.className = 'chat-item' + (c.id === currentChatId ? ' active' : '');
    const title = document.createElement('span');
    title.className = 'chat-title';
    title.textContent = c.title || 'Chat';
    row.onclick = () => {
      currentChatId = c.id; userScrolledUp = false;
      renderChatList(); renderMessages(); updateTokenBadge(); closeSidebar();
    };
    const del = document.createElement('button');
    del.className = 'chat-del';
    del.textContent = '🗑';
    del.onclick = (e) => {
      e.stopPropagation();
      chats = chats.filter((x) => x.id !== c.id);
      if (currentChatId === c.id) currentChatId = chats[0]?.id || null;
      saveChats(); renderChatList(); renderMessages(); updateTokenBadge();
    };
    row.append(title, del);
    list.appendChild(row);
  });
}

function renderMessages() {
  const box = $('messagesContainer');
  const chat = getChat();
  box.innerHTML = '';
  if (!chat || chat.messages.length === 0) {
    box.appendChild(buildWelcome());
    updateTokenBadge();
    return;
  }
  chat.messages.forEach((m) => box.appendChild(createMessageEl(m)));
  if (!userScrolledUp) box.scrollTop = box.scrollHeight;
  updateTokenBadge();
}

function buildWelcome() {
  const d = document.createElement('div');
  d.id = 'welcomeScreen';
  d.className = 'welcome';
  d.innerHTML = `<div class="spark">✦</div><h1>Google AI Studio · AMOLED</h1><p>Attach .xlsx, PDF, images, or code. Edit spreadsheets with styles & download projects as ZIP.</p>
  <div id="quickPrompts" class="chips">
    <button class="chip" data-prompt="Edit the attached Excel file while preserving column widths, colors, borders, formulas, and single-page A4 print layout.">Edit Excel (.xlsx)</button>
    <button class="chip" data-prompt="Build a styled monthly expense tracker Excel (.xlsx) ready to download.">Create Styled Excel</button>
  </div>`;
  return d;
}

function extractThoughtStage(thought) {
  if (!thought) return 'Thinking...';
  const matches = [...thought.matchAll(/\*\*([^*\n]{3,65})\*\*/g)];
  if (matches.length) return matches[matches.length - 1][1].trim();
  const lines = thought.trim().split('\n').filter((l) => l.trim());
  return (lines[lines.length - 1] || 'Thinking...').slice(0, 55);
}

function createMessageEl(m, isStreaming = false) {
  const wrap = document.createElement('div');
  wrap.className = `msg ${m.role}`;
  wrap.dataset.id = m.id;

  const bubble = document.createElement('div');
  bubble.className = 'bubble';
  bubble.setAttribute('dir', 'auto');

  if (m.attachmentsMeta?.length) {
    const attDiv = document.createElement('div');
    attDiv.className = 'msg-att-list';
    m.attachmentsMeta.forEach((a) => {
      const b = document.createElement('span');
      b.className = 'att-badge';
      b.textContent = a;
      attDiv.appendChild(b);
    });
    bubble.appendChild(attDiv);
  }

  if (m.role === 'model' && (m.thought || isStreaming)) {
    const det = document.createElement('details');
    det.className = 'think-box';
    if (isStreaming && m.thought) det.open = true;
    const sum = document.createElement('summary');
    const stage = isStreaming ? extractThoughtStage(m.thought) : 'Thoughts';
    sum.innerHTML = `<span class="think-left">${isStreaming ? '<span class="pulse-dot"></span>' : '✦'}<span class="think-label">${isStreaming ? escapeHtml(stage) : `Thought for ${m.thinkSeconds || '0.0'}s`}</span></span><span class="think-timer">${m.thinkSeconds ? m.thinkSeconds + 's' : '0.0s'}</span>`;
    const tBody = document.createElement('div');
    tBody.className = 'think-body';
    tBody.innerHTML = renderMarkdown(m.thought || 'Waiting for model...');
    det.append(sum, tBody);
    bubble.appendChild(det);
  }

  const contentDiv = document.createElement('div');
  contentDiv.className = 'msg-content';
  contentDiv.innerHTML = m.role === 'user'
    ? `<p style="white-space:pre-wrap;margin:0">${escapeHtml(m.text)}</p>`
    : renderMarkdown(m.text || (isStreaming ? '...' : ''));
  bubble.appendChild(contentDiv);

  if (m.sources?.length) {
    const srcDiv = document.createElement('div');
    srcDiv.className = 'sources-box';
    m.sources.forEach((s) => {
      const a = document.createElement('a');
      a.className = 'source-link';
      a.href = s.uri; a.target = '_blank'; a.rel = 'noopener noreferrer';
      a.textContent = '🔗 ' + (s.title || 'Source');
      srcDiv.appendChild(a);
    });
    bubble.appendChild(srcDiv);
  }

  if (m.role === 'model' && !isStreaming) enhanceRichElements(bubble);
  wrap.appendChild(bubble);

  if (m.role === 'model' && m.text && !isStreaming) {
    const hasCode = bubble.querySelectorAll('.code-block').length > 0;
    const act = document.createElement('div');
    act.className = 'msg-actions';
    act.innerHTML = `
      <button class="mini-btn" data-act="copy">📋 Copy</button>
      ${hasCode ? '<button class="mini-btn" data-act="zip">📦 ZIP</button>' : ''}
      <button class="mini-btn" data-act="xlsx">📊 Excel (.xlsx)</button>
      <button class="mini-btn" data-act="md">📄 MD</button>
      <button class="mini-btn" data-act="pdf">🖨 PDF</button>
    `;
    act.onclick = (e) => {
      const btn = e.target.closest('button');
      if (!btn) return;
      const a = btn.dataset.act;
      if (a === 'copy') { navigator.clipboard.writeText(m.text); showToast('Copied'); }
      if (a === 'zip') exportCodeAsZip(bubble);
      if (a === 'xlsx') exportMessageToExcel(m, bubble);
      if (a === 'md') downloadBlob(new Blob([m.text], { type: 'text/markdown;charset=utf-8' }), `gemini-${m.id}.md`);
      if (a === 'pdf') window.print();
    };
    wrap.appendChild(act);
  }
  return wrap;
}

function enhanceRichElements(bubble) {
  bubble.querySelectorAll('pre').forEach((pre) => {
    if (pre.parentElement?.classList.contains('code-block')) return;
    const code = pre.querySelector('code');
    const langMatch = (code?.className || '').match(/language-([\w-]+)/);
    const lang = langMatch ? langMatch[1] : 'txt';
    const isExcelJS = lang.toLowerCase() === 'exceljs';
    const extMap = { python:'py', javascript:'js', typescript:'ts', html:'html', css:'css', json:'json', bash:'sh', shell:'sh', sql:'sql', csv:'csv', markdown:'md', exceljs:'js' };
    const ext = extMap[lang.toLowerCase()] || lang.toLowerCase();

    const box = document.createElement('div');
    box.className = 'code-block';
    const head = document.createElement('div');
    head.className = 'code-head';
    head.innerHTML = `<span>${escapeHtml(lang)}</span><div class="code-actions"><button class="mini-btn copy-code">Copy</button><button class="mini-btn dl-code">.${escapeHtml(ext)}</button></div>`;
    pre.parentNode.insertBefore(box, pre);
    box.append(head, pre);

    head.querySelector('.copy-code').onclick = () => { navigator.clipboard.writeText(pre.innerText); showToast('Code copied'); };
    head.querySelector('.dl-code').onclick = () => downloadBlob(new Blob([pre.innerText], { type: 'text/plain;charset=utf-8' }), `code.${ext}`);

    if (isExcelJS) {
      const bar = document.createElement('div');
      bar.className = 'excel-run-bar';
      const runBtn = document.createElement('button');
      runBtn.className = 'excel-run-btn';
      runBtn.textContent = '⚡ Run & Download Excel (.xlsx)';
      runBtn.onclick = () => runExcelJSBlock(pre.innerText, bar, runBtn);
      bar.appendChild(runBtn);
      box.appendChild(bar);
    }
  });

  bubble.querySelectorAll('table').forEach((table, idx) => {
    if (table.parentElement?.classList.contains('table-wrap')) return;
    const wrap = document.createElement('div');
    wrap.className = 'table-wrap';
    table.parentNode.insertBefore(wrap, table);
    wrap.appendChild(table);

    const tools = document.createElement('div');
    tools.className = 'table-tools';
    tools.innerHTML = `<button class="mini-btn t-xlsx">⬇ Excel (.xlsx)</button><button class="mini-btn t-csv">⬇ CSV</button>`;
    wrap.after(tools);
    tools.querySelector('.t-xlsx').onclick = () => exportTablesToWorkbook([table], `table-${idx + 1}.xlsx`);
    tools.querySelector('.t-csv').onclick = () => exportTableToCSV(table, `table-${idx + 1}.csv`);
  });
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
  return formula.replace(/(\$?)([A-Z]{1,3})(\$?\d+)/g, (m, d1, col, row) => {
    if (d1 === '$') return m;
    return numToCol(Math.max(1, colToNum(col) + colOffset)) + row;
  });
}
function copyColumnsBlock(ws, fromCol, toCol, fromRow, toRow, destStartCol) {
  const sCol = typeof fromCol === 'string' ? colToNum(fromCol) : fromCol;
  const eCol = typeof toCol === 'string' ? colToNum(toCol) : toCol;
  const dCol = typeof destStartCol === 'string' ? colToNum(destStartCol) : destStartCol;
  const offset = dCol - sCol;

  for (let c = sCol; c <= eCol; c++) {
    ws.getColumn(c + offset).width = ws.getColumn(c).width || 14;
  }
  for (let r = fromRow; r <= toRow; r++) {
    const srcRow = ws.getRow(r);
    if (srcRow.height) ws.getRow(r).height = srcRow.height;
    for (let c = sCol; c <= eCol; c++) {
      const sc = srcRow.getCell(c);
      const dc = srcRow.getCell(c + offset);
      if (sc.style) dc.style = JSON.parse(JSON.stringify(sc.style));
      if (sc.value && typeof sc.value === 'object' && sc.value.formula) {
        dc.value = { formula: shiftFormulaCols(sc.value.formula, offset) };
      } else {
        dc.value = sc.value;
      }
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

async function runExcelJSBlock(codeText, bar, btn) {
  if (!window.ExcelJS) return showToast('ExcelJS not loaded yet');
  const oldErr = bar.querySelector('.excel-err-btn');
  if (oldErr) oldErr.remove();

  btn.disabled = true;
  btn.textContent = '⏳ Building Excel...';
  try {
    const workbook = new window.ExcelJS.Workbook();
    if (lastUploadedXlsx?.buffer) await workbook.xlsx.load(lastUploadedXlsx.buffer.slice(0));
    const AsyncFn = Object.getPrototypeOf(async function () {}).constructor;
    const fn = new AsyncFn('workbook', 'ExcelJS', 'ws', 'copyColumnsBlock', codeText);
    const customName = await fn(workbook, window.ExcelJS, workbook.worksheets[0], copyColumnsBlock);

    workbook.worksheets.forEach((s) => {
      if (s.pageSetup?.fitToPage && s.properties) s.properties.outlineProperties = undefined;
    });

    const outBuffer = await workbook.xlsx.writeBuffer();
    const baseName = lastUploadedXlsx?.name ? lastUploadedXlsx.name.replace(/\.xlsx$/i, '-edited.xlsx') : `gemini-excel-${Date.now()}.xlsx`;
    const fileName = (typeof customName === 'string' && customName.trim()) ? (customName.endsWith('.xlsx') ? customName.trim() : customName.trim() + '.xlsx') : baseName;
    downloadBlob(new Blob([outBuffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }), fileName);
    showToast(`Downloaded ${fileName}`);
  } catch (err) {
    showToast('Excel error: ' + err.message);
    const fixBtn = document.createElement('button');
    fixBtn.className = 'excel-err-btn';
    fixBtn.textContent = '🔧 Auto-fix error';
    fixBtn.onclick = () => {
      $('promptInput').value = `The previous exceljs script threw:\n${err.message}\nFix the script and send it again inside \`\`\`exceljs.`;
      sendMessage();
    };
    bar.appendChild(fixBtn);
  } finally {
    btn.disabled = false;
    btn.textContent = '⚡ Run & Download Excel (.xlsx)';
  }
}

async function exportCodeAsZip(bubble) {
  if (!window.JSZip) return showToast('JSZip library not loaded');
  const blocks = Array.from(bubble.querySelectorAll('.code-block'));
  if (!blocks.length) return showToast('No code blocks found');
  const zip = new window.JSZip();
  const usedNames = new Set();
  const extMap = { python:'py', javascript:'js', typescript:'ts', html:'html', css:'css', json:'json', bash:'sh', shell:'sh', sql:'sql', csv:'csv', markdown:'md', exceljs:'js', yaml:'yml', yml:'yml' };

  blocks.forEach((box, idx) => {
    const lang = (box.querySelector('.code-head span')?.textContent || 'txt').trim().toLowerCase();
    const code = box.querySelector('pre')?.innerText || '';
    const ext = extMap[lang] || lang || 'txt';
    let name = '';
    const firstLine = code.split('\n')[0] || '';
    const commentMatch = firstLine.match(/^(?:\/\/|#|<!--|\/\*)\s*([\w./-]+\.[a-z0-9]{1,8})/i);
    if (commentMatch) name = commentMatch[1];
    if (!name && box.previousElementSibling) {
      const prevTxt = box.previousElementSibling.textContent || '';
      const fileMatch = prevTxt.match(/([\w./-]+\.(?:html|css|js|ts|py|json|yml|yaml|md|sh|sql|txt|svg))/i);
      if (fileMatch) name = fileMatch[1];
    }
    if (!name) name = `file-${idx + 1}.${ext}`;
    while (usedNames.has(name)) name = `${idx + 1}-${name}`;
    usedNames.add(name);
    zip.file(name, code);
  });

  const blob = await zip.generateAsync({ type: 'blob' });
  downloadBlob(blob, `code-bundle-${Date.now()}.zip`);
  showToast('ZIP downloaded');
}

function tableToAOA(table) {
  return Array.from(table.querySelectorAll('tr')).map((tr) =>
    Array.from(tr.querySelectorAll('th,td')).map((cell) => {
      const txt = cell.innerText.trim();
      const num = Number(txt.replace(/,/g, ''));
      return txt !== '' && !isNaN(num) && /^-?[\d,.]+$/.test(txt) ? num : txt;
    })
  );
}

function exportTablesToWorkbook(tables, filename) {
  if (!window.XLSX) return showToast('SheetJS not loaded');
  const wb = window.XLSX.utils.book_new();
  tables.forEach((t, i) => {
    const aoa = tableToAOA(t);
    const ws = window.XLSX.utils.aoa_to_sheet(aoa);
    if (aoa.some((r) => r.some((c) => /[\u0600-\u06FF]/.test(String(c))))) ws['!views'] = [{ rightToLeft: true }];
    ws['!cols'] = (aoa[0] || []).map((_, col) => ({ wch: Math.min(45, Math.max(10, ...aoa.map((r) => String(r[col] ?? '').length + 2))) }));
    window.XLSX.utils.book_append_sheet(wb, ws, `Sheet${i + 1}`);
  });
  window.XLSX.writeFile(wb, filename);
  showToast('Excel downloaded');
}

function exportTableToCSV(table, filename) {
  const aoa = tableToAOA(table);
  const csv = '\uFEFF' + aoa.map((r) => r.map((v) => `"${String(v).replace(/"/g, '""')}"`).join(',')).join('\n');
  downloadBlob(new Blob([csv], { type: 'text/csv;charset=utf-8' }), filename);
}

function exportMessageToExcel(m, bubble) {
  if (!window.XLSX) return showToast('SheetJS not loaded');
  const tables = Array.from(bubble.querySelectorAll('table'));
  if (tables.length) return exportTablesToWorkbook(tables, `gemini-excel-${Date.now()}.xlsx`);
  const jsonMatches = [...m.text.matchAll(/```json\s*([\s\S]*?)```/gi)];
  const wb = window.XLSX.utils.book_new();
  let added = 0;
  jsonMatches.forEach((match) => {
    try {
      const data = JSON.parse(match[1]);
      if (Array.isArray(data) && data.length && typeof data[0] === 'object') {
        const ws = window.XLSX.utils.json_to_sheet(data);
        ws['!views'] = [{ rightToLeft: true }];
        window.XLSX.utils.book_append_sheet(wb, ws, `Data${++added}`);
      }
    } catch {}
  });
  if (added) {
    window.XLSX.writeFile(wb, `gemini-data-${Date.now()}.xlsx`);
    return showToast('Excel created from JSON');
  }
  const lines = m.text.split('\n').filter((l) => l.trim()).map((l) => [l]);
  const ws = window.XLSX.utils.aoa_to_sheet(lines.length ? lines : [['Empty']]);
  ws['!views'] = [{ rightToLeft: true }];
  window.XLSX.utils.book_append_sheet(wb, ws, 'Text');
  window.XLSX.writeFile(wb, `gemini-text-${Date.now()}.xlsx`);
  showToast('No table found; exported lines to Excel');
}

function downloadBlob(blob, filename) {
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url; a.download = filename; a.click();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

async function inspectXlsxStructure(buf, fileName) {
  let text = `[Attached original .xlsx file for ExcelJS editing: ${fileName}]\n`;
  if (window.ExcelJS) {
    try {
      const wb = new window.ExcelJS.Workbook();
      await wb.xlsx.load(buf.slice(0));
      text += `Sheets: ${wb.worksheets.length}\n`;
      for (let idx = 0; idx < wb.worksheets.length; idx++) {
        const ws = wb.worksheets[idx];
        setProgress(25 + ((idx + 1) / wb.worksheets.length) * 70, `Inspecting ${ws.name}...`);
        const isRTL = !!ws.views?.[0]?.rightToLeft;
        text += `\n=== Sheet ${idx + 1}: "${ws.name}" (rows:${ws.rowCount}, cols:${ws.columnCount}, RTL:${isRTL} ${isRTL ? '[Note: in RTL, col A is rightmost, cols G+ are to the left]' : ''}) ===\n`;
        const merges = ws.model?.merges || [];
        if (merges.length) text += `Merges: ${merges.slice(0, 80).join(', ')}\n`;
        const colWidths = [];
        for (let c = 1; c <= Math.min(ws.columnCount || 15, 25); c++) {
          colWidths.push(`${ws.getColumn(c).letter}:${Math.round(ws.getColumn(c).width || 9)}`);
        }
        if (colWidths.length) text += `ColWidths: ${colWidths.join(', ')}\n`;
        const maxR = Math.min(ws.rowCount, 120);
        const maxC = Math.min(ws.columnCount || 20, 26);
        for (let r = 1; r <= maxR; r++) {
          const row = ws.getRow(r);
          const cells = [];
          for (let c = 1; c <= maxC; c++) {
            const cell = row.getCell(c);
            if (cell.master && cell.master.address !== cell.address) continue;
            const v = cell.value;
            if (v !== null && v !== undefined && v !== '') {
              let valStr = '';
              if (typeof v === 'object' && v.formula) valStr = `=${v.formula} (res:${v.result ?? ''})`;
              else if (typeof v === 'object' && v.richText) valStr = v.richText.map((t) => t.text).join('');
              else valStr = String(v);
              const fill = cell.fill?.fgColor?.argb ? `[fill:${cell.fill.fgColor.argb}]` : '';
              cells.push(`${cell.address}:${valStr}${fill}`);
            }
          }
          if (cells.length) text += `R${r}: ${cells.join(' | ')}\n`;
        }
      }
      return { text: text.slice(0, 140000), sheetCount: wb.worksheets.length };
    } catch {}
  }
  const wb2 = window.XLSX.read(buf, { type: 'array' });
  wb2.SheetNames.forEach((name) => {
    text += `\n--- Sheet: ${name} ---\n${window.XLSX.utils.sheet_to_csv(wb2.Sheets[name]).slice(0, 120000)}\n`;
  });
  return { text, sheetCount: wb2.SheetNames.length };
}

function readFileWithProgress(file, asType) {
  return new Promise((resolve, reject) => {
    const r = new FileReader();
    r.onprogress = (e) => {
      if (e.lengthComputable) setProgress((e.loaded / e.total) * 100, `Reading ${file.name}...`);
    };
    r.onload = () => resolve(r.result);
    r.onerror = reject;
    if (asType === 'arrayBuffer') r.readAsArrayBuffer(file);
    else if (asType === 'dataURL') r.readAsDataURL(file);
    else r.readAsText(file);
  });
}

async function handleFiles(files) {
  for (const file of files) {
    setProgress(5, `Preparing ${file.name}...`);
    const ext = file.name.split('.').pop().toLowerCase();
    try {
      if (ext === 'xlsx') {
        const buf = await readFileWithProgress(file, 'arrayBuffer');
        lastUploadedXlsx = { name: file.name, buffer: buf.slice(0) };
        const info = await inspectXlsxStructure(buf, file.name);
        setProgress(100, `Ready: ${file.name}`);
        pendingAttachments.push({ kind: 'text', label: `📊 ${file.name} (${info.sheetCount} sheets)`, text: info.text });
      } else if (['xls', 'ods', 'csv'].includes(ext)) {
        if (!window.XLSX) { showToast('SheetJS not ready'); continue; }
        const buf = await readFileWithProgress(file, 'arrayBuffer');
        const wb = window.XLSX.read(buf, { type: 'array' });
        let text = `[Spreadsheet: ${file.name}]\n`;
        wb.SheetNames.forEach((name) => {
          text += `\n--- Sheet: ${name} ---\n${window.XLSX.utils.sheet_to_csv(wb.Sheets[name]).slice(0, 120000)}\n`;
        });
        pendingAttachments.push({ kind: 'text', label: `📊 ${file.name} (${wb.SheetNames.length} sheets)`, text });
      } else if (file.type.startsWith('image/') || ext === 'pdf') {
        if (file.size > 18 * 1024 * 1024) { showToast(`${file.name} exceeds 18MB`); continue; }
        const dataUrl = await readFileWithProgress(file, 'dataURL');
        const b64 = String(dataUrl).split(',')[1];
        const mime = file.type || (ext === 'pdf' ? 'application/pdf' : 'image/png');
        pendingAttachments.push({ kind: 'inline', label: `${ext === 'pdf' ? '📕' : '🖼'} ${file.name}`, mimeType: mime, data: b64 });
      } else {
        const txt = await readFileWithProgress(file, 'text');
        pendingAttachments.push({ kind: 'text', label: `📄 ${file.name}`, text: `[File: ${file.name}]\n\`\`\`\n${txt.slice(0, 120000)}\n\`\`\`` });
      }
    } catch { showToast(`Failed to read ${file.name}`); }
  }
  setTimeout(hideProgress, 500);
  renderPendingAttachments();
}

function renderPendingAttachments() {
  const box = $('attachmentsPreview');
  box.innerHTML = '';
  if (!pendingAttachments.length) return box.classList.add('hidden');
  box.classList.remove('hidden');
  pendingAttachments.forEach((a, i) => {
    const chip = document.createElement('div');
    chip.className = 'att-chip';
    chip.innerHTML = `<span>${escapeHtml(a.label)}</span><button>×</button>`;
    chip.querySelector('button').onclick = () => { pendingAttachments.splice(i, 1); renderPendingAttachments(); };
    box.appendChild(chip);
  });
}

async function runFreeWebSearch(query) {
  if (settings.serperKey?.trim()) {
    try {
      const res = await fetch('https://google.serper.dev/search', {
        method: 'POST',
        headers: { 'X-API-KEY': settings.serperKey.trim(), 'Content-Type': 'application/json' },
        body: JSON.stringify({ q: query, num: 5 })
      });
      if (res.ok) {
        const d = await res.json();
        const items = (d.organic || []).slice(0, 5).map((r) => ({ title: r.title, uri: r.link, snippet: r.snippet }));
        if (items.length) return items;
      }
    } catch {}
  }
  try {
    const res = await fetch('https://api.tavily.com/search', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json', 'X-Tavily-Access-Mode': 'keyless' },
      body: JSON.stringify({ query, max_results: 5, search_depth: 'basic' })
    });
    if (res.ok) {
      const d = await res.json();
      const items = (d.results || []).slice(0, 5).map((r) => ({ title: r.title, uri: r.url, snippet: r.content }));
      if (items.length) return items;
    }
  } catch {}
  try {
    const res = await fetch(`https://s.jina.ai/${encodeURIComponent(query)}`, { headers: { Accept: 'application/json' } });
    if (res.ok) {
      const d = await res.json();
      const items = (d.data || []).slice(0, 5).map((r) => ({ title: r.title, uri: r.url, snippet: (r.description || r.content || '').slice(0, 600) }));
      if (items.length) return items;
    }
  } catch {}
  return [];
}

function buildCapabilityInstruction() {
  const parts = [];
  parts.push(`ExcelJS Browser Capabilities:
- This app runs ExcelJS directly in the browser. When the user asks to edit an attached .xlsx file or create a styled Excel file, NEVER say you cannot edit or output .xlsx files. Output JavaScript inside a \`\`\`exceljs code block.
- Predefined variables: workbook (pre-loaded .xlsx or blank), ExcelJS, ws (first sheet), and helper copyColumnsBlock(ws, fromCol, toCol, fromRow, toRow, destStartCol).
- CRITICAL layout rules: Always use copyColumnsBlock(...) when duplicating columns OR explicitly copy ws.getColumn(dst).width = ws.getColumn(src).width and merges, so columns never squish into one narrow column. In RTL sheets (RTL: true), Column A is rightmost and G+ are to the left. For single-page A4 print: ws.pageSetup = { ...ws.pageSetup, paperSize: 9, fitToPage: true, fitToWidth: 1, fitToHeight: 1 }. Do not use import, require, fs, or writeFile.`);
  if (settings.memory?.trim()) parts.push(`Global User Memory (always remember across chats):\n${settings.memory.trim()}`);
  if (settings.systemPrompt?.trim()) parts.push(settings.systemPrompt.trim());
  return parts.join('\n\n');
}

function sendMessage() {
  const text = $('promptInput').value.trim();
  if (!text && !pendingAttachments.length) return;
  if (!settings.apiKey.trim()) {
    showToast('Please enter your Gemini API Key in Settings');
    openSettings();
    return;
  }
  if (!getChat()) createNewChat();
  const chat = getChat();

  const userMsgId = 'u_' + Date.now();
  const savedTextParts = [];
  const inlineParts = [];
  const attachmentsMeta = pendingAttachments.map((a) => a.label);

  pendingAttachments.forEach((a) => {
    if (a.kind === 'text') savedTextParts.push({ text: a.text });
    else if (a.kind === 'inline') inlineParts.push({ inlineData: { mimeType: a.mimeType, data: a.data } });
  });
  if (inlineParts.length) sessionMediaMap.set(userMsgId, inlineParts);

  const startChatAndStream = async () => {
    let searchSources = [];
    if (settings.useSearch && text) {
      setProgress(20, 'Searching the web...');
      searchSources = await runFreeWebSearch(text);
      if (searchSources.length) {
        const searchBlock = searchSources.map((s, i) => `[${i + 1}] ${s.title}\nURL: ${s.uri}\n${s.snippet}`).join('\n\n');
        savedTextParts.push({ text: `[Live web search results — cite relevant URLs]\n${searchBlock}` });
      }
    }

    const userMsg = { id: userMsgId, role: 'user', text: text || 'Analyze the attached file.', attachmentsMeta, savedTextParts };
    if (chat.messages.length === 0 && text) chat.title = text.slice(0, 36);
    chat.messages.push(userMsg);

    $('promptInput').value = '';
    $('promptInput').style.height = 'auto';
    pendingAttachments = [];
    renderPendingAttachments();

    const modelMsg = { id: 'm_' + (Date.now() + 1), role: 'model', text: '', thought: '', thinkSeconds: '0.0', sources: searchSources };
    chat.messages.push(modelMsg);
    userScrolledUp = false;
    streamAborted = false;
    $('scrollBottomBtn').classList.add('hidden');
    renderChatList();

    const box = $('messagesContainer');
    const welcome = $('welcomeScreen');
    if (welcome) welcome.remove();
    box.appendChild(createMessageEl(userMsg));
    const streamEl = createMessageEl(modelMsg, true);
    box.appendChild(streamEl);
    box.scrollTop = box.scrollHeight;

    const contentEl = streamEl.querySelector('.msg-content');
    const thinkBox = streamEl.querySelector('.think-box');
    const thinkTimerEl = streamEl.querySelector('.think-timer');
    const thinkLabelEl = streamEl.querySelector('.think-label');
    const thinkBodyEl = streamEl.querySelector('.think-body');
    if (thinkBox) thinkBox.addEventListener('toggle', () => { thinkBox.dataset.userToggled = '1'; });

    const startTime = performance.now();
    const timerInt = setInterval(() => {
      const sec = ((performance.now() - startTime) / 1000).toFixed(1);
      modelMsg.thinkSeconds = sec;
      if (thinkTimerEl) thinkTimerEl.textContent = sec + 's';
    }, 100);

    const contents = [];
    for (const m of chat.messages.slice(0, -1)) {
      const parts = [];
      if (m.savedTextParts?.length) parts.push(...m.savedTextParts);
      const media = sessionMediaMap.get(m.id);
      if (media?.length) parts.push(...media);
      else if (m.attachmentsMeta?.length && m.role === 'user' && !m.savedTextParts?.length) {
        parts.push({ text: `[Previous attachment: ${m.attachmentsMeta.join(', ')}]` });
      }
      if (m.text) parts.push({ text: m.text });
      if (parts.length) contents.push({ role: m.role, parts });
    }

    const body = {
      contents,
      systemInstruction: { parts: [{ text: buildCapabilityInstruction() }] },
      generationConfig: { temperature: Number(settings.temperature) }
    };
    if (settings.thinkingLevel) body.generationConfig.thinkingConfig = { thinkingLevel: settings.thinkingLevel };

    $('sendBtn').classList.add('hidden');
    $('stopBtn').classList.remove('hidden');

    const model = getActiveModel();
    const url = `https://generativelanguage.googleapis.com/v1beta/models/${encodeURIComponent(model)}:streamGenerateContent?alt=sse`;

    const attemptRequest = (attempt) => new Promise((resolve) => {
      const xhr = new XMLHttpRequest();
      activeXhr = xhr;
      xhr.open('POST', url);
      xhr.setRequestHeader('Content-Type', 'application/json');
      xhr.setRequestHeader('x-goog-api-key', settings.apiKey.trim());

      xhr.upload.onprogress = (e) => {
        if (e.lengthComputable && e.total > 4096) {
          setProgress((e.loaded / e.total) * 100, `Uploading: ${(e.loaded / 1024).toFixed(0)} / ${(e.total / 1024).toFixed(0)} KB`);
        }
      };
      xhr.upload.onload = () => {
        if (!$('progressWrap').classList.contains('hidden')) {
          setProgress(100, 'Uploaded. Waiting for response...');
          setTimeout(hideProgress, 600);
        }
      };

      let seen = 0, sseBuf = '';
      const processLine = (line) => {
        if (!line.startsWith('data:')) return;
        const jsonStr = line.slice(5).trim();
        if (!jsonStr || jsonStr === '[DONE]') return;
        try {
          const data = JSON.parse(jsonStr);
          if (data.usageMetadata) { chat.usage = data.usageMetadata; updateTokenBadge(); }
          const parts = data.candidates?.[0]?.content?.parts || [];
          for (const p of parts) {
            if (p.thought && p.text) {
              modelMsg.thought += p.text;
              if (thinkBox && !thinkBox.dataset.userToggled) thinkBox.open = true;
              if (thinkLabelEl) thinkLabelEl.textContent = extractThoughtStage(modelMsg.thought);
              if (thinkBodyEl) {
                thinkBodyEl.innerHTML = renderMarkdown(modelMsg.thought);
                thinkBodyEl.scrollTop = thinkBodyEl.scrollHeight;
              }
            } else if (p.text) {
              modelMsg.text += p.text;
              if (thinkLabelEl) thinkLabelEl.textContent = 'Generating response...';
              contentEl.innerHTML = renderMarkdown(modelMsg.text);
            }
          }
          if (!userScrolledUp) box.scrollTop = box.scrollHeight;
        } catch {}
      };

      xhr.onprogress = () => {
        if (xhr.status >= 200 && xhr.status < 300) {
          const chunk = xhr.responseText.slice(seen);
          seen = xhr.responseText.length;
          sseBuf += chunk;
          const lines = sseBuf.split(/\r?\n/);
          sseBuf = lines.pop() || '';
          lines.forEach(processLine);
        }
      };

      xhr.onload = () => {
        if (xhr.status >= 200 && xhr.status < 300) {
          sseBuf += xhr.responseText.slice(seen);
          sseBuf.split(/\r?\n/).forEach(processLine);
          resolve({ ok: true });
        } else {
          let msg = xhr.responseText;
          try { msg = JSON.parse(xhr.responseText)?.error?.message || msg; } catch {}
          resolve({ ok: false, status: xhr.status, msg });
        }
      };
      xhr.onerror = () => resolve({ ok: false, status: 0, msg: 'Network error' });
      xhr.onabort = () => resolve({ ok: false, aborted: true });
      xhr.send(JSON.stringify(body));
    });

    let result = await attemptRequest(0);
    for (let retry = 1; retry <= 2 && !result.ok && result.status === 503 && !streamAborted && !result.aborted; retry++) {
      if (thinkLabelEl) thinkLabelEl.textContent = `503 busy — retrying (${retry}/2)...`;
      await new Promise((r) => setTimeout(r, 3000));
      if (streamAborted) break;
      modelMsg.text = ''; modelMsg.thought = '';
      result = await attemptRequest(retry);
    }

    clearInterval(timerInt);
    activeXhr = null;
    hideProgress();
    $('stopBtn').classList.add('hidden');
    $('sendBtn').classList.remove('hidden');

    if (result.aborted || streamAborted) modelMsg.text += '\n\n*(Stopped)*';
    else if (!result.ok) modelMsg.text = `❌ Error ${result.status}: ${result.msg}`;
    else if (!modelMsg.text && !modelMsg.thought) modelMsg.text = 'No response received.';

    saveChats();
    const prevTop = box.scrollTop;
    const finalEl = createMessageEl(modelMsg, false);
    streamEl.replaceWith(finalEl);
    if (userScrolledUp) box.scrollTop = prevTop;
    else box.scrollTop = box.scrollHeight;
    updateTokenBadge();
  };

  startChatAndStream();
}

function openSidebar() { $('sidebar').classList.add('open'); $('sidebarOverlay').classList.remove('hidden'); }
function closeSidebar() { $('sidebar').classList.remove('open'); $('sidebarOverlay').classList.add('hidden'); }

function openSettings() {
  $('apiKeyInput').value = settings.apiKey;
  $('modelSelect').value = settings.model;
  $('customModelInput').value = settings.customModel;
  $('customModelWrap').classList.toggle('hidden', settings.model !== 'custom');
  $('thinkingSelect').value = settings.thinkingLevel;
  $('searchToggle').checked = settings.useSearch;
  $('serperKeyInput').value = settings.serperKey || '';
  $('temperatureInput').value = settings.temperature;
  $('tempValue').textContent = settings.temperature;
  $('memoryInput').value = settings.memory || '';
  $('systemPromptInput').value = settings.systemPrompt || '';
  $('settingsModal').classList.remove('hidden');
}

function init() {
  if ('serviceWorker' in navigator) navigator.serviceWorker.register('./sw.js').catch(() => {});
  $('currentModelBadge').textContent = getActiveModel();
  renderChatList();
  renderMessages();

  const msgBox = $('messagesContainer');
  msgBox.addEventListener('scroll', () => {
    const dist = msgBox.scrollHeight - msgBox.scrollTop - msgBox.clientHeight;
    userScrolledUp = dist > 60;
    $('scrollBottomBtn').classList.toggle('hidden', !userScrolledUp);
  });
  $('scrollBottomBtn').onclick = () => {
    userScrolledUp = false;
    msgBox.scrollTop = msgBox.scrollHeight;
    $('scrollBottomBtn').classList.add('hidden');
  };

  $('tokenBadge').onclick = () => {
    const u = getChat()?.usage;
    if (!u) return showToast('Token usage appears after first response');
    showToast(`In: ${u.promptTokenCount || 0} | Out: ${u.candidatesTokenCount || 0} | Think: ${u.thoughtsTokenCount || 0} | Total: ${u.totalTokenCount || 0}`);
  };

  $('menuBtn').onclick = openSidebar;
  $('closeSidebarBtn').onclick = closeSidebar;
  $('sidebarOverlay').onclick = closeSidebar;
  $('newChatBtn').onclick = createNewChat;
  $('topNewChatBtn').onclick = createNewChat;
  $('exportChatBtn').onclick = () => window.print();
  $('openSettingsBtn').onclick = () => { closeSidebar(); openSettings(); };
  $('currentModelBadge').onclick = openSettings;
  $('closeSettingsBtn').onclick = () => $('settingsModal').classList.add('hidden');
  $('toggleKeyBtn').onclick = () => {
    const inp = $('apiKeyInput');
    inp.type = inp.type === 'password' ? 'text' : 'password';
  };
  $('modelSelect').onchange = () => $('customModelWrap').classList.toggle('hidden', $('modelSelect').value !== 'custom');
  $('temperatureInput').oninput = () => { $('tempValue').textContent = $('temperatureInput').value; };

  $('saveSettingsBtn').onclick = () => {
    settings = {
      apiKey: $('apiKeyInput').value.trim(),
      model: $('modelSelect').value,
      customModel: $('customModelInput').value.trim(),
      thinkingLevel: $('thinkingSelect').value,
      useSearch: $('searchToggle').checked,
      serperKey: $('serperKeyInput').value.trim(),
      temperature: Number($('temperatureInput').value),
      memory: $('memoryInput').value,
      systemPrompt: $('systemPromptInput').value
    };
    saveSettings();
    $('currentModelBadge').textContent = getActiveModel();
    $('settingsModal').classList.add('hidden');
    showToast('Settings saved');
  };

  $('clearAllDataBtn').onclick = () => {
    if (!confirm('Delete all chats?')) return;
    chats = []; currentChatId = null; sessionMediaMap.clear(); lastUploadedXlsx = null;
    saveChats(); renderChatList(); renderMessages(); updateTokenBadge();
    $('settingsModal').classList.add('hidden');
  };

  $('attachBtn').onclick = () => $('fileInput').click();
  $('fileInput').onchange = (e) => { if (e.target.files?.length) handleFiles(e.target.files); e.target.value = ''; };
  $('sendBtn').onclick = sendMessage;
  $('stopBtn').onclick = () => { streamAborted = true; activeXhr?.abort(); };

  $('promptInput').addEventListener('input', function () {
    this.style.height = 'auto';
    this.style.height = Math.min(this.scrollHeight, 140) + 'px';
  });

  document.addEventListener('click', (e) => {
    const chip = e.target.closest('.chip');
    if (chip) { $('promptInput').value = chip.dataset.prompt; $('promptInput').focus(); }
  });
}

document.addEventListener('DOMContentLoaded', init);

function applyAutoDir(root) {
  if (!root) return;
  root.querySelectorAll('p, li, h1, h2, h3, h4, ul, ol, table').forEach((el) => {
    const hasFa = /[\u0600-\u06FF]/.test(el.textContent || '');
    el.setAttribute('dir', hasFa ? 'rtl' : 'ltr');
  });
}

renderMarkdown = function (md) {
  if (!md) return '';
  if (!window.marked || !window.DOMPurify) {
    return `<pre style="white-space:pre-wrap">${escapeHtml(md)}</pre>`;
  }
  const codeSlots = [];
  let safe = md.replace(/```[\s\S]*?```|`[^`\n]+`/g, (m) => {
    codeSlots.push(m);
    return `@@CODE_${codeSlots.length - 1}@@`;
  });

  const mathSlots = [];
  safe = safe.replace(/\$\$([\s\S]+?)\$\$|\\\[([\s\S]+?)\\\]|\\\(([\s\S]+?)\\\)|(?<!\\)\$([^$\n]+?)\$/g, (m, d1, d2, d3, d4) => {
    const display = !!(d1 || d2);
    const expr = (d1 || d2 || d3 || d4 || '').trim();
    if (!expr) return m;
    mathSlots.push({ expr, display });
    return `@@MATH_${mathSlots.length - 1}@@`;
  });

  safe = safe.replace(/@@CODE_(\d+)@@/g, (_, i) => codeSlots[Number(i)]);
  window.marked.setOptions({ gfm: true, breaks: true });
  let html = window.DOMPurify.sanitize(window.marked.parse(safe), { ADD_ATTR: ['target', 'rel'] });

  html = html.replace(/@@MATH_(\d+)@@/g, (_, i) => {
    const item = mathSlots[Number(i)];
    if (!item) return '';
    if (window.katex) {
      try {
        const rendered = window.katex.renderToString(item.expr, { displayMode: item.display, throwOnError: false });
        return item.display
          ? `<div class="math-block" dir="ltr">${rendered}</div>`
          : `<span class="math-inline" dir="ltr">${rendered}</span>`;
      } catch {}
    }
    return `<code dir="ltr">${escapeHtml(item.expr)}</code>`;
  });
  return html;
};

const _origEnhance = enhanceRichElements;
enhanceRichElements = function (bubble) {
  _origEnhance(bubble);
  applyAutoDir(bubble.querySelector('.msg-content'));
};

const _origCreateMessageEl = createMessageEl;
createMessageEl = function (m, isStreaming = false) {
  const el = _origCreateMessageEl(m, isStreaming);
  applyAutoDir(el.querySelector('.msg-content'));
  return el;
};

function unhideCols(ws, fromCol, toCol) {
  const s = typeof fromCol === 'string' ? colToNum(fromCol) : fromCol;
  const e = typeof toCol === 'string' ? colToNum(toCol) : toCol;
  for (let c = s; c <= e; c++) {
    ws.getColumn(c).hidden = false;
  }
}

copyColumnsBlock = function (ws, fromCol, toCol, fromRow, toRow, destStartCol) {
  const sCol = typeof fromCol === 'string' ? colToNum(fromCol) : fromCol;
  const eCol = typeof toCol === 'string' ? colToNum(toCol) : toCol;
  const dCol = typeof destStartCol === 'string' ? colToNum(destStartCol) : destStartCol;
  const offset = dCol - sCol;

  for (let c = sCol; c <= eCol; c++) {
    const dstCol = ws.getColumn(c + offset);
    dstCol.hidden = false;
    dstCol.width = ws.getColumn(c).width || 14;
  }
  for (let r = fromRow; r <= toRow; r++) {
    const srcRow = ws.getRow(r);
    srcRow.hidden = false;
    if (srcRow.height) srcRow.height = srcRow.height;
    for (let c = sCol; c <= eCol; c++) {
      const sc = srcRow.getCell(c);
      const dc = srcRow.getCell(c + offset);
      if (sc.style) dc.style = JSON.parse(JSON.stringify(sc.style));
      if (sc.value && typeof sc.value === 'object' && sc.value.formula) {
        dc.value = { formula: shiftFormulaCols(sc.value.formula, offset) };
      } else {
        dc.value = sc.value;
      }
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
};

runExcelJSBlock = async function (codeText, bar, btn) {
  if (!window.ExcelJS) return showToast('ExcelJS not loaded yet');
  const oldErr = bar.querySelector('.excel-err-btn');
  if (oldErr) oldErr.remove();
  btn.disabled = true;
  btn.textContent = '⏳ Building Excel...';
  try {
    const workbook = new window.ExcelJS.Workbook();
    if (lastUploadedXlsx?.buffer) await workbook.xlsx.load(lastUploadedXlsx.buffer.slice(0));
    const AsyncFn = Object.getPrototypeOf(async function () {}).constructor;
    const fn = new AsyncFn('workbook', 'ExcelJS', 'ws', 'copyColumnsBlock', 'unhideCols', codeText);
    const customName = await fn(workbook, window.ExcelJS, workbook.worksheets[0], copyColumnsBlock, unhideCols);
    workbook.worksheets.forEach((s) => {
      if (s.pageSetup?.fitToPage && s.properties) s.properties.outlineProperties = undefined;
    });
    const outBuffer = await workbook.xlsx.writeBuffer();
    const baseName = lastUploadedXlsx?.name ? lastUploadedXlsx.name.replace(/\.xlsx$/i, '-edited.xlsx') : `gemini-excel-${Date.now()}.xlsx`;
    const fileName = (typeof customName === 'string' && customName.trim()) ? (customName.endsWith('.xlsx') ? customName.trim() : customName.trim() + '.xlsx') : baseName;
    downloadBlob(new Blob([outBuffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }), fileName);
    showToast(`Downloaded ${fileName}`);
  } catch (err) {
    showToast('Excel error: ' + err.message);
    const fixBtn = document.createElement('button');
    fixBtn.className = 'excel-err-btn';
    fixBtn.textContent = '🔧 Auto-fix error';
    fixBtn.onclick = () => {
      $('promptInput').value = `The previous exceljs script threw:\n${err.message}\nCheck full sheet layout and fix it inside \`\`\`exceljs.`;
      sendMessage();
    };
    bar.appendChild(fixBtn);
  } finally {
    btn.disabled = false;
    btn.textContent = '⚡ Run & Download Excel (.xlsx)';
  }
};

inspectXlsxStructure = async function (buf, fileName) {
  let text = `[Attached .xlsx COMPLETE inspection for ExcelJS: ${fileName}]\n`;
  if (window.ExcelJS) {
    try {
      const wb = new window.ExcelJS.Workbook();
      await wb.xlsx.load(buf.slice(0));
      text += `TotalSheets: ${wb.worksheets.length}\n`;
      for (let idx = 0; idx < wb.worksheets.length; idx++) {
        const ws = wb.worksheets[idx];
        setProgress(25 + ((idx + 1) / wb.worksheets.length) * 70, `Deep-scanning ${ws.name}...`);
        const v0 = ws.views?.[0] || {};
        const ps = ws.pageSetup || {};
        const mg = ps.margins || {};
        text += `\n=== Sheet ${idx + 1}: "${ws.name}" (rows:${ws.rowCount}, cols:${ws.columnCount}, RTL:${!!v0.rightToLeft}, gridLines:${v0.showGridLines !== false}, viewState:${v0.state || 'normal'}, frozen:${v0.xSplit || 0}x${v0.ySplit || 0}) ===\n`;
        text += `PageSetup: paper=${ps.paperSize || 'auto'}, orient=${ps.orientation || 'auto'}, fitToPage=${!!ps.fitToPage}, fitW=${ps.fitToWidth ?? '-'}, fitH=${ps.fitToHeight ?? '-'}, scale=${ps.scale ?? '-'}, printArea=${ps.printArea || 'none'}, margins(L/R/T/B)=${mg.left ?? '-'}/${mg.right ?? '-'}/${mg.top ?? '-'}/${mg.bottom ?? '-'}\n`;

        const hiddenCols = [], colWidths = [];
        for (let c = 1; c <= 60; c++) {
          const col = ws.getColumn(c);
          if (col.hidden) hiddenCols.push(col.letter);
          if (c <= Math.max(ws.columnCount || 16, 26)) colWidths.push(`${col.letter}:${Math.round(col.width || 9)}${col.hidden ? '(H)' : ''}`);
        }
        if (hiddenCols.length) text += `HIDDEN_COLUMNS (1..60): ${hiddenCols.join(', ')}\n`;
        text += `ColWidths: ${colWidths.join(', ')}\n`;

        const hiddenRows = [];
        for (let r = 1; r <= Math.min(ws.rowCount, 180); r++) {
          if (ws.getRow(r).hidden) hiddenRows.push(r);
        }
        if (hiddenRows.length) text += `HIDDEN_ROWS: ${hiddenRows.join(', ')}\n`;

        const merges = ws.model?.merges || [];
        if (merges.length) text += `Merges: ${merges.slice(0, 120).join(', ')}\n`;

        const fonts = new Set(), numFmts = new Set();
        for (let r = 1; r <= Math.min(ws.rowCount, 120); r++) {
          const row = ws.getRow(r);
          const cells = [];
          for (let c = 1; c <= Math.min(ws.columnCount || 24, 34); c++) {
            const cell = row.getCell(c);
            if (cell.master && cell.master.address !== cell.address) continue;
            const v = cell.value;
            if (cell.font?.name) fonts.add(`${cell.font.name} ${cell.font.size || ''}pt${cell.font.bold ? ' bold' : ''}`);
            if (cell.numFmt && cell.numFmt !== 'General') numFmts.add(cell.numFmt);
            if (v !== null && v !== undefined && v !== '') {
              let valStr = '';
              if (typeof v === 'object' && v.formula) valStr = `=${v.formula} (res:${v.result ?? ''})`;
              else if (typeof v === 'object' && v.richText) valStr = v.richText.map((t) => t.text).join('');
              else valStr = String(v);
              const meta = [];
              if (cell.fill?.fgColor?.argb) meta.push(`bg:${cell.fill.fgColor.argb}`);
              if (cell.font?.bold) meta.push('B');
              if (cell.alignment?.wrapText) meta.push('wrap');
              if (cell.border?.top || cell.border?.left) meta.push('brd');
              cells.push(`${cell.address}:${valStr}${meta.length ? `[${meta.join(',')}]` : ''}`);
            }
          }
          if (cells.length) text += `R${r}${row.height ? `(h:${Math.round(row.height)})` : ''}: ${cells.join(' | ')}\n`;
        }
        if (fonts.size) text += `FontsUsed: ${[...fonts].slice(0, 10).join(' | ')}\n`;
        if (numFmts.size) text += `NumberFormats: ${[...numFmts].slice(0, 10).join(' | ')}\n`;
      }
      return { text: text.slice(0, 145000), sheetCount: wb.worksheets.length };
    } catch {}
  }
  const wb2 = window.XLSX.read(buf, { type: 'array' });
  wb2.SheetNames.forEach((name) => { text += `\n--- Sheet: ${name} ---\n${window.XLSX.utils.sheet_to_csv(wb2.Sheets[name]).slice(0, 120000)}\n`; });
  return { text, sheetCount: wb2.SheetNames.length };
};

buildCapabilityInstruction = function () {
  const parts = [];
  parts.push(`Reasoning & Execution Standard (Adaptive Top-Down):
- Match effort to complexity: for simple or casual prompts, answer directly and concisely without overthinking.
- For technical, analytical, file-editing, coding, or multi-constraint tasks, ALWAYS reason from the Whole down to the Details before writing the solution:
  1. Holistic Scan: Inspect the entire structure, global constraints, hidden settings, units, RTL/LTR direction, dependencies, and boundary conditions first—never assume defaults.
  2. Integrated Design: Plan how edits affect the whole layout, logic, or architecture so nothing conflicts, clips, or gets hidden.
  3. Final Verification: Trace the complete result against every explicit and implicit requirement before outputting.

ExcelJS Browser Capabilities:
- Output complete JavaScript inside a \`\`\`exceljs code block for .xlsx edits or creation.
- Predefined variables: workbook, ExcelJS, ws (first sheet), copyColumnsBlock(ws, fromCol, toCol, fromRow, toRow, destStartCol), and unhideCols(ws, fromCol, toCol).
- CRITICAL Excel checklist:
  1. Inspect HIDDEN_COLUMNS, HIDDEN_ROWS, PageSetup.printArea, ColWidths, Merges, FontsUsed, and RTL first!
  2. If adding/copying into columns marked hidden (e.g. col P+), ALWAYS unhide them with unhideCols(...) or copyColumnsBlock(...), and set readable widths.
  3. If PageSetup.printArea is set and you expand columns/rows, update or clear ws.pageSetup.printArea so nothing is cropped when printing A4.
  4. Match FontsUsed, NumberFormats, borders, and alignment from the original sheet. For single-page A4: ws.pageSetup = { ...ws.pageSetup, paperSize: 9, fitToPage: true, fitToWidth: 1, fitToHeight: 1 }. No import/require/fs/writeFile.`);
  if (settings.memory?.trim()) parts.push(`Global User Memory (always remember across chats):\n${settings.memory.trim()}`);
  if (settings.systemPrompt?.trim()) parts.push(settings.systemPrompt.trim());
  return parts.join('\n\n');
};

let isSending = false;

async function fetchWithTimeout(url, opts = {}, ms = 5000) {
  const ctrl = new AbortController();
  const id = setTimeout(() => ctrl.abort(), ms);
  try { return await fetch(url, { ...opts, signal: ctrl.signal }); }
  finally { clearTimeout(id); }
}

runFreeWebSearch = async function (query) {
  if (settings.serperKey?.trim()) {
    try {
      const res = await fetchWithTimeout('https://google.serper.dev/search', {
        method: 'POST',
        headers: { 'X-API-KEY': settings.serperKey.trim(), 'Content-Type': 'application/json' },
        body: JSON.stringify({ q: query, num: 5 })
      }, 5000);
      if (res.ok) {
        const d = await res.json();
        const items = (d.organic || []).slice(0, 5).map((r) => ({ title: r.title, uri: r.link, snippet: r.snippet }));
        if (items.length) return items;
      }
    } catch {}
  }
  try {
    const res = await fetchWithTimeout('https://api.tavily.com/search', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json', 'X-Tavily-Access-Mode': 'keyless' },
      body: JSON.stringify({ query, max_results: 5, search_depth: 'basic' })
    }, 5000);
    if (res.ok) {
      const d = await res.json();
      const items = (d.results || []).slice(0, 5).map((r) => ({ title: r.title, uri: r.url, snippet: r.content }));
      if (items.length) return items;
    }
  } catch {}
  try {
    const res = await fetchWithTimeout(`https://s.jina.ai/${encodeURIComponent(query)}`, { headers: { Accept: 'application/json' } }, 5000);
    if (res.ok) {
      const d = await res.json();
      const items = (d.data || []).slice(0, 5).map((r) => ({ title: r.title, uri: r.url, snippet: (r.description || r.content || '').slice(0, 600) }));
      if (items.length) return items;
    }
  } catch {}
  return [];
};

sendMessage = function () {
  if (isSending || activeXhr) return;
  const text = $('promptInput').value.trim();
  if (!text && !pendingAttachments.length) return;
  if (!settings.apiKey.trim()) {
    showToast('Please enter your Gemini API Key in Settings');
    openSettings();
    return;
  }
  if (!getChat()) createNewChat();
  const chat = getChat();

  isSending = true;
  streamAborted = false;
  $('sendBtn').classList.add('hidden');
  $('stopBtn').classList.remove('hidden');

  const userMsgId = 'u_' + Date.now();
  const savedTextParts = [];
  const inlineParts = [];
  const attachmentsMeta = pendingAttachments.map((a) => a.label);

  pendingAttachments.forEach((a) => {
    if (a.kind === 'text') savedTextParts.push({ text: a.text });
    else if (a.kind === 'inline') inlineParts.push({ inlineData: { mimeType: a.mimeType, data: a.data } });
  });
  if (inlineParts.length) sessionMediaMap.set(userMsgId, inlineParts);

  const userMsg = { id: userMsgId, role: 'user', text: text || 'Analyze the attached file.', attachmentsMeta, savedTextParts };
  if (chat.messages.length === 0 && text) chat.title = text.slice(0, 36);
  chat.messages.push(userMsg);

  $('promptInput').value = '';
  $('promptInput').style.height = 'auto';
  pendingAttachments = [];
  renderPendingAttachments();

  const modelMsg = { id: 'm_' + (Date.now() + 1), role: 'model', text: '', thought: '', thinkSeconds: '0.0', sources: [] };
  chat.messages.push(modelMsg);
  userScrolledUp = false;
  $('scrollBottomBtn').classList.add('hidden');
  renderChatList();

  const box = $('messagesContainer');
  const welcome = $('welcomeScreen');
  if (welcome) welcome.remove();
  box.appendChild(createMessageEl(userMsg));
  const streamEl = createMessageEl(modelMsg, true);
  box.appendChild(streamEl);
  box.scrollTop = box.scrollHeight;

  const contentEl = streamEl.querySelector('.msg-content');
  const thinkBox = streamEl.querySelector('.think-box');
  const thinkTimerEl = streamEl.querySelector('.think-timer');
  const thinkLabelEl = streamEl.querySelector('.think-label');
  const thinkBodyEl = streamEl.querySelector('.think-body');
  if (thinkBox) thinkBox.addEventListener('toggle', () => { thinkBox.dataset.userToggled = '1'; });

  const startTime = performance.now();
  const timerInt = setInterval(() => {
    const sec = ((performance.now() - startTime) / 1000).toFixed(1);
    modelMsg.thinkSeconds = sec;
    if (thinkTimerEl) thinkTimerEl.textContent = sec + 's';
  }, 100);

  const runFlow = async () => {
    if (settings.useSearch && text && !streamAborted) {
      if (thinkLabelEl) thinkLabelEl.textContent = 'Searching the web...';
      const searchSources = await runFreeWebSearch(text);
      modelMsg.sources = searchSources;
      if (searchSources.length) {
        const searchBlock = searchSources.map((s, i) => `[${i + 1}] ${s.title}\nURL: ${s.uri}\n${s.snippet}`).join('\n\n');
        userMsg.savedTextParts.push({ text: `[Live web search results — cite relevant URLs]\n${searchBlock}` });
      }
    }

    if (streamAborted) { finishFlow({ aborted: true }); return; }

    const contents = [];
    for (const m of chat.messages.slice(0, -1)) {
      const parts = [];
      if (m.savedTextParts?.length) parts.push(...m.savedTextParts);
      const media = sessionMediaMap.get(m.id);
      if (media?.length) parts.push(...media);
      else if (m.attachmentsMeta?.length && m.role === 'user' && !m.savedTextParts?.length) {
        parts.push({ text: `[Previous attachment: ${m.attachmentsMeta.join(', ')}]` });
      }
      if (m.text) parts.push({ text: m.text });
      if (parts.length) contents.push({ role: m.role, parts });
    }

    const model = getActiveModel();
    const buildBody = (withThinking) => {
      const b = {
        contents,
        systemInstruction: { parts: [{ text: buildCapabilityInstruction() }] },
        generationConfig: { temperature: Number(settings.temperature) }
      };
      if (withThinking) {
        const tc = { includeThoughts: true };
        if (settings.thinkingLevel) tc.thinkingLevel = settings.thinkingLevel;
        b.generationConfig.thinkingConfig = tc;
      }
      return b;
    };

    const url = `https://generativelanguage.googleapis.com/v1beta/models/${encodeURIComponent(model)}:streamGenerateContent?alt=sse`;

    const attemptRequest = (withThinking) => new Promise((resolve) => {
      if (thinkLabelEl) thinkLabelEl.textContent = `Connecting to ${model}...`;
      const xhr = new XMLHttpRequest();
      activeXhr = xhr;
      xhr.timeout = 90000;
      xhr.open('POST', url);
      xhr.setRequestHeader('Content-Type', 'application/json');
      xhr.setRequestHeader('x-goog-api-key', settings.apiKey.trim());

      xhr.upload.onprogress = (e) => {
        if (e.lengthComputable && e.total > 4096) {
          const pct = Math.round((e.loaded / e.total) * 100);
          setProgress(pct, `Sending: ${(e.loaded / 1024).toFixed(0)} / ${(e.total / 1024).toFixed(0)} KB`);
          if (thinkLabelEl) thinkLabelEl.textContent = `Uploading payload (${pct}%)...`;
        }
      };
      xhr.upload.onload = () => {
        if (!$('progressWrap').classList.contains('hidden')) {
          setProgress(100, 'Sent. Waiting for model...');
          setTimeout(hideProgress, 500);
        }
        if (thinkLabelEl && !modelMsg.thought && !modelMsg.text) {
          thinkLabelEl.textContent = `Waiting for ${model}...`;
        }
      };

      let seen = 0, sseBuf = '';
      const processLine = (line) => {
        if (!line.startsWith('data:')) return;
        const jsonStr = line.slice(5).trim();
        if (!jsonStr || jsonStr === '[DONE]') return;
        try {
          const data = JSON.parse(jsonStr);
          if (data.usageMetadata) { chat.usage = data.usageMetadata; updateTokenBadge(); }
          const parts = data.candidates?.[0]?.content?.parts || [];
          for (const p of parts) {
            if (p.thought && p.text) {
              modelMsg.thought += p.text;
              if (thinkBox && !thinkBox.dataset.userToggled) thinkBox.open = true;
              if (thinkLabelEl) thinkLabelEl.textContent = extractThoughtStage(modelMsg.thought);
              if (thinkBodyEl) {
                thinkBodyEl.innerHTML = renderMarkdown(modelMsg.thought);
                thinkBodyEl.scrollTop = thinkBodyEl.scrollHeight;
              }
            } else if (p.text) {
              modelMsg.text += p.text;
              if (thinkLabelEl) thinkLabelEl.textContent = modelMsg.thought ? `Thought · Writing response...` : 'Writing response...';
              contentEl.innerHTML = renderMarkdown(modelMsg.text);
            }
          }
          if (!userScrolledUp) box.scrollTop = box.scrollHeight;
        } catch {}
      };

      xhr.onprogress = () => {
        if (xhr.status >= 200 && xhr.status < 300) {
          const chunk = xhr.responseText.slice(seen);
          seen = xhr.responseText.length;
          sseBuf += chunk;
          const lines = sseBuf.split(/\r?\n/);
          sseBuf = lines.pop() || '';
          lines.forEach(processLine);
        }
      };
      xhr.onload = () => {
        if (xhr.status >= 200 && xhr.status < 300) {
          sseBuf += xhr.responseText.slice(seen);
          sseBuf.split(/\r?\n/).forEach(processLine);
          resolve({ ok: true });
        } else {
          let msg = xhr.responseText;
          try { msg = JSON.parse(xhr.responseText)?.error?.message || msg; } catch {}
          resolve({ ok: false, status: xhr.status, msg });
        }
      };
      xhr.onerror = () => resolve({ ok: false, status: 0, msg: 'Network error (check VPN)' });
      xhr.ontimeout = () => resolve({ ok: false, status: 408, msg: 'Request timed out (90s) — check VPN' });
      xhr.onabort = () => resolve({ ok: false, aborted: true });
      xhr.send(JSON.stringify(buildBody(withThinking)));
    });

    let result = await attemptRequest(true);
    if (!result.ok && result.status === 400 && /thinking/i.test(result.msg || '') && !streamAborted) {
      result = await attemptRequest(false);
    }
    for (let retry = 1; retry <= 2 && !result.ok && result.status === 503 && !streamAborted && !result.aborted; retry++) {
      if (thinkLabelEl) thinkLabelEl.textContent = `503 busy — retrying (${retry}/2)...`;
      await new Promise((r) => setTimeout(r, 2500));
      if (streamAborted) break;
      modelMsg.text = ''; modelMsg.thought = '';
      result = await attemptRequest(true);
    }
    finishFlow(result);
  };

  function finishFlow(result) {
    clearInterval(timerInt);
    activeXhr = null;
    isSending = false;
    hideProgress();
    $('stopBtn').classList.add('hidden');
    $('sendBtn').classList.remove('hidden');

    if (result.aborted || streamAborted) modelMsg.text += '\n\n*(Stopped)*';
    else if (!result.ok) modelMsg.text = `❌ Error ${result.status}: ${result.msg}`;
    else if (!modelMsg.text && !modelMsg.thought) modelMsg.text = 'No response received.';

    saveChats();
    const prevTop = box.scrollTop;
    const finalEl = createMessageEl(modelMsg, false);
    streamEl.replaceWith(finalEl);
    if (userScrolledUp) box.scrollTop = prevTop;
    else box.scrollTop = box.scrollHeight;
    updateTokenBadge();
  }

  runFlow();
};

$('sendBtn').onclick = sendMessage;
$('stopBtn').onclick = () => { streamAborted = true; activeXhr?.abort(); };

const IDB_NAME = 'gemini_amoled_media';
function openMediaDB() {
  return new Promise((resolve, reject) => {
    const req = indexedDB.open(IDB_NAME, 1);
    req.onupgradeneeded = () => { if (!req.result.objectStoreNames.contains('media')) req.result.createObjectStore('media'); };
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => reject(req.error);
  });
}
async function saveMediaToDB(key, parts) {
  try {
    const db = await openMediaDB();
    await new Promise((res, rej) => {
      const tx = db.transaction('media', 'readwrite');
      tx.objectStore('media').put(parts, key);
      tx.oncomplete = res; tx.onerror = rej;
    });
  } catch {}
}
async function loadMediaFromDB(key) {
  try {
    const db = await openMediaDB();
    return await new Promise((res) => {
      const req = db.transaction('media', 'readonly').objectStore('media').get(key);
      req.onsuccess = () => res(req.result || null);
      req.onerror = () => res(null);
    });
  } catch { return null; }
}

function compressImageFile(file) {
  return new Promise((resolve) => {
    const img = new Image();
    const url = URL.createObjectURL(file);
    img.onload = () => {
      URL.revokeObjectURL(url);
      const maxDim = 1600;
      let w = img.naturalWidth || img.width, h = img.naturalHeight || img.height;
      if (w > maxDim || h > maxDim) {
        const scale = maxDim / Math.max(w, h);
        w = Math.round(w * scale);
        h = Math.round(h * scale);
      }
      const canvas = document.createElement('canvas');
      canvas.width = w; canvas.height = h;
      canvas.getContext('2d').drawImage(img, 0, 0, w, h);
      const outUrl = canvas.toDataURL('image/jpeg', 0.85);
      resolve({ mimeType: 'image/jpeg', data: outUrl.split(',')[1] });
    };
    img.onerror = async () => {
      URL.revokeObjectURL(url);
      const dataUrl = await readFileWithProgress(file, 'dataURL');
      resolve({ mimeType: file.type || 'image/jpeg', data: String(dataUrl).split(',')[1] });
    };
    img.src = url;
  });
}

handleFiles = async function (files) {
  for (const file of files) {
    setProgress(5, `Preparing ${file.name}...`);
    const ext = file.name.split('.').pop().toLowerCase();
    try {
      if (ext === 'xlsx') {
        const buf = await readFileWithProgress(file, 'arrayBuffer');
        lastUploadedXlsx = { name: file.name, buffer: buf.slice(0) };
        const info = await inspectXlsxStructure(buf, file.name);
        setProgress(100, `Ready: ${file.name}`);
        pendingAttachments.push({ kind: 'text', label: `📊 ${file.name} (${info.sheetCount} sheets)`, text: info.text });
      } else if (['xls', 'ods', 'csv'].includes(ext)) {
        if (!window.XLSX) { showToast('SheetJS not ready'); continue; }
        const buf = await readFileWithProgress(file, 'arrayBuffer');
        const wb = window.XLSX.read(buf, { type: 'array' });
        let text = `[Spreadsheet: ${file.name}]\n`;
        wb.SheetNames.forEach((name) => { text += `\n--- Sheet: ${name} ---\n${window.XLSX.utils.sheet_to_csv(wb.Sheets[name]).slice(0, 120000)}\n`; });
        pendingAttachments.push({ kind: 'text', label: `📊 ${file.name} (${wb.SheetNames.length} sheets)`, text });
      } else if (file.type.startsWith('image/')) {
        setProgress(40, `Compressing ${file.name}...`);
        const imgData = await compressImageFile(file);
        setProgress(100, `Ready: ${file.name}`);
        pendingAttachments.push({ kind: 'inline', label: `🖼 ${file.name}`, mimeType: imgData.mimeType, data: imgData.data });
      } else if (ext === 'pdf') {
        if (file.size > 18 * 1024 * 1024) { showToast(`${file.name} exceeds 18MB`); continue; }
        const dataUrl = await readFileWithProgress(file, 'dataURL');
        pendingAttachments.push({ kind: 'inline', label: `📕 ${file.name}`, mimeType: 'application/pdf', data: String(dataUrl).split(',')[1] });
      } else {
        const txt = await readFileWithProgress(file, 'text');
        pendingAttachments.push({ kind: 'text', label: `📄 ${file.name}`, text: `[File: ${file.name}]\n\`\`\`\n${txt.slice(0, 120000)}\n\`\`\`` });
      }
    } catch { showToast(`Failed to read ${file.name}`); }
  }
  setTimeout(hideProgress, 400);
  renderPendingAttachments();
};

saveChats = function () {
  const clean = chats.slice(0, 40).map((c) => ({
    ...c,
    usage: c.usage || null,
    messages: c.messages.map((m) => ({
      id: m.id, role: m.role, text: m.text, thought: m.thought || '',
      thinkSeconds: m.thinkSeconds || '', sources: m.sources || [],
      attachmentsMeta: m.attachmentsMeta || [], savedTextParts: m.savedTextParts || [],
      hasMedia: !!m.hasMedia, failed: !!m.failed
    }))
  }));
  try { localStorage.setItem(STORAGE_CHATS, JSON.stringify(clean)); } catch { showToast('Browser storage full'); }
};

createMessageEl = function (m, isStreaming = false) {
  const wrap = document.createElement('div');
  wrap.className = `msg ${m.role}`;
  wrap.dataset.id = m.id;

  const bubble = document.createElement('div');
  bubble.className = 'bubble';
  bubble.setAttribute('dir', 'auto');

  if (m.attachmentsMeta?.length) {
    const attDiv = document.createElement('div');
    attDiv.className = 'msg-att-list';
    m.attachmentsMeta.forEach((a) => {
      const b = document.createElement('span');
      b.className = 'att-badge';
      b.textContent = a;
      attDiv.appendChild(b);
    });
    bubble.appendChild(attDiv);
  }

  if (m.role === 'model' && (m.thought || isStreaming)) {
    const det = document.createElement('details');
    det.className = 'think-box';
    if ((isStreaming && m.thought) || (m.failed && m.thought)) det.open = true;
    const sum = document.createElement('summary');
    const stage = isStreaming ? extractThoughtStage(m.thought) : `Thought for ${m.thinkSeconds || '0.0'}s`;
    sum.innerHTML = `<span class="think-left"><span class="think-chev">▾</span>${isStreaming ? '<span class="pulse-dot"></span>' : '✦'}<span class="think-label">${escapeHtml(stage)}</span></span><span class="think-timer">${m.thinkSeconds ? m.thinkSeconds + 's' : '0.0s'}</span>`;
    const tBody = document.createElement('div');
    tBody.className = 'think-body';
    tBody.innerHTML = renderMarkdown(m.thought || 'Waiting for model...');
    det.append(sum, tBody);
    bubble.appendChild(det);
  }

  const contentDiv = document.createElement('div');
  contentDiv.className = 'msg-content';
  contentDiv.innerHTML = m.role === 'user'
    ? `<p style="white-space:pre-wrap;margin:0">${escapeHtml(m.text)}</p>`
    : renderMarkdown(m.text || (isStreaming ? '...' : ''));
  bubble.appendChild(contentDiv);

  if (m.sources?.length) {
    const srcDiv = document.createElement('div');
    srcDiv.className = 'sources-box';
    m.sources.forEach((s) => {
      const a = document.createElement('a');
      a.className = 'source-link';
      a.href = s.uri; a.target = '_blank'; a.rel = 'noopener noreferrer';
      a.textContent = '🔗 ' + (s.title || 'Source');
      srcDiv.appendChild(a);
    });
    bubble.appendChild(srcDiv);
  }

  if (m.role === 'model' && !isStreaming) {
    enhanceRichElements(bubble);
    applyAutoDir(contentDiv);
  }
  wrap.appendChild(bubble);

  if (m.role === 'model' && !isStreaming) {
    const hasCode = bubble.querySelectorAll('.code-block').length > 0;
    const act = document.createElement('div');
    act.className = 'msg-actions';
    act.innerHTML = `
      ${m.failed ? '<button class="mini-btn retry-btn" data-act="retry">🔄 Retry</button>' : ''}
      ${m.text ? '<button class="mini-btn" data-act="copy">📋 Copy</button>' : ''}
      ${hasCode ? '<button class="mini-btn" data-act="zip">📦 ZIP</button>' : ''}
      ${m.text ? '<button class="mini-btn" data-act="xlsx">📊 Excel</button><button class="mini-btn" data-act="md">📄 MD</button><button class="mini-btn" data-act="pdf">🖨 PDF</button>' : ''}
    `;
    act.onclick = (e) => {
      const btn = e.target.closest('button');
      if (!btn) return;
      const a = btn.dataset.act;
      if (a === 'retry') retryLastMessage(m.id);
      if (a === 'copy') { navigator.clipboard.writeText(m.text); showToast('Copied'); }
      if (a === 'zip') exportCodeAsZip(bubble);
      if (a === 'xlsx') exportMessageToExcel(m, bubble);
      if (a === 'md') downloadBlob(new Blob([m.text], { type: 'text/markdown;charset=utf-8' }), `gemini-${m.id}.md`);
      if (a === 'pdf') window.print();
    };
    wrap.appendChild(act);
  }
  return wrap;
};

function retryLastMessage(failedMsgId) {
  const chat = getChat();
  if (!chat || isSending) return;
  const idx = chat.messages.findIndex((x) => x.id === failedMsgId);
  if (idx > 0 && chat.messages[idx - 1].role === 'user') {
    const prevUser = chat.messages[idx - 1];
    chat.messages.splice(idx - 1, 2);
    saveChats();
    executeSend(prevUser);
  }
}

async function executeSend(prebuiltUserMsg) {
  if (isSending || activeXhr) return;
  const text = prebuiltUserMsg ? prebuiltUserMsg.text : $('promptInput').value.trim();
  if (!prebuiltUserMsg && !text && !pendingAttachments.length) return;
  if (!settings.apiKey.trim()) { showToast('Enter Gemini API Key in Settings'); openSettings(); return; }
  if (!getChat()) createNewChat();
  const chat = getChat();

  isSending = true;
  streamAborted = false;
  $('sendBtn').classList.add('hidden');
  $('stopBtn').classList.remove('hidden');

  let userMsg = prebuiltUserMsg;
  if (!userMsg) {
    const userMsgId = 'u_' + Date.now();
    const savedTextParts = [];
    const inlineParts = [];
    const attachmentsMeta = pendingAttachments.map((a) => a.label);
    pendingAttachments.forEach((a) => {
      if (a.kind === 'text') savedTextParts.push({ text: a.text });
      else if (a.kind === 'inline') inlineParts.push({ inlineData: { mimeType: a.mimeType, data: a.data } });
    });
    if (inlineParts.length) {
      sessionMediaMap.set(userMsgId, inlineParts);
      saveMediaToDB(userMsgId, inlineParts);
    }
    userMsg = { id: userMsgId, role: 'user', text: text || 'Analyze the attached file.', attachmentsMeta, savedTextParts, hasMedia: inlineParts.length > 0 };
    if (chat.messages.length === 0 && text) chat.title = text.slice(0, 36);
    $('promptInput').value = '';
    $('promptInput').style.height = 'auto';
    pendingAttachments = [];
    renderPendingAttachments();
  }
  chat.messages.push(userMsg);

  const modelMsg = { id: 'm_' + (Date.now() + 1), role: 'model', text: '', thought: '', thinkSeconds: '0.0', sources: [], failed: false };
  chat.messages.push(modelMsg);
  userScrolledUp = false;
  $('scrollBottomBtn').classList.add('hidden');
  renderChatList();
  renderMessages();

  const box = $('messagesContainer');
  const streamEl = box.querySelector(`[data-id="${modelMsg.id}"]`);
  streamEl.replaceWith(createMessageEl(modelMsg, true));
  const activeEl = box.querySelector(`[data-id="${modelMsg.id}"]`);
  box.scrollTop = box.scrollHeight;

  const contentEl = activeEl.querySelector('.msg-content');
  const thinkBox = activeEl.querySelector('.think-box');
  const thinkTimerEl = activeEl.querySelector('.think-timer');
  const thinkLabelEl = activeEl.querySelector('.think-label');
  const thinkBodyEl = activeEl.querySelector('.think-body');
  if (thinkBox) thinkBox.addEventListener('toggle', () => { thinkBox.dataset.userToggled = '1'; });

  const startTime = performance.now();
  const timerInt = setInterval(() => {
    const sec = ((performance.now() - startTime) / 1000).toFixed(1);
    modelMsg.thinkSeconds = sec;
    if (thinkTimerEl) thinkTimerEl.textContent = sec + 's';
  }, 100);

  if (settings.useSearch && text && !streamAborted && !prebuiltUserMsg) {
    if (thinkLabelEl) thinkLabelEl.textContent = 'Searching the web...';
    const searchSources = await runFreeWebSearch(text);
    modelMsg.sources = searchSources;
    if (searchSources.length) {
      const searchBlock = searchSources.map((s, i) => `[${i + 1}] ${s.title}\nURL: ${s.uri}\n${s.snippet}`).join('\n\n');
      userMsg.savedTextParts.push({ text: `[Live web search results — cite relevant URLs]\n${searchBlock}` });
    }
  }

  const contents = [];
  for (const m of chat.messages.slice(0, -1)) {
    if (m.role === 'model' && (m.failed || !m.text)) continue;
    const parts = [];
    if (m.savedTextParts?.length) parts.push(...m.savedTextParts);
    if (m.hasMedia) {
      let media = sessionMediaMap.get(m.id);
      if (!media) {
        media = await loadMediaFromDB(m.id);
        if (media) sessionMediaMap.set(m.id, media);
      }
      if (media?.length) parts.push(...media);
    }
    if (m.text) parts.push({ text: m.text });
    if (!parts.length) continue;
    if (contents.length && contents[contents.length - 1].role === m.role) {
      contents[contents.length - 1].parts.push(...parts);
    } else {
      contents.push({ role: m.role, parts });
    }
  }

  const model = getActiveModel();
  const buildBody = (withThinking) => {
    const b = {
      contents,
      systemInstruction: { parts: [{ text: buildCapabilityInstruction() }] },
      generationConfig: { temperature: Number(settings.temperature) }
    };
    if (withThinking) {
      const tc = { includeThoughts: true };
      if (settings.thinkingLevel) tc.thinkingLevel = settings.thinkingLevel;
      b.generationConfig.thinkingConfig = tc;
    }
    return b;
  };

  const url = `https://generativelanguage.googleapis.com/v1beta/models/${encodeURIComponent(model)}:streamGenerateContent?alt=sse`;
  let finishReason = '';

  const attemptRequest = (withThinking) => new Promise((resolve) => {
    finishReason = '';
    if (thinkLabelEl) thinkLabelEl.textContent = `Connecting to ${model}...`;
    const xhr = new XMLHttpRequest();
    activeXhr = xhr;
    xhr.timeout = 95000;
    xhr.open('POST', url);
    xhr.setRequestHeader('Content-Type', 'application/json');
    xhr.setRequestHeader('x-goog-api-key', settings.apiKey.trim());

    xhr.upload.onprogress = (e) => {
      if (e.lengthComputable && e.total > 4096) {
        const pct = Math.round((e.loaded / e.total) * 100);
        setProgress(pct, `Uploading: ${(e.loaded / 1024).toFixed(0)} / ${(e.total / 1024).toFixed(0)} KB`);
        if (thinkLabelEl) thinkLabelEl.textContent = `Uploading (${pct}%)...`;
      }
    };
    xhr.upload.onload = () => {
      if (!$('progressWrap').classList.contains('hidden')) {
        setProgress(100, 'Sent. Waiting for model...');
        setTimeout(hideProgress, 400);
      }
      if (thinkLabelEl && !modelMsg.thought && !modelMsg.text) thinkLabelEl.textContent = `Waiting for ${model}...`;
    };

    let seen = 0, sseBuf = '';
    const processLine = (line) => {
      if (!line.startsWith('data:')) return;
      const jsonStr = line.slice(5).trim();
      if (!jsonStr || jsonStr === '[DONE]') return;
      try {
        const data = JSON.parse(jsonStr);
        if (data.usageMetadata) { chat.usage = data.usageMetadata; updateTokenBadge(); }
        const cand = data.candidates?.[0];
        if (cand?.finishReason) finishReason = cand.finishReason;
        const parts = cand?.content?.parts || [];
        for (const p of parts) {
          if (p.thought && p.text) {
            modelMsg.thought += p.text;
            if (thinkBox && !thinkBox.dataset.userToggled) thinkBox.open = true;
            if (thinkLabelEl) thinkLabelEl.textContent = extractThoughtStage(modelMsg.thought);
            if (thinkBodyEl) {
              thinkBodyEl.innerHTML = renderMarkdown(modelMsg.thought);
              thinkBodyEl.scrollTop = thinkBodyEl.scrollHeight;
            }
          } else if (p.text) {
            modelMsg.text += p.text;
            if (thinkLabelEl) thinkLabelEl.textContent = 'Writing response...';
            contentEl.innerHTML = renderMarkdown(modelMsg.text);
          }
        }
        if (!userScrolledUp) box.scrollTop = box.scrollHeight;
      } catch {}
    };

    xhr.onprogress = () => {
      if (xhr.status >= 200 && xhr.status < 300) {
        sseBuf += xhr.responseText.slice(seen);
        seen = xhr.responseText.length;
        const lines = sseBuf.split(/\r?\n/);
        sseBuf = lines.pop() || '';
        lines.forEach(processLine);
      }
    };
    xhr.onload = () => {
      if (xhr.status >= 200 && xhr.status < 300) {
        sseBuf += xhr.responseText.slice(seen);
        sseBuf.split(/\r?\n/).forEach(processLine);
        resolve({ ok: true });
      } else {
        let msg = xhr.responseText;
        try { msg = JSON.parse(xhr.responseText)?.error?.message || msg; } catch {}
        resolve({ ok: false, status: xhr.status, msg });
      }
    };
    xhr.onerror = () => resolve({ ok: false, status: 0, msg: 'Network error (check VPN)' });
    xhr.ontimeout = () => resolve({ ok: false, status: 408, msg: 'Timed out (95s) — try Thinking: medium or low' });
    xhr.onabort = () => resolve({ ok: false, aborted: true });
    xhr.send(JSON.stringify(buildBody(withThinking)));
  });

  let result = await attemptRequest(true);
  if (!result.ok && result.status === 400 && /thinking/i.test(result.msg || '') && !streamAborted) {
    result = await attemptRequest(false);
  }
  if (result.ok && !modelMsg.text && !finishReason && !streamAborted) {
    if (thinkLabelEl) thinkLabelEl.textContent = 'Stream cut by VPN — retrying...';
    await new Promise((r) => setTimeout(r, 1500));
    if (!streamAborted) { modelMsg.thought = ''; result = await attemptRequest(true); }
  }
  for (let retry = 1; retry <= 2 && !result.ok && result.status === 503 && !streamAborted && !result.aborted; retry++) {
    if (thinkLabelEl) thinkLabelEl.textContent = `503 busy — retrying (${retry}/2)...`;
    await new Promise((r) => setTimeout(r, 2500));
    if (streamAborted) break;
    modelMsg.text = ''; modelMsg.thought = '';
    result = await attemptRequest(true);
  }

  clearInterval(timerInt);
  activeXhr = null;
  isSending = false;
  hideProgress();
  $('stopBtn').classList.add('hidden');
  $('sendBtn').classList.remove('hidden');

  if (result.aborted || streamAborted) {
    modelMsg.text += '\n\n*(Stopped)*';
    modelMsg.failed = true;
  } else if (!result.ok) {
    modelMsg.text = `❌ Error ${result.status}: ${result.msg}`;
    modelMsg.failed = true;
  } else if (!modelMsg.text) {
    modelMsg.failed = true;
    modelMsg.text = finishReason
      ? `⚠️ Model stopped before answering (finishReason: ${finishReason}). Try switching Thinking to **medium** or **low** above.`
      : `⚠️ Stream disconnected by VPN while thinking. Tap **Retry** below or switch Thinking to **medium/low**.`;
  }

  saveChats();
  const prevTop = box.scrollTop;
  activeEl.replaceWith(createMessageEl(modelMsg, false));
  if (userScrolledUp) box.scrollTop = prevTop;
  else box.scrollTop = box.scrollHeight;
  updateTokenBadge();
}

sendMessage = () => executeSend(null);
$('sendBtn').onclick = sendMessage;

(function setupThinkPill() {
  if ($('thinkingBadge')) return;
  const pill = document.createElement('button');
  pill.id = 'thinkingBadge';
  pill.className = 'think-pill';
  pill.title = 'Tap to cycle Thinking Level';
  const levels = ['', 'minimal', 'low', 'medium', 'high', 'xhigh'];
  const labels = { '': 'auto', minimal: 'min', low: 'low', medium: 'med', high: 'high', xhigh: 'xhigh' };
  const refresh = () => { pill.textContent = labels[settings.thinkingLevel || ''] || 'auto'; };
  refresh();
  pill.onclick = () => {
    const idx = levels.indexOf(settings.thinkingLevel || '');
    settings.thinkingLevel = levels[(idx + 1) % levels.length];
    saveSettings();
    refresh();
    showToast(`Thinking: ${settings.thinkingLevel || 'auto (default)'}`);
  };
  $('tokenBadge').after(pill);
  const origSave = $('saveSettingsBtn').onclick;
  $('saveSettingsBtn').onclick = () => { origSave(); refresh(); };
  $('clearAllDataBtn').onclick = () => {
    if (!confirm('Delete all chats & saved images?')) return;
    chats = []; currentChatId = null; sessionMediaMap.clear(); lastUploadedXlsx = null;
    try { indexedDB.deleteDatabase(IDB_NAME); } catch {}
    saveChats(); renderChatList(); renderMessages(); updateTokenBadge();
    $('settingsModal').classList.add('hidden');
  };
})();
