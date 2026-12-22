const STORAGE_SETTINGS = 'gemini_amoled_settings_v2';
const STORAGE_CHATS = 'gemini_amoled_chats_v1';

const defaultSettings = {
  apiKey: '',
  model: 'gemini-4-hydrogen',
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
let abortCtrl = null;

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
    messages: c.messages.map((m) => ({
      id: m.id, role: m.role, text: m.text, thought: m.thought || '',
      sources: m.sources || [], attachmentsMeta: m.attachmentsMeta || [],
      savedTextParts: m.savedTextParts || []
    }))
  }));
  try { localStorage.setItem(STORAGE_CHATS, JSON.stringify(clean)); } catch { showToast('حافظه مرورگر پر است'); }
}

function getActiveModel() {
  return settings.model === 'custom' ? (settings.customModel.trim() || 'gemini-4-hydrogen') : settings.model;
}

function showToast(msg) {
  const t = $('toast');
  t.textContent = msg;
  t.classList.remove('hidden');
  clearTimeout(showToast._t);
  showToast._t = setTimeout(() => t.classList.add('hidden'), 2800);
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

function getChat() {
  return chats.find((c) => c.id === currentChatId) || null;
}

function createNewChat() {
  const id = 'c_' + Date.now();
  chats.unshift({ id, title: 'گفتگوی جدید', messages: [] });
  currentChatId = id;
  saveChats();
  renderChatList();
  renderMessages();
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
    title.textContent = c.title || 'گفتگو';
    row.onclick = () => { currentChatId = c.id; renderChatList(); renderMessages(); closeSidebar(); };
    const del = document.createElement('button');
    del.className = 'chat-del';
    del.textContent = '🗑';
    del.onclick = (e) => {
      e.stopPropagation();
      chats = chats.filter((x) => x.id !== c.id);
      if (currentChatId === c.id) currentChatId = chats[0]?.id || null;
      saveChats(); renderChatList(); renderMessages();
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
    box.appendChild($('welcomeScreen') ? $('welcomeScreen') : buildWelcome());
    $('welcomeScreen')?.classList.remove('hidden');
    return;
  }
  chat.messages.forEach((m) => box.appendChild(createMessageEl(m)));
  box.scrollTop = box.scrollHeight;
}

function buildWelcome() {
  const d = document.createElement('div');
  d.id = 'welcomeScreen';
  d.className = 'welcome';
  d.innerHTML = `<div class="spark">✦</div><h1>آماده گفتگو</h1><p>فایل اکسل اصلی (.xlsx) را پیوست کنید؛ با حفظ رنگ، کادر، فرمول و تنظیم چاپ A4 ویرایش و تحویل می‌دهد.</p>`;
  return d;
}

function createMessageEl(m) {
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

  if (m.thought) {
    const det = document.createElement('details');
    det.className = 'think-box';
    const sum = document.createElement('summary');
    sum.textContent = 'فرآیند تفکر مدل';
    const body = document.createElement('div');
    body.innerHTML = renderMarkdown(m.thought);
    det.append(sum, body);
    bubble.appendChild(det);
  }

  const contentDiv = document.createElement('div');
  contentDiv.className = 'msg-content';
  contentDiv.innerHTML = m.role === 'user'
    ? `<p style="white-space:pre-wrap;margin:0">${escapeHtml(m.text)}</p>`
    : renderMarkdown(m.text || '...');
  bubble.appendChild(contentDiv);

  if (m.sources?.length) {
    const srcDiv = document.createElement('div');
    srcDiv.className = 'sources-box';
    m.sources.forEach((s) => {
      const a = document.createElement('a');
      a.className = 'source-link';
      a.href = s.uri; a.target = '_blank'; a.rel = 'noopener noreferrer';
      a.textContent = '🔗 ' + (s.title || 'منبع');
      srcDiv.appendChild(a);
    });
    bubble.appendChild(srcDiv);
  }

  if (m.role === 'model') enhanceRichElements(bubble, m);
  wrap.appendChild(bubble);

  if (m.role === 'model' && m.text) {
    const act = document.createElement('div');
    act.className = 'msg-actions';
    act.innerHTML = `
      <button class="mini-btn" data-act="copy">📋 کپی</button>
      <button class="mini-btn" data-act="xlsx">📊 خروجی جدول (.xlsx)</button>
      <button class="mini-btn" data-act="md">📄 دانلود MD</button>
      <button class="mini-btn" data-act="pdf">🖨️ PDF</button>
    `;
    act.onclick = (e) => {
      const btn = e.target.closest('button');
      if (!btn) return;
      const a = btn.dataset.act;
      if (a === 'copy') { navigator.clipboard.writeText(m.text); showToast('کپی شد'); }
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
    head.innerHTML = `<span>${escapeHtml(lang)}</span><div class="code-actions"><button class="mini-btn copy-code">کپی</button><button class="mini-btn dl-code">دانلود .${escapeHtml(ext)}</button></div>`;
    pre.parentNode.insertBefore(box, pre);
    box.append(head, pre);

    head.querySelector('.copy-code').onclick = () => { navigator.clipboard.writeText(pre.innerText); showToast('کد کپی شد'); };
    head.querySelector('.dl-code').onclick = () => downloadBlob(new Blob([pre.innerText], { type: 'text/plain;charset=utf-8' }), `code.${ext}`);

    if (isExcelJS) {
      const bar = document.createElement('div');
      bar.className = 'excel-run-bar';
      const runBtn = document.createElement('button');
      runBtn.className = 'excel-run-btn';
      runBtn.textContent = '⚡ اجرا و دانلود فایل اکسل (.xlsx)';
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
    tools.innerHTML = `<button class="mini-btn t-xlsx">⬇️ دانلود Excel این جدول</button><button class="mini-btn t-csv">⬇️ CSV</button>`;
    wrap.after(tools);
    tools.querySelector('.t-xlsx').onclick = () => exportTablesToWorkbook([table], `table-${idx + 1}.xlsx`);
    tools.querySelector('.t-csv').onclick = () => exportTableToCSV(table, `table-${idx + 1}.csv`);
  });
}

async function runExcelJSBlock(codeText, bar, btn) {
  if (!window.ExcelJS) return showToast('موتور ExcelJS هنوز لود نشده؛ اینترنت را چک کنید');
  const oldErr = bar.querySelector('.excel-err-btn');
  if (oldErr) oldErr.remove();

  btn.disabled = true;
  btn.textContent = '⏳ در حال ساخت فایل اکسل...';
  try {
    const workbook = new window.ExcelJS.Workbook();
    if (lastUploadedXlsx?.buffer) {
      await workbook.xlsx.load(lastUploadedXlsx.buffer.slice(0));
    }
    const AsyncFn = Object.getPrototypeOf(async function () {}).constructor;
    const fn = new AsyncFn('workbook', 'ExcelJS', 'ws', codeText);
    const customName = await fn(workbook, window.ExcelJS, workbook.worksheets[0]);

    workbook.worksheets.forEach((s) => {
      if (s.pageSetup?.fitToPage && s.properties) {
        s.properties.outlineProperties = undefined;
      }
    });

    const outBuffer = await workbook.xlsx.writeBuffer();
    const baseName = lastUploadedXlsx?.name ? lastUploadedXlsx.name.replace(/\.xlsx$/i, '-edited.xlsx') : `gemini-excel-${Date.now()}.xlsx`;
    const fileName = (typeof customName === 'string' && customName.trim()) ? (customName.endsWith('.xlsx') ? customName.trim() : customName.trim() + '.xlsx') : baseName;
    downloadBlob(new Blob([outBuffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }), fileName);
    showToast(`فایل ${fileName} با موفقیت ساخته و دانلود شد`);
  } catch (err) {
    showToast('خطا در اجرای کد اکسل: ' + err.message);
    const fixBtn = document.createElement('button');
    fixBtn.className = 'excel-err-btn';
    fixBtn.textContent = '🔧 ارسال خطا برای اصلاح خودکار';
    fixBtn.onclick = () => {
      $('promptInput').value = `اسکریپت exceljs قبلی هنگام اجرا این خطا را داد:\n${err.message}\nلطفاً کد را اصلاح کن و دوباره در بلوک \`\`\`exceljs بفرست.`;
      sendMessage();
    };
    bar.appendChild(fixBtn);
  } finally {
    btn.disabled = false;
    btn.textContent = '⚡ اجرا و دانلود فایل اکسل (.xlsx)';
  }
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
  if (!window.XLSX) return showToast('کتابخانه اکسل لود نشده');
  const wb = window.XLSX.utils.book_new();
  tables.forEach((t, i) => {
    const aoa = tableToAOA(t);
    const ws = window.XLSX.utils.aoa_to_sheet(aoa);
    const hasRTL = aoa.some((r) => r.some((c) => /[\u0600-\u06FF]/.test(String(c))));
    if (hasRTL) ws['!views'] = [{ rightToLeft: true }];
    ws['!cols'] = (aoa[0] || []).map((_, col) => ({
      wch: Math.min(45, Math.max(10, ...aoa.map((r) => String(r[col] ?? '').length + 2)))
    }));
    window.XLSX.utils.book_append_sheet(wb, ws, `Sheet${i + 1}`);
  });
  window.XLSX.writeFile(wb, filename);
  showToast('فایل اکسل دانلود شد');
}

function exportTableToCSV(table, filename) {
  const aoa = tableToAOA(table);
  const csv = '\uFEFF' + aoa.map((r) => r.map((v) => `"${String(v).replace(/"/g, '""')}"`).join(',')).join('\n');
  downloadBlob(new Blob([csv], { type: 'text/csv;charset=utf-8' }), filename);
}

function exportMessageToExcel(m, bubble) {
  if (!window.XLSX) return showToast('کتابخانه اکسل لود نشده');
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
    return showToast('فایل اکسل از JSON ساخته شد');
  }
  const lines = m.text.split('\n').filter((l) => l.trim()).map((l) => [l]);
  const ws = window.XLSX.utils.aoa_to_sheet(lines.length ? lines : [['خالی']]);
  ws['!views'] = [{ rightToLeft: true }];
  window.XLSX.utils.book_append_sheet(wb, ws, 'Text');
  window.XLSX.writeFile(wb, `gemini-text-${Date.now()}.xlsx`);
  showToast('جدولی نبود؛ متن به شکل اکسل ذخیره شد');
}

function downloadBlob(blob, filename) {
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url; a.download = filename; a.click();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

async function inspectXlsxStructure(buf, fileName) {
  let text = `[فایل اکسل اصلی پیوست‌شده برای ویرایش با ExcelJS: ${fileName}]\n`;
  if (window.ExcelJS) {
    try {
      const wb = new window.ExcelJS.Workbook();
      await wb.xlsx.load(buf.slice(0));
      text += `تعداد شیت‌ها: ${wb.worksheets.length}\n`;
      wb.worksheets.forEach((ws, idx) => {
        text += `\n=== شیت ${idx + 1}: "${ws.name}" (ردیف: ${ws.rowCount}, ستون: ${ws.columnCount}, RTL: ${!!ws.views?.[0]?.rightToLeft}) ===\n`;
        const merges = ws.model?.merges || [];
        if (merges.length) text += `سلول‌های Merge شده: ${merges.slice(0, 60).join(', ')}\n`;
        const colWidths = [];
        for (let c = 1; c <= Math.min(ws.columnCount || 15, 25); c++) {
          const w = ws.getColumn(c).width;
          if (w) colWidths.push(`${ws.getColumn(c).letter}:${Math.round(w)}`);
        }
        if (colWidths.length) text += `عرض ستون‌ها: ${colWidths.join(', ')}\n`;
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
              if (typeof v === 'object' && v.formula) valStr = `=${v.formula} (نتیجه:${v.result ?? ''})`;
              else if (typeof v === 'object' && v.richText) valStr = v.richText.map((t) => t.text).join('');
              else valStr = String(v);
              const fill = cell.fill?.fgColor?.argb ? `[رنگ:${cell.fill.fgColor.argb}]` : '';
              cells.push(`${cell.address}:${valStr}${fill}`);
            }
          }
          if (cells.length) text += `R${r}: ${cells.join(' | ')}\n`;
        }
      });
      return { text: text.slice(0, 140000), sheetCount: wb.worksheets.length };
    } catch {}
  }
  const wb2 = window.XLSX.read(buf, { type: 'array' });
  wb2.SheetNames.forEach((name) => {
    text += `\n--- شیت: ${name} ---\n${window.XLSX.utils.sheet_to_csv(wb2.Sheets[name]).slice(0, 120000)}\n`;
  });
  return { text, sheetCount: wb2.SheetNames.length };
}

async function handleFiles(files) {
  for (const file of files) {
    const ext = file.name.split('.').pop().toLowerCase();
    if (ext === 'xlsx') {
      const buf = await file.arrayBuffer();
      lastUploadedXlsx = { name: file.name, buffer: buf.slice(0) };
      const info = await inspectXlsxStructure(buf, file.name);
      pendingAttachments.push({ kind: 'text', label: `📊 ${file.name} (${info.sheetCount} شیت - آماده ویرایش)`, text: info.text });
    } else if (['xls', 'ods', 'csv'].includes(ext)) {
      if (!window.XLSX) { showToast('کتابخانه اکسل آماده نیست'); continue; }
      const buf = await file.arrayBuffer();
      const wb = window.XLSX.read(buf, { type: 'array' });
      let text = `[فایل اکسل: ${file.name}]\n`;
      wb.SheetNames.forEach((name) => {
        text += `\n--- شیت: ${name} ---\n${window.XLSX.utils.sheet_to_csv(wb.Sheets[name]).slice(0, 120000)}\n`;
      });
      pendingAttachments.push({ kind: 'text', label: `📊 ${file.name} (${wb.SheetNames.length} شیت)`, text });
    } else if (file.type.startsWith('image/') || ext === 'pdf') {
      if (file.size > 18 * 1024 * 1024) { showToast(`${file.name} بزرگ‌تر از ۱۸ مگابایت است`); continue; }
      const b64 = await fileToBase64(file);
      const mime = file.type || (ext === 'pdf' ? 'application/pdf' : 'image/png');
      pendingAttachments.push({ kind: 'inline', label: `${ext === 'pdf' ? '📕' : '🖼'} ${file.name}`, mimeType: mime, data: b64 });
    } else {
      const txt = await file.text();
      pendingAttachments.push({ kind: 'text', label: `📄 ${file.name}`, text: `[فایل: ${file.name}]\n\`\`\`\n${txt.slice(0, 120000)}\n\`\`\`` });
    }
  }
  renderPendingAttachments();
}

function fileToBase64(file) {
  return new Promise((resolve, reject) => {
    const r = new FileReader();
    r.onload = () => resolve(String(r.result).split(',')[1]);
    r.onerror = reject;
    r.readAsDataURL(file);
  });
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
  parts.push(`امکانات این وب‌اپ برای اکسل:
- کاربر می‌تواند فایل اکسل (.xlsx) پیوست کند و ساختار سلول‌ها، فرمول‌ها و مرج‌هایش برای تو ارسال می‌شود.
- این اپ مجهز به موتور اجرای ExcelJS در مرورگر است. هر وقت کاربر خواست فایل اکسل پیوست‌شده را ویرایش کند (با حفظ رنگ، کادر، فونت، فرمول و تنظیم چاپ A4) یا یک فایل اکسل جدیدِ استایل‌دار بسازد، هرگز نگو «امکان ساخت یا ویرایش فایل اکسل وجود ندارد»!
- به جایش، کد کامل جاوااسکریپتِ ExcelJS را داخل یک بلوک کد با تگ دقیق \`\`\`exceljs بنویس تا برنامه دکمه دانلود فایل اکسل را زیر آن نمایش دهد.
- قواعد کد \`\`\`exceljs: متغیرهای workbook (فایل لودشده یا خالی), ExcelJS و ws (شیت اول) از قبل آماده هستند. از import/require و fs و writeFile استفاده نکن؛ فقط روی workbook تغییرات بده و در صورت نیاز در آخر اسم فایل خروجی را return کن. برای کپی استایل سلول همیشه از JSON.parse(JSON.stringify(srcCell.style)) استفاده کن، قبل از mergeCells در صورت تداخل try{ws.unMergeCells(...)}catch{} بگذار، و برای تنظیم چاپ تک‌برگی A4 از ws.pageSetup = { ...ws.pageSetup, paperSize: 9, fitToPage: true, fitToWidth: 1, fitToHeight: 1 } استفاده کن.`);
  if (settings.memory?.trim()) parts.push(`حافظه کلی و مشخصات کاربر (در تمام چت‌ها یادت باشد):\n${settings.memory.trim()}`);
  if (settings.systemPrompt?.trim()) parts.push(settings.systemPrompt.trim());
  return parts.join('\n\n');
}

async function sendMessage() {
  const text = $('promptInput').value.trim();
  if (!text && !pendingAttachments.length) return;
  if (!settings.apiKey.trim()) {
    showToast('اول کلید API را در تنظیمات وارد کنید');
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

  let searchSources = [];
  if (settings.useSearch && text) {
    showToast('در حال جستجو در وب...');
    searchSources = await runFreeWebSearch(text);
    if (searchSources.length) {
      const searchBlock = searchSources.map((s, i) => `[${i + 1}] ${s.title}\nURL: ${s.uri}\n${s.snippet}`).join('\n\n');
      savedTextParts.push({ text: `[نتایج جستجوی زنده وب برای این سوال — در پاسخ به منابع معتبر اشاره کن]\n${searchBlock}` });
    }
  }

  const userMsg = { id: userMsgId, role: 'user', text: text || 'فایل پیوست‌شده را بررسی کن.', attachmentsMeta, savedTextParts };
  if (chat.messages.length === 0 && text) chat.title = text.slice(0, 36);
  chat.messages.push(userMsg);

  $('promptInput').value = '';
  $('promptInput').style.height = 'auto';
  pendingAttachments = [];
  renderPendingAttachments();

  const modelMsg = { id: 'm_' + (Date.now() + 1), role: 'model', text: '', thought: '', sources: searchSources };
  chat.messages.push(modelMsg);
  renderChatList();
  renderMessages();

  const contents = [];
  for (const m of chat.messages.slice(0, -1)) {
    const parts = [];
    if (m.savedTextParts?.length) parts.push(...m.savedTextParts);
    const media = sessionMediaMap.get(m.id);
    if (media?.length) parts.push(...media);
    else if (m.attachmentsMeta?.length && m.role === 'user' && !m.savedTextParts?.length) {
      parts.push({ text: `[پیوست قبلی: ${m.attachmentsMeta.join(', ')}]` });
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

  abortCtrl = new AbortController();
  $('sendBtn').classList.add('hidden');
  $('stopBtn').classList.remove('hidden');

  const msgEl = document.querySelector(`[data-id="${modelMsg.id}"]`);
  const contentEl = msgEl.querySelector('.msg-content');

  try {
    const model = getActiveModel();
    const url = `https://generativelanguage.googleapis.com/v1beta/models/${encodeURIComponent(model)}:streamGenerateContent?alt=sse`;
    const res = await fetch(url, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json', 'x-goog-api-key': settings.apiKey.trim() },
      body: JSON.stringify(body),
      signal: abortCtrl.signal
    });
    if (!res.ok) {
      const errTxt = await res.text();
      let msg = errTxt;
      try { msg = JSON.parse(errTxt)?.error?.message || errTxt; } catch {}
      throw new Error(`خطای ${res.status}: ${msg}`);
    }

    const reader = res.body.getReader();
    const decoder = new TextDecoder('utf-8');
    let buffer = '';

    const processLine = (line) => {
      if (!line.startsWith('data:')) return;
      const jsonStr = line.slice(5).trim();
      if (!jsonStr || jsonStr === '[DONE]') return;
      try {
        const data = JSON.parse(jsonStr);
        const parts = data.candidates?.[0]?.content?.parts || [];
        for (const p of parts) {
          if (p.thought && p.text) modelMsg.thought += p.text;
          else if (p.text) modelMsg.text += p.text;
        }
        contentEl.innerHTML = renderMarkdown(modelMsg.text || '...');
        $('messagesContainer').scrollTop = $('messagesContainer').scrollHeight;
      } catch {}
    };

    while (true) {
      const { value, done } = await reader.read();
      if (done) break;
      buffer += decoder.decode(value, { stream: true });
      const lines = buffer.split(/\r?\n/);
      buffer = lines.pop() || '';
      lines.forEach(processLine);
    }
    if (buffer) processLine(buffer);
    if (!modelMsg.text && !modelMsg.thought) modelMsg.text = 'پاسخی دریافت نشد.';
  } catch (err) {
    if (err.name === 'AbortError') modelMsg.text += '\n\n*(متوقف شد)*';
    else modelMsg.text = `❌ ${err.message}`;
  } finally {
    abortCtrl = null;
    $('stopBtn').classList.add('hidden');
    $('sendBtn').classList.remove('hidden');
    saveChats();
    renderMessages();
  }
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
    showToast('تنظیمات ذخیره شد');
  };

  $('clearAllDataBtn').onclick = () => {
    if (!confirm('همه گفتگوها پاک شوند؟')) return;
    chats = []; currentChatId = null; sessionMediaMap.clear(); lastUploadedXlsx = null;
    saveChats(); renderChatList(); renderMessages();
    $('settingsModal').classList.add('hidden');
  };

  $('attachBtn').onclick = () => $('fileInput').click();
  $('fileInput').onchange = (e) => { if (e.target.files?.length) handleFiles(e.target.files); e.target.value = ''; };
  $('sendBtn').onclick = sendMessage;
  $('stopBtn').onclick = () => abortCtrl?.abort();

  $('promptInput').addEventListener('input', function () {
    this.style.height = 'auto';
    this.style.height = Math.min(this.scrollHeight, 150) + 'px';
  });

  document.addEventListener('click', (e) => {
    const chip = e.target.closest('.chip');
    if (chip) { $('promptInput').value = chip.dataset.prompt; $('promptInput').focus(); }
  });
}

document.addEventListener('DOMContentLoaded', init);
