const STORAGE_SETTINGS = 'gemini_amoled_settings_v1';
const STORAGE_CHATS = 'gemini_amoled_chats_v1';

const defaultSettings = {
  apiKey: '',
  model: 'gemini-4-hydrogen',
  customModel: '',
  thinkingLevel: '',
  useSearch: false,
  temperature: 0.7,
  systemPrompt: ''
};

let settings = loadJSON(STORAGE_SETTINGS, defaultSettings);
let chats = loadJSON(STORAGE_CHATS, []);
let currentChatId = chats[0]?.id || null;
let pendingAttachments = [];
let sessionMediaMap = new Map();
let abortCtrl = null;

const $ = (id) => document.getElementById(id);

function loadJSON(key, fallback) {
  try {
    const raw = localStorage.getItem(key);
    return raw ? { ...fallback, ...JSON.parse(raw) } : structuredClone(fallback);
  } catch { return structuredClone(fallback); }
}
if (!Array.isArray(chats)) chats = [];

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
  showToast._t = setTimeout(() => t.classList.add('hidden'), 2400);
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
  d.innerHTML = `<div class="spark">✦</div><h1>آماده گفتگو</h1><p>فایل اکسل، PDF، عکس یا کد بفرستید و خروجی واقعی Excel یا متن بگیرید.</p>`;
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
      <button class="mini-btn" data-act="xlsx">📊 خروجی اکسل (.xlsx)</button>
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

function enhanceRichElements(bubble, m) {
  bubble.querySelectorAll('pre').forEach((pre) => {
    if (pre.parentElement?.classList.contains('code-block')) return;
    const code = pre.querySelector('code');
    const langMatch = (code?.className || '').match(/language-(\w+)/);
    const lang = langMatch ? langMatch[1] : 'txt';
    const extMap = { python:'py', javascript:'js', typescript:'ts', html:'html', css:'css', json:'json', bash:'sh', shell:'sh', sql:'sql', csv:'csv', markdown:'md' };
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

async function handleFiles(files) {
  for (const file of files) {
    const ext = file.name.split('.').pop().toLowerCase();
    if (['xlsx', 'xls', 'ods', 'csv'].includes(ext)) {
      if (!window.XLSX) { showToast('کتابخانه اکسل آماده نیست'); continue; }
      const buf = await file.arrayBuffer();
      const wb = window.XLSX.read(buf, { type: 'array' });
      let text = `[فایل اکسل: ${file.name}]\n`;
      wb.SheetNames.forEach((name) => {
        const csv = window.XLSX.utils.sheet_to_csv(wb.Sheets[name]);
        text += `\n--- شیت: ${name} ---\n${csv.slice(0, 120000)}\n`;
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

  const userMsg = { id: userMsgId, role: 'user', text: text || 'فایل پیوست‌شده را بررسی کن.', attachmentsMeta, savedTextParts };
  if (chat.messages.length === 0 && text) chat.title = text.slice(0, 36);
  chat.messages.push(userMsg);

  $('promptInput').value = '';
  $('promptInput').style.height = 'auto';
  pendingAttachments = [];
  renderPendingAttachments();

  const modelMsg = { id: 'm_' + (Date.now() + 1), role: 'model', text: '', thought: '', sources: [] };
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
    generationConfig: { temperature: Number(settings.temperature) }
  };
  if (settings.systemPrompt.trim()) body.systemInstruction = { parts: [{ text: settings.systemPrompt.trim() }] };
  if (settings.thinkingLevel) body.generationConfig.thinkingConfig = { thinkingLevel: settings.thinkingLevel };
  if (settings.useSearch) body.tools = [{ google_search: {} }];

  abortCtrl = new AbortController();
  $('sendBtn').classList.add('hidden');
  $('stopBtn').classList.remove('hidden');

  const msgEl = document.querySelector(`[data-id="${modelMsg.id}"]`);
  const bubbleEl = msgEl.querySelector('.bubble');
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
    const sourceMap = new Map();

    const processLine = (line) => {
      if (!line.startsWith('data:')) return;
      const jsonStr = line.slice(5).trim();
      if (!jsonStr || jsonStr === '[DONE]') return;
      try {
        const data = JSON.parse(jsonStr);
        const cand = data.candidates?.[0];
        const parts = cand?.content?.parts || [];
        for (const p of parts) {
          if (p.thought && p.text) modelMsg.thought += p.text;
          else if (p.text) modelMsg.text += p.text;
        }
        const chunks = cand?.groundingMetadata?.groundingChunks || [];
        for (const ch of chunks) {
          if (ch.web?.uri) sourceMap.set(ch.web.uri, ch.web.title || ch.web.domain || 'منبع');
        }
        modelMsg.sources = Array.from(sourceMap.entries()).map(([uri, title]) => ({ uri, title }));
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
  $('temperatureInput').value = settings.temperature;
  $('tempValue').textContent = settings.temperature;
  $('systemPromptInput').value = settings.systemPrompt;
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
      temperature: Number($('temperatureInput').value),
      systemPrompt: $('systemPromptInput').value
    };
    saveSettings();
    $('currentModelBadge').textContent = getActiveModel();
    $('settingsModal').classList.add('hidden');
    showToast('تنظیمات ذخیره شد');
  };

  $('clearAllDataBtn').onclick = () => {
    if (!confirm('همه گفتگوها پاک شوند؟')) return;
    chats = []; currentChatId = null; sessionMediaMap.clear();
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
