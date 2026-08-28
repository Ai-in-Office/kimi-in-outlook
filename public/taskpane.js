/* global Office */
'use strict';

// ============================================================
// 状态与工具
// ============================================================
const $ = (sel) => document.querySelector(sel);

const state = {
  mode: 'preview',        // read | compose | preview
  subject: '',
  from: '',
  bodyText: '',
  persona: '',
  history: []             // 聊天上下文（不含 system）
};

const memoryStore = new Map();
let settings = loadJson('kfo.settings', {});
let templates = loadJson('kfo.templates', null);
let lastSignatureHtml = '';

function loadJson(key, dflt) {
  try {
    const v = window.localStorage.getItem(key);
    if (v) {
      const parsed = JSON.parse(v);
      memoryStore.set(key, parsed);
      return parsed;
    }
  } catch (e) {
    // Outlook 的嵌入式客户端可能禁用 Web Storage；继续使用内存状态。
  }
  return memoryStore.has(key) ? memoryStore.get(key) : dflt;
}
function saveJson(key, val) {
  memoryStore.set(key, val);
  try {
    window.localStorage.setItem(key, JSON.stringify(val));
  } catch (e) {
    // 存储不可用时不阻断加载；本次任务窗格会话仍可正常使用。
  }
}

function esc(s) {
  return String(s == null ? '' : s)
    .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;').replace(/'/g, '&#39;');
}

// 轻量 markdown：**加粗**、`代码`、换行
function mdLite(s) {
  return esc(s)
    .replace(/\*\*([^*]+)\*\*/g, '<strong>$1</strong>')
    .replace(/`([^`]+)`/g, '<code>$1</code>')
    .replace(/\n/g, '<br>');
}

function textToHtml(s) {
  return esc(s).split(/\n{2,}/).map(p => `<p style="margin:0 0 10px 0">${p.replace(/\n/g, '<br>')}</p>`).join('');
}

let toastTimer = null;
function toast(msg, isError) {
  const el = $('#toast');
  el.textContent = msg;
  el.className = 'toast show' + (isError ? ' error' : '');
  clearTimeout(toastTimer);
  toastTimer = setTimeout(() => { el.className = 'toast'; }, 2600);
}

// ============================================================
// Office 上下文
// ============================================================
function hasOfficeMailbox() {
  return typeof Office !== 'undefined' && !!(Office.context && Office.context.mailbox);
}

function item() {
  return hasOfficeMailbox() ? Office.context.mailbox.item : null;
}

function isComposeItem(it = item()) {
  const subject = it && it.subject;
  return !!(
    (subject && typeof subject.setAsync === 'function') ||
    (it && typeof it.saveAsync === 'function')
  );
}

function detectMode() {
  if (!hasOfficeMailbox()) return 'preview';
  return isComposeItem() ? 'compose' : 'read';
}

function syncMode() {
  state.mode = detectMode();
  const badge = $('#modeBadge');
  if (badge) {
    badge.textContent = { read: '阅读模式', compose: '撰写模式', preview: '浏览器预览' }[state.mode];
  }
  return state.mode;
}

function getSubjectAsync() {
  return new Promise((resolve) => {
    if (!hasOfficeMailbox()) return resolve('（示例）Q3 产品发布会方案讨论');
    const current = item();
    if (!current) return resolve('');
    const s = current.subject;
    if (typeof s === 'string') return resolve(s);
    if (s && typeof s.getAsync === 'function') {
      s.getAsync((r) => resolve(r.status === Office.AsyncResultStatus.Succeeded ? (r.value || '') : ''));
    } else resolve('');
  });
}

function getBodyTextAsync() {
  return new Promise((resolve) => {
    if (!hasOfficeMailbox()) {
      return resolve('各位好：\n\n附件是 Q3 产品发布会的初步方案，请大家本周五前反馈意见。另外建议下周二下午开个 45 分钟的评审会，确认最终排期和分工。\n\n谢谢！\n李雷');
    }
    const current = item();
    if (!current || !current.body || typeof current.body.getAsync !== 'function') return resolve('');
    current.body.getAsync(Office.CoercionType.Text, (r) => {
      resolve(r.status === Office.AsyncResultStatus.Succeeded ? (r.value || '') : '');
    });
  });
}

function getFrom() {
  if (!hasOfficeMailbox()) return '李雷 <lilei@example.com>';
  const it = item();
  if (!it) return '';
  const f = it.from || it.sender || it.organizer;
  if (f && f.emailAddress) return `${f.displayName || ''} <${f.emailAddress}>`.trim();
  return '';
}

async function refreshContext() {
  syncMode();
  state.subject = await getSubjectAsync();
  state.bodyText = await getBodyTextAsync();
  state.from = getFrom();

  const modeLabel = { read: '阅读模式', compose: '撰写模式', preview: '浏览器预览' }[state.mode];
  $('#modeBadge').textContent = modeLabel;
  $('#ctxSubject').textContent = state.subject || '（无主题）';
  $('#ctxMeta').textContent = state.from ? `发件人：${state.from}` : modeLabel;
}

// ============================================================
// LLM 调用
// ============================================================
function systemPrompt() {
  const toneMap = {
    professional: '专业正式', friendly: '友好自然', concise: '简短直接'
  };
  const now = new Date();
  const nowStr = `${now.getFullYear()}-${String(now.getMonth() + 1).padStart(2, '0')}-${String(now.getDate()).padStart(2, '0')} ${String(now.getHours()).padStart(2, '0')}:${String(now.getMinutes()).padStart(2, '0')}`;
  const body = (state.bodyText || '').slice(0, 6000);
  return [
    '你是 Kimi，一个深度集成在 Outlook 里的 AI 邮件助手。',
    `当前本地时间：${nowStr}（安排日程时请以此推算“明天/下周”等相对时间）。`,
    `用户身份：${settings.persona || '未提供'}`,
    `默认语气：${toneMap[settings.tone] || '专业正式'}`,
    '',
    '当前邮件上下文：',
    `- 模式：${state.mode === 'compose' ? '撰写（用户正在写邮件）' : '阅读'}`,
    `- 主题：${state.subject || '（无）'}`,
    `- 发件人：${state.from || '（未知）'}`,
    `- 正文：${body || '（空）'}`,
    '',
    '规则：',
    '1. 默认使用中文回复；若邮件原文为其他语言，则用对应语言。',
    '2. 当用户要求撰写邮件内容（回复、正文、模板）时，直接输出可插入的正文，不要加解释、不要加“好的”等客套话、不要用 markdown 代码块包裹。',
    '3. 当用户要求创建/安排会议时，先简述你的安排，然后在回复末尾输出一个 ```json 代码块，格式：',
    '   {"type":"meeting","subject":"会议主题","start":"YYYY-MM-DD HH:mm","end":"YYYY-MM-DD HH:mm","location":"地点或线上","attendees":["a@b.com"],"agenda":"议程"}',
    '   时间必须是将来的时间；attendees 从邮件发件人/收件人推断，未知可留空数组。',
    '4. 回复保持简洁，不要使用过多 emoji。'
  ].join('\n');
}

async function callLLM(userMessages) {
  const messages = [{ role: 'system', content: systemPrompt() }, ...userMessages];
  const resp = await fetch('/api/chat', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({
      messages,
      model: settings.model || undefined,
      apiKey: settings.apiKey || undefined,
      baseUrl: settings.baseUrl || undefined
    })
  });
  const data = await resp.json().catch(() => ({}));
  if (!resp.ok) throw new Error(data.error || `请求失败 (${resp.status})`);
  return data.content || '';
}

// ============================================================
// 聊天 UI
// ============================================================
function addMessage(role, content, opts = {}) {
  const chat = $('#chat');
  const div = document.createElement('div');
  div.className = `msg ${role}` + (opts.thinking ? ' thinking' : '') + (opts.error ? ' error' : '');
  if (role === 'ai') div.innerHTML = mdLite(content);
  else div.textContent = content;
  chat.appendChild(div);
  chat.scrollTop = chat.scrollHeight;
  return div;
}

function addActions(msgEl, actions) {
  const bar = document.createElement('div');
  bar.className = 'msg-actions';
  actions.forEach(({ label, onClick }) => {
    const b = document.createElement('button');
    b.textContent = label;
    b.addEventListener('click', () => onClick(b));
    bar.appendChild(b);
  });
  msgEl.appendChild(bar);
}

async function runConversation(userText, opts = {}) {
  addMessage('user', userText);
  const thinking = addMessage('ai', 'Kimi 正在思考…', { thinking: true });
  const btnSend = $('#btnSend');
  btnSend.disabled = true;
  try {
    state.history.push({ role: 'user', content: userText });
    const reply = await callLLM(state.history);
    state.history.push({ role: 'assistant', content: reply });
    thinking.remove();
    renderAssistantReply(reply, opts);
  } catch (e) {
    thinking.remove();
    addMessage('ai', `⚠️ ${e.message || e}`, { error: true });
  } finally {
    btnSend.disabled = false;
    $('#chat').scrollTop = $('#chat').scrollHeight;
  }
}

function renderAssistantReply(reply, opts = {}) {
  // 检测会议 JSON 块
  const meeting = parseMeetingJson(reply);
  const textPart = reply.replace(/```json[\s\S]*?```/g, '').trim();
  const el = addMessage('ai', textPart || '（已生成）');

  const actions = [];
  if (meeting) {
    renderMeetingCard(el, meeting);
  } else {
    // 普通文本 → 提供插入/回复操作
    const mode = syncMode();
    if (mode === 'compose') {
      actions.push({ label: '📥 插入光标处', onClick: () => insertAtCursor(textToHtml(stripMeta(textPart))) });
      actions.push({ label: '♻️ 替换全文', onClick: () => replaceBody(textToHtml(stripMeta(textPart))) });
    } else if (mode === 'read' && (opts.replyable !== false)) {
      actions.push({ label: '📨 生成回复窗口', onClick: () => openReplyForm(textPart, false) });
      actions.push({ label: '📨 全部回复', onClick: () => openReplyForm(textPart, true) });
    }
    actions.push({ label: '📋 复制', onClick: () => copyText(textPart) });
  }
  if (actions.length) addActions(el, actions);
}

function stripMeta(s) { return s.trim(); }

function parseMeetingJson(reply) {
  const m = reply.match(/```json\s*([\s\S]*?)```/);
  if (!m) return null;
  try {
    const obj = JSON.parse(m[1]);
    if (obj && obj.type === 'meeting' && obj.start) return obj;
  } catch (e) { /* ignore */ }
  return null;
}

function copyText(text) {
  navigator.clipboard.writeText(text).then(
    () => toast('已复制到剪贴板'),
    () => toast('复制失败', true)
  );
}

// ============================================================
// 会议卡片
// ============================================================
function renderMeetingCard(msgEl, meeting) {
  const card = document.createElement('div');
  card.className = 'meeting-card';
  card.innerHTML = `
    <label>会议主题</label><input data-k="subject" value="${esc(meeting.subject || '')}">
    <label>开始时间</label><input data-k="start" value="${esc(meeting.start || '')}" placeholder="YYYY-MM-DD HH:mm">
    <label>结束时间</label><input data-k="end" value="${esc(meeting.end || '')}" placeholder="YYYY-MM-DD HH:mm">
    <label>地点</label><input data-k="location" value="${esc(meeting.location || '')}">
    <label>与会人（逗号分隔）</label><input data-k="attendees" value="${esc((meeting.attendees || []).join(', '))}">
    <label>议程</label><textarea data-k="agenda" rows="3">${esc(meeting.agenda || '')}</textarea>
  `;
  const bar = document.createElement('div');
  bar.className = 'msg-actions';
  const btn = document.createElement('button');
  btn.textContent = '📅 创建会议邀请';
  btn.addEventListener('click', () => {
    const v = {};
    card.querySelectorAll('[data-k]').forEach(inp => { v[inp.dataset.k] = inp.value; });
    createMeeting(v);
  });
  bar.appendChild(btn);
  card.appendChild(bar);
  msgEl.appendChild(card);
}

function parseLocalDateTime(s) {
  const m = String(s || '').match(/(\d{4})-(\d{1,2})-(\d{1,2})[ T](\d{1,2}):(\d{2})/);
  if (!m) return null;
  return new Date(+m[1], +m[2] - 1, +m[3], +m[4], +m[5]);
}

function createMeeting(v) {
  if (!hasOfficeMailbox()) return toast('预览模式：无法创建会议', true);
  if (typeof Office.context.mailbox.displayNewAppointmentForm !== 'function') {
    return toast('当前 Outlook 版本不支持直接创建会议（需要 Mailbox 1.9+）', true);
  }
  const start = parseLocalDateTime(v.start);
  const end = parseLocalDateTime(v.end) || (start && new Date(start.getTime() + 60 * 60000));
  if (!start) return toast('开始时间格式不正确', true);
  const attendees = String(v.attendees || '').split(/[,，;；]/).map(s => s.trim()).filter(Boolean);
  try {
    Office.context.mailbox.displayNewAppointmentForm({
      requiredAttendees: attendees,
      subject: v.subject || state.subject || '会议',
      location: v.location || '',
      start,
      end,
      htmlBody: `<p>${esc(v.agenda || '').replace(/\n/g, '<br>')}</p><p>—— 由 Kimi for Outlook 生成</p>`
    });
    toast('已打开会议邀请窗口');
  } catch (e) {
    toast(`创建会议失败：${e.message || e}`, true);
  }
}

// ============================================================
// 邮件操作
// ============================================================
function requireCompose(actionName, methodName) {
  if (!hasOfficeMailbox()) {
    toast('预览模式：无法操作邮件正文', true);
    return null;
  }
  const current = item();
  const body = current && current.body;
  if (!isComposeItem(current) || !body || typeof body[methodName] !== 'function') {
    syncMode();
    toast(`「${actionName}」需要在撰写/回复窗口中使用`, true);
    return null;
  }
  state.mode = 'compose';
  syncMode();
  return body;
}

function insertAtCursor(html) {
  const body = requireCompose('插入正文', 'setSelectedDataAsync');
  if (!body) return;
  body.setSelectedDataAsync(html, { coercionType: Office.CoercionType.Html }, (r) => {
    if (r.status === Office.AsyncResultStatus.Succeeded) {
      toast('已插入到光标处');
    } else {
      // 光标不在正文时，追加到正文末尾
      if (typeof body.getAsync !== 'function' || typeof body.setAsync !== 'function') {
        return toast('插入失败：' + ((r.error && r.error.message) || '当前正文不支持追加'), true);
      }
      body.getAsync(Office.CoercionType.Html, (g) => {
        if (g.status !== Office.AsyncResultStatus.Succeeded) return toast('插入失败：' + (r.error && r.error.message), true);
        body.setAsync((g.value || '') + '<br>' + html, { coercionType: Office.CoercionType.Html }, (s) => {
          toast(s.status === Office.AsyncResultStatus.Succeeded ? '已追加到正文末尾' : '插入失败', s.status !== Office.AsyncResultStatus.Succeeded);
        });
      });
    }
  });
}

function replaceBody(html) {
  const body = requireCompose('替换全文', 'setAsync');
  if (!body) return;
  body.setAsync(html, { coercionType: Office.CoercionType.Html }, (s) => {
    toast(s.status === Office.AsyncResultStatus.Succeeded ? '已替换全文' : '替换失败', s.status !== Office.AsyncResultStatus.Succeeded);
  });
}

function openReplyFormHtml(html, replyAll) {
  if (!hasOfficeMailbox()) return toast('预览模式：无法打开回复窗口', true);
  const it = item();
  if (!it) return toast('当前没有可回复的邮件', true);
  if (isComposeItem(it)) return insertAtCursor(html);
  const fn = replyAll && typeof it.displayReplyAllForm === 'function'
    ? it.displayReplyAllForm.bind(it)
    : (typeof it.displayReplyForm === 'function' ? it.displayReplyForm.bind(it) : null);
  if (!fn) return toast('当前项目不支持打开回复窗口', true);
  try {
    fn({ htmlBody: html });
    toast('已打开回复窗口');
  } catch (e) {
    toast(`打开回复失败：${e.message || e}`, true);
  }
}

function openReplyForm(text, replyAll) {
  return openReplyFormHtml(textToHtml(text), replyAll);
}

function insertOrReply(html) {
  const mode = syncMode();
  if (mode === 'compose') return insertAtCursor(html);
  if (mode === 'read') return openReplyFormHtml(html, false);
  return toast('预览模式：无法操作邮件正文', true);
}

// ============================================================
// 快捷操作
// ============================================================
function bindQuickActions() {
  $('#btnReply').addEventListener('click', () => {
    if (syncMode() === 'compose') {
      runConversation('请结合上下文，帮我把这封邮件的正文续写/补全，输出完整正文。');
    } else {
      runConversation('请为这封邮件起草一封得体的回复。');
    }
  });
  $('#btnMeeting').addEventListener('click', () => {
    runConversation('请根据当前邮件内容帮我安排一个会议，推断合适的主题、时间、地点、与会人和议程。');
  });
  $('#btnSummarize').addEventListener('click', () => {
    runConversation('请总结这封邮件的核心要点，列出待办事项和截止时间（如有）。');
  });
  $('#btnPolish').addEventListener('click', () => {
    if (syncMode() === 'compose') {
      runConversation('请润色我正在撰写的这封邮件正文，使其更清晰得体，输出润色后的完整正文。');
    } else {
      toast('「润色正文」需要在撰写/回复窗口中使用', true);
    }
  });
}

// ============================================================
// 模板
// ============================================================
const DEFAULT_TEMPLATES = [
  { name: '通用感谢', type: 'static', content: '您好，\n\n感谢您的邮件，相关信息已收到。我会尽快处理并回复您。\n\n祝好' },
  { name: '会议纪要', type: 'ai', content: '根据当前邮件内容，写一份结构化的会议纪要，包含：讨论要点、结论、待办事项（负责人+截止时间）。' },
  { name: '礼貌拒绝', type: 'ai', content: '根据当前邮件内容，写一封礼貌的婉拒回复，感谢对方并简要说明原因，保持合作关系。' },
  { name: '跟进催办', type: 'ai', content: '根据当前邮件内容，写一封礼貌的跟进邮件，询问事项进展，并提示原定时间。' }
];

function renderTemplates() {
  const list = $('#tplList');
  list.innerHTML = '';
  templates.forEach((t, idx) => {
    const div = document.createElement('div');
    div.className = 'tpl-item';
    div.innerHTML = `
      <div class="tpl-head">
        <span class="tpl-name">${esc(t.name)}</span>
        <span class="tpl-badge">${t.type === 'ai' ? 'AI 模板' : '静态模板'}</span>
      </div>
      <div class="tpl-desc">${esc(t.content)}</div>
      <div class="tpl-actions">
        <button class="apply">📥 应用</button>
        <button class="delete">🗑 删除</button>
      </div>`;
    div.querySelector('.apply').addEventListener('click', () => applyTemplate(idx));
    div.querySelector('.delete').addEventListener('click', () => {
      templates.splice(idx, 1);
      saveJson('kfo.templates', templates);
      renderTemplates();
      toast('模板已删除');
    });
    list.appendChild(div);
  });
}

async function applyTemplate(idx) {
  const t = templates[idx];
  if (!t) return;
  if (t.type === 'static') {
    insertOrReply(textToHtml(t.content));
    return;
  }
  // AI 模板：生成后插入
  toast('Kimi 正在生成模板内容…');
  try {
    const content = await callLLM([{ role: 'user', content: t.content }]);
    if (syncMode() === 'compose') {
      insertAtCursor(textToHtml(content));
    } else {
      // 阅读模式：显示在聊天里，用户可生成回复窗口
      const el = addMessage('ai', content);
      addActions(el, [
        { label: '📨 生成回复窗口', onClick: () => openReplyForm(content, false) },
        { label: '📋 复制', onClick: () => copyText(content) }
      ]);
      switchTab('assistant');
    }
  } catch (e) {
    toast(`生成失败：${e.message || e}`, true);
  }
}

function bindTemplates() {
  if (!templates) {
    templates = DEFAULT_TEMPLATES.slice();
    saveJson('kfo.templates', templates);
  }
  renderTemplates();
  $('#btnSaveTpl').addEventListener('click', () => {
    const name = $('#tplName').value.trim();
    const type = $('#tplType').value;
    const content = $('#tplContent').value.trim();
    if (!name || !content) return toast('请填写模板名称和内容', true);
    templates.push({ name, type, content });
    saveJson('kfo.templates', templates);
    $('#tplName').value = '';
    $('#tplContent').value = '';
    renderTemplates();
    toast('模板已保存');
  });
}

// ============================================================
// 签名
// ============================================================
function sigField(id) { return $(id).value.trim(); }

function buildSignature() {
  const d = {
    name: sigField('#sigName'),
    title: sigField('#sigTitle'),
    company: sigField('#sigCompany'),
    phone: sigField('#sigPhone'),
    email: sigField('#sigEmail'),
    site: sigField('#sigSite'),
    style: $('#sigStyle').value
  };
  if (!d.name) return null;
  const styles = {
    simple: { accent: '#111827', font: 'Arial, sans-serif', line: '#e5e7eb' },
    biz: { accent: '#1e3a8a', font: 'Georgia, serif', line: '#1e3a8a' },
    warm: { accent: '#c2410c', font: '"Trebuchet MS", sans-serif', line: '#fb923c' }
  };
  const s = styles[d.style] || styles.simple;
  const parts = [];
  if (d.phone) parts.push(`📞 ${esc(d.phone)}`);
  if (d.email) parts.push(`✉️ ${esc(d.email)}`);
  const contact = parts.join(' &nbsp;|&nbsp; ');
  return `
<table cellpadding="0" cellspacing="0" style="font-family:${s.font};font-size:13px;color:#374151;">
  <tr><td style="border-top:2px solid ${s.line};padding-top:10px;">
    <div style="font-size:15px;font-weight:700;color:${s.accent};">${esc(d.name)}</div>
    ${d.title || d.company ? `<div style="margin-top:2px;">${esc([d.title, d.company].filter(Boolean).join(' · '))}</div>` : ''}
    ${contact ? `<div style="margin-top:4px;color:#6b7280;">${contact}</div>` : ''}
    ${d.site ? `<div style="margin-top:2px;color:${s.accent};">${esc(d.site)}</div>` : ''}
  </td></tr>
</table>`;
}

function bindSignature() {
  ['#sigName', '#sigTitle', '#sigCompany', '#sigPhone', '#sigEmail', '#sigSite'].forEach(id => {
    $(id).addEventListener('input', () => { lastSignatureHtml = ''; });
  });
  $('#btnGenSig').addEventListener('click', () => {
    const html = buildSignature();
    if (!html) return toast('请至少填写姓名', true);
    lastSignatureHtml = html;
    $('#sigPreview').innerHTML = html;
  });
  $('#btnInsertSig').addEventListener('click', () => {
    const html = lastSignatureHtml || buildSignature();
    if (!html) return toast('请先填写姓名并生成预览', true);
    insertOrReply('<br><br>-- <br>' + html);
  });
}

// ============================================================
// 设置
// ============================================================
function bindSettings() {
  $('#setApiKey').value = settings.apiKey || '';
  $('#setModel').value = settings.model || '';
  $('#setBaseUrl').value = settings.baseUrl || '';
  $('#setPersona').value = settings.persona || '';
  $('#setTone').value = settings.tone || 'professional';
  $('#btnSaveSettings').addEventListener('click', () => {
    settings = {
      apiKey: $('#setApiKey').value.trim(),
      model: $('#setModel').value.trim(),
      baseUrl: $('#setBaseUrl').value.trim(),
      persona: $('#setPersona').value.trim(),
      tone: $('#setTone').value
    };
    saveJson('kfo.settings', settings);
    $('#settingsStatus').textContent = '✓ 设置已保存（仅保存在本机）';
    setTimeout(() => { $('#settingsStatus').textContent = ''; }, 2500);
  });
}

// ============================================================
// 页签与输入
// ============================================================
function switchTab(name) {
  document.querySelectorAll('.tab').forEach(b => b.classList.toggle('active', b.dataset.tab === name));
  document.querySelectorAll('.panel').forEach(p => p.classList.toggle('active', p.id === `panel-${name}`));
}

function bindTabs() {
  document.querySelectorAll('.tab').forEach(b => {
    b.addEventListener('click', () => switchTab(b.dataset.tab));
  });
}

function bindComposer() {
  const send = () => {
    const text = $('#chatInput').value.trim();
    if (!text) return;
    $('#chatInput').value = '';
    runConversation(text);
  };
  $('#btnSend').addEventListener('click', send);
  $('#chatInput').addEventListener('keydown', (e) => {
    if (e.key === 'Enter' && !e.shiftKey) { e.preventDefault(); send(); }
  });
}

// ============================================================
// 启动
// ============================================================
function registerItemChangedHandler() {
  if (itemChangedHandlerRegistered) return;
  if (!hasOfficeMailbox() || typeof Office.context.mailbox.addHandlerAsync !== 'function') return;
  if (!Office.EventType || !Office.EventType.ItemChanged) return;
  itemChangedHandlerRegistered = true;
  Office.context.mailbox.addHandlerAsync(Office.EventType.ItemChanged, () => {
    refreshContext().catch(() => {});
  });
}

let initialized = false;
let itemChangedHandlerRegistered = false;
let previewGreetingShown = false;
async function init() {
  if (initialized) {
    // Office.onReady 可能晚于预览兜底完成；上下文就绪后刷新当前邮件。
    if (hasOfficeMailbox()) {
      await refreshContext();
      registerItemChangedHandler();
    }
    return;
  }
  initialized = true;
  bindTabs();
  bindQuickActions();
  bindTemplates();
  bindSignature();
  bindSettings();
  bindComposer();
  await refreshContext();
  registerItemChangedHandler();
  if (state.mode === 'preview' && !previewGreetingShown) {
    previewGreetingShown = true;
    addMessage('ai', '👋 这是浏览器预览模式，Outlook 相关操作（插入正文、回复、创建会议）不可用。部署后请在 Outlook 中加载本插件。\n\n你仍可以试试快捷按钮和聊天（需要配置 API Key）。');
  } else {
    addMessage('ai', '👋 你好，我是 Kimi。可以点击上方快捷按钮，或直接告诉我你想怎么处理这封邮件。');
  }
}

function start() {
  if (typeof Office !== 'undefined' && typeof Office.onReady === 'function') {
    let officeReady = false;
    const fallbackTimer = setTimeout(() => {
      if (!officeReady && !initialized) init().catch(handleInitError);
    }, 4000);
    Office.onReady(() => {
      officeReady = true;
      clearTimeout(fallbackTimer);
      init().catch(handleInitError);
    });
  } else {
    init().catch(handleInitError);
  }
}

function handleInitError(error) {
  console.error('Kimi for Outlook 初始化失败', error);
  const badge = $('#modeBadge');
  if (badge) badge.textContent = '加载失败';
  const chat = $('#chat');
  if (chat && !chat.querySelector('.init-error')) {
    const message = document.createElement('div');
    message.className = 'msg ai error init-error';
    message.textContent = `⚠️ 加载失败：${error && error.message ? error.message : '请关闭后重新打开任务窗格'}`;
    chat.appendChild(message);
  }
}

if (document.readyState === 'loading') {
  window.addEventListener('DOMContentLoaded', start, { once: true });
} else {
  start();
}
