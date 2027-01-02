'use strict';

const $ = id => document.getElementById(id);
const params = new URLSearchParams(location.search);
const state = { loading: true, busy: false, error: '', path: '', documents: [], branches: [], revisions: [], checked: new Set(), generation: 0 };
let token = '';
let toastTimer;
let modalSubmit;

const icon = name => '<svg class="ico" aria-hidden="true"><use href="#i-' + name + '"/></svg>';
const escape = value => String(value ?? '').replace(/[&<>"']/g, char => ({'&':'&amp;', '<':'&lt;', '>':'&gt;', '"':'&quot;', "'":'&#39;'}[char]));
const label = value => typeof value === 'string' ? value : JSON.stringify(value) ?? '—';
const fileName = path => path.split(/[\\/]/).pop();
const cleanPath = path => String(path || '').replace(/^\\\\\\?\\UNC\\/i, '\\\\').replace(/^\\\\\?\\/, '');
const requestedPath = cleanPath(params.get('path'));
const locked = params.has('path');
const selected = () => state.revisions.find(revision => revision.rev_id === state.selected);
const dirty = () => ['modified', 'dirty', 'uncommitted', 'untracked'].includes(state.status?.diskState) || state.status?.dirty === true;
const head = () => state.status?.head ?? null;
const currentBranch = () => state.branch || state.status?.branch || '';
const get = (route, query) => request(route, { query });
const post = (route, body) => request(route, { body });
const webview = window.chrome && window.chrome.webview;
let savedCheckId = 0;

async function requireSaved(route) {
  const action = route === 'commit' ? '提交' : '恢复';
  if (!webview) {
    if (!window.confirm('请确认文档已在 Office 中保存，再继续' + action + '。')) throw new Error('已取消' + action + '。');
    return;
  }
  const id = ++savedCheckId;
  const result = await new Promise((resolve, reject) => {
    const cleanup = () => {
      clearTimeout(timer);
      webview.removeEventListener('message', onMessage);
    };
    const onMessage = ({data}) => {
      if (data?.type !== 'officegit:saved-result' || data.id !== id) return;
      cleanup();
      resolve(data);
    };
    const timer = setTimeout(() => {
      cleanup();
      reject(new Error('Office 保存状态校验超时，未执行' + action + '。请重试。'));
    }, 3000);
    try {
      webview.addEventListener('message', onMessage);
      webview.postMessage('officegit:check-saved:' + id);
    } catch {
      cleanup();
      reject(new Error('无法校验 Office 保存状态，未执行' + action + '。'));
    }
  });
  if (result.available !== true) throw new Error('无法校验 Office 保存状态，请激活此窗格对应的文档后重试。');
  if (result.saved !== true) throw new Error('文档有未保存修改，请先在 Office 中保存后再' + action + '。');
}

async function request(route, { query, body } = {}) {
  const url = '/api/' + route + (query ? '?' + new URLSearchParams(query) : '');
  const options = { cache: 'no-store', mode: 'same-origin', redirect: 'error' };
  if (body) {
    if (!token) throw new Error('未取得本机服务令牌，请刷新后重试。');
    Object.assign(options, { method: 'POST', headers: {'Content-Type':'application/json', 'X-OfficeGit-Token': token}, body: JSON.stringify(body) });
  }
  const response = await fetch(url, options);
  const payload = await response.json().catch(() => null);
  if (!response.ok || !payload || payload.ok === false) {
    throw new Error(payload?.error?.message || (typeof payload?.error === 'string' && payload.error) || payload?.message || '后端请求失败（HTTP ' + response.status + '）');
  }
  if (route === 'health') token = response.headers.get('X-OfficeGit-Token') || payload.token || payload.data?.token || '';
  return payload.data ?? payload;
}

function notify(message) {
  $('toast').textContent = message;
  $('toast').hidden = false;
  clearTimeout(toastTimer);
  toastTimer = setTimeout(() => { $('toast').hidden = true; }, 5500);
}

function resetHistory() {
  state.selected = state.open = '';
  state.checked.clear();
  state.detail = null;
  $('branchFilter').value = '';
  $('historySearch').value = '';
  $('kindFilter').value = 'all';
  closeComposer();
}

async function refresh(preferred = state.path) {
  const generation = ++state.generation;
  state.loading = true;
  state.error = '';
  state.working = null;
  state.workingLoading = false;
  state.workingError = '';
  render();
  try {
    const health = await get('health');
    const response = await get('documents');
    if (generation !== state.generation) return;
    state.workspace = health.workspace;
    const documents = Array.isArray(response) ? response : response.documents;
    if (!Array.isArray(documents) || documents.some(doc => typeof doc?.path !== 'string')) throw new Error('后端返回的文档列表格式不正确。');
    state.documents = documents.map(doc => ({...doc, path: cleanPath(doc.path)}));
    const target = locked ? requestedPath : preferred;
    const normalized = path => cleanPath(path).replace(/\\/g, '/').toLowerCase();
    const workspace = normalized(state.workspace || '').replace(/\/$/, '');
    const resolved = path => /^[a-z]:\/|^\//.test(normalized(path)) ? normalized(path) : workspace + '/' + normalized(path);
    const match = target && state.documents.find(doc => resolved(doc.path) === resolved(target));
    const path = match?.path || (locked ? '' : state.documents[0]?.path || '');
    if (state.path !== path) resetHistory();
    state.path = path;
    state.status = null;
    state.branches = [];
    state.revisions = [];
    state.branch = '';
    if (path) {
      const query = { path };
      const [status, branches, log] = await Promise.all([get('status', query), get('branches', query), get('log', query)]);
      if (generation !== state.generation) return;
      if (!Array.isArray(branches.branches) || !Array.isArray(log.revisions)) throw new Error('后端返回的分支或提交记录格式不正确。');
      state.status = status;
      state.branches = branches.branches;
      state.branch = branches.currentBranch;
      state.revisions = [...log.revisions].reverse().sort((left, right) => Number(right.timestamp) - Number(left.timestamp));
      const ids = new Set(state.revisions.map(revision => revision.rev_id));
      for (const id of state.checked) if (!ids.has(id)) state.checked.delete(id);
      if (!selected()) state.selected = head() || state.revisions[0]?.rev_id || '';
    }
  } catch (error) {
    if (generation !== state.generation) return;
    state.error = error.message;
  } finally {
    if (generation === state.generation) {
      state.loading = false;
      render();
      if (!state.error && state.path && $('changes').open) void loadWorking().catch(error => notify(error.message));
    }
  }
}

function option(value, text = value) { return '<option value="' + escape(value) + '">' + escape(text) + '</option>'; }
const actionButton = (action, text, glyph, extra = '') => '<button type="button" data-action="' + action + '" ' + extra + '>' + (glyph ? icon(glyph) : '') + '<span>' + escape(text) + '</span></button>';

function render() {
  const path = state.path;
  const statusText = state.loading ? '正在加载工作区…' : state.error ? '后端错误：' + state.error : !path ? (locked ? '当前宿主文档尚未登记。' : '请登记或选择一份 Office 文档。') : !head() ? '尚无提交，请提交初始版本。' : dirty() ? '有未提交改动' : state.status.diskState === 'clean' ? '与最新提交一致' : '磁盘状态：' + label(state.status.diskState);
  $('repoState').textContent = state.loading ? '连接中' : state.error ? '异常' : '本地仓库';
  $('statusText').textContent = statusText;
  $('commitStatus').classList.toggle('is-clean', !state.loading && !state.error && !!path && state.status.diskState === 'clean');
  const displayedPath = path || requestedPath;
  $('paneFile').innerHTML = locked ? option(displayedPath, fileName(displayedPath) || '当前宿主文档') : option('', '选择文档') + state.documents.map(doc => option(doc.path, fileName(doc.path))).join('');
  $('paneFile').value = displayedPath;
  $('paneFile').title = displayedPath;
  $('paneFile').disabled = locked || state.loading || state.busy || !state.documents.length;
  $('paneFile').setAttribute('aria-label', locked ? '当前宿主文档（已锁定）' : '切换文档');
  $('activeBranch').innerHTML = state.branches.map(item => option(item.name)).join('');
  $('activeBranch').value = currentBranch();
  $('activeBranch').disabled = state.loading || state.busy || !!state.error || !state.branches.length;
  const filter = $('branchFilter').value;
  const names = [...new Set([...state.branches.map(item => item.name), ...state.revisions.map(item => item.branch).filter(Boolean)])];
  $('branchFilter').innerHTML = option('', '全部分支') + names.map(name => option(name)).join('');
  $('branchFilter').value = names.includes(filter) ? filter : '';
  $('legend').innerHTML = [names.includes('main') ? 'main' : '', names.some(name => name !== 'main') ? '其他分支' : ''].filter(Boolean).map(name => '<span><i class="' + (name === 'main' ? 'lane-main' : 'lane-other') + '"></i>' + name + '</span>').join('');
  const remote = cleanPath(state.status?.remoteUrl);
  $('remoteTitle').textContent = remote ? '已关联远程仓库' : '尚未关联远程仓库';
  $('remoteDetail').textContent = remote || '选择本机同步目录';
  $('remoteDetail').title = remote || '';
  $('remoteButton').textContent = remote ? '更改' : '关联';
  renderWorking();
  renderHistory();
}

const CHANGE_LABELS = {
  value_change: '单元格值变更', formula_change: '公式变更', row_added: '新增行', row_deleted: '删除行',
  column_moved: '列移动', sheet_added: '新增工作表', sheet_deleted: '删除工作表',
  duplicate_key_warning: '重复主键警告', slide_added: '新增幻灯片', slide_deleted: '删除幻灯片',
  slide_moved: '幻灯片调序', notes_change: '备注修改', text_change: '文本变更', table_change: '表格变更',
  layout_move: '仅移动坐标', topology_change: '连接拓扑变更', shape_added: '新增图形', shape_deleted: '删除图形',
  page_added: '新增页面', page_deleted: '删除页面', byte_change: '文件内容变更', text_diff: '文本变更'
};

function formatChangeTitle(change) {
  const kind = CHANGE_LABELS[change.type] || change.type || '变更';
  const loc = [
    change.sheet && (change.after_cell || change.before_cell) ? change.sheet + '!' + (change.after_cell || change.before_cell) : change.sheet,
    change.page,
    change.slide_index ? '第 ' + change.slide_index + ' 页' : '',
    change.shape_name || (change.shape_id ? '图形 #' + change.shape_id : ''),
    change.connector_id ? '连接器 #' + change.connector_id : ''
  ].filter(Boolean).join(' · ');
  return loc ? kind + ' · ' + loc : kind;
}

function diffMarkup(diff) {
  if (!diff) return '<p class="empty-text">尚未读取语义差异。</p>';
  if (typeof diff.unsupported === 'string' && !Array.isArray(diff.changes)) {
    return '<p class="notice">' + escape(diff.unsupported) + '</p>';
  }
  if (!Array.isArray(diff.changes)) return '<pre class="api-json">' + escape(JSON.stringify(diff, null, 2)) + '</pre>';
  if (!diff.changes.length) return '<p class="empty-text">没有检测到语义差异。</p>';
  return '<ul class="delta-list">' + diff.changes.map(change => {
    const title = formatChangeTitle(change);
    const hasValues = change.before !== undefined || change.after !== undefined;
    const values = hasValues
      ? '<div class="delta-values"><span class="from">' + escape(label(change.before ?? '（无）')) + '</span><span aria-hidden="true">→</span><span class="to">' + escape(label(change.after ?? '（无）')) + '</span></div>'
      : '';
    return '<li><strong>' + escape(title) + '</strong>' + values + '</li>';
  }).join('') + '</ul>';
}

function renderWorking() {
  $('changeCount').textContent = Array.isArray(state.working?.changes) ? state.working.changes.length + ' 项' : '—';
  $('changeContent').innerHTML = state.workingError ? '<p class="error">' + escape(state.workingError) + '</p>' : state.workingLoading ? '正在加载当前改动…' : !head() ? '提交初始版本后可查看语义差异。' : diffMarkup(state.working);
}

async function loadWorking() {
  if (!state.path || !head() || state.loading || state.error) return;
  const generation = state.generation;
  state.workingLoading = true;
  renderWorking();
  try {
    const result = await get('working-diff', {path: state.path});
    if (generation === state.generation) { state.working = result; state.workingError = ''; }
    return result;
  } catch (error) {
    if (generation === state.generation) state.workingError = error.message;
    throw error;
  } finally {
    if (generation === state.generation) { state.workingLoading = false; renderWorking(); }
  }
}
$('changes').addEventListener('toggle', () => { if ($('changes').open) void loadWorking().catch(error => notify(error.message)); });

const parents = revision => Array.isArray(revision.parent) ? revision.parent : revision.parent ? [revision.parent] : [];
const date = timestamp => {
  const time = new Date(typeof timestamp === 'number' ? (timestamp < 1e12 ? timestamp * 1000 : timestamp) : timestamp);
  return timestamp && !Number.isNaN(time.getTime()) ? time.toLocaleString('zh-CN', {month:'2-digit', day:'2-digit', hour:'2-digit', minute:'2-digit', hour12:false}) : '';
};
const hash = revision => '<div class="hash-block"><div><small>快照 SHA-256</small><code>' + escape(revision.digest_sha256 || '后端未提供') + '</code></div></div>';

function renderHistory() {
  const filter = $('branchFilter').value;
  const query = $('historySearch').value.trim().toLowerCase();
  const kind = $('kindFilter').value;
  const rows = state.loading || state.error ? [] : state.revisions.filter(revision => (!filter || revision.branch === filter) && (kind === 'all' || (parents(revision).length > 1) === (kind === 'merge')) && [revision.message, revision.author, revision.rev_id, revision.digest_sha256].some(field => String(field ?? '').toLowerCase().includes(query)));
  $('commitList').innerHTML = rows.map(revision => {
    const id = revision.rev_id;
    const opened = state.open === id;
    const checked = state.checked.has(id);
    const title = revision.message || id;
    const tag = state.branches.filter(branch => branch.head === id).map(branch => '<span class="head-tag' + (branch.name === currentBranch() ? '' : ' feat') + '">' + escape(branch.name === currentBranch() ? 'HEAD → ' + branch.name : branch.name) + '</span>').join('');
    return '<li class="commit-item"><div class="commit-row' + (state.selected === id ? ' is-selected' : '') + (checked ? ' is-checked' : '') + '" data-graph-row="' + escape(id) + '">' +
      actionButton('expand-commit', '', 'chevron', 'class="row-expander" aria-label="展开语义差异" aria-expanded="' + opened + '" data-id="' + escape(id) + '"') +
      '<label class="row-check"><input type="checkbox" aria-label="选择 ' + escape(title) + '" data-id="' + escape(id) + '"' + (checked ? ' checked' : '') + '></label>' +
      actionButton('select-commit', '', '', 'class="graph-hit" aria-label="选择 ' + escape(title) + '" data-id="' + escape(id) + '"') +
      '<button type="button" class="commit-info" data-action="select-commit" data-id="' + escape(id) + '"><span class="commit-title"><strong>' + escape(title) + '</strong>' + tag + '</span><span class="commit-meta">' + escape(revision.author) + ' · <code>' + escape(id.slice(0,8)) + '</code> · <time>' + escape(date(revision.timestamp)) + '</time></span></button></div>' +
      (opened ? '<div class="row-detail"><div class="detail-heading"><strong>语义 Diff</strong><span>父提交：' + escape(parents(revision).map(p => p.slice(0, 8)).join(' · ') || '无') + '</span></div>' + (state.detail?.error ? '<p class="error">' + escape(state.detail.error) + '</p>' : state.detail?.result ? diffMarkup(state.detail.result) : state.detail?.initial ? '<p class="empty-text">初始提交没有父版本，无法做跨版本对比。</p>' : '正在加载语义差异…') + hash(revision) + '</div>' : '') + '</li>';
  }).join('');
  $('emptyResults').hidden = rows.length > 0;
  $('emptyMessage').textContent = state.loading ? '正在加载提交记录…' : state.error ? '无法加载提交记录，请刷新重试。' : !state.path ? '登记或选择文档后，提交记录将显示在这里。' : !state.revisions.length ? '暂无提交记录。' : '没有匹配的提交，请调整搜索或筛选条件。';
  $('historyToolbar').classList.toggle('has-checks', state.checked.size > 0);
  $('batchTools').inert = state.checked.size === 0;
  $('batchCount').textContent = '已选 ' + state.checked.size + ' 项';
  $('compareChecked').disabled = state.checked.size !== 2 || state.busy;
  requestAnimationFrame(drawGraph);
  updateControls();
}

function drawGraph() {
  const list = $('commitList');
  const bounds = list.getBoundingClientRect();
  const index = new Map(state.revisions.map(item => [item.rev_id, item]));
  const nodes = new Map([...list.querySelectorAll('[data-graph-row]')].map(row => {
    const revision = index.get(row.dataset.graphRow);
    const main = !revision.branch || revision.branch === 'main';
    return [revision.rev_id, { revision, x: main ? 12 : 29, y: row.getBoundingClientRect().top - bounds.top + row.offsetHeight / 2, color: main ? '#0F62FE' : '#8A3FFC' }];
  }));
  const edges = [], dots = [];
  for (const node of nodes.values()) {
    for (const parent of parents(node.revision)) {
      const end = nodes.get(parent);
      if (!end) continue;
      const middle = (node.y + end.y) / 2;
      edges.push('<path d="M ' + node.x + ' ' + node.y + ' C ' + node.x + ' ' + middle + ', ' + end.x + ' ' + middle + ', ' + end.x + ' ' + end.y + '" fill="none" stroke="' + node.color + '" stroke-width="2"/>');
    }
    dots.push('<circle cx="' + node.x + '" cy="' + node.y + '" r="' + (state.selected === node.revision.rev_id ? 5 : 4) + '" fill="' + node.color + '" stroke="white" stroke-width="1.5"/>');
  }
  $('graphLayer').setAttribute('height', list.offsetHeight);
  $('graphLayer').innerHTML = edges.concat(dots).join('');
}
new ResizeObserver(drawGraph).observe($('commitList'));

function actionAvailability() {
  const ready = !state.loading && !state.busy && !state.error;
  const doc = ready && !!state.path;
  const revision = doc && !!selected();
  return {
    refresh: !state.loading && !state.busy, add: ready && (!locked || (!!requestedPath && !state.path)), compose: doc && state.status?.diskState !== 'missing' && (!head() || dirty()),
    'compare-latest': doc && !!head(), 'compare-current': revision, preview: revision, restore: revision, 'save-copy': revision,
    'new-branch': doc && !!head(), 'switch-branch': doc && state.branches.length > 1, 'delete-branch': doc && removable().length > 0,
    associate: doc, push: doc && !!state.status?.remoteUrl, pull: doc && !!state.status?.remoteUrl, settings: !state.loading && !state.busy,
    'export-checked': doc && state.checked.size > 0
  };
}

function updateControls() {
  for (const [action, enabled] of Object.entries(actionAvailability())) {
    for (const button of document.querySelectorAll('[data-action="' + action + '"]')) button.disabled = !enabled;
  }
}

function closeComposer() {
  $('composer').hidden = true;
  $('commitCta').setAttribute('aria-expanded', 'false');
  $('composeError').hidden = true;
}

async function mutate(route, body, message, preferred) {
  if (state.busy || state.loading) throw new Error('另一项操作正在执行。');
  state.busy = true;
  updateControls();
  try {
    if (route === 'commit' || route === 'restore/apply') await requireSaved(route);
    const result = await post(route, body);
    if (message) notify(message);
    if (preferred !== false) await refresh(preferred);
    return result;
  } finally { state.busy = false; render(); }
}

function dialog(title, body, confirmLabel, submit) {
  $('modalTitle').textContent = title;
  $('modalBody').innerHTML = body + '<p class="error" id="dialogError" role="alert" hidden></p>';
  $('modalFooter').innerHTML = '<button type="button" class="pill tonal" data-action="close-dialog">' + (submit ? '取消' : '关闭') + '</button>' + (submit ? '<button type="submit" class="pill filled" id="dialogConfirm">' + escape(confirmLabel) + '</button>' : '');
  modalSubmit = submit;
  const closedBox = $('hostClosed');
  const confirmBtn = $('dialogConfirm');
  if (closedBox && confirmBtn) {
    confirmBtn.disabled = !closedBox.checked;
    closedBox.addEventListener('change', () => { confirmBtn.disabled = state.busy || !closedBox.checked; });
  }
  if (!$('modal').open) $('modal').showModal();
  $('modalBody').querySelector('input,select')?.focus();
}
$('modalForm').addEventListener('submit', async event => {
  event.preventDefault();
  const handler = modalSubmit;
  if (!handler || state.busy || $('hostClosed')?.checked === false) return;
  $('dialogConfirm').disabled = true;
  try {
    await handler();
    if (handler === modalSubmit) $('modal').close();
  } catch (error) {
    $('dialogError').textContent = error.message;
    $('dialogError').hidden = false;
    if ($('dialogConfirm')) $('dialogConfirm').disabled = $('hostClosed')?.checked === false;
  }
});
$('modal').addEventListener('cancel', event => { if (state.busy) event.preventDefault(); });

const field = (title, value = '') => '<label class="field">' + escape(title) + '<input id="modalValue" required value="' + escape(value) + '"></label>';
const closed = '<label class="field"><span><input id="hostClosed" type="checkbox" required> 我已关闭宿主中的此文档，并保存需要保留的修改</span></label>';
const input = () => { const value = $('modalValue').value.trim(); if (!value) throw new Error('请输入有效内容。'); return value; };
const removable = () => state.branches.filter(branch => branch.name !== 'main' && branch.name !== currentBranch());
const revisionSummary = revision => '<p class="modal-lead">' + escape(revision.message) + ' · ' + escape(revision.branch) + ' · ' + escape(revision.author) + ' · ' + escape(date(revision.timestamp)) + '</p>' + hash(revision);

async function compareWorking(revisionId) {
  const path = state.path;
  const generation = state.generation;
  if (revisionId !== head()) {
    const status = await get('status', {path});
    if (!status.head || status.diskState !== 'clean') throw new Error('后端只能直接对比最新提交与当前稿。当前稿与分支最新提交一致时，才可用版本对比查看旧版与当前稿的差异。');
    const result = await get('diff', {path, from: revisionId, to: status.head});
    if (generation === state.generation) dialog('对比当前稿', diffMarkup(result));
  } else {
    const result = await loadWorking();
    if (generation === state.generation && result) dialog('对比最新提交', diffMarkup(result));
  }
}

async function compareBatch() {
  const picks = state.revisions.filter(revision => state.checked.has(revision.rev_id));
  if (picks.length !== 2) return;
  const generation = state.generation;
  const result = await get('diff', {path: state.path, from: picks[1].rev_id, to: picks[0].rev_id});
  if (generation === state.generation) dialog('对比所选 2 版', diffMarkup(result));
}

async function expand(id) {
  if (state.open === id) { state.open = ''; state.detail = null; renderHistory(); return; }
  state.open = id;
  state.selected = id;
  const detail = state.detail = {};
  const revision = selected();
  const parent = parents(revision)[0];
  if (!parent) detail.initial = true;
  renderHistory();
  if (!parent) return;
  try { detail.result = await get('diff', {path: state.path, from: parent, to: id}); }
  catch (error) { detail.error = error.message; }
  if (state.detail === detail) renderHistory();
}

async function restore() {
  const revision = selected();
  const path = state.path;
  const data = {path, rev: revision.rev_id};
  const preview = await mutate('restore/preview', data, '', false);
  if (!preview.previewId) throw new Error('后端未返回恢复预览编号。');
  const binding = preview.binding || {};
  dialog('安全恢复预览', '<p class="notice">恢复会替换磁盘工作稿。后端会核验预览是否仍有效，并保留原稿备份。</p>' + revisionSummary(revision) + '<p>工作稿 SHA-256：<code>' + escape(binding.expectedDigest ?? '不可用') + '</code></p>' + closed, '执行恢复', () => mutate('restore/apply', {...data, previewId: preview.previewId, assumeClosed: $('hostClosed').checked}, '恢复完成，原稿备份已保留。'));
}

function exportRevision(revisions) {
  const path = state.path;
  dialog('导出旧版', (revisions.length === 1 ? revisionSummary(revisions[0]) : '<label class="field">选择要导出的版本<select id="exportRevision">' + revisions.map(revision => option(revision.rev_id, revision.message)).join('') + '</select></label>') + field('另存为：工作区相对路径或绝对路径'), '导出', async () => {
    const output = await mutate('export', {path, rev: $('exportRevision')?.value || revisions[0].rev_id, out: input()}, '', false);
    notify('已导出：' + cleanPath(output.path));
  });
}

function switchBranch(name = '') {
  $('activeBranch').value = currentBranch();
  const choices = state.branches.filter(branch => branch.name !== currentBranch());
  if (!choices.length) return;
  const path = state.path;
  dialog('切换分支', '<p class="notice">切换可能替换磁盘文档；后端会检查未提交改动。</p><label class="field">目标分支<select id="modalValue">' + choices.map(branch => option(branch.name)).join('') + '</select></label>' + closed, '确认切换', async () => { await mutate('branch/switch', {path, name: input(), assumeClosed: $('hostClosed').checked}, '已切换分支。'); resetHistory(); render(); });
  if (choices.some(branch => branch.name === name)) $('modalValue').value = name;
}

function remoteSync(route, title) {
  const path = state.path;
  dialog(title, '<p class="notice">' + escape(title) + '：' + escape(state.status.remoteUrl) + '</p>', '确认' + title, () => mutate('remote/' + route, {path}, title + '完成。'));
}

const actions = {
  refresh: () => { resetHistory(); return refresh(); },
  add: () => dialog('登记新文档', field('Office 文档路径（工作区相对路径或绝对路径）', state.path ? '' : requestedPath), '登记文档', async () => {
    const path = locked ? requestedPath : cleanPath(input());
    const result = await mutate('add', {path}, '文档已登记。', false);
    await refresh(result.path || path);
  }),
  compose: () => { $('composer').hidden = false; $('commitCta').setAttribute('aria-expanded', 'true'); $('commitMessage').focus(); },
  'cancel-compose': closeComposer,
  'compare-latest': () => compareWorking(head()),
  'compare-current': () => compareWorking(state.selected),
  'new-branch': () => dialog('新建本地分支', field('分支名称'), '创建', () => mutate('branch/create', {path: state.path, name: input()}, '分支已创建。')),
  'switch-branch': switchBranch,
  'delete-branch': () => dialog('删除本地分支', '<p class="notice">只删除分支引用，不能删除 main 或当前分支。</p><label class="field">分支<select id="modalValue">' + removable().map(branch => option(branch.name)).join('') + '</select></label>', '删除分支', () => mutate('branch/delete', {path: state.path, name: input()}, '分支引用已删除。')),
  preview: async () => {
    const revision = selected();
    const generation = state.generation;
    const parent = parents(revision)[0];
    let content = '<p class="empty-text">初始提交没有父版本；如需查看原件，请导出快照。</p>';
    if (parent) {
      try { content = diffMarkup(await get('diff', {path: state.path, from: parent, to: revision.rev_id})); }
      catch (error) { content = '<p class="error">' + escape(error.message) + '</p>'; }
    }
    if (generation !== state.generation || selected() !== revision) return;
    dialog('版本预览 · ' + revision.rev_id.slice(0,8), revisionSummary(revision) + content + '<p>' + actionButton('save-copy', '导出快照', 'file', 'class="pill tonal"') + '</p>', '安全恢复…', restore);
  },
  restore,
  'save-copy': () => exportRevision([selected()]),
  'export-checked': () => exportRevision(state.revisions.filter(revision => state.checked.has(revision.rev_id))),
  associate: () => dialog('关联远程仓库', field('本机同步目录', state.status?.remoteUrl || ''), '保存关联', () => mutate('remote/set', {path: state.path, url: input()}, '远程仓库已关联。')),
  push: () => remoteSync('push', '推送'),
  pull: () => remoteSync('pull', '拉取'),
  settings: () => dialog('连接设置', '<p>当前工作区：' + escape(cleanPath(state.workspace) || '尚未连接') + '</p><p>连接配置由本机 OfficeGit 服务启动参数决定。</p>', '重新连接', () => refresh()),
  'select-commit': id => { state.selected = id; renderHistory(); },
  'expand-commit': expand,
  'compare-checked': compareBatch,
  'clear-checks': () => { state.checked.clear(); renderHistory(); },
  filters: () => { $('extraFilters').hidden = !$('extraFilters').hidden; $('filterButton').setAttribute('aria-expanded', String(!$('extraFilters').hidden)); },
  'reset-filters': () => { $('branchFilter').value = ''; $('historySearch').value = ''; $('kindFilter').value = 'all'; renderHistory(); },
  'close-dialog': () => { if (!state.busy) $('modal').close(); }
};

$('composer').addEventListener('submit', async event => {
  event.preventDefault();
  if (state.busy || state.loading) return;
  const message = $('commitMessage').value.trim();
  if (!message) { $('composeError').textContent = '请填写提交说明。'; $('composeError').hidden = false; return; }
  $('saveCommit').disabled = true;
  try {
    await mutate('commit', {path: state.path, message, expectedHead: head()}, '版本已提交。');
    $('commitMessage').value = '';
    closeComposer();
    state.selected = head();
    renderHistory();
  } catch (error) {
    $('composeError').textContent = error.message;
    $('composeError').hidden = false;
  } finally { $('saveCommit').disabled = false; }
});

async function runAction(name, id) {
  try { await actions[name](id); return true; }
  catch (error) { notify(error.message); return false; }
}

const ribbonActions = new Set(['compose', 'refresh', 'compare-latest', 'new-branch', 'switch-branch', 'delete-branch', 'preview', 'save-copy', 'restore', 'associate', 'push', 'pull', 'settings']);
window.officeGitRibbonAction = async actionName => {
  if (!ribbonActions.has(actionName)) return false;
  if (!actionAvailability()[actionName] || $('modal').open) {
    notify($('modal').open ? '请先完成或关闭当前对话框。' : '当前状态下无法执行此操作。');
    return false;
  }
  return runAction(actionName);
};

document.addEventListener('click', event => {
  const control = event.target.closest('[data-action]');
  if (!control || control.disabled) return;
  if (!Object.hasOwn(actions, control.dataset.action) || actionAvailability()[control.dataset.action] === false) return;
  void runAction(control.dataset.action, control.dataset.id);
});
$('paneFile').addEventListener('change', event => { if (!locked && !event.target.disabled && event.target.value) void refresh(event.target.value); else event.target.value = state.path || requestedPath; });
$('activeBranch').addEventListener('change', event => switchBranch(event.target.value));
$('branchFilter').addEventListener('change', renderHistory);
$('kindFilter').addEventListener('change', renderHistory);
$('historySearch').addEventListener('input', renderHistory);
$('commitList').addEventListener('change', event => {
  if (event.target.type !== 'checkbox') return;
  const id = event.target.dataset.id;
  if (event.target.checked && state.checked.size === 2) { event.target.checked = false; notify('最多选择 2 条提交。'); return; }
  if (event.target.checked) state.checked.add(id); else state.checked.delete(id);
  renderHistory();
  [...$('commitList').querySelectorAll('input')].find(box => box.dataset.id === id)?.focus();
});
void refresh();
