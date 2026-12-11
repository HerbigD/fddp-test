const $ = id => document.getElementById(id);
const text = value => value == null ? '—' : typeof value === 'object' ? JSON.stringify(value, null, 2) : String(value);
function node(tag, content, className) {
  const result = document.createElement(tag);
  if (content != null) result.textContent = content;
  if (className) result.className = className;
  return result;
}
function options(select, items, preferred) {
  select.replaceChildren(...items.map(([value, label]) => new Option(label, value)));
  if (items.some(([value]) => value === preferred)) select.value = preferred;
}
function button(label, action, className) {
  const result = node('button', label, className);
  result.type = 'button';
  result.onclick = action;
  return result;
}
function notify(message, error = false, detail = false) {
  const target = $(detail ? 'detailNotice' : 'notice');
  target.textContent = message;
  target.hidden = !message;
  target.classList.toggle('error', error);
}
function action(control, operation, detail = false) {
  return async () => {
    if (control.disabled) return;
    control.disabled = true;
    notify('', false, detail);
    try { await operation(); }
    catch (error) { notify(error.message, true, detail); }
    finally { control.disabled = false; }
  };
}
async function api(path, options) {
  const response = await fetch('/api' + path, options);
  const data = await response.json();
  if (!response.ok) throw new Error(typeof data.detail === 'string' ? data.detail : '操作失败，请检查输入');
  return data;
}
const sheets = {};
let selectedRound = Math.min(999, Math.max(1, Number(localStorage.getItem('fddpTestRound')) || 1));
let maxRound = Math.max(selectedRound, Math.min(999, Number(localStorage.getItem('fddpMaxRound')) || 1));
let importRevision = 0;
for (const kind of ['model', 'label']) {
  const file = $(kind + 'File');
  const sheet = $(kind + 'Sheet');
  const key = $(kind + 'Key');
  function updateColumns() {
    $('mapping').hidden = true;
    const selected = sheets[kind]?.find(item => item.name === sheet.value);
    if (selected?.error) notify(selected.error, true);
    const columns = selected?.columns.filter(name => name && (kind !== 'model' || name !== '识别结果')) ?? [];
    const preferred = (kind === 'model' ? ['文件名', 'FILE_NAME', '任务 ID', 'TASK_ID'] : ['INV_UUID', '文件名'])
      .find(name => columns.includes(name));
    options(key, columns.map(name => [name, name]), preferred);
    key.disabled = !columns.length;
  }
  sheet.onchange = updateColumns;
  file.onchange = action(file, async () => {
    options(sheet, []);
    options(key, []);
    sheet.disabled = key.disabled = true;
    const filename = $(kind + 'Filename');
    filename.textContent = file.files[0]?.name ?? (kind === 'model' ? '选择 .xlsx 或 .json 文件' : '选择 .xlsx 文件');
    $('mapping').hidden = true;
    if (!file.files.length) return;
    const form = new FormData();
    const selectedFile = file.files[0];
    form.append('file', selectedFile);
    const inspected = await api('/inspect', {method: 'POST', body: form});
    if (file.files[0] !== selectedFile) return;
    sheets[kind] = inspected;
    const preferred = kind === 'model'
      ? sheets[kind].find(item => item.production)?.name
      : sheets[kind].find(item => item.columns.includes('INV_UUID'))?.name;
    options(sheet, sheets[kind].map(item => [item.name, item.name]), preferred);
    sheet.disabled = !sheets[kind].length;
    updateColumns();
  });
}
for (const id of ['modelKey', 'labelKey', 'mode', 'duplicates']) {
  $(id).onchange = () => { $('mapping').hidden = true; };
}
const rules = [['text','文本'],['strict','严格文本'],['amount','金额'],['date','日期'],
  ['currency','币种'],['boolean','布尔'],['list','列表']];
let mappingInputs = [];
function evaluate(preview) {
  const config = Object.fromEntries(['modelSheet','labelSheet','modelKey','labelKey','mode','duplicates']
    .map(id => [id, $(id).value]));
  config.round = selectedRound;
  config.scope = {kind: $('importKind').value, code: $('importCode').value.trim()};
  if (!preview && !config.scope.code) {
    $('importCode').focus();
    throw new Error('请输入' + codeLabel(config.scope.kind));
  }
  if (!config.scope.code) delete config.scope;
  config.mappings = Object.fromEntries(mappingInputs.filter(item => item.field.value)
    .map(item => [item.column, {field: item.field.value.trim(), type: item.rule.value}]));
  const form = new FormData();
  for (const kind of ['model', 'label']) {
    const file = $(kind + 'File').files[0];
    if (!file || !config[kind + 'Key']) throw new Error('请选择生产任务文件、标注 Excel 和关联列');
    form.append(kind, file);
  }
  form.append('settings', JSON.stringify(config));
  form.append('preview', String(preview));
  return api('/evaluate', {method: 'POST', body: form});
}
$('preview').onclick = action($('preview'), async () => {
  $('mapping').hidden = true;
  mappingInputs = [];
  const revision = importRevision;
  const data = await evaluate(true);
  if (revision !== importRevision) return;
  $('coverage').textContent = `已匹配 ${data.matched} / ${data.labels} 条标注 · ${data.models} 个生产关联值 · ${data.errors} 条识别结果无效 · 跳过 ${data.duplicates} 条重复任务`;
  const amountFields = new Set(data.amountFields);
  const fields = new Map(data.fields.map(field => [field.toLowerCase(), field]));
  const suggestion = node('datalist');
  suggestion.id = 'modelFields';
  for (const field of data.fields) suggestion.append(new Option(field));
  $('mappingRows').replaceChildren(suggestion);
  for (const column of data.columns) {
    const row = node('div', null, 'mapping-row');
    const field = node('input');
    field.setAttribute('list', suggestion.id);
    field.setAttribute('aria-label', column + ' 对应模型字段');
    field.placeholder = '留空则跳过';
    field.value = fields.get(column.toLowerCase()) ?? '';
    const rule = node('select');
    rule.setAttribute('aria-label', column + ' 的比较规则');
    let type = 'text';
    if (/日期|date$/i.test(column + field.value)) type = 'date';
    if (/币种|currency$/i.test(column + field.value)) type = 'currency';
    options(rule, rules, type);
    function updateAmountRule() {
      const forced = amountFields.has(column.toLowerCase()) ||
        amountFields.has(field.value.trim().toLowerCase());
      if (forced) rule.value = 'amount';
      else if (rule.disabled) rule.value = type;
      rule.disabled = forced;
    }
    field.oninput = updateAmountRule;
    updateAmountRule();
    row.append(node('strong', column), field, rule);
    $('mappingRows').append(row);
    mappingInputs.push({column, field, rule});
  }
  $('mapping').hidden = false;
  $('mapping').scrollIntoView({block: 'nearest'});
});
const queue = $('queuedOriginals');
function updateQueue() {
  const files = [...queue.files];
  $('queueStatus').textContent = files.length
    ? `已选 ${files.length} 份原件，生成评测时上传` : '可在生成评测前选择原件';
  $('queueFiles').replaceChildren(...files.map(file => node('li', file.name)));
  $('queueFiles').hidden = $('clearQueue').hidden = !files.length;
}
queue.onchange = updateQueue;
$('clearQueue').onclick = () => { queue.value = ''; updateQueue(); };
async function uploadOriginals(runId, files, documentId = null, progress = () => {}) {
  const summary = {saved: [], issues: []};
  for (let start = 0; start < files.length; start += 8) {
    const batch = files.slice(start, start + 8);
    progress(start, files.length);
    const form = new FormData();
    for (const file of batch) form.append('files', file);
    if (documentId != null) form.append('document', String(documentId));
    try {
      const result = await api(`/runs/${runId}/originals`, {method:'POST',body:form});
      summary.saved.push(...result.saved);
      summary.issues.push(...result.issues);
    } catch (error) {
      summary.issues.push(...batch.map(file => `${file.name}：${error.message}`));
    }
  }
  return summary;
}
function reportUpload(result, detail = false) {
  notify([`已关联 ${result.saved.length} 份原件`, ...result.issues].join('\n'), Boolean(result.issues.length), detail);
}
function resetImport() {
  importRevision++;
  for (const kind of ['model', 'label']) {
    delete sheets[kind];
    $(kind + 'File').value = '';
    $(kind + 'Filename').textContent = kind === 'model' ? '选择 .xlsx 或 .json 文件' : '选择 .xlsx 文件';
    for (const suffix of ['Sheet', 'Key']) {
      const control = $(kind + suffix);
      options(control, []);
      control.disabled = true;
    }
  }
  $('importCode').value = '';
  $('mode').selectedIndex = $('duplicates').selectedIndex = 0;
  queue.value = '';
  updateQueue();
  mappingInputs = [];
  $('mappingRows').replaceChildren();
  $('mapping').hidden = true;
  $('vimImportStatus').hidden = true;
}

let activeImports = 0;
function lockRound(locked) {
  activeImports += locked ? 1 : -1;
  $('testRound').disabled = activeImports > 0;
  $('addRound').disabled = activeImports > 0 || maxRound >= 999;
}

$('evaluate').onclick = action($('evaluate'), async () => {
  const files = [...queue.files];
  const progress = $('uploadProgress');
  lockRound(true);
  try {
    const result = await evaluate(false);
    resetImport();
    await history(result.id);
    let uploaded;
    if (files.length) {
      progress.hidden = false;
      uploaded = await uploadOriginals(result.id, files, null, (count, total) => {
        progress.textContent = `正在上传并转换 PDF · 已处理 ${count} / ${total} 份`;
      });
    }
    await openRun(result.id);
    if (uploaded) reportUpload(uploaded);
  } finally {
    progress.hidden = true;
    lockRound(false);
  }
});

let current, tab = 'cell', page = 0, selectedDoc;
let openSequence = 0;
const pageSize = 30;
const markFor = cell => current.marks[cell.id] ?? {};
const isReviewed = cell => Object.hasOwn(current.marks, cell.id);
const isUnreviewedWrong = cell => !cell.correct && !isReviewed(cell);
const pendingBusiness = cell => markFor(cell).verdict === 'pending_business';
const finalCorrect = cell => markFor(cell).verdict === 'auto' || !markFor(cell).verdict
  ? cell.correct : markFor(cell).verdict === 'correct';
const percent = (numerator, denominator) => denominator ? (100 * numerator / denominator).toFixed(1) + '%' : '—';
const modelName = doc => doc.model?.filename || doc.label;
let runList = [];
const codeLabel = kind => kind === 'domestic' ? '业务类型' : '公司编号';
const scopeLabel = scope => scope ? (scope.kind === 'domestic' ? '国内业务' : '海外公司') +
  ' · ' + scope.code : '待归类';
const runKind = run => run.scope?.kind ?? 'legacy';
function updateImportKind(reset = false) {
  const kind = $('importKind').value;
  $('importCodeLabel').textContent = codeLabel(kind);
  $('importCode').placeholder = kind === 'domestic' ? '例如 境外发票' : '例如 US20';
  if (reset) $('importCode').value = '';
  $('knownCodes').replaceChildren(...[...new Set(runList.filter(run => runKind(run) === kind)
    .map(run => run.scope.code))].map(code => new Option(code)));
}
$('importKind').onchange = () => updateImportKind(true);
$('editKind').onchange = () => {
  $('editCodeLabel').textContent = codeLabel($('editKind').value);
  $('editCode').value = '';
};
function updateReviewChoices(code, id) {
  const kind = $('reviewKind').value;
  const scoped = runList.filter(run => runKind(run) === kind);
  const codes = [...new Set(scoped.map(run => run.scope?.code ?? ''))];
  $('reviewCodeLabel').textContent = kind === 'legacy' ? '归属' : codeLabel(kind);
  $('reviewCode').disabled = !codes.length;
  options($('reviewCode'), codes.map(value => [value, value || '待归类']), code);
  const choices = scoped.filter(run => (run.scope?.code ?? '') === $('reviewCode').value);
  options($('history'), choices.map(run => [run.id, run.name]), id);
  $('history').disabled = !choices.length;
}
async function history(value) {
  const allRuns = await api('/runs');
  maxRound = Math.max(maxRound, ...allRuns.map(run => run.round ?? 1));
  refreshRounds();
  runList = allRuns.filter(run => (run.round ?? 1) === selectedRound);
  const selected = runList.find(run => run.id === value) ?? runList[0];
  if (selected) {
    $('reviewKind').value = runKind(selected);
    $('reviewKind').dispatchEvent(new Event('picker-sync'));
  }
  updateReviewChoices(selected?.scope?.code, selected?.id);
  options($('uploadRun'), runList.map(run => [run.id, `${scopeLabel(run.scope)} · ${run.name}`]), value);
  $('batch').disabled = !runList.length;
  updateImportKind();
}
async function openRun(id) {
  const sequence = ++openSequence;
  const result = await api('/runs/' + id);
  if (sequence !== openSequence) return;
  if ($('detail').open) $('detail').close();
  $('compareValues').replaceChildren();
  batchSelected.clear();
  current = result;
  $('history').value = id;
  selectView(workspaceMode);
  $('emptyReview').hidden = true;
  $('reviewContent').hidden = workspaceMode === 'issues';
  $('runName').textContent = `第 ${current.round ?? 1} 轮 · ${scopeLabel(current.scope)} · ${current.name}`;
  $('scopeEditor').open = false;
  $('editKind').value = current.scope?.kind ?? 'overseas';
  $('editCodeLabel').textContent = codeLabel($('editKind').value);
  $('editCode').value = current.scope?.code ?? '';
  $('search').value = '';
  $('filter').value = 'all';
  $('filter').dispatchEvent(new Event('picker-sync'));
  options($('fileFilter'), [['', '全部文件'], ...current.documents.filter(doc => doc.model).map(doc =>
    [String(doc.id), modelName(doc)])]);
  const fields = new Map(current.cells.filter(cell => current.documents[cell.document].model).map(cell => [cell.column, cell.column === cell.field
    ? cell.field : `${cell.column} → ${cell.field}`]));
  options($('fieldFilter'), [['', '全部字段'], ...fields]);
  setTab('cell');
  if (workspaceMode === 'issues') await loadIssues();
}
async function openSelectedRun() {
  const id = $('history').value;
  if (id) {
    await openRun(id);
  } else {
    ++openSequence;
    current = null;
    $('runName').textContent = '';
    selectView(workspaceMode);
  }
}
$('history').onchange = action($('history'), openSelectedRun);
$('reviewKind').onchange = action($('reviewKind'), async () => {
  updateReviewChoices();
  await openSelectedRun();
});
$('reviewCode').onchange = action($('reviewCode'), async () => {
  updateReviewChoices($('reviewCode').value);
  await openSelectedRun();
});
const saveScope = action($('saveScope'), async () => {
  const id = current.id;
  await api(`/runs/${id}/scope`, {
    method: 'PUT', headers: {'Content-Type': 'application/json'},
    body: JSON.stringify({kind: $('editKind').value, code: $('editCode').value})
  });
  await history(id);
  await openRun(id);
  notify('已保存评测归属');
});
$('scopeForm').onsubmit = event => { event.preventDefault(); void saveScope(); };
let workspaceMode = 'review';
function selectView(view) {
  const workspace = view !== 'import';
  if (workspace) workspaceMode = view;
  const review = view === 'review';
  const title = review ? '人工校验' : workspace ? '问题记录' : '导入评测数据';
  $('breadcrumb').textContent = title;
  $('workspaceTitle').textContent = title;
  $('setup').hidden = workspace;
  $('workspace').hidden = !workspace;
  $('issuePanel').hidden = view !== 'issues' || !current;
  for (const [id, active] of [['importNav', !workspace], ['reviewNav', review], ['issuesNav', view === 'issues']]) {
    if (active) $(id).setAttribute('aria-current', 'page');
    else $(id).removeAttribute('aria-current');
  }
  if (workspace) {
    $('emptyReview').hidden = Boolean(current);
    $('reviewContent').hidden = !current || !review;
    $('exportActions').hidden = !current || !review;
    $('exportVim').hidden = current?.scope?.kind !== 'overseas';
    if (current) $('exportReport').href = '/api/runs/' + current.id + '/report';

  }
  notify('');
}
$('importNav').onclick = $('goImport').onclick = () => {
  ++openSequence;
  workspaceMode = 'review';
  selectView('import');
};
$('reviewNav').onclick = action($('reviewNav'), async () => {
  workspaceMode = 'review';
  if (!current && $('history').value) await openRun($('history').value);
  else selectView('review');
});
function setTab(value) {
  tab = value;
  page = 0;
  render();
}
for (const name of ['cell','field','doc']) $(name + 'Tab').onclick = () => setTab(name);
const refreshFilters = () => { page = 0; render(); };
$('search').oninput = refreshFilters;
for (const id of ['filter', 'fileFilter', 'fieldFilter']) $(id).onchange = refreshFilters;
$('clearReviewFilters').onclick = () => {
  for (const id of ['search', 'fileFilter', 'fieldFilter']) $(id).value = '';
  $('filter').value = 'all';
  $('filter').dispatchEvent(new Event('picker-sync'));
  refreshFilters();
};
$('prev').onclick = () => { page--; render(); };
$('next').onclick = () => { page++; render(); };
function specialTicketControl(doc) {
  const runId = current.id;
  const saved = current.specialTickets[doc.id];
  const form = node('form', null, 'ticket-control');
  const kind = node('select');
  kind.setAttribute('aria-label', modelName(doc) + '：标记为特殊票据');
  options(kind, [['','标记为特殊票据'], ['business_rule','特殊业务规则'],
    ['minority_language','小语种'], ['handwritten','手写'], ['other','其他']], saved?.kind || '');
  const note = node('textarea');
  note.rows = 2;
  note.maxLength = 500;
  note.placeholder = '填写其他类型的说明';
  note.setAttribute('aria-label', '其他特殊票据说明');
  note.value = saved?.note ?? '';
  const save = node('button', '保存标记');
  function update() {
    note.hidden = kind.value !== 'other';
    note.required = !note.hidden;
    save.hidden = kind.value === (saved?.kind || '') &&
      (note.hidden || note.value.trim() === saved?.note);
    save.textContent = kind.value ? '保存标记' : '取消标记';
  }
  kind.onchange = () => {
    update();
    if (!note.hidden && !note.value) note.focus();
  };
  note.oninput = update;
  const persist = action(save, async () => {
    const result = await api(`/runs/${runId}/special-tickets/${doc.id}`, {
      method: 'PUT', headers: {'Content-Type':'application/json'},
      body: JSON.stringify({kind: kind.value || null, note: note.value})
    });
    if (current?.id !== runId) return;
    if (result) current.specialTickets[doc.id] = result;
    else delete current.specialTickets[doc.id];
    render();
    notify(result ? '已保存特殊票据标记' : '已取消特殊票据标记');
  });
  form.onsubmit = event => { event.preventDefault(); void persist(); };
  form.append(kind, note, save);
  update();
  return form;
}

const batchSelected = new Map();
const batchCheckboxRecords = new WeakMap();
const batchEligible = cell => !pendingBusiness(cell) && !finalCorrect(cell);
const batchColumn = () => batchSelected.values().next().value?.column;

function batchCheckbox(cell) {
  const input = node('input');
  input.type = 'checkbox';
  input.dataset.batchCell = cell.id;
  const run = current;
  batchCheckboxRecords.set(input, {run, cell});
  input.setAttribute('aria-label', `选择 ${cell.column} 批量标记`);
  input.onchange = () => {
    if (current !== run) return;
    if (input.checked) batchSelected.set(cell.id, cell);
    else batchSelected.delete(cell.id);
    render();
  };
  return input;
}

function syncBatchCheckboxes(root) {
  const column = batchColumn();
  for (const input of root.querySelectorAll('[data-batch-cell]')) {
    const record = batchCheckboxRecords.get(input);
    if (!record || record.run !== current) {
      input.checked = false;
      input.disabled = true;
      continue;
    }
    const {cell} = record;
    input.checked = batchSelected.has(cell.id);
    input.disabled = !batchEligible(cell) || (column !== undefined && column !== cell.column);
  }
}

function syncBatchSelection(visibleCells) {
  for (const [id, cell] of batchSelected) {
    if (!batchEligible(cell)) batchSelected.delete(id);
  }
  const column = batchColumn();
  $('batchSelection').hidden = tab !== 'cell' || !batchSelected.size;
  $('batchCount').textContent = `已选 ${batchSelected.size} 条 · ${column ?? ''}`;
  syncBatchCheckboxes(document);
  const header = $('batchPage');
  if (!header) return;
  const eligible = visibleCells.filter(cell => batchEligible(cell) && (!column || cell.column === column));
  const fields = new Set(eligible.map(cell => cell.column));
  header.disabled = fields.size !== 1;
  header.title = fields.size > 1 ? '请先筛选或选择一个字段' : '全选当前页';
  const count = eligible.filter(cell => batchSelected.has(cell.id)).length;
  header.checked = eligible.length > 0 && count === eligible.length;
  header.indeterminate = count > 0 && !header.checked;
  header.onchange = () => {
    for (const cell of eligible) {
      if (header.checked) batchSelected.set(cell.id, cell);
      else batchSelected.delete(cell.id);
    }
    render();
  };
}

$('batchClear').onclick = () => { batchSelected.clear(); render(); };
let batchVerdict;
let batchVerdictLabel;
for (const [id, verdict, label] of [
  ['batchOpen', 'pending_business', '待业务确认'],
  ['batchCorrect', 'correct', '人工正确'],
  ['batchIncorrect', 'incorrect', '错误'],
]) {
  $(id).onclick = () => {
    batchVerdict = verdict;
    batchVerdictLabel = label;
    $('batchTitle').textContent = `批量标记为${label}`;
    $('batchSummary').textContent = `将 ${batchSelected.size} 条 ${batchColumn()} 记录标记为${label}。`;
    $('batchNote').value = $('batchError').textContent = '';
    $('batchDialog').showModal();
  };
}
$('batchCancel').onclick = () => $('batchDialog').close();
$('batchDialog').oncancel = event => {
  if ($('batchApply').disabled) event.preventDefault();
};
$('batchApply').onclick = async () => {
  const run = current;
  const ids = [...batchSelected.keys()];
  $('batchApply').disabled = $('batchCancel').disabled = true;
  $('batchError').textContent = '';
  try {
    for (const id of ids) {
      const draft = reviewDrafts.get(`${run.id}/${id}`);
      draft?.flush();
      await draft?.promise;
      if (reviewDrafts.has(`${run.id}/${id}`)) throw new Error('请先重试保存该字段的复核记录');
    }
    const updates = await api(`/runs/${run.id}/marks/batch-pending`, {
      method: 'POST', headers: {'Content-Type': 'application/json'},
      body: JSON.stringify({ids, verdict: batchVerdict, note: $('batchNote').value})
    });
    Object.assign(run.marks, updates);
    batchSelected.clear();
    $('batchDialog').close();
    render();
    notify(`已将 ${ids.length} 条记录标记为${batchVerdictLabel}`);
  } catch (error) {
    $('batchError').textContent = error.message;
  } finally {
    $('batchApply').disabled = $('batchCancel').disabled = false;
  }
};

function render() {
  if (!current) return;
  const {cells, documents} = current;
  const special = $('exportSpecial');
  const specialCount = Object.keys(current.specialTickets).length;
  special.textContent = `导出特殊票据（${specialCount}）`;
  if (specialCount) special.href = '/api/runs/' + current.id + '/report?special=true';
  else special.removeAttribute('href');
  special.setAttribute('aria-disabled', String(!specialCount));
  const matchedDocuments = documents.filter(doc => doc.model);
  const scoredCells = cells.filter(cell => documents[cell.document].model);
  const auto = scoredCells.filter(cell => cell.correct).length;
  const eligible = scoredCells.filter(cell => !pendingBusiness(cell));
  const final = eligible.filter(finalCorrect).length;
  const pendingFiles = new Set(scoredCells.filter(pendingBusiness).map(cell => cell.document));
  const eligibleFiles = new Set(eligible.map(cell => cell.document));
  const reviewedDocuments = matchedDocuments.filter(doc => !pendingFiles.has(doc.id) || eligibleFiles.has(doc.id));
  const automaticFailures = new Set(scoredCells.filter(cell => !cell.correct).map(cell => cell.document));
  const reviewedFailures = new Set(eligible.filter(cell => !finalCorrect(cell)).map(cell => cell.document));
  const autoFiles = matchedDocuments.filter(doc => doc.model && !doc.model.error && !automaticFailures.has(doc.id)).length;
  const reviewedFiles = reviewedDocuments.filter(doc => doc.model && !doc.model.error && !reviewedFailures.has(doc.id)).length;
  $('metrics').replaceChildren(...[
    ['字段准确率 · 自动', percent(auto,scoredCells.length), `${auto} / ${scoredCells.length} 个有效标注`],
    ['字段准确率 · 排除待业务确认', percent(final,eligible.length), `${final} / ${eligible.length} 项 · 已排除 ${scoredCells.length - eligible.length} 项`],
    ['文件全对率 · 自动', percent(autoFiles,matchedDocuments.length), `${autoFiles} / ${matchedDocuments.length} 个样本文件`],
    ['文件全对率 · 排除待业务确认', percent(reviewedFiles,reviewedDocuments.length), `${reviewedFiles} / ${reviewedDocuments.length} 个文件 · 已排除 ${matchedDocuments.length - reviewedDocuments.length} 个`]
  ].map(([label, amount, note]) => {
    const card = node('div', null, 'metric');
    card.append(node('span',label), node('strong',amount), node('small',note));
    return card;
  }));
  const unmatched = documents.filter(doc => !doc.model);
  $('unmatched').querySelector('summary').textContent =
    `未匹配 · 标注 ${unmatched.length} 条 / 生产 ${current.modelOnly.length} 条`;
  $('unmatchedItems').replaceChildren(
    node('p', `仅有标注：${unmatched.map(doc => doc.label).join('、') || '—'}`, 'valuebox'),
    node('p', `仅有生产任务：${current.modelOnly.map(row => row.filename || row.key).join('、') || '—'}`, 'valuebox'));
  for (const name of ['cell','field','doc']) {
    const control = $(name + 'Tab');
    control.classList.toggle('active', tab === name);
    control.setAttribute('aria-pressed', String(tab === name));
  }
  $('verdictFilter').hidden = tab !== 'cell';
  const query = $('search').value.trim().toLowerCase();
  const found = (...values) => values.some(value => String(value ?? '').toLowerCase().includes(query));
  const file = $('fileFilter').value;
  const field = $('fieldFilter').value;
  const fileMatches = id => !file || file === String(id);
  const scopedCells = scoredCells.filter(cell => fileMatches(cell.document) && (!field || cell.column === field));
  $('clearReviewFilters').disabled = !file && !field && !query && $('filter').value === 'all';
  let labels, data, row;
  const detailOrder = new Map();
  if (tab === 'cell') {
    labels = ['选择','样本','字段','标注值','提取值','置信度','自动判定','人工复核','特殊票据','比较说明'];
    data = scopedCells.filter(cell => {
      const doc = documents[cell.document];
      if (!found(doc.label, modelName(doc), cell.field, cell.column)) return false;
      const state = $('filter').value;
      return state === 'all' || state === 'unreviewed_wrong' && isUnreviewedWrong(cell) ||
        state === 'wrong' && !pendingBusiness(cell) && !finalCorrect(cell) ||
        state === 'correct' && finalCorrect(cell) || state === 'reviewed' && isReviewed(cell);
    });
    for (const cell of data) {
      if (!detailOrder.has(cell.document)) detailOrder.set(cell.document, cell.id);
    }
    row = cell => [batchCheckbox(cell), button(modelName(documents[cell.document]), () => showDetail(cell.document, cell.id, detailOrder)),
      cell.column === cell.field ? cell.field : `${cell.column} → ${cell.field}`,
      text(cell.expected), text(cell.actual), text(cell.confidence),
      node('span', cell.correct ? '正确' : '错误', 'badge' + (cell.correct ? '' : ' bad')),
      reviewRowControl(cell, detailOrder),
      specialTicketControl(documents[cell.document]), cell.reason];
  } else if (tab === 'field') {
    labels = ['标注列','模型字段','有效标注','自动准确率','待业务确认数','排除待确认后准确率','排除待确认和手写后准确率'];
    const groups = new Map();
    for (const cell of scopedCells) {
      if (!found(cell.column, cell.field)) continue;
      if (!groups.has(cell.column)) groups.set(cell.column, []);
      groups.get(cell.column).push(cell);
    }
    data = [...groups.values()];
    row = group => {
      const eligible = group.filter(cell => !pendingBusiness(cell));
      const regular = eligible.filter(cell => !markFor(cell).handwritten);
      return [group[0].column, group[0].field, group.length,
        percent(group.filter(cell => cell.correct).length, group.length),
        group.length - eligible.length, percent(eligible.filter(finalCorrect).length, eligible.length),
        percent(regular.filter(finalCorrect).length, regular.length)];
    };
  } else {
    labels = ['样本','标注关联值','生产任务 ID','识别状态','测试原件','特殊票据'];
    const fieldDocuments = new Set(scopedCells.map(cell => cell.document));
    data = matchedDocuments.filter(doc => fileMatches(doc.id) && (!field || fieldDocuments.has(doc.id)) &&
      found(doc.label, modelName(doc), doc.model?.task));
    for (const doc of data) detailOrder.set(doc.id, undefined);
    row = doc => [button(modelName(doc), () => showDetail(doc.id, undefined, detailOrder)), doc.label, text(doc.model?.task),
      doc.model?.error || doc.model?.status || '未匹配到生产任务', current.originals[doc.id] || '待上传', specialTicketControl(doc)];
  }
  const heading = node('tr');
  heading.append(...labels.map(label => node('th', label)));
  if (tab === 'cell') {
    const header = node('input');
    header.type = 'checkbox';
    header.id = 'batchPage';
    header.setAttribute('aria-label', '全选当前页');
    heading.firstChild.replaceChildren(header);
  }
  $('head').replaceChildren(heading);
  const maxPage = Math.max(0, Math.ceil(data.length / pageSize) - 1);
  page = Math.min(page, maxPage);
  const visible = data.slice(page * pageSize, (page + 1) * pageSize);
  $('body').replaceChildren(...visible.map(item => {
    const tr = node('tr');
    for (const value of row(item)) {
      const td = node('td');
      td.append(value);
      tr.append(td);
    }
    return tr;
  }));
  if (!data.length) {
    const tr = node('tr');
    const td = node('td', '没有符合条件的记录');
    td.colSpan = labels.length;
    tr.append(td);
    $('body').append(tr);
  }
  $('page').textContent = `${page + 1} / ${maxPage + 1} 页 · ${data.length} 条`;
  $('prev').disabled = page === 0;
  $('next').disabled = page >= maxPage;
  syncBatchSelection(tab === 'cell' ? visible : []);
}

let previewSequence = 0;
let previewObserver;

function imagePreview(image) {
  const viewer = node('div', null, 'image-viewer');
  const toolbar = node('div', null, 'image-tools');
  const viewport = node('div', null, 'image-viewport');
  viewport.tabIndex = 0;
  viewport.setAttribute('aria-label', '票面图片，可滚动查看放大区域');
  const stage = node('div', null, 'image-stage');
  const scaleLabel = node('output');
  scaleLabel.setAttribute('aria-label', '相对适应窗口的缩放比例');
  let zoom = 1;
  let angle = 0;

  function iconButton(label, path, action) {
    const control = button('', action);
    control.setAttribute('aria-label', label);
    control.title = label;
    const namespace = 'http://www.w3.org/2000/svg';
    const icon = document.createElementNS(namespace, 'svg');
    icon.setAttribute('viewBox', '0 0 24 24');
    icon.setAttribute('aria-hidden', 'true');
    const stroke = document.createElementNS(namespace, 'path');
    stroke.setAttribute('d', path);
    icon.append(stroke);
    control.append(icon);
    return control;
  }

  const rotateLeft = iconButton('向左旋转', 'M3 11a9 9 0 1 1 2 7M3 5v6h6', () => rotate(-90));
  const rotateRight = iconButton('向右旋转', 'M21 11a9 9 0 1 0-2 7m2-13v6h-6', () => rotate(90));
  const zoomOut = iconButton('缩小', 'M7 11h8m5 9-4-4m2-5a7 7 0 1 1-14 0 7 7 0 0 1 14 0Z', () => changeZoom(-0.25));
  const zoomIn = iconButton('放大', 'M7 11h8m-4-4v8m9 5-4-4m2-5a7 7 0 1 1-14 0 7 7 0 0 1 14 0Z', () => changeZoom(0.25));
  const reset = iconButton('重置', 'M9 4H4v5m11-5h5v5M4 15v5h5m11-5v5h-5', () => {
    angle = 0;
    zoom = 1;
    layout();
  });
  const controls = [rotateLeft, rotateRight, zoomOut, zoomIn, reset];

  function rotate(amount) {
    angle = (angle + amount + 360) % 360;
    layout();
  }
  function changeZoom(amount) {
    zoom = Math.min(4, Math.max(0.5, zoom + amount));
    layout();
  }
  function layout() {
    const {naturalWidth: width, naturalHeight: height} = image;
    const ready = Boolean(width && height);
    for (const control of controls) control.disabled = !ready;
    zoomOut.disabled ||= zoom <= 0.5;
    zoomIn.disabled ||= zoom >= 4;
    scaleLabel.textContent = `${Math.round(zoom * 100)}%`;
    if (!ready) return;
    const sideways = angle % 180 !== 0;
    const rotatedWidth = sideways ? height : width;
    const rotatedHeight = sideways ? width : height;
    const scale = zoom * Math.min(viewport.clientWidth / rotatedWidth, viewport.clientHeight / rotatedHeight);
    if (!scale) return;
    stage.style.width = `${Math.max(viewport.clientWidth, Math.ceil(rotatedWidth * scale))}px`;
    stage.style.height = `${Math.max(viewport.clientHeight, Math.ceil(rotatedHeight * scale))}px`;
    image.style.width = `${width * scale}px`;
    image.style.height = `${height * scale}px`;
    image.style.transform = `translate(-50%, -50%) rotate(${angle}deg)`;
  }
  toolbar.append(rotateLeft, rotateRight, zoomOut, scaleLabel, zoomIn, reset);
  stage.append(image);
  viewport.append(stage);
  viewer.append(toolbar, viewport);
  image.onload = () => {
    viewport.scrollTop = viewport.scrollLeft = 0;
    layout();
  };
  image.onerror = layout;
  previewObserver = new ResizeObserver(layout);
  previewObserver.observe(viewport);
  layout();
  return viewer;
}
async function originalClipboardImage(url, pageCount) {
  const pages = [];
  try {
    for (let number = 1; number <= (pageCount || 1); number++) {
      const response = await fetch(pageCount ? url(number) : url());
      if (!response.ok) throw new Error(`第 ${number} 页加载失败`);
      pages.push(await createImageBitmap(await response.blob()));
    }
    const width = Math.max(...pages.map(page => page.width));
    const height = pages.reduce((total, page) => total + page.height, 0);
    const scale = Math.min(1, 16000 / width, 15000 / height,
      Math.sqrt(24000000 / (width * height)));
    const heights = pages.map(page => Math.max(1, Math.floor(page.height * scale)));
    const canvas = node('canvas');
    canvas.width = Math.max(1, Math.floor(width * scale));
    canvas.height = heights.reduce((total, value) => total + value, 0) + (pages.length - 1) * 8;
    const context = canvas.getContext('2d');
    if (!context) throw new Error('页面过多，无法生成剪贴板图片');
    context.fillStyle = '#e2e8f0';
    context.fillRect(0, 0, canvas.width, canvas.height);
    let top = 0;
    for (const [index, page] of pages.entries()) {
      context.drawImage(page, 0, top, Math.max(1, Math.floor(page.width * scale)), heights[index]);
      top += heights[index] + 8;
    }
    return await new Promise((resolve, reject) => canvas.toBlob(blob => {
      if (blob) resolve(blob);
      else reject(new Error('无法生成剪贴板图片'));
    }, 'image/png'));
  } finally {
    for (const page of pages) page.close();
  }
}

function copyOriginalButton(url, name, pageCount) {
  const clipboard = navigator.clipboard;
  const canCopy = Boolean(clipboard?.write && typeof ClipboardItem !== 'undefined');
  const control = button(canCopy ? '复制全部页面' : '下载全部页面');
  control.onclick = action(control, async () => {
    const png = originalClipboardImage(url, pageCount);
    if (canCopy) {
      try {
        await clipboard.write([new ClipboardItem({'image/png': png})]);
        notify(`已复制全部 ${pageCount || 1} 页`, false, true);
        return;
      } catch {
        // Use the same generated image if clipboard access is denied.
      }
    }
    const objectUrl = URL.createObjectURL(await png);
    const link = node('a');
    link.href = objectUrl;
    link.download = name.replace(/\.[^.]+$/, '') + '-全部页面.png';
    link.click();
    setTimeout(() => URL.revokeObjectURL(objectUrl), 1000);
    notify(canCopy ? '无法写入剪贴板，已发起图片下载' : '已发起图片下载', false, true);
  }, true);
  return control;
}

async function showOriginal() {
  const sequence = ++previewSequence;
  previewObserver?.disconnect();
  const name = current.originals[selectedDoc];
  const target = $('original');
  target.replaceChildren();
  if (!name) {
    target.append(node('p', '尚未上传原件', 'muted'));
    return;
  }
  const path = `/runs/${current.id}/originals/${selectedDoc}`;
  const version = `?v=${Date.now()}`;
  const link = node('a', '打开原件 · ' + name + ' ↗');
  link.href = '/api' + path + version;
  link.target = '_blank';
  link.rel = 'noopener';
  const links = node('div', null, 'bar');
  const actions = node('div', null, 'original-link-actions');
  const copyUrl = button('复制 URL');
  copyUrl.onclick = action(copyUrl, async () => {
    const originalUrl = new URL(link.href);
    originalUrl.searchParams.delete('v');
    if (await copyReviewText(originalUrl.href) !== false) {
      notify('已复制原件 URL', false, true);
    }
  }, true);
  actions.append(copyUrl);
  links.append(link, actions);
  target.append(links);
  const image = node('img');
  if (!name.toLowerCase().endsWith('.pdf')) {
    actions.prepend(copyOriginalButton(() => link.href, name));
    image.alt = name;
    target.append(imagePreview(image));
    image.src = link.href;
    return;
  }
  const loading = node('p', '正在加载 PDF 页面…', 'muted');
  target.append(loading);
  try {
    const preview = await api(path + '/pages' + version);
    if (sequence !== previewSequence) return;
    const pageUrl = number => '/api' + path + '/pages/' + number + version;
    actions.prepend(copyOriginalButton(pageUrl, name, preview.total));
    let index = 0;
    const picker = node('select');
    picker.setAttribute('aria-label', 'PDF 原始页码');
    options(picker, preview.pages.map(number => [String(number), `第 ${number} 页`]));
    const previous = button('上一页', () => { index--; showPage(); });
    const next = button('下一页', () => { index++; showPage(); });
    const toolbar = node('div', null, 'preview-toolbar');
    const caption = node('small', preview.pages.length < preview.total
      ? `共 ${preview.total} 页 · 预览前 12 页和末 3 页` : `共 ${preview.total} 页`);
    toolbar.append(previous, picker, next, caption);
    function showPage() {
      const number = preview.pages[index];
      picker.value = String(number);
      previous.disabled = index === 0;
      next.disabled = index === preview.pages.length - 1;
      image.src = pageUrl(number);
      image.alt = name + ' · 第 ' + number + ' 页';
    }
    picker.onchange = () => { index = picker.selectedIndex; showPage(); };
    loading.replaceWith(toolbar, imagePreview(image));
    showPage();
  } catch (error) {
    if (sequence === previewSequence) loading.textContent = error.message;
  }
}
function labeled(title, input) {
  const label = node('label', title);
  label.append(input);
  return label;
}
function reviewRowControl(cell, detailOrder) {
  const group = node('div', null, 'review-row-control');
  group.append(button(isReviewed(cell) ? '已复核' : '复核',
    () => showDetail(cell.document, cell.id, detailOrder), isReviewed(cell) ? 'reviewed-control' : ''));
  if (pendingBusiness(cell)) group.append(node('small', '待业务确认', 'badge pending'));
  return group;
}

const reviewDrafts = new Map();

function reviewCell(cell, onSaved) {
  const review = node('article', null, 'review');
  const runId = current.id;
  const key = `${runId}/${cell.id}`;
  const initial = markFor(cell);
  const saved = reviewDrafts.get(key)?.values ?? initial;
  const info = node('p', null, 'review-status muted');
  info.append('自动判定 ', node('strong', cell.correct ? '正确' : '错误',
    'badge' + (cell.correct ? '' : ' bad')), ` · ${cell.reason} · 置信度 ${text(cell.confidence)}`);
  const form = node('form');
  let verdict = saved.verdict || 'auto';
  let verdictConfirmed = Boolean(saved.verdictConfirmed);
  const verdictGroup = node('fieldset', null, 'verdict-group');
  verdictGroup.append(node('legend', '复核判定'));
  const verdictButtons = node('div', null, 'verdict-buttons');
  for (const [value, label] of [['auto', '沿用自动判定'], ['correct', '人工判定正确'],
    ['pending_business', '待业务确认']]) {
    const control = button(label, () => {
      verdict = value;
      verdictConfirmed = true;
      for (const option of verdictButtons.children) {
        option.setAttribute('aria-pressed', String(option === control));
        option.classList.toggle('active', option === control);
      }
      scheduleSave();
    });
    const selected = verdict === value && (value !== 'auto' || cell.correct || verdictConfirmed);
    control.setAttribute('aria-pressed', String(selected));
    control.classList.toggle('active', selected);
    verdictButtons.append(control);
  }
  verdictGroup.append(verdictButtons);
  const handwritten = node('input');
  handwritten.type = 'checkbox';
  handwritten.style.display = 'inline';
  handwritten.checked = Boolean(saved.handwritten);
  handwritten.onchange = () => scheduleSave();
  const note = node('textarea');
  note.rows = 2;
  note.value = saved.note || '';
  const status = node('p', isReviewed(cell) ? '已复核' : '', 'autosave-status muted');
  status.setAttribute('role', 'status');
  const retry = button('重试', () => scheduleSave());
  retry.hidden = true;
  const bar = node('div', null, 'bar');
  bar.append(verdictGroup, labeled('手写', handwritten));
  form.append(bar, labeled('备注', note), status, retry);

  function scheduleSave(delay = 0) {
    const previous = reviewDrafts.get(key);
    if (previous) clearTimeout(previous.timer);
    const values = {verdict, verdictConfirmed, handwritten: handwritten.checked,
      corrected: saved.corrected ?? null, note: note.value};
    const draft = {values, promise: previous?.promise};
    reviewDrafts.set(key, draft);
    status.textContent = '正在保存…';
    retry.hidden = true;
    draft.flush = () => {
      if (draft.started || reviewDrafts.get(key) !== draft) return;
      clearTimeout(draft.timer);
      draft.started = true;
      draft.promise = Promise.resolve(draft.promise).then(async () => {
        try {
          const mark = await api(`/runs/${runId}/marks/${cell.id}`, {
            method: 'PUT', headers: {'Content-Type': 'application/json'}, body: JSON.stringify(values)});
          if (current?.id === runId) {
            current.marks[cell.id] = mark;
            render();
            onSaved();
            if ($('detail').open) refreshDetailIssue($('detailIssueField').value);
            if (workspaceMode === 'issues' && !$('issuePanel').hidden) renderIssues();
          }
          if (reviewDrafts.get(key) !== draft) return;
          reviewDrafts.delete(key);
          status.textContent = '已复核';
        } catch (error) {
          if (reviewDrafts.get(key) !== draft) return;
          status.textContent = '保存失败，请重试';
          retry.hidden = false;
          notify(error.message, true, $('detail').open);
        }
      });
    };
    if (delay) draft.timer = setTimeout(draft.flush, delay);
    else draft.flush();
  }

  note.oninput = event => { if (!event.isComposing) scheduleSave(400); };
  note.oncompositionend = () => scheduleSave(400);
  note.onblur = () => reviewDrafts.get(key)?.flush();
  form.onsubmit = event => event.preventDefault();
  review.append(info, form);
  return review;
}
async function copyReviewText(value) {
  if (navigator.clipboard?.writeText) {
    try {
      await navigator.clipboard.writeText(value);
      return;
    } catch {
      // Try selection-based copying when clipboard access is denied.
    }
  }
  const previousFocus = document.activeElement;
  const input = node('textarea');
  input.value = value;
  input.readOnly = true;
  input.style.cssText = 'position:fixed;inset:0 auto auto 0;opacity:0;pointer-events:none';
  $('detail').append(input);
  try {
    input.focus({preventScroll: true});
    input.select();
    if (document.execCommand?.('copy')) return;
  } catch {
    // Use the manual copy prompt if selection-based copying is unavailable.
  } finally {
    input.remove();
    previousFocus?.focus({preventScroll: true});
  }
  window.prompt('请手动复制以下内容', value);
  return false;
}

function fieldClipboardText(name, expected, actual) {
  return `字段：${name}\n标注值：${text(expected)}\n提取值：${text(actual)}`;
}

function documentFieldName(cell) {
  return cell.column === cell.field ? cell.field : `${cell.column} → ${cell.field}`;
}

function syncCopyUnreviewed(cells) {
  const count = cells.filter(isUnreviewedWrong).length;
  const control = $('copyUnreviewed');
  control.textContent = `复制未复核（${count}）`;
  control.disabled = count === 0;
}

$('copyUnreviewed').onclick = async () => {
  const cells = current.cells.filter(cell => cell.document === selectedDoc && isUnreviewedWrong(cell));
  if (!cells.length) return;
  try {
    const copied = await copyReviewText(cells.map(cell =>
      fieldClipboardText(documentFieldName(cell), cell.expected, cell.actual)).join('\n\n'));
    if (copied !== false) notify(`已复制 ${cells.length} 个未复核字段`, false, true);
  } catch (error) {
    notify(`复制失败：${error.message}`, true, true);
  }
};

function renderDocumentFields(doc, focus, issueOnly) {
  const cells = current.cells.filter(cell => cell.document === doc.id && (!issueOnly || cell.id === focus));
  const labels = doc.labelValues;
  const model = doc.model?.values ?? {};
  const usedLabels = new Set(cells.map(cell => cell.column));
  const usedFields = new Set(cells.map(cell => cell.field));
  const extra = issueOnly ? [] : [...new Set([...Object.keys(labels), ...Object.keys(model)])]
    .filter(name => (!usedLabels.has(name) && Object.hasOwn(labels, name)) ||
      (!usedFields.has(name) && Object.hasOwn(model, name)));

  syncCopyUnreviewed(cells);
  $('fieldListTitle').textContent = issueOnly ? '当前归档字段' : `票据字段（${cells.length + extra.length}）`;
  $('copyUnreviewed').hidden = issueOnly;
  $('raw').parentElement.hidden = issueOnly;
  const table = node('table', null, 'document-fields');
  const header = table.createTHead().insertRow();
  for (const label of ['字段', '标注值', '模型提取值', '判定', '复核']) {
    const heading = node('th', label);
    heading.scope = 'col';
    header.append(heading);
  }
  const body = table.createTBody();
  function addRow(name, expected, actual, status) {
    const row = body.insertRow();
    row.append(node('th', name, 'document-field-name'),
      node('td', text(expected), 'valuebox'), node('td', text(actual), 'valuebox'));
    const heading = row.firstChild;
    heading.scope = 'row';
    const copy = button('', null, 'field-copy');
    copy.title = copy.ariaLabel = `复制 ${name}、标注值和提取值`;
    copy.innerHTML = '<svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" aria-hidden="true"><rect x="8" y="8" width="12" height="12" rx="2"/><path d="M16 8V6a2 2 0 0 0-2-2H6a2 2 0 0 0-2 2v8a2 2 0 0 0 2 2h2"/></svg>';
    copy.onclick = action(copy, async () => {
      const copied = await copyReviewText(fieldClipboardText(name, expected, actual));
      if (copied !== false) notify('已复制字段、标注值和提取值', false, true);
    }, true);
    const field = node('div', null, 'field-name-content');
    field.append(copy, node('span', name));
    heading.replaceChildren(field);
    row.insertCell().append(status);
    row.insertCell();
    return row;
  }
  let target;
  for (const cell of cells) {
    const name = documentFieldName(cell);
    const status = node('span', cell.correct ? '正确' : '错误', 'badge' + (cell.correct ? '' : ' bad'));
    const row = addRow(name, cell.expected, cell.actual, status);
    const reviewStatus = node('small', null, 'field-review-status');
    row.cells[3].append(reviewStatus);
    row.querySelector('.field-name-content').prepend(batchCheckbox(cell));
    function updateStatus(refreshCopy = true) {
      if (refreshCopy && selectedDoc === doc.id) syncCopyUnreviewed(cells);
      const mark = markFor(cell);
      reviewStatus.textContent = ({correct: '人工正确', incorrect: '人工错误',
        pending_business: '待业务确认'})[mark.verdict] || '';
      reviewStatus.classList.toggle('pending', pendingBusiness(cell));
    }
    updateStatus(false);

    const editorRow = body.insertRow();
    editorRow.className = 'field-editor-row';
    editorRow.id = 'field-editor-' + cell.id;
    const editorCell = editorRow.insertCell();
    editorCell.colSpan = 5;
    const control = button('复核', () => setExpanded(editorRow.hidden));
    control.setAttribute('aria-label', `复核 ${name}`);
    control.setAttribute('aria-controls', 'field-editor-' + cell.id);
    row.cells[4].append(control);
    function setExpanded(expanded) {
      editorRow.hidden = !expanded;
      row.classList.toggle('document-field-selected', expanded);
      control.textContent = expanded ? '收起' : '复核';
      control.setAttribute('aria-expanded', String(expanded));
      if (expanded && !editorCell.firstChild) editorCell.append(reviewCell(cell, updateStatus));
    }
    setExpanded(!issueOnly && cell.id === focus);
    if (!issueOnly && cell.id === focus) target = control;
  }
  for (const name of extra) {
    addRow(name, !usedLabels.has(name) && Object.hasOwn(labels, name) ? labels[name] : null,
      !usedFields.has(name) && Object.hasOwn(model, name) ? model[name] : null, node('small', '未参评'));
  }
  $('compareValues').replaceChildren(cells.length || extra.length ? table : node('p', '没有可显示的字段', 'muted'));
  return target;
}
function showDetail(id, focus, detailOrder) {
  const files = [...detailOrder.keys()];
  const index = files.indexOf(id);
  $('detailPosition').textContent = `${index + 1} / ${files.length}`;
  for (const [controlId, offset] of [['previousFile', -1], ['nextFile', 1]]) {
    const control = $(controlId);
    const destination = index + offset;
    control.disabled = destination < 0 || destination >= files.length;
    control.onclick = () => {
      for (const draft of reviewDrafts.values()) draft.flush();
      const nextId = files[destination];
      showDetail(nextId, detailOrder.get(nextId), detailOrder);
      if (control.disabled) $(offset < 0 ? 'nextFile' : 'previousFile').focus({preventScroll: true});
    };
  }
  selectedDoc = id;
  const issueOnly = workspaceMode === 'issues';
  refreshDetailIssue(focus, issueOnly);
  const doc = current.documents[id];
  $('detailTitle').textContent = modelName(doc);
  $('detailStatus').textContent = [doc.label, doc.model?.task,
    doc.model?.error || doc.model?.status || '未匹配到生产任务'].filter(Boolean).join(' · ');
  notify('',false,true);
  const target = renderDocumentFields(doc, focus, issueOnly);
  syncBatchCheckboxes($('compareValues'));
  $('raw').textContent = doc.model?.raw || '—';
  showOriginal();
  const dialog = $('detail');
  const values = $('compareValues').parentElement;
  if (!dialog.open) dialog.showModal();
  dialog.scrollTop = 0;
  values.scrollTop = 0;
  if (target) {
    requestAnimationFrame(() => {
      if (!dialog.open || !target.isConnected) return;
      target.focus({preventScroll: true});
      target.closest('tr').scrollIntoView({block: 'start', inline: 'nearest'});
    });
  }
}
$('close').onclick = () => $('detail').close();
$('detail').onclose = () => {
  ++previewSequence;
  previewObserver?.disconnect();
  for (const draft of reviewDrafts.values()) draft.flush();
};
for (const [id, single] of [['batch',false],['single',true]]) {
  const input = $(id);
  input.onchange = action(input, async () => {
    const files = [...input.files];
    if (!files.length) return;
    const runId = single ? current.id : $('uploadRun').value;
    if (!runId) throw new Error('请选择补传目标评测');
    const documentId = single ? selectedDoc : null;
    input.value = '';
    const result = await uploadOriginals(runId, files, documentId, (count, total) => {
      notify(`正在上传并转换 PDF · 已处理 ${count} / ${total} 份`, false, single);
    });
    if (current?.id === runId) {
      const updated = await api('/runs/' + runId);
      current.originals = updated.originals;
      render();
      if ($('detail').open && selectedDoc === documentId) showOriginal();
    }
    reportUpload(result, single && $('detail').open);
  }, single);
}
function refreshRounds() {
  localStorage.setItem('fddpMaxRound', String(maxRound));
  options($('testRound'), Array.from({length: maxRound}, (_, index) =>
    [String(index + 1), `第 ${index + 1} 轮`]), String(selectedRound));
  $('addRound').disabled = activeImports > 0 || maxRound >= 999;
}
async function switchRound(round) {
  selectedRound = round;
  localStorage.setItem('fddpTestRound', String(round));
  ++openSequence;
  current = null;
  runList = [];
  updateReviewChoices();
  options($('uploadRun'), []);
  $('batch').disabled = true;
  const reviewing = !$('workspace').hidden;
  resetImport();
  $('runName').textContent = '';
  if (reviewing) selectView(workspaceMode);
  await history();
  if (reviewing && $('history').value && !$('workspace').hidden) await openRun($('history').value);
}
$('testRound').onchange = () => switchRound(Number($('testRound').value)).catch(error => notify(error.message, true));
$('addRound').onclick = () => switchRound(++maxRound).catch(error => notify(error.message, true));
function enhancePicker(id) {
  const select = $(id);
  const label = select.getAttribute('aria-label') || select.previousElementSibling.textContent;
  const wrapper = node('div', null, 'styled-picker');
  const trigger = button('', () => {
    if (menu.hidden) open();
    else close();
  }, 'picker-trigger');
  const menu = node('div', null, 'picker-menu');
  menu.id = id + '-menu';
  menu.hidden = true;
  menu.setAttribute('role', 'group');
  menu.setAttribute('aria-label', label);
  trigger.setAttribute('aria-expanded', 'false');
  trigger.setAttribute('aria-controls', menu.id);
  wrapper.append(trigger, menu);
  select.after(wrapper);
  select.hidden = true;

  function sync() {
    const selected = select.selectedOptions[0];
    trigger.textContent = selected?.textContent || '请选择';
    trigger.setAttribute('aria-label', `${label}，${trigger.textContent}`);
    trigger.disabled = select.disabled || !select.options.length;
    if (trigger.disabled) close();
  }
  function close(restoreFocus = false) {
    menu.hidden = true;
    trigger.setAttribute('aria-expanded', 'false');
    if (restoreFocus) trigger.focus();
  }
  function open() {
    menu.replaceChildren(...Array.from(select.options, option => {
      const item = button(option.textContent, () => {
        select.value = option.value;
        close(true);
        sync();
        select.dispatchEvent(new Event('change', {bubbles: true}));
      }, 'picker-option');
      item.disabled = option.disabled;
      item.setAttribute('aria-pressed', String(option.selected));
      return item;
    }));
    menu.hidden = false;
    trigger.setAttribute('aria-expanded', 'true');
    (menu.querySelector('[aria-pressed=true]:not(:disabled)') ??
      menu.querySelector('button:not(:disabled)'))?.focus();
  }
  wrapper.addEventListener('keydown', event => {
    if (event.key === 'Escape' && !menu.hidden) {
      event.preventDefault();
      close(true);
    } else if (event.key === 'ArrowDown' || event.key === 'ArrowUp' ||
               (!menu.hidden && ['Home', 'End'].includes(event.key))) {
      event.preventDefault();
      if (menu.hidden) {
        open();
        return;
      }
      const items = [...menu.querySelectorAll('button:not(:disabled)')];
      const current = items.indexOf(document.activeElement);
      const next = event.key === 'Home' ? 0 : event.key === 'End' ? items.length - 1 :
        (current + (event.key === 'ArrowDown' ? 1 : -1) + items.length) % items.length;
      items[next]?.focus();
    }
  });
  wrapper.addEventListener('focusout', event => {
    if (!wrapper.contains(event.relatedTarget)) close();
  });
  document.addEventListener('pointerdown', event => {
    if (!wrapper.contains(event.target)) close();
  });
  select.addEventListener('change', sync);
  select.addEventListener('picker-sync', sync);
  new MutationObserver(sync).observe(select, {childList: true, attributes: true});
  sync();
}
for (const id of ['testRound', 'importKind', 'reviewKind', 'filter']) enhancePicker(id);
refreshRounds();
history().catch(error => notify(error.message, true));

$('vimFiles').onchange = action($('vimFiles'), async () => {
  const files = [...$('vimFiles').files];
  if (!files.length) return;
  const status = $('vimImportStatus');
  const issues = [];
  const companies = new Set();
  let count = 0;
  status.hidden = false;
  const round = selectedRound;
  lockRound(true);
  try {
    for (const [index, file] of files.entries()) {
      status.textContent = `正在导入 VIM 文件 ${index + 1} / ${files.length}`;
      const form = new FormData();
      form.append('file', file);
      form.append('round', String(round));
      try {
        const result = await api('/vim-results', {method: 'POST', body: form});
        count += result.count;
        for (const company of result.companies) companies.add(company);
      } catch (error) {
        issues.push(`${file.name}：${error.message}`);
      }
    }
    $('vimFiles').value = '';
    status.textContent = `已处理 ${count} 条记录，涉及 ${companies.size} 家公司`;
    if (issues.length) notify(issues.join('\n'), true);
  } finally {
    lockRound(false);
  }
});

$('exportVim').onclick = action($('exportVim'), async () => {
  const response = await fetch(`/api/runs/${current.id}/vim-comparison`);
  if (!response.ok) throw new Error((await response.json()).detail || '对照表导出失败');
  const filename = response.headers.get('Content-Disposition')?.split("UTF-8''")[1];
  const url = URL.createObjectURL(await response.blob());
  const link = node('a');
  link.href = url;
  link.download = filename ? decodeURIComponent(filename) : 'FDDP-VIM对照.xlsx';
  link.click();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
});

$('retryOpen').onclick = () => {
  $('retryBatch').textContent = `${scopeLabel(current.scope)} · ${current.name}`;
  $('retryFile').value = '';
  options($('retrySheet'), []);
  $('retryApply').disabled = $('retrySheet').disabled = true;
  $('retryStatus').textContent = '';
  $('retryDialog').showModal();
};
$('retryClose').onclick = () => $('retryDialog').close();
$('retryDialog').oncancel = event => {
  if ($('retryClose').disabled) event.preventDefault();
};
$('retryFile').onchange = async () => {
  const input = $('retryFile');
  const file = input.files[0];
  $('retryApply').disabled = $('retrySheet').disabled = true;
  options($('retrySheet'), []);
  $('retryStatus').textContent = '';
  if (!file) return;
  const body = new FormData();
  body.append('file', file);
  try {
    const sheets = await api('/inspect', {method: 'POST', body});
    if (input.files[0] !== file) return;
    const choices = sheets.filter(sheet => sheet.production);
    options($('retrySheet'), choices.map(sheet => [sheet.name, sheet.name]));
    if (!choices.length) throw new Error('未找到可识别的生产任务工作表');
    $('retryApply').disabled = false;
    $('retrySheet').disabled = choices.length === 1;
  } catch (error) {
    if (input.files[0] === file) $('retryStatus').textContent = error.message;
  }
};
$('retryApply').onclick = async () => {
  const runId = current.id;
  const body = new FormData();
  body.append('file', $('retryFile').files[0]);
  body.append('sheet', $('retrySheet').value);
  const sheetDisabled = $('retrySheet').disabled;
  for (const id of ['retryApply','retryClose','retryFile','retrySheet']) $(id).disabled = true;
  $('retryStatus').textContent = '正在匹配和更新失败任务…';
  try {
    const result = await api(`/runs/${runId}/retry-results`, {method: 'POST', body});
    if (result.updated) await openRun(runId);
    $('retryStatus').textContent = `已更新 ${result.updated} 条，保留原任务 ${result.kept} 条。未匹配 ${result.unmatched} 条，匹配不唯一 ${result.ambiguous} 条，新结果仍失败或无提取值 ${result.stillFailed} 条。`;
  } catch (error) {
    $('retryStatus').textContent = error.message;
  } finally {
    for (const id of ['retryApply','retryClose','retryFile']) $(id).disabled = false;
    $('retrySheet').disabled = sheetDisabled;
  }
};

let issueList = [];
let issueRun;
let issueColumn;
let issueEditing = null;
let issueFilter = 'unrecorded';
let issueSelected = new Set();
let issueSaving = false;
const issueDrafts = new Map();

function issueCandidates() {
  return current.cells.filter(cell => current.documents[cell.document].model &&
    (!cell.correct || ['incorrect', 'pending_business'].includes(markFor(cell).verdict)));
}

function rememberIssueDraft() {
  if (!issueRun || issueColumn === undefined) return;
  issueDrafts.set(JSON.stringify([issueRun.id, issueColumn]), {
    id: issueEditing, selected: [...issueSelected],
  });
}

function selectIssueColumn(column) {
  rememberIssueDraft();
  issueColumn = column;
  const draft = issueDrafts.get(JSON.stringify([issueRun.id, column]));
  issueEditing = issueList.some(issue => issue.id === draft?.id) ? draft.id : null;
  issueSelected = new Set(draft?.selected);
  issueFilter = 'unrecorded';
  renderIssues();
}

async function loadIssues() {
  rememberIssueDraft();
  const run = current;
  issueRun = null;
  issueColumn = undefined;
  options($('issueFields'), []);
  $('issueFields').disabled = true;
  $('issueEditor').hidden = $('issueResults').hidden = true;
  $('issueExport').removeAttribute('href');
  $('issueStatus').textContent = '正在加载问题记录…';
  try {
    const issues = await api(`/runs/${run.id}/issues`);
    if (current !== run || workspaceMode !== 'issues') return;
    issueRun = run;
    issueList = issues;
    $('issueExport').href = `/api/runs/${run.id}/issues-report`;
    $('issueStatus').textContent = '';
    const first = issueCandidates()[0]?.column ?? issueList[0]?.column;
    if (first !== undefined) selectIssueColumn(first);
    else renderIssues();
  } catch (error) {
    if (current === run) $('issueStatus').textContent = error.message;
  }
}

function renderIssues() {
  if (issueRun !== current) return;
  const groups = new Map();
  for (const cell of issueCandidates()) {
    if (!groups.has(cell.column)) groups.set(cell.column, []);
    groups.get(cell.column).push(cell);
  }
  for (const issue of issueList) {
    if (!groups.has(issue.column)) groups.set(issue.column, []);
  }
  options($('issueFields'), [...groups.keys()].map(column => [column, column]), issueColumn);
  $('issueFields').disabled = issueSaving || !groups.size;
  $('issueEditor').hidden = $('issueResults').hidden = !groups.has(issueColumn);
  if (!groups.size) $('issueStatus').textContent = '当前批次没有符合条件的问题票据。';
  if ($('issueEditor').hidden) return;

  const saved = issueList.filter(issue => issue.column === issueColumn);
  const editing = saved.find(issue => issue.id === issueEditing);
  const archived = new Set(saved.flatMap(issue => issue.rows.map(row => row.document)));
  const pending = new Set(groups.get(issueColumn).map(cell => cell.document)
    .filter(document => !archived.has(document)));
  const filter = issueFilter;
  $('issueProgress').replaceChildren(...[
    ['all', '全部'],
    ['unrecorded', `待归档 ${pending.size} 张`],
    ['archived', `已归档 ${archived.size} 张`],
  ].map(([value, label]) => {
    const control = button(label, () => {
      issueFilter = value;
      renderIssues();
      $('issueProgress').children[['all', 'unrecorded', 'archived'].indexOf(value)].focus();
    });
    control.classList.toggle('active', filter === value);
    control.setAttribute('aria-pressed', String(filter === value));
    return control;
  }));
  $('issueSaved').replaceChildren(...(saved.length ? saved.map(issue => {
    const control = button('', () => {
      if (issueSelected.size) openBatchIssueArchive(issue);
      else openIssueManager(issue.id);
    });
    control.append(node('span', issue.description), node('small', `已关联 ${issue.rows.length} 张`));
    control.dataset.issueTarget = issue.id;
    control.classList.toggle('active', issue === editing);
    control.setAttribute('aria-pressed', String(issue === editing));
    control.disabled = issueSaving;
    const card = node('div', null, 'issue-saved-card');
    const remove = button('×', () => confirmIssueDelete(issue), 'issue-remove');
    remove.setAttribute('aria-label', `删除问题：${issue.description}`);
    remove.title = '删除问题';
    remove.disabled = issueSaving;
    card.append(control, remove);
    return card;
  }) : [node('p', '当前字段尚无问题', 'muted')]));


  const matches = new Map((groups.get(issueColumn) ?? []).map(cell => [cell.id, {cell}]));
  for (const issue of saved) {
    for (const row of issue.rows) if (!matches.has(row.id)) matches.set(row.id, {snapshot: row});
  }
  const detailOrder = new Map([...matches.values()].filter(item => item.cell)
    .map(({cell}) => [cell.document, cell.id]));
  const rows = [];
  const recordedIds = new Set(saved.flatMap(issue => issue.rows.map(row => row.id)));
  const sortedMatches = [...matches].sort(([first], [second]) =>
    Number(recordedIds.has(first)) - Number(recordedIds.has(second)));
  for (const [id, {cell, snapshot}] of sortedMatches) {
    const related = saved.filter(issue => issue.rows.some(row => row.id === id));
    if (filter === 'unrecorded' && related.length || filter === 'archived' && !related.length) continue;
    const input = node('input');
    input.type = 'checkbox';
    input.dataset.issueCell = id;
    input.setAttribute('aria-label', '选择票据');
    input.checked = issueSelected.has(id);
    const linked = editing?.rows.some(row => row.id === id);
    input.disabled = issueSaving || !cell;
    input.onchange = () => {
      if (input.checked) issueSelected.add(id);
      else issueSelected.delete(id);
      updateIssueSave();
    };
    const doc = cell && current.documents[cell.document];
    const name = cell ? current.originals[doc.id] || modelName(doc) : snapshot.filename;
    const mark = cell && markFor(cell);
    const judgment = cell ? ({pending_business: '待业务确认', correct: '人工正确',
      incorrect: '人工错误'})[mark.verdict] || (isReviewed(cell) ? '沿用自动判定' : '未复核') : snapshot.judgment;
    const tr = node('tr');
    const association = node('div', null, 'issue-row-association');
    association.append(related.map(issue => issue.description).join('；') || '—');
    for (const value of [linked ? node('span', '已关联', 'badge') : input, cell ? button(name, () => showDetail(doc.id, cell.id, detailOrder)) : name,
      text(cell ? cell.expected : snapshot.expected), text(cell ? cell.actual : snapshot.actual),
      (cell ?? snapshot).correct ? '正确' : '错误', judgment,
      association]) tr.insertCell().append(value);
    rows.push(tr);
  }
  if (!rows.length) {
    const empty = node('tr');
    const message = empty.insertCell();
    message.colSpan = 7;
    message.textContent = '没有符合条件的票据';
    rows.push(empty);
  }
  $('issueRows').replaceChildren(...rows);
  updateIssueSave();
}

function visibleIssueCheckboxes() {
  return [...$('issueRows').querySelectorAll('input[data-issue-cell]:enabled')];
}
$('issueSelectAll').onchange = () => {
  const checked = $('issueSelectAll').checked;
  for (const input of visibleIssueCheckboxes()) {
    const id = Number(input.dataset.issueCell);
    input.checked = checked;
    if (checked) issueSelected.add(id);
    else issueSelected.delete(id);
  }
  updateIssueSave();
};

function updateIssueSave() {
  const checkboxes = visibleIssueCheckboxes();
  const countChecked = checkboxes.filter(input => input.checked).length;
  const selectAll = $('issueSelectAll');
  selectAll.disabled = issueSaving || !checkboxes.length;
  selectAll.checked = Boolean(checkboxes.length && countChecked === checkboxes.length);
  selectAll.indeterminate = countChecked > 0 && !selectAll.checked;
  const issue = issueList.find(item => item.id === issueEditing);
  $('issueSelectionBar').hidden = !issueSelected.size && !issue;
  $('issueCount').textContent = issueSelected.size
    ? `已选 ${issueSelected.size} 张，点击左侧问题归档`
    : issue ? `正在为「${issue.description}」补充票据，请勾选票据` : '';
  $('issueClear').disabled = issueSaving;
  for (const card of $('issueSaved').querySelectorAll('[data-issue-target]')) {
    const target = issueList.find(item => item.id === card.dataset.issueTarget);
    const count = [...issueSelected].filter(id => !target.rows.some(row => row.id === id)).length;
    card.lastChild.textContent = issueSelected.size
      ? count ? `归档 ${count} 张到此问题` : '所选票据均已关联'
      : `已关联 ${target.rows.length} 张`;
    card.disabled = issueSaving || Boolean(issueSelected.size && !count);
  }
  $('issueClear').textContent = issue ? '完成' : '清空选择';
}
$('issueClear').onclick = () => {
  issueEditing = null;
  issueSelected.clear();
  renderIssues();
};

$('issuesNav').onclick = action($('issuesNav'), async () => {
  selectView('issues');
  if (!current && $('history').value) await openRun($('history').value);
  else if (current) await loadIssues();
});
$('issueFields').onchange = () => selectIssueColumn($('issueFields').value);
function confirmIssueDelete(issue) {
  const run = issueRun;
  const dialog = $('issueDeleteDialog');
  $('issueDeleteDescription').textContent = issue.description;
  $('issueDeleteImpact').textContent = `将移除此问题与 ${issue.rows.length} 张票据的关联。`;
  dialog.returnValue = 'cancel';
  dialog.addEventListener('close', () => {
    if (dialog.returnValue === 'delete' && issueRun === run) void deleteIssue(run, issue.id);
  }, {once: true});
  dialog.showModal();
}

async function deleteIssue(run, id) {
  issueSaving = true;
  renderIssues();
  try {
    await api(`/runs/${run.id}/issues/${id}`, {method: 'DELETE'});
    for (const [key, draft] of issueDrafts) {
      if (draft.id === id) issueDrafts.delete(key);
    }
    if (issueRun === run) {
      issueList = issueList.filter(item => item.id !== id);
      if (issueEditing === id) issueEditing = null;
      $('issueStatus').textContent = '';
    }
  } catch (error) {
    if (issueRun === run) $('issueStatus').textContent = error.message;
  } finally {
    issueSaving = false;
    renderIssues();
  }
}
async function saveIssueOperation(run, issue, body) {
  const saved = await api(issue ? `/runs/${run.id}/issues/${issue.id}` : `/runs/${run.id}/issues`, {
    method: issue ? 'PATCH' : 'POST', headers: {'Content-Type': 'application/json'},
    body: JSON.stringify(body),
  });
  if (issueRun === run) {
    const index = issueList.findIndex(item => item.id === saved.id);
    if (index < 0) issueList.unshift(saved);
    else issueList[index] = saved;
    renderIssues();
  }
  return saved;
}

function openIssueManager(id) {
  const issue = issueList.find(item => item.id === id);
  if (!issue) return;
  const dialog = $('issueManageDialog');
  const run = issueRun;
  const show = () => openIssueManager(id);
  const update = async body => {
    const actions = [...dialog.querySelectorAll('button')];
    for (const control of actions) control.disabled = true;
    try {
      await saveIssueOperation(run, issue, body);
      show();
    } catch (error) {
      $('issueManageError').textContent = error.message;
    } finally {
      for (const control of actions) control.disabled = false;
    }
  };
  $('issueManageDescription').textContent = issue.description;
  $('issueManageError').textContent = '';
  $('issueDescriptionEditor').hidden = true;
  $('issueDescription').value = issue.description;
  $('issueEditDescription').onclick = () => {
    $('issueDescriptionEditor').hidden = false;
    $('issueDescription').focus();
  };
  $('issueSaveDescription').onclick = () => update({description: $('issueDescription').value.trim()});
  $('issueManageFiles').replaceChildren(...(issue.rows.length ? issue.rows.map(row => {
    const item = node('li', row.filename);
    item.append(button('移出此问题', () => {
      if (window.confirm(`将 ${row.filename} 移出此问题？`)) void update({remove: row.id});
    }));
    return item;
  }) : [node('li', '暂无关联票据')]));
  $('issueSupplement').onclick = () => {
    dialog.close();
    if (issueEditing !== id) issueSelected.clear();
    issueEditing = id;
    const linked = new Set(issue.rows.map(row => row.id));
    for (const key of linked) issueSelected.delete(key);
    issueFilter = 'unrecorded';
    renderIssues();
  };
  if (!dialog.open) dialog.showModal();
}
$('issueManageClose').onclick = () => $('issueManageDialog').close();

const recentIssues = new Map();

function openIssueArchive({run, column, selected, choices, target, mode, onSaved}) {
  const dialog = $('issueArchiveDialog');
  const destination = $('issueDestination');
  const standalone = mode === 'create';
  const recentKey = JSON.stringify([run.id, column]);
  const recent = recentIssues.get(recentKey);
  const ordered = [...choices].sort((first, second) =>
    Number(second.id === recent) - Number(first.id === recent));
  options(destination, [...ordered.map(issue => [
    issue.id, issue.id === recent ? '最近使用 · ' + issue.description : issue.description,
  ]), ['', '新建并归档']], target?.id);
  if (standalone) destination.value = '';
  $('issueDestinationLabel').hidden = standalone;
  destination.disabled = standalone || Boolean(target);
  $('issueArchiveTitle').textContent = standalone ? '新建问题'
    : mode === 'ticket' ? '归档当前票据' : '归档所选票据';
  $('issueArchiveSummary').textContent = standalone ? column : `${column} · ${selected.length} 张票据`;
  $('issueCreateDescription').value = $('issueArchiveError').textContent = '';
  const refresh = () => {
    $('issueCreateLabel').hidden = Boolean(destination.value);
    $('issueArchiveConfirm').textContent = standalone ? '保存问题'
      : destination.value ? '确认归档' : '新建并归档';
    $('issueArchiveConfirm').disabled = issueSaving || (!destination.value && !$('issueCreateDescription').value.trim());
  };
  destination.onchange = $('issueCreateDescription').oninput = refresh;
  $('issueArchiveConfirm').onclick = async () => {
    const issue = ordered.find(item => item.id === destination.value);
    issueSaving = true;
    $('issueArchiveCancel').disabled = true;
    destination.disabled = $('issueCreateDescription').disabled = true;
    refresh();
    try {
      const saved = await saveIssueOperation(run, issue, issue ? {add: selected}
        : {column, description: $('issueCreateDescription').value.trim(), cells: selected});
      if (!standalone) recentIssues.set(recentKey, saved.id);
      dialog.close();
      onSaved?.(saved);
    } catch (error) {
      $('issueArchiveError').textContent = error.message;
    } finally {
      issueSaving = false;
      $('issueArchiveCancel').disabled = $('issueCreateDescription').disabled = false;
      destination.disabled = standalone || Boolean(target);
      refresh();
      if (issueRun === current) renderIssues();
    }
  };
  refresh();
  dialog.showModal();
}

$('issueNewStandalone').onclick = () => openIssueArchive({
  run: issueRun, column: issueColumn, selected: [], choices: [], mode: 'create',
});
function openBatchIssueArchive(target) {
  const run = issueRun;
  const selected = [...issueSelected].filter(id => !target?.rows.some(row => row.id === id));
  if (!selected.length) return;
  openIssueArchive({run, column: issueColumn, selected,
    choices: [target],
    target,
    onSaved: () => {
      if (issueRun !== run) return;
      issueSelected.clear();
      rememberIssueDraft();
    },
  });
}
$('issueArchiveCancel').onclick = () => $('issueArchiveDialog').close();
$('issueArchiveDialog').oncancel = event => { if (issueSaving) event.preventDefault(); };

function refreshDetailIssue(preferred, issueOnly = workspaceMode === 'issues') {
  const cells = issueCandidates().filter(cell => cell.document === selectedDoc &&
    (!issueOnly || cell.column === issueColumn));
  $('detailIssueFieldLabel').hidden = issueOnly;
  options($('detailIssueField'), cells.map(cell => [String(cell.id), documentFieldName(cell)]), String(preferred));
  $('detailIssue').hidden = !cells.length;
  const selected = $('detailIssueField').value;
  const linked = issueRun === current ? issueList.filter(issue =>
    issue.rows.some(row => String(row.id) === selected)) : [];
  $('detailIssueLinked').textContent = linked.length
    ? `已关联问题：${linked.map(issue => issue.description).join('；')}` : '';
  const select = $('detailIssueSelect');
  select.hidden = issueRun !== current || workspaceMode !== 'issues';
  select.onclick = () => {
    const cell = cells.find(item => String(item.id) === $('detailIssueField').value);
    if (!cell) return;
    if (cell.column !== issueColumn) selectIssueColumn(cell.column);
    const target = issueList.find(issue => issue.id === issueEditing);
    if (target?.rows.some(row => row.id === cell.id)) {
      notify('当前票据已关联到此问题', false, true);
      return;
    }
    issueSelected.add(cell.id);
    rememberIssueDraft();
    renderIssues();
    notify('已加入本次归档', false, true);
  };
}

$('detailIssueField').onchange = () => refreshDetailIssue($('detailIssueField').value);

$('detailIssueForm').onsubmit = event => {
  event.preventDefault();
  void action($('detailIssueSave'), async () => {
    const run = current;
    const document = selectedDoc;
    const cell = issueCandidates().find(item =>
      String(item.id) === $('detailIssueField').value && item.document === document);
    if (!cell) throw new Error('请选择问题字段');
    const issues = await api(`/runs/${run.id}/issues`);
    if (current !== run || selectedDoc !== document || !$('detail').open) return;
    openIssueArchive({run, column: cell.column, selected: [cell.id], mode: 'ticket',
      choices: issues.filter(issue => issue.column === cell.column &&
        !issue.rows.some(row => row.id === cell.id)),
      onSaved: saved => {
        if (current === run && selectedDoc === document && $('detail').open) {
          refreshDetailIssue(cell.id);
          if (issueRun !== run) {
            $('detailIssueLinked').textContent = [ $('detailIssueLinked').textContent,
              saved.description ].filter(Boolean).join('；');
          }
          notify('已归档当前票据', false, true);
        }
      },
    });
  }, true)();
};
