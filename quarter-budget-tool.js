(() => {
  'use strict';
  const $ = id => document.getElementById(id), C = window.QuarterBudgetCore, I = window.QuarterBudgetImport, Cache = window.QuarterBudgetCache;
  const roles = ['negotiated','ledger','budget','manualBudget'];
  const filterIds = ['filter-month','filter-category','filter-status','filter-excluded','filter-result'];
  const previewHeaders = ['预估付款月份','分类','跟单员','供应商名称','付款主体','对公付款0A流程号','摘要','申请付款金额','付款时间','系统预算金额','手工预算金额','差异金额','核对结果','系统来源','手工来源','备注与处理依据','核对处理'];
  const columnFilters = previewHeaders.map(() => '');
  const selectColumns = new Set([0,1,2,3,4,12,16]), amountColumns = new Set([7,9,10,11]);
  const resultFilterValues = ['一致','不一致','待确认'];
  const differentResults = new Set(['金额差异','仅系统有','仅手工有','金额待核对']);
  const resultFilterValue = status => status === '一致' ? '一致' : differentResults.has(status) ? '不一致' : '';
  const matchesResultFilter = (status,pending,query) => !query || (query === '待确认' ? pending : resultFilterValue(status) === query);
  const pageSize = 20;
  let previewRows = [], currentPage = 1;
  const labels = {negotiated:'付款节奏',ledger:'资金台账',budget:'预估预算',manualBudget:'手工下月预算'};
  const sources = Object.fromEntries(roles.map(role => [role,{book:null,filename:'',fingerprint:'',importedAt:'',state:'empty',error:'',version:0,sheets:[]} ]));
  let result = null, decisions = {}, matches = {}, exporting = false, restoring = true, monthEdited = false;
  let choiceGeneration = 0, pendingChoiceSaves = 0, syncingChoices = false, syncRequested = false;
  let choiceSaveTask = null;
  let unsavedChoicePatch = {decisions:{},matches:{}};
  const versionKey = 'quarter-budget-export-versions', memoryVersions = {};
  const esc = value => String(value ?? '').replace(/[&<>"']/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
  const message = value => typeof value === 'string' ? value : value?.message || String(value ?? '');
  const month = key => key ? String(key).replace(/^(\d{4})-(\d{2})$/, '$1年$2月') : '月份待核对';
  const money = cents => cents === null || cents === undefined ? '' : C.formatMoney(cents);
  function paymentDateText(value) {
    const text = String(value ?? ''), date = /^\d{4}-\d{2}-\d{2}$/.test(text) ? new Date(text + 'T00:00:00Z') : null;
    if (!date || !Number.isFinite(date.getTime()) || date.toISOString().slice(0,10) !== text || text < '1900-01-01') return text;
    return text.replace(/^(\d{4})-(\d{2})-(\d{2})$/,'$1年$2月$3日');
  }
  const ownerText = record => String(record.owner ?? '').trim() || '未填写';
  const sourceText = record => {
    const s = record?.source || {};
    return [s.file, s.sheet, s.row != null ? '第' + s.row + '行' : '', s.part != null && s.part !== '' ? '分期' + s.part : ''].filter(Boolean).join(' / ');
  };
  function currentInputs() {
    return Object.fromEntries(roles.filter(role => sources[role].book).map(role => [role,{book:sources[role].book,filename:sources[role].filename,fingerprint:sources[role].fingerprint}]));
  }
  function syncBudgetMonth() {
    if (!monthEdited) {
      const next = C.resolveBudgetStartMonth(currentInputs());
      if ($('budgetStartMonth').value && $('budgetStartMonth').value !== next) clearChoices();
      $('budgetStartMonth').value = next;
    }
  }
  function settings() {
    return {schema:2,budgetStartMonth:$('budgetStartMonth').value,monthEdited,decisions:structuredClone(decisions),matches:{...matches},fingerprints:Object.fromEntries(roles.filter(role => sources[role].book).map(role => [role,sources[role].fingerprint]))};
  }
  async function cacheWork(operation) {
    try { await operation(); $('cache-status').textContent = '文件与核对选择已保存在本机浏览器；不上传服务器。'; return true; }
    catch (error) { $('cache-status').textContent = '本机缓存未能更新：' + message(error) + '。本次文件仍可使用；刷新后可能恢复上次缓存。'; return false; }
  }
  function clearChoices() { choiceGeneration++; decisions = {}; matches = {}; unsavedChoicePatch = {decisions:{},matches:{}}; columnFilters.fill(''); currentPage = 1; }
  function sameChoiceContext(saved) {
    return saved?.schema === 2 && saved.budgetStartMonth === $('budgetStartMonth').value && roles.every(role => (saved.fingerprints?.[role] || '') === (sources[role].fingerprint || ''));
  }
  function hasReasonDraft() {
    const el = document.activeElement;
    const field = {reason:'reason','estimated-payment-date':'estimatedPaymentDate'}[el?.dataset.action];
    return Boolean(field && el.value !== (decisions[el.dataset.recordId]?.[field] || ''));
  }
  function adoptChoices(saved) {
    const nextDecisions = Object.fromEntries(Object.entries(saved.decisions || {}).filter(([,v]) => v && ['','是','否'].includes(v.excluded) && typeof v.reason === 'string' && (v.estimatedPaymentDate === undefined || typeof v.estimatedPaymentDate === 'string')));
    const nextMatches = Object.fromEntries(Object.entries(saved.matches || {}).filter(([,v]) => typeof v === 'string'));
    if (JSON.stringify(decisions) === JSON.stringify(nextDecisions) && JSON.stringify(matches) === JSON.stringify(nextMatches)) return false;
    const preview = $('preview'), left = preview.scrollLeft, top = preview.scrollTop;
    decisions = nextDecisions; matches = nextMatches; refresh(); preview.scrollTo(left,top);
    return true;
  }
  async function syncChoices() {
    if (!syncRequested || syncingChoices || restoring || exporting || pendingChoiceSaves || Object.values(unsavedChoicePatch).some(patch => Object.keys(patch).length) || !result || hasReasonDraft()) return;
    syncRequested = false; syncingChoices = true; controls();
    const generation = choiceGeneration;
    try {
      const saved = await Cache.loadState();
      if (generation !== choiceGeneration || exporting || pendingChoiceSaves || hasReasonDraft()) { syncRequested = true; return; }
      if (!sameChoiceContext(saved)) {
        $('cache-status').textContent = '其他页面已更新来源文件或预算起月；本页保留当前内容，请刷新后使用最新文件。';
        return;
      }
      if (adoptChoices(saved)) $('cache-status').textContent = '已同步其他页面的核对选择，已确认的同笔款项无需再次确认。';
    } catch (error) { $('cache-status').textContent = '暂时无法同步其他页面：' + message(error) + '。当前内容保留。'; }
    finally { syncingChoices = false; controls(); if (syncRequested) void syncChoices(); }
  }
  function requestChoiceSync() { syncRequested = true; void syncChoices(); }
  async function saveChoices(beforeDecisions,beforeMatches) {
    const snapshot = settings(); choiceGeneration++;
    const patch = (before,after) => Object.fromEntries([...new Set([...Object.keys(before),...Object.keys(after)])].filter(id => JSON.stringify(before[id]) !== JSON.stringify(after[id])).map(id => [id,after[id] ?? null]));
    Object.assign(unsavedChoicePatch.decisions,patch(beforeDecisions,snapshot.decisions));
    Object.assign(unsavedChoicePatch.matches,patch(beforeMatches,snapshot.matches));
    return flushChoices();
  }
  function flushChoices() {
    if (choiceSaveTask) return choiceSaveTask;
    choiceSaveTask = (async () => {
      pendingChoiceSaves++; controls();
      let success = false;
      try {
        while (Object.values(unsavedChoicePatch).some(patch => Object.keys(patch).length)) {
          const snapshot = settings(), generation = choiceGeneration, pendingPatch = structuredClone(unsavedChoicePatch), backlog = unsavedChoicePatch;
          let saved;
          success = await cacheWork(async () => { saved = await Cache.updateChoices(snapshot,pendingPatch); });
          if (!success) break;
          if (backlog !== unsavedChoicePatch || !sameChoiceContext(snapshot)) continue;
          for (const kind of ['decisions','matches']) for (const [id,value] of Object.entries(pendingPatch[kind])) if (JSON.stringify(unsavedChoicePatch[kind][id]) === JSON.stringify(value)) delete unsavedChoicePatch[kind][id];
          if (generation === choiceGeneration && sameChoiceContext(saved) && !exporting && !hasReasonDraft()) adoptChoices(saved);
        }
      } finally { pendingChoiceSaves--; controls(); if (success) requestChoiceSync(); }
    })().finally(() => { choiceSaveTask = null; });
    return choiceSaveTask;
  }
  function clearResult() {
    result = null;
    previewRows = [];
    $('result').hidden = true;
    $('download').disabled = true;
    $('warning-panel').hidden = true;
    for (const id of ['preview','warnings','detail-issues','deleted-list','comparison-totals']) $(id).replaceChildren();
    $('record-count').textContent = $('visible-count').textContent = '0';
    $('comparison-panel').hidden = true;
  }
  function controls() {
    for (const role of roles) {
      $(role + 'File').disabled = restoring || exporting;
      $('clear-' + role).hidden = sources[role].state === 'empty';
      $('clear-' + role).disabled = restoring || exporting;
      $('required-' + role).textContent = role !== 'manualBudget' ? '必需' : '可选';
    }
    $('budgetStartMonth').disabled = $('clear-cache').disabled = restoring || exporting;
    $('download').disabled = restoring || exporting || !result || result.canExport === false;
    $('download-monthly').disabled = $('download').disabled;
    $('month-download-confirm').disabled = $('download').disabled || !$('month-download-options').querySelector('input:checked');
    for (const el of $('month-download-dialog').querySelectorAll('input,button:not(#month-download-confirm)')) el.disabled = restoring || exporting;
    for (const el of $('result').querySelectorAll('[data-action]')) el.disabled = restoring || exporting;
  }
  function reference(role) {
    const s = sources[role];
    let text = (s.state === 'ready' ? '已读取：' : '') + (s.filename || '尚未引用文件');
    if (s.state === 'reading') text += '\n正在读取…';
    if (s.importedAt) text += '\n引用时间：' + new Date(s.importedAt).toLocaleString('zh-CN',{timeZone:'Asia/Shanghai',hour12:false});
    const sheets = s.sheets.filter(sheet => typeof sheet === 'string' || !sheet.skipped).map(sheet => typeof sheet === 'string' ? sheet : sheet.name || sheet.sheet || '').filter(Boolean);
    if (sheets.length) text += '\n工作表：' + sheets.join('、');
    if (s.state === 'error') text += '\n读取失败：' + s.error;
    $('reference-' + role).textContent = text;
    const brief = $('filename-' + role);
    brief.textContent = (s.state === 'reading' ? '读取中：' : s.state === 'error' ? '读取失败：' : s.state === 'ready' ? '已读取：' : '') + (s.filename || '尚未引用文件');
    brief.title = text;
  }
  async function readBook(input) {
    let bytes = input;
    const signature = new Uint8Array(bytes.buffer || bytes, bytes.byteOffset || 0, Math.min(2,bytes.byteLength));
    if (signature[0] === 0x50 && signature[1] === 0x4b) {
      const zip = await JSZip.loadAsync(bytes);
      let changed = false;
      for (const path of Object.keys(zip.files).filter(p => /^xl\/worksheets\/[^/]+\.xml$/.test(p))) {
        const xml = await zip.file(path).async('string');
        const next = xml.replace(/<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g, (cell, attrs, content) => {
          if (content === undefined || !/\bt="str"/.test(attrs) || !/<f(?:\s|>|\/)/.test(content) || /<v(?:\s|>|\/)/.test(content)) return cell;
          changed = true;
          return '<c' + attrs.replace(/\s+t="str"/, '') + '>' + content + '</c>';
        });
        if (next !== xml) zip.file(path, next);
      }
      if (changed) bytes = await zip.generateAsync({type:'uint8array'});
    }
    return XLSX.read(bytes,{type:'array',cellStyles:true,cellNF:true,cellFormula:true,cellDates:false,sheetStubs:true});
  }
  async function parseFile(role, entry) {
    if (!/\.xlsx?$/i.test(entry.filename || '')) throw new Error('请选择 .xlsx 或 .xls 文件');
    if (!entry.bytes || !entry.bytes.byteLength) throw new Error('文件为空，请重新选择');
    if (entry.bytes.byteLength > 60 * 1024 * 1024) throw new Error('文件超过 60 MB，请缩小后重新上传');
    const digest = await crypto.subtle.digest('SHA-256',entry.bytes);
    const fingerprint = [...new Uint8Array(digest)].map(v => v.toString(16).padStart(2,'0')).join('');
    if (entry.fingerprint && entry.fingerprint !== fingerprint) throw new Error('缓存文件校验失败，请重新上传');
    const book = await readBook(entry.bytes);
    const parsed = I.parse({book,filename:entry.filename,fingerprint},role,{budgetStartMonth:$('budgetStartMonth').value});
    const fatal = (parsed.errors || []).filter(error => !['AMOUNT_FORMULA_ERROR','INVALID_AMOUNT','MISSING_AMOUNT'].includes(error.code));
    if (fatal.length) throw new Error(fatal.map(error => {
      const at = [error?.source?.file,error?.source?.sheet,error?.cell || (error?.source?.row ? '第' + error.source.row + '行' : '')].filter(Boolean).join(' / ');
      return (at ? at + '：' : '') + message(error);
    }).join('\n'));
    return {book,fingerprint,sheets:parsed.sheets || [],warnings:parsed.warnings || []};
  }
  function updateFilter(id, values, label) {
    const select = $(id), previous = select.value;
    select.innerHTML = '<option value="">全部</option>' + [...new Set(values)].map(value => '<option value="' + esc(value) + '">' + esc(label(value)) + '</option>').join('');
    if ([...select.options].some(option => option.value === previous)) select.value = previous;
  }
  function paymentDateControl(record) {
    if (record.excluded === '是' || decisions[record.id]?.excluded === '是' || !record.requiresEstimatedPaymentDate && C.isAccuratePaymentDate(record.paymentTime)) return '';
    const value = decisions[record.id]?.estimatedPaymentDate;
    return '<label>预计付款日期（必填）<input type="date" min="1900-01-01" max="9999-12-31" required aria-label="' + esc(record.supplier + '：预计付款日期') + '" data-action="estimated-payment-date" data-record-id="' + esc(record.id) + '" value="' + esc(C.isAccuratePaymentDate(value) ? value : '') + '"></label><small>缺少准确付款日期；保留本笔时须补填后下载。</small>';
  }
  function decisionControl(record, merged = false, comparison = '', includeDate = true) {
    const value = decisions[record.id]?.excluded || '';
    const manual = record.source?.role === 'manualBudget' && !record.isForecast;
    const defaultLabel = manual ? '待核对（暂不计入系统预算）' : comparison === '一致' ? '一致，自动通过' : differentResults.has(comparison) ? '待确认（当前保留）' : '按当前规则（' + (record.excluded === '是' ? '剔除' : '保留') + '）';
    return (merged ? '<p class="confirmed-choice">' + (record.excluded === '是' ? '已按合并确认排除重复来源' : '已确认保留，无需再次确认') + '；需要修改时可调整上方合并选择。</p>' : '<select aria-label="' + esc(record.supplier + '：保留或剔除') + '" data-action="decision" data-record-id="' + esc(record.id) + '"><option value=""' + (!value ? ' selected' : '') + '>' + defaultLabel + '</option><option value="否"' + (value === '否' ? ' selected' : '') + '>' + (manual ? '保留，补入系统预算' : '保留') + '</option><option value="是"' + (value === '是' ? ' selected' : '') + '>' + (manual ? '剔除，不纳入系统预算' : '剔除') + '</option></select>') + '<input type="text" maxlength="2000" aria-label="' + esc(record.supplier + '：核对说明') + '" data-action="reason" data-record-id="' + esc(record.id) + '" placeholder="' + (manual ? '填写核对说明；仅填说明不会补入预算' : '填写核对说明；剔除异常金额时必填原因') + '" value="' + esc(decisions[record.id]?.reason || '') + '">' + (includeDate ? paymentDateControl(record) : '');
  }
  function reviewControl(record, group, comparison = '', comparisonId = '') {
    const relevant = (result.issues || []).filter(i => (i.recordIds || []).includes(record.id) && (i.type !== 'comparison' || i.comparisonId === comparisonId));
    const candidates = new Map(relevant.flatMap(i => i.candidates || []).map(c => [c.id,c.label]));
    if (matches[record.id] && !candidates.has(matches[record.id])) candidates.set(matches[record.id],'已确认的付款凭据');
    const evidence = candidates.size ? '<label>付款凭据<select aria-label="' + esc(record.supplier + '：付款凭据') + '" data-action="evidence" data-record-id="' + esc(record.id) + '"><option value="">暂不指定，按现有证据核对</option>' + [...candidates].map(([key,label]) => '<option value="' + esc(key) + '"' + (matches[record.id] === key ? ' selected' : '') + '>' + esc(label) + '</option>').join('') + '</select></label>' : '';
    const issueLabels = {duplicate:'疑似重复',comparison:'不一致行确认',amount:'金额异常',paymentDate:'付款日期待补填',evidence:'付款依据待核对',error:'读取异常'};
    const notes = relevant.map(i => '<details class="review-note"' + (i.blocking && !i.resolved ? ' open' : '') + '><summary>' + esc(issueLabels[i.type] || '核对提示') + (i.blocking ? (i.resolved ? '（已处理）' : '（待处理）') : '') + '</summary><p>' + esc(i.message) + '</p></details>').join('');
    const automatic = comparison === '一致' ? '<p class="confirmed-choice">' + (record.excluded !== '是' && !C.isAccuratePaymentDate(record.paymentTime) ? '金额一致；仍须补填预计付款日期。' : '金额一致，自动通过，无需确认。') + '</p>' : '';
    return automatic + (group ? duplicateControl(group,!differentResults.has(comparison)) : '') + decisionControl(record,group && duplicateSelection(group).startsWith('keep:'),comparison) + evidence + '<small>付款状态：' + esc(record.status || '未填写') + '；' + (record.excluded === '是' ? '已剔除' : '保留') + '</small>' + notes + '<p class="row-source record-source">' + esc(sourceText(record)) + '</p>';
  }
  function duplicateControl(group, optional = false) {
    const first = group.records[0], value = duplicateSelection(group);
    const options = '<option value=""' + (!value ? ' selected' : '') + '>' + (optional ? '未调整（可选）' : '待确认') + '</option>' + (group.canMerge ? group.records.map(r => '<option value="' + esc('keep:' + r.id) + '"' + (value === 'keep:' + r.id ? ' selected' : '') + '>合并，保留' + esc((labels[r.source.role] || '来源') + ' / ' + r.source.sheet + ' 第' + r.source.row + '行' + (!r.monthKey ? '（月份待核对）' : '')) + '</option>').join('') : '') + '<option value="separate"' + (value === 'separate' ? ' selected' : '') + '>不合并，各自保留</option>' + (value === 'custom' ? '<option value="custom" selected disabled>已逐笔处理</option>' : '');
    const keptId = value.startsWith('keep:') ? value.slice(5) : '';
    const source = '<details class="' + (keptId ? 'merged-sources' : 'duplicate-sources') + '"><summary>' + esc(keptId ? '已合并' + group.records.length + '条来源' : group.records.length + '条疑似重复来源') + '</summary>' + group.records.map(r => '<p class="row-source" data-source-record-id="' + esc(r.id) + '">' + esc([sourceText(r),'跟单员：' + ownerText(r),'付款月份：' + C.monthLabel(r),r.summary,r.category,(r.cents == null ? '金额待核对' : money(r.cents)) + ' / ' + (r.status || '状态未填'),r.oa ? 'OA：' + r.oa : '无OA号',keptId ? (r.id === keptId ? '本行保留' : '合并来源，不重复计入') : ''].filter(Boolean).join('\n')) + '</p>').join('') + '</details>';
    return '<label>是否重复<select aria-label="' + esc(first.supplier + '：是否合并') + '" data-action="merge-group" data-group-id="' + esc(group.id) + '">' + options + '</select></label>' + (group.restriction ? '<small>' + esc(group.restriction) + '</small>' : '') + (group.monthInferred ? '<small>分组含月份未填来源，原月份保留。</small>' : '') + source;
  }
  function duplicateSelection(group) {
    const entries = group.records.map(r => decisions[r.id]);
    if (entries.every(entry => !entry?.excluded && !entry?.reason)) return '';
    if (entries.every(entry => entry?.excluded === '否' && entry.reason?.trim())) return 'separate';
    const kept = C.confirmedDuplicateRecord(group,decisions);
    if (kept) return 'keep:' + kept.id;
    return 'custom';
  }
  function comparisonStatus(record, group) {
    if (group) return group.status;
    if (!result.comparison) return '未上传手工预算';
    if (record.monthKey !== result.comparison.monthKey) return '非对比月份';
    return record.excluded === '是' ? '已剔除' : '未参与对比';
  }
  function reviewStatus(record, group, comparison = '') {
    if (record.excluded === '是') return '已剔除';
    if (!C.isAccuratePaymentDate(record.paymentTime)) return '待补填付款日期';
    if (group) {
      const choice = duplicateSelection(group);
      if (choice.startsWith('keep:')) return '已合并';
      if (choice === 'separate') return '不合并，各自保留';
    }
    return decisions[record.id]?.excluded === '否' ? '已确认保留' : comparison === '一致' ? '一致，自动通过' : differentResults.has(comparison) ? '待确认不一致' : '保留（无需确认）';
  }
  function renderColumnFilters() {
    for (const select of $('preview').querySelectorAll('select[data-column-filter]')) {
      const col = Number(select.dataset.columnFilter);
      const values = col === 12 ? resultFilterValues : [...new Set(previewRows.map(row => row.values[col] || '@blank'))];
      if (col !== 12) {
        if (columnFilters[col] && !values.includes(columnFilters[col])) values.push(columnFilters[col]);
        values.sort((a,b) => a.localeCompare(b,'zh-CN',{numeric:true}));
      }
      select.innerHTML = '<option value="">全部</option>' + values.map(value => '<option value="' + esc(value) + '">' + esc(value === '@blank' ? '（空白）' : value) + '</option>').join('');
      select.value = columnFilters[col];
    }
  }
  function applyColumnFilters() {
    const table = $('preview').querySelector('table');
    if (!table) return;
    const normalize = (value,col) => amountColumns.has(col) ? value.replace(/[,，\s]/g,'') : value.toLocaleLowerCase();
    const filtered = previewRows.filter(row => columnFilters.every((query,col) => {
      if (!query.trim()) return true;
      if (col === 12) return matchesResultFilter(row.values[col],row.pending,query);
      const value = row.values[col];
      if (selectColumns.has(col)) return query === '@blank' ? !value : value === query;
      if (/^[（(]空白[）)]$/.test(query.trim())) return !value;
      return normalize(value,col).includes(normalize(query.trim(),col));
    }));
    const pageCount = Math.max(1,Math.ceil(filtered.length / pageSize));
    currentPage = Math.min(currentPage,pageCount);
    const start = (currentPage - 1) * pageSize, pageRows = filtered.slice(start,start + pageSize);
    table.tBodies[0].replaceChildren(...pageRows.map(row => row.element));
    $('visible-count').textContent = filtered.length;
    $('preview-empty').hidden = filtered.length > 0;
    $('page-info').textContent = (filtered.length ? '第 ' + (start + 1) + '–' + (start + pageRows.length) + ' 条，' : '') + '共 ' + filtered.length + ' 条 · 每页 20 行';
    $('page-select').innerHTML = Array.from({length:pageCount},(_,i) => '<option value="' + (i + 1) + '">第 ' + (i + 1) + ' / ' + pageCount + ' 页</option>').join('');
    $('page-select').value = currentPage;
    $('page-select').disabled = pageCount === 1;
    $('page-prev').disabled = currentPage === 1;
    $('page-next').disabled = currentPage === pageCount;
    for (const control of table.querySelectorAll('[data-column-filter]')) control.classList.toggle('filter-active',Boolean(columnFilters[Number(control.dataset.columnFilter)]));
    controls();
    schedulePreviewHeight();
  }
  const hostFrame = window.frameElement, viewportWindow = hostFrame?.ownerDocument.defaultView || window;
  let heightUpdate = 0;
  function schedulePreviewHeight() {
    if (heightUpdate) return;
    heightUpdate = requestAnimationFrame(() => {
      heightUpdate = 0;
      if (!result || $('result').hidden || hostFrame && !hostFrame.getClientRects().length) return;
      const preview = $('preview');
      // Use the browser viewport, not the content-sized iframe, to avoid height feedback.
      const top = preview.getBoundingClientRect().top + (hostFrame?.getBoundingClientRect().top || 0);
      const height = Math.max(180,viewportWindow.innerHeight - Math.max(0,top) - $('detail-pagination').offsetHeight - 28);
      const value = Math.floor(height) + 'px';
      if (preview.style.maxHeight !== value) preview.style.maxHeight = value;
    });
  }
  const layoutObserver = new ResizeObserver(schedulePreviewHeight);
  layoutObserver.observe(document.body);
  if (hostFrame) layoutObserver.observe(hostFrame);
  viewportWindow.addEventListener('resize',schedulePreviewHeight);
  viewportWindow.addEventListener('scroll',schedulePreviewHeight,{passive:true});
  if (hostFrame) window.addEventListener('resize',schedulePreviewHeight);
  function renderPreview() {
    if (!result) return;
    const pendingIssues = (result.issues || []).filter(issue => issue.blocking && !issue.resolved);
    const pendingRecords = new Set(pendingIssues.filter(issue => issue.type !== 'comparison').flatMap(issue => issue.recordIds || []));
    const pendingComparisons = new Set(pendingIssues.filter(issue => issue.type === 'comparison').map(issue => issue.comparisonId));
    const isPending = (id, comparison) => pendingRecords.has(id) || pendingComparisons.has(comparison?.id);
    // An unusable manual comparison amount remains blocking even after exclusion.
    for (const row of result.comparison?.rows || []) if (row.systemCents == null || row.manualCents == null) {
      for (const id of [row.systemRecordId,row.manualRecordId]) if (id) pendingRecords.add(id);
    }
    const duplicateGroups = new Map(), folded = new Set();
    for (const group of C.duplicateReviewGroups(result)) {
      for (const record of group.records) duplicateGroups.set(record.id,group);
      const choice = duplicateSelection(group);
      if (choice.startsWith('keep:')) for (const record of group.records) if (record.id !== choice.slice(5)) folded.add(record.id);
    }
    const comparison = result.comparison, recordsById = new Map(result.records.map(r => [r.id,r]));
    const shiftedManual = row => !row.systemRecordId && recordsById.get(row.manualRecordId)?.excluded === '否' && recordsById.get(row.manualRecordId).monthKey !== row.monthKey;
    const comparisons = new Map((comparison?.rows || []).filter(row => row.systemRecordId || recordsById.has(row.manualRecordId) && !shiftedManual(row)).map(row => [row.systemRecordId || row.manualRecordId,row]));
    updateFilter('filter-result',resultFilterValues,value => value);
    const matchesMonth = record => {
      const selected = $('filter-month').value, group = comparisons.get(record.id);
      return !selected || (record.monthKey || '@undated') === selected || !record.monthKey && group?.comparisonNote && group.monthKey === selected;
    };
    const rows = result.records.filter(r => ($('filter-excluded').value === '是' || !folded.has(r.id)) && matchesMonth(r) && (!$('filter-category').value || (r.category || '@empty') === $('filter-category').value) && (!$('filter-status').value || (r.status || '@empty') === $('filter-status').value) && (!$('filter-excluded').value || r.excluded === $('filter-excluded').value) && matchesResultFilter(comparisonStatus(r,comparisons.get(r.id)),isPending(r.id,comparisons.get(r.id)),$('filter-result').value));
    const comparisonCells = group => [...[group.systemCents,group.manualCents,group.differenceCents].map(v => v == null ? '金额待核对' : money(v)),group.status,...[group.systemSources,group.manualSources].map(list => (list || []).map(source => sourceText({source})).join('\n'))].map((v,i) => '<td class="comparison-cell' + (i < 3 ? ' detail-money' : '') + '">' + esc(v) + '</td>').join('');
    const detailRow = (record,group) => {
      const values = [C.monthLabel(record),record.category,record.owner,record.supplier,record.subject,record.oa,record.summary,record.cents == null ? '金额待核对' : money(record.cents),paymentDateText(record.paymentTime)];
      const style = record.excluded === '是' ? 'excluded' : record.related ? 'related' : record.status === '已支付' ? 'paid' : '';
      const systemAmount = record.excluded === '是' ? money(0) : record.cents == null ? '金额待核对' : money(record.cents);
      const extra = group ? comparisonCells(group) : [systemAmount,'','',comparisonStatus(record),sourceText(record),''].map((v,i) => '<td' + (i === 0 ? ' class="detail-money"' : '') + '>' + esc(v) + '</td>').join('');
      return '<tr class="' + style + (group && group.status !== '一致' ? ' comparison-difference' : '') + '" data-pending="' + isPending(record.id,group) + '" data-record-id="' + esc(record.id) + '" data-status="' + esc(record.status) + '" data-excluded="' + esc(record.excluded) + '"' + (group ? ' data-comparison-key="' + esc(group.id) + '"' : '') + '>' + values.map((v,i) => '<td' + (i === 7 ? ' class="detail-money"' : '') + '>' + esc(v) + '</td>').join('') + extra + '<td class="row-notes">' + esc([record.notes,group?.comparisonNote].filter(Boolean).join('\n')) + '</td><td class="row-action" data-review-status="' + esc(reviewStatus(record,duplicateGroups.get(record.id),comparisonStatus(record,group))) + '">' + reviewControl(record,duplicateGroups.get(record.id),comparisonStatus(record,group),group?.id) + '</td></tr>';
    };
    const content = [], included = new Set(), visibleRecords = new Map(rows.map(r => [r.id,r]));
    for (const entry of comparison?.rows || []) {
      if (entry.systemRecordId) {
        const record = visibleRecords.get(entry.systemRecordId);
        if (record) { included.add(record.id); content.push(detailRow(record,entry)); }
        continue;
      }
      const existing = recordsById.get(entry.manualRecordId), shifted = shiftedManual(entry), visible = !shifted && visibleRecords.get(entry.manualRecordId);
      if (visible) { included.add(visible.id); content.push(detailRow(visible,entry)); continue; }
      if (existing && !shifted && !folded.has(existing.id)) continue;
      if (!matchesResultFilter(entry.status,isPending(entry.manualRecordId,entry),$('filter-result').value) || ($('filter-month').value && $('filter-month').value !== entry.monthKey) || ($('filter-category').value && $('filter-category').value !== (entry.category || '@empty')) || $('filter-status').value || $('filter-excluded').value) continue;
      const manual = (result.manualRecords || []).find(r => r.id === entry.manualRecordId);
      const values = [C.monthLabel(entry),entry.category,entry.owner,entry.supplier,entry.subject,entry.oa,entry.summary,entry.manualCents == null ? '金额待核对' : money(entry.manualCents),paymentDateText(entry.paymentTime)];
      const inheritedReview = entry.reviewed && !['是','否'].includes(decisions[entry.manualRecordId]?.excluded);
      const action = manual ? (shifted ? '<p class="confirmed-choice">系统预算已移至' + esc(C.monthLabel(existing)) + '；此处保留原手工预算对比。日期请在该月份付款行调整。</p>' + (entry.reviewed ? '' : decisionControl(existing,false,entry.status,false)) : inheritedReview ? '<p class="confirmed-choice">已沿用对应付款行的剔除确认，无需再次确认；需要修改时可调整原付款行。</p>' : decisionControl(manual)) + (shifted ? '' : '<small>手工原金额保留；选择保留后补入系统预算。</small>') + '<p class="row-source record-source">' + esc(sourceText(manual)) + '</p>' : '请重新读取手工预算后核对。';
      content.push('<tr class="manual-only comparison-difference" data-pending="' + isPending(entry.manualRecordId,entry) + '" data-manual-record-id="' + esc(entry.manualRecordId) + '" data-comparison-key="' + esc(entry.id) + '">' + values.map((v,i) => '<td' + (i === 7 ? ' class="detail-money"' : '') + '>' + esc(v) + '</td>').join('') + comparisonCells(entry) + '<td class="row-notes">' + esc(entry.notes) + '</td><td class="row-action" data-review-status="' + (shifted ? (entry.reviewed ? '已确认保留至' + C.monthLabel(existing) : '待确认不一致') : inheritedReview ? '已确认剔除' : '待核对（仅手工）') + '">' + action + (entry.status === '金额待核对' ? '<p>手工预算金额不可用，请修正来源文件后重新上传。</p>' : '') + '</td></tr>');
    }
    for (const record of rows) if (!included.has(record.id)) content.push(detailRow(record));
    $('preview').innerHTML = '<table class="combined-table" aria-label="付款明细核对"><thead><tr>' + previewHeaders.map((h,col) => '<th scope="col"><span class="column-title">' + esc(h) + '</span>' + (selectColumns.has(col) ? '<select' : '<input type="search" placeholder="输入筛选" title="输入关键词；输入（空白）筛选空单元格" value="' + esc(columnFilters[col]) + '"') + ' class="column-filter" data-column-filter="' + col + '" aria-label="筛选：' + esc(h) + '">' + (selectColumns.has(col) ? '</select>' : '') + '</th>').join('') + '</tr></thead><tbody>' + content.join('') + '</tbody></table><p id="preview-empty" class="empty" hidden>当前筛选没有记录。</p>';
    previewRows = [...$('preview').querySelector('tbody').rows].map(element => ({element,pending:element.dataset.pending === 'true',values:[...element.cells].map(cell => (cell.dataset.reviewStatus ?? cell.textContent).trim())}));
    renderColumnFilters();
    applyColumnFilters();
  }
  function renderComparison() {
    const comparison = result.comparison;
    $('comparison-panel').hidden = !comparison;
    if (!comparison) return;
    $('comparison-month').textContent = '（' + month(comparison.monthKey) + '）';
    const amount = value => value == null ? '待核对' : money(value);
    const total = comparison.totals;
    $('comparison-totals').innerHTML = [['系统预算金额',total.systemCents],['手工预算金额',total.manualCents],['差异金额',total.differenceCents]].map(([label,value]) => '<span>' + esc(label) + '<strong>' + esc(amount(value)) + '</strong></span>').join('');
  }
  function render() {
    $('record-count').textContent = result.records.length;
    const filterRows = [...result.records,...(result.comparison?.rows || [])];
    updateFilter('filter-month',filterRows.map(r => r.monthKey || '@undated').sort(),key => key === '@undated' ? '月份待核对' : month(key));
    updateFilter('filter-category',filterRows.map(r => r.category || '@empty'),v => v === '@empty' ? '分类未填' : v);
    updateFilter('filter-status',result.records.map(r => r.status || '@empty'),v => v === '@empty' ? '状态未填' : v);
    const warnings = [...new Set([...(result.warnings || []),...(result.comparison?.warnings || [])].map(message))];
    $('warnings').innerHTML = warnings.map(w => '<li>' + esc(w) + '</li>').join('');
    $('warning-count').textContent = warnings.length; $('warning-panel').hidden = !warnings.length;
    const recordIds = new Set([...result.records,...(result.manualRecords || [])].map(r => r.id));
    const globalIssues = (result.issues || []).filter(i => !(i.recordIds || []).some(id => recordIds.has(id)));
    $('detail-issues').innerHTML = globalIssues.map(i => '<p>' + esc(i.message) + '</p>').join('');
    $('detail-issues').hidden = !globalIssues.length;
    const deleted = result.deleted || [];
    $('deleted-count').textContent = deleted.length; $('deleted-panel').hidden = !deleted.length;
    $('deleted-list').innerHTML = deleted.map(d => '<article class="review-card"><p>' + esc(d.record?.supplier) + ' · ' + esc(money(d.record?.cents)) + ' 元</p><p class="row-source">删除来源：' + esc(sourceText(d.record)) + '</p><p>' + esc(d.reason) + '</p><p class="row-source">对应保留：' + esc((d.kept || []).map(sourceText).join('\n')) + '</p></article>').join('');
    renderComparison();
    $('result').hidden = false;
    renderPreview();
    const pending = (result.issues || []).filter(i => i.type === 'comparison' && i.blocking && !i.resolved).length;
    const pendingDates = (result.issues || []).filter(i => i.type === 'paymentDate' && i.blocking && !i.resolved).length;
    const invalid = (result.issues || []).some(i => !['comparison','paymentDate'].includes(i.type) && i.blocking && !i.resolved);
    $('status').textContent = result.canExport === false ? [pending ? '还有 ' + pending + ' 条不一致记录待确认。' : '',pendingDates ? '还有 ' + pendingDates + ' 笔付款须补填预计付款日期。' : '',invalid ? '请处理金额或文件错误后下载。' : '确认完成后即可下载。'].filter(Boolean).join(' ') : '核对完成，可以下载：' + result.records.length + ' 条明细；一致记录自动通过。';
  }
  function refresh() {
    clearResult();
    const reading = roles.filter(role => sources[role].state === 'reading');
    const failed = roles.filter(role => sources[role].state === 'error');
    syncBudgetMonth();
    const required = ['negotiated','ledger','budget'];
    const missing = required.filter(role => !sources[role].book);
    if (restoring) $('status').textContent = '正在恢复本机文件…';
    else if (reading.length) $('status').textContent = '正在读取：' + reading.map(role => labels[role]).join('、') + '…';
    else if (failed.length) $('status').textContent = failed.map(role => labels[role] + '读取失败：' + sources[role].error).join('\n');
    else if (!/^\d{4}-(0[1-9]|1[0-2])$/.test($('budgetStartMonth').value)) $('status').textContent = '请选择有效的预算起月。';
    else if (missing.length) $('status').textContent = '请上传：' + missing.map(role => labels[role]).join('、') + '。';
    else {
      try {
        const inputs = currentInputs();
        result = C.build(inputs,{budgetStartMonth:$('budgetStartMonth').value,decisions,matches});
        const ids = new Set([...result.records,...(result.manualRecords || [])].map(r => r.id));
        for (const selections of [decisions,matches]) for (const id of Object.keys(selections)) if (!ids.has(id)) delete selections[id];
        render();
      } catch (error) { clearResult(); $('status').textContent = '整理失败：' + message(error); }
    }
    controls();
  }
  if (!C || !I || !Cache || !window.XLSX || !window.JSZip || !window.QuarterBudgetExport) {
    $('status').textContent = '工具加载失败，请刷新页面后重试。';
    return;
  }
  for (const role of roles) {
    $(role + 'File').addEventListener('change',async () => {
      const file = $(role + 'File').files[0];
      if (!file || exporting || restoring) return;
      const s = sources[role], current = ++s.version;
      clearChoices();
      Object.assign(s,{book:null,filename:file.name,fingerprint:'',importedAt:'',state:'reading',error:'',sheets:[]});
      reference(role); refresh();
      // Remove the previous file first, so a failed replacement cannot restore stale decisions.
      void cacheWork(() => Cache.removeFile(role,settings()));
      try {
        if (file.size > 60 * 1024 * 1024) throw new Error('文件超过 60 MB，请缩小后重新上传');
        if (!/\.xlsx?$/i.test(file.name)) throw new Error('请选择 .xlsx 或 .xls 文件');
        const entry = {filename:file.name,bytes:await file.arrayBuffer(),importedAt:new Date().toISOString()};
        if (s.version !== current) return;
        const parsed = await parseFile(role,entry);
        if (s.version !== current) return;
        Object.assign(s,parsed,{filename:entry.filename,importedAt:entry.importedAt,state:'ready'});
        entry.fingerprint = parsed.fingerprint;
        reference(role); refresh();
        await cacheWork(() => Cache.saveFile(role,entry,settings()));
      } catch (error) {
        if (s.version !== current) return;
        Object.assign(s,{book:null,fingerprint:'',state:'error',error:message(error)});
        clearChoices(); reference(role); refresh();
        await cacheWork(() => Cache.removeFile(role,settings()));
      } finally {
        if (s.version === current) { $(role + 'File').value = ''; reference(role); refresh(); }
      }
    });
    $('clear-' + role).addEventListener('click',() => {
      if (exporting || restoring) return;
      const s = sources[role]; s.version++;
      Object.assign(s,{book:null,filename:'',fingerprint:'',importedAt:'',state:'empty',error:'',sheets:[]});
      clearChoices(); $(role + 'File').value = ''; reference(role); refresh();
      void cacheWork(() => Cache.removeFile(role,settings()));
    });
  }
  $('budgetStartMonth').addEventListener('change',() => { monthEdited = true; clearChoices(); refresh(); void cacheWork(() => Cache.saveState(settings())); });
  $('clear-cache').addEventListener('click',async () => {
    if (exporting || restoring) return;
    for (const role of roles) {
      const s = sources[role]; s.version++;
      Object.assign(s,{book:null,filename:'',fingerprint:'',importedAt:'',state:'empty',error:'',sheets:[]});
      $(role + 'File').value = ''; reference(role);
    }
    monthEdited = false; clearChoices(); refresh();
    if (await cacheWork(() => Cache.clear())) $('cache-status').textContent = '已清空本工具的本机文件和核对选择。';
  });
  $('result').addEventListener('change',event => {
    const el = event.target, id = el.dataset.recordId, action = el.dataset.action;
    if (!action || !result || exporting) return;
    const beforeDecisions = structuredClone(decisions), beforeMatches = {...matches};
    const scroll = el.closest('.preview');
    const position = scroll ? {selector:scroll.id ? '#' + scroll.id : '.review-scroll',left:scroll.scrollLeft,top:scroll.scrollTop} : null;
    if (action === 'merge-group') {
      try { decisions = C.applyDuplicateReviewDecision(result,decisions,el.dataset.groupId,el.value); }
      catch (error) { renderPreview(); controls(); $('status').textContent = '核对未保存：' + message(error); return; }
    } else {
      const record = result.records.find(r => r.id === id) || (result.manualRecords || []).find(r => r.id === id);
      if (!record) return;
      if (action === 'decision') {
        if (!el.value && !decisions[id]?.estimatedPaymentDate) delete decisions[id];
        else decisions[id] = {...decisions[id],excluded:el.value,reason:decisions[id]?.reason || ''};
      } else if (action === 'reason') {
        const group = C.duplicateReviewGroups(result).find(group => group.records.some(r => r.id === id));
        const choice = group ? duplicateSelection(group) : '';
        decisions[id] = {...decisions[id],excluded:decisions[id]?.excluded || '',reason:el.value.trim()};
        if (choice.startsWith('keep:')) decisions = C.applyDuplicateReviewDecision(result,decisions,group.id,choice);
      }
      else if (action === 'estimated-payment-date') {
        decisions[id] = {...decisions[id],excluded:decisions[id]?.excluded || '',reason:decisions[id]?.reason || '',estimatedPaymentDate:el.value};
      }
      else if (action === 'evidence') { if (el.value) matches[id] = el.value; else delete matches[id]; }
      else return;
    }
    refresh();
    if (position) document.querySelector(position.selector)?.scrollTo(position.left,position.top);
    void saveChoices(beforeDecisions,beforeMatches);
  });
  Cache.onChange(requestChoiceSync);
  window.addEventListener('focus',requestChoiceSync);
  document.addEventListener('visibilitychange',() => { if (!document.hidden) requestChoiceSync(); });
  document.addEventListener('focusout',() => { if (syncRequested) queueMicrotask(syncChoices); });
  for (const id of filterIds) $(id).addEventListener('change',() => { currentPage = 1; renderPreview(); $('preview').scrollTop = 0; });
  for (const eventName of ['input','change']) $('preview').addEventListener(eventName,event => {
    const el = event.target;
    if (!result || !el.matches('[data-column-filter]') || (el.tagName === 'INPUT' ? eventName !== 'input' : eventName !== 'change')) return;
    columnFilters[Number(el.dataset.columnFilter)] = el.value;
    currentPage = 1;
    applyColumnFilters();
    $('preview').scrollTop = 0;
  });
  $('reset-filters').addEventListener('click',() => { for (const id of filterIds) $(id).value = ''; columnFilters.fill(''); currentPage = 1; renderPreview(); $('preview').scrollTop = 0; });
  function changePage(value) { currentPage = value; applyColumnFilters(); $('preview').scrollTop = 0; }
  $('page-prev').addEventListener('click',() => changePage(currentPage - 1));
  $('page-next').addEventListener('click',() => changePage(currentPage + 1));
  $('page-select').addEventListener('change',() => changePage(Number($('page-select').value)));
  $('download-monthly').addEventListener('click',() => {
    if (!result || $('download-monthly').disabled) return;
    const months = window.QuarterBudgetExport.months(result,decisions);
    if (!months.length) { $('status').textContent = '没有可按月份下载的付款明细。'; return; }
    const current = $('filter-month').value, selected = months.some(item => item.key === current) ? current : '';
    $('month-download-options').innerHTML = months.map(item => '<label><input type="checkbox" value="' + esc(item.key) + '"' + (!selected || item.key === selected ? ' checked' : '') + '><span>' + esc(item.label) + '（' + item.count + ' 笔）</span></label>').join('');
    $('month-download-error').textContent = '';
    controls(); $('month-download-dialog').showModal();
  });
  $('month-download-options').addEventListener('change',controls);
  for (const [id,checked] of [['month-download-all',true],['month-download-none',false]]) $(id).addEventListener('click',() => {
    for (const el of $('month-download-options').querySelectorAll('input')) el.checked = checked;
    controls();
  });
  $('month-download-cancel').addEventListener('click',() => $('month-download-dialog').close());
  $('month-download-dialog').addEventListener('cancel',event => { if (exporting) event.preventDefault(); });
  function nextDownload() {
    const date = new Intl.DateTimeFormat('sv-SE',{timeZone:'Asia/Shanghai',year:'numeric',month:'2-digit',day:'2-digit'}).format(new Date());
    const key = versionKey, counter = key + ':' + date;
    let versions = {}, previous = memoryVersions[counter] || 0;
    // Both downloads now share a filename; continue from the larger old counter.
    for (const storageKey of [key,key + '-monthly-detail']) {
      try {
        const saved = JSON.parse(localStorage.getItem(storageKey) || '{}');
        if (!saved || typeof saved !== 'object' || Array.isArray(saved)) continue;
        if (storageKey === key) versions = saved;
        const stored = Number(saved[date]);
        if (Number.isSafeInteger(stored) && stored >= 0 && stored < Number.MAX_SAFE_INTEGER) previous = Math.max(previous,stored);
      } catch (_) {}
    }
    const version = previous + 1;
    return {date,version,versions,key,counter,name:'季度预算整理-' + date + '_V' + version + '.xlsx'};
  }
  async function downloadResult(months) {
    if (!result || result.canExport === false || exporting || restoring) return;
    const monthly = Array.isArray(months);
    if (monthly && !months.length) return;
    exporting = true; controls(); $('status').textContent = '正在生成 Excel…';
    $('month-download-error').textContent = '';
    let url;
    try {
      await flushChoices();
      if (!Object.values(unsavedChoicePatch).some(patch => Object.keys(patch).length)) {
        try { const saved = await Cache.loadState(); if (sameChoiceContext(saved)) adoptChoices(saved); }
        catch (error) { $('cache-status').textContent = '未能读取最新缓存，本次下载使用当前页面的核对选择：' + message(error); }
      }
      if (!result || result.canExport === false) throw new Error('还有未完成的核对或付款日期待补填');
      const snapshot = result;
      const bytes = monthly ? await window.QuarterBudgetExport.byMonth(snapshot,{months,decisions:structuredClone(decisions)}) : await window.QuarterBudgetExport(snapshot,{decisions:structuredClone(decisions)});
      if (!bytes?.byteLength) throw new Error('没有生成有效的文件内容');
      const download = nextDownload();
      url = URL.createObjectURL(new Blob([bytes],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'}));
      const link = document.createElement('a'); link.href = url; link.download = download.name;
      document.body.append(link); link.click(); link.remove();
      memoryVersions[download.counter] = download.version;
      let saved = true;
      try { localStorage.setItem(download.key,JSON.stringify({...download.versions,[download.date]:download.version})); } catch (_) { saved = false; }
      $('status').textContent = '已生成：' + download.name + (saved ? '' : '。本机版本号未能保存，本页内仍会递增。');
      if (monthly) $('month-download-dialog').close();
    } catch (error) {
      $('status').textContent = '导出失败：' + message(error) + '。可以重试下载。';
      if (monthly) $('month-download-error').textContent = $('status').textContent;
    }
    finally { if (url) setTimeout(() => URL.revokeObjectURL(url),1000); exporting = false; controls(); if (syncRequested) void syncChoices(); }
  }
  $('download').addEventListener('click',() => void downloadResult());
  $('month-download-confirm').addEventListener('click',() => void downloadResult([...$('month-download-options').querySelectorAll('input:checked')].map(el => el.value)));
  async function restore() {
    try {
      const saved = await Cache.load();
      if (saved.settings?.schema === 2 && /^\d{4}-(0[1-9]|1[0-2])$/.test(saved.settings.budgetStartMonth || '')) {
        $('budgetStartMonth').value = saved.settings.budgetStartMonth; monthEdited = saved.settings.monthEdited === true;
      }
      let invalid = false;
      await Promise.all(roles.map(async role => {
        const entry = saved.files?.[role];
        if (!entry) return;
        const s = sources[role]; Object.assign(s,{filename:entry.filename,importedAt:entry.importedAt,state:'reading'}); reference(role);
        try { const parsed = await parseFile(role,entry); Object.assign(s,parsed,{state:'ready'}); }
        catch (error) { invalid = true; Object.assign(s,{book:null,state:'error',error:message(error)}); }
        reference(role);
      }));
      syncBudgetMonth();
      const fingerprints = saved.settings?.fingerprints || {};
      const unchanged = saved.settings?.schema === 2 && saved.settings.budgetStartMonth === $('budgetStartMonth').value && roles.every(role => (sources[role].fingerprint || '') === (fingerprints[role] || ''));
      if (!invalid && unchanged) {
        const storedDecisions = saved.settings?.decisions, storedMatches = saved.settings?.matches;
        if (storedDecisions && typeof storedDecisions === 'object' && !Array.isArray(storedDecisions)) decisions = Object.fromEntries(Object.entries(storedDecisions).filter(([,v]) => v && ['','是','否'].includes(v.excluded) && typeof v.reason === 'string' && (v.estimatedPaymentDate === undefined || typeof v.estimatedPaymentDate === 'string')));
        if (storedMatches && typeof storedMatches === 'object' && !Array.isArray(storedMatches)) matches = Object.fromEntries(Object.entries(storedMatches).filter(([,v]) => typeof v === 'string'));
      }
      if (invalid) {
        clearChoices();
        for (const role of roles.filter(role => sources[role].state === 'error')) await Cache.removeFile(role,settings());
      } else if (!unchanged) { syncBudgetMonth(); await Cache.saveState(settings()); }
      $('cache-status').textContent = roles.some(role => sources[role].book) ? saved.migrated ? '已恢复原有三个来源；旧付款依据、已有明细和旧核对选择已清除，请重新核对。' : '已恢复本机文件和仍有效的核对选择，未上传服务器。' : '文件与核对选择仅缓存在当前浏览器，不上传服务器。';
    } catch (error) { $('cache-status').textContent = '未能读取本机缓存：' + message(error) + '。可以重新上传，本次整理仍可使用。'; }
    finally { restoring = false; refresh(); window.QuarterBudgetToolReady = true; if (syncRequested) void syncChoices(); }
  }
  syncBudgetMonth(); controls(); void restore();
})();
