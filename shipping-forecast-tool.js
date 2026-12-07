(() => {
  'use strict';
  const $ = id => document.getElementById(id), C = ShippingForecastCore;
  const kinds = ['division', 'product', 'forecast'], fields = ['buyer', 'line', 'series', 'short'];
  const sources = {}, workers = {}, tokens = {}, pageSize = 20, versionKey = 'shipping-forecast-download-version';
  let result = null, visible = [], page = 0, revision = 0, exporting = false, version = 0;
  try { document.documentElement.dataset.theme = localStorage.getItem('dpc-theme') === 'dark' ? 'dark' : ''; } catch (_) {}
  const ready = () => kinds.every(k => sources[k]) && !kinds.some(k => workers[k]);
  function status(message, error = false) { $('status').textContent = message; $('status').classList.toggle('error', error); }
  function controls() {
    for (const k of kinds) { $(k + 'File').disabled = exporting; $('clear-' + k).disabled = exporting; }
    for (const key of fields) $(key + 'Filter').disabled = exporting;
    $('clearFilters').disabled = exporting;
    $('downloadAll').disabled = exporting || !result || !ready();
    $('downloadFiltered').disabled = exporting || !result || !ready() || !visible.length;
  }
  function invalidate() {
    revision++; result = null; visible = []; page = 0;
    $('results').hidden = true; $('head').replaceChildren(); $('body').replaceChildren();
    for (const key of fields) $(key + 'Filter').replaceChildren(new Option('全部', ''));
    controls();
  }
  function render() {
    if (!result) return;
    visible = C.filter(result, Object.fromEntries(fields.map(key => [key, $(key + 'Filter').value])));
    const pages = Math.max(1, Math.ceil(visible.length / pageSize));
    page = Math.min(page, pages - 1);
    $('count').textContent = `共 ${result.rows.length} 行，筛选后 ${visible.length} 行`;
    $('body').replaceChildren();
    for (const row of visible.slice(page * pageSize, (page + 1) * pageSize)) {
      const tr = document.createElement('tr'); tr.title = row.source;
      for (const value of row.values) { const td = document.createElement('td'); td.textContent = typeof value === 'number' ? XLSX.SSF.format('0.00', value) : String(value ?? ''); tr.append(td); }
      $('body').append(tr);
    }
    if (!visible.length) { const tr = document.createElement('tr'), td = document.createElement('td'); td.colSpan = result.headers.length; td.textContent = '没有符合筛选条件的记录'; tr.append(td); $('body').append(tr); }
    $('pageInfo').textContent = `第 ${page + 1} / ${pages} 页 · 每页 ${pageSize} 行`;
    $('previous').disabled = page === 0; $('next').disabled = page + 1 >= pages;
    $('preview').scrollTop = 0; controls(); scheduleHeight();
  }
  function calculate() {
    if (!ready()) { status(kinds.some(k => workers[k]) ? '正在读取文件，请稍候…' : '请上传三份文件。'); controls(); return; }
    try {
      result = C.calculate(sources);
      for (const key of fields) {
        const select = $(key + 'Filter'); select.replaceChildren(new Option('全部', ''));
        for (const value of C.options(result, key)) select.append(new Option(value === C.MISSING ? '未匹配' : value, value));
      }
      const tr = document.createElement('tr');
      for (const label of result.headers) { const th = document.createElement('th'); th.scope = 'col'; th.textContent = label; tr.append(th); }
      $('head').replaceChildren(tr); $('results').hidden = false;
      status(`已整理 ${result.rows.length} 条发货预估；未匹配记录保留，具体原因见“关联说明”。`); render();
    } catch (error) { invalidate(); status(error.message, true); }
  }
  for (const kind of kinds) {
    tokens[kind] = 0;
    $(kind + 'File').addEventListener('change', () => {
      workers[kind]?.terminate(); delete workers[kind]; delete sources[kind];
      const token = ++tokens[kind], file = $(kind + 'File').files[0]; invalidate();
      $('clear-' + kind).hidden = !file;
      const ref = $(kind + 'Reference'); ref.classList.remove('error');
      if (!file) { ref.textContent = '尚未上传'; calculate(); return; }
      const failed = message => {
        if (token !== tokens[kind]) return;
        workers[kind]?.terminate(); delete workers[kind]; delete sources[kind];
        invalidate(); ref.textContent = file.name + '\n读取失败：' + message; ref.classList.add('error'); status('读取失败：' + message, true);
      };
      if (!/\.xlsx?$/i.test(file.name) || file.size > 100 * 1024 * 1024) { failed('请上传不超过100MB的xlsx或xls文件。'); return; }
      ref.textContent = file.name + '\n正在读取…'; status('正在后台读取文件，请稍候…');
      try {
        const worker = new Worker('shipping-forecast-worker.js'); workers[kind] = worker; controls();
        worker.onerror = () => failed('后台读取失败，请重新上传或刷新后重试。');
        worker.onmessage = ({data}) => {
          if (token !== tokens[kind]) return;
          if (data.error) { failed(data.error); return; }
          worker.terminate(); delete workers[kind]; sources[kind] = data.source;
          ref.textContent = `${file.name}\n已读取：${data.source.sheet}，${data.source.records.length} 行`;
          calculate();
        };
        worker.postMessage({file, kind});
      } catch (error) { failed(error.message); }
    });
    $('clear-' + kind).onclick = () => { $(kind + 'File').value = ''; $(kind + 'File').dispatchEvent(new Event('change')); };
  }
  for (const key of fields) $(key + 'Filter').onchange = () => { page = 0; render(); };
  $('clearFilters').onclick = () => { for (const key of fields) $(key + 'Filter').value = ''; page = 0; render(); };
  $('previous').onclick = () => { page--; render(); }; $('next').onclick = () => { page++; render(); };
  async function download(filtered) {
    if (!result || !ready() || exporting) return;
    const current = result, rows = (filtered ? visible : result.rows).slice(), stamp = revision;
    if (!rows.length) return;
    exporting = true; controls();
    try {
      const bytes = await ShippingForecastExport(current, rows);
      if (stamp !== revision) throw Error('来源文件已变更，请重新整理后下载。');
      let saved = 0;
      try { const n = Number(localStorage.getItem(versionKey)); if (Number.isSafeInteger(n) && n >= 0) saved = n; } catch (_) {}
      const next = Math.max(saved, version) + 1;
      const day = new Intl.DateTimeFormat('sv-SE', {timeZone:'Asia/Shanghai', year:'numeric', month:'2-digit', day:'2-digit'}).format(new Date());
      const filename = `计划部-发货预估-${day}-V${next}.xlsx`;
      const url = URL.createObjectURL(new Blob([bytes], {type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'}));
      const a = document.createElement('a'); a.href = url; a.download = filename; a.click(); setTimeout(() => URL.revokeObjectURL(url), 1000);
      version = next; try { localStorage.setItem(versionKey, String(next)); } catch (_) {}
      status(`已生成下载：${filename}（${rows.length} 行${filtered ? '，筛选结果' : '，全部明细'}）`);
    } catch (error) { status('下载失败：' + error.message, true); }
    finally { exporting = false; controls(); }
  }
  $('downloadAll').onclick = () => download(false); $('downloadFiltered').onclick = () => download(true);
  const host = window.frameElement, viewport = host?.ownerDocument.defaultView || window;
  let resizeQueued = false;
  function scheduleHeight() {
    if (resizeQueued) return; resizeQueued = true;
    requestAnimationFrame(() => {
      resizeQueued = false;
      if ($('results').hidden || host?.hidden) return;
      const top = $('preview').getBoundingClientRect().top + (host ? host.getBoundingClientRect().top : 0);
      // Use the outer browser viewport to avoid a growing iframe height feedback loop.
      $('preview').style.height = Math.max(180, viewport.innerHeight - Math.max(0, top) - $('pager').offsetHeight - 32) + 'px';
    });
  }
  const observer = new ResizeObserver(scheduleHeight);
  observer.observe($('uploadSection')); observer.observe($('resultControls'));
  viewport.addEventListener('resize', scheduleHeight); viewport.addEventListener('scroll', scheduleHeight, {passive:true});
  controls();
})();
