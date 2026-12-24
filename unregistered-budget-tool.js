(() => {
  'use strict';

  const $ = id => document.getElementById(id);
  const C = window.UnregisteredBudgetCore;
  const Exp = window.UnregisteredBudgetExport;
  const X = window.XLSX;

  if (!C || !Exp || !X || !window.JSZip) {
    if ($('status')) $('status').textContent = '工具依赖加载失败，请刷新页面后重试。';
    return;
  }

  const DB_NAME = 'gylsjqx-unregistered-budget-cache';
  const STORE_NAME = 'files';
  const INVALID_KEY = 'gylsjqx-unregistered-budget-terms-invalid';
  const FOLLOWER_KEY = 'gylsjqx-unregistered-budget-follower';

  const KINDS = ['ap', 'recv', 'po', 'terms', 'ledger'];
  const LABELS = {
    ap: '应付单（暂估应付）',
    recv: '收料通知单',
    po: '采购订单（含价税合计）',
    terms: '供应商账期表',
    ledger: '采购付款台账',
  };

  const slots = Object.fromEntries(
    KINDS.map(kind => [
      kind,
      {
        version: 0,
        state: 'empty',
        fileName: '',
        parsed: null,
        reference: kind === 'terms' ? '尚未上传（支持浏览器缓存）' : '尚未上传',
        error: '',
      },
    ])
  );

  let result = null;
  let exporting = false;
  let cacheQueue = Promise.resolve();

  const esc = v =>
    String(v ?? '').replace(/[&<>"']/g, ch => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[ch]));

  const fmtMoney = num => {
    const n = Number(num || 0);
    return n.toLocaleString('zh-CN', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
  };

  const fmtInt = num => String(Math.round(Number(num || 0)));

  function formatNow() {
    const d = new Date();
    const p = n => String(n).padStart(2, '0');
    return `${d.getFullYear()}-${p(d.getMonth() + 1)}-${p(d.getDate())} ${p(d.getHours())}:${p(d.getMinutes())}`;
  }

  function todayCompact() {
    const d = new Date();
    const p = n => String(n).padStart(2, '0');
    return `${d.getFullYear()}${p(d.getMonth() + 1)}${p(d.getDate())}`;
  }

  // IndexedDB 缓存（仅供应商账期表允许缓存）
  function cacheOp(operation, record, isValid = () => true) {
    const task = cacheQueue.then(() => {
      if (!isValid()) return undefined;
      return new Promise((resolve, reject) => {
        if (!window.indexedDB) {
          reject(new Error('当前浏览器不支持文件缓存'));
          return;
        }
        const req = window.indexedDB.open(DB_NAME, 1);
        req.onupgradeneeded = () => {
          if (!req.result.objectStoreNames.contains(STORE_NAME)) {
            req.result.createObjectStore(STORE_NAME);
          }
        };
        req.onerror = () => reject(req.error || new Error('无法打开缓存数据库'));
        req.onblocked = () => reject(new Error('缓存被其他标签页占用，请关闭后重试'));
        req.onsuccess = () => {
          const db = req.result;
          if (!isValid()) {
            db.close();
            resolve();
            return;
          }
          let val;
          try {
            const tx = db.transaction(STORE_NAME, operation === 'get' ? 'readonly' : 'readwrite');
            const store = tx.objectStore(STORE_NAME);
            const opReq =
              operation === 'get'
                ? store.get('terms')
                : operation === 'put'
                ? store.put(record, 'terms')
                : store.delete('terms');
            opReq.onsuccess = () => {
              val = opReq.result;
            };
            tx.oncomplete = () => {
              db.close();
              resolve(val);
            };
            tx.onerror = tx.onabort = () => {
              db.close();
              reject(tx.error || new Error('缓存写入失败'));
            };
          } catch (err) {
            db.close();
            reject(err);
          }
        };
      });
    });
    cacheQueue = task.catch(() => {});
    return task;
  }

  function setInvalidMarker() {
    const id = `${Date.now()}:${Math.random()}`;
    try {
      window.localStorage.setItem(INVALID_KEY, id);
    } catch (_) {}
    return id;
  }

  function clearInvalidMarker(id, isValid) {
    if (!isValid()) return;
    try {
      if (window.localStorage.getItem(INVALID_KEY) === id) {
        window.localStorage.removeItem(INVALID_KEY);
      }
    } catch (_) {}
  }

  function parseByKind(kind, workbook) {
    if (kind === 'ap') return C.parseApWorkbook(workbook);
    if (kind === 'recv') return C.parseRecvWorkbook(workbook);
    if (kind === 'po') return C.parsePoWorkbook(workbook);
    if (kind === 'terms') return C.parseTermsWorkbook(workbook);
    if (kind === 'ledger') return C.parseLedgerWorkbook(workbook);
    throw new Error('未知槽位类型');
  }

  function summarizeParsed(kind, parsed) {
    if (kind === 'ap') return `${parsed.records.length} 行，合计 ${fmtMoney(parsed.rawTotalCents / 100)}`;
    if (kind === 'recv') return `${parsed.records.length} 行，合计 ${fmtMoney(parsed.rawTotalCents / 100)}`;
    if (kind === 'po') return `${parsed.records.length} 行，合计 ${fmtMoney(parsed.rawTotalCents / 100)}`;
    if (kind === 'terms') return `${parsed.uniqueSuppliers} 家供应商（${parsed.filledTerms} 家有账期）`;
    if (kind === 'ledger') return `${parsed.sheetNames.length} 张对账表，${parsed.recordCount} 条记录`;
    return '';
  }

  function updateSlotUI(kind) {
    const slot = slots[kind];
    const refEl = $(`${kind}Reference`);
    const clearBtn = $(`clear-${kind}`);
    const card = $(`slot-${kind}`);
    if (refEl) {
      refEl.textContent = slot.error ? `读取失败：${slot.error}` : slot.reference;
      refEl.classList.toggle('is-error', Boolean(slot.error));
    }
    if (clearBtn) {
      clearBtn.hidden = slot.state === 'empty';
      clearBtn.disabled = exporting;
    }
    if (card) {
      card.classList.toggle('is-ready', slot.state === 'ready');
      card.classList.toggle('is-error', slot.state === 'error');
    }
    const input = $(`${kind}File`);
    if (input) input.disabled = exporting;
  }

  function canRun() {
    const hasBusiness = slots.ap.state === 'ready' || slots.recv.state === 'ready' || slots.po.state === 'ready';
    const hasTerms = slots.terms.state === 'ready';
    const noError = KINDS.every(k => slots[k].state !== 'error' && slots[k].state !== 'loading');
    return hasBusiness && hasTerms && noError;
  }

  function refreshAll() {
    for (const k of KINDS) updateSlotUI(k);
    $('followerSelect').disabled = exporting;

    const anyLoading = KINDS.some(k => slots[k].state === 'loading');
    if (anyLoading) {
      $('status').textContent = '正在读取上传的文件…';
      $('download').disabled = true;
      return;
    }

    const slotErrors = KINDS.filter(k => slots[k].error).map(k => `${LABELS[k]}：${slots[k].error}`);
    if (slotErrors.length) {
      result = null;
      $('result').hidden = true;
      $('download').disabled = true;
      $('status').textContent = slotErrors.join('；');
      return;
    }

    if (!canRun()) {
      result = null;
      $('result').hidden = true;
      $('download').disabled = true;
      if (slots.terms.state !== 'ready') {
        $('status').textContent = '请上传「供应商账期表」并至少上传一份业务单据（应付单 / 收料通知单 / 采购订单）。';
      } else {
        $('status').textContent = '账期表已就绪，请至少上传一份业务单据（应付单 / 收料通知单 / 采购订单）。';
      }
      return;
    }

    try {
      result = C.buildBudget({
        follower: $('followerSelect').value,
        terms: slots.terms.parsed,
        ap: slots.ap.parsed,
        recv: slots.recv.parsed,
        po: slots.po.parsed,
        ledger: slots.ledger.parsed,
      });
    } catch (err) {
      result = null;
      $('result').hidden = true;
      $('download').disabled = true;
      $('status').textContent = `整理失败：${err.message}`;
      return;
    }

    renderResult(result);
    $('download').disabled = exporting || result.errors.length > 0;
    if (result.errors.length) {
      $('status').textContent = `发现 ${result.errors.length} 项待补齐问题，请先处理下方提示后再下载。`;
    } else {
      const ledgerHint = slots.ledger.state === 'ready' ? `，台账已去重 ${fmtMoney(result.totals.ledgerDeducted)}` : '（未上传采购付款台账，未做台账去重）';
      $('status').textContent = `已生成 ${result.follower} 未登记资金预算：共 ${result.rows.length} 笔，合计 ${fmtMoney(result.totals.totalIncluded)}${ledgerHint}。`;
    }
  }

  function renderResult(res) {
    $('result').hidden = false;

    // 1. 错误与警告区
    const issueBox = $('issuesBox');
    const allAlerts = [
      ...res.errors.map(msg => ({ type: 'error', msg })),
      ...res.warnings.map(msg => ({ type: 'warn', msg })),
    ];
    if (allAlerts.length) {
      issueBox.hidden = false;
      issueBox.innerHTML =
        '<strong>核对提醒：</strong><ul>' +
        allAlerts.map(a => `<li class="${a.type}">${esc(a.msg)}</li>`).join('') +
        '</ul>';
    } else {
      issueBox.hidden = true;
      issueBox.innerHTML = '';
    }

    // 2. 总账勾稽卡片
    const t = res.totals;
    const balanced = t.diffCents === 0 && res.errors.length === 0;
    $('summaryCards').innerHTML = `
      <div class="stat-card"><span class="stat-label">三表原始总额</span><strong class="stat-value">${fmtMoney(t.totalRaw)}</strong><small>应付 ${fmtMoney(t.rawApCents / 100)} + 收料 ${fmtMoney(t.rawRecvCents / 100)} + 订单 ${fmtMoney(t.rawPoCents / 100)}</small></div>
      <div class="stat-card is-primary"><span class="stat-label">未登记资金预算（${esc(res.follower)}）</span><strong class="stat-value">${fmtMoney(t.totalIncluded)}</strong><small>共 ${res.rows.length} 笔｜暂估 ${fmtMoney(res.categorySummary['暂估应付'])}｜收料 ${fmtMoney(res.categorySummary['收料未入库'])}｜在途 ${fmtMoney(res.categorySummary['采购订单在途'])}</small></div>
      <div class="stat-card"><span class="stat-label">已登记对账台账去重</span><strong class="stat-value">${fmtMoney(t.ledgerDeducted)}</strong><small>命中 ${res.ledgerMatches.length} 张源单</small></div>
      <div class="stat-card"><span class="stat-label">规则剔除与防重扣减</span><strong class="stat-value">${fmtMoney((t.totalExcludedCents - t.ledgerDeductedCents) / 100)}</strong><small>总账勾稽：${balanced ? '100% 平衡' : `差额 ${fmtMoney(t.diff)}`}</small></div>
    `;

    // 3. 按预估付款月份汇总
    $('monthlyBody').innerHTML = res.monthlySummary.length
      ? res.monthlySummary
          .map(
            m =>
              `<tr><td>${esc(m.payYm)}</td><td>${m.count}</td><td>${fmtMoney(m.amount)}</td><td>${fmtInt(m.amount)}</td></tr>`
          )
          .join('') +
        `<tr class="total-row"><td>合计</td><td>${res.rows.length}</td><td>${fmtMoney(t.totalIncluded)}</td><td>${fmtInt(t.totalIncluded)}</td></tr>`
      : '<tr><td colspan="4" class="muted">暂无可展示的月份汇总</td></tr>';

    // 4. 刷新筛选器选项
    const prevMonth = $('filterMonth').value;
    const prevCat = $('filterCategory').value;
    const prevSup = $('filterSupplier').value;

    const months = [...new Set(res.rows.map(r => r.payYm))];
    const cats = [...new Set(res.rows.map(r => r.category))];
    const sups = [...new Set(res.rows.map(r => r.supplier))].sort((a, b) => a.localeCompare(b, 'zh-CN'));

    fillSelect($('filterMonth'), months, prevMonth);
    fillSelect($('filterCategory'), cats, prevCat);
    fillSelect($('filterSupplier'), sups, prevSup);

    renderDetailTable();

    // 5. 台账去重明细 & 全部剔除核对
    $('ledgerMatchCount').textContent = String(res.ledgerMatches.length);
    $('ledgerMatchBody').innerHTML = res.ledgerMatches.length
      ? res.ledgerMatches
          .map(
            m =>
              `<tr><td>${esc(m.ledgerSheet)} 行${m.ledgerRow}</td><td>${esc(m.category)}</td><td>${esc(m.supplier)}</td><td>${esc(m.docNo)}</td><td>${fmtMoney(m.amountCents / 100)}</td><td class="text-left">${esc(m.reason)}</td></tr>`
          )
          .join('')
      : '<tr><td colspan="6" class="muted">未命中台账去重记录（或未上传采购付款台账）</td></tr>';

    $('excludedCount').textContent = String(res.excludedRows.length);
    $('excludedBody').innerHTML = res.excludedRows.length
      ? res.excludedRows
          .map(
            r =>
              `<tr><td>${esc(r.stage)}</td><td>${esc(r.supplier)}</td><td>${esc(r.docNo)}</td><td>${esc(r.refDateText)}</td><td>${fmtMoney(r.amount)}</td><td class="text-left">${esc(r.reason)}</td></tr>`
          )
          .join('')
      : '<tr><td colspan="6" class="muted">无剔除或扣减记录</td></tr>';
  }

  function fillSelect(sel, options, prev) {
    sel.innerHTML =
      '<option value="">全部</option>' +
      options.map(opt => `<option value="${esc(opt)}">${esc(opt)}</option>`).join('');
    sel.value = options.includes(prev) ? prev : '';
  }

  function renderDetailTable() {
    if (!result) return;
    const fm = $('filterMonth').value;
    const fc = $('filterCategory').value;
    const fs = $('filterSupplier').value;

    const visible = result.rows.filter(
      r => (!fm || r.payYm === fm) && (!fc || r.category === fc) && (!fs || r.supplier === fs)
    );
    const visibleSum = visible.reduce((s, r) => s + r.amountCents, 0) / 100;
    $('visibleCount').textContent = `${visible.length} / ${result.rows.length} 笔，小计 ${fmtMoney(visibleSum)}`;

    $('detailHead').innerHTML =
      '<tr>' + result.headers.map(h => `<th scope="col">${esc(h)}</th>`).join('') + '</tr>';

    if (!visible.length) {
      $('detailBody').innerHTML = `<tr><td colspan="${result.headers.length}" class="muted">当前筛选条件下无记录</td></tr>`;
      return;
    }

    $('detailBody').innerHTML =
      visible
        .map(
          r => `<tr>
            <td>${esc(r.payYm)}</td>
            <td>${esc(r.supplier)}</td>
            <td>${esc(r.org)}</td>
            <td>${esc(r.oaNo)}</td>
            <td class="text-left">${esc(r.summary)}</td>
            <td title="精确底数：${fmtMoney(r.amount)}">${fmtInt(r.amount)}</td>
            <td>${esc(r.term)}</td>
            <td>${esc(r.paidStatus)}</td>
            <td class="text-left">${esc(r.remark)}</td>
            <td>${esc(r.category)}</td>
            <td>${esc(r.follower)}</td>
            <td>${esc(r.applied)}</td>
          </tr>`
        )
        .join('') +
      `<tr class="total-row">
        <td>合计</td><td></td><td></td><td></td>
        <td>共 ${visible.length} 笔</td>
        <td title="精确底数：${fmtMoney(visibleSum)}">${fmtInt(visibleSum)}</td>
        <td></td><td></td><td></td><td></td><td></td><td></td>
      </tr>`;
  }

  async function handleFile(kind, file) {
    if (!file) return;
    const slot = slots[kind];
    const ver = ++slot.version;
    const isCurrent = () => slot.version === ver;

    slot.state = 'loading';
    slot.error = '';
    slot.fileName = file.name;
    slot.reference = `正在读取 ${file.name}…`;
    refreshAll();

    let marker = null;
    if (kind === 'terms') marker = setInvalidMarker();

    try {
      const buf = await file.arrayBuffer();
      if (!isCurrent()) return;
      const wb = X.read(new Uint8Array(buf), { type: 'array', cellDates: false });
      const parsed = parseByKind(kind, wb);
      if (!isCurrent()) return;

      const uploadedAt = formatNow();
      slot.state = 'ready';
      slot.parsed = parsed;
      slot.error = '';
      slot.reference = `${file.name}（${summarizeParsed(kind, parsed)}｜${uploadedAt}）`;

      if (kind === 'terms') {
        try {
          await cacheOp('put', { name: file.name, uploadedAt, parsed }, isCurrent);
          clearInvalidMarker(marker, isCurrent);
          if (isCurrent()) {
            slot.reference += ' [已缓存]';
          }
        } catch (cacheErr) {
          if (isCurrent()) {
            slot.reference += ` [未缓存：${cacheErr.message}]`;
          }
        }
      }
    } catch (err) {
      if (!isCurrent()) return;
      slot.state = 'error';
      slot.parsed = null;
      slot.error = err.message || '无法解析此表格文件';
      slot.reference = '读取失败';
    }
    refreshAll();
  }

  async function clearSlot(kind) {
    const slot = slots[kind];
    const ver = ++slot.version;
    const isCurrent = () => slot.version === ver;
    slot.state = 'empty';
    slot.fileName = '';
    slot.parsed = null;
    slot.error = '';
    slot.reference = kind === 'terms' ? '尚未上传（支持浏览器缓存）' : '尚未上传';
    const input = $(`${kind}File`);
    if (input) input.value = '';

    if (kind === 'terms') {
      const marker = setInvalidMarker();
      try {
        await cacheOp('delete', null, isCurrent);
        clearInvalidMarker(marker, isCurrent);
      } catch (err) {
        if (isCurrent()) slot.reference = `已移除当前引用（清除缓存失败：${err.message}）`;
      }
    }
    refreshAll();
  }

  async function restoreCachedTerms() {
    try {
      if (window.localStorage.getItem(INVALID_KEY)) return;
    } catch (_) {}

    const slot = slots.terms;
    const ver = slot.version;
    const isCurrent = () => slot.version === ver;

    try {
      const cached = await cacheOp('get', null, isCurrent);
      if (!isCurrent() || !cached || !cached.parsed || !cached.parsed.map) return;
      slot.state = 'ready';
      slot.fileName = cached.name || '已缓存账期表';
      slot.parsed = cached.parsed;
      slot.error = '';
      slot.reference = `${slot.fileName}（${summarizeParsed('terms', cached.parsed)}｜缓存自 ${cached.uploadedAt || '上次上传'}）`;
      refreshAll();
    } catch (_) {
      // 浏览器禁用 IndexedDB 时忽略，允许正常手动上传
    }
  }

  async function handleDownload() {
    if (!result || result.errors.length || exporting) return;
    exporting = true;
    refreshAll();
    $('status').textContent = '正在生成 5 表模板 Excel 文件…';
    try {
      const bytes = await Exp.exportWorkbook(result);
      const blob = new Blob([bytes], {
        type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      });
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = `已发货未登记到资金台账_${result.follower}_${todayCompact()}.xlsx`;
      document.body.appendChild(a);
      a.click();
      a.remove();
      setTimeout(() => URL.revokeObjectURL(url), 10000);
      $('status').textContent = `已下载 ${a.download}（${result.rows.length} 笔，合计 ${fmtMoney(result.totals.totalIncluded)}）。`;
    } catch (err) {
      $('status').textContent = `导出失败：${err.message}`;
    } finally {
      exporting = false;
      refreshAll();
    }
  }

  // 初始化跟单员下拉
  const followerSel = $('followerSelect');
  followerSel.innerHTML = C.FOLLOWERS.map(
    name => `<option value="${esc(name)}">${esc(name)}</option>`
  ).join('');
  try {
    const savedFollower = window.localStorage.getItem(FOLLOWER_KEY);
    followerSel.value = C.FOLLOWERS.includes(savedFollower) ? savedFollower : C.DEFAULT_FOLLOWER;
  } catch (_) {
    followerSel.value = C.DEFAULT_FOLLOWER;
  }
  followerSel.addEventListener('change', () => {
    try {
      window.localStorage.setItem(FOLLOWER_KEY, followerSel.value);
    } catch (_) {}
    refreshAll();
  });

  // 绑定 5 个文件槽位的选择、移除和拖拽上传
  for (const kind of KINDS) {
    const input = $(`${kind}File`);
    const clearBtn = $(`clear-${kind}`);
    const card = $(`slot-${kind}`);

    input.disabled = false;
    input.addEventListener('change', () => {
      if (input.files && input.files[0]) handleFile(kind, input.files[0]);
    });
    clearBtn.addEventListener('click', () => clearSlot(kind));

    card.addEventListener('dragover', e => {
      e.preventDefault();
      if (!exporting) card.classList.add('is-dragover');
    });
    card.addEventListener('dragleave', () => card.classList.remove('is-dragover'));
    card.addEventListener('drop', e => {
      e.preventDefault();
      card.classList.remove('is-dragover');
      if (exporting) return;
      const file = e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files[0];
      if (file) handleFile(kind, file);
    });
  }

  $('filterMonth').addEventListener('change', renderDetailTable);
  $('filterCategory').addEventListener('change', renderDetailTable);
  $('filterSupplier').addEventListener('change', renderDetailTable);
  $('resetFilters').addEventListener('click', () => {
    $('filterMonth').value = '';
    $('filterCategory').value = '';
    $('filterSupplier').value = '';
    renderDetailTable();
  });
  $('download').addEventListener('click', handleDownload);

  refreshAll();
  restoreCachedTerms();
})();
