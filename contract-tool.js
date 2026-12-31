(function () {
  'use strict';

  const C = ContractCore;
  const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const S = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
  const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const P = 'http://schemas.openxmlformats.org/package/2006/relationships';
  const MIME = {
    docx: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    xlsx: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    pdf: 'application/pdf',
  };
  const ONLYOFFICE_ORIGIN = 'https://edit.chaxus.com';
  const CONVERTER_LOAD_TIMEOUT = 60000;
  const CONVERSION_TIMEOUT = 240000;
  const NUMERIC_BUSINESS_FIELDS = new Set(['sequence', 'quantity', 'taxUnitPrice', 'taxAmount', 'taxRate']);
  const RIGHT_SIDE_VALUE_FIELDS = new Set(['contractNumber', 'buyer', 'deliveryPlace', 'deliveryTime', 'signDate']);
  const ORDER_RIGHT_SIDE_FIELDS = new Set(['contractNumber', 'deliveryTime', 'taxTotalLower', 'taxTotalUpper']);
  const ORDER_FIELD_KEYS = new Set(['contractNumber', 'sequence', 'materialCode', 'materialName', 'specification', 'sku', 'unit', 'quantity', 'taxUnitPrice', 'remark', 'deliveryTime', 'taxTotalLower', 'taxTotalUpper']);
  const CONTRACT_TERMS = [
    '1、采购合同所述价格为甲方在本合同项下应向乙方支付的最终价格，其中已经包括所有的安装费、售后服务费和税费等，除合同金额外，甲方不再支付任何其他费用。',
    '2、乙方应根据甲方要求进行包装并确保产品交付给甲方时包装完好无损，按照甲方要求进行必要的标识贴附工作并承担相关费用。',
    '3、乙方应按时将产品及时足额送货至甲方指定地点，同时附带产品合格证及出厂检验报告及其他应提供的相应材料，否则甲方有权拒绝收货。因乙方原因造成延迟交货、不能交货的，乙方应承担相应责任。甲方在交货地依据出厂标准或双方约定对合同产品进行检验并签署验收单，若产品与本合同约定不符，乙方应免费更换或退货退款并承担相应费用。',
    '4、乙方保证产品质量符合相关标准及双方相关约定。乙方产品保修期为 / 年，保修期内产生产品质量问题的，乙方应于甲方指定时间及地点接收产品，并免费进行产品部件或整体保修。产品出货后因人为损坏原因或超出保修期限，有偿维修期为 / 年，乙方提供成本价有偿维修，对修复产品提供与新品相同的质量保证。',
    '5、乙方向甲方交付产品并经甲方检验合格后，产品所有权及风险转移到甲方。乙方保证对交付给甲方的产品拥有合法的所有权、知识产权及其他权益，保证不侵犯任何第三方的合法权利。否则，由此产生的一切责任由乙方承担。',
    '6、乙方应对所接触到的甲方的保密信息承担保密义务，未经甲方事先书面同意不得将甲方保密信息对外提供、披露。',
    '7、任何一方违反本合同约定的，应按照本合同总价款30%的标准向守约方支付违约金。如违约金不足以弥补守约方的实际损失，违约方仍应向守约方赔偿其全部损失。',
    '8、因本合同发生争议的，应友好协商解决；协商不成的，任何一方均有权向甲方所在地有管辖权的人民法院提起诉讼。',
    '9、本合同一式二份，双方各执一份，具有同等法律效力。本合同自双方加盖公章或合同专用章之日起生效，扫描件、复印件与本合同原件具有同等法律效力。',
  ];
  const CONTRACT_TERMS_TEXT = CONTRACT_TERMS.join('\n');
  // 只补全已知的旧版残文。部分句子相同不能证明合同条款相同。
  const LEGACY_INCOMPLETE_TERMS = compactText(CONTRACT_TERMS.slice(1).join('')).replace(/具有同等法律效力。$/, '');
  const BUSINESS_FIELDS = [
    { key: 'sequence', label: '序号', aliases: ['序号', '行号'], kind: 'detail', automatic: '@sequence', automaticLabel: '自动生成 1、2、3…', writeMode: '按订单逐行写入' },
    { key: 'materialCode', label: '物料编码', aliases: ['物料编码', '产品编码', '商品编码', '货号'], kind: 'detail' },
    { key: 'materialName', label: '物料名称', aliases: ['名称', '物料名称', '物料', '产品名称', '商品名称', '品名'], kind: 'detail' },
    { key: 'specification', label: '规格型号', aliases: ['规格型号', '规格', '型号'], kind: 'detail' },
    { key: 'sku', label: 'SKU', aliases: ['SKU', 'SKU编码'], kind: 'detail' },
    { key: 'unit', label: '单位', aliases: ['单位', '计量单位', '采购单位'], kind: 'detail' },
    { key: 'quantity', label: '数量', aliases: ['数量', '采购数量', '订单数量'], kind: 'detail' },
    { key: 'taxUnitPrice', label: '含税运单价（元）', aliases: ['含税运单价（元）', '含税运单价', '含税单价（元）', '含税单价', '单价'], kind: 'detail' },
    { key: 'taxAmount', label: '含税运总金额（元）', aliases: ['含税运总金额（元）', '含税运总金额', '含税总金额（元）', '含税总金额', '含税金额', '金额'], kind: 'detail', automatic: '@line-amount', automaticLabel: '数量 × 含税单价', writeMode: '自动计算（两位小数）' },
    { key: 'taxRate', label: '税率', aliases: ['税率', '增值税率'], kind: 'detail' },
    { key: 'deliveryTime', label: '交货时间', aliases: ['交货时间', '交货日期', '交期', '要求货好时间', '要求交货日期'], kind: 'single' },
    { key: 'remark', label: '备注', aliases: ['备注', '说明'], kind: 'detail' },
    { key: 'taxTotalLower', label: '含税运合计（小写）', aliases: ['含税运合计（小写）', '含税运合计小写', '合计（小写）', '合计小写', '小写合计', '含税合计（小写）', '人民币小写', '人民币小写金额'], kind: 'single', automatic: '@tax-total-lower', automaticLabel: '逐行计算数量 × 含税单价后汇总', writeMode: '自动汇总' },
    { key: 'taxTotalUpper', label: '含税运合计（大写）', aliases: ['含税运合计（大写）', '含税运合计大写', '合计（大写）', '合计大写', '大写合计', '含税合计（大写）', '人民币大写', '人民币大写金额'], kind: 'single', automatic: '@tax-total-upper', automaticLabel: '由小写合计自动转人民币大写', writeMode: '自动转大写' },
    { key: 'contractNumber', label: '合同编号', aliases: ['合同编号', '合同编码', '合同号', '单据编号'], kind: 'single' },
    { key: 'orderNumber', label: '订单编号', aliases: ['订单编号', '采购订单号', '采购单号', '订单号'], kind: 'single' },
    { key: 'buyer', label: '采购方（甲方）', aliases: ['采购方（甲方）', '甲方（采购方）', '甲方公司名称', '甲方名称', '甲方公司', '采购方名称', '采购方', '甲方', '买方'], kind: 'single', automatic: '@buyer', automaticLabel: '采购订单中的采购组织', writeMode: '填入甲方公司名称' },
    { key: 'supplier', label: '供应商（乙方）', aliases: ['供应方（乙方）', '供应方', '供应商名称', '供应商（乙方）', '供应商', '乙方', '卖方'], kind: 'single' },
    { key: 'signDate', label: '甲方签署日期', aliases: ['甲方签署日期', '甲方签署时间', '签署时间', '签署日期', '签订日期', '签订时间', '签字日期', '合同日期', '签约日期'], kind: 'single', automatic: '@sign-date', automaticLabel: '默认今天，可手动修改', manualInput: 'date', writeMode: '按所选日期填充' },
    { key: 'deliveryPlace', label: '交货地点', aliases: ['交货地点', '送货地址', '交付地点'], kind: 'single' },
    { key: 'paymentTerms', label: '付款方式', aliases: ['付款方式', '付款条件', '结算方式', '结算条件'], kind: 'single' },
  ];
  const ACTIVE_FIELDS = BUSINESS_FIELDS.filter(field => ORDER_FIELD_KEYS.has(field.key) || ['taxAmount', 'taxTotalLower', 'taxTotalUpper', 'buyer', 'signDate'].includes(field.key));
  let pdfJsPromise = null;
  let legacyPdfJsPromise = null;
  let pdfiumPromise = null;
  let converterFrame = null;
  let converterReadyPromise = null;
  let previewResizeTimer = null;
  const converterRequests = new Map();
  const uploadVersions = { order: 0, template: 0 };
  const uploadsPending = { order: false, template: false };
  const DOWNLOAD_HISTORY = 'gylsjqx-contract-order-downloads-v1';
  const state = {
    orderFile: null, orderBytes: null, orderBook: null, orderSheet: '', order: null, purchaseList: null,
    templateFile: null, templateBytes: null, templateType: '', templateBook: null, templateSheet: '', templateModel: null, templateFeatures: [], fingerprint: '',
    previewDocument: null, previewPdfiumDocument: null, previewMode: '', previewPageCount: 0, previewPage: 0, previewRenderToken: 0,
    mappings: {}, detailRow: '', fieldSelections: {}, fieldStrategies: {}, manualValues: { signDate: todaySignDate() }, templateBindings: {}, mappingSignature: '', customOutputName: false, output: null, outputFileName: '', outputPdf: null, outputPdfFileName: '', busy: false,
  };
  const $ = id => document.getElementById(id);
  const esc = value => C.text(value).replace(/[&<>"']/g, char => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[char]));
  const direct = (element, name, namespace = W) => [...(element?.children || [])].filter(child => child.namespaceURI === namespace && child.localName === name);
  const all = (element, name, namespace = W) => [...(element?.getElementsByTagNameNS(namespace, name) || [])];

  document.addEventListener('DOMContentLoaded', init);

  function todaySignDate() {
    const parts = new Intl.DateTimeFormat('en-US', {
      timeZone: 'Asia/Shanghai', year: 'numeric', month: '2-digit', day: '2-digit'
    }).formatToParts(new Date());
    const value = type => parts.find(part => part.type === type).value;
    return `${value('year')}-${value('month')}-${value('day')}`;
  }

  function init() {
    initTheme();
    $('orderFile').addEventListener('change', event => { const file = event.target.files[0]; event.target.value = ''; loadOrder(file); });
    $('templateFile').addEventListener('change', event => { const file = event.target.files[0]; event.target.value = ''; loadTemplate(file); });
    $('orderSheet').addEventListener('change', event => {
      state.orderSheet = event.target.value;
      resetOrderSelection();
      try { analyzeOrder(); status(orderReadStatus(), 'success'); }
      catch (error) { status(error.message, 'error'); }
      updateAll();
    });
    $('orderOptions').addEventListener('change', () => updatePurchaseSelection());
    $('orderStatusFilter').addEventListener('change', () => {
      if (filterOrderOptions()) updatePurchaseSelection();
    });
    $('selectAllOrders').addEventListener('click', () => updatePurchaseSelection(true));
    $('clearSelectedOrders').addEventListener('click', () => updatePurchaseSelection(false));
    $('templateSheet').addEventListener('change', event => {
      state.templateSheet = event.target.value;
      state.templateModel = null; state.mappings = {}; state.detailRow = ''; state.templateBindings = {}; state.mappingSignature = '';
      invalidateOutput();
      try { buildExcelModel(); restoreMapping(); status(`已读取合同工作表：${state.templateSheet}`, 'success'); }
      catch (error) { status(error.message, 'error'); }
      updateAll();
    });
    $('resultPrevious').addEventListener('click', () => changePreviewPage(-1));
    $('resultNext').addEventListener('click', () => changePreviewPage(1));
    $('outputName').addEventListener('input', () => { state.customOutputName = true; invalidateOutput(); updateConfirmation(); });
    $('outputParties').addEventListener('input', () => { state.customOutputName = false; invalidateOutput(); updateConfirmation(); });
    $('confirmGenerate').addEventListener('change', updateConfirmation);
    $('generateContract').addEventListener('click', generate);
    $('downloadContract').addEventListener('click', downloadOutput);
    $('downloadPdf').addEventListener('click', downloadPdf);
    $('confirmExport').addEventListener('change', updateExportButtons);
    $('clearContract').addEventListener('click', () => location.reload());
    $('exportMapping').addEventListener('click', exportMapping);
    $('importMapping').addEventListener('change', event => importMapping(event.target.files[0]));
    for (const [dropId, inputId] of [['orderDrop', 'orderFile'], ['templateDrop', 'templateFile']]) bindDrop($(dropId), $(inputId));
    window.addEventListener('message', handleConverterMessage);
    window.addEventListener('resize', () => {
      if (!state.previewDocument && !state.previewPdfiumDocument) return;
      clearTimeout(previewResizeTimer);
      previewResizeTimer = setTimeout(renderGeneratedPdf, 100);
    });
    window.addEventListener('beforeunload', releasePreviewDocument);
    updateAll();
  }

  function initTheme() {
    try { if (localStorage.getItem('dpc-theme') === 'dark') document.documentElement.dataset.theme = 'dark'; } catch (_) {}
    $('themeToggle').addEventListener('click', () => {
      const dark = document.documentElement.dataset.theme !== 'dark';
      if (dark) document.documentElement.dataset.theme = 'dark';
      else delete document.documentElement.dataset.theme;
      try { localStorage.setItem('dpc-theme', dark ? 'dark' : 'light'); } catch (_) {}
    });
  }

  function bindDrop(drop, input) {
    for (const eventName of ['dragenter', 'dragover']) drop.addEventListener(eventName, event => { event.preventDefault(); drop.classList.add('dragging'); });
    for (const eventName of ['dragleave', 'drop']) drop.addEventListener(eventName, event => { event.preventDefault(); drop.classList.remove('dragging'); });
    drop.addEventListener('drop', event => {
      const file = event.dataTransfer.files[0];
      if (!file || input.disabled) return;
      const transfer = new DataTransfer(); transfer.items.add(file); input.files = transfer.files;
      input.dispatchEvent(new Event('change', { bubbles: true }));
    });
  }

  function status(message, kind = '') {
    $('contractStatus').textContent = message;
    $('contractStatus').className = `contract-status ${kind}`.trim();
  }

  function toast(message, kind = '') {
    const element = document.createElement('div');
    element.className = `toast ${kind}`.trim(); element.textContent = message; $('toastArea').append(element);
    setTimeout(() => element.remove(), 3600);
  }

  function invalidateOutput() {
    state.outputOrderIds = null;
    state.output = null; state.outputFileName = ''; state.outputPdf = null; state.outputPdfFileName = '';
    releasePreviewDocument(); state.previewPageCount = 0; state.previewPage = 0;
    $('confirmExport').checked = false; $('resultStage').hidden = true; $('resultPagination').hidden = true;
    $('downloadContract').disabled = true; $('downloadPdf').disabled = true; $('generatedPreview').replaceChildren();
    $('downloadNotice').textContent = '';
  }

  function decodeCsvBytes(bytes) {
    const data = bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes);
    if (data.length >= 2 && data[0] === 0xff && data[1] === 0xfe) {
      return new TextDecoder('utf-16le').decode(data.subarray(2));
    }
    if (data.length >= 2 && data[0] === 0xfe && data[1] === 0xff) {
      return new TextDecoder('utf-16be').decode(data.subarray(2));
    }
    for (const encoding of ['utf-8', 'gb18030', 'gbk']) {
      try {
        return new TextDecoder(encoding, { fatal: true }).decode(data).replace(/^\uFEFF/, '');
      } catch (_) { /* Try next common CSV encoding. */ }
    }
    return new TextDecoder('utf-8').decode(data).replace(/^\uFEFF/, '');
  }

  async function loadOrder(file) {
    if (!file || state.busy) return;
    const version = ++uploadVersions.order;
    uploadsPending.order = true;
    updateConfirmation();
    resetOrderSelection();
    $('orderSheet').disabled = true;
    updateAll(); status('正在读取订单明细…');
    try {
      if (!/\.(xlsx|xls|csv)$/i.test(file.name)) throw new Error('订单明细必须是 .xlsx、.xls 或 .csv 文件');
      if (file.size > 20 * 1024 * 1024) throw new Error('订单明细不能超过 20 MB');
      const bytes = await file.arrayBuffer();
      if (version !== uploadVersions.order) return;
      const book = /\.csv$/i.test(file.name)
        ? { SheetNames: ['CSV'], Sheets: { CSV: { __rawMatrix: C.parseCsvMatrix(decodeCsvBytes(bytes)) } } }
        : XLSX.read(bytes, { type: 'array', cellDates: false, cellFormula: true });
      if (!book.SheetNames.length) throw new Error('订单文件中没有工作表');
      state.orderFile = file; state.orderBytes = bytes; state.orderBook = book; state.orderSheet = book.SheetNames[0];
      setOptions($('orderSheet'), book.SheetNames, state.orderSheet); $('orderSheet').disabled = false;
      analyzeOrder();
      if (state.templateModel && state.order) restoreMapping();
      $('orderFileName').textContent = file.name; $('orderDrop').classList.add('loaded');
      status(orderReadStatus(), 'success');
      updateAll();
    } catch (error) {
      if (version !== uploadVersions.order) return;
      state.orderFile = null; state.orderBook = null; state.order = null; $('orderDrop').classList.remove('loaded');
      $('orderFileName').textContent = '点击选择订单文件'; $('orderSheet').disabled = true;
      $('orderSheet').innerHTML = '';
      status(error.message, 'error'); updateAll();
    } finally {
      if (version === uploadVersions.order) { uploadsPending.order = false; updateConfirmation(); }
    }
  }

  function resetOrderSelection() {
    state.order = null; state.purchaseList = null; state.mappings = {};
    state.fieldSelections = {}; state.fieldStrategies = {}; state.mappingSignature = '';
    $('orderPicker').hidden = true; $('orderOptions').innerHTML = '';
    $('orderStatusFilter').value = 'pending';
    $('orderHistoryHint').textContent = '';
    $('confirmGenerate').checked = false;
    invalidateOutput();
  }

  function orderReadStatus() {
    if (state.purchaseList) return state.purchaseList.items.length === 1
      ? '已自动选中唯一的采购订单号。'
      : `已读取 ${state.purchaseList.items.length} 个采购订单号，请勾选本次合同需要的订单。`;
    const sectionNote = state.order.sectionCount > 1 ? `已合并 ${state.order.sectionCount} 张订单，共 ` : '';
    return `订单读取完成：${sectionNote}${state.order.rows.length} 行，${state.order.headers.length} 个字段`;
  }

  function applyPurchaseSelection() {
    const list = state.purchaseList;
    const ids = new Set([...$('orderOptions').querySelectorAll('input:checked')].map(box => box.value));
    const notes = [];
    state.order = null;
    try {
      const selected = C.selectPurchaseOrders(list, ids);
      if (selected) {
        state.order = prepareOrderDetails(selected);
        notes.push(...selected.warnings);
      }
    } catch (error) { notes.push(error.message); }
    if (list.missing.length) notes.push(`第 ${list.missing.join('、')} 行缺少采购订单号，未纳入合同。`);
    $('orderSelectionNote').textContent = notes.join(' ');
    showOrderCount();
    showOrderProgress();
  }

  function showOrderCount() {
    const list = state.purchaseList, count = list.visibleCount ?? list.items.length;
    const checked = $('orderOptions').querySelectorAll('input:checked').length;
    $('selectAllOrders').disabled = !count;
    $('orderSelectionCount').textContent = count
      ? `已选 ${checked} / ${count} 个单号，共 ${state.order?.rows.length || 0} 行`
      : $('orderStatusFilter').value === 'pending' ? '全部订单已操作，可切换到“已操作”查看。' : '暂无已操作订单。';
  }

  function filterOrderOptions() {
    const list = state.purchaseList, filter = $('orderStatusFilter').value;
    let removed = false;
    list.visibleCount = 0;
    $('orderOptions').querySelectorAll('label').forEach((label, index) => {
      label.hidden = filter !== 'all' && Boolean(list.items[index].download) !== (filter === 'done');
      if (!label.hidden) { list.visibleCount++; return; }
      const box = label.querySelector('input');
      if (box.checked) { box.checked = false; removed = true; }
    });
    if (!removed) showOrderCount();
    return removed;
  }

  function downloadHistory() {
    try { return new Map(JSON.parse(localStorage.getItem(DOWNLOAD_HISTORY) || '[]')); }
    catch (_) { return new Map(); }
  }

  async function restoreOrderProgress(list) {
    list.restoring = true;
    const history = downloadHistory();
    // Keep a digest per order. Moving a row or choosing a different batch does not change it.
    await Promise.all(list.items.map(async item => {
      const source = JSON.stringify(list.groups.get(item.id), (key, value) => key === '_row' ? undefined : value);
      try { item.key = await sha256(new TextEncoder().encode(source)); }
      catch (_) { return; }
      const record = history.get(item.key);
      if (Number.isFinite(record?.time) && Array.isArray(record.formats)) item.download = record;
    }));
    list.restoring = false;
    if (state.purchaseList !== list) return;
    if (filterOrderOptions()) updatePurchaseSelection();
    else { showOrderProgress(); updateConfirmation(); }
  }

  function showOrderProgress() {
    const selected = new Set(state.order?.ids), done = [];
    const labels = $('orderOptions').querySelectorAll('.order-progress');
    state.purchaseList.items.forEach((item, index) => {
      const record = item.download, label = labels[index];
      if (record && selected.has(item.id)) done.push(item.id);
      label.classList.toggle('downloaded', !!record);
      label.textContent = record
        ? `已操作 · 已发起 ${record.formats.join('、')} 下载 · ${new Date(record.time).toLocaleString('zh-CN', { hour12: false })}`
        : item.previewed ? '已生成预览，尚未下载' : '';
    });
    $('orderHistoryHint').textContent = done.length
      ? `${done.join('、')} 已操作，曾发起合同或 PDF 下载。请核对后再生成，避免重复。` : '';
  }

  function recordDownload(format) {
    const list = state.purchaseList, ids = state.outputOrderIds;
    const history = downloadHistory(), time = Date.now();
    let saved = true;
    for (const item of list?.items || []) {
      if (!ids?.has(item.id)) continue;
      const formats = new Set(item.download?.formats || []);
      formats.add(format);
      item.download = { time, formats: [...formats] };
      if (!item.key) { saved = false; continue; }
      history.delete(item.key);
      history.set(item.key, item.download);
    }
    if (list) {
      try { localStorage.setItem(DOWNLOAD_HISTORY, JSON.stringify([...history].slice(-2000))); }
      catch (_) { saved = false; }
      // A downloaded order leaves the pending list, but the preview still owns both downloads.
      if (filterOrderOptions()) {
        $('confirmGenerate').checked = false;
        applyPurchaseSelection();
        updateAll();
        status('已更新操作状态，可继续下载当前合同或选择下一笔订单。', 'success');
      } else showOrderProgress();
    }
    $('downloadNotice').textContent = `已操作，已发起 ${format} 下载。请在浏览器下载列表中查看。${saved ? '' : '本次操作记录仅在当前页面有效。'}`;
  }

  function updatePurchaseSelection(checkAll) {
    if (!state.purchaseList || state.busy) return;
    if (checkAll !== undefined) $('orderOptions').querySelectorAll('input').forEach(box => { box.checked = checkAll && !box.parentElement.hidden; });
    invalidateOutput(); $('confirmGenerate').checked = false;
    state.mappingSignature = '';
    applyPurchaseSelection();
    if (state.templateModel && state.order && !Object.keys(state.fieldSelections).length) restoreMapping();
    status(state.order ? '已按所选订单更新合同明细和金额。' : state.purchaseList.visibleCount === 0 ? '' : '请选择有效的采购订单号。');
    updateAll();
  }

  function analyzeOrderSection(matrix, merges, rowOffset, maxRows) {
    const order = C.analyzeMatrix(matrix, maxRows);
    order.rows.forEach(record => { record._row += rowOffset; });
    const rightSideValues = C.extractAdjacentLabelValues(
      matrix,
      {
        documentNumber: ['单据编号'],
        ...Object.fromEntries(BUSINESS_FIELDS.map(field => [field.key, field.key === 'taxTotalLower' ? [...field.aliases, '含税合计', '价税合计'] : field.aliases])),
        organization: ['采购组织'], purchasingEntity: ['采购主体'],
      },
      merges,
      [order.headerIndex],
    );
    // 部分旧套打表把金蝶采购订单号写在“合同编号”右侧。普通合同编号不用于文件名。
    order.purchaseNumber = rightSideValues.orderNumber || rightSideValues.documentNumber
      || (/^CGDD\d+$/i.test(rightSideValues.contractNumber) ? rightSideValues.contractNumber : '');
    rightSideValues.contractNumber ||= rightSideValues.documentNumber;
    order.sourceTotals = { lower: rightSideValues.taxTotalLower || '', upper: rightSideValues.taxTotalUpper || '' };
    order.rightSideFields = {};
    for (const definition of BUSINESS_FIELDS.filter(field => ORDER_RIGHT_SIDE_FIELDS.has(field.key) && !field.manualInput)) {
      const value = definition.key === 'deliveryTime' ? C.dateOnly(rightSideValues[definition.key]) : rightSideValues[definition.key];
      if (!C.text(value).trim()) continue;
      const header = `${definition.label}（右侧内容）`;
      order.headers.push(header);
      order.rows.forEach(record => { record[header] = value; });
      order.rightSideFields[definition.key] = header;
    }
    return prepareOrderDetails(order, rightSideValues);
  }

  function prepareOrderDetails(order, rightSideValues = {}) {
    const dateHeaders = order.headers.filter(header => BUSINESS_FIELDS.find(field => field.key === 'deliveryTime').aliases.some(alias => normalizeBusinessLabel(alias) === normalizeBusinessLabel(header)));
    order.rows.forEach(record => dateHeaders.forEach(header => { record[header] = C.dateOnly(record[header]); }));
    const taxAmountHeader = order.headers.find(header => normalizeBusinessLabel(header) === '价税合计');
    const explicitTaxPrice = order.headers.some(header => /含税.*单价/.test(normalizeBusinessLabel(header)));
    const deriveTaxPrice = taxAmountHeader && !explicitTaxPrice;
    if (deriveTaxPrice) {
      order.headers = order.headers.filter(header => normalizeBusinessLabel(header) !== '单价');
      order.headers.push('含税单价');
    }
    const sourceHeaders = order.headers;
    const allowedHeaders = new Set(BUSINESS_FIELDS.filter(field => ORDER_FIELD_KEYS.has(field.key)).flatMap(field => field.aliases.map(normalizeBusinessLabel)));
    const adjacentHeaders = new Set(Object.values(order.rightSideFields));
    order.headers = order.headers.filter(header => allowedHeaders.has(normalizeBusinessLabel(header)) || adjacentHeaders.has(header) || C.isStockOa(header));
    const selections = Object.fromEntries(BUSINESS_FIELDS.filter(field => ORDER_FIELD_KEYS.has(field.key)).map(field => [field.key, bestOrderHeaderFrom(field, order.headers, order.rightSideFields)]));
    const rows = order.ids ? order.rows : C.selectDetailRows(order.rows, order.headers, selections);
    if (!order.ids) {
      const header = sourceHeaders.find(header => normalizeBusinessLabel(header) === '采购组织')
        || (!rightSideValues.organization && sourceHeaders.find(header => normalizeBusinessLabel(header) === '采购主体'));
      order.buyerNames = header ? C.distinctValues(rows, header) : [rightSideValues.organization || rightSideValues.purchasingEntity].filter(Boolean);
    }
    order.rows = rows.map(row => {
      if (deriveTaxPrice) {
        try { row['含税单价'] = C.taxPriceFromAmount(row[taxAmountHeader], row[selections.quantity]); }
        catch (error) { throw new Error(`订单第 ${row._row} 行：${error.message}`); }
      }
      return Object.fromEntries([['_row', row._row], ...order.headers.map(header => [header, row[header]])]);
    });
    // This printed order puts delivery dates in remarks and says 'see remarks' below the table.
    const remarkHeader = selections.remark;
    if (/详见备注|见备注/.test(C.text(rightSideValues.deliveryTime)) && remarkHeader) {
      const oldHeader = order.rightSideFields.deliveryTime;
      order.headers = order.headers.filter(header => header !== oldHeader);
      order.rows.forEach(record => {
        record[remarkHeader] = C.dateOnly(record[remarkHeader]);
        if (oldHeader) delete record[oldHeader];
      });
      order.rightSideFields.deliveryTime = remarkHeader;
    }
    return order;
  }

  function analyzeOrder() {
    const sheet = state.orderBook?.Sheets[state.orderSheet];
    if (!sheet) throw new Error('找不到选中的订单工作表');
    // Anchor at A1 so matrix indexes agree with absolute merged-cell coordinates.
    const matrix = Array.isArray(sheet.__rawMatrix)
      ? sheet.__rawMatrix
      : (() => {
          const range = XLSX.utils.decode_range(sheet['!ref'] || 'A1');
          return XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '', raw: false, blankrows: true, range: { s: { r: 0, c: 0 }, e: range.e } });
        })();
    state.purchaseList = C.purchaseOrderList(matrix);
    if (state.purchaseList) {
      const list = state.purchaseList, { items } = list;
      $('orderPicker').hidden = false;
      $('orderOptions').innerHTML = items.map(item => `<label>
        <input type="checkbox" value="${esc(item.id)}" ${items.length === 1 ? 'checked' : ''}>
        <strong>${esc(item.id)}</strong><span>${item.count} 行</span>
        <small>${esc(item.supplier)}</small>
        <small class="order-amount"></small><small class="order-progress"></small></label>`).join('');
      applyPurchaseSelection();
      list.historyReady = restoreOrderProgress(list);
      return;
    }
    const maxRows = 1000;
    const sections = C.splitOrderSections(matrix, sheet['!merges'] || []);
    const parsedSections = sections.map((section, index) => {
      try {
        return analyzeOrderSection(section.matrix, section.merges, section.startRow, maxRows);
      } catch (error) {
        if (sections.length > 1) throw new Error(`第 ${index + 1} 张订单：${error.message}`);
        throw error;
      }
    });
    if (parsedSections.length === 1) {
      state.order = { ...parsedSections[0], sectionCount: 1 };
    } else {
      const headers = [];
      const headerSet = new Set();
      const rightSideFields = {};
      for (const section of parsedSections) {
        for (const header of section.headers) {
          if (headerSet.has(header)) continue;
          headerSet.add(header);
          headers.push(header);
        }
        for (const [key, header] of Object.entries(section.rightSideFields || {})) {
          if (!rightSideFields[key]) rightSideFields[key] = header;
        }
      }
      const rows = [];
      for (const section of parsedSections) {
        for (const row of section.rows) {
          rows.push(Object.fromEntries([['_row', row._row], ...headers.map(header => [header, row[header] ?? ''])]));
          if (rows.length > maxRows) throw new Error(`订单明细超过 ${maxRows} 行，请拆分后处理`);
        }
      }
      state.order = {
        headerIndex: parsedSections[0].headerIndex,
        headers,
        rows,
        rightSideFields,
        sourceTotals: C.combineSourceTotals(parsedSections.map(section => section.sourceTotals)),
        sectionCount: parsedSections.length,
      };
    }
    Object.assign(state.order, C.orderBuyer(parsedSections.map(section => section.buyerNames)));
    state.order.purchaseNumbers = C.distinctValues(parsedSections, 'purchaseNumber');
    const allowed = new Set(state.order.headers);
    for (const [target, mapping] of Object.entries(state.mappings)) if (!allowed.has(mapping.field)) delete state.mappings[target];
  }

  async function loadTemplate(file) {
    if (!file || state.busy) return;
    const version = ++uploadVersions.template;
    uploadsPending.template = true;
    updateConfirmation();
    invalidateOutput(); status('正在检查合同模板…');
    try {
      if (!/\.(docx|xlsx)$/i.test(file.name)) throw new Error('合同模板必须是 .docx 或 .xlsx；旧式 .xls 请先另存为 .xlsx');
      if (file.size > 30 * 1024 * 1024) throw new Error('合同模板不能超过 30 MB');
      const bytes = await file.arrayBuffer();
      const type = file.name.toLowerCase().endsWith('.docx') ? 'docx' : 'xlsx';
      if (version !== uploadVersions.template) return;
      const {zip, features} = await validateOoxml(bytes, type);
      const fingerprint = await sha256(bytes);
      const model = type === 'docx' ? await parseDocx(zip) : null;
      if (version !== uploadVersions.template) return;
      state.templateFile = file; state.templateBytes = bytes; state.templateType = type; state.fingerprint = fingerprint; state.templateFeatures = features;
      state.templateBook = null; state.templateSheet = ''; state.mappings = {}; state.detailRow = ''; state.fieldSelections = {}; state.fieldStrategies = {}; state.templateBindings = {}; state.mappingSignature = '';
      if (type === 'docx') { state.templateModel = model; $('templateSheetLabel').hidden = true; }
      else parseXlsx();
      $('templateFileName').textContent = file.name; $('templateDrop').classList.add('loaded');
      state.partiesBuyer = '';
      $('outputParties').value = C.contractParties(file.name);
      state.customOutputName = false;
      if (state.order) restoreMapping();
      const featureNote = state.templateFeatures.length ? `；已识别并保留${state.templateFeatures.join('、')}` : '';
      status(`模板检查通过：${type === 'docx' ? 'Word' : 'Excel'}，指纹 ${state.fingerprint.slice(0, 12)}${featureNote}`, 'success');
      updateAll();
    } catch (error) {
      if (version !== uploadVersions.template) return;
      state.templateFile = null; state.templateBytes = null; state.templateModel = null; state.templateType = ''; state.templateFeatures = []; $('templateDrop').classList.remove('loaded');
      state.templateBook = null; state.templateSheet = ''; $('templateSheetLabel').hidden = true;
      $('templateFileName').textContent = '点击选择合同模板';
      status(error.message, 'error'); updateAll();
    } finally {
      if (version === uploadVersions.template) { uploadsPending.template = false; updateConfirmation(); }
    }
  }

  function loadPdfJs() {
    if (!pdfJsPromise) {
      pdfJsPromise = import('./vendor/pdf.min.mjs').then(pdfjs => {
        pdfjs.GlobalWorkerOptions.workerSrc = new URL('vendor/pdf.worker.min.mjs', location.href).href;
        return pdfjs;
      }).catch(error => {
        pdfJsPromise = null;
        throw error;
      });
    }
    return pdfJsPromise;
  }

  function loadLegacyPdfJs() {
    if (!legacyPdfJsPromise) {
      legacyPdfJsPromise = new Promise((resolve, reject) => {
        if (window.pdfjsLib?.getDocument && C.text(window.pdfjsLib.version).startsWith('3.')) {
          window.pdfjsLib.GlobalWorkerOptions.workerSrc = new URL('vendor/pdf-legacy-3.11.174.worker.min.js', location.href).href;
          resolve(window.pdfjsLib);
          return;
        }
        const script = document.createElement('script');
        script.src = new URL('vendor/pdf-legacy-3.11.174.min.js', location.href).href;
        script.onload = () => {
          const pdfjs = window.pdfjsLib;
          if (!pdfjs?.getDocument || !C.text(pdfjs.version).startsWith('3.')) {
            script.remove();
            reject(new Error('兼容PDF解析器加载异常'));
            return;
          }
          pdfjs.GlobalWorkerOptions.workerSrc = new URL('vendor/pdf-legacy-3.11.174.worker.min.js', location.href).href;
          resolve(pdfjs);
        };
        script.onerror = () => { script.remove(); reject(new Error('兼容PDF解析器加载失败')); };
        document.head.append(script);
      }).catch(error => {
        legacyPdfJsPromise = null;
        throw error;
      });
    }
    return legacyPdfJsPromise;
  }

  function loadPdfium() {
    if (!pdfiumPromise) {
      pdfiumPromise = Promise.all([
        import('./vendor/pdfium-2.15.1.mjs'),
        fetch(new URL('vendor/pdfium-2.15.1.wasm', location.href)).then(response => {
          if (!response.ok) throw new Error('PDFium预览引擎加载失败');
          return response.arrayBuffer();
        }),
      ]).then(async ([module, wasmBinary]) => {
        const pdfium = await module.init({ wasmBinary });
        pdfium.PDFiumExt_Init();
        return pdfium;
      }).catch(error => {
        pdfiumPromise = null;
        throw error;
      });
    }
    return pdfiumPromise;
  }

  function releasePreviewDocument() {
    state.previewRenderToken += 1;
    state.previewDocument?.destroy?.();
    state.previewDocument = null;
    state.previewPdfiumDocument?.close?.();
    state.previewPdfiumDocument = null;
    state.previewMode = '';
  }

  async function validateOoxml(bytes, type) {
    let zip;
    try { zip = await JSZip.loadAsync(bytes); }
    catch (_) { throw new Error('模板文件损坏或受到密码保护，无法读取'); }
    const names = Object.keys(zip.files);
    const expanded = names.reduce((total, name) => total + Number(zip.files[name]._data?.uncompressedSize || 0), 0);
    if (expanded > 120 * 1024 * 1024) throw new Error('模板解压后过大，已停止处理');
    if (names.some(name => /vbaProject\.bin|macrosheets|xl\/externalLinks\//i.test(name))) throw new Error('模板包含宏或外部链接，不能生成');
    const features = [];
    if (type === 'docx' && !zip.file('word/document.xml')) throw new Error('请选择有效的 Word .docx 模板');
    if (type === 'xlsx') {
      if (!zip.file('xl/workbook.xml')) throw new Error('请选择有效的 Excel .xlsx 模板');
      if (names.some(name => /^xl\/drawings\//i.test(name))) features.push('图形');
      if (names.some(name => /^xl\/pivot/i.test(name))) features.push('数据透视表');
      if (names.some(name => /^xl\/tables\//i.test(name))) features.push('结构化表');
      const workbookXml = await zip.file('xl/workbook.xml').async('string');
      if (/<workbookProtection\b/i.test(workbookXml)) throw new Error('Excel模板受到工作簿保护，不能生成');
      for (const name of names.filter(item => /^xl\/worksheets\/.*\.xml$/i.test(item))) {
        if (/<sheetProtection\b/i.test(await zip.file(name).async('string'))) throw new Error('Excel模板包含受保护工作表，不能生成');
      }
    }
    for (const name of names.filter(item => item.endsWith('.rels'))) {
      if (/TargetMode\s*=\s*["']External["']/i.test(await zip.file(name).async('string'))) throw new Error('模板包含外部链接，不能生成');
    }
    return {zip, features};
  }

  async function parseDocx(zip) {
    const xml = await zip.file('word/document.xml').async('string');
    if (xml.length > 5_000_000) throw new Error('Word模板正文结构过大');
    const doc = parseXml(xml), body = all(doc, 'body')[0];
    if (!body) throw new Error('Word模板缺少正文');
    if (['drawing', 'pict', 'altChunk', 'sdt', 'fldChar', 'fldSimple', 'ins', 'del'].some(name => all(body, name).length)) {
      throw new Error('Word模板含文本框、图片、域或修订内容，浏览器版暂不支持');
    }
    if (all(body, 'tbl').some(table => table.parentElement?.localName !== 'body')) throw new Error('Word模板包含嵌套表格，浏览器版暂不支持');
    return buildWordModel(doc);
  }

  function buildWordModel(doc) {
    const body = all(doc, 'body')[0], blocks = [], targets = [];
    let paragraphIndex = 0, tableIndex = 0;
    for (const child of body.children) {
      if (child.namespaceURI !== W) continue;
      if (child.localName === 'p') {
        const target = { id: `p:${paragraphIndex}`, kind: 'paragraph', label: `正文段落 ${paragraphIndex + 1}`, value: wordText(child), rowKey: '' };
        targets.push(target); blocks.push({ type: 'paragraph', target }); paragraphIndex += 1;
      } else if (child.localName === 'tbl') {
        const rows = direct(child, 'tr').map((row, rowIndex) => {
          const rowKey = `word:${tableIndex}:${rowIndex}`;
          const cells = direct(row, 'tc').map((cell, cellIndex) => {
            const target = { id: `t:${tableIndex}:r:${rowIndex}:c:${cellIndex}`, kind: 'word-cell', label: `表格 ${tableIndex + 1} 第 ${rowIndex + 1} 行第 ${cellIndex + 1} 格`, value: wordCellText(cell), rowKey, rowIndex, cellIndex, tableIndex };
            targets.push(target); return target;
          });
          return { rowKey, rowIndex, cells };
        });
        blocks.push({ type: 'table', tableIndex, rows }); tableIndex += 1;
      }
      if (targets.length > 1000) throw new Error('Word模板可映射位置超过 1,000 个，请简化模板');
    }
    return { type: 'docx', blocks, targets };
  }

  function parseXlsx() {
    const book = XLSX.read(state.templateBytes, { type: 'array', cellStyles: true, cellFormula: true, cellNF: true });
    if (!book.SheetNames.length) throw new Error('Excel模板中没有工作表');
    state.templateBook = book; state.templateSheet = book.SheetNames[0];
    setOptions($('templateSheet'), book.SheetNames, state.templateSheet); $('templateSheet').disabled = false; $('templateSheetLabel').hidden = false;
    buildExcelModel();
  }

  function excelTemplateSize(sheet) {
    // Excel 的 !ref 可能包含整行整列的空白格式。只收紧映射范围，不裁剪源工作表。
    const declared = XLSX.utils.decode_range(sheet['!ref'] || 'A1').e;
    const hasContent = cell => cell && (cell.f || C.text(cell.v).trim());
    let rows = 0, columns = 0;
    function include({ r, c }) {
      rows = Math.max(rows, r + 1);
      columns = Math.max(columns, c + 1);
    }
    for (const key of Object.keys(sheet)) {
      if (key[0] !== '!' && hasContent(sheet[key])) include(XLSX.utils.decode_cell(key));
    }
    for (const merge of sheet['!merges'] || []) {
      if (hasContent(sheet[XLSX.utils.encode_cell(merge.s)])) include(merge.e);
    }
    // 给末行或末列的标签保留下方明细行和右侧填写位置。
    if (declared.r >= rows) rows++;
    if (declared.c >= columns) columns++;
    rows = Math.max(rows, 12); columns = Math.max(columns, 6);
    if (rows * columns > 40000) throw new Error(`Excel 模板“${state.templateSheet}”的映射范围为 ${rows} 行 × ${columns} 列，超过 40,000 个单元格。请核对远端数据或合并区域。`);
    return { rows, columns };
  }

  function buildExcelModel() {
    const sheet = state.templateBook.Sheets[state.templateSheet];
    const { rows, columns } = excelTemplateSize(sheet);
    const modelRows = [], targets = [];
    for (let r = 0; r < rows; r += 1) {
      const rowKey = `excel:${r + 1}`, cells = [];
      for (let c = 0; c < columns; c += 1) {
        const address = XLSX.utils.encode_cell({ r, c }), cell = sheet?.[address];
        const target = { id: `x:${address}`, kind: 'excel-cell', label: `${state.templateSheet}!${address}`, value: cell?.w ?? C.text(cell?.v), rowKey, rowIndex: r, cellIndex: c, address };
        targets.push(target); cells.push(target);
      }
      modelRows.push({ rowKey, rowIndex: r, cells });
    }
    state.templateModel = { type: 'xlsx', rows: modelRows, targets, columns };
  }

  function setOptions(select, values, selected) {
    select.innerHTML = values.map(value => `<option ${value === selected ? 'selected' : ''}>${esc(value)}</option>`).join('');
  }

  function amountLabel(selections, rows) {
    try {
      const total = contractTotals(selections, rows);
      const band = total.cents > 3000000n ? '＞3万' : total.cents < 3000000n ? '＜3万' : '＝3万';
      return `合同总金额：￥${total.lower.replace(/\B(?=(\d{3})+(?!\d))/g, ',')}（${band}）`;
    } catch (_) { return '合同总金额：待核对'; }
  }

  function updateOrderAmounts(selections) {
    const list = state.purchaseList;
    const key = JSON.stringify([selections?.quantity, selections?.taxUnitPrice, !!state.templateModel?.formulaLayout]);
    if (!list || list.amountKey === key) return;
    list.amountKey = key;
    const labels = $('orderOptions').querySelectorAll('.order-amount');
    list.items.forEach((item, index) => {
      try {
        const order = prepareOrderDetails(C.selectPurchaseOrders(list, new Set([item.id])));
        const fields = selections || {
          quantity: list.quantity,
          taxUnitPrice: bestOrderHeaderFrom(BUSINESS_FIELDS.find(field => field.key === 'taxUnitPrice'), order.headers)
        };
        labels[index].textContent = amountLabel(fields, order.rows);
      } catch (_) { labels[index].textContent = '合同总金额：待核对'; }
    });
  }

  function updateAll() {
    const ready = !!(state.order && state.templateModel);
    $('mappingStage').hidden = !ready; $('confirmStage').hidden = !ready;
    $('orderMeta').textContent = state.order
      ? `${state.order.sectionCount > 1 ? `${state.order.sectionCount} 张订单 · ` : ''}${state.order.rows.length} 行 · ${state.order.headers.length} 个字段`
      : state.purchaseList ? '请选择采购订单号' : '尚未读取订单';
    if (ready) { ensureBusinessMappings(); renderBusinessMappings(); }
    updateOrderAmounts(ready ? state.fieldSelections : null);
    const summary = [];
    if (state.orderFile && state.order) {
      const selections = ready ? state.fieldSelections : Object.fromEntries(
        ACTIVE_FIELDS.map(field => [field.key, field.automatic || bestOrderHeader(field)])
      );
      const countText = state.order.sectionCount > 1 ? `${state.order.sectionCount}张单，${state.order.rows.length}行` : `${state.order.rows.length}行`;
      summary.push(`订单：${state.orderFile.name}（${countText}）｜${amountLabel(selections)}`);
    } else if (state.orderFile && state.purchaseList) summary.push(`订单：${state.orderFile.name}（请选择采购订单号）`);
    if (state.templateFile) summary.push(`模板：${state.templateFile.name}`);
    $('fileSummary').textContent = summary.join('；') || '等待上传订单和合同模板';
    const selectedCount = ACTIVE_FIELDS.filter(field => field.automatic || state.fieldSelections[field.key]).length;
    $('mappingStatus').textContent = ready ? `${mappedEntries().length} / ${selectedCount} 已识别` : '0 个映射';
    updateConfirmation(); updateSteps();
  }

  function normalizeBusinessLabel(value) {
    return C.text(value).toUpperCase().replace(/[^A-Z0-9\u4e00-\u9fff]/g, '');
  }

  function fieldMatchScore(value, definition) {
    if (definition.key === 'buyer') {
      // 签署日期、盖章和正文也会出现“甲方”，只匹配独立的公司名称标签。
      const label = normalizeBusinessLabel(C.text(value).split(/[：:]/, 1)[0]);
      return definition.aliases.some(alias => normalizeBusinessLabel(alias) === label) ? 100 + label.length : 0;
    }
    const text = normalizeBusinessLabel(value); if (!text) return 0;
    let score = 0;
    for (const alias of definition.aliases) {
      const candidate = normalizeBusinessLabel(alias); if (!candidate) continue;
      if (text === candidate) score = Math.max(score, 100 + candidate.length);
      else if (candidate.length >= 4 && text.includes(candidate)) score = Math.max(score, 60 + candidate.length);
      else if (text.length >= 4 && candidate.includes(text)) score = Math.max(score, 40 + text.length);
    }
    return score;
  }

  function inlineTotalTemplate(definition, value) {
    const source = C.text(value);
    const pattern = definition.key === 'taxTotalLower'
      ? /^([\s\S]*?人民币小写\s*[：:]?)[\s\u00a0]*(元)\s*$/
      : definition.key === 'taxTotalUpper'
        ? /^([\s\S]*?人民币大写\s*[：:]?)[\s\u00a0]*([圆元]整)\s*$/
        : null;
    const match = pattern?.exec(source);
    return match ? { prefix: match[1].trimEnd(), suffix: match[2] } : null;
  }

  function inlineSingleTemplate(definition, value) {
    if (definition.key === 'buyer') {
      const match = /^([^：:\n\r]+[：:])\s*([^：:\n\r]*)$/.exec(C.text(value).trim());
      if (!match || !/^(?:[\s_＿—-]*|待填写?|.*(?:公司|企业|厂|集团))$/.test(match[2])) return null;
      return { prefix: match[1], suffix: '', hasValue: !!match[2] };
    }
    if (!['contractNumber', 'signDate'].includes(definition.key)) return null;
    const source = C.text(value);
    // Only replace a recognizable value slot; preserve surrounding signature text.
    for (const alias of [...definition.aliases].sort((a, b) => b.length - a.length)) {
      const label = [...alias].join('\\s*');
      const match = new RegExp(`(${label}[ \t]*[：:]?)([^\\n\\r]*)`).exec(source);
      if (!match) continue;
      const tail = match[2].trim();
      const placeholder = /^[\s_＿—－.·…/年月日{}【】\[\]（）()0-9-]*$/.test(tail) || /^(待填写?|请选择|填写日期|填写时间)$/.test(tail);
      const identifier = definition.key === 'contractNumber' && /^[A-Za-z0-9][A-Za-z0-9_./-]*$/.test(tail);
      if (!placeholder && !identifier && definition.key !== 'contractNumber') continue;
      return { prefix: source.slice(0, match.index) + match[1].trimEnd() + (/[：:]$/.test(match[1].trimEnd()) ? '' : '：'), suffix: source.slice(match.index + match[0].length), hasValue: !!tail };
    }
    return null;
  }

  function bestDefinition(value, kind = '') {
    return BUSINESS_FIELDS.filter(field => !kind || field.kind === kind).map(field => ({ field, score: fieldMatchScore(value, field) })).sort((a, b) => b.score - a.score)[0];
  }

  function bestOrderHeaderFrom(definition, headers, rightSideFields = {}) {
    const rightSideHeader = rightSideFields?.[definition.key];
    if (rightSideHeader) return rightSideHeader;
    const best = (headers || []).map(header => ({ header, score: fieldMatchScore(header, definition) })).sort((a, b) => b.score - a.score)[0];
    return best?.score > 0 ? best.header : '';
  }

  function bestOrderHeader(definition) {
    // 仅改变合同明细的默认写入值，解析订单时仍需从备注读取“详见备注”的交货时间。
    if (definition.key === 'unit') return '@slash';
    if (definition.key === 'remark') return state.order.headers.find(C.isStockOa) || '@slash';
    return bestOrderHeaderFrom(definition, state.order.headers, state.order.rightSideFields);
  }

  function detailRecords(selections = state.fieldSelections) {
    if (state.order?.ids) return state.order.rows;
    return C.selectDetailRows(state.order?.rows || [], state.order?.headers || [], selections);
  }

  function detailTemplateRowCount() {
    if (!state.detailRow) return 1;
    const sequenceTargetId = mappedEntries().find(([, mapping]) => mapping.mode === 'detail' && mapping.businessKey === 'sequence')?.[0]
      || state.templateBindings?.sequence?.targetId;
    const sequenceTarget = sequenceTargetId ? findTarget(sequenceTargetId) : null;
    return C.reservedDetailRowCount(templateRows(), state.detailRow, sequenceTarget?.cellIndex || 0);
  }

  function templateRows() {
    if (state.templateModel.type === 'docx') return state.templateModel.blocks.filter(block => block.type === 'table').flatMap(block => block.rows);
    return state.templateModel.rows;
  }

  function locateRow(rowKey) { return templateRows().find(row => row.rowKey === rowKey); }

  function nextWritableTemplateCell(row, labelCell) {
    if (state.templateModel.type !== 'xlsx') return row?.cells.find(cell => cell.cellIndex === labelCell.cellIndex + 1);
    const sheet = state.templateBook?.Sheets[state.templateSheet], rowIndex = labelCell.rowIndex;
    const labelMerge = (sheet?.['!merges'] || []).find(range => rowIndex >= range.s.r && rowIndex <= range.e.r && labelCell.cellIndex >= range.s.c && labelCell.cellIndex <= range.e.c);
    const nextColumn = (labelMerge?.e.c ?? labelCell.cellIndex) + 1;
    const candidateMerge = (sheet?.['!merges'] || []).find(range => rowIndex >= range.s.r && rowIndex <= range.e.r && nextColumn >= range.s.c && nextColumn <= range.e.c);
    const targetColumn = candidateMerge?.s.c ?? nextColumn;
    return row?.cells.find(cell => cell.cellIndex === targetColumn);
  }

  function templatePartyForTarget(target) {
    const ownText = normalizeBusinessLabel(target?.value);
    if (ownText.includes('甲方') && ownText.includes('乙方')) return 'ambiguous';
    if (ownText.includes('甲方')) return 'buyer';
    if (ownText.includes('乙方')) return 'supplier';
    const rows = templateRows(), rowIndex = rows.findIndex(row => row.rowKey === target?.rowKey);
    const scope = C.text(target?.rowKey).replace(/:\d+$/, '');
    for (let index = rowIndex - 1, distance = 1; index >= 0 && distance <= 3; index -= 1, distance += 1) {
      const row = rows[index];
      if (!C.text(row?.rowKey).startsWith(`${scope}:`)) break;
      const nearby = [...(row.cells || [])].sort((left, right) => Math.abs(left.cellIndex - target.cellIndex) - Math.abs(right.cellIndex - target.cellIndex));
      for (const cell of nearby) {
        if (Math.abs(cell.cellIndex - target.cellIndex) > 1) continue;
        const text = normalizeBusinessLabel(cell.value);
        if (text.includes('甲方')) return 'buyer';
        if (text.includes('乙方')) return 'supplier';
      }
    }
    return '';
  }

  function detectTemplateBindings() {
    const bindings = {}, rows = templateRows(), detailFields = BUSINESS_FIELDS.filter(field => field.kind === 'detail');
    let bestHeader = null;
    for (let index = 0; index < rows.length - 1; index += 1) {
      const matches = new Map(); let score = 0;
      for (const cell of rows[index].cells) {
        const found = bestDefinition(cell.value, 'detail');
        if (found?.score > 0 && !matches.has(found.field.key)) { matches.set(found.field.key, cell); score += found.score; }
      }
      if (matches.size && (!bestHeader || matches.size > bestHeader.matches.size || (matches.size === bestHeader.matches.size && score > bestHeader.score))) {
        bestHeader = { index, matches, score };
      }
    }
    state.detailRow = '';
    if (bestHeader) {
      const detailRow = rows[bestHeader.index + 1]; state.detailRow = detailRow.rowKey;
      for (const definition of detailFields) {
        const headerCell = bestHeader.matches.get(definition.key); if (!headerCell) continue;
        const target = detailRow.cells.find(cell => cell.cellIndex === headerCell.cellIndex);
        if (target) bindings[definition.key] = { targetId: target.id, mode: 'detail', templateLabel: headerCell.value };
      }
    }
    const excludedRows = new Set([bestHeader ? rows[bestHeader.index].rowKey : '', state.detailRow].filter(Boolean));
    const usedTargets = new Set(Object.values(bindings).map(binding => binding.targetId));
    for (const definition of ACTIVE_FIELDS.filter(field => field.kind === 'single')) {
      let best = null;
      for (const labelTarget of state.templateModel.targets) {
        if (excludedRows.has(labelTarget.rowKey)) continue;
        let score = fieldMatchScore(labelTarget.value, definition);
        if (score <= 0) continue;
        if (definition.key === 'signDate') {
          const party = templatePartyForTarget(labelTarget);
          if (party === 'supplier' || party === 'ambiguous') continue;
          if (party === 'buyer') score += 1000;
        }
        let inline = inlineTotalTemplate(definition, labelTarget.value);
        const row = locateRow(labelTarget.rowKey), next = nextWritableTemplateCell(row, labelTarget);
        const protectedBuyerCell = definition.key === 'buyer' && /地址|授权代表|签字|签章|盖章|签署|联系人|联系电话|[\r\n]/.test(C.text(next?.value).trim());
        const canUseNext = next && !protectedBuyerCell && !usedTargets.has(next.id) && (!bestDefinition(next.value)?.score || /待填|填写|空白/.test(C.text(next.value)));
        const inlineSingle = inlineSingleTemplate(definition, labelTarget.value);
        if (definition.key === 'buyer' && /[：:]/.test(labelTarget.value) && !inlineSingle) continue;
        const identifierMerge = definition.key === 'contractNumber' && state.templateType === 'xlsx'
          && (state.templateBook?.Sheets[state.templateSheet]?.['!merges'] || []).some(range => range.s.r === labelTarget.rowIndex && range.s.c === labelTarget.cellIndex && range.e.c > range.s.c);
        if (inlineSingle && (!canUseNext || inlineSingle.hasValue || identifierMerge)) inline = inlineSingle;
        if (RIGHT_SIDE_VALUE_FIELDS.has(definition.key) && !canUseNext && !inline) continue;
        if (canUseNext && !inline) score += 10;
        const target = inline ? labelTarget : (canUseNext ? next : labelTarget);
        if (usedTargets.has(target.id)) continue;
        if (!best || score > best.score) best = { labelTarget, target, score, inline };
      }
      if (!best) continue;
      const { labelTarget, target } = best;
      bindings[definition.key] = {
        targetId: target.id,
        mode: 'single',
        preserveLabel: target.id === labelTarget.id,
        labelText: labelTarget.value,
        inlinePrefix: best.inline?.prefix || '',
        inlineSuffix: best.inline?.suffix || '',
        templateLabel: best.inline ? `${labelTarget.value} → 标签后填写` : (RIGHT_SIDE_VALUE_FIELDS.has(definition.key) ? `${labelTarget.value} → 右侧填写位置` : labelTarget.value),
      };
      usedTargets.add(target.id);
    }
    state.templateBindings = bindings;
    if (state.templateModel.type === 'xlsx' && state.templateBook) {
      state.templateModel.formulaLayout = contractFormulaLayout(state.templateBook.Sheets[state.templateSheet], bindings);
    }
  }

  function ensureBusinessMappings() {
    const signature = `${state.fingerprint}:${state.templateSheet}:${state.orderSheet}:${state.order.headers.join('|')}`;
    if (state.mappingSignature !== signature) {
      for (const definition of ACTIVE_FIELDS) {
        if (definition.automatic) state.fieldSelections[definition.key] = definition.automatic;
        else if (state.fieldSelections[definition.key] !== '@slash' && !state.order.headers.includes(state.fieldSelections[definition.key])) state.fieldSelections[definition.key] = bestOrderHeader(definition);
      }
      const deliveryField = state.fieldSelections.deliveryTime;
      if (deliveryField && !state.fieldStrategies.deliveryTime && C.distinctValues(state.order.rows, deliveryField).length > 1) {
        state.fieldStrategies.deliveryTime = 'merge';
      }
      state.mappingSignature = signature;
    }
    detectTemplateBindings(); rebuildMappings();
  }

  function rebuildMappings() {
    const mappings = {};
    for (const definition of ACTIVE_FIELDS) {
      const binding = state.templateBindings[definition.key], field = definition.key === 'contractNumber' ? '@empty-contract-number' : state.fieldSelections[definition.key];
      if (!binding || !field) continue;
      if (definition.key === 'buyer' && !state.order.buyer) continue;
      const values = field.startsWith('@') ? [] : C.distinctValues(state.order.rows, field);
      mappings[binding.targetId] = {
        field, mode: binding.mode, businessKey: definition.key, preserveLabel: !!binding.preserveLabel, labelText: binding.labelText || '',
        inlinePrefix: binding.inlinePrefix || '', inlineSuffix: binding.inlineSuffix || '',
        strategy: binding.mode === 'single' ? (values.length <= 1 ? 'first' : (state.fieldStrategies?.[definition.key] || '')) : '',
      };
    }
    state.mappings = mappings;
  }

  function renderBusinessMappings() {
    if (!state.fieldStrategies) state.fieldStrategies = {};
    const mapped = new Set(mappedEntries().map(([, mapping]) => mapping.businessKey));
    const detected = Object.keys(state.templateBindings).length;
    const detailRows = detailRecords();
    const termsSummary = state.templateModel.formulaLayout ? '；保留模板条款、版式及金额公式'
      : findLegacyTermsTarget() ? '；已识别旧版残缺条款，将补全标准条款 1—9' : '';
    $('templateDetectionSummary').textContent = `模板自动识别 ${detected} 个可写字段；序号按 ${detailRows.length} 条物料明细自动生成${termsSummary}`;
    $('businessMappingRows').innerHTML = ACTIVE_FIELDS.map(definition => {
      const selection = state.fieldSelections[definition.key] || '', binding = state.templateBindings[definition.key];
      const values = selection && selection !== '@sequence' ? C.distinctValues(state.order.rows, selection) : [];
      const conflict = definition.key !== 'contractNumber' && definition.kind === 'single' && values.length > 1;
      const defaultOption = ['unit', 'remark'].includes(definition.key) ? `<option value="@slash" ${selection === '@slash' ? 'selected' : ''}>填 /</option>` : '';
      const options = definition.key === 'buyer' ? `<option value="@buyer">${esc(state.order.buyer || state.order.buyerIssue || '未读取到采购组织，保留模板原值')}</option>`
        : definition.key === 'contractNumber' ? `<option value="${esc(selection)}">固定留空（清除模板原编号）</option>` : definition.automatic
        ? `<option value="${definition.automatic}">${esc(definition.automaticLabel)}</option>`
        : `<option value="">不填写</option>${defaultOption}${state.order.headers.map(header => `<option value="${esc(header)}" ${header === selection ? 'selected' : ''}>${esc(header)}</option>`).join('')}`;
      const inputControl = definition.manualInput === 'date'
        ? `<input class="business-field-select business-date-input" type="date" data-manual-key="${definition.key}" value="${esc(state.manualValues?.[definition.key] || '')}" aria-label="请选择${esc(definition.label)}" />`
        : `<select class="business-field-select" data-field-key="${definition.key}" ${definition.automatic || definition.key === 'contractNumber' ? 'disabled' : ''} aria-label="${esc(definition.label)}对应订单列">${options}</select>`;
      const strategy = conflict ? `<select class="business-field-select business-strategy-select" data-strategy-key="${definition.key}" aria-label="${esc(definition.label)}多值处理"><option value="">该列有多个值，请选择处理方式</option><option value="first" ${state.fieldStrategies[definition.key] === 'first' ? 'selected' : ''}>取第一条非空值</option><option value="merge" ${state.fieldStrategies[definition.key] === 'merge' ? 'selected' : ''}>合并去重值</option><option value="sum" ${state.fieldStrategies[definition.key] === 'sum' ? 'selected' : ''}>求和</option></select>` : '';
      const success = !!(binding && selection && mapped.has(definition.key));
      const sourceTotal = definition.key === 'taxTotalLower' ? state.order.sourceTotals?.lower : definition.key === 'taxTotalUpper' ? state.order.sourceTotals?.upper : undefined;
      const sourceNote = sourceTotal !== undefined ? `<small class="business-source-total">原表核对值：${esc(sourceTotal || '未提供')}</small>` : '';
      const templateField = binding?.templateLabel || (definition.manualInput === 'date' ? '未识别到日期填写位置，所选日期暂不写入模板' : '未识别到对应字段');
      return `<div class="business-mapping-row" role="row" data-business-key="${definition.key}">
        <div class="business-field-name" role="cell" data-cell-label="映射字段"><strong>${esc(definition.label)}</strong><small>${definition.automatic ? esc(definition.automaticLabel) : esc(definition.aliases.slice(0, 3).join('、'))}</small></div>
        <div class="business-order-field" role="cell" data-cell-label="订单明细">${inputControl}${strategy}${sourceNote}</div>
        <span class="business-template-field" role="cell" data-cell-label="合同模板">${esc(templateField)}</span>
        <span class="template-detection ${success ? 'detected' : ''}" role="cell"><span class="mobile-cell-label" aria-hidden="true">是否识别：</span><span class="detection-text">${success ? '识别成功' : '未识别'}</span></span>
        <span class="business-write-mode" role="cell" data-cell-label="写入方式">${definition.key === 'remark' && selection && selection !== '@slash' ? '相邻相同备注纵向合并' : esc(definition.writeMode || (definition.kind === 'detail' ? '按订单逐行写入' : '填充内容'))}</span>
      </div>`;
    }).join('');
    $('businessMappingRows').querySelectorAll('[data-field-key]').forEach(select => select.addEventListener('change', event => {
      const key = event.target.dataset.fieldKey, value = event.target.value;
      state.fieldSelections[key] = value;
      state.fieldStrategies[key] = key === 'deliveryTime' && value && C.distinctValues(state.order.rows, value).length > 1 ? 'merge' : '';
      invalidateOutput(); rebuildMappings(); saveMapping(); updateAll();
    }));
    $('businessMappingRows').querySelectorAll('[data-strategy-key]').forEach(select => select.addEventListener('change', event => {
      state.fieldStrategies[event.target.dataset.strategyKey] = event.target.value;
      invalidateOutput(); rebuildMappings(); saveMapping(); updateAll();
    }));
    $('businessMappingRows').querySelectorAll('[data-manual-key]').forEach(input => input.addEventListener('input', event => {
      state.manualValues[event.target.dataset.manualKey] = event.target.value;
      // Keep the native date input mounted while the calendar/keyboard is active.
      invalidateOutput(); rebuildMappings(); updateConfirmation(); updateSteps();
    }));
  }

  async function renderGeneratedPdf() {
    if (!state.previewDocument && !state.previewPdfiumDocument) return;
    state.previewPage = Math.max(0, Math.min(state.previewPage, state.previewPageCount - 1));
    const pageNumber = state.previewPage + 1, renderToken = ++state.previewRenderToken;
    $('generatedPreview').innerHTML = `<div class="pdf-preview-shell"><canvas class="pdf-preview-canvas" data-page="${pageNumber}" aria-label="生成合同PDF第${pageNumber}页"></canvas><div class="pdf-preview-watermark" aria-label="仅供确认，非盖章版">${'<span aria-hidden="true">仅供确认，非盖章版</span>'.repeat(3)}</div><span class="pdf-render-status">正在渲染第 ${pageNumber} 页…</span></div>`;
    $('resultPagination').hidden = state.previewPageCount <= 1;
    $('resultPageLabel').textContent = `第 ${pageNumber} / ${state.previewPageCount} 页`;
    $('resultPrevious').disabled = state.previewPage === 0;
    $('resultNext').disabled = state.previewPage >= state.previewPageCount - 1;
    $('resultPagination').dataset.totalPages = String(state.previewPageCount);
    $('resultPagination').dataset.currentPage = String(state.previewPage + 1);
    try {
      const host = $('generatedPreview'), shell = host.querySelector('.pdf-preview-shell'), canvas = host.querySelector('.pdf-preview-canvas');
      const availableWidth = Math.min(794, Math.max(260, host.clientWidth - 48));
      if (state.previewMode === 'pdfium') {
        const dimensions = await state.previewPdfiumDocument.renderPage(state.previewPage, availableWidth, canvas);
        canvas.dataset.renderer = 'pdfium';
        shell.style.width = `${Math.ceil(dimensions.width)}px`; shell.style.height = `${Math.ceil(dimensions.height)}px`;
      } else {
        const pdfPage = await state.previewDocument.getPage(pageNumber);
        if (renderToken !== state.previewRenderToken) return;
        const baseViewport = pdfPage.getViewport({ scale: 1 });
        const cssScale = availableWidth / baseViewport.width, pixelRatio = Math.min(window.devicePixelRatio || 1, 2);
        const cssViewport = pdfPage.getViewport({ scale: cssScale }), renderViewport = pdfPage.getViewport({ scale: cssScale * pixelRatio });
        canvas.width = Math.ceil(renderViewport.width); canvas.height = Math.ceil(renderViewport.height);
        canvas.style.width = `${Math.ceil(cssViewport.width)}px`; canvas.style.height = `${Math.ceil(cssViewport.height)}px`;
        shell.style.width = `${Math.ceil(cssViewport.width)}px`; shell.style.height = `${Math.ceil(cssViewport.height)}px`;
        await pdfPage.render({ canvasContext: canvas.getContext('2d', { alpha: false }), viewport: renderViewport }).promise;
        pdfPage.cleanup();
      }
      if (renderToken !== state.previewRenderToken) return;
      canvas.dataset.rendered = 'true'; shell.querySelector('.pdf-render-status')?.remove();
    } catch (error) {
      if (renderToken !== state.previewRenderToken) return;
      $('generatedPreview').innerHTML = `<div class="pdf-render-error">生成PDF第 ${pageNumber} 页渲染失败：${esc(error.message || '未知错误')}</div>`;
    }
  }

  function changePreviewPage(offset) {
    if (!state.previewDocument && !state.previewPdfiumDocument) return;
    const total = state.previewPageCount || 1, next = Math.max(0, Math.min(state.previewPage + offset, total - 1));
    if (next === state.previewPage) return;
    state.previewPage = next; renderGeneratedPdf(); $('generatedPreview').scrollTop = 0; $('generatedPreview').scrollLeft = 0;
  }

  function mappedEntries() { return Object.entries(state.mappings).filter(([, mapping]) => mapping?.field); }
  function findTarget(id) { return state.templateModel?.targets.find(target => target.id === id); }
  function emptyUnmappedDetailTargets() {
    return Object.values(state.templateBindings).filter(binding => binding.mode === 'detail')
      .map(binding => findTarget(binding.targetId))
      .filter(target => target?.rowKey === state.detailRow && !state.mappings[target.id]?.field && !C.text(target.value).trim());
  }

  function updateAutomaticOutputName(orderNumbers) {
    const buyer = state.order.buyerIssue ? null : state.order.buyer || '';
    if (state.partiesBuyer !== buyer) {
      const supplier = $('outputParties').value.split(/[&＆]/)[0].trim();
      $('outputParties').value = buyer === null ? supplier : C.contractParties(state.templateFile.name, buyer, supplier);
      state.partiesBuyer = buyer;
    }
    if (state.customOutputName) return;
    let amount = '';
    try { amount = contractTotals().lower; } catch (_) { /* Invalid amounts are reported by confirmation validation. */ }
    const joined = orderNumbers.join('、');
    const number = joined.length <= 100 ? joined : `${orderNumbers[0]}等${orderNumbers.length}单`;
    const parties = $('outputParties').value.trim().replace(/^(?:合同-)+/, '');
    const parts = ['合同', parties, state.manualValues.signDate || '', amount, number];
    $('outputName').value = parts.map(value => C.text(value).trim()).filter(Boolean).join('-');
  }

  function updateConfirmation() {
    if (uploadsPending.order || uploadsPending.template || state.purchaseList?.restoring) { $('generateContract').disabled = true; return; }
    if (!state.order || !state.templateModel) { $('generateContract').disabled = true; return; }
    const orderNumbers = state.order.ids || state.order.purchaseNumbers || [];
    updateAutomaticOutputName(orderNumbers);
    const issues = C.mappingIssues(state.order.rows, state.mappings, state.detailRow);
    if (state.order.buyerIssue) issues.push(state.order.buyerIssue);
    if (state.detailRow && !mappedEntries().some(([id, mapping]) => mapping.mode === 'detail' && findTarget(id)?.rowKey === state.detailRow)) issues.push('明细模板行还没有映射任何订单字段');
    const notDetected = ACTIVE_FIELDS.filter(field => state.fieldSelections[field.key] && !state.templateBindings[field.key] && (field.key !== 'buyer' || state.order.buyer)).map(field => field.label);
    const outputName = C.sanitizeFileName($('outputName').value);
    if (!$('outputName').value.trim()) issues.push('请填写合同文件名称');
    if (state.templateBindings.signDate && !C.text(state.manualValues?.signDate).trim()) issues.push('请选择甲方签署日期，选择后才能生成PDF预览');
    const detailRows = detailRecords();
    if (state.templateModel.formulaLayout && !detailRows.length) issues.push('没有可生成合同的物料明细，请核对采购订单。');
    if (state.templateBindings.taxAmount || state.templateBindings.taxTotalLower || state.templateBindings.taxTotalUpper) {
      try { contractTotals(); } catch (error) { issues.push(error.message); }
    }
    const detailNote = state.order.sectionCount > 1
      ? `（合并 ${state.order.sectionCount} 张采购订单）`
      : detailRows.length !== state.order.rows.length
        ? `（原表 ${state.order.rows.length} 行）`
        : '';
    const summaryRows = [
      ['订单工作表', state.orderSheet],
      ...(orderNumbers.length ? [['采购订单号', orderNumbers.join('、')]] : []),
      ...(state.templateBindings.buyer ? [['采购方（甲方）', state.order.buyer || state.order.buyerIssue || '未读取到采购组织，请核对模板原值']] : []),
      ['物料明细', `识别 ${detailRows.length} 条物料明细${detailNote}`],
      ['合同模板', state.templateFile.name],
      ...(state.templateSheet ? [['合同工作表', state.templateSheet]] : []),
      ['输出文件', `${outputName}.${state.templateType}`],
    ];
    $('confirmSummary').innerHTML = summaryRows.map(([label, value]) => `<div class="confirm-summary-row"><dt>${esc(label)}</dt><dd>${esc(value)}</dd></div>`).join('');
    let totalWarnings = [];
    try { totalWarnings = C.compareSourceTotals(state.order.sourceTotals, contractTotals()); } catch (_) {}
    const sourceWarnings = totalWarnings.length ? `<div class="warnings">${totalWarnings.map(esc).join('<br>')}；合同仍按数量 × 含税单价计算。</div>` : '';
    const warnings = notDetected.length ? `<div class="warnings">模板中未识别：${esc(notDetected.join('、'))}；这些字段本次不会写入。</div>` : '';
    $('contractIssues').innerHTML = `${issues.length ? `<ul>${issues.map(issue => `<li>${esc(issue)}</li>`).join('')}</ul>` : '<div class="ready">映射检查通过，可以生成PDF预览。</div>'}${warnings}${sourceWarnings}`;
    $('generateContract').disabled = state.busy || issues.length > 0 || !$('confirmGenerate').checked;
  }

  function updateSteps() {
    const steps = [...$('contractSteps').children];
    const mapped = !!state.order && mappedEntries().length > 0;
    const values = [!!state.order, !!state.templateModel, mapped, !!state.outputPdf, !!state.outputPdf && $('confirmExport').checked];
    let active = values.findIndex(value => !value); if (active < 0) active = 4;
    steps.forEach((step, index) => { step.classList.toggle('done', values[index] && index < active); step.classList.toggle('active', index === active); });
  }

  async function generate() {
    updateConfirmation(); if ($('generateContract').disabled) return;
    invalidateOutput();
    state.busy = true; $('generateContract').textContent = '正在生成合同…'; updateConfirmation(); status('正在生成合同副本…');
    const controls = [...document.querySelectorAll('input,select,button')].map(element => [element, element.disabled]);
    for (const [element] of controls) element.disabled = true;
    try {
      if (state.purchaseList) {
        await state.purchaseList.historyReady;
        if ($('orderHistoryHint').textContent) toast($('orderHistoryHint').textContent);
      }
      const { blob, pdfSource = blob } = state.templateType === 'docx' ? { blob: await generateDocx() } : await generateXlsx();
      state.output = blob; state.outputFileName = `${C.sanitizeFileName($('outputName').value)}.${state.templateType}`;
      $('generateContract').textContent = '正在转换PDF…';
      let pdfFile = await convertContractWithRetry(pdfSource, state.outputFileName);
      status('PDF已转换，正在准备预览…');
      try { state.outputPdf = await preparePdfPreview(pdfFile, false); }
      catch (error) {
        if (error.code !== 'PDF_PARSE_FAILED') throw error;
        status('第一次PDF结果无法解析，正在自动重新转换…');
        pdfFile = await convertContractWithRetry(pdfSource, state.outputFileName);
        state.outputPdf = await preparePdfPreview(pdfFile, true);
      }
      state.outputPdfFileName = `${C.sanitizeFileName($('outputName').value)}.pdf`;
      if (state.purchaseList) {
        const selected = new Set(state.order.ids);
        state.outputOrderIds = selected;
        for (const item of state.purchaseList.items) if (selected.has(item.id)) item.previewed = true;
        showOrderProgress();
      }
      $('resultStage').hidden = false;
      $('downloadContract').textContent = `下载 ${state.templateType.toUpperCase()}`;
      $('downloadPdf').textContent = '下载 PDF';
      $('confirmExport').checked = false; updateExportButtons(); renderGeneratedPdf();
      const previewText = `${state.previewPageCount}页，${state.previewMode === 'legacy' ? '兼容渲染，' : state.previewMode === 'pdfium' ? 'PDFium完整渲染，' : ''}整页显示`;
      saveMapping(); status(`PDF预览已生成：${state.outputPdfFileName}（${previewText}）`, 'success'); toast('PDF预览生成完成，请核对后确认导出', 'success'); updateSteps();
      $('resultStage').scrollIntoView({ behavior: 'smooth', block: 'start' });
    } catch (error) { status(error.message, 'error'); toast(error.message, 'error'); }
    finally {
      for (const [element, disabled] of controls) element.disabled = disabled;
      $('resultPrevious').disabled = state.previewPage === 0;
      $('resultNext').disabled = state.previewPage >= state.previewPageCount - 1;
      state.busy = false; $('generateContract').textContent = '生成PDF预览'; updateConfirmation(); updateExportButtons();
    }
  }

  async function preparePdfPreview(file, allowCompatPreview) {
    let normalized = await normalizePdfFile(file, state.outputFileName.replace(/\.[^.]+$/, '.pdf'));
    const forceLegacyPreview = !!window.__CONTRACT_FORCE_LEGACY_PDF_PREVIEW__;
    const forcePdfiumPreview = !!window.__CONTRACT_FORCE_PDFIUM_PREVIEW__;
    let usedLegacyRenderer = false;
    let pdfjs = null;
    let result = { document: null, lastError: null };
    if (forceLegacyPreview || forcePdfiumPreview) {
      result = { document: null, lastError: new Error('测试兼容预览') };
    } else {
      try {
        pdfjs = await loadPdfJs();
        result = await parsePdfDocument(pdfjs, await normalized.arrayBuffer());
      } catch (error) {
        result = { document: null, lastError: error };
      }
    }
    if (!result.document && window.PDFLib?.PDFDocument) {
      try {
        const repaired = await window.PDFLib.PDFDocument.load(await normalized.arrayBuffer(), { ignoreEncryption: false, updateMetadata: false });
        const repairedBytes = await repaired.save({ useObjectStreams: false, addDefaultPage: false, updateFieldAppearances: false });
        normalized = await normalizePdfFile(repairedBytes, normalized.name);
        if (!forceLegacyPreview && !forcePdfiumPreview && pdfjs) result = await parsePdfDocument(pdfjs, await normalized.arrayBuffer());
      } catch (error) {
        result.lastError = error;
      }
    }
    if (!result.document && !forcePdfiumPreview) {
      try {
        const legacyPdfJs = await loadLegacyPdfJs();
        result = await parsePdfDocument(legacyPdfJs, await normalized.arrayBuffer());
        usedLegacyRenderer = !!result.document;
      } catch (error) {
        result.lastError = error;
      }
    }
    const document = result.document;
    if (!document) {
      if (allowCompatPreview) {
        try {
          const pdfiumDocument = await openPdfiumDocument(new Uint8Array(await normalized.arrayBuffer()));
          releasePreviewDocument();
          state.previewPdfiumDocument = pdfiumDocument;
          state.previewMode = 'pdfium';
          state.previewPageCount = pdfiumDocument.pageCount;
          state.previewPage = 0;
          return normalized;
        } catch (error) {
          result.lastError = error;
        }
      }
      const parseError = new Error('生成的PDF无法完整读取，请重新生成');
      parseError.code = 'PDF_PARSE_FAILED';
      parseError.cause = result.lastError;
      throw parseError;
    }
    if (!document.numPages) { document.destroy(); throw new Error('生成的PDF没有页面'); }
    if (document.numPages > 500) { document.destroy(); throw new Error('生成的PDF超过500页，请拆分订单'); }
    releasePreviewDocument();
    state.previewDocument = document; state.previewMode = usedLegacyRenderer ? 'legacy' : 'pdfjs'; state.previewPageCount = document.numPages; state.previewPage = 0;
    return normalized;
  }

  async function openPdfiumDocument(bytes) {
    const pdfium = await loadPdfium();
    const filePtr = pdfium.pdfium.wasmExports.malloc(bytes.length);
    pdfium.pdfium.HEAPU8.set(bytes, filePtr);
    const docPtr = pdfium.FPDF_LoadMemDocument(filePtr, bytes.length, 0);
    if (!docPtr) {
      const errorCode = pdfium.FPDF_GetLastError();
      pdfium.pdfium.wasmExports.free(filePtr);
      throw new Error(`PDFium无法读取PDF（错误 ${errorCode}）`);
    }
    const pageCount = pdfium.FPDF_GetPageCount(docPtr);
    if (!pageCount) {
      pdfium.FPDF_CloseDocument(docPtr); pdfium.pdfium.wasmExports.free(filePtr);
      throw new Error('生成的PDF没有页面');
    }
    if (pageCount > 500) {
      pdfium.FPDF_CloseDocument(docPtr); pdfium.pdfium.wasmExports.free(filePtr);
      throw new Error('生成的PDF超过500页，请拆分订单');
    }
    let closed = false;
    return {
      pageCount,
      close() {
        if (closed) return;
        closed = true; pdfium.FPDF_CloseDocument(docPtr); pdfium.pdfium.wasmExports.free(filePtr);
      },
      async renderPage(pageIndex, availableWidth, canvas) {
        if (closed) throw new Error('PDFium预览已关闭');
        const pagePtr = pdfium.FPDF_LoadPage(docPtr, pageIndex);
        if (!pagePtr) throw new Error(`PDFium无法读取第 ${pageIndex + 1} 页`);
        try {
          const pageWidth = pdfium.FPDF_GetPageWidthF(pagePtr), pageHeight = pdfium.FPDF_GetPageHeightF(pagePtr);
          if (!(pageWidth > 0 && pageHeight > 0)) throw new Error('PDF页面尺寸无效');
          const cssScale = availableWidth / pageWidth, pixelRatio = Math.min(window.devicePixelRatio || 1, 2);
          const width = Math.max(1, Math.round(pageWidth * cssScale * pixelRatio));
          const height = Math.max(1, Math.round(pageHeight * cssScale * pixelRatio));
          const bitmapPtr = pdfium.FPDFBitmap_Create(width, height, 0);
          if (!bitmapPtr) throw new Error('PDFium预览内存不足');
          try {
            pdfium.FPDFBitmap_FillRect(bitmapPtr, 0, 0, width, height, 0xFFFFFFFF);
            pdfium.FPDF_RenderPageBitmap(bitmapPtr, pagePtr, 0, 0, width, height, 0, 16);
            const bufferPtr = pdfium.FPDFBitmap_GetBuffer(bitmapPtr);
            if (!bufferPtr) throw new Error('PDFium无法读取页面图像');
            const rgba = new Uint8ClampedArray(pdfium.pdfium.HEAPU8.buffer, pdfium.pdfium.HEAPU8.byteOffset + bufferPtr, width * height * 4).slice();
            canvas.width = width; canvas.height = height;
            canvas.style.width = `${Math.ceil(width / pixelRatio)}px`; canvas.style.height = `${Math.ceil(height / pixelRatio)}px`;
            const context = canvas.getContext('2d', { alpha: false });
            if (!context) throw new Error('浏览器无法创建PDF预览画布');
            context.putImageData(new ImageData(rgba, width, height), 0, 0);
            return { width: width / pixelRatio, height: height / pixelRatio };
          } finally {
            pdfium.FPDFBitmap_Destroy(bitmapPtr);
          }
        } finally {
          pdfium.FPDF_ClosePage(pagePtr);
        }
      },
    };
  }

  async function parsePdfDocument(pdfjs, bytes) {
    let lastError;
    for (let attempt = 0; attempt < 2; attempt += 1) {
      let loadingTask;
      try {
        loadingTask = pdfjs.getDocument({
          isEvalSupported: false,
          data: new Uint8Array(bytes.slice(0)),
          cMapUrl: new URL('vendor/pdfjs-cmaps/', location.href).href,
          cMapPacked: true,
          standardFontDataUrl: new URL('vendor/pdfjs-standard-fonts/', location.href).href,
          wasmUrl: new URL('vendor/pdfjs-wasm/', location.href).href,
          useSystemFonts: attempt === 0,
        });
        return { document: await loadingTask.promise, lastError: null };
      } catch (error) {
        lastError = error;
        try { await loadingTask?.destroy?.(); } catch (_) { /* 保留原解析错误 */ }
      }
    }
    return { document: null, lastError };
  }

  async function prepareWordPdfFonts(blob) {
    const zip = await JSZip.loadAsync(await blob.arrayBuffer());
    const pdfFonts = new Map([['宋体', 'Noto Serif SC'], ['SimSun', 'Noto Serif SC'], ['黑体', 'Noto Sans SC'], ['SimHei', 'Noto Sans SC']]);
    let changed = false;
    for (const file of Object.values(zip.files)) {
      if (file.dir || !/^word\/.*\.xml$/.test(file.name)) continue;
      const xml = await file.async('string');
      if (!/宋体|SimSun|黑体|SimHei|\bkern\b/.test(xml)) continue;
      const doc = parseXml(xml);
      let partChanged = false;
      // ONLYOFFICE mis-scales bold glyph advances when Word pair kerning is enabled.
      // Remove inherited and direct kerning only in the PDF copy; keep bold and explicit spacing.
      for (const kern of all(doc, 'kern')) { kern.remove(); partChanged = true; }
      const replaceFont = (node, namespace, attribute) => {
        const name = node.getAttributeNS(namespace, attribute);
        const mapped = pdfFonts.get(name);
        if (!mapped) return false;
        node.setAttributeNS(namespace, namespace ? `w:${attribute}` : attribute, mapped);
        partChanged = true;
        return true;
      };
      // Use the converter's actual font families so aliases share one shaping/font-loading identity.
      for (const fonts of all(doc, 'rFonts')) {
        for (const attribute of ['ascii', 'hAnsi', 'eastAsia', 'cs']) replaceFont(fonts, W, attribute);
      }
      for (const font of all(doc, 'font')) {
        if (replaceFont(font, W, 'name')) direct(font, 'altName').forEach(alias => alias.remove());
      }
      const drawing = 'http://schemas.openxmlformats.org/drawingml/2006/main';
      for (const tag of ['latin', 'ea', 'cs', 'font']) {
        for (const font of all(doc, tag, drawing)) replaceFont(font, null, 'typeface');
      }
      if (partChanged) { zip.file(file.name, new XMLSerializer().serializeToString(doc)); changed = true; }
    }
    return changed ? zip.generateAsync({ type: 'blob', mimeType: MIME.docx, compression: 'DEFLATE' }) : blob;
  }

  function converterError(message, code, retryable = false) {
    const error = new Error(message);
    error.code = code;
    error.retryable = retryable;
    return error;
  }

  function converterInputFileName(fileName) {
    if (/\.xlsx$/i.test(fileName)) return 'contract.xlsx';
    if (/\.docx$/i.test(fileName)) return 'contract.docx';
    const ext = C.text(fileName).match(/\.([A-Za-z0-9]+)$/)?.[1]?.toLowerCase() || 'docx';
    return `contract.${ext}`;
  }

  async function convertContractWithRetry(blob, fileName) {
    try {
      return await convertContractToPdf(blob, fileName);
    } catch (error) {
      if (!error?.retryable) throw error;
      status(`首次PDF转换异常（${error.message}），正在自动重建会话重试…`);
      await new Promise(resolve => setTimeout(resolve, 600));
      return await convertContractToPdf(blob, fileName, { settleDelayMs: 800 });
    }
  }

  async function convertContractToPdf(blob, fileName, { settleDelayMs = 0 } = {}) {
    // Keep the downloadable Word document unchanged; normalize only the PDF conversion copy.
    if (/\.docx$/i.test(fileName)) blob = await prepareWordPdfFonts(blob);
    if (typeof window.__CONTRACT_PDF_CONVERTER__ === 'function') {
      let lastError;
      for (let attempt = 0; attempt < 2; attempt += 1) {
        try {
          const result = await window.__CONTRACT_PDF_CONVERTER__(blob, fileName);
          return await normalizePdfFile(result, fileName.replace(/\.[^.]+$/, '.pdf'));
        } catch (error) { lastError = error; }
      }
      throw lastError || converterError('PDF转换测试接口没有返回有效文件', 'PDF_INVALID_RESULT', false);
    }
    try {
      status('正在加载PDF转换组件；首次使用需要下载组件，请稍候…');
      await ensureConverterFrame();
      const buffer = await blob.arrayBuffer();
      status('PDF转换组件已就绪，正在读取合同…');
      await requestConverter('document:open-buffer', { fileName: converterInputFileName(fileName), buffer, readonly: false }, 'document:opened', [buffer]);
      if (settleDelayMs > 0) await new Promise(resolve => setTimeout(resolve, settleDelayMs));
      status('合同已读取，正在排版并生成PDF；首次加载字体可能需要一些时间…');
      let lastError;
      for (let attempt = 0; attempt < 2; attempt += 1) {
        const result = await requestConverter('document:save', { targetExt: 'PDF' }, 'document:saved');
        try { return await normalizePdfFile(result.file, fileName.replace(/\.[^.]+$/, '.pdf')); }
        catch (error) {
          lastError = error;
          if (attempt === 0) await new Promise(resolve => setTimeout(resolve, 500));
        }
      }
      throw lastError || converterError('PDF转换组件没有返回有效文件', 'PDF_INVALID_RESULT', true);
    } finally {
      // The converter retains font/WASM state across documents; a fresh session avoids corrupt glyph metrics.
      resetConverter(new Error('PDF转换会话已结束'));
    }
  }

  async function normalizePdfFile(value, fileName) {
    let bytes;
    if (value && typeof value.arrayBuffer === 'function') bytes = new Uint8Array(await value.arrayBuffer());
    else if (value instanceof ArrayBuffer) bytes = new Uint8Array(value);
    else if (ArrayBuffer.isView(value)) bytes = new Uint8Array(value.buffer.slice(value.byteOffset, value.byteOffset + value.byteLength));
    else throw converterError('PDF转换组件没有返回文件', 'PDF_INVALID_RESULT', true);
    if (bytes.length < 100) throw converterError('PDF转换结果不完整，正在重试', 'PDF_INVALID_RESULT', true);
    const prefix = new TextDecoder('latin1').decode(bytes.slice(0, Math.min(bytes.length, 1024))), headerIndex = prefix.indexOf('%PDF-');
    if (headerIndex < 0) throw converterError('PDF转换结果格式无效，正在重试', 'PDF_INVALID_RESULT', true);
    if (headerIndex > 0) bytes = bytes.slice(headerIndex);
    return new File([bytes], fileName, { type: MIME.pdf, lastModified: Date.now() });
  }

  function ensureConverterFrame() {
    if (converterFrame?.dataset.ready === 'true') return Promise.resolve();
    if (converterReadyPromise) return converterReadyPromise;
    converterReadyPromise = new Promise((resolve, reject) => {
      const frame = document.createElement('iframe');
      converterFrame = frame;
      converterReadyId = `contract-ready-${Date.now()}-${Math.random().toString(16).slice(2)}`;
      // The editor may initialize after its load event and never emit document:ready.
      const probe = () => frame.contentWindow?.postMessage({ id: converterReadyId, type: 'document:get-state' }, ONLYOFFICE_ORIGIN);
      const interval = setInterval(probe, 1000);
      const timeout = setTimeout(() => resetConverter(converterError('PDF转换组件加载超时，请检查网络后重新点击生成；无需重新上传文件', 'CONVERTER_LOAD_TIMEOUT', true)), CONVERTER_LOAD_TIMEOUT);
      const finish = error => {
        clearTimeout(timeout); clearInterval(interval); frame.removeEventListener('load', probe);
        converterReadyResolve = null; converterReadyReject = null; converterReadyId = null;
        if (error) reject(error);
        else { frame.dataset.ready = 'true'; resolve(); }
      };
      converterReadyResolve = () => finish();
      converterReadyReject = error => finish(error);
      frame.className = 'onlyoffice-converter-frame';
      frame.title = '浏览器本地PDF转换组件'; frame.tabIndex = -1; frame.setAttribute('aria-hidden', 'true');
      frame.src = `${ONLYOFFICE_ORIGIN}/editor?embed=1&locale=zh-CN&embedOrigin=${encodeURIComponent(location.origin)}`;
      frame.addEventListener('load', probe);
      frame.addEventListener('error', () => {
        if (frame === converterFrame) resetConverter(converterError('PDF转换组件加载失败，请检查网络后重新点击生成；无需重新上传文件', 'CONVERTER_LOAD_FAILED', true));
      }, { once: true });
      document.body.append(frame);
    });
    return converterReadyPromise;
  }

  function resetConverter(error) {
    converterReadyReject?.(error);
    converterReadyPromise = null;
    converterFrame?.remove(); converterFrame = null;
    for (const request of converterRequests.values()) { clearTimeout(request.timeout); request.reject(error); }
    converterRequests.clear();
  }

  function requestConverter(type, payload, expectedType, transfer = []) {
    const id = `contract-${Date.now()}-${Math.random().toString(16).slice(2)}`;
    return new Promise((resolve, reject) => {
      const timeout = setTimeout(() => {
        converterRequests.delete(id);
        reject(converterError(`${type === 'document:open-buffer' ? '读取合同' : '生成PDF'}超时，请重新点击生成；无需重新上传文件`, type === 'document:open-buffer' ? 'CONVERTER_OPEN_TIMEOUT' : 'CONVERTER_SAVE_TIMEOUT', false));
      }, CONVERSION_TIMEOUT);
      converterRequests.set(id, { expectedType, resolve, reject, timeout });
      try { converterFrame.contentWindow.postMessage({ id, type, payload }, ONLYOFFICE_ORIGIN, transfer); }
      catch (error) { clearTimeout(timeout); converterRequests.delete(id); reject(error); }
    });
  }

  let converterReadyResolve = null;
  let converterReadyReject = null;
  let converterReadyId = null;
  function handleConverterMessage(event) {
    if (event.origin !== ONLYOFFICE_ORIGIN || !converterFrame || event.source !== converterFrame.contentWindow || typeof event.data?.type !== 'string' || !event.data.type.startsWith('document:')) return;
    if (event.data.type === 'document:ready' || (event.data.type === 'document:state' && converterReadyId && event.data.id === converterReadyId)) {
      converterReadyResolve?.();
      return;
    }
    const request = converterRequests.get(event.data.id);
    if (!request) return;
    if (event.data.type === 'document:error') {
      clearTimeout(request.timeout); converterRequests.delete(event.data.id);
      request.reject(converterError(`PDF转换失败：${event.data.payload?.message || '未知错误'}`, 'CONVERTER_ERROR', true));
    } else if (event.data.type === request.expectedType) {
      clearTimeout(request.timeout); converterRequests.delete(event.data.id); request.resolve(event.data.payload || {});
    }
  }

  // Use the prevailing size of the template's detail row, never a per-value fit.
  function commonDetailSize(sizes) {
    const counts = new Map();
    for (const size of sizes) counts.set(size, (counts.get(size) || 0) + 1);
    return [...counts].sort((a, b) => b[1] - a[1])[0]?.[0];
  }

  function wordContentProperties(paragraph) {
    const runs = direct(paragraph, 'r');
    const source = runs.find(run => wordText(run).trim()) || runs[0] || direct(paragraph, 'pPr')[0];
    return direct(source, 'rPr')[0];
  }

  function formatWordDetail(row, size) {
    for (const height of all(row, 'trHeight')) {
      if (height.getAttributeNS(W, 'hRule') === 'exact') height.setAttributeNS(W, 'w:hRule', 'atLeast');
    }
    for (const name of ['noWrap', 'tcFitText', 'fitText']) all(row, name).forEach(node => node.remove());
    for (const run of all(row, 'r')) {
      if (!wordText(run).trim()) continue;
      let props = direct(run, 'rPr')[0];
      if (!props && !size) continue;
      if (!props) { props = wordNode(row.ownerDocument, 'rPr'); run.prepend(props); }
      direct(props, 'w').forEach(node => node.remove());
      for (const name of ['sz', 'szCs']) {
        let node = direct(props, name)[0];
        if (!size) { node?.remove(); continue; }
        if (!node && name === 'szCs') continue;
        if (!node) { node = wordNode(row.ownerDocument, name); props.append(node); }
        node.setAttributeNS(W, 'w:val', size);
      }
    }
  }

  function contractNumberClearings() {
    const definition = BUSINESS_FIELDS.find(field => field.key === 'contractNumber');
    const clearings = new Map();
    for (const target of state.templateModel.targets) {
      const inline = inlineSingleTemplate(definition, target.value);
      if (!inline) continue;
      clearings.set(target.id, inline.prefix + inline.suffix);
      if (!inline.hasValue) {
        const next = nextWritableTemplateCell(locateRow(target.rowKey), target);
        if (next && !bestDefinition(next.value)?.score) clearings.set(next.id, '');
      }
    }
    return clearings;
  }

  function remarkPlan(records, rowMappings) {
    const entry = rowMappings.find(([, mapping]) => mapping.businessKey === 'remark' && mapping.field !== '@slash');
    if (!entry) return null;
    const [id, mapping] = entry;
    const runs = C.remarkRuns(records, mapping.field), markers = [];
    for (const { start, end } of runs) {
      markers[start] = 'restart';
      for (let i = start + 1; i <= end; i++) markers[i] = 'continue';
    }
    return { id, runs, markers };
  }

  function setWordRemarkMerge(cell, marker) {
    const doc = cell.ownerDocument;
    let props = direct(cell, 'tcPr')[0];
    if (!props && !marker) return;
    if (!props) { props = wordNode(doc, 'tcPr'); cell.prepend(props); }
    direct(props, 'vMerge').forEach(node => node.remove());
    if (!marker) return;
    const merge = wordNode(doc, 'vMerge');
    merge.setAttributeNS(W, 'w:val', marker);
    const next = [...props.children].find(node => !['cnfStyle', 'tcW', 'gridSpan', 'hMerge'].includes(node.localName));
    props.insertBefore(merge, next || null);
  }

  async function generateDocx() {
    const zip = await JSZip.loadAsync(state.templateBytes), xml = await zip.file('word/document.xml').async('string'), doc = parseXml(xml);
    for (const [id, value] of contractNumberClearings()) {
      const target = locateWordTarget(doc, id);
      if (target) putWordText(target, value);
    }
    for (const [targetId, mapping] of mappedEntries()) {
      if (mapping.mode === 'detail') continue;
      const target = locateWordTarget(doc, targetId); if (!target) throw new Error(`模板位置已变化：${targetId}`);
      const value = resolveMapping(mapping);
      putWordText(target, templateValue(mapping, value));
    }
    if (state.detailRow) {
      const match = state.detailRow.match(/^word:(\d+):(\d+)$/); if (!match) throw new Error('Word明细模板行无效');
      const table = direct(all(doc, 'body')[0], 'tbl')[Number(match[1])], tableRows = direct(table, 'tr'), row = tableRows[Number(match[2])];
      if (!row) throw new Error('找不到Word明细模板行');
      const reservedRows = tableRows.slice(Number(match[2]), Number(match[2]) + detailTemplateRowCount());
      const rowMappings = mappedEntries().filter(([id, mapping]) => mapping.mode === 'detail' && findTarget(id)?.rowKey === state.detailRow);
      const emptyTargets = emptyUnmappedDetailTargets();
      const records = detailRecords(), remark = remarkPlan(records, rowMappings);
      const size = commonDetailSize(direct(row, 'tc').map(cell =>
        direct(wordContentProperties(direct(cell, 'p')[0]), 'sz')[0]?.getAttributeNS(W, 'val')));
      for (const [recordIndex, record] of records.entries()) {
        const prototype = reservedRows[Math.min(recordIndex, reservedRows.length - 1)];
        const clone = prototype.cloneNode(true), cells = direct(clone, 'tc');
        for (const [targetId, mapping] of rowMappings) {
          const cellIndex = Number(targetId.match(/:c:(\d+)$/)?.[1]);
          if (cells[cellIndex]) {
            const marker = remark?.id === targetId ? remark.markers[recordIndex] : undefined;
            if (remark?.id === targetId) setWordRemarkMerge(cells[cellIndex], marker);
            putWordText(cells[cellIndex], marker === 'continue' ? '' : detailValue(mapping, record, recordIndex));
          }
        }
        for (const target of emptyTargets) {
          const cell = cells[target.cellIndex], merge = cell && all(cell, 'vMerge')[0];
          if (cell && (!merge || merge.getAttributeNS(W, 'val') === 'restart')) putWordText(cell, '/');
        }
        formatWordDetail(clone, size);
        row.parentNode.insertBefore(clone, row);
      }
      reservedRows.forEach(item => item.remove());
    }
    // Keep the template layout and terms; only mapped values and detail rows change.
    zip.file('word/document.xml', new XMLSerializer().serializeToString(doc));
    return zip.generateAsync({ type: 'blob', mimeType: MIME.docx, compression: 'DEFLATE' });
  }

  function isSeparateContractHeading(text) {
    return /^(?:通用条款|(?:附件[一1])?供应方廉洁诚信承诺书)$/.test(normalizeBusinessLabel(text));
  }

  function excelColumnDigitWidth(styles) {
    const font = all(styles, 'font', S)[0];
    const size = Number(direct(font, 'sz', S)[0]?.getAttribute('val') || 11);
    const name = direct(font, 'name', S)[0]?.getAttribute('val') || 'Arial';
    const canvas = document.createElement('canvas').getContext('2d');
    canvas.font = `${size * 4 / 3}px "${name}", "Songti SC", "Times New Roman", serif`;
    return Math.max(7, ...[...'0123456789'].map(digit => canvas.measureText(digit).width));
  }

  async function fitExcelRowHeights(zip, context) {
    const doc = context.sheetDoc;
    const styles = zip.file('xl/styles.xml') ? parseXml(await zip.file('xl/styles.xml').async('string')) : null;
    const shared = zip.file('xl/sharedStrings.xml') ? parseXml(await zip.file('xl/sharedStrings.xml').async('string')) : null;
    const strings = all(shared, 'si', S).map(node => all(node, 't', S).map(item => item.textContent).join(''));
    const xfs = direct(all(styles, 'cellXfs', S)[0], 'xf', S), fonts = direct(all(styles, 'fonts', S)[0], 'font', S);
    const columns = all(doc, 'col', S), merges = all(doc, 'mergeCell', S).map(node => XLSX.utils.decode_range(node.getAttribute('ref')));
    const digitWidth = excelColumnDigitWidth(styles);
    const defaultHeight = Number(all(doc, 'sheetFormatPr', S)[0]?.getAttribute('defaultRowHeight') || 15);
    context.minimumRowHeights ||= new Map(direct(sheetData(doc), 'row', S).map(row => [row, Number(row.getAttribute('ht') || defaultHeight)]));
    // Reflow from the template minima, not heights inflated by the previous narrow columns.
    for (const [row, height] of context.minimumRowHeights) row.setAttribute('ht', String(height));
    const canvas = document.createElement('canvas').getContext('2d'), clonedStyles = new Map(), overflow = [], compactRows = new Set([...(context.compactTextRows || [])].map(rowNumberOf)), requiredHeights = new Map();
    const columnWidth = column => {
      const item = columns.find(node => column + 1 >= Number(node.getAttribute('min')) && column + 1 <= Number(node.getAttribute('max')));
      return Number(item?.getAttribute('width') || 8.43) * digitWidth + 5;
    };
    for (const row of direct(sheetData(doc), 'row', S)) {
      if (row.getAttribute('hidden') === '1') continue;
      for (const cell of direct(row, 'c', S)) {
        const type = cell.getAttribute('t'), raw = direct(cell, 'v', S)[0]?.textContent || '';
        const value = type === 's' ? strings[Number(raw)] : type === 'inlineStr' ? all(cell, 't', S).map(node => node.textContent).join('') : raw;
        if (!value) continue;
        const point = XLSX.utils.decode_cell(cellAddressOf(cell));
        const merge = merges.find(range => range.s.r === point.r && range.s.c === point.c);
        const styleIndex = Number(cell.getAttribute('s') || 0), xf = xfs[styleIndex] || xfs[0];
        const font = fonts[Number(xf?.getAttribute('fontId') || 0)], size = Number(direct(font, 'sz', S)[0]?.getAttribute('val') || 11);
        const alignment = direct(xf, 'alignment', S)[0], singleLine = alignment?.getAttribute('shrinkToFit') === '1';
        const name = direct(font, 'name', S)[0]?.getAttribute('val') || 'Arial';
        canvas.font = `${direct(font, 'b', S).length ? 'bold ' : ''}${size * 4 / 3}px "${name}"`;
        let width = 0;
        for (let c = point.c; c <= (merge?.e.c ?? point.c); c += 1) width += columnWidth(c);
        width = Math.max(4, width - 10 - Number(alignment?.getAttribute('indent') || 0) * size * 4);
        const detail = context.detailRows?.has(row);
        if (detail && (!type || type === 'n') && !merge && Number.isFinite(Number(value))) {
          // Numeric cells cannot wrap. Allow room for the displayed decimals as well.
          const address = replaceAddressRow(cellAddressOf(cell), Number(state.detailRow.split(':')[1]));
          const format = state.templateBook.Sheets[state.templateSheet][address]?.z;
          const shown = XLSX.utils.format_cell({ t: 'n', v: Number(value), z: format });
          const pixels = Math.max(canvas.measureText(shown).width, shown.length * size * 0.7);
          const minWidth = Math.ceil((pixels / 7 + 1.25) * 10) / 10;
          context.detailWidths[point.c] = Math.max(context.detailWidths[point.c] || 0, minWidth);
        }
        const lines = detail && ['s', 'str', 'inlineStr'].includes(type)
          ? contractTableLines(canvas, value, width * 0.75, size)
          : value.split(/\r?\n/).reduce((sum, text) => sum + (singleLine ? 1 : Math.max(1, Math.ceil(canvas.measureText(text).width * 1.15 / width))), 0);
        const needed = Math.ceil(lines * size * 1.5 + 6);
        const endRow = (merge?.e.r ?? point.r) + 1;
        let existing = 0;
        for (let r = point.r + 1; r <= endRow; r += 1) existing += Number(ensureSheetRow(doc, r).getAttribute('ht') || 15);
        const canContinue = !direct(cell, 'f', S).length && ['s', 'str', 'inlineStr'].includes(type);
        let fittedHeight = needed, mergedStyle = null;
        if (needed > 390 && merge) {
          // A template merge is an indivisible layout region: retain its text and range.
          const capacity = Math.min(760, (endRow - point.r) * 390);
          let fittedSize = size;
          const measure = () => {
            canvas.font = `${direct(font, 'b', S).length ? 'bold ' : ''}${fittedSize * 4 / 3}px "${name}"`;
            return Math.ceil(value.split(/\r?\n/).reduce((sum, text) => sum + Math.max(1, Math.ceil(canvas.measureText(text).width * 1.2 / width)), 0) * fittedSize * 1.5 + 6);
          };
          while (!detail && fittedSize > 6 && measure() > capacity) fittedSize = Math.max(6, fittedSize - 0.5);
          fittedHeight = measure();
          if (fittedHeight > capacity) throw new Error(`合并区域 ${XLSX.utils.encode_range(merge)} 内容超过可读排版容量，已保留原合并结构；请减少内容或扩大该合并区域`);
          if (fittedSize < size && styles && xf && font) {
            const fontList = all(styles, 'fonts', S)[0], newFont = font.cloneNode(true);
            direct(newFont, 'sz', S)[0].setAttribute('val', String(fittedSize));
            const fontId = direct(fontList, 'font', S).length; fontList.append(newFont); fontList.setAttribute('count', String(fontId + 1));
            const newXf = xf.cloneNode(true); newXf.setAttribute('fontId', String(fontId)); newXf.setAttribute('applyFont', '1');
            let align = direct(newXf, 'alignment', S)[0];
            if (!align) { align = styles.createElementNS(S, 'alignment'); newXf.append(align); }
            align.setAttribute('wrapText', '1'); align.setAttribute('vertical', 'top'); align.removeAttribute('shrinkToFit'); newXf.setAttribute('applyAlignment', '1');
            const list = all(styles, 'cellXfs', S)[0]; mergedStyle = direct(list, 'xf', S).length;
            list.append(newXf); list.setAttribute('count', String(mergedStyle + 1));
          }
          for (let r = point.r + 1; r <= endRow; r++) compactRows.add(r);
        }
        if (needed > 390 && canContinue && !merge) {
          // Continuation rows keep the original font and all characters. They can
          // paginate normally, unlike one oversized vertically merged cell.
          const maxLines = Math.max(1, Math.floor((220 - 6) / (size * 1.5)));
          const lineCount = text => {
            const parts = text.replace(/\r?\n$/, '').split(/\r?\n/);
            return parts.reduce((sum, part) => sum + Math.max(1, Math.ceil(canvas.measureText(part).width * 1.2 / width)), 0);
          };
          const chunks = []; let chunk = '';
          const flush = () => { if (chunk) chunks.push(chunk); chunk = ''; };
          for (const paragraph of value.match(/[^\n]*\n|[^\n]+$/g) || [value]) {
            if (lineCount(paragraph) <= maxLines) {
              if (chunk && lineCount(chunk + paragraph) > maxLines) flush();
              chunk += paragraph;
            } else {
              flush();
              for (const character of paragraph) {
                if (chunk && lineCount(chunk + character) > maxLines) flush();
                chunk += character;
              }
              flush();
            }
          }
          flush();
          const heights = chunks.map(text => Math.min(390, Math.ceil(lineCount(text) * size * 1.5 + 6)));
          if (chunks.length > 1) {
            overflow.push({ cell, chunks, heights });
            for (let r = point.r + 1; r <= endRow; r++) compactRows.add(r);
          }
          fittedHeight = heights[0] || needed;
        }
        for (let r = point.r + 1; r <= endRow; r++) requiredHeights.set(r, Math.max(requiredHeights.get(r) || 0, fittedHeight / (endRow - point.r)));
        // Spread merged-cell height across its rows instead of overflowing the last row.
        let remaining = Math.max(0, fittedHeight - existing);
        for (let r = point.r + 1; r <= endRow; r += 1) {
          const target = ensureSheetRow(doc, r), current = Math.min(409.5, Number(target.getAttribute('ht') || 15));
          const addition = Math.min(409.5 - current, remaining / (endRow - r + 1));
          target.setAttribute('ht', String(current + addition)); target.setAttribute('customHeight', '1'); remaining -= addition;
        }
        if (xf && !singleLine && ['s', 'str', 'inlineStr'].includes(type)) {
          if (!clonedStyles.has(styleIndex)) {
            const clone = xf.cloneNode(true); let align = direct(clone, 'alignment', S)[0];
            if (!align) { align = styles.createElementNS(S, 'alignment'); clone.append(align); }
            align.setAttribute('wrapText', '1'); clone.setAttribute('applyAlignment', '1');
            const list = all(styles, 'cellXfs', S)[0]; clonedStyles.set(styleIndex, direct(list, 'xf', S).length); list.append(clone); list.setAttribute('count', String(direct(list, 'xf', S).length));
          }
          cell.setAttribute('s', String(clonedStyles.get(styleIndex)));
        }
        if (mergedStyle !== null) cell.setAttribute('s', String(mergedStyle));
      }
    }
    context.compactTextRows ||= new Set();
    for (const r of compactRows) {
      const row = ensureSheetRow(doc, r); context.compactTextRows.add(row);
      row.setAttribute('ht', String(Math.min(409.5, Math.max(18, Math.ceil(requiredHeights.get(r) || 18)))));
      row.setAttribute('customHeight', '1');
    }
    if (styles) zip.file('xl/styles.xml', new XMLSerializer().serializeToString(styles));
    for (const item of overflow.sort((a, b) => rowNumberFromAddress(cellAddressOf(b.cell)) - rowNumberFromAddress(cellAddressOf(a.cell)))) {
      await addExcelTextContinuation(zip, context, item);
    }
  }

  async function addExcelTextContinuation(zip, context, { cell, chunks, heights }) {
    const doc = context.sheetDoc, point = XLSX.utils.decode_cell(cellAddressOf(cell));
    let mergeList = all(doc, 'mergeCells', S)[0];
    const mergeNode = all(mergeList, 'mergeCell', S).find(n => {
      const range = XLSX.utils.decode_range(n.getAttribute('ref')); return range.s.r === point.r && range.s.c === point.c;
    });
    const originalMerge = mergeNode?.getAttribute('ref');
    const merge = originalMerge ? XLSX.utils.decode_range(originalMerge) : null;
    const afterRow = (merge?.e.r ?? point.r) + 1, delta = chunks.length - 1;
    validateExpandableFormulas(doc, afterRow);
    const relationships = await loadSheetRelationships(zip, context.sheetPath);
    if (relationships.some(item => /\/pivotTable$/i.test(item.type))) throw new Error('超长文字所在工作表含数据透视表，无法安全自动扩展；请使用普通合同工作表');
    adjustFormulasForInsertedRows(doc, state.templateSheet, afterRow, delta, null);
    await adjustOtherSheetFormulas(zip, context, state.templateSheet, afterRow, delta);
    for (const row of direct(sheetData(doc), 'row', S)) {
      if (rowNumberOf(row) <= afterRow) continue;
      row.setAttribute('r', String(rowNumberOf(row) + delta));
      for (const item of direct(row, 'c', S)) item.setAttribute('r', shiftCellAddress(cellAddressOf(item), delta));
    }
    shiftSheetRanges(doc, afterRow, delta);
    // This cell is split into independent chunks, not one growing vertical merge.
    if (mergeNode) mergeNode.setAttribute('ref', originalMerge);
    await shiftRelatedExcelParts(zip, relationships, afterRow, delta);
    shiftWorkbookNames(context.workbookDoc, state.templateSheet, afterRow, delta);
    writeCellValue(cell, chunks[0]);
    for (let i = 1; i < chunks.length; i++) {
      const number = afterRow + i, row = ensureSheetRow(doc, number);
      context.compactTextRows.add(row);
      row.setAttribute('ht', String(heights[i])); row.setAttribute('customHeight', '1');
      const target = ensureRowCell(row, XLSX.utils.encode_cell({ r: number - 1, c: point.c }));
      if (cell.hasAttribute('s')) target.setAttribute('s', cell.getAttribute('s'));
      target.setAttribute('t', 'inlineStr'); writeCellValue(target, chunks[i]);
      if (merge && merge.e.c > point.c) {
        for (let column = point.c + 1; column <= merge.e.c; column++) {
          const sourceAddress = XLSX.utils.encode_cell({ r: point.r, c: column });
          const sourceCell = direct(cell.parentElement, 'c', S).find(n => cellAddressOf(n) === sourceAddress);
          const continuationCell = ensureRowCell(row, XLSX.utils.encode_cell({ r: number - 1, c: column }));
          if (sourceCell?.hasAttribute('s')) continuationCell.setAttribute('s', sourceCell.getAttribute('s'));
        }
        if (!mergeList) { mergeList = doc.createElementNS(S, 'mergeCells'); doc.documentElement.insertBefore(mergeList, sheetData(doc).nextSibling); }
        const node = doc.createElementNS(S, 'mergeCell');
        node.setAttribute('ref', XLSX.utils.encode_range({ s: { r: number - 1, c: point.c }, e: { r: number - 1, c: merge.e.c } }));
        mergeList.append(node);
      }
    }
    if (mergeList) mergeList.setAttribute('count', String(direct(mergeList, 'mergeCell', S).length));
    const dimension = all(doc, 'dimension', S)[0];
    if (dimension) {
      const range = XLSX.utils.decode_range(dimension.getAttribute('ref'));
      range.e.r = Math.max(range.e.r, afterRow + delta - 1); dimension.setAttribute('ref', XLSX.utils.encode_range(range));
    }
  }

  async function formatExcelContractCells(zip, cells, { detail = false } = {}) {
    if (!cells.length || !zip.file('xl/styles.xml')) return;
    const doc = parseXml(await zip.file('xl/styles.xml').async('string'));
    const xfs = all(doc, 'cellXfs', S)[0];
    if (!xfs) return;
    const originals = direct(xfs, 'xf', S), styles = new Map();
    const fonts = all(doc, 'fonts', S)[0], resized = new Map();
    const fontOf = xf => fonts?.children[Number(xf?.getAttribute('fontId') || 0)];
    const sizeOf = font => direct(font, 'sz', S)[0]?.getAttribute('val') || '11';
    const size = detail && commonDetailSize(cells.filter(cell => cell.childElementCount)
      .map(cell => sizeOf(fontOf(originals[Number(cell.getAttribute('s'))]))));
    for (const cell of cells) {
      const index = Number(cell.getAttribute('s') || 0);
      if (!styles.has(index)) {
        const xf = (originals[index] || originals[0]).cloneNode(true);
        let alignment = direct(xf, 'alignment', S)[0];
        if (!alignment) { alignment = doc.createElementNS(S, 'alignment'); xf.append(alignment); }
        alignment.setAttribute('wrapText', detail ? '1' : '0');
        alignment.setAttribute('shrinkToFit', detail ? '0' : '1');
        if (detail) {
          alignment.setAttribute('vertical', 'center');
          const font = fontOf(xf);
          if (font && sizeOf(font) !== size) {
            // Clone only the differing fonts; the header and terms may share their originals.
            if (!resized.has(font)) {
              const copy = font.cloneNode(true);
              const sz = direct(copy, 'sz', S)[0] || doc.createElementNS(S, 'sz');
              sz.setAttribute('val', size);
              if (!sz.parentNode) copy.append(sz);
              resized.set(font, fonts.children.length);
              fonts.append(copy); fonts.setAttribute('count', String(fonts.children.length));
            }
            xf.setAttribute('fontId', String(resized.get(font))); xf.setAttribute('applyFont', '1');
          }
        }
        xf.setAttribute('applyAlignment', '1');
        styles.set(index, direct(xfs, 'xf', S).length); xfs.append(xf);
      }
      cell.setAttribute('s', String(styles.get(index)));
    }
    xfs.setAttribute('count', String(direct(xfs, 'xf', S).length));
    zip.file('xl/styles.xml', new XMLSerializer().serializeToString(doc));
  }

  const FIVE_PAGE_TITLES = ['采购合同', '通用条款', '通用条款', '通用条款', '供应方廉洁诚信承诺书'];

  // 通过表格结构和公式识别已排版的单页、五页模板，避免依赖文件名或公式缓存值。
  function contractFormulaLayout(sheet, bindings) {
    if (!sheet || bindings.quantity?.targetId !== 'x:G8' || bindings.taxUnitPrice?.targetId !== 'x:H8' ||
        bindings.taxAmount?.targetId !== 'x:I8' || normalizeBusinessLabel(sheet.A4?.v) !== '采购方甲方') return null;
    const single = bindings.taxTotalLower?.targetId === 'x:C13';
    if (!single && bindings.taxTotalLower?.targetId !== 'x:D10') return null;
    const totalAddress = single ? 'C13' : 'D10', last = single ? 11 : 9;
    const formula = address => compactText(sheet[address]?.f).toUpperCase();
    for (let r = 8; r <= last; r++) {
      if (formula('I' + r) !== `IF(COUNT(G${r}:H${r})=2,G${r}*H${r},"")`) return null;
    }
    if (formula(totalAddress) !== `IF(OR(COUNT(I8:I${last})=0,COUNTA(G8:H${last})<>2*COUNT(I8:I${last})),"",SUM(I8:I${last}))`) return null;
    const merges = new Set((sheet['!merges'] || []).map(range => XLSX.utils.encode_range(range)));
    if (single) {
      if (compactText(sheet.C1?.v) !== '采购合同' || normalizeBusinessLabel(sheet.A19?.v) !== '乙方收款信息' ||
          compactText(sheet.A22?.v) !== '合同条款' || !['A12:H12', 'C13:E13', 'A19:B21', 'C22:J22', 'A23:E23', 'F23:J23'].every(ref => merges.has(ref))) return null;
      return { totalAddress, reservedCount: 4 };
    }
    if (normalizeBusinessLabel(sheet.A16?.v) !== '乙方收款信息' || !merges.has('A16:B18')) return null;
    const headings = (sheet['!merges'] || []).filter(({ s, e }) => s.c === 2 && e.c === 7 && e.r === s.r + 1)
      .map(({ s }) => s.r + 1).sort((a, b) => a - b);
    const valid = headings.length === FIVE_PAGE_TITLES.length && headings.every((r, i) =>
      compactText(sheet['C' + r]?.v) === FIVE_PAGE_TITLES[i] && compactText(sheet['I' + r]?.v) === `${i + 1}/5` &&
      merges.has(`I${r}:J${r + 1}`));
    return valid ? { totalAddress, reservedCount: 2, pages: headings } : null;
  }

  function deliveryDateForTemplate(address, value) {
    const format = state.templateBook.Sheets[state.templateSheet][address]?.z;
    const parts = C.dateOnly(value).match(/^(\d{4})[年./-](\d{1,2})[月./-](\d{1,2})日?$/);
    if (!parts || !format || !XLSX.SSF.is_date(format)) return value;
    const [, y, m, d] = parts.map(Number);
    const utc = Date.UTC(y, m - 1, d);
    if (y < 1904 || new Date(utc).getUTCDate() !== d || m < 1 || m > 12) return value;
    const epoch = state.templateBook.Workbook?.WBProps?.date1904 ? Date.UTC(1904, 0, 1) : Date.UTC(1899, 11, 30);
    return (utc - epoch) / 86400000;
  }

  async function generateXlsx() {
    const zip = await JSZip.loadAsync(state.templateBytes);
    const context = await locateXlsxSheet(zip, state.templateSheet);
    const layout = state.templateModel.formulaLayout;
    const pages = layout?.pages;
    for (const [id, value] of contractNumberClearings()) writeSheetCell(context.sheetDoc, id.slice(2), value);
    const identifiers = [];
    for (const [targetId, mapping] of mappedEntries()) {
      if (mapping.mode === 'detail') continue;
      if (layout && mapping.businessKey === 'taxTotalLower') continue;
      const address = targetId.slice(2);
      let value = templateValue(mapping, resolveMapping(mapping));
      if (layout && mapping.businessKey === 'deliveryTime') value = deliveryDateForTemplate(address, value);
      writeSheetCell(context.sheetDoc, address, value, { forceNumber: NUMERIC_BUSINESS_FIELDS.has(mapping.businessKey) && !mapping.preserveLabel });
      if (mapping.businessKey === 'contractNumber') identifiers.push(all(context.sheetDoc, 'c', S).find(cell => cellAddressOf(cell) === targetId.slice(2)));
    }
    if (!layout) await formatExcelContractCells(zip, identifiers.filter(Boolean));
    if (state.detailRow) {
      const rowNumber = Number(state.detailRow.split(':')[1]);
      const rowMappings = mappedEntries().filter(([id, mapping]) => mapping.mode === 'detail' && findTarget(id)?.rowKey === state.detailRow);
      await expandExcelDetailRowXml(zip, context, rowNumber, detailRecords(), rowMappings);
    }
    if (!layout) {
      await normalizeExcelContractTerms(zip, context);
      await fitExcelRowHeights(zip, context);
      await fitExcelContractMainPage(zip, context);
    }
    await forceWorkbookRecalculation(zip, context);
    const save = () => {
      zip.file(context.sheetPath, new XMLSerializer().serializeToString(context.sheetDoc));
      return zip.generateAsync({ type: 'blob', mimeType: MIME.xlsx, compression: 'DEFLATE' });
    };
    const blob = await save();
    if (!pages) return { blob };

    // PDF 转换器不能稳定识别“纵向 5 页”，仅在转换副本中指定各章节的分页位置。
    const doc = context.sheetDoc;
    const boundaries = pages.slice(1).map(r => r + context.detailDelta - 1);
    const heights = pages.map(() => 0);
    for (const row of direct(sheetData(doc), 'row', S)) {
      if (row.getAttribute('hidden') === '1') continue;
      const page = boundaries.filter(end => end < rowNumberOf(row)).length;
      heights[page] += Number(row.getAttribute('ht') || 15);
    }
    configureExcelContractPrint(doc);
    const setup = direct(doc.documentElement, 'pageSetup', S)[0];
    const margins = direct(doc.documentElement, 'pageMargins', S)[0];
    const usable = 841.89 - 72 * (Number(margins?.getAttribute('top') || 0.4) + Number(margins?.getAttribute('bottom') || 0.4)) - 12;
    setContractPageBreaks(doc, setup, boundaries);
    setup.setAttribute('scale', String(Math.max(10, Math.floor(100 * usable / Math.max(...heights)))));
    return { blob, pdfSource: await save() };
  }

  function compactText(value) { return C.text(value).replace(/\s+/g, ''); }

  function findLegacyTermsTarget() {
    if (state.templateModel?.type !== 'xlsx') return null;
    for (const row of state.templateModel?.rows || []) {
      const label = row.cells.find(cell => compactText(cell.value) === '合同条款');
      if (!label) continue;
      const content = row.cells.find(cell => cell.cellIndex > label.cellIndex && compactText(cell.value) === LEGACY_INCOMPLETE_TERMS);
      if (content) return content;
    }
    return null;
  }

  function shiftedTemplateAddress(address) {
    const point = XLSX.utils.decode_cell(address), detailRow = Number(state.detailRow?.split(':')[1] || 0), delta = detailRecords().length - detailTemplateRowCount();
    if (detailRow && delta !== 0 && point.r + 1 > detailRow) point.r += delta;
    return XLSX.utils.encode_cell(point);
  }

  function excelContractTermsLayout(address) {
    const sheet = state.templateBook?.Sheets[state.templateSheet], point = XLSX.utils.decode_cell(address);
    const merge = (sheet?.['!merges'] || []).find(range => point.r >= range.s.r && point.r <= range.e.r && point.c >= range.s.c && point.c <= range.e.c);
    const startColumn = merge?.s.c ?? point.c, endColumn = merge?.e.c ?? point.c;
    let width = 0;
    for (let column = startColumn; column <= endColumn; column += 1) width += Number(sheet?.['!cols']?.[column]?.wch || 8.43);
    const usableWidth = Math.max(18, width - 2), weightedLength = line => [...line].reduce((total, character) => total + (/[^\u0000-\u00ff]/.test(character) ? 2 : 1), 0);
    const lines = CONTRACT_TERMS.reduce((total, clause) => total + Math.max(1, Math.ceil(weightedLength(clause) / usableWidth)), 0);
    let fontSize = 10, height = Math.ceil(lines * fontSize * 1.38 + 8);
    if (height > 409.5) { fontSize = Math.max(8, Number((fontSize * 409.5 / height).toFixed(1))); height = Math.ceil(lines * fontSize * 1.38 + 8); }
    // The row fitter creates readable continuation rows if the text still exceeds Excel's row limit.
    return { fontSize, height: Math.min(409.5, Math.max(15, height)) };
  }

  async function normalizeExcelContractTerms(zip, context) {
    const target = findLegacyTermsTarget();
    if (!target) return false;
    const address = shiftedTemplateAddress(target.address), point = XLSX.utils.decode_cell(address), row = ensureSheetRow(context.sheetDoc, point.r + 1), cell = ensureRowCell(row, address);
    const layout = excelContractTermsLayout(target.address);
    writeCellValue(cell, CONTRACT_TERMS_TEXT);
    row.setAttribute('ht', String(layout.height)); row.setAttribute('customHeight', '1');
    context.compactTextRows ||= new Set(); context.compactTextRows.add(row);
    await ensureExcelContractTermsStyle(zip, cell, layout.fontSize);
    return true;
  }

  async function contractStyles(zip, context) {
    const rels = context.workbookRelsDoc, relations = all(rels, 'Relationship', P);
    const styleRel = relations.find(rel => rel.getAttribute('Type') === R + '/styles');
    const path = styleRel ? resolveZipPath('xl', styleRel.getAttribute('Target')) : 'xl/styles.xml';
    if (zip.file(path)) return { path, doc: parseXml(await zip.file(path).async('string')) };
    // 极简模板可省略样式部件。沿用 SheetJS 的基础样式，并补全包内引用。
    const book = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(book, XLSX.utils.aoa_to_sheet([['']]), 'Sheet1');
    const base = await JSZip.loadAsync(XLSX.write(book, { type: 'array', bookType: 'xlsx' }));
    if (!styleRel) {
      const rel = rels.createElementNS(P, 'Relationship');
      let id = 1;
      while (relations.some(item => item.getAttribute('Id') === 'rId' + id)) id++;
      rel.setAttribute('Id', 'rId' + id); rel.setAttribute('Type', R + '/styles'); rel.setAttribute('Target', 'styles.xml');
      rels.documentElement.append(rel);
      zip.file(context.workbookRelsPath, new XMLSerializer().serializeToString(rels));
    }
    const types = parseXml(await zip.file('[Content_Types].xml').async('string'));
    if (![...types.documentElement.children].some(item => item.getAttribute('PartName') === '/' + path)) {
      const part = types.createElementNS(types.documentElement.namespaceURI, 'Override');
      part.setAttribute('PartName', '/' + path);
      part.setAttribute('ContentType', 'application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml');
      types.documentElement.append(part);
      zip.file('[Content_Types].xml', new XMLSerializer().serializeToString(types));
    }
    return { path, doc: parseXml(await base.file('xl/styles.xml').async('string')) };
  }

  // 只追加样式，避免修改共用这些样式的参考工作表。
  function appendContractBorder(styles) {
    const borders = all(styles, 'borders', S)[0];
    if (!borders) throw new Error('合同模板缺少 Excel 样式，无法设置单元格边框');
    const border = styles.createElementNS(S, 'border'), borderId = direct(borders, 'border', S).length;
    for (const side of ['left', 'right', 'top', 'bottom']) {
      const edge = styles.createElementNS(S, side), color = styles.createElementNS(S, 'color');
      edge.setAttribute('style', 'thin'); color.setAttribute('rgb', 'FF404040');
      edge.append(color); border.append(edge);
    }
    borders.append(border); borders.setAttribute('count', String(borderId + 1));
    return borderId;
  }

  function borderExcelContract(doc, styles, usedCells, merges, lastColumn) {
    const formats = all(styles, 'cellXfs', S)[0], originals = direct(formats, 'xf', S);
    if (!originals.length) throw new Error('合同模板缺少 Excel 样式，无法设置单元格边框');
    const borderId = appendContractBorder(styles);
    const spans = new Map(), columns = all(doc, 'col', S);
    function include(r, c) {
      const span = spans.get(r);
      if (!span) spans.set(r, { start: c, end: c });
      else { span.start = Math.min(span.start, c); span.end = Math.max(span.end, c); }
    }
    for (const cell of usedCells) {
      const { r, c } = XLSX.utils.decode_cell(cellAddressOf(cell));
      include(r, c);
    }
    for (const range of merges) for (let r = range.s.r; r <= range.e.r; r++) {
      include(r, range.s.c); include(r, range.e.c);
    }
    // 明细按表头宽度补齐空格，条款与签章只处理各自的内容范围。
    const first = Number(state.detailRow?.split(':')[1]) - 1;
    const header = spans.get(first - 1);
    if (header) {
      const end = first + detailRecords().length;
      for (let r = first; r < end; r++) { include(r, header.start); include(r, header.end); }
      if (spans.has(end)) { include(end, header.start); include(end, header.end); }
    }
    const rows = new Map(direct(sheetData(doc), 'row', S).map(row => [rowNumberOf(row) - 1, row]));
    const cache = new Map();
    for (const [r, span] of spans) {
      const row = rows.get(r) || ensureSheetRow(doc, r + 1);
      const cells = new Map(direct(row, 'c', S).map(cell => [XLSX.utils.decode_cell(cellAddressOf(cell)).c, cell]));
      for (const c of cells.keys()) if (c <= lastColumn) include(r, c);
      for (let c = span.start; c <= span.end; c++) {
        const cell = cells.get(c) || ensureRowCell(row, XLSX.utils.encode_cell({ r, c }));
        const index = Number(cell.getAttribute('s') ?? row.getAttribute('s') ??
          columns.find(col => +col.getAttribute('min') <= c + 1 && +col.getAttribute('max') >= c + 1)?.getAttribute('style') ?? 0);
        if (!cache.has(index)) {
          const xf = (originals[index] || originals[0]).cloneNode(true);
          xf.setAttribute('borderId', String(borderId)); xf.setAttribute('applyBorder', '1');
          cache.set(index, originals.length + cache.size); formats.append(xf);
        }
        cell.setAttribute('s', String(cache.get(index)));
      }
    }
    formats.setAttribute('count', String(originals.length + cache.size));
  }

  // 五页长版模板。明细扩展后重新定位页眉，避免套用到普通合同或覆盖自定义内容。
  function wordContractPages(doc, boundaries, usedCells, cellText) {
    if (boundaries.length !== 4) return null;
    const starts = [1, ...boundaries.map(id => id + 1)];
    const values = new Map(usedCells.map(cell => [cellAddressOf(cell), cellText(cell)]));
    const merges = new Map(all(doc, 'mergeCell', S).map(node => [node.getAttribute('ref'), node]));
    const pages = starts.map((r, i) => ({
      r, title: values.get('C' + r), heading: merges.get(`C${r}:H${r + 1}`), counter: merges.get(`I${r}:J${r + 1}`),
      valid: compactText(values.get('I' + r)) === `${i + 1}/5` && compactText(values.get('C' + r)) === FIVE_PAGE_TITLES[i],
    }));
    const appendix = starts[4] + 2;
    if (!pages.every(p => p.valid && p.heading && p.counter) ||
        !merges.has(`A${appendix}:J${appendix}`) || !/^附件[一1]供应方廉洁诚信承诺书$/.test(normalizeBusinessLabel(values.get('A' + appendix))) ||
        normalizeBusinessLabel(values.get('A4')) !== '采购方甲方' || normalizeBusinessLabel(values.get('A' + (starts[1] - 2))) !== '乙方收款信息') return null;
    for (const cell of usedCells) {
      const { r, c } = XLSX.utils.decode_cell(cellAddressOf(cell));
      const row = r + 1;
      if (starts.includes(row - 1)) return null; // 标题下方一行必须为空
      if (starts.includes(row) && (![2, 8].includes(c) || direct(cell, 'f', S).length)) return null;
      if (row === appendix && direct(cell, 'f', S).length) return null;
    }
    if ([...merges.values()].some(node => {
      const { s, e } = XLSX.utils.decode_range(node.getAttribute('ref'));
      return starts.some(r => s.r <= r && e.r >= r - 1) && !pages.some(p => p.heading === node || p.counter === node);
    })) return null;
    return pages;
  }

  function resizeContractLogos(drawing, pages) {
    const ns = drawing.documentElement.namespaceURI;
    for (const anchor of all(drawing, 'oneCellAnchor', ns)) {
      const start = direct(anchor, 'from', ns)[0], size = direct(anchor, 'ext', ns)[0];
      if (!size || !direct(anchor, 'pic', ns).length || direct(start, 'col', ns)[0]?.textContent !== '0' ||
          !pages.some(p => p.r === Number(direct(start, 'row', ns)[0]?.textContent) + 1)) continue;
      const ratio = Number(size.getAttribute('cy')) / Number(size.getAttribute('cx'));
      if (ratio > 0 && ratio < 0.4) {
        const width = Math.min(151, 53 / ratio) * 12700; // 磅转 EMU，保留原图比例
        size.setAttribute('cx', String(Math.round(width))); size.setAttribute('cy', String(Math.round(width * ratio)));
      }
    }
  }

  // 转 PDF 时英文型号可能整段换行，不能只用总字宽除以列宽。
  function contractTableLines(canvas, value, width, size) {
    const limit = Math.max(1, width * 0.96); // 预留边框和不同字体的字宽差
    const measure = token => Math.max(canvas.measureText(token).width * 0.75,
      size * (/^[ -~]+$/.test(token) ? token.length * 0.58 : 1));
    let lines = 0;
    for (const line of value.split(/\r\n?|\n/)) {
      lines++;
      let used = 0;
      const place = length => {
        if (used && used + length > limit) { lines++; used = 0; }
        used += length;
      };
      for (const token of line.match(/[A-Za-z0-9]+(?:[._][A-Za-z0-9]+)*|./gu) || []) {
        const length = measure(token);
        if (length <= limit) place(length);
        else for (const ch of token) place(measure(ch));
      }
    }
    return lines;
  }

  function formatWordContract(doc, styles, pages, cellText, columnList, margins, setup, context) {
    const firstTerms = pages[1].r, appendix = pages[4].r;
    const mergeList = pages[0].heading.parentNode;
    for (const [i, { r, title, heading, counter }] of pages.entries()) {
      // 首行留给标志，续页省去重复标题。附件说明在大标题上方。
      writeSheetCell(doc, 'C' + r, ''); writeSheetCell(doc, 'I' + r, '');
      counter.remove();
      if (i === 2 || i === 3) { heading.remove(); continue; }
      heading.setAttribute('ref', `A${r + 1}:J${r + 1}`);
      if (r === appendix) {
        const label = all(doc, 'c', S).find(cell => cellAddressOf(cell) === 'A' + (r + 2));
        writeSheetCell(doc, 'A' + (r + 1), cellText(label));
        writeCellValue(label, title);
      } else writeSheetCell(doc, 'A' + (r + 1), title);
    }
    mergeList.setAttribute('count', String(mergeList.children.length));
    const baseWidths = [4.2, 12.6, 16, 10.8, 5, 6, 8, 10.6, 14, 9.4];
    const widths = baseWidths.map((width, i) => Math.max(width, context.detailWidths?.[i] || 0));
    const oldColumns = direct(columnList, 'col', S);
    const cols = widths.map((width, i) => {
      const col = oldColumns.find(n => +n.getAttribute('min') <= i + 1 && +n.getAttribute('max') >= i + 1)?.cloneNode(true) || doc.createElementNS(S, 'col');
      col.setAttribute('min', String(i + 1)); col.setAttribute('max', String(i + 1));
      col.setAttribute('width', String(width)); col.setAttribute('customWidth', '1'); return col;
    });
    const trailing = oldColumns.filter(n => +n.getAttribute('max') > widths.length);
    for (const col of trailing) col.setAttribute('min', String(Math.max(widths.length + 1, +col.getAttribute('min'))));
    columnList.replaceChildren(...cols, ...trailing);
    const totalWidth = list => list.reduce((sum, width) => sum + width, 0);
    setup.setAttribute('orientation', 'portrait');
    setup.setAttribute('scale', String(Math.floor(98 * (totalWidth(baseWidths) / totalWidth(widths)))));
    for (const [key, value] of Object.entries({ left: 0.4, right: 0.4, top: 0.5, bottom: 0.69, footer: 0.58 })) margins.setAttribute(key, String(value));
    for (const view of all(doc, 'sheetView', S)) view.setAttribute('showGridLines', '0');
    for (const options of all(doc, 'printOptions', S)) { options.setAttribute('gridLines', '0'); options.setAttribute('horizontalCentered', '1'); }
    let footer = all(doc, 'headerFooter', S)[0];
    if (!footer) { footer = doc.createElementNS(S, 'headerFooter'); setup.after(footer); }
    if (!direct(footer, 'oddFooter', S).length) {
      const number = doc.createElementNS(S, 'oddFooter'); number.textContent = '&C&9&P'; footer.append(number);
    }

    const fonts = all(styles, 'fonts', S)[0], formats = all(styles, 'cellXfs', S)[0];
    const border = appendContractBorder(styles), fontIds = new Map(), styleIds = new Map();
    function styleCell(cell, { grid, size, bold, horizontal, vertical, indent }) {
      const source = formats.children[Number(cell.getAttribute('s'))] || formats.children[0];
      const original = direct(source, 'alignment', S)[0];
      const shrink = !context.detailRows?.has(cell.parentNode) &&
        ((grid && (cell.getAttribute('t') || 'n') === 'n') || original?.getAttribute('shrinkToFit') === '1');
      const font = fonts.children[Number(source.getAttribute('fontId'))] || fonts.children[0];
      const color = direct(font, 'color', S)[0];
      const fontKey = [size, bold, color?.outerHTML].join();
      if (!fontIds.has(fontKey)) {
        const next = styles.createElementNS(S, 'font');
        if (bold) next.append(styles.createElementNS(S, 'b'));
        if (color) next.append(color.cloneNode(true));
        for (const [key, value] of Object.entries({ sz: size, name: '宋体' })) {
          const prop = styles.createElementNS(S, key); prop.setAttribute('val', String(value)); next.append(prop);
        }
        fontIds.set(fontKey, fonts.children.length); fonts.append(next);
      }
      const key = [cell.getAttribute('s'), grid, fontKey, horizontal, vertical, indent, shrink].join('|');
      if (!styleIds.has(key)) {
        const xf = source.cloneNode(true);
        xf.setAttribute('fontId', String(fontIds.get(fontKey))); xf.setAttribute('applyFont', '1');
        xf.setAttribute('borderId', String(grid ? border : 0)); xf.setAttribute('applyBorder', '1');
        const align = styles.createElementNS(S, 'alignment');
        align.setAttribute('horizontal', horizontal); align.setAttribute('vertical', vertical);
        if (indent) align.setAttribute('indent', String(indent));
        align.setAttribute(shrink ? 'shrinkToFit' : 'wrapText', '1');
        direct(xf, 'alignment', S)[0]?.remove(); xf.prepend(align); xf.setAttribute('applyAlignment', '1');
        styleIds.set(key, formats.children.length); formats.append(xf);
      }
      cell.setAttribute('s', String(styleIds.get(key)));
      return shrink;
    }

    const ranges = new Map(all(doc, 'mergeCell', S).map(node => {
      const range = XLSX.utils.decode_range(node.getAttribute('ref')); return [XLSX.utils.encode_cell(range.s), range.e];
    }));
    const canvas = document.createElement('canvas').getContext('2d'), mergedMinimum = new Map();
    canvas.font = '12px "宋体", "Songti SC", "Noto Serif SC", serif'; // 首页表格为 9 磅
    for (const row of direct(sheetData(doc), 'row', S)) {
      const r = rowNumberOf(row), grid = r >= 4 && r <= firstTerms - 2;
      const logo = pages.some(p => p.r === r), title = r === 2 || r === firstTerms + 1 || r === appendix + 2;
      const label = r === appendix + 1;
      const rowValue = direct(row, 'c', S).map(cellText).join('').trim();
      const chapter = /^[一二三四五六七八九十]+、/.test(rowValue);
      const signature = /^(?:[甲乙]方（盖章）|签署日期)/.test(rowValue);
      const size = title ? (r === 2 ? 12 : 14) : 9;
      let height = logo ? 55 : title ? 22 : !rowValue ? 2 : signature ? 35 : 16;
      if (grid) for (let c = 0; c < widths.length; c++) ensureRowCell(row, XLSX.utils.encode_cell({ r: r - 1, c }));
      for (const cell of direct(row, 'c', S)) {
        const address = cellAddressOf(cell), { c } = XLSX.utils.decode_cell(address);
        if (c >= widths.length) continue;
        const value = cellText(cell), end = ranges.get(address);
        const left = grid ? c === 2 && r >= firstTerms - 4 : r >= firstTerms && !title && !(r > appendix && c >= 6);
        const horizontal = r === 3 ? (c < 7 ? 'right' : 'left') : left ? 'left' : 'center';
        const paragraph = r > firstTerms && !title && !signature && !label && !chapter;
        const indent = r > appendix + 2 && left && /^（\d+）/.test(value) ? 2 : 0;
        const shrink = styleCell(cell, { grid, size, bold: title || chapter, horizontal, vertical: paragraph ? 'distributed' : 'center', indent });
        if (!value || logo || title || shrink) continue;
        // Calibri 11 的列宽单位约为 7 像素。正文按中英文宽度估行，跨行备注分摊到明细行。
        const width = widths.slice(c, (end?.c ?? c) + 1).reduce((a, b) => a + b, 0) * 5.25 - 5 - indent * size * 1.5;
        const lines = grid ? contractTableLines(canvas, value, width, size) : value.split(/\r?\n/).reduce((sum, line) => {
          const units = line.replace(/[ -~]/g, '').length + line.length + (line.match(/[A-Z]/g)?.length || 0) * 0.5;
          return sum + Math.max(1, Math.ceil(units * size / 2 / Math.max(1, width)));
        }, 0);
        const span = (end?.r ?? r - 1) - r + 2;
        const required = Math.ceil((lines * (r > appendix ? 19 : 15.5) + (grid ? 4 : 0)) / span);
        height = Math.max(height, required);
        for (let next = r + 1; next < r + span; next++) {
          mergedMinimum.set(next, Math.max(mergedMinimum.get(next) || 0, required));
        }
      }
      height = Math.max(height, mergedMinimum.get(r) || 0);
      if (height > 409) throw new Error(`合同第${r}行内容过长，请分行后生成，以免打印时截断。`);
      row.setAttribute('ht', String(height)); row.setAttribute('customHeight', '1');
    }
    fonts.setAttribute('count', String(fonts.children.length)); formats.setAttribute('count', String(formats.children.length));
  }

  async function fitExcelContractMainPage(zip, context) {
    const doc = context.sheetDoc, worksheet = doc.documentElement;
    const shared = zip.file('xl/sharedStrings.xml') ? parseXml(await zip.file('xl/sharedStrings.xml').async('string')) : null;
    const strings = all(shared, 'si', S).map(n => all(n, 't', S).map(t => t.textContent).join(''));
    const { path: stylePath, doc: styleDoc } = await contractStyles(zip, context);
    const digitWidth = excelColumnDigitWidth(styleDoc);
    const rows = direct(sheetData(doc), 'row', S), boundaries = [];
    const cellText = cell => cell.getAttribute('t') === 's' ? strings[Number(direct(cell, 'v', S)[0]?.textContent)] || '' : cell.getAttribute('t') === 'inlineStr' ? all(cell, 't', S).map(n => n.textContent).join('') : direct(cell, 'v', S)[0]?.textContent || '';
    let appendixStarted = false;
    for (const row of rows) for (const cell of direct(row, 'c', S)) {
      const value = cellText(cell);
      if (!isSeparateContractHeading(value)) continue;
      const appendix = normalizeBusinessLabel(value) !== '通用条款';
      if (!appendix || !appendixStarted) boundaries.push(Number(row.getAttribute('r')) - 1);
      if (appendix) appendixStarted = true;
    }
    const firstBoundary = Math.min(...boundaries.filter(n => n > 0), Infinity);
    let height = rows.filter(row => Number(row.getAttribute('r')) <= firstBoundary && row.getAttribute('hidden') !== '1')
      .reduce((sum, row) => sum + Number(row.getAttribute('ht') || 15), 0);
    configureExcelContractPrint(doc);
    const setup = direct(worksheet, 'pageSetup', S)[0];
    const landscape = setup.getAttribute('orientation') === 'landscape';
    let margins = direct(worksheet, 'pageMargins', S)[0];
    if (!margins) { margins = doc.createElementNS(S, 'pageMargins'); worksheet.insertBefore(margins, setup); }
    for (const side of ['left', 'right', 'top', 'bottom']) margins.setAttribute(side, String(Math.min(0.4, Number(margins.getAttribute(side) || 0.4))));
    for (const side of ['header', 'footer']) if (!margins.hasAttribute(side)) margins.setAttribute(side, '0.2');
    const usableHeight = (landscape ? 595.28 : 841.89) - (Number(margins.getAttribute('top')) + Number(margins.getAttribute('bottom'))) * 72 - 12;
    const usableWidth = (landscape ? 841.89 : 595.28) - (Number(margins.getAttribute('left')) + Number(margins.getAttribute('right'))) * 72 - 12;
    // Match the main form's aspect ratio to the printable page before print scaling.
    // Widen columns rather than enlarging a tall, narrow form uniformly off the page.
    const usedCells = rows.flatMap(row => direct(row, 'c', S)).filter(cell => direct(cell, 'f', S).length || cellText(cell).trim());
    const usedAddresses = new Set(usedCells.map(cellAddressOf));
    const contentMerges = all(doc, 'mergeCell', S).map(n => XLSX.utils.decode_range(n.getAttribute('ref'))).filter(range => usedAddresses.has(XLSX.utils.encode_cell(range.s)));
    let lastUsedColumn = Math.max(0, ...usedCells.map(cell => XLSX.utils.decode_cell(cellAddressOf(cell)).c), ...contentMerges.map(range => range.e.c));
    let lastUsedRow = Math.max(0, ...usedCells.map(cell => XLSX.utils.decode_cell(cellAddressOf(cell)).r), ...contentMerges.map(range => range.e.r));
    const pages = lastUsedColumn === 9 && wordContractPages(doc, boundaries, usedCells, cellText);
    for (const relation of await loadSheetRelationships(zip, context.sheetPath)) {
      if (!/\/drawing$/i.test(relation.type) || !zip.file(relation.path)) continue;
      const drawing = parseXml(await zip.file(relation.path).async('string'));
      if (pages) {
        resizeContractLogos(drawing, pages);
        zip.file(relation.path, new XMLSerializer().serializeToString(drawing));
      }
      for (const marker of [...drawing.getElementsByTagNameNS('*', 'col')]) lastUsedColumn = Math.max(lastUsedColumn, Number(marker.textContent) || 0);
      for (const marker of [...drawing.getElementsByTagNameNS('*', 'row')]) lastUsedRow = Math.max(lastUsedRow, Number(marker.textContent) || 0);
    }
    // Styled-but-empty columns must not create a blank strip beside the contract.
    let names = all(context.workbookDoc, 'definedNames', S)[0];
    if (!names) { names = context.workbookDoc.createElementNS(S, 'definedNames'); const calc = all(context.workbookDoc, 'calcPr', S)[0]; context.workbookDoc.documentElement.insertBefore(names, calc || null); }
    let printArea = direct(names, 'definedName', S).find(n => n.getAttribute('name') === '_xlnm.Print_Area' && Number(n.getAttribute('localSheetId')) === context.sheetIndex);
    if (!printArea) { printArea = context.workbookDoc.createElementNS(S, 'definedName'); printArea.setAttribute('name', '_xlnm.Print_Area'); printArea.setAttribute('localSheetId', String(context.sheetIndex)); names.append(printArea); }
    printArea.textContent = `'${state.templateSheet.replace(/'/g, "''")}'!$A$1:$${XLSX.utils.encode_col(lastUsedColumn)}$${lastUsedRow + 1}`;
    let columnList = direct(worksheet, 'cols', S)[0];
    if (!columnList) { columnList = doc.createElementNS(S, 'cols'); worksheet.insertBefore(columnList, sheetData(doc)); }
    const oldColumns = direct(columnList, 'col', S);
    if (pages) {
      formatWordContract(doc, styleDoc, pages, cellText, columnList, margins, setup, context);
    } else {
      borderExcelContract(doc, styleDoc, usedCells, contentMerges, lastUsedColumn);
    }
    zip.file(stylePath, new XMLSerializer().serializeToString(styleDoc));
    const widths = Array.from({ length: lastUsedColumn + 1 }, (_, i) => Number(oldColumns.find(n => i + 1 >= Number(n.getAttribute('min')) && i + 1 <= Number(n.getAttribute('max')))?.getAttribute('width') || 8.43));
    let widened = false;
    if (!pages) context.detailWidths?.forEach((min, i) => {
      if (min > widths[i]) { widths[i] = min; widened = true; }
    });
    const formWidth = widths.reduce((sum, width) => sum + (width * digitWidth + 5) * 0.75, 0);
    // Tall forms also need the page width; cap widening at the readable print scale.
    const expand = Math.max(1, Math.min(2.5, usableWidth / (0.65 * formWidth), height * usableWidth / Math.max(1, usableHeight * formWidth)));
    if (!pages && (widened || expand > 1.02)) {
      const newColumns = widths.map((width, i) => {
        const original = oldColumns.find(n => i + 1 >= Number(n.getAttribute('min')) && i + 1 <= Number(n.getAttribute('max')));
        const column = original?.cloneNode(true) || doc.createElementNS(S, 'col');
        column.setAttribute('min', String(i + 1)); column.setAttribute('max', String(i + 1));
        column.setAttribute('width', String(Math.min(255, ((width * digitWidth + 5) * expand - 5) / digitWidth)));
        column.setAttribute('customWidth', '1'); return column;
      });
      // Keep formatting for columns beyond the printed form.
      const trailing = oldColumns.filter(n => Number(n.getAttribute('max')) > lastUsedColumn + 1).map(n => {
        const clone = n.cloneNode(true); clone.setAttribute('min', String(Math.max(lastUsedColumn + 2, Number(clone.getAttribute('min'))))); return clone;
      });
      columnList.replaceChildren(...newColumns, ...trailing);
      await fitExcelRowHeights(zip, context);
      height = rows.filter(row => Number(row.getAttribute('r')) <= firstBoundary && row.getAttribute('hidden') !== '1').reduce((sum, row) => sum + Number(row.getAttribute('ht') || 15), 0);
    }
    if (!boundaries.length) {
      // Fit a modest main form to one page; very large orders retain readable pagination.
      if (height <= usableHeight / 0.65) { setup.setAttribute('fitToHeight', '1'); return; }
      // Large forms use explicit scale so the signature block can stay together.

    }
    const { breaks, ids } = setContractPageBreaks(doc, setup, boundaries);
    if (pages) return;
    const lastColumn = lastUsedColumn;
    const columns = all(doc, 'col', S);
    let width = 0;
    for (let c = 1; c <= lastColumn + 1; c++) {
      const column = columns.find(n => c >= Number(n.getAttribute('min')) && c <= Number(n.getAttribute('max')));
      width += (Number(column?.getAttribute('width') || 8.43) * digitWidth + 5) * 0.75;
    }
    const printScale = Math.max(10, Math.floor(Math.min(1, usableWidth / width * 0.96, Math.max(0.65, usableHeight / Math.max(1, height))) * 100));
    setup.setAttribute('scale', String(printScale));
    const rowText = row => direct(row, 'c', S).map(cellText).join('');
    const signature = rows.find(row => Number(row.getAttribute('r')) <= firstBoundary && /[甲乙]方盖章/.test(normalizeBusinessLabel(rowText(row))));
    if (signature) {
      const start = Number(signature.getAttribute('r'));
      const end = Math.min(firstBoundary, Math.max(...rows.map(row => Number(row.getAttribute('r')))));
      const previousBreak = Math.max(0, ...[...ids].filter(id => id < start));
      const rowHeights = new Map(rows.map(row => [Number(row.getAttribute('r')), row.getAttribute('hidden') === '1' ? 0 : Number(row.getAttribute('ht') || 15)]));
      let before = 0, signatureHeight = 0;
      for (let r = previousBreak + 1; r <= end; r++) {
        const h = (rowHeights.get(r) ?? 15) * printScale / 100;
        if (r < start) before += h; else signatureHeight += h;
      }
      if (signatureHeight < usableHeight && before % usableHeight + signatureHeight > usableHeight - 12 && !ids.has(start - 1)) {
        const node = doc.createElementNS(S, 'brk');
        for (const [key, value] of Object.entries({ id: start - 1, min: 0, max: 16383, man: 1 })) node.setAttribute(key, String(value));
        breaks.append(node); ids.add(start - 1);
        const nodes = direct(breaks, 'brk', S).sort((a, b) => Number(a.getAttribute('id')) - Number(b.getAttribute('id')));
        breaks.replaceChildren(...nodes); breaks.setAttribute('count', String(ids.size)); breaks.setAttribute('manualBreakCount', String(ids.size));
      }
    }
  }

  function setContractPageBreaks(doc, setup, boundaries) {
    const worksheet = doc.documentElement;
    let breaks = direct(worksheet, 'rowBreaks', S)[0];
    if (!breaks) { breaks = doc.createElementNS(S, 'rowBreaks'); worksheet.insertBefore(breaks, [...worksheet.children].find(n => ['colBreaks', 'customProperties', 'cellWatches', 'ignoredErrors', 'smartTags', 'drawing', 'legacyDrawing', 'picture', 'oleObjects', 'controls', 'webPublishItems', 'tableParts', 'extLst'].includes(n.localName)) || null); }
    const ids = new Set([...direct(breaks, 'brk', S).map(n => Number(n.getAttribute('id'))), ...boundaries.filter(n => n > 0)]);
    breaks.replaceChildren();
    for (const id of [...ids].sort((a, b) => a - b)) {
      const node = doc.createElementNS(S, 'brk');
      for (const [key, value] of Object.entries({ id, min: 0, max: 16383, man: 1 })) node.setAttribute(key, String(value));
      breaks.append(node);
    }
    breaks.setAttribute('count', String(ids.size)); breaks.setAttribute('manualBreakCount', String(ids.size));
    // Excel ignores manual section breaks in fit-to-page mode; use explicit print scale.
    direct(direct(worksheet, 'sheetPr', S)[0], 'pageSetUpPr', S)[0].setAttribute('fitToPage', '0');
    setup.removeAttribute('fitToWidth'); setup.removeAttribute('fitToHeight');
    return { breaks, ids };
  }

  function configureExcelContractPrint(doc) {
    const worksheet = doc.documentElement;
    let sheetProperties = direct(worksheet, 'sheetPr', S)[0];
    if (!sheetProperties) { sheetProperties = doc.createElementNS(S, 'sheetPr'); worksheet.insertBefore(sheetProperties, worksheet.firstChild); }
    let pageSetupProperties = direct(sheetProperties, 'pageSetUpPr', S)[0];
    if (!pageSetupProperties) { pageSetupProperties = doc.createElementNS(S, 'pageSetUpPr'); sheetProperties.append(pageSetupProperties); }
    pageSetupProperties.setAttribute('fitToPage', '1'); pageSetupProperties.setAttribute('autoPageBreaks', '0');
    let pageSetup = direct(worksheet, 'pageSetup', S)[0];
    if (!pageSetup) {
      pageSetup = doc.createElementNS(S, 'pageSetup');
      const margins = direct(worksheet, 'pageMargins', S)[0];
      worksheet.insertBefore(pageSetup, margins?.nextSibling || [...worksheet.children].find(n => ['headerFooter', 'rowBreaks', 'colBreaks', 'customProperties', 'cellWatches', 'ignoredErrors', 'smartTags', 'drawing', 'legacyDrawing', 'picture', 'oleObjects', 'controls', 'webPublishItems', 'tableParts', 'extLst'].includes(n.localName)) || null);
    }
    pageSetup.setAttribute('paperSize', '9'); pageSetup.setAttribute('fitToWidth', '1'); pageSetup.setAttribute('fitToHeight', '0'); pageSetup.removeAttribute('scale');
  }

  async function ensureExcelContractTermsStyle(zip, cell, fontSize) {
    const stylesFile = zip.file('xl/styles.xml');
    if (!stylesFile) return;
    const doc = parseXml(await stylesFile.async('string')), fonts = all(doc, 'fonts', S)[0], cellXfs = all(doc, 'cellXfs', S)[0];
    if (!fonts || !cellXfs) return;
    const xfs = direct(cellXfs, 'xf', S), sourceXf = xfs[Number(cell.getAttribute('s') || 0)] || xfs[0];
    if (!sourceXf) return;
    const fontId = Number(sourceXf.getAttribute('fontId') || 0), sourceFont = direct(fonts, 'font', S)[fontId] || direct(fonts, 'font', S)[0];
    const font = sourceFont?.cloneNode(true) || doc.createElementNS(S, 'font');
    let size = direct(font, 'sz', S)[0];
    if (!size) { size = doc.createElementNS(S, 'sz'); font.append(size); }
    const sourceSize = Number(size.getAttribute('val') || fontSize); size.setAttribute('val', String(Math.min(sourceSize || fontSize, fontSize)));
    fonts.append(font); fonts.setAttribute('count', String(direct(fonts, 'font', S).length));
    const xf = sourceXf.cloneNode(true); xf.setAttribute('fontId', String(direct(fonts, 'font', S).length - 1)); xf.setAttribute('applyFont', '1'); xf.setAttribute('applyAlignment', '1');
    let alignment = direct(xf, 'alignment', S)[0];
    if (!alignment) { alignment = doc.createElementNS(S, 'alignment'); xf.append(alignment); }
    alignment.setAttribute('wrapText', '1'); alignment.setAttribute('vertical', 'top'); alignment.removeAttribute('shrinkToFit');
    cellXfs.append(xf); cellXfs.setAttribute('count', String(direct(cellXfs, 'xf', S).length)); cell.setAttribute('s', String(direct(cellXfs, 'xf', S).length - 1));
    zip.file('xl/styles.xml', new XMLSerializer().serializeToString(doc));
  }

  async function locateXlsxSheet(zip, sheetName) {
    const workbookPath = 'xl/workbook.xml', workbookRelsPath = 'xl/_rels/workbook.xml.rels';
    const workbookDoc = parseXml(await zip.file(workbookPath).async('string'));
    const workbookRelsDoc = parseXml(await zip.file(workbookRelsPath).async('string'));
    const sheet = all(workbookDoc, 'sheet', S).find(item => item.getAttribute('name') === sheetName);
    if (!sheet) throw new Error('找不到选中的合同工作表');
    const relationId = sheet.getAttributeNS(R, 'id') || sheet.getAttribute('r:id');
    const relation = all(workbookRelsDoc, 'Relationship', P).find(item => item.getAttribute('Id') === relationId);
    if (!relation) throw new Error('合同工作表关系损坏');
    const sheetPath = resolveZipPath('xl', relation.getAttribute('Target'));
    const sheetFile = zip.file(sheetPath); if (!sheetFile) throw new Error('合同工作表文件缺失');
    const sheetDoc = parseXml(await sheetFile.async('string'));
    return { zip, workbookPath, workbookRelsPath, workbookDoc, workbookRelsDoc, sheetPath, sheetDoc, sheetIndex: all(workbookDoc, 'sheet', S).indexOf(sheet) };
  }

  function resolveZipPath(base, target) {
    if (!target) return '';
    const parts = (target.startsWith('/') ? target.slice(1) : `${base}/${target}`).split('/'), output = [];
    for (const part of parts) {
      if (!part || part === '.') continue;
      if (part === '..') output.pop(); else output.push(part);
    }
    return output.join('/');
  }

  function sheetData(doc) {
    const data = all(doc, 'sheetData', S)[0];
    if (!data) throw new Error('Excel工作表缺少单元格数据');
    return data;
  }

  function rowNumberOf(row) { return Number(row.getAttribute('r') || 0); }
  function cellAddressOf(cell) { return cell.getAttribute('r') || ''; }

  function ensureSheetRow(doc, rowNumber) {
    const data = sheetData(doc), rows = direct(data, 'row', S);
    let row = rows.find(item => rowNumberOf(item) === rowNumber);
    if (row) return row;
    row = doc.createElementNS(S, 'row'); row.setAttribute('r', String(rowNumber));
    const next = rows.find(item => rowNumberOf(item) > rowNumber); data.insertBefore(row, next || null);
    return row;
  }

  function ensureRowCell(row, address) {
    let cell = direct(row, 'c', S).find(item => cellAddressOf(item) === address);
    if (cell) return cell;
    const point = XLSX.utils.decode_cell(address), doc = row.ownerDocument;
    cell = doc.createElementNS(S, 'c'); cell.setAttribute('r', address);
    const next = direct(row, 'c', S).find(item => XLSX.utils.decode_cell(cellAddressOf(item)).c > point.c);
    row.insertBefore(cell, next || null); return cell;
  }

  function writeSheetCell(doc, address, value, options) {
    const point = XLSX.utils.decode_cell(address), row = ensureSheetRow(doc, point.r + 1), cell = ensureRowCell(row, address);
    writeCellValue(cell, value, options);
  }

  function writeCellValue(cell, value, options = {}) {
    const doc = cell.ownerDocument, originalType = cell.getAttribute('t');
    direct(cell, 'f', S).forEach(item => item.remove()); direct(cell, 'v', S).forEach(item => item.remove()); direct(cell, 'is', S).forEach(item => item.remove());
    const number = C.parseNumber(value), preferText = ['s', 'str', 'inlineStr'].includes(originalType);
    if (!options.forceText && number !== null && (options.forceNumber || !preferText)) {
      cell.removeAttribute('t'); const node = doc.createElementNS(S, 'v'); node.textContent = String(number); cell.append(node); return;
    }
    cell.setAttribute('t', 'inlineStr');
    const inline = doc.createElementNS(S, 'is'), textNode = doc.createElementNS(S, 't');
    textNode.setAttribute('xml:space', 'preserve'); textNode.textContent = C.text(value); inline.append(textNode); cell.append(inline);
  }

  function mergeExcelRemarks(doc, rowNumber, remark) {
    const column = remark.id.slice(2).replace(/\d+$/, '');
    let list = all(doc, 'mergeCells', S)[0];
    if (!list) {
      list = doc.createElementNS(S, 'mergeCells');
      const before = [...doc.documentElement.children].find(node => /^(phoneticPr|conditionalFormatting|dataValidations|hyperlinks|printOptions|pageMargins|pageSetup|headerFooter|rowBreaks|colBreaks|drawing|legacyDrawing|tableParts|extLst)$/.test(node.localName));
      doc.documentElement.insertBefore(list, before || null);
    }
    for (const { start, end } of remark.runs) {
      const cell = doc.createElementNS(S, 'mergeCell');
      cell.setAttribute('ref', `${column}${rowNumber + start}:${column}${rowNumber + end}`);
      list.append(cell);
    }
    list.setAttribute('count', String(direct(list, 'mergeCell', S).length));
  }

  // 保留原公式，给不主动重算的预览器也提供本次订单的数值。
  function cacheContractAmount(cell, amount) {
    clearFormulaCache(cell);
    cell.removeAttribute('t');
    const value = cell.ownerDocument.createElementNS(S, 'v');
    value.textContent = String(amount);
    cell.append(value);
  }

  async function fitReservedContractDetails(zip, context, reservedRows, remark) {
    // 五页模板需维持续页位置；单页模板仅增高确实需要换行的明细。
    const height = reservedRows.reduce((sum, row) => sum + Number(row.getAttribute('ht')), 0);
    const rows = [...context.detailRows], sheet = state.templateBook.Sheets[state.templateSheet], columns = sheet['!cols'];
    const canvas = document.createElement('canvas').getContext('2d'), overflow = new Set();
    const { CellXf, Fonts } = state.templateBook.Styles;
    const requiredHeight = (cell, value, span = 1) => {
      const font = Fonts[CellXf[Number(cell.getAttribute('s'))]?.fontId || 0];
      const size = font?.sz || 11, column = XLSX.utils.decode_cell(cellAddressOf(cell)).c;
      let width = -4;
      for (let c = column; c < column + span; c++) width += (columns?.[c]?.wpx || 64) * 0.75;
      canvas.font = `${size * 4 / 3}px "${font?.name || '宋体'}"`;
      return contractTableLines(canvas, value, width, size) * size * 1.4 + 3;
    };
    const needs = rows.map(row => direct(row, 'c', S).map(cell => {
      const value = all(cell, 't', S).map(t => t.textContent).join('');
      return { cell, height: requiredHeight(cell, value) };
    }));
    // 纵向合并的备注由整组明细共同容纳，避免首行单独撑高或缩小字号。
    for (const { start, end } of remark?.runs || []) {
      const address = shiftCellAddress(remark.id.slice(2), start);
      const first = needs[start].find(entry => cellAddressOf(entry.cell) === address);
      first.height /= end - start + 1;
      for (let i = start + 1; i <= end; i++) needs[i].push(first);
    }
    const minima = needs.map(cells => Math.max(...cells.map(c => c.height)));
    if (!state.templateModel.formulaLayout.pages) {
      const grow = (row, needed, label) => {
        const points = Math.ceil(needed);
        if (points <= Number(row.getAttribute('ht') || 15)) return;
        if (points > 409.5) throw new Error(`${label}超出 Excel 单行高度限制，请调整模板列宽后重新生成。`);
        row.setAttribute('ht', String(points));
        row.setAttribute('customHeight', '1');
      };
      rows.forEach((row, i) => grow(row, minima[i], `第${i + 1}条合同明细`));
      // 条款在 C:J 合并区，原文及样式不动，防止打印时首尾被裁切。
      const terms = ensureSheetRow(context.sheetDoc, 22 + context.detailDelta);
      const cell = ensureRowCell(terms, 'C' + rowNumberOf(terms));
      grow(terms, requiredHeight(cell, C.text(sheet.C22?.v), 8), '合同条款');
      return;
    }
    const total = minima.reduce((sum, n) => sum + n, 0);
    rows.forEach((row, i) => {
      const share = total <= height ? minima[i] + (height - total) / rows.length : height / rows.length;
      const points = Math.max(16.5, Math.floor(share * 4) / 4);
      row.setAttribute('ht', String(points));
      for (const entry of needs[i]) if (entry.height > points) overflow.add(entry.cell);
    });
    await formatExcelContractCells(zip, [...overflow]);
  }

  async function expandExcelDetailRowXml(zip, context, rowNumber, records, rowMappings) {
    const data = sheetData(context.sheetDoc), rows = direct(data, 'row', S), prototype = rows.find(row => rowNumberOf(row) === rowNumber);
    if (!prototype) throw new Error('找不到Excel明细模板行');
    // 公式可能带有上次保存的数值，不能用缓存值判断第二行是否为预留行。
    const layout = state.templateModel.formulaLayout;
    const reservedCount = layout?.reservedCount ?? detailTemplateRowCount();
    const reservedRows = rows.filter(row => rowNumberOf(row) >= rowNumber && rowNumberOf(row) < rowNumber + reservedCount);
    const originals = layout ? reservedRows.map(row => row.cloneNode(true)) : [];
    const totals = layout ? contractTotals(state.fieldSelections, records) : null;
    const remark = remarkPlan(records, rowMappings);
    if (remark) {
      const column = XLSX.utils.decode_cell(remark.id.slice(2)).c;
      const list = all(context.sheetDoc, 'mergeCells', S)[0];
      for (const node of direct(list, 'mergeCell', S)) {
        const { s, e } = XLSX.utils.decode_range(node.getAttribute('ref'));
        if (s.c > column || e.c < column || e.r < rowNumber - 1 || s.r >= rowNumber - 1 + reservedCount) continue;
        if (s.c !== e.c || s.r < rowNumber - 1 || e.r >= rowNumber - 1 + reservedCount) {
          throw new Error('模板的备注列与其他区域合并，请先拆分该合并区域。');
        }
        node.remove();
      }
      if (list) {
        const count = direct(list, 'mergeCell', S).length;
        if (count) list.setAttribute('count', String(count));
        else list.remove();
      }
    }
    const delta = records.length - reservedCount;
    if (delta !== 0) {
      const mergeRefs = all(context.sheetDoc, 'mergeCell', S).map(item => item.getAttribute('ref')).filter(Boolean);
      if (mergeRefs.some(ref => Array.from({ length: reservedCount }, (_, offset) => rowNumber + offset).some(targetRow => rangeTouchesRow(ref, targetRow)))) throw new Error('Excel明细模板行包含合并单元格，浏览器版不能安全扩展');
      validateExpandableFormulas(context.sheetDoc, rowNumber);
      adjustFormulasForInsertedRows(context.sheetDoc, state.templateSheet, rowNumber, delta, prototype);
      await adjustOtherSheetFormulas(zip, context, state.templateSheet, rowNumber, delta);
      const relationships = await loadSheetRelationships(zip, context.sheetPath);
      if (relationships.some(item => /\/pivotTable$/i.test(item.type))) throw new Error('当前合同Sheet包含数据透视表，不能在该Sheet扩展明细行；可改用单值映射或将明细放到普通Sheet');
      for (const row of rows) {
        const current = rowNumberOf(row); if (current <= rowNumber) continue;
        row.setAttribute('r', String(current + delta));
        for (const cell of direct(row, 'c', S)) cell.setAttribute('r', shiftCellAddress(cellAddressOf(cell), delta));
      }
      shiftSheetRanges(context.sheetDoc, rowNumber, delta);
      await shiftRelatedExcelParts(zip, relationships, rowNumber, delta);
      shiftWorkbookNames(context.workbookDoc, state.templateSheet, rowNumber, delta);
    }
    const templateSheet = state.templateBook.Sheets[state.templateSheet];
    context.detailRows = new Set();
    context.detailWidths = [];
    const emptyTargets = emptyUnmappedDetailTargets().filter(target => {
      if (templateSheet[target.address]?.f) return false;
      return !(templateSheet['!merges'] || []).some(range => target.rowIndex >= range.s.r && target.rowIndex <= range.e.r
        && target.cellIndex >= range.s.c && target.cellIndex <= range.e.c && (target.rowIndex !== range.s.r || target.cellIndex !== range.s.c));
    });
    for (let offset = 0; offset < records.length; offset++) {
      const record = records[offset], targetRow = rowNumber + offset;
      const clone = originals[offset] || prototype.cloneNode(true);
      clone.setAttribute('r', String(targetRow));
      for (const cell of direct(clone, 'c', S)) {
        cell.setAttribute('r', replaceAddressRow(cellAddressOf(cell), targetRow));
        for (const formula of direct(cell, 'f', S)) {
          if (offset && !originals[offset]) formula.textContent = adjustCopiedFormula(formula.textContent || '', offset);
          clearFormulaCache(cell);
        }
      }
      for (const [targetId, mapping] of rowMappings) {
        const source = XLSX.utils.decode_cell(targetId.slice(2)), address = XLSX.utils.encode_cell({ r: targetRow - 1, c: source.c });
        const cell = ensureRowCell(clone, address);
        if (layout && mapping.businessKey === 'taxAmount') {
          cacheContractAmount(cell, totals.amounts[offset]);
          continue;
        }
        const isRemark = remark?.id === targetId;
        if (isRemark && remark.markers[offset] === 'continue') {
          for (const name of ['f', 'is', 'v']) direct(cell, name, S).forEach(node => node.remove());
          cell.removeAttribute('t');
          continue;
        }
        const forceText = isRemark || (layout && !NUMERIC_BUSINESS_FIELDS.has(mapping.businessKey) && templateSheet[targetId.slice(2)]?.z === '@');
        writeCellValue(cell, detailValue(mapping, record, offset), { forceNumber: NUMERIC_BUSINESS_FIELDS.has(mapping.businessKey), forceText });
      }
      for (const target of emptyTargets) {
        writeCellValue(ensureRowCell(clone, XLSX.utils.encode_cell({ r: targetRow - 1, c: target.cellIndex })), '/');
      }
      context.detailRows.add(clone);
      data.insertBefore(clone, prototype);
    }
    reservedRows.forEach(row => row.remove());
    if (remark?.runs.length) mergeExcelRemarks(context.sheetDoc, rowNumber, remark);
    if (layout) {
      context.detailDelta = delta;
      const address = shiftCellAddress(layout.totalAddress, delta);
      cacheContractAmount(ensureRowCell(ensureSheetRow(context.sheetDoc, rowNumberFromAddress(address)), address), totals.raw);
      if (layout.pages && delta < 0) {
        // 合计紧跟实际明细，删行释放的高度留在首页表格下方，保持续页位置。
        const spacer = ensureSheetRow(context.sheetDoc, layout.pages[1] + delta - 1);
        const removedHeight = reservedRows.slice(records.length).reduce((sum, row) => sum + Number(row.getAttribute('ht')), 0);
        spacer.setAttribute('ht', String(Number(spacer.getAttribute('ht')) + removedHeight));
        spacer.setAttribute('customHeight', '1');
      }
      if (!layout.pages || delta > 0) await fitReservedContractDetails(zip, context, reservedRows, remark);
      return;
    }
    const cells = [...context.detailRows].flatMap(row => direct(row, 'c', S));
    await formatExcelContractCells(zip, cells, { detail: true });
  }

  async function loadSheetRelationships(zip, sheetPath) {
    const slash = sheetPath.lastIndexOf('/'), directory = sheetPath.slice(0, slash), name = sheetPath.slice(slash + 1), relsPath = `${directory}/_rels/${name}.rels`;
    const file = zip.file(relsPath); if (!file) return [];
    const doc = parseXml(await file.async('string'));
    return all(doc, 'Relationship', P).map(item => ({
      id: item.getAttribute('Id'), type: item.getAttribute('Type') || '', path: resolveZipPath(directory, item.getAttribute('Target')), relsPath, doc,
    }));
  }

  async function shiftRelatedExcelParts(zip, relationships, rowNumber, delta) {
    for (const relation of relationships) {
      const file = zip.file(relation.path); if (!file) continue;
      if (/\/table$/i.test(relation.type)) {
        const doc = parseXml(await file.async('string')), table = doc.documentElement;
        if (table.getAttribute('ref')) table.setAttribute('ref', shiftRange(table.getAttribute('ref'), rowNumber, delta));
        for (const filter of all(doc, 'autoFilter', S)) if (filter.getAttribute('ref')) filter.setAttribute('ref', shiftRange(filter.getAttribute('ref'), rowNumber, delta));
        zip.file(relation.path, new XMLSerializer().serializeToString(doc));
      } else if (/\/drawing$/i.test(relation.type)) {
        const doc = parseXml(await file.async('string'));
        for (const marker of [...doc.getElementsByTagNameNS('*', 'row')]) {
          const value = Number(marker.textContent); if (Number.isInteger(value) && value >= rowNumber) marker.textContent = String(value + delta);
        }
        zip.file(relation.path, new XMLSerializer().serializeToString(doc));
      }
    }
  }

  function shiftSheetRanges(doc, rowNumber, delta) {
    for (const element of [...doc.getElementsByTagName('*')]) {
      for (const attribute of ['ref', 'sqref']) {
        const value = element.getAttribute(attribute); if (!value) continue;
        if (['dimension', 'mergeCell', 'autoFilter', 'conditionalFormatting', 'dataValidation', 'hyperlink'].includes(element.localName)) element.setAttribute(attribute, shiftRangeList(value, rowNumber, delta));
      }
    }
    for (const item of all(doc, 'brk', S)) {
      const value = Number(item.getAttribute('id')); if (Number.isInteger(value) && value > rowNumber) item.setAttribute('id', String(value + delta));
    }
  }

  function shiftWorkbookNames(workbookDoc, sheetName, rowNumber, delta) {
    for (const name of all(workbookDoc, 'definedName', S)) {
      const value = name.textContent || '', bang = value.lastIndexOf('!'); if (bang < 0) continue;
      const prefix = value.slice(0, bang).replace(/^'/, '').replace(/'$/, '').replace(/''/g, "'");
      if (prefix !== sheetName) continue;
      name.textContent = `${value.slice(0, bang + 1)}${shiftRangeList(value.slice(bang + 1), rowNumber, delta)}`;
    }
  }

  function shiftRangeList(value, rowNumber, delta) { return value.split(/(\s+)/).map(part => /[A-Z]\$?\d/i.test(part) ? shiftRange(part, rowNumber, delta) : part).join(''); }
  function parseCellRef(value) { const match = value.match(/^(\$?[A-Z]{1,3})(\$?)(\d+)$/i); return match ? { column: match[1], rowAbsolute: match[2], row: Number(match[3]) } : null; }
  function formatCellRef(cell) { return `${cell.column}${cell.rowAbsolute}${cell.row}`; }
  function shiftRange(value, rowNumber, delta) {
    const parts = value.split(':').map(parseCellRef); if (!parts[0] || (parts.length > 1 && !parts[1])) return value;
    if (parts.length === 1) { if (parts[0].row > rowNumber) parts[0].row += delta; return formatCellRef(parts[0]); }
    const [start, end] = parts;
    if (start.row > rowNumber) { start.row += delta; end.row += delta; }
    else if (end.row >= rowNumber) end.row += delta;
    return `${formatCellRef(start)}:${formatCellRef(end)}`;
  }
  function rangeTouchesRow(value, rowNumber) { const parts = value.split(':').map(parseCellRef); return parts[0] && rowNumber >= parts[0].row && rowNumber <= (parts[1]?.row || parts[0].row); }
  function rowNumberFromAddress(value) { return Number(value.match(/(\d+)$/)?.[1] || 0); }
  function shiftCellAddress(value, delta) { return replaceAddressRow(value, rowNumberFromAddress(value) + delta); }
  function replaceAddressRow(value, rowNumber) { return value.replace(/\d+$/, String(rowNumber)); }

  function validateExpandableFormulas(doc, rowNumber) {
    for (const formula of all(doc, 'f', S)) {
      const type = formula.getAttribute('t') || 'normal';
      const formulaRow = rowNumberFromAddress(cellAddressOf(formula.parentElement));
      const formulaRange = formula.getAttribute('ref') || '';
      if (formulaRow === rowNumber && type !== 'normal') {
        throw new Error(`Excel明细模板行含${formulaTypeLabel(type)}，无法按订单行复制：${cellAddressOf(formula.parentElement)}`);
      }
      if (formulaRange && rangeTouchesRow(formulaRange, rowNumber) && type !== 'normal') {
        throw new Error(`Excel公式区域穿过明细模板行，无法安全扩展：${formulaRange}`);
      }
    }
  }

  function formulaTypeLabel(type) {
    return ({ shared: '共享公式', array: '数组公式', dataTable: '模拟运算表公式' })[type] || `特殊公式（${type}）`;
  }

  function adjustFormulasForInsertedRows(doc, sheetName, rowNumber, delta, prototype) {
    for (const cell of all(doc, 'c', S)) {
      if (cell.parentElement === prototype) continue;
      for (const formula of direct(cell, 'f', S)) {
        formula.textContent = transformFormulaReferences(formula.textContent || '', (range, formulaSheet) => {
          if (formulaSheet && formulaSheet.toLocaleLowerCase() !== sheetName.toLocaleLowerCase()) return range;
          return shiftRange(range, rowNumber, delta);
        });
        const formulaRange = formula.getAttribute('ref');
        if (formulaRange) formula.setAttribute('ref', shiftRange(formulaRange, rowNumber, delta));
        clearFormulaCache(cell);
      }
    }
  }

  async function adjustOtherSheetFormulas(zip, context, targetSheetName, rowNumber, delta) {
    for (const sheet of all(context.workbookDoc, 'sheet', S)) {
      if (sheet.getAttribute('name') === targetSheetName) continue;
      const relationId = sheet.getAttributeNS(R, 'id') || sheet.getAttribute('r:id');
      const relation = all(context.workbookRelsDoc, 'Relationship', P).find(item => item.getAttribute('Id') === relationId);
      if (!relation || !/\/worksheet$/i.test(relation.getAttribute('Type') || '')) continue;
      const sheetPath = resolveZipPath('xl', relation.getAttribute('Target')), file = zip.file(sheetPath);
      if (!file) continue;
      const doc = parseXml(await file.async('string')); let changed = false;
      for (const cell of all(doc, 'c', S)) {
        for (const formula of direct(cell, 'f', S)) {
          const original = formula.textContent || '';
          const updated = transformFormulaReferences(original, (range, formulaSheet) => {
            if (!formulaSheet || formulaSheet.toLocaleLowerCase() !== targetSheetName.toLocaleLowerCase()) return range;
            return shiftRange(range, rowNumber, delta);
          });
          if (updated === original) continue;
          formula.textContent = updated; clearFormulaCache(cell); changed = true;
        }
      }
      if (changed) zip.file(sheetPath, new XMLSerializer().serializeToString(doc));
    }
  }

  function adjustCopiedFormula(formula, offset) {
    return transformFormulaReferences(formula, range => range.split(':').map(reference => {
      const cell = parseCellRef(reference); if (!cell) return reference;
      if (!cell.rowAbsolute) cell.row += offset;
      return formatCellRef(cell);
    }).join(':'));
  }

  function transformFormulaReferences(formula, transform) {
    return C.text(formula).split(/("(?:[^"]|"")*")/g).map((part, index) => {
      if (index % 2) return part;
      return part.replace(/(^|[^A-Z0-9_.])((?:'(?:[^']|'')+'|[A-Z_\u4e00-\u9fff][A-Z0-9_.\u4e00-\u9fff]*)!)?(\$?[A-Z]{1,3}\$?\d+)(?::(\$?[A-Z]{1,3}\$?\d+))?(?![A-Z0-9_(])/gi, (match, prefix, sheetToken, start, end) => {
        const formulaSheet = normalizeFormulaSheet(sheetToken);
        const range = end ? `${start}:${end}` : start;
        return `${prefix}${sheetToken || ''}${transform(range, formulaSheet)}`;
      });
    }).join('');
  }

  function normalizeFormulaSheet(sheetToken) {
    if (!sheetToken) return '';
    const value = sheetToken.slice(0, -1);
    return value.startsWith("'") && value.endsWith("'") ? value.slice(1, -1).replace(/''/g, "'") : value;
  }

  function clearFormulaCache(cell) { direct(cell, 'v', S).forEach(item => item.remove()); }

  async function forceWorkbookRecalculation(zip, context) {
    let calc = all(context.workbookDoc, 'calcPr', S)[0];
    if (!calc) { calc = context.workbookDoc.createElementNS(S, 'calcPr'); context.workbookDoc.documentElement.append(calc); }
    calc.setAttribute('calcMode', 'auto'); calc.setAttribute('fullCalcOnLoad', '1'); calc.setAttribute('forceFullCalc', '1');
    zip.file(context.workbookPath, new XMLSerializer().serializeToString(context.workbookDoc));
    const calcRelationships = all(context.workbookRelsDoc, 'Relationship', P).filter(item => /\/calcChain$/i.test(item.getAttribute('Type') || ''));
    if (calcRelationships.length || zip.file('xl/calcChain.xml')) {
      calcRelationships.forEach(item => item.remove()); zip.file(context.workbookRelsPath, new XMLSerializer().serializeToString(context.workbookRelsDoc)); zip.remove('xl/calcChain.xml');
      const typesFile = zip.file('[Content_Types].xml');
      if (typesFile) {
        const doc = parseXml(await typesFile.async('string'));
        [...doc.getElementsByTagNameNS('*', 'Override')].filter(item => item.getAttribute('PartName') === '/xl/calcChain.xml').forEach(item => item.remove());
        zip.file('[Content_Types].xml', new XMLSerializer().serializeToString(doc));
      }
    }
  }

  function calculatedAmount(record, selections = state.fieldSelections) {
    try { return C.formatAmountCents(C.lineAmountCents(record[selections.quantity], record[selections.taxUnitPrice])); }
    catch (e) { throw new Error(`订单第 ${record._row} 行：${e.message}`); }
  }
  function contractTotals(selections = state.fieldSelections, rows = detailRecords(selections)) {
    if (state.templateModel?.formulaLayout) return C.formulaContractTotals(rows, selections);
    return C.sumAmountField(rows.map(record => ({ _row: record._row, calculated: calculatedAmount(record, selections) })), 'calculated');
  }
  function resolveMapping(mapping) {
    if (mapping.businessKey === 'buyer') return state.order.buyer;
    if (mapping.businessKey === 'contractNumber') return '';
    if (mapping.businessKey === 'taxTotalLower') return contractTotals().lower;
    if (mapping.businessKey === 'taxTotalUpper') return contractTotals().upper;
    if (mapping.businessKey === 'signDate') return formatChineseDate(state.manualValues?.signDate);
    return C.resolveField(state.order.rows, mapping.field, mapping.strategy || 'first', mapping.manual || '');
  }
  function formatChineseDate(value) {
    const match = C.text(value).match(/^(\d{4})-(\d{2})-(\d{2})$/);
    return match ? `${match[1]}年${Number(match[2])}月${Number(match[3])}日` : C.text(value);
  }
  function detailValue(mapping, record, index) {
    if (mapping.field === '@slash') return '/';
    const value = mapping.field === '@line-amount' ? calculatedAmount(record) : mapping.field === '@sequence' ? String(index + 1) : C.text(record[mapping.field]);
    return C.text(value).trim() ? value : '/';
  }
  function templateValue(mapping, value) {
    if (mapping.inlinePrefix || mapping.inlineSuffix) {
      let output = C.text(value);
      if (mapping.businessKey === 'taxTotalUpper' && /[圆元]整$/.test(mapping.inlineSuffix)) {
        if (/[圆元]整$/.test(output)) output = output.replace(/[圆元]整$/, '');
        else return `${mapping.inlinePrefix}${output}`;
      }
      return `${mapping.inlinePrefix}${output}${mapping.inlineSuffix}`;
    }
    return mapping.preserveLabel ? labeledValue(mapping.labelText, value) : value;
  }
  function labeledValue(label, value) {
    const source = C.text(label), output = C.text(value);
    if (/\{\{[^{}]+\}\}/.test(source)) return source.replace(/\{\{[^{}]+\}\}/g, output);
    const separator = source.search(/[：:]/);
    if (separator >= 0) return `${source.slice(0, separator + 1)}${output}`;
    return `${source}${source ? '：' : ''}${output}`;
  }

  function downloadOutput() {
    if (!state.output || !$('confirmExport').checked) return;
    downloadBlob(state.output, state.outputFileName);
    recordDownload(state.templateType.toUpperCase());
  }

  function downloadPdf() {
    if (!state.outputPdf || !$('confirmExport').checked) return;
    downloadBlob(state.outputPdf, state.outputPdfFileName);
    recordDownload('PDF');
  }

  function updateExportButtons() {
    const ready = !!(state.output && state.outputPdf && $('confirmExport').checked);
    $('downloadContract').disabled = !ready; $('downloadPdf').disabled = !ready; updateSteps();
  }

  function downloadBlob(blob, fileName) {
    const url = URL.createObjectURL(blob), anchor = document.createElement('a');
    anchor.href = url; anchor.download = fileName; document.body.append(anchor); anchor.click(); anchor.remove(); setTimeout(() => URL.revokeObjectURL(url), 1000);
  }

  async function exportMapping() {
    if (!state.templateModel) return toast('请先上传合同模板', 'error');
    const payload = mappingPayload(), blob = new Blob([JSON.stringify(payload, null, 2)], { type: 'application/json' });
    const url = URL.createObjectURL(blob), anchor = document.createElement('a'); anchor.href = url; anchor.download = `${C.sanitizeFileName(state.templateFile.name.replace(/\.[^.]+$/, ''))}-映射.json`; anchor.click(); URL.revokeObjectURL(url);
  }

  async function importMapping(file) {
    if (!file || !state.templateModel) return;
    try {
      const payload = JSON.parse(await file.text()); applyMappingPayload(payload); saveMapping(); updateAll(); toast('映射方案导入成功', 'success');
    } catch (error) { toast(error.message || '映射文件无法读取', 'error'); }
    finally { $('importMapping').value = ''; }
  }

  function mappingPayload() {
    return { version: 4, fingerprint: state.fingerprint, templateType: state.templateType, templateSheet: state.templateSheet || '', fieldSelections: state.fieldSelections, fieldStrategies: state.fieldStrategies };
  }

  function applyMappingPayload(payload, fromCache = false) {
    if (![2, 3, 4].includes(payload?.version) || payload.fingerprint !== state.fingerprint || payload.templateType !== state.templateType || (payload.templateSheet || '') !== (state.templateSheet || '')) throw new Error('映射文件与当前合同模板不完全一致');
    const fields = new Set(state.order?.headers || []), selections = {};
    for (const definition of ACTIVE_FIELDS) {
      const value = payload.fieldSelections?.[definition.key];
      // 旧缓存会自动选中同名备注列。保留自定义映射和主动导入的方案。
      if (fromCache && payload.version === 2 && definition.key === 'remark' && value === bestOrderHeaderFrom(definition, state.order?.headers)) continue;
      if (fromCache && payload.version < 4 && definition.key === 'unit' && definition.aliases.includes(value)) continue;
      if (definition.automatic) selections[definition.key] = definition.automatic;
      else if (fields.has(value)) selections[definition.key] = value;
    }
    state.fieldSelections = selections; state.fieldStrategies = { ...(payload.fieldStrategies || {}) }; state.mappingSignature = '';
  }

  function mappingKey() { return state.fingerprint ? `gylsjqx-contract-mapping:${state.fingerprint}:${state.templateSheet || 'docx'}` : ''; }
  function saveMapping() { try { const key = mappingKey(); if (key) localStorage.setItem(key, JSON.stringify(mappingPayload())); } catch (_) {} }
  function restoreMapping() {
    try { const key = mappingKey(), raw = key && localStorage.getItem(key); if (raw) applyMappingPayload(JSON.parse(raw), true); }
    catch (_) { state.mappings = {}; state.detailRow = ''; state.fieldSelections = {}; state.fieldStrategies = {}; state.mappingSignature = ''; }
  }

  function parseXml(xml) {
    const doc = new DOMParser().parseFromString(xml, 'application/xml');
    if (doc.getElementsByTagName('parsererror').length) throw new Error('模板XML无法读取');
    return doc;
  }

  function wordText(element) {
    let output = '';
    for (const node of element.getElementsByTagName('*')) {
      if (node.namespaceURI !== W) continue;
      if (node.localName === 't') output += node.textContent;
      else if (node.localName === 'br' || node.localName === 'cr') output += '\n';
      else if (node.localName === 'tab') output += '    ';
    }
    return output;
  }
  function wordCellText(cell) { return direct(cell, 'p').map(wordText).join('\n'); }

  function wordNode(doc, name) { return doc.createElementNS(W, `w:${name}`); }
  function putWordText(target, value) {
    if ((target.localName === 'p' ? wordText(target) : wordCellText(target)) === C.text(value)) return;
    const doc = target.ownerDocument;
    let paragraph = target.localName === 'p' ? target : direct(target, 'p')[0];
    if (!paragraph) { paragraph = wordNode(doc, 'p'); target.append(paragraph); }
    if (target !== paragraph) direct(target, 'p').slice(1).forEach(item => item.remove());
    const runProperties = wordContentProperties(paragraph)?.cloneNode(true);
    [...paragraph.children].filter(item => item.localName !== 'pPr').forEach(item => item.remove());
    const run = wordNode(doc, 'r'); if (runProperties) run.append(runProperties);
    C.text(value).split('\n').forEach((line, index) => {
      if (index) run.append(wordNode(doc, 'br'));
      const textNode = wordNode(doc, 't'); textNode.setAttribute('xml:space', 'preserve'); textNode.textContent = line; run.append(textNode);
    });
    paragraph.append(run);
  }

  function locateWordTarget(doc, id) {
    const body = all(doc, 'body')[0];
    let match = id.match(/^p:(\d+)$/); if (match) return direct(body, 'p')[Number(match[1])];
    match = id.match(/^t:(\d+):r:(\d+):c:(\d+)$/); if (!match) return null;
    return direct(direct(direct(body, 'tbl')[Number(match[1])], 'tr')[Number(match[2])], 'tc')[Number(match[3])];
  }

  async function sha256(bytes) {
    const digest = await crypto.subtle.digest('SHA-256', bytes.slice(0));
    return [...new Uint8Array(digest)].map(value => value.toString(16).padStart(2, '0')).join('');
  }
})();
