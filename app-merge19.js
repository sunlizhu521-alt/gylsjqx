const tools = [
  { id: 'internal-statement', icon: '对', title: '内部交易对账单', status: '可用', desc: '合并采购入库与退料，按采购组织、供应商和月份生成对账单，下载 Excel 和 PDF。', href: 'internal-statement.html' },
  { id: 'funds', icon: '账', title: '付款节奏跟进', navLabel: '付款节奏跟进（可用）-柱', status: '可用', desc: '整理谈判付款、正常付款及申请核对记录，补充 OA 审批进度。', href: 'funds.html' },
  { id: 'funds-ledger', icon: '台', title: '资金台账整理', navLabel: '资金台账整理-是否已付&申请纸质单', status: '可用', desc: '汇总全部月份的正常付款，匹配 OA 流程进度，已结清记录也保留。', href: 'funds-ledger.html' },
  { id: 'table-compare', icon: '比', title: '付款台账表格比对', status: '可用', desc: '逐笔比较两版付款台账，查看金额增减并填写差异原因。', href: 'table-compare.html' },
  { id: 'quarter-budget', icon: '季', title: '季度预算整理', navLabel: '季度预算整理-每月底一次', status: '可用', desc: '合并付款预算、补充手工预估，按月份汇总并对比下月预算。', href: 'quarter-budget.html' },
  { id: 'receipt-sign', icon: '签', title: '采购入库单签字', status: '可用', desc: '上传采购入库单后自动签字，合并下载 A4 竖向 PDF。', href: 'receipt-sign.html' },
  { id: 'seal', icon: '章', title: '检验报告单-电子章', status: '可用-品质', desc: '旋正检验报告图片，加盖内置质检合格章，下载 JPG。', href: 'quality-seal.html' },
  { id: 'beihuo', icon: '备', title: '备货分配', status: '可用', desc: '上传备货需求和维度表，匹配采购分工、汇总数量并导出分配明细。', href: 'beihuo/index.html' },
  { id: 'stock-ship', icon: '货', title: '备货&发货整理', status: '可用', desc: '读取备货和发货文件夹，整理两张明细表并按所选月份命名下载。', href: 'stock-ship.html' },
  { id: 'shipping-forecast', icon: '预', title: '计划部-发货预估', status: '可用', desc: '关联采购分工和商品资料，按跟单员、产品线、系列及供应商筛选发货预估。', href: 'shipping-forecast.html' },
  { id: 'kingdee-purchase', icon: '采', title: '金蝶采购订单和采购入库单', status: '可用', desc: '按月汇总采购和入库数量，关联订单核对交货日期，维度文件可缓存。', href: 'kingdee-purchase.html' },
  { id: 'supplier-balances', icon: '往', title: '供应商往来款分析', status: '可用', desc: '汇总供应商采购应付金额和入库数量，按金额分档并追溯来源。', href: 'supplier-balances.html' },
  { id: 'product-dimension', icon: '维', title: '维护商品维度表', status: '可用', desc: '学习已有商品资料，补全空白分类并更新日期公式；可选追加新物料。', href: 'product-dimension.html' },
  { id: 'fulfillment-check', icon: '核', title: '金蝶与订单履约比对', status: '可用', desc: '核对采购订单与四位跟单员的未交付数量，导出差异并保留原表。', href: 'fulfillment-check.html' },
  { id: 'fulfillment', icon: '履', title: '订单履约表整理', status: '可用', desc: '合并徐英、操思敏、邢芳芳、李奇的履约明细，校验六项数量并统一日期格式。', href: 'fulfillment.html' },
  { id: 'contract', icon: '合', title: '合同生成', status: '可用', desc: '上传订单与合同模板，确认字段映射后在浏览器本地生成合同。', href: 'contract.html' },
  { id: 'payment', icon: '付', title: '每周付款申请单整理', status: '可用', desc: '按付款主体整理明细，优先一页 A4，明细较多时清晰分页，导出 Word 和 PDF。' },
  { id: 'udi', icon: '码', title: 'UDI工具', status: '可用', desc: '上传 UDI 多标签 PDF，按 50×30mm 和 80×60mm 导出 300 DPI 高清 PNG 压缩包，保持原二维码不变。', href: 'udi.html' },
];

const LAST_TOOL_KEY = 'gylsjqx-last-tool';

let activeTool = '';
let paymentLoad;
function loadPaymentTool() {
  if (!paymentLoad) {
    paymentLoad = (async () => {
      for (const src of ['vendor/xlsx.full.min.js', 'vendor/jszip.min.js', 'vendor/pdf-lib.min.js',
        'payment-cache.js', 'payment-core.js', 'payment-document.js', 'payment-tool.js']) {
        if ([...document.scripts].some(script => script.dataset.loaded === src)) continue;
        await new Promise((resolve, reject) => {
          const script = document.createElement('script'); script.src = src.startsWith('payment-') ? src + '?v=weekly-due-terms-20261204' : src;
          script.onload = () => { script.dataset.loaded = src; resolve(); };
          script.onerror = () => { script.remove(); reject(new Error('付款工具加载失败，请重试。')); };
          document.head.append(script);
        });
      }
    })().catch(error => { paymentLoad = null; throw error; });
  }
  return paymentLoad;
}

const $ = (id) => document.getElementById(id);

document.addEventListener('DOMContentLoaded', () => {
  initTheme();
  renderToolList();
  let lastTool;
  try { lastTool = localStorage.getItem(LAST_TOOL_KEY); } catch (_) {}
  switchTool(tools.some(tool => tool.id === lastTool) ? lastTool : 'funds');
});

function initTheme() {
  let saved;
  try { saved = localStorage.getItem('dpc-theme'); } catch (_) {}
  if (saved === 'dark') document.documentElement.dataset.theme = 'dark';
  $('themeToggle').addEventListener('click', () => {
    const next = document.documentElement.dataset.theme === 'dark' ? '' : 'dark';
    if (next) document.documentElement.dataset.theme = next;
    else delete document.documentElement.dataset.theme;
    try { localStorage.setItem('dpc-theme', next || 'light'); } catch (_) {}
  });
}

function renderToolList() {
  $('toolList').innerHTML = tools.map(tool => `
    <button class="tool-tab" data-tool="${tool.id}" ${tool.href ? `data-href="${tool.href}"` : ''}>
      <span class="tab-icon">${tool.icon}</span>
      <span class="tab-text">${tool.navLabel || `${tool.title}（${tool.status}）`}</span>
    </button>
  `).join('');
  document.querySelectorAll('.tool-tab').forEach(button => {
    button.addEventListener('click', () => {
      if (button.dataset.tool === activeTool) return;
      switchTool(button.dataset.tool);
    });
  });
}

async function switchTool(id) {
  const tool = tools.find(item => item.id === id);
  if (!tool) return;
  if (id === activeTool) return;
  activeTool = id;
  try { localStorage.setItem(LAST_TOOL_KEY, id); } catch (_) {}
  $('toolTitle').textContent = tool.title;
  $('toolDesc').textContent = tool.desc;
  document.querySelectorAll('.tool-tab').forEach(btn => btn.classList.toggle('active', btn.dataset.tool === id));
  $('toolPanel').hidden = Boolean(tool.href);
  $('embeddedTools').hidden = !tool.href;
  document.querySelectorAll('#embeddedTools iframe').forEach(frame => { frame.hidden = frame.dataset.tool !== id; });
  if (tool.href) {
    mountEmbeddedTool(tool);
    $('activeFileCount').textContent = '本地处理';
    $('activeRowCount').textContent = '切换保留内容';
    return;
  }
  if (id === 'payment') {
    $('activeFileCount').textContent = '本地处理';
    $('activeRowCount').textContent = '优先一页 · 清晰排版';
    await mountPaymentTool();
    return;
  }
}

async function mountPaymentTool() {
  const panel = $('toolPanel');
  if (!window.PaymentTool) panel.textContent = '正在加载付款工具…';
  try {
    await loadPaymentTool();
    if (activeTool === 'payment') PaymentTool.mount(panel);
  } catch (error) {
    if (activeTool !== 'payment') return;
    panel.textContent = error.message;
    const retry = document.createElement('button'); retry.textContent = '重新加载';
    retry.onclick = mountPaymentTool; panel.append(retry);
  }
}

// Keep each document alive so switching tools does not discard file inputs or results.
function mountEmbeddedTool(tool) {
  let frame = document.querySelector(`#embeddedTools iframe[data-tool="${tool.id}"]`);
  if (frame) return;
  frame = document.createElement('iframe');
  frame.dataset.tool = tool.id;
  frame.title = tool.title;
  frame.style.cssText = 'width:100%;height:800px;border:0';
  frame.addEventListener('load', () => {
    const doc = frame.contentDocument;
    const style = doc.createElement('style');
    style.textContent = `
      html,body{min-height:0!important;background:transparent!important;margin:0!important}
      body>main{max-width:none!important;margin:0!important;padding:0!important}
      body>main>a[href="index.html"],body>main>h1,body>main>h1+p,
      body>.app-header,.contract-sidebar,.contract-title-row>div:first-child,
      .app-shell>.sidebar,.topbar .eyebrow,.topbar h1{display:none!important}
      .contract-shell,.app-shell{display:block!important;min-height:0!important;padding:0!important}
      .dashboard{min-width:0!important;padding:0!important}
    `;
    doc.head.append(style);
    const syncTheme = () => { doc.documentElement.dataset.theme = document.documentElement.dataset.theme || ''; };
    syncTheme();
    new MutationObserver(syncTheme).observe(document.documentElement,{attributes:true,attributeFilter:['data-theme']});
    const resize = () => {
      if (!frame.hidden) frame.style.height = Math.ceil(doc.body.getBoundingClientRect().height + 24) + 'px';
    };
    new ResizeObserver(resize).observe(doc.body);
    resize();
  });
  // Share the homepage script version so cached child HTML cannot outlive a release.
  const script = [...document.scripts].find(item => item.src.includes('/app-merge19.js'));
  const source = new URL(tool.href, location.href);
  source.searchParams.set('v', new URL(script.src).searchParams.get('v') || '1');
  frame.src = source.href;
  $('embeddedTools').append(frame);
}
