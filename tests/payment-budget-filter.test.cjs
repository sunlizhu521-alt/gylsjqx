const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const vm = require('node:vm');
const path = require('node:path');
const C = require('../payment-core.js');

function load(rows) {
  const node = () => ({ addEventListener(type, listener) { this[type] = listener; }, classList: { toggle() {} }, replaceChildren() {} });
  const host = {
    set innerHTML(html) {
      this.html = html;
      this.filter = /id="paymentBudgetFilter"/.test(html) ? node() : null;
      this.inputs = [...html.matchAll(/<tr class="payment-budget-check"[^>]*data-budget-row="(\d+)"[^>]*>([\s\S]*?)<\/tr>/g)]
        .filter(([, , body]) => body.includes('data-budget-confirm')).map(([, row, body]) => ({
          ...node(), checked: /data-budget-confirm\s+checked/.test(body),
          closest: () => ({ dataset: { budgetRow: row } }),
        }));
    },
    querySelector(selector) { return selector === '#paymentBudgetFilter' ? this.filter : null; },
    querySelectorAll(selector) { return selector === '[data-budget-confirm]' ? this.inputs : []; },
  };
  const elements = new Map([['#paymentBudgetChecks', host]]);
  const root = { querySelector(selector) { if (!elements.has(selector)) elements.set(selector, node()); return elements.get(selector); }, querySelectorAll() { return []; } };
  const context = vm.createContext({ PaymentCore: C, PaymentDocument: {}, window: {}, console });
  const source = fs.readFileSync(path.join(__dirname, '../payment-tool.js'), 'utf8');
  vm.runInContext(source.replace('window.PaymentTool = { mount };', 'window.PaymentTool = { state, renderBudgetChecks, generate, setRoot(value) { root = value; } };'), context);
  const api = context.window.PaymentTool;
  api.setRoot(root);
  Object.assign(api.state, { budgetName: '预算.xlsx', budget: { errors: [] }, fileName: '申请.xlsx', sheet: '明细', analysis: { errors: [], groups: [{ rows }] } });
  if (rows.some(row => row._oaCheck)) Object.assign(api.state, { oaName: 'OA.xlsx', oa: { errors: [] } });
  const visible = () => [...host.html.matchAll(/data-budget-row="(\d+)"/g)].map(match => Number(match[1]));
  const select = value => { host.filter.value = value; host.filter.change({ target: host.filter }); };
  api.renderBudgetChecks();
  return { ...api, host, elements, visible, select };
}
const row = (number, budget = 'matched', oa) => ({
  _row: number, _cents: BigInt(number * 100), 供应商全称: '供应商' + number, 付款主体: '主体甲', 合同编号: 'OA-' + number,
  _budgetCheck: { status: budget, candidates: [], reason: budget === 'review' ? '金额不一致' : '金额一致' },
  ...(oa ? { _oaCheck: { status: oa, candidates: [], reason: oa === 'review' ? 'OA编号待核对' : 'OA一致' } } : {}),
});

test('月份预算筛选提供全部、待核对和一致，仅筛选显示且任一OA差异均待核对', () => {
  const rows = [row(2), row(3, 'review'), row(4, 'matched', 'review'), row(5, 'matched', 'matched')];
  const app = load(rows), original = structuredClone(rows);
  assert.equal(app.state.budgetFilter, 'all');
  assert.deepEqual(app.visible(), [2, 3, 4, 5]);
  assert.match(app.host.html, /一致 2 笔，待核对 2 笔/);
  assert.match(app.host.html, /is-matched">一致<\/span>/);
  assert.doesNotMatch(app.host.html, /预算内|核对通过/);
  for (const [value, label] of [['all', '全部'], ['review', '待核对'], ['matched', '一致']]) {
    assert.match(app.host.html, new RegExp(`<option value="${value}"[^>]*>${label}</option>`));
  }
  app.state.outputs = { retained: true };
  const output = app.state.outputs, revision = app.state.revision;
  app.select('review'); assert.deepEqual(app.visible(), [3, 4]);
  app.select('matched'); assert.deepEqual(app.visible(), [2, 5]);
  app.select('all'); assert.deepEqual(app.visible(), [2, 3, 4, 5]);
  assert.equal(app.state.outputs, output, '筛选不使已生成文件失效');
  assert.equal(app.state.revision, revision);
  assert.deepEqual(rows, original, '筛选不改动金额、来源及核对数据');
});

test('空筛选结果显示空态，切回全部恢复；人工确认保留且不把差异改为一致', () => {
  const app = load([row(2, 'review')]);
  app.host.inputs[0].checked = true; app.host.inputs[0].change();
  assert(app.state.budgetConfirmed.has('2'));
  app.select('matched');
  assert.deepEqual(app.visible(), []);
  assert.match(app.host.html, /<td[^>]*colspan="6"[^>]*>[^<]+<\/td>/);
  app.select('review');
  assert.deepEqual(app.visible(), [2]);
  assert.equal(app.host.inputs[0].checked, true);
  app.select('all'); assert.deepEqual(app.visible(), [2]);
  app.host.inputs[0].checked = false; app.host.inputs[0].change();
  assert.equal(app.state.budgetConfirmed.has('2'), false);
});

test('筛到一致时隐藏的未确认预算或OA记录仍阻止生成', async () => {
  const app = load([row(2), row(3, 'review'), row(4, 'matched', 'review')]);
  app.select('matched'); assert.deepEqual(app.visible(), [2]);
  await app.generate();
  assert.match(app.elements.get('#paymentStatus').textContent, /请逐条确认预算\/OA核对.*3、4/);
  assert.equal(app.state.outputs, null);
  app.state.budgetConfirmed.add('3');
  await app.generate();
  assert.match(app.elements.get('#paymentStatus').textContent, /请逐条确认预算\/OA核对.*第 4 行/);
  app.state.budgetConfirmed.add('4');
  await app.generate();
  assert.match(app.elements.get('#paymentStatus').textContent, /请先选择有效模板/, '全部确认后正常进入下一步原有校验');
});

test('预算四项全部一致才进一致筛选，任一项差异或缺OA须确认后继续生成', async () => {
  const candidate = { supplier: '供应商甲', subject: '主体甲', oa: 'OA001', amount: 10000n, amountText: '100.00', source: { filename: '预算.xlsx', sheet: '预算', row: 2 } };
  const differences = [{}, { 合同编号: 'OA002' }, { 供应商全称: '供应商乙' }, { 付款主体: '主体乙' }, { 本次申请付款金额: 100.01 }, { 合同编号: '' }];
  const rows = differences.map((extra, index) => {
    const record = { _row: index + 2, _cents: 10000n, 供应商全称: '供应商甲', 付款主体: '主体甲', 合同编号: 'OA001', 本次申请付款金额: 100, ...extra };
    record._budgetCheck = C.matchBudget(record, { rows: [candidate], errors: [] });
    return record;
  });
  const app = load(rows);
  assert.match(app.host.html, /一致 1 笔，待核对 5 笔/);
  app.select('matched'); assert.deepEqual(app.visible(), [2]);
  await app.generate(); assert.match(app.elements.get('#paymentStatus').textContent, /第 3、4、5、6、7 行/);
  app.select('review'); assert.deepEqual(app.visible(), [3, 4, 5, 6, 7]);
  assert.match(app.host.html, /缺少有效OA号/);
  for (const input of app.host.inputs) { input.checked = true; input.change(); }
  app.select('matched'); assert.deepEqual(app.visible(), [2], '人工确认不将差异改为一致');
  await app.generate(); assert.match(app.elements.get('#paymentStatus').textContent, /请先选择有效模板/);
});
