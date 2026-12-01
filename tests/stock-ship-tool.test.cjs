const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const vm = require('node:vm');
const X = require('../vendor/xlsx.full.min.js');
const Core = require('../stock-ship-core.js');

const stockHeader = ['事业部','申请人','OA备货流程号','采购单订单号','正确物料编码','SKU','物料名称','数量'];
const shipHeader = ['部门','运营','店铺','物料编码-数字-必填','公司SKU-必填','中文名称','发货数量'];
const stockRow = (name = '物料甲', quantity = 12) => ['海外事业一部','运营甲','MDST-WCBH20261001001','CGDD0001','000123','SKU-01',name,quantity];
const shipRow = (name = '发货物料', quantity = 3) => ['海外事业一部','运营甲','','000123','SKU-01',name,quantity];
function book(tabs) {
  const b = X.utils.book_new();
  for (const [name, rows] of Object.entries(tabs)) X.utils.book_append_sheet(b, X.utils.aoa_to_sheet(rows), name);
  return X.write(b, {type:'array', bookType:'xlsx'});
}
function file(path, bytes, options = {}) {
  return {name:path.split('/').at(-1), webkitRelativePath:path, size:bytes.byteLength || 1, arrayBuffer:async () => bytes, ...options};
}
function deferred() {
  let resolve, reject;
  const promise = new Promise((yes, no) => { resolve = yes; reject = no; });
  return {promise, resolve, reject};
}

// Only DOM operations used by the tool are modeled; parsing and validation use the real core.
function harness(options = {}) {
  const nodes = new Map(), downloads = [], exports = [];
  class Element {
    constructor(tag = 'div') {
      this.tagName = tag.toUpperCase(); this.children = []; this.listeners = {}; this.attributes = {};
      this.value = ''; this.files = []; this.hidden = false; this.disabled = false; this.checked = false;
      this._text = ''; this._html = ''; this.type = '';
    }
    set textContent(value) { this._text = String(value); this.children = []; }
    get textContent() { return this._text + this.children.map(child => child.textContent).join(''); }
    set innerHTML(value) { this._html = String(value); this.children = []; this._text = ''; }
    get innerHTML() { return this._html; }
    append(...items) { this.children.push(...items); }
    replaceChildren(...items) { this.children = items; this._text = ''; this._html = ''; }
    setAttribute(name, value) { this.attributes[name] = String(value); }
    addEventListener(name, fn) { (this.listeners[name] ||= []).push(fn); }
    async dispatch(name) { for (const fn of this.listeners[name] || []) await fn({target:this}); }
    querySelectorAll(selector) {
      const tags = selector.split(',');
      const matches = element => tags.some(tag => {
        const parsed = tag.match(/^(\w+)(?:\[type="([^"]+)"\])?$/);
        return parsed && element.tagName === parsed[1].toUpperCase() && (!parsed[2] || element.type === parsed[2]);
      });
      return this.children.flatMap(child => [ ...(matches(child) ? [child] : []), ...child.querySelectorAll(selector) ]);
    }
    click() {
      if (this.disabled) return Promise.resolve();
      if (this.tagName === 'A') downloads.push({name:this.download, href:this.href});
      return this.dispatch('click');
    }
    remove() {}
  }
  const html = fs.readFileSync(require.resolve('../stock-ship.html'), 'utf8');
  for (const match of html.matchAll(/\bid="([^"]+)"/g)) nodes.set(match[1], new Element());
  const document = {
    getElementById(id) { assert(nodes.has(id), 'Unknown UI ID: ' + id); return nodes.get(id); },
    createElement:tag => new Element(tag),
    createTextNode:text => { const node = new Element('text'); node.textContent = text; return node; },
    body:new Element('body')
  };
  const core = {...Core, ...(options.core || {})};
  const window = {StockShipCore:core, XLSX:X, JSZip:{}, StockShipExport:async result => {
    exports.push(JSON.parse(JSON.stringify(result)));
    if (options.exportError) throw Error(options.exportError);
    return new Uint8Array([1,2,3]);
  }};
  function Option(label, value) { const option = new Element('option'); option.textContent = label; option.value = value; return option; }
  vm.runInNewContext(fs.readFileSync(require.resolve('../stock-ship-tool.js'), 'utf8'), {
    window, document, Option, Intl, Date, Blob, console,
    URL:{createObjectURL:()=>'blob:stock-ship-test', revokeObjectURL(){}},
    setTimeout:fn => { fn(); return 1; }
  }, {filename:'stock-ship-tool.js'});
  const get = id => nodes.get(id);
  return {
    get, downloads, exports,
    upload:async (kind, files) => { get(kind+'Files').files = files; await get(kind+'Files').dispatch('change'); },
    change:async (id, value) => { get(id).value = value; await get(id).dispatch('change'); },
    controls:kind => get(kind+'FileList').querySelectorAll('input,select')
  };
}

test('月份仅用于名称，一侧未上传仍保留两张结果且跨月明细不筛除', async () => {
  const h = harness();
  assert.equal(h.get('download').disabled, true);
  await h.upload('stock', [file('备货/11月.xlsx', book({汇总:[stockHeader,stockRow()]}))]);
  assert.equal(h.get('download').disabled, false);
  assert.equal(h.get('stockCount').textContent, '（1 条）');
  assert.equal(h.get('shipCount').textContent, '（0 条）');
  assert.match(h.get('stockPreview').innerHTML, /MDST-WCBH20261001001/);
  await h.change('reportMonth', '2027-02');
  await h.get('download').click();
  assert.equal(h.downloads[0].name, '2027年02月备货&发货数据.xlsx');
  assert.equal(h.exports[0].stock.rows.length, 1);
  assert.deepEqual(h.exports[0].ship.rows, []);
  assert.equal(h.exports[0].stock.rows[0][7], 12);
  await h.change('reportMonth', '2027-13');
  assert.equal(h.get('download').disabled, true);
});

test('替换文件夹使旧文件字节读取失效，旧错误不覆盖最新成功结果', async () => {
  const h = harness(), pending = deferred();
  const old = h.upload('stock', [file('旧备货/旧.xlsx', new Uint8Array([0]), {arrayBuffer:()=>pending.promise})]);
  assert.equal(h.get('download').disabled, true);
  await h.upload('stock', [file('新备货/新.xlsx', book({汇总:[stockHeader,stockRow('最新物料',23)]}))]);
  pending.reject(Error('旧上传读取失败'));
  await old;
  assert.equal(h.get('download').disabled, false);
  assert.match(h.get('stockReference').textContent, /新备货/);
  assert.match(h.get('stockPreview').innerHTML, /最新物料/);
  assert.doesNotMatch(h.get('status').textContent+h.get('issues').textContent, /旧上传/);
  await h.get('download').click();
  assert.equal(h.exports[0].stock.rows[0][7], 23);
});

test('移除使已开始解析的旧请求失效，再次上传可以正常恢复', async () => {
  const waiting = deferred(), started = deferred();
  const h = harness({core:{readBook:async bytes => { started.resolve(); await waiting.promise; return Core.readBook(bytes); }}});
  const request = h.upload('ship', [file('发货/MDST-KJFHWC20261127001.xlsx', book({'发货数量&动销':[shipHeader,shipRow()]}))]);
  await started.promise;
  await h.get('clear-ship').click();
  waiting.resolve(); await request;
  assert.equal(h.get('download').disabled, true);
  assert.equal(h.get('result').hidden, true);
  assert.equal(h.get('shipReference').textContent, '尚未选择文件夹');
  assert.equal(h.get('shipFileList').children.length, 0);
  await h.upload('ship', [file('发货/MDST-KJFHWC20261128002.xlsx', book({'发货数量&动销':[shipHeader,shipRow('新的发货',9)]}))]);
  assert.equal(h.get('download').disabled, false);
  assert.match(h.get('shipPreview').innerHTML, /新的发货/);
});

test('读取失败清空旧结果，不能下载旧内容，重新上传恢复', async () => {
  const h = harness();
  const valid = file('备货/有效.xlsx', book({汇总:[stockHeader,stockRow()]}));
  await h.upload('stock', [valid]);
  await h.upload('stock', [file('备货/错误.xlsx', book({错误表:[['错误','表头'],[1,2]]}))]);
  assert.equal(h.get('download').disabled, true);
  assert.equal(h.get('result').hidden, true);
  assert.equal(h.get('stockCount').textContent, '（0 条）');
  assert.doesNotMatch(h.get('stockPreview').innerHTML, /物料甲/);
  assert.match(h.get('issues').textContent, /错误.xlsx/);
  await h.get('download').click();
  assert.equal(h.downloads.length, 0);
  await h.upload('stock', [valid]);
  assert.equal(h.get('download').disabled, false);
});

test('多个汇总不默认取第一张，选择后只读取所选表，再上传清除旧选择', async () => {
  const h = harness();
  const source = file('备货/两汇总.xlsx', book({汇总:[stockHeader,stockRow('第一份',1)],汇总表:[stockHeader,stockRow('第二份',2)]}));
  await h.upload('stock', [source]);
  assert.equal(h.get('download').disabled, true);
  let select = h.controls('stock').find(node => node.tagName === 'SELECT');
  assert.equal(select.value, '');
  select.value = '汇总表'; await select.dispatch('change');
  assert.equal(h.get('download').disabled, false);
  assert.match(h.get('stockPreview').innerHTML, /第二份/);
  assert.doesNotMatch(h.get('stockPreview').innerHTML, /第一份/);
  await h.upload('stock', [source]);
  select = h.controls('stock').find(node => node.tagName === 'SELECT');
  assert.equal(select.value, '');
  assert.equal(h.get('download').disabled, true);
});

test('缺发货OA号须补充或确认空白，补号与留空互斥且重新上传不沿用', async () => {
  const h = harness();
  const source = file('发货/无编号.xlsx', book({' 发货数量&动销（PMC需要）':[shipHeader,shipRow()]}));
  await h.upload('ship', [source]);
  assert.equal(h.get('download').disabled, true);
  let controls = h.controls('ship'), input = controls.find(node => node.type === 'text');
  input.value = ' MDST-KJFHWC20261127001 '; await input.dispatch('change');
  assert.equal(h.get('download').disabled, false);
  assert.match(h.get('shipPreview').innerHTML, /MDST-KJFHWC20261127001/);
  controls = h.controls('ship');
  const checkbox = controls.find(node => node.type === 'checkbox');
  checkbox.checked = true; await checkbox.dispatch('change');
  assert.equal(h.get('download').disabled, false);
  assert.equal(h.controls('ship').find(node => node.type === 'text').value, '');
  await h.get('download').click();
  assert.equal(h.exports[0].ship.rows[0][2], '');
  await h.upload('ship', [source]);
  assert.equal(h.get('download').disabled, true);
  assert.equal(h.controls('ship').find(node => node.type === 'checkbox').checked, false);
});

test('多文件按相对路径排序并忽略临时文件，任一有效文件失败均阻止不完整下载', async () => {
  const h = harness();
  const good = file('备货/02.xlsx', book({汇总:[stockHeader,stockRow('第二个',2)]}));
  const first = file('备货/01.xlsx', book({汇总:[stockHeader,stockRow('第一个',1)]}));
  await h.upload('stock',[good,file('备货/~$临时.xlsx',new Uint8Array([0])),first]);
  assert.equal(h.get('stockCount').textContent, '（2 条）');
  assert.match(h.get('issues').textContent,/忽略 1 个/);
  await h.get('download').click();
  assert.deepEqual(h.exports[0].stock.rows.map(row=>row[6]), ['第一个','第二个']);
  await h.upload('stock',[good,file('备货/错误.xlsx',book({坏表:[['未知']]}))]);
  assert.equal(h.get('download').disabled, true);
  assert.match(h.get('status').textContent,/当前结果不完整/);
  assert.match(h.get('issues').textContent,/错误.xlsx/);
});

test('分页只影响预览，下载包括全部记录；导出失败后可重试', async () => {
  const h = harness({exportError:'测试导出失败'});
  await h.upload('stock',[file('备货/分页.xlsx',book({汇总:[stockHeader,...Array.from({length:101},(_,i)=>stockRow('物料'+i,i))]}))]);
  assert.equal(h.get('stockPage').textContent,'第 1 / 2 页');
  assert.doesNotMatch(h.get('stockPreview').innerHTML, /<td>物料100<\/td>/);
  await h.get('stockNext').click();
  assert.match(h.get('stockPreview').innerHTML, /<td>物料100<\/td>/);
  await h.get('download').click();
  assert.equal(h.exports[0].stock.rows.length,101);
  assert.equal(h.downloads.length,0);
  assert.match(h.get('status').textContent,/测试导出失败/);
  assert.equal(h.get('download').disabled,false);
});
