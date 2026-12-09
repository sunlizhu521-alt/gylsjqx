const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const vm = require('node:vm');

function harness() {
  const timers = new Map(), frames = [], status = {};
  let timerId = 0;
  const timer = (fn, delay, repeat = false) => { const id = ++timerId; timers.set(id, { fn, delay, repeat }); return id; };
  const context = vm.createContext({
    ContractCore: { text: value => (value === null || value === undefined ? '' : String(value)) }, window: {}, location: { origin: 'https://example.test', href: 'https://example.test/contract.html' }, URL,
    File, Blob, ArrayBuffer, Uint8Array, TextDecoder,
    setTimeout: (fn, delay) => timer(fn, delay), clearTimeout: id => timers.delete(id),
    setInterval: (fn, delay) => timer(fn, delay, true), clearInterval: id => timers.delete(id),
    document: {
      addEventListener() {}, getElementById: () => status,
      body: { append: frame => frames.push(frame) },
      createElement() {
        const events = new Map();
        const frame = {
          dataset: {}, messages: [], removed: false, setAttribute() {},
          contentWindow: { postMessage(message) { frame.messages.push(message); } },
          addEventListener: (name, fn) => events.set(name, fn),
          removeEventListener: name => events.delete(name),
          emit: name => events.get(name)?.(), remove() { this.removed = true; },
        };
        return frame;
      },
    },
  });
  const source = fs.readFileSync(require.resolve('../contract-tool.js'), 'utf8').replace(/\}\)\(\);\s*$/, `
    window.testApi = { ensureConverterFrame, handleConverterMessage, convertContractToPdf, convertContractWithRetry, parsePdfDocument,
      pending: () => converterRequests.size };
  })();`);
  vm.runInContext(source, context);
  const api = context.window.testApi;
  return {
    ...api, frames, timers,
    tick(delay) {
      for (const [id, item] of [...timers]) if (item.delay === delay && timers.has(id)) {
        if (!item.repeat) timers.delete(id); item.fn();
      }
    },
    receive(frame, type, id, payload = {}, origin = 'https://edit.chaxus.com') {
      api.handleConverterMessage({ source: frame.contentWindow, origin, data: { type, id, payload } });
    },
  };
}

const flush = () => new Promise(resolve => setImmediate(resolve));

test('转换组件漏发 ready 时，主动状态响应仍可完成完整转换', async () => {
  const h = harness();
  const result = h.convertContractToPdf(new Blob(['synthetic']), '合同.xlsx');
  const frame = h.frames[0];
  frame.emit('load');
  const probe = frame.messages[0];
  assert.equal(probe.type, 'document:get-state');
  h.receive(frame, 'document:state', probe.id, { hasDocument: false });
  await flush();
  const open = frame.messages.find(item => item.type === 'document:open-buffer');
  assert(open);
  h.receive(frame, 'document:opened', open.id);
  await flush();
  const save = frame.messages.find(item => item.type === 'document:save');
  assert.equal(save.payload.targetExt, 'PDF');
  h.receive(frame, 'document:saved', save.id, { file: new Blob(['%PDF-1.7\n' + 'x'.repeat(110)]) });
  const pdf = await result;
  assert.equal(pdf.name, '合同.pdf');
  assert.equal(h.pending(), 0);
  assert.equal(h.timers.size, 0);
  assert.equal(h.frames.length, 1);
  assert.equal(frame.removed, true);
});

test('组件先触发 load 后才监听消息，轮询可重试；其他窗口和来源不能冒充就绪', async () => {
  const h = harness(), ready = h.ensureConverterFrame(), frame = h.frames[0];
  assert.equal(h.ensureConverterFrame(), ready);
  frame.emit('load'); h.tick(1000);
  assert.equal(frame.messages.length, 2);
  const id = frame.messages[0].id;
  h.receive(frame, 'document:state', id, {}, 'https://wrong.test');
  h.receive({ contentWindow: {} }, 'document:ready');
  h.receive(frame, 'document:state', 'wrong-id');
  h.receive(frame, 42);
  assert.equal(frame.dataset.ready, undefined);
  h.receive(frame, 'document:state', id);
  await ready;
  assert.equal(frame.dataset.ready, 'true');
  assert.equal(h.timers.size, 0);
});

test('同一转换会话内可直接使用 ready 通知及已就绪组件', async () => {
  const h = harness(), ready = h.ensureConverterFrame(), frame = h.frames[0];
  h.receive(frame, 'document:ready'); await ready;
  await h.ensureConverterFrame();
  assert.equal(h.frames.length, 1);
  assert.equal(h.timers.size, 0);
});

test('同页面连续生成使用独立组件，旧窗口消息不能完成或中断新转换', async () => {
  const h = harness();
  const firstBytes = '%PDF-1.7\n' + 'first'.repeat(30);
  const first = h.convertContractToPdf(new Blob(['synthetic first']), '第一份.xlsx');
  const old = h.frames[0];
  h.receive(old, 'document:ready'); await flush();
  h.receive(old, 'document:opened', old.messages[0].id); await flush();
  h.receive(old, 'document:saved', old.messages[1].id, { file: new Blob([firstBytes]) });
  assert.equal(await (await first).text(), firstBytes);
  assert.equal(old.removed, true);
  assert.equal(h.pending(), 0);
  assert.equal(h.timers.size, 0);

  let settled = false;
  const secondBytes = '%PDF-1.7\n' + 'second'.repeat(30);
  const second = h.convertContractToPdf(new Blob(['synthetic second']), '第二份.xlsx');
  second.then(() => { settled = true; }, () => { settled = true; });
  const frame = h.frames[1];
  assert.equal(h.frames.length, 2);
  assert.notEqual(frame, old);
  frame.emit('load');
  h.receive(old, 'document:ready');
  h.receive(old, 'document:state', frame.messages[0].id);
  old.emit('error');
  await flush();
  assert.equal(frame.dataset.ready, undefined);
  assert.equal(frame.messages.length, 1);
  assert.equal(settled, false);

  h.receive(frame, 'document:ready'); await flush();
  const open = frame.messages.find(item => item.type === 'document:open-buffer');
  assert(open);
  h.receive(old, 'document:opened', open.id);
  h.receive(old, 'document:error', open.id, { message: '旧转换迟到的错误' });
  await flush();
  assert.equal(h.pending(), 1);
  assert.equal(frame.messages.some(item => item.type === 'document:save'), false);

  h.receive(frame, 'document:opened', open.id); await flush();
  const save = frame.messages.find(item => item.type === 'document:save');
  h.receive(old, 'document:saved', save.id, { file: new Blob([firstBytes]) });
  h.receive(old, 'document:error', save.id, { message: '旧转换迟到的错误' });
  await flush();
  assert.equal(settled, false);
  assert.equal(h.pending(), 1);
  h.receive(frame, 'document:saved', save.id, { file: new Blob([secondBytes]) });
  const pdf = await second;
  assert.equal(pdf.name, '第二份.pdf');
  assert.equal(await pdf.text(), secondBytes);
  assert.equal(frame.removed, true);
  assert.equal(h.pending(), 0);
  assert.equal(h.timers.size, 0);
});

for (const phase of ['open', 'save']) test(`${phase} 组件报错保留原错误并释放整个转换会话`, async () => {
  const h = harness();
  const result = h.convertContractToPdf(new Blob(['synthetic']), '合同.xlsx');
  const failed = assert.rejects(result, { message: 'PDF转换失败：合成字体处理失败' });
  const frame = h.frames[0];
  h.receive(frame, 'document:ready'); await flush();
  if (phase === 'save') {
    h.receive(frame, 'document:opened', frame.messages[0].id); await flush();
  }
  const request = frame.messages.at(-1);
  assert.equal(request.type, phase === 'open' ? 'document:open-buffer' : 'document:save');
  h.receive(frame, 'document:error', request.id, { message: '合成字体处理失败' });
  await failed;
  assert.equal(frame.removed, true);
  assert.equal(h.pending(), 0);
  assert.equal(h.timers.size, 0);
});

test('加载超时移除失效组件，重试忽略旧窗口消息并建立新组件', async () => {
  const h = harness(), failed = assert.rejects(h.ensureConverterFrame(), /加载超时/), old = h.frames[0];
  h.tick(60000); await failed;
  assert(old.removed);
  assert.equal(h.timers.size, 0);
  const ready = h.ensureConverterFrame(), frame = h.frames[1];
  h.receive(old, 'document:ready'); assert.equal(frame.dataset.ready, undefined);
  h.receive(frame, 'document:ready'); await ready;
  assert.equal(frame.dataset.ready, 'true');
});

test('组件加载失败后可重试，不复用已拒绝的等待', async () => {
  const h = harness(), failed = assert.rejects(h.ensureConverterFrame(), /加载失败/);
  h.frames[0].emit('error'); await failed;
  assert(h.frames[0].removed);
  const ready = h.ensureConverterFrame();
  h.receive(h.frames[1], 'document:ready'); await ready;
  assert.equal(h.timers.size, 0);
});

for (const phase of ['open', 'save']) test(`${phase} 超时恢复组件，不再重复等待四分钟`, async () => {
  const h = harness(), failed = assert.rejects(h.convertContractToPdf(new Blob(['synthetic']), '合同.xlsx'), /超时/);
  const frame = h.frames[0]; h.receive(frame, 'document:ready'); await flush();
  if (phase === 'save') {
    h.receive(frame, 'document:opened', frame.messages[0].id); await flush();
  }
  h.tick(240000); await failed;
  assert(frame.removed);
  assert.equal(h.pending(), 0);
  assert.equal(h.timers.size, 0);
  assert.equal(frame.messages.filter(item => item.type === 'document:save').length, phase === 'save' ? 1 : 0);
  const ready = h.ensureConverterFrame();
  h.receive(h.frames[1], 'document:ready'); await ready;
});

test('传给转换组件的文件名规范为纯 ASCII，输出 PDF 保留原中文合同名', async () => {
  const h = harness();
  const longName = '迈康&迈德斯特-2026-12-10-2673779.00-CGDD016136、CGDD016135.xlsx';
  const result = h.convertContractToPdf(new Blob(['synthetic']), longName);
  const frame = h.frames[0];
  h.receive(frame, 'document:ready'); await flush();
  const open = frame.messages.find(item => item.type === 'document:open-buffer');
  assert.equal(open.payload.fileName, 'contract.xlsx');
  h.receive(frame, 'document:opened', open.id); await flush();
  const save = frame.messages.find(item => item.type === 'document:save');
  h.receive(frame, 'document:saved', save.id, { file: new Blob(['%PDF-1.7\n' + 'x'.repeat(110)]) });
  const pdf = await result;
  assert.equal(pdf.name, longName.replace(/\.xlsx$/, '.pdf'));
});

test('首次 document:error 自动销毁旧会话并重建新会话重试成功，硬超时不重复等四分钟', async () => {
  const h = harness();
  const result = h.convertContractWithRetry(new Blob(['synthetic']), '测试合同.xlsx');
  const first = h.frames[0];
  h.receive(first, 'document:ready'); await flush();
  const firstOpen = first.messages.find(item => item.type === 'document:open-buffer');
  h.receive(first, 'document:opened', firstOpen.id); await flush();
  const firstSave = first.messages.find(item => item.type === 'document:save');
  h.receive(first, 'document:error', firstSave.id, { message: '偶发保存异常' });
  await flush();
  assert.equal(first.removed, true);
  h.tick(600);
  await flush();
  assert.equal(h.frames.length, 2);
  const second = h.frames[1];
  h.receive(second, 'document:ready'); await flush();
  const secondOpen = second.messages.find(item => item.type === 'document:open-buffer');
  assert.equal(secondOpen.payload.fileName, 'contract.xlsx');
  h.receive(second, 'document:opened', secondOpen.id); await flush();
  assert.equal(second.messages.some(item => item.type === 'document:save'), false, '重试会话打开后应短暂稳定再保存');
  h.tick(800);
  await flush();
  const secondSave = second.messages.find(item => item.type === 'document:save');
  assert(secondSave);
  h.receive(second, 'document:saved', secondSave.id, { file: new Blob(['%PDF-1.7\n' + 'y'.repeat(120)]) });
  const pdf = await result;
  assert.equal(pdf.name, '测试合同.pdf');
  assert.equal(second.removed, true);
  assert.equal(h.timers.size, 0);

  const timeoutRun = h.convertContractWithRetry(new Blob(['synthetic']), '超时合同.xlsx');
  const failed = assert.rejects(timeoutRun, /生成PDF超时/);
  const third = h.frames[2];
  h.receive(third, 'document:ready'); await flush();
  h.receive(third, 'document:opened', third.messages[0].id); await flush();
  h.tick(240000);
  await failed;
  assert.equal(h.frames.length, 3, '四分钟硬超时不得再开新会话');
});

test('PDF 解析首次失败时第二次自动关闭系统字体回退重试', async () => {
  const h = harness();
  const calls = [];
  const fakePdfJs = {
    getDocument(options) {
      calls.push(options.useSystemFonts);
      if (calls.length === 1) return { promise: Promise.reject(new Error('system font error')), destroy: async () => {} };
      return { promise: Promise.resolve({ numPages: 1 }) };
    },
  };
  const parsed = await h.parsePdfDocument(fakePdfJs, new Uint8Array([1, 2, 3]).buffer);
  assert.deepEqual(calls, [true, false]);
  assert.equal(parsed.document.numPages, 1);
});
