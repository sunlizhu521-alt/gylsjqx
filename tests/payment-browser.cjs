// Start a static server first. PLAYWRIGHT_MODULE / CHROME_PATH can select an existing runtime.
const { chromium } = require(process.env.PLAYWRIGHT_MODULE || 'playwright');
const fs = require('node:fs/promises');
const path = require('node:path');
const os = require('node:os');
const assert = require('node:assert/strict');
const C = require('../payment-core.js');
const NEW_HEADERS = ['序号','供应商全称','开户银行及账号','合同编号','合同总金额','已付金额','本次申请付款金额','应付日期','账期','票据状态','付款事由','对接人'];
const ELEVEN_HEADERS = ['序号','供应商全称','开户银行及账号','合同编号','本次申请付款金额','应付日期','账期','合同金额','票据状态','付款事由','对接人'];
const LEGACY_HEADERS = ['序号', ...C.fields];
const base = (extra = {}) => ({
  申请日期: '2026-09-25', 付款主体: '甲公司', 申请部门: '履约部', 经办人: '测试人', 付款总金额: '',
  供应商全称: '测试供应商有限公司', 开户银行及账号: '收款单位\n测试供应商有限公司\n收款银行名称\n测试银行支行\n收款账号\n0012 3456 7890 1234\n收款银行行号\n123456789012',
  合同编号: '/', 合同总金额: '/', 已付金额: '/', 本次申请付款金额: '2205', 票据状态: '已开票', 付款事由: '货款', 备注: '', ...extra,
});
(async () => {
  const out = process.env.QA_OUTPUT || await fs.mkdtemp(path.join(os.tmpdir(), 'payment-browser-'));
  await fs.mkdir(out, { recursive: true });
  const browser = await chromium.launch({ headless: true, ...(process.env.CHROME_PATH ? { executablePath: process.env.CHROME_PATH } : {}) });
  try {
    const context = await browser.newContext({ viewport: { width: 1440, height: 1000 } });
    const page = await context.newPage();
    await page.clock.setFixedTime(new Date('2026-11-02T02:00:00Z'));
    const errors = []; page.on('pageerror', e => errors.push(e.message));
    const downloadLog = []; page.on('download', d => downloadLog.push(d.suggestedFilename()));
    await page.goto(process.env.QA_URL || 'http://127.0.0.1:8899/');
    assert.equal(await page.title(), '供应链数据清洗');
    assert.match(await page.locator('#toolTitle').innerText(), /付款节奏跟进/);
    await page.locator('[data-tool="payment"]').click();
    await page.locator('#paymentGenerate + #paymentDownloadWord').waitFor();
    assert.equal(await page.locator('#embeddedTools iframe[data-tool="funds"]').isVisible(), false);
    async function upload(rows, options = {}) {
      await page.waitForFunction(() => !document.querySelector('#paymentExcel').disabled);
      const array = await page.evaluate(({ rows, headers, options }) => {
        const ws = XLSX.utils.aoa_to_sheet([headers, ...rows.map(r => headers.map(h => r[h] ?? ''))]);
        if (options.ignoredTotalError) ws[XLSX.utils.encode_cell({r:1,c:headers.indexOf('付款总金额')})] = {t:'e',v:7,f:'1/0'};
        if (options.formulaError) ws.L2 = { t: 'e', v: 15, f: '1/0' };
        const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, ws, '付款明细');
        if (options.date1904) wb.Workbook = {WBProps:{date1904:true}};
        return Array.from(new Uint8Array(XLSX.write(wb, { type: 'array', bookType: options.xls ? 'biff8' : 'xlsx' })));
      }, { rows, headers: ['填写时间', ...C.required.filter(h => !options.noBank || h !== '开户银行及账号'), ...(options.noContact ? [] : ['对接人']), '备注', '付款分类', rows.some(r=>Object.hasOwn(r,'应付日期')) ? '应付日期' : '应付时间', '账期', ...(options.ignoredTotalError ? ['付款总金额'] : [])], options });
      await page.locator('#paymentExcel').setInputFiles({ name: options.xls ? '测试.xls' : '测试.xlsx', mimeType: 'application/octet-stream', buffer: Buffer.from(array) });
      await page.waitForFunction(() => !document.querySelector('[data-reference="detail"]').textContent.includes('正在读取') && document.querySelector('#paymentGroups').textContent.length > 0);
      for (const input of await page.locator('[data-field="计划付款日期"]').all()) {
        assert.equal(await input.inputValue(), '', 'new upload starts with an empty planned payment date');
        if (!options.keepBlank) await input.fill(options.plannedDate || '2026-09-25');
      }
    }
    async function generate() {
      await page.waitForFunction(() => [...document.querySelectorAll('[data-reference]')].every(e => !e.textContent.includes('正在读取')));
      await page.locator('#paymentGenerate').click();
      await page.waitForFunction(() => !document.querySelector('#paymentGenerate').disabled);
    }
    async function save(kind, name, index = 0) {
      assert.equal(await page.locator(`[data-payment-download="${kind}"]:visible`).nth(index).isDisabled(), false);
      const wait = page.waitForEvent('download');
      await page.locator(`[data-payment-download="${kind}"]:visible`).nth(index).click();
      const download = await wait;
      const downloadedOn = await page.evaluate(() => new Date(Date.now() + 8 * 3600000).toISOString().slice(0, 10));
      assert.match(download.suggestedFilename(), new RegExp('^' + downloadedOn + '.+[0-9]+\\.[0-9]{2}\\.' + kind + '$'));
      if (name === 'synthetic-single') assert.equal(download.suggestedFilename(), `2026-11-02甲公司2205.00.${kind}`);
      const p = path.join(out, `${name}.${kind}`); await download.saveAs(p); return p;
    }
    async function downloadPrint(name) {
      const before = downloadLog.length, wait = page.waitForEvent('download');
      await page.locator('#paymentDownloadWord').click();
      const download = await wait;
      assert.equal(download.suggestedFilename(), name);
      const file = path.join(out, name); await download.saveAs(file);
      assert.deepEqual(downloadLog.slice(before), [name], 'one-click downloads exactly one Word file');
      return file;
    }
    async function inspectDetails(file) {
      return page.evaluate(async bytes => {
        const z = await JSZip.loadAsync(new Uint8Array(bytes));
        const d = new DOMParser().parseFromString(await z.file('word/document.xml').async('string'), 'application/xml');
        const ns = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
        const text = e => [...e.getElementsByTagNameNS(ns, 't')].map(t => t.textContent).join('');
        const rows = [...d.getElementsByTagNameNS(ns, 'tbl')[1].getElementsByTagNameNS(ns, 'tr')];
        const approvals = [...d.getElementsByTagNameNS(ns, 'tbl')[2].getElementsByTagNameNS(ns, 'tr')]
          .map(row => text(row.getElementsByTagNameNS(ns, 'tc')[0]).replace(/\s/g, ''));
        return {headers:[...rows[0].getElementsByTagNameNS(ns,'tc')].map(cell=>text(cell).replace(/\s/g,'')), first:[...rows[1].getElementsByTagNameNS(ns,'tc')].map(text), approvals};
      }, [...await fs.readFile(file)]);
    }
    assert.equal(await page.locator('#paymentGenerate + #paymentDownloadWord').count(), 1);
    await upload([base()], {keepBlank:true});
    await generate();
    assert.match(await page.locator('#paymentStatus').innerText(), /已生成/);
    // Reuse the same preview across Beijing midnight. Only the download name changes.
    await page.clock.setFixedTime(new Date('2026-12-20T15:59:59Z'));
    const beforeMidnight = await downloadPrint('12月20日付款申请单-打印.docx');
    const earlierWord = await save('docx', 'before-midnight');
    const earlierPdf = await save('pdf', 'before-midnight');
    await page.clock.setFixedTime(new Date('2026-12-20T16:00:00Z'));
    const blankPrint = await downloadPrint('12月21日付款申请单-打印.docx');
    assert.deepEqual(await fs.readFile(beforeMidnight), await fs.readFile(blankPrint));
    const blankWord = await save('docx', 'blank-planned-date');
    const blankPdf = await save('pdf', 'blank-planned-date');
    assert.deepEqual(await fs.readFile(earlierWord), await fs.readFile(blankWord));
    assert.deepEqual(await fs.readFile(earlierPdf), await fs.readFile(blankPdf));
    await page.clock.setFixedTime(new Date('2026-11-02T02:00:00Z'));
    assert.deepEqual(await fs.readFile(blankPrint), await fs.readFile(blankWord));
    const blankDateText = await page.evaluate(async bytes => {
      const z = await JSZip.loadAsync(new Uint8Array(bytes));
      const d = new DOMParser().parseFromString(await z.file('word/document.xml').async('string'),'application/xml');
      const ns = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
      const cell = d.getElementsByTagNameNS(ns,'tbl')[0].getElementsByTagNameNS(ns,'tr')[2].getElementsByTagNameNS(ns,'tc')[3];
      return [...cell.getElementsByTagNameNS(ns,'t')].map(t=>t.textContent).join('');
    }, [...await fs.readFile(blankWord)]);
    assert.match(blankDateText, /^＿＿＿＿年＿＿月＿＿日付款方式/);
    assert.equal(await page.evaluate(async bytes => (await PDFLib.PDFDocument.load(new Uint8Array(bytes))).getPageCount(), [...await fs.readFile(blankPdf)]), 1);
    await upload([base({合同总金额:'',已付金额:'  ',票据状态:'未开票',应付时间:46328.5,付款分类:'加急 AP00027464（￥175714.10） AP00027463（￥7049.90） AP00027462（￥-89156.00）',备注:'原备注不输出',对接人:'张三'})], {plannedDate:'2026-11-06'});
    await generate();
    assert.match(await page.locator('#paymentStatus').innerText(), /已生成/);
    assert.equal(await page.locator('[data-payment-download="docx"]').isDisabled(), false);
    await upload([base({合同总金额:'',已付金额:'  ',票据状态:'未开票',应付时间:46328.5,付款分类:'加急',备注:'原备注不输出',对接人:'张三'})], {plannedDate:'2026-11-06'});
    const direct = await downloadPrint('11月2日付款申请单-打印.docx');
    assert.match(await page.locator('#paymentStatus').innerText(), /已开始下载合并 Word，共 1 个付款主体/);
    const sample = await save('docx', 'synthetic-single'); await save('pdf', 'synthetic-single');
    assert.deepEqual(await fs.readFile(direct), await fs.readFile(sample), 'one-click and individual Word downloads use the same result');
    const docStats = await page.evaluate(async bytes => {
      const z = await JSZip.loadAsync(new Uint8Array(bytes));
      const d = new DOMParser().parseFromString(await z.file('word/document.xml').async('string'), 'application/xml');
      const ns = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
      const cells = [...d.getElementsByTagNameNS(ns, 'tbl')[1].getElementsByTagNameNS(ns, 'tr')[1].getElementsByTagNameNS(ns, 'tc')].map(c => [...c.getElementsByTagNameNS(ns, 't')].map(t => t.textContent).join(''));
      return { cells, sizes: [...d.getElementsByTagNameNS(ns, 'tbl')[1].getElementsByTagNameNS(ns, 'sz')].filter(e=>e.parentNode.parentNode.localName==='r').map(e=>Number(e.getAttributeNS(ns,'val'))), widths: [...d.getElementsByTagNameNS(ns, 'tbl')[1].getElementsByTagNameNS(ns, 'gridCol')].map(e=>Number(e.getAttributeNS(ns,'w'))), text: [...d.getElementsByTagNameNS(ns, 't')].map(e => e.textContent).join(''), sections: d.getElementsByTagNameNS(ns, 'sectPr').length };
    }, [...await fs.readFile(sample)]);
    assert.equal(docStats.sections, 1);
    assert.deepEqual((await inspectDetails(sample)).headers, NEW_HEADERS);
    assert.equal(docStats.cells[4], '/'); assert.equal(docStats.cells[5], '/'); assert.equal(docStats.cells[6], '2,205.00');
    assert.equal(docStats.cells[7], '2026-11-02'); assert.equal(docStats.cells[8], ''); assert.equal(docStats.cells[9], '已开票');
    assert.equal(docStats.cells[10], '货款');
    assert.ok(docStats.text.includes('2026年11月06日'));
    assert.doesNotMatch(docStats.text, /未开票/);
    assert.ok(!docStats.text.includes('原备注不输出'));
    assert.ok(docStats.sizes.length > 0 && docStats.sizes.every(size => size >= 16 && size <= 18), 'payment details stay between 8 and 9pt');
    assert.equal(docStats.cells[11], '张三');
    assert.ok(!docStats.text.includes('加急'));
    assert.ok(docStats.widths.every(v => v > 0));
    for (const text of ['贰仟贰佰零伍元整', '☑ 采购货款', '☑ 对公转账', '三、审批意见', '四、财务办结记录', '整体付款凭证：详见银行付款单', '0012 3456 7890 1234']) assert.ok(docStats.text.includes(text), text);
    assert.equal((docStats.text.match(/2,205\.00/g) || []).length, 3);
    assert.ok(docStats.text.includes('单位:测试供应商有限公司'));
    assert.ok(docStats.text.includes('账号:0012 3456 7890 1234'));
    assert.ok(!docStats.text.includes('测试银行支行'));
    assert.ok(!docStats.text.includes('123456789012'));
    await page.locator('[data-field="计划付款日期"]').fill('2026-09-26');
    assert.equal(await page.locator('[data-payment-download="docx"]').isDisabled(), true);
    await page.locator('.tool-tab[data-tool="funds"]').click();
    assert.equal(await page.locator('#embeddedTools iframe[data-tool="funds"]').isVisible(), true);
    await page.locator('[data-tool="payment"]').click();
    assert.equal(await page.locator('[data-field="计划付款日期"]').inputValue(), '2026-09-26');
    const changed = await downloadPrint('11月2日付款申请单-打印.docx');
    const changedXml = await page.evaluate(async bytes => (await (await JSZip.loadAsync(new Uint8Array(bytes))).file('word/document.xml').async('string')), [...await fs.readFile(changed)]);
    assert.ok(changedXml.includes('2026年09月26日'), 'one-click regenerates after editing and switching tools');
    await upload([base({应付时间:44866.5,付款分类:'正常付款',对接人:'张三',备注:'原备注不输出',合同总金额:0,已付金额:0})], {date1904:true});
    const detailCells = await page.locator('#paymentGroups tbody tr').first().locator('td').allTextContents();
    assert.equal(detailCells[4], '0'); assert.equal(detailCells[5], '0'); assert.equal(detailCells[7], '2026-11-02');
    assert.equal(detailCells[10], '货款'); assert.equal(detailCells[11], '张三');
    await upload([base({对接人:'',付款事由:'  原始事由，12月1日前付款\n第二行  ',应付日期:'2026-12-25'})]); await generate();
    const blankContact = await inspectDetails(await save('docx','blank-contact'));
    assert.equal(blankContact.first[11], '', 'an existing blank contact column must not fall back');
    assert.equal(blankContact.first[10], '  原始事由，12月1日前付款第二行  ', 'only original reason text reaches the document');
    await upload([base({对接人:'忽略',经办人:'王五'})], {noContact:true}); await generate();
    const fallbackContact = await inspectDetails(await save('docx','fallback-contact'));
    assert.equal(fallbackContact.first[11], '王五', 'missing contact column uses handler');
    await upload([base({应付日期:46328.5,账期:''})]);
    assert.deepEqual((await page.locator('#paymentGroups thead tr').first().locator('th').allTextContents()).slice(0,12), ['源行',...NEW_HEADERS.slice(1)], 'preview keeps the twelve-column template headings');
    assert.equal((await page.locator('#paymentGroups tbody tr').first().locator('td').allTextContents())[7], '2026-11-02', 'Excel date serials in the new due-date column stay dates');
    await upload([base({应付日期:'2026/12/25',账期:0,合同总金额:'98765.43',已付金额:'123.45',本次申请付款金额:'456.78'})]); await generate();
    const mapped = await inspectDetails(await save('docx', 'new-template-mapping'));
    assert.deepEqual(mapped.headers, NEW_HEADERS);
    assert.deepEqual(mapped.first.slice(4,10), ['98765.43','123.45','456.78','2026-12-25','0','已开票'], 'new date and account period cannot shift or replace paid/contract amounts');
    const elevenBytes = await fs.readFile(path.join(__dirname,'fixtures/payment-template-11-columns.docx'));
    await page.locator('#paymentTemplate').setInputFiles({name:'自定义十一列模板.docx',mimeType:'application/octet-stream',buffer:elevenBytes});
    await page.waitForFunction(()=>document.querySelector('#paymentStatus').textContent.includes('模板结构检查通过'));
    await generate();
    const eleven = await inspectDetails(await save('docx','custom-eleven-columns')); await save('pdf','custom-eleven-columns');
    assert.deepEqual(eleven.headers,ELEVEN_HEADERS);
    assert.deepEqual(eleven.first.slice(4,9),['456.78','2026-12-25','0','98765.43','已开票']);
    assert.ok(!eleven.first.includes('123.45'),'eleven-column custom template intentionally omits paid amount');
    // Reproduce the four-signature template without checking a private Word file into the repo.
    const fourRows = await page.evaluate(async bytes => {
      const z = await JSZip.loadAsync(new Uint8Array(bytes));
      const d = new DOMParser().parseFromString(await z.file('word/document.xml').async('string'), 'application/xml');
      const ns = d.documentElement.namespaceURI;
      const first = d.getElementsByTagNameNS(ns, 'tbl')[2].getElementsByTagNameNS(ns, 'tr')[0];
      const assistant = first.cloneNode(true);
      const label = assistant.getElementsByTagNameNS(ns, 'tc')[0].getElementsByTagNameNS(ns, 't');
      [...label].forEach((t, i) => t.textContent = i ? '' : '董事长助理审核');
      first.after(assistant);
      z.file('word/document.xml', new XMLSerializer().serializeToString(d));
      return Array.from(await z.generateAsync({type:'uint8array'}));
    }, [...elevenBytes]);
    await page.locator('#paymentTemplate').setInputFiles({name:'四行审批.docx',mimeType:'application/octet-stream',buffer:Buffer.from(fourRows)});
    await page.waitForFunction(()=>document.querySelector('#paymentStatus').textContent.includes('模板结构检查通过'));
    await generate();
    const four = await inspectDetails(await save('docx','four-approvals'));
    await save('pdf','four-approvals');
    assert.deepEqual(four.approvals,[eleven.approvals[0],'董事长助理审核',...eleven.approvals.slice(1)]);
    assert.deepEqual(four.headers,eleven.headers);
    assert.deepEqual(four.first,eleven.first);
    await page.locator('#paymentResetTemplate').click();
    await page.waitForFunction(()=>document.querySelector('#paymentStatus').textContent.includes('模板结构检查通过'));
    await upload([base({应付时间:'日期不明确'})]);
    assert.match(await page.locator('#paymentGroups').innerText(), /应付时间.*请核对付款期限/);
    await upload([base({ 本次申请付款金额: '' })]);
    const beforeInvalid = downloadLog.length;
    await page.locator('#paymentDownloadWord').click();
    assert.match(await page.locator('#paymentStatus').innerText(), /请先上传并修正付款明细/);
    assert.equal(downloadLog.length, beforeInvalid, 'invalid input cannot download previous files');
    assert.match(await page.locator('#paymentGroups').innerText(), /第 2 行/);
    assert.equal(await page.locator('[data-payment-download="docx"]').isDisabled(), true);
    await upload([base({ 付款主体: '' })]);
    assert.match(await page.locator('#paymentGroups').innerText(), /缺少付款主体/);
    await upload([base(), base({ 经办人: '另一人' })]); await generate();
    assert.match(await page.locator('#paymentStatus').innerText(), /请填写经办人/);
    await page.locator('[data-field="经办人"]').fill('核实人'); await generate();
    assert.match(await page.locator('#paymentStatus').innerText(), /已生成/);
    await upload([base({ 付款总金额: '0' })]); await generate();
    assert.equal(await page.locator('[data-confirm]').count(), 0);
    assert.doesNotMatch(await page.locator('#paymentGroups').innerText(), /行付款总金额/);
    assert.match(await page.locator('#paymentStatus').innerText(), /已生成/);
    await upload([base({本次申请付款金额:0,对接人:'ZERO-OMIT'}),base({本次申请付款金额:'0.01',对接人:'KEEP-ONE',开户银行及账号:'未知银行原文'}),base({本次申请付款金额:'2.20',对接人:'KEEP-TWO'})]); await generate();
    assert.doesNotMatch(await page.locator('#paymentGroups').innerText(), /银行信息无法明确识别|ZERO-OMIT/);
    assert.match(await page.locator('#paymentGroups').innerText(), /2 笔/);
    const filtered = await save('docx','zero-filtered'); await save('pdf','zero-filtered');
    const filteredText = await page.evaluate(async bytes => (await (await JSZip.loadAsync(new Uint8Array(bytes))).file('word/document.xml').async('string')), [...await fs.readFile(filtered)]);
    assert.ok(!filteredText.includes('ZERO-OMIT'));assert.ok(filteredText.includes('KEEP-ONE'));assert.ok(filteredText.includes('KEEP-TWO'));assert.ok(filteredText.includes('未知银行原文'));
    await upload([base({本次申请付款金额:0})]); await generate();
    assert.match(await page.locator('#paymentGroups').innerText(), /均为 0/);
    assert.equal(await page.locator('[data-payment-download="docx"]').isDisabled(), true);
    await upload([base()]); await generate();
    // Template replacement changes preserved approval content, never payment constants.
    const legacyBytes = [...await fs.readFile(path.join(__dirname, 'fixtures/payment-template-legacy.docx'))];
    const custom = await page.evaluate(async bytes => {
      const z = await JSZip.loadAsync(new Uint8Array(bytes));
      z.file('word/document.xml', (await z.file('word/document.xml').async('string')).replace('部门负责人审核', '部门主管审核'));
      return Array.from(await z.generateAsync({ type: 'uint8array' }));
    }, legacyBytes);
    await page.locator('#paymentTemplate').setInputFiles({ name: '自定义模板.docx', mimeType: 'application/octet-stream', buffer: Buffer.from(custom) });
    await page.waitForFunction(() => document.querySelector('#paymentStatus').textContent.includes('模板结构检查通过'));
    await generate();
    const customPath = await save('docx', 'custom');
    assert.deepEqual((await inspectDetails(customPath)).headers, LEGACY_HEADERS, 'old ten-column templates remain usable');
    assert.equal(await page.evaluate(async bytes => (await (await JSZip.loadAsync(new Uint8Array(bytes))).file('word/document.xml').async('string')).includes('部门主管审核'), [...await fs.readFile(customPath)]), true);
    await page.locator('#paymentTemplate').setInputFiles({ name: '损坏模板.docx', mimeType: 'application/octet-stream', buffer: Buffer.from('broken') });
    await page.waitForFunction(() => document.querySelector('#paymentStatus').classList.contains('payment-error'));
    assert.equal(await page.locator('[data-payment-download="docx"]').isDisabled(), true);
    await generate();
    assert.match(await page.locator('#paymentStatus').innerText(), /无法读取 Word 模板/);
    await page.locator('#paymentResetTemplate').click();
    await page.waitForFunction(() => document.querySelector('#paymentStatus').textContent.includes('模板结构检查通过'));
    await upload([base()], { xls: true }); await generate();
    assert.match(await page.locator('#paymentStatus').innerText(), /已生成/);
    await upload([base()], { formulaError: true });
    assert.match(await page.locator('#paymentGroups').innerText(), /公式错误/);
    await upload([base()], { ignoredTotalError: true }); await generate();
    assert.match(await page.locator('#paymentStatus').innerText(), /已生成/);
    // Directory enrichment, timestamps, explicit account conflict handling.
    assert.match(await page.locator('label.payment-upload').nth(1).innerText(), /付款申请模板/);
    assert.doesNotMatch(await page.locator('[data-reference="template"]').innerText(), /未引用|正在读取/);
    const templateTime = await page.locator('[data-reference="template"]').innerText();
    async function uploadDirectory(rows, headers = ['供应商全称', '收款账号', '收款银行名称']) {
      const bytes = await page.evaluate(({rows,headers}) => {
        const book = XLSX.utils.book_new();
        XLSX.utils.book_append_sheet(book, XLSX.utils.aoa_to_sheet([headers,...rows.map(r => headers[2] === '收款银行名称' && r.length === 2 ? [...r, '测试银行支行'] : r)]), '名录');
        return Array.from(new Uint8Array(XLSX.write(book,{type:'array',bookType:'xlsx'})));
      }, {rows,headers});
      await page.locator('#paymentDirectory').setInputFiles({name:'供应商名录.xlsx',mimeType:'application/octet-stream',buffer:Buffer.from(bytes)});
      await page.waitForFunction(()=>!document.querySelector('[data-reference="directory"]').textContent.includes('正在读取'));
    }
    await upload([base({'开户银行及账号':''})]);
    await uploadDirectory([['测试供应商有限公司','0099  0011','测试银行支行','名录另一付款主体']],['供应商全称','收款账号','收款银行名称','付款主体']);
    assert.doesNotMatch(await page.locator('[data-reference="detail"]').innerText(), /未引用|正在读取/);
    assert.doesNotMatch(await page.locator('[data-reference="directory"]').innerText(), /未引用|正在读取/);
    const directoryTime = await page.locator('[data-reference="directory"]').innerText();
    await generate(); assert.match(await page.locator('#paymentStatus').innerText(), /已生成/);
    const directoryDoc = await save('docx', 'directory'); await save('pdf','directory');
    const directoryXml = await page.evaluate(async bytes => (await (await JSZip.loadAsync(new Uint8Array(bytes))).file('word/document.xml').async('string')), [...await fs.readFile(directoryDoc)]);
    assert.ok(directoryXml.includes('卡号:0099  0011'));
    await page.screenshot({path:path.join(out,'directory-desktop.png'),fullPage:false});
    await page.setViewportSize({width:390,height:844});
    await page.locator('#paymentDirectorySettings').scrollIntoViewIfNeeded();
    assert.equal(await page.evaluate(()=>document.documentElement.scrollWidth <= window.innerWidth + 1),true);
    await page.screenshot({path:path.join(out,'directory-mobile.png'),fullPage:false});
    await page.setViewportSize({width:1440,height:1000});
    await page.locator('.tool-tab[data-tool="funds"]').click(); await page.locator('[data-tool="payment"]').click();
    assert.equal(await page.locator('[data-reference="directory"]').innerText(), directoryTime);
    assert.equal(await page.locator('[data-reference="template"]').innerText(), templateTime);
    await upload([base()]); await generate();
    assert.match(await page.locator('#paymentStatus').innerText(), /银行信息差异/);
    await page.locator('[data-bank-confirm]').check(); await generate();
    assert.match(await page.locator('#paymentStatus').innerText(), /已生成/);
    await page.locator('#paymentBankPolicy').selectOption('fill'); await generate();
    assert.match(await page.locator('#paymentStatus').innerText(), /已生成/);
    assert.equal(await page.locator('[data-bank-confirm]').count(),0);
    await page.locator('#paymentBankPolicy').selectOption('directory');
    await uploadDirectory([['测试供应商有限公司','111'],['测试供应商有限公司','222']]);
    assert.match(await page.locator('#paymentGroups').innerText(), /不同的收款单位或账号/);
    assert.equal(await page.locator('[data-payment-download="docx"]').isDisabled(),true);
    await uploadDirectory([['其他供应商','222']]);
    assert.match(await page.locator('#paymentGroups').innerText(), /未匹配，沿用/);
    await upload([base({'开户银行及账号':''})]);
    assert.match(await page.locator('#paymentGroups').innerText(), /未匹配且付款明细银行信息为空/);
    await uploadDirectory([['测试供应商有限公司','000123','收款公司']],['公司名称','收款账号','收款银行']);
    await page.locator('[data-directory-field="supplier"]').selectOption('公司名称');
    await generate(); assert.match(await page.locator('#paymentStatus').innerText(), /已生成/);
    await upload([base()],{noBank:true}); await generate();
    assert.match(await page.locator('#paymentStatus').innerText(),/已生成/);
    await uploadDirectory([['测试供应商有限公司',27300476042050000]]);
    assert.match(await page.locator('#paymentGroups').innerText(),/精度/);
    await page.locator('#paymentDirectory').setInputFiles({name:'错误.xlsx',mimeType:'application/octet-stream',buffer:Buffer.from([0,1,2,3])});
    await page.waitForFunction(()=>!document.querySelector('[data-reference="directory"]').textContent.includes('正在读取'));
    assert.equal(await page.locator('[data-payment-download="docx"]').isDisabled(),true);
    await page.locator('#paymentClearDirectory').click();
    assert.match(await page.locator('[data-reference="directory"]').innerText(), /未引用/);
    assert.equal(await page.locator('[data-payment-download="docx"]').isDisabled(),true);
    const stress = [base({ 付款主体: '单笔主体' }), ...Array.from({ length: 30 }, (_, i) => base({ 付款主体: '多笔主体', 备注: `记录${i+1}`, 本次申请付款金额: '0.01' })), ...Array.from({ length: 45 }, (_, i) => base({ 付款主体: '短明细主体', 开户银行及账号: '测试银行 0012 3456', 本次申请付款金额: '1.10', 备注: `记录${i+1}` }))];
    await upload(stress); await generate();
    const subjectPageCounts = await page.locator('#paymentPages .payment-preview').evaluateAll(cards => cards.map(card => card.querySelectorAll('canvas').length));
    const totalPages = subjectPageCounts.reduce((sum, count) => sum + count, 0);
    assert.equal(subjectPageCounts.length, 3); assert.equal(subjectPageCounts[0], 1);
    assert.ok(subjectPageCounts[1] > 1 && subjectPageCounts[2] > 1, 'crowded subjects paginate without shrinking details below 8pt');
    assert.match(await page.locator('#paymentStatus').innerText(), new RegExp(`已生成 ${totalPages} 页，共 3 个付款主体`));
    assert.match(await page.locator('#paymentPages').innerText(), /已自动分页/);
    await save('docx', 'stress'); const pdfPath = await save('pdf', 'stress');
    assert.equal(await page.locator('[data-payment-download="pdf"]:visible').count(), 3);
    for (let i = 1; i < 3; i++) {
      await save('docx', `stress-${i}`, i);
      const file = await save('pdf', `stress-${i}`, i);
      assert.equal(await page.evaluate(async bytes => (await PDFLib.PDFDocument.load(new Uint8Array(bytes))).getPageCount(), [...await fs.readFile(file)]), subjectPageCounts[i]);
    }
    const combined = await downloadPrint('11月2日付款申请单-打印.docx');
    const filesToCompare = [combined, ...['stress.docx','stress-1.docx','stress-2.docx'].map(f => path.join(out, f))];
    const combinedStats = await page.evaluate(async files => {
      const ns = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
      return Promise.all(files.map(async bytes => {
        const z = await JSZip.loadAsync(new Uint8Array(bytes));
        const d = new DOMParser().parseFromString(await z.file('word/document.xml').async('string'), 'application/xml');
        const tables = [...d.getElementsByTagNameNS(ns, 'tbl')].map(t => ({text:t.textContent, rows:t.getElementsByTagNameNS(ns, 'tr').length, widths:[...t.getElementsByTagNameNS(ns, 'gridCol')].map(e => e.getAttributeNS(ns,'w'))}));
        return {tables, sections:d.getElementsByTagNameNS(ns, 'sectPr').length, landscape:[...d.getElementsByTagNameNS(ns, 'pgSz')].every(p => p.getAttributeNS(ns,'orient') === 'landscape'), rowMarginOverrides:[...d.getElementsByTagNameNS(ns, 'tblPrEx')].reduce((n,p) => n + p.getElementsByTagNameNS(ns, 'tblCellMar').length, 0)};
      }));
    }, await Promise.all(filesToCompare.map(async file => [...await fs.readFile(file)])));
    assert.equal(combinedStats[0].sections, totalPages); assert.equal(combinedStats[0].landscape, true);
    assert.deepEqual(combinedStats.slice(1).map(s => s.sections), subjectPageCounts);
    assert.ok(combinedStats.every(s => s.rowMarginOverrides === 0), 'template row padding cannot override the measured table padding');
    assert.deepEqual(combinedStats[0].tables, combinedStats.slice(1).flatMap(s => s.tables), 'merged Word preserves all details, bank data, approvals and widths in subject order');
    await page.locator('[data-field="计划付款日期"]').nth(2).fill('');
    await downloadPrint('11月2日付款申请单-打印.docx');
    await save('docx', 'mixed-blank-date-subject', 2);
    await save('pdf', 'mixed-blank-date-subject', 2);
    await page.locator('[data-field="计划付款日期"]').nth(2).fill('2026-09-25'); await generate();
    const pageCount = await page.evaluate(async bytes => (await PDFLib.PDFDocument.load(new Uint8Array(bytes))).getPageCount(), [...await fs.readFile(pdfPath)]);
    assert.equal(pageCount, 1);
    await page.screenshot({ path: path.join(out, 'desktop.png'), fullPage: false });
    await page.setViewportSize({ width: 390, height: 844 });
    assert.equal(await page.evaluate(() => document.documentElement.scrollWidth <= window.innerWidth + 1), true);
    await page.locator('#paymentGroups').scrollIntoViewIfNeeded();
    await page.screenshot({ path: path.join(out, 'mobile.png'), fullPage: false });
    if (process.env.QA_DIRECTORY_FILE) {
      await page.setViewportSize({width:1440,height:1000});
      await page.locator('#paymentDirectory').setInputFiles(process.env.QA_DIRECTORY_FILE);
      await page.waitForFunction(()=>!document.querySelector('[data-reference="directory"]').textContent.includes('正在读取'));
      await upload([base({付款主体:'浙江迈德斯特医疗器械科技有限公司',供应商全称:'浙江耐心医疗器械有限公司',开户银行及账号:''})]);
      await generate();
      assert.match(await page.locator('#paymentStatus').innerText(), /已生成 1 页/);
      const doc = await save('docx','actual-directory'); await save('pdf','actual-directory');
      const xml = await page.evaluate(async bytes => (await (await JSZip.loadAsync(new Uint8Array(bytes))).file('word/document.xml').async('string')), [...await fs.readFile(doc)]);
      assert.ok(xml.includes('迈德斯特付款申请单'));
      assert.ok(xml.includes('银行名称:农业银行永康市支行'));
      assert.ok(xml.includes('卡号:19627201040060557'));
      assert.ok(!xml.includes('103338262728'));
      await upload([base({付款主体:'迈德斯特',供应商全称:'浙江耐心医疗器械有限公司',开户银行及账号:''})]);
      await generate(); assert.match(await page.locator('#paymentStatus').innerText(), /已生成 1 页/);
      await page.locator('#paymentPages').scrollIntoViewIfNeeded();
      await page.screenshot({path:path.join(out,'actual-directory.png'),fullPage:false});
    }
    await upload([base({'开户银行及账号':'',应付日期:'2026-12-25',账期:'45天',合同总金额:'98765.43',已付金额:'123.45',本次申请付款金额:'456.78'})]);
    await uploadDirectory([['测试供应商有限公司','0011 2233']]);
    await page.locator('#paymentTemplate').setInputFiles({ name: '缓存模板.docx', mimeType: 'application/octet-stream', buffer: Buffer.from(custom) });
    await page.waitForFunction(() => !document.querySelector('[data-reference="template"]').textContent.includes('正在读取'));
    // Wait for all queued IndexedDB writes, then restore in a fresh document.
    const savedNames = await page.evaluate(async () => {
      const records = await Promise.all(['detail','template','directory'].map(k => PaymentCache.get(k)));
      return records.map(r => ({name:r.name,time:r.time}));
    });
    await page.clock.setFixedTime(new Date('2026-11-09T02:00:00Z'));
    await page.reload(); await page.locator('[data-tool="payment"]').click();
    await page.waitForFunction(() => !document.querySelector('#paymentExcel').disabled);
    assert.equal(await page.locator('[data-field="计划付款日期"]').inputValue(), '', 'restored source files do not assign a planned date');
    for (const [i,kind] of ['detail','template','directory'].entries()) assert.equal(await page.locator(`[data-reference="${kind}"]`).innerText(), '引用时间：'+savedNames[i].time);
    assert.match(await page.locator('label.payment-upload').nth(1).innerText(), /缓存模板.docx/);
    await page.locator('[data-field="计划付款日期"]').fill('2026-09-25'); await generate();
    assert.match(await page.locator('#paymentStatus').innerText(), /已生成/);
    const restored = await save('docx','cache-restored');
    const restoredDetails = await inspectDetails(restored);
    assert.deepEqual(restoredDetails.headers, LEGACY_HEADERS, 'cached old template preserves its column order');
    assert.deepEqual(restoredDetails.first.slice(4,7), ['98765.43','123.45','456.78']);
    const restoredXml = await page.evaluate(async bytes => (await (await JSZip.loadAsync(new Uint8Array(bytes))).file('word/document.xml').async('string')), [...await fs.readFile(restored)]);
    assert.ok(restoredXml.includes('部门主管审核')); assert.ok(restoredXml.includes('卡号:0011 2233'));
    const fresh = await page.context().newPage();
    await fresh.route('https://cdn.jsdelivr.net/**', route => route.fulfill({status:200,contentType:'text/javascript',body:''}));
    await fresh.goto(process.env.QA_URL || 'http://127.0.0.1:8899/'); await fresh.locator('[data-tool="payment"]').click();
    await fresh.waitForFunction(() => !document.querySelector('#paymentExcel').disabled);
    assert.match(await fresh.locator('#paymentGroups').innerText(), /甲公司/); await fresh.close();
    await page.locator('#paymentClearDirectory').click();
    assert.equal(await page.evaluate(async()=>!!(await PaymentCache.get('directory'))),false);
    await page.locator('#paymentResetTemplate').click();
    await page.waitForFunction(() => !document.querySelector('[data-reference="template"]').textContent.includes('正在读取'));
    assert.equal(await page.evaluate(async()=>!!(await PaymentCache.get('template')).blob),false);
    await upload([base({应付日期:'2026-12-25',账期:'45天',合同总金额:'98765.43',已付金额:'123.45',本次申请付款金额:'456.78'})]); await generate();
    const resetDetails = await inspectDetails(await save('docx','reset-new-builtin'));
    assert.deepEqual(resetDetails.headers, NEW_HEADERS, 'reset replaces cached old template with latest built-in template');
    assert.deepEqual(resetDetails.first.slice(4,10), ['98765.43','123.45','456.78','2026-12-25','45天','已开票']);
    await page.locator('#paymentClearCache').click();
    await page.waitForFunction(() => !document.querySelector('#paymentExcel').disabled);
    assert.equal(await page.evaluate(async()=>!!(await PaymentCache.get('detail'))),false);
    await page.reload(); await page.locator('[data-tool="payment"]').click();
    await page.waitForFunction(() => !document.querySelector('#paymentExcel').disabled);
    assert.match(await page.locator('[data-reference="detail"]').innerText(), /未引用/);
    assert.match(await page.locator('[data-reference="directory"]').innerText(), /未引用/);
    // Failure to persist must be visible and must not break the current upload.
    await page.evaluate(() => { PaymentCache.put = async()=>{throw new Error('quota');}; });
    await upload([base()]); await generate();
    assert.match(await page.locator('#paymentCacheMessage').innerText(), /未能保存/);
    assert.match(await page.locator('#paymentStatus').innerText(), /已生成/);
    await page.screenshot({path:path.join(out,'cache-desktop.png'),fullPage:false});
    assert.deepEqual(errors, []);
    console.log(JSON.stringify({ status: 'PASS', scenarios: ['identity', 'single/export/uppercase', 'new-twelve-column-template', 'due-date-and-zero-term', 'eleven-column-custom-template', 'legacy-ten-column-template', 'legacy-cache-restore-and-builtin-reset', 'stale-download', 'switch-state', 'invalid-amount', 'missing-subject', 'conflict', 'total-confirmation', 'custom-template', 'invalid-template', 'xls', 'formula-error', 'directory-match/export', 'three-reference-times', 'directory-conflict', 'directory-duplicate', 'directory-unmatched', 'directory-mapping', 'directory-fill-only', 'optional-bank-column', 'directory-precision', 'directory-failed-upload', 'directory-removal', 'three-subjects', '30-long-rows', '45-short-rows', 'mobile', 'console'], output: out }, null, 2));
  } finally { await browser.close(); }
})().catch(e => { console.error(e); process.exitCode = 1; });
