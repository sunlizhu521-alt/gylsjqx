const assert = require('node:assert/strict');
const fs = require('node:fs/promises');
const { chromium } = require(process.env.PLAYWRIGHT_MODULE || 'playwright');
const X = require('../vendor/xlsx.full.min.js');
const C = require('../funds-core.js');

// Only synthetic suppliers and files are used, including when QA_URL is the live site.
const FILE_IDS = { ledger: 'ledgerFile', applications: 'applicationsFile', negotiated: 'negotiatedFile', oa: 'oaFile' };
const MIME = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
const MARKER = 'N("GYLSJQX_FUNDS_APPLIED_V1")=0';
const SHEET = '10月谈判付款批次';
const batchNote = '批次（付款节奏跟进）：共2批，第1批\n申请日期（付款节奏跟进）：2026年10月27日\nOA备注时间（付款节奏跟进）：未记录\n付款时间（付款节奏跟进）：未记录';
const uncertainBatchNote = batchNote.replace('2026年10月27日','2026年10月27日（批次归属待核对）');
const ledgerHeaders = ['登记月份', '供应商名称', '付款主体', '对公付款0A流程号', '开票时间', '开票金额', '摘要', '申请付款金额', '应付款时间', '单据号【财务应付单】', 'OA合同编号', '合同总金额', '已付金额', '是否结清', '剩余金额', '是否谈判付款', '是否提交付款申请单'];
const negotiatedHeaders = ['供应商名称', '付款主体', '对公付款0A流程号', '申请付款金额', '已付金额', '剩余付款金额', '是否结清', '应付款时间', '单据号【财务应付单】', '备注', '谈判明细', '分批总金额', '核对', '与张培培沟通记录', '申请人', '当前节点', '未操作者', '流程状态', '流程编号', '是否提交付款申请单', 46321, 46328, '是否谈判分批'];
const records = [
  { supplier: '唯一分批合成供应商', id: 'MDST-DGFK20261027001', amount: 100, paid: 10, type: '谈判付款', plan: [40, 60] },
  { supplier: '同额分批合成供应商', id: 'MDST-DGFK20261027002', amount: 80, paid: 0, type: '谈判付款', plan: [40, 40] },
  { supplier: '正常已申请合成供应商', id: 'MDST-DGFK20261027003', amount: 123.45, paid: 23.45, type: '正常付款' },
  { supplier: '正常已申请合成供应商', id: 'MDST-DGFK20261027004', amount: 123.45, paid: 0, type: '正常付款' }
];
const write = book => Buffer.from(X.write(book, { type: 'buffer', bookType: 'xlsx' }));
const sheetBook = (name, rows) => { const b = X.utils.book_new(); X.utils.book_append_sheet(b, X.utils.aoa_to_sheet(rows), name); return b; };

function fixture({ removeFirstApplication = false } = {}) {
  const ledger = X.utils.book_new();
  for (const person of C.PEOPLE) {
    const rows = [ledgerHeaders];
    if (person === '李奇') for (const [i, r] of records.entries()) rows.push([46300, r.supplier, '迈德斯特', r.id, 46300, r.amount, '合成货款', r.amount, 46328, 'AP2026102700' + i, 'HT-SYN-' + i, r.amount, r.paid, '否', r.amount - r.paid, r.type === '谈判付款' ? '是' : '否', '未申请']);
    const sheet = X.utils.aoa_to_sheet(rows);
    if (person === '孙立柱') sheet.E1.v = '对账时间';
    for (let row = 2; row <= rows.length; row++) for (const col of ['A', 'E', 'I']) sheet[col + row].z = 'yyyy"年"m"月"d"日"';
    X.utils.book_append_sheet(ledger, sheet, '对账明细-' + person);
  }
  const negotiated = sheetBook(SHEET, [negotiatedHeaders, ...records.slice(0, 2).map((r, i) => [r.supplier, '迈德斯特', r.id, r.amount, r.paid, r.amount - r.paid, '否', 46328, 'AP2026102700' + i, '保留人工备注', '1、10月26日-' + r.plan[0] + '\n2、11月2日-' + r.plan[1], r.amount, '一致', '保留沟通记录', '李奇', '财务审核', '合成审核人', '未归档', r.id, '未提交', ...r.plan, '是'])]);
  const plan = negotiated.Sheets[SHEET];
  for (const col of ['U', 'V']) plan[col + '1'].z = 'yyyy"年"m"月"d"日"';
  for (const row of [2, 3]) {
    plan['F' + row] = { t: 'n', v: records[row - 2].amount - records[row - 2].paid, f: 'D' + row + '-E' + row, z: '#,##0.00' };
    plan['L' + row] = { t: 'n', v: records[row - 2].amount, f: 'SUM(U' + row + ':V' + row + ')', z: '#,##0.00' };
    plan['H' + row].z = 'yyyy"年"m"月"d"日"';
  }
  const applications = [['申请日期', '供应商全称', '付款主体', '流程编码', '本次申请付款金额', '付款分类']];
  records.slice(0, 3).forEach((r, i) => { if (!removeFirstApplication || i !== 0) applications.push(['2026-10-27', r.supplier, '迈德斯特', r.id, r.plan ? 40 : r.amount, r.type]); });
  const oa = [['流程编号', '当前节点', '未操作者', '流程状态', '申请人', '收款单位', '付款金额'], ...records.map(r => [r.id, r.id===records[3].id?'复核':'财务审核', '合成审核人', '未归档', r.id===records[3].id?'徐英':'李奇', r.supplier, r.amount])];
  return { ledger: write(ledger), negotiated: write(negotiated), applications: write(sheetBook('付款申请汇总', applications)), oa: write(sheetBook('Sheet0', oa)) };
}

(async () => {
  const base = process.env.QA_URL || 'http://127.0.0.1:8940/';
  const browser = await chromium.launch({ headless: true, executablePath: process.env.CHROME_PATH || '/Applications/Google Chrome.app/Contents/MacOS/Google Chrome' });
  try {
    const page = await browser.newPage({ viewport: { width: 1440, height: 1000 } }), errors = [];
    page.on('pageerror', error => errors.push(error.message));
    await page.clock.setFixedTime(new Date('2026-10-27T01:00:00Z'));
    await page.goto(base, { waitUntil: 'networkidle' });
    const homepage = page.url();
    await page.locator('.tool-tab[data-tool="funds"]').click();
    assert.equal(page.url(), homepage);
    const frame = page.frameLocator('iframe[data-tool="funds"]');
    await frame.locator('#ledgerFile').waitFor();
    const data = fixture();
    async function upload(key, bytes = data[key]) {
      await frame.locator('#' + FILE_IDS[key] + ':not([disabled])').waitFor();
      await frame.locator('#' + FILE_IDS[key]).setInputFiles({ name: key + '.xlsx', mimeType: MIME, buffer: bytes });
    }
    for (const key of ['ledger', 'applications', 'oa', 'negotiated']) await upload(key);
    await frame.locator('#analyze:not([disabled])').waitFor();

    async function snapshot() {
      return frame.locator('body').evaluate(() => Object.fromEntries(['negotiatedPreview', 'normalPreview', 'reviewPreview'].map(id => [id, {
        headers: [...document.querySelectorAll('#' + id + ' th')].map(cell => ({ text: cell.textContent, applied: !!cell.closest('.funds-applied,.funds-requested') })),
        rows: [...document.querySelectorAll('#' + id + ' tbody tr')].map(row => [...row.cells].map(cell => ({ text: cell.textContent, title:cell.title, applied: !!cell.closest('.funds-applied,.funds-requested'), hidden: cell.hidden, color: getComputedStyle(cell.closest('.funds-applied,.funds-requested') || cell).backgroundColor })))
      }])));
    }
    function checkPreview(actual, highlighted) {
      for (const preview of Object.values(actual)) assert(preview.headers.every(cell => !cell.applied), '表头不标红');
      const n = actual.negotiatedPreview, normal = actual.normalPreview;
      const firstDate = n.headers.findIndex(h => h.text === '2026年10月26日'), secondDate = n.headers.findIndex(h => h.text === '2026年11月2日');
      assert(firstDate >= 0 && secondDate >= 0, '批次日期表头完整');
      assert.equal(n.rows.length, 2); assert.equal(normal.rows.length, 2);
      assert.deepEqual(normal.rows.map(row=>row[normal.headers.findIndex(h=>h.text==='流程编号')].text),[records[2].id,records[3].id]);
      assert.deepEqual(normal.rows.map(row=>row[normal.headers.findIndex(h=>h.text==='当前节点')].text),['财务审核','复核']);
      assert.deepEqual(normal.rows.map(row=>row[normal.headers.findIndex(h=>h.text==='申请人')].text),['李奇','徐英']);
      assert.equal(n.rows[0][firstDate].applied, highlighted);
      assert.equal(n.rows[0][firstDate].title,batchNote);
      const applicationDate=normal.headers.findIndex(h=>h.text==='申请日期');assert.equal(applicationDate,normal.headers.findIndex(h=>h.text==='是否提交付款申请单')+1);assert.equal(normal.rows[0][applicationDate].text,'2026年10月27日');assert.equal(normal.rows[1][applicationDate].text,'');
      if (highlighted) assert.equal(n.rows[0][firstDate].color, 'rgb(255, 255, 0)');
      assert.equal(n.rows[0][secondDate].applied, false, '未申请60不标红');
      assert.equal(n.rows[1][firstDate].applied, true, '两批相同40按日期先后标记最早批次');
      assert.equal(n.rows[1][firstDate].color, 'rgb(255, 255, 0)');
      assert.equal(n.rows[1][firstDate].title,uncertainBatchNote);
      assert.equal(n.rows[1][secondDate].applied, false, '只有一笔申请，后续同额批次不能重复标红');
      assert.equal(n.rows[1].filter(cell => cell.applied).length, 1);
      assert.equal(n.rows[0].filter(cell => cell.applied).length, highlighted ? 1 : 0);
      assert(normal.rows[0].every(cell => cell.applied && cell.color === 'rgb(255, 0, 0)'), '正常付款已申请整行红色背景');
      assert(normal.rows[0].some(cell => cell.hidden && cell.applied), '隐藏列也属于整行标红范围');
      assert(normal.rows[1].every(cell => !cell.applied), '正常未申请不标红');
      assert(actual.reviewPreview.rows.every(row => row.every(cell => !cell.applied)), '核对表不套用申请标红');
      assert.equal(actual.reviewPreview.rows.filter(row=>!row[5].text.includes('付款进度核对：')).length, 0, '同额批次已按日期确定，不生成同额核对');
    }
    async function analyze(highlighted) {
      // Pause export once: inspect the initial preview before the production export/re-read refresh.
      await frame.locator('body').evaluate(() => {
        const original = window.FundsExport;
        window.FundsExport = async (...args) => {
          window.FundsExport = original;
          window.__highlightResult = args[1].highlights;
          window.__totalValidation = args[1].totalValidation;
          await new Promise(resolve => { window.__releaseHighlightExport = resolve; });
          return original(...args);
        };
      });
      await frame.locator('#analyze:not([disabled])').click();
      await frame.locator('body').evaluate(() => new Promise((resolve, reject) => {
        let attempts = 0;
        const check = () => window.__releaseHighlightExport ? resolve() : attempts++ > 1500 ? reject(Error(document.getElementById('status').textContent)) : setTimeout(check, 10); check();
      }));
      assert.equal(await frame.locator('#pendingCount').innerText(), '0', '同额批次按日期分配，不产生待核对事项');
      assert.deepEqual(await frame.locator('body').evaluate(() => window.__highlightResult), { negotiatedCells: highlighted ? ['U2', 'U3'] : ['X3'], negotiatedPaidCells: [], normalRows: [2] });
      const initial = await snapshot(); checkPreview(initial, highlighted);
      await frame.locator('body').evaluate(() => { const release = window.__releaseHighlightExport; delete window.__releaseHighlightExport; release(); });
      await frame.locator('#download:not([disabled])').waitFor();
      const final = await snapshot(); checkPreview(final, highlighted);
      assert.deepEqual(final, initial, '首次预览和导出重读后的文字及标红一致');
      return final;
    }
    async function download(version) {
      const event = page.waitForEvent('download'); await frame.locator('#download').click();
      const result = await event;
      assert.equal(result.suggestedFilename(), '付款节奏跟进-2026-10-27-V' + version + '.xlsx');
      return fs.readFile(await result.path());
    }
    async function checkExport(bytes, highlighted) {
      const book = X.read(bytes, { type: 'buffer', cellNF: true, cellStyles: true });
      assert.deepEqual(book.SheetNames, ['谈判付款', '谈判付款付款表付款节奏', '正常付款', '付款申请核对', '付款进度整理']);
      const n = book.Sheets.谈判付款, normal = book.Sheets.正常付款;
      assert.equal(n.X2.c?.[0]?.t,batchNote);assert.equal(n.X3.c[0].t,uncertainBatchNote);assert.equal(n.Y2.c,undefined);
      const actualDate=normal[X.utils.encode_cell({r:1,c:C.NORMAL_HEADERS.indexOf('申请日期')})];assert.equal(actualDate.t,'n');assert(X.SSF.is_date(actualDate.z));assert.equal(X.utils.format_cell(actualDate),'2026年10月27日');
      for (const row of [2, 3]) {
        const r = records[row - 2];
        assert.deepEqual([n['X' + row].v, n['Y' + row].v], r.plan, '原分批金额不变');
        assert.deepEqual([n['E' + row].v, n['I' + row].v, n['J' + row].v], [r.amount, r.paid, r.amount - r.paid]);
        assert.equal(n['J' + row].f, 'E' + row + '-I' + row); assert.equal(n['O' + row].f, 'SUM(X' + row + ':Y' + row + ')');
        assert.equal(n['O' + row].v, r.amount); assert.equal(n['K' + row].v, '否');
      }
      assert.deepEqual([normal.E2.v, normal.O2.v, normal.Q2.v, normal.E3.v, normal.O3.v, normal.Q3.v], [123.45, 23.45, 100, 123.45, 0, 123.45]);
      assert.deepEqual([normal.D2.v,normal.D3.v],[records[2].id,records[3].id]);assert.deepEqual([normal.S2.v,normal.S3.v],['已提交','未申请']);
      assert.deepEqual([normal.Z2.v,normal.Z3.v],[records[2].id,records[3].id]);assert.deepEqual([normal.V2.v,normal.V3.v],['财务审核','复核']);assert.deepEqual([normal.Y2.v,normal.Y3.v],['李奇','徐英']);
      assert.equal(normal.Q2.f, undefined, '李奇余额保留源数值'); assert.equal(normal.Q3.f, undefined, '李奇余额保留源数值');
      for (const header of C.NORMAL_HIDDEN_HEADERS) assert.equal(normal['!cols'][C.NORMAL_HEADERS.indexOf(header)].hidden, true);
      const metadata = await frame.locator('body').evaluate(async (_, { bytes, marker }) => {
        const zip = await JSZip.loadAsync(Uint8Array.from(bytes)), parse = text => new DOMParser().parseFromString(text, 'application/xml'), all = (doc, name) => [...doc.getElementsByTagNameNS('*', name)];
        const workbook = parse(await zip.file('xl/workbook.xml').async('string')), rels = parse(await zip.file('xl/_rels/workbook.xml.rels').async('string')), styles = parse(await zip.file('xl/styles.xml').async('string')), dxfs = all(styles, 'dxfs')[0];
        const result = {};
        for (const entry of all(workbook, 'sheet')) {
          const id = entry.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id'), rel = all(rels, 'Relationship').find(e => e.getAttribute('Id') === id), path = new URL(rel.getAttribute('Target'), 'https://xlsx.invalid/xl/workbook.xml').pathname.slice(1), doc = parse(await zip.file(path).async('string'));
          const cells = new Set(), yellowCells = new Set(), rules = [];
          const xfs = all(styles, 'cellXfs')[0], fills = all(styles, 'fills')[0];
          for (const c of all(doc, 'c')) {
            const xf = xfs.children[Number(c.getAttribute('s') || 0)], fill = fills.children[Number(xf.getAttribute('fillId') || 0)];
            if (all(fill, 'fgColor')[0]?.getAttribute('rgb') === 'FFFF0000') cells.add(c.getAttribute('r'));
            if (all(fill, 'fgColor')[0]?.getAttribute('rgb') === 'FFFFFF00') yellowCells.add(c.getAttribute('r'));
          }
          for (const cf of all(doc, 'conditionalFormatting')) for (const rule of all(cf, 'cfRule')) {
            if (!all(rule, 'formula').some(f => f.textContent === marker)) continue;
            const dxf = dxfs?.children[Number(rule.getAttribute('dxfId'))];
            rules.push({ type: rule.getAttribute('type'), color: dxf && all(dxf, 'fgColor')[0]?.getAttribute('rgb'), background: dxf && all(dxf, 'bgColor')[0]?.getAttribute('rgb'), backgroundIndex: dxf && all(dxf, 'bgColor')[0]?.getAttribute('indexed') });
            for (const ref of cf.getAttribute('sqref').split(/\s+/)) { const range = XLSX.utils.decode_range(ref); for (let r = range.s.r; r <= range.e.r; r++) for (let c = range.s.c; c <= range.e.c; c++) cells.add(XLSX.utils.encode_cell({ r, c })); }
          }
          result[entry.getAttribute('name')] = { cells: [...cells].sort(), yellowCells: [...yellowCells].sort(), rules };
        }
        return result;
      }, { bytes: [...bytes], marker: MARKER });
      assert.deepEqual(metadata.谈判付款.cells, [], '未确认已付款的申请不标红');
      assert.deepEqual(metadata.谈判付款.yellowCells, highlighted ? ['X2', 'X3'] : ['X3']);
      assert.deepEqual(metadata.正常付款.cells, C.NORMAL_HEADERS.map((_, c) => X.utils.encode_cell({ r: 1, c })).sort());
      assert.deepEqual(metadata.正常付款.rules, [], '正常付款不能用固定行号条件格式，以免排序后颜色错位');
      assert.deepEqual(metadata.谈判付款.rules, [], '谈判付款底色也可手动修改，不添加覆盖底色的条件格式');
      assert.deepEqual(metadata.付款申请核对.cells, []);
      assert(!metadata.总额校验核对);assert(!book.Sheets.总额校验核对);
      const total=await frame.locator('body').evaluate(()=>window.__totalValidation);
      assert.deepEqual(await frame.locator('#totalValidationPreview th').allTextContents(),C.TOTAL_VALIDATION_HEADERS);
      const totalPreview=await frame.locator('#totalValidationPreview tbody tr').evaluateAll(rows=>rows.map(row=>[...row.cells].map(cell=>cell.textContent)));
      assert.deepEqual(totalPreview,total.rows.map(row=>row.map(cell=>X.utils.format_cell(cell))));
      for (const sheet of Object.values(metadata)) for (const rule of sheet.rules) { assert.equal(rule.type, 'expression'); assert.match(rule.color, /^(?:FF)?FF0000$/i); assert.equal(rule.background, 'FFFF0000', 'WPS conditional-format background must be explicitly red'); assert.equal(rule.backgroundIndex, null); }
      assert.equal(X.utils.sheet_to_json(book.Sheets.付款申请核对).filter(row=>!row.核对说明.includes('付款进度核对：')).length, 0, '同额批次按日期确定后不再产生核对记录');
    }

    const initial = await analyze(true);
    await page.locator('.tool-tab[data-tool="payment"]').click(); await page.locator('.tool-tab[data-tool="funds"]').click();
    assert.equal(page.url(), homepage); assert.deepEqual(await snapshot(), initial, '首页切换保留本次标红');
    const first = await download(1); await checkExport(first, true);
    if (process.env.QA_OUT) {
      await fs.mkdir(process.env.QA_OUT, { recursive: true });
      await frame.locator('#negotiatedPreview td.funds-requested').first().scrollIntoViewIfNeeded();
      await frame.locator('#negotiatedPreview').screenshot({ path: process.env.QA_OUT + '/negotiated.png' });
      await frame.locator('#normalPreview tbody tr').first().locator('td').nth(C.NORMAL_HEADERS.indexOf('申请日期')).scrollIntoViewIfNeeded();
      await frame.locator('#normalPreview').screenshot({ path: process.env.QA_OUT + '/normal.png' });
      await fs.writeFile(process.env.QA_OUT + '/synthetic-highlight.xlsx', first);
    }

    // Feed the previous export back as the latest negotiated table, then remove one application.
    // Remove the withdrawn X2 highlight while retaining the earliest equal-amount batch at X3.
    await upload('negotiated', first);
    await upload('applications', fixture({ removeFirstApplication: true }).applications);
    await analyze(false);
    const second = await download(2); await checkExport(second, false);
    // Deliberately reverse the two normal rows across years; previews, formulas and fills must follow the sorted records.
    const dated=X.read(data.ledger,{cellNF:true}),ledger=dated.Sheets['对账明细-李奇'];
    ledger.I4={t:'s',v:'2027-01-04'};ledger.I5={t:'s',v:'2026-11-02'};
    await upload('ledger',write(dated));await frame.locator('#analyze:not([disabled])').click();await frame.locator('#download:not([disabled])').waitFor();
    const sortedPreview=(await snapshot()).normalPreview,at=key=>C.NORMAL_HEADERS.indexOf(key);
    assert.deepEqual(sortedPreview.rows.map(row=>row[at('供应商全称')].text),[records[3].supplier,records[2].supplier]);
    assert.deepEqual(sortedPreview.rows.map(row=>row[at('合同编号')].text),[records[3].id,records[2].id]);
    assert.deepEqual(sortedPreview.rows.map(row=>row[at('申请付款的日期')].text),['2026/10/26周','2026/12/28周']);
    assert(sortedPreview.rows[0].every(c=>!c.applied));assert(sortedPreview.rows[1].every(c=>c.applied));
    const sortedBytes=await download(3),sortedBook=X.read(sortedBytes,{cellNF:true,cellStyles:true}),sorted=sortedBook.Sheets.正常付款;
    const output=X.utils.sheet_to_json(sorted);assert.deepEqual(output.map(row=>row['供应商全称']),[records[3].supplier,records[2].supplier]);
    const sortedWeeks=output.map((_,r)=>sorted[X.utils.encode_cell({r:r+1,c:at('申请付款的日期')})]);assert(sortedWeeks.every(cell=>cell.t==='n'&&X.SSF.is_date(cell.z)));assert.deepEqual(sortedWeeks.map(cell=>X.utils.format_cell(cell)),['2026/10/26周','2026/12/28周']);
    assert.equal(sorted.Q2.f,undefined);assert.equal(sorted.Q2.v,123.45);assert.equal(sorted.Q3.f,undefined);assert.equal(sorted.Q3.v,100);
    for(const r of [2,3])for(let c=0;c<C.NORMAL_HEADERS.length;c++)assert.equal(/^(?:FF)?FF0000$/i.test(sorted[X.utils.encode_cell({r:r-1,c})].s?.fgColor?.rgb||''),r===3,'排序后整行标红必须随记录移动，包括隐藏列');
    assert.equal(sorted[X.utils.encode_cell({r:1,c:at('申请日期')})].v??'','');const sortedApplicationDate=sorted[X.utils.encode_cell({r:2,c:at('申请日期')})];assert.equal(sortedApplicationDate.t,'n');assert(X.SSF.is_date(sortedApplicationDate.z));assert.equal(X.utils.format_cell(sortedApplicationDate),'2026年10月27日');
    assert.equal(sortedBook.Sheets.谈判付款.X3.c[0].t,uncertainBatchNote);
    if(process.env.QA_OUT){await fs.writeFile(process.env.QA_OUT+'/sorted-dates.xlsx',sortedBytes);await frame.locator('#normalPreview tbody tr').first().locator('td').nth(at('申请付款的日期')).scrollIntoViewIfNeeded();await frame.locator('#normalPreview').screenshot({path:process.env.QA_OUT+'/sorted-dates.png'});}
    // Replacing the application OA must move dates and red fill to that OA only, even at the same amount.
    const switched=X.read(fixture({removeFirstApplication:true}).applications);switched.Sheets.付款申请汇总.D3.v=records[3].id;
    await upload('applications',write(switched));await frame.locator('#analyze:not([disabled])').click();await frame.locator('#download:not([disabled])').waitFor();
    const switchedPreview=(await snapshot()).normalPreview;assert.deepEqual(switchedPreview.rows.map(r=>r[at('是否提交付款申请单')].text),['已提交','未申请']);
    assert(switchedPreview.rows[0].every(c=>c.applied));assert(switchedPreview.rows[1].every(c=>!c.applied));
    const switchedBook=X.read(await download(4),{cellNF:true,cellStyles:true}),switchedNormal=switchedBook.Sheets.正常付款;
    assert.deepEqual([switchedNormal.D2.v,switchedNormal.D3.v],[records[3].id,records[2].id]);assert.deepEqual([switchedNormal.S2.v,switchedNormal.S3.v],['已提交','未申请']);
    const switchedDate=switchedNormal[X.utils.encode_cell({r:1,c:at('申请日期')})];assert.equal(switchedDate.t,'n');assert(X.SSF.is_date(switchedDate.z));assert.equal(X.utils.format_cell(switchedDate),'2026年10月27日');assert.equal(switchedNormal[X.utils.encode_cell({r:2,c:at('申请日期')})].v??'','');assert.equal(switchedNormal.U1.v,'提交时间汇总');assert.match(switchedNormal.U2.v,/2026-10-27-123.45/);assert.equal(switchedNormal.U3.v??'','');
    for(const r of [2,3])for(let c=0;c<C.NORMAL_HEADERS.length;c++)assert.equal(/^(?:FF)?FF0000$/i.test(switchedNormal[X.utils.encode_cell({r:r-1,c})].s?.fgColor?.rgb||''),r===2);
    assert.deepEqual(errors, []);
    console.log('PASS: ascending application payment dates with matching formulas and highlights; native application-date notes and normal date column; homepage upload, first/re-read preview, earliest equal-amount installment and full normal-row red fill, no unnecessary review, original formulas, hidden columns, fresh-input CF replacement');
  } finally { await browser.close(); }
})().catch(error => { console.error(error); process.exitCode = 1; });
