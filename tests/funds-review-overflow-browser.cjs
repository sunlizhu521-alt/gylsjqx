const assert = require('node:assert/strict');
const fs = require('node:fs/promises');
const { chromium } = require(process.env.PLAYWRIGHT_MODULE || 'playwright');
const X = require('../vendor/xlsx.full.min.js');
const C = require('../funds-core.js');
const { fixture, set, ID, book, AH, OH } = require('./funds-progress-fixtures.cjs');

(async () => {
  const input = fixture();
  input.negotiated.sheetName = input.negotiated.book.SheetNames[0];
  set(input, 'negotiated', '对公付款0A流程号', 2, '未提交OA');
  input.applications.book = book('付款申请汇总', [AH]);
  const makeFlows = n => book('Sheet0', [OH, ...Array.from({ length: n }, (_, i) =>
    [ID(100 + i), '合成供应商1', 100, '财务审批', '', '未归档', '申请人', ''])]);
  input.oa.book = makeFlows(40);

  const base = process.env.QA_URL || 'http://127.0.0.1:18943/';
  const browser = await chromium.launch({headless: true, executablePath: process.env.CHROME_PATH || '/Applications/Google Chrome.app/Contents/MacOS/Google Chrome'});
  try {
    const page = await browser.newPage({acceptDownloads: true});
    const errors = [];
    page.on('pageerror', e => errors.push(e.message));
    await page.goto(base);
    await page.locator('.tool-tab[data-tool="funds"]').click();
    const frame = page.frameLocator('iframe[data-tool="funds"]');
    const bytes = role => Buffer.from(X.write(input[role].book, {type:'buffer', bookType:'xlsx'}));
    const upload = role => frame.locator('#' + role + 'File:not([disabled])').setInputFiles({
      name: input[role].name, mimeType:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', buffer: bytes(role)
    });
    for (const role of ['ledger','applications','oa','negotiated']) await upload(role);
    for (const long of [true, false]) {
      if (!long) { input.oa.book = makeFlows(2); await upload('oa'); }
      const result = C.build(input);
      await frame.locator('#analyze:not([disabled])').click();
      await frame.locator('#status').filter({hasText:/导出检查已完成|核对失败|整理失败/}).waitFor();
      assert.match(await frame.locator('#status').innerText(), /导出检查已完成/);
      const downloadEvent = page.waitForEvent('download');
      await frame.locator('#download').click();
      const download = await downloadEvent;
      const ws = X.read(await fs.readFile(await download.path()), {cellStyles:true, cellNF:true}).Sheets.付款申请核对;
      const grid = X.utils.sheet_to_json(ws, {header:1, defval:''});
      const headers = grid[0], extra = headers.slice(result.reviewHeaders.length);
      assert.deepEqual(headers.slice(0, 10), result.reviewHeaders);
      assert.deepEqual(extra, long ? ['核对说明（续1）','核对说明（续2）'] : []);
      assert.equal(grid.length, result.reviewRows.length + 1);
      assert.equal(ws['!autofilter'].ref, ws['!ref']);
      assert.deepEqual(await frame.locator('#reviewPreview th').allTextContents(), headers);
      for (const [i, row] of grid.slice(1).entries()) {
        const original = result.reviewRows[i];
        const detail = row[5] + row.slice(10).join('');
        assert.equal(detail, C.formatReviewText(original[5].v));
        assert.equal(row[3], original[3].v);
        const preview = await frame.locator('#reviewPreview tbody tr').nth(i).locator('td').allTextContents();
        assert.equal(preview[5] + preview.slice(10).join(''), detail);
        assert(ws['!rows'][i + 1].hpt <= 409.5);
      }
      assert.equal(ws.D2.t, 'n');
      assert.equal(ws.D2.z, '0.00');
    }
    // Stress formats which are difficult to induce with ordinary source rows.
    const result = C.build(input), row = result.reviewRows[0];
    const notes = ['', '一行短说明', Array(19).fill('核对事项').join('\n'), Array(20).fill('核对事项').join('\n'),
      '连续文字😀'.repeat(7000), '调宽列后可以放在一个单元格'.repeat(90)];
    result.reviewRows = notes.map((note,i) => row.map((c,j) => j === 5 ? {t:'s',v:note} :
      j === 6 && i === 4 ? {t:'s',v:Array(46).fill('来源').join('\n')} : c));
    const saved = await frame.locator('body').evaluate(async (_,args) => {
      const file = await FundsExport(Uint8Array.from(args.bytes), args.result);
      const buffer = await file.arrayBuffer(), ws = XLSX.read(buffer,{cellStyles:true}).Sheets.付款申请核对;
      const zip = await JSZip.loadAsync(buffer), parser = new DOMParser();
      const xml = parser.parseFromString(await zip.file('xl/worksheets/funds-review.xml').async('string'),'application/xml');
      const styles = parser.parseFromString(await zip.file('xl/styles.xml').async('string'),'application/xml');
      const xf = styles.querySelector('cellXfs').children[Number(xml.querySelector('c[r="K6"]').getAttribute('s'))];
      const a = xf.querySelector('alignment');
      return {grid:XLSX.utils.sheet_to_json(ws,{header:1,defval:''}),rows:ws['!rows'].map(row=>row.hpt),
        width:ws['!cols'][5].width, alignment:[a.getAttribute('horizontal'),a.getAttribute('vertical'),a.getAttribute('wrapText')]};
    }, {bytes:[...bytes('negotiated')], result});
    const headers = saved.grid[0];
    function parts(row, name) { return row.filter((text,c) => headers[c] === name || headers[c].startsWith(name+'（续')); }
    notes.forEach((text,i) => {
      const row = saved.grid[i + 1], chunks = parts(row,'核对说明');
      assert.equal(chunks.join(''), C.formatReviewText(text));
      assert.equal(parts(row,'来源文件').join(''), result.reviewRows[i][6].v);
      assert(chunks.every(chunk => chunk.length <= 32767));
      if (i === 2 || i === 5) assert.equal(chunks.filter(Boolean).length, 1);
      if (i === 3) assert.equal(chunks.filter(Boolean).length, 2);
    });
    assert(saved.rows.every(height => height >= 30 && height <= 409.5));
    assert(saved.width > 80 && saved.width <= 255);
    assert.deepEqual(saved.alignment,['left','top','1']);
    assert.deepEqual(errors,[]);
    console.log('PASS: full upload/review/download, lossless review continuations, amount and filter integrity, row-height and cell-length boundaries, long Unicode lines and multiple fields.');
  } finally { await browser.close(); }
})().catch(e => {console.error(e); process.exitCode=1;});
