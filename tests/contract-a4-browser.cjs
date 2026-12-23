// Synthetic files only, including the opt-in live PDF conversion check.
const { chromium } = require(process.env.PLAYWRIGHT_MODULE || 'playwright');
const fs = require('node:fs/promises');
const path = require('node:path');
const os = require('node:os');
const assert = require('node:assert/strict');
const live = process.env.QA_LIVE_CONVERTER === '1';
const url = process.env.QA_URL || 'http://127.0.0.1:8973/contract.html';

(async () => {
  const out = process.env.QA_OUTPUT || await fs.mkdtemp(path.join(os.tmpdir(), 'contract-a4-'));
  await fs.mkdir(out, { recursive: true });
  const browser = await chromium.launch({ headless: true, ...(process.env.CHROME_PATH ? { executablePath: process.env.CHROME_PATH } : {}) });
  try {
    const page = await browser.newPage({ acceptDownloads: true });
    if (!live) await page.route('**/*', route => new URL(route.request().url()).origin === new URL(url).origin ? route.continue() : route.abort());
    const errors = []; page.on('pageerror', error => errors.push(error.message));
    await page.goto(url);
    await page.waitForFunction(() => window.XLSX && window.JSZip && window.PDFLib);
    if (!live) await page.evaluate(() => {
      window.__CONTRACT_PDF_CONVERTER__ = async () => {
        const pdf = await PDFLib.PDFDocument.create(); pdf.addPage([595.28, 841.89]);
        return new File([await pdf.save()], 'synthetic-preview.pdf', { type: 'application/pdf' });
      };
    });
    for (const count of live ? [11, 3] : [1, 11, 50, 2, 3]) {
      const files = await page.evaluate(async count => {
        const headers = ['序号', '物料编码', '物料名称', '规格型号', 'SKU', '单位', '数量', '含税运单价（元）', '含税运总金额（元）', '备注'];
        const write = sheet => {
          const book = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(book, sheet, '合同');
          return XLSX.write(book, { type: 'array', bookType: 'xlsx' });
        };
        const buyer = count === 1 ? '' : count === 2 ? '杭州国源养老科技有限公司' : '测试采购组织有限公司';
        const product = i => count === 3 && i === 1 ? '2芯2.5m测试线带方形插头 螺旋形尾卡' : `测试控制器连接线${i + 1}`;
        const order = write(XLSX.utils.aoa_to_sheet([[...headers,'采购组织'], ...Array.from({ length: count }, (_, i) => [i + 1, `MAT-${i + 1}`, product(i), '/', count === 3 && i === 2 ? 'AX25-A-BK-X' : '/', '根', 20, 10, 200, '2026/12/18',buyer])]));
        const terms = ('乙方应根据甲方要求进行包装，产品所有权及风险转移到甲方。本合同一式二份。\n').repeat(6);
        const sheet = XLSX.utils.aoa_to_sheet([
          ['采购合同'], [], ['', '', '', '', '', '', '', '合同编号：'],
          ['采购方（甲方）', '', '虚构采购公司', '', '', '供应方（乙方）', '', '虚构供应公司'],
          ['地址', '', '测试地址一号楼二层', '', '', '地址', '', '测试工业园区'],
          ['授权代表人', '', '测试甲', '', '', '授权代表人', '', '测试乙'], headers,
          headers.map(() => '待填写'),
          ['含税运合计（小写）', '', '0元', '', '', '含税运合计（大写）', '', '零元整'],
          ['交货地点', '', '测试收货地址', '', '', '交货时间', '', '详见备注'],
          ['收货人姓名', '', '测试收货人', '', '', '联系方式', '', '/'],
          ['账期', '', '有账期', '', '', '预付款比例', '', 0],
          ['付款方式', '', '验收完成后按约付款。'], ['发票类型', '', '增值税专用发票（税率13%）'],
          ['乙方收款信息', '', '户名：虚构供应公司\n开户行：测试银行\n账号：测试账号\n行号：测试行号'],
          ['合同条款', '', terms], ['甲方（盖章）：', '', '', '', '', '乙方（盖章）：'],
          ['授权代表人及联系电话：测试甲', '', '', '', '', '授权代表人及联系电话：测试乙'],
          ['签署日期：', '', '', '', '', '签署日期：'],
        ]);
        sheet['!cols'] = [4.5, 10, 14.25, 9.125, 5.75, 6.75, 6.125, 9.75, 12.125, 7.75].map(width => ({ width }));
        sheet['!rows'] = [18,18,18,18,27,18,40,32.1,30,35,18,23.1,18,50,75,309,18,18,18].map(hpt => ({ hpt }));
        const ranges = ['A1:J2', 'A3:G3', 'H3:J3'];
        for (const r of [4,5,6,9,10,11,12]) ranges.push(`A${r}:B${r}`, `C${r}:E${r}`, `F${r}:G${r}`, `H${r}:J${r}`);
        for (const r of [13,14,15,16]) ranges.push(`A${r}:B${r}`, `C${r}:J${r}`);
        for (const r of [17,18,19]) ranges.push(`A${r}:E${r}`, `F${r}:J${r}`);
        sheet['!merges'] = ranges.map(XLSX.utils.decode_range);
        if (count === 2) {
          for (const row of [21,45,70,94,109,110]) {
            const label = row <= 70 ? '通用条款' : row === 94 ? '供应方廉洁诚信承诺书' : row === 109 ? '供应方（盖章）：' : '年   月   日';
            XLSX.utils.sheet_add_aoa(sheet,[[label]],{origin:'C'+row});
            sheet['!merges'].push(XLSX.utils.decode_range('C'+row+':J'+row));
          }
        }
        if (count === 3) {
          // 五页长版预留一条明细，生成时标题、正文、签章应一起下移两行。
          delete sheet.A1;
          for (const address of Object.keys(sheet)) if (!address.startsWith('!') && XLSX.utils.decode_cell(address).r >= 15) delete sheet[address];
          sheet['!merges'] = sheet['!merges'].filter(m => m.s.r > 0 && m.s.r < 15);
          const add = (origin, text, end) => {
            XLSX.utils.sheet_add_aoa(sheet, [[text]], { origin });
            sheet['!merges'].push(XLSX.utils.decode_range(origin + ':' + end));
          };
          [1, 17, 41, 66, 92].forEach((r, i) => {
            add('C' + r, i === 0 ? '采购合同' : i === 4 ? '供应方廉洁诚信承诺书' : '通用条款', 'H' + (r + 1));
            add('I' + r, (i + 1) + ' / 5', 'J' + (r + 1));
          });
          for (const [r, text] of [[20, '一、产品信息'], [21, '测试产品条件。'.repeat(38)], [44, '五、售后服务'], [69, '八、其他'],
            [94, '附件一：供应方廉洁诚信承诺书'], [95, '供应方承诺遵守约定。'], [107, '供应方（盖章）：'], [108, '年   月   日']]) add('A' + r, text, 'J' + r);
          for (let r = 45; r <= 64; r++) add('A' + r, '合成测试正文。'.repeat(13) + '段末' + r, 'J' + r);
          add('A89', '甲方（盖章）：', 'E89'); add('F89', '乙方（盖章）：', 'J89');
        }
        const zip = await JSZip.loadAsync(write(sheet));
        zip.file('xl/styles.xml', (await zip.file('xl/styles.xml').async('string')).replace('<sz val="12"/>', '<sz val="10"/>').replace('<name val="Calibri"/>', '<name val="宋体"/>'));
        return { order: Array.from(new Uint8Array(order)), template: Array.from(await zip.generateAsync({ type: 'uint8array' })) };
      }, count);
      for (const key of ['order', 'template']) {
        const name = count === 2 && key === 'template' ? '测试&迈德斯特（＞3万）_V2.xlsx' : `synthetic-${key}-${count}.xlsx`;
        await page.locator(`#${key}File`).setInputFiles({ name, mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', buffer: Buffer.from(files[key]) });
        await page.waitForFunction(({ key, name }) => document.querySelector(`#${key}FileName`).textContent === name, { key, name });
      }
      await page.locator('[data-manual-key="signDate"]').fill('2026-11-24');
      await page.locator('#confirmGenerate').check();
      assert.equal(await page.locator('#generateContract').isEnabled(), true, await page.locator('#contractIssues').innerText());
      await page.locator('#generateContract').click();
      await page.waitForFunction(() => !document.querySelector('#resultStage').hidden || document.querySelector('#contractStatus').classList.contains('error'), null, { timeout: 360000 });
      assert.match(await page.locator('#contractStatus').innerText(), /PDF预览已生成/);
      await page.locator('#confirmExport').check();
      let pending = page.waitForEvent('download'); await page.locator('#downloadContract').click();
      const download = await pending, file = path.join(out, `contract-${count}.xlsx`); await download.saveAs(file);
      const result = await page.evaluate(async bytes => {
        const zip = await JSZip.loadAsync(new Uint8Array(bytes)), xml = await zip.file('xl/worksheets/sheet1.xml').async('string');
        const doc = new DOMParser().parseFromString(xml, 'application/xml'), ns = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
        const all = tag => [...doc.getElementsByTagNameNS(ns, tag)], attrs = node => Object.fromEntries([...node.attributes].map(a => [a.name, a.value]));
        const sheet = XLSX.read(new Uint8Array(bytes), { type: 'array' }).Sheets['合同'];
        const styles = new DOMParser().parseFromString(await zip.file('xl/styles.xml').async('string'), 'application/xml');
        const formats = styles.getElementsByTagNameNS(ns, 'cellXfs')[0].children;
        const border = address => formats[Number(all('c').find(c => c.getAttribute('r') === address)?.getAttribute('s'))].getAttribute('borderId');
        return { parties: [sheet.A4.v, sheet.C4.v, sheet.H4.v, sheet.C5.v], setup: attrs(all('pageSetup')[0]), properties: attrs(all('pageSetUpPr')[0]), breaks: all('brk').map(attrs),
          longForm: sheet.A2?.v === '采购合同' ? {
            detail: all('c').filter(c => /^[A-J]10$/.test(c.getAttribute('r'))).map(c => {
              const xf = formats[Number(c.getAttribute('s'))];
              const font = styles.getElementsByTagNameNS(ns, 'fonts')[0].children[Number(xf.getAttribute('fontId'))];
              const alignment = xf.getElementsByTagNameNS(ns, 'alignment')[0];
              return [font.getElementsByTagNameNS(ns, 'sz')[0].getAttribute('val'), alignment.getAttribute('wrapText'), alignment.getAttribute('shrinkToFit')];
            }),
            heights: all('row').filter(row => ['8', '9'].includes(row.getAttribute('r'))).map(row => Number(row.getAttribute('ht'))),
            borders: ['A2','A4','J10','A17','A22','A91','F91','A95','A96','A109'].map(border),
            footer: all('oddFooter')[0]?.textContent, appendix: [sheet.A95?.v, sheet.A96?.v],
          } : null,
          firstWidth: Number(all('col')[0].getAttribute('width')), values: Object.values(sheet).map(cell => cell?.v).filter(v => v !== undefined) };
      }, Array.from(await fs.readFile(file)));
      assert.equal(result.setup.paperSize, '9');
      assert.deepEqual(result.parties, ['采购方（甲方）', count === 1 ? '虚构采购公司' : count === 2 ? '杭州国源养老科技有限公司' : '测试采购组织有限公司', '虚构供应公司', '测试地址一号楼二层']);
      if (count !== 3) assert.ok(result.firstWidth > 4.5, '窄模板应自动扩宽');
      for (let i = 1; i <= count; i++) assert.equal(result.values.filter(v => v === `MAT-${i}`).length, 1);
      assert.ok(result.values.some(v => String(v).includes((count * 200).toFixed(2))), '合计金额保持正确');
      if (count !== 3) assert.ok(result.values.some(v => String(v).includes('9、本合同一式二份')), '九条合同条款保持完整');
      assert.ok(result.values.some(v => String(v).includes('甲方（盖章）')), '签章区保留');
      if (count === 3) {
        assert.ok(result.values.includes('AX25-A-BK-X'));
        assert.equal(result.longForm.detail.length, 10);
        assert.ok(result.longForm.detail.every(([size, wrap, shrink]) => size === '9' && wrap === '1' && shrink !== '1'));
        const [shortHeight, longHeight] = result.longForm.heights;
        assert.ok(longHeight >= 49 && longHeight > shortHeight, `三行物料名称须留足高度，实际 ${longHeight} 磅`);
        assert.deepEqual(result.breaks.map(b => Number(b.id)), [18, 42, 67, 93]);
        assert.deepEqual(result.longForm.borders.map(Number).map(Boolean), [false,true,true,true,false,false,false,false,false,false]);
        assert.match(result.longForm.footer, /&P/);
        assert.deepEqual(result.longForm.appendix, ['附件一：供应方廉洁诚信承诺书', '供应方廉洁诚信承诺书']);
        assert.equal(result.values.filter(v => v === '通用条款').length, 1);
        assert.ok(result.values.includes('测试产品条件。'.repeat(38)));
        assert.ok(!result.values.some(v => /^\d \/ 5$/.test(v)));
      } else if (count === 2) {
        assert.equal(download.suggestedFilename(),'合同-测试&国源-2026-11-24-400.00.xlsx');
        pending = page.waitForEvent('download'); await page.locator('#downloadPdf').click();
        assert.equal((await pending).suggestedFilename(), '合同-测试&国源-2026-11-24-400.00.pdf');
        assert.equal(result.breaks.length,4);
        for (const text of ['供应方廉洁诚信承诺书','供应方（盖章）：','年   月   日']) assert.ok(result.values.includes(text));
      } else if (count <= 11) {
        assert.equal(result.properties.fitToPage, '1'); assert.equal(result.setup.fitToWidth, '1'); assert.equal(result.setup.fitToHeight, '1');
        assert.deepEqual(result.breaks, [], '签章区不得被强制拆页');
      } else {
        assert.equal(result.properties.fitToPage, '0'); assert.ok(Number(result.setup.scale) >= 60, '大订单保持可读分页');
      }
      if (live && count === 3) {
        pending = page.waitForEvent('download'); await page.locator('#downloadPdf').click();
        const pdf = path.join(out, 'contract-3.pdf'); await (await pending).saveAs(pdf);
        const pages = await page.evaluate(async bytes => {
          const pdfjs = await import('./vendor/pdf.min.mjs');
          pdfjs.GlobalWorkerOptions.workerSrc = new URL('./vendor/pdf.worker.min.mjs', location.href).href;
          const doc = await pdfjs.getDocument({ data: new Uint8Array(bytes) }).promise;
          const texts = [];
          for (let i = 1; i <= doc.numPages; i++) {
            const page = await doc.getPage(i);
            texts.push((await page.getTextContent()).items.map(t => t.str).join('').replace(/\s/g, ''));
          }
          await doc.destroy(); return texts;
        }, Array.from(await fs.readFile(pdf)));
        assert.equal(pages.length, 5);
        assert.ok(pages[0].includes('2芯2.5m测试线带方形插头螺旋形尾卡'), '物料名称应完整显示');
        ['MAT-3', '通用条款', '五、售后服务', '乙方（盖章）', '供应方（盖章）'].forEach((label, i) => assert.ok(pages[i].includes(label), label));
        for (let r = 45; r <= 64; r++) assert.ok(pages[2].includes('段末' + r), '长段落不能截断');
      } else if (live) {
        assert.match(await page.locator('#contractStatus').innerText(), /（1页/);
        pending = page.waitForEvent('download'); await page.locator('#downloadPdf').click();
        const pdf = path.join(out, 'contract-11.pdf'); await (await pending).saveAs(pdf);
        const geometry = await page.evaluate(async bytes => {
          const pdfjs = await import('./vendor/pdf.min.mjs');
          pdfjs.GlobalWorkerOptions.workerSrc = new URL('./vendor/pdf.worker.min.mjs', location.href).href;
          const doc = await pdfjs.getDocument({ data: new Uint8Array(bytes) }).promise;
          const page = await doc.getPage(1), items = (await page.getTextContent()).items.filter(item => item.str.trim());
          const result = { pages: doc.numPages, width: page.view[2], span: Math.max(...items.map(i => i.transform[4] + i.width)) - Math.min(...items.map(i => i.transform[4])), text: items.map(i => i.str).join('') };
          await doc.destroy(); return result;
        }, Array.from(await fs.readFile(pdf)));
        assert.equal(geometry.pages, 1); assert.ok(geometry.span / geometry.width > 0.85, 'PDF内容应利用A4可打印宽度');
        assert.match(geometry.text, /MAT-11/); assert.match(geometry.text, /甲方（盖章）/);
        assert.match(geometry.text, /扫描件、复印件与本合同原件具有同等法律效力/);
        console.log('PDF', { pages: geometry.pages, widthUsage: geometry.span / geometry.width });
      }
      console.log('PASS', { count, setup: result.setup, out });
    }
    assert.deepEqual(errors, []);
  } finally { await browser.close(); }
})().catch(error => { console.error(error); process.exitCode = 1; });
