// Synthetic files only, including the opt-in live PDF conversion check.
const { chromium } = require(process.env.PLAYWRIGHT_MODULE || 'playwright');
const fs = require('node:fs/promises');
const path = require('node:path');
const os = require('node:os');
const assert = require('node:assert/strict');
const live = process.env.QA_LIVE_CONVERTER === '1';
const url = process.env.QA_URL || 'http://127.0.0.1:8973/contract.html';
const terms = '1、测试合同含运费。\n2、乙方应根据甲方要求进行包装。\n3、交货前通知。\n4、免费维修。\n' +
  '5、验收通过后，产品所有权及风险转移到甲方。\n6、保密。\n7、违约金为总价的10%。\n8、争议由双方协商处理。\n' +
  '9、本合同一式二份，双方各执一份，具有同等法律效力。本合同自双方加盖公章或合同专用章之日起生效，扫描件、复印件与本合同原件具有同等法律效力。';
const shortTerms = count => '乙方应根据甲方要求进行包装，合同总价含运费。\n' +
  '产品所有权及风险转移到甲方。本合同一式二份。\n'.repeat(count === 1 ? 21 : 7) +
  '以模板为准，免费维修，违约金为合同总价的10%。';

function assertShortTemplate({ cells, merges, heights, widths, setup, properties, breaks }, count) {
  const last = 7 + count, total = last + 2;
  assert.deepEqual(widths, [6,13,15,14,9,8,10,12,14,11.5]);
  assert.deepEqual([setup.paperSize, properties.fitToPage, breaks], ['9', '1', []]);
  assert.equal(Object.keys(cells).filter(key => /^I\d+$/.test(key) && cells[key].f).length, count);
  for (let r = 8; r <= last; r++) {
    assert.equal(cells['B' + r].v, 'MAT-' + (r - 7));
    assert.equal(cells['I' + r].f, `IF(COUNT(G${r}:H${r})=2,G${r}*H${r},"")`);
    assert.equal(cells['I' + r].v, 18);
  }
  assert.ok(merges.includes(`A${last + 1}:H${last + 1}`), '合计上方保留模板间隔');
  assert.equal(cells['A' + total].v, '含税合计\n（小写）');
  assert.equal(cells['C' + total].f, `IF(OR(COUNT(I8:I${last})=0,COUNTA(G8:H${last})<>2*COUNT(I8:I${last})),"",SUM(I8:I${last}))`);
  assert.equal(cells['C' + total].v, count * 18);
  assert.deepEqual([heights[7], heights[last + 1], heights[total + 4], heights[total + 10]], [34, 9, 54, 57]);
  if (count === 1) assert.ok(heights[total + 9] > 300, '长条款应增高以免首尾被截断');
  else assert.equal(heights[total + 9], 300);
  assert.ok(merges.includes(`A${total + 6}:B${total + 8}`));
  assert.equal(cells['C' + (total + 8)].v, '账号：测试账号');
  assert.equal(cells['C' + (total + 9)].v, shortTerms(count), '合同条款必须与上传模板逐字一致');
  assert.equal(cells['F' + (total + 10)].v, '乙方（盖章）：');
  assert.match(cells['A' + (total + 11)].v, /2026.*11.*24/);
}

function assertReservedTemplate({ cells, merges, heights, borders, setup, properties, firstWidth, breaks, pdfBreaks }, count) {
  const extra = count - 2, last = 7 + count, total = last + 1;
  assert.equal(cells['A' + total].v, '含税合计', '合计行必须紧跟最后一条实际明细');
  assert.equal(Object.keys(cells).filter(key => /^I\d+$/.test(key) && cells[key].f).length, count);
  assert.equal(firstWidth, 6);
  assert.equal(properties.fitToPage, '1');
  assert.deepEqual([setup.paperSize, setup.fitToWidth, setup.fitToHeight], ['9', '1', '5']);
  assert.deepEqual(breaks, []);
  assert.deepEqual(pdfBreaks, [19, 44, 66, 94].map(n => n + extra), '仅 PDF 转换副本指定分页');
  assert.deepEqual(borders, ['1', '1', '0'], '明细金额保留边框，正文保持无框');
  assert.deepEqual([heights[1], heights[7], heights[total]], [50.25, 57, 60.75]);
  const detailHeights = Array.from({ length: last - 7 }, (_, i) => heights[8 + i]);
  if (extra > 0) {
    assert.ok(detailHeights.every(height => height > 0));
    assert.ok(detailHeights.reduce((a, b) => a + b) <= 87 + 72, '扩展明细后总高度不能超过模板预留高度');
  } else assert.deepEqual(detailHeights, [87, 72].slice(0, count));
  if (count === 1) assert.equal(heights[18], 7.5 + 72, '删去的预留行高度留在第一页表格下方');
  if (count === 1) assert.equal(cells.C4.v, '浙江迈德斯特医疗器械科技有限公司', '合同正文使用采购主体全称');
  for (let r = 8; r <= last; r++) {
    const amount = cells['I' + r];
    assert.equal(amount.f, `IF(COUNT(G${r}:H${r})=2,G${r}*H${r},"")`);
    assert.equal(cells['B' + r].v, 'MAT-' + (r - 7));
    assert.equal(amount.v, count === 2 ? 1.004 : (1000 + r - 8) * 700);
  }
  const sum = cells['D' + total];
  assert.equal(sum.f, `IF(OR(COUNT(I8:I${last})=0,COUNTA(G8:H${last})<>2*COUNT(I8:I${last})),"",SUM(I8:I${last}))`);
  assert.equal(sum.v, count === 2 ? 2.008 : count * (1000 + (count - 1) / 2) * 700);
  if (count === 2) assert.equal(cells.H10.v, '贰元零壹分');
  assert.ok(merges.includes(`D${total}:E${total}`));
  assert.ok(merges.includes(`A${16 + extra}:B${18 + extra}`));
  assert.equal(cells['C' + (18 + extra)].v, '账号：测试账号');
  assert.equal(cells['F' + (92 + extra)].v, '乙方（盖章）：');
  assert.match(cells['A' + (93 + extra)].v, /2026.*12.*31/);
  [1, 20, 45, 67, 95].forEach((start, i) => {
    const row = start + (i ? extra : 0);
    assert.equal(cells['C' + row].v, i === 0 ? '采购合同' : i === 4 ? '供应方廉洁诚信承诺书' : '通用条款');
    assert.equal(cells['I' + row].v, (i + 1) + ' / 5');
    assert.ok(merges.includes(`C${row}:H${row + 1}`));
    assert.ok(merges.includes(`I${row}:J${row + 1}`));
  });
}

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
      window.__CONTRACT_PDF_CONVERTER__ = async blob => {
        window.pdfSource = blob;
        const pdf = await PDFLib.PDFDocument.create(); pdf.addPage([595.28, 841.89]);
        return new File([await pdf.save()], 'synthetic-preview.pdf', { type: 'application/pdf' });
      };
    });
    const cases = (live ? [11, 3] : [1, 11, 50, 2, 3]).map(count => ({ count }));
    if (!live) for (const count of [0, 1, 2, 3, 5]) cases.push({ count, reserved: true });
    for (const count of live ? [5] : [0, 1, 4, 5]) cases.push({ count, short: true });
    for (const { count, reserved, short } of cases) {
      const files = await page.evaluate(async ({ count, reserved, short, shortTerms, terms }) => {
        const headers = ['序号', '物料编码', '物料名称', '规格型号', 'SKU', '单位', '数量', '含税运单价（元）', '含税运总金额（元）', '备注'];
        const write = sheet => {
          const book = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(book, sheet, '合同');
          return XLSX.write(book, { type: 'array', bookType: 'xlsx' });
        };
        const namedOrder = reserved && count === 1;
        const buyer = namedOrder ? '浙江迈德斯特医疗器械科技有限公司' : count === 1 ? '' : count === 2 ? '杭州国源养老科技有限公司' : '测试采购组织有限公司';
        const product = i => count === 3 && i === 1 ? '2芯2.5m测试线带方形插头 螺旋形尾卡' : `测试控制器连接线${i + 1}`;
        const amounts = i => short ? [40, 0.45, 18] : !reserved ? [20, 10, 200] : count === 2 ? [1, 1.004, 1.004] : [1000 + i, 700, (1000 + i) * 700];
        const details = Array.from({ length: count }, (_, i) => [i + 1, `MAT-${i + 1}`, product(i), '/', count === 3 && i === 2 ? 'AX25-A-BK-X' : '/', '根', ...amounts(i), '2026/12/18',buyer]);
        const orderHeaders = [...headers, namedOrder ? '采购主体' : '采购组织'];
        if (reserved || short) {
          orderHeaders.push('OA备货流程号');
          details.forEach((row, i) => row.push(['OA-001', 'OA-001', 'OA-002', 'OA-002', 'OA-001'][i]));
          details.push(['合计']);
        }
        const orderRows = [orderHeaders, ...details];
        if (namedOrder) orderRows.unshift(['合同编号：', 'HT-TEST', '采购订单号：', 'CGDD990099']);
        const order = write(XLSX.utils.aoa_to_sheet(orderRows));
        if (reserved || short) headers.splice(7, 2, '含税单价（元）', '含税总金额（元）');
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
        const formula = f => ({ t: 'n', v: 0, z: '0.00', f });
        if (reserved || short) {
          delete sheet.A1;
          for (const address of Object.keys(sheet)) if (!address.startsWith('!') && XLSX.utils.decode_cell(address).r >= 7) delete sheet[address];
          sheet['!cols'] = [6,13,15,14,9,8,10,12,14,11.5].map(width => ({ width }));
          sheet['!merges'] = sheet['!merges'].filter(m => m.s.r > 0 && m.s.r < 6);
          for (let r = 8; r <= (short ? 11 : 9); r++) {
            sheet['A' + r] = { t: 'n', v: r - 7 };
            sheet['I' + r] = formula(`IF(COUNT(G${r}:H${r})=2,G${r}*H${r},"")`);
          }
        }
        const put = (range, value) => {
          XLSX.utils.sheet_add_aoa(sheet, [[value]], { origin: range.split(':')[0] });
          sheet['!merges'].push(XLSX.utils.decode_range(range));
        };
        if (short) {
          // 单页模板预留四行公式和一行空隔，付款方式保留供应商指定的行高。
          sheet['!rows'] = [28.5,15,23,33,42,26,34,24,24,24,24,9,31.5,37.5,24,25.5,54,23.25,21,21,21,300,57,24].map(hpt => ({ hpt }));
          sheet['!merges'] = sheet['!merges'].filter(m => m.s.r >= 3);
          put('C1:H2', '采购合同'); put('F3:G3', '合同编号：'); put('H3:J3', '');
          put('A12:H12', '');
          put('A13:B13', '含税合计\n（小写）'); put('C13:E13', formula('IF(OR(COUNT(I8:I11)=0,COUNTA(G8:H11)<>2*COUNT(I8:I11)),"",SUM(I8:I11))'));
          put('F13:G13', '含税合计\n（大写）'); put('H13:J13', '圆整');
          put('A14:B14', '交货地点'); put('C14:E14', '测试收货地址'); put('F14:G14', '交货时间'); put('H14:J14', '详见备注');
          put('A15:B15', '收货人姓名'); put('C15:E15', '测试收货人'); put('F15:G15', '联系方式'); put('H15:J15', '/');
          put('A16:B16', '账期'); put('C16:E16', '有账期'); put('F16:G16', '预付款比例'); put('H16:J16', 0);
          put('A17:B17', '付款方式'); put('C17:J17', '验收完成后按约付款。');
          put('A18:B18', '发票类型'); put('C18:J18', '增值税专用发票（税率13%）');
          put('A19:B21', '乙方收款信息'); put('C19:J19', '户名：虚构供应公司');
          put('C20:J20', '开户行：测试银行'); put('C21:J21', '账号：测试账号');
          put('A22:B22', '合同条款'); put('C22:J22', shortTerms);
          put('A23:E23', '甲方（盖章）：'); put('F23:J23', '乙方（盖章）：');
          put('A24:E24', '签署日期：'); put('F24:J24', '签署日期：');
        } else if (reserved) {
          sheet['!rows'] = [50.25,3.75,31.5,57.75,73.5,48,57,87,72,60.75,71.25,48.75,48,69.75,45.75,42,42,42,7.5].map(hpt => ({ hpt }));
          [1, 20, 45, 67, 95].forEach((r, i) => {
            put(`C${r}:H${r + 1}`, i === 0 ? '采购合同' : i === 4 ? '供应方廉洁诚信承诺书' : '通用条款');
            put(`I${r}:J${r + 1}`, (i + 1) + ' / 5');
          });
          put('A10:B10', '含税合计'); put('D10:E10', formula('IF(OR(COUNT(I8:I9)=0,COUNTA(G8:H9)<>2*COUNT(I8:I9)),"",SUM(I8:I9))'));
          sheet.C10 = { t: 's', v: '人民币小写：\n（元）' };
          put('F10:G10', '人民币大写：'); put('H10:J10', '圆整');
          put('A11:B11', '交货地点'); put('C11:E11', '测试收货地址'); put('F11:G11', '交货时间'); put('H11:J11', '详见备注');
          put('A16:B18', '乙方收款信息'); put('C16:J16', '户名：虚构供应公司');
          put('C17:J17', '开户行：测试银行'); put('C18:J18', '账号：测试账号');
          put('A22:J22', '一、产品信息'); put('A47:J47', '五、售后服务'); put('A69:J69', '八、其他');
          put('A92:E92', '甲方（盖章）：'); put('F92:J92', '乙方（盖章）：');
          put('A93:E93', '签署日期：    年   月   日'); put('F93:J93', '签署日期：    年   月   日');
          put('A97:J97', '附件一：供应方廉洁诚信承诺书'); put('A110:J110', '供应方（盖章）：'); put('A111:J111', '年   月   日');
        } else if (count === 2) {
          for (const row of [21,45,70,94,109,110]) {
            const label = row <= 70 ? '通用条款' : row === 94 ? '供应方廉洁诚信承诺书' : row === 109 ? '供应方（盖章）：' : '年   月   日';
            XLSX.utils.sheet_add_aoa(sheet,[[label]],{origin:'C'+row});
            sheet['!merges'].push(XLSX.utils.decode_range('C'+row+':J'+row));
          }
        }
        if (!reserved && !short && count === 3) {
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
        if (reserved || short) {
          const file = 'xl/worksheets/sheet1.xml';
          const fit = short ? '' : ' fitToWidth="1" fitToHeight="5"';
          zip.file(file, (await zip.file(file).async('string'))
            .replace(/<sheetPr[^>]*\/>/, '').replace('<dimension', '<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr><dimension')
            .replace('</worksheet>', `<printOptions horizontalCentered="1"/><pageMargins left="0.34" right="0.34" top="0.4" bottom="0.4" header="0.15" footer="0.15"/><pageSetup paperSize="9" orientation="portrait"${fit}/></worksheet>`));
          zip.file('xl/styles.xml', (await zip.file('xl/styles.xml').async('string'))
            .replace('<borders count="1">', '<borders count="2">')
            .replace('</borders>', '<border><left style="thin"/><right style="thin"/><top style="thin"/><bottom style="thin"/></border></borders>')
            .replace(/<xf numFmtId="2"[^>]*>/g, xf => xf.replace('borderId="0"', 'borderId="1"'))
            .replace(/<xf numFmtId="0"[^>]*xfId="0"[^>]*\/>/, xf => short ? xf.slice(0, -2) + ' applyAlignment="1"><alignment wrapText="1"/></xf>' : xf));
        }
        return { order: Array.from(new Uint8Array(order)), template: Array.from(await zip.generateAsync({ type: 'uint8array' })) };
      }, { count, reserved, short, shortTerms: shortTerms(count), terms });
      for (const key of ['order', 'template']) {
        let name = `${reserved ? 'reserved' : short ? 'short' : 'synthetic'}-${key}-${count}.xlsx`;
        if (key === 'template' && reserved && count === 1) name = '测试智能（＜3万）-2027年度.xlsx';
        if (key === 'template' && !reserved && count === 2) name = '测试&迈德斯特（≥3万）-2027年度_V2.xlsx';
        await page.locator(`#${key}File`).setInputFiles({ name, mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', buffer: Buffer.from(files[key]) });
        await page.waitForFunction(({ key, name }) => document.querySelector(`#${key}FileName`).textContent === name, { key, name });
      }
      if (short && count === 4) await page.locator('[data-field-key="remark"]').selectOption('备注');
      await page.locator('[data-manual-key="signDate"]').fill(reserved ? '2026-12-31' : '2026-11-24');
      await page.locator('#confirmGenerate').check();
      if (!count) {
        assert.match(await page.locator('#contractIssues').innerText(), /没有可生成合同的物料明细/);
        assert.ok(await page.locator('#generateContract').isDisabled());
        continue;
      }
      assert.equal(await page.locator('#generateContract').isEnabled(), true, await page.locator('#contractIssues').innerText());
      await page.locator('#generateContract').click();
      await page.waitForFunction(() => !document.querySelector('#resultStage').hidden || document.querySelector('#contractStatus').classList.contains('error'), null, { timeout: 360000 });
      assert.match(await page.locator('#contractStatus').innerText(), /PDF预览已生成/);
      await page.locator('#confirmExport').check();
      let pending = page.waitForEvent('download'); await page.locator('#downloadContract').click();
      const download = await pending, file = path.join(out, `contract-${reserved ? 'reserved-' : short ? 'short-' : ''}${count}.xlsx`); await download.saveAs(file);
      if (reserved && count === 1) {
        const base = '合同-测试智能&迈德斯特-2026-12-31-700000.00-CGDD990099';
        assert.equal(await page.locator('#outputParties').inputValue(), '测试智能&迈德斯特');
        assert.match(await page.locator('#confirmSummary').innerText(), /CGDD990099/);
        assert.equal(await page.locator('#outputName').inputValue(), base);
        assert.equal(download.suggestedFilename(), base + '.xlsx');
        pending = page.waitForEvent('download'); await page.locator('#downloadPdf').click();
        assert.equal((await pending).suggestedFilename(), base + '.pdf');
      }
      if (reserved && count === 2) assert.match(download.suggestedFilename(), /-2\.01\.xlsx$/);
      const result = await page.evaluate(async ({ bytes, reserved, short, count }) => {
        const zip = await JSZip.loadAsync(new Uint8Array(bytes)), xml = await zip.file('xl/worksheets/sheet1.xml').async('string');
        const doc = new DOMParser().parseFromString(xml, 'application/xml'), ns = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
        const all = tag => [...doc.getElementsByTagNameNS(ns, tag)], attrs = node => Object.fromEntries([...node.attributes].map(a => [a.name, a.value]));
        const sheet = XLSX.read(new Uint8Array(bytes), { type: 'array' }).Sheets['合同'];
        const styles = new DOMParser().parseFromString(await zip.file('xl/styles.xml').async('string'), 'application/xml');
        const formats = styles.getElementsByTagNameNS(ns, 'cellXfs')[0].children;
        const border = address => formats[Number(all('c').find(c => c.getAttribute('r') === address)?.getAttribute('s'))].getAttribute('borderId');
        if (reserved || short) {
          const last = 7 + count;
          const layout = { cells: sheet, merges: sheet['!merges'].map(m => XLSX.utils.encode_range(m)),
            heights: Object.fromEntries(all('row').map(row => [row.getAttribute('r'), Number(row.getAttribute('ht'))])),
            setup: attrs(all('pageSetup')[0]), properties: attrs(all('pageSetUpPr')[0]), breaks: all('brk').map(attrs) };
          if (short) return { ...layout, widths: all('col').map(col => Number(col.getAttribute('width'))) };
          const pdfZip = await JSZip.loadAsync(await window.pdfSource.arrayBuffer());
          const pdfXml = await pdfZip.file('xl/worksheets/sheet1.xml').async('string');
          const pdfSheet = new DOMParser().parseFromString(pdfXml, 'application/xml');
          return { ...layout,
            pdfBreaks: [...pdfSheet.getElementsByTagNameNS(ns, 'brk')].map(n => Number(n.getAttribute('id'))),
            borders: ['I8', 'I' + last, 'A' + (last + 13)].map(border), firstWidth: Number(all('col')[0].getAttribute('width')) };
        }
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
      }, { bytes: Array.from(await fs.readFile(file)), reserved, short, count });
      if (reserved || short) {
        if (short) assertShortTemplate(result, count);
        else assertReservedTemplate(result, count);
        const remarks = Array.from({ length: count }, (_, i) => result.cells['J' + (8 + i)]?.v);
        const expected = count === 4 ? ['2026/12/18', undefined, undefined, undefined]
          : ['OA-001', undefined, 'OA-002', undefined, 'OA-001'].slice(0, count);
        assert.deepEqual(remarks, expected, '合并的备注只在首格写一次，不跨不同内容合并');
        const ranges = count === 4 ? ['J8:J11'] : ['J8:J9', 'J10:J11'].slice(0, Math.floor(count / 2));
        assert.deepEqual(result.merges.filter(ref => /^J\d+:J\d+$/.test(ref)), ranges);
        if (live && short) {
          assert.match(await page.locator('#contractStatus').innerText(), /（1页/);
          pending = page.waitForEvent('download'); await page.locator('#downloadPdf').click();
          await (await pending).saveAs(path.join(out, `contract-short-${count}.pdf`));
        }
        console.log('PASS', { count, reserved, short, out });
        continue;
      }
      assert.equal(result.setup.paperSize, '9');
      assert.deepEqual(result.parties, ['采购方（甲方）', count === 1 ? '虚构采购公司' : count === 2 ? '杭州国源养老科技有限公司' : '测试采购组织有限公司', '虚构供应公司', '测试地址一号楼二层']);
      if (count !== 3) assert.ok(result.firstWidth > 4.5, '窄模板应自动扩宽');
      for (let i = 1; i <= count; i++) assert.equal(result.values.filter(v => v === `MAT-${i}`).length, 1);
      assert.ok(result.values.some(v => String(v).includes((count * 200).toFixed(2))), '合计金额保持正确');
      if (count !== 3) assert.ok(result.values.includes(terms), '旧布局中的九条自定义合同条款也必须逐字保留');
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
