const { chromium } = require(process.env.PLAYWRIGHT_MODULE || 'playwright');
const fs = require('node:fs/promises');
const path = require('node:path');
const os = require('node:os');
const assert = require('node:assert/strict');
const runtimeNodeModules = process.env.PLAYWRIGHT_MODULE ? path.dirname(process.env.PLAYWRIGHT_MODULE) : '';
const { PDFDocument, rgb } = require(runtimeNodeModules ? path.join(runtimeNodeModules, 'pdf-lib') : 'pdf-lib');

const QA_URL = process.env.QA_URL || 'http://127.0.0.1:8899/contract.html';
const HOME_URL = new URL('.', QA_URL).toString();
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

(async () => {
  const out = process.env.QA_OUTPUT || await fs.mkdtemp(path.join(os.tmpdir(), 'contract-browser-'));
  await fs.mkdir(out, { recursive: true });
  const browser = await chromium.launch({ headless: true, ...(process.env.CHROME_PATH ? { executablePath: process.env.CHROME_PATH } : {}) });
  try {
    const context = await browser.newContext({ viewport: { width: 1440, height: 1000 }, acceptDownloads: true });
    const page = await context.newPage();
    const assertPreviewWatermark = async () => {
      const watermark = page.locator('.pdf-preview-shell .pdf-preview-watermark');
      assert.equal(await watermark.isVisible(), true);
      assert.deepEqual(await watermark.locator('span').allTextContents(), Array(3).fill('仅供确认，非盖章版'));
      assert.deepEqual(await watermark.evaluate(element => {
        const style = getComputedStyle(element), rect = element.getBoundingClientRect(), pageRect = element.parentElement.getBoundingClientRect();
        return [style.position, style.pointerEvents, Math.abs(rect.width - pageRect.width) <= 1 && Math.abs(rect.height - pageRect.height) <= 1];
      }), ['absolute', 'none', true]);
    };
    await page.clock.setFixedTime(new Date('2026-10-22T16:30:00Z'));
    const errors = [], consoleErrors = [], httpErrors = [], mutatingRequests = [];
    page.on('pageerror', error => errors.push(error.message));
    page.on('console', message => { if (message.type() === 'error') consoleErrors.push(message.text()); });
    page.on('response', response => { if (response.status() >= 400 && !/favicon\.ico(?:\?|$)/.test(response.url())) httpErrors.push(`${response.status()} ${response.url()}`); });
    page.on('request', request => { if (!['GET', 'HEAD'].includes(request.method())) mutatingRequests.push(`${request.method()} ${request.url()}`); });
    await page.goto(HOME_URL, { waitUntil: 'networkidle' });
    await page.locator('[data-tool="contract"]').click();
    await page.locator('iframe[data-tool="contract"]').waitFor();
    assert.equal(page.url(), HOME_URL);
    // The homepage keeps contracts embedded; exercise the full contract flow in its document.
    await page.goto(new URL('contract.html', HOME_URL).href, { waitUntil: 'networkidle' });
    assert.equal(await page.title(), '合同生成｜供应链数据清洗');
    assert.match(await page.locator('h1').innerText(), /合同生成/);
    assert.doesNotMatch(await page.locator('body').innerText(), /登录/);

    const orderBytes = await page.evaluate(() => {
      const sheet = XLSX.utils.aoa_to_sheet([
        ['合同编号：', '', '', '', '', '', '', '', '', 'HT-TEST-001', '', ''],
        ['序号', '物料编码', '物料名称', '', '规格型号', 'SKU', '单位', '数量', '含税单价\n(元)', '含税总金额\n(元)', '备注', '供应商'],
        ['1', 'MAT-001', '产品A', '', 'A型', 'AX25-A-BK-X', '件', '2', '10.5', '9999', 0, '甲公司'],
        ['2', 'MAT-002', '产品B', '', 'B型', 'SKU-B', '件', '3', '20', '9999', '  \t ', '甲公司'],
        ['交货地点', '虚构交货地点', '', '', '', '', '', '', '交货时间', '2026-10-01', '', ''],
        ['含税合计', '人民币小写', '0.00', '', '人民币大写', '零元整'],
      ], { origin: 'B3' });
      sheet['!merges'] = [
        { s: { r: 2, c: 1 }, e: { r: 2, c: 9 } },
        { s: { r: 3, c: 3 }, e: { r: 3, c: 4 } },
      ];
      sheet['!ref'] = 'B3:M8';
      const book = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(book, sheet, '订单');
      return Array.from(new Uint8Array(XLSX.write(book, { type: 'array', bookType: 'biff8' })));
    });
    const previewPdf = await PDFDocument.create();
    for (const [index, title] of ['GENERATED CONTRACT PAGE 1', 'GENERATED CONTRACT PAGE 2'].entries()) {
      const sheet = previewPdf.addPage([595.28, 841.89]);
      sheet.drawText(title, { x: 92, y: 730, size: 24, color: rgb(.08, .16, .3) });
      sheet.drawText(`Generated PDF page ${index + 1} - this is the file available for download.`, { x: 92, y: 690, size: 12 });
      sheet.drawText('END OF CONTRACT TERMS', { x: 92, y: 28, size: 10, color: rgb(.08, .16, .3) });
    }
    const previewPdfBytes = await previewPdf.save();
    const docxBytes = await page.evaluate(async terms => {
      const zip = new JSZip();
      const extraParagraphs = Array.from({ length: 50 }, (_, index) => `<w:p><w:pPr><w:ind w:left="720" w:right="720" w:firstLineChars="300"/></w:pPr><w:r><w:t>附加条款 ${index + 1}：本条为A4分页预览测试内容。</w:t></w:r></w:p>`).join('');
      zip.file('[Content_Types].xml', '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>');
      zip.folder('_rels').file('.rels', '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>');
      const headers = ['序号', '物料编码', '物料名称', '规格型号', 'SKU', '单位', '数量', '含税运单价（元）', '含税运总金额（元）', '备注'];
      const widths = [400, 1100, 1800, 1550, 500, 400, 500, 950, 1000, 500];
      const fontAliases = ['宋体', 'SimSun', '黑体', 'SimHei'];
      const headerRow = headers.map((value, index) => {
        const font = fontAliases[index % fontAliases.length];
        return `<w:tc><w:p><w:pPr><w:spacing w:line="320" w:lineRule="exact"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="${font}" w:hAnsi="${font}" w:eastAsia="${font}" w:cs="${font}"/><w:b/><w:bCs/><w:kern w:val="2"/><w:spacing w:val="10"/></w:rPr><w:t>${value}</w:t></w:r></w:p></w:tc>`;
      }).join('');
      const detailRow = headers.map((_, index) => `<w:tc><w:tcPr><w:tcW w:w="${widths[index]}" w:type="dxa"/></w:tcPr><w:p><w:pPr><w:ind w:firstLine="200"/><w:rPr><w:rFonts w:ascii="Arial"/><w:sz w:val="40"/></w:rPr></w:pPr><w:r><w:rPr><w:rFonts w:ascii="宋体"/><w:sz w:val="28"/></w:rPr><w:t>${index === 5 ? '' : '待填写'}</w:t></w:r></w:p></w:tc>`).join('');
      const reservedDetailRows = [2, 3].map(sequence => `<w:tr><w:trPr><w:trHeight w:val="${640 + sequence * 20}" w:hRule="atLeast"/></w:trPr>${headers.map((_, index) => `<w:tc><w:tcPr><w:tcW w:w="${widths[index]}" w:type="dxa"/><w:shd w:fill="E8F0FF"/></w:tcPr><w:p><w:pPr><w:spacing w:before="${sequence * 20}" w:line="300" w:lineRule="exact"/><w:ind w:firstLine="${sequence * 40}"/><w:rPr><w:rFonts w:ascii="Arial"/><w:sz w:val="40"/></w:rPr></w:pPr><w:r><w:rPr><w:rFonts w:ascii="SimSun"/><w:sz w:val="24"/></w:rPr><w:t>${index === 0 ? sequence : ''}</w:t></w:r>${index === 0 && sequence === 2 ? '<w:bookmarkStart w:id="7" w:name="RetainedSequence"/><w:r><w:rPr><w:b/></w:rPr><w:t></w:t></w:r><w:bookmarkEnd w:id="7"/>' : ''}</w:p></w:tc>`).join('')}</w:tr>`).join('');
      const deliveryRow = headers.map((_, index) => `<w:tc><w:p><w:r><w:t>${index === 7 ? '交货时间：' : (index === 8 ? '待填写' : '')}</w:t></w:r></w:p></w:tc>`).join('');
      const labeledRow = (label, placeholder = '待填写') => `<w:tr><w:tc><w:p><w:r><w:t>${label}</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>${placeholder}</w:t></w:r></w:p></w:tc></w:tr>`;
      const signatureRows = '<w:tr><w:tc><w:p><w:r><w:t>甲方</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t></w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>乙方</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t></w:t></w:r></w:p></w:tc></w:tr><w:tr><w:tc><w:p><w:r><w:t>签署时间：</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>待填写</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>签署时间：</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>待填写</w:t></w:r></w:p></w:tc></w:tr>';
      const totalRow = '<w:tr><w:tc><w:p><w:r><w:t>含税合计</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t xml:space="preserve">人民币小写：            元</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t xml:space="preserve">人民币大写：              圆整</w:t></w:r></w:p></w:tc></w:tr>';
      const incompleteTerms = terms.slice(1).join('\n').replace('复印件与本合同原件具有同等法律效力。', '复印件与本合同原件');
      const termsRow = `<w:tr><w:trPr><w:trHeight w:val="2600" w:hRule="exact"/><w:cantSplit/></w:trPr><w:tc><w:p><w:r><w:t>合同条款</w:t></w:r></w:p></w:tc><w:tc><w:tcPr><w:vAlign w:val="center"/></w:tcPr><w:p><w:pPr><w:keepLines/></w:pPr><w:r><w:t xml:space="preserve">${incompleteTerms}</w:t></w:r></w:p></w:tc></w:tr>`;
      zip.folder('word').file('document.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:rPr><w:sz w:val="40"/></w:rPr><w:t>采购合同</w:t></w:r></w:p><w:p><w:r><w:t>合同编号：OLD-WORD-123</w:t></w:r></w:p><w:p><w:r><w:t>供应商名称：</w:t></w:r></w:p><w:tbl><w:tblPr><w:tblW w:w="8700" w:type="dxa"/><w:tblLayout w:type="fixed"/><w:tblBorders><w:top w:val="single" w:sz="4"/><w:bottom w:val="single" w:sz="4"/><w:insideH w:val="single" w:sz="4"/><w:insideV w:val="single" w:sz="4"/></w:tblBorders></w:tblPr><w:tblGrid>${widths.map(width => `<w:gridCol w:w="${width}"/>`).join('')}</w:tblGrid><w:tr>${headerRow}</w:tr><w:tr>${detailRow}</w:tr>${reservedDetailRows}<w:tr>${deliveryRow}</w:tr>${labeledRow('合同编号：', 'OLD-CELL-456')}${labeledRow('交货地点：')}${signatureRows}${totalRow}${termsRow}</w:tbl><w:p><w:r><w:br w:type="page"/></w:r></w:p><w:p><w:r><w:t>通用条款</w:t></w:r></w:p>${extraParagraphs}<w:p><w:r><w:t>附件一：供应方廉洁诚信承诺书</w:t></w:r></w:p><w:p><w:r><w:t>供应方廉洁诚信承诺书</w:t></w:r></w:p><w:p><w:pPr><w:spacing w:after="160" w:line="360" w:lineRule="auto"/><w:ind w:firstLineChars="200"/></w:pPr><w:r><w:t>虚构附件内容完整保留。</w:t></w:r></w:p><w:sectPr><w:type w:val="nextPage"/><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1327" w:bottom="1327" w:left="1304" w:right="1304"/><w:docGrid w:linePitch="360"/></w:sectPr></w:body></w:document>`);
      zip.file('word/fontTable.xml', `<w:fonts xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">${fontAliases.map(font => `<w:font w:name="${font}"><w:altName w:val="${font === '宋体' ? '汉仪书宋二KW' : font}"/><w:charset w:val="86"/></w:font>`).join('')}<w:font w:name="Arial"><w:altName w:val="Arial MT"/></w:font></w:fonts>`);
      zip.file('word/styles.xml', '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:docDefaults><w:rPrDefault><w:rPr><w:kern w:val="28"/><w:rFonts w:ascii="宋体" w:hAnsi="SimSun" w:eastAsia="黑体" w:cs="SimHei"/></w:rPr></w:rPrDefault></w:docDefaults><w:style w:type="character" w:styleId="UnchangedFont"><w:rPr><w:rFonts w:ascii="Arial"/></w:rPr></w:style></w:styles>');
      zip.file('word/header1.xml', '<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p><w:r><w:rPr><w:rFonts w:ascii="宋体" w:hAnsi="SimSun" w:eastAsia="黑体" w:cs="SimHei"/></w:rPr><w:t>正文中的宋体、SimSun、黑体、SimHei不得被替换</w:t></w:r><w:r><w:rPr><w:rFonts w:ascii="Arial"/><w:kern w:val="0"/></w:rPr><w:t>Arial text</w:t></w:r></w:p></w:hdr>');
      zip.file('word/theme/theme1.xml', `<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">${fontAliases.map(font => `<a:font script="Hans" typeface="${font}"/>`).join('')}<a:latin typeface="Arial"/></a:theme>`);
      return Array.from(await zip.generateAsync({ type: 'uint8array' }));
    }, CONTRACT_TERMS);
    await page.locator('#orderFile').setInputFiles({ name: '虚构订单.xls', mimeType: 'application/vnd.ms-excel', buffer: Buffer.from(orderBytes) });
    assert.equal(await page.locator('#orderFile').inputValue(), '');
    await page.locator('#templateFile').setInputFiles({ name: '虚构合同模板.docx', mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document', buffer: Buffer.from(docxBytes) });
    await page.waitForFunction(() => !document.querySelector('#mappingStage').hidden);
    assert.equal(await page.locator('#previewFile').count(), 0);
    assert.equal(await page.locator('.contract-upload').count(), 2);
    assert.equal(await page.locator('#templatePreview').count(), 0);
    assert.equal(await page.locator('#mappingInspector').count(), 0);
    assert.equal(await page.locator('.business-mapping-row').count(), 16);
    assert.deepEqual(await page.locator('.business-mapping-head [role="columnheader"]').allTextContents(), ['映射字段', '订单明细', '合同模板', '是否识别', '写入方式']);
    assert.equal(await page.locator('[data-field-key="materialCode"] option').allTextContents().then(items => items.includes('采购合同')), false);
    assert.equal(await page.locator('[data-field-key="sequence"]').inputValue(), '@sequence');
    assert.equal(await page.locator('[data-field-key="sequence"]').isDisabled(), true);
    for (const [key, field] of [['materialCode', '物料编码'], ['materialName', '物料名称'], ['specification', '规格型号'], ['sku', 'SKU'], ['unit', '@slash'], ['quantity', '数量'], ['taxUnitPrice', '含税单价 (元)'], ['taxAmount', '@line-amount'], ['remark', '@slash'], ['deliveryTime', '交货时间（右侧内容）'], ['contractNumber', '合同编号（右侧内容）']]) {
      assert.equal(await page.locator(`[data-field-key="${key}"]`).inputValue(), field);
    }
    assert.equal(await page.locator('[data-business-key="signDate"] strong').innerText(), '甲方签署日期');
    assert.equal(await page.locator('[data-business-key="signDate"] .business-template-field').innerText(), '签署时间： → 右侧填写位置');
    assert.equal(await page.locator('[data-business-key="signDate"] .template-detection').innerText(), '识别成功');
    assert.equal(await page.locator('[data-manual-key="signDate"]').inputValue(), '2026-10-23');
    assert.match(await page.locator('#templateDetectionSummary').innerText(), /序号按 2 条物料明细自动生成/);
    assert.equal(await page.locator('[data-business-key="materialCode"] .business-template-field').innerText(), '物料编码');
    assert.equal(await page.locator('[data-business-key="materialCode"] .template-detection').innerText(), '识别成功');
    assert.equal(await page.locator('[data-business-key="materialCode"] .business-write-mode').innerText(), '按订单逐行写入');
    assert.equal(await page.locator('[data-business-key="deliveryTime"] .business-template-field').innerText(), '交货时间： → 右侧填写位置');
    assert.equal(await page.locator('[data-business-key="deliveryTime"] .template-detection').innerText(), '识别成功');
    assert.equal(await page.locator('[data-business-key="deliveryTime"] .business-write-mode').innerText(), '填充内容');
    assert.match(await page.locator('[data-business-key="contractNumber"] .business-template-field').innerText(), /右侧填写位置/);
    for (const key of ['supplier','deliveryPlace','paymentTerms','taxRate','orderNumber']) assert.equal(await page.locator(`[data-business-key="${key}"]`).count(),0);
    assert.match(await page.locator('[data-business-key="buyer"]').innerText(),/未读取到采购组织/);
    assert.doesNotMatch(await page.locator('[data-field-key="quantity"]').innerText(), /供应商|含税总金额/);
    assert.equal(await page.locator('[data-field-key="taxTotalLower"]').inputValue(), '@tax-total-lower');
    assert.equal(await page.locator('[data-field-key="taxTotalLower"]').isDisabled(), true);
    assert.equal(await page.locator('[data-business-key="taxTotalLower"] .business-write-mode').innerText(), '自动汇总');
    assert.equal(await page.locator('[data-field-key="taxTotalUpper"]').inputValue(), '@tax-total-upper');
    assert.equal(await page.locator('[data-field-key="taxTotalUpper"]').isDisabled(), true);
    assert.equal(await page.locator('[data-business-key="taxTotalUpper"] .business-write-mode').innerText(), '自动转大写');
    await page.locator('#mappingStage').screenshot({ path: path.join(out, 'contract-field-mapping.png') });

    await page.locator('#outputName').fill('虚构采购合同');
    assert.match(await page.locator('#confirmSummary').innerText(), /识别 2 条物料明细/);
    await page.locator('#confirmGenerate').check();
    await page.locator('[data-manual-key="signDate"]').fill('');
    assert.match(await page.locator('#contractIssues').innerText(), /请选择甲方签署日期/);
    assert.equal(await page.locator('#generateContract').isDisabled(), true);
    await page.locator('#confirmStage').screenshot({ path: path.join(out, 'contract-sign-date-required.png') });
    const dateInput = await page.locator('[data-manual-key="signDate"]').elementHandle();
    await page.locator('[data-manual-key="signDate"]').fill('2026-09-24');
    assert.equal(await dateInput.evaluate(input => input.isConnected), true, '日期输入期间不得重建控件');
    await page.locator('[data-manual-key="signDate"]').fill('');
    assert.equal(await page.locator('#generateContract').isDisabled(), true);
    assert.match(await page.locator('#contractIssues').innerText(), /请选择甲方签署日期/);
    await page.locator('[data-manual-key="signDate"]').fill('2026-09-24');
    assert.equal(await dateInput.evaluate(input => input.isConnected), true);
    assert.equal(await page.locator('#generateContract').isDisabled(), false);
    assert.match(await page.locator('#contractIssues').innerText(), /原表含税合计 0.00 与明细计算合计 81.00 不一致/);
    assert.equal(await page.locator('#outputName').inputValue(), '虚构采购合同', '手动文件名应保留');
    await page.locator('#outputParties').fill('亿恒&迈德斯特');
    assert.equal(await page.locator('#outputName').inputValue(), '合同-亿恒&迈德斯特-2026-09-24-81.00-HT-TEST-001');
    await page.locator('#outputParties').fill('合同-亿恒&迈德斯特');
    await page.locator('[data-manual-key="signDate"]').fill('2026-09-29');
    assert.equal(await page.locator('#outputName').inputValue(), '合同-亿恒&迈德斯特-2026-09-29-81.00-HT-TEST-001');
    await page.locator('[data-manual-key="signDate"]').fill('2026-09-24');
    await page.locator('#outputName').fill('虚构采购合同');
    await page.locator('[data-field-key="unit"]').selectOption('');

    await page.evaluate(bytes => {
      let calls = 0;
      window.__CONTRACT_PDF_CONVERTER__ = async blob => {
        const copy = await JSZip.loadAsync(await blob.arrayBuffer());
        window.__CONTRACT_FONT_COPY__ = Object.fromEntries(await Promise.all(['word/document.xml', 'word/fontTable.xml', 'word/styles.xml', 'word/header1.xml', 'word/theme/theme1.xml'].map(async name => [name, await copy.file(name).async('string')])));
        calls += 1;
        if (calls === 1) return new File([new Uint8Array(120)], '错误.pdf', { type: 'application/pdf' });
        if (calls === 2) return new File(['%PDF-1.4\n', new Uint8Array(160)], '截断.pdf', { type: 'application/pdf' });
        return new File([new Uint8Array([0, 1, 2]), new Uint8Array(bytes)], '虚构采购合同.pdf', { type: 'application/pdf' });
      };
    }, Array.from(previewPdfBytes));
    await page.locator('#generateContract').click();
    await page.waitForFunction(() => !document.querySelector('#resultStage').hidden && document.querySelector('.pdf-preview-canvas')?.dataset.rendered === 'true');
    await assertPreviewWatermark();
    const previewLayout = await page.evaluate(() => {
      const host = document.querySelector('#generatedPreview'), shell = host.querySelector('.pdf-preview-shell'), canvas = host.querySelector('.pdf-preview-canvas');
      const hostRect = host.getBoundingClientRect(), shellRect = shell.getBoundingClientRect(), canvasRect = canvas.getBoundingClientRect();
      const nestedScrollers = [...document.querySelector('#resultStage').querySelectorAll('*')].filter(element => {
        const style = getComputedStyle(element);
        return /(auto|scroll)/.test(style.overflowY) && element.scrollHeight > element.clientHeight + 1;
      }).length;
      return {
        nestedScrollers,
        hostOverflow: getComputedStyle(host).overflowY,
        hostHeight: hostRect.height,
        shellHeight: shellRect.height,
        canvasHeight: canvasRect.height,
        verticallyContained: shellRect.bottom <= hostRect.bottom + 1,
        horizontallyContained: shellRect.left >= hostRect.left - 1 && shellRect.right <= hostRect.right + 1,
      };
    });
    assert.equal(previewLayout.nestedScrollers, 0);
    assert.equal(previewLayout.hostOverflow, 'visible');
    assert.ok(previewLayout.canvasHeight > 900);
    assert.ok(Math.abs(previewLayout.shellHeight - previewLayout.canvasHeight) <= 1);
    assert.equal(previewLayout.verticallyContained, true);
    assert.equal(previewLayout.horizontallyContained, true);
    assert.equal(await page.locator('.native-pdf-preview').count(), 0);
    assert.equal(await page.locator('#resultPagination').getAttribute('data-total-pages'), '2');
    assert.equal(await page.locator('#resultPrevious').isDisabled(), true);
    assert.equal(await page.locator('#downloadContract').isDisabled(), true);
    assert.equal(await page.locator('#downloadPdf').isDisabled(), true);
    await page.locator('#resultNext').click();
    await page.waitForFunction(() => document.querySelector('.pdf-preview-canvas')?.dataset.page === '2' && document.querySelector('.pdf-preview-canvas')?.dataset.rendered === 'true');
    assert.equal(await page.locator('#resultPageLabel').innerText(), '第 2 / 2 页');
    await assertPreviewWatermark();
    await page.locator('#resultStage').screenshot({ path: path.join(out, 'contract-pdf-page2.png') });
    await page.locator('#confirmExport').check();
    assert.equal(await page.locator('#downloadContract').isDisabled(), false);
    assert.equal(await page.locator('#downloadPdf').isDisabled(), false);
    const downloadPromise = page.waitForEvent('download'); await page.locator('#downloadContract').click(); const download = await downloadPromise;
    assert.equal(download.suggestedFilename(), '虚构采购合同.docx');
    const docxPath = path.join(out, '虚构采购合同.docx'); await download.saveAs(docxPath);
    const generatedParts = await page.evaluate(async bytes => {
      const zip = await JSZip.loadAsync(new Uint8Array(bytes));
      return Object.fromEntries(await Promise.all(['word/document.xml', 'word/fontTable.xml', 'word/styles.xml', 'word/header1.xml', 'word/theme/theme1.xml'].map(async name => [name, await zip.file(name).async('string')])));
    }, [...await fs.readFile(docxPath)]);
    const generatedXml = generatedParts['word/document.xml'];
    const fontCopy = await page.evaluate(() => window.__CONTRACT_FONT_COPY__);
    for (const alias of ['宋体', 'SimSun', '黑体', 'SimHei']) {
      assert.ok(generatedXml.includes(`w:ascii="${alias}"`), `下载Word保留模板字体 ${alias}`);
      assert.ok(generatedParts['word/fontTable.xml'].includes(`w:name="${alias}"`));
      assert.ok(generatedParts['word/theme/theme1.xml'].includes(`typeface="${alias}"`));
    }
    assert.match(generatedParts['word/fontTable.xml'], /汉仪书宋二KW/, '下载Word保留原字体别名');
    for (const [part, xml] of Object.entries(fontCopy)) {
      assert.doesNotMatch(xml, /(?:w:(?:ascii|hAnsi|eastAsia|cs|name)|typeface)="(?:宋体|SimSun|黑体|SimHei)"/, `${part} 的字体声明应统一为转换器实际字体`);
      assert.match(xml, /Noto Serif SC/, part);
      assert.match(xml, /Noto Sans SC/, part);
    }
    for (const attr of ['ascii', 'hAnsi', 'eastAsia', 'cs']) {
      assert.ok(fontCopy['word/document.xml'].includes(`w:${attr}="Noto Serif SC"`));
      assert.ok(fontCopy['word/document.xml'].includes(`w:${attr}="Noto Sans SC"`));
    }
    for (const part of ['word/document.xml', 'word/styles.xml', 'word/header1.xml']) {
      assert.match(generatedParts[part], /<w:kern\b/, '下载Word保留模板字偶距设置');
      assert.doesNotMatch(fontCopy[part], /<w:kern\b/, 'PDF副本清除直接和继承字偶距，避免粗体叠字');
    }
    assert.match(fontCopy['word/document.xml'], /<w:spacing w:val="10"/, '显式字符间距保留');
    assert.match(fontCopy['word/document.xml'], /<w:b\b/);
    assert.match(fontCopy['word/document.xml'], /<w:bCs\b/);
    assert.doesNotMatch(fontCopy['word/fontTable.xml'], /汉仪书宋二KW|w:val="(?:宋体|SimSun|黑体|SimHei)"/);
    assert.equal((fontCopy['word/fontTable.xml'].match(/<w:altName\b/g) || []).length, 1, '只删除已规范字体的别名');
    assert.match(fontCopy['word/fontTable.xml'], /w:val="Arial MT"/);
    assert.match(fontCopy['word/fontTable.xml'], /w:name="Arial"/);
    for (const part of ['word/styles.xml', 'word/header1.xml']) {
      assert.match(fontCopy[part], /w:ascii="Noto Serif SC"/);
      assert.match(fontCopy[part], /w:hAnsi="Noto Serif SC"/);
      assert.match(fontCopy[part], /w:eastAsia="Noto Sans SC"/);
      assert.match(fontCopy[part], /w:cs="Noto Sans SC"/);
      assert.match(fontCopy[part], /w:ascii="Arial"/, '非目标字体保留');
      assert.match(generatedParts[part], /w:ascii="宋体"/, 'Word原件不做PDF字体规范');
    }
    assert.match(fontCopy['word/header1.xml'], /正文中的宋体、SimSun、黑体、SimHei不得被替换/);
    assert.match(fontCopy['word/theme/theme1.xml'], /typeface="Arial"/);
    for (const value of ['交货时间：', '>2026-10-01<', '合同编号：', '交货地点：', '签署时间：', '>2026年9月24日<', '人民币小写：81.00元', '人民币大写：捌拾壹圆整', 'MAT-001', 'MAT-002', '产品A', '产品B', 'AX25-A-BK-X', 'SKU-B', '>1<', '>2<', '>3<']) assert.ok(generatedXml.includes(value), value);
    assert.doesNotMatch(generatedXml, /9999|甲公司|虚构交货地点/);
    assert.doesNotMatch(generatedXml, /HT-TEST-001|OLD-WORD-123|OLD-CELL-456/);
    assert.doesNotMatch(generatedXml, /仅供确认，非盖章版/);
    const generatedDetailValues = await page.evaluate(xml => {
      const doc = new DOMParser().parseFromString(xml, 'application/xml'), ns = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
      return [...doc.getElementsByTagNameNS(ns, 'tr')].slice(1, 3).map(row => [...row.children].filter(cell => cell.localName === 'tc').map(cell => [...cell.getElementsByTagNameNS(ns, 't')].map(node => node.textContent).join('')));
    }, generatedXml);
    assert.deepEqual(generatedDetailValues.map(row => [row[3], row[5], row[9]]), [['A型', '/', '/'], ['B型', '/', '/']], '每行备注默认填斜杠，不带入原订单备注');
    const preservedWord = await page.evaluate(async ({ bytes, output }) => {
      const zip = await JSZip.loadAsync(new Uint8Array(bytes));
      const ns = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
      const parser = new DOMParser();
      const source = parser.parseFromString(await zip.file('word/document.xml').async('string'), 'application/xml');
      const generated = parser.parseFromString(output, 'application/xml');
      const direct = (node, name) => [...(node?.children || [])].filter(child => child.namespaceURI === ns && child.localName === name);
      const first = (node, name) => direct(node, name)[0];
      const snapshot = node => node ? {
        name: `${node.namespaceURI || ''}:${node.localName || '#text'}`,
        attributes: [...(node.attributes || [])].filter(a => a.namespaceURI !== 'http://www.w3.org/2000/xmlns/')
          .map(a => [`${a.namespaceURI || ''}:${a.localName}`, a.value]).sort(([a], [b]) => a.localeCompare(b)),
        children: [...(node.childNodes || [])].map(child => child.nodeType === 3 ? child.textContent : snapshot(child)),
      } : null;
      const body = doc => doc.getElementsByTagNameNS(ns, 'body')[0];
      const table = doc => first(body(doc), 'tbl');
      const rows = doc => direct(table(doc), 'tr');
      // 第二条预留行的字号为 24 半磅，生成明细统一使用第一条的 28 半磅。
      for (const cell of direct(rows(source)[2], 'tc')) {
        const run = first(first(cell, 'p'), 'r');
        first(first(run, 'rPr'), 'sz').setAttributeNS(ns, 'w:val', '28');
      }
      const stableBody = doc => [...body(doc).children].filter(node => node.localName !== 'tbl' && !node.textContent.startsWith('合同编号：')).map(snapshot);
      const rowLayout = row => ({
        properties: snapshot(first(row, 'trPr')),
        cells: direct(row, 'tc').map(cell => {
          const p = first(cell, 'p');
          return { cell: snapshot(first(cell, 'tcPr')), paragraph: snapshot(first(p, 'pPr')),
            run: snapshot(first(first(p, 'r'), 'rPr')) };
        }),
      });
      return {
        sourceBody: stableBody(source), generatedBody: stableBody(generated),
        sourceTable: ['tblPr', 'tblGrid'].map(tag => snapshot(first(table(source), tag))),
        generatedTable: ['tblPr', 'tblGrid'].map(tag => snapshot(first(table(generated), tag))),
        sourceHeader: snapshot(rows(source)[0]), generatedHeader: snapshot(rows(generated)[0]),
        sourceTerms: snapshot(rows(source).at(-1)), generatedTerms: snapshot(rows(generated).at(-1)),
        sourceDetails: rows(source).slice(1, 3).map(rowLayout), generatedDetails: rows(generated).slice(1, 3).map(rowLayout),
        sourceUnchangedCell: snapshot(first(rows(source)[2], 'tc')), generatedUnchangedCell: snapshot(first(rows(generated)[2], 'tc')),
        addedNoWrap: generated.getElementsByTagNameNS(ns, 'noWrap').length,
        titleSize: first(first(first(body(generated), 'p'), 'r'), 'rPr')?.getElementsByTagNameNS(ns, 'sz')[0]?.getAttributeNS(ns, 'val'),
      };
    }, { bytes: docxBytes, output: generatedXml });
    assert.deepEqual(preservedWord.generatedBody, preservedWord.sourceBody, '保留模板正文、分页、缩进、附录及分节页边距');
    assert.deepEqual(preservedWord.generatedTable, preservedWord.sourceTable, '保留表格宽度及每一列原宽度，不自动铺满A4');
    assert.deepEqual(preservedWord.generatedHeader, preservedWord.sourceHeader, '表头文字和格式不改写');
    assert.deepEqual(preservedWord.generatedTerms, preservedWord.sourceTerms, '原条款及行高、对齐、分页设置保持完整，不替换为内置条款');
    assert.deepEqual(preservedWord.generatedDetails, preservedWord.sourceDetails, '明细统一正文字号，保留预留行其他样式，不采用段落标记字号');
    assert.deepEqual(preservedWord.generatedUnchangedCell, preservedWord.sourceUnchangedCell, '同值字段不重写，保留书签及独立文字run');
    assert.equal(preservedWord.addedNoWrap, 0, '不强制改变模板明细换行设置');
    assert.equal(preservedWord.titleSize, '40', '保留模板标题字号');
    assert.equal((generatedXml.match(/附加条款 \d+：/g) || []).length, 50);
    assert.ok(generatedXml.includes('>21.00<')); assert.ok(generatedXml.includes('>60.00<'));
    assert.doesNotMatch(generatedXml, /合同编号：HT-TEST-001|交货地点：虚构交货地点|交货时间：2026-10-01/);
    assert.equal((generatedXml.match(/2026年9月24日/g) || []).length, 1);
    assert.equal((generatedXml.match(/<w:tr(?:\s|>)/g) || []).length, 10);
    const sourceWordParts = await page.evaluate(async bytes => {
      const zip = await JSZip.loadAsync(new Uint8Array(bytes));
      return Object.fromEntries(await Promise.all(['word/fontTable.xml', 'word/styles.xml', 'word/header1.xml', 'word/theme/theme1.xml'].map(async name => [name, await zip.file(name).async('string')])));
    }, docxBytes);
    for (const [name, xml] of Object.entries(sourceWordParts)) assert.equal(generatedParts[name], xml, `${name} 原样保留`);
    const pdfDownloadPromise = page.waitForEvent('download'); await page.locator('#downloadPdf').click(); const pdfDownload = await pdfDownloadPromise;
    assert.equal(pdfDownload.suggestedFilename(), '虚构采购合同.pdf');
    const pdfPath = path.join(out, '虚构采购合同.pdf'); await pdfDownload.saveAs(pdfPath);
    assert.deepEqual(await fs.readFile(pdfPath), Buffer.from(previewPdfBytes));

    await page.screenshot({ path: path.join(out, 'contract-desktop.png'), fullPage: true });

    // Excel template: repeat one detail row while keeping the original template file untouched.
    await page.reload({ waitUntil: 'networkidle' });
    await page.locator('#orderFile').setInputFiles({ name: '虚构订单.xls', mimeType: 'application/vnd.ms-excel', buffer: Buffer.from(orderBytes) });
    const templateXlsx = await page.evaluate(async terms => {
      const matrix = [['采购合同', '', '', ''], ['序号', '物料名称', '数量', '行金额', '物料编码', 'SKU', '含税单价', '含税总金额', '备注', '单位'], ['待填写', '待填写', '待填写', '', '待填写', '待填写', '待填写', '待填写', '待填写', ''], [2, '', '', ''], [3, '', '', ''], ['合计', '', '', ''], ['含税合计', '人民币小写：            元', '', '', '', '人民币大写：              圆整', '', '', '', '']];
      for (let row = 8; row <= 33; row += 1) matrix.push([row === 8 ? '通用条款' : row === 20 ? '附件一：供应方廉洁诚信承诺书' : row === 21 ? '供应方廉洁诚信承诺书' : `附注${row}`, '', '', '']);
      const incompleteTerms = terms.slice(1).join('\n').replace('复印件与本合同原件具有同等法律效力。', '复印件与本合同原件');
      matrix.push(['合同条款', incompleteTerms, '', '', '', '', '', '', '', '']);
      const sheet = XLSX.utils.aoa_to_sheet(matrix);
      sheet.H1 = { t: 's', v: '合同编号：OLD-EXCEL-123' };
      sheet.N34 = { t: 's', v: '' }; sheet['!ref'] = 'A1:N34';
      sheet.D1 = { t: 'n', f: 'SUM(D3:D5)', v: 0 };
      sheet.D3 = { t: 'n', f: 'C3*10+$C$1+参考!A3+IF(A3="A1",0,0)', v: 0 };
      sheet.D6 = { t: 'n', f: 'SUM(D3:D5)+参考!A4+LOG10(100)', v: 0 };
      sheet['!cols'] = [{ wch: 12 }, { wch: 10 }, { wch: 10 }, { wch: 10 }, { wch: 10 }, { wch: 10 }, { wch: 10 }, { wch: 10 }, { wch: 10 }, { wch: 10 }];
      sheet['!rows'] = Array.from({ length: 34 }, (_, index) => index === 33 ? { hpt: 90 } : index === 1 ? { hpt: 6 } : null);
      sheet['!merges'] = [
        { s: { r: 0, c: 7 }, e: { r: 0, c: 9 } },
        { s: { r: 6, c: 1 }, e: { r: 6, c: 4 } },
        { s: { r: 6, c: 5 }, e: { r: 6, c: 9 } },
        { s: { r: 33, c: 1 }, e: { r: 33, c: 9 } },
      ];
      const book = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(book, sheet, '合同');
      const referenceSheet = XLSX.utils.aoa_to_sheet([['参考数据', ''], [1, ''], [2, ''], [3, '']]);
      referenceSheet.B1 = { t: 'n', f: 'SUM(合同!D3:D5)', v: 0 };
      XLSX.utils.book_append_sheet(book, referenceSheet, '参考');
      const zip = await JSZip.loadAsync(XLSX.write(book, { type: 'array', bookType: 'xlsx' }));
      const sheetPath = 'xl/worksheets/sheet1.xml';
      let sheetXml = await zip.file(sheetPath).async('string');
      if (!sheetXml.includes('xmlns:r=')) sheetXml = sheetXml.replace('<worksheet ', '<worksheet xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ');
      sheetXml = sheetXml.replace('</worksheet>', '<tableParts count="1"><tablePart r:id="rIdTable1"/></tableParts></worksheet>');
      zip.file(sheetPath, sheetXml);
      zip.file('xl/worksheets/_rels/sheet1.xml.rels', '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdTable1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/table1.xml"/></Relationships>');
      zip.file('xl/tables/table1.xml', '<?xml version="1.0"?><table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="ContractTable" displayName="ContractTable" ref="A1:D6" totalsRowShown="0"><autoFilter ref="A1:D6"/><tableColumns count="4"><tableColumn id="1" name="序号"/><tableColumn id="2" name="物料名称"/><tableColumn id="3" name="数量"/><tableColumn id="4" name="行金额"/></tableColumns><tableStyleInfo name="TableStyleMedium2" showFirstColumn="0" showLastColumn="0" showRowStripes="1" showColumnStripes="0"/></table>');
      zip.file('xl/drawings/drawing-contract.xml', '<drawing-preserve>DRAWING-MARKER</drawing-preserve>');
      zip.file('xl/pivotTables/pivot-contract.xml', '<pivot-preserve>PIVOT-MARKER</pivot-preserve>');
      let types = await zip.file('[Content_Types].xml').async('string');
      types = types.replace('</Types>', '<Override PartName="/xl/tables/table1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/></Types>');
      zip.file('[Content_Types].xml', types);
      return Array.from(await zip.generateAsync({ type: 'uint8array' }));
    }, CONTRACT_TERMS);
    await page.locator('#templateFile').setInputFiles({ name: '虚构合同模板.xlsx', mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', buffer: Buffer.from(templateXlsx) });
    await page.waitForFunction(() => !document.querySelector('#mappingStage').hidden);
    assert.match(await page.locator('#contractStatus').innerText(), /已识别并保留图形、数据透视表、结构化表/);
    assert.equal(await page.locator('#templatePreview').count(), 0);
    assert.match(await page.locator('#templateDetectionSummary').innerText(), /序号按 2 条物料明细自动生成/);
    assert.match(await page.locator('[data-business-key="taxTotalLower"] .business-template-field').innerText(), /人民币小写/);
    assert.equal(await page.locator('[data-business-key="taxTotalLower"] .template-detection').innerText(), '识别成功');
    assert.match(await page.locator('[data-business-key="taxTotalUpper"] .business-template-field').innerText(), /人民币大写/);
    assert.equal(await page.locator('[data-business-key="taxTotalUpper"] .template-detection').innerText(), '识别成功');
    await page.evaluate(() => scrollTo(0, 0));
    await page.screenshot({ path: path.join(out, 'contract-complex-upload.png'), fullPage: false });
    await page.locator('#outputName').fill('虚构Excel合同'); await page.locator('#confirmGenerate').check();
    await page.locator('[data-field-key="unit"]').selectOption('');
    await page.evaluate(bytes => {
      window.__CONTRACT_FORCE_LEGACY_PDF_PREVIEW__ = true;
      window.__CONTRACT_PDF_CONVERTER__ = async () => new File([new Uint8Array(bytes)], '虚构Excel合同.pdf', { type: 'application/pdf' });
    }, Array.from(previewPdfBytes));
    await page.locator('#generateContract').click();
    await page.waitForFunction(() => !document.querySelector('#resultStage').hidden && document.querySelector('.pdf-preview-canvas')?.dataset.rendered === 'true');
    assert.equal(await page.locator('.native-pdf-preview').count(), 0);
    assert.equal(await page.locator('.compat-pdf-preview').count(), 0);
    assert.equal(await page.locator('#resultPagination').getAttribute('data-total-pages'), '2');
    assert.match(await page.locator('#contractStatus').innerText(), /兼容渲染，整页显示/);
    await assertPreviewWatermark();
    const legacyLayout = await page.evaluate(() => {
      const host = document.querySelector('#generatedPreview'), shell = host.querySelector('.pdf-preview-shell'), canvas = host.querySelector('.pdf-preview-canvas');
      const hostRect = host.getBoundingClientRect(), shellRect = shell.getBoundingClientRect(), canvasRect = canvas.getBoundingClientRect();
      const toastRect = document.querySelector('.toast-area').getBoundingClientRect();
      return {
        hostOverflow: getComputedStyle(host).overflow,
        horizontallyContained: shellRect.left >= hostRect.left - 1 && shellRect.right <= hostRect.right + 1,
        verticallyContained: shellRect.bottom <= hostRect.bottom + 1,
        canvasMatchesShell: Math.abs(canvasRect.width - shellRect.width) <= 1 && Math.abs(canvasRect.height - shellRect.height) <= 1,
        toastOverlapsPage: !(toastRect.right <= canvasRect.left || toastRect.left >= canvasRect.right || toastRect.bottom <= canvasRect.top || toastRect.top >= canvasRect.bottom),
      };
    });
    assert.equal(legacyLayout.hostOverflow, 'visible');
    assert.equal(legacyLayout.horizontallyContained, true);
    assert.equal(legacyLayout.verticallyContained, true);
    assert.equal(legacyLayout.canvasMatchesShell, true);
    await page.locator('#resultNext').click();
    await page.waitForFunction(() => document.querySelector('.pdf-preview-canvas')?.dataset.page === '2' && document.querySelector('.pdf-preview-canvas')?.dataset.rendered === 'true');
    assert.equal(await page.locator('#resultPageLabel').innerText(), '第 2 / 2 页');
    await page.locator('#resultStage').screenshot({ path: path.join(out, 'contract-legacy-preview.png') });
    await assertPreviewWatermark();
    await page.evaluate(() => {
      window.__CONTRACT_FORCE_LEGACY_PDF_PREVIEW__ = false;
      window.__CONTRACT_FORCE_PDFIUM_PREVIEW__ = true;
    });
    await page.locator('#generateContract').click();
    await page.waitForFunction(() => document.querySelector('.pdf-preview-canvas[data-renderer="pdfium"]')?.dataset.rendered === 'true', null, { timeout: 30000 });
    assert.equal(await page.locator('.compat-pdf-preview').count(), 0);
    assert.equal(await page.locator('.pdf-preview-canvas').getAttribute('data-page'), '1');
    assert.match(await page.locator('#contractStatus').innerText(), /PDFium完整渲染，整页显示/);
    await assertPreviewWatermark();
    const pdfiumLayout = await page.evaluate(() => {
      const host = document.querySelector('#generatedPreview'), shell = host.querySelector('.pdf-preview-shell'), canvas = host.querySelector('.pdf-preview-canvas');
      const hostRect = host.getBoundingClientRect(), shellRect = shell.getBoundingClientRect(), canvasRect = canvas.getBoundingClientRect();
      const toastRect = document.querySelector('.toast-area').getBoundingClientRect();
      return {
        nestedScrollers: [...document.querySelector('#resultStage').querySelectorAll('*')].filter(element => {
          const style = getComputedStyle(element);
          return /(auto|scroll)/.test(style.overflowY) && element.scrollHeight > element.clientHeight + 1;
        }).length,
        horizontallyContained: shellRect.left >= hostRect.left - 1 && shellRect.right <= hostRect.right + 1,
        verticallyContained: shellRect.bottom <= hostRect.bottom + 1,
        canvasMatchesShell: Math.abs(canvasRect.width - shellRect.width) <= 1 && Math.abs(canvasRect.height - shellRect.height) <= 1,
        toastOverlapsPage: !(toastRect.right <= canvasRect.left || toastRect.left >= canvasRect.right || toastRect.bottom <= canvasRect.top || toastRect.top >= canvasRect.bottom),
      };
    });
    assert.equal(pdfiumLayout.nestedScrollers, 0);
    assert.equal(pdfiumLayout.horizontallyContained, true);
    assert.equal(pdfiumLayout.verticallyContained, true);
    assert.equal(pdfiumLayout.canvasMatchesShell, true);
    assert.equal(pdfiumLayout.toastOverlapsPage, false);
    await page.locator('#resultNext').click();
    await page.waitForFunction(() => document.querySelector('.pdf-preview-canvas[data-renderer="pdfium"]')?.dataset.page === '2' && document.querySelector('.pdf-preview-canvas')?.dataset.rendered === 'true');
    assert.equal(await page.locator('#resultPageLabel').innerText(), '第 2 / 2 页');
    await page.locator('#resultStage').screenshot({ path: path.join(out, 'contract-pdfium-preview.png') });
    await assertPreviewWatermark();
    await page.locator('#confirmExport').check();
    const xlsxDownloadPromise = page.waitForEvent('download'); await page.locator('#downloadContract').click(); const xlsxDownload = await xlsxDownloadPromise;
    assert.equal(xlsxDownload.suggestedFilename(), '虚构Excel合同.xlsx');
    const xlsxPath = path.join(out, '虚构Excel合同.xlsx'); await xlsxDownload.saveAs(xlsxPath);
    const generatedCells = await page.evaluate(bytes => {
      const book = XLSX.read(new Uint8Array(bytes), { type: 'array' }), sheet = book.Sheets['合同'];
      return {
        contractNumber: sheet.H1?.v, outsideCode: sheet.K1?.v,
        details: ['A3', 'B3', 'C3', 'A4', 'B4', 'C4', 'A5'].map(address => sheet[address]?.v),
        blankDetails: ['I3', 'J3', 'I4', 'J4'].map(address => sheet[address]?.v),
        totalLower: sheet.B6?.v,
        totalUpper: sheet.F6?.v,
        hiddenTotalCells: [sheet.C6?.v, sheet.G6?.v],
        terms: sheet.B33?.v,
      };
    }, [...await fs.readFile(xlsxPath)]);
    assert.equal(generatedCells.contractNumber, '合同编号：');
    assert.equal(generatedCells.outsideCode, undefined, '编号不得写到表格外');
    assert.deepEqual(generatedCells.details, [1, '产品A', 2, 2, '产品B', 3, '合计']);
    assert.deepEqual(generatedCells.blankDetails.map(String), ['/', '/', '/', '/']);
    assert.equal(generatedCells.totalLower, '人民币小写：81.00元');
    assert.equal(generatedCells.totalUpper, '人民币大写：捌拾壹圆整');
    assert.deepEqual(generatedCells.hiddenTotalCells, ['', '']);
    assert.equal(generatedCells.terms, CONTRACT_TERMS_TEXT);
    const preservedParts = await page.evaluate(async bytes => {
      const zip = await JSZip.loadAsync(new Uint8Array(bytes));
      return {
        sheet: await zip.file('xl/worksheets/sheet1.xml').async('string'),
        workbook: await zip.file('xl/workbook.xml').async('string'),
        referenceSheet: await zip.file('xl/worksheets/sheet2.xml').async('string'),
        table: await zip.file('xl/tables/table1.xml').async('string'),
        drawing: await zip.file('xl/drawings/drawing-contract.xml').async('string'),
        pivot: await zip.file('xl/pivotTables/pivot-contract.xml').async('string'),
        styles: await zip.file('xl/styles.xml').async('string'),
      };
    }, [...await fs.readFile(xlsxPath)]);
    assert.match(preservedParts.workbook, /_xlnm.Print_Area[^>]*>[^<]*\$J\$33/);
    assert.match(preservedParts.sheet, /<c r="D1" s="\d+"><f>SUM\(D3:D4\)<\/f><\/c>/);
    assert.match(preservedParts.sheet, /<c r="D3" s="\d+"><f>C3\*10\+\$C\$1\+参考!A3\+IF\(A3="A1",0,0\)<\/f><\/c>/);
    assert.match(preservedParts.sheet, /<c r="D4" s="\d+"><f>C4\*10\+\$C\$1\+参考!A4\+IF\(A4="A1",0,0\)<\/f><\/c>/);
    assert.match(preservedParts.sheet, /<c r="D5" s="\d+"><f>SUM\(D3:D4\)\+参考!A4\+LOG10\(100\)<\/f><\/c>/);
    assert.match(preservedParts.referenceSheet, /<c r="B1"><f>SUM\(合同!D3:D4\)<\/f><\/c>/);
    assert.match(preservedParts.table, /ref="A1:D5"/);
    assert.match(preservedParts.drawing, /DRAWING-MARKER/);
    assert.match(preservedParts.pivot, /PIVOT-MARKER/);
    assert.match(preservedParts.sheet, /<row[^>]*r="33"[^>]*ht="(?:[2-3]\d\d|40\d)(?:\.\d+)?"[^>]*customHeight="1"/);
    assert.match(preservedParts.sheet, /<pageSetUpPr[^>]*fitToPage="0"[^>]*autoPageBreaks="0"/);
    assert.match(preservedParts.sheet, /<row[^>]*r="2"[^>]*ht="(?:[2-9]\d|\d{3})(?:\.\d+)?"/);
    assert.match(preservedParts.sheet, /<pageSetup[^>]*paperSize="9"[^>]*scale="\d+"/);
    assert.match(preservedParts.sheet, /<brk id="6"[^>]*man="1"/);
    assert.match(preservedParts.sheet, /<brk id="18"[^>]*man="1"/);
    assert.doesNotMatch(preservedParts.sheet, /<brk id="19"/, '附件标签和标题同页');
    assert.match(preservedParts.styles, /<alignment[^>]*wrapText="1"[^>]*vertical="top"/);
    const fittedExcelCells = await page.evaluate(({ sheet, styles }) => {
      const parser = new DOMParser(), ns = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
      const doc = parser.parseFromString(sheet, 'application/xml'), styleDoc = parser.parseFromString(styles, 'application/xml');
      const xfs = [...styleDoc.getElementsByTagNameNS(ns, 'cellXfs')[0].children];
      const borders = [...styleDoc.getElementsByTagNameNS(ns, 'borders')[0].children];
      const cells = [...doc.getElementsByTagNameNS(ns, 'c')];
      for (const address of ['H1', 'J1', ...[2, 3, 4, 5].flatMap(row => [...'ABCDEFGHIJ'].map(col => col + row))]) {
        const cell = cells.find(c => c.getAttribute('r') === address);
        const border = borders[Number(xfs[Number(cell.getAttribute('s'))].getAttribute('borderId'))];
        for (const edge of ['left', 'right', 'top', 'bottom']) {
          if (border.getElementsByTagNameNS(ns, edge)[0]?.getAttribute('style') !== 'thin') throw Error(address + ' 缺少细实线');
        }
      }
      const fonts = styleDoc.getElementsByTagNameNS(ns, 'fonts')[0].children;
      return cells.filter(cell => /^[A-J][34]$/.test(cell.getAttribute('r'))).map(cell => {
        const xf = xfs[Number(cell.getAttribute('s'))];
        const alignment = xf.getElementsByTagNameNS(ns, 'alignment')[0];
        const font = fonts[Number(xf.getAttribute('fontId'))];
        return [alignment?.getAttribute('wrapText'), alignment?.getAttribute('shrinkToFit'), font.getElementsByTagNameNS(ns, 'sz')[0].getAttribute('val')];
      });
    }, preservedParts);
    assert.equal(fittedExcelCells.length, 20);
    assert.ok(fittedExcelCells.every(([wrap, shrink]) => wrap === '1' && shrink === '0'));
    assert.equal(new Set(fittedExcelCells.map(([, , size]) => size)).size, 1);

    await page.screenshot({ path: path.join(out, 'contract-excel.png'), fullPage: false });

    if (process.env.REAL_ORDER_FILE) {
      const realOrder = await fs.readFile(process.env.REAL_ORDER_FILE);
      const expectedDetailRows = Number(process.env.EXPECTED_DETAIL_ROWS || 0);
      const expectedContractNumber = process.env.EXPECTED_CONTRACT_NUMBER || '';
      await page.reload({ waitUntil: 'networkidle' });
      await page.locator('#orderFile').setInputFiles({ name: path.basename(process.env.REAL_ORDER_FILE), mimeType: 'application/vnd.ms-excel', buffer: realOrder });
      await page.locator('#templateFile').setInputFiles({ name: '虚构合同模板.docx', mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document', buffer: Buffer.from(docxBytes) });
      await page.waitForFunction(() => !document.querySelector('#mappingStage').hidden);
      if (expectedDetailRows) assert.match(await page.locator('#templateDetectionSummary').innerText(), new RegExp(`序号按 ${expectedDetailRows} 条物料明细自动生成`));
      assert.equal(await page.locator('[data-field-key="contractNumber"]').inputValue(), process.env.EXPECTED_EMPTY_CONTRACT_NUMBER ? '' : '合同编号（右侧内容）');
      if (process.env.EXPECTED_DELIVERY_FIELD) assert.equal(await page.locator('[data-field-key="deliveryTime"]').inputValue(), process.env.EXPECTED_DELIVERY_FIELD);
      assert.equal(await page.locator('[data-business-key="contractNumber"] .template-detection').innerText(), process.env.EXPECTED_EMPTY_CONTRACT_NUMBER ? '未识别' : '识别成功');
      assert.match(await page.locator('[data-business-key="contractNumber"] .business-template-field').innerText(), /右侧填写位置/);
      await page.locator('[data-manual-key="signDate"]').fill('2026-09-24');
      await page.locator('#outputName').fill('真实订单合同编号测试');
      await page.locator('#confirmGenerate').check();
      await page.evaluate(bytes => {
        window.__CONTRACT_PDF_CONVERTER__ = async () => new File([new Uint8Array(bytes)], '真实订单合同编号测试.pdf', { type: 'application/pdf' });
      }, Array.from(previewPdfBytes));
      await page.locator('#generateContract').click();
      await page.waitForFunction(() => !document.querySelector('#resultStage').hidden && document.querySelector('.pdf-preview-canvas')?.dataset.rendered === 'true');
      await page.locator('#confirmExport').check();
      const realDownloadPromise = page.waitForEvent('download'); await page.locator('#downloadContract').click(); const realDownload = await realDownloadPromise;
      const realDocxPath = path.join(out, '真实订单合同编号测试.docx'); await realDownload.saveAs(realDocxPath);
      const realXml = await page.evaluate(async bytes => (await (await JSZip.loadAsync(new Uint8Array(bytes))).file('word/document.xml').async('string')), [...await fs.readFile(realDocxPath)]);
      if (process.env.EXPECTED_TOTAL) assert.ok(realXml.includes(process.env.EXPECTED_TOTAL));
      if (process.env.EXPECTED_DELIVERY_DATE) {
        assert.ok(realXml.includes(process.env.EXPECTED_DELIVERY_DATE));
        assert.doesNotMatch(realXml, /23:59:59|00:00:00|详见备注/);
      }
      if (process.env.EXPECTED_SUPPLIER) assert.ok(realXml.includes(process.env.EXPECTED_SUPPLIER));
      if (process.env.EXPECTED_SHEET) assert.equal(await page.locator('#orderSheet').inputValue(), process.env.EXPECTED_SHEET);
      if (expectedContractNumber) assert.ok(!realXml.includes(expectedContractNumber));
      if (expectedDetailRows) assert.equal((realXml.match(/<w:tr(?:\s|>)/g) || []).length, expectedDetailRows + 8);
      await page.locator('#mappingStage').screenshot({ path: path.join(out, 'contract-real-order-number.png') });
    }

    // Inline labels (paragraph / same cell) have no separate right-hand value cell.
    await page.locator('#orderFile').setInputFiles({ name: '虚构订单.xls', mimeType: 'application/vnd.ms-excel', buffer: Buffer.from(orderBytes) });
    const inlineTemplate = await page.evaluate(async bytes => {
      const zip = await JSZip.loadAsync(new Uint8Array(bytes));
      let xml = await zip.file('word/document.xml').async('string');
      xml = xml.replaceAll('合同编号：', '编号位置：').replace('编号位置：', '合同编码：旧编号甲2026');
      xml = xml.replaceAll('签署时间：', '签订日期：____年__月__日');
      zip.file('word/document.xml', xml);
      return Array.from(await zip.generateAsync({type:'uint8array'}));
    }, Array.from(docxBytes));
    await page.locator('#templateFile').setInputFiles({name:'同行填写模板.docx',mimeType:'application/vnd.openxmlformats-officedocument.wordprocessingml.document',buffer:Buffer.from(inlineTemplate)});
    await page.waitForFunction(()=>document.querySelector('#templateFileName').textContent === '同行填写模板.docx');
    for (const key of ['contractNumber', 'signDate']) {
      assert.equal(await page.locator(`[data-business-key="${key}"] .template-detection`).innerText(), '识别成功');
      assert.match(await page.locator(`[data-business-key="${key}"] .business-template-field`).innerText(), /标签后填写/);
    }
    await page.locator('[data-manual-key="signDate"]').fill('');
    assert.equal(await page.locator('#generateContract').isDisabled(), true);
    await page.locator('[data-manual-key="signDate"]').fill('2026-09-29');
    await page.locator('#outputName').fill('同行填写测试');
    await page.locator('#confirmGenerate').check();
    await page.evaluate(bytes => { window.__CONTRACT_PDF_CONVERTER__ = async () => new File([new Uint8Array(bytes)], 'preview.pdf', {type:'application/pdf'}); }, Array.from(previewPdfBytes));
    await page.locator('#generateContract').click();
    await page.waitForFunction(() => !document.querySelector('#resultStage').hidden && document.querySelector('.pdf-preview-canvas')?.dataset.rendered === 'true');
    await page.locator('#confirmExport').check();
    const inlineDownloadPromise = page.waitForEvent('download'); await page.locator('#downloadContract').click();
    const inlineDownload = await inlineDownloadPromise, inlinePath = path.join(out, '同行填写测试.docx'); await inlineDownload.saveAs(inlinePath);
    const inlineXml = await page.evaluate(async bytes => (await JSZip.loadAsync(new Uint8Array(bytes))).file('word/document.xml').async('string'), Array.from(await fs.readFile(inlinePath)));
    assert.match(inlineXml, /合同编码：/);
    assert.doesNotMatch(inlineXml, /HT-TEST-001|旧编号甲2026/);
    assert.equal((inlineXml.match(/签订日期：2026年9月29日/g) || []).length, 1);
    assert.equal((inlineXml.match(/签订日期：____年__月__日/g) || []).length, 1, '乙方签署日期原样保留');

    // Even an unrecognized date target must not lock the manual date picker.
    const noDateTemplate = await page.evaluate(async bytes => {
      const zip = await JSZip.loadAsync(new Uint8Array(bytes));
      zip.file('word/document.xml', (await zip.file('word/document.xml').async('string')).replaceAll('签署时间：', '日期位置未标注：'));
      return Array.from(await zip.generateAsync({type:'uint8array'}));
    }, Array.from(docxBytes));
    await page.locator('#templateFile').setInputFiles({name:'无日期标识模板.docx',mimeType:'application/vnd.openxmlformats-officedocument.wordprocessingml.document',buffer:Buffer.from(noDateTemplate)});
    await page.waitForFunction(()=>document.querySelector('#templateFileName').textContent === '无日期标识模板.docx');
    assert.equal(await page.locator('[data-manual-key="signDate"]').isEnabled(),true);
    await page.locator('[data-manual-key="signDate"]').fill('2026-09-29');
    assert.equal(await page.locator('[data-manual-key="signDate"]').inputValue(),'2026-09-29');
    assert.match(await page.locator('[data-business-key="signDate"]').innerText(),/未识别到日期填写位置/);

    // Multi-order CSV (same sheet, repeated purchase order layout) merges into one contract.
    const multiOrderCsv = [
      ',,,,,,,,,,,,,,,,,,',
      ',,采购订单,,,,,,,,,,,,,,,,',
      ',,,,,,,,,,,,,,,,,,',
      ',,单据编号:,,CGDD990001,,,,采购组织:,,,虚构采购公司,,,,结算币别:,,人民币,',
      ',,采购日期:,,2026/12/9,,,,采购部门:,,,供应链计划部,,,,"付款条件:\n",,,',
      ',,供应商:,,虚构供应公司,,,,采购员:,,,测试采购员,,,,价税合计:,,640.00,',
      ',,,,,,,,,,,,,,,,,,',
      ',物料编码,,物料名称,,规格型号,单位,,,数量,交货日期,,单价,,金额,,价税合计,,备注',
      ',1003010038,,虚构防褥疮气床垫S01,, ,tao,,,3,2026/12/21 23:59:59,,113.274336,,339.82,,384.00,, ',
      ',1003060007,,虚构防褥疮气床垫S07,,2250*1250,tao,,,2,2026/12/21 23:59:59,,113.274336,,226.55,,256.00,, ',
      ',合计,,,,,,,,5.0,,,,,"¥566.37",,"¥640.00",,',
      ',创建人,,测试采购员,,,,,,,审核人,,测试审核员,,,,,,',
      ',创建日期,,2026/12/9,,,,,,,审核日期,,2026/12/9,,,,,,',
      ',,,,,,,,,,,,,,,,,,',
      ',,采购订单,,,,,,,,,,,,,,,,',
      ',,,,,,,,,,,,,,,,,,',
      ',,单据编号:,,CGDD990002,,,,采购组织:,,,虚构采购公司,,,,结算币别:,,人民币,',
      ',,采购日期:,,2026/12/9,,,,采购部门:,,,供应链计划部,,,,"付款条件:\n",,,',
      ',,供应商:,,虚构供应公司,,,,采购员:,,,测试采购员,,,,价税合计:,,1280.00,',
      ',,,,,,,,,,,,,,,,,,',
      ',物料编码,,物料名称,,规格型号,单位,,,数量,交货日期,,单价,,金额,,价税合计,,备注',
      ',1003010038,,虚构防褥疮气床垫S01,, ,tao,,,6,2027/1/15 23:59:59,,113.274336,,679.65,,768.00,, ',
      ',1003060007,,虚构防褥疮气床垫S07,,2250*1250,tao,,,4,2027/1/15 23:59:59,,113.274336,,453.10,,512.00,, ',
      ',合计,,,,,,,,10.0,,,,,"¥1,132.75",,"¥1,280.00",,',
      ',创建人,,测试采购员,,,,,,,审核人,,测试审核员,,,,,,',
      ',创建日期,,2026/12/9,,,,,,,审核日期,,2026/12/9,,,,,,',
    ].join('\r\n');
    await page.reload({ waitUntil: 'networkidle' });
    await page.locator('#orderFile').setInputFiles({ name: '多张采购订单.csv', mimeType: 'text/csv', buffer: Buffer.from(multiOrderCsv, 'utf8') });
    await page.locator('#templateFile').setInputFiles({ name: '迈康&迈德斯特.docx', mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document', buffer: Buffer.from(docxBytes) });
    await page.waitForFunction(() => !document.querySelector('#mappingStage').hidden);
    assert.match(await page.locator('#orderMeta').innerText(), /2 张订单 · 4 行/);
    assert.match(await page.locator('#fileSummary').innerText(), /2张单，4行.*￥1,920\.00/);
    assert.match(await page.locator('#templateDetectionSummary').innerText(), /序号按 4 条物料明细自动生成/);
    assert.equal(await page.locator('[data-field-key="deliveryTime"]').inputValue(), '交货日期');
    assert.equal(await page.locator('[data-strategy-key="deliveryTime"]').inputValue(), 'merge');
    assert.equal(await page.locator('[data-field-key="taxUnitPrice"]').inputValue(), '含税单价');
    assert.match(await page.locator('[data-business-key="taxTotalLower"]').innerText(), /原表核对值：1920\.00/);
    assert.doesNotMatch(await page.locator('#contractIssues').innerText(), /不一致/);
    await page.locator('[data-manual-key="signDate"]').fill('2026-12-09');
    assert.equal(await page.locator('#outputName').inputValue(), '合同-迈康&虚构采购公司-2026-12-09-1920.00-CGDD990001、CGDD990002');
    assert.match(await page.locator('#confirmSummary').innerText(), /识别 4 条物料明细（合并 2 张采购订单）/);
    await page.locator('#confirmGenerate').check();
    await page.evaluate(bytes => { window.__CONTRACT_PDF_CONVERTER__ = async () => new File([new Uint8Array(bytes)], 'multi.pdf', { type: 'application/pdf' }); }, Array.from(previewPdfBytes));
    await page.locator('#generateContract').click();
    await page.waitForFunction(() => !document.querySelector('#resultStage').hidden && document.querySelector('.pdf-preview-canvas')?.dataset.rendered === 'true');
    await page.locator('#confirmExport').check();
    const multiDownloadPromise = page.waitForEvent('download'); await page.locator('#downloadContract').click();
    const multiDownload = await multiDownloadPromise;
    assert.equal(multiDownload.suggestedFilename(), '合同-迈康&虚构采购公司-2026-12-09-1920.00-CGDD990001、CGDD990002.docx');
    const multiPath = path.join(out, 'multi-order-csv.docx'); await multiDownload.saveAs(multiPath);
    const multiXml = await page.evaluate(async bytes => (await (await JSZip.loadAsync(new Uint8Array(bytes))).file('word/document.xml').async('string')), Array.from(await fs.readFile(multiPath)));
    for (const expected of ['>2026/12/21、2027/1/15<', '人民币小写：1920.00元', '人民币大写：壹仟玖佰贰拾圆整', '>384.00<', '>256.00<', '>768.00<', '>512.00<', '>128<', '2250*1250']) {
      assert.ok(multiXml.includes(expected), expected);
    }
    assert.match(multiXml, />甲方<.*?>虚构采购公司<.*?>乙方</s);
    assert.doesNotMatch(multiXml, /CGDD990001|CGDD990002|23:59:59|113\.274336|测试采购员/);
    assert.equal((multiXml.match(/<w:tr(?:\s|>)/g) || []).length, 12);

    // Users can still switch multi-order delivery date strategy manually (e.g. to first).
    await page.locator('[data-strategy-key="deliveryTime"]').selectOption('first');
    assert.equal(await page.locator('[data-strategy-key="deliveryTime"]').inputValue(), 'first');
    await page.locator('#generateContract').click();
    await page.waitForFunction(() => !document.querySelector('#resultStage').hidden && document.querySelector('.pdf-preview-canvas')?.dataset.rendered === 'true');
    await page.locator('#confirmExport').check();
    const firstStrategyPromise = page.waitForEvent('download'); await page.locator('#downloadContract').click();
    const firstStrategyPath = path.join(out, 'multi-order-first-date.docx'); await (await firstStrategyPromise).saveAs(firstStrategyPath);
    const firstStrategyXml = await page.evaluate(async bytes => (await (await JSZip.loadAsync(new Uint8Array(bytes))).file('word/document.xml').async('string')), Array.from(await fs.readFile(firstStrategyPath)));
    assert.ok(firstStrategyXml.includes('>2026/12/21<'));
    assert.doesNotMatch(firstStrategyXml, /2027\/1\/15/);

    // Same multi-order layout in an Excel workbook (.xlsx) also merges cleanly.
    await page.evaluate(() => localStorage.clear());
    const multiOrderXlsx = await page.evaluate(csv => {
      const matrix = ContractCore.parseCsvMatrix(csv);
      const sheet = XLSX.utils.aoa_to_sheet(matrix);
      const book = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(book, sheet, '采购订单');
      return Array.from(new Uint8Array(XLSX.write(book, { type: 'array', bookType: 'xlsx' })));
    }, multiOrderCsv);
    await page.locator('#orderFile').setInputFiles({ name: '多张采购订单.xlsx', mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', buffer: Buffer.from(multiOrderXlsx) });
    await page.waitForFunction(() => document.querySelector('#orderFileName').textContent === '多张采购订单.xlsx');
    assert.match(await page.locator('#orderMeta').innerText(), /2 张订单 · 4 行/);
    assert.equal(await page.locator('[data-strategy-key="deliveryTime"]').inputValue(), 'merge');
    assert.equal(await page.locator('#outputName').inputValue(), '合同-迈康&虚构采购公司-2026-12-09-1920.00-CGDD990001、CGDD990002');

    // GBK-encoded CSV is decoded without garbled Chinese headers.
    const gbkCsvBytes = Buffer.from([
      // "物料编码,物料名称,数量,含税单价\r\n" in GBK
      0xce, 0xef, 0xc1, 0xcf, 0xb1, 0xe0, 0xc2, 0xeb, 0x2c,
      0xce, 0xef, 0xc1, 0xcf, 0xc3, 0xfb, 0xb3, 0xc6, 0x2c,
      0xca, 0xfd, 0xc1, 0xbf, 0x2c,
      0xba, 0xac, 0xcb, 0xb0, 0xb5, 0xa5, 0xbc, 0xdb, 0x0d, 0x0a,
      // "M01,测试,2,15.5\r\n" in GBK
      0x4d, 0x30, 0x31, 0x2c, 0xb2, 0xe2, 0xca, 0xd4, 0x2c, 0x32, 0x2c, 0x31, 0x35, 0x2e, 0x35, 0x0d, 0x0a,
    ]);
    await page.locator('#orderFile').setInputFiles({ name: 'GBK编码订单.csv', mimeType: 'text/csv', buffer: gbkCsvBytes });
    await page.waitForFunction(() => document.querySelector('#orderFileName').textContent === 'GBK编码订单.csv');
    assert.equal(await page.locator('[data-field-key="materialName"]').inputValue(), '物料名称');
    assert.match(await page.locator('#fileSummary').innerText(), /￥31\.00/);

    const kingdee = [
      '单据编号,物料编码,物料名称,采购数量,采购单位,含税单价,价税合计,交货日期,OA备货流程号,采购组织',
      'PO1,M1,商品甲,2,套,1.5,3,2026/12/18,MDST-A,杭州国源养老科技有限公司',
      'PO1,M2,商品乙,1,件,7,7,2026/12/18,MDST-A,',
      'PO2,M3,商品丙,1,个,8,8,2026/12/20,MDST-B,杭州国源养老科技有限公司',
    ].join('\n');
    await page.locator('#orderFile').setInputFiles({ name:'跨组织.csv', mimeType:'text/csv', buffer:Buffer.from(kingdee.replace('MDST-B,杭州国源养老科技有限公司','MDST-B,河北瑞朗德医疗器械科技有限公司')) });
    await page.locator('#orderOptions input[value="PO2"]').check();
    assert.equal(await page.locator('#outputParties').inputValue(),'迈康&瑞朗德');
    await page.locator('#outputParties').fill('改名&自定义');
    await page.locator('[data-manual-key="signDate"]').fill('2026-12-10');
    assert.equal(await page.locator('#outputParties').inputValue(),'改名&自定义');
    await page.locator('#clearSelectedOrders').click();
    await page.locator('#orderOptions input[value="PO1"]').check();
    assert.equal(await page.locator('#outputParties').inputValue(),'改名&国源');
    await page.locator('#outputParties').fill('迈康&国源');
    await page.locator('#selectAllOrders').click();
    await page.locator('#confirmGenerate').check();
    assert.match(await page.locator('#contractIssues').innerText(),/采购组织不同/);
    assert.equal(await page.locator('#outputParties').inputValue(),'迈康');
    assert.equal(await page.locator('#generateContract').isDisabled(),true);
    await page.locator('#orderFile').setInputFiles({ name:'金蝶采购订单.csv', mimeType:'text/csv', buffer:Buffer.from(kingdee) });
    await page.waitForFunction(()=>document.querySelector('#orderFileName').textContent==='金蝶采购订单.csv');
    await page.waitForSelector('#orderPicker');
    const orderFilter = page.locator('#orderStatusFilter');
    const visibleOrders = page.locator('#orderOptions label:visible input');
    assert.equal(await orderFilter.inputValue(),'pending');
    assert.deepEqual(await orderFilter.locator('option').allTextContents(),['全部','已操作','未操作']);
    assert.equal(await visibleOrders.count(),2);
    assert.equal(await page.locator('#orderOptions input:checked').count(), 0);
    assert.equal(await page.locator('#generateContract').isDisabled(), true);
    await page.locator('#orderOptions input[value="PO1"]').check();
    assert.match(await page.locator('#fileSummary').innerText(), /2行.*￥10\.00/);
    assert.equal(await page.locator('[data-field-key="unit"]').inputValue(), '@slash');
    assert.equal(await page.locator('[data-field-key="remark"]').inputValue(), 'OA备货流程号');
    await page.locator('#selectAllOrders').click();
    assert.match(await page.locator('#fileSummary').innerText(), /3行.*￥18\.00/);
    assert.match(await page.locator('#confirmSummary').innerText(), /杭州国源养老科技有限公司/);
    assert.equal(await page.locator('#outputParties').inputValue(),'迈康&国源');
    assert.deepEqual(await page.locator('.order-amount').allTextContents(),['合同总金额：￥10.00（＜3万）','合同总金额：￥8.00（＜3万）']);
    await page.locator('#confirmGenerate').check();
    await page.locator('#generateContract').click();
    await page.waitForSelector('#resultStage:not([hidden])');
    assert.deepEqual(await page.locator('.order-progress').allTextContents(),Array(2).fill('已生成预览，尚未下载'));
    await page.locator('#confirmExport').check();
    const kingdeeDownload = page.waitForEvent('download');
    await page.locator('#downloadContract').click();
    const kingdeePath = path.join(out,'kingdee.docx');
    const sourceDownload = await kingdeeDownload;
    assert.match(sourceDownload.suggestedFilename(),/^合同-迈康&国源-.*\.docx$/);
    await sourceDownload.saveAs(kingdeePath);
    assert.equal(await page.locator('.order-progress.downloaded').count(),2);
    assert.equal(await visibleOrders.count(),0);
    assert.equal(await page.locator('#orderOptions input:checked').count(),0);
    assert.match(await page.locator('#orderSelectionCount').innerText(),/全部订单已操作/);
    assert.match(await page.locator('#downloadNotice').innerText(),/已操作.*DOCX/);
    const kingdeePdf = page.waitForEvent('download');
    await page.locator('#downloadPdf').click();
    assert.equal((await kingdeePdf).suggestedFilename(),sourceDownload.suggestedFilename().replace(/\.docx$/, '.pdf'));
    assert.match(await page.locator('.order-progress').first().innerText(),/已操作.*DOCX、PDF/);
    const xml = await page.evaluate(async bytes => (await JSZip.loadAsync(new Uint8Array(bytes))).file('word/document.xml').async('string'), Array.from(await fs.readFile(kingdeePath)));
    assert.equal((xml.match(/MDST-A/g) || []).length, 1);
    assert.match(xml, />甲方<.*?>杭州国源养老科技有限公司<.*?>乙方</s);
    assert.match(xml, /<w:vMerge w:val="restart"[^>]*>.*MDST-A.*<w:vMerge w:val="continue"[^>]*>.*MDST-B/s);
    await page.locator('#clearSelectedOrders').click();
    assert.equal(await page.locator('#resultStage').isHidden(), true);
    assert.equal(await page.locator('#downloadContract').isDisabled(), true);
    await orderFilter.selectOption('done');
    assert.equal(await visibleOrders.count(),2);
    await page.locator('#orderOptions input[value="PO1"]').check();
    assert.match(await page.locator('#orderHistoryHint').innerText(),/PO1 已操作/);
    assert.doesNotMatch(await page.locator('#orderHistoryHint').innerText(),/PO2/);
    await page.locator('#confirmGenerate').check();
    await page.locator('#generateContract').click();
    await page.waitForSelector('#resultStage:not([hidden])');
    assert.match(await page.locator('#toastArea').innerText(),/PO1 已操作/);
    assert.equal(await page.locator('#downloadPdf').isDisabled(),true);
    await page.reload({waitUntil:'networkidle'});
    await page.locator('#orderFile').setInputFiles({name:'新版.csv',mimeType:'text/csv',buffer:Buffer.from(kingdee.replace('M1,商品甲','M1,已变更'))});
    await page.waitForSelector('.order-progress.downloaded',{state:'attached'});
    assert.equal(await orderFilter.inputValue(),'pending');
    assert.equal(await visibleOrders.count(),1);
    assert.equal(await visibleOrders.first().inputValue(),'PO1');
    await page.locator('#selectAllOrders').click();
    assert.match(await page.locator('#fileSummary').innerText(),/2行.*￥10\.00/);
    await orderFilter.selectOption('all');
    assert.equal(await visibleOrders.count(),2);
    await page.locator('#selectAllOrders').click();
    await orderFilter.selectOption('done');
    assert.equal(await visibleOrders.count(),1);
    assert.equal(await page.locator('#orderOptions input:checked').inputValue(),'PO2');
    assert.match(await page.locator('#fileSummary').innerText(),/1行.*￥8\.00/);
    assert.equal(await page.locator('.order-progress').first().textContent(),'');
    assert.match(await page.locator('.order-progress').last().innerText(),/已操作.*DOCX、PDF/);
    assert.doesNotMatch(await page.evaluate(()=>localStorage.getItem('gylsjqx-contract-order-downloads-v1')),/商品|PO1|PO2/);
    await page.locator('#orderFile').setInputFiles({name:'已完成.csv',mimeType:'text/csv',buffer:Buffer.from(kingdee.split('\n').slice(0,3).join('\n'))});
    await page.waitForFunction(()=>document.querySelector('#orderSelectionCount').textContent.includes('全部订单已操作'));
    assert.equal(await orderFilter.inputValue(),'pending');
    assert.equal(await page.locator('#orderOptions input:checked').count(),0);
    assert.equal(await page.locator('#generateContract').isDisabled(),true);
    assert.deepEqual(errors, []);
    assert.deepEqual(consoleErrors.filter(message => !message.includes('Failed to load resource: the server responded with a status of 404')), []);
    assert.deepEqual(httpErrors, []);
    assert.deepEqual(mutatingRequests, []);
    console.log(JSON.stringify({ status: 'PASS', output: out, screenshots: ['contract-sign-date-required.png', 'contract-pdf-page2.png', 'contract-legacy-preview.png', 'contract-pdfium-preview.png', 'contract-field-mapping.png', 'contract-desktop.png', 'contract-complex-upload.png', 'contract-excel.png'] }));
  } finally { await browser.close(); }
})().catch(error => { console.error(error); process.exitCode = 1; });
