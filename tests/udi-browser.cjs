const assert = require('node:assert/strict');
const fs = require('node:fs/promises');
const { inflateSync } = require('node:zlib');
const http = require('node:http');
const path = require('node:path');
const { chromium } = require(process.env.PLAYWRIGHT_MODULE || 'playwright');
const { PDFDocument, PDFName, PDFDict, PDFRawStream, PDFNumber, PrintScaling } = require('../vendor/pdf-lib.min.js');
const UdiCore = require('../udi-core.js');

const ROOT = path.resolve(__dirname, '..');
const MIME = {
  '.html': 'text/html; charset=utf-8',
  '.js': 'application/javascript; charset=utf-8',
  '.mjs': 'application/javascript; charset=utf-8',
  '.css': 'text/css; charset=utf-8',
  '.png': 'image/png',
  '.svg': 'image/svg+xml',
  '.wasm': 'application/wasm',
  '.bcmap': 'application/octet-stream',
  '.pfb': 'application/octet-stream',
  '.ttf': 'font/ttf',
};

function startStaticServer(dir) {
  return new Promise((resolve) => {
    const server = http.createServer(async (req, res) => {
      try {
        const cleanUrl = (req.url || '/').split('?')[0];
        const rel = cleanUrl === '/' ? '/index.html' : cleanUrl;
        const filePath = path.join(dir, decodeURIComponent(rel));
        if (!filePath.startsWith(dir)) {
          res.writeHead(403);
          res.end();
          return;
        }
        const bytes = await fs.readFile(filePath);
        const ext = path.extname(filePath).toLowerCase();
        res.writeHead(200, { 'Content-Type': MIME[ext] || 'application/octet-stream' });
        res.end(bytes);
      } catch (_) {
        res.writeHead(404);
        res.end('Not found');
      }
    });
    server.listen(0, '127.0.0.1', () => {
      const { port } = server.address();
      resolve({ server, url: `http://127.0.0.1:${port}/` });
    });
  });
}

async function verifyPdf(filename, sizeIds) {
  const doc = await PDFDocument.load(await fs.readFile(filename));
  assert.equal(doc.getPageCount(), sizeIds.length, '每个标签只占一页，所有标签均包含在同一个 PDF 中');
  assert.equal(doc.catalog.getOrCreateViewerPreferences().getPrintScaling(), PrintScaling.None);
  return doc.getPages().map((page, i) => {
    const preset = UdiCore.getSizePreset(sizeIds[i]);
    assert.ok(Math.abs(page.getWidth() * 25.4 / 72 - preset.widthMm) < 0.00001);
    assert.ok(Math.abs(page.getHeight() * 25.4 / 72 - preset.heightMm) < 0.00001);
    const images = page.node.Resources().lookup(PDFName.of('XObject'), PDFDict);
    assert.equal(images.keys().length, 1, '每页只放置对应的单张标签');
    const image = images.lookup(images.keys()[0], PDFRawStream);
    assert.equal(image.dict.lookup(PDFName.of('Width'), PDFNumber).asNumber(), preset.widthPx);
    assert.equal(image.dict.lookup(PDFName.of('Height'), PDFNumber).asNumber(), preset.heightPx);
    const pixels = inflateSync(image.contents);
    const corners = new Set();
    for (let offset = 0; offset < pixels.length; offset += 3) {
      if (pixels[offset] < 220 || pixels[offset + 1] > 50 || pixels[offset + 2] > 50) continue;
      const index = offset / 3;
      const x = index % preset.widthPx;
      const y = Math.floor(index / preset.widthPx);
      corners.add((x < preset.widthPx / 2 ? 'L' : 'R') + (y < preset.heightPx / 2 ? 'T' : 'B'));
    }
    assert.equal(corners.size, 4, '下载后每一页都保留该标签四角的标记');
    return Buffer.from(image.contents);
  });
}

async function buildSampleUdiPdf(page, { includeText = true } = {}) {
  return page.evaluate(async ({ includeText }) => {
    const { PDFDocument, StandardFonts, rgb } = window.PDFLib;
    const pdfDoc = await PDFDocument.create();
    const pdfPage = pdfDoc.addPage([595.28, 841.89]); // A4 portrait
    const font = await pdfDoc.embedFont(StandardFonts.Helvetica);
    const bold = await pdfDoc.embedFont(StandardFonts.HelveticaBold);

    const sns = [
      '261122C0157930001',
      '261122C0157930002',
      '261122C0157930003',
      '261122C0157930004',
      '261122C0157930005',
    ];
    const coords = [
      { x: 28, y: 740 },
      { x: 164, y: 740 },
      { x: 300, y: 740 },
      { x: 436, y: 740 },
      { x: 28, y: 650 },
    ];

    for (let i = 0; i < sns.length; i += 1) {
      const { x, y } = coords[i];
      const sn = sns[i];

      // Draw a distinct 14x14 DataMatrix-like square pattern (36x36 pt)
      const qrSize = 36;
      const qrX = x + 14;
      const qrY = y + 4;
      const cell = qrSize / 14;
      for (let r = 0; r < 14; r += 1) {
        for (let c = 0; c < 14; c += 1) {
          const isFinder = r === 0 || c === 0 || (r === 13 && c % 2 === 0) || (c === 13 && r % 2 === 0);
          const isData = ((r * 7 + c * 11 + i * 3) % 3) === 0;
          if (isFinder || isData) {
            pdfPage.drawRectangle({
              x: qrX + c * cell,
              y: qrY + r * cell,
              width: cell,
              height: cell,
              color: rgb(0, 0, 0),
            });
          }
        }
      }

      // Draw vector [UDI] box and [SN] box
      pdfPage.drawRectangle({ x, y: y + 20, width: 11, height: 7, borderWidth: 0.7, borderColor: rgb(0, 0, 0) });
      pdfPage.drawRectangle({ x: x + 48, y: y + 44, width: 10, height: 7, borderWidth: 0.7, borderColor: rgb(0, 0, 0) });

      // Four red marks surround all the label text and the code, including the outer edges.
      for (const dx of [-2, 122]) {
        for (const dy of [0, 65]) {
          pdfPage.drawRectangle({ x: x + dx, y: y + dy, width: 2, height: 2, color: rgb(1, 0, 0) });
        }
      }

      if (includeText) {
        pdfPage.drawText('AY05', { x, y: y + 56, size: 8, font: bold, color: rgb(0, 0, 0) });
        pdfPage.drawText('RLD', { x: x + 104, y: y + 57, size: 6, font: bold, color: rgb(0, 0, 0) });
        pdfPage.drawText(':2026-01-17', { x: x + 10, y: y + 45, size: 6.5, font: bold, color: rgb(0, 0, 0) });
        pdfPage.drawText(sn, { x: x + 60, y: y + 45, size: 6.5, font: bold, color: rgb(0, 0, 0) });
        pdfPage.drawText('UDI', { x: x + 1.5, y: y + 21.5, size: 4.5, font, color: rgb(0, 0, 0) });
        pdfPage.drawText('(01) 0 6975960 55059 6', { x: x + 53, y: y + 32, size: 5.5, font: bold, color: rgb(0, 0, 0) });
        pdfPage.drawText('(11) 260117', { x: x + 53, y: y + 20, size: 5.5, font: bold, color: rgb(0, 0, 0) });
        pdfPage.drawText(`(21) ${sn}`, { x: x + 53, y: y + 8, size: 5.5, font: bold, color: rgb(0, 0, 0) });
      } else {
        // Outlined/scanned simulation: pure vector rectangles representing header & text bars
        pdfPage.drawRectangle({ x, y: y + 56, width: 28, height: 7, color: rgb(0, 0, 0) });
        pdfPage.drawRectangle({ x: x + 102, y: y + 56, width: 16, height: 6, color: rgb(0, 0, 0) });
        pdfPage.drawRectangle({ x: x + 8, y: y + 45, width: 38, height: 5, color: rgb(0, 0, 0) });
        pdfPage.drawRectangle({ x: x + 60, y: y + 45, width: 58, height: 5, color: rgb(0, 0, 0) });
        pdfPage.drawRectangle({ x: x + 53, y: y + 32, width: 64, height: 5, color: rgb(0, 0, 0) });
        pdfPage.drawRectangle({ x: x + 53, y: y + 20, width: 38, height: 5, color: rgb(0, 0, 0) });
        pdfPage.drawRectangle({ x: x + 53, y: y + 8, width: 64, height: 5, color: rgb(0, 0, 0) });
      }
    }

    const bytes = await pdfDoc.save();
    return Array.from(bytes);
  }, { includeText });
}

(async () => {
  const ownServer = process.env.QA_URL ? null : await startStaticServer(ROOT);
  const baseUrl = process.env.QA_URL || ownServer.url;
  const outDir = process.env.QA_OUTPUT || '/private/tmp/udi-tool-qa';
  await fs.mkdir(outDir, { recursive: true });

  const browser = await chromium.launch({
    headless: true,
    executablePath: process.env.CHROME_PATH || '/Applications/Google Chrome.app/Contents/MacOS/Google Chrome',
  });

  const errors = [];
  try {
    const context = await browser.newContext({ acceptDownloads: true });
    // Helper page with pdf-lib to synthesize realistic UDI PDFs
    const helper = await context.newPage();
    await helper.goto(new URL('receipt-sign.html', baseUrl).href, { waitUntil: 'networkidle' });
    const textPdfBytes = Buffer.from(await buildSampleUdiPdf(helper, { includeText: true }));
    const vectorOnlyPdfBytes = Buffer.from(await buildSampleUdiPdf(helper, { includeText: false }));
    await helper.close();

    // 1. Test via homepage iframe and tool switching retention
    const page = await context.newPage();
    const downloads = [];
    page.on('download', (download) => downloads.push(download.suggestedFilename()));
    page.on('pageerror', (err) => errors.push(err.message));
    await page.route('**/*', (route) => (
      new URL(route.request().url()).origin === new URL(baseUrl).origin
        ? route.continue()
        : route.abort()
    ));

    await page.goto(baseUrl, { waitUntil: 'networkidle' });
    const udiTab = page.locator('.tool-tab[data-tool="udi"]');
    assert.equal(await udiTab.count(), 1, '首页侧边栏必须包含 UDI工具');
    assert.match(await udiTab.innerText(), /UDI工具/);
    await udiTab.click();

    const frame = page.frameLocator('iframe[data-tool="udi"]');
    await frame.locator('#pdfFile:not([disabled])').waitFor();
    assert.equal(await frame.locator('#downloadBoth').isDisabled(), true);

    await frame.locator('#pdfFile').setInputFiles({
      name: 'AY05测试标签.pdf',
      mimeType: 'application/pdf',
      buffer: textPdfBytes,
    });

    await frame.locator('#downloadBoth:not([disabled])').waitFor({ timeout: 20000 });
    assert.equal(await frame.locator('#archiveName').inputValue(), 'AY05-20260117');
    assert.equal(await frame.locator('#previewGrid .label-card').count(), 5);

    const expectedSns = [
      '261122C0157930001',
      '261122C0157930002',
      '261122C0157930003',
      '261122C0157930004',
      '261122C0157930005',
    ];
    const detectedNames = await frame.locator('#previewGrid .label-card .name-row input').evaluateAll(
      (inputs) => inputs.map((el) => el.value),
    );
    assert.deepEqual(detectedNames, expectedSns);

    // Switch preview size to 80x60mm and verify preview canvas pixel dimensions
    await frame.locator('.size-tab[data-size="80x60"]').click();
    const previewDims80 = await frame.locator('#previewGrid .label-card canvas').first().evaluate((c) => ({
      width: c.width,
      height: c.height,
    }));
    assert.deepEqual(previewDims80, { width: 945, height: 709 });

    // Switch to another tool and back: state must be preserved
    await page.locator('.tool-tab[data-tool="funds"]').click();
    await page.locator('.tool-tab[data-tool="udi"]').click();
    assert.equal(await frame.locator('#previewGrid .label-card').count(), 5);
    assert.equal(await frame.locator('#archiveName').inputValue(), 'AY05-20260117');

    // Download one PDF containing every label in both exact physical sizes.
    const bothDownloadPromise = page.waitForEvent('download');
    await frame.locator('#downloadBoth').click();
    const bothDownload = await bothDownloadPromise;
    assert.equal(bothDownload.suggestedFilename(), 'AY05-20260117.pdf');
    const bothPath = path.join(outDir, 'AY05-20260117.pdf');
    await bothDownload.saveAs(bothPath);
    const combinedImages = await verifyPdf(bothPath, [...Array(5).fill('50x30'), ...Array(5).fill('80x60')]);
    assert.notDeepEqual(combinedImages[0], combinedImages[1], '各页包含各自的二维码与 SN');

    // Each single-size download still includes all labels, in their original order.
    const single50Promise = page.waitForEvent('download');
    await frame.locator('#download50x30').click();
    const single50 = await single50Promise;
    assert.equal(single50.suggestedFilename(), 'AY05-20260117-50×30mm.pdf');
    const single50Path = path.join(outDir, 'single-50x30.pdf');
    await single50.saveAs(single50Path);
    assert.deepEqual(await verifyPdf(single50Path, Array(5).fill('50x30')), combinedImages.slice(0, 5));

    const single80Promise = page.waitForEvent('download');
    await frame.locator('#download80x60').click();
    const single80 = await single80Promise;
    assert.equal(single80.suggestedFilename(), 'AY05-20260117-80×60mm.pdf');
    const single80Path = path.join(outDir, 'single-80x60.pdf');
    await single80.saveAs(single80Path);
    assert.deepEqual(await verifyPdf(single80Path, Array(5).fill('80x60')), combinedImages.slice(5));

    const onePromise = page.waitForEvent('download');
    await frame.locator('#previewGrid .label-card').first().getByRole('button', { name: '下载此标签 PDF' }).click();
    const one = await onePromise;
    assert.equal(one.suggestedFilename(), expectedSns[0] + '.pdf');
    const onePath = path.join(outDir, 'single-label.pdf');
    await one.saveAs(onePath);
    assert.deepEqual(await verifyPdf(onePath, ['80x60']), [combinedImages[5]]);

    // 2. Test vector-only (outlined/scanned) fallback PDF + batch SN fill
    await frame.locator('#clearFiles').click();
    assert.equal(await frame.locator('#previewGrid .label-card').count(), 0);
    assert.equal(await frame.locator('#downloadBoth').isDisabled(), true);

    await frame.locator('#pdfFile').setInputFiles({
      name: 'AY05-20260117.pdf',
      mimeType: 'application/pdf',
      buffer: vectorOnlyPdfBytes,
    });
    await frame.locator('#downloadBoth:not([disabled])').waitFor({ timeout: 20000 });
    assert.equal(await frame.locator('#previewGrid .label-card').count(), 5, '无文本层 PDF 也应自动切分出 5 张标签');
    assert.equal(await frame.locator('#archiveName').inputValue(), 'AY05-20260117');
    assert.equal(await frame.locator('#batchSnBar').isHidden(), false);

    await frame.locator('#batchSnStart').fill('261122C0157930011');
    await frame.locator('#applyBatchSn').click();
    const filled = await frame.locator('#previewGrid .label-card .name-row input').evaluateAll(
      (inputs) => inputs.map((el) => el.value),
    );
    assert.deepEqual(filled, [
      '261122C0157930011',
      '261122C0157930012',
      '261122C0157930013',
      '261122C0157930014',
      '261122C0157930015',
    ]);

    const vectorPromise = page.waitForEvent('download');
    await frame.locator('#downloadBoth').click();
    const vectorDownload = await vectorPromise;
    const vectorPath = path.join(outDir, 'outlined-labels.pdf');
    await vectorDownload.saveAs(vectorPath);
    await verifyPdf(vectorPath, [...Array(5).fill('50x30'), ...Array(5).fill('80x60')]);

    // Multiple source files share the same output PDF; matching names never remove labels.
    await frame.locator('#pdfFile').setInputFiles([
      { name: '合成标签一.pdf', mimeType: 'application/pdf', buffer: textPdfBytes },
      { name: '合成标签二.pdf', mimeType: 'application/pdf', buffer: textPdfBytes },
    ]);
    await frame.locator('#downloadBoth:not([disabled])').waitFor({ timeout: 20000 });
    assert.equal(await frame.locator('#previewGrid .label-card').count(), 10);
    const multiPromise = page.waitForEvent('download');
    await frame.locator('#download50x30').click();
    const multi = await multiPromise;
    const multiPath = path.join(outDir, 'multiple-files.pdf');
    await multi.saveAs(multiPath);
    const multiImages = await verifyPdf(multiPath, Array(10).fill('50x30'));
    assert.deepEqual(multiImages.slice(0, 5), multiImages.slice(5));

    await frame.locator('body').evaluate(() => {
      window.savedPdfLib = window.PDFLib;
      window.PDFLib = null;
    });
    await frame.locator('#downloadBoth').click();
    await frame.locator('#status').filter({ hasText: 'PDF 导出组件未加载' }).waitFor();
    assert.equal(await frame.locator('#downloadBoth').isEnabled(), true);
    await frame.locator('body').evaluate(() => { window.PDFLib = window.savedPdfLib; });

    assert.equal(downloads.length, 6, '六次成功下载应各生成一个文件');
    assert.ok(downloads.every((name) => name.endsWith('.pdf')));
    assert.deepEqual(errors, [], '运行过程不得出现未捕获页面错误');
    console.log('PASS UDI PDF: exact 50x30mm/80x60mm pages, 10-page combined PDF, both single sizes, single-label PDF, image/order preservation, multi-file labels, missing-component recovery, tab retention and outlined-PDF fallback.');
  } finally {
    await browser.close();
    if (ownServer) ownServer.server.close();
  }
})().catch((error) => {
  console.error(error);
  process.exit(1);
});
