const assert = require('node:assert/strict');
const fs = require('node:fs/promises');
const http = require('node:http');
const path = require('node:path');
const { chromium } = require(process.env.PLAYWRIGHT_MODULE || 'playwright');
const JSZip = require('../vendor/jszip.min.js');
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

    // Download combined ZIP (both sizes)
    const bothDownloadPromise = page.waitForEvent('download');
    await frame.locator('#downloadBoth').click();
    const bothDownload = await bothDownloadPromise;
    assert.equal(bothDownload.suggestedFilename(), 'AY05-20260117.zip');
    const bothZipPath = path.join(outDir, 'AY05-20260117.zip');
    await bothDownload.saveAs(bothZipPath);

    const bothZip = await JSZip.loadAsync(await fs.readFile(bothZipPath));
    const entries = Object.keys(bothZip.files).filter((name) => !bothZip.files[name].dir).sort();
    assert.equal(entries.length, 10, '双尺寸压缩包应包含 2×5 = 10 张 PNG');
    for (const sn of expectedSns) {
      const png50 = await bothZip.file(`50×30mm/${sn}.png`).async('uint8array');
      const info50 = UdiCore.readPngInfo(png50);
      assert.equal(info50.width, 591);
      assert.equal(info50.height, 354);
      assert.equal(info50.dpiX, 300);
      assert.equal(info50.dpiY, 300);

      const png80 = await bothZip.file(`80×60mm/${sn}.png`).async('uint8array');
      const info80 = UdiCore.readPngInfo(png80);
      assert.equal(info80.width, 945);
      assert.equal(info80.height, 709);
      assert.equal(info80.dpiX, 300);
      assert.equal(info80.dpiY, 300);
    }

    // Verify exported PNG pixels are distinct per SN (each label has its own DataMatrix + SN)
    const first50 = await bothZip.file(`50×30mm/${expectedSns[0]}.png`).async('uint8array');
    const second50 = await bothZip.file(`50×30mm/${expectedSns[1]}.png`).async('uint8array');
    assert.notDeepEqual(Buffer.from(first50), Buffer.from(second50));

    // Download single size 50x30mm ZIP
    const single50Promise = page.waitForEvent('download');
    await frame.locator('#download50x30').click();
    const single50 = await single50Promise;
    assert.equal(single50.suggestedFilename(), 'AY05-20260117-50×30mm.zip');
    const single50Path = path.join(outDir, 'single-50x30.zip');
    await single50.saveAs(single50Path);
    const zip50 = await JSZip.loadAsync(await fs.readFile(single50Path));
    assert.deepEqual(
      Object.keys(zip50.files).filter((n) => !zip50.files[n].dir).sort(),
      expectedSns.map((sn) => `${sn}.png`),
    );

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

    assert.deepEqual(errors, [], '运行过程不得出现未捕获页面错误');
    console.log('PASS UDI tool browser E2E: 4+1 multi-label split, AY05-20260117 zip naming, SN filenames, 50x30mm (591x354@300DPI) & 80x60mm (945x709@300DPI), single-size zip, tab state retention, and outlined-PDF fallback + batch SN fill');
  } finally {
    await browser.close();
    if (ownServer) ownServer.server.close();
  }
})().catch((error) => {
  console.error(error);
  process.exit(1);
});
