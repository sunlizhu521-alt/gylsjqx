const test = require('node:test');
const assert = require('node:assert/strict');
const C = require('../udi-core.js');

function createBlankRgba(width, height) {
  const data = new Uint8ClampedArray(width * height * 4);
  data.fill(255);
  return data;
}

function fillRect(rgba, imgW, x, y, w, h, gray = 0) {
  for (let py = y; py < y + h; py += 1) {
    for (let px = x; px < x + w; px += 1) {
      const idx = (py * imgW + px) * 4;
      rgba[idx] = gray;
      rgba[idx + 1] = gray;
      rgba[idx + 2] = gray;
      rgba[idx + 3] = 255;
    }
  }
}

// Minimal valid 1x1 PNG bytes (8-byte sig + IHDR + IDAT + IEND)
const MINIMAL_PNG = Uint8Array.from([
  137, 80, 78, 71, 13, 10, 26, 10,
  0, 0, 0, 13, 73, 72, 68, 82, 0, 0, 0, 1, 0, 0, 0, 1, 8, 2, 0, 0, 0, 144, 119, 83, 222,
  0, 0, 0, 12, 73, 68, 65, 84, 8, 215, 99, 248, 255, 255, 63, 0, 5, 254, 2, 254, 220, 204, 89, 231,
  0, 0, 0, 0, 73, 69, 78, 68, 174, 66, 96, 130,
]);

test('size presets match 50x30mm and 80x60mm at 300 DPI and computeFitRect preserves aspect ratio', () => {
  const s50 = C.getSizePreset('50x30');
  const s80 = C.getSizePreset('80x60');
  assert.equal(s50.widthPx, 591);
  assert.equal(s50.heightPx, 354);
  assert.equal(s80.widthPx, 945);
  assert.equal(s80.heightPx, 709);

  // Source aspect ratio 2:1 placed into 50x30 and 80x60 without stretching
  const fit50 = C.computeFitRect(400, 200, 591, 354, 18);
  assert.equal(Math.abs((fit50.width / fit50.height) - 2) < 0.02, true);
  assert.equal(fit50.x >= 18, true);
  assert.equal(fit50.y >= 18, true);

  const fit80 = C.computeFitRect(400, 200, 945, 709, 30);
  assert.equal(Math.abs((fit80.width / fit80.height) - 2) < 0.02, true);
  assert.equal(fit80.x + fit80.width <= 945 - 29, true);
});

test('parseLabelMetadata extracts AY05, 20260117, and SN even when [SN] box is drawn as vector art', () => {
  const meta = C.parseLabelMetadata([
    { text: 'AY05', x: 10, y: 10, width: 32, height: 10 },
    { text: 'RLD', x: 150, y: 11, width: 20, height: 8 },
    { text: ':2026-01-17', x: 18, y: 26, width: 55, height: 8 },
    { text: '261122C0157930001', x: 92, y: 26, width: 80, height: 8 },
    { text: 'UDI', x: 8, y: 52, width: 14, height: 6 },
    { text: '(01) 0 6975960 55059 6', x: 78, y: 44, width: 90, height: 8 },
    { text: '(11) 260117', x: 78, y: 58, width: 50, height: 8 },
    { text: '(21) 261122C0157930001', x: 78, y: 72, width: 95, height: 8 },
  ]);

  assert.equal(meta.model, 'AY05');
  assert.equal(meta.dateRaw, '2026-01-17');
  assert.equal(meta.dateCompact, '20260117');
  assert.equal(meta.sn, '261122C0157930001');
  assert.equal(C.buildArchiveName([meta], 'raw.pdf'), 'AY05-20260117');
});

test('parseLabelMetadata falls back to (11) YYMMDD date and explicit SN marker', () => {
  const meta = C.parseLabelMetadata([
    { text: 'BX12', x: 10, y: 10, width: 30, height: 10 },
    { text: 'SN', x: 60, y: 26, width: 14, height: 8 },
    { text: '998877A00042', x: 80, y: 26, width: 70, height: 8 },
    { text: '(11) 260905', x: 78, y: 58, width: 50, height: 8 },
  ]);
  assert.equal(meta.model, 'BX12');
  assert.equal(meta.dateCompact, '20260905');
  assert.equal(meta.sn, '998877A00042');
  assert.equal(C.buildArchiveName([meta]), 'BX12-20260905');
});

test('detectPageLabels splits 4+1 multi-label grid accurately with fragmented text tokens', () => {
  const W = 800;
  const H = 600;
  const rgba = createBlankRgba(W, H);
  const textItems = [];

  const positions = [
    { x: 40, y: 40, sn: '261122C0157930001' },
    { x: 220, y: 40, sn: '261122C0157930002' },
    { x: 400, y: 40, sn: '261122C0157930003' },
    { x: 580, y: 40, sn: '261122C0157930004' },
    { x: 40, y: 200, sn: '261122C0157930005' },
  ];

  for (const pos of positions) {
    // Draw header, date/SN row, and square DataMatrix QR block inside each label (150x90)
    fillRect(rgba, W, pos.x, pos.y, 150, 12, 0);
    fillRect(rgba, W, pos.x, pos.y + 18, 150, 10, 0);
    fillRect(rgba, W, pos.x, pos.y + 34, 14, 12, 0); // [UDI]
    fillRect(rgba, W, pos.x + 18, pos.y + 34, 48, 48, 0); // DataMatrix
    fillRect(rgba, W, pos.x + 72, pos.y + 36, 78, 44, 0); // HRI lines

    textItems.push(
      { text: 'AY05', x: pos.x, y: pos.y, width: 26, height: 10 },
      { text: 'RLD', x: pos.x + 130, y: pos.y, width: 18, height: 8 },
      { text: ':2026-01-17', x: pos.x + 10, y: pos.y + 18, width: 48, height: 8 },
      { text: pos.sn, x: pos.x + 72, y: pos.y + 18, width: 76, height: 8 },
      // Fragmented (21) token to ensure merging handles split PDF runs
      { text: '(', x: pos.x + 72, y: pos.y + 68, width: 4, height: 8 },
      { text: '21', x: pos.x + 76, y: pos.y + 68, width: 10, height: 8 },
      { text: ')', x: pos.x + 86, y: pos.y + 68, width: 4, height: 8 },
      { text: pos.sn, x: pos.x + 92, y: pos.y + 68, width: 58, height: 8 },
    );
  }

  const labels = C.detectPageLabels({ width: W, height: H, rgba, textItems });
  assert.equal(labels.length, 5);
  assert.deepEqual(
    labels.map((item) => item.sn),
    ['261122C0157930001', '261122C0157930002', '261122C0157930003', '261122C0157930004', '261122C0157930005'],
  );
  for (let i = 0; i < positions.length; i += 1) {
    assert.equal(labels[i].model, 'AY05');
    assert.equal(labels[i].dateCompact, '20260117');
    assert.ok(Math.abs(labels[i].bounds.x - positions[i].x) <= 3);
    assert.ok(Math.abs(labels[i].bounds.y - positions[i].y) <= 3);
    assert.ok(Math.abs(labels[i].bounds.width - 150) <= 6);
    assert.ok(Math.abs(labels[i].bounds.height - 82) <= 6);
  }
});

test('detectPageLabels falls back to pure image projection when PDF has no text layer (outlined/scanned)', () => {
  const W = 800;
  const H = 600;
  const rgba = createBlankRgba(W, H);
  // 2 rows x 2 cols of vector/scanned labels with internal 4px line gaps and 40px inter-label gaps
  const boxes = [
    [60, 50],
    [320, 50],
    [60, 220],
    [320, 220],
  ];
  for (const [x, y] of boxes) {
    fillRect(rgba, W, x, y, 160, 12, 0);
    fillRect(rgba, W, x, y + 16, 160, 10, 0);
    fillRect(rgba, W, x, y + 30, 52, 52, 0);
    fillRect(rgba, W, x + 58, y + 32, 102, 48, 0);
  }

  const labels = C.detectPageLabels({ width: W, height: H, rgba, textItems: [] });
  assert.equal(labels.length, 4);
  assert.ok(labels.every((item) => item.bounds.width >= 158 && item.bounds.height >= 80));
});

test('resolveUniqueFilenames deduplicates collisions and sanitizes illegal characters', () => {
  const resolved = C.resolveUniqueFilenames(['261122C0157930001', '261122C0157930001', 'A/B:C', '']);
  assert.deepEqual(
    resolved.map((r) => r.unique),
    ['261122C0157930001', '261122C0157930001-2', 'A-B-C', '标签-004'],
  );
  assert.equal(resolved[0].duplicated, false);
  assert.equal(resolved[1].duplicated, true);
});

test('incrementSerialNumber increments trailing numeric suffix preserving zero padding', () => {
  assert.equal(C.incrementSerialNumber('261122C0157930001', 0), '261122C0157930001');
  assert.equal(C.incrementSerialNumber('261122C0157930001', 4), '261122C0157930005');
  assert.equal(C.incrementSerialNumber('SN0009', 1), 'SN0010');
});

test('injectPngDpi inserts a valid 300 DPI pHYs chunk with matching CRC32', () => {
  const withDpi = C.injectPngDpi(MINIMAL_PNG, 300);
  const info = C.readPngInfo(withDpi);
  assert.ok(info);
  assert.equal(info.width, 1);
  assert.equal(info.height, 1);
  assert.equal(info.unit, 1);
  assert.equal(info.ppmX, 11811);
  assert.equal(info.ppmY, 11811);
  assert.equal(info.dpiX, 300);
  assert.equal(info.dpiY, 300);

  // Re-injecting replaces the existing pHYs chunk cleanly without duplication
  const replaced = C.injectPngDpi(withDpi, 600);
  const info600 = C.readPngInfo(replaced);
  assert.equal(info600.dpiX, 600);
  assert.equal(replaced.length, withDpi.length);
});
