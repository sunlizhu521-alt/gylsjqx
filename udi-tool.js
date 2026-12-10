(function () {
  'use strict';

  const C = window.UdiCore;
  const $ = (id) => document.getElementById(id);

  let pdfJsPromise = null;
  let legacyPdfJsPromise = null;
  let uploadVersion = 0;

  const state = {
    files: [],
    labels: [],
    activeSize: '50x30',
    margins: {
      '50x30': C.getSizePreset('50x30').defaultMarginMm,
      '80x60': C.getSizePreset('80x60').defaultMarginMm,
    },
    archiveName: '',
    busy: false,
    usedImageFallback: false,
  };

  function setStatus(message, tone = '') {
    const el = $('status');
    el.textContent = message;
    el.className = tone ? `status-${tone}` : '';
  }

  function loadPdfJs() {
    if (!pdfJsPromise) {
      pdfJsPromise = import('./vendor/pdf.min.mjs')
        .then((pdfjs) => {
          pdfjs.GlobalWorkerOptions.workerSrc = new URL('vendor/pdf.worker.min.mjs', location.href).href;
          return pdfjs;
        })
        .catch(() => loadLegacyPdfJs());
    }
    return pdfJsPromise;
  }

  function loadLegacyPdfJs() {
    if (!legacyPdfJsPromise) {
      legacyPdfJsPromise = new Promise((resolve, reject) => {
        const script = document.createElement('script');
        script.src = new URL('vendor/pdf-legacy-3.11.174.min.js', location.href).href;
        script.onload = () => {
          const pdfjs = window.pdfjsLib;
          if (!pdfjs || typeof pdfjs.getDocument !== 'function') {
            reject(new Error('兼容 PDF 解析器加载异常'));
            return;
          }
          pdfjs.GlobalWorkerOptions.workerSrc = new URL('vendor/pdf-legacy-3.11.174.worker.min.js', location.href).href;
          resolve(pdfjs);
        };
        script.onerror = () => reject(new Error('PDF 解析器加载失败'));
        document.head.append(script);
      });
    }
    return legacyPdfJsPromise;
  }

  async function openPdfDocument(pdfjs, bytes) {
    let lastError = null;
    for (let attempt = 0; attempt < 2; attempt += 1) {
      let loadingTask = null;
      try {
        loadingTask = pdfjs.getDocument({
          isEvalSupported: false,
          data: new Uint8Array(bytes.slice(0)),
          cMapUrl: new URL('vendor/pdfjs-cmaps/', location.href).href,
          cMapPacked: true,
          standardFontDataUrl: new URL('vendor/pdfjs-standard-fonts/', location.href).href,
          wasmUrl: new URL('vendor/pdfjs-wasm/', location.href).href,
          disableWorker: attempt > 0,
        });
        return await loadingTask.promise;
      } catch (error) {
        lastError = error;
        if (loadingTask && typeof loadingTask.destroy === 'function') {
          try { await loadingTask.destroy(); } catch (_) {}
        }
      }
    }
    throw lastError || new Error('无法读取该 PDF 文件');
  }

  function extractViewportTextItems(pdfjs, textContent, viewport) {
    const items = [];
    for (const raw of textContent.items || []) {
      const str = String(raw.str || '').trim();
      if (!str) continue;
      const tx = pdfjs.Util.transform(viewport.transform, raw.transform);
      const fontHeight = Math.max(1, Math.hypot(tx[2], tx[3]) || Math.abs(tx[0]) || 8);
      const width = Math.max(0, (raw.width || 0) * viewport.scale);
      const x = tx[4];
      const y = tx[5] - fontHeight;
      items.push({ text: str, x, y, width, height: fontHeight });
    }
    return items;
  }

  async function renderPageToCanvas(page, scale) {
    const viewport = page.getViewport({ scale });
    const canvas = document.createElement('canvas');
    canvas.width = Math.max(1, Math.round(viewport.width));
    canvas.height = Math.max(1, Math.round(viewport.height));
    const ctx = canvas.getContext('2d', { willReadFrequently: true });
    ctx.fillStyle = '#ffffff';
    ctx.fillRect(0, 0, canvas.width, canvas.height);
    await page.render({ canvasContext: ctx, viewport }).promise;
    return { canvas, ctx, viewport };
  }

  function cropHighResLabel(hiCanvas, normBounds) {
    // Expand slightly around normalized analysis bounds, then tighten on high-res pixels
    const padX = Math.max(4, Math.round(hiCanvas.width * 0.004));
    const padY = Math.max(4, Math.round(hiCanvas.height * 0.004));
    const rx = Math.max(0, Math.floor(normBounds.x * hiCanvas.width) - padX);
    const ry = Math.max(0, Math.floor(normBounds.y * hiCanvas.height) - padY);
    const rr = Math.min(hiCanvas.width, Math.ceil((normBounds.x + normBounds.width) * hiCanvas.width) + padX);
    const rb = Math.min(hiCanvas.height, Math.ceil((normBounds.y + normBounds.height) * hiCanvas.height) + padY);
    const rw = Math.max(1, rr - rx);
    const rh = Math.max(1, rb - ry);

    const hiCtx = hiCanvas.getContext('2d', { willReadFrequently: true });
    const regionData = hiCtx.getImageData(rx, ry, rw, rh);
    const tight = tightenRegionPixels(regionData.data, rw, rh, 244, 3);

    const sx = rx + tight.x;
    const sy = ry + tight.y;
    const sw = tight.width;
    const sh = tight.height;

    const crop = document.createElement('canvas');
    crop.width = sw;
    crop.height = sh;
    const cropCtx = crop.getContext('2d');
    cropCtx.fillStyle = '#ffffff';
    cropCtx.fillRect(0, 0, sw, sh);
    cropCtx.drawImage(hiCanvas, sx, sy, sw, sh, 0, 0, sw, sh);
    return crop;
  }

  function tightenRegionPixels(rgba, width, height, whiteThreshold, padPx) {
    let minX = width;
    let maxX = -1;
    let minY = height;
    let maxY = -1;
    for (let y = 0; y < height; y += 1) {
      const rowOffset = y * width * 4;
      for (let x = 0; x < width; x += 1) {
        const idx = rowOffset + x * 4;
        if (rgba[idx + 3] < 20) continue;
        if (rgba[idx] < whiteThreshold || rgba[idx + 1] < whiteThreshold || rgba[idx + 2] < whiteThreshold) {
          if (x < minX) minX = x;
          if (x > maxX) maxX = x;
          if (y < minY) minY = y;
          if (y > maxY) maxY = y;
        }
      }
    }
    if (minX > maxX || minY > maxY) {
      return { x: 0, y: 0, width, height };
    }
    const left = Math.max(0, minX - padPx);
    const top = Math.max(0, minY - padPx);
    const right = Math.min(width, maxX + 1 + padPx);
    const bottom = Math.min(height, maxY + 1 + padPx);
    return { x: left, y: top, width: right - left, height: bottom - top };
  }

  function renderSizedCanvas(cropCanvas, sizeId, marginMm) {
    const preset = C.getSizePreset(sizeId);
    const out = document.createElement('canvas');
    out.width = preset.widthPx;
    out.height = preset.heightPx;
    const ctx = out.getContext('2d');
    ctx.fillStyle = '#ffffff';
    ctx.fillRect(0, 0, out.width, out.height);

    const marginPx = C.mmToPx(marginMm, C.DPI);
    const rect = C.computeFitRect(cropCanvas.width, cropCanvas.height, out.width, out.height, marginPx);
    ctx.imageSmoothingEnabled = true;
    ctx.imageSmoothingQuality = 'high';
    ctx.drawImage(cropCanvas, 0, 0, cropCanvas.width, cropCanvas.height, rect.x, rect.y, rect.width, rect.height);
    return out;
  }

  async function canvasToDpiPngBytes(canvas) {
    const blob = await new Promise((resolve, reject) => {
      canvas.toBlob((result) => {
        if (result) resolve(result);
        else reject(new Error('PNG 图像生成失败'));
      }, 'image/png');
    });
    const raw = new Uint8Array(await blob.arrayBuffer());
    return C.injectPngDpi(raw, C.DPI);
  }

  function triggerBlobDownload(blob, filename) {
    const url = URL.createObjectURL(blob);
    const anchor = document.createElement('a');
    anchor.href = url;
    anchor.download = filename;
    document.body.append(anchor);
    anchor.click();
    anchor.remove();
    setTimeout(() => URL.revokeObjectURL(url), 10000);
  }

  function updateControls() {
    const hasLabels = state.labels.length > 0;
    const disabled = state.busy || !hasLabels;
    $('archiveName').disabled = disabled;
    $('marginMm').disabled = disabled;
    $('downloadBoth').disabled = disabled;
    $('download50x30').disabled = disabled;
    $('download80x60').disabled = disabled;
    $('clearFiles').disabled = state.busy || (!state.files.length && !hasLabels);
    $('previewSection').hidden = !hasLabels;

    const archive = C.sanitizeFilename($('archiveName').value || state.archiveName, 'UDI标签');
    $('downloadBoth').textContent = hasLabels
      ? `一键下载两种尺寸压缩包（${archive}.zip）`
      : '一键下载两种尺寸压缩包（ZIP）';

    const preset = C.getSizePreset(state.activeSize);
    $('sizeSpecPill').textContent = `当前预览：${preset.label}（${preset.widthPx}×${preset.heightPx} px · ${C.DPI} DPI）`;
    $('countPill').textContent = `共 ${state.labels.length} 张标签`;

    document.querySelectorAll('.size-tab').forEach((btn) => {
      const active = btn.dataset.size === state.activeSize;
      btn.classList.toggle('active', active);
      btn.setAttribute('aria-selected', String(active));
    });
  }

  function renderPreviewCards() {
    const grid = $('previewGrid');
    grid.innerHTML = '';
    if (!state.labels.length) return;

    const resolved = C.resolveUniqueFilenames(state.labels.map((item) => item.filename));
    const marginMm = state.margins[state.activeSize];
    const preset = C.getSizePreset(state.activeSize);

    state.labels.forEach((label, idx) => {
      const card = document.createElement('article');
      card.className = 'label-card';
      card.dataset.index = String(idx);

      const head = document.createElement('div');
      head.className = 'label-card-head';
      const leftMeta = [
        `#${idx + 1}`,
        `第 ${label.pageNumber} 页`,
        label.model ? `型号 ${label.model}` : '',
        label.dateRaw ? `日期 ${label.dateRaw}` : '',
      ].filter(Boolean).join(' · ');
      head.innerHTML = `<span>${escapeHtml(leftMeta)}</span><span>${preset.label}</span>`;

      const box = document.createElement('div');
      box.className = 'label-preview-box';
      const sized = renderSizedCanvas(label.cropCanvas, state.activeSize, marginMm);
      sized.setAttribute('aria-label', `${resolved[idx].unique} ${preset.label} 预览`);
      box.append(sized);

      const nameRow = document.createElement('div');
      nameRow.className = 'name-row';
      const input = document.createElement('input');
      input.type = 'text';
      input.value = label.filename;
      input.setAttribute('aria-label', `第 ${idx + 1} 张标签文件名`);
      input.addEventListener('input', () => {
        label.filename = input.value;
        refreshDuplicateHints();
      });
      const ext = document.createElement('span');
      ext.className = 'ext';
      ext.textContent = '.png';
      nameRow.append(input, ext);

      const meta = document.createElement('div');
      meta.className = 'card-meta';
      const hint = document.createElement('span');
      hint.className = 'dup-hint';
      hint.textContent = resolved[idx].duplicated
        ? `重名将自动导出为 ${resolved[idx].unique}.png`
        : `导出名：${resolved[idx].unique}.png`;

      const singleBtn = document.createElement('button');
      singleBtn.type = 'button';
      singleBtn.textContent = '下载此图';
      singleBtn.addEventListener('click', () => downloadSingleLabel(idx));

      meta.append(hint, singleBtn);
      card.append(head, box, nameRow, meta);
      grid.append(card);
    });
  }

  function refreshDuplicateHints() {
    const resolved = C.resolveUniqueFilenames(state.labels.map((item) => item.filename));
    document.querySelectorAll('#previewGrid .label-card').forEach((card, idx) => {
      const hint = card.querySelector('.dup-hint');
      if (!hint || !resolved[idx]) return;
      hint.textContent = resolved[idx].duplicated
        ? `重名将自动导出为 ${resolved[idx].unique}.png`
        : `导出名：${resolved[idx].unique}.png`;
    });
  }

  function escapeHtml(text) {
    return String(text || '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;');
  }

  async function processFiles(fileList) {
    const picked = [...(fileList || [])];
    if (!picked.length) return;
    const pdfs = picked.filter((f) => /\.pdf$/i.test(f.name) || f.type === 'application/pdf');
    if (!pdfs.length) {
      setStatus('请上传 PDF 格式的 UDI 标签文件。', 'error');
      return;
    }

    const version = ++uploadVersion;
    state.busy = true;
    state.files = pdfs;
    state.labels = [];
    state.usedImageFallback = false;
    $('fileInfo').textContent = `已选择 ${pdfs.length} 个文件：${pdfs.map((f) => f.name).join('、')}`;
    $('previewGrid').innerHTML = '';
    updateControls();
    setStatus('正在解析 PDF 并高精度切分标签，请稍候…');

    try {
      const pdfjs = await loadPdfJs();
      if (version !== uploadVersion) return;

      const allLabels = [];
      let totalPages = 0;

      for (const file of pdfs) {
        const bytes = new Uint8Array(await file.arrayBuffer());
        if (version !== uploadVersion) return;

        const doc = await openPdfDocument(pdfjs, bytes);
        if (version !== uploadVersion) {
          try { await doc.destroy(); } catch (_) {}
          return;
        }

        totalPages += doc.numPages;

        for (let p = 1; p <= doc.numPages; p += 1) {
          setStatus(`正在处理 ${file.name}（第 ${p} / ${doc.numPages} 页）…`);
          const page = await doc.getPage(p);
          if (version !== uploadVersion) {
            try { await doc.destroy(); } catch (_) {}
            return;
          }

          const baseViewport = page.getViewport({ scale: 1 });
          const analysisScale = Math.min(2.2, Math.max(1.5, 1600 / Math.max(baseViewport.width, baseViewport.height)));
          const { canvas: analysisCanvas, ctx: analysisCtx, viewport: analysisViewport } = await renderPageToCanvas(page, analysisScale);
          const textContent = await page.getTextContent();
          const textItems = extractViewportTextItems(pdfjs, textContent, analysisViewport);
          if (!textItems.length) state.usedImageFallback = true;

          const imageData = analysisCtx.getImageData(0, 0, analysisCanvas.width, analysisCanvas.height);
          const detected = C.detectPageLabels({
            width: analysisCanvas.width,
            height: analysisCanvas.height,
            rgba: imageData.data,
            textItems,
          });
          analysisCanvas.width = 0;
          analysisCanvas.height = 0;

          if (detected.length > 0) {
            const maxDim = Math.max(baseViewport.width, baseViewport.height);
            const hiScale = Math.min(8, Math.max(4, Math.floor((5600 / maxDim) * 10) / 10));
            const { canvas: hiCanvas } = await renderPageToCanvas(page, hiScale);
            if (version !== uploadVersion) {
              hiCanvas.width = 0;
              hiCanvas.height = 0;
              try { await doc.destroy(); } catch (_) {}
              return;
            }

            for (const item of detected) {
              const cropCanvas = cropHighResLabel(hiCanvas, item.normBounds);
              const seqIdx = allLabels.length + 1;
              allLabels.push({
                sourceFile: file.name,
                pageNumber: p,
                cropCanvas,
                sn: item.sn,
                model: item.model,
                dateRaw: item.dateRaw,
                dateCompact: item.dateCompact,
                filename: item.sn || `标签-${String(seqIdx).padStart(3, '0')}`,
              });
            }

            hiCanvas.width = 0;
            hiCanvas.height = 0;
          }
          if (typeof page.cleanup === 'function') page.cleanup();
        }

        try { await doc.destroy(); } catch (_) {}
      }

      if (version !== uploadVersion) return;

      if (!allLabels.length) {
        state.busy = false;
        updateControls();
        setStatus('未在 PDF 中检测到有效标签内容，请确认上传的 PDF 页面包含可见标签。', 'error');
        return;
      }

      state.labels = allLabels;
      state.archiveName = C.buildArchiveName(allLabels, pdfs[0].name);
      $('archiveName').value = state.archiveName;
      $('marginMm').value = String(state.margins[state.activeSize]);

      const missingSnCount = allLabels.filter((item) => !item.sn).length;
      $('batchSnBar').hidden = missingSnCount === 0 && !state.usedImageFallback;
      if (allLabels[0]?.sn) $('batchSnStart').value = allLabels[0].sn;

      state.busy = false;
      updateControls();
      renderPreviewCards();

      const summaryParts = [
        `共解析 ${totalPages} 页，识别 ${allLabels.length} 张 UDI 标签`,
        `压缩包名：${state.archiveName}.zip`,
      ];
      if (missingSnCount > 0) {
        summaryParts.push(`其中 ${missingSnCount} 张未识别到 SN 文本（可能为图片/转曲 PDF），可在下方手工修改或批量填充文件名`);
        setStatus(`${summaryParts.join('；')}。`, 'warn');
      } else {
        setStatus(`${summaryParts.join('；')}。请确认下方预览与文件名后点击下载。`);
      }
    } catch (error) {
      if (version !== uploadVersion) return;
      state.busy = false;
      state.labels = [];
      updateControls();
      setStatus(`解析失败：${error && error.message ? error.message : String(error)}`, 'error');
    }
  }

  async function downloadSingleLabel(idx) {
    const label = state.labels[idx];
    if (!label || state.busy) return;
    try {
      const resolved = C.resolveUniqueFilenames(state.labels.map((item) => item.filename));
      const name = `${resolved[idx].unique}.png`;
      const marginMm = state.margins[state.activeSize];
      const canvas = renderSizedCanvas(label.cropCanvas, state.activeSize, marginMm);
      const pngBytes = await canvasToDpiPngBytes(canvas);
      triggerBlobDownload(new Blob([pngBytes], { type: 'image/png' }), name);
      setStatus(`已导出单张标签：${name}（${C.getSizePreset(state.activeSize).label} · ${C.DPI} DPI）。`);
    } catch (error) {
      setStatus(`单张导出失败：${error && error.message ? error.message : String(error)}`, 'error');
    }
  }

  async function downloadZip(mode) {
    if (!state.labels.length || state.busy) return;
    if (typeof window.JSZip !== 'function') {
      setStatus('压缩组件未加载，请刷新页面后重试。', 'error');
      return;
    }

    const version = uploadVersion;
    state.busy = true;
    updateControls();

    try {
      const zip = new window.JSZip();
      const baseArchive = C.sanitizeFilename($('archiveName').value || state.archiveName, 'UDI标签');
      const resolved = C.resolveUniqueFilenames(state.labels.map((item) => item.filename));
      const presets = mode === 'both' ? C.SIZE_PRESETS : [C.getSizePreset(mode)];
      const totalSteps = presets.length * state.labels.length;
      let done = 0;

      for (const preset of presets) {
        const marginMm = state.margins[preset.id];
        const folder = mode === 'both' ? zip.folder(preset.folder) : zip;
        for (let i = 0; i < state.labels.length; i += 1) {
          if (version !== uploadVersion) return;
          const label = state.labels[i];
          const canvas = renderSizedCanvas(label.cropCanvas, preset.id, marginMm);
          const pngBytes = await canvasToDpiPngBytes(canvas);
          folder.file(`${resolved[i].unique}.png`, pngBytes);
          done += 1;
          setStatus(`正在生成高清 PNG（${done} / ${totalSteps}）…`);
        }
      }

      if (version !== uploadVersion) return;
      setStatus('正在打包 ZIP 压缩包…');
      const blob = await zip.generateAsync({ type: 'blob', compression: 'DEFLATE', compressionOptions: { level: 6 } });
      if (version !== uploadVersion) return;

      const zipFilename = mode === 'both'
        ? `${baseArchive}.zip`
        : `${baseArchive}-${presets[0].label}.zip`;
      triggerBlobDownload(blob, zipFilename);

      state.busy = false;
      updateControls();
      const detail = mode === 'both'
        ? `含 50×30mm 和 80×60mm 两个文件夹，各 ${state.labels.length} 张 300 DPI PNG`
        : `含 ${state.labels.length} 张 ${presets[0].label}（300 DPI PNG）`;
      setStatus(`已开始下载：${zipFilename}（${detail}）。`);
    } catch (error) {
      if (version !== uploadVersion) return;
      state.busy = false;
      updateControls();
      setStatus(`打包下载失败：${error && error.message ? error.message : String(error)}`, 'error');
    }
  }

  function clearAll() {
    uploadVersion += 1;
    state.busy = false;
    state.files = [];
    state.labels = [];
    state.archiveName = '';
    state.usedImageFallback = false;
    $('pdfFile').value = '';
    $('archiveName').value = '';
    $('fileInfo').textContent = '未选择 PDF 文件';
    $('previewGrid').innerHTML = '';
    $('batchSnBar').hidden = true;
    updateControls();
    setStatus('已清空，请重新上传 UDI PDF 文件。');
  }

  function init() {
    if (!C) {
      setStatus('UDI 核心模块未加载，请刷新页面重试。', 'error');
      return;
    }

    const fileInput = $('pdfFile');
    const dropZone = $('dropZone');
    fileInput.disabled = false;

    fileInput.addEventListener('change', () => {
      if (fileInput.files && fileInput.files.length) processFiles(fileInput.files);
    });

    dropZone.addEventListener('dragover', (event) => {
      event.preventDefault();
      dropZone.classList.add('drag');
    });
    dropZone.addEventListener('dragleave', () => dropZone.classList.remove('drag'));
    dropZone.addEventListener('drop', (event) => {
      event.preventDefault();
      dropZone.classList.remove('drag');
      if (event.dataTransfer && event.dataTransfer.files && event.dataTransfer.files.length) {
        processFiles(event.dataTransfer.files);
      }
    });

    $('archiveName').addEventListener('input', () => {
      state.archiveName = $('archiveName').value;
      updateControls();
    });

    document.querySelectorAll('.size-tab').forEach((btn) => {
      btn.addEventListener('click', () => {
        const nextSize = btn.dataset.size;
        if (!nextSize || nextSize === state.activeSize) return;
        state.activeSize = nextSize;
        $('marginMm').value = String(state.margins[nextSize]);
        updateControls();
        renderPreviewCards();
      });
    });

    $('marginMm').addEventListener('input', () => {
      const value = Number($('marginMm').value);
      if (!Number.isFinite(value) || value < 0 || value > 10) return;
      state.margins[state.activeSize] = value;
      renderPreviewCards();
    });

    $('applyBatchSn').addEventListener('click', () => {
      const start = $('batchSnStart').value.trim();
      if (!start || !state.labels.length) return;
      state.labels.forEach((label, idx) => {
        label.filename = C.incrementSerialNumber(start, idx);
      });
      renderPreviewCards();
      setStatus(`已按起始 SN「${start}」依次填充 ${state.labels.length} 张标签名称。`);
    });

    $('downloadBoth').addEventListener('click', () => downloadZip('both'));
    $('download50x30').addEventListener('click', () => downloadZip('50x30'));
    $('download80x60').addEventListener('click', () => downloadZip('80x60'));
    $('clearFiles').addEventListener('click', clearAll);

    updateControls();
    setStatus('请上传 UDI PDF 文件，上传后自动识别切分并预览 50×30mm 与 80×60mm 效果。');
  }

  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', init);
  else init();
})();
