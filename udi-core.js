(function (root, factory) {
  const api = factory();
  if (typeof module === 'object' && module.exports) module.exports = api;
  if (root) root.UdiCore = api;
})(typeof globalThis !== 'undefined' ? globalThis : this, function () {
  'use strict';

  const DPI = 300;
  const MM_PER_INCH = 25.4;
  const PIXELS_PER_METER = Math.round(DPI / (MM_PER_INCH / 1000));

  function mmToPx(mm, dpi = DPI) {
    return Math.max(1, Math.round((Number(mm) / MM_PER_INCH) * dpi));
  }

  const SIZE_PRESETS = [
    {
      id: '50x30',
      label: '50×30mm',
      folder: '50×30mm',
      widthMm: 50,
      heightMm: 30,
      widthPx: mmToPx(50, DPI),
      heightPx: mmToPx(30, DPI),
      defaultMarginMm: 1.5,
    },
    {
      id: '80x60',
      label: '80×60mm',
      folder: '80×60mm',
      widthMm: 80,
      heightMm: 60,
      widthPx: mmToPx(80, DPI),
      heightPx: mmToPx(60, DPI),
      defaultMarginMm: 2.5,
    },
  ];

  function getSizePreset(id) {
    return SIZE_PRESETS.find((preset) => preset.id === id) || SIZE_PRESETS[0];
  }

  function sanitizeFilename(value, fallback = 'UDI') {
    const cleaned = String(value || '')
      .replace(/[\u0000-\u001f<>:"/\\|?*]+/g, '-')
      .replace(/\s+/g, ' ')
      .trim()
      .replace(/^[.\s-]+|[.\s-]+$/g, '');
    return cleaned || fallback;
  }

  function stripPdfExtension(filename) {
    return String(filename || '').replace(/\.pdf$/i, '').trim();
  }

  function computeFitRect(srcWidth, srcHeight, dstWidth, dstHeight, marginPx = 0) {
    if (srcWidth <= 0 || srcHeight <= 0 || dstWidth <= 0 || dstHeight <= 0) {
      return { x: 0, y: 0, width: 0, height: 0, scale: 0 };
    }
    const maxMarginX = Math.floor((dstWidth - 2) / 2);
    const maxMarginY = Math.floor((dstHeight - 2) / 2);
    const padX = Math.max(0, Math.min(marginPx, maxMarginX));
    const padY = Math.max(0, Math.min(marginPx, maxMarginY));
    const availW = Math.max(1, dstWidth - padX * 2);
    const availH = Math.max(1, dstHeight - padY * 2);
    const scale = Math.min(availW / srcWidth, availH / srcHeight);
    const width = Math.max(1, Math.round(srcWidth * scale));
    const height = Math.max(1, Math.round(srcHeight * scale));
    const x = Math.round((dstWidth - width) / 2);
    const y = Math.round((dstHeight - height) / 2);
    return { x, y, width, height, scale };
  }

  function clusterNumbers(values, tolerance) {
    if (!values.length) return [];
    const sorted = [...values].sort((a, b) => a - b);
    const groups = [[sorted[0]]];
    for (let i = 1; i < sorted.length; i += 1) {
      const value = sorted[i];
      const current = groups[groups.length - 1];
      const mean = current.reduce((sum, n) => sum + n, 0) / current.length;
      if (Math.abs(value - mean) <= tolerance) current.push(value);
      else groups.push([value]);
    }
    return groups.map((group) => group.reduce((sum, n) => sum + n, 0) / group.length);
  }

  function groupItemsIntoLines(items) {
    const valid = (items || [])
      .filter((item) => item && String(item.text || '').trim())
      .map((item) => ({
        text: String(item.text).trim(),
        x: Number(item.x) || 0,
        y: Number(item.y) || 0,
        width: Math.max(0, Number(item.width) || 0),
        height: Math.max(1, Number(item.height) || 8),
      }));
    if (!valid.length) return [];
    valid.sort((a, b) => (a.y - b.y) || (a.x - b.x));

    const lines = [];
    for (const item of valid) {
      const centerY = item.y + item.height / 2;
      let matched = null;
      let bestDist = Infinity;
      for (const line of lines) {
        const tol = Math.max(line.height, item.height) * 0.65;
        const dist = Math.abs(centerY - line.centerY);
        if (dist <= tol && dist < bestDist) {
          matched = line;
          bestDist = dist;
        }
      }
      if (matched) {
        matched.items.push(item);
        const top = Math.min(matched.y, item.y);
        const bottom = Math.max(matched.y + matched.height, item.y + item.height);
        matched.y = top;
        matched.height = bottom - top;
        matched.centerY = top + matched.height / 2;
      } else {
        lines.push({
          y: item.y,
          height: item.height,
          centerY,
          items: [item],
        });
      }
    }

    lines.sort((a, b) => a.y - b.y);
    for (const line of lines) {
      line.items.sort((a, b) => a.x - b.x);
      line.text = line.items.map((part) => part.text).join(' ').replace(/\s+/g, ' ').trim();
    }
    return lines;
  }

  function normalizeDateParts(year, month, day) {
    const y = Number(year);
    const m = Number(month);
    const d = Number(day);
    if (y < 2000 || y > 2099 || m < 1 || m > 12 || d < 1 || d > 31) return '';
    return `${String(y).padStart(4, '0')}${String(m).padStart(2, '0')}${String(d).padStart(2, '0')}`;
  }

  function extractDateFromText(text) {
    const full = String(text || '').match(/(?:^|[^0-9])(20\d{2})\s*[-/.年]\s*(\d{1,2})\s*[-/.月]\s*(\d{1,2})(?:日|(?![0-9]))/);
    if (full) {
      const compact = normalizeDateParts(full[1], full[2], full[3]);
      if (compact) return { raw: `${full[1]}-${full[2].padStart(2, '0')}-${full[3].padStart(2, '0')}`, compact };
    }
    return null;
  }

  function extractSnFromLines(lines) {
    // 1. Explicit SN marker on the same line
    for (const line of lines) {
      const m = line.text.match(/(?:^|[^A-Za-z0-9])SN\s*[:：]?\s*([A-Za-z0-9][A-Za-z0-9_-]{4,})/i);
      if (m) return m[1];
    }

    // 2. GS1 AI (21) serial number (exact UDI serial number standard)
    for (const line of lines) {
      const m = line.text.match(/\(\s*21\s*\)\s*([A-Za-z0-9][A-Za-z0-9_-]{4,})/);
      if (m) return m[1];
    }

    // 3. Token to the right of production date on the same line (when [SN] is drawn as vector art)
    for (const line of lines) {
      const dateMatch = line.text.match(/(?:20\d{2}\s*[-/.年]\s*\d{1,2}\s*[-/.月]\s*\d{1,2}日?)/);
      if (dateMatch) {
        const after = line.text.slice(dateMatch.index + dateMatch[0].length);
        const token = after.match(/([A-Za-z0-9][A-Za-z0-9_-]{6,})/);
        if (token) return token[1];
      }
    }

    return '';
  }

  function isExcludedModelToken(token, sn) {
    const clean = String(token || '').trim();
    if (!clean) return true;
    if (sn && clean === sn) return true;
    if (/^(?:UDI|SN|LOT|REF|QTY|EXP|MFG)$/i.test(clean)) return true;
    if (/^\(\s*\d{2}\s*\)/.test(clean)) return true;
    if (/^:?20\d{2}[-/.]\d{1,2}[-/.]\d{1,2}$/.test(clean)) return true;
    if (/^[:：\-\s]+$/.test(clean)) return true;
    if (!/[A-Za-z0-9\u4e00-\u9fa5]/.test(clean)) return true;
    return false;
  }

  function parseLabelMetadata(items) {
    const lines = groupItemsIntoLines(items);
    const sn = extractSnFromLines(lines);

    let dateInfo = null;
    for (const line of lines) {
      dateInfo = extractDateFromText(line.text);
      if (dateInfo) break;
    }
    if (!dateInfo) {
      for (const line of lines) {
        const m11 = line.text.match(/\(\s*11\s*\)\s*(\d{2})(\d{2})(\d{2})(?![0-9])/);
        if (m11) {
          const compact = normalizeDateParts(`20${m11[1]}`, m11[2], m11[3]);
          if (compact) {
            dateInfo = { raw: `20${m11[1]}-${m11[2]}-${m11[3]}`, compact };
            break;
          }
        }
      }
    }

    let model = '';
    for (const line of lines.slice(0, 2)) {
      for (const part of line.items) {
        const words = part.text.split(/\s+/).filter(Boolean);
        for (const word of words) {
          const trimmed = word.replace(/^[:：]+|[:：]+$/g, '');
          if (!isExcludedModelToken(trimmed, sn)) {
            model = trimmed;
            break;
          }
        }
        if (model) break;
      }
      if (model) break;
    }

    return {
      sn: sn || '',
      model: model || '',
      dateRaw: dateInfo ? dateInfo.raw : '',
      dateCompact: dateInfo ? dateInfo.compact : '',
      lines: lines.map((line) => line.text),
    };
  }

  function buildArchiveName(labels, fallbackFilename = '') {
    const firstModel = (labels || []).find((label) => label && label.model)?.model || '';
    const firstDate = (labels || []).find((label) => label && label.dateCompact)?.dateCompact || '';
    if (firstModel && firstDate) return sanitizeFilename(`${firstModel}-${firstDate}`, 'UDI标签');
    if (firstModel) return sanitizeFilename(firstModel, 'UDI标签');
    if (firstDate) return sanitizeFilename(`UDI-${firstDate}`, 'UDI标签');
    const base = stripPdfExtension(fallbackFilename);
    return sanitizeFilename(base || 'UDI标签', 'UDI标签');
  }

  function resolveUniqueFilenames(rawNames) {
    const seen = new Map();
    return (rawNames || []).map((name, index) => {
      const base = sanitizeFilename(name, `标签-${String(index + 1).padStart(3, '0')}`);
      const key = base.toLowerCase();
      const count = seen.get(key) || 0;
      seen.set(key, count + 1);
      if (count === 0) return { base, unique: base, duplicated: false };
      let suffix = count + 1;
      let candidate = `${base}-${suffix}`;
      while (seen.has(candidate.toLowerCase())) {
        suffix += 1;
        candidate = `${base}-${suffix}`;
      }
      seen.set(candidate.toLowerCase(), 1);
      return { base, unique: candidate, duplicated: true };
    });
  }

  function computeProjections(rgba, width, height, whiteThreshold = 244) {
    const rowCounts = new Uint32Array(height);
    const colCounts = new Uint32Array(width);
    for (let y = 0; y < height; y += 1) {
      let rowInk = 0;
      const rowOffset = y * width * 4;
      for (let x = 0; x < width; x += 1) {
        const idx = rowOffset + x * 4;
        const a = rgba[idx + 3];
        if (a < 20) continue;
        if (rgba[idx] < whiteThreshold || rgba[idx + 1] < whiteThreshold || rgba[idx + 2] < whiteThreshold) {
          rowInk += 1;
          colCounts[x] += 1;
        }
      }
      rowCounts[y] = rowInk;
    }
    return { rowCounts, colCounts };
  }

  function findBestSplitIndex(counts, start, end) {
    const lo = Math.max(0, Math.floor(start));
    const hi = Math.min(counts.length - 1, Math.ceil(end));
    if (lo >= hi) return Math.round((start + end) / 2);

    // Prefer the widest zero-ink run (pure white gutter between labels)
    let bestZeroLen = 0;
    let bestZeroMid = -1;
    let runStart = -1;
    for (let i = lo; i <= hi; i += 1) {
      if (counts[i] === 0) {
        if (runStart < 0) runStart = i;
      } else if (runStart >= 0) {
        const len = i - runStart;
        if (len > bestZeroLen) {
          bestZeroLen = len;
          bestZeroMid = Math.floor((runStart + i - 1) / 2);
        }
        runStart = -1;
      }
    }
    if (runStart >= 0) {
      const len = hi - runStart + 1;
      if (len > bestZeroLen) {
        bestZeroLen = len;
        bestZeroMid = Math.floor((runStart + hi) / 2);
      }
    }
    if (bestZeroLen > 0) return bestZeroMid;

    // Fallback: minimum-ink index closest to center
    const center = (lo + hi) / 2;
    let minVal = Infinity;
    let bestIdx = Math.round(center);
    for (let i = lo; i <= hi; i += 1) {
      const v = counts[i];
      if (v < minVal || (v === minVal && Math.abs(i - center) < Math.abs(bestIdx - center))) {
        minVal = v;
        bestIdx = i;
      }
    }
    return bestIdx;
  }

  function findTightInkBounds(rgba, imgWidth, imgHeight, box, whiteThreshold = 244, padPx = 2) {
    const x0 = Math.max(0, Math.floor(box.x));
    const y0 = Math.max(0, Math.floor(box.y));
    const x1 = Math.min(imgWidth - 1, Math.ceil(box.x + box.width) - 1);
    const y1 = Math.min(imgHeight - 1, Math.ceil(box.y + box.height) - 1);
    if (x0 > x1 || y0 > y1) return null;

    let minX = x1 + 1;
    let maxX = x0 - 1;
    let minY = y1 + 1;
    let maxY = y0 - 1;

    for (let y = y0; y <= y1; y += 1) {
      const rowOffset = y * imgWidth * 4;
      for (let x = x0; x <= x1; x += 1) {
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

    if (minX > maxX || minY > maxY) return null;
    const left = Math.max(x0, minX - padPx);
    const top = Math.max(y0, minY - padPx);
    const right = Math.min(x1 + 1, maxX + 1 + padPx);
    const bottom = Math.min(y1 + 1, maxY + 1 + padPx);
    return { x: left, y: top, width: right - left, height: bottom - top };
  }

  function mergeAdjacentTextTokens(textItems) {
    const valid = (textItems || [])
      .filter((item) => item && String(item.text || '').trim())
      .map((item) => ({
        text: String(item.text).trim(),
        x: Number(item.x) || 0,
        y: Number(item.y) || 0,
        width: Math.max(0, Number(item.width) || 0),
        height: Math.max(1, Number(item.height) || 8),
      }));
    if (!valid.length) return [];
    valid.sort((a, b) => (a.y - b.y) || (a.x - b.x));

    const lines = [];
    for (const item of valid) {
      const cy = item.y + item.height / 2;
      let target = null;
      let best = Infinity;
      for (const line of lines) {
        const tol = Math.max(line.height, item.height) * 0.65;
        const d = Math.abs(cy - line.cy);
        if (d <= tol && d < best) {
          best = d;
          target = line;
        }
      }
      if (target) {
        target.items.push(item);
        const top = Math.min(target.y, item.y);
        const bottom = Math.max(target.y + target.height, item.y + item.height);
        target.y = top;
        target.height = bottom - top;
        target.cy = top + target.height / 2;
      } else {
        lines.push({ y: item.y, height: item.height, cy, items: [item] });
      }
    }

    const merged = [];
    for (const line of lines) {
      line.items.sort((a, b) => a.x - b.x);
      let current = null;
      for (const item of line.items) {
        if (!current) {
          current = { ...item };
          continue;
        }
        const gap = item.x - (current.x + current.width);
        const maxGap = Math.max(current.height, item.height) * 1.4;
        if (gap <= maxGap) {
          const right = Math.max(current.x + current.width, item.x + item.width);
          const top = Math.min(current.y, item.y);
          const bottom = Math.max(current.y + current.height, item.y + item.height);
          const sep = gap > Math.max(current.height, item.height) * 0.25 ? ' ' : '';
          current = {
            text: `${current.text}${sep}${item.text}`,
            x: Math.min(current.x, item.x),
            y: top,
            width: right - Math.min(current.x, item.x),
            height: bottom - top,
          };
        } else {
          merged.push(current);
          current = { ...item };
        }
      }
      if (current) merged.push(current);
    }
    return merged;
  }

  function extractTextAnchors(textItems) {
    const valid = mergeAdjacentTextTokens(textItems);
    if (!valid.length) return [];

    const byPattern = [
      (item) => /^\(\s*21\s*\)/.test(item.text.trim()) || /\(\s*21\s*\)\s*[A-Za-z0-9]/.test(item.text),
      (item) => /^\(\s*01\s*\)/.test(item.text.trim()) || /\(\s*01\s*\)\s*[0-9]/.test(item.text),
      (item) => /^\(\s*11\s*\)/.test(item.text.trim()) || /\(\s*11\s*\)\s*\d{6}/.test(item.text),
      (item) => Boolean(extractDateFromText(item.text)),
      (item) => /^UDI$/i.test(item.text.trim()),
      (item) => /(?:^|[^A-Za-z0-9])SN\b/i.test(item.text.trim()),
    ];

    for (const predicate of byPattern) {
      const hits = valid.filter(predicate);
      if (hits.length > 0) {
        return hits.map((item) => ({
          x: item.x + (item.width || 0) / 2,
          y: item.y + (item.height || 0) / 2,
          item,
        }));
      }
    }
    return [];
  }

  function splitRunsByGaps(counts, minInkPerSpan = 1, gapThreshold = 8) {
    const runs = [];
    let start = -1;
    for (let i = 0; i < counts.length; i += 1) {
      if (counts[i] >= minInkPerSpan) {
        if (start < 0) start = i;
      } else if (start >= 0) {
        runs.push([start, i - 1]);
        start = -1;
      }
    }
    if (start >= 0) runs.push([start, counts.length - 1]);
    if (runs.length <= 1) return runs;

    const merged = [runs[0]];
    for (let i = 1; i < runs.length; i += 1) {
      const prev = merged[merged.length - 1];
      const next = runs[i];
      const gap = next[0] - prev[1] - 1;
      if (gap <= gapThreshold) prev[1] = next[1];
      else merged.push(next);
    }
    return merged;
  }

  function detectFallbackRegionsFromImage(rgba, width, height, whiteThreshold = 244) {
    const { rowCounts } = computeProjections(rgba, width, height, whiteThreshold);
    // Estimate reasonable gap thresholds proportional to page size (~1.4% height for rows, ~1.8% width for cols)
    const rowGapThreshold = Math.max(6, Math.round(height * 0.015));
    const colGapThreshold = Math.max(6, Math.round(width * 0.018));

    const rowRuns = splitRunsByGaps(rowCounts, 1, rowGapThreshold);
    const regions = [];
    for (const [ry0, ry1] of rowRuns) {
      if (ry1 - ry0 + 1 < 8) continue;
      const colCounts = new Uint32Array(width);
      for (let y = ry0; y <= ry1; y += 1) {
        const rowOffset = y * width * 4;
        for (let x = 0; x < width; x += 1) {
          const idx = rowOffset + x * 4;
          if (rgba[idx + 3] < 20) continue;
          if (rgba[idx] < whiteThreshold || rgba[idx + 1] < whiteThreshold || rgba[idx + 2] < whiteThreshold) {
            colCounts[x] += 1;
          }
        }
      }
      const colRuns = splitRunsByGaps(colCounts, 1, colGapThreshold);
      for (const [cx0, cx1] of colRuns) {
        if (cx1 - cx0 + 1 < 8) continue;
        const tight = findTightInkBounds(
          rgba,
          width,
          height,
          { x: cx0, y: ry0, width: cx1 - cx0 + 1, height: ry1 - ry0 + 1 },
          whiteThreshold,
          2,
        );
        if (tight && tight.width >= 12 && tight.height >= 12) {
          regions.push({ cell: { x: cx0, y: ry0, width: cx1 - cx0 + 1, height: ry1 - ry0 + 1 }, bounds: tight });
        }
      }
    }
    return regions;
  }

  function detectPageLabels({ width, height, rgba, textItems = [], whiteThreshold = 244 }) {
    const anchors = extractTextAnchors(textItems);
    const regions = [];

    if (anchors.length > 0) {
      const rowCenters = clusterNumbers(
        anchors.map((a) => a.y),
        Math.max(12, height * 0.025),
      );
      const colCenters = clusterNumbers(
        anchors.map((a) => a.x),
        Math.max(12, width * 0.04),
      );

      const { rowCounts } = computeProjections(rgba, width, height, whiteThreshold);
      const rowBounds = [0];
      for (let r = 0; r < rowCenters.length - 1; r += 1) {
        rowBounds.push(findBestSplitIndex(rowCounts, rowCenters[r], rowCenters[r + 1]));
      }
      rowBounds.push(height);

      // Compute global column splits using the union of ink across all label rows
      const globalColCounts = new Uint32Array(width);
      for (let r = 0; r < rowCenters.length; r += 1) {
        const ry0 = rowBounds[r];
        const ry1 = rowBounds[r + 1];
        for (let y = ry0; y < ry1; y += 1) {
          const rowOffset = y * width * 4;
          for (let x = 0; x < width; x += 1) {
            const idx = rowOffset + x * 4;
            if (rgba[idx + 3] < 20) continue;
            if (rgba[idx] < whiteThreshold || rgba[idx + 1] < whiteThreshold || rgba[idx + 2] < whiteThreshold) {
              globalColCounts[x] += 1;
            }
          }
        }
      }

      const colBounds = [0];
      for (let c = 0; c < colCenters.length - 1; c += 1) {
        colBounds.push(findBestSplitIndex(globalColCounts, colCenters[c], colCenters[c + 1]));
      }
      colBounds.push(width);

      // Map anchors to unique (rowIndex, colIndex) slots in reading order
      const occupied = new Set();
      for (const anchor of anchors) {
        let rIdx = 0;
        let bestR = Infinity;
        for (let r = 0; r < rowCenters.length; r += 1) {
          const dist = Math.abs(anchor.y - rowCenters[r]);
          if (dist < bestR) {
            bestR = dist;
            rIdx = r;
          }
        }
        let cIdx = 0;
        let bestC = Infinity;
        for (let c = 0; c < colCenters.length; c += 1) {
          const dist = Math.abs(anchor.x - colCenters[c]);
          if (dist < bestC) {
            bestC = dist;
            cIdx = c;
          }
        }
        occupied.add(`${rIdx}:${cIdx}`);
      }

      for (let r = 0; r < rowCenters.length; r += 1) {
        for (let c = 0; c < colCenters.length; c += 1) {
          if (!occupied.has(`${r}:${c}`)) continue;
          const cell = {
            x: colBounds[c],
            y: rowBounds[r],
            width: Math.max(1, colBounds[c + 1] - colBounds[c]),
            height: Math.max(1, rowBounds[r + 1] - rowBounds[r]),
          };
          const tight = findTightInkBounds(rgba, width, height, cell, whiteThreshold, 2);
          if (tight && tight.width >= 10 && tight.height >= 10) {
            regions.push({ cell, bounds: tight });
          }
        }
      }
    }

    const finalRegions = regions.length > 0
      ? regions
      : detectFallbackRegionsFromImage(rgba, width, height, whiteThreshold);

    return finalRegions.map(({ cell, bounds }) => {
      const insideItems = (textItems || []).filter((item) => {
        const cx = item.x + (item.width || 0) / 2;
        const cy = item.y + (item.height || 0) / 2;
        return cx >= cell.x && cx <= cell.x + cell.width && cy >= cell.y && cy <= cell.y + cell.height;
      });
      const meta = parseLabelMetadata(insideItems);
      return {
        bounds,
        normBounds: {
          x: bounds.x / width,
          y: bounds.y / height,
          width: bounds.width / width,
          height: bounds.height / height,
        },
        ...meta,
      };
    });
  }

  function incrementSerialNumber(startSn, offset) {
    const clean = String(startSn || '').trim();
    if (!clean || offset === 0) return clean;
    const match = clean.match(/^(.*?)(\d+)$/);
    if (!match) return `${clean}-${offset + 1}`;
    const prefix = match[1];
    const numStr = match[2];
    const next = BigInt(numStr) + BigInt(offset);
    return prefix + String(next).padStart(numStr.length, '0');
  }

  // IEEE 802.3 CRC32 for PNG chunk integrity
  const CRC_TABLE = (() => {
    const table = new Uint32Array(256);
    for (let n = 0; n < 256; n += 1) {
      let c = n;
      for (let k = 0; k < 8; k += 1) {
        c = (c & 1) ? (0xedb88320 ^ (c >>> 1)) : (c >>> 1);
      }
      table[n] = c >>> 0;
    }
    return table;
  })();

  function crc32(bytes) {
    let c = 0xffffffff;
    for (let i = 0; i < bytes.length; i += 1) {
      c = CRC_TABLE[(c ^ bytes[i]) & 0xff] ^ (c >>> 8);
    }
    return (c ^ 0xffffffff) >>> 0;
  }

  function readUint32BE(bytes, offset) {
    return (
      ((bytes[offset] << 24) >>> 0)
      | (bytes[offset + 1] << 16)
      | (bytes[offset + 2] << 8)
      | bytes[offset + 3]
    ) >>> 0;
  }

  function writeUint32BE(bytes, offset, value) {
    bytes[offset] = (value >>> 24) & 0xff;
    bytes[offset + 1] = (value >>> 16) & 0xff;
    bytes[offset + 2] = (value >>> 8) & 0xff;
    bytes[offset + 3] = value & 0xff;
  }

  function isPngBytes(bytes) {
    if (!bytes || bytes.length < 33) return false;
    const sig = [137, 80, 78, 71, 13, 10, 26, 10];
    for (let i = 0; i < 8; i += 1) {
      if (bytes[i] !== sig[i]) return false;
    }
    return true;
  }

  function buildPhysChunk(dpi = DPI) {
    const ppm = Math.round(dpi / (MM_PER_INCH / 1000));
    const chunk = new Uint8Array(21);
    writeUint32BE(chunk, 0, 9);
    // 'pHYs'
    chunk[4] = 112;
    chunk[5] = 72;
    chunk[6] = 89;
    chunk[7] = 115;
    writeUint32BE(chunk, 8, ppm);
    writeUint32BE(chunk, 12, ppm);
    chunk[16] = 1; // unit: meters
    const crc = crc32(chunk.subarray(4, 17));
    writeUint32BE(chunk, 17, crc);
    return chunk;
  }

  function injectPngDpi(pngBytes, dpi = DPI) {
    const src = pngBytes instanceof Uint8Array ? pngBytes : new Uint8Array(pngBytes);
    if (!isPngBytes(src)) return src;

    const physChunk = buildPhysChunk(dpi);
    const chunks = [src.subarray(0, 8)];
    let offset = 8;
    let inserted = false;

    while (offset + 12 <= src.length) {
      const length = readUint32BE(src, offset);
      const total = 12 + length;
      if (offset + total > src.length) return src;
      const type = String.fromCharCode(src[offset + 4], src[offset + 5], src[offset + 6], src[offset + 7]);

      if (type === 'pHYs') {
        if (!inserted) {
          chunks.push(physChunk);
          inserted = true;
        }
      } else {
        chunks.push(src.subarray(offset, offset + total));
        if (type === 'IHDR' && !inserted) {
          chunks.push(physChunk);
          inserted = true;
        }
      }
      offset += total;
    }

    const totalSize = chunks.reduce((sum, part) => sum + part.length, 0);
    const out = new Uint8Array(totalSize);
    let pos = 0;
    for (const part of chunks) {
      out.set(part, pos);
      pos += part.length;
    }
    return out;
  }

  function readPngInfo(pngBytes) {
    const src = pngBytes instanceof Uint8Array ? pngBytes : new Uint8Array(pngBytes);
    if (!isPngBytes(src)) return null;
    let width = 0;
    let height = 0;
    let ppmX = null;
    let ppmY = null;
    let unit = null;
    let offset = 8;

    while (offset + 12 <= src.length) {
      const length = readUint32BE(src, offset);
      const total = 12 + length;
      if (offset + total > src.length) break;
      const type = String.fromCharCode(src[offset + 4], src[offset + 5], src[offset + 6], src[offset + 7]);
      if (type === 'IHDR' && length >= 8) {
        width = readUint32BE(src, offset + 8);
        height = readUint32BE(src, offset + 12);
      } else if (type === 'pHYs' && length === 9) {
        ppmX = readUint32BE(src, offset + 8);
        ppmY = readUint32BE(src, offset + 12);
        unit = src[offset + 16];
      }
      offset += total;
    }

    return {
      width,
      height,
      ppmX,
      ppmY,
      unit,
      dpiX: unit === 1 && ppmX ? Math.round(ppmX * (MM_PER_INCH / 1000)) : null,
      dpiY: unit === 1 && ppmY ? Math.round(ppmY * (MM_PER_INCH / 1000)) : null,
    };
  }

  return {
    DPI,
    MM_PER_INCH,
    PIXELS_PER_METER,
    SIZE_PRESETS,
    mmToPx,
    getSizePreset,
    sanitizeFilename,
    stripPdfExtension,
    computeFitRect,
    groupItemsIntoLines,
    extractDateFromText,
    parseLabelMetadata,
    buildArchiveName,
    resolveUniqueFilenames,
    detectPageLabels,
    incrementSerialNumber,
    crc32,
    injectPngDpi,
    readPngInfo,
  };
});
