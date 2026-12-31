(function (root, factory) {
  const api = factory();
  if (typeof module === 'object' && module.exports) module.exports = api;
  else root.ContractCore = api;
})(typeof globalThis !== 'undefined' ? globalThis : this, function () {
  'use strict';

  const INVALID_FILE_NAME = /[\\/:*?"<>|\x00-\x1f]/g;
  const MAX_AMOUNT_CENTS = 99999999999999n;

  function text(value) {
    return value === null || value === undefined ? '' : String(value);
  }

  function cleanHeader(value) {
    return text(value).replace(/\s+/g, ' ').trim();
  }

  function parseCsvMatrix(source) {
    const input = text(source).replace(/^\uFEFF/, '');
    if (!input) return [];
    const matrix = [];
    let row = [];
    let field = '';
    let inQuotes = false;
    for (let index = 0; index < input.length; index += 1) {
      const char = input[index];
      if (inQuotes) {
        if (char === '"') {
          if (input[index + 1] === '"') { field += '"'; index += 1; }
          else inQuotes = false;
        } else {
          field += char;
        }
        continue;
      }
      if (char === '"' && !field) { inQuotes = true; continue; }
      if (char === ',') { row.push(field); field = ''; continue; }
      if (char === '\r' || char === '\n') {
        if (char === '\r' && input[index + 1] === '\n') index += 1;
        row.push(field);
        matrix.push(row);
        row = [];
        field = '';
        continue;
      }
      field += char;
    }
    if (field || row.length) {
      row.push(field);
      matrix.push(row);
    }
    return matrix;
  }

  function sanitizeFileName(value) {
    const cleaned = text(value).replace(INVALID_FILE_NAME, '_').replace(/\.+$/g, '').trim();
    return cleaned || '合同';
  }

  const buyerShortNames = new Map([
    ['浙江迈德斯特医疗器械科技有限公司', '迈德斯特'],
    ['杭州国源养老科技有限公司', '国源'],
    ['河北瑞朗德医疗器械科技有限公司', '瑞朗德'],
    ['河北瑞朗德医疗器械科技集团有限公司', '瑞朗德'],
    ['迈德斯特(宁波)医疗器械科技有限公司', '迈德斯特（宁波）'],
    ['迈德斯特(宁波)医疗科技有限公司', '迈德斯特（宁波）'],
  ]);

  function contractParties(templateName, buyer, supplierOverride = '') {
    const base = text(templateName).replace(/\.[^.]+$/, '').replace(/-生成合同$/, '')
      .replace(/[_-]V\d+$/i, '').replace(/\s*[_-]\s*\d{4}年度\s*$/, '')
      .replace(/[（(]\s*[＜＞<>≤≥]\s*3万\s*[）)](?:xlsx)?$/i, '').trim();
    const [supplier, fallback] = base.split(/[&＆]/).map(part => part.trim());
    const name = text(buyer).trim();
    const subject = (buyerShortNames.get(name.normalize('NFKC').replace(/\s+/g, '')) || name) || fallback;
    return [supplierOverride || supplier, subject].filter(Boolean).join('&');
  }

  const HEADER_HINTS = /(?:序号|编码|名称|物料|商品|产品|规格|型号|SKU|单位|数量|单价|金额|合计|备注|交货|供应商|采购方|订单号|合同编号|日期|税率|付款)/i;
  const SECTION_TOTAL_PATTERN = /^(?:含税(?:运)?合计|价税合计|总计|合计)(?:[（(]?[大小]写[）)]?)?[：:]?$/;
  const SECTION_FOOTER_PATTERN = /^(?:合计|总计|小计|创建人|创建日期|审核人|审核日期|制单人|制单日期)[：:]?$/;
  const SECTION_PREAMBLE_PATTERN = /^(?:采购订单|采购合同|订货单|订单明细|单据编号|合同编号|合同编码|合同号|订单编号|采购订单号|采购单号|订单号|采购日期|采购组织|采购主体|采购部门|供应商|采购员|结算币别|付款条件|付款方式|价税合计|含税合计)$/;

  function findHeaderIndex(matrix) {
    let best = null;
    for (let index = 0; index < Math.min(matrix.length, 50); index += 1) {
      const row = Array.isArray(matrix[index]) ? matrix[index] : [];
      const values = row.map(cleanHeader).filter(Boolean);
      if (!values.length) continue;
      const unique = new Set(values);
      const hintCount = values.filter(value => HEADER_HINTS.test(value)).length;
      const numericCount = values.filter(value => /^[-+]?\d+(?:[.,]\d+)?$/.test(value)).length;
      const longTextCount = values.filter(value => value.length > 40).length;
      const score = values.length * 10 + hintCount * 30 + unique.size - numericCount * 4 - longTextCount * 5;
      if (!best || score > best.score) best = { index, score };
    }
    return best?.index ?? -1;
  }

  function headerSignature(row) {
    const labels = (Array.isArray(row) ? row : []).map(cleanHeader).filter(Boolean);
    if (labels.length < 3) return '';
    const hintCount = labels.filter(value => HEADER_HINTS.test(value)).length;
    if (hintCount < 2) return '';
    return labels.map(normalizeLabel).join('|');
  }

  function firstNonEmptyCell(row) {
    return (Array.isArray(row) ? row : []).map(cleanHeader).find(Boolean) || '';
  }

  function looksLikeSectionPreamble(row) {
    const cells = (Array.isArray(row) ? row : []).map(cleanHeader).filter(Boolean);
    if (!cells.length) return true;
    return cells.some(cell => SECTION_PREAMBLE_PATTERN.test(normalizeLabel(cell)));
  }

  function sliceMergedRanges(mergedRanges, startRow, endRow) {
    return (mergedRanges || [])
      .filter(range => range?.s && range?.e && range.s.r >= startRow && range.e.r < endRow)
      .map(range => ({
        s: { r: range.s.r - startRow, c: range.s.c },
        e: { r: range.e.r - startRow, c: range.e.c },
      }));
  }

  function splitOrderSections(matrix, mergedRanges = []) {
    const source = Array.isArray(matrix) ? matrix : [];
    const firstHeader = findHeaderIndex(source);
    if (firstHeader < 0) return [{ startRow: 0, endRow: source.length, matrix: source, merges: mergedRanges || [] }];
    const signature = headerSignature(source[firstHeader]);
    if (!signature) return [{ startRow: 0, endRow: source.length, matrix: source, merges: mergedRanges || [] }];

    const headerIndexes = [firstHeader];
    for (let index = firstHeader + 1; index < source.length; index += 1) {
      if (headerSignature(source[index]) === signature) headerIndexes.push(index);
    }
    if (headerIndexes.length <= 1) {
      return [{ startRow: 0, endRow: source.length, matrix: source, merges: mergedRanges || [] }];
    }

    const starts = [0];
    for (let sectionIndex = 1; sectionIndex < headerIndexes.length; sectionIndex += 1) {
      const prevHeader = headerIndexes[sectionIndex - 1];
      const nextHeader = headerIndexes[sectionIndex];
      let boundary = -1;
      for (let rowIndex = prevHeader + 1; rowIndex < nextHeader; rowIndex += 1) {
        if (!SECTION_TOTAL_PATTERN.test(firstNonEmptyCell(source[rowIndex]))) continue;
        let end = rowIndex + 1;
        while (end < nextHeader) {
          const first = firstNonEmptyCell(source[end]);
          if (SECTION_FOOTER_PATTERN.test(first)) { end += 1; continue; }
          if (!first) {
            let probe = end + 1;
            while (probe < nextHeader && !firstNonEmptyCell(source[probe])) probe += 1;
            if (probe < nextHeader && SECTION_FOOTER_PATTERN.test(firstNonEmptyCell(source[probe]))) { end = probe + 1; continue; }
          }
          break;
        }
        boundary = end;
        break;
      }
      if (boundary < 0) {
        let cursor = nextHeader;
        while (cursor > prevHeader + 1) {
          const candidate = source[cursor - 1];
          const first = firstNonEmptyCell(candidate);
          if (first && SECTION_FOOTER_PATTERN.test(first)) break;
          if (!looksLikeSectionPreamble(candidate)) break;
          cursor -= 1;
        }
        boundary = cursor;
      }
      starts.push(Math.max(starts[starts.length - 1] + 1, boundary));
    }

    return starts.map((startRow, index) => {
      const endRow = index + 1 < starts.length ? starts[index + 1] : source.length;
      return {
        startRow,
        endRow,
        matrix: source.slice(startRow, endRow),
        merges: sliceMergedRanges(mergedRanges, startRow, endRow),
      };
    });
  }

  function combineSourceTotals(sectionTotals = []) {
    const items = (sectionTotals || []).filter(item => item && (text(item.lower).trim() || text(item.upper).trim()));
    if (!items.length) return { lower: '', upper: '' };
    if (items.length === 1) return { lower: text(items[0].lower).trim(), upper: text(items[0].upper).trim() };
    const lowers = items.map(item => text(item.lower).trim()).filter(Boolean);
    let lower = '';
    if (lowers.length) {
      try {
        let sum = 0n;
        for (const value of lowers) {
          sum += amountCents(value);
          if (sum > MAX_AMOUNT_CENTS) throw new Error('金额超出支持范围');
        }
        lower = formatAmountCents(sum);
      } catch (_) {
        lower = lowers.join(' + ');
      }
    }
    return { lower, upper: '' };
  }

  function analyzeMatrix(matrix, maxRows = 1000) {
    const headerIndex = findHeaderIndex(matrix);
    if (headerIndex < 0) throw new Error('订单工作表没有数据');
    const headers = matrix[headerIndex].map(cleanHeader);
    const populated = headers.filter(Boolean);
    if (!populated.length) throw new Error('订单工作表没有表头');
    if (new Set(populated).size !== populated.length) throw new Error('订单表头存在重复字段，请修改后重新上传');

    const rows = [];
    for (let index = headerIndex + 1; index < matrix.length; index += 1) {
      const row = matrix[index] || [];
      if (!row.some(value => cleanHeader(value))) continue;
      const record = { _row: index + 1 };
      headers.forEach((header, column) => {
        if (header) record[header] = row[column] ?? '';
      });
      rows.push(record);
      if (rows.length > maxRows) throw new Error(`订单明细超过 ${maxRows} 行，请拆分后处理`);
    }
    if (!rows.length) throw new Error('订单工作表只有表头，没有明细数据');
    return { headerIndex, headers: populated, rows };
  }

  function normalizeLabel(value) {
    return cleanHeader(value).toUpperCase().replace(/[^A-Z0-9\u4e00-\u9fff]/g, '');
  }

  function isStockOa(header) {
    return /^(?:备货OA(?:流程)?(?:号|编号|编码)?|OA备货(?:流程)?(?:号|编号|编码)?)$/.test(normalizeLabel(header).replace(/0A/g, 'OA'));
  }

  // 套打订单的编号在表头上方，只有编号、数量和物料同处一行表头时才按清单读取。
  function purchaseOrderList(matrix) {
    const headers = matrix[findHeaderIndex(matrix)] || [];
    const column = (...aliases) => cleanHeader(aliases.map(alias => headers.find(h => normalizeLabel(h) === alias)).find(Boolean));
    const number = column('单据编号', '采购订单号', '采购单号', '订单编号');
    const quantity = column('采购数量', '订单数量', '数量');
    if (!number || !quantity || !column('物料编码', '物料名称', '产品编码', '商品编码', 'SKU')) return null;
    const supplier = column('供应商', '供应商名称'), buyer = column('采购组织', '采购主体');
    const amount = column('价税合计', '含税总金额', '含税金额');
    const table = analyzeMatrix(matrix, Infinity);
    const groups = new Map(), missing = [];
    table.rows = table.rows.filter(row => {
      const id = text(row[number]).trim();
      const first = firstNonEmptyCell(table.headers.map(header => row[header]));
      if (SECTION_FOOTER_PATTERN.test(id) || SECTION_TOTAL_PATTERN.test(first) || SECTION_FOOTER_PATTERN.test(first)) return false;
      if (!id || id === '/') { missing.push(row._row); return false; }
      if (!groups.has(id)) groups.set(id, []);
      groups.get(id).push(row);
      return true;
    });
    if (!groups.size) throw new Error(`未找到有效采购订单号，请检查“${number}”列`);
    const items = Array.from(groups, ([id, rows]) => ({
      id, count: rows.length, supplier: distinctValues(rows, supplier).join('、'),
      buyer: distinctValues(rows, buyer).join('、'),
    }));
    return { table, items, groups, missing, number, quantity, amount, supplier, buyer };
  }

  // 空白明细可以沿用同一张单的组织，但不能借用另一张订单的甲方。
  function orderBuyer(groups) {
    const names = groups.map(values => values.map(cleanHeader).filter(value =>
      value && !/^(?:[/／—-]+|待确认|待填写|无|0|#N\/A|#\S+!)$|[：:]$/i.test(value)));
    const distinct = [...new Set(names.flat())];
    if (distinct.length > 1) return { buyer: '', buyerIssue: '所选订单的采购组织不同，请按采购组织分别生成合同。' };
    if (distinct.length && names.some(values => !values.length)) return { buyer: '', buyerIssue: '部分订单缺少采购组织，请补充后再合并生成合同。' };
    return { buyer: distinct[0] || '', buyerIssue: '' };
  }

  function selectPurchaseOrders(list, selected) {
    const { table, number, quantity, amount, supplier, buyer } = list;
    // The picker calculates each card separately. Reuse the index for single orders.
    const ids = selected.size === 1 ? [...selected].filter(id => list.groups.has(id))
      : list.items.map(item => item.id).filter(id => selected.has(id));
    if (!ids.length) return null;
    const rows = ids.length === 1 ? list.groups.get(ids[0])
      : table.rows.filter(row => selected.has(text(row[number]).trim()));
    if (rows.length > 1000) throw new Error('所选订单明细超过 1000 行，请减少勾选的订单。');
    const warnings = [];
    if (distinctValues(rows, supplier).length > 1 || distinctValues(rows, buyer).length > 1) {
      warnings.push('所选订单涉及不同供应商或采购组织，请核实合同双方，建议分别生成。');
    }
    const sourceTotals = {};
    if (amount) {
      try { sourceTotals.lower = sumAmountField(rows, amount).lower; }
      catch (error) { warnings.push(error.message); }
    }
    return { headers: table.headers.slice(), rows: rows.map(row => ({...row})), ids, sectionCount: ids.length,
      ...orderBuyer(ids.map(id => distinctValues(list.groups.get(id), buyer))),
      sourceTotals, warnings, rightSideFields: { contractNumber: number, quantity } };
  }

  // 仅在合同备注列内合并连续相同的内容，不跨空行、占位符或其他备注。
  function remarkRuns(rows, field) {
    const runs = [];
    for (let start = 0; start < rows.length;) {
      const value = text(rows[start][field]).trim();
      let end = start;
      while (end + 1 < rows.length && text(rows[end + 1][field]).trim() === value) end++;
      if (end > start && value && !/^[/／—-]+$/.test(value)) runs.push({ start, end });
      start = end + 1;
    }
    return runs;
  }

  function extractAdjacentLabelValues(matrix, aliasesByKey, mergedRanges = [], excludedRowIndexes = []) {
    const definitions = Object.entries(aliasesByKey || {}).map(([key, aliases]) => ({
      key,
      aliases: (aliases || []).map(normalizeLabel).filter(Boolean),
    }));
    const allLabels = new Set(definitions.flatMap(definition => definition.aliases));
    const excludedRows = new Set(excludedRowIndexes);
    const values = {};
    for (let rowIndex = 0; rowIndex < matrix.length; rowIndex += 1) {
      if (excludedRows.has(rowIndex)) continue;
      const row = Array.isArray(matrix[rowIndex]) ? matrix[rowIndex] : [];
      for (let columnIndex = 0; columnIndex < row.length; columnIndex += 1) {
        const label = normalizeLabel(row[columnIndex]);
        if (!label) continue;
        const definition = definitions.find(item => item.aliases.includes(label));
        if (!definition || values[definition.key] !== undefined) continue;
        const merged = mergedRanges.find(range => rowIndex >= range.s.r && rowIndex <= range.e.r && columnIndex >= range.s.c && columnIndex <= range.e.c);
        const startColumn = merged ? merged.e.c + 1 : columnIndex + 1;
        for (let valueColumn = startColumn; valueColumn < Math.min(row.length, startColumn + 4); valueColumn += 1) {
          const candidate = cleanHeader(row[valueColumn]);
          if (!candidate) continue;
          if (allLabels.has(normalizeLabel(candidate))) break;
          values[definition.key] = candidate;
          break;
        }
      }
    }
    return values;
  }

  function distinctValues(rows, field) {
    const seen = new Set();
    const values = [];
    for (const row of rows) {
      const value = text(row[field]).trim();
      if (!value || seen.has(value)) continue;
      seen.add(value);
      values.push(value);
    }
    return values;
  }

  function taxPriceFromAmount(amount, quantity) {
    const cents = amountCents(amount);
    const source = text(quantity).trim().replace(/[,，\s]/g, '');
    if (!/^\d+(?:\.\d+)?$/.test(source)) throw new Error('数量须为正数，无法换算含税单价');
    const [whole, fraction = ''] = source.split('.');
    const units = BigInt(whole + fraction);
    if (!units) throw new Error('数量为零，无法换算含税单价');
    const numerator = cents * 10n * (10n ** BigInt(fraction.length));
    const mills = (2n * numerator + units) / (2n * units);
    return `${mills / 1000n}.${String(mills % 1000n).padStart(3, '0')}`.replace(/0+$/, '').replace(/\.$/, '');
  }

  function dateOnly(value) {
    const source = text(value).trim();
    return source.replace(/^(\d{4}[年\/.-]\d{1,2}[月\/.-]\d{1,2}日?)(?:[T\s]+\d{1,2}:\d{2}(?::\d{2}(?:\.\d+)?)?(?:Z|[+-]\d{2}:?\d{2})?)$/, '$1');
  }

  function selectDetailRows(rows, headers = [], fieldSelections = {}) {
    const inputRows = Array.isArray(rows) ? rows : [];
    const endIndex = inputRows.findIndex(record => {
      const first = headers.map(header => text(record[header]).trim()).find(Boolean) || '';
      return /^(?:含税(?:运)?合计|价税合计|总计|合计)(?:[（(]?[大小]写[）)]?)?[：:]?$/.test(first);
    });
    const sourceRows = (endIndex >= 0 ? inputRows.slice(0, endIndex) : inputRows).filter(record => {
      const first = headers.map(header => text(record[header]).trim()).find(Boolean) || '';
      return !/^(?:合计|总计|小计|创建人|创建日期|审核人|审核日期|制单人|制单日期)[：:]?$/.test(first);
    });
    const sequenceField = (headers || []).find(header => /^(?:序号|行号|明细序号)$/.test(normalizeLabel(header)));
    if (sequenceField) {
      const sequenced = sourceRows.filter(row => {
        const value = text(row[sequenceField]).trim().replace(/[、.．。]$/, '');
        return /^\d+(?:\.0+)?$/.test(value) && Number(value) >= 0;
      });
      if (sequenced.length) return sequenced;
    }

    const isIdentity = value => {
      const normalized = text(value).replace(/[\s：:]/g, '');
      return !!normalized && !/^(序号|合计|总计|小计|交货时间|交货日期|交期|付款方式|付款条件|备注|说明|签字|盖章)$/.test(normalized);
    };
    const identityFields = ['materialCode', 'materialName', 'sku'].map(key => fieldSelections[key]).filter(field => field && field !== '@sequence');
    if (identityFields.length) {
      const matched = sourceRows.filter(record => identityFields.some(field => isIdentity(record[field])));
      if (matched.length) return matched;
    }
    const fallbackFields = ['specification', 'quantity', 'taxUnitPrice', 'taxAmount'].map(key => fieldSelections[key]).filter(field => field && field !== '@sequence');
    if (fallbackFields.length) {
      const matched = sourceRows.filter(record => fallbackFields.some(field => text(record[field]).trim()));
      if (matched.length) return matched;
    }
    return sourceRows;
  }

  function reservedDetailRowCount(rows, detailRowKey, sequenceCellIndex = 0) {
    const sourceRows = Array.isArray(rows) ? rows : [];
    const start = sourceRows.findIndex(row => row?.rowKey === detailRowKey);
    if (start < 0) return 1;
    const rowScope = text(detailRowKey).replace(/:\d+$/, '');
    let count = 1;
    for (let index = start + 1; index < sourceRows.length; index += 1) {
      if (!text(sourceRows[index]?.rowKey).startsWith(`${rowScope}:`)) break;
      const values = (sourceRows[index]?.cells || []).map(cell => cleanHeader(cell?.value));
      const sequence = values[sequenceCellIndex] || '';
      if (!/^\d+(?:\.0+)?$/.test(sequence) || Number(sequence) <= 0) break;
      const hasBusinessContent = values.some((value, cellIndex) => {
        if (cellIndex === sequenceCellIndex || !value) return false;
        return !/^(?:待填写|填写|空白位置|空白|[-—/])$/.test(value);
      });
      if (hasBusinessContent) break;
      count += 1;
    }
    return count;
  }

  function parseNumber(value) {
    const normalized = text(value).trim().replace(/[￥¥,，\s]/g, '');
    if (!normalized || !/^-?(?:\d+\.?\d*|\.\d+)$/.test(normalized)) return null;
    const number = Number(normalized);
    return Number.isFinite(number) ? number : null;
  }

  function amountCents(value) {
    if (typeof value !== 'string' && typeof value !== 'number') throw new Error('金额不能为空或非数字');
    let normalized = String(value).trim().replace(/^[￥¥]\s*/, '');
    if (/^\d{1,3}([,，]\d{3})+(\.\d{1,2})?$/.test(normalized)) normalized = normalized.replace(/[,，]/g, '');
    if (!/^\d+(?:\.\d{1,2})?$/.test(normalized)) throw new Error('金额须为非负数，且最多两位小数');
    const [yuan, decimal = ''] = normalized.split('.');
    const cents = BigInt(yuan) * 100n + BigInt(decimal.padEnd(2, '0'));
    if (cents > MAX_AMOUNT_CENTS) throw new Error('金额超出支持范围（最高 9999 亿元）');
    return cents;
  }

  function formatAmountCents(cents) {
    return `${cents / 100n}.${(cents % 100n).toString().padStart(2, '0')}`;
  }

  function amountUpper(cents) {
    if (cents < 0n || cents > MAX_AMOUNT_CENTS) throw new Error('大写金额超出范围');
    const digits = '零壹贰叁肆伍陆柒捌玖';
    const four = value => {
      const source = String(value), units = ['', '拾', '佰', '仟'];
      let output = '', pendingZero = false;
      [...source].forEach((digit, index) => {
        if (digit === '0') { if (output) pendingZero = true; return; }
        output += (pendingZero ? '零' : '') + digits[Number(digit)] + units[source.length - index - 1];
        pendingZero = false;
      });
      return output;
    };
    let yuan = cents / 100n, output = '';
    const groups = [];
    while (yuan) { groups.unshift(Number(yuan % 10000n)); yuan /= 10000n; }
    let pendingZero = false;
    groups.forEach((value, index) => {
      if (!value) { if (output) pendingZero = true; return; }
      if (output && (pendingZero || value < 1000)) output += '零';
      output += four(value) + ['', '万', '亿'][groups.length - index - 1];
      pendingZero = false;
    });
    output = (output || '零') + '元';
    const jiao = Number(cents % 100n / 10n), fen = Number(cents % 10n);
    if (!jiao && !fen) return output + '整';
    if (jiao) output += digits[jiao] + '角';
    if (fen) output += (!jiao && cents >= 100n ? '零' : '') + digits[fen] + '分';
    return output;
  }

  // 数量和单价各最多 8 位小数，乘积保留 16 位，按模板选择取整时点。
  function lineProduct(quantity, price) {
    function decimal(value, label) {
      let input = text(value).trim();
      if (/^\d{1,3}(,\d{3})+(\.\d+)?$/.test(input)) input = input.replace(/,/g, '');
      if (!/^\d{1,15}(\.\d{1,8})?$/.test(input)) throw new Error(`${label}须为非负数字，最多8位小数，不能为空`);
      const [whole, fraction = ''] = input.split('.');
      return BigInt(whole + fraction.padEnd(8, '0'));
    }
    return decimal(quantity, '数量') * decimal(price, '含税单价');
  }

  function productCents(product) {
    const result = (product + 5n * 10n ** 13n) / (10n ** 14n);
    if (result > MAX_AMOUNT_CENTS) throw new Error('明细金额超出支持范围');
    return result;
  }

  function lineAmountCents(quantity, price) {
    return productCents(lineProduct(quantity, price));
  }

  // 与预留明细模板的 G×H、SUM(I...) 一致，仅在合计显示为元时四舍五入到分。
  function formulaContractTotals(rows, fields) {
    let sum = 0n;
    const amounts = rows.map(row => {
      try {
        const product = lineProduct(row[fields.quantity], row[fields.taxUnitPrice]);
        sum += product;
        return Number(`${product}e-16`);
      } catch (error) { throw new Error(`订单第 ${row._row} 行：${error.message}`); }
    });
    const cents = productCents(sum);
    return { amounts, raw: Number(`${sum}e-16`), cents, lower: formatAmountCents(cents), upper: amountUpper(cents) };
  }

  function compareSourceTotals(source, calculated) {
    const warnings = [];
    const lower = text(source?.lower).trim(), upper = text(source?.upper).trim();
    if (lower) {
      try { if (amountCents(lower) !== calculated.cents) warnings.push(`原表含税合计 ${lower} 与明细计算合计 ${calculated.lower} 不一致`); }
      catch (_) { warnings.push(`原表含税合计 ${lower} 无法识别，请核对`); }
    }
    const normalizeUpper = value => text(value).replace(/\s/g, '').replace(/^人民币[：:]?/, '').replace(/[圆圓]/g, '元').replace(/点零零$/, '元整').replace(/元正$/, '元整');
    if (upper && normalizeUpper(upper) !== normalizeUpper(calculated.upper)) warnings.push(`原表人民币大写 ${upper} 与明细计算大写 ${calculated.upper} 不一致，请核对`);
    return warnings;
  }

  function sumAmountField(rows, field) {
    if (!field) throw new Error('请先为“含税运总金额（元）”选择订单明细列');
    let total = 0n;
    for (const row of rows || []) {
      try { total += amountCents(row[field]); }
      catch (error) { throw new Error(`${field} 第 ${row._row || '?'} 行${error.message}`); }
      if (total > MAX_AMOUNT_CENTS) throw new Error(`${field} 汇总金额超出支持范围（最高 9999 亿元）`);
    }
    return { cents: total, lower: formatAmountCents(total), upper: amountUpper(total) };
  }

  function formatNumber(value) {
    if (!Number.isFinite(value)) return '';
    return Number.isInteger(value) ? String(value) : String(Number(value.toFixed(10)));
  }

  function resolveField(rows, field, strategy = 'first', manual = '') {
    const values = distinctValues(rows, field);
    if (strategy === 'manual') return text(manual);
    if (strategy === 'merge') return values.join('、');
    if (strategy === 'sum') {
      const numbers = rows.map(row => parseNumber(row[field]));
      if (numbers.some(value => value === null)) throw new Error(`${field} 包含非数字内容，不能求和`);
      return formatNumber(numbers.reduce((total, value) => total + value, 0));
    }
    return values[0] ?? '';
  }

  function mappingIssues(rows, mappings, detailRow) {
    const issues = [];
    const entries = Object.entries(mappings || {}).filter(([, mapping]) => mapping?.field);
    if (!entries.length) issues.push('至少设置一个字段映射');
    for (const [target, mapping] of entries) {
      if (mapping.mode === 'detail' && !detailRow) issues.push(`${target} 已设为明细字段，但尚未选择明细模板行`);
      if (mapping.mode !== 'detail') {
        const values = distinctValues(rows, mapping.field);
        if (values.length > 1 && !['first', 'merge', 'manual', 'sum'].includes(mapping.strategy)) {
          issues.push(`${mapping.field} 有多个不同值，需要选择处理方式`);
        }
        if (mapping.strategy === 'manual' && !text(mapping.manual).trim()) issues.push(`${mapping.field} 的手工值不能为空`);
        if (mapping.strategy === 'sum' && rows.some(row => parseNumber(row[mapping.field]) === null)) issues.push(`${mapping.field} 含非数字内容，不能求和`);
      }
    }
    return [...new Set(issues)];
  }

  return {
    text,
    cleanHeader,
    sanitizeFileName,
    contractParties,
    parseCsvMatrix,
    splitOrderSections,
    combineSourceTotals,
    analyzeMatrix,
    isStockOa,
    purchaseOrderList,
    orderBuyer,
    selectPurchaseOrders,
    remarkRuns,
    extractAdjacentLabelValues,
    distinctValues,
    selectDetailRows,
    dateOnly,
    taxPriceFromAmount,
    reservedDetailRowCount,
    parseNumber,
    amountCents,
    formatAmountCents,
    amountUpper,
    sumAmountField,
    lineAmountCents,
    formulaContractTotals,
    compareSourceTotals,
    resolveField,
    mappingIssues,
  };
});
