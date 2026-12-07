(function(root, factory) {
  if (typeof module === 'object' && module.exports) module.exports = factory(require('./vendor/xlsx.full.min.js'));
  else root.ShippingForecastCore = factory(root.XLSX);
})(typeof globalThis !== 'undefined' ? globalThis : this, function(X) {
  'use strict';
  const text = value => String(value ?? '').trim();
  const unique = values => [...new Set(values)];
  const codes = value => unique(text(value).split(/[\r\n]+/).map(text).filter(Boolean));
  const MISSING = '__unmatched__';
  const valid = value => !['', '/', '-', '待确认', '待核对', '未匹配'].includes(text(value));
  const definitions = {
    division: {sheet:'产品线明细', required:['正确物料编码', '采购下单人', '供应商简称']},
    product: {sheet:'Dim-YL医疗器械商品分类', required:['物料编码', '销售产品线', '销售系列']},
    forecast: {required:['事业部', '物料编码', '产品名称']}
  };

  function sheetRows(sheet) {
    const rows = new Map();
    // Read actual cells, not the styled used range or formatted date-like text.
    for (const [address, cell] of Object.entries(sheet)) {
      if (!/^[A-Z]+[1-9]\d*$/.test(address) || cell.v == null && !cell.f) continue;
      const {r, c} = X.utils.decode_cell(address);
      if (!rows.has(r)) rows.set(r, new Map());
      rows.get(r).set(c, cell);
    }
    return [...rows].sort((a, b) => a[0] - b[0]);
  }

  function locate(book, kind) {
    const def = definitions[kind];
    if (!def) throw Error('未知的文件类型');
    const matches = [];
    const names = book.SheetNames?.includes(def.sheet) ? [def.sheet] : book.SheetNames || [];
    for (const name of names) {
      const sheet = book.Sheets[name], rows = sheetRows(sheet);
      for (const [r, cells] of rows) {
        if (r > 49) break;
        const columns = [...cells].map(([c, cell]) => ({c, label:text(cell.v)})).filter(x => x.label);
        if (!def.required.every(label => columns.some(col => col.label === label))) continue;
        for (const label of def.required) if (columns.filter(col => col.label === label).length !== 1) throw Error(`${name}：重复列“${label}”`);
        matches.push({name, sheet, rows, header:r, columns});
        break;
      }
    }
    if (matches.length !== 1) throw Error(matches.length ? '有多个符合格式的工作表，请仅保留一张用于本工具的数据表。' : '找不到表头：' + def.required.join('、'));
    return matches[0];
  }

  function monthAbove(sheet, row, col) {
    for (let r = row - 1; r >= Math.max(0, row - 2); r--) {
      const merge = (sheet['!merges'] || []).find(m => m.s.r <= r && m.e.r >= r && m.s.c <= col && m.e.c >= col);
      const cell = sheet[X.utils.encode_cell(merge ? merge.s : {r, c:col})];
      const label = text(cell?.v), m = label.match(/^(?:(\d{4})[年./-])?(0?[1-9]|1[0-2])月?$/);
      if (m) return (m[1] ? m[1] + '年' : '') + Number(m[2]) + '月';
    }
    return '';
  }

  function parse(book, kind, filename = '') {
    const found = locate(book, kind), {name, sheet, rows, header} = found;
    const columns = found.columns.sort((a, b) => a.c - b.c);
    const index = label => columns.find(col => col.label === label)?.c;
    const records = [], byCode = new Map();
    const source = r => `${filename} / ${name} 第 ${r + 1} 行`;
    function read(cells, c, r) {
      const cell = cells.get(c);
      if (cell?.t === 'e' || cell?.f && cell.v == null) throw Error(`${source(r)} ${X.utils.encode_col(c)}列：公式结果不可用，请在原文件重算并保存后上传。`);
      return cell?.v ?? null;
    }
    if (kind === 'forecast') {
      for (const column of columns) {
        if (['自采', '外采'].includes(column.label)) {
          column.month = monthAbove(sheet, header, column.c);
          if (!column.month) throw Error(`${name}：${X.utils.encode_col(column.c)}列“${column.label}”上方缺少明确月份。`);
          column.quantity = true;
          column.label = column.month + column.label;
        } else if (column.label === '产品线') column.label = '销售产品线';
        else if (column.label === '销售系列') column.label = '系列';
      }
      for (const label of ['销售产品线', '系列']) if (!columns.some(c => c.label === label)) columns.push({c:-1, label});
      if (unique(columns.map(c => c.label)).length !== columns.length) throw Error(`${name}：存在重复表头或重复月份，请先区分列名。`);
      if (!columns.some(c => c.quantity)) throw Error(`${name}：没有找到月份下的自采／外采列。`);
    }
    for (const [r, cells] of rows) {
      if (r <= header) continue;
      if (kind === 'forecast') {
        const values = columns.map(col => col.c < 0 ? null : read(cells, col.c, r));
        if (!values.some(v => text(v))) continue;
        columns.forEach((col, i) => {
          if (!col.quantity) { values[i] = values[i] == null ? '' : String(values[i]); return; }
          if (!text(values[i])) { values[i] = null; return; }
          const value = values[i], number = typeof value === 'number' ? value : /^[+-]?(?:\d+(?:\.\d*)?|\.\d+)$/.test(text(value)) ? Number(value) : NaN;
          if (!Number.isFinite(number)) throw Error(`${source(r)} “${col.label}”不是有效数量：${text(value)}`);
          values[i] = number;
        });
        records.push({source:source(r), row:r + 1, values, codes:codes(values[columns.findIndex(c => c.label === '物料编码')])});
      } else {
        const code = read(cells, index(kind === 'division' ? '正确物料编码' : '物料编码'), r);
        if (!text(code)) continue;
        const record = kind === 'division'
          ? {buyer:text(read(cells, index('采购下单人'), r)), supplier:text(read(cells, index('供应商'), r)), short:text(read(cells, index('供应商简称'), r))}
          : {line:text(read(cells, index('销售产品线'), r)), series:text(read(cells, index('销售系列'), r))};
        record.source = source(r);
        records.push(record);
        for (const key of codes(code)) { if (!byCode.has(key)) byCode.set(key, []); byCode.get(key).push(record); }
      }
    }
    if (!records.length) throw Error(`${name}：没有有效数据行。`);
    return {kind, filename, sheet:name, columns, records, byCode};
  }

  function calculate({forecast, division, product}) {
    if (!forecast || !division || !product) throw Error('请上传三份文件。');
    const columns = forecast.columns, lineCol = columns.findIndex(c => c.label === '销售产品线'), seriesCol = columns.findIndex(c => c.label === '系列');
    const headers = ['跟单员', '供应商简称', ...columns.map(c => c.label), '关联说明'];
    const rows = forecast.records.map(record => {
      const values = record.values.slice(), notes = [], pairs = [], seen = new Set();
      const addPair = p => {
        const pair = {buyer:valid(p.buyer) ? p.buyer : '', supplier:p.supplier || '', short:valid(p.short) ? p.short : ''};
        const key = JSON.stringify(pair); if (!seen.has(key)) { seen.add(key); pairs.push(pair); }
      };
      if (!record.codes.length) { notes.push('物料编码为空，无法关联'); addPair({}); }
      for (const code of record.codes) {
        const matches = division.byCode.get(code) || [];
        if (!matches.length) { notes.push(`${code}：分工表未匹配`); addPair({}); }
        for (const match of matches) {
          addPair(match);
          if (!valid(match.buyer) || !valid(match.short)) notes.push(`${code}：分工记录缺少跟单员或供应商简称（${match.source}）`);
        }
      }
      for (const [i, field] of [[lineCol, 'line'], [seriesCol, 'series']]) {
        if (text(values[i])) continue;
        const matches = record.codes.flatMap(code => product.byCode.get(code) || []);
        const candidates = unique(matches.map(m => m[field]).filter(valid));
        const complete = record.codes.length && record.codes.every(code => product.byCode.has(code)) && matches.every(m => valid(m[field]));
        if (complete && candidates.length === 1) values[i] = candidates[0];
        else notes.push(`${columns[i].label}未补充：${candidates.length > 1 ? '商品维度有多个候选（' + candidates.join('、') + '）' : '商品维度缺少完整匹配'}`);
      }
      const buyers = unique(pairs.map(p => p.buyer || '未匹配')), suppliers = unique(pairs.map(p => p.short || '未匹配'));
      if (pairs.length > 1) notes.push('对应分工：' + pairs.map(p => `${p.short || '未匹配'}—${p.buyer || '未匹配'}`).join('；') + '。原行数量只计一次，不按供应商分摊。');
      return {source:record.source, pairs, line:text(values[lineCol]), series:text(values[seriesCol]),
        values:[buyers.join('\n'), suppliers.join('\n'), ...values, unique(notes).join('\n')]};
    });
    return {headers, rows, quantityColumns:columns.flatMap((c, i) => c.quantity ? [i + 2] : [])};
  }

  function options(result, field) {
    return unique(result.rows.flatMap(row => field === 'buyer' || field === 'short' ? row.pairs.map(p => p[field] || MISSING) : [row[field] || MISSING]))
      .sort((a, b) => a === MISSING ? 1 : b === MISSING ? -1 : a.localeCompare(b, 'zh-CN'));
  }
  function filter(result, filters = {}) {
    const matches = (value, selected) => !selected || (selected === MISSING ? !value : value === selected);
    return result.rows.filter(row => matches(row.line, filters.line) && matches(row.series, filters.series)
      && row.pairs.some(pair => matches(pair.buyer, filters.buyer) && matches(pair.short, filters.short)));
  }
  return {parse, calculate, options, filter, MISSING};
});
