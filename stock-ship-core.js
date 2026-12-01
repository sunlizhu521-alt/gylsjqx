(function(root, factory) {
  if (typeof module === 'object' && module.exports) module.exports = factory(require('./vendor/xlsx.full.min.js'), require('./vendor/jszip.min.js'));
  else root.StockShipCore = factory(root.XLSX, root.JSZip);
})(typeof globalThis !== 'undefined' ? globalThis : this, function(X, Zip) {
  'use strict';
  const HEADERS = {
    stock: ['事业部','运营','备货OA号','金蝶采购单','物料编码','SKU','名称','数量'],
    ship: ['事业部','运营','发货OA号','店铺','物料编码','SKU','名称','数量']
  };
  const FIELDS = {
    stock: [
      ['事业部','部门'], ['申请人','运营'],
      ['OA备货流程号','备货OA号','OA备货号','0A备货号','备货OA流程号'],
      ['采购单订单号','采购订单号','金蝶采购单'], ['正确物料编码','物料编码'],
      ['SKU','公司SKU','公司SKU-必填'], ['物料名称','名称','中文名称'], ['数量','备货数量']
    ],
    ship: [
      ['事业部','部门'], ['运营','申请人'], [], ['店铺'],
      ['物料编码-数字-必填','商品品号-数字-必填','物料编码','商品品号-数字','商品品号'],
      ['公司SKU-必填','公司SKU','SKU'], ['中文名称','物料名称','名称'], ['发货数量','数量']
    ]
  };
  const norm = value => String(value ?? '').normalize('NFKC').replace(/\s+/g,'').toUpperCase();
  const populated = cell => !!cell && (cell.f != null || cell.v != null && String(cell.v).trim() !== '');
  function kindFields(kind) {
    if (!FIELDS[kind]) throw Error('未知数据类别：' + kind);
    return FIELDS[kind];
  }
  function cells(sheet) {
    return Object.entries(sheet || {}).flatMap(([address, cell]) => /^[A-Z]+[1-9]\d*$/.test(address) && populated(cell) ? [{address, cell, ...X.utils.decode_cell(address)}] : []);
  }
  function header(sheet, kind, name) {
    const aliases = kindFields(kind), rows = new Map();
    for (const entry of cells(sheet)) {
      if (entry.r > 99) continue;
      if (!rows.has(entry.r)) rows.set(entry.r, new Map());
      const label = norm(entry.cell.v), map = rows.get(entry.r);
      if (!map.has(label)) map.set(label, []);
      map.get(label).push(entry.c);
    }
    const candidates = [];
    for (const [r, labels] of rows) {
      const columns = aliases.map(names => {
        const alias = names.map(norm).find(label => labels.has(label));
        return alias == null ? null : labels.get(alias);
      });
      const recognized = columns.filter(Boolean).length;
      if (columns[7] && (columns[4] || columns[5]) && recognized >= 3 || columns[4] && columns[5] && recognized >= 4) candidates.push({r, columns});
    }
    if (!candidates.length) return null;
    candidates.sort((a,b) => a.r - b.r);
    const selected = candidates[0];
    const repeated = selected.columns.flatMap((cols,c) => cols?.length > 1 ? [HEADERS[kind][c]] : []);
    if (repeated.length) throw Error(name + ' 第' + (selected.r + 1) + '行：重复表头 ' + repeated.join('、') + '，请保留唯一来源列');
    const missing = selected.columns.flatMap((cols,c) => !cols && !(kind === 'ship' && c === 2) ? [HEADERS[kind][c]] : []);
    return {row:selected.r, columns:selected.columns.map(cols => cols?.[0] ?? null), missing};
  }
  function validateHeader(book, name, kind) {
    const found = header(book.Sheets[name], kind, name);
    if (!found) throw Error(name + '：找不到明细表头，需要物料编码、SKU及数量等字段');
    if (found.missing.length) throw Error(name + ' 第' + (found.row + 1) + '行：缺少列 ' + found.missing.join('、'));
    return found;
  }
  function discover(book, kind) {
    kindFields(kind);
    if (!book?.Sheets || !Array.isArray(book.SheetNames)) throw Error('文件不是有效的 Excel 工作簿');
    const names = book.SheetNames;
    if (kind === 'ship') {
      const candidates = names.filter(name => norm(name).includes('发货数量&动销'));
      if (!candidates.length) throw Error('未找到“发货数量&动销”工作表（支持名称后缀）');
      if (candidates.length === 1) validateHeader(book, candidates[0], kind);
      return {candidates, selectedNames:candidates.length === 1 ? candidates.slice() : [], needsChoice:candidates.length > 1};
    }
    const summaries = names.filter(name => ['汇总','汇总表'].includes(norm(name)));
    if (summaries.length) {
      if (summaries.length === 1) validateHeader(book, summaries[0], kind);
      return {candidates:summaries, selectedNames:summaries.length === 1 ? summaries.slice() : [], needsChoice:summaries.length > 1};
    }
    const candidates = names.filter(name => header(book.Sheets[name], kind, name));
    if (!candidates.length) throw Error('未找到“汇总”或符合备货明细表头的人员工作表');
    for (const name of candidates) validateHeader(book, name, kind);
    return {candidates, selectedNames:candidates.slice(), needsChoice:false};
  }
  function oaCodes(text) {
    return [...new Set(String(text ?? '').normalize('NFKC').toUpperCase().match(/MDST-KJFHWC\d+(?![A-Z0-9])/g) || [])];
  }
  function pathOA(path) {
    const parts = String(path ?? '').replace(/\\/g,'/').split('/').filter(Boolean);
    for (let i = parts.length - 1; i >= 0; i--) {
      const codes = oaCodes(parts[i]);
      if (codes.length) return codes;
    }
    return [];
  }
  function textValue(cell, date1904) {
    if (!cell || cell.v == null || cell.t === 'z') return '';
    if (cell.t === 'n' && /^0+$/.test(cell.z || '')) return X.SSF.format(cell.z,cell.v).trim();
    if (cell.t === 'd' || cell.v instanceof Date) {
      const d = new Date(cell.v);
      return Number.isNaN(d.getTime()) ? String(cell.v).trim() : d.toISOString().slice(0,10);
    }
    if (cell.t === 'n' && cell.z && X.SSF.is_date(cell.z)) return X.SSF.format(cell.z,cell.v,{date1904}).trim();
    return String(cell.v).trim();
  }
  function invalidCell(cell) {
    if (cell?.t === 'e') return '单元格为 Excel 错误，请修正源文件';
    if (cell?.f != null && (cell.v == null || cell.t === 'z' || cell.t === 'n' && (typeof cell.v !== 'number' || !Number.isFinite(cell.v)))) return '公式缺少有效计算结果，请在 WPS/Excel 重新计算并保存';
    return '';
  }
  function quantity(cell) {
    if (!cell || cell.v == null || cell.t === 'z' || String(cell.v).trim() === '') return {value:'', warning:'数量为空，已保留空白，未按零处理'};
    if (cell.t === 'b' || cell.t === 'd' || cell.v instanceof Date || cell.t === 'n' && cell.z && X.SSF.is_date(cell.z)) return {value:String(cell.v), error:'数量不是有效数值'};
    if (typeof cell.v === 'number') return Number.isFinite(cell.v) ? {value:cell.v} : {value:String(cell.v), error:'数量不是有效数值'};
    const raw = String(cell.v).normalize('NFKC').trim();
    if (!/^[+-]?(?:\d+|\d{1,3}(?:,\d{3})+)(?:\.\d+)?$/.test(raw)) return {value:raw,error:'数量无法识别“' + raw + '”'};
    const value = Number(raw.replace(/,/g,''));
    return Number.isFinite(value) ? {value} : {value:raw,error:'数量超出有效数值范围'};
  }
  function read(book, kind, options = {}) {
    const path = options.path || '未命名文件.xlsx', rows = [], sources = [], warnings = [], errors = [];
    const result = {rows,sources,warnings,errors,needsOA:false,oaCandidates:[]};
    let discovery;
    try { discovery = discover(book,kind); }
    catch (error) { errors.push(path + ' / ' + error.message); return result; }
    const names = options.sheetNames ?? discovery.selectedNames;
    if (!Array.isArray(names) || !names.length || names.some(name => !discovery.candidates.includes(name)) || discovery.needsChoice && names.length !== 1) {
      errors.push(path + '：请选择需要读取的工作表'); return result;
    }
    let shipmentOA = '';
    if (kind === 'ship') {
      result.oaCandidates = pathOA(path);
      const override = String(options.oaOverride ?? '').trim();
      if (override) {
        const codes = oaCodes(override);
        if (codes.length === 1 && codes[0] === norm(override)) shipmentOA = codes[0];
        else { result.needsOA = true; errors.push(path + '：请输入唯一有效的发货OA号，例如 MDST-KJFHWC20261127001'); }
      } else if (options.allowBlankOA === true) warnings.push(path + '：发货OA号已确认留空');
      else if (result.oaCandidates.length === 1) shipmentOA = result.oaCandidates[0];
      else { result.needsOA = true; errors.push(path + '：' + (result.oaCandidates.length ? '发现多个发货OA号，请选择正确编号或确认留空' : '未找到发货OA号，请补充或确认留空')); }
    }
    for (const name of names) {
      let h;
      try { h = validateHeader(book,name,kind); }
      catch (error) { errors.push(path + ' / ' + error.message); continue; }
      const sheet = book.Sheets[name], date1904 = !!book.Workbook?.WBProps?.date1904;
      const relevant = new Set(h.columns.filter(c => c != null));
      const rowNumbers = [...new Set(cells(sheet).filter(entry => entry.r > h.row && relevant.has(entry.c)).map(entry => entry.r))].sort((a,b) => a-b);
      for (const r of rowNumbers) {
        const source = {path,sheet:name,row:r+1}, location = path + ' / ' + name + ' 第' + (r+1) + '行';
        const rawCells = h.columns.map(c => c == null ? null : sheet[X.utils.encode_cell({r,c})]);
        const row = rawCells.map(cell => textValue(cell,date1904));
        // A total label without material, SKU or order identity is not an item record.
        const total = value => /^(?:合计|总计|小计|数量合计|本页合计|本月合计|总合计)$/.test(value);
        const identityColumns = kind === 'stock' ? [2,3,4,5] : [4,5];
        if (row.slice(0,7).some(total) && identityColumns.every(c => !row[c] || total(row[c]))) {
          warnings.push(location + '：忽略明确合计行，避免重复计算数量'); continue;
        }
        for (let c=0; c<rawCells.length; c++) {
          const issue = invalidCell(rawCells[c]);
          if (issue) errors.push(path + ' / ' + name + '!' + X.utils.encode_cell({r,c:h.columns[c]}) + '（' + HEADERS[kind][c] + '）：' + issue);
        }
        const qty = quantity(rawCells[7]); row[7] = qty.value;
        if (qty.warning) warnings.push(location + '：' + qty.warning);
        if (qty.error) errors.push(location + '（数量）：' + qty.error);
        if (kind === 'ship') row[2] = shipmentOA;
        const blanks = row.slice(0,7).flatMap((v,c) => v === '' && !(kind === 'ship' && c === 2) ? [HEADERS[kind][c]] : []);
        if (blanks.length) warnings.push(location + '：' + blanks.join('、') + '为空，已保留原空白');
        rows.push(row); sources.push(source);
      }
    }
    return result;
  }
  async function readBook(bytes) {
    let input = bytes instanceof ArrayBuffer ? new Uint8Array(bytes) : bytes;
    if (input[0] === 0x50 && input[1] === 0x4b) {
      const zip = await Zip.loadAsync(input); let changed = false;
      for (const path of Object.keys(zip.files).filter(p => /^xl\/worksheets\/[^/]+\.xml$/.test(p))) {
        const xml = await zip.file(path).async('string');
        const next = xml.replace(/<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g, (cell,attrs,content) => {
          if (!content || !/<f(?:\s|>|\/)/.test(content) || /<v\b[^>]*>[\s\S]*?<\/v>/.test(content) || /<is\b[^>]*>[\s\S]*?<\/is>/.test(content)) return cell;
          // SheetJS can coerce missing string caches to empty values; retain a missing-cache marker.
          if (/\bt="(?:str|inlineStr)"/.test(attrs)) {
            changed = true;
            return '<c' + attrs.replace(/\s+t="(?:str|inlineStr)"/,'') + '>' + content.replace(/<v\b[^>]*(?:\/>|>\s*<\/v>)/g,'') + '</c>';
          }
          return cell;
        });
        if (next !== xml) zip.file(path,next);
      }
      if (changed) input = await zip.generateAsync({type:'uint8array'});
    }
    return X.read(input,{type:'array',cellNF:true,cellFormula:true,cellDates:false,sheetStubs:true});
  }
  function eligiblePath(path) {
    const parts = String(path ?? '').replace(/\\/g,'/').split('/').filter(Boolean);
    return !!parts.length && parts.every(part => !part.startsWith('.') && !part.startsWith('~$')) && /\.xlsx?$/i.test(parts[parts.length-1]);
  }
  function filename(month) {
    const match = /^(\d{4})-(0[1-9]|1[0-2])$/.exec(String(month ?? ''));
    if (!match) throw Error('请选择有效的年月');
    return match[1] + '年' + match[2] + '月备货&发货数据.xlsx';
  }
  return {HEADERS,readBook,discover,read,filename,eligiblePath};
});
