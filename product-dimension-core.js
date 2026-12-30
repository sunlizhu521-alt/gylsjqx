(function(root, factory) {
  if (typeof module === 'object' && module.exports) module.exports = factory(require('./vendor/xlsx.full.min.js'),require('./product-dimension-enrichment.js'));
  else root.ProductDimensionCore = factory(root.XLSX,root.ProductDimensionEnrichment);
})(typeof globalThis !== 'undefined' ? globalThis : this, function(XLSX, Enrichment) {
  'use strict';
  const MAPPING = [
    ['物料编码', '编码'], ['领星SKU', '领星SKU'], ['SKU', 'SKU'],
    ['金蝶名称', '名称'], ['金蝶创建时间', '创建日期'], ['物料分组', '物料分组']
  ];
  const value = cell => cell?.v ?? '';
  const text = value => String(value ?? '').trim();
  const date1904 = book => ['true', '1'].includes(String(book?.Workbook?.WBProps?.date1904).toLowerCase());
  const nonempty = cell => !!cell?.f || cell?.t === 'e' || value(cell) !== '';
  function signature(cells) {
    return JSON.stringify(cells.map(cell => value(cell) === '' ? ['', ''] : [cell?.t || typeof value(cell), value(cell)]));
  }
  function issue(issues, code, message, details = {}) {
    issues.push({severity:'error', code, message, ...details});
  }
  function locate(book, role, issues) {
    const label = role === 'dimension' ? '商品维度表' : '物料表';
    const required = [...MAPPING.map(pair => pair[role === 'dimension' ? 0 : 1]),...(role==='dimension'?Enrichment.FIELD_HEADERS:[])];
    const matches = [];
    if (!book?.SheetNames?.length) {
      issue(issues, 'missing-workbook', `请上传${label}`, {role});
      return null;
    }
    for (const name of book.SheetNames) {
      const sheet = book.Sheets[name];
      if (!sheet) continue;
      const rows = new Map(); let lastColumn = 0, count = 0;
      for (const address of Object.keys(sheet)) {
        if (!/^[A-Z]+[1-9]\d*$/.test(address) || !nonempty(sheet[address])) continue;
        const {r,c} = XLSX.utils.decode_cell(address);
        if (role === 'material' && r > 19) continue;
        if (r > 1048575 || c > 16383 || ++count > 2000000) {
          issue(issues, 'sheet-too-large', `${label}工作表${name}的数据超出安全处理范围`, {role}); return null;
        }
        if (!rows.has(r)) rows.set(r,new Map());
        rows.get(r).set(c,sheet[address]); lastColumn = Math.max(lastColumn,c);
      }
      const rowNumbers = [...rows.keys()].sort((a,b)=>a-b);
      if (role === 'dimension' && rowNumbers.length * (lastColumn+1) > 2000000) {
        issue(issues, 'sheet-too-large', `${label}工作表${name}的数据列跨度过大，请核对远端单元格`, {role}); return null;
      }
      for (const r of rowNumbers.filter(r=>r<=19)) {
        if (role === 'material') {
          const entries=[...rows.get(r)].map(([c,cell])=>[c,text(value(cell))]);
          if (!required.every(header=>entries.some(([,label])=>label===header))) continue;
          // Material exports may be wide and sparse; only these six columns are used.
          const columns=required.map(header=>entries.find(([,label])=>label===header)[0]);
          const duplicateHeaders=required.filter(header=>entries.filter(([,label])=>label===header).length>1);
          matches.push({name,sheet,rowNumbers,headers:required.slice(),columns,duplicateHeaders,headerRow:r+1});
          continue;
        }
        const headers = Array.from({length:lastColumn+1}, (_, c) => text(value(rows.get(r).get(c))));
        if (required.every(header => headers.includes(header))) matches.push({name, sheet, rowNumbers, headers, headerRow:r + 1});
      }
    }
    if (matches.length !== 1) {
      issue(issues, matches.length ? 'ambiguous-sheet' : 'missing-headers', matches.length
        ? `${label}有多个匹配的工作表或表头，请保留一个：${matches.map(m => `${m.name}第${m.headerRow}行`).join('、')}`
        : `${label}前20行未找到完整表头：${required.join('、')}`, {role});
      return null;
    }
    const match = matches[0];
    const duplicated = match.duplicateHeaders || required.filter(header => match.headers.indexOf(header) !== match.headers.lastIndexOf(header));
    if (duplicated.length) {
      issue(issues, 'duplicate-header', `${label}表头重复：${duplicated.join('、')}`, {role, sheet:match.name, row:match.headerRow});
      return null;
    }
    if (role === 'material') {
      const columns=new Set(match.columns),rows=new Set();let count=0;
      for (const address of Object.keys(match.sheet)) {
        if (!/^[A-Z]+[1-9]\d*$/.test(address) || !nonempty(match.sheet[address])) continue;
        const {r,c}=XLSX.utils.decode_cell(address);
        if (!columns.has(c) || r<match.headerRow) continue;
        if (r>1048575 || ++count>2000000) {
          issue(issues,'sheet-too-large',`${label}工作表${match.name}的必要字段数据超出安全处理范围`,{role});return null;
        }
        rows.add(r);
      }
      match.rowNumbers=[...rows].sort((a,b)=>a-b);
    }
    return match;
  }
  function readRows(table, role, issues, existingCodes = new Map()) {
    const codeColumn = table.headers.indexOf(role === 'dimension' ? '物料编码' : '编码');
    const mappedColumns = new Set(MAPPING.map(pair => table.headers.indexOf(pair[1])));
    const groups = new Map();
    let total = 0, formulaCount = 0;
    for (const r of table.rowNumbers.filter(r=>r>=table.headerRow)) {
      const cells = table.headers.map((_, c) => table.sheet[XLSX.utils.encode_cell({r, c:table.columns?.[c] ?? c})] || null);
      if (!cells.some(nonempty)) continue;
      total++;
      const codeCell = cells[codeColumn], rawCode = value(codeCell), code = text(rawCode);
      let valid = true;
      for (let c = 0; c < cells.length; c++) {
        if (role === 'material' && c !== codeColumn && (existingCodes.has(code) || !mappedColumns.has(c))) continue;
        const cell = cells[c];
        if (role === 'dimension' && ['当前日期','上架时间（月）','生命周期'].includes(table.headers[c])) { if (cell?.f) formulaCount++; continue; }
        const address = XLSX.utils.encode_cell({r, c:table.columns?.[c] ?? c});
        const details = {role, sheet:table.name, row:r + 1, column:table.headers[c], address};
        if (cell?.f) formulaCount++;
        if (cell?.t === 'e') {
          issue(issues, 'cell-error', `${table.name}!${address}是错误值，请先核对`, details);
          valid = false;
        } else if (cell?.f && (cell.v === undefined || cell.v === null)) {
          issue(issues, 'missing-formula-cache', `${table.name}!${address}的公式没有计算结果，请先在Excel中计算并保存`, details);
          valid = false;
        } else if (typeof cell?.v === 'number' && !Number.isFinite(cell.v)) {
          issue(issues, 'invalid-number', `${table.name}!${address}不是有效数值`, details);
          valid = false;
        }
      }
      const details = {role, sheet:table.name, row:r + 1, column:table.headers[codeColumn], address:XLSX.utils.encode_cell({r, c:table.columns?.[codeColumn] ?? codeColumn})};
      if (!code) {
        issue(issues, 'empty-code', `${table.name}第${r + 1}行有数据但物料编码为空`, details);
        valid = false;
      } else if (codeCell?.t !== 'e' && !((typeof rawCode === 'string') || (typeof rawCode === 'number' && Number.isSafeInteger(rawCode)))) {
        issue(issues, 'invalid-code', `${table.name}第${r + 1}行物料编码不是文本或安全整数，请将原始编码保存为文本`, details);
        valid = false;
      }
      if (!valid) continue;
      const row = {rowNumber:r + 1, cells, values:cells.map(value)};
      if (!groups.has(code)) groups.set(code, {code, rows:[]});
      groups.get(code).rows.push(row);
    }
    return {groups, total, formulaCount};
  }
  function analyze(dimensionWorkbook, materialWorkbook, settings = {}) {
    const issues = [];
    const dimension = locate(dimensionWorkbook, 'dimension', issues);
    const material = materialWorkbook ? locate(materialWorkbook, 'material', issues) : null;
    const result = {
      dimensionSheet:dimension?.name || '', materialSheet:material?.name || '',
      headerRow:dimension?.headerRow || 0, materialHeaderRow:material?.headerRow || 0,
      headers:dimension?.headers || [], groups:[], added:[], counts:{}, issues
    };
    if (!dimension || (materialWorkbook && !material)) return result;
    const target1904 = date1904(dimensionWorkbook), source1904 = date1904(materialWorkbook);
    const existing = readRows(dimension, 'dimension', issues);
    const incoming = material ? readRows(material, 'material', issues, existing.groups) : {groups:new Map(),total:0,formulaCount:0};
    result.groups = [...existing.groups.values()].map(group => ({
      ...group, conflict:group.rows.some(row => signature(row.cells) !== signature(group.rows[0].cells))
    }));
    for (const group of result.groups.filter(group => group.conflict)) {
      const keptRow = group.rows[0].rowNumber, droppedRows = group.rows.slice(1).map(row => row.rowNumber);
      issues.push({severity:'warning', code:'dimension-duplicate-conflict', role:'dimension', sheet:dimension.name,
        row:keptRow, sourceRows:[keptRow,...droppedRows],
        message:`编码${group.code}的重复行内容不同，原第${[keptRow,...droppedRows].join('、')}行全部保留，不合并或去重`});
    }
    for (const group of incoming.groups.values()) {
      if (existing.groups.has(group.code)) continue;
      const rows = group.rows.map(row => {
        const cells = dimension.headers.map(() => null);
        for (const [target, source] of MAPPING) {
          const sourceColumn = material.headers.indexOf(source);
          let sourceCell = row.cells[sourceColumn];
          if (target === '金蝶创建时间' && typeof sourceCell?.v === 'number' && source1904 !== target1904) {
            const serial = sourceCell.v + (source1904 ? 1462 : -1462);
            const before = XLSX.SSF.parse_date_code(sourceCell.v, {date1904:source1904});
            const after = XLSX.SSF.parse_date_code(serial, {date1904:target1904});
            if (!before || !after || ['y','m','d','H','M','S'].some(part => before[part] !== after[part])) {
              issue(issues, 'incompatible-date-system', `${material.name}第${row.rowNumber}行创建日期不能转换到商品维度表的日期系统，请先核对源文件`,
                {role:'material', sheet:material.name, row:row.rowNumber, column:source, address:XLSX.utils.encode_cell({r:row.rowNumber - 1, c:material.columns?.[sourceColumn] ?? sourceColumn})});
            } else {
              sourceCell = {...sourceCell, v:serial};
              delete sourceCell.w;
            }
          }
          const c = dimension.headers.indexOf(target);
          cells[c] = target === '物料编码' ? {t:'s', v:group.code}
            : ['SKU', '领星SKU'].includes(target) ? {t:'s', v:String(value(sourceCell))}
            : sourceCell;
        }
        return {rowNumber:row.rowNumber, cells, values:cells.map(value)};
      });
      const conflict = rows.some(row => signature(row.cells) !== signature(rows[0].cells));
      result.added.push({code:group.code, rows, sourceRows:rows.map(row => row.rowNumber), values:rows[0].values, conflict});
      if (conflict) issue(issues, 'new-material-conflict', `新增编码${group.code}在物料表第${rows.map(row => row.rowNumber).join('、')}行的映射内容不同，请先核对源文件`,
        {role:'material', sheet:material.name, row:rows[0].rowNumber, sourceRows:rows.map(row => row.rowNumber)});
    }
    result.counts = {
      dimensionRows:existing.total, dimensionUnique:existing.groups.size,
      dimensionDuplicateRows:[...existing.groups.values()].reduce((n, group) => n + group.rows.length - 1, 0),
      dimensionDuplicateGroups:result.groups.filter(group => group.rows.length > 1).length,
      dimensionConflictGroups:result.groups.filter(group => group.conflict).length,
      materialRows:incoming.total, materialUnique:incoming.groups.size,
      materialDuplicateRows:[...incoming.groups.values()].reduce((n, group) => n + group.rows.length - 1, 0),
      materialConflictGroups:result.added.filter(group => group.conflict).length,
      addedUnique:result.added.length, finalUnique:existing.groups.size + result.added.length, finalRows:existing.total + result.added.length,
      formulaCount:existing.formulaCount
    };
    return Enrichment.prepare(result,{...settings,date1904:target1904});
  }
  const rowKey=Enrichment.rowKey;
  function pendingByRow(result) {
    const grouped=new Map();
    for(const field of result.pendingFields||[]){const key=rowKey(field);if(!grouped.has(key))grouped.set(key,[]);grouped.get(key).push(field);}
    return grouped;
  }
  const reviewField=name=>!['当前日期','上架时间（月）','生命周期'].includes(name);
  function reviewToken(result,row,fields) {
    const pending=fields||(result.pendingFields||[]).filter(field=>rowKey(field)===rowKey(row));
    if(!pending.length)return '';
    // The processing date alone must not revoke a user's review on the next day.
    const values=row.values.filter((_,c)=>reviewField(result.headers[c]));
    return JSON.stringify([rowKey(row),values,pending.map(({field,reason,candidates})=>({field,reason,candidates}))]);
  }
  function unconfirmedRows(result) {
    const pending=pendingByRow(result);
    return (result.rows||[]).filter(row=>pending.has(rowKey(row))&&result.confirmations?.[rowKey(row)]!==reviewToken(result,row,pending.get(rowKey(row))));
  }
  // A row can be confirmed with some fields linked and others intentionally blank.
  function reviewedValues(result,id) {
    const token=result.confirmations[id];
    if(!token)return null;
    try {
      const [key,values]=JSON.parse(token);
      if(key===id&&Array.isArray(values))return values;
    } catch { /* Invalid tokens cannot confirm a row. */ }
    return null;
  }
  // Direct edits only. Batch edits and inferred values are never sources for other rows.
  function linkClassifications(result,directFields) {
    if(directFields?.size===0)return;
    const families=new Map(),reviewHeaders=result.headers.filter(reviewField);
    for(const row of result.rows) {
      const id=rowKey(row);
      if(directFields&&!directFields.has(id))continue;
      const edited=directFields?.get?.(id);
      for(const field of Enrichment.CLASS_FIELDS) {
        if(row.fields[field]?.method!=='manual'||edited&&!edited.has(field))continue;
        const c=result.headers.indexOf(field),value=row.values[c];
        if(!Enrichment.validClassification(field,value))continue;
        const variant=Enrichment.salesVariant(row.values,result.headers);
        if(!variant)break;
        if(!families.has(variant.family))families.set(variant.family,new Map());
        families.get(variant.family).set(field,{value,c,sku:variant.sku,code:row.code,targets:[]});
      }
    }
    if(!families.size)return;
    for(const row of result.rows) {
      const variant=Enrichment.salesVariant(row.values,result.headers);
      const sources=variant&&families.get(variant.family);
      if(!sources)continue;
      const reviewed=reviewedValues(result,rowKey(row));
      for(const [field,source] of sources) {
        const value=row.values[source.c];
        if(Enrichment.validClassification(field,value)&&value!==source.value)source.conflict=true;
        // 三级分类 is optional and may be blank without a pending-field entry.
        if(!Enrichment.blankCell(row.cells[source.c])||row.fields[field]?.method==='manual')continue;
        if(reviewed&&(reviewed[reviewHeaders.indexOf(field)]??'')==='')continue;
        source.targets.push(row);
      }
    }
    const linked=new Map(),conflicts=new Set();
    for(const sources of families.values())for(const [field,source] of sources) {
      if(source.conflict) {
        if(source.targets.length)conflicts.add(field);
        continue;
      }
      const {c,value}=source;
      for(const row of source.targets) {
        row.values[c]=value;row.cells[c]={t:'s',v:value};
        if(!row.updatedColumns.includes(c))row.updatedColumns.push(c);
        row.fields[field]={method:'linked-class',reason:`同款自动带入，来源 SKU ${source.sku}（物料编码 ${source.code}）。可单独修改。`};
        linked.set(rowKey(row),row);
        result.linkedFields++;
      }
    }
    result.linkConflicts=[...conflicts];
    if(!linked.size)return;
    result.pendingFields=result.pendingFields.filter(item=>linked.get(rowKey(item))?.fields[item.field]?.method!=='linked-class');
    result.pendingRows=result.counts.pendingRows=new Set(result.pendingFields.map(rowKey)).size;
    result.linkedLines=linked.size;
  }
  function resolve(analysis, overrides = {}, confirmations = {}, directFields) {
    const rows = [];
    const sources = analysis.groups.flatMap(group=>group.rows.map(chosen=>({group,chosen,isNew:false})))
      .sort((a,b)=>a.chosen.rowNumber-b.chosen.rowNumber)
      .concat(analysis.added.map(group=>({group,chosen:group.rows[0],isNew:true})));
    for (const {group,chosen,isNew} of sources) {
      const values=chosen.values.slice(),cells=chosen.cells.slice(),codeColumn=analysis.headers.indexOf('物料编码');
      values[codeColumn]=group.code;cells[codeColumn]={...cells[codeColumn],t:'s',v:group.code};delete cells[codeColumn].f;delete cells[codeColumn].F;delete cells[codeColumn].w;
      rows.push({code:group.code,sourceRow:chosen.rowNumber,values,cells,isNew,updatedColumns:[]});
    }
    const blocked = analysis.issues.some(item => item.severity === 'error');
    const enriched = !blocked ? Enrichment.enrich(analysis,rows,overrides) : {rows:[],pendingFields:[],pendingRows:0};
    const result = {...enriched,headers:analysis.headers.slice(),confirmations:{...confirmations},unresolved:[],counts:{...analysis.counts,resolvedRows:enriched.rows.length,pendingRows:enriched.pendingRows},issues:analysis.issues,canExport:false};
    result.linkedLines=0;result.linkedFields=0;result.linkConflicts=[];
    linkClassifications(result,directFields);
    const unconfirmed=new Set(unconfirmedRows(result).map(rowKey));
    result.unresolved=result.pendingFields.filter(field=>unconfirmed.has(rowKey(field)));
    result.canExport=!blocked&&!result.unresolved.length&&!Enrichment.validateResult(analysis,result).length;
    return result;
  }
  return {MAPPING, analyze, resolve,rowKey,reviewToken,unconfirmedRows,modelMayBeBlank:Enrichment.modelMayBeBlank,afterSalesPart:Enrichment.afterSalesPart,REQUIRED_HEADERS:Enrichment.REQUIRED_HEADERS,EDITABLE_HEADERS:Enrichment.EDITABLE_HEADERS,FIELD_HEADERS:Enrichment.FIELD_HEADERS,validateResult:Enrichment.validateResult};
});
