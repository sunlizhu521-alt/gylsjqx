(function(root, factory) {
  if (typeof module === 'object' && module.exports) module.exports = factory(require('./vendor/xlsx.full.min.js'), require('./vendor/jszip.min.js'), require('./quarter-budget-core.js'));
  else root.QuarterBudgetExport = factory(root.XLSX, root.JSZip, root.QuarterBudgetCore);
})(typeof globalThis !== 'undefined' ? globalThis : this, function(X, Zip, Core) {
  'use strict';
  const DETAIL_HEADERS = ['预估付款月份','供应商名称','付款主体','对公付款0A流程号','摘要','申请付款金额','付款时间','是否已支付','备注与处理依据','分类','跟单员','是否剔除','备注'];
  const CLASSIFIED_HEADERS = ['付款月份','分类','申请总金额','已付款金额','剩余付款金额','备注'];
  const MONTHLY_HEADERS = ['付款月份','申请总金额','已付款金额','剩余付款金额','备注'];
  const COMPARISON_HEADERS = ['付款月份','供应商名称','付款主体','分类','系统预算金额','手工预算金额','差异金额','核对结果','系统来源','手工来源'];
  const PREVIEW_HEADERS = ['预估付款月份','分类','跟单员','供应商名称','付款主体','对公付款0A流程号','摘要','申请付款金额','付款时间','系统预算金额','手工预算金额','差异金额','核对结果','系统来源','手工来源','备注与处理依据','核对处理','备注'];
  const amountFormat = row => row?.currency === 'USD' ? '"$"0.00' : '0.00';
  const RUILANGDE_SUBJECTS = new Set(['瑞朗德','河北瑞朗德医疗器械科技有限公司','河北瑞朗德医疗器械科技集团有限公司']);
  const isRuilangde = subject => RUILANGDE_SUBJECTS.has(String(subject ?? '').normalize('NFKC').replace(/\s+/g,''));
  const width = text => [...String(text)].reduce((n, c) => n + (c.codePointAt(0) > 255 ? 2 : 1), 0);

  function cell(value, format) {
    if (value === null || value === undefined) return {t:'s',v:''};
    if (typeof value === 'number') {
      if (!Number.isFinite(value)) throw new Error('导出金额或日期包含无效数字，请先核对。');
      return {t:'n',v:value,...(format ? {z:format} : {})};
    }
    return {t:'s',v:String(value)};
  }

  function money(cents,row) {
    if (!Number.isSafeInteger(cents)) throw new Error('预算汇总金额无效，请重新整理后导出。');
    return cell(cents / 100, amountFormat(row));
  }

  function month(key) {
    if (!key) return cell('月份待核对');
    const match = /^(\d{4})-(0[1-9]|1[0-2])$/.exec(key);
    if (!match) return cell(key);
    return {...cell(Number(match[1]) + '年' + Number(match[2]) + '月'),z:'@'};
  }

  function formatCell(value) {
    return value.t === 'n' && value.z ? X.SSF.format(value.z, value.v) : String(value.v ?? '');
  }

  function sourceList(sources) {
    const groups = new Map();
    for (const source of sources || []) {
      const key = [source.file || '来源',source.sheet || '工作表'].join(' / ');
      if (!groups.has(key)) groups.set(key,new Set());
      groups.get(key).add(String(source.row || '?') + (source.part > 1 ? '（第' + source.part + '期）' : ''));
    }
    return [...groups].map(([key,rows]) => key + ' / 第' + [...rows].join('、') + '行').join('\n');
  }

  function rowHeight(row, columns, sheetName, index) {
    const lines = Math.max(1, ...row.map((value, c) => formatCell(value).split(/\r\n|\r|\n/).reduce((n, line) => n + Math.max(1, Math.ceil(width(line) / (columns[c].wch - 2))), 0)));
    const height = Math.max(26, lines * 16 + 10);
    if (height > 409) throw new Error(`${sheetName}第${index + 1}行内容过长，超过Excel单行可显示范围，请缩短该行说明后导出。`);
    return height;
  }

  // Monthly sheets show outstanding checks row by row and contain no totals.
  exportBudget.canDownloadMonthly = function(result) {
    if (!Array.isArray(result?.records)) return false;
    const pending = (result.issues || []).filter(issue => issue.blocking && !issue.resolved);
    return pending.length ? pending.every(issue => ['comparison','paymentDate','amount'].includes(issue.type)) : result.canExport === true;
  };

  function validate(result, decisions = {}, monthly = false) {
    if (!Array.isArray(result?.records) || !Array.isArray(result.summary?.classified) || !Array.isArray(result.summary?.monthly) || !result.summary?.totals) {
      throw new Error('缺少季度预算整理结果，请先整理数据。');
    }
    if (monthly ? !exportBudget.canDownloadMonthly(result) : result.canExport === false || result.issues?.some(issue => issue.blocking && !issue.resolved)) throw new Error('仍有未完成的预算核对，请先处理后下载。');
    if (!monthly && result.records.some(record => record.excluded !== '是' && !Number.isSafeInteger(record.cents))) throw new Error('存在未剔除的无效或空白金额，请补充金额或明确剔除后下载。');
    if (typeof Core?.isAccuratePaymentDate !== 'function') throw new Error('付款日期校验工具未加载，请刷新后重试。');
    for (const record of result.records.filter(record => record.excluded !== '是')) {
      const accurate = Core.isAccuratePaymentDate(record.paymentTime);
      if (!monthly && !accurate) throw new Error('存在缺少准确付款日期的记录，请手工补填预计付款日期后下载。');
      const decision = decisions[record.id];
      if (record.requiresEstimatedPaymentDate && Object.prototype.hasOwnProperty.call(decision || {},'estimatedPaymentDate')) {
        const value = String(decision.estimatedPaymentDate ?? '').trim();
        if ((Core.isAccuratePaymentDate(value) ? value : '') !== (accurate ? record.paymentTime : '')) throw new Error('预计付款日期已变化，请重新整理后下载。');
      }
    }
  }

  function confirmationNote(record, decisions) {
    const decision = decisions[record.id];
    if (record.excluded === '是' || decision?.excluded !== '否') return '';
    return String(decision.reason ?? '').trim();
  }

  function detailSheet(name,records,decisions) {
    const rows = [DETAIL_HEADERS.map(v => cell(v)), ...records.map(r => [
      r.monthKey ? month(r.monthKey) : {...cell(r.month == null ? '' : String(r.month)),z:'@'}, cell(r.supplier), cell(r.subject), cell(r.oa), cell(r.summary), cell(typeof r.amount === 'string' && Number.isSafeInteger(r.cents) ? r.cents / 100 : r.amount, amountFormat(r)),
      paymentDate(r.paymentTime), cell(r.status), cell(r.notes), cell(r.category), cell(r.owner), cell(r.excluded), cell(confirmationNote(r,decisions))
    ])];
    return {name,rows,widths:[18,34,20,29,56,18,18,15,76,17,15,13,76],headers:new Set([0]),totals:new Set(),filterAll:true,records,paidColumns:[5,7]};
  }

  async function exportBudget(result,{decisions={}}={}) {
    validate(result,decisions);
    const ordinary=[],ruilangde=new Map();
    for (const record of result.records) {
      if (!isRuilangde(record.subject)) { ordinary.push(record);continue; }
      const key=monthKey(record);
      if (!ruilangde.has(key)) ruilangde.set(key,[]);
      ruilangde.get(key).push(record);
    }
    const budgetTotals = Core.currencyTotals(result.summary);
    const totalLabel = (r,mixed) => r.currency==='USD'?'合计（美元）':mixed?'合计（人民币）':'合计';
    const budgetAmounts = r => [money(r.totalCents,r),money(r.paidCents,r),money(r.remainingCents,r)];
    const summaryRows = [CLASSIFIED_HEADERS.map(v => cell(v)), ...result.summary.classified.map(r => [
      month(r.monthKey), cell(r.category), ...budgetAmounts(r), cell('')
    ])];
    const totalRows = new Set();
    function addTotals(classified) {
      for(const total of budgetTotals) {
        totalRows.add(summaryRows.length);
        summaryRows.push([cell(totalLabel(total,budgetTotals.length>1)),...(classified?[cell('')]:[]),...budgetAmounts(total),cell('')]);
      }
    }
    addTotals(true);
    summaryRows.push([]);
    const summaryHeaders = new Set([0, summaryRows.length]);
    summaryRows.push(MONTHLY_HEADERS.map(v => cell(v)), ...result.summary.monthly.map(r => [
      month(r.monthKey), ...budgetAmounts(r), cell('')
    ]));
    addTotals(false);
    const sheets = [
      detailSheet('付款汇总明细',ordinary,decisions),
      {name:'付款预算汇总', rows:summaryRows, widths:[19,20,20,20,20,58], headers:summaryHeaders, totals:totalRows}
    ];
    if (result.comparison) {
      const comparison = result.comparison;
      if (!Array.isArray(comparison.rows) || !comparison.totals) throw new Error('缺少下月预算对比结果，请重新整理。');
      const comparisonAmounts = row => [money(row.systemCents,row),money(row.manualCents,row),money(row.differenceCents,row)];
      const rows = [COMPARISON_HEADERS.map(value => cell(value)), ...comparison.rows.map(row => [
        month(row.monthKey),cell(row.supplier),cell(row.subject),cell(row.category),...comparisonAmounts(row),cell(row.status),cell(sourceList(row.systemSources)),cell(sourceList(row.manualSources))
      ])];
      const totals = new Set(), filterEnd=rows.length-1;
      const comparisonTotals = Core.currencyTotals(comparison);
      for(const total of comparisonTotals){
        totals.add(rows.length);
        rows.push([month(comparison.monthKey),cell(totalLabel(total,comparisonTotals.length>1)),cell(''),cell(''),...comparisonAmounts(total),cell('系统预算减手工预算'),cell(''),cell('')]);
      }
      sheets.push({name:'下月预算对比',rows,widths:[18,34,20,30,20,20,20,25,76,76],headers:new Set([0]),totals,filterEnd});
    }
    for (const key of [...ruilangde.keys()].sort((a,b)=>(a==='@undated')-(b==='@undated')||a.localeCompare(b))) sheets.push(detailSheet(monthName(key)+'-瑞朗德',ruilangde.get(key),decisions));
    return writeSheets(sheets,result);
  }

  async function writeSheets(sheets,result) {
    const book = X.utils.book_new();
    for (const info of sheets) {
      const sheet = X.utils.aoa_to_sheet(info.rows);
      sheet['!cols'] = info.widths.map(wch => ({wch}));
      sheet['!rows'] = info.rows.map((row, index) => ({hpt:row.length ? rowHeight(row, sheet['!cols'], info.name, index) : 12}));
      if (info.name === '付款汇总明细' || info.filterAll) sheet['!autofilter'] = {ref:sheet['!ref']};
      else if (info.filterEnd > 0) sheet['!autofilter'] = {ref:X.utils.encode_range({s:{r:0,c:0},e:{r:info.filterEnd,c:info.widths.length-1}})};
      info.sheet = sheet;
      X.utils.book_append_sheet(book, sheet, info.name);
    }

    const zip = await Zip.loadAsync(X.write(book, {type:'array',bookType:'xlsx'}));
    let styles = await zip.file('xl/styles.xml').async('string');
    const original = styles.match(/<cellXfs\b[^>]*>([\s\S]*?)<\/cellXfs>/)[1].match(/<xf\b[^>]*(?:\/>|>[\s\S]*?<\/xf>)/g);
    const formats = original.map(s => s.match(/\bnumFmtId="(\d+)"/)?.[1] || '0'), count = formats.length;
    const fonts = '<fonts count="3"><font><sz val="11"/><color rgb="FF172033"/><name val="等线"/></font><font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="等线"/></font><font><b/><sz val="11"/><color rgb="FF172033"/><name val="等线"/></font></fonts>';
    const fills = '<fills count="5"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FFFFFFFF"/><bgColor indexed="64"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FF315B9D"/><bgColor indexed="64"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FFFFC7CE"/><bgColor indexed="64"/></patternFill></fill></fills>';
    const borders = '<borders count="2"><border><left/><right/><top/><bottom/><diagonal/></border><border>' + ['left','right','top','bottom'].map(side => `<${side} style="thin"><color rgb="FF404040"/></${side}>`).join('') + '<diagonal/></border></borders>';
    const xf = (format, font, fill) => `<xf numFmtId="${format}" fontId="${font}" fillId="${fill}" borderId="1" xfId="0" applyNumberFormat="1" applyAlignment="1" applyBorder="1" applyFill="1" applyFont="1"><alignment horizontal="center" vertical="center" wrapText="1" shrinkToFit="0"/></xf>`;
    const bodyStyles = [[0,2],[0,4],[2,2]].map(([font,fill]) => formats.map(f => xf(f,font,fill)).join('')).join('');
    styles = styles.replace(/<fonts\b[^>]*>[\s\S]*?<\/fonts>/, fonts).replace(/<fills\b[^>]*>[\s\S]*?<\/fills>/, fills).replace(/<borders\b[^>]*>[\s\S]*?<\/borders>/, borders)
      .replace(/<cellXfs\b[^>]*>[\s\S]*?<\/cellXfs>/, `<cellXfs count="${count * 3 + 1}">${bodyStyles}${xf(0,1,3)}</cellXfs>`);
    zip.file('xl/styles.xml', styles);
    for (let index = 0; index < sheets.length; index++) {
      const info = sheets[index], path = `xl/worksheets/sheet${index + 1}.xml`;
      let xml = await zip.file(path).async('string');
      xml = xml.replace(/<c\b([^>]*?)(\/?)>/g, (tag, attrs, end) => {
        const address = attrs.match(/\br="([A-Z]+)(\d+)"/);
        if (!address) return tag;
        const row = Number(address[2]) - 1, col = X.utils.decode_col(address[1]);
        const old = Number(attrs.match(/\bs="(\d+)"/)?.[1] || 0), record = info.records?.[row-1];
        const comparison = info.comparisons ? info.comparisons[row-1] : info.name === '下月预算对比' ? result.comparison.rows[row-1] : null;
        const red = record && (record.related === true || record.excluded === '是' || (record.status === '已支付' && (info.paidColumns || [5,6]).includes(col))) || comparison && comparison.status !== '一致';
        const style = info.headers.has(row) ? count * 3 : old + (red ? count : info.totals.has(row) ? count * 2 : 0);
        return '<c' + attrs.replace(/\s+s="\d+"/, '') + ` s="${style}"${end}>`;
      });
      const views = '<sheetViews><sheetView workbookViewId="0" showGridLines="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/><selection pane="bottomLeft" activeCell="A2" sqref="A2"/></sheetView></sheetViews>';
      xml = /<sheetViews\b/.test(xml) ? xml.replace(/<sheetViews\b[^>]*>[\s\S]*?<\/sheetViews>/, views) : xml.replace(/<(?:sheetFormatPr|cols|sheetData)\b/, match => views + match);
      zip.file(path, xml);
    }
    return zip.generateAsync({type:'uint8array',compression:'DEFLATE'});
  }

  const monthKey = record => /^(?:19\d{2}|[2-9]\d{3})-(?:0[1-9]|1[0-2])$/.test(record.monthKey || '') ? record.monthKey : '@undated';
  const monthName = key => key === '@undated' ? '月份待核对' : formatCell(month(key));
  function previewEntries(result,decisions={}) {
    if (!Array.isArray(result?.records)) return [];
    if (!Core?.duplicateReviewGroups || !Core.confirmedDuplicateRecord) throw new Error('季度预算核心工具未加载，请刷新后重试。');
    const folded=new Set(),groups=new Map(),records=new Map(result.records.map(r=>[r.id,r])),manual=new Map((result.manualRecords || []).map(r=>[r.id,r]));
    for (const group of Core.duplicateReviewGroups(result)) {
      const kept=Core.confirmedDuplicateRecord(group,decisions);
      for (const r of group.records) { groups.set(r.id,group);if (kept && r.id!==kept.id) folded.add(r.id); }
    }
    const entries=[],included=new Set();
    for (const comparison of result.comparison?.rows || []) {
      const record=records.get(comparison.systemRecordId || comparison.manualRecordId);
      const movedRecord=!comparison.systemRecordId && record?.excluded!=='是' && record && record.monthKey!==comparison.monthKey ? record : null;
      if (record && !movedRecord) {
        if (!folded.has(record.id)) { entries.push({record,comparison,group:groups.get(record.id),manualOnly:false});included.add(record.id); }
        continue;
      }
      if (comparison.systemRecordId) continue;
      const original=manual.get(comparison.manualRecordId) || {...comparison,id:comparison.manualRecordId,source:comparison.manualSources?.[0]};
      entries.push({record:original,comparison,manualOnly:true,movedRecord});
    }
    for (const record of result.records) if (!folded.has(record.id) && !included.has(record.id)) entries.push({record,group:groups.get(record.id),manualOnly:false});
    return entries;
  }

  exportBudget.months = function(result,decisions={}) {
    const counts=new Map();
    for (const entry of previewEntries(result,decisions)) {const key=monthKey(entry.record);counts.set(key,(counts.get(key)||0)+1);}
    return [...counts].sort(([a],[b])=>(a==='@undated')-(b==='@undated')||a.localeCompare(b)).map(([key,count])=>({key,label:monthName(key),count}));
  };

  function paymentDate(value) {
    const text=String(value ?? ''),date=/^\d{4}-\d{2}-\d{2}$/.test(text)?new Date(text+'T00:00:00Z'):null;
    if (!date || !Number.isFinite(date.getTime()) || date.toISOString().slice(0,10)!==text || text<'1900-01-01') return cell(value);
    const serial=(date.getTime()-Date.UTC(1899,11,30))/86400000;
    return cell(serial<61?serial-1:serial,'yyyy"年"mm"月"dd"日"');
  }

  function reviewText(entry,decisions) {
    const {record:r,group,manualOnly,movedRecord}=entry,d=decisions[r.id],kept=group&&Core.confirmedDuplicateRecord(group,decisions);
    const needsDate=!manualOnly && r.excluded!=='是' && !Core.isAccuratePaymentDate(r.paymentTime);
    const needsAmount=r.cents==null || entry.comparison?.status==='金额待核对';
    let label=needsDate || needsAmount ? '保留' : '保留（无需确认）';
    if(r.excluded==='是'||d?.excluded==='是')label='已剔除';
    else if(kept)label='已确认保留';
    else if(movedRecord)label=entry.comparison.reviewed?'已确认保留至'+Core.monthLabel(movedRecord)+'，原月仅作手工基准，无需重复确认':'待确认不一致；系统预算已移至'+Core.monthLabel(movedRecord);
    else if(d?.excluded==='否')label='已确认保留';
    else if(entry.comparison?.status==='一致')label=needsDate?'金额一致':'一致，自动通过';
    else if(manualOnly&&entry.comparison?.reviewed)label='已沿用对应付款行的剔除确认，无需再次确认';
    else if(entry.comparison)label=entry.comparison.reviewed?'已确认':'待确认不一致';
    if(needsAmount)label+='，金额待核对';
    if(needsDate)label+='，预计付款日期待补填';
    return [label,d?.reason?'核对说明：'+d.reason:'',manualOnly?'手工原金额保留':r.status?'付款状态：'+r.status:'',r.source?'来源：'+sourceList([r.source]):'',kept?'合并来源：'+sourceList(group.records.map(r=>r.source)):''].filter(Boolean).join('\n');
  }

  exportBudget.byMonth = async function(result,{months,decisions={}}={}) {
    validate(result,decisions,true);
    if (result.records.some(r=>['是','否'].includes(decisions[r.id]?.excluded)&&r.excluded!==decisions[r.id].excluded)) throw new Error('核对选择已变化，请重新整理后下载。');
    const incomplete = result.issues?.some(issue=>issue.type==='amount' && issue.blocking && !issue.resolved);
    const detailMoney = (cents,row) => incomplete && cents === null ? cell('金额待核对') : money(cents,row);
    for (const r of [...result.summary.classified,...result.summary.monthly,...Core.currencyTotals(result.summary)]) for (const field of ['totalCents','paidCents','remainingCents']) detailMoney(r[field]);
    for (const r of [...(result.comparison?.rows || []),...(result.comparison?Core.currencyTotals(result.comparison):[])]) for (const field of ['systemCents','manualCents','differenceCents']) detailMoney(r?.[field]);
    if (!Array.isArray(months) || !months.length) throw new Error('请至少选择一个要下载的月份。');
    const entries=previewEntries(result,decisions),available=new Set(entries.map(e=>monthKey(e.record)));
    if (months.some(key=>typeof key!=='string'||!available.has(key))) throw new Error('选择的月份无效或没有可下载明细，请重新选择。');
    const keys=[...new Set(months)].sort((a,b)=>(a==='@undated')-(b==='@undated')||a.localeCompare(b));
    const sheets=keys.flatMap(key=>[false,true].flatMap(ruilangde=>{
      const selected=entries.filter(e=>monthKey(e.record)===key && isRuilangde(e.manualOnly?e.comparison.subject:e.record.subject)===ruilangde);
      if (!selected.length) return [];
      const rows=[PREVIEW_HEADERS.map(v=>cell(v)),...selected.map(entry=>{
        const r=entry.record,c=entry.comparison,display=entry.manualOnly?c:r,cents=entry.manualOnly?c.manualCents:r.cents;
        const state=c?.status || (!result.comparison?'未上传手工预算':r.monthKey!==result.comparison.monthKey?'非对比月份':r.excluded==='是'?'已剔除':'未参与对比');
        const amounts=c?[detailMoney(c.systemCents,c),detailMoney(c.manualCents,c),detailMoney(c.differenceCents,c)]:[detailMoney(r.excluded==='是'?0:r.cents,r),cell(''),cell('')];
        return [cell(Core.monthLabel(display)),cell(display.category),cell(display.owner),cell(display.supplier),cell(display.subject),cell(display.oa),cell(display.summary),Number.isSafeInteger(cents)?money(cents,display):cell(String(display.amount ?? '')),paymentDate(display.paymentTime),...amounts,cell(state),cell(sourceList(c?c.systemSources:r.source?[r.source]:[])),cell(sourceList(c?.manualSources)),cell([display.notes,c?.comparisonNote].filter(Boolean).join('\n')),cell(reviewText(entry,decisions)),cell(confirmationNote(r,decisions))];
      })];
      return [{name:monthName(key)+(ruilangde?'-瑞朗德':''),rows,widths:[18,28,15,34,20,29,52,18,18,20,20,20,22,62,62,76,80,76],headers:new Set([0]),totals:new Set(),filterAll:true,records:selected.map(e=>e.record),comparisons:selected.map(e=>e.comparison),paidColumns:[7,16]}];
    }));
    return writeSheets(sheets,result);
  };
  return exportBudget;
});
