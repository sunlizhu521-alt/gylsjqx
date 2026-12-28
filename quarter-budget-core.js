(function(root, factory) {
  if (typeof module === 'object' && module.exports) module.exports = factory(require('./quarter-budget-import.js'));
  else root.QuarterBudgetCore = factory(root.QuarterBudgetImport);
})(typeof globalThis !== 'undefined' ? globalThis : this, function(Import) {
  'use strict';
  const HEADERS = ['预估付款月份','供应商名称','付款主体','对公付款0A流程号','摘要','申请付款金额','是否已支付','备注','分类','跟单员','是否剔除'];
  const ROLES = ['negotiated','ledger','budget','manualBudget'];
  const text = v => String(v ?? '').trim();
  const isAccuratePaymentDate = value => typeof value === 'string' && /^(?:19\d{2}|[2-9]\d{3})-\d{2}-\d{2}$/.test(value) && new Date(value+'T00:00:00Z').toJSON()?.slice(0,10) === value;
  const norm = v => text(v).normalize('NFKC').replace(/\s+/g, '');
  const entity = v => ({'浙江迈德斯特医疗器械科技有限公司':'迈德斯特','杭州国源养老科技有限公司':'国源'}[norm(v)] || norm(v));
  const currency = r => r.currency==='USD'?'USD':'CNY';
  const currencyTotals = result => result.usdTotals ? [result.totals,result.usdTotals] : [result.totals];
  function finishTotals(units,finish) {
    const totals = units.has('CNY') || !units.has('USD') ? finish(units.get('CNY')) : null;
    if (!units.has('USD')) return {totals};
    const usdTotals = {...finish(units.get('USD')),currency:'USD'};
    return totals ? {totals,usdTotals} : {totals:usdTotals};
  }
  const comparisonKey = r => JSON.stringify([r.monthKey || '',norm(r.supplier),entity(r.subject),norm(r.category),currency(r)]);
  const usable = v => v && !['待核对','未提交OA','不支付'].includes(norm(v));
  function oaKey(value) {
    const key = text(value).normalize('NFKC').toUpperCase();
    return /^[A-Z][A-Z0-9_-]*\d[A-Z0-9_-]*$/.test(key) ? key : '';
  }
  const sourceLabel = s => `${s?.file || '来源'} / ${s?.sheet || '工作表'} 第${s?.row || '?'}行${s?.part ? ' 第'+s.part+'期' : ''}`;
  const append = (record, note) => { if (note && !String(record.notes || '').includes(note)) record.notes = [record.notes, note].filter(Boolean).join('\n'); };
  const formatMoney = (cents,unit) => cents == null ? '' : (unit==='USD'?'$':'') + (cents / 100).toLocaleString('zh-CN', {minimumFractionDigits:2,maximumFractionDigits:2});
  const monthLabel = record => /^\d{4}-\d{2}$/.test(record.monthKey || '') ? `${record.monthKey.slice(0,4)}年${Number(record.monthKey.slice(5))}月` : '月份待核对';
  const toRow = r => [r.month ?? null,r.supplier,r.subject,r.oa,r.summary,r.amount ?? null,r.status,r.notes,r.category,r.owner,r.excluded];
  const message = w => typeof w === 'string' ? w : w?.message || String(w);
  function resolveBudgetStartMonth(inputs={}, options={}) {
    const selected=text(options.budgetStartMonth);
    if(selected){
      if(!/^(?:19\d{2}|[2-9]\d{3})-(?:0[1-9]|1[0-2])$/.test(selected))throw Error('请选择有效的预算起月');
      return selected;
    }
    const manual=inputs.manualBudget?.book&&Import.inferManualMonth(inputs.manualBudget);
    if(manual)return manual;
    const now=options.now===undefined?new Date():new Date(options.now);
    if(!Number.isFinite(now.getTime()))throw Error('预算起月的参考日期无效');
    const beijing=new Date(now.getTime()+8*3600000),next=new Date(Date.UTC(beijing.getUTCFullYear(),beijing.getUTCMonth()+1,1));
    return next.toISOString().slice(0,7);
  }
  function safeCents(value) {
    if(value>BigInt(Number.MAX_SAFE_INTEGER)||value<BigInt(Number.MIN_SAFE_INTEGER))throw Error('汇总金额超过可安全统计范围');
    return Number(value);
  }
  const validQuote = quote => isAccuratePaymentDate(quote?.date) &&
    /^\d{1,3}(?:\.\d{1,8})?$/.test(quote.rate) && Number(quote.rate)>0;
  function usdQuote(payload,day) {
    const pairs=payload?.data?.searchlist;
    if(payload?.head?.rep_code!=='200'||!Array.isArray(pairs)||!pairs.includes('USD/CNY')||!Array.isArray(payload.records)||!isAccuratePaymentDate(day)) throw Error('中间价数据格式异常');
    const latest=payload.records.filter(row=>isAccuratePaymentDate(row?.date)&&row.date<=day).sort((a,b)=>b.date.localeCompare(a.date))[0];
    if(!Array.isArray(latest?.values)||latest.values.length!==pairs.length)throw Error('未取得对应币种的中间价');
    const quote={date:latest.date,rate:String(latest.values[pairs.indexOf('USD/CNY')]??'').trim()};
    if(!validQuote(quote)||Date.parse(day)-Date.parse(quote.date)>31*86400000) throw Error('未取得有效的美元中间价');
    return quote;
  }
  const hasUsd = result => Boolean(result?.records.some(r=>currency(r)==='USD') || result?.comparison?.rows?.some(r=>currency(r)==='USD'));

  // Keep matching, duplicate decisions and review history in the source currency.
  function rmbRow(row,quote) {
    if(!row||currency(row)!=='USD')return row;
    if(!validQuote(quote))throw Error('美元中间价不可用，请重新获取后下载。');
    const [whole,fraction='']=String(quote.rate).split('.');
    const numerator=BigInt(whole+fraction),scale=10n**BigInt(fraction.length);
    function convert(cents) {
      if(cents==null)return null;
      if(!Number.isSafeInteger(cents))throw Error('美元金额超出有效范围');
      const product=BigInt(cents)*numerator;
      return safeCents((product+(product<0n?-scale:scale)/2n)/scale);
    }
    const cents=convert(row.cents);
    const note=(usd,cny)=>usd==null?'':`美元 ${formatMoney(usd,'USD')}，按 ${quote.date} 中间价 ${quote.rate} 折合人民币 ${formatMoney(cny)} 元`;
    const converted={...row,currency:'CNY',cents,amount:cents==null?row.amount:cents/100,exchangeNote:note(row.cents,cents)};
    if('systemCents' in row){
      const system=convert(row.systemCents),manual=convert(row.manualCents);
      converted.systemCents=system;
      converted.manualCents=manual;
      converted.differenceCents=system==null||manual==null?null:safeCents(BigInt(system)-BigInt(manual));
      if(row.systemRecordId&&row.manualRecordId&&row.manualCents!=null&&row.manualCents!==row.systemCents){
        converted.exchangeNote=[converted.exchangeNote,'手工预算 '+note(row.manualCents,manual)].filter(Boolean).join('\n');
      }
    }
    return converted;
  }
  function rmbReport(result,quote) {
    if(!hasUsd(result))return result;
    const records=result.records.map(r=>rmbRow(r,quote)),report={...result,records,summary:summarize(records)};
    if(result.comparison){
      const rows=result.comparison.rows.map(r=>rmbRow(r,quote));
      report.comparison={...result.comparison,rows,...comparisonTotals(rows)};
      delete report.comparison.usdTotals;
    }
    return report;
  }
  function duplicateReviewGroups(result) {
    const records=new Map((result?.records || []).map(r=>[r.id,r])),groups=[];
    const validMonth=value=>/^(?:19\d{2}|[2-9]\d{3})-(?:0[1-9]|1[0-2])$/.test(value || '');
    const sourceMonth=r=>r.originalMonthKey ?? r.monthKey ?? '';
    for(const issue of result?.issues || []){
      if(issue.type!=='duplicate')continue;
      const related=[...new Set(issue.recordIds || [])].map(id=>records.get(id)).filter(Boolean),buckets=new Map();
      for(const r of related){
        let monthKey=sourceMonth(r);
        // Only the review grouping borrows a unique matching month; source records stay unchanged.
        if(!monthKey&&known(r.supplier)&&known(r.subject)&&Number.isSafeInteger(r.cents)&&norm(r.summary)){
          const months=new Set(related.filter(other=>other.source?.role!==r.source?.role&&norm(other.supplier)===norm(r.supplier)&&entity(other.subject)===entity(r.subject)&&other.cents===r.cents&&currency(other)===currency(r)&&norm(other.summary)===norm(r.summary)&&validMonth(sourceMonth(other))).map(sourceMonth));
          if(months.size===1)monthKey=[...months][0];
        }
        const key=JSON.stringify([norm(r.supplier),entity(r.subject),monthKey,r.cents ?? null,currency(r)]);
        if(!buckets.has(key))buckets.set(key,{records:[],monthKey,monthInferred:false});
        const bucket=buckets.get(key);bucket.records.push(r);bucket.monthInferred ||= monthKey!==sourceMonth(r);
      }
      for(const {records:items,monthKey,monthInferred} of buckets.values()){
        const first=items[0],cents=Number.isSafeInteger(first.cents)?first.cents:null;
        let restriction='';
        if(items.length<2)restriction='本金额仅一条记录，请确认不合并或逐笔核对';
        else if(cents===null)restriction='金额未确定，请逐笔核对';
        else if(!known(first.supplier)||!known(first.subject)||!validMonth(monthKey))restriction='供应商、主体或付款月份未明确，请逐笔核对';
        else if(new Set(items.map(r=>oaKey(r.oa)).filter(Boolean)).size>1)restriction='存在不同OA流程号，请逐笔核对';
        else if(items.some(r=>!ROLES.includes(r.source?.role)))restriction='来源类型未明确，请逐笔核对';
        else if(new Set(items.map(r=>r.source.role)).size!==items.length)restriction='同一来源含多笔记录或分期，请逐笔核对';
        groups.push({id:JSON.stringify([issue.id,first.id]),records:items,cents,monthKey,monthInferred,canMerge:!restriction,restriction});
      }
    }
    return groups;
  }
  function applyDuplicateReviewDecision(result, decisions={}, groupId, choice) {
    const group=duplicateReviewGroups(result).find(g=>g.id===groupId);
    if(!group)throw Error('疑似重复分组已变化，请重新核对');
    let kept=null;
    if(typeof choice==='string'&&choice.startsWith('keep:')){
      kept=group.records.find(r=>r.id===choice.slice(5));
      if(!kept)throw Error('保留记录不属于当前分组');
      if(!group.canMerge)throw Error(group.restriction);
    }else if(choice!==''&&choice!=='separate')throw Error('请选择不合并或要保留的来源');
    const next=Object.fromEntries(Object.entries(decisions).map(([id,value])=>[id,{...value}]));
    const note=kept?'人工确认同笔款项，仅保留：'+sourceLabel(kept.source):'人工确认不同款项，分别保留';
    const generated=new Set(['人工确认不同款项，分别保留',...group.records.map(r=>'人工确认同笔款项，仅保留：'+sourceLabel(r.source))]);
    for(const r of group.records){
      if(choice===''){
        const date=decisions[r.id]?.estimatedPaymentDate;
        if(typeof date==='string'&&date.trim())next[r.id]={excluded:'',reason:'',estimatedPaymentDate:date};
        else delete next[r.id];
        continue;
      }
      const previous=typeof decisions[r.id]?.reason==='string'?decisions[r.id].reason:'';
      const reason=[previous.split(/\r?\n/).filter(line=>!generated.has(line)).join('\n'),note].filter(Boolean).join('\n');
      next[r.id]={...next[r.id],excluded:kept&&r.id!==kept.id?'是':'否',reason};
    }
    return next;
  }
  function confirmedDuplicateRecord(group, decisions={}) {
    if(!group?.canMerge)return null;
    const kept=group.records.filter(r=>decisions[r.id]?.excluded==='否'&&r.excluded!=='是');
    if(kept.length!==1)return null;
    const record=kept[0],note='人工确认同笔款项，仅保留：'+sourceLabel(record.source);
    return group.records.every(r=>decisions[r.id]?.excluded===(r.id===record.id?'否':'是')&&text(decisions[r.id]?.reason).split(/\r?\n/).includes(note))?record:null;
  }
  function sameParty(a,b) {
    if (currency(a)!==currency(b)) return false;
    if (usable(a.supplier) && usable(b.supplier) && norm(a.supplier) !== norm(b.supplier)) return false;
    if (usable(a.subject) && usable(b.subject) && entity(a.subject) !== entity(b.subject)) return false;
    return true;
  }
  function matchingIdentity(record, evidence) {
    if (!sameParty(record, evidence)) return false;
    const a=oaKey(record.oa), b=oaKey(evidence.oa);
    if (a && b) return a===b;
    return !a && !b && usable(record.supplier) && norm(record.supplier)===norm(evidence.supplier) && usable(record.subject) && entity(record.subject)===entity(evidence.subject) && norm(record.summary) && norm(record.summary)===norm(evidence.summary);
  }
  function moneyInNotes(record, cents) {
    if (!/差额|排期/.test(record.notes || '')) return false;
    return [...String(record.notes).matchAll(/\d[\d,]*(?:\.\d{1,2})?/g)].some(m=>Math.round(Number(m[0].replace(/,/g,''))*100)===cents);
  }
  const evidenceOrder = e => [e.monthKey || '9999-99',String(e.source?.row || 0).padStart(8,'0'),String(e.order ?? e.part ?? e.source?.part ?? 0).padStart(8,'0'),e.id].join(':');
  function summarize(records) {
    const groups=new Map(), months=new Map(), all=new Map();
    function add(map,key,r) {
      if (!map.has(key)) map.set(key,{currency:currency(r),monthKey:r.monthKey || '',category:r.category,total:0n,paid:0n,incomplete:false});
      if (r.cents===null || r.cents===undefined) { map.get(key).incomplete=true; return; }
      if (!Number.isSafeInteger(r.cents)) throw Error(sourceLabel(r.source)+'：金额超过可安全统计范围');
      const t=map.get(key);t.total+=BigInt(r.cents);if(r.status==='已支付')t.paid+=BigInt(r.cents);
    }
    for (const r of records.filter(r=>r.excluded!=='是')) {
      const key=JSON.stringify([r.monthKey || '',currency(r)]);
      add(groups,JSON.stringify([key,r.category]),r);
      add(months,key,r);
      add(all,currency(r),r);
    }
    function finish(t,category=true) {
      const total=safeCents(t.total),paid=safeCents(t.paid),remaining=safeCents(t.total-t.paid);
      return {...(t.currency==='USD'?{currency:'USD'}:{}),monthKey:t.monthKey,...(category?{category:t.category}:{}),totalCents:t.incomplete?null:total,paidCents:t.incomplete?null:paid,remainingCents:t.incomplete?null:remaining};
    }
    const order=['谈判付款-谈判付款表','正常付款-谈判付款表','正常付款-正常对账表','正常付款-预估付款','暂停付款'];
    const byMonth=(a,b)=>(a.monthKey || '9999-99').localeCompare(b.monthKey || '9999-99');
    const classified=[...groups.values()].map(t=>finish(t)).sort((a,b)=>byMonth(a,b)||(order.includes(a.category)?order.indexOf(a.category):99)-(order.includes(b.category)?order.indexOf(b.category):99)||a.category.localeCompare(b.category,'zh-CN'));
    const monthly=[...months.values()].map(t=>finish(t,false)).sort(byMonth);
    return {classified,monthly,...finishTotals(all,(t={total:0n,paid:0n})=>{
      const totals=finish(t,false);delete totals.monthKey;return totals;
    })};
  }
  const known=value=>!!norm(value)&&!['待核对','待确认','未知','未匹配','无法区分','未提交OA','不支付','多家供应商','多个供应商','/','-','无'].includes(norm(value));
  const identifier=value=>known(value)?norm(value).toUpperCase():'';
  // Compare payments only. Neither the ledger's settled status nor its payment evidence follows this key.
  function uniquePayments(system,manual) {
    const groups=new Map(),pairs=new Map();
    for(const [side,rows] of [['system',system],['manual',manual]])for(const r of rows){
      if(!known(r.supplier)||!Number.isSafeInteger(r.cents))continue;
      const key=JSON.stringify([norm(r.supplier),currency(r),r.cents]);
      if(!groups.has(key))groups.set(key,{system:[],manual:[]});
      groups.get(key)[side].push(r);
    }
    for(const group of groups.values()){
      const used=new Set();
      function assign(eligible){
        const candidates=[],counts=new Map();
        for(const s of group.system){
          if(pairs.has(s.id))continue;
          const options=group.manual.filter(m=>{
            if(used.has(m.id)||!m.monthKey||!eligible(s,m))return false;
            if(s.monthKey)return s.monthKey===m.monthKey;
            // Another installment in a different month makes an undated candidate ambiguous.
            return !group.system.some(other=>other!==s&&other.monthKey&&other.monthKey!==m.monthKey&&eligible(other,m));
          });
          for(const m of options)counts.set(m.id,(counts.get(m.id)||0)+1);
          if(options.length===1)candidates.push([s,options[0]]);
        }
        for(const [s,m] of candidates)if(counts.get(m.id)===1){
          pairs.set(s.id,m);used.add(m.id);
        }
      }
      // Reserve exact OA pairs before an unnumbered row can consume either side.
      assign((s,m)=>identifier(s.oa)&&identifier(s.oa)===identifier(m.oa));
      // Keep unresolved exact candidates in the count: a blank OA cannot steal an ambiguous match.
      assign((s,m)=>!identifier(s.oa)||!identifier(m.oa)||identifier(s.oa)===identifier(m.oa));
    }
    return pairs;
  }
  function pairBudgetRecords(system, manual, confirmed=new Map()) {
    const paired=new Map(),usedManual=new Set();
    function pair(r,m){paired.set(r.id,m);usedManual.add(m.id);}
    function pairUnique(predicate){
      const candidates=new Map(system.filter(r=>!paired.has(r.id)).map(r=>[r,manual.filter(m=>!usedManual.has(m.id)&&predicate(r,m))]));
      for(const [r,list] of candidates){
        if(list.length===1&&[...candidates.values()].filter(rows=>rows.includes(list[0])).length===1)pair(r,list[0]);
      }
    }
    pairUnique((a,b)=>confirmed.get(a.id)?.id===b.id);
    pairUnique((a,b)=>a.manualForecastId===b.id);
    pairUnique((a,b)=>a.id===b.id);
    const remaining=system.filter(r=>!paired.has(r.id));
    const exact=uniquePayments(remaining,manual.filter(m=>!usedManual.has(m.id)));
    for(const r of remaining)if(exact.has(r.id))pair(r,exact.get(r.id));
    // Repeated installments with the same OA (or both blank) may have distinct summaries.
    const compatible=(a,b)=>known(a.supplier)&&known(a.subject)&&comparisonKey(a)===comparisonKey(b)&&identifier(a.oa)===identifier(b.oa);
    pairUnique((a,b)=>a.cents!=null&&a.cents===b.cents&&compatible(a,b)&&known(a.summary)&&norm(a.summary)===norm(b.summary));
    // Keep the previous amount-difference diagnostic; it cannot establish an exact match.
    pairUnique((a,b)=>a.cents!==b.cents&&compatible(a,b)&&(!norm(a.summary)||!norm(b.summary)||norm(a.summary)===norm(b.summary))&&(oaKey(a.oa)&&oaKey(a.oa)===oaKey(b.oa)||known(a.summary)&&norm(a.summary)===norm(b.summary)));
    return paired;
  }
  function compareBudget(records, manualRecords, monthKey, issues=[], decisions={}, reviewRecords=records) {
    const manualById=new Map(manualRecords.map(r=>[r.id,r])),confirmedCandidates=[];
    for(const group of duplicateReviewGroups({records,issues})){
      const record=confirmedDuplicateRecord(group,decisions);
      if(!record)continue;
      const manual=group.records.filter(r=>r.source.role==='manualBudget').map(r=>manualById.get(r.id)).filter(Boolean);
      if(manual.length!==1||manual[0].monthKey!==monthKey||record.monthKey&&record.monthKey!==monthKey||record.cents!==manual[0].cents||currency(record)!==currency(manual[0]))continue;
      confirmedCandidates.push({record,manual:manual[0]});
    }
    const confirmed=new Map(confirmedCandidates.filter(pair=>confirmedCandidates.filter(other=>other.record.id===pair.record.id).length===1&&confirmedCandidates.filter(other=>other.manual.id===pair.manual.id).length===1).map(pair=>[pair.record.id,pair.manual]));
    const system=[],manual=[],warnings=[];
    for(const [side,rows] of [['system',records.filter(r=>r.excluded!=='是')],['manual',manualRecords]])for(const r of rows){
      if(r.monthKey!==monthKey&&!(side==='system'&&!r.monthKey&&confirmed.has(r.id))){
        if(side==='manual')warnings.push(sourceLabel(r.source)+'：'+(r.monthKey?'付款月份为'+monthLabel(r):'付款月份未确定')+'，未计入'+monthLabel({monthKey})+'对比');
        continue;
      }
      (side==='system'?system:manual).push(r);
      if(r.cents!=null&&!Number.isSafeInteger(r.cents))throw Error(sourceLabel(r.source)+'：金额超过可安全统计范围');
    }
    const paired=pairBudgetRecords(system,manual,confirmed),usedManual=new Set([...paired.values()].map(r=>r.id));
    // Retain only the review link after an explicitly excluded system row disappears from comparison.
    const originalPairs=pairBudgetRecords(reviewRecords.filter(r=>r.monthKey===monthKey||!r.monthKey&&confirmed.has(r.id)),manual,confirmed);
    const excludedPairs=new Map([...originalPairs].filter(([id,r])=>id!==r.id&&decisions[id]?.excluded==='是').map(([id,r])=>[r.id,id]));
    const pairs=system.map(r=>[r,paired.get(r.id)]).concat(manual.filter(r=>!usedManual.has(r.id)).map(r=>[null,r]));
    const rows=pairs.map(([s,m])=>{
      const r=s||m,systemRecordId=s?.id||'',manualRecordId=m?.id||'';
      const systemCents=s?s.cents??null:0,manualCents=m?m.cents??null:0;
      const differenceCents=systemCents==null||manualCents==null?null:safeCents(BigInt(systemCents)-BigInt(manualCents));
      const status=differenceCents==null?'金额待核对':!s?'仅手工有':!m?'仅系统有':differenceCents?'金额差异':'一致';
      const excludedRecord=!s&&reviewRecords.find(r=>r.id===excludedPairs.get(manualRecordId));
      const shiftedRecord=!s&&records.find(r=>r.id===manualRecordId&&r.excluded!=='是'&&r.monthKey!==monthKey);
      let comparisonNote=s&&m&&confirmed.get(s.id)?.id===m.id?(s.monthKey?'按已确认合并关系逐笔对比；':'按已确认合并的手工预算月份（'+monthLabel({monthKey})+'）对比；原记录付款月份、付款日期仍待核对；')+'手工基准来源：'+sourceLabel(m.source):shiftedRecord?'预计付款日期为'+shiftedRecord.paymentTime+'，系统预算已移至'+monthLabel(shiftedRecord)+'；本期系统金额为0，手工原金额仍保留在'+monthLabel({monthKey})+'。':excludedRecord?'已按对应付款行的剔除选择完成确认：'+sourceLabel(excludedRecord.source)+'；手工基准保留，系统预算不含该付款行。':'';
      if(s&&m&&status==='一致'&&m.category&&norm(s.category)!==norm(m.category)){
        comparisonNote=[comparisonNote,'系统分类为“'+s.category+'”，手工分类为“'+m.category+'”，按系统分类核对。'].filter(Boolean).join('\n');
      }
      const reviewRecordIds=[...new Set([systemRecordId,manualRecordId,!s&&excludedPairs.get(manualRecordId)].filter(Boolean))];
      const reviewed=status==='一致'||reviewRecordIds.some(id=>['是','否'].includes(decisions[id]?.excluded));
      return {id:JSON.stringify([systemRecordId,manualRecordId]),systemRecordId,manualRecordId,reviewRecordIds,reviewed,monthKey,currency:currency(r),supplier:r.supplier,subject:entity(r.subject),category:r.category,summary:r.summary,owner:r.owner,oa:r.oa,notes:r.notes||'',paymentTime:r.paymentTime||'',originalPaymentTime:r.originalPaymentTime??r.paymentTime??'',originalMonthKey:r.originalMonthKey??r.monthKey??'',requiresEstimatedPaymentDate:r.requiresEstimatedPaymentDate??!isAccuratePaymentDate(r.paymentTime),estimatedPaymentDate:r.estimatedPaymentDate||'',comparisonNote,cents:r.cents??null,amount:r.amount??null,systemCents,manualCents,differenceCents,status,systemSources:s?[{...s.source}]:[],manualSources:m?[{...m.source}]:[]};
    });
    rows.sort((a,b)=>(a.status==='一致')-(b.status==='一致')||a.supplier.localeCompare(b.supplier,'zh-CN')||a.subject.localeCompare(b.subject,'zh-CN')||a.category.localeCompare(b.category,'zh-CN'));
    return {monthKey,rows,pendingCount:rows.filter(r=>!r.reviewed).length,...comparisonTotals(rows),warnings};
  }
  function comparisonTotals(rows) {
    const units=new Map();
    for(const row of rows){
      if(!units.has(currency(row)))units.set(currency(row),{system:0n,manual:0n});
      const totals=units.get(currency(row));
      for(const side of ['system','manual']){
        const cents=row[side+'Cents'];
        if(cents==null)totals[side+'Incomplete']=true;
        else totals[side]+=BigInt(cents);
      }
    }
    const finish = ({system,manual,systemIncomplete,manualIncomplete}={system:0n,manual:0n}) => ({
      systemCents:systemIncomplete?null:safeCents(system),manualCents:manualIncomplete?null:safeCents(manual),
      differenceCents:systemIncomplete||manualIncomplete?null:safeCents(system-manual)
    });
    return finishTotals(units,finish);
  }
  function build(inputs, options={}) {
    const decisions=options.decisions || {}, matches=options.matches || {};
    if(options.mode&&options.mode!=='new'||inputs.existing||inputs.evidence)throw Error('已取消已有明细和独立付款依据，请使用四个来源槽位重新整理');
    for(const role of ['negotiated','ledger','budget'])if(!inputs[role]?.book)throw Error('请先上传'+({negotiated:'付款节奏',ledger:'资金台账',budget:'预估预算'}[role]));
    const budgetStartMonth=resolveBudgetStartMonth(inputs,options),parsed={},warnings=[],issues=[],errors=[],importErrors=[];
    for(const role of ROLES)if(inputs[role]?.book){
      parsed[role]=Import.parse(inputs[role],role,{...options,budgetStartMonth});
      warnings.push(...(parsed[role].warnings || []).map(message));
      importErrors.push(...(parsed[role].errors || []));
    }
    if(parsed.manualBudget){
      // A matching manual forecast is a comparison baseline, not a second system payment.
      const system=[...parsed.negotiated.records,...parsed.ledger.records,...parsed.budget.records].filter(r=>r.excluded!=='是');
      const pairs=uniquePayments(system,parsed.manualBudget.records);
      for(const r of system){
        const m=pairs.get(r.id);
        if(!m?.isForecast||m.excluded==='是'||matches[m.id]||decisions[m.id]?.excluded||text(decisions[m.id]?.reason)||text(decisions[m.id]?.estimatedPaymentDate))continue;
        if(r.source.role==='ledger'&&decisions[r.id]?.excluded==='是')continue;
        r.manualForecastId=m.id;
        m.isForecast=false;
        // Only the existing month-only forecast rule can supply a full day.
        if(r.source.role==='budget'&&r.monthKey&&comparisonKey(r)===comparisonKey(m)&&known(r.subject)&&known(r.summary)&&norm(r.summary)===norm(m.summary)&&identifier(r.oa)===identifier(m.oa)&&!isAccuratePaymentDate(r.paymentTime)&&isAccuratePaymentDate(m.paymentTime)&&!text(decisions[r.id]?.estimatedPaymentDate)){
          r.paymentTime=m.paymentTime;
          append(r,'付款日期取自同笔手工预估：'+m.paymentTime);
        }
      }
    }
    let records=[...['negotiated','ledger','budget'].flatMap(role=>parsed[role].records),...(parsed.manualBudget?.records || []).filter(r=>r.isForecast||['是','否'].includes(decisions[r.id]?.excluded))].map((r,index)=>({...r,source:{...r.source},originalPaymentTime:r.paymentTime || '',originalMonth:r.month,originalMonthKey:r.monthKey || '',requiresEstimatedPaymentDate:!isAccuratePaymentDate(r.paymentTime),estimatedPaymentDate:typeof decisions[r.id]?.estimatedPaymentDate==='string'?decisions[r.id].estimatedPaymentDate.trim():'',notes:r.notes || '',status:r.source.role==='manualBudget'&&!r.isForecast?'待核对':r.status || '待核对',excluded:r.excluded==='是'?'是':'否',index,related:false}));
    for(const r of records)append(r,'来源：'+sourceLabel(r.source));
    const deleted=[];
    {
      const groups=new Map();
      for(const r of records){
        if(r.source.role==='manualBudget'&&!r.isForecast)continue; // Preserve an explicit manual inclusion/exclusion for review.
        const oa=oaKey(r.oa);if(!oa||r.cents==null||!usable(r.supplier)||!usable(r.subject)||!r.monthKey)continue;
        const key=JSON.stringify([oa,norm(r.supplier),entity(r.subject),r.monthKey,r.cents,currency(r)]);if(!groups.has(key))groups.set(key,[]);groups.get(key).push(r);
      }
      const remove=new Set();
      for(const group of groups.values()){
        const buckets=ROLES.map(role=>group.filter(r=>r.source.role===role));
        if(buckets.filter(rows=>rows.length).length<2)continue;
        const kept=[];
        for(const bucket of buckets){
          const used=new Set(),previous=kept.slice();
          for(const r of bucket){
            const available=previous.filter(k=>!used.has(k.id)&&(!norm(r.summary)||!norm(k.summary)||norm(r.summary)===norm(k.summary)));
            const match=available.find(k=>norm(k.summary)===norm(r.summary))||available[0];
            if(!match)kept.push(r);
            else {used.add(match.id);remove.add(r.id);deleted.push({record:r,kept:[match],reason:'跨来源OA、供应商、主体、付款年月和金额一致且摘要无冲突，逐笔保留分期次数；优先付款节奏、资金台账、预估预算、手工预估。'});}
          }
        }
      }
      records=records.filter(r=>!remove.has(r.id));
      const parents=new Map(records.map(r=>[r.id,r.id]));
      function find(id){let p=parents.get(id);if(p!==id){p=find(p);parents.set(id,p);}return p;}
      for(let i=0;i<records.length;i++)for(let j=i+1;j<records.length;j++){
        const a=records[i],b=records[j];if(a.source.role===b.source.role)continue;
        if(a.monthKey&&b.monthKey&&a.monthKey!==b.monthKey)continue;
        if(!sameParty(a,b))continue;
        const sameOA=oaKey(a.oa)&&oaKey(a.oa)===oaKey(b.oa);
        const sameSupplier=norm(a.supplier)&&norm(a.supplier)===norm(b.supplier)&&usable(a.subject)&&entity(a.subject)===entity(b.subject);
        const sameAmount=a.cents!=null&&a.cents===b.cents;
        const sameBusiness=a.monthKey&&a.monthKey===b.monthKey&&norm(a.summary)&&norm(a.summary)===norm(b.summary);
        if(sameOA || (sameSupplier&&(sameAmount||sameBusiness)))parents.set(find(b.id),find(a.id));
      }
      const related=new Map();for(const r of records){const k=find(r.id);if(!related.has(k))related.set(k,[]);related.get(k).push(r);}
      records=[...related.values()].flatMap(group=>{
        if(group.length>1){
          const label=group.map(r=>sourceLabel(r.source)).join('；');
          const resolved=group.every(r=>['是','否'].includes(decisions[r.id]?.excluded));
          issues.push({id:'duplicate:'+group[0].id,type:'duplicate',message:'疑似重复，供核对业务、金额和分期参考；仅下月对比不一致的行需要确认保留或剔除。'+label,recordIds:group.map(r=>r.id),blocking:false,resolved});
          for(const r of group){r.related=true;append(r,'存在'+group.length+'条相近来源，请按实际款项选择保留或删除；删除不计入预算。');}
        }
        return group;
      });
    }
    const reviewRecords=records.filter(r=>r.excluded!=='是').map(r=>({...r}));
    for(const r of records){
      if(decisions[r.id] && ['是','否'].includes(decisions[r.id].excluded)){
        r.excluded=decisions[r.id].excluded;
        if(r.excluded==='是')append(r,'人工确认剔除：'+(text(decisions[r.id].reason)||'已核对为重复款项'));
        else if(text(decisions[r.id].reason))append(r,'人工确认保留：'+text(decisions[r.id].reason));
      }else if(text(decisions[r.id]?.reason))append(r,'人工核对说明：'+text(decisions[r.id].reason));
      if(r.excluded!=='是'&&r.requiresEstimatedPaymentDate&&isAccuratePaymentDate(r.estimatedPaymentDate)){
        r.paymentTime=r.estimatedPaymentDate;r.monthKey=r.paymentTime.slice(0,7);
        const serial=(Date.parse(r.paymentTime+'T00:00:00Z')-Date.UTC(r.monthDate1904?1904:1899,r.monthDate1904?0:11,r.monthDate1904?1:30))/86400000;
        r.month=!r.monthDate1904&&serial<61?serial-1:serial;
        append(r,'人工填写预计付款日期：'+r.paymentTime+'；预估付款月份同步为'+monthLabel(r)+'；原付款时间：'+(r.originalPaymentTime||'空白')+'；原付款月份：'+monthLabel({monthKey:r.originalMonthKey}));
      }
      if(r.excluded!=='是'&&!isAccuratePaymentDate(r.paymentTime))issues.push({id:'payment-date:'+r.id,type:'paymentDate',message:sourceLabel(r.source)+'：缺少准确付款日期，请在下载完整整理结果前补填预计付款日期。',recordIds:[r.id],blocking:true,resolved:false});
      if(r.cents==null){
        const resolved=r.excluded==='是'&&!!text(decisions[r.id]?.reason);
        issues.push({id:'amount:'+r.id,type:'amount',message:sourceLabel(r.source)+'：金额为空或无法识别，不能按零统计。请补正来源，或明确剔除并填写原因。',recordIds:[r.id],blocking:true,resolved});
      }
    }
    for(const error of importErrors){
      const related=records.filter(r=>r.source.role===error.source?.role&&r.source.file===error.source?.file&&r.source.sheet===error.source?.sheet&&r.source.row===error.source?.row);
      const amountError=['AMOUNT_FORMULA_ERROR','INVALID_AMOUNT','MISSING_AMOUNT'].includes(error.code);
      if(amountError&&related.length){
        for(const r of related){
          let item=issues.find(i=>i.id==='amount:'+r.id);
          if(!item){item={id:'amount:'+r.id,type:'amount',message:sourceLabel(r.source)+'：来源金额不可用，请补正或明确剔除并填写原因。',recordIds:[r.id],blocking:true,resolved:r.excluded==='是'&&!!text(decisions[r.id]?.reason)};issues.push(item);}
          const detail=(error.cell?'来源单元格 '+error.cell+'：':'')+message(error);
          if(!item.message.includes(detail))item.message+='\n'+detail;
        }
        continue;
      }
      const detail=(error.source?sourceLabel(error.source)+(error.cell?' / '+error.cell:'')+'：':'')+message(error);
      if(amountError&&error.source?.role==='manualBudget'&&parsed.manualBudget.records.some(r=>r.id===error.recordId)){
        issues.push({id:'amount:'+error.recordId,type:'amount',message:detail,recordIds:[error.recordId],blocking:true,resolved:false});
        warnings.push(detail);
      }else errors.push(detail);
    }
    const evidenceSources=[parsed.negotiated,parsed.ledger];
    let evidence=[...new Map(evidenceSources.flatMap(p=>p.evidence || []).filter(e=>e.id&&Number.isSafeInteger(e.cents)).map(e=>[e.id,e])).values()];
    const conflictingProofs=new Set();
    // A ledger's aggregate state does not create another installment payment beside its schedule cell.
    evidence=evidence.filter(e=>{
      if(e.kind==='schedule')return true;
      const schedule=evidence.filter(s=>s.kind==='schedule'&&matchingIdentity(e,s)&&e.cents===s.cents&&(!e.monthKey||e.monthKey===s.monthKey)&&(!norm(e.summary)||!norm(s.summary)||norm(e.summary)===norm(s.summary)));
      if(!schedule.length)return true;
      if(e.monthKey&&['已支付','未支付'].includes(e.status)&&!schedule.some(s=>s.status===e.status))schedule.forEach(s=>conflictingProofs.add(s.id));
      return false;
    });
    const active=records.filter(r=>r.excluded!=='是'), candidates=new Map();
    for(const r of active){
      if(/原流程.*本期未提交|历史流程/.test(r.notes)){candidates.set(r.id,[]);continue;}
      let possible=evidence.filter(e=>matchingIdentity(r,e)&&(r.cents===e.cents||(r.evidenceIds || []).includes(e.id)||(r.status==='已支付'&&moneyInNotes(r,e.cents))));
      const otherMonths=possible.filter(e=>r.monthKey&&e.monthKey&&r.monthKey!==e.monthKey);
      possible=possible.filter(e=>!r.monthKey||!e.monthKey||r.monthKey===e.monthKey);
      if(!possible.length&&otherMonths.length){
        append(r,'付款依据月份不同：'+otherMonths.map(e=>monthLabel(e)+'（'+sourceLabel(e.source)+'）').join('；')+'；未用于本笔付款状态。');
        issues.push({id:'month:'+r.id,type:'evidence',message:'同OA或业务的同额依据属于其他月份，未认定本笔已付。',recordIds:[r.id]});
      }
      const own=possible.filter(e=>(r.evidenceIds || []).includes(e.id));
      if(own.length)possible=own;
      const sameMonth=possible.filter(e=>r.monthKey&&e.monthKey===r.monthKey);
      if(sameMonth.length)possible=sameMonth;
      const sameSummary=possible.filter(e=>norm(r.summary)&&norm(e.summary)===norm(r.summary));
      if(sameSummary.length)possible=sameSummary;
      candidates.set(r.id,possible.filter(e=>e.status==='已支付'||e.status==='未支付').sort((a,b)=>evidenceOrder(a).localeCompare(evidenceOrder(b))));
    }
    const used=new Map(),assigned=new Map(),conflicted=new Set();
    function assign(r,e){
      if(used.has(e.id)&&used.get(e.id)!==r.id){conflicted.add(r.id);conflicted.add(used.get(e.id));return false;}
      used.set(e.id,r.id);assigned.set(r.id,e);return true;
    }
    for(const r of active)if(matches[r.id]){
      const e=(candidates.get(r.id)||[]).find(e=>e.id===matches[r.id]);
      if(e)assign(r,e);else{conflicted.add(r.id);warnings.push(sourceLabel(r.source)+'：先前选择的付款依据已失效，请重新核对');}
    }
    const sets=new Map();
    for(const r of active.filter(r=>!assigned.has(r.id)&&!conflicted.has(r.id))){
      const list=candidates.get(r.id)||[];if(!list.length)continue;
      const key=list.map(e=>e.id).sort().join('|');if(!sets.has(key))sets.set(key,[]);sets.get(key).push(r);
    }
    for(const group of [...sets.values()].sort((a,b)=>candidates.get(a[0].id).length-candidates.get(b[0].id).length)){
      const list=candidates.get(group[0].id).filter(e=>!used.has(e.id));
      if(group.length===1&&list.length===1){assign(group[0],list[0]);continue;}
      if(group.length===list.length&&list.length>1){
        if(new Set(list.map(e=>e.status)).size===1){group.forEach((r,i)=>assign(r,list[i]));continue;}
        // Existing explicit states may locate otherwise identical installments; edited row order cannot.
        if(['已支付','未支付'].every(status=>group.filter(r=>r.status===status).length===list.filter(e=>e.status===status).length)){
          for(const r of group)assign(r,list.find(e=>!used.has(e.id)&&e.status===r.status));
          continue;
        }
      }
      const paid=group.filter(r=>r.status==='已支付');
      if(list.length===1&&paid.length===1&&list[0].status==='已支付')assign(paid[0],list[0]);
      for(const r of group)if(!assigned.has(r.id))conflicted.add(r.id);
    }
    for(const r of active){
      const e=assigned.get(r.id);
      if(e&&conflictingProofs.has(e.id)){
        r.status='待核对';append(r,'付款状态待核对：台账明确状态与同月分期付款依据冲突。');
        issues.push({id:'proof-conflict:'+r.id,type:'evidence',message:'同月台账状态与分期付款依据冲突，请核对。',recordIds:[r.id]});
      }else if(conflicted.has(r.id)){
        r.status='待核对';append(r,'付款状态待核对：同一付款依据对应多笔记录，或分期对应关系存在冲突，未重复分配已付款。');
        issues.push({id:'evidence:'+r.id,type:'evidence',message:'付款依据需要确认：'+sourceLabel(r.source),recordIds:[r.id],candidates:(candidates.get(r.id)||[]).map(e=>({id:e.id,label:`${sourceLabel(e.source)}｜${monthLabel(e)}｜${e.summary || ''}｜${formatMoney(e.cents,e.currency)}｜${e.status}`}))});
      }else if(e){
        if(r.status==='已支付'&&e.status==='未支付'){
          r.status='待核对';append(r,'付款状态待核对：原记录为已支付，对应来源金额仍标未支付（'+sourceLabel(e.source)+'）。');
          issues.push({id:'status:'+r.id,type:'evidence',message:'原付款状态与本笔来源证据冲突，需核对。',recordIds:[r.id]});
        }else r.status=e.status;
      }
      // Combined rows cannot reuse one paid component already represented elsewhere.
      const parts=[...String(r.notes || '').matchAll(/((?:\d[\d,]*(?:\.\d{1,2})?)[ \t]*[+＋][ \t]*(?:\d[\d,]*(?:\.\d{1,2})?))/g)].flatMap(m=>m[1].split(/[+＋]/).map(v=>Math.round(Number(v.replace(/[,\s]/g,''))*100)));
      if(parts.length>=2&&parts.reduce((a,b)=>a+b,0)===r.cents){
        const components=parts.map(c=>evidence.filter(e=>e.cents===c&&sameParty(r,e)&&norm(r.supplier)===norm(e.supplier)));
        const paid=components.flat().filter(e=>e.status==='已支付');
        if(paid.length&&components.some(es=>es.some(e=>e.status==='未支付'))){
          r.status='待核对';append(r,'付款状态待核对：合并金额包含已付和未付部分，已付部分可能与其他明细共用付款依据；请核对是否重复计入及所属月份。');
          issues.push({id:'components:'+r.id,type:'evidence',message:'合并金额包含不同付款状态，不能认定整笔已支付。',recordIds:[r.id]});
        }
      }
    }
    // Manual notes must not participate in payment-evidence lookup.
    if(parsed.manualBudget){
      const forecasts=new Map(parsed.manualBudget.records.map(m=>[m.id,m]));
      for(const r of records)if(r.manualForecastId){
        const m=forecasts.get(r.manualForecastId);
        append(r,'同笔手工预估仅作对比：'+sourceLabel(m.source));
        if(m.notes)append(r,'手工备注：'+m.notes);
      }
    }
    // Resolve the budget month after payment evidence. Never fabricate a payment date.
    if(parsed.manualBudget&&active.some(r=>!r.monthKey)){
      const pairs=uniquePayments(active,parsed.manualBudget.records);
      for(const r of active){
        const m=pairs.get(r.id);
        if(r.monthKey||!m||r.source.role==='manualBudget'||m.excluded==='是'||decisions[m.id]?.excluded==='是')continue;
        r.monthKey=m.monthKey;
        r.month=monthLabel(r);
        append(r,'系统付款月份未确定，按手工预算归入'+r.month+'（'+sourceLabel(m.source)+'）。');
      }
    }
    for(const r of records)if(!r.monthKey)warnings.push(sourceLabel(r.source)+'：付款年月未确定，计入“月份待核对”');
    let summary,comparison=null;
    try{summary=summarize(records);}catch(e){errors.push(e.message);summary={classified:[],monthly:[],totals:{totalCents:null,paidCents:null,remainingCents:null}};}
    if(parsed.manualBudget){
      try{
        comparison=compareBudget(records,parsed.manualBudget.records,budgetStartMonth,issues,decisions,reviewRecords);warnings.push(...comparison.warnings);
        for(const row of comparison.rows.filter(r=>r.status!=='一致'))issues.push({id:'comparison:'+row.id,type:'comparison',comparisonId:row.id,message:row.supplier+'：'+row.status+'，请确认保留或剔除；已确认的本行无需重复核对。',recordIds:row.reviewRecordIds,blocking:true,resolved:row.reviewed});
        if(comparison.rows.some(r=>r.systemCents==null||r.manualCents==null)){
          const message='下月对比含金额不可用的记录，请补正来源。手工对比基准不能按空金额或部分小计通过核对。';
          issues.push({id:'comparison-amount',type:'amount',message,recordIds:[],blocking:true,resolved:false});
          warnings.push(message);
        }
      }catch(e){errors.push(e.message);}
    }
    issues.push(...errors.map((message,i)=>({id:'error:'+i,type:'error',message,recordIds:[],blocking:true,resolved:false})));
    return {records,manualRecords:parsed.manualBudget?.records || [],deleted,issues,warnings:[...new Set([...warnings,...errors])],summary,budgetStartMonth,comparison,pendingComparisonCount:comparison?.pendingCount || 0,sources:Object.fromEntries(Object.entries(parsed).map(([role,p])=>[role,{filename:inputs[role].filename,sheets:p.sheets}])),canExport:errors.length===0&&!issues.some(i=>i.blocking&&!i.resolved)};
  }
  return {HEADERS,build,summarize,toRow,monthLabel,formatMoney,currencyTotals,usdQuote,hasUsd,rmbRow,rmbReport,oaKey,isAccuratePaymentDate,resolveBudgetStartMonth,comparisonKey,duplicateReviewGroups,applyDuplicateReviewDecision,confirmedDuplicateRecord};
});
