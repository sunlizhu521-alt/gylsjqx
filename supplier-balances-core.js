(function(root,factory){
  if(typeof module==='object'&&module.exports)module.exports=factory();else root.SupplierBalancesCore=factory();
})(typeof globalThis!=='undefined'?globalThis:this,function(){
  'use strict';
  const norm=v=>typeof v==='object'&&v!==null?'':String(v??'').normalize('NFKC').replace(/\s+/g,'').trim();
  const text=v=>typeof v==='object'&&v!==null?'':String(v??'').trim();
  const INTERNAL=['河北瑞朗德医疗器械科技集团有限公司','迈德斯特（宁波）医疗科技有限公司'].map(norm);
  const EXCLUDED=['杭州南得智能科技有限公司','杭州国源养老科技有限公司','德州市德城区友邦家具厂'].map(norm);
  const BANDS=['A档','B档','C档','本期为0','待分档'];
  const HEADERS={details:['供应商','采购应付金额（万元）','金额档','采购入库数量','采购组织','核对备注'],summary:['统计开始日期','统计截止日期','项目','供应商家数','采购应付金额（万元）','金额占比','采购入库数量','说明'],reviews:['供应商','核对事项','原因／确认内容','来源位置','单据追溯','需要处理']};
  function decimal(value){
    if(value==null||value===''||typeof value==='object'||typeof value==='boolean')return null;
    let s=String(value).normalize('NFKC').trim();
    if(/^[+-]?\d{1,3}(,\d{3})+(\.\d+)?$/.test(s))s=s.replace(/,/g,'');
    const m=/^([+-]?)(\d+)(?:\.(\d+))?(?:e([+-]?\d+))?$/i.exec(s);if(!m)return null;
    const exponent=Number(m[4]||0);if(Math.abs(exponent)>20||(m[2]+(m[3]||'')).length>30)return null;
    let n=BigInt(m[2]+(m[3]||''))*(m[1]==='-'?-1n:1n),scale=(m[3]||'').length-exponent;
    if(scale<0){n*=10n**BigInt(-scale);scale=0;}while(scale&&n%10n===0n){n/=10n;scale--;}
    return {n,scale};
  }
  const zero=()=>({n:0n,scale:0});
  function add(a,b){const scale=Math.max(a.scale,b.scale);return {n:a.n*10n**BigInt(scale-a.scale)+b.n*10n**BigInt(scale-b.scale),scale};}
  const compare=(a,b)=>{const n=add(a,{n:-b.n,scale:b.scale}).n;return n<0n?-1:n>0n?1:0;};
  function numeric(a,shift=0){return a==null?null:Number(a.n)/10**(a.scale+shift);}
  function date(value){
    if(value==null||value===''||typeof value==='object')return '';
    let s=String(value).normalize('NFKC').trim(),m;
    if(/^\d+(?:\.\d+)?$/.test(s)&&Number(s)>0&&Number(s)<2958466){const d=new Date(Date.UTC(1899,11,30)+Math.floor(Number(s))*86400000);return d.toISOString().slice(0,10);}
    m=/^(\d{4})[-/.年](\d{1,2})[-/.月](\d{1,2})(?:日)?(?:[ T].*)?$/.exec(s);if(!m)return '';
    const y=+m[1],mo=+m[2],d=+m[3],v=new Date(Date.UTC(y,mo-1,d));
    return y>=1900&&v.getUTCFullYear()===y&&v.getUTCMonth()+1===mo&&v.getUTCDate()===d?`${y}-${String(mo).padStart(2,'0')}-${String(d).padStart(2,'0')}`:'';
  }
  function period(value){const m=String(value).match(/时间范围\s*[:：]*\s*(\d{4}[-/.年]\d{1,2}[-/.月]\d{1,2}日?)\s*(?:至|到|~|～|—)\s*(\d{4}[-/.年]\d{1,2}[-/.月]\d{1,2}日?)/);return m&&date(m[1])&&date(m[2])?{start:date(m[1]),end:date(m[2])}:null;}
  const where=(source,row)=>`${source.filename} / ${source.sheet} 第 ${row.row} 行`;
  function calculate({finance,purchases,start,end}){
    start=date(start);end=date(end);if(!finance||!purchases)throw Error('请上传往来款表和全部采购表。');
    if(!start||!end||start>end)throw Error('请填写有效的统计开始和截止日期，开始日期不能晚于截止日期。');
    const reviews=[],suppliers=new Map();
    const review=(supplier,kind,reason,source,docs='',action='')=>reviews.push([supplier,kind,reason,source,docs,action]);
    const get=(name)=>{const key=norm(name);if(!suppliers.has(key))suppliers.set(key,{name:text(name),key,qty:zero(),qtyBad:false,orgs:new Set(),notes:[],amount:null,matched:false});return suppliers.get(key);};
    for(const kind of ['orders','receipts']){
      const source=purchases[kind];
      for(const row of source.rows){
        if(EXCLUDED.includes(norm(row.name)))continue;
        const day=date(row.date),location=where(source,row);
        if(!day){review(text(row.name),'采购日期异常','无法确定此行是否在统计期间，未纳入。',location,text(row.doc),'补充有效的'+(kind==='orders'?'采购日期':'入库日期')+'后重新上传。');continue;}
        if(day<start||day>end)continue;
        if(!norm(row.name)){review('','供应商缺失','期间内有效采购行缺少供应商，未纳入。',location,text(row.doc),'补充供应商名称后重新上传。');continue;}
        const s=get(row.name);if(norm(row.org))s.orgs.add(text(row.org));
        if(kind==='receipts'){
          const qty=decimal(row.qty);if(qty)s.qty=add(s.qty,qty);else{s.qtyBad=true;review(s.name,'入库数量待复核','入库数量为空、异常或公式无有效结果；该供应商数量留空。',location,text(row.doc),'核实原单据数量后重新上传。');}
        }
      }
    }
    const identities=new Map(),codes=new Map();
    for(const r of finance.identities){const key=norm(r.name),code=norm(r.code);if(!key)continue;if(!identities.has(key))identities.set(key,[]);identities.get(key).push(r);if(code){if(!codes.has(code))codes.set(code,new Set());codes.get(code).add(key);}}
    const occurrences=new Map();for(const row of finance.rows){const key=norm(row.name);if(!occurrences.has(key))occurrences.set(key,[]);occurrences.get(key).push(row);}
    const coverage=finance.period&&finance.period.start<=start&&finance.period.end>=end;
    const internalSource=finance.internal;
    for(const s of suppliers.values()){
      const identity=identities.get(s.key)||[],codeSet=new Set(identity.map(r=>norm(r.code)).filter(Boolean));
      const conflicting=codeSet.size!==1||identity.some(r=>!norm(r.code))||[...codeSet].some(c=>codes.get(c).size>1);
      s.matched=identity.length>0&&!conflicting;
      if(INTERNAL.includes(s.key)){
        applyInternal(s,internalSource,start,end,review);
      }else if(s.key===norm('苏州市恒升机械有限公司')&&start==='2026-01-01'&&end==='2026-11-30'){
        s.amount=zero();s.notes.push('本期经确认采购应付金额为0，暂估单不计入。');
        review(s.name,'已确认计零',s.notes[0],`${finance.filename} / ${finance.sheet}`,'','仅适用2026-01-01至2026-11-30；其他期间重新按来源计算。');
      }else if(!s.matched){
        const reason=!identity.length?'往来主表未找到可确认的同名供应商。':'往来单位编码缺失、同名多编码或同编码多名称，主体尚未确认。';
        s.notes.push(reason);review(s.name,'主体待确认',reason,identity.map(r=>where(finance,r)).join('\n')||`${finance.filename} / ${finance.sheet}`,[...codeSet].join('、'),'核实并统一供应商名称和往来单位编码；不要凭相近名称合并。');
      }else if(!coverage){
        const reason=finance.period?`财务导出覆盖 ${finance.period.start} 至 ${finance.period.end}，未覆盖所选期间。`:'往来主表未识别到时间范围，无法确认完整覆盖。';s.notes.push(reason);review(s.name,'期间待确认',reason,`${finance.filename} / ${finance.sheet}`,'','重新导出覆盖整个统计期间且表头含时间范围的往来款表。');
      }else{
        let amount=zero(),bad=false;
        for(const row of occurrences.get(s.key)||[]){
          const day=date(row.date);if(!day){bad=true;review(s.name,'财务日期异常','符合采购应付条件的明细日期无法识别，金额留空。',where(finance,row),text(row.doc),'核实业务日期后重新上传。');continue;}
          if(day<start||day>end)continue;
          const v=decimal(row.amount);if(!v){bad=true;review(s.name,'应付金额待复核','本位币本期发生额为空、异常或公式无有效结果。',where(finance,row),text(row.doc),'核实本位币金额并在Excel/WPS重算保存后重新上传。');}else amount=add(amount,v);
        }
        if(!bad)s.amount=amount;else s.notes.push('有效财务明细存在日期或金额异常，金额待复核。');
      }
      if(s.amount&&s.amount.n<0n){s.notes.push('采购应付净额为负，保留负数，待分档。');review(s.name,'负金额待复核',s.notes.at(-1),`${finance.filename} / ${finance.sheet}`,'','核实红字冲减和所属期间。');}
      if(s.qtyBad)s.notes.push('采购入库数量待复核；未以0代替。');
      s.band=s.amount==null||s.amount.n<0n?'待分档':compare(s.amount,decimal('10000000'))>=0?'A档':compare(s.amount,decimal('1000000'))>=0?'B档':s.amount.n>0n?'C档':'本期为0';
    }
    const list=[...suppliers.values()].sort((a,b)=>BANDS.indexOf(a.band)-BANDS.indexOf(b.band)||(a.amount&&b.amount?-compare(a.amount,b.amount):a.amount?-1:b.amount?1:0));
    const total=list.reduce((v,s)=>s.amount?add(v,s.amount):v,zero()),qty=list.reduce((v,s)=>s.qtyBad?v:add(v,s.qty),zero());
    const note=(list.some(s=>s.amount==null)?'金额仅合计已知数据；':'')+(list.some(s=>s.qtyBad)?'数量仅合计已知数据；':'');
    const summary=BANDS.map(b=>{const group=list.filter(s=>s.band===b),known=group.filter(s=>s.amount!=null),v=known.reduce((n,s)=>add(n,s.amount),zero());return [start,end,b,group.length,group.length&&!known.length?null:numeric(v,4),total.n===0n||group.length&&!known.length?null:numeric(v)/numeric(total),null,group.some(s=>s.amount==null)?'含金额未知记录，金额只计已知部分。':''];});
    summary.push([start,end,'合计',list.length,numeric(total,4),total.n===0n?null:1,numeric(qty),note||'全部明细已知金额及数量合计。'],[start,end,'财务主表已匹配',list.filter(s=>s.matched).length,null,null,null,'按往来主表名称与编码可确认的主体计数。'],[start,end,'有采购入库',list.filter(s=>!s.qtyBad&&s.qty.n>0n).length,null,null,null,'供应商净入库数量大于0。'],[start,end,'金额取数说明',null,null,null,null,'主表：应付款发生额＋标准应付单＋财务应付＋人民币；集团关联公司：补充页最新已审核标准应付单抬头价税合计。数量只展示，不参与分档。']);
    return {start,end,details:list.map(s=>[s.name,numeric(s.amount,4),s.band,s.qtyBad?null:numeric(s.qty),[...s.orgs].join('\n'),s.notes.join('\n')]),summary,reviews,stats:{suppliers:list.length,matched:list.filter(s=>s.matched).length,amount:numeric(total,4),quantity:numeric(qty),positiveQuantity:list.filter(s=>!s.qtyBad&&s.qty.n>0n).length},errors:[]};
  }
  function applyInternal(s,source,start,end,review){
    const rows=source?.rows.filter(r=>norm(r.name)===s.key)||[];
    const fail=reason=>{s.notes.push(reason);review(s.name,'内部交易待补查',reason,source?`${source.filename} / ${source.sheet}`:'往来款表 / 内部交易应付单','','补充该供应商已审核标准应付单的抬头信息、导出日期及来源后重新上传。');};
    if(!rows.length){fail(source?'补充页没有该供应商的可用单据。':'缺少内部交易应付单补充页，未使用主表金额替代。');return;}
    const docs=new Map(),organizations=new Map();let bad=false;
    for(const r of rows){
      const doc=norm(r.doc),day=date(r.exportDate);if(!doc||!day){bad=true;review(s.name,'补充单据来源异常','单据编号或导出日期为空／异常。',where(source,r),text(r.doc),'补充编号、有效导出日期，明确最新快照。');continue;}
      if(norm(r.org)){if(!organizations.has(doc))organizations.set(doc,new Set());organizations.get(doc).add(norm(r.org));}
      const stamp=day;
      const prev=docs.get(doc);if(!prev||stamp>prev.stamp)docs.set(doc,{stamp,rows:[r]});else if(stamp===prev.stamp)prev.rows.push(r);
    }
    let amount=zero();const used=[];
    for(const [doc,{rows:group}] of docs){
      if(organizations.get(doc)?.size>1){bad=true;review(s.name,'补充单据组织冲突','同一供应商和单据编号出现多个结算组织，不能按最新日期直接覆盖。',rows.filter(r=>norm(r.doc)===doc).map(r=>where(source,r)).join('\n'),doc,'核实是否为不同组织的同号单据，修正来源编号或结算组织。');continue;}
      const signatures=new Set(group.map(r=>{const v=decimal(r.amount);return JSON.stringify([norm(r.type),norm(r.status),date(r.date)||text(r.date),norm(r.currency),v?`${v.n}e-${v.scale}`:text(r.amount),norm(r.org)]);}));
      if(signatures.size>1){bad=true;review(s.name,'补充单据快照冲突','同一供应商、单号、导出时间的抬头信息不一致。',group.map(r=>where(source,r)).join('\n'),text(group[0].doc),'核实并保留正确的单据抬头，不能任取一行。');continue;}
      const r=group[0];if(norm(r.type)!=='标准应付单'||norm(r.status)!=='已审核'||norm(r.currency)!=='人民币')continue;
      const d=date(r.date);if(!d){bad=true;review(s.name,'补充业务日期异常','业务日期无法识别。',where(source,r),text(r.doc),'核实业务日期。');continue;}if(d<start||d>end)continue;
      const v=decimal(r.amount);if(!v){bad=true;review(s.name,'补充抬头金额异常','单据抬头价税合计为空、异常或公式无有效结果。',where(source,r),text(r.doc),'核实该单据抬头金额。');continue;}
      used.push(r);amount=add(amount,v);
    }
    if(bad){s.notes.push('补充单据存在来源、快照或金额冲突，金额留空。');return;}
    if(!used.length){fail('统计期间内没有可用的已审核标准应付单人民币抬头金额。');return;}
    s.amount=amount;
    const dates=[...new Set(used.map(r=>date(r.exportDate)))].sort(),days=used.map(r=>date(r.date)).sort();
    const sources=[...new Set(used.map(r=>`${text(r.sourceFile)||source.filename} / ${text(r.sourceColumn)||'来源列未填'}`))];
    const note=`已审核标准应付单抬头『价税合计』；${used.length}张；已核业务日 ${days[0]} 至 ${days.at(-1)}（仅按已核单据分档）；导出 ${dates.join('、')}；${sources.join('；')}`;
    s.notes.push(note);review(s.name,'内部交易已补查',note,`${source.filename} / ${source.sheet}`,used.slice(0,5).map(r=>`${text(r.doc)}｜${where(source,r)}`).join('\n')+(used.length>5?`\n等，共${used.length}张（样例单号）`:''),'复核已核范围；后续补全期间数据后重新整理。');
  }
  return {norm,text,date,period,decimal,add,numeric,compare,calculate,HEADERS,INTERNAL};
});
