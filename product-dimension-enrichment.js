(function(root, factory) {
  if (typeof module === 'object' && module.exports) module.exports = factory(require('./vendor/xlsx.full.min.js'));
  else root.ProductDimensionEnrichment = factory(root.XLSX);
})(typeof globalThis !== 'undefined' ? globalThis : this, function(XLSX) {
  'use strict';
  const REQUIRED_CLASS = ['销售产品线','销售系列','销售产品分类','场景分组','一级品类','二级分类','型号'];
  const CLASS_FIELDS = ['销售产品线','销售系列','销售产品分类','场景分组','一级品类','二级分类','三级分类'];
  const BLANK_FIELDS = [...CLASS_FIELDS,'型号','品牌','国家','销售区域','是否正常备货'];
  const blankCell = cell => !cell?.f && cell?.t !== 'e' && (cell?.v == null || cell.v === '');
  const rowKey = row => `${row.isNew ? 'material' : 'dimension'}:${row.sourceRow}:${row.code}`;
  const OPTIONAL = ['型号','品牌','国家','是否正常备货'];
  const PRICES = ['财务加权平均价','不含税结算价','结算价'];
  const DATES = ['当前日期','上架时间（月）','生命周期'];
  const FIELD_HEADERS = ['销售产品线','销售系列','销售产品分类',...PRICES,'场景分组','一级品类','二级分类','三级分类',...OPTIONAL.slice(0,3),'销售区域',...DATES,'是否正常备货'];
  const REQUIRED_HEADERS = [...REQUIRED_CLASS,...DATES];
  const EDITABLE_HEADERS = [...new Set(['金蝶创建时间',...CLASS_FIELDS,...OPTIONAL,'销售区域',...PRICES])];
  const own = (o,k) => Object.prototype.hasOwnProperty.call(o || {},k);
  const text = v => String(v ?? '').trim();
  const blankCreationCell = (cell,value=cell?.v) => cell?.t!=='e'&&(!cell?.f||cell.v!=null)&&text(value)==='';
  const missing = v => !text(v) || /^(?:待确认|待补|待补全|待补充|待核对|未匹配|无法区分|未知|无|无资料|N\/A|NA|null|undefined|\/)$/i.test(text(v)) || /^[-—–―－﹣−]+$/.test(text(v));
  const numericCategory = v => typeof v==='number' || /^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?$/i.test(text(v));
  const sku = v => missing(v) || text(v) === '0' ? '' : text(v);
  const key = values => JSON.stringify(values);
  const unique = values => [...new Set(values)];
  const accessoryLabels=['其他/配件','其他配件','售后配件'];
  function afterSalesPart(values,headers) {
    const get=h=>text(values[headers.indexOf(h)]),line=get('销售产品线'),series=get('销售系列');
    // A tertiary accessory label or a product bundled with accessories does not reclassify a finished product.
    if((!missing(line)&&!accessoryLabels.includes(line))||(!missing(series)&&!accessoryLabels.includes(series)))return false;
    if(['销售产品线','销售系列','销售产品分类'].some(h=>accessoryLabels.includes(get(h))))return true;
    const group=get('物料分组'),name=get('金蝶名称');
    if(/(?:售后包|配件销售|子零件|涂装部件|产品辅材|标准件)/.test(group))return true;
    return !/(?:非|不是|不含|无需)售后(?:配件|包)/.test(name)&&/售后(?:配件|包)/.test(name);
  }
  const modelMayBeBlank = (values,headers) => afterSalesPart(values,headers)||CLASS_FIELDS.some(field => accessoryLabels.includes(text(values[headers.indexOf(field)])));
  function partCategories(category) {
    return {'销售产品线':'其他/配件','销售系列':'售后配件','销售产品分类':'其他/配件','场景分组':'其他','一级品类':category==='售后配件'?'售后配件':'配件','二级分类':category,'三级分类':category};
  }
  function afterSalesValue(analysis,values,field) {
    if(!CLASS_FIELDS.includes(field)||!afterSalesPart(values,analysis.headers))return null;
    const get=h=>text(values[analysis.headers.indexOf(h)]);
    const families=[[/护理床/,'护理床配件'],[/轮椅/,'轮椅车配件'],[/助行器|助步器/,'助行器配件'],[/升降椅|移位机/,'升降椅/移位机配件'],[/防褥疮|气床垫/,'防褥疮气床垫配件'],[/代步车/,'电动代步车配件']];
    const groupMatches=families.filter(([pattern])=>pattern.test(get('物料分组')));
    const matches=groupMatches.length?groupMatches:families.filter(([pattern])=>pattern.test(get('金蝶名称')));
    const category=matches.length===1?matches[0][1]:'售后配件';
    const defaults=partCategories(category);
    return {value:defaults[field],field:detail('after-sales-rule',`明确售后配件；按物料分组及名称填写${field}为“${defaults[field]}”，无需逐行确认`)};
  }

  const today = () => new Date(Date.now() + 8 * 3600000).toISOString().slice(0,10);
  const dateLabel = d => `${String(d.y).padStart(4,'0')}-${String(d.m).padStart(2,'0')}-${String(d.d).padStart(2,'0')}`;
  function dateValue(value, date1904) {
    let parts;
    if (typeof value === 'number' && Number.isFinite(value)) parts = XLSX.SSF.parse_date_code(value,{date1904});
    else if (typeof value === 'string') {
      const match = text(value).match(/^(\d{4})[-/.年](\d{1,2})[-/.月](\d{1,2})日?(?:[ T](\d{1,2}):(\d{2})(?::(\d{2}))?)?$/);
      if (!match || Number(match[4] || 0)>23 || Number(match[5] || 0)>59 || Number(match[6] || 0)>59) return null;
      parts = {y:Number(match[1]),m:Number(match[2]),d:Number(match[3])};
    }
    if (!parts || parts.y < 1900 || parts.y > 9999) return null;
    const utc = Date.UTC(parts.y,parts.m-1,parts.d), d = new Date(utc);
    if (d.getUTCFullYear()!==parts.y || d.getUTCMonth()+1!==parts.m || d.getUTCDate()!==parts.d) return null;
    let serial = (utc-Date.UTC(1899,11,31))/86400000 + (utc>=Date.UTC(1900,2,1)?1:0) - (date1904?1462:0);
    if (serial < 0 || !Number.isFinite(serial)) return null;
    return {y:parts.y,m:parts.m,d:parts.d,serial,label:dateLabel(parts)};
  }
  function age(created,asOf) {
    const months=(asOf.y-created.y)*12+asOf.m-created.m-(asOf.d<created.d?1:0);
    return {months,age:`${months}个月`,stage:months<=6?'新品期':months<=24?'稳定期':'衰弱期'};
  }
  function rawValue(record,field,headers) { return record.values[headers.indexOf(field)]; }
  function validClassification(field,value) {
    return !missing(value) && (field==='型号' || !numericCategory(value));
  }
  function learnedValue(record,field,headers) {
    const v=rawValue(record,field,headers);
    if (PRICES.includes(field)) return !missing(v) && (typeof v==='number'||typeof v==='string') && Number.isFinite(Number(v)) ? Number(v) : null;
    return validClassification(field,v) ? text(v) : null;
  }
  function options(records,field,headers) {
    const map=new Map();
    for(const record of records) {
      const v=learnedValue(record,field,headers);
      if(v===null)continue;
      const id=key([typeof v,v]);
      if(!map.has(id))map.set(id,{value:v,sourceRows:[]});
      map.get(id).sourceRows.push(record.rowNumber);
    }
    return [...map.values()].map(item=>({...item,sourceRows:unique(item.sourceRows)}));
  }
  const detail = (method,reason,candidates=[],sourceRows=[]) => ({method,reason,sourceRows:unique(sourceRows.length?sourceRows:candidates.flatMap(c=>c.sourceRows)),candidates});
  function choose(records,field,headers,method,reason) {
    const candidates=options(records,field,headers);
    if(!candidates.length)return null;
    return {value:candidates.length===1?candidates[0].value:'待确认',field:detail(candidates.length===1?method:'pending',candidates.length===1?reason:reason+'存在不同值，需确认',candidates),conflict:candidates.length>1};
  }
  function nameState(name) {
    return /^(?:老款)?(?:全新|新)换包装/.test(name)?'RE':/^(?:老款)?二手/.test(name)?'K1':'';
  }
  function returnSku(code) {
    // RE after the model can be a colour (Z11-A-RE). K1 is a separate marker, never part of K10.
    const prefix=code.match(/^(?:(?:L|JZ)-)?(RE|K1)-(.+)$/i);
    if(prefix)return {state:prefix[1].toUpperCase(),base:prefix[2]};
    if(/(?:^|-)K1(?:-|$)/i.test(code))return {state:'K1',base:code.split('-').filter(part=>!/^K1$/i.test(part)).join('-')};
    return {state:'',base:code};
  }
  function states(values,headers) {
    const ss=unique(['领星SKU','SKU'].map(h=>returnSku(sku(values[headers.indexOf(h)])).state).filter(Boolean));
    const name=text(values[headers.indexOf('金蝶名称')]);
    const ns=nameState(name);
    return ss.length>1 || (ss[0]&&ns&&ss[0]!==ns) ? 'conflict' : ss[0]||ns||'';
  }
  function finished(line,series,model,first,second=first,third=second) {
    return {'销售产品线':line,'销售系列':series,'销售产品分类':'全新品','场景分组':'九大产品线',
      '一级品类':first,'二级分类':second,'三级分类':third,'型号':model};
  }
  function unambiguousSku(values,headers) {
    const codes=unique(['SKU','领星SKU'].map(h=>sku(values[headers.indexOf(h)]).toUpperCase()).filter(Boolean));
    return codes.length===1?codes[0]:'';
  }
  // Confirmed product families use the full variant SKU, never the material code or a majority vote.
  function confirmedDefaults(values,headers) {
    const get=h=>text(values[headers.indexOf(h)]),group=get('物料分组'),name=get('金蝶名称');
    if(/^(?:原材料\/钢材\/圆管(?:-|\/|$)|代步车(?:喷涂|焊接)部件(?:\/|$))/.test(group))
      return {...partCategories('售后配件'),'型号':'售后配件'};
    if(!group.startsWith('产品/')||states(values,headers))return null;
    const code=unambiguousSku(values,headers);
    if(!code)return null;
    if(code==='E61-PJ-SBCXTZ'&&/^E61\s*水泵冲洗套装/.test(name))return partCategories('护理床配件');
    if(/配件|售后|二手|换包装|焊接|喷涂/.test(name))return null;
    if(group==='产品/电动代步车/电动代步车'&&name.includes('代步车')){
      const d55=code.match(/^(D55-([A-Z]{2})-([LP])-([1-9]\d*(?:\.\d+)?AH))(?:-(?:XYSY|A|Y|E))?$/);
      if(d55&&/^D55(?!\d)/.test(name)){
        const color=name.match(/(银|红|绿)色/)?.[1],capacity=name.match(/\d+(?:\.\d+)?AH/i)?.[0];
        if((color&&{银:'SV',红:'RD',绿:'GN'}[color]!==d55[2])||(capacity&&capacity.toUpperCase()!==d55[4])||
          (name.includes('锂电')&&d55[3]!=='L')||(name.includes('铅酸')&&d55[3]!=='P'))return null;
        const result=finished('老年代步车','D55',d55[1],'代步车');
        if(name.includes('夕阳岁月'))result.品牌='夕阳岁月';
        return result;
      }
      const d74=code.match(/^D74-(?:A|E)-([A-Z]{2}-[1-9]\d*(?:\.\d+)?AH)-X$/);
      if(d74&&/^D74(?!\d)/.test(name))return finished('老年代步车','D74','D74-'+d74[1],'代步车');
    }
    if(group==='产品/护理床/电动护理床'&&code==='H46'&&/H46.*护理床/.test(name))
      return finished('护理床','H系列','H46','护理床','电动护理床');
    if(group==='产品/轮椅/手动低靠背轮椅'){
      const chair=code.match(/^(U32|U12)-CA-([A-Z]{2})-C$/);
      if(chair&&name.includes(chair[1])&&name.includes('轮椅'))
        return finished('手动轮椅',chair[1],chair[1]+'-'+chair[2],'轮椅','轮椅','手动轮椅');
    }
    if(group==='产品/升降椅 移位机/升降椅 移位机'&&name.includes('升降椅')){
      const pro=code.match(/^(AX15|AX35)-PRO-CA-([A-Z]{2})-X$/);
      if(pro&&name.includes(pro[1]))return finished('升降椅',pro[1],pro[1]+'-PRO-'+pro[2],'升降椅');
      if(/^AX35-(?:A|E|C|UK)-BK-X-JD$/.test(code)&&name.includes('AX35手推款'))
        return finished('升降椅','AX35','AX35-BK','升降椅');
    }
    return null;
  }
  function colorVariant(code) {
    return code.match(/^((?:(?:L-|JZ-)?(?:RE|K1)-)?[A-Z]{1,8}\d{1,6}(?:-[A-Z0-9.]+)*)-(RD|RE|BL|PP|BK|SV|GN|PB|WT|WH|GY|OG|PK|YL|VT|BU|PU|GD|BROWN)$/);
  }
  // Classifications share a family across colours. The model always uses this row's colour.
  function salesVariant(values,headers) {
    const group=text(values[headers.indexOf('物料分组')]);
    const code=unambiguousSku(values,headers),match=colorVariant(code);
    if(missing(group)||!match)return null;
    const state=states(values,headers),base=match[1].replace(/-(?:A|Y|E)$/,'');
    return state==='conflict'?null:{family:key([group,state,base]),sku:code};
  }
  function regionalModel(values,headers) {
    const code=unambiguousSku(values,headers),group=text(values[headers.indexOf('物料分组')]),name=text(values[headers.indexOf('金蝶名称')]);
    if(!/^[A-Z]+\d/.test(code)||code.includes('-PJ-')||states(values,headers)||modelMayBeBlank(values,headers))return null;
    if(/配件|售后|二手|换包装|焊接|喷涂/.test(name))return null;
    // Only these known formats have a non-model suffix after the colour or capacity.
    let variant=code,capacity='';
    if(group==='产品/轮椅/手动低靠背轮椅'&&/^U32-W20-[AYE]-[A-Z]{2}-C$/.test(code)&&name.includes('轮椅'))variant=code.slice(0,-2);
    if(group==='产品/电动代步车/电动代步车'&&/^D74(?!\d).*代步车/.test(name)){
      const battery=code.match(/^(D74-[AYE]-[A-Z]{2})(-[1-9]\d*(?:\.\d+)?AH)-X$/);
      if(battery){variant=battery[1];capacity=battery[2];}
    }
    const match=colorVariant(variant);
    const region=match?.[1].match(/-(A|Y|E|CA|UK|US|EU)$/);
    if(!region)return null;
    const value=match[1].slice(0,region.index)+'-'+match[2]+capacity;
    return {value,field:detail('derived',`按本行 SKU ${code} 去掉地区标识 ${region[1]}，保留颜色和规格，型号为 ${value}`)};
  }
  function model(values,headers) {
    const valuesToTry=['领星SKU','SKU'].map(h=>sku(values[headers.indexOf(h)])).filter(Boolean);
    const roots=unique(valuesToTry.map(v=>returnSku(v).base.match(/^([A-Z]{1,8}\d{1,6})(?:-|$)/i)?.[1]?.toUpperCase()).filter(Boolean));
    if(roots.length===1)return roots[0];
    if(roots.length>1)return '';
    return text(values[headers.indexOf('金蝶名称')]).replace(/^(全新换包装|二手)/,'').match(/^([A-Z]{1,8}\d{1,6})(?!\d)/i)?.[1]?.toUpperCase() || '';
  }
  function prepare(analysis,settings={}) {
    analysis.date1904=!!settings.date1904;
    analysis.asOfDate=settings.asOfDate || today();
    const asOf=dateValue(analysis.asOfDate,analysis.date1904);
    if(!asOf)analysis.issues.push({severity:'error',code:'invalid-as-of-date',message:'处理日期无效，请使用YYYY-MM-DD'});
    const history=analysis.groups.flatMap(group=>group.rows.map(r=>({code:group.code,...r}))), headers=analysis.headers;
    const index={sku:new Map(),name:new Map(),model:new Map(),group:new Map(),gh:new Map(),g:new Map(),state:new Map(),classification:new Map(),brands:new Map(),countries:new Map(),regions:new Map()};
    const add=(map,k,r)=>{if(!k)return;if(!map.has(k))map.set(k,[]);map.get(k).push(r);};
    for(const r of history) {
      const get=h=>text(rawValue(r,h,headers)),group=get('物料分组'),name=get('金蝶名称'),base=model(r.values,headers),g=get('销售产品线'),h=get('销售系列');
      for(const field of CLASS_FIELDS){const v=get(field);if(v)add(index.classification,key([field,v]),r);}
      const brand=learnedValue(r,'品牌',headers);if(brand!==null)add(index.brands,brand,r);
      const countries=countryFacts(r.values,headers);if(countries.length===1)add(index.countries,countries[0],r);
      for(const region of ['欧洲','欧盟'])if(name.includes(region))add(index.regions,region,r);
      for(const s of unique(['领星SKU','SKU'].map(f=>sku(rawValue(r,f,headers))).filter(Boolean)))add(index.sku,s,r);
      if(group&&name)add(index.name,key([group,name]),r);
      if(group&&base)add(index.model,key([group,base]),r);
      add(index.group,group,r);add(index.g,g,r);
      if(g&&h){add(index.gh,key([g,h]),r);const state=states(r.values,headers);if(state&&state!=='conflict')add(index.state,key([g,h,state]),r);}
    }
    analysis.learning={history,index,asOf,selectionCache:new Map(),recordIds:new WeakMap(),nextRecordId:1};
    return analysis;
  }
  function matches(index,keys) { return [...new Map(keys.flatMap(k=>index.get(k)||[]).map(r=>[r.rowNumber,r])).values()]; }
  function baseRecords(analysis,values) {
    const keys=['领星SKU','SKU'].map(h=>returnSku(sku(values[analysis.headers.indexOf(h)]))).filter(x=>x.state&&x.base).map(x=>x.base);
    return matches(analysis.learning.index.sku,keys).filter(r=>!states(r.values,analysis.headers));
  }
  function tiers(analysis,values) {
    const hs=analysis.headers,ix=analysis.learning.index,get=h=>text(values[hs.indexOf(h)]),group=get('物料分组'),name=get('金蝶名称'),base=model(values,hs);
    return [
      ['history-sku','按相同SKU的已维护记录',matches(ix.sku,unique(['领星SKU','SKU'].map(h=>sku(values[hs.indexOf(h)])).filter(Boolean)))],
      ['history-name','按同物料分组、相同商品名称',group&&name?ix.name.get(key([group,name]))||[]:[]],
      ['history-model','按同物料分组、基础型号'+base,group&&base?ix.model.get(key([group,base]))||[]:[]],
      ['history-group','按相同完整物料分组',group?ix.group.get(group)||[]:[]]
    ];
  }
  function constrained(analysis,values,field,records,constraints=CLASS_FIELDS) {
    const hs=analysis.headers;
    return sameState(analysis,values,field,records).filter(r=>constraints.every(h=>h===field || !text(values[hs.indexOf(h)]) || text(rawValue(r,h,hs))===text(values[hs.indexOf(h)])));
  }
  function select(analysis,values,field,records,method,reason,constraints=CLASS_FIELDS) {
    if(!records.length)return null;
    const l=analysis.learning;
    if(!l.recordIds.has(records))l.recordIds.set(records,l.nextRecordId++);
    const id=key([l.recordIds.get(records),field,method,states(values,analysis.headers),constraints,...constraints.map(h=>h===field?'':text(values[analysis.headers.indexOf(h)]))]);
    if(!l.selectionCache.has(id))l.selectionCache.set(id,choose(constrained(analysis,values,field,records,constraints),field,analysis.headers,method,reason));
    return l.selectionCache.get(id);
  }
  function taxonomy(analysis,values,field) {
    if(!CLASS_FIELDS.includes(field))return null;
    const groups=CLASS_FIELDS.filter(h=>h!==field&&text(values[analysis.headers.indexOf(h)])).map(h=>analysis.learning.index.classification.get(key([h,text(values[analysis.headers.indexOf(h)])]))||[]);
    if(!groups.length)return null;
    const records=groups.reduce((a,b)=>a.length<=b.length?a:b);
    return select(analysis,values,field,records,'history-classification','按原有分类共同约束的唯一历史值');
  }
  function lookup(analysis,values,field,limit=4) {
    for(const [method,reason,records]of tiers(analysis,values).slice(0,limit)) {
      const selected=select(analysis,values,field,records,method,reason);
      if(selected)return selected;
    }
    return null;
  }
  function sameState(analysis,values,field,records) {
    if(!['销售产品分类','三级分类','型号','是否正常备货'].includes(field))return records;
    const state=states(values,analysis.headers);
    if(state==='conflict')return [];
    return records.filter(r=>{
      if(states(r.values,analysis.headers)!==state)return false;
      if(field!=='销售产品分类'||!state)return true;
      const category=text(rawValue(r,field,analysis.headers));
      return category!=='全新品'&&!category.startsWith(state==='K1'?'全新换包装':'二手商品');
    });
  }
  function countryFacts(values,headers) {
    let name=text(values[headers.indexOf('金蝶名称')]);
    const skus=['领星SKU','SKU'].map(h=>sku(values[headers.indexOf(h)])).join(' ');
    const countries=[];
    const names=['印度尼西亚','马来西亚','澳大利亚','意大利','西班牙','加拿大','新加坡','俄罗斯','法国','德国','沙特','印度','越南','韩国','智利','波兰','日本','美国','英国','中国','国内','印尼'];
    for(const word of names.sort((a,b)=>b.length-a.length))if(name.includes(word)) {
      countries.push(word==='国内'?'中国':word==='印尼'?'印度尼西亚':word);
      name=name.split(word).join(' ');
    }
    if(/\bUSA?\b/i.test(name)||/(?:^|[- ])USA?(?:[- ]|$)/i.test(skus))countries.push('美国');
    if(/\bUK\b/i.test(name)||/(?:^|[- ])UK(?:[- ]|$)/i.test(skus))countries.push('英国');
    if(/\bCHINA\b/i.test(name)||/(?:^|[- ])CN(?:[- ]|$)/i.test(skus))countries.push('中国');
    return unique(countries);
  }
  function countryValue(analysis,values,field) {
    const countries=countryFacts(values,analysis.headers);
    const name=text(values[analysis.headers.indexOf('金蝶名称')]);
    if(countries.length>1)return {value:'待确认',conflict:true,field:detail('pending','名称或SKU包含多个国家（'+countries.join('、')+'），请确认',field==='国家'?countries.map(value=>({value,sourceRows:[]})):[])};
    if(field==='国家')return countries.length?{value:countries[0],field:detail('derived','名称或SKU明确标注国家',[{value:countries[0],sourceRows:[]}])}:null;
    const regionWords=['欧洲','欧盟'].filter(word=>name.includes(word));
    if(!countries.length&&!regionWords.length)return null;
    const country=countries[0],fixed={美国:'美国',英国:'欧洲',中国:'中国'};
    if(country&&fixed[country])return {value:fixed[country],field:detail('derived','根据明确国家填写销售区域；英国对应欧洲',[{value:fixed[country],sourceRows:[]}])};
    const exact=lookup(analysis,values,field,2);if(exact)return exact;
    const records=country?analysis.learning.index.countries.get(country)||[]:matches(analysis.learning.index.regions,regionWords);
    return choose(records,field,analysis.headers,'derived','按明确国家或地区对应的唯一历史区域')
      || {value:'待确认',conflict:true,field:detail('pending','已识别国家或地区，但没有唯一的历史销售区域，请确认')};
  }
  function dependencies(analysis,values,field) {
    const get=h=>text(values[analysis.headers.indexOf(h)]),g=get('销售产品线'),h=get('销售系列'),ix=analysis.learning.index;
    if(!missing(g)&&!missing(h)) {
      const picked=select(analysis,values,field,ix.gh.get(key([g,h]))||[],'derived','按销售产品线、销售系列的已维护值');
      if(picked)return picked;
    }
    return field==='场景分组'&&!missing(g)?select(analysis,values,field,ix.g.get(g)||[],'derived','按销售产品线的已维护场景'):null;
  }
  function categoryValue(analysis,values,field) {
    const get=h=>text(values[analysis.headers.indexOf(h)]),ix=analysis.learning.index;
    // Product state and tertiary labels do not define the first two physical category levels.
    const constraints=['销售产品线','场景分组','一级品类','二级分类'],precise=[...constraints,'销售系列'];
    const matches=tiers(analysis,values);
    const preciseMatches=[...matches.slice(0,2),['history-base-sku','去掉RE-/K1-后，SKU精确对应原成品',baseRecords(analysis,values)],matches[2]];
    for(const [method,reason,records]of preciseMatches) {
      const selected=select(analysis,values,field,records,method+'-category',reason+'，核对已有品类',precise);
      if(selected)return selected;
    }
    const group=ix.group.get(get('物料分组'))||[],line=ix.g.get(get('销售产品线'))||[];
    for(const [records,fields,reason]of [
      [group,precise,'按物料分组、销售产品线及系列的唯一品类'],
      [group,constraints,'按物料分组、销售产品线的唯一品类'],
      [line,precise,'按销售产品线及系列的唯一品类'],
      [line,constraints,'按销售产品线的唯一品类']
    ]) {
      const selected=select(analysis,values,field,records,'history-category',reason,fields);
      if(selected)return selected;
    }
    return null;
  }
  function returnClassification(analysis,values) {
    const headers=analysis.headers,get=h=>text(values[headers.indexOf(h)]),state=states(values,headers);
    if(!state)return null;
    const scene=get('场景分组'),accessory=['销售产品线','销售系列','场景分组'].some(h=>['其他/配件','售后配件'].includes(get(h)));
    const suffix=scene==='九大产品线'?'九大产品线':scene==='其他'?'其他/成品':'';
    if(!accessory&&!suffix)return null;
    const category=accessory?'其他/配件':(state==='K1'?'二手商品-':'全新换包装-')+suffix;
    const records=(analysis.learning.index.classification.get(key(['销售产品分类',category]))||[]).filter(record=>{
      const value=h=>text(rawValue(record,h,headers));
      return states(record.values,headers)===state&&(accessory||value('场景分组')===scene);
    });
    const source=nameState(get('金蝶名称'))?'金蝶名称':'SKU '+state;
    return choose(records,'销售产品分类',headers,'derived',`按${source}及本行场景，采用历史分类“${category}”`)
      || {value:'待确认',conflict:true,field:detail('pending',`${source}已标明二手／换包装，但没有对应场景的历史分类，请确认`)};
  }
  function returnValue(analysis,{values,isNew},field) {
    const headers=analysis.headers,state=states(values,headers);
    if(!state)return null;
    if(state==='conflict')return {value:'待确认',conflict:true,field:detail('pending','名称与SKU的退回状态冲突')};
    const bases=baseRecords(analysis,values),get=h=>text(values[headers.indexOf(h)]),g=get('销售产品线'),h=get('销售系列');
    if(['销售产品线','销售系列','场景分组','一级品类','二级分类','销售区域'].includes(field)) {
      const bg=options(bases,'销售产品线',headers),bh=options(bases,'销售系列',headers);
      if((!missing(g)&&bg.length===1&&g!==bg[0].value)||(!missing(h)&&bh.length===1&&h!==bh[0].value))return null;
      // New returns have different sales and tertiary labels. Keep existing rows' stricter matching.
      const constraints=isNew?['销售产品线','销售系列','场景分组','一级品类','二级分类']:CLASS_FIELDS;
      return select(analysis,values,field,bases,'derived','去掉退回标记后，SKU 精确对应原成品',constraints);
    }
    if(['销售产品分类','三级分类'].includes(field))return (!missing(g)&&!missing(h)?select(analysis,values,field,analysis.learning.index.state.get(key([g,h,state]))||[],'derived','按同系列、同退回状态的已维护记录'):null)
      || {value:'待确认',conflict:true,field:detail('pending','缺少同系列、同退回状态的分类记录，请确认')};
    if(field!=='型号'||missing(g)||missing(h))return null;
    const qs=options(bases,'型号',headers);
    if(qs.length!==1)return {value:'待确认',conflict:true,field:detail('pending','无法唯一确认退回商品对应的原成品型号',qs)};
    return {value:qs[0].value,field:detail('derived','SKU对应唯一型号候选，直接填写候选原文，不增加RE-/K1-前缀',qs)};
  }
  function automatic(analysis,row,field,manual) {
    const {values}=row,headers=analysis.headers,name=text(values[headers.indexOf('金蝶名称')]);
    const accessory=afterSalesValue(analysis,values,field);if(accessory)return accessory;
    if(['销售产品分类','三级分类','型号','是否正常备货'].includes(field)&&states(values,headers)==='conflict')return {value:'待确认',conflict:true,field:detail('pending','名称与SKU的退回状态冲突')};
    if(field==='型号'){const derived=regionalModel(values,headers);if(derived)return derived;}
    if(field==='销售产品分类') {const category=returnClassification(analysis,values);if(category)return category;}
    if(field==='品牌') {
      const brands=[...analysis.learning.index.brands].filter(([v])=>name.includes(v)).map(([value,records])=>({value,sourceRows:records.map(r=>r.rowNumber)}));
      if(brands.length)return {value:brands.length===1?brands[0].value:'待确认',field:detail(brands.length===1?'derived':'pending',brands.length===1?'商品名称明确包含品牌':'名称包含多个品牌，需确认',brands)};
      return lookup(analysis,values,field,2);
    }
    if(field==='是否正常备货') {
      if(/(?:不再|不|非|暂停|停止|暂不|取消|无需|未|待确认)[^，。；;\n]{0,12}正常备货|正常备货[^，。；;\n]{0,6}(?:暂停|停止|取消)/.test(name))return {value:'待确认',field:detail('pending','名称包含否定或暂停正常备货的表述，请确认')};
      if(/正常备货/.test(name))return {value:'正常备货',field:detail('derived','商品名称明确标注正常备货')};
      return lookup(analysis,values,field,2);
    }
    if(PRICES.includes(field))return null;
    if(['国家','销售区域'].includes(field)) {
      const named=countryValue(analysis,values,field);if(named)return named;
      const exact=lookup(analysis,values,field,2);if(exact)return exact;
      if(field==='国家')return null;
    }
    if(['一级品类','二级分类'].includes(field)) {
      const selected=categoryValue(analysis,values,field);if(selected)return selected;
    }
    if(['场景分组','一级品类','二级分类','三级分类'].includes(field)&&(own(manual,'销售产品线')||own(manual,'销售系列'))) {
      const exactRows=tiers(analysis,values)[0][2];
      const changed=['销售产品线','销售系列'].some(h=>own(manual,h)&&(()=>{const known=options(exactRows,h,headers);return known.length!==1||text(manual[h])!==known[0].value;})());
      if(changed)return dependencies(analysis,values,field)||{value:'待确认',conflict:true,field:detail('pending','人工产品线或系列已变更，尚无对应的分类依据')};
    }
    const direct=lookup(analysis,values,field,2);if(direct)return direct;
    const classified=taxonomy(analysis,values,field);if(classified&&!classified.conflict)return classified;
    const returned=returnValue(analysis,row,field);if(returned)return returned;
    for(const [method,reason,records]of tiers(analysis,values).slice(2)) {
      const chosen=select(analysis,values,field,records,method,reason);if(chosen)return chosen;
    }
    return ['场景分组','一级品类','二级分类','三级分类'].includes(field)?dependencies(analysis,values,field):null;
  }
  function dateFormulas(headers,rowNumber,date1904=false) {
    const ref=h=>XLSX.utils.encode_cell({r:rowNumber-1,c:headers.indexOf(h)}),e=ref('金蝶创建时间'),u=ref('当前日期'),v=ref('上架时间（月）');
    const cleaned=`SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(TRIM(${e}),"年","/"),"月","/"),"日",""),".","/"),"-","/")`;
    const time=`MID(${cleaned},MIN(FIND(" ",${cleaned}&" "),FIND("T",${cleaned}&"T"))+1,99)`;
    const invalidTime=`AND(${time}<>"",IFERROR(TEXT(TIMEVALUE(${time}),"hh:mm:ss"),"")<>RIGHT("0"&${time}&IF(LEN(${time})<6,":00",""),8))`;
    const invalid=`AND(NOT(ISNUMBER(${e})),OR(NOT(ISNUMBER(IFERROR(VALUE(LEFT(TRIM(${e}),4)),""))),MID(${cleaned},5,1)<>"/",${invalidTime}))${date1904?'':`,AND(ISNUMBER(${e}),IFERROR(INT(${e}),0)=60)`}`;
    const date=`IF(ISNUMBER(${e}),INT(${e}),DATEVALUE(LEFT(${cleaned},MIN(FIND(" ",${cleaned}&" "),FIND("T",${cleaned}&"T"))-1)))`;

    return {
      '当前日期':'TODAY()',
      '上架时间（月）':`IFERROR(IF(OR(TRIM(${e})="",${invalid},${date}<DATE(${date1904?1904:1900},1,1),${date}>${u}),"",DATEDIF(${date},${u},"m")&"个月"),"")`,
      '生命周期':`IFERROR(IF(${v}="","",IF(VALUE(SUBSTITUTE(${v},"个月",""))<=6,"新品期",IF(VALUE(SUBSTITUTE(${v},"个月",""))<=24,"稳定期","衰弱期"))),"")`
    };
  }
  function enrich(analysis,rows,overrides={}) {
    const headers=analysis.headers,asOf=analysis.learning?.asOf;
    const pendingFields=[],pendingKeys=new Set();let activeRow;
    const addPending=(code,field,reason,candidates=[])=>{const id=key([activeRow.isNew,activeRow.sourceRow,code,field]);if(!pendingKeys.has(id)){pendingKeys.add(id);pendingFields.push({code,field,reason,candidates,sourceRow:activeRow.sourceRow,isNew:activeRow.isNew});}};
    for(const [rowIndex,row] of rows.entries()) {
      activeRow=row;
      const requested=own(overrides,rowKey(row))?overrides[rowKey(row)]||{}:row.isNew&&own(overrides,row.code)?overrides[row.code]||{}:{};
      const manual=Object.fromEntries(Object.entries(requested).filter(([field])=>EDITABLE_HEADERS.includes(field)&&(row.isNew||BLANK_FIELDS.includes(field)&&blankCell(row.cells[headers.indexOf(field)])))),fields={};row.fields=fields;
      const defaults=confirmedDefaults(row.values,headers);
      const useDefaults=defaults&&CLASS_FIELDS.every(h=>{
        const value=text(manual[h]??row.values[headers.indexOf(h)]);
        return !value||value===defaults[h];
      });
      const changed=new Set();row.updatedColumns=[];
      const set=(field,v,metadata)=>{const c=headers.indexOf(field);if(c<0)return;row.values[c]=v;row.cells[c]={t:typeof v==='number'?'n':'s',v};fields[field]=metadata;changed.add(c);};
      for(let pass=0;pass<BLANK_FIELDS.length;pass++){
      const filledBefore=BLANK_FIELDS.filter(h=>text(row.values[headers.indexOf(h)])!=='').length;
      for(const field of ['销售产品线','销售系列','场景分组','销售产品分类','一级品类','二级分类','三级分类','型号','销售区域','品牌','国家','是否正常备货',...PRICES]) {
        if(pass>0&&(own(manual,field)||!blankCell(row.cells[headers.indexOf(field)])||PRICES.includes(field)))continue;
        if(!row.isNew && (PRICES.includes(field)||!blankCell(row.cells[headers.indexOf(field)])))continue;
        if(own(manual,field)) {
          let v=manual[field]??'';
          if(PRICES.includes(field)&&text(v)==='')v='';
          else if(PRICES.includes(field)) {
            if(!['number','string'].includes(typeof v)||!Number.isFinite(Number(v))){set(field,v,detail('manual','人工金额不是有效有限数值'));addPending(row.code,field,'请输入有效数值，金额允许0；也可清空');continue;}
            v=Number(v);
          } else if(!PRICES.includes(field))v=text(v);
          set(field,v,detail('manual',text(v)===''?'已人工清空，不自动覆盖':'人工填写优先'));
        } else if(useDefaults&&own(defaults,field)) {
          set(field,defaults[field],detail('derived',`按已确认的物料分组、名称和 SKU 规则填写${field}为“${defaults[field]}”`));
        } else {
          const selected=automatic(analysis,row,field,manual);
          if(selected&&(!PRICES.includes(field)||!selected.conflict)&&(row.isNew||!missing(selected.value)))set(field,missing(selected.value)?'':selected.value,selected.field);
          else {fields[field]=selected?.field||detail(PRICES.includes(field)?'empty':'pending',PRICES.includes(field)?'新增编码没有可靠价格来源，可人工填写':'没有无冲突的历史依据，请确认是否保留空白');if(row.isNew)set(field,'',fields[field]);}
        }
      }
      if(BLANK_FIELDS.filter(h=>text(row.values[headers.indexOf(h)])!=='').length===filledBefore)break;
      }
      const rawCreated=own(manual,'金蝶创建时间')?manual['金蝶创建时间']:row.values[headers.indexOf('金蝶创建时间')];
      const creationCell=row.cells[headers.indexOf('金蝶创建时间')];
      const defaultCreated=blankCreationCell(creationCell,rawCreated);
      const created=creationCell?.t==='e'||(creationCell?.f&&creationCell.v==null)?null:dateValue(defaultCreated?'2024/01/01':rawCreated,analysis.date1904),creationMethod=own(manual,'金蝶创建时间')?'manual':defaultCreated?'default':'source';
      if(defaultCreated){set('金蝶创建时间',created.serial,detail(creationMethod,'空白创建时间默认按2024/01/01计算'));row.cells[headers.indexOf('金蝶创建时间')].z='yyyy-mm-dd';}
      if(!created||!asOf||created.serial>asOf.serial) {
        const reason=!created?'创建日期缺失或无法识别，请填写有效日期':'创建日期晚于处理日期，请核对';
        if(row.isNew&&!defaultCreated)set('金蝶创建时间',text(rawCreated)===''?'':rawCreated,detail(creationMethod,reason));addPending(row.code,'金蝶创建时间',reason);
        set('上架时间（月）','',detail('pending','缺少有效创建日期，暂留空'));
        set('生命周期','',detail('pending','缺少有效创建日期，暂留空'));
      } else {
        if(row.isNew&&!defaultCreated){set('金蝶创建时间',created.serial,detail(creationMethod,'按目标工作簿日期系统保存日期'));row.cells[headers.indexOf('金蝶创建时间')].z='yyyy-mm-dd';}
        const computed=age(created,asOf);
        set('上架时间（月）',computed.age,detail('derived','按创建日期至处理日期计算完整月数'));
        set('生命周期',computed.stage,detail('derived','完整月数≤6新品期，≤24稳定期，其余衰弱期'));
      }
      if(asOf){set('当前日期',asOf.serial,detail('derived','北京时间处理日期 '+analysis.asOfDate));row.cells[headers.indexOf('当前日期')].z='yyyy-mm-dd';}
      const formulas=dateFormulas(headers,analysis.headerRow+rowIndex+1,analysis.date1904);
      for(const field of DATES){const c=headers.indexOf(field);row.cells[c].f=formulas[field];if(field!=='当前日期')row.cells[c].z='@';}
      row.updatedColumns=[...changed].filter(c=>row.isNew||DATES.includes(headers[c])||text(row.values[c])!=='');
      for(const field of REQUIRED_CLASS)if(missing(row.values[headers.indexOf(field)])&&!(field==='型号'&&text(row.values[headers.indexOf(field)])===''&&modelMayBeBlank(row.values,headers)))addPending(row.code,field,fields[field]?.reason||'信息待补，请确认是否保留原值或空白',fields[field]?.candidates||[]);
      for(const field of [...CLASS_FIELDS,'销售区域','品牌','国家','是否正常备货'])if((row.isNew||row.updatedColumns.includes(headers.indexOf(field)))&&(numericCategory(row.values[headers.indexOf(field)])||text(row.values[headers.indexOf(field)])!==''&&missing(row.values[headers.indexOf(field)]))) {
        fields[field].reason='请填写明确的分类内容，不能填写纯数值或待确认等占位文字；也可留空';
        addPending(row.code,field,fields[field].reason);
      }
    }
    return {rows,pendingFields,pendingRows:new Set(pendingFields.map(p=>key([p.isNew,p.sourceRow,p.code]))).size};
  }
  function validateResult(analysis,result) {
    let validatingRow;
    const errors=[],push=(code,field,reason)=>errors.push({code,field,reason,message:reason,...(validatingRow?{sourceRow:validatingRow.sourceRow,isNew:validatingRow.isNew}:{})}),headers=analysis.headers;
    if(!Array.isArray(result?.rows)){push('','','缺少输出数据');return errors;}
    const originals=analysis.groups.flatMap(g=>g.rows.map(r=>({code:g.code,...r}))).sort((a,b)=>a.rowNumber-b.rowNumber);
    const expected=originals.map(r=>({...r,isNew:false})).concat(analysis.added.map(g=>({code:g.code,...g.rows[0],isNew:true})));
    const asOf=dateValue(analysis.asOfDate,analysis.date1904);
    if(result.rows.length!==expected.length)push('','','输出记录数与来源不一致');
    for(const [index,row] of result.rows.entries()) {
      validatingRow=row;
      const source=expected[index];
      if(!source||row.code!==source.code||row.sourceRow!==source.rowNumber||row.isNew!==source.isNew){push(row.code,'物料编码','输出记录或顺序与来源不一致');continue;}
      if(!Array.isArray(row.values)||row.values.length!==headers.length){push(row.code,'','输出列数不一致');continue;}
      const get=h=>row.values[headers.indexOf(h)],updated=new Set(row.updatedColumns||[]);
      if(get('物料编码')!==row.code)push(row.code,'物料编码','输出编码与原始分组不一致');
      for(const c of updated)if(!Number.isInteger(c)||c<0||c>=headers.length)push(row.code,'','更新列无效');
      if(!row.isNew)for(let c=0;c<headers.length;c++){
        const h=headers[c];if(h==='物料编码')continue;
        const allowed=DATES.includes(h)||(BLANK_FIELDS.includes(h)&&blankCell(source.cells[c]))||(h==='金蝶创建时间'&&blankCreationCell(source.cells[c]));
        if(updated.has(c)&&!allowed)push(row.code,h,'原有非空值或未授权列不能修改');
        if(!DATES.includes(h)&&!Object.is(row.values[c],source.values[c])&&(!allowed||!updated.has(c)))push(row.code,h,'来源值被未授权修改');
      }
      for(const field of [...CLASS_FIELDS,'销售区域','品牌','国家','是否正常备货']) {
        const c=headers.indexOf(field);
        if(!row.isNew&&!updated.has(c))continue;
        if(typeof get(field)!=='string'||text(get(field))!==''&&!validClassification(field,get(field)))push(row.code,field,'分类内容无效，请填写明确内容或留空');
      }
      if(row.isNew)for(const field of PRICES)if(get(field)!==''&&get(field)!=null&&(typeof get(field)!=='number'||!Number.isFinite(get(field))))push(row.code,field,'价格必须是有限数值或空白');
      const modelColumn=headers.indexOf('型号');
      if((row.isNew||updated.has(modelColumn))&&text(get('型号'))!==''&&missing(get('型号')))push(row.code,'型号','型号内容无效，请填写明确内容或留空');
      const creationCell=row.cells[headers.indexOf('金蝶创建时间')];
      const created=creationCell?.t==='e'||(creationCell?.f&&creationCell.v==null)?null:dateValue(get('金蝶创建时间'),analysis.date1904);
      const creationColumn=headers.indexOf('金蝶创建时间'),sourceBlank=blankCreationCell(source.cells[creationColumn]),defaultSerial=dateValue('2024/01/01',analysis.date1904).serial;
      if(!row.isNew&&sourceBlank&&get('金蝶创建时间')!==defaultSerial)push(row.code,'金蝶创建时间','空白创建时间必须默认填写2024/01/01');
      if(row.isNew){const expectedCreated=dateValue(source.values[creationColumn],analysis.date1904),expectedValue=sourceBlank?defaultSerial:expectedCreated&&asOf&&expectedCreated.serial<=asOf.serial?expectedCreated.serial:source.values[creationColumn];if(row.fields?.金蝶创建时间?.method!=='manual'&&!Object.is(get('金蝶创建时间'),expectedValue))push(row.code,'金蝶创建时间','创建日期与物料来源或空白默认日期不一致');}
      if(!asOf||typeof get('当前日期')!=='number'||get('当前日期')!==asOf.serial)push(row.code,'当前日期','当前日期与处理日期不一致');
      if(created&&asOf&&created.serial<=asOf.serial){const computed=age(created,asOf);if(get('上架时间（月）')!==computed.age)push(row.code,'上架时间（月）','上架月龄与完整月数不一致');if(get('生命周期')!==computed.stage)push(row.code,'生命周期','生命周期与完整月数不一致');}
      else {if(text(get('上架时间（月）'))!=='')push(row.code,'上架时间（月）','缺少有效创建日期时月龄须留空');if(text(get('生命周期'))!=='')push(row.code,'生命周期','缺少有效创建日期时生命周期须留空');}
      const formulas=dateFormulas(headers,analysis.headerRow+index+1,analysis.date1904);
      for(const field of DATES){const c=headers.indexOf(field),cell=row.cells[c];if(!updated.has(c)||cell?.f!==formulas[field]||!Object.is(cell?.v,row.values[c]))push(row.code,field,'日期公式或计算结果不一致');}
      for(const c of updated)if(!Object.is(row.cells[c]?.v,row.values[c]))push(row.code,headers[c],'单元格与预览内容不一致');
    }
    validatingRow=null;
    for(const problem of analysis.issues.filter(i=>i.severity==='error'))push('','',problem.message);
    return errors;
  }
  return {REQUIRED_HEADERS,EDITABLE_HEADERS,FIELD_HEADERS,CLASS_FIELDS,prepare,enrich,validateResult,dateValue,dateFormulas,blankCell,validClassification,salesVariant,rowKey,modelMayBeBlank,afterSalesPart};
});
