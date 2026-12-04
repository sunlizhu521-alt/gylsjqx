(function(root, factory) {
  if (typeof module === 'object' && module.exports) module.exports = factory(require('./vendor/xlsx.full.min.js'), require('./vendor/jszip.min.js'));
  else root.KingdeePurchaseCore = factory(root.XLSX, root.JSZip);
})(typeof globalThis !== 'undefined' ? globalThis : this, function(X, Zip) {
  'use strict';
  const HEADERS = {
    orders: ['创建人','事业部','运营','采购组织','供应商','采购订单号','采购日期','物料编码','SKU','名称','采购数量','交付数量','未交付数量'],
    receipts: ['创建人','事业部','运营','采购组织','供应商','采购订单号','采购入库号','入库日期','物料编码','SKU','名称','仓库类型','仓库名称','采购入库数量','内部交易入库数量'],
    deliveries: ['创建人','事业部','运营','采购组织','供应商','采购订单号','入库单号','物料编码','SKU','名称','仓库类型','仓库名称','入库分类','采购日期','入库日期','约定交货日期','入库数量','逾期天数','交付判断','核对说明']
  };
  const FIELDS = {
    orders: {number:['单据编号','采购订单号'],date:['采购日期'],supplier:['供应商','供应商名称'],status:['单据状态'],closing:['关闭状态'],business:['业务关闭','业务关闭状态'],material:['物料编码'],name:['物料名称','名称'],department:['事业部'],operator:['运营'],creator:['创建人'],organization:['采购组织'],quantity:['采购数量'],delivered:['累计入库数量'],remaining:['剩余入库数量'],deadline:['交货日期'],sku:['SKU']},
    receipts: {type:['单据类型'],number:['单据编号','入库单号','采购入库号'],date:['入库日期'],supplier:['供应商','供应商名称'],status:['单据状态'],material:['物料编码'],name:['物料名称','名称'],quantity:['实收数量'],warehouse:['仓库','仓库名称'],order:['订单单号','采购订单号'],sku:['SKU']},
    division: {material:['正确物料编码','物料编码'],sku:['SKU']},
    warehouses: {warehouse:['金蝶名称','仓库名称'],type:['仓库类型']},
    products: {material:['物料编码'],line:['销售产品线']}
  };
  const PURCHASE_TYPES = new Set(['标准采购入库','委外入库单','工厂端内部交易采购入库单']);
  const DEFAULT_FULFILLMENT_CREATORS = Object.freeze(['操思敏','孙立柱','徐英','邢芳芳','李奇','陈燕','赵豪杰','胡婷婷','张忠博','陈晨','邱婷婷','耿梦杰','刘怡','罗亦周','邹迪','苏妮']);
  const DEFAULT_INTERNAL_SUPPLIERS = Object.freeze(['MATESIDE GLOBAL US INC.','杭州奇邦医疗器械有限公司','浙江迈德斯特医疗器械科技有限公司','杭州欧德佳医疗器械有限公司']);
  const norm = v => String(v ?? '').normalize('NFKC').replace(/\s+/g,'').toUpperCase();
  const filled = c => !!c && (c.f != null || c.v != null && String(c.v).trim() !== '');
  const key = values => JSON.stringify(values.map(norm));
  const totalLabel = v => /^(?:合计|总计|小计|总合计|数量合计|本页合计)$/.test(String(v ?? '').trim());
  const location = (filename, sheet, row) => `${filename} / ${sheet} 第 ${row + 1} 行`;

  function text(cell) {
    if (!cell || cell.v == null || cell.t === 'z') return '';
    if (cell.t === 'n' && /^0+$/.test(cell.z || '')) return X.SSF.format(cell.z, cell.v);
    return String(cell.v).trim();
  }
  function cellIssue(cell) {
    if (cell?.t === 'e') return '单元格或公式结果错误，请核实源文件';
    if (cell?.f != null && (cell.v == null || cell.t === 'z' || String(cell.v).trim() === '')) return '公式缺少有效计算结果，请在 WPS/Excel 重新计算并保存';
    return '';
  }
  function decimalKey(value) {
    const m = /^([+-]?)(\d*)(?:\.(\d*))?(?:e([+-]?\d+))?$/i.exec(String(value));
    if (!m) return '';
    let digits = (m[2]+(m[3] || '')).replace(/^0+/,'');
    if (!digits) return '0';
    const trailing = digits.length-digits.replace(/0+$/,'').length;
    digits = digits.slice(0,digits.length-trailing);
    return (m[1]==='-'?'-':'')+digits+'e'+(Number(m[4] || 0)-(m[3]?.length || 0)+trailing);
  }
  const precise = (value, original) => Number.isFinite(value) && (!Number.isInteger(value) || Number.isSafeInteger(value)) && decimalKey(value)===decimalKey(original);
  function quantity(cell, blankZero) {
    if (!filled(cell)) return blankZero ? 0 : null;
    if (cellIssue(cell) || cell.t === 'b' || cell.t === 'd' || cell.v instanceof Date || cell.t === 'n' && cell.z && X.SSF.is_date(cell.z)) return null;
    if (typeof cell.v === 'number') return precise(cell.v,cell.v) ? cell.v : null;
    const v = text(cell).normalize('NFKC');
    if (!/^[+-]?(?:\d+|\d{1,3}(?:,\d{3})+)(?:\.\d+)?(?:[eE][+-]?\d+)?$/.test(v)) return null;
    const original = v.replace(/,/g,''), number = Number(original);
    return precise(number,original) ? number : null;
  }
  function isoDate(y, m, d) {
    y = Number(y); m = Number(m); d = Number(d);
    if (y < 1900 || y > 9999 || m < 1 || m > 12 || d < 1 || d > 31) return '';
    const date = new Date(Date.UTC(y,m-1,d));
    return date.getUTCFullYear() === y && date.getUTCMonth() === m-1 && date.getUTCDate() === d ? `${y}-${String(m).padStart(2,'0')}-${String(d).padStart(2,'0')}` : '';
  }
  function dateValue(cell, date1904) {
    if (!filled(cell) || cellIssue(cell)) return '';
    if (cell.v instanceof Date || cell.t === 'd') {
      const date = new Date(cell.v);
      return Number.isNaN(date.getTime()) ? '' : isoDate(date.getUTCFullYear(),date.getUTCMonth()+1,date.getUTCDate());
    }
    if (cell.t === 'n' && typeof cell.v === 'number') {
      const p = X.SSF.parse_date_code(cell.v,{date1904});
      return p ? isoDate(p.y,p.m,p.d) : '';
    }
    const raw = text(cell).normalize('NFKC');
    const m = /^(\d{4})[年/.-](\d{1,2})[月/.-](\d{1,2})日?(?:(?:T|\s)\d{1,2}:\d{2}(?::\d{2}(?:\.\d+)?)?(?:Z|[+-]\d{2}:?\d{2})?)?$/.exec(raw);
    return m ? isoDate(m[1],m[2],m[3]) : '';
  }
  function findHeader(sheet, kind) {
    const fields = FIELDS[kind], rows = new Map(), dataRows = new Set();
    // Some Kingdee exports advertise A1 as their dimension despite containing thousands of rows.
    for (const address of Object.keys(sheet)) {
      if (!/^[A-Z]+[1-9]\d*$/.test(address) || !filled(sheet[address])) continue;
      const {r,c} = X.utils.decode_cell(address); dataRows.add(r);
      if (r > 39) continue;
      if (!rows.has(r)) rows.set(r,new Map());
      const labels = rows.get(r), label = norm(sheet[address].v);
      if (!labels.has(label)) labels.set(label,[]);
      labels.get(label).push(c);
    }
    let best = null;
    for (const [row,labels] of rows) {
      const columns = {}, duplicate = [], missing = [];
      for (const [field,aliases] of Object.entries(fields)) {
        const label = aliases.map(norm).find(v => labels.has(v)), cols = labels.get(label);
        columns[field] = cols?.[0] ?? null;
        if (cols?.length > 1) duplicate.push(aliases[0]);
        if (!cols && !(kind === 'orders' && ['sku','creator','organization'].includes(field))) missing.push(aliases[0]);
      }
      const score = Object.values(columns).filter(c => c != null).length;
      if (!best || score > best.score) best = {row,columns,duplicate,missing,score,dataRows};
    }
    return best;
  }
  function selectSheet(book, kind, filename) {
    if (!FIELDS[kind]) throw Error('未知来源类别：'+kind);
    if (!book?.SheetNames?.length || !book.Sheets) throw Error(filename+'：无有效工作表');
    let names = book.SheetNames;
    if (kind === 'division' && names.includes('产品线明细')) names = ['产品线明细'];
    const choices = names.map(name => ({name,header:findHeader(book.Sheets[name],kind)}));
    const valid = choices.filter(v => v.header && !v.header.missing.length);
    if (valid.length > 1) throw Error(filename+'：多张工作表符合表头（'+valid.map(v=>v.name).join('、')+'），请保留一张明确的数据表后上传');
    const chosen = valid[0] || choices.sort((a,b)=>(b.header?.score || 0)-(a.header?.score || 0))[0];
    if (!chosen?.header || chosen.header.missing.length) throw Error(filename+' / '+(chosen?.name || '')+'：缺少列 '+(chosen?.header?.missing || Object.values(FIELDS[kind]).map(v=>v[0])).join('、'));
    if (chosen.header.duplicate.length) throw Error(filename+' / '+chosen.name+'：重复表头 '+chosen.header.duplicate.join('、'));
    return chosen;
  }
  function readSource(book, kind, filename = '未命名文件.xlsx') {
    const {name,header} = selectSheet(book,kind,filename), sheet = book.Sheets[name];
    const result = {kind,filename,rows:[],errors:[],warnings:[]}, date1904 = !!book.Workbook?.WBProps?.date1904;
    if (kind === 'orders' && header.columns.creator == null) result.warnings.push(location(filename,name,header.row)+'：缺少“创建人”列，创建人筛选按“（空白）”处理；可补充来源列后重新上传');
    if (kind === 'orders' && header.columns.organization == null) result.warnings.push(location(filename,name,header.row)+'：缺少“采购组织”列，采购组织已留空；可补充来源列后重新上传');
    for (const r of [...header.dataRows].sort((a,b)=>a-b)) {
      if (r <= header.row) continue;
      const raw = {}, row = {source:location(filename,name,r)};
      for (const [field,c] of Object.entries(header.columns)) {
        raw[field] = c == null ? null : sheet[X.utils.encode_cell({r,c})]; row[field] = text(raw[field]);
      }
      if (!Object.values(raw).some(filled)) continue;
      if (Object.values(row).some(totalLabel) && ['number','material','order'].every(f=>!row[f] || totalLabel(row[f]))) continue;
      for (const [f,cell] of Object.entries(raw)) {
        const issue = cellIssue(cell);
        if (issue) result.errors.push(`${row.source} ${X.utils.encode_cell({r,c:header.columns[f]})}（${FIELDS[kind][f][0]}）：${issue}`);
      }
      for (const f of ['quantity','delivered','remaining'].filter(f=>f in raw)) {
        row[f] = quantity(raw[f],f === 'delivered' || f === 'remaining');
        if (row[f] == null && !cellIssue(raw[f])) result.errors.push(`${row.source}（${FIELDS[kind][f][0]}）：数量为空、异常或超出可精确表示范围，请核实源数值`);
      }
      for (const f of ['date','deadline'].filter(f=>f in raw)) {
        row[f] = dateValue(raw[f],date1904);
        if (!row[f] && header.columns[f] != null) result.warnings.push(`${row.source}：${FIELDS[kind][f][0]}为空或无法识别${text(raw[f]) ? '“'+text(raw[f])+'”' : ''}，请补充完整年月日${f==='date'?'；本行不能归入月份':''}`);
      }
      if (kind === 'orders' && (!['已关闭','未关闭'].includes(row.closing) || !['正常','业务关闭'].includes(row.business))) result.errors.push(row.source+'：关闭状态或业务关闭异常，请核实原表');
      if (kind === 'receipts' && !row.type) result.errors.push(row.source+'：单据类型为空，不能判断入库分类');
      if ((kind === 'orders' || kind === 'receipts') && (!row.material || !row.number || !row.supplier)) result.warnings.push(row.source+'：单据编号、物料编码或供应商缺失，保留数量但无法完整关联');
      result.rows.push(row);
    }
    return result;
  }

  async function readBook(bytes) {
    let input = bytes instanceof ArrayBuffer ? new Uint8Array(bytes) : bytes;
    if (input[0] === 0x50 && input[1] === 0x4b) {
      const zip = await Zip.loadAsync(input); let changed = false;
      for (const path of Object.keys(zip.files).filter(p=>/^xl\/worksheets\/[^/]+\.xml$/.test(p))) {
        const xml = await zip.file(path).async('string');
        const next = xml.replace(/<c\b([^>]*?)>([\s\S]*?)<\/c>/g,(cell,attrs,content)=>{
          if (!/<f(?:\s|>|\/)/.test(content) || /<v\b[^>]*>\s*[^<\s][\s\S]*?<\/v>/.test(content)) return cell;
          changed = true;
          return '<c'+attrs.replace(/\s+t="[^"]*"/,'')+' t="e">'+content.replace(/<v\b[^>]*(?:\/>|>[\s\S]*?<\/v>)/g,'')+'<v>#VALUE!</v></c>';
        });
        if (next !== xml) zip.file(path,next);
      }
      if (changed) input = await zip.generateAsync({type:'uint8array'});
    }
    return X.read(input,{type:'array',cellNF:true,cellFormula:true,cellDates:false,sheetStubs:true});
  }
  function index(rows, getKey) {
    const map = new Map();
    for (const row of rows) {
      const k = getKey(row); if (!k) continue;
      if (!map.has(k)) map.set(k,[]); map.get(k).push(row);
    }
    return map;
  }
  // Add decimal values without binary floating-point residue; never round source quantities.
  function add(total, value) {
    if (typeof value !== 'number' || !Number.isFinite(value)) return;
    const [base,exp='0'] = String(value).toLowerCase().split('e'), scale = (base.split('.')[1]?.length || 0)-Number(exp);
    let units = BigInt(base.replace('.','')), decimals = scale;
    if (decimals < 0) { units *= 10n ** BigInt(-decimals); decimals = 0; }
    if (decimals > total.scale) { total.units *= 10n ** BigInt(decimals-total.scale); total.scale = decimals; }
    total.units += units * 10n ** BigInt(total.scale-decimals);
  }
  const accumulator = () => ({units:0n,scale:0});
  function number(total, errors, label) {
    const exact = total.units.toString()+'e-'+total.scale, value = Number(exact);
    if (precise(value,exact)) return value;
    errors.push(label+'：汇总数量超出可精确表示范围，请核实来源数量，不能舍入导出');
    return null;
  }
  function group(map, identity, quantities) {
    // 创建人位于首列，按完整姓名区分，其他分组字段沿用原标准化规则。
    const k = JSON.stringify([identity[0],...identity.slice(1).map(norm)]);
    if (!map.has(k)) map.set(k,{identity,totals:quantities.map(accumulator)});
    quantities.forEach((value,i)=>add(map.get(k).totals[i],value));
  }
  const groupedRows = (map,errors,label) => [...map.values()].map(g=>[...g.identity,...g.totals.map(t=>number(t,errors,label+' '+g.identity.join(' / ')))]);
  function uniqueField(rows, field) {
    const map = new Map(rows.map(r=>[field==='creator' ? r[field] || '' : norm(r[field]),r[field]]));
    return map.size === 1 ? map.values().next().value : '';
  }
  function previousMonth(now = new Date()) {
    const parts = new Intl.DateTimeFormat('en-CA',{timeZone:'Asia/Shanghai',year:'numeric',month:'2-digit'}).formatToParts(now);
    const y = Number(parts.find(p=>p.type==='year').value), m = Number(parts.find(p=>p.type==='month').value);
    return `${m===1?y-1:y}-${String(m===1?12:m-1).padStart(2,'0')}`;
  }
  function selectedMonths(value) {
    const months = Array.isArray(value) ? value : [value];
    if (!months.length || months.some(month=>typeof month!=='string' || !/^[1-9]\d{3}-(?:0[1-9]|1[0-2])$/.test(month))) throw Error('请选择有效月份');
    return [...new Set(months)].sort();
  }
  function filename(value) {
    const months=selectedMonths(value),label=month=>month.slice(0,4)+'年'+month.slice(5)+'月';
    const period=months.length===1?label(months[0]):label(months[0])+'-'+label(months[months.length-1])+'（'+months.length+'个月）';
    return period+'金蝶采购订单和采购入库单.xlsx';
  }
  function selectedNames(options, key, label, legacyKey) {
    const values = Object.prototype.hasOwnProperty.call(options,key) ? options[key] : legacyKey && options[legacyKey] ? [options[legacyKey]] : null;
    if (values != null && (!Array.isArray(values) || values.some(value=>typeof value !== 'string'))) throw Error(label+'筛选须为名称数组或全部');
    return values == null ? null : new Set(values);
  }
  function build(sources, options = {}) {
    const months = selectedMonths(options.months ?? (options.month || previousMonth())), month = months[0], monthSet = new Set(months);
    const selectedOrderStatuses = selectedNames(options,'orderStatuses','采购单据状态','orderStatus');
    const selectedReceiptStatuses = selectedNames(options,'receiptStatuses','入库单据状态','receiptStatus');
    const selectedOrderCreators = selectedNames(options,'orderCreators','创建人');
    const selectedOrderCreatorGroups = selectedNames(options,'orderCreatorGroups','采购履约分类');
    const selectedSupplierGroups = selectedNames(options,'supplierGroups','供应商分类');
    const selectedProductGroups = selectedNames(options,'productGroups','商品分类');
    if (selectedProductGroups !== null && !sources.products?.rows) throw Error('请上传商品维度表后再筛选成品或配件');
    const internalSuppliers = options.internalSuppliers === undefined ? DEFAULT_INTERNAL_SUPPLIERS : options.internalSuppliers;
    if (!Array.isArray(internalSuppliers) || internalSuppliers.some(name=>typeof name !== 'string' || !name.trim())) throw Error('内部交易供应商名单须为非空名称数组');
    const internalSupplierNames = new Set(internalSuppliers.map(norm));
    const supplierGroup = row => !norm(row.supplier) ? '（空白）' : internalSupplierNames.has(norm(row.supplier)) ? '内部交易供应商' : '非内部交易供应商';
    const fulfillmentCreators = options.fulfillmentCreators === undefined ? DEFAULT_FULFILLMENT_CREATORS : options.fulfillmentCreators;
    if (!Array.isArray(fulfillmentCreators) || fulfillmentCreators.some(name=>typeof name !== 'string' || !name.trim())) throw Error('采购履约人员名单须为非空姓名数组');
    const fulfillmentNames = new Set(fulfillmentCreators.map(name=>name.trim()));
    const creatorGroup = row => !row.creator ? '（空白）' : fulfillmentNames.has(row.creator) ? '采购履约' : '非采购履约';
    if (options.warehouseTypes != null && (!Array.isArray(options.warehouseTypes) || options.warehouseTypes.some(type=>typeof type !== 'string'))) throw Error('仓库类型筛选须为名称数组或全部');
    const selectedWarehouseTypes = options.warehouseTypes == null ? null : new Set(options.warehouseTypes);
    const requiredKinds = ['division','orders','receipts','warehouses'];
    for (const kind of requiredKinds) if (!sources[kind]?.rows) throw Error('请上传全部四份文件');
    const kinds = [...requiredKinds,...(sources.products?.rows?['products']:[])];
    const orders = sources.orders.rows, receipts = sources.receipts.rows;
    const errors = kinds.flatMap(k=>sources[k].errors || []), warnings = kinds.flatMap(k=>sources[k].warnings || []);
    const warn = message => warnings.push(message);
    const oi = index(orders,o=>o.number && o.material && o.supplier ? key([o.number,o.material,o.supplier]) : '');
    const orderCandidates = r => r.order && r.material && r.supplier ? oi.get(key([r.order,r.material,r.supplier])) || [] : [];
    const receiptCreatorGroups = new Map(receipts.map(r=>{
      const groups = new Set(orderCandidates(r).map(creatorGroup));
      return [r,groups.size===1 ? groups.values().next().value : '待核对'];
    }));
    const di = index(sources.division.rows,r=>norm(r.material)), ri = index(receipts,r=>norm(r.material));
    const wi = index(sources.warehouses.rows,r=>norm(r.warehouse));
    const pi = index(sources.products?.rows || [],r=>norm(r.material)), productMatches = new Map();
    const productFor = row => {
      const material = norm(row.material);
      if (!productMatches.has(material)) {
        const candidates = material ? pi.get(material) || [] : [];
        const categories = new Set(candidates.map(r=>!norm(r.line)?'待核对':['健康办公','其他配件','其他/配件','售后配件'].includes(norm(r.line))?'配件':'成品'));
        const category = categories.size===1 ? [...categories][0] : '待核对';
        const reason = !material?'物料编码为空':!candidates.length?'商品维度未匹配到物料编码':categories.has('待核对')?'销售产品线为空':categories.size>1?'同一物料编码的销售产品线对应不同分类':'';
        productMatches.set(material,{category,reason,sources:candidates.map(r=>r.source)});
      }
      return productMatches.get(material);
    };
    const productWarnings = row => {
      if (!sources.products) return;
      const match=productFor(row);
      if(match.category==='待核对')warn(row.source+'：物料编码“'+(row.material||'空白')+'”商品分类待核对，'+match.reason+'；请补齐或核实商品维度的物料编码、销售产品线。'+(match.sources.length?' 维度来源：'+match.sources.join('；'):''));
    };
    const skuFor = (o) => {
      if (o.sku) return o.sku;
      const dim = (di.get(norm(o.material)) || []).filter(r=>r.sku);
      const candidates = dim.length ? dim : (ri.get(norm(o.material)) || []).filter(r=>r.sku);
      const value = uniqueField(candidates,'sku');
      if (!value) warn(o.source+'：SKU'+(candidates.length?'存在多个值':'未匹配到')+'，已留空；请核实采购分工明细的正确物料编码和SKU');
      return value;
    };
    const warehouseFor = r => {
      const candidates = wi.get(norm(r.warehouse)) || [], value = uniqueField(candidates,'type');
      if (!value) return candidates.length ? '仓库类型待核对' : '未匹配仓库';
      return value;
    };
    const filters = {
      orderStatuses:[...new Set(orders.map(r=>r.status || '（空白）'))],
      orderCreators:[...new Set(orders.filter(r=>selectedOrderCreatorGroups == null || selectedOrderCreatorGroups.has(creatorGroup(r))).map(r=>r.creator || '（空白）'))],
      orderCreatorGroups:['采购履约','非采购履约',...(orders.some(r=>!r.creator)?['（空白）']:[]),...([...receiptCreatorGroups.values()].includes('待核对')?['待核对']:[])],
      supplierGroups:['内部交易供应商','非内部交易供应商',...([...orders,...receipts].some(r=>!norm(r.supplier))?['（空白）']:[])],
      productGroups:sources.products?['成品','配件',...([...orders,...receipts].some(r=>productFor(r).category==='待核对')?['待核对']:[])]:[],
      receiptStatuses:[...new Set(receipts.map(r=>r.status || '（空白）'))],
      warehouseTypes:[...new Set(receipts.map(warehouseFor))]
    };
    const selectedOrders = orders.filter(r=>monthSet.has(r.date.slice(0,7)) && (selectedOrderStatuses == null || selectedOrderStatuses.has(r.status || '（空白）')) && (selectedOrderCreators == null || selectedOrderCreators.has(r.creator || '（空白）')) && (selectedOrderCreatorGroups == null || selectedOrderCreatorGroups.has(creatorGroup(r))) && (selectedSupplierGroups == null || selectedSupplierGroups.has(supplierGroup(r))) && (selectedProductGroups == null || selectedProductGroups.has(productFor(r).category)));
    const selectedReceipts = receipts.filter(r=>monthSet.has(r.date.slice(0,7)) && (selectedReceiptStatuses == null || selectedReceiptStatuses.has(r.status || '（空白）')) && (selectedWarehouseTypes == null || selectedWarehouseTypes.has(warehouseFor(r))) && (selectedOrderCreatorGroups == null || selectedOrderCreatorGroups.has(receiptCreatorGroups.get(r))) && (selectedSupplierGroups == null || selectedSupplierGroups.has(supplierGroup(r))) && (selectedProductGroups == null || selectedProductGroups.has(productFor(r).category)));
    const og = new Map(), rg = new Map(), deliveries = [];
    const totals = Object.fromEntries(['purchaseQty','deliveredQty','remainingQty','purchaseReceiptQty','internalReceiptQty','receiptQty'].map(k=>[k,accumulator()]));
    for (const o of selectedOrders) {
      productWarnings(o);
      const adjusted = o.closing==='已关闭' && o.business==='正常' ? o.delivered : o.quantity;
      const remaining = o.closing==='已关闭' ? 0 : o.remaining;
      group(og,[o.creator || '',o.department,o.operator,o.organization || '',o.supplier,o.number,o.date,o.material,skuFor(o),o.name],[adjusted,o.delivered,remaining]);
      add(totals.purchaseQty,adjusted); add(totals.deliveredQty,o.delivered); add(totals.remainingQty,remaining);
    }
    for (const r of selectedReceipts) {
      productWarnings(r);
      const candidates = orderCandidates(r);
      const notes = [], creator = uniqueField(candidates,'creator') || '', department = uniqueField(candidates,'department'), operator = uniqueField(candidates,'operator'), organization = uniqueField(candidates,'organization') || '';
      const warehouseType = warehouseFor(r);
      const purchaseDates = [...new Set(candidates.map(o=>o.date).filter(Boolean))].sort().join('\n');
      const deadlineDates = [...new Set(candidates.map(o=>o.deadline).filter(Boolean))].sort();
      const deadlines = deadlineDates.join('\n'), deadline = candidates.every(o=>o.deadline) ? deadlineDates.at(-1) : '';
      if (!candidates.length) notes.push('未找到采购订单号、物料编码、供应商一致的订单；请核实编号或补充采购订单文件');
      else {
        if (new Set(candidates.map(o=>o.creator || '')).size>1) notes.push('关联采购订单创建人不一致，已留空；请核实对应订单行的创建人');
        if (new Set(candidates.map(o=>norm(o.organization))).size>1) notes.push('关联采购订单采购组织不一致，已留空；请核实对应订单行的采购组织');
        if (receiptCreatorGroups.get(r)==='待核对') notes.push('关联采购订单创建人的采购履约分类不一致，分类待核对；请核实对应订单行或维护采购履约人员名单');
        if (new Set(candidates.map(o=>norm(o.department))).size>1) notes.push('采购订单事业部不一致，已留空；请核实对应订单行');
        if (new Set(candidates.map(o=>norm(o.operator))).size>1) notes.push('采购订单运营不一致，已留空；请核实对应订单行');
        if (!deadline) notes.push('采购订单交货日期缺失或无法识别，交付判断待核对；请补充对应订单行的完整交货日期');
      }
      if (warehouseType==='未匹配仓库' || warehouseType==='仓库类型待核对') notes.push(warehouseType+'“'+r.warehouse+'”；请补充或修正仓库列表');
      if (r.quantity != null && r.quantity<0) notes.push('入库数量为负，保留数量，实际交付时间待核对');
      let judgement = '待核对', late = '';
      if (deadline && r.date && r.quantity != null && r.quantity >= 0) {
        const days = Math.round((Date.parse(r.date+'T00:00:00Z')-Date.parse(deadline+'T00:00:00Z'))/86400000);
        late = Math.max(0,days); judgement = days>0?'逾期':'按期';
      }
      let sku = r.sku;
      if (!sku) sku = skuFor(r);
      const type = PURCHASE_TYPES.has(r.type)?'采购入库':'内部交易入库';
      const purchase = type==='采购入库' ? r.quantity : 0, internal = type==='内部交易入库' ? r.quantity : 0;
      group(rg,[creator,department,operator,organization,r.supplier,r.order,r.number,r.date,r.material,sku,r.name,warehouseType,r.warehouse],[purchase,internal]);
      add(totals.purchaseReceiptQty,purchase); add(totals.internalReceiptQty,internal); add(totals.receiptQty,r.quantity);
      let note = '';
      if (notes.length) {
        note = notes.map((v,i)=>`${i+1}、${v}`).join('\n')+'\n入库来源：'+r.source;
        if (candidates.length) note += '\n订单来源：'+candidates.map(o=>o.source).join('；');
        warn(note);
      }
      deliveries.push([creator,department,operator,organization,r.supplier,r.order,r.number,r.material,sku,r.name,warehouseType,r.warehouse,type,purchaseDates,r.date,deadlines,r.quantity,late,judgement,note]);
    }
    const orderRows = groupedRows(og,errors,'采购订单汇总'), receiptRows = groupedRows(rg,errors,'采购入库汇总');
    const stats = {orderCount:selectedOrders.length,receiptCount:selectedReceipts.length,...Object.fromEntries(Object.entries(totals).map(([k,v])=>[k,number(v,errors,k)]))};
    return {month,months,orders:{rows:orderRows},receipts:{rows:receiptRows},deliveries:{rows:deliveries},errors:[...new Set(errors)],warnings:[...new Set(warnings)],filters,stats};
  }
  return {HEADERS,DEFAULT_FULFILLMENT_CREATORS,DEFAULT_INTERNAL_SUPPLIERS,readBook,readSource,build,previousMonth,filename};
});
