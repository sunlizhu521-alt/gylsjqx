(function (root, factory) {
  if (typeof module === 'object' && module.exports) {
    module.exports = factory(require('./vendor/xlsx.full.min.js'));
  } else {
    root.UnregisteredBudgetCore = factory(root.XLSX);
  }
})(typeof globalThis !== 'undefined' ? globalThis : this, function (X) {
  'use strict';

  const FOLLOWERS = ['李奇', '徐英', '操思敏', '邢芳芳', '孙立柱'];
  const DEFAULT_FOLLOWER = '孙立柱';
  const SHEET_PREFIX = '已发货未登记到资金台账-';
  const OUTPUT_HEADERS = [
    '预估付款月份',
    '供应商名称',
    '付款主体',
    '对公付款0A流程号',
    '摘要',
    '申请付款金额',
    '账期',
    '已支付未支付',
    '备注',
    '分类',
    '跟单员',
    '是否已申请',
  ];
  const CATEGORY_ORDER = { '暂估应付': 1, '收料未入库': 2, '采购订单在途': 3 };
  const EXCLUDED_NET_SUPPLIERS = new Set(['试制中心网购']);

  function text(v) {
    if (v === null || v === undefined) return '';
    return String(v).trim();
  }

  function normSupplier(name) {
    return text(name)
      .normalize('NFKC')
      .replace(/\s+/g, '')
      .replace(/[（]/g, '(')
      .replace(/[）]/g, ')')
      .toUpperCase();
  }

  function normOrgKey(org) {
    const s = normSupplier(org);
    if (!s) return '';
    if (s.includes('迈德斯特')) return '迈德斯特';
    if (s.includes('国源')) return '国源';
    if (s.includes('瑞朗德')) return '瑞朗德';
    if (s.includes('VOCIC') || s.includes('新加坡')) return 'VOCIC';
    return s;
  }

  function parseNumber(v) {
    if (v === null || v === undefined || v === '') return null;
    if (typeof v === 'number') return Number.isFinite(v) ? v : null;
    const cleaned = String(v).replace(/[￥¥$,，\s]/g, '').replace(/\*+$/, '');
    if (!cleaned || cleaned === '/' || cleaned === '-') return null;
    const n = Number(cleaned);
    return Number.isFinite(n) ? n : null;
  }

  function toCents(n) {
    return Math.round(n * 100);
  }

  function fromCents(cents) {
    return Math.round(cents) / 100;
  }

  function pad2(n) {
    return String(n).padStart(2, '0');
  }

  function makeDateObj(year, month, day) {
    if (!year || !month || month < 1 || month > 12) return null;
    const d = day && day >= 1 && day <= 31 ? day : 1;
    return {
      year,
      month,
      day: d,
      hasDay: Boolean(day),
      ym: `${year}-${pad2(month)}`,
      iso: `${year}-${pad2(month)}-${pad2(d)}`,
      utcMs: Date.UTC(year, month - 1, d),
    };
  }

  function parseDate(v) {
    if (v === null || v === undefined || v === '') return null;
    if (v instanceof Date && !Number.isNaN(v.getTime())) {
      return makeDateObj(v.getFullYear(), v.getMonth() + 1, v.getDate());
    }
    if (typeof v === 'number' && Number.isFinite(v) && v > 20000 && v < 80000) {
      if (X && X.SSF && typeof X.SSF.parse_date_code === 'function') {
        const parsed = X.SSF.parse_date_code(v);
        if (parsed && parsed.y && parsed.m && parsed.d) {
          return makeDateObj(parsed.y, parsed.m, parsed.d);
        }
      }
      const d = new Date(Date.UTC(1899, 11, 30) + Math.round(v) * 86400000);
      return makeDateObj(d.getUTCFullYear(), d.getUTCMonth() + 1, d.getUTCDate());
    }
    const s = text(v).replace(/\*+$/, '').trim();
    if (!s || s === '/' || s === '-') return null;

    // YYYY/M/D or YYYY-M-D (optionally with time)
    let m = s.match(/^(\d{4})[\/\-](\d{1,2})[\/\-](\d{1,2})/);
    if (m) return makeDateObj(Number(m[1]), Number(m[2]), Number(m[3]));

    // YYYY年M月D日
    m = s.match(/^(\d{4})\s*年\s*(\d{1,2})\s*月\s*(\d{1,2})\s*日?/);
    if (m) return makeDateObj(Number(m[1]), Number(m[2]), Number(m[3]));

    // M/D/YYYY
    m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
    if (m) return makeDateObj(Number(m[3]), Number(m[1]), Number(m[2]));

    // YYYY年M月 or YYYY/M or YYYY-M
    m = s.match(/^(\d{4})\s*(?:年|[\/\-])\s*(\d{1,2})\s*月?$/);
    if (m) return makeDateObj(Number(m[1]), Number(m[2]), 0);

    return null;
  }

  function addMonths(year, month, delta) {
    const total = year * 12 + (month - 1) + delta;
    return { year: Math.floor(total / 12), month: (total % 12) + 1 };
  }

  function addDaysUTC(year, month, day, days) {
    const d = new Date(Date.UTC(year, month - 1, day) + days * 86400000);
    return makeDateObj(d.getUTCFullYear(), d.getUTCMonth() + 1, d.getUTCDate());
  }

  function isPrepaidTerm(term) {
    const t = normSupplier(term);
    if (!t) return false;
    return (
      t.includes('先款后货') ||
      (t.includes('预付100%') && t.includes('款到发货')) ||
      t === '现款'
    );
  }

  function calcEstPayMonth(refDate, supplier, term) {
    const baseYm = refDate.ym;
    const normSup = normSupplier(supplier);
    const termText = text(term);

    if (normSup.includes('浙江捷昌线性驱动科技') || /5\s*个月/.test(termText)) {
      const next = addMonths(refDate.year, refDate.month, 6);
      return {
        payYm: `${next.year}-${pad2(next.month)}`,
        ruleNote: `基准月${baseYm}+6个月（捷昌5个月账期月底付款）`,
      };
    }

    const nextM = addMonths(refDate.year, refDate.month, 1);
    const reconDate = makeDateObj(nextM.year, nextM.month, 15);

    let m = termText.match(/票到\s*(\d+)\s*个工作日/);
    if (m) {
      const calDays = Math.ceil((Number(m[1]) * 7) / 5);
      const payDate = addDaysUTC(reconDate.year, reconDate.month, 15, calDays);
      return {
        payYm: payDate.ym,
        ruleNote: `基准月${baseYm}，次月15日(${reconDate.iso})+${termText}≈${payDate.iso}`,
      };
    }

    m = termText.match(/票到\s*(\d+)\s*天/);
    if (m) {
      const days = Number(m[1]);
      const payDate = addDaysUTC(reconDate.year, reconDate.month, 15, days);
      return {
        payYm: payDate.ym,
        ruleNote: `基准月${baseYm}，次月15日(${reconDate.iso})+${termText}≈${payDate.iso}`,
      };
    }

    m = termText.match(/^(\d+)\s*天?$/);
    if (m) {
      const days = Number(m[1]);
      const payDate = addDaysUTC(reconDate.year, reconDate.month, 15, days);
      return {
        payYm: payDate.ym,
        ruleNote: `基准月${baseYm}，次月15日(${reconDate.iso})+${days}天≈${payDate.iso}`,
      };
    }

    return null;
  }

  function sheetToMatrix(sheet) {
    if (!sheet) return [];
    return X.utils.sheet_to_json(sheet, { header: 1, raw: true, defval: '' });
  }

  function findHeaderRow(rows, requiredGroups, maxScan = 10) {
    const limit = Math.min(rows.length, maxScan);
    for (let r = 0; r < limit; r++) {
      const cells = (rows[r] || []).map(c => text(c).replace(/\s+/g, ''));
      const matched = requiredGroups.every(group =>
        group.some(alias => cells.some(cell => cell === alias || cell.includes(alias)))
      );
      if (matched) return r;
    }
    return -1;
  }

  function buildColumnIndex(headerRow) {
    const clean = (headerRow || []).map(c => text(c).replace(/\s+/g, ''));
    return function col(aliases) {
      for (const alias of aliases) {
        const exact = clean.findIndex(c => c === alias);
        if (exact >= 0) return exact;
      }
      for (const alias of aliases) {
        const partial = clean.findIndex(c => c && c.includes(alias));
        if (partial >= 0) return partial;
      }
      return -1;
    };
  }

  function isTotalRow(row) {
    for (let i = 0; i < Math.min(row.length, 4); i++) {
      const s = text(row[i]);
      if (s === '合计' || s === '总计' || s === '小计') return true;
    }
    return false;
  }

  // ============================================================
  // 1. 解析供应商账期表（Dim-对公付款银行账号）
  // ============================================================
  function parseTermsWorkbook(workbook) {
    if (!workbook || !workbook.SheetNames || !workbook.SheetNames.length) {
      throw new Error('供应商账期表为空或格式无效');
    }
    let chosenSheet = null;
    let headerIdx = -1;
    let rows = [];
    for (const name of workbook.SheetNames) {
      const mat = sheetToMatrix(workbook.Sheets[name]);
      const idx = findHeaderRow(mat, [['供应商全称', '供应商名称', '供应商'], ['账期']]);
      if (idx >= 0) {
        chosenSheet = name;
        headerIdx = idx;
        rows = mat;
        break;
      }
    }
    if (headerIdx < 0) {
      throw new Error('供应商账期表未找到「供应商全称/供应商」和「账期」列');
    }
    const col = buildColumnIndex(rows[headerIdx]);
    const supCol = col(['供应商全称', '供应商名称', '供应商']);
    const termCol = col(['账期']);
    const map = {};
    let totalRows = 0;
    let filledTerms = 0;

    for (let r = headerIdx + 1; r < rows.length; r++) {
      const row = rows[r] || [];
      if (isTotalRow(row)) continue;
      const rawName = text(row[supCol]);
      if (!rawName) continue;
      totalRows++;
      const key = normSupplier(rawName);
      const term = text(row[termCol]);
      if (!map[key]) {
        map[key] = { rawName, term };
        if (term) filledTerms++;
      } else if (!map[key].term && term) {
        map[key].term = term;
        filledTerms++;
      }
    }

    return {
      sheetName: chosenSheet,
      totalRows,
      uniqueSuppliers: Object.keys(map).length,
      filledTerms,
      map,
    };
  }

  // ============================================================
  // 2. 解析应付单（暂估应付）
  // ============================================================
  function parseApWorkbook(workbook) {
    if (!workbook || !workbook.SheetNames || !workbook.SheetNames.length) {
      throw new Error('应付单文件为空或格式无效');
    }
    let headerIdx = -1;
    let rows = [];
    let sheetName = '';
    for (const name of workbook.SheetNames) {
      const mat = sheetToMatrix(workbook.Sheets[name]);
      const idx = findHeaderRow(mat, [['业务日期'], ['供应商', '供应商名称'], ['价税合计']]);
      if (idx >= 0) {
        sheetName = name;
        headerIdx = idx;
        rows = mat;
        break;
      }
    }
    if (headerIdx < 0) {
      throw new Error('应付单未找到必需列：业务日期、供应商、价税合计');
    }
    const col = buildColumnIndex(rows[headerIdx]);
    const cDate = col(['业务日期']);
    const cDoc = col(['单据编号']);
    const cStatus = col(['单据状态']);
    const cCreator = col(['创建人']);
    const cOrg = col(['采购组织', '付款主体']);
    const cSup = col(['供应商', '供应商名称']);
    const cMatCode = col(['物料编码']);
    const cMatName = col(['物料名称']);
    const cAmt = col(['价税合计']);
    const cGift = col(['是否赠品']);

    const records = [];
    let rawTotalCents = 0;
    for (let r = headerIdx + 1; r < rows.length; r++) {
      const row = rows[r] || [];
      if (isTotalRow(row)) continue;
      const supplier = text(row[cSup]);
      const dateObj = parseDate(row[cDate]);
      if (!supplier && !dateObj) continue;
      const amount = parseNumber(row[cAmt]);
      const amtCents = amount === null ? 0 : toCents(amount);
      rawTotalCents += amtCents;
      records.push({
        rowNo: r + 1,
        bizDate: dateObj,
        bizDateText: text(row[cDate]),
        docNo: cDoc >= 0 ? text(row[cDoc]) : '',
        status: cStatus >= 0 ? text(row[cStatus]) : '',
        creator: cCreator >= 0 ? text(row[cCreator]) : '',
        org: cOrg >= 0 ? text(row[cOrg]) : '',
        supplier,
        matCode: cMatCode >= 0 ? text(row[cMatCode]) : '',
        matName: cMatName >= 0 ? text(row[cMatName]) : '',
        amountCents: amtCents,
        isGift: cGift >= 0 ? text(row[cGift]) === '是' : false,
      });
    }

    return { sheetName, records, rawTotalCents };
  }

  // ============================================================
  // 3. 解析收料通知单（已发货未入库）
  // ============================================================
  function parseRecvWorkbook(workbook) {
    if (!workbook || !workbook.SheetNames || !workbook.SheetNames.length) {
      throw new Error('收料通知单文件为空或格式无效');
    }
    let headerIdx = -1;
    let rows = [];
    let sheetName = '';
    for (const name of workbook.SheetNames) {
      const mat = sheetToMatrix(workbook.Sheets[name]);
      const idx = findHeaderRow(mat, [['收料日期'], ['供应商', '供应商名称'], ['价税合计']]);
      if (idx >= 0) {
        sheetName = name;
        headerIdx = idx;
        rows = mat;
        break;
      }
    }
    if (headerIdx < 0) {
      throw new Error('收料通知单未找到必需列：收料日期、供应商、价税合计');
    }
    const col = buildColumnIndex(rows[headerIdx]);
    const cDoc = col(['单据编号']);
    const cDate = col(['收料日期']);
    const cSup = col(['供应商', '供应商名称']);
    const cOrg = col(['收料组织', '采购组织', '付款主体']);
    const cStatus = col(['单据状态']);
    const cMatCode = col(['物料编码']);
    const cMatName = col(['物料名称']);
    const cQty = col(['交货数量', '收料数量']);
    const cPoNo = col(['订单单号', '采购订单号']);
    const cInQty = col(['入库数量', '累计入库数量']);
    const cAmt = col(['价税合计']);

    const records = [];
    let rawTotalCents = 0;
    for (let r = headerIdx + 1; r < rows.length; r++) {
      const row = rows[r] || [];
      if (isTotalRow(row)) continue;
      const supplier = text(row[cSup]);
      const dateObj = parseDate(row[cDate]);
      if (!supplier && !dateObj) continue;
      const amount = parseNumber(row[cAmt]);
      const amtCents = amount === null ? 0 : toCents(amount);
      rawTotalCents += amtCents;
      const qty = cQty >= 0 ? (parseNumber(row[cQty]) || 0) : 0;
      const inQty = cInQty >= 0 ? (parseNumber(row[cInQty]) || 0) : 0;
      records.push({
        rowNo: r + 1,
        docNo: cDoc >= 0 ? text(row[cDoc]) : '',
        recvDate: dateObj,
        recvDateText: text(row[cDate]),
        supplier,
        org: cOrg >= 0 ? text(row[cOrg]) : '',
        status: cStatus >= 0 ? text(row[cStatus]) : '',
        matCode: cMatCode >= 0 ? text(row[cMatCode]) : '',
        matName: cMatName >= 0 ? text(row[cMatName]) : '',
        qty,
        inQty,
        poNo: cPoNo >= 0 ? text(row[cPoNo]) : '',
        amountCents: amtCents,
      });
    }

    return { sheetName, records, rawTotalCents };
  }

  // ============================================================
  // 4. 解析采购订单（在途未收料，需含价税合计或含税单价）
  // ============================================================
  function parsePoWorkbook(workbook) {
    if (!workbook || !workbook.SheetNames || !workbook.SheetNames.length) {
      throw new Error('采购订单文件为空或格式无效');
    }
    let headerIdx = -1;
    let rows = [];
    let sheetName = '';
    for (const name of workbook.SheetNames) {
      const mat = sheetToMatrix(workbook.Sheets[name]);
      const idx = findHeaderRow(mat, [
        ['交货日期'],
        ['供应商', '供应商名称'],
        ['采购数量'],
        ['剩余收料数量'],
      ]);
      if (idx >= 0) {
        sheetName = name;
        headerIdx = idx;
        rows = mat;
        break;
      }
    }
    if (headerIdx < 0) {
      throw new Error('采购订单未找到必需列：交货日期、供应商、采购数量、剩余收料数量');
    }
    const col = buildColumnIndex(rows[headerIdx]);
    const cOrderDate = col(['采购日期']);
    const cDoc = col(['单据编号']);
    const cSup = col(['供应商', '供应商名称']);
    const cMatCode = col(['物料编码']);
    const cMatName = col(['物料名称']);
    const cDeliv = col(['交货日期']);
    const cOrderQty = col(['采购数量']);
    const cRecvdQty = col(['累计收料数量']);
    const cRemainRecvQty = col(['剩余收料数量']);
    const cOrg = col(['采购组织', '付款主体']);
    const cGift = col(['是否赠品']);
    const cAmt = col(['价税合计']);
    const cPrice = col(['含税单价']);

    if (cAmt < 0 && cPrice < 0) {
      throw new Error('采购订单缺少「价税合计」或「含税单价」列，请导出带价格的采购订单');
    }

    const records = [];
    let rawTotalCents = 0;
    for (let r = headerIdx + 1; r < rows.length; r++) {
      const row = rows[r] || [];
      if (isTotalRow(row)) continue;
      const supplier = text(row[cSup]);
      const delivDate = parseDate(row[cDeliv]);
      if (!supplier && !delivDate) continue;
      const orderQty = parseNumber(row[cOrderQty]) || 0;
      const remainRecvQty = parseNumber(row[cRemainRecvQty]) || 0;
      const recvdQty = cRecvdQty >= 0 ? (parseNumber(row[cRecvdQty]) || 0) : Math.max(0, orderQty - remainRecvQty);
      const isGift = cGift >= 0 ? text(row[cGift]) === '是' : false;

      let fullAmt = cAmt >= 0 ? parseNumber(row[cAmt]) : null;
      if (fullAmt === null && cPrice >= 0) {
        const unitPrice = parseNumber(row[cPrice]);
        if (unitPrice !== null) fullAmt = unitPrice * orderQty;
      }
      const fullAmtCents = fullAmt === null ? 0 : toCents(fullAmt);
      rawTotalCents += fullAmtCents;

      records.push({
        rowNo: r + 1,
        orderDate: cOrderDate >= 0 ? parseDate(row[cOrderDate]) : null,
        docNo: cDoc >= 0 ? text(row[cDoc]) : '',
        supplier,
        matCode: cMatCode >= 0 ? text(row[cMatCode]) : '',
        matName: cMatName >= 0 ? text(row[cMatName]) : '',
        deliveryDate: delivDate,
        deliveryDateText: text(row[cDeliv]),
        orderQty,
        recvdQty,
        remainRecvQty,
        org: cOrg >= 0 ? text(row[cOrg]) : '',
        isGift,
        hasPrice: fullAmt !== null || isGift,
        fullAmtCents,
      });
    }

    return { sheetName, records, rawTotalCents };
  }

  // ============================================================
  // 5. 解析采购付款台账（扫描可见的「对账明细-*」工作表）
  // ============================================================
  function extractApNos(str) {
    const found = text(str).toUpperCase().match(/AP\d{5,}/g);
    return found ? [...new Set(found)] : [];
  }

  function extractOaDate(oaNo) {
    const m = text(oaNo).toUpperCase().match(/DGFK(\d{4})(\d{2})(\d{2})/);
    if (!m) return null;
    return makeDateObj(Number(m[1]), Number(m[2]), Number(m[3]));
  }

  function extractSubAmounts(summary) {
    // 提取摘要中明确写出的分项货款金额，如“成品货款577500元+售后件和运费107”
    const s = text(summary);
    if (!s) return [];
    const results = [];
    const re = /(?:成品货款|货款)[：:￥¥]?\s*(\d+(?:\.\d{1,2})?)/g;
    let m;
    while ((m = re.exec(s)) !== null) {
      const n = Number(m[1]);
      if (Number.isFinite(n) && n >= 100) results.push(toCents(n));
    }
    return [...new Set(results)];
  }

  function extractSummaryTargetMonths(summary, refYear) {
    const s = text(summary);
    if (!s) return [];
    const months = [];
    // 形如 2026年11月货款 / 2026.11月货款 / 11月货款
    let m;
    const reFull = /(20\d{2})[年\.\/\-](\d{1,2})月?/g;
    while ((m = reFull.exec(s)) !== null) {
      months.push(`${Number(m[1])}-${pad2(Number(m[2]))}`);
    }
    if (!months.length && refYear) {
      const reShort = /(?:^|[^\d])(\d{1,2})\s*月(?:货款|成品)/g;
      while ((m = reShort.exec(s)) !== null) {
        const mon = Number(m[1]);
        if (mon >= 1 && mon <= 12) months.push(`${refYear}-${pad2(mon)}`);
      }
    }
    return [...new Set(months)];
  }

  function parseLedgerWorkbook(workbook) {
    if (!workbook || !workbook.SheetNames || !workbook.SheetNames.length) {
      throw new Error('采购付款台账文件为空或格式无效');
    }
    const hiddenSheets = new Set();
    const sheetMeta = workbook.Workbook && workbook.Workbook.Sheets;
    if (Array.isArray(sheetMeta)) {
      sheetMeta.forEach((meta, i) => {
        if (meta && meta.Hidden && meta.Hidden !== 0) {
          hiddenSheets.add(workbook.SheetNames[i]);
        }
      });
    }

    const detailSheets = workbook.SheetNames.filter(
      name => !hiddenSheets.has(name) && name.includes('对账明细')
    );
    const targetSheets = detailSheets.length
      ? detailSheets
      : workbook.SheetNames.filter(name => !hiddenSheets.has(name));

    const records = [];
    for (const sheetName of targetSheets) {
      const mat = sheetToMatrix(workbook.Sheets[sheetName]);
      const headerIdx = findHeaderRow(
        mat,
        [['供应商名称', '供应商'], ['申请付款金额', '开票金额']],
        6
      );
      if (headerIdx < 0) continue;
      const col = buildColumnIndex(mat[headerIdx]);
      const cMonth = col(['月份', '所属月份']);
      const cSup = col(['供应商名称', '供应商']);
      const cOrg = col(['付款主体']);
      const cOaDate = col(['0A申请时间', 'OA申请时间', '提交时间']);
      const cOaNo = col(['对公付款0A流程号', '对公付款OA流程号']);
      const cInvDate = col(['开票时间', '对账时间']);
      const cInvAmt = col(['开票金额']);
      const cSummary = col(['摘要']);
      const cApplyAmt = col(['申请付款金额']);
      const cDueDate = col(['应付时间', '应付款时间']);
      const cApNo = col(['单据号【财务应付单】', '财务应付单', '单据号']);
      const cSettled = col(['是否结清']);

      for (let r = headerIdx + 1; r < mat.length; r++) {
        const row = mat[r] || [];
        if (isTotalRow(row)) continue;
        const supplier = text(row[cSup]);
        if (!supplier) continue;

        const applyAmt = cApplyAmt >= 0 ? parseNumber(row[cApplyAmt]) : null;
        const invAmt = cInvAmt >= 0 ? parseNumber(row[cInvAmt]) : null;
        const amt = applyAmt !== null ? applyAmt : invAmt;
        const amountCents = amt === null ? 0 : toCents(amt);
        const apNos = cApNo >= 0 ? extractApNos(row[cApNo]) : [];
        if (!amountCents && !apNos.length) continue;

        const monthDate = cMonth >= 0 ? parseDate(row[cMonth]) : null;
        const oaNo = cOaNo >= 0 ? text(row[cOaNo]) : '';
        const oaDate = (cOaDate >= 0 ? parseDate(row[cOaDate]) : null) || extractOaDate(oaNo);
        const invDate = cInvDate >= 0 ? parseDate(row[cInvDate]) : null;
        const dueDate = cDueDate >= 0 ? parseDate(row[cDueDate]) : null;
        const summary = cSummary >= 0 ? text(row[cSummary]) : '';
        const settledText = cSettled >= 0 ? text(row[cSettled]) : '';
        const isSettled = settledText === '是' || settledText.includes('结清');

        // 确定台账业务登记锚点日期（用于防止 8 月已结清老单误撞 12 月新单）
        const anchorCandidates = [oaDate, monthDate, invDate].filter(Boolean);
        // 如果对账/开票日期明显写错年份（比如 12/19 登记 12 月货款但对账时间误填 2026年1月12日），优先取 monthDate 或 oaDate
        const anchorDate = oaDate || monthDate || invDate || dueDate;
        const refYear = (anchorDate && anchorDate.year) || (dueDate && dueDate.year) || 0;

        records.push({
          id: `${sheetName}#${r + 1}`,
          sheetName,
          rowNo: r + 1,
          supplier,
          supplierKey: normSupplier(supplier),
          org: cOrg >= 0 ? text(row[cOrg]) : '',
          orgKey: cOrg >= 0 ? normOrgKey(row[cOrg]) : '',
          oaNo,
          monthDate,
          oaDate,
          invDate,
          dueDate,
          anchorDate,
          summary,
          summaryTargetMonths: extractSummaryTargetMonths(summary, refYear),
          amountCents,
          subAmountCents: extractSubAmounts(summary),
          apNos,
          isSettled,
        });
      }
    }

    return {
      sheetNames: targetSheets,
      recordCount: records.length,
      records,
    };
  }

  // ============================================================
  // 6. 台账交叉去重核心逻辑
  // ============================================================
  function monthIndex(ym) {
    const [y, m] = ym.split('-').map(Number);
    return y * 12 + m;
  }

  function isTemporalMatchAllowed(ledgerRec, docGroup) {
    const docDate = docGroup.refDate;
    if (!docDate) return true;

    // 若台账行已结清，且台账的 OA/登记锚点或应付时间明显早于源单日期（超过 45 天），必为历史老单，禁止误删新单
    if (ledgerRec.isSettled) {
      if (ledgerRec.oaDate && docDate.utcMs - ledgerRec.oaDate.utcMs > 45 * 86400000) {
        return false;
      }
      if (ledgerRec.dueDate && docDate.utcMs - ledgerRec.dueDate.utcMs > 45 * 86400000) {
        return false;
      }
    }

    // 通用防误删：若台账的登记/月份锚点比源单基准月早超过 2 个月，视为历史旧账，不匹配后续新单
    if (ledgerRec.anchorDate) {
      const diffMonths = monthIndex(docDate.ym) - monthIndex(ledgerRec.anchorDate.ym);
      if (diffMonths > 2) return false;
      // 源单为在途采购订单时，若台账日期早于下单日且差超过 30 天，也不匹配
      if (docGroup.category === '采购订单在途' && docGroup.orderDate) {
        if (docGroup.orderDate.utcMs - ledgerRec.anchorDate.utcMs > 30 * 86400000) {
          return false;
        }
      }
    }

    return true;
  }

  function findLedgerMatches(candidates, ledgerParsed) {
    if (!ledgerParsed || !ledgerParsed.records.length) {
      return { matchedDocKeys: new Map(), details: [] };
    }

    // 把候选明细先按「单据粒度」聚合成单据对象（暂存按行独立）
    const docMap = new Map();
    for (const item of candidates) {
      const key = `${item.category}|${item.docKey}`;
      if (!docMap.has(key)) {
        docMap.set(key, {
          key,
          category: item.category,
          docNo: item.docNo,
          rawDocNo: item.rawDocNo,
          supplier: item.supplier,
          supplierKey: normSupplier(item.supplier),
          org: item.org,
          orgKey: normOrgKey(item.org),
          refDate: item.refDate,
          orderDate: item.orderDate || null,
          amountCents: 0,
          items: [],
        });
      }
      const g = docMap.get(key);
      g.amountCents += item.amountCents;
      g.items.push(item);
    }

    const docGroups = [...docMap.values()];
    const matchedDocKeys = new Map(); // docKey -> { reason, ledgerId }
    const consumedLedgerIds = new Set();
    const details = [];

    // 第 1 级：按财务应付单号（AP 编号）精确匹配
    const apIndex = new Map();
    for (const rec of ledgerParsed.records) {
      for (const ap of rec.apNos) {
        if (!apIndex.has(ap)) apIndex.set(ap, rec);
      }
    }
    for (const g of docGroups) {
      if (g.category === '暂估应付' && g.rawDocNo && apIndex.has(g.rawDocNo.toUpperCase())) {
        const rec = apIndex.get(g.rawDocNo.toUpperCase());
        const reason = `已在《${rec.sheetName}》行${rec.rowNo}登记（AP单号${g.rawDocNo}精确命中）`;
        matchedDocKeys.set(g.key, { reason, ledgerId: rec.id });
        consumedLedgerIds.add(rec.id);
        details.push({
          ledgerSheet: rec.sheetName,
          ledgerRow: rec.rowNo,
          supplier: g.supplier,
          docNo: g.docNo,
          category: g.category,
          amountCents: g.amountCents,
          reason,
        });
      }
    }

    // 第 2 级：按同供应商 + 主体一致 + 时间合理 + 金额/子集和精确匹配（1~3 张单据）
    for (const rec of ledgerParsed.records) {
      if (consumedLedgerIds.has(rec.id)) continue;

      const targetAmounts = [];
      if (rec.amountCents > 0) targetAmounts.push(rec.amountCents);
      for (const sub of rec.subAmountCents) {
        if (!targetAmounts.includes(sub)) targetAmounts.push(sub);
      }
      if (!targetAmounts.length) continue;

      const pool = docGroups.filter(g => {
        if (matchedDocKeys.has(g.key)) return false;
        if (g.supplierKey !== rec.supplierKey) return false;
        if (rec.orgKey && g.orgKey && rec.orgKey !== g.orgKey) return false;
        if (!isTemporalMatchAllowed(rec, g)) return false;
        return true;
      });
      if (!pool.length) continue;

      // 优先顺序：若台账摘要写明了“N月货款”，优先取对应基准月单据；同时优先已入库暂估应付 / 收料未入库，其次采购订单
      const scoreCombo = combo => {
        let score = 0;
        if (rec.summaryTargetMonths.length) {
          const allMatchMonth = combo.every(g => rec.summaryTargetMonths.includes(g.refDate.ym));
          if (allMatchMonth) score += 1000;
        }
        // 已入库/已收料优先于尚未收料的采购订单
        if (combo.every(g => g.category !== '采购订单在途')) score += 200;
        // 越少张单据组合越优先（1张 > 2张 > 3张）
        score -= combo.length * 10;
        // 与台账锚点日期越近越优先
        if (rec.anchorDate) {
          const avgGap =
            combo.reduce((s, g) => s + Math.abs(g.refDate.utcMs - rec.anchorDate.utcMs), 0) /
            combo.length /
            86400000;
          score -= Math.min(avgGap, 300) * 0.1;
        }
        return score;
      };

      let bestCombo = null;
      let bestTarget = 0;
      let bestScore = -Infinity;

      for (const target of targetAmounts) {
        const maxK = Math.min(3, pool.length);
        for (let k = 1; k <= maxK; k++) {
          const stack = [];
          const dfs = (start, sum) => {
            if (stack.length === k) {
              if (sum === target) {
                const sc = scoreCombo(stack);
                if (sc > bestScore) {
                  bestScore = sc;
                  bestCombo = [...stack];
                  bestTarget = target;
                }
              }
              return;
            }
            for (let i = start; i <= pool.length - (k - stack.length); i++) {
              stack.push(pool[i]);
              dfs(i + 1, sum + pool[i].amountCents);
              stack.pop();
            }
          };
          dfs(0, 0);
        }
      }

      if (bestCombo) {
        consumedLedgerIds.add(rec.id);
        const comboDesc =
          bestCombo.length > 1
            ? `组合金额${fromCents(bestTarget)}（${bestCombo.map(g => g.docNo).join('+')}）`
            : `金额${fromCents(bestTarget)}`;
        const reason = `已在《${rec.sheetName}》行${rec.rowNo}登记（${rec.summary || '已对账开票'}，${comboDesc}命中）`;
        for (const g of bestCombo) {
          matchedDocKeys.set(g.key, { reason, ledgerId: rec.id });
          details.push({
            ledgerSheet: rec.sheetName,
            ledgerRow: rec.rowNo,
            supplier: g.supplier,
            docNo: g.docNo,
            category: g.category,
            amountCents: g.amountCents,
            reason,
          });
        }
      }
    }

    return { matchedDocKeys, details };
  }

  // ============================================================
  // 7. 主计算入口：三表合并 + 防重 + 账期推算 + 台账去重 + 汇总
  // ============================================================
  function buildBudget(input) {
    const follower = FOLLOWERS.includes(input.follower) ? input.follower : DEFAULT_FOLLOWER;
    const termsParsed = input.terms;
    const apParsed = input.ap || null;
    const recvParsed = input.recv || null;
    const poParsed = input.po || null;
    const ledgerParsed = input.ledger || null;

    if (!termsParsed || !termsParsed.map) {
      throw new Error('请先上传供应商账期表（Dim-对公付款银行账号）');
    }
    if (!apParsed && !recvParsed && !poParsed) {
      throw new Error('请至少上传应付单、收料通知单或采购订单中的一份业务表');
    }

    const errors = [];
    const warnings = [];
    const missingTermSuppliers = new Set();
    const excludedRows = [];
    const candidates = [];

    const addExcluded = (stage, supplier, docNo, refDateText, amountCents, reason) => {
      excludedRows.push({
        stage,
        supplier,
        docNo,
        refDateText,
        amountCents,
        amount: fromCents(amountCents),
        reason,
      });
    };

    const lookupTerm = supplier => {
      const entry = termsParsed.map[normSupplier(supplier)];
      return entry ? entry.term : '';
    };

    // 7.1 应付单
    if (apParsed) {
      for (const r of apParsed.records) {
        if (r.isGift) {
          addExcluded('暂估应付', r.supplier, r.docNo || `行${r.rowNo}`, r.bizDateText, r.amountCents, '应付单-赠品剔除');
          continue;
        }
        if (EXCLUDED_NET_SUPPLIERS.has(r.supplier)) {
          addExcluded('暂估应付', r.supplier, r.docNo || `行${r.rowNo}`, r.bizDateText, r.amountCents, '应付单-试制中心网购（无对公账期）');
          continue;
        }
        const term = lookupTerm(r.supplier);
        if (isPrepaidTerm(term)) {
          addExcluded('暂估应付', r.supplier, r.docNo || `行${r.rowNo}`, r.bizDateText, r.amountCents, `应付单-${term}（剔除）`);
          continue;
        }
        if (!r.bizDate) {
          errors.push(`应付单第 ${r.rowNo} 行（${r.supplier}）业务日期无效：${r.bizDateText || '空白'}`);
          continue;
        }
        if (!term) {
          missingTermSuppliers.add(r.supplier);
          continue;
        }
        const calc = calcEstPayMonth(r.bizDate, r.supplier, term);
        if (!calc) {
          errors.push(`供应商「${r.supplier}」账期「${term}」无法自动推算付款月份，请核对账期表`);
          continue;
        }
        const docLabel = r.docNo || `暂存(行${r.rowNo})`;
        candidates.push({
          category: '暂估应付',
          docKey: docLabel,
          docNo: docLabel,
          rawDocNo: r.docNo,
          supplier: r.supplier,
          org: r.org,
          refDate: r.bizDate,
          term,
          payYm: calc.payYm,
          ruleNote: calc.ruleNote,
          amountCents: r.amountCents,
          extraNote: r.status === '暂存' ? '含暂存' : r.amountCents < 0 ? '含红字冲减' : '',
        });
      }
    }

    // 7.2 收料通知单
    if (recvParsed) {
      for (const r of recvParsed.records) {
        if (r.status === '重新审核') {
          addExcluded('收料未入库', r.supplier, r.docNo || `行${r.rowNo}`, r.recvDateText, r.amountCents, '收料单-重新审核状态剔除');
          continue;
        }
        const term = lookupTerm(r.supplier);
        if (isPrepaidTerm(term)) {
          addExcluded('收料未入库', r.supplier, r.docNo || `行${r.rowNo}`, r.recvDateText, r.amountCents, `收料单-${term}（剔除）`);
          continue;
        }
        // 若收料单已有部分/全部入库，只计未入库比例
        let remainCents = r.amountCents;
        if (r.qty > 0 && r.inQty > 0) {
          const remainQty = Math.max(0, r.qty - r.inQty);
          remainCents = Math.round((r.amountCents * remainQty) / r.qty);
          const deducted = r.amountCents - remainCents;
          if (deducted > 0) {
            addExcluded('收料未入库', r.supplier, r.docNo, r.recvDateText, deducted, '收料单-已入库数量扣减（防重）');
          }
          if (remainCents === 0) continue;
        }
        if (!r.recvDate) {
          errors.push(`收料通知单第 ${r.rowNo} 行（${r.supplier}）收料日期无效：${r.recvDateText || '空白'}`);
          continue;
        }
        if (!term) {
          missingTermSuppliers.add(r.supplier);
          continue;
        }
        const calc = calcEstPayMonth(r.recvDate, r.supplier, term);
        if (!calc) {
          errors.push(`供应商「${r.supplier}」账期「${term}」无法自动推算付款月份，请核对账期表`);
          continue;
        }
        const docLabel = r.poNo ? `${r.docNo}(${r.poNo})` : r.docNo || `行${r.rowNo}`;
        candidates.push({
          category: '收料未入库',
          docKey: r.docNo || `行${r.rowNo}`,
          docNo: docLabel,
          rawDocNo: r.docNo,
          supplier: r.supplier,
          org: r.org,
          refDate: r.recvDate,
          term,
          payYm: calc.payYm,
          ruleNote: calc.ruleNote,
          amountCents: remainCents,
          extraNote: '',
        });
      }
    }

    // 7.3 采购订单（按剩余收料数量折算）
    if (poParsed) {
      for (const r of poParsed.records) {
        if (r.isGift) {
          addExcluded('采购订单在途', r.supplier, r.docNo || `行${r.rowNo}`, r.deliveryDateText, r.fullAmtCents, '采购订单-赠品剔除');
          continue;
        }
        const term = lookupTerm(r.supplier);
        if (isPrepaidTerm(term)) {
          addExcluded('采购订单在途', r.supplier, r.docNo || `行${r.rowNo}`, r.deliveryDateText, r.fullAmtCents, `采购订单-${term}（剔除）`);
          continue;
        }
        if (!r.hasPrice) {
          errors.push(`采购订单第 ${r.rowNo} 行（${r.docNo} ${r.supplier}）缺少金额/单价`);
          continue;
        }
        const remainCents =
          r.orderQty > 0 ? Math.round((r.fullAmtCents * r.remainRecvQty) / r.orderQty) : r.fullAmtCents;
        const deductedCents = r.fullAmtCents - remainCents;
        if (deductedCents > 0) {
          addExcluded(
            '采购订单在途',
            r.supplier,
            r.docNo,
            r.deliveryDateText,
            deductedCents,
            `采购订单-已收料/已入库防重扣减（已收${r.recvdQty}/${r.orderQty}）`
          );
        }
        if (remainCents === 0) continue;

        if (!r.deliveryDate) {
          errors.push(`采购订单第 ${r.rowNo} 行（${r.docNo} ${r.supplier}）交货日期无效：${r.deliveryDateText || '空白'}`);
          continue;
        }
        if (!term) {
          missingTermSuppliers.add(r.supplier);
          continue;
        }
        const calc = calcEstPayMonth(r.deliveryDate, r.supplier, term);
        if (!calc) {
          errors.push(`供应商「${r.supplier}」账期「${term}」无法自动推算付款月份，请核对账期表`);
          continue;
        }
        candidates.push({
          category: '采购订单在途',
          docKey: r.docNo || `行${r.rowNo}`,
          docNo: r.docNo || `行${r.rowNo}`,
          rawDocNo: r.docNo,
          supplier: r.supplier,
          org: r.org,
          refDate: r.deliveryDate,
          orderDate: r.orderDate,
          term,
          payYm: calc.payYm,
          ruleNote: calc.ruleNote,
          amountCents: remainCents,
          extraNote:
            r.recvdQty > 0 ? `${r.docNo}按剩余收料折算(${r.remainRecvQty}/${r.orderQty})` : '',
        });
      }
    }

    if (missingTermSuppliers.size) {
      errors.push(
        `以下 ${missingTermSuppliers.size} 家供应商在账期表中缺少账期，请补齐后重新上传：${[...missingTermSuppliers].join('、')}`
      );
    }

    // 7.4 交叉比对《采购付款台账》，剔除已对账开票记录
    const ledgerMatch = findLedgerMatches(candidates, ledgerParsed);
    const includedItems = [];
    for (const item of candidates) {
      const key = `${item.category}|${item.docKey}`;
      const hit = ledgerMatch.matchedDocKeys.get(key);
      if (hit) {
        addExcluded(item.category, item.supplier, item.docNo, item.refDate.iso, item.amountCents, hit.reason);
      } else {
        includedItems.push(item);
      }
    }

    // 7.5 按「预估付款月份 + 供应商名称 + 付款主体 + 分类」汇总
    const groups = new Map();
    for (const item of includedItems) {
      const gKey = `${item.payYm}|${item.supplier}|${item.org}|${item.category}`;
      if (!groups.has(gKey)) groups.set(gKey, []);
      groups.get(gKey).push(item);
    }

    const sortedKeys = [...groups.keys()].sort((a, b) => {
      const [ymA, supA, orgA, catA] = a.split('|');
      const [ymB, supB, orgB, catB] = b.split('|');
      if (ymA !== ymB) return ymA.localeCompare(ymB);
      if (CATEGORY_ORDER[catA] !== CATEGORY_ORDER[catB]) return CATEGORY_ORDER[catA] - CATEGORY_ORDER[catB];
      if (supA !== supB) return supA.localeCompare(supB, 'zh-CN');
      return orgA.localeCompare(orgB, 'zh-CN');
    });

    const rows = [];
    const byMonthMap = new Map();
    const byCategoryMap = { '暂估应付': 0, '收料未入库': 0, '采购订单在途': 0 };
    let totalIncludedCents = 0;

    for (const gKey of sortedKeys) {
      const items = groups.get(gKey);
      const first = items[0];
      const sumCents = items.reduce((s, x) => s + x.amountCents, 0);
      totalIncludedCents += sumCents;
      byCategoryMap[first.category] = (byCategoryMap[first.category] || 0) + sumCents;

      if (!byMonthMap.has(first.payYm)) {
        byMonthMap.set(first.payYm, { payYm: first.payYm, count: 0, amountCents: 0 });
      }
      const mStat = byMonthMap.get(first.payYm);
      mStat.count += 1;
      mStat.amountCents += sumCents;

      const docs = [];
      const baseMonths = [];
      const ruleNotes = [];
      const extraNotes = [];
      for (const it of items) {
        if (!docs.includes(it.docNo)) docs.push(it.docNo);
        if (!baseMonths.includes(it.refDate.ym)) baseMonths.push(it.refDate.ym);
        if (!ruleNotes.includes(it.ruleNote)) ruleNotes.push(it.ruleNote);
        if (it.extraNote && !extraNotes.includes(it.extraNote)) extraNotes.push(it.extraNote);
      }
      baseMonths.sort();

      const stageLabel =
        first.category === '暂估应付'
          ? `${baseMonths.join('、')}入库暂估应付`
          : first.category === '收料未入库'
          ? `${baseMonths.join('、')}已收料未入库`
          : `${baseMonths.join('、')}预计交货采购订单`;

      rows.push({
        payYm: first.payYm,
        supplier: first.supplier,
        org: first.org,
        oaNo: '',
        summary: `${stageLabel}（${docs.join('、')}）`,
        amountCents: sumCents,
        amount: fromCents(sumCents),
        term: first.term,
        paidStatus: '未支付',
        remark: [...ruleNotes, ...extraNotes].join('；'),
        category: first.category,
        follower,
        applied: '否',
      });
    }

    const rawApCents = apParsed ? apParsed.rawTotalCents : 0;
    const rawRecvCents = recvParsed ? recvParsed.rawTotalCents : 0;
    const rawPoCents = poParsed ? poParsed.rawTotalCents : 0;
    const totalRawCents = rawApCents + rawRecvCents + rawPoCents;
    const totalExcludedCents = excludedRows.reduce((s, r) => s + r.amountCents, 0);
    const ledgerDeductedCents = ledgerMatch.details.reduce((s, r) => s + r.amountCents, 0);
    const diffCents = totalRawCents - totalIncludedCents - totalExcludedCents;

    if (!errors.length && diffCents !== 0) {
      warnings.push(`总账勾稽存在差额 ${fromCents(diffCents)} 元，请检查源表是否有异常行`);
    }

    const monthlySummary = [...byMonthMap.values()]
      .sort((a, b) => a.payYm.localeCompare(b.payYm))
      .map(m => ({ ...m, amount: fromCents(m.amountCents) }));

    return {
      follower,
      headers: OUTPUT_HEADERS,
      sheetNames: FOLLOWERS.map(name => SHEET_PREFIX + name),
      activeSheetName: SHEET_PREFIX + follower,
      rows,
      monthlySummary,
      categorySummary: {
        '暂估应付': fromCents(byCategoryMap['暂估应付']),
        '收料未入库': fromCents(byCategoryMap['收料未入库']),
        '采购订单在途': fromCents(byCategoryMap['采购订单在途']),
      },
      totals: {
        rawApCents,
        rawRecvCents,
        rawPoCents,
        totalRawCents,
        totalIncludedCents,
        totalExcludedCents,
        ledgerDeductedCents,
        diffCents,
        totalRaw: fromCents(totalRawCents),
        totalIncluded: fromCents(totalIncludedCents),
        totalExcluded: fromCents(totalExcludedCents),
        ledgerDeducted: fromCents(ledgerDeductedCents),
        diff: fromCents(diffCents),
      },
      excludedRows,
      ledgerMatches: ledgerMatch.details,
      errors,
      warnings,
    };
  }

  return {
    FOLLOWERS,
    DEFAULT_FOLLOWER,
    SHEET_PREFIX,
    OUTPUT_HEADERS,
    normSupplier,
    normOrgKey,
    parseDate,
    parseNumber,
    calcEstPayMonth,
    parseTermsWorkbook,
    parseApWorkbook,
    parseRecvWorkbook,
    parsePoWorkbook,
    parseLedgerWorkbook,
    buildBudget,
  };
});
