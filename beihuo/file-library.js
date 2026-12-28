// Isolated toolbox cache: latest selection per upload slot.
const DB_NAME = "gylsjqx-beihuo-latest-files";
const STORE_NAME = "files";
const DRAFT_PREFIX = "gylsjqx-beihuo-draft-v1:";
const DEMAND_CATEGORIES = [
  { id: "regular", label: "常规备货", slotId: "file-4" },
  { id: "b2b", label: "2B订单", slotId: "demand-b2b" },
  { id: "electronic", label: "电控部门订单", slotId: "demand-electronic" },
  { id: "parts", label: "配件需求", slotId: "demand-parts" },
];

const slots = [
  { id: "file-1", label: "Dim-YL医疗器械商品分类" },
  { id: "file-2", label: "Dim-采购部分工明细" },
  { id: "file-3", label: "Dim-花名册（姓名&一级部门）" },
  { id: "sales-channels", label: "销售渠道表" },
  { id: "file-4", label: "备货需求表" },
  { id: "file-5", label: "新加坡公司明细" },
  ...DEMAND_CATEGORIES.slice(1).map(category => ({ id: category.slotId, label: category.label + "备货需求表" })),
];

const TABLE_FILE_ACCEPT = ".xlsx,.xls,.xlsm,.csv";
const DETAIL_PAGE_SIZE = 20;
const SUPPLIER_DELIVERY_DATE_FORMAT = 'yyyy"年"mm"月"dd"日"';
const SINGAPORE_PURCHASE_ENTITY = "VOCIC INTERNATIONAL TECHNOLOGY PTE. LTD.";
const SLOT_IDS = {
  category: "file-1",
  purchaseDivision: "file-2",
  roster: "file-3",
  channels: "sales-channels",
  demand: "file-4",
  singapore: "file-5",
};
const FILTER_DEFINITIONS = [
  { key: "businessUnit", label: "事业部" },
  { key: "productLine", label: "销售产品线" },
  { key: "salesSeries", label: "销售系列" },
  { key: "purchaseGroup", label: "采购组" },
  { key: "buyer", label: "采购订单下单人" },
  { key: "supplierShortName", label: "供应商简称" },
  { key: "materialCodeValid", label: "采购分工明细是否存在" },
];
const DETAIL_COLUMNS = [
  { key: "buyer", label: "采购单订单下单人" },
  { key: "singaporeOrder", label: "是否新加坡公司下单" },
  { key: "businessUnit", label: "事业部" },
  { key: "applicant", label: "申请人" },
  { key: "purchaseEntity", label: "采购主体" },
  { key: "supplierShortName", label: "供应商简称" },
  { key: "materialCode", label: "正确物料编码" },
  { key: "sku", label: "SKU" },
  { key: "materialName", label: "物料名称" },
  { key: "quantity", label: "数量" },
  { key: "oaProcessNo", label: "OA备货流程号" },
  { key: "materialCodeValid", label: "采购分工明细是否存在" },
  { key: "deliveryDays", label: "交付天数" },
  { key: "supplierDeliveryDate", label: "供应商反馈交期" },
  { key: "supplierRemarks", label: "供应商备注" },
  { key: "purchaseOrderNo", label: "采购单订单号" },
  { key: "requiredReadyDate", label: "要求货好时间" },
  { key: "minimumOrderQuantity", label: "起订量" },
  { key: "productionCycle", label: "生产周期" },
  { key: "minimumOrderStatus", label: "起订量是否满足" },
  { key: "stockReason", label: "备货原因" },
];
// 正式下载共用同一列名和位置，页面编辑列保持不变。
function withPurchaseOrderAfterDelivery(columns) {
  const order = DETAIL_COLUMNS.find(column => column.key === "purchaseOrderNo");
  return columns.filter(column => column.key !== order.key)
    .flatMap(column => column.key === "supplierDeliveryDate" ? [column, order] : [column]);
}
const EXPORT_COLUMNS = withPurchaseOrderAfterDelivery(DETAIL_COLUMNS.filter(column => column.key !== "materialCodeValid"));
const COMBINED_EXPORT_COLUMNS = EXPORT_COLUMNS.flatMap(column => column.key === "purchaseOrderNo"
  ? [column, { key: "oaMaterialCode", label: "备货OA的物料编码" }] : [column]);
const B2B_COLUMNS = DETAIL_COLUMNS.filter(column => column.key !== "purchaseOrderNo")
  .map(column => ({ ...column, label: ({ materialName: "名称", oaProcessNo: "0A备货号", stockReason: "备注信息" })[column.key] || column.label }));
const ELECTRONIC_COLUMNS = B2B_COLUMNS.flatMap(column => column.key === "materialName"
  ? [column, { key: "specification", label: "规格型号" }]
  : column.key === "quantity" ? [column, { key: "unit", label: "单位" }]
  : column.key === "supplierRemarks" ? [column, { key: "purchaseOrderNo", label: "采购订单号" }] : [column]);
const B2B_READONLY = new Set(["singaporeOrder", "materialCodeValid", "minimumOrderStatus"]);
const B2B_BULK_KEYS = ["businessUnit", "applicant", "purchaseEntity", "oaProcessNo", "requiredReadyDate"];
const ELECTRONIC_DEFAULTS = {
  businessUnit: "电控生产部",
  applicant: "许椿榆",
  purchaseEntity: "浙江迈德斯特医疗器械科技有限公司",
};
const TABLE_FIELD_ALIASES = {
  productLine: ["销售产品线", "产品线", "一级产品线", "销售线"],
  salesSeries: ["销售系列", "系列", "产品系列", "销售产品系列"],
  purchaseGroup: ["采购分组", "采购组", "采购组别", "采购分组名称"],
  demandApplicant: ["创建人", "申请人", "OA申请人", "流程申请人"],
  demandMaterialCode: ["识别码", "物料编码", "物料编号", "商品编码", "存货编码", "产品编码"],
  demandProcessNo: ["流程号", "流程编号", "OA备货流程号", "OA流程号", "备货流程号", "备货需求流程号", "OA编号", "OA单号", "单号"],
  demandStockReason: ["备货原因", "申请原因", "需求原因", "原因"],
  demandPurchaseEntity: ["采购主体", "采购公司", "采购组织", "采购方", "主体"],
  demandQuantity: ["数量"],
  demandRequiredReadyDate: ["要求货好时间", "要求货好日期", "货好时间", "货好日期", "要求到货时间", "要求到货日期"],
  divisionPurchaseGroup: ["采购组", "采购分组", "采购组别", "采购分组名称"],
  divisionMaterialCode: ["物料编码", "识别码", "物料编号", "商品编码", "存货编码", "产品编码"],
  divisionBuyer: ["采购单订单下单人", "采购订单下单人", "采购下单人", "采购单下单人", "订单下单人", "下单人", "采购员", "采购负责人", "采购对接人", "采购组对接人"],
  divisionSupplier: ["供应商简称", "供应商", "供应商名称", "供应商短名称"],
};

const els = {
  detailTableHead: document.querySelector("#detailTableHead"),
  regularPurchaseEntityField: document.querySelector("#regularPurchaseEntityField"),
  b2bBulkFields: document.querySelector("#b2bBulkFields"),
  applyB2bBulkButton: document.querySelector("#applyB2bBulkButton"),
  b2bEditHint: document.querySelector("#b2bEditHint"),
  b2bEditWarnings: document.querySelector("#b2bEditWarnings"),
  draftStatus: document.querySelector("#draftStatus"),
  channelWarnings: document.querySelector("#channelWarnings"),
  filenameShortNameInput: document.querySelector("#filenameShortNameInput"),
  regularFieldSources: document.querySelector("#regularFieldSources"),
  b2bFieldSources: document.querySelector("#b2bFieldSources"),
  purchaseEntityInput: document.querySelector("#purchaseEntityInput"),
  slotGrid: document.querySelector("#slotGrid"),
  demandSlot: document.querySelector("#demandSlot"),
  categoryTabs: document.querySelector("#categoryTabs"),
  activeCategoryName: document.querySelector("#activeCategoryName"),
  categoryPanel: document.querySelector("#categoryPanel"),
  applyAllButton: document.querySelector("#applyAllButton"),
  clearCacheButton: document.querySelector("#clearCacheButton"),
  libraryState: document.querySelector("#libraryState"),
  sourceNote: document.querySelector("#librarySourceNote"),
  slotCount: document.querySelector("#slotCount"),
  uploadedCount: document.querySelector("#uploadedCount"),
  appliedCount: document.querySelector("#appliedCount"),
  beihuoTotal: document.querySelector("#beihuoTotal"),
  quantityTotal: document.querySelector("#quantityTotal"),
  supplierCount: document.querySelector("#supplierCount"),
  filterToolbar: document.querySelector("#filterToolbar"),
  clearFiltersButton: document.querySelector("#clearFiltersButton"),
  downloadDetailButton: document.querySelector("#downloadDetailButton"),
  downloadBuyerWorkbookButton: document.querySelector("#downloadBuyerWorkbookButton"),
  downloadReviewButton: document.querySelector("#downloadReviewButton"),
  detailState: document.querySelector("#detailState"),
  materialCodeWarnings: document.querySelector("#materialCodeWarnings"),
  electronicImportNotes: document.querySelector("#electronicImportNotes"),
  demandQuantityCheck: document.querySelector("#demandQuantityCheck"),
  detailTableBody: document.querySelector("#detailTableBody"),
  detailEmpty: document.querySelector("#detailEmpty"),
  paginationControls: document.querySelector("#paginationControls"),
  paginationInfo: document.querySelector("#paginationInfo"),
  previousPageButton: document.querySelector("#previousPageButton"),
  nextPageButton: document.querySelector("#nextPageButton"),
};

function newCategoryView() { return {
  draftStatus: "上传文件及填写内容自动保存在当前浏览器。",
  filenameShortName: "",
  b2bBulkValues: {},
  purchaseEntityOverride: "",
  demandRows: [],
  skippedRows: [],
  importNotes: [],
  editRows: [],
  filteredRows: [],
  currentPage: 1,
  filterOptions: Object.fromEntries(FILTER_DEFINITIONS.map((filter) => [filter.key, []])),
  filters: new Map(FILTER_DEFINITIONS.map((filter) => [filter.key, new Set()])),
  dirty: true,
  loading: false,
  emptyMessage: "暂无匹配数据",
}; }
const VIEW_KEYS = Object.keys(newCategoryView());
const state = {
  records: new Map(), activeCategory: "regular", exporting: false,
  categoryViews: new Map(DEMAND_CATEGORIES.map(category => [category.id, newCategoryView()])),
  ...newCategoryView(),
};
function currentCategory() { return DEMAND_CATEGORIES.find(category => category.id === state.activeCategory); }
function acceptsMultipleFiles(slotId) { return slotId === SLOT_IDS.demand || slotId === "demand-electronic"; }
function usesRowEditor(categoryId = state.activeCategory) { return categoryId === "b2b" || categoryId === "electronic"; }
function getEditorColumns() { return state.activeCategory === "electronic" ? ELECTRONIC_COLUMNS : B2B_COLUMNS; }
function currentSlots() { return slots.filter(slot => !DEMAND_CATEGORIES.some(category => category.slotId === slot.id) || slot.id === currentCategory().slotId); }
function saveCategoryView() { state.categoryViews.set(state.activeCategory, Object.fromEntries(VIEW_KEYS.map(key => [key, state[key]]))); }

function draftKey(record, categoryId = state.activeCategory) {
  // 绑定本次上传，旧窗口的填写不能套用到同名的新文件。
  return DRAFT_PREFIX + categoryId + ":" + (record.uploadId || JSON.stringify([record.name, record.size, record.savedAt]));
}

function collectDraftEdits(rows, categoryId = state.activeCategory) {
  const edits = new Map();
  rows.forEach(row => {
    if (usesRowEditor(categoryId)) edits.set(row.rowId, { ...row.overrides });
    else (row.sourceRows?.length ? row.sourceRows : [row]).forEach(source => {
      const id = getSupplierRowId(source);
      edits.set(id, { ...(row.supplierSourceOverrides?.[id] || row.supplierOverrides) });
    });
  });
  return [...edits].filter(([, values]) => Object.keys(values).length);
}

function renderDraftStatus() {
  if (els.draftStatus) els.draftStatus.textContent = state.draftStatus;
}

function saveCurrentDraft() {
  const record = state.records.get(currentCategory().slotId);
  if (!record?.file || state.loading || state.dirty) return;
  try {
    // 同步写入轻量填写数据，刷新前无需等待文件重新写入 IndexedDB。
    window.localStorage.setItem(draftKey(record), JSON.stringify({
      version: 1, edits: collectDraftEdits(state.demandRows.length ? state.demandRows : state.editRows),
      bulk: state.b2bBulkValues, entity: state.purchaseEntityOverride, filenameShortName: state.filenameShortName,
      defaultShortName: defaultDemandName(record),
    }));
    state.draftStatus = "本次上传及填写内容已自动保存，重新打开可继续填写。";
  } catch (error) {
    state.draftStatus = "填写内容保存失败，请先下载备份；刷新或关闭页面会丢失未保存内容。";
  }
  renderDraftStatus();
}

function readCurrentDraft(record) {
  if (!record?.file) return null;
  try {
    const draft = JSON.parse(window.localStorage.getItem(draftKey(record)) || "null");
    if (!draft) return null;
    if (draft.version !== 1 || !Array.isArray(draft.edits)) throw new Error("填写缓存格式无效");
    state.draftStatus = "已恢复本次上传及保存的填写内容，可继续填写。";
    return draft;
  } catch (error) {
    state.draftStatus = "保存的填写内容读取失败，已保留上传文件，请核对填写内容。";
    return null;
  }
}

function clearCategoryDrafts(categoryId = "") {
  const prefix = DRAFT_PREFIX + (categoryId ? categoryId + ":" : "");
  try {
    Object.keys(window.localStorage).filter(key => key.startsWith(prefix)).forEach(key => window.localStorage.removeItem(key));
  } catch (error) {
    state.draftStatus = "旧填写缓存清理失败；新上传文件仍单独保存，不会套用旧填写。";
  }
}
function invalidateSlot(slotId, preserveDemand = false) {
  saveCategoryView();
  const category = DEMAND_CATEGORIES.find(item => item.slotId === slotId);
  if (category && preserveDemand) state.categoryViews.get(category.id).dirty = true;
  else if (category) state.categoryViews.set(category.id, newCategoryView());
  else for (const view of state.categoryViews.values()) view.dirty = true;
  Object.assign(state, state.categoryViews.get(state.activeCategory));
  ++dashboardRevision;
}
async function switchCategory(id) {
  if (id === state.activeCategory || !DEMAND_CATEGORIES.some(category => category.id === id)) return;
  ++dashboardRevision;
  saveCategoryView(); state.activeCategory = id;
  Object.assign(state, state.categoryViews.get(id));
  if (els.purchaseEntityInput) els.purchaseEntityInput.value = state.purchaseEntityOverride;
  renderShell();
  if (state.dirty) await refreshDemandDashboard({ preserveEdits: true });
}
let libraryQueue = Promise.resolve(), libraryPending = 0, refreshRevision = 0;
function changeLibrary(action) {
  ++libraryPending; updateDemandMetrics();
  const operation = libraryQueue.then(action);
  libraryQueue = operation.catch(error => { console.warn(error); setLibraryState(error.message || "文件操作失败"); });
  return libraryQueue.finally(() => { --libraryPending; updateDemandMetrics(); });
}

async function init() {
  bindEvents();
  renderFilterControls();
  await refresh();
}

function bindEvents() {
  els.filenameShortNameInput?.addEventListener("input", () => {
    state.filenameShortName = els.filenameShortNameInput.value.trim();
    saveCurrentDraft();
  });
  els.b2bBulkFields?.addEventListener("input", event => {
    if (event.target.dataset.b2bBulk) state.b2bBulkValues[event.target.dataset.b2bBulk] = event.target.value;
    saveCurrentDraft();
  });
  els.applyB2bBulkButton?.addEventListener("click", () => applyB2bBulk(state.b2bBulkValues));
  els.categoryTabs?.addEventListener("click", event => { const id = event.target.closest("[data-category]")?.dataset.category; if (id) switchCategory(id); });
  els.categoryTabs?.addEventListener("keydown", event => {
    const keys = ["ArrowLeft", "ArrowRight", "Home", "End"];
    if (!keys.includes(event.key)) return;
    event.preventDefault(); const index = DEMAND_CATEGORIES.findIndex(category => category.id === state.activeCategory);
    const next = event.key === "Home" ? 0 : event.key === "End" ? 3 : (index + (event.key === "ArrowRight" ? 1 : 3)) % 4;
    const id = DEMAND_CATEGORIES[next].id; switchCategory(id); els.categoryTabs.querySelector(`[data-category="${id}"]`).focus();
  });
  const editDetail = event => {
    const supplier = event.target.closest("[data-supplier-choice]");
    if (supplier) {
      if (event.type === "change") applySupplierChoice(supplier.dataset.supplierChoice, supplier.value);
      return;
    }
    const channelInput = event.target.closest("[data-channel-row]");
    if (channelInput) {
      if (event.type === "change") changeLibrary(() => applyChannelChoice(channelInput.dataset.channelRow, channelInput.value));
      else applyChannelChoice(channelInput.dataset.channelRow, channelInput.value, false);
      return;
    }
    const render = event.type === "change";
    if (!render && (event.target.dataset?.b2bField || event.target.dataset?.supplierField) === "deliveryDays") {
      const date = calculateSupplierDeliveryDate(event.target.value);
      const dateInput = event.target.closest("tr")?.querySelector('[data-b2b-field="supplierDeliveryDate"], [data-supplier-field="supplierDeliveryDate"]');
      if (date && dateInput) dateInput.value = date;
    }
    const b2bInput = event.target.closest("[data-b2b-field]");
    if (b2bInput) { applyB2bEdit(b2bInput.dataset.b2bRow, b2bInput.dataset.b2bField, b2bInput.value, render); return; }
    const input = event.target.closest("[data-supplier-field]");
    if (!input) return;
    applySupplierEdit(input.dataset.supplierRow, input.dataset.supplierField, input.value, render);
  };
  els.detailTableBody?.addEventListener("input", editDetail);
  els.detailTableBody?.addEventListener("change", editDetail);
  els.purchaseEntityInput?.addEventListener("input", () => {
    state.purchaseEntityOverride = els.purchaseEntityInput.value.trim();
    saveCurrentDraft();
    renderDemandDashboard();
  });
  for (const container of [els.slotGrid, els.demandSlot]) {
  container?.addEventListener("change", async (event) => {
    const input = event.target.closest("[data-upload]");
    if (!input) return;
    const slotId = input.dataset.upload, files = Array.from(input.files || []);
    await changeLibrary(() => savePendingFile(slotId, files));
    input.value = "";
  });

  container?.addEventListener("click", async (event) => {
    const applyButton = event.target.closest("[data-apply]");
    if (applyButton) {
      const slotId = applyButton.dataset.apply;
      await changeLibrary(() => applySlot(slotId));
      return;
    }

    const deleteButton = event.target.closest("[data-delete]");
    if (deleteButton) {
      const slotId = deleteButton.dataset.delete;
      await changeLibrary(() => deleteSlot(slotId));
    }
  });

  container?.addEventListener("dragover", (event) => {
    const card = event.target.closest("[data-drop]");
    if (!card) return;
    event.preventDefault();
    card.classList.add("drag-over");
  });

  container?.addEventListener("dragleave", (event) => {
    const card = event.target.closest("[data-drop]");
    if (!card || card.contains(event.relatedTarget)) return;
    card.classList.remove("drag-over");
  });

  container?.addEventListener("drop", async (event) => {
    const card = event.target.closest("[data-drop]");
    if (!card) return;
    event.preventDefault();
    card.classList.remove("drag-over");
    const slotId = card.dataset.drop, files = Array.from(event.dataTransfer?.files || []);
    await changeLibrary(() => savePendingFile(slotId, files));
  });
  }

  els.applyAllButton?.addEventListener("click", () => { const ids = currentSlots().map(slot => slot.id); changeLibrary(() => applyAllSlots(ids)); });
  els.clearCacheButton?.addEventListener("click", () => changeLibrary(clearLibraryCache));
  els.filterToolbar?.addEventListener("click", handleFilterToolbarClick);
  els.filterToolbar?.addEventListener("change", handleFilterToolbarChange);
  els.clearFiltersButton?.addEventListener("click", clearAllFilters);
  els.downloadDetailButton?.addEventListener("click", () => downloadDetailWorkbook());
  els.downloadBuyerWorkbookButton?.addEventListener("click", () => downloadDetailWorkbook(true));
  els.downloadReviewButton?.addEventListener("click", () => downloadReviewWorkbook());
  els.previousPageButton?.addEventListener("click", () => changeDetailPage(-1));
  els.nextPageButton?.addEventListener("click", () => changeDetailPage(1));
  document.addEventListener("click", (event) => {
    if (!event.target.closest(".multi-filter")) closeFilterMenus();
  });
}

async function refresh() {
  const revision = ++refreshRevision;
  const initialLoad = state.records.size === 0;
  const db = await openDb();
  const entries = await Promise.all(slots.map(async (slot) => [slot.id, await getRecord(db, slot.id)]));
  db.close();
  if (revision !== refreshRevision) return;
  state.records = new Map(entries);
  if (initialLoad) {
    // Tabs visited while IndexedDB was loading must not keep an empty cached result.
    for (const view of state.categoryViews.values()) view.dirty = true;
    state.dirty = true;
  }
  renderShell();
  if (state.dirty) await refreshDemandDashboard({ preserveEdits: true });
}

async function savePendingFile(slotId, selected) {
  const selectedFiles = Array.isArray(selected) ? selected : selected ? [selected] : [];
  const multiple = acceptsMultipleFiles(slotId);
  const files = multiple ? selectedFiles : selectedFiles.slice(0, 1);
  if (!files.length) return;
  const file = files[0];
  const invalidFile = files.find(item => getInvalidFileMessage(item));
  const invalidMessage = invalidFile ? `${invalidFile.name}：${getInvalidFileMessage(invalidFile)}` : "";
  if (invalidMessage) {
    setLibraryState(invalidMessage);
    window.alert(invalidMessage);
    return;
  }

  const now = new Date().toISOString();
  const existing = { id: slotId };
  const record = {
    ...existing,
    id: slotId,
    uploadId: window.crypto?.randomUUID?.() || now + "-" + Math.random(),
    applied: true,
    appliedAt: now,
    file,
    ...(multiple ? { files } : {}),
    name: file.name,
    size: files.reduce((sum, item) => sum + item.size, 0),
    typeLabel: getFileTypeLabel(file),
    refreshMonth: getRefreshMonth(file.name, now),
    savedAt: now,
    pendingFile: file,
    pendingName: file.name,
    pendingSize: file.size,
    pendingTypeLabel: getFileTypeLabel(file),
    pendingRefreshMonth: getRefreshMonth(file.name, now),
    pendingSavedAt: now,
  };

  if (slotId === SLOT_IDS.singapore || slotId === SLOT_IDS.channels) {
    try {
      if (slotId === SLOT_IDS.channels) buildSalesChannelIndex(await readTableRows(record, "", false, true), record);
      else buildSingaporeIndex(await readTableRows(record, "Dim-新加坡公司下单"));
    } catch (error) {
      setLibraryState(`${slotId === SLOT_IDS.channels ? "销售渠道表" : "新加坡公司明细"}未更新，原文件保留：` + error.message);
      return;
    }
  }

  const db = await openDb();
  try {
    await putRecord(db, clearPendingFields(record));
  } catch (error) {
    setLibraryState("文件保存失败，原文件保留：" + error.message);
    return;
  } finally { db.close(); }
  const category = DEMAND_CATEGORIES.find(item => item.slotId === slotId);
  if (category) clearCategoryDrafts(category.id);
  invalidateSlot(slotId);
  await refresh();
}

function getInvalidFileMessage(file) {
  return isSupportedTableFile(file?.name) ? "" : "请上传 .xlsx、.xls、.xlsm 或 .csv 表格文件。";
}

async function applySlot(slotId, options = {}) {
  const record = state.records.get(slotId);
  if (!record) return false;

  const targetName = record.pendingName || record.name;
  const invalidMessage = getInvalidFileMessage({ name: targetName });
  if (invalidMessage) {
    setLibraryState(invalidMessage);
    window.alert(invalidMessage);
    return false;
  }

  const appliedAt = new Date().toISOString();
  const updatedRecord = record.pendingFile
    ? clearPendingFields({
        ...record,
        file: record.pendingFile,
        name: record.pendingName,
        size: record.pendingSize,
        typeLabel: record.pendingTypeLabel,
        refreshMonth: record.pendingRefreshMonth,
        savedAt: record.pendingSavedAt,
        applied: true,
        appliedAt,
      })
    : {
        ...record,
        applied: true,
        appliedAt,
      };

  const db = await openDb();
  await putRecord(db, updatedRecord);
  db.close();
  invalidateSlot(slotId, DEMAND_CATEGORIES.some(category => category.slotId === slotId) && !record.pendingFile);
  if (!options.skipRefresh) await refresh();
  return true;
}

async function applyAllSlots(slotIds = currentSlots().map(slot => slot.id)) {
  const targetSlotIds = slots.filter(slot => slotIds.includes(slot.id))
    .filter((slot) => {
      const record = state.records.get(slot.id);
      return record?.pendingFile || record?.file;
    })
    .map((slot) => slot.id);

  if (els.applyAllButton) els.applyAllButton.disabled = true;
  setLibraryState("刷新应用中");
  try {
    for (const slotId of targetSlotIds) {
      const applied = await applySlot(slotId, { skipRefresh: true });
      if (applied === false) throw new Error("应用刷新失败");
    }
    await refresh();
    setLibraryState(targetSlotIds.length ? "已强制刷新应用" : "暂无可应用文件");
  } catch (error) {
    console.warn("apply all failed", error);
    setLibraryState(error.message || "刷新应用失败");
  } finally {
    updateApplyAllButton();
  }
}

async function deleteSlot(slotId) {
  const db = await openDb();
  await deleteRecord(db, slotId);
  db.close();
  const category = DEMAND_CATEGORIES.find(item => item.slotId === slotId);
  if (category) clearCategoryDrafts(category.id);
  invalidateSlot(slotId);
  await refresh();
}

async function clearLibraryCache() {
  const confirmed = window.confirm("确认清空四个类别的备货需求及全部共用维度文件吗？清空后需要重新上传。");
  if (!confirmed) return;

  if (els.clearCacheButton) els.clearCacheButton.disabled = true;
  setLibraryState("清除中");
  try {
    await deleteLibraryDatabase();
    clearCategoryDrafts();
    ++refreshRevision; ++dashboardRevision;
    state.records = new Map();
    state.categoryViews = new Map(DEMAND_CATEGORIES.map(category => [category.id, newCategoryView()]));
    Object.assign(state, state.categoryViews.get(state.activeCategory));
    if (els.purchaseEntityInput) els.purchaseEntityInput.value = "";
    renderShell();
    setLibraryState("已清空保存的文件");
  } catch (error) {
    console.warn("clear library cache failed", error);
    setLibraryState("清除失败");
    window.alert(error.message || "清空本次文件失败，请重试。");
  } finally {
    if (els.clearCacheButton) els.clearCacheButton.disabled = false;
  }
}

let dashboardRevision = 0;
async function refreshDemandDashboard({ preserveEdits = false } = {}) {
  const revision = ++dashboardRevision;
  const categoryId = state.activeCategory;
  const previousRows = preserveEdits ? (state.demandRows.length ? state.demandRows : state.editRows) : [];
  state.editRows = previousRows;
  const previousPage = state.currentPage;
  state.demandRows = [];
  state.filteredRows = [];
  state.skippedRows = []; state.importNotes = [];
  state.loading = true;
  renderDemandDashboard("正在读取本次文件…");
  state.currentPage = 1;
  if (!window.XLSX) {
    state.loading = false;
    state.demandRows = [];
    state.filteredRows = [];
    renderDemandDashboard("Excel 解析组件未加载，请刷新页面后重试");
    return;
  }

  const records = Object.fromEntries(
    Object.entries(SLOT_IDS).map(([key, slotId]) => {
      const record = state.records.get(key === "demand" ? currentCategory().slotId : slotId);
      return [key, record?.applied && record?.file && isSupportedTableFile(record.name) ? record : null];
    })
  );

  const draft = readCurrentDraft(records.demand);
  if (!previousRows.length) {
    // 旧版多文件草稿只记录了首份文件的简称。保留自定义值，自动简称按本次整组重算。
    const oldDefault = draft?.defaultShortName ?? defaultAllocationName(records.demand?.name);
    state.filenameShortName = draft?.filenameShortName && draft.filenameShortName !== oldDefault
      ? draft.filenameShortName : defaultDemandName(records.demand);
  }
  if (els.filenameShortNameInput) els.filenameShortNameInput.value = state.filenameShortName;
  if (!previousRows.length && draft) {
    state.b2bBulkValues = { ...draft.bulk };
    state.purchaseEntityOverride = draft.entity || "";
    els.b2bBulkFields?.querySelectorAll?.("[data-b2b-bulk]").forEach(input => { input.value = state.b2bBulkValues[input.dataset.b2bBulk] || ""; });
    if (els.purchaseEntityInput) els.purchaseEntityInput.value = state.purchaseEntityOverride;
  }

  if (Object.entries(records).some(([key, record]) => !["singapore", "channels"].includes(key) && !record)) {
    state.loading = false; state.dirty = false;
    state.demandRows = [];
    state.filteredRows = [];
    resetAllFilterState();
    renderDemandDashboard("请上传商品分类、采购分工、花名册及本类别备货需求表；新加坡公司明细为选填");
    return;
  }

  try {
    const edits = new Map([...(draft?.edits || []), ...collectDraftEdits(previousRows, categoryId)]);
    const rows = await buildDemandAllocationRows(records, categoryId, edits);
    if (revision !== dashboardRevision || categoryId !== state.activeCategory) return;
    if (preserveEdits || draft) {
      if (usesRowEditor(categoryId)) {
        rows.forEach(row => { row.overrides = { ...edits.get(row.rowId) }; refreshB2bRow(row); });
      }
      if (!usesRowEditor(categoryId)) {
        // 按原始来源行保留手填，维度映射造成合并或拆分时也不丢失。
        rows.forEach(row => {
          row.supplierSourceOverrides = Object.fromEntries((row.sourceRows?.length ? row.sourceRows : [row]).map(source => {
            const id = getSupplierRowId(source);
            return [id, { ...edits.get(id) }];
          }));
          const previous = Object.values(row.supplierSourceOverrides);
          row.supplierOverrides = {};
          for (const key of ["deliveryDays", "supplierDeliveryDate", "supplierRemarks"]) {
            const values = [...new Set(previous.filter(edit => Object.hasOwn(edit, key)).map(edit => edit[key]))];
            if (values.length) row.supplierOverrides[key] = values.join(key === "supplierRemarks" ? "\n" : "、");
          }
          if (previous.some(edit => Object.hasOwn(edit, "supplierDeliveryDateCalculated"))) {
            row.supplierOverrides.supplierDeliveryDateCalculated = previous.every(edit => edit.supplierDeliveryDateCalculated === true);
          }
          Object.assign(row, row.supplierOverrides);
        });
      }
      state.currentPage = previousPage;
    }
    state.demandRows = rows;
    state.skippedRows = rows.skippedRows || [];
    state.importNotes = rows.importNotes || [];
  } catch (error) {
    if (revision !== dashboardRevision || categoryId !== state.activeCategory) return;
    state.loading = false; state.dirty = false;
    console.warn("build demand allocation failed", error);
    state.demandRows = [];
    resetAllFilterState();
    renderDemandDashboard(error.message || "文件读取失败");
    setLibraryState(error.message || "文件读取失败");
    return;
  }
  state.loading = false; state.dirty = false; state.editRows = []; state.emptyMessage = "暂无匹配数据";
  rebuildFilterOptions();
  pruneFilterSelections();
  renderDemandDashboard();
}

function quantitySource(sources, source, slotId = source.slotId) {
  if (!sources.has(slotId)) {
    sources.set(slotId, { slotId, name: source.fileName, lines: [], blank: 0, slash: 0, unread: [] });
  }
  return sources.get(slotId);
}

function noteUnreadSheet(original, source, rows, electronic = false) {
  if (!rows.some(row => row.some(value => String(value ?? "").trim()))) return;
  const headers = rows.slice(0, 30);
  const reference = !electronic && headers.some(row => row.some(v => /sku|物料编码|配件名称/i.test(String(v))))
    && !headers.some(row => row.some(v => /数量|qty|quantity/i.test(String(v))));
  original.unread.push({ sheet: source.sheetName, reference });
}

// 仅有数量的行仍是待补信息的需求，只有明确的合计标签或汇总公式才排除。
function isDemandTotal(row, quantityColumn, identity, aggregateFormula) {
  const label = /^(?:合计|总计|小计|总数量|数量合计|total|subtotal)$/i;
  if (identity.some(value => label.test(value))) return true;
  return !identity.some(Boolean) && (aggregateFormula || row.some(value => label.test(String(value).trim())))
    && row.every((value, col) => col === quantityColumn || !String(value ?? "").trim() || label.test(String(value).trim()));
}

function quantityRowId(slotId, sheet, row) {
  return JSON.stringify([slotId, sheet, row]);
}

// 在合并、编辑及恢复草稿之前记录原表数量。同名文件按上传位置区分。
function recordSourceQuantity(original, sheet, row, value, quantity, skipEmpty = false) {
  if (value === "") original.blank++;
  if (value === "/") original.slash++;
  if (skipEmpty && (value === "" || value === "/")) return null;
  const rowId = quantityRowId(original.slotId, sheet, row);
  original.lines.push({ rowId, location: `${sheet} 第 ${row} 行`, quantity });
  return rowId;
}

async function buildDemandAllocationRows(records, categoryId = "regular", edits = new Map()) {
  const [categoryRows, divisionRows, rosterRows, demandRows, singaporeRows, channelRows] = await Promise.all([
    readTableRows(records.category, "Dim-YL医疗器械商品分类"),
    readTableRows(records.purchaseDivision, "产品线明细", true, true, usesRowEditor(categoryId)),
    readTableRows(records.roster),
    readTableRows(records.demand, "", false, true, usesRowEditor(categoryId) ? categoryId : "supplierDates"),
    readTableRows(records.singapore, "Dim-新加坡公司下单"),
    readTableRows(records.channels, "", false, true),
  ]);
  const channels = records.channels ? buildSalesChannelIndex(channelRows, records.channels) : null;
  const singaporeIndex = records.singapore ? buildSingaporeIndex(singaporeRows) : null;
  if (usesRowEditor(categoryId)) return buildB2bRows(categoryRows, divisionRows, rosterRows, demandRows, categoryId, channels, singaporeIndex);
  const categoryIndex = buildCategoryIndex(categoryRows);
  const divisionIndex = buildPurchaseDivisionIndex(divisionRows);
  const minimumOrderIndex = buildMinimumOrderIndex(divisionRows);
  const rosterIndex = buildRosterIndex(rosterRows);

  const quantitySources = new Map();
  const detailRows = demandRows.flatMap(({ rows, source, totalRows = new Set() }) => {
    const original = quantitySource(quantitySources, source);
    const headerIndex = findHeaderRowIndex(rows, [
      ...TABLE_FIELD_ALIASES.demandApplicant,
      ...TABLE_FIELD_ALIASES.demandMaterialCode,
      "正确物料编码", "备货OA物料编码",
      ...TABLE_FIELD_ALIASES.demandProcessNo,
      ...TABLE_FIELD_ALIASES.demandQuantity,
    ]);
    if (headerIndex < 0) {
      noteUnreadSheet(original, source, rows);
      return [];
    }
    const columnMap = buildColumnMapByAliases(rows[headerIndex], {
      applicant: TABLE_FIELD_ALIASES.demandApplicant,
      oaProcessNo: TABLE_FIELD_ALIASES.demandProcessNo,
      sourceSku: ["SKU", "下单SKU"],
      stockReason: TABLE_FIELD_ALIASES.demandStockReason,
      purchaseEntity: TABLE_FIELD_ALIASES.demandPurchaseEntity,
      requiredReadyDate: TABLE_FIELD_ALIASES.demandRequiredReadyDate,
      deliveryDays: ["交付天数"],
      supplierDeliveryDate: ["供应商反馈交期"], supplierRemarks: ["供应商备注"],
    });
    columnMap.purchaseEntity = findExactHeaderColumnIndex(rows[headerIndex], "采购主体") ?? columnMap.purchaseEntity;
    columnMap.businessUnit = findExactHeaderColumnIndex(rows[headerIndex], "事业部");
    columnMap.supplierDeliveryDate = findExactHeaderColumnIndex(rows[headerIndex], "供应商反馈交期");
    columnMap.supplierRemarks = findExactHeaderColumnIndex(rows[headerIndex], "供应商备注");
    columnMap.sourceMaterialName = rows[headerIndex].findIndex(value => ["品名", "物料名称", "产品名称", "商品名称", "名称"].includes(normalizeDemandHeader(value)));
    // 需求表只提供 OA 原编码；正确编码必须来自采购分工明细。
    columnMap.oaMaterialCode = findOaMaterialCodeColumn(rows[headerIndex], TABLE_FIELD_ALIASES.demandMaterialCode);
    columnMap.quantity = findDemandQuantityColumnIndex(rows[headerIndex], columnMap);
    if (columnMap.oaMaterialCode === undefined && findExactHeaderColumnIndex(rows[headerIndex], "正确物料编码") === undefined) {
      noteUnreadSheet(original, source, rows);
      return [];
    }

    return rows.slice(headerIndex + 1).map((row, rowOffset) => {
      const sourceRowNumber = headerIndex + rowOffset + 2;
      const applicant = getCellValue(row, columnMap.applicant);
      const oaMaterialCode = getCellValue(row, columnMap.oaMaterialCode);
      const sourceSku = getCellValue(row, columnMap.sourceSku);
      const sourceMaterialName = getCellValue(row, columnMap.sourceMaterialName);
      if (isDemandTotal(row, columnMap.quantity, [oaMaterialCode, sourceSku, sourceMaterialName], totalRows.has(sourceRowNumber))) return null;
      const quantityNumber = getDemandRowQuantity(row, columnMap);
      const quantity = Number.isFinite(quantityNumber) ? formatPlainNumber(quantityNumber) : "";
      const oaProcessNo = getCellValue(row, columnMap.oaProcessNo);
      const stockReason = getCellValue(row, columnMap.stockReason);
      const purchaseEntity = getCellValue(row, columnMap.purchaseEntity);
      const requiredReadyDate = getCellValue(row, columnMap.requiredReadyDate);
      const rawQuantity = getCellValue(row, columnMap.quantity);
      const hasDetail = oaMaterialCode || applicant || quantity || oaProcessNo;
      if (hasDetail || rawQuantity) recordSourceQuantity(original, source.sheetName, sourceRowNumber, rawQuantity, quantityNumber);
      if (!hasDetail) return null;
      const oaMaterialKey = normalizeLookupKey(oaMaterialCode);
      const originalCategory = categoryIndex.byMaterial.get(oaMaterialKey) || {};
      const materialDivisionRows = divisionIndex.byMaterial.get(oaMaterialKey) || [];
      const groupDivisionRows = divisionIndex.byGroupMaterial.get(makeGroupMaterialKey(originalCategory.purchaseGroup, oaMaterialCode)) || [];
      const matchedDivisionRows = groupDivisionRows.length ? groupDivisionRows : materialDivisionRows;
      const correctedCodes = uniqueSortedValues(matchedDivisionRows.map(item => item.correctMaterialCode));
      let materialCodeIssue = "";
      if (!oaMaterialCode) materialCodeIssue = "备货需求表的物料编码为空或缺少原编码列，请补充备货OA物料编码";
      else if (divisionIndex.usesCorrectedCodes) {
        if (!matchedDivisionRows.length) materialCodeIssue = `未在 ${records.purchaseDivision.name} / 产品线明细 找到备货OA物料编码 ${oaMaterialCode}，请补充分工映射`;
        else if (matchedDivisionRows.some(item => item.mappingIssue)) materialCodeIssue = `${matchedDivisionRows.find(item => item.mappingIssue).mappingIssue}，请在分工表补充正确物料编码`;
        else if (correctedCodes.length !== 1) materialCodeIssue = `分工表同一备货OA物料编码对应多个正确物料编码（${correctedCodes.join("、")}），请核实映射`;
        if (materialCodeIssue && matchedDivisionRows.length) materialCodeIssue += `；分工来源：${matchedDivisionRows.map(item => item.sourceLocation).join("；")}`;
      }
      const materialCode = materialCodeIssue ? "" : divisionIndex.usesCorrectedCodes ? correctedCodes[0] : oaMaterialCode;
      const materialKey = normalizeLookupKey(materialCode);
      const category = categoryIndex.byMaterial.get(materialKey) || {};
      const purchaseGroup = category.purchaseGroup || "";
      // 采购分工按原编码定位，不能再次用正确编码混入其他供应商的分工。
      const buyerRows = materialCodeIssue ? [] : matchedDivisionRows;
      const supplierRows = materialCodeIssue ? [] : materialDivisionRows.filter(item => item.correctMaterialCode === materialCode);
      const minimumOrderQuantityNumber = materialCodeIssue ? NaN : minimumOrderIndex.byMaterial.get(oaMaterialKey);
      const minimumOrderQuantity = Number.isFinite(minimumOrderQuantityNumber) ? formatPlainNumber(minimumOrderQuantityNumber) : "";
      const minimumOrderStatus = getMinimumOrderStatus(quantityNumber, minimumOrderQuantityNumber);
      const buyer = joinUnique(buyerRows.map((item) => item.buyer));
      const supplierShortName = joinUnique(supplierRows.map((item) => item.supplierShortName));

      return {
        businessUnit: rosterIndex.byName.get(normalizeLookupKey(applicant)) ||
          normalizeBusinessUnit(getCellValue(row, columnMap.businessUnit), ""),
        productLine: category.productLine || "",
        salesSeries: category.salesSeries || "",
        purchaseGroup,
        buyer,
        applicant,
        supplierShortName,
        supplierRows,
        supplierNames: supplierNamesForOrder(supplierRows),
        oaProcessNo,
        stockReason,
        purchaseEntity,
        materialCode,
        oaMaterialCode,
        materialCodeIssue,
        sku: category.sku || "",
        sourceSku,
        sourceMaterialName,
        materialCodeValid: materialCodeIssue ? "待核对" : divisionIndex.materialCodes.has(oaMaterialKey) ? "是" : "否",
        materialName: category.materialName || "",
        quantity,
        requiredReadyDate,
        deliveryDays: getCellValue(row, columnMap.deliveryDays),
        supplierDeliveryDate: b2bDate(getCellValue(row, columnMap.supplierDeliveryDate)) || getCellValue(row, columnMap.supplierDeliveryDate),
        supplierRemarks: getCellValue(row, columnMap.supplierRemarks),
        minimumOrderQuantity,
        productionCycle: joinUnique(buyerRows.map(item => item.productionCycle)),
        minimumOrderStatus,
        quantityNumber,
        sourceFile: source.fileName,
        sourceSheet: source.sheetName,
        sourceSlotId: source.slotId,
        sourceRowNumber,
      };
    }).filter(Boolean);
  });
  detailRows.forEach(row => Object.assign(row, resolveSalesChannel(row.applicant, row.businessUnit, channels, edits.get(getSupplierRowId(row))?.channelChoice)));
  const allocated = mergeDemandRowsByMaterial(detailRows, categoryId);
  allocated.forEach(row => {
    prepareSupplierChoice(row, row.supplierRows, row.materialCode, divisionIndex.identity);
    if (!row.supplierContext) return applySingaporeOrder(row, singaporeIndex);
    row.originalPurchaseEntity = row.purchaseEntity;
    row.singaporeIndex = singaporeIndex;
    // 合并来源的草稿必须一致，不能让第一行的选择覆盖其余需求。
    const values = row.sourceRows.map(source => selectedSupplier(row, edits.get(getSupplierRowId(source))?.supplierChoice));
    refreshRegularSupplier(row, values.every(value => value === values[0]) ? values[0] : "");
  });
  allocated.quantitySources = quantitySources;
  return allocated;
}

function buildB2bProductIndex(tables) {
  const byMaterial = new Map();
  for (const { rows } of tables) {
    const headerIndex = findHeaderRowIndex(rows, ["物料编码", "SKU", "物料名称", "金蝶名称", "销售系列"]);
    if (headerIndex < 0) continue;
    const cols = buildColumnMapByAliases(rows[headerIndex], {
      materialCode: TABLE_FIELD_ALIASES.demandMaterialCode, sku: ["SKU"],
      materialName: ["金蝶名称", "物料名称", "产品名称", "名称"],
      productLine: TABLE_FIELD_ALIASES.productLine, salesSeries: TABLE_FIELD_ALIASES.salesSeries,
      purchaseGroup: TABLE_FIELD_ALIASES.purchaseGroup,
    });
    for (const row of rows.slice(headerIndex + 1)) {
      const key = normalizeLookupKey(getCellValue(row, cols.materialCode));
      if (key) pushMapArray(byMaterial, key, Object.fromEntries(Object.entries(cols).map(([field, col]) => [field, getCellValue(row, col)])));
    }
  }
  return { byMaterial };
}

function isElectronicBomHeader(row) {
  return ["序号", "", "物料名称", "规格型号", "需求数量", "单位"].every((name, index) => normalizeDemandHeader(row[index]) === name);
}

function electronicFileOaNumbers(filename) {
  const matches = String(filename).toUpperCase().matchAll(/(?:^|[^A-Z0-9])(MDST-DZZPPJ\d{11})(?![A-Z0-9])/g);
  return [...new Set(Array.from(matches, match => match[1]))];
}

function b2bFileFields(filename) {
  // 运营＋客户＋备货号。客户名不参与花名册匹配，重复下载的文件名可能带“(1)”。
  const stem = String(filename).normalize("NFKC").replace(/\.(?:xlsx|xlsm|xls|csv)$/i, "").trim();
  const parts = stem.split("+").map(part => part.trim());
  if (parts.length !== 3 || !parts[1] || /MDST-/i.test(parts[0] + parts[1])) return {};
  const oa = parts[2].match(/^(MDST-GYLTB\d{11})(?:\s*\(\d+\))?$/i);
  return oa ? { applicant: parts[0], oaProcessNo: oa[1].toUpperCase() } : {};
}

function findEditorHeaderIndex(rows, electronic = false) {
  const identities = new Set([...TABLE_FIELD_ALIASES.demandMaterialCode, "正确物料编码", "备货OA物料编码",
    "SKU", "下单sku", "产品名称", "物料名称", "名称", ...(!electronic ? ["产品名称及规格"] : [])].map(normalizeDemandHeader));
  return rows.slice(0, 30).findIndex(row =>
    (findExactHeaderColumnIndex(row, "数量") !== undefined || findExactHeaderColumnIndex(row, electronic ? "需求数量" : "数量（个）") !== undefined) &&
    row.some(value => identities.has(normalizeDemandHeader(value))));
}

function buildB2bRows(categoryTables, divisionTables, rosterTables, demandTables, categoryId = "b2b", channels = null, singaporeIndex = null) {
  const electronic = categoryId === "electronic";
  const division = buildPurchaseDivisionIndex(divisionTables);
  const byCorrectMaterial = new Map();
  // Correct-code edits use a separate index; a corrected code must not be remapped as an OA original code.
  for (const items of division.byMaterial.values()) for (const item of items) {
    pushMapArray(byCorrectMaterial, normalizeLookupKey(item.correctMaterialCode), item);
  }
  const lookup = { division, byCorrectMaterial, category: buildB2bProductIndex(categoryTables), roster: buildRosterIndex(rosterTables), channels, singaporeIndex };
  const result = [];
  result.skippedRows = []; result.importNotes = [];
  result.quantitySources = new Map();
  let foundTable = false;
  for (const { rows, source, totalRows = new Set() } of demandTables) {
    const slotId = source.slotId || (electronic ? "demand-electronic" : "demand-b2b");
    const original = quantitySource(result.quantitySources, source, slotId);
    const hi = findEditorHeaderIndex(rows, electronic);
    if (hi < 0) {
      noteUnreadSheet(original, source, rows, electronic);
      continue;
    }
    foundTable = true;
    const header = rows[hi];
    // 采购订单号不能被 OA 备货号的“单号”别名误匹配。
    const orderNoCol = electronic
      ? findExactHeaderColumnIndex(header, "采购订单号") ?? findExactHeaderColumnIndex(header, "采购单订单号")
      : undefined;
    const cols = buildColumnMapByAliases(header.map((value, i) => i === orderNoCol ? "" : value), {
      applicant: TABLE_FIELD_ALIASES.demandApplicant, businessUnit: ["事业部"],
      purchaseEntity: TABLE_FIELD_ALIASES.demandPurchaseEntity,
      oaProcessNo: ["0A备货号", "OA备货号", ...TABLE_FIELD_ALIASES.demandProcessNo],
      requiredReadyDate: TABLE_FIELD_ALIASES.demandRequiredReadyDate,
      buyer: ["对接采购", ...TABLE_FIELD_ALIASES.divisionBuyer],
      deliveryDays: ["交付天数"],
      supplierDeliveryDate: ["供应商反馈交期"], supplierRemarks: ["供应商备注"],
      materialName: ["产品名称", "物料名称", "品名", "名称", ...(!electronic ? ["产品名称及规格"] : [])], sku: ["SKU"],
      ...(electronic ? { specification: ["规格型号"], unit: ["单位"] } : {}),
    });
    cols.oaMaterialCode = findOaMaterialCodeColumn(header, TABLE_FIELD_ALIASES.demandMaterialCode);
    cols.correctMaterialCode = findExactHeaderColumnIndex(header, "正确物料编码");
    cols.supplierDeliveryDate = findExactHeaderColumnIndex(header, "供应商反馈交期");
    cols.supplierRemarks = findExactHeaderColumnIndex(header, "供应商备注");
    cols.quantity = findDemandQuantityColumnIndex(header, cols);
    const fileFields = electronic ? {} : b2bFileFields(source.fileName);
    if (electronic) {
      const numbers = electronicFileOaNumbers(source.fileName);
      if (numbers.length === 1) fileFields.oaProcessNo = numbers[0];
      if (numbers.length > 1) result.importNotes.push(`${source.fileName} / ${source.sheetName}：文件名有多个备货号，请逐行核实并补填空白的 0A备货号。`);
      cols.purchaseOrderNo = orderNoCol;
      cols.quantity = findExactHeaderColumnIndex(header, "需求数量") ?? cols.quantity;
      if (isElectronicBomHeader(header)) {
        cols.oaMaterialCode = 1;
        result.importNotes.push(`${source.fileName} / ${source.sheetName}!B${hi + 1}：按BOM模板将无表头的第二列识别为物料编码。`);
      }
      if (cols.quantity === undefined) throw new Error(`${source.fileName} / ${source.sheetName}：无法唯一定位需求数量列，请检查表头。`);
    } else {
      cols.applicant ??= findExactHeaderColumnIndex(header, "运营");
      if (findExactHeaderColumnIndex(header, "数量") === undefined) {
        cols.quantity = findDemandQuantityColumnIndex(header, cols, "数量（个）");
      }
    }
    const orderSkuCol = findExactHeaderColumnIndex(header, "下单sku");
    const noteCols = header.flatMap((value, index) => ["采购反馈", "备注信息", "备注", "备货原因"].includes(normalizeDemandHeader(value)) ? [index] : []);
    for (let index = hi + 1; index < rows.length; index++) {
      const raw = rows[index];
      if (!raw.some(value => String(value ?? "").trim())) continue;
      const values = Object.fromEntries(Object.entries(cols).map(([key, col]) => [key, getCellValue(raw, col)]));
      if (fileFields.applicant && !values.applicant) values.applicant = fileFields.applicant;
      if (fileFields.oaProcessNo && !values.oaProcessNo) values.oaProcessNo = fileFields.oaProcessNo;
      values.sku = getCellValue(raw, orderSkuCol) || getCellValue(raw, findExactHeaderColumnIndex(header, "SKU"));
      values.stockReason = noteCols.map(col => getCellValue(raw, col)).filter(Boolean).join("；");
      const identity = [values.oaMaterialCode, values.correctMaterialCode, values.sku, values.materialName];
      if (isDemandTotal(raw, cols.quantity, identity, totalRows.has(index + 1))) continue;
      if (electronic && !identity.some(Boolean) && !values.quantity && !values.specification && !values.unit) continue;
      const rowId = recordSourceQuantity(original, source.sheetName, index + 1, values.quantity, getDemandRowQuantity(raw, cols), electronic);
      if (!rowId) {
        result.skippedRows.push({ sourceFile: source.fileName, sourceSheet: source.sheetName, sourceRowNumber: index + 1,
          materialCode: values.oaMaterialCode || values.correctMaterialCode, materialName: values.materialName, quantity: values.quantity });
        continue;
      }
      const row = {
        rowId, sourceFile: source.fileName, sourceSheet: source.sheetName, sourceSlotId: slotId,
        sourceRowNumber: index + 1, sourceValues: values, overrides: {}, lookup, categoryId,
      };
      refreshB2bRow(row); result.push(row);
    }
  }
  if (!foundTable) throw new Error(`${electronic ? "电控部门订单" : "2B订单"}：未找到包含“${electronic ? "需求数量／数量" : "数量／数量（个）"}”和物料编码／SKU／名称的明细表头，请检查上传文件。`);
  return result;
}

function refreshB2bRow(row) {
  const { sourceValues: source, lookup, overrides } = row;
  const issues = [];
  const unique = (items, field, label) => {
    const values = uniqueSortedValues(items.map(item => item[field]));
    if (values.length > 1) { issues.push(`${label}存在多个候选：${values.join("、")}，请核实后逐行填写`); return null; }
    return values[0] || "";
  };
  const originalKey = normalizeLookupKey(source.oaMaterialCode);
  const originalProducts = lookup.category.byMaterial.get(originalKey) || [];
  const group = unique(originalProducts, "purchaseGroup", "采购组");
  const allOriginal = lookup.division.byMaterial.get(originalKey) || [];
  const grouped = lookup.division.byGroupMaterial.get(makeGroupMaterialKey(group, source.oaMaterialCode)) || [];
  let candidates = grouped.length ? grouped : allOriginal;
  let materialCode = unique(candidates, "correctMaterialCode", "正确物料编码");
  const originalCorrectCode = materialCode || (!lookup.division.usesCorrectedCodes ? source.oaMaterialCode : "");
  const codeChanged = Object.hasOwn(overrides, "materialCode") && normalizeLookupKey(overrides.materialCode) !== normalizeLookupKey(originalCorrectCode);
  const correctFallback = row.categoryId === "electronic" && !allOriginal.length && lookup.byCorrectMaterial.has(originalKey);
  const directCorrect = codeChanged || (!source.oaMaterialCode && source.correctMaterialCode) || correctFallback;
  if (directCorrect) {
    materialCode = Object.hasOwn(overrides, "materialCode") ? overrides.materialCode : correctFallback ? source.oaMaterialCode : source.correctMaterialCode;
    candidates = lookup.byCorrectMaterial.get(normalizeLookupKey(materialCode)) || [];
    issues.length = 0;
  } else if (!lookup.division.usesCorrectedCodes) materialCode = source.oaMaterialCode;
  if (candidates.some(item => item.mappingIssue)) {
    issues.push("分工表正确物料编码为空或缺失，请核对分工映射");
    if (!directCorrect) materialCode = "";
  }
  if (!candidates.length) issues.push(`未找到${directCorrect ? "正确物料编码" : "备货OA物料编码"} ${materialCode || source.oaMaterialCode || "（空白）"} 对应的采购分工，请补充分工或逐行填写`);
  // 装箱单原码仍可查商品资料，不能据此认定已有分工或补写正确编码。
  const products = row.categoryId === "b2b" && !allOriginal.length && !directCorrect
    ? originalProducts : lookup.category.byMaterial.get(normalizeLookupKey(materialCode)) || [];
  const supplierRows = !directCorrect && materialCode
    ? allOriginal.filter(item => item.correctMaterialCode === materialCode) : candidates;
  prepareSupplierChoice(row, supplierRows, materialCode, lookup.division.identity);
  // 旧版在简称文本框里已手填的有效选项，按本次分工匹配保留。
  if (row.supplierContext && !overrides.supplierChoice && !codeChanged && row.supplierOptions.includes(overrides.supplierShortName)) {
    overrides.supplierChoice = { context: row.supplierContext, value: overrides.supplierShortName };
    delete overrides.supplierShortName;
  }
  const selected = selectedSupplier(row, overrides.supplierChoice);
  // 未选时不把不同供应商的分工差异误报为物料编码异常。
  if (row.supplierContext) candidates = selected ? supplierRows.filter(item => item.supplierShortName === selected) : [];
  const dimensionOrSource = (items, field, label, fallback) => {
    const value = unique(items, field, label);
    return value === null ? "" : value || (codeChanged ? "" : fallback || "");
  };
  const applicant = overrides.applicant ?? source.applicant ?? "";
  const automatic = {
    materialCode: materialCode || "", oaMaterialCode: source.oaMaterialCode || "",
    buyer: dimensionOrSource(candidates, "buyer", "采购下单人", source.buyer),
    supplierShortName: unique(candidates, "supplierShortName", "供应商") || "",
    sku: dimensionOrSource(products, "sku", "SKU", source.sku),
    materialName: dimensionOrSource(products, "materialName", "名称", source.materialName),
    productLine: unique(products, "productLine", "产品线"), salesSeries: unique(products, "salesSeries", "系列"),
    purchaseGroup: unique(products, "purchaseGroup", "采购组"),
    applicant, ...resolveSalesChannel(applicant, lookup.roster.byName.get(normalizeLookupKey(applicant)) || source.businessUnit || "", lookup.channels, overrides.channelChoice),
    purchaseEntity: source.purchaseEntity || "", oaProcessNo: source.oaProcessNo || "", stockReason: source.stockReason || "",
    requiredReadyDate: b2bDate(source.requiredReadyDate) || source.requiredReadyDate || "",
    deliveryDays: source.deliveryDays ?? "",
    supplierDeliveryDate: b2bDate(source.supplierDeliveryDate) || source.supplierDeliveryDate || "",
    supplierRemarks: source.supplierRemarks || "",
    ...(row.categoryId === "electronic" ? { specification: source.specification || "", unit: source.unit || "", purchaseOrderNo: source.purchaseOrderNo || "" } : {}),
    quantity: source.quantity || "",
    minimumOrderQuantity: unique(candidates, "minimumOrderQuantity", "起订量") || "", productionCycle: unique(candidates, "productionCycle", "生产周期") || "",
  };
  Object.assign(row, automatic, overrides);
  if (Object.hasOwn(overrides, "businessUnit")) row.businessUnit = normalizeBusinessUnit(row.businessUnit);
  if (row.categoryId === "electronic") {
    // 默认值不写入源数据或手填草稿，后续仍可批量更新或逐行清空。
    row.defaultFields = [];
    for (const [key, value] of Object.entries(ELECTRONIC_DEFAULTS)) {
      if (row[key] || Object.hasOwn(overrides, key)) continue;
      row[key] = value;
      row.defaultFields.push(key);
    }
  }
  if (row.supplierContext) row.supplierShortName = selected;
  row.supplierNames = supplierNamesForOrder(candidates, row.supplierContext ? selected : overrides.supplierShortName);
  applySingaporeOrder(row, lookup.singaporeIndex);
  if (row.channelContext && Object.hasOwn(overrides, "businessUnit")) {
    row.channelIssue = validSalesChannel(overrides.businessUnit) ? "" : "原人工填写已保留，但尚未明确销售渠道，请选择或补填。";
  }
  row.quantityNumber = getDemandRowQuantity([row.quantity], { quantity: 0 });
  if (Number.isFinite(row.quantityNumber)) row.quantity = String(row.quantityNumber);
  const minimumNumber = getDemandRowQuantity([row.minimumOrderQuantity], { quantity: 0 });
  row.minimumOrderStatus = getMinimumOrderStatus(row.quantityNumber, minimumNumber);
  row.materialCodeIssue = issues.join("；");
  row.materialCodeValid = supplierPending(row) ? "待核对" : !candidates.length ? "否" : issues.length ? "待核对" : "是";
  row.sourceRows = [{ sourceFile: row.sourceFile, sourceSheet: row.sourceSheet, sourceRowNumber: row.sourceRowNumber,
    sourceSlotId: row.sourceSlotId, applicant: row.applicant, oaProcessNo: row.oaProcessNo, oaMaterialCode: row.oaMaterialCode, quantityNumber: row.quantityNumber }];
  return row;
}

function b2bDate(value) {
  const text = String(value ?? "").trim();
  if (!text) return "";
  let match = text.match(/^(\d{4})[-/.年](\d{1,2})[-/.月](\d{1,2})日?$/);
  if (!match) { const us = text.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/); if (us) match = [us[0], us[3], us[1], us[2]]; }
  if (!match) return "";
  const [, y, m, d] = match.map(Number), date = new Date(Date.UTC(y, m - 1, d));
  return y >= 1900 && y <= 9999 && date.getUTCFullYear() === y && date.getUTCMonth() === m - 1 && date.getUTCDate() === d ? date.toISOString().slice(0, 10) : "";
}

function b2bValidationIssues() {
  if (!usesRowEditor()) return [];
  return state.demandRows.flatMap(row => {
    const issues = [];
    const add = (field, message) => issues.push({ rowId: row.rowId, field, message: `${row.sourceFile} / ${row.sourceSheet} 第 ${row.sourceRowNumber} 行：${message}` });
    if (!Number.isFinite(row.quantityNumber) || row.quantityNumber < 0) add("quantity", "数量需填写非负数，空白或异常值不能当作0。");
    if (row.minimumOrderQuantity !== "" && (!Number.isFinite(getDemandRowQuantity([row.minimumOrderQuantity], { quantity: 0 })) || Number(String(row.minimumOrderQuantity).replace(/,/g, "")) < 0)) add("minimumOrderQuantity", "起订量需填写非负数，或留空。");
    if (row.requiredReadyDate && !b2bDate(row.requiredReadyDate)) add("requiredReadyDate", "要求货好时间需填写完整有效日期，例如2026-12-01，或留空。");
    return issues;
  }).concat(supplierValidationIssues());
}

function calculateSupplierDeliveryDate(days, today = getBeijingToday()) {
  const text = String(days ?? "").trim();
  if (!/^\d+$/.test(text) || !Number.isSafeInteger(Number(text)) || !b2bDate(today)) return "";
  const date = new Date(today + "T00:00:00Z");
  date.setUTCDate(date.getUTCDate() + Number(text));
  return Number.isFinite(date.getTime()) && date.getUTCFullYear() <= 9999 ? date.toISOString().slice(0, 10) : "";
}

function supplierEditValues(key, value) {
  const text = String(value ?? "").trim();
  const values = { [key]: key === "supplierDeliveryDate" ? b2bDate(text) || text : text };
  // 只在填写天数时计算，保存后的交期不会随刷新日期顺延。
  if (key === "deliveryDays") {
    const date = calculateSupplierDeliveryDate(text);
    if (date) values.supplierDeliveryDate = date;
    values.supplierDeliveryDateCalculated = !!date;
  }
  if (key === "supplierDeliveryDate") values.supplierDeliveryDateCalculated = false;
  return values;
}

function supplierValidationIssues() {
  return state.demandRows.flatMap(row => {
    const issues = [];
    if (supplierPending(row)) issues.push({
      rowId: row.rowId || getSupplierRowId(row), field: "supplierShortName",
      message: `${row.sourceFile} / ${row.sourceSheet} 第 ${row.sourceRowNumber} 行：物料 ${row.materialCode || row.oaMaterialCode} 对应多个供应商，请在“供应商简称”列选择一家。`,
    });
    if (String(row.deliveryDays ?? "").trim() && !calculateSupplierDeliveryDate(row.deliveryDays)) issues.push({
      rowId: row.rowId || getSupplierRowId(row), field: "deliveryDays",
      message: `${row.sourceFile || "备货需求"} / ${row.sourceSheet || ""} 第 ${row.sourceRowNumber || ""} 行：交付天数需填写非负整数，并能计算出有效交期，或留空。`,
    });
    if (row.supplierDeliveryDate && !b2bDate(row.supplierDeliveryDate)) issues.push({
    rowId: row.rowId || getSupplierRowId(row), field: "supplierDeliveryDate",
    message: `${row.sourceFile || "备货需求"} / ${row.sourceSheet || ""} 第 ${row.sourceRowNumber || ""} 行：供应商反馈交期需填写完整有效日期，例如2026-12-01，或留空。`,
    });
    return issues;
  });
}

function allocationValidationIssues() { return usesRowEditor() ? b2bValidationIssues() : supplierValidationIssues(); }

function getSupplierRowId(row) {
  return JSON.stringify((row.sourceRows?.length ? row.sourceRows : [row]).map(source =>
    [source.sourceSlotId || "", source.sourceSheet || "", source.sourceRowNumber ?? "", source.oaMaterialCode || ""]
  ).sort((a, b) => JSON.stringify(a).localeCompare(JSON.stringify(b))));
}

function prepareSupplierChoice(row, candidates, materialCode, identity) {
  row.supplierOptions = uniqueSortedValues(candidates.map(item => item.supplierShortName));
  row.supplierContext = row.supplierOptions.length > 1 ? JSON.stringify([identity, materialCode, row.supplierOptions]) : "";
}

function selectedSupplier(row, choice) {
  return choice?.context === row.supplierContext && row.supplierOptions.includes(choice.value) ? choice.value : "";
}

function supplierPending(row) { return Boolean(row.supplierContext && !row.supplierShortName); }

function refreshRegularSupplier(row, value) {
  const selected = value ? row.supplierRows.filter(item => item.supplierShortName === value) : [];
  const minimums = uniqueSortedValues(selected.map(item => formatPlainNumber(forceDemandNumber(item.minimumOrderQuantity))));
  row.supplierShortName = value;
  row.supplierNames = value ? supplierNamesForOrder(selected) : [];
  row.buyer = joinUnique(selected.map(item => item.buyer));
  row.productionCycle = joinUnique(selected.map(item => item.productionCycle));
  row.minimumOrderQuantity = minimums.length === 1 ? minimums[0] : "";
  row.minimumOrderStatus = getMinimumOrderStatus(row.quantityNumber, forceDemandNumber(row.minimumOrderQuantity));
  row.materialCodeValid = value ? "是" : "待核对";
  row.purchaseEntity = row.originalPurchaseEntity;
  applySingaporeOrder(row, row.singaporeIndex);
}

function applySupplierChoice(rowId, value) {
  const row = state.demandRows.find(item => (item.rowId || getSupplierRowId(item)) === rowId);
  if (!row?.supplierContext || (value && !row.supplierOptions.includes(value))) return;
  const supplierChoice = { context: row.supplierContext, value };
  if (usesRowEditor()) {
    delete row.overrides.supplierShortName;
    row.overrides.supplierChoice = supplierChoice;
    refreshB2bRow(row);
  } else {
    row.supplierSourceOverrides ||= {};
    for (const source of row.sourceRows) {
      const id = getSupplierRowId(source);
      row.supplierSourceOverrides[id] = { ...(row.supplierSourceOverrides[id] || row.supplierOverrides), supplierChoice };
    }
    refreshRegularSupplier(row, value);
  }
  saveCurrentDraft();
  rebuildFilterOptions(); pruneFilterSelections(); renderDemandDashboard();
}

function applySupplierEdit(rowId, key, value, render = true) {
  if (!["deliveryDays", "supplierDeliveryDate", "supplierRemarks"].includes(key)) return;
  const row = state.demandRows.find(item => getSupplierRowId(item) === rowId);
  if (!row) return;
  const values = supplierEditValues(key, value);
  row.supplierOverrides = { ...row.supplierOverrides, ...values };
  row.supplierSourceOverrides ||= {};
  for (const source of row.sourceRows?.length ? row.sourceRows : [row]) {
    const id = getSupplierRowId(source);
    row.supplierSourceOverrides[id] = { ...(row.supplierSourceOverrides[id] || row.supplierOverrides), ...values };
  }
  Object.assign(row, row.supplierOverrides);
  saveCurrentDraft();
  if (render) renderDemandDashboard();
}

function applyB2bEdit(rowId, key, value, render = true) {
  if (!usesRowEditor() || B2B_READONLY.has(key) || !getEditorColumns().some(column => column.key === key)) return;
  const row = state.demandRows.find(item => item.rowId === rowId);
  if (!row || isLockedPurchaseEntity(row, key)) return;
  const text = String(value ?? "").trim();
  if (row.overrides.bulkFilled) delete row.overrides.bulkFilled[key];
  Object.assign(row.overrides, key === "requiredReadyDate" ? { [key]: b2bDate(text) || text } : supplierEditValues(key, text));
  refreshB2bRow(row);
  saveCurrentDraft();
  if (render) { rebuildFilterOptions(); pruneFilterSelections(); renderDemandDashboard(); }
}

function applyB2bBulk(values) {
  if (!usesRowEditor()) return;
  const electronic = state.activeCategory === "electronic";
  for (const row of state.demandRows) {
    for (const key of B2B_BULK_KEYS) {
      if (isLockedPurchaseEntity(row, key)) continue;
      const text = String(values[key] ?? "").trim();
      if (!text) continue;
      // 电控订单可更新默认值和此前批量填写的值，逐行修改后不再联动。
      const replaceable = electronic && (row.overrides.bulkFilled?.[key] || row.defaultFields?.includes(key));
      if (String(row[key] ?? "").trim() && !replaceable) continue;
      row.overrides[key] = key === "requiredReadyDate" ? b2bDate(text) || text : text;
      if (electronic) (row.overrides.bulkFilled ??= {})[key] = true;
    }
    refreshB2bRow(row);
  }
  saveCurrentDraft();
  rebuildFilterOptions(); pruneFilterSelections(); renderDemandDashboard();
}

function getEffectiveDemandRows() { return state.demandRows; }

function mergeDemandRowsByMaterial(rows, categoryId = "regular") {
  const groups = new Map();
  rows.forEach((row) => {
    // 不同要求货好时间分别成行；常规备货还需同 OA，缺失编号逐行保留。
    const materialKey = normalizeLookupKey(row.materialCode);
    const readyDate = b2bDate(row.requiredReadyDate) || String(row.requiredReadyDate ?? "").trim();
    const processNo = String(row.oaProcessNo ?? "").trim();
    const missingProcessNo = !processNo || /^[/／\-—]+$/.test(processNo);
    const key = materialKey && !row.channelIssue && !(categoryId === "regular" && missingProcessNo)
      ? JSON.stringify([normalizeLookupKey(row.businessUnit), materialKey, readyDate, ...(categoryId === "regular" ? [processNo] : [])]) : Symbol();
    if (!groups.has(key)) groups.set(key, []);
    groups.get(key).push(row);
  });
  return [...groups.values()].map((items) => {
    const merged = { ...items[0], requiredReadyDate: b2bDate(items[0].requiredReadyDate) || String(items[0].requiredReadyDate ?? "").trim() };
    const fields = new Set([
      ...DETAIL_COLUMNS.map((column) => column.key),
      ...FILTER_DEFINITIONS.map((filter) => filter.key),
      "oaMaterialCode",
    ]);
    fields.forEach((key) => {
      if (["businessUnit", "materialCode", "requiredReadyDate", "quantity", "minimumOrderStatus"].includes(key)) return;
      const values = [...new Set(items.map((row) => String(row[key] ?? "").trim()).filter(Boolean))];
      merged[key] = values.join(key === "oaProcessNo" ? "/" : "、");
    });
    // 任一来源数量缺失时，不把部分合计当成完整需求量。
    const sum = items.every((row) => Number.isFinite(row.quantityNumber))
      ? items.reduce((total, row) => total + row.quantityNumber, 0)
      : NaN;
    merged.quantityNumber = Number.isFinite(sum) ? sum : NaN;
    merged.quantity = formatPlainNumber(merged.quantityNumber);
    const minimum = merged.minimumOrderQuantity === "" ? NaN : Number(merged.minimumOrderQuantity);
    merged.minimumOrderStatus = getMinimumOrderStatus(merged.quantityNumber, minimum);
    merged.supplierNames = uniqueSortedValues(items.flatMap(row => row.supplierNames || []));
    merged.supplierRows = items.flatMap(row => row.supplierRows || []);
    merged.sourceRows = items.map((row) => ({
      sourceFile: row.sourceFile,
      sourceSheet: row.sourceSheet,
      sourceSlotId: row.sourceSlotId,
      sourceRowNumber: row.sourceRowNumber,
      applicant: row.applicant,
      oaProcessNo: row.oaProcessNo,
      oaMaterialCode: row.oaMaterialCode,
      quantityNumber: row.quantityNumber,
      channelContext: row.channelContext,
    }));
    return merged;
  });
}

async function readTableRows(record, preferredSheetName = "", onlyExactSheet = false, preserveSourceRows = false, b2bValues = false) {
  if (!record) return [];
  if (acceptsMultipleFiles(record.id) && record.files?.length) {
    const tables = [];
    for (const [index, file] of record.files.entries()) {
      // 文件索引隔离同名工作表、同行号的手填交期和备注；整组随上传一起保存。
      const items = await readTableRows({ ...record, files: undefined, file, name: file.name, id: `${record.id}:${index}` }, preferredSheetName, onlyExactSheet, preserveSourceRows, b2bValues);
      if (b2bValues === "electronic") {
        if (!items.some(({ rows }) => findEditorHeaderIndex(rows, true) >= 0)) {
          throw new Error(`${file.name}：未找到电控部门订单表头，请检查“需求数量／数量”和物料编码／SKU／名称后重新上传整组文件。`);
        }
      } else if (!items.some(({ rows }) => rows.some(row => [...TABLE_FIELD_ALIASES.demandMaterialCode, "正确物料编码", "备货OA物料编码"].some(header => findExactHeaderColumnIndex(row, header) !== undefined)))) {
        throw new Error(`${file.name}：未找到备货需求物料编码表头，请检查文件后重新上传；本次所选文件尚未完成整理。`);
      }
      tables.push(...items);
    }
    return tables;
  }
  let workbook;
  try { workbook = await readWorkbook(record.file, b2bValues); }
  catch (error) { throw new Error(`${record.name}：文件读取失败，请用 WPS/Excel 检查后重新上传。`); }
  if (onlyExactSheet && !workbook.SheetNames.includes(preferredSheetName)) {
    throw new Error(`${record.name}：缺少“${preferredSheetName}”工作表，请上传正确文件；不会读取其他 sheet`);
  }
  const sheetNames = onlyExactSheet ? [preferredSheetName] : getOrderedSheetNames(workbook, preferredSheetName);
  return sheetNames.map((sheetName) => ({
    ...readAllocationSheet(workbook.Sheets[sheetName], preserveSourceRows, b2bValues, workbook.Workbook?.WBProps?.date1904),
    source: {
      fileName: record.name,
      slotId: record.id,
      uploadId: record.uploadId || record.savedAt,
      sheetName,
    },
  })).filter((table) => table.rows.length);
}

function getOrderedSheetNames(workbook, preferredSheetName) {
  const sheetNames = workbook.SheetNames || [];
  if (!preferredSheetName) return sheetNames;
  const preferred = sheetNames.find((sheetName) => sheetName === preferredSheetName)
    || sheetNames.find((sheetName) => sheetName.includes(preferredSheetName));
  if (!preferred) return sheetNames;
  return [preferred, ...sheetNames.filter((sheetName) => sheetName !== preferred)];
}

async function readWorkbook(file, cellNF = false) {
  const extension = String(file?.name || "").split(".").pop()?.toLowerCase();
  if (extension === "csv") {
    return window.XLSX.read(await file.text(), {
      type: "string",
      raw: false,
      cellText: true,
      cellNF,
    });
  }
  return window.XLSX.read(await file.arrayBuffer(), {
    type: "array",
    cellText: true,
    cellStyles: true,
    cellNF,
    sheetStubs: cellNF === "electronic",
  });
}

function readAllocationSheet(sheet, preserveSourceRows, b2bValues, date1904) {
  if (!b2bValues) return { rows: sheetToRows(sheet, preserveSourceRows) };
  const rows = sheetToRows(sheet, true), totalRows = new Set();
  const electronic = b2bValues === "electronic", b2b = b2bValues === "b2b";
  const numericValues = b2bValues === true || electronic || b2b;
  const hi = electronic || b2b ? findEditorHeaderIndex(rows, electronic) : findHeaderRowIndex(rows, ["数量", "起订量", "备货OA物料编码", "正确物料编码", "物料编码", "SKU", "产品名称"]);
  const numberHeaders = ["数量", "起订量", "起订数量", "最小起订量", "MOQ"];
  if (electronic) numberHeaders.push("需求数量");
  if (b2b) numberHeaders.push("数量（个）");
  const numericNames = new Set(numberHeaders.map(normalizeDemandHeader));
  const numberColumns = new Set((rows[hi] || []).flatMap((value, c) => numericNames.has(normalizeDemandHeader(value)) ? [c] : []));
  // range: 0 保留源行号，但装箱明细可能从 B 列起，数组的首列仍是下标 0。
  const firstColumn = b2b && sheet?.["!ref"] ? window.XLSX.utils.decode_range(sheet["!ref"]).s.c : 0;
  for (const [address, cell] of Object.entries(sheet || {})) {
    if (address.startsWith("!")) continue;
    const { r, c: absoluteColumn } = window.XLSX.utils.decode_cell(address);
    const c = absoluteColumn - firstColumn;
    if (!rows[r] || r <= hi) continue;
    if (numberColumns.has(c) && (numericValues || normalizeDemandHeader(rows[hi][c]) === "数量")) {
      // Values, not display strings: 1.25 formatted as "0" must remain 1.25.
      if (cell.t === "n" && Number.isFinite(cell.v)) rows[r][c] = cell.v;
      if (electronic && (cell.t === "e" || cell.f && (cell.t === "z" || cell.v == null || cell.v === ""))) rows[r][c] = "#公式结果异常";
      if (/^\s*(?:_xlfn\.)?(?:SUM|SUBTOTAL|AGGREGATE)\s*\(/i.test(String(cell.f || "").replace(/^=/, ""))) totalRows.add(r + 1);
    } else if (cell.t === "n" && window.XLSX.SSF.is_date(cell.z || "") && (numericValues || normalizeDemandHeader(rows[hi]?.[c]) === "供应商反馈交期")) {
      const date = window.XLSX.SSF.parse_date_code(cell.v, { date1904: Boolean(date1904) });
      if (date) rows[r][c] = `${String(date.y).padStart(4, "0")}-${String(date.m).padStart(2, "0")}-${String(date.d).padStart(2, "0")}`;
    }
  }
  return { rows, totalRows };
}

function sheetToRows(sheet, preserveSourceRows = false) {
  if (!sheet) return [];
  return window.XLSX.utils.sheet_to_json(sheet, {
    header: 1,
    defval: "",
    blankrows: preserveSourceRows,
    ...(preserveSourceRows ? { range: 0 } : {}),
    raw: false,
  });
}

function buildCategoryIndex(tables) {
  const byMaterial = new Map();
  tables.forEach(({ rows }) => {
    const headerIndex = findHeaderRowIndex(rows, ["物料编码", "识别码", "SKU", "销售产品线", "销售系列", "采购分组", "采购组", "金蝶名称"]);
    const columnMap = headerIndex >= 0
      ? buildColumnMapByAliases(rows[headerIndex], {
        materialCode: ["物料编码", "识别码", "物料编号", "商品编码", "存货编码", "产品编码"],
        sku: ["SKU", "sku", "Sku"],
        productLine: TABLE_FIELD_ALIASES.productLine,
        salesSeries: TABLE_FIELD_ALIASES.salesSeries,
        purchaseGroup: TABLE_FIELD_ALIASES.purchaseGroup,
        materialName: ["金蝶名称", "物料名称", "物料名", "商品名称", "品名", "产品名称"],
      })
      : {};
    const startIndex = headerIndex >= 0 ? headerIndex + 1 : 0;
    rows.slice(startIndex).forEach((row) => {
      const materialCode = getCellValue(row, 0) || getCellValue(row, columnMap.materialCode);
      const materialKey = normalizeLookupKey(materialCode);
      if (!materialKey) return;
      byMaterial.set(materialKey, {
        sku: getCellValue(row, 2) || getCellValue(row, columnMap.sku),
        productLine: getCellValue(row, columnMap.productLine ?? 6),
        salesSeries: getCellValue(row, columnMap.salesSeries ?? 7),
        purchaseGroup: getCellValue(row, 21) || getCellValue(row, columnMap.purchaseGroup),
        materialName: getCellValue(row, columnMap.materialName ?? 3),
      });
    });
  });
  return { byMaterial };
}

function buildPurchaseDivisionIndex(tables) {
  const byMaterial = new Map();
  const byGroupMaterial = new Map();
  const materialCodes = new Set();
  let usesCorrectedCodes = false;
  tables.forEach(({ rows, source }) => {
    const headerIndex = findHeaderRowIndex(rows, [
      ...TABLE_FIELD_ALIASES.divisionPurchaseGroup,
      ...TABLE_FIELD_ALIASES.divisionMaterialCode,
      "备货OA物料编码", "正确物料编码",
      ...TABLE_FIELD_ALIASES.divisionBuyer,
      ...TABLE_FIELD_ALIASES.divisionSupplier,
    ]);
    if (headerIndex < 0) return;
    const columnMap = buildColumnMapByAliases(rows[headerIndex], {
      purchaseGroup: TABLE_FIELD_ALIASES.divisionPurchaseGroup,
      buyer: TABLE_FIELD_ALIASES.divisionBuyer,
      supplierShortName: TABLE_FIELD_ALIASES.divisionSupplier,
      minimumOrderQuantity: ["起订量", "起订数量", "最小起订量", "最低起订量", "起订单量", "MOQ"],
    });
    const shortNameColumn = findExactHeaderColumnIndex(rows[headerIndex], "供应商简称")
      ?? findExactHeaderColumnIndex(rows[headerIndex], "供应商短名称");
    columnMap.supplierShortName = shortNameColumn ?? columnMap.supplierShortName;
    columnMap.materialCode = findOaMaterialCodeColumn(rows[headerIndex], TABLE_FIELD_ALIASES.divisionMaterialCode);
    const correctCodeColumn = findExactHeaderColumnIndex(rows[headerIndex], "正确物料编码");
    columnMap.productionCycle = findExactHeaderColumnIndex(rows[headerIndex], "生产周期");
    const correctedFormat = correctCodeColumn !== undefined || findExactHeaderColumnIndex(rows[headerIndex], "备货OA物料编码") !== undefined;
    usesCorrectedCodes ||= correctedFormat;
    if (columnMap.materialCode === undefined) return;
    columnMap.supplierName = rows[headerIndex].findIndex(header =>
      ["供应商全称", "供应商名称", "供应商"].includes(normalizeDemandHeader(header))
    );

    rows.slice(headerIndex + 1).forEach((row, index) => {
      const materialCode = getCellValue(row, columnMap.materialCode);
      const materialKey = normalizeLookupKey(materialCode);
      if (!materialKey) return;
      const item = {
        purchaseGroup: getCellValue(row, columnMap.purchaseGroup),
        materialCode,
        correctMaterialCode: correctedFormat ? getCellValue(row, correctCodeColumn) : materialCode,
        mappingIssue: correctedFormat && correctCodeColumn === undefined ? "分工表缺少“正确物料编码”列"
          : correctedFormat && !getCellValue(row, correctCodeColumn) ? "分工表“正确物料编码”为空" : "",
        sourceLocation: `${source?.fileName || "Dim-采购部分工明细"} / ${source?.sheetName || "产品线明细"} 第 ${headerIndex + index + 2} 行`,
        buyer: getCellValue(row, columnMap.buyer),
        supplierShortName: getCellValue(row, columnMap.supplierShortName),
        supplierName: getCellValue(row, columnMap.supplierName),
        minimumOrderQuantity: getCellValue(row, columnMap.minimumOrderQuantity),
        productionCycle: getCellValue(row, columnMap.productionCycle),
      };
      materialCodes.add(materialKey);
      const names = shortNameColumn === undefined ? [] : splitMultiValue(item.supplierShortName.replace(/[／|｜\r\n]/g, "、"));
      const fullNames = names.length > 1 ? splitMultiValue(item.supplierName.replace(/[／|｜\r\n]/g, "、")) : [];
      (names.length ? names : [item.supplierShortName]).forEach((name, i) => {
        const candidate = { ...item, supplierShortName: name,
          supplierName: names.length <= 1 ? item.supplierName : fullNames.length === names.length ? fullNames[i] : "" };
        pushMapArray(byMaterial, materialKey, candidate);
        pushMapArray(byGroupMaterial, makeGroupMaterialKey(item.purchaseGroup, materialCode), candidate);
      });
    });
  });
  return { byMaterial, byGroupMaterial, materialCodes, usesCorrectedCodes, identity: tables[0]?.source?.uploadId || "" };
}

function buildSingaporeIndex(tables) {
  const pairs = new Map();
  let foundHeader = false;
  for (const { rows, source } of tables) {
    const headerIndex = rows.findIndex(row =>
      row.some(header => ["供应商名称", "供应商全称", "供应商"].includes(normalizeDemandHeader(header))) &&
      row.some(header => ["系列", "销售系列", "产品系列"].includes(normalizeDemandHeader(header)))
    );
    if (headerIndex < 0) continue;
    foundHeader = true;
    const supplierColumn = rows[headerIndex].findIndex(header => ["供应商名称", "供应商全称", "供应商"].includes(normalizeDemandHeader(header)));
    const seriesColumn = rows[headerIndex].findIndex(header => ["系列", "销售系列", "产品系列"].includes(normalizeDemandHeader(header)));
    rows.slice(headerIndex + 1).forEach((row, index) => {
      const supplier = normalizeLookupKey(getCellValue(row, supplierColumn));
      const series = normalizeLookupKey(getCellValue(row, seriesColumn));
      if (!supplier && !series) return;
      if (!supplier || !series) throw new Error(`${source?.fileName || "新加坡公司明细"} / ${source?.sheetName || ""} 第 ${headerIndex + index + 2} 行：供应商名称或系列为空，请补齐后重新上传`);
      if (!pairs.has(supplier)) pairs.set(supplier, new Set());
      pairs.get(supplier).add(series);
    });
  }
  if (!foundHeader) throw new Error("新加坡公司明细：未找到“供应商名称”和“系列”表头，请检查后重新上传");
  return pairs;
}

function supplierNamesForOrder(candidates, editedName) {
  if (editedName !== undefined) {
    // 手改供应商后只使用当前选择对应的全称，不能沿用上一家供应商。
    const key = normalizeLookupKey(editedName);
    if (!key) return [];
    candidates = candidates.filter(item => normalizeLookupKey(item.supplierShortName) === key || normalizeLookupKey(item.supplierName) === key);
    if (!candidates.length) return [editedName];
  }
  return uniqueSortedValues(candidates.map(item => item.supplierName || item.supplierShortName));
}

function isLockedPurchaseEntity(row, key) {
  return key === "purchaseEntity" && row.singaporeOrder === "是";
}

function applySingaporeOrder(row, index) {
  row.singaporeOrder = getSingaporeOrderStatus(row, index);
  // 仅覆盖当次结果，原始主体和人工草稿保留，名录变更或移除后可恢复。
  if (row.singaporeOrder === "是") row.purchaseEntity = SINGAPORE_PURCHASE_ENTITY;
}

function getSingaporeOrderStatus(row, index) {
  if (!index) return "";
  const suppliers = row.supplierNames || [];
  const series = normalizeLookupKey(row.salesSeries);
  if (!suppliers.length || !series) return "待核对";
  const matched = suppliers.map(name => Boolean(index.get(normalizeLookupKey(name))?.has(series)));
  if (matched.every(Boolean)) return "是";
  return matched.some(Boolean) ? "待核对" : "否";
}

function buildMinimumOrderIndex(tables) {
  const byMaterial = new Map();
  tables
    .filter((table) => String(table.source?.sheetName || "").trim() === "产品线明细")
    .forEach(({ rows }) => {
      const headerIndex = findHeaderRowIndex(rows, TABLE_FIELD_ALIASES.divisionMaterialCode, 1);
      if (headerIndex < 0) return;
      const columnMap = buildColumnMapByAliases(rows[headerIndex], {
        minimumOrderQuantity: ["起订量", "起订数量", "最小起订量", "最低起订量", "起订单量", "MOQ"],
      });
      columnMap.materialCode = findOaMaterialCodeColumn(rows[headerIndex], TABLE_FIELD_ALIASES.divisionMaterialCode);
      if (columnMap.materialCode === undefined || columnMap.minimumOrderQuantity === undefined) return;
      rows.slice(headerIndex + 1).forEach((row) => {
        const materialKey = normalizeLookupKey(getCellValue(row, columnMap.materialCode));
        if (!materialKey) return;
        const minimumOrderQuantity = forceDemandNumber(row?.[columnMap.minimumOrderQuantity]);
        if (Number.isFinite(minimumOrderQuantity)) byMaterial.set(materialKey, minimumOrderQuantity);
      });
    });
  return { byMaterial };
}

function getMinimumOrderStatus(quantityNumber, minimumOrderQuantityNumber) {
  if (!Number.isFinite(quantityNumber) || !Number.isFinite(minimumOrderQuantityNumber)) return "";
  return quantityNumber >= minimumOrderQuantityNumber ? "满足" : "不满足";
}

function buildRosterIndex(tables) {
  const byName = new Map();
  tables.forEach(({ rows }) => {
    rows.forEach((row) => {
      const name = getCellValue(row, 0);
      const businessUnit = getCellValue(row, 1);
      const nameKey = normalizeLookupKey(name);
      if (!nameKey || !businessUnit || normalizeDemandHeader(name) === "姓名") return;
      byName.set(nameKey, businessUnit);
    });
  });
  return { byName };
}

// 常规备货和配件未匹配花名册时，仅认需求表中的全球招商事业部及其别名。
function normalizeBusinessUnit(value, fallback = value) {
  return ["dmebu", "全球招商事业部"].includes(normalizeLookupKey(value)) ? "全球招商事业部" : fallback;
}

function validSalesChannel(value) {
  const text = String(value ?? "").trim();
  return Boolean(text) && !/^[#\/／\-—]/.test(text) && !["海外事业一部", "无", "待确认", "待核对", "未匹配"].includes(text);
}

function buildSalesChannelIndex(tables, record = {}) {
  const byName = new Map(); let found = false;
  for (const { rows, source = {} } of tables) {
    const headers = ["事业部", "销售分渠道", "运营"];
    const hi = rows.findIndex(row => headers.every(header => findExactHeaderColumnIndex(row, header) !== undefined));
    if (hi < 0) continue;
    const cols = headers.map(header => {
      if (rows[hi].filter(value => normalizeDemandHeader(value) === normalizeDemandHeader(header)).length !== 1) throw new Error(`重复表头“${header}”`);
      return findExactHeaderColumnIndex(rows[hi], header);
    });
    found = true;
    rows.slice(hi + 1).forEach((row, offset) => {
      if (getCellValue(row, cols[0]) !== "海外事业一部") return;
      const name = getCellValue(row, cols[2]), value = getCellValue(row, cols[1]);
      if (!validSalesChannel(name)) return;
      const key = normalizeLookupKey(name);
      if (!byName.has(key)) byName.set(key, { values: [], incomplete: false, sources: [] });
      const match = byName.get(key);
      if (validSalesChannel(value)) match.values.push(value); else match.incomplete = true;
      match.sources.push(`${source.fileName || record.name || "销售渠道表"} / ${source.sheetName || ""} 第 ${hi + offset + 2} 行`);
    });
  }
  if (!found) throw new Error("找不到表头：事业部、销售分渠道、运营");
  for (const match of byName.values()) match.values = uniqueSortedValues(match.values);
  return { byName, identity: record.uploadId || record.savedAt || record.name || "" };
}

function resolveSalesChannel(applicant, department, channels, choice) {
  const result = { businessUnit: normalizeBusinessUnit(department), channelCandidates: [], channelIssue: "", channelContext: "" };
  if (!channels || department !== "海外事业一部") return result;
  const match = channels.byName.get(normalizeLookupKey(applicant));
  // 仅展示和分组使用统一名称，草稿仍用原表候选值识别，保留之前的人工选择。
  const raw = match?.values || [];
  const candidates = uniqueSortedValues(raw.map(value => normalizeBusinessUnit(value)));
  result.channelCandidates = candidates;
  result.channelContext = JSON.stringify([normalizeLookupKey(applicant), department, channels.identity, raw, Boolean(match?.incomplete)]);
  if (choice?.context === result.channelContext && validSalesChannel(choice.value)) result.businessUnit = normalizeBusinessUnit(choice.value.trim());
  else if (candidates.length === 1 && !match.incomplete) result.businessUnit = candidates[0];
  else result.channelIssue = `${candidates.length ? "销售渠道不唯一或存在空白／占位记录，请逐笔确认" : "未匹配到明确销售渠道，请补填"}；当前保留海外事业一部。${match?.sources.join("；") || "请检查渠道表运营姓名是否与申请人一致。"}`;
  return result;
}

async function applyChannelChoice(rowId, value, refresh = true) {
  const row = state.demandRows.find(item => (item.rowId || getSupplierRowId(item)) === rowId);
  if (!row?.channelContext) return;
  const choice = context => ({ context, value: String(value ?? "").trim() });
  if (usesRowEditor()) {
    delete row.overrides.businessUnit;
    if (row.overrides.bulkFilled) delete row.overrides.bulkFilled.businessUnit;
    row.overrides.channelChoice = choice(row.channelContext);
    refreshB2bRow(row);
  } else {
    row.supplierSourceOverrides ||= {};
    for (const source of row.sourceRows || [row]) {
      const id = getSupplierRowId(source);
      row.supplierSourceOverrides[id] = { ...(row.supplierSourceOverrides[id] || row.supplierOverrides), channelChoice: choice(source.channelContext || row.channelContext) };
    }
  }
  saveCurrentDraft();
  if (refresh) await refreshDemandDashboard({ preserveEdits: true });
}

function renderChannelCell(row) {
  const id = escapeHtml(row.rowId || getSupplierRowId(row));
  const value = row.channelIssue ? "" : row.businessUnit;
  const options = uniqueSortedValues([...row.channelCandidates, ...(validSalesChannel(value) ? [value] : [])]);
  const control = options.length
    ? `<select class="b2b-cell-input" data-channel-row="${id}" aria-label="${escapeHtml(row.applicant)} 销售渠道"><option value="">请选择销售渠道</option>${options.map(item => `<option value="${escapeHtml(item)}"${item === value ? " selected" : ""}>${escapeHtml(item)}</option>`).join("")}</select>`
    : `<input class="b2b-cell-input" data-channel-row="${id}" aria-label="${escapeHtml(row.applicant)} 销售渠道" placeholder="填写明确的销售渠道" value="${escapeHtml(value)}" />`;
  return `<td>${control}${row.channelIssue ? `<small class="source-note">${escapeHtml(row.channelIssue)}</small>` : ""}</td>`;
}

function findHeaderRowIndex(rows, aliases, minimumScore = 2) {
  let bestIndex = -1;
  let bestScore = 0;
  const normalizedAliases = aliases.map(normalizeDemandHeader).filter(Boolean);
  rows.slice(0, 30).forEach((row, index) => {
    const normalizedHeaders = row.map(normalizeDemandHeader);
    const score = normalizedHeaders.filter((header) =>
      header && normalizedAliases.some((alias) => header === alias || header.includes(alias) || alias.includes(header))
    ).length;
    if (score > bestScore) {
      bestIndex = index;
      bestScore = score;
    }
  });
  return bestScore >= minimumScore ? bestIndex : -1;
}

function buildColumnMapByAliases(headerRow = [], aliasMap = {}) {
  const normalizedHeaders = headerRow.map(normalizeDemandHeader);
  const columnMap = {};
  Object.entries(aliasMap).forEach(([key, aliases]) => {
    const normalizedAliases = aliases.map(normalizeDemandHeader).filter(Boolean);
    const exactIndex = normalizedHeaders.findIndex((header) => normalizedAliases.includes(header));
    if (exactIndex >= 0) {
      columnMap[key] = exactIndex;
      return;
    }

    const looseIndex = normalizedHeaders.findIndex((header) =>
      header && normalizedAliases.some((alias) => alias && (header.includes(alias) || alias.includes(header)))
    );
    if (looseIndex >= 0) columnMap[key] = looseIndex;
  });
  return columnMap;
}

function findExactHeaderColumnIndex(headerRow = [], headerName) {
  const normalizedHeaderName = normalizeDemandHeader(headerName);
  const index = headerRow.findIndex((header) => normalizeDemandHeader(header) === normalizedHeaderName);
  return index >= 0 ? index : undefined;
}

function findOaMaterialCodeColumn(headerRow, aliases) {
  const explicitColumn = findExactHeaderColumnIndex(headerRow, "备货OA物料编码");
  if (explicitColumn !== undefined) return explicitColumn;
  // 排除正确编码列，避免旧别名的模糊匹配把它当成 OA 原编码。
  const originalHeaders = headerRow.map(header => normalizeDemandHeader(header) === "正确物料编码" ? "" : header);
  return buildColumnMapByAliases(originalHeaders, { materialCode: aliases }).materialCode;
}

function normalizeDemandHeader(value) {
  return String(value ?? "")
    .trim()
    .replace(/\s+/g, "")
    .replace(/[()[\]{}（）【】<>《》:：]/g, "")
    .toLowerCase();
}

function getCellValue(row, columnIndex) {
  if (columnIndex === undefined || columnIndex < 0) return "";
  return String(row?.[columnIndex] ?? "").trim();
}

function getDemandRowQuantity(row, columnMap) {
  const value = row?.[columnMap.quantity];
  if (typeof value === "number") return Number.isFinite(value) ? value : NaN;
  const text = String(value ?? "").trim();
  if (!/^[+-]?(?:\d+|\d{1,3}(?:,\d{3})+)(?:\.\d+)?$/.test(text)) return NaN;
  const number = Number(text.replace(/,/g, ""));
  return Number.isFinite(number) ? number : NaN;
}

function findDemandQuantityColumnIndex(headerRow, columnMap, headerName = "数量") {
  const quantityName = normalizeDemandHeader(headerName);
  const quantityColumns = headerRow.flatMap((header, index) =>
    normalizeDemandHeader(header) === quantityName ? [index] : []
  );
  if (quantityColumns.length === 1) return quantityColumns[0];
  // OA 导出同时包含调库存数量和备货明细数量，后者紧邻货好时间。
  const detailQuantityIndex = columnMap.requiredReadyDate - 1;
  return quantityColumns.includes(detailQuantityIndex) ? detailQuantityIndex : undefined;
}

function normalizeLookupKey(value) {
  return String(value ?? "").trim().replace(/\s+/g, "").toLowerCase();
}

function makeGroupMaterialKey(purchaseGroup, materialCode) {
  return `${normalizeLookupKey(purchaseGroup)}|${normalizeLookupKey(materialCode)}`;
}

function pushMapArray(map, key, value) {
  if (!key) return;
  if (!map.has(key)) map.set(key, []);
  map.get(key).push(value);
}

function joinUnique(values) {
  return uniqueSortedValues(values).join("、");
}

function forceDemandNumber(value) {
  if (typeof value === "number") return Number.isFinite(value) ? value : NaN;
  const match = String(value ?? "").replace(/,/g, "").match(/-?\d+(?:\.\d+)?/);
  if (!match) return NaN;
  const number = Number(match[0]);
  return Number.isFinite(number) ? number : NaN;
}

function formatPlainNumber(value) {
  if (!Number.isFinite(value)) return "";
  return Number.isInteger(value) ? String(value) : String(Number(value.toFixed(6)));
}

function isSupportedTableFile(fileName) {
  return /\.(xlsx|xlsm|xls|csv)$/i.test(String(fileName || ""));
}

function rebuildFilterOptions() {
  state.filterOptions = Object.fromEntries(
    FILTER_DEFINITIONS.map((filter) => [
      filter.key,
      uniqueSortedValues(getRowsForFilterOptions(filter.key).flatMap((row) => getRowFilterValues(row, filter.key))),
    ])
  );
}

function getRowsForFilterOptions(targetKey) {
  // 不限制当前筛选器自身，保留同一条件继续多选的能力。
  const linkedKeys = FILTER_DEFINITIONS.map(filter => filter.key).filter(key => key !== targetKey);
  return state.demandRows.filter((row) =>
    linkedKeys.every((key) => {
      const selected = state.filters.get(key);
      if (!selected?.size) return true;
      return getRowFilterValues(row, key).some((value) => selected.has(value));
    })
  );
}

function uniqueSortedValues(values) {
  return [...new Set(values.map((value) => String(value ?? "").trim()).filter(Boolean))]
    .sort((a, b) => a.localeCompare(b, "zh-CN", { numeric: true }));
}

function pruneFilterSelections() {
  FILTER_DEFINITIONS.forEach((filter) => {
    const options = new Set(state.filterOptions[filter.key] || []);
    const selected = state.filters.get(filter.key) || new Set();
    state.filters.set(filter.key, new Set([...selected].filter((value) => options.has(value))));
  });
  rebuildFilterOptions();
}

function resetAllFilterState() {
  FILTER_DEFINITIONS.forEach((filter) => state.filters.set(filter.key, new Set()));
  state.filterOptions = Object.fromEntries(FILTER_DEFINITIONS.map((filter) => [filter.key, []]));
}

function renderShell() {
  const b2b = usesRowEditor();
  for (const element of [els.b2bBulkFields, els.b2bEditHint, els.b2bFieldSources]) if (element) element.hidden = !b2b;
  for (const element of [els.regularPurchaseEntityField, els.regularFieldSources]) if (element) element.hidden = b2b;
  const bulkLabel = state.activeCategory === "electronic" ? "批量填充或更新" : "批量补充空白";
  els.b2bBulkFields?.setAttribute("aria-label", currentCategory().label + bulkLabel);
  if (els.applyB2bBulkButton) els.applyB2bBulkButton.textContent = bulkLabel;
  const ruleTitle = document.querySelector("#b2bFieldSourceTitle");
  if (ruleTitle) ruleTitle.textContent = currentCategory().label + "字段来源与编辑规则";
  const electronicRules = document.querySelector("#electronicRules");
  if (electronicRules) electronicRules.hidden = state.activeCategory !== "electronic";
  els.b2bBulkFields?.querySelectorAll("[data-b2b-bulk]").forEach(input => { input.value = state.b2bBulkValues[input.dataset.b2bBulk] || ""; });
  if (els.slotCount) els.slotCount.textContent = String(currentSlots().length);
  if (els.uploadedCount) els.uploadedCount.textContent = String(countUploadedRecords());
  if (els.appliedCount) els.appliedCount.textContent = String(countAppliedRecords());
  if (els.sourceNote) els.sourceNote.textContent = `最近上传（浏览器已保存）｜引用时间：${getLatestAppliedTime()}`;
  if (els.slotGrid) els.slotGrid.innerHTML = slots.filter(slot => !DEMAND_CATEGORIES.some(category => category.slotId === slot.id)).map(renderSlot).join("");
  if (els.demandSlot) els.demandSlot.innerHTML = renderSlot({ id: currentCategory().slotId, label: currentCategory().label + "备货需求表" });
  if (els.activeCategoryName) els.activeCategoryName.textContent = currentCategory().label;
  if (els.purchaseEntityInput) els.purchaseEntityInput.value = state.purchaseEntityOverride;
  if (els.filenameShortNameInput) els.filenameShortNameInput.value = currentAllocationName();
  if (els.categoryPanel) {
    els.categoryPanel.setAttribute("aria-labelledby", "category-tab-" + state.activeCategory);
    els.categoryPanel.setAttribute("data-category", state.activeCategory);
  }
  els.categoryTabs?.querySelectorAll("[data-category]").forEach(button => {
    const active = button.dataset.category === state.activeCategory;
    button.setAttribute("aria-selected", String(active)); button.tabIndex = active ? 0 : -1;
  });
  renderDemandDashboard();
  setLibraryState("已恢复最近上传文件");
  updateApplyAllButton();
}

function renderSlot(slot) {
  const multiple = acceptsMultipleFiles(slot.id);
  const record = state.records.get(slot.id);
  const display = getDisplayRecord(record);
  const hasPending = Boolean(record?.pendingFile);
  const isApplied = Boolean(record?.applied && !hasPending);
  return `
    <article class="slot-card ${isApplied ? "applied" : ""}" data-drop="${slot.id}">
      <div class="slot-head">
        <div>
          <p class="eyebrow">Slot</p>
          <h2>${escapeHtml(slot.label)}</h2>
        </div>
        <span class="slot-status ${isApplied ? "applied" : hasPending ? "pending" : ""}">
          ${isApplied ? "已引用" : hasPending ? "待应用" : "未上传"}
        </span>
      </div>
      <div class="file-meta">
        ${display?.files?.length ? `<span>已选择 ${display.files.length} 个文件</span>${display.files.map(file => `<span>${escapeHtml(file.name)}</span>`).join("")}` : `<span>${escapeHtml(display?.name || "未上传文件")}</span>`}
        <strong>${display ? `${escapeHtml(display.typeLabel)} / ${formatFileSize(display.size)}` : "--"}</strong>
        <small>刷新月份：${escapeHtml(display?.refreshMonth || "--")}</small>
        <small>更新时间：${formatDateTime(display?.savedAt)}</small>
        <small>引用时间：${formatDateTime(record?.appliedAt)}</small>
        ${slot.id === SLOT_IDS.singapore ? '<small>选填：按供应商＋系列匹配</small>' : ""}
        ${slot.id === SLOT_IDS.channels ? '<small>四类共用；表头：事业部、销售分渠道、运营。按申请人匹配运营，仅处理海外事业一部。</small>' : ""}
        ${multiple ? '<small>可多选或拖入多个文件，重新选择会替换整组文件。</small>' : ""}
      </div>
      <div class="slot-actions">
        <label class="upload-button">
          <input type="file" accept="${TABLE_FILE_ACCEPT}" data-upload="${slot.id}" ${multiple ? "multiple" : ""} />
          上传/替换
        </label>
        <button type="button" data-apply="${slot.id}" ${record?.pendingFile || record?.file ? "" : "disabled"}>应用刷新</button>
        <button class="danger-button" type="button" data-delete="${slot.id}" ${record ? "" : "disabled"}>删除</button>
      </div>
    </article>
  `;
}

function renderDemandDashboard(emptyMessage = state.emptyMessage) {
  renderDraftStatus();
  state.emptyMessage = emptyMessage;
  state.filteredRows = getFilteredDemandRows();
  clampCurrentPage();
  updateDemandMetrics();
  renderFilterControls();
  renderDemandTable(emptyMessage);
  renderMaterialCodeWarnings();
  if (els.channelWarnings) {
    const pending = state.demandRows.filter(row => row.channelIssue);
    els.channelWarnings.hidden = !pending.length;
    els.channelWarnings.textContent = `${pending.length} 条销售渠道待确认：在明细“事业部”列选择或补填渠道。未确认时保留当前事业部值，默认仍为“海外事业一部”，数量保留。`;
  }
  if (els.electronicImportNotes) {
    els.electronicImportNotes.hidden = state.activeCategory !== "electronic" || !(state.skippedRows.length || state.importNotes.length);
    els.electronicImportNotes.innerHTML = `<summary>电控导入说明：${state.skippedRows.length} 条无需求数量的物料未分配（展开查看）</summary><ul>${[
      ...state.importNotes,
      ...state.skippedRows.map(row => `${row.sourceFile} / ${row.sourceSheet} 第 ${row.sourceRowNumber} 行：${row.materialCode || "无物料编码"} ${row.materialName || ""}，需求数量${row.quantity ? `为“${row.quantity}”` : "为空"}，本次未分配。`),
    ].map(note => `<li>${escapeHtml(note)}</li>`).join("")}</ul>`;
  }
  const issues = allocationValidationIssues();
  if (els.b2bEditWarnings) {
    els.b2bEditWarnings.hidden = !issues.length;
    els.b2bEditWarnings.innerHTML = issues.length ? `<strong>请修正以下内容后下载：</strong><ul>${issues.map(issue => `<li>${escapeHtml(issue.message)}</li>`).join("")}</ul>` : "";
  }
  if (els.applyB2bBulkButton) els.applyB2bBulkButton.disabled = state.loading || state.dirty || !state.demandRows.length;
  renderPagination();
}

function renderMaterialCodeWarnings() {
  if (!els.materialCodeWarnings) return;
  const rows = state.demandRows.filter(row => row.materialCodeIssue);
  els.materialCodeWarnings.hidden = rows.length === 0;
  els.materialCodeWarnings.innerHTML = rows.length ? `<summary>${rows.length} 条物料编码待核对（展开查看）</summary><ul>${rows.map(row =>
    `<li>${escapeHtml(`${row.sourceFile} / ${row.sourceSheet} 第 ${row.sourceRowNumber} 行（备货OA物料编码：${row.oaMaterialCode || "空白"}）：${row.materialCodeIssue}。记录和数量已保留，请核实后重新上传。`)}</li>`
  ).join("")}</ul>` : "";
}

function getBeijingToday(now = new Date()) {
  const parts = new Intl.DateTimeFormat('en-CA', { timeZone: 'Asia/Shanghai', year: 'numeric', month: '2-digit', day: '2-digit' }).formatToParts(now);
  const get = type => Number(parts.find(p => p.type === type).value);
  const y = get('year'), m = get('month'), d = get('day');
  return new Date(Date.UTC(y,m-1,d)).toISOString().slice(0,10);
}

function getFilteredDemandRows() {
  return state.demandRows.filter((row) =>
    FILTER_DEFINITIONS.every((filter) => {
      const selected = state.filters.get(filter.key);
      if (!selected?.size) return true;
      return getRowFilterValues(row, filter.key).some((value) => selected.has(value));
    })
  ).map(row => ({ ...row,
    purchaseEntity: usesRowEditor() ? row.purchaseEntity : row.purchaseEntity || state.purchaseEntityOverride,
    allocationRowIndex: state.demandRows.indexOf(row)
  })).sort((left, right) => {
    const a = String(left.supplierShortName ?? "").trim();
    const b = String(right.supplierShortName ?? "").trim();
    if (!a || !b) return a ? -1 : b ? 1 : 0;
    return a.localeCompare(b, "zh-CN", { numeric: true });
  });
}

function getReviewRows() {
  // 2B 分工未匹配时明细显示“否”，核对清单仍要包含这些原始物料。
  return state.demandRows.filter(row => row.materialCodeValid === "待核对"
    || (state.activeCategory === "b2b" && row.materialCodeValid === "否"));
}

function updateDemandMetrics() {
  renderDemandQuantityCheck();
  const quantityValues = state.filteredRows.map((row) => row.quantityNumber).filter(Number.isFinite);
  const total = quantityValues.reduce((sum, value) => sum + value, 0);
  const unresolvedCount = state.filteredRows.length - quantityValues.length;
  const quantityWarning = unresolvedCount ? `（${unresolvedCount} 条数量待核对）` : "";
  const supplierCount = new Set(state.filteredRows.flatMap((row) => splitMultiValue(row.supplierShortName))).size;
  if (els.beihuoTotal) els.beihuoTotal.textContent = unresolvedCount ? "待核对" : formatMetricNumber(total);
  if (els.quantityTotal) els.quantityTotal.textContent = `数量合计：${formatMetricNumber(total)}${quantityWarning}`;
  if (els.supplierCount) els.supplierCount.textContent = formatMetricNumber(supplierCount);
  const disabled = state.dirty || state.loading || state.exporting || libraryPending > 0 || !state.filteredRows.length || !window.XLSX || allocationValidationIssues().length > 0;
  if (els.downloadDetailButton) els.downloadDetailButton.disabled = disabled;
  if (els.downloadBuyerWorkbookButton) els.downloadBuyerWorkbookButton.disabled = disabled;
  if (els.downloadReviewButton) {
    const count = getReviewRows().length;
    els.downloadReviewButton.textContent = `导出本类全部待核对（${count}）`;
    els.downloadReviewButton.disabled = state.dirty || state.loading || state.exporting || libraryPending > 0 || !count || !window.XLSX || !window.JSZip;
  }
}

function demandQuantitySummary(rows, filteredRows) {
  const files = [], issues = [], notes = [];
  const valid = value => Number.isFinite(value) && value >= 0;
  const quantities = new Map();
  const key = row => row.rowId || quantityRowId(row.sourceSlotId, row.sourceSheet, row.sourceRowNumber);
  const visible = new Set(filteredRows.map(key));
  for (const row of rows) {
    // 合并行可能跨文件。先核实整行合计，再按各来源行的贡献归回原文件。
    const parts = row.sourceRows?.length > 1 ? row.sourceRows : [row];
    const balanced = parts.length === 1 || parts.reduce((sum, part) => sum + part.quantityNumber, 0) === row.quantityNumber;
    const filtered = visible.has(key(row));
    for (const part of parts) {
      const id = key(part);
      if (!quantities.has(id)) quantities.set(id, []);
      quantities.get(id).push({ amount: balanced ? part.quantityNumber : NaN, filtered });
    }
  }
  for (const source of rows.quantitySources.values()) {
    const file = { name: source.name, original: 0, allocated: 0, filtered: 0, sourceCount: source.lines.length,
      count: 0, blank: source.blank, slash: source.slash, problems: 0 };
    const warn = message => {
      file.problems++;
      issues.push(`${files.length + 1}. ${file.name} / ${message}`);
    };
    for (const { sheet, reference } of source.unread) {
      if (reference && source.lines.length) notes.push(`${file.name} / ${sheet} 没有数量列，未计入合计。`);
      else warn(`${sheet} 未识别需求表头，未计入合计，请确认是否有备货明细。`);
    }
    for (const { rowId, location, quantity } of source.lines) {
      file.original += valid(quantity) ? quantity : NaN;
      const matches = quantities.get(rowId) || [];
      file.count += matches.length;
      for (const { amount, filtered } of matches) {
        file.allocated += valid(amount) ? amount : NaN;
        if (filtered) file.filtered += valid(amount) ? amount : NaN;
      }
      if (!valid(quantity)) warn(`${location} 原表需求数量异常，请核实原表。`);
      else if (!matches.length) warn(`${location} 原表数量 ${quantity}，未进入分配明细。`);
      else if (matches.length > 1) warn(`${location} 同一来源行重复分配 ${matches.length} 次。`);
      else if (!valid(matches[0].amount)) warn(`${location} 分配数量无效，请检查明细及合并行的数量。`);
      else if (quantity !== matches[0].amount) warn(`${location} 原表数量 ${quantity}，分配数量 ${matches[0].amount}，请核实修改。`);
    }
    files.push(file);
  }
  const total = { name: "合计" };
  for (const key of ["original", "allocated", "filtered", "sourceCount", "count", "blank", "slash", "problems"]) {
    total[key] = files.reduce((sum, file) => sum + file[key], 0);
  }
  return { files, total, issues, notes };
}

function renderDemandQuantityCheck() {
  const panel = els.demandQuantityCheck;
  if (!panel) return;
  panel.hidden = !state.demandRows.quantitySources?.size;
  if (panel.hidden) { panel.innerHTML = ""; return; }
  const { files, total, issues, notes } = demandQuantitySummary(state.demandRows, state.filteredRows);
  const number = new Intl.NumberFormat("zh-CN", { maximumFractionDigits: 12 });
  const fmt = n => Number.isFinite(n) ? number.format(n) : "待核对";
  const row = (file, i) => {
    const status = file.problems ? `待核对 ${file.problems} 项` : file.sourceCount ? "有效数量一致" : "无有效数量";
    return `<tr><td>${i == null ? "" : (i + 1) + ". "}${escapeHtml(file.name)}</td>
      <td>${file.sourceCount}</td><td>${fmt(file.original)}</td><td>${file.count}</td><td>${fmt(file.allocated)}</td>
      <td>${fmt(file.allocated - file.original)}</td><td>${fmt(file.filtered)}</td>
      <td>${file.blank} / ${file.slash}</td><td class="${file.problems ? "needs-check" : ""}">${status}</td></tr>`;
  };
  const merged = !usesRowEditor();
  const note = state.activeCategory === "electronic"
    ? "空白和“/”不计入数量或行数，可展开导入说明查看。"
    : "数量为空白或“/”时提示核对。";
  panel.innerHTML = `<h3>备货数量核对</h3>
    <div class="quantity-check-scroll"><table class="field-source-table">
    <thead><tr><th>来源文件</th><th>原表行数</th><th>原表数量</th><th>${merged ? "参与分配的原表行数" : "明细行数"}</th><th>分配数量</th>
    <th>差额</th><th>筛选后数量</th><th>空白 / 斜杠行数</th><th>核对结果</th></tr></thead>
    <tbody>${files.map(row).join("")}</tbody><tfoot>${row(total)}</tfoot></table></div>
    <small class="source-note">${merged ? `合并后共 ${state.demandRows.length} 行明细，按原表行分文件核对。` : ""}差额为全部分配数量减原表数量。${note}筛选后数量为本次下载范围。</small>
    ${notes.map(text => `<small class="source-note">${escapeHtml(text)}</small>`).join("")}
    ${issues.length ? `<details open><summary>查看 ${issues.length} 项差异及异常</summary><ul>${issues.map(issue => `<li>${escapeHtml(issue)}</li>`).join("")}</ul></details>` : ""}`;
}

function renderFilterControls() {
  FILTER_DEFINITIONS.forEach((filter) => {
    const container = els.filterToolbar?.querySelector(`[data-filter="${filter.key}"]`);
    if (!container) return;
    const options = state.filterOptions[filter.key] || [];
    const selected = state.filters.get(filter.key) || new Set();
    container.innerHTML = `
      <button class="multi-filter-button" type="button" data-filter-button="${filter.key}" ${options.length ? "" : "disabled"}>
        <span>${escapeHtml(getFilterButtonLabel(filter, selected))}</span>
        <i aria-hidden="true">▾</i>
      </button>
      <div class="multi-filter-menu">
        <label class="multi-filter-option">
          <input type="checkbox" data-filter-option data-filter-key="${filter.key}" value="__all__" ${selected.size ? "" : "checked"} />
          <span>全部</span>
        </label>
        ${
          options.length
            ? options.map((value) => renderFilterOption(filter.key, value, selected.has(value))).join("")
            : `<div class="multi-filter-empty">暂无选项</div>`
        }
      </div>
    `;
  });
}

function renderFilterOption(filterKey, value, checked) {
  const safeValue = escapeHtml(value);
  return `
    <label class="multi-filter-option ${checked ? "selected" : ""}">
      <input type="checkbox" data-filter-option data-filter-key="${filterKey}" value="${safeValue}" ${checked ? "checked" : ""} />
      <span>${safeValue}</span>
    </label>
  `;
}

function getFilterButtonLabel(filter, selected) {
  if (!selected?.size) return `全部${filter.label}`;
  const values = [...selected];
  if (values.length === 1) return values[0];
  if (values.length === 2) return values.join("、");
  return `已选${values.length}项`;
}

function getRowFilterValues(row, key) {
  if (key === "supplierShortName" && supplierPending(row)) return ["待选供应商"];
  return splitMultiValue(row[key]);
}

function splitMultiValue(value) {
  return String(value ?? "")
    .split(/[、,，;；/]+/)
    .map((item) => item.trim())
    .filter(Boolean);
}

function handleFilterToolbarClick(event) {
  const button = event.target.closest("[data-filter-button]");
  if (!button) return;
  event.stopPropagation();
  const container = button.closest(".multi-filter");
  const shouldOpen = !container.classList.contains("open");
  closeFilterMenus();
  if (shouldOpen) container.classList.add("open");
}

function handleFilterToolbarChange(event) {
  const input = event.target.closest("[data-filter-option]");
  if (!input) return;
  const selected = new Set(state.filters.get(input.dataset.filterKey) || []);
  if (input.value === "__all__") {
    selected.clear();
  } else if (input.checked) {
    selected.add(input.value);
  } else {
    selected.delete(input.value);
  }
  state.filters.set(input.dataset.filterKey, selected);
  state.currentPage = 1;
  rebuildFilterOptions();
  pruneFilterSelections();
  renderDemandDashboard();
}

function clearAllFilters() {
  FILTER_DEFINITIONS.forEach((filter) => state.filters.set(filter.key, new Set()));
  state.currentPage = 1;
  closeFilterMenus();
  rebuildFilterOptions();
  renderDemandDashboard();
}

function closeFilterMenus() {
  els.filterToolbar?.querySelectorAll(".multi-filter.open").forEach((container) => container.classList.remove("open"));
}

function renderDemandTable(emptyMessage) {
  if (!els.detailTableBody || !els.detailEmpty) return;
  if (els.detailTableHead) els.detailTableHead.innerHTML = getPreviewColumns().map(column => `<th>${escapeHtml(column.label)}</th>`).join("");
  const rows = getCurrentPageRows();
  els.detailTableBody.innerHTML = rows.map(renderDemandTableRow).join("");
  els.detailEmpty.hidden = state.filteredRows.length > 0;
  els.detailEmpty.textContent = emptyMessage;
  if (els.detailState) {
    const startRow = (state.currentPage - 1) * DETAIL_PAGE_SIZE + 1;
    const endRow = Math.min(state.currentPage * DETAIL_PAGE_SIZE, state.filteredRows.length);
    els.detailState.textContent = state.filteredRows.length
      ? `第 ${formatMetricNumber(startRow)}–${formatMetricNumber(endRow)} 条，共 ${formatMetricNumber(state.filteredRows.length)} 条`
      : state.demandRows.length ? "无匹配数据" : "暂无数据";
  }
}

function getPageCount() {
  return Math.max(1, Math.ceil(state.filteredRows.length / DETAIL_PAGE_SIZE));
}

function clampCurrentPage() {
  state.currentPage = Math.min(Math.max(1, state.currentPage), getPageCount());
}

function getCurrentPageRows() {
  const startIndex = (state.currentPage - 1) * DETAIL_PAGE_SIZE;
  return state.filteredRows.slice(startIndex, startIndex + DETAIL_PAGE_SIZE);
}

function changeDetailPage(offset) {
  const nextPage = Math.min(Math.max(1, state.currentPage + offset), getPageCount());
  if (nextPage === state.currentPage) return;
  state.currentPage = nextPage;
  renderDemandTable();
  renderPagination();
  els.detailTableBody?.closest(".table-wrap")?.scrollIntoView({ behavior: "smooth", block: "start" });
}

function renderPagination() {
  if (!els.paginationControls) return;
  const totalRows = state.filteredRows.length;
  const pageCount = getPageCount();
  els.paginationControls.hidden = totalRows === 0;
  if (els.paginationInfo) {
    els.paginationInfo.textContent = `第 ${state.currentPage} / ${pageCount} 页｜共 ${formatMetricNumber(totalRows)} 条｜每页 ${DETAIL_PAGE_SIZE} 条`;
  }
  if (els.previousPageButton) els.previousPageButton.disabled = state.currentPage <= 1;
  if (els.nextPageButton) els.nextPageButton.disabled = state.currentPage >= pageCount;
}

function getPreviewColumns() { return usesRowEditor() ? getEditorColumns() : DETAIL_COLUMNS.filter(column => column.key !== "stockReason"); }

function renderSupplierChoice(row) {
  const id = escapeHtml(row.rowId || getSupplierRowId(row));
  const options = row.supplierOptions.map(name =>
    `<option value="${escapeHtml(name)}"${row.supplierShortName === name ? " selected" : ""}>${escapeHtml(name)}</option>`).join("");
  return `<td><select class="b2b-cell-input" data-supplier-choice="${id}" aria-label="${escapeHtml(row.materialCode || row.oaMaterialCode)} 供应商简称" aria-invalid="${supplierPending(row)}"><option value="">请选择供应商</option>${options}</select></td>`;
}

function renderDemandTableRow(row) {
  if (usesRowEditor()) {
    const invalid = new Set(b2bValidationIssues().filter(issue => issue.rowId === row.rowId).map(issue => issue.field));
    return `<tr>${getEditorColumns().map(column => {
      if (column.key === "supplierShortName" && row.supplierContext) return renderSupplierChoice(row);
      if (column.key === "businessUnit" && row.channelContext) return renderChannelCell(row);
      const value = escapeHtml(row[column.key] ?? "");
      if (isLockedPurchaseEntity(row, column.key)) return `<td title="新加坡公司下单，采购主体已锁定">${value}</td>`;
      if (B2B_READONLY.has(column.key)) return `<td>${value}</td>`;
      const attrs = `class="b2b-cell-input" data-b2b-row="${escapeHtml(row.rowId)}" data-b2b-field="${column.key}" aria-label="${escapeHtml(row.materialCode || row.sourceRowNumber)} ${column.label}" aria-invalid="${invalid.has(column.key)}"`;
      if (column.key === "supplierDeliveryDate") return `<td>${renderSupplierDateInput(row[column.key], attrs)}</td>`;
      if (column.key === "deliveryDays") return `<td><input ${attrs} type="number" min="0" step="1" value="${value}"></td>`;
      return ["stockReason", "supplierRemarks"].includes(column.key) ? `<td><textarea ${attrs} rows="2">${value}</textarea></td>`
        : `<td><input ${attrs} type="text" ${["quantity", "minimumOrderQuantity"].includes(column.key) ? 'inputmode="decimal"' : ''} value="${value}"${column.key === "requiredReadyDate" ? ' placeholder="YYYY-MM-DD"' : ''}></td>`;
    }).join("")}</tr>`;
  }
  return `
    <tr>
      ${DETAIL_COLUMNS.filter(column => column.key !== "stockReason").map((column) => column.key === "supplierShortName" && row.supplierContext ? renderSupplierChoice(row)
        : column.key === "businessUnit" && row.channelContext ? renderChannelCell(row) : ["deliveryDays", "supplierDeliveryDate", "supplierRemarks"].includes(column.key)
        ? renderSupplierCell(row, column)
        : `<td>${escapeHtml(row[column.key] ?? "")}</td>`).join("")}
    </tr>
  `;
}

function renderSupplierCell(row, column) {
  const value = escapeHtml(row[column.key] ?? "");
  const invalid = value !== "" && (column.key === "supplierDeliveryDate" ? !b2bDate(row[column.key]) : column.key === "deliveryDays" && !calculateSupplierDeliveryDate(row[column.key]));
  const attrs = `class="supplier-field" data-supplier-row="${escapeHtml(getSupplierRowId(row))}" data-supplier-field="${column.key}" aria-label="${escapeHtml(row.materialCode || "")} ${column.label}" aria-invalid="${Boolean(invalid)}"`;
  if (column.key === "deliveryDays") return `<td><input ${attrs} type="number" min="0" step="1" value="${value}"></td>`;
  return column.key === "supplierRemarks" ? `<td><textarea ${attrs} rows="2">${value}</textarea></td>`
    : `<td>${renderSupplierDateInput(row[column.key], attrs)}</td>`;
}

function renderSupplierDateInput(value, attrs) {
  const date = b2bDate(value);
  return `<input ${attrs} type="date" value="${escapeHtml(date)}">${value && !date
    ? `<div class="source-note">原值：${escapeHtml(value)}；请重新选择日期。</div>` : ""}`;
}

async function downloadReviewWorkbook() {
  if (state.exporting || state.loading || state.dirty || libraryPending) return;
  if (!window.XLSX || !window.JSZip) {
    window.alert("Excel 导出组件未加载，请刷新页面后重试。");
    return;
  }
  // Review export includes every unresolved mapping in this category, even when
  // allocation validation or the current filters prevent a normal export.
  const rows = getReviewRows().map(row => ({
    ...row,
    sku: row.sku || row.sourceSku || "",
    materialName: row.materialName || row.sourceMaterialName || "",
  }));
  if (!rows.length) return;
  const category = currentCategory().label;
  const shortName = currentAllocationName();
  const columns = [
    { key: "oaProcessNo", label: "流程编号" },
    { key: "applicant", label: "申请人" },
    { key: "oaMaterialCode", label: "识别码" },
    { key: "sku", label: "SKU" },
    { key: "materialName", label: "品名" },
    { key: "quantity", label: "数量" },
  ];
  state.exporting = true; updateDemandMetrics();
  try {
    const { workbook, sheetShapes } = buildDetailWorkbook(rows, false, columns);
    const sheet = workbook.Sheets[workbook.SheetNames[0]];
    delete workbook.Sheets[workbook.SheetNames[0]];
    workbook.SheetNames = ["待核对"];
    workbook.Sheets["待核对"] = sheet;
    sheetShapes[0].review = true;
    sheetShapes[0].regular = true; // ordinary numbers 0.00; quantities retain integer display
    sheet["!cols"] = sheet["!cols"].map(column => ({ wch: Math.min(column.wch, 60) }));
    sheet["!rows"] = window.XLSX.utils.sheet_to_json(sheet, { header: 1, defval: "" }).map(row => ({
      hpt: Math.min(409, Math.max(30, ...row.map((value, index) =>
        Math.ceil(getTextDisplayWidth(value) / (sheet["!cols"][index].wch - 2)) * 16 + 8))),
    }));
    await writeStyledDetailWorkbook(workbook, sheetShapes, allocationFileName(rows, category, getBeijingToday(), shortName) + "-待核对.xlsx");
  } catch (error) {
    console.error("review workbook export failed", error);
    window.alert("待核对导出失败：" + error.message + "，请重试。");
  } finally {
    state.exporting = false; updateDemandMetrics();
  }
}

async function downloadDetailWorkbook(combined = false) {
  if (state.exporting || state.loading || state.dirty || libraryPending) return;
  if (allocationValidationIssues().length) { renderDemandDashboard(); return; }
  if (state.filteredRows.some(row => row.allocationRowIndex !== undefined)) {
    state.filteredRows = getFilteredDemandRows();
  }
  if (!state.filteredRows.length) {
    window.alert("暂无可下载的明细数据。");
    return;
  }
  if (!window.XLSX || !window.JSZip) {
    window.alert("Excel 导出组件未加载，请刷新页面后重试。");
    return;
  }

  // Capture the category and rows before ZIP generation can yield to a tab switch.
  const exportRows = state.filteredRows.map(row => ({ ...row, sourceRows: row.sourceRows?.map(source => ({ ...source })) }));
  const category = currentCategory().label, today = getBeijingToday();
  const shortName = currentAllocationName();
  const columns = usesRowEditor() ? getEditorColumns() : combined ? COMBINED_EXPORT_COLUMNS : EXPORT_COLUMNS;
  state.exporting = true; updateDemandMetrics();
  try {
    if (combined) {
      const { workbook, sheetShapes } = buildDetailWorkbook(exportRows, true, columns);
      const fileName = allocationFileName(exportRows, category, today, '合并') + '.xlsx';
      await writeStyledDetailWorkbook(workbook, sheetShapes, fileName);
      return;
    }
    const groups = new Map();
    for (const row of exportRows) {
      const buyer = String(row.buyer ?? '').trim();
      if (!groups.has(buyer)) groups.set(buyer, []);
      groups.get(buyer).push(row);
    }
    const archive = groups.size > 1 ? new window.JSZip() : null;
    let index = 0;
    for (const [buyer, rows] of groups) {
      const { workbook, sheetShapes } = buildDetailWorkbook(rows, false, columns);
      const safeBuyer = (buyer || '未填写采购下单人').replace(/[<>:"/\\|?*\x00-\x1f]/g, '_').slice(0, 80);
      const fileName = `${allocationFileName(rows, category, today, shortName)}-${++index}-${safeBuyer}.xlsx`;
      if (archive) {
        const blob = await writeStyledDetailWorkbook(workbook, sheetShapes);
        archive.file(fileName, await blob.arrayBuffer());
      } else {
        await writeStyledDetailWorkbook(workbook, sheetShapes, fileName);
      }
    }
    if (archive) downloadBlob(await archive.generateAsync({ type: 'blob' }), allocationFileName(exportRows, category, today, shortName) + '.zip');
  } catch (error) {
    console.error('buyer workbook export failed', error);
    window.alert('导出失败：' + error.message + '，请重试。');
  } finally {
    state.exporting = false; updateDemandMetrics();
  }
}

function currentAllocationName() {
  return state.filenameShortName || defaultDemandName(state.records.get(currentCategory().slotId));
}

function defaultDemandName(record) {
  if (record?.id !== "demand-electronic" || !(record.files?.length > 1)) return defaultAllocationName(record?.name);
  const names = record.files.map(file => defaultAllocationName(file.name.replace(/[-_ ]?MDST-DZZPPJ\d{11}(?![A-Z0-9])/gi, "")));
  return [...new Set(names)].join("&");
}

function defaultAllocationName(filename = "") {
  const stem = String(filename).replace(/\.(xlsx|xlsm|xls|csv)$/i, "").trim();
  const model = stem.match(/^(?=[A-Za-z0-9-]*[A-Za-z])(?=[A-Za-z0-9-]*\d)[A-Za-z0-9]+(?:-[A-Za-z0-9]+)*/);
  return model?.[0] || stem || "备货";
}

function allocationFileName(rows, category, today, shortName = "备货") {
  const applicants = [...new Set(rows.flatMap(row => row.sourceRows?.length
    ? row.sourceRows.map(source => String(source.applicant ?? '').trim() || '未填写申请人')
    : String(row.applicant ?? '').split('、').map(name => name.trim() || '未填写申请人')))];
  return `${today}-${shortName}-${category}+${applicants.join('&')}`.replace(/[<>:"/\\|?*\x00-\x1f]/g, '_');
}

function buildDetailWorkbook(rows, combined = false, columns = combined ? COMBINED_EXPORT_COLUMNS : EXPORT_COLUMNS) {
  const workbook = window.XLSX.utils.book_new();
  const exportDate = getBeijingToday(), baseDate = `DATE(${exportDate.split("-").map(Number).join(",")})`;
  const electronic = columns === ELECTRONIC_COLUMNS, b2b = columns === B2B_COLUMNS || electronic;
  const regular = !b2b && state.activeCategory === "regular";
  if (b2b) columns = withPurchaseOrderAfterDelivery(columns);
  // WPS saves its native row/column reading highlight in this boolean custom property.
  workbook.Custprops = { KSOReadingLayout: true };
  workbook.Workbook = { CalcPr: { calcMode: "auto", fullCalcOnLoad: true, forceFullCalc: true } };
  const sheetRows = [
    columns.map((column) => column.label),
    ...rows.map((row) => columns.map((column) => {
      if (column.key === "deliveryDays") return String(row.deliveryDays ?? "").trim() && calculateSupplierDeliveryDate(row.deliveryDays) ? Number(row.deliveryDays) : "";
      if (b2b && column.key === "minimumOrderQuantity" || electronic && column.key === "productionCycle") {
        const value = getDemandRowQuantity([row[column.key]], { quantity: 0 });
        return Number.isFinite(value) ? value : column.key === "productionCycle" ? row[column.key] || "" : "";
      }
      if (column.key !== "quantity") {
        const value = column.key === "purchaseOrderNo" ? String(row[column.key] ?? "") : row[column.key] ?? "";
        return typeof value === "string" ? value.replace(/[\r\n\u2028\u2029]+/g, " ") : value;
      }
      const quantity = Number.isFinite(row.quantityNumber)
        ? row.quantityNumber : getDemandRowQuantity([row.quantity], { quantity: 0 });
      return Number.isFinite(quantity) ? quantity : "";
    })),
  ];
  const worksheet = window.XLSX.utils.aoa_to_sheet(sheetRows);
  for (const [address, cell] of Object.entries(worksheet)) {
    if (address.startsWith("!") || cell?.t !== "n") continue;
    const key = columns[window.XLSX.utils.decode_cell(address).c]?.key;
    if (key === "quantity") cell.z = "0";
    else if (regular) cell.z = "0.00";
    else if (key === "deliveryDays") cell.z = "0";
    else if (electronic) cell.z = "0.00";
  }
  const deliveryColumn = columns.findIndex(column => column.key === "supplierDeliveryDate");
  const daysColumn = columns.findIndex(column => column.key === "deliveryDays");
  const orderNoColumn = columns.findIndex(column => column.key === "purchaseOrderNo");
  let hasDeliveryFormula = false;
  for (let r = 1; deliveryColumn >= 0 && r < sheetRows.length; r++) {
    const address = window.XLSX.utils.encode_cell({ r, c: deliveryColumn });
    const row = rows[r - 1];
    // 手填或来源已有的交期保留；空白或由天数计算的交期才使用联动公式。
    const dateCell = value => {
      const date = b2bDate(value);
      return date ? { t: "n", v: (Date.parse(date + "T00:00:00Z") - Date.UTC(1899, 11, 30)) / 86400000 } : { t: "s", v: value || "" };
    };
    if (daysColumn >= 0 && (row.supplierDeliveryDateCalculated === true
      || (!row.supplierDeliveryDate && !Object.hasOwn(row.overrides || row.supplierOverrides || {}, "supplierDeliveryDate")))) {
      const days = window.XLSX.utils.encode_cell({ r, c: daysColumn });
      worksheet[address] = {
        ...dateCell(calculateSupplierDeliveryDate(row.deliveryDays, exportDate)),
        f: `IFERROR(IF(AND(ISNUMBER(${days}),${days}>=0,MOD(${days},1)=0,${days}<=DATE(9999,12,31)-${baseDate}),${baseDate}+${days},""),"")`,
      };
      hasDeliveryFormula = true;
    } else worksheet[address] = dateCell(row.supplierDeliveryDate);
    const cell = worksheet[address];
    if (cell) cell.z = SUPPLIER_DELIVERY_DATE_FORMAT;
    if (orderNoColumn >= 0) worksheet[window.XLSX.utils.encode_cell({ r, c: orderNoColumn })].z = "@";
  }
  worksheet["!cols"] = getAutoExportColumns(sheetRows, columns);
  worksheet["!autofilter"] = { ref: worksheet["!ref"] };
  window.XLSX.utils.book_append_sheet(workbook, worksheet, combined ? "汇总" : "备货需求分配明细");
  const sheetShapes = [{ rowCount: sheetRows.length, columnCount: columns.length, columns, b2b, electronic, regular, hasDeliveryFormula }];

  return { workbook, sheetShapes };
}

async function writeStyledDetailWorkbook(workbook, sheetShapes, fileName) {
  const workbookArray = window.XLSX.write(workbook, {
    bookType: "xlsx",
    type: "array",
  });
  const zip = await window.JSZip.loadAsync(workbookArray);
  const styles = buildDetailWorkbookStylesXml();
  zip.file("xl/styles.xml", sheetShapes.some(shape => shape.review) ? styles.replaceAll('wrapText="0"', 'wrapText="1"') : styles);
  if (sheetShapes.some(shape => shape.hasDeliveryFormula)) {
    // 当前 Excel 库不写出 CalcPr，需在实际文件中启用公式自动重算。
    const path = "xl/workbook.xml", xml = await zip.file(path).async("string");
    const calcPr = '<calcPr calcMode="auto" fullCalcOnLoad="1" forceFullCalc="1"/>';
    zip.file(path, /<calcPr\b[^>]*\/>/.test(xml)
      ? xml.replace(/<calcPr\b[^>]*\/>/, calcPr) : xml.replace("</workbook>", calcPr + "</workbook>"));
  }

  await Promise.all(sheetShapes.map(async (shape, index) => {
    const path = `xl/worksheets/sheet${index + 1}.xml`;
    const file = zip.file(path);
    if (!file) return;
    const xml = await file.async("string");
    zip.file(path, styleDetailWorksheetXml(xml, shape));
  }));

  const blob = await zip.generateAsync({
    type: "blob",
    mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
  });
  if (fileName) downloadBlob(blob, fileName);
  return blob;
}

function buildDetailWorkbookStylesXml() {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <numFmts count="1"><numFmt numFmtId="164" formatCode="yyyy&quot;年&quot;mm&quot;月&quot;dd&quot;日&quot;"/></numFmts>
  <fonts count="2">
    <font><sz val="11"/><color theme="1"/><name val="Calibri"/><family val="2"/></font>
    <font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/><family val="2"/></font>
  </fonts>
  <fills count="3">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FF1F4E78"/><bgColor indexed="64"/></patternFill></fill>
  </fills>
  <borders count="2">
    <border><left/><right/><top/><bottom/><diagonal/></border>
    <border>
      <left style="thin"><color rgb="FF404040"/></left>
      <right style="thin"><color rgb="FF404040"/></right>
      <top style="thin"><color rgb="FF404040"/></top>
      <bottom style="thin"><color rgb="FF404040"/></bottom>
      <diagonal/>
    </border>
  </borders>
  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
  <cellXfs count="8">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
    <xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="0"/></xf>
    <xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="0"/></xf>
    <xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="0"/></xf>
    <xf numFmtId="1" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="0"/></xf>
    <xf numFmtId="49" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="0"/></xf>
    <xf numFmtId="2" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="0"/></xf>
    <xf numFmtId="164" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="0"/></xf>
  </cellXfs>
  <cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>
  <dxfs count="0"/>
  <tableStyles count="0" defaultTableStyle="TableStyleMedium2" defaultPivotStyle="PivotStyleMedium9"/>
</styleSheet>`;
}

function detailExportStyle(rowIndex, key) {
  if (rowIndex === 1) return "1";
  if (key === "supplierDeliveryDate") return "7";
  if (key === "electronicNumber") return "6";
  return ["quantity", "deliveryDays"].includes(key) ? "4" : key === "purchaseOrderNo" ? "5" : key === "stockReason" ? "3" : "2";
}

function styleDetailWorksheetXml(xml, shape) {
  const parser = new DOMParser();
  const documentXml = parser.parseFromString(xml, "application/xml");
  const parseError = documentXml.querySelector("parsererror");
  if (parseError) return xml;

  const sheetData = documentXml.querySelector("sheetData");
  if (!sheetData) return xml;

  const columns = shape.columns || EXPORT_COLUMNS;
  for (let rowIndex = 1; rowIndex <= shape.rowCount; rowIndex += 1) {
    const row = ensureWorksheetRow(documentXml, sheetData, rowIndex);
    for (let columnIndex = 1; columnIndex <= shape.columnCount; columnIndex += 1) {
      const cell = ensureWorksheetCell(documentXml, row, rowIndex, columnIndex);
      const numeric = (!cell.getAttribute("t") || cell.getAttribute("t") === "n") && cell.querySelector("v")?.textContent;
      const field = columns[columnIndex-1]?.key;
      const key = numeric && field !== "supplierDeliveryDate" && (shape.regular && field !== "quantity" || shape.electronic && !["quantity", "deliveryDays"].includes(field)) ? "electronicNumber" : field;
      cell.setAttribute("s", detailExportStyle(rowIndex, key));
    }
  }

  return new XMLSerializer().serializeToString(documentXml);
}

function ensureWorksheetRow(documentXml, sheetData, rowIndex) {
  let row = sheetData.querySelector(`row[r="${rowIndex}"]`);
  if (row) return row;

  row = documentXml.createElementNS(sheetData.namespaceURI, "row");
  row.setAttribute("r", String(rowIndex));
  const nextRow = [...sheetData.children].find((item) => Number(item.getAttribute("r")) > rowIndex);
  sheetData.insertBefore(row, nextRow || null);
  return row;
}

function ensureWorksheetCell(documentXml, row, rowIndex, columnIndex) {
  const cellRef = `${columnIndexToName(columnIndex)}${rowIndex}`;
  let cell = row.querySelector(`c[r="${cellRef}"]`);
  if (cell) return cell;

  cell = documentXml.createElementNS(row.namespaceURI, "c");
  cell.setAttribute("r", cellRef);
  const nextCell = [...row.children].find((item) => cellNameToColumnIndex(item.getAttribute("r")) > columnIndex);
  row.insertBefore(cell, nextCell || null);
  return cell;
}

function columnIndexToName(index) {
  let name = "";
  let current = index;
  while (current > 0) {
    const remainder = (current - 1) % 26;
    name = String.fromCharCode(65 + remainder) + name;
    current = Math.floor((current - 1) / 26);
  }
  return name;
}

function cellNameToColumnIndex(cellName) {
  const letters = String(cellName || "").match(/[A-Z]+/i)?.[0] || "";
  return letters.toUpperCase().split("").reduce((sum, letter) => sum * 26 + letter.charCodeAt(0) - 64, 0);
}

function downloadBlob(blob, fileName) {
  const url = URL.createObjectURL(blob);
  const link = document.createElement("a");
  link.href = url;
  link.download = fileName;
  document.body.appendChild(link);
  link.click();
  link.remove();
  window.setTimeout(() => URL.revokeObjectURL(url), 0);
}

function getExportColumnWidth(key) {
  return {
    purchaseGroup: 14,
    buyer: 18,
    businessUnit: 16,
    applicant: 14,
    supplierShortName: 20,
    oaProcessNo: 20,
    stockReason: 90,
    purchaseEntity: 18,
    materialCode: 18,
    sku: 16,
    materialCodeValid: 18,
    supplierDeliveryDate: 18,
    purchaseOrderNo: 20,
    deliveryDays: 12,
    supplierRemarks: 36,
    materialName: 28,
    specification: 24,
    unit: 10,
    quantity: 12,
    requiredReadyDate: 18,
    minimumOrderQuantity: 12,
    productionCycle: 14,
    minimumOrderStatus: 14,
  }[key] || 14;
}

function getAutoExportColumns(sheetRows, columns = EXPORT_COLUMNS) {
  return columns.map((column, columnIndex) => {
    const contentWidth = sheetRows.reduce((width, row) => {
      const cellWidth = getTextDisplayWidth(row?.[columnIndex]);
      return Math.max(width, cellWidth);
    }, 0);
    const minWidth = getExportColumnWidth(column.key);
    return { wch: Math.min(Math.max(contentWidth + 2, minWidth), 255) };
  });
}

function getTextDisplayWidth(value) {
  return String(value ?? "")
    .split(/\r?\n/)
    .reduce((maxWidth, line) => {
      const lineWidth = [...line].reduce((width, char) => width + (char.charCodeAt(0) > 255 ? 2 : 1), 0);
      return Math.max(maxWidth, lineWidth);
    }, 0);
}

function getDisplayRecord(record) {
  if (!record) return null;
  if (record.pendingFile) {
    return {
      name: record.pendingName,
      size: record.pendingSize,
      typeLabel: record.pendingTypeLabel,
      refreshMonth: record.pendingRefreshMonth,
      savedAt: record.pendingSavedAt,
    };
  }
  return record;
}

function countUploadedRecords() {
  return currentSlots().filter((slot) => {
    const record = state.records.get(slot.id);
    return record?.file || record?.pendingFile;
  }).length;
}

function countAppliedRecords() {
  return currentSlots().filter((slot) => state.records.get(slot.id)?.applied).length;
}

function updateApplyAllButton() {
  if (els.applyAllButton) els.applyAllButton.disabled = false;
}

function setLibraryState(text) {
  if (els.libraryState) els.libraryState.textContent = text;
}

function clearPendingFields(record) {
  const nextRecord = { ...record };
  delete nextRecord.pendingFile;
  delete nextRecord.pendingName;
  delete nextRecord.pendingSize;
  delete nextRecord.pendingTypeLabel;
  delete nextRecord.pendingRefreshMonth;
  delete nextRecord.pendingSavedAt;
  return nextRecord;
}

function getRefreshMonth(fileName, fallbackTime) {
  const name = String(fileName || "");
  const compact = name.match(/(20\d{2})(0[1-9]|1[0-2])/);
  if (compact) return `${compact[1]}-${compact[2]}`;
  const separated = name.match(/(20\d{2})[-_.年]+(0?[1-9]|1[0-2])/);
  if (separated) return `${separated[1]}-${String(separated[2]).padStart(2, "0")}`;
  return getMonthFromDate(fallbackTime);
}

function getMonthFromDate(value) {
  const date = new Date(value);
  if (Number.isNaN(date.getTime())) return "--";
  return `${date.getFullYear()}-${String(date.getMonth() + 1).padStart(2, "0")}`;
}

function getLatestAppliedTime() {
  const times = currentSlots()
    .map((slot) => state.records.get(slot.id)?.appliedAt)
    .filter(Boolean)
    .sort();
  if (!times.length) return "--";
  return formatDateTime(times.at(-1));
}

function getFileTypeLabel(file) {
  const extension = String(file?.name || "").split(".").pop()?.toLowerCase();
  if (extension === "xlsx" || extension === "xls" || extension === "xlsm") return "Excel 工作簿";
  if (extension === "csv") return "CSV 文件";
  return file?.type || "表格文件";
}

function formatDateTime(value) {
  if (!value) return "--";
  const date = new Date(value);
  if (Number.isNaN(date.getTime())) return "--";
  return new Intl.DateTimeFormat("zh-CN", {
    timeZone: "Asia/Shanghai",
    year: "numeric",
    month: "2-digit",
    day: "2-digit",
    hour: "2-digit",
    minute: "2-digit",
  }).format(date);
}

function formatFileSize(size = 0) {
  if (!Number.isFinite(size) || size <= 0) return "0 B";
  const units = ["B", "KB", "MB", "GB"];
  let value = size;
  let unitIndex = 0;
  while (value >= 1024 && unitIndex < units.length - 1) {
    value /= 1024;
    unitIndex += 1;
  }
  return `${value.toFixed(value >= 10 || unitIndex === 0 ? 0 : 1)} ${units[unitIndex]}`;
}

function formatMetricNumber(value) {
  return new Intl.NumberFormat("zh-CN", {
    maximumFractionDigits: Number.isInteger(value) ? 0 : 2,
  }).format(value || 0);
}

function escapeHtml(value) {
  return String(value ?? "").replace(/[&<>"']/g, (char) => ({
    "&": "&amp;",
    "<": "&lt;",
    ">": "&gt;",
    '"': "&quot;",
    "'": "&#39;",
  })[char]);
}

function openDb() {
  return new Promise((resolve,reject)=>{
    const request=indexedDB.open(DB_NAME,1);
    request.onupgradeneeded=()=>request.result.createObjectStore(STORE_NAME,{keyPath:'id'});
    request.onerror=()=>reject(request.error);
    request.onblocked=()=>reject(new Error('文件缓存被其他窗口占用，请关闭其他窗口后重试'));
    request.onsuccess=()=>{const db=request.result;db.onversionchange=()=>db.close();resolve(db);};
  });
}
function runStoreRequest(db,mode,action){
  return new Promise((resolve,reject)=>{
    const tx=db.transaction(STORE_NAME,mode);let result;
    const request=action(tx.objectStore(STORE_NAME));
    request.onsuccess=()=>{result=request.result;};
    tx.oncomplete=()=>resolve(result);
    tx.onerror=tx.onabort=()=>reject(tx.error||new Error('文件保存未完成'));
  });
}
function getRecord(db,key){return runStoreRequest(db,'readonly',store=>store.get(key));}
function putRecord(db,record){return runStoreRequest(db,'readwrite',store=>store.put(record));}
function deleteRecord(db,key){return runStoreRequest(db,'readwrite',store=>store.delete(key));}
async function deleteLibraryDatabase(){const db=await openDb();try{await runStoreRequest(db,'readwrite',store=>store.clear());}finally{db.close();}}

init().catch((error) => {
  console.error(error);
  setLibraryState("读取失败");
});
