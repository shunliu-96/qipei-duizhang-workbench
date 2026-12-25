const fs = require("fs");
const vm = require("vm");
const assert = require("assert");
const path = require("path");

const dir = "C:\\Users\\123\\.gemini\\antigravity\\scratch\\赛道八_汽配到货对账台";
const XLSX = require(path.join(dir, "库", "xlsx.full.min.js"));
const engineCode = fs.readFileSync(path.join(dir, "核心对账引擎.js"), "utf8");
const demoCode = fs.readFileSync(path.join(dir, "测试样本数据.js"), "utf8");
const htmlCode = fs.readFileSync(path.join(dir, "index.html"), "utf8");

// 0. 语法检查
new vm.Script(engineCode, { filename: "核心对账引擎.js" });
new vm.Script(demoCode, { filename: "测试样本数据.js" });
const inlineMatches = [...htmlCode.matchAll(/<script>([\s\S]*?)<\/script>/g)];
assert(inlineMatches.length > 0, "未找到 index.html 内联脚本");
const inlineScript = inlineMatches[0][1];
new vm.Script(inlineScript, { filename: "index.html#inline_0" });
console.log("[PASS] 0. 语法检查通过（v0.6）");

// 轻量无头 DOM 沙箱，用于实测前端交互、脱敏、状态机、跨标签同步与看板去重
function createAppSandbox() {
  const elements = new Map();
  const storageMap = new Map();
  const exportedFiles = [];
  const postedMessages = [];

  function makeClassList(el) {
    const set = new Set();
    return {
      add: (...cls) => cls.forEach(c => set.add(c)),
      remove: (...cls) => cls.forEach(c => set.delete(c)),
      toggle: (c, force) => {
        if (force === undefined) {
          if (set.has(c)) set.delete(c); else set.add(c);
        } else if (force) set.add(c); else set.delete(c);
      },
      contains: c => set.has(c),
      toString: () => [...set].join(" ")
    };
  }

  function makeEl(id, extra) {
    const listeners = {};
    const el = Object.assign({
      id: id || "",
      value: "",
      textContent: "",
      _innerHTML: "",
      get innerHTML() { return this._innerHTML; },
      set innerHTML(v) {
        this._innerHTML = String(v || "");
        // 同步提取内部带 id 的按钮/数字节点供事件绑定与断言
        const idMatches = [...this._innerHTML.matchAll(/id="([^"]+)"/g)];
        idMatches.forEach(m => {
          if (!elements.has(m[1])) elements.set(m[1], makeEl(m[1]));
        });
      },
      style: {},
      dataset: {},
      className: "",
      classList: null,
      children: [],
      offsetLeft: 0,
      offsetWidth: 80,
      disabled: false,
      onclick: null,
      getBoundingClientRect: () => ({ left: 0, width: 80, top: 0, height: 32 }),
      querySelector(sel) {
        const m = String(sel).match(/data-role="([^"]+)"/);
        if (m) return roleBtns.find(b => b.dataset.role === m[1]) || roleBtns[0];
        return null;
      },
      querySelectorAll() { return []; },
      appendChild(child) { this.children.push(child); return child; },
      addEventListener(type, fn) {
        if (!listeners[type]) listeners[type] = [];
        listeners[type].push(fn);
      },
      dispatch(type, evt) {
        (listeners[type] || []).forEach(fn => fn(evt));
      },
      click() { if (typeof this.onclick === "function") this.onclick(); }
    }, extra || {});
    el.classList = makeClassList(el);
    return el;
  }

  // 预注册页面所有关键 DOM 节点
  const ids = [
    "roleBar", "roleSlider", "roleHintBar", "collabActionBar", "splitHintBtn",
    "liveAlertBar", "liveAlertText", "liveAlertClose",
    "bossDashboard", "financeFourPillars", "summaryBanner",
    "step1CollapsedBar", "expandStep1Btn", "step1Card",
    "demoBar", "demoDesc", "metaSupplier", "metaPoNo", "metaDnNo",
    "poDropPane", "dnDropPane", "poMappingBar", "dnMappingBar",
    "poTableWrap", "dnTableWrap", "poTableBody", "dnTableBody",
    "poAddRowBtn", "dnAddRowBtn", "poRowCount", "dnRowCount",
    "poInput", "dnInput", "poViewTableBtn", "poViewTextBtn", "dnViewTableBtn", "dnViewTextBtn",
    "poFile", "dnFile", "poTplBtn", "dnTplBtn", "poClearBtn", "dnClearBtn", "ocrBtn",
    "runBtn", "exportCsvBtn", "printSlipBtn", "kpiGrid", "secDetail", "filterBar", "resultBody",
    "secNotice", "exportDeptXlsxBtn", "copyNoticeBtn", "noticeBox",
    "secLedger", "archiveBtn", "clearLedgerBtn", "ledgerStats", "ledgerBody",
    "secAudit", "auditTimeline", "toast",
    "ocrModal", "ocrCloseBtn", "ocrTabReal", "ocrTabDemo", "ocrRealPane", "ocrDemoPane",
    "ocrProvider", "ocrModel", "ocrEndpoint", "ocrApiKey", "ocrFileInput", "ocrStatusText",
    "ocrPreview", "ocrCancelBtn", "ocrRunRealBtn", "ocrDemoSvgWrap", "ocrDemoCancelBtn", "ocrMockBtn",
    "badge-warehouse", "badge-procurement", "badge-finance", "badge-boss"
  ];
  ids.forEach(id => elements.set(id, makeEl(id)));

  const roleBtns = ["all", "warehouse", "procurement", "finance", "boss"].map(r => {
    const b = makeEl("role_" + r, { dataset: { role: r } });
    if (r === "all") b.classList.add("active");
    return b;
  });
  const tabBtns = ["warehouse", "procurement", "finance"].map(t => {
    const b = makeEl("tab_" + t, { dataset: { tab: t } });
    if (t === "warehouse") b.classList.add("active");
    return b;
  });

  const document = {
    body: makeEl("body"),
    getElementById(id) {
      if (!elements.has(id)) elements.set(id, makeEl(id));
      return elements.get(id);
    },
    createElement(tag) { return makeEl("tmp_" + tag); },
    querySelector(sel) {
      if (sel === "#roleBar .role-btn.active") return roleBtns.find(b => b.classList.contains("active")) || roleBtns[0];
      return null;
    },
    querySelectorAll(sel) {
      if (sel === "#roleBar .role-btn") return roleBtns;
      if (sel === ".tab-btn") return tabBtns;
      return [];
    }
  };

  const windowListeners = {};
  const mockXlsx = {
    utils: {
      book_new: () => ({ sheets: {} }),
      aoa_to_sheet: aoa => ({ aoa }),
      book_append_sheet: (wb, ws, name) => { wb.sheets[name] = ws.aoa; }
    },
    writeFile: (wb, filename) => { exportedFiles.push({ filename, sheets: wb.sheets }); }
  };

  const sandbox = {
    console, Date, Math, Set, Map, Array, Object, Number, String, Boolean, RegExp, JSON,
    TextDecoder, parseFloat, parseInt, isFinite,
    setTimeout: (fn) => { return 1; },
    clearTimeout: () => {},
    requestAnimationFrame: (fn) => fn(10000),
    performance: { now: () => 0 },
    document,
    localStorage: {
      getItem: k => storageMap.has(k) ? storageMap.get(k) : null,
      setItem: (k, v) => storageMap.set(k, String(v)),
      removeItem: k => storageMap.delete(k)
    },
    navigator: { clipboard: { writeText: async () => {} } },
    BroadcastChannel: function (name) {
      this.name = name;
      this.onmessage = null;
      this.postMessage = msg => postedMessages.push(msg);
    },
    URL: { createObjectURL: () => "blob:mock", revokeObjectURL: () => {} },
    Blob: function (parts) { this.parts = parts; },
    FileReader: function () {}
  };
  sandbox.window = sandbox;
  sandbox.globalThis = sandbox;
  sandbox.window.XLSX = mockXlsx;
  sandbox.window.addEventListener = (type, fn) => {
    if (!windowListeners[type]) windowListeners[type] = [];
    windowListeners[type].push(fn);
  };

  vm.runInNewContext(engineCode, sandbox);
  vm.runInNewContext(demoCode, sandbox);
  vm.runInNewContext(inlineScript + "\n;window.__TEST__ = { state, getMeta, runReconcile, loadScenario, switchRole, renderAll, renderBossDashboard, handleDocInput, sanitizeOcrItems, handleIncomingSnapshot, broadcastSnapshot, canTransitionWorkflow };", sandbox);

  return { sandbox, elements, roleBtns, tabBtns, exportedFiles, postedMessages, storageMap };
}

// =========================================================================
// 开始 13 项漏洞专项验收 + 全量历史回归
// =========================================================================
const app = createAppSandbox();
const E = app.sandbox.window.ReconcileEngine;
const T = app.sandbox.window.__TEST__;

// 漏洞 #1：同料号采购订单分多行不漏算可挂账金额
{
  const po = E.normalizePoRows(`料号,品名规格,单位,订购数量,合同单价,已历史入库
A001,测试垫片,个,5,100,0
A001,测试垫片,个,5,100,0`);
  const dn = E.normalizeDnRows(`料号,送货品名,单位,实收数量,送货单价,破损数,备注
A001,测试垫片,个,10,100,0,合箱送达`);
  const lines = E.reconcileOrders(po, dn);
  const sum = E.summarize(lines);
  assert.strictEqual(lines.length, 2);
  assert.strictEqual(sum.payableAmt, 1000, `漏洞#1失败：应付应为 1000，实际 ${sum.payableAmt}`);
  assert.strictEqual(sum.diffAbs, 0, `漏洞#1失败：差异应为 0，实际 ${sum.diffAbs}`);
  assert.strictEqual(sum.frozenAmt, 0, `漏洞#1失败：暂扣应为 0，实际 ${sum.frozenAmt}`);
  console.log("[PASS] #1 同料号多行采购分摊：应付=1000，差异=0");
}

// 漏洞 #2：同料号送货不同单位禁止合并并强制锁账
{
  const po = E.normalizePoRows(`料号,品名规格,单位,订购数量,合同单价,已历史入库
A002,刹车片,套,10,100,0`);
  const dn = E.normalizeDnRows(`料号,送货品名,单位,实收数量,送货单价,破损数,备注
A002,刹车片,套,10,100,0,整套
A002,刹车片,个,10,100,0,散片`);
  const lines = E.reconcileOrders(po, dn);
  const sum = E.summarize(lines);
  assert.strictEqual(lines.length, 2, "漏洞#2失败：不同单位拆行必须独立保留，绝不合并");
  assert.strictEqual(sum.payableAmt, 0, `漏洞#2失败：同料号多单位冲突必须锁账为 0，实际 ${sum.payableAmt}`);
  assert(lines.every(l => l.tags.includes("同料号多单位冲突")), "漏洞#2失败：冲突行应全部标记同料号多单位冲突");
  console.log("[PASS] #2 同料号送货多单位冲突隔离锁账：2 行保留，应付=0");
}

// 漏洞 #3：缺少送货单位时强制锁账并提示“单位缺失待核”
{
  const po = E.normalizePoRows(`料号,品名规格,单位,订购数量,合同单价,已历史入库
A003,减震器,套,10,100,0`);
  const dn = E.normalizeDnRows(`料号,送货品名,单位,实收数量,送货单价,破损数,备注
A003,减震器,,10,100,0,未写单位`);
  const lines = E.reconcileOrders(po, dn);
  const sum = E.summarize(lines);
  assert(lines[0].tags.includes("单位缺失待核"), `漏洞#3失败：应触发单位缺失待核，实际 ${lines[0].tags}`);
  assert.strictEqual(lines[0].actualGoodAmt, 0, "漏洞#3失败：缺单位必须锁账为 0");
  assert.strictEqual(sum.payableAmt, 0);
  assert.strictEqual(lines[0].severity, "error");
  console.log("[PASS] #3 缺失送货单位锁账拦截：单位缺失待核，应付=0");
}

// 漏洞 #4：表格补录缺失单价同步更新 hasDnPrice 并解除缺价锁账
{
  T.state.poRows = E.normalizePoRows(`料号,品名规格,单位,订购数量,合同单价,已历史入库\nP04,滤芯,个,10,100,0`);
  T.state.dnRows = E.normalizeDnRows(`料号,送货品名,单位,实收数量,送货单价,破损数,备注\nP04,滤芯,个,10,,0,缺价`);
  T.runReconcile();
  assert.strictEqual(T.state.dnRows[0].hasDnPrice, false);
  assert.strictEqual(E.summarize(T.state.lines).payableAmt, 0, "补录前应锁定 0");
  assert(app.elements.get("dnTableBody").innerHTML.includes('placeholder="缺价"'), "缺价输入框应显示占位提示而非 0");
  // 模拟用户在表格中输入 100
  const fakeClassList = { add() {}, toggle() {} };
  T.handleDocInput({ target: { dataset: { doc: "dn", idx: "0", field: "dnPrice" }, value: "100", classList: fakeClassList } });
  T.runReconcile();
  assert.strictEqual(T.state.dnRows[0].hasDnPrice, true, "漏洞#4失败：补录单价后 hasDnPrice 应为 true");
  assert.strictEqual(E.summarize(T.state.lines).payableAmt, 1000, "漏洞#4失败：补录单价后应付应恢复 1000");
  // 清空后恢复缺价锁定
  T.handleDocInput({ target: { dataset: { doc: "dn", idx: "0", field: "dnPrice" }, value: "", classList: fakeClassList } });
  T.runReconcile();
  assert.strictEqual(T.state.dnRows[0].hasDnPrice, false, "漏洞#4失败：清空单价后应恢复缺价态");
  assert.strictEqual(E.summarize(T.state.lines).payableAmt, 0);
  console.log("[PASS] #4 表格补录/清空单价实时切换 hasDnPrice 与锁账状态");
}

// 漏洞 #5：模糊匹配人工驳回后重算绝不回退，且字段完整
{
  T.loadScenario("messy_mixed");
  const fuzzyIdx = T.state.lines.findIndex(l => l.matchType === "AI品名模糊对齐");
  assert(fuzzyIdx >= 0, "场景二应存在模糊对齐行");
  const fuzzyDnName = T.state.lines[fuzzyIdx].dnName;
  const fuzzyDnUnit = T.state.lines[fuzzyIdx].dnUnit;
  // 模拟点击“标为错发”
  app.elements.get("resultBody").dispatch("click", { target: { dataset: { reject: String(fuzzyIdx) } } });
  const afterRejectUnordered = T.state.lines.filter(l => l.isUnordered);
  assert.strictEqual(afterRejectUnordered.length, 2, "漏洞#5失败：驳回后应有 2 条未订购错发（原雨刮 + 驳回项）");
  const rejectedDnLine = afterRejectUnordered.find(l => l.dnName === fuzzyDnName);
  assert(rejectedDnLine && rejectedDnLine.dnUnit === fuzzyDnUnit && rejectedDnLine.hasDnPrice === true && rejectedDnLine.dnRowIndices.length === 1, "漏洞#5失败：驳回拆出项必须保留完整业务字段");
  // 再次点击“立即自动核对”
  T.runReconcile();
  assert.strictEqual(T.state.lines.filter(l => l.matchType === "AI品名模糊对齐").length, 0, "漏洞#5失败：重算后人工驳回决不能回退成模糊匹配");
  console.log("[PASS] #5 模糊匹配驳回持久化且重算零回退、字段完整（驳回项：" + fuzzyDnName + "）");
}

// 漏洞 #6：OCR 返回 Infinity / 1e309 / 负数全部拦截
{
  const maliciousJson = JSON.parse(`{"items":[
    {"sku":"BAD1","name":"溢出货","unit":"个","receivedQty":1e309,"dnPrice":10,"damagedQty":0},
    {"sku":"BAD2","name":"负价货","unit":"个","receivedQty":5,"dnPrice":-20,"damagedQty":0},
    {"sku":"OK1","name":"正常缺价件","unit":"套","receivedQty":12,"dnPrice":null,"damagedQty":1}
  ]}`);
  const { validRows, rejectedReasons } = T.sanitizeOcrItems(maliciousJson.items);
  assert.strictEqual(validRows.length, 1, "漏洞#6失败：应只放行 1 条合法行");
  assert.strictEqual(rejectedReasons.length, 2, "漏洞#6失败：应拦截 2 条异常数值行");
  assert.strictEqual(validRows[0].sku, "OK1");
  assert.strictEqual(validRows[0].hasDnPrice, false);
  console.log("[PASS] #6 OCR 边界校验成功拦截 Infinity 与负数：", rejectedReasons.join(" | "));
}

// 漏洞 #7：财务越级关单拦截 & 切单自动重置工作流
{
  T.loadScenario("wrench_shortage");
  assert.strictEqual(T.state.workflow.step, "received");
  T.switchRole("finance");
  // 越级直接点财务关闭
  app.elements.get("btnFinClose").click();
  assert.strictEqual(T.state.workflow.step, "received", "漏洞#7失败：未经仓库和采购前，财务绝不能越级关单");
  // 正常推进：仓库 -> 采购 -> 财务
  T.switchRole("warehouse");
  app.elements.get("btnWhSubmit").click();
  assert.strictEqual(T.state.workflow.step, "wh_submitted");
  T.switchRole("procurement");
  app.elements.get("btnPurConfirm").click();
  assert.strictEqual(T.state.workflow.step, "pur_confirmed");
  T.switchRole("finance");
  app.elements.get("btnFinClose").click();
  assert.strictEqual(T.state.workflow.step, "fin_closed");
  // 切换到新单据后必须重置
  T.loadScenario("partial_batch");
  assert.strictEqual(T.state.workflow.step, "received", "漏洞#7失败：切换新单据后工作流必须自动重置");
  console.log("[PASS] #7 严格状态机防越级关单 + 换单自动重置通过");
}

// 漏洞 #8：仓库视角禁用财务 Tab 与全量财务导出
{
  T.loadScenario("wrench_shortage");
  T.switchRole("warehouse");
  const finTab = app.tabBtns.find(b => b.dataset.tab === "finance");
  finTab.click();
  assert.strictEqual(T.state.activeTab, "warehouse", "漏洞#8失败：仓库视角禁止切换到财务通知 Tab");
  const beforeCnt = app.exportedFiles.length;
  app.elements.get("exportCsvBtn").click();
  assert.strictEqual(app.exportedFiles.length, beforeCnt + 1);
  const lastExport = app.exportedFiles[app.exportedFiles.length - 1];
  const exportedText = JSON.stringify(lastExport);
  assert(!exportedText.includes("合同单价") && !exportedText.includes("可挂账") && !exportedText.includes("暂扣"), "漏洞#8失败：仓库视角导出内容绝不能包含财务金额字段");
  console.log("[PASS] #8 仓库视角财务 Tab 拦截 + 强制无价导出通过");
}

// 漏洞 #9：跨标签同步完整状态（含台账与文本框）+ 拒绝旧快照覆盖
{
  T.switchRole("all");
  T.loadScenario("wrench_shortage");
  T.state.syncVersion = 5;
  T.state.lastAppliedVersion = 5;
  T.state.lastAppliedTs = 2000;
  // 发一个旧快照 version=3 -> 必须被丢弃
  T.handleIncomingSnapshot({
    sender: "other_tab",
    version: 3,
    ts: 1500,
    meta: { supplier: "旧供应商", poNo: "OLD", dnNo: "OLD" },
    poRows: [],
    dnRows: [],
    lines: [],
    ledger: []
  });
  assert.strictEqual(app.elements.get("metaPoNo").value, "PO-20261222-001", "漏洞#9失败：旧版本快照绝不能覆盖当前单据");
  // 发一个同单据的新快照 version=6（含新台账）-> 必须完整更新含文本框与台账（不同单据拦截由 v10.3 专项验算覆盖）
  const curPoNo = app.elements.get("metaPoNo").value;
  const fakeLedger = [{ id: "lg_sync", dedupKey: `${curPoNo}|DN-NEW|s1`, poNo: curPoNo, dnNo: "DN-NEW", supplier: "新供应商", sku: "S1", name: "同步件", tags: ["少发 1"], riskAmt: 50, status: "待补发尾货" }];
  const fakePo = E.normalizePoRows("料号,品名规格,单位,订购数量,合同单价,已历史入库\nS1,同步件,个,10,50,0");
  const fakeDn = E.normalizeDnRows("料号,送货品名,单位,实收数量,送货单价,破损数,备注\nS1,同步件,个,9,50,0,少1");
  T.handleIncomingSnapshot({
    sender: "other_tab",
    version: 6,
    ts: 3000,
    basePoNo: curPoNo,
    docKey: `${curPoNo}|DN-NEW|新供应商`,
    meta: { supplier: "新供应商", poNo: curPoNo, dnNo: "DN-NEW" },
    poRows: fakePo,
    dnRows: fakeDn,
    lines: E.reconcileOrders(fakePo, fakeDn),
    workflow: { step: "wh_submitted", docKey: `${curPoNo}|DN-NEW|新供应商`, logs: [] },
    ledger: fakeLedger
  });
  assert.strictEqual(T.state.ledger.length, 1, "漏洞#9失败：新快照台账未同步");
  assert(app.elements.get("poInput").value.includes("同步件"), "漏洞#9失败：新快照未同步刷新 poInput 文本框");
  assert(app.elements.get("dnInput").value.includes("少1"), "漏洞#9失败：新快照未同步刷新 dnInput 文本框");
  console.log("[PASS] #9 跨标签版本防旧覆盖 + 台账/文本框全量同步通过");
}

// 漏洞 #10：CSV 导出防公式注入（数值保留，危险文本加 ' 前缀）
{
  const po = E.normalizePoRows(`料号,品名规格,单位,订购数量,合同单价,已历史入库\nF1,"=HYPERLINK(""https://evil"",""点我"")",个,10,20,0`);
  const dn = E.normalizeDnRows(`料号,送货品名,单位,实收数量,送货单价,破损数,备注\nF1,"=HYPERLINK(""https://evil"",""点我"")",个,8,20,0,+cmd|calc`);
  const csv = E.exportLedgerCsv({ poNo: "PO-F", dnNo: "DN-F", supplier: "@EVIL" }, E.reconcileOrders(po, dn));
  assert(csv.includes("\"'@EVIL\""), "漏洞#10失败：@ 开头供应商未转义");
  assert(csv.includes("\"'=HYPERLINK"), "漏洞#10失败：= 开头品名未转义");
  assert(csv.includes("\"'+cmd|calc\""), "漏洞#10失败：+ 开头备注未转义");
  assert(csv.includes("\"-2\""), "漏洞#10失败：合法纯数字差异 -2 不应被误加单引号");
  console.log("[PASS] #10 CSV 防公式注入与纯数值保留校验通过");
}

// 漏洞 #11：按合同价核销后风险额非负且与汇总严格一致
{
  const po = E.normalizePoRows(`料号,品名规格,单位,订购数量,合同单价,已历史入库\nK1,缺价件,个,10,100,0`);
  const dn = E.normalizeDnRows(`料号,送货品名,单位,实收数量,送货单价,破损数,备注\nK1,缺价件,个,10,,0,缺价`);
  const lines = E.reconcileOrders(po, dn);
  lines[0].priceConfirmedByPo = true;
  E.evaluateLine(lines[0]);
  const sum = E.summarize(lines);
  assert.strictEqual(lines[0].actualGoodAmt, 1000);
  assert.strictEqual(lines[0].riskAmt, 0, `漏洞#11失败：按合同价核销后 riskAmt 应为 0，实际 ${lines[0].riskAmt}`);
  assert.strictEqual(sum.frozenAmt, 0);
  const notices = E.buildNotices({ supplier: "测", poNo: "P1", dnNo: "D1" }, lines, sum);
  assert(!notices.finance.includes("¥-") && !notices.finance.includes("-¥"), "漏洞#11失败：财务通知中不应出现负数风险");
  console.log("[PASS] #11 按合同价核销后 riskAmt=0、汇总=0、无负风险");
}

// 漏洞 #12：多行送货合并后改数回写，重算绝不丢失（仓库复点阶段）
{
  T.switchRole("warehouse");
  T.state.workflow.step = "received";
  T.state.poRows = E.normalizePoRows(`料号,品名规格,单位,订购数量,合同单价,已历史入库\nM12,刹车盘,个,100,50,0`);
  T.state.dnRows = E.normalizeDnRows(`料号,送货品名,单位,实收数量,送货单价,破损数,备注\nM12,刹车盘,个,60,50,1,箱1\nM12,刹车盘,个,40,50,2,箱2`);
  T.runReconcile();
  assert.strictEqual(T.state.lines[0].dnRowIndices.length, 2);
  // 在核对表修改实收为 90、破损为 5
  app.elements.get("resultBody").dispatch("change", { target: { dataset: { idx: "0", field: "receivedQty" }, value: "90" } });
  app.elements.get("resultBody").dispatch("change", { target: { dataset: { idx: "0", field: "damagedQty" }, value: "5" } });
  const totalRecvInDn = T.state.dnRows.reduce((s, r) => s + r.receivedQty, 0);
  const totalDmgInDn = T.state.dnRows.reduce((s, r) => s + r.damagedQty, 0);
  assert.strictEqual(totalRecvInDn, 90, `漏洞#12失败：回写后送货单总实收应为 90，实际 ${totalRecvInDn}`);
  assert.strictEqual(totalDmgInDn, 5, `漏洞#12失败：回写后送货单总破损应为 5，实际 ${totalDmgInDn}`);
  // 再点重新核对，数字必须保持 90 / 5
  T.runReconcile();
  assert.strictEqual(T.state.lines[0].receivedQty, 90, "漏洞#12失败：重算后实收数丢失");
  assert.strictEqual(T.state.lines[0].damagedQty, 5, "漏洞#12失败：重算后破损数丢失");
  console.log("[PASS] #12 多行合并送货反向分摊回写 + 重算保值通过");
}

// 漏洞 #13：老板看板归档去重（同一异常绝不翻倍计算）
{
  T.state.ledger = [];
  T.loadScenario("wrench_shortage"); // 本单暂扣 442
  T.switchRole("boss");
  const riskBefore = app.elements.get("bRisk").textContent;
  assert.strictEqual(riskBefore, "¥442.00", `归档前老板看板应为 ¥442.00，实际 ${riskBefore}`);
  // 由全流程/采购视角归档当前单据异常到台账，再回老板看板校验去重（严守老板只读红线）
  T.switchRole("all");
  app.elements.get("archiveBtn").click();
  assert.strictEqual(T.state.ledger.length, 2);
  T.switchRole("boss");
  T.renderBossDashboard();
  const riskAfter = app.elements.get("bRisk").textContent;
  assert.strictEqual(riskAfter, "¥442.00", `漏洞#13失败：归档后老板看板必须去重保持 ¥442.00，实际 ${riskAfter}`);
  console.log("[PASS] #13 老板看板归档去重通过：归档前后止损额均精确为 ¥442.00");
}

console.log("=== v0.6 全部 13 项审计漏洞专项验收全量 PASS ===");
