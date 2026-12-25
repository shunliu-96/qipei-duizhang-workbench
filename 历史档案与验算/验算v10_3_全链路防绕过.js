/**
 * v1.0.3 第二轮深度审计 9 项阻塞/高危漏洞专项回归验算脚本
 * 覆盖：
 *  1. [阻塞#1] 关单后增删/清空/重算/导入一律拦截；撤销关单写审计日志后才重开编辑
 *  2. [阻塞#2] 仓库修改单据明细表不点“立即核对”直接提交，提交前必须自动重算刷新
 *  3. [阻塞#3] 异常台账严禁通过下拉框或事件手动改成“已闭环”
 *  4. [阻塞#4] “拒收超收”必须真正从良品入库数与仓库凭单中扣除，同时保留到场数追溯
 *  5. [高危#5] 同一浏览器打开不同采购单的标签页绝不互相覆盖（跨单据隔离）
 *  6. [高危#6] 流程动作菜单全部结构化进入计算状态（驳回涨价按合同价 / 超收作免费备品 / 复合动作）
 *  7. [高危#7] 已归档异常在单据修正后自动联动进入“待复核”并更新/清零风险，不留过期旧风险
 *  8. [高危#8] 导入入口接入岗位与流转门禁（已提交/已关单/老板台禁止直接覆盖）
 *  9. [高危#9] 处置动作切换设置脏标记，并发快照到达时拦截静默覆盖并提示人工冲突处理
 */
const fs = require("fs");
const path = require("path");
const vm = require("vm");
const assert = require("assert");

const ROOT = path.resolve(__dirname, "..");
const engineCode = fs.readFileSync(path.join(ROOT, "核心对账引擎.js"), "utf8");
const demoCode = fs.readFileSync(path.join(ROOT, "测试样本数据.js"), "utf8");
const html = fs.readFileSync(path.join(ROOT, "index.html"), "utf8");
const scriptMatch = html.match(/<script>\s*([\s\S]*?)<\/script>\s*<\/body>/);
assert(scriptMatch, "未能提取 index.html 内联脚本");
const inlineScript = scriptMatch[1];

function createAppSandbox() {
  const elements = new Map();
  const makeEl = (id, tag) => {
    const listeners = {};
    const el = {
      id: id || "",
      tagName: (tag || "DIV").toUpperCase(),
      value: "",
      textContent: "",
      innerHTML: "",
      disabled: false,
      title: "",
      checked: false,
      style: { display: "" },
      dataset: {},
      offsetWidth: 100,
      offsetLeft: 0,
      children: [],
      classList: {
        _set: new Set(),
        add(...cs) { cs.forEach(c => this._set.add(c)); },
        remove(...cs) { cs.forEach(c => this._set.delete(c)); },
        toggle(c, f) { if (f === undefined) { if (this._set.has(c)) this._set.delete(c); else this._set.add(c); } else if (f) this._set.add(c); else this._set.delete(c); },
        contains(c) { return this._set.has(c); }
      },
      addEventListener(type, fn) {
        if (!listeners[type]) listeners[type] = [];
        listeners[type].push(fn);
      },
      dispatch(type, evt) {
        (listeners[type] || []).forEach(fn => fn(evt));
        if (type === "click" && typeof el.onclick === "function") el.onclick(evt || {});
      },
      click() {
        if (el.disabled) return;
        if (typeof el.onclick === "function") el.onclick({ target: el });
        (listeners.click || []).forEach(fn => fn({ target: el }));
      },
      appendChild(child) {
        this.children.push(child);
        return child;
      },
      querySelector() { return null; },
      querySelectorAll() { return []; }
    };
    return el;
  };
  const getEl = id => {
    if (!elements.has(id)) elements.set(id, makeEl(id));
    return elements.get(id);
  };

  const roleBtns = ["all", "warehouse", "procurement", "finance", "boss"].map(r => {
    const b = makeEl("role_" + r, "BUTTON");
    b.dataset.role = r;
    return b;
  });
  const tabBtns = ["warehouse", "procurement", "finance"].map(t => {
    const b = makeEl("tab_" + t, "BUTTON");
    b.dataset.tab = t;
    return b;
  });
  const wsBtns = ["detail", "notice", "ledger", "master"].map(p => {
    const b = makeEl("ws_" + p, "BUTTON");
    b.dataset.pane = p;
    return b;
  });

  const storageMap = new Map();
  const postedMessages = [];
  const exportedFiles = [];

  class FakeFileReader {
    readAsArrayBuffer(file) {
      this.result = file._buf || new ArrayBuffer(0);
      if (typeof this.onload === "function") this.onload();
    }
  }

  const sandbox = {
    console,
    Math,
    Date,
    Number,
    String,
    Boolean,
    Array,
    Object,
    Set,
    Map,
    RegExp,
    JSON,
    parseFloat,
    parseInt,
    isNaN,
    isFinite,
    Uint8Array,
    ArrayBuffer,
    TextDecoder,
    FileReader: FakeFileReader,
    setTimeout: () => 0,
    clearTimeout: () => {},
    requestAnimationFrame: fn => fn(Date.now() + 9999),
    performance: { now: () => Date.now() },
    BroadcastChannel: function () {
      return { postMessage: msg => postedMessages.push(msg), onmessage: null };
    },
    localStorage: {
      getItem: k => (storageMap.has(k) ? storageMap.get(k) : null),
      setItem: (k, v) => storageMap.set(k, String(v))
    },
    navigator: { clipboard: { writeText: async () => {} } },
    document: {
      body: { className: "" },
      getElementById: getEl,
      createElement: tag => makeEl("", tag),
      querySelectorAll: sel => {
        if (sel.includes("#roleBar")) return roleBtns;
        if (sel.includes(".tab-btn")) return tabBtns;
        if (sel.includes("#workspaceTabs")) return wsBtns;
        return [];
      }
    },
    window: {
      addEventListener() {},
      XLSX: {
        utils: {
          book_new: () => ({ sheets: {} }),
          aoa_to_sheet: aoa => aoa,
          book_append_sheet: (wb, ws, name) => { wb.sheets[name] = ws; },
          sheet_to_json: ws => ws
        },
        read: () => ({ SheetNames: ["Sheet1"], Sheets: { Sheet1: [["料号", "送货品名", "单位", "实收数量", "送货单价", "破损数", "备注"], ["NEW-1", "新导入件", "个", 5, 10, 0, ""]] } }),
        writeFile: (wb, fn) => exportedFiles.push({ fn, sheets: wb.sheets })
      }
    }
  };
  sandbox.globalThis = sandbox;
  vm.runInNewContext(engineCode, sandbox);
  vm.runInNewContext(demoCode, sandbox);
  vm.runInNewContext(
    inlineScript + "\n;window.__T__ = { state, getMeta, runReconcile, loadScenario, switchRole, renderAll, renderBossDashboard, handleDocInput, handleDocDelete, handleImportedFile, handleIncomingSnapshot, broadcastSnapshot, startNextRoundCarryover, shortCloseCurrentOrder, canModifySourceDocs, parseActionDecisions };",
    sandbox
  );
  return { sandbox, elements, postedMessages, exportedFiles };
}

const app = createAppSandbox();
const E = app.sandbox.window.ReconcileEngine;
const T = app.sandbox.window.__T__;

// =========================================================================
// 1. [阻塞#1] 关单后增删/清空/重算/导入全拦截；撤销关单写日志后重开编辑
// =========================================================================
{
  T.loadScenario("wrench_shortage");
  T.switchRole("warehouse");
  app.elements.get("btnWhSubmit").click();
  T.switchRole("procurement");
  app.elements.get("btnPurConfirm").click();
  T.switchRole("finance");
  app.elements.get("btnFinClose").click();
  assert.strictEqual(T.state.workflow.step, "fin_closed", "前置：应已完成财务关单");

  const poLenBefore = T.state.poRows.length;
  const dnLenBefore = T.state.dnRows.length;
  const payBefore = E.summarize(T.state.lines).payableAmt;

  // 尝试新增行、删行、清空、重算、导入：必须全部被拦
  app.elements.get("poAddRowBtn").click();
  app.elements.get("dnAddRowBtn").click();
  assert.strictEqual(T.state.poRows.length, poLenBefore, "阻塞#1失败：关单后不应允许新增采购行");
  assert.strictEqual(T.state.dnRows.length, dnLenBefore, "阻塞#1失败：关单后不应允许新增送货行");

  T.handleDocDelete({ target: { dataset: { del: "po", idx: "0" } } });
  T.handleDocDelete({ target: { dataset: { del: "dn", idx: "0" } } });
  assert.strictEqual(T.state.poRows.length, poLenBefore, "阻塞#1失败：关单后不应允许删除采购行");
  assert.strictEqual(T.state.dnRows.length, dnLenBefore, "阻塞#1失败：关单后不应允许删除送货行");

  app.elements.get("poClearBtn").click();
  app.elements.get("dnClearBtn").click();
  assert.strictEqual(T.state.poRows.length, poLenBefore, "阻塞#1失败：关单后不应允许清空采购单");
  assert.strictEqual(T.state.dnRows.length, dnLenBefore, "阻塞#1失败：关单后不应允许清空送货单");

  assert.strictEqual(T.runReconcile(), false, "阻塞#1失败：关单后普通重算必须返回 false 被拦截");
  assert.strictEqual(E.summarize(T.state.lines).payableAmt, payBefore, "关单后应付快照不得变化");

  const impRes = T.handleImportedFile({ name: "hack.xlsx", _buf: new ArrayBuffer(8) }, "dn");
  assert.strictEqual(impRes, false, "阻塞#1/#8失败：关单后直接导入覆盖必须被拦截");

  // 显式点击「撤销本轮关单并重新审批」后，写审计日志并恢复可编辑
  app.elements.get("btnRevokeFinClose").click();
  assert.strictEqual(T.state.workflow.step, "received", "撤销本轮关单后应退回待仓库复点状态");
  assert(T.state.workflow.logs.some(x => x.action.includes("撤销本轮关单")), "撤销关单必须写入操作审计日志");
  app.elements.get("dnAddRowBtn").click();
  assert.strictEqual(T.state.dnRows.length, dnLenBefore + 1, "撤销关单后应允许正常新增明细");
  console.log("[PASS] 1. [阻塞#1] 关单后增删/清空/重算/导入全拦截 + 显式撤销关单写审计日志");
}

// =========================================================================
// 2. [阻塞#2] 仓库改完单据录入表不点立即核对直接提交，提交前必须强制刷新核对
// =========================================================================
{
  T.loadScenario("wrench_shortage");
  T.switchRole("warehouse");
  const oldGood = E.summarize(T.state.lines).goodQty;
  // 在送货明细表把第 1 行（QP-W012，原 4980）改成 5000，不点立即核对直接提交
  const fakeClassList = { add() {}, toggle() {} };
  T.handleDocInput({ target: { dataset: { doc: "dn", idx: "0", field: "receivedQty" }, value: "5000", classList: fakeClassList } });
  assert.strictEqual(T.state.reconcileStale, true, "修改送货表后必须标记核对结果过期");

  app.postedMessages.length = 0;
  app.elements.get("btnWhSubmit").click();
  assert.strictEqual(T.state.reconcileStale, false, "提交后应已自动刷新核对结果");
  assert.strictEqual(T.state.workflow.step, "wh_submitted");
  const newGood = E.summarize(T.state.lines).goodQty;
  assert.strictEqual(newGood, oldGood + 20, `阻塞#2失败：提交前未自动刷新最新单据，期望良品 ${oldGood + 20}，实际 ${newGood}`);
  const lastBroadcast = app.postedMessages[app.postedMessages.length - 1];
  assert.strictEqual(lastBroadcast.lines[0].receivedQty, 5000, "广播快照中的核对行必须已是最新 5000");
  console.log("[PASS] 2. [阻塞#2] 仓库改单据表后直接提交自动强制重算，杜绝新表配旧账");
}

// =========================================================================
// 3. [阻塞#3] 异常台账严禁手动改成“已闭环”
// =========================================================================
{
  T.state.ledger = [];
  T.loadScenario("wrench_shortage");
  T.switchRole("all");
  app.elements.get("archiveBtn").click();
  assert(T.state.ledger.length >= 1, "前置：应已归档异常台账");
  const origStatus = T.state.ledger[0].status;

  // 页面下拉框 HTML 中绝不允许出现“已闭环”选项
  const ledgerHtml = app.elements.get("ledgerBody").innerHTML;
  assert(!ledgerHtml.includes(">已闭环<") && !ledgerHtml.includes("已闭环（"), "阻塞#3失败：人工台账下拉框绝不能提供已闭环选项");

  // 即使直接派发恶意 change 事件把状态改成“已闭环”，底层也必须硬拦截
  app.elements.get("ledgerBody").dispatch("change", { target: { dataset: { ledgerStatus: "0" }, value: "已闭环" } });
  assert.strictEqual(T.state.ledger[0].status, origStatus, "阻塞#3失败：底层必须拦截手动改为已闭环");
  app.elements.get("ledgerBody").dispatch("change", { target: { dataset: { ledgerStatus: "0" }, value: "已闭环（短结扣款）" } });
  assert.strictEqual(T.state.ledger[0].status, origStatus, "阻塞#3失败：底层必须拦截手动改为已闭环（短结扣款）");

  // 允许在合法人工跟进状态间流转
  app.elements.get("ledgerBody").dispatch("change", { target: { dataset: { ledgerStatus: "0" }, value: "待财务扣款" } });
  assert.strictEqual(T.state.ledger[0].status, "待财务扣款", "合法过程状态变更应放行");
  console.log("[PASS] 3. [阻塞#3] 台账下拉框移除已闭环选项且底层硬拦截绕过");
}

// =========================================================================
// 4. [阻塞#4] “拒收超收”必须真正从良品入库数与仓库凭单扣除，保留到场数追溯
// =========================================================================
{
  T.switchRole("warehouse");
  T.state.workflow = { step: "received", docKey: "PO-OVR|DN-OVR|测", logs: [] };
  T.state.roundState = { roundNo: 1, basePoNo: "PO-OVR", baseDnNo: "DN-OVR", closedMode: "", invoiceMode: "unbilled", shortCloseReason: "", shortCloseSavedAmt: 0, shortClosedAt: "", pendingReturnBadItems: [], history: [] };
  T.state.manualDecisions = { confirmed: {}, rejected: {}, priceConfirmed: {}, priceDecisions: {}, overageDecisions: {}, concessions: {} };
  T.state.roleActionMap = {};
  app.elements.get("metaPoNo").value = "PO-OVR";
  app.elements.get("metaDnNo").value = "DN-OVR";
  app.elements.get("metaSupplier").value = "测试厂";
  T.state.poRows = E.normalizePoRows("料号,品名规格,单位,订购数量,合同单价,已历史入库\nOV1,刹车片,套,10,100,0");
  T.state.dnRows = E.normalizeDnRows("料号,送货品名,单位,实收数量,送货单价,破损数,备注\nOV1,刹车片,套,12,100,0,多发2套");
  T.runReconcile({ force: true });
  assert.strictEqual(T.state.lines[0].goodQty, 12, "未选拒收前到场完好数为 12");

  // 仓库选择「当场原车拒收超收部分」
  app.elements.get("resultBody").dispatch("change", { target: { dataset: { idx: "0", field: "action" }, value: "当场原车拒收超收部分" } });
  const l = T.state.lines[0];
  const sum = E.summarize(T.state.lines);
  assert.strictEqual(l.receivedQty, 12, "应保留到场实收总数 12 供追溯");
  assert.strictEqual(l.rejectedOverageQty, 2, "应独立记录拒收超收数量 2");
  assert.strictEqual(l.goodQty, 10, `阻塞#4失败：拒收超收后可入库良品应为 10，实际 ${l.goodQty}`);
  assert.strictEqual(sum.goodQty, 10, "汇总良品入库必须扣除拒收的 2 套");
  assert.strictEqual(l.actualGoodAmt, 1000, "财务挂账应为合同内 ¥1000");
  assert(T.state.notices.warehouse.includes("实收良品 10套") && T.state.notices.warehouse.includes("超收拒收退回 2套"), "仓库入库凭单必须如实写明良品 10 套与超收拒收 2 套");
  // 重算后依然保留拒收超收决定
  T.runReconcile({ force: true });
  assert.strictEqual(T.state.lines[0].goodQty, 10, "重算后拒收超收良品数 10 不得丢失");
  console.log("[PASS] 4. [阻塞#4] 拒收超收扣除良品入库（到场12 / 拒收2 / 良品入库10），凭单与重算一致");
}

// =========================================================================
// 5. [高危#5] 同一浏览器打开不同采购单的标签页绝不互相覆盖
// =========================================================================
{
  T.loadScenario("wrench_shortage"); // PO-20261222-001
  const origPo = T.getMeta().poNo;
  T.state.lastAppliedVersion = 1;
  T.state.syncVersion = 1;
  // 另一标签页发来完全不同采购单 PO-OTHER-999 的更高版本快照
  const applied = T.handleIncomingSnapshot({
    sender: "other_tab_B",
    version: 99,
    ts: Date.now() + 5000,
    docKey: "PO-OTHER-999|DN-OTHER-999|别的厂",
    poNo: "PO-OTHER-999",
    basePoNo: "PO-OTHER-999",
    meta: { supplier: "别的厂", poNo: "PO-OTHER-999", dnNo: "DN-OTHER-999" },
    poRows: [],
    dnRows: [],
    lines: [],
    workflow: { step: "fin_closed", docKey: "PO-OTHER-999|DN-OTHER-999|别的厂", logs: [] },
    ledger: []
  });
  assert.strictEqual(applied, false, "高危#5失败：不同采购单的快照必须返回 false 被拦截");
  assert.strictEqual(T.getMeta().poNo, origPo, "高危#5失败：当前标签页采购单不得被覆盖");
  assert.strictEqual(T.state.workflow.step, "received", "高危#5失败：当前工作流状态不得被其他单据覆盖");
  assert(T.state.pendingForeignSnapshot !== null, "应暂存异单快照供用户主动决定是否切换");
  assert(app.elements.get("liveAlertText").innerHTML.includes("跨单据隔离拦截"), "应明确提示跨单据隔离拦截");
  console.log("[PASS] 5. [高危#5] 不同采购单标签页广播严格隔离，绝不互相覆盖");
}

// =========================================================================
// 6. [高危#6] 动作菜单结构化进入计算（驳回涨价按合同原价 / 超收作免费备品 / 复合动作）
// =========================================================================
{
  // 复现 A：送货价高于合同价，采购选「驳回涨价·按合同原价核销」
  T.switchRole("all");
  T.state.workflow = { step: "wh_submitted", docKey: "PO-P6|DN-P6|测", logs: [] };
  T.state.roundState = { roundNo: 1, basePoNo: "PO-P6", baseDnNo: "DN-P6", closedMode: "", invoiceMode: "unbilled", shortCloseReason: "", shortCloseSavedAmt: 0, shortClosedAt: "", pendingReturnBadItems: [], history: [] };
  T.state.manualDecisions = { confirmed: {}, rejected: {}, priceConfirmed: {}, priceDecisions: {}, overageDecisions: {}, concessions: {} };
  T.state.roleActionMap = {};
  app.elements.get("metaPoNo").value = "PO-P6";
  app.elements.get("metaDnNo").value = "DN-P6";
  T.state.poRows = E.normalizePoRows("料号,品名规格,单位,订购数量,合同单价,已历史入库\nPR1,火花塞,个,10,50,0");
  T.state.dnRows = E.normalizeDnRows("料号,送货品名,单位,实收数量,送货单价,破损数,备注\nPR1,火花塞,个,10,60,0,涨价");
  T.runReconcile({ force: true });
  assert.strictEqual(T.state.lines[0].severity, "error", "涨价前应为 error");
  T.switchRole("procurement");
  app.elements.get("resultBody").dispatch("change", { target: { dataset: { idx: "0", field: "action" }, value: "驳回涨价·按合同原价核销" } });
  assert.strictEqual(T.state.lines[0].priceDecision, "contract", "高危#6A失败：priceDecision 应为 contract");
  assert.strictEqual(T.state.lines[0].priceConfirmedByPo, true, "高危#6A失败：priceConfirmedByPo 应为 true");
  assert.strictEqual(T.state.lines[0].riskAmt, 0, "高危#6A失败：按合同原价核销后风险额应为 0");
  assert.strictEqual(T.state.lines[0].severity, "ok", "高危#6A失败：价格异常应解除为 ok");

  // 复现 B：超收作免费备品（0元）
  T.switchRole("all");
  T.state.workflow = { step: "wh_submitted", docKey: "PO-P6B|DN-P6B|测", logs: [] };
  T.state.manualDecisions = { confirmed: {}, rejected: {}, priceConfirmed: {}, priceDecisions: {}, overageDecisions: {}, concessions: {} };
  T.state.poRows = E.normalizePoRows("料号,品名规格,单位,订购数量,合同单价,已历史入库\nFG1,滤清器,个,10,100,0");
  T.state.dnRows = E.normalizeDnRows("料号,送货品名,单位,实收数量,送货单价,破损数,备注\nFG1,滤清器,个,12,100,0,多2个");
  T.runReconcile({ force: true });
  assert.strictEqual(T.state.lines[0].riskAmt, 200, "未确认免费备品前超收暂扣应为 200");
  T.switchRole("procurement");
  app.elements.get("resultBody").dispatch("change", { target: { dataset: { idx: "0", field: "action" }, value: "确认超收作免费备品（0元）" } });
  assert.strictEqual(T.state.lines[0].overageDecision, "free_gift", "高危#6B失败：overageDecision 应为 free_gift");
  assert.strictEqual(T.state.lines[0].goodQty, 12, "免费备品收下后良品总入库为 12（含2个免费备品）");
  assert.strictEqual(T.state.lines[0].actualGoodAmt, 1000, "免费备品 0 元，应付保持 ¥1000");
  assert.strictEqual(T.state.lines[0].riskAmt, 0, `高危#6B失败：免费备品确认后不应再暂扣 ¥200，实际 ${T.state.lines[0].riskAmt}`);
  assert.strictEqual(T.state.lines[0].severity, "ok", "免费备品确认后无其他异常应恢复 ok");

  // 复现 C：复合动作「拒收超收退回 + 驳回涨价按合同价核销」同时生效双维度
  T.switchRole("all");
  T.state.workflow = { step: "wh_submitted", docKey: "PO-P6C|DN-P6C|测", logs: [] };
  T.state.manualDecisions = { confirmed: {}, rejected: {}, priceConfirmed: {}, priceDecisions: {}, overageDecisions: {}, concessions: {} };
  T.state.poRows = E.normalizePoRows("料号,品名规格,单位,订购数量,合同单价,已历史入库\nCP1,机滤,个,10,100,0");
  T.state.dnRows = E.normalizeDnRows("料号,送货品名,单位,实收数量,送货单价,破损数,备注\nCP1,机滤,个,12,120,0,多2且涨价");
  T.runReconcile({ force: true });
  T.switchRole("procurement");
  app.elements.get("resultBody").dispatch("change", { target: { dataset: { idx: "0", field: "action" }, value: "拒收超收退回 + 驳回涨价按合同价核销" } });
  assert.strictEqual(T.state.lines[0].overageDecision, "reject");
  assert.strictEqual(T.state.lines[0].priceDecision, "contract");
  assert.strictEqual(T.state.lines[0].goodQty, 10, "复合动作拒收超收后良品应扣除为 10");
  assert.strictEqual(T.state.lines[0].actualGoodAmt, 1000, "复合动作按合同价应付 ¥1000");
  assert(!T.state.lines[0].tags.some(t => t.includes("单价不符")), "复合动作驳回涨价后单价不符标签应解除");
  console.log("[PASS] 6. [高危#6] 驳回涨价/免费备品/复合动作全部结构化进入算账与库存口径");
}

// =========================================================================
// 7. [高危#7] 已归档异常修正后，台账自动进入“待复核”并清零过期风险，不误导老板看板
// =========================================================================
{
  T.state.ledger = [];
  T.loadScenario("wrench_shortage");
  T.switchRole("all");
  app.elements.get("archiveBtn").click();
  const wrenchLedger = T.state.ledger.find(x => x.sku === "QP-W012");
  assert(wrenchLedger && wrenchLedger.riskAmt === 370, "前置：扳手归档风险应为 370");

  // 修正送货单：把 QP-W012 改回全齐 5000，重新核对
  T.state.dnRows[0].receivedQty = 5000;
  T.runReconcile({ force: true });
  assert.strictEqual(wrenchLedger.status, "待复核", `高危#7失败：单据修正消除异常后，台账应自动转入待复核，实际 ${wrenchLedger.status}`);
  assert.strictEqual(wrenchLedger.riskAmt, 0, `高危#7失败：已消除异常的台账风险额应归零，实际 ${wrenchLedger.riskAmt}`);
  assert(wrenchLedger.staleNotice && wrenchLedger.staleNotice.includes("370.00"), "台账应保留原风险变动提示与历史留痕");
  // 老板看板未闭环风险不再包含已消除的 ¥370（仅剩滤清器 3×24 = ¥72）
  T.switchRole("boss");
  assert.strictEqual(app.elements.get("bRisk").textContent, "¥72.00", `高危#7失败：老板看板应剔除已修正的 370 风险，仅剩 ¥72.00，实际 ${app.elements.get("bRisk").textContent}`);
  console.log("[PASS] 7. [高危#7] 已归档异常修正后自动转「待复核」并同步老板看板，无过期僵尸风险");
}

// =========================================================================
// 8. [高危#8] 导入入口接入岗位与流程门禁
// =========================================================================
{
  T.loadScenario("wrench_shortage");
  // 老板只读视角禁止导入
  T.switchRole("boss");
  assert.strictEqual(T.handleImportedFile({ name: "a.xlsx", _buf: new ArrayBuffer(4) }, "dn"), false, "高危#8失败：老板视角禁止导入");
  // 仓库提交后禁止直接覆盖当前单据
  T.switchRole("warehouse");
  app.elements.get("btnWhSubmit").click();
  assert.strictEqual(T.handleImportedFile({ name: "b.xlsx", _buf: new ArrayBuffer(4) }, "dn"), false, "高危#8失败：仓库提交后禁止直接导入覆盖当前单据");
  // 显式走 asNewDoc=true（作为新单据导入）才允许放行
  assert.strictEqual(T.handleImportedFile({ name: "new.xlsx", _buf: new ArrayBuffer(4) }, "dn", { asNewDoc: true }), true, "显式新建单据导入应允许");
  console.log("[PASS] 8. [高危#8] 导入入口角色与流程门禁生效（老板只读与已提交覆盖均拦截）");
}

// =========================================================================
// 9. [高危#9] 处置动作切换必须打脏标记，并发快照到达时拦截覆盖并提示冲突
// =========================================================================
{
  T.loadScenario("wrench_shortage");
  T.switchRole("warehouse");
  app.elements.get("btnWhSubmit").click(); // 广播后 hasLocalDirty=false
  T.switchRole("procurement");
  assert.strictEqual(T.state.hasLocalDirty, false, "前置：刚同步完应为干净态");

  // 采购修改某行处置动作但暂不提交
  app.elements.get("resultBody").dispatch("change", { target: { dataset: { idx: "0", field: "action" }, value: "不补发 · 短结扣款（原车已拒/退回）" } });
  assert.strictEqual(T.state.hasLocalDirty, true, "高危#9失败：修改处置动作必须设置 hasLocalDirty = true");

  // 此时另一标签页发来同一采购单更高版本的并发快照 -> 必须拦截覆盖并弹冲突提醒
  const curPo = T.getMeta().poNo;
  const curDn = T.getMeta().dnNo;
  const curSup = T.getMeta().supplier;
  const applied = T.handleIncomingSnapshot({
    sender: "other_tab_C",
    version: T.state.lastAppliedVersion + 5,
    ts: Date.now() + 9999,
    docKey: `${curPo}|${curDn}|${curSup}`,
    poNo: curPo,
    basePoNo: curPo,
    meta: { supplier: curSup, poNo: curPo, dnNo: curDn },
    poRows: T.state.poRows,
    dnRows: T.state.dnRows,
    lines: T.state.lines,
    workflow: { step: "wh_submitted", docKey: `${curPo}|${curDn}|${curSup}`, logs: [] },
    roleActionMap: {},
    ledger: T.state.ledger
  });
  assert.strictEqual(applied, false, "高危#9失败：本地有未提交处置动作时，并发快照不得静默覆盖");
  assert(T.state.pendingConflictSnapshot !== null, "应暂存冲突快照供人工决策");
  assert(app.elements.get("liveAlertText").innerHTML.includes("并发冲突提醒"), "必须弹出并发冲突提醒");
  const traceKey = `${T.state.lines[0].sku}||${T.state.lines[0].poName}||${T.state.lines[0].dnName}`;
  assert.strictEqual(T.state.roleActionMap[traceKey].procurement, "不补发 · 短结扣款（原车已拒/退回）", "本地未提交的采购处置动作必须被保住");
  console.log("[PASS] 9. [高危#9] 处置动作设置脏标记 + 并发快照拦截不丢本地动作并弹冲突提醒");
}

console.log("=== v1.0.3 第二轮深度审计全部 9 项阻塞/高危漏洞专项验算全量 PASS ===");
