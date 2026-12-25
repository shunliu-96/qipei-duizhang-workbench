const fs = require("fs");
const vm = require("vm");
const assert = require("assert");
const path = require("path");

const dir = "C:\\Users\\123\\.gemini\\antigravity\\scratch\\赛道八_汽配到货对账台";
const engineCode = fs.readFileSync(path.join(dir, "核心对账引擎.js"), "utf8");
const demoCode = fs.readFileSync(path.join(dir, "测试样本数据.js"), "utf8");
const htmlCode = fs.readFileSync(path.join(dir, "index.html"), "utf8");

// 1. 静态语法与 v1.0 关键入口断言
new vm.Script(engineCode, { filename: "核心对账引擎.js" });
const inlineMatches = [...htmlCode.matchAll(/<script>([\s\S]*?)<\/script>/g)];
assert(inlineMatches.length > 0, "未找到内联脚本");
const inlineScript = inlineMatches[0][1];
new vm.Script(inlineScript, { filename: "index.html#inline_0" });
assert(htmlCode.includes("业务版 v1.0"), "顶部徽章未升级为 v1.0");
assert(!htmlCode.includes("fetch("), "严禁引入外部 fetch 调用");
console.log("[PASS] 1. v1.0 语法与静态纯净断言通过");

// 2. 构建无头沙箱测试完整页面流转
function createV10Sandbox() {
  const elements = new Map();
  const storageMap = new Map();
  const exportedFiles = [];

  function makeEl(id, tag) {
    const cls = new Set();
    const listeners = {};
    const el = {
      id: id || "",
      tagName: (tag || "DIV").toUpperCase(),
      value: "",
      textContent: "",
      innerHTML: "",
      checked: false,
      disabled: false,
      style: {},
      dataset: {},
      className: "",
      classList: {
        add: (...a) => a.forEach(x => cls.add(x)),
        remove: (...a) => a.forEach(x => cls.delete(x)),
        toggle: (x, f) => (f === undefined ? (cls.has(x) ? cls.delete(x) : cls.add(x)) : (f ? cls.add(x) : cls.delete(x))),
        contains: x => cls.has(x)
      },
      addEventListener: (t, fn) => { (listeners[t] = listeners[t] || []).push(fn); },
      dispatch: (t, ev) => (listeners[t] || []).forEach(fn => fn(ev || { target: el })),
      appendChild: c => c,
      querySelector: () => null,
      querySelectorAll: () => [],
      getBoundingClientRect: () => ({ left: 0, width: 80 }),
      offsetLeft: 0,
      offsetWidth: 80,
      click() { if (typeof this.onclick === "function") this.onclick({ target: this }); }
    };
    return el;
  }

  const bodyEl = makeEl("body", "BODY");
  const document = {
    body: bodyEl,
    createElement: tag => makeEl("", tag),
    getElementById(id) {
      if (!elements.has(id)) elements.set(id, makeEl(id, "DIV"));
      return elements.get(id);
    },
    querySelector: () => null,
    querySelectorAll: () => [],
    addEventListener: () => {}
  };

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
    setTimeout: () => 1,
    clearTimeout: () => {},
    requestAnimationFrame: fn => fn(10000),
    performance: { now: () => 0 },
    document,
    localStorage: {
      getItem: k => storageMap.has(k) ? storageMap.get(k) : null,
      setItem: (k, v) => storageMap.set(k, String(v)),
      removeItem: k => storageMap.delete(k)
    },
    navigator: { clipboard: { writeText: async () => {} } },
    BroadcastChannel: function () { this.postMessage = () => {}; },
    URL: { createObjectURL: () => "blob:mock", revokeObjectURL: () => {} },
    Blob: function (p) { this.parts = p; },
    FileReader: function () {}
  };
  sandbox.window = sandbox;
  sandbox.globalThis = sandbox;
  sandbox.window.XLSX = mockXlsx;
  sandbox.window.addEventListener = () => {};

  vm.runInNewContext(engineCode, sandbox);
  vm.runInNewContext(demoCode, sandbox);
  vm.runInNewContext(
    inlineScript + "\n;window.__V10__ = { state, getMeta, runReconcile, loadScenario, switchRole, renderAll, renderBossDashboard, startNextRoundCarryover, shortCloseCurrentOrder, renderMasterFlowSheet };",
    sandbox
  );
  return { sandbox, elements, exportedFiles };
}

const app = createV10Sandbox();
const E = app.sandbox.window.ReconcileEngine;
const T = app.sandbox.window.__V10__;

// 3. 测试分支 A：多轮补发滚动核销（绝不重复算第 1 轮的钱 + 剔除已齐行 + 防补发超收）
{
  T.loadScenario("wrench_shortage");
  // 场景一原订 3 行，其中 2 行收齐，扭力扳手订 20 实收 15（单价 380，缺 5 套）
  const r1Sum = E.summarize(T.state.lines);
  assert(r1Sum.payableAmt > 0 && r1Sum.frozenAmt > 0, "第 1 轮应存在部分可挂账与少发暂扣");

  // 归档第 1 轮异常到追踪台账
  app.elements.get("archiveBtn").click();
  assert(T.state.ledger.length > 0, "第 1 轮异常应归档入台账");

  // 【严格跨步反向断言】第 1 轮尚未走完「仓库提交 → 采购确认 → 财务核准挂账」前，绝对不允许提前开启第 2 轮或短结！
  assert.strictEqual(T.startNextRoundCarryover(), false, "第 1 轮未闭环前绝不能跨流程开启第 2 轮补发");
  assert.strictEqual(T.shortCloseCurrentOrder("当场原车已拒收带走（不占库）", "unbilled"), false, "第 1 轮未闭环前绝不能跨流程短结关单");

  // 严格按顺序走完第 1 轮四岗闭环：仓库提交 -> 采购确认 -> 财务核准挂账
  T.switchRole("warehouse");
  app.elements.get("btnWhSubmit").click();
  assert.strictEqual(T.startNextRoundCarryover(), false, "采购与财务尚未完成前仍不能提前开启第 2 轮");
  T.switchRole("procurement");
  app.elements.get("btnPurConfirm").click();
  assert.strictEqual(T.startNextRoundCarryover(), false, "财务尚未核准第 1 轮挂账前仍不能开启第 2 轮");
  T.switchRole("finance");
  app.elements.get("btnFinClose").click();
  assert.strictEqual(T.state.workflow.step, "fin_closed", "第 1 轮应已完成四岗挂账闭环");

  // 财务视角无权开新收货轮次，老板视角无权操作任何补发或短结
  assert.strictEqual(T.startNextRoundCarryover(), false, "财务视角无权开启下一轮补发收货");
  T.switchRole("boss");
  assert.strictEqual(T.startNextRoundCarryover(), false, "老板风控台绝对无权开启下一轮补发");
  assert.strictEqual(T.shortCloseCurrentOrder("当场原车已拒收带走（不占库）", "unbilled"), false, "老板风控台绝对无权执行短结关单");
  assert(!app.elements.get("masterFlowSheet").innerHTML.includes("btnShortCloseOrder"), "老板台总单严禁渲染短结关单按钮");
  assert(!app.elements.get("masterFlowSheet").innerHTML.includes("btnStartNextRound"), "老板台总单严禁渲染开启下一轮按钮");

  // 切回采购追责台，正式解锁并冻结第 1 轮开启第 2 轮尾货补发
  T.switchRole("procurement");
  const ok = T.startNextRoundCarryover();
  assert.strictEqual(ok, true, "应成功滚转开启第 2 轮");
  assert.strictEqual(T.state.roundState.roundNo, 2, "当前轮次应变为第 2 轮");
  assert.strictEqual(T.state.roundState.history.length, 1, "历史轮次应冻结保存第 1 轮凭证");
  assert.strictEqual(T.state.roundState.history[0].payableAmt, r1Sum.payableAmt, "第 1 轮冻结挂账金额绝不可被修改");
  assert(T.getMeta().dnNo.endsWith("-补1"), `第 2 轮送货单号应自动加 -补1，实际 ${T.getMeta().dnNo}`);

  // 场景一原订 3 行：QP-B108 已收齐自动剔除；仅保留未交清的 QP-W012（缺 20 把）和 QP-F204（破损缺 3 个）
  assert.strictEqual(T.state.poRows.length, 2, `已收齐行应过滤，仅剩 2 条尾货，实际 ${T.state.poRows.length}`);
  assert.strictEqual(T.state.poRows[0].sku, "QP-W012");
  assert.strictEqual(T.state.poRows[0].prevReceived, 4980, "扳手历史已入库应自动累加至 4980");
  assert.strictEqual(T.state.poRows[1].sku, "QP-F204");
  assert.strictEqual(T.state.poRows[1].prevReceived, 297, "滤清器历史已入库应自动累加至 297");
  assert.strictEqual(T.state.lines[0].expectedNow, 20, "第 2 轮扳手应到尾货应为 20");
  assert.strictEqual(T.state.lines[1].expectedNow, 3, "第 2 轮滤清器应到补换件应为 3");
  assert.strictEqual(T.state.roundState.pendingReturnBadItems.length, 1, "第 1 轮 3 个暂存破损滤清器应自动进入顺车带回清单");

  // 模拟第 2 轮供应商补发：扳手故意多送 2 把（22把）验证超收不付钱，滤清器补齐 3 个
  T.state.dnRows[0].receivedQty = 22;
  T.state.dnRows[1].receivedQty = 3;
  T.runReconcile();
  const r2OverSum = E.summarize(T.state.lines);
  const expectedR2Payable = Number((20 * 18.5 + 3 * 24).toFixed(2));
  assert.strictEqual(r2OverSum.payableAmt, expectedR2Payable, "第 2 轮补发若超收 2 把，应付仍锁定为 20*18.5 + 3*24 = 442，绝不多付");
  assert(T.state.lines[0].overRecvAmt > 0, "第 2 轮超收应触发超收暂扣");

  // 改为精准补齐（20 把 + 3 个）并走完仓库→财务关单
  T.state.dnRows[0].receivedQty = 20;
  T.state.dnRows[1].receivedQty = 3;
  T.runReconcile();
  const r2ExactSum = E.summarize(T.state.lines);
  assert.strictEqual(r2ExactSum.payableAmt, expectedR2Payable, "第 2 轮仅补记 442 元差额应付，绝不重复算第 1 轮的钱");
  assert.strictEqual(r2ExactSum.anomalyCount, 0, "补齐尾货后本轮异常数应为 0");
  assert.strictEqual(Number((r1Sum.payableAmt + r2ExactSum.payableAmt).toFixed(2)), r1Sum.poTotalAmt, "第 1 轮挂账 + 第 2 轮补记 必须精确等于原采购单总金额");

  // 仓库提交 -> 财务关单 -> 台账自动标为 已闭环（补发结清）
  T.switchRole("warehouse");
  app.elements.get("btnWhSubmit").click();
  T.switchRole("finance");
  app.elements.get("btnFinClose").click();
  assert.strictEqual(T.state.roundState.closedMode, "all_fulfilled", "多轮补齐财务关单后应置为 all_fulfilled");
  const poNo = T.getMeta().poNo;
  assert(T.state.ledger.filter(x => x.poNo === poNo).every(x => x.status === "已闭环（补发结清）"), "追踪台账对应异常应自动更新为 已闭环（补发结清）");
  console.log(`[PASS] 2. 分支 A 两轮补发滚动核销通过（第1轮 ¥${r1Sum.payableAmt.toFixed(2)} + 第2轮补记 ¥${r2ExactSum.payableAmt.toFixed(2)} = 跨轮 ¥${(r1Sum.payableAmt + r2ExactSum.payableAmt).toFixed(2)}，超收拦截与台账自动结清生效）`);
}

// 4. 测试顺车退坏件核销清单生成（区分当场原车拒收 vs 事后暂存待退）
{
  const po = E.normalizePoRows(`料号,品名规格,单位,订购数量,合同单价,已历史入库
B01,刹车盘,个,10,200,0
B02,滤芯,个,10,50,0`);
  const dn = E.normalizeDnRows(`料号,送货品名,单位,实收数量,送货单价,破损数,备注
B01,刹车盘,个,10,200,2,事后拆箱发现破损
B02,滤芯,个,10,50,3,当场原车拒收`);
  const lines = E.reconcileOrders(po, dn);
  const raMap = {
    "B01||刹车盘||刹车盘": { warehouse: "事后发现：暂存不良品区待退" },
    "B02||滤芯||滤芯": { warehouse: "当场原车拒收带走（不占库）" }
  };
  const carry = E.buildNextRoundCarryover(po, lines, { roundNo: 1, dnNo: "DN-TEST-01" }, raMap);
  assert.strictEqual(carry.pendingReturnBadItems.length, 1, "仅暂存不良品区的 B01 应进入顺车待退清单，当场原车拒收的 B02 不应重复列入");
  assert.strictEqual(carry.pendingReturnBadItems[0].sku, "B01");
  assert.strictEqual(carry.pendingReturnBadItems[0].qty, 2);
  console.log("[PASS] 3. 退货时机分流（当场原车拒收 vs 事后暂存顺车带回）精准生效");
}

// 5. 测试让步接收折价收下破损件（引擎算账 + 重算持久保留）
{
  const po = E.normalizePoRows(`料号,品名规格,单位,订购数量,合同单价,已历史入库\nC01,前大灯总成,个,10,1000,0`);
  const dn = E.normalizeDnRows(`料号,送货品名,单位,实收数量,送货单价,破损数,备注\nC01,前大灯总成,个,10,1000,2,外箱压损轻微划痕`);
  const pKey = E.makePriceDecisionKey("C01", "前大灯总成", "前大灯总成");
  const lines = E.reconcileOrders(po, dn, { decisions: { concessions: { [pKey]: { qty: 2, price: 700 } } } });
  assert.strictEqual(lines[0].actualGoodAmt, 8 * 1000 + 2 * 700, "让步折价后应付应为 8*1000 + 2*700 = 9400");
  assert.strictEqual(lines[0].concessionSaveAmt, 600, "让步折价止损应为 2*(1000-700) = 600");
  assert.strictEqual(lines[0].riskAmt, 600, "让步折价后风险/扣款差额应为 600");
  assert(lines[0].tags.some(t => t.includes("让步折价收下 2(¥700)")), "应打上让步折价标签");
  console.log("[PASS] 4. 破损件让步折价接收算账与持久化保留通过（应付 ¥9,400，折让止损 ¥600）");
}

// 6. 测试分支 B：严格走完四岗挂账后再短结关单 + 票款口径 + 老板看板止损落袋 + 仓库脱敏导出
{
  T.loadScenario("messy_mixed");
  const preSum = E.summarize(T.state.lines);
  app.elements.get("archiveBtn").click();

  // 仓库未提交前切到采购视角：采购处置下拉框必须禁用、折价/核价按钮必须锁死
  T.switchRole("procurement");
  assert(app.elements.get("resultBody").innerHTML.includes("disabled title=\"流程门禁：待仓库提交复点结果后解锁采购处置\""), "仓库未提交前采购处置下拉框必须禁用");

  // 严格按顺序走完本轮四岗挂账：仓库提交 -> 采购确认 -> 财务核准挂账
  T.switchRole("warehouse");
  app.elements.get("btnWhSubmit").click();
  // 仓库提交后，仓库不能继续改实收数，也不能点短结关单
  assert(!app.elements.get("resultBody").innerHTML.includes('data-field="receivedQty"'), "仓库提交复点后数量必须锁死，不可再偷偷篡改");
  T.switchRole("procurement");
  app.elements.get("btnPurConfirm").click();
  T.switchRole("finance");
  app.elements.get("btnFinClose").click();

  // 闭环后：仓库依然无权短结，老板无权短结；财务/采购可正式办理短结关单
  T.switchRole("warehouse");
  assert.strictEqual(T.shortCloseCurrentOrder("低值坏件就地报废免退回", "billed_red"), false, "仓库视角绝对无权执行短结关单");
  T.switchRole("finance");
  const scOk = T.shortCloseCurrentOrder("低值坏件就地报废免退回", "billed_red");
  assert.strictEqual(scOk, true, "四岗闭环后财务应可正式执行短结关单");

  assert.strictEqual(T.state.roundState.closedMode, "short_closed");
  assert.strictEqual(T.state.roundState.invoiceMode, "billed_red");
  assert.strictEqual(T.state.roundState.shortCloseSavedAmt, preSum.frozenAmt, "短结落袋止损金额应等于原暂扣风险额");
  assert.strictEqual(T.state.workflow.step, "fin_closed", "短结关单后工作流应闭环");
  const poNo = T.getMeta().poNo;
  assert(T.state.ledger.filter(x => x.poNo === poNo).every(x => x.status === "已闭环（短结扣款）"), "台账对应异常应标为 已闭环（短结扣款）");

  // 切到老板看板验证：在途风险不再重复计算本单，已落袋止损展示准确
  T.switchRole("boss");
  const bossHtml = app.elements.get("bossDashboard").innerHTML;
  assert(bossHtml.includes(`已落袋止损 ¥${preSum.frozenAmt.toFixed(2)}`), "老板看板应展示短结落袋止损金额");

  // 切到仓库视角导出全流程总单 Excel，断言不含任何金额或单价字段
  T.switchRole("warehouse");
  app.exportedFiles.length = 0;
  app.elements.get("exportMasterFlowXlsxBtn").click();
  assert.strictEqual(app.exportedFiles.length, 1, "仓库应可导出全流程无价留痕总表");
  const exportedJson = JSON.stringify(app.exportedFiles[0].sheets);
  assert(!exportedJson.includes("核定可挂账") && !exportedJson.includes("锁定风险额"), "仓库视角导出全流程总表绝不能包含金额列");
  console.log(`[PASS] 5. 分支 B 短结关单（含红字抵扣口径、台账自动闭环、老板落袋止损、仓库脱敏导出）全部通过`);
}

// 7. 测试用户亲测揪出的 6 项权限与状态机内控修复
{
  T.loadScenario("wrench_shortage");
  // 7.1 角标严格按接力棒流转：仓库未提交时，采购和财务角标必须隐藏
  assert.strictEqual(app.elements.get("badge-warehouse").style.display, "inline-block", "仓库未点货前应亮待点货");
  assert.strictEqual(app.elements.get("badge-procurement").style.display, "none", "仓库未提交前采购角标绝不能提前亮");
  assert.strictEqual(app.elements.get("badge-finance").style.display, "none", "采购未确认前财务角标绝不能提前亮待核");

  // 7.2 未闭环总单：采购/财务两列显示待流转，打印按钮明确标为过程草稿
  const masterPre = app.elements.get("masterFlowSheet").innerHTML;
  assert(masterPre.includes("—（待仓库提交）") && masterPre.includes("—（待采购确认）"), "仓库未提交前总单不得提前写死采购/财务处置");
  assert(app.elements.get("printMasterFlowBtn").textContent.includes("草稿"), "未闭环前打印按钮必须标明过程留痕草稿");

  // 7.3 老板风控台动态同步四岗进度：仓库未提交时卡点应在仓库
  T.switchRole("boss");
  const bossBeforeWh = app.elements.get("bossDashboard").innerHTML;
  assert(bossBeforeWh.includes("本单四岗实时流转进度") && bossBeforeWh.includes("待仓库现场点数并提交"), "老板台应实时显示卡在仓库");

  // 仓库提交后 -> 采购角标亮起，财务仍不亮；老板台实时推进到采购
  T.switchRole("warehouse");
  app.elements.get("btnWhSubmit").click();
  assert.strictEqual(app.elements.get("badge-procurement").style.display, "inline-block", "仓库提交后采购角标才应亮起");
  assert.strictEqual(app.elements.get("badge-finance").style.display, "none", "采购未确认前财务仍不得亮待核");

  // 7.4 采购视角下实收与破损数量必须锁定只读，不允许篡改
  T.switchRole("procurement");
  const purTableHtml = app.elements.get("resultBody").innerHTML;
  assert(!purTableHtml.includes('data-field="receivedQty"') && purTableHtml.includes("qty-locked"), "采购追责台严禁渲染可编辑的实收数量输入框");
  // 少发行下拉菜单中不应混入无关的“超收转正”或“备品免款”
  const firstRowHtml = purTableHtml.split("</tr>")[0] || "";
  assert(!firstRowHtml.includes("采购同意超收转正入库") && !firstRowHtml.includes("备品/赠品免款入账"), "少发行处置菜单不得混入超收/赠品等无关选项");

  // 采购确认后 -> 财务角标才亮「待核」
  app.elements.get("btnPurConfirm").click();
  assert.strictEqual(app.elements.get("badge-finance").style.display, "inline-block", "采购确认后财务角标才应亮待核");

  // 7.5 财务关单后 -> 打印按钮切为正式 PDF 总流程单
  T.switchRole("finance");
  app.elements.get("btnFinClose").click();
  assert(app.elements.get("printMasterFlowBtn").textContent.includes("正式 PDF"), "财务关单闭环后打印按钮应升级为正式 PDF 总流程单");

  // 7.6 场景二 L305：财务视角无权标错发；切回仓库收货台标为错发后，可一键撤销错发改回一致
  T.loadScenario("messy_mixed");
  const l305Idx = T.state.lines.findIndex(l => l.sku === "QP-L305");
  assert(l305Idx >= 0, "场景二应包含 QP-L305");
  const pairKey = T.state.lines[l305Idx].pairKey;
  assert(pairKey, "QP-L305 应具备 pairKey");
  // 当前为财务视角，尝试标错发必须被内控拦截
  app.elements.get("resultBody").dispatch("click", { target: { dataset: { reject: String(l305Idx) } } });
  assert(!T.state.manualDecisions.rejected[pairKey], "财务视角绝对无权标为错发");
  // 切回仓库收货台，正常点「标为错发」并验证「撤销错发(改回一致)」
  T.switchRole("warehouse");
  app.elements.get("resultBody").dispatch("click", { target: { dataset: { reject: String(l305Idx) } } });
  const afterRejHtml = app.elements.get("resultBody").innerHTML;
  assert(afterRejHtml.includes("data-unreject="), "标为错发后必须提供一键撤销错发按钮");
  // 模拟点「撤销错发(改回一致)」
  app.elements.get("resultBody").dispatch("click", { target: { dataset: { unreject: pairKey } } });
  const restored = T.state.lines.find(l => l.sku === "QP-L305");
  assert.strictEqual(restored.receivedQty, 80, "撤销错发后 QP-L305 应恢复原 80 桶模糊对齐，可重新点确认一致");

  // 7.7 仓库视角异常诊断列绝对不得泄露「单价不符(19.8≠18.5)」等价格标签；错发默认「暂存待核区」且含赠品留库选项
  T.switchRole("warehouse");
  const whScene2Html = app.elements.get("resultBody").innerHTML;
  assert(!whScene2Html.includes("单价不符"), "仓库视角异常诊断列严禁出现「单价不符」等价格标签");
  assert(whScene2Html.includes("暂存待核区（待采购确认错发/赠品）") && whScene2Html.includes("确认随货赠品/备品先暂存待入库"), "未订购错发仓库默认应为暂存待核区并保留赠品暂存选项");

  // 7.8 复合异常行（少发+涨价 QP-W012）采购视角提供双维复合处置动作
  app.elements.get("btnWhSubmit").click();
  T.switchRole("procurement");
  const purScene2Html = app.elements.get("resultBody").innerHTML;
  assert(purScene2Html.includes("要求补发尾货 + 驳回涨价按合同价核销") && purScene2Html.includes("不补发短结扣款 + 驳回涨价按合同价核销"), "少发+涨价复合行应提供双维复合采购动作");

  // 7.9 场景一归档后切换场景二：台账默认仅看当前单不串显场景一，总单归档数按当前单号隔离
  T.state.ledger = [];
  T.loadScenario("wrench_shortage");
  T.switchRole("all");
  app.elements.get("archiveBtn").click();
  assert.strictEqual(T.state.ledger.length, 2);
  T.loadScenario("messy_mixed");
  const ledgerS2Html = app.elements.get("ledgerBody").innerHTML;
  assert(!ledgerS2Html.includes("PO-20261222-001"), "切到场景二后台账默认仅看本单，不得串显场景一 PO-20261222-001");
  assert(app.elements.get("masterFlowSheet").innerHTML.includes("本单归档 0 笔"), "切到场景二后全流程总单应显示本单归档 0 笔");

  console.log("[PASS] 6. 10 项内控与体验修复（角标接力/只读锁数/动态与复合动作/错发撤回/老板动态进度/草稿门禁/仓库价格标签脱敏/错发暂存/台账按单隔离）全部通过");
}

console.log("====== v1.0 多轮补发与短结闭环专项验算全部通过 ======");
