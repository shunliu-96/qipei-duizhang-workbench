const fs = require("fs");
const vm = require("vm");
const assert = require("assert");
const path = require("path");

const dir = "C:\\Users\\123\\.gemini\\antigravity\\scratch\\赛道八_汽配到货对账台";
const XLSX = require(path.join(dir, "库", "xlsx.full.min.js"));
const engineCode = fs.readFileSync(path.join(dir, "核心对账引擎.js"), "utf8");
const demoCode = fs.readFileSync(path.join(dir, "测试样本数据.js"), "utf8");
const htmlCode = fs.readFileSync(path.join(dir, "index.html"), "utf8");
const cssCode = fs.readFileSync(path.join(dir, "样式.css"), "utf8");

// 1. 语法与纯净静态断言（零拍照识图入口、零 API Key 表单、零外部 fetch 调用）
new vm.Script(engineCode, { filename: "核心对账引擎.js" });
new vm.Script(demoCode, { filename: "测试样本数据.js" });
const inlineMatches = [...htmlCode.matchAll(/<script>([\s\S]*?)<\/script>/g)];
assert(inlineMatches.length > 0, "未找到 index.html 内联脚本");
new vm.Script(inlineMatches[0][1], { filename: "index.html#inline_0" });

assert(!htmlCode.includes('id="ocrBtn"'), "仍残留 ocrBtn 按钮");
assert(!htmlCode.includes('id="ocrModal"'), "仍残留 ocrModal 模态框");
assert(!htmlCode.includes('id="ocrApiKey"'), "仍残留 ocrApiKey 输入框");
assert(!htmlCode.includes("fetch("), "index.html 仍存在外部 fetch 调用");
assert(!cssCode.includes(".ocr-tabs"), "样式.css 仍残留 .ocr-tabs");
assert(/业务版 v(0\.(7|8|9)|1\.0)/.test(htmlCode), "顶部版本徽章未升级至 v0.7~v1.0");
assert(htmlCode.includes('id="dlMessyPoBtn"') && htmlCode.includes('id="dlMessyDnBtn"'), "缺少杂乱测试表下载按钮");
console.log("[PASS] 1. v0.7 零外连纯净静态界面断言通过");

// 2. 加载引擎与评委亲测杂乱 Excel 样表，真实走一遍 .xlsx 写→读→透视→核对全链路
const ctx = { window: {} };
vm.runInNewContext(engineCode, ctx);
vm.runInNewContext(demoCode, ctx);
const E = ctx.window.ReconcileEngine;
const pack = ctx.window.JUDGE_SAMPLE_EXCEL;
assert(pack && Array.isArray(pack.poRows2D) && Array.isArray(pack.dnRows2D), "缺少 window.JUDGE_SAMPLE_EXCEL");

function roundTripXlsx(rows2D, sheetName) {
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(rows2D), sheetName);
  const buf = XLSX.write(wb, { type: "buffer", bookType: "xlsx" });
  const wb2 = XLSX.read(buf, { type: "buffer" });
  return XLSX.utils.sheet_to_json(wb2.Sheets[wb2.SheetNames[0]], { header: 1, defval: "" });
}

const poReadBack = roundTripXlsx(pack.poRows2D, pack.poSheetName);
const dnReadBack = roundTripXlsx(pack.dnRows2D, pack.dnSheetName);

const poParsed = E.parseMessyMatrix(poReadBack, "po");
const dnParsed = E.parseMessyMatrix(dnReadBack, "dn");

assert.strictEqual(poParsed.headerRowIndex, 3, "杂乱采购单表头定位应为第 4 行");
assert.strictEqual(dnParsed.headerRowIndex, 3, "杂乱送货单表头定位应为第 4 行");
assert.strictEqual(poParsed.meta.supplier, "东莞宏发精密五金厂", "采购单供应商抠取不准");
assert.strictEqual(poParsed.meta.poNo, "PO-20261222-778", "采购单号抠取不准");
assert.strictEqual(dnParsed.meta.dnNo, "DN-HF-20261222-778", "送货单号抠取不准");
assert.strictEqual(poParsed.rows.length, 5, "采购单应透视出 5 条明细行（剔除抬头与合计）");
assert.strictEqual(dnParsed.rows.length, 5, "送货单应透视出 5 条明细行（剔除抬头与合计）");

const lines = E.reconcileOrders(poParsed.rows, dnParsed.rows);
const sum = E.summarize(lines);

// 校验 5 大核心业务拦截点全部命中
const w12Lines = lines.filter(l => l.sku === "HF-W12");
assert.strictEqual(w12Lines.length, 2, "同料号 HF-W12 应保留 2 条采购明细并完成分摊");
const w12Payable = Number((w12Lines[0].actualGoodAmt + w12Lines[1].actualGoodAmt).toFixed(2));
assert.strictEqual(w12Payable, 5272.5, "HF-W12 两行分摊挂账应为 285 × 18.5 = 5272.5");

const f08 = lines.find(l => l.sku === "HF-F08");
assert.strictEqual(f08.goodQty, 296, "HF-F08 良品数应为 296");
assert.strictEqual(f08.actualGoodAmt, 7104, "HF-F08 可挂账应为 7104");
assert.strictEqual(f08.riskAmt, 96, "HF-F08 破损风险应为 96");

const b09 = lines.find(l => l.sku === "HF-B09");
assert(b09.tags.some(t => t.includes("单位不符")), "HF-B09 应触发单位不符强拦截");
assert.strictEqual(b09.actualGoodAmt, 0, "HF-B09 单位不符必须锁账 0");

const m05 = lines.find(l => l.sku === "HF-M05");
assert(m05.tags.some(t => t.includes("缺价待核")), "HF-M05 应触发缺价待核锁账");
assert.strictEqual(m05.actualGoodAmt, 0, "HF-M05 缺价必须锁账 0");

const x99 = lines.find(l => l.sku === "HF-X99");
assert(x99.tags.some(t => t.includes("错发(未订购)")), "HF-X99 应触发错发(未订购)");
assert.strictEqual(x99.actualGoodAmt, 0, "HF-X99 错发必须锁账 0");

assert.strictEqual(sum.payableAmt, 12376.5, "整单核定可挂账应为 5272.5 + 7104 = 12376.5");
console.log(`[PASS] 2. 评委亲测五合一杂乱 Excel 真表写读→透视→核对全链路通过（挂账 ¥${sum.payableAmt.toFixed(2)}，暂扣风险 ¥${sum.frozenAmt.toFixed(2)}）`);
console.log("====== v0.7 专项验算全部通过 ======");
