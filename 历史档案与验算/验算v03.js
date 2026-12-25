const fs = require("fs");
const vm = require("vm");
const assert = require("assert");
const path = require("path");

const dir = "C:\\Users\\123\\.gemini\\antigravity\\scratch\\赛道八_汽配到货对账台";
const XLSX = require(path.join(dir, "库", "xlsx.full.min.js"));
const engineCode = fs.readFileSync(path.join(dir, "核心对账引擎.js"), "utf8");
const demoCode = fs.readFileSync(path.join(dir, "测试样本数据.js"), "utf8");
const htmlCode = fs.readFileSync(path.join(dir, "index.html"), "utf8");

// 4. 语法检查
new vm.Script(engineCode, { filename: "核心对账引擎.js" });
new vm.Script(demoCode, { filename: "测试样本数据.js" });
const inlineMatches = [...htmlCode.matchAll(/<script>([\s\S]*?)<\/script>/g)];
assert(inlineMatches.length > 0, "未找到 index.html 内联脚本");
inlineMatches.forEach((m, i) => {
  new vm.Script(m[1], { filename: `index.html#inline_${i}` });
});
console.log("[PASS] 4. 语法检查通过：核心对账引擎.js、测试样本数据.js、index.html 内联脚本零语法错误");

const sandbox = { window: {}, console, Date, Math, Set, Map, Array, Object, Number, String, Boolean, RegExp, TextDecoder, parseFloat, isFinite };
sandbox.globalThis = sandbox;
vm.runInNewContext(engineCode, sandbox);
vm.runInNewContext(demoCode, sandbox);

const E = sandbox.window.ReconcileEngine;
const D = sandbox.window.DEMO_SCENARIOS;

// 1. 内存构造真实杂乱 .xlsx 文件并喂给 parseMessyMatrix
{
  const messyPo2D = [
    ["广州顺通汽配供应链有限公司 采购订单"],
    ["供应商：东莞宏发精密五金厂", "采购单号：PO-20261222-907", "收货商：广州顺通华南总仓"],
    [""],
    ["序号", "原厂件号", "物料名称及规格", "计量单位", "本次订购", "含税单价", "已到货"],
    [1, "HF-301", "高压共轨喷油嘴密封圈", "套", 200, 45.0, 0],
    [2, "HF-308", "不锈钢排气管卡箍 63mm", "个", 400, 31.5, 0],
    ["合计", "", "", "", 600, "", 21600],
    ["制单人：陈会计", "", "审核：王主管", "", "", "", ""]
  ];
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(messyPo2D), "采购单");
  const buf = XLSX.write(wb, { type: "buffer", bookType: "xlsx" });
  const wb2 = XLSX.read(buf, { type: "buffer" });
  const read2D = XLSX.utils.sheet_to_json(wb2.Sheets[wb2.SheetNames[0]], { header: 1, defval: "" });

  const poRes = E.parseMessyMatrix(read2D, "po");
  assert.strictEqual(poRes.headerRowIndex, 3, `表头行索引应为 3，实际为 ${poRes.headerRowIndex}`);
  assert.strictEqual(poRes.meta.supplier, "东莞宏发精密五金厂", `供应商提取错误：${poRes.meta.supplier}`);
  assert.strictEqual(poRes.meta.poNo, "PO-20261222-907", `单号提取错误：${poRes.meta.poNo}`);
  assert.strictEqual(poRes.rows.length, 2, "必须剔除合计与签字行，仅保留 2 条有效商品");
  assert(poRes.skippedFooterRows >= 2, `至少应过滤 2 行底部噪音，实际为 ${poRes.skippedFooterRows}`);
  assert.strictEqual(poRes.rows[0].sku, "HF-301");
  assert.strictEqual(poRes.rows[0].orderQty, 200);
  assert.strictEqual(poRes.rows[0].unitPrice, 45);
  console.log("[PASS] 1. 内存 .xlsx 杂乱单据透视通过：headerRow=4, meta=", JSON.stringify(poRes.meta), ", skipped=", poRes.skippedFooterRows);
}

// 2. 场景四（真单据透视）全量对账
{
  const poRes = E.parseMessyText(D.erp_messy_header.poCsv, "po");
  const dnRes = E.parseMessyText(D.erp_messy_header.dnCsv, "dn");
  assert.strictEqual(poRes.rows.length, 2);
  assert.strictEqual(dnRes.rows.length, 2);
  assert.strictEqual(dnRes.meta.dnNo, "DN-HF-20261222-18");
  const lines = E.reconcileOrders(poRes.rows, dnRes.rows);
  const sum = E.summarize(lines);
  // 应到: 200*45 + 400*31.5 = 9000 + 12600 = 21600
  // HF-301 实收 195 破损 2 -> 良品 193 (短缺 7 * 45 = 315)
  // HF-308 400 完好 -> 12600
  assert.strictEqual(sum.poTotalAmt, 21600);
  assert.strictEqual(sum.payableAmt, 21285);
  assert.strictEqual(sum.frozenAmt, 315);
  assert.strictEqual(sum.diffAbs, 7);
  console.log("[PASS] 2. 场景四（真单据透视）验算：", JSON.stringify({ poTotalAmt: sum.poTotalAmt, payableAmt: sum.payableAmt, frozenAmt: sum.frozenAmt, diffAbs: sum.diffAbs }));
}

// 3. 全部历史回归（自然中文单位语序 + 场景一/二/三 + 缺价/0元/单位不符 + 乱序表头 + 同料号合并 + 0元赠品 + 破损截断）
{
  const s1 = E.summarize(E.reconcileOrders(E.normalizePoRows(D.wrench_shortage.poCsv), E.normalizeDnRows(D.wrench_shortage.dnCsv)));
  assert.strictEqual(s1.expectedUnitText, "5000 把、300 个、120 套");
  assert.strictEqual(s1.goodUnitText, "4980 把、297 个、120 套");
  assert.strictEqual(s1.frozenAmt, 442);

  const l2 = E.reconcileOrders(E.normalizePoRows(D.messy_mixed.poCsv), E.normalizeDnRows(D.messy_mixed.dnCsv));
  const s2 = E.summarize(l2);
  assert.strictEqual(s2.diffAbs, 75);
  assert.strictEqual(s2.payableAmt, 28007.5);
  assert.strictEqual(s2.frozenAmt, 1643.5);

  const s3 = E.summarize(E.reconcileOrders(E.normalizePoRows(D.partial_batch.poCsv), E.normalizeDnRows(D.partial_batch.dnCsv)));
  assert.strictEqual(s3.poTotalAmt, 25800);
  assert.strictEqual(s3.payableAmt, 24540);
  assert.strictEqual(s3.frozenAmt, 1540);

  const dnMessy = E.normalizeDnRows(`料号,送货品名,单位,破损数量,实收数量,送货单价,备注\nQP-H1,滤芯,个,3,100,25,乱序`);
  assert.strictEqual(dnMessy[0].damagedQty, 3);
  assert.strictEqual(dnMessy[0].receivedQty, 100);

  console.log("[PASS] 3. 全部历史回归通过（中文单位语序/场景一二三/乱序表头）");
}

console.log("=== v0.3 全量验收断言通过 ===");
