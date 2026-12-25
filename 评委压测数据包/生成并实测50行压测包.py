# -*- coding: utf-8 -*-
"""
赛道八《汽配到货对账防错工作台》主办方核查专用 · 50 行多料号汽配压测数据包生成与真实引擎验算脚本
说明：
1. 生成真实汽配厂单车 50 行规模采购订单与杂乱送货单（.xlsx），可直接拖入公网工作台实测；
2. 完整包含多行公司抬头、空行、非标准表头、同料号两批合并分摊、少发、破损、超收、涨价、
   缺单价、非赠品 0 元、单位不符（订套送个）、无料号品名缩写、未订购错发、0 元免费赠品及底部合计签字行；
3. 生成后原样读回 .xlsx 二维表，送入本机真实《核心对账引擎.js》（Node.js 无窗执行）跑全量核对，
   输出精确到毫秒的真实耗时与全套财务对账结果并做硬断言验收。
"""

import json
import subprocess
from pathlib import Path

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill

CREATE_NO_WINDOW = getattr(subprocess, "CREATE_NO_WINDOW", 0x08000000)
PKG_DIR = Path(__file__).resolve().parent
ROOT = PKG_DIR.parent

PO_XLSX = PKG_DIR / "压测用_50行汽配采购订单.xlsx"
DN_XLSX = PKG_DIR / "压测用_50行供应商杂乱送货单.xlsx"
REPORT_JSON = PKG_DIR / "50行压测实测数据.json"


def build_datasets():
    # 50 行真实汽配采购订单明细（覆盖制动、滤清、底盘、点火、油液、照明、密封、五金工具八大品类）
    po_items = [
        # (料号, 品名规格, 单位, 订购数量, 合同单价, 已历史入库)
        # 1-2：同料号两批增补（送货单合并为一行，测试同料号顺序分摊 + 少发 20 把）
        ("QP-W012", "12mm棘轮梅花扳手", "把", 200, 18.50, 0),
        ("QP-W012", "12mm棘轮梅花扳手（增补批）", "把", 100, 18.50, 0),
        # 3：破损 6 个
        ("QP-F204", "机油滤清器(大众EA888)", "个", 300, 24.00, 0),
        # 4：单位不符（采购按套，送货误写为个 -> 强锁 ¥0.00）
        ("QP-B108", "前轮陶瓷刹车片(凯美瑞)", "套", 120, 86.00, 0),
        # 5：供应商漏填单价 -> 缺价强锁 ¥0.00
        ("QP-L305", "全合成机油 5W-30 4L", "桶", 80, 145.00, 0),
        # 6：非赠品 0 元异常报价 -> 强锁 ¥0.00
        ("QP-S019", "博世双铱金火花塞 FR7NI33", "支", 400, 32.00, 0),
        # 7：单价偷涨（合同 165 -> 送货 178）
        ("QP-D401", "前减震器总成(思域十代)", "支", 60, 165.00, 0),
        # 8：多发超收 25 个（默认超收不付钱）
        ("QP-D409", "下摆臂球头(雅阁十代)", "个", 150, 42.00, 0),
        # 9：无料号品名缩写模糊对齐
        ("QP-E502", "冷媒压缩机电磁离合器总成", "套", 40, 210.00, 0),
        # 10：分批历史已入库 + 本批仍少发 15 根
        ("QP-D415", "前平衡杆球头连杆", "根", 200, 28.00, 80),
        # 11：破损 3 支
        ("QP-I601", "独立点火线圈(卡罗拉1.2T)", "支", 120, 95.00, 0),
        # 12：多发超收 10 个
        ("QP-F210", "空气滤清器(轩逸14代)", "个", 260, 19.50, 0),
        # 13：少发 10 桶
        ("QP-L312", "防冻冷却液 -35℃ 4kg", "桶", 180, 38.00, 0),
        # 14–50：37 行常规账实一致汽配明细（含多单位：个/套/支/根/桶/瓶/片/米）
        ("QP-F211", "空调活性炭滤芯(迈腾B8)", "个", 220, 22.00, 0),
        ("QP-F212", "燃油滤清器总成(朗逸)", "个", 140, 34.00, 0),
        ("QP-B112", "后轮低金属刹车片(雅阁)", "套", 90, 74.00, 0),
        ("QP-B115", "前打孔通风刹车盘(奥迪A4L)", "片", 80, 158.00, 0),
        ("QP-B118", "刹车油 DOT4 1L装", "瓶", 240, 26.50, 0),
        ("QP-B121", "电子手刹后分泵电机", "个", 45, 132.00, 0),
        ("QP-D420", "后减震器顶胶缓冲块", "套", 110, 46.00, 0),
        ("QP-D425", "前轮轴承单元总成(带ABS)", "个", 70, 118.00, 0),
        ("QP-D428", "转向拉杆外球头(朗逸)", "个", 160, 31.00, 0),
        ("QP-D431", "半轴外球笼防尘套修理包", "套", 130, 27.00, 0),
        ("QP-D435", "发动机右侧液压机脚胶", "个", 55, 126.00, 0),
        ("QP-S022", "NGK激光铱金火花塞 ILZKR7B", "支", 320, 44.00, 0),
        ("QP-I605", "曲轴位置传感器(大众通用)", "个", 95, 58.00, 0),
        ("QP-I608", "前氧传感器四线(丰田)", "支", 60, 142.00, 0),
        ("QP-I612", "空气流量计传感器(本田)", "个", 50, 168.00, 0),
        ("QP-I615", "ABS轮速传感器(前左)", "根", 110, 49.00, 0),
        ("QP-E508", "发动机电子节温器总成", "个", 65, 112.00, 0),
        ("QP-E511", "正时皮带惰轮张紧器套装", "套", 48, 235.00, 0),
        ("QP-E515", "发电机多楔皮带 6PK1880", "根", 150, 36.00, 0),
        ("QP-E518", "冷却水泵总成(带密封垫)", "个", 52, 148.00, 0),
        ("QP-E522", "高压共轨喷油嘴氟胶密封圈", "套", 200, 45.00, 0),
        ("QP-E526", "不锈钢排气管卡箍 63mm", "个", 360, 16.00, 0),
        ("QP-E530", "气门室盖垫密封条(EA211)", "条", 140, 39.00, 0),
        ("QP-L318", "自动变速箱油 ATF-6HP 1L", "瓶", 200, 62.00, 0),
        ("QP-L322", "节气门积碳清洗剂 450ml", "瓶", 300, 11.50, 0),
        ("QP-L325", "全合成机油 0W-20 SP级 4L", "桶", 90, 156.00, 0),
        ("QP-G701", "H7 LED近光大灯灯泡(一对)", "套", 100, 68.00, 0),
        ("QP-G705", "倒车雷达探头(黑色原厂口)", "个", 120, 35.00, 0),
        ("QP-G709", "无骨静音雨刮器 24+16寸", "套", 180, 29.00, 0),
        ("QP-G712", "蜗牛双音防水汽车喇叭", "套", 85, 48.00, 0),
        ("QP-G716", "汽车门板内饰卡扣混合盒", "盒", 160, 14.00, 0),
        ("QP-G720", "后备箱液压支撑杆(一对)", "套", 75, 54.00, 0),
        ("QP-W018", "14mm套筒火花塞专用扳手", "把", 120, 21.00, 0),
        ("QP-W022", "机油格三爪拆卸扳手", "把", 90, 25.00, 0),
        ("QP-W026", "耐油丁腈修车防护手套", "盒", 140, 32.00, 0),
        ("QP-W030", "轮胎胎压数字测压充气枪", "把", 65, 52.00, 0),
        ("QP-W034", "耐高温硅胶真空软管 4mm", "米", 250, 8.50, 0),
    ]
    assert len(po_items) == 50, f"应为 50 行采购订单，实际 {len(po_items)}"

    # 构建带杂乱抬头与底部合计签字的采购订单二维表
    po_rows_2d = [
        ["广州顺通汽配供应链有限公司 · ERP 导出采购订单（50行规模化压测单）", "", "", "", "", "", ""],
        ["供应商：华南精工汽配总厂", "采购单号：PO-20261224-050", "收货仓库：花都一号主仓", "结算：月结30天", "", "", ""],
        ["", "", "", "", "", "", ""],
        ["序号", "原厂件号", "物料名称及规格", "计量单位", "本次订购", "含税单价", "已到货"],
    ]
    total_po_qty = 0
    total_po_amt = 0.0
    for idx, (sku, name, unit, qty, price, prev) in enumerate(po_items, start=1):
        po_rows_2d.append([idx, sku, name, unit, qty, price, prev])
        total_po_qty += qty
        total_po_amt += (qty - prev) * price
    po_rows_2d.append(["合计", "", "", "", total_po_qty, "", round(total_po_amt, 2)])
    po_rows_2d.append(["制单人：陈会计", "", "审核：王主管", "", "打印日期：2026-12-24", "", ""])

    # 构建配套供应商杂乱送货单（49 行对应 + 1 行未订购错发 + 1 行免费备品 = 51 条业务明细）
    dn_rows_2d = [
        ["华南精工汽配总厂 · 随车送货清单（未做任何手工删改）", "", "", "", "", "", "", ""],
        ["发货单位：华南精工汽配总厂", "送货单号：DN-HN-20261224-050", "客户名称：广州顺通花都一号仓", "", "", "", "", ""],
        ["", "", "", "", "", "", "", ""],
        ["序号", "配件编码", "货物名称", "单位", "交货数", "坏货数", "送货单价", "现场备注"],
    ]

    dn_entries = [
        # 1：两批 QP-W012 合并装车，应到 300 实到 280（少发 20 把）
        ("QP-W012", "12mm棘轮梅花扳手", "把", 280, 0, 18.50, "两批合并装车，少发20把"),
        # 2：破损 6 个
        ("QP-F204", "机油滤清器(大众EA888)", "个", 300, 6, 24.00, "底层外箱受压破损6个拒收"),
        # 3：单位不符（送货错写个，采购按套 -> 强锁 ¥0.00）
        ("QP-B108", "前轮陶瓷刹车片(凯美瑞)", "个", 120, 0, 86.00, "供应商单位误写为个，应锁账"),
        # 4：漏填单价（空值 -> 缺价强锁 ¥0.00）
        ("QP-L305", "全合成机油 5W-30 4L", "桶", 80, 0, "", "供应商漏填单价，待核价"),
        # 5：非赠品 0 元报价（-> 0元强锁 ¥0.00）
        ("QP-S019", "博世双铱金火花塞 FR7NI33", "支", 400, 0, 0, "开票单价误填0元，非赠品"),
        # 6：单价偷涨 165 -> 178
        ("QP-D401", "前减震器总成(思域十代)", "支", 60, 0, 178.00, "单价较合同上涨13元"),
        # 7：超收多发 25 个
        ("QP-D409", "下摆臂球头(雅阁十代)", "个", 175, 0, 42.00, "多装25个，默认超收不付钱"),
        # 8：无料号 + 品名缩写（测试模糊对齐）
        ("", "压缩机电磁离合器", "套", 40, 0, 210.00, "供应商漏打料号且品名简写"),
        # 9：历史已入库 80，本批应到 120 实到 105（少发 15 根）
        ("QP-D415", "前平衡杆球头连杆", "根", 105, 0, 28.00, "本批少发15根，后续补发"),
        # 10：破损 3 支
        ("QP-I601", "独立点火线圈(卡罗拉1.2T)", "支", 120, 3, 95.00, "插头断脚破损3支"),
        # 11：超收多发 10 个
        ("QP-F210", "空气滤清器(轩逸14代)", "个", 270, 0, 19.50, "供应商多发10个"),
        # 12：少发 10 桶
        ("QP-L312", "防冻冷却液 -35℃ 4kg", "桶", 170, 0, 38.00, "整托盘少装10桶"),
    ]
    # 第 14-50 行正常账实一致（对应 po_items[13:]）
    for sku, name, unit, qty, price, prev in po_items[13:]:
        dn_entries.append((sku, name, unit, qty - prev, 0, price, "完好"))
    # 追加 1 行未订购错发配件（强锁 ¥0.00）
    dn_entries.append(("QP-X998", "宝马N20涡轮增压进气管", "根", 15, 0, 185.00, "采购单无此项，疑错发他客户货"))
    # 追加 1 行随车 0 元免费赠品（不误报风险）
    dn_entries.append(("QP-GIFT01", "耐油修车擦拭布（免费赠品）", "包", 20, 0, 0, "随车免费赠品备品，不计货款"))

    total_dn_qty = 0
    total_dn_dmg = 0
    for idx, (sku, name, unit, recv, dmg, price, note) in enumerate(dn_entries, start=1):
        dn_rows_2d.append([idx, sku, name, unit, recv, dmg, price, note])
        total_dn_qty += recv
        total_dn_dmg += dmg
    dn_rows_2d.append(["合计", "", "", "", total_dn_qty, total_dn_dmg, "", ""])
    dn_rows_2d.append(["送货司机签字：张师傅", "", "仓管复点签字：________", "", "签收日期：2026-12-24", "", "", ""])

    return po_rows_2d, dn_rows_2d


def write_styled_xlsx(path: Path, sheet_name: str, rows_2d: list[list]):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = sheet_name

    f_title = Font(name="微软雅黑", size=13, bold=True, color="0F172A")
    f_meta = Font(name="微软雅黑", size=10, bold=False, color="475569")
    f_head = Font(name="微软雅黑", size=10, bold=True, color="FFFFFF")
    f_body = Font(name="微软雅黑", size=10, bold=False, color="1E293B")
    fill_head = PatternFill("solid", fgColor="0F766E")
    fill_foot = PatternFill("solid", fgColor="F1F5F9")

    for r_idx, row in enumerate(rows_2d, start=1):
        ws.append(row)
        for c_idx in range(1, len(row) + 1):
            cell = ws.cell(row=r_idx, column=c_idx)
            if r_idx == 1:
                cell.font = f_title
            elif r_idx == 2:
                cell.font = f_meta
            elif r_idx == 4:
                cell.font = f_head
                cell.fill = fill_head
                cell.alignment = Alignment(horizontal="center", vertical="center")
            elif r_idx >= len(rows_2d) - 1:
                cell.font = f_meta
                cell.fill = fill_foot
            else:
                cell.font = f_body

    widths = [8, 16, 30, 10, 12, 12, 12, 32]
    for i, w in enumerate(widths[: len(rows_2d[3])], start=1):
        col_letter = openpyxl.utils.get_column_letter(i)
        ws.column_dimensions[col_letter].width = w

    wb.save(path)


def read_xlsx_2d(path: Path) -> list[list]:
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb.active
    return [[("" if v is None else v) for v in row] for row in ws.iter_rows(values_only=True)]


def run_node_engine_verification(po_2d: list[list], dn_2d: list[list]) -> dict:
    payload = json.dumps({"po2D": po_2d, "dn2D": dn_2d}, ensure_ascii=False)
    js_code = r"""
const fs = require("fs");
const path = require("path");
const { performance } = require("perf_hooks");

const enginePath = process.argv[1];
const data = JSON.parse(fs.readFileSync(0, "utf8"));
require(enginePath);
const E = globalThis.ReconcileEngine;

// 连续跑 10 次取平均耗时 + 记录首轮真实耗时
const t0 = performance.now();
const poParsed = E.parseMessyMatrix(data.po2D, "po");
const dnParsed = E.parseMessyMatrix(data.dn2D, "dn");
const lines = E.reconcileOrders(poParsed.rows, dnParsed.rows);
const sum = E.summarize(lines);
const notices = E.buildNotices({
  supplier: poParsed.meta.supplier || dnParsed.meta.supplier,
  poNo: poParsed.meta.poNo,
  dnNo: dnParsed.meta.dnNo
}, lines, sum);
const firstMs = performance.now() - t0;

const tLoop0 = performance.now();
for (let i = 0; i < 20; i++) {
  const p = E.parseMessyMatrix(data.po2D, "po");
  const d = E.parseMessyMatrix(data.dn2D, "dn");
  E.summarize(E.reconcileOrders(p.rows, d.rows));
}
const avgMs = (performance.now() - tLoop0) / 20;

const zeroLocked = lines.filter(l => !l.isGift && l.actualGoodAmt === 0 && (l.unitMismatch || l.hasDnPrice === false || l.dnPrice === 0 || l.isUnordered));
const fuzzy = lines.filter(l => l.matchType === "AI品名模糊对齐");
const gifts = lines.filter(l => l.isGift);
const anomalies = lines.filter(l => l.severity === "error" || l.severity === "warn");

const out = {
  meta: {
    supplier: poParsed.meta.supplier || dnParsed.meta.supplier,
    poNo: poParsed.meta.poNo,
    dnNo: dnParsed.meta.dnNo
  },
  po_parsed_rows: poParsed.rows.length,
  dn_parsed_rows: dnParsed.rows.length,
  reconciled_lines: lines.length,
  first_run_ms: Number(firstMs.toFixed(2)),
  avg_20_runs_ms: Number(avgMs.toFixed(2)),
  po_total_amt: sum.poTotalAmt,
  payable_amt: sum.payableAmt,
  frozen_amt: sum.frozenAmt,
  anomaly_count: sum.anomalyCount,
  zero_locked_count: zeroLocked.length,
  zero_locked_skus: zeroLocked.map(l => ({ sku: l.sku, tags: l.tags, payable: l.actualGoodAmt, frozen: E.calcLineFrozenAmt(l) })),
  fuzzy_matched_count: fuzzy.length,
  fuzzy_skus: fuzzy.map(l => ({ sku: l.sku, poName: l.poName, dnName: l.dnName })),
  gift_count: gifts.length,
  anomaly_breakdown: anomalies.map(l => ({ sku: l.sku, tags: l.tags, payable: l.actualGoodAmt, frozen: E.calcLineFrozenAmt(l) })),
  notices_ready: Boolean(notices.warehouse && notices.procurement && notices.finance)
};
console.log(JSON.stringify(out, null, 2));
"""
    proc = subprocess.run(
        ["node", "-e", js_code, str(ROOT / "核心对账引擎.js")],
        input=payload,
        stdout=subprocess.PIPE,
        stderr=subprocess.PIPE,
        text=True,
        encoding="utf-8",
        creationflags=CREATE_NO_WINDOW,
    )
    if proc.returncode != 0:
        raise RuntimeError(f"Node 引擎实测失败:\n{proc.stderr}")
    return json.loads(proc.stdout)


def main():
    PKG_DIR.mkdir(parents=True, exist_ok=True)
    po_2d, dn_2d = build_datasets()
    write_styled_xlsx(PO_XLSX, "ERP导出50行采购单", po_2d)
    write_styled_xlsx(DN_XLSX, "供应商51行杂乱送货单", dn_2d)

    # 严格从落盘后的 .xlsx 原样读回，验证真实表头穿透 + 噪音过滤 + 金额核算
    po_back = read_xlsx_2d(PO_XLSX)
    dn_back = read_xlsx_2d(DN_XLSX)
    res = run_node_engine_verification(po_back, dn_back)

    assert res["po_parsed_rows"] == 50, f"采购单应穿透 50 行，实际 {res['po_parsed_rows']}"
    assert res["dn_parsed_rows"] == 51, f"送货单应穿透 51 行，实际 {res['dn_parsed_rows']}"
    assert res["zero_locked_count"] == 4, f"应强锁 4 项 ¥0.00（错单位/缺价/0元/错发），实际 {res['zero_locked_count']}"
    assert res["fuzzy_matched_count"] == 1, f"应模糊对齐 1 项无料号品名，实际 {res['fuzzy_matched_count']}"
    assert res["gift_count"] == 1, f"应识别 1 项 0 元免费赠品，实际 {res['gift_count']}"
    assert res["notices_ready"], "三方协同通知单未生成"

    REPORT_JSON.write_text(json.dumps(res, ensure_ascii=False, indent=2), encoding="utf-8")
    print("[PASS] 50 行汽配规模化压测数据包已生成并通过真实《核心对账引擎.js》端到端验算！")
    print(f"  采购订单：{PO_XLSX.name} ({res['po_parsed_rows']} 行穿透，抬头与合计签字已剔除)")
    print(f"  杂乱送货单：{DN_XLSX.name} ({res['dn_parsed_rows']} 行穿透，含 1 错发 + 1 免费赠品)")
    print(f"  单据元数据：{res['meta']}")
    print(f"  引擎实测耗时：首轮 {res['first_run_ms']} ms | 20 轮均值 {res['avg_20_runs_ms']} ms")
    print(f"  合同本批应到总额：¥{res['po_total_amt']:,.2f}")
    print(f"  核定可挂账应付：  ¥{res['payable_amt']:,.2f}")
    print(f"  拦截风险/暂扣额： ¥{res['frozen_amt']:,.2f}")
    print(f"  检出异常项数：    {res['anomaly_count']} 项（其中 {res['zero_locked_count']} 项强锁 ¥0.00，1 项模糊对齐，1 项免费赠品免误报）")


if __name__ == "__main__":
    main()
