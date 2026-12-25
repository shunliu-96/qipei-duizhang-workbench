// 核心确定性对账引擎 v0.6 + RFC 4180 CSV/TSV 解析 + 编码探测 + 防误选表头映射 + 单位核验/缺失锁账 + 同料号多行分摊 + 防公式注入
// 原则：金额与数量 100% 用确定性代码核算，绝不静默套用合同价，绝不把混合单位硬相加

(function (global) {
  function normText(s) {
    return String(s || "")
      .toLowerCase()
      .replace(/[\s\-_()（）【】\[\]\/\\,.，。、:：]/g, "")
      .replace(/装|快脱|梅花|双|全|总成/g, "");
  }

  function bigrams(str) {
    const s = normText(str);
    const set = new Set();
    if (s.length <= 2) {
      if (s) set.add(s);
      return set;
    }
    for (let i = 0; i < s.length - 1; i++) {
      set.add(s.slice(i, i + 2));
    }
    return set;
  }

  function textSimilarity(a, b) {
    const na = normText(a), nb = normText(b);
    if (!na || !nb) return 0;
    if (na === nb) return 1;
    if (na.includes(nb) || nb.includes(na)) {
      return Math.min(na.length, nb.length) / Math.max(na.length, nb.length) * 0.95;
    }
    const sa = bigrams(a), sb = bigrams(b);
    let inter = 0;
    sa.forEach(x => { if (sb.has(x)) inter++; });
    return (2 * inter) / (sa.size + sb.size || 1);
  }

  // 自动探测 UTF-8 / GBK 编码
  function decodeCsvBuffer(arrayBuffer) {
    const bytes = new Uint8Array(arrayBuffer);
    try {
      const dec = new TextDecoder("utf-8", { fatal: true });
      return dec.decode(bytes).replace(/^\uFEFF/, "");
    } catch (_) {
      try {
        const gbk = new TextDecoder("gbk");
        return gbk.decode(bytes).replace(/^\uFEFF/, "");
      } catch (__) {
        return new TextDecoder("utf-8").decode(bytes).replace(/^\uFEFF/, "");
      }
    }
  }

  // 标准 RFC 4180 CSV / TSV 状态机解析器
  function parseDelimited(text, sep) {
    const rows = [];
    let row = [];
    let field = "";
    let inQuotes = false;
    const s = String(text || "").replace(/^\uFEFF/, "");

    for (let i = 0; i < s.length; i++) {
      const ch = s[i];
      if (inQuotes) {
        if (ch === '"') {
          if (i + 1 < s.length && s[i + 1] === '"') {
            field += '"';
            i++;
          } else {
            inQuotes = false;
          }
        } else {
          field += ch;
        }
      } else {
        if (ch === '"' && field.length === 0) {
          inQuotes = true;
        } else if (ch === sep) {
          row.push(field.trim());
          field = "";
        } else if (ch === "\r") {
          row.push(field.trim());
          field = "";
          if (i + 1 < s.length && s[i + 1] === "\n") i++;
          if (row.some(c => c !== "")) rows.push(row);
          row = [];
        } else if (ch === "\n") {
          row.push(field.trim());
          field = "";
          if (row.some(c => c !== "")) rows.push(row);
          row = [];
        } else {
          field += ch;
        }
      }
    }
    row.push(field.trim());
    if (row.some(c => c !== "")) rows.push(row);
    return rows;
  }

  function parseTableText(raw) {
    const text = String(raw || "").trim();
    if (!text) return [];
    const firstLine = text.split(/\r?\n/, 1)[0] || "";
    const sep = firstLine.includes("\t") ? "\t" : ",";
    const matrix = parseDelimited(text, sep);
    if (matrix.length < 2) return [];
    const headers = matrix[0].map(h => h.trim());
    const rows = [];
    for (let i = 1; i < matrix.length; i++) {
      const cols = matrix[i];
      const obj = {};
      headers.forEach((h, idx) => {
        obj[h] = cols[idx] !== undefined ? cols[idx] : "";
      });
      rows.push(obj);
    }
    return rows;
  }

  // 三层精准表头匹配（精确别名 -> 含关键词且排除冲突词 -> 默认值）
  function pickCol(row, exactAliases, includeKeywords, excludeKeywords, fallback) {
    const keys = Object.keys(row);
    // 1. 精确匹配
    for (const alias of exactAliases || []) {
      const hit = keys.find(k => k.trim() === alias);
      if (hit !== undefined) return row[hit];
    }
    // 2. 包含关键词匹配（带排他词表，杜绝“破损数量”被误认成“实收数量”）
    for (const kw of includeKeywords || []) {
      const hit = keys.find(k => {
        const kk = k.trim();
        if (!kk.includes(kw)) return false;
        if (excludeKeywords && excludeKeywords.some(ex => kk.includes(ex))) return false;
        return true;
      });
      if (hit !== undefined) return row[hit];
    }
    return fallback !== undefined ? fallback : "";
  }

  function toNum(v) {
    if (typeof v === "number") return Number.isFinite(v) ? v : 0;
    const cleaned = String(v || "0")
      .replace(/,/g, "")
      .replace(/[^\d.\-]/g, "");
    const n = parseFloat(cleaned);
    return Number.isFinite(n) ? n : 0;
  }

  function normalizePoRows(raw) {
    return parseTableText(raw).map((r, idx) => ({
      id: "po_" + idx,
      sku: String(pickCol(r, ["料号", "编码", "SKU", "货号"], ["料号", "编码", "SKU", "货号"], [], "")).trim(),
      name: String(pickCol(r, ["品名规格", "品名", "名称", "规格", "物料"], ["品名", "名称", "规格", "物料"], [], "")).trim(),
      unit: String(pickCol(r, ["单位", "计量单位"], ["单位"], [], "")).trim(),
      orderQty: Math.max(0, toNum(pickCol(
        r,
        ["订购数量", "订单数量", "采购数量", "订购数", "应收数量", "数量"],
        ["订购", "订单数量", "采购数量", "应收", "数量"],
        ["已入库", "历史", "实收", "破损", "坏货", "不良"],
        "0"
      ))),
      unitPrice: Math.max(0, toNum(pickCol(
        r,
        ["合同单价", "单价", "采购单价", "价格"],
        ["合同单价", "采购单价", "单价", "价格"],
        ["送货", "开票", "总价", "金额"],
        "0"
      ))),
      prevReceived: Math.max(0, toNum(pickCol(
        r,
        ["已历史入库", "已入库", "历史已收", "已收数量", "已收"],
        ["已历史入库", "已入库", "历史已收", "已收"],
        [],
        "0"
      )))
    })).filter(r => r.sku || r.name);
  }

  function normalizeDnRows(raw) {
    return parseTableText(raw).map((r, idx) => {
      const receivedQty = Math.max(0, toNum(pickCol(
        r,
        ["实收数量", "到货数量", "实到数量", "实收数", "数量"],
        ["实收", "到货数量", "实到", "数量"],
        ["破损", "坏货", "不良", "订购", "采购", "已入库", "历史"],
        "0"
      )));
      const damagedRaw = Math.max(0, toNum(pickCol(
        r,
        ["破损数", "破损数量", "破损", "坏货数", "不良数"],
        ["破损", "坏货", "不良"],
        [],
        "0"
      )));
      const rawPriceStr = String(pickCol(
        r,
        ["送货单价", "单价", "开票单价", "价格"],
        ["送货单价", "开票单价", "单价", "价格"],
        ["合同", "总价", "金额"],
        ""
      )).trim();
      const hasDnPrice = rawPriceStr !== "";
      const dnPrice = hasDnPrice ? Math.max(0, toNum(rawPriceStr)) : 0;

      return {
        id: "dn_" + idx,
        sku: String(pickCol(r, ["料号", "编码", "SKU", "货号"], ["料号", "编码", "SKU", "货号"], [], "")).trim(),
        name: String(pickCol(r, ["送货品名", "品名", "名称", "规格", "物料"], ["送货品名", "品名", "名称", "规格", "物料"], [], "")).trim(),
        unit: String(pickCol(r, ["单位", "计量单位"], ["单位"], [], "")).trim(),
        receivedQty: receivedQty,
        dnPrice: dnPrice,
        hasDnPrice: hasDnPrice,
        damagedQty: Math.min(damagedRaw, receivedQty),
        note: String(pickCol(r, ["备注", "说明"], ["备注", "说明"], [], "")).trim(),
        priceConflict: false
      };
    }).filter(r => r.sku || r.name);
  }

  // 自定义列映射解析（供前端列映射条调用）
  function parseTableWithMapping(raw, mapping, type) {
    const table = parseTableText(raw);
    return table.map((r, idx) => {
      if (type === "po") {
        return {
          id: "po_" + idx,
          sku: String(r[mapping.sku] ?? "").trim(),
          name: String(r[mapping.name] ?? "").trim(),
          unit: String(r[mapping.unit] ?? "").trim(),
          orderQty: Math.max(0, toNum(r[mapping.orderQty])),
          unitPrice: Math.max(0, toNum(r[mapping.unitPrice])),
          prevReceived: Math.max(0, toNum(r[mapping.prevReceived]))
        };
      }
      const receivedQty = Math.max(0, toNum(r[mapping.receivedQty]));
      const damagedRaw = Math.max(0, toNum(r[mapping.damagedQty]));
      const rawPriceStr = String(r[mapping.dnPrice] ?? "").trim();
      const hasDnPrice = rawPriceStr !== "";
      return {
        id: "dn_" + idx,
        sku: String(r[mapping.sku] ?? "").trim(),
        name: String(r[mapping.name] ?? "").trim(),
        unit: String(r[mapping.unit] ?? "").trim(),
        receivedQty: receivedQty,
        dnPrice: hasDnPrice ? Math.max(0, toNum(rawPriceStr)) : 0,
        hasDnPrice: hasDnPrice,
        damagedQty: Math.min(damagedRaw, receivedQty),
        note: String(r[mapping.note] ?? "").trim(),
        priceConflict: false
      };
    }).filter(r => r.sku || r.name);
  }

  // 送货单同料号拆行自动合并（仅同料号且同单位才合并；不同单位独立保留并标记 dnUnitConflict 锁账）
  function mergeDnRows(dnRows) {
    const merged = [];
    const bySkuUnit = new Map();
    const skuUnits = new Map();

    // 预扫描同料号是否存在多种单位（含空单位与非空单位混杂）
    dnRows.forEach(src => {
      const skuKey = src && src.sku ? String(src.sku).trim().toLowerCase() : "";
      if (!skuKey) return;
      const unitKey = String(src.unit || "").trim();
      if (!skuUnits.has(skuKey)) skuUnits.set(skuKey, new Set());
      skuUnits.get(skuKey).add(unitKey);
    });
    const unitConflictSkus = new Set();
    skuUnits.forEach((uSet, skuKey) => {
      if (uSet.size > 1) unitConflictSkus.add(skuKey);
    });

    dnRows.forEach((src, srcIdx) => {
      const hasDnPrice = src.hasDnPrice !== undefined ? Boolean(src.hasDnPrice) : (src.dnPrice !== "" && src.dnPrice !== null && src.dnPrice !== undefined);
      const skuKey = src.sku ? String(src.sku).trim().toLowerCase() : "";
      const unitKey = String(src.unit || "").trim();
      const hasUnitConflict = Boolean(src.dnUnitConflict) || (skuKey !== "" && unitConflictSkus.has(skuKey));
      const baseNote = String(src.note || "").trim();
      const conflictHint = "同料号送货单位冲突，未合并，待人工核验";
      const initNote = hasUnitConflict && !baseNote.includes(conflictHint)
        ? [baseNote, conflictHint].filter(Boolean).join("；")
        : baseNote;

      const item = Object.assign({}, src, {
        unit: unitKey,
        receivedQty: Math.max(0, Number(src.receivedQty) || 0),
        damagedQty: Math.max(0, Number(src.damagedQty) || 0),
        dnPrice: hasDnPrice ? Math.max(0, Number(src.dnPrice) || 0) : 0,
        hasDnPrice: hasDnPrice,
        note: initNote,
        priceConflict: Boolean(src.priceConflict),
        dnUnitConflict: hasUnitConflict,
        dnRowIndices: [srcIdx]
      });
      item.damagedQty = Math.min(item.damagedQty, item.receivedQty);

      if (!skuKey) {
        merged.push(item);
        return;
      }

      const mergeKey = `${skuKey}@@${unitKey}`;
      if (!bySkuUnit.has(mergeKey)) {
        bySkuUnit.set(mergeKey, item);
        merged.push(item);
      } else {
        const target = bySkuUnit.get(mergeKey);
        target.dnRowIndices.push(srcIdx);
        target.receivedQty += item.receivedQty;
        target.damagedQty = Math.min(target.damagedQty + item.damagedQty, target.receivedQty);
        if (target.hasDnPrice && item.hasDnPrice && Math.abs(target.dnPrice - item.dnPrice) > 0.005) {
          target.priceConflict = true;
          const conflictMsg = `同料号单价冲突(${target.dnPrice} vs ${item.dnPrice})`;
          target.note = [target.note, item.note, conflictMsg].filter(Boolean).join("；");
        } else {
          if (!target.hasDnPrice && item.hasDnPrice) {
            target.hasDnPrice = true;
            target.dnPrice = item.dnPrice;
          }
          const mergedNote = [target.note, item.note].filter(Boolean).join("；");
          target.note = mergedNote ? mergedNote + "（已合并拆行）" : "已合并同料号拆行";
        }
      }
    });

    return merged;
  }

  function isGiftRow(d) {
    if (!d) return false;
    const priceZero = d.hasDnPrice && Math.abs(Number(d.dnPrice) || 0) <= 0.0001;
    const kw = /赠品|备品|样品|附赠/;
    return priceZero && (kw.test(d.name || "") || kw.test(d.note || ""));
  }

  function makePairDecisionKey(po, dn) {
    return `${String((po && po.sku) || "").trim().toLowerCase()}|${String((po && po.name) || "").trim()}||${String((dn && dn.sku) || "").trim().toLowerCase()}|${String((dn && dn.name) || "").trim()}`;
  }

  function makePriceDecisionKey(sku, poName, dnName) {
    return `${String(sku || "").trim().toLowerCase()}|${String(poName || "").trim()}|${String(dnName || "").trim()}`;
  }

  function reconcileOrders(poRows, rawDnRows, options) {
    const dnRows = mergeDnRows(rawDnRows);
    const usedDn = new Set();
    const results = [];
    const decisions = (options && options.decisions) || {};
    const confirmedMap = decisions.confirmed || {};
    const rejectedMap = decisions.rejected || {};
    const priceConfirmedMap = decisions.priceConfirmed || {};
    const priceDecisionsMap = decisions.priceDecisions || {};
    const overageDecisionsMap = decisions.overageDecisions || {};
    const concessionsMap = decisions.concessions || {};

    // 预统计同料号采购行分组（支持同料号采购单拆多行时按顺序分摊送货数，避免只匹配首行少算应付）
    const poGroupsBySku = new Map();
    poRows.forEach((po, idx) => {
      const k = po && po.sku ? String(po.sku).trim().toLowerCase() : "";
      if (!k) return;
      if (!poGroupsBySku.has(k)) poGroupsBySku.set(k, []);
      poGroupsBySku.get(k).push(idx);
    });

    // 为同料号多行采购预分配送货数量（仅当该料号送货无多单位冲突且仅对应 1 条合并送货行时分摊）
    const preAllocatedByPoIdx = new Map();
    poGroupsBySku.forEach((poIndices, skuKey) => {
      if (poIndices.length <= 1) return;
      const matchingDnIndices = [];
      dnRows.forEach((d, di) => {
        if (!usedDn.has(di) && d.sku && d.sku.toLowerCase() === skuKey) matchingDnIndices.push(di);
      });
      if (matchingDnIndices.length !== 1) return;
      const dnIdx = matchingDnIndices[0];
      const dn = dnRows[dnIdx];
      if (dn.dnUnitConflict) return;

      usedDn.add(dnIdx);
      let recvLeft = Math.max(0, Number(dn.receivedQty) || 0);
      let dmgLeft = Math.min(Math.max(0, Number(dn.damagedQty) || 0), recvLeft);

      poIndices.forEach((pIdx, pos) => {
        const po = poRows[pIdx];
        const remainExpected = Math.max(0, (Number(po.orderQty) || 0) - (Number(po.prevReceived) || 0));
        const isLast = pos === poIndices.length - 1;
        const allocRecv = isLast ? recvLeft : Math.min(recvLeft, remainExpected);
        const allocDmg = Math.min(dmgLeft, allocRecv);
        recvLeft = Math.max(0, recvLeft - allocRecv);
        dmgLeft = Math.max(0, dmgLeft - allocDmg);

        preAllocatedByPoIdx.set(pIdx, {
          dn,
          allocRecv,
          allocDmg,
          isAllocatedSplit: true
        });
      });
    });

    poRows.forEach((po, idx) => {
      let matchedDn = null;
      let matchType = "未到货";
      let confidence = 0;
      let allocated = preAllocatedByPoIdx.get(idx) || null;

      if (allocated) {
        matchedDn = allocated.dn;
        matchType = "料号精确匹配(同料号分摊)";
        confidence = 1;
      }

      // 1. 优先精确 SKU 料号匹配（如存在多单位冲突行，优先匹配与订单同单位者，其余冲突行留作异常暴露）
      if (!matchedDn && po.sku) {
        const skuLower = po.sku.toLowerCase();
        const poUnitClean = String(po.unit || "").trim();
        let hitIdx = dnRows.findIndex((d, di) => !usedDn.has(di) && d.sku && d.sku.toLowerCase() === skuLower && String(d.unit || "").trim() === poUnitClean);
        if (hitIdx < 0) {
          hitIdx = dnRows.findIndex((d, di) => !usedDn.has(di) && d.sku && d.sku.toLowerCase() === skuLower);
        }
        if (hitIdx >= 0) {
          matchedDn = dnRows[hitIdx];
          usedDn.add(hitIdx);
          matchType = "料号精确匹配";
          confidence = 1;
        }
      }

      // 2. 退回品名/规格模糊匹配（跳过人工已标为错发的配对）
      if (!matchedDn) {
        let bestIdx = -1, bestScore = 0;
        dnRows.forEach((d, di) => {
          if (usedDn.has(di)) return;
          if (rejectedMap[makePairDecisionKey(po, d)]) return;
          const sc = textSimilarity(po.name, d.name);
          if (sc > bestScore) { bestScore = sc; bestIdx = di; }
        });
        if (bestIdx >= 0 && bestScore >= 0.42) {
          matchedDn = dnRows[bestIdx];
          usedDn.add(bestIdx);
          matchType = bestScore >= 0.9 ? "品名精确匹配" : "AI品名模糊对齐";
          confidence = Math.round(bestScore * 100) / 100;
        }
      }

      const remainExpected = Math.max(0, po.orderQty - po.prevReceived);
      const recvQty = allocated ? allocated.allocRecv : (matchedDn ? matchedDn.receivedQty : 0);
      const dmgQty = allocated ? allocated.allocDmg : (matchedDn ? Math.min(matchedDn.damagedQty, recvQty) : 0);
      const goodQty = Math.max(0, recvQty - dmgQty);

      // 严禁静默套用合同价！保留原始 hasDnPrice 与 dnPrice
      const hasDnPrice = matchedDn ? Boolean(matchedDn.hasDnPrice) : true;
      const dnPrice = matchedDn ? (matchedDn.hasDnPrice ? matchedDn.dnPrice : 0) : po.unitPrice;
      const poUnit = String(po.unit || "").trim();
      const dnUnit = matchedDn ? String(matchedDn.unit || "").trim() : "";
      const pairKey = matchedDn ? makePairDecisionKey(po, matchedDn) : "";
      const skuVal = po.sku || (matchedDn ? matchedDn.sku : "未编码");
      const dnNameVal = matchedDn ? matchedDn.name : "—";
      const priceKey = makePriceDecisionKey(skuVal, po.name, dnNameVal);
      const savedConcession = concessionsMap[priceKey] || null;

      results.push(evaluateLine({
        rowId: "line_" + idx,
        sku: skuVal,
        poName: po.name,
        dnName: dnNameVal,
        unit: poUnit || dnUnit || "个",
        poUnit: poUnit,
        dnUnit: dnUnit,
        orderQty: po.orderQty,
        prevReceived: po.prevReceived,
        expectedNow: remainExpected,
        receivedQty: recvQty,
        damagedQty: dmgQty,
        goodQty: goodQty,
        poPrice: po.unitPrice,
        dnPrice: dnPrice,
        hasDnPrice: hasDnPrice,
        priceConfirmedByPo: Boolean(priceConfirmedMap[priceKey] || priceDecisionsMap[priceKey] === "contract"),
        priceDecision: priceDecisionsMap[priceKey] || (priceConfirmedMap[priceKey] ? "contract" : "pending"),
        overageDecision: overageDecisionsMap[priceKey] || "pending",
        concessionQty: savedConcession ? Math.min(dmgQty, Math.max(0, Number(savedConcession.qty) || 0)) : 0,
        concessionPrice: savedConcession ? Math.max(0, Number(savedConcession.price) || 0) : 0,
        matchType: matchType,
        confidence: confidence,
        priceConflict: matchedDn ? Boolean(matchedDn.priceConflict) : false,
        dnUnitConflict: matchedDn ? Boolean(matchedDn.dnUnitConflict) : false,
        manualConfirmed: Boolean(pairKey && confirmedMap[pairKey]),
        pairKey: pairKey,
        priceKey: priceKey,
        isAllocatedSplit: Boolean(allocated && allocated.isAllocatedSplit),
        dnRowIndices: matchedDn ? matchedDn.dnRowIndices.slice() : [],
        note: matchedDn ? matchedDn.note : "本批未见送货",
        action: "按实收良品入库",
        isUnordered: false,
        isGift: false
      }));
    });

    // 3. 检出未在采购单里的错发货物、同料号多单位冲突拆出项 或 0 元随货备品/赠品
    dnRows.forEach((d, di) => {
      if (usedDn.has(di)) return;
      const gift = !d.dnUnitConflict && isGiftRow(d);
      const u = String(d.unit || "").trim();
      results.push(evaluateLine({
        rowId: "extra_" + di,
        sku: d.sku || (gift ? "赠品/备品" : "未知料号"),
        poName: gift ? "（随货备品/赠品）" : (d.dnUnitConflict ? "（同料号多单位冲突项）" : "（采购单无此项）"),
        dnName: d.name,
        unit: u || "个",
        poUnit: "",
        dnUnit: u,
        orderQty: 0,
        prevReceived: 0,
        expectedNow: 0,
        receivedQty: d.receivedQty,
        damagedQty: Math.min(d.damagedQty, d.receivedQty),
        goodQty: Math.max(0, d.receivedQty - Math.min(d.damagedQty, d.receivedQty)),
        poPrice: 0,
        dnPrice: d.dnPrice,
        hasDnPrice: Boolean(d.hasDnPrice),
        priceConfirmedByPo: false,
        matchType: gift ? "随货备品/赠品" : (d.dnUnitConflict ? "同料号单位冲突未合并" : "未订购错发"),
        confidence: 0,
        priceConflict: Boolean(d.priceConflict),
        dnUnitConflict: Boolean(d.dnUnitConflict),
        manualConfirmed: false,
        pairKey: "",
        priceKey: "",
        isAllocatedSplit: false,
        dnRowIndices: d.dnRowIndices.slice(),
        note: d.note || (gift ? "随货免费备品/赠品" : (d.dnUnitConflict ? "同料号存在不同单位，已隔离锁账" : "采购单无此配件，疑发错货")),
        action: gift ? "备品/赠品免款入账" : (d.dnUnitConflict ? "单位不符暂停入库核验" : "现场拒收/暂存待退"),
        isUnordered: !gift,
        isGift: gift
      }));
    });

    return results;
  }

  // 唯一权威单行冻结/风险金额计算（供 evaluateLine / summarize / 财务通知 / 老板看板 / 归档台账统一复用，永远非负）
  function calcLineFrozenAmt(l) {
    if (!l || l.isGift) return 0;
    if (l.isUnordered) return round2(Math.max(0, Number(l.dnBilledAmt) || 0));
    if (l.unitMismatch || l.missingUnit || l.dnUnitConflict || l.missingPrice || l.zeroPrice) {
      return round2(Math.max(0, Number(l.expectedAmt) || 0, Number(l.dnBilledAmt) || 0));
    }
    const shortageAmt = Math.max(0, (Number(l.expectedAmt) || 0) - (Number(l.actualGoodAmt) || 0));
    const overbillAmt = Math.max(0, (Number(l.dnBilledAmt) || 0) - (Number(l.actualGoodAmt) || 0));
    return round2(Math.max(0, shortageAmt, overbillAmt));
  }

  function evaluateLine(item) {
    // 严格防呆：破损数不得超过实收数
    item.receivedQty = Math.max(0, Number(item.receivedQty) || 0);
    item.damagedQty = Math.min(Math.max(0, Number(item.damagedQty) || 0), item.receivedQty);

    // 结构化业务决策口径（彻底取代零散文案字符串判断，同时向下兼容历史字段）
    const priceDecision = item.priceDecision || (item.priceConfirmedByPo ? "contract" : "pending");
    const isPriceConfirmed = priceDecision === "contract" || Boolean(item.priceConfirmedByPo);
    item.priceDecision = isPriceConfirmed ? "contract" : priceDecision;
    item.priceConfirmedByPo = isPriceConfirmed;

    const overageDecision = item.overageDecision || (item.action === "采购同意超收转正入库" ? "approved" : "pending");
    item.overageDecision = overageDecision;

    const rawGoodQty = Math.max(0, item.receivedQty - item.damagedQty);
    const rawOverQty = (!item.isUnordered && !item.isGift && rawGoodQty > item.expectedNow)
      ? (rawGoodQty - item.expectedNow)
      : 0;
    const rejectedOverageQty = overageDecision === "reject" ? rawOverQty : 0;
    const freeGiftOverageQty = overageDecision === "free_gift" ? rawOverQty : 0;
    // 拒收超收部分必须从可入库良品数量中扣除，同时保留 receivedQty 作为到场总数追溯
    const goodQty = Math.max(0, rawGoodQty - rejectedOverageQty);
    item.rawGoodQty = rawGoodQty;
    item.rejectedOverageQty = rejectedOverageQty;
    item.freeGiftOverageQty = freeGiftOverageQty;
    item.goodQty = goodQty;
    const diffQty = goodQty - item.expectedNow;
    item.diffQty = diffQty;

    const poUnit = String(item.poUnit !== undefined ? item.poUnit : (item.unit || "")).trim();
    const dnUnit = String(item.dnUnit !== undefined ? item.dnUnit : "").trim();
    const unitMismatch = !item.isUnordered && !item.isGift && item.receivedQty > 0 && poUnit !== "" && dnUnit !== "" && poUnit !== dnUnit;
    const missingUnit = !item.isUnordered && !item.isGift && item.receivedQty > 0 && (poUnit === "" || dnUnit === "");
    const dnUnitConflict = Boolean(item.dnUnitConflict);
    item.unitMismatch = unitMismatch;
    item.missingUnit = missingUnit;
    item.dnUnitConflict = dnUnitConflict;

    const hasDnPrice = item.hasDnPrice !== undefined ? Boolean(item.hasDnPrice) : true;
    const missingPrice = !item.isUnordered && !item.isGift && item.receivedQty > 0 && !hasDnPrice && !isPriceConfirmed;
    const zeroPrice = !item.isUnordered && !item.isGift && item.receivedQty > 0 && hasDnPrice && Math.abs(Number(item.dnPrice) || 0) <= 0.0001 && !isPriceConfirmed;
    item.missingPrice = missingPrice;
    item.zeroPrice = zeroPrice;

    const expectedAmt = round2(item.expectedNow * item.poPrice);
    // 人工确认/驳回涨价按合同原价核销后，统一按合同单价核定开票口径；超收作0元免费备品时不计入供应商开票金额
    const effectiveDnPrice = isPriceConfirmed ? item.poPrice : (missingPrice ? 0 : item.dnPrice);
    const effectiveBilledQty = Math.max(0, item.receivedQty - freeGiftOverageQty);
    const dnBilledAmt = round2(effectiveBilledQty * effectiveDnPrice);

    // 超收财务口径：
    // - pending（默认）：不给超收多付款，挂账封顶 expectedNow，超收部分记为超收暂扣
    // - approved：采购同意超收转正入库，按全额挂账
    // - reject：超收当场拒收退回，不计入良品入库，挂账按合同内良品，原单多开部分由 overbillAmt 拦截
    // - free_gift：确认超收作 0 元免费备品，全部收下入库但不花钱，不产生超收暂扣风险
    const isOverApproved = overageDecision === "approved";
    const isOverFreeGift = overageDecision === "free_gift";
    const isOverRejected = overageDecision === "reject";
    let payableQty = goodQty;
    let overRecvAmt = 0;

    if (!item.isUnordered && !item.isGift && goodQty > item.expectedNow) {
      if (isOverFreeGift) {
        payableQty = item.expectedNow;
        overRecvAmt = 0;
      } else if (!isOverApproved) {
        payableQty = item.expectedNow;
        overRecvAmt = round2((goodQty - item.expectedNow) * item.poPrice);
      }
    }

    // 单位不符、单位缺失、同料号多单位冲突、缺价、0元报价时，财务可挂账金额一律锁定为 0
    const lockPayable = unitMismatch || missingUnit || dnUnitConflict || missingPrice || zeroPrice;

    // v1.0 让步接收（破损/瑕疵件按协商折让价收下，不退不补直接入账；默认 0 不影响原逻辑）
    const rawConcQty = Math.max(0, Number(item.concessionQty) || 0);
    const concessionQty = (!lockPayable && !item.isUnordered && !item.isGift && item.damagedQty > 0)
      ? Math.min(item.damagedQty, rawConcQty)
      : 0;
    const concessionPrice = concessionQty > 0
      ? Math.min(item.poPrice, Math.max(0, Number(item.concessionPrice) || 0))
      : 0;
    const concessionAmt = concessionQty > 0 ? round2(concessionQty * concessionPrice) : 0;
    const concessionSaveAmt = concessionQty > 0 ? round2(concessionQty * Math.max(0, item.poPrice - concessionPrice)) : 0;

    const actualGoodAmt = (item.isGift || item.isUnordered || lockPayable)
      ? 0
      : round2(payableQty * item.poPrice + concessionAmt);

    item.expectedAmt = expectedAmt;
    item.payableQty = lockPayable || item.isUnordered ? 0 : payableQty;
    item.concessionQty = concessionQty;
    item.concessionPrice = concessionPrice;
    item.concessionAmt = concessionAmt;
    item.concessionSaveAmt = concessionSaveAmt;
    item.actualGoodAmt = actualGoodAmt;
    item.dnBilledAmt = dnBilledAmt;
    item.overRecvAmt = lockPayable ? 0 : overRecvAmt;
    item.riskAmt = calcLineFrozenAmt(item);

    const tags = [];
    if (item.isGift) {
      tags.push("0元备品/赠品");
    } else if (item.isUnordered) {
      tags.push(dnUnitConflict ? "同料号多单位冲突" : "错发(未订购)");
    } else {
      const rawQtyDiff = item.receivedQty - item.expectedNow;
      if (unitMismatch) {
        tags.push(`单位不符(订:${poUnit}≠送:${dnUnit})`);
        if (item.action === "按实收良品入库") item.action = "单位不符暂停入库核验";
      }
      if (missingUnit) {
        tags.push("单位缺失待核");
        if (item.action === "按实收良品入库") item.action = "单位不符暂停入库核验";
      }
      if (dnUnitConflict) {
        tags.push("同料号多单位冲突");
        if (item.action === "按实收良品入库") item.action = "单位不符暂停入库核验";
      }
      if (missingPrice) tags.push("缺价待核");
      if (zeroPrice) tags.push("报价为0待核");
      if (item.damagedQty > 0) {
        if (item.concessionQty > 0) {
          tags.push(`让步折价收下 ${item.concessionQty}(¥${item.concessionPrice})`);
          if (item.damagedQty > item.concessionQty) {
            tags.push(`余破损拒收 ${item.damagedQty - item.concessionQty}`);
          }
        } else {
          tags.push(`破损拒收 ${item.damagedQty}`);
        }
      }
      if (rawQtyDiff < 0) {
        tags.push(item.prevReceived > 0 ? `分批欠货 ${Math.abs(rawQtyDiff)}` : `少发 ${Math.abs(rawQtyDiff)}`);
      } else if (rawOverQty > 0) {
        if (isOverRejected) tags.push(`超收拒收退回 ${rejectedOverageQty}`);
        else if (isOverFreeGift) tags.push(`超收作免费备品 +${freeGiftOverageQty}(0元)`);
        else if (isOverApproved) tags.push(`超收已转正 +${rawOverQty}`);
        else tags.push(`多发超收 +${rawOverQty}(暂扣)`);
      } else if (rawQtyDiff > 0) {
        tags.push(isOverApproved ? `超收已转正 +${rawQtyDiff}` : `多发超收 +${rawQtyDiff}(暂扣)`);
      }
      if (item.receivedQty > 0 && hasDnPrice && !zeroPrice && !isPriceConfirmed && Math.abs(item.dnPrice - item.poPrice) > 0.005) {
        tags.push(item.priceDecision === "reprice_pending"
          ? `单价不符(${item.dnPrice}≠${item.poPrice}·待改签)`
          : `单价不符(${item.dnPrice}≠${item.poPrice})`);
      }
      if (item.priceConflict) {
        tags.push("送货拆行单价冲突");
      }
      if (item.matchType === "AI品名模糊对齐" && !item.manualConfirmed) {
        tags.push(`模糊对齐 ${Math.round(item.confidence * 100)}%`);
      }
    }

    item.tags = tags;
    if (item.isGift) {
      item.severity = "info";
    } else if (
      item.isUnordered ||
      unitMismatch ||
      missingUnit ||
      dnUnitConflict ||
      missingPrice ||
      zeroPrice ||
      diffQty < 0 ||
      item.damagedQty > 0 ||
      item.priceConflict ||
      (item.receivedQty > 0 && hasDnPrice && !isPriceConfirmed && Math.abs(item.dnPrice - item.poPrice) > 0.005)
    ) {
      item.severity = "error";
    } else if (
      (diffQty > 0 && !isOverApproved && !isOverFreeGift) ||
      (rejectedOverageQty > 0 && item.riskAmt > 0) ||
      (item.matchType === "AI品名模糊对齐" && !item.manualConfirmed)
    ) {
      item.severity = "warn";
    } else {
      item.severity = "ok";
    }
    return item;
  }

  function round2(n) {
    return Math.round((Number(n) || 0) * 100) / 100;
  }

  function formatUnitMap(map) {
    const entries = Object.entries(map).filter(([, v]) => v !== 0);
    if (entries.length === 0) return "0";
    return entries.map(([u, v]) => `${v} ${u}`).join("、");
  }

  function summarize(lines) {
    let expectedQty = 0, goodQty = 0, diffAbs = 0, anomalyCount = 0;
    let poTotalAmt = 0, payableAmt = 0, frozenAmt = 0;
    const expectedByUnit = {};
    const goodByUnit = {};
    const diffByUnit = {};

    lines.forEach(l => {
      if (l.isGift) {
        // 0 元备品/赠品不计入错发风险额、应付款与异常差异数
        return;
      }
      const u = String(l.unit || "个").trim() || "个";
      if (!l.isUnordered) {
        expectedQty += l.expectedNow;
        goodQty += l.goodQty;
        expectedByUnit[u] = (expectedByUnit[u] || 0) + l.expectedNow;
        goodByUnit[u] = (goodByUnit[u] || 0) + l.goodQty;
        const lineDiffAbs = Math.abs(l.goodQty - l.expectedNow);
        if (lineDiffAbs > 0) {
          diffByUnit[u] = (diffByUnit[u] || 0) + lineDiffAbs;
        }
        diffAbs += lineDiffAbs;

        poTotalAmt += l.expectedAmt;
        payableAmt += l.actualGoodAmt;
        frozenAmt += calcLineFrozenAmt(l);
      } else {
        // 未订购错发货物：差异数只计一次 receivedQty，绝不重复叠加 Math.abs(diffQty)
        diffAbs += l.receivedQty;
        diffByUnit[u] = (diffByUnit[u] || 0) + l.receivedQty;
        frozenAmt += calcLineFrozenAmt(l);
      }
      if (l.severity === "error" || l.severity === "warn") anomalyCount++;
    });

    const expUnits = Object.keys(expectedByUnit);
    return {
      expectedQty,
      goodQty,
      diffAbs,
      anomalyCount,
      expectedByUnit,
      goodByUnit,
      diffByUnit,
      expectedUnitText: formatUnitMap(expectedByUnit),
      goodUnitText: formatUnitMap(goodByUnit),
      diffUnitText: formatUnitMap(diffByUnit),
      isMixedUnit: expUnits.length > 1,
      poTotalAmt: round2(poTotalAmt),
      payableAmt: round2(payableAmt),
      frozenAmt: round2(frozenAmt)
    };
  }

  function buildNotices(meta, lines, sum) {
    const now = new Date().toLocaleString("zh-CN", { hour12: false });
    const anomalies = lines.filter(l => l.severity === "error" || l.severity === "warn");
    const header = `供应商：${meta.supplier || "未填"} | 采购单：${meta.poNo || "未填"} | 送货单：${meta.dnNo || "未填"} | 核对时间：${now}`;

    // 1. 仓管部分入库凭单
    const whLines = lines.map(l => {
      if (l.isGift) return `- [备品/赠品] ${l.sku} ${l.dnName}：随货免费 ${l.receivedQty}${l.unit}（免款登记入辅库）`;
      if (l.isUnordered) return `- [拒收暂存] ${l.sku} ${l.dnName}：送货 ${l.receivedQty}${l.unit}（采购单无此项，不得入主仓）`;
      return `- [${l.severity === "ok" ? "正常入库" : "按实收部分入库"}] ${l.sku} ${l.poName}：应到 ${l.expectedNow}${l.unit} / 实收良品 ${l.goodQty}${l.unit}` +
        (l.rejectedOverageQty > 0 ? `（到场 ${l.receivedQty}${l.unit}，超收拒收退回 ${l.rejectedOverageQty}${l.unit}）` : "") +
        (l.freeGiftOverageQty > 0 ? `（含免费备品 ${l.freeGiftOverageQty}${l.unit}）` : "") +
        (l.damagedQty > 0 ? `（破损隔离 ${l.damagedQty}${l.unit}）` : "") +
        (l.unitMismatch ? `（单位不符：送货为${l.dnUnit}）` : "") +
        (l.diffQty !== 0 ? `（差 ${l.diffQty > 0 ? "+" + l.diffQty : l.diffQty}${l.unit}）` : "");
    }).join("\n");
    const warehouse = `【仓库收货实收入库凭单】\n${header}\n结论：本次允许按实际良品（${sum.goodUnitText}）先办部分入库，不阻断车间领料，异常项已独立挂账。\n\n入库明细：\n${whLines}`;

    // 2. 采购追责/补发函
    const purLines = anomalies.length === 0
      ? "本次到货完全一致，无需向供应商追责。"
      : anomalies.map((l, i) => `${i + 1}. ${l.sku} ${l.poName !== "（采购单无此项）" ? l.poName : l.dnName}：异常【${l.tags.join("、")}】，处理建议：${l.action}。备注：${l.note || "无"}`).join("\n");
    const procurement = `【采购部 · 供应商到货差异当场确认/追责函】\n${header}\n本次现场检出 ${anomalies.length} 项异常（差异汇总：${sum.diffUnitText}），请立即转发供应商对接人签字确认补发或扣款：\n\n${purLines}\n\n请供应商在 24 小时内回复：① 欠货补发单号；② 破损/错发退换方式；③ 单价、缺价、单位差异及超收处置确认。`;

    // 3. 财务应付锁定单
    const finLines = anomalies.length === 0
      ? "单价、数量、单位全部匹配合同，可按全额 ¥" + sum.payableAmt.toFixed(2) + " 正常挂账。"
      : anomalies.map(l => `- ${l.sku} ${l.poName}：核定可挂账 ¥${l.actualGoodAmt.toFixed(2)}（送货单开票额 ¥${l.dnBilledAmt.toFixed(2)}，${l.overRecvAmt > 0 ? "超收暂扣 ¥" + l.overRecvAmt.toFixed(2) + "，" : ""}差异风险 ¥${l.riskAmt.toFixed(2)}，原因：${l.tags.join("、")}）`).join("\n");
    const finance = `【财务部 · 应付账款按实收核销与风险锁定单】\n${header}\n- 合同本批应到总额：¥${sum.poTotalAmt.toFixed(2)}\n- 核定可挂账应付金额：¥${sum.payableAmt.toFixed(2)}\n- 建议暂扣/风险排查金额：¥${sum.frozenAmt.toFixed(2)}\n\n重点风险明细：\n${finLines}\n\n审核动作：缺价、0元报价及单位不符项已自动锁定为 ¥0.00，未收到采购闭环确认单前禁止放款。`;

    return { warehouse, procurement, finance };
  }

  // 防表格公式注入（CSV / Excel 导出安全清洗）：保留合法纯数值，阻断 = + - @ 及控制符开头的公式执行
  function sanitizeSpreadsheetCell(v) {
    if (v === null || v === undefined) return "";
    if (typeof v === "number") return Number.isFinite(v) ? v : 0;
    const s = String(v);
    if (s === "") return "";
    if (/^[+-]?\d+(\.\d+)?$/.test(s.trim())) return s;
    if (/^[\t\r\n ]*[=+\-@]/.test(s) || /^[\t\r]/.test(s)) {
      return "'" + s;
    }
    return s;
  }

  function csvRawEscape(v) {
    return `"${String(v ?? "").replace(/"/g, '""')}"`;
  }

  function csvEscape(v) {
    const safe = sanitizeSpreadsheetCell(v);
    return `"${String(safe).replace(/"/g, '""')}"`;
  }

  function poRowsToCsv(rows) {
    const head = "料号,品名规格,单位,订购数量,合同单价,已历史入库";
    const body = rows.map(r => [r.sku, r.name, r.unit, r.orderQty, r.unitPrice, r.prevReceived].map(csvRawEscape).join(","));
    return [head, ...body].join("\n");
  }

  function dnRowsToCsv(rows) {
    const head = "料号,送货品名,单位,实收数量,送货单价,破损数,备注";
    const body = rows.map(r => [
      r.sku, r.name, r.unit, r.receivedQty,
      (r.hasDnPrice === false ? "" : r.dnPrice),
      r.damagedQty, r.note
    ].map(csvRawEscape).join(","));
    return [head, ...body].join("\n");
  }

  function exportLedgerCsv(meta, lines) {
    const bom = "\uFEFF";
    const head = ["采购单号", "送货单号", "供应商", "料号", "订单品名", "送货品名", "单位", "匹配方式", "本批应到", "实收数", "破损数", "良品入库", "数量差异", "合同单价", "送货单价", "可挂账金额", "超收暂扣金额", "异常标签", "处理动作", "备注"];
    const body = lines.map(l => [
      meta.poNo, meta.dnNo, meta.supplier, l.sku, l.poName, l.dnName, l.unit, l.matchType,
      l.expectedNow, l.receivedQty, l.damagedQty, l.goodQty, l.diffQty,
      l.poPrice, (l.hasDnPrice === false ? "缺价" : l.dnPrice), l.actualGoodAmt, l.overRecvAmt || 0, l.tags.join("|"), l.action, l.note
    ].map(csvEscape).join(","));
    return bom + [head.join(","), ...body].join("\n");
  }

  // --- v0.3 杂乱真实单据自动透视解析引擎 ---
  const HEADER_SCORE_WORDS = [
    { re: /料号|原厂件号|件号|编码|sku|货号/i, w: 3 },
    { re: /品名|物料名称|名称|规格|物料/i, w: 3 },
    { re: /计量单位|单位/i, w: 2 },
    { re: /订购|订单数量|采购数量|本次订购|实收|实到|到货数量|交货数|交货|数量/i, w: 3 },
    { re: /含税单价|合同单价|送货单价|开票单价|单价|价格/i, w: 3 },
    { re: /破损|坏货|不良|已到货|已入库|历史/i, w: 2 },
    { re: /备注|现场备注|说明/i, w: 1 }
  ];

  const FOOTER_NOISE_RE = /^(合计|总计|小计|总金额|金额大写|制单人?|审核人?|批准人?|复核人?|经办人?|签字|签收|收货人|送货人|送货司机|司机签字|司机|仓管|仓库签字|客户签收|打印日期|打印时间|备注说明|注[:：])/;

  function extractMetaFromBanner(rows2D, headerRowIndex) {
    const meta = { supplier: "", poNo: "", dnNo: "", receiver: "" };
    const cleanVal = v => String(v || "").replace(/^[:：\s]+/, "").replace(/[,，;；\s]+$/, "").trim();
    for (let i = 0; i < headerRowIndex; i++) {
      const cells = (rows2D[i] || []).map(c => String(c ?? "").trim()).filter(Boolean);
      const joined = cells.join("  ");
      if (!meta.supplier) {
        const m = joined.match(/(?:供应商|供货商|供方|发货单位)[:：]\s*([^\s,，;；|]+)/);
        if (m) meta.supplier = cleanVal(m[1]);
      }
      if (!meta.poNo) {
        const m = joined.match(/(?:采购订单号|采购单号|订单号|订单编号|PO号)[:：]\s*([A-Za-z0-9\-_]+)/i);
        if (m) meta.poNo = cleanVal(m[1]);
      }
      if (!meta.dnNo) {
        const m = joined.match(/(?:送货单号|到货单号|发货单号|入库单号|DN号)[:：]\s*([A-Za-z0-9\-_]+)/i);
        if (m) meta.dnNo = cleanVal(m[1]);
      }
      if (!meta.receiver) {
        const m = joined.match(/(?:收货方|收货商|收货单位|客户名称)[:：]\s*([^\s,，;；|]+)/);
        if (m) meta.receiver = cleanVal(m[1]);
      }
    }
    return meta;
  }

  function detectHeaderIndex(rows2D) {
    const limit = Math.min(25, rows2D.length);
    let bestIdx = 0;
    let bestScore = -1;
    for (let i = 0; i < limit; i++) {
      const row = rows2D[i] || [];
      let score = 0;
      let nonEmpty = 0;
      row.forEach(cell => {
        const s = String(cell ?? "").trim();
        if (!s) return;
        nonEmpty++;
        HEADER_SCORE_WORDS.forEach(item => {
          if (item.re.test(s)) score += item.w;
        });
      });
      if (nonEmpty >= 2 && score > bestScore) {
        bestScore = score;
        bestIdx = i;
      }
    }
    return bestScore >= 4 ? bestIdx : 0;
  }

  function pickHeaderKey(headers, exactAliases, includeKeywords, excludeKeywords) {
    for (const alias of exactAliases || []) {
      const hit = headers.find(k => k.trim() === alias);
      if (hit !== undefined) return hit;
    }
    for (const kw of includeKeywords || []) {
      const hit = headers.find(k => {
        const kk = k.trim();
        if (!kk.includes(kw)) return false;
        if (excludeKeywords && excludeKeywords.some(ex => kk.includes(ex))) return false;
        return true;
      });
      if (hit !== undefined) return hit;
    }
    return "";
  }

  function autoDetectMapping(headers, docType) {
    if (docType === "po") {
      return {
        sku: pickHeaderKey(headers, ["料号", "原厂件号", "配件编码", "编码", "SKU", "货号", "件号"], ["料号", "件号", "编码", "SKU", "货号"], []),
        name: pickHeaderKey(headers, ["品名规格", "物料名称及规格", "物料名称", "品名", "名称", "规格"], ["品名", "名称", "规格", "物料"], []),
        unit: pickHeaderKey(headers, ["单位", "计量单位"], ["单位"], []),
        orderQty: pickHeaderKey(headers, ["订购数量", "本次订购", "订单数量", "采购数量", "订购数", "数量"], ["订购", "订单数量", "采购数量", "应收", "数量"], ["已入库", "已到货", "历史", "实收", "破损", "坏货", "不良"]),
        unitPrice: pickHeaderKey(headers, ["合同单价", "含税单价", "采购单价", "单价", "价格"], ["合同单价", "含税单价", "采购单价", "单价", "价格"], ["送货", "开票", "总价", "金额"]),
        prevReceived: pickHeaderKey(headers, ["已历史入库", "已入库", "已到货", "历史已收", "已收数量", "已收"], ["已历史入库", "已入库", "已到货", "历史已收", "已收"], [])
      };
    }
    return {
      sku: pickHeaderKey(headers, ["料号", "配件编码", "原厂件号", "编码", "SKU", "货号", "件号"], ["料号", "件号", "编码", "SKU", "货号"], []),
      name: pickHeaderKey(headers, ["送货品名", "物料名称及规格", "品名", "名称", "规格", "物料"], ["送货品名", "品名", "名称", "规格", "物料"], []),
      unit: pickHeaderKey(headers, ["单位", "计量单位"], ["单位"], []),
      receivedQty: pickHeaderKey(headers, ["实收数量", "交货数", "交货数量", "到货数量", "实到数量", "实收数", "数量"], ["实收", "交货", "到货数量", "实到", "数量"], ["破损", "坏货", "不良", "订购", "采购", "已入库", "已到货", "历史"]),
      dnPrice: pickHeaderKey(headers, ["送货单价", "含税单价", "开票单价", "单价", "价格"], ["送货单价", "开票单价", "含税单价", "单价", "价格"], ["合同", "总价", "金额"]),
      damagedQty: pickHeaderKey(headers, ["破损数", "破损数量", "坏货数", "坏货", "破损", "不良数"], ["破损", "坏货", "不良"], []),
      note: pickHeaderKey(headers, ["现场备注", "备注", "说明"], ["备注", "说明"], [])
    };
  }

  function isFooterNoiseRow(rowArr) {
    const nonEmpty = rowArr.map(c => String(c ?? "").trim()).filter(Boolean);
    if (nonEmpty.length === 0) return true;
    const first = nonEmpty[0];
    if (FOOTER_NOISE_RE.test(first)) return true;
    if (nonEmpty.some(c => /^(合计|总计|小计)$/.test(c))) return true;
    if (nonEmpty.some(c => /(制单人?|审核人?|批准人?|复核人?|经办人?|签字|签收|打印日期|打印时间)[:：]/.test(c))) return true;
    return false;
  }

  function parseMessyMatrix(rows2D, docType, customMap) {
    const matrix = Array.isArray(rows2D) ? rows2D : [];
    if (matrix.length === 0) {
      return { rows: [], headers: [], mapping: {}, headerRowIndex: 0, meta: { supplier: "", poNo: "", dnNo: "", receiver: "" }, skippedFooterRows: 0 };
    }
    const headerRowIndex = detectHeaderIndex(matrix);
    const meta = extractMetaFromBanner(matrix, headerRowIndex);
    const rawHeaders = (matrix[headerRowIndex] || []).map((h, i) => String(h ?? "").trim() || `未命名列${i + 1}`);
    const mapping = customMap ? Object.assign({}, autoDetectMapping(rawHeaders, docType), customMap) : autoDetectMapping(rawHeaders, docType);

    const rows = [];
    let skippedFooterRows = 0;

    for (let i = headerRowIndex + 1; i < matrix.length; i++) {
      const cols = matrix[i] || [];
      if (isFooterNoiseRow(cols)) {
        if (cols.some(c => String(c ?? "").trim() !== "")) skippedFooterRows++;
        continue;
      }
      const obj = {};
      rawHeaders.forEach((h, idx) => { obj[h] = cols[idx] !== undefined && cols[idx] !== null ? String(cols[idx]).trim() : ""; });

      if (docType === "po") {
        const sku = String(obj[mapping.sku] ?? "").trim();
        const name = String(obj[mapping.name] ?? "").trim();
        if (!sku && !name) continue;
        rows.push({
          id: "po_" + rows.length,
          sku,
          name,
          unit: String(obj[mapping.unit] ?? "").trim(),
          orderQty: Math.max(0, toNum(obj[mapping.orderQty])),
          unitPrice: Math.max(0, toNum(obj[mapping.unitPrice])),
          prevReceived: Math.max(0, toNum(obj[mapping.prevReceived]))
        });
      } else {
        const sku = String(obj[mapping.sku] ?? "").trim();
        const name = String(obj[mapping.name] ?? "").trim();
        if (!sku && !name) continue;
        const receivedQty = Math.max(0, toNum(obj[mapping.receivedQty]));
        const damagedRaw = Math.max(0, toNum(obj[mapping.damagedQty]));
        const rawPriceStr = String(obj[mapping.dnPrice] ?? "").trim();
        const hasDnPrice = rawPriceStr !== "";
        rows.push({
          id: "dn_" + rows.length,
          sku,
          name,
          unit: String(obj[mapping.unit] ?? "").trim(),
          receivedQty,
          dnPrice: hasDnPrice ? Math.max(0, toNum(rawPriceStr)) : 0,
          hasDnPrice,
          damagedQty: Math.min(damagedRaw, receivedQty),
          note: String(obj[mapping.note] ?? "").trim(),
          priceConflict: false
        });
      }
    }

    return { rows, headers: rawHeaders, mapping, headerRowIndex, meta, skippedFooterRows };
  }

  function parseMessyText(rawText, docType, customMap) {
    const text = String(rawText || "").replace(/^\uFEFF/, "").trim();
    if (!text) {
      return { rows: [], headers: [], mapping: {}, headerRowIndex: 0, meta: { supplier: "", poNo: "", dnNo: "", receiver: "" }, skippedFooterRows: 0 };
    }
    const sampleLines = text.split(/\r?\n/).slice(0, 10).join("\n");
    const sep = (sampleLines.match(/\t/g) || []).length >= (sampleLines.match(/,/g) || []).length ? "\t" : ",";
    const matrix = parseDelimited(text, sep);
    return parseMessyMatrix(matrix, docType, customMap);
  }

  // v1.0 多轮补发滚动结转：按本轮实收良品（含让步接收件）累加进 prevReceived，过滤已收齐行，生成下轮待收尾货与顺车退坏件清单
  function buildNextRoundCarryover(poRows, lines, meta, roleActionMap) {
    const m = meta || {};
    const raMap = roleActionMap || {};
    const nextRoundNo = (Number(m.roundNo) || 1) + 1;

    // 按原始采购行顺序建立匹配（跳过错发/赠品行）
    const poMatchedLines = (lines || []).filter(l => !l.isUnordered && !l.isGift);
    const nextPoRows = [];
    const fulfilledSkus = [];

    (poRows || []).forEach((po, idx) => {
      const matched = poMatchedLines[idx];
      const acceptedThisRound = matched
        ? (matched.unitMismatch || matched.missingUnit || matched.dnUnitConflict || matched.missingPrice || matched.zeroPrice
            ? 0
            : Math.max(0, (Number(matched.payableQty) || 0) + (Number(matched.concessionQty) || 0)))
        : 0;
      const orderQty = Math.max(0, Number(po.orderQty) || 0);
      const nextPrev = Math.min(orderQty, Math.max(0, Number(po.prevReceived) || 0) + acceptedThisRound);
      const remain = Math.max(0, orderQty - nextPrev);
      if (remain > 0) {
        nextPoRows.push({
          id: "po_r" + nextRoundNo + "_" + idx,
          sku: po.sku || "",
          name: po.name || "",
          unit: po.unit || "个",
          orderQty,
          unitPrice: Math.max(0, Number(po.unitPrice) || 0),
          prevReceived: nextPrev
        });
      } else if (po.sku) {
        fulfilledSkus.push(po.sku);
      }
    });

    // 仅收集本轮未“当场原车拒收带走”的剩余破损件与未订购错发件，作为下轮顺车交司机带回核销清单
    const pendingReturnBadItems = [];
    (lines || []).forEach(l => {
      if (l.isGift) return;
      const traceKey = `${l.sku || ""}||${l.poName || ""}||${l.dnName || ""}`;
      const whAct = (raMap[traceKey] && raMap[traceKey].warehouse) || (l.roleActions && l.roleActions.warehouse) || l.action || "";
      if (whAct.includes("当场原车拒收带走")) return;
      const remainDamaged = Math.max(0, (Number(l.damagedQty) || 0) - (Number(l.concessionQty) || 0));
      if (!l.isUnordered && remainDamaged > 0) {
        pendingReturnBadItems.push({
          id: "ret_" + nextRoundNo + "_" + pendingReturnBadItems.length,
          sku: l.sku || "未知料号",
          name: l.poName || l.dnName || "",
          unit: l.unit || "个",
          qty: remainDamaged,
          reason: "上轮暂存破损件",
          handedOver: false
        });
      } else if (l.isUnordered && (Number(l.receivedQty) || 0) > 0) {
        pendingReturnBadItems.push({
          id: "ret_" + nextRoundNo + "_" + pendingReturnBadItems.length,
          sku: l.sku || "未知料号",
          name: l.dnName || l.poName || "",
          unit: l.unit || "个",
          qty: Number(l.receivedQty) || 0,
          reason: "上轮暂存错发件",
          handedOver: false
        });
      }
    });

    // 生成下轮默认送货单号（如 DN-001 -> DN-001-补1，DN-001-补1 -> DN-001-补2）
    const baseDn = String(m.dnNo || "DN-未填").replace(/-补\d+$/, "");
    const nextDnNo = `${baseDn}-补${nextRoundNo - 1}`;

    // 生成下轮待点收尾货空壳送货行（实收默认 0，仓库按新送货单录入或导入，绝不直接填成已收）
    const nextDnTemplateRows = nextPoRows.map((po, i) => ({
      id: "dn_r" + nextRoundNo + "_" + i,
      sku: po.sku,
      name: po.name,
      unit: po.unit,
      receivedQty: 0,
      dnPrice: po.unitPrice,
      hasDnPrice: true,
      damagedQty: 0,
      note: `第${nextRoundNo}轮补发尾货（待仓库实点）`,
      priceConflict: false
    }));

    return {
      nextRoundNo,
      nextPoRows,
      nextDnTemplateRows,
      nextDnNo,
      fulfilledSkus,
      pendingReturnBadItems,
      hasRemaining: nextPoRows.length > 0
    };
  }

  global.ReconcileEngine = {
    decodeCsvBuffer,
    parseTableText,
    parseTableWithMapping,
    parseMessyMatrix,
    parseMessyText,
    normalizePoRows,
    normalizeDnRows,
    mergeDnRows,
    reconcileOrders,
    evaluateLine,
    calcLineFrozenAmt,
    buildNextRoundCarryover,
    sanitizeSpreadsheetCell,
    makePairDecisionKey,
    makePriceDecisionKey,
    summarize,
    buildNotices,
    poRowsToCsv,
    dnRowsToCsv,
    exportLedgerCsv
  };
})(typeof window !== "undefined" ? window : globalThis);
