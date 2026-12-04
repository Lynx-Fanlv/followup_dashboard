// 随访表格数据处理 pipeline（浏览器端移植自 pipeline.py）
// 用 SheetJS 解析 Excel，关键字映射 + 状态推导 + 脱敏。无 DOM 依赖（XLSX 为全局变量）。

(function () {
const M = (typeof window !== "undefined" ? window : globalThis).Mapping;
const XLSX = (typeof window !== "undefined" ? window : globalThis).XLSX;

function normHeader(h) { return M.normHeader(h); }

function asList(v) { return v == null ? [] : (Array.isArray(v) ? v : [v]); }

// 把单元格值清洗为字符串：Date 保留时分，null/空 -> null
function cellStr(v) {
  if (v == null) return null;
  if (v instanceof Date) return fmtDateTime(v);
  const s = String(v).trim();
  if (s === "" || s === "nan" || s === "NaN" || s === "None") return null;
  return s;
}
function cellStrSafe(v) { return cellStr(v) == null ? "" : cellStr(v); }

function pad2(n) { return String(n).padStart(2, "0"); }
function fmtDateTime(d) {
  const Y = d.getFullYear(), Mo = pad2(d.getMonth() + 1), D = pad2(d.getDate());
  const h = pad2(d.getHours()), mi = pad2(d.getMinutes()), s = pad2(d.getSeconds());
  const date = `${Y}-${Mo}-${D}`;
  return (h === "00" && mi === "00" && s === "00") ? date : `${date} ${h}:${mi}:${s}`;
}

// 「末次购药时间」只要日期，统一成 YYYY-MM-DD：
// 底表这一列多数是带时分秒的日期单元格（如 2026-01-19 15:21:05），也有写成 2026/1/19、
// 2026年1月19日、或未被识别为日期格式的 Excel 序列号（45678）的情况，逐种兜底。
// 认不出的值（「不详」「未购药」等原文）原样保留，不做臆造。
function dateOnly(v) {
  if (v == null) return null;
  const s = String(v).trim();
  if (!s) return null;
  let m = s.match(/^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})/);
  if (m) return `${m[1]}-${pad2(m[2])}-${pad2(m[3])}`;
  m = s.match(/^(\d{4})\s*年\s*(\d{1,2})\s*月\s*(\d{1,2})\s*日?/);
  if (m) return `${m[1]}-${pad2(m[2])}-${pad2(m[3])}`;
  if (/^\d{5}(\.\d+)?$/.test(s)) {
    const n = Number(s);
    if (n > 20000 && n < 80000) {
      const d = XLSX && XLSX.SSF && XLSX.SSF.parse_date_code ? XLSX.SSF.parse_date_code(n) : null;
      if (d && d.y) return `${d.y}-${pad2(d.m)}-${pad2(d.d)}`;
    }
  }
  return s;
}

// 单值字段关键字启发式映射；followup_time 需区分「执行时间」与「计划执行时间」
// 返回值统一为「列索引」（或索引数组），下游按索引读取，避免多模板合并表中重名列互相覆盖。
function mapColumns(rawCols) {
  const assigned = {};
  const used = new Set();
  // 购药三字段是「展示用」字段，允许与其它字段共用同一列：
  // 很多「用药情况」类底表没有「执行时间」，followup_time 会退而取「末次购药日期」，
  // 若这里也受 used 限制就永远拿不到值。反过来也不让它们占用列，避免影响其它字段的历史口径。
  const SHARED = new Set(["last_purchase_time", "total_purchase_qty", "last_purchase_qty"]);
  for (const [field, kws] of M.KEYWORD_RULES) {
    const isCollective = field.charAt(0) === "_";
    const isShared = SHARED.has(field);
    let cand;
    if (field === "followup_time") {
      const clean = [];
      rawCols.forEach((rc, idx) => {
        if (!used.has(idx) && normHeader(rc).includes("执行时间") && !normHeader(rc).includes("计划"))
          clean.push([idx, normHeader(rc)]);
      });
      const base = clean.length ? clean : rawCols.map((rc, idx) => [idx, normHeader(rc)]);
      cand = base.filter(([idx]) => !used.has(idx));
    } else {
      cand = rawCols.map((rc, idx) => [idx, normHeader(rc)]).filter(([idx]) => isShared || !used.has(idx));
    }
    if (isCollective) {
      // 多模板合并表：同一逻辑字段可能有多个列副本（如「是否计划按时用药?」出现 3 次），
      // 收集所有命中列，deriveStatus 会跨这些列读取（每行仅其所属模板那一列有值）。
      const matched = cand.filter(([, nrc]) => kws.some(kw => nrc.includes(kw)));
      if (matched.length) {
        const idxs = matched.map(([idx]) => idx);
        assigned[field] = idxs.length === 1 ? idxs[0] : idxs;
        idxs.forEach(i => used.add(i));
      }
    } else {
      let best = null, bestHits = 0;
      for (const [idx, nrc] of cand) {
        let hits = 0;
        for (const kw of kws) if (nrc.includes(kw)) hits++;
        if (hits > 0 && hits > bestHits) { bestHits = hits; best = idx; }
      }
      if (best !== null) { assigned[field] = best; used.add(best); }
    }
  }
  for (const [field, kws] of M.KEYWORD_RULES_MULTI) {
    const cols = [];
    rawCols.forEach((rc, idx) => {
      if (!used.has(idx) && kws.some(kw => normHeader(rc).includes(kw))) cols.push(idx);
    });
    if (cols.length) { assigned[field] = cols; cols.forEach(i => used.add(i)); }
  }
  return assigned;
}

function detectSource(columns, colmap) {
  if (colmap) {
    if (colmap._purchased_on_time) return "overdue_purchase";
    if (colmap._status_period) return "enrollment";
    if (colmap._nonstd_usage || colmap._is_dropout || colmap._follow_confirm || colmap._near_usage || colmap._current_status || colmap._still_using || colmap._stop_advice || colmap._sotoclax_start || colmap._climb_stage) return "routine";
  }
  const normCols = columns.map(normHeader);
  for (const [stype, sig] of M.SIGNATURES) {
    const nsig = normHeader(sig);
    if (normCols.some(c => c.includes(nsig))) return stype;
  }
  return "unknown";
}

// 逐行判定来源：多模板合并表中，每行只属于其中一个模板（仅其模板的关键列有值）。
// 因此按「哪个来源的关键列在本行有实际取值」来归类，比文件级判定更准。
function detectSourceRow(row, colmap, fallback) {
  const filled = (field) => {
    const c = colmap[field];
    if (c == null) return false;
    const idxs = Array.isArray(c) ? c : [c];
    return idxs.some(i => cellStr(row[i]) != null);
  };
  // 日常随访：用药状态/易脱落/医嘱确认 任一有值
  if (filled("_usage_status") || filled("_is_dropout") || filled("_follow_confirm") || filled("_nonstd_usage") || filled("_near_usage") || filled("_current_status") || filled("_still_using") || filled("_stop_advice") || filled("_sotoclax_start") || filled("_climb_stage")) return "routine";
  // 过期购药
  if (filled("_purchased_on_time")) return "overdue_purchase";
  // 入组
  if (colmap._status_period != null && cellStr(row[colmap._status_period]) != null) return "enrollment";
  return fallback;
}

// 在原始数组（array-of-arrays，已转字符串）的前 maxScan 行中找最像表头的一行
function detectHeaderRow(aoaStr, maxScan = 15) {
  if (!aoaStr || !aoaStr.length) return 0;
  const kwPools = [];
  for (const [, kws] of M.KEYWORD_RULES) kwPools.push(...kws);
  for (const [, kws] of M.KEYWORD_RULES_MULTI) kwPools.push(...kws);
  for (const [, sig] of M.SIGNATURES) kwPools.push(sig);
  const kwLower = kwPools.map(k => k.toLowerCase());

  let bestRow = 0, bestScore = -1;
  const scan = Math.min(maxScan, aoaStr.length);
  for (let i = 0; i < scan; i++) {
    const row = aoaStr[i];
    const cells = row.map(c => String(c == null ? "" : c).trim())
      .filter(c => c !== "" && c !== "nan" && c !== "None");
    if (!cells.length) continue;
    let hit = 0;
    for (const c of cells) {
      const cl = c.toLowerCase();
      if (kwLower.some(kw => cl.includes(kw))) hit++;
    }
    const ratio = cells.length / Math.max(1, row.length);
    const score = hit * 3 + ratio * 2;
    if (score > bestScore) { bestScore = score; bestRow = i; }
  }
  return bestRow;
}

// 把一行数组转成 列索引->清洗后字符串 的对象
// 用索引做 key 而非列名：多模板合并表中重名列（如「患者主诉」「是否计划按时用药?」多次出现）
// 若用列名做 key 会互相覆盖，导致只读到最后一列。
function rowToObj(cols, r) {
  const o = {};
  for (let i = 0; i < r.length; i++) o[i] = cellStr(r[i]);
  return o;
}

// 「其他」状态行的细分标注：已取消 / 联系失败 / 未执行（无任何结构化用药数据可判的行）。
// 判定优先级：取消原因列有值 → 已取消；随访文本含联系失败特征 → 联系失败；
// 任务状态为未执行态（临期待执行/待执行/超期未完成/执行失败）→ 未执行；否则 null（保持「其他」）。
function classifyOtherStatus(rec, row, colmap) {
  const cancelCols = asList(colmap._cancel_reason);
  const cancelTxt = cancelCols.map(c => cellStr(row[c])).filter(Boolean).join(" ");
  if (cancelTxt) return "已取消";
  const txt = [rec.stop_reduce_reason, rec.remarks, rec.summary].filter(Boolean).join(" ");
  if (/未接|空号|关机|拒接|联系不上|停机|失联|未拨通|打不通|不认识患者|联系未果|电话不接/.test(txt)) return "联系失败";
  const ts = rec.task_status || "";
  if (/临期待执行|待执行|超期未完成|执行失败/.test(ts)) return "未执行";
  return null;
}

// 备注去重用的归一化：「患者反馈内容」与「用药体验」「主诉」等列常是同一段话的
// 摘要/原文关系（一列完整包含另一列），换行拼接后同一句会出现两遍。
// 只抹空白与标点，不动文字本身，保证仍能识别「甲包含乙」。
const RE_REMARK_PUNCT = /[\s\u3000，,。.、;；：:！!？?（）()\[\]【】"'“”‘’\-—_\/\\|~～…]/g;
function remarkKey(s) {
  return String(s == null ? "" : s).replace(RE_REMARK_PUNCT, "");
}
// 往备注片段里追加一条，自动处理「重复 / 被包含 / 更完整」三种关系：
// 已覆盖 → 丢弃；新值更完整 → 替换旧片段；否则追加。
function pushRemarkPart(parts, v) {
  const k = remarkKey(v);
  if (!k) return;
  for (let i = 0; i < parts.length; i++) {
    const ki = remarkKey(parts[i]);
    if (!ki) continue;
    if (ki === k || ki.indexOf(k) >= 0) return;
    if (k.indexOf(ki) >= 0) { parts[i] = v; return; }
  }
  parts.push(v);
}

/* ============ 「任务状态」列错位自动纠偏 ============ */
// 实测（2026-11-25）：上游「随访任务导出」新版模板加了「药房名称」列之后，表头写的是
// 任务状态 / 药房名称，数据体却把这两列填反了——A 列全是药房名，B 列才是
// 已完成 / 临期待执行 / 执行失败…。照表头直读时 task_status 整列变成药房名，
// 「已完成任务」恒为 0，于是「停药／减量根本原因」卡片永远显示「暂无」，
// 小结首行也会把药房名当成任务状态逐条分列。
// 这里只按**数据特征**做一次严格判定，成立时交换这两个列索引（不改任何判定规则）：
//   · task_status 列命中状态词的比例 < 5%（它基本不是状态列）；
//   · 另有一列命中比例 ≥ 60% 且去重值 ≤ 12 个（枚举特征）。
// 正常文件里 A 列本身就是状态，第一条就不成立，永不触发。
const RE_TASK_STATUS_VALUE = /已完成|待执行|未开始|进行中|待跟进|已忽略|忽略|已改期|已延期|已取消|执行失败|随访失败|超期|逾期|未完成|失效|作废|待分配|待处理|待审核/;
function _statusColProfile(rows, idx) {
  const uniq = new Set();
  let n = 0, hit = 0;
  for (let i = 0; i < rows.length && n < 500; i++) {
    const v = cellStr(rows[i] ? rows[i][idx] : null);
    if (!v) continue;
    n++; uniq.add(v);
    if (RE_TASK_STATUS_VALUE.test(v)) hit++;
  }
  return { n, ratio: n ? hit / n : 0, uniq: uniq.size };
}
function fixTaskStatusMisalign(rows, colmap, cols) {
  const ts = colmap.task_status;
  if (ts == null || Array.isArray(ts) || !rows.length) return colmap;
  const own = _statusColProfile(rows, ts);
  if (own.n < 20 || own.ratio >= 0.05) return colmap;
  // 候选列不能是别的字段在用的列（否则交换会把那个字段搞乱）；
  // 「药房名称」这类被 pharmacy 占用的列例外——交换时 pharmacy 会一起跟进。
  const taken = new Set();
  for (const f in colmap) {
    if (f === "task_status" || f === "pharmacy") continue;
    for (const c of asList(colmap[f])) if (c != null) taken.add(Number(c));
  }
  let best = null;
  const total = cols ? cols.length : 0;
  for (let idx = 0; idx < total; idx++) {
    if (idx === ts || taken.has(idx)) continue;
    const p = _statusColProfile(rows, idx);
    if (p.n < 20 || p.ratio < 0.6 || p.uniq > 12) continue;
    if (!best || p.ratio > best.p.ratio) best = { idx, p };
  }
  if (!best) return colmap;
  const out = Object.assign({}, colmap);
  out.task_status = best.idx;
  // 被换出去的那列本就是药房来源（「药房名称」），让 pharmacy 接管，避免反而丢药房名
  for (const c of asList(out.pharmacy)) {
    if (Number(c) === best.idx) { out.pharmacy = ts; break; }
  }
  return out;
}

function normalizeRows(rows, cols, sourceFile, sheetName) {
  const colmap = fixTaskStatusMisalign(rows, mapColumns(cols), cols);
  const fileSource = detectSource(cols, colmap);
  const records = [];
  for (let i = 0; i < rows.length; i++) {
    const row = rows[i];
    // 跳过无患者名的行：多 sheet 文件中常见「字段说明/注释」附表会被误当数据
    //（如文件(1) 的 Sheet1 为 2 列说明表，178 行均无患者名 → 不应产生记录）
    const pCol = colmap.patient_name;
    if (pCol == null || !cellStr(row[Array.isArray(pCol) ? pCol[0] : pCol])) continue;
    const sourceType = detectSourceRow(row, colmap, fileSource) || "unknown";
    const rid = `${sourceFile}::${sourceType}::${sheetName || "sheet"}::${i}`;
    // 「抓取列」的数据底座：把该行的原始值（按列索引的对象）与所在表的列名清单挂在记录上。
    // 两者都只是引用 —— rows 里的对象在解析阶段本来就已生成，此前归一化完就被丢弃；
    // 挂着不复制数据，内存开销≈0。_tkey 用于按「文件 + 工作表」分组（重名列必须靠表+序号定位）。
    // 仅内存态：生成快照时 cleanRec 会剥掉 _cols，并把 _raw 收窄成「已选中的列」。
    const rec = { source_file: sourceFile, source_type: sourceType, _row_id: rid,
      _tkey: `${sourceFile}::${sheetName || "sheet"}`, _cols: cols, _raw: row };
    for (const field of M.CANONICAL_FIELDS) {
      if (["source_file", "source_type", "remarks", "medication_status",
           "irregularity_subtype", "stop_reduce_reason"].includes(field)) continue;
      const col = colmap[field];
      if (col == null) { rec[field] = null; continue; }
      if (Array.isArray(col)) {
        const vs = col.map(c => cellStr(row[c])).filter(Boolean);
        rec[field] = vs.length ? vs.join("\n") : null;
      } else {
        rec[field] = cellStr(row[col]);
      }
    }
    // 「末次购药时间」统一成日期（去掉时分秒），口径见 dateOnly() 注释
    rec.last_purchase_time = dateOnly(rec.last_purchase_time);
    // 「自定义随访内容」压缩 JSON 列（题目 name + 回答 value）：
    // 主表对应列全空时，用其中的「患者反馈/本次随访概述/此次随访汇总/情况备注…」
    // 补入备注，「脱落原因/未复购原因/当期未复购…」补入停药减量根本原因。
    let custom = null;
    for (const c of asList(colmap._custom_followup)) {
      if (c == null) continue;
      const craw = cellStr(row[c]);
      if (craw) { custom = M.customExtract(craw); break; }
    }
    // 备注：患者反馈/顾虑/备注等专有字段优先；其次「自定义随访内容」中的反馈类问答；
    // 仅当两者都空（或全是占位值）时，才回退取「随访小结」列内容——小结是结构化模板文字。
    let rcols = asList(colmap.remarks).filter(c => c != null);
    const parts = [];
    for (const c of rcols) { const tv = cellStr(row[c]); if (tv && !M.isPlaceholder(tv)) pushRemarkPart(parts, tv); }
    let remarks = parts.length ? parts.join("\n") : null;
    if (!remarks && custom && custom.remarks.length) remarks = custom.remarks.join("\n");
    if (!remarks && colmap.summary != null) {
      const sCol = Array.isArray(colmap.summary) ? colmap.summary[0] : colmap.summary;
      const sv = sCol != null ? cellStr(row[sCol]) : null;
      if (sv && !M.isPlaceholder(sv)) remarks = sv;
    }
    rec.remarks = remarks;
    // 停药/减量根本原因：stop_reduce_reason 命中的列 + _reduce_reason 推导列
    //（如「患者停、减量的具体原因是？」「减量的具体原因是什么？」）+ _stop_advice
    //（「患者这次停止用药，主要是谁的建议？」）均属根本原因/停因，并入展示
    let reasonCols = asList(colmap.stop_reduce_reason).filter(c => c != null);
    if (colmap._reduce_reason != null) {
      reasonCols = reasonCols.concat(asList(colmap._reduce_reason).filter(c => c != null));
    }
    if (colmap._stop_advice != null) {
      reasonCols = reasonCols.concat(asList(colmap._stop_advice).filter(c => c != null));
    }
    const rparts = []; const seen = new Set();
    for (const c of reasonCols) {
      const tv = cellStr(row[c]);
      if (tv && !seen.has(tv)) { seen.add(tv); rparts.push(tv); }
    }
    // 剔除「无/不详/未知」等占位值；若全被剔除则回退保留原值，避免丢失原文；
    // 若主表各列均无有效值，再用「自定义随访内容」中的原因类问答补空。
    const rMeaningful = rparts.filter(p => !M.isPlaceholder(p));
    const rBest = rMeaningful.length ? rMeaningful
                : (custom && custom.stop_reduce_reason.length ? custom.stop_reduce_reason : rparts);
    rec.stop_reduce_reason = rBest.length ? rBest.join("\n") : null;
    // 「停药/减量根本原因」归一化分桶：自由文本 → 固定桶（原文仍完整保留在上面）
    rec.reason_bucket = M.classifyReason(rec.stop_reduce_reason);
    // 用药状态 + 不规范下钻
    const status = M.deriveStatus(sourceType, row, colmap, remarks);
    rec.medication_status = status;
    rec.medication_status_raw = M._rawStatusText(sourceType, row, colmap) || status;
    const sub = status === "不规范用药" ? M.deriveIrregularitySubtype(sourceType, row, colmap)
              : (status === "其他" ? classifyOtherStatus(rec, row, colmap) : null);
    rec.irregularity_subtype = sub;
    // 小卡「专项原文」：按 source_type 收集本项目相关的真实列名+原值（不读随访小结）
    rec.project_fields = M.projectFields(sourceType, row, colmap, cols);
    // 「用法用量」原文（如「确认当前泽布替尼的用法用量」），供明细表/导出展示。
    // 主表专列优先；为空时用「自定义随访内容」中含「剂量/用量」的问答补空。
    // 注意：该字段仅用于展示，不参与用药状态判定。
    const dMain = M._gtext(row, colmap, "_dosage") || null;
    rec.dosage_raw = dMain || (custom && custom.dosage.length ? custom.dosage.join("\n") : null);
    records.push(rec);
  }
  return records;
}

async function loadWorkbook(file) {
  const buf = await file.arrayBuffer();
  const wb = XLSX.read(new Uint8Array(buf), { type: "array", cellDates: true });
  const out = [];
  for (const name of wb.SheetNames) {
    const sheet = wb.Sheets[name];
    const aoa = XLSX.utils.sheet_to_json(sheet, { header: 1, raw: true, defval: null, cellDates: true });
    const aoaStr = aoa.map(r => r.map(cellStrSafe));
    const hr = detectHeaderRow(aoaStr);
    // 「抓取列」面板显示的是 Excel 列字母（A/B/…/EY），必须保证索引 i 就是 Excel 的第 i 列（0-based）。
    // XLSX 的 header:1 输出从 !ref 的起始列开始：若表格起始列不是 A（A 列整列为空且文件被修剪过），
    // aoa 的第 0 项其实是 B 列，索引会整体左移 → 字母全部指错一列。这里补 null 占位对齐。
    // 补在 detectHeaderRow 之后：表头行判定用的 aoaStr 保持原样，不受影响（补空列会改变填充率）。
    const ref = sheet["!ref"] ? XLSX.utils.decode_range(sheet["!ref"]) : null;
    const pad = ref && ref.s.c > 0 ? ref.s.c : 0;
    const body = pad ? aoa.map(r => new Array(pad).fill(null).concat(r)) : aoa;
    let cols, rows;
    if (hr === 0) {
      cols = body[0].map((c, i) => String(c == null ? "" : c).trim() || `col_${i}`);
      rows = body.slice(1).map(r => rowToObj(cols, r));
    } else {
      cols = body[hr].map((c, i) => String(c == null ? "" : c).trim() || `col_${i}`);
      rows = body.slice(hr + 1).map(r => rowToObj(cols, r));
    }
    out.push({ source_file: file.name, sheet_name: name, cols, rows });
  }
  return out;
}

async function processFiles(files) {
  let records = [];
  for (const f of files) {
    try {
      const sheets = await loadWorkbook(f);
      for (const sh of sheets) {
        records = records.concat(normalizeRows(sh.rows, sh.cols, sh.source_file, sh.sheet_name));
      }
    } catch (e) {
      console.warn("处理文件失败", f.name, e);
    }
  }
  return records;
}

// 脱敏姓名与电话（展示层默认只给脱敏值）
function desensitize(rec, namePlain = false, phonePlain = false) {
  const out = Object.assign({}, rec);
  const name = out.patient_name;
  if (name && !namePlain) {
    out.patient_name = name.length >= 2 ? name[0] + "**" : "**";
  }
  const phone = out.phone;
  if (phone && !phonePlain) {
    const s = String(phone);
    const digits = s.replace(/\D/g, "");
    if (digits.length >= 7) out.phone = digits.slice(0, 3) + "****" + digits.slice(-4);
    else out.phone = s.replace(/\d/g, "*");
  }
  return out;
}

if (typeof window !== "undefined") {
  window.Pipeline = { mapColumns, fixTaskStatusMisalign, detectSource, detectHeaderRow, normalizeRows,
    loadWorkbook, processFiles, desensitize, cellStr, fmtDateTime };
}
})();
