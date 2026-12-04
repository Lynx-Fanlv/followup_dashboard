// 随访数据看板（纯本地版）前端编排层
// 全部计算在浏览器内完成：Excel 解析(pipeline.js) → 归一化 → 本地聚合 → 渲染。
// 无后端、无网络请求；数据从不离开本机。

(function () {
const M = window.Mapping;
const STATUS_TAXONOMY = M.STATUS_TAXONOMY;
const SUBTYPE_TAXONOMY = M.SUBTYPE_TAXONOMY;
const EXPORT_COLS = [
  ["patient_name", "患者"],
  ["phone", "电话"],
  ["gender", "性别"],
  ["age", "年龄"],
  ["followup_time", "随访时间"],
  ["drug_product", "药品"],
  ["indication", "适应症"],
  ["hospital", "医院"],
  ["last_purchase_time", "末次购药时间"],
  ["total_purchase_qty", "累计购药数量"],
  ["last_purchase_qty", "末次购药数量"],
  ["pharmacy", "药店"],
  ["executor", "执行人"],
  ["medication_status_raw", "用药状态"],
  ["irregularity_subtype", "不规范类型"],
  ["stop_reduce_reason", "停药/减量根本原因"], ["reason_bucket", "根本原因分类"],
  ["dosage_raw", "用法用量"],
  ["remarks", "备注"],
];

// 内存存储（数据不出本机）。records=全部记录；files=已加载文件清单（文件管理）；seq=自增编号。
const STORE = { records: [], files: [], seq: 0 };
let pendingFiles = [];          // 待「开始分析」的 File 列表
let SNAP_MODE = false;          // 是否为快照打开模式（只读）
let SNAP_SCOPE = null;          // 快照打开模式下的「数据范围」元信息（生成时写入，含是否按筛选收窄）
// 快照里没有原始底表（_cols 被剥掉），「抓取列」的列名与来源直接来自快照自带的这份定义
let SNAP_XCOLS = null;

const TAXONOMY = STATUS_TAXONOMY;
const SRC_LABEL = { routine: "日常随访", enrollment: "入组", overdue_purchase: "超期未购药", unknown: "未知" };
const STATUS_COLOR = { "规范用药": "#0f9d6b", "不规范用药": "#e03131", "脱落停药": "#e8590c", "联系失败": "#1c7ed6", "其他": "#868e96" };
const DETAIL = [["patient_name", "患者"], ["phone", "电话"], ["gender", "性别"], ["age", "年龄"],
  ["followup_time", "随访时间"], ["drug_product", "药品"], ["indication", "适应症"],
  ["hospital", "医院"],
  ["last_purchase_time", "末次购药时间"], ["total_purchase_qty", "累计购药数量"], ["last_purchase_qty", "末次购药数量"],
  ["pharmacy", "药店"], ["executor", "执行人"],
  ["medication_status_raw", "用药状态"],
  ["irregularity_subtype", "不规范类型"],
  ["stop_reduce_reason", "停药/减量根本原因"], ["reason_bucket", "根本原因分类"],
  ["dosage_raw", "用法用量"], ["remarks", "备注"]];

const state = { status: new Set(), subtype: null, drugs: new Set(), hospitals: new Set(),
  pharmacies: new Set(), executors: new Set(),
  reasons: new Set(), start: null, end: null,
  q: "", view: "detail", page: 1, pageSize: 50,
  // 列显隐：默认不收「药店 / 执行人 / 用法用量」三列（横向太长，且多数汇报用不到），
  // 需要时在「列显隐」里勾回来即可 —— 只是默认视图，数据本身和导出明细都不受影响。
  hiddenCols: new Set(["pharmacy", "executor", "dosage_raw"]),
  // 「抓取列」：从底表按「表 + 列序号」额外摘出来的列，选中项形如 { tkey, idx }。
  // 不用列名存状态：底表存在重名列（「患者购药的支付方式是？」重复 3 次），按名字会串列。
  extraCols: [],
  // 分析小结的「品种」选择：null = 用户尚未选择（卡片显示示例），Set = 用户已选（空集也算已选）
  reportDrugs: null,
  plainName: false, plainPhone: false };
let CURRENT = { summary: null, global: null };
let DATA = { rows: [], patients: [] };

const $ = s => document.querySelector(s);
const drop = $("#drop"), fileInput = $("#fileInput");

/* ============ 工具函数 ============ */
function esc(s) { return String(s == null ? "" : s).replace(/[&<>]/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;" }[c])); }
// 放进 HTML 属性值时必须连引号一起转义：底表列名/文件名里出现英文引号并不罕见
// （如 随访"最终".xlsx），esc() 不处理引号会把属性截断，勾选框的 data-tk 直接失效。
function attr(s) { return esc(s).replace(/"/g, "&quot;").replace(/'/g, "&#39;"); }
function fmtSize(n) {
  if (n < 1024) return n + " B";
  if (n < 1024 * 1024) return (n / 1024).toFixed(1) + " KB";
  return (n / 1024 / 1024).toFixed(2) + " MB";
}
function showLoading(txt) { $("#loadingTxt").textContent = txt || "正在处理…"; $("#loading").classList.remove("hidden"); }
function hideLoading() { $("#loading").classList.add("hidden"); }
function download(blob, name) {
  const a = document.createElement("a");
  a.href = URL.createObjectURL(blob);
  a.download = name;
  document.body.appendChild(a); a.click(); a.remove();
  URL.revokeObjectURL(a.href);
}
function cleanRec(r) {
  const c = Object.assign({}, r);
  delete c.source_file; delete c._file_id; delete c._file_label; delete c._row_id;
  delete c._tutorial;   // 教程注入的示例数据标记，不应写进快照
  // 「抓取列」：只把**已勾选**的列写进快照。底表动辄 150+ 列，全量落盘会让快照体积翻十倍；
  // _cols（整表列名清单）在快照里用不到 —— 列名随 snap.extraCols 一起存，打开后照它还原表头。
  delete c._cols;
  if (c._raw) {
    const sel = (state.extraCols || []).filter(x => x.tkey === r._tkey);
    if (sel.length) {
      const o = {};
      sel.forEach(x => { o[x.idx] = r._raw[x.idx] == null ? null : r._raw[x.idx]; });
      c._raw = o;
    } else delete c._raw;
  }
  return c;
}

/* ============ 本地数据层（移植自 app.py） ============ */
function _extract_date(s) {
  if (!s) return null;
  s = String(s).trim();
  if (s.length >= 10 && s[4] === "-" && s[7] === "-") return s.slice(0, 10);
  return null;
}
function _month(s) {
  const d = _extract_date(s);
  return d ? d.slice(0, 7) : null;
}
function countBy(arr, keyFn) {
  const m = {};
  for (const x of arr) { const k = keyFn(x); m[k] = (m[k] || 0) + 1; }
  return m;
}

/* ============ 「停药/减量根本原因」统计口径 ============ */
// 口径（用户确认）：只统计「任务状态＝已完成」的记录；并把误入原因列的正常用药描述
//（reason_bucket = 非停减…）从分子分母中剔除，避免污染占比。
const REASON_SKIP = "非停减（仍在用药／已购药）";
// 口径说明：界面脚注与「根本原因」栏导出的 Excel 脚注共用同一句，避免两处文案各自漂移
const REASON_META_NOTE = "仅统计任务状态为「已完成」的记录；「非停减（仍在用药／已购药）」类描述已剔除，不计入分子分母。";
function isDoneTask(r) { return /已完成/.test(String(r.task_status || "")); }
function isReasonCounted(r) {
  return isDoneTask(r) && r.reason_bucket && r.reason_bucket !== REASON_SKIP;
}
// 返回 { by_reason, meta }：meta 用于在卡片脚注里交代口径，便于核对
function reasonStats(records) {
  const done = records.filter(isDoneTask);
  const withReason = done.filter(r => r.reason_bucket);
  const counted = done.filter(r => r.reason_bucket && r.reason_bucket !== REASON_SKIP);
  return {
    by_reason: countBy(counted, r => r.reason_bucket),
    meta: {
      all: records.length,
      done: done.length,
      withReason: withReason.length,
      skipped: withReason.filter(r => r.reason_bucket === REASON_SKIP).length,
      counted: counted.length,
    },
  };
}
function build_summary(records) {
  const months = records.map(r => _month(r.followup_time)).filter(Boolean).sort();
  const by_month = {};
  for (const m of months) by_month[m] = (by_month[m] || 0) + 1;
  const days = records.map(r => _extract_date(r.followup_time)).filter(Boolean).sort();
  const by_day = {};
  for (const d of days) by_day[d] = (by_day[d] || 0) + 1;
  const rs = reasonStats(records);
  return {
    total: records.length,
    by_status: countBy(records, r => r.medication_status),
    by_subtype: countBy(records.filter(r => r.irregularity_subtype), r => r.irregularity_subtype),
    by_source: countBy(records, r => r.source_type),
    by_task_status: countBy(records, r => r.task_status || "未知"),
    by_drug: countBy(records, r => r.drug_product || "未知"),
    by_hospital: countBy(records, r => r.hospital || "未知"),
    by_pharmacy: countBy(records, r => r.pharmacy || "未知"),
    by_executor: countBy(records, r => r.executor || "未知"),
    by_reason: rs.by_reason,
    reason_meta: rs.meta,
    by_month,
    by_day,
    taxonomy: STATUS_TAXONOMY,
    subtypes: SUBTYPE_TAXONOMY,
  };
}
// kw: {status:[]|null, subtype, src, drug:[]|null, hospital:[]|null, pharmacy:[]|null, reason:[]|null, start, end, q}
function filter_records(records, kw) {
  let recs = records;
  const { status, subtype, src, drug, hospital, pharmacy, executor, reason, start, end, q } = kw;
  if (status && status.length) {
    const sset = new Set(status);
    recs = recs.filter(r => sset.has(r.medication_status));
  }
  if (subtype) recs = recs.filter(r => r.irregularity_subtype === subtype);
  if (src) recs = recs.filter(r => r.source_type === src);
  if (drug && drug.length) {
    const dset = new Set(drug);
    recs = recs.filter(r => dset.has(r.drug_product || "未知"));
  }
  if (hospital && hospital.length) {
    const hset = new Set(hospital);
    recs = recs.filter(r => hset.has(r.hospital || "未知"));
  }
  if (pharmacy && pharmacy.length) {
    const pset = new Set(pharmacy);
    recs = recs.filter(r => pset.has(r.pharmacy || "未知"));
  }
  if (executor && executor.length) {
    const eset = new Set(executor);
    recs = recs.filter(r => eset.has(r.executor || "未知"));
  }
  // 根本原因：口径同为「已完成任务」，与图表/脚注保持一致
  if (reason && reason.length) {
    const rset = new Set(reason);
    recs = recs.filter(r => isDoneTask(r) && rset.has(r.reason_bucket || ""));
  }
  if (q) {
    const ql = q.trim().toLowerCase();
    if (ql) {
      recs = recs.filter(r => {
        for (const f of ["patient_name", "phone", "pharmacy", "hospital", "drug_product"]) {
          const v = r[f];
          if (v && String(v).toLowerCase().includes(ql)) return true;
        }
        return false;
      });
    }
  }
  if (start || end) {
    const kept = [];
    for (const r of recs) {
      const d = _extract_date(r.followup_time);
      if (d == null) continue;
      if (start && d < start) continue;
      if (end && d > end) continue;
      kept.push(r);
    }
    recs = kept;
  }
  return recs;
}
// 分面统计：exclude 维度不参与过滤（使各筛选项互不遮蔽）
function _facet(records, kw, exclude) {
  const k = Object.assign({}, kw);
  if (exclude === "status") k.status = null;
  else if (exclude === "subtype") k.subtype = null;
  else if (exclude === "source") k.src = null;
  else if (exclude === "drug") k.drug = null;
  else if (exclude === "hospital") k.hospital = null;
  else if (exclude === "pharmacy") k.pharmacy = null;
  else if (exclude === "executor") k.executor = null;
  else if (exclude === "reason") k.reason = null;
  else if (exclude === "time") { k.start = null; k.end = null; }
  return filter_records(records, k);
}
function currentKw() {
  return {
    status: state.status.size ? [...state.status] : null,
    subtype: state.subtype || null,
    src: null,
    drug: state.drugs.size ? [...state.drugs] : null,
    hospital: state.hospitals.size ? [...state.hospitals] : null,
    pharmacy: state.pharmacies.size ? [...state.pharmacies] : null,
    executor: state.executors.size ? [...state.executors] : null,
    reason: state.reasons.size ? [...state.reasons] : null,
    start: state.start || null,
    end: state.end || null,
    q: state.q || null,
  };
}
// 镜像 /api/summary：总记录数按全部筛选，各维度按「除自身外」筛选（faceted）
function summaryLocal(kw) {
  const base = build_summary(_facet(STORE.records, kw));
  base.by_status = build_summary(_facet(STORE.records, kw, "status")).by_status;
  base.by_subtype = build_summary(_facet(STORE.records, kw, "subtype")).by_subtype;
  base.by_source = build_summary(_facet(STORE.records, kw, "source")).by_source;
  base.by_drug = build_summary(_facet(STORE.records, kw, "drug")).by_drug;
  base.by_hospital = build_summary(_facet(STORE.records, kw, "hospital")).by_hospital;
  base.by_pharmacy = build_summary(_facet(STORE.records, kw, "pharmacy")).by_pharmacy;
  base.by_executor = build_summary(_facet(STORE.records, kw, "executor")).by_executor;
  // 根本原因：排除自身筛选，使各分桶计数互相可见（与其它维度一致）
  const rf = build_summary(_facet(STORE.records, kw, "reason"));
  base.by_reason = rf.by_reason;
  base.reason_meta = rf.reason_meta;
  base.by_month = build_summary(_facet(STORE.records, kw, "time")).by_month;
  base.by_day = build_summary(_facet(STORE.records, kw, "time")).by_day;
  base.by_task_status = countBy(STORE.records, r => r.task_status || "未知");
  return base;
}
// 镜像 /api/patients：按 真实姓名+电话 分组；status/时间仅作「名单入选」门槛，不裁剪卡内记录
function patientsAgg(records, kw) {
  const status_sel = kw.status;
  const recs = filter_records(records, {
    status: null, subtype: kw.subtype, src: kw.src, drug: kw.drug,
    hospital: kw.hospital, pharmacy: kw.pharmacy,
    start: null, end: null, q: kw.q,
  });
  const start = kw.start, end = kw.end;
  const pn = state.plainName, pp = state.plainPhone;
  const groups = {};
  for (const r of recs) {
    const key = (r.patient_name || "") + "\u0000" + (r.phone || "");
    (groups[key] = groups[key] || []).push(r);
  }
  const out = [];
  for (const key in groups) {
    const rs = groups[key];
    const dates = rs.map(x => _extract_date(x.followup_time)).filter(Boolean);
    const latest = dates.length ? dates.reduce((a, b) => a > b ? a : b) : "";
    if (start || end) {
      if (!latest) continue;
      if (start && latest < start) continue;
      if (end && latest > end) continue;
    }
    if (status_sel && status_sel.length) {
      const sset = new Set(status_sel);
      if (!rs.some(r => sset.has(r.medication_status))) continue;
    }
    const name = rs[0].patient_name || "";
    const phone = rs[0].phone || "";
    const maskedName = pn ? name : (name.length >= 2 ? name[0] + "**" : (name ? "**" : "(未知)"));
    const digits = String(phone).replace(/\D/g, "");
    const maskedPhone = pp ? phone : (digits.length >= 7 ? digits.slice(0, 3) + "****" + digits.slice(-4) : phone);
    out.push({
      patient_name: maskedName,
      phone: maskedPhone,
      count: rs.length,
      by_status: countBy(rs, r => r.medication_status),
      latest,
      drugs: [...new Set(rs.map(x => x.drug_product).filter(Boolean))].sort(),
      records: rs.map(r => window.Pipeline.desensitize(r, pn, pp)),
    });
  }
  out.sort((a, b) => (b.count - a.count) || (a.patient_name < b.patient_name ? -1 : 1));
  return out;
}

/* ============ 渲染层（移植自 dashboard.html，移除 fetch） ============ */
function renderSummary(d) {
  const total = d.total;
  let html = `<div class="total"><div class="n">${total}</div><div class="l">总记录数</div></div>`;
  for (const s of TAXONOMY) {
    const n = (d.by_status && d.by_status[s]) || 0;
    const active = state.status.has(s) ? "active" : "";
    html += `<div class="card c-${s} ${active}" data-status="${s}" title="点击筛选「${s}」，再次点击取消">
      <span class="dot"></span><div class="n">${n}</div><div class="l">${s}</div><span class="cue">点选</span></div>`;
  }
  $("#summary").innerHTML = html;
  document.querySelectorAll(".card").forEach(c => {
    c.onclick = () => {
      const s = c.dataset.status;
      if (state.status.has(s)) state.status.delete(s); else state.status.add(s);
      if (!state.status.has("不规范用药")) state.subtype = null;
      state.page = 1;
      refresh();
    };
  });
  buildMs("drugMs", d.by_drug, state.drugs, "药品");
  buildMs("hospitalMs", d.by_hospital, state.hospitals, "医院");
  buildMs("pharmMs", d.by_pharmacy, state.pharmacies, "药店");
  buildMs("execMs", d.by_executor, state.executors, "执行人");
  // 导出脚注带上口径：根本原因这一栏的分子分母与其它维度不同，脱离界面后必须能自解释
  buildMs("reasonMs", d.by_reason, state.reasons, "根本原因", REASON_META_NOTE);
  renderSubtypeBar();
  updateFilterInfo();
}

function buildMs(msId, data, stateSet, label, note) {
  const entries = Object.entries(data || {});
  const list = $("#" + msId + "List");
  list.innerHTML = entries.map(([k, v]) =>
    `<label><input type="checkbox" value="${esc(k)}" ${stateSet.has(k) ? "checked" : ""}><span>${esc(k)}</span><span class="ms-cnt">${v}</span></label>`).join("");
  list.querySelectorAll("input").forEach(cb => {
    cb.onchange = () => { if (cb.checked) stateSet.add(cb.value); else stateSet.delete(cb.value); state.page = 1; refresh(); };
  });
  const panel = $("#" + msId + "Panel");
  let search = panel.querySelector(".ms-search");
  if (!search) {
    search = document.createElement("input");
    search.className = "ms-search";
    search.placeholder = "输入关键字检索…";
    list.parentNode.insertBefore(search, list);
  }
  const applyFilter = () => {
    const q = search.value.trim().toLowerCase();
    list.querySelectorAll("label").forEach(lb => {
      const k = lb.querySelector("input").value;
      const hit = !q || k.toLowerCase().includes(q) || stateSet.has(k);
      lb.style.display = hit ? "" : "none";
    });
  };
  search.oninput = applyFilter;
  applyFilter();
  panel.querySelectorAll(".ms-act").forEach(a => a.onclick = () => {
    const act = a.dataset.act;
    // 导出：数据源就是本面板渲染用的 data —— 界面显示多少、导出就是多少，口径天然一致。
    // 不受面板内检索框影响（检索只用于快速定位；让它改变导出结果会让人误判为「只有这几条」）。
    if (act === "export") { doFacetExport(label, data, note); return; }
    if (act === "all") entries.forEach(([k]) => stateSet.add(k)); else stateSet.clear();
    state.page = 1; refresh();
  });
  const n = stateSet.size, tot = entries.length;
  const txt = (n === 0 || n === tot) ? "全部" : (n + "项");
  $("#" + msId + "Btn").innerHTML = `${label}：${txt} <span class="ms-caret">▾</span>`;
  $("#" + msId + "Btn").classList.toggle("has-sel", n > 0 && n < tot);
  $("#" + msId + "Count").textContent = n === 0 ? "未选（=全部）" : ("已选 " + n + "/" + tot);
}

function renderGlobal(d) {
  if (!d) return;
  const stCards = TAXONOMY.map(s =>
    `<div class="g-card ${s}"><span class="g-num">${(d.by_status && d.by_status[s]) || 0}</span><span class="g-cap">${s}</span></div>`).join("");
  const tc = d.by_task_status || {};
  const done = tc["已完成"] || 0;
  const ignored = Object.entries(tc).filter(([k]) => k !== "已完成").reduce((a, [, v]) => a + v, 0);
  const taskCards =
    `<div class="g-card task done"><span class="g-num">${done}</span><span class="g-cap">已完成</span></div>` +
    `<div class="g-card task ignored"><span class="g-num">${ignored}</span><span class="g-cap">忽略或改期</span></div>`;
  // 「全量统计」这张卡的数字口径：普通页面 = 全部已加载数据（不随筛选变化）；
  // 快照 = 快照内那批数据（生成时已按筛选收窄），所以必须换一套说法，
  // 否则接收方会以为拿到的是全量 —— 与顶部「数据范围（非全量）」自相矛盾。
  let gHead;
  if (SNAP_MODE) {
    const filtered = !!(SNAP_SCOPE && SNAP_SCOPE.filtered);
    gHead = `<div class="g-head"><span class="g-title">本快照统计</span>`
      + `<span class="g-sub">共 ${d.total || 0} 条`
      + (filtered ? "（已按筛选条件收窄）" : "（未应用筛选）")
      + ` · 不随下方筛选变化</span></div>`;
  } else {
    gHead = `<div class="g-head"><span class="g-title">全量统计</span><span class="g-sub">基于全部上传数据 · 不随筛选变化</span></div>`;
  }
  $("#globalRow").innerHTML =
    gHead +
    `<div class="g-grid">${stCards}${taskCards}` +
    `<div class="g-card total"><span class="g-num">${d.total || 0}</span><span class="g-cap">合计</span></div>` +
    `</div>`;
}

function renderCharts(d) {
  $("#donutChart").innerHTML = donutChart(d.by_status || {});
  renderDrugChart(d);
  // 随访时间趋势：时间跨度 ≤ 31 天（约一个月）时按「天」画折线，否则按「月」
  const bd = d.by_day || {};
  const bm = d.by_month || {};
  const dates = Object.keys(bd).sort();
  let useDay = dates.length > 0;
  if (dates.length >= 2) {
    const span = +new Date(dates[dates.length - 1]) - +new Date(dates[0]);
    useDay = span <= 31 * 24 * 3600 * 1000;
  }
  $("#trendChart").innerHTML = lineChart(useDay ? bd : bm, useDay ? "day" : "month");
  bindTrendHover();
  renderReasonChart(d);
}

// 趋势图悬停：鼠标移入整张图时，自动吸附到最近的月份点并显示数量
function bindTrendHover() {
  const svg = document.querySelector("#trendChart svg");
  if (!svg) return;
  const raw = svg.getAttribute("data-series");
  if (!raw) return;
  let series;
  try { series = JSON.parse(raw); } catch (e) { return; }
  if (!series.length) return;
  const W = 360, H = 140, P = 28;
  const overlay = svg.querySelector(".trend-overlay");
  const hover = svg.querySelector(".trend-hover");
  if (!overlay || !hover) return;
  const line = hover.querySelector(".th-line");
  const dot = hover.querySelector(".th-dot");
  const bg = hover.querySelector(".th-bg");
  const txt = hover.querySelector(".th-txt");

  overlay.addEventListener("mousemove", e => {
    const rect = svg.getBoundingClientRect();
    if (!rect.width) return;
    const scaleX = W / rect.width;          // 客户端 px -> viewBox 坐标
    const mx = (e.clientX - rect.left) * scaleX;
    let best = 0, bd = Infinity;
    series.forEach((p, i) => { const dd = Math.abs(p.x - mx); if (dd < bd) { bd = dd; best = i; } });
    const p = series[best];
    hover.style.display = "";
    line.setAttribute("x1", p.x);
    line.setAttribute("x2", p.x);
    dot.setAttribute("cx", p.x);
    dot.setAttribute("cy", p.y);
    const ty = Math.max(8, Math.min(p.y - 11, H - P));
    const bx = Math.max(32, Math.min(p.x, W - 32));
    bg.setAttribute("x", bx - 32);
    bg.setAttribute("y", ty - 14);
    txt.setAttribute("x", bx);
    txt.setAttribute("y", ty - 2);
    txt.textContent = `${p.k}：${p.v} 条`;
  });
  overlay.addEventListener("mouseleave", () => { hover.style.display = "none"; });
}
function donutChart(data) {
  const entries = TAXONOMY.map(s => [s, data[s] || 0]).filter(([, v]) => v > 0);
  const total = entries.reduce((a, [, v]) => a + v, 0);
  if (!total) return '<div class="chart-empty">暂无数据</div>';
  const cx = 70, cy = 70, r = 54, ir = 31;
  let angle = -Math.PI / 2, paths = "";
  entries.forEach(([k, v]) => {
    const frac = v / total, a2 = angle + frac * 2 * Math.PI, large = frac > 0.5 ? 1 : 0;
    const x1 = cx + r * Math.cos(angle), y1 = cy + r * Math.sin(angle);
    const x2 = cx + r * Math.cos(a2), y2 = cy + r * Math.sin(a2);
    const x3 = cx + ir * Math.cos(a2), y3 = cy + ir * Math.sin(a2);
    const x4 = cx + ir * Math.cos(angle), y4 = cy + ir * Math.sin(angle);
    paths += `<path d="M${x1.toFixed(1)},${y1.toFixed(1)} A${r},${r} 0 ${large} 1 ${x2.toFixed(1)},${y2.toFixed(1)} L${x3.toFixed(1)},${y3.toFixed(1)} A${ir},${ir} 0 ${large} 0 ${x4.toFixed(1)},${y4.toFixed(1)} Z" fill="${STATUS_COLOR[k]}"><title>${k} ${v}</title></path>`;
    angle = a2;
  });
  const legend = entries.map(([k, v]) =>
    `<div class="lg-item"><span class="lg-dot" style="background:${STATUS_COLOR[k]}"></span>${k} ${v}</div>`).join("");
  return `<div class="donut-flex"><svg viewBox="0 0 140 140" width="118" height="118">${paths}<text x="70" y="76" text-anchor="middle" font-size="19" font-weight="700" fill="#1f2937">${total}</text></svg><div class="lg">${legend}</div></div>`;
}
// 药品记录数：呈现**全部**药品（不止 Top5），纵向滚动；点击条形即按该药品筛选（再点取消）。
// 卡片尺寸保持不变——滚动区内高由 CSS #drugChart{max-height} 固定为原 Top5 的高度。
function barChart(data) {
  const entries = Object.entries(data || {}).sort((a, b) => b[1] - a[1]);
  if (!entries.length) return '<div class="chart-empty">暂无数据</div>';
  const max = Math.max(...entries.map(e => e[1]));
  const rows = entries.map(([k, v]) => {
    const w = Math.max(2, Math.round(v / max * 100));
    const lbl = k.length > 8 ? k.slice(0, 8) + "…" : k;
    const active = state.drugs.has(k) ? " active" : "";
    return `<div class="bar-row clickable${active}" data-drug="${esc(k)}" title="${esc(k)}：${v} 条 · 点击筛选，再次点击取消">
      <span class="bar-label">${esc(lbl)}</span>
      <span class="bar-track"><span class="bar-fill" style="width:${w}%"></span></span>
      <span class="bar-val">${v}</span></div>`;
  }).join("");
  return `<div class="bars bars-scroll">${rows}</div>`;
}
function renderDrugChart(d) {
  const el = $("#drugChart");
  if (!el) return;
  // 重渲染后保持滚动位置：否则点选列表深处的药品会把列表弹回顶部
  const keepTop = el.scrollTop;
  el.innerHTML = barChart(d.by_drug || {});
  el.scrollTop = keepTop;
  el.querySelectorAll(".bar-row.clickable").forEach(row => {
    row.onclick = () => {
      const k = row.dataset.drug;
      if (state.drugs.has(k)) state.drugs.delete(k); else state.drugs.add(k);
      state.page = 1;
      refresh();
    };
  });
}

// 「停药/减量根本原因」分布：横向条形图，点击条形即加入/取消筛选（下钻）
// 排版：两列（按名次自上而下、先填左列）；标签用短名（全名放 title 悬停提示）；
// 桶很多时由 #reasonChart 的 max-height 出滚动条。
function reasonBarChart(byReason) {
  const entries = Object.entries(byReason || {}).sort((a, b) => b[1] - a[1]);
  if (!entries.length) return '<div class="chart-empty">当前筛选下暂无「已完成任务」的根本原因数据</div>';
  const SHORT = M.REASON_BUCKET_SHORT || {};
  const max = Math.max(...entries.map(e => e[1]));
  const total = entries.reduce((a, [, v]) => a + v, 0);
  const rows = Math.ceil(entries.length / 2);
  const body = entries.map(([k, v]) => {
    const w = Math.max(2, Math.round(v / max * 100));
    const pct = (v / total * 100).toFixed(1);
    const active = state.reasons.has(k) ? " active" : "";
    const label = SHORT[k] || k;
    return `<div class="bar-row clickable${active}" data-reason="${esc(k)}" title="${esc(k)}：${v} 条（${pct}%）· 点击筛选，再次点击取消">
      <span class="bar-label">${esc(label)}</span>
      <span class="bar-track"><span class="bar-fill" style="width:${w}%"></span></span>
      <span class="bar-val">${v}</span>
      <span class="bar-pct">${pct}%</span></div>`;
  }).join("");
  return `<div class="bars bars-lg" style="grid-template-rows:repeat(${rows},auto)">${body}</div>`;
}
function renderReasonChart(d) {
  const el = $("#reasonChart");
  if (!el) return;
  el.innerHTML = reasonBarChart(d.by_reason);
  const m = d.reason_meta || {};
  const sub = $("#reasonSub");
  if (sub) {
    sub.textContent = m.counted
      ? `已完成 ${m.done} 条 · 有原因 ${m.counted} 条 · 点击条形下钻`
      : "基于当前筛选 · 暂无「已完成任务」的停减量原因";
  }
  const foot = $("#reasonFoot");
  if (foot) {
    const bits = [`记录数口径`, `筛选 ${m.all || 0}`, `已完成 ${m.done || 0}`, `有原因 ${m.withReason || 0}`];
    if (m.skipped) bits.push(`剔除非停减 ${m.skipped}`);
    const pending = (m.withReason || 0) - (m.counted || 0) - (m.skipped || 0);
    if (pending > 0) bits.push(`未计入未完成 ${pending}`);
    foot.textContent = bits.join(" · ");
    foot.title = REASON_META_NOTE;
  }
  el.querySelectorAll(".bar-row.clickable").forEach(row => {
    row.onclick = () => {
      const k = row.dataset.reason;
      if (state.reasons.has(k)) state.reasons.delete(k); else state.reasons.add(k);
      state.page = 1;
      refresh();
    };
  });
}
function lineChart(data, unit) {
  const entries = Object.entries(data);
  if (!entries.length) return '<div class="chart-empty">暂无数据</div>';
  const W = 360, H = 140, P = 28, PT = 12;
  const max = Math.max(...entries.map(e => e[1]), 1);
  const n = entries.length;
  const X = i => n === 1 ? W / 2 : P + i * (W - 2 * P) / (n - 1);
  const Y = v => H - P - (v / max) * (H - 2 * P - PT);
  const pts = entries.map(([, v], i) => `${X(i).toFixed(1)},${Y(v).toFixed(1)}`).join(" ");
  const dots = entries.map(([k, v], i) =>
    `<circle cx="${X(i).toFixed(1)}" cy="${Y(v).toFixed(1)}" r="3" fill="#3b5bdb"></circle>`).join("");
  // 横坐标标签：按月显示「YY-MM」，按天显示「MM-DD」
  const fmt = k => unit === "day" ? k.slice(5) : k.slice(2);
  const step = Math.ceil(n / 8);
  const labels = entries.map(([k], i) =>
    (i % step === 0 || i === n - 1) ? `<text x="${X(i).toFixed(1)}" y="${H - 8}" font-size="9" text-anchor="middle" fill="#868e96">${esc(fmt(k))}</text>` : "").join("");
  // 基线
  const baseline = `<line x1="${P}" y1="${H - P}" x2="${W - P}" y2="${H - P}" stroke="#e9ecef" stroke-width="1"/>`;
  // 预计算每个点的 viewBox 坐标，供悬停吸附使用
  const series = entries.map(([k, v], i) => ({ x: +X(i).toFixed(1), y: +Y(v).toFixed(1), k, v }));
  const hover = `<g class="trend-hover" style="display:none">
      <line class="th-line" x1="0" y1="${PT}" x2="0" y2="${H - P}" stroke="#adb5bd" stroke-dasharray="3 2" stroke-width="1"/>
      <circle class="th-dot" r="4.5" fill="#fff" stroke="#3b5bdb" stroke-width="2"/>
      <rect class="th-bg" x="0" y="0" width="64" height="16" rx="3" fill="#212529" opacity="0.92"/>
      <text class="th-txt" text-anchor="middle" font-size="10" fill="#fff"></text>
    </g>`;
  const overlay = `<rect class="trend-overlay" x="0" y="0" width="${W}" height="${H}" fill="transparent" style="cursor:crosshair"/>`;
  return `<svg viewBox="0 0 ${W} ${H}" width="100%" height="140" data-series='${JSON.stringify(series)}' style="overflow:visible">`
    + baseline + `<polyline points="${pts}" fill="none" stroke="#3b5bdb" stroke-width="2"/>` + dots + labels
    + hover + overlay + `</svg>`;
}

function renderSubtypeBar() {
  const bar = $("#subtypeBar");
  if (!state.status.has("不规范用药")) { bar.classList.add("hidden"); return; }
  const counts = (CURRENT.summary && CURRENT.summary.by_subtype) || {};
  let html = "";
  (CURRENT.summary.subtypes || []).forEach(k => {
    const n = counts[k] || 0;
    if (!n) return;
    const act = state.subtype === k ? "active" : "";
    html += `<span class="chip ${act}" data-sub="${k}">${k} (${n})</span>`;
  });
  $("#subtypeChips").innerHTML = html;
  bar.classList.remove("hidden");
  document.querySelectorAll("#subtypeChips .chip").forEach(c => c.onclick = () => {
    const k = c.dataset.sub; state.subtype = (state.subtype === k) ? null : k; state.page = 1; refresh();
  });
}

function updateFilterInfo() {
  const parts = [];
  if (state.q) parts.push("搜索=" + state.q);
  if (state.status.size) parts.push("用药状态=" + [...state.status].join("/"));
  if (state.subtype) parts.push("下钻=" + state.subtype);
  if (state.drugs.size) parts.push("药品=" + state.drugs.size + "项");
  if (state.hospitals.size) parts.push("医院=" + state.hospitals.size + "项");
  if (state.pharmacies.size) parts.push("药店=" + state.pharmacies.size + "项");
  if (state.executors.size) parts.push("执行人=" + state.executors.size + "项");
  if (state.reasons.size) parts.push("根本原因=" + state.reasons.size + "项");
  if (state.start || state.end) parts.push("时间=" + ((state.start || "…") + "~" + (state.end || "…")));
  $("#filterInfo").textContent = parts.length ? ("筛选：" + parts.join(" · ")) : "";
}

/* ============ 分析小结（文字版，可一键复制） ============ */
// 数据范围 = 当前筛选结果，与「导出明细」「下载快照」共用同一套 filter_records，口径完全一致。
// 每个品种自成一段，段内给出用药状态各态条数（规范/不规范/脱落/联系失败/其他），
// 并追加两条细分：本品种「不规范用药」的类型分布、本品种「脱落停药」的根本原因分布。
// · 不规范类型：与段首「不规范用药 N 条」同口径（全量，不按任务状态过滤——状态本身已由结构化列判定）；
// · 脱落原因：与「停药／减量根本原因」卡片同口径（仅统计任务状态＝已完成，且剔除误入原因列的非停减描述）。
// 首行按「任务状态」拆分（已完成 + 其余状态各自单列，如忽略 / 已改期 / 待执行），**恒为当前筛选全量**，作为整体背景；
// 品种段落只写「用户勾选的品种」——一次导入几十个品种时，全量铺开会把卡片撑到几千像素。
// 未勾选品种时显示「XX品种」的格式示例（复制按钮同时禁用，避免把示例文字当数据外发）。
const REPORT = { text: "", demo: false, demoHint: "", demoText: "" };
const REPORT_DEMO_HINT = "（示例）下面是格式演示。勾选品种后，这里会换成你当前数据的真实小结。";
// 用户选过品种、但当前筛选把它们全筛没了：说明原因，别让人以为选择丢了
const REPORT_DEMO_STALE_HINT = "（示例）已选品种在当前筛选下没有记录。下面是格式演示；放宽筛选条件后，选中的品种会自动回来。";
const REPORT_DEMO_RANGE = { start: "2026-09-01", end: "2026-09-30" };

// "2026-09-01" -> "2026.9.1"（正文里的日期按人读习惯去掉前导零）
function fmtDotDate(d) {
  const m = /^(\d{4})-(\d{1,2})-(\d{1,2})/.exec(String(d || ""));
  return m ? (+m[1]) + "." + (+m[2]) + "." + (+m[3]) : "";
}
// 时间范围：优先用筛选栏的起止；缺一端时用数据实际边界补齐；完全无时间信息则返回空串
function reportRange(recs, kw) {
  const ds = recs.map(r => _extract_date(r.followup_time)).filter(Boolean).sort();
  const lo = kw.start || ds[0] || "";
  const hi = kw.end || ds[ds.length - 1] || "";
  if (!lo && !hi) return "";
  return fmtDotDate(lo || hi) + "-" + fmtDotDate(hi || lo);
}
// 单个品种段落
function reportDrugBlock(drug, recs) {
  const st = countBy(recs, r => r.medication_status);
  const lines = [
    "▍" + drug,
    "共随访 " + recs.length + " 条，"
      + TAXONOMY.map(s => s + " " + (st[s] || 0) + " 条").join("，") + "。",
  ];
  // 「不规范用药」的类型分布：写法与下面脱落原因保持一致——全标注时直接列，
  // 有缺口时交代分母，一条类型都没标时如实说明，读者不会以为统计漏了。
  const irr = recs.filter(r => r.medication_status === "不规范用药");
  if (irr.length) {
    const tagged = irr.filter(r => r.irregularity_subtype);
    const bt = Object.entries(countBy(tagged, r => r.irregularity_subtype))
      .sort((a, b) => b[1] - a[1]);
    const pairI = ([k, v]) => k + " " + v + " 条";
    if (!bt.length) {
      lines.push("其中不规范用药 " + irr.length + " 条，均未标注类型。");
    } else if (tagged.length === irr.length) {
      lines.push("其中不规范用药类型：" + bt.map(pairI).join("，") + "。");
    } else {
      lines.push("其中不规范用药 " + irr.length + " 条的类型（已标注 " + tagged.length + " 条）："
        + bt.map(pairI).join("，") + "。");
    }
  }
  const drop = recs.filter(r => r.medication_status === "脱落停药");
  if (drop.length) {
    const counted = drop.filter(isReasonCounted);
    const br = Object.entries(countBy(counted, r => r.reason_bucket))
      .filter(([k]) => k)
      .sort((a, b) => b[1] - a[1]);
    const pair = ([k, v]) => k + " " + v + " 条";
    if (!br.length) {
      lines.push("其中脱落停药 " + drop.length + " 条，均未采集到原因。");
    } else if (counted.length === drop.length) {
      // 最常见的情形：脱落条数与已采集原因的条数相等，不必重复交代数量
      lines.push("其中脱落停药原因：" + br.map(pair).join("，") + "。");
    } else {
      // 有缺口时明确写出分母，避免读者以为原因条数对不上是漏统计
      lines.push("其中脱落停药 " + drop.length + " 条的原因（已采集到 " + counted.length + " 条）："
        + br.map(pair).join("，") + "。");
    }
  }
  return lines.join("\n");
}

// —— 品种选择（小结卡片右上角的多选） ——
// 当前筛选结果里出现的品种，按条数降序（同数量按名称），与正文的品种顺序一致
function reportDrugsOf(recs) {
  const g = {};
  for (const r of recs) { const k = r.drug_product || "未知品种"; (g[k] = g[k] || []).push(r); }
  return Object.entries(g)
    .sort((a, b) => b[1].length - a[1].length || String(a[0]).localeCompare(String(b[0]), "zh"))
    .map(([k]) => k);
}
// 本次渲染实际生效的品种选择，返回 { avail, sel, stale }。
// · state.reportDrugs === null 表示用户从未动过这个控件：此时若结果里只剩一个品种就自动选中它，
//   省掉「唯一品种还要手点一次」；用户主动清空后（空 Set）不再自动选中，行为保持可预期。
// · 选择集本身**不随筛选增删**（不做隐式清理）：它是用户"要汇报这几个品种"的意图声明，
//   筛选把某个品种暂时筛没了不该悄悄丢掉它；正文只写「选中 ∩ 当前结果」。
//   一个都不剩时 stale=true —— 卡片切回示例并说明原因，放宽筛选后选择自动回来。
function reportSelection(recs) {
  const avail = reportDrugsOf(recs);
  if (state.reportDrugs === null && avail.length === 1) state.reportDrugs = new Set(avail);
  const sel = state.reportDrugs ? avail.filter(k => state.reportDrugs.has(k)) : [];
  const stale = !sel.length && !!state.reportDrugs && state.reportDrugs.size > 0;
  return { avail, sel, stale };
}
// 示例正文故意用**真实的格式化函数**拼出来（而不是手写死文本）：
// 段格式、状态顺序、原因措辞以后演进时，示例会自动跟着变，不会变成"照着旧版排的假样子"。
function reportDemoRecs() {
  const mk = (drug, status, n, reason, task, sub) => Array.from({ length: n }, () => ({
    drug_product: drug, medication_status: status, task_status: task || "已完成",
    reason_bucket: reason || "", irregularity_subtype: sub || null,
    followup_time: "2026-09-10 10:00",
  }));
  const A = "XX品种A", B = "XX品种B";
  return [
    // A 共 40 条：规范 26 / 不规范 8 / 脱落 4 / 联系失败 1 / 其他 1
    ...mk(A, "规范用药", 22), ...mk(A, "规范用药", 4, "", "待执行"),
    ...mk(A, "不规范用药", 3, "", "已完成", "延迟/未按时用药"),
    ...mk(A, "不规范用药", 2, "", "已完成", "自行减量"),
    ...mk(A, "不规范用药", 2, "", "已完成", "医嘱减量"),
    ...mk(A, "不规范用药", 1, "", "已完成", "其他不规范"),
    ...mk(A, "联系失败", 1), ...mk(A, "其他", 1),
    ...mk(A, "脱落停药", 2, "疾病稳定／疗程结束"),
    ...mk(A, "脱落停药", 1, "医嘱调整（停药／减量／推迟）"),
    ...mk(A, "脱落停药", 1, "经济／费用"),
    // B 共 20 条：规范 15 / 不规范 3 / 脱落 1 / 联系失败 1
    ...mk(B, "规范用药", 10), ...mk(B, "规范用药", 5, "", "待执行"),
    ...mk(B, "不规范用药", 2, "", "已完成", "延迟/未按时用药"),
    ...mk(B, "不规范用药", 1, "", "已完成", "自行减量"),
    ...mk(B, "联系失败", 1),
    ...mk(B, "脱落停药", 1, "疾病稳定／疗程结束"),
  ];
}
function reportDemoText(hint) {
  return (hint || REPORT_DEMO_HINT) + "\n\n" + reportText(reportDemoRecs(), REPORT_DEMO_RANGE, null);
}
function reportText(recs, kw, sel) {
  const total = recs.length;
  const done = recs.filter(isDoneTask).length;
  const range = reportRange(recs, kw);
  // 未完成的任务按**真实状态**分列（忽略 / 已改期 / 待执行…），不再笼统写成「脱落/改期」：
  // 底表里「忽略」既不等于脱落也不等于改期，混写会让人把没做的任务读成脱落
  //（达州 10.23 实测：已完成 350 / 忽略 31 / 已改期 42，旧文案把 73 条全写成「脱落/改期」）。
  // 状态取值按条数降序，同数量按名称稳定排序；空值单列「未填写」。
  const pending = Object.entries(countBy(
    recs.filter(r => !isDoneTask(r)),
    r => String(r.task_status || "").trim() || "未填写"
  )).sort((a, b) => b[1] - a[1] || String(a[0]).localeCompare(String(b[0]), "zh"));
  const head = (range ? "【" + range + "】期间，" : "")
    + "共计随访 " + total + " 条，其中已完成 " + done + " 条"
    + (pending.length ? "，" + pending.map(([k, v]) => k + " " + v + " 条").join("，") : "")
    + "。";
  // 品种顺序：条数由多到少（同数量按名称稳定排序），便于横向对照
  const groups = {};
  for (const r of recs) {
    const k = r.drug_product || "未知品种";
    (groups[k] = groups[k] || []).push(r);
  }
  // sel 为 null 时不筛品种（=全部），保持既有调用语义
  const want = sel == null ? null : new Set(sel);
  const blocks = Object.entries(groups)
    .sort((a, b) => b[1].length - a[1].length || String(a[0]).localeCompare(String(b[0]), "zh"))
    .filter(([d]) => want === null || want.has(d))
    .map(([d, rs]) => reportDrugBlock(d, rs));
  return [head].concat(blocks).join("\n\n");
}
/* ---- 小结正文限高（约「首行 + 2 个品种段」的高度，超出滚动） ----
   用实测高度而不是写死像素：品种段行数随「原因分布」长短在 1~4 行之间变化，
   写死会出现「露出半个第 3 段」或「只装得下 1 个品种」两种都不好看的结果。
   布局不可用时（jsdom / 元素不可见）测不出高度 → 返回 0，保留 CSS 里的兜底 max-height。 */
const RC_BLOCKS_SHOWN = 2;
function measureTextOffsetTop(root, offset) {
  if (!root || offset <= 0) return 0;
  // 无布局环境（jsdom 的 Range 就没有 getClientRects）会直接抛错 —— 一律当"测不出"处理，
  // 由 clampReportBody 回落到 CSS 里的兜底 max-height，而不是把 refresh() 整条链带崩。
  try {
    const walker = document.createTreeWalker(root, 4 /* SHOW_TEXT */);
    let acc = 0, node;
    while ((node = walker.nextNode())) {
      const len = node.nodeValue.length;
      if (acc + len >= offset) {
        const r = document.createRange();
        r.setStart(root, 0);
        r.setEnd(node, Math.max(1, offset - acc));
        const rects = r.getClientRects();
        if (!rects || !rects.length) return 0;
        return Math.ceil(rects[rects.length - 1].bottom - root.getBoundingClientRect().top);
      }
      acc += len;
    }
  } catch (e) { return 0; }
  return 0;
}
function clampReportBody(body) {
  if (!body) return;
  const paras = (body.textContent || "").split("\n\n");
  // 段落本来就少（首行 + ≤2 段）→ 完全展开，不留滚动条
  if (paras.length <= RC_BLOCKS_SHOWN + 1) { body.style.maxHeight = "none"; return; }
  const off = paras.slice(0, RC_BLOCKS_SHOWN + 1).join("\n\n").length;
  const h = measureTextOffsetTop(body, off);
  body.style.maxHeight = h > 0 ? h + "px" : "";   // 测不出就交回 CSS 兜底
}
// 窗口尺寸变化会改变折行数（进而改变「两段」的真实高度），去抖后重算
let _rcClampTimer = 0;
window.addEventListener("resize", () => {
  clearTimeout(_rcClampTimer);
  _rcClampTimer = setTimeout(() => clampReportBody($("#reportBody")), 150);
});

function renderReport(recs, kw) {
  const body = $("#reportBody");
  if (!body) return;
  const btn = $("#reportCopyBtn");
  const { avail, sel, stale } = reportSelection(recs);
  const noData = !recs.length;
  const demo = !noData && !sel.length;          // 未选品种（或所选品种在当前筛选下都没数据）→ 显示示例
  const hint = stale ? REPORT_DEMO_STALE_HINT : REPORT_DEMO_HINT;
  REPORT.text = (noData || demo) ? "" : reportText(recs, kw, sel);
  REPORT.demo = demo;
  REPORT.demoHint = demo ? hint : "";
  REPORT.demoText = demo ? reportDemoText(hint) : "";
  if (noData) {
    body.textContent = "当前筛选条件下没有记录，无法生成小结。";
  } else if (demo) {
    // 提示行单独着色（正文其余部分是灰的），一眼能看出"这不是我的数据"
    body.innerHTML = '<span class="rc-demo-hint">' + esc(hint) + "</span>"
      + esc(REPORT.demoText.slice(hint.length));
  } else {
    body.textContent = REPORT.text;
  }
  body.classList.toggle("is-empty", noData);
  body.classList.toggle("is-demo", demo);
  clampReportBody(body);
  if (btn) {
    btn.disabled = noData || demo;
    btn.title = stale ? "已选品种在当前筛选下没有记录，请放宽筛选条件或改选品种，再复制"
      : demo ? "请先在上面选择品种，再复制真实小结（示例文字不可复制）"
        : "复制这段小结文字，可直接粘贴到汇报材料或聊天窗口";
    btn.classList.remove("done");
    btn.textContent = "一键复制";
  }
  buildReportMs(avail, countBy(recs, r => r.drug_product || "未知品种"), sel);
  const scope = $("#reportScope");
  if (scope) {
    const filtered = scopeLines(kw).length > 0;
    const base = (filtered ? "基于当前筛选 · " : "基于全部数据 · ") + recs.length + " 条";
    scope.textContent = noData ? base
      : demo ? (stale ? "示例 · 所选品种在当前筛选下无记录" : "示例 · 未选择品种")
        : (sel.length === avail.length ? "全部 " + avail.length + " 个品种" : "已选 " + sel.length + "/" + avail.length + " 个品种")
          + " · " + base;
    scope.classList.toggle("filtered", filtered && !demo && !noData);
    scope.classList.toggle("demo", demo);
  }
}
// 小结的品种多选：沿用筛选栏多选面板的视觉，但语义不同——
// 筛选项的「未选」＝全部；这里的「未选」＝显示示例，所以按钮/计数文案单独写一套。
function buildReportMs(avail, counts, sel) {
  const list = $("#reportMsList"), btn = $("#reportMsBtn"), cnt = $("#reportMsCount"), panel = $("#reportMsPanel");
  if (!list || !btn) return;
  const selSet = new Set(sel);
  list.innerHTML = avail.map(k =>
    `<label><input type="checkbox" value="${esc(k)}" ${selSet.has(k) ? "checked" : ""}>`
    + `<span>${esc(k)}</span><span class="ms-cnt">${counts[k] || 0}</span></label>`).join("");
  list.querySelectorAll("input").forEach(cb => {
    cb.onchange = () => {
      // 首次操作时先把「自动选中」的既有结果固化下来，之后完全由用户决定（可清空到示例）
      if (state.reportDrugs === null) state.reportDrugs = new Set(sel);
      if (cb.checked) state.reportDrugs.add(cb.value); else state.reportDrugs.delete(cb.value);
      refresh();
    };
  });
  let search = panel ? panel.querySelector(".ms-search") : null;
  if (panel && !search) {
    search = document.createElement("input");
    search.className = "ms-search";
    search.placeholder = "输入关键字检索…";
    list.parentNode.insertBefore(search, list);
  }
  if (search) {
    search.oninput = () => {
      const q = search.value.trim().toLowerCase();
      list.querySelectorAll("label").forEach(lb => {
        const k = lb.querySelector("input").value;
        lb.style.display = (!q || k.toLowerCase().includes(q) || selSet.has(k)) ? "" : "none";
      });
    };
    search.oninput();
  }
  if (panel) panel.querySelectorAll(".ms-act").forEach(a => a.onclick = () => {
    // 从「当前生效选择」出发，避免把自动选中的那个品种漏掉
    state.reportDrugs = a.dataset.act === "all" ? new Set(avail) : new Set();
    refresh();
  });
  const n = sel.length, tot = avail.length;
  btn.innerHTML = `品种小结：${(!tot || !n) ? "请选择" : (n === tot ? "全部 " + tot + " 个" : "已选 " + n + "/" + tot)} <span class="ms-caret">▾</span>`;
  btn.classList.toggle("has-sel", n > 0 && n < tot);
  btn.disabled = !tot;
  btn.title = tot ? "小结正文只写选中的品种（可多选）；首行恒为当前筛选全量"
    : "当前筛选下没有品种";
  if (cnt) cnt.textContent = !tot ? "无可选品种" : (n === 0 ? "未选（显示示例）" : "已选 " + n + "/" + tot);
}
// 复制到剪贴板：优先 Clipboard API；file:// 或旧内核下回退到临时 textarea + execCommand
function copyToClipboard(text) {
  const fallback = () => {
    try {
      const ta = document.createElement("textarea");
      ta.value = text;
      ta.setAttribute("readonly", "");
      ta.style.position = "fixed";
      ta.style.left = "-9999px";
      document.body.appendChild(ta);
      ta.select();
      const ok = document.execCommand && document.execCommand("copy");
      document.body.removeChild(ta);
      return !!ok;
    } catch (_) { return false; }
  };
  if (navigator.clipboard && navigator.clipboard.writeText) {
    return navigator.clipboard.writeText(text).then(() => true, fallback);
  }
  return Promise.resolve(fallback());
}
function bindReportCopy() {
  const btn = $("#reportCopyBtn");
  if (!btn) return;
  let timer = 0;
  btn.onclick = async () => {
    if (!REPORT.text) return;
    const ok = await copyToClipboard(REPORT.text);
    if (!ok) { alert("复制失败：浏览器拒绝了剪贴板访问，请手动选中文字复制。"); return; }
    btn.classList.add("done");
    btn.textContent = "已复制 ✓";
    clearTimeout(timer);
    timer = setTimeout(() => { btn.classList.remove("done"); btn.textContent = "一键复制"; }, 1600);
  };
}

// 文件管理
function renderFiles(files) {
  // 快照里「已加载文件」整条被摘除，这里做空值保护（同类空值问题曾让快照页初始化中途抛错）
  const chips = $("#fileChips");
  if (chips) chips.innerHTML = (files || []).map(f =>
    `<span class="file-chip">${esc(f.label)} (${f.count})<span class="fx" data-fid="${f.id}" title="删除该文件">×</span></span>`).join("");
  document.querySelectorAll(".file-chip .fx").forEach(x => x.onclick = () => {
    if (!confirm("确定删除该文件的全部记录？")) return;
    const fid = x.dataset.fid;
    STORE.records = STORE.records.filter(r => r._file_id !== fid);
    STORE.files = STORE.files.filter(f => f.id !== fid);
    pruneExtraCols();   // 该文件的「抓取列」选择随数据一起消失
    XCOL_STAT.clear();
    CURRENT.global = build_summary(STORE.records);
    renderGlobal(CURRENT.global);
    renderFiles(STORE.files);
    state.page = 1;
    refresh();
  });
}

const visibleCols = () => DETAIL.filter(([key]) => !state.hiddenCols.has(key));

/* ============ 「抓取列」：按文件/工作表分组，从底表额外摘列 ============ */
// 底表的全部列名由解析层挂在记录上（_cols / _tkey / _raw），这里只做聚合与取值。
// 选中状态存 { tkey, idx } —— 跨文件同名、同文件内重名列都不会互相串（重名在底表里是常态）。
function extraTables() {
  const seen = new Map();
  for (const r of STORE.records) {
    const tk = r._tkey;
    if (!tk || !r._cols || seen.has(tk)) continue;
    seen.set(tk, {
      tkey: tk,
      fileLabel: r._file_label || r.source_file || "",
      sheet: tk.slice(String(r.source_file || "").length + 2),
      cols: r._cols,
    });
  }
  return [...seen.values()];
}
// 列位置 → Excel 列字母（0-based：0→A、25→Z、26→AA、154→EY）。
// 用字母而不是「第 N 列」：用户在 Excel 里看到的就是列标，能直接对上号。
// 注意不能用 A1 地址的 fromCharCode(65+n) 简化写法 —— 超过 26 列（底表动辄 150+ 列）必须进位。
function colLetter(idx) {
  let n = Number(idx) + 1, s = "";
  if (!(n >= 1)) return "";
  while (n > 0) {
    const r = (n - 1) % 26;
    s = String.fromCharCode(65 + r) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}
function extraColName(cols, idx) {
  const raw = cols ? cols[idx] : null;
  const n = String(raw == null ? "" : raw).trim();
  return n || "col_" + idx;
}
// 同表内重名时给后出现的加「#列字母」，否则表头会出现两列一模一样的名字
function extraColLabel(cols, idx) {
  const name = extraColName(cols, idx);
  let dup = 0;
  for (let i = 0; i <= idx; i++) if (extraColName(cols, i) === name) dup++;
  return dup > 1 ? name + " #" + colLetter(idx) : name;
}
// 文件被删/清空后，选中项里指向已不存在表的那些要丢掉，否则表头会挂一列永远空白的列
function pruneExtraCols() {
  const alive = new Set(extraTables().map(t => t.tkey));
  state.extraCols = state.extraCols.filter(x => alive.has(x.tkey));
}
function activeExtraCols() {
  // 快照模式：原始底表不在文件里，列定义直接用生成时固化下来的那份
  if (SNAP_MODE && SNAP_XCOLS) {
    return SNAP_XCOLS.map(x => ({
      tkey: x.tkey, idx: x.idx, label: x.label || ("col_" + x.idx),
      table: { fileLabel: x.fileLabel || "", sheet: x.sheet || "" },
    }));
  }
  const byKey = new Map(extraTables().map(t => [t.tkey, t]));
  return state.extraCols.filter(x => byKey.has(x.tkey)).map(x => {
    const t = byKey.get(x.tkey);
    return { tkey: x.tkey, idx: x.idx, label: extraColLabel(t.cols, x.idx), table: t };
  });
}
function extraCellText(rec, tkey, idx) {
  if (!rec || rec._tkey !== tkey || !rec._raw) return "";
  const s = window.Pipeline.cellStr(rec._raw[idx]);
  return s == null ? "" : String(s);
}

function renderDetail() {
  const cols = visibleCols();
  const xcols = activeExtraCols();
  $("#thead").innerHTML = cols.map(([, label]) => `<th>${label}</th>`).join("")
    + xcols.map(x => `<th class="xcol" title="${attr(x.table.fileLabel)} · ${attr(x.table.sheet)} · ${colLetter(x.idx)} 列">${esc(x.label)}</th>`).join("");
  const total = DATA.rows.length;
  const pages = Math.max(1, Math.ceil(total / state.pageSize));
  if (state.page > pages) state.page = pages;
  const start = (state.page - 1) * state.pageSize;
  const rows = DATA.rows.slice(start, start + state.pageSize);
  const tb = $("#tbody");
  if (!total) { tb.innerHTML = ""; $("#empty").classList.remove("hidden"); }
  else {
    $("#empty").classList.add("hidden");
    tb.innerHTML = rows.map((rec, idx) => rowHtml(rec, cols, start + idx, xcols)).join("");
  }
  tb.querySelectorAll("tr.data-row").forEach(tr => {
    tr.onclick = () => {
      const rec = DATA.rows[+tr.dataset.idx];
      const next = tr.nextElementSibling;
      if (next && next.classList.contains("expand-row")) { next.remove(); return; }
      tb.querySelectorAll("tr.expand-row").forEach(x => x.remove());
      tr.insertAdjacentHTML("afterend", expandHtml(rec, cols.length + xcols.length));
    };
  });
  renderPagination(total);
}
function rowHtml(rec, cols, idx, xcols) {
  return `<tr class="data-row" data-idx="${idx}">` + cols.map(([key]) => {
    let v = rec[key] || "";
    if (key === "medication_status_raw") {
      const norm = rec["medication_status"] || "";
      const txt = v || norm;
      return `<td><span class="tag ${norm}">${esc(txt)}</span></td>`;
    }
    if (key === "irregularity_subtype") {
      if (!v) return `<td></td>`;
      return `<td><div class="cell-clip">${esc(v)}</div></td>`;
    }
    if (key === "remarks" || key === "stop_reduce_reason") return `<td><div class="cell-clip">${esc(v)}</div></td>`;
    return `<td>${esc(v)}</td>`;
  }).join("")
    + (xcols || []).map(x => `<td class="xcol">${esc(extraCellText(rec, x.tkey, x.idx))}</td>`).join("")
    + "</tr>";
}
function expandHtml(rec, colspan) {
  const sec = (lbl, val) => val ? `<div class="eb-row"><span class="eb-lbl">${lbl}：</span><span class="eb-val">${esc(val)}</span></div>` : "";
  // 推导字段（与主表互补，不在 DETAIL 重复列）
  const derived = sec("不规范类型", rec.irregularity_subtype) + sec("停药/减量根本原因", rec.stop_reduce_reason);
  // 专项原文：按随访项目展示各自的结构化原列（真实列名 + 原值）
  const pf = (rec.project_fields || []).filter(f => f && f.value);
  const rawHtml = pf.map(f => `<div class="eb-row"><span class="eb-lbl">${esc(f.label)}：</span><span class="eb-val">${esc(f.value)}</span></div>`).join("");
  const srcLabel = SRC_LABEL[rec.source_type] || rec.source_type || "其它";
  return `<tr class="expand-row"><td colspan="${colspan}"><div class="expand-box">`
    + (derived ? `<div class="eb-sec">${derived}</div>` : "")
    + (rawHtml ? `<div class="eb-sec eb-sec-proj"><div class="eb-sec-title">${esc(srcLabel)} · 原始字段</div>${rawHtml}</div>` : "")
    + sec("备注", rec.remarks)
    + sec("随访小结", rec.summary)
    + `</div></td></tr>`;
}

function renderPatients() {
  const total = DATA.patients.length;
  const pages = Math.max(1, Math.ceil(total / state.pageSize));
  if (state.page > pages) state.page = pages;
  const start = (state.page - 1) * state.pageSize;
  const pats = DATA.patients.slice(start, start + state.pageSize);
  const pv = $("#patientView");
  if (!total) { pv.innerHTML = '<div class="empty">无匹配患者</div>'; }
  else {
    pv.innerHTML = pats.map((p, i) => patCardHtml(p, start + i)).join("");
    pv.querySelectorAll(".pat-head").forEach(h => h.onclick = () => {
      const body = h.nextElementSibling;
      body.classList.toggle("hidden");
      h.querySelector(".pat-arrow").textContent = body.classList.contains("hidden") ? "▸" : "▾";
    });
  }
  renderPagination(total);
}
function patCardHtml(p, idx) {
  const tags = Object.entries(p.by_status || {}).map(([s, n]) => `<span class="tag ${s}">${s} ${n}</span>`).join("");
  const xcols = activeExtraCols();   // 与明细表同一份「抓取列」，两处口径一致
  const recs = (p.records || []).slice().sort((a, b) => {
    const ta = a.followup_time || "", tb = b.followup_time || "";
    return tb.localeCompare(ta);
  });
  // 适应症：取该患者最末一次随访记录；若无则逐次往前（记录已按时间降序）
  let latestInd = "";
  for (const r of recs) { if (r.indication) { latestInd = r.indication; break; } }
  const recRows = recs.map(r => {
    const norm = r["medication_status"] || "";
    const sub = r["irregularity_subtype"] || "";
    return `<tr><td>${esc(r.followup_time || "")}</td><td>${esc(r.drug_product || "")}</td><td>${esc(r.pharmacy || "")}</td>`
      + `<td><span class="tag ${norm}">${esc(r.medication_status_raw || norm)}</span></td>`
      + `<td style="white-space:pre-wrap">${esc(sub)}</td>`
      + `<td style="white-space:pre-wrap;max-width:240px">${esc(r.stop_reduce_reason || "")}</td>`
      + `<td style="white-space:pre-wrap;max-width:240px">${esc(r.remarks || "")}</td>`
      + xcols.map(x => `<td class="xcol">${esc(extraCellText(r, x.tkey, x.idx))}</td>`).join("")
      + `</tr>`;
  }).join("");
  return `<div class="pat-card">
    <div class="pat-head">
      <span class="pat-name">${esc(p.patient_name)}</span>
      ${latestInd ? `<span class="pat-ind">${esc(latestInd)}</span>` : ""}
      <span class="pat-phone">${esc(p.phone || "")}</span>
      <span class="pat-tags">${tags}</span>
      <span class="pat-count">${p.count} 次随访 · 最近 ${esc(p.latest || "—")}</span>
      <span class="pat-arrow">▸</span>
    </div>
    <div class="pat-body hidden">
      <table class="mini-table"><thead><tr><th>随访时间</th><th>药品</th><th>药店</th><th>用药状态</th><th>不规范类型</th><th>停药/减量根本原因</th><th>备注</th>${
        xcols.map(x => `<th class="xcol" title="抓取列：${attr(x.table.fileLabel)} · ${attr(x.table.sheet)} · ${colLetter(x.idx)} 列">${esc(x.label)}</th>`).join("")
      }</tr></thead>
      <tbody>${recRows}</tbody></table>
    </div>
  </div>`;
}

function renderPagination(total) {
  const pages = Math.max(1, Math.ceil(total / state.pageSize));
  const opts = [50, 100, 200].map(n => `<option value="${n}" ${state.pageSize === n ? "selected" : ""}>${n} 条/页</option>`).join("");
  $("#pagination").innerHTML = `
    <span>共 ${total} 条 · 第 ${state.page}/${pages} 页 · 每页
      <select id="pageSizeSel" class="pg-size" title="每页显示条数">${opts}</select>
    </span>
    <span class="pg-btns">
      <button class="btn ghost sm" id="prevPg" ${state.page <= 1 ? "disabled" : ""}>‹ 上一页</button>
      <button class="btn ghost sm" id="nextPg" ${state.page >= pages ? "disabled" : ""}>下一页 ›</button>
    </span>`;
  // 翻页后只把表格容器（明细表）滚回顶部，页面滚动条保持原位
  const scrollTableTop = () => { const w = $("#detailView"); if (w) w.scrollTop = 0; };
  $("#prevPg").onclick = () => { if (state.page > 1) { state.page--; renderCurrentView(); scrollTableTop(); } };
  $("#nextPg").onclick = () => { if (state.page < pages) { state.page++; renderCurrentView(); scrollTableTop(); } };
  $("#pageSizeSel").onchange = e => {
    const n = parseInt(e.target.value, 10);
    if (n && n !== state.pageSize) { state.pageSize = n; state.page = 1; renderCurrentView(); }
  };
}

function renderCurrentView() {
  if (state.view === "detail") { $("#detailView").classList.remove("hidden"); $("#patientView").classList.add("hidden"); renderDetail(); }
  else { $("#detailView").classList.add("hidden"); $("#patientView").classList.remove("hidden"); renderPatients(); }
}

/* ============ 刷新流程（本地计算，无任何网络请求） ============ */
async function refresh() {
  await loadSummary();
  if (state.view === "detail") await fetchDetail(); else await fetchPatients();
  renderCurrentView();
}
async function loadSummary() {
  const kw = currentKw();
  CURRENT.summary = summaryLocal(kw);
  renderSummary(CURRENT.summary);
  renderCharts(CURRENT.summary);
  // 小结同样是「当前筛选结果」的派生物，与明细/导出/快照同源
  renderReport(filter_records(STORE.records, kw), kw);
}
async function fetchDetail() {
  const recs = filter_records(STORE.records, currentKw());
  DATA.rows = recs.map(r => window.Pipeline.desensitize(r, state.plainName, state.plainPhone));
}
async function fetchPatients() {
  DATA.patients = patientsAgg(STORE.records, currentKw());
}

/* ============ 上传 / 待分析 / 开始分析 ============ */
function addToPending(files) {
  let added = 0;
  for (const f of files) {
    // 去重：同名同大小视为同一文件
    if (!pendingFiles.some(p => p.name === f.name && p.size === f.size)) {
      pendingFiles.push(f); added++;
    }
  }
  renderPending();
  // 用户已经开始动手用了：收起「第一次使用？」引导气泡，别挡着
  if (added) tutHideCoach(false);
  if (added) $("#pendingArea").classList.remove("hidden");
}
function renderPending() {
  const list = $("#pendingList");
  list.innerHTML = pendingFiles.map((f, i) =>
    `<span class="file-chip">${esc(f.name)} (${fmtSize(f.size)})<span class="fx" data-idx="${i}" title="移除">×</span></span>`).join("");
  list.querySelectorAll(".fx").forEach(x => x.onclick = () => {
    pendingFiles.splice(+x.dataset.idx, 1);
    renderPending();
  });
  $("#pendingCount").textContent = pendingFiles.length ? `共 ${pendingFiles.length} 个文件待分析` : "";
  $("#startBtn").disabled = pendingFiles.length === 0;
  if (pendingFiles.length === 0) $("#pendingArea").classList.add("hidden");
}

$("#pickBtn").onclick = () => fileInput.click();
$("#addMoreBtn").onclick = () => fileInput.click();
fileInput.onchange = e => { if (e.target.files.length) { addToPending(e.target.files); e.target.value = ""; } };
["dragover", "dragenter"].forEach(ev => drop.addEventListener(ev, e => { e.preventDefault(); drop.classList.add("drag"); }));
["dragleave", "drop"].forEach(ev => drop.addEventListener(ev, e => { e.preventDefault(); drop.classList.remove("drag"); }));
drop.addEventListener("drop", e => { const f = e.dataTransfer.files; if (f.length) addToPending(f); });

$("#clearPendingBtn").onclick = () => {
  pendingFiles = [];
  renderPending();
  $("#pendingArea").classList.add("hidden");
};

// 解析并并入一个或多个文件（上传按钮与教程共用同一条路径）
// opts.tutorial = true 时给记录打标，教程结束时据此清理示例数据
async function ingestFiles(files, opts) {
  const tutorial = !!(opts && opts.tutorial);
  let added = 0;
  for (const f of files) {
    STORE.seq++;
    const fid = "f" + STORE.seq;
    const recs = await window.Pipeline.processFiles([f]);
    if (recs.length) {
      recs.forEach(r => {
        r._file_id = fid; r._file_label = f.name;
        if (tutorial) r._tutorial = true;
      });
      STORE.records.push(...recs);
      STORE.files.push({ id: fid, label: f.name, count: recs.length, _tutorial: tutorial || undefined });
      XCOL_STAT.clear();   // 底表变了，抓取列的非空统计必须重算
      added += recs.length;
    }
  }
  CURRENT.global = build_summary(STORE.records);
  renderGlobal(CURRENT.global);
  renderFiles(STORE.files);
  $("#board").classList.remove("hidden");
  state.page = 1;
  await refresh();
  return added;
}

$("#startBtn").onclick = async () => {
  if (!pendingFiles.length) return;
  showLoading("正在解析 Excel 并归一化计算…");
  $("#startBtn").disabled = true;
  try {
    await ingestFiles(pendingFiles);
    pendingFiles = [];
    renderPending();
  } catch (err) {
    alert("分析失败：" + (err && err.message ? err.message : err));
  } finally {
    hideLoading();
    $("#startBtn").disabled = pendingFiles.length === 0;
  }
};

// 注意：#clearAllBtn 位于「已加载文件」条内，而该整条在快照里会被摘除，
// 所以绑定必须做空值保护 —— 否则快照页初始化时会抛错并中断后面所有控件绑定。
const clearAllBtnEl = $("#clearAllBtn");
if (clearAllBtnEl) clearAllBtnEl.onclick = () => {
  if (!confirm("确定清空全部已加载数据？")) return;
  STORE.records = []; STORE.files = []; STORE.seq = 0;
  state.reportDrugs = null;         // 小结的品种选择跟着数据一起重来
  state.extraCols = [];             // 「抓取列」同理：底表没了，选中项也不能留着
  XCOL_STAT.clear();
  CURRENT = { summary: null, global: null }; DATA = { rows: [], patients: [] };
  $("#board").classList.add("hidden");
  $("#fileChips").innerHTML = "";
  const xp = $("#extraColPanel"); if (xp) { xp.classList.add("hidden"); xp.innerHTML = ""; }
};

/* ============ 筛选交互 ============ */
$("#clearBtn").onclick = () => {
  state.status.clear(); state.subtype = null;
  state.drugs.clear(); state.hospitals.clear();
  state.pharmacies.clear(); state.executors.clear(); state.reasons.clear();
  state.start = state.end = null; state.q = ""; state.page = 1;
  $("#searchInput").value = ""; $("#startDate").value = ""; $("#endDate").value = "";
  refresh();
};
$("#startDate").onchange = e => { state.start = e.target.value || null; state.page = 1; refresh(); };
$("#endDate").onchange = e => { state.end = e.target.value || null; state.page = 1; refresh(); };
bindReportCopy();   // 分析小结的「一键复制」
let searchTimer = null;
$("#searchInput").addEventListener("input", e => {
  clearTimeout(searchTimer);
  searchTimer = setTimeout(() => { state.q = e.target.value.trim(); state.page = 1; refresh(); }, 350);
});
$("#viewDetailBtn").onclick = () => { if (state.view !== "detail") { state.view = "detail"; state.page = 1; syncViewBtns(); refresh(); } };
$("#viewPatientBtn").onclick = () => { if (state.view !== "patients") { state.view = "patients"; state.page = 1; syncViewBtns(); refresh(); } };
function syncViewBtns() {
  $("#viewDetailBtn").classList.toggle("active", state.view === "detail");
  $("#viewPatientBtn").classList.toggle("active", state.view === "patients");
}
document.querySelectorAll(".dt-btn").forEach(b => b.onclick = () => {
  const field = b.dataset.field, mode = b.dataset.mode;
  const plain = (mode === "plain");
  if (field === "name") state.plainName = plain; else state.plainPhone = plain;
  b.parentElement.querySelectorAll(".dt-btn").forEach(x => x.classList.toggle("active", x === b));
  state.page = 1;
  refresh();
});

// 弹出层统一管理：多选面板 + 列显隐 + 抓取列，点击外部关闭
function closeAllPopovers() {
  document.querySelectorAll(".ms-panel:not(.hidden)").forEach(p => p.classList.add("hidden"));
  $("#colPanel").classList.add("hidden");
  const xp = $("#extraColPanel");
  if (xp) xp.classList.add("hidden");
}
function togglePanel(panel) {
  const open = !panel.classList.contains("hidden");
  closeAllPopovers();
  if (!open) panel.classList.remove("hidden");
}
$("#drugMsBtn").onclick = e => { e.stopPropagation(); togglePanel($("#drugMsPanel")); };
$("#hospitalMsBtn").onclick = e => { e.stopPropagation(); togglePanel($("#hospitalMsPanel")); };
$("#pharmMsBtn").onclick = e => { e.stopPropagation(); togglePanel($("#pharmMsPanel")); };
$("#execMsBtn").onclick = e => { e.stopPropagation(); togglePanel($("#execMsPanel")); };
$("#reasonMsBtn").onclick = e => { e.stopPropagation(); togglePanel($("#reasonMsPanel")); };
// 小结卡在快照里是整块摘掉的，快照页面里没有这个按钮 —— 必须空值保护，
// 否则这里会抛错并中断后面所有控件（筛选/列显隐/搜索）的初始化。
const reportMsBtnEl = $("#reportMsBtn");
if (reportMsBtnEl) reportMsBtnEl.onclick = e => { e.stopPropagation(); togglePanel($("#reportMsPanel")); };
document.addEventListener("click", e => {
  if (e.target.closest(".ms") || e.target.closest("#colPanel") || e.target.closest("#colBtn")
    || e.target.closest("#extraColPanel") || e.target.closest("#extraColBtn")) return;
  closeAllPopovers();
});
$("#colBtn").onclick = e => {
  e.stopPropagation();
  const p = $("#colPanel");
  const open = !p.classList.contains("hidden");
  closeAllPopovers();
  if (open) return;
  p.innerHTML = DETAIL.map(([key, label]) =>
    `<label><input type="checkbox" data-col="${key}" ${state.hiddenCols.has(key) ? "" : "checked"}> ${label}</label>`).join("");
  p.querySelectorAll("input").forEach(cb => cb.onchange = () => {
    if (cb.checked) state.hiddenCols.delete(cb.dataset.col); else state.hiddenCols.add(cb.dataset.col);
    renderDetail();
  });
  p.classList.remove("hidden");
};

/* ============ 「抓取列」选择面板 ============ */
// 底表列很多（随访任务导出 150+ 列），打开面板时逐列统计「非空条数」，
// 帮助判断哪列真有值（大量列是没人填的空列）。统计结果按表缓存，数据变动时清空。
const XCOL_STAT = new Map();
function xcolNonEmpty(tkey) {
  if (XCOL_STAT.has(tkey)) return XCOL_STAT.get(tkey);
  const recs = STORE.records.filter(r => r._tkey === tkey);
  const n = recs.length && recs[0]._cols ? recs[0]._cols.length : 0;
  const cnt = new Array(n).fill(0);
  for (const r of recs) {
    const raw = r._raw;
    if (!raw) continue;
    for (let i = 0; i < n; i++) {
      const v = raw[i];
      if (v != null && String(v).trim() !== "") cnt[i]++;
    }
  }
  XCOL_STAT.set(tkey, cnt);
  return cnt;
}
function renderExtraColPanel() {
  const p = $("#extraColPanel");
  if (!p) return;
  const tables = extraTables();
  if (!tables.length) {
    p.innerHTML = `<div class="xc-empty">暂无可选列：请先导入底表。</div>`;
    return;
  }
  const sel = new Set(state.extraCols.map(x => x.tkey + "\u0000" + x.idx));
  p.innerHTML = tables.map(t => {
    const cnt = xcolNonEmpty(t.tkey);
    const items = (t.cols || []).map((_, i) => {
      const on = sel.has(t.tkey + "\u0000" + i);
      return `<label class="xc-item" title="${colLetter(i)} 列 · 非空 ${cnt[i] || 0} 条">`
        + `<input type="checkbox" data-tk="${attr(t.tkey)}" data-idx="${i}"${on ? " checked" : ""}>`
        + `<span class="xc-idx">${colLetter(i)}</span>`
        + `<span class="xc-name">${esc(extraColLabel(t.cols, i))}</span>`
        + `<span class="xc-cnt">${cnt[i] || 0}</span></label>`;
    }).join("");
    return `<div class="xc-group">
      <div class="xc-gt">${esc(t.fileLabel)}<span class="xc-sheet">· ${esc(t.sheet)}</span>
        <span class="xc-sheet">· 共 ${(t.cols || []).length} 列</span></div>
      <div class="xc-list">${items}</div></div>`;
  }).join("") + `<div class="xc-foot">
      <span>勾选后立刻出现在「明细 / 患者聚合」和两份导出明细里；一个都不勾时与原来完全一致。</span>
      <span style="flex:1"></span>
      <a class="ms-act" id="xcClear">清空选择</a>
    </div>`;
  p.querySelectorAll("input[type=checkbox]").forEach(cb => cb.onchange = () => {
    const tk = cb.dataset.tk, i = Number(cb.dataset.idx);
    if (cb.checked) {
      if (!state.extraCols.some(x => x.tkey === tk && x.idx === i)) state.extraCols.push({ tkey: tk, idx: i });
    } else {
      state.extraCols = state.extraCols.filter(x => !(x.tkey === tk && x.idx === i));
    }
    renderCurrentView();     // 面板保持展开，表格即时跟着变
  });
  const clr = p.querySelector("#xcClear");
  if (clr) clr.onclick = e => {
    e.preventDefault(); e.stopPropagation();
    state.extraCols = [];
    renderExtraColPanel();
    renderCurrentView();
  };
}
// 快照里该按钮被摘除 → 必须空值保护（同类空值问题曾让快照初始化中途抛错）
const extraColBtnEl = $("#extraColBtn");
if (extraColBtnEl) extraColBtnEl.onclick = e => {
  e.stopPropagation();
  const p = $("#extraColPanel");
  const open = !p.classList.contains("hidden");
  closeAllPopovers();
  if (open) return;
  renderExtraColPanel();
  p.classList.remove("hidden");
};

/* ============ 导出（客户端，ExcelJS 带样式；SheetJS 兜底） ============ */
// 用药状态着色（Excel 惯例浅底深字；argb 需 8 位）
const EXPORT_STATUS_STYLE = {
  "规范用药": ["FFC6EFCE", "FF006100"],   // 绿底 深绿字
  "不规范用药": ["FFFFC7CE", "FF9C0006"], // 红底 深红字
  "脱落停药": ["FFFFE2C7", "FFC55A11"],  // 橙底 深橙字
  "联系失败": ["FFD3E3FD", "FF1C4E8F"],  // 蓝底 深蓝字
  "其他": ["FFF2F2F2", "FF595959"],      // 灰底 深灰字
};
// 「抓取列」在导出里的键编码：前缀 + 表键 + NUL + 列序号。
// 不能用列名当键 —— 底表重名列（「患者购药的支付方式是？」出现 3 次）会互相覆盖。
const XCOL_PREFIX = "\u0001x:";
function exportColsNow() {
  return EXPORT_COLS.concat(activeExtraCols().map(x => [XCOL_PREFIX + x.tkey + "\u0000" + x.idx, x.label]));
}
function exportValOf(r, key) {
  if (key.indexOf(XCOL_PREFIX) === 0) {
    const rest = key.slice(XCOL_PREFIX.length);
    const cut = rest.indexOf("\u0000");
    return extraCellText(r, rest.slice(0, cut), Number(rest.slice(cut + 1)));
  }
  let v = r[key];
  if (key === "medication_status_raw") v = r.medication_status_raw || r.medication_status;
  return v == null ? "" : String(v);
}
function exportRowVals(r, cols) {
  return (cols || EXPORT_COLS).map(([k]) => exportValOf(r, k));
}
async function doExport(desen) {
  const recs = filter_records(STORE.records, currentKw());
  if (!recs.length) { alert("当前筛选无数据可导出"); return; }
  const rows = desen ? recs.map(r => window.Pipeline.desensitize(r)) : recs;
  const cols = exportColsNow();   // 固定列 + 当前勾选的抓取列（勾选为空时与原来完全一致）
  const fname = desen ? "随访明细_脱敏.xlsx" : "随访明细_未脱敏.xlsx";
  const mime = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
  // 首选 ExcelJS：表头加粗+底色+冻结、用药状态按四态着色
  if (window.ExcelJS) {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet("随访明细");
    ws.addRow(cols.map(([, l]) => l));
    const hrow = ws.getRow(1);
    hrow.height = 20;
    hrow.eachCell(c => {
      c.font = { bold: true, color: { argb: "FF1F2937" } };
      c.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFD9E1F2" } };
      c.alignment = { horizontal: "center", vertical: "middle" };
      c.border = { bottom: { style: "thin", color: { argb: "FFB0BEC5" } } };
    });
    ws.views = [{ state: "frozen", ySplit: 1 }];
    const stateColIdx = cols.findIndex(([k]) => k === "medication_status_raw");
    for (const r of rows) {
      ws.addRow(exportRowVals(r, cols));
      const ridx = ws.rowCount;
      if (stateColIdx >= 0) {
        const st = r.medication_status || "其他";
        const [fg, fc] = EXPORT_STATUS_STYLE[st] || EXPORT_STATUS_STYLE["其他"];
        const cell = ws.getCell(ridx, stateColIdx + 1);
        cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: fg } };
        cell.font = { bold: true, color: { argb: fc } };
        cell.alignment = { horizontal: "center" };
      }
    }
    // 列宽：文本列放宽，其余按表头
    const wideCols = new Set(["remarks", "stop_reduce_reason", "summary", "dosage_raw", "medication_status_raw"]);
    cols.forEach(([k, l], i) => {
      const w = wideCols.has(k) ? 46 : Math.max(8, Math.min(20, l.length + 6));
      ws.getColumn(i + 1).width = w;
    });
    const buf = await wb.xlsx.writeBuffer();
    download(new Blob([buf], { type: mime }), fname);
    return;
  }
  // 兜底 SheetJS（无样式，仅当 exceljs 未加载时）
  const aoa = [cols.map(([, l]) => l)];
  for (const r of rows) aoa.push(exportRowVals(r, cols));
  const ws2 = XLSX.utils.aoa_to_sheet(aoa);
  ws2["!cols"] = cols.map(([, l], i) => ({ wch: Math.max(8, l.length + 6) }));
  const wb2 = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb2, ws2, "随访明细");
  const out = XLSX.write(wb2, { bookType: "xlsx", type: "array" });
  download(new Blob([out], { type: mime }), fname);
}
/* ---- 筛选栏「导出」：把某个筛选维度的分布导成 Excel ----
   与「导出明细」的区别：那个导逐条记录，这个导该维度的统计分布（值 + 记录数 + 占比）。
   数据源＝面板渲染用的同一份 data，「界面显示多少、导出就是多少」，口径天然不会漂。 */
function facetRows(data) {
  // 统计报表惯例：按记录数降序（同数量按名称），免得导出后还要手工排一遍
  return Object.entries(data || {})
    .map(([k, v]) => [k, v])
    .sort((a, b) => b[1] - a[1] || String(a[0]).localeCompare(String(b[0]), "zh"));
}
function facetFileName(label) {
  const d = new Date();
  const ymd = d.getFullYear() + String(d.getMonth() + 1).padStart(2, "0") + String(d.getDate()).padStart(2, "0");
  const tag = scopeFileTag(currentKw());
  return sanitizeFname(label + "统计" + (tag ? "_" + tag.join("+") : "") + "_" + ymd) + ".xlsx";
}
async function doFacetExport(label, data, note) {
  const rows = facetRows(data);
  if (!rows.length) { alert("当前筛选下没有可导出的内容"); return; }
  const kw = currentKw();
  const sum = rows.reduce((a, [, v]) => a + v, 0);
  const head = [label, "记录数", "占比"];
  const mime = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
  // 脚注把「统计范围」与该维度的特殊口径写进文件本身——导出的表往往会被转发给看不到界面的人
  const notes = ["统计范围：" + (scopeLines(kw).join("；") || "全部数据（未设筛选）")];
  if (note) notes.push("口径：" + note);
  try {
    // 首选 ExcelJS：表头加粗+底色+冻结首行，数值右对齐、占比用百分比格式
    if (window.ExcelJS) {
      const wb = new ExcelJS.Workbook();
      const ws = wb.addWorksheet(String(label).slice(0, 31));
      ws.addRow(head);
      const hrow = ws.getRow(1);
      hrow.height = 20;
      hrow.eachCell(c => {
        c.font = { bold: true, color: { argb: "FF1F2937" } };
        c.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFD9E1F2" } };
        c.alignment = { horizontal: "center", vertical: "middle" };
        c.border = { bottom: { style: "thin", color: { argb: "FFB0BEC5" } } };
      });
      ws.views = [{ state: "frozen", ySplit: 1 }];
      for (const [k, v] of rows) {
        const r = ws.addRow([k, v, sum ? v / sum : 0]);
        r.getCell(2).alignment = { horizontal: "right" };
        r.getCell(3).numFmt = "0.0%";
        r.getCell(3).alignment = { horizontal: "right" };
      }
      const tr = ws.addRow(["合计", sum, 1]);
      tr.font = { bold: true };
      tr.getCell(2).alignment = { horizontal: "right" };
      tr.getCell(3).numFmt = "0.0%";
      tr.getCell(3).alignment = { horizontal: "right" };
      ws.getColumn(1).width = Math.max(14, Math.min(42, rows.reduce((a, [k]) => Math.max(a, String(k).length), 0) + 8));
      ws.getColumn(2).width = 10;
      ws.getColumn(3).width = 10;
      notes.forEach(t => { ws.addRow([t]).font = { size: 10, color: { argb: "FF808080" } }; });
      const buf = await wb.xlsx.writeBuffer();
      download(new Blob([buf], { type: mime }), facetFileName(label));
      return;
    }
    // 兜底 SheetJS（无样式，仅当 exceljs 未加载时）
    const aoa = [head];
    for (const [k, v] of rows) aoa.push([k, v, sum ? v / sum : 0]);
    aoa.push(["合计", sum, 1]);
    notes.forEach(t => aoa.push([t]));
    const ws2 = XLSX.utils.aoa_to_sheet(aoa);
    ws2["!cols"] = [{ wch: 28 }, { wch: 10 }, { wch: 10 }];
    for (let i = 2; i <= rows.length + 2; i++) {
      const c = ws2["C" + i];
      if (c) { c.t = "n"; c.z = "0.0%"; }
    }
    const wb2 = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb2, ws2, String(label).slice(0, 31));
    const out = XLSX.write(wb2, { bookType: "xlsx", type: "array" });
    download(new Blob([out], { type: mime }), facetFileName(label));
  } catch (err) {
    alert("导出失败：" + (err && err.message ? err.message : err));
  }
}
$("#exportDesenBtn").onclick = () => doExport(true);
$("#exportPlainBtn").onclick = () => {
  $("#keyInput").value = ""; $("#keyErr").textContent = "";
  $("#keyMask").classList.remove("hidden"); $("#keyInput").focus();
};
$("#keyCancel").onclick = () => $("#keyMask").classList.add("hidden");
$("#keyConfirm").onclick = () => {
  const key = $("#keyInput").value.trim();
  if (!key) { $("#keyErr").textContent = "请输入任意内容以确认"; return; }
  $("#keyMask").classList.add("hidden");
  doExport(false);
};
$("#keyInput").addEventListener("keydown", e => { if (e.key === "Enter") $("#keyConfirm").click(); });
$("#keyMask").addEventListener("click", e => { if (e.target === $("#keyMask")) $("#keyMask").classList.add("hidden"); });

/* ============ 快照数据范围（2026-09-24：快照 = 当前筛选结果，不再是全量） ============ */
// 文件名标签：只取「药品」「时间」这两个最能一眼认出的维度，避免文件名过长；
// 若用户只用其它维度筛选（状态/药店/执行人等），退回通用标签「按筛选」。
function scopeFileTag(kw) {
  const t = [];
  if (kw.drug && kw.drug.length) {
    t.push(kw.drug.length <= 2 ? kw.drug.join("+") : (kw.drug[0] + "等" + kw.drug.length + "个品种"));
  }
  if (kw.start || kw.end) {
    t.push((kw.start || "最早").replace(/-/g, "") + "-" + (kw.end || "最新").replace(/-/g, ""));
  }
  return t.length ? t : null;
}
// 范围明细：写进快照内部的「数据范围」说明行，顺序与筛选栏一致
function scopeLines(kw) {
  const out = [];
  if (kw.status && kw.status.length) out.push("用药状态 = " + kw.status.join("、"));
  if (kw.subtype) out.push("不规范下钻 = " + kw.subtype);
  if (kw.drug && kw.drug.length) out.push("药品 = " + kw.drug.join("、"));
  if (kw.hospital && kw.hospital.length) out.push("医院 = " + kw.hospital.join("、"));
  if (kw.pharmacy && kw.pharmacy.length) out.push("药店 = " + kw.pharmacy.join("、"));
  if (kw.executor && kw.executor.length) out.push("执行人 = " + kw.executor.join("、"));
  if (kw.reason && kw.reason.length) out.push("根本原因 = " + kw.reason.join("、"));
  if (kw.start || kw.end) out.push("随访时间 = " + (kw.start || "不限") + " ~ " + (kw.end || "不限"));
  if (kw.q) out.push("关键词 = " + kw.q);
  return out;
}
const RE_FNAME_BAD = /[\\/:*?"<>|]/g;
const sanitizeFname = s => String(s).replace(RE_FNAME_BAD, "_");

/* ============ 快照生成（自包含 HTML，可离线打开/分享） ============ */
// 快照 = 「当前筛选结果」的可视化留档。数据侧已经只写入筛选后的记录（与「导出明细」同一套
// filter_records），但页面 DOM 里还有几处会漏出范围外的内容，序列化前必须先清空：
//   ① 分面(faceted)展示：筛选「药店=药房A」时，药品图/药店面板仍会列出其它取值与条数
//      （界面上这是刻意设计的——方便继续勾选；但写进分享文件就成了范围外数据）；
//   ② 非当前视图的陈旧行：生成时停在「患者」视图，明细表里的旧行会原样进文件（反之亦然）；
//   ③ 文件清单：列出全部已加载文件，含被筛掉的文件名与条数。
// 这些容器在快照打开时都会被 loadSnapshot()/refresh() 用快照内的数据重算，所以清空不影响接收方
// 看到的完整性；清空后本页立即重算一遍（redrawAfterSnapshot），生成者看到的页面也不受影响。
const SNAP_CLEAR_SELECTORS = [
  "#summary", "#globalRow",                        // 用药状态卡 / 全量统计卡（含其它状态的条数）
  "#donutChart", "#drugChart", "#trendChart",      // 三张图表
  "#reasonChart", "#reasonSub", "#reasonFoot",     // 根本原因图（分面：含范围外的桶）
  "#subtypeChips", "#filterInfo",                  // 下钻胶囊 / 生效筛选条件
  "#drugMsList", "#hospitalMsList", "#pharmMsList", "#execMsList", "#reasonMsList",   // 筛选面板的取值列表（分面：含范围外取值）
  "#fileChips",                                    // 文件清单（含被筛掉的文件名与条数）
  "#thead", "#tbody", "#pagination",               // 明细表
  "#patientView",                                  // 患者视图卡片
];
function clearDataContainers() {
  SNAP_CLEAR_SELECTORS.forEach(sel => {
    const el = document.querySelector(sel);
    if (el) el.innerHTML = "";
  });
}
// 清空后的现场恢复：容器内容全是 STORE 的派生物，重算一遍即可（口径与生成前完全一致）
async function redrawAfterSnapshot() {
  CURRENT.global = build_summary(STORE.records);
  renderGlobal(CURRENT.global);
  renderFiles(STORE.files);
  await refresh();
}

async function doSnapshot(desen) {
  if (!STORE.records.length) { alert("暂无数据可生成快照"); return; }
  // 快照靠序列化当前页面实现：教程的遮罩/说明卡也会被一起序列化进去，必须先退出教程
  if (TUT.on) await tutEnd("close");
  // 快照的数据范围 = 当前筛选结果（与「导出明细」同一套 filter_records，口径完全一致）。
  // 想「只发 A 品种给他人」，就在筛选栏选好 A 品种再点下载。
  const kw = currentKw();
  const recs = filter_records(STORE.records, kw);
  if (!recs.length) {
    alert("当前筛选条件下没有记录，无法生成快照。\n请调整筛选条件，或点「清除筛选」后重试。");
    return;
  }
  const total = STORE.records.length;
  const lines = scopeLines(kw);
  const scope = { filtered: lines.length > 0, lines, count: recs.length, total };
  const tag = scope.filtered ? (scopeFileTag(kw) || ["按筛选"]) : null;
  showLoading(desen ? "正在生成脱敏快照…" : "正在生成不脱敏快照…");
  try {
    // 脱敏快照：写入文件的是「已脱敏」记录，原始 PII 不存在于文件中 → 无法还原 / 无法按全名检索。
    const records = (desen ? recs.map(r => window.Pipeline.desensitize(r)) : recs).map(cleanRec);
    // 文件清单同步收窄：只保留真正贡献了这批记录的文件；
    // 只取 id/label/count 三个字段，避免把内部标记（如 _tutorial）写进快照
    const keepIds = new Set(recs.map(r => r._file_id));
    const snap = {
      desen, records, scope, buildAt: new Date().toISOString(),
      files: (STORE.files || []).filter(f => keepIds.has(f.id))
        .map(f => ({ id: f.id, label: f.label, count: f.count })),
      // 「抓取列」：快照里没有原始底表（_cols 已剥），列名与来源必须随文件一起存；
      // 每行对应的值已在上面的 cleanRec 里物化成 _raw（只含选中列）。
      extraCols: activeExtraCols().map(x => ({ tkey: x.tkey, idx: x.idx, label: x.label,
        fileLabel: x.table.fileLabel, sheet: x.table.sheet })),
    };
    // 转义 JSON 中的尖括号，防止内联 HTML 时提前闭合 script 标签
    const dataJson = JSON.stringify(snap).replace(/</g, "\\u003c");
    const dataScript = `<\script>window.__SNAP__=${dataJson};<\/script>`;
    const bootstrap = `<\script>(function(){
      if(window.__SNAP__&&window.AppCore){window.AppCore.loadSnapshot(window.__SNAP__);}
      else{var ld=document.getElementById('loading');if(ld){ld.querySelector('.txt').textContent='快照加载失败：脚本未内联。请用网页版（index.html）生成快照，不要用 index.template.html。';ld.classList.remove('hidden');}}
    })();<\/script>`;
    // 快照里不再提供「姓名 / 电话 是否脱敏」的切换按钮：
    // 脱敏与否在生成那一刻已经固化进数据，快照期内再切换既无意义（脱敏快照的原始姓名根本没写进文件，
    // 切「不脱敏」也只能看到掩码），又容易让接收方误解数据口径。
    // 这里在序列化前把该控件从 DOM 临时摘除，使它既不进入快照 HTML、也不留下可被取消隐藏的死按钮；
    // 序列化完成后立刻原位还原，不影响当前页面。
    const desenTog = document.querySelector(".desen-tog");
    let desenAnchor = null;
    if (desenTog && desenTog.parentNode) {
      desenAnchor = document.createComment("desen-tog-removed-in-snapshot");
      desenTog.parentNode.replaceChild(desenAnchor, desenTog);
    }
    // 快照不提供「分析小结」（用户明确要求）：小结是与生成时筛选范围绑定的派生物，
    // 留在快照里会随接收方的筛选重新计算，容易被误读成生成方的原始口径 —— 序列化前整块摘除。
    const reportEl = $("#reportCard");
    let reportAnchor = null;
    if (reportEl && reportEl.parentNode) {
      reportAnchor = document.createComment("report-card-removed-in-snapshot");
      reportEl.parentNode.replaceChild(reportAnchor, reportEl);
    }
    // 筛选栏各面板的「导出」同属"语义已死"：快照为只读分享件，vendor 库（exceljs/xlsx）被剥离，
    // 留着只会让接收方点出一个报错。序列化前连同占位符一起摘掉，还原时原位放回。
    const expLinks = [...document.querySelectorAll(".ms-tools .ms-exp")].map(el => {
      const anchor = document.createComment("facet-export-removed-in-snapshot");
      el.parentNode.replaceChild(anchor, el);
      return { el, anchor };
    });
    // 「已加载文件」整条（含「清空全部」）在快照里同样是死控件：
    // 文件清单会漏出被筛掉的文件名与条数，「清空全部」点下去只会把只读快照清成空白。
    // 与 .desen-tog / #reportCard 同一处置：序列化前整条摘除，序列化后原位放回。
    const fileBarEl = document.querySelector(".filebar");
    let fileBarAnchor = null;
    if (fileBarEl && fileBarEl.parentNode) {
      fileBarAnchor = document.createComment("filebar-removed-in-snapshot");
      fileBarEl.parentNode.replaceChild(fileBarAnchor, fileBarEl);
    }
    // 「抓取列」入口在快照里是死控件：快照不含原始底表（_cols 已剥），放进去只能点出一个空面板。
    // 连同已展开的面板一起摘除，序列化后原位放回。
    const extraBtnEl = $("#extraColBtn");
    let extraBtnAnchor = null;
    if (extraBtnEl && extraBtnEl.parentNode) {
      extraBtnAnchor = document.createComment("extra-col-btn-removed-in-snapshot");
      extraBtnEl.parentNode.replaceChild(extraBtnAnchor, extraBtnEl);
    }
    const extraPanelEl = $("#extraColPanel");
    let extraPanelAnchor = null;
    if (extraPanelEl && extraPanelEl.parentNode) {
      extraPanelAnchor = document.createComment("extra-col-panel-removed-in-snapshot");
      extraPanelEl.parentNode.replaceChild(extraPanelAnchor, extraPanelEl);
    }
    // 教程用过的浮层（遮罩/说明卡/提示条/首次访问引导气泡）虽然已隐藏，也不应进入快照：临时摘出，序列化后放回
    const tutNodes = [TUT.root, TUT.card, document.querySelector(".tut-coach"),
      document.querySelector(".tut-toast")].filter(Boolean);
    tutNodes.forEach(n => { if (n.parentNode) n.parentNode.removeChild(n); });
    // 教程入口按钮在快照里本来就是隐藏的，连「未看过」的呼吸/红点标记也一并摘掉，
    // 让快照完全不含任何教程痕迹（否则万一样式被覆盖，接收方会看到一个闪烁的死按钮）。
    const tutBtnEl = $("#tutBtn");
    const tutBtnNew = !!(tutBtnEl && tutBtnEl.classList.contains("is-new"));
    if (tutBtnNew) tutBtnEl.classList.remove("is-new");
    // 直接序列化当前页面：逻辑脚本已内联在页面中，无需 fetch，
    // 因此 https 与 file://（双击打开）都能生成可离线打开的自包含快照。
    clearDataContainers();   // 见上方 SNAP_CLEAR_SELECTORS：把范围外的取值/行清掉，别写进分享文件
    let html = "<!DOCTYPE html>\n" + document.documentElement.outerHTML;
    tutNodes.forEach(n => document.body.appendChild(n));
    if (tutBtnNew) tutBtnEl.classList.add("is-new");
    if (desenTog && desenAnchor && desenAnchor.parentNode) {
      desenAnchor.parentNode.replaceChild(desenTog, desenAnchor);
    }
    if (reportEl && reportAnchor && reportAnchor.parentNode) {
      reportAnchor.parentNode.replaceChild(reportEl, reportAnchor);
    }
    expLinks.forEach(({ el, anchor }) => {
      if (anchor.parentNode) anchor.parentNode.replaceChild(el, anchor);
    });
    if (fileBarEl && fileBarAnchor && fileBarAnchor.parentNode) {
      fileBarAnchor.parentNode.replaceChild(fileBarEl, fileBarAnchor);
    }
    if (extraBtnEl && extraBtnAnchor && extraBtnAnchor.parentNode) {
      extraBtnAnchor.parentNode.replaceChild(extraBtnEl, extraBtnAnchor);
    }
    if (extraPanelEl && extraPanelAnchor && extraPanelAnchor.parentNode) {
      extraPanelAnchor.parentNode.replaceChild(extraPanelEl, extraPanelAnchor);
    }
    // 快照为只读视图，不需要 xlsx / exceljs 库；剥离外链，避免 file:// 下加载失败
    html = html.replace('<' + 'script src="vendor/xlsx.full.min.js"></sc' + 'ript>', "");
    html = html.replace('<' + 'script src="vendor/exceljs.min.js"></sc' + 'ript>', "");
    // 注意：本文件源码中已含有字符串 "</body>"，若用 html.replace("</body>", ...) 会命中源码里的那个，
    // 把数据脚本塞进 app.js 源码字符串、而非文档真正的 </body> 前。必须用 lastIndexOf 定位文档末尾的真实 </body>。
    const bodyIdx = html.lastIndexOf("</body>");
    html = html.slice(0, bodyIdx) + dataScript + bootstrap + "\n" + html.slice(bodyIdx);
    download(new Blob([html], { type: "text/html" }),
      "随访看板_" + (desen ? "脱敏" : "不脱敏") + "快照"
      + (tag ? "_" + tag.map(sanitizeFname).join("_") : "") + ".html");
    // 下载已触发，再把前面清空的容器按当前数据重算回来（生成者无感）
    await redrawAfterSnapshot();
  } catch (err) {
    alert("快照生成失败：" + (err && err.message ? err.message : err));
    // 出错也要恢复现场：清空动作可能在抛错之前就已执行
    await redrawAfterSnapshot();
  } finally {
    hideLoading();
  }
}
$("#snapshotDesenBtn").onclick = () => doSnapshot(true);
$("#snapshotPlainBtn").onclick = () => {
  // 未脱敏快照含明文个人信息，生成前必须明确提示隐私风险，禁止外部转发
  const ok = confirm(
    "⚠️ 隐私风险提示\n\n" +
    "「未脱敏快照」包含明文姓名、电话等个人敏感信息。\n" +
    "仅可分享给可信的团队成员，切勿通过外部渠道（邮件 / 微信 / 公网 / 不可信接收方）转发。\n\n" +
    "如仅需对外分享，请改用「脱敏快照」。\n\n" +
    "确定要生成未脱敏快照吗？"
  );
  if (ok) doSnapshot(false);
};

/* ============ 快照打开模式（仅供生成的快照内部调用） ============ */
function loadSnapshot(snap) {
  hideLoading(); // 快照可能序列化时拍入了可见的「正在生成」遮罩，打开后必须先关掉
  SNAP_MODE = true;
  SNAP_SCOPE = snap.scope || null;   // 供 renderGlobal 换用「本快照统计」口径
  STORE.records = (snap.records || []).map(r => Object.assign({}, r));
  STORE.files = snap.files || [];
  // 「抓取列」：列名/来源由快照自带；每行的值已在生成时物化进记录 _raw
  SNAP_XCOLS = (snap.extraCols && snap.extraCols.length) ? snap.extraCols.slice() : null;
  state.extraCols = SNAP_XCOLS ? SNAP_XCOLS.map(x => ({ tkey: x.tkey, idx: x.idx })) : [];
  state.plainName = !snap.desen;
  state.plainPhone = !snap.desen;
  $("#drop").classList.add("hidden");
  $("#pendingArea").classList.add("hidden");
  $("#snapBanner").classList.remove("hidden");
  // 快照可能只是「当前筛选结果」的一个子集，必须把范围写清楚，避免接收方误以为拿到全量
  // 只写「本批条数」，不再写「（全量 N 条）」：接收方不需要知道发送方的库有多大，
  // 那句对比反而容易被读成"这份快照里就有全量数据"。（scope.total 仍写在快照数据里备用，不展示）
  const scopeHtml = (snap.scope && snap.scope.filtered)
    ? `<div class="snap-scope">📊 数据范围（非全量）：${esc(snap.scope.lines.join("；"))}；共 ${snap.scope.count} 条</div>`
    : "";
  $("#snapBanner").innerHTML = (snap.desen
    ? "📄 这是一份脱敏快照：姓名、电话已脱敏，文件中不含任何明文个人信息，可安全分享。"
    : "⚠️ 这是一份「不脱敏」快照：包含明文姓名、电话等个人信息，仅可分享给可信接收方。") + scopeHtml;
  // 快照为只读分享件：隐藏上传、文件管理、导出、再次快照等按钮
  // 「已加载文件」条：新快照生成时已整条摘除；旧快照（文件里还有这条）这里兜底藏住。
  // 光加 .hidden 类不够 —— .filebar{display:flex} 与 .hidden 同优先级且排在后面会把它盖掉，
  // 所以补了 .filebar.hidden 规则，并对旧快照再上一道行内 display:none。
  const fb = document.querySelector(".filebar");
  if (fb) { fb.classList.add("hidden"); fb.style.display = "none"; }
  ["#exportDesenBtn", "#exportPlainBtn", "#snapshotDesenBtn", "#snapshotPlainBtn", "#tutBtn"]
    .forEach(s => { const el = $(s); if (el) el.classList.add("hidden"); });
  tutHideCoach(false);   // 快照是只读分享件，不该出现「第一次使用？」引导气泡
  // 快照不提供「是否脱敏 / 脱敏方式」切换：脱敏口径已在生成时固化，
  // 新快照生成阶段就摘除了该控件，这里再兜底移除一次，保证旧快照打开后同样看不到这些按钮。
  document.querySelectorAll(".desen-tog").forEach(el => el.remove());
  // 同理：快照是只读分享件，不提供「分析小结」（新快照生成时已摘除，这里兜底旧快照）
  document.querySelectorAll("#reportCard").forEach(el => el.remove());
  // 「抓取列」：新快照生成时按钮与面板已摘除，这里兜底旧快照；
  // 列定义改从快照自带的那份读（记录里没有 _cols 可查）。
  ["#extraColBtn", "#extraColPanel"].forEach(s => { const el = $(s); if (el) el.remove(); });
  // 面板内的「导出」也要兜底移除：快照剥掉了 xlsx/exceljs，点下去只会弹「导出失败」
  document.querySelectorAll(".ms-tools .ms-exp").forEach(el => el.remove());
  CURRENT.global = build_summary(STORE.records);
  renderGlobal(CURRENT.global);
  $("#board").classList.remove("hidden");
  state.page = 1;
  refresh();
}

/* ============ 使用方法教程（聚光灯引导式 onboarding） ============ */
// 素材是一份内置的「虚构」随访表，走与真实上传**完全相同**的解析路径
//（SheetJS 生成 xlsx → File → Pipeline.processFiles），所以教程里看到的分布、
//  状态判定、根本原因分桶都是真实算出来的，映射规则演进时教程不会失真。
const DEMO_HEADERS = ["患者姓名", "联系电话", "药品名称", "适应症", "确诊医院",
  "末次购药日期", "累计用药数量", "末次购药数量", "药店名称", "执行人",
  "任务状态", "执行时间", "用药周期状态", "未按计划持续用药原因", "用药依从性", "备注"];
const DEMO_SHEET = "入组随访（示例）";
const DEMO_FILE = "示例数据_入组随访（虚构，仅供教程）.xlsx";
const DEMO_DRUGS = ["百泽安", "百悦泽", "索托克拉"];
const DEMO_HOSPS = ["示例市第一医院", "示例市中心医院", "示例市人民医院"];
const DEMO_PHARMS = ["阳光大药房（示例）", "康泰药房（示例）", "惠民药房（示例）"];
const DEMO_EXECS = ["张护士", "李药师", "王随访"];
const DEMO_INDICATIONS = ["非小细胞肺癌", "肝细胞癌", "尿路上皮癌", "套细胞淋巴瘤", "华氏巨球蛋白血症"];
const DEMO_REMARKS = [
  "患者询问下次复查时间，已告知",
  "自述近期食欲一般，已建议复诊时反馈医生",
  "",
  "已提醒按时用药并做好记录",
  "",
  "家属代为接听，表示会按医嘱继续执行",
];
// 计划表：period 写入「用药周期状态」列（enrollment 来源的关键列），
// reason 写入「未按计划持续用药原因」→ 会被自动归入 13 个根本原因分桶之一。
function demoPlan() {
  return [
    { period: "按计划持续用药", n: 26, reason: "" },
    { period: "减量用药", n: 4, reason: "患者自行减少用药剂量，自觉症状缓解" },
    { period: "减量用药", n: 4, reason: "遵医嘱减量，因血象指标偏低" },
    { period: "推迟购药", n: 4, reason: "未到用药时间，用药周期尚未开始" },
    { period: "当期未复购", n: 4, reason: "患者自述购药不方便，家离门店较远" },
    { period: "持续用药中--流失", n: 5, reason: "家属反馈多次联系不上患者" },
    { period: "完全停用", n: 3, reason: "出现皮疹，患者不耐受而停药" },
    { period: "当期随访确认脱落", n: 3, reason: "经济负担较重，暂时停止用药" },
    { period: "停药----脱落", n: 2, reason: "病情稳定，已按疗程结束用药" },
    { period: "停药----脱落", n: 2, reason: "复查提示疗效不佳，患者想更换方案" },
    // 无「用药周期状态」取值 + 任务未执行 → 落到「其他」，用来演示「其他」的细分标注
    { period: "", n: 3, reason: "", task: "待执行" },
  ];
}
function demoRows() {
  const rows = [];
  let n = 0;
  for (const p of demoPlan()) {
    for (let k = 0; k < p.n; k++) {
      n++;
      const empty = !p.period;
      const month = 7 + (n % 3);                 // 跨 7/8/9 三个月，趋势图有 3 个点
      const day = 1 + ((n * 7) % 27);
      const hh = 9 + (n % 8);
      const date = `2026-${String(month).padStart(2, "0")}-${String(day).padStart(2, "0")} `
        + `${String(hh).padStart(2, "0")}:${n % 2 ? "30" : "00"}`;
      // 末次购药日期比随访日早几天（同月内往前推，避免跨月拼接的日期算术）
      const buyDay = Math.max(1, day - 5);
      const buyDate = `2026-${String(month).padStart(2, "0")}-${String(buyDay).padStart(2, "0")}`;
      rows.push([
        "示例患者" + String(n).padStart(2, "0"),
        "138" + String(10000000 + n * 137).slice(-8),
        DEMO_DRUGS[n % 3],
        DEMO_INDICATIONS[n % 5],
        DEMO_HOSPS[n % 3],
        empty ? "" : buyDate,
        empty ? "" : String(3 + (n % 9)),
        empty ? "" : String(1 + (n % 3)),
        DEMO_PHARMS[n % 3],
        DEMO_EXECS[n % 3],
        p.task || "已完成",
        date,
        p.period,
        p.reason || "",
        empty ? "" : (n % 3 === 0 ? "良好" : "一般"),
        empty ? "" : DEMO_REMARKS[n % DEMO_REMARKS.length],
      ]);
    }
  }
  return rows;
}
// 生成一个真实的 .xlsx File 对象（教程里唯一需要外部库的地方）
function buildDemoFile() {
  const ws = XLSX.utils.aoa_to_sheet([DEMO_HEADERS].concat(demoRows()));
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, DEMO_SHEET);
  const buf = XLSX.write(wb, { bookType: "xlsx", type: "array" });
  return new File([buf], DEMO_FILE,
    { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
}
// 不经 xlsx 往返、直接跑归一化（供自动化测试核对示例数据的分布，不参与页面流程）
function demoRecordsDirect() {
  const cols = DEMO_HEADERS.slice();
  const rows = demoRows().map(r => {
    const o = {};
    for (let i = 0; i < r.length; i++) o[i] = window.Pipeline.cellStr(r[i]);
    return o;
  });
  return window.Pipeline.normalizeRows(rows, cols, DEMO_FILE, DEMO_SHEET);
}

const TUT = { on: false, i: 0, steps: [], target: null, snap: null, injected: false,
              demoState: "", coach: null, coachTimer: 0,
              raf: 0, root: null, card: null, masks: null, ring: null, timer: 0 };

function tutSetBox(el, x, y, w, h) {
  el.style.left = x + "px"; el.style.top = y + "px";
  el.style.width = Math.max(0, w) + "px"; el.style.height = Math.max(0, h) + "px";
}
function tutEnsureDom() {
  if (TUT.root) return;
  const root = document.createElement("div");
  root.className = "tut-root hidden";
  ["t", "b", "l", "r"].forEach(k => {
    const d = document.createElement("div");
    d.className = "tut-mask"; d.dataset.k = k; root.appendChild(d);
  });
  const ring = document.createElement("div");
  ring.className = "tut-ring"; root.appendChild(ring);
  document.body.appendChild(root);

  const card = document.createElement("div");
  card.className = "tut-card hidden";
  card.innerHTML =
    '<div class="tut-head"><span class="tut-step"></span><b class="tut-title"></b>' +
      '<button class="tut-x" type="button" title="退出教程">✕</button></div>' +
    '<div class="tut-body"></div><div class="tut-acts hidden"></div>' +
    '<div class="tut-foot"><span class="tut-dots"></span><span class="tut-ctl">' +
      '<button class="tut-prev" type="button">上一步</button>' +
      '<button class="tut-next" type="button">下一步</button>' +
      '<a class="tut-skip">跳过教程</a></span></div>';
  document.body.appendChild(card);

  TUT.root = root; TUT.card = card; TUT.ring = ring;
  TUT.masks = {};
  ["t", "b", "l", "r"].forEach(k => { TUT.masks[k] = root.querySelector('[data-k="' + k + '"]'); });
  card.querySelector(".tut-x").onclick = () => tutEnd("close");
  card.querySelector(".tut-prev").onclick = () => tutGo(TUT.i - 1);
  card.querySelector(".tut-next").onclick = () => tutGo(TUT.i + 1);
  card.querySelector(".tut-skip").onclick = () => tutEnd("skip");
}
// 四块遮罩围出「聚光区」：区内不放置任何元素，所以高亮的目标仍可被直接点选
function tutLayout() {
  if (!TUT.on || !TUT.card) return;
  const vw = window.innerWidth, vh = window.innerHeight, pad = 8;
  const r = TUT.target ? TUT.target.getBoundingClientRect() : null;
  let x = 0, y = 0, w = 0, h = 0;
  if (r && r.width > 2 && r.height > 2) {
    x = Math.max(0, r.left - pad);
    y = Math.max(0, r.top - pad);
    w = Math.min(vw, r.right + pad) - x;
    h = Math.min(vh, r.bottom + pad) - y;
    if (w < 8 || h < 8) { x = y = w = h = 0; }
  }
  const m = TUT.masks;
  if (w && h) {
    tutSetBox(m.t, 0, 0, vw, y);
    tutSetBox(m.b, 0, y + h, vw, vh - (y + h));
    tutSetBox(m.l, 0, y, x, h);
    tutSetBox(m.r, x + w, y, vw - (x + w), h);
    tutSetBox(TUT.ring, x, y, w, h);
    TUT.ring.style.display = "";
  } else {                                   // 无目标 / 目标不可见：整屏压暗
    tutSetBox(m.t, 0, 0, vw, vh);
    tutSetBox(m.b, 0, vh, 0, 0);
    tutSetBox(m.l, 0, vh, 0, 0);
    tutSetBox(m.r, 0, vh, 0, 0);
    TUT.ring.style.display = "none";
  }
  const card = TUT.card;
  // 宽度以 CSS 的 .tut-card 为唯一来源（含 max-width:calc(100vw - 32px) 的窄屏兜底），
  // 这里只读取实际宽度用于定位 —— 之前写死 Math.min(400,…) 并内联 style.width，
  // 会把 CSS 里的宽度改动静默盖掉，是个容易踩的坑。
  const cw = card.offsetWidth || 344;
  const ch = card.offsetHeight || 240;
  let cx, cy;
  if (w && h) {
    cx = Math.min(Math.max(12, x), Math.max(12, vw - cw - 12));
    if (y + h + 16 + ch <= vh - 10) cy = y + h + 16;              // 优先放下方
    else if (y - 16 - ch >= 10) cy = y - 16 - ch;                 // 其次放上方
    else cy = Math.max(10, Math.min(vh - ch - 10, (vh - ch) / 2)); // 都不够就居中
  } else {
    cx = Math.max(12, (vw - cw) / 2);
    cy = Math.max(20, Math.min(vh - ch - 20, (vh - ch) / 2 - 40));
  }
  card.style.left = cx + "px";
  card.style.top = cy + "px";
}
function tutSchedule() {
  if (TUT.raf) return;
  TUT.raf = requestAnimationFrame(() => { TUT.raf = 0; tutLayout(); });
}
// 平滑滚动可能被用户操作/布局变化打断，停在「目标刚好贴住视口边缘」的位置。
// 这里用即时 scrollBy 做一次矫正（不再走动画，避免和正在进行的平滑滚动互相追赶）。
function tutEnsureVisible() {
  if (!TUT.on || !TUT.target) return;
  const vh = window.innerHeight;
  const r = TUT.target.getBoundingClientRect();
  if (r.width < 2 || r.height < 2) return;
  const margin = 96;
  let dy = 0;
  if (r.top < margin && r.bottom < vh - margin) dy = r.top - margin;
  else if (r.bottom > vh - margin) dy = r.bottom - (vh - margin);
  if (dy) {
    const y0 = window.scrollY;
    window.scrollBy(0, dy);
    // 贴到文档顶/底后 scrollY 不再变化，说明已经到头，无需再纠
    if (Math.abs(window.scrollY - y0) < 1) return;
  }
  tutLayout();
}
window.addEventListener("scroll", () => { if (TUT.on) tutSchedule(); }, true);
window.addEventListener("resize", () => { if (TUT.on) tutLayout(); });

function tutToast(msg) {
  let el = document.querySelector(".tut-toast");
  if (!el) { el = document.createElement("div"); el.className = "tut-toast"; document.body.appendChild(el); }
  el.textContent = msg;
  el.classList.add("on");
  clearTimeout(TUT.timer);
  TUT.timer = setTimeout(() => el.classList.remove("on"), 2800);
}

function tutSteps() {
  // 说明卡正文 / 动作按钮都允许写成函数：进入该步时才求值，因此能反映「此刻」的真实数据状态。
  // 文案原则（用户要求）：**一眼看完**。每步一句话，最多补半句；凡「能点」的地方
  // 直接写「此处可以点击筛选」，不解释原理、不铺陈背景。
  const demoLine = () => {
    if (TUT.demoState === "ready") {
      const nDrug = Object.keys(build_summary(STORE.records).by_drug || {}).length;
      return `<br><span class="tut-muted">✅ 已为你加载示例数据（${STORE.records.length} 条 / ${nDrug} 品种），结束即清空。</span>`;
    }
    if (TUT.demoState === "user") {
      return `<br><span class="tut-muted">你已经有数据，教程直接在你的数据上演示。</span>`;
    }
    if (TUT.demoState === "fail") {
      return `<br><span style="color:#b91c1c">⚠️ 示例数据加载失败，请点「重试加载示例数据」。</span>`;
    }
    return "";
  };
  const steps = [
    { sel: null, t: "欢迎使用随访数据看板",
      body: `纯本地运行，数据不上传。<br>用一份<b>虚构示例数据</b>快速过一遍功能，Esc 可退出。` },

    { sel: "#drop", t: "上传入口",
      body: () => `拖入表格，或点「选择文件」。<br><b>可一次导入多个文件</b>，结构不同会自动整合。${demoLine()}`,
      acts: () => TUT.demoState === "fail" ? [{
        label: "重试加载示例数据", primary: true,
        fn: async () => { await tutEnsureDemoData(); await tutGo(TUT.i); },
      }] : [] },

    { sel: ".filebar", t: "已加载的文件",
      body: `一个标签 = 一个文件及其记录数；右侧「清空全部」一键复位。` },

    { sel: "#globalRow", t: "全局概览",
      body: `这批数据的整体画像：总量、四态构成、来源、完成情况。` },

    { sel: "#summary", t: "用药状态卡片",
      body: `此处可以点击筛选：点卡片按状态筛选，再点一次取消。` },

    { sel: "#subtypeBar", t: "点选后的联动",
      before: async () => {
        state.status = new Set(["不规范用药"]); state.subtype = null; state.page = 1;
        await refresh();
      },
      body: `已替你点了「<b>不规范用药</b>」：卡片选中，图表与明细同步收窄，并多出一行细分类型。` },

    { sel: ".charts", t: "图表区",
      before: async () => { state.status = new Set(); state.subtype = null; state.page = 1; await refresh(); },
      body: `此处可以点击筛选：每张卡里的<b>条形</b>都是按钮。` },

    { sel: "#drugChart", t: "按品种筛选",
      body: `此处可以点击筛选：点品种只看该药品。<br>先筛好再下载快照，对方就只拿到这个品种。` },

    { sel: "#reasonCard", t: "停药／减量根本原因",
      body: `此处可以点击筛选：自由填写的原因已自动归为 13 类，点条形下钻。` },

    { sel: ".filterbar", t: "统一筛选栏",
      body: `此处可以点击筛选：药品、医院、药店、执行人、原因、时间，均可多选。` },

    { sel: "#reportCard", t: "分析小结",
      body: `此处可以选择品种：勾选要汇报的品种，小结按品种分段，再一键复制。` },

    { sel: "#colPanel", t: "两种视角 + 列显隐",
      before: async () => { $("#colPanel").classList.remove("hidden"); },
      body: `「明细 / 患者聚合」随时切换；下面可自选显示哪些列。` },

    { sel: "#detailView", t: "明细表",
      before: async () => { $("#colPanel").classList.add("hidden"); },
      body: `点一行展开该条记录的结构化原文。` },

    { sel: ".fb-export", t: "导出与分享",
      body: `导出 Excel 明细，或下载可离线打开的单文件网页快照（按当前筛选范围）。` },

    { sel: null, t: "记住了",
      body: `<b>卡片、条形、下拉都能点，点完所有数字都会跟着变。</b>` },
  ];
  // 除「欢迎」外，每一步都在讲「已加载数据之后」的看板 —— 统一标记 needData：
  // 任何一步在无数据状态下进入（键盘 ←/→ 跳步、或数据被清空）都会先自动补上示例数据，
  // 从根上杜绝「整屏只有上传框、看不到任何功能」的空教程。
  return steps.map((s, k) => (k >= 1 ? Object.assign({ needData: true }, s) : s));
}

async function tutGo(i) {
  if (!TUT.on) return;
  if (i < 0) i = 0;
  if (i >= TUT.steps.length) return tutEnd("done");
  TUT.i = i;
  const st = TUT.steps[i];
  // 自愈：这一步要在「有数据的看板」上讲解，但当前一条记录都没有 —— 先补上内置示例数据，
  // 否则聚光灯会框在一个空的看板上（这正是此前教程看起来"只有上传按钮"的原因）。
  if (st.needData && !STORE.records.length) {
    try { await tutEnsureDemoData(); } catch (e) { console.warn("示例数据准备失败", e); }
    try { TUT.steps = tutSteps(); } catch (_) {}   // 重新求值，让文案带上最新数据量
  }
  if (typeof st.before === "function") {
    try { await st.before(); } catch (e) { console.warn("教程步骤预处理失败", e); }
  }
  TUT.target = st.sel ? document.querySelector(st.sel) : null;
  if (TUT.target && typeof TUT.target.scrollIntoView === "function") {
    try { TUT.target.scrollIntoView({ block: "center", inline: "nearest", behavior: "smooth" }); } catch (_) {}
  }
  const c = TUT.card;
  c.querySelector(".tut-step").textContent = "第 " + (i + 1) + " / " + TUT.steps.length + " 步";
  c.querySelector(".tut-title").textContent = st.t;
  c.querySelector(".tut-body").innerHTML =
    (typeof st.body === "function" ? st.body() : (st.body || ""));
  const acts = c.querySelector(".tut-acts");
  acts.innerHTML = "";
  const actList = (typeof st.acts === "function" ? st.acts() : st.acts) || [];
  if (actList.length) {
    acts.classList.remove("hidden");
    actList.forEach(a => {
      const b = document.createElement("button");
      b.type = "button";
      b.className = "tut-actbtn" + (a.primary ? " primary" : "");
      b.textContent = a.label;
      b.onclick = async () => {
        const old = b.textContent;
        b.disabled = true; b.textContent = "处理中…";
        try { await a.fn(); }
        catch (e) { alert("操作失败：" + (e && e.message ? e.message : e)); }
        finally { if (b.isConnected) { b.disabled = false; b.textContent = old; } }
      };
      acts.appendChild(b);
    });
  } else {
    acts.classList.add("hidden");
  }
  c.querySelector(".tut-dots").innerHTML =
    TUT.steps.map((_, k) => '<i class="tut-dot' + (k === i ? " on" : "") + '"></i>').join("");
  c.querySelector(".tut-prev").disabled = (i === 0);
  c.querySelector(".tut-next").textContent = (i === TUT.steps.length - 1) ? "完成" : "下一步";
  TUT.root.classList.remove("hidden");
  c.classList.remove("hidden");
  tutLayout();
  // scrollIntoView 是平滑滚动，途中位置在变：多补几次布局，让聚光区跟住目标，
  // 并在动画大致结束后做一次「别贴住视口边缘」的矫正。
  [60, 180, 340].forEach(d => setTimeout(() => { if (TUT.on && TUT.i === i) tutLayout(); }, d));
  [520, 760].forEach(d => setTimeout(() => { if (TUT.on && TUT.i === i) tutEnsureVisible(); }, d));
}

function tutSnapshotState() {
  return {
    status: [...state.status], subtype: state.subtype,
    drugs: [...state.drugs], hospitals: [...state.hospitals], pharmacies: [...state.pharmacies],
    executors: [...state.executors], reasons: [...state.reasons],
    reportDrugs: state.reportDrugs ? [...state.reportDrugs] : null,
    start: state.start, end: state.end, q: state.q, page: state.page, view: state.view,
    search: $("#searchInput").value, sd: $("#startDate").value, ed: $("#endDate").value,
  };
}
async function tutRestoreState() {
  const s = TUT.snap;
  if (!s) return;
  state.status = new Set(s.status); state.subtype = s.subtype || null;
  state.drugs = new Set(s.drugs); state.hospitals = new Set(s.hospitals || []);
  state.pharmacies = new Set(s.pharmacies);
  state.executors = new Set(s.executors); state.reasons = new Set(s.reasons);
  state.reportDrugs = s.reportDrugs ? new Set(s.reportDrugs) : null;
  state.start = s.start; state.end = s.end; state.q = s.q;
  state.page = s.page; state.view = s.view || "detail";
  $("#searchInput").value = s.search; $("#startDate").value = s.sd; $("#endDate").value = s.ed;
  $("#colPanel").classList.add("hidden");
  syncViewBtns();
  await refresh();
}
// 生成并解析内置示例数据。返回是否成功（不再弹 alert：教程里自动加载时打断体验，
// 失败由调用方在说明卡里以「重试」按钮呈现）。
async function tutLoadDemo() {
  showLoading("正在生成示例数据并解析…");
  let ok = false;
  try {
    const n = await ingestFiles([buildDemoFile()], { tutorial: true });
    ok = !!n;
    if (ok) TUT.injected = true;
  } finally {
    hideLoading();
  }
  if (ok) await new Promise(r => setTimeout(r, 120));
  return ok;
}

// 教程必须「有数据」才有内容可讲：没有任何数据时自动补上内置示例数据。
// 用户自己已经加载过数据时**绝不注入**（教程直接跑在他的真实数据上）。
// 返回值写入 TUT.demoState，供说明卡动态渲染：ready=已加载示例 / user=用户自有数据 / fail=失败
async function tutEnsureDemoData() {
  if (STORE.records.length) return (TUT.demoState = "user");
  if (TUT.injected) return (TUT.demoState = "ready");
  try {
    await tutLoadDemo();
    TUT.demoState = TUT.injected ? "ready" : "fail";
  } catch (e) {
    console.warn("示例数据加载失败", e);
    TUT.demoState = "fail";
  }
  if (TUT.demoState === "fail") console.warn("教程示例数据不可用，将退化为无数据的讲解");
  return TUT.demoState;
}
async function tutClearDemo() {
  if (!TUT.injected) return false;
  TUT.injected = false;
  if (!STORE.records.some(r => r._tutorial)) return false;
  STORE.records = STORE.records.filter(r => !r._tutorial);
  STORE.files = STORE.files.filter(f => !f._tutorial);
  if (!STORE.records.length) {
    STORE.seq = 0;
    CURRENT = { summary: null, global: null };
    DATA = { rows: [], patients: [] };
    $("#board").classList.add("hidden");
    $("#fileChips").innerHTML = "";
  } else {
    CURRENT.global = build_summary(STORE.records);
    renderGlobal(CURRENT.global);
    renderFiles(STORE.files);
    await refresh();
  }
  return true;
}
async function tutStart() {
  tutEnsureDom();
  closeAllPopovers();
  tutHideCoach(true);       // 教程一开始就收起引导气泡，并记为「已看过」，不再重复打扰
  TUT.snap = tutSnapshotState();
  TUT.injected = false;
  // 已有数据 → 教程直接跑在用户自己的数据上（绝不注入示例数据）；没有数据 → 进入第 2 步时自动补上
  TUT.demoState = STORE.records.length ? "user" : "";
  TUT.steps = tutSteps();
  TUT.on = true;
  await tutGo(0);
}
async function tutEnd(reason) {
  if (!TUT.on) return;
  TUT.on = false;
  TUT.target = null;
  if (TUT.root) TUT.root.classList.add("hidden");
  if (TUT.card) TUT.card.classList.add("hidden");
  closeAllPopovers();
  try { await tutRestoreState(); } catch (e) { console.warn(e); }
  let cleared = false;
  try { cleared = await tutClearDemo(); } catch (e) { console.warn(e); }
  if (reason === "done") {
    tutToast(cleared ? "教程结束 · 示例数据已清空" : "教程结束，随时可以再点标题右边的按钮重看");
    if (cleared) { try { window.scrollTo({ top: 0, behavior: "smooth" }); } catch (_) {} }
  }
}
/* ===== 教程入口的「可发现性」：首次访问引导气泡（coach mark） =====
   按钮上只写「使用方法教程」，用户仍不知道点了会发生什么。按成熟的 onboarding 做法：
   1) 按钮本身换成「▶ 播放图标 + 时长副标签」的通用语汇（▶ = 开始一段引导）；
   2) 首次访问且还没有数据时，在按钮下方弹一个锚定小气泡，写清楚点击后会怎样，
      给「开始教程 / 以后再说」两个出口；看过一次后写入 localStorage，不再打扰。 */
const TUT_SEEN_KEY = "followup_dashboard_tut_seen_v1";
function lsHas(k) { try { return !!localStorage.getItem(k); } catch (_) { return false; } }
function lsSet(k, v) { try { localStorage.setItem(k, v); } catch (_) {} }
function markTutSeen() {
  lsSet(TUT_SEEN_KEY, "1");
  const btn = $("#tutBtn");
  if (btn) btn.classList.remove("is-new");
}

function tutBuildCoach() {
  if (TUT.coach) return TUT.coach;
  const el = document.createElement("div");
  el.className = "tut-coach hidden";
  el.setAttribute("role", "dialog");
  el.innerHTML =
    '<h4><span class="dot"></span>第一次使用？</h4>' +
    '<p>用<b>虚构示例数据</b>带你快速过一遍全部功能，每一步用聚光灯框出位置。</p>' +
    '<div class="tut-coach-btns">' +
      '<button class="tut-coach-go" type="button">▶ 开始教程</button>' +
      '<button class="tut-coach-later" type="button">以后再说</button>' +
    '</div>';
  document.body.appendChild(el);
  el.querySelector(".tut-coach-go").onclick = () => { tutHideCoach(true); tutStart(); };
  el.querySelector(".tut-coach-later").onclick = () => { tutHideCoach(true); markTutSeen(); };
  TUT.coach = el;
  return el;
}

function tutPlaceCoach() {
  const btn = $("#tutBtn"), el = TUT.coach;
  if (!btn || !el) return;
  const r = btn.getBoundingClientRect();
  const w = el.offsetWidth || 296;
  el.style.left = Math.max(12, Math.min(r.left, window.innerWidth - w - 12)) + "px";
  el.style.top = (r.bottom + 12) + "px";
}

// sticky=true 表示「用户已经知道这个入口了」，顺带记为已看过
function tutHideCoach(sticky) {
  if (TUT.coachTimer) { clearTimeout(TUT.coachTimer); TUT.coachTimer = 0; }
  if (TUT.coach) { TUT.coach.classList.remove("on"); TUT.coach.classList.add("hidden"); }
  if (sticky) markTutSeen();
}

function tutMaybePrompt() {
  TUT.coachTimer = 0;
  // 只在「第一次来、还没有数据、不在快照里」时提示；已经在用工具的人不打扰
  if (SNAP_MODE || TUT.on || lsHas(TUT_SEEN_KEY) || STORE.records.length) return;
  const btn = $("#tutBtn");
  if (!btn || btn.classList.contains("hidden")) return;
  btn.classList.add("is-new");
  const el = tutBuildCoach();
  tutPlaceCoach();
  el.classList.remove("hidden");
  requestAnimationFrame(() => el.classList.add("on"));
}

function scheduleCoachPrompt() {
  if (TUT.coachTimer) return;
  TUT.coachTimer = setTimeout(tutMaybePrompt, 900);
}
if (document.readyState === "complete") scheduleCoachPrompt();
else window.addEventListener("load", scheduleCoachPrompt);

$("#tutBtn").onclick = () => { if (TUT.on) { tutEnd("close"); } else { tutStart(); } };
window.addEventListener("resize", () => {
  if (TUT.coach && !TUT.coach.classList.contains("hidden")) tutPlaceCoach();
});
document.addEventListener("keydown", e => {
  if (!TUT.on) {
    if (e.key === "Escape" && TUT.coach && !TUT.coach.classList.contains("hidden")) tutHideCoach(true);
    return;
  }
  if (e.key === "Escape") { e.preventDefault(); tutEnd("close"); }
  else if (e.key === "ArrowRight" || e.key === "Enter") { e.preventDefault(); tutGo(TUT.i + 1); }
  else if (e.key === "ArrowLeft") { e.preventDefault(); tutGo(TUT.i - 1); }
});

// 调试/测试用：暴露核心计算与快照接口
window.AppCore = { loadSnapshot, build_summary, filter_records, patientsAgg, summaryLocal, STORE,
  REPORT, reportText, reportDrugBlock, renderReport, copyToClipboard, currentKw,
  reportDrugsOf, reportSelection, reportDemoText, buildReportMs, REPORT_DEMO_HINT, REPORT_DEMO_RANGE,
  clampReportBody, measureTextOffsetTop, RC_BLOCKS_SHOWN,
  facetRows, facetFileName, doFacetExport, REASON_META_NOTE,
  buildMs, loadSummary,
  refresh, renderGlobal, renderFiles,   // 供回归/截图脚本在无文件上传的情况下直接驱动页面
  // 「抓取列」：供回归核对分组/取值/导出列与快照还原
  extraTables, activeExtraCols, renderExtraColPanel, extraColLabel, colLetter, xcolNonEmpty,
  exportColsNow, exportValOf, XCOL_PREFIX, XCOL_STAT,
  tutStart, tutGo, tutEnd, tutLoadDemo, tutEnsureDemoData, tutClearDemo, tutMaybePrompt, tutHideCoach,
  TUT, TUT_SEEN_KEY,
  buildDemoFile, demoRows, demoRecordsDirect, DEMO_HEADERS, DEMO_FILE };
})();
