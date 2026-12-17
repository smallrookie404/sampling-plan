(function () {
  "use strict";

  const L = window.SamplingLogic;
  // 轻量列结构（同步）；内置危害因素库较大（~125KB），首次用库时按需加载
  const DEFAULT_DATA = window.SamplingData;
  // 内置危害因素库缓存键：v2 起与线上参考库同源同步（scripts/sync-library.mjs），
  // 升版可让旧浏览器里的 v1 旧库缓存自动失效，避免新内置库被旧缓存永久遮蔽。
  const DEFAULT_LIBRARY_KEY = "samplingPlanLibraryDefaults_v2";

  // 共享工具（脚本懒加载 / 转义 / 列表结构兼容）：见 js/util.js
  const U = window.SamplingUtil;
  const loadScript = U.loadScript;

  // xlsx 读写模块（jszip + xlsxio）改为按需加载：首次导入/导出时才加载，加快页面启动
  let X = null;
  let xlsxPromise = null;

  // 内置危害因素库懒加载；localStorage 缓存 + 脚本兜底
  let libDefaultsPromise = null;
  function ensureLibraryDefaults() {
    if (libDefaultsPromise) return libDefaultsPromise;
    libDefaultsPromise = (async () => {
      try {
        const cached = localStorage.getItem(DEFAULT_LIBRARY_KEY);
        if (cached) {
          const obj = JSON.parse(cached);
          if (obj && Array.isArray(obj.hazardFactors) && obj.hazardFactors.length) {
            return obj;
          }
        }
      } catch {}
      try {
        await loadScript("js/data-library.js");
        if (window.SamplingLibrary && Array.isArray(window.SamplingLibrary.hazardFactors)) {
          const obj = { hazardFactors: window.SamplingLibrary.hazardFactors };
          try { localStorage.setItem(DEFAULT_LIBRARY_KEY, JSON.stringify(obj)); } catch {}
          return obj;
        }
      } catch {}
      return { hazardFactors: [] }; // 加载失败：空库兜底
    })();
    return libDefaultsPromise;
  }
  function ensureXlsx() {
    if (X) return Promise.resolve(X);
    if (window.SamplingXlsx) { X = window.SamplingXlsx; return Promise.resolve(X); }
    if (!xlsxPromise) {
      xlsxPromise = (async () => {
        await loadScript("js/jszip.min.js");
        await loadScript("js/xlsxio.js");
        X = window.SamplingXlsx;
        if (!X) throw new Error("xlsx 模块加载失败");
        return X;
      })();
    }
    return xlsxPromise;
  }

  // ---------- 列定义 ----------
  const INPUT_COLS = L.INPUT_COLS; // A..V（V 为录入区备注列）
  const COMPUTED_COLS = L.COMPUTED_COLS; // W..BI
  const MANUAL_COLS = L.MANUAL_COLS;
  const OVERRIDE_COLS = L.OVERRIDE_COLS;
  const TEXT_OVERRIDE_COLS = L.TEXT_OVERRIDE_COLS || ["BI"];
  const SELECT_COLS = new Set(["Y", "Z", "AO", "AR", "U", "BH"]); // 下拉单元格列（AI/AJ 已改为普通文本格）
  // 录入区下拉联想选项：作业方式 / 采样方式（datalist，可手动录入）
  const ZUOYE_FS = ["手工作业", "半手工作业", "自动化作业"];
  const CAIYANG_FS = ["定点", "个体"];
  const NUM_COLS = new Set(["E", "F", "G", "H", "I", "AA", "AB", "AG", "AH", "AY", "AZ", "BA", "BB"]);
  // 显示顺序：A..M → V（备注，位于“是否采样”后面）→ N..U → W..BI
  const ALL_COLS = [
    ...INPUT_COLS.slice(0, 13),
    "V",
    ...INPUT_COLS.slice(13, 21),
    ...COMPUTED_COLS,
  ]; // 61 列
  const MAIN_HEADERS = DEFAULT_DATA.mainHeaders; // A..U + "" 分隔列 + W..BI
  const HEADERS = [
    ...MAIN_HEADERS.slice(0, 13),
    "备注",
    ...MAIN_HEADERS.slice(13, 21),
    ...MAIN_HEADERS.slice(22),
  ]; // 61 项，与 ALL_COLS 一一对应
  const ROW_H = 30;
  const MIN_ROW_H = 24;
  const MAX_ROW_H = 300;
  const MIN_COL_W = 30;
  const MAX_COL_W = 600;

  const colIdx = (letter) => ALL_COLS.indexOf(letter);
  // 各列宽度（Excel 字符单位近似）
  const COL_W = ALL_COLS.map((c) => {
    const w = {
      A: 12, B: 12, C: 10, D: 18, E: 9, F: 9, G: 9, H: 7, I: 8, J: 16,
      K: 14, L: 12, M: 8, N: 8, O: 9, P: 8, Q: 8, R: 11, S: 13, T: 11,
      U: 10, V: 14, W: 12, X: 12, Y: 9, Z: 16, AA: 10, AB: 9, AC: 12,
      AD: 11, AE: 13, AF: 11, AG: 12, AH: 12, AI: 12, AJ: 12, AK: 11,
      AL: 12, AM: 20, AN: 20, AO: 12, AP: 11, AQ: 11, AR: 9, AS: 11,
      AT: 9, AU: 9, AV: 8, AW: 10, AX: 10, AY: 11, AZ: 10, BA: 9,
      BB: 9, BC: 9, BD: 12, BE: 14, BF: 8, BG: 8, BH: 8, BI: 18,
    }[c];
    return w || 10;
  });
  const COMPUTED_HEADERS = COMPUTED_COLS.map((c) => HEADERS[colIdx(c)]);
  const COMPUTED_WIDTHS = COMPUTED_COLS.map((c) => COL_W[colIdx(c)]);

  // ---------- 列宽自适应（按浏览器实际文字宽度测量） ----------
  const measureCtx = (() => {
    const c = document.createElement("canvas");
    return c.getContext("2d");
  })();
  const CELL_FONT = "'Microsoft YaHei','PingFang SC','Segoe UI','Arial',sans-serif";
  const measureCache = new Map(); // 列宽测量缓存：同一文本只测量一次

  function measureTextWidth(text, sizePx, bold) {
    const key = (bold ? "b" : "n") + "|" + sizePx + "|" + String(text);
    const hit = measureCache.get(key);
    if (hit !== undefined) return hit;
    measureCtx.font = `${bold ? "bold " : ""}${sizePx}px ${CELL_FONT}`;
    const w = measureCtx.measureText(String(text)).width;
    if (measureCache.size > 30000) measureCache.clear(); // 防缓存无限增长
    measureCache.set(key, w);
    return w;
  }

  function columnWidths(cols, getHeader, getValue, rowsList, dataSize, headerSize, min, max, pad) {
    return cols.map((_, i) => {
      let w = measureTextWidth(getHeader(i), headerSize, true) + pad + 2;
      for (const r of rowsList) {
        const v = getValue(r, i);
        if (v === "" || v === null || v === undefined) continue;
        const t = String(v);
        if (t.length > 60) continue; // 超长文本由省略号处理，避免列宽失控
        const cw = measureTextWidth(t, dataSize, false) + pad;
        if (cw > w) w = cw;
      }
      return Math.max(min, Math.min(max, Math.ceil(w)));
    });
  }

  // 按内容计算主表各列所需宽度（“自动调整”按钮使用）
  function computeGridWidths() {
    const w = columnWidths(
      ALL_COLS,
      (i) => HEADERS[i],
      (r, i) => {
        const c = ALL_COLS[i];
        if (INPUT_COLS.includes(c)) return r.input[c];
        if (MANUAL_COLS.includes(c)) return r.manual[c];
        return r.values[c];
      },
      rows,
      12,
      11.5,
      56,
      380,
      14
    );
    // 下拉单元格额外预留右侧箭头空间，文字完整显示不被截断
    ALL_COLS.forEach((c, i) => { if (SELECT_COLS.has(c)) w[i] += 24; });
    return w;
  }

  // 应用当前列宽（手动拖动或自动调整后的缓存值；首次启动按内容计算一次）
  function applyGridWidths() {
    const w = colWidths || (colWidths = computeGridWidths());
    $("grid-cols").innerHTML =
      "<col style='width:42px'>" + w.map((x) => `<col style="width:${x}px">`).join("");
    // 前四列（车间/岗位/工种/点位/接害因素）与行号列锁定：设置各锁定列的 left 偏移
    const rownoW = 42;
    gridWrap.style.setProperty("--sticky-a", rownoW + "px");
    gridWrap.style.setProperty("--sticky-b", rownoW + w[0] + "px");
    gridWrap.style.setProperty("--sticky-c", rownoW + w[0] + w[1] + "px");
    gridWrap.style.setProperty("--sticky-d", rownoW + w[0] + w[1] + w[2] + "px");
  }

  function applyHazardWidths() {
    const w = columnWidths(
      HAZARD_KEYS,
      (i) => HAZARD_HEADERS[i],
      (h, i) => h[HAZARD_KEYS[i]],
      hazardFactors,
      12,
      12,
      60,
      360,
      14
    );
    $("hazard-cols").innerHTML =
      "<col style='width:42px'>" + w.map((x) => `<col style="width:${x}px">`).join("");
  }

  // ---------- 状态 ----------
  let rows = [];
  let rowHeights = []; // 每行高度（px），与 rows 一一对应；默认 ROW_H，可手动拖动或“自适应行距”调整
  let colWidths = null; // 列宽（px），与 ALL_COLS 一一对应；手动拖动或“自动调整”时更新
  let hazardFactors = [];
  let selectedRow = -1;
  let selectedHazard = -1;
  let activeTab = "main";

  const $ = (id) => document.getElementById(id);
  const gridWrap = $("grid-wrap");
  const gridBody = $("grid-body");
  const gridHead = $("grid-head");

  // ---------- 行模型 ----------
  function blankRow() {
    const input = {};
    for (const c of INPUT_COLS) input[c] = "";
    const manual = {};
    for (const c of MANUAL_COLS) manual[c] = "";
    return { input, manual, overridden: {}, values: {}, errors: {} };
  }

  function emptyGrid(n = 50) {
    rows = [];
    for (let i = 0; i < n; i++) rows.push(blankRow());
    rowHeights = rows.map(() => ROW_H);
    rowOffsets = null;
  }

  // ---------- 表头 ----------
  function buildHead() {
    const groupTh = (label, colSpan) =>
      `<th class="group" colspan="${colSpan}">${label}</th>`;
    const fieldTh = (label, cls, col, extra) => `<th class="field${cls ? " " + cls : ""}"${col ? ` data-c="${col}"` : ""}>${label || "&nbsp;"}${extra || ""}</th>`;
    let groupHtml = `<th class="corner sticky-corner" rowspan="2" style="width:40px">行</th>`;
    groupHtml += groupTh("录 入 区", INPUT_COLS.length);
    groupHtml += groupTh("自动计算区（与原表 W~BI 列一致）", COMPUTED_COLS.length);
    let fieldHtml = "";
    for (const c of ALL_COLS) {
      const cls = c === "A" ? "sticky-col-a" : c === "B" ? "sticky-col-b" : c === "C" ? "sticky-col-c" : c === "D" ? "sticky-col-d" : "";
      // 筛选模式下每列表头显示下拉箭头（与危害因素库/调查表一致）；有激活筛选的列高亮，打开弹层的列为蓝色选中态
      let extra = "";
      if (gridFilterMode) {
        const active = gridFilter[c] && gridFilter[c].size > 0;
        const open = gridFilterCi === c;
        extra = `<button class="th-filter${active ? " active" : ""}${open ? " open" : ""}" data-col="${c}" title="筛选本列">▼</button>`;
      }
      fieldHtml += fieldTh(HEADERS[colIdx(c)], cls, c, extra);
    }
    gridHead.innerHTML =
      `<tr class="group-row">${groupHtml}</tr>` +
      `<tr class="field-row">${fieldHtml}</tr>`;
  }

  // ---------- 单元格渲染 ----------
  function cellClass(col) {
    if (OVERRIDE_COLS.includes(col)) return "override";
    if (TEXT_OVERRIDE_COLS.includes(col)) return "override";
    if (MANUAL_COLS.includes(col)) return "manual";
    if (COMPUTED_COLS.includes(col)) return "computed";
    return "";
  }

  function cellHtml(row, idx, col) {
    let cls = cellClass(col);
    if (col === "A") cls += " sticky-col-a";
    else if (col === "B") cls += " sticky-col-b";
    else if (col === "C") cls += " sticky-col-c";
    else if (col === "D") cls += " sticky-col-d";
    const num = NUM_COLS.has(col) ? " cell-num" : "";
    let inner;
    if (OVERRIDE_COLS.includes(col)) {
      inner = selectHtml(col, row.values[col], row.overridden[col] === true);
    } else if (col === "U") {
      inner = selectHtml(col, row.input[col], false, true);
    } else if (col === "R" || col === "S") {
      // 岗位工作班制 / 岗位班制数：下拉联想 + 可手动录入（支持复制粘贴）
      const dl = col === "R" ? ' list="banzhi-r-dl"' : ' list="banzhi-s-dl"';
      inner = `<input data-c="${col}"${dl} value="${escAttr(fmt(row.input[col]))}">`;
    } else if (MANUAL_COLS.includes(col)) {
      if (col === "BH") {
        inner = selectHtml(col, row.manual[col], false, true);
      } else {
        inner = `<input data-c="${col}" value="${escAttr(fmt(row.values[col] ?? row.manual[col]))}">`;
      }
    } else if (TEXT_OVERRIDE_COLS.includes(col)) {
      inner = `<input data-c="${col}" value="${escAttr(fmt(row.values[col]))}">`;
    } else if (COMPUTED_COLS.includes(col)) {
      // 只读计算列用纯文本而非 input：行数多时常驻输入框节点拖慢渲染（卡顿主因）
      inner = `<div class="computed-text" data-c="${col}">${escHtml(fmt(row.values[col]))}</div>`;
    } else {
      // D 接害因素 / L 作业方式 / N 采样方式 / O 岗位性质：下拉联想 + 可手动录入
      const dlMap = { D: "hazard-dl", L: "zuoye-dl", N: "caiyang-dl", O: "gangwei-dl" };
      const dl = dlMap[col] ? ` list="${dlMap[col]}"` : "";
      inner = `<input data-c="${col}"${dl} value="${escAttr(fmt(row.input[col]))}">`;
    }
    return `<td class="${cls}${num}" data-r="${idx}" data-c="${col}">${inner}</td>`;
  }

  function selectHtml(col, value, isOverride, editable) {
    const options = {
      R: ["", ...L.BANZHI_R],
      S: ["", ...L.BANZHI_S],
      U: ["", ...L.TILI_LD],
      Y: ["", ...L.GANGWEI_XZ],
      Z: ["", ...L.JIECHU_LX],
      AO: ["", ...L.SHI_FOU],
      AR: ["", ...L.JIANCE_FS],
      BH: ["", ...L.SHI_FOU],
    }[col] || [];
    const cur = value;
    let opts = "";
    if (isOverride) opts += `<option value="">（自动计算）</option>`;
    else opts += `<option value=""></option>`;
    for (const o of options) {
      if (o === "") continue;
      opts += `<option value="${escAttr(o)}"${cur === o ? " selected" : ""}>${escHtml(o)}</option>`;
    }
    return `<select data-c="${col}" ${editable ? "" : ""}>${opts}</select>`;
  }

  function fmt(v) {
    return v === null || v === undefined ? "" : String(v);
  }

  // 转义统一走共享工具（js/util.js）
  const escHtml = U.escHtml;
  const escAttr = U.escAttr;

  // ---------- 主表格 Excel 式列筛选（与危害因素库/调查表一致：列内勾选值「或」，列间「与」；仅影响显示，行号保持原行号） ----------
  // gridFilter: { 列字母: Set(勾选的显示值) }；筛选值取该格的实际显示值（input/manual/覆盖后的 values）
  let gridFilter = {};
  let gridFilterMode = false;
  let gridFilterCi = null; // 当前打开弹层的列字母

  // 生效的筛选条件缓存：rowVisible() 在虚拟滚动的每帧里被调用成百上千次，
  // 原实现每次都 Object.entries(...).filter(...) 新建数组，行数多时是滚动卡顿的一部分。
  let filterEntriesCache = null;
  function activeFilterEntries() {
    if (!filterEntriesCache) {
      filterEntriesCache = Object.entries(gridFilter).filter(([, set]) => set.size > 0);
    }
    return filterEntriesCache;
  }
  // gridFilter 有改动时必须调用（改动点见 applyChecked / 清除本列 / 关闭筛选）
  function invalidateFilterCache() {
    filterEntriesCache = null;
  }

  // 某行某列的实际显示值（优先级与 cellHtml 一致：覆盖值 > 手工值 > 自动值 > 录入值）
  function gridCellText(row, col) {
    if (OVERRIDE_COLS.includes(col)) return fmt(row.values[col] ?? row.manual?.[col] ?? "");
    if (col === "U") return fmt(row.input[col] ?? "");
    if (col === "R" || col === "S") return fmt(row.input[col] ?? "");
    if (MANUAL_COLS.includes(col)) {
      if (col === "BH") return fmt(row.manual[col] ?? "");
      return fmt(row.values[col] ?? row.manual[col] ?? "");
    }
    if (TEXT_OVERRIDE_COLS.includes(col)) return fmt(row.values[col] ?? "");
    if (COMPUTED_COLS.includes(col)) return fmt(row.values[col] ?? "");
    return fmt(row.input[col] ?? "");
  }

  function gridFilteredRows() {
    const entries = activeFilterEntries();
    if (!gridFilterMode || !entries.length) return rows;
    return rows.filter((r) => entries.every(([col, set]) => set.has(gridCellText(r, col))));
  }

  function closeGridFilterPop() {
    const pop = $("grid-filter-pop");
    if (pop) pop.remove();
    if (gridFilterCi) {
      gridFilterCi = null;
      buildHead(); // 移除列箭头的蓝色选中态
    }
    document.removeEventListener("click", gridFilterOutside, true);
  }

  function gridFilterOutside(e) {
    const pop = $("grid-filter-pop");
    if (pop && !pop.contains(e.target) && !e.target.closest(".th-filter")) closeGridFilterPop();
  }

  function openGridFilter(col, anchor) {
    closeGridFilterPop();
    gridFilterCi = col;
    // closeGridFilterPop 会重建表头（移除上一列的选中态），传入的 anchor 此时已脱离文档，
    // getBoundingClientRect() 全为 0 会把弹层定位到左上角；因此重新取当前表头里的箭头按钮
    const freshBtn = gridHead.querySelector(`.th-filter[data-col="${col}"]`);
    if (freshBtn) {
      anchor = freshBtn;
      freshBtn.classList.add("open");
    }
    // 计数基准：其他列筛选后的行（不含本列），与列表实际显示一致
    const others = Object.entries(gridFilter).filter(([k, set]) => k !== col && set.size > 0);
    const base = rows.filter((r) => others.every(([k, set]) => set.has(gridCellText(r, k))));
    const counts = new Map();
    for (const r of base) {
      const v = gridCellText(r, col);
      counts.set(v, (counts.get(v) || 0) + 1);
    }
    const values = [...counts.keys()].sort((a, b) => a.localeCompare(b, "zh-CN"));
    const checked = gridFilter[col] || new Set(values);
    const headerName = HEADERS[colIdx(col)] || col;
    const pop = document.createElement("div");
    pop.id = "grid-filter-pop";
    pop.innerHTML =
      `<div class="hfp-title">筛选（${escHtml(headerName)}）</div>` +
      `<div class="hfp-ops">` +
      `<button type="button" data-op="all">全选</button>` +
      `<button type="button" data-op="none">反选</button>` +
      `<button type="button" data-op="clear">清除本列</button>` +
      `</div>` +
      `<div class="hfp-list">` +
      values.map((v) => {
        const has = checked.has(v);
        return `<label class="hfp-item"><input type="checkbox" value="${escAttr(v)}"${has ? " checked" : ""}/>` +
          `<span class="hfp-val">${v === "" ? "（空）" : escHtml(v)}</span>` +
          `<span class="hfp-cnt">${counts.get(v)}</span></label>`;
      }).join("") +
      `</div>` +
      `<div class="hfp-foot"><button type="button" class="btn small primary" data-op="ok">确定</button>` +
      `<button type="button" class="btn small ghost" data-op="cancel">取消</button></div>`;
    document.body.appendChild(pop);
    const position = () => {
      const r = anchor.getBoundingClientRect();
      pop.style.left = Math.min(r.left, window.innerWidth - 260) + "px";
      pop.style.top = Math.min(r.bottom + 4, window.innerHeight - 320) + "px";
    };
    position();
    // 勾选即时生效；取消则还原打开弹层前的快照
    const snapshot = new Set(checked);
    const applyChecked = () => {
      const cur = new Set([...pop.querySelectorAll(".hfp-item input:checked")].map((el) => el.value));
      if (cur.size === values.length) delete gridFilter[col];
      else gridFilter[col] = cur;
      invalidateFilterCache();
      renderWindow();
      buildHead();
      // 重渲染表头后按钮节点被替换，重新定位弹层
      const btn2 = gridHead.querySelector(`.th-filter[data-col="${col}"]`);
      if (btn2 && gridFilterCi === col) {
        anchor = btn2;
        position();
      }
    };
    pop.addEventListener("change", applyChecked);
    pop.addEventListener("click", (e) => {
      const btn = e.target.closest("button[data-op]");
      if (!btn) return;
      const op = btn.dataset.op;
      if (op === "all" || op === "none") {
        const target = op === "all";
        for (const el of pop.querySelectorAll(".hfp-item input")) el.checked = target;
        applyChecked();
      } else if (op === "clear" || op === "cancel") {
        // 取消/清除本列：还原为打开弹层前的状态
        delete gridFilter[col];
        if (snapshot.size > 0 && snapshot.size < values.length) gridFilter[col] = snapshot;
        invalidateFilterCache();
        closeGridFilterPop();
        renderWindow();
      } else if (op === "ok") {
        applyChecked();
        closeGridFilterPop();
        renderWindow();
      }
    });
    setTimeout(() => document.addEventListener("click", gridFilterOutside, true), 0);
  }

  // 表头筛选箭头点击（事件委托在 thead 上，重渲染不失效）
  gridHead.addEventListener("click", (e) => {
    const btn = e.target.closest(".th-filter");
    if (!btn) return;
    e.stopPropagation();
    const col = btn.dataset.col;
    if (gridFilterCi === col) closeGridFilterPop();
    else openGridFilter(col, btn);
  });

  // 工具栏「筛选」按钮：切换筛选模式；关闭时清空全部列筛选
  $("btn-filter").addEventListener("click", () => {
    gridFilterMode = !gridFilterMode;
    $("btn-filter").classList.toggle("active", gridFilterMode); // 筛选开启时按钮加深
    closeGridFilterPop();
    if (!gridFilterMode) gridFilter = {};
    invalidateFilterCache();
    buildHead();
    renderWindow();
  });

  // ---------- 虚拟滚动渲染 ----------
  let renderedRows = [];
  let scrollRenderQueued = false;
  let rowOffsets = null; // 行高前缀和缓存（行高变更时置空重建）
  let lastRenderedStart = -1;

  function rowHeightAt(i) {
    const h = rowHeights[i];
    return typeof h === "number" && h > 0 ? h : ROW_H;
  }

  function buildRowOffsets() {
    const arr = new Array(rows.length + 1);
    let acc = 0;
    arr[0] = 0;
    for (let i = 0; i < rows.length; i++) {
      acc += rowHeightAt(i);
      arr[i + 1] = acc;
    }
    rowOffsets = arr;
  }

  // 第 i 行顶边的累计 Y 偏移（0 起点），基于缓存前缀和
  function rowOffsetAt(i) {
    if (!rowOffsets) buildRowOffsets();
    return rowOffsets[i] ?? 0;
  }

  function totalGridHeight() {
    return rowOffsetAt(rows.length);
  }

  // 由滚动位置找到对应的行号（行高不一致时按累计高度定位）
  function rowIndexAt(y) {
    if (!rowOffsets) buildRowOffsets();
    if (rows.length === 0) return 0;
    let lo = 0;
    let hi = rows.length - 1;
    while (lo < hi) {
      const mid = (lo + hi + 1) >> 1;
      if (rowOffsets[mid] <= y) lo = mid;
      else hi = mid - 1;
    }
    return lo;
  }

  // 渲染缓冲：上下各多渲染的行数（可视行数 + 2×该值 = 实际渲染行数）。
  // ⚠ 调这个值前先看下面的实测：它决定「一帧要重排多少个单元格」（61 列 × 渲染行数），
  //   但更关键的是「多久触发一次补行」——缓冲越小，每次滚动都要补/裁，帧帧都重排。
  //   3000 行实测（Chrome headless）：
  //     overscan=24（窗口 78 行）>50ms 卡顿帧 32/158；overscan=16（62 行）25/150；
  //     overscan=6（42 行）42~64/155（明显更差，因为每帧都触发），4 同理。
  //   取 16：触发频率低（约每 5 帧补一次），多数帧仍是满帧。
  const RENDER_OVERSCAN = 16;

  // 单行 HTML（renderWindow 与增量渲染共用）
  // 行可见性：筛选模式下仅显示各筛选列勾选值匹配的行（行号保持原行号，编辑/选择仍按原行定位）
  function rowVisible(i) {
    if (!gridFilterMode) return true;
    const entries = activeFilterEntries();
    if (!entries.length) return true;
    const r = rows[i];
    if (!r) return false;
    return entries.every(([col, set]) => set.has(gridCellText(r, col)));
  }

  function rowHtml(i) {
    if (!rowVisible(i)) return "";
    const r = rows[i];
    const h = rowHeightAt(i);
    let cells = `<td class="rowno sticky-corner${i === selectedRow ? " selected" : ""}" data-r="${i}">${i + 1}</td>`;
    for (const c of ALL_COLS) cells += cellHtml(r, i, c);
    return `<tr data-r="${i}" style="height:${h}px"${i === selectedRow ? ' class="selected"' : ""}>${cells}</tr>`;
  }

  // 从 start 起第一个通过筛选的行号（无则 -1）
  function firstVisibleAtOrAfter(start) {
    for (let i = Math.max(0, start); i < rows.length; i++) {
      if (rowVisible(i)) return i;
    }
    return -1;
  }

  // 筛选激活时占位高度只按可见行累计（隐藏行不占位），否则按原行号偏移
  function spacerHeightUpTo(rowIndex) {
    if (!gridFilterMode || !activeFilterEntries().length) return rowOffsetAt(rowIndex);
    let h = 0;
    for (let i = 0; i < rowIndex; i++) if (rowVisible(i)) h += rowHeightAt(i);
    return h;
  }

  function spacerHeightFrom(rowIndex) {
    if (!gridFilterMode || !activeFilterEntries().length) {
      const lastVis = lastVisibleIndex();
      return lastVis < 0 || rowIndex > lastVis ? 0 : rowOffsetAt(lastVis + 1) - rowOffsetAt(rowIndex);
    }
    let h = 0;
    for (let i = rowIndex; i < rows.length; i++) if (rowVisible(i)) h += rowHeightAt(i);
    return h;
  }

  function lastVisibleIndex() {
    for (let i = rows.length - 1; i >= 0; i--) if (rowVisible(i)) return i;
    return -1;
  }

  function renderWindow() {
    const total = rows.length;
    const st = gridWrap.scrollTop;
    const ch = gridWrap.clientHeight;
    const start = Math.max(0, rowIndexAt(st) - RENDER_OVERSCAN);
    const visible = Math.ceil(ch / ROW_H) + RENDER_OVERSCAN * 2;
    let html = "";
    renderedRows = [];
    lastRenderedStart = start;
    // 顶部占位行：保证总高度恒定，虚拟滚动才能稳定滚动到底（始终保留，供增量渲染调整高度）
    // 筛选模式下被隐藏行不占位，占位高度只按可见行累计，避免顶部/底部出现空白
    const visStart = firstVisibleAtOrAfter(start);
    const topSpacer = visStart < 0 ? 0 : spacerHeightUpTo(visStart);
    html += `<tr class="row-spacer" style="height:${topSpacer}px${topSpacer > 0 ? "" : ";display:none"}"><td colspan="${ALL_COLS.length + 1}"></td></tr>`;
    let i = visStart < 0 ? total : visStart;
    let end = i;
    let count = 0;
    while (i < total && count < visible) {
      if (rowVisible(i)) { end = i + 1; count++; i++; }
      else i++;
    }
    for (let j = visStart < 0 ? total : visStart; j < end; j++) {
      if (!rowVisible(j)) continue;
      renderedRows.push(j);
      html += rowHtml(j);
    }
    // 底部占位：end 之后剩余可见行的累计高度
    const spacer = end > total ? 0 : spacerHeightFrom(end);
    // 底部占位行始终保留（高度可为 0），供增量渲染调整
    html += `<tr class="row-spacer-b" style="height:${spacer}px${spacer > 0 ? "" : ";display:none"}"><td colspan="${ALL_COLS.length + 1}"></td></tr>`;
    gridBody.innerHTML = html;
    refreshStatus();
    selDomGen++;
    updateSelectionClasses();
    // tbody 重建销毁了布防框/编辑框：编辑态复位并为当前格重新布防（与调查表 renderSurvey 一致）
    if (editing) editing = false;
    if (cur && editableCellAt(cur.r, cur.c) && !isSelectCol(ALL_COLS[cur.c])) armCell(cur.r, cur.c);
  }

  // 增量渲染：快速滚动时不整体重建表格，只裁掉离开窗口的行、追加进入窗口的行。
  // 整体 innerHTML 重建在行数多时耗时明显，跟不上滚动就会露出空白；增量操作只动少数行，
  // 且旧行在被裁掉前一直显示，滚动过程中不再出现空白。
  function ensureWindow() {
    const total = rows.length;
    if (!total) return;
    // 筛选激活时可见行不连续，增量渲染按行号与 DOM 节点一一对应的假设不再成立，整体重建
    if (gridFilterMode && activeFilterEntries().length) { renderWindow(); return; }
    const st = gridWrap.scrollTop;
    const ch = gridWrap.clientHeight;
    const visStart = rowIndexAt(st);
    const visEnd = Math.min(total, rowIndexAt(st + ch) + 1);
    const curStart = renderedRows.length ? renderedRows[0] : -1;
    const curEnd = renderedRows.length ? renderedRows[renderedRows.length - 1] + 1 : -1;
    if (curStart < 0) { renderWindow(); return; }
    // 迟滞区间：可视区（含余量）仍在已渲染窗口内时不动 DOM。
    // ⚠ 曾取 RENDER_OVERSCAN/2（=8）：缓冲被吃掉一半才补齐，于是一次要整块滑动十几行，
    //   大表实测每 5 帧就有一帧 80~120ms（滚动明显一顿一顿）。
    //   改为 1 后窗口只随可视区小步移动：每次滚动补/裁的行数 = 实际滚过的行数（约 3 行），
    //   单帧 DOM 量降到原来的 1/5，总 DOM 操作量也更少（不再整块滑动）。
    const half = 1;
    if (visStart - half >= curStart && visEnd + half <= curEnd) return;
    const wantStart = Math.max(0, visStart - RENDER_OVERSCAN);
    const wantEnd = Math.min(total, visEnd + RENDER_OVERSCAN);
    if (curStart === wantStart && curEnd === wantEnd) return;
    if (wantStart >= curEnd || wantEnd <= curStart) { renderWindow(); return; } // 窗口不相交，整体重建
    const topSpacer = gridBody.firstElementChild;
    const bottomSpacer = gridBody.lastElementChild;
    if (!topSpacer || !bottomSpacer || !topSpacer.classList.contains("row-spacer") || !bottomSpacer.classList.contains("row-spacer-b")) { renderWindow(); return; }
    const trimTop = () => {
      // 顶部数据行紧跟 topSpacer，按序删除即可，避免逐行 querySelector
      let node = topSpacer.nextElementSibling;
      for (let i = curStart; i < wantStart && node && node !== bottomSpacer; i++) {
        const next = node.nextElementSibling;
        node.remove();
        node = next;
      }
    };
    const trimBottom = () => {
      // 底部数据行紧邻 bottomSpacer，从后往前删
      let node = bottomSpacer.previousElementSibling;
      for (let i = curEnd - 1; i >= wantEnd && node && node !== topSpacer; i--) {
        const prev = node.previousElementSibling;
        node.remove();
        node = prev;
      }
    };
    if (wantStart > curStart) {
      trimTop();
      if (wantEnd > curEnd) {
        let html = "";
        for (let i = curEnd; i < wantEnd; i++) html += rowHtml(i);
        bottomSpacer.insertAdjacentHTML("beforebegin", html);
      } else {
        trimBottom();
      }
    } else {
      let html = "";
      for (let i = wantStart; i < curStart; i++) html += rowHtml(i);
      topSpacer.insertAdjacentHTML("afterend", html);
      if (wantEnd < curEnd) trimBottom();
      else {
        let html2 = "";
        for (let i = curEnd; i < wantEnd; i++) html2 += rowHtml(i);
        bottomSpacer.insertAdjacentHTML("beforebegin", html2);
      }
    }
    topSpacer.style.height = rowOffsetAt(wantStart) + "px";
    topSpacer.style.display = wantStart > 0 ? "" : "none";
    const bottomH = Math.max(0, totalGridHeight() - rowOffsetAt(wantEnd));
    bottomSpacer.style.height = bottomH + "px";
    bottomSpacer.style.display = bottomH > 0 ? "" : "none";
    renderedRows = [];
    for (let i = wantStart; i < wantEnd; i++) renderedRows.push(i);
    lastRenderedStart = wantStart;
    selDomGen++;
    // ⚠ 不能调 updateSelectionClasses()：它检测到 DOM 换代就整窗全量扫描（≈3800 次 classList）。
    //   老行的选区类还在，只需给新追加的行补上，再把 lastSelState 同步成当前状态，
    //   否则下一次调用又会走全量分支（移植自 2.0 版 grid.ts:578 的处理）。
    const addedTop = Math.max(0, curStart - wantStart);
    const addedBottom = Math.max(0, wantEnd - curEnd);
    let node = topSpacer.nextElementSibling;
    for (let i = 0; i < addedTop && node && node !== bottomSpacer; i++) {
      paintRowSelection(node);
      node = node.nextElementSibling;
    }
    node = bottomSpacer.previousElementSibling;
    for (let i = 0; i < addedBottom && node && node !== topSpacer; i++) {
      paintRowSelection(node);
      node = node.previousElementSibling;
    }
    const rectNow = selRect();
    const multiNow = !!(rectNow && (rectNow.r1 !== rectNow.r2 || rectNow.c1 !== rectNow.c2));
    lastSelState = {
      rect: rectNow ? { ...rectNow } : null,
      cur: cur ? { ...cur } : null,
      multi: multiNow,
      gen: selDomGen,
    };
  }

  gridWrap.addEventListener("scroll", () => {
    // ⚠ 不要在滚动时 removeArm()：布防框持有焦点，移除会导致焦点丢失 →
    //   拖选后滚动再按 Delete/直接打字全部失效（见 syncArmPosition 注释）。
    //   改为在下一帧渲染完成后把它重定位到当前格。
    if (scrollRenderQueued) return;
    scrollRenderQueued = true;
    requestAnimationFrame(() => {
      scrollRenderQueued = false;
      // 增量渲染：仅在窗口变化时追加/裁剪行，快速滚动不整体重建、不出现空白
      ensureWindow();
      syncArmPosition(); // 渲染窗口已更新 → 布防框跟随当前格重新定位
    });
  });

  // ---------- 输入联动 ----------
  let recomputeTimer = null;
  // 输入过程中合并重算请求，避免每次按键都全量计算（离散操作仍走同步 recomputeAndRefresh）。
  // 延时按数据量自适应：小表 120ms（计算只要十几毫秒，反馈更快）；
  // 上万行时重算约 150ms，拉到 250ms 以免每次停顿都卡一下。
  function scheduleRecompute() {
    if (recomputeTimer) clearTimeout(recomputeTimer);
    const delay = rows.length > 5000 ? 250 : 120;
    recomputeTimer = setTimeout(() => {
      recomputeTimer = null;
      recomputeAndRefresh();
    }, 250);
  }

  gridBody.addEventListener("input", (e) => {
    const el = e.target;
    if (el.tagName !== "INPUT") return;
    const tr = el.closest("tr");
    const r = Number(tr.dataset.r);
    const c = el.dataset.c;
    const row = rows[r];
    if (INPUT_COLS.includes(c)) {
      row.input[c] = el.value;
      // 接害因素重新录入时，备注列按数据库重新自动生成
      if (c === "D") {
        delete row.overridden.BI;
        row.values.BI = "";
      }
    } else if (TEXT_OVERRIDE_COLS.includes(c)) {
      row.values[c] = el.value;
      row.overridden[c] = true;
    } else if (MANUAL_COLS.includes(c)) {
      row.manual[c] = el.value;
    }
    scheduleRecompute();
  });

  gridBody.addEventListener("change", (e) => {
    const el = e.target;
    if (el.tagName !== "SELECT") return;
    pushUndoRow(Number(el.closest("tr").dataset.r)); // 下拉选择变更可撤销（行级快照）
    const tr = el.closest("tr");
    const r = Number(tr.dataset.r);
    const c = el.dataset.c;
    const row = rows[r];
    if (OVERRIDE_COLS.includes(c)) {
      row.values[c] = el.value;
      if (el.value === "") delete row.overridden[c];
      else row.overridden[c] = true;
    } else if (MANUAL_COLS.includes(c)) {
      row.manual[c] = el.value;
    } else {
      row.input[c] = el.value;
    }
    scheduleRecompute();
  });

  gridBody.addEventListener("click", (e) => {
    const td = e.target.closest("td.rowno");
    if (!td) return;
    const rRect = td.getBoundingClientRect();
    if (e.clientY >= rRect.bottom - 6) return; // 下边缘为调整行高拖动区，不触发选中整行
    const r = Number(td.closest("tr").dataset.r);
    const prev = selectedRow;
    selectedRow = selectedRow === r ? -1 : r;
    // 只切换受影响两行的选中样式。原先调用 renderWindow() 整窗重建：
    // 3000 行时一次要 300ms 以上（用户点一下行号就卡半秒），而行选中只影响 tr 的 class。
    paintSelectedRow(prev);
    paintSelectedRow(selectedRow);
  });

  // 单独刷新某一行的「选中」样式（renderWindow 之外的轻量路径）
  function paintSelectedRow(r) {
    if (r < 0) return;
    const tr = gridBody.querySelector(`tr[data-r="${r}"]`);
    if (tr) tr.classList.toggle("selected", selectedRow === r);
  }

  function recomputeAndRefresh() {
    if (recomputeTimer) { clearTimeout(recomputeTimer); recomputeTimer = null; }
    L.computeRows(rows, { hazardFactors });
    updateVisibleCells();
    refreshStatus();
  }

  // ---------- Ctrl+Z 撤销（快照式：批量变更存全量、单行编辑存行级，逐级回退） ----------
  const undoStack = [];
  const UNDO_MAX = 50;
  // 行级快照：{ type:"row", r, data }，单行编辑/下拉变更用（序列化单行比全表快百倍）
  function pushUndoRow(r) {
    undoStack.push({ type: "row", r, data: JSON.stringify(rows[r]) });
    if (undoStack.length > UNDO_MAX) undoStack.shift();
  }
  // 批量变更前调用（插入/删除/复制行、清空、粘贴等）
  function pushUndo() {
    undoStack.push({ type: "all", data: JSON.stringify(rows) });
    if (undoStack.length > UNDO_MAX) undoStack.shift();
  }
  function undoLast() {
    if (!undoStack.length) return;
    const snap = undoStack.pop();
    if (snap.type === "row") {
      // 行级快照：只替换该行（行号越界说明栈序异常，跳过恢复）
      if (snap.r < rows.length) rows[snap.r] = JSON.parse(snap.data);
    } else {
      const all = JSON.parse(snap.data);
      rows.length = 0;
      for (const r of all) rows.push(r);
    }
    rowOffsets = null;
    clampCur();
    selAnchor = selStart = selEnd = cur ? { r: cur.r, c: cur.c } : null;
    editing = false;
    editOriginal = null;
    removeArm();
    recomputeAndRefresh();
    renderWindow(); // 重算后一次性渲染（原来先渲染再重算会二次逐格刷新）
  }

  // 列分类集合：原实现对每个单元格都要做 4 次数组 includes（线性查找），
  // 渲染窗口 32 行 × 61 列就是近两千次线性查找，每次重算/刷新都要走一遍。
  const MANUAL_COL_SET = new Set(MANUAL_COLS);
  const OVERRIDE_COL_SET = new Set(OVERRIDE_COLS);
  const TEXT_OVERRIDE_COL_SET = new Set(TEXT_OVERRIDE_COLS);
  // 纯文本计算列 = 计算区里既不可覆盖、也不是手工列、也不是备注的那些（渲染为 div.computed-text）
  const PLAIN_COMPUTED_COL_SET = new Set(
    COMPUTED_COLS.filter(
      (c) => !OVERRIDE_COL_SET.has(c) && !MANUAL_COL_SET.has(c) && !TEXT_OVERRIDE_COL_SET.has(c)
    )
  );

  function updateVisibleCells() {
    // 直接遍历 tbody 的子节点（原本每格两次 querySelector，等于每帧几千次选择器查询）
    for (const tr of gridBody.children) {
      const rowIdx = tr.dataset.r;
      if (rowIdx === undefined) continue; // 顶/底占位行
      const row = rows[Number(rowIdx)];
      if (!row) continue; // 行数变化后 DOM 可能残留旧行
      const errs = row.errors || {};
      for (const cell of tr.children) {
        const c = cell.dataset.c;
        if (c === undefined) continue; // 行号列
        const msg = errs[c];
        const isErr = !!msg;
        if (isErr) {
          if (!cell.classList.contains("error")) cell.classList.add("error");
        } else if (cell.classList.contains("error")) {
          cell.classList.remove("error");
        }
        const title = isErr ? msg : "";
        if (cell.title !== title) cell.title = title;
        const el = cell.firstElementChild;
        if (!el) continue;
        if (PLAIN_COMPUTED_COL_SET.has(c)) {
          // 只读计算列为纯文本单元格（无 input），直接同步文本内容
          const v = escHtml(fmt(row.values[c]));
          if (el.innerHTML !== v) el.innerHTML = v;
          continue;
        }
        let val;
        if (OVERRIDE_COL_SET.has(c)) val = fmt(row.values[c]);
        else if (MANUAL_COL_SET.has(c)) val = fmt(row.values[c] ?? row.manual[c]); // values 为引擎合并值（手工 + 组内同步填充）
        else val = fmt(row.input[c]);
        if (el.value !== val) el.value = val;
      }
    }
  }

  function refreshStatus() {
    const { total, byCol } = L.countErrors(rows);
    const status = $("grid-status");
    const filtered = gridFilterMode && activeFilterEntries().length > 0;
    const visCount = filtered ? rows.reduce((n, _, i) => n + (rowVisible(i) ? 1 : 0), 0) : rows.length;
    status.textContent = `共 ${rows.length} 行` + (filtered ? `（已筛选，显示 ${visCount} 行）` : "") + ` · 错误 ${total} 处`;
    status.className = "status" + (total > 0 ? " err" : "");
    if (total > 0) status.title = Object.entries(byCol).map(([c, n]) => `${c}列 ${n}处`).join("，");
    else status.title = "";
  }

  // 错误定位：点击右上角错误计数，按从上到下顺序依次滚动并闪烁到错误单元格；循环点击循环定位
  let errorLocateIdx = -1;
  $("grid-status").addEventListener("click", () => {
    const { total } = L.countErrors(rows);
    if (total === 0) return;
    // 按行、按列序收集错误位置（从上到下、从左到右）
    const errs = [];
    for (let r = 0; r < rows.length; r++) {
      const row = rows[r];
      if (!row || !row.errors) continue;
      for (let ci = 0; ci < ALL_COLS.length; ci++) {
        const c = ALL_COLS[ci];
        if (row.errors[c]) errs.push({ r, c });
      }
    }
    if (!errs.length) return;
    errorLocateIdx = (errorLocateIdx + 1) % errs.length;
    const target = errs[errorLocateIdx];
    const cIdx = ALL_COLS.indexOf(target.c);
    // 虚拟滚动：revealCell 会滚动到目标行并按需重渲染，随后单元格已在 DOM 中
    revealCell(target.r, cIdx);
    requestAnimationFrame(() => {
      const td = findTd(target.r, cIdx);
      if (!td) return;
      td.classList.remove("error-flash");
      void td.offsetWidth; // 强制重启动画
      td.classList.add("error-flash");
      setTimeout(() => td.classList.remove("error-flash"), 1400);
    });
  });

  // ---------- 通用输入弹窗 ----------
  function askInput({ title, hint, value, type, recordSearch }) {
    return new Promise((resolve) => {
      const modal = $("prompt-modal");
      const input = $("prompt-input");
      const okBtn = $("prompt-ok");
      const cancelBtn = $("prompt-cancel");
      const wrap = $("prompt-search-wrap");
      const searchBox = $("prompt-search");
      const listBox = $("prompt-rec-list");
      $("prompt-title").textContent = title || "输入";
      $("prompt-hint").textContent = hint || "";
      $("prompt-msg").textContent = "";
      input.type = type || "text";
      input.value = value || "";
      // 记录搜索区（保存数据弹窗用）：展示已存记录，点选即填入名称（确认后覆盖该记录）
      let records = [];
      if (recordSearch) {
        wrap.classList.remove("hidden");
        searchBox.value = "";
        listBox.innerHTML = `<div class="prompt-rec-empty">加载中…</div>`;
        recordSearch().then((list) => {
          records = list || [];
          renderRecList("");
        });
        searchBox.oninput = () => renderRecList(searchBox.value.trim().toLowerCase());
      } else {
        wrap.classList.add("hidden");
        listBox.innerHTML = "";
        searchBox.oninput = null;
      }
      function renderRecList(q) {
        const shown = q ? records.filter((r) => (r._search || "").includes(q) || (r.name || "").toLowerCase().includes(q)) : records;
        listBox.innerHTML = shown.length
          ? shown
              .map(
                (r) =>
                  `<div class="prompt-rec-item" data-name="${escAttr(r.name)}">` +
                  `<span class="prompt-rec-name">${escHtml(r.name)}</span>` +
                  `<span class="prompt-rec-meta">${escHtml(r._meta || "")}</span>` +
                  `</div>`
              )
              .join("")
          : `<div class="prompt-rec-empty">${q ? "无匹配记录" : "暂无已保存记录"}</div>`;
      }
      listBox.onclick = (e) => {
        const item = e.target.closest(".prompt-rec-item");
        if (!item) return;
        input.value = item.dataset.name;
        input.focus();
      };
      modal.classList.remove("hidden");
      input.focus();
      input.select();
      const cleanup = () => {
        modal.classList.add("hidden");
        okBtn.onclick = null;
        cancelBtn.onclick = null;
        input.onkeydown = null;
        listBox.onclick = null;
      };
      okBtn.onclick = () => { const v = input.value.trim(); cleanup(); resolve(v); };
      cancelBtn.onclick = () => { cleanup(); resolve(null); };
      input.onkeydown = (e) => {
        if (e.key === "Enter") { const v = input.value.trim(); cleanup(); resolve(v); }
        if (e.key === "Escape") { cleanup(); resolve(null); }
      };
    });
  }

  async function askRowCount(label, def) {
    const v = await askInput({ title: label, hint: "请输入正整数行数（1 ~ 1000）", value: String(def), type: "number" });
    if (v === null) return null;
    const n = parseInt(v, 10);
    if (!Number.isInteger(n) || n < 1) { alert("请输入大于 0 的整数行数。"); return null; }
    return Math.min(n, 1000);
  }

  function cloneRow(src) {
    const c = blankRow();
    for (const k of INPUT_COLS) c.input[k] = src.input[k] ?? "";
    for (const k of MANUAL_COLS) c.manual[k] = src.manual[k] ?? "";
    c.overridden = { ...(src.overridden || {}) };
    for (const k of OVERRIDE_COLS) c.values[k] = src.values[k] ?? "";
    for (const k of TEXT_OVERRIDE_COLS) c.values[k] = src.values[k] ?? "";
    return c;
  }

  // ---------- 行操作（支持自定义行数） ----------
  $("btn-add").addEventListener("click", async () => {
    const n = await askRowCount("新增行数", 1);
    if (n === null) return;
    if (rows.length + n > 5000) { alert("总行数不能超过 5000。"); return; }
    for (let i = 0; i < n; i++) rows.push(blankRow());
    rowHeights.push(...Array(n).fill(ROW_H));
    rowOffsets = null;
    recomputeAndRefresh();
    gridWrap.scrollTop = gridWrap.scrollHeight;
    renderWindow();
  });
  $("btn-insert").addEventListener("click", async () => {
    const n = await askRowCount("插入行数", 1);
    if (n === null) return;
    if (rows.length + n > 5000) { alert("总行数不能超过 5000。"); return; }
    // 优先用行号选中的行；没有时回退到当前选中单元格所在行
    const anchor = selectedRow >= 0 ? selectedRow : cur ? cur.r : -1;
    const at = anchor >= 0 ? anchor + 1 : rows.length;
    const ins = [];
    for (let i = 0; i < n; i++) ins.push(blankRow());
    pushUndo();
    rows.splice(at, 0, ...ins);
    rowHeights.splice(at, 0, ...Array(n).fill(ROW_H));
    rowOffsets = null;
    if (cur && cur.r >= at) cur.r += n;
    selectedRow = at;
    recomputeAndRefresh();
    renderWindow();
  });
  $("btn-copy").addEventListener("click", async () => {
    // 存在多格选区时，以选区首行为基准、默认复制选区覆盖的行数
    const rect = selRect();
    const selRows = rect ? rect.r2 - rect.r1 + 1 : 1;
    const n = await askRowCount("复制行数", selRows);
    if (n === null) return;
    // 优先用行号选中的行；没有时回退到当前选中单元格所在行，有选区时用选区首行
    const at = rect ? rect.r1 : selectedRow >= 0 ? selectedRow : cur ? cur.r : -1;
    if (at < 0) return;
    if (rows.length + n > 5000) { alert("总行数不能超过 5000。"); return; }
    const src = rows[at];
    const copies = [];
    for (let i = 0; i < n; i++) copies.push(cloneRow(src));
    pushUndo();
    rows.splice(at + 1, 0, ...copies);
    rowHeights.splice(at + 1, 0, ...Array(n).fill(ROW_H));
    rowOffsets = null;
    if (cur && cur.r > at) cur.r += n;
    selectedRow = at + n;
    recomputeAndRefresh();
    renderWindow();
  });
  // 自动调整：点击一次按内容统一重算列宽与行高（列宽按内容自适应，行高恢复为内容所需高度）
  $("btn-fit-rows").addEventListener("click", () => {
    colWidths = computeGridWidths();
    applyGridWidths();
    for (let i = 0; i < rows.length; i++) rowHeights[i] = ROW_H;
    rowOffsets = null;
    recomputeAndRefresh();
    renderWindow();
  });
  $("btn-del").addEventListener("click", async () => {
    // 存在多格选区时，以选区首行起删、默认删除选区覆盖的行数
    const rect = selRect();
    const selRows = rect ? rect.r2 - rect.r1 + 1 : 1;
    // 优先用行号选中的行；没有时回退到当前选中单元格所在行，有选区时用选区首行
    const delAt = rect ? rect.r1 : selectedRow >= 0 ? selectedRow : cur ? cur.r : -1;
    if (delAt < 0) { alert("请先选中要删除的行（点击行号或点击任意单元格）。"); return; }
    const n = await askRowCount("删除行数", selRows);
    if (n === null) return;
    const cnt = Math.min(n, rows.length - delAt);
    if (cnt < 1) return;
    if (!confirm(`确定删除从第 ${delAt + 1} 行起的 ${cnt} 行？`)) return;
    pushUndo();
    rows.splice(delAt, cnt);
    rowHeights.splice(delAt, cnt);
    rowOffsets = null;
    selectedRow = -1;
    clampCur();
    recomputeAndRefresh();
    renderWindow();
  });
  $("btn-reset").addEventListener("click", () => {
    if (!confirm("清空主表格与调查表的所有内容（保留危害因素库）？")) return;
    pushUndo(); // 清空前存快照，Ctrl+Z 可复原
    emptyGrid();
    selectedRow = -1;
    selStart = selEnd = selAnchor = null;
    cur = null;
    if (window.SurveySheets && window.SurveySheets.clearAll) window.SurveySheets.clearAll();
    recomputeAndRefresh();
    renderWindow();
  });

  // ---------- 录入区：Excel 式编辑（单元格光标 / 键盘导航 / 区域选择 / 复制粘贴） ----------
  let selStart = null;
  let selEnd = null;
  let selAnchor = null;
  let selDragging = false;
  let selFrame = false;
  let cur = null;       // 当前单元格 { r, c }，c 为 ALL_COLS 索引
  let editing = false;  // 是否处于单元格编辑模式（F2 / 双击 / 直接输入）
  let editTyping = false; // 编辑进入方式：true=直接键入（Excel 输入模式：方向键提交并移动单元格），false=双击/F2/退格（Excel 编辑模式：方向键在格内移动光标）
  let editOriginal = null; // 进入编辑时的原始值，Esc 还原用
  let lastMouse = null; // 最近一次鼠标位置，双击时用于放置光标

  // ---------- 隐形布防编辑器（与调查表一致：单击仅选中，打字/输入法显形编辑框，双击进入编辑） ----------
  let arm = null; // { r, c, ta, composing }
  function removeArm() {
    if (arm) { arm.ta.remove(); arm = null; }
  }

  function armCell(r, c) {
    removeArm();
    if (!cur || cur.r !== r || cur.c !== c) return;
    if (!editableCellAt(r, c)) return;
    const td = findTd(r, c);
    if (!td) return;
    const rect = td.getBoundingClientRect();
    const ta = document.createElement("textarea");
    ta.className = "grid-arm";
    ta.value = "";
    ta.style.left = rect.left + "px";
    ta.style.top = rect.top + "px";
    ta.style.width = rect.width + "px";
    ta.style.height = rect.height + "px";
    document.body.appendChild(ta);
    ta.focus();
    // IME 组合期间不移除布防框（移除会打断组合、吞掉首字母）；组合结束后显形并带入全部组合文本
    ta.addEventListener("compositionstart", () => {
      if (arm) arm.composing = true;
    });
    ta.addEventListener("compositionend", () => {
      if (arm) { arm.composing = false; armReveal(); }
    });
    ta.addEventListener("input", () => {
      if (arm && !arm.composing) armReveal(); // 非组合的真实输入：显形进入编辑
    });
    arm = { r, c, ta, composing: false };
  }

  // 滚动后布防框**跟随当前格重新定位**，而不是直接移除。
  // ★ 原实现在 scroll 里 removeArm()：布防框正是「持有焦点」的元素，移除后焦点掉到 body，
  //   而 Delete 只在「焦点在布防框」或「焦点在格内 td」两处被处理 → 拖选过程中滚动鼠标
  //   再松开、按 Delete 会静默失效。这里改为重定位，焦点与「选中未编辑」态都保住。
  // 当前格已滚出渲染窗口或可视区时仍移除（此时没有正确位置可放）。
  function syncArmPosition() {
    if (!arm) return;
    const td = findTd(arm.r, arm.c);
    if (!td) { removeArm(); return; }
    const r = td.getBoundingClientRect();
    const w = gridWrap.getBoundingClientRect();
    if (r.bottom <= w.top || r.top >= w.bottom || r.right <= w.left || r.left >= w.right) {
      removeArm();
      return;
    }
    arm.ta.style.left = r.left + "px";
    arm.ta.style.top = r.top + "px";
    arm.ta.style.width = r.width + "px";
    arm.ta.style.height = r.height + "px";
  }

  // 布防框显形：转入正式编辑框（进入编辑态，已输入文本置于原值之前，光标跟在其后）
  function armReveal() {
    if (!arm) return;
    const { r, c, ta } = arm;
    const pending = ta.value;
    removeArm();
    if (!cur || cur.r !== r || cur.c !== c) return;
    if (!editableCellAt(r, c)) return;
    const td = findTd(r, c);
    if (!td) return;
    editing = true;
    editTyping = true; // 直接键入进入：方向键提交并移动（Excel 输入模式）
    editOriginal = getCellModelValue(r, c);
    pushUndoRow(r); // 进入编辑前存行级快照（本次编辑会话聚合为一次撤销）
    const el = td.querySelector("input");
    if (el) {
      // Excel 替换语义：选中态直接打字覆盖原内容，编辑框以键入文本开头
      el.value = pending;
      el.dispatchEvent(new Event("input", { bubbles: true }));
      el.focus({ preventScroll: true });
      try { el.setSelectionRange(el.value.length, el.value.length); } catch {}
      showDatalist(el); // 联想输入列：进入编辑时弹出下拉候选
    }
  }

  function editableCellAt(r, cIdx) {
    if (cIdx < 0 || cIdx >= ALL_COLS.length) return false;
    const col = ALL_COLS[cIdx];
    return INPUT_COLS.includes(col) || MANUAL_COLS.includes(col) || TEXT_OVERRIDE_COLS.includes(col);
  }

  // 该列渲染为 select 下拉框（OVERRIDE_COLS 与 SELECT_COLS）
  function isSelectCol(col) {
    return OVERRIDE_COLS.includes(col) || SELECT_COLS.has(col);
  }

  // 进入编辑态时弹出 datalist 联想下拉（单击不再聚焦输入框后，需主动调 showPicker）
  function showDatalist(el) {
    if (el && el.tagName === "INPUT" && el.list && el.showPicker) {
      try { el.showPicker(); } catch {}
    }
  }

  function findTd(r, cIdx) {
    return gridBody.querySelector(`tr[data-r="${r}"] > td[data-c="${ALL_COLS[cIdx]}"]`);
  }

  function getCellModelValue(r, cIdx) {
    if (!rows[r]) return "";
    const col = ALL_COLS[cIdx];
    if (INPUT_COLS.includes(col)) return rows[r].input[col] ?? "";
    if (MANUAL_COLS.includes(col)) return rows[r].manual[col] ?? "";
    return rows[r].values[col] ?? "";
  }

  function selRect() {
    if (!selStart || !selEnd) return null;
    return {
      r1: Math.min(selStart.r, selEnd.r),
      r2: Math.max(selStart.r, selEnd.r),
      c1: Math.min(selStart.c, selEnd.c),
      c2: Math.max(selStart.c, selEnd.c),
    };
  }

  // 开始单元格选区时，取消整行选中（避免整行浅蓝高亮残留，看起来像同行全部被选中）
  function clearRowSelection() {
    if (selectedRow < 0) return;
    const tr = gridBody.querySelector(`tr[data-r="${selectedRow}"]`);
    if (tr) {
      tr.classList.remove("selected");
      const rowno = tr.querySelector("td.rowno");
      if (rowno) rowno.classList.remove("selected");
    }
    selectedRow = -1;
  }

  // data-c 存的是列字母：预建「字母→索引」映射（ALL_COLS 恒定），避免逐格 indexOf
  const COL_INDEX = new Map(ALL_COLS.map((c, i) => [c, i]));

  // 选区/当前格高亮：记录上次应用的状态做差量刷新，只更新覆盖到的单元格，
  // 避免方向键/拖选每帧全表遍历数千 td（原实现每格还做一次 indexOf）
  let lastSelState = { rect: null, cur: null, multi: false, gen: -1 };
  let selDomGen = 0; // tbody 重建/增减行时递增：旧 DOM 上的高亮类已失效，强制全量重刷

  function selRectSame(a, b) {
    if (a === b) return true;
    if (!a || !b) return false;
    return a.r1 === b.r1 && a.r2 === b.r2 && a.c1 === b.c1 && a.c2 === b.c2;
  }
  function selCurSame(a, b) {
    if (a === b) return true;
    if (!a || !b) return false;
    return a.r === b.r && a.c === b.c;
  }

  // 单个 td 的选区相关类（sel/cur/hl-row/hl-col），语义与全量版一致
  function applySelClasses(td, r, c, rect, cur2, multi) {
    const inSel = !!rect && r >= rect.r1 && r <= rect.r2 && c >= rect.c1 && c <= rect.c2;
    const isCur = !!cur2 && r === cur2.r && c === cur2.c;
    td.classList.toggle("sel", inSel);
    td.classList.toggle("cur", isCur);
    // 选中单元格的整行、整列高亮（拖选多格时以选区代替，避免大片高亮）
    td.classList.toggle("hl-row", !multi && !!cur2 && r === cur2.r && !isCur);
    td.classList.toggle("hl-col", !multi && !!cur2 && c === cur2.c && !isCur);
  }

  // 只给「一行」补选区类——增量滚动专用（移植自 2.0 版 grid.ts 的 paintRowSelection）。
  // 原来滚动一帧会调 updateSelectionClasses()，它发现 DOM 换代（selDomGen 变了）就
  // 整窗全量扫描：62 行 × 61 格 ≈ 3800 次 classList.toggle，等于把整表样式标记为失效，
  // 实测就是滚动「一顿一顿」的主因（2.0 版同一处的注释也指认了这一点）。
  function paintRowSelection(tr) {
    const rect = selRect();
    const multi = !!(rect && (rect.r1 !== rect.r2 || rect.c1 !== rect.c2));
    const r = Number(tr.dataset.r);
    for (const td of tr.children) {
      const letter = td.dataset.c;
      if (letter === undefined) continue; // 行号列
      applySelClasses(td, r, COL_INDEX.get(letter) ?? -1, rect, cur, multi);
    }
  }

  // 全量刷新（渲染窗口变化 / 差量面积过大时的兜底）
  function fullScanSel(rect, cur2, multi) {
    for (const tr of gridBody.querySelectorAll("tr[data-r]")) {
      const r = Number(tr.dataset.r);
      for (const td of tr.querySelectorAll("td[data-c]")) {
        applySelClasses(td, r, COL_INDEX.get(td.dataset.c), rect, cur2, multi);
      }
    }
  }

  function updateSelectionClasses() {
    const rect = selRect();
    // 单击也会产生 1×1 选区；仅当选区多于一个单元格时才视为“拖选”，让行列高亮让位
    const multi = !!(rect && (rect.r1 !== rect.r2 || rect.c1 !== rect.c2));
    const last = lastSelState;
    if (last.gen === selDomGen && selRectSame(last.rect, rect) && selCurSame(last.cur, cur) && last.multi === multi) return;
    const genChanged = last.gen !== selDomGen; // tbody 重建/增减行后旧 DOM 类失效，须全量
    lastSelState = { rect: rect ? { ...rect } : null, cur: cur ? { ...cur } : null, multi, gen: selDomGen };

    // 渲染窗口变化（滚动/重建 tbody）：旧 DOM 上的类已不存在，直接全量
    if (genChanged) { fullScanSel(rect, cur, multi); return; }

    // 差量：刷新 新旧选区 ∪ 新旧行列高亮带 覆盖到的单元格；面积过大退回全量
    const area = (rc) => (rc ? (rc.r2 - rc.r1 + 1) * (rc.c2 - rc.c1 + 1) : 0);
    if (area(rect) + area(last.rect) > renderedRows.length * ALL_COLS.length) { fullScanSel(rect, cur, multi); return; }
    const rowSet = new Set(renderedRows);
    const seen = new Set();
    const targets = [];
    const push = (r, c) => {
      if (!rowSet.has(r) || c < 0 || c >= ALL_COLS.length) return;
      const k = r * ALL_COLS.length + c;
      if (!seen.has(k)) { seen.add(k); targets.push([r, c]); }
    };
    const pushArea = (rc) => { if (rc) for (let r = rc.r1; r <= rc.r2; r++) for (let c = rc.c1; c <= rc.c2; c++) push(r, c); };
    pushArea(rect);
    pushArea(last.rect);
    if (!last.multi && last.cur) { // 旧行列高亮带需要清除
      for (let c = 0; c < ALL_COLS.length; c++) push(last.cur.r, c);
      for (const r of rowSet) push(r, last.cur.c);
    }
    if (!multi && cur) {
      for (let c = 0; c < ALL_COLS.length; c++) push(cur.r, c);
      for (const r of rowSet) push(r, cur.c);
    }
    for (const [r, c] of targets) {
      const td = gridBody.querySelector(`tr[data-r="${r}"] > td[data-c="${ALL_COLS[c]}"]`);
      if (td) applySelClasses(td, r, c, rect, cur, multi);
    }
  }

  // 把当前单元格滚动到可见区域（虚拟滚动下按需重渲染）
  function revealCell(r, cIdx) {
    const wrap = gridWrap;
    const headH = gridHead.offsetHeight || 60; // sticky 表头高度
    const rowTop = headH + rowOffsetAt(r);
    const ch = wrap.clientHeight;
    if (rowTop < wrap.scrollTop + headH) wrap.scrollTop = Math.max(0, rowTop - headH);
    else if (rowTop + rowHeightAt(r) > wrap.scrollTop + ch) wrap.scrollTop = rowTop + rowHeightAt(r) - ch;
    if (!renderedRows.includes(r)) renderWindow();
    const td = findTd(r, cIdx);
    if (!td) return;
    const wrapRect = wrap.getBoundingClientRect();
    const tdRect = td.getBoundingClientRect();
    const left = tdRect.left - wrapRect.left + wrap.scrollLeft;
    const right = tdRect.right - wrapRect.left + wrap.scrollLeft;
    if (left < wrap.scrollLeft) wrap.scrollLeft = left;
    else if (right > wrap.scrollLeft + wrap.clientWidth) wrap.scrollLeft = right - wrap.clientWidth;
    if (!renderedRows.includes(r)) renderWindow();
    updateSelectionClasses();
  }

  // 聚焦/布防当前单元格：移动落点保持「选中非编辑」态（WPS 语义）——
  // 输入格布防隐形编辑框（打字/双击才进入编辑），select 下拉格聚焦 select，计算列仅高亮
  function focusCurrentCell() {
    if (!cur) return;
    const td = findTd(cur.r, cur.c);
    if (!td) return;
    const col = ALL_COLS[cur.c];
    if (isSelectCol(col)) {
      const sel = td.querySelector("select");
      if (sel) sel.focus({ preventScroll: true });
      return;
    }
    if (editableCellAt(cur.r, cur.c)) {
      armCell(cur.r, cur.c); // 布防态：不聚焦输入框，方向键继续移动，打字/双击才编辑
      return;
    }
  }

  // 移动/设置当前单元格；extend=true 表示 Shift+方向键扩展选区
  function setCur(r, cIdx, opts = {}) {
    if (rows.length === 0) return;
    const { extend = false, focus = true } = opts;
    clearRowSelection();
    r = Math.max(0, Math.min(r, rows.length - 1));
    cIdx = Math.max(0, Math.min(cIdx, ALL_COLS.length - 1));
    const prev = cur;
    cur = { r, c: cIdx };
    editing = false;
    editOriginal = null;
    removeArm();
    if (extend && (selAnchor || prev)) {
      if (!selAnchor && prev) selAnchor = prev;
      selStart = selAnchor;
      selEnd = { r, c: cIdx };
    } else {
      selAnchor = { r, c: cIdx };
      selStart = { r, c: cIdx };
      selEnd = { r, c: cIdx };
    }
    revealCell(r, cIdx);
    if (focus) focusCurrentCell();
  }

  function moveCur(dr, dc, opts = {}) {
    if (!cur || rows.length === 0) return;
    let r = cur.r + dr;
    let c = cur.c + dc;
    if (opts.wrap) {
      while (c >= ALL_COLS.length) { c -= ALL_COLS.length; r += 1; }
      while (c < 0) { c += ALL_COLS.length; r -= 1; }
      if (r < 0) { r = 0; c = 0; }
    }
    if (opts.grow && r > rows.length - 1) {
      if (rows.length >= 5000) r = rows.length - 1;
      else while (rows.length < 5000 && r > rows.length - 1) { rows.push(blankRow()); rowHeights.push(ROW_H); rowOffsets = null; } // 仅行数变化时作废行偏移缓存
    }
    setCur(r, c, opts);
  }

  function commitCurrent() {
    if (!cur) return;
    const td = findTd(cur.r, cur.c);
    if (!td) return;
    const el = td.querySelector("input,select");
    if (!el) return;
    const col = ALL_COLS[cur.c];
    const row = rows[cur.r];
    if (el.tagName === "SELECT") {
      if (OVERRIDE_COLS.includes(col)) {
        row.values[col] = el.value;
        if (el.value === "") delete row.overridden[col];
        else row.overridden[col] = true;
      } else if (MANUAL_COLS.includes(col)) {
        row.manual[col] = el.value;
      } else {
        row.input[col] = el.value;
      }
    } else if (TEXT_OVERRIDE_COLS.includes(col)) {
      row.values[col] = el.value;
      row.overridden[col] = true;
    } else if (INPUT_COLS.includes(col)) {
      row.input[col] = el.value;
    } else if (MANUAL_COLS.includes(col)) {
      row.manual[col] = el.value;
    }
    editing = false;
    recomputeAndRefresh();
    editOriginal = null;
  }

  function revertCurrent() {
    if (!cur) return;
    const restore = editOriginal === null ? getCellModelValue(cur.r, cur.c) : editOriginal;
    const col = ALL_COLS[cur.c];
    const row = rows[cur.r];
    if (INPUT_COLS.includes(col)) row.input[col] = restore;
    else if (MANUAL_COLS.includes(col)) row.manual[col] = restore;
    else if (TEXT_OVERRIDE_COLS.includes(col)) row.values[col] = restore;
    const td = findTd(cur.r, cur.c);
    if (td) {
      const el = td.querySelector("input");
      if (el) el.value = restore;
    }
    editing = false;
    editOriginal = null;
    updateVisibleCells();
  }

  // 选区内是否存在可编辑内容（Delete 前预判，确保撤销快照在变更前生成）
  function hasEditableInRect(rect) {
    if (!rect) return false;
    for (let rr = rect.r1; rr <= Math.min(rect.r2, rows.length - 1); rr++) {
      const row = rows[rr];
      for (let cc = rect.c1; cc <= rect.c2; cc++) {
        const col = ALL_COLS[cc];
        if (INPUT_COLS.includes(col)) { if (row.input[col] !== "") return true; }
        else if (MANUAL_COLS.includes(col)) { if (row.manual[col] !== "") return true; }
        else if (OVERRIDE_COLS.includes(col)) { if (row.values[col] !== "" || row.overridden[col]) return true; }
        else if (TEXT_OVERRIDE_COLS.includes(col)) { if (row.values[col] !== "" || row.overridden[col]) return true; }
      }
    }
    return false;
  }

  // 清空选区内的可编辑内容（Delete/Backspace）
  function clearRange(rect) {
    if (!rect) return false;
    let cleared = false;
    for (let rr = rect.r1; rr <= Math.min(rect.r2, rows.length - 1); rr++) {
      const row = rows[rr];
      for (let cc = rect.c1; cc <= rect.c2; cc++) {
        const col = ALL_COLS[cc];
        if (INPUT_COLS.includes(col)) {
          if (row.input[col] !== "") { row.input[col] = ""; cleared = true; }
        } else if (MANUAL_COLS.includes(col)) {
          if (row.manual[col] !== "") { row.manual[col] = ""; cleared = true; }
        } else if (OVERRIDE_COLS.includes(col)) {
          if (row.values[col] !== "" || row.overridden[col]) {
            row.values[col] = "";
            delete row.overridden[col];
            cleared = true;
          }
        } else if (TEXT_OVERRIDE_COLS.includes(col)) {
          if (row.values[col] !== "" || row.overridden[col]) {
            row.values[col] = "";
            row.overridden[col] = true;
            cleared = true;
          }
        }
      }
    }
    return cleared;
  }

  function clampCur() {
    if (!cur) return;
    if (rows.length === 0) { cur = null; return; }
    cur.r = Math.max(0, Math.min(cur.r, rows.length - 1));
    cur.c = Math.max(0, Math.min(cur.c, ALL_COLS.length - 1));
  }

  function lastDataRow() {
    for (let r = rows.length - 1; r >= 0; r--) {
      const row = rows[r];
      const has =
        INPUT_COLS.some((col) => (row.input[col] ?? "") !== "") ||
        MANUAL_COLS.some((col) => (row.manual[col] ?? "") !== "");
      if (has) return r;
    }
    return 0;
  }

  function lastDataCol(rowIdx) {
    const r = rowIdx === undefined ? (cur ? cur.r : 0) : rowIdx;
    const row = rows[r];
    if (!row) return INPUT_COLS.length - 1;
    for (let c = ALL_COLS.length - 1; c >= 0; c--) {
      const col = ALL_COLS[c];
      if (INPUT_COLS.includes(col) && (row.input[col] ?? "") !== "") return c;
      if (MANUAL_COLS.includes(col) && (row.manual[col] ?? "") !== "") return c;
      if ((row.values[col] ?? "") !== "") return c;
    }
    return INPUT_COLS.length - 1;
  }

  // Ctrl+A 全选整张表（当前单元格保留为锚点）
  function selectAllCells() {
    if (rows.length === 0) return;
    const anchor = cur || { r: 0, c: 0 };
    selAnchor = anchor;
    selStart = { r: 0, c: 0 };
    selEnd = { r: rows.length - 1, c: ALL_COLS.length - 1 };
    updateSelectionClasses();
  }

  // ---------- 行高拖动调整：按住行号列下边缘上下拖动（类似 Excel） ----------
  let resizingRow = null; // { r, startY, startH }

  gridBody.addEventListener("mousedown", (e) => {
    const rno = e.target.closest("td.rowno");
    if (!rno || e.target.closest("input,select")) return;
    const rRect = rno.getBoundingClientRect();
    if (e.clientY >= rRect.bottom - 6) {
      const r = Number(rno.closest("tr[data-r]").dataset.r);
      if (r >= 0 && r < rows.length) {
        resizingRow = { r, startY: e.clientY, startH: rowHeightAt(r) };
        e.preventDefault();
      }
    }
  });

  // 拖动调整行高：mousemove 用 rAF 合帧，避免高频 mousemove 每次都全量渲染窗口
  let rowResizeRaf = 0;
  let rowResizePendingH = null;
  document.addEventListener("mousemove", (e) => {
    if (!resizingRow) return;
    const h = Math.max(MIN_ROW_H, Math.min(MAX_ROW_H, Math.round(resizingRow.startH + (e.clientY - resizingRow.startY))));
    if (h === rowHeights[resizingRow.r]) return;
    rowResizePendingH = h;
    if (rowResizeRaf) return;
    rowResizeRaf = requestAnimationFrame(() => {
      rowResizeRaf = 0;
      if (!resizingRow || rowResizePendingH === null) return;
      rowHeights[resizingRow.r] = rowResizePendingH;
      rowResizePendingH = null;
      rowOffsets = null;
      renderWindow();
    });
  });

  document.addEventListener("mouseup", () => {
    resizingRow = null;
    if (rowResizeRaf) { cancelAnimationFrame(rowResizeRaf); rowResizeRaf = 0; }
    rowResizePendingH = null; // 松手后丢弃未应用的挂起值（最后一次 move 帧已渲染）
  });

  // ---------- 列宽拖动调整：按住表头列右边缘左右拖动（类似 Excel） ----------
  let resizingCol = null; // { idx, startX, startW }

  gridHead.addEventListener("mousedown", (e) => {
    if (e.button !== 0) return;
    for (const th of gridHead.querySelectorAll("th.field")) {
      const idx = th.dataset.c !== undefined ? colIdx(th.dataset.c) : -1;
      if (idx < 0) continue;
      const r = th.getBoundingClientRect();
      if (Math.abs(e.clientX - r.right) <= 6) {
        resizingCol = { idx, startX: e.clientX, startW: (colWidths || computeGridWidths())[idx] };
        e.preventDefault();
        return;
      }
    }
  });

  // 拖动调整列宽：mousemove 用 rAF 合帧（applyGridWidths 重建全部 col 元素，逐事件触发开销大）
  let colResizeRaf = 0;
  let colResizePendingW = null;
  document.addEventListener("mousemove", (e) => {
    if (!resizingCol) return;
    const w = Math.max(MIN_COL_W, Math.min(MAX_COL_W, Math.round(resizingCol.startW + (e.clientX - resizingCol.startX))));
    if (w === colWidths[resizingCol.idx]) return;
    colResizePendingW = w;
    if (colResizeRaf) return;
    colResizeRaf = requestAnimationFrame(() => {
      colResizeRaf = 0;
      if (!resizingCol || colResizePendingW === null) return;
      colWidths[resizingCol.idx] = colResizePendingW;
      colResizePendingW = null;
      applyGridWidths();
    });
  });

  document.addEventListener("mouseup", () => {
    resizingCol = null;
    if (colResizeRaf) { cancelAnimationFrame(colResizeRaf); colResizeRaf = 0; }
    colResizePendingW = null; // 松手后丢弃未应用的挂起值（最后一次 move 帧已渲染）
  });

  gridBody.addEventListener("mousedown", (e) => {
    const td = e.target.closest("td[data-c]");
    if (!td) return;
    const r = Number(td.closest("tr").dataset.r);
    const c = ALL_COLS.indexOf(td.dataset.c);
    const cell = { r, c };
    lastMouse = { x: e.clientX, y: e.clientY };
    clearRowSelection();
    // 编辑中点当前格：走浏览器原生文本选择，不打断编辑（与调查表一致）
    if (editing && cur && cur.r === r && cur.c === c) return;
    editing = false;
    editOriginal = null;
    if (e.shiftKey) {
      // Shift+点击扩展选区：当前单元格保持在锚点（Excel 行为）
      removeArm();
      if (!cur) selAnchor = cell;
      else if (!selAnchor) selAnchor = cur;
      selStart = selAnchor;
      selEnd = cell;
      selDragging = true;
      updateSelectionClasses();
      return;
    }
    selAnchor = cell;
    selStart = cell;
    selEnd = cell;
    cur = { r, c };
    // 可编辑输入格：单击仅选中（布防隐形编辑框），双击/打字才进入编辑（与调查表一致）
    if (editableCellAt(r, c)) {
      const col = ALL_COLS[c];
      if (isSelectCol(col)) {
        // select 下拉格：单击即聚焦（下拉无文字编辑语义，保持原生选择行为）
        selDragging = true;
        updateSelectionClasses();
        const sel = td.querySelector("select");
        if (sel) sel.focus({ preventScroll: true });
        return;
      }
      e.preventDefault(); // 阻止 mousedown 默认聚焦输入框
      selDragging = true;
      updateSelectionClasses();
      armCell(r, c);
      return;
    }
    selDragging = true;
    updateSelectionClasses();
  });

  gridBody.addEventListener("mouseover", (e) => {
    if (!selDragging) return;
    // 编辑中鼠标在原格内移动：走原生文本选择，不进入拖选（与调查表一致）
    const td0 = e.target.closest && e.target.closest("td[data-c]");
    if (td0 && editing && cur) {
      const rr = Number(td0.closest("tr").dataset.r);
      const cc = ALL_COLS.indexOf(td0.dataset.c);
      if (rr === cur.r && cc === cur.c) return;
    }
    const td = e.target.closest("td[data-c]");
    if (!td) return;
    selEnd = { r: Number(td.closest("tr").dataset.r), c: ALL_COLS.indexOf(td.dataset.c) };
    if (!selFrame) {
      selFrame = true;
      requestAnimationFrame(() => {
        selFrame = false;
        updateSelectionClasses();
      });
    }
  });

  document.addEventListener("mouseup", () => {
    selDragging = false;
  });

  gridBody.addEventListener("dblclick", (e) => {
    const td = e.target.closest("td[data-c]");
    if (!td) return;
    const r = Number(td.closest("tr[data-r]").dataset.r);
    const c = ALL_COLS.indexOf(td.dataset.c);
    // 双击进入编辑（Excel 语义）：与调查表一致
    if (!cur || cur.r !== r || cur.c !== c) {
      editing = false;
      editOriginal = null;
      cur = { r, c };
      selAnchor = selStart = selEnd = { r, c };
    }
    if (!editableCellAt(r, c)) { updateSelectionClasses(); return; }
    removeArm();
    editing = true;
    editTyping = false; // 双击进入：方向键在格内移动光标（Excel 编辑模式）
    editOriginal = getCellModelValue(r, c);
    pushUndoRow(r); // 进入编辑前存行级快照
    const el = td.querySelector("input");
    if (el) {
      el.focus({ preventScroll: true });
      let pos = el.value.length;
      if (lastMouse && document.caretRangeFromPoint) {
        const range = document.caretRangeFromPoint(lastMouse.x, lastMouse.y);
        if (range && range.startContainer === el) pos = range.startOffset;
      }
      try { el.setSelectionRange(pos, pos); } catch {}
      showDatalist(el); // 联想输入列：进入编辑时弹出下拉候选
    }
    updateSelectionClasses();
  });

  gridBody.addEventListener("focusout", () => {
    editing = false;
  });

  // 布防框键盘路由（挂 document：布防框 append 在 body 上，gridBody 的 keydown 收不到）。
  // 与调查表一致：布防框聚焦 = 「选中未编辑」态，打字/退格交给布防框 input 事件显形，
  // 导航/提交键按非编辑模式处理
  document.addEventListener("keydown", (e) => {
    if (!arm || e.target !== arm.ta) return;
    if (e.isComposing || e.key === "Process") return; // 中文输入法组合中不拦截
    const key = e.key;
    const mod = e.ctrlKey || e.metaKey;
    const shift = e.shiftKey;
    if (mod) {
      // 布防态（焦点在 body 级布防框上）Ctrl+Z：撤销最近一次变更（gridBody 的键路由收不到，须在此处理）
      if (key.toLowerCase() === "z") { e.preventDefault(); undoLast(); }
      return; // 其余 Ctrl 组合（复制粘贴等）交给浏览器
    }
    if (key === "Enter") { e.preventDefault(); removeArm(); moveCur(shift ? -1 : 1, 0, { grow: true }); return; }
    if (key === "Tab") { e.preventDefault(); removeArm(); moveCur(0, shift ? -1 : 1, { grow: true, wrap: true }); return; }
    if (key === "F2") { e.preventDefault(); armReveal(); return; }
    if (key === "ArrowDown" && e.altKey) return; // select 格 Alt+↓ 原生下拉
    if (key === "ArrowDown" || key === "ArrowUp") { e.preventDefault(); removeArm(); moveCur(key === "ArrowDown" ? 1 : -1, 0, { extend: shift }); return; }
    if (key === "ArrowRight" || key === "ArrowLeft") { e.preventDefault(); removeArm(); moveCur(0, key === "ArrowRight" ? 1 : -1, { extend: shift }); return; }
    if (key === "Home") { e.preventDefault(); removeArm(); if (cur) setCur(cur.r, 0); return; }
    if (key === "End") { e.preventDefault(); removeArm(); const rr = cur ? cur.r : 0; setCur(rr, lastDataCol(rr)); return; }
    if (key === "PageDown" || key === "PageUp") {
      e.preventDefault(); removeArm();
      const rh = Math.max(1, rowHeightAt(cur ? cur.r : 0));
      const page = Math.max(1, Math.floor(gridWrap.clientHeight / rh) - 1);
      moveCur(key === "PageDown" ? page : -page, 0, { extend: shift });
      return;
    }
    if (key === "Delete") {
      if (selRect() && hasEditableInRect(selRect())) { e.preventDefault(); pushUndo(); clearRange(selRect()); recomputeAndRefresh(); }
      return;
    }
    // 可打印字符/退格：不 preventDefault，交给布防框 input 事件显形（文本由 armReveal 带入编辑框）
  });

  // Delete/Backspace 兜底路由（与焦点无关）。
  // ★ 场景：拖选过程中滚动鼠标 → 布防框被移除（或拖选起点是不可编辑格，根本没布防框）→
  //   焦点掉到 body，上面两个键盘处理器都收不到 → Delete 静默失效。
  //   这里只要「主表页签激活 + 存在含可编辑内容的选区 + 焦点不在真实输入控件里」就清空选区。
  //   已被上面处理器处理过的按键通过 defaultPrevented 跳过，不会重复执行。
  document.addEventListener("keydown", (e) => {
    if (e.defaultPrevented) return;
    if (!$("tab-main").classList.contains("active")) return;
    if (e.isComposing || e.key === "Process") return;
    if (e.ctrlKey || e.metaKey || e.altKey) return;
    if (e.key !== "Delete" && e.key !== "Backspace") return;
    const t = e.target;
    if (t && (t.tagName === "INPUT" || t.tagName === "TEXTAREA" || t.tagName === "SELECT" || t.isContentEditable)) return;
    const rect = selRect();
    if (!rect || !hasEditableInRect(rect)) return;
    e.preventDefault();
    pushUndo(); // 清空前存快照，Ctrl+Z 可复原
    clearRange(rect);
    editing = false;
    editOriginal = null;
    recomputeAndRefresh();
  });

  // 点击表格区域之外（含表格行下方的容器空白）退出编辑（Excel/WPS 语义）。
  // 单元格/表头/工具栏内的点击不在此处理（各自的 mousedown/click 逻辑负责）
  document.addEventListener("pointerdown", (e) => {
    if (!$("tab-main").classList.contains("active")) return;
    const t = e.target;
    if (t.closest && (t.closest("td") || t.closest("th") || t.closest(".grid-toolbar"))) return;
    if (!editing && !arm) return;
    if (editing) commitCurrent();
    removeArm();
  });

  // 布防框聚焦（选中未编辑）时复制：走当前单元格/选区内容（布防框值为空，原生复制会得到空文本）
  document.addEventListener("copy", (e) => {
    if (!arm || document.activeElement !== arm.ta) return;
    if (!$("tab-main").classList.contains("active")) return;
    if (hasTextSelection()) return; // 用户用鼠标划选了文字：放行原生复制
    const rect = selRect();
    if (!rect || (rect.r1 === rect.r2 && rect.c1 === rect.c2)) return; // 单格：交给默认行为也无内容，忽略
    e.preventDefault();
    const lines = [];
    for (let r = rect.r1; r <= rect.r2; r++) {
      const cells = [];
      for (let c = rect.c1; c <= rect.c2; c++) {
        const col = ALL_COLS[c];
        let v = "";
        if (r < rows.length) {
          if (INPUT_COLS.includes(col)) v = rows[r].input[col];
          else if (MANUAL_COLS.includes(col)) v = rows[r].values[col] ?? rows[r].manual[col];
          else v = rows[r].values[col];
        }
        cells.push(v === null || v === undefined ? "" : String(v));
      }
      lines.push(cells.join("\t"));
    }
    if (e.clipboardData) e.clipboardData.setData("text/plain", lines.join("\n"));
  });

  gridBody.addEventListener("keydown", (e) => {
    const td = e.target && e.target.closest ? e.target.closest("td[data-c]") : null;
    if (!td) return; // 行号列、工具栏等不参与
    const tr = td.closest("tr[data-r]");
    if (!tr) return;
    const r = Number(tr.dataset.r);
    const c = ALL_COLS.indexOf(td.dataset.c);
    const key = e.key;
    const isInput = e.target.tagName === "INPUT";
    const isSelect = e.target.tagName === "SELECT";
    const mod = e.ctrlKey || e.metaKey;
    const shift = e.shiftKey;
    if (e.isComposing || key === "Process") return; // 中文输入法组合中不拦截

    if (mod) {
      if (editing) return; // 编辑中保留浏览器原生快捷键
      if (key === "Home") { e.preventDefault(); setCur(0, 0); return; }
      if (key === "End") {
        e.preventDefault();
        const lastR = lastDataRow();
        setCur(lastR, lastDataCol(lastR));
        return;
      }
      if (key.toLowerCase() === "a") {
        e.preventDefault();
        selectAllCells();
        return;
      }
      if (["c", "v", "x"].includes(key.toLowerCase())) return; // 原生复制/粘贴/剪切
      if (key.toLowerCase() === "z") {
        e.preventDefault();
        undoLast(); // Ctrl+Z 撤销最近一次变更
        return;
      }
      return;
    }

    // F2：进入编辑模式
    if (key === "F2") {
      e.preventDefault();
      if (isInput && editableCellAt(r, c)) {
        editOriginal = getCellModelValue(r, c);
        editing = true;
        editTyping = false; // F2 进入：方向键在格内移动光标（Excel 编辑模式）
        pushUndoRow(r); // 进入编辑前存行级快照
        try { e.target.setSelectionRange(e.target.value.length, e.target.value.length); } catch {}
      }
      return;
    }

    // 编辑模式下：Enter/Tab 提交并移动，Escape 还原，其余按键交给输入框
    if (editing) {
      if (key === "Enter") {
        e.preventDefault();
        commitCurrent();
        moveCur(shift ? -1 : 1, 0, { grow: true, select: false });
        return;
      }
      if (key === "Tab") {
        e.preventDefault();
        commitCurrent();
        moveCur(0, shift ? -1 : 1, { grow: true, select: false, wrap: true });
        return;
      }
      if (key === "Escape") {
        e.preventDefault();
        revertCurrent();
        return;
      }
      // 直接键入进入的编辑（WPS 输入模式）：方向键提交当前格并移动选中单元格；
      // Alt+↓ 保留原生行为（datalist 下拉）
      if (editTyping && !e.altKey && (key === "ArrowDown" || key === "ArrowUp" || key === "ArrowLeft" || key === "ArrowRight")) {
        e.preventDefault();
        commitCurrent();
        moveCur(key === "ArrowDown" ? 1 : key === "ArrowUp" ? -1 : 0, key === "ArrowRight" ? 1 : key === "ArrowLeft" ? -1 : 0, { grow: true });
        return;
      }
      return; // 双击/F2 编辑模式：方向键/Home/End/退格等走原生行为（光标在格内移动）
    }

    // 非编辑模式：单元格光标移动
    if (key === "Enter") {
      e.preventDefault();
      moveCur(shift ? -1 : 1, 0, { grow: true });
      return;
    }
    if (key === "Tab") {
      e.preventDefault();
      moveCur(0, shift ? -1 : 1, { grow: true, wrap: true });
      return;
    }
    if (key === "Escape") {
      selStart = selEnd = selAnchor = null;
      updateSelectionClasses();
      return;
    }
    if (key === "ArrowDown") {
      if (isSelect && e.altKey) return; // Alt+↓ 打开下拉框
      e.preventDefault();
      moveCur(1, 0, { extend: shift });
      return;
    }
    if (key === "ArrowUp") {
      e.preventDefault();
      moveCur(-1, 0, { extend: shift });
      return;
    }
    if (key === "ArrowRight") {
      e.preventDefault();
      moveCur(0, 1, { extend: shift });
      return;
    }
    if (key === "ArrowLeft") {
      e.preventDefault();
      moveCur(0, -1, { extend: shift });
      return;
    }
    if (key === "Home") {
      e.preventDefault();
      setCur(r, 0);
      return;
    }
    if (key === "End") {
      e.preventDefault();
      setCur(r, lastDataCol());
      return;
    }
    if (key === "PageDown") {
      e.preventDefault();
      const rh = Math.max(1, rowHeightAt(cur ? cur.r : 0));
      const page = Math.max(1, Math.floor(gridWrap.clientHeight / rh) - 1);
      moveCur(page, 0, { extend: shift });
      return;
    }
    if (key === "PageUp") {
      e.preventDefault();
      const rh = Math.max(1, rowHeightAt(cur ? cur.r : 0));
      const page = Math.max(1, Math.floor(gridWrap.clientHeight / rh) - 1);
      moveCur(-page, 0, { extend: shift });
      return;
    }
    if (key === "Backspace") {
      // 文本单元格：进入编辑状态并逐字删除（不清空整格），与录入区编辑一致
      const el = e.target;
      if (el && el.tagName === "INPUT" && editableCellAt(r, c)) {
        e.preventDefault();
        editing = true;
        editTyping = false; // 退格进入：编辑模式，方向键在格内移动光标
        if (editOriginal === null) editOriginal = getCellModelValue(r, c);
        const start = el.selectionStart ?? el.value.length;
        const end = el.selectionEnd ?? el.value.length;
        let caret;
        if (start !== end) {
          el.value = el.value.slice(0, start) + el.value.slice(end);
          caret = start;
        } else {
          el.value = el.value.slice(0, Math.max(0, start - 1)) + el.value.slice(start);
          caret = Math.max(0, start - 1);
        }
        el.dispatchEvent(new Event("input", { bubbles: true }));
        try { el.setSelectionRange(caret, caret); } catch {}
        return;
      }
      if (selRect() && hasEditableInRect(selRect())) {
        pushUndo(); // 清空前存快照，Ctrl+Z 可复原
        clearRange(selRect());
        e.preventDefault();
        editing = false;
        editOriginal = null;
        recomputeAndRefresh();
      }
      return;
    }
    if (key === "Delete") {
      if (selRect() && hasEditableInRect(selRect())) {
        pushUndo(); // 清空前存快照，Ctrl+Z 可复原
        clearRange(selRect());
        e.preventDefault();
        editing = false;
        editOriginal = null;
        recomputeAndRefresh();
      }
      return;
    }
    // 下拉框输入首字符快速选中（Excel 行为）
    if (isSelect && key.length === 1 && !shift) {
      const opts = Array.from(e.target.options).filter((o) => o.value && o.value !== "");
      const hit = opts.find((o) => o.text.trim().toLowerCase().startsWith(key.toLowerCase()));
      if (hit) {
        e.preventDefault();
        e.target.value = hit.value;
        e.target.dispatchEvent(new Event("change", { bubbles: true }));
      }
      return;
    }
    // 直接输入字符：Excel 替换语义——选中非编辑态打字覆盖原内容，编辑框以键入字符开头
    if (isInput && editableCellAt(r, c) && key.length === 1) {
      e.preventDefault();
      const el = e.target;
      editOriginal = getCellModelValue(r, c);
      el.value = key;
      editing = true;
      editTyping = true; // 直接键入：输入模式，方向键提交并移动单元格
      el.dispatchEvent(new Event("input", { bubbles: true }));
      try { el.setSelectionRange(1, 1); } catch {}
    }
  });

  // 存在鼠标划选的文字选区时返回 true（放行 Ctrl+C 原生复制选中文字，
  // 不被单元格/调查表的 copy 处理器拦截；表格矩形选区不产生 DOM 文字选区，互不影响）
  function hasTextSelection() {
    const s = window.getSelection();
    return !!(s && s.rangeCount > 0 && !s.isCollapsed && String(s).trim() !== "");
  }

  // 复制：与调查表一致挂 document（布防框/选区态焦点不在表格内也能响应）；
  // 编辑中（焦点在表格输入框上）走浏览器原生复制。
  // 仅主表页签生效：调查表的 copy 处理器同样挂 document，需避免互相覆盖剪贴板内容
  document.addEventListener("copy", (e) => {
    if (!$("tab-main").classList.contains("active")) return;
    const ae = document.activeElement;
    if (hasTextSelection()) return; // 用户用鼠标划选了文字：放行原生复制
    if (ae && (ae.tagName === "INPUT" || ae.tagName === "SELECT") && gridBody.contains(ae)) return; // 编辑中走原生复制
    if (!cur) return;
    const rect = selRect();
    if (!rect) return;
    const lines = [];
    for (let r = rect.r1; r <= rect.r2; r++) {
      const cells = [];
      for (let c = rect.c1; c <= rect.c2; c++) {
        const col = ALL_COLS[c];
        let v = "";
        if (r < rows.length) {
          if (INPUT_COLS.includes(col)) v = rows[r].input[col];
          else if (MANUAL_COLS.includes(col)) v = rows[r].values[col] ?? rows[r].manual[col];
          else v = rows[r].values[col];
        }
        cells.push(v === null || v === undefined ? "" : String(v));
      }
      lines.push(cells.join("\t"));
    }
    if (e.clipboardData) {
      e.clipboardData.setData("text/plain", lines.join("\n"));
      e.preventDefault();
    }
  });

  // 解析 Excel 粘贴文本（与调查表一致）：Tab 分列、换行分行；
  // 含换行/引号/Tab 的单元格被 Excel 包在双引号内（"" 为字面引号）
  function parseTsvGrid(text) {
    const grid = [];
    let row = [];
    let cell = "";
    let inQuotes = false;
    for (let i = 0; i < text.length; i++) {
      const ch = text[i];
      if (inQuotes) {
        if (ch === '"') {
          if (text[i + 1] === '"') { cell += '"'; i++; } // "" → 字面引号
          else inQuotes = false;
        } else cell += ch;
      } else if (ch === '"') {
        inQuotes = true;
      } else if (ch === "\t") {
        row.push(cell); cell = "";
      } else if (ch === "\n") {
        row.push(cell); grid.push(row); row = []; cell = "";
      } else if (ch === "\r") {
        // 跳过（\r\n 或独立 \r 都由 \n 分支处理）
      } else {
        cell += ch;
      }
    }
    if (cell !== "" || row.length) { row.push(cell); grid.push(row); }
    return grid;
  }

  // 粘贴：与调查表一致挂 document（布防框/选区态焦点不在表格内，paste 挂 gridBody 收不到）；
  // 粘贴基准 = 选区左上角；有选区时按选区大小将剪贴板内容按行列规律重复填充，
  // 无选区（或单格选区）时按剪贴板内容大小直接粘贴
  document.addEventListener("paste", (e) => {
    if (!$("tab-main").classList.contains("active")) return;
    const ae = document.activeElement;
    const onArm = arm && ae === arm.ta;
    // 编辑中且无 Tab 的多行纯文本：在光标处插入（含换行并入当前格，不拆成上下两格）
    // 布防框不代表编辑态（其值不入模型），排除在外
    const editEl = ae && !onArm && ae.tagName === "INPUT" && gridBody.contains(ae) ? ae : null;
    const text = e.clipboardData ? e.clipboardData.getData("text/plain") : "";
    if (!text) return;
    if (editEl && !text.includes("\t")) {
      e.preventDefault();
      const merged = text.replace(/\r\n/g, "\n").replace(/\r/g, "\n").replace(/\n+$/, "");
      const st = editEl.selectionStart ?? editEl.value.length;
      const en = editEl.selectionEnd ?? st;
      editEl.setRangeText(merged, st, en, "end");
      editEl.dispatchEvent(new Event("input", { bubbles: true }));
      return;
    }
    e.preventDefault();
    pushUndo();
    const grid = parseTsvGrid(text);
    // Excel 复制区域末尾常带一个空行，去掉（中间空行保留）
    if (grid.length > 1 && grid[grid.length - 1].length === 1 && grid[grid.length - 1][0] === "") grid.pop();
    if (!grid.length) return;
    const srcH = grid.length;
    const srcW = grid.reduce((m, r) => Math.max(m, r.length), 1);
    let rect = selRect();
    if (!rect || (rect.r1 === rect.r2 && rect.c1 === rect.c2)) {
      const r0 = cur ? cur.r : 0;
      const c0 = cur ? cur.c : 0;
      rect = { r1: r0, c1: c0, r2: r0 + srcH - 1, c2: c0 + srcW - 1 };
    }
    let changed = false;
    // 将复制内容按行列规律重复填充到整个选中区域（复制单值则整片填入）
    for (let r = rect.r1; r <= rect.r2; r++) {
      for (let c = rect.c1; c <= rect.c2; c++) {
        if (c >= ALL_COLS.length) break;
        const col = ALL_COLS[c];
        const isManual = MANUAL_COLS.includes(col);
        // 录入区、自动计算区的手工填写列、备注列均可粘贴（与录入区编辑逻辑一致）
        if (!INPUT_COLS.includes(col) && !TEXT_OVERRIDE_COLS.includes(col) && !isManual) continue;
        const val = (grid[(r - rect.r1) % srcH] || [])[(c - rect.c1) % srcW] ?? "";
        while (rows.length <= r) { rows.push(blankRow()); rowHeights.push(ROW_H); }
        rowOffsets = null;
        if (INPUT_COLS.includes(col)) {
          rows[r].input[col] = val;
          // 接害因素粘贴变化时，备注列按数据库重新自动生成
          if (col === "D") {
            delete rows[r].overridden.BI;
            rows[r].values.BI = "";
          }
        } else if (isManual) {
          rows[r].manual[col] = val; // 手工填写列写入 manual（与手工输入同一数据位）
        } else {
          rows[r].values[col] = val;
          rows[r].overridden[col] = true;
        }
        changed = true;
      }
    }
    if (changed) {
      cur = { r: rect.r1, c: rect.c1 };
      selAnchor = { r: rect.r1, c: rect.c1 };
      editing = false; // renderWindow 重建 tbody 会销毁编辑框，编辑态标志必须同步复位
      editOriginal = null;
      removeArm();
      recomputeAndRefresh();
      renderWindow();
      // 粘贴后恢复焦点到区域左上角，保证可立即用 Delete/方向键继续操作
      revealCell(rect.r1, rect.c1);
      updateSelectionClasses();
      armCell(rect.r1, rect.c1); // 与调查表一致：回到布防态，打字/导航随时可用
    }
  });

  // ---------- 一键清空录入区 ----------
  $("btn-clear-input").addEventListener("click", () => {
    if (!confirm("确定清空录入区全部内容（A~U 录入列与手工填写列）？行结构保留。")) return;
    for (const r of rows) {
      for (const c of INPUT_COLS) r.input[c] = "";
      for (const c of MANUAL_COLS) r.manual[c] = "";
      r.overridden = {};
      for (const c of OVERRIDE_COLS) r.values[c] = "";
      for (const c of TEXT_OVERRIDE_COLS) { r.values[c] = ""; delete r.overridden[c]; }
    }
    selStart = selEnd = selAnchor = null;
    cur = null;
    recomputeAndRefresh();
    renderWindow();
  });

  // ---------- 全屏显示：主表铺满浏览器窗口，操作按钮浮动在顶部 ----------
  const FS_BTN = $("btn-fs");
  const FS_BAR = $("fs-bar");

  function isFsActive() {
    return !!(document.fullscreenElement || document.webkitFullscreenElement);
  }

  function enterFullscreen() {
    const el = document.documentElement;
    const req = el.requestFullscreen || el.webkitRequestFullscreen;
    if (req) req.call(el);
    else {
      // 浏览器不支持 Fullscreen API 时降级为铺满视口
      document.body.classList.add("fullscreen-mode");
      FS_BAR.classList.remove("hidden");
      FS_BTN.textContent = "退出全屏";
      scheduleFitScrollWrap();
    }
  }

  function exitFullscreen() {
    const ex = document.exitFullscreen || document.webkitExitFullscreen;
    if (ex && (document.fullscreenElement || document.webkitFullscreenElement)) ex.call(document);
    else {
      document.body.classList.remove("fullscreen-mode");
      FS_BAR.classList.add("hidden");
      FS_BTN.textContent = "⛶ 全屏";
      scheduleFitScrollWrap();
    }
  }

  function syncFsUi() {
    const fs = isFsActive();
    document.body.classList.toggle("fullscreen-mode", fs);
    FS_BAR.classList.toggle("hidden", !fs);
    FS_BTN.textContent = fs ? "退出全屏" : "⛶ 全屏";
    // 进出全屏会隐藏顶栏/页签，容器顶边整体上移 → 重新钳一次高度
    scheduleFitScrollWrap();
  }

  FS_BTN.addEventListener("click", () => {
    if (isFsActive()) exitFullscreen();
    else enterFullscreen();
  });
  document.addEventListener("fullscreenchange", syncFsUi);
  document.addEventListener("webkitfullscreenchange", syncFsUi);
  document.addEventListener("keydown", (e) => {
    if (e.key === "Escape" && isFsActive() && !document.querySelector(".modal:not(.hidden)")) {
      exitFullscreen();
    }
  });

  // 浮动操作条按钮转发到顶部同名按钮，复用原有逻辑
  const fsActions = {
    "fs-import": "btn-import",
    "fs-export": "btn-export",
    "fs-upload": "btn-upload",
    "fs-save": "btn-save",
    "fs-db": "btn-db",
    "fs-gh": "btn-gh",
    "fs-reset": "btn-reset",
  };
  for (const [fsId, origId] of Object.entries(fsActions)) {
    $(fsId).addEventListener("click", () => $(origId).click());
  }
  $("fs-exit").addEventListener("click", exitFullscreen);

  // ---------- 滚动容器高度钳制：横向滚动条必须贴在浏览器窗口底部 ----------
  // 背景：主表 / 调查表 / 危害因素库的滚动容器都是 flex:1 + min-height:0，靠 flex 收缩把底边压在
  //      窗口底部。个别浏览器（360 极速/兼容模式、部分老内核）对「flex 子项按剩余高度收缩」支持
  //      不到位，容器会被整表内容撑高 → 横向滚动条掉到页面最下面，要先把页面滚到底才能拖。
  // 做法：不依赖 flex，按视口实测「容器顶边到窗口底部还剩多少」，用 max-height 兜底钳住：
  //      flex 正常时 max-height 恰好等于原高度（视觉零变化），flex 失效时也能把滚动条钉在窗口底部。
  const FIT_BOTTOM_GAP = 12; // 与 .tab-panel 的 padding-bottom 一致（12px）
  function fitActiveScrollWrap() {
    const panel = document.querySelector(".tab-panel.active");
    if (!panel) return;
    // 报告页 PDF 打开时整页纵向滚动（body.pdf-open），此时不能钳高度
    if (document.body.classList.contains("pdf-open")) return;
    const wrap = panel.querySelector(".grid-wrap, .hazard-wrap");
    if (!wrap) return;
    const top = wrap.getBoundingClientRect().top;
    // 窗口极矮时至少留 120px，避免把容器压没；正常窗口下 avail 就是「顶边到窗口底部」的剩余空间
    const avail = Math.max(120, Math.floor(window.innerHeight - top - FIT_BOTTOM_GAP));
    if (wrap.dataset.fitMax === String(avail)) return;
    wrap.dataset.fitMax = String(avail);
    wrap.style.maxHeight = avail + "px";
  }
  let fitRaf = 0;
  function scheduleFitScrollWrap() {
    if (fitRaf) return;
    const raf = window.requestAnimationFrame || ((fn) => setTimeout(fn, 16));
    fitRaf = raf(() => {
      fitRaf = 0;
      fitActiveScrollWrap();
    });
  }
  window.addEventListener("resize", scheduleFitScrollWrap);
  window.addEventListener("orientationchange", scheduleFitScrollWrap);
  // 页面被整体滚动（如从报告页 PDF 返回）时也要重算一次
  window.addEventListener("scroll", scheduleFitScrollWrap, { passive: true });
  if (window.visualViewport) window.visualViewport.addEventListener("resize", scheduleFitScrollWrap);
  if (document.fonts && document.fonts.ready) {
    document.fonts.ready.then(scheduleFitScrollWrap).catch(() => {});
  }
  // 顶栏/页签/提示条/工具栏换行都会改变容器顶边，尺寸一变就重算（ResizeObserver 不支持时靠 resize 兜底）
  if (typeof ResizeObserver !== "undefined") {
    const fitRo = new ResizeObserver(scheduleFitScrollWrap);
    document.querySelectorAll(".topbar, nav.tabs, #storage-notice, #sync-status, .grid-toolbar").forEach((el) => {
      try { fitRo.observe(el); } catch {}
    });
  }
  scheduleFitScrollWrap();

  // ---------- 数据记录与参考库存储：本地服务 / GitHub API / 临时模式 ----------
  const RECORDS_KEY = "samplingPlanRecords_v1"; // 仅用于“临时模式”兜底
  const LIBRARY_KEY = "samplingPlanLibrary_v1";
  const GH_CONFIG_KEY = "samplingPlanGithubConfig_v1";
  const GH_PATH_DEFAULT = "sampling-plan-app/data/records.json";
  const GH_LIB_PATH_DEFAULT = "sampling-plan-app/data/library.json";
  let storageMode = "detecting";
  let ghSha = null;
  let libSha = null;
  let libSyncTimer = null;

  function loadGithubConfig() {
    try {
      return JSON.parse(localStorage.getItem(GH_CONFIG_KEY)) || null;
    } catch {
      return null;
    }
  }
  function saveGithubConfig(cfg) {
    try {
      localStorage.setItem(GH_CONFIG_KEY, JSON.stringify(cfg));
      return true;
    } catch {
      return false;
    }
  }
  function clearGithubConfig() {
    try {
      localStorage.removeItem(GH_CONFIG_KEY);
    } catch {}
  }

  function setStorageNotice(show, text) {
    const el = $("storage-notice");
    if (!el) return;
    if (text) el.innerHTML = text;
    el.classList.toggle("hidden", !show);
  }

  function setSyncStatus(state, msg) {
    const el = $("sync-status");
    if (!el) return;
    const cfg = loadGithubConfig();
    if (!cfg || !cfg.repo) {
      el.classList.add("hidden");
      return;
    }
    el.classList.remove("hidden");
    const t = new Date().toLocaleTimeString("zh-CN", { hour12: false });
    if (state === "ok") {
      el.className = "sync-status ok";
      el.innerHTML = `✓ 已从 GitHub 同步（${t}）：<b>${escHtml(cfg.repo)}</b>，保存的数据将直接写回 GitHub。`;
    } else if (state === "err") {
      el.className = "sync-status err";
      el.innerHTML = `✕ GitHub 同步失败（${t}）：${escHtml(msg || "未知错误")}，本次使用本地数据。`;
    } else {
      el.className = "sync-status syncing";
      el.innerHTML = `⟳ 正在从 GitHub 同步…（${escHtml(cfg.repo)}）`;
    }
  }

  function hasGithubConfig() {
    const cfg = loadGithubConfig();
    return !!(cfg && cfg.repo && cfg.token);
  }

  function noticeHtml() {
    if (storageMode === "server") return "";
    if (storageMode === "github") {
      return "当前为静态网页模式，数据通过 GitHub API 保存到仓库中的 <b>data/records.json</b>。";
    }
    if (storageMode === "static-unconfigured") {
      return '当前为静态网页模式且未配置 GitHub：请在「<b>GitHub 配置</b>」中填写仓库与 Token，保存的数据将直接写入 GitHub 仓库的 <b>sampling-plan-app/data/records.json</b>；未配置时数据仅暂存浏览器。';
    }
    return '当前为「直接打开页面」模式，数据仅暂存于浏览器。请通过「<b>启动采样计划软件.bat</b>」打开软件，数据将保存到项目文件夹 <b>data\\records.json</b>。';
  }

  async function detectStorageMode() {
    if (window.location.protocol === "http:" || window.location.protocol === "https:") {
      try {
        const res = await fetch("/api/health", { cache: "no-store" });
        if (res.ok) {
          storageMode = "server";
          return;
        }
      } catch {}
      const cfg = loadGithubConfig();
      storageMode = cfg && cfg.repo && cfg.token ? "github" : "static-unconfigured";
      return;
    }
    storageMode = "temp";
  }

  async function ensureMode() {
    if (storageMode === "detecting") await detectStorageMode();
  }

  // localStorage 读写（仅在 static/temp 模式下使用）
  function readLocalFull() {
    try {
      const s = localStorage.getItem(RECORDS_KEY);
      const v = s ? JSON.parse(s) : [];
      return Array.isArray(v) ? v : [];
    } catch {
      return [];
    }
  }

  function writeLocalFull(list) {
    try { localStorage.setItem(RECORDS_KEY, JSON.stringify(list)); } catch {}
  }

  function upsertLocalFull(rec) {
    const list = readLocalFull().filter((r) => r.id !== rec.id);
    list.unshift(rec);
    writeLocalFull(list);
  }

  function removeFromLocalFull(id) {
    writeLocalFull(readLocalFull().filter((r) => r.id !== id));
  }

  async function loadRecords() {
    await ensureMode();
    // 各存储端独立运作，不再跨端同步（不再 mirror 到 localStorage / 不再从多端读取后合并）
    if (storageMode === "server") {
      try {
        const res = await fetch("/api/records", { cache: "no-store" });
        if (!res.ok) throw new Error("HTTP " + res.status);
        return await res.json();
      } catch {
        setStorageNotice(true);
        return [];
      }
    }
    if (storageMode === "github") {
      setSyncStatus("syncing");
      try {
        const index = await githubLoadIndex();
        setSyncStatus("ok");
        return index;
      } catch (e) {
        setSyncStatus("err", e.message);
        alert("读取 GitHub 数据失败：" + e.message);
        return [];
      }
    }
    setStorageNotice(true, noticeHtml());
    return localLoad();
  }

  // 按 id 拉取单条完整记录
  async function loadRecordById(id) {
    await ensureMode();
    if (storageMode === "server") {
      const res = await fetch("/api/records?id=" + encodeURIComponent(id), { cache: "no-store" });
      if (!res.ok) throw new Error("HTTP " + res.status);
      return await res.json();
    }
    if (storageMode === "github") {
      try {
        return await githubLoadRecord(id);
      } catch (e) {
        throw new Error("读取记录失败：" + e.message);
      }
    }
    return readLocalFull().find((r) => r.id === id) || null;
  }

  // 导出备份用：基于已有索引返回全部「完整」记录（含 rows）。索引本身只含元数据，
  // 缺 rows 的按 id 分批并发拉全，避免备份文件里大部分记录没有行数据、导入时被当无效记录丢弃
  async function loadAllFullRecords(index) {
    const metas = index.filter((r) => !Array.isArray(r.rows));
    const fetched = new Map();
    const BATCH = 5;
    for (let i = 0; i < metas.length; i += BATCH) {
      await Promise.all(metas.slice(i, i + BATCH).map(async (meta) => {
        const full = await loadRecordById(meta.id).catch(() => null);
        if (full && Array.isArray(full.rows)) fetched.set(meta.id, full);
      }));
    }
    return index.map((r) => fetched.get(r.id) || r).filter((r) => Array.isArray(r.rows));
  }

  // 保存单条记录（只写当前存储端，不再跨端同步）
  async function persistRecord(rec) {
    await ensureMode();
    rec.updatedAt = rec.updatedAt || new Date().toISOString();
    if (storageMode === "server") {
      try {
        const res = await fetch("/api/records?id=" + encodeURIComponent(rec.id), {
          method: "PUT",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify(rec),
        });
        if (!res.ok) throw new Error("HTTP " + res.status);
        return true;
      } catch (e) {
        setStorageNotice(true, "数据保存失败：未能同步到项目文件夹（本地服务未响应：" + e.message + "）。请通过「启动采样计划软件.bat」打开软件后重试。");
        return false;
      }
    }
    if (storageMode === "github") {
      setSyncStatus("syncing");
      try {
        const ok = await githubPersistRecord(rec);
        setSyncStatus("ok");
        return ok;
      } catch (e) {
        setSyncStatus("err", e.message);
        alert("保存到 GitHub 失败：" + e.message);
        return false;
      }
    }
    setStorageNotice(true, noticeHtml());
    upsertLocalFull(rec);
    return true;
  }

  // 删除单条记录（只删当前存储端，不再跨端同步）
  async function deleteRecordById(id) {
    await ensureMode();
    if (storageMode === "server") {
      try {
        const res = await fetch("/api/records?id=" + encodeURIComponent(id), { method: "DELETE" });
        if (!res.ok) throw new Error("HTTP " + res.status);
        return true;
      } catch (e) {
        alert("删除失败：" + e.message);
        return false;
      }
    }
    if (storageMode === "github") {
      setSyncStatus("syncing");
      try {
        await githubDeleteRecord(id);
        setSyncStatus("ok");
        return true;
      } catch (e) {
        setSyncStatus("err", e.message);
        alert("从 GitHub 删除失败：" + e.message);
        return false;
      }
    }
    removeFromLocalFull(id);
    return true;
  }

  function localLoad() {
    return readLocalFull();
  }

  // GitHub API 读写（静态网页部署模式）：
  // 索引存 cfg.path（records.json），单条记录存同目录 records/<id>.json
  function githubBaseDir(cfg) {
    const p = (cfg.path || GH_PATH_DEFAULT).split("/");
    p.pop(); // 去掉文件名，得到目录
    return p.join("/");
  }

  function githubApiUrl(cfg) {
    const p = (cfg.path || GH_PATH_DEFAULT).split("/").map(encodeURIComponent).join("/");
    const base = `https://api.github.com/repos/${cfg.repo}/contents/${p}`;
    return cfg.branch ? `${base}?ref=${encodeURIComponent(cfg.branch)}` : base;
  }

  function githubFileUrl(cfg, relPath) {
    const p = relPath.split("/").map(encodeURIComponent).join("/");
    const base = `https://api.github.com/repos/${cfg.repo}/contents/${p}`;
    return cfg.branch ? `${base}?ref=${encodeURIComponent(cfg.branch)}` : base;
  }

  function githubRequestUrl(cfg, method, url, body) {
    const ctrl = new AbortController();
    const timer = setTimeout(() => ctrl.abort(), 20000);
    return fetch(url, {
      method,
      headers: {
        Authorization: `Bearer ${cfg.token}`,
        Accept: "application/vnd.github+json",
        "X-GitHub-Api-Version": "2022-11-28",
        ...(body ? { "Content-Type": "application/json" } : {}),
      },
      body: body ? JSON.stringify(body) : undefined,
      signal: ctrl.signal,
    }).finally(() => clearTimeout(timer));
  }

  function githubRequest(cfg, method, body) {
    return githubRequestUrl(cfg, method, githubApiUrl(cfg), body);
  }

  async function githubFetchJson(cfg, relPath) {
    const res = await githubRequestUrl(cfg, "GET", githubFileUrl(cfg, relPath));
    if (res.status === 404) return null;
    if (!res.ok) throw new Error("HTTP " + res.status);
    const data = await res.json();
    return { sha: data.sha, json: JSON.parse(L.decodeUnicodeBase64(data.content)) };
  }

  async function githubPutJson(cfg, relPath, obj, message, sha) {
    const payload = {
      message: message || "更新数据记录（采样计划软件）",
      content: L.encodeUnicodeBase64(JSON.stringify(obj, null, 2)),
      ...(sha ? { sha } : {}),
      ...(cfg.branch ? { branch: cfg.branch } : {}),
    };
    const res = await githubRequestUrl(cfg, "PUT", githubFileUrl(cfg, relPath), payload);
    if (!res.ok) {
      const err = await res.json().catch(() => ({}));
      throw new Error("HTTP " + res.status + "：" + (err.message || "请检查 Token 的 Contents 读/写权限"));
    }
    return (await res.json()).content?.sha || null;
  }

  async function githubDeleteJson(cfg, relPath, sha) {
    const payload = {
      message: "删除数据记录（采样计划软件）",
      sha,
      ...(cfg.branch ? { branch: cfg.branch } : {}),
    };
    const res = await githubRequestUrl(cfg, "DELETE", githubFileUrl(cfg, relPath), payload);
    if (!res.ok && res.status !== 404) {
      const err = await res.json().catch(() => ({}));
      throw new Error("HTTP " + res.status + "：" + (err.message || "删除失败"));
    }
  }

  const recRelPath = (id) => githubBaseDir(loadGithubConfig()) + "/records/" + encodeURIComponent(id) + ".json";

  // 读取索引（旧格式兼容：若索引文件本身是完整记录数组，则整体迁移为分文件结构）
  async function githubLoadIndex() {
    const cfg = loadGithubConfig();
    if (!cfg || !cfg.repo || !cfg.token) throw new Error("未配置 GitHub 仓库或 Token");
    const data = await githubFetchJson(cfg, cfg.path || GH_PATH_DEFAULT);
    if (!data) {
      ghSha = null;
      return [];
    }
    ghSha = data.sha;
    const idx = data.json;
    if (!Array.isArray(idx)) return [];
    if (idx.some((r) => r && Array.isArray(r.rows))) {
      // 旧格式：整表数组 → 逐条写入 records/<id>.json，索引替换为元信息
      const newIndex = [];
      for (const rec of idx) {
        if (!rec || !rec.id) continue;
        await githubPutJson(cfg, recRelPath(rec.id), rec, "迁移数据记录（采样计划软件）", null);
        newIndex.push({ id: rec.id, name: rec.name || "", createdAt: rec.createdAt || "", updatedAt: rec.updatedAt || "" });
      }
      ghSha = await githubPutJson(cfg, cfg.path || GH_PATH_DEFAULT, newIndex, "迁移数据记录索引（采样计划软件）", ghSha);
      return newIndex;
    }
    return idx.filter((r) => r && r.id);
  }

  async function githubLoadRecord(id) {
    const cfg = loadGithubConfig();
    if (!cfg || !cfg.repo || !cfg.token) throw new Error("未配置 GitHub 仓库或 Token");
    const data = await githubFetchJson(cfg, recRelPath(id));
    return data ? data.json : null;
  }

  async function githubPersistRecord(rec) {
    const cfg = loadGithubConfig();
    if (!cfg || !cfg.repo || !cfg.token) throw new Error("未配置 GitHub 仓库或 Token");
    // 写单条文件（409 冲突重试一次）
    let sha = null;
    try {
      const cur = await githubFetchJson(cfg, recRelPath(rec.id));
      sha = cur ? cur.sha : null;
    } catch {}
    for (let attempt = 0; attempt < 2; attempt++) {
      try {
        await githubPutJson(cfg, recRelPath(rec.id), rec, "更新数据记录（采样计划软件）", sha);
        break;
      } catch (e) {
        if (attempt === 0 && String(e.message).includes("409")) {
          const cur = await githubFetchJson(cfg, recRelPath(rec.id)).catch(() => null);
          sha = cur ? cur.sha : null;
          continue;
        }
        throw e;
      }
    }
    // 更新索引
    const index = await githubLoadIndex().catch(() => []);
    const meta = { id: rec.id, name: rec.name || "", createdAt: rec.createdAt || "", updatedAt: rec.updatedAt || "" };
    const pos = index.findIndex((r) => r.id === rec.id);
    if (pos >= 0) index[pos] = meta;
    else index.unshift(meta);
    const idxSha = await githubFetchJson(cfg, cfg.path || GH_PATH_DEFAULT).then((d) => (d ? d.sha : null)).catch(() => null);
    ghSha = await githubPutJson(cfg, cfg.path || GH_PATH_DEFAULT, index, "更新数据记录索引（采样计划软件）", idxSha ?? ghSha);
    return true;
  }

  async function githubDeleteRecord(id) {
    const cfg = loadGithubConfig();
    if (!cfg || !cfg.repo || !cfg.token) throw new Error("未配置 GitHub 仓库或 Token");
    const cur = await githubFetchJson(cfg, recRelPath(id)).catch(() => null);
    if (cur) await githubDeleteJson(cfg, recRelPath(id), cur.sha);
    const index = (await githubLoadIndex().catch(() => [])).filter((r) => r.id !== id);
    const idxSha = await githubFetchJson(cfg, cfg.path || GH_PATH_DEFAULT).then((d) => (d ? d.sha : null)).catch(() => null);
    ghSha = await githubPutJson(cfg, cfg.path || GH_PATH_DEFAULT, index, "更新数据记录索引（采样计划软件）", idxSha ?? ghSha);
    return true;
  }

  // ---------- 危害因素库：加载、保存与自动同步 ----------
  function setLibStatus(state, msg) {
    for (const el of document.querySelectorAll(".lib-status")) {
      const t = new Date().toLocaleTimeString("zh-CN", { hour12: false });
      if (state === "ok") {
        el.className = "status lib-status lib-ok";
        el.textContent = `✓ 参考库已同步 GitHub（${t}）`;
      } else if (state === "local-ok") {
        el.className = "status lib-status lib-ok";
        el.textContent = `✓ 参考库已保存到本地（${t}）`;
      } else if (state === "static-ok") {
        el.className = "status lib-status lib-ok";
        el.textContent = "✓ 参考库：已加载站点 library.json";
      } else if (state === "err") {
        el.className = "status lib-status err";
        el.textContent = `✕ 参考库同步失败：${msg || "未知错误"}`;
      } else if (state === "pending") {
        el.className = "status lib-status";
        el.textContent = "⟳ 参考库待保存…";
      } else if (state === "github-loading") {
        el.className = "status lib-status";
        el.textContent = "⟳ 正在从 GitHub 加载参考库…";
      } else {
        el.className = "status lib-status";
        el.textContent = "参考库：内置数据";
      }
    }
  }

  function normalizeLibrary(obj) {
    if (!obj || typeof obj !== "object") return null;
    const hf = Array.isArray(obj.hazardFactors) ? obj.hazardFactors.filter((h) => h && typeof h === "object") : null;
    if (!hf) return null;
    return { hazardFactors: hf };
  }

  function libraryObject() {
    return {
      hazardFactors: hazardFactors.map((h) => ({ ...h })),
    };
  }

  function localLibraryLoad() {
    try {
      const s = localStorage.getItem(LIBRARY_KEY);
      return s ? normalizeLibrary(JSON.parse(s)) : null;
    } catch {
      return null;
    }
  }

  function localLibraryPersist(lib) {
    try {
      localStorage.setItem(LIBRARY_KEY, JSON.stringify(lib));
      return true;
    } catch (e) {
      alert("参考库本地保存失败：" + e.message);
      return false;
    }
  }

  function githubLibConfig() {
    const cfg = loadGithubConfig();
    if (!cfg) return null;
    return { ...cfg, path: cfg.libPath || GH_LIB_PATH_DEFAULT };
  }

  async function githubLibLoad() {
    const cfg = githubLibConfig();
    if (!cfg || !cfg.repo || !cfg.token) throw new Error("未配置 GitHub 仓库或 Token");
    const res = await githubRequest(cfg, "GET");
    if (res.status === 404) { libSha = null; return null; }
    if (!res.ok) throw new Error("HTTP " + res.status + "（请检查仓库名与 Token 权限）");
    const data = await res.json();
    libSha = data.sha;
    return JSON.parse(L.decodeUnicodeBase64(data.content));
  }

  async function githubLibPersist(lib) {
    const cfg = githubLibConfig();
    if (!cfg || !cfg.repo || !cfg.token) throw new Error("未配置 GitHub 仓库或 Token");
    const content = L.encodeUnicodeBase64(JSON.stringify(lib, null, 2));
    for (let attempt = 0; attempt < 2; attempt++) {
      if (!libSha) {
        const res = await githubRequest(cfg, "GET");
        if (res.status === 404) libSha = null;
        else if (res.ok) libSha = (await res.json()).sha;
        else throw new Error("HTTP " + res.status);
      }
      const payload = {
        message: "更新参考库（危害因素库）",
        content,
        ...(libSha ? { sha: libSha } : {}),
        ...(cfg.branch ? { branch: cfg.branch } : {}),
      };
      const res = await githubRequest(cfg, "PUT", payload);
      if (res.status === 409 && attempt === 0) {
        libSha = null; // 文件被其他端修改，重取 sha 后重试一次
        continue;
      }
      if (!res.ok) {
        const err = await res.json().catch(() => ({}));
        throw new Error("HTTP " + res.status + "：" + (err.message || "请检查 Token 的 Contents 读/写权限"));
      }
      libSha = (await res.json()).content?.sha || libSha;
      return true;
    }
    throw new Error("更新冲突，请稍后重试");
  }

  async function loadLibrary() {
    await ensureMode();
    // 各端独立：按 storageMode 只从一个主端读取，不再跨端比较/合并
    if (storageMode === "server") {
      try {
        const lib = await cloudLibLoad();
        if (lib) {
          setLibStatus("local-ok");
          return normalizeLibrary(lib);
        }
      } catch {
        // Cloudflare KV 不可用时回退到静态文件
      }
      const staticLib = await fetchStaticLibrary();
      if (staticLib) {
        setLibStatus("static-ok");
        return staticLib;
      }
      return localLibraryLoad();
    }
    if (storageMode === "github") {
      setLibStatus("github-loading");
      try {
        const lib = await githubLibLoad();
        if (lib) {
          setLibStatus("ok");
          return normalizeLibrary(lib);
        }
      } catch (e) {
        setLibStatus("err", e.message);
      }
      const staticLib = await fetchStaticLibrary();
      if (staticLib) {
        setLibStatus("static-ok");
        return staticLib;
      }
      return localLibraryLoad();
    }
    // static-unconfigured / temp：回退到静态文件或 localStorage
    const staticLib = await fetchStaticLibrary();
    if (staticLib) {
      setLibStatus("static-ok");
      return staticLib;
    }
    return localLibraryLoad();
  }

  function withLibTimestamp(lib) {
    return { ...lib, updatedAt: new Date().toISOString() };
  }

  async function cloudLibLoad() {
    const res = await fetch("/api/library", { cache: "no-store" });
    if (!res.ok) throw new Error("HTTP " + res.status);
    const data = await res.json();
    return normalizeLibrary(data) ? data : null;
  }

  async function cloudLibPersist(lib) {
    const res = await fetch("/api/library", {
      method: "PUT",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(lib),
    });
    if (!res.ok) throw new Error("HTTP " + res.status);
    return true;
  }

  // 读取站点自带的静态 library.json（GitHub Pages 部署时随仓库同步更新）
  async function fetchStaticLibrary() {
    try {
      const res = await fetch("data/library.json", { cache: "no-store" });
      if (!res.ok) return null;
      return normalizeLibrary(await res.json());
    } catch {
      return null;
    }
  }

  // 参考库保存：按 storageMode 只写一个端，不再跨端回写/fallback
  async function persistLibrary() {
    await ensureMode();
    const stamped = withLibTimestamp(libraryObject());
    if (storageMode === "server") {
      try {
        await cloudLibPersist(stamped);
        setLibStatus("local-ok");
        return true;
      } catch (e) {
        setLibStatus("err", "服务端：" + e.message);
        return false;
      }
    }
    if (storageMode === "github") {
      try {
        await githubLibPersist(stamped);
        setLibStatus("ok");
        return true;
      } catch (e) {
        setLibStatus("err", "GitHub：" + e.message);
        return false;
      }
    }
    const ok = localLibraryPersist(stamped);
    setLibStatus(ok ? "local-ok" : "err", ok ? "" : "本地保存失败");
    return ok;
  }

  // 参考库变更后防抖自动同步（新增/删除/修改后约 1.2 秒写回）
  function scheduleLibrarySync() {
    clearTimeout(libSyncTimer);
    setLibStatus("pending");
    libSyncTimer = setTimeout(() => {
      persistLibrary().catch(() => {});
    }, 1200);
  }

  function isBlankRow(r) {
    return (
      INPUT_COLS.every((c) => (r.input[c] ?? "") === "") &&
      MANUAL_COLS.every((c) => (r.manual[c] ?? "") === "")
    );
  }

  function trimBlankRows(list) {
    let end = list.length;
    while (end > 0 && isBlankRow(list[end - 1])) end--;
    return list.slice(0, end);
  }

  function defaultRecordName() {
    const first = rows.find((r) => !isBlankRow(r));
    const a = first && first.input.A ? first.input.A : "";
    const d = first && first.input.D ? first.input.D : "";
    return [a, d].filter(Boolean).join("_");
  }

  function recordSearchText(rec) {
    const parts = [rec.name];
    if (Array.isArray(rec.rows)) {
      for (const r of rec.rows) parts.push([r.input.A, r.input.B, r.input.C, r.input.D, r.values.AN].filter((v) => v).join(" "));
    }
    return parts.join(" ").toLowerCase();
  }

  // 保存当前表格为一条数据记录（btn-save 与上传成功后联动共用）
  async function saveRecordFlow(defaultName) {
    const contentRows = trimBlankRows(rows);
    // 主表无数据时仍可保存调查表：调查表 6 表全部为空才拦截
    const surveyData = window.SurveySheets && window.SurveySheets.getData ? window.SurveySheets.getData() : null;
    if (!contentRows.length && !surveyData) { alert("当前没有可保存的数据（主表格与调查表均为空）。"); return false; }
    // 索引只拉一次：对话框搜索与覆盖判定共用（原实现搜索、保存各拉一次，多一次网络往返）
    const list = (await loadRecords()).sort((a, b) => (b.updatedAt || "").localeCompare(a.updatedAt || ""));
    const name = await askInput({
      title: "保存数据",
      hint: "为当前数据命名，也可在下方搜索并点选已有记录名，确定后覆盖该记录",
      value: defaultName,
      // 已保存记录列表（点选填入名称，覆盖保存）；_meta 显示行数与保存时间
      recordSearch: async () =>
        list
          .map((r) => ({
            name: r.name,
            _meta: `${Array.isArray(r.rows) ? r.rows.length + " 行 · " : ""}保存于 ${new Date(r.updatedAt).toLocaleString("zh-CN", { hour12: false })}`,
          })),
    });
    if (name === null) return false;
    if (name === "") { alert("名称不能为空。"); return false; }
    const now = new Date().toISOString();
    const snap = L.snapshotRows(contentRows);
    // 附带调查表 6 表数据（全部为空时不写入）
    const existing = list.find((r) => r.name === name);
    let rec;
    if (existing) {
      if (!confirm(`已存在同名记录「${name}」，是否覆盖？`)) return false;
      rec = { ...existing, rows: snap, updatedAt: now };
    } else {
      rec = {
        id: Date.now() + "_" + Math.random().toString(36).slice(2, 8),
        name,
        createdAt: now,
        updatedAt: now,
        rows: snap,
      };
    }
    if (surveyData) rec.survey = surveyData;
    else delete rec.survey;
    // 保存中提示（状态栏 + notice 位），完成或失败后更新
    const notice = $("storage-notice");
    const noticePrev = notice ? notice.innerHTML : "";
    const noticeWasHidden = notice ? notice.classList.contains("hidden") : true;
    if (notice) {
      notice.innerHTML = "⟳ 数据保存中…";
      notice.classList.remove("hidden");
    }
    let ok;
    try {
      ok = await persistRecord(rec);
    } finally {
      // 仅当提示仍是「保存中」才还原；persistRecord 写入的失败说明要保持可见
      if (notice && notice.innerHTML === "⟳ 数据保存中…") {
        if (noticeWasHidden) notice.classList.add("hidden");
        notice.innerHTML = noticePrev;
      }
    }
    if (ok) {
      alert(`已保存「${name}」（${contentRows.length ? contentRows.length + " 行" : ""}${contentRows.length && surveyData ? "，含调查表" : surveyData ? "仅调查表" : ""}）。`);
    } else {
      alert(`数据保存失败：「${name}」未能写入存储，请检查网络或存储配置后重试。`);
    }
    return ok;
  }

  $("btn-save").addEventListener("click", async () => {
    // 上传页已选择项目时，默认名与上传后弹出的保存框一致（年份+单位名称）
    const upName = window.SamplingUpload && window.SamplingUpload.defaultSaveName ? window.SamplingUpload.defaultSaveName() : null;
    await saveRecordFlow(upName || defaultRecordName());
  });

  async function renderDbList() {
    const q = $("db-search").value.trim().toLowerCase();
    const list = (await loadRecords()).sort((a, b) => (b.updatedAt || "").localeCompare(a.updatedAt || ""));
    const shown = q ? list.filter((r) => recordSearchText(r).includes(q)) : list;
    $("db-count").textContent = `共 ${list.length} 条${q ? ` · 匹配 ${shown.length} 条` : ""}`;
    const box = $("db-list");
    if (!shown.length) {
      box.innerHTML = `<div class="db-empty">${q ? "无匹配结果" : "暂无记录，可先点击「保存数据」保存当前表格"}</div>`;
      return;
    }
    box.innerHTML = shown
      .map((r) => {
        const meta = new Date(r.updatedAt).toLocaleString("zh-CN", { hour12: false });
        const rowsArr = Array.isArray(r.rows) ? r.rows : [];
        const preview = rowsArr
          .slice(0, 3)
          .map((row) => `${row.input.A || "?"}｜${row.input.D || ""}`)
          .join("；");
        return (
          `<div class="db-item" data-id="${escAttr(r.id)}">` +
          `<div class="db-item-main">` +
          `<div class="db-item-name">${escHtml(r.name)}</div>` +
          `<div class="db-item-meta">${rowsArr.length ? rowsArr.length + " 行 · " : ""}保存于 ${escHtml(meta)}</div>` +
          `<div class="db-item-preview">${escHtml(preview)}</div>` +
          `</div>` +
          `<div class="db-item-actions">` +
          `<button class="btn small" data-act="rename">重命名</button>` +
          `<button class="btn small primary" data-act="load">调用</button>` +
          `<button class="btn small danger" data-act="del">删除</button>` +
          `</div></div>`
        );
      })
      .join("");
  }

  $("btn-db").addEventListener("click", async () => {
    await renderDbList();
    $("db-modal").classList.remove("hidden");
  });
  // 关闭数据记录弹窗：同时清空搜索框，下次打开不留上次的筛选词
  function closeDbModal() {
    $("db-modal").classList.add("hidden");
    $("db-search").value = "";
  }
  $("db-close").addEventListener("click", closeDbModal);
  // 弹窗搜索框防抖：记录可能上千条，逐键全量过滤+重建 DOM 开销大
  let dbSearchTimer = null;
  $("db-search").addEventListener("input", () => {
    if (dbSearchTimer) clearTimeout(dbSearchTimer);
    dbSearchTimer = setTimeout(() => { dbSearchTimer = null; renderDbList(); }, 200);
  });
  $("db-list").addEventListener("click", async (e) => {
    const btn = e.target.closest("button[data-act]");
    if (!btn) return;
    const item = btn.closest(".db-item");
    const id = item.dataset.id;
    const meta = (await loadRecords()).find((r) => r.id === id);
    if (!meta) return;
    if (btn.dataset.act === "load") {
      // 索引项可能不含 rows（本地无缓存），按 id 拉取完整记录；仅调查表记录（rows 为空但有 survey）且缓存完整时直接使用
      const hasFull = Array.isArray(meta.rows) && (meta.rows.length || meta.survey);
      const rec = hasFull ? meta : await loadRecordById(id);
      if (!rec || !Array.isArray(rec.rows)) { alert("读取记录内容失败，请检查网络后重试。"); return; }
      const hasData = rows.some((r) => !isBlankRow(r));
      if (hasData && !confirm(`将用「${rec.name}」（${rec.rows.length} 行）替换当前表格，是否继续？`)) return;
      rows = L.restoreRows(rec.rows);
      rowHeights = rows.map(() => ROW_H);
      rowOffsets = null;
      selectedRow = -1;
      recomputeAndRefresh();
      renderWindow();
      // 同步还原调查表 6 表数据（旧记录无 survey 字段时清空为默认空表）
      if (window.SurveySheets && window.SurveySheets.setData) window.SurveySheets.setData(rec.survey || null);
      closeDbModal();
      const parts = rec.rows.length ? rec.rows.length + " 行" : (rec.survey ? "仅调查表" : "空记录");
      const suffix = rec.rows.length && rec.survey ? "，含调查表" : "";
      alert(`已调用「${rec.name}」（${parts}${suffix}）。`);
    } else if (btn.dataset.act === "del") {
      if (!confirm(`确定删除记录「${meta.name}」？此操作不可恢复。`)) return;
      if (await deleteRecordById(id)) {
        await renderDbList();
        alert("已删除。");
      }
    } else if (btn.dataset.act === "rename") {
      // 重命名：预填当前名，确认后更新并持久化（重名拒绝）
      const newName = await askInput({
        title: "重命名数据记录",
        hint: `将「${meta.name}」重命名为：`,
        value: meta.name,
      });
      if (newName === null) return;
      const trimmed = newName.trim();
      if (!trimmed) { alert("名称不能为空。"); return; }
      if (trimmed === meta.name) return;
      const list = await loadRecords();
      if (list.some((r) => r.id !== id && r.name === trimmed)) { alert(`已存在同名记录「${trimmed}」，请换一个名称。`); return; }
      // 索引项可能不含 rows（本地无缓存），按 id 拉取完整记录再改名保存
      const rec = Array.isArray(meta.rows) && meta.rows.length ? { ...meta, name: trimmed } : { ...(await loadRecordById(id)), name: trimmed };
      if (!rec || !rec.id) { alert("读取记录内容失败，请检查网络后重试。"); return; }
      if (await persistRecord(rec)) {
        await renderDbList();
        alert(`已重命名为「${trimmed}」。`);
      }
    }
  });

  // 备份导出 / 导入
  $("db-export").addEventListener("click", async () => {
    const all = await loadRecords();
    if (!all.length) { alert("数据库为空，无需备份。"); return; }
    const list = await loadAllFullRecords(all);
    const missing = all.length - list.length;
    if (!list.length) { alert("没有可导出的完整记录（均缺少行数据），无法备份。"); return; }
    // downloadBlob 在 xlsxio 模块上（懒加载）：从未导出过 Excel 时 X 为 null，必须先 ensureXlsx
    await ensureXlsx();
    const blob = new Blob(
      [JSON.stringify({ app: "采样计划软件", version: 1, exportedAt: new Date().toISOString(), records: list }, null, 2)],
      { type: "application/json" }
    );
    X.downloadBlob(blob, `采样计划数据库备份_${new Date().toISOString().slice(0, 10)}.json`);
    if (missing > 0) alert(`已导出 ${list.length} 条记录；另有 ${missing} 条读取行数据失败未包含，可重试导出。`);
  });
  $("db-import").addEventListener("click", () => $("db-file-input").click());
  $("db-file-input").addEventListener("change", async (e) => {
    const file = e.target.files[0];
    if (!file) return;
    try {
      const parsed = JSON.parse(await file.text());
      const list = Array.isArray(parsed) ? parsed : parsed.records;
      if (!Array.isArray(list)) throw new Error("备份文件格式不正确");
      const clean = list.filter((r) => r && typeof r.name === "string" && Array.isArray(r.rows));
      const skipped = list.length - clean.length;
      if (!clean.length) throw new Error("备份文件中没有有效记录" + (skipped ? `（${skipped} 条缺少行数据，可能是旧版本导出的不完整备份，请重新导出）` : ""));
      if (!confirm(`将导入 ${clean.length} 条记录（与现有记录按名称合并，同名覆盖）${skipped ? `；另有 ${skipped} 条缺少行数据将被跳过` : ""}，是否继续？`)) {
        e.target.value = "";
        return;
      }
      // 按名称合并：同名取导入版本，逐条保存（单条存储）
      const existing = await loadRecords();
      const nameMap = new Map(existing.map((r) => [r.name, r]));
      let saved = 0;
      for (const rec of clean) {
        const dup = nameMap.get(rec.name);
        const toSave = dup ? { ...dup, rows: rec.rows, updatedAt: new Date().toISOString() } : rec;
        if (await persistRecord(toSave)) saved++;
      }
      if (saved) {
        await renderDbList();
        alert(`已导入 ${saved} 条记录。`);
      }
    } catch (err) {
      alert("导入失败：" + err.message);
    } finally {
      e.target.value = "";
    }
  });

  // ---------- GitHub 配置（静态网页部署模式） ----------
  $("btn-gh").addEventListener("click", () => {
    const cfg = loadGithubConfig() || {};
    $("gh-repo").value = cfg.repo || "";
    $("gh-branch").value = cfg.branch || "main";
    $("gh-path").value = cfg.path || GH_PATH_DEFAULT;
    $("gh-token").value = cfg.token || "";
    $("gh-show-token").checked = false;
    $("gh-token").type = "password";
    const hint = $("gh-saved-hint");
    if (cfg.token) {
      hint.className = "gh-saved ok";
      hint.textContent = "本机已保存 Token（末尾 " + cfg.token.slice(-6) + "），勾选「显示 Token」可查看完整值。";
    } else {
      hint.className = "gh-saved warn";
      hint.textContent = "本机浏览器中未找到已保存的 Token：请在下框粘贴 Token 后点「保存配置」；仅点「测试连接」不会保存。";
    }
    $("gh-msg").textContent = "";
    $("gh-modal").classList.remove("hidden");
  });
  $("gh-show-token").addEventListener("change", () => {
    $("gh-token").type = $("gh-show-token").checked ? "text" : "password";
  });
  $("gh-close").addEventListener("click", () => $("gh-modal").classList.add("hidden"));
  $("gh-modal").addEventListener("click", (e) => {
    if (e.target.id === "gh-modal") $("gh-modal").classList.add("hidden");
  });
  $("gh-test").addEventListener("click", async () => {
    const repo = $("gh-repo").value.trim();
    const token = $("gh-token").value.trim();
    if (!repo || !repo.includes("/") || !token) {
      $("gh-msg").textContent = "请先填写仓库（用户名/仓库名）与 Token";
      return;
    }
    $("gh-msg").textContent = "正在测试连接…";
    const cfg = {
      repo,
      branch: $("gh-branch").value.trim() || "main",
      path: $("gh-path").value.trim() || GH_PATH_DEFAULT,
      token,
    };
    try {
      const res = await githubRequest(cfg, "GET");
      if (res.status === 404) {
        $("gh-msg").textContent = "连接成功：数据文件尚不存在，首次保存时自动创建。仍需点「保存配置」才会保存并启用。";
      } else if (res.ok) {
        $("gh-msg").textContent = "连接成功：可读写 data/records.json。仍需点「保存配置」才会保存并启用。";
      } else {
        const err = await res.json().catch(() => ({}));
        $("gh-msg").textContent = "连接失败：" + res.status + " " + (err.message || "");
      }
    } catch (e) {
      $("gh-msg").textContent = "连接失败：" + e.message;
    }
  });
  $("gh-save").addEventListener("click", async () => {
    const repo = $("gh-repo").value.trim();
    const token = $("gh-token").value.trim();
    if (!repo || !repo.includes("/")) {
      $("gh-msg").textContent = "仓库格式应为：用户名/仓库名";
      return;
    }
    if (!token) {
      $("gh-msg").textContent = "请填写 Token";
      return;
    }
    const cfg = {
      repo,
      branch: $("gh-branch").value.trim() || "main",
      path: $("gh-path").value.trim() || GH_PATH_DEFAULT,
      token,
    };
    if (saveGithubConfig(cfg)) {
      if (storageMode !== "server") storageMode = "github";
      ghSha = null;
      setStorageNotice(false);
      $("gh-modal").classList.add("hidden");
      alert("GitHub 配置已保存，正在从 GitHub 同步数据…");
      loadRecords().catch(() => {}); // 打开即同步
    } else {
      $("gh-msg").textContent = "保存失败（浏览器存储不可用）";
    }
  });
  $("gh-clear").addEventListener("click", () => {
    if (!confirm("确定清除 GitHub 配置？")) return;
    clearGithubConfig();
    ghSha = null;
    setSyncStatus(null);
    if (storageMode === "github") storageMode = "static-unconfigured";
    setStorageNotice(storageMode !== "server", noticeHtml());
    $("gh-msg").textContent = "已清除配置。";
  });

  // ---------- 页签 ----------
  document.querySelectorAll(".tab").forEach((t) => {
    t.addEventListener("click", () => {
      // 「生成检评报告」等只有动作、没有面板的页签样按钮：不参与页签切换
      if (!t.dataset.tab) return;
      activeTab = t.dataset.tab;
      document.querySelectorAll(".tab").forEach((x) => x.classList.toggle("active", x === t));
      document.querySelectorAll(".tab-panel").forEach((p) => p.classList.toggle("active", p.id === "tab-" + activeTab));
      // 离开「数据报告处理」页签时，关闭内嵌 PDF 预览并解除整页滚动
      if (activeTab !== "report") {
        if (window.SamplingUpload && typeof window.SamplingUpload.hideReportPdf === "function") {
          window.SamplingUpload.hideReportPdf();
        }
        document.body.classList.remove("pdf-open");
      }
      if (activeTab === "hazard") renderHazard();
      if (activeTab === "survey" && window.SurveySheets) window.SurveySheets.refresh();
      if (activeTab === "main") renderWindow();
      // 换页签后容器顶边/高度都变了，重新把滚动容器钉回窗口底部
      scheduleFitScrollWrap();
    });
  });

  // ---------- 危害因素库 ----------
  const HAZARD_HEADERS = ["序号", "识别", "系统名称", "粉尘性质", "定性分析", "委外检测", "计算TWA", "计算STEL", "计算CPE", "计算MAC", "结果保留位数", "存在高毒物品", "不检测原因说明", "物化性质"];
  const HAZARD_KEYS = ["rec", "name", "dust", "qual", "outsource", "twa", "stel", "cpe", "mac", "digits", "highTox", "noTestReason", "physchem"];
  const HAZARD_ROW_H = 30;
  let lastHazardScrollTop = 0;

  function blankHazard() {
    const h = {};
    for (const k of HAZARD_KEYS) h[k] = "";
    return h;
  }

  function renderHazardHead() {
    // 筛选模式下每列表头显示下拉箭头（Excel 式）；有激活筛选的列高亮，当前打开弹层的列为蓝色选中态。
    // 注意：HAZARD_HEADERS 首列是「序号」，不在 HAZARD_KEYS 中，键索引 = 表头索引 - 1
    $("hazard-head").innerHTML =
      `<tr>${HAZARD_HEADERS.map((h, ci) => {
        if (ci === 0) return `<th>${h}</th>`;
        const ki = ci - 1;
        return `<th>${h}${hazardFilterMode ? `<button class="th-filter${hazardFilter[ki] ? " active" : ""}${hazardFilterCi === ki ? " open" : ""}" data-ki="${ki}" title="筛选本列">▼</button>` : ""}</th>`;
      }).join("")}</tr>`;
  }

  // ---------- 危害因素库 Excel 式列筛选 ----------
  // hazardFilter: { 列索引: Set(勾选的显示值) }；无键表示该列未筛选
  let hazardFilter = {};
  let hazardFilterMode = false; // 是否开启筛选模式（表头显示每列箭头）
  let hazardFilterCi = -1; // 当前打开弹层的列

  function closeHazardFilterPop() {
    const pop = $("hazard-filter-pop");
    if (pop) pop.remove();
    if (hazardFilterCi >= 0) {
      hazardFilterCi = -1;
      renderHazardHead(); // 移除列箭头的蓝色选中态
    }
    document.removeEventListener("click", hazardFilterOutside, true);
  }

  function hazardFilterOutside(e) {
    const pop = $("hazard-filter-pop");
    if (pop && !pop.contains(e.target) && !e.target.closest(".th-filter")) closeHazardFilterPop();
  }

  function openHazardFilter(ki, anchor) {
    closeHazardFilterPop();
    hazardFilterCi = ki;
    // closeHazardFilterPop 会重建表头（移除上一列的选中态），传入的 anchor 此时已脱离文档，
    // getBoundingClientRect() 全为 0 会把弹层定位到左上角；因此重新取当前表头里的箭头按钮
    const freshBtn = $("hazard-head").querySelector(`.th-filter[data-ki="${ki}"]`);
    if (freshBtn) {
      anchor = freshBtn;
      freshBtn.classList.add("open");
    }
    // 计数基准：搜索 + 其他列筛选后的行（不含本列），与列表实际显示一致
    const q = $("hazard-search").value.trim();
    const others = Object.entries(hazardFilter).filter(([k]) => Number(k) !== ki);
    const base = hazardFactors.filter((h) =>
      (!q || h.rec.includes(q) || h.name.includes(q)) &&
      others.every(([k, set]) => set.has(fmt(h[HAZARD_KEYS[k]])))
    );
    const counts = new Map();
    for (const h of base) {
      const v = fmt(h[HAZARD_KEYS[ki]]);
      counts.set(v, (counts.get(v) || 0) + 1);
    }
    const values = [...counts.keys()].sort((a, b) => a.localeCompare(b, "zh-CN"));
    const checked = hazardFilter[ki] || new Set(values);
    const headerName = HAZARD_HEADERS[HAZARD_KEYS.indexOf(HAZARD_KEYS[ki]) + 1] || HAZARD_KEYS[ki];
    const pop = document.createElement("div");
    pop.id = "hazard-filter-pop";
    pop.innerHTML =
      `<div class="hfp-title">筛选（${escHtml(headerName)}）</div>` +
      `<div class="hfp-ops">` +
      `<button type="button" data-op="all">全选</button>` +
      `<button type="button" data-op="none">反选</button>` +
      `<button type="button" data-op="clear">清除本列</button>` +
      `</div>` +
      `<div class="hfp-list">` +
      values.map((v) => {
        const has = checked.has(v);
        return `<label class="hfp-item"><input type="checkbox" value="${escAttr(v)}"${has ? " checked" : ""}/>` +
          `<span class="hfp-val">${v === "" ? "（空）" : escHtml(v)}</span>` +
          `<span class="hfp-cnt">${counts.get(v)}</span></label>`;
      }).join("") +
      `</div>` +
      `<div class="hfp-foot"><button type="button" class="btn small primary" data-op="ok">确定</button>` +
      `<button type="button" class="btn small ghost" data-op="cancel">取消</button></div>`;
    document.body.appendChild(pop);
    const r = anchor.getBoundingClientRect();
    pop.style.left = Math.min(r.left, window.innerWidth - 260) + "px";
    pop.style.top = Math.min(r.bottom + 4, window.innerHeight - 320) + "px";
    // 勾选即时生效（Excel 是点确定生效，这里即时刷新更直观；取消则还原）
    const snapshot = new Set(checked);
    // 从弹层勾选框读取选中值集合（存字符串值，不能存元素）
    const readChecked = () => new Set([...pop.querySelectorAll(".hfp-item input:checked")].map((el) => el.value));
    pop.addEventListener("change", () => {
      const cur = readChecked();
      if (cur.size === values.length) delete hazardFilter[ki];
      else hazardFilter[ki] = cur;
      renderHazard();
      renderHazardHead();
      reopenAt(anchor);
    });
    pop.addEventListener("click", (e) => {
      const btn = e.target.closest("button[data-op]");
      if (!btn) return;
      const op = btn.dataset.op;
      if (op === "all" || op === "none") {
        const target = op === "all";
        for (const el of pop.querySelectorAll(".hfp-item input")) el.checked = target;
      } else if (op === "clear") {
        delete hazardFilter[ki];
        closeHazardFilterPop();
        renderHazard();
        renderHazardHead();
        return;
      } else if (op === "cancel") {
        // 取消：清除本列筛选，恢复显示全部内容（不保留打开弹层时的状态）
        delete hazardFilter[ki];
        closeHazardFilterPop();
        renderHazard();
        renderHazardHead();
        return;
      } else if (op === "ok") {
        const cur = readChecked();
        if (cur.size === values.length) delete hazardFilter[ki];
        else hazardFilter[ki] = cur;
        closeHazardFilterPop();
        renderHazard();
        renderHazardHead();
        return;
      }
      // 全选/反选后即时刷新
      const cur = readChecked();
      if (cur.size === values.length) delete hazardFilter[ki];
      else hazardFilter[ki] = cur;
      renderHazard();
      renderHazardHead();
      reopenAt(anchor);
    });
    function reopenAt(a) {
      // 重渲染表头后按钮节点被替换，重新定位弹层
      const btn2 = document.querySelector(`.th-filter[data-ki="${ki}"]`);
      if (btn2 && hazardFilterCi === ki) {
        const r2 = btn2.getBoundingClientRect();
        pop.style.left = Math.min(r2.left, window.innerWidth - 260) + "px";
        pop.style.top = Math.min(r2.bottom + 4, window.innerHeight - 320) + "px";
      }
    }
    setTimeout(() => document.addEventListener("click", hazardFilterOutside, true), 0);
  }

  $("hazard-head").addEventListener("click", (e) => {
    const btn = e.target.closest(".th-filter");
    if (!btn) return;
    e.stopPropagation();
    const ki = Number(btn.dataset.ki);
    if (hazardFilterCi === ki) closeHazardFilterPop();
    else openHazardFilter(ki, btn);
  });

  // 工具栏「筛选」按钮：切换筛选模式（表头显示/收起每列箭头）；
  // 关闭时清空全部列筛选，恢复显示原始内容
  $("hazard-filter").addEventListener("click", () => {
    hazardFilterMode = !hazardFilterMode;
    $("hazard-filter").classList.toggle("active", hazardFilterMode); // 筛选开启时按钮加深
    closeHazardFilterPop();
    if (!hazardFilterMode) hazardFilter = {};
    renderHazardHead();
    renderHazard();
  });

  function renderHazard() {
    const q = $("hazard-search").value.trim();
    const list = hazardFactors
      .map((h, idx) => ({ h, idx }))
      .filter((x) => !q || x.h.rec.includes(q) || x.h.name.includes(q))
      // 列筛选：每列勾选值之间是「或」，列与列之间是「与」（Excel 语义）
      .filter((x) => Object.entries(hazardFilter).every(([ci, set]) => set.has(fmt(x.h[HAZARD_KEYS[ci]]))));
    const body = $("hazard-body");
    const wrap = document.querySelector(".hazard-wrap");
    // 窗口化渲染：只生成可见行，大幅降低点击/删除/搜索时的 DOM 开销
    const st = wrap ? wrap.scrollTop : 0;
    const ch = wrap ? wrap.clientHeight : 600;
    const start = Math.max(0, Math.floor(st / HAZARD_ROW_H) - 10);
    const visible = Math.ceil(ch / HAZARD_ROW_H) + 22;
    const end = Math.min(list.length, start + visible);
    let html = "";
    // 顶部占位行：保证表格总高度恒定（list.length × 行高），滚动位置才能稳定推进
    const topSpacer = start * HAZARD_ROW_H;
    if (topSpacer > 0) html += `<tr class="hazard-spacer" style="height:${topSpacer}px"><td colspan="${HAZARD_KEYS.length + 1}"></td></tr>`;
    for (let i = start; i < end; i++) {
      const { h, idx: absIdx } = list[i];
      const sel = absIdx === selectedHazard;
      html += `<tr data-h="${absIdx}"${sel ? ' class="selected"' : ""}>` +
        `<td class="rowno${sel ? " selected" : ""}" data-h="${absIdx}">${absIdx + 1}</td>` +
        HAZARD_KEYS.map((k, ci) => {
          const val = fmt(h[k]);
          // 全列改为纯文本输入（已取消下拉）：与主表录入区一致，支持直接键入覆盖/双击编辑/键盘导航
          const inner = `<input data-k="${k}" value="${escAttr(val)}">`;
          return `<td class="${ci === 9 ? "cell-num" : ""}" data-hc="${ci}">${inner}</td>`;
        }).join("") + `</tr>`;
    }
    const spacer = Math.max(0, list.length - end) * HAZARD_ROW_H;
    if (spacer > 0) html += `<tr class="hazard-spacer" style="height:${spacer}px"><td colspan="${HAZARD_KEYS.length + 1}"></td></tr>`;
    body.innerHTML = html;
    $("hazard-status").textContent = `共 ${hazardFactors.length} 条 · 显示 ${list.length} 条`;
    applyHazardWidths();
    hazApplySelection();
  }

  // 当前显示列表（搜索/列筛选后的可见行，按显示顺序），元素为绝对下标
  function hazardDisplayList() {
    const q = $("hazard-search").value.trim();
    return hazardFactors
      .map((h, idx) => ({ h, idx }))
      .filter((x) => !q || x.h.rec.includes(q) || x.h.name.includes(q))
      .filter((x) => Object.entries(hazardFilter).every(([ci, set]) => set.has(fmt(x.h[HAZARD_KEYS[ci]]))))
      .map((x) => x.idx);
  }

  const hazardWrap = document.querySelector(".hazard-wrap");
  if (hazardWrap) {
    hazardWrap.addEventListener("scroll", () => {
      if (hzArm) { hazSyncArmPosition(); return; } // 布防框跟随当前格重定位，不做窗口化重绘
      if (Math.abs(hazardWrap.scrollTop - lastHazardScrollTop) > HAZARD_ROW_H) {
        lastHazardScrollTop = hazardWrap.scrollTop;
        renderHazard();
      }
    });
  }

  // ---------- 危害因素库：单元格编辑（与主表录入区一致的 Excel 语义） ----------
  // 单击仅选中（布防隐形编辑框），打字/输入法直接覆盖，双击/F2 进入编辑；方向键/Enter/Tab 导航；
  // 选区高亮（sel/cur/hl-row/hl-col）、Delete/Backspace 清空、Ctrl+C/X/V、Ctrl+Z 撤销。
  // ★ 已取消所有下拉列：全列均为纯文本输入，编辑逻辑与主表录入区完全一致。
  const HAZARD_NCOL = HAZARD_KEYS.length;
  let hzCur = null;         // 当前单元格 { r: 绝对下标, c: 列索引 }
  let hzSelStart = null;
  let hzSelEnd = null;
  let hzSelAnchor = null;
  let hzDragging = false;
  let hzEditing = false;
  let hzEditTyping = false;
  let hzEditOriginal = null;
  let hzArm = null;         // { r, c, ta, composing }
  let hzEdge = 0;           // 自动扩行边界：末行继续向下时自动补空行
  let lastHazardMouse = null; // 最近一次鼠标位置，双击时用于放置光标

  // 已取消下拉列：所有列都是可编辑文本格（保留函数以便未来扩展）
  function hazIsSelectCol(ci) { return false; }
  function hazEditableCol(ci) { return ci >= 0 && ci < HAZARD_NCOL; }

  function hazTd(r, ci) {
    const tr = $("hazard-body").querySelector(`tr[data-h="${r}"]`);
    return tr ? tr.querySelector(`td[data-hc="${ci}"]`) : null;
  }
  function hazGetValue(r, ci) {
    const h = hazardFactors[r];
    return h ? fmt(h[HAZARD_KEYS[ci]]) : "";
  }
  function hazSetValue(r, ci, v) {
    const h = hazardFactors[r];
    if (h) h[HAZARD_KEYS[ci]] = v;
  }
  function hazRect() {
    if (!hzSelStart || !hzSelEnd) return null;
    return {
      r1: Math.min(hzSelStart.r, hzSelEnd.r), r2: Math.max(hzSelStart.r, hzSelEnd.r),
      c1: Math.min(hzSelStart.c, hzSelEnd.c), c2: Math.max(hzSelStart.c, hzSelEnd.c),
    };
  }

  // 选区/当前格高亮：按选区矩形与当前格给 td 打类（渲染是窗口化的，全量扫描可视行即可）
  function hazApplySelection() {
    const rect = hazRect();
    // 单击也会产生 1×1 选区；多于一个单元格才视为“拖选”，让行列高亮让位
    const multi = !!(rect && (rect.r1 !== rect.r2 || rect.c1 !== rect.c2));
    for (const tr of $("hazard-body").querySelectorAll("tr[data-h]")) {
      const r = Number(tr.dataset.h);
      for (const td of tr.querySelectorAll("td[data-hc]")) {
        const c = Number(td.dataset.hc);
        const inSel = !!rect && r >= rect.r1 && r <= rect.r2 && c >= rect.c1 && c <= rect.c2;
        const isCur = !!hzCur && r === hzCur.r && c === hzCur.c;
        td.classList.toggle("sel", inSel);
        td.classList.toggle("cur", isCur);
        td.classList.toggle("hl-row", !multi && !!hzCur && r === hzCur.r && !isCur);
        td.classList.toggle("hl-col", !multi && !!hzCur && c === hzCur.c && !isCur);
      }
    }
  }

  // 把当前行所属的可见列表下标 → 绝对下标；hazMoveCur 在显示顺序上移动
  function hazDisplayIndexOf(abs) { return hazardDisplayList().indexOf(abs); }

  // 聚焦/布防当前单元格（移动落点保持「选中非编辑」态）
  function hazFocusCurrentCell() {
    if (!hzCur) return;
    const td = hazTd(hzCur.r, hzCur.c);
    if (!td) return;
    if (hazIsSelectCol(hzCur.c)) {
      const sel = td.querySelector("select");
      if (sel) sel.focus({ preventScroll: true });
      return;
    }
    if (hazEditableCol(hzCur.c)) hazArmCell(hzCur.r, hzCur.c);
  }

  function hazRemoveArm() {
    if (hzArm) { hzArm.ta.remove(); hzArm = null; }
  }

  // 布防隐形编辑框（单击仅选中，打字/双击才进入编辑）
  function hazArmCell(r, ci) {
    hazRemoveArm();
    if (!hzCur || hzCur.r !== r || hzCur.c !== ci) return;
    if (!hazEditableCol(ci) || hazIsSelectCol(ci)) return;
    const td = hazTd(r, ci);
    if (!td) return;
    const rect = td.getBoundingClientRect();
    const ta = document.createElement("textarea");
    ta.className = "grid-arm";
    ta.value = "";
    ta.style.left = rect.left + "px";
    ta.style.top = rect.top + "px";
    ta.style.width = rect.width + "px";
    ta.style.height = rect.height + "px";
    document.body.appendChild(ta);
    ta.focus();
    ta.addEventListener("compositionstart", () => { if (hzArm) hzArm.composing = true; });
    ta.addEventListener("compositionend", () => { if (hzArm) { hzArm.composing = false; hazArmReveal(); } });
    ta.addEventListener("input", () => { if (hzArm && !hzArm.composing) hazArmReveal(); });
    hzArm = { r, c: ci, ta, composing: false };
  }

  // 滚动后布防框跟随当前格重定位（不可见则移除）
  function hazSyncArmPosition() {
    if (!hzArm) return;
    const td = hazTd(hzArm.r, hzArm.c);
    const wrap = document.querySelector(".hazard-wrap");
    if (!td || !wrap) { hazRemoveArm(); return; }
    const r = td.getBoundingClientRect();
    const w = wrap.getBoundingClientRect();
    if (r.bottom <= w.top || r.top >= w.bottom || r.right <= w.left || r.left >= w.right) { hazRemoveArm(); return; }
    hzArm.ta.style.left = r.left + "px";
    hzArm.ta.style.top = r.top + "px";
    hzArm.ta.style.width = r.width + "px";
    hzArm.ta.style.height = r.height + "px";
  }

  // 布防框显形：转入正式编辑框（键入文本置于原值之前，光标跟在其后）
  function hazArmReveal() {
    if (!hzArm) return;
    const { r, c, ta } = hzArm;
    const pending = ta.value;
    hazRemoveArm();
    if (!hzCur || hzCur.r !== r || hzCur.c !== c) return;
    const td = hazTd(r, c);
    if (!td) return;
    hzEditing = true;
    hzEditTyping = true; // 直接键入进入：方向键提交并移动（Excel 输入模式）
    hzEditOriginal = hazGetValue(r, c);
    const el = td.querySelector("input");
    if (el) {
      el.value = pending;
      el.dispatchEvent(new Event("input", { bubbles: true }));
      el.focus({ preventScroll: true });
      try { el.setSelectionRange(el.value.length, el.value.length); } catch {}
    }
  }

  // 绝对下标 → 当前显示顺序里的位置（搜索/列筛选后与绝对下标不同）；不在显示列表返回 -1
  function hazDisplayPos(absIdx) {
    return hazardDisplayList().indexOf(absIdx);
  }

  // 滚动到当前格可见并重绘（窗口化渲染）
  function hazRevealCell(r, ci) {
    const wrap = document.querySelector(".hazard-wrap");
    if (!wrap) return;
    // ⚠ 窗口化渲染的行位置按「显示顺序」排，搜索/列筛选后显示位置 ≠ 绝对下标；
    //   用绝对下标算滚动位置会算到很远的地方，进而无谓重绘（并让双击时的 td 失效）
    const pos = hazDisplayPos(r);
    if (pos < 0) { hazApplySelection(); return; }   // 不在当前筛选结果里，无需滚动
    const headH = $("hazard-head").offsetHeight || 30;
    const top = headH + pos * HAZARD_ROW_H;
    const h = HAZARD_ROW_H;
    const ch = wrap.clientHeight;
    let st = wrap.scrollTop;
    if (top < st + headH) st = Math.max(0, top - headH);
    else if (top + h > st + ch) st = top + h - ch;
    if (st !== wrap.scrollTop) { wrap.scrollTop = st; lastHazardScrollTop = st; renderHazard(); }
    // 横向滚动
    const td = hazTd(r, ci);
    if (td) {
      const wrapRect = wrap.getBoundingClientRect();
      const tdRect = td.getBoundingClientRect();
      const left = tdRect.left - wrapRect.left + wrap.scrollLeft;
      const right = tdRect.right - wrapRect.left + wrap.scrollLeft;
      if (left < wrap.scrollLeft) wrap.scrollLeft = left;
      else if (right > wrap.scrollLeft + wrap.clientWidth) wrap.scrollLeft = right - wrap.clientWidth;
    }
    hazApplySelection();
  }

  function hazSetCur(r, ci, opts = {}) {
    if (hazardFactors.length === 0) return;
    const { extend = false, focus = true } = opts;
    r = Math.max(0, Math.min(r, hazardFactors.length - 1));
    ci = Math.max(0, Math.min(ci, HAZARD_NCOL - 1));
    const prev = hzCur;
    hzCur = { r, c: ci };
    hzEditing = false;
    hzEditOriginal = null;
    hazRemoveArm();
    if (extend && (hzSelAnchor || prev)) {
      if (!hzSelAnchor && prev) hzSelAnchor = prev;
      hzSelStart = hzSelAnchor;
      hzSelEnd = { r, c: ci };
    } else {
      hzSelAnchor = { r, c: ci };
      hzSelStart = { r, c: ci };
      hzSelEnd = { r, c: ci };
    }
    // 当前格不在可见窗口内时先滚动重绘（位置按「显示顺序」算，搜索后 ≠ 绝对下标）
    const wrap = document.querySelector(".hazard-wrap");
    if (wrap) {
      const headH = $("hazard-head").offsetHeight || 30;
      const pos = hazDisplayPos(r);
      if (pos >= 0) {
        const top = headH + pos * HAZARD_ROW_H;
        if (top < wrap.scrollTop || top + HAZARD_ROW_H > wrap.scrollTop + wrap.clientHeight - headH) {
          hazRevealCell(r, ci);
          if (focus) hazFocusCurrentCell();
          return;
        }
      }
    }
    hazApplySelection();
    if (focus) hazFocusCurrentCell();
  }

  // 在“显示顺序”上移动：dr 行、dc 列
  function hazMoveCur(dr, dc, opts = {}) {
    if (!hzCur) return;
    const disp = hazardDisplayList();
    if (!disp.length) return;
    let di = disp.indexOf(hzCur.r);
    if (di < 0) di = 0;
    let ci = hzCur.c + dc;
    if (opts.wrap) {
      while (ci >= HAZARD_NCOL) { ci -= HAZARD_NCOL; di += 1; }
      while (ci < 0) { ci += HAZARD_NCOL; di -= 1; }
      if (di < 0) { di = 0; ci = 0; }
    }
    di += dr;
    if (opts.grow && di > disp.length - 1) {
      // 末行继续向下：自动补一行（与主表“grow”一致）
      if (hazardFactors.length < 5000 && dc === 0 && dr > 0) {
        hazardFactors.push(blankHazard());
        renderHazard();
        onHazardChange();
      }
      di = Math.min(di, hazardDisplayList().length - 1);
    }
    di = Math.max(0, Math.min(di, hazardDisplayList().length - 1));
    const nr = hazardDisplayList()[di];
    hazSetCur(nr, ci, opts);
  }

  function hazCommitCurrent() {
    if (!hzCur) return;
    const td = hazTd(hzCur.r, hzCur.c);
    const el = td ? td.querySelector("input,select") : null;
    if (el && hazIsSelectCol(hzCur.c) === false) hazSetValue(hzCur.r, hzCur.c, el.value);
    hzEditing = false;
    hzEditOriginal = null;
    onHazardChange();
  }
  function hazRevertCurrent() {
    if (!hzCur) return;
    const restore = hzEditOriginal === null ? hazGetValue(hzCur.r, hzCur.c) : hzEditOriginal;
    hazSetValue(hzCur.r, hzCur.c, restore);
    const td = hazTd(hzCur.r, hzCur.c);
    if (td) { const el = td.querySelector("input"); if (el) el.value = restore; }
    hzEditing = false;
    hzEditOriginal = null;
    if (!hazIsSelectCol(hzCur.c)) onHazardChange();
  }

  // 清空选区内的可编辑格（跳过下拉列）——同步清空已渲染的输入框 DOM，避免窗口化渲染残留旧值
  function hazClearRange(rect) {
    for (let r = rect.r1; r <= rect.r2; r++) {
      for (let c = rect.c1; c <= rect.c2; c++) {
        if (!hazEditableCol(c) || hazIsSelectCol(c)) continue;
        hazSetValue(r, c, "");
        const td = hazTd(r, c);
        const el = td ? td.querySelector("input") : null;
        if (el && el.value !== "") el.value = "";
      }
    }
  }
  function hazHasEditableInRect(rect) {
    for (let c = rect.c1; c <= rect.c2; c++) if (hazEditableCol(c) && !hazIsSelectCol(c)) return true;
    return false;
  }

  // 点击某单元格 → 设为当前格（doc 里按 data-hc 定位）
  function hazCellFromEvent(e) {
    const td = e.target.closest && e.target.closest("td[data-hc]");
    if (!td) return null;
    const tr = td.closest("tr[data-h]");
    if (!tr) return null;
    return { r: Number(tr.dataset.h), c: Number(td.dataset.hc), td };
  }

  $("hazard-body").addEventListener("input", (e) => {
    const el = e.target;
    if (el.tagName !== "INPUT") return;
    const ci = hazCellFromEvent(e);
    if (!ci) return;
    hazSetValue(ci.r, ci.c, el.value);
    scheduleHazardChange(); // 按键合并重算，降低逐键全量计算的 CPU 占用
  });
  // 已取消下拉列：仅需 input 事件写回模型
  // 行级选中（浅蓝整行）：点击单元格时同步 selectedHazard 与行高亮，不重建表格
  function hazSelectRow(r) {
    selectedHazard = r;
    for (const t of $("hazard-body").querySelectorAll("tr[data-h]")) {
      const sel = Number(t.dataset.h) === r;
      t.classList.toggle("selected", sel);
      const rno = t.querySelector("td.rowno");
      if (rno) rno.classList.toggle("selected", sel);
    }
  }

  // 单击/拖动起点：设置当前格，可编辑文本格布防隐形编辑框（与主表 mousedown 一致）
  $("hazard-body").addEventListener("mousedown", (e) => {
    const cell = hazCellFromEvent(e);
    if (!cell) {
      // 行号列或行内空白：整行选中（行号列无 data-hc，交给 click 兜底重建）
      const rno = e.target.closest && e.target.closest("td.rowno");
      if (rno) {
        hazSelectRow(Number(rno.closest("tr[data-h]").dataset.h));
        hzCur = null;
        hzSelStart = hzSelEnd = hzSelAnchor = null;
        hazRemoveArm();
        hazApplySelection();
      }
      return;
    }
    lastHazardMouse = { x: e.clientX, y: e.clientY };
    hazSelectRow(cell.r);
    // 编辑中点击同一格：走浏览器原生文本选择，不打断编辑（与主表一致）
    if (hzEditing && hzCur && hzCur.r === cell.r && hzCur.c === cell.c) return;
    if (e.shiftKey) {
      hazRemoveArm();
      if (!hzSelAnchor) hzSelAnchor = hzCur || cell;
      hzSelStart = hzSelAnchor;
      hzSelEnd = cell;
      hzCur = { r: cell.r, c: cell.c };
      hzDragging = true;
      hazApplySelection();
      return;
    }
    hzDragging = true;
    e.preventDefault(); // 阻止 mousedown 默认聚焦输入框（靠布防框捕获首键）
    hazSetCur(cell.r, cell.c, { focus: false });
    hazArmCell(cell.r, cell.c);
  });

  // 拖选：鼠标在表格内移动时实时扩展选区（rAF 合帧，与主表一致）
  let hazSelFrame = false;
  $("hazard-body").addEventListener("mouseover", (e) => {
    if (!hzDragging || hzEditing) return;
    const cell = hazCellFromEvent(e);
    if (!cell) return;
    hzSelEnd = { r: cell.r, c: cell.c };
    if (!hazSelFrame) {
      hazSelFrame = true;
      requestAnimationFrame(() => { hazSelFrame = false; hazApplySelection(); });
    }
  });

  document.addEventListener("mouseup", () => { hzDragging = false; });

  // 双击进入编辑（Excel 语义）：与主表一致，光标落在双击处
  $("hazard-body").addEventListener("dblclick", (e) => {
    const cell = hazCellFromEvent(e);
    if (!cell || !hazEditableCol(cell.c) || hazIsSelectCol(cell.c)) return;
    if (!hzCur || hzCur.r !== cell.r || hzCur.c !== cell.c) hazSetCur(cell.r, cell.c, { focus: false });
    hazRemoveArm();
    hzEditing = true;
    hzEditTyping = false; // 双击进入：方向键在格内移动光标（Excel 编辑模式）
    hzEditOriginal = hazGetValue(cell.r, cell.c);
    // 重取 td：hazSetCur 可能触发窗口化重绘，事件里拿到的 cell.td 会变成游离节点
    const td = hazTd(cell.r, cell.c) || cell.td;
    const el = td ? td.querySelector("input") : null;
    if (el) {
      el.focus({ preventScroll: true });
      let pos = el.value.length;
      if (lastHazardMouse && document.caretRangeFromPoint) {
        const range = document.caretRangeFromPoint(lastHazardMouse.x, lastHazardMouse.y);
        if (range && range.startContainer === el) pos = range.startOffset;
      }
      try { el.setSelectionRange(pos, pos); } catch {}
    }
    hazApplySelection();
  });

  $("hazard-body").addEventListener("focusout", (e) => {
    // 焦点离开本格编辑框时结束编辑态（布防框 focusout 不算：编辑尚未开始）
    if (hzEditing && e.target && e.target.tagName === "INPUT" && !hzArm) hzEditing = false;
  });

  // 布防框键盘路由（挂 document：布防框 append 在 body 上，hazard-body 收不到 keydown）
  document.addEventListener("keydown", (e) => {
    if (!hzArm || e.target !== hzArm.ta) return;
    if (e.isComposing || e.key === "Process") return;
    const key = e.key;
    const shift = e.shiftKey;
    if (e.ctrlKey || e.metaKey) return; // Ctrl 组合（含 Ctrl+Z）交给下面文档级处理器
    if (key === "Enter") { e.preventDefault(); hazRemoveArm(); hazMoveCur(shift ? -1 : 1, 0, { grow: true }); return; }
    if (key === "Tab") { e.preventDefault(); hazRemoveArm(); hazMoveCur(0, shift ? -1 : 1, { grow: true, wrap: true }); return; }
    if (key === "F2") { e.preventDefault(); hazArmReveal(); return; }
    if (key === "ArrowDown" || key === "ArrowUp") { e.preventDefault(); hazRemoveArm(); hazMoveCur(key === "ArrowDown" ? 1 : -1, 0, { extend: shift }); return; }
    if (key === "ArrowRight" || key === "ArrowLeft") { e.preventDefault(); hazRemoveArm(); hazMoveCur(0, key === "ArrowRight" ? 1 : -1, { extend: shift }); return; }
    if (key === "Home") { e.preventDefault(); hazRemoveArm(); if (hzCur) hazSetCur(hzCur.r, 0); return; }
    if (key === "End") { e.preventDefault(); hazRemoveArm(); hazSetCur(hzCur ? hzCur.r : 0, HAZARD_NCOL - 1); return; }
    if (key === "PageDown" || key === "PageUp") {
      e.preventDefault(); hazRemoveArm();
      const wrap = document.querySelector(".hazard-wrap");
      const page = Math.max(1, Math.floor((wrap ? wrap.clientHeight : 600) / HAZARD_ROW_H) - 1);
      hazMoveCur(key === "PageDown" ? page : -page, 0, { extend: shift });
      return;
    }
    if (key === "Delete") {
      const rect = hazRect();
      if (rect && hazHasEditableInRect(rect)) { e.preventDefault(); hazClearRange(rect); hazApplySelection(); onHazardChange(); }
      return;
    }
    // 可打印字符/退格：不 preventDefault，交给布防框 input 事件显形（文本由 hazArmReveal 带入编辑框）
  });

  // 危害因素库按键总路由（挂 document）：
  // ① 编辑态（焦点在格内 input）→ 提交/还原/方向键提交并移动；
  // ② 布防态（焦点在布防框）或选区态（焦点在 body）→ 导航/清空/直接键入覆盖。
  // 仅当危害因素库页签激活时生效，避免与主表/调查表的路由互相干扰。
  document.addEventListener("keydown", (e) => {
    if (e.defaultPrevented) return;
    if (!$("tab-hazard").classList.contains("active")) return;
    if (e.isComposing || e.key === "Process") return;
    const t = e.target;
    const inGrid = t === document.body || (t && ($("hazard-body").contains(t) || (hzArm && t === hzArm.ta)));
    if (!inGrid) return; // 搜索框/工具栏等不参与
    const key = e.key;
    const mod = e.ctrlKey || e.metaKey;
    const shift = e.shiftKey;
    const rect = hazRect();
    const isInput = t && t.tagName === "INPUT";

    if (mod) {
      if (hzEditing) return; // 编辑中保留浏览器原生快捷键
      if (key.toLowerCase() === "a") {
        e.preventDefault();
        const disp = hazardDisplayList();
        if (!disp.length) return;
        hzSelAnchor = hzCur || { r: disp[0], c: 0 };
        hzSelStart = { r: disp[0], c: 0 };
        hzSelEnd = { r: disp[disp.length - 1], c: HAZARD_NCOL - 1 };
        hazApplySelection();
        return;
      }
      return; // 其余 Ctrl 组合（复制/粘贴/剪切/撤销）交给专门的 document 处理器
    }

    // F2：进入编辑
    if (key === "F2") {
      e.preventDefault();
      if (hzCur && isInput && !hazIsSelectCol(hzCur.c)) {
        hzEditOriginal = hazGetValue(hzCur.r, hzCur.c);
        hzEditing = true;
        hzEditTyping = false;
        try { t.setSelectionRange(t.value.length, t.value.length); } catch {}
      } else if (hzCur && !hazIsSelectCol(hzCur.c)) {
        hazArmCell(hzCur.r, hzCur.c); // 布防态下 F2 显形为编辑框
        if (hzArm) hazArmReveal();
      }
      return;
    }

    if (hzEditing && isInput) {
      if (key === "Enter") { e.preventDefault(); hazCommitCurrent(); hazMoveCur(shift ? -1 : 1, 0, { grow: true }); return; }
      if (key === "Tab") { e.preventDefault(); hazCommitCurrent(); hazMoveCur(0, shift ? -1 : 1, { grow: true, wrap: true }); return; }
      if (key === "Escape") { e.preventDefault(); hazRevertCurrent(); return; }
      // 直接键入进入的编辑（输入模式）：方向键提交当前格并移动选中单元格
      if (hzEditTyping && !e.altKey && (key === "ArrowDown" || key === "ArrowUp" || key === "ArrowLeft" || key === "ArrowRight")) {
        e.preventDefault();
        hazCommitCurrent();
        hazMoveCur(key === "ArrowDown" ? 1 : key === "ArrowUp" ? -1 : 0, key === "ArrowRight" ? 1 : key === "ArrowLeft" ? -1 : 0, { grow: true });
        return;
      }
      return; // 双击/F2 编辑模式：格内原生光标移动
    }

    // 非编辑态（布防/选区）导航
    if (key === "Enter") { e.preventDefault(); hazMoveCur(shift ? -1 : 1, 0, { grow: true }); return; }
    if (key === "Tab") { e.preventDefault(); hazMoveCur(0, shift ? -1 : 1, { grow: true, wrap: true }); return; }
    if (key === "Escape") {
      hazRemoveArm();
      hzSelStart = hzSelEnd = hzSelAnchor = null;
      hazApplySelection();
      return;
    }
    if (key === "ArrowDown") { e.preventDefault(); hazRemoveArm(); hazMoveCur(1, 0, { extend: shift }); return; }
    if (key === "ArrowUp") { e.preventDefault(); hazRemoveArm(); hazMoveCur(-1, 0, { extend: shift }); return; }
    if (key === "ArrowRight") { e.preventDefault(); hazRemoveArm(); hazMoveCur(0, 1, { extend: shift }); return; }
    if (key === "ArrowLeft") { e.preventDefault(); hazRemoveArm(); hazMoveCur(0, -1, { extend: shift }); return; }
    if (key === "Home") { e.preventDefault(); hazRemoveArm(); if (hzCur) hazSetCur(hzCur.r, 0); return; }
    if (key === "End") { e.preventDefault(); hazRemoveArm(); hazSetCur(hzCur ? hzCur.r : 0, HAZARD_NCOL - 1); return; }
    if (key === "PageDown" || key === "PageUp") {
      e.preventDefault(); hazRemoveArm();
      const wrap = document.querySelector(".hazard-wrap");
      const page = Math.max(1, Math.floor((wrap ? wrap.clientHeight : 600) / HAZARD_ROW_H) - 1);
      hazMoveCur(key === "PageDown" ? page : -page, 0, { extend: shift });
      return;
    }
    if (key === "Delete" || key === "Backspace") {
      if (rect && hazHasEditableInRect(rect)) { e.preventDefault(); hazClearRange(rect); hazApplySelection(); onHazardChange(); }
      return;
    }
    // 直接键入字符：Excel 替换语义——布防框捕获首键后显形，文本以键入字符开头
    if (key.length === 1 && !shift && hzCur && !hzArm) {
      e.preventDefault();
      hazArmCell(hzCur.r, hzCur.c);
      if (hzArm) { hzArm.ta.value = key; hazArmReveal(); }
    }
  });

  // 布防/选区态复制：走当前单元格/选区内容（焦点不在真实输入框时原生复制为空）
  document.addEventListener("copy", (e) => {
    if (!$("tab-hazard").classList.contains("active")) return;
    const ae = document.activeElement;
    const onArm = hzArm && ae === hzArm.ta;
    if (!onArm && ae && (ae.tagName === "INPUT" || ae.tagName === "SELECT") && $("hazard-body").contains(ae)) return; // 编辑中走原生
    const rect = hazRect();
    if (!rect || !hzCur) return;
    if (!onArm && rect.r1 === rect.r2 && rect.c1 === rect.c2) return; // 单格交给原生
    e.preventDefault();
    const lines = [];
    for (let r = rect.r1; r <= rect.r2; r++) {
      const cells = [];
      for (let c = rect.c1; c <= rect.c2; c++) cells.push(hazGetValue(r, c));
      lines.push(cells.join("\t"));
    }
    if (e.clipboardData) e.clipboardData.setData("text/plain", lines.join("\n"));
  });

  // 粘贴：与主表一致——多单元格 TSV 从选区左上角按行列规律填充；单格内的纯文本走原生插入
  document.addEventListener("paste", (e) => {
    if (!$("tab-hazard").classList.contains("active")) return;
    const ae = document.activeElement;
    const onArm = hzArm && ae === hzArm.ta;
    const editEl = ae && !onArm && ae.tagName === "INPUT" && $("hazard-body").contains(ae) ? ae : null;
    const text = e.clipboardData ? e.clipboardData.getData("text/plain") : "";
    if (!text) return;
    if (editEl && !text.includes("\t")) {
      // 编辑中且无 Tab 的纯文本：在光标处插入（含换行并入当前格）
      e.preventDefault();
      const merged = text.replace(/\r\n/g, "\n").replace(/\r/g, "\n").replace(/\n+$/, "");
      const st = editEl.selectionStart ?? editEl.value.length;
      const en = editEl.selectionEnd ?? st;
      editEl.setRangeText(merged, st, en, "end");
      editEl.dispatchEvent(new Event("input", { bubbles: true }));
      return;
    }
    e.preventDefault();
    const grid = parseTsvGrid(text);
    if (grid.length > 1 && grid[grid.length - 1].length === 1 && grid[grid.length - 1][0] === "") grid.pop();
    if (!grid.length) return;
    const srcH = grid.length;
    const srcW = grid.reduce((m, r) => Math.max(m, r.length), 1);
    let rect = hazRect();
    if (!rect || (rect.r1 === rect.r2 && rect.c1 === rect.c2)) {
      const r0 = hzCur ? hzCur.r : 0;
      const c0 = hzCur ? hzCur.c : 0;
      rect = { r1: r0, c1: c0, r2: r0 + srcH - 1, c2: c0 + srcW - 1 };
    }
    let changed = false;
    // 按下标从下往上补齐行，避免插入时下标漂移
    const lastR = Math.min(rect.r2, hazardFactors.length + srcH - 1);
    for (let r = rect.r1; r <= rect.r2; r++) {
      while (hazardFactors.length <= r) hazardFactors.push(blankHazard());
      for (let c = rect.c1; c <= rect.c2; c++) {
        if (c >= HAZARD_NCOL) break;
        if (hazIsSelectCol(c)) continue; // 下拉列不参与粘贴覆盖（保持原生选择）
        const val = (grid[(r - rect.r1) % srcH] || [])[(c - rect.c1) % srcW] ?? "";
        hazSetValue(r, c, val);
        changed = true;
      }
    }
    if (changed) {
      hzCur = { r: rect.r1, c: rect.c1 };
      hzSelAnchor = { r: rect.r1, c: rect.c1 };
      hzEditing = false;
      hzEditOriginal = null;
      hazRemoveArm();
      selectedHazard = rect.r1;
      renderHazard();
      hazRevealCell(rect.r1, rect.c1);
      hazApplySelection();
      hazArmCell(rect.r1, rect.c1); // 回到布防态，打字/导航随时可用
      onHazardChange();
    }
  });

  // 危害因素库搜索防抖：逐键 renderHazard 全量重建开销大
  let hazardSearchTimer = null;
  $("hazard-search").addEventListener("input", () => {
    if (hazardSearchTimer) clearTimeout(hazardSearchTimer);
    hazardSearchTimer = setTimeout(() => {
      hazardSearchTimer = null;
      if (hazardWrap) hazardWrap.scrollTop = 0;
      renderHazard();
    }, 200);
  });
  // ---------- 危害因素库行操作（与主表一致：新增/插入/复制/删除，支持自定义行数） ----------
  // 锚点行：优先用点击选中的行；没有时回退到列表末尾（新增）或直接忽略（插入/复制/删除）
  function hazardAnchor() {
    // selectedHazard 是 hazardFactors 的绝对下标；筛选/搜索下可能不在当前显示列表中，仍按绝对下标操作
    return selectedHazard >= 0 && selectedHazard < hazardFactors.length ? selectedHazard : -1;
  }
  function afterHazardRowsChanged(keepSel) {
    selectedHazard = keepSel;
    renderHazard();
    onHazardChange();
  }
  $("hazard-add").addEventListener("click", async () => {
    const n = await askRowCount("新增行数", 1);
    if (n === null) return;
    if (hazardFactors.length + n > 5000) { alert("总条数不能超过 5000。"); return; }
    for (let i = 0; i < n; i++) hazardFactors.push(blankHazard());
    if (hazardWrap) hazardWrap.scrollTop = hazardWrap.scrollHeight;
    afterHazardRowsChanged(hazardFactors.length - 1);
  });
  $("hazard-insert").addEventListener("click", async () => {
    const n = await askRowCount("插入行数", 1);
    if (n === null) return;
    if (hazardFactors.length + n > 5000) { alert("总条数不能超过 5000。"); return; }
    const anchor = hazardAnchor();
    const at = anchor >= 0 ? anchor + 1 : hazardFactors.length; // 无选中时插到末尾（与新增一致）
    const ins = [];
    for (let i = 0; i < n; i++) ins.push(blankHazard());
    hazardFactors.splice(at, 0, ...ins);
    afterHazardRowsChanged(at);
  });
  $("hazard-copy").addEventListener("click", async () => {
    const at = hazardAnchor();
    if (at < 0) { alert("请先点击选中要复制的行（点击行号或任意单元格）。"); return; }
    const n = await askRowCount("复制行数", 1);
    if (n === null) return;
    if (hazardFactors.length + n > 5000) { alert("总条数不能超过 5000。"); return; }
    const src = hazardFactors[at];
    const copies = [];
    for (let i = 0; i < n; i++) copies.push({ ...src });
    hazardFactors.splice(at + 1, 0, ...copies);
    afterHazardRowsChanged(at + n);
  });
  $("hazard-del").addEventListener("click", async () => {
    const at = hazardAnchor();
    if (at < 0) { alert("请先点击选中要删除的行（点击行号或任意单元格）。"); return; }
    const n = await askRowCount("删除行数", 1);
    if (n === null) return;
    const cnt = Math.min(n, hazardFactors.length - at);
    if (cnt < 1) return;
    if (!confirm(`确定删除从第 ${at + 1} 行起的 ${cnt} 行？`)) return;
    hazardFactors.splice(at, cnt);
    afterHazardRowsChanged(-1);
  });
  $("hazard-restore").addEventListener("click", async () => {
    if (!confirm("恢复为软件内置的默认危害因素库？当前库将被替换。")) return;
    const defaults = await ensureLibraryDefaults();
    hazardFactors = defaults.hazardFactors.map((h) => ({ ...h }));
    selectedHazard = -1;
    renderHazard();
    onHazardChange();
  });

  // 危害因素库按键编辑：合并重算（rebuildDatalist+computeRows 全量较重，逐键触发 CPU 飙升）
  let hazardChangeTimer = null;
  function scheduleHazardChange() {
    if (hazardChangeTimer) clearTimeout(hazardChangeTimer);
    hazardChangeTimer = setTimeout(() => {
      hazardChangeTimer = null;
      onHazardChange();
    }, 300);
  }

  function onHazardChange() {
    if (hazardChangeTimer) { clearTimeout(hazardChangeTimer); hazardChangeTimer = null; }
    rebuildDatalist();
    $("hazard-count").textContent = hazardFactors.length;
    recomputeAndRefresh();
    scheduleLibrarySync();
  }

  // ---------- 联想提示 ----------
  // 录入区「接害因素」(D) 的下拉候选**只取危害因素库的「识别」列(rec)**：
  //   计算按 rec 逐字匹配（logic.js findRec ↔ VLOOKUP(接害因素,A:B,2,FALSE)），把「系统名称」也塞进候选
  //   会让人选到一个匹配不上的值（如 安妥 / 1,3-丁二烯 / 氮氧化物(一氧化氮和二氧化氮)），选完反而报
  //   「接害因素在危害因素库中未找到」。系统名称只在下游按 AN 反查时用，不进录入侧下拉。
  function rebuildDatalist() {
    const seen = new Set();
    const opts = [];
    for (const h of hazardFactors) {
      const v = h.rec;
      if (v && !seen.has(v)) {
        seen.add(v);
        opts.push(`<option value="${escAttr(v)}">`);
      }
    }
    const dl = document.createElement("datalist");
    dl.id = "hazard-dl";
    dl.innerHTML = opts.join("");
    const old = document.getElementById("hazard-dl");
    if (old) old.remove();
    document.body.appendChild(dl);
    // 岗位工作班制 / 岗位班制数：下拉联想（可手动录入）
    const buildBanzhi = (id, options) => {
      let bdl = document.getElementById(id);
      if (!bdl) {
        bdl = document.createElement("datalist");
        bdl.id = id;
        document.body.appendChild(bdl);
      }
      bdl.innerHTML = (options || []).map((o) => `<option value="${escAttr(o)}">`).join("");
    };
    buildBanzhi("banzhi-r-dl", L.BANZHI_R);
    buildBanzhi("banzhi-s-dl", L.BANZHI_S);
    // 作业方式 / 采样方式 / 岗位性质：录入区下拉联想（可手动录入）
    buildBanzhi("zuoye-dl", ZUOYE_FS);
    buildBanzhi("caiyang-dl", CAIYANG_FS);
    buildBanzhi("gangwei-dl", L.GANGWEI_XZ);
  }

  // ---------- 导出 ----------
  // 导出行范围：到“检测项目”列（AN）最后一个非空单元格为止；
  // 若整表 AN 均为空（如接害因素未识别），则回退到最后一条有录入内容的行，避免导出空表
  function lastExportRow() {
    let lastAn = -1;
    let lastContent = -1;
    for (let i = 0; i < rows.length; i++) {
      const r = rows[i];
      if ((r.values.AN ?? "") !== "") lastAn = i;
      if (!isBlankRow(r)) lastContent = i;
    }
    return lastAn >= 0 ? lastAn : lastContent;
  }

  async function exportWorkbook() {
    await ensureXlsx();
    // 仅导出自动计算区（W~BI 共 39 列）
    const mainRows = [COMPUTED_HEADERS];
    const end = lastExportRow() + 1;
    for (let i = 0; i < end; i++) {
      const r = rows[i];
      const line = [];
      for (const c of COMPUTED_COLS) {
        if (MANUAL_COLS.includes(c)) line.push(r.manual[c]);
        else line.push(NUM_COLS.has(c) ? L.toNum(r.values[c]) : r.values[c]);
      }
      mainRows.push(line);
    }
    return X.writeWorkbook({ mainRows, mainWidths: COMPUTED_WIDTHS });
  }

  // ---------- 非噪声岗位同步（供「噪声数据结果」页签调用） ----------
  // list: [{ unit, job, site, lex }]（unit/job/site 对应自动计算区 W/X/AL；
  //       lex = 该项所属「车间+岗位」在全部测量点、全部 LEX 列上的最大值，口径见 upload.js 的 buildNoiseSummary）
  // 规则：与 W(*单元/工作场所)、X(*岗位/工种)、AL(*点位/采样对象) 一一对应；
  //       命中的行若 AN(*检测项目) 含「噪声」且 lex < 80，则把 AI(是否噪声作业岗位) 置为「否」
  function syncNonNoiseJobs(list) {
    const norm = U.stripWs;
    const keyOf = (a, b, c) => norm(a) + "\u0001" + norm(b) + "\u0001" + norm(c);
    const want = new Map();
    for (const it of list || []) {
      if (!it) continue;
      const k = keyOf(it.unit, it.job, it.site);
      const prev = want.get(k);
      // 同一点位可能来自多行，取更小的 LEX（只要任一项 < 80 即命中）
      if (!prev || (it.lex !== null && (prev.lex === null || it.lex < prev.lex))) want.set(k, it);
    }
    const hit = new Set();   // 主表格中命中的（单元/岗位/点位）
    const targets = [];
    for (const row of rows) {
      if (isBlankRow(row)) continue; // 跳过空行：自动计算区 W/X/AL 会下填，空行会误匹配
      const k = keyOf(row.values["W"], row.values["X"], row.values["AL"]);
      const it = want.get(k);
      if (!it) continue;
      hit.add(k);
      if (String(row.values["AN"] || "").indexOf("噪声") < 0) continue; // 检测项目须为噪声
      if (it.lex === null || !(it.lex < 80)) continue; // LEX,8h 或 LEX,40h < 80
      if ((row.manual["AI"] || "") === "否") continue;
      targets.push(row);
    }
    if (targets.length) {
      pushUndo();
      for (const row of targets) row.manual["AI"] = "否";
      recomputeAndRefresh();
    }
    // 未匹配到的岗位：噪声数据结果表里有，但主表格自动计算区 W/X/AL 中找不到对应行
    const unmatched = [];
    want.forEach(function (it, k) {
      if (!hit.has(k)) unmatched.push({ unit: it.unit, job: it.job, site: it.site });
    });
    return { total: want.size, matched: hit.size, changed: targets.length, unmatched: unmatched };
  }

  // 供上传模块（js/upload.js）复用的导出能力
  window.SamplingApp = {
    // 有鼠标划选的文字选区（供 survey.js 的 copy 处理器共用，放行原生复制）
    hasTextSelection,
    exportWorkbookBytes: exportWorkbook,
    exportName: () => "系统测点布局调查_自动计算区.xlsx",
    countErrors: () => L.countErrors(rows).total,
    // 上传成功后联动保存：传入默认名（如「25年XX公司」），弹出保存命名框走统一保存链路
    promptSave: (defaultName) => saveRecordFlow(defaultName || defaultRecordName()),
    // 行数输入弹窗（调查表等模块复用，保持交互一致）
    askRowCount,
    // 脚本懒加载（供 upload.js 解析 docx 时加载 jszip 等）
    loadScript,
    // 导入 xlsx 工作簿（供「网站数据导入」生成导入模板后直接导入网页）
    importWorkbook: importWorkbookBuffer,
    // 非噪声岗位同步（供「噪声数据结果」页签调用）
    syncNonNoiseJobs,
    // 主表格已填车间名称（去重、保序），供调查表「单元/工作场所」下拉引用
    workshopNames: () => {
      const out = [];
      for (const row of rows) {
        const v = (row.input["A"] ?? "").trim();
        if (v && !out.includes(v)) out.push(v);
      }
      return out;
    },
    // 主表格导出表头（自动计算区列名），供调查表 6 合一导出首表使用
    computedHeaders: () => COMPUTED_HEADERS.slice(),
    // 车间 → 岗位/工种列表映射（主表格自动计算区 W=*单元/工作场所、X=*岗位/工种，含下填后的有效值），供调查表「岗位(工种)」列按同行车间联动
    workshopPosts: () => {
      const map = {};
      for (const row of rows) {
        const ws = (row.values["W"] ?? "").trim();
        const post = (row.values["X"] ?? "").trim();
        if (!ws || !post) continue;
        if (!map[ws]) map[ws] = [];
        if (!map[ws].includes(post)) map[ws].push(post);
      }
      return map;
    },
    // 车间 + 岗位 → 点位（AL=*点位/采样对象）映射：map[车间][岗位] = [点位, ...]
    // 供调查表「工作地点」(设备设施) /「使用地点」(原辅物料) 列下拉：同行车间与岗位都一致的点位
    workshopPostSites: () => {
      const map = {};
      for (const row of rows) {
        const ws = (row.values["W"] ?? "").trim();
        const post = (row.values["X"] ?? "").trim();
        const site = (row.values["AL"] ?? "").trim();
        if (!ws || !post || !site) continue;
        if (!map[ws]) map[ws] = {};
        if (!map[ws][post]) map[ws][post] = [];
        for (const s of site.split(/[\n、]/).map((x) => x.trim()).filter(Boolean)) {
          if (!map[ws][post].includes(s)) map[ws][post].push(s);
        }
      }
      return map;
    },
    // 「生成2个xlsx」用：主表行快照（录入区 input + 自动计算区 values）、参考库快照、列顺序
    rowsSnapshot: () => rows.map((r) => ({
      input: Object.assign({}, r.input),
      values: Object.assign({}, r.values),
    })),
    librarySnapshot: () => libraryObject(),
    inputCols: () => INPUT_COLS.slice(),
    computedCols: () => COMPUTED_COLS.slice(),
  };

  // 导出选择菜单：测点布局调查（主表格）或 调查表（6 个子表合一份）
  let exportMenu = null;
  function closeExportMenu() {
    if (exportMenu) { exportMenu.remove(); exportMenu = null; }
  }
  $("btn-export").addEventListener("click", async (e) => {
    if (exportMenu) { closeExportMenu(); return; }
    const menu = document.createElement("div");
    menu.className = "survey-export-menu"; // 复用调查表菜单样式
    menu.innerHTML =
      `<div class="survey-export-item" data-k="main">测点布局调查（主表格）</div>` +
      `<div class="survey-export-item" data-k="survey">调查表（6 个子表合一份）</div>`;
    const r = e.currentTarget.getBoundingClientRect();
    menu.style.left = r.left + "px";
    menu.style.top = r.bottom + 2 + "px";
    document.body.appendChild(menu);
    exportMenu = menu;
  });
  document.addEventListener("mousedown", async (e) => {
    if (!exportMenu) return;
    const item = e.target.closest(".survey-export-item");
    if (!item || !exportMenu.contains(item)) { if (!e.target.closest("#btn-export")) closeExportMenu(); return; }
    e.preventDefault();
    closeExportMenu();
    if (item.dataset.k === "main") {
      const { total } = L.countErrors(rows);
      if (total > 0 && !confirm(`当前有 ${total} 处校验错误，仍要导出吗？`)) return;
      const bytes = await exportWorkbook();
      const blob = new Blob([bytes], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
      X.downloadBlob(blob, "系统测点布局调查_自动计算区.xlsx");
    } else {
      if (!window.SurveySheets || !window.SurveySheets.exportAllWorkbook) { alert("调查表模块未就绪，请稍后重试。"); return; }
      await ensureXlsx(); // X 在此分支尚未初始化，先加载
      const bytes = await window.SurveySheets.exportAllWorkbook();
      const blob = new Blob([bytes], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
      X.downloadBlob(blob, `现场调查表汇总_${new Date().toISOString().slice(0, 10)}.xlsx`);
    }
  });

  // 数据上传：切换到上传视图（登录/选项目/上传当前表格导出的 Excel）
  $("btn-upload").addEventListener("click", () => {
    if (window.SamplingUpload && window.SamplingUpload.show) window.SamplingUpload.show();
    else alert("上传模块未加载，请刷新页面后重试。");
  });

  // 退出登录改由右上角用户菜单处理（点击姓名展开菜单 → 选「退出登录」），
  // 此处不再直接绑定 btn-logout 的退出逻辑，避免与菜单开合冲突

  // ---------- 导入（仅主表测点布局，不导入危害因素库） ----------

  // 危害因素名的比较键：统一全/半角尖括号与括号、去掉空白，避免「游离SiO2含量＜10%」与
  // 「游离SiO2含量<10%」这类写法差异导致查不到库内记录。
  // 实现说明：原版是 5 次链式 replace（每次都要走一遍正则引擎），批量导入时会被调用上千万次，
  // 改为「快路径预检 + 单次 replace 查表」，结果等价但快数倍。
  const HAZARD_KEY_MAP = { "＜": "<", "﹤": "<", "＞": ">", "﹥": ">", "（": "(", "）": ")" };
  const HAZARD_KEY_RE = /[\s\u00a0\u3000＜﹤＞﹥（）]/;
  function normHazardKey(s) {
    const t = String(s === null || s === undefined ? "" : s);
    // 快路径：绝大多数因素名不含需要归一化的字符（也不含空白），直接返回省掉正则替换
    if (!HAZARD_KEY_RE.test(t)) return t;
    // 慢路径：一次扫描同时完成「尖/圆括号转半角 + 删除空白」（\s 已含 \u00a0、\u3000）
    return t.replace(/[\s\u00a0\u3000＜﹤＞﹥（）]/g, (ch) => HAZARD_KEY_MAP[ch] ?? "");
  }

  // 危害因素库查询索引：把「识别名 / 系统名」预先建表，使批量导入时的解析从
  // O(行数 × 库条数) 降为 O(行数)。原先每行要对 600 条库做 2~3 次 find/filter，
  // 3000 行实测耗时约 9.8 秒（占整个导入的 98%，页面表现为假死）。
  // ⚠ 索引绑定「构建时的库内容」，只在一次导入内复用；库可被用户编辑，
  //   跨操作复用会读到陈旧结果，因此不缓存到模块级，由调用方按批次创建。
  function buildHazardIndex() {
    const byRec = new Map();
    const byName = new Map();
    for (const x of hazardFactors) {
      const rec = normHazardKey(x.rec);
      if (rec && !byRec.has(rec)) byRec.set(rec, x); // 语义同 find：保留首个匹配
      const name = normHazardKey(x.name);
      if (name) {
        const arr = byName.get(name);
        if (arr) arr.push(x);
        else byName.set(name, [x]);
      }
    }
    return { byRec, byName, dust: new Map(), cache: new Map() };
  }

  // 单条记录的粉尘性质键（同一记录在导入中会被反复比较，算一次即可）
  function hazardDustKey(x, index) {
    let k = index.dust.get(x);
    if (k === undefined) {
      k = normHazardKey(x.dust);
      index.dust.set(x, k);
    }
    return k;
  }

  // 把导入文件里的「检测项目」文本解析为危害因素库的识别名（rec）。
  // 粉尘类必须结合「粉尘性质」（总尘 / 呼尘）消歧：库内同一系统名常对应多条记录，
  // 例如系统名「滑石粉尘(游离SiO2含量＜10%)」下有
  //   滑石粉尘(总尘) / 滑石粉尘(呼尘) / 滑石粉尘(游离SiO2含量<10%)(总尘) / …(呼尘) / 滑石粉尘1 / 滑石粉尘2
  // 旧逻辑用 find() 取第一条，导致呼尘行也被解析成总尘。
  // 入参：text = 文件里的检测项目（可能是识别名、也可能是系统名或简称）；dustHint = 文件的粉尘性质；
  //      index = buildHazardIndex() 的结果（批量导入务必传入；缺省时临时建一个，单次调用成本可忽略）。
  function resolveHazardRec(text, dustHint, index) {
    const t = String(text === null || text === undefined ? "" : text).trim();
    if (!t) return t;
    const idx = index || buildHazardIndex();
    const key = normHazardKey(t);
    const dk = normHazardKey(dustHint);
    // 同一「检测项目 + 粉尘性质」在导入文件里通常重复成百上千次 → 记忆化，直接返回
    const memoKey = key + "\u0002" + dk;
    const memo = idx.cache.get(memoKey);
    if (memo !== undefined) return memo;
    const result = (() => {
      const recHit = idx.byRec.get(key) || null;
      const nameHits = idx.byName.get(key) || [];
      if (dk) {
        // ① 用「检测项目 + 粉尘性质」拼库内识别名：文件里写系统名、全称或简称都能命中
        const combo = idx.byRec.get(key + "(" + dk + ")");
        if (combo) return combo.rec;
        // ② 系统名命中多条时，按粉尘性质挑
        const byDust = nameHits.find((x) => hazardDustKey(x, idx) === dk);
        if (byDust) return byDust.rec;
        // ③ 本身已是库内识别名，且粉尘性质一致
        if (recHit && hazardDustKey(recHit, idx) === dk) return recHit.rec;
      }
      // ④ 没有可用的「粉尘性质」时保持原有行为（识别名优先，其次系统名）
      if (recHit) return recHit.rec;
      if (nameHits.length) return nameHits[0].rec;
      return t;
    })();
    idx.cache.set(memoKey, result);
    return result;
  }

  // 解析并导入一个 xlsx 工作簿；供「导入 Excel」按钮与「网站数据导入」共用。
  // 成功时弹提示并返回 { mainImported, surveyMatched, totalRows, message }；失败时抛错。
  // ---------- 导入进度遮罩 ----------
  // 大文件导入会占用主线程数秒，期间页面无法响应。用遮罩 + 分片让出主线程，
  // 既能显示进展、也避免浏览器判定「页面无响应」。
  let importMaskEl = null;
  function ensureImportMask() {
    if (importMaskEl) return importMaskEl;
    const mask = document.createElement("div");
    mask.id = "import-mask";
    mask.style.cssText =
      "position:fixed;inset:0;background:rgba(15,23,42,.38);display:none;align-items:center;justify-content:center;z-index:9999";
    const card = document.createElement("div");
    card.style.cssText =
      "background:#fff;border-radius:10px;padding:18px 26px;box-shadow:0 10px 30px rgba(15,23,42,.25);" +
      "font-size:13px;color:#1e293b;min-width:240px;max-width:70vw;text-align:center;line-height:1.6";
    const txt = document.createElement("div");
    txt.className = "import-mask-text";
    txt.textContent = "正在导入…";
    card.appendChild(txt);
    mask.appendChild(card);
    document.body.appendChild(mask);
    importMaskEl = mask;
    return mask;
  }
  function showImportMask(text) {
    const mask = ensureImportMask();
    mask.querySelector(".import-mask-text").textContent = text || "正在导入…";
    mask.style.display = "flex";
  }
  function setImportProgress(text) {
    if (!importMaskEl || importMaskEl.style.display === "none") return;
    importMaskEl.querySelector(".import-mask-text").textContent = text;
  }
  function hideImportMask() {
    if (importMaskEl) importMaskEl.style.display = "none";
  }
  // 让出主线程一帧：使进度文字真正绘制出来，同时让浏览器有机会响应输入。
  // 后台标签页不触发 requestAnimationFrame，用 50ms 定时器兜底，避免导入被挂起。
  const yieldToUI = () =>
    new Promise((resolve) => {
      let done = false;
      const fin = () => {
        if (done) return;
        done = true;
        resolve();
      };
      requestAnimationFrame(() => setTimeout(fin, 0));
      setTimeout(fin, 50);
    });

  async function importWorkbookBuffer(buf, extraNote) {
    try {
      showImportMask("正在读取文件…");
      await ensureXlsx();
      const sheets = await X.readWorkbook(buf);
      const byName = {};
      for (const s of sheets) byName[s.name] = X.sheetToArray(s);

      // 调查表导入：识别 6 个子表工作表（生产工艺调查、设备设施调查等），按表名写回（未匹配时无副作用）
      let surveyMatched = 0;
      if (window.SurveySheets && window.SurveySheets.importFromArray) {
        surveyMatched = window.SurveySheets.importFromArray(byName);
      }
      let mainImported = 0;

      // 测点布局：优先按常用表名匹配，找不到时按表头智能识别（含“*检测项目”列的工作表即主表）
      let mainSheetName = byName["测点布局情况调查"] ? "测点布局情况调查"
        : byName["劳动定员和职业病危害因素接触情况调查"] ? "劳动定员和职业病危害因素接触情况调查" : null;
      if (!mainSheetName) {
        for (const name of Object.keys(byName)) {
          const hdr = (byName[name][0] || []).map((h) => String(h ?? "").trim());
          if (hdr.includes("*检测项目")) { mainSheetName = name; break; }
        }
      }
      const mainArr = mainSheetName ? byName[mainSheetName] : null;
      if (mainArr) {
        const arr = mainArr;
        const hdr = arr[0] || [];
        const idx = {};
        hdr.forEach((h, i) => { if (h !== null && h !== undefined && h !== "") idx[String(h).trim()] = i; });
        // 录入区独有的表头（自动计算区不含这些名称），用于区分“完整结构”与“仅自动计算区”文件
        const UNIQUE_INPUT_HEADERS = ["车间", "接害因素", "接触时间h/d", "人数"];
        const hasInput = UNIQUE_INPUT_HEADERS.some((h) => h in idx);
        // 仅自动计算区文件：把计算列反推回录入列（与计算引擎推导方向相反），
        // 导入后录入区可继续编辑，计算区随之联动重算
        const COMPUTED_TO_INPUT = {
          W: "A", X: "B", AL: "C", AN: "D", AZ: "E", AH: "F", AG: "G", AA: "H", BA: "I",
          AM: "J", BE: "K", AC: "L", AO: "M", AR: "N", Y: "O", BC: "P", AQ: "Q",
          AD: "R", AE: "S", AF: "T", AW: "U",
        };
        // 列 → 表头 → 文件内下标：一次算好。原实现每行每列都做 HEADERS.indexOf()，
        // 3000 行时是二十多万次线性查找（占导入耗时的可观部分）。
        const headerAt = {};
        for (const c of [...INPUT_COLS, ...COMPUTED_COLS]) {
          const h = HEADERS[colIdx(c)];
          headerAt[c] = h !== undefined && h in idx ? idx[h] : -1;
        }
        const dustAt = headerAt.AU; // 粉尘性质列：解析粉尘类「总尘 / 呼尘」用
        const hIndex = buildHazardIndex(); // 危害因素库索引（一次构建，逐行 O(1)）
        // 反推映射的键值对只取一次（原写法每行都 Object.entries 新建一次数组）
        const reverseEntries = Object.entries(COMPUTED_TO_INPUT);
        const imported = [];
        const importedVals = [];
        const body = arr.slice(1);
        for (let ri = 0; ri < body.length; ri++) {
          // 大文件分片：每 600 行让出一次主线程 → 进度提示可见、页面不假死
          if (ri > 0 && ri % 600 === 0) {
            setImportProgress(`正在解析测点数据…（${ri} / ${body.length} 行）`);
            await yieldToUI();
          }
          const r = body[ri];
          // 空行跳过（原用 r.some(回调)，大数组上回调开销明显，改显式循环提前退出）
          let nonEmpty = false;
          for (let k = 0; k < r.length; k++) {
            const v = r[k];
            if (v !== "" && v !== null && v !== undefined) { nonEmpty = true; break; }
          }
          if (!nonEmpty) continue;
          const row = blankRow();
          const vals = {};
          if (hasInput) {
            for (const c of INPUT_COLS) {
              const at = headerAt[c];
              if (at >= 0) row.input[c] = fmt(r[at]);
            }
          } else {
            for (const [comp, inp] of reverseEntries) {
              const at = headerAt[comp];
              const v = at >= 0 ? r[at] : "";
              if (v !== "" && v !== null && v !== undefined) row.input[inp] = fmt(v);
            }
            // AE 的自动默认值“长白班”不是录入区 S 列的合法下拉值，跳过反推（引擎会自动重算出来）
            if (row.input.S === "长白班") row.input.S = "";
          }
          // 接害因素（D）：把导入文件里的「检测项目」文本解析为危害因素库的识别名（rec）。
          // 粉尘类必须用同行的「粉尘性质」(AU) 消歧：库内同一系统名往往对应多条记录
          // （如「滑石粉尘(游离SiO2含量＜10%)」下有 滑石粉尘(总尘)/滑石粉尘(呼尘)/滑石粉尘1/滑石粉尘2 …），
          // 旧逻辑 find() 只取第一条 → 呼尘行也会被解析成总尘。
          if (row.input.D) {
            row.input.D = resolveHazardRec(row.input.D, dustAt >= 0 ? fmt(r[dustAt]) : "", hIndex);
          }
          for (const c of MANUAL_COLS) {
            const at = headerAt[c];
            if (at >= 0) row.manual[c] = fmt(r[at]);
          }
          // 备注：上游「备注」列（平台上 isSample=0 时显示为「不采样说明」、
          // isExclusionaryTesting=1 时为「排除性检测说明」，其余为「备注」）
          // → 主表「备注」列（录入区 V；计算引擎会把它同步填充到自动计算区备注 BI）
          if (!row.input.V) {
            const at = headerAt.BI;
            if (at >= 0) {
              const remark = fmt(r[at]);
              // 跳过 Excel 错误值（如 #VALUE! / #N/A），这类不是真实备注
              if (remark !== "" && String(remark).charAt(0) !== "#") row.input.V = remark;
            }
          }
          if (hasInput) {
            for (const c of COMPUTED_COLS) {
              const at = headerAt[c];
              if (at >= 0) vals[c] = fmt(r[at]);
            }
          }
          imported.push(row);
          importedVals.push(vals);
        }
        if (imported.length) {
          mainImported = imported.length;
          rows = imported;
          // 录入区列清理：导入时按各列规则「只保留变化处 / 非默认内容」，与原表录入习惯一致。
          // 计算引擎对这些列要么 fillDown、要么按「车间|岗位|点位」分组回填、要么有同值默认，
          // 因此清空后自动计算区结果不变。
          const cval = (row, c) => String(row.input[c] === null || row.input[c] === undefined ? "" : row.input[c]).trim();
          // ① 车间(A) / 岗位·工种(B) / 点位(C)：与上一行相同则清空（只保留变化处）
          ["A", "B", "C"].forEach((col) => {
            let last = "";
            for (const row of rows) {
              const cur = cval(row, col);
              if (cur === "") continue;
              if (cur === last) row.input[col] = "";
              else last = cur;
            }
          });
          // ② 检测天数(I)：与上一行相同则清空（只保留变化处）
          let lastDays = "";
          for (const row of rows) {
            const cur = cval(row, "I");
            if (cur === "") continue;
            if (cur === lastDays) row.input["I"] = "";
            else lastDays = cur;
          }
          // ③ 其余列按各自规则清理
          for (const row of rows) {
            // 参照「点位」列：仅点位变化处保留 → 接触时间h/d(E)、工作内容(J)、危害因素其他来源(K)
            if (cval(row, "C") === "") { row.input["E"] = ""; row.input["J"] = ""; row.input["K"] = ""; }
            // 参照「岗位/工种」列：仅岗位变化处保留 → 上班时长h/d(F)、周天数d/w(G)、人数(H)
            if (cval(row, "B") === "") { row.input["F"] = ""; row.input["G"] = ""; row.input["H"] = ""; }
            // 作业方式(L)：只保留与「半手工作业」不同的内容
            if (cval(row, "L") === "半手工作业") row.input["L"] = "";
            // 是否采样(M)：只保留「否」
            if (cval(row, "M") !== "否") row.input["M"] = "";
            // 采样方式(N)：只保留「个体」
            if (cval(row, "N") !== "个体") row.input["N"] = "";
            // 岗位性质(O)：只保留非「固定」（该列默认值为「固定」）
            if (cval(row, "O") === "固定") row.input["O"] = "";
            // 是否合岗(P)：只保留「是」
            if (cval(row, "P") !== "是") row.input["P"] = "";
            // *排除性检测(Q)：只保留「是」
            if (cval(row, "Q") !== "是") row.input["Q"] = "";
            // *岗位工作班制(R)：只保留「轮班」
            if (cval(row, "R") !== "轮班") row.input["R"] = "";
          }
          rowHeights = rows.map(() => ROW_H);
          rowOffsets = null;
          setImportProgress(`正在计算 ${rows.length} 行的自动计算区…`);
          await yieldToUI();
          L.computeRows(rows, { hazardFactors });
          setImportProgress(`正在回填覆盖值并复算…（${rows.length} 行）`);
          await yieldToUI();
          if (hasInput) {
            // 完整结构文件：保留文件里的覆盖值
            rows.forEach((row, i) => {
              for (const c of [...OVERRIDE_COLS, ...TEXT_OVERRIDE_COLS]) {
                const importedV = importedVals[i][c];
                if (importedV !== undefined && importedV !== "" && importedV !== row.values[c]) {
                  row.values[c] = importedV;
                  row.overridden[c] = true;
                } else {
                  delete row.overridden[c];
                }
              }
            });
            L.computeRows(rows, { hazardFactors });
          } else {
            // 仅自动计算区文件：备注列（BI）允许手动编辑，导入时保留手动值
            rows.forEach((row, i) => {
              for (const c of TEXT_OVERRIDE_COLS) {
                const importedV = importedVals[i][c];
                if (importedV !== undefined && importedV !== "" && importedV !== row.values[c]) {
                  row.values[c] = importedV;
                  row.overridden[c] = true;
                }
              }
            });
            L.computeRows(rows, { hazardFactors });
          }
          selectedRow = -1;
        }
      }
      setImportProgress("正在准备表格…");
      await yieldToUI();
      rebuildDatalist(); // 参考库不随导入变化，仅重建录入区的联想列表
      renderWindow();
      let message;
      if (surveyMatched > 0 && mainImported === 0) {
        // 仅调查表文件：切到调查表页签，主表格保持现状
        activeTab = "survey";
        document.querySelectorAll(".tab").forEach((t) => t.classList.toggle("active", t.dataset.tab === "survey"));
        document.querySelectorAll(".tab-panel").forEach((p) => p.classList.toggle("active", p.id === "tab-survey"));
        message = `导入成功：调查表 ${surveyMatched} 个子表（主表格保持现状）。`;
      } else if (surveyMatched > 0) {
        activeTab = "main";
        document.querySelectorAll(".tab").forEach((t) => t.classList.toggle("active", t.dataset.tab === "main"));
        document.querySelectorAll(".tab-panel").forEach((p) => p.classList.toggle("active", p.id === "tab-main"));
        message = `导入成功：测点 ${mainImported} 行 + 调查表 ${surveyMatched} 个子表（危害因素库保持现有）。`;
      } else {
        activeTab = "main";
        document.querySelectorAll(".tab").forEach((t) => t.classList.toggle("active", t.dataset.tab === "main"));
        document.querySelectorAll(".tab-panel").forEach((p) => p.classList.toggle("active", p.id === "tab-main"));
        message = `导入成功：测点 ${rows.length} 行，已同步到录入区（危害因素库保持现有）。`;
      }
      if (extraNote) message += "\n" + extraNote;
      alert(message);
      return { mainImported, surveyMatched, totalRows: rows.length, message };
    } catch (err) {
      console.error(err);
      throw err;
    } finally {
      hideImportMask();
    }
  }

  $("btn-import").addEventListener("click", () => $("file-input").click());
  $("file-input").addEventListener("change", async (e) => {
    const file = e.target.files[0];
    if (!file) return;
    try {
      await importWorkbookBuffer(await file.arrayBuffer());
    } catch (err) {
      alert("导入失败：" + err.message);
    } finally {
      e.target.value = "";
    }
  });

  // ---------- 启动 ----------
  async function init() {
    // 先用空库快速启动（列结构 data-core 已同步就绪），内置库懒加载后再填充
    hazardFactors = [];
    emptyGrid();
    buildHead();
    renderHazardHead();
    rebuildDatalist();
    await detectStorageMode();
    // GitHub 已配置并同步时不显示提示条，仅未配置/临时模式时提示
    setStorageNotice(storageMode !== "server" && storageMode !== "github", noticeHtml());
    try {
      const lib = await loadLibrary();
      if (lib && lib.hazardFactors) hazardFactors = lib.hazardFactors.map((h) => ({ ...h }));
    } catch {}
    if (!hazardFactors.length) {
      // 无云端/本地参考库时回退内置库（懒加载）
      try {
        const defaults = await ensureLibraryDefaults();
        if (!hazardFactors.length && defaults.hazardFactors.length) hazardFactors = defaults.hazardFactors.map((h) => ({ ...h }));
      } catch {}
    }
    rebuildDatalist();
    L.computeRows(rows, { hazardFactors });
    $("hazard-count").textContent = hazardFactors.length;
    renderHazard();
    applyGridWidths();
    applyHazardWidths();
    renderWindow();
  }
  init();
})();
