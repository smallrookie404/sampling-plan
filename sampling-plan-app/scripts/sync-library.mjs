#!/usr/bin/env node
/**
 * 同步危害因素库：把「线上参考库」拉下来，同时写入
 *   - data/library.json      （本地服务/GitHub Pages 的静态参考库）
 *   - js/data-library.js     （内置默认库，懒加载兜底）
 * 两份文件内容完全一致，避免内置库与参考库条目/字段漂移。
 *
 * 用法：
 *   node scripts/sync-library.mjs                       # 默认线上 Pages
 *   node scripts/sync-library.mjs --from <url|file>     # 指定来源（可为本地 JSON）
 *   node scripts/sync-library.mjs --from <url> --dry    # 只比对不写盘
 */
import fs from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const ROOT = path.resolve(__dirname, "..");
const OUT_JSON = path.join(ROOT, "data", "library.json");
const OUT_JS = path.join(ROOT, "js", "data-library.js");
const OUT_DATA = path.join(ROOT, "js", "data.js"); // Node 测试用全量数据，仅替换其中 hazardFactors
const DEFAULT_SRC = "https://sampling-plan.pages.dev/api/library";
const size = (f) => (fs.statSync(f).size / 1024).toFixed(1) + " KB";

const argv = process.argv.slice(2);
const argOf = (name) => {
  const i = argv.indexOf(name);
  return i >= 0 ? argv[i + 1] : null;
};
const src = argOf("--from") || DEFAULT_SRC;
const dry = argv.includes("--dry");

async function readSource(s) {
  if (/^https?:\/\//i.test(s)) {
    const res = await fetch(s, { headers: { "cache-control": "no-cache" } });
    if (!res.ok) throw new Error(`HTTP ${res.status} ${res.statusText}`);
    return await res.json();
  }
  return JSON.parse(fs.readFileSync(path.resolve(s), "utf8"));
}

function readExisting() {
  try {
    return JSON.parse(fs.readFileSync(OUT_JSON, "utf8"));
  } catch {
    return null;
  }
}

function validate(obj) {
  if (!obj || typeof obj !== "object" || Array.isArray(obj)) throw new Error("来源不是对象");
  const arr = obj.hazardFactors;
  if (!Array.isArray(arr) || !arr.length) throw new Error("hazardFactors 缺失或为空");
  const bad = arr.findIndex((r) => !r || typeof r !== "object" || !String(r.rec || "").trim());
  if (bad >= 0) throw new Error(`第 ${bad + 1} 条缺少 rec 字段`);
  return arr;
}

// 重名条目：原样保留（忠实同步），仅提示，便于在网页库中人工清理
function reportDuplicates(arr) {
  const groups = new Map();
  arr.forEach((r) => {
    if (!groups.has(r.rec)) groups.set(r.rec, []);
    groups.get(r.rec).push(r);
  });
  const dups = [...groups].filter(([, v]) => v.length > 1);
  if (!dups.length) return;
  let differCount = 0;
  console.log(`\n⚠ 重名条目 ${dups.length} 组（原样保留）：`);
  for (const [rec, list] of dups) {
    const identical = list.every((r) => JSON.stringify(r) === JSON.stringify(list[0]));
    if (!identical) differCount++;
    console.log(`  · ${rec} ×${list.length}${identical ? "（完全相同）" : "（字段有差异）"}`);
  }
  if (differCount) console.log(`  其中 ${differCount} 组字段有差异，建议在网页库中人工核对。`);
}

function summarize(next, prev) {
  const keys = [...new Set(next.flatMap((r) => Object.keys(r)))];
  console.log(`字段（${keys.length}）：${keys.join(", ")}`);
  console.log(`条数：${next.length}`);
  if (!prev || !Array.isArray(prev.hazardFactors)) return;
  const a = new Set(next.map((r) => r.rec));
  const b = new Set(prev.hazardFactors.map((r) => r.rec));
  const added = [...a].filter((x) => !b.has(x));
  const removed = [...b].filter((x) => !a.has(x));
  console.log(`较现有：新增 ${added.length} 条${added.length ? " → " + added.join(" | ") : ""}`);
  console.log(`较现有：移除 ${removed.length} 条${removed.length ? " → " + removed.join(" | ") : ""}`);
}

const raw = await readSource(src);
const list = validate(raw);
const prev = readExisting();
console.log(`来源：${src}`);
console.log(`updatedAt：${raw.updatedAt || "(无)"}`);
summarize(list, prev);
reportDuplicates(list);

if (dry) {
  console.log("\n[dry] 未写盘。");
  process.exit(0);
}

const payload = { hazardFactors: list, updatedAt: raw.updatedAt || new Date().toISOString() };

// 1) 静态参考库：保持 2 空格缩进，便于 diff
fs.writeFileSync(OUT_JSON, JSON.stringify(payload, null, 2) + "\n", "utf8");

// 2) 内置默认库：沿用原 IIFE 包装，单行紧凑 JSON；注记来源时间便于排查
const banner = [
  "/* 由 scripts/sync-library.mjs 从线上参考库同步生成，请勿手工编辑 */",
  `// 内置危害因素库（较大，首次用库时按需加载）· 来源 ${src}`,
  `// updatedAt: ${payload.updatedAt} · ${list.length} 条`,
  "",
].join("\n");
const js =
  banner +
  "(function (root, factory) {\n" +
  "  if (typeof module === 'object' && module.exports) module.exports = factory();\n" +
  "  else root.SamplingLibrary = factory();\n" +
  "})(typeof self !== 'undefined' ? self : this, function () {\n" +
  "  return " +
  JSON.stringify(payload) +
  ";\n" +
  "});\n";
fs.writeFileSync(OUT_JS, js, "utf8");

// 3) js/data.js（Node 测试用）：只替换 hazardFactors，保留 mainHeaders
let dataNote = "（未找到，跳过）";
try {
  const text = fs.readFileSync(OUT_DATA, "utf8");
  const m = text.match(/return (\{[\s\S]*\});\s*\}\);\s*$/);
  if (!m) throw new Error("无法定位 return 对象");
  const cur = JSON.parse(m[1]);
  if (!Array.isArray(cur.mainHeaders) || !cur.mainHeaders.length) throw new Error("mainHeaders 缺失");
  const merged = { hazardFactors: list, mainHeaders: cur.mainHeaders };
  const dataJs =
    "/* 由 scripts/sync-library.mjs 同步危害因素库，mainHeaders 原样保留，请勿手工编辑 */\n" +
    "// 主表列结构 + 危害因素库（Node 测试用）\n" +
    "// updatedAt: " + payload.updatedAt + " · " + list.length + " 条\n" +
    "\n" +
    "(function (root, factory) {\n" +
    "  if (typeof module === 'object' && module.exports) module.exports = factory();\n" +
    "  else root.SamplingData = factory();\n" +
    "})(typeof self !== 'undefined' ? self : this, function () {\n" +
    "  return " + JSON.stringify(merged) + ";\n" +
    "});\n";
  fs.writeFileSync(OUT_DATA, dataJs, "utf8");
  dataNote = `${size(OUT_DATA)}（mainHeaders ${cur.mainHeaders.length} 列已保留）`;
} catch (e) {
  dataNote = `（跳过：${e.message}）`;
}

console.log(`\n已写入：\n  ${path.relative(ROOT, OUT_JSON)}  ${size(OUT_JSON)}\n  ${path.relative(ROOT, OUT_JS)}  ${size(OUT_JS)}\n  ${path.relative(ROOT, OUT_DATA)}  ${dataNote}`);
