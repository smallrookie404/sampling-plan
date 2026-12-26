// 「激光辐射」「照度」检测天数（BA）固定为 1 天的回归测试。
// 需求：测点布局调查里，接害因素为激光辐射/照度（检测项目为照度）时，自动计算区「*检测天数」(BA) 不受录入区
// 「检测天数」(I) 影响，恒为 1；其余因素（普通毒物沿用 I、其他特殊因素仍为 1）不受影响。
// 纯 Node，无浏览器依赖。
import { createRequire } from "node:module";
import path from "node:path";
import { fileURLToPath } from "node:url";

const require = createRequire(import.meta.url);
const APP_DIR = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");
const L = require(path.join(APP_DIR, "js", "logic.js"));

const LIB = [
  { rec: "激光辐射", name: "激光辐射", dust: "", qual: "否", outsource: "", twa: "", stel: "", cpe: "", mac: "", digits: "", highTox: "否", noTestReason: "", physchem: "激光辐射" },
  { rec: "紫外辐射", name: "紫外辐射", dust: "", qual: "否", outsource: "", twa: "", stel: "", cpe: "", mac: "", digits: "", highTox: "否", noTestReason: "", physchem: "紫外辐射" },
  { rec: "噪声", name: "噪声", dust: "", qual: "否", outsource: "", twa: "", stel: "", cpe: "", mac: "", digits: "", highTox: "否", noTestReason: "", physchem: "噪声" },
  { rec: "照度", name: "照度", dust: "", qual: "否", outsource: "", twa: "", stel: "", cpe: "", mac: "", digits: "", highTox: "否", noTestReason: "", physchem: "" },
  { rec: "氨", name: "氨", dust: "", qual: "否", outsource: "否", twa: "是", stel: "是", cpe: "否", mac: "否", digits: 2, highTox: "是", noTestReason: "", physchem: "毒物" },
];

let pass = 0, fail = 0;
function ok(name, cond, extra) {
  if (cond) { pass++; console.log("  ok  " + name + (extra ? "  → " + extra : "")); }
  else { fail++; console.log("  FAIL " + name + (extra ? "  → " + extra : "")); }
}
// 同一行里同时给齐车间/岗位/点位，避免跨行分组影响
const mkRow = (rec, I) => ({
  input: { A: "车间1", B: "岗位1", C: "点位1", D: rec, I: I ?? "" },
  manual: {}, overridden: {}, values: {}, errors: {},
});
const compute = (rows) => L.computeRows(rows, { hazardFactors: LIB });
const ba = (rec, I) => compute([mkRow(rec, I)])[0].values.BA;

console.log("[1] 激光辐射：检测天数恒为 1，与录入区 I 无关");
{
  ok("I=3 → BA=1", ba("激光辐射", "3") === 1, String(ba("激光辐射", "3")));
  ok("I=7 → BA=1", ba("激光辐射", "7") === 1, String(ba("激光辐射", "7")));
  ok("I 为空 → BA=1", ba("激光辐射", "") === 1, String(ba("激光辐射", "")));
}

console.log("[1b] 照度：检测天数恒为 1，与录入区 I 无关");
{
  ok("照度 I=3 → BA=1", ba("照度", "3") === 1, String(ba("照度", "3")));
  ok("照度 I=7 → BA=1", ba("照度", "7") === 1, String(ba("照度", "7")));
  ok("照度 I 为空 → BA=1", ba("照度", "") === 1, String(ba("照度", "")));
}

console.log("[2] 不回归：其他特殊因素仍固定为 1");
{
  ok("紫外辐射 I=3 → BA=1", ba("紫外辐射", "3") === 1, String(ba("紫外辐射", "3")));
  ok("噪声 I=3 → BA=1", ba("噪声", "3") === 1, String(ba("噪声", "3")));
}

console.log("[3] 不回归：普通毒物沿用录入区 I（含向下填充）");
{
  ok("氨 I=3 → BA=\"3\"（原值透传）", String(ba("氨", "3")) === "3", JSON.stringify(ba("氨", "3")));
  ok("氨 I 为空 → BA 为空", ba("氨", "") === "", JSON.stringify(ba("氨", "")));
  const rows = [mkRow("氨", "5"), mkRow("氨", "")];
  const got = compute(rows).map((r) => String(r.values.BA));
  ok("第二行 I 空 → 下填 5", JSON.stringify(got) === JSON.stringify(["5", "5"]), JSON.stringify(got));
}

console.log("[4] 激光辐射 BB（每天样品数）仍为 1（原规则未动）");
{
  ok("激光辐射 BB=1", compute([mkRow("激光辐射", "3")])[0].values.BB === 1);
}

console.log(`\n结果：${pass} 通过 / ${fail} 失败`);
if (fail) process.exit(1);
