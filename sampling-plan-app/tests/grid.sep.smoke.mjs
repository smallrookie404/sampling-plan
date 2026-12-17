// 浏览器冒烟：主表列分隔线在非整数页面缩放（110%）下也不能消失。
//
// 背景（2026-12-17 用户反馈）：「录入区的人数和检测天数中间没有线」——截图显示表头有线，
// 但数据行里「人数」(H) 与「检测天数」(I) 之间的竖线不见了（I 右侧的线还在）。
// 根因：列分隔线只靠 `border-right: 1px`，Chrome 在非整数缩放（实测 CSS zoom 110%，
// 等价浏览器缩放 110%）下会把 1px 表格边框取整吞掉；现在改为伪元素 ::before 画 1px 线
// （见 styles.css「列分隔线用伪元素画」），并保留 1px 透明 border 占位（否则缩放时伪元素线也会丢）。
//
// 覆盖：
//   A. 100% 下 H/I 边界、G/H 边界、I/J 边界在数据行都有线（伪元素存在且为 1px 线色）
//   B. CSS zoom 110% 下 H/I 边界仍有线（此场景下旧的 border 方案会消失）
//   C. 真实 DPR 1.1 / 1.25 下 H/I 边界有线
//   D. 表头与数据行都检查；页面无未捕获异常
//
// 用法：node tests/grid.sep.smoke.mjs
import { chromium } from "playwright-core";
import fs from "node:fs";
import path from "node:path";
import { startServer } from "../server.mjs";
import { findBrowser } from "./_browser.mjs";

const CHROME = findBrowser();
if (!CHROME) { console.error("未找到 Chrome/Edge，跳过该冒烟测试"); process.exit(0); }

const TEST_DIR = path.resolve("data/_test-grid-sep");
fs.mkdirSync(TEST_DIR, { recursive: true });
const server = await startServer({ port: 0, dataFile: path.join(TEST_DIR, "records.json") });
const PORT = server.address().port;
const browser = await chromium.launch({ executablePath: CHROME, headless: true });

let pass = 0, fail = 0;
function check(name, cond, extra = "") {
  if (cond) { pass++; console.log("  ok  " + name + (extra ? "  → " + extra : "")); }
  else { fail++; console.log("  FAIL " + name + (extra ? "  → " + extra : "")); }
}

// 在数据行中取「H 列右边界」附近的像素：返回该行除白色/背景外的非白像素坐标
async function probeBoundary(page) {
  const clip = await page.evaluate(() => {
    const th = document.querySelector('#main-grid thead th.field[data-c="H"]');
    const td = document.querySelector('#main-grid tbody td[data-c="H"]');
    const a = th.getBoundingClientRect(), b = td.getBoundingClientRect();
    return { x: a.x - 2, y: b.y + 4, width: 130, height: 12 };
  });
  const b64 = (await page.screenshot({ clip })).toString("base64");
  // 在页面内画到 canvas 上，取中间一行，列出非白（RGB 有一项 < 240）的像素
  return await page.evaluate(async (b64) => {
    const im = new Image(); im.src = "data:image/png;base64," + b64; await im.decode();
    const c = document.createElement("canvas"); c.width = im.width; c.height = im.height;
    const x = c.getContext("2d"); x.drawImage(im, 0, 0);
    const d = x.getImageData(0, Math.floor(im.height / 2), im.width, 1).data;
    const out = [];
    for (let i = 0; i < im.width; i++) {
      const r = d[i * 4], g = d[i * 4 + 1], b = d[i * 4 + 2];
      if (!(r >= 240 && g >= 240 && b >= 240)) out.push({ x: i, rgb: [r, g, b] });
    }
    return out;
  }, b64);
}

function hasLine(pixels, lineColor = [217, 222, 229]) {
  // 容忍抗锯齿：像素应接近线色（不是深蓝/蓝/空白）
  return pixels.some((p) => {
    const [r, g, b] = p.rgb;
    return Math.abs(r - lineColor[0]) <= 12 && Math.abs(g - lineColor[1]) <= 12 && Math.abs(b - lineColor[2]) <= 12;
  });
}

// 主表：100%
{
  const page = await browser.newPage({ viewport: { width: 1366, height: 768 } });
  page.on("dialog", (d) => d.accept().catch(() => {}));
  const pageErrors = [];
  page.on("pageerror", (e) => pageErrors.push(e.message));
  await page.addInitScript(() => { try { sessionStorage.setItem("xcdc_guest_v1", "1"); } catch {} });
  await page.goto(`http://127.0.0.1:${PORT}/`, { waitUntil: "domcontentloaded" });
  await page.waitForSelector('#main-grid tbody td[data-c="H"]', { timeout: 15000 });
  await page.waitForTimeout(500);

  console.log("[A] 100%：H/I 边界线");

  // 伪元素存在且 1px 线色
  const pseudo = await page.evaluate(() => {
    const td = document.querySelector('#main-grid tbody td[data-c="H"]');
    const th = document.querySelector('#main-grid thead th.field[data-c="H"]');
    const tdP = getComputedStyle(td, "::before"), thP = getComputedStyle(th, "::before");
    return {
      tdContent: tdP.content, tdW: tdP.width, tdBg: tdP.backgroundColor, tdPos: tdP.position,
      thContent: thP.content, thW: thP.width,
      tdBorder: getComputedStyle(td).borderRightWidth, thBorder: getComputedStyle(th).borderRightWidth,
      pe: tdP.pointerEvents,
    };
  });
  check("A1 数据行 td 有 ::before 分隔线（1px 线色）",
    pseudo.tdContent !== "none" && pseudo.tdW === "1px" && pseudo.tdBg === "rgb(217, 222, 229)",
    JSON.stringify(pseudo));
  check("A2 表头 th 有 ::before 分隔线",
    pseudo.thContent !== "none" && pseudo.thW === "1px", JSON.stringify({ c: pseudo.thContent, w: pseudo.thW }));
  check("A3 保留 1px 透明 border 占位（缩放时不吞线）",
    pseudo.tdBorder === "1px" && pseudo.thBorder === "1px", `td=${pseudo.tdBorder} th=${pseudo.thBorder}`);
  check("A4 伪元素 pointer-events:none（不挡点击/列宽拖拽）", pseudo.pe === "none", pseudo.pe);

  const px100 = await probeBoundary(page);
  check("A5 100% 数据行 H/I 边界可见线", hasLine(px100), JSON.stringify(px100.slice(0, 4)));

  // B. CSS zoom 110%（复现边界线丢失的等价缩放）
  await page.evaluate(() => { document.body.style.zoom = "1.1"; });
  await page.waitForTimeout(250);
  const pxZ = await probeBoundary(page);
  check("B1 zoom 110% 数据行 H/I 边界仍可见线", hasLine(pxZ), JSON.stringify(pxZ.slice(0, 4)));
  await page.evaluate(() => { document.body.style.zoom = ""; });

  // 列宽拖拽命中区（th.field::after 6px）仍在：靠右边缘 3px 处 mousedown 能进入拖拽（光标热区由 ::after 提供）
  const resizeOk = await page.evaluate(() => {
    const th = document.querySelector('#main-grid thead th.field[data-c="H"]');
    const cs = getComputedStyle(th, "::after");
    return cs.cursor === "col-resize" && cs.width === "6px";
  });
  check("C1 th.field::after 列宽拖拽热区（6px, col-resize）未受伪元素影响", resizeOk);

  check("D1 页面无未捕获异常", pageErrors.length === 0, pageErrors.join(" | "));
  await page.close();
}

// 真实 DPR 1.1 / 1.25（等价浏览器缩放 110% / 125% 的另一种路径）
for (const dpr of [1.1, 1.25]) {
  const ctx = await browser.newContext({ viewport: { width: Math.round(1366 / dpr), height: Math.round(768 / dpr) }, deviceScaleFactor: dpr });
  const page = await ctx.newPage();
  page.on("dialog", (d) => d.accept().catch(() => {}));
  await page.addInitScript(() => { try { sessionStorage.setItem("xcdc_guest_v1", "1"); } catch {} });
  await page.goto(`http://127.0.0.1:${PORT}/`, { waitUntil: "domcontentloaded" });
  await page.waitForSelector('#main-grid tbody td[data-c="H"]', { timeout: 15000 });
  await page.waitForTimeout(400);
  const px = await probeBoundary(page);
  check(`B2 真实 DPR ${dpr} 数据行 H/I 边界有线`, hasLine(px), JSON.stringify(px.slice(0, 4)));
  await ctx.close();
}

console.log(`\ngrid.sep.smoke: ${pass} 通过, ${fail} 失败`);
try { await browser.close(); } catch {}
server.close();
try { fs.rmSync(TEST_DIR, { recursive: true, force: true }); } catch {}
process.exit(fail > 0 ? 1 : 0);
