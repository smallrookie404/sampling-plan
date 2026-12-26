# 采样计划软件（sampling-plan）维护指南

## 项目简介

职业卫生检测「系统测点布局调查 · 采样计划软件」：把原 Excel 公式表升级为可独立运行的网页工具。核心功能（计算、编辑、校验、导出）全部在浏览器端完成；并整合了「现场调查 Excel 上传」工具（原 zhiyeweishen 项目），平台登录界面同时作为整个软件的总登录门禁。

技术形态：**无构建、无框架、无打包**的原生 JS + IIFE 模块，后端只负责「存数据」与「代理平台接口」，且有本地服务 / GitHub Contents API / Cloudflare KV 三种可选实现。

## 目录结构

```
sampling-plan/
├── README.md                      # 使用与部署文档
├── AGENTS.md                       # 本文件
├── wrangler.jsonc                  # Cloudflare Pages 部署配置（KV 绑定）
├── 部署到Cloudflare.bat            # Cloudflare 一键部署脚本
├── 同步数据库到GitHub.bat          # 提交 records.json / library.json 并推送
├── .github/workflows/
│   ├── deploy-pages.yml            # push main → GitHub Pages
│   └── deploy-cloudflare.yml       # push main → Cloudflare Pages（含 Functions）
└── sampling-plan-app/
    ├── index.html                  # 唯一页面：主工具 + 调查表页签 + 登录遮罩 + 上传视图
    ├── server.mjs                  # 本地服务（Node 标准库，端口 8017，/api/records、/api/library）
    ├── css/styles.css              # 主界面样式（CSS 变量 --primary 等，.xcdc 作用域给登录/上传视图）
    ├── .assetsignore               # Cloudflare 部署时排除 tests/ scripts/ *.log server.mjs *.bat README.md data/
    ├── data/
    │   ├── records.json            # 记录「索引」[{id,name,createdAt,updatedAt}]（旧版整表格式会自动迁移）
    │   ├── records/<id>.json       # 单条完整记录（含 rows / survey），本地服务按需创建
    │   └── library.json            # 危害因素库（应用自动写回，勿手工改格式）
    ├── js/
    │   ├── util.js                 # ★ 全站共享工具（转义 / 脚本懒加载 / 列表结构兼容）；须最先加载
    │   ├── data.js                 # 全量数据 {mainHeaders,hazardFactors}，仅 Node 测试 require（勿手改）
    │   ├── data-core.js            # 主表列结构（仅 mainHeaders），页面启动同步加载（勿手改）
    │   ├── data-library.js         # 内置危害因素库，页面端懒加载（由 scripts/sync-library.mjs 同步，勿手改）
    │   ├── logic.js                # 计算引擎（浏览器/Node 通用，纯函数）
    │   ├── xlsxio.js + jszip.min.js# xlsx 读写（懒加载，首次导入/导出时加载）
    │   ├── app.js                  # 主工具界面逻辑；暴露 window.SamplingApp（导出/错误数/车间岗位映射）
    │   ├── survey.js               # 调查表模块（6 个现场调查子表，Excel 式编辑）；暴露 window.SurveySheets
    │   ├── blf.js                  # 「网站数据导入」「检评报告生成」等；暴露 window.SamplingBlf
    │   └── upload.js               # 统一登录 + 现场调查上传（平台接口、团队配置、云端同步）
    ├── functions/api/              # Cloudflare Pages Functions（编译为 Worker）
    │   ├── records.js / library.js # KV 数据读写（binding: SAMPLING_RECORDS）
    │   ├── team.js                 # 团队配置云端存取（按账号分 key team:<账号>）
    │   ├── bridge/[[path]].js      # 云端账号桥（OCR + RSA + 登录 + 令牌缓存；`/login` 供登录页云端代登录、`/code` 备用只 OCR）
    │   └── platform/[[path]].js    # 平台接口同源代理（cloudflare:sockets 原始 TCP 转发）
    ├── scripts/extract-data.mjs    # 从原 Excel 生成 js/data.js + data-core.js + data-library.js
    ├── scripts/sync-library.mjs    # ★ 危害因素库同步：拉线上 /api/library → 同时写 data/library.json + js/data-library.js（并替换 js/data.js 的 hazardFactors，保留 mainHeaders）
    └── tests/                      # 自动化测试（Node + Playwright）；另有 _browser.mjs、check_shots.py、validate_export.py
```

## 运行时组成与模块契约

- **加载顺序**（`index.html` 末尾，不可随意调整）：`util.js → data-core.js → logic.js → survey.js → app.js → upload.js → blf-data.js → blf.js`；`data-library.js`（内置库，~125KB）、`xlsxio.js` 与 `jszip.min.js` 均为**懒加载**——内置库由 app.js `ensureLibraryDefaults()` 在「无云端/本地参考库」时经 `SamplingUtil.loadScript()` 拉取，xlsx 由各模块的 `ensureXlsx()` 在首次导入/导出时拉取。app.js/survey.js 有大量顶层 `$()` 元素绑定与 `init()`，因此脚本必须放在 `</body>` 前。
  - **`util.js` 必须最先加载**：其余业务脚本在顶层就引用 `window.SamplingUtil`（app/survey/upload 为硬依赖；blf.js 在 Node 单测里单独加载，故对 `SamplingUtil` 缺失做了内联兜底）。
- **模块间只通过全局对象通信**：

| 全局对象 | 定义处 | 主要成员 |
|---|---|---|
| `SamplingUtil` | js/util.js | `loadScript` `loadScripts` `escHtml` `escAttr` `escXml` `stripWs` `squashWs` `pickRows` `pickField` |
| `SamplingData` | js/data-core.js（页面启动）/ js/data.js（Node 测试） | data-core.js 仅 `{ mainHeaders }`；data.js 为 `{ mainHeaders, hazardFactors }` |
| `SamplingLibrary` | js/data-library.js | 内置 `{ hazardFactors }`（页面端懒加载） |
| `SamplingLogic` | js/logic.js | `computeRows` `validateRow` `countErrors` `snapshotRows` `restoreRows` |
| `SamplingXlsx` | js/xlsxio.js | `readWorkbook` `sheetToArray` `writeWorkbook`（支持 `[{name,rows,widths}]` 多表）`downloadBlob` `colToIndex` `indexToCol` |
| `SamplingApp` | app.js `window.SamplingApp` | `exportWorkbookBytes` `exportName` `countErrors` `promptSave` `askRowCount` `workshopNames` `computedHeaders` `workshopPosts` `loadScript` `importWorkbook` `syncNonNoiseJobs` |
| `SurveySheets` | survey.js `window.SurveySheets` | `refresh` `exportAllWorkbook` `importFromArray` `getData` `setData` |
| `SamplingBlf` | blf.js | `patchPjbgDocx` `genPjbgDocx` 等（网站数据导入 / 检评报告后处理） |
| `SamplingUpload` | upload.js | `show` `bootstrap`（登录态判断 + 上传视图）；数据报告回退/审核、账号池、报告 PDF 显示 |

- **反向依赖（改动签名必须同时改两处）**：
  - survey.js 依赖 `SamplingApp`：`workshopNames()`（主表 A 列车间去重保序）、`workshopPosts()`（自动计算区 W→X 映射，含下填）、`computedHeaders()`、`askRowCount()`；
  - upload.js 依赖 `SamplingApp.exportWorkbookBytes/exportName/countErrors/promptSave` 与 `SurveySheets.exportAllWorkbook`；
  - app.js 依赖 `SurveySheets.getData/setData/refresh/importFromArray/exportAllWorkbook` 与 `SamplingUpload.show`；
  - blf.js 依赖 `SamplingUpload`（搜索项目 / 401 处理）与 `SamplingApp.importWorkbook`。

## 数据模型与三端存储契约

**主表行对象**（logic.js `restoreRows`/`snapshotRows`）：`{ input:{A..V}, manual:{...}, overridden:{...}, values:{W..BI}, errors:{} }`。

**列结构**：共 61 列 = 录入区 22 列（`A–U` + `V` 备注）+ 自动计算区 39 列（`W–BI`）。渲染顺序、表头、列宽在 app.js 的 `ALL_COLS` / `HEADERS` / `COL_W`；计算侧的列常量在 logic.js：`INPUT_COLS` `COMPUTED_COLS` `MANUAL_COLS`（自动区中仍手工填写的列）`OVERRIDE_COLS`（有下拉、可覆盖自动值：Y/Z/AO/AR）`TEXT_OVERRIDE_COLS`（BI）。**任何增删列都要同时改这两处**。

**录入区→计算区的「组级填充」**（logic.js `computeRows`）：以下录入列有内容时，会按组把值扩散到计算区同组各行；组内取**第一个非空**值（J 还要求该行 AM 未被手工覆盖）；手工覆盖（`overridden`）始终优先。
- `J` 工作内容 → `AM`，分组键 = **车间(W)|岗位(X)|点位(AL)**
- `O` 岗位性质 → `Y`（`Ybase`），分组键 = **车间(W)|岗位(X)**（不含点位）；组内 O 全空 → 默认「固定」
- `K` 危害因素其他来源 → `BE`/`BD`、`L` 作业方式 → `AC`，分组键 = 车间(W)|岗位(X)|点位(AL)

**记录格式**：`{ id, name, createdAt, updatedAt, rows, survey? }`；远端只存**索引**（不含 rows），单条按 id 拉取，localStorage 里保存完整镜像作为离线兜底与预览缓存。

| 存储端 | 索引位置 | 单条记录位置 | 写入入口 |
|---|---|---|---|
| 本地服务（:8017） | `data/records.json` | `data/records/<id>.json` | `server.mjs` `/api/records` |
| GitHub | `cfg.path`（默认 `sampling-plan-app/data/records.json`） | 同目录 `records/<id>.json` | app.js `github*` 系列（Contents API） |
| Cloudflare KV | key `records-index` | key `record:<id>` | `functions/api/records.js` |

- 环境探测：app.js `detectStorageMode()` 用 `/api/health` 判定 `server`，否则看 GitHub 配置 → `github` / `static-unconfigured`；`file://` 打开为 `temp`（仅浏览器暂存）。
- **⚠ 三端各自独立存储，互不同步（2026-10-13 起）**：每类数据**只写一个「主端」**，读取时按 `updatedAt` 取最新，**不再把较新一端回写到较旧一端**。
  - 主端判定（记录与参考库同一套规则）：静态部署 + 已配 GitHub → **GitHub**；否则当前服务端（本地版 = 项目文件夹；Cloudflare Pages = **KV**）；再否则只写浏览器 localStorage。
  - 参考库：`persistLibrary` 只写主端（原来会**同时写 GitHub + KV**）；`loadLibrary` 只读不写（原来会回写较旧端）。**打开页面不再写参考库**，杜绝每次开页写一次 KV。
  - 记录侧读取优先级仍为 GitHub > 本地服务 > localStorage 镜像；写入与读取保持同一端。
  - 目的：Cloudflare KV 免费额度**写只有 1000/天**，杜绝无谓写。剩余 KV 写只来自：Pages 版保存/删除记录、Pages 版改动参考库、`/api/team` 团队配置（低频）。
- 兼容迁移：`server.mjs` 与 `functions/api/records.js` 都带 `migrateLegacy()`，会把旧版「整表记录数组」自动拆成「索引 + 单条」（本地会建出 `data/records/`）；仓库中的 `records.json` 仍是旧格式属于正常现象。
- **参考库矽尘档位修正（2026-11-18，改数据不改代码）**：库内原先只有 `矽尘(10%≤游离SiO2含量≤50%)` 一档，平台字典里的 `矽尘(50%<游离SiO2含量≤80%)`、`矽尘(游离SiO2含量>80%)` 缺失 → 主表「接害因素」匹配不到，`AN`(*检测项目) 为空，上传后报告缺该因素。现已在 Cloudflare KV 与 `data/library.json` 补齐 **4 条**（总尘/呼尘 × 两档），`rec` 采用平台标准写法（`50%<`、半角括号）。**2026-12-14 已把同一份库同步进内置库 `js/data-library.js` 与 Node 测试库 `js/data.js`（三处同源，595 条）**，详见下文「危害因素库同步」。
  - 曾短暂保留 4 条旧写法别名（`50%≤`、全角括号）供历史数据匹配，按用户要求**已删除**：**旧写法（`50%≤`、全角括号）现已无法匹配**，主表若还有这种值会报「接害因素在危害因素库中未找到」、`AN` 为空，需改成规范写法。
  - 新增粉尘档位时 `rec` 必须与 `name` 同写法（`50%<`、半角括号）：计算按 `rec` **逐字**匹配，`normHazardKey` 只归一化全/半角圆括号与尖括号，**不把 `≤` 当 `<`**；导入侧 `resolveHazardRec` 有「name + 粉尘性质」兜底，所以导入通常不报错、手输/粘贴才会踩。
  - 库内另有历史遗留问题（未处理）：12 条重复 `rec`、65 条 `name` 与平台字典写法差异（全角 `＜`、大小写）、2 条空 `name`、`其他粉尘（金属）` 的 `rec` 仍是全角括号。

**浏览器存储键**：

| 键 | 位置 | 内容 |
|---|---|---|
| `samplingPlanRecords_v1` | localStorage | 完整记录镜像（离线兜底） |
| `samplingPlanLibrary_v1` | localStorage | 参考库镜像 |
| `samplingPlanLibrary_v1` | localStorage | 参考库镜像（`<id>_<租户标识>` 命名空间） |
| `samplingPlanLibraryDefaults_v2` | localStorage | 内置参考库默认值缓存（懒加载 data-library.js 解析后写入，见 app.js `ensureLibraryDefaults`）。**key 升到 v2 是为了让旧浏览器里的 v1 旧库缓存自动失效**；今后再换内置库内容，应继续升版号 |
| `samplingPlanGithubConfig_v1` | localStorage | 仓库/分支/路径/**Token 明文** |
| `samplingPlanSurvey_v2` | localStorage | 调查表 6 子表数据（改动结构须升版本号） |
| `xcdc_session_v1` | sessionStorage | 平台登录会话 `{token, orgId, userInfo}` |
| `xcdc_team_v1_<账号>` | localStorage | 团队配置兜底（云端 `/api/team` 优先） |
| `xcdc_year_projects_v1:*` | sessionStorage | 按年份的项目列表缓存（30 分钟） |
| `xcdc_upload_remember / username / password` | localStorage | 记住账号密码（**明文，仅本机**） |

### 危害因素库同步（参考库 / 内置库 / Node 测试库）

同一份库数据有**三处落地**，必须一起变，否则会出现「网页里缺条目、测试里却有」：

| 文件 | 角色 |
|---|---|
| `data/library.json` | 静态参考库（本地服务模式主端、GitHub Pages 静态兜底） |
| `js/data-library.js` | 内置默认库（无云端/无参考库时懒加载兜底） |
| `js/data.js` | Node 测试用全量数据（含 `mainHeaders`，只替换其中 `hazardFactors`） |

统一用脚本同步，**不要手改任何一份**：

```bash
cd sampling-plan-app
node scripts/sync-library.mjs                       # 默认从 https://sampling-plan.pages.dev/api/library 拉取
node scripts/sync-library.mjs --dry                 # 只比对差异，不写盘
node scripts/sync-library.mjs --from ./x.json       # 指定来源（URL 或本地 JSON）
```

- 脚本会打印：条数、字段、相对现有版本的新增/移除条目、重名条目。
- **权威源是线上 KV**，不是仓库里的 `data/library.json`：KV 可能在网页端被改得更新（如 2026-12-14 同步时 KV 为 11-19、595 条，仓库为 11-18、597 条且还留着 `矽尘1/矽尘2`）。同步前先 `--dry` 看清差异。
- 线上库存在少量**重名 `rec`**（12 组：8 组完全相同，3 组字段有差异）。脚本按「忠实同步」原样保留，只提示；要清理请在网页库里删，不要靠脚本去重。
- 同步完成后若改动了 `js/data-library.js`，**必须把 `app.js` 的 `DEFAULT_LIBRARY_KEY` 升版**（当前 `samplingPlanLibraryDefaults_v2`），否则老浏览器里的旧内置库缓存会一直遮蔽新文件。

## 运行与测试

- 本地启动：双击**仓库根目录的 `一键启动.bat`**（推荐，一键）或 `sampling-plan-app\启动采样计划软件.bat`（同一实现），自动起服务并打开浏览器；或直接双击 `index.html`（临时模式）。
  - 实现集中在 `sampling-plan-app\start-app.bat`，两个中文名脚本只是薄封装（**改启动逻辑只改 start-app.bat**）。
  - 幂等：服务已在跑时只重开浏览器，不会起第二个实例（先探 `/api/health` 再决定是否 spawn）。
  - ⚠ 三个 bat 必须保持 **纯 ASCII 内容 + CRLF 换行**（中文只出现在文件名里）；`goto :label` 在 LF-only 文件里可能解析异常。
  - ⚠ 代理免疫：若系统导出 `HTTP_PROXY` 与 `http_proxy` 两个大小写不同的同名键，`Start-Process` 会抛「字典中重复的关键字」，且 `Invoke-WebRequest` 会把 `127.0.0.1` 也送进代理（报「拒绝访问」）。所以启动器先在自身 PowerShell 子进程里清掉 4 个代理变量，健康检查改用 `HttpWebRequest` + `Proxy = $null`。
  - ⚠ 不要用 `timeout /t` 做等待（stdin 被重定向时会失败），等待在 PowerShell 内用 `Start-Sleep`；整段「检查→启动→轮询」只起 **1 个** PowerShell 子进程（每次 spawn 约 4 秒，重复 spawn 会明显拖慢启动）。
- 自动化测试（需 Node 与 jszip/playwright 依赖；浏览器路径由 `tests/_browser.mjs` 自动探测 Chrome/Edge，缺失则跳过）：
  ```bash
  node tests/engine.test.mjs     # 计算引擎 vs 原 Excel 缓存（需原表 xlsx，可用 SAMPLING_SRC_XLSX 指定；缺失自动跳过）
  node tests/xlsxio.test.mjs     # xlsx 导出/导入往返（需 @oai/artifact-tool；缺失自动跳过）
  node tests/logic.ygroup.test.mjs # 岗位性质(Y)按车间+岗位组填充（纯 Node）
  node tests/server.test.mjs     # 本地服务接口
  node tests/ui.smoke.mjs        # 浏览器冒烟（自动探测 Chrome/Edge）
  node tests/survey.smoke.mjs    # 调查表冒烟（Playwright）
  node tests/survey.edit.mjs     # 调查表编辑交互（Playwright）
  node tests/cloudflare.test.mjs # Cloudflare Functions 接口（索引 + 分条 KV）
  node tests/captcha.test.mjs    # 验证码 OCR（JS 移植）准确率 + RSA 自检
  node tests/bridge-cloudflare.test.mjs # 云端账号桥（假 KV + 假平台，真跑 OCR 与登录；含 `/login` 代登录、`/code` 契约）
  node tests/login.ui.mjs        # 登录界面：云端不显示验证码 / 本地沿用原手输步骤 / 密码框「眼睛」（Playwright）
  node tests/report.smoke.mjs    # 「数据报告处理」页签（回退/审核/断点续审/报告显示/面板缓存）
  node tests/entinfo.smoke.mjs   # 在职人数/接害人数：输入框预填、写入分工、上传成功后清空输入框与缓存（Playwright）
  node tests/entbasic.smoke.mjs  # 「企业基本信息上传」勾选项：三条补全规则（办公室/抄联系人/兼职专职1）、合并成一次 PUT、端到端上传调查表（Playwright）
  node tests/memberpicker.smoke.mjs # 项目组成员「人员选项框」：标题行（项目组成员+确认成员）在搜索框上方、默认收起、点搜索框展开全部、输入即过滤、无匹配提示、Esc/点外部收起（Playwright）
  node tests/noisereset.smoke.mjs  # 切项目/重新搜索/**加载中**清空三块页签的**内容**（卡片保留显示「（无）」）+ 噪声表格 + 报告缓存（Playwright）
  node tests/layout.hscroll.smoke.mjs # 横向滚动条贴窗口底部：主表/调查表/危害因素库底边 = 窗口底部-12px、页面不纵向滚动、模拟「flex 收缩失效」老内核仍贴底、切页签与视口缩放后重算（Playwright）
  node tests/datalist.rec.smoke.mjs # 录入区「接害因素」下拉只取危害因素库「识别」列(rec)：候选集合逐项等于 rec 去重集、系统名称独有值不进候选、改识别列候选同步（Playwright）
  node tests/hazard.edit.smoke.mjs # 危害因素库单元格编辑（Excel 语义：布防/键入覆盖/双击/F2/导航/清空/选区/物化性质列；Playwright；自带参考库备份还原）
  node tests/hazard.search.smoke.mjs # 危害因素库**搜索后**的编辑：双击/F2 进编辑、方向键按显示顺序移动、Delete 清空（Playwright）
  node tests/pjbg.note.test.mjs  # 检评报告后处理②b/⑤（需样例 docx，见下）
  node tests/pjbg.note1009.test.mjs # 后处理⑤回归 + ②b（需 1009 报告样例；缺失自动跳过）
  node tests/pjbg.conddel.test.mjs # 后处理⑥ 条件删除条目 + 章节内序号重排（纯 XML 夹具，无需真实报告）
  node tests/pjbg.matnote.test.mjs  # 后处理⑨ 表3-3 下方插入「注1~注4」：位置/4 行/标红/格式继承/幂等（纯 XML 夹具）
  node tests/pjbg.overlimit.test.mjs # 后处理⑩ 表8-2 超标原因分析：噪声/高温/粉尘/毒物模板、占位才填、多因素、列平移（纯 XML 夹具）
  node tests/pjbg.repack.test.mjs   # 快速重打包：条目一致 / 图片逐字节一致 / 无 CompressionStream 回退 / 异常输入（纯 Node）
  node tests/pjbg.shiftred.test.mjs # 后处理⑦ 「两班制」作息说明句标红（纯 XML 夹具）
  node tests/pjbg.noisereuse.test.mjs # 噪声表「只解析一次」的复用/缓存/退化逻辑（纯夹具，无需真实报告）
  node tests/pjbg.noiseapi.smoke.mjs # 真实 DOMParser 下 noiseInfoFromXml 的分组/拆分/文本（Playwright）
  ```
- 测试注意：应用会自动把参考库写回 `data/library.json`；跑会改动参考库的测试前先备份，测试后 `git checkout -- sampling-plan-app/data/library.json` 恢复。
  `tests/hazard.search.smoke.mjs` 已自带 `fetch` 拦截（非 GET 的 `/api/library` 直接返回 200），跑它不会污染 `data/library.json`。
- `tests/pjbg.note.test.mjs` / `pjbg.note1009.test.mjs` 需要真实检评报告 docx 作样例（默认读 `%TEMP%/sampling-plan-login/`，可用 `PJBG_SAMPLE` / `PJBG_1009` 或 argv 指定）。纯 Node（`vm` 沙箱加载 `js/blf.js` + `JSZip`），不依赖浏览器；**blf.js 为此保留了 `SamplingUtil` 缺失时的内联兜底**。
- ⚠ 已知**预存在失败**（与近期改动无关，勿误判）：`tests/ui.smoke.mjs` 第 4 步「覆盖联动」（AR 覆盖为「个体」时期望 AS=长时间/AK=采样对象）——当前逻辑产出短时间/采样点，断言陈旧。
- 环境注意：本机系统 PATH 中可能没有 `node`（`启动采样计划软件.bat` 会按顺序回退到内置运行时）。可先取内置 Node 绝对路径再执行；`sampling-plan-app/node_modules` 已含 jszip 与 playwright-core。
- 快速自检：对改动文件跑 `node --check`（对全部 js/mjs 跑一遍也能一次性发现语法问题）。
- 性能基准（下划线前缀＝非正式测试，不影响 CI）：
  ```bash
  node tests/_diff_logic.mjs 5000    # 新旧 computeRows 逐行逐列比对，必须「差异 0 处」
  node tests/_bench_import.mjs 3000  # 导入各阶段耗时（构建行/解析危害因素/计算）
  node tests/_bench_xlsx.mjs 3000    # xlsx 生成/解析/转数组耗时 + 往返一致性断言
  node tests/_perf_grid.mjs 3000     # 真实 Chrome：导入 / 滚动帧耗时 / 编辑延迟 / 点行号 / sticky
  node tests/_profile_grid.mjs 3000 rowclick  # CDP Profiler 热点（场景：rowclick|scroll）
  ```

## 部署

| 目标 | 触发方式 | 能力 |
|---|---|---|
| GitHub Pages（smallrookie404.github.io/sampling-plan） | push main → deploy-pages.yml | 静态工具可用；**无法调用平台 HTTP 接口**（HTTPS 混合内容被浏览器拦截） |
| Cloudflare Pages（sampling-plan.pages.dev） | push main → deploy-cloudflare.yml，或 部署到Cloudflare.bat | 静态工具 + Functions + KV；登录/验证码/上传**必须用此版本** |

Cloudflare 工作流需要 GitHub 仓库 Secrets：`CLOUDFLARE_API_TOKEN`、`CLOUDFLARE_ACCOUNT_ID`。KV 命名空间绑定 `SAMPLING_RECORDS`（wrangler.jsonc）。

## 关键机制与维护要点

1. **数据同步**：记录与参考库按上表三端存储契约写入，但**三端各自独立、互不同步**（每类数据只写「主端」，读取按 `updatedAt` 取最新，不回写另一端）；记录侧读取优先级为 GitHub > 本地服务 > localStorage 镜像。**改同步逻辑前先看「三端存储契约」一节**——重点别引入「开页即写」或「双写」（会烧 Cloudflare KV 的 1000 写/天额度）。
2. **统一登录**（upload.js）：平台登录（账号/密码 RSA 加密/验证码）成功后调 `auth/info` 获取权威用户信息并解析机构（顶层 `organizationId` 优先，其次 `organization.organizationId`），机构仅用于接口数据范围、**不在界面显示**。会话存 sessionStorage；登录遮罩默认显示、有会话时内联脚本立即隐藏，避免主界面闪现。
   - **访客模式**（登录卡片底部「跳过登录，以访客身份进入」）：不写登录会话、不伪造 token，只置 sessionStorage `xcdc_guest_v1='1'`（刷新后仍为访客，关闭浏览器失效），本地功能（测点布局调查 / 调查表 / 危害因素库 / 导出与保存记录）全部可用。平台功能入口本来就以 `if (!token) showLogin()` 守卫，访客点开时弹登录框并显示 `#guestNotice` 说明条（独立元素，避免被验证码/登录提示覆盖）；右上角用户菜单显示「访客」，菜单项变成「登录」（点它清标记回登录界面）。登录成功 `saveSession()` 与 `logout()` 都会清掉访客标记。
3. **团队配置云端保存**：成员/调查人/复核人/日期确认后，本地 localStorage 兜底 + Cloudflare KV（`/api/team`，按账号 `team:<userCode>`）同步，换电脑登录同一账号可读取；确认后切换项目不清空，手动修改才更新。
4. **平台代理**：`functions/api/platform/[[path]].js` 用 `cloudflare:sockets` 原始 TCP 连接平台 `http://223.93.144.122:27800`，透传请求头/响应头/Cookie 并解压 gzip，绕过 Cloudflare 直连 IP 限制；`upload.js` 在 pages.dev 上自动走 `/api/platform`，本地 http/file 直连平台。代理只透传固定头白名单（authorization / organizationId / belongProject / content-type / user-agent / accept / cookie），新增自定义头必须同步白名单。
5. **导出上传联动**：「数据上传」按钮生成当前表格的导出 Excel（`window.SamplingApp.exportWorkbookBytes()`）作为上传文件，无需手动选文件；导出范围到「检测项目」列最后一个非空单元格。
   - **企业信息（在职人数 / 接害人数）**：工具栏两个输入框 `#entOnJobNum` / `#entHazardNum`，随上传写入平台「现场调查 → 企业信息」（`enterpriseNum` / `hazardNum`，PUT 整对象回写）。
     · **上传分工**：主表格（测点布局调查）只带在职人数、调查表（6 合一）只带接害人数（`entPayloadForUpload`），另一侧平台原值不动。
     · **写入成功后自动清空**（2026-10-18 用户需求）：`applyEntInfoOnUpload` 的 `onSaved` 回调 → `clearEntInputsAfterUpload(patch, projectId)`，**只清本次真正写入的那一侧**（另一侧保留，因为另一个文件还没上传），并同步清空该侧在 `xcdc_entinfo_v1` 里的缓存值。失败/未写入一律不清（值还在输入框里，方便直接重传）。
6. **界面约定**：主界面样式变量在 `css/styles.css`（`--primary: #1f4e79` 等）；登录/上传视图样式统一用 `.xcdc` 作用域并复用同一套变量。新增页面元素需与 `upload.js` 中的 id 引用保持一致（上传页会一次性校验全部关键 id，缺任一个即 alert 并中止）。
7. **调查表模块**（survey.js）：6 个现场调查子表（生产工艺/设备设施/原辅物料/主要产品/职业防护/个体防护），页签位于「测点布局调查」旁。Excel 式交互与主表格对齐：单击选中、双击编辑、拖选矩形、Enter 提交并下移、Alt+Enter 或编辑态粘贴多行为单元格内换行（非编辑态粘贴按行拆分填入多行）；下拉多选限于「单元/工作场所」、「各岗位(工种)」与「工作地点 / 使用地点 / 设置地点」列（点选追加、以「、」连接，重复点选取消，面板不关闭），其余固定选项列为单选（点选即替换并关闭）；「单元/工作场所」动态取主表车间名，岗位下拉数据源为主表自动计算区 W→X（含下填），地点下拉数据源为主表「同行车间×岗位」的点位并集（`SamplingApp.workshopPostSites`）。数据存 localStorage 键 `samplingPlanSurvey_v2`（统一默认 10 行），随记录保存/还原；无 Tab 多行粘贴兼容。导入 Excel 支持调查表；导出 6 合一首表为「劳动定员和职业病危害因素接触情况调查」（首行＝主表自动计算区表头，无数据行），上传页进入时自动生成两个文件。主表无数据时仍可保存仅含调查表的记录（两者均空才拦截）。
8. **主表格编辑模型**：单击仅选中并「布防」隐形 textarea，输入/输入法经 `armReveal` 显形，双击进入编辑；Enter/Tab 提交并移动、Esc 还原、Delete 清空选区。粘贴统一走 `parseTsvGrid`：编辑态且无 Tab 时视为单元格内换行，否则按选区左上角平铺。`W–BI` 自动列可被覆盖的机制由 `overridden` 标记保留手动值，导入「仅自动计算区」文件时靠它反推录入区。
   - **网站数据导入口径（2026-11-11，用户需求）**：「劳动定员」上游 xlsx → 导入模板 39 列由 `blf.js workerTo39` 按表头名对齐。其中「流量」(`BF`)、「采样时长」(`BG`) 在 `logic.js` 属 `MANUAL_COLS`，带值导入会被当成本行手工值锁定（不再随参数联动），因此**这两列只清空单元格内容、保留表头与列序**（`WORKER_SKIP_HEADERS` / `WORKER_SKIP_COLS`；`buildTemplateSheets` 组装时再兜一层，防止新增取数路径漏清）。同属 `MANUAL_COLS` 的「是否接害」(`BH`) 与「备注」(`BI`) **照常导入**。专项测试：`tests/blf.worker.test.mjs`（25 项）。
   - **检测天数（`BA`，*检测天数）固定口径**（`logic.js` `computeRows`）：特殊危害因素固定为 1 天，名单 = 游离二氧化硅 / 噪声 / 高温 / 工频电场 / 手传振动 / 高频电磁场 / 紫外辐射 / 激光辐射（2026-12-17 新增）/ **照度**（2026-12-26 新增）/ 含「有机组分定性」；其余因素沿用录入区 `I`（含下填，透传原值）。回归：`tests/logic.ba.test.mjs`（12 项）。
   - **列分隔线用伪元素画（2026-12-17 用户反馈「人数和检测天数中间没有线」）**：`css/styles.css` 里 `.grid th/td` 的右边线改由 `::before` 画 `1px` 线色，`border-right` 保留 **`1px solid transparent` 占位**——⚠ 不能改成 `none`，实测那样 110% 缩放下伪元素线也会被取整吞掉。根因是 Chrome 非整数缩放会把表格单元格 1px border 吞掉；伪元素线位置/宽度不变、`pointer-events:none` 不挡列宽拖拽。回归：`tests/grid.sep.smoke.mjs`（10 项，含 CSS zoom 110% 与 DPR 1.1/1.25 像素检查）。
9. **危害因素库编辑模型**（app.js，`haz*` 前缀）：与主表录入区**完全同构**的 Excel 语义编辑器 —— 单击仅选中（布防隐形 `textarea.grid-arm`）、直接键入按替换语义覆盖、双击/F2 进入编辑、方向键/Enter/Tab/Home/End/PageUp/PageDown 导航、Delete/Backspace 清空选区、拖选矩形高亮（`sel`/`cur`/`hl-row`/`hl-col`）、Ctrl+A 全选、Ctrl+C 复制为 TSV、粘贴按选区左上角平铺、Escape 取消。
   - **★ 已取消全部下拉列**：危害因素库不再渲染任何 `<select>`，全列均为文本 `input`（`hazIsSelectCol()` 恒返回 `false`，保留函数以便未来扩展）。
   - 网格为**窗口化渲染**（只渲染可视行，行高恒为 `HAZARD_ROW_H=30`），因此 `hzCur/hzSel*` 一律用 hazardFactors 的**绝对下标**；跨行移动需经 `hazardDisplayList()`（显示顺序）换算，`hazTd()` 只在当前已渲染的行里取 DOM。
   - 布防框与滚动协同：`scroll` 事件在布防态下调 `hazSyncArmPosition()` 重定位（不做窗口化重绘），移出可视区才移除；`hazRevealCell()` 负责滚动到目标格并触发重绘。
   - 清空/还原等改动模型的操作必须**同步已渲染的 input DOM**（`hazClearRange`/`hazRevertCurrent`），否则窗口化渲染会残留旧值。
   - 列结构：`HAZARD_HEADERS`（14 项，首项「序号」不在 keys 中）+ `HAZARD_KEYS`（13 项，末项为 2026-10 新增的 `physchem`「物化性质」）；**键索引 = 表头索引 - 1**。新增列只需在两数组**同位置**追加，`blankHazard`/`renderHazard`/`hazGetValue`/`hazSetValue`/窗口化 `colspan` 均由 `HAZARD_KEYS` 派生，会自动生效。
   - ⚠ **窗口化渲染的行位置按「显示顺序」算，不是绝对下标**：`hazRevealCell`/`hazSetCur` 一律用 `hazDisplayPos(r)` 换算；
     早期用绝对下标算滚动位置，搜索/列筛选后会误判「当前格不可见」→ 无谓 `renderHazard()` 换掉 DOM →
     双击抓到的 td 变游离节点 → **搜索后双击进不了编辑态**（2026-10-21 修复）。
   - 专用回归测试：`tests/hazard.edit.smoke.mjs`（24 项）、`tests/hazard.search.smoke.mjs`（11 项，搜索后编辑）。**注意**：`tests/ui.smoke.mjs` 在「覆盖联动」既有失败处提前退出，其 4a 危害因素库用例实际不可达，故危害库编辑一律以该专项测试为准。新增的末列可能超出视口宽度，测试点击前需先 `hazard-wrap.scrollLeft = scrollWidth`。
   - ⚠ **命名坑**：函数一律 `haz*` 前缀（`hazSetCur`/`hazRemoveArm`…），状态变量一律 `hz*` 前缀（`hzCur`/`hzArm`…）。两套前缀极易写错（曾出现 `hzSetCur`/`hzRemoveArm`/`hazArm` 混用导致运行时报 “is not defined”，且 `node --check` **无法**发现）。改动后请用脚本核对「`haz*` 调用均有 `function haz*` 定义」「`hz*` 标识符均有 `let/const` 声明」。
10. **检评报告后处理管线**（blf.js `patchPjbgDocx`）：下载到 docx 后**只读一次** `word/document.xml`，按顺序跑下列步骤、最后统一 `DEFLATE` 重打包；**任一步失败回退上一步结果/原始文件，不影响出报告**。步骤：① 高毒物品 0/1→否/是（`fixHighToxColumn`）② 非噪声岗位删「噪声」危害（`fixNonNoiseHazards`，口径 LEX 最大值 < 80）②c **噪声岗位内低噪点位**删「噪声」危害（`fixQuietPointHazards`）②b 氮氧化物措辞精简（`fixNitrogenOxide`）②d **删「游离二氧化硅」**（`stripFreeSilica`，表4-1 危害因素列：独立项 + 括号内「游离SiO2含量…」说明；2026-11-12 加）③ 正文措辞替换（`fixReportText` + `TEXT_FIXES`）④ 表1-1 注3 按备注列裁剪（`fixHazardNote`）⑤ 表4-1 注段落替换 + 表3-1 接触人数联动（`fixNoteAndContactCount`）⑥ **条件删除条目 + 章节内序号重排**（`fixConditionalDeletions`）⑦ **「两班制」作息说明句标红**（`markShiftNoteRed`）⑧ **表3-6 防护用品同规格行合并**（`mergePpeRows`）⑨ **表3-3 下方插入「注1~注4」（整段标红）**（`addMaterialNote`）⑩ **表8-2 超标原因分析按检测项目自动填写**（`fillOverLimitCause`）⑪ **1.1/1.2 列表项改 Word 自动编号**（`autoNumberItemLists`）⑫ **表8-1 评价结论/补救措施自动判定**（`fillEvalConclusions`）⑬ **表格纵向压缩（重排列宽，总宽不变）**（`optimizeTableLayout`）⑭ **全文统一字体 仿宋_GB2312**（`forceFontFangSong`，含 1.1/1.2 自动编号，用户 2026-11-09，后处理完毕后最后一步）。
   - ⑤ **接触职业病危害人数口径（2026-10-19 变更，`sumExposedFromT41`）**：取**表4-1**「人数」列下「总数」子列的数字合计——
     · **按「车间+岗位」去重后只计一次**（同一岗位的多点位行会把同一个人数重复写在每行：包装工 20/20/20、压机工 30×4；逐格相加会成倍放大）；
     · 某岗位**所有行**的「职业病危害因素」列**全部为空或 `-`/`—`/`无`/`/`** → 该人数不纳入统计；
     · 该步在 ②/②c 之后执行，被删空填 `-` 的岗位自然被排除；
     · 表4-1 找不到时退回旧的**表8-1「作业人数」去重合计**（`sumExposedWorkers`，兜底）；返回值 `totalFrom` 标明来源（`t41`/`t81`）。
     · 实测：1121 样例 77 人（15 岗位，排除 4 个全 `-` 岗位），与报告表3-1 原值一致；0959 样例 **87 人**（旧表8-1 口径 = 报告原值 = 84，偏低 3 —— 差在「冲床岗位」：剪板行 `-`、冲床行有「噪声」，整组仍有内容 → 应计入 3 人）；pjbg.docx 159 人（表8-1 只有 20 个岗位、漏 9 个，旧口径 91 人偏低）。
     · 专项测试：`tests/pjbg.contactcount.test.mjs`（23 项，含 1121/0959 真实样例）。
   - ②c **低噪点位**（用户 2026-10-19）：岗位 LEX 最大值 ≥ 80 dB（噪声岗位，② 不整体删）时，噪声表常把同一岗位的多个点位挤在**一个单元格**内（单元格多行），`测量结果[dB(A)` 同样多行且**每个点位固定 3 个测量值**（第 1 个点位=前 3 行，第 2 个=4~6 行…）。某点位 3 个测量值**全部 < 80 dB** → 该点位不接触噪声 → 表4-1 里「车间+岗位+点位」那一行的「职业病危害因素」列删掉「噪声」（删空填 `-`）。
     · ⚠ **只在「多行挤在一格」时生效**（`n > 1` 且点数 = 结果行数/3）；**单点位单行不参与**（用户 2026-10-19 明确要求）。实测单点位单行的报告（每点位一行）→ `quietPointPairs` 恒为空、表4-1 不动。
     · 数据侧：upload.js `buildNoiseSummary` 额外产出 `quietPoints:[{unit,job,point}]`（经 `noiseInfoFromXml/Buf` 的 `quietPointPairs` 传给 blf）；**前提**同岗位至少有一个点位 3 个测量值全部 ≥ 80 dB，否则不判定（不能把整岗位噪声删光，那种情况走 ②）。
     · 匹配侧：只在**表4-1**（表头同时含「职业病危害因素」+「工作地点…」列）动手，表5-1 检测项目确认表不碰；点位取「工作地点及内容」首个 `/`（兼容全角 `／`）前的部分；该单元格多行时**全部点位都低噪才删**。行键与列号平移同 ②。
     · 无 `quietPointPairs`（页面缓存了旧版 upload.js）时自动跳过；无低噪点位时零成本返回。
     · 专项测试：`tests/pjbg.quietpoint.test.mjs`（22 项）+ `pjbg.noiseapi.smoke.mjs` G 段（行内多点位切分 + 单点位单行守门，16 项）。
   - ②d **删「游离二氧化硅」**（`stripFreeSilica`，用户 2026-11-12）：表4-1「职业病危害因素」列里，游离二氧化硅是粉尘的**组成检测项**、不是职业病危害因素，两种形态都去掉：
     · **独立一项**：`二甲苯,游离二氧化硅,噪声` → `二甲苯,噪声`（按逗号/顿号/分号/软换行切项，只删这一项，删空填 `-`）；
     · **括号说明**：`滑石粉尘(游离SiO2含量<10%)` → `滑石粉尘`（括号内以「游离」开头、含 SiO2/二氧化硅；全/半角括号、空格差异都兼容）。
     · 只删该片段，**保留其余因素与顺序**；括号内不以「游离」开头的（如「矽尘(10%≤游离SiO2含量≤50%)」，含量区间是分类依据）保留。
     · 只在**表4-1**（表头同时含「职业病危害因素」+「工作地点」列）动手；表5-1 检测项目确认表里的「游离二氧化硅」是检测项目，不删。
     · 逐段落处理（保留段落/run 格式），写回前转义 `& < >`（危害因素常见「含量<10%」），幂等；无变化不改 XML。
     · 专项测试：`tests/pjbg.silica.test.mjs`（28 项：纯文本各形态 / 表4-1 端到端 / 表5-1 不动 / 跨 run / 多段落 / 幂等）。
   - ⑥ 依据（**2026-10-21 按用户口径全面改写**，14 条，编号与需求一一对应）：
     · 数据源：**检测项目确认表**的「职业病危害因素」列（`collectConfirmColTexts`）→ 按危害因素库 `name` 匹配（`matchHazardRows`）→ 取各行 **`physchem`（物化性质）**；`name` 仅用于判高温/紫外辐射。
     · **「粉尘、毒物」是独立取值**（库中 17 条混合性因素）：它**不算「粉尘」**、**也不算「毒物」**，但算「含粉尘」「含毒物」（宽口径）。
     · ① 无「粉尘」（严格）→ 删 1.1《中华人民共和国尘肺病防治条例》
     · ② 无「毒物」（严格）→ 删 1.1《使用有毒物品作业场所劳动保护条例》
     · ③ 无高毒物品（`highTox` 无「是」，判读同旧版）→ 删 1.1《高毒物品目录》
     · ④ 既无「毒物」也无「粉尘」（宽口径）→ 删 1.2.3《呼吸防护装备的选择、使用和维护》(GB 18664-2025)
     · ⑤ **表4-1 危害因素列（经 ②/②c 处理后）无「噪声」** → 删 1.2.3《听力防护装备的选择、使用和维护》(GB 23466-2025)
     · ⑥ 无「毒物」（严格）→ 删 1.2.3《呼吸防护 自吸过滤式防毒面具》(GB 2890-2022)
     · ⑦ 无「粉尘」或「粉尘、毒物」（宽口径）→ 删 1.2.3《呼吸防护 自吸过滤式防颗粒物呼吸器》(GB 2626-2019)
     · ⑧ 同⑦ → 删 9.2 第（4）行「产生粉尘的工作场所设置…」两个分句
     · ⑨ 无 `physchem` 完全等于「粉尘、毒物」→ 删「产生含有有毒物质的混合性粉(烟)尘…」分句
     · ⑩ 无「毒物」（严格）→ 删「有毒物品工作场所设置…」分句
     · ⑪ 无「腐蚀」→ 删「能引起职业性灼伤或腐蚀的化学品工作场所…」分句
     · ⑫ 同上（表4-1 处理后无噪声）→ 删「产生噪声的工作场所设置…」分句
     · ⑬ 无 `name` 为「高温」→ 删「高温工作场所设置…」分句
     · ⑭ 无 `name` 为「紫外辐射」→ 删「产生紫外辐射的工作场所设置…」分句
     · **噪声判定（⑤⑫）**：`t41HasNoise(xml)` 定位**表4-1**（表头含「职业病危害因素」+「岗位」+「人数」，与 `sumExposedFromT41` 同一识别口径，避免误抓检测表）→ 扫「职业病危害因素」列；
       ⑥ 在管线里排在 ②/②c 之后，所以看到的就是**「非噪声岗位/低噪点位的噪声已被删掉」之后的结果**；
       **找不到该表时退回旧口径** `noiseWorkshopEmpty`（噪声车间岗位是否为空）。
     · **缺数据**：确认表里有因素在库中找不到 → ①-④⑥-⑪⑬⑭ **一律不删**（保守）；⑤⑫ 只看表8-1，不受影响。
     · 真机实测（2026-10-21，整链路 `patchPjbgDocx`）：0959 → **零改动**（表4-1 处理后仍有噪声、六类因素齐全）；
       1009 → 只删「腐蚀句 + 高温句」，噪声类条目保留（表4-1 处理后仍有噪声）。
   - ⚠⚠ ⑥ **判定口径（含 2026-10-17 晚修正的三处根因）**：
     1. **确认表要选对**：报告里「岗位/危害因素一览表」也有「职业病危害因素」列，早先「表头含该列名即命中」会抓错表（那列常是 `-` 占位）→ 改为**必须同时含「检测项目」列**优先，同级按行数多者优先。
     2. **占位值跳过**：`-`/`—`/`/`/`无` 表示「本行无因素」，`isHazPlaceholder` 直接跳过，**不再当成「查不到」**（否则一个 `-` 就让整组判定失效）。
     3. **名字匹配三级**：① 整格（避免把 `1,2-二氯乙烷` 按逗号拆坏）② NFKC 全半角归一（报告 `<10%` vs 库 `＜10%`）③ 去掉尾部 `(总尘)/(呼尘)`（库里用 `dust` 列区分，名字不带后缀）④ 最后才按 `,，、;；` 拆分。
     4. **条目要按行删，不能整段删**：真实报告里「1.1 法律法规」「1.2.3 评价依据」「9.2 建议」是**一个 `<w:p>` 内用 `<w:br/>` 软换行装十几行**（实测 1095/1009 都是），「命中即删整段」会把整节条目全删。现在 `deletePjbgParas` 先 `paraLineMap` 切行：整行就是该条目→删该行；只是长句里的一个分句→`trimClausesByKeywords` 切分句；并做**段内序号重排**。
     5. **重组必须就地替换段落**：`xml.replace(re, cb)` 而不是「把段落拼起来」——否则表格/`sectPr` 等**段落之外的内容会整块丢失**（1095 会掉 21 张表、约 1.14MB）。
     6. 关键词用**子串包含**；**缺数据不删**（库中找不到即视为证据不足，整组不动）；序号「（N）」重排**限定在所属章节内**（`isHeadingPara` 判标题边界——形如 `1.2.3评价依据`，**排除** `1.《xx》` 这类法规条目）。
     7. **性能**（2026-10-17 晚，1095 实测）：确认表单元格先 `uniqHazTexts` **去重**（140 格→15 种，匹配量降 89%）；库索引 `buildHazardIndex` **一轮只建一次**给 dust/physchem/highTox 三次查询复用（原来 3 次）；段落扫描加 `hasBr` 廉价预判——只有含 `<w:br/>` 的段落才建行映射（1095 共 6035 段，仅 78 段含 `<w:br/>`，即 1.29%），省掉约 12000 次全量行映射。三项合计约省 24ms/次（⑥ 总耗时约 138ms，其余是 7.7MB 文档的段落正则扫描，属固有开销）。
   - ⑦ **「两班制」作息说明句标红**（用户 2026-10-17）：把「…实行两班制，上班时间为白班…、晚班…，其余各岗位均实行白班制，上班时间为…」整句改成**红色字体**（`<w:color w:val="FF0000"/>`），提醒人工核对班制/作息。
     · 定位：在段落文本里找锚点 **`实行两班制`** → 向左回到上一个「。」之后、向右到下一个「。」（含），只给这一句上色；同段的「注：职工总数…接触人数…。」保持原色。
     · 锚点用短句而不是「打磨岗位…」：岗位名与时间随项目变化；实测两份真实报告里「两班制」都只出现 1 次。
     · `colorParaRange()` 按字符偏移切 run（前段/着色段/后段）；`setRPrColor()` **按 OOXML 子元素顺序**插入 `w:color`（必须在 `spacing/kern/sz/szCs/lang` 之前），否则 Word 可能报格式错误。
     · 保守回退：run 含多个 `<w:t>` 或 `<w:br/>` 时**原样放过**（宁可不标红也不破坏结构）。
     · 必须在 ⑤ 之后执行（⑤ 会重写「注：」段落）。
   - ⑦ 专项测试：`tests/pjbg.shiftred.test.mjs`（26 项：真实单 run 切分、前缀不上色、color 插入位置、无锚点不动、已有颜色替换、句尾无句号、跨 run 上色、含 br 放过）。
   - ⑧ **表3-6「个人使用的职业病防护用品配置及使用情况」同规格行合并**（用户 2026-10-20，`mergePpeRows`）：
     多行的「分类 / 类别 / 生产厂家 / 型号或规格 / 防护性能参数」**五列分别相同** → 合并成一行。
     · 「配置岗位（工种）」：「/」**前**的部分（车间）提取、去重后用「,」连接；「/」**后**的部分（岗位）同样处理；两者之间用「/」
       （例：`车间A/岗位1` + `车间B/岗位2,岗位3` → `车间A,车间B/岗位1,岗位2,岗位3`）；值为「/」的行不贡献内容。
     · 其余列（佩戴情况 / 更换周期 / 备注）合并相同值去重（占位值 `-`/`/` 不参与，整列都是占位值时原样保留）。
     · 实现：保留组内第一行改写单元格文本，删除组内其余行后**按原顺序重建表体**（表头两行的 gridSpan/vMerge 原样保留；
       数据行无纵向合并，删除安全）。列名解析：子表头（分类/类别）优先，其余按表头 `gridSpan` 占槽补空。
     · 实测 0959：表3-6 由 8 行 → **5 行**（合并 3 行），配置岗位形如
       `连接器车间,金工成型车间/针孔件制造岗位,打标岗位,…`；1121 五列均不同 → 0 合并。整链路 XML 良构、无页面错误。
     · 专项测试：`tests/pjbg.ppe.test.mjs`（18 项，含 0959 真实样例）。
   - ⑨ **表3-3「原辅材料情况」下方插入「注1~注4」（整段标红）**（用户 2026-10-21，`addMaterialNote`）：
     一段 4 行（`<w:br/>` 分行），说明「漆料主要成分」的取值口径；四条文案固定在 `PJBG_MATERIAL_NOTES`。
     · 定位：先找含「表3-3」且含「原辅材料」的**标题段落** → 取其后第一张 `<w:tbl>` → 在 `</w:tbl>` 之后插入新段落；
       找不到标题时按表头（`物料名称`/`主要成分`/`年用量`）兜底找表。
     · 格式（2026-10-21 晚调整）：**字符格式（字体/字号）取「表3-3 数据单元格」**里第一个 run —— 用户要求
       「和前面表格内字体格式一致」（实测表内 `仿宋_GB2312 / sz 21`，正文是 sz 28）；跳过表头行（表头加粗），
       并去掉 `pPr` 里的段落标记 `rPr`，避免残留旧字号。最后强制 `<w:color w:val="FF0000"/>`（`forceRedRPr`，同时去加粗）。
     · **段落格式固定**：`forceNoteSpacing` 强制「**首行不缩进**」（`<w:ind w:firstLine="0" w:firstLineChars="0"/>`）+
       「**行距固定 14 磅**」（`<w:spacing w:line="280" w:lineRule="exact"/>`，14pt=280 twips）；
       注意按 OOXML 顺序插在 `ind` / `jc` / `rPr` 之前（spacing 在前、ind 在后），不能直接追加到 `</w:pPr>`。
     · **幂等**：文档里已有「注1：本次检测对用人单位漆料」→ 直接跳过，重复导出不会叠加。
     · 专项测试：`tests/pjbg.matnote.test.mjs`（20 项：位置/4 行/标红/格式继承/幂等/兜底/无表不改）。
   - ⑩ **表8-2「超标原因分析」按检测项目自动填写**（用户 2026-10-21，`fillOverLimitCause`）：
     报告 8.2「不符合岗位/工种超标原因分析」章节若有表8-2（表头含「检测项目」+「超标原因分析」），逐行看检测项目：
     · 含「噪声」→ 4 行模板；含「高温」→ 6 行模板（`PJBG_OVER_LIMIT_TEXTS.noise/heat`）；
     · 按危害因素库「系统名称」匹配后，物化性质 =「粉尘」或「粉尘、毒物」→ 粉尘 6 行模板（`dust`）；
     · 物化性质除「粉尘、毒物」外含「毒物」→ 毒物 5 行模板（`tox`）；一格里多因素按 噪声→高温→粉尘→毒物 顺序拼接并去重。
     · **只填空 / 占位（`-`/`—`/`/`/`无`）**的单元格，已有内容一律不覆盖（保护人工填写的分析）。
     · 写单元格用 `setCellLines`：沿用该格首段的 `pPr` 与首个 run 的 `rPr`，多行用 `<w:br/>` 分行。
     · 实测：0959（7 行，6 行噪声）填 6 行；1009 填 1 行噪声；整链路 XML 良构。
     · 专项测试：`tests/pjbg.overlimit.test.mjs`（20 项）。
   - ⑪ **1.1 / 1.2 章节的列表项改成 Word 自动编号**（用户 2026-10-21，`autoNumberItemLists`）：
     原来「一个段落 + `<w:br/>` 软换行」里**文字写死**的「(1)(2)(3)…」→ 每条拆成独立段落 + `<w:numPr>`：
     · 段落格式逐项沿用原段落（`spacing line=490 exact` / `ind firstLine=420` / `jc both` / 字体 `Times New Roman+仿宋_GB2312` `sz28`）→ 视觉不变；
     · 编号格式「(N)」、**`w:suff=nothing`**（编号后不加空格/制表符），每个原段落（=一个列表）一个独立 numId；
       ⚠ 多个 numId 共用一个 abstractNum 时 Word 默认**接着上一个 numId 往下编**，故每个 `w:num` 必须带
       `<w:lvlOverride w:ilvl="0"><w:startOverride w:val="1"/></w:lvlOverride>` 才真正各自从 1 开始（1.2.1/1.2.2/1.2.3 均重新编号）；
     · 编号定义写入 **`word/numbering.xml`**（平台模板原本没有该部件）→ 同时补 `[Content_Types].xml` override 与
       `word/_rels/document.xml.rels` 的 numbering 关系；`repackDocxFast` 新增第 3 参 `extras` 支持新增/替换部件；
     · 范围：仅 1.1 / 1.2 章节（遇 1.3 结束），**表格内**段落不动；`<w:br/>` 写在 `<w:t>` 内的非标准写法保守跳过；
     · 在 ⑥ 之后执行（⑥ 先按文本删条目并重排文字序号，这里再把剩余条目换成自动编号）；模板已有 numbering.xml 时整步跳过（不冒险合并）。
     · 实测 0959：4 个列表 / 38 项（numId 90~93）；1121：4 个列表 / 44 项；包内 32 条目、其余 28 条目逐字节不变、XML 良构、无页面错误。
     · 专项测试：`tests/pjbg.autonum.test.mjs`（34 项，含 0959 真实样例 + patchPjbgDocx 端到端三部件校验）。
   - ⑫ **表8-1「检测结果与评价结论」的评价结论 / 补救措施自动判定**（用户 2026-10-21，`fillEvalConclusions`）：
     · 检测结果「符合」→ 评价结论「符合」；
     · 检测结果「不符合」时按检测项目分流：
       - **噪声**：表3-6 有「听力防护」→ 补救措施填「防噪耳塞」（取该行「类别」值，缺省「防噪耳塞」）；
         再取「防护性能参数」里的**标称降噪值 X**，`85 + X > 该车间/岗位/点位的 LEX` → 「基本符合」，否则「不符合」；
       - **高温**：评价结论「不符合」；补救措施 = 表3-5 里**同车间**、**类型含「降温」**（`HEAT_FACILITY_TYPE='降温'`，
         用户 2026-10-21 要求「降温的都算」→「通风降温」「防暑降温」都录；「吸风排毒」「通风换气」「防尘」不录）
         且「设置地点或岗位」能模糊匹配该岗位/点位的设施**名称**（多个用「、」）；
       - 其它项目：评价结论「不符合」（补救措施不动）。
     · 数据来源：噪声 LEX 取**表7-3**「LEX,8h / LEX,W」按「车间+岗位+点位」建 Map（一行塞多点位时逐行登记、共用该行 LEX；
       点位查不到时退回同岗位最大值）；表3-5/表3-6 列名用 `resolveColNames`（两行表头 + gridSpan 占槽）解析。
     · ⚠ 表头文字常被拆到多个 run（如「评价」+「结论」）→ **不能用 `tbl.indexOf('评价结论')` 预筛**，
       必须按单元格文本（`cellText` 跨 run 合并）识别表，再按位置回写（`setRowCellAt`，避免 replace 命中同内容单元格）。
     · 实测：0959 → 42 行判定（36 符合 / 5 基本符合 / 1 不符合）；1121 → 81 行（80 符合 / 1 基本符合）。
       0959「去毛刺2」LEX 93.8 > 85+8.5=93.5 → 不符合，其余噪声不符合行 → 基本符合。
     · 专项测试：`tests/pjbg.eval.test.mjs`（29 项：含高温「降温」类型过滤/诱饵用例、幂等、0959 真实样例）。
   - ⑬ **表格纵向压缩：总宽不变、重排列宽**（用户 2026-10-21，`optimizeTableLayout`）：
     · 前提（用户明确）：**行高固定最小值 0.8cm**（`w:trHeight w:val="454"`）、**行距固定 16 磅**
       （`w:line="320" w:lineRule="exact"`）→ 这两项**一律不动**；缩短总长度只能靠**重新分配列宽**。
     · 做法：① 表内单元格段落 `<w:snapToGrid/>` → `w:val="0"`（否则 16 磅固定行距会被 linePitch=312 的
       文档网格撑成整倍数）；② **列宽只做「保守重分配」**：按各列「最长单元格文本」算单行理想宽度，
       只把「有富余的列」（原宽 > 单行理想宽度）的宽度挪给「缺宽的列」，且**任何列都不低于 min(原宽, 单行理想宽度)**
       → 保证「原本单行的单元格不会变成 2 行」；每次挪动按「折行阈值」（某列把某格从 k 行降到 k-1 行所需的宽度）
       贪心挑选，只有 (总高度, 总折行数) 下降才接受。
     · ⚠ `tblGrid` 只是**相对比例**：`tblW` 为 pct 时要按「正文宽度 × pct」换算出真实宽度再估行数，
       否则会低估换行（表4-1 的 grid 和 14791 ≈ 1.58 倍页宽）。
     · ⚠ 安全阀：估算没变矮（且折行数没减少）就**不动这张表**。
     · 实测 0959：12 张表重排、估算缩短 ~25cm，**「原本单行 → 现在 2 行」的单元格 0 个**（4378 个里），
       每张表 grid 总宽逐表不变、trHeight 594/594、`line=320 exact` 4068/4068 不变、XML 良构。
     · 注意：第 7 章表7-1/7-3 这类「每列最长内容都超过当前列宽」的表**没有富余可挪** → 保持原样
       （要再压只能让部分单元格折成 2 行，与「不把单行挤成两行」冲突）。
     · 专项测试：`tests/pjbg.tablefit.test.mjs`（22 项：总宽守恒 / 长列变宽 / 短列下限 / 40% 上限 / 行高行距不动 /
       安全阀 / 真实 0959）。
   - ⑭ **全文统一字体「仿宋_GB2312」**（用户 2026-11-09）：**①~⑬ 全部跑完之后**的最后一步，把整篇报告改成仿宋_GB2312。
     · **范围：`word/document.xml`（正文 / 表格 / 标题 / 段落标记）+ `word/numbering.xml`（1.1/1.2 自动编号的编号字体，用户 2026-11-09 追加）**；**页眉页脚、`styles.xml` 一律不动**（用户明确「页眉页脚不用管」）；放在重打包之前，保证 ⑤⑨⑪⑫ 等后处理**新建/改写**的段落也统一。
     · `forceFontFangSong(xml)` 纯函数：把每个 `<w:rPr>` 的 `<w:rFonts>` 四个槽（`w:ascii`/`w:hAnsi`/`w:eastAsia`/`w:cs`）统一成 `仿宋_GB2312`，并删掉会覆盖显式字体的主题字体属性（`asciiTheme`/`hAnsiTheme`/`eastAsiaTheme`/`cstheme`）；`w:hint` 等其它属性保留。没有 `rFonts` 的 `rPr` 补一个（`rStyle` 之后、其余之前，符合 OOXML 子元素顺序）；连 `<w:rPr>` 都没有的 `<w:r>` 也补一个，否则会继承样式默认字体出现「漏网」；自闭合 `<w:rPr/>` 同样展开。
     · **只动字体名**：字号 `sz` / 加粗 `b` / 颜色 `color` / 行距 / 缩进 / `hint` 一律原样保留（⑦⑨ 的标红、⑪ 的字号不受影响）。
     · 本步单独 `try/catch` 兜底：字体处理抛错只跳过本步，①~⑬ 结果照常出报告；正常执行会把改动计入 `changed` 触发重打包。
     · ⑭ **自动编号字体**（用户 2026-11-09 追加「1.1/1.2 自动编号也改为仿宋GB2312」）：编号 `(1)(2)…` 的字体由 `word/numbering.xml` 的 `<w:lvl><w:rPr><w:rFonts>` 决定，**不在 `document.xml` 里**，故 ⑭ 除正文外还要统一该部件。两种来源都覆盖：⑪ 本次新建的 `numbering.xml` 在 `numParts` 里 → 直接改它的 `text` 随重打包替换；模板自带 `numbering.xml`（⑪ 整步跳过）→ 用 `readZipEntryText` 读出改好后作为 `extras` 部件交给 `repackDocxFast` / JSZip 回退。**两个部件都统一**，编号字号 `sz28` / `lvlText` / `numId` 等结构不动。
     · ⚠ 文本框（`w:txbxContent`）里会**嵌套 `<w:r>`**，补 `rPr` 时若用普通惰性正则会把外层 run 截到内层 `</w:r>` 破坏结构；第二次 replace 用负向前瞻 `(?:(?!<w:r\b)[\s\S])*?` 让外层 run 跳过、内层 run 单独匹配处理。
     · 性能：7MB `document.xml` / 6 万个 run 实测约 **240ms**（两次全文正则，不走 DOMParser）。
     · 专项测试：`tests/pjbg.font.test.mjs`（**94 项**：纯函数各形态 / 主题字体 / rStyle 顺序 / 幂等 / 文本框嵌套 / numbering.xml 编号 rPr / 端到端快速重打包 + JSZip 回退两条路径 / ⑪ 新建 + 模板自带 numbering.xml 两种场景 / 页眉页脚·styles.xml 逐字节不变 / 大文档性能）。
   - ⑥ 纯 XML 夹具测试：`tests/pjbg.conddel.test.mjs`（**91 项**，含「多行段落行级删除」「长句分句裁剪」两条真实形态用例，无需真实报告）。改后处理链路回归：`report.smoke`、`pjbg.note.test`（56）、`pjbg.note1009.test`（18）、`pjbg.conddel.test`（91）、`pjbg.matnote.test`（23）、`pjbg.overlimit.test`（20）、`pjbg.repack.test`（14）、`pjbg.quietpoint.test`（22）、`pjbg.contactcount.test`（23）、`pjbg.ppe.test`（18）、`pjbg.autonum.test`（35）、`pjbg.eval.test`（29）、`pjbg.tablefit.test`（22）、`pjbg.font.test`（94）、`pjbg.silica.test`（28）。
   - ⑫ **导出耗时优化（2026-10-21，实测 0959：patchPjbgDocx 1286ms → 约 700ms）**：
     · **快速重打包 `repackDocxFast`（最大头，584ms → 约 255ms）**：不再用 `zip.generateAsync`（它会把 31 个条目
       连 1.7MB 图片一起重新 DEFLATE），改为按 ZIP 结构重建 —— 其余条目**原始压缩字节直接拷贝**（保留
       method/crc/大小/时间戳/外部属性），只对 `document.xml` 用原生 `CompressionStream('deflate-raw')` 压缩
       （6.4MB→145ms）+ 自实现 CRC32。**任何异常（无 CompressionStream / ZIP64 / 结构不认识）返回 null →
       自动回退 JSZip**，行为与以前一致。注意 `buf` 可能是 ArrayBuffer 或 Buffer，且 vm 沙箱里
       `instanceof ArrayBuffer` 跨 realm 恒 false → 用 `Object.prototype.toString` 判断。
     · **③ 正文措辞定位字**：`TEXT_FIX_NEEDLES` 由 `['粉','害']`（候选 152 段）改为 `['限','价']`（候选 45 段），
       68ms → 55ms；启动期自检仍会校验「每条 from 至少含一个定位字」。
     · **⑨ 表3-3 定位**：原来 `eachParagraph` 全篇扫 4767 段，改为按「表3-3」`indexOf` 定位再向两侧扩到段落边界，
       21ms → 8ms。
     · **B4 `tablesOf` 引用级缓存**：同一步里连续查多张表（表3-1/表4-1/表8-1）只扫一次；
       按「同一个 xml 字符串引用」缓存（字符串不可变，步骤间 xml 变了自然失效）。
     · 剩余热点（2026-10-21）：读 document.xml 141ms、③55ms、⑤55ms、①33ms、⑧33ms、⑥27ms。
   - ⑪ **整条链路性能优化（2026-10-18）**——改动集中在「重复劳动」上，输出结果**逐字节不变**：
     1. **噪声表只解析一次**：②⑤⑥ 原来各自调一个 `noise*FromBuf(buf)`，每次都 `JSZip.loadAsync` 解压整份 docx + `DOMParser` 解析全文，**同一报告被完整解析 3 次**。现在 upload.js 提供 `noiseInfoFromXml(xml)` / `noiseInfoFromBuf(buf)`（带记忆）/ `getCachedNoiseInfo(buf)`，`patchPjbgDocx` 只算一次并复用给三步；且**优先复用 `patchPjbgDocx` 已解压出的 xml**，连解压都省掉。若用户先打开过「噪声数据结果」页签，`loadNoiseResult` 会顺手把结果写进缓存 → 导出时**零额外解析**。
     2. **扫表前先做单字预筛**：`readBasicInfoTable`（在册职工人数/接触职业病危害人数）、`findTableByHead`（新增可选第 3 参 `needChars`）、`collectConfirmColTexts`、`fixNoteParagraph`、`collectHazardMarks` 原先会遍历**全文每张表的每个单元格**，现在先用单字（`册`/`触`/`数`/`论`/`职`/`临`/`备`）跳过无关表。单字预筛是安全的——汉字即使被拆到多个 `<w:t>`，该字仍原样出现在原始 XML 里（与 `mapParasContaining` 的 needles 约定同源）。
     3. **`collectHazardMarks` 不再 `mapTables`**：原来用 `xml.replace` 全量重建一个 6MB 字符串却**丢弃返回值**（只读不改），改为 `tablesOf` 只读遍历。
     4. **`readZipEntryText` 用原生 `TextDecoder`** 替代 JSZip 自带的 JS 版 UTF-8 解码器（`typeof TextDecoder` 判空回退，Node 的 vm 沙箱里可能没有）。
     5. **不做的事**：`generateAsync` 的 DEFLATE 级别**保持默认 6**。实测 level 4 只省 ~46ms（9%）但体积 +2%，性价比不足。JSZip 对未改动条目会复用原压缩字节（图片不会被重压），所以重打包耗时几乎全在 `document.xml`（解压后 6MB+）的 deflate 上，属必要成本。
     · 实测（真实报告 `pjbg.docx` 1.88MB / document.xml 6.05MB）：6 步后处理 **352ms → 237ms（-33%）**；浏览器端另省掉 2 次整份解析（每次解压 ~180ms + DOMParser 数百 ms）。
     · 专项测试：`tests/pjbg.noisereuse.test.mjs`（**22 项**：只解析一次、缓存命中零解析、老接口退化、解析失败语义不变）+ `tests/pjbg.noiseapi.smoke.mjs`（**11 项**，Playwright：真实 DOMParser 下的分组/「/」拆分/文本格式/缓存只读/无表返回 ok=false）。
     · 基准脚本：`tests/_bench_pjbg.mjs`（端到端）。
   - ⑫ **大表性能（2026-10-29）**——「导入几千行后导入慢、滚动卡、编辑卡」，按阶段逐项消除，**计算结果逐列不变**：
     1. **导入解析**：`resolveHazardRec` 原来每行对 604 条危害因素库做 2~3 次 `find/filter`，每次都要跑 `normHazardKey` 的 5 个正则 —— 3000 行实测 **9.8 秒（占导入 98%，页面假死）**。改为 `buildHazardIndex()` 预建 `byRec / byName` 表 + 同「检测项目+粉尘性质」结果记忆化（库可能被编辑，索引**只在一次导入内复用**，不做模块级缓存）；`normHazardKey` 改「无特殊字符快路径 + 单次 replace 查表」。→ **11.7ms**。
     2. **导入主循环**：`HEADERS[colIdx(c)]` 原在每行每列重复 `indexOf`（20 万次），改为循环外一次算好 `headerAt`；空行判断由 `r.some(回调)` 改显式循环；每 600 行 `await yieldToUI()` 让出主线程 + `#import-mask` 进度遮罩（后台标签页 rAF 不触发，用 50ms 定时器兜底）。
     3. **xlsx 解析**（`js/xlsxio.js`）：`parseSheetXml` 的 `Map<"r|c", v>` 改为「行数组 + 列下标」的 `cells` 二维数组，`sheetToArray` 直接按索引取（不再拼字符串键），`unesc` 加「不含 & 直接返回」快路径。3000 行 **545+91ms → 186ms**。（`readWorkbook` 返回的 sheet 不再有 `grid` 字段，改为 `cells`。）
     4. **计算引擎**（`js/logic.js` 的 `computeRows`）：由「每列一个 `map` 数组」（每次重算分配 40+ 个 n 长数组、约 7n 次分组键拼接）改为**两遍循环**——① 只做下填列与「车间|岗位(|点位)」分组聚合（落 Map/Set），② 逐行组装 + 校验；分组键只拼一次复用，`keep()` 覆盖判定内联。3000 行 **100ms → 45ms**，10000 行 **296ms → 148ms**。
     5. **渲染侧**（`js/app.js`）：`updateVisibleCells` 不再每格两次 `querySelector`（改遍历子节点 + 列分类 Set）；`rowVisible` 的筛选条目改缓存（`activeFilterEntries`，改动 `gridFilter` 必须 `invalidateFilterCache()`）；`RENDER_OVERSCAN` 24 → 16。
     6. **点整行不再整窗重建**：点行号原走 `renderWindow()`，3000 行实测一次 **323ms**；改为只切换受影响两行 tr 的 `selected` 类（`paintSelectedRow`）→ **19ms**。
     7. **增量滚动改小步**：`ensureWindow` 的迟滞量原为 `RENDER_OVERSCAN/2`（=8），缓冲被吃掉一半才补齐，一次要整块滑动 17 行；改 `half = 1` 后窗口随可视区小步移动（每次 ≈ 滚过的行数），实测滚动总耗时 5.8s → 4.7s、>50ms 长帧 53 → 25 帧。
     8. **单元格布局隔离**（`css/styles.css`）：`#main-grid tbody td { contain: layout style }`，「删 3 行 + 插 3 行」一轮 **115ms → 72ms**。横向滚动后 A 列仍锁在 43px，sticky 未受影响。
     9. **输入重算防抖自适应**：`scheduleRecompute` 由固定 250ms 改为「≤5000 行 120ms、以上 250ms」——小表反馈更快，上万行不因频繁重算卡顿。
     · **实测方式（重要）**：`tests/_perf_grid.mjs`（真实 Chrome：导入 / 滚动帧耗时 / 编辑延迟 / 点行号 / sticky 校验），`tests/_profile_grid.mjs`（CDP Profiler 热点）。`HEADFUL=1` 可切有头，但**有头窗口被系统节流（rAF 掉到 1fps），数据完全失真**，只能在 headless 下取相对值；headless 用软件光栅化，「绘制」耗时被放大，绝对值偏悲观。
     · **⚠ 滚动剩余的“一顿一顿”已定量定位，别再重复试这些**：用 `PerformanceObserver('long-animation-frame')` 拆帧，卡顿帧 137ms 中脚本只占 21ms，样式重算+布局 ~99ms、绘制 ~120ms。对照实验**全部无效**：① 行节点复用（复用与删+插同为 170ms/轮）② 调缓冲（overscan 6/4/8/16/24 + 迟滞 1/2/8）③ 表格固定总宽/去 `max-content` ④ 去 sticky（表头或全部）⑤ 去边框/去背景 ⑥ `border-collapse` ⑦ 每行改 `display:flex`（噪声内，无稳定收益）。唯一有效的是减少**参与重排的单元格数**（隐藏 26 列后样式布局减半；`contain:layout style` 降 36%）。即成本 ∝ 渲染行数 × 61 列，是 `table` 整表重排的固有开销。
     · 要再上一个量级，只剩**横向虚拟化**（只渲染视口内列 + 前后占位 `td`，表头用 `colspan` 同步）或**彻底改为 div 网格**。两者都会触碰 `td[data-r]/[data-c]` 契约（选区/粘贴/列宽拖动/`findTd`/`ui.smoke.mjs` 断言全依赖列在 DOM 中），属结构性改造，**必须先补齐交互回归**再动。
     · 已确认为真问题并修掉的：点行号整窗重建（3000 行 **386ms → 20ms**）、导入解析（**9.8s → 12ms**）、xlsx 解析（**636 → 190ms**）、`computeRows`（3000 行 **100 → 45ms**）。
     10. **对照 2.0 版（`G:/AtomCode/sampling-plan-v2`）后补的一处**：`ensureWindow` 里原来每帧都调
         `updateSelectionClasses()`，它看到 `selDomGen` 变化就走 `fullScanSel` → 整窗（62 行 × 61 格 ≈ 3800 次
         `classList.toggle`），等于每帧把整表样式标记为失效。2.0 的 `src/ui/grid/grid.ts:578` 明确注释这是滚动卡顿主因，
         其做法是「只给本次新增的行补类（`paintRowSelection`）+ 把 `lastSelState` 同步成当前状态」。
         已按此移植：滚动时的 JS 采样里 `fullScanSel` 消失，脚本占比 15% → 5%。
     · **2.0 对照结论（别再重复找）**：2.0 的主表 `grid.ts` 与 1.0 **同源同构**（table + 字符串自绘 + overscan 虚拟滚动 +
       单布防编辑框），它并没有横向虚拟化或 div 网格；除上面这条外，其余差异要么 1.0 已有（筛选时整窗重绘、
       前缀和按可见位置），要么与滚动性能无关（空行隐藏默认值、分组标签居中）。
       ⚠ 2.0 的 `RENDER_OVERSCAN = 8`（`tokens.ts`）**不要照抄**：在 1.0（ROW_H 30、900px 视口）实测中位 33ms、
       >50ms 卡顿帧 49~56/150，明显差于 16（中位 17ms、26~29/150）——缓冲太小会每帧触发补行。
     · ⚠ **不变量**：`computeRows` 的逐列结果以 `node tests/_diff_logic.mjs 5000`（拿 `git HEAD` 版 `logic.js` 与新版本比对）**0 差异**为准；改计算逻辑或导入链路后，连同 `tests/_bench_import.mjs` / `tests/_bench_xlsx.mjs`（含往返一致性断言）一起跑。
     · 剩余可动的小项（未做）：滚动帧里的 `syncArmPosition()` 会强制读取几何（强制同步布局），以及 `refreshStatus()` 每次整窗重建都跑一遍 `countErrors`。

## 已知注意事项

- **Token/凭据安全**：GitHub fine-grained PAT 与平台密码仅存本机浏览器（localStorage/sessionStorage），**严禁写入仓库或内置到代码**；公开仓库勿存放企业敏感调查数据。
- **上传报「检测项目不存在」先怀疑平台校验口径，不要先改写法**：`import331` 不认「矽尘 50%~80%」「矽尘 >80%」两档（四种写法 + 总尘/呼尘实测全被拒，整批原子失败），但平台字典 `GET /api/occupationalHazard`（517 条）里 FC0057/FC0058 都在且状态正常，`siteHazard/add` 也认 —— 是平台导入校验源与主数据不一致，属平台侧 bug（详见 `平台接口文档.md` 导入口径段末）。`import331` 为**追加**语义，失败不写、成功追加，重试前先按 `hazardId` 删干净。

- 平台接口为真实生产系统，上传/成员同步等写操作会影响真实数据，改动接口契约前先核对（请求体数组/对象格式易踩坑：成员新增传对象、成员删除传裸数字数组、上传用 FormData 且 query/body/请求头三处联动）。
- `data/library.json`、`data/records.json` 由应用自动写回，仓库中保持提交以利备份；`.gitignore` 已排除原版 Excel 模板（含调查数据）。
- `data/records.json` 目前仍是旧版「整表记录」格式（元素含 `rows`），首次访问 `/api/records` 时会自动迁移为索引 + `data/records/<id>.json`；迁移是幂等的，不要手工去改。
- **只有修改参考库**才会触发 `scheduleLibrarySync` 防抖写回（约 1.2s，只写一个主端）；**打开页面不再写参考库**。调试或跑测试前后仍建议备份与恢复 `data/library.json`。
- **滚动容器高度别只靠 flex 收缩**（2026-11-18）：主表/调查表/危害因素库都用 `flex:1 + min-height:0` 撑满，个别浏览器（360 极速/兼容、部分老内核）对 flex 子项按剩余高度收缩支持不到位，容器被整表内容撑高 → **横向滚动条掉到页面最下面**。`app.js` 的 `fitActiveScrollWrap()` 按视口实测剩余高度用 `max-height` 兜底钳住（页面 `resize` / `scroll` / 字体就绪 / `ResizeObserver` / 切页签 / 进出全屏时重算；`body.pdf-open` 时跳过），改动布局或新增滚动容器时同步接入，验收用 `tests/layout.hscroll.smoke.mjs`（要求容器底边 = 窗口底部 - 12px）。
- **录入区「接害因素」(D) 的下拉候选只取参考库「识别」列(rec)**（2026-11-18 用户要求）：`rebuildDatalist()` 不再把 `h.name`（系统名称）混进 `#hazard-dl`。原因：D 的值按 rec **逐字**匹配（`logic.js findRec` ↔ `VLOOKUP(接害因素,A:B,2,FALSE)`），候选里混进系统名称会让人选到匹配不上的值（如 `安妥`/`1,3-丁二烯`/`氮氧化物(一氧化氮和二氧化氮)`）→ AN 为空、报「未找到」；系统名称只在下游按 AN 反查时用。回归见 `tests/datalist.rec.smoke.mjs`。
- **浏览器测试会写真实参考库，必须自带还原**（2026-11-18）：危害因素库编辑类用例直接在 `data/library.json` 上改（键入 `XY`/`ZZ`、`Delete` 清空、改「物化性质」），每次提交都会 `persistLibrary()` 落盘。`tests/hazard.edit.smoke.mjs` 现在启动时备份、`process.on("exit")` 写回；**新增同类用例照此办理**，或像 `tests/datalist.rec.smoke.mjs` 那样用 `page.route` 拦掉 `PUT /api/library`。历史上库首两行被这套用例改成 `rec="XY"`（应为「安妥」）与 `rec=""`（应为「2-氨基吡啶」），已修正。
- 测试契约：`tests/ui.smoke.mjs` 依赖 `td[data-r]/td[data-c]`、`td.rowno`、`div.computed-text`、`#grid-status` 文案与 GitHub 配置键名；`tests/xlsxio.test.mjs` 依赖「只导出 W~BI 自动计算区」的行为。改 DOM 结构或导出范围前先看这些断言。
- 纯函数引擎（logic.js）是唯一可被 Node 直接测试的部分，新增计算请优先放这里，不要在 app.js 里再写一份公式。
- 源文件统一 UTF-8；页面迭代频繁，部署后浏览器需 Ctrl+F5 强刷。

## 改动定位速查（按需求）

> 定位以函数名/变量名为主：行号、行数会随改动漂移，不要依赖行号，也不要在文档里累积行号快照。

| 需求 | 主要改动点 |
|---|---|
| 新增/修改一列自动计算 | logic.js 列常量 + `computeRows` 组装 → app.js `ALL_COLS`/`HEADERS`/`COL_W` → 视情况加 `OVERRIDE_COLS`/`MANUAL_COLS` |
| 改公式/校验规则 | logic.js `computeRows`（组级计算、下填、库查找）、`validateRow`、`countErrors` |
| 改主表格交互（选中/编辑/移动/粘贴/清空） | app.js `armCell`/`armReveal`/`commitCurrent`/`moveCur`/`clearRange`、`parseTsvGrid`+粘贴/复制、键盘路由与鼠标处理 |
| 改危害因素库交互（编辑/导航/选区/行操作） | app.js `haz*` 函数族（`hazSetCur`/`hazMoveCur`/`hazArmCell`/`hazArmReveal`/`hazClearRange`/`hazApplySelection`/`hazTd`/`hazardDisplayList`/`hazDisplayPos`（绝对下标→显示位置））+ `hz*` 状态 + `renderHazard`（列结构 `HAZARD_HEADERS`/`HAZARD_KEYS`）；行操作用 `hazardAnchor`/`afterHazardRowsChanged` |
| 改虚拟滚动/列宽/表头样式 | app.js `buildHead`/`cellHtml`/`rowHtml`/`renderWindow`（spacer 必须恒为首末子节点）+ `computeGridWidths` |
| 加/改调查表字段 | survey.js `SURVEY_SHEETS`（列名即键）+ `SURVEY_COL_OPTIONS`（下拉）；联动列用 `headers.indexOf` 定位，**改列名会使联动与旧 Excel 导入静默失效** |
| 改调查表导出/导入 | survey.js `exportAllWorkbook` / `importFromArray`（按工作表名+表头名匹配，兼容列序变化） |
| 改记录保存/读取/同步 | app.js `detectStorageMode`/`loadRecords`/`loadRecordById`/`persistRecord`/`deleteRecordById` + 三端实现（server.mjs、functions/api/records.js、app.js `github*`） |
| 改参考库同步 | app.js `loadLibrary`/`persistLibrary`/`scheduleLibrarySync` |
| 改检评报告后处理（0/1、措辞、注段落、条件删条目） | blf.js `patchPjbgDocx` 内 6 步：`fixHighToxColumn`/`fixNonNoiseHazards`/`fixQuietPointHazards`/`fixNitrogenOxide`/`fixReportText`(+`TEXT_FIXES`)/`fixHazardNote`/`fixNoteAndContactCount`/`fixConditionalDeletions`(+`PJBG_DEL_TARGETS`/`deletePjbgParas`/`collectConfirmColTexts`/`lookupHazardField`)；噪声数据侧 upload.js `buildNoiseSummary`（含 `quietPoints`）/`noiseInfoFromXml`/`noiseInfoFromBuf`/`getCachedNoiseInfo` |
| 改检评报告处理性能 | blf.js `readZipEntryText`/`readBasicInfoTable`/`findTableByHead`(needChars)/`collectHazardMarks`/`collectConfirmColTexts`/`fixNoteParagraph`；upload.js `noiseInfoFromXml`/`noiseInfoFromBuf`/`readDocxDocumentXml`。⚠ 新增「扫全表」逻辑时先加单字预筛 |
| 改通用工具（转义/懒加载/列表兼容） | js/util.js（`window.SamplingUtil`）；业务脚本只引用它，不要在 app/upload/survey/blf 里各写一份 |
| 改登录/验证码/会话 | upload.js `API_BASE`/RSA 实现/`resolveOrgId`/`saveSession` + index.html 登录遮罩与内联隐藏脚本 |
| 改上传流程或平台接口 | upload.js `apiRequest`/`runUploadFlow`/`syncProjectInfo`；代理侧 `functions/api/platform/[[path]].js`（目标 IP、头白名单） |
| 改在职人数/接害人数（企业信息） | upload.js `entInputValues`/`validateEntInputs`/`entPayloadForUpload`/`buildEntInfoPatch`/`applyEntInfoOnUpload`/`clearEntInputsAfterUpload`/`prefillEntInfo` + index.html `#entOnJobNum`/`#entHazardNum`；测试 `tests/entinfo.smoke.mjs` |
| 改「企业基本信息上传」勾选项（调查表上传补全） | upload.js `buildEntBasicPatch`/`entValueBlank`/`entBasicChecked`/`applyEntInfoOnUpload`（第 6 参 extraBuilder，合并成一次 PUT）+ index.html `#chkEntBasicUpload`；勾选状态**随团队配置**一起存（`saveTeamSettings` 的 `entBasicUpload` 字段 → 本地 `xcdc_team_v1_<账号>` 兜底 + Pages 版 `/api/team` 写 KV `team:<账号>`），`applyTeamSettings` 回填，缺省不勾；测试 `tests/entbasic.smoke.mjs` |
| 改团队配置 | upload.js `loadTeamSettings`/`saveTeamSettings`/`loadProjectTeam` + `functions/api/team.js`（KV key、64KB 上限） |
| 改「项目组成员」人员选项框 | upload.js `filterMemberItems`（只过滤）/`filterMemberList`（过滤+开关：有关键字或搜索框聚焦即展开）/`openMemberList`（focus/click 展开全部）/`closeMemberList`/`setMemberEmptyHint` + index.html `.member-head`（标题行：左「项目组成员」右「确认成员」，在搜索框**上方**）/`.member-picker`/`.member-list`（默认 `display:none`，选项框在搜索框**下方**）；测试 `tests/memberpicker.smoke.mjs` |
| 改噪声结果页签的清空/缓存 | upload.js `noiseSummaryHtml`（三块卡片统一模板）/`renderNoiseSummaryEmpty`（**卡片保留、内容清成「（无）」**）/`hideNoiseSummary`（仅未选项目时整块收起）/`clearNoiseDisplay`（清界面：三块空壳 + 表格 + 状态行）/`resetNoiseState`（切项目 / 重新搜索 / 登出，连缓存一起清）+ `loadNoiseResult` 开头与页签点击拦截里各调一次 `clearNoiseDisplay`；测试 `tests/noisereset.smoke.mjs` |
| 改样式/主题 | 主界面 `css/styles.css`（CSS 变量）；登录/上传视图是 index.html 内联 `.xcdc`（老内核兼容写法勿改成 `inset` 简写等新语法） |

## 常见任务速查

- 改了主表/上传功能 → `node --check sampling-plan-app/js/app.js sampling-plan-app/js/upload.js` + 跑对应测试。
- 改了危害因素库编辑 → `node --check sampling-plan-app/js/app.js` + `node tests/hazard.edit.smoke.mjs`（24 项）+ `node tests/hazard.search.smoke.mjs`（11 项）。
- 改了检评报告后处理 → `node --check sampling-plan-app/js/blf.js` + `node tests/pjbg.conddel.test.mjs`（72 项，纯夹具）+ `node tests/pjbg.noisereuse.test.mjs`（22 项，噪声复用）+ `node tests/pjbg.quietpoint.test.mjs`（22 项，低噪点位）+ `node tests/pjbg.contactcount.test.mjs`（23 项，接触人数口径）+ `node tests/pjbg.ppe.test.mjs`（18 项，表3-6 合并）+ `node tests/pjbg.autonum.test.mjs`（35 项，1.1/1.2 自动编号）+ `node tests/pjbg.eval.test.mjs`（29 项，表8-1 评价结论）+ `node tests/pjbg.tablefit.test.mjs`（22 项，表格列宽重排）+ `node tests/pjbg.silica.test.mjs`（28 项，删游离二氧化硅）+（有样例时）`pjbg.note.test` / `pjbg.note1009.test` + `report.smoke`（41 项）。
- 改了计算引擎 → `node --check sampling-plan-app/js/logic.js` + `node tests/engine.test.mjs`（对照原 Excel 缓存）。
- 改了调查表 → `node --check sampling-plan-app/js/survey.js` + 跑 `tests/survey.smoke.mjs` / `tests/survey.edit.mjs`。
- 改了导入导出 → `node tests/xlsxio.test.mjs`（会产出 `tests/out.xlsx`，已被 .gitignore 排除）。
- 改了本地服务 → `node tests/server.test.mjs`。
- 改了 Cloudflare Functions → 本地用 `wrangler pages functions build` 验证语法，或直接依赖工作流部署后测 `https://sampling-plan.pages.dev/api/health`，再跑 `node tests/cloudflare.test.mjs`。
- 需要平台白名单 → 把 Cloudflare 出口 IP（https://www.cloudflare.com/ips/）提供给平台管理员。
