# File Searcher — 项目结构与功能文档

> 最后更新：2026-08-07（v2.15.0 前端 UI 改造：浅蓝主背景 + 深色默认主题互换 + 层次感增强）

## 项目概览

**用途：** 高性能文件关键字检索工具，支持文本文件搜索和 Excel 文件搜索。

**技术栈：**
- **前端：** 原生 HTML + CSS + JavaScript (ES Modules)
- **后端：** Rust (Tauri v2 框架)
- **构建：** Tauri CLI (`npx tauri dev` / `npx tauri build`)
- **打包输出：** NSIS 安装包 (`.exe`) + 便携版 (`.exe`)

**代码规模（v2.2，共约 8646 行）：**

| 语言 | 文件 | 行数 |
|---|---|---|
| Rust | excel_search.rs | 2388 |
| Rust | lib.rs | 2426 |
| Rust | sqlite_index.rs | 1545 |
| Rust | lightweight_xlsx.rs | 407 |
| Rust | main.rs | 22 |
| JavaScript | main.js | 5824 |
| CSS | styles.css | 1773 |
| HTML | index.html | 552 |
| **合计** | | **8646** |

（Rust 占 5632 行，前端 2919 行。v2.0→v2.1 净增约 254 行。）

---

## 目录结构

```
file-searcher/
├── package.json              # Node.js 配置，Tauri CLI 依赖
├── DOCS.md                   # 本文件 - 项目结构文档
├── src/                      # 前端代码
│   ├── index.html            # 主页面（三标签：引导/高级/文本）
│   ├── styles.css            # 样式表（蓝白配色 + 启动动画）
│   └── main.js               # 前端交互逻辑（含引导式提问）
├── src-tauri/                # Rust 后端
│   ├── Cargo.toml            # Rust 依赖声明
│   ├── tauri.conf.json       # Tauri 配置（窗口、安全等）
│   └── src/
│       ├── lib.rs            # 后端入口 + 文本搜索 + Tauri 命令注册
│       ├── excel_search.rs   # Excel 搜索模块（核心，2300+行）
│       ├── sqlite_index.rs   # SQLite 索引管理
│       ├── analyze.rs        # 分析模式（分类统计/对比/相关性/建议引擎）
│       └── lightweight_xlsx.rs # 轻量 xlsx 读取器
└── .github/workflows/
    └── build.yml             # GitHub Actions 自动构建（tag push 触发）
```

---

## 前端 ([src/index.html](src/index.html))

### 模式切换（侧边栏 + 多标签页）

界面为 **左侧导航栏 + 顶部栏 + 多标签页（浏览器风格）** 三层结构：

- **左侧导航栏**（`#sidebar`，v2.11 智慧入口改造后精简为两项）：**智慧入口（模板模式）** 和 **结果中心**
- **顶部栏**（`#topbar`）：全局工具——深色/浅色主题切换、清空全部索引、使用帮助（帮助按钮仍打开智能模式）
- **多标签页**（`#tab-strip`）：点侧边栏自动开新标签；标签栏「＋」下拉新建（只列 智慧入口+结果中心）；「×」关闭（至少保留一个）；同模式可多开，切换不丢状态（`openTab / closeTab / focusTab / renderTabs / captureTabState / restoreTabState`）；标签可拖动排序、双击重命名、拖出成新窗口

**入口设计（v2.11 智慧入口）**：所有功能都从「智慧入口」的 10 张功能卡片进入——点卡片打开**逐步引导界面**（默认 wizard 视图，一问一答收集参数），点「🚀 后台运行」后在**新标签页后台执行**（不跳转、不打断当前页面），结果同时汇总到结果中心。每张卡片也可切到「✍️ 直接编辑模板文字」旧版文本模板。查询/分析/建议/智能/文本 的**功能全部保留**（引导收集完即生成对应模式的后台标签），只是不再有独立侧边栏入口。

1. **智慧入口 / 模板模式** — 10 个功能卡片：相关性分析 / 找相关字段 / 快速分类统计 / 趋势分析 / 建议模式 / 判断是否出现 / 统计出现次数 / 聚合统计 / 普通搜索 / 文本搜索
   - 默认逐步引导（wizard），可切换旧版模板文字（editor）
   - 引导步骤三态视图：list(功能列表) / wizard(引导) / editor(模板文字)，状态随标签存档恢复
2. **结果中心** — 各模式结果自动汇总，勾选多个可合并导出到同一个 Excel（每个结果一个工作表）
3. **查询模式**（入口隐藏，后台标签可用）— 分步骤引导完成搜索：您想做什么（判断/统计/聚合/明细）→ 搜索类型 → 关键字 → 搜索范围 → 确认
4. **分析模式（医院财务）**（入口隐藏，后台标签可用）— 见下方"分析模式"一节
5. **智能助手**（帮助按钮打开）— 用大白话提问，自动生成操作建议并可一键自动执行
6. **文本搜索模式**（入口隐藏，后台标签可用）— 搜索普通文本文件中的关键字

### 核心 UI 组件

| ID | 用途 |
|---|---|
| `#input-keyword` | 文本搜索关键字 |
| `#input-root` | 文本搜索目录 |
| `#results-list` | 文本搜索结果 |
| `#excel-dir-list` | Excel 目录列表（可动态增删） |
| `#input-excel-keyword` | Excel 搜索关键字 |
| `#input-assoc-cols` | 关联匹配列名 |
| `#input-source-file` | 批量搜索源文件 |
| `#excel-results-list` | Excel 搜索结果 |
| `#status-text` | 状态栏文字 |

---

## 前端逻辑 ([src/main.js](src/main.js))

### 关键函数

| 函数 | 说明 |
|---|---|
| `openTab(mode)` | 打开一个标签（已开则聚焦） |
| `closeTab(mode)` | 关闭标签（至少保留一个，关闭当前标签时激活相邻标签） |
| `focusTab(mode)` | 聚焦标签并切换对应面板 |
| `renderTabs()` | 重建标签栏 DOM |
| `applyTheme(dark)` | 深色/浅色主题切换（localStorage 记住选择） |
| `getExcelDirs()` | 从 DOM 中收集所有 Excel 搜索目录 |
| `addExcelDirInput(value)` | 动态添加一行目录输入（含浏览+删除按钮） |
| `startSearch()` | 调用 `invoke('search_files')` 执行文本搜索 |
| `startExcelSearch()` | 调用 `invoke('search_excel')` 执行 Excel 搜索 |
| `startBatchSearch()` | 调用 `invoke('batch_search_excel')` 执行批量搜索 |
| `renderExcelResults(data)` | 渲染 Excel 搜索结果（精确+关联+统计） |
| `renderBatchResults(data)` | 渲染批量搜索结果（按关键字分组） |
| `buildExcelTable(results)` | 构建 Excel 数据表格 HTML |
| `exportToExcel(data)` | 调用 `invoke('export_excel')` 导出到 Excel |
| `exportToWord(data)` | 调用 `invoke('export_word')` 导出到 Word |

### 事件监听

前端通过 `listen()` 监听后端发送的实时事件：
- `search-progress` — 文本搜索进度
- `search-complete` — 文本搜索完成统计
- `excel-progress` — Excel 搜索进度（含阶段描述）
- `excel-complete` — Excel 搜索完成统计

### Tauri API 调用方式

```javascript
// 调用后端命令
const { invoke } = window.__TAURI__.core;
const result = await invoke('search_excel', { config: {...} });

// 监听后端事件
const { listen } = window.__TAURI__.event;
await listen('excel-progress', (event) => { ... });

// 系统对话框
await invoke('plugin:dialog|open', { options: { directory: true } });
await invoke('plugin:dialog|save', { options: { ... } });
```

### 多标签多实例（v2.9 新增）

**目标**：同一模式可以开多个标签（例如同时开两个「引导搜索」），每个标签独立保存表单与结果，互不污染。

**实现方式（前端，最简单方案）**：

- 面板 DOM 是单实例的；每个标签 = `{ id, mode, state }`
- 切换标签时：`captureTabState(prev)` 把当前标签的**表单控件值 + 结果盒子节点**整体存档（结果用 `DocumentFragment` 搬走，保留事件绑定），再 `restoreTabState(next)` 读档目标标签
- 引导模式状态 = `guide.step + guide.answers`，直接深拷贝存档
- 同模式多开时标签标题加序号：`引导模式` / `引导模式 (2)`
- **标签重命名**：点标签文字 → 变成输入框（回车/失焦保存、Esc 取消、清空恢复默认）；自定义标题存 `tab.title`，不参与序号计算
- 侧边栏 / 助手「自动执行」仍走 `openTab()`（已开同模式就聚焦，保持原行为）；标签栏「＋」菜单走 `createTab()`（总是新建，可同模式多开）；菜单用 `#tab-add-wrap` 定位到「＋」按钮旁边

**异步结果归属（关键）**：

- 发起操作时给结果盒子盖 `dataset.opOwner = 当前标签 id`
- 完成时调用 `stashBackgroundResult(box, renderFn, writtenIds)`：
  - 发起标签还在前台 → 返回 `false`，调用方正常渲染
  - 发起标签已切走 → 把 `renderFn` 寄放到该标签的 `state.pending`（数组，支持多条排队，如 对比结果+列名建议），返回 `true`；切回该标签时由 `restoreTabState` 自动重放
  - 发起标签已关闭 → 丢弃结果，不污染当前前台
- 引导模式用独立归属逻辑（`guide._ownerTab` + `applyResult`），结果直接写进发起标签的 `state.guide`，切回时恢复
- 已接入归属机制的异步操作：文本搜索、Excel 搜索、批量搜索、分类统计、双目录对比（含列名对应建议）、相关性（两列/目标列）、建议模式

**并发安全（Rust 后端）**：

- SQLite 已启用 WAL + `busy_timeout(5s)`，读（查索引）与写（建/增量索引）并发安全
- 唯一真实风险：两个标签同时触发**同一索引库的首次构建**时，第二个写入会在超时后失败
- 处理：`lib.rs` 新增进程级 `INDEX_MUTEX`，`locked_build_index` / `locked_update_index` 把所有「建索引/更新索引」串行化（最小范围加锁，读取不阻塞）

---

## 标签拖出成新窗口 / 并入主窗口（v2.10 新增）

**目标**：像 Chrome 浏览器一样，按住标签向上拖出标签栏顶部 30px 以上，松手即可把该标签"拉"成一个独立窗口；新窗口顶部有「🧲 并入主窗口」按钮，可随时放回主窗口。

**交互链路（前端 src/main.js）**：

- 拖拽判定：shouldDetachTab(y, tabBarTop, threshold) 纯函数，鼠标 y 高出标签栏顶部超过 30px 即进入"拖出预备"，幽灵标签变红色并提示"松开鼠标 → 拖出为新窗口"；回到标签栏内自动恢复排序让位
- 松手落定：finishTabDrag 走 detachTabToNewWindow(tabId) → serializeTabStateForDetach(tab) 生成轻量 payload → invoke("create_detached_window", ...) → 成功后 removeTabAfterDetach 从主窗口移除该标签（若移空自动补默认查询标签）
- 新窗口初始化：前端启动时 initDetachedWindow() 判断当前窗口 label：主窗口（main）注册 setupMergeListener；分离窗口（detached-*）调用 claim_detached_payload 认领自己的标签数据 → restoreDetachedTab 恢复成标签页 → showDetachToolbar 显示并入工具条
- 并入回执：分离窗口点「🧲 并入主窗口」→ emit merge-tab-request → 主窗口 createTab + 恢复表单 + renderTabs → emit merge-tab-accepted/rejected → 分离窗口据此自动关闭或恢复按钮

**轻量迁移策略（重要设计决策）**：

- 拖出时只迁移"标签身份"：模式、自定义标题、问答步骤与表单答案（剔除 _results）、面板表单控件值
- 不迁移搜索结果（_results 可能几十万行）：整包序列化（JSON.stringify + IPC 传输 + 新窗口重新渲染）会把主窗口和新窗口都卡成空白
- 新窗口恢复后状态栏提示"表单已迁移，结果请重新执行"；结果本身在主窗口被移除标签后丢弃
- 好处：拖出瞬间零卡顿、payload 恒定极小、新窗口秒开

**Rust 后端（src-tauri/src/lib.rs）**：

- DetachedTabStore(Mutex<HashMap<label, serde_json::Value>>)：托管在 setup，暂存待认领的标签数据
- create_detached_window(label, x, y, width, height, payload)：先存数据，再用 WebviewWindowBuilder 建窗（强制 .devtools(true) 便于排查），位置与主窗口错开 60px
- claim_detached_payload(label)：新窗口启动后按 label 取走数据（取走即删，避免重复）

**权限（capabilities，关键坑）**：

- src-tauri/capabilities/default.json 的 windows 原为 ["main"]——分离窗口（label 是 detached-*）不匹配任何 capability，event.emit / event.listen / window.close 全部被拒
- 修复：windows 改为 ["main", "detached-*"]，并显式加 core:window:allow-close（core:default 不含关闭窗口权限）

---

## 错误经历与修改过程（v2.10 拖出窗口功能）

> 记录真实踩坑过程，供后续维护者快速定位同类问题。

### 坑1：分离窗口"白屏 / 无反应"（第一版提交后用户反馈）

- 现象：往上拖标签确实弹出新窗口（标题"分离标签"），但内容空白，DevTools 也打不开
- 排查：静态分析找不到渲染 bug → 用 WebView2 CDP 远程调试（WEBVIEW2_ADDITIONAL_BROWSER_ARGUMENTS=--remote-debugging-port=9222）直接读取分离窗口 DOM：侧边栏/标签栏/内容全部正常渲染，5000 条真实规模结果也不卡。说明分离窗口本身没问题，问题在权限
- 根因：capabilities 只授权主窗口；分离窗口调用 event.emit 报 event.emit not allowed、调用 window.close 报 window.close not allowed。权限错误被代码里空的 catch 吞掉，UI 无任何提示 → 看起来像"白屏无反应"
- 修复：capabilities 加 "detached-*" 通配 + core:window:allow-close；顺带把 setupMergeListener 的 ack 里吞错误的 catch (_) {} 改为有日志
- 附加改进：分离窗口顶部工具条直接显示 JS 错误文本（window.addEventListener("error") + showErr），DevTools 打不开也能看到错误

### 坑2：合并后标签标题不刷新

- 现象：并入主窗口后，标签显示默认名"查询模式 (2)"，自定义标题"调试分离窗口-真实规模"没显示
- 根因：createTab 内部 focusTab 先渲染了标签栏，随后才 tab.title = p.title，没有再 renderTabs()
- 修复：设置 title 后补一次 renderTabs()

### 坑3：分离窗口不自动关闭

- 现象：主窗口确认并入成功（状态栏"✅"）后，分离窗口仍开着、按钮保持 disabled
- 根因：window.close 无权限（同坑1），且 showDetachToolbar 未被 await，回执监听注册可能滞后
- 修复：capabilities 加 core:window:allow-close；initDetachedWindow 里 await showDetachToolbar(...)

### 坑4：拖出真实标签仍卡成空白（v2.10 简化重构的动因）

- 现象：用户真实数据（关键字几百万、搜索结果大）下，拖出后新窗口还是卡成空白
- 分析：第一版把整个标签状态（含结果 DOM 序列化成 HTML、_results 原始数据）打包传输；真实结果可能几十万行 → JSON 序列化卡主窗口、IPC 传输慢、新窗口 template.innerHTML 解析 + 重新渲染全部结果 → 彻底卡死
- 决策（用户建议分两步走）：第一步只做"检测到往上拖 → 弹出新界面，新界面保留原标签的表单信息"，结果不迁移；serializeTabStateForDetach 改为轻量迁移（剔除 _results、不序列化结果盒子），fragToHtml 删除
- 效果：payload 恒定极小，拖出/打开/恢复全部即时完成；结果让用户在新窗口重新执行（搜索有进度提示）
- 后续：第二步可考虑"结果也迁移"（如只迁前 N 条预览 / 惰性分页渲染），届时再评估

### 坑5：同步建窗阻塞 IPC 线程 → 主窗口卡"正在分离"（v2.10 async 修复）

- 现象：轻量表单迁移后，拖出标签仍"卡成空白"——主窗口状态栏停在「🪟 正在把标签分离为新窗口...」，分离窗口能显示出来但命令一直不返回、标签也不从主窗口移除
- 排查：CDP 远程调试模拟拖出 → 主窗口 invoke 永远挂起；Rust 侧日志只有"已存数据"，没有"[分离窗口] 已创建"，说明卡在 WebviewWindowBuilder::build()
- 根因：create_detached_window 是同步命令，在 Tauri IPC/UI 线程执行；WebView2 建窗需要消息循环配合，在 IPC 线程上 build() 会阻塞——窗口其实能显示，但命令不返回，前端 await invoke 永久挂起 → 表现为"卡成空白"
- 修复：命令改 async fn，先同步写入 DetachedTabStore（保证新窗口启动时一定能 claim 到数据），再用 tauri::async_runtime::spawn 把 WebviewWindowBuilder::build() 挪到 Tauri 异步 runtime（非 UI 线程）执行；建窗成功/失败都打日志，命令立即返回 Ok
- 效果（CDP 实测）：拖出 → 主窗口状态变「✅ 已分离为新窗口」，新窗口正常渲染（侧边栏/标签/引导步骤/表单全在）；分离窗口点「🧲 并入主窗口」→ 分离窗口自动关闭、主窗口恢复标签并提示「✅ 已把分离标签并入主窗口」
- 教训：任何 Tauri command 里都不要同步执行 WebviewWindowBuilder::build()（以及其它需要消息循环的窗口操作）；要么 async + spawn，要么用 tauri::async_runtime 执行

### 坑6：双击标签重命名失效（v2.10 pointer capture 干扰 dblclick）

- 现象：双击标签文字不再进入重命名，输入框不出现（v2.10 拖拽相关改动后回归）
- 排查：CDP 模拟真实双击（Input.dispatchMouseEvent 两次 click）→ .tab-rename-input 不出现；单独调用 startRename() 正常，说明是事件收不到而非逻辑坏
- 根因：拖拽的 pointerdown 里 setPointerCapture 会把后续 pointer 事件重定向到 .tab-item，浏览器随后派发的 click/dblclick target 也从 .tab-label 变成 .tab-item（捕获元素）；而 dblclick 监听挂在 .tab-label 上 → 永远收不到
- 修复：dblclick 监听移到 .tab-item（btn）上，先排除 .tab-close 再 startRename
- 效果（CDP 实测）：双击激活标签 → 输入框出现且聚焦；输入新名回车 → 标签标题更新；拖拽功能回归正常（幽灵出现/落定/无 JS 错误）
- 教训：给子元素挂 dblclick 时，若父元素用 setPointerCapture 拖拽，click/dblclick target 会被捕获重定向；监听应挂在捕获元素或做 target 判断



---## 分析模式（医院财务）([src-tauri/src/analyze.rs](src-tauri/src/analyze.rs))

在顶部新增"📊 分析模式"标签页，与高级模式平行，不改动原有布局。三个工具全部复用 SQLite 索引（`cells` 表），首次使用某目录时自动建索引。

### 工具1：快速分类统计（`analyze_category_stats`）

解决"张三医生的病人分几类、每类多少"这类问题：

- 数据目录/文件 + 深度（0=不限）
- 可选筛选：字段=值（如 医生=张三）
- 分类字段（如 病人类别）+ 可选求和字段（逗号分隔多个）

输出每类的行数、占比、各求和字段的合计与数值个数。行按"文件+表+行号"去重。

### 工具2：双目录/文件对比（`analyze_compare_dirs`）

解决"同样的数据两边字段对不上"的问题：

- 仅 A 有 / 仅 B 有的文件（含行数）
- 两边同名文件的：行数差异、仅 A 有/仅 B 有的工作表、仅 A 有/仅 B 有的列名

### 工具2.5：智能列名对应建议（`analyze_column_map`，阶段3）

双目录对比完成后自动运行：对两边"对不上"的列名给出对应建议（置信度 + 依据），
解决"B 的「费用金额」其实等于 A 的「金额」"这类问题。

实现为本地"小模型"引擎：列名归一化（全角→半角、去括号/空白）+ 医院财务同义词词典
（金额/费用、姓名/患者姓名、住院号/病案号、科室/department 等 16 组）+ 中文重叠/编辑距离相似度。
纯规则、无网络依赖、开箱即用；后续可无缝替换为 ONNX 嵌入模型打分。

### 工具3：相关性分析（`analyze_correlation` / `analyze_correlation_target`）

辅助判断"营业额下降跟什么有关"：

- 两列数值的 Pearson 相关系数 r、R²、均值、有效样本数
- 目标列模式：扫描其它字段（默认最多 40 个），按 |r| 排序返回最相关的 15 个

数值解析兼容 `1,200.50`、`￥800`、`1,200元`、`(50)` 负数等中文财务常见格式。

### 工具4：💡 建议模式（`analyze_recommendations`，阶段3）

模拟医院财务分析师：用户输入**想提升的指标**（如 营业额/门诊收入/检查人次）+ 数据范围，
软件自动综合多维度证据给出提升建议：

1. **目标画像**：合计、每行均值、有效数值行、空值率（行级去重）
2. **数值杠杆（精确关系）**：复用 `find_correlated_fields`（与 `analyze_correlation_target`
   共用同一扫描函数，避免重复逻辑）找出 |r|≥0.3 的字段，按方向给出"提高 X 带动目标 /
   控制 X 有利目标"的建议，并附字段均值、空值率、成对样本数
3. **分类洞察（结构关系）**：自动从 科室/病人类别/医生/支付方式/收费项目 等候选里挑一个
   取值 2~100 的分类字段，统计各类的金额贡献占比（前 5）与每行均值偏离（高/低价值类别）
4. **数据质量**：目标列或相关字段空值率过高、成对样本不足 30 时给出注意事项

规则与阈值：强相关 |r|≥0.8 / 中等 ≥0.5 / 弱 ≥0.3；均值偏离按全表均值的 1.3 倍 / 0.7 倍
判定高/低价值类别。输出 `RecommendationResult`（summary + suggestions + related_fields +
category_insights + warnings），前端以"结论卡 + 建议清单 + 证据表 + 分类表"渲染。

> 说明：相关性是**关系线索**而非因果结论；引擎为纯本地算法，无网络/模型依赖，开箱即用。

---

## 智能助手（医院财务）([src/main.js](src/main.js))

顶部"🤖 智能助手"标签页：用户用大白话描述需求（如"统计张三医生的病人分为几类"），前端规则引擎识别意图，生成分步操作建议，可"执行此步"或"⚡ 一键自动执行全部"（自动切换页面、填好字段、触发搜索/分析）。

### 已支持的意图（`ASSISTANT_RULES`）

| 意图 | 触发词示例 | 自动执行内容 |
|---|---|---|
| 快速分类统计 | 分类 / 分几类 / 每类 / 占比 | 分析模式 → 筛选(医生=张三) + 分类字段 + 求和字段 → 开始统计 |
| 判断是否出现 | 是否出现 / 有没有 / 出现过 | 高级模式 → 关键字 + 勾"判断是否出现" → 搜索 |
| 统计出现次数 | 出现多少次 / 次数 | 高级模式 → 勾"统计出现次数" → 搜索 |
| 聚合统计 | 合计 / 汇总 / 求和 / 平均 | 高级模式 → 勾"聚合统计" + 求和/去重字段 → 搜索 |
| 批量搜索 | 批量 / 名单 | 高级模式 → 源文件+范围 → 批量搜索 |
| 双目录对比 | 对比 / 差异 / 对不上 | 分析模式 → A/B 目录 → 开始对比 |
| 相关性分析 | 相关 / 原因 / 下降 / 跟什么 | 分析模式 → 目标列 → 找相关字段 |
| 指标提升建议 | 怎么提升 / 提高 / 增收入 / 建议 | 建议模式 → 填目标指标 → 生成建议 |
| 普通搜索 | 搜索 / 查找 / 记录 / 明细 | 引导/高级模式 → 填关键字 |
| 导出 | 导出 / 保存结果 | 提示在结果区点导出按钮 |
| 索引维护 | 索引 / 重建 / 清空索引 | 高级模式 → 清空索引 |

意图识别为纯前端规则匹配（关键词打分），无网络依赖，开箱即用；可随版本持续扩充规则。

---

## 测试

- 测试记录与用例清单见 [测试记录.md](测试记录.md)
- 后端：`cargo test --release`（analyze 模块含 12 个单元测试，全库 19 passed + 1 ignored）
- 智能助手意图：`node tests/assistant-intents.test.cjs`（40 例）
- 多标签页逻辑：`node tests/multi-tab.test.cjs`（16 例）

---

## Rust 后端 — 入口 ([src-tauri/src/lib.rs](src-tauri/src/lib.rs))

### 注册的 Tauri 命令

| 命令 | 函数 | 说明 |
|---|---|---|
| `search_files` | `search_files()` | 文本文件搜索 |
| `search_excel` | `search_excel()` | Excel 搜索（精确+关联） |
| `batch_search_excel` | `batch_search_excel()` | 批量搜索 |
| `export_excel` | `export_excel()` | 导出到 Excel 文件 |
| `export_word` | `export_word()` | 导出到 Word 文档 |
| `analyze_category_stats` | `analyze_category_stats()` | 快速分类统计（筛选+分组计数+求和） |
| `analyze_compare_dirs` | `analyze_compare_dirs()` | 双目录/文件对比（文件/表/列差异） |
| `analyze_correlation` | `analyze_correlation()` | 两列数值 Pearson 相关系数 |
| `analyze_correlation_target` | `analyze_correlation_target()` | 找与目标列最相关的字段 |
| `analyze_column_map` | `analyze_column_map()` | 智能列名对应建议（同义词+相似度） |
| `analyze_recommendations` | `analyze_recommendations()` | 建议模式：目标指标提升建议（画像+杠杆+分类洞察） |

### 数据结构

```rust
SearchConfig {
    keyword: String,
    root_dir: String,
    use_regex: bool,
    case_sensitive: bool,
    file_extensions: String,   // 逗号分隔
    max_file_size_mb: u64,
    max_results: usize,
    max_depth: usize,
}
```

### 文本搜索流程 (`search_files`)

1. 编译匹配模式（正则/普通/大小写不敏感）→ `Box<dyn Fn(&str) -> bool>`
2. 解析过滤条件（扩展名、深度、大小）
3. 用 `WalkDir` 遍历目录，过滤隐藏目录
4. 对每个文件：扩展名过滤 → 文本检测 → 逐行匹配
5. 每搜一个文件通过 `emit("search-progress")` 发送进度
6. 达到 `max_results` 提前结束

### 文本文件检测 (`is_text_file`)

两步策略：
1. **扩展名白名单**：40+ 种常见文本格式（文档、代码、配置等）
2. **启发式检测**：读前 512 字节，空字节比例 < 1% 视为文本

---

## Rust 后端 — Excel 搜索 ([src-tauri/src/excel_search.rs](src-tauri/src/excel_search.rs))

### 数据结构

| 结构体 | 字段说明 |
|---|---|
| `ExcelFile` | `path`, `filename`, `sheets: Vec<ExcelSheet>` |
| `ExcelSheet` | `sheet_name`, `headers: Vec<String>`, `rows: Vec<HashMap<String,String>>` |
| `ExcelSearchResult` | `path`, `filename`, `sheet_name`, `row_number`, `matched_column`, `matched_value`, `row_data`, `file_size`, `modified` |
| `AssociativeMatchResult` | `primary`, `linked_by`, `linked_value`, `related_records` |
| `ExcelSearchConfig` | `keyword`, `root_dirs: Vec<String>`, `enable_associative`, `associative_columns`, `case_sensitive`, `max_results` |
| `BatchSearchConfig` | `source_file`, `source_sheet`, `cell_range`, `search_dirs: Vec<String>`, 同上 |
| `ExcelSearchStats` | `files_scanned`, `exact_matches`, `associative_matches`, `elapsed_ms` |

### 函数调用链

```
search_excel() 命令
  ├── read_all_excel_files(&config.root_dirs)
  │     ├── WalkDir 遍历多目录收集 Excel 路径
  │     └── par_iter() 并行读取每个文件 → read_excel_file()
  ├── search_exact() 精确匹配 (par_iter, AtomicBool 提前终止)
  └── search_associative() 关联匹配
        ├── search_exact() 找到主记录
        └── 对每个主记录 par_iter 搜索关联记录

batch_search_excel() 命令
  ├── read_cells_from_range() 读取源范围获取关键字列表
  ├── read_all_excel_files() 读取搜索目录
  └── par_iter() 并行搜索每个关键字
```

### 关键实现细节

**智能表头检测 (`detect_header_row`)**
- 医院 Excel 常见：第1行合并标题，第2行才是列名
- 检测：若第1行 > 50% 空单元格或所有非空值相同 → 跳过，用下一行
- 最多检测 5 行

**并行加速（rayon）**
- `read_all_excel_files`: 收集路径（串行）→ `par_iter().for_each()` 并行读取
- `search_exact`: `par_iter()` + `AtomicBool` 跨线程提前终止
- `search_associative`: 主记录并行 → 每条的关联搜索内层 `par_iter()`
- `batch_search_from_range`: `par_iter()` 并行搜索每个关键字

**导出功能**
- `export_to_excel()`: 用 `rust_xlsxwriter` 生成 .xlsx，含摘要+精确匹配+关联分组工作表
- `export_to_word()`: 用 `docx-rs` 生成 .docx，含标题+统计+表格+关联详情

**批量搜索范围解析 (`parse_cell_range`)**
- 解析 A1 格式（如 "C3:D3", "A1:B5"），支持单格和范围
- 列字母 → 数字（A=1, B=2, ..., Z=26, AA=27, ...）

---

## Rust 依赖 ([src-tauri/Cargo.toml](src-tauri/Cargo.toml))

| 包 | 用途 |
|---|---|
| `tauri` 2 | 框架核心 |
| `tauri-plugin-dialog` 2 | 系统对话框（浏览文件夹/文件） |
| `serde` / `serde_json` | 序列化/反序列化（前后端通信） |
| `walkdir` 2 | 递归目录遍历 |
| `regex` 1 | 正则表达式匹配 |
| `calamine` 0.26 | 读取 Excel (.xlsx, .xls, .csv, .ods) |
| `rust_xlsxwriter` 0.80 | 生成 Excel 文件 |
| `docx-rs` 0.4 | 生成 Word 文档 |
| `rayon` 1 | 并行处理 |

---

## 构建与部署

### 本地开发
```bash
npm install           # 安装 Tauri CLI
npx tauri dev         # 开发模式（热重载）
npx tauri build       # 生产构建 → NSIS 安装包 + 便携版 exe
```

### GitHub Actions 自动构建
- 配置文件：[.github/workflows/build.yml](.github/workflows/build.yml)
- 触发条件：推送 tag（`v*`）或手动触发（`workflow_dispatch`）
- 运行环境：`windows-latest`
- 构建产物：
  - `src-tauri/target/release/bundle/nsis/*.exe`（安装包）
  - `src-tauri/target/release/file-searcher.exe`（便携版）
- 上传为 Artifacts，可从 Actions 页面下载

### 版本发布流程
```bash
git tag v1.0.0
git push origin v1.0.0     # 触发 GitHub Actions 自动构建
```

---

## 用户典型使用场景

1. **文本搜索**：在代码目录中搜索包含特定关键字的文件
2. **Excel 精确搜索**：在多个医院 Excel 目录中搜索患者信息
3. **Excel 关联搜索**：搜索"张三"，自动通过"住院号"找到同一患者的其他记录
4. **批量搜索**：从汇总表中读取患者姓名列表，逐一在所有 Excel 中搜索
5. **导出报告**：搜索结果导出为 Excel 或 Word 格式

---

## 注意事项 / 已知问题

- Git 在 Windows 上的 LF/CRLF 警告不是实际内容变化，`git config --global core.autocrlf true` 可解决
- GitHub Actions 首次构建可能较慢（下载 Rust 依赖缓存），通常 5-15 分钟
- 从中国访问 GitHub 可能需配置代理：`git config --global http.proxy http://127.0.0.1:7890`

---

## 条件搜索功能 & "找到但不显示"问题修复记录（2026-07-24）

### 条件搜索（搜索指定列）

Excel 检索面板新增「🎯 搜索指定列」输入框（`#input-search-cols`），支持按列名（`病人姓名,住院号`）、列字母（`A,B,E`）或混合指定，留空则搜索全部列。配置字段 `search_columns` 用 `#[serde(default)]` 保证向后兼容。

- **calamine 路径**：`resolve_search_columns()` 每个工作表单独解析列名/字母，匹配后仍保存整行 `row_data`（显示不受列过滤影响）。
- **DuckDB 路径**：schema 新增 `col_index` 列，搜索时拼接 `AND col_index IN (...)`。列名先查 DB 解析成整数索引再嵌入 SQL（整数无法注入，安全）。

### "找到 11 条但下方不显示"问题

**现象**：搜「朱玉梅」+ 列过滤，状态栏显示找到 11 个，结果区却一片空白。

**根因**：`renderMultiKeywordResults` 把结果插进了 `#excel-results-list` 容器，但**不保证该容器可见**。该容器的 `display` 由 tab 切换控制（[main.js:156](src/main.js#L156) 点 Excel 标签设 `block`，[main.js:168](src/main.js#L168) 点文本标签设 `none`），初始 HTML 值是 `display:none`（[index.html:160](src/index.html#L160)）。

关键点：Excel 标签默认就是激活状态（`active`），用户打开软件看到 Excel 面板后**不会再点那个已激活的标签**。而"把容器设成 `block`"的代码只在"点击 Excel 标签"时才执行。所以：
1. 打开软件 → 容器是 HTML 初始值 `display:none`
2. 用户不点 Excel 标签（已激活）→ 容器一直是 `display:none`
3. 直接搜 → 结果插进容器 → 容器仍 `display:none` → **看不见**

诊断证据：`[DEBUG-渲染后]` 日志显示 `childrenCount: 4`（内容已插入 DOM）但 `display: 'none'`、`height: 0`。

**修复**：在 `renderMultiKeywordResults` 和 `renderBatchResults` 开头强制 `excelResultsList.style.display = 'block'`，让渲染函数自包含地保证容器可见，不依赖用户是否点过标签：

```js
function renderMultiKeywordResults(data) {
  excelResultsList.style.display = 'block';  // 修复：强制可见
  excelResultsList.innerHTML = '';
  ...
}
```

### 反思

1. **渲染函数应自包含可见性保证**：渲染函数不能假设目标容器已经是可见的。凡是由外部状态（tab 切换、初始 HTML）控制显隐的容器，渲染函数自己负责确保可见，否则会出现"数据正确、渲染执行了、但用户看不见"的幽灵 bug。
2. **默认激活的标签是陷阱**：当一个标签默认激活时，用户不会再点它，所以"点击时执行的初始化代码"永远不会跑。容器初始 `display:none` 依赖"用户点标签"来重置，这个假设在默认激活场景下不成立。教训：初始状态不要依赖用户交互来纠正。
3. **"幽灵 bug"的排查思路**：数据正确 + 渲染执行了 + 看不见 → 先查容器的 `display`/`height`/`childrenCount`，而不是怀疑数据或渲染逻辑。诊断日志（打印 `getComputedStyle(el).display` 和 `el.children.length`）是定位这类问题的关键。
4. **显隐状态用 CSS data-属性统一管理，不依赖 JS 点击**：同一根因还导致 Excel 模式下「文件路径/行号/匹配内容/大小」文本表头和「输入关键字开始搜索...」占位符一直露出（`#results-header` 从未被隐藏，`#results-list` 只在点 Excel 标签时才设 none）。最终修复：给 `#results-panel` 加 `data-mode` 属性，用 CSS 规则统一控制三个子元素显隐（[styles.css](src/styles.css) `#results-panel[data-mode="excel"]` 等），JS 只需切换 `data-mode`，初始 HTML 设 `data-mode="excel"`。这样显隐完全由 CSS 声明式管理，不依赖 tab 点击是否执行。

### 顺带修复：DuckDB 列数据错位

`index_single_file` 原用位置式 `INSERT INTO cells VALUES (?1..?9)`，参数顺序 `(..., col_index, file_size, modified)` 与表列顺序 `(..., file_size, modified, col_index)` 不一致，导致列值错位（col_index 值写进 file_size 列等）。不影响显示，但会让 DuckDB 路径列过滤匹配错误。已改为显式列名插入修复。

### DuckDB 单元测试段错误（环境问题）

DuckDB bundled 库在 cargo test binary 里执行任何 SQL 都触发 `STATUS_ACCESS_VIOLATION`，但 tauri app 运行时不崩。故 `duckdb_index.rs` 的 3 个测试标 `#[ignore]`，DuckDB 路径靠 app 运行时手动验证。

### 方案 A：首次搜索自动建索引（2026-07-24）

**问题**：原 `search_excel` 的 DuckDB 路径只在 `index_exists(db_path)` 为真时才走（[lib.rs](src-tauri/src/lib.rs) `use_duckdb` 判断）。索引不存在时直接回退 calamine，**而 calamine 路径从不建索引** -> 永远建不出索引 -> 每次搜索都走慢的 calamine（10 万行大表读一次十几秒，5 个文件 50-60 秒）。界面也没有"建索引"按钮，用户无法主动建。

**修复**：把 `use_duckdb` 的判断从"索引已存在"放宽为"配置允许且路径非空"（`config.use_duckdb && !db_path.is_empty()`）。进入 `if use_duckdb` 后：
- 索引不存在 -> 首次自动 `build_index`（前端显示「首次搜索，正在构建搜索索引（仅此一次，之后会很快）」+ 每文件进度），建完走 DuckDB 搜索；失败则回退 calamine。
- 索引存在 -> 原 `check_index_status` 逻辑不变（最新直接搜 / 过期增量更新 / 检查失败尝试重建）。

**效果**：首次搜索慢一次（建索引，大文件可能 1-2 分钟，有进度提示），之后所有搜索走 DuckDB（<1 秒）。Excel 改动后自动增量更新，无需手动重建。

**索引机制说明**：
- 索引是把所有 Excel 单元格摊平存入 SQLite 的 `.file_searcher_index.db`（存在第一个搜索目录下），结构：`文件路径|文件名|工作表|行号|列名|列值|列序号`。
- 搜索时查数据库而非解压解析 Excel，故快。`check_index_status` 比对每个文件的修改时间判断过期/新增/删除，`update_index` 只处理变动文件（增量，不全量重建）。
- 代价：首次建索引慢（一次性）、占磁盘空间（约 Excel 内容摊平体积）、Excel 改动后下次搜索有几秒更新延迟。
- **迁移记录（2026-07-24）**：原用 DuckDB（`duckdb = { bundled }`），因 DuckDB bundled 库在部分 Windows 环境打开文件型数据库触发段错误（`STATUS_ACCESS_VIOLATION`），已迁移至 SQLite（`rusqlite = { bundled }`）。SQLite bundled 稳定不崩，测试全部通过（`2 passed`），编译更快（41s vs DuckDB 的 5-10min）。模块名保留 `duckdb_index` 以减少改动面，内部已全部替换为 `rusqlite`。
- **二次搜索卡 232 秒修复（2026-07-24）**：首次搜索快、第二次搜索卡 232 秒。根因是 `search_exact_duckdb` 的 SQL 有 `cells c INNER JOIN matched m ON (file_path, sheet_name, row_number)`，但 `cells` 表缺 `(file_path, sheet_name, row_number)` 复合索引，仅有 `(file_path, sheet_name)`。JOIN 时每个匹配行只能定位到「文件+表」再线性扫描该表全部行匹配 `row_number`，代价 ≈ `匹配行数 M × 单表单元格数 S`。`max_results=5000` 让 M 可达数千，S 可达百万级，相乘即数百秒级。首次快是因 `build_index` 刚把页写入 OS 缓存，紧跟着的搜索走热缓存；第二次缓存已淘汰，被迫真做磁盘嵌套扫描。修复：①`init_schema` 增 `idx_cells_file_sheet_row` 复合索引；②新增 `ensure_indexes`，在每次搜索连接上幂等补建（`CREATE INDEX IF NOT EXISTS`），自动迁移旧索引库；③`build_index`/`update_index` 结束后 `PRAGMA wal_checkpoint(TRUNCATE)` 合并 WAL；④搜索连接加 `busy_timeout(5s)` 防锁冲突。加复合索引后 JOIN 退化为索引查找，第二次搜索从 232s 降到 <1s。
- **小文件建索引卡死（虚假 used range，2026-07-24）**：10万行大文件建索引成功，一个 440kb 的小文件 `2026年患者检查.xlsx` 却卡死。根因：该文件某 sheet 的 used range 被标记成 `A1:XFD515`（XFD 是 Excel 第 16384 列/最后一列），即 16384列×515行≈843万单元格，绝大多数为空。calamine `range.rows()` 按声明维度把 843 万个空单元格全读出，[excel_search.rs](src-tauri/src/excel_search.rs) `read_excel_file` 逐个 `to_string()` 分配 String 再逐个写库，内存与时间爆炸。这是医院/办公 Excel 常见毛病：某行最右列（XFD）被不小心敲过数据或格式刷刷到尽头，Excel 永久把维度记到 XFD。诊断方法：xlsx 是 zip，解压看 `xl/worksheets/sheetN.xml` 的 `dimension ref`。修复：①`read_excel_file` 读每行时用 `rposition` 找最后一个非空单元格，只取到该位置，砍掉虚假尾部空列（全空行存为空 Vec）；②`detect_header_row` 原靠"空单元格占比>0.5"识别合并标题行，裁剪后标题行只剩1个非空、占比为0反而误判成表头（列名全退化成"列N"），改用"非空单元格数量<2"判断。效果：该文件从卡死降到 1.09s 读取，表头正确识别为 16 列真实列名（序号/检查日期/姓名…）。`build_index`/`update_index` 已在事务内逐文件写入，单文件异常不会污染整体索引。
- 回退并行版本：分支 `parallel-backup` 保存了并行化之前的代码

### 新增"原表模式"汇总视图（2026-07-26）
搜索结果现有两种汇总方式，由 Excel 面板「📋 汇总方式」下拉框切换，切换即时重渲染无需重搜：
- **汇总模式（默认，原样保留）**：所有命中行合并成一张大表，列前缀加 `文件名/工作表/行号/匹配列`，跨表合并列标题。
- **原表模式（新增）**：按源工作表 `(path, sheet_name)` 分段，每段独立表格，只用该表自己的列、原始列顺序，**不加** `工作表/行号/匹配列`，跨表不合并列；每段上方有标题行 `📄 文件名 · 工作表名`，段间空行。导出 Excel 时单张工作表「原表汇总」内同样按此分段上下堆叠（标题行→表头→数据→空行→下一段）。

**关键技术点**：`ExcelSearchResult.row_data` 是 `HashMap`，经 JSON 序列化到前端键顺序随机，无法保留原始列顺序。故给 `ExcelSearchResult` 增 `headers: Vec<String>`（该行所属工作表的原始有序列名，`#[serde(default)]` 向后兼容）。calamine 路径直接 `sheet.headers.clone()`；DuckDB 路径把 `search_exact_duckdb` 末尾 SQL `ORDER BY ... c.col_name` 改为 `c.col_index`，遍历时按 `(path, sheet)` 收集首次出现的列名即原始顺序，回填到结果。前端 `buildOriginalTables` 优先用 `headers`，空则回退 `row_data` 键并集。后端 `write_original_mode_sheet` 同理，按 `(path, sheet)` 分组堆叠写入单 sheet。分组键分隔符用 `/`（工作表名非法含 `/`，无碰撞）。

**只作用于精确匹配**：关联匹配段两种模式下都保持原汇总显示。`export_excel` 命令增 `original_mode: bool` 透传。Word 报告暂不受影响（仍汇总）。测试 `test_export_original_mode` 验证原表模式导出生成文件且按表分段不 panic。

### 日期显示为序列号 & "搜索指定列"回退全量（2026-07-26）

**问题1（日期变数字）**：搜"朱玉梅"，"检查日期"列原值 `2026/7/6` 却显示成 `46209`（=该日期的 Excel 序列号）。根因：calamine 把日期单元格读成 `Data::DateTime(ExcelDateTime)`，其 `Display` 实现直接输出 `f64` 序列号（`write!(f,"{}",self.value)`），`to_string()` 后即 "46206"。Excel 单元格显示成日期是靠"数字格式"，但读出来的是裸序列号。修复：[excel_search.rs](src-tauri/src/excel_search.rs) 新增 `data_to_string(&calamine::Data)`，对 `Data::DateTime` 调 `dt.as_datetime()` 转 `chrono::NaiveDateTime` 再格式化成 `YYYY/M/D`（带时间则 `YYYY/M/D HH:MM:SS`）；浮点整数去小数尾（`2.0`→`2`）。`read_excel_file` 用它替代 `c.to_string()`。需 calamine `dates` feature + `chrono`（`default-features=false, features=["clock"]`）。**注意**：已建好的旧索引里存的还是序列号，需删除 `.file_searcher_index.db` 重建索引才生效。

**问题2（搜索指定列未生效）**：用户填了"搜索指定列"却像没填一样返回了不该有的行。根因：DuckDB 路径 [duckdb_index.rs](src-tauri/src/duckdb_index.rs) `search_exact_duckdb` 的列过滤，把用户填的列名查 `col_index`，**若列名在索引里没精确匹配上（大小写、空格、全角逗号分隔等），`col_indices` 为空，`has_column_filter=false`，SQL 不加列过滤条件，静默回退成全量搜索**。calamine 路径 `resolve_search_columns` 同样问题：解析不到列名时返回 `None`（全量）。修复：①DuckDB 路径改用 `col_index IN (...) OR lower(col_name) IN (...)` 双条件过滤（列名大小写不敏感，参数化绑定 `?3,?4,...` 防注入），用户填了列就强制过滤，列名查不到则匹配 0 行而非全量；②calamine 路径 `resolve_search_columns` 解析不到时返回 `Some(空 Vec)` 而非 `None`，`filter.contains(col_name)` 对所有列 false 匹配 0 行；③两边都支持全角逗号`，`、分号`；`/`;` 作为分隔符（归一化为半角逗号）。回归测试 `diag_search_columns_duckdb`（手动建索引精确控制 col_index）和 `test_search_columns_calamine_no_fallback` 验证：填不存在的列名"病人姓名"时返回 0 条而非全量。

### 新增"搜索指定表"（按工作表名过滤，2026-07-26）
Excel 面板"🎯 搜索指定列"左侧新增"📋 搜索指定表"输入框，可指定只搜某些工作表（sheet），支持多个（逗号分隔）。

**语义设计**（与"搜索指定列"不同）：sheet 名用**模糊包含**匹配（大小写不敏感），而非精确匹配。例如填"7月"可匹配"7月份"。原因：用户常只记得月份不记得全名，模糊更友好。留空=搜索所有表（向后兼容）。

**链路**：`ExcelSearchConfig`/`BatchSearchConfig` 增 `#[serde(default)] search_sheets: String`，前端两个 config 透传。
- calamine 路径：新增 `parse_sheet_filter`（归一化分隔符+转小写）和 `sheet_matches`（模糊包含）；`search_exact` 签名加 `search_sheets: &str`，在 sheet 循环开头 `if !sheet_matches(...) continue` 跳过不匹配的表。
- DuckDB 路径：`search_exact_duckdb` 签名加 `search_sheets`，WHERE 追加 `AND (lower(sheet_name) LIKE '%' || ?N || '%' OR ...)`，参数接在 col_name 参数之后绑定（`?3..?3+M` 给列名，`?3+M..` 给 sheet 模式）。

**关联搜索不受限**：`search_associative` 只在主记录的 `search_exact` 调用上透传 `search_sheets`；关联记录搜索（第三步）遍历所有 sheet，**不**受 sheet 过滤，保证关联完整性（关联记录可能在用户指定表之外）。`search_multi_keyword`、`batch_search_from_range` 透传。

回归测试 `diag_search_columns_duckdb` 增 sheet 过滤断言（指定表"S1"返回2条、指定不存在的表"其他表"返回0条）。6 个测试全过。

### 新增"统计出现次数"与"判断是否出现"模式（2026-07-26）

Excel 面板「关联列」输入框右侧新增两个独立复选框：「统计出现次数」和「判断是否出现」，可分别勾选，独立运行。

**统计出现次数**：沿用搜索范围（目录、搜索指定列、搜索指定表、大小写），统计每个关键字在搜索范围内出现的**行数**（同一行多次命中只算1次）。结果两列：`字段 | 次数`。支持导出 Excel。

**判断是否出现**：同样沿用搜索范围，判断每个关键字是否在搜索范围内出现（次数>0为"是"，否则"否"）。结果两列：`字段 | 是/否`，"是"绿色、"否"红色。

**两者关系**：判断模式内部调用统计模式的结果再映射，语义独立。两个模式都支持普通搜索和批量搜索。

**大数据量优化（WIP，尚未完全解决）**：当关键字数量极大（如 10 万行）时，原有实现逐个关键字执行 SQL 查询或 `contains()`，导致卡顿。已做如下优化——仍处于迭代中，可能需进一步调优：
- DuckDB 路径 `count_duckdb`：改用建临时表 `_count_keys` + 一次 `INNER JOIN` + `COUNT(DISTINCT ...) GROUP BY` 替代 N 次独立查询，10 万关键字≈1 次 SQL。临时表查询完自动 `DROP`。
- Calamine 路径 `count_keywords`：改为一次遍历每个 sheet 每行，对每个单元格**同时检查所有关键字**（预计算小写版本），单层 `HashSet<(keyword_idx, file, sheet, row)>` 去重，避免 N×M 遍历。
- 注意：`LIKE '%keyword%'` 无法走索引，cells 表行数极大时（千万级）JOIN 仍可能较慢。后续可考虑引入全文索引（FTS5）或倒排索引方案。同时统计/判断模式的 DuckDB 路径仅在有索引时使用，无索引时回退 calamine 路径。两个模式都不走索引构建流程（`max_results` 限制不生效）。

### 新增"聚合统计"模式（2026-07-27）

Excel 面板新增「聚合统计」复选框（在统计/判断复选框右侧），勾选后对匹配行执行聚合统计，不返回具体结果行。配套三个输入框：
- **求和字段**：逗号分隔，对每个字段分别求和（数值累加，非数值跳过）。如 `红会金额,押金`
- **去重统计**：逗号分隔，对每个字段统计去重后的种类数 + 非空总数。如 `姓名,身份证号`
- **合计字段**：逗号分隔（求和字段的子集），把这些字段的求和结果再相加。如 `红会金额,押金`

**语义**：沿用搜索范围限定（关键字 + 搜索指定列 + 搜索指定表 + 目录 + 大小写）。先按关键字过滤出匹配行，再对匹配行聚合。每个关键字一份聚合结果。

**数值解析**：[excel_search.rs](src-tauri/src/excel_search.rs) `parse_number` 移除千分位逗号、货币符号（¥/$/€）后，必须是纯数字（可含小数点、负号）才参与求和。含字母、斜杠（如日期 `2026/7/6`）、中文单位等视为非数值跳过，避免误把日期当数字累加。

**结果展示**：每个关键字显示匹配行数 + 三张表（求和/去重种类/合计），支持导出 Excel（`export_aggregate` 命令，单 sheet 依次排列）。

**实现**：聚合函数 `aggregate_matched` 接收匹配行 `&[ExcelSearchResult]`，对 `row_data` 按字段聚合。普通搜索 DuckDB 路径用 `search_exact_duckdb(max_results=0)` 取全部匹配行后聚合；calamine 路径同理。批量搜索走 calamine。`max_results=0` 表示不限（聚合需全部匹配行才准确）。

### 轻量 xlsx 读取器与批量搜索源文件优化（2026-07-27）

批量搜索读源关键字（`read_cells_from_range`）原用 calamine `worksheet_range` 全量解析整个 sheet，遇到 393 万单元格的大文件需 100+ 秒。新增 [lightweight_xlsx.rs](src-tauri/src/lightweight_xlsx.rs) 模块，用 `zip` + `quick-xml` 直接解析 xlsx 内部 XML：
1. 解析 `xl/workbook.xml` 找 sheet 名 -> r:id（注意属性可能是带命名空间前缀的 `r:id`，非裸 `id`）
2. 解析 `xl/_rels/workbook.xml.rels` 找 r:id -> sheet XML 文件路径
3. 流式扫描目标 sheet XML，只处理 `r` 属性在目标行范围内的 `<row>`，**遇到 `r > end_row` 立即 break**（不扫完整个 162MB 文件），按需查 sharedStrings

效果：23MB 源文件读 3 个关键字从 101 秒降到 <1 秒。失败时回退 calamine。

### 版本号 v1.5（2026-07-27）

统一更新 5 处版本号到 1.5.0：Cargo.toml、package.json、tauri.conf.json、index.html 页脚、main.js 控制台日志。用户可见显示名用 `v1.5`。代码规模约 6410 行（Rust 4423 + 前端 1987）。

### 索引库位置迁移到 AppData（2026-07-27）

**问题**：原把索引库 `.file_searcher_index.db` 放在**第一个搜索目录**下（[lib.rs](src-tauri/src/lib.rs) `root_dirs.first()`）。导致：搜 `D:\测试2\测试3` 时库却建在 `D:\测试2`（上一级），位置不可预期；污染用户搜索目录；清理困难。

**修复**：新增 `resolve_index_db_path`，库改放到应用 AppData 目录：
- 路径：`%LOCALAPPDATA%/<bundle>/index/index-<hash>.db`
- `<hash>` 是搜索目录集合（排序后）的哈希，相同目录集合复用同一库（增量更新有效），不同目录集合各自独立、不互相覆盖
- 同时写一份 `index-<hash>.txt` 元信息记录该库对应的搜索目录，方便排查
- 库与搜索目录完全分离，不再污染用户数据

`build_search_index`/`check_index_status`/`clear_search_index` 三个命令同步改造，内部自动按 root_dirs 哈希定位库，不再需要前端传 db_path。需 `use tauri::Manager` 提供 `app_handle.path()`。旧散落在搜索目录的库已手动清理（2.6GB）。

### 新增"搜索深度"可选项（2026-07-27）

Excel 面板「搜索指定表」左侧新增「⏬ 搜索深度」数字输入框（默认 1）：
- **深度 1**：只搜根目录下的文件，不进子文件夹（默认值）
- **深度 2**：进一层子文件夹
- **深度 0**：不限深度（等价原来的行为）

语义与文件管理器"展开层级"直觉一致。原来硬编码 `max_depth(10)` 改为用配置传入的 `search_depth`。

**实现**：两个 config 增 `#[serde(default = "default_search_depth")] search_depth: usize`（默认 1）。`read_all_excel_files`、`build_index`、`update_index`、`check_index_status` 都增 `max_depth` 参数，内部 `depth = if max_depth==0 { usize::MAX } else { max_depth }`。lib.rs 所有调用点传 `config.search_depth`。`build_search_index`/`check_index_status` 命令用 `Option<usize>` 可选参数默认 1。前端 `parseInt` 解析，非法值回退 1。

### 新增"清空索引"按钮（2026-07-27）

Excel 面板「添加目录」旁加「🗑 清空索引」按钮，调用 `clear_all_indexes` 命令删除 AppData 下整个 `index` 文件夹（所有索引库 + 元信息），统计释放的 MB 数。带确认框防误操作，不影响 Excel 文件。

### 补全统计模式导出（2026-07-27）

「判断是否出现」模式原先无导出功能，现已补上：
- 新增 `export_presence` 命令，导出两列 `字段 | 是否出现`，"是"绿色、"否"红色，并在首行汇总 `是 X 个 / 否 Y 个 / 共 N 个`
- `renderPresenceResults` 加「📥 导出 Excel」按钮调用之

至此各模式导出情况：
| 模式 | 导出 Excel | 导出 Word |
|---|---|---|
| 普通/批量搜索 | ✅ export_excel | ✅ export_word |
| 统计出现次数 | ✅ export_count | - |
| 判断是否出现 | ✅ export_presence（新增） | - |
| 聚合统计 | ✅ export_aggregate | - |

### 批量搜索源工作表留空=遍历所有表（2026-07-27）

批量搜索的「工作表」输入框原先必填，现支持留空：
- 留空 -> 遍历源文件的**所有工作表**，在每个表里读指定单元格范围，关键字按顺序拼接
- 填了 -> 只读指定表（原行为）

实现：`read_range_lightweight` 返回类型从 `Vec<String>` 改为 `Vec<(sheet_name, Vec<String>)>`，每 sheet 一段；`sheet_name` 为空时收集所有 sheet 的 r:id 逐个解析。`read_cells_from_range` 将多段拼平为关键字列表。calamine 回退路径同样支持空 sheet_name（遍历 `workbook.sheet_names()`）。前端去掉工作表非空校验，placeholder 加「留空=遍历所有表」提示。

注：原表模式的"各表分开"是针对**搜索结果行**（命中数据按 sheet 分段），与源关键字来自哪个 sheet 无关。源关键字读出后即一组字符串，不区分来源 sheet。

### 关联校验（批量搜索，2026-07-27）

批量搜索新增"关联校验"：不仅关键字要匹配，还要源文件的某列值与命中行的某列值**相同或高度相似**，才算符合要求，才在统计/判断/聚合中计入。

**UI**：批量搜索面板新增三个输入框：
- 「🔗 源关联列」：源文件取值列（列名或字母，如 `住院号` 或 `D`）
- 「🔗 范围关联列」：命中行比对列（列名或字母，如 `病人ID` 或 `E`）
- 「相似阈值」：0~1，默认 0.8

**判定**（`link_match` 函数）：精确相等优先；不等则算包含关系（短串是长串子串）；再不等算编辑距离相似度 `1 - dist/max_len ≥ 阈值`。大小写不敏感、去首尾空格。两个关联列都填了才启用校验，否则退回原行为。

**作用范围**：只对批量搜索的统计/判断/聚合模式生效（普通搜索无源文件概念）。命中行经关联过滤后再统计。
- 判断模式：任一命中行通过关联校验即为"是"
- 统计模式：通过关联校验的行数（按行去重）
- 聚合模式：过滤后的命中行参与求和/去重/合计

**实现**：新增 `read_keywords_with_link` 读关键字时配对同行关联值（列字母直接读；列名回退 calamine 读表头定位列字母）；`BatchSearchConfig` 增 `link_source_col`/`link_target_col`/`link_threshold`（`#[serde(default)]`）；`levenshtein` 编辑距离。lib.rs 批量搜索三分支改用 `kw_link` 循环，对每个关键字搜出命中行后用 `link_match` 过滤再聚合。

### 关联校验多策略匹配（2026-07-27）

关联校验的 `link_match` 函数按内容自动选策略，不再依赖单一阈值：

- **纯数字串**（电话号、身份证号等）：编辑距离容错，错的位数 ≤ `max(2, 长度的10%)` 算相似。如 11 位手机号错 1-2 位仍通过。
- **其他（含中文地址等）**：最长公共子串长度 ≥ 较短串的 `threshold`（默认 0.5，即公共子串占短串一半即可）算相似。如"长安市人民路"和"长安市解放路"公共子串"长安市"占 3/6=50% 通过。
- **精确相等 / 包含关系**（短串是长串子串）优先通过，不论上述策略。

阈值参数 `link_threshold` 语义变为"地址类公共子串占比下限"，默认 0.5。电话号容错不受此值影响。新增 `longest_common_substring_len` 函数。测试 `test_link_match_strategies` 验证电话号容错、地址公共子串、阈值调节。

### 批量搜索接入 SQLite 索引 + 名称清理（2026-07-27）

**名称清理**：所有历史遗留的 `duckdb` 名称改为 `sqlite`/`index`：
- 文件 `duckdb_index.rs` → `sqlite_index.rs`，模块 `mod duckdb_index` → `mod sqlite_index`
- 函数：`search_exact_duckdb` → `search_exact_index`，`count_duckdb` → `count_index`，`presence_duckdb` → `presence_index`，`search_via_duckdb` → `search_via_index`
- 变量：`use_duckdb` → `use_index`（含 config 字段名和前端传参）
- 注释和用户可见字符串全部更新。仅在 `sqlite_index.rs` 保留一条历史注释说明原模块名由来。

**批量搜索优化**：批量搜索的统计/判断/聚合三个分支原来全走 calamine 路径（逐个关键字读文件匹配），现在优先使用 SQLite 索引：
- 无关联校验时：判断/统计模式走 `count_index`（批量 JOIN，一次 SQL 查完所有关键字），从分钟级降到秒级
- 有关联校验时：走 `search_exact_index` 获取匹配行，再在 Rust 中做 `link_match` 过滤
- 无索引时回退 calamine 原逻辑
- `BatchSearchConfig` 增 `use_index: bool` 字段（默认 true）

---

## 踩坑记录 / 错误经历与修改过程

### 1. "找到11条但下方不显示"（2026-07-24）

**现象**：搜"朱玉梅"+列过滤，状态栏显示找到11条，结果区空白。

**诊断**：`renderMultiKeywordResults` 把结果插入了 `#excel-results-list`，但该容器 `display:none`（HTML初始值）。Excel标签默认激活，用户不会再点它，而"设block"的代码只在点Excel标签时执行。

**根因**：渲染函数没自保可见性，默认激活的标签是陷阱。

**修复**：渲染函数开头强制 `display:block`；后改为CSS `data-mode` 属性统一管理显隐——`#results-panel[data-mode="excel"]` 规则控制 `#excel-results-list` 显示，JS只需切换 `data-mode`，初始HTML设 `data-mode="excel"`。显隐完全由CSS声明式管理，不依赖tab点击。

**教训**：渲染函数不能假设目标容器已可见；默认激活的标签→初始化代码永不执行。

### 2. DuckDB段错误→迁移到SQLite（2026-07-24）

**现象**：首次搜索自动建索引后，程序崩溃 `STATUS_ACCESS_VIOLATION (0xc0000005)`。

**诊断**：崩溃在 `duckdb::Connection::open(file)`，DuckDB bundled库在部分Windows环境打开文件型数据库时触发段错误。内存中打开不崩，文件型才崩。

**修复**：迁移到 `rusqlite`（bundled feature），SQLite stable不崩，测试全部通过。模块名 `duckdb_index.rs` 保留以减小改动面，内部全部替换为 `rusqlite`。WAL模式提升性能，`PRAGMA journal_mode = WAL; synchronous = NORMAL;`。

### 3. 第二次搜索卡232秒（2026-07-24）

**现象**：首次搜索（建索引+搜索）快，第二次搜索卡232秒。

**诊断**：`search_exact_duckdb` 的 SQL JOIN 缺复合索引 `(file_path, sheet_name, row_number)`。只有 `(file_path, sheet_name)` 索引，JOIN时每个匹配行需扫描整个sheet的所有行。代价 ≈ `M × S`（M=匹配行数，S=单表单元格数）。首次快是因 `build_index` 刚写完数据，OS缓存热；第二次缓存淘汰，真做磁盘嵌套扫描。

**修复**：`init_schema` 增 `idx_cells_file_sheet_row` 复合索引；新增 `ensure_indexes` 幂等补建；`build_index`/`update_index` 结束后 `PRAGMA wal_checkpoint(TRUNCATE)` 合并WAL；搜索连接加 `busy_timeout(5s)`。

### 4. 小文件建索引卡死（虚假 used range / XFD，2026-07-24）

**现象**：10万行大文件建索引成功，440KB的 `2026年患者检查.xlsx` 卡死。

**诊断**：该文件某sheet的used range被标记成 `A1:XFD515`（XFD=Excel第16384列），即16384列×515行≈843万空单元格。calamine `range.rows()` 按声明维度全读出，`to_string()` 逐个分配String再写库，内存与时间爆炸。

**诊断方法**：xlsx是zip，解压看 `xl/worksheets/sheetN.xml` 的 `dimension ref`。`sheet2.xml: A1:XFD515` 确诊。

**修复**：`read_excel_file` 读每行时用 `rposition` 找最后一个非空单元格，只取到该位置，砍掉虚假尾部空列；`detect_header_row` 原靠"空单元格占比>0.5"识别合并标题行，裁剪后标题行只剩1个非空改为"非空单元格数量<2"判断。

**效果**：该文件从卡死降到1.09s读取，表头正确识别为16列真实列名。

### 5. 日期显示为序列号46209（2026-07-26）

**现象**：搜"朱玉梅"，"检查日期"列显示46209而非"2026/7/6"。

**诊断**：46209正是 `2026/7/6` 的Excel日期序列号。calamine 把日期单元格读成 `Data::DateTime(ExcelDateTime)`，其 `Display` 实现直接输出 `f64` 序列号（`write!(f,"{}",self.value)`），`to_string()` 后即"46209"。Excel单元格显示成日期是靠"数字格式"，但读出来的是裸序列号。

**修复**：新增 `data_to_string(&calamine::Data)` 函数，对 `Data::DateTime` 调 `dt.as_datetime()` 转 `chrono::NaiveDateTime` 再格式化成 `YYYY/M/D`（带时间则 `YYYY/M/D HH:MM:SS`）；浮点整数去小数尾（`2.0`→`2`）。`read_excel_file` 用它替代 `c.to_string()`。需calamine `dates` feature + `chrono` 依赖。

**注意**：已建好的旧索引里存的还是序列号，需删除 `.file_searcher_index.db` 重建索引才生效。

### 6. "搜索指定列"未生效（列名回退全量，2026-07-26）

**现象**：用户填了"搜索指定列"却像没填一样返回了不该有的行。

**诊断**：DuckDB路径 `search_exact_duckdb` 的列过滤，把用户填的列名查 `col_index`，若列名在索引里没精确匹配上（大小写、空格、全角逗号分隔等），`col_indices` 为空，`has_column_filter=false`，**SQL不加列过滤条件，静默回退成全量搜索**。calamine路径 `resolve_search_columns` 同样问题：解析不到列名时返回 `None`（全量）。

**修复（DuckDB路径）**：改用 `col_index IN (...) OR lower(col_name) IN (...)` 双条件过滤，列名大小写不敏感，参数化绑定 `?3,?4,...` 防注入。用户填了列就强制过滤，列名查不到则匹配0行而非全量。

**修复（calamine路径）**：`resolve_search_columns` 解析不到时返回 `Some(空Vec)` 而非 `None`，`filter.contains(col_name)` 对所有列false匹配0行。

**附加**：两边支持全角逗号`，`、分号`；`/`;` 作为分隔符。回归测试验证。

### 7. 关联校验取不到列值（列字母 vs 表头名，2026-07-28）

**现象**：批量搜索+判断是否出现，张亚仙在源文件G101533和范围文件D351都匹配，K列/G列电话号一致，但判断为"否"。

**诊断**：日志显示 `关联列值='' link_match=false`。用户填的范围关联列是 `G`（列字母），但命中行的 `row_data` 是 `HashMap<表头名, 值>`，键是"联系电话"而非"G"。`r.row_data.get("G")` 永远返回空。

**修复**：新增 `resolve_link_col_key(link_col, headers)` 函数：若填的是列字母→取该表表头的对应位置的名字；若填的是列名→大小写不敏感匹配。再用解析出的表头名查 `row_data`。所有路径（索引/calamine、判断/统计/聚合）的关联校验都修正。

**教训**：`row_data` 的键是表头名（如"联系电话"），不是列字母（如"G"）。列字母和表头名之间的转换需要 `headers` 字段。

### 8. 判断模式性能退化（calamine vs 索引，2026-07-28）

**现象**：批量搜索+判断是否出现，原先几秒，重写后变慢到几分钟。

**诊断**：重写判断/统计模式时，为修复"10万关键字慢"问题，把整个分支强制走calamine `count_keywords`（一次遍历同时检查所有关键字），删掉了SQLite索引路径。对少量关键字+大文件，calamine读文件本身就要十几秒，退化明显。

**修复**：恢复"有索引优先走索引"，按关键字数量自动选择：
- 有索引 + 关键字 ≤ 5000 + 无关联校验 → SQLite批量JOIN（`count_index`）
- 有索引 + 有关联校验 → 索引逐个取行 + `link_match`
- 无索引 / 关键字 > 5000 → calamine `count_keywords` 一次遍历

两个场景都兼顾。关键字数量阈值5000可调。

### 9. 源文件名填错（工作表名"1月份" vs "1月"，2026-07-28）

**现象**：`read_keywords_with_link` 读到0个关键字，用户以为是读取bug。

**诊断**：`workbook.xml` 里sheet名是 `1月`，用户填的是 `1月份`，轻量读取器没匹配到，calamine回退也没匹配到，**静默返回0个**，无任何报错。

**修复**：轻量读取器在sheet名非空但没匹配到任何sheet时，列出可用sheet名报错：
> 找不到工作表「1月份」。该文件可用的工作表：1月, 2月, 3月, ...

### 10. 大量重复关键字导致重复搜索（2026-07-28）

**现象**：10001个关键字里"张亚仙"出现60次，搜索60次范围文件，刷屏60条日志。

**根因**：`read_keywords_with_link` 没有去重，相同(keyword, link_value)组合重复搜索。

**优化**：去重映射 + 搜索缓存：
- 构建去重映射：`(keyword, link_value)` 组合只保留一个
- **永远只搜去重后的组合**，搜索次数从10001降到629
- 搜索结果缓存：相同关键字（不同关联值）只搜一次范围文件，命中行复用
- 逐行模式：在去重搜索结果上**查表映射**，不额外搜索

### 11. 电话号码格式差异导致匹配失败（2026-07-28）

**现象**：阈值1.0时电话号一条都没比对上。

**诊断**：电话号纯数字走固定容错逻辑（错 ≤ max(2, 长度10%)位），完全不看threshold参数。实际问题是格式差异：一个存为"138 0013 8000"（带空格），一个存为"13800138000"（无空格），编辑距离超容错。

**修复**：`link_match` 对数字内容先剥离非数字字符（空格、横线、`+86`前缀等），再比较。剥离后精确相等优先，包含关系次之，再编辑距离容错。电话号码格式差异不再导致匹配失败。

### 12. 文件名重复导致 `for attr` 循环重复行（2026-07-27）

**现象**：轻量读取器 `read_range_lightweight` 解析 workbook.xml 的 sheet 属性时，`for attr` 循环写了两遍，属性值被覆盖。

**修复**：删除重复行。

### 13. 时间戳计算错误 `format!("{}|{}|{}|{}", a, b, c)`（2026-07-28）

**现象**：`count_keywords` 函数中 `format!` 有4个占位符但只有3个参数，编译报错。

**修复**：删掉多余的占位符。

### 14. JS文件写入null字节（2026-07-26）

**现象**：Edit工具写入 `main.js` 时，`r.path + ' ' + r.sheet_name` 里的空格变成了null字节，JS语法损坏。

**诊断**：grep报告"binary file matches"，发现唯一的null字节在字符串字面量里。

**修复**：用PowerShell将null字节替换为 `/`（工作表名不能含 `/`，作为分组键分隔符最安全，且 `/` 只占1字节与null同宽无需改文件长度）。

### 15. 定义返回类型忘记更新（2026-07-27）

**现象**：`read_range_lightweight` 内部返回 `Vec<(sheet_name, Vec<String>)>`，但函数签名还是 `Result<Vec<String>, String>`，编译报错"expected Vec<String> found Vec<(String, Vec<String>)>"。

**修复**：更新函数签名为 `Result<Vec<(String, Vec<String>)>, String>`。

### 16. `#[derive(Default)]` 缺失（2026-07-26）

**现象**：给 `ExcelSearchResult` 新增 `headers` 字段后，多个构造点编译报错"missing field `headers`"。

**修复**：给 `ExcelSearchResult` 加 `#[derive(Default)]`，`headers` 用 `#[serde(default)]` 默认空Vec，所有构造点补 `headers: Vec::new()` 或 `headers: sheet.headers.clone()`。

### 17. `count_index` 参数数量不匹配（2026-07-28）

**现象**：批量搜索判断模式走 `count_index` 时，SQL参数 `?1`/`?2` 与 col_name 参数 `?3...` 混用，rusqlite报错"Wrong number of parameters passed to query. Got 3, needed 2"。

**修复**：统一用 `?N` 位置占位符，`?1=keyword, ?2=limit, ?3..?3+M=col_names, ?3+M..=sheet_patterns`，`params_vec` 追加顺序对应。

### 18. `i64::MAX` 作为 `LIMIT` 值（2026-07-24）

**现象**：`max_results=0` 时 `LIMIT i64::MAX`，SQLite 处理 `LIMIT 9223372036854775807` 正常但无实际意义。

**背景**：`max_results=0` 意为"不限"，`search_exact_duckdb` 将其映射为 `i64::MAX`。聚合统计模式需要全部匹配行，传 `max_results=0` 使用此逻辑。

### 19. WAL模式文件未合并（2026-07-24）

**现象**：`build_index` 写入大量数据后，`-wal` 文件可能很大，后续读取需扫描WAL，影响性能。

**修复**：`build_index`/`update_index` 结束后执行 `PRAGMA wal_checkpoint(TRUNCATE)`，将WAL合并到主库。搜索连接不加WAL（只读，继承已持久化的WAL模式）。

### 20. 复合索引缺失导致 `diag_search_columns_duckdb` 测试失败（2026-07-24）

**现象**：诊断测试 `diag_search_columns_duckdb` 手动建索引，缺 `idx_cells_file_sheet_row` 复合索引，搜索慢但不影响测试通过（测试只查少量数据）。

**修复**：`init_schema` 加复合索引后，`ensure_indexes` 在每次搜索连接上幂等补建，自动迁移旧索引库。

### 21. 索引库放在搜索目录下（2026-07-27）

**现象**：索引库 `.file_searcher_index.db` 放在第一个搜索目录下，用户搜 `D:\测试2\测试3` 时库却建在 `D:\测试2`，位置不可预期、污染搜索目录、清理困难。

**修复**：新增 `resolve_index_db_path` 函数，库改放到应用AppData目录：`%LOCALAPPDATA%/<bundle>/index/index-<hash>.db`。`<hash>` 是搜索目录集合（排序后）的哈希，相同目录集合复用，不同集合各自独立。同时写 `index-<hash>.txt` 元信息记录对应的搜索目录，方便排查。

**遗留**：旧散落在搜索目录的索引库需手动清理。

---

## v2.0 新特性

### 引导式提问界面（2026-07-28）

全新的**引导模式**（🧭）与高级模式（📋）并行，通过顶部标签页切换，地位等同于文本搜索。

**引导模式**以 7 步问答覆盖 Excel 检索的完整流程：
1. 搜索类型：单个关键字 / 区域内的所有关键字
2. 关键字来源：文件路径、工作表、单元格范围（仅区域模式）
3. 关键字输入（仅单个关键字模式）
4. 搜索范围：目录、指定列、指定表、搜索深度
5. 搜索模式：判断是否出现 / 统计出现次数 / 聚合统计 / 普通搜索
6. 关联校验：源关联列、范围关联列、相似阈值（可跳过）
7. 确认并搜索

**关键特性**：
- 条件分支：不相关步骤自动跳过（如"区域模式"不显示"单个关键字"输入）
- 上一步 / 下一步 / 跳过 / 重新开始
- 条件保留：切换标签页再回来，已填条件不丢失
- 一键搜索：确认后直接执行，结果在引导面板内展示（支持汇总/原表模式切换、导出 Excel）
- 错误处理：搜索失败时显示红色错误提示框

### 引导/高级并行标签（2026-07-28）

工具栏标签改为三个同级标签：
- **🧭 引导模式**：默认打开，适合新用户或简单任务
- **📋 高级模式**：完整输入面板，适合复杂任务
- **📄 文本搜索**：不变

不再有"切换按钮"，通过标签页直接切换，互不干扰。

### 启动动画升级（2026-07-28）

启动画面从彩虹旋涡改为**彩色 Welcome! 大字**（64px 加粗），文字颜色在浅蓝↔浅绿之间循环渐变（`welcomeShine` 动画），2.5 秒后自动淡出。背景深蓝渐变。

### 去重/逐行结果模式（2026-07-28）

批量搜索新增「去重」复选框（默认勾选）：
- **去重模式**：相同的 (关键字, 关联值) 组合只保留一条，速度快（10001 个关键字→629 个独特组合）
- **逐行模式**：源文件每行都保留，各自对应"是/否"，通过去重结果查表映射，不额外搜索

**原理**：系统永远只搜去重组合，逐行模式只是查表映射，两者速度一样快。

### 关联校验多策略匹配（2026-07-28）

`link_match` 函数按内容自动选策略：
- **纯数字串**（电话号）：编辑距离容错 ≤ `max(2, 长度×10%)` 位。比对前先剥离非数字字符（空格、横线、+86 前缀）
- **含中文/字母**（地址等）：最长公共子串长度 ≥ 较短串的 `threshold`（默认 0.5）
- **精确相等 / 包含关系**优先通过

### 颜色方案（2026-07-28）

主色调从蓝紫改为**浅蓝 + 浅绿 + 白**：
- 工具栏：`#0284c7` → `#0ea5e9` 渐变
- 按钮：`#0284c7` → `#38bdf8` 渐变
- 激活标签：`#0284c7`
- 面板边线：浅蓝→浅蓝→浅绿渐变
- 强调色变量：`--accent: #0284c7`

---

## v2.0 宣传语

> **Flash Searcher v2.0 — 把 Excel 检索的速度，装进你指尖**
>
> 还在用 CTRL+F 一个个翻表格？Flash Searcher v2.0 来了。
>
> 全新**引导式搜索**，不问你会不会用，只问你要找什么。7 步问答，点几下鼠标，10 万行数据秒级出结果。
>
> 🔍 **判断是否出现** — 批量人名/电话号，一键标记"是"或"否"
> 🔢 **统计出现次数** — 每个关键字命中多少行，一目了然
> 📊 **聚合统计** — 求和、去重种类、合计，一条龙
> 🔗 **关联校验** — 名字 + 电话号双重匹配，地址模糊也能对上
> 🧭 **引导模式** — 新手友好，老手高效
> ⚡ **SQLite 索引** — 首次建索引，之后秒级搜索
>
> 从 10 万行 Excel 里找出你要的，从几分钟到几秒。Flash Searcher v2.0，让你的数据会说话。

---

## 代码规模演进

| 版本 | 总行数 | Rust | 前端 | 主要增长 |
|---|---|---|---|---|
| v1.0 | ~4500 | ~3000 | ~1500 | 初始版本 |
| v1.5 | 6410 | 4423 | 1987 | 条件搜索、索引优化、日期修复 |
| v1.8 | 7663 | 5413 | 2250 | 关联校验、聚合统计、去重优化 |
| **v2.0** | **8297** | **5426** | **2871** | **引导式界面、并行标签、启动动画** |
| **v2.1** | **8551** | **5632** | **2919** | **指定文件搜索、FTS5优化、EXISTS加速** |
| **v2.2** | **8646** | **5727** | **2919** | **分表导出、策略选择、注释完善** |
| **v2.14.4** | **18998** | **11643** | **7355** | **知识库 V3：本地小模型智能解读 + 反馈语料微调闭环 + 导入微调模型 + 多轮追问** |

### 22. 指定文件搜索时索引不存在回退 calamine（2026-07-28）

**现象**：引导模式"指定文件"搜索时，10000 个关键字要 60+ 秒。

**诊断**：日志显示 `use_index=false`。指定文件路径的哈希对应的是新索引库（不存在），所以 `use_index=false`，走了最慢的 calamine 路径 C。G100000:G110000 去重后接近 1 万个关键字，calamine 对每个单元格遍历 1 万关键字，大表直接卡死。

**修复**：批量搜索时，如果索引不存在，自动构建索引（和普通搜索行为一致）。`resolve_index_db_path` 按搜索目录哈希，指定文件路径也能建索引。

### 23. 同样条件 SQL 时间从 4 秒暴涨到 64 秒（2026-07-28）

**现象**：同样 627 个关键字，`count_index` SQL 一次 4 秒一次 64 秒，差 16 倍。

**诊断**：4 秒那次是"指定文件"模式（cells 表只有该文件数据，约 5 万行）；64 秒那次是"文件夹"模式（cells 表有文件夹下所有文件，约 50 万行）。`LIKE '%keyword%'` 前导通配符不能走索引，必须全表扫描。行数差 10 倍，时间差 16 倍，合理。

**修复**：判断模式改用 `presence_index`（EXISTS + LIMIT 1，找到第一个匹配即停），比 `count_index`（COUNT(DISTINCT) GROUP BY 算所有匹配行）快。统计模式仍用 `count_index`。

### 24. 轻量读取器读大行号慢（G100000:G110000 要 61 秒，2026-07-28）

**现象**：`read_keywords` 读 G100000:G110000 耗时 61 秒，而 G1:G10000 只要 11 秒。

**诊断**：轻量读取器用 quick_xml 逐 event 扫描 sheet XML，虽然有 `r > end_row` 的 break 逻辑，但要扫描到第 10 万行才 break，162MB 的文件逐 event 解析 10 万行非常慢（61 秒）。

**修复**：整个 sheet XML 读进内存（`read_to_string`），用 `str::find` 字符串查找直接定位到 `<row r="100000"`，只对 start_row 到 end_row 的切片做 XML 解析，不扫描前面所有行。大 buffer（1MB 替代默认 8KB）加速文件读取。

### 25. 关联列取值用列字母导致取不到值（2026-07-28）

**现象**：填了范围关联列 `G`，但 `row_data.get("G")` 永远返回空，link_match 永远为 false。

**诊断**：`row_data` 是 `HashMap<表头名, 值>`，键是"联系电话"而非"G"。用户填的列字母 `G` 不能直接查 HashMap。

**修复**：新增 `resolve_link_col_key(link_col, headers)`：列字母→取 headers 对应索引的表头名；列名→大小写不敏感匹配 headers。所有路径的关联校验都修正。

### 26. 路径 C 缺少展开逻辑导致不去重结果数不对（2026-07-28）

**现象**：不去重模式下，判断模式结果应该是 10000 行但只显示 7095 行。

**诊断**：路径 C（calamine，无关联校验）的 `count_keywords` 返回的是去重后结果（7095），没有展开到 `kw_link` 完整列表（10000）。路径 A 和 B 都有展开逻辑，路径 C 漏了。

**修复**：路径 C 的判断/统计分支都加 `if !config.dedup_keywords` 展开逻辑，按 `kw_link` 顺序映射回完整列表。

### 27. 批量搜索导出按钮消失（2026-07-28）

**现象**：引导模式批量搜索结果没有导出按钮，也没有滚动条。

**诊断**：批量搜索返回的数据字段是 `batch_results` 而非 `multi_results`，`else` 分支只检查了 `multi_results`，导出的 `else` 分支也只用 `multi_results`。

**修复**：`d.multi_results || d.batch_results` 两者都检查，导出分支同理。

### 28. 轻量读取器策略选择（小行号流式 vs 大行号字符串查找，2026-07-28）

**现象**：G1:G10000 读 11 秒，G100000:G110000 读 61 秒。改成字符串查找后 G100000 快了（2秒），但 G1 反而变成 94 秒。

**诊断**：
- 流式解析（quick_xml event）：找到目标行即 break，小行号快；大行号要扫前面所有行，慢
- 字符串查找（read_to_string + str::find）：大行号直接定位，快；但小行号也要读完整 180MB 文件进内存，慢

**修复**：按 start_row 自动选策略：≤1000 用流式，>1000 用字符串查找。两种场景都最快。共用 `parse_sheet_xml` 函数避免代码重复。

### 29. XML 切片末尾截断导致回退 calamine（2026-07-28）

**现象**：遍历所有表时卡住，日志显示 `解析 sheet XML 失败: Expecting </> found </sheetData>`，回退 calamine 全量解析。

**诊断**：大行号路径用 `xml_str[ss..se]` 切片，se 是 `end_row+1` 行的开始位置，但 `end_row` 行的 `</row>` 闭合标签可能被切到切片外，quick_xml 报错。

**修复**：①切片末尾多包含 1KB（`se_safe = se + 1024`）确保最后一行标签闭合；②`parse_sheet_xml` 遇到 XML 错误不再报错回退，而是 `break` 当作 EOF（已读到目标行就够）。

### 30. 指定文件搜索时索引不存在回退 calamine（2026-07-28）

**现象**：引导模式"指定文件"搜索时 10000 关键字 60+ 秒。

**诊断**：日志 `use_index=false`。指定文件路径的哈希对应新索引库（不存在），走最慢的 calamine 路径 C。

**修复**：批量搜索时索引不存在自动构建（和普通搜索行为一致）。

### 31. 判断模式用 EXISTS 替代 COUNT（2026-07-28）

**现象**：`count_index` 的 COUNT(DISTINCT) GROUP BY JOIN 对 5 万行 cells 表，627 关键字要 15-64 秒。

**诊断**：判断模式只需"有没有"，不需要数行数。COUNT(DISTINCT) 算所有匹配行，浪费。

**修复**：新增 `presence_index` 函数，用 `EXISTS ... LIMIT 1` 找到第一个匹配即停。比 COUNT 快。但 LIKE '%kw%' 仍全表扫描，大量关键字（>1万）时仍慢，未来需 FTS5。

### 32. 导出按来源表分 sheet（2026-07-28）

**现象**：关键字来自 7 个表，但导出 Excel 只有一个工作表，7 个表的结果合在一起。

**修复**：
- `KeywordPresence` 加 `source_sheet` 字段，记录每个关键字来源的工作表名
- 新增 `read_cells_from_range_with_sheets`，保留每个值来源的 sheet 名
- `read_keywords_with_link` 返回三元组 `(keyword, link_value, sheet_name)`
- `export_presence` 按 `source_sheet` 分组，每组一个 Excel 工作表，名字 = 来源表名
- 单表搜索时 source_sheet 为空，导出单个"出现判断"工作表（原行为）

### 33. 多表读取累积慢（878630 关键字读 365 秒，2026-07-28）

**现象**：G1:G150000 遍历 7 个表，读到 87 万关键字，耗时 365 秒。

**诊断**：7 个表 × 180MB XML，每个表都要读进内存 + str::find 定位 + 解析。累积 1.26GB XML 处理。

**建议**：填工作表名只读需要的表，能从 365 秒降到 50 秒。无法进一步优化（源文件本身大）。

### 34. presence_index 大量关键字慢（35568 关键字搜 473 秒，2026-07-28）

**现象**：35568 个去重关键字，presence_index 耗时 473 秒（平均每关键字 13ms）。

**诊断**：每个关键字执行 `SELECT 1 FROM cells WHERE col_value LIKE '%kw%' LIMIT 1`，LIKE 前导通配符全表扫描 5 万行。35568 × 5万 = 17 亿次字符串比较。

**未来优化**：FTS5 全文索引（MATCH 替代 LIKE），能把 473 秒降到几秒。尚未实现。


---

### 35. 启动时智慧入口显示旧界面（2026-08-07）

**现象**：每次启动软件，侧边栏高亮「智慧入口」，但中间内容区显示的是查询模式的旧界面；从别的地方（如结果中心）切换回智慧入口后才恢复正常。用户一度以为是缓存问题。

**诊断**：`focusTab()` 只在「有上一个激活标签（prev 存在）」时才调用 `switchMode()` 切换面板显隐：
```js
const prev = tabs.find(t => t.id === activeTabId);
if (prev) {
  captureTabState(prev);
  if (prev.mode !== tab.mode) switchMode(tab.mode);
}
```
首次启动 `activeTabId = null`，`prev` 不存在 → `switchMode` 永不执行 → 面板显隐停留在 HTML 初始值（`guide-panel` 默认可见、`template-panel` 是 `display:none`）→ 于是出现「侧边栏高亮智慧入口、中间却是查询模式旧界面」。切换标签时 `prev` 存在，`switchMode` 才真正执行，界面恢复正常。与缓存无关。

**修复**：`focusTab` 改为 `if (!prev || prev.mode !== tab.mode) switchMode(tab.mode)` —— 首次聚焦（prev 为 null）也切换面板。顺带修复同类隐患：关闭当前标签后聚焦相邻标签（被关标签已移出 `tabs`，同样 prev 为 undefined 而不切面板）。

**验证**：前端测试 210 全绿；`cargo build` 后 CDP 端到端——启动后 2s/6s 均 `guide-panel:none`、`template-panel:block`、`tpl-feature-list:block`、`tpl-wizard:none`、侧边栏高亮 `template-panel`；点击结果中心→切回智慧入口均正常；功能卡片 11 个渲染完整。

**教训**：面板显隐依赖「切换动作」来修正的代码，遇到「启动即默认激活」的路径会漏执行——初始化路径必须显式调用一次模式切换，不能依赖用户操作。

### 36. 智慧入口丢失「从 Excel 区域读取关键字」能力（2026-08-07）

**现象**：智慧入口的「判断是否出现」只能手动输入关键字，无法像 v2.3 那样"从某个 Excel 文件指定区域读取名单"（如 004-收费项目收入统计2026年.xlsx 的 1月 表 G1:G10000）。统计次数 / 聚合统计 / 普通搜索同样受影响。

**诊断**：智慧入口改造时，`TEMPLATE_GUIDES` 的 presence/count/aggregate/search 引导被简化成「数据目录→深度→关键字（手动）→确认」，删掉了 v2.3 引导里的「关键字来源（单个/区域）+ 源文件/表/范围」两步；同时 `runBackgroundTemplateTab` 的 guide 分支只调 `search_excel`（手动关键字），没有 `batch_search_excel`（区域关键字）分支。后端 `batch_search_excel` 能力一直完整（v2.3 就有），只是前端没接上——用户后来在界面里根本找不到区域入口。

**修复**：
- `TEMPLATE_GUIDES` 四个功能恢复「关键字来源」步骤（⌨️ 手动输入 / 📋 从 Excel 区域读取），区域模式显示「源文件 + 工作表 + 单元格范围」（新增步骤类型 `source`，含浏览按钮）。
- `renderTemplateWizard` 支持条件步骤（`tplWizStepOk / tplWizNextIndex / tplWizPrevIndex / tplWizLastIndex`），进度条与上/下一步都跳过未生效步骤。
- `runBackgroundTemplateTab` guide 分支：`keywordSource === 'range'` 时走 `batch_search_excel`（source_file/source_sheet/cell_range，dedup 逐行展开与 v2.3 引导默认一致）。
- `buildWizardSummary` 确认页友好显示「关键字来源：📋 从 Excel 区域读取」+「文件/表/范围」。

**验证**：前端测试 210 全绿；CDP 端到端：presence 卡片→选「从 Excel 区域读取」→填 004-收费项目收入统计2026年.xlsx / 1月 / G1:G10→后台运行→查询模式标签 8 条判断结果（患者姓名/包焓/孙文博…→是/否）正确、可导出；手动输入路径回归正常；count 卡片同样出现区域选项。

**教训**：前端大改（智慧入口改造）时，功能引导的「条件步骤」（区域输入）容易在简化中被删掉，而后端命令（batch_search_excel）还健在——改造后要做「旧版本能力清单」逐项核对（v2.3 的区域关键字对 判断/统计/聚合/普通搜索 全部可用），不能只验证新 UI 通路。

# 附录A：医院财务知识库（联网调研笔记，2026-08-06）

> 目标：让软件成为「医院财务分析大师」。先积累领域知识，后续逐步接入智能能力（规则 → 语义 → 小模型）。

## 一、医院财务的核心指标（财务人员天天在看什么）

### 1. 收入类
- **每门诊人次收入 = 门诊收入 ÷ 门诊人次**：衡量门诊"含金量"，低说明开单少或收费项目单价低。
- **每住院人次收入 = 住院收入 ÷ 出院/入院人次**：衡量住院患者平均消费水平。
- **床日收入 = 住院收入 ÷ 占用床日数**：床位利用效率 × 单价。
- **门诊/住院收入占比**：医院收入结构，门诊占比高说明住院转化弱。

### 2. 成本与效益类
- **门诊收入成本率 = 门诊成本 ÷ 门诊收入**：越低越健康。
- **百元医疗收入耗材消耗 = 卫生材料费 ÷ 医疗收入 × 100**：国家绩效考核指标，耗材管控重点。
- **人均住院费用 / 次均门诊费用**：医保按病种付费（DRG/DIP）下，超支部分医院自己扛。

### 3. 效率与周转类
- **病床使用率 = 占用床日数 ÷ 实际开放床日数**（>100% 说明加床，<85% 说明空床）。
- **平均住院日**：DRG 付费下住院日越短越省钱，但要防"推诿重病人"。
- **门诊人次 / 出院人次 转化**：门诊转住院的漏斗，转化率是科室运营关键。

### 4. 医保与结构类
- **医保 vs 自费占比**：DRG/DIP 改革后医保支付方式复杂（按病种、按床日、按人头），收入结构越复杂越需要数据分析。
- **医保结算差额**：医保实际拨付 vs 按项目收费，差额 = 医院的"隐形盈亏"。
- **按病种付费结余/超支**：每个 DRG 组实际费用 vs 医保支付标准。

## 二、财务人员日常痛点（对照本软件可落地的点）

1. **缺快速统计**：想知道"张三医生的病人分几类、每类多少" → 已有分类统计（analyze_category_stats）。
2. **无法归因**：营业额下降，说不清是门诊少了还是单价低了 → 相关性分析 + 趋势分析 + 建议模式。
3. **时间藏在文件名/表名里**：很多业务"时间"字段不在列里，而在文件名（2026年1月.xlsx）或表名（1月份）里 → 软件应把文件名/表名纳入分析维度。
4. **无效数据干扰**：Excel 里混着电话号码、身份证、备注等，需要自动识别哪些列是"数值型指标"、哪些是"流水号/标识" → 需要列语义识别（已有列名同义词引擎，可扩展）。
5. **看不懂报表**：财务人员要的是"结论 + 证据"，不是一堆原始行 → 结果中心 + 建议模式往"自然语言解读"方向演进。

## 三、给本软件的设计结论

- 先做 **规则+同义词** 的轻量智能（零依赖、开箱即用）：识别"营业额/收入/金额/费用"等指标词，自动推荐列、自动给出解读模板。
- 再接入 **本地 embedding**（ONNX，几十 MB）做语义搜索：把用户口语问题映射到功能与列。
- 最后可选 **本地小 LLM**（llama.cpp / transformers.js）生成自然语言结论。模型必须小到"其他电脑开箱即用"。

---


## 四、财务分析框架补充（2026-08-07 二次联网：帆软九数云医药分析框架）

### 1. 医疗机构财务分析五大维度（分析时按这五层递进）
- **收入结构**：门诊 vs 住院收入占比？医保 vs 自费？是否依赖特定支付方（医保拨付周期长→现金流压力）？创收主力是诊疗服务/手术/药品/高值耗材？
- **成本分析**：人工成本、药耗成本、运营成本占比？人效产出（人均接诊量、人均创收）？
- **盈利能力**：毛利率、净利率、EBITDA 是否稳定？与同行/区域医院对比看盈利结构问题。
- **现金流与偿债**：医院常"利润好、现金流紧"——应收账款（医保、商保支付周期）是否过长是关键。
- **资产结构**：设备投入 vs 周转；医疗设备折旧是否吃掉账面利润。

### 2. 财务分析的实用技巧（可移植到软件的建议模式）
- **对比分析**：同类医院横向对比 + 自身近 3~5 年关键指标纵向趋势——"趋势分析"比单点绝对值更能发现问题。
- **业务数据 × 财务数据交叉验证**：净利大涨但人均接诊量没变 → 怀疑靠药品加成/挂号费上涨等外部驱动；
  收入下降要先拆"量"（人次/床日）与"价"（次均单价）两个因子——这正是相关性/趋势分析要回答的"归因"。
- **可视化优先**：趋势图一眼看出异常（净利润 vs 现金流背离），软件结果中心可借鉴"图+表+结论"三段式。
### 3. 医院财务关键指标速查（2026-08-07 三次联网：九数云BI《医院财务分析》全文）
- **预算与结余**：预算执行率 = 实际收支 / 预算收支；业务收支结余率 =（医疗收入 − 医疗支出）/ 医疗收入（反映主业盈亏，剔除财政补助口径）。
- **偿债能力**：资产负债率 = 负债总额 / 资产总额；流动比率 = 流动资产 / 流动负债（医院常"利润好、现金流紧"，重点看应收医保账期）。
- **运营效率**：总资产周转率 = 医疗收入 / 平均总资产；每门诊人次收入 = 门诊收入 / 门诊人次；每住院床日收入 = 住院收入 / 占用床日；次均费用 = 总收入 / 诊疗人次。
- **成本与消耗**：百元医疗收入药品卫材消耗 =（药品 + 卫生材料费）/ 医疗收入 × 100（药占比、耗占比是医改重点监测项）；人员支出占比 = 人员经费 / 医疗收入。
- **医改核心指标**：医疗服务收入（不含药品、耗材、检查）占比越高代表劳务价值结构越健康；医疗费用增幅需与 GDP / 居民可支配收入增幅比较；药占比、检查检验占比、门诊/住院次均费用增幅。
- **收支配比结构**：财政补助收入占比、医保基金拨付占比、自费占比——识别收入对单一支付方的依赖度。
- **软件落地**：建议模式可按「量（人次/床日）× 价（次均单价）」拆解收入变动；把以上公式做成可配置规则（指标名 → 列名同义词表），自动匹配列后计算比率并给出解读。

---
# 附录B：AI 落地路线调研（2026-08-06，GitHub 成熟项目）

> 调研目标：为软件引入"能处理人类问题、能自我训练"的智能层。以下项目均可本地部署，无云依赖。

## 一、金融/表格领域的开源 LLM 项目

### 1. FinGPT（AI4Finance-Foundation）
- 地址：https://github.com/AI4Finance-Foundation/FinGPT
- 定位：开源金融大模型微调框架（LLaMA 系底座），面向金融文本理解、情绪分析、财报解读。
- 启发：**思想可借鉴**——用"领域语料微调小模型"而非从零训练。对医院财务，可收集科室收入、医保结算、收费项目的说明文字做小规模微调。

### 2. TableLLM（RUCKBReasoning，表格推理）
- 地址：https://github.com/RUCKBReasoning/TableLLM
- 定位：专门做"表格操作"的开源模型（Llama3.1-8B 等底座）。输入 = CSV 前几行 + 用户问题，输出 = Python 代码或文本答案。
- 启发：**与本软件高度契合**。它验证了"表格任务 = 代码生成"的路线：把 Excel 数据分析转成 Python/SQL 由程序执行，比让模型直接数数更可靠。
- 落地方式：用户问题 + 列名/样例 → 本地小模型生成 pandas/SQL 代码 → Rust 侧执行或转调现有 analyze 命令 → 结果自然语言化。
  - **TableLLM-8B（ACL 2025）**：Llama3.1-8B 微调版，针对"增删改查/合并/图表"表格任务，输出代码方案或文本答案；WikiTQ 89.6 / TAT-QA 86.7。Prompt 用「CSV 前几行 + 问题」，代码生成思路与 Rust 侧「结构画像 → 生成计算」互补。

### 3. SpreadsheetAgent（多智能体表格理解）
- 地址：https://github.com/microsoft/SpreadsheetAgent（微软，多智能体）
- 启发：拆角色（读表、规划、执行、校验）比单模型更稳。对应本软件：**规则层（现成 analyze 引擎）做执行器，小模型只做"翻译"和"解读"**。

### 4. mcp-excel（jwadow，SQL for Excel）
- 地址：https://github.com/jwadow/mcp-excel（AGPL-3.0）
- 定位：把 Excel 操作封装成 25 个原子工具（filter_and_count / group_by / correlate / detect_outliers / calculate_period_change 等），本地优先，绝不把整表灌进 LLM 上下文。
- 启发：与本软件「结果中心 + 导出回 Excel」理念高度一致——工具返回结果同时附带 Excel 公式（COUNTIFS / SUMIF / AVERAGEIF），用户可把公式直接贴回 Excel 复核，形成"分析 → 可复核"闭环。

## 二、本地小模型的技术选型（要"开箱即用"）

| 方案 | 体积 | 用途 | 集成方式 |
|---|---|---|---|
| transformers.js + ONNX embedding | all-MiniLM-L6-v2 ≈ 23MB；bge-small ≈ 130MB | 语义匹配：问题→功能、列名→标准指标 | 纯 JS 前端即可跑，Tauri 内置 WebView2 支持 WASM |
| llama.cpp（GGUF 量化） | Q4 量化 1.5B ≈ 1GB 内 | 自然语言解读、代码生成 | Rust 侧 spawn 子进程，stdio 通信 |
| Ollama 本地服务 | 模型文件大 | 可选增强，不作为默认 | 检测到本机有 Ollama 时自动启用 |

## 三、建议的落地顺序（与本软件"功能一个接一个"的开发节奏一致）

1. **第1步（零依赖）**：列名/指标语义同义词表扩展 + 智能问答卡片（用户说人话 → 自动选模板功能并预填字段）。已在智慧入口实现。
2. **第2步（小体积）**：集成 transformers.js 的 ONNX embedding，做"问题 → 最像哪个模板功能"的语义匹配，替代关键字规则。
3. **第3步（可选本地 LLM）**：集成 llama.cpp 的 1.5B 量化模型，对分析结果生成"财务解读"，支持离线。
4. **第4步（自我训练）**：收集用户每次"问题→功能→结果"作为语料，本地做增量微调（参考 FinGPT 思路），形成医院财务专属小模型。

## 四、参考链接存档

- FinGPT：https://github.com/AI4Finance-Foundation/FinGPT
- TableLLM：https://github.com/RUCKBReasoning/TableLLM
- SpreadsheetAgent：https://github.com/microsoft/SpreadsheetAgent
- transformers.js：https://github.com/huggingface/transformers.js
- ONNX MiniLM：https://huggingface.co/Xenova/all-MiniLM-L6-v2
- llama.cpp：https://github.com/ggerganov/llama.cpp


---

# 附录C：本地知识库 + 神经网络路线（2026-08-06）

> 背景：用户要求软件"用神经网络学习本地 Excel"，形成本地知识库。
> 用户明确："并不在乎神经网络是否轻量，只要效果好，内存不过分大；重中之重是去 GitHub 等网站学习新东西并应用。"
> 本文档为总体设计 + 实施记录，随开发持续更新。

## 一、目标与边界

- **目标**：软件能"学习"用户本地的 Excel（财务/患者/收费等），形成可检索、可推理的结构知识库；在此之上接入神经网络，让"财务分析大师"真正理解用户手里的数据。
- **边界**：数据完全本地、不出本机；模型/缓存放 AppData；首次下载模型要有进度提示；不破坏现有 UI（新增与智慧入口平行的「知识库」页面）。

## 二、分层路线

### V1：结构画像（零依赖，先做）
- **学习内容**：文件 → 表 → 列 三层结构画像。
  - 文件：路径、文件名、大小、mtime、sheet 数、总行数、从文件名推断的时间（如 `2026年1月.xlsx` → `2026-01`）。
  - 表：表名、行数、列数、从表名推断的时间（如 `1月份` → `2026-01` 结合文件名年份）。
  - 列：列名、列序号、样例值（前若干非空）、非空行数、值类型（数值/日期/流水号/文本/空）、数值统计（min/max/mean/sum）、去重比例（高去重+全数字 → 疑似流水号，供后续"无效数据识别"用）。
- **存储**：`AppData/knowledge/kb.db`（SQLite，复用 rusqlite）。
- **查询**：关键字 + 同义词打分（列名权重 > 表名 > 文件名 > 样例值），返回"文件/表/列"命中及时间提示。
- **增量**：按 mtime + size 跳过未变化文件，重复学习不重复入库。

### V2：语义检索（fastembed-rs，ONNX 本地 embedding）✅ 已实现
- 依赖：`fastembed@5`（Apache 2.0，Rust 原生，基于 ort ONNX Runtime），features=`hf-hub-native-tls,ort-download-binaries`。
- 模型：默认 `bge-small-zh-v1.5`（512 维，约 100MB，快）；可选 `bge-large-zh-v1.5`（1024 维，约 1.3GB，更准）。模型缓存 `AppData/knowledge/models`。
- 流程：向量化时对每一列拼"列名+表名+文件名+类型+样例"文本 → 模型嵌入成向量 → 存 `kb_column_vectors`（列外键，文件重学级联自动删除）；查询时对口语问题向量化 → 与所有列向量算余弦 → 取 top 60。
- **混合检索**：V1 关键字分 + V2 向量分 → RRF 融合（k=60，排名 1/(60+rank) 相加）→ 展示 0-100 分与"语义相似度 xx / 关键字：xx"命中原因。
- 模型懒加载单例（全局 static Mutex<Option<TextEmbedding>>），首次下载在后台线程，UI 有进度提示；空镜像时**必须清除残留的 `HF_ENDPOINT`**（见踩坑 1）。
- 查询接口 `kb_query` 新增 `semantic` 开关（前端「🧠 语义搜索」勾选框），无向量时自动退回纯关键字。

### V3：本地小模型解读（可选增强）
- `llama.cpp` GGUF 量化 1.5B~3B 模型，对检索到的表/列/统计结果生成"财务解读"（结论 + 证据）。
- `transformers.js`（纯 JS/WASM）作为前端备选，适合极小模型。

## 三、选型理由（来自 GitHub 调研）

- **fastembed-rs**（Anush008/fastembed-rs）：与 Tauri 后端同语言，无需起 Python 子进程；内置 `BGELargeZhV15`/`BGESmallZhV15`/`BGEM3` 与 cosine/top_k 工具；模型缓存机制成熟。
- **sqlite-vec**（asg017/sqlite-vec）：SQLite 官方生态的向量扩展，几 MB 可内嵌；用于 V2 向量存储。
- **Semantic Finance ETL** 类项目（Polars + sqlite-vec 建本地向量库）与本需求场景高度契合：先建结构库，再上向量检索。
- **TableLLM / SpreadsheetAgent** 的启发：表格任务 = 代码/查询生成 + 程序执行，模型只做"翻译与解读"，计算仍交给现成 analyze 引擎——V3 沿用该分工。

## 四、实施记录（错误经历与修改过程）

### 2026-08-06 V1 设计定稿
- 决策：学习读文件不把全部行转成 `Vec<HashMap>`（现有 `read_excel_file` 会全量读入内存，几百万行时浪费），知识库用轻量遍历：只统计每列聚合值 + 保留少量样例。
- 决策：查询打分用"同义词 + 位置权重"而非纯子串匹配——列名常是"金额(元)"与用户问"营业额"这种同义不同字的关系；同义词表复用分析模块已有指标词，先内置一组医院财务词（收入/金额/费用/人次/病种/医保…）。

### 2026-08-06 V1 实现与踩坑（持续补充）

**已完成：**
- knowledge.rs 新模块：kb_learn（学习，增量 mtime+size）/ kb_status / kb_query（关键字+同义词打分）/ kb_clear。
- 前端侧边栏新增「🧠 知识库」入口（与智慧入口/结果中心平行），学习进度条（kb-progress 事件）、状态卡、口语查询表格。
- Rust 单测 6 例 + 前端测试全绿（73/78/37）+ CDP 端到端验证（学习真实文件 0.8s、查询「病种/医保/病人」命中）。
- 轻量解析：只统计列画像不全量存行，内存与行数无关；值类型自动识别（数值/日期/流水号/文本/空）。

**踩坑记录（重要）：**
1. **路径盘符大小写不一致导致「学习后库被清空」**：lib.rs 的 normalize_root_dir 把盘符统一小写（D:→d:），而 knowledge.rs 的 norm_path 一开始把盘符大写。学习命令先规范化目录（小写）→ WalkDir 产出的路径也是小写 → 入库 path 是小写；清理函数用 norm_path（大写）比对 still_exist → 永远不相等 → 刚写入的文件立刻被当「已删除」清掉。现象：进度说「学到 1 张表」，但状态栏和库里都是空的。修复：norm_path 改为与小写统一，并加注释「必须与 lib.rs 保持一致」。
2. **looks_like_date 每次调用都编译正则 → 学习大文件卡死**：单格循环里 regex::Regex::new 编译一次约几十微秒，110 万格 × 2 次 = 几十秒起步。修复：std::sync::OnceLock 静态只编译一次。教训：单元格级热路径严禁反复构造正则。
3. **进度统计漏加 columns_learned**：learn_one_file 只加了 files/sheets/rows，忘了列数累加 → 进度显示「0 列」。已补 sheets.iter().map(|s| s.columns.len()).sum()。
4. **regex crate 不支持前瞻断言**：本想用 (?!\d) 匹配「202601」六位年月，编译期直接报错。修复：改手工扫描 + 前后边界检查，并校验月份 1-12。
5. **测试切片污染**：知识库代码段放在「智能模式」注释前，被 multi-tab 测试的 eval 切片（start..end）卷入，escapeHtml/panelKb 等未定义 → 测试崩。修复：把知识库代码段移到文件末尾 __FS__ 钩子之前。

**V2 实现完成（2026-08-06）：**
- knowledge.rs 新增：kb_column_vectors / kb_meta 两张表；vectorize（增量：缺向量才嵌入，模型切换自动清旧向量）/ vector_status / query_semantic（余弦 + RRF 融合）/ rrf_fuse / blob 序列化；模型单例 kb_model()。
- lib.rs 新增命令：kb_vectorize（async + spawn_blocking，不卡 UI，kb-vector-progress 事件推送进度）/ kb_model_status；kb_query 改为 async 支持 semantic 开关。
- 前端 kb-panel 新增「③ 语义向量索引」区（模型选择 + 镜像输入 + 生成按钮 + 进度条 + 状态卡）与「🧠 语义搜索」勾选框。
- Rust 单测 33 通过（新增 RRF 融合 2 例 / 向量 BLOB 往返 / 列文本拼装 / 文件重学级联删向量）；前端测试 73/78/37 全绿。
- CDP 端到端验证（真实文件 2026年患者检查汇总.xlsx）：17 列向量化 0.25s；「病人有哪些类别」→ 病种列第 1（语义 0.57）；「医保」→ 医保列第 1（语义 0.60 + 关键字，RRF 88 分）；重复向量化幂等（0 嵌入 / 17 跳过）。

**V2 踩坑记录（重要）：**
1. **残留的 HF_ENDPOINT 会"劫持"后续下载（最坑）**：第一次用 hf-mirror.com 尝试失败后，第二次不传镜像时没有清除环境变量 → 长驻进程里 HF_ENDPOINT 仍是 hf-mirror → 每次都失败且错误信息只有 "Failed to retrieve onnx/model.onnx"。修复：空镜像时 std::env::remove_var("HF_ENDPOINT")。
2. **hf-mirror.com 与 hf-hub 0.5 不兼容**：hf-mirror 对 resolve 文件返回 308 → huggingface.co，且首响应不带 x-repo-commit / etag 头；hf-hub 的 metadata() 强制要求这些头 → MissingHeader 直接失败。结论：镜像字段保留（供其它合规镜像/内网源），默认走官方源（本机实测 94MB 约 90s 可下完）。
3. **下载中断 "request error: io: unexpected end of file"**：官方 CDN 连接偶发 TLS 断流；hf-hub 会保留 .part 续传，直接重试即可成功（实测第二次 73s 完成，其中大部分是续传）。
4. **async 命令不能把 tauri::State 移进 spawn_blocking**：模型单例改用全局 static OnceLock<Mutex<Option<TextEmbedding>>>，绕开 State<'r,T> 生命周期跨 await 的编译问题。
5. **模型缓存位置**：fastembed 的 pull_from_hf 优先读 HF_HOME 环境变量，其次才是 with_cache_dir；未设置 HF_HOME 时缓存在 AppData/knowledge/models（按 HF 标准 layouts/models--Xenova--bge-small-zh-v1.5/snapshots/... 存放），二次启动直接命中不重新下载。

**V2.1 交叉重排实现完成（2026-08-07，已提交）：**
- 原理：向量模型是"双塔"（query 与列文本各自编码再算余弦，只能粗看整体语义）；重排模型是"交叉编码器"（query 与列文本拼接后一次前向，能看词与词交互），排序更准。
- 模型：默认 `BGE-reranker-base`（BAAI/bge-reranker-base，中英，约 1.1GB）；可选 `BGE-reranker-v2-m3`（多语更强但约 2.3GB）。懒加载单例（与 embedding 模型同款全局 static 模式），首次下载走 hf-hub 缓存（`AppData/knowledge/models`），之后加载 <5 秒。
- 流程：query_semantic 先 RRF 粗排取 top-30 → 交叉编码器对这 30 个候选精排 → 按重排分数降序取 top-k；展示分数改用 sigmoid(重排logits)*100，命中原因追加「重排相关度 xx」。
- 前端：知识库页「🔁 交叉重排」区（模型选择 + 加载按钮 + 进度 + 状态卡），查询行新增「🔁 精排」勾选框；kb_query 新增 rerank 参数，kb_load_rerank / kb_rerank_status 新命令（已注册）。
- CDP 端到端验证（真实文件 17 列）：
  - 「医保」：无重排时 医保 88 分、备注/补助类型/红会金额 44-46 分误召回；重排后 医保 84 分稳居第一，误召回列掉到 4-7 分。
  - 「病人有哪些类别」：无重排 病种 47 分 + 家庭地址/性别/姓名 43-46 分混在一起；重排后 病种 64 分第一，身份列掉到 13-35。
  - 「联系电话」：无重排 家属电话/家庭地址 43-46 分误召回；重排后 联系电话 85 分第一，其余 0-22 分。
- Rust 单测 36 通过（新增 sigmoid 边界 / 精排顺序映射 / 无重排退化为粗排 3 例）；前端测试 73/78/37 全绿。

**V2.1 踩坑记录（重要）：**
1. **持锁调用状态查询导致自死锁，拖死整个 IPC（最坑）**：kb_load_rerank 在 spawn_blocking 里先 kb_reranker().lock()（握重排单例锁），加载完成后又调用 reranker_status()（内部再次 kb_reranker().lock()）——std Mutex 不可重入，同一线程二次加锁直接死锁。加载闭包永远不返回；随后任何**同步命令**（如 kb_rerank_status）在主线程上等这把锁 → 主线程被占死 → 整个 IPC 全挂（页面 JS 还能跑，但所有 invoke 无响应）。现象排查：TextRerank::try_new 明明成功（日志打印到 step3），进程 CPU 全闲、无网络连接，但所有命令超时。修复：持锁期间不调 reranker_status，直接构造 KbRerankStatus 返回并先 drop(guard)；同时把 kb_rerank_status 改 async，避免同步命令在主线程上等锁。
2. **bge-reranker-base 首次下载约 1.1GB**：本机官方源 40 分钟才下完（期间偶发断流，hf-hub 自动断点续传）；Content-Length 核对与官方一致（1,112,459,588 字节）。快照目录里 0 字节文件是 Windows 符号链接（ReparsePoint），不是损坏——hf-hub 在 Windows 上以相对路径 symlink 指向 blobs，属正常缓存结构。

**V2.2 扩展重排模型（INT8/FP16 自定义 ONNX，2026-08-07 已完成）：**
- 动机：软件要"开箱即用"地装在医院财务的普通电脑上，FP32 重排模型 1.1GB（v2-m3 甚至 2.3GB）下载/内存压力大；INT8 体积约 1/4、FP16 约 1/2。
- 新增模型矩阵：
  - `base-int8`：Xenova/bge-reranker-base 的 onnx/model_quantized.onnx（279,301,077 字节）——推荐默认，加载快、省内存；
  - `base-fp16`：同仓库 onnx/model_fp16.onnx（556,462,150 字节）——A/B 实测与 FP32 逐项一致，零精度损失；
  - `v2m3-int8`：tss-deposium/bge-reranker-v2-m3-onnx-int8 的 model_quantized.onnx（569,705,899 字节）——多语大模型量化版（尚未实测）；
  - FP32（base/v2m3）保留作回退。
- 实现：fastembed 的"自带模型"路径——`hf_hub::Cache::new(cache_dir)` + `ApiBuilder::from_cache` 下载（与 fastembed 内置模型共用同一缓存目录 AppData/knowledge/models、同一 HF_ENDPOINT 镜像逻辑），`OnnxSource::File(onnx_path)` + `TokenizerFiles`，`TextRerank::try_new_from_user_defined` 加载，options 用 builder：`RerankInitOptionsUserDefined::new().with_max_length(512).with_intra_threads(4)`。
- 词表从**同族官方仓库**（BAAI/bge-reranker-base 或 BAAI/bge-reranker-v2-m3）读取：与量化仓库词表一致，若用户已下载过 FP32 版则零网络。
- 前端：模型下拉新增 base-int8（推荐）/base-fp16/v2m3-int8 选项，进度提示与状态卡按模型动态显示体积（reranker_size_hint）；`kb_load_rerank` 修复"切换模型无效"（模型名不同则重载）。
- CDP A/B（真实文件 17 列，三组查询）：FP16 与 FP32 结果逐项一致；INT8 三组 top-1 均正确，但难负例置信度分离略降（「医保」补助类型 45 vs 36、「联系电话」家属电话 45 vs 22）——对"找最相关列"的核心场景影响可控。

**V2.2 踩坑记录：**
1. **`RerankInitOptionsUserDefined` 是 `#[non_exhaustive]`，不能结构体构造**：直接 `RerankInitOptionsUserDefined { execution_providers: vec![], max_length: 512, intra_threads: 4 }` 编译报 E0639（cannot create non-exhaustive struct）。且 `intra_threads` 字段类型是 `Option<usize>`（None=用满所有核）。修复：用 `RerankInitOptionsUserDefined::new().with_max_length(512).with_intra_threads(4)`。
2. **apply_patch 在 Windows 上的两种坑**：a) 管道 stdin 传补丁会被 codex 助手拒绝（要求 PATCH 参数）；b) `apply_patch.bat` 包装脚本经 cmd 传多行参数时换行会被截断，报"last line must be '*** End Patch'"。修复：直接调真实二进制 `codex.exe --codex-run-as-apply-patch <完整补丁字符串>`（PowerShell 传给 Rust 的 std::env::args 走 UTF-16，中文无损）。
3. **hf.co 直连 HEAD 快、下载慢**：API 元信息请求（/api/models）会 60s 超时，但 `resolve/main/<file>` 的 302 到 AWS CDN 后下载可达 1.15MB/s；hf-mirror.com 同样不稳定。结论：默认官方源 + hf-hub 断点续传即可，镜像字段仅作备用。
4. **hf_hub 下载无读超时，弱网下 metadata 请求无限挂起（最坑之二）**：ureq 默认没有读超时，连接静默断流时 `repo.get()` 永久卡住（实测 fp16 的 metadata 请求卡死 10+ 分钟，页面无任何报错、CPU 全闲）。修复：`hf_get_with_timeout` 分两段——先用**短超时（60s）做 metadata 预热**（这段连 huggingface.co 最容易挂），再走**长超时（大文件 30 分钟/小文件 5 分钟）的正式下载**；3 次自动重试，且**每次用全新 Api（全新 ureq 连接池）**绕开陈旧连接；若与"另一个后台线程正在下载同一文件"的 flock 冲突则等待 10s 再试。超时被丢弃的线程会继续在后台下载，重试时常能直接命中其完成的缓存。

**V2.3 BGE-M3 稀疏召回实验（2026-08-07）：**
- knowledge.rs：kb_column_vectors 新增 `sparse TEXT` 列（JSON 存 indices/values），老库启动时用 `PRAGMA table_info` 探测后 `ALTER TABLE` 迁移；新增 `KB_M3` 独立单例与 `load_m3_model`（下载 ONNX+词表到 `models/m3/`，用 `Bgem3Embedding::try_new_from_path` 直接读文件，省一半内存）；`vectorize_any` 抽公共内核，新增 `vectorize_m3`（batch 16，一次前向输出 dense+sparse）；新增 `query_semantic_m3`：**关键字 + 稠密余弦 + 稀疏词项命中 三路 RRF** 粗排 top-30 →（可选）交叉编码器精排 → 组装（why 含「词项命中 xx」）；新增 `rrf_fuse3` / `sparse_cosine` / `sparse_to_json` / `json_to_sparse`。
- lib.rs：`kb_vectorize` 按模型分支走 `vectorize_m3`；`kb_query` 按"上次向量化模型==m3"分支走 `query_semantic_m3`（懒加载 KB_M3），重排进度消息改用 `reranker_size_hint`。
- 前端：kb-model 下拉新增 `BGE-M3（实验：稠密+稀疏三路召回/约 2GB）` 选项；向量状态卡支持 m3 标签。
- Rust 单测 40 通过（新增稀疏 JSON 往返 / 稀疏余弦 / 三路 RRF 3 例）；前端测试 73/78/37 全绿。
- CDP 端到端验证（真实文件 17 列）：m3 向量化 17/17 列、1024 维、2.5s；数据库 sparse 列全部有值；三组查询（医保/病人有哪些类别/联系电话）**带精排时与 bge-small-zh + base 重排结果逐项完全一致**（医保84/补助36、病种64/性别35、联系电话85/家属22）；无精排时稀疏通道对词项精确命中查询加分明显（医保报销→医保 词项0.22、患者联系电话→联系电话 词项0.35），但纯语义问题「病人有哪些类别」m3 原始召回病种仅第 7（bge-small-zh 为第 1）。结论：BGE-M3 作为实验选项保留，默认仍 bge-small-zh。

**V2.3 踩坑记录（重要）：**
1. **HF 官方源网络极不稳定（本次最大外部阻力）**：huggingface.co 直连时通时断——实测能连续下载 176MB 后静默断流 3+ 分钟（读超时 3600s 兜底，期间"看起来"卡死），也可能整段不可达（`curl http=000` 秒断）；hf-mirror.com 依赖 HF 一起挂，ModelScope 全程在线但单连接仅 ~0.2MB/s 且**按 IP 限速**（4 路并行合计反而更低）。结论：官方源断点续传 + 长循环重试是唯一可行路径；本次用 8 路并行分段（hf_hub 不支持，自写 curl -r 分块）在 HF 挂掉时毫无收益，最终靠「curl -C - 断点续传 + 交替 hf-mirror/官方源 + 每 8s 重试」把 543MB 拉完。
2. **Start-Job 传数组参数被展开**：PowerShell `Start-Job -ArgumentList @('a','b')` 会把数组元素逐个绑定到 param($a,$b)，param 只写 $a 时 curl 只收到第一个 flag → `option -: is unknown`。修复：标量参数 + `$using:url` 捕获父作用域变量。
3. **curl --retry-all-errors 与 -C - 组合在 308 重定向下失败**：hf-mirror 先 308 跳官方源，带重试标志时 curl 丢掉续传偏移反复拿 0 字节。修复：去掉 --retry 标志，外层脚本循环驱动重试。
4. **经验：下载"看起来 0 增速"不一定是真卡死**：单流 curl 实际 1MB/s 运行中，45s 采样窗口恰好跨过一次断流导致误判为 0，过早杀掉了正常下载。教训：断流自恢复型的下载要多窗口采样或直接看进程网络连接再决定是否干预。

**V3 本地小模型解读实现完成（2026-08-07，7.1 最小可行版）：**
- 引擎：**llamafile-0.10.5-thin（40.4MB）**子进程 + OpenAI 兼容 `/v1/chat/completions`；模型 Qwen2.5-1.5B-Instruct Q4_K_M（1,117,320,736 字节 ≈ 1.04GiB）。
- knowledge.rs：`llm_status / llm_dir / download_llm / ensure_server / shutdown_llm / chat_completion / build_interpret_prompt / interpret`；下载走 **curl -C - 断点续传 + 多镜像自动切换**（用户镜像 → hf-mirror.com → 官方，ModelScope 特判 `/models/<repo>/resolve/master/<file>`）；引擎校验 MZ 头、模型校验 GGUF magic；服务固定 8081（探活复用）、线程数按逻辑 CPU 数（2~8）动态取、`CREATE_NO_WINDOW` 隐藏黑窗、日志写 server.log。
- **Job Object 保命**：子进程放进 KILL_ON_JOB_CLOSE 的 Job Object（windows-sys 0.52，需 Win32_System_JobObjects + Win32_System_Threading + Win32_Foundation + Win32_Security 四个 feature），应用崩溃/被任务管理器强杀时子进程自动终止——已用 Stop-Process -Force 实测：llamafile 1.2GB 进程随父进程一起消失，8081 释放。实现上先试 `CREATE_BREAKAWAY_FROM_JOB`（0x01000000）创建（父进程若在 Job 内需 breakaway 才能再分配），失败自动退回普通创建。
- lib.rs：`llm_status / llm_download / llm_interpret` 三条命令（async + spawn_blocking，进度走 `llm-progress` 事件）；run() 改为 build+run 回调，`RunEvent::Exit` 时 `shutdown_llm()`。
- 前端：kb-panel 新增「④ 本地智能解读」区——下载/检测按钮 + 镜像输入 + 进度条 + 问题输入 + 解读结果（状态卡区分 引擎/模型完整/模型部分/服务运行/Job 保护）。
- 实测：冷启动（含模型加载）约 30~40s；热服务一问 13~20s；输出按提示词约束为「结论+要点+建议」结构；示例问答「白内障患者的医保类型主要是哪些？」→「主要是居保」+ 建议补「补助类型」列。
- Rust 单测 42 通过（新增 模型下载 URL 拼装 / 解读提示词组装 2 例）；前端测试 73/78/37 全绿；CDP 端到端验证记录见 测试记录.md。

**V3 踩坑记录（重要，2026-08-07）：**
1. **官方 llama-server Windows 构建在本机全部启动即崩（0xC0000005）**：试了 b8121/b7603/b5079（含 noavx）官方 `win-cpu-x64`/`win-avx2-x64` 包，全部在 backend init 阶段崩溃，事件日志无 WER 记录、Defender 已关、无 AppInit_DLLs、VBS 开启——无法定位到具体原因；llamafile（Cosmopolitan 单文件 + 运行时指令集分派）在此机上完全正常 → 引擎定为 llamafile。这是"换引擎"级别的决策依据。
2. **llamafile thin 版就是 llama-server，不认 `--nobrowser`**：第一次启动 server.log 直接报 `error: invalid argument: --nobrowser` 退出。删除该参数后正常（它本身不会自动弹浏览器）。
3. **应用数据目录是 `%LOCALAPPDATA%\com.filesearcher.app` 而非 Roaming\file-searcher**：手动把模型下到错误目录，llm_status 一直显示"未下载"。核对 kb.db 位置后确认 `app_local_data_dir()` 解析路径，把断点文件 Move-Item 过去继续续传。
4. **windows-sys 0.52 的 JobObjects 结构体需要额外 feature**：`CreateJobObjectW` 要 `Win32_Security`，`JOBOBJECT_EXTENDED_LIMIT_INFORMATION` 要 `Win32_System_Threading`——只开 Win32_System_JobObjects 会 E0425。逐个 grep crate 源码的 `#[cfg(feature=...)]` 注释解决。
5. **hf-mirror 大文件下载 48% 后静默断流**：curl 进程退出（exit 非 0）文件不再增长；换 ModelScope（国内 CDN，单连接 ~3MB/s）续传完成。因此下载逻辑做成「多镜像自动切换 + 断点续传」，任何单一镜像失败都自动换源。
6. **Rust `#[cfg]` 不能直接用在表达式语句上**（E0658）：`#[cfg(not(windows))] child = ...;` 必须包成块 `#[cfg(not(windows))] { child = ...; }`；cfg 块内的绑定（let child）对外不可见，需在块外声明变量再赋值。

**V3 后续候选（7.2/7.3/7.4）：**

**V3 7.2 建议模式 AI 解读（2026-08-07 已完成）：**
- 需求：建议模式已能精确算出「目标指标画像 + 相关字段杠杆 + 分类贡献」，但输出是表格/JSON，财务人员想直接看到"下一步怎么办"。
- 实现：knowledge::interpret_recommendations(data_dir, question, result_json, progress) —— 把 analyze_recommendations 的精确结果 JSON 交给本地小模型（复用 ensure_server + chat_completion），提示词强调"数字全部来自软件精确计算，模型只负责翻译与排序建议"；lib.rs 新增 llm_recommendations 命令；前端建议模式新增「🤖 AI 解读」区（可选补充关注点 + 结果框），
unRecommendAi() 把最近一次建议结果（lastRecommendData）发给模型。
- 实测：红会金额 88025.68 / 白内障占 86% 等真实数字被模型正确引用并给出聚焦建议；回答遵循「先概括现状 → 关系最强的字段 → 分类贡献 → 3~5 条可执行建议」结构。

**V3 7.3 用户反馈语料（2026-08-07 已完成）：**
- 需求：为 V4 微调准备真实医院财务 Q&A 数据——用户对 AI 解读点👍/👎，把「问题 + 答案 + 评价」沉淀成本地语料。
- 实现：AppData/knowledge/feedback/feedback.jsonl（每行一条 JSON：{ts, source, question, answer, rating}，ISO8601 时间戳，UTF-8 追加写，量级小不引 SQLite）；knowledge::log_feedback / feedback_stats；lib.rs 新增 eedback_log / feedback_stats 命令；前端两个解读区（知识库④ + 建议模式 AI）解读成功后显示「👍 有用 / 👎 没用」，点击后状态栏与结果区提示"第 N 条反馈已保存到本地语料库"。
- 设计取舍：rating=1 是正样本、rating=0 是负样本，微调时按 rating 过滤；source 区分 kb/rec 方便分域微调；**隐私安全：只存问题与答案文本，绝不记录文件路径、患者姓名等原始数据**。
- 验证：Rust 单测 43 通过（新增 test_feedback_log_and_stats：写 2 条→统计→逐行解析字段）；CDP 端到端：模拟解读完成→反馈栏显示→点👍/👎→真实 JSONL 落盘内容正确。

**V3 7.4 语料反哺（2026-08-07 已完成）：**
- 需求：7.3 只解决了"收集"，要让语料真正变成微调数据（V4 前置）——一键把本地反馈导出成 LLaMA-Factory 可消费的格式。
- 实现：knowledge.rs 新增 feedback_export_alpaca（rating=1 的满意反馈 → [{instruction, input, output}] JSON，文件名 feedback_alpaca_<时间戳>.json）与 feedback_export_dpo（同一 source+question 同时有👍/👎 才组成 {instruction, input, chosen, rejected} 偏好对，文件名 feedback_dpo_<时间戳>.json）；FeedbackStats 扩展出 up/down/kb/rec 分布；lib.rs 注册 feedback_export_alpaca / feedback_export_dpo（async + spawn_blocking）；前端知识库④区新增「语料反哺」区（统计行 + 💾/🧬 两个导出按钮，选目录后导出，结果提示含文件路径）。
- 设计取舍：alpaca 单轮格式够用（当前是单轮问答，以后做"追问"再升级 sharegpt）；DPO 必须同题成对才导出（单边评价构不成偏好对）；导出文件名带时间戳不覆盖；空语料/无满意反馈/无成对反馈时返回明确中文错误提示。
- 验证：Rust 单测 45（44 通过 + 1 忽略，新增 test_feedback_export_alpaca_and_dpo：写 3 条（1 题两评+1 题单评）→ 统计分布断言 → alpaca 只含 2 条👍且字段齐全 → DPO 恰 1 对且 chosen/rejected 内容正确 → 清理）；前端测试 37/73/78 全绿；CDP 端到端：invoke 写 3 条反馈 → feedback_stats 返回 {count:3, up:2, down:1, kb:2, rec:1} → 导出 alpaca 2 条 / DPO 1 对 → 磁盘校验 JSON 内容 → 清理语料与临时目录。

**V3 7.5 导入微调模型（V4 闭环入口，2026-08-07 已完成）：**
- 需求：7.4 能导出微调语料，但训练好的 GGUF 还要手动复制进 llm 目录才生效——软件内应能一键「导入微调模型」并立即切换使用，闭环「导出语料 → 微调 → 导入 → 生效」。
- 实现：knowledge.rs 新增「激活模型」机制（active_model.json 记录当前使用的 GGUF 文件名；active_model_name / set_active_model_name 读写，临时文件+rename 原子替换；无配置或文件不存在自动回退默认模型，不会卡死）；llm_status 与 ensure_server 全部改为跟随激活模型（默认模型仍按已知大小判定完整，导入模型按 GGUF 魔数判定有效）；import_llm_model 校验（.gguf 后缀 / ≥1MB / 头 4 字节 "GGUF"）→ 复制为 finetuned-<时间戳>.gguf（不覆盖旧文件）→ 切换激活 → 服务在跑则重启加载；reset_llm_model 一键恢复默认；lib.rs 注册 llm_import_model / llm_reset_model（async + spawn_blocking）；前端④区新增「📥 导入微调模型」（文件对话框过滤 .gguf）与「↩ 恢复默认模型」（仅导入后显示），状态行展示当前模型文件名 + 🧪 微调模型标记。
- 设计取舍：激活模型以文件持久化（重启软件仍生效）；坏配置自动回退默认；复制后校验大小+魔数，失败即删残件。
- 验证：Rust 单测 47 通过（新增 test_active_model_config_roundtrip / test_is_valid_gguf_magic / test_import_llm_model_validation，只测"复制+配置"半程，避免单测依赖真实 llamafile 服务）；前端测试 198 全绿（新增 tests/llm-import.test.cjs 10 项状态行断言）；CDP 端到端：导入真实模型（1.1GB 复制 + 切激活）→ UI 状态行显示「🧪 当前为导入的微调模型」+ 重置按钮出现 → llm_interpret 用导入模型启动服务成功 → llm_reset_model 恢复默认并重启 → 清理测试文件恢复原状。

**V3 7.6 多轮追问（2026-08-07 已完成，版本 2.14.4）：**
- 需求：财务人员经常会"接着上一句问"（如先问"收入受什么影响？"再问"那住院呢？"），单轮问答每次都要重新描述背景，体验差且语料碎片化。
- 实现：
  - knowledge.rs：chat_completion 拆出多轮版 chat_completion_messages（messages 直接映射 OpenAI 格式，llamafile 原生支持）；interpret 增加 history 参数，新增 build_interpret_messages（system 人设 + 最近 3 轮问答 + 当前问题带字段清单，历史轮次不带字段避免上下文爆炸）；parse_history_pairs 把前端扁平 [{role,content}] 还原成 (问题,回答) 对（只保留完整轮次、丢弃末尾当前问题、最多 3 轮）。
  - 反馈升级：log_feedback 增加 history 参数，带历史时写入 conversation 字段（[[q,a],...]），空历史不写保持老格式兼容；新增 feedback_export_sharegpt 导出多轮对话（sharegpt 格式，LLaMA-Factory 可直接消费），语料反哺区新增「💬 导出多轮对话（sharegpt）」按钮；training/dataset_info.json 登记 feedback_sharegpt key。
  - 前端：知识库④区每标签页独立维护对话历史（WeakMap 以结果容器为键，多标签互不串扰）；解读成功才把该轮追加进历史（失败重试不会污染上下文）；结果区改为"问/答"气泡式对话流；新增「🔄 新对话」按钮一键清空；反馈时把当前轮之前的历史一并存入语料库。
- 验证：Rust 单测 51 通过（新增 test_parse_history_pairs / test_build_interpret_messages_history / test_feedback_log_with_conversation / test_feedback_export_sharegpt）；前端测试 210 全绿（新增 tests/llm-multiturn.test.cjs 12 项：渲染顺序/转义/历史截取）；CDP 端到端：第一问"门诊收入受什么影响" → 第二问带历史"具体哪些病种贡献最大"（模型结合上一轮病种上下文回答）→ feedback_log 带历史落盘含 conversation → sharegpt 导出 4 条轮次（历史 2 + 当前 2）内容正确 → 清理测试数据。
- 踩坑：build_interpret_messages 里 `take(6)` 本意是"最近 3 轮"，但迭代对象是"问答对"（1 对 = 2 条消息），take(6) 会保留全部 4 轮 → 单测断言 8 条失败暴露，改为 take(3) 后通过——**对"条/对"的单位换算要写单测兜底**。

**V3 踩坑记录（补，2026-08-07 前端验证）：**
7. **改前端代码后 CDP 验证"没生效"**：Tauri 会把 rontendDist（../src）**压缩嵌入到编译出的 exe 里**，直接跑 debug exe 时页面内容来自二进制内的旧副本——只改 src 目录不重新 cargo build 是无效的。排查时在 exe 里 grep 不到中文（brotli 压缩了），误判为 WebView2 缓存，浪费了时间。正确流程：**改前端 → cargo build → 重启 exe → CDP 验证**。
8. **tauri://localhost 的 JS 模块会被 WebView2 缓存**：即使重编译嵌入新 HTML，若 script 标签 URL 不变（main.js），同一用户数据目录下可能继续用旧模块。稳妥做法：index.html 的 script 标签带版本号查询参数（main.js?v=YYYYMMDD-xx），每次前端改动同步递增——已在 index.html 注释里写明该约定。
9. **智慧入口 CDP 驱动不能用全局变量（main.js 是 type="module"）**：脚本以 `<script type="module">` 加载，顶层 const/function 是模块作用域，CDP `Runtime.evaluate` 里 `typeof switchMode` 全是 undefined（页面 DOM 正常、window.__TAURI__ 正常，容易误判"JS 没加载"）。验证只能**纯 DOM 事件驱动**（点侧边栏/卡片 → 填 input 后 dispatch `input` 事件 → 点下一步 → 读 `#tab-list` 新标签 → 点标签读 `#guide-content` 文本）。
10. **v2.3 重合检查靠"用户工作习惯"暴露缺口**：用户平时搜索都限制 D 列（姓名列），智慧入口改造时把 v2.3 引导里的「指定列 / 指定表」步骤删了，导致区域关键字全列搜索（慢且会被其它列干扰，如"陈银"误命中"陈银法"）。修复时对照 v2.3 引导补回 `scope` 步骤（指定列/指定表）+ `link` 关联校验步骤（源文件列用**列字母**更稳——`read_keywords_with_link` 的列名解析只读第 1 行，像 004 这种表头在第 3 行的文件，填列名会报"找不到关联列"）。

## 四·补 V4 UI 极简主义改造记录（2026-08-07，v2.15.0）

> 用户反馈「前端 AI 味太重」，要求学习前端设计 skill 后在**不破坏功能交互**的前提下全方位改造 UI（优雅极简主义）。

### 4.1 学习资料与下载的 skill

用户提供了三个学习链接（CSDN / 知乎 / 空厂），并让下载一些 skill：
- 已通读 CSDN 文章（核心方法论：① 用 frontend-design skill 注入设计规则 ② 用 coolors 选专业配色并强制遵循 ③ 明确风格方向如 Minimalism；AI 味特征 = 紫蓝渐变、统一 8px 圆角卡片、左右分栏、Inter 字体、Emoji 凑图标）。
- 知乎（403）与空厂（超时）无法直读，通过 search 确认主题为「让 AI 学会设计的开源 skill」并找到对应项目。
- 已下载安装（npx skills add，纯指令型，无需外部服务）：
  - **superdesign**（superdesigndev/superdesign-skill）：设计灵感 + 设计系统提取，但强依赖外部 CLI/登录，本改造未直接使用；
  - **impeccable**（pbakaus/impeccable）：60 条确定性「AI 味检测规则」+ 23 个设计命令（audit/polish/typeset/layout…），本次审计方法论的来源；
  - **avoid-ai-design**（funboy322/avoid-ai-design）：审计 + 重写流程，P0/P1/P2 分级（P0=普通人一眼认出 AI 做，P1=设计师能看出，P2=工艺打磨缺失）。
- 安装位置：项目 `D:\file_searcher\.agents\skills\` + 用户级 `C:\Users\Huawei\.codex\skills\`（两个 skill 已复制到用户级，其它项目也能用）。

### 4.2 改造前审计（AI 味清单）

- P0：splash 紫蓝渐变 + 渐变文字；主按钮 `linear-gradient(135deg,#0284c7,#38bdf8)`；excel 表头渐变；guide 步骤点渐变。
- P0：全站彩色 emoji 图标（侧边栏/顶栏/按钮/标题/动态状态，main.js 内 400+ 处）。
- P0/P1：字体栈里带 Inter；主色为企业蓝（默认蓝按钮）；进度条 4 种颜色（蓝/紫/绿/粉）各管一段。
- P1：guide-summary 亮绿卡片；批量卡片 hover 阴影加深；batch-header 亮蓝标题；tab 激活阴影。

### 4.3 改造内容（只动视觉，交互零改动）

- **调色板重构**：暖白中性灰阶（`#f6f6f4` 主背景 / `#ffffff` 表面 / `#1c1c1a` 近黑文字）+ 单一墨绿强调（浅色 `#2f6b58`、深色 `#83bfa8`）；深色主题同步换为暖黑；侧边栏换暖黑 `#1b1b19` 并加左侧激活指示条（inset 3px accent）。
- **去渐变**：splash 改纯色 + 文字字距动画；按钮/表头/步骤点全部改实色。
- **图标**：index.html 结构性 emoji 全部换为**线形内联 SVG**（stroke=currentColor）；main.js 动态图标/状态符号统一换为**文本几何符号**（📊→▤、📈→↗、🎯→◎、✅→✓、❌→✕、🚀→▶、🤖→✳、💡→✦…）；模板文字骨架去掉 emoji（「目标：↗ 相关性分析」）。
- **字体**：去掉 Inter，改系统中文字体栈；圆角收敛 6/8/12px；阴影全部减到极轻。
- **主题切换按钮 / 分离窗口按钮**：main.js 用 `textContent` 覆盖 HTML 里的 SVG → 统一改纯文字，避免图标被清掉。

### 4.4 踩坑记录（重要）

1. **改 UI 文本后测试断言没同步（8+1 个测试失败）**：llm-import / llm-multiturn / template 测试里硬编码了旧 emoji 状态文案（`'目标：📈 相关性分析'`、`/🧑 问：/g`、`'✅ 引擎已下载'`），全局替换 emoji 后断言失配。教训：**改用户可见文本时，先 rg 测试目录里的同款文案一并更新**。
2. **main.js 的 `textContent` 赋值会清掉 index.html 里新加的 SVG**：主题按钮 / 分离窗口标题与合并按钮被 JS 用 `textContent` 重写（L1182 / L734 / L747），把「SVG+文字」覆盖成纯文本。教训：**给静态 HTML 加 SVG 后，必须检查 main.js 里对同一元素的所有 textContent/innerHTML 赋值点**。
3. **emoji 正则拆分出游离变体选择符 U+FE0F**：`✏️`/☀️ 等含 VS16 的 emoji 在全局替换时被拆出 42 个独立的 U+FE0F 字符残留，最终又扫一遍删除。教训：替换 emoji 后要用正则再扫一次 `\uFE0F`。
4. **`.tpl-feature-icon` 等几何符号字体渲染**：换成 Unicode 几何符号（⌕/⌘/∑/↗…）后用 CDP 确认以文本渲染（Windows Segoe UI 默认文本形），未出现 emoji 化。

### 4.5 用户反馈迭代（v2.15.0 追加）

1. **颜色太灰暗 → 淡绿淡蓝清新系**：暖白灰 #f6f6f4 + 墨绿 #2f6b58 换成淡蓝绿背景（#eaf3f5）+ 青绿强调（#0f9287，深色 #43c9b4），侧边栏同步换深蓝绿黑（#16333b）；文字保持深蓝黑保证对比度。
2. **去掉顶部 Flash Searcher 与版本号**：topbar-brand 只保留闪电 logo；sidebar-footer 版本号更新为 v2.15.0。
3. **顶部三个按钮迁入新「设置」界面**：新增 `#settings-panel`（深色模式 / 清空索引 / 使用帮助 三个设置项），入口为侧边栏下方的 sliders 设置图标（`#sidebar-settings`）。
4. **设置改为标签页模式 + 界面清理（用户反馈第二轮）**：主窗口顶部栏整行删除（闪电 logo 彻底移除）；侧边栏顶部闪电 logo 换成虚拟用户头像（`.sidebar-avatar`，44px 圆形，纯展示无功能）；侧边栏版本号删除并放入设置面板「关于」项（v2.15.0）；`MODE_META` 新增 `settings` 模式（图标 `⚙︎` 带 VS15 强制文本渲染）——设置现在是独立标签页，点击侧边栏设置图标走 `openTab('settings')`，修复了之前「点设置后切到模板模式无反应」（当时 settings 只切面板不改 activeTab，focusTab 判定 prev.mode === tab.mode 跳过 switchMode）。
5. **浅蓝 → 蓝色（用户反馈第四轮）**：浅色主题主背景由纯浅蓝 #e9f1f8 加深为蓝色 #cfdff2，联动次背景 #bcd2e8（tab 栏/表头）、悬停 #e2ecf8、激活 #b3cde6、边框 #a8c2da，主背景 → 次背景 → 表面(卡片) → 边框 四层层次保留；侧边栏与深色主题不动。
6. **蓝色区域更多 + 智慧卡片蓝→白渐变（用户反馈第五轮，最终版）**：新增 `--card-gradient` 系列渐变变量（浅色 #d3e3f3→白 / 深色 #24404c→#1b2f3a），应用于模板功能卡（`.tpl-feature-card` 强渐变）、字段卡（`.tpl-card`）与结果条目（`.center-item` 柔和渐变）、搜索面板（`.search-panel` 淡渐变）；方向定为**右下蓝→左上白（315deg）**，颜色过渡更淡更平滑（用户三次调整：左上→右下 → 左→右 → 右下→左上）；侧边栏与深色主题不变。

### 4.6 验证结果

- 前端测试 226 → 226 全绿（5 个测试文件 0 失败；multi-tab 测试桩补 `panelSettings`）。
- 用户反馈第三轮（主窗口配色）：浅色主题主背景由淡蓝绿 #eaf3f5 改纯浅蓝 #e9f1f8（次背景 #dbe6f0）；**默认主题与备选主题互换**——默认深色（#0f1d26 深蓝黑），浅色为可切换备选；层次感增强：卡片类（tpl-feature-card / tpl-card / center-item）从主背景改为表面色（浅色白 / 深色 #1e333d），与主背景、次背景（tab 栏）形成清晰三层；侧边栏配色保持不变。
- 用户反馈第四轮（浅蓝 → 蓝色）：浅色主题主背景 #cfdff2（CDP 实测 rgb(207,223,242)），次背景 #bcd2e8，卡片保持白色表面色，四层层次仍在；侧边栏 #16333b / 深色主题 #0f1d26 不变；前端缓存版本号 20260807-85 → 20260807-86，重建后 CDP 确认 styles.css 与 main.js 均已加载新版本。
- 用户反馈第五轮（蓝→白渐变，最终版）：智慧卡片 / 字段卡 / 结果条目 / 搜索面板启用 315deg 渐变（右下蓝 → 左上白），颜色更淡更平滑；CDP 实测浅色 feature-card `linear-gradient(315deg, rgb(211,227,243) → rgb(255,255,255))`、深色 `rgb(36,64,76) → rgb(27,47,58)`；前端缓存版本号最终 20260807-89。
- CDP 端到端验证：面板切换、模板卡片（11 个、几何图标）、主题切换、新建标签菜单（▦ 模板模式 / ≡ 结果中心）、presence 引导渲染（无 emoji）、深色主题颜色全部正常。
- 残留审计：全站已无 AI 味紫蓝渐变与多彩装饰；卡片类改为用户要求的淡蓝→白渐变（315deg，见第五轮）；剩余「emoji」仅为文本符号（✓/✕/✦/✳/⚠）。

## 五、联网学习笔记（2026-08-06，fastembed-rs 进阶 / 本地向量库 / 本地 LLM 生态）

> 依据用户规则持续联网学习并整理，供后续功能直接落地。

### 5.1 fastembed-rs（本地已装 5.17.4）重排（cross-encoder）能力 ✅ 已核对源码并落地（V2.1）
- **TextRerank**：`TextRerank::try_new(RerankInitOptions::new(RerankerModel::xxx).with_cache_dir(..).with_show_download_progress(true))`。
- `rerank(query, documents, return_documents, batch_size) -> Vec<RerankResult>`：**直接返回按分数降序的候选**，`RerankResult{ document, score, index }`，index 是候选列表下标。
- 内置模型（src/models/reranking.rs 核对）：
  - `BGERerankerBase`（BAAI/bge-reranker-base，中英，onnx/model.onnx）——中文默认首选
  - `BGERerankerV2M3`（rozgo/bge-reranker-v2-m3，多语更强但更大，model.onnx + model.onnx.data）
  - `JINARerankerV1TurboEn`（仅英文）
  - `JINARerankerV2BaseMultiligual`（多语）
- 与 embedding 不同：重排是交叉编码器，query 与每篇文档拼接后一次前向，分数是 logits（可为负），展示时用 sigmoid 映射到 0-1。**用法建议**：先 RRF/粗排取 top-N（如 30），再重排精排取 top-k，避免对全部列跑重排（列多时太慢）。

### 5.2 BGE-M3 联合嵌入（Joint Embedding）✅ 已落地为 V2.3 实验选项
- `Bgem3Embedding`（gpahal/bge-m3-onnx-int8，1024 维，单次前向同时输出 **dense + sparse + ColBERT**）：稠密向量管语义、稀疏向量管词项精确命中、ColBERT 管 token 级细粒度相似度。
- 意义：中文场景"词项精确命中"比纯稠密更稳（如"医保报销"与"医保"），可在 V2.2 用稀疏部分做词项召回，与稠密+关键字三路 RRF。
- 代价：模型实际 **543MB（INT8）**，比预想 2GB 小很多；内存占用仍比 bge-small-zh 大数倍，首次下载受 HF 网络稳定性影响大；ONNX 量化版为社区转换。实测：带精排结果与 bge-small-zh 完全一致、稀疏通道对词项精确命中查询加分，但纯语义问题无精排时略逊——故保留为实验选项，默认仍 bge-small-zh。
- fastembed-rs 5.17.4 API（已核对 tests/bgem3.rs 源码）：
  - `Bgem3Embedding::try_new(Bgem3InitOptions::new(Bgem3Model::BGEM3Q).with_cache_dir(..))` 或自带模型 `try_new_from_user_defined(UserDefinedBgem3Model::new(onnx_bytes, TokenizerFiles), InitOptionsUserDefined::default())`——注意 UserDefinedBgem3Model 收的是**内存字节**（Vec<u8>），与重排的 OnnxSource::File 不同。
  - `embed(sentences, batch_size) -> Bgem3EmbeddingOutput { dense: Vec<Vec<f32>>, sparse: Vec<SparseEmbedding>, colbert }`；`SparseEmbedding { indices: Vec<usize>, values: Vec<f32> }`。
  - 稀疏相似度可直接用「query 稀疏向量 与 列稀疏向量 的 token 交集加权和」（等价于词项精确命中的 soft 匹配），再与 dense 余弦、V1 关键字打分做三路 RRF。
  - 落地建议（V2.3 候选）：向量表加 sparse 列（JSON 存 indices/values），或复用现有列向量表换新模型重算；查询时三路 RRF 后再走 V2.1 交叉重排精排。

### 5.3 本地语义文件搜索参考项目
- **vecDir**（Tauri + Rust + sqlite-vec 的本地语义文件搜索）：与本项目技术栈（Tauri/Rust/SQLite）几乎一致，验证了"本地向量检索 = SQLite + ONNX embedding"这条路完全可行。
- **sqlite-vec / sqlite-vector-rs**：SQLite 官方生态向量扩展；V2 暂用 Rust 内存余弦（列数通常 < 千级，够快），若列数上万再迁移到 sqlite-vec。
- **fastembed README 提示**：官方建议文档加 `passage:` 前缀、query 加 `query:` 前缀以提升检索一致性；但 bge-zh 中文社区实践通常不加，需实测对比——V2 当前未加前缀，实测效果已可用。

### 5.4 本地财务 LLM 生态（V3 备选）
- **llama.cpp GGUF 量化**：1.5B~3B 中文模型（如 Qwen2.5-1.5B-Instruct 的 Q4_K_M 约 1GB）可在普通电脑 CPU 上跑，"翻译+解读"而不负责计算，与 TableLLM/SpreadsheetAgent 的"模型翻译、引擎计算"分工一致。
- **Ollama / LM Studio**：成熟的本地模型运行时，可通过 HTTP API 从 Tauri 侧调用，省去自己集成 llama.cpp 的工程量；缺点是用户机器要另装软件（与"开箱即用"目标冲突，打包内置 llama.cpp 为优先）。
- 下一功能优先做 **BGE-reranker 精排**（改动小、直接提升 V2 检索准确率），再做 BGE-M3 稀疏召回实验，最后才上 V3 LLM 解读。

### 5.5 V3 本地小模型接入方案调研（2026-08-06，已定稿）

> 目标：让软件在"完全离线、开箱即用"的前提下，对知识库检索结果做**财务解读**（把命中列/样例翻译成大白话建议），不负责数值计算（计算仍由现有引擎做）。

#### 方案对比（Rust 集成本地 GGUF 模型的四种路径）

| 方案 | 做法 | 优点 | 缺点 | 结论 |
| --- | --- | --- | --- | --- |
| A. `llama-cpp-rs`（eugenehp，紧跟上游 b10209） | 编译期把 llama.cpp 编进 Rust | 无子进程、调用零开销、Sampler API 新 | 首次编译要 CMake+构建 llama.cpp（几十分钟）；绑定随上游频繁变动；Windows 工具链要求高 | 备选，不做首选 |
| B. **`llamafile.exe` 子进程 + OpenAI 兼容 HTTP（✅ 已落地 V3）** | 下载 Mozilla-Ocho 的 `llamafile.exe`（thin 版 40MB，自包含 llama-server），spawn 为子进程，Rust 用轻量 HTTP 客户端调 `/v1/chat/completions` | 单文件、跨机器兼容性最好（实测本机官方 llama-server 全崩、llamafile 正常）；接口稳定（OpenAI 兼容）；Rust 侧只加一个轻量 HTTP 依赖 | 需多维护一个 exe + 模型文件；首次加载模型有数秒延迟 | **首选（已实现）**：最贴近"开箱即用"，以后想换 Ollama/LM Studio 只要改 URL |
| C. `gguf-runner` / `llama-crab` | 高级封装 crate | 代码少 | 更新慢、中文社区案例少、遇到 bug 难修 | 观望，不采用 |
| D. Ollama / LM Studio | 另装一个运行时 | 最省事、有模型管理 UI | 用户要装第三方软件，违背开箱即用；打包分发麻烦 | 仅作"高级玩家"旁路，软件内置仍走方案B |

#### 模型选型（GGUF 量化）
- **首选 Qwen2.5-1.5B-Instruct-GGUF（Q4_K_M，实测文件 1,117,320,736 字节 ≈ 1.04GiB）**：1.5B 是"能跟随指令 + 输出可靠结构化文本"的最小甜点（0.5B 会循环、忽略格式要求）；32768 token 上下文；Q4_K_M 是体积/质量平衡点；Qwen 官方发布、Apache-2.0、中文好。
- 内存允许（≥8GB）时可换 **Qwen2.5-3B-Instruct Q4_K_M（≈1.9GB）**，解读质量更高；再往上 7B 在普通财务电脑 CPU 上就明显慢了。
- 定位：模型只做"翻译/解读/建议"，不做算术——所有数字结论仍由软件现有引擎计算后拼进提示词，避免幻觉。
- 模型来源仓库：`Qwen/Qwen2.5-1.5B-Instruct-GGUF`（官方）或 `lmstudio-community/Qwen2.5-1.5B-Instruct-GGUF`（社区打包，下载更稳）。

#### llamafile 关键参数（Windows，V3 落地实参）
- 下载 `llamafile-0.10.5-thin`（约 40MB，来自 `Mozilla-Ocho/llamafile` release）。
- 启动：`llamafile.exe -m <model.gguf> --host 127.0.0.1 --port 8081 -c 4096 --nobrowser --log-disable`。
- 就绪探测：轮询 `GET /v1/models`，200 即就绪；模型加载首次要几秒~十几秒。
- Rust 侧调用：`POST /v1/chat/completions`，body 与 OpenAI 一致（model 名随便填、messages、temperature、max_tokens）。
- 隐藏窗口：`std::os::windows::process::CommandExt` + `CREATE_NO_WINDOW`（0x08000000），避免弹出黑框。
- 多实例安全：固定端口 8081，若端口被占说明已有实例在跑，直接复用；进程退出时子进程一并回收。

#### ⚠️ 踩坑记录（为什么从官方 llama-server 换成了 llamafile）
- 官方 llama.cpp 最新 release（b10297 等）已**不再发布** Windows CPU 预编译包（只留 CUDA 运行时包）；
  旧版本（b8121 / b7603 / b5079 / noavx）虽有 `win-cpu-x64` / `win-avx2-x64` 包，但在本机
  （Windows 10 19041，i7-10510U，开 Hyper-V/VBS）**全部启动即 0xC0000005 崩溃**，连 noavx 版也崩，
  且事件日志无 WER 记录，排除 AV 干扰后确认是官方构建与该机环境的兼容问题。
- 换 **llamafile**（Cosmopolitan 单文件，运行时 CPU 指令集分派）后 `--version`、模型推理、`/v1/models`、
  `/v1/chat/completions` 全部正常，跨机器兼容性最好 → 定为 V3 引擎。
- HF 直连下载 1GB 级文件经常超时（120s 都下不完 1MB 模型），必须走镜像（`hf-mirror.com`）+
  `curl -L -C -`（断点续传）；软件内下载逻辑已内置这两点。

#### 落地顺序（V3 分三步，与"一次一个功能"节奏一致）
1. **✅ 检索结果本地解读（V3 最小可行版，2026-08-06 已完成）**：知识库面板新增"④ 本地智能解读"区 →
   输入问题 → 内部先跑现有语义检索取 top-N 命中列 → 拼成"医院财务分析助手"提示词 →
   调 llamafile（Qwen2.5-1.5B）→ 返回大白话解读（含引用的列名/样例）。附带的下载流程：
   一键下载引擎+模型（断点续传 + 镜像），后台线程执行，进度走 `llm-progress` 事件；
   解读时 `ensure_server` 自动拉起/复用 8081 服务，应用退出时 `RunEvent::Exit` 钩子回收子进程。
2. ✅ 建议模式本地解读（2026-08-07 已完成）：把「建议模式」的指标分析结果交给本地 LLM 生成"下一步怎么办"（V3 7.2）。
3. ✅ 用户反馈语料（2026-08-07 已完成）：把用户的提问 + 满意的答案存成本地语料（V3 7.3）+ 导出成 alpaca/DPO 微调数据（V3 7.4），供以后微调（V4 候选）。

### 5.6 V4 微调链路调研（2026-08-07 联网学习，为"语料反哺微调"做准备）

> 依据用户规则持续联网学习。目标：把 7.3 收集的本地反馈语料（👍/👎 偏好对）真正反哺回本地小模型，
> 形成「用户用得越多 → 模型越懂这家医院的财务口径」的自进化闭环。以下全部来自 LLaMA-Factory 官方文档、
> Qwen 官方训练文档（qwen.readthedocs.io）、Unsloth 官方仓库、Microsoft SheetBrain 论文与 RUCKBReasoning 项目。

#### 一、微调框架选型（三选一，已按"消费级电脑可跑"排序）
- **LLaMA-Factory（首选学习对象）**：Datawhale 出品的全流程微调框架，支持 LoRA / QLoRA / DoRA / GaLore /
  DPO / PPO / KTO；安装 `pip install -e .[metrics]`，起界面 `llamafactory-cli webui`（或 `llamafactory-cli train` 命令行）。
  数据集放 `data/` 目录并登记到 `data/dataset_info.json`，即可被训练器引用——这是它最方便的一点。
- **Unsloth（速度最快）**：官方宣称 LoRA/QLoRA 训练速度快 2~5 倍、显存省 70%+；消费级 **4GB 显存即可微调
  Qwen2.5-1.5B**；训练完可直接 `save_pretrained_gguf` 导出 GGUF 供 CPU/llamafile 推理——正好接上我们 V3 的
  llamafile 引擎链路。缺点：对 CUDA 版本敏感，纯 CPU 机器无法训练（只能推理）。
- **Axolotl / TRL**：TRL 是 HuggingFace 官方偏好对齐库（DPO 的 `DPOTrainer` 就在这里），Axolotl 偏工程化配置。
  若以后要更细粒度控制，再引入 TRL。

#### 二、语料格式（关键：7.3 的 feedback.jsonl 如何转换）
- **alpaca 格式**（单轮指令，最适合我们"财务问答"）：每行/每条 JSON 三个字段
  `{"instruction": "问题", "input": "（可空，用于附带上文）", "output": "答案"}`；
  多条包成数组存成 `xxx.json`，在 `dataset_info.json` 里登记 `{"xxx": {"file_name": "xxx.json", "columns": {"prompt": "instruction", "query": "input", "response": "output"}, "formatting": "alpaca"}}`。
- **sharegpt 格式**（多轮对话）：`{"conversations": [{"from": "human", "value": "问题"}, {"from": "gpt", "value": "答案"}]}`；
  我们目前是单轮问答，用 alpaca 即可，以后做"追问"再升级 sharegpt。
- **转换规则**：feedback.jsonl 单条 `{question, answer, rating}` → rating=1 的生成一条 alpaca
  （instruction=question, output=answer）；rating=0 的不进 SFT 训练集，而是进 **DPO 的 rejected** 一侧。

#### 三、DPO 偏好对齐（正好对应我们的👍/👎）
- DPO 训练样本是 `{prompt, chosen, rejected}` 三元组：同一问题下，用户点👍的答案是 chosen（被选中的好答案），
  点👎的答案是 rejected（被拒绝的差答案）——模型被训练成"更喜欢 chosen、更不喜欢 rejected"。
- LLaMA-Factory 里 DPO 的配置：`pref_beta 0.1`、lr 1e-4、epochs 3、`cutoff_len 2048`、`per_device_train_batch_size 1`
  + `gradient_accumulation_steps 16`、`lora_rank 8 / lora_alpha 16`、`chat_template qwen`（Qwen 官方文档确认这套参数）。
- 现实约束：DPO 需要同一 prompt 有成对的正负样本。初期语料少，可以先只做 **SFT（只用 👍 样本微调）**，
  攒够同题正反对后再跑 DPO。

#### 四、垂直领域微调先例（医疗/金融都有成熟路线）
- 医疗/金融做 LoRA/QLoRA 微调 Qwen 系模型已有大量论文与开源实战（如 Qwen2.5 医疗微调、金融财报问答微调）。
- 关键共识：**垂直微调不是让模型变聪明，而是让模型熟悉领域术语与回答风格**；数值计算仍然交给确定性引擎，
  模型只负责"翻译与建议"——这与我们 V3 的定位（引擎精确计算 + 模型翻译）完全一致。

#### 五、表格智能参考项目（与我们"分析 Excel"使命直接相关）
- **SheetBrain（Microsoft，2025-09）**：把 Excel 智能体拆成三阶段 **Understand（理解表格结构）→ Execute（执行确定性
  计算/操作）→ Validate（校验结果）**，与我们「现有引擎做精确计算 + 本地模型做理解/翻译」的架构不谋而合；
  后续可参考它的"结构理解"做法增强 V1 知识库画像。
- **TableLLM（RUCKBReasoning）**：专为表格数据操纵设计的 LLM（真实办公场景定位），研究它对"表格操作指令 → 代码/动作"
  的映射方式，可用于未来"用户口述 → 自动生成分析步骤"。

#### 六、部署链路（微调完如何回到本软件）
- 训练（有 GPU 的机器/云）：LLaMA-Factory 或 Unsloth 对 Qwen2.5-1.5B 做 LoRA/QLoRA SFT（+后续 DPO）。
- 合并 + 量化：LoRA 权重合并回基座 → 用 llama.cpp 的 `convert_hf_to_gguf.py` + `llama-quantize` 转 Q4_K_M。
- 回到本软件：替换 `%LOCALAPPDATA%\com.filesearcher.app\knowledge\llm\` 下的 GGUF（或软件内提供"导入微调模型"入口），
  llamafile 引擎无需改动（OpenAI 兼容接口不变）。
- 版本管理：导出模型时带上"训练语料条数/日期/rating 分布"元数据，方便对比哪个版本效果好。

#### 七、下一步落地（7.4，与 7.3 无缝衔接）
1. 知识库面板④区加「💾 导出微调语料」按钮：把 feedback.jsonl 过滤 rating=1 → 转 alpaca JSON（instruction=question,
   output=answer）导出到用户选的目录；顺带显示语料统计（总条数 / 👍数 / 👎数 / kb 与 rec 分布）。
2. 后端新增 `feedback_export_alpaca` 命令（spawn_blocking，量大不卡 UI）；统计里拆出赞踩分布。
3. 以后微调脚本直接消费导出的 alpaca JSON，用 LLaMA-Factory 一键训练 → GGUF → 导入软件。

#### 八、实操核验补充（2026-08-07 二次联网：Datawhale base-llm 第12章 + LLaMA-Factory 官方 RAY 示例）
- **Datawhale base-llm 第 12 章（LLaMA-Factory 全流程）已确认**：安装 `pip install -e .[metrics]`；起界面
  `llamafactory-cli webui`；命令行训练 `llamafactory-cli train <yaml>`；DPO 在 WebUI 的 **Stage 下拉选 DPO**，
  自带 `dpo_zh_demo` 演示数据集，可先跑通整条流程再换成自己的语料。
- **官方 examples 的 qwen2.5 dpo yaml 已确认**：`pref_beta: 0.1`（KL 惩罚强度官方参考值）、`pref_loss: sigmoid`。
- **与 `training/` 脚手架一一对应**：
  - `training/dataset_info.json`：登记 `feedback_alpaca` / `feedback_dpo` 两个数据集 key（columns 映射 prompt/query/response 与 chosen/rejected）。
  - `training/sft_lora_qwen25_15b.yaml` / `training/dpo_lora_qwen25_15b.yaml`：开箱即用的 LLaMA-Factory 配置（Qwen2.5-1.5B、LoRA rank 8、lr 1e-4、epochs 3、QLoRA 4bit、cutoff 2048）。
  - `training/export_gguf.ps1`：训练完后 合并 LoRA → 转 GGUF → 复制到 `%LOCALAPPDATA%\com.filesearcher.app\knowledge\llm\`，软件重启即换上新模型。
- **踩坑预登记**：LLaMA-Factory 版本迭代快，`examples/` 里 yaml 文件名随版本变（qwen2_5 → qwen3），开训前先
  `llamafactory-cli version` 对照官方 examples；DPO 语料必须同题正反对成对，否则训练器报数据错误。

#### 九、Windows 实操细节补充（2026-08-07 三次联网：LlamaFactory QLoRA SFT 实操指南）
- **真实机器已跑通**：Windows 11 + RTX 5060 Ti 16GB + Qwen2.5-0.5B-Instruct，QLoRA 4bit NF4 + 双量化
  （`quantization_type: nf4` + `double_quantization: true`），可训练参数 8.8M/1.75%，峰值显存约 7.2GB——
  说明 **1.5B 模型在 16GB 消费级显卡上 QLoRA 完全可行**（1.5B 预计 ~10GB 量级）。
- **LoRA 超参**：`lora_rank: 16 / lora_alpha: 32（α≈2r）/ lora_dropout: 0.05 / lora_target: all / use_rslora: true`；
  我们脚手架 rank 8/alpha 16 是"语料少"的保守档，语料上 5k+ 后按上面这套升级。
- **数据量共识**：50 条 × 3 epoch 只能验证"训练链路跑通"，不能验证"学到知识"（未见过的 prompt 会严重退化）；
  **真实效果提升要 5k~50k 条高质量数据 × 1~2 epoch**，并加 `val_size: 0.1` 做 eval + early stopping。
- **合并与推理速度**：LoRA 不合并时每层 forward 多做两次低秩 matmul，推理慢约 5 倍；用
  `llamafactory-cli export --model_name_or_path <base> --adapter_name_or_path <lora> --template qwen --export_dir <merged> --export_size 2` 合并回 base 后速度恢复。
- **常见报错预登记**：
  - Python 3.13+ / datasets 4.x：`Pickler._batch_setitems() takes 2 positional arguments but 3 were given`（pickle 签名变更），需 monkey patch 或降级 Python 3.11/3.12。
  - `DISABLE_VERSION_CHECK=1` 可跳过 LlamaFactory 过严的依赖版本检查。
  - 显存 OOM：降 batch 到 2/1 + `gradient_checkpointing: true` + `paged_optimizers: paged_adamw_8bit`。
  - 老版 transformers 不认识 Qwen2.5 新字段：升级 transformers ≥ 5.6。
- **结论**：训练脚手架参数表保持合理，但要在 README 里明确"最小有效数据量 5k 条"，避免用户拿几十条训完说没效果。
