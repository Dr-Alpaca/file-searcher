# File Searcher — 项目结构与功能文档

> 最后更新：2026-07-23

## 项目概览

**用途：** 高性能文件关键字检索工具，支持文本文件搜索和 Excel 文件搜索。

**技术栈：**
- **前端：** 原生 HTML + CSS + JavaScript (ES Modules)
- **后端：** Rust (Tauri v2 框架)
- **构建：** Tauri CLI (`npx tauri dev` / `npx tauri build`)
- **打包输出：** NSIS 安装包 (`.exe`) + 便携版 (`.exe`)

---

## 目录结构

```
file-searcher/
├── package.json              # Node.js 配置，Tauri CLI 依赖
├── DOCS.md                   # 本文件 - 项目结构文档
├── src/                      # 前端代码
│   ├── index.html            # 主页面（两模式切换）
│   ├── styles.css            # 样式表（蓝白配色）
│   └── main.js               # 前端交互逻辑
├── src-tauri/                # Rust 后端
│   ├── Cargo.toml            # Rust 依赖声明
│   ├── tauri.conf.json       # Tauri 配置（窗口、安全等）
│   └── src/
│       ├── lib.rs            # 后端入口 + 文本搜索 + Tauri 命令注册
│       └── excel_search.rs   # Excel 搜索模块
└── .github/workflows/
    └── build.yml             # GitHub Actions 自动构建（tag push 触发）
```

---

## 前端 ([src/index.html](src/index.html))

### 两种模式

通过顶部标签切换，由 JS 控制显示/隐藏：

1. **文本搜索模式** — 搜索普通文本文件中的关键字
   - 输入：关键字、目录、文件类型过滤、正则/大小写选项、深度限制、大小限制
2. **Excel 检索模式** — 搜索 Excel 文件内容
   - 精确匹配：在 Excel 所有单元格中搜索关键字
   - 关联匹配：根据关联字段（如住院号）找到相关记录
   - 批量搜索：从指定 Excel 范围读取多个关键字，逐一搜索
   - **多目录支持**：可添加多个搜索目录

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
- 回退并行版本：分支 `parallel-backup` 保存了并行化之前的代码
