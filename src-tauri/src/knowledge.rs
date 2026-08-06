// ============================================================
// 本地知识库模块（V1：结构画像，零外部依赖）
// ============================================================
// 目标：让软件"学习"本地 Excel，形成 文件→表→列 的三层结构画像：
//   - 文件：路径 / 文件名 / 大小 / mtime / sheet 数 / 总行数 / 时间推断（从文件名）
//   - 表：表名 / 行数 / 列数 / 时间推断（表名 + 文件名年份合并）
//   - 列：列名 / 样例值 / 非空行数 / 值类型（数值/日期/流水号/文本/空）/
//         数值统计（min/max/mean/sum）/ 去重比例
// 存储：AppData/knowledge/kb.db（SQLite，复用 rusqlite）
// 查询：V1 用"关键字 + 同义词"打分；V2 将在此之上叠加向量语义检索（fastembed-rs）
// ============================================================

use calamine::{open_workbook_auto, Data, Reader};
use rusqlite::{params, Connection};
use serde::Serialize;
use std::collections::{HashMap, HashSet};
use std::path::Path;
use walkdir::WalkDir;

// ---------- 对外数据结构 ----------

/// 学习结果统计（返回给前端展示"学了什么"）
#[derive(Debug, Default, Serialize, Clone)]
pub struct KbLearnStats {
    pub files_scanned: usize,   // 扫描到的 Excel 文件总数
    pub files_learned: usize,   // 新增或更新的文件数
    pub files_skipped: usize,   // 内容未变化、跳过的文件数
    pub files_failed: usize,    // 读取失败的文件数
    pub sheets_learned: usize,  // 学到的工作表数
    pub columns_learned: usize, // 学到的列数
    pub rows_scanned: usize,    // 扫过的数据行数
    pub elapsed_ms: u64,        // 总耗时
    pub errors: Vec<String>,    // 失败文件信息（最多保留前 20 条）
}

/// 知识库状态（页面顶部展示用）
#[derive(Debug, Serialize, Clone)]
pub struct KbStatus {
    pub file_count: usize,
    pub sheet_count: usize,
    pub column_count: usize,
    pub total_rows: usize,
    pub db_size_bytes: u64,
    pub db_path: String,
}

/// 查询命中：文件 / 表 / 列
#[derive(Debug, Serialize, Clone)]
pub struct KbMatch {
    pub file: String,        // 文件路径
    pub sheet: String,       // 表名
    pub column: String,      // 列名（为空表示只命中文件/表层级）
    pub column_index: usize, // 列序号（1 开始，方便定位）
    pub value_type: String,  // numeric / date / id / text / empty
    pub samples: Vec<String>, // 样例值
    pub filled_rows: usize,  // 该列非空行数
    pub total_rows: usize,   // 表内数据行数
    pub score: f64,          // 相关度 0-100
    pub time_hint: String,   // 时间推断（如 2026-01），便于后续按时间分析
    pub why: String,         // 命中原因（给用户看的说明）
}

// ---------- 数据库 ----------

/// 知识库数据库路径：AppData/knowledge/kb.db
pub fn kb_db_path(app_local_data_dir: &Path) -> String {
    let dir = app_local_data_dir.join("knowledge");
    let _ = std::fs::create_dir_all(&dir);
    dir.join("kb.db").to_string_lossy().to_string()
}

/// 打开知识库（自动建表）；WAL + busy_timeout 保证多标签页并发读写安全
fn open_db(db_path: &str) -> Result<Connection, String> {
    let conn = Connection::open(db_path).map_err(|e| format!("无法打开知识库: {}", e))?;
    let _ = conn.busy_timeout(std::time::Duration::from_secs(5));
    let _ = conn.pragma_update(None, "journal_mode", "WAL");
    let _ = conn.pragma_update(None, "foreign_keys", "ON");
    init_schema(&conn)?;
    Ok(conn)
}

/// 建表：文件 → 表 → 列 三层；外键级联删除保证清理文件时子表不残留
fn init_schema(conn: &Connection) -> Result<(), String> {
    conn.execute_batch(
        r#"
        CREATE TABLE IF NOT EXISTS kb_files (
            id INTEGER PRIMARY KEY,
            path TEXT UNIQUE NOT NULL,
            filename TEXT NOT NULL,
            root_dir TEXT NOT NULL DEFAULT '',
            size_bytes INTEGER NOT NULL DEFAULT 0,
            mtime INTEGER NOT NULL DEFAULT 0,
            sheet_count INTEGER NOT NULL DEFAULT 0,
            total_rows INTEGER NOT NULL DEFAULT 0,
            time_hint TEXT NOT NULL DEFAULT '',
            learned_at INTEGER NOT NULL DEFAULT 0
        );
        CREATE TABLE IF NOT EXISTS kb_sheets (
            id INTEGER PRIMARY KEY,
            file_id INTEGER NOT NULL REFERENCES kb_files(id) ON DELETE CASCADE,
            sheet_name TEXT NOT NULL,
            row_count INTEGER NOT NULL DEFAULT 0,
            col_count INTEGER NOT NULL DEFAULT 0,
            time_hint TEXT NOT NULL DEFAULT ''
        );
        CREATE TABLE IF NOT EXISTS kb_columns (
            id INTEGER PRIMARY KEY,
            sheet_id INTEGER NOT NULL REFERENCES kb_sheets(id) ON DELETE CASCADE,
            col_name TEXT NOT NULL,
            col_index INTEGER NOT NULL DEFAULT 0,
            sample_values TEXT NOT NULL DEFAULT '[]',
            filled_rows INTEGER NOT NULL DEFAULT 0,
            value_type TEXT NOT NULL DEFAULT 'text',
            numeric_min REAL,
            numeric_max REAL,
            numeric_mean REAL,
            numeric_sum REAL,
            distinct_ratio REAL NOT NULL DEFAULT 0
        );
        CREATE INDEX IF NOT EXISTS idx_kb_columns_name ON kb_columns(col_name);
        CREATE INDEX IF NOT EXISTS idx_kb_sheets_file ON kb_sheets(file_id);
        CREATE TABLE IF NOT EXISTS kb_column_vectors (
            column_id INTEGER PRIMARY KEY REFERENCES kb_columns(id) ON DELETE CASCADE,
            dim INTEGER NOT NULL DEFAULT 0,
            vector BLOB NOT NULL,
            sparse TEXT
        );
        CREATE TABLE IF NOT EXISTS kb_meta (
            key TEXT PRIMARY KEY,
            value TEXT NOT NULL
        );
        "#,
    )
    .map_err(|e| format!("初始化知识库表结构失败: {}", e))?;
    // 老库迁移：V2.3 新增 sparse 列（BGE-M3 稀疏向量，JSON 存储），旧库没有则补上
    // 注意：不能用 pragma_query（它只支持纯关键字 pragma，不接受 table_info(表名) 这种带参形式）
    let mut has_sparse = false;
    let mut stmt = conn
        .prepare("PRAGMA table_info(kb_column_vectors)")
        .map_err(|e| format!("读取表结构失败: {}", e))?;
    let mut rows = stmt.query([]).map_err(|e| format!("读取表结构失败: {}", e))?;
    while let Some(row) = rows.next().map_err(|e| format!("读取表结构失败: {}", e))? {
        let name: String = row.get(1).map_err(|e| format!("读取表结构失败: {}", e))?;
        if name == "sparse" {
            has_sparse = true;
            break;
        }
    }
    if !has_sparse {
        conn.execute("ALTER TABLE kb_column_vectors ADD COLUMN sparse TEXT", [])
            .map_err(|e| format!("升级知识库表结构（新增 sparse 列）失败: {}", e))?;
    }
    Ok(())
}// ---------- 学习 ----------

/// 学习一个或多个目录/文件。
/// progress 回调：(当前文件路径, 已处理数, 总数)，用于前端进度提示。
pub fn learn(
    db_path: &str,
    root_dirs: &[String],
    max_depth: usize,
    progress: &mut dyn FnMut(&str, usize, usize),
) -> Result<KbLearnStats, String> {
    let start = std::time::Instant::now();
    let conn = open_db(db_path)?;
    let depth = if max_depth == 0 { usize::MAX } else { max_depth };

    // 第一步：收集所有 Excel 路径；同时记录每个学习目录下有哪些文件（用于清理已删除的）
    let mut all_paths: Vec<(std::path::PathBuf, String)> = Vec::new();
    let mut per_root: HashMap<String, HashSet<String>> = HashMap::new();
    for root_dir in root_dirs {
        let root_key = normalize_root(root_dir);
        let p = Path::new(root_dir);
        if p.is_file() {
            all_paths.push((p.to_path_buf(), root_key.clone()));
            per_root.entry(root_key.clone()).or_default().insert(norm_path(p));
            continue;
        }
        if !p.is_dir() {
            continue;
        }
        let set = per_root.entry(root_key.clone()).or_default();
        for entry in WalkDir::new(root_dir)
            .max_depth(depth)
            .follow_links(false)
            .into_iter()
            .filter_map(|e| e.ok())
        {
            if !entry.file_type().is_file() {
                continue;
            }
            let path = entry.path();
            // 跳过 Excel 临时文件（~$xxx.xlsx）
            if path.file_name().map(|n| n.to_string_lossy().starts_with('~')).unwrap_or(false) {
                continue;
            }
            if !is_excel_path(path) {
                continue;
            }
            all_paths.push((path.to_path_buf(), root_key.clone()));
            set.insert(norm_path(path));
        }
    }

    // 第二步：逐个学习（带进度回调）
    let mut stats = KbLearnStats::default();
    let total = all_paths.len();
    for (i, (path, root_key)) in all_paths.iter().enumerate() {
        progress(&path.to_string_lossy(), i + 1, total);
        learn_one_file(&conn, path, root_key, &mut stats);
    }

    // 第三步：清理"本次学习目录中已被删除的文件"（只清理本次传入的目录，避免误删其它目录知识）
    for (root_key, paths) in per_root {
        remove_missing_files(&conn, &root_key, &paths);
    }

    stats.elapsed_ms = start.elapsed().as_millis() as u64;
    Ok(stats)
}

/// 学习单个文件：先按 mtime+size 判断是否变化，变化才重新解析入库
fn learn_one_file(conn: &Connection, path: &Path, root_key: &str, stats: &mut KbLearnStats) {
    stats.files_scanned += 1;
    let meta = match std::fs::metadata(path) {
        Ok(m) => m,
        Err(_) => {
            stats.files_failed += 1;
            return;
        }
    };
    let path_str = path.to_string_lossy().to_string();
    let mtime = meta
        .modified()
        .ok()
        .and_then(|t| t.duration_since(std::time::UNIX_EPOCH).ok())
        .map(|d| d.as_secs() as i64)
        .unwrap_or(0);
    let size = meta.len() as i64;

    // 增量判断：库里已有且 mtime、size 都没变 → 内容必然没变，跳过
    let changed = conn
        .query_row(
            "SELECT 1 FROM kb_files WHERE path=?1 AND size_bytes=?2 AND mtime=?3",
            params![path_str, size, mtime],
            |_| Ok(()),
        )
        .is_err();
    if !changed {
        stats.files_skipped += 1;
        return;
    }

    // 解析文件（轻量遍历：只做统计，不保留全量行，内存与行数无关）
    match learn_file_content(path) {
        Ok(learned) => {
            stats.files_learned += 1;
            stats.sheets_learned += learned.sheets.len();
            // 列数是各表列数之和（之前漏加这一项，导致进度显示“0 列”）
            stats.columns_learned += learned.sheets.iter().map(|s| s.columns.len()).sum::<usize>();
            stats.rows_scanned += learned.total_rows;
            write_learned(conn, &path_str, root_key, size, mtime, &learned);
        }
        Err(e) => {
            stats.files_failed += 1;
            if stats.errors.len() < 20 {
                stats.errors.push(format!("{}: {}", path_str, e));
            }
        }
    }
}

/// 把解析结果写入 SQLite（先删旧记录，外键级联清掉旧的表/列）
fn write_learned(
    conn: &Connection,
    path_str: &str,
    root_key: &str,
    size: i64,
    mtime: i64,
    learned: &LearnedFile,
) {
    let _ = conn.execute("DELETE FROM kb_files WHERE path=?1", params![path_str]);
    let now = chrono::Utc::now().timestamp();
    let _ = conn.execute(
        "INSERT INTO kb_files (path, filename, root_dir, size_bytes, mtime, sheet_count, total_rows, time_hint, learned_at)
         VALUES (?1,?2,?3,?4,?5,?6,?7,?8,?9)",
        params![
            path_str,
            learned.filename,
            root_key,
            size,
            mtime,
            learned.sheets.len() as i64,
            learned.total_rows as i64,
            learned.time_hint,
            now
        ],
    );
    let file_id = conn.last_insert_rowid();
    for sheet in &learned.sheets {
        let _ = conn.execute(
            "INSERT INTO kb_sheets (file_id, sheet_name, row_count, col_count, time_hint) VALUES (?1,?2,?3,?4,?5)",
            params![file_id, sheet.name, sheet.row_count as i64, sheet.columns.len() as i64, sheet.time_hint],
        );
        let sheet_id = conn.last_insert_rowid();
        for col in &sheet.columns {
            let samples_json = serde_json::to_string(&col.samples).unwrap_or_else(|_| "[]".into());
            let _ = conn.execute(
                "INSERT INTO kb_columns (sheet_id, col_name, col_index, sample_values, filled_rows, value_type, numeric_min, numeric_max, numeric_mean, numeric_sum, distinct_ratio)
                 VALUES (?1,?2,?3,?4,?5,?6,?7,?8,?9,?10,?11)",
                params![
                    sheet_id,
                    col.name,
                    col.index as i64,
                    samples_json,
                    col.filled as i64,
                    col.value_type,
                    col.n_min,
                    col.n_max,
                    col.n_mean,
                    col.n_sum,
                    col.distinct_ratio
                ],
            );
        }
    }
}

/// 清理某学习目录下"已不在磁盘"的文件记录（防止知识库里残留过期数据）
fn remove_missing_files(conn: &Connection, root_key: &str, still_exist: &HashSet<String>) {
    let mut stmt = match conn.prepare("SELECT id, path FROM kb_files WHERE root_dir=?1") {
        Ok(s) => s,
        Err(_) => return,
    };
    let rows: Vec<(i64, String)> = stmt
        .query_map(params![root_key], |r| Ok((r.get(0)?, r.get(1)?)))
        .ok()
        .map(|it| it.filter_map(|r| r.ok()).collect())
        .unwrap_or_default();
    for (id, path) in rows {
        if !still_exist.contains(&path) {
            let _ = conn.execute("DELETE FROM kb_files WHERE id=?1", params![id]);
        }
    }
}// ---------- 轻量解析（只统计，不全量存行） ----------

/// 单列统计器：边扫行边累计，内存占用与行数无关
struct ColStat {
    name: String,
    index: usize,
    filled: usize,          // 非空单元格数
    numeric_count: usize,   // 能解析成数字的个数
    date_count: usize,      // 长得像日期的个数
    samples: Vec<String>,   // 前几个非空样例
    n_min: f64,
    n_max: f64,
    n_sum: f64,
    n_count: usize,         // 参与均值计算的数值个数
    distinct: HashSet<String>, // 去重集合（封顶 500，防止一列全不同的值撑爆内存）
    distinct_capped: bool,
}

impl ColStat {
    fn new(name: &str, index: usize) -> Self {
        ColStat {
            name: name.to_string(),
            index,
            filled: 0,
            numeric_count: 0,
            date_count: 0,
            samples: Vec::new(),
            n_min: 0.0,
            n_max: 0.0,
            n_sum: 0.0,
            n_count: 0,
            distinct: HashSet::new(),
            distinct_capped: false,
        }
    }

    fn feed(&mut self, cell: &Data) {
        let s = crate::excel_search::data_to_string(cell);
        if s.is_empty() {
            return;
        }
        self.filled += 1;
        if self.samples.len() < 5 {
            self.samples.push(s.clone());
        }
        if let Some(n) = crate::excel_search::parse_number(&s) {
            self.numeric_count += 1;
            if self.n_count == 0 {
                self.n_min = n;
                self.n_max = n;
            } else {
                if n < self.n_min {
                    self.n_min = n;
                }
                if n > self.n_max {
                    self.n_max = n;
                }
            }
            self.n_sum += n;
            self.n_count += 1;
        }
        if looks_like_date(&s) {
            self.date_count += 1;
        }
        if !self.distinct_capped {
            if self.distinct.len() < 500 {
                self.distinct.insert(s);
            } else {
                self.distinct_capped = true;
            }
        }
    }

    fn finish(&self, total_rows: usize) -> LearnedColumn {
        let filled = self.filled;
        let distinct = if self.distinct_capped {
            500.0
        } else {
            self.distinct.len() as f64
        };
        let distinct_ratio = if filled == 0 { 0.0 } else { distinct / filled as f64 };
        // 值类型判定顺序：空 → 数值 → 日期 → 流水号 → 文本
        let value_type = if filled == 0 {
            "empty"
        } else if total_rows > 0 && self.numeric_count as f64 / filled as f64 > 0.9 {
            "numeric"
        } else if total_rows > 0 && self.date_count as f64 / filled as f64 > 0.9 {
            "date"
        } else if looks_like_id(&self.name, distinct_ratio) {
            "id"
        } else {
            "text"
        };
        LearnedColumn {
            name: self.name.clone(),
            index: self.index,
            samples: self.samples.clone(),
            filled,
            value_type: value_type.to_string(),
            n_min: self.n_min,
            n_max: self.n_max,
            n_mean: if self.n_count > 0 { self.n_sum / self.n_count as f64 } else { 0.0 },
            n_sum: self.n_sum,
            n_count: self.n_count,
            distinct_ratio,
        }
    }
}

/// 单列最终画像
struct LearnedColumn {
    name: String,
    index: usize,
    samples: Vec<String>,
    filled: usize,
    value_type: String,
    n_min: f64,
    n_max: f64,
    n_mean: f64,
    n_sum: f64,
    n_count: usize,
    distinct_ratio: f64,
}

struct LearnedSheet {
    name: String,
    row_count: usize,
    columns: Vec<LearnedColumn>,
    time_hint: String,
}

struct LearnedFile {
    filename: String,
    time_hint: String,
    total_rows: usize,
    sheets: Vec<LearnedSheet>,
}

/// 轻量读取一个 Excel 文件的结构画像
fn learn_file_content(path: &Path) -> Result<LearnedFile, String> {
    // open_workbook_auto：自动识别 xlsx/xls/xlsm/csv 等格式
    let mut workbook = open_workbook_auto(path).map_err(|e| format!("无法打开: {}", e))?;
    let filename = path
        .file_name()
        .map(|n| n.to_string_lossy().to_string())
        .unwrap_or_default();
    let file_time = infer_time_from_name(&filename);

    let mut file = LearnedFile {
        filename: filename.clone(),
        time_hint: file_time.clone().unwrap_or_default(),
        total_rows: 0,
        sheets: Vec::new(),
    };

    let sheet_names = workbook.sheet_names().to_vec();
    for sheet_name in sheet_names {
        let range = match workbook.worksheet_range(&sheet_name) {
            Ok(r) => r,
            Err(e) => {
                // 单个表读不出来不拖垮整个文件（记录到 stderr，统计里算失败）
                eprintln!("[知识库] 读取工作表 {} 失败: {}", sheet_name, e);
                continue;
            }
        };
        let rows: Vec<&[Data]> = range.rows().collect();
        if rows.is_empty() {
            continue;
        }
        // 调试日志：确认 calamine 实际解析范围（排查假大 used range 导致的学习卡顿）
        eprintln!(
            "[知识库] {} :: {} 工作表范围 {} 行 × {} 列",
            filename,
            sheet_name,
            range.height(),
            range.width()
        );

        // 智能检测表头行（医院 Excel 常第一行是合并标题，第二行才是列名）
        let header_idx = detect_header_row_lean(&rows);
        let header = rows[header_idx];
        // 生成唯一列名：空列名/重复列名加序号
        let mut headers: Vec<String> = Vec::new();
        let mut counter: HashMap<String, usize> = HashMap::new();
        for (i, h) in header.iter().enumerate() {
            let base = crate::excel_search::data_to_string(h);
            let base = if base.is_empty() {
                format!("列{}", i + 1)
            } else {
                base
            };
            let cnt = counter.entry(base.clone()).or_insert(0);
            if *cnt == 0 {
                headers.push(base);
            } else {
                headers.push(format!("{}_{}", base, *cnt));
            }
            *cnt += 1;
        }
        if headers.is_empty() {
            continue;
        }

        // 逐行喂给每列的统计器
        let mut cols: Vec<ColStat> = headers
            .iter()
            .enumerate()
            .map(|(i, h)| ColStat::new(h, i))
            .collect();
        let mut data_rows = 0usize;
        for row in rows.iter().skip(header_idx + 1) {
            if row.iter().all(|c| matches!(c, Data::Empty)) {
                continue; // 跳过完全空行
            }
            data_rows += 1;
            for (ci, col) in cols.iter_mut().enumerate() {
                if let Some(cell) = row.get(ci) {
                    col.feed(cell);
                }
            }
        }

        let columns: Vec<LearnedColumn> = cols.into_iter().map(|c| c.finish(data_rows)).collect();
        let sheet_time = combine_time(&file_time, &infer_time_from_name(&sheet_name));
        file.sheets.push(LearnedSheet {
            name: sheet_name,
            row_count: data_rows,
            columns,
            time_hint: sheet_time,
        });
        file.total_rows += data_rows;
    }
    Ok(file)
}

/// 智能检测表头行（与 excel_search::detect_header_row 同逻辑，直接吃 calamine 单元格）
fn detect_header_row_lean(rows: &[&[Data]]) -> usize {
    if rows.len() < 2 {
        return 0;
    }
    for (row_idx, row) in rows.iter().enumerate().take(rows.len().min(5)) {
        let non_empty: Vec<&Data> = row.iter().filter(|c| !matches!(c, Data::Empty)).collect();
        if non_empty.len() < 2 {
            continue;
        }
        // 所有非空值都相同 → 合并标题行（如"2026年1月份体检患者登记"），跳到下一行
        if non_empty.windows(2).all(|w| crate::excel_search::data_to_string(w[0]) == crate::excel_search::data_to_string(w[1])) {
            continue;
        }
        return row_idx;
    }
    0
}

/// 判断字符串长得像日期（YYYY-M-D / YYYY/M/D / YYYY年M月 等）
/// 【性能注意】正则只在首次调用时编译一次（OnceLock），
/// 千万不能在单元格级循环里每次 new —— 编译一次正则耗时约几十微秒，
/// 110 万格 × 两次编译会拖慢几十秒（此前实测学习一个 11 万行文件卡住）。
fn looks_like_date(s: &str) -> bool {
    static RE_YM: std::sync::OnceLock<regex::Regex> = std::sync::OnceLock::new();
    static RE_MD: std::sync::OnceLock<regex::Regex> = std::sync::OnceLock::new();
    let t = s.trim();
    if t.is_empty() {
        return false;
    }
    // 年月日 或 年月 或 年
    if RE_YM
        .get_or_init(|| {
            regex::Regex::new(r"^\d{4}\s*[-/.年]\s*\d{1,2}\s*(月|[-/.]\d{1,2}\s*日?)?$").unwrap()
        })
        .is_match(t)
    {
        return true;
    }
    // 月/日
    RE_MD
        .get_or_init(|| regex::Regex::new(r"^\d{1,2}[-/.]\d{1,2}([-/.]\d{2,4})?$").unwrap())
        .is_match(t)
}

/// 判断列是否像"流水号/编号"列：列名含 号/编号/id 等关键字，且取值高度不同
fn looks_like_id(name: &str, distinct_ratio: f64) -> bool {
    let kw = ["号", "编号", "id", "身份证", "号码", "编码", "code", "住院号", "就诊号"];
    let lower = name.to_lowercase();
    kw.iter().any(|k| lower.contains(k)) && distinct_ratio > 0.7
}/// 从文件名/表名推断时间：
///   "2026年1月" → "2026-01"；"202601" → "2026-01"；"1月" → "月01"（年份未知用"月"占位）
fn infer_time_from_name(name: &str) -> Option<String> {
    let s = name.trim();
    if s.is_empty() {
        return None;
    }
    // 2026年1月 / 2026年01月份
    let re_ym = regex::Regex::new(r"(20\d{2})\s*年\s*(\d{1,2})\s*月?").unwrap();
    if let Some(c) = re_ym.captures(s) {
        let m: u32 = c[2].parse().unwrap_or(0);
        return Some(format!("{}-{:02}", &c[1], m));
    }
    // 2026-01 / 2026/01 / 2026.01
    let re_ym2 = regex::Regex::new(r"(20\d{2})[-/.年](\d{1,2})").unwrap();
    if let Some(c) = re_ym2.captures(s) {
        let m: u32 = c[2].parse().unwrap_or(0);
        return Some(format!("{}-{:02}", &c[1], m));
    }
    // 202601 六位数字年月（可出现在文件名任意位置，如 202601患者.xlsx）
    // 注意：regex crate 不支持前瞻断言，这里手工扫描 + 前后边界检查
    let bytes = s.as_bytes();
    for i in 0..bytes.len().saturating_sub(5) {
        if bytes[i] == b'2'
            && bytes[i + 1] == b'0'
            && bytes[i + 2].is_ascii_digit()
            && bytes[i + 3].is_ascii_digit()
            && bytes[i + 4].is_ascii_digit()
            && bytes[i + 5].is_ascii_digit()
        {
            let prev_ok = i == 0 || !bytes[i - 1].is_ascii_digit();
            let next_ok = i + 6 >= bytes.len() || !bytes[i + 6].is_ascii_digit();
            if prev_ok && next_ok {
                let m: u32 = s[i + 4..i + 6].parse().unwrap_or(0);
                if (1..=12).contains(&m) {
                    return Some(format!("{}-{:02}", &s[i..i + 4], m));
                }
            }
        }
    }
    // 只有月：1月 / 01月份
    let re_m = regex::Regex::new(r"(\d{1,2})\s*月").unwrap();
    if let Some(c) = re_m.captures(s) {
        let m: u32 = c[1].parse().unwrap_or(0);
        return Some(format!("月{:02}", m));
    }
    // 只有年：2026年
    let re_y = regex::Regex::new(r"(20\d{2})\s*年").unwrap();
    if let Some(c) = re_y.captures(s) {
        return Some(c[1].to_string());
    }
    None
}

/// 文件时间 + 表时间合并：
/// - 文件只有年、表有月 → 拼成 年-月
/// - 文件已是 年-月 且与表月相同 → 直接用文件时间
/// - 其它情况 → "文件时间（表时间）"
fn combine_time(file_time: &Option<String>, sheet_time: &Option<String>) -> String {
    match (file_time, sheet_time) {
        (Some(f), Some(s)) => {
            if s.starts_with("月") {
                let sm = s.trim_start_matches("月");
                if let Some(dash) = f.rfind('-') {
                    let fm = &f[dash + 1..];
                    if fm == sm {
                        return f.clone(); // 文件已含同月，直接采用
                    }
                }
                if f.len() == 4 {
                    format!("{}-{}", f, sm)
                } else {
                    format!("{}（{}）", f, s)
                }
            } else if f != s {
                format!("{}（{}）", f, s)
            } else {
                f.clone()
            }
        }
        (Some(f), None) => f.clone(),
        (None, Some(s)) => s.clone(),
        (None, None) => String::new(),
    }
}

// ---------- 查询（V1：关键字 + 同义词打分） ----------

/// 医院财务领域同义词组：把口语词映射到列名常用词。
/// 规则：查询里出现组内任意词，且列名里也出现组内任意词 → 算"语义命中"。
const SYNONYM_GROUPS: &[&[&str]] = &[
    &["收入", "营业额", "营收", "收入额"],
    &["门诊", "挂号", "人次"],
    &["住院", "出院", "床日", "在院"],
    &["患者", "病人", "病患", "就诊人"],
    &["病种", "诊断", "疾病", "病名", "icd"],
    &["医保", "报销", "保险", "自费", "统筹"],
    &["医生", "医师", "大夫", "主治"],
    &["日期", "时间", "年月", "月份"],
    &["科室", "部门", "病区"],
    &["性别", "男", "女"],
    &["年龄", "岁", "出生"],
    &["姓名", "名字"],
    &["号码", "编号", "住院号", "就诊号", "身份证"],
    &["数量", "个数", "次数", "例数"],
    &["金额", "费用", "收费", "价格", "单价", "合计", "总额"],
    &["药品", "药费", "耗材", "材料", "检查", "检验", "化验", "手术", "治疗", "护理"],
];

/// 查询知识库：返回与问题最相关的 文件/表/列
pub fn query(db_path: &str, raw_query: &str, limit: usize) -> Result<Vec<KbMatch>, String> {
    let conn = open_db(db_path)?;
    let q = raw_query.trim().to_lowercase();
    if q.is_empty() {
        return Ok(Vec::new());
    }
    // 拆查询词：按空格与常见分隔符
    let tokens: Vec<String> = q
        .split(|c: char| c.is_whitespace() || "；;，,、".contains(c))
        .map(|s| s.trim().to_lowercase())
        .filter(|s| !s.is_empty())
        .collect();

    let mut stmt = conn
        .prepare(
            "SELECT f.path, f.filename, f.time_hint, s.sheet_name, s.row_count, s.time_hint,
                    c.col_name, c.col_index, c.sample_values, c.filled_rows, c.value_type, c.distinct_ratio
             FROM kb_columns c
             JOIN kb_sheets s ON s.id = c.sheet_id
             JOIN kb_files f ON f.id = s.file_id",
        )
        .map_err(|e| format!("查询知识库失败: {}", e))?;

    let mut results: Vec<KbMatch> = Vec::new();
    let mut saw_column = false;
    let rows = stmt
        .query_map([], |r| {
            Ok((
                r.get::<_, String>(0)?,
                r.get::<_, String>(1)?,
                r.get::<_, String>(2)?,
                r.get::<_, String>(3)?,
                r.get::<_, i64>(4)?,
                r.get::<_, String>(5)?,
                r.get::<_, String>(6)?,
                r.get::<_, i64>(7)?,
                r.get::<_, String>(8)?,
                r.get::<_, i64>(9)?,
                r.get::<_, String>(10)?,
                r.get::<_, f64>(11)?,
            ))
        })
        .map_err(|e| format!("读取知识库失败: {}", e))?;

    for row in rows {
        let row = match row {
            Ok(r) => r,
            Err(_) => continue,
        };
        let (file, filename, f_time, sheet, row_count, s_time, col, col_idx, samples_json, filled, value_type, _distinct) = row;
        let samples: Vec<String> = serde_json::from_str(&samples_json).unwrap_or_default();
        let time_hint = if !s_time.is_empty() { s_time } else { f_time.clone() };

        let (score, why) = score_column(&q, &tokens, &filename, &file, &sheet, &col, &samples);
        if score >= 1.0 {
            saw_column = true;
            results.push(KbMatch {
                file: file.clone(),
                sheet: sheet.clone(),
                column: col.clone(),
                column_index: col_idx as usize + 1,
                value_type,
                samples,
                filled_rows: filled as usize,
                total_rows: row_count as usize,
                score,
                time_hint,
                why,
            });
        }
    }
    drop(stmt);

    // 如果没有任何列命中，退化为"文件/表 层级"匹配（查文件名/表名里是否含查询词）
    if !saw_column {
        let mut file_stmt = conn
            .prepare(
                "SELECT f.path, f.filename, f.time_hint, s.sheet_name, s.row_count, s.time_hint
                 FROM kb_sheets s JOIN kb_files f ON f.id = s.file_id",
            )
            .map_err(|e| format!("查询知识库失败: {}", e))?;
        let file_rows = file_stmt
            .query_map([], |r| {
                Ok((
                    r.get::<_, String>(0)?,
                    r.get::<_, String>(1)?,
                    r.get::<_, String>(2)?,
                    r.get::<_, String>(3)?,
                    r.get::<_, i64>(4)?,
                    r.get::<_, String>(5)?,
                ))
            })
            .map_err(|e| format!("读取知识库失败: {}", e))?;
        for row in file_rows {
            let (file, filename, f_time, sheet, row_count, s_time) = match row {
                Ok(r) => r,
                Err(_) => continue,
            };
            let mut score = 0.0;
            let mut why = String::new();
            let filename_l = filename.to_lowercase();
            let file_l = file.to_lowercase();
            let sheet_l = sheet.to_lowercase();
            // 同义词兜底：查询说"病人"，文件名是"患者"也能命中（V1 规则，V2 由向量补齐）
            for group in SYNONYM_GROUPS {
                let q_hit = group.iter().any(|m| q.contains(&m.to_lowercase()));
                if !q_hit {
                    continue;
                }
                let f_hit = group
                    .iter()
                    .any(|m| filename_l.contains(&m.to_lowercase()) || file_l.contains(&m.to_lowercase()) || sheet_l.contains(&m.to_lowercase()));
                if f_hit {
                    score += 5.0;
                    why.push_str(&format!("同义词「{}」命中文件/表名 ", group[0]));
                }
            }
            for t in &tokens {
                if filename_l.contains(t) {
                    score += 4.0;
                    why.push_str(&format!("文件名含「{}」 ", t));
                }
                if sheet_l.contains(t) {
                    score += 3.0;
                    why.push_str(&format!("表名含「{}」 ", t));
                }
            }
            if score >= 1.0 {
                let time_hint = if !s_time.is_empty() { s_time } else { f_time.clone() };
                results.push(KbMatch {
                    file,
                    sheet,
                    column: String::new(),
                    column_index: 0,
                    value_type: String::new(),
                    samples: Vec::new(),
                    filled_rows: 0,
                    total_rows: row_count as usize,
                    score,
                    time_hint,
                    why,
                });
            }
        }
    }

    // 按分数降序，截取前 limit 条
    results.sort_by(|a, b| b.score.partial_cmp(&a.score).unwrap_or(std::cmp::Ordering::Equal));
    results.truncate(limit.max(1));
    Ok(results)
}

/// 单列打分：同义词命中(强) + 字面命中（列名/表名/文件名/样例）+ 位置权重
fn score_column(
    q: &str,
    tokens: &[String],
    filename: &str,
    file: &str,
    sheet: &str,
    col: &str,
    samples: &[String],
) -> (f64, String) {
    let mut score = 0.0;
    let mut why: Vec<String> = Vec::new();
    let col_l = col.to_lowercase();
    let sheet_l = sheet.to_lowercase();
    let file_l = file.to_lowercase();
    let filename_l = filename.to_lowercase();

    // 1. 同义词组：查询与列名都命中同一组 → 强语义命中
    for group in SYNONYM_GROUPS {
        let q_hit = group.iter().any(|m| q.contains(&m.to_lowercase()));
        let c_hit = group.iter().any(|m| col_l.contains(&m.to_lowercase()));
        if q_hit && c_hit {
            score += 10.0;
            why.push("同义词命中".to_string());
        }
    }

    // 2. 字面命中
    for t in tokens {
        if t.len() < 1 {
            continue;
        }
        if col_l.contains(t) {
            score += 8.0;
            why.push(format!("列名含「{}」", t));
        } else if t.len() >= 2 && col_l.len() >= 2 && t.contains(&col_l) {
            // 查询词是列名的超集（如查"门诊收入"时列名是"门诊"）
            score += 6.0;
            why.push(format!("列名「{}」在查询词内", col));
        }
        if sheet_l.contains(t) {
            score += 3.0;
            why.push(format!("表名含「{}」", t));
        }
        if filename_l.contains(t) || file_l.contains(t) {
            score += 2.0;
            why.push(format!("文件名含「{}」", t));
        }
        if samples.iter().any(|s| s.to_lowercase().contains(t)) {
            score += 1.0;
            why.push("样例值命中".to_string());
        }
    }

    // 去重原因词
    let mut seen = HashSet::new();
    why.retain(|w| seen.insert(w.clone()));
    let why_str = why.join("、");
    (score, why_str)
}// ---------- 向量语义检索（V2：fastembed-rs） ----------
// 目标：让搜索理解"意思"而不是只认字。
// 做法：把每一列拼成一段"自我介绍"文本（列名+表名+文件名+类型+样例），
//       用中文向量模型（BGE）嵌入成向量存库；查询时把问题也嵌入成向量，
//       与所有列向量算余弦相似度，再与 V1 关键字打分做 RRF 融合排序。
// 模型：bge-small-zh-v1.5（512 维，约 100MB，默认）/ bge-large-zh-v1.5（1024 维，约 1.3GB）
// 存储：kb_column_vectors 表（column_id 外键，文件重学时级联删除自动重算）

/// 向量化结果统计（返回给前端展示）
#[derive(Debug, Default, Serialize, Clone)]
pub struct KbVectorStats {
    pub columns_total: usize,    // 知识库总列数
    pub columns_embedded: usize, // 本次新嵌入的列数
    pub columns_skipped: usize,  // 已有向量、跳过不重复算的列数
    pub dim: usize,              // 向量维度（512 / 1024）
    pub model: String,           // 使用的模型名（small / large）
    pub elapsed_ms: u64,
    pub errors: Vec<String>,     // 失败信息（最多保留前 10 条）
}

/// 向量状态（页面展示用：已向量化多少列 / 用的哪个模型 / 模型是否已加载）
#[derive(Debug, Serialize, Clone)]
pub struct KbVectorStatus {
    pub columns_total: usize,
    pub vectors: usize,
    pub model: String,       // 上次向量化用的模型（small/large），空=从未向量化
    pub dim: usize,
    pub model_loaded: bool,  // 模型是否已加载进内存（没加载则首次语义搜索要等下载）
    pub cache_dir: String,
}

/// 语义模型单例（懒加载）：首次使用时才下载模型 + 创建 ONNX 会话（约 10-30 秒）。
/// 用全局静态而不是 tauri::State：async 命令要把它移进 spawn_blocking 时
/// 生命周期更简单，不会遇到 State<'r,T> 借用跨 await 的编译问题。
pub static KB_MODEL: std::sync::OnceLock<std::sync::Mutex<Option<fastembed::TextEmbedding>>> =
    std::sync::OnceLock::new();

/// 获取语义模型单例引用
pub fn kb_model() -> &'static std::sync::Mutex<Option<fastembed::TextEmbedding>> {
    KB_MODEL.get_or_init(|| std::sync::Mutex::new(None))
}

// ---------- 重排模型（V2.1：交叉编码器精排） ----------
// 为什么需要重排：向量模型是"双塔"（query 和 列文本各自编码再算余弦），
// 只能粗看整体语义；重排模型是"交叉编码器"（query 与列文本拼接后一次前向），
// 能看词与词的交互，排序更准。用法：先用 RRF 粗排取 top-N，再精排取 top-k。

/// 重排模型单例（懒加载）：与 KB_MODEL 同样的"全局静态"模式，
/// async 命令里可以安全锁住并传 &mut 给查询函数（不卡 UI、无 State 生命周期问题）。
pub static KB_RERANKER: std::sync::OnceLock<std::sync::Mutex<Option<fastembed::TextRerank>>> =
    std::sync::OnceLock::new();

/// 记录当前加载的重排模型名（base/v2m3），供状态卡展示（TextRerank 不暴露模型名）
static KB_RERANK_MODEL: std::sync::OnceLock<std::sync::Mutex<Option<String>>> =
    std::sync::OnceLock::new();

/// 获取重排模型单例引用
pub fn kb_reranker() -> &'static std::sync::Mutex<Option<fastembed::TextRerank>> {
    KB_RERANKER.get_or_init(|| std::sync::Mutex::new(None))
}

/// 当前重排模型名（还没加载过返回空）
pub fn kb_reranker_model_name() -> Option<String> {
    KB_RERANK_MODEL
        .get_or_init(|| std::sync::Mutex::new(None))
        .lock()
        .ok()
        .and_then(|g| g.clone())
}

/// 扩展重排模型注册表（fastembed 内置之外的"自带模型"）：模型名 → (HF 仓库, ONNX 文件路径)
/// - base-int8：INT8 动态量化，体积约为 FP32 的 1/4，加载更快、内存更省（推荐默认）；
/// - base-fp16：半精度，体积约为 FP32 的一半，精度接近 FP32；
/// - v2m3-int8：多语大模型的 INT8 量化（约 570MB）。
/// 特别适合医院财务这种"开箱即用"的办公电脑（CPU 推理为主）。
const EXTRA_RERANKER_MODELS: &[(&str, &str, &str)] = &[
    (
        "base-int8",
        "Xenova/bge-reranker-base",
        "onnx/model_quantized.onnx",
    ),
    (
        "base-fp16",
        "Xenova/bge-reranker-base",
        "onnx/model_fp16.onnx",
    ),
    (
        "v2m3-int8",
        "tss-deposium/bge-reranker-v2-m3-onnx-int8",
        "model_quantized.onnx",
    ),
];

/// 是否为扩展重排模型（fastembed 内置之外的 INT8/FP16 变体）
pub fn is_custom_reranker_model(name: &str) -> bool {
    EXTRA_RERANKER_MODELS.iter().any(|(n, _, _)| *n == name)
}

/// 查询扩展模型注册信息：返回 (HF 仓库, ONNX 文件)
pub fn custom_reranker_info(name: &str) -> Option<(&'static str, &'static str)> {
    EXTRA_RERANKER_MODELS
        .iter()
        .find(|(n, _, _)| *n == name)
        .map(|(_, repo, file)| (*repo, *file))
}

/// 重排模型体积提示（进度条/状态卡展示用）
pub fn reranker_size_hint(model_name: &str) -> &'static str {
    match model_name {
        "base-int8" => "约 279MB",
        "base-fp16" => "约 531MB",
        "v2m3" => "约 2.3GB",
        "v2m3-int8" => "约 570MB",
        _ => "约 1.1GB",
    }
}

/// 模型名 → fastembed 重排模型（FP32 路径）。
/// base=中英默认（约 1.1GB），v2m3=多语更强但更大（约 2.3GB）；
/// base-int8 / base-fp16 / v2m3-int8 是扩展变体，走 load_custom_reranker，不走这里。
pub fn pick_reranker_model(name: &str) -> fastembed::RerankerModel {
    match name {
        "v2m3" => fastembed::RerankerModel::BGERerankerV2M3,
        _ => fastembed::RerankerModel::BGERerankerBase,
    }
}

/// 在后台线程执行一个闭包并等待结果；超时返回 None（丢弃该线程，不阻塞主流程）
fn run_with_timeout<T: Send + 'static>(
    f: impl FnOnce() -> T + Send + 'static,
    timeout: std::time::Duration,
) -> Option<T> {
    let (tx, rx) = std::sync::mpsc::channel();
    std::thread::spawn(move || {
        let _ = tx.send(f());
    });
    rx.recv_timeout(timeout).ok()
}

/// 带超时 + 自动重试地通过 hf_hub 下载仓库文件。
/// 【踩坑】hf_hub 0.5 内部用 ureq 且没配读超时：弱网下连接静默断流时
/// `repo.get()` 会无限挂起（实测卡在 metadata / tokenizer.json 下载，页面无任何报错）。
/// 分两段处理：
/// 1) metadata 预热（短超时）：这一阶段连 huggingface.co 最容易挂，短超时快速失败换连接；
/// 2) 正式下载（长超时）：命中缓存秒回，未命中走 CDN（下载阶段相对稳定）。
/// 每次重试都用全新 Api（全新 ureq 连接池），绕开陈旧连接导致的挂起。
fn hf_get_with_timeout(
    cache_dir: &Path,
    repo_id: &str,
    file: &str,
    meta_timeout: std::time::Duration,
    data_timeout: std::time::Duration,
) -> Result<std::path::PathBuf, String> {
    let file_disp = file.to_string();
    let mut last_err = String::new();
    for attempt in 1..=3 {
        let cache = hf_hub::Cache::new(cache_dir.to_path_buf());
        let api = hf_hub::api::sync::ApiBuilder::from_cache(cache)
            .with_progress(true)
            .with_retries(3)
            .build()
            .map_err(|e| format!("初始化 HuggingFace 下载器失败: {}", e))?;
        let url = api.model(repo_id.to_string()).url(file);
        // 1) metadata 预热（短超时；超时说明连接挂了，直接换新连接重试）
        let meta = run_with_timeout(
            {
                let api = api.clone();
                let url = url.clone();
                move || api.metadata(&url)
            },
            meta_timeout,
        );
        let _meta = match meta {
            Some(m) => m.map_err(|e| format!("下载 {} 失败: {}", file_disp, e))?,
            None => {
                last_err = format!("下载 {} 连接超时（第 {}/3 次尝试）", file_disp, attempt);
                continue;
            }
        };
        // 2) 正式下载（长超时；大文件慢网需要足够时间）
        let result = run_with_timeout(
            {
                let api = api;
                let repo_id = repo_id.to_string();
                let file = file.to_string();
                move || api.model(repo_id).get(&file)
            },
            data_timeout,
        );
        match result {
            Some(Ok(path)) => return Ok(path),
            Some(Err(e)) => {
                let es = e.to_string();
                // 明确错误：若与"另一个后台线程正在下载同一文件"的锁冲突，等它下完再试
                if es.to_lowercase().contains("lock") {
                    last_err = format!("{}（另一个下载进行中，稍等重试）", es);
                    std::thread::sleep(std::time::Duration::from_secs(10));
                    continue;
                }
                return Err(format!("下载 {} 失败: {}", file_disp, es));
            }
            None => {
                last_err = format!(
                    "下载 {} 超时（第 {}/3 次尝试，网络不稳定，可稍后重试）",
                    file_disp, attempt
                );
            }
        }
    }
    Err(last_err)
}

/// 加载扩展重排模型（INT8/FP16 自定义 ONNX，阻塞操作，调用方应放在后台线程）。
/// 与普通重排模型共用同一套 hf_hub 缓存目录（.../knowledge/models），
/// 镜像（HF_ENDPOINT）与下载进度条行为完全一致，只是模型文件换成 INT8 量化版。
/// 用 fastembed 的 try_new_from_user_defined（自带模型）加载，无需改 ORT 会话代码。
pub fn load_custom_reranker(
    cache_dir: &Path,
    model_name: &str,
) -> Result<fastembed::TextRerank, String> {
    let (repo, onnx_file) = custom_reranker_info(model_name)
        .ok_or_else(|| format!("未知的扩展重排模型: {}", model_name))?;

    // ONNX 权重（大文件走 hf_hub 缓存；下载中断会留下部分文件，重试可继续）
    let onnx_path = hf_get_with_timeout(
        cache_dir,
        repo,
        onnx_file,
        std::time::Duration::from_secs(60),    // metadata 预热：60 秒
        std::time::Duration::from_secs(1800),  // 大文件下载上限：30 分钟
    )?;

    // 词表 4 件套从"同族官方仓库"读取：量化模型与官方模型的词表完全一致，
    // 若用户已下载过 FP32 版（base/v2m3）则词表直接命中缓存、零网络；
    // 也避免小文件与量化仓库（Transformers.js 转换版）文件命名差异。
    let tokenizer_repo = match model_name {
        "base-int8" => "BAAI/bge-reranker-base",
        "base-fp16" => "BAAI/bge-reranker-base",
        "v2m3-int8" => "BAAI/bge-reranker-v2-m3",
        _ => repo,
    };
    let read_hf = |f: &str| -> Result<Vec<u8>, String> {
        let p = hf_get_with_timeout(
            cache_dir,
            tokenizer_repo,
            f,
            std::time::Duration::from_secs(60),  // metadata 预热：60 秒
            std::time::Duration::from_secs(300), // 小文件下载上限：5 分钟
        )?;
        std::fs::read(p).map_err(|e| format!("读取 {} 失败: {}", f, e))
    };
    let tokenizer_files = fastembed::TokenizerFiles {
        tokenizer_file: read_hf("tokenizer.json")?,
        config_file: read_hf("config.json")?,
        special_tokens_map_file: read_hf("special_tokens_map.json")?,
        tokenizer_config_file: read_hf("tokenizer_config.json")?,
    };

    let model = fastembed::UserDefinedRerankingModel::new(
        fastembed::OnnxSource::File(onnx_path),
        tokenizer_files,
    );
    // 注意：RerankInitOptionsUserDefined 是 #[non_exhaustive]，不能结构体构造，必须用 builder
    let options = fastembed::RerankInitOptionsUserDefined::new()
        .with_max_length(512)
        .with_intra_threads(4);
    fastembed::TextRerank::try_new_from_user_defined(model, options)
        .map_err(|e| format!("加载量化重排模型失败（可尝试填写镜像地址后重试）: {}", e))
}

/// 加载重排模型（阻塞操作，调用方应放在后台线程）。
/// 与 load_embedding_model 同样的镜像处理（空镜像必须清掉残留 HF_ENDPOINT，见踩坑记录）
pub fn load_reranker_model(
    cache_dir: &Path,
    model_name: &str,
    mirror: &str,
) -> Result<fastembed::TextRerank, String> {
    if mirror.trim().is_empty() {
        std::env::remove_var("HF_ENDPOINT");
    } else {
        std::env::set_var("HF_ENDPOINT", mirror.trim());
    }
    // 量化变体走"自带模型"路径（INT8 ONNX + 自定义词表）；普通模型走 fastembed 内置模型
    let reranker = if is_custom_reranker_model(model_name) {
        load_custom_reranker(cache_dir, model_name)?
    } else {
        let model = pick_reranker_model(model_name);
        let options = fastembed::RerankInitOptions::new(model)
            .with_cache_dir(cache_dir.to_path_buf())
            .with_show_download_progress(true)
            .with_intra_threads(4);
        fastembed::TextRerank::try_new(options)
            .map_err(|e| format!("加载重排模型失败（可尝试填写镜像地址后重试）: {}", e))?
    };
    // 记录模型名，供状态卡展示
    *KB_RERANK_MODEL
        .get_or_init(|| std::sync::Mutex::new(None))
        .lock()
        .map_err(|e| e.to_string())? = Some(model_name.to_string());
    Ok(reranker)
}

/// 重排模型状态（页面展示用）
#[derive(Debug, Serialize, Clone)]
pub struct KbRerankStatus {
    pub loaded: bool,     // 模型是否已加载进内存
    pub model: String,    // base / v2m3 / base-int8 / v2m3-int8
    pub cache_dir: String,
}

/// 重排模型状态查询
pub fn reranker_status(cache_dir: &str) -> KbRerankStatus {
    let loaded = kb_reranker().lock().map(|g| g.is_some()).unwrap_or(false);
    KbRerankStatus {
        loaded,
        model: kb_reranker_model_name().unwrap_or_else(|| "base".into()),
        cache_dir: cache_dir.to_string(),
    }
}

/// 模型名 → fastembed 具体模型（small=快速默认，large=更准但更慢更大）
pub fn pick_embedding_model(name: &str) -> fastembed::EmbeddingModel {
    match name {
        "large" => fastembed::EmbeddingModel::BGELargeZHV15,
        _ => fastembed::EmbeddingModel::BGESmallZHV15,
    }
}

/// 加载模型（阻塞操作，调用方应放在后台线程）。
/// mirror：HuggingFace 镜像地址（如 https://hf-mirror.com），为空用官方源。
/// 【踩坑记录】hf-hub crate 通过环境变量 HF_ENDPOINT 指定镜像，必须在
/// 发起下载之前 set_var（同一进程后续读取时已生效）。
pub fn load_embedding_model(
    cache_dir: &Path,
    model_name: &str,
    mirror: &str,
) -> Result<fastembed::TextEmbedding, String> {
    // 镜像为空时必须清除已设置的 HF_ENDPOINT（长驻进程里上次设置的残留会导致
    // 本次仍走旧镜像；hf-mirror.com 308 重定向到官方源且缺 x-repo-commit 头，
    // hf-hub 0.5 的 metadata 解析会直接失败——这是踩过的坑）
    if mirror.trim().is_empty() {
        std::env::remove_var("HF_ENDPOINT");
    } else {
        std::env::set_var("HF_ENDPOINT", mirror.trim());
    }
    fastembed::TextEmbedding::try_new(
        fastembed::InitOptions::new(pick_embedding_model(model_name))
            .with_cache_dir(cache_dir.to_path_buf())
            .with_show_download_progress(true)
            .with_intra_threads(4),
    )
    .map_err(|e| format!("加载语义模型失败（可尝试填写镜像地址后重试）: {}", e))
}

// ---------- BGE-M3 联合嵌入（V2.3 实验：dense + sparse + colbert 一次前向） ----------
// 为什么做：中文"词项精确命中"比纯稠密更稳（如「医保报销」↔「医保」），
// 稀疏向量就是 MLM 加权的词项重要性，天然适合与稠密余弦 + V1 关键字做三路 RRF。
// 注意：模型约 2GB（INT8），仅当用户主动选 "m3" 向量化时才下载，默认不动。

/// BGE-M3 模型单例（懒加载）：与 KB_MODEL 同款全局 static 模式
pub static KB_M3: std::sync::OnceLock<std::sync::Mutex<Option<fastembed::Bgem3Embedding>>> =
    std::sync::OnceLock::new();

/// 获取 BGE-M3 模型单例引用
pub fn kb_m3() -> &'static std::sync::Mutex<Option<fastembed::Bgem3Embedding>> {
    KB_M3.get_or_init(|| std::sync::Mutex::new(None))
}

/// 是否为 BGE-M3 联合嵌入模型（向量化走另一条路径，输出 dense + sparse）
pub fn is_m3_model(name: &str) -> bool {
    name == "m3"
}

/// 稀疏向量 → JSON 字符串（{indices:[...], values:[...]}，存 SQLite sparse 列）
fn sparse_to_json(s: &fastembed::SparseEmbedding) -> String {
    serde_json::json!({
        "indices": s.indices,
        "values": s.values,
    })
    .to_string()
}

/// JSON 字符串 → 稀疏向量（与 sparse_to_json 互逆）
fn json_to_sparse(json: &str) -> Option<fastembed::SparseEmbedding> {
    let v: serde_json::Value = serde_json::from_str(json).ok()?;
    let indices: Vec<usize> = v.get("indices")?.as_array()?.iter().filter_map(|x| x.as_u64().map(|u| u as usize)).collect();
    let values: Vec<f32> = v.get("values")?.as_array()?.iter().filter_map(|x| x.as_f64().map(|f| f as f32)).collect();
    Some(fastembed::SparseEmbedding { indices, values })
}

/// 稀疏向量余弦相似度：只对交集 token 求和，再除以双方模长（0~1）
fn sparse_cosine(a: &fastembed::SparseEmbedding, b: &fastembed::SparseEmbedding) -> f32 {
    let norm_a: f32 = a.values.iter().map(|x| x * x).sum();
    let norm_b: f32 = b.values.iter().map(|x| x * x).sum();
    if norm_a <= 0.0 || norm_b <= 0.0 {
        return 0.0;
    }
    // 两向量都按 indices 升序存储时用双指针；不确定顺序就暴力（维度一般 < 千级，够快）
    let dot: f32 = a
        .indices
        .iter()
        .zip(a.values.iter())
        .filter_map(|(&i, &v)| {
            b.indices
                .iter()
                .position(|&j| j == i)
                .map(|pos| v * b.values[pos])
        })
        .sum();
    dot / (norm_a.sqrt() * norm_b.sqrt())
}

/// 加载 BGE-M3 模型（阻塞操作，调用方应放在后台线程）。
/// 走"自带模型"路径：ONNX 用 hf_get_with_timeout 下载（防弱网挂起），
/// 落地到 cache_dir/m3/model.onnx 后用 try_new_from_path 直接读文件加载，
/// 避免把 2GB 权重读进内存再 commit_from_memory（省一半内存）。
pub fn load_m3_model(cache_dir: &Path, mirror: &str) -> Result<fastembed::Bgem3Embedding, String> {
    // 镜像处理与 load_embedding_model 一致（空镜像必须清掉残留 HF_ENDPOINT）
    if mirror.trim().is_empty() {
        std::env::remove_var("HF_ENDPOINT");
    } else {
        std::env::set_var("HF_ENDPOINT", mirror.trim());
    }

    const M3_REPO: &str = "gpahal/bge-m3-onnx-int8";
    let model_dir = cache_dir.join("m3");
    std::fs::create_dir_all(&model_dir).map_err(|e| format!("创建模型目录失败: {}", e))?;
    let onnx_dest = model_dir.join("model.onnx");

    // 1) ONNX 权重：本地已有则跳过（2GB 大文件，用 .part 续传由 hf_hub 缓存保证）
    if !onnx_dest.exists() {
        let p = hf_get_with_timeout(
            cache_dir,
            M3_REPO,
            "model_quantized.onnx",
            std::time::Duration::from_secs(60),    // metadata 预热
            std::time::Duration::from_secs(3600),  // 大文件下载上限：60 分钟
        )?;
        std::fs::copy(&p, &onnx_dest)
            .map_err(|e| format!("复制 BGE-M3 模型失败: {}", e))?;
    }
    // 2) 词表 4 件套（模型仓库自带）
    for f in ["tokenizer.json", "config.json", "special_tokens_map.json", "tokenizer_config.json"] {
        let dest = model_dir.join(f);
        if !dest.exists() {
            let p = hf_get_with_timeout(
                cache_dir,
                M3_REPO,
                f,
                std::time::Duration::from_secs(60),  // metadata 预热
                std::time::Duration::from_secs(300), // 小文件下载上限
            )?;
            std::fs::copy(&p, &dest).map_err(|e| format!("复制 {} 失败: {}", f, e))?;
        }
    }
    // 3) 组装词表并加载（try_new_from_path 要求目录里有 model.onnx）
    let read_f = |f: &str| -> Result<Vec<u8>, String> {
        std::fs::read(model_dir.join(f)).map_err(|e| format!("读取 {} 失败: {}", f, e))
    };
    let tokenizer_files = fastembed::TokenizerFiles {
        tokenizer_file: read_f("tokenizer.json")?,
        config_file: read_f("config.json")?,
        special_tokens_map_file: read_f("special_tokens_map.json")?,
        tokenizer_config_file: read_f("tokenizer_config.json")?,
    };
    let options = fastembed::InitOptionsUserDefined::new()
        .with_max_length(512)
        .with_intra_threads(4);
    fastembed::Bgem3Embedding::try_new_from_path(&model_dir, tokenizer_files, options)
        .map_err(|e| format!("加载 BGE-M3 模型失败（可尝试填写镜像地址后重试）: {}", e))
}

/// 把列拼成模型输入文本。样例只取前 5 个，避免句子超长影响效果。
fn build_column_text(col: &str, sheet: &str, filename: &str, value_type: &str, samples: &[String]) -> String {
    let mut s = format!(
        "列名：{}；所在表：{}；所在文件：{}；类型：{}",
        col, sheet, filename, value_type
    );
    if !samples.is_empty() {
        let sample_str = samples.iter().take(5).cloned().collect::<Vec<_>>().join("、");
        s.push_str("；样例值：");
        s.push_str(&sample_str);
    }
    s
}

/// f32 向量 → SQLite BLOB（每维 4 字节小端）
fn vector_to_blob(v: &[f32]) -> Vec<u8> {
    let mut bytes = Vec::with_capacity(v.len() * 4);
    for f in v {
        bytes.extend_from_slice(&f.to_le_bytes());
    }
    bytes
}

/// BLOB → f32 向量（与 vector_to_blob 严格互逆）
fn blob_to_vector(blob: &[u8]) -> Vec<f32> {
    blob.chunks_exact(4)
        .map(|c| f32::from_le_bytes([c[0], c[1], c[2], c[3]]))
        .collect()
}

/// 向量化公共内核：加载未向量化的列 → 分批嵌入 → 入库 → 记模型名/维度。
/// embed_batch 接收一批列文本，返回每个文本的 (稠密向量, 可选稀疏向量 JSON)。
/// 两种模型（bge 稠密 / BGE-M3 联合）都走这里，只差嵌入那一步。
fn vectorize_any(
    db_path: &str,
    model_name: &str,
    progress: &mut dyn FnMut(&str, usize, usize),
    embed_batch: &mut dyn FnMut(&[String]) -> Result<Vec<(Vec<f32>, Option<String>)>, String>,
) -> Result<KbVectorStats, String> {
    let start = std::time::Instant::now();
    let conn = open_db(db_path)?;

    // 模型切换检测：上次向量化用的模型不同 → 旧向量维度对不上，全部作废重算
    let prev_model: Option<String> = conn
        .query_row("SELECT value FROM kb_meta WHERE key='vector_model'", [], |r| r.get(0))
        .ok();
    if let Some(prev) = &prev_model {
        if prev != model_name {
            conn.execute("DELETE FROM kb_column_vectors", [])
                .map_err(|e| format!("清理旧向量失败: {}", e))?;
        }
    }

    // 加载所有还没有向量的列（外键级联保证文件重学后旧向量已自动删除）
    let mut stmt = conn
        .prepare(
            "SELECT c.id, c.col_name, c.sample_values, c.value_type, s.sheet_name, f.filename
             FROM kb_columns c
             JOIN kb_sheets s ON s.id = c.sheet_id
             JOIN kb_files f ON f.id = s.file_id
             LEFT JOIN kb_column_vectors v ON v.column_id = c.id
             WHERE v.column_id IS NULL",
        )
        .map_err(|e| format!("读取列失败: {}", e))?;
    let rows = stmt
        .query_map([], |r| {
            Ok((
                r.get::<_, i64>(0)?,
                r.get::<_, String>(1)?,
                r.get::<_, String>(2)?,
                r.get::<_, String>(3)?,
                r.get::<_, String>(4)?,
                r.get::<_, String>(5)?,
            ))
        })
        .map_err(|e| format!("读取列失败: {}", e))?;
    let mut pending: Vec<(i64, String)> = Vec::new();
    for row in rows {
        let (id, col, samples_json, value_type, sheet, filename) = match row {
            Ok(r) => r,
            Err(_) => continue,
        };
        let samples: Vec<String> = serde_json::from_str(&samples_json).unwrap_or_default();
        pending.push((
            id,
            build_column_text(&col, &sheet, &filename, &value_type, &samples),
        ));
    }
    drop(stmt);

    let columns_total = conn
        .query_row("SELECT COUNT(*) FROM kb_columns", [], |r| r.get::<_, i64>(0))
        .unwrap_or(0) as usize;
    let mut stats = KbVectorStats {
        columns_total,
        columns_embedded: 0,
        columns_skipped: columns_total.saturating_sub(pending.len()),
        dim: 0,
        model: model_name.to_string(),
        elapsed_ms: 0,
        errors: Vec::new(),
    };

    // 分批嵌入（batch 64：兼顾吞吐与内存，进度按批推进）
    const BATCH: usize = 64;
    let total = pending.len();
    for (bi, chunk) in pending.chunks(BATCH).enumerate() {
        let done = (bi * BATCH).min(total);
        progress("正在生成向量", done, total);
        let texts: Vec<String> = chunk.iter().map(|(_, t)| t.clone()).collect();
        let vecs = match embed_batch(&texts) {
            Ok(v) => v,
            Err(e) => {
                if stats.errors.len() < 10 {
                    stats.errors.push(format!("第 {} 批嵌入失败: {}", bi, e));
                }
                continue;
            }
        };
        for ((col_id, _), (v, sparse)) in chunk.iter().zip(vecs.iter()) {
            if stats.dim == 0 {
                stats.dim = v.len();
            }
            let blob = vector_to_blob(v);
            let _ = conn.execute(
                "INSERT OR REPLACE INTO kb_column_vectors (column_id, dim, vector, sparse) VALUES (?1,?2,?3,?4)",
                params![col_id, stats.dim as i64, blob, sparse],
            );
            stats.columns_embedded += 1;
        }
    }
    progress("向量化完成", total, total);

    // 记住本次用的模型与维度（查询时按它加载模型，避免维度不匹配）
    let _ = conn.execute(
        "INSERT OR REPLACE INTO kb_meta (key, value) VALUES ('vector_model', ?1)",
        params![model_name],
    );
    let _ = conn.execute(
        "INSERT OR REPLACE INTO kb_meta (key, value) VALUES ('vector_dim', ?1)",
        params![stats.dim.to_string()],
    );

    stats.elapsed_ms = start.elapsed().as_millis() as u64;
    Ok(stats)
}

/// 向量化（稠密模型 bge-small/large）：为还没有向量的列生成向量并入库。
/// 如果上次用的模型和本次不一样，先清掉旧向量（维度不一致不能混用）。
pub fn vectorize(
    db_path: &str,
    model_name: &str,
    model: &mut fastembed::TextEmbedding,
    progress: &mut dyn FnMut(&str, usize, usize),
) -> Result<KbVectorStats, String> {
    const BATCH: usize = 64;
    vectorize_any(db_path, model_name, progress, &mut |texts| {
        let vecs = model
            .embed(texts.to_vec(), Some(BATCH))
            .map_err(|e| e.to_string())?;
        Ok(vecs.into_iter().map(|v| (v, None)).collect())
    })
}

/// 向量化（BGE-M3 联合模型）：一次前向同时产出 dense + sparse，稀疏部分入库供三路 RRF 使用。
pub fn vectorize_m3(
    db_path: &str,
    model_name: &str,
    model: &mut fastembed::Bgem3Embedding,
    progress: &mut dyn FnMut(&str, usize, usize),
) -> Result<KbVectorStats, String> {
    const BATCH: usize = 16; // BGE-M3 输出 dense+sparse+colbert，batch 小一点省内存
    vectorize_any(db_path, model_name, progress, &mut |texts| {
        let out = model
            .embed(texts.to_vec(), Some(BATCH))
            .map_err(|e| e.to_string())?;
        Ok(out
            .dense
            .into_iter()
            .zip(out.sparse.into_iter())
            .map(|(d, s)| (d, Some(sparse_to_json(&s))))
            .collect())
    })
}

/// 已向量化列数（快速判断是否需要/能否走语义检索）
pub fn vector_count(db_path: &str) -> Result<usize, String> {
    let conn = open_db(db_path)?;
    let n: i64 = conn
        .query_row("SELECT COUNT(*) FROM kb_column_vectors", [], |r| r.get(0))
        .unwrap_or(0);
    Ok(n as usize)
}

/// 上次向量化用的模型名（small/large），空表示还没向量化
pub fn kb_vector_model(db_path: &str) -> Option<String> {
    let conn = open_db(db_path).ok()?;
    conn.query_row("SELECT value FROM kb_meta WHERE key='vector_model'", [], |r| r.get(0))
        .ok()
}

/// 向量状态：已向量化列数 / 总列数 / 模型名 / 维度 / 模型是否已加载
pub fn vector_status(db_path: &str, cache_dir: &str) -> Result<KbVectorStatus, String> {
    let conn = open_db(db_path)?;
    let columns_total: i64 = conn
        .query_row("SELECT COUNT(*) FROM kb_columns", [], |r| r.get(0))
        .unwrap_or(0);
    let vectors: i64 = conn
        .query_row("SELECT COUNT(*) FROM kb_column_vectors", [], |r| r.get(0))
        .unwrap_or(0);
    let model: String = conn
        .query_row("SELECT value FROM kb_meta WHERE key='vector_model'", [], |r| r.get(0))
        .unwrap_or_default();
    let dim: usize = conn
        .query_row("SELECT value FROM kb_meta WHERE key='vector_dim'", [], |r| r.get::<_, String>(0))
        .ok()
        .and_then(|s| s.parse().ok())
        .unwrap_or(0);
    // V2.3：BGE-M3 走独立单例，模型加载状态两个都要看
    let model_loaded = if model == "m3" {
        kb_m3().lock().map(|g| g.is_some()).unwrap_or(false)
    } else {
        kb_model().lock().map(|g| g.is_some()).unwrap_or(false)
    };
    Ok(KbVectorStatus {
        columns_total: columns_total as usize,
        vectors: vectors as usize,
        model,
        dim,
        model_loaded,
        cache_dir: cache_dir.to_string(),
    })
}

/// 拆分查询词（空格 / 常见中文分隔符）
fn split_tokens(q: &str) -> Vec<String> {
    q.split(|c: char| c.is_whitespace() || "；;，,、".contains(c))
        .map(|s| s.trim().to_lowercase())
        .filter(|s| !s.is_empty())
        .collect()
}

/// RRF（Reciprocal Rank Fusion）：融合两路排序结果。
/// 每路第 rank 名（从 0 开始）贡献 1/(k + rank)，两路贡献相加得最终分。
/// 好处：不需要两路分数在同一量纲，只依赖排序位置，稳定不敏感。
pub fn rrf_fuse(kw_ranked: &[usize], sem_ranked: &[usize], k: f64) -> Vec<(usize, f64)> {
    let mut fused: HashMap<usize, f64> = HashMap::new();
    for (rank, &idx) in kw_ranked.iter().enumerate() {
        *fused.entry(idx).or_insert(0.0) += 1.0 / (k + rank as f64);
    }
    for (rank, &idx) in sem_ranked.iter().enumerate() {
        *fused.entry(idx).or_insert(0.0) += 1.0 / (k + rank as f64);
    }
    let mut list: Vec<(usize, f64)> = fused.into_iter().collect();
    list.sort_by(|a, b| b.1.partial_cmp(&a.1).unwrap_or(std::cmp::Ordering::Equal));
    list
}

/// 三路 RRF（BGE-M3 用）：关键字 + 稠密 + 稀疏各按排名贡献 1/(k+rank)，三路求和
pub fn rrf_fuse3(
    a: &[usize],
    b: &[usize],
    c: &[usize],
    k: f64,
) -> Vec<(usize, f64)> {
    let mut fused: HashMap<usize, f64> = HashMap::new();
    for (rank, &idx) in a.iter().enumerate() {
        *fused.entry(idx).or_insert(0.0) += 1.0 / (k + rank as f64);
    }
    for (rank, &idx) in b.iter().enumerate() {
        *fused.entry(idx).or_insert(0.0) += 1.0 / (k + rank as f64);
    }
    for (rank, &idx) in c.iter().enumerate() {
        *fused.entry(idx).or_insert(0.0) += 1.0 / (k + rank as f64);
    }
    let mut list: Vec<(usize, f64)> = fused.into_iter().collect();
    list.sort_by(|a, b| b.1.partial_cmp(&a.1).unwrap_or(std::cmp::Ordering::Equal));
    list
}

/// sigmoid：把重排模型的 logits 分数映射到 0~1（可理解为"相关概率"）
fn sigmoid(x: f32) -> f32 {
    1.0 / (1.0 + (-x).exp())
}

/// 精排后取最终顺序（纯函数，便于单测）：
/// candidates 是粗排候选列下标；rerank 是重排结果，每项 (候选相对下标, 分数)；
/// 有重排时按分数降序，没有时保持粗排顺序；最后统一截取前 limit 个。
fn final_order(candidates: &[usize], rerank: Option<&[(usize, f32)]>, limit: usize) -> Vec<usize> {
    match rerank {
        Some(scores) => {
            let mut sorted = scores.to_vec();
            sorted.sort_by(|a, b| b.1.total_cmp(&a.1));
            sorted.into_iter().map(|(ci, _)| candidates[ci]).take(limit).collect()
        }
        None => candidates.iter().copied().take(limit).collect(),
    }
}

/// 对粗排候选做交叉编码器精排（query + 列文本拼接一次前向）。
/// 返回 (列下标 → sigmoid 相关度, 候选相对下标 → 原始 logits)，
/// 前者给结果展示用，后者给 final_order 排序用。
fn rerank_candidates(
    rr: &mut fastembed::TextRerank,
    raw_query: &str,
    docs: &[String],
    candidates: &[usize],
) -> Result<(HashMap<usize, f32>, Vec<(usize, f32)>), String> {
    let results = rr
        .rerank(raw_query.trim().to_string(), docs, false, Some(16))
        .map_err(|e| format!("重排失败: {}", e))?;
    let mut scores: HashMap<usize, f32> = HashMap::new();
    for r in &results {
        scores.insert(candidates[r.index], sigmoid(r.score));
    }
    let pairs: Vec<(usize, f32)> = results.iter().map(|r| (r.index, r.score)).collect();
    Ok((scores, pairs))
}

/// 按最终顺序组装 KbMatch（query_semantic / query_semantic_m3 共用）。
/// 无重排时分数用 RRF 映射；有重排用 sigmoid 相关度；sparse_scores 是 BGE-M3 的稀疏命中分（可选）。
fn assemble_matches(
    cols: &[(KbMatchBase, Vec<f32>)],
    ordered: &[usize],
    fused_map: &HashMap<usize, f64>,
    qv: &[f32],
    q: &str,
    tokens: &[String],
    rerank_scores: &HashMap<usize, f32>,
    sparse_scores: Option<&HashMap<usize, f32>>,
) -> Vec<KbMatch> {
    let mut results: Vec<KbMatch> = Vec::new();
    for &idx in ordered {
        let (base, vec) = &cols[idx];
        let cosine = fastembed::similarity::cosine_similarity(qv, vec) as f64;
        let (_, kw_why) =
            score_column(q, tokens, &base.filename, &base.file, &base.sheet, &base.col, &base.samples);
        let mut why = format!("语义相似度 {:.2}", cosine);
        if let Some(sp) = sparse_scores {
            if let Some(&s) = sp.get(&idx) {
                why.push_str(&format!("；词项命中 {:.2}", s));
            }
        }
        if !kw_why.is_empty() {
            why.push_str(&format!("；关键字：{}", kw_why));
        }
        // 有重排：分数用 sigmoid 相关度（与排序一致，0-100）；没有则退回 RRF 映射
        let score = if let Some(&sig) = rerank_scores.get(&idx) {
            why.push_str(&format!("；重排相关度 {:.2}", sig));
            (sig * 100.0).round().clamp(0.0, 100.0) as f64
        } else {
            let rrf = fused_map.get(&idx).copied().unwrap_or(0.0);
            // RRF 分数很小（0.01~0.03），乘系数映射到 0-100 便于展示
            (rrf * 2500.0 + 5.0).min(100.0)
        };
        results.push(KbMatch {
            file: base.file.clone(),
            sheet: base.sheet.clone(),
            column: base.col.clone(),
            column_index: base.col_idx + 1,
            value_type: base.value_type.clone(),
            samples: base.samples.clone(),
            filled_rows: base.filled,
            total_rows: base.total_rows,
            score,
            time_hint: base.time_hint.clone(),
            why,
        });
    }
    results
}

/// 列查询基座（关键字与语义两条查询路径共用的列信息）
struct KbMatchBase {
    file: String,
    filename: String,
    sheet: String,
    col: String,
    col_idx: usize,
    value_type: String,
    samples: Vec<String>,
    filled: usize,
    total_rows: usize,
    time_hint: String,
}

/// 语义查询：问题 → 向量 → 与所有列向量算余弦 → 与 V1 关键字打分做 RRF 融合。
/// 传了 reranker（交叉编码器）时，再对粗排 top-30 做精排，纠正向量误召回。
/// 没有向量时自动退回纯关键字 query()。
pub fn query_semantic(
    db_path: &str,
    raw_query: &str,
    limit: usize,
    model: &mut fastembed::TextEmbedding,
    reranker: Option<&mut fastembed::TextRerank>,
) -> Result<Vec<KbMatch>, String> {
    let conn = open_db(db_path)?;
    let q = raw_query.trim().to_lowercase();
    if q.is_empty() {
        return Ok(Vec::new());
    }
    let tokens = split_tokens(&q);

    // 1. 加载所有"有向量"的列（详情 + 向量）
    let mut stmt = conn
        .prepare(
            "SELECT c.id, f.path, f.filename, f.time_hint, s.sheet_name, s.row_count, s.time_hint,
                    c.col_name, c.col_index, c.sample_values, c.filled_rows, c.value_type, v.vector
             FROM kb_column_vectors v
             JOIN kb_columns c ON c.id = v.column_id
             JOIN kb_sheets s ON s.id = c.sheet_id
             JOIN kb_files f ON f.id = s.file_id",
        )
        .map_err(|e| format!("读取向量失败: {}", e))?;
    let rows = stmt
        .query_map([], |r| {
            Ok((
                r.get::<_, i64>(0)?,
                r.get::<_, String>(1)?,
                r.get::<_, String>(2)?,
                r.get::<_, String>(3)?,
                r.get::<_, String>(4)?,
                r.get::<_, i64>(5)?,
                r.get::<_, String>(6)?,
                r.get::<_, String>(7)?,
                r.get::<_, i64>(8)?,
                r.get::<_, String>(9)?,
                r.get::<_, i64>(10)?,
                r.get::<_, String>(11)?,
                r.get::<_, Vec<u8>>(12)?,
            ))
        })
        .map_err(|e| format!("读取向量失败: {}", e))?;
    let mut cols: Vec<(KbMatchBase, Vec<f32>)> = Vec::new();
    for row in rows {
        let (
            _id,
            file,
            filename,
            f_time,
            sheet,
            row_count,
            s_time,
            col,
            col_idx,
            samples_json,
            filled,
            value_type,
            blob,
        ) = match row {
            Ok(r) => r,
            Err(_) => continue,
        };
        let samples: Vec<String> = serde_json::from_str(&samples_json).unwrap_or_default();
        let time_hint = if !s_time.is_empty() { s_time } else { f_time.clone() };
        let base = KbMatchBase {
            file,
            filename,
            sheet,
            col,
            col_idx: col_idx as usize,
            value_type,
            samples,
            filled: filled as usize,
            total_rows: row_count as usize,
            time_hint,
        };
        cols.push((base, blob_to_vector(&blob)));
    }
    drop(stmt);
    if cols.is_empty() {
        // 还没有任何向量：退回 V1 关键字查询
        return query(db_path, raw_query, limit);
    }

    // 2. V1 关键字打分（同一套规则，只对"有向量"的列算）
    let kw_scores: Vec<f64> = cols
        .iter()
        .map(|(b, _)| score_column(&q, &tokens, &b.filename, &b.file, &b.sheet, &b.col, &b.samples).0)
        .collect();
    let mut kw_ranked: Vec<usize> = (0..cols.len()).filter(|&i| kw_scores[i] >= 1.0).collect();
    kw_ranked.sort_by(|&a, &b| {
        kw_scores[b].partial_cmp(&kw_scores[a]).unwrap_or(std::cmp::Ordering::Equal)
    });

    // 3. 查询向量 + 余弦相似度排序（取前 60 名参与融合，更靠后的贡献可忽略）
    let qv = model
        .embed(vec![raw_query.trim().to_string()], None)
        .map_err(|e| format!("语义搜索失败: {}", e))?
        .into_iter()
        .next()
        .ok_or_else(|| "模型没有输出向量".to_string())?;
    let mut sem_ranked: Vec<(usize, f32)> = cols
        .iter()
        .enumerate()
        .map(|(i, (_, v))| (i, fastembed::similarity::cosine_similarity(&qv, v)))
        .collect();
    sem_ranked.sort_by(|a, b| b.1.total_cmp(&a.1));
    sem_ranked.truncate(60);
    let sem_ranked: Vec<usize> = sem_ranked.iter().map(|(i, _)| *i).collect();

    // 4. RRF 融合 → 粗排候选（只取前 30 名参与精排：列很多时对全部列精排太慢，
    //    而 RRF 前 30 名之后基本是无关列，重排也救不回来）
    let fused = rrf_fuse(&kw_ranked, &sem_ranked, 60.0);
    let fused_map: HashMap<usize, f64> = fused.iter().copied().collect();
    let candidates: Vec<usize> = fused.iter().take(30).map(|(idx, _)| *idx).collect();

    // 4.1 交叉编码器精排：问题与每列文本拼接后一次前向，分数是 logits（可为负）
    let (rerank_scores, rerank_pairs) = if let Some(rr) = reranker {
        // 拼重排输入文本（与向量化时同一套 build_column_text，保证口径一致）
        let docs: Vec<String> = candidates
            .iter()
            .map(|&idx| {
                let (base, _) = &cols[idx];
                build_column_text(&base.col, &base.sheet, &base.filename, &base.value_type, &base.samples)
            })
            .collect();
        rerank_candidates(rr, raw_query, &docs, &candidates)?
    } else {
        (HashMap::new(), Vec::new())
    };

    // 4.2 按最终顺序（重排时按重排分数降序）组装结果
    let rerank_ref = if rerank_pairs.is_empty() { None } else { Some(rerank_pairs.as_slice()) };
    let ordered = final_order(&candidates, rerank_ref, limit.max(1));
    Ok(assemble_matches(
        &cols, &ordered, &fused_map, &qv, &q, &tokens, &rerank_scores, None,
    ))
}

/// BGE-M3 语义查询：关键字 + 稠密余弦 + 稀疏词项命中 三路 RRF 粗排 →（可选）交叉编码器精排。
/// 稀疏部分解决"词项精确命中"（如「医保报销」↔「医保」），比纯稠密更稳。
pub fn query_semantic_m3(
    db_path: &str,
    raw_query: &str,
    limit: usize,
    model: &mut fastembed::Bgem3Embedding,
    reranker: Option<&mut fastembed::TextRerank>,
) -> Result<Vec<KbMatch>, String> {
    let conn = open_db(db_path)?;
    let q = raw_query.trim().to_lowercase();
    if q.is_empty() {
        return Ok(Vec::new());
    }
    let tokens = split_tokens(&q);

    // 1. 加载所有"有向量"的列（详情 + 稠密向量 + 稀疏向量）
    let mut stmt = conn
        .prepare(
            "SELECT c.id, f.path, f.filename, f.time_hint, s.sheet_name, s.row_count, s.time_hint,
                    c.col_name, c.col_index, c.sample_values, c.filled_rows, c.value_type, v.vector, v.sparse
             FROM kb_column_vectors v
             JOIN kb_columns c ON c.id = v.column_id
             JOIN kb_sheets s ON s.id = c.sheet_id
             JOIN kb_files f ON f.id = s.file_id",
        )
        .map_err(|e| format!("读取向量失败: {}", e))?;
    let rows = stmt
        .query_map([], |r| {
            Ok((
                r.get::<_, i64>(0)?,
                r.get::<_, String>(1)?,
                r.get::<_, String>(2)?,
                r.get::<_, String>(3)?,
                r.get::<_, String>(4)?,
                r.get::<_, i64>(5)?,
                r.get::<_, String>(6)?,
                r.get::<_, String>(7)?,
                r.get::<_, i64>(8)?,
                r.get::<_, String>(9)?,
                r.get::<_, i64>(10)?,
                r.get::<_, String>(11)?,
                r.get::<_, Vec<u8>>(12)?,
                r.get::<_, Option<String>>(13)?,
            ))
        })
        .map_err(|e| format!("读取向量失败: {}", e))?;
    let mut cols: Vec<(KbMatchBase, Vec<f32>, Option<fastembed::SparseEmbedding>)> = Vec::new();
    for row in rows {
        let (
            _id, file, filename, f_time, sheet, row_count, s_time, col, col_idx,
            samples_json, filled, value_type, blob, sparse_json,
        ) = match row {
            Ok(r) => r,
            Err(_) => continue,
        };
        let samples: Vec<String> = serde_json::from_str(&samples_json).unwrap_or_default();
        let time_hint = if !s_time.is_empty() { s_time } else { f_time.clone() };
        let base = KbMatchBase {
            file,
            filename,
            sheet,
            col,
            col_idx: col_idx as usize,
            value_type,
            samples,
            filled: filled as usize,
            total_rows: row_count as usize,
            time_hint,
        };
        let sparse = sparse_json.as_deref().and_then(json_to_sparse);
        cols.push((base, blob_to_vector(&blob), sparse));
    }
    drop(stmt);
    if cols.is_empty() {
        return query(db_path, raw_query, limit);
    }

    // 2. V1 关键字打分排序
    let kw_scores: Vec<f64> = cols
        .iter()
        .map(|(b, _, _)| score_column(&q, &tokens, &b.filename, &b.file, &b.sheet, &b.col, &b.samples).0)
        .collect();
    let mut kw_ranked: Vec<usize> = (0..cols.len()).filter(|&i| kw_scores[i] >= 1.0).collect();
    kw_ranked.sort_by(|&a, &b| {
        kw_scores[b].partial_cmp(&kw_scores[a]).unwrap_or(std::cmp::Ordering::Equal)
    });

    // 3. 查询嵌入：dense + sparse 一次前向
    let out = model
        .embed(vec![raw_query.trim().to_string()], None)
        .map_err(|e| format!("语义搜索失败: {}", e))?;
    let qv = out
        .dense
        .into_iter()
        .next()
        .ok_or_else(|| "模型没有输出向量".to_string())?;
    let qs = out.sparse.into_iter().next().unwrap_or(fastembed::SparseEmbedding {
        indices: Vec::new(),
        values: Vec::new(),
    });

    // 3.1 稠密余弦排序（前 60）
    let mut sem_ranked: Vec<(usize, f32)> = cols
        .iter()
        .enumerate()
        .map(|(i, (_, v, _))| (i, fastembed::similarity::cosine_similarity(&qv, v)))
        .collect();
    sem_ranked.sort_by(|a, b| b.1.total_cmp(&a.1));
    sem_ranked.truncate(60);
    let sem_ranked: Vec<usize> = sem_ranked.iter().map(|(i, _)| *i).collect();

    // 3.2 稀疏词项命中排序（前 60）：只对交集 token 加权，弥补"词汇面"匹配
    let mut sp_scores: HashMap<usize, f32> = HashMap::new();
    let mut sp_ranked: Vec<(usize, f32)> = cols
        .iter()
        .enumerate()
        .map(|(i, (_, _, s))| {
            let score = s.as_ref().map(|cs| sparse_cosine(&qs, cs)).unwrap_or(0.0);
            sp_scores.insert(i, score);
            (i, score)
        })
        .collect();
    sp_ranked.sort_by(|a, b| b.1.total_cmp(&a.1));
    sp_ranked.truncate(60);
    let sp_ranked: Vec<usize> = sp_ranked.iter().map(|(i, _)| *i).collect();

    // 4. 三路 RRF 融合 → 粗排候选（前 30 名参与精排）
    let fused = rrf_fuse3(&kw_ranked, &sem_ranked, &sp_ranked, 60.0);
    let fused_map: HashMap<usize, f64> = fused.iter().copied().collect();
    let candidates: Vec<usize> = fused.iter().take(30).map(|(idx, _)| *idx).collect();

    // 5. 交叉编码器精排 + 组装（稀疏命中分放进 why）
    let (rerank_scores, rerank_pairs) = if let Some(rr) = reranker {
        let docs: Vec<String> = candidates
            .iter()
            .map(|&idx| {
                let (base, _, _) = &cols[idx];
                build_column_text(&base.col, &base.sheet, &base.filename, &base.value_type, &base.samples)
            })
            .collect();
        rerank_candidates(rr, raw_query, &docs, &candidates)?
    } else {
        (HashMap::new(), Vec::new())
    };
    let rerank_ref = if rerank_pairs.is_empty() { None } else { Some(rerank_pairs.as_slice()) };
    let ordered = final_order(&candidates, rerank_ref, limit.max(1));
    let cols2: Vec<(KbMatchBase, Vec<f32>)> = cols
        .into_iter()
        .map(|(b, v, _)| (b, v))
        .collect();
    Ok(assemble_matches(
        &cols2, &ordered, &fused_map, &qv, &q, &tokens, &rerank_scores, Some(&sp_scores),
    ))
}

// ---------- 状态 / 清空 ----------

/// 知识库状态统计
pub fn status(db_path: &str) -> Result<KbStatus, String> {
    let conn = open_db(db_path)?;
    let file_count: i64 = conn.query_row("SELECT COUNT(*) FROM kb_files", [], |r| r.get(0)).unwrap_or(0);
    let sheet_count: i64 = conn.query_row("SELECT COUNT(*) FROM kb_sheets", [], |r| r.get(0)).unwrap_or(0);
    let column_count: i64 = conn.query_row("SELECT COUNT(*) FROM kb_columns", [], |r| r.get(0)).unwrap_or(0);
    let total_rows: i64 = conn.query_row("SELECT COALESCE(SUM(total_rows),0) FROM kb_files", [], |r| r.get(0)).unwrap_or(0);
    let db_size_bytes = std::fs::metadata(db_path).map(|m| m.len()).unwrap_or(0);
    Ok(KbStatus {
        file_count: file_count as usize,
        sheet_count: sheet_count as usize,
        column_count: column_count as usize,
        total_rows: total_rows as usize,
        db_size_bytes,
        db_path: db_path.to_string(),
    })
}

/// 清空知识库
pub fn clear(db_path: &str) -> Result<String, String> {
    let conn = open_db(db_path)?;
    let _ = conn.execute("DELETE FROM kb_files", []);
    conn.execute("DELETE FROM kb_meta", [])
        .map_err(|e| format!("清空知识库失败: {}", e))?;
    Ok("知识库已清空".into())
}

// ---------- 工具 ----------

/// 判断路径是否是支持的 Excel 文件
fn is_excel_path(path: &Path) -> bool {
    path.extension()
        .map(|e| {
            let e = e.to_string_lossy().to_lowercase();
            matches!(e.as_str(), "xlsx" | "xls" | "xlsm" | "xlsb" | "ods" | "csv")
        })
        .unwrap_or(false)
}

/// 统一路径写法（Windows 盘符小写 + 结尾分隔符），用于去重与清理。
/// 【重要】必须与 lib.rs 的 normalize_root_dir 保持一致（盘符小写、反斜杠、去尾分隔符），
/// 否则"清理已删除文件"会因大小写不一致误删刚学到的记录（曾踩坑：学习后库里马上被清空）。
fn norm_path(p: &Path) -> String {
    let s = p.to_string_lossy().trim().to_string();
    let mut s = s.replace('/', "\\");
    if s.len() >= 2 && s.as_bytes()[1] == b':' && s.as_bytes()[0].is_ascii_uppercase() {
        let mut cs: Vec<char> = s.chars().collect();
        cs[0] = cs[0].to_ascii_lowercase();
        s = cs.into_iter().collect();
    }
    while s.len() > 3 && s.ends_with('\\') {
        s.pop();
    }
    s
}

/// 归一化根目录（作为知识库里 root_dir 标记）
fn normalize_root(root: &str) -> String {
    norm_path(Path::new(root))
}

// ============================================================
// 本地知识库 V3：本地小模型智能解读（llamafile + Qwen2.5-1.5B）
// ============================================================
// 目标：让软件"离线读懂"知识库检索结果 —— 用户用大白话问财务问题
//       （如「为什么这个月营业额下降了？」），软件先从知识库召回相关字段，
//       再交给本机的小模型（Qwen2.5-1.5B-Instruct 量化版）生成财务解读。
// 方案：llamafile.exe（Mozilla-Ocho 出品，40MB 自包含单文件，内含 llama-server
//       与 OpenAI 兼容的 /v1/chat/completions 接口）作为推理引擎；
//       用子进程方式启动，固定监听 127.0.0.1:8081，全程离线、不上传任何数据。
// 踩坑记录（2026-08 实测）：
//   - llama.cpp 官方 b8121/b7603/b5079 的 Windows CPU 构建在本机（i7-10510U）
//     全部启动即 0xC0000005 崩溃（连 noavx 版也崩），只有 llamafile 能跑，
//     故最终选定 llamafile 作为跨机器最稳的引擎。
//   - 官方最新 release（b10297 等）已不再发布 win-cpu-x64 包，旧版才有。
//   - HF 直连下载经常超时，必须支持镜像（hf-mirror.com），且用 curl 断点续传。
// ============================================================

/// 推理引擎文件名（llamafile 自包含可执行文件）
pub const LLM_ENGINE_FILE: &str = "llamafile.exe";
/// 模型文件名（Qwen2.5-1.5B-Instruct Q4_K_M 量化 GGUF，约 1.1GB）
pub const LLM_MODEL_FILE: &str = "qwen2.5-1.5b-instruct-q4_k_m.gguf";
/// 引擎下载地址（GitHub release；thin 版约 40MB）
pub const LLM_ENGINE_URL: &str =
    "https://github.com/Mozilla-Ocho/llamafile/releases/download/0.10.5/llamafile-0.10.5-thin";
/// 模型 HF 仓库名（镜像下载时拼成 镜像地址/仓库名/resolve/main/模型名）
pub const LLM_MODEL_HF_REPO: &str = "Qwen/Qwen2.5-1.5B-Instruct-GGUF";
/// 本地模型服务固定端口（先探测是否已有服务在跑，有则复用）
pub const LLM_PORT: u16 = 8081;
/// 当前激活的模型文件名配置（导入的微调模型靠它切换；无配置时回退默认模型）
pub const LLM_MODEL_CONFIG: &str = "active_model.json";
/// 已知模型文件大小（字节，用于下载进度百分比；探不到 Content-Length 时兜底）
const LLM_MODEL_KNOWN_SIZE: u64 = 1_117_320_736;

/// 全局子进程句柄：应用退出时 kill 掉，避免后台残留占内存
static LLM_CHILD: std::sync::OnceLock<std::sync::Mutex<Option<std::process::Child>>> =
    std::sync::OnceLock::new();

fn llm_child() -> &'static std::sync::Mutex<Option<std::process::Child>> {
    LLM_CHILD.get_or_init(|| std::sync::Mutex::new(None))
}

/// Job Object 句柄：把 llamafile 子进程关进去后，句柄必须保存到进程结束，
/// 否则一旦被回收，KILL_ON_JOB_CLOSE 会提前把子进程杀掉。
#[cfg(windows)]
static LLM_JOB: std::sync::OnceLock<std::sync::Mutex<Option<windows_sys::Win32::Foundation::HANDLE>>> =
    std::sync::OnceLock::new();

/// 把子进程放进 Job Object（KILL_ON_JOB_CLOSE）：
/// 应用进程无论正常退出还是被任务管理器强制结束，操作系统都会把子进程一并终止，
/// 不会遗留后台占内存的孤儿服务。若分配失败（如进程已在别的 Job 中）则跳过，
/// 回退到 RunEvent::Exit 的优雅清理。
/// 尝试把子进程放进 Job Object；成功返回 true。失败原因写进独立的 job.log 便于排查
/// （不写 server.log：那是个与子进程 stdout 共享文件指针的文件，日志顺序不可靠）。
#[cfg(windows)]
fn assign_to_job(child: &mut std::process::Child, dir: &std::path::Path) -> bool {
    use std::io::Write;
    use std::os::windows::io::AsRawHandle;
    use windows_sys::Win32::Foundation::{GetLastError, HANDLE};
    use windows_sys::Win32::System::JobObjects::*;
    // 独立诊断文件：job.log（与 server.log 分开，避免共享文件指针导致日志错乱）
    let mut jlog = std::fs::File::create(dir.join("job.log")).ok();
    let mut err = |phase: &str| {
        let code = unsafe { GetLastError() };
        if let Some(j) = jlog.as_mut() {
            let _ = writeln!(j, "[job-object] {} 失败, GetLastError={}", phase, code);
        }
    };
    unsafe {
        let job = CreateJobObjectW(std::ptr::null(), std::ptr::null());
        if job == 0 {
            err("CreateJobObjectW");
            return false;
        }
        let mut info: JOBOBJECT_EXTENDED_LIMIT_INFORMATION = std::mem::zeroed();
        info.BasicLimitInformation.LimitFlags = JOB_OBJECT_LIMIT_KILL_ON_JOB_CLOSE;
        let ok = SetInformationJobObject(
            job,
            JobObjectExtendedLimitInformation,
            &info as *const _ as *const _,
            std::mem::size_of::<JOBOBJECT_EXTENDED_LIMIT_INFORMATION>() as u32,
        );
        if ok == 0 {
            err("SetInformationJobObject");
            return false;
        }
        let assigned = AssignProcessToJobObject(job, child.as_raw_handle() as HANDLE);
        if assigned == 0 {
            err("AssignProcessToJobObject（多半是应用已在某个 Job 内，嵌套分配被拒）");
            return false;
        }
        LLM_JOB
            .get_or_init(|| std::sync::Mutex::new(None))
            .lock()
            .map(|mut g| *g = Some(job))
            .ok();
        if let Some(j) = jlog.as_mut() {
            let _ = writeln!(j, "[job-object] 分配成功：父进程死亡时子进程将自动终止");
        }
        true
    }
}

/// 本地模型状态（前端状态卡展示用）
#[derive(Debug, Serialize, Clone)]
pub struct LlmStatus {
    pub engine_downloaded: bool,   // llamafile.exe 是否已就位
    pub model_downloaded: bool,    // GGUF 模型是否已就位
    pub model_partial: bool,       // GGUF 已下载一部分（断点续传进行中/中断）
    pub model_file: Option<String>, // 模型文件名（前端展示）
    pub model_size: u64,           // 模型文件大小（字节）
    pub model_is_custom: bool,     // 当前激活模型是否为导入的自定义模型（前端决定是否显示"恢复默认"）
    pub server_running: bool,      // 8081 端口是否已有可用服务
    pub job_guarded: bool,         // 是否已用 Job Object 保护（应用崩溃时子进程自动终止）
    pub port: u16,                 // 服务端口
}

/// V3 文件目录：AppData/knowledge/llm/
pub fn llm_dir(data_dir: &std::path::Path) -> std::path::PathBuf {
    data_dir.join("knowledge").join("llm")
}

/// 读取"当前激活的模型文件名"：config 优先；无配置或文件不存在时回退默认模型。
/// 导入的微调模型在重启软件后仍然生效；删掉文件后自动回退默认模型，不会卡死。
pub fn active_model_name(data_dir: &std::path::Path) -> String {
    let dir = llm_dir(data_dir);
    if let Ok(text) = std::fs::read_to_string(dir.join(LLM_MODEL_CONFIG)) {
        if let Ok(v) = serde_json::from_str::<serde_json::Value>(&text) {
            if let Some(name) = v.get("model_file").and_then(|s| s.as_str()) {
                // 只接受 .gguf 且文件真实存在，避免坏配置指向不存在的模型
                if name.ends_with(".gguf") && dir.join(name).exists() {
                    return name.to_string();
                }
            }
        }
    }
    LLM_MODEL_FILE.to_string()
}

/// 写"当前激活的模型文件名"（临时文件 + rename 原子替换，避免写一半崩溃留下坏配置）
pub fn set_active_model_name(data_dir: &std::path::Path, name: &str) -> Result<(), String> {
    let dir = llm_dir(data_dir);
    std::fs::create_dir_all(&dir).map_err(|e| format!("创建模型目录失败: {}", e))?;
    let cfg = dir.join(LLM_MODEL_CONFIG);
    let tmp = dir.join(format!("{}.tmp", LLM_MODEL_CONFIG));
    let json = serde_json::json!({ "model_file": name }).to_string();
    std::fs::write(&tmp, json).map_err(|e| format!("写入模型配置失败: {}", e))?;
    std::fs::rename(&tmp, &cfg).map_err(|e| format!("更新模型配置失败: {}", e))?;
    Ok(())
}

/// 校验文件是否为有效 GGUF 模型（头 4 字节必须是 "GGUF" 魔数）
fn is_valid_gguf(p: &std::path::Path) -> bool {
    use std::io::Read;
    let mut f = match std::fs::File::open(p) {
        Ok(f) => f,
        Err(_) => return false,
    };
    let mut head = [0u8; 4];
    f.read_exact(&mut head).map(|_| &head == b"GGUF").unwrap_or(false)
}

/// 当前本地模型状态
pub fn llm_status(data_dir: &std::path::Path) -> LlmStatus {
    let dir = llm_dir(data_dir);
    let engine = dir.join(LLM_ENGINE_FILE);
    // 当前激活的模型（可能是导入的微调模型）：默认模型要求达到已知完整大小；
    // 导入的自定义模型只要求是有效 GGUF（头 4 字节 magic），大小以实际为准
    let model_name = active_model_name(data_dir);
    let model = dir.join(&model_name);
    let model_size = std::fs::metadata(&model).map(|m| m.len()).unwrap_or(0);
    let model_complete = if model_name == LLM_MODEL_FILE {
        model.exists() && model_size >= LLM_MODEL_KNOWN_SIZE
    } else {
        is_valid_gguf(&model)
    };
    let job_guarded = LLM_JOB
        .get()
        .and_then(|m| m.lock().ok())
        .map(|g| g.is_some())
        .unwrap_or(false);
    LlmStatus {
        engine_downloaded: engine.exists(),
        model_downloaded: model_complete,
        // 只有默认模型才有"下载中"的概念；导入的自定义模型要么有效要么无效
        model_partial: model.exists() && !model_complete && model_size > 0 && model_name == LLM_MODEL_FILE,
        model_file: if model.exists() { Some(model_name.clone()) } else { None },
        model_size,
        model_is_custom: model_name != LLM_MODEL_FILE,
        server_running: server_alive(),
        job_guarded,
        port: LLM_PORT,
    }
}

/// 探测 127.0.0.1:LLM_PORT 是否已有本地模型服务（用 /v1/models 探活）
fn server_alive() -> bool {
    match ureq::get(&format!("http://127.0.0.1:{}/v1/models", LLM_PORT))
        .timeout(std::time::Duration::from_secs(2))
        .call()
    {
        Ok(r) => r.status() == 200,
        Err(_) => false,
    }
}

/// 拼模型下载地址：
/// - 留空 → 官方 huggingface.co
/// - 镜像含 modelscope → ModelScope 风格（/models/<仓库>/resolve/master/<文件>，国内最快）
/// - 其他镜像（如 hf-mirror.com）→ HF 风格（/<仓库>/resolve/main/<文件>）
fn model_download_url(mirror: &str) -> String {
    let base = mirror.trim().trim_end_matches('/');
    let base = if base.is_empty() {
        "https://huggingface.co".to_string()
    } else {
        base.to_string()
    };
    if base.contains("modelscope") {
        format!("{}/models/{}/resolve/master/{}", base, LLM_MODEL_HF_REPO, LLM_MODEL_FILE)
    } else {
        format!("{}/{}/resolve/main/{}", base, LLM_MODEL_HF_REPO, LLM_MODEL_FILE)
    }
}

/// 用 curl 探 URL 的 Content-Length（失败返回 0，表示"总大小未知"）
fn probe_size_with_curl(url: &str) -> u64 {
    let out = std::process::Command::new("curl")
        .args(["-sI", "-L", "--connect-timeout", "10"])
        .arg(url)
        .output();
    match out {
        Ok(o) => {
            let text = String::from_utf8_lossy(&o.stdout);
            for line in text.lines() {
                let lower = line.to_lowercase();
                if let Some(v) = lower.strip_prefix("content-length:") {
                    if let Ok(n) = v.trim().parse::<u64>() {
                        return n;
                    }
                }
            }
            0
        }
        Err(_) => 0,
    }
}

/// 用 curl.exe 下载文件（断点续传 -C -，失败自动重试），进度回调 (已下载, 总大小)
fn download_with_curl(
    url: &str,
    dest: &std::path::Path,
    fallback_total: u64,
    progress: &mut dyn FnMut(u64, u64),
) -> Result<(), String> {
    if let Some(parent) = dest.parent() {
        std::fs::create_dir_all(parent).map_err(|e| format!("创建下载目录失败: {}", e))?;
    }
    let total = probe_size_with_curl(url).max(fallback_total);
    let mut child = std::process::Command::new("curl")
        .args(["-L", "-C", "-", "--retry", "5", "--retry-delay", "3", "--connect-timeout", "15", "-o"])
        .arg(dest)
        .arg(url)
        .stdout(std::process::Stdio::null())
        .stderr(std::process::Stdio::null())
        .spawn()
        .map_err(|e| format!("无法启动 curl 下载: {}", e))?;
    // 轮询已下载字节数：既能算百分比，又天然支持断点续传后的进度
    loop {
        match child.try_wait() {
            Ok(Some(status)) => {
                if !status.success() {
                    return Err(format!(
                        "下载失败（curl 退出码 {}），请检查网络后重试",
                        status.code().unwrap_or(-1)
                    ));
                }
                break;
            }
            Ok(None) => {}
            Err(e) => return Err(format!("等待下载进程失败: {}", e)),
        }
        let done = std::fs::metadata(dest).map(|m| m.len()).unwrap_or(0);
        progress(done, total);
        std::thread::sleep(std::time::Duration::from_millis(300));
    }
    let done = std::fs::metadata(dest).map(|m| m.len()).unwrap_or(0);
    progress(done, total);
    if total > 0 && done < total {
        return Err(format!("下载不完整（{} / {} 字节），请重试", done, total));
    }
    Ok(())
}

/// 下载本地引擎 + 模型（在后台线程调用，进度通过 progress 回调推送）
/// progress 参数：(阶段说明, 已下载字节, 总字节)；总字节为 0 表示未知
pub fn download_llm(
    data_dir: &std::path::Path,
    mirror: &str,
    progress: &mut dyn FnMut(&str, u64, u64),
) -> Result<String, String> {
    let dir = llm_dir(data_dir);
    std::fs::create_dir_all(&dir).map_err(|e| format!("创建目录失败: {}", e))?;

    // 1. 引擎 llamafile.exe（约 40MB）：已存在且大于 30MB 视为完整
    let engine_path = dir.join(LLM_ENGINE_FILE);
    let engine_ok = std::fs::metadata(&engine_path)
        .map(|m| m.len() > 30_000_000)
        .unwrap_or(false);
    if !engine_ok {
        progress("正在下载本地引擎 llamafile.exe（约 40MB，来自 GitHub）...", 0, 0);
        download_with_curl(LLM_ENGINE_URL, &engine_path, 0, &mut |done, total| {
            progress("", done, total);
        })?;
        // 校验：Windows 可执行文件必须是以 MZ 开头，防止下载到错误页面
        let head = std::fs::read(&engine_path).map_err(|e| format!("读取引擎文件失败: {}", e))?;
        if head.len() < 2 || head[0] != b'M' || head[1] != b'Z' {
            return Err("引擎文件校验失败（可能下载不完整或被拦截），请重试".into());
        }
    }

    // 2. 模型 GGUF（约 1.1GB）：支持断点续传与镜像；只有"完整"才跳过，
    //    半截文件会走 curl -C - 从断点续传。镜像自动切换：用户填的镜像 →
    //    hf-mirror.com → 官方 huggingface.co（一个断了自动换下一个，断点仍保留）
    let model_path = dir.join(LLM_MODEL_FILE);
    let model_ok = std::fs::metadata(&model_path)
        .map(|m| m.len() >= LLM_MODEL_KNOWN_SIZE)
        .unwrap_or(false);
    if !model_ok {
        progress(
            &format!("正在下载模型 {}（约 1.1GB，支持断点续传，请耐心等待）...", LLM_MODEL_FILE),
            0,
            0,
        );
        // 候选镜像列表（去重）：用户显式指定的 > hf-mirror > 官方
        let mut candidates: Vec<String> = Vec::new();
        let m = mirror.trim();
        let mut push_unique = |url: String, list: &mut Vec<String>| {
            if !list.iter().any(|u| *u == url) {
                list.push(url);
            }
        };
        if !m.is_empty() {
            push_unique(model_download_url(m), &mut candidates);
        }
        push_unique(model_download_url("https://hf-mirror.com"), &mut candidates);
        push_unique(model_download_url(""), &mut candidates);
        let mut last_err = String::from("未知错误");
        let mut ok = false;
        for url in &candidates {
            progress(&format!("正在从 {} 下载模型（断点续传）...", url), 0, 0);
            match download_with_curl(url, &model_path, LLM_MODEL_KNOWN_SIZE, &mut |done, total| {
                progress("", done, total);
            }) {
                Ok(()) => {
                    ok = true;
                    break;
                }
                Err(e) => {
                    last_err = e;
                    progress(&format!("镜像下载中断，正在尝试下一个镜像..."), 0, 0);
                }
            }
        }
        if !ok {
            return Err(format!("模型下载失败（已尝试所有镜像）：{}", last_err));
        }
        // 校验 GGUF 文件头：magic 是 "GGUF"
        let head = std::fs::read(&model_path).map_err(|e| format!("读取模型文件失败: {}", e))?;
        if head.len() < 4 || &head[..4] != b"GGUF" {
            return Err("模型文件校验失败（可能下载不完整或被拦截），请重试或更换镜像".into());
        }
    }

    Ok("下载完成，本地智能解读已就绪".into())
}

/// 确保本地模型服务在跑：端口已探活则直接复用；否则启动 llamafile 子进程
/// 并轮询就绪（模型加载约 10~40 秒）。返回服务端口。
pub fn ensure_server(data_dir: &std::path::Path) -> Result<u16, String> {
    if server_alive() {
        return Ok(LLM_PORT);
    }
    let dir = llm_dir(data_dir);
    let engine = dir.join(LLM_ENGINE_FILE);
    // 当前激活的模型（可能是导入的微调模型）
    let model_name = active_model_name(data_dir);
    let model = dir.join(&model_name);
    if !engine.exists() {
        return Err("本地引擎 llamafile.exe 未下载，请先在上方点击「下载模型」".into());
    }
    let model_size = std::fs::metadata(&model).map(|m| m.len()).unwrap_or(0);
    if model_name == LLM_MODEL_FILE {
        if model_size < LLM_MODEL_KNOWN_SIZE {
            let pct = if LLM_MODEL_KNOWN_SIZE > 0 {
                model_size * 100 / LLM_MODEL_KNOWN_SIZE
            } else {
                0
            };
            return Err(format!(
                "本地模型未下载完整（{} / {}，约 {}%），请先在上方点击「下载模型」或等待下载完成",
                model_size,
                LLM_MODEL_KNOWN_SIZE,
                pct
            ));
        }
    } else if !is_valid_gguf(&model) {
        // 导入的模型坏了：给出明确指引（前端有「恢复默认模型」按钮）
        return Err(format!(
            "当前激活的模型 {} 不是有效的 GGUF 文件，请重新导入，或点击「恢复默认模型」",
            model_name
        ));
    }
    // 日志写到 server.log，便于排查启动失败原因（窗口完全隐藏）
    let log_file = dir.join("server.log");
    let mut log = std::fs::File::create(&log_file).map_err(|e| format!("创建日志文件失败: {}", e))?;
    // 线程数：按逻辑 CPU 数取（4C8T 给 8，2C4T 给 4），别硬编码把低配机器压垮
    let threads = std::thread::available_parallelism()
        .map(|n| n.get().clamp(2, 8))
        .unwrap_or(4);
    let mut cmd = std::process::Command::new(&engine);
    cmd.args(["-m"])
        .arg(&model)
        // 注意：llamafile thin 版就是 llama-server，不认 --nobrowser（实测报 invalid argument），
        // 且它不会自己弹浏览器；日志打到 server.log，窗口用 CREATE_NO_WINDOW 隐藏。
        // -t：显式指定线程数，避免个别机器默认线程数过低导致生成偏慢
        .args(["--host", "127.0.0.1", "--port", "8081", "-c", "4096", "-t", &threads.to_string(), "--log-disable"])
        .stdout(std::process::Stdio::from(log.try_clone().map_err(|e| format!("日志文件错误: {}", e))?))
        .stderr(std::process::Stdio::from(log.try_clone().map_err(|e| format!("日志文件错误: {}", e))?));
    // 声明统一的 child 变量，两个平台分支各自赋值（否则 cfg 块内绑定不对外可见）
    let mut child;
    #[cfg(windows)]
    {
        use std::io::Write;
        // CREATE_NO_WINDOW(0x08000000) 不弹黑窗；CREATE_BREAKAWAY_FROM_JOB(0x01000000)
        // 让子进程跳出父进程所在 Job，才能重新放进"父死子亡"的 Job Object。
        // 若父进程的 Job 不允许 breakaway，CreateProcess 会失败，此时退回普通创建。
        use std::os::windows::process::CommandExt;
        let mut breakaway = cmd.creation_flags(0x08000000 | 0x01000000);
        child = match breakaway.spawn() {
            Ok(c) => Ok(c),
            Err(_) => {
                let _ = writeln!(log, "[job-object] 带 breakaway 创建失败，退回普通创建");
                breakaway = cmd.creation_flags(0x08000000);
                breakaway.spawn()
            }
        }
        .map_err(|e| format!("启动本地模型服务失败: {}", e))?;
        // 放进 Job Object：应用进程结束（含被强制结束）时自动杀掉子进程
        assign_to_job(&mut child, &dir);
    }
    #[cfg(not(windows))]
    {
        child = cmd.spawn().map_err(|e| format!("启动本地模型服务失败: {}", e))?;
    }
    if let Ok(mut guard) = llm_child().lock() {
        *guard = Some(child);
    }
    // 就绪轮询：前 30 秒每 300ms 探一次，之后每 1s 探一次，最长等 180 秒
    let mut waited = 0;
    loop {
        if server_alive() {
            return Ok(LLM_PORT);
        }
        if waited >= 30_000 {
            if waited >= 180_000 {
                break;
            }
            std::thread::sleep(std::time::Duration::from_secs(1));
            waited += 1_000;
        } else {
            std::thread::sleep(std::time::Duration::from_millis(300));
            waited += 300;
        }
    }
    // 启动超时：回收子进程，避免留下僵尸进程占端口/内存
    shutdown_llm();
    let tail = std::fs::read_to_string(&log_file).unwrap_or_default();
    let tail = tail.lines().rev().take(5).collect::<Vec<_>>().join("\n");
    Err(format!(
        "本地模型服务启动超时（模型加载失败？）。最近日志：\n{}",
        if tail.is_empty() { "（无日志）" } else { &tail }
    ))
}

/// 导入微调模型（V4 闭环入口）：把训练好的 GGUF 复制进 llm 目录并设为当前激活模型。
/// 校验：.gguf 后缀 / 大小 ≥ 1MB / 头 4 字节是 "GGUF" 魔数；复制为 finetuned-<时间戳>.gguf。
/// 若本地服务在跑：先停旧模型，再自动重启加载新模型（即时生效）。
pub fn import_llm_model(data_dir: &std::path::Path, source: &std::path::Path) -> Result<LlmStatus, String> {
    let file_name = stage_imported_model(data_dir, source)?;
    // 服务在跑就重启加载新模型；没在跑的话下次解读会自动启动新模型
    if server_alive() {
        shutdown_llm();
        ensure_server(data_dir)?;
    }
    Ok(llm_status(data_dir))
}

/// 复制 + 校验 + 切换激活模型（不含服务重启；单元测试只测这一半，避免依赖真实 llamafile 服务）
pub fn stage_imported_model(data_dir: &std::path::Path, source: &std::path::Path) -> Result<String, String> {
    let meta = std::fs::metadata(source).map_err(|e| format!("无法读取导入文件: {}", e))?;
    if !meta.is_file() {
        return Err("请选择 .gguf 模型文件（而不是文件夹）".into());
    }
    if meta.len() < 1_000_000 {
        return Err(format!("文件过小（{} 字节），不像完整的 GGUF 模型", meta.len()));
    }
    let is_gguf_ext = source
        .extension()
        .map(|e| e.to_string_lossy().to_lowercase() == "gguf")
        .unwrap_or(false);
    if !is_gguf_ext {
        return Err("请选择 .gguf 结尾的模型文件（LLaMA-Factory / llama.cpp 导出的是这个格式）".into());
    }
    if !is_valid_gguf(source) {
        return Err("文件头不是 GGUF 魔数，可能不是有效的模型文件".into());
    }
    let dir = llm_dir(data_dir);
    std::fs::create_dir_all(&dir).map_err(|e| format!("创建模型目录失败: {}", e))?;
    // 目标文件名带时间戳：同一分钟重复导入会追加序号，避免覆盖
    let stamp = chrono::Local::now().format("%Y%m%d-%H%M%S").to_string();
    let mut dest = dir.join(format!("finetuned-{}.gguf", stamp));
    let mut n = 1;
    while dest.exists() {
        n += 1;
        dest = dir.join(format!("finetuned-{}-{}.gguf", stamp, n));
    }
    std::fs::copy(source, &dest).map_err(|e| format!("复制模型文件失败（磁盘空间不足？）: {}", e))?;
    // 复制后校验：大小一致 + 头仍是 GGUF；失败就删掉残件
    let copied_size = std::fs::metadata(&dest).map(|m| m.len()).unwrap_or(0);
    if copied_size != meta.len() || !is_valid_gguf(&dest) {
        let _ = std::fs::remove_file(&dest);
        return Err("复制后的模型校验失败，请重试".into());
    }
    let file_name = dest
        .file_name()
        .map(|s| s.to_string_lossy().to_string())
        .ok_or_else(|| "生成模型文件名失败".to_string())?;
    set_active_model_name(data_dir, &file_name)?;
    Ok(file_name)
}

/// 恢复默认模型：切回下载的 Qwen2.5-1.5B，并让服务重新加载（如果正在运行）
pub fn reset_llm_model(data_dir: &std::path::Path) -> Result<LlmStatus, String> {
    set_active_model_name(data_dir, LLM_MODEL_FILE)?;
    if server_alive() {
        shutdown_llm();
        ensure_server(data_dir)?;
    }
    Ok(llm_status(data_dir))
}

/// 停止本地模型服务（应用退出时调用；也用于启动超时后的清理）
pub fn shutdown_llm() {
    if let Some(m) = LLM_CHILD.get() {
        if let Ok(mut guard) = m.lock() {
            if let Some(mut child) = guard.take() {
                let _ = child.kill();
                let _ = child.wait();
            }
        }
    }
}

/// 调用本地模型补全接口（OpenAI 兼容 /v1/chat/completions，单轮版）
fn chat_completion(port: u16, prompt: &str) -> Result<String, String> {
    chat_completion_messages(port, &[("user".to_string(), prompt.to_string())])
}

/// 多轮版（V3 7.6 追问用）：messages 为 (role, content) 列表，直接映射 OpenAI messages。
/// 本地模型服务（llamafile / llama-server）原生支持多轮 messages，无需额外处理。
fn chat_completion_messages(port: u16, messages: &[(String, String)]) -> Result<String, String> {
    let msgs: Vec<serde_json::Value> = messages
        .iter()
        .map(|(role, content)| serde_json::json!({ "role": role, "content": content }))
        .collect();
    let body = serde_json::json!({
        "model": "local",
        "messages": msgs,
        "temperature": 0.3,
        "max_tokens": 700,
        "stream": false,
    });
    let resp = ureq::post(&format!("http://127.0.0.1:{}/v1/chat/completions", port))
        .set("Content-Type", "application/json")
        .timeout(std::time::Duration::from_secs(600))
        .send_string(&body.to_string())
        .map_err(|e| format!("调用本地模型失败: {}", e))?;
    let text = resp
        .into_string()
        .map_err(|e| format!("读取本地模型响应失败: {}", e))?;
    let v: serde_json::Value =
        serde_json::from_str(&text).map_err(|e| format!("本地模型响应解析失败: {}", e))?;
    v["choices"][0]["message"]["content"]
        .as_str()
        .map(|s| s.trim().to_string())
        .ok_or_else(|| "本地模型没有返回内容".to_string())
}

/// 把知识库检索到的字段信息拼成给本地模型的财务解读提示词
fn build_interpret_prompt(question: &str, matches: &[KbMatch]) -> String {
    let mut lines = Vec::new();
    for (i, m) in matches.iter().enumerate() {
        let samples = m.samples.iter().take(5).cloned().collect::<Vec<_>>().join("、");
        lines.push(format!(
            "{}. 文件「{}」｜表「{}」｜列「{}」｜类型：{}｜样例：{}｜有效行 {} / {}｜时间：{}｜相关度：{}",
            i + 1,
            m.file,
            m.sheet,
            m.column,
            m.value_type,
            if samples.is_empty() { "—" } else { &samples },
            m.filled_rows,
            m.total_rows,
            if m.time_hint.is_empty() { "—" } else { &m.time_hint },
            (m.score * 100.0).round() / 100.0,
        ));
    }
    format!(
        "你是医院财务分析助手，擅长从 Excel 字段中找出指标间的关系，并用大白话解释给财务人员听。\n\n\
        用户的问题：{}\n\n\
        以下是从本地知识库检索到的、与问题可能相关的字段信息（文件｜表｜列｜类型｜样例｜有效行｜时间｜相关度）：\n{}\n\n\
        请用通俗易懂的中文回答用户的问题，要求：\n\
        1. 结合上述字段，指出哪些数据可能相关、能说明什么；\n\
        2. 如果信息不足以回答，明确说出还缺什么数据，并给出下一步建议（例如新增哪些统计列、对比哪些文件）；\n\
        3. 不要编造字段里没有的数值；\n\
        4. 回答控制在 300 字以内，先给结论、再用要点展开，不要复述字段清单。",
        question,
        lines.join("\n")
    )
}

/// 组装多轮对话消息（V3 7.6 追问）：
/// system 设定人设 → 最近最多 3 轮问答（每条 user/assistant 一对）→ 当前问题（带字段清单）。
/// 历史轮次只带纯问答（不带字段清单，避免上下文爆炸）；只有当前轮才附加检索结果。
fn build_interpret_messages(
    question: &str,
    matches: &[KbMatch],
    history: &[(String, String)],
) -> Vec<(String, String)> {
    let mut msgs: Vec<(String, String)> = Vec::new();
    msgs.push((
        "system".to_string(),
        "你是医院财务分析助手，擅长从 Excel 字段中找出指标间的关系，并用大白话解释给财务人员听。\
         回答要通俗、先给结论再用要点展开、不要编造数值；如果用户追问，结合上一轮回答继续。"
            .to_string(),
    ));
    // 最近 3 轮（3 对 = 6 条消息）历史，保持时间顺序（注意这里迭代的是"问答对"）
    let recent: Vec<&(String, String)> = history.iter().rev().take(3).collect();
    for (q, a) in recent.iter().rev() {
        msgs.push(("user".to_string(), q.clone()));
        msgs.push(("assistant".to_string(), a.clone()));
    }
    // 当前轮：带上知识库检索到的字段清单
    msgs.push(("user".to_string(), build_interpret_prompt(question, matches)));
    msgs
}

/// 智能解读主流程：确保服务 → 知识库召回 top-N 字段 → 本地模型生成财务解读。
/// use_semantic=true 时走与 kb_query 完全一致的语义召回（m3/普通稠密 + 可选精排）。
/// history：(问题, 回答) 历史轮次（V3 7.6 多轮追问），build_interpret_messages 只带最近 3 轮，
/// 历史轮次不带字段清单，避免上下文爆炸；无历史时退化为单轮问答。
pub fn interpret(
    db_path: &str,
    data_dir: &std::path::Path,
    question: &str,
    history: &[(String, String)],
    limit: usize,
    use_semantic: bool,
    use_rerank: bool,
    progress: &mut dyn FnMut(&str, u64, u64),
) -> Result<String, String> {
    // 0. 确保本地模型服务已启动（首次启动要加载 1.5B 模型，约 10~40 秒）
    progress("正在启动本地模型服务（首次需加载约 1.1GB 模型，请耐心等待）...", 0, 0);
    let port = ensure_server(data_dir)?;
    let cache_dir = data_dir.join("knowledge").join("models");
    let question = question.trim();
    if question.is_empty() {
        return Err("请输入你想分析的问题".into());
    }

    // 1. 知识库召回（复用与 kb_query 完全相同的模型单例与召回路径）
    let matches = if use_semantic && vector_count(db_path)? > 0 {
        // 重排模型懒加载（与 kb_query 一致：共享全局单例，避免重复下载）
        let mut rr_guard = if use_rerank {
            let mut g = kb_reranker()
                .lock()
                .map_err(|e| format!("重排模型锁失败: {}", e))?;
            if g.is_none() {
                let model_name = kb_reranker_model_name().unwrap_or_else(|| "base".into());
                progress(
                    &format!(
                        "正在加载重排模型 {}（首次使用需下载约 {}）...",
                        model_name,
                        reranker_size_hint(&model_name)
                    ),
                    0,
                    0,
                );
                *g = Some(load_reranker_model(&cache_dir, &model_name, "")?);
            }
            Some(g)
        } else {
            None
        };
        let rr = rr_guard.as_mut().map(|g| g.as_mut().unwrap());
        // 上次向量化用的是 BGE-M3 → 走三路 RRF 查询
        if kb_vector_model(db_path).as_deref() == Some("m3") {
            let mut guard = kb_m3()
                .lock()
                .map_err(|e| format!("BGE-M3 模型锁失败: {}", e))?;
            if guard.is_none() {
                progress("正在加载 BGE-M3 模型（首次使用需下载约 2GB，请耐心等待）...", 0, 0);
                *guard = Some(load_m3_model(&cache_dir, "")?);
            }
            query_semantic_m3(db_path, question, limit, guard.as_mut().unwrap(), rr)?
        } else {
            let model_name = kb_vector_model(db_path).unwrap_or_else(|| "small".into());
            let mut guard = kb_model()
                .lock()
                .map_err(|e| format!("模型锁失败: {}", e))?;
            if guard.is_none() {
                progress(
                    &format!("正在加载语义模型 {}（首次使用需下载，请耐心等待）...", model_name),
                    0,
                    0,
                );
                *guard = Some(load_embedding_model(&cache_dir, &model_name, "")?);
            }
            query_semantic(db_path, question, limit, guard.as_mut().unwrap(), rr)?
        }
    } else {
        // 没有向量：退回纯关键字查询
        query(db_path, question, limit)?
    };

    if matches.is_empty() {
        return Err(
            "知识库里没有找到与问题相关的字段。请先在左侧「知识库」里学习相关目录，并生成语义向量索引"
                .into(),
        );
    }

    // 2. 拼多轮消息（历史对话 + 只取 top-N 字段，控制上下文长度）
    let top = &matches[..limit.min(matches.len())];
    let messages = build_interpret_messages(question, top, history);

    // 3. 本地模型生成解读（system + 最近对话 + 当前问题）
    progress("本地模型正在思考并生成解读...", 0, 0);
    chat_completion_messages(port, &messages)
}

/// V3 建议模式解读：把「建议模式」算好的精确分析结果（JSON）交给本地小模型，
/// 生成"下一步怎么办"的大白话建议。数字全部来自软件精确计算，模型只负责翻译与排序建议。
pub fn interpret_recommendations(
    data_dir: &std::path::Path,
    question: &str,
    result_json: &str,
    progress: &mut dyn FnMut(&str, u64, u64),
) -> Result<String, String> {
    progress("正在启动本地模型服务（首次加载约 1.1GB 模型，请耐心等待）...", 0, 0);
    let port = ensure_server(data_dir)?;
    let question = question.trim();
    let question_part = if question.is_empty() {
        "请全面分析".to_string()
    } else {
        format!("用户额外关注：{}", question)
    };
    let prompt = format!(
        "你是医院财务分析大师。用户想提升指标「{}」。\n\n\
         以下是软件用本地 Excel 数据精确计算出的分析结果（JSON，数字都是真实计算值，不是模型推算的）：\n{}\n\n\
         请用大白话给医院财务人员讲解，要求：\n\
         1. 先概括该指标现在的状况（合计、均值、有效数据量、空值情况）；\n\
         2. 指出与它关系最强的字段：方向（正相关/负相关）、强度、说明什么业务含义；\n\
         3. 按分类看哪些类别贡献最大、哪些在拖后腿；\n\
         4. 给出 3~5 条可执行的提升建议，尽量落到「查哪个表、看哪个字段、怎么操作」；\n\
         5. 不要编造 JSON 里没有的数字；回答控制在 400 字以内，先给结论、再用要点展开。\n\n\
         {}",
        extract_target_from_result(&result_json),
        result_json,
        question_part
    );
    progress("本地模型正在生成提升建议...", 0, 0);
    chat_completion(port, &prompt)
}

/// 从建议结果 JSON 里取出"目标指标"名称（提示词第一句要用）
fn extract_target_from_result(result_json: &str) -> String {
    serde_json::from_str::<serde_json::Value>(result_json)
        .ok()
        .and_then(|v| v.get("target").and_then(|t| t.as_str()).map(|s| s.to_string()))
        .filter(|s| !s.is_empty())
        .unwrap_or_else(|| "目标指标".to_string())
}

// ============================================================
// 知识库 V3 7.3：用户反馈语料（供 V4 微调）
// ============================================================
// 目标：把「用户提问 + 用户满意的 AI 解读答案」沉淀成本地语料库，
//       为 V4 的微调/继续预训练准备真实的医院财务 Q&A 数据。
// 方案：AppData/knowledge/feedback/feedback.jsonl —— 每行一条 JSON，
//       {ts, source, question, answer, rating}。纯文本追加写，
//       量级几十 KB~几 MB，无需引入 SQLite；文件用 UTF-8。
// 设计取舍：
//   - 只记录用户点了「👍」的（rating=1）作为正样本；「👎」（rating=0）
//     也保留，微调时可按 rating 过滤：👍 做正样本、👎 做负样本。
//   - answer 是模型原文，question 是用户输入；source 区分来源
//     （kb=知识库智能解读 / rec=建议模式 AI 解读），方便分域微调。
//   - 隐私安全：只记录问题与答案文本，绝不记录文件路径、患者姓名
//     等任何原始数据。

/// 反馈语料目录：AppData/knowledge/feedback/
pub fn feedback_dir(data_dir: &std::path::Path) -> std::path::PathBuf {
    data_dir.join("knowledge").join("feedback")
}

/// 反馈语料统计（前端状态展示用，V3 7.4 扩展了赞/踩/来源分布）
#[derive(Debug, Serialize, Clone)]
pub struct FeedbackStats {
    pub count: usize, // 已收集的反馈总条数
    pub bytes: u64,   // 语料文件大小（字节）
    pub up: usize,    // 满意（👍，rating=1）条数 —— V4 SFT 正样本
    pub down: usize,  // 不满意（👎，rating=0）条数 —— V4 DPO 负样本
    pub kb: usize,    // 来源：知识库智能解读
    pub rec: usize,   // 来源：建议模式 AI 解读
}

/// 把前端传来的扁平消息列表 [{role, content}, ...] 成对还原成 [(用户问题, 助手回答)]。
/// 只保留"用户问题后紧跟助手回答"的完整轮次；末尾没有回答的问题（当前轮）自动丢弃；
/// 最多保留最近 3 轮，防止上下文过长。供 llm_interpret / feedback_log 共用（V3 7.6）。
pub fn parse_history_pairs(history: Vec<serde_json::Value>) -> Vec<(String, String)> {
    let mut pairs: Vec<(String, String)> = Vec::new();
    let mut i = 0;
    while i + 1 < history.len() {
        let is_user = history[i].get("role").and_then(|r| r.as_str()) == Some("user");
        let is_assistant = history[i + 1].get("role").and_then(|r| r.as_str()) == Some("assistant");
        if is_user && is_assistant {
            if let (Some(q), Some(a)) = (
                history[i].get("content").and_then(|c| c.as_str()),
                history[i + 1].get("content").and_then(|c| c.as_str()),
            ) {
                if !q.trim().is_empty() && !a.trim().is_empty() {
                    pairs.push((q.trim().to_string(), a.trim().to_string()));
                }
            }
            i += 2;
        } else {
            i += 1;
        }
    }
    if pairs.len() > 3 {
        pairs.drain(..pairs.len() - 3);
    }
    pairs
}

/// 追加一条反馈到语料库。
/// rating：1=满意（👍），0=不满意（👎）。
/// 返回当前累计条数提示语（前端直接展示）。
pub fn log_feedback(
    data_dir: &std::path::Path,
    source: &str,
    question: &str,
    answer: &str,
    rating: u8,
    history: &[(String, String)],
) -> Result<String, String> {
    // 空问题/空答案不记录，避免语料里混进无意义行
    if question.trim().is_empty() || answer.trim().is_empty() {
        return Err("问题或答案为空，不记录反馈".into());
    }
    let dir = feedback_dir(data_dir);
    std::fs::create_dir_all(&dir).map_err(|e| format!("无法创建反馈目录: {}", e))?;
    // 时间戳：本地时间 ISO8601（微调时可按时间排序/去重）
    let ts = chrono::Local::now().format("%Y-%m-%dT%H:%M:%S%:z").to_string();
    let mut rec = serde_json::json!({
        "ts": ts,
        "source": source,
        "question": question.trim(),
        "answer": answer.trim(),
        "rating": rating,
    });
    // 多轮追问时带上上一轮对话（[[q,a],...]，最多 3 轮），供 sharegpt 多轮微调导出；
    // 空历史不写该字段，保持与老语料格式兼容
    if !history.is_empty() {
        let turns: Vec<serde_json::Value> = history
            .iter()
            .take(6)
            .map(|(q, a)| serde_json::json!([q, a]))
            .collect();
        rec["conversation"] = serde_json::Value::Array(turns);
    }
    let mut line = serde_json::to_string(&rec).map_err(|e| format!("反馈序列化失败: {}", e))?;
    line.push('\n');
    let file = dir.join("feedback.jsonl");
    // 追加写：OpenOptions append（不 truncate，多标签页同时点反馈也不会互相覆盖）
    use std::io::Write;
    let mut f = std::fs::OpenOptions::new()
        .create(true)
        .append(true)
        .open(&file)
        .map_err(|e| format!("无法打开反馈语料文件: {}", e))?;
    f.write_all(line.as_bytes())
        .map_err(|e| format!("写入反馈失败: {}", e))?;
    // 返回当前累计条数，前端提示「第 N 条反馈已保存到本地语料库」
    feedback_stats(data_dir)
        .map(|s| format!("第 {} 条反馈已保存到本地语料库", s.count))
}

/// 反馈语料统计：条数 + 文件大小 + 赞/踩/来源分布
pub fn feedback_stats(data_dir: &std::path::Path) -> Result<FeedbackStats, String> {
    let file = feedback_dir(data_dir).join("feedback.jsonl");
    let bytes = match std::fs::metadata(&file) {
        Ok(m) => m.len(),
        Err(_) => 0,
    };
    // 逐行解析统计：总数 + 赞（rating=1）/踩（rating=0）+ 来源分布（kb/rec）。
    // 不把整个语料载入内存做复杂操作，避免随使用量增长拖慢 UI。
    let mut count = 0usize;
    let mut up = 0usize;
    let mut down = 0usize;
    let mut kb = 0usize;
    let mut rec = 0usize;
    if bytes > 0 {
        let content = std::fs::read_to_string(&file).unwrap_or_default();
        for line in content.lines() {
            let line = line.trim();
            if line.is_empty() {
                continue;
            }
            count += 1;
            // 单行解析失败只跳过分布统计，不整体报错（语料可能有历史脏行）
            if let Ok(v) = serde_json::from_str::<serde_json::Value>(line) {
                if v.get("rating").and_then(|r| r.as_u64()) == Some(1) {
                    up += 1;
                } else {
                    down += 1;
                }
                match v.get("source").and_then(|s| s.as_str()) {
                    Some("kb") => kb += 1,
                    Some("rec") => rec += 1,
                    _ => {}
                }
            }
        }
    }
    Ok(FeedbackStats {
        count,
        bytes,
        up,
        down,
        kb,
        rec,
    })
}

// ============================================================
// 知识库 V3 7.4：语料反哺——把反馈语料导出成微调数据（V4 准备）
// ============================================================
// 目标：用户用得越多，本地小模型越懂这家医院的财务口径。
// 两条导出链路（LLaMA-Factory 格式，见 DOCS.md 附录C 5.6）：
//   1) SFT：rating=1 的满意反馈 → alpaca 格式 [{instruction, input, output}]
//   2) DPO：同一问题同时有👍和👎 → {instruction, input, chosen, rejected}
// 导出的 JSON 放用户自选目录，文件名带时间戳，避免覆盖。

/// 导出 SFT 微调语料（alpaca 格式）：把 rating=1 的满意反馈转成
/// LLaMA-Factory 可直接消费的 JSON 数组，写入 out_dir/feedback_alpaca_<时间戳>.json。
/// 返回给前端展示的摘要（条数 + 文件路径）。
pub fn feedback_export_alpaca(
    data_dir: &std::path::Path,
    out_dir: &std::path::Path,
) -> Result<String, String> {
    let file = feedback_dir(data_dir).join("feedback.jsonl");
    let content = match std::fs::read_to_string(&file) {
        Ok(c) => c,
        Err(_) => return Err("还没有收集到任何反馈语料（先对 AI 解读点👍/👎再导出）".into()),
    };
    // 只取 rating=1 的满意答案作为 SFT 正样本；空问题/空答案跳过
    let mut samples: Vec<serde_json::Value> = Vec::new();
    for line in content.lines() {
        let line = line.trim();
        if line.is_empty() {
            continue;
        }
        let Ok(v) = serde_json::from_str::<serde_json::Value>(line) else {
            continue;
        };
        if v.get("rating").and_then(|r| r.as_u64()) != Some(1) {
            continue;
        }
        let Some(question) = v.get("question").and_then(|q| q.as_str()) else {
            continue;
        };
        let Some(answer) = v.get("answer").and_then(|a| a.as_str()) else {
            continue;
        };
        if question.trim().is_empty() || answer.trim().is_empty() {
            continue;
        }
        // alpaca 单轮格式：instruction=问题、input=可空（无上文）、output=满意答案
        samples.push(serde_json::json!({
            "instruction": question.trim(),
            "input": "",
            "output": answer.trim(),
        }));
    }
    if samples.is_empty() {
        return Err("没有可导出的满意反馈（👍）——请先对 AI 解读点👍，语料攒够后再导出".into());
    }
    std::fs::create_dir_all(out_dir).map_err(|e| format!("无法创建导出目录: {}", e))?;
    let ts = chrono::Local::now().format("%Y%m%d_%H%M%S").to_string();
    let out_path = out_dir.join(format!("feedback_alpaca_{}.json", ts));
    let json_text =
        serde_json::to_string_pretty(&samples).map_err(|e| format!("语料序列化失败: {}", e))?;
    std::fs::write(&out_path, json_text).map_err(|e| format!("写入导出文件失败: {}", e))?;
    Ok(format!(
        "✅ 已导出 {} 条满意反馈为 alpaca 微调语料（LLaMA-Factory 可直接用）\n{}",
        samples.len(),
        out_path.display()
    ))
}

/// 导出 DPO 偏好对：同一（source, question）下同时存在👍和👎答案时才构成一对
/// {instruction, input, chosen, rejected}。DPO 训练就是让模型更喜欢 chosen、
/// 更不喜欢 rejected——正好对应我们语料里 rating=1 / rating=0。
/// 写入 out_dir/feedback_dpo_<时间戳>.json，返回摘要字符串。
pub fn feedback_export_dpo(
    data_dir: &std::path::Path,
    out_dir: &std::path::Path,
) -> Result<String, String> {
    let file = feedback_dir(data_dir).join("feedback.jsonl");
    let content = match std::fs::read_to_string(&file) {
        Ok(c) => c,
        Err(_) => return Err("还没有收集到任何反馈语料".into()),
    };
    // 按 (source, question) 分组：0=满意答案列表、1=不满意答案列表
    let mut groups: std::collections::HashMap<(String, String), (Vec<String>, Vec<String>)> =
        std::collections::HashMap::new();
    for line in content.lines() {
        let line = line.trim();
        if line.is_empty() {
            continue;
        }
        let Ok(v) = serde_json::from_str::<serde_json::Value>(line) else {
            continue;
        };
        let Some(question) = v.get("question").and_then(|q| q.as_str()).map(|s| s.trim().to_string())
        else {
            continue;
        };
        let Some(answer) = v.get("answer").and_then(|a| a.as_str()).map(|s| s.trim().to_string())
        else {
            continue;
        };
        if question.is_empty() || answer.is_empty() {
            continue;
        }
        let source = v
            .get("source")
            .and_then(|s| s.as_str())
            .unwrap_or("unknown")
            .to_string();
        let entry = groups.entry((source, question)).or_default();
        if v.get("rating").and_then(|r| r.as_u64()) == Some(1) {
            entry.0.push(answer);
        } else {
            entry.1.push(answer);
        }
    }
    let mut pairs: Vec<serde_json::Value> = Vec::new();
    for ((_source, question), (ups, downs)) in &groups {
        if ups.is_empty() || downs.is_empty() {
            continue; // 只有一边评价的不能构成偏好对，跳过
        }
        // 用 min 条配对：ups[i] 当 chosen、downs[i] 当 rejected
        let n = ups.len().min(downs.len());
        for i in 0..n {
            pairs.push(serde_json::json!({
                "instruction": question,
                "input": "",
                "chosen": ups[i],
                "rejected": downs[i],
            }));
        }
    }
    if pairs.is_empty() {
        return Err("还没有同一问题的👍/👎成对反馈——同一个问题至少要各评一次才能组成 DPO 偏好对".into());
    }
    std::fs::create_dir_all(out_dir).map_err(|e| format!("无法创建导出目录: {}", e))?;
    let ts = chrono::Local::now().format("%Y%m%d_%H%M%S").to_string();
    let out_path = out_dir.join(format!("feedback_dpo_{}.json", ts));
    let json_text =
        serde_json::to_string_pretty(&pairs).map_err(|e| format!("语料序列化失败: {}", e))?;
    std::fs::write(&out_path, json_text).map_err(|e| format!("写入导出文件失败: {}", e))?;
    Ok(format!(
        "✅ 已导出 {} 对 DPO 偏好数据（LLaMA-Factory 可用）\n{}",
        pairs.len(),
        out_path.display()
    ))
}

/// 导出多轮对话微调语料（sharegpt 格式，V3 7.6）：
/// 每条满意反馈（rating=1）生成一条多轮对话；带 conversation 字段（追问收集的历史轮次）时
/// 先拼历史再拼当前轮，否则退化为单轮。写入 out_dir/feedback_sharegpt_<时间戳>.json。
/// LLaMA-Factory 登记：{"feedback_sharegpt": {"file_name": "feedback_sharegpt.json", "formatting": "sharegpt"}}
pub fn feedback_export_sharegpt(
    data_dir: &std::path::Path,
    out_dir: &std::path::Path,
) -> Result<String, String> {
    let file = feedback_dir(data_dir).join("feedback.jsonl");
    let content = match std::fs::read_to_string(&file) {
        Ok(c) => c,
        Err(_) => return Err("还没有收集到任何反馈语料（先对 AI 解读点👍/👎再导出）".into()),
    };
    let mut samples: Vec<serde_json::Value> = Vec::new();
    for line in content.lines() {
        let line = line.trim();
        if line.is_empty() {
            continue;
        }
        let Ok(v) = serde_json::from_str::<serde_json::Value>(line) else {
            continue;
        };
        // 只要满意反馈（正样本）做 SFT；不满意反馈留给 DPO 导出
        if v.get("rating").and_then(|r| r.as_u64()) != Some(1) {
            continue;
        }
        let Some(question) = v.get("question").and_then(|q| q.as_str()) else {
            continue;
        };
        let Some(answer) = v.get("answer").and_then(|a| a.as_str()) else {
            continue;
        };
        if question.trim().is_empty() || answer.trim().is_empty() {
            continue;
        }
        let mut conversations: Vec<serde_json::Value> = Vec::new();
        // 历史轮次（conversation 字段是 [[q,a],[q,a],...]）
        if let Some(arr) = v.get("conversation").and_then(|c| c.as_array()) {
            for turn in arr {
                if let Some(t) = turn.as_array() {
                    if t.len() == 2 {
                        if let (Some(q), Some(a)) = (t[0].as_str(), t[1].as_str()) {
                            if !q.trim().is_empty() && !a.trim().is_empty() {
                                conversations.push(serde_json::json!({"from": "human", "value": q.trim()}));
                                conversations.push(serde_json::json!({"from": "gpt", "value": a.trim()}));
                            }
                        }
                    }
                }
            }
        }
        // 当前这一轮
        conversations.push(serde_json::json!({"from": "human", "value": question.trim()}));
        conversations.push(serde_json::json!({"from": "gpt", "value": answer.trim()}));
        samples.push(serde_json::json!({ "conversations": conversations }));
    }
    if samples.is_empty() {
        return Err("没有可导出的满意反馈（👍）——请先对 AI 解读点👍，语料攒够后再导出".into());
    }
    std::fs::create_dir_all(out_dir).map_err(|e| format!("无法创建导出目录: {}", e))?;
    let ts = chrono::Local::now().format("%Y%m%d_%H%M%S").to_string();
    let out_path = out_dir.join(format!("feedback_sharegpt_{}.json", ts));
    let json_text =
        serde_json::to_string_pretty(&samples).map_err(|e| format!("语料序列化失败: {}", e))?;
    std::fs::write(&out_path, json_text).map_err(|e| format!("写入导出文件失败: {}", e))?;
    Ok(format!(
        "✅ 已导出 {} 条多轮对话为 sharegpt 微调语料（LLaMA-Factory 可直接用）\n{}",
        samples.len(),
        out_path.display()
    ))
}

#[cfg(test)]
mod tests {
    use super::*;

    /// 时间推断：年+月
    #[test]
    fn test_infer_time_year_month() {
        assert_eq!(infer_time_from_name("2026年1月收费.xlsx").as_deref(), Some("2026-01"));
        assert_eq!(infer_time_from_name("202601患者.xlsx").as_deref(), Some("2026-01"));
        assert_eq!(infer_time_from_name("2026-12").as_deref(), Some("2026-12"));
    }

    /// 时间推断：只有月 / 只有年 / 无时间
    #[test]
    fn test_infer_time_partial() {
        assert_eq!(infer_time_from_name("1月份.xlsx").as_deref(), Some("月01"));
        assert_eq!(infer_time_from_name("2026年").as_deref(), Some("2026"));
        assert_eq!(infer_time_from_name("患者汇总").as_deref(), None);
    }

    /// 时间合并：文件年 + 表月 → 年-月
    #[test]
    fn test_combine_time() {
        assert_eq!(
            combine_time(&Some("2026".into()), &Some("月01".into())),
            "2026-01"
        );
        assert_eq!(combine_time(&Some("2026".into()), &None), "2026");
        assert_eq!(combine_time(&None, &Some("月03".into())), "月03");
    }

    /// 值类型启发：流水号列 / 日期 / 非日期
    #[test]
    fn test_value_type_heuristics() {
        assert!(looks_like_id("住院号", 0.9));
        assert!(!looks_like_id("金额", 0.9));
        assert!(looks_like_date("2026/1/15"));
        assert!(looks_like_date("2026年1月"));
        assert!(!looks_like_date("abc123"));
    }

    /// 打分：列名字面命中要高于样例命中
    #[test]
    fn test_score_column_weights() {
        let (s1, _) = score_column("金额", &["金额".into()], "2026年.xlsx", "D:\\2026年.xlsx", "Sheet1", "金额(元)", &[]);
        let (s2, _) = score_column("张三", &["张三".into()], "2026年.xlsx", "D:\\2026年.xlsx", "Sheet1", "姓名", &["张三".into()]);
        assert!(s1 > s2, "列名命中应强于样例命中: {} vs {}", s1, s2);
    }

    /// 学习 + 查询 端到端：用临时目录造一个小 xlsx，学习后能查到列
    #[test]
    fn test_learn_and_query_end_to_end() {
        use rust_xlsxwriter::Workbook;
        // 造一个 xlsx：合并标题行 + 表头 + 两行数据
        let dir = std::env::temp_dir().join("fs_kb_test");
        let _ = std::fs::create_dir_all(&dir);
        let file = dir.join("2026年1月门诊收入.xlsx");
        {
            let mut wb = Workbook::new();
            let ws = wb.add_worksheet();
            ws.set_name("1月份").unwrap();
            let _ = ws.write(0, 0, "门诊收入统计表");
            let _ = ws.write(1, 0, "日期");
            let _ = ws.write(1, 1, "金额(元)");
            let _ = ws.write(1, 2, "病人类别");
            let _ = ws.write(2, 0, "2026/1/1");
            let _ = ws.write(2, 1, 100.5);
            let _ = ws.write(2, 2, "职工");
            let _ = ws.write(3, 0, "2026/1/2");
            let _ = ws.write(3, 1, 200.0);
            let _ = ws.write(3, 2, "居民");
            wb.save(&file).unwrap();
        }
        let db = dir.join("kb.db");
        let db_path = db.to_string_lossy().to_string();
        // 与 lib.rs 一致：盘符统一小写（否则清理逻辑会误删刚学到的记录）
        let root_str = dir.to_string_lossy().to_string();
        let root_lower = {
            let mut cs: Vec<char> = root_str.chars().collect();
            if cs.len() >= 2 && cs[1] == ':' {
                cs[0] = cs[0].to_ascii_lowercase();
            }
            cs.into_iter().collect::<String>()
        };
        let stats = learn(&db_path, &[root_lower.clone()], 0, &mut |_, _, _| {})
            .expect("学习应成功");
        assert_eq!(stats.files_learned, 1);
        assert_eq!(stats.files_failed, 0);

        // 再次学习应全部跳过（增量）
        let stats2 = learn(&db_path, &[root_lower.clone()], 0, &mut |_, _, _| {})
            .expect("重复学习应成功");
        assert_eq!(stats2.files_learned, 0);
        assert_eq!(stats2.files_skipped, 1);

        // 查询"金额"应命中 金额(元) 列
        let hits = query(&db_path, "金额", 10).expect("查询应成功");
        assert!(!hits.is_empty(), "应能查到金额列");
        let hit = &hits[0];
        assert_eq!(hit.column, "金额(元)");
        assert_eq!(hit.time_hint, "2026-01");
        assert_eq!(hit.total_rows, 2);
        assert!(hit.score >= 1.0);

        // 查询"门诊"应命中（同义词）
        let hits2 = query(&db_path, "门诊", 10).expect("查询应成功");
        assert!(!hits2.is_empty(), "同义词查询应命中");

        // 清空
        clear(&db_path).expect("清空应成功");
        let st = status(&db_path).expect("状态应成功");
        assert_eq!(st.file_count, 0);

        let _ = std::fs::remove_dir_all(&dir);
    }

    /// RRF 融合：两路都命中的排最前，单路命中的次之
    #[test]
    fn test_rrf_fuse_rank_order() {
        // 关键字路：0 号列最相关；语义路：1 号列最相关
        let fused = rrf_fuse(&[0, 2], &[1, 0], 60.0);
        assert_eq!(fused[0].0, 0, "两路都命中应排第一");
        assert_eq!(fused[1].0, 1, "单路第一名应排第二");
        assert_eq!(fused[2].0, 2, "单路第二名最后");
        assert!(fused[0].1 > fused[1].1 && fused[1].1 > fused[2].1);
    }

    /// RRF 融合：空输入不崩溃
    #[test]
    fn test_rrf_fuse_empty() {
        let fused = rrf_fuse(&[], &[], 60.0);
        assert!(fused.is_empty());
    }

    /// 向量 BLOB 序列化往返：写入读出必须逐位一致
    #[test]
    fn test_vector_blob_roundtrip() {
        let v = vec![0.1_f32, -2.5, 3.0, 0.0, 1e-3];
        let blob = vector_to_blob(&v);
        let back = blob_to_vector(&blob);
        assert_eq!(back.len(), v.len());
        for (a, b) in v.iter().zip(back.iter()) {
            assert_eq!(a.to_bits(), b.to_bits(), "f32 位级一致");
        }
    }

    /// V3：模型下载地址拼装——留空用官方，带镜像用镜像，末尾斜杠要清理
    #[test]
    fn test_model_download_url() {
        let official = model_download_url("");
        assert!(official.starts_with("https://huggingface.co/Qwen/Qwen2.5-1.5B-Instruct-GGUF/resolve/main/"));
        let mirror = model_download_url(" https://hf-mirror.com/ ");
        assert!(mirror.starts_with("https://hf-mirror.com/Qwen/Qwen2.5-1.5B-Instruct-GGUF/resolve/main/"));
    }

    /// V3：解读提示词必须包含用户问题与字段信息，且不能为空
    #[test]
    fn test_build_interpret_prompt() {
        let m = KbMatch {
            file: "2026年1月门诊收入.xlsx".into(),
            sheet: "1月份".into(),
            column: "金额(元)".into(),
            column_index: 2,
            value_type: "numeric".into(),
            samples: vec!["100.5".into(), "200.0".into()],
            filled_rows: 100,
            total_rows: 120,
            score: 87.5,
            time_hint: "2026-01".into(),
            why: "列名命中".into(),
        };
        let prompt = build_interpret_prompt("为什么这个月营业额下降了？", &[m]);
        assert!(prompt.contains("为什么这个月营业额下降了？"));
        assert!(prompt.contains("金额(元)"));
        assert!(prompt.contains("2026-01"));
        assert!(prompt.contains("87.5"));
    }

    /// 外键级联：文件重学（删除旧记录）后，旧列向量必须被自动清掉
    #[test]
    fn test_relearn_cascades_vectors() {
        use rust_xlsxwriter::Workbook;
        let dir = std::env::temp_dir().join("fs_kb_cascade_test");
        let _ = std::fs::create_dir_all(&dir);
        let file = dir.join("2026年1月门诊收入.xlsx");
        {
            let mut wb = Workbook::new();
            let ws = wb.add_worksheet();
            let _ = ws.write(0, 0, "门诊收入统计表");
            let _ = ws.write(1, 0, "日期");
            let _ = ws.write(1, 1, "金额(元)");
            let _ = ws.write(2, 0, "2026/1/1");
            let _ = ws.write(2, 1, 100.5);
            wb.save(&file).unwrap();
        }
        let db = dir.join("kb.db");
        let db_path = db.to_string_lossy().to_string();
        let root_str = dir.to_string_lossy().to_string();
        let root_lower = {
            let mut cs: Vec<char> = root_str.chars().collect();
            if cs.len() >= 2 && cs[1] == ':' {
                cs[0] = cs[0].to_ascii_lowercase();
            }
            cs.into_iter().collect::<String>()
        };
        learn(&db_path, &[root_lower.clone()], 0, &mut |_, _, _| {}).expect("首次学习应成功");

        // 手动插入一条假向量（模拟"已向量化"状态）
        let conn = open_db(&db_path).unwrap();
        let col_id: i64 = conn
            .query_row("SELECT id FROM kb_columns LIMIT 1", [], |r| r.get(0))
            .unwrap();
        conn.execute(
            "INSERT INTO kb_column_vectors (column_id, dim, vector) VALUES (?1, 4, ?2)",
            params![col_id, vec![1u8, 2, 3, 4]],
        )
        .unwrap();
        drop(conn);
        assert_eq!(vector_count(&db_path).unwrap(), 1);

        // 修改文件内容（多写一行）强制重学：旧记录被删，向量应随外键级联消失
        {
            let mut wb = Workbook::new();
            let ws = wb.add_worksheet();
            let _ = ws.write(0, 0, "门诊收入统计表");
            let _ = ws.write(1, 0, "日期");
            let _ = ws.write(1, 1, "金额(元)");
            let _ = ws.write(2, 0, "2026/1/1");
            let _ = ws.write(2, 1, 100.5);
            let _ = ws.write(3, 0, "2026/1/2");
            let _ = ws.write(3, 1, 200.0);
            wb.save(&file).unwrap();
        }
        let stats = learn(&db_path, &[root_lower], 0, &mut |_, _, _| {}).expect("重学应成功");
        assert_eq!(stats.files_learned, 1, "内容变了应重新学习");
        assert_eq!(vector_count(&db_path).unwrap(), 0, "重学后旧向量应被级联删除");

        let _ = std::fs::remove_dir_all(&dir);
    }

    /// 列文本拼装：包含列名/表名/文件名/类型/样例
    #[test]
    fn test_build_column_text() {
        let t = build_column_text("病种", "1月", "2026年患者检查汇总.xlsx", "text", &["高血压".into(), "糖尿病".into()]);
        assert!(t.contains("病种") && t.contains("1月") && t.contains("患者") && t.contains("高血压"));
    }

    /// sigmoid：0 → 0.5，正分趋近 1，负分趋近 0（重排 logits 的展示映射）
    #[test]
    fn test_sigmoid_bounds() {
        assert!((sigmoid(0.0) - 0.5).abs() < 1e-6);
        assert!(sigmoid(10.0) > 0.999);
        assert!(sigmoid(-10.0) < 0.001);
    }

    /// 精排顺序：重排分数降序 + 只取 limit 个 + 映射回真实列下标
    #[test]
    fn test_final_order_rerank() {
        let candidates = vec![3, 1, 2, 0]; // 粗排顺序：列3,列1,列2,列0
        // 重排结果（候选相对下标, 分数）：候选0号(列3)最低，候选1号(列1)最高
        let rerank = vec![(0, -1.0_f32), (1, 9.0), (2, 3.0), (3, 5.0)];
        let order = final_order(&candidates, Some(&rerank), 2);
        assert_eq!(order, vec![1, 0], "应取 列1(9.0) 和 列3(5.0)");
    }

    /// 无重排时按粗排顺序截取
    #[test]
    fn test_final_order_no_rerank() {
        let candidates = vec![3, 1, 2, 0];
        let order = final_order(&candidates, None, 2);
        assert_eq!(order, vec![3, 1]);
    }

    /// 扩展模型注册表：int8/fp16 变体必须命中仓库与 ONNX 路径，普通模型不命中
    #[test]
    fn test_custom_reranker_registry() {
        assert!(is_custom_reranker_model("base-int8"));
        assert!(is_custom_reranker_model("base-fp16"));
        assert!(is_custom_reranker_model("v2m3-int8"));
        assert!(!is_custom_reranker_model("base"));
        assert!(!is_custom_reranker_model("v2m3"));
        assert!(!is_custom_reranker_model("不存在"));

        let (repo, file) = custom_reranker_info("base-int8").expect("base-int8 应在注册表中");
        assert_eq!(repo, "Xenova/bge-reranker-base");
        assert_eq!(file, "onnx/model_quantized.onnx");
        let (repo2, file2) = custom_reranker_info("base-fp16").expect("base-fp16 应在注册表中");
        assert_eq!(repo2, "Xenova/bge-reranker-base");
        assert_eq!(file2, "onnx/model_fp16.onnx");
        let (repo3, file3) = custom_reranker_info("v2m3-int8").expect("v2m3-int8 应在注册表中");
        assert_eq!(repo3, "tss-deposium/bge-reranker-v2-m3-onnx-int8");
        assert_eq!(file3, "model_quantized.onnx");
        assert!(custom_reranker_info("base").is_none());
    }

    /// 稀疏向量 JSON 往返：写入读出必须一致（V2.3 BGE-M3 入库格式）
    #[test]
    fn test_sparse_json_roundtrip() {
        let s = fastembed::SparseEmbedding {
            indices: vec![3, 7, 100],
            values: vec![0.5, -1.25, 2.0],
        };
        let json = sparse_to_json(&s);
        let back = json_to_sparse(&json).expect("应能解析");
        assert_eq!(back.indices, s.indices);
        assert_eq!(back.values.len(), s.values.len());
        for (a, b) in s.values.iter().zip(back.values.iter()) {
            assert!((a - b).abs() < 1e-6);
        }
        assert!(json_to_sparse("不是JSON").is_none());
        assert!(json_to_sparse("{\"indices\":[1]}").is_none());
    }

    /// 稀疏余弦：相同向量 → 1.0；无交集 → 0；部分交集按点积累积
    #[test]
    fn test_sparse_cosine() {
        let a = fastembed::SparseEmbedding { indices: vec![1, 2], values: vec![1.0, 1.0] };
        assert!((sparse_cosine(&a, &a) - 1.0).abs() < 1e-6, "相同向量余弦应为 1");
        let b = fastembed::SparseEmbedding { indices: vec![5, 6], values: vec![1.0, 1.0] };
        assert_eq!(sparse_cosine(&a, &b), 0.0, "无交集应为 0");
        let c = fastembed::SparseEmbedding { indices: vec![1, 2, 3], values: vec![1.0, 1.0, 1.0] };
        let cos = sparse_cosine(&a, &c);
        assert!((cos - (2.0_f32 / (2.0_f32.sqrt() * 3.0_f32.sqrt()))).abs() < 1e-5, "交集 2/3 权重");
        let empty = fastembed::SparseEmbedding { indices: vec![], values: vec![] };
        assert_eq!(sparse_cosine(&empty, &a), 0.0, "空向量应为 0");
    }

    /// 三路 RRF：三路排名各自贡献 1/(k+rank)，与两路 RRF 行为一致
    #[test]
    fn test_rrf_fuse3() {
        // 一路为空时等价于两路
        let a = vec![2, 0, 1];
        let b = vec![1, 2, 0];
        let two = rrf_fuse(&a, &b, 60.0);
        let three = rrf_fuse3(&a, &b, &[], 60.0);
        assert_eq!(two.len(), three.len());
        for ((i1, s1), (i2, s2)) in two.iter().zip(three.iter()) {
            assert_eq!(i1, i2);
            assert!((s1 - s2).abs() < 1e-9);
        }
        // 第三路给某元素加分：元素 0 在 c 里排第一应提升
        let c = vec![0];
        let fused = rrf_fuse3(&a, &b, &c, 60.0);
        let score0 = fused.iter().find(|(i, _)| *i == 0).map(|(_, s)| *s).unwrap_or(0.0);
        let score1 = fused.iter().find(|(i, _)| *i == 1).map(|(_, s)| *s).unwrap_or(0.0);
        assert!(score0 > score1, "第三路加持后 0 应高于 1");
    }

    /// 反馈语料（V3 7.3）：写入→统计→读回，JSONL 每行一条、UTF-8、内容完整
    #[test]
    fn test_feedback_log_and_stats() {
        // 用临时目录模拟 AppData，避免污染真实用户数据
        let dir = std::env::temp_dir().join("fs_feedback_test");
        let _ = std::fs::remove_dir_all(&dir);

        // 初始为空：条数 0、大小 0
        let s0 = feedback_stats(&dir).expect("初始统计应成功");
        assert_eq!(s0.count, 0);
        assert_eq!(s0.bytes, 0);

        // 写两条（来源不同：kb / rec），返回提示语应带累计条数
        let r1 = log_feedback(&dir, "kb", "这个月营业额为什么下降了？", "因为门诊人次下降…", 1, &[])
            .expect("写入第一条应成功");
        assert!(r1.contains("第 1 条反馈"), "提示语应含累计条数: {}", r1);
        let r2 = log_feedback(&dir, "rec", "预算有限先抓哪一类？", "建议优先抓白内障…", 0, &[])
            .expect("写入第二条应成功");
        assert!(r2.contains("第 2 条反馈"), "提示语应含累计条数: {}", r2);

        // 统计：2 条、大小 > 0
        let s = feedback_stats(&dir).expect("统计应成功");
        assert_eq!(s.count, 2);
        assert!(s.bytes > 0);

        // 逐行解析，验证字段完整且与写入一致（微调前要保证语料可解析）
        // 注意：文件在 feedback_dir（knowledge/feedback/）下，别写错路径
        let content =
            std::fs::read_to_string(feedback_dir(&dir).join("feedback.jsonl")).expect("语料文件应存在");
        let lines: Vec<&str> = content.lines().collect();
        assert_eq!(lines.len(), 2, "应为两行 JSONL");
        let v1: serde_json::Value = serde_json::from_str(lines[0]).expect("第一行应为合法 JSON");
        assert_eq!(v1["source"], "kb");
        assert_eq!(v1["question"], "这个月营业额为什么下降了？");
        assert!(v1["answer"].as_str().unwrap().contains("门诊人次"));
        assert_eq!(v1["rating"], 1);
        assert!(v1["ts"].as_str().unwrap().len() >= 19, "时间戳应为 ISO8601");
        let v2: serde_json::Value = serde_json::from_str(lines[1]).expect("第二行应为合法 JSON");
        assert_eq!(v2["source"], "rec");
        assert_eq!(v2["rating"], 0);

        // 空问题/空答案不记录
        assert!(log_feedback(&dir, "kb", "", "答案", 1, &[]).is_err());
        assert!(log_feedback(&dir, "kb", "问题", "  ", 1, &[]).is_err());
        let s_after = feedback_stats(&dir).expect("统计应成功");
        assert_eq!(s_after.count, 2, "空内容不应写入");

        let _ = std::fs::remove_dir_all(&dir);
    }

    /// 语料反哺（V3 7.4）：统计含赞踩/来源分布；导出 alpaca 只含👍；
    /// 导出 DPO 只含"同一问题两评"的偏好对
    #[test]
    fn test_feedback_export_alpaca_and_dpo() {
        let dir = std::env::temp_dir().join("fs_feedback_export_test");
        let out = std::env::temp_dir().join("fs_feedback_export_out");
        let _ = std::fs::remove_dir_all(&dir);
        let _ = std::fs::remove_dir_all(&out);

        // 同一问题两评（一赞一踩）→ 能组 DPO；另一条只有赞 → 只进 SFT
        log_feedback(&dir, "kb", "营业额为什么降了？", "因为门诊人次下降。", 1, &[]).unwrap();
        log_feedback(&dir, "kb", "营业额为什么降了？", "数字口径看错了。", 0, &[]).unwrap();
        log_feedback(&dir, "rec", "先抓哪一类？", "建议优先白内障。", 1, &[]).unwrap();

        // 统计：总数 + 赞踩 + 来源分布
        let s = feedback_stats(&dir).expect("统计应成功");
        assert_eq!(s.count, 3);
        assert_eq!(s.up, 2);
        assert_eq!(s.down, 1);
        assert_eq!(s.kb, 2);
        assert_eq!(s.rec, 1);

        // alpaca 导出：只含 rating=1 的 2 条，字段 instruction/input/output 齐全
        let msg = feedback_export_alpaca(&dir, &out).expect("alpaca 导出应成功");
        assert!(msg.contains("2 条"), "摘要应含条数: {}", msg);
        let alpaca_files: Vec<_> = std::fs::read_dir(&out)
            .expect("导出目录应存在")
            .filter_map(|f| f.ok())
            .filter(|f| f.file_name().to_string_lossy().starts_with("feedback_alpaca_"))
            .collect();
        assert_eq!(alpaca_files.len(), 1, "应生成 1 个 alpaca 文件");
        let content = std::fs::read_to_string(alpaca_files[0].path()).expect("alpaca 文件应可读");
        let arr: Vec<serde_json::Value> = serde_json::from_str(&content).expect("alpaca 应为合法 JSON");
        assert_eq!(arr.len(), 2);
        assert!(arr.iter().all(|x| x["output"].as_str().is_some()));
        assert!(arr.iter().all(|x| x["input"].as_str() == Some("")));
        assert!(arr.iter().any(|x| x["instruction"] == "营业额为什么降了？"));
        assert!(arr.iter().any(|x| x["instruction"] == "先抓哪一类？"));

        // DPO 导出：只有"营业额为什么降了？"有正反对 → 1 对，chosen=👍答案、rejected=👎答案
        let msg2 = feedback_export_dpo(&dir, &out).expect("DPO 导出应成功");
        assert!(msg2.contains("1 对"), "摘要应含对数: {}", msg2);
        let dpo_files: Vec<_> = std::fs::read_dir(&out)
            .expect("导出目录应存在")
            .filter_map(|f| f.ok())
            .filter(|f| f.file_name().to_string_lossy().starts_with("feedback_dpo_"))
            .collect();
        assert_eq!(dpo_files.len(), 1, "应生成 1 个 DPO 文件");
        let content2 = std::fs::read_to_string(dpo_files[0].path()).expect("DPO 文件应可读");
        let arr2: Vec<serde_json::Value> = serde_json::from_str(&content2).expect("DPO 应为合法 JSON");
        assert_eq!(arr2.len(), 1);
        assert_eq!(arr2[0]["chosen"], "因为门诊人次下降。");
        assert_eq!(arr2[0]["rejected"], "数字口径看错了。");

        // 清理临时目录
        let _ = std::fs::remove_dir_all(&dir);
        let _ = std::fs::remove_dir_all(&out);
    }

    /// 激活模型配置：无配置回退默认 / 写入后读取 / 指向不存在文件时回退默认
    #[test]
    fn test_active_model_config_roundtrip() {
        let dir = std::env::temp_dir().join("fs_llm_cfg_test");
        let _ = std::fs::remove_dir_all(&dir);
        let llm = dir.join("knowledge").join("llm");
        let _ = std::fs::create_dir_all(&llm);
        // 无配置 → 默认模型
        assert_eq!(active_model_name(&dir), LLM_MODEL_FILE);
        // 写入自定义模型（文件要真实存在才生效）
        std::fs::write(llm.join("finetuned-x.gguf"), b"GGUFabc").unwrap();
        set_active_model_name(&dir, "finetuned-x.gguf").unwrap();
        assert_eq!(active_model_name(&dir), "finetuned-x.gguf");
        // 配置指向不存在的文件 → 回退默认
        set_active_model_name(&dir, "ghost.gguf").unwrap();
        assert_eq!(active_model_name(&dir), LLM_MODEL_FILE);
        let _ = std::fs::remove_dir_all(&dir);
    }

    /// GGUF 魔数校验
    #[test]
    fn test_is_valid_gguf_magic() {
        let dir = std::env::temp_dir().join("fs_llm_magic_test");
        let _ = std::fs::create_dir_all(&dir);
        let good = dir.join("good.gguf");
        std::fs::write(&good, b"GGUF....").unwrap();
        assert!(is_valid_gguf(&good));
        let bad = dir.join("bad.gguf");
        std::fs::write(&bad, b"NOTGGUF").unwrap();
        assert!(!is_valid_gguf(&bad));
        assert!(!is_valid_gguf(&dir.join("missing.gguf")));
        let _ = std::fs::remove_dir_all(&dir);
    }

    /// 导入校验：非 gguf / 太小 / 坏魔数 都要拒绝，不污染 llm 目录；好文件导入成功并切换激活
    #[test]
    fn test_import_llm_model_validation() {
        let dir = std::env::temp_dir().join("fs_llm_import_test");
        let _ = std::fs::remove_dir_all(&dir);
        let _ = std::fs::create_dir_all(&dir);
        // 后缀不是 gguf
        let txt = dir.join("tiny.txt");
        std::fs::write(&txt, "hello").unwrap();
        assert!(stage_imported_model(&dir, &txt).is_err());
        // 够大但魔数不对
        let bad = dir.join("bad.gguf");
        std::fs::write(&bad, "not a model".repeat(200_000)).unwrap();
        assert!(stage_imported_model(&dir, &bad).is_err());
        // 好文件：够大 + GGUF 魔数 → 导入成功并切换激活模型
        let good = dir.join("good.gguf");
        let mut content = b"GGUF".to_vec();
        content.extend(std::iter::repeat(0u8).take(2_000_000));
        std::fs::write(&good, &content).unwrap();
        let name = stage_imported_model(&dir, &good).unwrap();
        assert!(name.starts_with("finetuned-") && name.ends_with(".gguf"));
        assert_eq!(active_model_name(&dir), name);
        // 校验激活模型的 GGUF 检查（llm_status 的 model_complete 分支）
        let st = llm_status(&dir);
        assert!(st.model_is_custom);
        assert_eq!(st.model_file.as_deref(), Some(name.as_str()));
        assert!(st.model_downloaded, "自定义有效 GGUF 应视为已下载");
        let _ = std::fs::remove_dir_all(&dir);
    }

    /// 多轮消息组装：system + 最近 3 轮历史（6 条）+ 当前轮（含字段清单）；更早的历史被截掉
    #[test]
    fn test_build_interpret_messages_history() {
        let m = KbMatch {
            file: "2026年.xlsx".into(),
            sheet: "1月".into(),
            column: "金额".into(),
            column_index: 1,
            value_type: "numeric".into(),
            samples: vec!["100".into()],
            filled_rows: 10,
            total_rows: 10,
            score: 80.0,
            time_hint: "2026-01".into(),
            why: "列名命中".into(),
        };
        let hist = vec![
            ("第一问".to_string(), "第一答".to_string()),
            ("第二问".to_string(), "第二答".to_string()),
            ("第三问".to_string(), "第三答".to_string()),
            ("第四问".to_string(), "第四答".to_string()),
        ];
        let msgs = build_interpret_messages("第五问", &[m], &hist);
        // system + 最近3轮(6条) + 当前1条 = 8
        assert_eq!(msgs.len(), 8, "system+3轮历史+当前");
        assert_eq!(msgs[0].0, "system");
        assert_eq!(msgs[1].0, "user");
        assert_eq!(msgs[1].1, "第二问", "只保留最近 3 轮，第一问被截掉");
        assert!(msgs[7].1.contains("第五问"));
        assert!(msgs[7].1.contains("金额"), "当前轮应带字段清单");
    }

    /// 反馈记录带历史：conversation 字段写入；空历史不写该字段
    #[test]
    fn test_feedback_log_with_conversation() {
        let dir = std::env::temp_dir().join("fs_fb_conv_test");
        let _ = std::fs::remove_dir_all(&dir);
        let hist = vec![("上一问".to_string(), "上一答".to_string())];
        log_feedback(&dir, "kb", "当前问", "当前答", 1, &[]).unwrap();
        log_feedback(&dir, "kb", "当前问2", "当前答2", 1, &hist).unwrap();
        let content =
            std::fs::read_to_string(feedback_dir(&dir).join("feedback.jsonl")).unwrap();
        let lines: Vec<&str> = content.lines().collect();
        assert_eq!(lines.len(), 2);
        let v1: serde_json::Value = serde_json::from_str(lines[0]).unwrap();
        let v2: serde_json::Value = serde_json::from_str(lines[1]).unwrap();
        assert!(v1.get("conversation").is_none(), "无历史不写 conversation");
        assert_eq!(v2["conversation"][0][0], "上一问");
        assert_eq!(v2["conversation"][0][1], "上一答");
        let _ = std::fs::remove_dir_all(&dir);
    }

    /// sharegpt 导出：带 conversation 的多轮 → 拼接历史；单轮 → 退化为 2 条
    #[test]
    fn test_feedback_export_sharegpt() {
        let dir = std::env::temp_dir().join("fs_sharegpt_test");
        let out = dir.join("out");
        let _ = std::fs::remove_dir_all(&dir);
        let hist = vec![("营业额为什么降了？".to_string(), "因为门诊人次下降。".to_string())];
        log_feedback(&dir, "kb", "那住院呢？", "住院也降了。", 1, &hist).unwrap();
        log_feedback(&dir, "kb", "怎么提升？", "先抓门诊。", 1, &[]).unwrap();
        let msg = feedback_export_sharegpt(&dir, &out).unwrap();
        assert!(msg.contains("2 条"), "摘要应含条数: {}", msg);
        let files: Vec<_> = std::fs::read_dir(&out)
            .expect("导出目录应存在")
            .filter_map(|f| f.ok())
            .filter(|f| f.file_name().to_string_lossy().starts_with("feedback_sharegpt_"))
            .collect();
        assert_eq!(files.len(), 1, "应生成 1 个 sharegpt 文件");
        let arr: Vec<serde_json::Value> = serde_json::from_str(
            &std::fs::read_to_string(files[0].path()).expect("sharegpt 文件应可读"),
        )
        .expect("sharegpt 应为合法 JSON");
        assert_eq!(arr.len(), 2);
        let turns = arr[0]["conversations"].as_array().unwrap();
        assert_eq!(turns.len(), 4, "历史 2 条 + 当前 2 条");
        assert_eq!(turns[0]["from"], "human");
        assert_eq!(turns[1]["from"], "gpt");
        assert_eq!(arr[1]["conversations"].as_array().unwrap().len(), 2, "单轮退化为 2 条");
        let _ = std::fs::remove_dir_all(&dir);
    }

    /// 扁平消息列表 → 成对还原：只取完整轮次、丢弃末尾当前问题、最多保留 3 轮
    #[test]
    fn test_parse_history_pairs() {
        let mk = |role: &str, content: &str| {
            serde_json::json!({ "role": role, "content": content })
        };
        // 4 轮完整 + 1 个末尾问题（当前轮，应被丢弃）
        let raw = vec![
            mk("user", "第一问"),
            mk("assistant", "第一答"),
            mk("user", "第二问"),
            mk("assistant", "第二答"),
            mk("user", "第三问"),
            mk("assistant", "第三答"),
            mk("user", "第四问"),
            mk("assistant", "第四答"),
            mk("user", "当前问题"),
        ];
        let pairs = parse_history_pairs(raw);
        assert_eq!(pairs.len(), 3, "只保留最近 3 轮");
        assert_eq!(pairs[0].0, "第二问");
        assert_eq!(pairs[0].1, "第二答");
        assert_eq!(pairs[2].0, "第四问");
        // 空/乱序消息 → 空
        assert!(parse_history_pairs(vec![]).is_empty());
        assert!(parse_history_pairs(vec![mk("assistant", "孤答")]).is_empty());
    }
}
