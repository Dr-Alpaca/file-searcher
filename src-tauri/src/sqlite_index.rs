// ============================================================
// SQLite 持久化索引模块
// ============================================================
// 这个模块负责：
// 1. 将 Excel 文件内容提取到 SQLite 数据库（持久化索引）
// 2. 通过 SQL 查询实现超快速关键字搜索
// 3. 缓存失效检测和增量更新
// 4. 搜索时优先使用 SQLite，不可用时回退 calamine
//
// 注：模块名原是 duckdb_index（历史原因） 是为了不改动 lib.rs 的调用点；
//     内部已迁移到 SQLite（rusqlite bundled）（rusqlite + bundled），
//     因原 DuckDB bundled 库在部分 Windows 环境打开文件型数据库会段错误。
// ============================================================

use serde::Serialize;
use std::collections::HashMap;
use tauri::Emitter;

use crate::excel_search::{self, AssociativeMatchResult, ExcelSearchResult};

// ============================================================
// 数据结构
// ============================================================

/// 索引构建统计信息
#[derive(Debug, Serialize, Clone)]
pub struct IndexBuildStats {
    pub files_scanned: u64,
    pub files_indexed: u64,
    pub files_skipped: u64,
    pub files_removed: u64,
    pub total_cells: u64,
    pub elapsed_ms: u64,
}

/// 索引状态检查结果
#[derive(Debug, Serialize, Clone)]
pub struct IndexStatus {
    pub exists: bool,
    pub total_files_indexed: u64,
    pub stale_files: u64,
    pub missing_files: u64,
    pub deleted_files: u64,
}

// ============================================================
// 数据库连接与 Schema 管理
// ============================================================

/// 打开或创建 SQLite 索引数据库，自动初始化 Schema
pub fn open_index(db_path: &str) -> Result<rusqlite::Connection, String> {
    // 确保父目录存在
    if let Some(parent) = std::path::Path::new(db_path).parent() {
        if !parent.as_os_str().is_empty() {
            let _ = std::fs::create_dir_all(parent);
        }
    }
    let conn = rusqlite::Connection::open(db_path)
        .map_err(|e| format!("无法打开 SQLite 数据库: {}", e))?;
    // 提升批量写入性能
    conn.execute_batch("PRAGMA journal_mode = WAL; PRAGMA synchronous = NORMAL;")
        .map_err(|e| format!("设置 PRAGMA 失败: {}", e))?;
    init_schema(&conn)?;
    Ok(conn)
}

/// 检查索引数据库文件是否存在
pub fn index_exists(db_path: &str) -> bool {
    std::path::Path::new(db_path).exists()
}

/// 初始化数据库 Schema（建表、建索引）
fn init_schema(conn: &rusqlite::Connection) -> Result<(), String> {
    conn.execute_batch(
        "
        CREATE TABLE IF NOT EXISTS indexed_files (
            file_path TEXT PRIMARY KEY,
            file_name TEXT NOT NULL,
            file_size INTEGER,
            modified INTEGER NOT NULL,
            indexed_at INTEGER NOT NULL
        );

        CREATE TABLE IF NOT EXISTS cells (
            file_path TEXT NOT NULL,
            file_name TEXT NOT NULL,
            sheet_name TEXT NOT NULL,
            row_number INTEGER NOT NULL,
            col_name TEXT NOT NULL,
            col_value TEXT,
            col_index INTEGER DEFAULT 0,
            file_size INTEGER,
            modified INTEGER
        );

        CREATE INDEX IF NOT EXISTS idx_cells_value ON cells(col_value);
        CREATE INDEX IF NOT EXISTS idx_cells_file_path ON cells(file_path);
        CREATE INDEX IF NOT EXISTS idx_cells_file_sheet ON cells(file_path, sheet_name);
        CREATE INDEX IF NOT EXISTS idx_cells_file_sheet_row ON cells(file_path, sheet_name, row_number);
        CREATE INDEX IF NOT EXISTS idx_cells_col_name ON cells(col_name);
        CREATE INDEX IF NOT EXISTS idx_cells_col_index ON cells(col_index);
        ",
    )
    .map_err(|e| format!("初始化 Schema 失败: {}", e))?;

    // 兼容旧索引：若 cells 表是条件搜索功能加入前建的（缺 col_index 列），补上。
    let has_col_index: i64 = conn
        .query_row(
            "SELECT COUNT(*) FROM pragma_table_info('cells') WHERE name = 'col_index'",
            [],
            |row| row.get(0),
        )
        .unwrap_or(0);
    if has_col_index == 0 {
        conn.execute_batch("ALTER TABLE cells ADD COLUMN col_index INTEGER DEFAULT 0;")
            .map_err(|e| format!("补充 col_index 列失败: {}", e))?;
    }

    Ok(())
}

/// 确保搜索所需的关键索引存在。
/// 旧版本索引库没有 (file_path, sheet_name, row_number) 复合索引，
/// 搜索 JOIN 会退化为"每个匹配行扫描整张工作表"的嵌套扫描，极慢（可达数百秒）。
/// 这里在每次搜索前幂等地补建，对已有该索引的库是空操作。
/// 确保搜索所需的关键索引存在。
/// 旧版本（<v1.5）的索引库没有 (file_path, sheet_name, row_number) 复合索引，
/// 搜索 JOIN 会退化为"每个匹配行扫描整张工作表"的嵌套扫描，极慢（可达数百秒）。
/// 这里在每次搜索连接上幂等地补建，对已有该索引的库是空操作。
fn ensure_indexes(conn: &rusqlite::Connection) -> Result<(), String> {
    conn.execute_batch(
        "CREATE INDEX IF NOT EXISTS idx_cells_file_sheet_row ON cells(file_path, sheet_name, row_number);",
    )
    .map_err(|e| format!("创建复合索引失败: {}", e))?;
    Ok(())
}

// ============================================================
// 索引构建
// ============================================================

/// 全量构建索引：扫描所有目录，解析 xlsx 文件，写入 SQLite
/// max_depth: 1=只搜根目录，2=进一层子文件夹，0=不限
/// 收集路径下的所有 Excel 文件（路径 + 修改时间）。
/// 支持：root_dir 是文件 -> 直接返回该文件；是目录 -> WalkDir 遍历。
/// 跳过 ~ 开头的临时文件和非 Excel 文件。
/// 收集路径下的所有 Excel 文件（路径 + 修改时间）。
///
/// 【支持两种路径】
/// - root_dir 是文件 -> 直接返回该文件（支持"指定文件"搜索，非目录遍历）
/// - root_dir 是目录 -> WalkDir 遍历（max_depth 控制深度）
///
/// 跳过 ~ 开头的临时文件（Excel 打开时产生的临时文件）和非 Excel 文件。
/// build_index / update_index / check_index_status 三处复用此函数。
fn collect_excel_paths_with_mtime(root_dir: &str, depth: usize) -> Vec<(std::path::PathBuf, u64)> {
    use std::time::UNIX_EPOCH;
    use walkdir::WalkDir;
    let mut result = Vec::new();
    let p = std::path::Path::new(root_dir);
    // 文件：直接收集
    if p.is_file() {
        if excel_search::is_excel_file(p) {
            let modified = std::fs::metadata(p)
                .ok()
                .and_then(|m| m.modified().ok())
                .and_then(|t| t.duration_since(UNIX_EPOCH).ok())
                .map(|d| d.as_secs())
                .unwrap_or(0);
            result.push((p.to_path_buf(), modified));
        }
        return result;
    }
    // 目录：WalkDir 遍历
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
        if path.file_name().map(|n| n.to_string_lossy().starts_with('~')).unwrap_or(false) {
            continue;
        }
        if !excel_search::is_excel_file(path) {
            continue;
        }
        let modified = entry.metadata()
            .ok()
            .and_then(|m| m.modified().ok())
            .and_then(|t| t.duration_since(UNIX_EPOCH).ok())
            .map(|d| d.as_secs())
            .unwrap_or(0);
        result.push((path.to_path_buf(), modified));
    }
    result
}

pub fn build_index<R: tauri::Runtime>(
    app_handle: &tauri::AppHandle<R>,
    db_path: &str,
    root_dirs: &[String],
    max_depth: usize,
) -> Result<IndexBuildStats, String> {
    let depth = if max_depth == 0 { usize::MAX } else { max_depth };

    let start = std::time::Instant::now();
    let conn = open_index(db_path)?;

    // 清空旧数据
    conn.execute_batch("DELETE FROM cells; DELETE FROM indexed_files;")
        .map_err(|e| format!("清空旧索引失败: {}", e))?;

    let mut files_indexed: u64 = 0;
    let mut total_cells: u64 = 0;

    // 收集所有 Excel 文件路径（支持目录或文件路径）
    let mut all_paths = Vec::new();
    for root_dir in root_dirs {
        let files = collect_excel_paths_with_mtime(root_dir, depth);
        for (p, _) in files {
            all_paths.push(p);
        }
    }

    let files_scanned = all_paths.len() as u64;

    // 逐个索引文件
    for (i, path) in all_paths.iter().enumerate() {
        let _ = app_handle.emit(
            "excel-progress",
            excel_search::ExcelSearchProgress {
                current_file: path.to_string_lossy().to_string(),
                files_scanned: (i + 1) as u64,
                stage: format!("正在构建索引 ({}/{})...", i + 1, files_scanned),
            },
        );

        match index_single_file(&conn, path) {
            Ok(cells) => {
                total_cells += cells;
                files_indexed += 1;
            }
            Err(e) => {
                let _ = app_handle.emit(
                    "excel-progress",
                    excel_search::ExcelSearchProgress {
                        current_file: format!("警告: {} - {}", path.display(), e),
                        files_scanned: (i + 1) as u64,
                        stage: format!("跳过错误文件 ({}/{})", i + 1, files_scanned),
                    },
                );
            }
        }
    }

    // 合并 WAL 到主库，保证后续读取干净且快速
    let _ = conn.execute_batch("PRAGMA wal_checkpoint(TRUNCATE);");

    let elapsed = start.elapsed().as_millis() as u64;

    Ok(IndexBuildStats {
        files_scanned,
        files_indexed,
        files_skipped: files_scanned - files_indexed,
        files_removed: 0,
        total_cells,
        elapsed_ms: elapsed,
    })
}

/// 增量更新索引：只处理新增、修改和删除的文件
/// max_depth: 1=只搜根目录，2=进一层子文件夹，0=不限
pub fn update_index<R: tauri::Runtime>(
    app_handle: &tauri::AppHandle<R>,
    db_path: &str,
    root_dirs: &[String],
    max_depth: usize,
) -> Result<IndexBuildStats, String> {
    let depth = if max_depth == 0 { usize::MAX } else { max_depth };

    let start = std::time::Instant::now();
    let conn = open_index(db_path)?;

    // 1. 获取已索引的文件信息
    let mut stmt = conn
        .prepare("SELECT file_path, modified FROM indexed_files")
        .map_err(|e| format!("查询索引文件列表失败: {}", e))?;

    let indexed: HashMap<String, u64> = stmt
        .query_map([], |row| {
            Ok((
                row.get::<_, String>(0)?,
                row.get::<_, i64>(1)? as u64,
            ))
        })
        .map_err(|e| format!("读取索引文件列表失败: {}", e))?
        .filter_map(|r| r.ok())
        .collect();

    // 2. 遍历磁盘，收集当前文件（支持目录或文件路径）
    let mut disk_files: HashMap<String, (u64, std::path::PathBuf)> = HashMap::new();
    for root_dir in root_dirs {
        let files = collect_excel_paths_with_mtime(root_dir, depth);
        for (path, modified) in files {
            let path_str = path.to_string_lossy().to_string();
            disk_files.insert(path_str, (modified, path));
        }
    }

    let files_scanned = disk_files.len() as u64;
    let mut files_indexed: u64 = 0;
    let mut files_skipped: u64 = 0;
    let mut files_removed: u64 = 0;
    let mut total_cells: u64 = 0;

    // 3. 处理新文件或修改过的文件
    for (path_str, (disk_mod, disk_path)) in &disk_files {
        match indexed.get(path_str) {
            Some(idx_mod) if idx_mod == disk_mod => {
                files_skipped += 1; // 未变化，跳过
            }
            _ => {
                // 新增或修改过的文件，重新索引
                match index_single_file(&conn, disk_path) {
                    Ok(cells) => {
                        total_cells += cells;
                        files_indexed += 1;
                    }
                    Err(_) => {}
                }
            }
        }
    }

    // 4. 删除已不存在于磁盘的文件
    for path_str in indexed.keys() {
        if !disk_files.contains_key(path_str) {
            if remove_file_from_index(&conn, path_str).is_ok() {
                files_removed += 1;
            }
        }
    }

    // 合并 WAL 到主库，保证后续读取干净且快速
    let _ = conn.execute_batch("PRAGMA wal_checkpoint(TRUNCATE);");

    let elapsed = start.elapsed().as_millis() as u64;

    let _ = app_handle.emit(
        "excel-progress",
        excel_search::ExcelSearchProgress {
            current_file: String::new(),
            files_scanned,
            stage: format!(
                "索引更新完成: {} 新增/更新, {} 跳过, {} 移除",
                files_indexed, files_skipped, files_removed
            ),
        },
    );

    Ok(IndexBuildStats {
        files_scanned,
        files_indexed,
        files_skipped,
        files_removed,
        total_cells,
        elapsed_ms: elapsed,
    })
}

/// 索引单个 Excel 文件：用 calamine 解析，批量写入 SQLite
fn index_single_file(
    conn: &rusqlite::Connection,
    path: &std::path::Path,
) -> Result<u64, String> {
    use std::time::{SystemTime, UNIX_EPOCH};

    let excel = excel_search::read_excel_file(path)?;
    let file_size = std::fs::metadata(path).map(|m| m.len()).unwrap_or(0);
    let modified = std::fs::metadata(path)
        .ok()
        .and_then(|m| m.modified().ok())
        .and_then(|t| t.duration_since(UNIX_EPOCH).ok())
        .map(|d| d.as_secs())
        .unwrap_or(0);
    let now = SystemTime::now()
        .duration_since(UNIX_EPOCH)
        .unwrap()
        .as_secs();

    // 用事务包裹批量写入，大幅加速
    conn.execute_batch("BEGIN TRANSACTION;")
        .map_err(|e| format!("开始事务失败: {}", e))?;

    conn.execute(
        "DELETE FROM cells WHERE file_path = ?1",
        rusqlite::params![excel.path],
    )
    .map_err(|e| format!("删除旧数据失败: {}", e))?;
    conn.execute(
        "DELETE FROM indexed_files WHERE file_path = ?1",
        rusqlite::params![excel.path],
    )
    .map_err(|e| format!("删除旧索引记录失败: {}", e))?;

    conn.execute(
        "INSERT INTO indexed_files VALUES (?1, ?2, ?3, ?4, ?5)",
        rusqlite::params![excel.path, excel.filename, file_size as i64, modified as i64, now as i64],
    )
    .map_err(|e| format!("插入文件元数据失败: {}", e))?;

    let mut stmt = conn
        .prepare(
            "INSERT INTO cells (file_path, file_name, sheet_name, row_number, col_name, col_value, col_index, file_size, modified) VALUES (?1, ?2, ?3, ?4, ?5, ?6, ?7, ?8, ?9)",
        )
        .map_err(|e| format!("准备插入语句失败: {}", e))?;

    let mut cell_count: u64 = 0;

    for sheet in &excel.sheets {
        // 构建列名->索引映射
        let header_index: std::collections::HashMap<&str, usize> = sheet.headers
            .iter()
            .enumerate()
            .map(|(i, h)| (h.as_str(), i))
            .collect();

        for (row_idx, row) in sheet.rows.iter().enumerate() {
            for (col_name, col_value) in row.iter() {
                let col_index = header_index.get(col_name.as_str()).copied().unwrap_or(0) as i32;
                stmt.execute(rusqlite::params![
                    excel.path,
                    excel.filename,
                    sheet.sheet_name,
                    (row_idx + 2) as i32,
                    col_name,
                    col_value,
                    col_index,
                    file_size as i64,
                    modified as i64,
                ])
                .map_err(|e| format!("插入单元格失败: {}", e))?;
                cell_count += 1;
            }
        }
    }

    conn.execute_batch("COMMIT;")
        .map_err(|e| format!("提交事务失败: {}", e))?;

    Ok(cell_count)
}

/// 从索引中删除一个文件的所有数据
fn remove_file_from_index(conn: &rusqlite::Connection, file_path: &str) -> Result<(), String> {
    conn.execute("DELETE FROM cells WHERE file_path = ?1", rusqlite::params![file_path])
        .map_err(|e| format!("删除文件单元格数据失败: {}", e))?;
    conn.execute(
        "DELETE FROM indexed_files WHERE file_path = ?1",
        rusqlite::params![file_path],
    )
    .map_err(|e| format!("删除文件索引记录失败: {}", e))?;
    Ok(())
}

// ============================================================
// 缓存失效检测
// ============================================================

/// 检查索引状态：对比磁盘文件和索引记录
pub fn check_index_status(db_path: &str, root_dirs: &[String], max_depth: usize) -> Result<IndexStatus, String> {
    let depth = if max_depth == 0 { usize::MAX } else { max_depth };

    if !index_exists(db_path) {
        return Ok(IndexStatus {
            exists: false,
            total_files_indexed: 0,
            stale_files: 0,
            missing_files: 0,
            deleted_files: 0,
        });
    }

    let conn = rusqlite::Connection::open(db_path).map_err(|e| format!("无法打开数据库: {}", e))?;
    let _ = conn.busy_timeout(std::time::Duration::from_secs(5));
    let _ = ensure_indexes(&conn);

    // 1. 获取已索引文件
    let mut stmt = conn
        .prepare("SELECT file_path, modified FROM indexed_files")
        .map_err(|e| format!("查询索引失败: {}", e))?;

    let indexed: HashMap<String, u64> = stmt
        .query_map([], |row| {
            Ok((
                row.get::<_, String>(0)?,
                row.get::<_, i64>(1)? as u64,
            ))
        })
        .map_err(|e| format!("读取索引失败: {}", e))?
        .filter_map(|r| r.ok())
        .collect();

    let total_files_indexed = indexed.len() as u64;

    // 2. 遍历磁盘（支持目录或文件路径）
    let mut disk_files: HashMap<String, u64> = HashMap::new();
    for root_dir in root_dirs {
        let files = collect_excel_paths_with_mtime(root_dir, depth);
        for (path, modified) in files {
            let path_str = path.to_string_lossy().to_string();
            disk_files.insert(path_str, modified);
        }
    }

    // 3. 对比
    let mut stale_files: u64 = 0;
    let mut missing_files: u64 = 0;
    let mut deleted_files: u64 = 0;

    for (path, disk_mod) in &disk_files {
        match indexed.get(path) {
            Some(idx_mod) if idx_mod == disk_mod => { /* 最新 */ }
            Some(_) => stale_files += 1,
            None => missing_files += 1,
        }
    }
    for path in indexed.keys() {
        if !disk_files.contains_key(path) {
            deleted_files += 1;
        }
    }

    Ok(IndexStatus {
        exists: true,
        total_files_indexed,
        stale_files,
        missing_files,
        deleted_files,
    })
}

// ============================================================
// 搜索函数
// ============================================================

/// 通过 SQLite 索引执行精确搜索
pub fn search_exact_index(
    db_path: &str,
    keyword: &str,
    case_sensitive: bool,
    max_results: usize,
    search_columns: &str,
    search_sheets: &str,
) -> Result<Vec<ExcelSearchResult>, String> {
    let conn = rusqlite::Connection::open(db_path).map_err(|e| format!("无法打开数据库: {}", e))?;
    let _ = conn.busy_timeout(std::time::Duration::from_secs(5));
    let _ = ensure_indexes(&conn);

    let limit = if max_results > 0 {
        max_results as i64
    } else {
        i64::MAX
    };

    // ---- 解析工作表过滤 ----
    // 与列名过滤不同：sheet 名用"模糊包含"（大小写不敏感），
    // 填 "7月" 可匹配 "7月份"。空 = 不过滤（搜索所有表）。
    // 支持半角/全角逗号、分号作为分隔符。
    let sheet_filter: Vec<String> = {
        let raw = search_sheets.trim();
        if raw.is_empty() {
            Vec::new()
        } else {
            let normalized = raw.replace('，', ",").replace('；', ",").replace(';', ",");
            normalized.split(',')
                .map(|t| t.trim().to_lowercase())
                .filter(|t| !t.is_empty())
                .collect()
        }
    };
    let has_sheet_filter = !sheet_filter.is_empty();

    // ---- 解析列过滤条件 ----
    // 用户一旦填了"搜索指定列"，就必须按列过滤，绝不回退全量搜索。
    // 收集：col_indices（字母解析+列名查到的索引）、col_names（用于按列名匹配，大小写不敏感）
    // 过滤条件 = col_index IN (...) OR col_name IN (...)（两者并用，兼容索引里 col_index 缺失的情况）
    // 若用户填了列但索引里都没有 -> 条件匹配 0 行 -> 返回空（而非全量）
    let mut col_indices: Vec<i32> = Vec::new();
    let mut col_names_raw: Vec<String> = Vec::new();

    let raw = search_columns.trim();
    if !raw.is_empty() {
        // 支持半角/全角逗号、分号、空白 作为分隔符
        let normalized = raw
            .replace('，', ",")
            .replace('；', ",")
            .replace(';', ",");
        for token in normalized.split(',') {
            let t = token.trim();
            if t.is_empty() { continue; }
            if let Some(idx) = crate::excel_search::column_letter_to_index(t) {
                col_indices.push(idx as i32);
            } else {
                col_names_raw.push(t.to_string());
            }
        }

        // 列字母直接进 col_indices；列名再查索引（大小写不敏感）
        if !col_names_raw.is_empty() {
            for name in &col_names_raw {
                let like = name.to_lowercase();
                let mut idx_stmt = conn.prepare(
                    "SELECT DISTINCT col_index FROM cells WHERE lower(col_name) = ?1"
                ).map_err(|e| format!("准备列索引查询失败: {}", e))?;
                let idx_rows: Vec<i32> = idx_stmt.query_map(
                    rusqlite::params![like],
                    |row| row.get::<_, i32>(0),
                ).map_err(|e| format!("查询列索引失败: {}", e))?
                .filter_map(|r| r.ok())
                .collect();
                col_indices.extend(idx_rows);
            }
        }
    }

    let has_column_filter = !raw.is_empty();

    // ---- 构建 SQL ----
    // 列索引是安全的整数，可以直接嵌入 SQL
    let mut where_clause = if case_sensitive {
        "col_value LIKE '%' || ?1 || '%'".to_string()
    } else {
        "lower(col_value) LIKE '%' || lower(?1) || '%'".to_string()
    };

    if has_column_filter {
        // col_index IN (...) OR col_name IN (...)，二者并用
        // col_indices 可能空（列名在索引里没查到），此时只靠 col_name IN (...) 过滤
        let mut col_cond = String::new();
        if !col_indices.is_empty() {
            let idx_str: Vec<String> = col_indices.iter().map(|i| i.to_string()).collect();
            col_cond.push_str(&format!("col_index IN ({})", idx_str.join(",")));
        }
        if !col_names_raw.is_empty() {
            // 列名作为参数绑定，避免注入；位置占位符从 ?3 开始（?1=keyword, ?2=limit）
            if !col_cond.is_empty() { col_cond.push_str(" OR "); }
            let placeholders: Vec<String> = col_names_raw.iter().enumerate()
                .map(|(i, _)| format!("?{}", i + 3))
                .collect();
            col_cond.push_str(&format!("lower(col_name) IN ({})", placeholders.join(",")));
        }
        // 若两个都空（用户填了但全是空 token），col_cond 为空 -> 不加过滤（极端边界，等价全量，但几乎不会发生）
        if !col_cond.is_empty() {
            where_clause = format!("({}) AND ({})", where_clause, col_cond);
        }
    }

    // ---- 工作表过滤 ----
    // sheet 名用模糊包含（大小写不敏感），如 "7月" 匹配 "7月份"
    // 参数占位符接在 col_name 参数之后：col_name 占 ?3..?(3+M-1)，sheet 占 ?(3+M)..?(3+M+K-1)
    let m = col_names_raw.len();
    if has_sheet_filter {
        let placeholders: Vec<String> = sheet_filter.iter().enumerate()
            .map(|(i, _)| format!("?{}", i + 3 + m))
            .collect();
        // OR 连接：任一表名模糊匹配即命中
        let sheet_cond: Vec<String> = placeholders.iter()
            .map(|p| format!("lower(sheet_name) LIKE '%' || {} || '%'", p))
            .collect();
        where_clause = format!("({}) AND ({})", where_clause, sheet_cond.join(" OR "));
    }

    let sql = format!(
        "WITH matched AS (
            SELECT DISTINCT file_path, sheet_name, row_number, col_name, col_value
            FROM cells
            WHERE {}
            ORDER BY file_path, sheet_name, row_number
            LIMIT ?2
        )
        SELECT c.file_path, c.file_name, c.sheet_name, c.row_number,
               c.col_name, c.col_value, c.file_size, c.modified,
               m.col_name as mcol, m.col_value as mval
        FROM cells c
        INNER JOIN matched m ON c.file_path = m.file_path
            AND c.sheet_name = m.sheet_name
            AND c.row_number = m.row_number
        ORDER BY c.file_path, c.sheet_name, c.row_number, c.col_index",
        where_clause
    );

    let mut stmt = conn.prepare(&sql).map_err(|e| format!("准备搜索语句失败: {}", e))?;

    struct CellRow {
        file_path: String,
        file_name: String,
        sheet_name: String,
        row_number: i32,
        col_name: String,
        col_value: String,
        file_size: i64,
        modified: i64,
        matched_col: String,
        matched_val: String,
    }

    // 构建参数：keyword, limit, 再追加列名（小写）用于 col_name IN (?) 绑定，
    // 最后追加工作表过滤模式（小写，用于 lower(sheet_name) LIKE 绑定）
    let col_name_lowers: Vec<String> = col_names_raw.iter().map(|s| s.to_lowercase()).collect();
    let mut params_vec: Vec<Box<dyn rusqlite::ToSql>> = Vec::new();
    params_vec.push(Box::new(keyword.to_string()));
    params_vec.push(Box::new(limit));
    for n in &col_name_lowers {
        params_vec.push(Box::new(n.clone()));
    }
    for s in &sheet_filter {
        params_vec.push(Box::new(s.clone()));
    }
    let params_refs: Vec<&dyn rusqlite::ToSql> = params_vec.iter().map(|b| b.as_ref()).collect();

    let all_cells: Vec<CellRow> = stmt
        .query_map(params_refs.as_slice(), |row| {
            Ok(CellRow {
                file_path: row.get(0)?,
                file_name: row.get(1)?,
                sheet_name: row.get(2)?,
                row_number: row.get(3)?,
                col_name: row.get(4)?,
                col_value: row.get(5)?,
                file_size: row.get(6)?,
                modified: row.get(7)?,
                matched_col: row.get(8)?,
                matched_val: row.get(9)?,
            })
        })
        .map_err(|e| format!("搜索查询失败: {}", e))?
        .filter_map(|r| r.ok())
        .collect();

    if all_cells.is_empty() {
        return Ok(Vec::new());
    }

    // 按 (file_path, sheet_name, row_number) 分组合并
    let mut results: Vec<ExcelSearchResult> = Vec::new();
    let mut current_key: Option<(String, String, i32)> = None;
    let mut current_row_data: HashMap<String, String> = HashMap::new();
    let mut current_meta: Option<(String, String, String, u64, u64)> = None;

    for cell in &all_cells {
        let key = (cell.file_path.clone(), cell.sheet_name.clone(), cell.row_number);

        match &current_key {
            Some(ref ck) if ck == &key => {
                // 同一行，追加单元格
                current_row_data.insert(cell.col_name.clone(), cell.col_value.clone());
            }
            _ => {
                // 新行开始，先保存上一行
                if let (Some(ck), Some(meta)) = (&current_key, &current_meta) {
                    results.push(ExcelSearchResult {
                        path: ck.0.clone(),
                        filename: meta.0.clone(),
                        sheet_name: ck.1.clone(),
                        row_number: ck.2 as usize,
                        matched_column: meta.1.clone(),
                        matched_value: meta.2.clone(),
                        row_data: std::mem::take(&mut current_row_data),
                        headers: Vec::new(),
                        file_size: meta.3,
                        modified: meta.4,
                    });
                }
                current_row_data.clear();
                current_key = Some(key.clone());
                current_meta = Some((
                    cell.file_name.clone(),
                    cell.matched_col.clone(),
                    cell.matched_val.clone(),
                    cell.file_size as u64,
                    cell.modified as u64,
                ));
                current_row_data.insert(cell.col_name.clone(), cell.col_value.clone());
            }
        }
    }

    // 保存最后一行
    if let (Some(ck), Some(meta)) = (&current_key, &current_meta) {
        if !current_row_data.is_empty() {
            results.push(ExcelSearchResult {
                path: ck.0.clone(),
                filename: meta.0.clone(),
                sheet_name: ck.1.clone(),
                row_number: ck.2 as usize,
                matched_column: meta.1.clone(),
                matched_value: meta.2.clone(),
                row_data: std::mem::take(&mut current_row_data),
                headers: Vec::new(),
                file_size: meta.3,
                modified: meta.4,
            });
        }
    }

    // 回填各结果所属工作表的原始有序列名（按 col_index 排序后首次出现顺序即原始列序）
    let mut sheet_headers: HashMap<(String, String), Vec<String>> = HashMap::new();
    for cell in &all_cells {
        let key = (cell.file_path.clone(), cell.sheet_name.clone());
        let headers = sheet_headers.entry(key).or_default();
        if !headers.contains(&cell.col_name) {
            headers.push(cell.col_name.clone());
        }
    }
    for r in &mut results {
        if let Some(h) = sheet_headers.get(&(r.path.clone(), r.sheet_name.clone())) {
            r.headers = h.clone();
        }
    }

    Ok(results)
}

/// 通过 SQLite 索引执行关联搜索
pub fn search_associative_index(
    db_path: &str,
    keyword: &str,
    associative_columns: &str,
    case_sensitive: bool,
    max_results: usize,
    search_columns: &str,
    search_sheets: &str,
) -> Result<Vec<AssociativeMatchResult>, String> {
    let conn = rusqlite::Connection::open(db_path).map_err(|e| format!("无法打开数据库: {}", e))?;
    let _ = conn.busy_timeout(std::time::Duration::from_secs(5));
    let _ = ensure_indexes(&conn);

    // 第一步：精确搜索找到主记录（受 search_sheets 过滤；关联记录搜索不受此限，保证关联完整性）
    let primary_results = search_exact_index(db_path, keyword, case_sensitive, max_results, search_columns, search_sheets)?;

    if primary_results.is_empty() {
        return Ok(Vec::new());
    }

    // 第二步：解析关联列
    let link_columns: Vec<String> = if associative_columns.is_empty() {
        Vec::new()
    } else {
        associative_columns
            .split(',')
            .map(|s| s.trim().to_string())
            .collect()
    };

    // 第三步：对每个主记录，搜索关联记录
    let mut all_assoc_results = Vec::new();

    for primary in &primary_results {
        let effective_columns: Vec<String> = if link_columns.is_empty() {
            primary
                .row_data
                .keys()
                .filter(|k| {
                    let k = k.to_lowercase();
                    k.contains("号")
                        || k.contains("id")
                        || k.contains("码")
                        || k.contains("编号")
                        || k.contains("no")
                })
                .cloned()
                .collect()
        } else {
            link_columns.clone()
        };

        for link_col in &effective_columns {
            let link_value = match primary.row_data.get(link_col) {
                Some(v) if !v.is_empty() => v.clone(),
                _ => continue,
            };

            // 用一条 JOIN 查询获取所有关联行及其完整单元格数据
            let sql = if case_sensitive {
                "WITH related AS (
                    SELECT DISTINCT file_path, sheet_name, row_number
                    FROM cells
                    WHERE col_name = ?1 AND col_value = ?2
                )
                SELECT c.file_path, c.file_name, c.sheet_name, c.row_number,
                       c.col_name, c.col_value, c.file_size, c.modified
                FROM cells c
                INNER JOIN related r ON c.file_path = r.file_path
                    AND c.sheet_name = r.sheet_name
                    AND c.row_number = r.row_number
                ORDER BY c.file_path, c.sheet_name, c.row_number, c.col_name"
            } else {
                "WITH related AS (
                    SELECT DISTINCT file_path, sheet_name, row_number
                    FROM cells
                    WHERE lower(col_name) = lower(?1) AND lower(col_value) = lower(?2)
                )
                SELECT c.file_path, c.file_name, c.sheet_name, c.row_number,
                       c.col_name, c.col_value, c.file_size, c.modified
                FROM cells c
                INNER JOIN related r ON c.file_path = r.file_path
                    AND c.sheet_name = r.sheet_name
                    AND c.row_number = r.row_number
                ORDER BY c.file_path, c.sheet_name, c.row_number, c.col_name"
            };

            let mut stmt = conn
                .prepare(sql)
                .map_err(|e| format!("准备关联搜索失败: {}", e))?;

            struct CellRow {
                file_path: String,
                file_name: String,
                sheet_name: String,
                row_number: i32,
                col_name: String,
                col_value: String,
                file_size: i64,
                modified: i64,
            }

            let all_cells: Vec<CellRow> = stmt
                .query_map(rusqlite::params![link_col, link_value], |row| {
                    Ok(CellRow {
                        file_path: row.get(0)?,
                        file_name: row.get(1)?,
                        sheet_name: row.get(2)?,
                        row_number: row.get(3)?,
                        col_name: row.get(4)?,
                        col_value: row.get(5)?,
                        file_size: row.get(6)?,
                        modified: row.get(7)?,
                    })
                })
                .map_err(|e| format!("关联搜索查询失败: {}", e))?
                .filter_map(|r| r.ok())
                .collect();

            if all_cells.is_empty() {
                continue;
            }

            // 按 (file_path, sheet_name, row_number) 分组合并
            let mut related_records: Vec<ExcelSearchResult> = Vec::new();
            let mut current_key: Option<(String, String, i32)> = None;
            let mut current_row_data: HashMap<String, String> = HashMap::new();
            let mut current_meta: Option<(String, u64, u64)> = None;
            let mut seen = std::collections::HashSet::new();

            for cell in &all_cells {
                // 排除主记录本身
                let is_primary = cell.file_path == primary.path
                    && cell.sheet_name == primary.sheet_name
                    && cell.row_number == primary.row_number as i32;
                if is_primary {
                    continue;
                }

                let key = (cell.file_path.clone(), cell.sheet_name.clone(), cell.row_number);

                match &current_key {
                    Some(ref ck) if ck == &key => {
                        current_row_data.insert(cell.col_name.clone(), cell.col_value.clone());
                    }
                    _ => {
                        // 保存上一行
                        if let (Some(ck), Some(meta)) = (&current_key, &current_meta) {
                            let dk = format!("{}|{}|{}", ck.0, ck.1, ck.2);
                            if seen.insert(dk) {
                                related_records.push(ExcelSearchResult {
                                    path: ck.0.clone(),
                                    filename: meta.0.clone(),
                                    sheet_name: ck.1.clone(),
                                    row_number: ck.2 as usize,
                                    matched_column: link_col.clone(),
                                    matched_value: link_value.clone(),
                                    row_data: std::mem::take(&mut current_row_data),
                                    headers: Vec::new(),
                                    file_size: meta.1,
                                    modified: meta.2,
                                });
                            }
                        }
                        current_row_data.clear();
                        current_key = Some(key.clone());
                        current_meta = Some((
                            cell.file_name.clone(),
                            cell.file_size as u64,
                            cell.modified as u64,
                        ));
                        current_row_data.insert(cell.col_name.clone(), cell.col_value.clone());
                    }
                }
            }

            // 保存最后一行
            if let (Some(ck), Some(meta)) = (&current_key, &current_meta) {
                if !current_row_data.is_empty() {
                    let dk = format!("{}|{}|{}", ck.0, ck.1, ck.2);
                    if seen.insert(dk) {
                        related_records.push(ExcelSearchResult {
                            path: ck.0.clone(),
                            filename: meta.0.clone(),
                            sheet_name: ck.1.clone(),
                            row_number: ck.2 as usize,
                            matched_column: link_col.clone(),
                            matched_value: link_value.clone(),
                            row_data: std::mem::take(&mut current_row_data),
                            headers: Vec::new(),
                            file_size: meta.1,
                            modified: meta.2,
                        });
                    }
                }
            }

            if !related_records.is_empty() {
                all_assoc_results.push(AssociativeMatchResult {
                    primary: primary.clone(),
                    linked_by: link_col.clone(),
                    linked_value: link_value,
                    related_records,
                });
            }
        }
    }

    Ok(all_assoc_results)
}

/// 统计模式：对每个关键字统计它在搜索范围内出现的行数（一行只计1次）。
///
/// 【批量 JOIN 优化】把关键字写入临时表 _count_keys，一次 INNER JOIN 查完所有关键字，
/// 避免 N 次独立查询。COUNT(DISTINCT file_path||sheet||row) GROUP BY keyword 一次出结果。
/// 临时表用完自动 DROP。
///
/// 【性能】对少量关键字（≤5000）+ 已建索引，比 calamine 快一个数量级。
/// 海量关键字时 LIKE 无法走索引，反而慢，应走 calamine count_keywords。
///
/// 【返回】每个关键字一个 KeywordCount。未命中的关键字（JOIN INNER 不返回）补 count=0。
/// 构建列/表过滤条件（列过滤、工作表过滤），返回 WHERE 附加条件与绑定参数。
/// 关键字匹配已移到 Rust 端（方案 B），SQL 只负责按列/表缩小读取范围。
fn build_cell_filter(
    conn: &rusqlite::Connection,
    search_columns: &str,
    search_sheets: &str,
) -> Result<(String, Vec<Box<dyn rusqlite::ToSql>>), String> {
    let mut col_indices: Vec<i32> = Vec::new();
    let mut col_names_raw: Vec<String> = Vec::new();
    let raw = search_columns.trim();
    if !raw.is_empty() {
        let normalized = raw.replace('，', ",").replace('；', ",").replace(';', ",");
        for token in normalized.split(',') {
            let t = token.trim();
            if t.is_empty() { continue; }
            if let Some(idx) = crate::excel_search::column_letter_to_index(t) {
                col_indices.push(idx as i32);
            } else {
                col_names_raw.push(t.to_string());
            }
        }
        if !col_names_raw.is_empty() {
            for name in &col_names_raw {
                let mut st = conn.prepare(
                    "SELECT DISTINCT col_index FROM cells WHERE lower(col_name) = ?1"
                ).map_err(|e| format!("准备列索引查询失败: {}", e))?;
                let rows: Vec<i32> = st.query_map(
                    rusqlite::params![name.to_lowercase()],
                    |row| row.get::<_, i32>(0),
                ).map_err(|e| format!("查询列索引失败: {}", e))?
                .filter_map(|r| r.ok()).collect();
                col_indices.extend(rows);
            }
        }
    }

    let sheet_patterns: Vec<String> = {
        let raw = search_sheets.trim();
        if raw.is_empty() { Vec::new() }
        else {
            let n = raw.replace('，', ",").replace('；', ",").replace(';', ",");
            n.split(',').map(|t| t.trim().to_lowercase()).filter(|t| !t.is_empty()).collect()
        }
    };

    let mut extra_where = String::new();
    let mut params_vec: Vec<Box<dyn rusqlite::ToSql>> = Vec::new();
    let m = col_names_raw.len();
    if !raw.is_empty() {
        let mut col_cond = String::new();
        if !col_indices.is_empty() {
            let idxs: Vec<String> = col_indices.iter().map(|i| i.to_string()).collect();
            col_cond.push_str(&format!("c.col_index IN ({})", idxs.join(",")));
        }
        if !col_names_raw.is_empty() {
            if !col_cond.is_empty() { col_cond.push_str(" OR "); }
            let ph: Vec<String> = col_names_raw.iter().enumerate()
                .map(|(i, _)| format!("?{}", i + 1)).collect();
            col_cond.push_str(&format!("lower(c.col_name) IN ({})", ph.join(",")));
            for n in &col_names_raw { params_vec.push(Box::new(n.to_lowercase())); }
        }
        if !col_cond.is_empty() { extra_where = format!(" AND ({})", col_cond); }
    }
    if !sheet_patterns.is_empty() {
        let ph: Vec<String> = sheet_patterns.iter().enumerate()
            .map(|(i, _)| format!("?{}", i + 1 + m)).collect();
        let cond: Vec<String> = ph.iter()
            .map(|p| format!("lower(c.sheet_name) LIKE '%' || {} || '%'", p)).collect();
        extra_where.push_str(&format!(" AND ({})", cond.join(" OR ")));
        for s in &sheet_patterns { params_vec.push(Box::new(s.clone())); }
    }
    Ok((extra_where, params_vec))
}

/// 统计模式：对每个关键字统计它在搜索范围内出现的行数（一行只计1次）。
/// 【方案 B】从 SQLite 流式读取（列/表过滤后的）单元格，Aho-Corasick 单遍匹配所有关键字，
/// 按 (file_path, sheet_name, row_number) 分组去重计数。
/// 复杂度 O(单元格文本总长度)，与关键字数量无关。
pub fn count_index(
    db_path: &str,
    keywords: &[String],
    case_sensitive: bool,
    search_columns: &str,
    search_sheets: &str,
) -> Result<Vec<crate::excel_search::KeywordCount>, String> {
    let conn = rusqlite::Connection::open(db_path)
        .map_err(|e| format!("无法打开数据库: {}", e))?;
    let _ = conn.busy_timeout(std::time::Duration::from_secs(5));
    let _ = ensure_indexes(&conn);

    let (extra_where, params_vec) = build_cell_filter(&conn, search_columns, search_sheets)?;
    let matcher = crate::excel_search::ac_build(keywords, case_sensitive);
    let empty_ids: Vec<usize> = keywords.iter().enumerate()
        .filter(|(_, k)| k.is_empty()).map(|(i, _)| i).collect();

    let sql = format!(
        "SELECT c.file_path, c.sheet_name, c.row_number, c.col_value FROM cells c WHERE 1=1 {} ORDER BY c.file_path, c.sheet_name, c.row_number",
        extra_where
    );
    let mut stmt = conn.prepare(&sql).map_err(|e| format!("准备语句失败: {}", e))?;

    fn flush_row(counts: &mut [u64], hits: &[bool], empty_ids: &[usize], row_any: bool) {
        if !row_any { return; }
        for &e in empty_ids { counts[e] += 1; }
        for (i, &h) in hits.iter().enumerate() {
            if h { counts[i] += 1; }
        }
    }

    let mut counts: Vec<u64> = vec![0; keywords.len()];
    let mut hits: Vec<bool> = vec![false; keywords.len()];
    let mut current_key: Option<(String, String, i32)> = None;
    let mut row_any = false;

    let params_refs: Vec<&dyn rusqlite::ToSql> = params_vec.iter().map(|b| b.as_ref()).collect();
    let mut rows = if params_refs.is_empty() {
        stmt.query([]).map_err(|e| format!("查询失败: {}", e))?
    } else {
        stmt.query(params_refs.as_slice()).map_err(|e| format!("查询失败: {}", e))?
    };

    while let Some(row) = rows.next().map_err(|e| format!("读取结果失败: {}", e))? {
        let fp: String = row.get(0).map_err(|e| format!("读取路径失败: {}", e))?;
        let sn: String = row.get(1).map_err(|e| format!("读取表名失败: {}", e))?;
        let rn: i32 = row.get(2).map_err(|e| format!("读取行号失败: {}", e))?;
        let v: String = row.get(3).map_err(|e| format!("读取单元格失败: {}", e))?;

        let key = (fp, sn, rn);
        match &current_key {
            Some(ck) if *ck == key => {}
            _ => {
                flush_row(&mut counts, &hits, &empty_ids, row_any);
                hits.fill(false);
                row_any = false;
                current_key = Some(key);
            }
        }
        row_any = true;
        crate::excel_search::ac_scan_bool(&mut hits, &matcher, &v, case_sensitive);
    }
    flush_row(&mut counts, &hits, &empty_ids, row_any);

    Ok(keywords.iter().enumerate().map(|(i, kw)| crate::excel_search::KeywordCount {
        keyword: kw.clone(),
        count: counts[i],
    }).collect())
}
/// 判断每个关键字是否在索引中出现（次数>0为"是"）。
/// 【优化】判断模式只需"有没有"，不需要计数。用 EXISTS 子查询，找到第一个匹配即停，
/// 比 count_index 的 COUNT(DISTINCT ...) JOIN 快很多（不用算所有匹配行）。
/// 判断每个关键字是否在索引中出现（次数>0为"是"）。
/// 【方案 B】从 SQLite 流式读取（列/表过滤后的）单元格，Aho-Corasick 单遍匹配所有关键字，
/// 找到即标记，一次扫描完成（原实现为每个关键字一次全表 LIKE 扫描）。
pub fn presence_index(
    db_path: &str,
    keywords: &[String],
    case_sensitive: bool,
    search_columns: &str,
    search_sheets: &str,
) -> Result<Vec<crate::excel_search::KeywordPresence>, String> {
    let conn = rusqlite::Connection::open(db_path)
        .map_err(|e| format!("无法打开数据库: {}", e))?;
    let _ = conn.busy_timeout(std::time::Duration::from_secs(5));
    let _ = ensure_indexes(&conn);

    let (extra_where, params_vec) = build_cell_filter(&conn, search_columns, search_sheets)?;
    let matcher = crate::excel_search::ac_build(keywords, case_sensitive);
    let empty_ids: Vec<usize> = keywords.iter().enumerate()
        .filter(|(_, k)| k.is_empty()).map(|(i, _)| i).collect();

    let sql = format!("SELECT c.col_value FROM cells c WHERE 1=1 {}", extra_where);
    let mut stmt = conn.prepare(&sql).map_err(|e| format!("准备语句失败: {}", e))?;

    let mut hit = vec![false; keywords.len()];
    let mut any_row = false;

    let params_refs: Vec<&dyn rusqlite::ToSql> = params_vec.iter().map(|b| b.as_ref()).collect();
    let mut rows = if params_refs.is_empty() {
        stmt.query([]).map_err(|e| format!("查询失败: {}", e))?
    } else {
        stmt.query(params_refs.as_slice()).map_err(|e| format!("查询失败: {}", e))?
    };

    while let Some(row) = rows.next().map_err(|e| format!("读取结果失败: {}", e))? {
        let v: String = row.get(0).map_err(|e| format!("读取单元格失败: {}", e))?;
        any_row = true;
        crate::excel_search::ac_scan_bool(&mut hit, &matcher, &v, case_sensitive);
    }
    if any_row {
        for &e in &empty_ids { hit[e] = true; }
    }

    Ok(keywords.iter().enumerate().map(|(i, kw)| crate::excel_search::KeywordPresence {
        keyword: kw.clone(),
        present: if hit[i] { "是".to_string() } else { "否".to_string() },
        source_sheet: String::new(),
    }).collect())
}
/// 清除索引（删除数据库文件）
pub fn clear_index(db_path: &str) -> Result<(), String> {
    if index_exists(db_path) {
        std::fs::remove_file(db_path).map_err(|e| format!("删除索引文件失败: {}", e))?;
        // WAL 模式可能产生 -wal/-shm 辅助文件，一并清理
        let _ = std::fs::remove_file(format!("{}-wal", db_path));
        let _ = std::fs::remove_file(format!("{}-shm", db_path));
    }
    Ok(())
}

// ============================================================
// 测试
// ============================================================

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn test_init_schema() {
        let conn = rusqlite::Connection::open_in_memory().unwrap();
        init_schema(&conn).unwrap();

        let count: i64 = conn
            .query_row("SELECT COUNT(*) FROM indexed_files", [], |row| row.get(0))
            .unwrap();
        assert_eq!(count, 0);

        let count: i64 = conn
            .query_row("SELECT COUNT(*) FROM cells", [], |row| row.get(0))
            .unwrap();
        assert_eq!(count, 0);
    }

    #[test]
    fn test_index_and_search() {
        let conn = rusqlite::Connection::open_in_memory().unwrap();
        init_schema(&conn).unwrap();

        conn.execute(
            "INSERT INTO indexed_files VALUES (?1, ?2, ?3, ?4, ?5)",
            rusqlite::params!["/test/file.xlsx", "file.xlsx", 1000i64, 1234567890i64, 1234567890i64],
        )
        .unwrap();

        conn.execute(
            "INSERT INTO cells (file_path, file_name, sheet_name, row_number, col_name, col_value, col_index, file_size, modified) VALUES (?1, ?2, ?3, ?4, ?5, ?6, ?7, ?8, ?9)",
            rusqlite::params![
                "/test/file.xlsx",
                "file.xlsx",
                "Sheet1",
                2i32,
                "姓名",
                "张三",
                0i32,
                1000i64,
                1234567890i64
            ],
        )
        .unwrap();

        conn.execute(
            "INSERT INTO cells (file_path, file_name, sheet_name, row_number, col_name, col_value, col_index, file_size, modified) VALUES (?1, ?2, ?3, ?4, ?5, ?6, ?7, ?8, ?9)",
            rusqlite::params![
                "/test/file.xlsx",
                "file.xlsx",
                "Sheet1",
                2i32,
                "住院号",
                "ZY001",
                1i32,
                1000i64,
                1234567890i64
            ],
        )
        .unwrap();

        let count: i64 = conn
            .query_row(
                "SELECT COUNT(*) FROM cells WHERE col_value LIKE '%' || ?1 || '%'",
                rusqlite::params!["张三"],
                |row| row.get(0),
            )
            .unwrap();
        assert_eq!(count, 1);

        let count: i64 = conn
            .query_row(
                "SELECT COUNT(*) FROM cells WHERE lower(col_value) LIKE '%' || lower(?1) || '%'",
                rusqlite::params!["张三"],
                |row| row.get(0),
            )
            .unwrap();
        assert_eq!(count, 1);
    }

    /// 手动基准：复现用户真实场景（源文件 178MB G1:G110000 读关键字，目标文件建索引，判断是否出现）
    /// 运行：cargo test --release -- --ignored --nocapture bench_user_scenario
    #[test]
    #[ignore]
    fn bench_user_scenario() {
        use std::time::Instant;

        let source = r"D:\正式1\004-收费项目收入统计2026年.xlsx";
        let target = r"D:\正式1\2026\2026年患者检查汇总.xlsx";
        let sheet = "1月";
        let range = "G1:G110000";

        if !std::path::Path::new(source).exists() || !std::path::Path::new(target).exists() {
            eprintln!("[bench] 文件不存在，跳过");
            return;
        }

        // ---- 1. 读源文件关键字（生产路径：轻量读取器 + 回退 calamine）----
        let t = Instant::now();
        let kw_link = match crate::excel_search::read_keywords_with_link(source, sheet, range, "") {
            Ok(v) => v,
            Err(e) => {
                eprintln!("[bench] read_keywords_with_link 失败: {}，改用 read_cells_from_range", e);
                crate::excel_search::read_cells_from_range(source, sheet, range)
                    .unwrap_or_else(|e2| { eprintln!("[bench] read_cells_from_range 也失败: {}", e2); Vec::new() })
                    .into_iter()
                    .map(|v| (v, String::new(), String::new()))
                    .collect()
            }
        };
        eprintln!("[bench] 读关键字 {} 个 耗时 {:?}", kw_link.len(), t.elapsed());
        if kw_link.is_empty() {
            eprintln!("[bench] 没有读到关键字，终止");
            return;
        }

        // ---- 2. 去重（与 lib.rs batch_search_excel 相同逻辑）----
        let mut dedup: Vec<(String, String, String)> = Vec::new();
        let mut seen = std::collections::HashSet::new();
        for p in &kw_link {
            if seen.insert((p.0.clone(), p.1.clone())) {
                dedup.push(p.clone());
            }
        }
        let keywords: Vec<String> = dedup.iter().map(|(k, _, _)| k.clone()).collect();
        eprintln!("[bench] 去重后关键字 {} 个 (重复 {})", keywords.len(), kw_link.len() - dedup.len());

        // ---- 3. 构建目标文件索引 ----
        let db_path = std::env::temp_dir().join("bench_user_scenario.db");
        let db_str = db_path.to_string_lossy().to_string();
        let _ = std::fs::remove_file(&db_path);
        let _ = std::fs::remove_file(format!("{}-wal", db_str));
        let _ = std::fs::remove_file(format!("{}-shm", db_str));

        let t = Instant::now();
        let conn = open_index(&db_str).unwrap();
        conn.execute_batch("DELETE FROM cells; DELETE FROM indexed_files;").unwrap();
        let paths = collect_excel_paths_with_mtime(target, 1);
        for (p, _) in &paths {
            match index_single_file(&conn, p) {
                Ok(cells) => eprintln!("[bench] 索引 {}: {} 单元格", p.display(), cells),
                Err(e) => eprintln!("[bench] 索引 {} 失败: {}", p.display(), e),
            }
        }
        let _ = conn.execute_batch("PRAGMA wal_checkpoint(TRUNCATE);");
        let cell_count: i64 = conn.query_row("SELECT COUNT(*) FROM cells", [], |r| r.get(0)).unwrap_or(0);
        eprintln!("[bench] 建索引耗时 {:?}, cells 共 {} 行", t.elapsed(), cell_count);

        // ---- 3.4 诊断：contains vs AC 差异来源 ----
        {
            let matcher2 = crate::excel_search::ac_build(&keywords, false);
            let mut ac_set = std::collections::HashSet::new();
            let mut contains_set = std::collections::HashSet::new();
            let files_diag = crate::excel_search::read_all_excel_files(&[target.to_string()], 1).unwrap_or_default();
            for file in &files_diag {
                for sheet in &file.sheets {
                    if sheet.headers.len() <= 3 { continue; }
                    let d_col = sheet.headers[3].clone();
                    for row in &sheet.rows {
                        if let Some(v) = row.get(&d_col) {
                            let lv = v.to_lowercase();
                            for (i, kw) in keywords.iter().enumerate() {
                                if lv.contains(&kw.to_lowercase()) { contains_set.insert(i); }
                            }
                            let mut hits = vec![false; keywords.len()];
                            crate::excel_search::ac_scan_bool(&mut hits, &matcher2, v, false);
                            for (i, &h) in hits.iter().enumerate() { if h { ac_set.insert(i); } }
                        }
                    }
                }
            }
            let diff: Vec<usize> = contains_set.difference(&ac_set).copied().collect();
            eprintln!("[diag] contains命中 {} 个, AC命中 {} 个, 差 {} 个", contains_set.len(), ac_set.len(), diff.len());
            for i in diff.iter().take(20) {
                eprintln!("[diag] AC漏掉的关键字: {:?}", keywords[*i]);
            }
        }

        // ---- 3.5 旧版 LIKE baseline（逐关键字 EXISTS LIKE，模拟改造前 presence_index）----
        let t = Instant::now();
        let mut like_hit = 0usize;
        {
            let conn2 = rusqlite::Connection::open(&db_str).unwrap();
            let _ = conn2.busy_timeout(std::time::Duration::from_secs(5));
            for kw in keywords.iter().take(800) {
                let sql = "SELECT 1 FROM cells c WHERE lower(c.col_value) LIKE '%' || lower(?1) || '%' AND (c.col_index IN (3)) LIMIT 1";
                let mut st = conn2.prepare(sql).unwrap();
                let exists = st.exists(rusqlite::params![kw]).unwrap_or(false);
                if exists { like_hit += 1; }
            }
        }
        eprintln!("[bench] 旧版LIKE baseline(抽样800) {} 关键字 耗时 {:?}, 命中 {}", keywords.len(), t.elapsed(), like_hit);

        // ---- 4. 判断模式：SQLite LIKE 路径（presence_index）----
        let t = Instant::now();
        let presence = presence_index(&db_str, &keywords, false, "D", "");
        match &presence {
            Ok(p) => eprintln!("[bench] presence_index(AC新) {} 关键字 耗时 {:?}, 命中 {}",
                keywords.len(), t.elapsed(), p.iter().filter(|x| x.present == "是").count()),
            Err(e) => eprintln!("[bench] presence_index 失败: {}", e),
        }

        // ---- 5. 判断模式：calamine 路径 C（count_keywords）----
        let t = Instant::now();
        let excel_files = crate::excel_search::read_all_excel_files(&[target.to_string()], 1);
        match &excel_files {
            Ok(files) => {
                eprintln!("[bench] calamine 读文件耗时 {:?}, {} 个文件", t.elapsed(), files.len());
                let t2 = Instant::now();
                let counts = crate::excel_search::count_keywords(files, &keywords, false, "D", "");
                eprintln!("[bench] count_keywords(AC新) {} 关键字 耗时 {:?}, 命中 {}",
                    keywords.len(), t2.elapsed(), counts.iter().filter(|c| c.count > 0).count());
            }
            Err(e) => eprintln!("[bench] calamine 读文件失败: {}", e),
        }

        // ---- 5.5 count_index（批量 JOIN）路径：统计模式生产路径 ----
        let t = Instant::now();
        let counts_idx = count_index(&db_str, &keywords, false, "D", "");
        match &counts_idx {
            Ok(c) => eprintln!("[bench] count_index(AC新) {} 关键字 耗时 {:?}, 命中 {}",
                keywords.len(), t.elapsed(), c.iter().filter(|x| x.count > 0).count()),
            Err(e) => eprintln!("[bench] count_index 失败: {}", e),
        }

        // ---- 6. 方案B：Aho-Corasick 单遍匹配（同 calamine 内存数据，逐单元格扫描）----
        let t = Instant::now();
        let ac = aho_corasick::AhoCorasickBuilder::new()
            .ascii_case_insensitive(true)
            .build(&keywords).expect("AC 构建失败");
        let build_t = t.elapsed();
        let t2 = Instant::now();
        let mut ac_hits = vec![false; keywords.len()];
        let excel_files2 = crate::excel_search::read_all_excel_files(&[target.to_string()], 1).unwrap_or_default();
        for file in &excel_files2 {
            for sheet in &file.sheets {
                // 复刻列过滤：指定列 D = 第 4 个表头（索引 3）
                if sheet.headers.len() <= 3 { continue; }
                let d_col = sheet.headers[3].clone();
                for row in &sheet.rows {
                    if let Some(v) = row.get(&d_col) {
                        for m in ac.find_overlapping_iter(v.as_bytes()) {
                            ac_hits[m.pattern().as_usize()] = true;
                        }
                    }
                }
            }
        }
        let scan_t = t2.elapsed();
        let hit_count = ac_hits.iter().filter(|x| **x).count();
        eprintln!("[bench] AC(方案B) 构建自动机 {:?}, 扫描 {:?}, 命中 {}", build_t, scan_t, hit_count);

        // ---- 7. 放大测试：合成 10 万关键字，验证 AC 构建与扫描伸缩性 ----
        let t = Instant::now();
        let big_kw: Vec<String> = (0..100_000).map(|i| format!("K{:07}", i)).collect();
        let ac_big = aho_corasick::AhoCorasickBuilder::new()
            .build(&big_kw).expect("AC 构建失败");
        let build_big = t.elapsed();
        let t2 = Instant::now();
        let mut big_hits = 0usize;
        let excel_files3 = crate::excel_search::read_all_excel_files(&[target.to_string()], 1).unwrap_or_default();
        for file in &excel_files3 {
            for sheet in &file.sheets {
                for row in &sheet.rows {
                    for v in row.values() {
                        big_hits += ac_big.find_overlapping_iter(v.as_bytes()).count();
                    }
                }
            }
        }
        eprintln!("[bench] AC 放大测试: 10万关键字 构建 {:?}, 扫描 51272 单元格 {:?}, 命中 {} 次",
            build_big, t2.elapsed(), big_hits);

        // ---- 清理 ----
        drop(conn);
        let _ = std::fs::remove_file(&db_path);
        let _ = std::fs::remove_file(format!("{}-wal", db_str));
        let _ = std::fs::remove_file(format!("{}-shm", db_str));
    }
}
