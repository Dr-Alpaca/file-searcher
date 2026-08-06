// ============================================================
// analyze.rs — 分析模式（面向医院财务）
//
// 提供三个分析工具，全部复用 SQLite 索引（cells 表）：
//   1. category_stats   快速分类统计
//      例：筛选 医生=张三，按 病人类别 分组，统计每类病人数、占比，
//          并可对若干数值字段求和（"张三医生的病人分几类、每类多少"）。
//   2. compare_dirs     双目录/文件对比
//      比较两个目录（或两个文件）的文件、工作表、列名差异，
//      定位"同样的数据两边字段对不上"的问题。
//   3. correlation / correlation_target  相关性分析
//      两列数值的 Pearson 相关系数；或给定目标列，找出与其
//      最相关的字段，辅助判断"营业额下降跟什么有关"。
// ============================================================

use rusqlite::{params, Connection};
use serde::{Deserialize, Serialize};
use std::collections::{HashMap, HashSet};

// ------------------------------------------------------------
// 公共工具
// ------------------------------------------------------------

fn open_conn(db_path: &str) -> Result<Connection, String> {
    let conn = Connection::open(db_path).map_err(|e| format!("无法打开索引数据库: {}", e))?;
    let _ = conn.busy_timeout(std::time::Duration::from_secs(5));
    Ok(conn)
}

/// 把用户输入的字段（列名或列字母，如 G）解析成索引里实际存的列名
fn resolve_col_name(conn: &Connection, raw: &str) -> Result<String, String> {
    let t = raw.trim();
    if t.is_empty() {
        return Err("字段名不能为空".into());
    }
    {
        let mut stmt = conn
            .prepare("SELECT DISTINCT col_name FROM cells WHERE lower(col_name) = lower(?1) AND col_name <> '' LIMIT 1")
            .map_err(|e| format!("查询字段失败: {}", e))?;
        let mut rows = stmt
            .query_map(params![t], |r| r.get::<_, String>(0))
            .map_err(|e| format!("查询字段失败: {}", e))?;
        if let Some(Ok(name)) = rows.next() {
            return Ok(name);
        }
    }
    // 列字母：A→第0列
    if let Some(idx) = crate::excel_search::column_letter_to_index(t) {
        let mut stmt = conn
            .prepare("SELECT DISTINCT col_name FROM cells WHERE col_index = ?1 AND col_name <> '' LIMIT 1")
            .map_err(|e| format!("查询字段失败: {}", e))?;
        let mut rows = stmt
            .query_map(params![idx as i32], |r| r.get::<_, String>(0))
            .map_err(|e| format!("查询字段失败: {}", e))?;
        if let Some(Ok(name)) = rows.next() {
            return Ok(name);
        }
    }
    Err(format!("在索引中找不到字段「{}」（请确认列名或列字母正确）", t))
}

/// 判断中文字符（用于排除"2026年1月"这类非金额文本）
fn is_cjk(c: char) -> bool {
    matches!(c as u32, 0x3400..=0x4DBF | 0x4E00..=0x9FFF | 0xF900..=0xFAFF)
}

/// 把 Excel 单元格文本解析成数字（支持 1,200.50 / ￥1,200 / 1,200元 / (1,200) 负数）
fn parse_money(s: &str) -> Option<f64> {
    let mut t = s.trim().to_string();
    if t.is_empty() {
        return None;
    }
    t = t.replace(&['￥', '¥', '$', ',', ' ', '\u{00A0}'], "");
    for unit in ["元", "圆", "块"] {
        if t.ends_with(unit) {
            t.truncate(t.len() - unit.len());
            break;
        }
    }
    if t.is_empty() || t.chars().any(is_cjk) {
        return None;
    }
    let neg = t.starts_with('(') && t.ends_with(')');
    let cleaned: String = t
        .chars()
        .filter(|c| c.is_ascii_digit() || *c == '.' || *c == '-' || *c == '+' || *c == 'e' || *c == 'E')
        .collect();
    if !cleaned.chars().any(|c| c.is_ascii_digit()) {
        return None;
    }
    let v: f64 = cleaned.parse().ok()?;
    Some(if neg { -v } else { v })
}

/// Pearson 相关系数；常数列返回 NaN
fn pearson(a: &[f64], b: &[f64]) -> f64 {
    let n = a.len() as f64;
    let ma = a.iter().sum::<f64>() / n;
    let mb = b.iter().sum::<f64>() / n;
    let mut sxy = 0.0;
    let mut sxx = 0.0;
    let mut syy = 0.0;
    for i in 0..a.len() {
        let dx = a[i] - ma;
        let dy = b[i] - mb;
        sxy += dx * dy;
        sxx += dx * dx;
        syy += dy * dy;
    }
    if sxx == 0.0 || syy == 0.0 {
        return f64::NAN;
    }
    sxy / (sxx.sqrt() * syy.sqrt())
}

// ------------------------------------------------------------
// 1. 快速分类统计
// ------------------------------------------------------------

#[derive(Debug, Deserialize)]
pub struct CategoryStatsConfig {
    pub root_dirs: Vec<String>,
    pub search_depth: Option<usize>,
    pub filter_field: String,
    pub filter_value: String,
    pub category_field: String,
    pub sum_fields: Vec<String>,
}

#[derive(Debug, Serialize, Clone)]
pub struct FieldSum {
    pub field: String,
    pub sum: f64,
    pub value_count: u64,
}

#[derive(Debug, Serialize, Clone)]
pub struct CategoryStat {
    pub category: String,
    pub row_count: u64,
    pub percent: f64,
    pub sums: Vec<FieldSum>,
}

#[derive(Debug, Serialize, Clone)]
pub struct CategoryStatsResult {
    pub filter_desc: String,
    pub category_field: String,
    pub total_rows: u64,
    pub stats: Vec<CategoryStat>,
}

pub fn category_stats(db_path: &str, cfg: &CategoryStatsConfig) -> Result<CategoryStatsResult, String> {
    let conn = open_conn(db_path)?;
    let category_field = resolve_col_name(&conn, &cfg.category_field)?;
    let filter_field = cfg.filter_field.trim().to_string();
    let filter_value = cfg.filter_value.trim().to_string();
    let has_filter = !filter_field.is_empty() && !filter_value.is_empty();
    let resolved_filter = if has_filter {
        Some(resolve_col_name(&conn, &filter_field)?)
    } else {
        None
    };

    let filter_desc = if has_filter {
        format!("{} = {}", filter_field, filter_value)
    } else {
        "全部数据".to_string()
    };

    // 筛选后总行数（每 文件+表+行号 为一行）
    let total_rows: i64 = if let Some(ff) = &resolved_filter {
        conn.query_row(
            "SELECT COUNT(DISTINCT file_path || char(1) || sheet_name || char(1) || row_number)
             FROM cells WHERE col_name = ?1 AND col_value = ?2",
            params![ff, filter_value],
            |r| r.get(0),
        )
        .map_err(|e| format!("统计总行数失败: {}", e))?
    } else {
        conn.query_row(
            "SELECT COUNT(DISTINCT file_path || char(1) || sheet_name || char(1) || row_number) FROM cells",
            [],
            |r| r.get(0),
        )
        .map_err(|e| format!("统计总行数失败: {}", e))?
    };

    // 分类计数（最多返回 500 类）
    let mut cat_counts: Vec<(String, i64)> = Vec::new();
    if let Some(ff) = &resolved_filter {
        let mut stmt = conn
            .prepare(
                "SELECT c.col_value, COUNT(DISTINCT c.file_path || char(1) || c.sheet_name || char(1) || c.row_number)
                 FROM cells c
                 JOIN cells f ON f.file_path = c.file_path AND f.sheet_name = c.sheet_name AND f.row_number = c.row_number
                 WHERE c.col_name = ?1 AND f.col_name = ?2 AND f.col_value = ?3
                 GROUP BY c.col_value ORDER BY 2 DESC LIMIT 500",
            )
            .map_err(|e| format!("准备分类统计失败: {}", e))?;
        let mut rows = stmt
            .query_map(params![category_field, ff, filter_value], |r| {
                Ok((r.get::<_, Option<String>>(0)?, r.get::<_, i64>(1)?))
            })
            .map_err(|e| format!("执行分类统计失败: {}", e))?;
        while let Some(row) = rows.next() {
            let (v, c) = row.map_err(|e| format!("读取分类统计失败: {}", e))?;
            cat_counts.push((v.unwrap_or_default(), c));
        }
    } else {
        let mut stmt = conn
            .prepare(
                "SELECT col_value, COUNT(DISTINCT file_path || char(1) || sheet_name || char(1) || row_number)
                 FROM cells WHERE col_name = ?1 GROUP BY col_value ORDER BY 2 DESC LIMIT 500",
            )
            .map_err(|e| format!("准备分类统计失败: {}", e))?;
        let mut rows = stmt
            .query_map(params![category_field], |r| {
                Ok((r.get::<_, Option<String>>(0)?, r.get::<_, i64>(1)?))
            })
            .map_err(|e| format!("执行分类统计失败: {}", e))?;
        while let Some(row) = rows.next() {
            let (v, c) = row.map_err(|e| format!("读取分类统计失败: {}", e))?;
            cat_counts.push((v.unwrap_or_default(), c));
        }
    }

    // 求和字段：按分类累积
    let mut resolved_sums: Vec<String> = Vec::new();
    for f in &cfg.sum_fields {
        resolved_sums.push(resolve_col_name(&conn, f)?);
    }
    let mut sum_map: HashMap<String, Vec<FieldSum>> = HashMap::new();
    if !resolved_sums.is_empty() {
        for (i, sf) in resolved_sums.iter().enumerate() {
            let (sql, p): (String, Vec<rusqlite::types::Value>) = if let Some(ff) = &resolved_filter {
                (
                    "SELECT c.col_value, s.col_value
                     FROM cells c
                     JOIN cells f ON f.file_path = c.file_path AND f.sheet_name = c.sheet_name AND f.row_number = c.row_number
                     JOIN cells s ON s.file_path = c.file_path AND s.sheet_name = c.sheet_name AND s.row_number = c.row_number
                     WHERE c.col_name = ?1 AND f.col_name = ?2 AND f.col_value = ?3 AND s.col_name = ?4"
                        .to_string(),
                    vec![
                        rusqlite::types::Value::Text(category_field.clone()),
                        rusqlite::types::Value::Text(ff.clone()),
                        rusqlite::types::Value::Text(filter_value.clone()),
                        rusqlite::types::Value::Text(sf.clone()),
                    ],
                )
            } else {
                (
                    "SELECT c.col_value, s.col_value
                     FROM cells c
                     JOIN cells s ON s.file_path = c.file_path AND s.sheet_name = c.sheet_name AND s.row_number = c.row_number
                     WHERE c.col_name = ?1 AND s.col_name = ?2"
                        .to_string(),
                    vec![
                        rusqlite::types::Value::Text(category_field.clone()),
                        rusqlite::types::Value::Text(sf.clone()),
                    ],
                )
            };
            let mut stmt = conn.prepare(&sql).map_err(|e| format!("准备求和统计失败: {}", e))?;
            let mut rows = stmt
                .query_map(rusqlite::params_from_iter(p.iter()), |r| {
                    Ok((r.get::<_, Option<String>>(0)?, r.get::<_, Option<String>>(1)?))
                })
                .map_err(|e| format!("执行求和统计失败: {}", e))?;
            let mut acc: HashMap<String, (f64, u64)> = HashMap::new();
            while let Some(row) = rows.next() {
                let (cat, val) = row.map_err(|e| format!("读取求和统计失败: {}", e))?;
                let cat = cat.unwrap_or_default();
                let v = val.unwrap_or_default();
                if let Some(num) = parse_money(&v) {
                    let e = acc.entry(cat).or_insert((0.0, 0));
                    e.0 += num;
                    e.1 += 1;
                }
            }
            let field_name = cfg.sum_fields[i].trim().to_string();
            for (cat, (sum, cnt)) in acc {
                sum_map
                    .entry(cat)
                    .or_default()
                    .push(FieldSum { field: field_name.clone(), sum, value_count: cnt });
            }
        }
    }

    let stats = cat_counts
        .into_iter()
        .map(|(cat, cnt)| {
            let display = if cat.is_empty() { "(空)".to_string() } else { cat.clone() };
            let sums = sum_map.get(&cat).cloned().unwrap_or_default();
            CategoryStat {
                category: display,
                row_count: cnt as u64,
                percent: if total_rows > 0 {
                    (cnt as f64 * 10000.0 / total_rows as f64).round() / 100.0
                } else {
                    0.0
                },
                sums,
            }
        })
        .collect();

    Ok(CategoryStatsResult {
        filter_desc,
        category_field,
        total_rows: total_rows as u64,
        stats,
    })
}

// ------------------------------------------------------------
// 2. 双目录/文件对比
// ------------------------------------------------------------

#[derive(Debug, Deserialize)]
pub struct CompareDirsConfig {
    pub dir_a: String,
    pub dir_b: String,
    pub search_depth: Option<usize>,
}

#[derive(Debug, Serialize, Clone)]
pub struct CompareFileInfo {
    pub file_name: String,
    pub file_path: String,
    pub row_count: u64,
}

#[derive(Debug, Serialize, Clone)]
pub struct CompareCommonFile {
    pub file_name: String,
    pub rows_a: u64,
    pub rows_b: u64,
    pub sheets_only_a: Vec<String>,
    pub sheets_only_b: Vec<String>,
    pub cols_only_a: Vec<String>,
    pub cols_only_b: Vec<String>,
}

#[derive(Debug, Serialize, Clone)]
pub struct CompareResult {
    pub dir_a: String,
    pub dir_b: String,
    pub files_only_a: Vec<CompareFileInfo>,
    pub files_only_b: Vec<CompareFileInfo>,
    pub common_files: Vec<CompareCommonFile>,
}

struct DbProfile {
    files: HashMap<String, (String, u64)>, // file_name -> (file_path, row_count)
    file_sheets: HashMap<String, HashSet<String>>,
    sheet_cols: HashMap<(String, String), HashSet<String>>,
}

fn profile_db(conn: &Connection) -> Result<DbProfile, String> {
    let mut files: HashMap<String, (String, u64)> = HashMap::new();
    let mut file_sheets: HashMap<String, HashSet<String>> = HashMap::new();
    let mut sheet_cols: HashMap<(String, String), HashSet<String>> = HashMap::new();

    {
        let mut stmt = conn
            .prepare("SELECT file_name, file_path, sheet_name, row_number FROM cells")
            .map_err(|e| format!("读取索引失败: {}", e))?;
        let mut rows = stmt
            .query_map([], |r| {
                Ok((
                    r.get::<_, String>(0)?,
                    r.get::<_, String>(1)?,
                    r.get::<_, String>(2)?,
                    r.get::<_, i64>(3)?,
                ))
            })
            .map_err(|e| format!("读取索引失败: {}", e))?;
        while let Some(row) = rows.next() {
            let (fname, fpath, sheet, _row) = row.map_err(|e| format!("读取索引失败: {}", e))?;
            files.entry(fname.clone()).or_insert_with(|| (fpath.clone(), 0u64));
            file_sheets.entry(fname.clone()).or_insert_with(HashSet::new).insert(sheet.clone());
        }
    }
    {
        let mut stmt = conn
            .prepare("SELECT file_name, COUNT(DISTINCT sheet_name || char(1) || row_number) FROM cells GROUP BY file_name")
            .map_err(|e| format!("统计行数失败: {}", e))?;
        let mut rows = stmt
            .query_map([], |r| Ok((r.get::<_, String>(0)?, r.get::<_, i64>(1)?)))
            .map_err(|e| format!("统计行数失败: {}", e))?;
        while let Some(row) = rows.next() {
            let (fname, cnt) = row.map_err(|e| format!("统计行数失败: {}", e))?;
            if let Some(e) = files.get_mut(&fname) {
                e.1 = cnt as u64;
            }
        }
    }
    {
        let mut stmt = conn
            .prepare("SELECT DISTINCT file_name, sheet_name, col_name FROM cells WHERE col_name <> ''")
            .map_err(|e| format!("读取列名失败: {}", e))?;
        let mut rows = stmt
            .query_map([], |r| {
                Ok((
                    r.get::<_, String>(0)?,
                    r.get::<_, String>(1)?,
                    r.get::<_, String>(2)?,
                ))
            })
            .map_err(|e| format!("读取列名失败: {}", e))?;
        while let Some(row) = rows.next() {
            let (fname, sheet, col) = row.map_err(|e| format!("读取列名失败: {}", e))?;
            sheet_cols.entry((fname, sheet)).or_insert_with(HashSet::new).insert(col);
        }
    }
    Ok(DbProfile { files, file_sheets, sheet_cols })
}

pub fn compare_dirs(db_a: &str, db_b: &str, cfg: &CompareDirsConfig) -> Result<CompareResult, String> {
    let conn_a = open_conn(db_a)?;
    let conn_b = open_conn(db_b)?;
    let pa = profile_db(&conn_a)?;
    let pb = profile_db(&conn_b)?;

    let files_a: HashSet<&String> = pa.files.keys().collect();
    let files_b: HashSet<&String> = pb.files.keys().collect();

    let mut files_only_a: Vec<CompareFileInfo> = files_a
        .difference(&files_b)
        .filter_map(|f| {
            pa.files.get(*f).map(|(path, rows)| CompareFileInfo {
                file_name: (*f).clone(),
                file_path: path.clone(),
                row_count: *rows,
            })
        })
        .collect();
    files_only_a.sort_by(|x, y| x.file_name.cmp(&y.file_name));

    let mut files_only_b: Vec<CompareFileInfo> = files_b
        .difference(&files_a)
        .filter_map(|f| {
            pb.files.get(*f).map(|(path, rows)| CompareFileInfo {
                file_name: (*f).clone(),
                file_path: path.clone(),
                row_count: *rows,
            })
        })
        .collect();
    files_only_b.sort_by(|x, y| x.file_name.cmp(&y.file_name));

    let mut common: Vec<&String> = files_a.intersection(&files_b).cloned().collect();
    common.sort();
    let mut common_files = Vec::new();
    for f in common {
        let sheets_a = pa.file_sheets.get(f).cloned().unwrap_or_default();
        let sheets_b = pb.file_sheets.get(f).cloned().unwrap_or_default();
        let mut sheets_only_a: Vec<String> = sheets_a.difference(&sheets_b).cloned().collect();
        let mut sheets_only_b: Vec<String> = sheets_b.difference(&sheets_a).cloned().collect();
        sheets_only_a.sort();
        sheets_only_b.sort();

        let mut cols_only_a: Vec<String> = Vec::new();
        let mut cols_only_b: Vec<String> = Vec::new();
        for s in sheets_a.intersection(&sheets_b) {
            let key = ((*f).clone(), s.clone());
            let ca = pa.sheet_cols.get(&key).cloned().unwrap_or_default();
            let cb = pb.sheet_cols.get(&key).cloned().unwrap_or_default();
            for c in ca.difference(&cb) {
                if !cols_only_a.contains(c) {
                    cols_only_a.push(c.clone());
                }
            }
            for c in cb.difference(&ca) {
                if !cols_only_b.contains(c) {
                    cols_only_b.push(c.clone());
                }
            }
        }
        cols_only_a.sort();
        cols_only_b.sort();

        common_files.push(CompareCommonFile {
            file_name: (*f).clone(),
            rows_a: pa.files.get(f).map(|e| e.1).unwrap_or(0),
            rows_b: pb.files.get(f).map(|e| e.1).unwrap_or(0),
            sheets_only_a,
            sheets_only_b,
            cols_only_a,
            cols_only_b,
        });
    }

    Ok(CompareResult {
        dir_a: cfg.dir_a.clone(),
        dir_b: cfg.dir_b.clone(),
        files_only_a,
        files_only_b,
        common_files,
    })
}

// ------------------------------------------------------------
// 3. 相关性分析
// ------------------------------------------------------------

#[derive(Debug, Deserialize)]
pub struct CorrelationConfig {
    pub root_dirs: Vec<String>,
    pub search_depth: Option<usize>,
    pub col_a: String,
    pub col_b: String,
}

#[derive(Debug, Serialize, Clone)]
pub struct CorrelationResult {
    pub col_a: String,
    pub col_b: String,
    pub pair_count: u64,
    pub pearson_r: Option<f64>,
    pub r2: Option<f64>,
    pub mean_a: f64,
    pub mean_b: f64,
    pub note: String,
}

fn load_two_columns(conn: &Connection, col_a: &str, col_b: &str) -> Result<(Vec<f64>, Vec<f64>), String> {
    let mut stmt = conn
        .prepare(
            "SELECT a.col_value, b.col_value FROM cells a
             JOIN cells b ON b.file_path = a.file_path AND b.sheet_name = a.sheet_name AND b.row_number = a.row_number
             WHERE a.col_name = ?1 AND b.col_name = ?2",
        )
        .map_err(|e| format!("准备相关查询失败: {}", e))?;
    let mut rows = stmt
        .query_map(params![col_a, col_b], |r| {
            Ok((r.get::<_, Option<String>>(0)?, r.get::<_, Option<String>>(1)?))
        })
        .map_err(|e| format!("执行相关查询失败: {}", e))?;
    let mut va = Vec::new();
    let mut vb = Vec::new();
    while let Some(row) = rows.next() {
        let (x, y) = row.map_err(|e| format!("读取相关查询失败: {}", e))?;
        if let (Some(xv), Some(yv)) = (parse_money(&x.unwrap_or_default()), parse_money(&y.unwrap_or_default())) {
            va.push(xv);
            vb.push(yv);
        }
    }
    Ok((va, vb))
}

fn describe_correlation(r: f64) -> String {
    let a = r.abs();
    let strength = if a >= 0.8 {
        "强相关"
    } else if a >= 0.5 {
        "中等相关"
    } else if a >= 0.3 {
        "弱相关"
    } else {
        "几乎无线性相关"
    };
    let dir = if r > 0.0 { "正向" } else { "负向" };
    format!("{}，{}（r={:.2}）", dir, strength, r)
}

pub fn correlation(db_path: &str, cfg: &CorrelationConfig) -> Result<CorrelationResult, String> {
    let conn = open_conn(db_path)?;
    let col_a = resolve_col_name(&conn, &cfg.col_a)?;
    let col_b = resolve_col_name(&conn, &cfg.col_b)?;
    if col_a == col_b {
        return Err("两列不能是同一个字段".into());
    }
    let (va, vb) = load_two_columns(&conn, &col_a, &col_b)?;
    let pair_count = va.len() as u64;
    if pair_count < 2 {
        return Ok(CorrelationResult {
            col_a: col_a.clone(),
            col_b: col_b.clone(),
            pair_count,
            pearson_r: None,
            r2: None,
            mean_a: 0.0,
            mean_b: 0.0,
            note: "两列都有数值的行不足 2 行，无法计算相关系数".to_string(),
        });
    }
    let r = pearson(&va, &vb);
    let mean_a = va.iter().sum::<f64>() / va.len() as f64;
    let mean_b = vb.iter().sum::<f64>() / vb.len() as f64;
    let note = if r.is_nan() {
        "其中一列数值没有变化（常数列），无法计算相关系数".to_string()
    } else {
        describe_correlation(r)
    };
    Ok(CorrelationResult {
        col_a: col_a.clone(),
        col_b: col_b.clone(),
        pair_count,
        pearson_r: if r.is_nan() { None } else { Some(r) },
        r2: if r.is_nan() { None } else { Some(r * r) },
        mean_a,
        mean_b,
        note,
    })
}

#[derive(Debug, Deserialize)]
pub struct CorrelationTargetConfig {
    pub root_dirs: Vec<String>,
    pub search_depth: Option<usize>,
    pub target_col: String,
    pub max_columns: Option<usize>,
}

#[derive(Debug, Serialize, Clone)]
pub struct PairCorrelation {
    pub field: String,
    pub pair_count: u64,
    pub pearson_r: f64,
    pub r2: f64,
}

pub fn correlation_target(db_path: &str, cfg: &CorrelationTargetConfig) -> Result<Vec<PairCorrelation>, String> {
    let conn = open_conn(db_path)?;
    let target = resolve_col_name(&conn, &cfg.target_col)?;
    let max_cols = cfg.max_columns.unwrap_or(40);
    let mut results = find_correlated_fields(&conn, &target, max_cols)?;
    results.truncate(15);
    Ok(results)
}

/// 核心扫描：找出与目标列最相关的字段（按 |r| 降序返回）
/// 供「找相关字段」与「建议模式」共用，避免两处重复逻辑。
/// 思路：其它字段按出现次数从多到少取前 N 个（数据多的字段更可信），
/// 再与目标列逐对计算 Pearson 相关系数。
fn find_correlated_fields(conn: &Connection, target: &str, max_cols: usize) -> Result<Vec<PairCorrelation>, String> {
    let cols: Vec<(String, i64)> = conn
        .prepare(
            "SELECT col_name, COUNT(*) AS n FROM cells
             WHERE col_name <> '' AND col_name <> ?1
             GROUP BY col_name ORDER BY n DESC LIMIT ?2",
        )
        .map_err(|e| format!("读取字段列表失败: {}", e))?
        .query_map(params![target, max_cols as i64], |r| {
            Ok((r.get::<_, String>(0)?, r.get::<_, i64>(1)?))
        })
        .map_err(|e| format!("读取字段列表失败: {}", e))?
        .collect::<Result<Vec<_>, _>>()
        .map_err(|e| format!("读取字段列表失败: {}", e))?;

    let mut results = Vec::new();
    for (col, _n) in cols {
        let (va, vb) = load_two_columns(conn, target, &col)?;
        if va.len() < 3 {
            continue;
        }
        let r = pearson(&va, &vb);
        if r.is_nan() {
            continue;
        }
        results.push(PairCorrelation {
            field: col,
            pair_count: va.len() as u64,
            pearson_r: r,
            r2: r * r,
        });
    }
    results.sort_by(|x, y| {
        y.pearson_r
            .abs()
            .partial_cmp(&x.pearson_r.abs())
            .unwrap_or(std::cmp::Ordering::Equal)
    });
    Ok(results)
}


// ------------------------------------------------------------
// 4. 建议模式（阶段3：医院财务"指标提升建议"引擎）
//    用户输入"想提升的指标"（如 营业额/门诊收入/检查人次）+ 数据范围，
//    软件像财务分析师一样综合分析：
//      1. 目标指标整体画像（合计 / 均值 / 有效行 / 空值率）
//      2. 与目标强相关的字段 → 正/负向数值杠杆建议（精确关系）
//      3. 按分类字段（科室/病人类别/医生…）看贡献集中度 → 重点类别建议
//      4. 分类每行均值偏离度（模糊关系）→ 高/低效类别对比建议
//      5. 数据质量警告（空值率高 / 样本不足）
//    全部是纯算法 + 本地 SQLite 索引，无需联网、无外部模型，开箱即用。
// ------------------------------------------------------------

#[derive(Debug, Deserialize)]
pub struct RecommendationConfig {
    pub root_dirs: Vec<String>,
    pub search_depth: Option<usize>,
    pub target_col: String,
    pub max_columns: Option<usize>,
}

/// 与目标列相关的一个字段的完整画像与建议
#[derive(Debug, Serialize, Clone)]
pub struct RelatedFieldInfo {
    pub field: String,
    pub pearson_r: f64,
    pub r2: f64,
    pub pair_count: u64,
    pub field_mean: f64,
    pub empty_rate: f64,
    pub direction: String,
    pub strength: String,
    pub advice: String,
}

/// 单个分类的贡献画像（行数 / 金额合计 / 占比 / 每行均值）
#[derive(Debug, Serialize, Clone)]
pub struct CategoryShare {
    pub category: String,
    pub row_count: u64,
    pub sum: f64,
    pub share: f64,
    pub avg: f64,
}

/// 按某个分类字段看目标指标的贡献集中度与均值偏离
#[derive(Debug, Serialize, Clone)]
pub struct CategoryInsight {
    pub field: String,
    pub top: Vec<CategoryShare>,
    pub top_category: String,
    pub top_share: f64,
    pub insight: String,
}

#[derive(Debug, Serialize, Clone)]
pub struct RecommendationResult {
    pub target: String,
    pub target_sum: f64,
    pub target_mean: f64,
    pub target_valid_rows: u64,
    pub total_rows: u64,
    pub empty_rate: f64,
    pub summary: String,
    pub related_fields: Vec<RelatedFieldInfo>,
    pub category_insights: Vec<CategoryInsight>,
    pub warnings: Vec<String>,
    pub suggestions: Vec<String>,
}

/// 建议模式里自动尝试的分类维度（医院财务常见分组口径）
const RECOMMEND_CATEGORY_CANDIDATES: &[&str] = &[
    "科室", "病人类别", "医生", "支付方式", "医保类型", "结算方式",
    "收费项目", "项目类别", "项目名称", "类别", "病种", "性别",
];

/// 统计索引里共有多少行（不同 文件+表+行号 去重）
fn distinct_row_count(conn: &Connection) -> Result<u64, String> {
    let n: i64 = conn
        .query_row(
            "SELECT COUNT(DISTINCT file_path || char(1) || sheet_name || char(1) || row_number) FROM cells",
            [],
            |r| r.get(0),
        )
        .map_err(|e| format!("统计总行数失败: {}", e))?;
    Ok(n as u64)
}

/// 目标列整体画像：合计 / 均值 / 有效数值行数 / 空值率（1 - 有效行/总行）
fn profile_target(conn: &Connection, target: &str, total_rows: u64) -> Result<(f64, f64, u64, f64), String> {
    let mut stmt = conn
        .prepare("SELECT col_value FROM cells WHERE col_name = ?1")
        .map_err(|e| format!("读取目标列失败: {}", e))?;
    let mut rows = stmt
        .query_map(params![target], |r| r.get::<_, String>(0))
        .map_err(|e| format!("读取目标列失败: {}", e))?;
    let mut sum = 0.0;
    let mut valid = 0u64;
    while let Some(v) = rows.next() {
        let v = v.map_err(|e| format!("读取目标列失败: {}", e))?;
        if let Some(num) = parse_money(&v) {
            sum += num;
            valid += 1;
        }
    }
    let mean = if valid > 0 { sum / valid as f64 } else { 0.0 };
    let empty_rate = if total_rows > 0 { 1.0 - valid as f64 / total_rows as f64 } else { 1.0 };
    Ok((sum, mean, valid, empty_rate))
}

/// 统计某字段全局空值率（1 - 有值行数 / 总行数）
fn field_empty_rate(conn: &Connection, field: &str, total_rows: u64) -> Result<f64, String> {
    let n: i64 = conn
        .query_row(
            "SELECT COUNT(*) FROM cells WHERE col_name = ?1 AND col_value <> ''",
            params![field],
            |r| r.get(0),
        )
        .map_err(|e| format!("统计空值率失败: {}", e))?;
    Ok(if total_rows > 0 { 1.0 - n as f64 / total_rows as f64 } else { 1.0 })
}

/// 某字段的数值均值（只统计能解析成数字的单元格）
fn field_mean(conn: &Connection, field: &str) -> Result<f64, String> {
    let mut stmt = conn
        .prepare("SELECT col_value FROM cells WHERE col_name = ?1")
        .map_err(|e| format!("读取字段均值失败: {}", e))?;
    let mut rows = stmt
        .query_map(params![field], |r| r.get::<_, String>(0))
        .map_err(|e| format!("读取字段均值失败: {}", e))?;
    let mut sum = 0.0;
    let mut n = 0u64;
    while let Some(v) = rows.next() {
        let v = v.map_err(|e| format!("读取字段均值失败: {}", e))?;
        if let Some(num) = parse_money(&v) {
            sum += num;
            n += 1;
        }
    }
    Ok(if n > 0 { sum / n as f64 } else { 0.0 })
}

/// 找一个合适的分类维度：从候选中挑出取值种类数在 [2, 100] 的第一个字段
fn pick_category_field(conn: &Connection) -> Result<Option<String>, String> {
    for cand in RECOMMEND_CATEGORY_CANDIDATES {
        let exists: i64 = conn
            .query_row(
                "SELECT COUNT(*) FROM cells WHERE col_name = ?1 AND col_value <> ''",
                params![cand],
                |r| r.get(0),
            )
            .map_err(|e| format!("检测分类字段失败: {}", e))?;
        if exists == 0 {
            continue;
        }
        let distinct: i64 = conn
            .query_row(
                "SELECT COUNT(DISTINCT col_value) FROM cells WHERE col_name = ?1 AND col_value <> ''",
                params![cand],
                |r| r.get(0),
            )
            .map_err(|e| format!("统计分类取值失败: {}", e))?;
        if (2..=100).contains(&distinct) {
            return Ok(Some(cand.to_string()));
        }
    }
    Ok(None)
}

/// 按分类字段统计目标指标的贡献（每类的行数 / 金额和 / 占比 / 每行均值）
fn category_target_share(
    conn: &Connection,
    category_field: &str,
    target: &str,
) -> Result<Vec<CategoryShare>, String> {
    let mut stmt = conn
        .prepare(
            "SELECT c.col_value, s.col_value
             FROM cells c
             JOIN cells s ON s.file_path = c.file_path AND s.sheet_name = c.sheet_name AND s.row_number = c.row_number
             WHERE c.col_name = ?1 AND s.col_name = ?2",
        )
        .map_err(|e| format!("准备分类贡献统计失败: {}", e))?;
    let mut rows = stmt
        .query_map(params![category_field, target], |r| {
            Ok((r.get::<_, Option<String>>(0)?, r.get::<_, Option<String>>(1)?))
        })
        .map_err(|e| format!("执行分类贡献统计失败: {}", e))?;
    let mut acc: HashMap<String, (f64, u64)> = HashMap::new(); // 分类 -> (金额和, 行数)
    while let Some(row) = rows.next() {
        let (cat, val) = row.map_err(|e| format!("读取分类贡献统计失败: {}", e))?;
        let cat = cat.unwrap_or_default();
        if cat.is_empty() {
            continue; // 空分类不参与贡献分析
        }
        if let Some(num) = parse_money(&val.unwrap_or_default()) {
            let e = acc.entry(cat).or_insert((0.0, 0));
            e.0 += num;
            e.1 += 1;
        }
    }
    let total: f64 = acc.values().map(|(s, _)| s).sum();
    let mut shares: Vec<CategoryShare> = acc
        .into_iter()
        .map(|(category, (sum, row_count))| CategoryShare {
            category,
            row_count,
            sum,
            share: if total > 0.0 { sum / total * 100.0 } else { 0.0 },
            avg: if row_count > 0 { sum / row_count as f64 } else { 0.0 },
        })
        .collect();
    shares.sort_by(|a, b| b.sum.partial_cmp(&a.sum).unwrap_or(std::cmp::Ordering::Equal));
    Ok(shares)
}

/// 建议模式主入口：综合分析目标指标，输出画像 + 数值杠杆 + 分类洞察 + 建议清单
pub fn recommendations(db_path: &str, cfg: &RecommendationConfig) -> Result<RecommendationResult, String> {
    let conn = open_conn(db_path)?;
    let target = resolve_col_name(&conn, &cfg.target_col)?;
    let total_rows = distinct_row_count(&conn)?;
    let (target_sum, target_mean, target_valid, empty_rate) = profile_target(&conn, &target, total_rows)?;

    let mut warnings: Vec<String> = Vec::new();
    let mut suggestions: Vec<String> = Vec::new();

    // ---- 样本门槛：有效数值行太少时直接提示，不硬凑结论 ----
    if target_valid < 5 {
        return Ok(RecommendationResult {
            target: target.clone(),
            target_sum,
            target_mean,
            target_valid_rows: target_valid,
            total_rows,
            empty_rate,
            summary: format!(
                "「{}」的有效数值行只有 {} 行，样本太少，无法给出可靠建议。建议检查数据或换个指标。",
                target, target_valid
            ),
            related_fields: Vec::new(),
            category_insights: Vec::new(),
            warnings: vec![format!("「{}」有效数值行仅 {} 行", target, target_valid)],
            suggestions: Vec::new(),
        });
    }
    if empty_rate > 0.3 {
        warnings.push(format!(
            "目标列「{}」只有 {:.0}% 的行有数值，统计仅供参考，建议先补齐/确认数据。",
            target,
            (1.0 - empty_rate) * 100.0
        ));
    }

    // ---- 1. 相关字段：数值杠杆（精确关系） ----
    let max_cols = cfg.max_columns.unwrap_or(60);
    let related = find_correlated_fields(&conn, &target, max_cols)?;
    let mut related_fields: Vec<RelatedFieldInfo> = Vec::new();
    for p in related {
        if p.pearson_r.abs() < 0.3 {
            continue; // |r|<0.3 几乎无线性关系，不进入建议
        }
        let direction = if p.pearson_r > 0.0 { "正向" } else { "负向" };
        let strength = if p.pearson_r.abs() >= 0.8 {
            "强相关"
        } else if p.pearson_r.abs() >= 0.5 {
            "中等相关"
        } else {
            "弱相关"
        };
        let fmean = field_mean(&conn, &p.field)?;
        let er = field_empty_rate(&conn, &p.field, total_rows)?;
        let mut advice = if p.pearson_r > 0.0 {
            format!(
                "「{}」与「{}」{}（r={:.2}）：提高「{}」（当前均值 {:.2}）通常能带动「{}」上升。",
                p.field, target, strength, p.pearson_r, p.field, fmean, target
            )
        } else {
            format!(
                "「{}」与「{}」{}（r={:.2}）：两者此消彼长，控制/降低「{}」（当前均值 {:.2}）有利于「{}」上升。",
                p.field, target, strength, p.pearson_r, p.field, fmean, target
            )
        };
        if er > 0.5 {
            advice.push_str(&format!(
                " 注意：「{}」只有 {:.0}% 的行有数值，先补全数据再跟踪更可靠。",
                p.field,
                (1.0 - er) * 100.0
            ));
            if er > 0.7 && related_fields.len() < 3 {
                warnings.push(format!(
                    "相关字段「{}」仅在 {:.0}% 的行有数值，用它做杠杆前建议先补数。",
                    p.field,
                    (1.0 - er) * 100.0
                ));
            }
        }
        if p.pair_count < 30 {
            warnings.push(format!(
                "「{}」与「{}」的成对样本只有 {} 行，相关性仅供参考。",
                p.field, target, p.pair_count
            ));
        }
        related_fields.push(RelatedFieldInfo {
            field: p.field.clone(),
            pearson_r: p.pearson_r,
            r2: p.r2,
            pair_count: p.pair_count,
            field_mean: fmean,
            empty_rate: er,
            direction: direction.to_string(),
            strength: strength.to_string(),
            advice: advice.clone(),
        });
        if related_fields.len() <= 3 {
            suggestions.push(advice);
        }
    }
    if related_fields.is_empty() {
        warnings.push(format!(
            "未发现与「{}」有线性相关的数值字段（|r|≥0.3）。数据可能较稀疏或关系非线性，建议先用「双目录对比」确认字段口径一致。",
            target
        ));
        suggestions.push(format!(
            "没有找到可靠的数值杠杆字段；建议先做「分析模式 → 双目录对比」检查数据口径，再回来重试。"
        ));
    }

    // ---- 2. 分类贡献：重点类别（精确关系：占比）+ 均值偏离（模糊关系） ----
    let mut category_insights: Vec<CategoryInsight> = Vec::new();
    if let Some(cat_field) = pick_category_field(&conn)? {
        let shares = category_target_share(&conn, &cat_field, &target)?;
        if let Some(first) = shares.first() {
            let top3_share: f64 = shares.iter().take(3).map(|s| s.share).sum();
            let mut insight = format!(
                "「{}」分布集中：前 3 个类别合计贡献 {:.0}% 的「{}」，其中「{}」最高（{:.0}%）。优先保障/拓展这些高贡献类别。",
                cat_field, top3_share, target, first.category, first.share
            );
            // 均值偏离：行数 ≥5 的类别里，找每行均值明显高于/低于全表均值的
            let meaningful: Vec<&CategoryShare> = shares.iter().filter(|s| s.row_count >= 5).collect();
            if let (Some(hi), Some(lo)) = (
                meaningful
                    .iter()
                    .max_by(|a, b| a.avg.partial_cmp(&b.avg).unwrap_or(std::cmp::Ordering::Equal)),
                meaningful
                    .iter()
                    .min_by(|a, b| a.avg.partial_cmp(&b.avg).unwrap_or(std::cmp::Ordering::Equal)),
            ) {
                if target_mean > 0.0 && hi.avg > target_mean * 1.3 {
                    insight.push_str(&format!(
                        " 高价值：「{}」每行平均 {:.2}，是全表均值的 {:.1} 倍，可总结其做法并复制。",
                        hi.category,
                        hi.avg,
                        hi.avg / target_mean
                    ));
                }
                if target_mean > 0.0 && lo.avg < target_mean * 0.7 {
                    insight.push_str(&format!(
                        " 低价值：「{}」每行平均 {:.2}，仅为全表均值的 {:.1} 倍，可分析其病种/定价结构找提升空间。",
                        lo.category,
                        lo.avg,
                        lo.avg / target_mean
                    ));
                }
            }
            category_insights.push(CategoryInsight {
                field: cat_field.clone(),
                top: shares.iter().take(5).cloned().collect(),
                top_category: first.category.clone(),
                top_share: first.share,
                insight,
            });
            suggestions.push(format!(
                "重点放在「{}」的「{}」（贡献 {:.0}%）：先保障其产出，再向其它类别复制高价值类别的做法。",
                cat_field, first.category, first.share
            ));
        }
    }

    // ---- 汇总语 ----
    let summary = if let Some(top) = related_fields.first() {
        let lever = if top.pearson_r > 0.0 {
            format!("提高「{}」最可能带动「{}」上升", top.field, target)
        } else {
            format!("控制「{}」最可能帮助「{}」上升", top.field, target)
        };
        format!(
            "「{}」整体：有效数值 {} 行，合计 {:.2}，每行平均 {:.2}。目前最值得关注的是「{}」（r={:.2}，{}），{}。",
            target, target_valid, target_sum, target_mean, top.field, top.pearson_r, top.direction, lever
        )
    } else if let Some(ci) = category_insights.first() {
        format!(
            "「{}」整体：合计 {:.2}，每行平均 {:.2}。没有明显数值杠杆，但分类结构已给出，可优先从「{}」入手。",
            target, target_sum, target_mean, ci.top_category
        )
    } else {
        format!(
            "「{}」整体：有效数值 {} 行，合计 {:.2}，每行平均 {:.2}。",
            target, target_valid, target_sum, target_mean
        )
    };

    Ok(RecommendationResult {
        target,
        target_sum,
        target_mean,
        target_valid_rows: target_valid,
        total_rows,
        empty_rate,
        summary,
        related_fields,
        category_insights,
        warnings,
        suggestions,
    })
}


// ------------------------------------------------------------
// 4. 智能列名对应建议（阶段3：本地"小模型"——同义词+相似度引擎）
//    解决"同样的数据两边字段对不上"：B 的「费用金额」很可能就是 A 的「金额」。
//    纯算法实现（归一化 + 同义词词典 + 字符/编辑距离相似度），
//    不依赖网络和神经网络，开箱即用；后续可替换成 ONNX 嵌入模型做语义匹配。
// ------------------------------------------------------------

#[derive(Debug, Deserialize)]
pub struct ColumnMapConfig {
    pub dir_a: String,
    pub dir_b: String,
    pub search_depth: Option<usize>,
    pub threshold: Option<f64>,
}

#[derive(Debug, Serialize, Clone)]
pub struct ColumnSuggestion {
    pub col_a: String,
    pub col_b: String,
    pub score: f64,
    pub reason: String,
}

#[derive(Debug, Serialize, Clone)]
pub struct ColumnMapResult {
    /// 两边完全一致的列（显示为 A列 = B列）
    pub exact_common: Vec<String>,
    /// 建议对应关系（按置信度降序）
    pub suggestions: Vec<ColumnSuggestion>,
}

/// 列名同义词组：同一组内互相视为"同义词"（置信度 0.88）
/// 覆盖医院财务常见叫法，中英文都收
const COLUMN_SYNONYMS: &[&[&str]] = &[
    &["金额", "费用", "收费金额", "费用金额", "收费", "费用额", "money", "amount"],
    &["姓名", "病人姓名", "患者姓名", "病人", "患者", "name"],
    &["住院号", "住院id", "住院编号", "病案号", "病历号", "住院号id", "inpatientno", "admissionno"],
    &["科室", "科室名称", "所在科室", "department", "dept"],
    &["日期", "时间", "就诊日期", "入院日期", "出院日期", "date", "day"],
    &["性别", "gender", "sex"],
    &["年龄", "age"],
    &["身份证", "身份证号", "证件号", "身份证号码", "证件号码", "idcard", "idcardno", "idnumber"],
    &["电话", "联系电话", "手机", "手机号", "电话号码", "tel", "phone", "mobile"],
    &["地址", "家庭住址", "住址", "address"],
    &["数量", "件数", "个数", "count", "qty", "num"],
    &["单价", "price", "unitprice"],
    &["合计", "总计", "总金额", "总额", "total", "grandtotal"],
    &["医保", "医保类型", "医保类别", "医保支付", "医疗类别", "结算类别"],
    &["自费", "自付", "个人支付", "个人自付"],
    &["发票号", "发票号码", "票据号", "invoice", "invoiceno"],
];

/// 列名归一化：全角→半角、小写、去掉空白/下划线/连字符、去掉括号注释
/// 例："金额（元）" -> "金额"；"住院号 ID" -> "住院号id"
fn norm_col(s: &str) -> String {
    let mut half = String::new();
    for c in s.trim().chars() {
        // 全角字符（FF01~FF5E）转半角
        let c2 = if ('\u{FF01}'..='\u{FF5E}').contains(&c) {
            char::from_u32(c as u32 - 0xFEE0).unwrap_or(c)
        } else {
            c
        };
        half.push(c2);
    }
    let lower = half.to_lowercase();
    let mut out = String::new();
    let mut in_paren = false;
    for c in lower.chars() {
        if c == '(' || c == '（' {
            in_paren = true;
            continue;
        }
        if c == ')' || c == '）' {
            in_paren = false;
            continue;
        }
        if in_paren {
            continue;
        }
        if c.is_whitespace() || c == '_' || c == '-' {
            continue;
        }
        out.push(c);
    }
    out
}

/// 两个归一化后的列名是否属于同一同义词组，返回组名
fn synonym_group(a: &str, b: &str) -> Option<String> {
    for g in COLUMN_SYNONYMS {
        let in_a = g.iter().any(|s| norm_col(s) == a);
        let in_b = g.iter().any(|s| norm_col(s) == b);
        if in_a && in_b {
            return Some(g[0].to_string());
        }
    }
    None
}

/// 中文字符重叠相似度：2*公共字符数 / 两串长度和
fn char_similarity(a: &str, b: &str) -> f64 {
    let a_chars: Vec<char> = a.chars().collect();
    let b_chars: Vec<char> = b.chars().collect();
    if a_chars.is_empty() || b_chars.is_empty() {
        return 0.0;
    }
    let mut used = vec![false; b_chars.len()];
    let mut common = 0usize;
    for ca in &a_chars {
        for (j, cb) in b_chars.iter().enumerate() {
            if !used[j] && ca == cb {
                common += 1;
                used[j] = true;
                break;
            }
        }
    }
    2.0 * common as f64 / (a_chars.len() + b_chars.len()) as f64
}

/// 编辑距离（字节级 DP，适用于 ASCII 列名）
fn levenshtein(a: &str, b: &str) -> usize {
    let a: Vec<char> = a.chars().collect();
    let b: Vec<char> = b.chars().collect();
    let mut prev: Vec<usize> = (0..=b.len()).collect();
    for (i, ca) in a.iter().enumerate() {
        let mut cur = vec![i + 1];
        for (j, cb) in b.iter().enumerate() {
            let cost = if ca == cb { 0 } else { 1 };
            let v = (prev[j + 1] + 1).min(cur[j] + 1).min(prev[j] + cost);
            cur.push(v);
        }
        prev = cur;
    }
    prev[b.len()]
}

/// 两列名的综合相似度：完全一致 1.0 > 同义词 0.88 > 字符/编辑距离相似
fn column_similarity(a: &str, b: &str) -> (f64, String) {
    let na = norm_col(a);
    let nb = norm_col(b);
    if na == nb {
        return (1.0, "完全一致".to_string());
    }
    if na.is_empty() || nb.is_empty() {
        return (0.0, "无法比较".to_string());
    }
    if let Some(g) = synonym_group(&na, &nb) {
        return (0.88, format!("同义词（≈{}）", g));
    }
    let s = if na.is_ascii() && nb.is_ascii() {
        let m = na.chars().count().max(nb.chars().count()) as f64;
        if m == 0.0 {
            0.0
        } else {
            1.0 - levenshtein(&na, &nb) as f64 / m
        }
    } else {
        char_similarity(&na, &nb)
    };
    (s, "字符相似".to_string())
}

fn distinct_columns(conn: &Connection) -> Result<Vec<String>, String> {
    let mut stmt = conn
        .prepare("SELECT DISTINCT col_name FROM cells WHERE col_name <> ''")
        .map_err(|e| format!("读取列名失败: {}", e))?;
    let rows = stmt
        .query_map([], |r| r.get::<_, String>(0))
        .map_err(|e| format!("读取列名失败: {}", e))?;
    let mut out = Vec::new();
    for r in rows {
        out.push(r.map_err(|e| format!("读取列名失败: {}", e))?);
    }
    Ok(out)
}

/// 计算 A/B 两边的列名对应建议
pub fn column_map(db_a: &str, db_b: &str, threshold: f64) -> Result<ColumnMapResult, String> {
    let conn_a = open_conn(db_a)?;
    let conn_b = open_conn(db_b)?;
    let cols_a = distinct_columns(&conn_a)?;
    let cols_b = distinct_columns(&conn_b)?;

    // 归一化后完全一致的列
    let norm_b: HashMap<String, String> = cols_b.iter().map(|c| (norm_col(c), c.clone())).collect();
    let mut exact_common: Vec<String> = Vec::new();
    let mut a_only: Vec<String> = Vec::new();
    let mut b_only: Vec<String> = Vec::new();
    for a in &cols_a {
        let na = norm_col(a);
        if let Some(bname) = norm_b.get(&na) {
            exact_common.push(format!("{} = {}", a, bname));
        } else {
            a_only.push(a.clone());
        }
    }
    for b in &cols_b {
        if !cols_a.iter().any(|a| norm_col(a) == norm_col(b)) {
            b_only.push(b.clone());
        }
    }
    exact_common.sort();
    a_only.sort();
    b_only.sort();

    // 贪心一对一：先给 A 的每列找最好的 B 候选，再给剩余的 B 列找 A
    let mut used_a: HashSet<String> = HashSet::new();
    let mut used_b: HashSet<String> = HashSet::new();
    let mut suggestions: Vec<ColumnSuggestion> = Vec::new();

    for a in &a_only {
        let mut best: Option<(String, f64, String)> = None;
        for b in &b_only {
            if used_b.contains(b) {
                continue;
            }
            let (s, reason) = column_similarity(a, b);
            if s >= threshold && (best.is_none() || s > best.as_ref().unwrap().1) {
                best = Some((b.clone(), s, reason));
            }
        }
        if let Some((b, s, reason)) = best {
            used_a.insert(a.clone());
            used_b.insert(b.clone());
            suggestions.push(ColumnSuggestion {
                col_a: a.clone(),
                col_b: b.clone(),
                score: s,
                reason,
            });
        }
    }
    for b in &b_only {
        if used_b.contains(b) {
            continue;
        }
        let mut best: Option<(String, f64, String)> = None;
        for a in &a_only {
            if used_a.contains(a) {
                continue;
            }
            let (s, reason) = column_similarity(a, b);
            if s >= threshold && (best.is_none() || s > best.as_ref().unwrap().1) {
                best = Some((a.clone(), s, reason));
            }
        }
        if let Some((a, s, reason)) = best {
            used_a.insert(a.clone());
            used_b.insert(b.clone());
            suggestions.push(ColumnSuggestion {
                col_a: a.clone(),
                col_b: b.clone(),
                score: s,
                reason,
            });
        }
    }
    // 按置信度降序
    suggestions.sort_by(|x, y| {
        y.score
            .partial_cmp(&x.score)
            .unwrap_or(std::cmp::Ordering::Equal)
    });

    Ok(ColumnMapResult {
        exact_common,
        suggestions,
    })
}
// ------------------------------------------------------------
// 单元测试
// ------------------------------------------------------------
#[cfg(test)]
mod tests {
    use super::*;

    fn make_db(path: &str, rows: &[(&str, &str, &str, i64, &str, &str, i64)]) -> rusqlite::Connection {
        let conn = rusqlite::Connection::open(path).unwrap();
        conn.execute_batch(
            "CREATE TABLE cells (
                file_path TEXT NOT NULL,
                file_name TEXT NOT NULL,
                sheet_name TEXT NOT NULL,
                row_number INTEGER NOT NULL,
                col_name TEXT NOT NULL,
                col_value TEXT,
                col_index INTEGER DEFAULT 0
            );",
        )
        .unwrap();
        {
            let mut stmt = conn
                .prepare(
                    "INSERT INTO cells (file_path, file_name, sheet_name, row_number, col_name, col_value, col_index)
                     VALUES (?1, ?2, ?3, ?4, ?5, ?6, ?7)",
                )
                .unwrap();
            for r in rows {
                stmt.execute(params![r.0, r.1, r.2, r.3, r.4, r.5, r.6]).unwrap();
            }
        }
        conn
    }

    fn tmp_db(name: &str) -> String {
        let dir = std::env::temp_dir().join("fs_analyze_test");
        let _ = std::fs::create_dir_all(&dir);
        dir.join(name).to_string_lossy().to_string()
    }

    #[test]
    fn test_parse_money() {
        assert_eq!(parse_money("1,200.50"), Some(1200.50));
        assert_eq!(parse_money("￥800"), Some(800.0));
        assert_eq!(parse_money("1,200元"), Some(1200.0));
        assert_eq!(parse_money("(50)"), Some(-50.0));
        assert_eq!(parse_money("200 "), Some(200.0));
        assert_eq!(parse_money("2026年1月"), None);
        assert_eq!(parse_money("abc"), None);
        assert_eq!(parse_money(""), None);
    }

    #[test]
    fn test_category_stats_with_filter() {
        let db = tmp_db("cat1.db");
        let _ = std::fs::remove_file(&db);
        let conn = make_db(
            &db,
            &[
                ("a.xlsx", "a.xlsx", "1月", 1, "医生", "张三", 0),
                ("a.xlsx", "a.xlsx", "1月", 1, "病人类别", "医保", 1),
                ("a.xlsx", "a.xlsx", "1月", 1, "金额", "100", 2),
                ("a.xlsx", "a.xlsx", "1月", 2, "医生", "张三", 0),
                ("a.xlsx", "a.xlsx", "1月", 2, "病人类别", "自费", 1),
                ("a.xlsx", "a.xlsx", "1月", 2, "金额", "200", 2),
                ("a.xlsx", "a.xlsx", "1月", 3, "医生", "张三", 0),
                ("a.xlsx", "a.xlsx", "1月", 3, "病人类别", "医保", 1),
                ("a.xlsx", "a.xlsx", "1月", 3, "金额", "300", 2),
                ("a.xlsx", "a.xlsx", "1月", 4, "医生", "李四", 0),
                ("a.xlsx", "a.xlsx", "1月", 4, "病人类别", "医保", 1),
                ("a.xlsx", "a.xlsx", "1月", 4, "金额", "50", 2),
            ],
        );
        drop(conn);
        let cfg = CategoryStatsConfig {
            root_dirs: vec![".".into()],
            search_depth: Some(0),
            filter_field: "医生".into(),
            filter_value: "张三".into(),
            category_field: "病人类别".into(),
            sum_fields: vec!["金额".into()],
        };
        let res = category_stats(&db, &cfg).unwrap();
        assert_eq!(res.total_rows, 3);
        assert_eq!(res.stats.len(), 2);
        let yibao = res.stats.iter().find(|s| s.category == "医保").unwrap();
        assert_eq!(yibao.row_count, 2);
        assert!((yibao.percent - 66.67).abs() < 0.01);
        let sum = yibao.sums.iter().find(|s| s.field == "金额").unwrap();
        assert_eq!(sum.sum, 400.0);
        assert_eq!(sum.value_count, 2);
        let zifei = res.stats.iter().find(|s| s.category == "自费").unwrap();
        assert_eq!(zifei.sums[0].sum, 200.0);
        let _ = std::fs::remove_file(&db);
    }

    #[test]
    fn test_correlation_perfect_positive() {
        let db = tmp_db("corr1.db");
        let _ = std::fs::remove_file(&db);
        let rows = [
            ("a.xlsx", "a.xlsx", "1月", 1, "营业额", "100", 0),
            ("a.xlsx", "a.xlsx", "1月", 1, "门诊人次", "10", 1),
            ("a.xlsx", "a.xlsx", "1月", 2, "营业额", "200", 0),
            ("a.xlsx", "a.xlsx", "1月", 2, "门诊人次", "20", 1),
            ("a.xlsx", "a.xlsx", "1月", 3, "营业额", "300", 0),
            ("a.xlsx", "a.xlsx", "1月", 3, "门诊人次", "30", 1),
            ("a.xlsx", "a.xlsx", "1月", 4, "营业额", "400", 0),
            ("a.xlsx", "a.xlsx", "1月", 4, "门诊人次", "40", 1),
            // 一行只有营业额没有门诊人次（不参与相关）
            ("a.xlsx", "a.xlsx", "1月", 99, "营业额", "999", 0),
        ];
        let conn = make_db(&db, &rows);
        drop(conn);
        let cfg = CorrelationConfig {
            root_dirs: vec![".".into()],
            search_depth: Some(0),
            col_a: "营业额".into(),
            col_b: "门诊人次".into(),
        };
        let res = correlation(&db, &cfg).unwrap();
        assert_eq!(res.pair_count, 4);
        let r = res.pearson_r.unwrap();
        assert!((r - 1.0).abs() < 1e-9);
        let _ = std::fs::remove_file(&db);
    }

    #[test]
    fn test_compare_dirs() {
        let db_a = tmp_db("cmp_a.db");
        let db_b = tmp_db("cmp_b.db");
        let _ = std::fs::remove_file(&db_a);
        let _ = std::fs::remove_file(&db_b);
        // A: 文件1（表1: 列A,列B） + 文件onlyA
        let conn = make_db(
            &db_a,
            &[
                ("f1.xlsx", "f1.xlsx", "表1", 1, "姓名", "张三", 0),
                ("f1.xlsx", "f1.xlsx", "表1", 1, "金额", "100", 1),
                ("f1.xlsx", "f1.xlsx", "表1", 2, "姓名", "李四", 0),
                ("f1.xlsx", "f1.xlsx", "表1", 2, "金额", "200", 1),
                ("only_a.xlsx", "only_a.xlsx", "表1", 1, "姓名", "王五", 0),
            ],
        );
        drop(conn);
        // B: 文件1（表1: 列A,列C + 表2） + 文件onlyB
        let conn = make_db(
            &db_b,
            &[
                ("f1.xlsx", "f1.xlsx", "表1", 1, "姓名", "张三", 0),
                ("f1.xlsx", "f1.xlsx", "表1", 1, "备注", "ok", 1),
                ("f1.xlsx", "f1.xlsx", "表2", 1, "姓名", "赵六", 0),
                ("only_b.xlsx", "only_b.xlsx", "表1", 1, "姓名", "钱七", 0),
            ],
        );
        drop(conn);
        let cfg = CompareDirsConfig {
            dir_a: "A".into(),
            dir_b: "B".into(),
            search_depth: Some(0),
        };
        let res = compare_dirs(&db_a, &db_b, &cfg).unwrap();
        assert_eq!(res.files_only_a.len(), 1);
        assert_eq!(res.files_only_a[0].file_name, "only_a.xlsx");
        assert_eq!(res.files_only_b.len(), 1);
        assert_eq!(res.files_only_b[0].file_name, "only_b.xlsx");
        assert_eq!(res.common_files.len(), 1);
        let f1 = &res.common_files[0];
        assert_eq!(f1.file_name, "f1.xlsx");
        assert_eq!(f1.rows_a, 2);
        assert_eq!(f1.rows_b, 2);
        // B 多出表2
        assert!(f1.sheets_only_b.contains(&"表2".to_string()));
        // A 有"金额"，B 没有；B 有"备注"，A 没有
        assert!(f1.cols_only_a.contains(&"金额".to_string()));
        assert!(f1.cols_only_b.contains(&"备注".to_string()));
        let _ = std::fs::remove_file(&db_a);
        let _ = std::fs::remove_file(&db_b);
    }

    #[test]
    fn test_resolve_col_name_by_letter() {
        let db = tmp_db("resolve1.db");
        let _ = std::fs::remove_file(&db);
        let conn = make_db(
            &db,
            &[("a.xlsx", "a.xlsx", "1月", 1, "病人类别", "医保", 3)],
        );
        let name = resolve_col_name(&conn, "D").unwrap();
        assert_eq!(name, "病人类别");
        let name2 = resolve_col_name(&conn, "病人类别").unwrap();
        assert_eq!(name2, "病人类别");
        let _ = std::fs::remove_file(&db);
    }

    #[test]
    fn test_column_map_synonyms_and_exact() {
        let db_a = tmp_db("map_a.db");
        let db_b = tmp_db("map_b.db");
        let _ = std::fs::remove_file(&db_a);
        let _ = std::fs::remove_file(&db_b);
        // A 的列：金额、姓名、住院号、科室、医保
        let conn = make_db(
            &db_a,
            &[
                ("a.xlsx", "a.xlsx", "1月", 1, "金额", "100", 0),
                ("a.xlsx", "a.xlsx", "1月", 1, "姓名", "张三", 1),
                ("a.xlsx", "a.xlsx", "1月", 1, "住院号", "1", 2),
                ("a.xlsx", "a.xlsx", "1月", 1, "科室", "内科", 3),
                ("a.xlsx", "a.xlsx", "1月", 1, "医保", "是", 4),
            ],
        );
        drop(conn);
        // B 的列：费用金额、患者姓名、病案号、department、医保（医保为完全一致）
        let conn = make_db(
            &db_b,
            &[
                ("b.xlsx", "b.xlsx", "1月", 1, "费用金额", "200", 0),
                ("b.xlsx", "b.xlsx", "1月", 1, "患者姓名", "李四", 1),
                ("b.xlsx", "b.xlsx", "1月", 1, "病案号", "2", 2),
                ("b.xlsx", "b.xlsx", "1月", 1, "department", "外科", 3),
                ("b.xlsx", "b.xlsx", "1月", 1, "医保", "否", 4),
            ],
        );
        drop(conn);

        let res = column_map(&db_a, &db_b, 0.5).unwrap();
        // 完全一致：医保
        assert!(res.exact_common.iter().any(|c| c == "医保 = 医保"), "exact: {:?}", res.exact_common);
        // 同义词建议
        let m = |a: &str| res.suggestions.iter().find(|s| s.col_a == a);
        let s = m("金额").expect("金额应有建议");
        assert_eq!(s.col_b, "费用金额");
        assert!(s.score >= 0.8);
        assert!(s.reason.contains("同义词"));
        assert_eq!(m("姓名").unwrap().col_b, "患者姓名");
        assert_eq!(m("住院号").unwrap().col_b, "病案号");
        assert_eq!(m("科室").unwrap().col_b, "department");
        let _ = std::fs::remove_file(&db_a);
        let _ = std::fs::remove_file(&db_b);
    }

    #[test]
    fn test_column_map_char_similarity_and_threshold() {
        let db_a = tmp_db("map_ca.db");
        let db_b = tmp_db("map_cb.db");
        let _ = std::fs::remove_file(&db_a);
        let _ = std::fs::remove_file(&db_b);
        // 家庭住址 vs 详细住址：不在同义词组，字符重叠 住址 → 0.5
        let conn = make_db(&db_a, &[("a.xlsx", "a.xlsx", "1月", 1, "家庭住址", "x", 0)]);
        drop(conn);
        let conn = make_db(&db_b, &[("b.xlsx", "b.xlsx", "1月", 1, "详细住址", "y", 0)]);
        drop(conn);

        let res = column_map(&db_a, &db_b, 0.5).unwrap();
        assert_eq!(res.suggestions.len(), 1);
        assert_eq!(res.suggestions[0].reason, "字符相似");
        assert!((res.suggestions[0].score - 0.5).abs() < 1e-9, "score={}", res.suggestions[0].score);

        // 阈值提高到 0.6 → 不再建议
        let res2 = column_map(&db_a, &db_b, 0.6).unwrap();
        assert_eq!(res2.suggestions.len(), 0);
        let _ = std::fs::remove_file(&db_a);
        let _ = std::fs::remove_file(&db_b);
    }

    #[test]
    fn test_norm_col() {
        assert_eq!(norm_col("金额（元）"), "金额");
        assert_eq!(norm_col("住院号 ID"), "住院号id");
        assert_eq!(norm_col(" 姓名 "), "姓名");
        assert_eq!(norm_col("ＡＢＣ"), "abc");
    }

    // ---- 建议模式测试 ----

    /// 建议模式完整链路：目标画像 + 数值杠杆（正相关）+ 分类贡献
    #[test]
    fn test_recommendations_full_pipeline() {
        let db = tmp_db("rec1.db");
        let _ = std::fs::remove_file(&db);
        let conn = make_db(
            &db,
            &[
                ("a.xlsx", "a.xlsx", "1月", 1, "营业额", "100", 0),
                ("a.xlsx", "a.xlsx", "1月", 1, "门诊人次", "10", 1),
                ("a.xlsx", "a.xlsx", "1月", 1, "科室", "内科", 2),
                ("a.xlsx", "a.xlsx", "1月", 2, "营业额", "200", 0),
                ("a.xlsx", "a.xlsx", "1月", 2, "门诊人次", "20", 1),
                ("a.xlsx", "a.xlsx", "1月", 2, "科室", "内科", 2),
                ("a.xlsx", "a.xlsx", "1月", 3, "营业额", "300", 0),
                ("a.xlsx", "a.xlsx", "1月", 3, "门诊人次", "30", 1),
                ("a.xlsx", "a.xlsx", "1月", 3, "科室", "外科", 2),
                ("a.xlsx", "a.xlsx", "1月", 4, "营业额", "400", 0),
                ("a.xlsx", "a.xlsx", "1月", 4, "门诊人次", "40", 1),
                ("a.xlsx", "a.xlsx", "1月", 4, "科室", "外科", 2),
                ("a.xlsx", "a.xlsx", "1月", 5, "营业额", "500", 0),
                ("a.xlsx", "a.xlsx", "1月", 5, "门诊人次", "50", 1),
                ("a.xlsx", "a.xlsx", "1月", 5, "科室", "儿科", 2),
            ],
        );
        drop(conn);
        let cfg = RecommendationConfig {
            root_dirs: vec![".".into()],
            search_depth: Some(0),
            target_col: "营业额".into(),
            max_columns: Some(40),
        };
        let res = recommendations(&db, &cfg).unwrap();
        assert_eq!(res.target, "营业额");
        assert_eq!(res.total_rows, 5);
        assert_eq!(res.target_valid_rows, 5);
        assert!((res.target_sum - 1500.0).abs() < 1e-9);
        assert!((res.target_mean - 300.0).abs() < 1e-9);
        // 数值杠杆：门诊人次与营业额完全正相关
        assert!(!res.related_fields.is_empty());
        let top = &res.related_fields[0];
        assert_eq!(top.field, "门诊人次");
        assert_eq!(top.direction, "正向");
        assert!((top.pearson_r - 1.0).abs() < 1e-9);
        assert!(top.advice.contains("带动"));
        // 分类贡献：外科贡献最高（700/1500）
        assert!(!res.category_insights.is_empty());
        let ci = &res.category_insights[0];
        assert_eq!(ci.field, "科室");
        assert_eq!(ci.top_category, "外科");
        assert!((ci.top_share - 46.666).abs() < 0.1);
        // 汇总语 + 建议清单（数值杠杆建议在前，分类重点建议在后）
        assert!(res.summary.contains("最值得关注"));
        assert!(!res.suggestions.is_empty());
        assert!(res.suggestions[0].contains("门诊人次"));
        assert!(res.suggestions.iter().any(|s| s.contains("外科")));
        let _ = std::fs::remove_file(&db);
    }

    /// 样本太少：有效数值行 < 5 时应直接提示，不硬凑结论
    #[test]
    fn test_recommendations_too_few_rows() {
        let db = tmp_db("rec2.db");
        let _ = std::fs::remove_file(&db);
        let conn = make_db(
            &db,
            &[
                ("a.xlsx", "a.xlsx", "1月", 1, "营业额", "100", 0),
                ("a.xlsx", "a.xlsx", "1月", 2, "营业额", "200", 0),
            ],
        );
        drop(conn);
        let cfg = RecommendationConfig {
            root_dirs: vec![".".into()],
            search_depth: Some(0),
            target_col: "营业额".into(),
            max_columns: Some(40),
        };
        let res = recommendations(&db, &cfg).unwrap();
        assert_eq!(res.target_valid_rows, 2);
        assert!(res.related_fields.is_empty());
        assert!(!res.warnings.is_empty());
        assert!(res.warnings[0].contains("2 行"));
        assert!(res.summary.contains("样本太少"));
        let _ = std::fs::remove_file(&db);
    }

    /// 负相关字段：方向应为"负向"，建议控制/降低该字段
    #[test]
    fn test_recommendations_negative_correlation() {
        let db = tmp_db("rec3.db");
        let _ = std::fs::remove_file(&db);
        let conn = make_db(
            &db,
            &[
                ("a.xlsx", "a.xlsx", "1月", 1, "营业额", "100", 0),
                ("a.xlsx", "a.xlsx", "1月", 1, "药品成本", "50", 1),
                ("a.xlsx", "a.xlsx", "1月", 2, "营业额", "200", 0),
                ("a.xlsx", "a.xlsx", "1月", 2, "药品成本", "40", 1),
                ("a.xlsx", "a.xlsx", "1月", 3, "营业额", "300", 0),
                ("a.xlsx", "a.xlsx", "1月", 3, "药品成本", "30", 1),
                ("a.xlsx", "a.xlsx", "1月", 4, "营业额", "400", 0),
                ("a.xlsx", "a.xlsx", "1月", 4, "药品成本", "20", 1),
                ("a.xlsx", "a.xlsx", "1月", 5, "营业额", "500", 0),
                ("a.xlsx", "a.xlsx", "1月", 5, "药品成本", "10", 1),
            ],
        );
        drop(conn);
        let cfg = RecommendationConfig {
            root_dirs: vec![".".into()],
            search_depth: Some(0),
            target_col: "营业额".into(),
            max_columns: Some(40),
        };
        let res = recommendations(&db, &cfg).unwrap();
        assert_eq!(res.related_fields[0].field, "药品成本");
        assert_eq!(res.related_fields[0].direction, "负向");
        assert!(res.related_fields[0].advice.contains("控制/降低"));
        let _ = std::fs::remove_file(&db);
    }

    /// 没有可用的数值杠杆：应给出"未发现线性相关字段"的提示
    #[test]
    fn test_recommendations_no_correlation() {
        let db = tmp_db("rec4.db");
        let _ = std::fs::remove_file(&db);
        // 挂号费是常数列 → Pearson 为 NaN，不会进入建议
        let conn = make_db(
            &db,
            &[
                ("a.xlsx", "a.xlsx", "1月", 1, "营业额", "100", 0),
                ("a.xlsx", "a.xlsx", "1月", 1, "挂号费", "5", 1),
                ("a.xlsx", "a.xlsx", "1月", 2, "营业额", "200", 0),
                ("a.xlsx", "a.xlsx", "1月", 2, "挂号费", "5", 1),
                ("a.xlsx", "a.xlsx", "1月", 3, "营业额", "300", 0),
                ("a.xlsx", "a.xlsx", "1月", 3, "挂号费", "5", 1),
                ("a.xlsx", "a.xlsx", "1月", 4, "营业额", "400", 0),
                ("a.xlsx", "a.xlsx", "1月", 4, "挂号费", "5", 1),
                ("a.xlsx", "a.xlsx", "1月", 5, "营业额", "500", 0),
                ("a.xlsx", "a.xlsx", "1月", 5, "挂号费", "5", 1),
            ],
        );
        drop(conn);
        let cfg = RecommendationConfig {
            root_dirs: vec![".".into()],
            search_depth: Some(0),
            target_col: "营业额".into(),
            max_columns: Some(40),
        };
        let res = recommendations(&db, &cfg).unwrap();
        assert!(res.related_fields.is_empty());
        assert!(res.warnings.iter().any(|w| w.contains("未发现")));
        assert!(res.suggestions.iter().any(|s| s.contains("双目录对比")));
        let _ = std::fs::remove_file(&db);
    }
}