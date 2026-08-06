// ============================================================
// analyze.rs — 分析模式（面向医院财务）
//
// 提供三个分析工具，全部复用 SQLite 索引（cells 表）：
//   1. category_stats   快速分类统计
//      例：筛选 医生=张三，按 病人类别 分组，统计每类病人数、占比，
//          并可对若干数值字段求和（"张三医生的病人分几类、每类多少"）。
//   2. correlation / correlation_target  相关性分析
//      两列数值的 Pearson 相关系数；或给定目标列，找出与其
//      最相关的字段，辅助判断"营业额下降跟什么有关"。
//   3. trend  趋势分析
//      时间信息常藏在文件名/表名里（如 2026年1月.xlsx / "1月"表），
//      按识别出的时间维度汇总数值字段，并给出"哪个文件哪个表贡献最大"的排序。
//   4. recommendations  建议/归因模式
//      对目标指标做画像 + 数值杠杆 + 分类贡献，并给出上升/下降双向归因。
// ============================================================

use regex::Regex;
use rusqlite::{params, Connection};
use serde::{Deserialize, Serialize};
use std::collections::{HashMap, HashSet};
use std::path::Path;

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
    /// 透视统计：多个分类字段组合分组（如 科室+病人类别）。留空则回退用 category_field
    pub category_fields: Option<Vec<String>>,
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
    // 分组字段：优先 category_fields（透视，多字段组合分组）；否则回退单个 category_field
    let group_fields: Vec<String> = if let Some(fs) = &cfg.category_fields {
        if !fs.is_empty() {
            fs.iter().map(|f| resolve_col_name(&conn, f.trim())).collect::<Result<Vec<_>, String>>()?
        } else {
            vec![resolve_col_name(&conn, &cfg.category_field)?]
        }
    } else {
        vec![resolve_col_name(&conn, &cfg.category_field)?]
    };
    if group_fields.len() > 1 {
        return category_stats_multi(&conn, cfg, &group_fields);
    }
    let category_field = group_fields[0].clone();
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

/// 透视统计：按多个字段组合分组（如 科室+病人类别），一次完成计数与求和。
/// 分组取值缺失的行按"(空)"处理；求和只累计能解析成数字的单元格。
fn category_stats_multi(
    conn: &Connection,
    cfg: &CategoryStatsConfig,
    group_fields: &[String],
) -> Result<CategoryStatsResult, String> {
    let filter_field = cfg.filter_field.trim().to_string();
    let filter_value = cfg.filter_value.trim().to_string();
    let has_filter = !filter_field.is_empty() && !filter_value.is_empty();
    let resolved_filter = if has_filter {
        Some(resolve_col_name(conn, &filter_field)?)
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

    // 动态拼 SQL：g0 为第一分组字段（基准），其余分组字段与求和字段 LEFT JOIN
    let mut selects = vec!["g0.col_value".to_string()];
    let mut joins = String::new();
    let mut p: Vec<rusqlite::types::Value> = vec![rusqlite::types::Value::Text(group_fields[0].clone())];
    for (i, gf) in group_fields.iter().enumerate().skip(1) {
        selects.push(format!("g{}.col_value", i));
        p.push(rusqlite::types::Value::Text(gf.clone()));
        joins.push_str(&format!(
            " LEFT JOIN cells g{i} ON g{i}.file_path = g0.file_path AND g{i}.sheet_name = g0.sheet_name AND g{i}.row_number = g0.row_number AND g{i}.col_name = ?{}",
            p.len()
        ));
    }
    for (i, sf) in cfg.sum_fields.iter().enumerate() {
        let rf = resolve_col_name(conn, sf.trim())?;
        selects.push(format!("sum{}.col_value", i));
        p.push(rusqlite::types::Value::Text(rf.clone()));
        joins.push_str(&format!(
            " LEFT JOIN cells sum{i} ON sum{i}.file_path = g0.file_path AND sum{i}.sheet_name = g0.sheet_name AND sum{i}.row_number = g0.row_number AND sum{i}.col_name = ?{}",
            p.len()
        ));
    }
    if let Some(ff) = &resolved_filter {
        p.push(rusqlite::types::Value::Text(ff.clone()));
        p.push(rusqlite::types::Value::Text(filter_value.clone()));
        joins.push_str(&format!(
            " INNER JOIN cells f ON f.file_path = g0.file_path AND f.sheet_name = g0.sheet_name AND f.row_number = g0.row_number AND f.col_name = ?{} AND f.col_value = ?{}",
            p.len() - 1,
            p.len()
        ));
    }
    let sql = format!(
        "SELECT {} FROM cells g0{} WHERE g0.col_name = ?1",
        selects.join(", "),
        joins
    );

    let n_groups = group_fields.len();
    let n_sums = cfg.sum_fields.len();
    // 分组取值组合 -> (行数, 每个求和字段的 (和, 数值个数))
    let mut acc: HashMap<Vec<String>, (u64, Vec<(f64, u64)>)> = HashMap::new();
    let mut stmt = conn.prepare(&sql).map_err(|e| format!("准备透视统计失败: {}", e))?;
    let mut rows = stmt
        .query_map(rusqlite::params_from_iter(p.iter()), |r| {
            let mut vals = Vec::new();
            for i in 0..(n_groups + n_sums) {
                vals.push(r.get::<_, Option<String>>(i)?);
            }
            Ok(vals)
        })
        .map_err(|e| format!("执行透视统计失败: {}", e))?;
    while let Some(row) = rows.next() {
        let vals = row.map_err(|e| format!("读取透视统计失败: {}", e))?;
        let key: Vec<String> = vals[..n_groups].iter().map(|v| v.clone().unwrap_or_default()).collect();
        let entry = acc.entry(key).or_insert_with(|| (0u64, vec![(0.0, 0u64); n_sums]));
        entry.0 += 1;
        for (j, sv) in vals[n_groups..].iter().enumerate() {
            if let Some(num) = parse_money(&sv.clone().unwrap_or_default()) {
                entry.1[j].0 += num;
                entry.1[j].1 += 1;
            }
        }
    }

    let mut stats: Vec<CategoryStat> = acc
        .into_iter()
        .map(|(key, (row_count, sums))| {
            let display = if n_groups == 1 {
                if key[0].is_empty() { "(空)".to_string() } else { key[0].clone() }
            } else {
                key.iter()
                    .enumerate()
                    .map(|(i, v)| format!("{}={}", group_fields[i], if v.is_empty() { "(空)" } else { v.as_str() }))
                    .collect::<Vec<_>>()
                    .join(" · ")
            };
            let field_sums: Vec<FieldSum> = sums
                .iter()
                .enumerate()
                .filter(|(_, (_, cnt))| *cnt > 0)
                .map(|(i, (sum, cnt))| FieldSum {
                    field: cfg.sum_fields[i].trim().to_string(),
                    sum: *sum,
                    value_count: *cnt,
                })
                .collect();
            CategoryStat {
                category: display,
                row_count,
                percent: if total_rows > 0 {
                    (row_count as f64 * 10000.0 / total_rows as f64).round() / 100.0
                } else {
                    0.0
                },
                sums: field_sums,
            }
        })
        .collect();
    stats.sort_by(|a, b| b.row_count.cmp(&a.row_count));

    Ok(CategoryStatsResult {
        filter_desc,
        category_field: group_fields.join(", "),
        total_rows: total_rows as u64,
        stats,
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

/// 单列数据画像：返回 (非空行数, 可解析为数字的行数)
fn column_profile(conn: &Connection, col: &str) -> Result<(u64, u64), String> {
    let mut stmt = conn
        .prepare("SELECT col_value FROM cells WHERE col_name = ?1")
        .map_err(|e| format!("读取字段「{}」数据失败: {}", col, e))?;
    let mut rows = stmt
        .query_map(params![col], |r| r.get::<_, String>(0))
        .map_err(|e| format!("读取字段「{}」数据失败: {}", col, e))?;
    let mut nonempty = 0u64;
    let mut numeric = 0u64;
    while let Some(v) = rows.next() {
        let v = v.map_err(|e| format!("读取字段「{}」数据失败: {}", col, e))?;
        if v.trim().is_empty() {
            continue;
        }
        nonempty += 1;
        if parse_money(&v).is_some() {
            numeric += 1;
        }
    }
    Ok((nonempty, numeric))
}

/// 相关性样本不足时的诊断：区分"列名可能不对 / 文本分类列 / 两列不同行"等具体原因
fn diagnose_pair(conn: &Connection, col_a: &str, col_b: &str) -> Result<String, String> {
    let (na, na_num) = column_profile(conn, col_a)?;
    let (nb, nb_num) = column_profile(conn, col_b)?;
    if na == 0 || nb == 0 {
        let which = if na == 0 { col_a } else { col_b };
        return Ok(format!(
            "「{}」在索引里没有数据（「{}」有 {} 行、「{}」有 {} 行）。请确认列名是否正确，或先搜索一次该目录/文件以建立索引。",
            which, col_a, na, col_b, nb
        ));
    }
    if na_num < 2 && nb_num < 2 {
        return Ok(format!(
            "「{}」和「{}」都是文本/分类字段（如 病种=白内障、医保=居保），不是数值列，无法计算相关系数。\n相关性分析需要两个数值列（如 金额、年龄、次数）。要看分类字段之间的关系，请改用「分类统计」或「建议模式」。",
            col_a, col_b
        ));
    }
    if na_num < 2 || nb_num < 2 {
        let (text_col, text_total, text_num, num_col, num_total) = if na_num < 2 {
            (col_a, na, na_num, col_b, nb_num)
        } else {
            (col_b, nb, nb_num, col_a, na_num)
        };
        return Ok(format!(
            "「{}」有 {} 行数据，但只有 {} 行能解析为数字，看起来是文本/分类字段；而「{}」有 {} 行能解析为数字。\n请改选两个数值列，或用「分类统计」分析分类字段。",
            text_col, text_total, text_num, num_col, num_total
        ));
    }
    Ok(format!(
        "「{}」有 {} 行、「{}」有 {} 行可解析为数字，但同一行两列同时有数值的不足 2 行（可能两列分布在不同的文件/工作表），无法计算相关系数。",
        col_a, na_num, col_b, nb_num
    ))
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
        let note = diagnose_pair(&conn, &col_a, &col_b)?;
        return Ok(CorrelationResult {
            col_a: col_a.clone(),
            col_b: col_b.clone(),
            pair_count,
            pearson_r: None,
            r2: None,
            mean_a: 0.0,
            mean_b: 0.0,
            note,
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

/// 无效分析字段识别：电话/手机/身份证/备注/地址/编号等对数值分析没有意义的字段。
/// 用于相关分析与建议模式，避免把电话号码、流水号当"有效数据"。
fn is_invalid_analysis_field(name: &str) -> bool {
    const INVALID_MARKERS: &[&str] = &[
        "电话", "手机", "身份证", "备注", "地址", "住址", "说明", "邮箱",
        "卡号", "编号", "发票号", "流水号", "单号", "编码", "邮编",
    ];
    INVALID_MARKERS.iter().any(|m| name.contains(m))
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
        if is_invalid_analysis_field(&col) {
            continue;
        }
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
// 3.5 趋势分析：时间常藏在文件名/表名里，按识别出的时间汇总数值字段，
//     并给出"哪个文件哪个表贡献最大"的精确排序（增长/下降来源）
// ------------------------------------------------------------

#[derive(Debug, Deserialize)]
pub struct TrendConfig {
    pub root_dirs: Vec<String>,
    pub search_depth: Option<usize>,
    pub value_field: String,
}

#[derive(Debug, Serialize, Clone)]
pub struct TrendPoint {
    pub label: String,
    pub sum: f64,
    pub count: u64,
    pub avg: f64,
}

#[derive(Debug, Serialize, Clone)]
pub struct TrendSource {
    pub source: String,
    pub sum: f64,
    pub count: u64,
    pub share: f64,
}

#[derive(Debug, Serialize, Clone)]
pub struct TrendResult {
    pub value_field: String,
    pub dimension: String,
    pub total: f64,
    pub points: Vec<TrendPoint>,
    pub top_sources: Vec<TrendSource>,
    pub note: String,
}

/// 从文件名/表名提取时间键：年*100+月（2026年1月 -> 202601）；仅月份 -> 100+月
fn parse_time_key(s: &str) -> Option<i64> {
    let re = Regex::new(r"(?P<y>\d{4})\s*年?(?:\s*(?P<m1>\d{1,2})\s*月?|[-/.](?P<m2>\d{1,2}))?").ok()?;
    if let Some(c) = re.captures(s) {
        if let Some(y) = c.name("y").and_then(|m| m.as_str().parse::<i64>().ok()) {
            let m = c.name("m1").or_else(|| c.name("m2")).and_then(|m| m.as_str().parse::<i64>().ok());
            let mm = m.unwrap_or(1).clamp(1, 12);
            return Some(y * 100 + mm);
        }
    }
    let re2 = Regex::new(r"(?<!\d)(\d{1,2})\s*月份?").ok()?;
    if let Some(c) = re2.captures(s) {
        if let Some(m) = c.get(1).and_then(|m| m.as_str().parse::<i64>().ok()) {
            return Some(100 + m.clamp(1, 12));
        }
    }
    None
}

fn time_label(key: i64) -> String {
    if key > 10000 {
        format!("{}年{}月", key / 100, key % 100)
    } else {
        format!("{}月", key - 100)
    }
}

/// 趋势分析主入口
pub fn trend(db_path: &str, cfg: &TrendConfig) -> Result<TrendResult, String> {
    let conn = open_conn(db_path)?;
    let value_field = resolve_col_name(&conn, &cfg.value_field)?;

    let mut stmt = conn
        .prepare("SELECT file_path, sheet_name, col_value FROM cells WHERE col_name = ?1")
        .map_err(|e| format!("准备趋势查询失败: {}", e))?;
    let mut rows = stmt
        .query_map(params![value_field], |r| {
            Ok((r.get::<_, String>(0)?, r.get::<_, String>(1)?, r.get::<_, String>(2)?))
        })
        .map_err(|e| format!("执行趋势查询失败: {}", e))?;

    let mut by_time: HashMap<i64, (f64, u64)> = HashMap::new();
    let mut by_source: HashMap<String, (f64, u64)> = HashMap::new();
    let mut file_names: HashSet<String> = HashSet::new();
    let mut sheet_names: HashSet<String> = HashSet::new();
    let mut total = 0.0;
    while let Some(row) = rows.next() {
        let (fp, sh, v) = row.map_err(|e| format!("读取趋势数据失败: {}", e))?;
        if let Some(num) = parse_money(&v) {
            let fname = Path::new(&fp)
                .file_name()
                .map(|s| s.to_string_lossy().into_owned())
                .unwrap_or_else(|| fp.clone());
            file_names.insert(fname.clone());
            sheet_names.insert(sh.clone());
            if let Some(k) = parse_time_key(&fname).or_else(|| parse_time_key(&sh)) {
                let e = by_time.entry(k).or_insert((0.0, 0));
                e.0 += num;
                e.1 += 1;
            }
            let src = format!("{} :: {}", fname, if sh.is_empty() { "(默认表)" } else { sh.as_str() });
            let e = by_source.entry(src).or_insert((0.0, 0));
            e.0 += num;
            e.1 += 1;
            total += num;
        }
    }

    // 维度判定：时间点够多 → 月份趋势；否则按文件/表名排序
    let dimension = if by_time.len() >= 2 {
        "月份（从文件名/表名识别）".to_string()
    } else if file_names.len() >= 2 {
        "文件".to_string()
    } else if sheet_names.len() >= 2 {
        "工作表".to_string()
    } else {
        "单组数据".to_string()
    };

    let points: Vec<TrendPoint> = if by_time.len() >= 2 {
        let mut keys: Vec<i64> = by_time.keys().cloned().collect();
        keys.sort_unstable();
        keys.into_iter()
            .map(|k| {
                let (sum, cnt) = by_time[&k];
                TrendPoint {
                    label: time_label(k),
                    sum,
                    count: cnt,
                    avg: if cnt > 0 { sum / cnt as f64 } else { 0.0 },
                }
            })
            .collect()
    } else {
        let mut v: Vec<(String, (f64, u64))> = by_source.clone().into_iter().collect();
        v.sort_by(|a, b| (b.1).0.partial_cmp(&(a.1).0).unwrap_or(std::cmp::Ordering::Equal));
        v.into_iter()
            .take(60)
            .map(|(src, (sum, cnt))| TrendPoint {
                label: src,
                sum,
                count: cnt,
                avg: if cnt > 0 { sum / cnt as f64 } else { 0.0 },
            })
            .collect()
    };

    let mut sources: Vec<TrendSource> = by_source
        .into_iter()
        .map(|(source, (sum, count))| TrendSource {
            source,
            sum,
            count,
            share: if total > 0.0 { sum / total * 100.0 } else { 0.0 },
        })
        .collect();
    sources.sort_by(|a, b| b.sum.partial_cmp(&a.sum).unwrap_or(std::cmp::Ordering::Equal));
    sources.truncate(15);

    let note = if total <= 0.0 {
        format!("「{}」没有可解析的数值，无法分析趋势。", cfg.value_field.trim())
    } else if dimension == "月份（从文件名/表名识别）" {
        format!(
            "已按文件名/表名识别出 {} 个时间点。贡献从大到小依次：{}",
            points.len(),
            sources
                .iter()
                .take(5)
                .map(|s| format!("{}（+{:.2}）", s.source, s.sum))
                .collect::<Vec<_>>()
                .join("、")
        )
    } else {
        format!("未识别到足够的时间信息，改为按「{}」排序展示。", dimension)
    };

    Ok(TrendResult {
        value_field,
        dimension,
        total,
        points,
        top_sources: sources,
        note,
    })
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
    /// 双向归因：指标上升时由什么驱动 / 下降时该查什么（与提升建议互补）
    pub rise_insights: Vec<String>,
    pub fall_insights: Vec<String>,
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
        if is_invalid_analysis_field(cand) {
            continue;
        }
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
            rise_insights: Vec::new(),
            fall_insights: Vec::new(),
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
            "未发现与「{}」有线性相关的数值字段（|r|≥0.3）。数据可能较稀疏或关系非线性，建议先核对字段名是否与表头完全一致，或用「分类统计」换个维度观察。",
            target
        ));
        suggestions.push(format!(
            "没有找到可靠的数值杠杆字段；建议先核对字段名/数据口径，再用「分类统计」或「相关性分析」换维度观察。"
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

    // ---- 双向归因：上升/下降各给一组可解释的原因（与"提升建议"互补） ----
    let mut rise_insights: Vec<String> = Vec::new();
    let mut fall_insights: Vec<String> = Vec::new();
    for rf in &related_fields {
        if rf.pearson_r > 0.0 {
            rise_insights.push(format!(
                "「{}」与「{}」正相关（r={:.2}）：目标上升通常伴随「{}」上升，「{}」是主要带动项。",
                rf.field, target, rf.pearson_r, rf.field, rf.field
            ));
            fall_insights.push(format!(
                "「{}」与「{}」正相关（r={:.2}）：目标下降时，优先核查「{}」是否同步下滑。",
                rf.field, target, rf.pearson_r, rf.field
            ));
        } else {
            rise_insights.push(format!(
                "「{}」与「{}」负相关（r={:.2}）：目标上升时「{}」往往在下降（此消彼长）。",
                rf.field, target, rf.pearson_r, rf.field
            ));
            fall_insights.push(format!(
                "「{}」与「{}」负相关（r={:.2}）：目标下降时「{}」往往在上升，需排查其异常增长。",
                rf.field, target, rf.pearson_r, rf.field
            ));
        }
    }
    for ci in &category_insights {
        if let Some(top) = ci.top.first() {
            rise_insights.push(format!(
                "按「{}」看，「{}」占目标总额 {:.0}%，目标上升主要由「{}」驱动。",
                ci.field, top.category, top.share, top.category
            ));
            fall_insights.push(format!(
                "按「{}」看，「{}」占目标总额 {:.0}%，目标下降时重点核查「{}」的产出。",
                ci.field, top.category, top.share, top.category
            ));
        }
    }
    rise_insights.truncate(6);
    fall_insights.truncate(6);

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
        rise_insights,
        fall_insights,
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
            category_fields: None,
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

    /// 透视统计：多字段组合分组（科室+病人类别），计数与求和同时完成
    #[test]
    fn test_category_stats_multi_fields() {
        let db = tmp_db("cat_multi.db");
        let _ = std::fs::remove_file(&db);
        let conn = make_db(
            &db,
            &[
                ("a.xlsx", "a.xlsx", "1月", 1, "科室", "内科", 0),
                ("a.xlsx", "a.xlsx", "1月", 1, "病人类别", "医保", 1),
                ("a.xlsx", "a.xlsx", "1月", 1, "金额", "100", 2),
                ("a.xlsx", "a.xlsx", "1月", 2, "科室", "内科", 0),
                ("a.xlsx", "a.xlsx", "1月", 2, "病人类别", "自费", 1),
                ("a.xlsx", "a.xlsx", "1月", 2, "金额", "200", 2),
                ("a.xlsx", "a.xlsx", "1月", 3, "科室", "外科", 0),
                ("a.xlsx", "a.xlsx", "1月", 3, "病人类别", "医保", 1),
                ("a.xlsx", "a.xlsx", "1月", 3, "金额", "300", 2),
            ],
        );
        drop(conn);
        let cfg = CategoryStatsConfig {
            root_dirs: vec![".".into()],
            search_depth: Some(0),
            filter_field: "".into(),
            filter_value: "".into(),
            category_field: "".into(),
            category_fields: Some(vec!["科室".into(), "病人类别".into()]),
            sum_fields: vec!["金额".into()],
        };
        let res = category_stats(&db, &cfg).unwrap();
        assert_eq!(res.total_rows, 3);
        assert_eq!(res.stats.len(), 3);
        let key = res
            .stats
            .iter()
            .find(|s| s.category == "科室=内科 · 病人类别=医保")
            .unwrap();
        assert_eq!(key.row_count, 1);
        assert_eq!(key.sums[0].sum, 100.0);
        assert_eq!(key.sums[0].value_count, 1);
        let _ = std::fs::remove_file(&db);
    }

    /// 趋势分析：从文件名识别月份并按时间排序，同时给出来源贡献排序
    #[test]
    fn test_trend_month_and_sources() {
        let db = tmp_db("trend1.db");
        let _ = std::fs::remove_file(&db);
        let conn = make_db(
            &db,
            &[
                ("2026年1月.xlsx", "2026年1月.xlsx", "1月", 1, "营业额", "100", 0),
                ("2026年1月.xlsx", "2026年1月.xlsx", "1月", 2, "营业额", "200", 0),
                ("2026年2月.xlsx", "2026年2月.xlsx", "2月", 1, "营业额", "350", 0),
                ("2026年3月.xlsx", "2026年3月.xlsx", "3月", 1, "营业额", "150", 0),
            ],
        );
        drop(conn);
        let cfg = TrendConfig {
            root_dirs: vec![".".into()],
            search_depth: Some(0),
            value_field: "营业额".into(),
        };
        let res = trend(&db, &cfg).unwrap();
        assert_eq!(res.dimension, "月份（从文件名/表名识别）");
        assert_eq!(res.points.len(), 3);
        assert_eq!(res.points[0].label, "2026年1月");
        assert_eq!(res.points[0].sum, 300.0);
        assert_eq!(res.points[2].label, "2026年3月");
        assert!((res.total - 800.0).abs() < 1e-9);
        // 贡献排序：2月文件最大
        assert_eq!(res.top_sources[0].source, "2026年2月.xlsx :: 2月");
        assert!((res.top_sources[0].sum - 350.0).abs() < 1e-9);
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

    /// 相关性样本不足时的诊断：两列都是文本/分类字段 → 明确提示"不是数值列"
    #[test]
    fn test_correlation_text_columns_diagnosis() {
        let db = tmp_db("corr_text.db");
        let _ = std::fs::remove_file(&db);
        let rows = [
            ("a.xlsx", "a.xlsx", "1月", 1, "病种", "白内障", 0),
            ("a.xlsx", "a.xlsx", "1月", 1, "医保", "居保", 1),
            ("a.xlsx", "a.xlsx", "1月", 2, "病种", "斜视", 0),
            ("a.xlsx", "a.xlsx", "1月", 2, "医保", "职工", 1),
            ("a.xlsx", "a.xlsx", "1月", 3, "病种", "眼底", 0),
            ("a.xlsx", "a.xlsx", "1月", 3, "医保", "居保", 1),
        ];
        let conn = make_db(&db, &rows);
        drop(conn);
        let cfg = CorrelationConfig {
            root_dirs: vec![".".into()],
            search_depth: Some(0),
            col_a: "病种".into(),
            col_b: "医保".into(),
        };
        let res = correlation(&db, &cfg).unwrap();
        assert_eq!(res.pair_count, 0);
        assert!(res.note.contains("文本/分类字段"), "note = {}", res.note);
        assert!(res.note.contains("分类统计"), "note = {}", res.note);
        let _ = std::fs::remove_file(&db);
    }

    /// 相关性样本不足时的诊断：一列是文本、另一列是数值 → 指出哪列不是数值列
    #[test]
    fn test_correlation_mixed_column_diagnosis() {
        let db = tmp_db("corr_mixed.db");
        let _ = std::fs::remove_file(&db);
        let rows = [
            ("a.xlsx", "a.xlsx", "1月", 1, "病种", "白内障", 0),
            ("a.xlsx", "a.xlsx", "1月", 1, "金额", "100", 1),
            ("a.xlsx", "a.xlsx", "1月", 2, "病种", "斜视", 0),
            ("a.xlsx", "a.xlsx", "1月", 2, "金额", "200", 1),
            ("a.xlsx", "a.xlsx", "1月", 3, "病种", "眼底", 0),
            ("a.xlsx", "a.xlsx", "1月", 3, "金额", "300", 1),
        ];
        let conn = make_db(&db, &rows);
        drop(conn);
        let cfg = CorrelationConfig {
            root_dirs: vec![".".into()],
            search_depth: Some(0),
            col_a: "病种".into(),
            col_b: "金额".into(),
        };
        let res = correlation(&db, &cfg).unwrap();
        assert_eq!(res.pair_count, 0);
        assert!(res.note.contains("病种"), "note = {}", res.note);
        assert!(res.note.contains("能解析为数字"), "note = {}", res.note);
        let _ = std::fs::remove_file(&db);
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
        // 双向归因：上升/下降各有一组可解释的原因
        assert!(res.rise_insights.iter().any(|s| s.contains("门诊人次") && s.contains("正相关")));
        assert!(res.fall_insights.iter().any(|s| s.contains("门诊人次")));
        assert!(res.rise_insights.iter().any(|s| s.contains("外科")));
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
        assert!(res.suggestions.iter().any(|s| s.contains("分类统计")));
        let _ = std::fs::remove_file(&db);
    }
}
