// ============================================================
// Excel 搜索模块 — 数据结构定义
// ============================================================
// 这个模块负责：
// 1. 定义 Excel 搜索相关的数据结构
// 2. 读取和解析 Excel 文件
// 3. 精确匹配和关联匹配搜索
// 4. 导出搜索结果到 Excel 和 Word
// ============================================================

use serde::{Deserialize, Serialize};
use std::collections::HashMap;

/// Excel 中一行数据的表示
/// 列名 → 单元格值
/// 例如：{"姓名": "张三", "住院号": "ZY2024001", "科室": "心内科"}
pub type ExcelRow = HashMap<String, String>;

/// 单个 Excel 文件的所有数据
#[derive(Debug, Clone)]
pub struct ExcelSheet {
    /// 工作表名称（如 "Sheet1"、"住院记录"）
    pub sheet_name: String,
    /// 列名列表（保持原始顺序）
    pub headers: Vec<String>,
    /// 所有行数据，每行是一个 HashMap（列名 → 值）
    pub rows: Vec<ExcelRow>,
}

/// 完整的 Excel 文件数据
#[derive(Debug, Clone)]
pub struct ExcelFile {
    /// 文件路径
    pub path: String,
    /// 纯文件名
    pub filename: String,
    /// 所有工作表
    pub sheets: Vec<ExcelSheet>,
}

/// 单条 Excel 搜索结果
#[derive(Debug, Serialize, Deserialize, Clone, Default)]
pub struct ExcelSearchResult {
    /// 文件路径
    pub path: String,
    /// 文件名
    pub filename: String,
    /// 工作表名称
    pub sheet_name: String,
    /// 行号（从 1 开始）
    pub row_number: usize,
    /// 匹配到的列名
    pub matched_column: String,
    /// 匹配到的值
    pub matched_value: String,
    /// 该行所有列的数据（列名 → 值）
    pub row_data: HashMap<String, String>,
    #[serde(default)]
    pub headers: Vec<String>,
    /// 文件大小
    pub file_size: u64,
    /// 文件修改时间
    pub modified: u64,
}

/// 关联匹配结果
/// 包含主记录和通过关联字段找到的所有关联记录
#[derive(Debug, Serialize, Deserialize, Clone)]
pub struct AssociativeMatchResult {
    /// 主记录（直接匹配到的记录）
    pub primary: ExcelSearchResult,
    /// 关联字段名（如 "住院号"、"身份证号"）
    pub linked_by: String,
    /// 关联字段的值
    pub linked_value: String,
    /// 通过关联字段找到的其他记录（不包括主记录本身）
    pub related_records: Vec<ExcelSearchResult>,
}

/// Excel 搜索配置（从前端传过来）
#[derive(Debug, Deserialize)]
pub struct ExcelSearchConfig {
    /// 搜索关键字列表（支持多个关键字）
    pub keywords: Vec<String>,
    /// 搜索目录列表（支持多个目录）
    pub root_dirs: Vec<String>,
    /// 是否启用关联匹配
    pub enable_associative: bool,
    /// 关联匹配使用的列名（逗号分隔，如 "住院号,身份证号"）
    /// 如果不指定，系统自动选择所有列作为关联字段
    pub associative_columns: String,
    /// 是否区分大小写
    pub case_sensitive: bool,
    /// 最多返回多少条结果（0 = 不限）
    pub max_results: usize,
    /// 是否使用索引（SQLite）（如果可用）
    #[serde(default = "default_true")]
    pub use_index: bool,

    /// 条件搜索：指定要搜索的列名或列字母（逗号分隔）
    /// 例如："病人姓名,住院号" 或 "A,B,E"
    /// 留空 = 搜索所有列（向后兼容）
    #[serde(default)]
    pub search_columns: String,

    /// 条件搜索：指定要搜索的工作表名（逗号分隔，大小写不敏感、模糊包含匹配）
    /// 例如："7月份" 或 "1月,2月"
    /// 留空 = 搜索所有工作表（向后兼容）
    #[serde(default)]
    pub search_sheets: String,

    /// 搜索深度：1=只搜根目录本身，2=进一层子文件夹，依此类推。默认 1。
    #[serde(default = "default_search_depth")]
    pub search_depth: usize,

    /// 是否启用统计模式（统计每个关键字出现的行数，不返回具体结果行）
    #[serde(default)]
    pub enable_count: bool,

    /// 是否启用"判断是否出现"模式（标记每个关键字是否在搜索范围内出现）
    #[serde(default)]
    pub enable_presence: bool,

    /// 是否启用聚合统计模式（对匹配行求和、去重种类统计、合计）
    #[serde(default)]
    pub enable_aggregate: bool,
    /// 聚合统计：求和字段（逗号分隔，如 "红会金额,押金"）
    #[serde(default)]
    pub sum_fields: String,
    /// 聚合统计：去重种类统计字段（逗号分隔，如 "姓名,身份证号"）
    #[serde(default)]
    pub distinct_fields: String,
    /// 聚合统计：合计字段（求和字段的子集，把这些求和结果再相加）
    #[serde(default)]
    pub total_fields: String,
}

fn default_true() -> bool {
    true
}

/// 搜索深度默认值：1（只搜根目录本身，不进子文件夹）
fn default_search_depth() -> usize {
    1
}

/// 关联校验相似度阈值默认值（地址类公共子串占比下限，0.5=公共子串占短串一半即可）
fn default_link_threshold() -> f64 {
    0.5
}

/// 搜索完成后的统计信息
#[derive(Debug, Serialize, Deserialize, Clone)]
pub struct ExcelSearchStats {
    /// 扫描了多少个 Excel 文件
    pub files_scanned: u64,
    /// 精确匹配找到了多少条
    pub exact_matches: u64,
    /// 关联匹配找到了多少条
    pub associative_matches: u64,
    /// 耗时（毫秒）
    pub elapsed_ms: u64,
}

/// 搜索进度（实时发送给前端）
#[derive(Debug, Serialize, Deserialize, Clone)]
pub struct ExcelSearchProgress {
    /// 当前正在处理的文件
    pub current_file: String,
    /// 已经扫描了多少个 Excel 文件
    pub files_scanned: u64,
    /// 当前阶段描述
    pub stage: String,
}

// ============================================================
// 文件识别与读取
// ============================================================

/// 判断一个文件是否是 Excel 文件（根据扩展名）
pub fn is_excel_file(path: &std::path::Path) -> bool {
    if let Some(ext) = path.extension() {
        let ext = ext.to_string_lossy().to_lowercase();
        matches!(ext.as_str(), "xlsx" | "xls" | "xlsm" | "xlsb" | "ods" | "csv")
    } else {
        false
    }
}

/// 智能检测表头行在哪一行
///
/// 医院的 Excel 通常第 1 行是合并标题（如"2026年1月份体检患者登记"），
/// 第 2 行才是真正的列名（序号、姓名、性别...）。
///
/// 检测逻辑：
/// 1. 如果第 1 行超过 2/3 的单元格为空，或所有非空单元格值相同 → 是标题行，用第 2 行
/// 2. 如果第 2 行也像标题行 → 继续往后找，最多找 5 行
/// 3. 否则，默认第 1 行就是表头
fn detect_header_row(all_rows: &[Vec<String>]) -> usize {
    if all_rows.len() < 2 {
        return 0;
    }

    for row_idx in 0..all_rows.len().min(5) {
        let row = &all_rows[row_idx];
        if row.is_empty() {
            continue;
        }

        let non_empty: Vec<&String> = row.iter().filter(|c| !c.is_empty()).collect();

        if non_empty.len() < 2 {
            continue;
        }

        // 如果所有非空单元格值相同 → 合并标题行
        if non_empty.len() >= 2 && non_empty.windows(2).all(|w| w[0] == w[1]) {
            continue;
        }

        // 这一行看起来像正常的表头（有多个不同的非空值）
        return row_idx;
    }

    // 如果前 5 行都像标题行，默认用第 1 行
    0
}

/// 把 calamine 单元格 Data 转成可读字符串。
/// 关键：日期单元格 Data::DateTime 的默认 Display 只输出序列号（如 46209），
/// 用户看到的是一串数字而非 "2026/7/6"。这里判断是否日期，转成 YYYY/M/D 或 YYYY/M/D HH:MM:SS。
pub(crate) fn data_to_string(data: &calamine::Data) -> String {
    use calamine::Data;
    use chrono::{Datelike, Timelike};
    match data {
        Data::Empty => String::new(),
        Data::String(s) => s.trim().to_string(),
        Data::Int(i) => i.to_string(),
        Data::Float(f) => {
            // 浮点若为整数，去掉小数尾巴（2.0 -> "2"）
            if f.fract() == 0.0 {
                format!("{}", *f as i64)
            } else {
                format!("{}", f)
            }
        }
        Data::Bool(b) => b.to_string(),
        Data::DateTime(dt) => {
            if let Some(naive) = dt.as_datetime() {
                let date = naive.date();
                let time = naive.time();
                if time.hour() == 0 && time.minute() == 0 && time.second() == 0 {
                    format!("{}/{}/{}", date.year(), date.month(), date.day())
                } else {
                    format!(
                        "{}/{}/{} {:02}:{:02}:{:02}",
                        date.year(), date.month(), date.day(),
                        time.hour(), time.minute(), time.second()
                    )
                }
            } else {
                // 转换失败，退回序列号
                dt.as_f64().to_string()
            }
        }
        Data::DateTimeIso(s) | Data::DurationIso(s) => s.trim().to_string(),
        Data::Error(e) => format!("#ERR:{:?}", e),
    }
}

/// 读取单个 Excel 文件的所有工作表数据
pub fn read_excel_file(path: &std::path::Path) -> Result<ExcelFile, String> {
    use calamine::{open_workbook, Reader, Xlsx};

    let path_str = path.to_string_lossy().to_string();
    let filename = path.file_name()
        .map(|n| n.to_string_lossy().to_string())
        .unwrap_or_default();

    // 打开 Excel 文件
    let mut workbook: Xlsx<_> = open_workbook(path)
        .map_err(|e| format!("无法打开 Excel 文件 {}: {}", path_str, e))?;

    let mut sheets = Vec::new();
    let sheet_names = workbook.sheet_names().to_vec();

    for sheet_name in sheet_names {
        // 读取工作表
        let range = workbook.worksheet_range(&sheet_name)
            .map_err(|e| format!("无法读取工作表 {}: {}", &sheet_name, e))?;

        // 获取行迭代器
        let rows_iter = range.rows();

        // 读取所有行到 Vec（需要多次遍历）
        //
        // 关键：只取每行"最后一个非空单元格"及之前的部分。
        // 某些 Excel 的 used range 被虚假标记到最后一列 XFD（第 16384 列），
        // 例如某行最右边不小心敲过数据/格式刷刷到尽头，Excel 就把维度永久记成 A1:XFD???。
        // 若按声明范围全读，每行会产出 16384 个单元格（绝大多数空），单表可达上千万单元格，
        // 逐个 to_string + 写库会让建索引卡死数分钟甚至 OOM。
        // 砍掉尾部空列后，只保留实际有数据的范围。
        let all_rows: Vec<Vec<String>> = rows_iter
            .map(|row| {
                let last = row.iter().rposition(|c| !matches!(c, calamine::Data::Empty));
                match last {
                    Some(idx) => row[..=idx]
                        .iter()
                        .map(|c| data_to_string(c))
                        .collect(),
                    None => Vec::new(), // 全空行
                }
            })
            .collect();

        if all_rows.is_empty() {
            continue;
        }

        // ---- 智能检测表头行 ----
        // 医院 Excel 常见格式：第 1 行是合并标题，第 2 行才是真正的列名
        // 检测方法：如果第 1 行大部分单元格为空或值相同 → 合并标题行，跳过去用第 2 行
        let header_row_idx = detect_header_row(&all_rows);
        let raw_headers = &all_rows[header_row_idx];

        // 处理重复列名：给空列名或重复列名加序号
        let mut unique_headers: Vec<String> = Vec::new();
        let mut counter: HashMap<String, usize> = HashMap::new();
        for (i, h) in raw_headers.iter().enumerate() {
            let base = if h.is_empty() { format!("列{}", i + 1) } else { h.clone() };
            let count = counter.entry(base.clone()).or_insert(0);
            if *count == 0 {
                unique_headers.push(base);
            } else {
                unique_headers.push(format!("{}_{}", base, *count));
            }
            *count += 1;
        }

        // 读取数据行（从表头下一行开始）
        let mut data_rows = Vec::new();
        for row in all_rows.iter().skip(header_row_idx + 1) {
            if row.is_empty() {
                continue; // 跳过完全空白的行（裁剪尾部空列后产生的空行）
            }
            let mut row_map = HashMap::new();
            for (col_idx, cell) in row.iter().enumerate() {
                let header = unique_headers.get(col_idx)
                    .cloned()
                    .unwrap_or_else(|| format!("列{}", col_idx + 1));
                row_map.insert(header, cell.clone());
            }
            data_rows.push(row_map);
        }

        sheets.push(ExcelSheet {
            sheet_name,
            headers: unique_headers.clone(),
            rows: data_rows,
        });
    }

    Ok(ExcelFile {
        path: path_str,
        filename,
        sheets,
    })
}

/// 遍历目录或读取指定文件，返回所有 Excel 文件数据
/// 从多个路径中读取所有 Excel 文件（串行读取）
/// 路径可以是目录（WalkDir 遍历）或单个文件（直接读）
/// max_depth: 1=只搜根目录本身，2=进一层子文件夹，0=不限（用 usize::MAX）
pub fn read_all_excel_files(root_dirs: &[String], max_depth: usize) -> Result<Vec<ExcelFile>, String> {
    use walkdir::WalkDir;
    let depth = if max_depth == 0 { usize::MAX } else { max_depth };

    // 第一步：收集所有 Excel 文件路径（串行，IO轻）
    let mut all_paths = Vec::new();
    for root_dir in root_dirs {
        let p = std::path::Path::new(root_dir);
        // 如果是文件，直接加入（支持"指定文件"而非目录）
        if p.is_file() {
            if is_excel_file(p) {
                all_paths.push(p.to_path_buf());
            }
            continue;
        }
        // 是目录，WalkDir 遍历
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
            // 跳过隐藏文件
            if path.file_name()
                .map(|n| n.to_string_lossy().starts_with('~'))
                .unwrap_or(false)
            {
                continue;
            }
            if is_excel_file(path) {
                all_paths.push(path.to_path_buf());
            }
        }
    }

    // 第二步：串行读取所有 Excel 文件
    let mut results = Vec::with_capacity(all_paths.len());
    for path in &all_paths {
        if let Ok(excel) = read_excel_file(path) {
            results.push(excel);
        }
    }

    Ok(results)
}

// ============================================================
// 条件搜索辅助函数
// ============================================================

/// 将列字母转为 0-based 索引
/// A→0, B→1, Z→25, AA→26, AB→27
pub fn column_letter_to_index(letter: &str) -> Option<usize> {
    let s = letter.trim().to_uppercase();
    if s.is_empty() {
        return None;
    }
    let mut col = 0usize;
    for c in s.chars() {
        if !c.is_ascii_alphabetic() {
            return None;
        }
        col = col * 26 + (c as usize - 'A' as usize + 1);
    }
    Some(col - 1) // 转 0-based
}

/// 把用户输入的关联列（列字母如"G"或列名如"联系电话"）解析成命中行表头里实际可用的键名。
/// - 若是列字母（如 G），取该表 headers 的第 7 个表头名
/// - 若是列名，大小写不敏感匹配 headers
/// 返回 None 表示无法解析（该表无此列）。
/// 把用户输入的关联列（列字母如"G"或列名如"联系电话"）解析成命中行表头里实际可用的键名。
///
/// 【为什么需要这个函数】row_data 是 HashMap<表头名, 值>，键是"联系电话"而非"G"。
/// 用户填的 link_target_col 可能是列字母，直接 .get("G") 会取不到值（返回空）。
/// 所以要先转成表头名再查。
///
/// - 若是列字母（如 G），取该表 headers 的第 7 个表头名
/// - 若是列名，大小写不敏感匹配 headers
/// 返回 None 表示无法解析（该表无此列）。
pub fn resolve_link_col_key(link_col: &str, headers: &[String]) -> Option<String> {
    let t = link_col.trim();
    if t.is_empty() {
        return None;
    }
    // 列字母
    if let Some(idx) = column_letter_to_index(t) {
        if idx < headers.len() {
            return Some(headers[idx].clone());
        }
        return None;
    }
    // 列名：精确 + 大小写不敏感
    if headers.iter().any(|h| h == t) {
        return Some(t.to_string());
    }
    let lower = t.to_lowercase();
    headers.iter().find(|h| h.to_lowercase() == lower).cloned()
}

/// 解析用户输入的列搜索条件，返回要搜索的列名列表
///
/// 支持三种格式：
/// - 列名精确匹配："病人姓名,住院号"
/// - 列字母："A,B,E"
/// - 混合："病人姓名,A"
///
/// 空字符串 → None（搜索全部列，向后兼容）
/// 解析失败的 token 静默跳过
/// 如果所有 token 都解析失败 → None（回退全量搜索）
pub fn resolve_search_columns(search_columns: &str, headers: &[String]) -> Option<Vec<String>> {
    let raw = search_columns.trim();
    if raw.is_empty() {
        return None;
    }

    // 构建列名→索引的映射（大小写不敏感）
    let header_lower: std::collections::HashMap<String, &String> = headers
        .iter()
        .map(|h| (h.to_lowercase(), h))
        .collect();

    let mut resolved: Vec<String> = Vec::new();
    let mut seen = std::collections::HashSet::new();

    let normalized = raw.replace('，', ",").replace('；', ",").replace(';', ",");
    for token in normalized.split(',') {
        let t = token.trim();
        if t.is_empty() {
            continue;
        }
        if headers.contains(&t.to_string()) {
            if seen.insert(t.to_string()) {
                resolved.push(t.to_string());
            }
            continue;
        }

        // 2. 大小写不敏感匹配列名
        if let Some(original) = header_lower.get(&t.to_lowercase()) {
            if seen.insert((*original).clone()) {
                resolved.push((*original).clone());
            }
            continue;
        }

        // 3. 列字母解析
        if let Some(idx) = column_letter_to_index(t) {
            if idx < headers.len() {
                let name = headers[idx].clone();
                if seen.insert(name.clone()) {
                    resolved.push(name);
                }
            }
        }
        // 都不匹配 → 静默跳过
    }

    if resolved.is_empty() { Some(Vec::new()) } else { Some(resolved) }
}

/// 解析"搜索指定表"输入，返回要搜索的工作表名列表（统一转小写用于匹配）。
///
/// 支持半角/全角逗号、分号、空白作为分隔符。
/// 空字符串 -> None（搜索所有工作表，向后兼容）。
/// 与列名过滤不同：工作表名用"模糊包含"匹配（不区分大小写），
/// 例如填 "7月" 可匹配 "7月份"；这样用户不用记全名。
fn parse_sheet_filter(search_sheets: &str) -> Option<Vec<String>> {
    let raw = search_sheets.trim();
    if raw.is_empty() {
        return None;
    }
    let normalized = raw.replace('，', ",").replace('；', ",").replace(';', ",");
    let mut sheets: Vec<String> = Vec::new();
    for token in normalized.split(',') {
        let t = token.trim();
        if !t.is_empty() {
            sheets.push(t.to_lowercase());
        }
    }
    if sheets.is_empty() { None } else { Some(sheets) }
}

/// 判断工作表名 sheet_name 是否匹配用户指定的表过滤（模糊包含，大小写不敏感）
fn sheet_matches(sheet_name: &str, filter: &Option<Vec<String>>) -> bool {
    match filter {
        None => true,
        Some(sheets) => {
            let lower = sheet_name.to_lowercase();
            sheets.iter().any(|s| lower.contains(s.as_str()))
        }
    }
}

// ============================================================
// 搜索函数
// ============================================================

/// 在 Excel 文件中执行精确匹配搜索（串行）
///
/// 遍历所有 Excel 文件的所有行，在每行的指定列中查找关键字。
/// search_columns 为空时搜索所有列（向后兼容）。
pub fn search_exact(
    excel_files: &[ExcelFile],
    keyword: &str,
    case_sensitive: bool,
    max_results: usize,
    search_columns: &str,
    search_sheets: &str,
) -> Vec<ExcelSearchResult> {
    let keyword = keyword.to_string();
    let sheet_filter = parse_sheet_filter(search_sheets);
    let mut final_results: Vec<ExcelSearchResult> = Vec::new();

    for file in excel_files.iter() {
        if max_results > 0 && final_results.len() >= max_results {
            break;
        }

        let file_size = std::fs::metadata(&file.path)
            .map(|m| m.len())
            .unwrap_or(0);
        let modified = std::fs::metadata(&file.path)
            .ok()
            .and_then(|m| m.modified().ok())
            .and_then(|t| t.duration_since(std::time::UNIX_EPOCH).ok())
            .map(|d| d.as_secs())
            .unwrap_or(0);

        'outer: for sheet in &file.sheets {
            // 工作表名过滤：不匹配则跳过该表
            if !sheet_matches(&sheet.sheet_name, &sheet_filter) {
                continue;
            }
            // 对每个工作表解析列过滤条件（每表表头可能不同）
            let col_filter = resolve_search_columns(search_columns, &sheet.headers);

            for (row_idx, row) in sheet.rows.iter().enumerate() {
                if max_results > 0 && final_results.len() >= max_results {
                    break 'outer;
                }

                let mut matched = false;
                let mut matched_column = String::new();
                let mut matched_value = String::new();

                for (col_name, col_value) in row.iter() {
                    // 条件过滤：如果指定了列，跳过不在列表中的列
                    if let Some(ref filter) = col_filter {
                        if !filter.contains(col_name) {
                            continue;
                        }
                    }

                    let is_match = if case_sensitive {
                        col_value.contains(&keyword)
                    } else {
                        col_value.to_lowercase().contains(&keyword.to_lowercase())
                    };

                    if is_match {
                        matched = true;
                        matched_column = col_name.clone();
                        matched_value = col_value.clone();
                        break;
                    }
                }

                if matched {
                    final_results.push(ExcelSearchResult {
                        path: file.path.clone(),
                        filename: file.filename.clone(),
                        sheet_name: sheet.sheet_name.clone(),
                        row_number: row_idx + 2,
                        matched_column,
                        matched_value,
                        row_data: row.clone(),
                        headers: sheet.headers.clone(),
                        file_size,
                        modified,
                    });
                }
            }
        }
    }

    final_results
}

/// 对比两个 row_data 是否相同（用于去重）
fn rows_are_equal(a: &HashMap<String, String>, b: &HashMap<String, String>) -> bool {
    if a.len() != b.len() {
        return false;
    }
    for (key, val_a) in a.iter() {
        match b.get(key) {
            Some(val_b) if val_a == val_b => continue,
            _ => return false,
        }
    }
    true
}

/// 执行关联匹配搜索（串行）
///
/// 第一步：精确匹配找到主记录
/// 第二步：从主记录中提取关联字段的值（如住院号）
/// 第三步：用关联字段的值在所有 Excel 中搜索关联记录
/// 第四步：去重、排除主记录本身
pub fn search_associative(
    excel_files: &[ExcelFile],
    keyword: &str,
    associative_columns: &str,
    case_sensitive: bool,
    max_results: usize,
    search_columns: &str,
    search_sheets: &str,
) -> Vec<AssociativeMatchResult> {

    // ---- 第一步：精确匹配找到主记录（受 search_sheets 过滤）----
    let primary_results = search_exact(excel_files, keyword, case_sensitive, max_results, search_columns, search_sheets);

    // ---- 第二步：解析关联列 ----
    let link_columns: Vec<String> = if associative_columns.is_empty() {
        Vec::new()
    } else {
        associative_columns
            .split(',')
            .map(|s| s.trim().to_string())
            .collect()
    };

    // ---- 第三、四步：串行搜索关联记录 ----
    let assoc_results: Vec<Vec<AssociativeMatchResult>> = primary_results.iter().map(|primary| {
        let effective_columns: Vec<String> = if link_columns.is_empty() {
            primary.row_data.keys()
                .filter(|k| {
                    let k = k.to_lowercase();
                    k.contains("号") || k.contains("id") || k.contains("码")
                        || k.contains("编号") || k.contains("no")
                })
                .cloned()
                .collect()
        } else {
            link_columns.clone()
        };

        let mut results_for_primary = Vec::new();

        for link_col in &effective_columns {
            let link_value = match primary.row_data.get(link_col) {
                Some(v) if !v.is_empty() => v.clone(),
                _ => continue,
            };

            // 串行搜索所有文件中匹配关联值的行
            let related: Vec<ExcelSearchResult> = excel_files.iter().flat_map(|file| {
                let file_size = std::fs::metadata(&file.path)
                    .map(|m| m.len())
                    .unwrap_or(0);
                let modified = std::fs::metadata(&file.path)
                    .ok()
                    .and_then(|m| m.modified().ok())
                    .and_then(|t| t.duration_since(std::time::UNIX_EPOCH).ok())
                    .map(|d| d.as_secs())
                    .unwrap_or(0);

                let mut file_results = Vec::new();
                for sheet in &file.sheets {
                    for (row_idx, row) in sheet.rows.iter().enumerate() {
                        if let Some(cell_value) = row.get(link_col) {
                            let is_match = if case_sensitive {
                                cell_value == &link_value
                            } else {
                                cell_value.to_lowercase() == link_value.to_lowercase()
                            };

                            if is_match {
                                let is_same = primary.path == file.path
                                    && primary.sheet_name == sheet.sheet_name
                                    && primary.row_number == row_idx + 2;

                                if !is_same {
                                    file_results.push(ExcelSearchResult {
                                        path: file.path.clone(),
                                        filename: file.filename.clone(),
                                        sheet_name: sheet.sheet_name.clone(),
                                        row_number: row_idx + 2,
                                        matched_column: link_col.clone(),
                                        matched_value: cell_value.clone(),
                                        row_data: row.clone(),
                                        headers: sheet.headers.clone(),
                                        file_size,
                                        modified,
                                    });
                                }
                            }
                        }
                    }
                }
                file_results
            }).collect();

            if !related.is_empty() {
                // 去重
                let mut unique_related = Vec::new();
                for r in related {
                    if !unique_related.iter().any(|u: &ExcelSearchResult| {
                        u.path == r.path && u.sheet_name == r.sheet_name && u.row_number == r.row_number
                    }) {
                        unique_related.push(r);
                    }
                }

                results_for_primary.push(AssociativeMatchResult {
                    primary: primary.clone(),
                    linked_by: link_col.clone(),
                    linked_value: link_value,
                    related_records: unique_related,
                });
            }
        }

        results_for_primary
    }).collect();

    assoc_results.into_iter().flatten().collect()
}

// ============================================================
// Excel 导出
// ============================================================

/// 将关联匹配结果导出为新的 Excel 文件
pub fn export_to_excel(
    exact_results: &[ExcelSearchResult],
    associative_results: &[AssociativeMatchResult],
    output_path: &str,
    keyword: &str,
    original_mode: bool,
) -> Result<(), String> {
    use rust_xlsxwriter::{Workbook, Format, FormatBorder, Color};

    let mut workbook = Workbook::new();

    // ---- 工作表1：搜索摘要 ----
    let summary_sheet = workbook.add_worksheet();
    summary_sheet.set_name("搜索摘要")
        .map_err(|e| format!("无法设置工作表名: {}", e))?;

    let header_format = Format::new()
        .set_bold()
        .set_background_color(Color::RGB(0x4472C4))
        .set_font_color(Color::White)
        .set_border(FormatBorder::Thin);

    let cell_format = Format::new()
        .set_border(FormatBorder::Thin);

    summary_sheet.write_with_format(0, 0, "项目", &header_format)
        .map_err(|e| format!("写入失败: {}", e))?;
    summary_sheet.write_with_format(0, 1, "内容", &header_format)
        .map_err(|e| format!("写入失败: {}", e))?;

    let summary_data = vec![
        ("搜索关键字", keyword.to_string()),
        ("精确匹配数", exact_results.len().to_string()),
        ("关联匹配组数", associative_results.len().to_string()),
        ("关联记录总数", associative_results.iter()
            .map(|a| a.related_records.len())
            .sum::<usize>()
            .to_string()),
    ];

    for (i, (label, value)) in summary_data.iter().enumerate() {
        let label_str: &str = label;
        let value_str: &str = value;
        summary_sheet.write_with_format((i + 1) as u32, 0, label_str, &cell_format)
            .map_err(|e| format!("写入失败: {}", e))?;
        summary_sheet.write_with_format((i + 1) as u32, 1, value_str, &cell_format)
            .map_err(|e| format!("写入失败: {}", e))?;
    }

    summary_sheet.set_column_width(0, 20)
        .map_err(|e| format!("设置列宽失败: {}", e))?;
    summary_sheet.set_column_width(1, 30)
        .map_err(|e| format!("设置列宽失败: {}", e))?;

    // ---- 工作表2：精确匹配结果 ----
    if !exact_results.is_empty() {
        let exact_sheet = workbook.add_worksheet();
        if original_mode {
            exact_sheet.set_name("原表汇总")
                .map_err(|e| format!("无法设置工作表名: {}", e))?;
            write_original_mode_sheet(exact_sheet, exact_results, &header_format, &cell_format)?;
        } else {
            exact_sheet.set_name("精确匹配")
                .map_err(|e| format!("无法设置工作表名: {}", e))?;
            write_results_sheet_inner(exact_sheet, exact_results, &header_format, &cell_format)?;
        }
    }

    // ---- 工作表3+：关联匹配结果 ----
    let mut grouped: HashMap<String, Vec<ExcelSearchResult>> = HashMap::new();
    for assoc in associative_results {
        let key = format!("关联_{}", assoc.linked_by);
        grouped.entry(key)
            .or_default()
            .extend(assoc.related_records.iter().cloned());
    }

    for (group_name, records) in &grouped {
        let sheet_name = if group_name.len() > 31 {
            &group_name[..31]
        } else {
            group_name
        };
        let sheet = workbook.add_worksheet();
        sheet.set_name(sheet_name)
            .map_err(|e| format!("无法设置工作表名: {}", e))?;

        write_results_sheet_inner(sheet, records, &header_format, &cell_format)?;
    }

    // ---- 保存文件 ----
    workbook.save(output_path)
        .map_err(|e| format!("保存 Excel 文件失败: {}", e))?;

    Ok(())
}

/// 实际写入工作表内容
fn write_results_sheet_inner(
    sheet: &mut rust_xlsxwriter::Worksheet,
    results: &[ExcelSearchResult],
    header_format: &rust_xlsxwriter::Format,
    cell_format: &rust_xlsxwriter::Format,
) -> Result<(), String> {
    if results.is_empty() {
        sheet.write_with_format(0, 0, "无匹配结果", cell_format)
            .map_err(|e| format!("写入失败: {}", e))?;
        return Ok(());
    }

    // 收集所有列名（保持顺序）
    let mut all_columns = Vec::new();
    let mut seen = std::collections::HashSet::new();
    for result in results {
        for col in result.row_data.keys() {
            if seen.insert(col.clone()) {
                all_columns.push(col.clone());
            }
        }
    }

    // 固定列：文件名、工作表、行号、匹配列
    let fixed_cols = ["文件名", "工作表", "行号", "匹配列"];

    // 写入表头
    for (i, col) in fixed_cols.iter().enumerate() {
        sheet.write_with_format(0, i as u16, *col, header_format)
            .map_err(|e| format!("写入失败: {}", e))?;
    }
    for (i, col) in all_columns.iter().enumerate() {
        sheet.write_with_format(0, (i + fixed_cols.len()) as u16, col.as_str(), header_format)
            .map_err(|e| format!("写入失败: {}", e))?;
    }

    // 写入数据行
    for (row_idx, result) in results.iter().enumerate() {
        let r = (row_idx + 1) as u32;

        sheet.write_with_format(r, 0, result.filename.as_str(), cell_format)
            .map_err(|e| format!("写入失败: {}", e))?;
        sheet.write_with_format(r, 1, result.sheet_name.as_str(), cell_format)
            .map_err(|e| format!("写入失败: {}", e))?;
        sheet.write_with_format(r, 2, result.row_number as u32, cell_format)
            .map_err(|e| format!("写入失败: {}", e))?;
        sheet.write_with_format(r, 3, result.matched_column.as_str(), cell_format)
            .map_err(|e| format!("写入失败: {}", e))?;

        for (col_idx, col) in all_columns.iter().enumerate() {
            let value = result.row_data.get(col).map(|s| s.as_str()).unwrap_or("");
            sheet.write_with_format(r, (col_idx + fixed_cols.len()) as u16, value, cell_format)
                .map_err(|e| format!("写入失败: {}", e))?;
        }
    }

    // 设置列宽
    for i in 0..(fixed_cols.len() + all_columns.len()) {
        sheet.set_column_width(i as u16, 15)
            .map_err(|e| format!("设置列宽失败: {}", e))?;
    }

    Ok(())
}

/// 原表模式：按源工作表分段堆叠写入单张工作表
/// 每段结构：标题行(filename · sheet_name) -> 表头行 -> 数据行 -> 空行
/// 不加 工作表/行号/匹配列 等附加列，各表用各自表头互不合并
fn write_original_mode_sheet(
    sheet: &mut rust_xlsxwriter::Worksheet,
    results: &[ExcelSearchResult],
    header_format: &rust_xlsxwriter::Format,
    cell_format: &rust_xlsxwriter::Format,
) -> Result<(), String> {
    use rust_xlsxwriter::Format;

    let title_format = Format::new().set_bold().set_font_size(12);

    // 按 (path, sheet_name) 分组，保留首次出现顺序
    let mut group_order: Vec<(String, String)> = Vec::new();
    let mut groups: HashMap<(String, String), Vec<&ExcelSearchResult>> = HashMap::new();
    for r in results {
        let k = (r.path.clone(), r.sheet_name.clone());
        if !groups.contains_key(&k) {
            group_order.push(k.clone());
        }
        groups.entry(k).or_default().push(r);
    }

    let mut row: u32 = 0;
    let mut max_cols: usize = 0;

    for key in &group_order {
        let group = match groups.get(key) {
            Some(g) if !g.is_empty() => g,
            _ => continue,
        };

        // 该表有序列名：优先用 headers（原始顺序），否则回退到 row_data 键并集
        let columns: Vec<String> = {
            let first_headers = group[0].headers.clone();
            if !first_headers.is_empty() {
                first_headers
            } else {
                let mut cols: Vec<String> = Vec::new();
                for r in group {
                    for col in r.row_data.keys() {
                        if !cols.contains(col) {
                            cols.push(col.clone());
                        }
                    }
                }
                cols
            }
        };
        if columns.len() > max_cols {
            max_cols = columns.len();
        }

        let primary = group[0];
        let title = format!("{} · {}", primary.filename, primary.sheet_name);

        // 标题行
        sheet.write_with_format(row, 0, title.as_str(), &title_format)
            .map_err(|e| format!("写入失败: {}", e))?;
        row += 1;

        // 表头行
        for (c, col) in columns.iter().enumerate() {
            sheet.write_with_format(row, c as u16, col.as_str(), header_format)
                .map_err(|e| format!("写入失败: {}", e))?;
        }
        row += 1;

        // 数据行
        for r in group {
            for (c, col) in columns.iter().enumerate() {
                let value = r.row_data.get(col).map(|s| s.as_str()).unwrap_or("");
                sheet.write_with_format(row, c as u16, value, cell_format)
                    .map_err(|e| format!("写入失败: {}", e))?;
            }
            row += 1;
        }

        // 空行分隔
        row += 1;
    }

    for i in 0..max_cols {
        sheet.set_column_width(i as u16, 15)
            .map_err(|e| format!("设置列宽失败: {}", e))?;
    }

    Ok(())
}

// ============================================================
// Word 报告生成
// ============================================================

/// 将搜索结果生成 Word 报告
pub fn export_to_word(
    exact_results: &[ExcelSearchResult],
    associative_results: &[AssociativeMatchResult],
    output_path: &str,
    keyword: &str,
) -> Result<(), String> {
    use docx_rs::*;

    let mut doc = Docx::new();

    // ---- 标题 ----
    doc = doc.add_paragraph(
        Paragraph::new()
            .add_run(
                Run::new()
                    .add_text(format!("医院信息检索报告"))
                    .size(48)
                    .bold()
            )
            .align(AlignmentType::Center)
    );

    doc = doc.add_paragraph(Paragraph::new().add_run(Run::new().add_text("")));

    // ---- 搜索信息 ----
    doc = doc.add_paragraph(
        Paragraph::new()
            .add_run(
                Run::new()
                    .add_text(format!("搜索关键字：{}", keyword))
                    .size(24)
            )
    );
    doc = doc.add_paragraph(
        Paragraph::new()
            .add_run(
                Run::new()
                    .add_text(format!("精确匹配结果：{} 条", exact_results.len()))
                    .size(24)
            )
    );
    doc = doc.add_paragraph(
        Paragraph::new()
            .add_run(
                Run::new()
                    .add_text(format!(
                        "关联匹配结果：{} 组，共 {} 条关联记录",
                        associative_results.len(),
                        associative_results.iter().map(|a| a.related_records.len()).sum::<usize>()
                    ))
                    .size(24)
            )
    );

    doc = doc.add_paragraph(Paragraph::new().add_run(Run::new().add_text("")));

    // ---- 精确匹配结果 ----
    doc = doc.add_paragraph(
        Paragraph::new()
            .add_run(
                Run::new()
                    .add_text("一、精确匹配结果")
                    .size(32)
                    .bold()
            )
    );

    if exact_results.is_empty() {
        doc = doc.add_paragraph(
            Paragraph::new()
                .add_run(Run::new().add_text("无精确匹配结果"))
        );
    } else {
        let mut table_rows: Vec<TableRow> = Vec::new();

        let mut all_columns = Vec::new();
        let mut seen = std::collections::HashSet::new();
        for result in exact_results {
            for col in result.row_data.keys() {
                if seen.insert(col.clone()) {
                    all_columns.push(col.clone());
                }
            }
        }

        // 表头行
        let mut header_cells = Vec::new();
        for h in &["文件名", "工作表", "行号", "匹配列"] {
            header_cells.push(
                TableCell::new()
                    .add_paragraph(
                        Paragraph::new()
                            .add_run(Run::new().add_text(*h).bold().size(20))
                    )
            );
        }
        for h in &all_columns {
            header_cells.push(
                TableCell::new()
                    .add_paragraph(
                        Paragraph::new()
                            .add_run(Run::new().add_text(h).bold().size(20))
                    )
            );
        }
        table_rows.push(TableRow::new(header_cells));

        // 数据行
        for result in exact_results {
            let mut cells = Vec::new();
            cells.push(cell(&result.filename));
            cells.push(cell(&result.sheet_name));
            cells.push(cell(&result.row_number.to_string()));
            cells.push(cell(&result.matched_column));
            for col in &all_columns {
                let value = result.row_data.get(col).map(|s| s.as_str()).unwrap_or("");
                cells.push(cell(value));
            }
            table_rows.push(TableRow::new(cells));
        }

        doc = doc.add_table(Table::new(table_rows));
    }

    doc = doc.add_paragraph(Paragraph::new().add_run(Run::new().add_text("")));

    // ---- 关联匹配结果 ----
    doc = doc.add_paragraph(
        Paragraph::new()
            .add_run(
                Run::new()
                    .add_text("二、关联匹配结果")
                    .size(32)
                    .bold()
            )
    );

    if associative_results.is_empty() {
        doc = doc.add_paragraph(
            Paragraph::new()
                .add_run(Run::new().add_text("无关联匹配结果"))
        );
    } else {
        for (i, assoc) in associative_results.iter().enumerate() {
            doc = doc.add_paragraph(
                Paragraph::new()
                    .add_run(
                        Run::new()
                            .add_text(format!(
                                "{}. 主记录：{} (通过「{}」=「{}」关联)",
                                i + 1,
                                assoc.primary.matched_value,
                                assoc.linked_by,
                                assoc.linked_value
                            ))
                            .size(24)
                            .bold()
                    )
            );

            doc = doc.add_paragraph(
                Paragraph::new()
                    .add_run(
                        Run::new()
                            .add_text(format!(
                                "   来源文件：{} | 工作表：{} | 行号：{}",
                                assoc.primary.filename,
                                assoc.primary.sheet_name,
                                assoc.primary.row_number
                            ))
                            .size(20)
                    )
            );

            doc = doc.add_paragraph(
                Paragraph::new()
                    .add_run(
                        Run::new()
                            .add_text(format!("   关联记录（{} 条）：", assoc.related_records.len()))
                            .size(20)
                    )
            );

            for related in &assoc.related_records {
                doc = doc.add_paragraph(
                    Paragraph::new()
                        .add_run(
                            Run::new()
                                .add_text(format!(
                                    "     • {} | {} | 行{} | {}",
                                    related.filename,
                                    related.sheet_name,
                                    related.row_number,
                                    related.matched_value
                                ))
                                .size(20)
                        )
                );
            }

            doc = doc.add_paragraph(Paragraph::new().add_run(Run::new().add_text("")));
        }
    }

    // ---- 保存 ----
    let file = std::fs::File::create(output_path)
        .map_err(|e| format!("创建 Word 文件失败: {}", e))?;
    let buf_writer = std::io::BufWriter::new(file);
    doc.build().pack(buf_writer)
        .map_err(|e| format!("生成 Word 文档失败: {}", e))?;

    Ok(())
}

/// 辅助函数：创建 Word 表格单元格
fn cell(text: &str) -> docx_rs::TableCell {
    docx_rs::TableCell::new()
        .add_paragraph(
            docx_rs::Paragraph::new()
                .add_run(docx_rs::Run::new().add_text(text).size(20))
        )
}

// ============================================================
// 批量搜索：从指定 Excel 的指定区域读取值，逐一搜索
// ============================================================

/// 解析 A1 格式的单元格范围，返回 (起始行, 起始列, 结束行, 结束列)
/// 全部 1-based（与 Excel 一致）
///
/// 例如："C3:D3" → (3, 3, 3, 4)
///       "A1:B5" → (1, 1, 5, 2)
///       "C3"    → (3, 3, 3, 3)
fn parse_cell_range(range: &str) -> Result<(usize, usize, usize, usize), String> {
    let range = range.trim().to_uppercase();
    let parts: Vec<&str> = range.split(':').collect();

    if parts.is_empty() || parts.len() > 2 {
        return Err(format!("无效的范围格式: {}", range));
    }

    let parse_single = |s: &str| -> Result<(usize, usize), String> {
        // 分离字母部分和数字部分
        let col_str: String = s.chars().take_while(|c| c.is_ascii_alphabetic()).collect();
        let row_str: String = s.chars().skip_while(|c| c.is_ascii_alphabetic()).collect();

        if col_str.is_empty() || row_str.is_empty() {
            return Err(format!("无效的单元格: {}", s));
        }

        // 列字母 → 数字 (A=1, B=2, ..., Z=26, AA=27, ...)
        let mut col = 0usize;
        for c in col_str.chars() {
            col = col * 26 + (c as usize - 'A' as usize + 1);
        }

        let row: usize = row_str.parse::<usize>()
            .map_err(|_| format!("无效的行号: {}", row_str))?;

        Ok((row, col))
    };

    let (start_row, start_col) = parse_single(parts[0])?;

    if parts.len() == 1 {
        return Ok((start_row, start_col, start_row, start_col));
    }

    let (end_row, end_col) = parse_single(parts[1])?;

    // 确保 start <= end
    Ok((
        start_row.min(end_row),
        start_col.min(end_col),
        start_row.max(end_row),
        start_col.max(end_col),
    ))
}

/// 从指定 Excel 文件的指定工作表中读取指定范围的所有单元格值
pub fn read_cells_from_range(
    file_path: &str,
    sheet_name: &str,
    range: &str,
) -> Result<Vec<String>, String> {
    Ok(read_cells_from_range_with_sheets(file_path, sheet_name, range)?
        .into_iter().map(|(v, _)| v).collect())
}

/// 同 read_cells_from_range，但保留每个值来源的 sheet 名。
/// 返回 Vec<(value, sheet_name)>，用于按来源表分 sheet 导出。
///
/// 【为什么需要这个函数】判断模式导出 Excel 时，如果关键字来自多个表，
/// 需要知道每个关键字来自哪个表，才能按表分 sheet 导出。
/// read_cells_from_range 把多表结果拼平，丢失了 sheet 名。
///
/// sheet_name 为空时遍历所有表，每个值带其来源 sheet 名；
/// sheet_name 非空时只读指定表，sheet 名统一。
pub fn read_cells_from_range_with_sheets(
    file_path: &str,
    sheet_name: &str,
    range: &str,
) -> Result<Vec<(String, String)>, String> {
    let (start_row, start_col, end_row, end_col) = parse_cell_range(range)?;

    // 优先用轻量读取器：只解析目标行，不全量解析整个 sheet。
    // sheet_name 为空时遍历所有 sheet，各 sheet 的值带 sheet 名保留。
    match crate::lightweight_xlsx::read_range_lightweight(
        file_path, sheet_name, start_row, end_row, start_col, end_col,
    ) {
        Ok(sheet_results) => {
            let mut values: Vec<(String, String)> = Vec::new();
            for (sn, vs) in sheet_results {
                for v in vs {
                    values.push((v, sn.clone()));
                }
            }
            if !values.is_empty() || !sheet_name.is_empty() {
                return Ok(values);
            }
            // sheet_name 为空且没读到值，回退 calamine
        }
        Err(e) => {
            eprintln!("[read_cells] 轻量读取器失败，回退 calamine: {}", e);
        }
    }

    // 回退：calamine 全量解析（小文件或轻量读取器不支持的格式）
    use calamine::{open_workbook, Reader, Xlsx};
    let path = std::path::Path::new(file_path);
    let mut workbook: Xlsx<_> = open_workbook(path)
        .map_err(|e| format!("无法打开 Excel 文件: {}", e))?;

    let sheet_names = workbook.sheet_names().to_vec();
    let targets: Vec<String> = if sheet_name.is_empty() {
        sheet_names.clone()
    } else {
        sheet_names.iter().filter(|n| n.as_str() == sheet_name).cloned().collect()
    };

    let mut values = Vec::new();
    for target in &targets {
        let range_data = match workbook.worksheet_range(target) {
            Ok(r) => r,
            Err(_) => continue,
        };

        for row_idx in start_row..=end_row {
            let row_0based = row_idx - 1;
            for col_idx in start_col..=end_col {
                let col_0based = col_idx - 1;
                if let Some(cell) = range_data.get((row_0based, col_0based)) {
                    let s = data_to_string(cell);
                    if !s.is_empty() {
                        values.push((s, target.clone()));
                    }
                }
            }
        }
    }

    Ok(values)
}

/// 读取源文件关键字及其同行的关联值（配对），保留来源 sheet 名。
///
/// 关键字在 cell_range（如 G9:G11），关联值在 link_col 列、同行。
/// link_col 为列名（如"住院号"）或列字母（如"D"），按 sheet 的表头解析列位置。
/// 返回 [(keyword, link_value, sheet_name)]，link_col 为空时 link_value 返回空串。
///
/// 【注意】此函数返回完整列表（每行一个），不做去重。
/// 去重在 lib.rs 的 batch_search_excel 里做（dedup_kw_link），
/// 这样逐行模式才能用 kw_link 展开回完整列表。
pub fn read_keywords_with_link(
    file_path: &str,
    sheet_name: &str,
    range: &str,
    link_col: &str,
) -> Result<Vec<(String, String, String)>, String> {
    // 1. 先读关键字范围（带 sheet 名）
    let (start_row, start_col, end_row, end_col) = parse_cell_range(range)?;
    let keywords_with_sheet = read_cells_from_range_with_sheets(file_path, sheet_name, range)?;
    let keywords: Vec<String> = keywords_with_sheet.iter().map(|(k, _)| k.clone()).collect();
    eprintln!("[kw_link] 读到关键字 {} 个 (范围 {}, sheet '{}')", keywords.len(), range, sheet_name);

    if link_col.trim().is_empty() {
        return Ok(keywords_with_sheet.into_iter().map(|(k, sn)| (k, String::new(), sn)).collect());
    }

    // 2. 解析关联列：列字母 -> 0-based 索引；列名需读表头查找
    let link_col_idx = if let Some(idx) = column_letter_to_index(link_col.trim()) {
        Some(idx + 1) // 转 1-based
    } else {
        None
    };
    eprintln!("[kw_link] 关联列 '{}' 解析为列字母索引: {:?}", link_col, link_col_idx);

    // 3. 用轻量读取器读关联列（关键字所在行）
    let mut pairs: Vec<(String, String, String)> = Vec::new();
    if let Some(link_1based) = link_col_idx {
        // 读 link 列的同行单元格（带 sheet 名）
        let link_vals_with_sheet = read_cells_from_range_with_sheets(file_path, sheet_name,
            &format!("{}{}:{}{}", col_idx_to_letter(link_1based), start_row,
                     col_idx_to_letter(link_1based), end_row))?;
        // 配对（按顺序；若行数不一致取短的）
        for (i, (k, sn)) in keywords_with_sheet.iter().enumerate() {
            let v = link_vals_with_sheet.get(i).map(|(lv, _)| lv.clone()).unwrap_or_default();
            pairs.push((k.clone(), v, sn.clone()));
        }
    } else {
        // 列名解析：回退用 calamine 读表头确定列字母（开销小，只读表头行）
        // 简化处理：用轻量读取器读第1行所有列，找匹配列名
        use calamine::{open_workbook, Reader, Xlsx};
        let path = std::path::Path::new(file_path);
        let mut workbook: Xlsx<_> = open_workbook(path)
            .map_err(|e| format!("无法打开 Excel 文件: {}", e))?;
        let sheet_names = workbook.sheet_names().to_vec();
        let targets: Vec<String> = if sheet_name.is_empty() {
            sheet_names.clone()
        } else {
            sheet_names.iter().filter(|n| n.as_str() == sheet_name).cloned().collect()
        };

        // 找到包含该列名的表，确定列字母
        let mut found_col_letter: Option<String> = None;
        for t in &targets {
            if let Ok(rd) = workbook.worksheet_range(t) {
                if let Some(header_row) = rd.rows().next() {
                    for (ci, cell) in header_row.iter().enumerate() {
                        if data_to_string(cell).trim() == link_col.trim() {
                            found_col_letter = Some(col_idx_to_letter(ci + 1));
                            break;
                        }
                    }
                }
            }
            if found_col_letter.is_some() { break; }
        }
        let letter = found_col_letter.ok_or_else(|| format!("找不到关联列: {}", link_col))?;
        let link_vals_with_sheet = read_cells_from_range_with_sheets(file_path, sheet_name,
            &format!("{}{}:{}{}", letter, start_row, letter, end_row))?;
        for (i, (k, sn)) in keywords_with_sheet.iter().enumerate() {
            let v = link_vals_with_sheet.get(i).map(|(lv, _)| lv.clone()).unwrap_or_default();
            pairs.push((k.clone(), v, sn.clone()));
        }
    }

    Ok(pairs)
}

/// 列索引(1-based)转列字母（1->A, 27->AA）
fn col_idx_to_letter(mut idx: usize) -> String {
    let mut s = String::new();
    while idx > 0 {
        idx -= 1;
        s.insert(0, (b'A' + (idx % 26) as u8) as char);
        idx /= 26;
    }
    s
}

/// 批量搜索配置
#[derive(Debug, Deserialize)]
pub struct BatchSearchConfig {
    /// 源 Excel 文件路径
    pub source_file: String,
    /// 源工作表名
    pub source_sheet: String,
    /// 单元格范围（如 "C3:D3"）
    pub cell_range: String,
    /// 搜索目录列表（支持多个目录）
    pub search_dirs: Vec<String>,
    /// 是否启用关联匹配
    pub enable_associative: bool,
    /// 关联列
    pub associative_columns: String,
    /// 是否区分大小写
    pub case_sensitive: bool,
    /// 最大结果数
    pub max_results: usize,

    /// 条件搜索：指定要搜索的列名或列字母（逗号分隔）
    #[serde(default)]
    pub search_columns: String,

    /// 条件搜索：指定要搜索的工作表名（逗号分隔）
    #[serde(default)]
    pub search_sheets: String,

    /// 搜索深度：1=只搜根目录，2=进一层子文件夹。默认 1。
    #[serde(default = "default_search_depth")]
    pub search_depth: usize,

    /// 是否使用索引（SQLite）。默认开启。
    #[serde(default = "default_true")]
    pub use_index: bool,

    /// 关联校验：源文件的关联列名（取值用）
    #[serde(default)]
    pub link_source_col: String,
    /// 关联校验：搜索范围命中行的关联列名（比对用）
    #[serde(default)]
    pub link_target_col: String,
    /// 关联校验相似度阈值（0~1，默认 0.8）。精确相等优先，不等再算相似度。
    #[serde(default = "default_link_threshold")]
    pub link_threshold: f64,

    /// 是否去重（默认 true）: true=只保留唯一组合；false=保留源文件每行
    #[serde(default = "default_true")]
    pub dedup_keywords: bool,

    /// 是否启用统计模式
    #[serde(default)]
    pub enable_count: bool,

    /// 是否启用"判断是否出现"模式
    #[serde(default)]
    pub enable_presence: bool,

    /// 是否启用聚合统计模式
    #[serde(default)]
    pub enable_aggregate: bool,
    #[serde(default)]
    pub sum_fields: String,
    #[serde(default)]
    pub distinct_fields: String,
    #[serde(default)]
    pub total_fields: String,
}

/// 统计结果：每个关键字的行数统计
#[derive(Debug, Serialize, Deserialize, Clone)]
pub struct BatchSearchResult {
    /// 从这个单元格提取的关键字
    pub keyword: String,
    /// 精确匹配结果
    pub exact_results: Vec<ExcelSearchResult>,
    /// 关联匹配结果
    pub associative_results: Vec<AssociativeMatchResult>,
}

/// 统计结果
#[derive(Debug, Serialize, Deserialize, Clone)]
pub struct KeywordCount {
    pub keyword: String,
    pub count: u64,
}

/// 出现判断结果
#[derive(Debug, Serialize, Deserialize, Clone)]
pub struct KeywordPresence {
    pub keyword: String,
    pub present: String, // "是" 或 "否"
    /// 关键字来源的工作表名（用于按表分sheet导出）。单表时为空。
    #[serde(default)]
    pub source_sheet: String,
}

// ============================================================
// 聚合统计
// ============================================================

/// 单个字段的求和结果
#[derive(Debug, Serialize, Deserialize, Clone)]
pub struct FieldSum {
    pub field: String,
    pub sum: f64,
    pub count: u64, // 实际参与求和的数值个数（非数值被跳过）
}

/// 单个字段的去重种类统计
#[derive(Debug, Serialize, Deserialize, Clone)]
pub struct FieldDistinct {
    pub field: String,
    pub distinct_count: u64, // 去重后种类数
    pub total_count: u64,    // 非空值总数
}

/// 合计：对若干求和字段的结果再求和
#[derive(Debug, Serialize, Deserialize, Clone)]
pub struct GrandTotal {
    pub fields: String, // 参与合计的字段，如 "红会金额+押金"
    pub total: f64,
}

/// 聚合统计结果（每个关键字一份）
#[derive(Debug, Serialize, Deserialize, Clone)]
pub struct AggregationResult {
    pub keyword: String,
    pub total_rows: u64,
    pub sums: Vec<FieldSum>,
    pub distinct_counts: Vec<FieldDistinct>,
    pub grand_total: Option<GrandTotal>,
}

/// 解析字段列表（逗号/分号分隔，支持全角）
/// 解析用户输入的字段列表（逗号/分号分隔，支持全角），返回去空字符串数组
/// 用于聚合统计中的求和字段、去重字段、合计字段的输入解析
pub fn parse_field_list(fields: &str) -> Vec<String> {
    let raw = fields.trim();
    if raw.is_empty() {
        return Vec::new();
    }
    // 归一化分隔符：全角逗号、全角分号、英文分号 -> 英文逗号
    let normalized = raw.replace('，', ",").replace('；', ",").replace(';', ",");
    normalized.split(',')
        .map(|t| t.trim().to_string())
        .filter(|t| !t.is_empty())
        .collect()
}

/// 把单元格字符串解析为数字。
/// 判断两个值是否"关联匹配"，按内容自动选策略：
/// - 纯数字串（电话号、身份证号等）：编辑距离容错，错的位数 ≤ max(2, 长度的10%) 算相似
///   比对前先剥离非数字字符（空格、横线、+86 前缀等），避免格式差异误判
/// - 其他（含中文地址等）：最长公共子串长度 ≥ 较短串的 threshold（默认0.5）算相似
/// - 精确相等 / 包含关系 优先通过
/// 大小写不敏感、去首尾空格。
/// 判断两个值是否"关联匹配"，按内容自动选策略：
/// - 纯数字串（电话号、身份证号等）：编辑距离容错，错的位数 ≤ max(2, 长度×10%) 算相似
///   比对前先剥离非数字字符（空格、横线、+86 前缀等），避免格式差异误判
/// - 其他（含中文地址等）：最长公共子串长度 ≥ 较短串的 threshold（默认 0.5）算相似
/// - 精确相等 / 包含关系（短串是长串子串）优先通过，不论上述策略
/// 大小写不敏感、去首尾空格。
/// 注意：threshold 只影响地址类（公共子串占比），电话号固定容错不受此值影响。
pub fn link_match(source_val: &str, target_val: &str, threshold: f64) -> bool {
    let s = source_val.trim().to_lowercase();
    let t = target_val.trim().to_lowercase();
    if s.is_empty() && t.is_empty() {
        return true;
    }
    if s.is_empty() || t.is_empty() {
        return false;
    }
    // 精确相等
    if s == t {
        return true;
    }
    // 包含关系（短串是长串的子串）
    if s.contains(&t) || t.contains(&s) {
        return true;
    }

    // 对数字内容剥离非数字字符后重新判定（电话号常见带空格/横线/+86）
    let s_digits: String = s.chars().filter(|c| c.is_ascii_digit()).collect();
    let t_digits: String = t.chars().filter(|c| c.is_ascii_digit()).collect();
    let looks_numeric = !s_digits.is_empty()
        && s.chars().all(|c| c.is_ascii_digit() || " -+()".contains(c))
        && !t_digits.is_empty()
        && t.chars().all(|c| c.is_ascii_digit() || " -+()".contains(c));

    if looks_numeric {
        // 剥离后精确相等
        if s_digits == t_digits {
            return true;
        }
        // 剥离后包含关系（如一个是 +86 前缀的长号）
        if s_digits.contains(&t_digits) || t_digits.contains(&s_digits) {
            return true;
        }
        // 编辑距离容错
        let dist = levenshtein(&s_digits, &t_digits);
        let max_len = s_digits.len().max(t_digits.len());
        let allow = ((2.0_f64).max(max_len as f64 * 0.1)).ceil() as usize;
        return dist <= allow;
    }

    let sc: Vec<char> = s.chars().collect();
    let tc: Vec<char> = t.chars().collect();

    // 含中文/字母：最长公共子串占短串比例 ≥ threshold
    let lcs = longest_common_substring_len(&sc, &tc);
    let min_len = sc.len().min(tc.len());
    let ratio = lcs as f64 / min_len as f64;
    let thr = if threshold > 0.0 && threshold <= 1.0 { threshold } else { 0.5 };
    ratio >= thr
}

/// 最长公共子串长度（按字符）
fn longest_common_substring_len(a: &[char], b: &[char]) -> usize {
    let (n, m) = (a.len(), b.len());
    if n == 0 || m == 0 { return 0; }
    let mut prev = vec![0usize; m + 1];
    let mut curr = vec![0usize; m + 1];
    let mut best = 0;
    for i in 1..=n {
        for j in 1..=m {
            curr[j] = if a[i-1] == b[j-1] {
                prev[j-1] + 1
            } else {
                0
            };
            if curr[j] > best { best = curr[j]; }
        }
        std::mem::swap(&mut prev, &mut curr);
    }
    best
}

/// 莱文斯坦编辑距离
fn levenshtein(a: &str, b: &str) -> usize {
    let a: Vec<char> = a.chars().collect();
    let b: Vec<char> = b.chars().collect();
    let (n, m) = (a.len(), b.len());
    if n == 0 { return m; }
    if m == 0 { return n; }
    let mut prev: Vec<usize> = (0..=m).collect();
    let mut curr: Vec<usize> = vec![0; m + 1];
    for i in 1..=n {
        curr[0] = i;
        for j in 1..=m {
            let cost = if a[i-1] == b[j-1] { 0 } else { 1 };
            curr[j] = (prev[j] + 1).min(curr[j-1] + 1).min(prev[j-1] + cost);
        }
        std::mem::swap(&mut prev, &mut curr);
    }
    prev[m]
}

/// 规则：移除千分位逗号和货币符号后，必须是纯数字（可含小数点、负号）。
/// 含字母、斜杠（如日期 "2026/7/6"）、中文单位等则视为非数值返回 None。
pub fn parse_number(s: &str) -> Option<f64> {
    let s = s.trim();
    if s.is_empty() {
        return None;
    }
    // 移除千分位逗号、货币符号、空格
    let cleaned: String = s.chars()
        .filter(|c| *c != ',' && *c != '¥' && *c != '$' && *c != '€' && *c != ' ' && *c != '\u{a0}')
        .collect();
    if cleaned.is_empty() {
        return None;
    }
    // 必须全部是数字/小数点/负号，否则视为非数值
    let valid = cleaned.chars().all(|c| c.is_ascii_digit() || c == '.' || c == '-');
    if !valid {
        return None;
    }
    // 小数点不能超过一个
    if cleaned.matches('.').count() > 1 {
        return None;
    }
    cleaned.parse::<f64>().ok()
}

/// 对一组匹配行执行聚合统计：求和、去重种类统计、合计。
/// 这是 calamine 和 SQLite 索引两条路径的公共聚合函数，两者都先获取匹配行再调此函数。
/// sum_fields：对每个字段累加数值（parse_number 解析非数值则跳过）
/// distinct_fields：对每个字段统计去重后的种类数
/// total_fields：选定的求和字段子集，把它们的和再相加
pub fn aggregate_matched(
    matched: &[ExcelSearchResult],
    keyword: &str,
    sum_fields: &[String],
    distinct_fields: &[String],
    total_fields: &[String],
) -> AggregationResult {
    let total_rows = matched.len() as u64;

    // 求和：对每个字段累加数值
    let sums: Vec<FieldSum> = sum_fields.iter().map(|field| {
        let mut sum = 0.0;
        let mut count = 0u64;
        for r in matched {
            if let Some(v) = r.row_data.get(field) {
                if let Some(n) = parse_number(v) {
                    sum += n;
                    count += 1;
                }
            }
        }
        FieldSum { field: field.clone(), sum, count }
    }).collect();

    // 去重种类统计
    let distinct_counts: Vec<FieldDistinct> = distinct_fields.iter().map(|field| {
        let mut seen = std::collections::HashSet::new();
        let mut total = 0u64;
        for r in matched {
            if let Some(v) = r.row_data.get(field) {
                if !v.is_empty() {
                    seen.insert(v.clone());
                    total += 1;
                }
            }
        }
        FieldDistinct { field: field.clone(), distinct_count: seen.len() as u64, total_count: total }
    }).collect();

    // 合计：对 total_fields 中各字段的求和结果再相加
    let grand_total = if total_fields.is_empty() {
        None
    } else {
        // 构建字段->和 映射（求和结果已有则复用，否则即时计算）
        let sum_map: std::collections::HashMap<&str, f64> = sums.iter()
            .map(|s| (s.field.as_str(), s.sum)).collect();
        let mut total = 0.0;
        let mut used: Vec<&str> = Vec::new();
        for tf in total_fields {
            let val = sum_map.get(tf.as_str()).copied().unwrap_or_else(|| {
                // 不在求和字段里，即时计算
                let mut s = 0.0;
                for r in matched {
                    if let Some(v) = r.row_data.get(tf) {
                        if let Some(n) = parse_number(v) {
                            s += n;
                        }
                    }
                }
                s
            });
            total += val;
            used.push(tf.as_str());
        }
        Some(GrandTotal {
            fields: used.join(" + "),
            total,
        })
    };

    AggregationResult {
        keyword: keyword.to_string(),
        total_rows,
        sums,
        distinct_counts,
        grand_total,
    }
}

/// 聚合统计（calamine 路径）：对每个关键字获取匹配行后聚合
pub fn aggregate_results(
    excel_files: &[ExcelFile],
    keywords: &[String],
    case_sensitive: bool,
    search_columns: &str,
    search_sheets: &str,
    sum_fields: &[String],
    distinct_fields: &[String],
    total_fields: &[String],
) -> Vec<AggregationResult> {
    keywords.iter().map(|keyword| {
        // 聚合需要全部匹配行，max_results=0 表示不限
        let matched = search_exact(
            excel_files, keyword, case_sensitive, 0,
            search_columns, search_sheets,
        );
        aggregate_matched(&matched, keyword, sum_fields, distinct_fields, total_fields)
    }).collect()
}

/// 判断每个关键字是否出现在搜索范围内（次数>0为"是"，否则"否"）
/// 重用 count_keywords 逻辑
pub fn check_presence(
    excel_files: &[ExcelFile],
    keywords: &[String],
    case_sensitive: bool,
    search_columns: &str,
    search_sheets: &str,
) -> Vec<KeywordPresence> {
    let counts = count_keywords(excel_files, keywords, case_sensitive, search_columns, search_sheets);
    counts.into_iter().map(|c| KeywordPresence {
        keyword: c.keyword,
        present: if c.count > 0 { "是".to_string() } else { "否".to_string() },
        source_sheet: String::new(),
    }).collect()
}

/// 统计模式：对每个关键字统计它在搜索范围内出现的行数（同一行多次命中只算1次）
/// 受 search_columns、search_sheets 过滤（同搜索语义）
/// 批量优化：一次遍历每个 sheet 的每行，同时检查所有关键字，避免 N 次全表扫描
// ============================================================
// Aho-Corasick 多模式匹配辅助（方案 B：单遍扫描所有关键字）
// ============================================================

/// 构建关键字匹配器。case_insensitive 时模式统一做 Unicode 小写折叠。
/// 空关键字不进入匹配器（aho-corasick 不允许空模式），由调用方单独处理。
pub(crate) fn ac_build(keywords: &[String], case_sensitive: bool) -> aho_corasick::AhoCorasick {
    let pats: Vec<String> = keywords
        .iter()
        .filter(|k| !k.is_empty())
        .map(|k| if case_sensitive { k.clone() } else { k.to_lowercase() })
        .collect();
    aho_corasick::AhoCorasickBuilder::new()
        .build(&pats)
        .expect("构建关键字匹配器失败")
}

/// 扫描单个单元格文本，把命中的关键字索引置 true。
/// case_insensitive 时按 Unicode 小写折叠（与 to_lowercase 语义一致）；
/// 值不含 ASCII 大写字母时零分配（中文/数字场景无开销）。
pub(crate) fn ac_scan_bool(
    hits: &mut [bool],
    matcher: &aho_corasick::AhoCorasick,
    value: &str,
    case_sensitive: bool,
) {
    if case_sensitive {
        for m in matcher.find_overlapping_iter(value.as_bytes()) {
            hits[m.pattern().as_usize()] = true;
        }
    } else {
        let lv = if value.chars().any(|c| c.is_uppercase()) {
            std::borrow::Cow::Owned(value.to_lowercase())
        } else {
            std::borrow::Cow::Borrowed(value)
        };
        for m in matcher.find_overlapping_iter(lv.as_bytes()) {
            hits[m.pattern().as_usize()] = true;
        }
    }
}

/// 统计模式：对每个关键字统计它在搜索范围内出现的行数（同一行多次命中只算1次）
/// 受 search_columns、search_sheets 过滤（同搜索语义）
/// 【方案 B】Aho-Corasick 单遍匹配：一次扫描同时检查所有关键字，
/// 复杂度 O(单元格文本总长度)，与关键字数量无关（原实现为 O(单元格数 × 关键字数)）。
pub fn count_keywords(
    excel_files: &[ExcelFile],
    keywords: &[String],
    case_sensitive: bool,
    search_columns: &str,
    search_sheets: &str,
) -> Vec<KeywordCount> {
    if keywords.is_empty() {
        return Vec::new();
    }

    let matcher = ac_build(keywords, case_sensitive);
    let empty_ids: Vec<usize> = keywords.iter().enumerate()
        .filter(|(_, k)| k.is_empty())
        .map(|(i, _)| i)
        .collect();
    let sheet_filter = parse_sheet_filter(search_sheets);

    let mut counts: Vec<u64> = vec![0; keywords.len()];
    let mut hits: Vec<bool> = vec![false; keywords.len()];

    for file in excel_files.iter() {
        for sheet in &file.sheets {
            if !sheet_matches(&sheet.sheet_name, &sheet_filter) {
                continue;
            }
            let col_filter = resolve_search_columns(search_columns, &sheet.headers);

            for row in sheet.rows.iter() {
                hits.fill(false);
                let mut any_cell = false;
                for (col_name, col_value) in row.iter() {
                    if let Some(ref filter) = col_filter {
                        if !filter.contains(col_name) { continue; }
                    }
                    any_cell = true;
                    ac_scan_bool(&mut hits, &matcher, col_value, case_sensitive);
                }
                // 空关键字：只要该行有过滤范围内的单元格即视为命中（contains("") 语义）
                if any_cell {
                    for &e in &empty_ids {
                        hits[e] = true;
                    }
                    for (i, &h) in hits.iter().enumerate() {
                        if h {
                            counts[i] += 1;
                        }
                    }
                }
            }
        }
    }

    keywords.iter().enumerate().map(|(i, kw)| KeywordCount {
        keyword: kw.clone(),
        count: counts[i],
    }).collect()
}
/// 从指定范围读取所有值，然后对每个值执行搜索（串行）
pub fn batch_search_from_range(
    config: &BatchSearchConfig,
) -> Result<Vec<BatchSearchResult>, String> {

    // 第一步：读取源范围中的所有值
    let t0 = std::time::Instant::now();
    let keywords = read_cells_from_range(
        &config.source_file,
        &config.source_sheet,
        &config.cell_range,
    )?;
    eprintln!("[batch] 读源关键字 {} 个 耗时 {:?}ms", keywords.len(), t0.elapsed().as_millis());

    if keywords.is_empty() {
        return Err("指定范围内没有找到任何值".into());
    }

    // 第二步：读取所有搜索目录中的 Excel 文件
    let t1 = std::time::Instant::now();
    let excel_files = read_all_excel_files(&config.search_dirs, config.search_depth)?;
    eprintln!("[batch] 读搜索目录文件 {} 个 耗时 {:?}ms", excel_files.len(), t1.elapsed().as_millis());

    // 第三步：串行搜索每个关键字
    let t2 = std::time::Instant::now();
    let results: Vec<BatchSearchResult> = keywords.iter().map(|keyword| {
        let exact = search_exact(
            &excel_files,
            keyword,
            config.case_sensitive,
            config.max_results,
            &config.search_columns,
            &config.search_sheets,
        );

        let associative = if config.enable_associative {
            search_associative(
                &excel_files,
                keyword,
                &config.associative_columns,
                config.case_sensitive,
                config.max_results,
                &config.search_columns,
                &config.search_sheets,
            )
        } else {
            Vec::new()
        };

        BatchSearchResult {
            keyword: keyword.clone(),
            exact_results: exact,
            associative_results: associative,
        }
    }).collect();
    eprintln!("[batch] 搜索 {} 个关键字 耗时 {:?}ms", keywords.len(), t2.elapsed().as_millis());

    Ok(results)
}

/// 多关键词搜索
/// 支持同时搜索多个关键字，每个关键字的结果独立返回（串行）
pub fn search_multi_keyword(
    excel_files: &[ExcelFile],
    keywords: &[String],
    case_sensitive: bool,
    enable_associative: bool,
    associative_columns: &str,
    max_results: usize,
    search_columns: &str,
    search_sheets: &str,
) -> Vec<BatchSearchResult> {

    keywords.iter().map(|keyword| {
        let exact = search_exact(
            excel_files,
            keyword,
            case_sensitive,
            max_results,
            search_columns,
            search_sheets,
        );

        let associative = if enable_associative {
            search_associative(
                excel_files,
                keyword,
                associative_columns,
                case_sensitive,
                max_results,
                search_columns,
                search_sheets,
            )
        } else {
            Vec::new()
        };

        BatchSearchResult {
            keyword: keyword.clone(),
            exact_results: exact,
            associative_results: associative,
        }
    }).collect()
}

// ============================================================
// 测试
// ============================================================

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn test_read_specific_file() {
        let path = std::path::Path::new(
            r"C:\Users\Huawei\Documents\xwechat_files\wxid_t13abht96qpw22_b07a\msg\file\2026-07\2026年患者检查.xlsx"
        );

        if !path.exists() {
            println!("文件不存在: {:?}", path);
            return;
        }

        println!("文件存在，开始读取...");
        let t0 = std::time::Instant::now();

        match read_excel_file(path) {
            Ok(excel) => {
                let elapsed = t0.elapsed();
                println!("文件: {} (读取耗时: {:?})", excel.filename, elapsed);
                let mut total_cells: usize = 0;
                for sheet in &excel.sheets {
                    let cells: usize = sheet.rows.iter().map(|r| r.len()).sum();
                    total_cells += cells;
                    println!("工作表: {} | 表头列数: {} | 数据行数: {} | 单元格数: {}",
                             sheet.sheet_name, sheet.headers.len(), sheet.rows.len(), cells);
                    println!("  表头: {:?}", sheet.headers);

                    // 打印前 5 行
                    for (i, row) in sheet.rows.iter().take(5).enumerate() {
                        println!("  行 {}: {:?}", i + 2, row);
                    }

                    // 搜索 "王优娥"
                    for (i, row) in sheet.rows.iter().enumerate() {
                        for (col, val) in row.iter() {
                            if val.contains("王优娥") {
                                println!("找到! 行{} 列[{}] = {}", i + 2, col, val);
                            }
                        }
                    }
                }
                println!("全部工作表单元格总数: {}", total_cells);
            }
            Err(e) => {
                println!("读取失败: {}", e);
            }
        }
    }

    /// 验证原表模式导出能生成文件且按表分段
    #[test]
    fn test_export_original_mode() {
        let mk = |path: &str, fname: &str, sheet: &str, headers: Vec<&str>, vals: Vec<&str>| {
            let mut row_data = HashMap::new();
            for (i, h) in headers.iter().enumerate() {
                row_data.insert((*h).to_string(), vals.get(i).copied().unwrap_or("").to_string());
            }
            ExcelSearchResult {
                path: path.to_string(),
                filename: fname.to_string(),
                sheet_name: sheet.to_string(),
                row_number: 2,
                matched_column: headers.get(0).unwrap().to_string(),
                matched_value: vals.get(0).copied().unwrap_or("").to_string(),
                row_data,
                headers: headers.iter().map(|s| (*s).to_string()).collect(),
                file_size: 100,
                modified: 0,
            }
        };

        // 两张不同表（列不同），模拟"原汁原味"
        let results = vec![
            mk("/a/价格表.xlsx", "价格表.xlsx", "7月", vec!["序号", "品名", "价格"], vec!["1", "苹果", "5"]),
            mk("/a/年龄表.xlsx", "年龄表.xlsx", "7月", vec!["姓名", "年龄"], vec!["张三", "30"]),
        ];

        let out = std::env::temp_dir().join("fs_export_original_test.xlsx");
        export_to_excel(&results, &[], out.to_string_lossy().as_ref(), "测试", true)
            .expect("原表模式导出失败");

        assert!(out.exists(), "导出文件未生成");
        let _ = std::fs::remove_file(&out);
        println!("原表模式导出测试通过");
    }

    /// 诊断：验证"搜索指定列"在 SQLite 索引路径下的 SQL 逻辑
    /// 手动建最小索引，精确控制 col_index，直接测 search_exact_index
    #[test]
    fn diag_search_columns_index() {
        let db = std::env::temp_dir().join("fs_diag_sql.db");
        let db_str = db.to_string_lossy().to_string();
        let _ = std::fs::remove_file(&db);
        let _ = std::fs::remove_file(format!("{}-wal", db_str));
        let _ = std::fs::remove_file(format!("{}-shm", db_str));

        let conn = crate::sqlite_index::open_index(&db_str).unwrap();
        // 手动插入：模拟一张表
        //   列序号 0=序号, 1=检查日期, 2=姓名, 3=备注
        //   行2: 姓名=朱玉梅, 备注=无
        //   行3: 姓名=张三,   备注=朱玉梅要复查  ← 朱玉梅只在备注列
        let insert = |row: i32, col_name: &str, col_value: &str, col_index: i32| {
            conn.execute(
                "INSERT INTO cells (file_path, file_name, sheet_name, row_number, col_name, col_value, col_index, file_size, modified) VALUES (?1,'t.xlsx','S1',?2,?3,?4,?5,100,0)",
                rusqlite::params![ "/t.xlsx", row, col_name, col_value, col_index ],
            ).unwrap();
        };
        // 行2
        insert(2, "序号", "1", 0);
        insert(2, "检查日期", "2026/7/6", 1);
        insert(2, "姓名", "朱玉梅", 2);
        insert(2, "备注", "无", 3);
        // 行3
        insert(3, "序号", "2", 0);
        insert(3, "检查日期", "2026/7/7", 1);
        insert(3, "姓名", "张三", 2);
        insert(3, "备注", "朱玉梅要复查", 3);
        drop(conn);

        // 1. 不限列：朱玉梅命中 行2(姓名) 和 行3(备注) -> 期望 2 条
        let all = crate::sqlite_index::search_exact_index(&db_str, "朱玉梅", false, 5000, "", "").unwrap();
        println!("=== 不限列: {} 条", all.len());
        for r in &all {
            println!("  行{} 匹配列={}", r.row_number, r.matched_column);
        }

        // 2. 只搜姓名列(col_index=2)：只有 行2 的姓名=朱玉梅 -> 期望 1 条
        let only_name = crate::sqlite_index::search_exact_index(&db_str, "朱玉梅", false, 5000, "姓名", "").unwrap();
        println!("=== 仅搜姓名列: {} 条", only_name.len());
        for r in &only_name {
            println!("  行{} 匹配列={}", r.row_number, r.matched_column);
        }
        assert_eq!(only_name.len(), 1, "姓名列过滤应只返回1条（行2）");
        assert_eq!(only_name[0].row_number, 2);

        // 3. 只搜备注列(col_index=3)：只有 行3 的备注含朱玉梅 -> 期望 1 条
        let only_remark = crate::sqlite_index::search_exact_index(&db_str, "朱玉梅", false, 5000, "备注", "").unwrap();
        println!("=== 仅搜备注列: {} 条", only_remark.len());
        assert_eq!(only_remark.len(), 1, "备注列过滤应只返回1条（行3）");
        assert_eq!(only_remark[0].row_number, 3);

        // 4. 只搜检查日期列：朱玉梅不在该列 -> 期望 0 条
        let only_date = crate::sqlite_index::search_exact_index(&db_str, "朱玉梅", false, 5000, "检查日期", "").unwrap();
        println!("=== 仅搜检查日期列: {} 条（期望0）", only_date.len());
        assert_eq!(only_date.len(), 0, "检查日期列不应命中");

        // 5. 故意填一个不存在的列名"病人姓名"：期望 0 条（不应回退全量！）
        let nonexistent = crate::sqlite_index::search_exact_index(&db_str, "朱玉梅", false, 5000, "病人姓名", "").unwrap();
        println!("=== 搜不存在的列名'病人姓名': {} 条（期望0，不应回退全量）", nonexistent.len());
        assert_eq!(nonexistent.len(), 0, "不存在的列名应返回0条，不应回退全量搜索");

        // 6. 搜索指定表"S1"：表名匹配 -> 期望 2 条
        let in_s1 = crate::sqlite_index::search_exact_index(&db_str, "朱玉梅", false, 5000, "", "S1").unwrap();
        println!("=== 指定表'S1': {} 条", in_s1.len());
        assert_eq!(in_s1.len(), 2, "指定表S1应返回2条");

        // 7. 搜索指定表"其他表"：表名不匹配 -> 期望 0 条
        let in_other = crate::sqlite_index::search_exact_index(&db_str, "朱玉梅", false, 5000, "", "其他表").unwrap();
        println!("=== 指定表'其他表': {} 条（期望0）", in_other.len());
        assert_eq!(in_other.len(), 0, "表名不匹配应返回0条");

        let _ = std::fs::remove_file(&db);
        let _ = std::fs::remove_file(format!("{}-wal", db_str));
        let _ = std::fs::remove_file(format!("{}-shm", db_str));
        println!("=== SQLite 列过滤诊断全部通过 ===");
    }

    /// 回归：calamine 路径"搜索指定列"列名解析失败时不得回退全量
    #[test]
    fn test_search_columns_calamine_no_fallback() {
        let mk_row = |pairs: Vec<(&str, &str)>| -> HashMap<String, String> {
            pairs.into_iter().map(|(k, v)| (k.to_string(), v.to_string())).collect()
        };
        let headers = vec!["序号".to_string(), "姓名".to_string(), "备注".to_string()];
        let sheet = ExcelSheet {
            sheet_name: "S1".to_string(),
            headers: headers.clone(),
            rows: vec![
                mk_row(vec![("序号", "1"), ("姓名", "朱玉梅"), ("备注", "无")]),
                mk_row(vec![("序号", "2"), ("姓名", "张三"), ("备注", "朱玉梅要复查")]),
            ],
        };
        let file = ExcelFile { path: "/t.xlsx".to_string(), filename: "t.xlsx".to_string(), sheets: vec![sheet] };

        // 不限列：2 条（姓名 + 备注 都命中）
        let all = search_exact(&[file.clone()], "朱玉梅", false, 5000, "", "");
        assert_eq!(all.len(), 2, "不限列应2条");

        // 只搜姓名列：1 条
        let only_name = search_exact(&[file.clone()], "朱玉梅", false, 5000, "姓名", "");
        assert_eq!(only_name.len(), 1, "姓名列应1条");

        // 只搜备注列：1 条
        let only_remark = search_exact(&[file.clone()], "朱玉梅", false, 5000, "备注", "");
        assert_eq!(only_remark.len(), 1, "备注列应1条");

        // 不存在的列名：0 条（不得回退全量）
        let bad = search_exact(&[file], "朱玉梅", false, 5000, "病人姓名", "");
        assert_eq!(bad.len(), 0, "不存在的列名应0条，不得回退全量");
    }

    /// 关联校验多策略：电话号容错 + 地址公共子串
    #[test]
    fn test_link_match_strategies() {
        // 精确相等
        assert!(link_match("13800138000", "13800138000", 0.5));
        assert!(link_match("长安市人民路", "长安市人民路", 0.5));
        // 包含关系
        assert!(link_match("长安市", "长安市人民路1号", 0.5));

        // 电话号：纯数字，错1-2位算相似
        assert!(link_match("13800138000", "13800138001", 0.5), "电话号错1位应相似");
        assert!(link_match("13800138000", "13800138002", 0.5), "电话号错2位应相似");
        // 电话号错太多不算
        assert!(!link_match("13800138000", "13912345678", 0.5), "电话号差太多不应相似");

        // 电话号格式差异（空格/横线/+86）应判定相似
        assert!(link_match("138 0013 8000", "13800138000", 0.5), "带空格应相似");
        assert!(link_match("138-0013-8000", "13800138000", 0.5), "带横线应相似");
        assert!(link_match("+8613800138000", "13800138000", 0.5), "+86前缀应相似");
        // 阈值1.0时电话号仍按容错逻辑（不依赖阈值），错1位仍相似
        assert!(link_match("13800138000", "13800138001", 1.0), "阈值1.0电话号错1位仍相似");

        // 地址：公共子串占短串≥50%
        assert!(link_match("长安市人民路", "长安市解放路", 0.5), "都有'长安市'应相似");
        // 地址公共部分太少不算
        assert!(!link_match("长安市人民路1号", "北京市朝阳区", 0.5), "无公共子串不应相似");

        // 阈值调高更严格
        assert!(!link_match("长安市人民路", "长安市解放路", 0.8), "阈值0.8时'长安市'3字占6字50%不应过");
    }
}