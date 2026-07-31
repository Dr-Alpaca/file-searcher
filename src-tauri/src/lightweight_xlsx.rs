// ============================================================
// 轻量 xlsx 读取器：只读取指定工作表的指定单元格范围
// ============================================================
// 背景：calamine 的 worksheet_range 会全量解析整个 sheet（如 393 万单元格需 100 秒），
// 而"读源关键字"场景只需取一个小范围（如 G9:G11）。
// 本模块直接解析 xlsx 内部的 sheet XML + sharedStrings，只处理目标行，秒级完成。
// ============================================================

use std::io::{BufReader, Read};
use quick_xml::events::Event;
use quick_xml::Reader;

/// 列字母转 0-based 索引（A=0, B=1, ..., Z=25, AA=26）
fn col_letter_to_idx(letters: &str) -> Option<usize> {
    let mut idx: usize = 0;
    for c in letters.chars() {
        if !c.is_ascii_alphabetic() {
            return None;
        }
        idx = idx * 26 + (c.to_ascii_uppercase() as usize - 'A' as usize + 1);
    }
    if idx == 0 {
        return None;
    }
    Some(idx - 1)
}

/// 从单元格引用（如 "G9"、"AA12"）解析出 (row_1based, col_0based)
/// 用于快速定位 sheet XML 中的单元格位置，不依赖 calamine 的 Range 对象
fn parse_cell_ref(cell_ref: &str) -> Option<(usize, usize)> {
    let mut col_part = String::new();
    let mut row_part = String::new();
    for c in cell_ref.chars() {
        if c.is_ascii_alphabetic() {
            col_part.push(c);
        } else if c.is_ascii_digit() {
            row_part.push(c);
        }
    }
    if col_part.is_empty() || row_part.is_empty() {
        return None;
    }
    let row: usize = row_part.parse().ok()?;
    let col = col_letter_to_idx(&col_part)?;
    Some((row, col))
}

/// 把字节切片转成 String（丢失非法 UTF-8）
fn cow_str(bytes: &[u8]) -> String {
    String::from_utf8_lossy(bytes).into_owned()
}

/// 读取 sharedStrings.xml，构建索引->字符串映射
fn read_shared_strings<R: std::io::BufRead>(reader: R) -> Result<Vec<String>, String> {
    let mut xml = Reader::from_reader(reader);
    xml.trim_text(true);

    let mut strings: Vec<String> = Vec::new();
    let mut buf = Vec::new();
    let mut text_buf = String::new();
    let mut in_si = false; // 在 <si> 内
    let mut in_t = false; // 在 <t> 内

    loop {
        match xml.read_event_into(&mut buf) {
            Ok(Event::Start(e)) => {
                match e.name().as_ref() {
                    b"si" => { in_si = true; text_buf.clear(); }
                    b"t" => { in_t = true; }
                    _ => {}
                }
            }
            Ok(Event::End(e)) => {
                match e.name().as_ref() {
                    b"si" => {
                        strings.push(std::mem::take(&mut text_buf));
                        in_si = false;
                    }
                    b"t" => { in_t = false; }
                    _ => {}
                }
            }
            Ok(Event::Text(e)) => {
                if in_si && in_t {
                    text_buf.push_str(&e.unescape().map_err(|e| format!("XML 转义失败: {}", e))?);
                }
            }
            Ok(Event::Eof) => break,
            Err(e) => return Err(format!("解析 sharedStrings 失败: {}", e)),
            _ => {}
        }
        buf.clear();
    }
    Ok(strings)
}

/// 轻量读取指定工作表的指定单元格范围
///
/// file_path: xlsx 路径
/// sheet_name: 工作表名；为空字符串时遍历所有 sheet
/// start_row, end_row: 1-based 行范围（含）
/// start_col, end_col: 1-based 列范围（含）
///
/// 返回 [(sheet_name, 该表的单元格值列表)]，每个 sheet 一段。
/// sheet_name 为空时返回多个段；指定时通常返回一段。
pub fn read_range_lightweight(
    file_path: &str,
    sheet_name: &str,
    start_row: usize,
    end_row: usize,
    start_col: usize,
    end_col: usize,
) -> Result<Vec<(String, Vec<String>)>, String> {
    let file = std::fs::File::open(file_path)
        .map_err(|e| format!("无法打开文件 {}: {}", file_path, e))?;
    let mut archive = zip::ZipArchive::new(BufReader::new(file))
        .map_err(|e| format!("无法打开 xlsx (zip): {}", e))?;

    // 1. 读取 sharedStrings（可能不存在）
    let shared_strings: Vec<String> = match archive.by_name("xl/sharedStrings.xml") {
        Ok(f) => read_shared_strings(std::io::BufReader::new(f))?,
        Err(_) => Vec::new(),
    };

    // 2. 读取 workbook.xml 找到目标 sheet 的 r:id
    let mut workbook_xml = String::new();
    {
        let mut f = archive.by_name("xl/workbook.xml")
            .map_err(|e| format!("无法读取 workbook.xml: {}", e))?;
        f.read_to_string(&mut workbook_xml)
            .map_err(|e| format!("读取 workbook.xml 失败: {}", e))?;
    }
    // 解析 sheet name -> r:id 映射（sheet_name 为空则收集所有 sheet）
    let mut sheet_rids: Vec<(String, String)> = Vec::new();
    let mut all_sheet_names: Vec<String> = Vec::new();
    {
        let mut xml = Reader::from_str(&workbook_xml);
        xml.trim_text(true);
        let mut buf = Vec::new();
        loop {
            match xml.read_event_into(&mut buf) {
                Ok(Event::Empty(e)) | Ok(Event::Start(e)) => {
                    if e.name().as_ref() == b"sheet" {
                        let mut name = String::new();
                        let mut rid = String::new();
                        for attr in e.attributes().flatten() {
                            let key = attr.key.as_ref();
                            if key == b"name" {
                                name = cow_str(attr.value.as_ref());
                            } else if key == b"id" || key == b"r:id" {
                                rid = cow_str(attr.value.as_ref());
                            }
                        }
                        // sheet_name 为空 = 匹配所有 sheet，全部收集
                        // 否则只匹配指定名字的 sheet
                        all_sheet_names.push(name.clone());
                        if sheet_name.is_empty() || name == sheet_name {
                            sheet_rids.push((name, rid));
                            if !sheet_name.is_empty() {
                                break;
                            }
                        }
                    }
                }
                Ok(Event::Eof) => break,
                Err(e) => return Err(format!("解析 workbook.xml 失败: {}", e)),
                _ => {}
            }
            buf.clear();
        }
    }
    // sheet 名非空但没匹配到任何 sheet -> 明确报错（列出可用 sheet 名，避免静默返回空）
    if !sheet_name.is_empty() && sheet_rids.is_empty() && !all_sheet_names.is_empty() {
        let available = all_sheet_names.join(", ");
        return Err(format!(
            "找不到工作表「{}」。该文件可用的工作表：{}",
            sheet_name, available
        ));
    }
    // 3. 读取 workbook.xml.rels，构建 rId -> target 映射
    let rid_to_target: std::collections::HashMap<String, String> = {
        let mut rels_xml = String::new();
        let mut f = archive.by_name("xl/_rels/workbook.xml.rels")
            .map_err(|e| format!("无法读取 workbook rels: {}", e))?;
        f.read_to_string(&mut rels_xml).map_err(|e| format!("读取 rels 失败: {}", e))?;
        let mut xml = Reader::from_str(&rels_xml);
        xml.trim_text(true);
        let mut buf = Vec::new();
        let mut map: std::collections::HashMap<String, String> = std::collections::HashMap::new();
        loop {
            match xml.read_event_into(&mut buf) {
                Ok(Event::Empty(e)) => {
                    if e.name().as_ref() == b"Relationship" {
                        let mut id = String::new();
                        let mut target = String::new();
                        for attr in e.attributes().flatten() {
                            match attr.key.as_ref() {
                                b"Id" => id = cow_str(attr.value.as_ref()),
                                b"Target" => target = cow_str(attr.value.as_ref()),
                                _ => {}
                            }
                        }
                        // target 可能是相对路径 worksheets/sheet1.xml 或绝对 /xl/worksheets/sheet1.xml
                        let t = if target.starts_with('/') {
                            target.trim_start_matches('/').to_string()
                        } else {
                            format!("xl/{}", target)
                        };
                        map.insert(id, t);
                    }
                }
                Ok(Event::Eof) => break,
                Err(e) => return Err(format!("解析 rels 失败: {}", e)),
                _ => {}
            }
            buf.clear();
        }
        map
    };

    // 4. 对每个目标 sheet 流式解析，只处理 start_row..=end_row 的行
    // 返回 [(sheet_name, values)]，保留 sheet 名供原表模式按表分段
    let mut all_results: Vec<(String, Vec<String>)> = Vec::new();

    for (sheet_name, rid) in &sheet_rids {
        let target_entry = match rid_to_target.get(rid) {
            Some(t) => t.clone(),
            None => {
                // 找不到该 sheet 的文件，跳过（不中断其他 sheet）
                continue;
            }
        };

        let f = match archive.by_name(&target_entry) {
            Ok(f) => f,
            Err(_) => continue,
        };
        // 【策略选择】根据 start_row 大小自动选最优方式：
        //   - 小行号（≤1000）：流式解析（quick_xml event），找到目标行即停，不读完整文件
        //   - 大行号（>1000）：字符串查找（read_to_string + str::find），直接定位，不逐 event 扫描
        //
        // 实测数据（源文件 7 个表 × 180MB）：
        //   G1:G10000 用流式 11 秒，用字符串查找 94 秒（7 表 × 180MB 全读进内存）
        //   G100000:G110000 用字符串查找 2 秒，用流式 61 秒（扫 10 万行才 break）
        //
        // 阈值 1000 是实测经验值：≤1000 时流式扫的行数少，字符串查找的全读开销不划算
        let mut buf = Vec::with_capacity(65536);
        let mut values: Vec<String> = Vec::new();

        if start_row > 1000 {
            // 大行号：字符串查找，直接定位到目标行，不逐 event 扫描
            // 把整个 sheet XML 读进内存（180MB 可接受），用 str::find 直接定位 <row r="start_row"
            // 然后只对目标范围的切片做 XML 解析，避免逐 event 扫描前面所有行
            use std::io::Read;
            let mut xml_str = String::new();
            let mut reader = std::io::BufReader::with_capacity(1024 * 1024, f);
            reader.read_to_string(&mut xml_str).map_err(|e| format!("读取 sheet XML 失败: {}", e))?;
            let sm = format!("<row r=\"{}\"", start_row);
            let em = format!("<row r=\"{}\"", end_row + 1);
            let ss = xml_str.find(&sm).unwrap_or(0);
            // 切片到 end_row+1 行的开始位置；若找不到 end_row+1（最后一行），切到末尾
            // 注意：不包含 end_row+1 行本身，但 end_row 行的 </row> 在切片内
            let se = xml_str[ss..].find(&em).map(|p| ss + p).unwrap_or(xml_str.len());
            // 多包含 1KB 确保最后一行标签闭合（防止 </row> 被切断）
            let se_safe = (se + 1024).min(xml_str.len());
            let mut xml = Reader::from_str(&xml_str[ss..se_safe]);
            xml.trim_text(true);
            values = parse_sheet_xml(&mut xml, &mut buf, &shared_strings, start_row, end_row, start_col, end_col)?;
        } else {
            // 小行号：流式解析，找到目标行即停，不读完整文件
            let mut buf_reader = std::io::BufReader::with_capacity(1024 * 1024, f);
            let mut xml = Reader::from_reader(buf_reader);
            xml.trim_text(true);
            values = parse_sheet_xml(&mut xml, &mut buf, &shared_strings, start_row, end_row, start_col, end_col)?;
        }

        if !values.is_empty() {
            all_results.push((sheet_name.clone(), values));
        }
    }

    Ok(all_results)
}

/// 根据单元格类型解析值
fn resolve_value(cell_type: &Option<String>, raw: &str, shared_strings: &[String]) -> String {
    match cell_type.as_deref() {
        Some("s") => {
            // 共享字符串：raw 是 sharedStrings 的索引
            if let Ok(idx) = raw.parse::<usize>() {
                shared_strings.get(idx).cloned().unwrap_or_default()
            } else {
                String::new()
            }
        }
        Some("str") | Some("inlineStr") => raw.to_string(),
        // 数字、布尔等：直接返回原始值
        _ => raw.to_string(),
    }
}

/// 解析 sheet XML 中目标行范围内的单元格值（两种路径共用）
/// 解析 sheet XML 中 start_row..=end_row 行范围内、start_col..=end_col 列范围内的单元格值。
///
/// 【共用函数】流式（小行号）和字符串查找（大行号）两条路径共用此函数。
/// 通过 quick_xml 逐 event 解析 XML，只处理目标行范围内的单元格。
///
/// 【状态机】in_target_row 标记当前行是否在目标范围；
/// 遇到 r > end_row 的行直接 break（流式路径的提前终止优化）。
/// cell_type 标记单元格类型（s=共享字符串, str=内联, 空=数字），影响值解析。
fn parse_sheet_xml<R: std::io::BufRead>(
    xml: &mut quick_xml::Reader<R>,
    buf: &mut Vec<u8>,
    shared_strings: &[String],
    start_row: usize,
    end_row: usize,
    start_col: usize,
    end_col: usize,
) -> Result<Vec<String>, String> {
    let mut values = Vec::new();
    let mut in_target_row = false;
    let mut current_col: Option<usize> = None;
    let mut current_t: String = String::new();
    let mut cell_type: Option<String> = None;
    let mut in_v = false;
    let mut in_is = false;

    loop {
        match xml.read_event_into(buf) {
            Ok(Event::Start(e)) => {
                match e.name().as_ref() {
                    b"row" => {
                        let mut row_num: Option<usize> = None;
                        for attr in e.attributes().flatten() {
                            if attr.key.as_ref() == b"r" {
                                row_num = cow_str(attr.value.as_ref()).parse().ok();
                            }
                        }
                        match row_num {
                            Some(r) if r >= start_row && r <= end_row => in_target_row = true,
                            Some(r) if r > end_row => { break; }
                            _ => in_target_row = false,
                        }
                    }
                    b"c" if in_target_row => {
                        let mut col_idx: Option<usize> = None;
                        let mut t_attr: Option<String> = None;
                        for attr in e.attributes().flatten() {
                            match attr.key.as_ref() {
                                b"r" => {
                                    let r = cow_str(attr.value.as_ref());
                                    if let Some((_, c)) = parse_cell_ref(&r) { col_idx = Some(c); }
                                }
                                b"t" => { t_attr = Some(cow_str(attr.value.as_ref())); }
                                _ => {}
                            }
                        }
                        current_col = col_idx;
                        cell_type = t_attr;
                        current_t.clear();
                    }
                    b"v" => { in_v = true; }
                    b"is" => { in_is = true; }
                    b"t" if in_is => { in_v = true; }
                    _ => {}
                }
            }
            Ok(Event::End(e)) => {
                match e.name().as_ref() {
                    b"row" => { in_target_row = false; }
                    b"c" if in_target_row => {
                        if let Some(col) = current_col {
                            if col + 1 >= start_col && col + 1 <= end_col {
                                let val = resolve_value(&cell_type, &current_t, &shared_strings);
                                if !val.is_empty() { values.push(val); }
                            }
                        }
                        current_col = None;
                        cell_type = None;
                        current_t.clear();
                    }
                    b"v" => { in_v = false; }
                    b"is" => { in_is = false; in_v = false; }
                    b"t" if in_is => { in_v = false; }
                    _ => {}
                }
            }
            Ok(Event::Text(e)) => {
                if in_v && in_target_row {
                    current_t.push_str(&e.unescape().map_err(|er| format!("XML 转义失败: {}", er))?);
                }
            }
            Ok(Event::CData(e)) => {
                if in_v && in_target_row {
                    current_t.push_str(&String::from_utf8_lossy(e.as_ref()));
                }
            }
            Ok(Event::Eof) => break,
            // 容忍 XML 截断错误（大行号切片可能末尾不完整），当作 EOF 处理
            Err(_) => break,
            _ => {}
        }
        buf.clear();
    }
    Ok(values)
}
