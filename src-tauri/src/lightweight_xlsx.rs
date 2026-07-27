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
/// sheet_name: 工作表名
/// start_row, end_row: 1-based 行范围（含）
/// start_col, end_col: 1-based 列范围（含）
///
/// 返回按行优先顺序的单元格值列表（空单元格跳过）
pub fn read_range_lightweight(
    file_path: &str,
    sheet_name: &str,
    start_row: usize,
    end_row: usize,
    start_col: usize,
    end_col: usize,
) -> Result<Vec<String>, String> {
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
    // 解析 sheet name -> r:id 映射
    let mut sheet_rid: Option<String> = None;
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
                        for attr in e.attributes().flatten() {
                            let key = attr.key.as_ref();
                            if key == b"name" {
                                name = cow_str(attr.value.as_ref());
                            } else if key == b"id" || key == b"r:id" {
                                rid = cow_str(attr.value.as_ref());
                            }
                        }
                        }
                        if name == sheet_name {
                            sheet_rid = Some(rid);
                            break;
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
    let rid = sheet_rid.ok_or_else(|| format!("找不到工作表: {}", sheet_name))?;
    // rid 形如 "rId1"
    let rid_num = rid.trim_start_matches("rId").to_string();

    // 3. 读取 workbook.xml.rels 找到 rId -> target（如 worksheets/sheet1.xml）
    let target_entry = {
        let mut rels_xml = String::new();
        let mut f = archive.by_name("xl/_rels/workbook.xml.rels")
            .map_err(|e| format!("无法读取 workbook rels: {}", e))?;
        f.read_to_string(&mut rels_xml).map_err(|e| format!("读取 rels 失败: {}", e))?;
        let mut xml = Reader::from_str(&rels_xml);
        xml.trim_text(true);
        let mut buf = Vec::new();
        let mut found: Option<String> = None;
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
                        if id == format!("rId{}", rid_num) {
                            found = Some(target);
                            break;
                        }
                    }
                }
                Ok(Event::Eof) => break,
                Err(e) => return Err(format!("解析 rels 失败: {}", e)),
                _ => {}
            }
            buf.clear();
        }
        let t = found.ok_or_else(|| format!("找不到 rId{} 对应的 sheet 文件", rid_num))?;
        // target 可能是相对路径 worksheets/sheet1.xml 或绝对 /xl/worksheets/sheet1.xml
        if t.starts_with('/') {
            t.trim_start_matches('/').to_string()
        } else {
            format!("xl/{}", t)
        }
    };

    // 4. 流式解析目标 sheet XML，只处理 start_row..=end_row 的行
    let mut values: Vec<String> = Vec::new();
    let f = archive.by_name(&target_entry)
        .map_err(|e| format!("无法读取 {}: {}", target_entry, e))?;
    let mut buf_reader = std::io::BufReader::new(f);

    let mut xml = Reader::from_reader(buf_reader);
    xml.trim_text(true);

    let mut buf = Vec::new();
    let mut in_target_row = false;
    let mut current_col: Option<usize> = None; // 当前单元格的 0-based 列
    let mut current_t: String = String::new(); // 内联文本
    let mut cell_type: Option<String> = None; // t 属性（s=共享字符串, str=内联, 空=数字）
    let mut in_v = false; // 在 <v> 内
    let mut in_is = false; // 在 <is><t> 内联字符串内

    loop {
        match xml.read_event_into(&mut buf) {
            Ok(Event::Start(e)) => {
                match e.name().as_ref() {
                    b"row" => {
                        // 检查 r 属性是否在目标范围
                        let mut row_num: Option<usize> = None;
                        for attr in e.attributes().flatten() {
                            if attr.key.as_ref() == b"r" {
                                row_num = cow_str(attr.value.as_ref()).parse().ok();
                            }
                        }
                        match row_num {
                            Some(r) if r >= start_row && r <= end_row => in_target_row = true,
                            Some(r) if r > end_row => {
                                // 已超过目标行范围，提前结束（避免扫完整个 162MB 的 sheet）
                                break;
                            }
                            _ => in_target_row = false,
                        }
                    }
                    b"c" if in_target_row => {
                        // 单元格：<c r="G9" t="s">
                        let mut col_idx: Option<usize> = None;
                        let mut t_attr: Option<String> = None;
                        for attr in e.attributes().flatten() {
                            match attr.key.as_ref() {
                                b"r" => {
                                    let r = cow_str(attr.value.as_ref());
                                    if let Some((_, c)) = parse_cell_ref(&r) {
                                        col_idx = Some(c);
                                    }
                                }
                                b"t" => {
                                    t_attr = Some(cow_str(attr.value.as_ref()));
                                }
                                _ => {}
                            }
                        }
                        current_col = col_idx;
                        cell_type = t_attr;
                        current_t.clear();
                    }
                    b"v" => { in_v = true; }
                    b"is" => { in_is = true; }
                    b"t" if in_is => { in_v = true; } // <is><t> 内联字符串
                    _ => {}
                }
            }
            Ok(Event::End(e)) => {
                match e.name().as_ref() {
                    b"row" => { in_target_row = false; }
                    b"c" if in_target_row => {
                        // 单元格结束，输出值（如果在目标列范围）
                        if let Some(col) = current_col {
                            if col + 1 >= start_col && col + 1 <= end_col {
                                let val = resolve_value(&cell_type, &current_t, &shared_strings);
                                if !val.is_empty() {
                                    values.push(val);
                                }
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
            Err(e) => return Err(format!("解析 sheet XML 失败: {}", e)),
            _ => {}
        }
        buf.clear();
    }

    Ok(values)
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
