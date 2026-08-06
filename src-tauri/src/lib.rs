// ============================================================
// 文件关键字检索工具 - Rust 后端核心代码
// ============================================================
// 这个文件是程序的大脑，负责：
// 1. 遍历用户指定的目录
// 2. 找到所有文本文件
// 3. 搜索文件中匹配关键字的行
// 4. 把结果返回给前端界面
// ============================================================

// --- 声明子模块 ---
mod analyze;
mod excel_search;
mod knowledge; // 本地知识库（V1 结构画像 / V2 向量语义检索）
mod sqlite_index;
mod lightweight_xlsx;

// --- 引入外部依赖（相当于 import）---
use regex::Regex;               // 正则表达式引擎
use serde::Serialize;           // 序列化 trait，让 Rust 结构体能转成 JSON
use std::fs::File;              // 文件操作
use std::io::{BufRead, BufReader}; // 缓冲读取文件（高效！）
use std::path::Path;            // 跨平台路径处理
use tauri;                      // Tauri 框架
use tauri::Emitter;             // 提供 emit() 方法，用于向前端发送事件
use tauri::Manager;             // 提供 path() 等方法，用于解析应用数据目录
use walkdir::WalkDir;           // 目录遍历库
use std::collections::HashMap;   // 分离标签窗口注册表
use std::sync::Mutex;            // 多线程安全的数据锁
use tauri::State;                // 读取托管的应用状态
use tauri::WebviewUrl;           // 新窗口要加载的页面地址
use tauri::WebviewWindowBuilder; // 创建新窗口


// ============================================================
// 第一部分：数据结构定义
// ============================================================

/// 搜索结果中的一条记录
/// #[derive(...)] 是 Rust 的"自动实现"魔法
/// - Debug: 可以打印调试
/// - Serialize: 可以转成 JSON 发给前端
/// - Clone: 可以复制
#[derive(Debug, Serialize, Clone)]
pub struct SearchResult {
    /// 文件的完整路径（如 D:/projects/main.rs）
    pub path: String,

    /// 纯文件名（如 main.rs）
    pub filename: String,

    /// 匹配在第几行（从 1 开始计数）
    pub line_number: usize,

    /// 匹配的那一行的文本内容
    pub line_content: String,

    /// 文件大小（单位：字节）
    pub file_size: u64,

    /// 最后修改时间（Unix 时间戳，秒）
    /// 比如 1690123456 表示 2023年7月23日
    pub modified: u64,
}

/// 搜索配置 —— 从前端 JavaScript 传过来的参数
/// 注意这里用的是 serde::Deserialize（反序列化），
/// 因为数据是从 JSON 转成 Rust 结构体
#[derive(Debug, serde::Deserialize)]
pub struct SearchConfig {
    /// 要搜索的关键字（比如 "hello" 或正则 "hel+o"）
    pub keyword: String,

    /// 从哪个目录开始搜索（比如 "D:/projects"）
    pub root_dir: String,

    /// 是否把 keyword 当作正则表达式来用
    pub use_regex: bool,

    /// 是否区分大小写
    pub case_sensitive: bool,

    /// 只搜索哪些扩展名（逗号分隔，空字符串 = 全部）
    /// 比如 "txt,rs,md" 表示只搜这三种文件
    pub file_extensions: String,

    /// 跳过超过这个大小的文件（单位 MB，0 = 不限）
    pub max_file_size_mb: u64,

    /// 最多返回多少条结果（0 = 不限）
    pub max_results: usize,

    /// 搜索目录深度（0 = 不限）
    /// 比如 1 只搜当前目录，3 搜到第三层子目录
    pub max_depth: usize,
}

/// 搜索完成后的统计信息
#[derive(Debug, Serialize, Clone)]
pub struct SearchStats {
    /// 搜索了多少个文件
    pub files_searched: u64,

    /// 找到了多少条匹配
    pub matches_found: u64,

    /// 花了多少毫秒
    pub elapsed_ms: u64,
}

/// 搜索进度 —— 实时发送给前端的进度信息
/// 这样界面上能显示"正在搜 xxx 文件"
#[derive(Debug, Serialize, Clone)]
pub struct SearchProgress {
    /// 当前正在搜索的文件路径
    pub current_file: String,

    /// 已经搜了多少个文件
    pub files_searched: u64,
}

// 这个目前没用到，可以删掉，先留着占位
static mut LAST_CONFIG: Option<String> = None;

// ============================================================
// 第二部分：判断文件是否为文本文件
// ============================================================

/// 判断一个文件是不是文本文件
///
/// 为什么要这个函数？
/// 我们不能搜索 .exe、.jpg、.zip 这类二进制文件，
/// 否则会搜出乱码，而且浪费性能。
///
/// 判断方法分两步：
/// 1. 先看扩展名（.txt、.rs、.md 等 40+ 种常见文本格式）
/// 2. 如果扩展名不在白名单里，读前 512 字节检测有没有空字节（\0）
///    二进制文件通常有很多 \0，文本文件几乎没有
fn is_text_file(path: &Path) -> bool {
    // ---- 第一步：扩展名白名单检查 ----
    // 获取文件扩展名（比如 main.rs 的扩展名是 "rs"）
    if let Some(ext) = path.extension() {
        // to_string_lossy() 处理非 UTF-8 文件名时不会崩溃
        let ext = ext.to_string_lossy().to_lowercase();

        // match 是 Rust 的模式匹配，类似 switch 的超级增强版
        // | 表示"或"，这一行就列出了 40+ 种文本格式
        match ext.as_str() {
            // 文档类
            "txt" | "md" | "log" | "csv" | "tsv"
            // 网页类
            | "html" | "htm" | "css" | "js" | "ts" | "jsx" | "tsx" | "vue" | "svelte" | "astro"
            // 数据配置类
            | "json" | "xml" | "yaml" | "yml" | "toml" | "ini" | "cfg" | "conf"
            | "properties" | "env" | "lock"
            // 编程语言
            | "py" | "rs" | "go" | "java" | "c" | "cpp" | "h" | "hpp" | "cs"
            | "php" | "rb" | "pl" | "sh" | "bat" | "ps1" | "sql" | "r" | "swift"
            | "kt" | "scala" | "dart"
            // 其他
            | "gitignore" | "dockerfile" | "makefile" | "cmake" | "gradle"
            | "lst" => return true,

            // 不在白名单里的扩展名，继续往下走
            _ => {}
        }
    }

    // ---- 第二步：启发式检测（读文件内容判断）----
    // 尝试打开文件
    if let Ok(mut f) = File::open(path) {
        use std::io::Read;

        // 准备一个 512 字节的缓冲区
        let mut buf = [0u8; 512];

        // 尝试读取前 512 个字节
        if let Ok(n) = f.read(&mut buf) {
            // 文件为空 → 不是文本文件（没什么好搜的）
            if n == 0 {
                return false;
            }

            // 统计前 n 个字节中空字节（值为 0）的个数
            // 二进制文件里 \0 很常见，文本文件几乎不会出现
            let null_count = buf[..n].iter().filter(|&&b| b == 0).count();

            // 如果空字节比例小于 1%，认为是文本文件
            // 这个阈值经过实践检验，效果很好
            return (null_count as f64 / n as f64) < 0.01;
        }
    }

    // 文件打不开或者判断不了 → 保守起见，不算文本文件
    false
}

// ============================================================
// 第三部分：核心搜索函数
// ============================================================

/// 执行搜索的主函数
///
/// #[tauri::command] 是 Tauri 的注解
/// 被它标记的函数可以被前端 JavaScript 直接调用！
/// 比如前端可以写：invoke('search_files', { config: {...} })
#[tauri::command]
fn search_files(
    // app_handle 是 Tauri 的"应用句柄"
    // 用它来向前端发送进度事件
    app_handle: tauri::AppHandle,

    // 搜索配置，从前端传过来
    config: SearchConfig,
) -> Result<Vec<SearchResult>, String> {
    // ---- 计时开始 ----
    // Instant::now() 获取当前时间，用于计算搜索耗时
    let start = std::time::Instant::now();

    // 存放搜索结果的动态数组（Vec = vector = 可变数组）
    let mut results: Vec<SearchResult> = Vec::new();

    // 统计搜了多少个文件
    let mut files_searched: u64 = 0;

    // ---- 第一步：编译匹配模式 ----
    // Box<dyn Fn(&str) -> bool + Send + Sync> 的意思是：
    // 一个"函数指针"，接收字符串返回布尔值
    // Send: 可以在线程间传递
    // Sync: 可以在多线程中共享
    //
    // 这样做的目的是：不管用哪种匹配方式（正则、大小写敏感等），
    // 最终都用同一个 pattern() 函数去匹配，代码更统一
    let pattern: Box<dyn Fn(&str) -> bool + Send + Sync> = if config.use_regex {
        // ---- 模式1：正则表达式匹配 ----
        // Regex::new() 编译正则表达式
        // map_err() 把编译错误转成字符串返回
        // ? 是 Rust 的错误传播语法：如果出错，直接 return Err(...)
        let re = Regex::new(&config.keyword)
            .map_err(|e| format!("正则表达式错误: {}", e))?;

        // 返回一个闭包（匿名函数），调用 re.is_match() 判断是否匹配
        // move 关键字把 re 的所有权移进闭包
        Box::new(move |line: &str| re.is_match(line))
    } else if config.case_sensitive {
        // ---- 模式2：区分大小写的普通文本匹配 ----
        let kw = config.keyword.clone();
        // 用 String::contains() 判断是否包含关键字
        Box::new(move |line: &str| line.contains(&kw))
    } else {
        // ---- 模式3：不区分大小写的普通文本匹配（默认） ----
        // 把关键字和行都转成小写再比较
        let kw = config.keyword.to_lowercase();
        Box::new(move |line: &str| line.to_lowercase().contains(&kw))
    };

    // ---- 第二步：解析文件扩展名过滤 ----
    // 把用户输入的 "txt,rs,md" 转成 ["txt", "rs", "md"]
    // 如果用户没填，extensions 就是空的 Vec
    let extensions: Vec<String> = if config.file_extensions.is_empty() {
        Vec::new()
    } else {
        config.file_extensions
            .split(',')                    // 按逗号分割
            .map(|s| s.trim()              // 去掉前后空格
                 .trim_start_matches('.')  // 去掉开头的点（用户可能写 ".rs" 或 "rs"）
                 .to_lowercase())          // 统一转小写
            .collect()                     // 收集成 Vec
    };

    // ---- 第三步：解析深度限制 ----
    // max_depth = 0 表示不限，用 usize::MAX 表示"无限大"
    let max_depth = if config.max_depth == 0 {
        usize::MAX
    } else {
        config.max_depth
    };

    // ---- 第四步：解析文件大小限制 ----
    // max_file_size_mb = 0 表示不限，用 u64::MAX
    // 否则把 MB 转成字节（1MB = 1024*1024 字节）
    let max_file_size = if config.max_file_size_mb == 0 {
        u64::MAX
    } else {
        config.max_file_size_mb * 1024 * 1024
    };

    // ---- 第五步：遍历目录 ----
    // WalkDir 会递归遍历指定目录下的所有文件和子目录
    // 就像在文件管理器里一层层点开文件夹一样
    let walker = WalkDir::new(&config.root_dir)
        .max_depth(max_depth)      // 限制遍历深度
        .follow_links(false)       // 不跟随符号链接（避免死循环）
        .into_iter();              // 转成迭代器（可以逐条处理）

    // filter_entry 可以在遍历时"过滤"掉不需要的条目
    // 遍历过程中，每遇到一个文件/目录都会调用这个闭包
    for entry in walker.filter_entry(|e| {
        // 跳过隐藏目录（以 . 开头的，比如 .git、.vscode）
        // 隐藏目录通常包含不需要搜索的文件
        let file_name = e.file_name().to_string_lossy();
        !file_name.starts_with('.')
    }) {
        // 处理可能的错误（比如权限不足无法访问）
        // 遇到错误就跳过，不中断整个搜索
        let entry = match entry {
            Ok(e) => e,
            Err(_) => continue,
        };

        // 只处理文件，跳过目录
        // entry.file_type() 判断是文件还是文件夹
        if !entry.file_type().is_file() {
            continue;
        }

        let path = entry.path();

        // 获取文件大小（元数据）
        let file_size = match entry.metadata() {
            Ok(m) => m.len(),
            Err(_) => continue,
        };

        // ---- 大小过滤 ----
        // 如果文件超过用户设定的最大值，跳过
        if file_size > max_file_size {
            continue;
        }

        // ---- 扩展名过滤 ----
        // 如果用户指定了扩展名过滤，检查文件扩展名是否在列表里
        if !extensions.is_empty() {
            if let Some(ext) = path.extension() {
                let ext = ext.to_string_lossy().to_lowercase();
                if !extensions.contains(&ext) {
                    continue; // 扩展名不匹配，跳过
                }
            } else {
                continue; // 没有扩展名，跳过
            }
        }

        // ---- 文本文件检测 ----
        // 跳过非文本文件（二进制文件、图片等）
        if !is_text_file(path) {
            continue;
        }

        // ---- 到这里，这个文件就是要搜索的目标了 ----
        files_searched += 1;

        // ---- 发送进度到前端 ----
        // 每搜一个文件就通知前端一次
        // 前端收到后会更新状态栏文字
        let _ = app_handle.emit(
            "search-progress",   // 事件名称（前端用这个名称监听）
            SearchProgress {
                current_file: path.to_string_lossy().to_string(),
                files_searched,
            },
        );

        // ---- 打开文件并逐行搜索 ----
        let file = match File::open(path) {
            Ok(f) => f,
            Err(_) => continue, // 打不开就跳过（比如被占用）
        };

        // BufReader 是"缓冲读取器"
        // 它一次性读取一大块到内存，再逐行返回
        // 比逐字节读取快几百倍！
        let reader = BufReader::new(file);

        // 预取一些后面会用到的信息
        let path_str = path.to_string_lossy().to_string();
        let filename = path.file_name()
            .map(|n| n.to_string_lossy().to_string())
            .unwrap_or_default();

        // 获取文件修改时间，转成 Unix 时间戳（秒）
        let modified = entry.metadata()
            .ok()
            .and_then(|m| m.modified().ok())
            .and_then(|t| t.duration_since(std::time::UNIX_EPOCH).ok())
            .map(|d| d.as_secs())
            .unwrap_or(0);

        // ---- 逐行匹配 ----
        // reader.lines() 返回一个迭代器，每次返回一行
        // enumerate() 给每行加一个序号（0, 1, 2, ...）
        for (line_num, line) in reader.lines().enumerate() {
            // 处理可能的解码错误（非 UTF-8 字符）
            // 如果一行读不出来，直接跳出这个文件
            let line = match line {
                Ok(l) => l,
                Err(_) => break,
            };

            // 用之前编译好的 pattern 函数判断这行是否匹配
            if pattern(&line) {
                // 匹配成功！保存到结果列表
                results.push(SearchResult {
                    path: path_str.clone(),
                    filename: filename.clone(),
                    line_number: line_num + 1,  // 行号从 1 开始
                    line_content: line,
                    file_size,
                    modified,
                });

                // ---- 检查是否达到结果数量上限 ----
                // 如果用户设了 max_results，达到上限就提前结束
                if config.max_results > 0 && results.len() >= config.max_results {
                    let elapsed = start.elapsed().as_millis() as u64;
                    // 发送完成事件
                    let _ = app_handle.emit("search-complete", SearchStats {
                        files_searched,
                        matches_found: results.len() as u64,
                        elapsed_ms: elapsed,
                    });
                    return Ok(results);
                }
            }
        }
    }

    // ---- 搜索完成，返回结果 ----
    let elapsed = start.elapsed().as_millis() as u64;
    let _ = app_handle.emit("search-complete", SearchStats {
        files_searched,
        matches_found: results.len() as u64,
        elapsed_ms: elapsed,
    });

    // Ok 表示成功，包裹着结果列表
    // 这个 Vec<SearchResult> 会被自动序列化成 JSON 发给前端
    Ok(results)
}

// ============================================================
// 第四部分：Excel 搜索命令
// ============================================================

/// 规范化根目录写法，让"同一个目录的不同写法"命中同一个索引库：
/// - 去掉首尾空白
/// - 相对路径转绝对路径（基于当前工作目录）
/// - 路径存在时用 canonicalize 解析 `.` / `..`、统一大小写与分隔符
/// - Windows：去掉 canonicalize 的 `\\?\` 前缀、盘符统一小写、`/` 统一成 `\`、去掉结尾分隔符
fn normalize_root_dir(raw: &str) -> String {
    let t = raw.trim();
    if t.is_empty() {
        return String::new();
    }
    let p = std::path::Path::new(t);
    let abs = if let Ok(c) = p.canonicalize() {
        c
    } else if let Ok(a) = std::path::absolute(p) {
        a
    } else {
        p.to_path_buf()
    };
    let mut s = abs.to_string_lossy().to_string();

    #[cfg(windows)]
    {
        // canonicalize 在 Windows 上会带 `\\?\` 前缀（如 \\?\C:\数据），去掉它，避免存进索引显示难看
        if let Some(rest) = s.strip_prefix("\\\\?\\") {
            s = rest.to_string();
        }
        // 盘符统一小写：D:\数据 -> d:\数据（避免 D: 与 d: 生成两个索引库）
        let bytes = s.as_bytes();
        if s.len() >= 2 && bytes[1] == b':' && bytes[0].is_ascii_uppercase() {
            let mut cs: Vec<char> = s.chars().collect();
            cs[0] = cs[0].to_ascii_lowercase();
            s = cs.into_iter().collect();
        }
        // 统一分隔符为反斜杠（D:/数据 与 D:\数据 视为同一目录）
        s = s.replace('/', "\\");
        // 去掉结尾分隔符（保留盘符根 C:\ 与 UNC 根）
        while s.len() > 3 && s.ends_with('\\') {
            s.pop();
        }
    }
    #[cfg(not(windows))]
    {
        while s.len() > 1 && s.ends_with('/') {
            s.pop();
        }
    }
    s
}

/// 批量规范化（去掉空串，保证所有下游拿到的都是同一写法）
fn normalize_root_dirs(dirs: &[String]) -> Vec<String> {
    dirs.iter()
        .map(|d| normalize_root_dir(d))
        .filter(|d| !d.is_empty())
        .collect()
}

/// 计算索引库钥匙用的目录集合：
/// 在 normalize_root_dirs 基础上，把"单个文件"的根目录替换成它所在的文件夹，
/// 这样"指定文件搜索"与"整个目录搜索"命中同一个索引库，索引只建一次、互相增量补齐。
fn normalize_index_key_dirs(dirs: &[String]) -> Vec<String> {
    dirs.iter()
        .map(|d| {
            let n = normalize_root_dir(d);
            if n.is_empty() {
                return String::new();
            }
            let p = std::path::Path::new(&n);
            if p.is_file() {
                match p.parent() {
                    Some(parent) => normalize_root_dir(&parent.to_string_lossy()),
                    None => n,
                }
            } else {
                n
            }
        })
        .filter(|d| !d.is_empty())
        .collect()
}

/// 计算索引数据库路径：放在应用 AppData 目录下，按搜索目录集合的哈希区分。
/// 这样库位置固定、可预期，不污染用户搜索目录；相同目录集合（无论怎么写路径）
/// 都复用同一库，不同集合各自独立。
fn resolve_index_db_path(
    app_handle: &tauri::AppHandle,
    root_dirs: &[String],
) -> String {
    use std::collections::hash_map::DefaultHasher;
    use std::hash::{Hash, Hasher};
    use std::io::Write;

    // 1. 取 AppData/Local/<bundle>/index 目录
    let dir = app_handle.path().app_local_data_dir().ok();
    let base = match &dir {
        Some(d) => d.clone(),
        None => return String::new(),
    };

    // 2. 对搜索目录集合算稳定哈希（规范化写法 + 排序后哈希，避免顺序/写法影响）
    //    文件根目录按父文件夹计，与目录搜索共享索引
    let mut sorted: Vec<String> = normalize_index_key_dirs(root_dirs);
    sorted.sort();
    let mut hasher = DefaultHasher::new();
    for d in &sorted {
        d.hash(&mut hasher);
    }
    let hash = format!("{:016x}", hasher.finish());

    // 3. 库文件名 index-<hash>.db，目录确保存在
    let index_dir = base.join("index");
    let _ = std::fs::create_dir_all(&index_dir);

    // 4. 记录该哈希对应的搜索目录（方便排查；覆盖写）
    let meta_path = index_dir.join(format!("index-{}.txt", hash));
    if let Ok(mut f) = std::fs::File::create(&meta_path) {
        let _ = writeln!(f, "搜索目录:");
        for d in &sorted {
            let _ = writeln!(f, "  {}", d);
        }
    }

    index_dir.join(format!("index-{}.db", hash)).to_string_lossy().to_string()
}

// ============================================================
// 索引互斥锁：多标签页/多窗口可能同时触发"建索引 / 增量更新"。
// SQLite 已启用 WAL + busy_timeout，读与写并发本身安全；
// 但两个"写入"同时进行时，后到者会等待超时（5s）后失败，
// 所以用进程内互斥锁把索引写入串行化——最简单且有效的做法。
// ============================================================
static INDEX_MUTEX: std::sync::Mutex<()> = std::sync::Mutex::new(());

/// 加锁后增量更新索引；锁被其它标签占用时自动排队等待
fn locked_update_index<R: tauri::Runtime>(
    app_handle: &tauri::AppHandle<R>,
    db_path: &str,
    root_dirs: &[String],
    depth: usize,
) -> Result<(), String> {
    let _guard = INDEX_MUTEX.lock().unwrap_or_else(|e| e.into_inner());
    sqlite_index::update_index(app_handle, db_path, root_dirs, depth)?;
    Ok(())
}

/// 加锁后构建索引；锁被其它标签占用时自动排队等待
fn locked_build_index<R: tauri::Runtime>(
    app_handle: &tauri::AppHandle<R>,
    db_path: &str,
    root_dirs: &[String],
    depth: usize,
) -> Result<sqlite_index::IndexBuildStats, String> {
    let _guard = INDEX_MUTEX.lock().unwrap_or_else(|e| e.into_inner());
    sqlite_index::build_index(app_handle, db_path, root_dirs, depth)
}

/// Excel 搜索命令
/// 优先使用索引（SQLite），不可用时回退 calamine
#[tauri::command]
fn search_excel(
    app_handle: tauri::AppHandle,
    config: excel_search::ExcelSearchConfig,
) -> Result<serde_json::Value, String> {
    let start = std::time::Instant::now();

    // 统一根目录写法：同一目录不同写法（大小写/斜杠/结尾分隔符/相对路径）复用同一个索引库
    let mut config = config;
    config.root_dirs = normalize_root_dirs(&config.root_dirs);

    // 确定索引数据库路径：放在 AppData 下，按搜索目录集合哈希区分
    let db_path = resolve_index_db_path(&app_handle, &config.root_dirs);

    // 尝试索引路径
    // 方案A：索引不存在时也走索引路径——首次自动建索引，之后自动增量维护。
    let use_index = config.use_index && !db_path.is_empty();

    // ---- 聚合统计模式 ----
    if config.enable_aggregate {
        let sum_list = excel_search::parse_field_list(&config.sum_fields);
        let distinct_list = excel_search::parse_field_list(&config.distinct_fields);
        let total_list = excel_search::parse_field_list(&config.total_fields);

        let aggregations = if use_index && sqlite_index::index_exists(&db_path) {
            let _ = locked_update_index(&app_handle, &db_path, &config.root_dirs, config.search_depth);
            config.keywords.iter().map(|kw| {
                let matched = sqlite_index::search_exact_index(
                    &db_path, kw, config.case_sensitive, 0,
                    &config.search_columns, &config.search_sheets,
                )?;
                Ok(excel_search::aggregate_matched(
                    &matched, kw, &sum_list, &distinct_list, &total_list,
                ))
            }).collect::<Result<Vec<_>, String>>()?
        } else {
            let _ = app_handle.emit("excel-progress", excel_search::ExcelSearchProgress {
                current_file: String::new(), files_scanned: 0,
                stage: "正在读取 Excel 文件...".into(),
            });
            let excel_files = excel_search::read_all_excel_files(&config.root_dirs, config.search_depth)?;
            config.keywords.iter().map(|kw| {
                let matched = excel_search::search_exact(
                    &excel_files, kw, config.case_sensitive, 0,
                    &config.search_columns, &config.search_sheets,
                );
                excel_search::aggregate_matched(
                    &matched, kw, &sum_list, &distinct_list, &total_list,
                )
            }).collect()
        };

        let elapsed = start.elapsed().as_millis() as u64;
        let _ = app_handle.emit("excel-complete", excel_search::ExcelSearchStats {
            files_scanned: 0, exact_matches: 0, associative_matches: 0, elapsed_ms: elapsed,
        });
        return Ok(serde_json::json!({
            "aggregate_mode": true,
            "aggregations": aggregations,
            "stats": { "elapsed_ms": elapsed }
        }));
    }

    // ---- 判断是否出现模式 ----
    if config.enable_presence {
        return if use_index && sqlite_index::index_exists(&db_path) {
            let presence = sqlite_index::presence_index(
                &db_path, &config.keywords, config.case_sensitive,
                &config.search_columns, &config.search_sheets,
            )?;
            let _ = locked_update_index(&app_handle, &db_path, &config.root_dirs, config.search_depth);
            let elapsed = start.elapsed().as_millis() as u64;
            let _ = app_handle.emit("excel-complete", excel_search::ExcelSearchStats {
                files_scanned: 0, exact_matches: 0, associative_matches: 0, elapsed_ms: elapsed,
            });
            Ok(serde_json::json!({
                "presence_mode": true, "presence": presence,
                "stats": { "elapsed_ms": elapsed }
            }))
        } else {
            let _ = app_handle.emit("excel-progress", excel_search::ExcelSearchProgress {
                current_file: String::new(), files_scanned: 0,
                stage: "正在读取 Excel 文件...".into(),
            });
            let excel_files = excel_search::read_all_excel_files(&config.root_dirs, config.search_depth)?;
            let presence = excel_search::check_presence(
                &excel_files, &config.keywords, config.case_sensitive,
                &config.search_columns, &config.search_sheets,
            );
            let elapsed = start.elapsed().as_millis() as u64;
            let _ = app_handle.emit("excel-complete", excel_search::ExcelSearchStats {
                files_scanned: excel_files.len() as u64, exact_matches: 0, associative_matches: 0, elapsed_ms: elapsed,
            });
            Ok(serde_json::json!({
                "presence_mode": true, "presence": presence,
                "stats": { "elapsed_ms": elapsed, "files_scanned": excel_files.len() }
            }))
        };
    }

    // ---- 统计模式（不走索引构建） ----
    if config.enable_count {
        return if use_index && sqlite_index::index_exists(&db_path) {
            let counts = sqlite_index::count_index(
                &db_path, &config.keywords, config.case_sensitive,
                &config.search_columns, &config.search_sheets,
            )?;
            // 确保索引最新（静默更新，不阻塞返回）
            let _ = locked_update_index(&app_handle, &db_path, &config.root_dirs, config.search_depth);
            let elapsed = start.elapsed().as_millis() as u64;
            let _ = app_handle.emit("excel-complete", excel_search::ExcelSearchStats {
                files_scanned: 0, exact_matches: 0, associative_matches: 0, elapsed_ms: elapsed,
            });
            Ok(serde_json::json!({
                "count_mode": true,
                "counts": counts,
                "stats": { "elapsed_ms": elapsed }
            }))
        } else {
            let _ = app_handle.emit("excel-progress", excel_search::ExcelSearchProgress {
                current_file: String::new(), files_scanned: 0,
                stage: "正在读取 Excel 文件...".into(),
            });
            let excel_files = excel_search::read_all_excel_files(&config.root_dirs, config.search_depth)?;
            let counts = excel_search::count_keywords(
                &excel_files, &config.keywords, config.case_sensitive,
                &config.search_columns, &config.search_sheets,
            );
            let elapsed = start.elapsed().as_millis() as u64;
            let _ = app_handle.emit("excel-complete", excel_search::ExcelSearchStats {
                files_scanned: excel_files.len() as u64, exact_matches: 0, associative_matches: 0, elapsed_ms: elapsed,
            });
            Ok(serde_json::json!({
                "count_mode": true,
                "counts": counts,
                "stats": { "elapsed_ms": elapsed, "files_scanned": excel_files.len() }
            }))
        };
    }

    if use_index {
        // 索引不存在 -> 首次自动构建
        if !sqlite_index::index_exists(&db_path) {
            let _ = app_handle.emit(
                "excel-progress",
                excel_search::ExcelSearchProgress {
                    current_file: String::new(),
                    files_scanned: 0,
                    stage: "首次搜索，正在构建搜索索引（仅此一次，之后会很快）...".into(),
                },
            );
            if locked_build_index(&app_handle, &db_path, &config.root_dirs, config.search_depth).is_ok() {
                return search_via_index(&app_handle, &config, &db_path, start);
            }
            // 索引构建失败，回退 calamine
        } else {
            match sqlite_index::check_index_status(&db_path, &config.root_dirs, config.search_depth) {
                Ok(status) if status.stale_files == 0 && status.missing_files == 0 => {
                    // 索引最新，直接用 SQLite
                    return search_via_index(&app_handle, &config, &db_path, start);
                }
                Ok(status) => {
                    // 索引需要更新，自动增量更新
                    let _ = app_handle.emit(
                        "excel-progress",
                        excel_search::ExcelSearchProgress {
                            current_file: String::new(),
                            files_scanned: 0,
                            stage: format!(
                                "索引需更新 ({} 个文件过期, {} 个新文件), 正在自动更新...",
                                status.stale_files, status.missing_files
                            ),
                        },
                    );
                    let _ = locked_update_index(&app_handle, &db_path, &config.root_dirs, config.search_depth);
                    return search_via_index(&app_handle, &config, &db_path, start);
                }
                Err(_) => {
                    // 索引状态检查失败，尝试直接构建
                    let _ = app_handle.emit(
                        "excel-progress",
                        excel_search::ExcelSearchProgress {
                            current_file: String::new(),
                            files_scanned: 0,
                            stage: "正在构建 SQLite 搜索索引...".into(),
                        },
                    );
                    if locked_build_index(&app_handle, &db_path, &config.root_dirs, config.search_depth).is_ok() {
                        if let Ok(result) = search_via_index(&app_handle, &config, &db_path, start) {
                            return Ok(result);
                        }
                    }
                    // 索引构建失败，回退 calamine
                }
            }
        }
    }

    // ---- Fallback: 现有 calamine 路径 ----
    let _ = app_handle.emit(
        "excel-progress",
        excel_search::ExcelSearchProgress {
            current_file: String::new(),
            files_scanned: 0,
            stage: "正在读取 Excel 文件...".into(),
        },
    );

    let excel_files = excel_search::read_all_excel_files(&config.root_dirs, config.search_depth)?;

    let files_scanned = excel_files.len() as u64;
    let _ = app_handle.emit(
        "excel-progress",
        excel_search::ExcelSearchProgress {
            current_file: String::new(),
            files_scanned,
            stage: format!(
                "已读取 {} 个 Excel 文件，开始搜索 {} 个关键字...",
                files_scanned,
                config.keywords.len()
            ),
        },
    );

    let multi_results = excel_search::search_multi_keyword(
        &excel_files,
        &config.keywords,
        config.case_sensitive,
        config.enable_associative,
        &config.associative_columns,
        config.max_results,
        &config.search_columns,
        &config.search_sheets,
    );

    let total_exact: u64 = multi_results
        .iter()
        .map(|r| r.exact_results.len() as u64)
        .sum();
    let total_assoc: u64 = multi_results
        .iter()
        .map(|r| {
            r.associative_results
                .iter()
                .map(|a| a.related_records.len() as u64)
                .sum::<u64>()
        })
        .sum();

    let elapsed = start.elapsed().as_millis() as u64;

    let _ = app_handle.emit(
        "excel-complete",
        excel_search::ExcelSearchStats {
            files_scanned,
            exact_matches: total_exact,
            associative_matches: total_assoc,
            elapsed_ms: elapsed,
        },
    );

    Ok(serde_json::json!({
        "multi_results": multi_results,
        "total_keywords": multi_results.len(),
        "stats": {
            "files_scanned": files_scanned,
            "exact_matches": total_exact,
            "associative_matches": total_assoc,
            "elapsed_ms": elapsed,
        }
    }))
}

/// 通过 SQLite 索引执行搜索
fn search_via_index(
    app_handle: &tauri::AppHandle,
    config: &excel_search::ExcelSearchConfig,
    db_path: &str,
    start: std::time::Instant,
) -> Result<serde_json::Value, String> {
    let _ = app_handle.emit(
        "excel-progress",
        excel_search::ExcelSearchProgress {
            current_file: String::new(),
            files_scanned: 0,
            stage: "正在通过 SQLite 索引搜索...".into(),
        },
    );

    let mut multi_results = Vec::new();

    for keyword in &config.keywords {
        let exact = sqlite_index::search_exact_index(
            db_path,
            keyword,
            config.case_sensitive,
            config.max_results,
            &config.search_columns,
            &config.search_sheets,
        )?;

        let associative = if config.enable_associative {
            sqlite_index::search_associative_index(
                db_path,
                keyword,
                &config.associative_columns,
                config.case_sensitive,
                config.max_results,
                &config.search_columns,
                &config.search_sheets,
            )?
        } else {
            Vec::new()
        };

        multi_results.push(excel_search::BatchSearchResult {
            keyword: keyword.clone(),
            exact_results: exact,
            associative_results: associative,
        });
    }

    let total_exact: u64 = multi_results
        .iter()
        .map(|r| r.exact_results.len() as u64)
        .sum();
    let total_assoc: u64 = multi_results
        .iter()
        .map(|r| {
            r.associative_results
                .iter()
                .map(|a| a.related_records.len() as u64)
                .sum::<u64>()
        })
        .sum();

    let elapsed = start.elapsed().as_millis() as u64;

    let _ = app_handle.emit(
        "excel-complete",
        excel_search::ExcelSearchStats {
            files_scanned: 0, // SQLite 路径不扫描文件
            exact_matches: total_exact,
            associative_matches: total_assoc,
            elapsed_ms: elapsed,
        },
    );

    Ok(serde_json::json!({
        "multi_results": multi_results,
        "total_keywords": multi_results.len(),
        "stats": {
            "files_scanned": 0,
            "exact_matches": total_exact,
            "associative_matches": total_assoc,
            "elapsed_ms": elapsed,
        }
    }))
}

/// 导出 Excel 命令
#[tauri::command]
fn export_excel(
    exact_results: Vec<excel_search::ExcelSearchResult>,
    associative_results: Vec<excel_search::AssociativeMatchResult>,
    output_path: String,
    keyword: String,
    original_mode: bool,
) -> Result<String, String> {
    excel_search::export_to_excel(
        &exact_results,
        &associative_results,
        &output_path,
        &keyword,
        original_mode,
    )?;
    Ok(format!("Excel 已保存到: {}", output_path))
}

/// 导出 Word 命令
#[tauri::command]
fn export_word(
    exact_results: Vec<excel_search::ExcelSearchResult>,
    associative_results: Vec<excel_search::AssociativeMatchResult>,
    output_path: String,
    keyword: String,
) -> Result<String, String> {
    excel_search::export_to_word(
        &exact_results,
        &associative_results,
        &output_path,
        &keyword,
    )?;
    Ok(format!("Word 报告已保存到: {}", output_path))
}

/// 导出统计结果到 Excel
#[tauri::command]
fn export_count(
    counts: Vec<excel_search::KeywordCount>,
    output_path: String,
) -> Result<String, String> {
    use rust_xlsxwriter::{Workbook, Format, FormatBorder, Color};
    let mut workbook = Workbook::new();
    let sheet = workbook.add_worksheet();
    sheet.set_name("统计结果")
        .map_err(|e| format!("无法设置工作表名: {}", e))?;
    let hf = Format::new().set_bold().set_background_color(Color::RGB(0x4472C4))
        .set_font_color(Color::White).set_border(FormatBorder::Thin);
    let cf = Format::new().set_border(FormatBorder::Thin);
    sheet.write_with_format(0, 0, "字段", &hf).map_err(|e| format!("写入失败: {}", e))?;
    sheet.write_with_format(0, 1, "次数", &hf).map_err(|e| format!("写入失败: {}", e))?;
    for (i, c) in counts.iter().enumerate() {
        let r = (i + 1) as u32;
        sheet.write_with_format(r, 0, c.keyword.as_str(), &cf).map_err(|e| format!("写入失败: {}", e))?;
        sheet.write_with_format(r, 1, c.count, &cf).map_err(|e| format!("写入失败: {}", e))?;
    }
    sheet.set_column_width(0, 30).map_err(|e| format!("设置列宽失败: {}", e))?;
    sheet.set_column_width(1, 10).map_err(|e| format!("设置列宽失败: {}", e))?;
    workbook.save(&output_path).map_err(|e| format!("保存失败: {}", e))?;
    Ok(format!("统计结果已保存到: {}", output_path))
}

/// 导出"判断是否出现"结果到 Excel
///
/// 【分表导出】若关键字来自多个表（source_sheet 非空），按来源表分多个工作表，一一对应。
/// 例如：关键字来自 1月~7月 共 7 个表，导出的 Excel 有 7 个工作表，
/// 每个工作表名 = 来源表名，内容 = 该表来源的关键字的"是/否"结果。
/// 单表搜索时 source_sheet 为空，导出单个"出现判断"工作表。
///
/// 【Excel 限制】工作表名最多 31 字符，超长自动截断。
#[tauri::command]
fn export_presence(
    presence: Vec<excel_search::KeywordPresence>,
    output_path: String,
) -> Result<String, String> {
    use rust_xlsxwriter::{Workbook, Format, FormatBorder, Color};
    let mut workbook = Workbook::new();
    let hf = Format::new().set_bold().set_background_color(Color::RGB(0x4472C4))
        .set_font_color(Color::White).set_border(FormatBorder::Thin);
    let cf = Format::new().set_border(FormatBorder::Thin);

    // 按 source_sheet 分组（保留出现顺序）
    let mut groups: Vec<(String, Vec<&excel_search::KeywordPresence>)> = Vec::new();
    let mut group_idx: std::collections::HashMap<String, usize> = std::collections::HashMap::new();
    for p in &presence {
        let key = if p.source_sheet.is_empty() { "出现判断".to_string() } else { p.source_sheet.clone() };
        if let Some(&idx) = group_idx.get(&key) {
            groups[idx].1.push(p);
        } else {
            let idx = groups.len();
            group_idx.insert(key.clone(), idx);
            groups.push((key, vec![p]));
        }
    }

    // 单组时只建一个 sheet；多组时每组一个 sheet（按来源表一一对应）
    for (sheet_name, items) in &groups {
        let sheet = workbook.add_worksheet();
        // sheet 名最多 31 字符（Excel 限制）
        let sn = if sheet_name.len() > 31 { &sheet_name[..31] } else { sheet_name.as_str() };
        sheet.set_name(sn).map_err(|e| format!("无法设置工作表名: {}", e))?;
        sheet.write_with_format(0, 0, "字段", &hf).map_err(|e| format!("写入失败: {}", e))?;
        sheet.write_with_format(0, 1, "是否出现", &hf).map_err(|e| format!("写入失败: {}", e))?;
        let yes_count = items.iter().filter(|p| p.present == "是").count();
        let no_count = items.iter().filter(|p| p.present == "否").count();
        sheet.write_with_format(0, 2, "汇总", &hf).map_err(|e| format!("写入失败: {}", e))?;
        for (i, p) in items.iter().enumerate() {
            let r = (i + 1) as u32;
            sheet.write_with_format(r, 0, p.keyword.as_str(), &cf).map_err(|e| format!("写入失败: {}", e))?;
            let yes = p.present == "是";
            let fmt = if yes {
                Format::new().set_border(FormatBorder::Thin).set_font_color(Color::Green).set_bold()
            } else {
                Format::new().set_border(FormatBorder::Thin).set_font_color(Color::RGB(0xC00000))
            };
            sheet.write_with_format(r, 1, p.present.as_str(), &fmt).map_err(|e| format!("写入失败: {}", e))?;
        }
        let summary = format!("是 {} 个 / 否 {} 个 / 共 {} 个", yes_count, no_count, items.len());
        sheet.write_with_format(1, 2, summary.as_str(), &cf).map_err(|e| format!("写入失败: {}", e))?;
        sheet.set_column_width(0, 30).map_err(|e| format!("设置列宽失败: {}", e))?;
        sheet.set_column_width(1, 12).map_err(|e| format!("设置列宽失败: {}", e))?;
        sheet.set_column_width(2, 28).map_err(|e| format!("设置列宽失败: {}", e))?;
    }

    workbook.save(&output_path).map_err(|e| format!("保存失败: {}", e))?;
    Ok(format!("出现判断结果已保存到: {}", output_path))
}

/// 导出聚合统计结果到 Excel
#[tauri::command]
fn export_aggregate(
    aggregations: Vec<excel_search::AggregationResult>,
    output_path: String,
) -> Result<String, String> {
    use rust_xlsxwriter::{Workbook, Format, FormatBorder, Color};
    let mut workbook = Workbook::new();
    let sheet = workbook.add_worksheet();
    sheet.set_name("聚合统计").map_err(|e| format!("无法设置工作表名: {}", e))?;
    let hf = Format::new().set_bold().set_background_color(Color::RGB(0x4472C4))
        .set_font_color(Color::White).set_border(FormatBorder::Thin);
    let cf = Format::new().set_border(FormatBorder::Thin);
    let bf = Format::new().set_bold().set_border(FormatBorder::Thin);

    let mut row: u32 = 0;
    for agg in &aggregations {
        // 关键字标题
        sheet.write_with_format(row, 0, format!("关键字: {}", agg.keyword).as_str(), &bf)
            .map_err(|e| format!("写入失败: {}", e))?;
        row += 1;
        sheet.write_with_format(row, 0, format!("匹配行数: {}", agg.total_rows).as_str(), &cf)
            .map_err(|e| format!("写入失败: {}", e))?;
        row += 1;

        // 求和表头
        sheet.write_with_format(row, 0, "字段", &hf).map_err(|e| format!("写入失败: {}", e))?;
        sheet.write_with_format(row, 1, "求和", &hf).map_err(|e| format!("写入失败: {}", e))?;
        sheet.write_with_format(row, 2, "数值个数", &hf).map_err(|e| format!("写入失败: {}", e))?;
        sheet.write_with_format(row, 3, "类型", &hf).map_err(|e| format!("写入失败: {}", e))?;
        row += 1;
        for s in &agg.sums {
            sheet.write_with_format(row, 0, s.field.as_str(), &cf).map_err(|e| format!("写入失败: {}", e))?;
            sheet.write_with_format(row, 1, s.sum, &cf).map_err(|e| format!("写入失败: {}", e))?;
            sheet.write_with_format(row, 2, s.count, &cf).map_err(|e| format!("写入失败: {}", e))?;
            sheet.write_with_format(row, 3, "求和", &cf).map_err(|e| format!("写入失败: {}", e))?;
            row += 1;
        }
        // 去重种类
        for d in &agg.distinct_counts {
            sheet.write_with_format(row, 0, d.field.as_str(), &cf).map_err(|e| format!("写入失败: {}", e))?;
            sheet.write_with_format(row, 1, d.distinct_count, &cf).map_err(|e| format!("写入失败: {}", e))?;
            sheet.write_with_format(row, 2, d.total_count, &cf).map_err(|e| format!("写入失败: {}", e))?;
            sheet.write_with_format(row, 3, "去重种类", &cf).map_err(|e| format!("写入失败: {}", e))?;
            row += 1;
        }
        // 合计
        if let Some(gt) = &agg.grand_total {
            sheet.write_with_format(row, 0, gt.fields.as_str(), &bf).map_err(|e| format!("写入失败: {}", e))?;
            sheet.write_with_format(row, 1, gt.total, &bf).map_err(|e| format!("写入失败: {}", e))?;
            sheet.write_with_format(row, 2, "", &cf).map_err(|e| format!("写入失败: {}", e))?;
            sheet.write_with_format(row, 3, "合计", &bf).map_err(|e| format!("写入失败: {}", e))?;
            row += 1;
        }
        row += 1; // 空行分隔
    }
    sheet.set_column_width(0, 24).map_err(|e| format!("设置列宽失败: {}", e))?;
    sheet.set_column_width(1, 14).map_err(|e| format!("设置列宽失败: {}", e))?;
    sheet.set_column_width(2, 12).map_err(|e| format!("设置列宽失败: {}", e))?;
    sheet.set_column_width(3, 12).map_err(|e| format!("设置列宽失败: {}", e))?;
    workbook.save(&output_path).map_err(|e| format!("保存失败: {}", e))?;
    Ok(format!("聚合统计已保存到: {}", output_path))
}

/// 通用多表导出：把多份结果写入同一个 Excel 的不同工作表（结果中心的"合并导出"）
#[derive(Debug, serde::Deserialize)]
pub struct ExportSheetData {
    pub name: String,
    pub headers: Vec<String>,
    pub rows: Vec<Vec<serde_json::Value>>,
}

#[tauri::command]
fn export_results_to_excel(
    sheets: Vec<ExportSheetData>,
    output_path: String,
) -> Result<String, String> {
    use rust_xlsxwriter::{Workbook, Format, FormatBorder, Color};
    if sheets.is_empty() {
        return Err("没有可导出的结果".to_string());
    }
    let mut workbook = Workbook::new();
    let hf = Format::new().set_bold().set_background_color(Color::RGB(0x4472C4))
        .set_font_color(Color::White).set_border(FormatBorder::Thin);
    let cf = Format::new().set_border(FormatBorder::Thin);
    for (i, sd) in sheets.iter().enumerate() {
        let base = if sd.name.trim().is_empty() {
            format!("结果{}", i + 1)
        } else {
            sd.name.trim().to_string()
        };
        let sheet = workbook.add_worksheet();
        let sn: String = base.chars().take(31).collect();
        sheet.set_name(&sn).map_err(|e| format!("无法设置工作表名: {}", e))?;
        for (c, h) in sd.headers.iter().enumerate() {
            sheet.write_with_format(0, c as u16, h.as_str(), &hf)
                .map_err(|e| format!("写入表头失败: {}", e))?;
        }
        for (r, row) in sd.rows.iter().enumerate() {
            let rr = (r + 1) as u32;
            for (c, v) in row.iter().enumerate() {
                let cc = c as u16;
                let res = match v {
                    serde_json::Value::Number(n) => {
                        if let Some(f) = n.as_f64() {
                            sheet.write_with_format(rr, cc, f, &cf)
                        } else {
                            sheet.write_with_format(rr, cc, n.to_string().as_str(), &cf)
                        }
                    }
                    other => sheet.write_with_format(rr, cc, other.as_str().unwrap_or(""), &cf),
                };
                res.map_err(|e| format!("写入数据失败: {}", e))?;
            }
        }
        for c in 0..sd.headers.len().max(1) {
            sheet.set_column_width(c as u16, 18).map_err(|e| format!("设置列宽失败: {}", e))?;
        }
    }
    workbook.save(&output_path).map_err(|e| format!("保存失败: {}", e))?;
    Ok(format!("已导出 {} 个工作表到: {}", sheets.len(), output_path))
}

/// 批量搜索：从指定 Excel 范围读取值，逐一搜索
///
/// 【核心设计】去重 + 映射，保证速度：
///   1. kw_link         = 源文件读出的完整 (关键字, 关联值) 列表，逐行保留
///   2. dedup_kw_link   = 去重后的列表，相同组合只留一个（永远只搜这个）
///   3. keywords        = 去重列表的关键字部分，给 count_index / count_keywords 用
///   4. dedup_keywords  = 用户勾选：true=只返回去重结果；false=逐行展开（用 map 回填）
///
/// 【三条搜索路径】按 use_index / link_active / 关键字数自动选最快：
///   路径A：有索引 + 无关联 + 关键字≤5000  -> SQLite 批量 JOIN（count_index），最快
///   路径B：有索引 + 有关联                -> 索引逐个取行 + link_match 过滤
///   路径C：无索引 / 关键字>5000            -> calamine count_keywords 一次遍历
///
/// 【展开逻辑】dedup_keywords=false 时，把去重搜索结果按 kw_link 顺序映射回完整列表，
///   每行一个"是/否"或计数，不额外搜索（查表 O(1)）。
#[tauri::command]
fn batch_search_excel(
    app_handle: tauri::AppHandle,
    config: excel_search::BatchSearchConfig,
) -> Result<serde_json::Value, String> {
    let start = std::time::Instant::now();

    // 统一根目录写法，与其它模式共享同一个索引库
    let mut config = config;
    config.search_dirs = normalize_root_dirs(&config.search_dirs);

    let _ = app_handle.emit("excel-progress", excel_search::ExcelSearchProgress {
        current_file: config.source_file.clone(),
        files_scanned: 0,
        stage: "正在读取源范围...".into(),
    });

    // 确定索引数据库路径（按搜索目录哈希定位到 AppData）
    let db_path = resolve_index_db_path(&app_handle, &config.search_dirs);
    // 索引不存在时自动构建（指定文件/新目录首次搜索都会触发）
    let mut use_index = config.use_index && !db_path.is_empty();
    let t_setup = std::time::Instant::now();
    if use_index && !sqlite_index::index_exists(&db_path) {
        let _ = app_handle.emit("excel-progress", excel_search::ExcelSearchProgress {
            current_file: String::new(), files_scanned: 0,
            stage: "首次搜索，正在构建搜索索引（仅此一次，之后会很快）...".into(),
        });
        if locked_build_index(&app_handle, &db_path, &config.search_dirs, config.search_depth).is_err() {
            use_index = false; // 构建失败，回退 calamine
        }
        eprintln!("[batch] build_index 耗时 {}ms", t_setup.elapsed().as_millis());
    }
    // 确保索引最新（增量更新，不阻塞返回）
    if use_index {
        let t_upd = std::time::Instant::now();
        let _ = locked_update_index(&app_handle, &db_path, &config.search_dirs, config.search_depth);
        eprintln!("[batch] update_index 耗时 {}ms", t_upd.elapsed().as_millis());
    }

    // ---- 读取关键字 + 关联值，构建去重映射 ----
    // kw_link：源文件每行一个 (关键字, 关联值)，完整保留（用于逐行模式展开）
    let _ = app_handle.emit("excel-progress", excel_search::ExcelSearchProgress {
        current_file: config.source_file.clone(), files_scanned: 0,
        stage: format!("正在读取源文件关键字（范围 {}, 工作表 {}）...", config.cell_range,
            if config.source_sheet.is_empty() { "全部".to_string() } else { config.source_sheet.clone() }),
    });
    let t_kw = std::time::Instant::now();
    let kw_link = excel_search::read_keywords_with_link(
        &config.source_file, &config.source_sheet, &config.cell_range,
        &config.link_source_col,
    )?;
    eprintln!("[batch] read_keywords 耗时 {}ms (读到 {} 个)", t_kw.elapsed().as_millis(), kw_link.len());
    // dedup_kw_link：去重后的列表，相同 (关键字,关联值) 只留一个。系统永远只搜这个，避免重复搜索
    let mut dedup_kw_link: Vec<(String, String, String)> = Vec::new();
    let mut dedup_seen = std::collections::HashSet::new();
    for p in &kw_link {
        if dedup_seen.insert((p.0.clone(), p.1.clone())) {
            dedup_kw_link.push(p.clone());
        }
    }
    let dedup_count = kw_link.len() - dedup_kw_link.len();
    eprintln!("[batch] 源关键字 {} 个, 去重后 {} 个 (重复 {})", kw_link.len(), dedup_kw_link.len(), dedup_count);
    // keywords：去重列表的关键字部分，给 count_index / count_keywords 用
    let keywords: Vec<String> = dedup_kw_link.iter().map(|(k, _, _)| k.clone()).collect();
    let _ = app_handle.emit("excel-progress", excel_search::ExcelSearchProgress {
        current_file: config.source_file.clone(), files_scanned: keywords.len() as u64,
        stage: format!("正在搜索（去重后 {} 个关键字）...", keywords.len()),
    });
    // link_active：源关联列 + 范围关联列都填了才启用关联校验
    let link_target = config.link_target_col.trim();
    let link_active = !link_target.is_empty() && !config.link_source_col.trim().is_empty();

    // 聚合统计模式
    if config.enable_aggregate {
        let sum_list = excel_search::parse_field_list(&config.sum_fields);
        let distinct_list = excel_search::parse_field_list(&config.distinct_fields);
        let total_list = excel_search::parse_field_list(&config.total_fields);

        let aggregations: Vec<excel_search::AggregationResult> = if use_index {
            kw_link.iter().map(|(kw, link_val, sn)| {
                let mut matched = sqlite_index::search_exact_index(
                    &db_path, kw, config.case_sensitive, 0,
                    &config.search_columns, &config.search_sheets,
                ).unwrap_or_default();
                if link_active {
                    matched.retain(|r| {
                        let key = excel_search::resolve_link_col_key(link_target, &r.headers);
                        key.as_ref().and_then(|k| r.row_data.get(k))
                            .map(|v| excel_search::link_match(link_val, v, config.link_threshold))
                            .unwrap_or(false)
                    });
                }
                excel_search::aggregate_matched(&matched, kw, &sum_list, &distinct_list, &total_list)
            }).collect()
        } else {
            let excel_files = excel_search::read_all_excel_files(&config.search_dirs, config.search_depth)?;
            kw_link.iter().map(|(kw, link_val, sn)| {
                let mut matched = excel_search::search_exact(
                    &excel_files, kw, config.case_sensitive, 0,
                    &config.search_columns, &config.search_sheets,
                );
                if link_active {
                    matched.retain(|r| {
                        let key = excel_search::resolve_link_col_key(link_target, &r.headers);
                        key.as_ref().and_then(|k| r.row_data.get(k))
                            .map(|v| excel_search::link_match(link_val, v, config.link_threshold))
                            .unwrap_or(false)
                    });
                }
                excel_search::aggregate_matched(&matched, kw, &sum_list, &distinct_list, &total_list)
            }).collect()
        };

        let elapsed = start.elapsed().as_millis() as u64;
        let _ = app_handle.emit("excel-complete", excel_search::ExcelSearchStats {
            files_scanned: 0, exact_matches: 0, associative_matches: 0, elapsed_ms: elapsed,
        });
        return Ok(serde_json::json!({
            "aggregate_mode": true, "aggregations": aggregations,
            "stats": { "elapsed_ms": elapsed }
        }));
    }

// ============================================================
// 判断是否出现模式 / 统计模式（共用三条路径）
// ============================================================
// 策略选择（方案 B：Aho-Corasick 单遍匹配，与关键字数量无关）：
//   路径A：有索引 + 无关联校验 -> 从 SQLite 流式读单元格 + AC 单遍匹配（presence_index / count_index）
//   路径B：有索引 + 有关联校验 -> 索引逐个取行 + link_match 过滤（需行数据做关联校验）
//   路径C：无索引               -> calamine count_keywords 读文件到内存 + AC 单遍匹配
//
// 【展开逻辑】dedup_keywords=false 时，所有路径都把去重结果映射回 kw_link 完整列表：
//   先搜 dedup_kw_link 得到 关键字->结果 映射，再按 kw_link 顺序查表回填，每行一个结果。
//   搜索只发生一次（在去重列表上），展开是 O(1) 查表，不额外搜索。
{
    let is_presence = config.enable_presence;
    let is_count = config.enable_count;
    if is_presence || is_count {
        // 有索引且无关联校验 → 路径 A（AC 单遍匹配，无需按关键字数量分流）
        let use_index_join = use_index && !link_active;
        eprintln!("[presence/count] use_index={} link_active={} kw={} -> 路径A={}/B={} C兜底",
            use_index, link_active, keywords.len(),
            use_index_join, use_index && link_active);

        // ---- 路径 A：索引 + 无关联校验 → AC 单遍匹配（presence_index / count_index）----
        if use_index_join {
            let _ = app_handle.emit("excel-progress", excel_search::ExcelSearchProgress {
                current_file: String::new(), files_scanned: keywords.len() as u64,
                stage: format!("正在通过 SQLite 索引搜索 {} 个关键字...", keywords.len()),
            });
            let t_sql = std::time::Instant::now();
            if is_presence {
                // 判断模式：AC 单遍匹配（一次扫描标记所有关键字）
                let mut presence = sqlite_index::presence_index(
                    &db_path, &keywords, config.case_sensitive,
                    &config.search_columns, &config.search_sheets,
                ).unwrap_or_default();
                eprintln!("[batch] presence_index SQL 耗时 {}ms (关键字 {} 个)", t_sql.elapsed().as_millis(), keywords.len());
                if !config.dedup_keywords {
                    let map: std::collections::HashMap<&str, &str> = presence.iter()
                        .map(|p| (p.keyword.as_str(), p.present.as_str())).collect();
                    presence = kw_link.iter().map(|(kw, _, sn)| {
                        let present = map.get(kw.as_str()).copied().unwrap_or("否");
                        excel_search::KeywordPresence { keyword: kw.clone(), present: present.to_string(), source_sheet: sn.clone() }
                    }).collect();
                }
                let elapsed = start.elapsed().as_millis() as u64;
                let _ = app_handle.emit("excel-complete", excel_search::ExcelSearchStats {
                    files_scanned: 0, exact_matches: 0, associative_matches: 0, elapsed_ms: elapsed,
                });
                return Ok(serde_json::json!({ "presence_mode": true, "presence": presence, "stats": { "elapsed_ms": elapsed } }));
            } else {
                // 统计模式：需要计数
                let mut counts = sqlite_index::count_index(
                    &db_path, &keywords, config.case_sensitive,
                    &config.search_columns, &config.search_sheets,
                ).unwrap_or_default();
                eprintln!("[batch] count_index SQL 耗时 {}ms (关键字 {} 个)", t_sql.elapsed().as_millis(), keywords.len());
                if !config.dedup_keywords {
                    let map: std::collections::HashMap<&str, u64> = counts.iter()
                        .map(|c| (c.keyword.as_str(), c.count)).collect();
                    counts = kw_link.iter().map(|(kw, _, sn)| {
                        let cnt = map.get(kw.as_str()).copied().unwrap_or(0);
                        excel_search::KeywordCount { keyword: kw.clone(), count: cnt }
                    }).collect();
                }
                let elapsed = start.elapsed().as_millis() as u64;
                let _ = app_handle.emit("excel-complete", excel_search::ExcelSearchStats {
                    files_scanned: 0, exact_matches: 0, associative_matches: 0, elapsed_ms: elapsed,
                });
                return Ok(serde_json::json!({ "count_mode": true, "counts": counts, "stats": { "elapsed_ms": elapsed } }));
            }
        }

            // ---- 路径 B：有索引 + 关联校验，逐个取行 + link_match ----
            // 关联校验需要行数据做 link_match，无法用纯 COUNT JOIN，必须逐个 search_exact_index 取行
            // 优化：按 dedup_kw_link 搜索（去重后），结果再展开到 kw_link
            if use_index && link_active {
                if is_presence {
                    let presence: Vec<excel_search::KeywordPresence> = dedup_kw_link.iter().map(|(kw, link_val, sn)| {
                        let matched = sqlite_index::search_exact_index(
                            &db_path, kw, config.case_sensitive, 0,
                            &config.search_columns, &config.search_sheets,
                        ).unwrap_or_default();
                        let present = matched.iter().any(|r| {
                            let key = excel_search::resolve_link_col_key(link_target, &r.headers);
                            key.as_ref().and_then(|k| r.row_data.get(k))
                                .map(|v| excel_search::link_match(link_val, v, config.link_threshold))
                                .unwrap_or(false)
                        });
                        excel_search::KeywordPresence {
                            keyword: kw.clone(),
                            present: if present { "是".to_string() } else { "否".to_string() },
                            source_sheet: sn.clone(),
                        }
                    }).collect();
                    // 展开去重结果到完整列表
                    let presence = if !config.dedup_keywords {
                        let map: std::collections::HashMap<String, &str> = dedup_kw_link.iter().zip(presence.iter())
                            .map(|(p, r)| (format!("{}{}", p.0, p.1), r.present.as_str())).collect();
                        kw_link.iter().map(|(kw, lv, sn)| {
                            let present = map.get(&format!("{}{}", kw, lv)).copied().unwrap_or("否");
                            excel_search::KeywordPresence { keyword: kw.clone(), present: present.to_string(), source_sheet: sn.clone() }
                        }).collect()
                    } else { presence };
                    let elapsed = start.elapsed().as_millis() as u64;
                    let _ = app_handle.emit("excel-complete", excel_search::ExcelSearchStats {
                        files_scanned: 0, exact_matches: 0, associative_matches: 0, elapsed_ms: elapsed,
                    });
                    return Ok(serde_json::json!({ "presence_mode": true, "presence": presence, "stats": { "elapsed_ms": elapsed } }));
                } else {
                    let counts: Vec<excel_search::KeywordCount> = dedup_kw_link.iter().map(|(kw, link_val, sn)| {
                        let matched = sqlite_index::search_exact_index(
                            &db_path, kw, config.case_sensitive, 0,
                            &config.search_columns, &config.search_sheets,
                        ).unwrap_or_default();
                        let mut seen = std::collections::HashSet::new();
                        for r in &matched {
                            let key = excel_search::resolve_link_col_key(link_target, &r.headers);
                            if let Some(v) = key.as_ref().and_then(|k| r.row_data.get(k)) {
                                if excel_search::link_match(link_val, v, config.link_threshold) {
                                    seen.insert((r.path.clone(), r.sheet_name.clone(), r.row_number));
                                }
                            }
                        }
                        excel_search::KeywordCount { keyword: kw.clone(), count: seen.len() as u64 }
                    }).collect();
                    let elapsed = start.elapsed().as_millis() as u64;
                    let _ = app_handle.emit("excel-complete", excel_search::ExcelSearchStats {
                        files_scanned: 0, exact_matches: 0, associative_matches: 0, elapsed_ms: elapsed,
                    });
                    return Ok(serde_json::json!({ "count_mode": true, "counts": counts, "stats": { "elapsed_ms": elapsed } }));
                }
            }

            // ---- 路径 C：calamine（无索引）----
            // 无索引时读文件进内存，count_keywords（方案 B：AC 单遍匹配）一次遍历同时检查所有关键字
            let excel_files = excel_search::read_all_excel_files(&config.search_dirs, config.search_depth)?;
            if link_active {
                // 有关联校验：逐个 search_exact + link_match
                // 缓存：相同关键字只搜一次（同名不同关联值复用同一批命中行，只换关联值校验）
                use std::collections::HashMap;
                let mut search_cache: HashMap<String, Vec<excel_search::ExcelSearchResult>> = HashMap::new();
                let get_matched = |kw: &str, cache: &mut HashMap<String, Vec<excel_search::ExcelSearchResult>>| {
                    if !cache.contains_key(kw) {
                        cache.insert(kw.to_string(), excel_search::search_exact(
                            &excel_files, kw, config.case_sensitive, 0,
                            &config.search_columns, &config.search_sheets,
                        ));
                    }
                    cache.get(kw).unwrap().clone()
                };
                if is_presence {
                    let presence: Vec<excel_search::KeywordPresence> = dedup_kw_link.iter().map(|(kw, link_val, sn)| {
                        let matched = get_matched(kw, &mut search_cache);
                        let present = matched.iter().any(|r| {
                            let key = excel_search::resolve_link_col_key(link_target, &r.headers);
                            key.as_ref().and_then(|k| r.row_data.get(k))
                                .map(|v| excel_search::link_match(link_val, v, config.link_threshold))
                                .unwrap_or(false)
                        });
                        excel_search::KeywordPresence {
                            keyword: kw.clone(),
                            present: if present { "是".to_string() } else { "否".to_string() },
                            source_sheet: sn.clone(),
                        }
                    }).collect();
                    let presence = if !config.dedup_keywords {
                        let map: std::collections::HashMap<String, &str> = dedup_kw_link.iter().zip(presence.iter())
                            .map(|(p, r)| (format!("{}{}", p.0, p.1), r.present.as_str())).collect();
                        kw_link.iter().map(|(kw, lv, sn)| {
                            let present = map.get(&format!("{}{}", kw, lv)).copied().unwrap_or("否");
                            excel_search::KeywordPresence { keyword: kw.clone(), present: present.to_string(), source_sheet: sn.clone() }
                        }).collect()
                    } else { presence };
                    let elapsed = start.elapsed().as_millis() as u64;
                    let _ = app_handle.emit("excel-complete", excel_search::ExcelSearchStats {
                        files_scanned: excel_files.len() as u64, exact_matches: 0, associative_matches: 0, elapsed_ms: elapsed,
                    });
                    return Ok(serde_json::json!({ "presence_mode": true, "presence": presence, "stats": { "elapsed_ms": elapsed, "files_scanned": excel_files.len() } }));
                } else {
                    let counts: Vec<excel_search::KeywordCount> = dedup_kw_link.iter().map(|(kw, link_val, sn)| {
                        let matched = get_matched(kw, &mut search_cache);
                        let mut seen = std::collections::HashSet::new();
                        for r in &matched {
                            let key = excel_search::resolve_link_col_key(link_target, &r.headers);
                            if let Some(v) = key.as_ref().and_then(|k| r.row_data.get(k)) {
                                if excel_search::link_match(link_val, v, config.link_threshold) {
                                    seen.insert((r.path.clone(), r.sheet_name.clone(), r.row_number));
                                }
                            }
                        }
                        excel_search::KeywordCount { keyword: kw.clone(), count: seen.len() as u64 }
                    }).collect();
                    let elapsed = start.elapsed().as_millis() as u64;
                    let _ = app_handle.emit("excel-complete", excel_search::ExcelSearchStats {
                        files_scanned: excel_files.len() as u64, exact_matches: 0, associative_matches: 0, elapsed_ms: elapsed,
                    });
                    return Ok(serde_json::json!({ "count_mode": true, "counts": counts, "stats": { "elapsed_ms": elapsed, "files_scanned": excel_files.len() } }));
                }
            }
            // 无关联校验：count_keywords 一次遍历同时检查所有关键字
            let counts = excel_search::count_keywords(
                &excel_files, &keywords, config.case_sensitive,
                &config.search_columns, &config.search_sheets,
            );
            let elapsed = start.elapsed().as_millis() as u64;
            let _ = app_handle.emit("excel-complete", excel_search::ExcelSearchStats {
                files_scanned: excel_files.len() as u64, exact_matches: 0, associative_matches: 0, elapsed_ms: elapsed,
            });
            return if is_presence {
                let mut presence: Vec<excel_search::KeywordPresence> = counts.iter().map(|c| excel_search::KeywordPresence {
                    keyword: c.keyword.clone(),
                    present: if c.count > 0 { "是".to_string() } else { "否".to_string() },
                    source_sheet: String::new(),
                }).collect();
                // 不去重时：展开为完整列表（每行一个"是/否"）
                if !config.dedup_keywords {
                    let map: std::collections::HashMap<&str, &str> = presence.iter()
                        .map(|p| (p.keyword.as_str(), p.present.as_str())).collect();
                    presence = kw_link.iter().map(|(kw, _, sn)| {
                        let present = map.get(kw.as_str()).copied().unwrap_or("否");
                        excel_search::KeywordPresence { keyword: kw.clone(), present: present.to_string(), source_sheet: sn.clone() }
                    }).collect();
                }
                Ok(serde_json::json!({ "presence_mode": true, "presence": presence, "stats": { "elapsed_ms": elapsed, "files_scanned": excel_files.len() } }))
            } else {
                let mut counts = counts;
                if !config.dedup_keywords {
                    let map: std::collections::HashMap<&str, u64> = counts.iter()
                        .map(|c| (c.keyword.as_str(), c.count)).collect();
                    counts = kw_link.iter().map(|(kw, _, sn)| {
                        let cnt = map.get(kw.as_str()).copied().unwrap_or(0);
                        excel_search::KeywordCount { keyword: kw.clone(), count: cnt }
                    }).collect();
                }
                Ok(serde_json::json!({ "count_mode": true, "counts": counts, "stats": { "elapsed_ms": elapsed, "files_scanned": excel_files.len() } }))
            };
        }
    }

    let batch_results = excel_search::batch_search_from_range(&config)?;

    let elapsed = start.elapsed().as_millis() as u64;
    let total_exact: u64 = batch_results.iter().map(|r| r.exact_results.len() as u64).sum();
    let total_assoc: u64 = batch_results.iter()
        .map(|r| r.associative_results.iter().map(|a| a.related_records.len() as u64).sum::<u64>())
        .sum();

    let _ = app_handle.emit("excel-complete", excel_search::ExcelSearchStats {
        files_scanned: 0,
        exact_matches: total_exact,
        associative_matches: total_assoc,
        elapsed_ms: elapsed,
    });

    Ok(serde_json::json!({
        "batch_results": batch_results,
        "total_keywords": batch_results.len(),
        "stats": {
            "exact_matches": total_exact,
            "associative_matches": total_assoc,
            "elapsed_ms": elapsed,
        }
    }))
}

/// 手动构建搜索索引（路径自动按 root_dirs 哈希定位到 AppData）
#[tauri::command]
fn build_search_index(
    app_handle: tauri::AppHandle,
    root_dirs: Vec<String>,
    #[allow(unused_variables)] search_depth: Option<usize>,
) -> Result<sqlite_index::IndexBuildStats, String> {
    let root_dirs = normalize_root_dirs(&root_dirs);
    let db_path = resolve_index_db_path(&app_handle, &root_dirs);
    let depth = search_depth.unwrap_or(1);
    locked_build_index(&app_handle, &db_path, &root_dirs, depth)
}

/// 检查索引状态（路径自动按 root_dirs 哈希定位到 AppData）
#[tauri::command]
fn check_index_status(
    app_handle: tauri::AppHandle,
    root_dirs: Vec<String>,
    #[allow(unused_variables)] search_depth: Option<usize>,
) -> Result<sqlite_index::IndexStatus, String> {
    let root_dirs = normalize_root_dirs(&root_dirs);
    let db_path = resolve_index_db_path(&app_handle, &root_dirs);
    let depth = search_depth.unwrap_or(1);
    sqlite_index::check_index_status(&db_path, &root_dirs, depth)
}

/// 清除搜索索引（路径自动按 root_dirs 哈希定位到 AppData）
#[tauri::command]
fn clear_search_index(
    app_handle: tauri::AppHandle,
    root_dirs: Vec<String>,
) -> Result<String, String> {
    let root_dirs = normalize_root_dirs(&root_dirs);
    let db_path = resolve_index_db_path(&app_handle, &root_dirs);
    sqlite_index::clear_index(&db_path)?;
    Ok("索引已清除".into())
}

/// 清空所有索引：删除 AppData 下整个 index 文件夹（释放磁盘空间）
#[tauri::command]
fn clear_all_indexes(app_handle: tauri::AppHandle) -> Result<String, String> {
    let base = app_handle.path().app_local_data_dir()
        .map_err(|e| format!("无法获取应用数据目录: {}", e))?;
    let index_dir = base.join("index");
    if !index_dir.exists() {
        return Ok("没有需要清理的索引".into());
    }
    // 统计释放空间
    let mut total_bytes: u64 = 0;
    for entry in std::fs::read_dir(&index_dir).map_err(|e| format!("读取索引目录失败: {}", e))? {
        if let Ok(e) = entry {
            if let Ok(m) = e.metadata() {
                total_bytes += m.len();
            }
        }
    }
    std::fs::remove_dir_all(&index_dir).map_err(|e| format!("删除索引目录失败: {}", e))?;
    let mb = total_bytes as f64 / (1024.0 * 1024.0);
    Ok(format!("已清空所有索引，释放 {:.1} MB 磁盘空间", mb))
}

// ============================================================
// 第五部分：程序入口
// ============================================================

/// Tauri 应用的入口点
///
/// 这里的流程：
/// 1. 创建一个 Tauri 应用构建器
/// 2. 注册对话框插件（用于"浏览文件夹"功能）
/// 3. 注册 search_files 命令（让前端能调用它）
/// 4. 运行应用
/// 分析命令共用：确保索引可用，返回索引库路径
fn ensure_analysis_index(
    app_handle: &tauri::AppHandle,
    root_dirs: &[String],
    depth: usize,
) -> Result<String, String> {
    // 统一根目录写法：分析/建议模式与搜索模式共享同一个索引库
    let root_dirs = normalize_root_dirs(root_dirs);
    let db_path = resolve_index_db_path(app_handle, &root_dirs);
    if db_path.is_empty() {
        return Err("无法定位索引目录".into());
    }
    if !sqlite_index::index_exists(&db_path) {
        locked_build_index(app_handle, &db_path, &root_dirs, depth)
            .map_err(|e| format!("索引构建失败: {}", e))?;
    } else {
        match sqlite_index::check_index_status(&db_path, &root_dirs, depth) {
            Ok(status) if status.stale_files == 0 && status.missing_files == 0 => {}
            _ => {
                let _ = locked_update_index(app_handle, &db_path, &root_dirs, depth);
            }
        }
    }
    Ok(db_path)
}

/// 快速分类统计（如：张三医生的病人分几类、每类多少）
#[tauri::command]
fn analyze_category_stats(
    app_handle: tauri::AppHandle,
    config: analyze::CategoryStatsConfig,
) -> Result<analyze::CategoryStatsResult, String> {
    let depth = config.search_depth.unwrap_or(0);
    let db_path = ensure_analysis_index(&app_handle, &config.root_dirs, depth)?;
    analyze::category_stats(&db_path, &config)
}

/// 趋势分析：按文件名/表名识别时间汇总数值字段，并给出贡献排序
#[tauri::command]
fn analyze_trend(
    app_handle: tauri::AppHandle,
    config: analyze::TrendConfig,
) -> Result<analyze::TrendResult, String> {
    let depth = config.search_depth.unwrap_or(0);
    let db_path = ensure_analysis_index(&app_handle, &config.root_dirs, depth)?;
    analyze::trend(&db_path, &config)
}

/// 两列数值的 Pearson 相关系数
#[tauri::command]
fn analyze_correlation(
    app_handle: tauri::AppHandle,
    config: analyze::CorrelationConfig,
) -> Result<analyze::CorrelationResult, String> {
    let depth = config.search_depth.unwrap_or(0);
    let db_path = ensure_analysis_index(&app_handle, &config.root_dirs, depth)?;
    analyze::correlation(&db_path, &config)
}

/// 建议模式：像财务分析师一样，对"想提升的指标 + 数据范围"做综合分析并给出提升建议
#[tauri::command]
fn analyze_recommendations(
    app_handle: tauri::AppHandle,
    config: analyze::RecommendationConfig,
) -> Result<analyze::RecommendationResult, String> {
    let depth = config.search_depth.unwrap_or(0);
    let db_path = ensure_analysis_index(&app_handle, &config.root_dirs, depth)?;
    analyze::recommendations(&db_path, &config)
}

/// 找出与目标列最相关的字段
#[tauri::command]
fn analyze_correlation_target(
    app_handle: tauri::AppHandle,
    config: analyze::CorrelationTargetConfig,
) -> Result<Vec<analyze::PairCorrelation>, String> {
    let depth = config.search_depth.unwrap_or(0);
    let db_path = ensure_analysis_index(&app_handle, &config.root_dirs, depth)?;
    analyze::correlation_target(&db_path, &config)
}


// ============================================================
// 本地知识库（V1：学习本地 Excel 结构画像；V2 将叠加向量语义检索）
// 存储：AppData/knowledge/kb.db；学习是增量式的（mtime+size 未变跳过）
// ============================================================

/// 学习：扫描目录/文件，把 文件→表→列 结构画像写入知识库。
/// 通过 kb-progress 事件向前端推送进度（当前文件 / 已完成数 / 总数）。
#[tauri::command]
fn kb_learn(
    app_handle: tauri::AppHandle,
    root_dirs: Vec<String>,
    search_depth: Option<usize>,
) -> Result<knowledge::KbLearnStats, String> {
    let root_dirs = normalize_root_dirs(&root_dirs);
    if root_dirs.is_empty() {
        return Err("请先选择要学习的目录或文件".into());
    }
    let data_dir = app_handle
        .path()
        .app_local_data_dir()
        .map_err(|e| format!("无法获取应用数据目录: {}", e))?;
    let db_path = knowledge::kb_db_path(&data_dir);
    let depth = search_depth.unwrap_or(0);
    knowledge::learn(&db_path, &root_dirs, depth, &mut |msg, done, total| {
        let _ = app_handle.emit(
            "kb-progress",
            serde_json::json!({ "message": msg, "done": done, "total": total }),
        );
    })
}

/// 知识库状态：文件/表/列数量 + 库大小
#[tauri::command]
fn kb_status(app_handle: tauri::AppHandle) -> Result<knowledge::KbStatus, String> {
    let data_dir = app_handle
        .path()
        .app_local_data_dir()
        .map_err(|e| format!("无法获取应用数据目录: {}", e))?;
    let db_path = knowledge::kb_db_path(&data_dir);
    knowledge::status(&db_path)
}

/// 查询知识库：用大白话描述要找的数据，返回最相关的 文件/表/列。
/// semantic=true 且已有向量时，走"向量语义 + 关键字 RRF 融合"；否则退回纯关键字。
/// rerank=true 时再加载交叉编码器对粗排 top-30 精排（更准，首次需下载约 1.1GB）。
/// async + spawn_blocking：模型首次加载/向量余弦/重排都不卡 UI 线程。
#[tauri::command]
async fn kb_query(
    app_handle: tauri::AppHandle,
    query: String,
    limit: Option<usize>,
    semantic: Option<bool>,
    rerank: Option<bool>,
) -> Result<Vec<knowledge::KbMatch>, String> {
    let data_dir = app_handle
        .path()
        .app_local_data_dir()
        .map_err(|e| format!("无法获取应用数据目录: {}", e))?;
    let db_path = knowledge::kb_db_path(&data_dir);
    let cache_dir = data_dir.join("knowledge").join("models");
    let limit = limit.unwrap_or(20);
    let use_rerank = rerank.unwrap_or(false);
    if !semantic.unwrap_or(true) {
        return knowledge::query(&db_path, &query, limit);
    }

    let result = tauri::async_runtime::spawn_blocking(move || -> Result<Vec<knowledge::KbMatch>, String> {
        // 还没有任何向量 → 纯关键字
        if knowledge::vector_count(&db_path)? == 0 {
            return knowledge::query(&db_path, &query, limit);
        }
        // 请求了重排：懒加载交叉编码器（有进度提示）
        let mut rr_guard = if use_rerank {
            let mut g = knowledge::kb_reranker().lock().map_err(|e| format!("重排模型锁失败: {}", e))?;
            if g.is_none() {
                let model_name = knowledge::kb_reranker_model_name().unwrap_or_else(|| "base".into());
                let _ = app_handle.emit(
                    "kb-rerank-progress",
                    serde_json::json!({ "phase": "load", "done": 0, "total": 0, "message": format!("正在加载重排模型 {}（首次使用需下载 {}，请耐心等待）...", model_name, knowledge::reranker_size_hint(&model_name)) }),
                );
                *g = Some(knowledge::load_reranker_model(&cache_dir, &model_name, "")?);
            }
            Some(g)
        } else {
            None
        };
        let rr = rr_guard.as_mut().map(|g| g.as_mut().unwrap());
        // V2.3：上次向量化用的是 BGE-M3 → 走三路 RRF 查询（稠密+稀疏+关键字）
        if knowledge::kb_vector_model(&db_path).as_deref() == Some("m3") {
            let mut guard = knowledge::kb_m3().lock().map_err(|e| format!("BGE-M3 模型锁失败: {}", e))?;
            if guard.is_none() {
                let _ = app_handle.emit(
                    "kb-vector-progress",
                    serde_json::json!({ "phase": "load", "done": 0, "total": 0, "message": "正在加载 BGE-M3 模型（首次使用需下载约 2GB，请耐心等待）..." }),
                );
                *guard = Some(knowledge::load_m3_model(&cache_dir, "")?);
            }
            return knowledge::query_semantic_m3(&db_path, &query, limit, guard.as_mut().unwrap(), rr);
        }
        // 普通稠密模型：模型没加载就按"上次向量化用的模型"加载（维度必须一致，否则余弦失真）
        let mut guard = knowledge::kb_model().lock().map_err(|e| format!("模型锁失败: {}", e))?;
        if guard.is_none() {
            let model_name = knowledge::kb_vector_model(&db_path).unwrap_or_else(|| "small".into());
            let _ = app_handle.emit(
                "kb-vector-progress",
                serde_json::json!({ "phase": "load", "done": 0, "total": 0, "message": format!("正在加载语义模型 {}（首次使用需下载，请耐心等待）...", model_name) }),
            );
            *guard = Some(knowledge::load_embedding_model(&cache_dir, &model_name, "")?);
        }
        knowledge::query_semantic(
            &db_path, &query, limit, guard.as_mut().unwrap(), rr,
        )
    })
    .await
    .map_err(|e| format!("查询后台任务失败: {}", e))?;
    result
}

/// 清空知识库
#[tauri::command]
fn kb_clear(app_handle: tauri::AppHandle) -> Result<String, String> {
    let data_dir = app_handle
        .path()
        .app_local_data_dir()
        .map_err(|e| format!("无法获取应用数据目录: {}", e))?;
    let db_path = knowledge::kb_db_path(&data_dir);
    knowledge::clear(&db_path)
}


// ============================================================
// 本地知识库 V2：语义向量检索（fastembed-rs）
// 原理：每列拼成"自我介绍"文本 → BGE 中文向量模型嵌入成向量存库；
//       查询时问题也嵌入成向量，余弦相似度 + V1 关键字打分做 RRF 融合。
// 注意：模型加载是阻塞操作（首次要下载 100MB~1.3GB），全部放后台线程。
// ============================================================

/// 向量化：为知识库所有列生成语义向量（首次需要下载模型，后台线程执行不卡 UI）
#[tauri::command]
async fn kb_vectorize(
    app_handle: tauri::AppHandle,
    model: Option<String>,
    mirror: Option<String>,
) -> Result<knowledge::KbVectorStats, String> {
    let data_dir = app_handle
        .path()
        .app_local_data_dir()
        .map_err(|e| format!("无法获取应用数据目录: {}", e))?;
    let db_path = knowledge::kb_db_path(&data_dir);
    let cache_dir = data_dir.join("knowledge").join("models");
    let model_name = model.unwrap_or_else(|| "small".into());
    let mirror = mirror.unwrap_or_default();

    let inner = tauri::async_runtime::spawn_blocking(move || -> Result<knowledge::KbVectorStats, String> {
        // 先发"正在加载模型"事件（首次要下载，可能几十秒）
        let _ = app_handle.emit(
            "kb-vector-progress",
            serde_json::json!({ "phase": "load", "done": 0, "total": 0, "message": format!("正在加载语义模型 {}（首次使用需下载，请耐心等待）...", model_name) }),
        );
        // V2.3：BGE-M3 走独立单例与向量化路径（输出 dense + sparse）
        let stats = if knowledge::is_m3_model(&model_name) {
            let mut guard = knowledge::kb_m3().lock().map_err(|e| format!("BGE-M3 模型锁失败: {}", e))?;
            if guard.is_none() {
                *guard = Some(knowledge::load_m3_model(&cache_dir, &mirror)?);
            }
            knowledge::vectorize_m3(&db_path, &model_name, guard.as_mut().unwrap(), &mut |msg, done, total| {
                let _ = app_handle.emit(
                    "kb-vector-progress",
                    serde_json::json!({ "phase": "embed", "done": done, "total": total, "message": msg }),
                );
            })?
        } else {
            // 懒加载单例模型（已加载则直接复用）
            let mut guard = knowledge::kb_model().lock().map_err(|e| format!("模型锁失败: {}", e))?;
            if guard.is_none() {
                *guard = Some(knowledge::load_embedding_model(&cache_dir, &model_name, &mirror)?);
            }
            // 生成向量（进度通过 kb-vector-progress 事件推送）
            knowledge::vectorize(&db_path, &model_name, guard.as_mut().unwrap(), &mut |msg, done, total| {
                let _ = app_handle.emit(
                    "kb-vector-progress",
                    serde_json::json!({ "phase": "embed", "done": done, "total": total, "message": msg }),
                );
            })?
        };
        let _ = app_handle.emit(
            "kb-vector-progress",
            serde_json::json!({ "phase": "done", "done": 1, "total": 1, "message": "向量化完成" }),
        );
        Ok(stats)
    })
    .await
    .map_err(|e| format!("向量化后台任务失败: {}", e))?;
    inner
}

/// 向量状态：已向量化列数 / 模型是否已加载（供前端状态卡展示）
#[tauri::command]
fn kb_model_status(app_handle: tauri::AppHandle) -> Result<knowledge::KbVectorStatus, String> {
    let data_dir = app_handle
        .path()
        .app_local_data_dir()
        .map_err(|e| format!("无法获取应用数据目录: {}", e))?;
    let db_path = knowledge::kb_db_path(&data_dir);
    let cache_dir = data_dir.join("knowledge").join("models").to_string_lossy().to_string();
    knowledge::vector_status(&db_path, &cache_dir)
}

/// 加载重排模型（交叉编码器，后台线程执行不卡 UI）。
/// 首次使用要下载模型（bge-reranker-base 约 1.1GB），进度走 kb-rerank-progress 事件。
#[tauri::command]
async fn kb_load_rerank(
    app_handle: tauri::AppHandle,
    model: Option<String>,
    mirror: Option<String>,
) -> Result<knowledge::KbRerankStatus, String> {
    let data_dir = app_handle
        .path()
        .app_local_data_dir()
        .map_err(|e| format!("无法获取应用数据目录: {}", e))?;
    let cache_dir = data_dir.join("knowledge").join("models");
    let model_name = model.unwrap_or_else(|| "base".into());
    let mirror = mirror.unwrap_or_default();
    let cache_str = cache_dir.to_string_lossy().to_string();

    let inner = tauri::async_runtime::spawn_blocking(move || -> Result<knowledge::KbRerankStatus, String> {
        let _ = app_handle.emit(
            "kb-rerank-progress",
            serde_json::json!({ "phase": "load", "done": 0, "total": 0, "message": format!("正在加载重排模型 {}（首次使用需下载 {}，请耐心等待）...", model_name, knowledge::reranker_size_hint(&model_name)) }),
        );
        // 懒加载单例（已加载则直接复用）
        let mut guard = knowledge::kb_reranker().lock().map_err(|e| format!("重排模型锁失败: {}", e))?;
        // 【V2.2 修复】之前"已加载就复用"导致切换模型（如 base → base-int8）实际无效：
        // 状态卡显示新模型名但推理还是旧模型。改为模型名不同也重载（先释放旧会话再加载）。
        let current = knowledge::kb_reranker_model_name();
        if guard.is_none() || current.as_deref() != Some(&model_name) {
            if guard.is_some() {
                *guard = None; // 先释放旧 ONNX 会话（省内存），再加载新模型
            }
            *guard = Some(knowledge::load_reranker_model(&cache_dir, &model_name, &mirror)?);
        }
        // 【踩坑】这里不能持锁再调 reranker_status()：std Mutex 不可重入，
        // 加载期间已持有 kb_reranker() 锁，再 lock 会自死锁并拖死整个 IPC。
        // 因此直接构造状态返回，不重复加锁；构造完先 drop 释放锁。
        let status = knowledge::KbRerankStatus {
            loaded: true,
            model: model_name.clone(),
            cache_dir: cache_str.clone(),
        };
        drop(guard);
        let _ = app_handle.emit(
            "kb-rerank-progress",
            serde_json::json!({ "phase": "done", "done": 1, "total": 1, "message": "重排模型加载完成" }),
        );
        Ok(status)
    })
    .await
    .map_err(|e| format!("加载重排模型后台任务失败: {}", e))?;
    inner
}

/// 重排模型状态：是否已加载 / 用的哪个模型（供前端状态卡展示）
/// 用 async：内部要锁重排模型单例，若正好有查询在精排（持锁），
/// 同步命令在主线程上等锁会拖死整个 IPC（此前踩坑）。
#[tauri::command]
async fn kb_rerank_status(app_handle: tauri::AppHandle) -> Result<knowledge::KbRerankStatus, String> {
    let data_dir = app_handle
        .path()
        .app_local_data_dir()
        .map_err(|e| format!("无法获取应用数据目录: {}", e))?;
    let cache_dir = data_dir.join("knowledge").join("models").to_string_lossy().to_string();
    Ok(knowledge::reranker_status(&cache_dir))
}

// ============================================================
// 本地知识库 V3：本地小模型智能解读（llamafile + Qwen2.5-1.5B）
// ============================================================
// 说明：用户用大白话问财务问题 → 知识库召回相关字段 → 本地小模型
//       生成财务解读。推理完全离线（llamafile 子进程监听 127.0.0.1:8081），
//       不上传任何数据。模型/引擎下载与解读都放后台线程，不卡 UI。

/// 本地模型状态：引擎与模型是否已下载 / 服务是否在跑（前端状态卡展示）
#[tauri::command]
fn llm_status(app_handle: tauri::AppHandle) -> Result<knowledge::LlmStatus, String> {
    let data_dir = app_handle
        .path()
        .app_local_data_dir()
        .map_err(|e| format!("无法获取应用数据目录: {}", e))?;
    Ok(knowledge::llm_status(&data_dir))
}

/// 下载本地引擎 + 模型（引擎约 40MB，模型约 1.1GB，支持断点续传与镜像）
#[tauri::command]
async fn llm_download(
    app_handle: tauri::AppHandle,
    mirror: Option<String>,
) -> Result<String, String> {
    let data_dir = app_handle
        .path()
        .app_local_data_dir()
        .map_err(|e| format!("无法获取应用数据目录: {}", e))?;
    let mirror = mirror.unwrap_or_default();
    // 克隆一份给后台线程用，外面的 app_handle 留给收尾事件
    let handle = app_handle.clone();
    let inner = tauri::async_runtime::spawn_blocking(move || -> Result<String, String> {
        let mut progress = |msg: &str, done: u64, total: u64| {
            let _ = handle.emit(
                "llm-progress",
                serde_json::json!({ "message": msg, "done": done, "total": total }),
            );
        };
        knowledge::download_llm(&data_dir, &mirror, &mut progress)
    })
    .await
    .map_err(|e| format!("下载后台任务失败: {}", e))?;
    let _ = app_handle.emit(
        "llm-progress",
        serde_json::json!({ "message": "", "done": 1, "total": 1 }),
    );
    inner
}

/// 智能解读：知识库召回 + 本地小模型生成财务解读
#[tauri::command]
async fn llm_interpret(
    app_handle: tauri::AppHandle,
    question: String,
    history: Option<Vec<serde_json::Value>>,
    limit: Option<usize>,
    semantic: Option<bool>,
    rerank: Option<bool>,
) -> Result<String, String> {
    let data_dir = app_handle
        .path()
        .app_local_data_dir()
        .map_err(|e| format!("无法获取应用数据目录: {}", e))?;
    let db_path = knowledge::kb_db_path(&data_dir);
    let limit = limit.unwrap_or(6);
    let use_semantic = semantic.unwrap_or(true);
    let use_rerank = rerank.unwrap_or(false);
    // 多轮追问（V3 7.6）：把前端扁平消息列表还原成 (问题, 回答) 历史轮次
    let history_pairs = knowledge::parse_history_pairs(history.unwrap_or_default());
    let inner = tauri::async_runtime::spawn_blocking(move || -> Result<String, String> {
        let mut progress = |msg: &str, done: u64, total: u64| {
            let _ = app_handle.emit(
                "llm-progress",
                serde_json::json!({ "message": msg, "done": done, "total": total }),
            );
        };
        knowledge::interpret(
            &db_path,
            &data_dir,
            &question,
            &history_pairs,
            limit,
            use_semantic,
            use_rerank,
            &mut progress,
        )
    })
    .await
    .map_err(|e| format!("解读后台任务失败: {}", e))?;
    inner
}

/// 建议模式 AI 解读：把「建议模式」精确算好的分析结果（JSON）交给本地小模型，
/// 生成"下一步怎么办"的大白话提升建议（V3 7.2）。
#[tauri::command]
async fn llm_recommendations(
    app_handle: tauri::AppHandle,
    question: String,
    result: serde_json::Value,
) -> Result<String, String> {
    let data_dir = app_handle
        .path()
        .app_local_data_dir()
        .map_err(|e| format!("无法获取应用数据目录: {}", e))?;
    let inner = tauri::async_runtime::spawn_blocking(move || -> Result<String, String> {
        let mut progress = |msg: &str, done: u64, total: u64| {
            let _ = app_handle.emit(
                "llm-progress",
                serde_json::json!({ "message": msg, "done": done, "total": total }),
            );
        };
        knowledge::interpret_recommendations(&data_dir, &question, &result.to_string(), &mut progress)
    })
    .await
    .map_err(|e| format!("建议解读后台任务失败: {}", e))?;
    inner
}

/// 导入微调模型（V4 闭环）：把训练好的 GGUF 复制进 llm 目录 → 设为激活模型 → 重启服务。
/// 大文件复制 + 模型加载放后台线程，不卡 UI；返回导入后的最新状态。
#[tauri::command]
async fn llm_import_model(
    app_handle: tauri::AppHandle,
    source: String,
) -> Result<knowledge::LlmStatus, String> {
    let data_dir = app_handle
        .path()
        .app_local_data_dir()
        .map_err(|e| format!("无法获取应用数据目录: {}", e))?;
    tauri::async_runtime::spawn_blocking(move || {
        knowledge::import_llm_model(&data_dir, std::path::Path::new(&source))
    })
    .await
    .map_err(|e| format!("导入后台任务失败: {}", e))?
}

/// 恢复默认模型：切回下载的 Qwen2.5-1.5B，并让服务重新加载（如果正在运行）
#[tauri::command]
async fn llm_reset_model(app_handle: tauri::AppHandle) -> Result<knowledge::LlmStatus, String> {
    let data_dir = app_handle
        .path()
        .app_local_data_dir()
        .map_err(|e| format!("无法获取应用数据目录: {}", e))?;
    tauri::async_runtime::spawn_blocking(move || knowledge::reset_llm_model(&data_dir))
        .await
        .map_err(|e| format!("恢复后台任务失败: {}", e))?
}

/// 记录一条用户反馈到本地语料库（V3 7.3）：AI 解读结果 → 用户点👍/👎 →
/// 问题+答案+评价 追加进 AppData/knowledge/feedback/feedback.jsonl，供 V4 微调。
/// rating：1=满意（👍），0=不满意（👎）。
#[tauri::command]
fn feedback_log(
    app_handle: tauri::AppHandle,
    source: String,
    question: String,
    answer: String,
    rating: u8,
    history: Option<Vec<serde_json::Value>>,
) -> Result<String, String> {
    let data_dir = app_handle
        .path()
        .app_local_data_dir()
        .map_err(|e| format!("无法获取应用数据目录: {}", e))?;
    // 多轮追问（V3 7.6）：带上历史轮次，供 sharegpt 多轮微调导出
    let history_pairs = knowledge::parse_history_pairs(history.unwrap_or_default());
    knowledge::log_feedback(&data_dir, &source, &question, &answer, rating, &history_pairs)
}

/// 反馈语料统计（前端状态展示用）：已收集条数 + 文件大小
#[tauri::command]
fn feedback_stats(app_handle: tauri::AppHandle) -> Result<knowledge::FeedbackStats, String> {
    let data_dir = app_handle
        .path()
        .app_local_data_dir()
        .map_err(|e| format!("无法获取应用数据目录: {}", e))?;
    knowledge::feedback_stats(&data_dir)
}

/// 导出 SFT 微调语料（alpaca 格式，V3 7.4）：把 feedback.jsonl 中 rating=1 的
/// 满意反馈转成 LLaMA-Factory 可用的 [{instruction, input, output}] JSON，
/// 写到用户选择的目录（文件名带时间戳）。量大时走 spawn_blocking 不卡 UI。
#[tauri::command]
async fn feedback_export_alpaca(
    app_handle: tauri::AppHandle,
    out_dir: String,
) -> Result<String, String> {
    let data_dir = app_handle
        .path()
        .app_local_data_dir()
        .map_err(|e| format!("无法获取应用数据目录: {}", e))?;
    let out_dir = std::path::PathBuf::from(out_dir);
    let inner = tauri::async_runtime::spawn_blocking(move || -> Result<String, String> {
        knowledge::feedback_export_alpaca(&data_dir, &out_dir)
    })
    .await
    .map_err(|e| format!("语料导出后台任务失败: {}", e))?;
    inner
}

/// 导出多轮对话微调语料（sharegpt 格式，V3 7.6）：把 rating=1 的满意反馈
/// 连同历史轮次（conversation 字段）转成 LLaMA-Factory sharegpt 格式 JSON。
#[tauri::command]
async fn feedback_export_sharegpt(
    app_handle: tauri::AppHandle,
    out_dir: String,
) -> Result<String, String> {
    let data_dir = app_handle
        .path()
        .app_local_data_dir()
        .map_err(|e| format!("无法获取应用数据目录: {}", e))?;
    let out_dir = std::path::PathBuf::from(out_dir);
    let inner = tauri::async_runtime::spawn_blocking(move || -> Result<String, String> {
        knowledge::feedback_export_sharegpt(&data_dir, &out_dir)
    })
    .await
    .map_err(|e| format!("语料导出后台任务失败: {}", e))?;
    inner
}

/// 导出 DPO 偏好对（V3 7.4）：同一问题同时有👍/👎答案时组成
/// {instruction, input, chosen, rejected}，供 LLaMA-Factory 做偏好对齐训练。
#[tauri::command]
async fn feedback_export_dpo(
    app_handle: tauri::AppHandle,
    out_dir: String,
) -> Result<String, String> {
    let data_dir = app_handle
        .path()
        .app_local_data_dir()
        .map_err(|e| format!("无法获取应用数据目录: {}", e))?;
    let out_dir = std::path::PathBuf::from(out_dir);
    let inner = tauri::async_runtime::spawn_blocking(move || -> Result<String, String> {
        knowledge::feedback_export_dpo(&data_dir, &out_dir)
    })
    .await
    .map_err(|e| format!("语料导出后台任务失败: {}", e))?;
    inner
}

// ============================================================
// 多窗口：标签页拖出成新窗口 / 塞回主窗口
// ============================================================
// 说明：把某个标签"拖出"主窗口时，前端把该标签的序列化状态
// （表单 + 结果 HTML）连同新窗口位置尺寸一起发过来；这里先把
// 数据存进注册表，再创建新窗口。新窗口加载同一个前端页面，
// 启动后用 label 认领（claim）自己的数据，恢复成标签页。

/// 等待认领的分离标签数据：窗口 label -> 前端传来的序列化标签状态
struct DetachedTabStore(Mutex<HashMap<String, serde_json::Value>>);

/// 创建分离窗口：存入标签数据并弹出新窗口
///
/// 【为什么用 async + 后台 spawn 建窗】
/// 同步命令在 IPC/UI 线程执行；WebviewWindowBuilder::build() 创建 WebView2
/// 窗口需要消息循环配合，在 IPC 线程上会卡住（窗口能显示但命令不返回，
/// 前端 await 永远挂起 → 主窗口"卡成空白"）。改成 async 命令后在 tauri 的
/// 异步 runtime（非 UI 线程）执行，先存数据、立即返回 Ok 给前端，
/// 窗口在后台线程创建，彻底避免阻塞。
#[tauri::command]
async fn create_detached_window(
    app: tauri::AppHandle,
    store: State<'_, DetachedTabStore>,
    label: String,
    x: f64,
    y: f64,
    width: f64,
    height: f64,
    payload: serde_json::Value,
) -> Result<(), String> {
    // 1. 先存数据：新窗口启动后按 label 取回（必须在 spawn 前同步完成，
    //    否则新窗口可能先 claim 而拿不到数据、把自己关掉）
    store.0.lock().map_err(|e| e.to_string())?
        .insert(label.clone(), payload);
    // 2. 后台线程创建新窗口：加载同一前端页面，位置大小与主窗口错开
    tauri::async_runtime::spawn(async move {
        let result = WebviewWindowBuilder::new(&app, &label, WebviewUrl::App("index.html".into()))
            .title("Flash Searcher - 分离标签")
            .position(x, y)
            .inner_size(width, height)
            .resizable(true)
            .devtools(true)   // 强制开启 DevTools，方便排查分离窗口问题
            .build();
        match result {
            Ok(win) => eprintln!("[分离窗口] 已创建 label={label} 位置=({x},{y}) 尺寸=({width}x{height})"),
            Err(e) => eprintln!("[分离窗口] 创建失败 label={label}: {e}"),
        }
    });
    Ok(())
}

/// 新窗口启动后调用：按 label 认领自己的标签数据（取走即删，避免重复）
#[tauri::command]
fn claim_detached_payload(
    store: State<'_, DetachedTabStore>,
    label: String,
) -> Result<Option<serde_json::Value>, String> {
    let mut map = store.0.lock().map_err(|e| e.to_string())?;
    let hit = map.contains_key(&label);
    eprintln!("[分离窗口] claim label={label} 命中={hit} 剩余={}", map.len() - usize::from(hit));
    Ok(map.remove(&label))
}
#[cfg_attr(mobile, tauri::mobile_entry_point)]
pub fn run() {
    tauri::Builder::default()
        // 注册插件：系统对话框（浏览文件夹时使用）
        .plugin(tauri_plugin_dialog::init())
        // 托管分离窗口注册表（前端创建/认领分离标签数据时读写）
        .setup(|app| {
            app.manage(DetachedTabStore(Mutex::new(HashMap::new())));
            Ok(())
        })
        // 注册命令：把 search_files 函数暴露给前端
        .invoke_handler(tauri::generate_handler![search_files, search_excel, export_excel, export_word, export_count, export_presence, export_aggregate, export_results_to_excel, batch_search_excel, build_search_index, check_index_status, clear_search_index, clear_all_indexes, analyze_category_stats, analyze_trend, analyze_correlation, analyze_correlation_target, analyze_recommendations, kb_learn, kb_status, kb_query, kb_clear, kb_vectorize, kb_model_status, kb_load_rerank, kb_rerank_status, llm_status, llm_download, llm_interpret, llm_recommendations, llm_import_model, llm_reset_model, feedback_log, feedback_stats, feedback_export_alpaca, feedback_export_dpo, feedback_export_sharegpt, create_detached_window, claim_detached_payload])
        // 加载配置并运行；用 build+run 回调的方式挂"退出清理"钩子
        .build(tauri::generate_context!())
        // 如果出错，直接崩溃并显示错误信息
        .expect("启动程序时出错")
        .run(|_app, event| {
            // 应用退出时关闭本地模型服务子进程，避免后台残留占用内存/端口
            if let tauri::RunEvent::Exit = event {
                knowledge::shutdown_llm();
            }
        });
}

#[cfg(test)]
mod tests {
    use super::*;

    /// 同一目录的不同写法（盘符大小写 / 正反斜杠 / 结尾分隔符 / 相对路径）
    /// 必须归一化成同一个字符串，从而命中同一个索引库。
    #[test]
    fn test_normalize_root_dir_same_dir_different_spelling() {
        let dir = std::env::temp_dir().join("fs_index_norm_test");
        std::fs::create_dir_all(&dir).unwrap();
        let raw = dir.to_string_lossy().to_string();

        let mut variants = vec![raw.clone()];
        #[cfg(windows)]
        {
            let lower_drive = raw
                .chars()
                .enumerate()
                .map(|(i, c)| if i == 0 { c.to_ascii_lowercase() } else { c })
                .collect::<String>();
            variants.push(lower_drive);
            variants.push(raw.replace('\\', "/"));          // D:/数据
            variants.push(format!("{}\\", raw));            // 结尾反斜杠
            variants.push(format!("{}/", raw));             // 结尾正斜杠
        }

        let normalized: std::collections::HashSet<String> =
            variants.iter().map(|v| normalize_root_dir(v)).collect();
        assert_eq!(normalized.len(), 1, "不同写法应归一化一致: {:?}", variants);

        std::fs::remove_dir_all(&dir).ok();
    }

    /// 空串与空白串归一化为空
    #[test]
    fn test_normalize_root_dir_empty() {
        assert_eq!(normalize_root_dir(""), "");
        assert_eq!(normalize_root_dir("   "), "");
    }

    /// 指定"单个文件"搜索时，索引库钥匙用其父目录：
    /// 单文件搜索与整目录搜索命中同一个索引库，避免重复建索引。
    #[test]
    fn test_index_key_file_uses_parent_dir() {
        let dir = std::env::temp_dir().join("fs_index_key_test");
        std::fs::create_dir_all(&dir).unwrap();
        let file = dir.join("a.xlsx");
        std::fs::write(&file, b"x").unwrap();

        let dir_key = normalize_index_key_dirs(&[dir.to_string_lossy().to_string()]);
        let file_key = normalize_index_key_dirs(&[file.to_string_lossy().to_string()]);
        assert_eq!(dir_key, file_key, "文件根目录应与父目录命中同一索引库");

        std::fs::remove_dir_all(&dir).ok();
    }
}
