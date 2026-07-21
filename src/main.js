// ============================================================
// 文件关键字检索工具 - 前端交互逻辑
// ============================================================
// 这个文件是"中间人"，负责：
// 1. 收集用户在界面上的输入
// 2. 调用 Rust 后端的搜索函数
// 3. 把结果显示在界面上
// 4. 实时更新搜索进度
// ============================================================

// --- 从 Tauri 引入工具函数 ---
// invoke: 调用 Rust 后端命令（就是 lib.rs 里用 #[tauri::command] 标记的函数）
// listen: 监听 Rust 后端发来的事件（比如搜索进度）
//
// 因为我们是纯静态 HTML 项目（没有 Vite 等构建工具），
// 不能用 npm 的 import 语法（@tauri-apps/api/core 这种）。
// 所以在 tauri.conf.json 里开启了 withGlobalTauri: true，
// Tauri 会把所有 API 挂载到 window.__TAURI__ 上，直接用就行。
const { invoke } = window.__TAURI__.core;
const { listen } = window.__TAURI__.event;

// ============================================================
// 第一部分：获取页面上的所有元素
// ============================================================
// document.getElementById() 通过 HTML 标签的 id 获取对应的 DOM 元素
// 这样 JS 就能读取用户输入、修改显示内容

const inputKeyword = document.getElementById('input-keyword');  // 关键字输入框
const inputRoot = document.getElementById('input-root');        // 目录路径输入框
const inputExt = document.getElementById('input-ext');          // 扩展名过滤输入框
const inputMaxSize = document.getElementById('input-max-size'); // 最大文件大小
const inputMaxDepth = document.getElementById('input-max-depth'); // 搜索深度选择
const chkRegex = document.getElementById('chk-regex');          // 正则复选框
const chkCase = document.getElementById('chk-case');            // 区分大小写复选框
const btnSearch = document.getElementById('btn-search');        // 搜索按钮
const btnStop = document.getElementById('btn-stop');            // 停止按钮
const btnBrowse = document.getElementById('btn-browse');        // 浏览按钮
const resultsList = document.getElementById('results-list');    // 结果列表容器
const statusText = document.getElementById('status-text');      // 状态文字
const statusStats = document.getElementById('status-stats');    // 状态统计
const footerInfo = document.getElementById('footer-info');      // 底部信息

// ============================================================
// 第二部分：程序状态
// ============================================================

// 是否正在搜索中（防止重复点击搜索按钮）
let isSearching = false;

// 用于取消搜索的控制器（目前还没用，后续可以扩展）
let abortController = null;

// ============================================================
// 第三部分：工具函数
// ============================================================

/// 把字节数转成人类可读的格式
/// 比如：1024 → "1.0 KB"，1048576 → "1.0 MB"
function formatFileSize(bytes) {
  if (bytes < 1024) return `${bytes} B`;                     // 不足 1KB，显示字节
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;  // 显示 KB
  return `${(bytes / (1024 * 1024)).toFixed(1)} MB`;         // 显示 MB
}

/// 把 Unix 时间戳转成可读的日期时间字符串
/// 比如：1690123456 → "2023/7/23 14:30:56"
function formatTime(ts) {
  const d = new Date(ts * 1000);  // JS 时间戳是毫秒，要乘以 1000
  return d.toLocaleDateString('zh-CN') + ' ' + d.toLocaleTimeString('zh-CN');
}

/// 转义 HTML 特殊字符，防止 XSS 攻击
/// 比如用户搜了 "<script>"，如果不转义，浏览器会把它当成代码执行
/// 这个函数会把 < 变成 &lt;，> 变成 &gt;，这样浏览器就安全显示了
function escapeHtml(text) {
  const div = document.createElement('div');
  div.textContent = text;  // 利用 DOM 的自动转义能力
  return div.innerHTML;     // 取出转义后的 HTML 字符串
}

/// 高亮搜索结果中的关键字
/// 在匹配的文字外面包一层 <mark> 标签，CSS 会把它标成黄色
///
/// 参数：
///   text - 原始文本（如 "今天天气很好"）
///   keyword - 关键字（如 "天气"）
///   useRegex - 是否用正则模式
///
/// 返回：
///   带 <mark> 标签的 HTML（如 "今天<mark>天气</mark>很好"）
function highlightKeyword(text, keyword, useRegex) {
  // 先转义 HTML，防止 <script> 之类的注入
  let escaped = escapeHtml(text);
  if (!keyword) return escaped;

  try {
    let pattern;
    if (useRegex) {
      // 正则模式：直接把用户输入当正则用
      pattern = new RegExp(`(${keyword})`, 'gi');
    } else {
      // 普通模式：先把关键字中的特殊字符转义，再当普通文本匹配
      pattern = new RegExp(`(${escapeRegExp(keyword)})`, 'gi');
    }
    // 用 <mark> 标签包裹匹配的部分
    // 比如 "abc<mark>关键字</mark>def"
    return escaped.replace(pattern, '<mark>$1</mark>');
  } catch {
    // 正则表达式无效时，返回原文
    return escaped;
  }
}

/// 转义正则表达式中的特殊字符
/// 比如用户搜 "hello.world"，. 在正则里是"匹配任意字符"
/// 我们要把它转成 "hello\\.world"，让它匹配字面意义上的点号
function escapeRegExp(string) {
  // [] 里的字符都是正则特殊符号，前面加 \ 就变成普通字符了
  return string.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

// ============================================================
// 第四部分：渲染搜索结果
// ============================================================

/// 把 Rust 返回的结果数组渲染到页面上
///
/// 参数：
///   results - Rust 返回的 SearchResult 数组
///   keyword - 搜索关键字（用于高亮）
///   useRegex - 是否正则模式
function renderResults(results, keyword, useRegex) {
  // 清空结果列表
  resultsList.innerHTML = '';

  // 没有结果时显示提示
  if (results.length === 0) {
    resultsList.innerHTML = '<div class="placeholder">没有找到匹配的结果</div>';
    return;
  }

  // 遍历每条结果，创建对应的 HTML 元素
  for (const result of results) {
    // 创建一个 div 元素代表一条结果
    const item = document.createElement('div');
    item.className = 'result-item';

    // 对匹配内容进行高亮处理
    const highlighted = highlightKeyword(result.line_content, keyword, useRegex);

    // 填充内容
    // 四个列对应 CSS 中的 .col-path、.col-line、.col-content、.col-size
    // title 属性鼠标悬停时显示完整路径
    item.innerHTML = `
      <span class="col-path" title="${escapeHtml(result.path)}">
        ${escapeHtml(result.path)}
      </span>
      <span class="col-line">${result.line_number}</span>
      <span class="col-content">${highlighted}</span>
      <span class="col-size">${formatFileSize(result.file_size)}</span>
    `;

    // 双击结果项时在状态栏显示文件位置
    // （以后可以改成用系统默认程序打开文件）
    item.addEventListener('dblclick', () => {
      statusText.textContent = `📂 ${result.path}:${result.line_number}`;
    });

    // 把这条结果添加到列表中
    resultsList.appendChild(item);
  }
}

// ============================================================
// 第五部分：搜索逻辑（核心！）
// ============================================================

/// 开始搜索
/// 1. 验证输入
/// 2. 收集配置
/// 3. 调用 Rust 的 search_files 函数
/// 4. 显示结果
async function startSearch() {
  // 如果正在搜索，忽略重复点击
  if (isSearching) return;

  // ---- 验证输入 ----
  const keyword = inputKeyword.value.trim();
  if (!keyword) {
    statusText.textContent = '⚠️ 请输入搜索关键字';
    return;
  }

  const rootDir = inputRoot.value.trim();
  if (!rootDir) {
    statusText.textContent = '⚠️ 请选择搜索目录';
    return;
  }

  // ---- 进入搜索状态 ----
  isSearching = true;
  btnSearch.disabled = true;   // 禁用搜索按钮
  btnStop.disabled = false;    // 启用停止按钮
  statusText.textContent = '🔎 搜索中...';
  statusStats.textContent = '';
  resultsList.innerHTML = '<div class="placeholder">搜索中，请稍候...</div>';

  // ---- 收集配置 ----
  // 这个对象的结构和 Rust 的 SearchConfig 结构体一一对应
  // Tauri 会自动把 JS 对象转成 Rust 结构体
  const config = {
    keyword: keyword,
    root_dir: rootDir,
    use_regex: chkRegex.checked,       // 布尔值，复选框是否勾选
    case_sensitive: chkCase.checked,
    file_extensions: inputExt.value.trim(),  // "txt,rs,md" 或空字符串
    max_file_size_mb: parseInt(inputMaxSize.value) || 10,  // 转成数字
    max_results: 5000,                 // 最多返回 5000 条结果
    max_depth: parseInt(inputMaxDepth.value) || 0,
  };

  try {
    // ---- 调用 Rust 后端！ ----
    // invoke() 是 Tauri 提供的关键函数
    // 第一个参数：命令名称（对应 lib.rs 中 search_files 函数名）
    // 第二个参数：传给 Rust 的参数（Tauri 自动转成 JSON）
    //
    // 这行代码会：
    // 1. JS 把 config 转成 JSON
    // 2. Tauri IPC 把 JSON 传给 Rust 进程
    // 3. Rust 反序列化成 SearchConfig 结构体
    // 4. 执行搜索函数
    // 5. 结果序列化成 JSON 返回
    // 6. JS 收到结果数组
    const results = await invoke('search_files', { config });

    // ---- 显示结果 ----
    renderResults(results, keyword, config.use_regex);
    statusText.textContent = `✅ 搜索完成`;
    statusStats.textContent = `共找到 ${results.length} 条匹配`;
  } catch (error) {
    // ---- 处理错误 ----
    // Rust 返回的 Err 会在这里变成 JavaScript 异常
    statusText.textContent = `❌ 搜索出错: ${error}`;
    resultsList.innerHTML = `<div class="placeholder">❌ ${escapeHtml(String(error))}</div>`;
  } finally {
    // ---- 恢复界面状态 ----
    isSearching = false;
    btnSearch.disabled = false;
    btnStop.disabled = true;
  }
}

// ============================================================
// 第六部分：事件绑定
// ============================================================
// 把用户的操作（点击、按键）和对应的处理函数连接起来

// 点击"搜索"按钮 → 开始搜索
btnSearch.addEventListener('click', startSearch);

// 在关键字输入框里按回车 → 开始搜索
inputKeyword.addEventListener('keydown', (e) => {
  if (e.key === 'Enter') startSearch();
});

// 点击"停止"按钮 → 停止搜索（目前只是 UI 反馈）
btnStop.addEventListener('click', () => {
  if (abortController) {
    abortController.abort();
  }
  isSearching = false;
  btnSearch.disabled = false;
  btnStop.disabled = true;
  statusText.textContent = '⏹ 已停止';
});

// 点击"浏览"按钮 → 打开系统目录选择器
btnBrowse.addEventListener('click', async () => {
  // 先改状态，确认点击事件触发了
  statusText.textContent = '📂 正在打开文件选择器...';

  try {
    // 直接调用 dialog 插件的 open 命令
    // dialog 插件的 open() 本质就是 invoke('plugin:dialog|open', { options })
    // directory: true 表示选择文件夹，multiple: false 表示只能选一个
    const selected = await invoke('plugin:dialog|open', {
      options: {
        directory: true,
        multiple: false,
        title: '选择搜索目录'
      }
    });
    if (selected) {
      inputRoot.value = selected;
      statusText.textContent = '就绪';
    } else {
      statusText.textContent = '已取消选择';
    }
  } catch (e) {
    console.error('浏览按钮出错:', e);
    statusText.textContent = '❌ 错误: ' + (e?.message || e);
  }
});

// ============================================================
// 第七部分：监听 Rust 后端事件
// ============================================================

/// 设置事件监听器
/// listen() 函数监听 Rust 端用 app_handle.emit() 发送的事件
async function setupListeners() {
  // 监听"搜索进度"事件
  // Rust 每搜一个文件就会发一次
  await listen('search-progress', (event) => {
    const progress = event.payload;  // 就是 Rust 的 SearchProgress 结构体
    // 更新状态栏：显示已搜文件数和当前文件名
    statusText.textContent = `🔎 已扫描 ${progress.files_searched} 个文件...`;
    statusStats.textContent = progress.current_file;  // 显示正在搜的文件名
  });

  // 监听"搜索完成"事件（用于统计，目前只是打个日志）
  await listen('search-complete', (event) => {
    const stats = event.payload;  // Rust 的 SearchStats 结构体
    console.log(
      `搜索完成: ${stats.files_searched} 个文件, ` +
      `${stats.matches_found} 条匹配, ${stats.elapsed_ms}ms`
    );
  });
}

// 启动监听器
setupListeners();

// ============================================================
// 第八部分：启动提示
// ============================================================

statusText.textContent = '就绪 - 输入关键字开始搜索';
console.log('File Searcher v0.1.0 已加载');
