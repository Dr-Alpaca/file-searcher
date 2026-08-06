// ============================================================
// 文件关键字检索工具 - 前端交互逻辑
// ============================================================

const { invoke } = window.__TAURI__.core;
const { listen } = window.__TAURI__.event;

// ============================================================
// 第一部分：DOM 元素
// ============================================================

// --- 文本搜索 ---
const inputKeyword = document.getElementById('input-keyword');
const inputRoot = document.getElementById('input-root');
const inputExt = document.getElementById('input-ext');
const inputMaxSize = document.getElementById('input-max-size');
const inputMaxDepth = document.getElementById('input-max-depth');
const chkRegex = document.getElementById('chk-regex');
const chkCase = document.getElementById('chk-case');
const btnSearch = document.getElementById('btn-search');
const btnBrowse = document.getElementById('btn-browse');

// --- Excel 搜索 ---
const inputExcelKeywords = document.getElementById('input-excel-keywords');
const inputExcelRoot = document.getElementById('input-excel-root');
const excelDirList = document.getElementById('excel-dir-list');
const btnAddExcelDir = document.getElementById('btn-add-excel-dir');
const btnClearIndex = document.getElementById('btn-clear-index');
const inputAssocCols = document.getElementById('input-assoc-cols');
const chkAssociative = document.getElementById('chk-associative');
const chkExcelCase = document.getElementById('chk-excel-case');
const btnExcelSearch = document.getElementById('btn-excel-search');
const btnExcelBrowse = document.getElementById('btn-excel-browse');
const inputSearchCols = document.getElementById('input-search-cols');
const inputSearchSheets = document.getElementById('input-search-sheets');
const inputSearchDepth = document.getElementById('input-search-depth');
const chkEnableCount = document.getElementById('chk-enable-count');
const chkEnablePresence = document.getElementById('chk-enable-presence');
const chkEnableAggregate = document.getElementById('chk-enable-aggregate');
const inputSumFields = document.getElementById('input-sum-fields');
const inputDistinctFields = document.getElementById('input-distinct-fields');
const inputTotalFields = document.getElementById('input-total-fields');
const selSummaryMode = document.getElementById('sel-summary-mode');

// --- 模式切换 ---
const tabGuide = document.getElementById('tab-guide');
const tabAdvanced = document.getElementById('tab-advanced');
const tabText = document.getElementById('tab-text');
const tabAnalyze = document.getElementById('tab-analyze');
const guidePanel = document.getElementById('guide-panel');
const panelExcel = document.getElementById('search-panel-excel');
const panelText = document.getElementById('search-panel-text');
const panelAnalyze = document.getElementById('analyze-panel');

// --- 批量搜索 ---
const inputSourceFile = document.getElementById('input-source-file');
const inputSourceSheet = document.getElementById('input-source-sheet');
const inputCellRange = document.getElementById('input-cell-range');
const inputLinkSourceCol = document.getElementById('input-link-source-col');
const inputLinkTargetCol = document.getElementById('input-link-target-col');
const inputLinkThreshold = document.getElementById('input-link-threshold');
const btnSourceBrowse = document.getElementById('btn-source-browse');
const btnBatchSearch = document.getElementById('btn-batch-search');

// --- 通用 ---
const resultsList = document.getElementById('results-list');
const excelResultsList = document.getElementById('excel-results-list');
const statusText = document.getElementById('status-text');
const statusStats = document.getElementById('status-stats');
const footerInfo = document.getElementById('footer-info');

// ============================================================
// 第二部分：程序状态
// ============================================================

let isSearching = false;
let currentMode = 'excel'; // 'excel' | 'text'
let lastExcelResults = null; // 缓存上次搜索结果，用于导出

// ============================================================
// 第三部分：工具函数
// ============================================================

function formatFileSize(bytes) {
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(1)} MB`;
}

function escapeHtml(text) {
  const div = document.createElement('div');
  div.textContent = text;
  return div.innerHTML;
}

function highlightKeyword(text, keyword, useRegex) {
  let escaped = escapeHtml(text);
  if (!keyword) return escaped;
  try {
    let pattern;
    if (useRegex) {
      pattern = new RegExp(`(${keyword})`, 'gi');
    } else {
      pattern = new RegExp(`(${escapeRegExp(keyword)})`, 'gi');
    }
    return escaped.replace(pattern, '<mark>$1</mark>');
  } catch {
    return escaped;
  }
}

function escapeRegExp(string) {
  return string.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

// ============================================================
// 多目录管理
// ============================================================

/** 获取所有已添加的目录列表 */
function getExcelDirs() {
  const inputs = excelDirList.querySelectorAll('.dir-input input[type="text"]');
  const dirs = [];
  for (const inp of inputs) {
    const val = inp.value.trim();
    if (val) dirs.push(val);
  }
  return dirs;
}

/** 添加一个目录输入行 */
function addExcelDirInput(value = '') {
  const row = document.createElement('div');
  row.className = 'dir-input';
  row.innerHTML = `
    <input type="text" placeholder="选择或输入目录路径..." value="${escapeHtml(value)}" />
    <button class="btn btn-small dir-browse-btn">📁 浏览</button>
    <button class="dir-remove-btn">✕</button>
  `;
  // 浏览按钮
  row.querySelector('.dir-browse-btn').addEventListener('click', async () => {
    try {
      const selected = await invoke('plugin:dialog|open', {
        options: { directory: true, multiple: false, title: '选择搜索目录' }
      });
      if (selected) {
        row.querySelector('input').value = selected;
      }
    } catch (e) {
      statusText.textContent = '❌ 错误: ' + (e?.message || e);
    }
  });
  // 删除按钮
  row.querySelector('.dir-remove-btn').addEventListener('click', () => {
    row.remove();
  });
  excelDirList.appendChild(row);
}

btnAddExcelDir.addEventListener('click', () => addExcelDirInput());

// 清空所有索引（释放 AppData 磁盘空间）
btnClearIndex.addEventListener('click', async () => {
  if (!confirm('确定清空所有搜索索引吗？\n\n这会删除 AppData 中的全部索引库，下次搜索将重新构建。\n不影响你的 Excel 文件。')) return;
  try {
    btnClearIndex.disabled = true;
    statusText.textContent = '🗑 正在清空索引...';
    const result = await invoke('clear_all_indexes');
    statusText.textContent = '✅ ' + result;
  } catch (e) {
    statusText.textContent = `❌ 清空失败: ${e}`;
  } finally {
    btnClearIndex.disabled = false;
  }
});

// ============================================================
// 第四部分：模式切换
// ============================================================

tabGuide.addEventListener('click', () => {
  currentMode = 'excel';
  tabGuide.classList.add('active');
  tabAdvanced.classList.remove('active');
  tabText.classList.remove('active');
  guidePanel.style.display = 'block';
  panelExcel.style.display = 'none';
  panelText.style.display = 'none';
  panelAnalyze.style.display = 'none';

  document.getElementById('results-panel').dataset.mode = 'excel';
  statusText.textContent = '引导模式 - 按步骤完成搜索';
  statusStats.textContent = '';
  // 若已有搜索结果，停在结果步骤（结果不消失）
  if (guide.answers._results && guide.answers._results.data) {
    guide.step = guide.steps.length - 1; // results 步骤
  }
  renderGuide();
  updateGuideNav();
});

tabAdvanced.addEventListener('click', () => {
  currentMode = 'excel';
  tabAdvanced.classList.add('active');
  tabGuide.classList.remove('active');
  tabText.classList.remove('active');
  guidePanel.style.display = 'none';
  panelExcel.style.display = 'block';
  panelText.style.display = 'none';
  panelAnalyze.style.display = 'none';

  document.getElementById('results-panel').dataset.mode = 'excel';
  statusText.textContent = '就绪 - 输入关键字搜索 Excel';
  statusStats.textContent = '';
});

tabText.addEventListener('click', () => {
  currentMode = 'text';
  tabText.classList.add('active');
  tabGuide.classList.remove('active');
  tabAdvanced.classList.remove('active');
  guidePanel.style.display = 'none';
  panelExcel.style.display = 'none';
  panelText.style.display = 'block';
  panelAnalyze.style.display = 'none';

  document.getElementById('results-panel').dataset.mode = 'text';
  statusText.textContent = '就绪 - 输入关键字开始搜索';
  statusStats.textContent = '';
});
tabAnalyze.addEventListener('click', () => {
  currentMode = 'analyze';
  tabAnalyze.classList.add('active');
  tabGuide.classList.remove('active');
  tabAdvanced.classList.remove('active');
  tabText.classList.remove('active');
  guidePanel.style.display = 'none';
  panelExcel.style.display = 'none';
  panelText.style.display = 'none';
  panelAnalyze.style.display = 'block';
  document.getElementById('results-panel').dataset.mode = 'excel';
  statusText.textContent = '分析模式 - 快速分类统计 / 双目录对比 / 相关性分析';
  statusStats.textContent = '';
});

// ============================================================
// 分析模式（医院财务）：浏览按钮 + 三个工具
// ============================================================

// 目录浏览按钮（面板内所有 .ana-browse-dir）
document.querySelectorAll('.ana-browse-dir').forEach(btn => {
  btn.addEventListener('click', async () => {
    const input = btn.closest('.dir-input').querySelector('input');
    const selected = await invoke('plugin:dialog|open', {
      options: { directory: true, multiple: false, title: '选择目录（如需单文件可直接在输入框填写路径）' }
    });
    if (selected) input.value = selected;
  });
});

// ---------- 工具1: 快速分类统计 ----------
document.getElementById('btn-ana-category').addEventListener('click', runAnalyzeCategory);

async function runAnalyzeCategory() {
  const root = document.getElementById('ana-cat-dir').value.trim();
  const field = document.getElementById('ana-cat-field').value.trim();
  if (!root) { statusText.textContent = '⚠️ 请填写数据目录/文件'; return; }
  if (!field) { statusText.textContent = '⚠️ 请填写分类字段'; return; }
  const config = {
    root_dirs: [root],
    search_depth: parseInt(document.getElementById('ana-cat-depth').value, 10) || 0,
    filter_field: document.getElementById('ana-cat-filter-field').value.trim(),
    filter_value: document.getElementById('ana-cat-filter-value').value.trim(),
    category_field: field,
    sum_fields: document.getElementById('ana-cat-sum').value.trim().split(/[,，;；]/).map(s => s.trim()).filter(Boolean),
  };
  const box = document.getElementById('ana-category-result');
  box.innerHTML = '<div class="placeholder">⏳ 正在统计（首次使用该目录会自动建索引，之后很快）...</div>';
  statusText.textContent = '🧮 正在分类统计...';
  try {
    const data = await invoke('analyze_category_stats', { config });
    renderCategoryStats(box, data);
    statusText.textContent = '✅ 分类统计完成（' + data.stats.length + ' 类）';
  } catch (e) {
    box.innerHTML = '<div style="color:#dc2626;">❌ ' + escapeHtml(String(e)) + '</div>';
    statusText.textContent = '❌ 分类统计失败';
  }
}

function renderCategoryStats(box, data) {
  const sumFields = [];
  for (const st of data.stats) {
    for (const s of st.sums) {
      if (!sumFields.includes(s.field)) sumFields.push(s.field);
    }
  }
  let html = '<div class="ana-note">筛选：' + escapeHtml(data.filter_desc) + ' ｜ 分类字段：' + escapeHtml(data.category_field) + ' ｜ 总行数：' + data.total_rows + '</div>';
  html += '<table class="excel-table"><thead><tr><th>分类</th><th>行数</th><th>占比</th>';
  sumFields.forEach(f => { html += '<th>' + escapeHtml(f) + ' 求和</th>'; });
  html += '</tr></thead><tbody>';
  for (const st of data.stats) {
    html += '<tr><td>' + escapeHtml(st.category) + '</td><td style="font-weight:bold">' + st.row_count + '</td><td>' + st.percent.toFixed(1) + '%</td>';
    sumFields.forEach(f => {
      const item = st.sums.find(x => x.field === f);
      html += '<td>' + (item ? item.sum.toFixed(2) + '（' + item.value_count + ' 个数值）' : '—') + '</td>';
    });
    html += '</tr>';
  }
  html += '</tbody></table>';
  box.innerHTML = html;
}

// ---------- 工具2: 双目录/文件对比 ----------
document.getElementById('btn-ana-compare').addEventListener('click', runAnalyzeCompare);

async function runAnalyzeCompare() {
  const a = document.getElementById('ana-cmp-a').value.trim();
  const b = document.getElementById('ana-cmp-b').value.trim();
  if (!a || !b) { statusText.textContent = '⚠️ 请填写目录 A 和目录 B'; return; }
  const config = {
    dir_a: a,
    dir_b: b,
    search_depth: parseInt(document.getElementById('ana-cmp-depth').value, 10) || 0,
  };
  const box = document.getElementById('ana-compare-result');
  box.innerHTML = '<div class="placeholder">⏳ 正在对比（首次会对两边建索引，可能较慢）...</div>';
  statusText.textContent = '🔀 正在对比...';
  try {
    const data = await invoke('analyze_compare_dirs', { config });
    renderCompareResult(box, data);
    statusText.textContent = '✅ 对比完成';
  } catch (e) {
    box.innerHTML = '<div style="color:#dc2626;">❌ ' + escapeHtml(String(e)) + '</div>';
    statusText.textContent = '❌ 对比失败';
  }
}

function renderCompareResult(box, data) {
  let html = '<div class="ana-note">A：' + escapeHtml(data.dir_a) + ' ｜ B：' + escapeHtml(data.dir_b) + '</div>';
  html += '<div class="ana-note">仅 A 有 ' + data.files_only_a.length + ' 个文件 ｜ 仅 B 有 ' + data.files_only_b.length + ' 个文件 ｜ 两边同名 ' + data.common_files.length + ' 个文件</div>';
  if (data.files_only_a.length > 0) {
    html += '<div style="margin-top:8px;font-weight:600;">📁 仅 A 有的文件</div>';
    html += '<table class="excel-table"><thead><tr><th>文件名</th><th>行数</th></tr></thead><tbody>';
    for (const f of data.files_only_a) html += '<tr><td>' + escapeHtml(f.file_name) + '</td><td>' + f.row_count + '</td></tr>';
    html += '</tbody></table>';
  }
  if (data.files_only_b.length > 0) {
    html += '<div style="margin-top:8px;font-weight:600;">📁 仅 B 有的文件</div>';
    html += '<table class="excel-table"><thead><tr><th>文件名</th><th>行数</th></tr></thead><tbody>';
    for (const f of data.files_only_b) html += '<tr><td>' + escapeHtml(f.file_name) + '</td><td>' + f.row_count + '</td></tr>';
    html += '</tbody></table>';
  }
  if (data.common_files.length > 0) {
    html += '<div style="margin-top:8px;font-weight:600;">🔍 两边同名文件的差异</div>';
    html += '<table class="excel-table"><thead><tr><th>文件</th><th>A行数</th><th>B行数</th><th>仅A表</th><th>仅B表</th><th>仅A列</th><th>仅B列</th></tr></thead><tbody>';
    for (const f of data.common_files) {
      html += '<tr><td>' + escapeHtml(f.file_name) + '</td><td>' + f.rows_a + '</td><td>' + f.rows_b + '</td>'
        + '<td>' + f.sheets_only_a.map(escapeHtml).join('<br>') + '</td>'
        + '<td>' + f.sheets_only_b.map(escapeHtml).join('<br>') + '</td>'
        + '<td>' + f.cols_only_a.map(escapeHtml).join('<br>') + '</td>'
        + '<td>' + f.cols_only_b.map(escapeHtml).join('<br>') + '</td></tr>';
    }
    html += '</tbody></table>';
  }
  box.innerHTML = html;
}

// ---------- 工具3: 相关性分析 ----------
document.getElementById('btn-ana-corr').addEventListener('click', runAnalyzeCorr);
document.getElementById('btn-ana-corr-target').addEventListener('click', runAnalyzeCorrTarget);

function corrLabel(r) {
  const a = Math.abs(r);
  const strength = a >= 0.8 ? '强相关' : a >= 0.5 ? '中等相关' : a >= 0.3 ? '弱相关' : '几乎无关';
  return (r >= 0 ? '正向' : '负向') + strength;
}

async function runAnalyzeCorr() {
  const root = document.getElementById('ana-corr-dir').value.trim();
  const a = document.getElementById('ana-corr-a').value.trim();
  const b = document.getElementById('ana-corr-b').value.trim();
  if (!root || !a || !b) { statusText.textContent = '⚠️ 请填写数据目录、列 A、列 B'; return; }
  const config = {
    root_dirs: [root],
    search_depth: parseInt(document.getElementById('ana-corr-depth').value, 10) || 0,
    col_a: a,
    col_b: b,
  };
  const box = document.getElementById('ana-correlation-result');
  box.innerHTML = '<div class="placeholder">⏳ 计算中...</div>';
  statusText.textContent = '📈 正在计算相关性...';
  try {
    const d = await invoke('analyze_correlation', { config });
    let html = '<div class="ana-note">' + escapeHtml(d.col_a) + ' ↔ ' + escapeHtml(d.col_b) + ' ｜ 两列都有数值的行：' + d.pair_count + '</div>';
    if (d.pearson_r == null) {
      html += '<div style="color:#b45309;">' + escapeHtml(d.note) + '</div>';
    } else {
      html += '<table class="excel-table"><thead><tr><th>指标</th><th>值</th></tr></thead><tbody>';
      html += '<tr><td>Pearson 相关系数 r</td><td style="font-weight:bold;color:#0284c7;">' + d.pearson_r.toFixed(3) + '</td></tr>';
      html += '<tr><td>决定系数 R²</td><td>' + d.r2.toFixed(3) + '</td></tr>';
      html += '<tr><td>列 A 均值</td><td>' + d.mean_a.toFixed(2) + '</td></tr>';
      html += '<tr><td>列 B 均值</td><td>' + d.mean_b.toFixed(2) + '</td></tr>';
      html += '</tbody></table>';
      html += '<div style="margin-top:6px;font-size:13px;">📌 ' + escapeHtml(d.note) + '</div>';
    }
    box.innerHTML = html;
    statusText.textContent = '✅ 相关性计算完成';
  } catch (e) {
    box.innerHTML = '<div style="color:#dc2626;">❌ ' + escapeHtml(String(e)) + '</div>';
    statusText.textContent = '❌ 相关性计算失败';
  }
}

async function runAnalyzeCorrTarget() {
  const root = document.getElementById('ana-corr-dir').value.trim();
  const target = document.getElementById('ana-corr-target').value.trim();
  if (!root || !target) { statusText.textContent = '⚠️ 请填写数据目录和目标列'; return; }
  const config = {
    root_dirs: [root],
    search_depth: parseInt(document.getElementById('ana-corr-depth').value, 10) || 0,
    target_col: target,
    max_columns: 40,
  };
  const box = document.getElementById('ana-correlation-result');
  box.innerHTML = '<div class="placeholder">⏳ 正在扫描相关字段（需对每个字段算一次相关，稍等）...</div>';
  statusText.textContent = '🎯 正在找相关字段...';
  try {
    const list = await invoke('analyze_correlation_target', { config });
    if (!list.length) {
      box.innerHTML = '<div class="ana-note">没有找到足够数值样本的其它字段（需要目标列与另一字段至少 3 行同时有数值）</div>';
    } else {
      let html = '<div class="ana-note">与「' + escapeHtml(target) + '」最相关的字段（按 |r| 从大到小）：</div>';
      html += '<table class="excel-table"><thead><tr><th>字段</th><th>r</th><th>R²</th><th>样本行数</th><th>解读</th></tr></thead><tbody>';
      for (const p of list) {
        html += '<tr><td>' + escapeHtml(p.field) + '</td><td style="font-weight:bold">' + p.pearson_r.toFixed(3) + '</td><td>' + p.r2.toFixed(3) + '</td><td>' + p.pair_count + '</td><td>' + corrLabel(p.pearson_r) + '</td></tr>';
      }
      html += '</tbody></table>';
      box.innerHTML = html;
    }
    statusText.textContent = '✅ 相关字段扫描完成';
  } catch (e) {
    box.innerHTML = '<div style="color:#dc2626;">❌ ' + escapeHtml(String(e)) + '</div>';
    statusText.textContent = '❌ 相关字段扫描失败';
  }
}


// ============================================================
// 第五部分：文本搜索（原有功能）
// ============================================================

function renderResults(results, keyword, useRegex) {
  resultsList.innerHTML = '';
  if (results.length === 0) {
    resultsList.innerHTML = '<div class="placeholder">没有找到匹配的结果</div>';
    return;
  }
  for (const result of results) {
    const item = document.createElement('div');
    item.className = 'result-item';
    const highlighted = highlightKeyword(result.line_content, keyword, useRegex);
    item.innerHTML = `
      <span class="col-path" title="${escapeHtml(result.path)}">${escapeHtml(result.path)}</span>
      <span class="col-line">${result.line_number}</span>
      <span class="col-content">${highlighted}</span>
      <span class="col-size">${formatFileSize(result.file_size)}</span>
    `;
    item.addEventListener('dblclick', () => {
      statusText.textContent = `📂 ${result.path}:${result.line_number}`;
    });
    resultsList.appendChild(item);
  }
}

async function startSearch() {
  if (isSearching) return;
  const keyword = inputKeyword.value.trim();
  if (!keyword) { statusText.textContent = '⚠️ 请输入搜索关键字'; return; }
  const rootDir = inputRoot.value.trim();
  if (!rootDir) { statusText.textContent = '⚠️ 请选择搜索目录'; return; }

  isSearching = true;
  btnSearch.disabled = true;
  statusText.textContent = '🔎 搜索中...';
  statusStats.textContent = '';
  resultsList.innerHTML = '<div class="placeholder">搜索中，请稍候...</div>';

  const config = {
    keyword, root_dir: rootDir,
    use_regex: chkRegex.checked,
    case_sensitive: chkCase.checked,
    file_extensions: inputExt.value.trim(),
    max_file_size_mb: parseInt(inputMaxSize.value) || 10,
    max_results: 5000,
    max_depth: parseInt(inputMaxDepth.value) || 0,
  };

  try {
    const results = await invoke('search_files', { config });
    renderResults(results, keyword, config.use_regex);
    statusText.textContent = '✅ 搜索完成';
    statusStats.textContent = `共找到 ${results.length} 条匹配`;
  } catch (error) {
    statusText.textContent = `❌ 搜索出错: ${error}`;
    resultsList.innerHTML = `<div class="placeholder">❌ ${escapeHtml(String(error))}</div>`;
  } finally {
    isSearching = false;
    btnSearch.disabled = false;
  }
}

// ============================================================
// 第六部分：Excel 搜索
// ============================================================

function renderMultiKeywordResults(data) {
  // 确保 Excel 模式（data-mode 控制显隐，渲染时确认是 excel 模式）
  document.getElementById('results-panel').dataset.mode = 'excel';
  excelResultsList.innerHTML = '';

  const { multi_results, total_keywords, stats } = data;

  // 导出按钮
  const exportBar = document.createElement('div');
  exportBar.className = 'export-bar';
  exportBar.innerHTML = `
    <button class="btn btn-small btn-export-excel">📥 导出 Excel</button>
    <button class="btn btn-small btn-export-word">📝 导出 Word 报告</button>
  `;
  excelResultsList.appendChild(exportBar);

  exportBar.querySelector('.btn-export-excel').addEventListener('click', () => {
    const allExact = multi_results.flatMap(r => r.exact_results);
    const allAssoc = multi_results.flatMap(r => r.associative_results);
    exportToExcel({ exact_results: allExact, associative_results: allAssoc, stats });
  });
  exportBar.querySelector('.btn-export-word').addEventListener('click', () => {
    const allExact = multi_results.flatMap(r => r.exact_results);
    const allAssoc = multi_results.flatMap(r => r.associative_results);
    exportToWord({ exact_results: allExact, associative_results: allAssoc, stats });
  });

  // 统计摘要
  const summary = document.createElement('div');
  summary.className = 'excel-summary';
  summary.innerHTML = `
    <div class="summary-item">🏷 搜索关键字数：<strong>${total_keywords}</strong> 个</div>
    <div class="summary-item">📊 扫描 Excel 文件：<strong>${stats.files_scanned}</strong> 个</div>
    <div class="summary-item">✅ 精确匹配：<strong>${stats.exact_matches}</strong> 条</div>
    <div class="summary-item">🔗 关联匹配：<strong>${stats.associative_matches}</strong> 条</div>
    <div class="summary-item">⏱ 耗时：<strong>${(stats.elapsed_ms / 1000).toFixed(2)}</strong> 秒</div>
  `;
  excelResultsList.appendChild(summary);

  // 按关键字分组显示
  for (const result of multi_results) {
    const section = document.createElement('div');
    section.className = 'excel-section';

    const hasResults = result.exact_results.length > 0 || result.associative_results.length > 0;
    const icon = hasResults ? '✅' : '❌';
    section.innerHTML = `<h3>${icon} 关键字：<mark>${escapeHtml(result.keyword)}</mark> — 精确 ${result.exact_results.length} 条 | 关联 ${result.associative_results.length} 组</h3>`;

    if (hasResults) {
      if (result.exact_results.length > 0) {
        if (isOriginalMode()) {
          section.appendChild(buildOriginalTables(result.exact_results));
        } else {
          section.appendChild(buildExcelTable(result.exact_results));
        }
      }

      for (const assoc of result.associative_results) {
        const group = document.createElement('div');
        group.className = 'assoc-group';
        group.innerHTML = `
          <div class="assoc-header">
            <span class="assoc-primary">🔗 关联：${escapeHtml(assoc.linked_by)} = ${escapeHtml(assoc.linked_value)}</span>
            <span class="assoc-link">${assoc.related_records.length} 条关联记录</span>
          </div>
        `;
        const detail = document.createElement('div');
        detail.className = 'assoc-detail';
        detail.style.display = 'none';
        detail.appendChild(buildExcelTable([assoc.primary, ...assoc.related_records]));
        group.appendChild(detail);
        group.addEventListener('click', () => {
          detail.style.display = detail.style.display === 'none' ? 'block' : 'none';
        });
        section.appendChild(group);
      }
    }

    excelResultsList.appendChild(section);
  }
}

function buildExcelTable(results) {
  const table = document.createElement('table');
  table.className = 'excel-table';

  // 收集所有列名
  const allColumns = [];
  const seen = new Set();
  for (const r of results) {
    for (const col of Object.keys(r.row_data)) {
      if (!seen.has(col)) { seen.add(col); allColumns.push(col); }
    }
  }

  // 表头
  const thead = document.createElement('thead');
  const headerRow = document.createElement('tr');
  ['文件名', '工作表', '行号', '匹配列', ...allColumns].forEach(h => {
    const th = document.createElement('th');
    th.textContent = h;
    headerRow.appendChild(th);
  });
  thead.appendChild(headerRow);
  table.appendChild(thead);

  // 数据行
  const tbody = document.createElement('tbody');
  for (const r of results) {
    const tr = document.createElement('tr');
    tr.innerHTML = `
      <td title="${escapeHtml(r.path)}">${escapeHtml(r.filename)}</td>
      <td>${escapeHtml(r.sheet_name)}</td>
      <td>${r.row_number}</td>
      <td><mark>${escapeHtml(r.matched_column)}</mark></td>
      ${allColumns.map(c => `<td>${escapeHtml(r.row_data[c] || '')}</td>`).join('')}
    `;
    tbody.appendChild(tr);
  }
  table.appendChild(tbody);

  return table;
}

/// 渲染统计结果（两列：字段 | 次数）
function renderCountResults(data) {
  document.getElementById('results-panel').dataset.mode = 'excel';
  excelResultsList.innerHTML = '';
  lastExcelResults = data;

  const exportBar = document.createElement('div');
  exportBar.className = 'export-bar';
  exportBar.innerHTML = `<button class="btn btn-small btn-export-excel">📥 导出 Excel</button>`;
  excelResultsList.appendChild(exportBar);

  exportBar.querySelector('.btn-export-excel').addEventListener('click', async () => {
    try {
      statusText.textContent = '📥 正在导出...';
      const selected = await invoke('plugin:dialog|save', {
        options: { title: '保存 Excel 文件', defaultPath: '统计结果.xlsx', filters: [{ name: 'Excel 文件', extensions: ['xlsx'] }] }
      });
      if (!selected) { statusText.textContent = '已取消导出'; return; }
      await invoke('export_count', { counts: data.counts, outputPath: selected });
      statusText.textContent = '✅ 统计结果已导出';
    } catch (e) { statusText.textContent = `❌ 导出失败: ${e}`; }
  });

  const summary = document.createElement('div');
  summary.className = 'excel-summary';
  summary.innerHTML = `<div class="summary-item">📊 统计完成 — <strong>${data.counts.length}</strong> 个字段</div>`;
  excelResultsList.appendChild(summary);

  const table = document.createElement('table');
  table.className = 'excel-table';
  const thead = document.createElement('thead');
  const hr = document.createElement('tr');
  ['字段', '次数'].forEach(h => {
    const th = document.createElement('th');
    th.textContent = h;
    hr.appendChild(th);
  });
  thead.appendChild(hr);
  table.appendChild(thead);

  const tbody = document.createElement('tbody');
  for (const c of data.counts) {
    const tr = document.createElement('tr');
    tr.innerHTML = `<td>${escapeHtml(c.keyword)}</td><td><strong>${c.count}</strong></td>`;
    tbody.appendChild(tr);
  }
  table.appendChild(tbody);
  excelResultsList.appendChild(table);
}

/// 渲染"判断是否出现"结果（两列：字段 | 是/否）
function renderPresenceResults(data) {
  document.getElementById('results-panel').dataset.mode = 'excel';
  excelResultsList.innerHTML = '';
  lastExcelResults = data;

  // 导出按钮
  const exportBar = document.createElement('div');
  exportBar.className = 'export-bar';
  exportBar.innerHTML = `<button class="btn btn-small btn-export-excel">📥 导出 Excel</button>`;
  excelResultsList.appendChild(exportBar);
  exportBar.querySelector('.btn-export-excel').addEventListener('click', async () => {
    try {
      statusText.textContent = '📥 正在导出...';
      const selected = await invoke('plugin:dialog|save', {
        options: { title: '保存 Excel 文件', defaultPath: '出现判断.xlsx', filters: [{ name: 'Excel 文件', extensions: ['xlsx'] }] }
      });
      if (!selected) { statusText.textContent = '已取消导出'; return; }
      await invoke('export_presence', { presence: data.presence, outputPath: selected });
      statusText.textContent = '✅ 出现判断结果已导出';
    } catch (e) { statusText.textContent = `❌ 导出失败: ${e}`; }
  });

  const summary = document.createElement('div');
  summary.className = 'excel-summary';
  summary.innerHTML = `<div class="summary-item">🔍 判断完成 — <strong>${data.presence.length}</strong> 个字段</div>`;
  excelResultsList.appendChild(summary);

  const table = document.createElement('table');
  table.className = 'excel-table';
  const thead = document.createElement('thead');
  const hr = document.createElement('tr');
  ['字段', '是否出现'].forEach(h => {
    const th = document.createElement('th');
    th.textContent = h;
    hr.appendChild(th);
  });
  thead.appendChild(hr);
  table.appendChild(thead);

  const tbody = document.createElement('tbody');
  for (const p of data.presence) {
    const tr = document.createElement('tr');
    const ok = p.present === '是';
    tr.innerHTML = `<td>${escapeHtml(p.keyword)}</td><td style="color:${ok?'green':'red'};font-weight:bold">${p.present}</td>`;
    tbody.appendChild(tr);
  }
  table.appendChild(tbody);
  excelResultsList.appendChild(table);
}

/// 渲染聚合统计结果（求和、去重种类、合计）
function renderAggregateResults(data) {
  document.getElementById('results-panel').dataset.mode = 'excel';
  excelResultsList.innerHTML = '';
  lastExcelResults = data;

  // 导出按钮
  const exportBar = document.createElement('div');
  exportBar.className = 'export-bar';
  exportBar.innerHTML = `<button class="btn btn-small btn-export-excel">📥 导出 Excel</button>`;
  excelResultsList.appendChild(exportBar);
  exportBar.querySelector('.btn-export-excel').addEventListener('click', async () => {
    try {
      statusText.textContent = '📥 正在导出...';
      const selected = await invoke('plugin:dialog|save', {
        options: { title: '保存 Excel 文件', defaultPath: '聚合统计.xlsx', filters: [{ name: 'Excel 文件', extensions: ['xlsx'] }] }
      });
      if (!selected) { statusText.textContent = '已取消导出'; return; }
      await invoke('export_aggregate', { aggregations: data.aggregations, outputPath: selected });
      statusText.textContent = '✅ 聚合统计已导出';
    } catch (e) { statusText.textContent = `❌ 导出失败: ${e}`; }
  });

  for (const agg of data.aggregations) {
    const section = document.createElement('div');
    section.className = 'excel-section';

    // 标题
    const h3 = document.createElement('h3');
    h3.innerHTML = `📊 关键字：<mark>${escapeHtml(agg.keyword)}</mark> · 匹配 <strong>${agg.total_rows}</strong> 行`;
    section.appendChild(h3);

    const wrap = document.createElement('div');
    wrap.style.cssText = 'padding:12px 24px;display:flex;flex-direction:column;gap:12px;';

    // 求和表
    if (agg.sums && agg.sums.length > 0) {
      const t = document.createElement('table');
      t.className = 'excel-table';
      t.innerHTML = `<thead><tr><th>字段</th><th>求和</th><th>数值个数</th></tr></thead>`;
      const tb = document.createElement('tbody');
      for (const s of agg.sums) {
        const tr = document.createElement('tr');
        tr.innerHTML = `<td>${escapeHtml(s.field)}</td><td style="font-weight:bold;color:#4472C4">${formatNum(s.sum)}</td><td>${s.count}</td>`;
        tb.appendChild(tr);
      }
      t.appendChild(tb);
      const cap = document.createElement('div');
      cap.className = 'original-caption';
      cap.textContent = '➕ 求和';
      wrap.appendChild(cap);
      wrap.appendChild(t);
    }

    // 去重种类表
    if (agg.distinct_counts && agg.distinct_counts.length > 0) {
      const t = document.createElement('table');
      t.className = 'excel-table';
      t.innerHTML = `<thead><tr><th>字段</th><th>种类数(去重)</th><th>非空总数</th></tr></thead>`;
      const tb = document.createElement('tbody');
      for (const d of agg.distinct_counts) {
        const tr = document.createElement('tr');
        tr.innerHTML = `<td>${escapeHtml(d.field)}</td><td style="font-weight:bold;color:green">${d.distinct_count}</td><td>${d.total_count}</td>`;
        tb.appendChild(tr);
      }
      t.appendChild(tb);
      const cap = document.createElement('div');
      cap.className = 'original-caption';
      cap.textContent = '🔢 去重种类统计';
      wrap.appendChild(cap);
      wrap.appendChild(t);
    }

    // 合计
    if (agg.grand_total) {
      const t = document.createElement('table');
      t.className = 'excel-table';
      t.innerHTML = `<thead><tr><th>合计字段</th><th>合计</th></tr></thead>`;
      const tb = document.createElement('tbody');
      const tr = document.createElement('tr');
      tr.innerHTML = `<td style="font-weight:bold">${escapeHtml(agg.grand_total.fields)}</td><td style="font-weight:bold;font-size:15px;color:#C00000">${formatNum(agg.grand_total.total)}</td>`;
      tb.appendChild(tr);
      t.appendChild(tb);
      const cap = document.createElement('div');
      cap.className = 'original-caption';
      cap.textContent = 'Σ 合计';
      wrap.appendChild(cap);
      wrap.appendChild(t);
    }

    if (wrap.children.length === 0) {
      wrap.innerHTML = '<div class="placeholder">未指定求和/去重/合计字段</div>';
    }
    section.appendChild(wrap);
    excelResultsList.appendChild(section);
  }
}

/// 数字格式化：去掉多余小数尾
function formatNum(n) {
  if (Number.isInteger(n)) return n.toString();
  return n.toFixed(2).replace(/\.?0+$/, '');
}

/// 是否处于"原表模式"
function isOriginalMode() {
  return selSummaryMode && selSummaryMode.value === 'original';
}

/// 原表模式：按源工作表分段渲染，每段独立表格 + 标题，不加附加列、不合并列
function buildOriginalTables(results) {
  const container = document.createElement('div');
  container.className = 'original-tables';

  // 按 (path, sheet_name) 分组，保留首次出现顺序
  const order = [];
  const groups = new Map();
  for (const r of results) {
    const k = r.path + '/' + r.sheet_name;
    if (!groups.has(k)) { groups.set(k, []); order.push(k); }
    groups.get(k).push(r);
  }

  for (const k of order) {
    const group = groups.get(k);
    const primary = group[0];

    // 有序列名：优先用 headers（原始顺序），否则回退到 row_data 键并集
    let columns;
    if (primary.headers && primary.headers.length > 0) {
      columns = primary.headers.slice();
    } else {
      columns = [];
      const seen = new Set();
      for (const r of group) {
        for (const col of Object.keys(r.row_data)) {
          if (!seen.has(col)) { seen.add(col); columns.push(col); }
        }
      }
    }

    // 标题行
    const caption = document.createElement('div');
    caption.className = 'original-caption';
    caption.textContent = `📄 ${primary.filename} · ${primary.sheet_name}`;
    container.appendChild(caption);

    // 表格
    const table = document.createElement('table');
    table.className = 'excel-table';
    const thead = document.createElement('thead');
    const hr = document.createElement('tr');
    columns.forEach(h => {
      const th = document.createElement('th');
      th.textContent = h;
      hr.appendChild(th);
    });
    thead.appendChild(hr);
    table.appendChild(thead);

    const tbody = document.createElement('tbody');
    for (const r of group) {
      const tr = document.createElement('tr');
      columns.forEach(c => {
        const td = document.createElement('td');
        td.textContent = r.row_data[c] || '';
        tr.appendChild(td);
      });
      tbody.appendChild(tr);
    }
    table.appendChild(tbody);
    container.appendChild(table);
  }

  return container;
}

async function startExcelSearch() {
  if (isSearching) return;
  const rawText = inputExcelKeywords.value.trim();
  if (!rawText) { statusText.textContent = '⚠️ 请输入搜索关键字'; return; }
  const keywords = rawText.split('\n').map(s => s.trim()).filter(s => s.length > 0);
  if (keywords.length === 0) { statusText.textContent = '⚠️ 请输入搜索关键字'; return; }
  const rootDirs = getExcelDirs();
  if (rootDirs.length === 0) { statusText.textContent = '⚠️ 请至少添加一个 Excel 目录'; return; }

  isSearching = true;
  btnExcelSearch.disabled = true;
  statusText.textContent = `🔎 正在搜索 ${keywords.length} 个关键字...`;
  statusStats.textContent = '';
  excelResultsList.innerHTML = '<div class="placeholder">搜索中，请稍候...</div>';

  const config = {
    keywords,
    root_dirs: rootDirs,
    enable_associative: chkAssociative.checked,
    associative_columns: inputAssocCols.value.trim(),
    case_sensitive: chkExcelCase.checked,
    max_results: 5000,
    use_index: true,
    search_columns: inputSearchCols.value.trim(),
    search_sheets: inputSearchSheets.value.trim(),
    search_depth: parseInt(inputSearchDepth.value, 10) || 0,
    enable_count: chkEnableCount.checked,
    enable_presence: chkEnablePresence.checked,
    enable_aggregate: chkEnableAggregate.checked,
    sum_fields: inputSumFields.value.trim(),
    distinct_fields: inputDistinctFields.value.trim(),
    total_fields: inputTotalFields.value.trim(),
    link_source_col: inputLinkSourceCol.value.trim(),
    link_target_col: inputLinkTargetCol.value.trim(),
    link_threshold: parseFloat(inputLinkThreshold.value) || 0.5,
    dedup_keywords: document.getElementById('chk-dedup-keywords')?.checked ?? true,
  };

  try {
    const data = await invoke('search_excel', { config });
    lastExcelResults = data;

    if (data.presence_mode) {
      renderPresenceResults(data);
      statusText.textContent = '✅ 判断完成';
      statusStats.textContent = `${keywords.length} 个字段`;
      return;
    }

    if (data.aggregate_mode) {
      renderAggregateResults(data);
      statusText.textContent = '✅ 聚合统计完成';
      statusStats.textContent = `${keywords.length} 个关键字`;
      return;
    }

    if (data.count_mode) {
      renderCountResults(data);
      statusText.textContent = '✅ 统计完成';
      statusStats.textContent = `${keywords.length} 个字段`;
      return;
    }

    renderMultiKeywordResults(data);
    statusText.textContent = '✅ Excel 搜索完成';
    statusStats.textContent = `${keywords.length} 个关键字 | 精确 ${data.stats.exact_matches} 条 | 关联 ${data.stats.associative_matches} 条`;
  } catch (error) {
    statusText.textContent = `❌ 搜索出错: ${error}`;
    excelResultsList.innerHTML = `<div class="placeholder">❌ ${escapeHtml(String(error))}</div>`;
  } finally {
    isSearching = false;
    btnExcelSearch.disabled = false;
  }
}

// ============================================================
// 第七部分：批量搜索
// ============================================================

function renderBatchResults(data) {
  // 确保 Excel 模式（data-mode 控制显隐，渲染时确认是 excel 模式）
  document.getElementById('results-panel').dataset.mode = 'excel';
  excelResultsList.innerHTML = '';

  const { batch_results, total_keywords, stats } = data;

  // 导出按钮
  const exportBar = document.createElement('div');
  exportBar.className = 'export-bar';
  exportBar.innerHTML = `
    <button class="btn btn-small btn-export-excel">📥 导出 Excel</button>
    <button class="btn btn-small btn-export-word">📝 导出 Word 报告</button>
  `;
  excelResultsList.appendChild(exportBar);

  exportBar.querySelector('.btn-export-excel').addEventListener('click', () => {
    // 合并所有结果
    const allExact = batch_results.flatMap(r => r.exact_results);
    const allAssoc = batch_results.flatMap(r => r.associative_results);
    exportToExcel({ exact_results: allExact, associative_results: allAssoc, stats });
  });
  exportBar.querySelector('.btn-export-word').addEventListener('click', () => {
    const allExact = batch_results.flatMap(r => r.exact_results);
    const allAssoc = batch_results.flatMap(r => r.associative_results);
    exportToWord({ exact_results: allExact, associative_results: allAssoc, stats });
  });

  // 统计摘要
  const summary = document.createElement('div');
  summary.className = 'excel-summary';
  summary.innerHTML = `
    <div class="summary-item">🏷 搜索关键字数：<strong>${total_keywords}</strong> 个</div>
    <div class="summary-item">✅ 精确匹配：<strong>${stats.exact_matches}</strong> 条</div>
    <div class="summary-item">🔗 关联匹配：<strong>${stats.associative_matches}</strong> 条</div>
    <div class="summary-item">⏱ 耗时：<strong>${(stats.elapsed_ms / 1000).toFixed(2)}</strong> 秒</div>
  `;
  excelResultsList.appendChild(summary);

  // 按关键字分组显示
  for (const batch of batch_results) {
    const section = document.createElement('div');
    section.className = 'excel-section';

    const hasResults = batch.exact_results.length > 0 || batch.associative_results.length > 0;
    const icon = hasResults ? '✅' : '❌';
    section.innerHTML = `<h3>${icon} 关键字：<mark>${escapeHtml(batch.keyword)}</mark> — 精确 ${batch.exact_results.length} 条 | 关联 ${batch.associative_results.length} 组</h3>`;

    if (hasResults) {
      if (batch.exact_results.length > 0) {
        section.appendChild(buildExcelTable(batch.exact_results));
      }

      for (const assoc of batch.associative_results) {
        const group = document.createElement('div');
        group.className = 'assoc-group';
        group.innerHTML = `
          <div class="assoc-header">
            <span class="assoc-primary">🔗 关联：${escapeHtml(assoc.linked_by)} = ${escapeHtml(assoc.linked_value)}</span>
            <span class="assoc-link">${assoc.related_records.length} 条关联记录</span>
          </div>
        `;
        const detail = document.createElement('div');
        detail.className = 'assoc-detail';
        detail.style.display = 'none';
        detail.appendChild(buildExcelTable([assoc.primary, ...assoc.related_records]));
        group.appendChild(detail);
        group.addEventListener('click', () => {
          detail.style.display = detail.style.display === 'none' ? 'block' : 'none';
        });
        section.appendChild(group);
      }
    }

    excelResultsList.appendChild(section);
  }
}

async function startBatchSearch() {
  if (isSearching) return;
  const sourceFile = inputSourceFile.value.trim();
  if (!sourceFile) { statusText.textContent = '⚠️ 请选择源 Excel 文件'; return; }
  const sourceSheet = inputSourceSheet.value.trim();
  // 工作表留空 = 遍历所有表（不阻断）
  const cellRange = inputCellRange.value.trim();
  if (!cellRange) { statusText.textContent = '⚠️ 请输入单元格范围'; return; }
  const searchDirs = getExcelDirs();
  if (searchDirs.length === 0) { statusText.textContent = '⚠️ 请至少添加一个 Excel 搜索目录'; return; }

  isSearching = true;
  btnBatchSearch.disabled = true;
  statusText.textContent = '🔎 正在批量搜索...';
  statusStats.textContent = '';
  excelResultsList.innerHTML = '<div class="placeholder">批量搜索中，请稍候...</div>';

  const config = {
    source_file: sourceFile,
    source_sheet: sourceSheet,
    cell_range: cellRange,
    search_dirs: searchDirs,
    enable_associative: chkAssociative.checked,
    associative_columns: inputAssocCols.value.trim(),
    case_sensitive: chkExcelCase.checked,
    max_results: 5000,
    use_index: true,
    search_columns: inputSearchCols.value.trim(),
    search_sheets: inputSearchSheets.value.trim(),
    search_depth: parseInt(inputSearchDepth.value, 10) || 0,
    enable_count: chkEnableCount.checked,
    enable_presence: chkEnablePresence.checked,
    enable_aggregate: chkEnableAggregate.checked,
    sum_fields: inputSumFields.value.trim(),
    distinct_fields: inputDistinctFields.value.trim(),
    total_fields: inputTotalFields.value.trim(),
    link_source_col: inputLinkSourceCol.value.trim(),
    link_target_col: inputLinkTargetCol.value.trim(),
    link_threshold: parseFloat(inputLinkThreshold.value) || 0.5,
    dedup_keywords: document.getElementById('chk-dedup-keywords')?.checked ?? true,
  };

  try {
    const data = await invoke('batch_search_excel', { config });
    if (data.presence_mode) {
      renderPresenceResults(data);
      statusText.textContent = '✅ 判断完成';
      statusStats.textContent = `${data.presence.length} 个字段`;
      return;
    }
    if (data.aggregate_mode) {
      renderAggregateResults(data);
      statusText.textContent = '✅ 聚合统计完成';
      statusStats.textContent = `${data.aggregations.length} 个关键字`;
      return;
    }
    renderBatchResults(data);
    statusText.textContent = '✅ 批量搜索完成';
    statusStats.textContent = `${data.total_keywords} 个关键字 | 精确 ${data.stats.exact_matches} 条 | 关联 ${data.stats.associative_matches} 条`;
  } catch (error) {
    statusText.textContent = `❌ 批量搜索出错: ${error}`;
    excelResultsList.innerHTML = `<div class="placeholder">❌ ${escapeHtml(String(error))}</div>`;
  } finally {
    isSearching = false;
    btnBatchSearch.disabled = false;
  }
}

// ============================================================
// 第八部分：导出功能
// ============================================================

async function exportToExcel(data) {
  try {
    statusText.textContent = '📥 正在导出 Excel...';
    const selected = await invoke('plugin:dialog|save', {
      options: {
        title: '保存 Excel 文件',
        defaultPath: '搜索结果.xlsx',
        filters: [{ name: 'Excel 文件', extensions: ['xlsx'] }]
      }
    });
    if (!selected) { statusText.textContent = '已取消导出'; return; }

    const result = await invoke('export_excel', {
      exactResults: data.exact_results,
      associativeResults: data.associative_results,
      outputPath: selected,
      keyword: data.exact_results.length > 0 ? '搜索' : inputExcelKeywords.value.trim().split('\n')[0] || '搜索',
      originalMode: isOriginalMode(),
    });
    statusText.textContent = '✅ ' + result;
  } catch (error) {
    statusText.textContent = `❌ 导出 Excel 失败: ${error}`;
  }
}

async function exportToWord(data) {
  try {
    statusText.textContent = '📝 正在生成 Word 报告...';
    const selected = await invoke('plugin:dialog|save', {
      options: {
        title: '保存 Word 报告',
        defaultPath: '搜索报告.docx',
        filters: [{ name: 'Word 文档', extensions: ['docx'] }]
      }
    });
    if (!selected) { statusText.textContent = '已取消导出'; return; }

    const result = await invoke('export_word', {
      exactResults: data.exact_results,
      associativeResults: data.associative_results,
      outputPath: selected,
      keyword: inputExcelKeywords.value.trim().split('\n')[0] || '搜索',
    });
    statusText.textContent = '✅ ' + result;
  } catch (error) {
    statusText.textContent = `❌ 导出 Word 失败: ${error}`;
  }
}

// ============================================================
// 第八部分：事件绑定
// ============================================================

btnSearch.addEventListener('click', startSearch);
inputKeyword.addEventListener('keydown', (e) => { if (e.key === 'Enter') startSearch(); });

btnExcelSearch.addEventListener('click', startExcelSearch);

// 切换汇总方式时，若有上次搜索结果则即时重渲染（无需重新搜索）
if (selSummaryMode) {
  selSummaryMode.addEventListener('change', () => {
    if (lastExcelResults) renderMultiKeywordResults(lastExcelResults);
  });
}

// 浏览按钮
btnBrowse.addEventListener('click', async () => {
  statusText.textContent = '📂 正在打开文件选择器...';
  try {
    const selected = await invoke('plugin:dialog|open', {
      options: { directory: true, multiple: false, title: '选择搜索目录' }
    });
    if (selected) { inputRoot.value = selected; statusText.textContent = '就绪'; }
    else { statusText.textContent = '已取消选择'; }
  } catch (e) {
    statusText.textContent = '❌ 错误: ' + (e?.message || e);
  }
});

btnExcelBrowse.addEventListener('click', async () => {
  statusText.textContent = '📂 正在打开文件选择器...';
  try {
    const selected = await invoke('plugin:dialog|open', {
      options: { directory: true, multiple: false, title: '选择 Excel 文件目录' }
    });
    if (selected) {
      // 加到第一个空输入框，或添加新行
      const inputs = excelDirList.querySelectorAll('.dir-input input[type="text"]');
      let added = false;
      for (const inp of inputs) {
        if (!inp.value.trim()) {
          inp.value = selected;
          added = true;
          break;
        }
      }
      if (!added) addExcelDirInput(selected);
      statusText.textContent = '就绪';
    }
    else { statusText.textContent = '已取消选择'; }
  } catch (e) {
    statusText.textContent = '❌ 错误: ' + (e?.message || e);
  }
});

// 批量搜索事件绑定
btnSourceBrowse.addEventListener('click', async () => {
  statusText.textContent = '📂 正在打开文件选择器...';
  try {
    const selected = await invoke('plugin:dialog|open', {
      options: { directory: false, multiple: false, title: '选择源 Excel 文件',
        filters: [{ name: 'Excel 文件', extensions: ['xlsx', 'xls', 'xlsm'] }] }
    });
    if (selected) { inputSourceFile.value = selected; statusText.textContent = '就绪'; }
    else { statusText.textContent = '已取消选择'; }
  } catch (e) {
    statusText.textContent = '❌ 错误: ' + (e?.message || e);
  }
});

btnBatchSearch.addEventListener('click', startBatchSearch);
inputCellRange.addEventListener('keydown', (e) => { if (e.key === 'Enter') startBatchSearch(); });

// ============================================================
// 第九部分：监听后端事件
// ============================================================

async function setupListeners() {
  await listen('search-progress', (event) => {
    const progress = event.payload;
    statusText.textContent = `🔎 已扫描 ${progress.files_searched} 个文件...`;
    statusStats.textContent = progress.current_file;
  });

  await listen('search-complete', (event) => {
    const stats = event.payload;
    console.log(`搜索完成: ${stats.files_searched} 个文件, ${stats.matches_found} 条匹配, ${stats.elapsed_ms}ms`);
  });

  // Excel 搜索进度
  await listen('excel-progress', (event) => {
    const progress = event.payload;
    statusText.textContent = `📊 ${progress.stage}`;
    statusStats.textContent = progress.current_file;
  });

  await listen('excel-complete', (event) => {
    const stats = event.payload;
    console.log(`Excel 搜索完成: ${stats.files_scanned} 个文件, ${stats.exact_matches}+${stats.associative_matches} 条匹配, ${stats.elapsed_ms}ms`);
  });
}

setupListeners();

// ============================================================
// 启动提示
// ============================================================

// 默认显示引导模式（延迟一帧确保 DOM 就绪）
setTimeout(() => { try { guide.start(); } catch (e) { console.error('引导模式初始化失败:', e); } }, 50);

statusText.textContent = '就绪 - 输入关键字搜索 Excel';
console.log('Flash Searcher v2.2 已加载');

// ============================================================
// 引导式提问界面
// ============================================================
// 引导式提问界面
// ============================================================
// guide 对象管理 7 步问答流程：
//   step    - 当前步骤索引
//   answers - 用户答案（key=步骤key, value=答案）。特殊键：
//              _results        - 搜索结果 {loading, error, data}
//              _summaryMode   - 普通搜索的汇总方式 'merged'/'original'
//              _dedupKeywords - 是否去重（true=只显示去重结果，false=逐行展开）
//   steps   - 步骤定义，每步有 condition() 控制是否显示（条件分支）
//
// 【流程】start()->填步骤->next()->条件跳转->confirm->runSearch()->results步骤显示结果
// 【条件保留】切换标签页再回来，step 和 answers 都保留，不重置
// 【搜索】runSearch() 调 search_excel/batch_search_excel，结果存 _results，渲染到 results 步骤
var guide = {
  step: 0,
  answers: {},
  steps: [
    // 步骤0: 搜索模式（您想做什么？）
    { key: 'mode', title: '您想做什么？', desc: '选择搜索模式，不同模式输出不同结果', type: 'choice',
      options: [
        { value: 'presence', label: '✅ 判断是否出现', desc: '每个关键字标记为"是"或"否"' },
        { value: 'count', label: '🔢 统计出现次数', desc: '统计每个关键字出现多少行' },
        { value: 'aggregate', label: '📊 聚合统计', desc: '对匹配行求和、去重统计' },
        { value: 'search', label: '📄 普通搜索', desc: '显示所有匹配行的详细数据' }
      ] },
    // 步骤1: 搜索类型
    { key: 'searchType', title: '您想搜索什么？', desc: '选择搜索方式后，我会引导您完成后续设置', type: 'choice',
      options: [
        { value: 'single', label: '🔍 手动输入关键字', desc: '输入一个或多个关键字，每行一个，逐一搜索' },
        { value: 'range', label: '📋 区域内的所有关键字', desc: '从 Excel 文件指定区域读取多个关键字，逐一搜索' }
      ] },
    // 步骤2: 关键字来源（区域模式）
    { key: 'source', title: '关键字在哪个文件中？', desc: '请指定包含关键字的文件、工作表和单元格范围', type: 'sourceInput',
      condition: () => guide.answers.searchType === 'range' },
    // 步骤3: 手动输入关键字
    { key: 'keyword', title: '请输入关键字', desc: '输入一个或多个关键字，每行一个', type: 'keywordInput',
      condition: () => guide.answers.searchType === 'single' },
    // 步骤4: 搜索范围
    { key: 'scope', title: '您想在哪里搜索？', desc: '指定搜索目录，可选限制工作表或列', type: 'scopeInput' },
    // 步骤5: 聚合字段（仅聚合模式）
    { key: 'aggregate', title: '聚合统计字段设置', desc: '填写求和字段、去重统计字段、合计字段（逗号分隔）', type: 'aggregateInput',
      condition: () => guide.answers.mode === 'aggregate' },
    // 步骤6: 关联匹配
    { key: 'link', title: '是否需要关联列匹配？', desc: '匹配关键字后，额外校验两列值是否一致或高度相似', type: 'linkInput' },
    // 步骤7: 确认
    { key: 'confirm', title: '确认并开始搜索', desc: '请确认以下设置无误', type: 'confirm' },
    { key: 'results', title: '搜索结果', desc: '', type: 'results' }
  ],

  start() {
    this.step = 0;
    // 不重置 answers，保留上次搜索的条件
    renderGuide();
    updateGuideNav();
  },

  reset() {
    this.step = 0;
    this.answers = {};
    renderGuide();
    updateGuideNav();
  },

  prev() {
    if (this.step > 0) {
      this.step = findPrevStep(this.step);
      renderGuide();
      updateGuideNav();
    }
  },

  next() {
    const s = this.steps[this.step];
    if (s.type === 'choice' && !this.answers[s.key]) return;
    if (s.type === 'keywordInput' && !this.answers.keyword?.trim()) return;
    if (s.type === 'sourceInput' && !this.answers.sourceFile?.trim()) return;
    // 确认页点"下一步"直接开始搜索（不进入结果步骤，由 runSearch 管理）
    if (s.type === 'confirm') {
      this.runSearch();
      return;
    }
    const next = findNextStep(this.step);
    if (next < this.steps.length) {
      this.step = next;
      renderGuide();
      updateGuideNav();
    } else {
      this.runSearch();
    }
  },

  skip() {
    this.answers[this.steps[this.step].key] = '';
    const next = findNextStep(this.step);
    if (next < this.steps.length) {
      this.step = next;
      renderGuide();
      updateGuideNav();
    } else {
      this.runSearch();
    }
  },

  runSearch() {
    const a = this.answers;
    // 搜索路径：填了指定文件就用文件，否则用目录
    const searchPath = a.searchFile?.trim() || a.searchDir;
    const config = {
      keywords: a.searchType === 'single' ? a.keyword.split('\n').map(s => s.trim()).filter(s => s.length > 0) : [],
      root_dirs: [searchPath],
      enable_associative: false,
      associative_columns: '',
      case_sensitive: false,
      max_results: 5000,
      use_index: true,
      search_columns: a.searchCols || '',
      search_sheets: a.searchSheets || '',
      search_depth: parseInt(a.searchDepth) || 0,
      enable_count: a.mode === 'count',
      enable_presence: a.mode === 'presence',
      enable_aggregate: a.mode === 'aggregate',
      sum_fields: a.sumFields || '',
      distinct_fields: a.distinctFields || '',
      total_fields: a.totalFields || '',
    };

    // 显示"搜索中"步骤
    this.answers._results = { loading: true, error: null, data: null };
    this.step = this.steps.length - 1; // 结果步骤
    renderGuide();
    updateGuideNav();

    const doSearch = async () => {
      try {
        let data;
        if (a.searchType === 'range') {
          config.source_file = a.sourceFile;
          config.source_sheet = a.sourceSheet || '';
          config.cell_range = a.sourceRange;
          config.search_dirs = [searchPath];
          config.link_source_col = a.linkSourceCol || '';
          config.link_target_col = a.linkTargetCol || '';
          config.link_threshold = parseFloat(a.linkThreshold) || 0.5;
          config.dedup_keywords = guide.answers._dedupKeywords === true;
          data = await invoke('batch_search_excel', { config });
        } else {
          data = await invoke('search_excel', { config });
        }
        this.answers._results = { loading: false, error: null, data };
        renderGuide();
      } catch (e) {
        this.answers._results = { loading: false, error: String(e), data: null };
        renderGuide();
      }
    };
    doSearch();
  }
};

function findNextStep(current) {
  for (let i = current + 1; i < guide.steps.length; i++) {
    if (!guide.steps[i].condition || guide.steps[i].condition()) return i;
  }
  return guide.steps.length;
}
function findPrevStep(current) {
  for (let i = current - 1; i >= 0; i--) {
    if (!guide.steps[i].condition || guide.steps[i].condition()) return i;
  }
  return 0;
}

function renderGuide() {
  const content = document.getElementById('guide-content');
  if (!content) { console.error('guide-content 不存在'); return; }
  const s = guide.steps[guide.step];
  if (!s) { console.error('guide.step 无效:', guide.step); return; }

  // 进度条
  const total = guide.steps.filter(s => !s.condition || s.condition()).length;
  let idx = 0;
  document.getElementById('guide-progress').innerHTML = guide.steps.map((st, i) => {
    if (st.condition && !st.condition()) return '';
    const cur = idx++;
    const cls = cur < guide.step ? 'done' : cur === guide.step ? 'active' : '';
    const line = i < guide.steps.length - 1 ? '<div class="guide-step-line' + (cur < guide.step ? ' done' : '') + '"></div>' : '';
    return '<div class="guide-dot ' + cls + '">' + (cur + 1) + '</div>' + line;
  }).join('');

  // 问题卡片
  let html = '<div class="guide-card"><h4>' + s.title + '</h4><p>' + s.desc + '</p>';

  if (s.type === 'choice') {
    html += '<div class="guide-options">';
    s.options.forEach(o => {
      const sel = guide.answers[s.key] === o.value ? ' selected' : '';
      html += '<div class="guide-option' + sel + '" data-value="' + o.value + '">' + o.label + '<br><small style="font-weight:400;font-size:11px;color:#64748b;">' + o.desc + '</small></div>';
    });
    html += '</div>';
  } else if (s.type === 'keywordInput') {
    html += '<textarea id="guide-input-keyword" rows="4" placeholder="每行一个关键字，可输入多个&#10;如：&#10;张三&#10;李四&#10;王五" style="width:100%;box-sizing:border-box;padding:8px 12px;background:var(--bg-primary);border:1px solid var(--border);border-radius:6px;color:var(--text-primary);font-size:13px;font-family:var(--font-sans);outline:none;resize:vertical;">' + escapeHtml(guide.answers.keyword || '') + '</textarea>';
  } else if (s.type === 'sourceInput') {
    html += '<div class="guide-row">';
    html += '<div><label style="font-size:12px;font-weight:600;color:#475569;">文件路径</label><input type="text" id="guide-input-source-file" placeholder="选择或输入 Excel 文件路径..." value="' + escapeHtml(guide.answers.sourceFile || '') + '" /><button class="btn btn-small" id="guide-browse-source">📁 浏览</button></div>';
    html += '<div><label style="font-size:12px;font-weight:600;color:#475569;">工作表名（留空=遍历所有表）</label><input type="text" id="guide-input-source-sheet" placeholder="如: 1月" value="' + escapeHtml(guide.answers.sourceSheet || '') + '" /></div>';
    html += '<div><label style="font-size:12px;font-weight:600;color:#475569;">单元格范围</label><input type="text" id="guide-input-source-range" placeholder="如: G9:G10000" value="' + escapeHtml(guide.answers.sourceRange || '') + '" /></div>';
    html += '</div>';
  } else if (s.type === 'scopeInput') {
    html += '<div class="guide-row">';
    html += '<div><label style="font-size:12px;font-weight:600;color:#475569;">📂 搜索目录</label><input type="text" id="guide-input-search-dir" placeholder="选择或输入搜索目录..." value="' + escapeHtml(guide.answers.searchDir || '') + '" /><button class="btn btn-small" id="guide-browse-dir">📁 浏览</button></div>';
    html += '<div><label style="font-size:12px;font-weight:600;color:#475569;">📄 指定文件（可选，填了只搜该文件）</label><input type="text" id="guide-input-search-file" placeholder="指定 Excel 文件路径..." value="' + escapeHtml(guide.answers.searchFile || '') + '" /><button class="btn btn-small" id="guide-browse-file">📁 浏览</button></div>';
    html += '<div><label style="font-size:12px;font-weight:600;color:#475569;">📋 指定表（可选）</label><input type="text" id="guide-input-search-sheets" placeholder="表名: 7月份" value="' + escapeHtml(guide.answers.searchSheets || '') + '" /></div>';
    html += '<div><label style="font-size:12px;font-weight:600;color:#475569;">🎯 指定列（可选）</label><input type="text" id="guide-input-search-cols" placeholder="列名或字母: 姓名,A" value="' + escapeHtml(guide.answers.searchCols || '') + '" /></div>';
    html += '<div><label style="font-size:12px;font-weight:600;color:#475569;">⏬ 搜索深度</label><input type="number" id="guide-input-depth" value="' + (guide.answers.searchDepth || '1') + '" min="0" max="20" style="width:80px;" title="1=只搜根目录，2=进一层子文件夹，0=不限" /></div>';
    html += '</div>';
  } else if (s.type === 'aggregateInput') {
    html += '<div><label style="font-size:12px;font-weight:600;color:#475569;">➕ 求和字段（逗号分隔）</label><input type="text" id="guide-input-sum-fields" placeholder="如: 红会金额,押金" value="' + escapeHtml(guide.answers.sumFields || '') + '" /></div>';
    html += '<div><label style="font-size:12px;font-weight:600;color:#475569;">🔢 去重统计字段（逗号分隔）</label><input type="text" id="guide-input-distinct-fields" placeholder="如: 姓名,身份证号" value="' + escapeHtml(guide.answers.distinctFields || '') + '" /></div>';
    html += '<div><label style="font-size:12px;font-weight:600;color:#475569;">Σ 合计字段（求和字段的子集）</label><input type="text" id="guide-input-total-fields" placeholder="如: 红会金额,押金" value="' + escapeHtml(guide.answers.totalFields || '') + '" /></div>';
  } else if (s.type === 'linkInput') {
    html += '<div class="guide-row">';
    html += '<div><label style="font-size:12px;font-weight:600;color:#475569;">🔗 源关联列</label><input type="text" id="guide-input-link-source" placeholder="源文件列: K 或 联系电话" value="' + escapeHtml(guide.answers.linkSourceCol || '') + '" /></div>';
    html += '<div><label style="font-size:12px;font-weight:600;color:#475569;">🔗 范围关联列</label><input type="text" id="guide-input-link-target" placeholder="命中行列: G 或 联系电话" value="' + escapeHtml(guide.answers.linkTargetCol || '') + '" /></div>';
    html += '<div><label style="font-size:12px;font-weight:600;color:#475569;">相似阈值</label><input type="number" id="guide-input-link-threshold" value="' + (guide.answers.linkThreshold || '0.5') + '" min="0" max="1" step="0.1" style="width:70px;" title="电话号自动容错1-2位，不受此值影响" /></div>';
    html += '</div><p style="font-size:11px;color:#94a3b8;margin:8px 0 0 0;">电话号自动容错1-2位 / 地址类看公共子串占比（填了关联列才生效，留空则跳过）</p>';
  } else if (s.type === 'confirm') {
    const a = guide.answers;
    html += '<div class="guide-summary">';
    if (a.searchType === 'single') {
    const kws = (a.keyword || '').split('\n').map(s => s.trim()).filter(s => s.length > 0);
    html += '<div>🔍 关键字（' + kws.length + ' 个）：<strong>' + escapeHtml(kws.join('、')) + '</strong></div>';
    } else {
      html += '<div>📋 源文件：<strong>' + escapeHtml(a.sourceFile) + '</strong> · 表 <strong>' + (a.sourceSheet || '全部') + '</strong> · 范围 <strong>' + (a.sourceRange || '') + '</strong></div>';
    }
    if (a.searchFile?.trim()) {
      html += '<div>📄 指定文件：<strong>' + escapeHtml(a.searchFile) + '</strong></div>';
    } else {
      html += '<div>📂 搜索目录：<strong>' + escapeHtml(a.searchDir) + '</strong></div>';
    }
    if (a.searchSheets) html += '<div>📋 指定表：<strong>' + escapeHtml(a.searchSheets) + '</strong></div>';
    if (a.searchCols) html += '<div>🎯 指定列：<strong>' + escapeHtml(a.searchCols) + '</strong></div>';
    html += '<div>📊 模式：<strong>' + ({ presence:'判断是否出现', count:'统计出现次数', aggregate:'聚合统计', search:'普通搜索' }[a.mode] || '普通搜索') + '</strong></div>';
    html += '<div>⏬ 搜索深度：<strong>' + (a.searchDepth === '0' ? '不限' : (a.searchDepth || '1')) + '</strong></div>';
    if (a.linkSourceCol || a.linkTargetCol) {
      html += '<div>🔗 关联校验：<strong>' + escapeHtml(a.linkSourceCol || '(未填)') + ' → ' + escapeHtml(a.linkTargetCol || '(未填)') + '</strong>，阈值 <strong>' + (a.linkThreshold || '0.5') + '</strong></div>';
    }
    html += '</div>';
  } else if (s.type === 'results') {
    const r = guide.answers._results;
    if (!r) {
      html += '<p style="color:#94a3b8;text-align:center;padding:30px 0;">尚未搜索</p>';
    } else if (r.loading) {
      html += '<div style="text-align:center;padding:20px 0;"><div style="display:inline-block;width:32px;height:32px;border:3px solid #e2e8f0;border-top-color:#0284c7;border-radius:50%;animation:spin 0.8s linear infinite;"></div><p style="color:#64748b;margin-top:12px;">🔍 搜索中，请稍候...</p></div>';
    } else if (r.error) {
      html += '<div style="background:#fef2f2;border:1px solid #fca5a5;border-radius:8px;padding:14px;color:#991b1b;">❌ 搜索出错：' + escapeHtml(r.error) + '</div>';
    } else if (r.data) {
      const d = r.data;
      // 通用顶部栏：导出 + 去重切换
      const dedupChecked = guide.answers._dedupKeywords === true;
      html += '<div style="display:flex;align-items:center;gap:8px;margin-bottom:8px;flex-wrap:wrap;">';
      html += '<span style="font-size:13px;color:#475569;">共 <strong>' + (d.presence?.length || d.counts?.length || d.aggregations?.length || d.stats?.exact_matches || 0) + '</strong> 条</span>';
      html += '<button id="guide-export-btn" class="btn btn-small" style="margin-left:auto;">📥 导出 Excel</button>';
      html += '<label style="font-size:12px;display:flex;align-items:center;gap:4px;cursor:pointer;"><input type="checkbox" id="guide-dedup-check" ' + (dedupChecked ? 'checked' : '') + ' />去重</label></div>';
      html += '<div style="max-height:400px;overflow-y:auto;border:1px solid #e2e8f0;border-radius:8px;padding:8px;">';
      if (d.presence_mode && d.presence) {
        html += '<table class="excel-table"><thead><tr><th>字段</th><th>是否出现</th></tr></thead><tbody>';
        for (const p of d.presence) {
          const ok = p.present === '是';
          html += '<tr><td>' + escapeHtml(p.keyword) + '</td><td style="color:' + (ok?'#059669':'#dc2626') + ';font-weight:bold">' + p.present + '</td></tr>';
        }
        html += '</tbody></table>';
      } else if (d.count_mode && d.counts) {
        html += '<div style="margin-bottom:8px;font-size:13px;color:#475569;">共 <strong>' + d.counts.length + '</strong> 个字段</div>';
        html += '<table class="excel-table"><thead><tr><th>字段</th><th>次数</th></tr></thead><tbody>';
        for (const c of d.counts) {
          html += '<tr><td>' + escapeHtml(c.keyword) + '</td><td style="font-weight:bold">' + c.count + '</td></tr>';
        }
        html += '</tbody></table>';
      } else if (d.aggregate_mode && d.aggregations) {
        html += '<div style="margin-bottom:8px;font-size:13px;color:#475569;">共 <strong>' + d.aggregations.length + '</strong> 个关键字</div>';
        for (const ag of d.aggregations) {
          html += '<div style="margin:8px 0;font-weight:600;color:#0f172a;">📊 ' + escapeHtml(ag.keyword) + '</div>';
          if (ag.sums && ag.sums.length > 0) {
            html += '<table class="excel-table"><thead><tr><th>字段</th><th>求和</th><th>数值个数</th></tr></thead><tbody>';
            for (const s of ag.sums) {
              html += '<tr><td>' + escapeHtml(s.field) + '</td><td style="font-weight:bold;color:#0284c7;">' + (typeof s.sum === 'number' ? s.sum.toFixed(2) : s.sum) + '</td><td>' + s.count + '</td></tr>';
            }
            html += '</tbody></table>';
          }
          if (ag.distinct_counts && ag.distinct_counts.length > 0) {
            html += '<table class="excel-table" style="margin-top:4px;"><thead><tr><th>字段</th><th>种类数</th><th>非空总数</th></tr></thead><tbody>';
            for (const d2 of ag.distinct_counts) {
              html += '<tr><td>' + escapeHtml(d2.field) + '</td><td style="font-weight:bold;color:#059669;">' + d2.distinct_count + '</td><td>' + d2.total_count + '</td></tr>';
            }
            html += '</tbody></table>';
          }
          if (ag.grand_total) {
            html += '<div style="margin-top:4px;padding:6px 10px;background:#f0fdf4;border-radius:6px;font-size:13px;font-weight:600;">Σ 合计：<span style="color:#dc2626;">' + (typeof ag.grand_total.total === 'number' ? ag.grand_total.total.toFixed(2) : ag.grand_total.total) + '</span></div>';
          }
        }
      } else {
        // 普通搜索：汇总方式切换 + 完整表格
        // 【注意】数据源兼容：普通搜索返回 multi_results，批量搜索返回 batch_results
        const mode = guide.answers._summaryMode || "original";
        html += '<div style="display:flex;align-items:center;gap:8px;margin-bottom:4px;"><span style="font-size:12px;color:#475569;">📋 汇总方式</span>';
        html += '<select id="guide-summary-mode" style="padding:2px 6px;border:1px solid #d1d5db;border-radius:4px;font-size:12px;">';
        html += '<option value="merged"' + (mode==='merged'?' selected':'') + '>汇总模式</option>';
        html += '<option value="original"' + (mode==='original'?' selected':'') + '>原表模式</option></select></div>';
        const resultsList = d.multi_results || d.batch_results;
        if (resultsList) {
          for (const mr of resultsList) {
            const exact = mr.exact_results || [];
            if (exact.length > 0) {
              html += '<div style="margin:6px 0;font-weight:600;font-size:13px;">🔍 关键字：<mark>' + escapeHtml(mr.keyword || '') + '</mark></div>';
              const tempDiv = document.createElement('div');
              let table;
              if (mode === 'original') {
                table = buildOriginalTables(exact);
              } else {
                table = buildExcelTable(exact);
              }
              tempDiv.appendChild(table);
              html += tempDiv.innerHTML;
            }
          }
        }
      }
      html += '</div>'; // 关闭可滚动区
      html += '<div style="margin-top:12px;font-size:12px;color:#94a3b8;">⏱ 耗时 ' + ((d.stats?.elapsed_ms || 0) / 1000).toFixed(2) + ' 秒</div>';
    }
  }

  html += '</div>';
  content.innerHTML = html;

  // 绑定事件
  if (s.type === 'choice') {
    content.querySelectorAll('.guide-option').forEach(el => {
      el.addEventListener('click', () => {
        content.querySelectorAll('.guide-option').forEach(opt => opt.classList.remove('selected'));
        el.classList.add('selected');
        guide.answers[s.key] = el.dataset.value;
      });
    });
  }

  if (s.type === 'keywordInput') {
    const inp = document.getElementById('guide-input-keyword');
    if (inp) inp.addEventListener('input', () => guide.answers.keyword = inp.value);
  }

  if (s.type === 'sourceInput') {
    ['sourceFile', 'sourceSheet', 'sourceRange'].forEach(k => {
      const el = document.getElementById('guide-input-' + k.replace(/([A-Z])/g, '-$1').toLowerCase());
      if (el) el.addEventListener('input', () => { guide.answers[k] = el.value; });
    });
    const browseBtn = document.getElementById('guide-browse-source');
    if (browseBtn) {
      browseBtn.addEventListener('click', async () => {
        const selected = await invoke('plugin:dialog|open', { options: { title: '选择源 Excel 文件' } });
        if (selected) {
          document.getElementById('guide-input-source-file').value = selected;
          guide.answers.sourceFile = selected;
        }
      });
    }
  }

  if (s.type === 'scopeInput') {
    ['searchDir', 'searchCols', 'searchSheets', 'searchFile'].forEach(k => {
      const el = document.getElementById('guide-input-' + k.replace(/([A-Z])/g, '-$1').toLowerCase());
      if (el) el.addEventListener('input', () => { guide.answers[k] = el.value; });
    });
    const depthEl = document.getElementById('guide-input-depth');
    if (depthEl) depthEl.addEventListener('input', () => { guide.answers.searchDepth = depthEl.value; });
    const browseBtn = document.getElementById('guide-browse-dir');
    if (browseBtn) {
      browseBtn.addEventListener('click', async () => {
        const selected = await invoke('plugin:dialog|open', { options: { directory: true, title: '选择搜索目录' } });
        if (selected) {
          document.getElementById('guide-input-search-dir').value = selected;
          guide.answers.searchDir = selected;
        }
      });
    }
    const browseFileBtn = document.getElementById('guide-browse-file');
    if (browseFileBtn) {
      browseFileBtn.addEventListener('click', async () => {
        const selected = await invoke('plugin:dialog|open', { options: { title: '选择 Excel 文件' } });
        if (selected) {
          document.getElementById('guide-input-search-file').value = selected;
          guide.answers.searchFile = selected;
        }
      });
    }
  }

  if (s.type === 'aggregateInput') {
    ['sumFields', 'distinctFields', 'totalFields'].forEach(k => {
      const el = document.getElementById('guide-input-' + k.replace(/([A-Z])/g, '-$1').toLowerCase());
      if (el) el.addEventListener('input', () => { guide.answers[k] = el.value; });
    });
  }

  if (s.type === 'linkInput') {
    ['linkSourceCol', 'linkTargetCol'].forEach(k => {
      const el = document.getElementById('guide-input-' + k.replace(/([A-Z])/g, '-$1').toLowerCase());
      if (el) el.addEventListener('input', () => { guide.answers[k] = el.value; });
    });
    const thresh = document.getElementById('guide-input-link-threshold');
    if (thresh) thresh.addEventListener('input', () => { guide.answers.linkThreshold = thresh.value; });
  }

  // 搜索结果页的汇总方式切换 + 导出 + 去重
  if (s.type === 'results') {
    const sel = document.getElementById('guide-summary-mode');
    if (sel) {
      sel.addEventListener('change', () => {
        guide.answers._summaryMode = sel.value;
        renderGuide();
      });
    }
    const dedupChk = document.getElementById('guide-dedup-check');
    if (dedupChk) {
      dedupChk.addEventListener('change', () => {
        guide.answers._dedupKeywords = dedupChk.checked;
        // 重新搜索（用新的去重设置）
        guide.runSearch();
      });
    }
    const btn = document.getElementById('guide-export-btn');
    if (btn) {
      btn.addEventListener('click', async () => {
        const r = guide.answers._results;
        if (!r || !r.data) return;
        const d = r.data;
        try {
          statusText.textContent = '📥 正在导出...';
          const selected = await invoke('plugin:dialog|save', {
            options: { title: '保存 Excel 文件', defaultPath: '搜索结果.xlsx', filters: [{ name: 'Excel 文件', extensions: ['xlsx'] }] }
          });
          if (!selected) { statusText.textContent = '已取消导出'; return; }
          if (d.presence_mode) {
            await invoke('export_presence', { presence: d.presence, outputPath: selected });
          } else if (d.count_mode) {
            await invoke('export_count', { counts: d.counts, outputPath: selected });
          } else if (d.aggregate_mode) {
            await invoke('export_aggregate', { aggregations: d.aggregations, outputPath: selected });
          } else {
            const src = d.multi_results || d.batch_results || [];
            const allExact = src.flatMap ? src.flatMap(mr => mr.exact_results || []) : [];
            const allAssoc = src.flatMap ? src.flatMap(mr => mr.associative_results || []) : [];
            await invoke('export_excel', {
              exactResults: allExact, associativeResults: allAssoc, outputPath: selected,
              keyword: '搜索', originalMode: (guide.answers._summaryMode || 'merged') === 'original'
            });
          }
          statusText.textContent = '✅ 已导出';
        } catch (e) { statusText.textContent = `❌ 导出失败: ${e}`; }
      });
    }
  }
}

function updateGuideNav() {
  const s = guide.steps[guide.step];
  if (!s) return;
  const prevBtn = document.getElementById('guide-prev');
  const nextBtn = document.getElementById('guide-next');
  const skipBtn = document.getElementById('guide-skip');
  const resetBtn = document.getElementById('guide-reset');
  const isResults = s.type === 'results';
  const isConfirm = s.type === 'confirm';
  prevBtn.style.visibility = (guide.step > 0) ? 'visible' : 'hidden';
  resetBtn.style.visibility = (guide.step > 0 && !isResults) ? 'visible' : 'hidden';
  nextBtn.style.display = isResults ? 'none' : '';
  nextBtn.textContent = isConfirm ? '🚀 开始搜索' : '下一步 ➡';
  skipBtn.style.visibility = 'visible';
  skipBtn.textContent = '跳过';
  skipBtn.onclick = () => guide.skip();
}

// 引导模式切换

// 上一步/下一步/重新开始
document.getElementById('guide-prev').addEventListener('click', () => guide.prev());
document.getElementById('guide-next').addEventListener('click', () => guide.next());
document.getElementById('guide-reset').addEventListener('click', () => {
  if (confirm('确定要清空所有已填条件，重新开始吗？')) guide.reset();
});