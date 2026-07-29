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
const tabText = document.getElementById('tab-text');
const tabExcel = document.getElementById('tab-excel');
const panelText = document.getElementById('search-panel-text');
const panelExcel = document.getElementById('search-panel-excel');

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

tabExcel.addEventListener('click', () => {
  currentMode = 'excel';
  tabExcel.classList.add('active');
  tabText.classList.remove('active');
  panelExcel.style.display = 'block';
  panelText.style.display = 'none';
  // 用 data-mode 让 CSS 统一控制 results-panel 子元素显隐
  document.getElementById('results-panel').dataset.mode = 'excel';
  statusText.textContent = '就绪 - 输入关键字搜索 Excel';
  statusStats.textContent = '';
});

tabText.addEventListener('click', () => {
  currentMode = 'text';
  tabText.classList.add('active');
  tabExcel.classList.remove('active');
  panelText.style.display = 'block';
  panelExcel.style.display = 'none';
  document.getElementById('results-panel').dataset.mode = 'text';
  statusText.textContent = '就绪 - 输入关键字开始搜索';
  statusStats.textContent = '';
});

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
    search_depth: parseInt(inputSearchDepth.value, 10) || 1,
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
    search_depth: parseInt(inputSearchDepth.value, 10) || 1,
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

statusText.textContent = '就绪 - 输入关键字搜索 Excel';
console.log('Flash Searcher v1.8 已加载');