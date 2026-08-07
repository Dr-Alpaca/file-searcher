// ============================================================
// 文件关键字检索工具 - 前端交互逻辑
// ============================================================

const { invoke } = window.__TAURI__.core;
const { listen } = window.__TAURI__.event;

// 全局错误可视化：分离窗口里 JS 出错时，直接把错误显示到窗口顶部工具条
// （避免 DevTools 打不开时"白屏 + 无提示"无法排查）
window.addEventListener('error', (e) => {
  const bar = document.getElementById('detach-bar');
  if (bar && bar.style.display !== 'none') {
    const title = bar.querySelector('.detach-bar-title');
    if (title) title.textContent = '✕ JS错误: ' + (e.message || e.error || e);
  }
});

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
const guidePanel = document.getElementById('guide-panel');
const panelExcel = document.getElementById('search-panel-excel');
const panelText = document.getElementById('search-panel-text');
const panelAnalyze = document.getElementById('analyze-panel');
const panelAssistant = document.getElementById('assistant-panel');
const panelRecommend = document.getElementById('recommend-panel');
const panelCenter = document.getElementById('center-panel');
const panelKb = document.getElementById('kb-panel');
const panelTemplate = document.getElementById('template-panel');
const panelSettings = document.getElementById('settings-panel');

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

// ============================================================
// 第二部分：程序状态
// ============================================================

let isSearching = false;
let currentMode = 'guide'; // guide | analyze | assistant | recommend | text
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

/** 添加一个目录输入行（输入框带自增 id，便于多标签存档恢复） */
let dirInputSeq = 0;
function addExcelDirInput(value = '') {
  const row = document.createElement('div');
  row.className = 'dir-input';
  const inputId = 'excel-dir-input-' + (++dirInputSeq);
  row.innerHTML = `
    <input type="text" id="${inputId}" placeholder="选择或输入目录路径..." value="${escapeHtml(value)}" />
    <button class="btn btn-small dir-browse-btn">▸ 浏览</button>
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
      statusText.textContent = '✕ 错误: ' + (e?.message || e);
    }
  });
  // 删除按钮
  row.querySelector('.dir-remove-btn').addEventListener('click', () => {
    row.remove();
  });
  excelDirList.appendChild(row);
}

btnAddExcelDir.addEventListener('click', () => addExcelDirInput());

// 清空所有索引（释放 AppData 磁盘空间）——顶部栏与高级模式共用
async function clearAllIndexes(triggerBtn) {
  if (!confirm('确定清空所有搜索索引吗？\n\n这会删除 AppData 中的全部索引库，下次搜索将重新构建。\n不影响你的 Excel 文件。')) return;
  try {
    if (triggerBtn) triggerBtn.disabled = true;
    statusText.textContent = '⌫ 正在清空索引...';
    const result = await invoke('clear_all_indexes');
    statusText.textContent = '✓ ' + result;
  } catch (e) {
    statusText.textContent = `✕ 清空失败: ${e}`;
  } finally {
    if (triggerBtn) triggerBtn.disabled = false;
  }
}
btnClearIndex.addEventListener('click', () => clearAllIndexes(btnClearIndex));

// ============================================================
// 第四部分：模式切换 + 多标签页（浏览器风格）
// ============================================================

// 左侧导航栏映射：面板 id -> 模式名
const sidebarItems = document.querySelectorAll('.sidebar-item');
const panelMap = {
  'guide-panel': 'guide',
  'analyze-panel': 'analyze',
  'assistant-panel': 'assistant',
  'recommend-panel': 'recommend',
  'template-panel': 'template',
  'kb-panel': 'kb',
  'center-panel': 'center',
  'search-panel-text': 'text',
  'settings-panel': 'settings',
};

// 每个模式的元信息（标签栏 / 新建菜单展示用）
const MODE_META = {
  guide:     { name: '查询模式', icon: '⌖', panel: guidePanel },
  analyze:   { name: '分析模式', icon: '▤', panel: panelAnalyze },
  assistant: { name: '智能模式', icon: '✳', panel: panelAssistant },
  recommend: { name: '建议模式', icon: '✦', panel: panelRecommend },
  template:  { name: '模板模式', icon: '▦', panel: panelTemplate },
  center:    { name: '结果中心', icon: '≡', panel: panelCenter },
  kb:        { name: '知识库', icon: '⌘', panel: panelKb },
  text:      { name: '文本搜索', icon: '¶', panel: panelText },
  settings:  { name: '设置', icon: '⚙︎', panel: panelSettings },
};

// ---- 多标签页状态：tabs 记录所有标签，每个标签 = { id, mode, state } ----
// 支持"同一个模式开多个标签"（如两个查询搜索）：面板 DOM 是单实例，
// 切换标签时把当前标签的表单/结果"存档"进 state，再"读档"目标标签。
const tabListEl = document.getElementById('tab-list');
const tabAddEl = document.getElementById('tab-add');
const tabMenuEl = document.getElementById('tab-menu');
const tabs = [];          // [{ id, mode, state }]，state 为 null 表示全新标签
let nextTabId = 1;
let activeTabId = null;   // 当前激活的标签 id

// 每个模式的结果容器：切换标签时把这些盒子的内容整体"搬走/搬回"（保留事件绑定）
const MODE_RESULT_BOXES = {
  text:      ['results-list'],
  analyze:   [],
  assistant: ['assistant-result'],
  recommend: ['rec-result'],
  template:  [],
  center:    [],
};

/** 计算标签显示名：有自定义标题用自定义标题，否则 模式名(+序号) */
function tabDisplayName(tab) {
  if (tab.title) return tab.title;
  const meta = MODE_META[tab.mode];
  const siblings = tabs.filter(t => t.mode === tab.mode);
  if (siblings.length > 1) {
    return meta.name + ' (' + (siblings.indexOf(tab) + 1) + ')';
  }
  return meta.name;
}

/** 渲染标签栏（同模式多标签时标题加序号：查询模式 / 查询模式 (2)） */
function renderTabs() {
  tabListEl.innerHTML = '';
  for (const tab of tabs) {
    const meta = MODE_META[tab.mode];
    const btn = document.createElement('div');
    btn.className = 'tab-item' + (tab.id === activeTabId ? ' active' : '');
    btn.dataset.tabId = tab.id;
    btn.title = tab.title ? tab.title + '（' + meta.name + '）' : meta.name;

    // 图标
    const icon = document.createElement('span');
    icon.className = 'tab-icon';
    icon.textContent = meta.icon;
    btn.appendChild(icon);

    // 标题：双击即可重命名（变成输入框，回车/失焦保存，Esc 取消）。
    // 注意：dblclick 监听挂在 btn 而非 label 上——拖拽时 setPointerCapture
    // 会把 click/dblclick 的 target 重定向到 .tab-item，label 收不到 dblclick。
    const label = document.createElement('span');
    label.className = 'tab-label';
    label.textContent = tabDisplayName(tab);
    label.title = '双击可重命名标签';
    btn.appendChild(label);

    // 双击标签进入重命名（放在 btn 上：pointer capture 后 dblclick target 是 btn 而非 label）
    btn.addEventListener('dblclick', (e) => {
      if (e.target.closest('.tab-close')) return;   // 双击关闭按钮不进入重命名
      e.stopPropagation();
      startRename(tab.id);
    });

    // 关闭按钮（至少保留一个标签时才有）
    if (tabs.length > 1) {
      const close = document.createElement('span');
      close.className = 'tab-close';
      close.title = '关闭标签页';
      close.textContent = '×';
      btn.appendChild(close);
    }

    btn.addEventListener('click', (e) => {
      if (suppressTabClick) { suppressTabClick = false; return; }   // 拖拽结束后的残留 click 不触发切换
      if (e.target.classList.contains('tab-close')) {
        closeTab(tab.id);   // 点 × 关闭标签
      } else if (!e.target.classList.contains('tab-rename-input')) {
        focusTab(tab.id);   // 点标签其它区域切换
      }
    });

    // 鼠标拖拽排序（浏览器式：幽灵标签 + 让位动画）：
    // pointerdown 记录起点 → 移动超 5px 进入拖拽 → 幽灵跟随鼠标、其它标签 transform 让位
    // → 松手一次性重排落定（期间 DOM 顺序不变，保证动画丝滑）
    btn.addEventListener('pointerdown', (e) => {
      if (e.button !== 0) return;                                  // 只响应左键
      if (e.target.closest('.tab-close')) return;                  // 点关闭按钮不拖
      if (renamingInput && renamingInput.dataset.tabId === String(tab.id)) return;  // 重命名中不拖
      e.preventDefault();                                          // 防止拖拽时选中文字
      try { btn.setPointerCapture(e.pointerId); } catch (_) {}     // 捕获指针：拖出窗口也能收到事件
      const startX = e.clientX, startY = e.clientY;
      const cleanup = () => {
        btn.removeEventListener('pointermove', onMove);
        btn.removeEventListener('pointerup', onUp);
        btn.removeEventListener('pointercancel', onUp);
        document.removeEventListener('keydown', onKey);
      };
      const onMove = (ev) => {
        if (ev.pointerId !== e.pointerId) return;
        const dx = ev.clientX - startX, dy = ev.clientY - startY;
        if (!dragState) {
          if (dx * dx + dy * dy < 0) return;                       // 阈值 0：按下立即进入拖拽
          beginTabDrag(tab.id, startX, startY);
          if (!dragState) return;
        }
        updateTabDrag(ev.clientX, ev.clientY);
      };
      const onUp = (ev) => {
        if (ev.pointerId !== e.pointerId) return;
        cleanup();
        finishTabDrag();
      };
      const onKey = (ev) => {
        if (ev.key === 'Escape') { cleanup(); cancelTabDrag(); }   // Esc 取消拖拽
      };
      btn.addEventListener('pointermove', onMove);
      btn.addEventListener('pointerup', onUp);
      btn.addEventListener('pointercancel', onUp);
      document.addEventListener('keydown', onKey);
    });
    tabListEl.appendChild(btn);
  }
}

// ---- 标签拖拽排序状态（幽灵标签 + 让位动画，参考 Chrome 标签拖拽交互） ----
let dragState = null;        // { tabId, rects, fromIndex, targetIndex, ghost, offsetX, offsetY, lastX, lastY, raf, detaching }
let suppressTabClick = false; // 拖拽结束后丢弃一次残留 click

// 拖出阈值：鼠标比标签栏顶部高出这么多像素，就进入"拖出为新窗口"预备状态
const DETACH_DRAG_THRESHOLD = 30;

/** 进入拖拽：建幽灵标签、记录各标签原始布局，DOM 顺序保持不动 */
function beginTabDrag(tabId, startX, startY) {
  const dragEl = tabListEl.querySelector('[data-tab-id="' + tabId + '"]');
  const tab = tabs.find(t => t.id === tabId);
  if (!dragEl || !tab) return;
  const listLeft = tabListEl.getBoundingClientRect().left;
  const scroll0 = tabListEl.scrollLeft;
  const items = Array.from(tabListEl.querySelectorAll('.tab-item'));
  // baseLeft：标签在"未滚动"时的视口 X（scroll 无关，滚动时槽位 = baseLeft + scrollLeft）
  const rects = items.map((el) => {
    const r = el.getBoundingClientRect();
    return { el, width: r.width, height: r.height, baseLeft: listLeft + el.offsetLeft - scroll0 };
  });
  const fromIndex = items.indexOf(dragEl);
  if (fromIndex < 0) return;

  // 幽灵标签：悬浮跟随鼠标的半透明浮层（Chrome 拖标签时那种"拎起来"的感觉）
  const ghost = document.createElement('div');
  ghost.className = 'tab-ghost';
  const icon = dragEl.querySelector('.tab-icon');
  ghost.innerHTML = icon ? icon.outerHTML : '';
  const gLabel = document.createElement('span');
  gLabel.className = 'tab-label';
  gLabel.textContent = tabDisplayName(tab);
  ghost.appendChild(gLabel);
  ghost.style.width = rects[fromIndex].width + 'px';
  ghost.style.height = rects[fromIndex].height + 'px';
  document.body.appendChild(ghost);

  tabListEl.classList.add('dragging');
  dragEl.classList.add('dragging');
  document.body.classList.add('tab-dragging');                     // 拖拽期间全局禁止选中文字

  dragState = {
    tabId, rects, fromIndex, targetIndex: fromIndex, ghost,
    offsetX: startX - (rects[fromIndex].baseLeft + tabListEl.scrollLeft),
    offsetY: startY - dragEl.getBoundingClientRect().top,
    lastX: startX, lastY: startY, raf: 0,
  };
  updateTabDrag(startX, startY);
  startTabDragAutoScroll();
}

/** 拖拽中：幽灵跟随鼠标 + 计算目标槽位 + 让其它标签用 transform 平滑让位 */
function updateTabDrag(x, y) {
  const d = dragState;
  if (!d) return;
  d.lastX = x; d.lastY = y;
  d.ghost.style.transform = 'translate(' + (x - d.offsetX) + 'px,' + (y - d.offsetY) + 'px) scale(1.04)';

  // 拖出判定：鼠标明显高出标签栏顶部（30px 以上）→ 进入"拖出为新窗口"预备
  const tabBarTop = tabListEl.getBoundingClientRect().top;
  const detaching = shouldDetachTab(y, tabBarTop, DETACH_DRAG_THRESHOLD);
  if (detaching !== d.detaching) {
    d.detaching = detaching;
    d.ghost.classList.toggle('detaching', detaching);
    if (!detaching) { d.targetIndex = d.fromIndex; applyTabTransforms(); }  // 回到标签栏：恢复让位
  }
  if (detaching) {
    d.rects.forEach(r => { r.el.style.transform = ''; });   // 拖出预备：其它标签复位
    return;
  }

  // 目标槽位：光标越过哪个标签的中线，就插到哪个位置
  const scroll = tabListEl.scrollLeft;
  let target = d.rects.length - 1;
  for (let i = 0; i < d.rects.length; i++) {
    if (x < d.rects[i].baseLeft + scroll + d.rects[i].width / 2) { target = i; break; }
  }
  if (target === d.targetIndex) return;
  d.targetIndex = target;
  applyTabTransforms();
}

/** 纯函数：按最终槽位给每个标签算精确位移（宽度不同也落位准确，松手无跳变）。
 *  baseLefts：各标签原始左缘（scroll 无关）；widths：各标签宽度；
 *  fromIndex：被拖标签原始下标；targetIndex：目标槽位；gap：标签间距。
 *  返回与标签一一对应的 translateX 位移数组。 */
function computeTabDragShifts(baseLefts, widths, fromIndex, targetIndex, gap) {
  const n = baseLefts.length;
  const wd = widths[fromIndex];
  const shifts = new Array(n).fill(0);
  for (let j = 0; j < n; j++) {
    if (j === fromIndex) {
      // 被拖标签：直接滑到目标槽位（目标槽位 = 目标标签原来的位置）
      shifts[j] = targetIndex < fromIndex
        ? baseLefts[targetIndex] - baseLefts[fromIndex]
        : targetIndex > fromIndex
          ? baseLefts[targetIndex] + widths[targetIndex] - wd - baseLefts[fromIndex]
          : 0;
    } else if (j < fromIndex && j >= targetIndex) {
      shifts[j] = wd + gap;                        // 往左拖：右侧标签让位
    } else if (j > fromIndex && j <= targetIndex) {
      shifts[j] = -(wd + gap);                     // 往右拖：左侧标签让位
    }
  }
  return shifts;
}

/** 让位动画：按最终槽位给每个标签算精确位移（宽度不同也落位准确，松手无跳变） */
function applyTabTransforms() {
  const d = dragState;
  const shifts = computeTabDragShifts(
    d.rects.map(r => r.baseLeft),
    d.rects.map(r => r.width),
    d.fromIndex, d.targetIndex, 2                     // 2 = #tab-list 的 gap
  );
  for (let j = 0; j < d.rects.length; j++) {
    d.rects[j].el.style.transform = shifts[j] ? 'translateX(' + shifts[j] + 'px)' : '';
  }
}

/** 纯函数：拖拽落定后的最终顺序（把 fromIndex 的元素移到 targetIndex） */
function computeTabDragOrder(ids, fromIndex, targetIndex) {
  const ordered = ids.slice();
  const [moved] = ordered.splice(fromIndex, 1);
  ordered.splice(targetIndex, 0, moved);
  return ordered;
}

/** 松手：按最终槽位一次性重排 tabs 数组并重建 DOM（标签已停在目标位置，视觉无缝） */
function finishTabDrag() {
  const d = dragState;
  if (!d) return;
  dragState = null;
  stopTabDragAutoScroll();
  if (d.ghost && d.ghost.parentNode) d.ghost.parentNode.removeChild(d.ghost);
  tabListEl.classList.remove('dragging');
  document.body.classList.remove('tab-dragging');
  d.rects.forEach(r => { r.el.style.transform = ''; });
  const draggingEl = tabListEl.querySelector('.tab-item.dragging');
  if (draggingEl) draggingEl.classList.remove('dragging');
  // 拖出预备状态松手：把标签拉成新窗口（浏览器式 tear-off tab）
  if (d.detaching) {
    suppressTabClick = true;   // 丢弃拖出后的残留 click，避免误切换
    detachTabToNewWindow(d.tabId);
    return;
  }
  if (d.targetIndex !== d.fromIndex) {
    const ordered = computeTabDragOrder(
      d.rects.map(r => parseInt(r.el.dataset.tabId, 10)),
      d.fromIndex, d.targetIndex
    );
    const byId = new Map(tabs.map(t => [t.id, t]));
    tabs.length = 0;
    for (const id of ordered) {
      const t = byId.get(id);
      if (t) tabs.push(t);
    }
    suppressTabClick = true;                       // 丢弃拖拽后的残留 click
    renderTabs();
  }
}

/** Esc 取消拖拽：撤销所有让位位移，顺序保持不变 */
function cancelTabDrag() {
  const d = dragState;
  if (!d) return;
  dragState = null;
  stopTabDragAutoScroll();
  if (d.ghost && d.ghost.parentNode) d.ghost.parentNode.removeChild(d.ghost);
  tabListEl.classList.remove('dragging');
  document.body.classList.remove('tab-dragging');
  d.rects.forEach(r => { r.el.style.transform = ''; });
  const draggingEl = tabListEl.querySelector('.tab-item.dragging');
  if (draggingEl) draggingEl.classList.remove('dragging');
}

/** 拖到标签栏左右边缘时自动滚动（Chrome 标签条同款行为） */
function startTabDragAutoScroll() {
  const d = dragState;
  if (!d || d.raf) return;
  const tick = () => {
    const cur = dragState;
    if (!cur) return;
    if (cur.detaching) return;                     // 拖出预备：不做标签栏自动滚动
    const rect = tabListEl.getBoundingClientRect();
    let v = 0;
    if (cur.lastX < rect.left + 56) v = -Math.max(6, Math.round((rect.left + 56 - cur.lastX) * 0.4));
    else if (cur.lastX > rect.right - 56) v = Math.max(6, Math.round((cur.lastX - (rect.right - 56)) * 0.4));
    if (v) {
      tabListEl.scrollLeft += v;                   // 滚动后槽位变了，重算目标并刷新让位
      updateTabDrag(cur.lastX, cur.lastY);
    }
    cur.raf = requestAnimationFrame(tick);
  };
  d.raf = requestAnimationFrame(tick);
}

function stopTabDragAutoScroll() {
  const d = dragState;
  if (d && d.raf) { cancelAnimationFrame(d.raf); d.raf = 0; }
}

// ============================================================
// 标签拖出成新窗口 / 塞回主窗口（浏览器式 tear-off tab）
// ============================================================

/**
 * 把标签"表单配置"序列化成可跨窗口传输的 JSON（轻量迁移，v2.10 简化版）。
 *
 * 【为什么只迁表单、不迁结果】
 * 真实场景搜索结果可能非常大（几十万行），整包序列化（JSON.stringify + IPC
 * 传输 + 新窗口重新渲染）会把主窗口和新窗口都卡成空白。第一步只搬"标签身份"：
 * 模式、自定义标题、问答步骤与表单答案（剔除 _results）、面板表单控件值。
 * 结果让用户在新窗口重新执行（搜索本身有进度提示，且比传几十 MB 快得多）。
 */
function serializeTabStateForDetach(tab) {
  const s = tab.state || { mode: tab.mode };
  const out = { mode: tab.mode, title: tab.title || null, state: null };
  if (tab.id === activeTabId) {
    // 激活标签：面板正在编辑，直接从全局问答对象/面板控件读取（不深拷贝大结果）
    out.state = { mode: tab.mode };
    if (tab.mode === 'guide') {
      out.state.guide = { step: guide.step, answers: stripResultsFields(guide.answers) };
    } else if (tab.mode === 'analyze') {
      out.state.analyze = { step: analyzeGuide.step, answers: stripResultsFields(analyzeGuide.answers) };
    } else {
      out.state.controls = capturePanelControls(MODE_META[tab.mode].panel);
    }
  } else {
    // 非激活标签：用上次切走时存档的状态（同样剔除结果数据）
    out.state = { mode: s.mode, controls: s.controls };
    if (s.guide) out.state.guide = { step: s.guide.step, answers: stripResultsFields(s.guide.answers) };
    if (s.analyze) out.state.analyze = { step: s.analyze.step, answers: stripResultsFields(s.analyze.answers) };
  }
  return out;
}

/** 剔除问答答案里的搜索/分析结果（_results 可能巨大，不跨窗口迁移） */
function stripResultsFields(answers) {
  const out = {};
  for (const k of Object.keys(answers || {})) {
    if (k === '_results') continue;   // 结果数据留在原窗口，不随标签走
    out[k] = answers[k];
  }
  return out;
}

/** 纯函数：鼠标 y 是否高出标签栏顶部超过阈值（进入"拖出为新窗口"预备） */
function shouldDetachTab(y, tabBarTop, threshold) {
  return y < tabBarTop - threshold;
}

/** 分离成功后从主窗口移除该标签；若移空则新建一个默认标签 */
function removeTabAfterDetach(tabId) {
  const idx = tabs.findIndex(t => t.id === tabId);
  if (idx < 0) return;
  tabs.splice(idx, 1);
  if (activeTabId === tabId) {
    if (tabs.length) focusTab(tabs[Math.min(idx, tabs.length - 1)].id);
    else createTab('template');   // 主窗口不留空：自动补一个默认标签(智慧入口)
  } else {
    renderTabs();
  }
}

/** 拖出落定：序列化当前标签 → 调 Rust 创建新窗口 → 成功后从主窗口移除 */
async function detachTabToNewWindow(tabId) {
  const tab = tabs.find(t => t.id === tabId);
  if (!tab) return;
  if (!window.__TAURI__) { statusText.textContent = '⚠ 当前环境不支持分离窗口'; return; }
  try {
    const payload = serializeTabStateForDetach(tab);
    const label = 'detached-' + Date.now() + '-' + Math.floor(Math.random() * 100000);
    const win = window.__TAURI__.window.getCurrentWindow();
    let x = 60, y = 60, width = 1200, height = 800;
    try {
      const pos = await win.outerPosition();
      const size = await win.innerSize();
      x = Math.round(pos.x + 60); y = Math.round(pos.y + 60);
      width = Math.round(size.width); height = Math.round(size.height);
    } catch (_) { /* 拿不到窗口几何信息就用默认值 */ }
    statusText.textContent = '▭ 正在把标签分离为新窗口...';
    await window.__TAURI__.core.invoke('create_detached_window', { label, x, y, width, height, payload });
    removeTabAfterDetach(tabId);
    statusText.textContent = '✓ 已分离为新窗口，新窗口顶部可点「⇣ 并入主窗口」放回';
  } catch (e) {
    // 失败：把刚搬走的节点恢复回面板（若该标签仍是激活的）
    if (tab.id === activeTabId) restoreTabState(tab);
    statusText.textContent = '✕ 分离失败: ' + (e?.message || e);
  }
}

/** 分离窗口：把认领到的标签数据恢复成一个标签页 */
function restoreDetachedTab(payload) {
  const mode = (payload && MODE_META[payload.mode]) ? payload.mode : 'guide';
  // 复用启动时自动建的默认空标签（未填任何内容），避免残留一个空白标签
  let tab = (tabs.length === 1 && tabs[0].state === null) ? tabs[0] : null;
  if (tab) {
    tab.mode = mode;
    if (payload.title) tab.title = payload.title; else delete tab.title;
    tab.state = payload.state || null;
  } else {
    tab = createTab(mode);
    if (payload.title) tab.title = payload.title;
    tab.state = payload.state || null;
  }
  activeTabId = tab.id;
  if (currentMode !== mode) switchMode(mode);
  restoreTabState(tab);
  renderTabs();
  // 轻量迁移：表单已随标签过来，结果不搬（避免大 payload 卡死），提示用户重新执行
  statusText.textContent = '▭ 分离标签窗口已就绪（表单已迁移，结果请重新执行）';
}

/** 所有窗口启动时调用：主窗口注册合并监听；分离窗口认领数据 + 显示并入工具条 */
async function initDetachedWindow() {
  if (!window.__TAURI__) return;
  const win = window.__TAURI__.window.getCurrentWindow();
  const showErr = (msg) => {
    try {
      const bar = document.getElementById('detach-bar');
      if (bar) {
        bar.style.display = 'flex';
        const title = bar.querySelector('.detach-bar-title');
        if (title) title.textContent = '✕ ' + msg;
      }
    } catch (_) {}
    try { statusText.textContent = '✕ ' + msg; } catch (_) {}
    console.error('分离窗口错误:', msg);
  };
  try {
    if (win.label === 'main') {
      await setupMergeListener();
      return;
    }
    // 分离窗口：先显示工具条（用于报错可视化），再认领自己的标签数据
    const bar = document.getElementById('detach-bar');
    if (bar) {
      bar.style.display = 'flex';
      const title = bar.querySelector('.detach-bar-title');
      if (title) title.textContent = '⏳ 正在认领分离数据...';
    }
    const payload = await window.__TAURI__.core.invoke('claim_detached_payload', { label: win.label });
    if (payload && payload.mode) {
      restoreDetachedTab(payload);
      await showDetachToolbar(win, showErr);   // 等回执监听注册完成，避免浮空 Promise
    } else {
      // 没有可认领的数据（例如手动多开的窗口）：自动关掉
      showErr('没有可认领的分离数据，窗口即将关闭');
      await win.close();
    }
  } catch (e) {
    showErr('分离窗口初始化失败: ' + (e?.message || e));
  }
}

/** 主窗口：监听"并入主窗口"请求，恢复标签并回执 */
async function setupMergeListener() {
  try {
    await listen('merge-tab-request', async (event) => {
      const p = event.payload || {};
      const ack = async (ok) => {
        try { await window.__TAURI__.event.emit(ok ? 'merge-tab-accepted' : 'merge-tab-rejected', { label: p.windowLabel }); } catch (_) {}
      };
      try {
        if (!p.mode || !MODE_META[p.mode]) throw new Error('标签数据不完整');
        const tab = createTab(p.mode);
        if (p.title) tab.title = p.title;
        tab.state = p.state || null;
        restoreTabState(tab);
        renderTabs();   // 标题设置后再渲染一次，标签栏立即显示自定义标题
        await ack(true);
        statusText.textContent = '✓ 已把分离标签并入主窗口';
      } catch (e) {
        await ack(false);
        statusText.textContent = '✕ 并入失败: ' + (e?.message || e);
      }
    });
  } catch (e) {
    console.error('合并监听初始化失败:', e);
  }
}

/** 分离窗口：顶部工具条，点击"并入主窗口"把当前标签发回主窗口 */
async function showDetachToolbar(win, showErr) {
  const bar = document.getElementById('detach-bar');
  if (!bar) return;
  bar.style.display = 'flex';
  const btn = document.getElementById('detach-merge-btn');
  if (!btn) return;
  const errOut = showErr || ((msg) => { try { statusText.textContent = '✕ ' + msg; } catch (_) {} });
  const title = bar.querySelector('.detach-bar-title');
  if (title) title.textContent = '▭ 分离标签窗口';
  btn.addEventListener('click', async () => {
    if (btn.disabled) return;
    btn.disabled = true;
    btn.textContent = '⏳ 正在并入...';
    try {
      const tab = tabs.find(t => t.id === activeTabId) || tabs[0];
      const payload = serializeTabStateForDetach(tab);
      payload.windowLabel = win.label;
      await window.__TAURI__.event.emit('merge-tab-request', payload);
      // 等主窗口回执：accepted → 关闭本窗口；rejected → 恢复按钮
    } catch (e) {
      btn.disabled = false;
      btn.textContent = '⇣ 并入主窗口';
      errOut('并入失败: ' + (e?.message || e));
    }
  });
  // 主窗口确认并入成功后，本窗口自动关闭
  await listen('merge-tab-accepted', (event) => {
    if (event.payload && event.payload.label === win.label) win.close();
  });
  await listen('merge-tab-rejected', (event) => {
    if (event.payload && event.payload.label === win.label) {
      btn.disabled = false;
      btn.textContent = '⇣ 并入主窗口';
      // 序列化时把面板节点搬走过，回执失败要恢复回来
      const tab = tabs.find(t => t.id === activeTabId);
      if (tab) restoreTabState(tab);
    }
  });
}

/** 把 fromId 标签移动到 toId 标签的位置（浏览器式拖拽排序） */
function reorderTab(fromId, toId) {
  const from = tabs.findIndex(t => t.id === fromId);
  const to = tabs.findIndex(t => t.id === toId);
  if (from < 0 || to < 0 || from === to) return;
  const [moved] = tabs.splice(from, 1);
  tabs.splice(to, 0, moved);
  renderTabs();
}

// ---- 标签重命名 ----
let renamingTabId = null;   // 正在重命名的标签 id（null=没有）
let renamingInput = null;   // 当前重命名输入框元素

/** 双击标签文字进入重命名：文字变成输入框，回车/失焦保存，Esc 取消 */
function startRename(tabId) {
  commitRename();   // 先提交上一次没保存的重命名
  const tab = tabs.find(t => t.id === tabId);
  if (!tab) return;
  focusTab(tabId);  // 先激活该标签（可能触发 renderTabs，所以下面重新查 DOM）
  const btn = tabListEl.querySelector('[data-tab-id="' + tabId + '"]');
  const label = btn && btn.querySelector('.tab-label');
  if (!btn || !label) return;
  const input = document.createElement('input');
  input.className = 'tab-rename-input';
  input.value = tabDisplayName(tab);
  input.addEventListener('mousedown', (e) => e.stopPropagation());
  input.addEventListener('click', (e) => e.stopPropagation());
  input.addEventListener('keydown', (e) => {
    e.stopPropagation();
    if (e.key === 'Enter') { commitRename(); renderTabs(); }
    else if (e.key === 'Escape') { cancelRename(); }
  });
  input.addEventListener('blur', () => { commitRename(); renderTabs(); });
  label.replaceWith(input);
  renamingTabId = tabId;
  renamingInput = input;
  input.focus();
  input.select();
}

/** 保存重命名结果：自定义标题写进 tab.title，留空则恢复默认名 */
function commitRename() {
  if (renamingTabId == null) return;
  const tab = tabs.find(t => t.id === renamingTabId);
  const input = renamingInput;
  renamingTabId = null;
  renamingInput = null;
  if (!tab || !input) return;
  const value = input.value.trim();
  if (value) tab.title = value;
  else delete tab.title;
}

/** 取消重命名：丢弃输入内容，恢复原标题 */
function cancelRename() {
  renamingTabId = null;
  renamingInput = null;
  renderTabs();
}

/** 打开一个标签：该模式已有标签就聚焦它，否则新建（侧边栏/助手用） */
function openTab(mode) {
  if (!MODE_META[mode]) return;
  const existing = tabs.find(t => t.mode === mode);
  if (existing) { focusTab(existing.id); return; }
  createTab(mode);
}

/** 新建标签（允许与已开标签同模式——比如同时开两个查询搜索）。
 *  opts.background=true 时只在后台创建（不跳转），用于模板模式自动执行。 */
function createTab(mode, opts) {
  if (!MODE_META[mode]) return;
  const id = nextTabId++;
  const tab = { id, mode, state: null };
  tabs.push(tab);
  if (opts && opts.background) {
    renderTabs();   // 后台标签：显示在标签栏但不跳转
    return tab;
  }
  focusTab(id);
  return tab;
}

/** 关闭一个标签；至少保留一个标签页（与浏览器一致，防止空白页面） */
function closeTab(tabId) {
  commitRename();   // 有正在编辑的重命名先保存，避免重绘时丢内容
  if (tabs.length <= 1) return;
  const idx = tabs.findIndex(t => t.id === tabId);
  if (idx < 0) return;
  tabs.splice(idx, 1);
  if (activeTabId === tabId) {
    // 关闭的是当前标签：激活相邻标签（优先右侧，没有则左侧）
    focusTab(tabs[Math.min(idx, tabs.length - 1)].id);
  } else {
    renderTabs();
  }
}

/** 聚焦某个标签：先存档当前标签，再读档目标标签 */
function focusTab(tabId) {
  commitRename();   // 有正在编辑的重命名先保存，避免重绘时丢内容
  const tab = tabs.find(t => t.id === tabId);
  if (!tab || tab.id === activeTabId) return;
  const prev = tabs.find(t => t.id === activeTabId);
  if (prev) {
    captureTabState(prev);                    // 1. 存档当前标签（表单/结果/进度）
  }
  // 2. 首次聚焦（prev 不存在）也要切面板：
  //    否则面板显隐停留在 HTML 初始值（guide 面板默认可见、其它面板 display:none），
  //    出现"启动时侧边栏高亮智慧入口、中间却是查询模式旧界面"的错位；
  //    关闭当前标签后聚焦相邻标签（被关标签已移出 tabs）也走这里，一并修复。
  if (!prev || prev.mode !== tab.mode) switchMode(tab.mode);
  activeTabId = tab.id;
  restoreTabState(tab);                       // 3. 读档目标标签
  renderTabs();
}

/** 渲染"新建标签"下拉菜单。
 * 智慧入口改造后，入口只剩 模板模式(智慧入口) + 结果中心；
 * 其它模式(查询/分析/建议/文本等)不再直接列入口，但功能保留——
 * 从模板模式卡片进入引导后会在后台生成对应模式的标签页。 */
const ENTRANCE_MODES = ['template', 'center'];
function renderTabMenu() {
  tabMenuEl.innerHTML = '';
  for (const mode of ENTRANCE_MODES) {
    const meta = MODE_META[mode];
    const opened = tabs.filter(t => t.mode === mode).length;
    const item = document.createElement('button');
    item.className = 'tab-menu-item';
    item.innerHTML = meta.icon + ' ' + meta.name +
      (opened > 0 ? ' <span class="tab-menu-open">已开' + (opened > 1 ? '×' + opened : '') + '</span>' : '');
    item.title = opened > 0 ? '再开一个「' + meta.name + '」标签' : '打开「' + meta.name + '」标签';
    item.addEventListener('click', () => {
      tabMenuEl.style.display = 'none';
      createTab(mode);   // 菜单总是新建（可开多个同模式）
    });
    tabMenuEl.appendChild(item);
  }
}

tabAddEl.addEventListener('click', (e) => {
  e.stopPropagation();
  renderTabMenu();
  tabMenuEl.style.display = (tabMenuEl.style.display === 'none') ? 'block' : 'none';
});
document.addEventListener('click', (e) => {
  if (e.target !== tabAddEl && !tabMenuEl.contains(e.target)) {
    tabMenuEl.style.display = 'none';
  }
});

// ============================================================
// 标签状态存档 / 恢复（多实例的核心）
// ============================================================

/** 存档一个标签：查询模式存 step+answers；其它模式存表单控件 + 结果盒子节点 */
function captureTabState(tab) {
  const s = { mode: tab.mode };
  if (tab.mode === 'guide') {
    // 查询模式的全部状态都在 guide 对象里（step + answers，含搜索结果数据）
    s.guide = { step: guide.step, answers: JSON.parse(JSON.stringify(guide.answers || {})) };
  } else if (tab.mode === 'analyze') {
    // 分析模式同样是问答式：状态全在 analyzeGuide 对象里
    s.analyze = { step: analyzeGuide.step, answers: JSON.parse(JSON.stringify(analyzeGuide.answers || {})) };
  } else if (tab.mode === 'template' && typeof templateWizard !== 'undefined') {
    // 模板模式（智慧入口）：存档 当前功能/视图/引导步骤与答案，切换标签不丢
    s.controls = capturePanelControls(MODE_META[tab.mode].panel);
    s.template = {
      featureId: templateCurrentFeature,
      view: templateView,
      step: templateWizard.step,
      answers: JSON.parse(JSON.stringify(templateWizard.answers || {})),
    };
  } else {
    s.controls = capturePanelControls(MODE_META[tab.mode].panel);
    s.results = captureBoxes(tab.mode);
  }
  tab.state = s;
}

/** 收集面板内所有带 id 的表单控件值（checkbox/radio 存 checked，其余存 value） */
function capturePanelControls(panel) {
  const controls = [];
  panel.querySelectorAll('input, textarea, select').forEach(el => {
    if (!el.id) return;
    const isCheck = (el.type === 'checkbox' || el.type === 'radio');
    controls.push({
      id: el.id,
      kind: isCheck ? 'checked' : 'value',
      value: isCheck ? el.checked : el.value,
    });
  });
  return controls;
}

/** 恢复面板内所有表单控件值 */
function restorePanelControls(panel, controls) {
  (controls || []).forEach(c => {
    const el = c.id ? document.getElementById(c.id) : null;
    if (!el) return;
    if (c.kind === 'checked') el.checked = !!c.value;
    else el.value = c.value;
  });
}

/**
 * 存档结果盒子：把盒子里的节点整体"搬走"存进 state（保留节点上的事件绑定），
 * 而不是存 innerHTML 字符串（那样导出等按钮会失效）。
 */
function captureBoxes(mode) {
  const out = {};
  for (const id of (MODE_RESULT_BOXES[mode] || [])) {
    const el = document.getElementById(id);
    if (!el) continue;
    const frag = document.createDocumentFragment();
    while (el.firstChild) frag.appendChild(el.firstChild);
    out[id] = { frag, display: el.style.display };
  }
  // 文本模式结果面板：额外存 data-mode（决定显示哪个结果列表）
  if (mode === 'text') {
    const rp = document.getElementById('results-panel');
    out['results-panel-mode'] = { value: rp.dataset.mode };
  }
  return out;
}

/** 恢复结果盒子：把该标签存档的节点搬回去（skip 里的盒子已由 pending 重放重建） */
function restoreBoxes(mode, results, skip) {
  if (!results) return;
  for (const id of Object.keys(results)) {
    if (skip && skip.includes(id)) continue;
    if (id === 'results-panel-mode') {
      const rp = document.getElementById('results-panel');
      if (rp) rp.dataset.mode = results[id].value || 'excel';
      continue;
    }
    const el = document.getElementById(id);
    if (!el) continue;
    const item = results[id];
    el.innerHTML = '';
    if (item.frag) el.appendChild(item.frag);
    else if (item.html) {
      // 跨窗口传输来的结果：HTML 字符串解析回节点（按钮事件需重新执行操作绑定）
      const tpl = document.createElement('template');
      tpl.innerHTML = item.html;
      el.appendChild(tpl.content);
    }
    el.style.display = item.display || '';
  }
}

/** 读档一个标签：恢复表单、重放后台完成的结果、搬回结果盒子、盖归属戳 */
function restoreTabState(tab) {
  const s = tab.state || {};
  if (tab.mode === 'guide') {
    if (s.guide) {
      guide.step = s.guide.step || 0;
      guide.answers = s.guide.answers || {};
    } else {
      guide.step = 0;
      guide.answers = {};
    }
    guide._ownerTab = tab.id;   // 标记查询面板当前属于哪个标签（异步结果按此归属）
    renderGuide();
    updateGuideNav();
    return;
  }
  if (tab.mode === 'analyze') {
    if (s.analyze) {
      analyzeGuide.step = s.analyze.step || 0;
      analyzeGuide.answers = s.analyze.answers || {};
    } else {
      analyzeGuide.step = 0;
      analyzeGuide.answers = {};
    }
    analyzeGuide._ownerTab = tab.id;   // 标记分析面板当前属于哪个标签（异步结果按此归属）
    renderAnalyzeGuide();
    updateAnalyzeNav();
    return;
  }
  const panel = MODE_META[tab.mode].panel;
  if (tab.mode === 'template' && typeof templateWizard !== 'undefined') {
    // 恢复智慧入口状态：新标签回到功能列表；旧标签回到离开时的引导/编辑器
    if (s.template) {
      templateCurrentFeature = s.template.featureId || null;
      templateView = s.template.view || 'list';
      templateWizard.step = s.template.step || 0;
      templateWizard.answers = s.template.answers || {};
    } else {
      templateCurrentFeature = null;
      templateView = 'list';
      templateWizard.step = 0;
      templateWizard.answers = {};
    }
  }
  restorePanelControls(panel, s.controls);
  if (tab.mode === 'template') {
    // 优先用智慧入口视图刷新；测试环境没有该函数时退化为字段卡片
    if (typeof renderTemplateView === 'function') renderTemplateView();
    else if (typeof renderTemplateCards === 'function') renderTemplateCards();
  }
  // 该标签在后台完成过操作：逐个重放（会重建盒子并重新绑定事件）
  let written = [];
  if (Array.isArray(s.pending) && s.pending.length) {
    for (const p of s.pending) written = written.concat(p.render() || []);
    s.pending = null;
  }
  restoreBoxes(tab.mode, s.results, written);
  // 盖上"结果盒子属于哪个标签"的戳：异步完成时据此判断结果该落到哪里
  for (const id of (MODE_RESULT_BOXES[tab.mode] || [])) {
    const el = document.getElementById(id);
    if (el) el.dataset.tabOwner = String(tab.id);
  }
}

/**
 * 异步结果归属助手：操作发起时给盒子盖 opOwner 戳；完成时若发起标签已不在前台，
 * 把结果"寄放"进该标签的 state.pending，切回去时自动重放，不污染当前标签。
 * @returns {boolean} true=结果已转后台，调用方应直接 return
 */
function stashBackgroundResult(box, renderFn, writtenIds) {
  const ownerId = box && box.dataset.opOwner;
  if (ownerId && ownerId !== String(activeTabId)) {
    const owner = tabs.find(t => String(t.id) === ownerId);
    if (owner) {
      owner.state = owner.state || { mode: owner.mode };
      // 同一标签可能有多条后台结果排队（按发起顺序依次重放）
      if (!Array.isArray(owner.state.pending)) owner.state.pending = [];
      owner.state.pending.push({
        render() { renderFn(box); return writtenIds; }
      });
      statusText.textContent = '✓ 后台标签的结果已生成，切过去即可查看';
      return true;
    }
    // 发起标签已被关闭：丢弃本次结果，不污染当前前台标签
    statusText.textContent = 'ℹ 后台标签已关闭，本次结果已丢弃';
    return true;
  }
  return false;
}

// 统一模式切换：只负责"显示哪个面板 + 侧边栏高亮"，标签管理交给 openTab/closeTab/focusTab
function switchMode(mode) {
  // 更新侧边栏激活态
  sidebarItems.forEach(item => {
    const m = panelMap[item.dataset.target];
    item.classList.toggle('active', m === mode);
  });
  // 设置按钮（不在 .sidebar-item 列表里，单独处理高亮）
  const settingsSidebarBtn = document.getElementById('sidebar-settings');
  if (settingsSidebarBtn) settingsSidebarBtn.classList.toggle('active', mode === 'settings');
  // 切换面板显隐
  const panels = { guide: guidePanel, analyze: panelAnalyze, assistant: panelAssistant, recommend: panelRecommend, template: panelTemplate, center: panelCenter, kb: panelKb, text: panelText, settings: panelSettings };
  currentMode = mode;
  for (const k of Object.keys(panels)) panels[k].style.display = (k === mode) ? 'block' : 'none';
  // 结果面板只在 文本 模式显示；其它模式内容都在面板内滚动，避免下方出现空占位
  const rp = document.getElementById('results-panel');
  rp.style.display = (mode === 'text') ? 'flex' : 'none';
  rp.dataset.mode = (mode === 'text') ? 'text' : 'excel';
  // 无结果面板的模式：活动面板占满剩余高度，状态栏贴底，去掉状态栏下方的空白区
  document.getElementById('main').classList.toggle('panel-fill', mode !== 'text');
  statusStats.textContent = '';
  if (mode === 'guide') {
    statusText.textContent = '查询模式 - 按步骤完成搜索';
    if (typeof guide !== 'undefined' && guide.answers._results && guide.answers._results.data) {
      guide.step = guide.steps.length - 1;
    }
    renderGuide();
    updateGuideNav();
  } else if (mode === 'analyze') {
    statusText.textContent = '分析模式 - 一问一答完成分类统计 / 相关性分析 / 趋势分析';
    if (typeof analyzeGuide !== 'undefined' && analyzeGuide.answers._results && analyzeGuide.answers._results.data) {
      analyzeGuide.step = analyzeGuide.steps.length - 1;
    }
    renderAnalyzeGuide();
    updateAnalyzeNav();
  } else if (mode === 'assistant') {
    statusText.textContent = '智能模式 - 告诉我你想做的事';
  } else if (mode === 'recommend') {
    statusText.textContent = '建议模式 - 输入想提升的指标，软件综合分析数据并给出提升建议';
  } else if (mode === 'template') {
    statusText.textContent = '智慧入口 - 选一个功能，按引导步骤填写，后台自动执行';
  } else if (mode === 'settings') {
    statusText.textContent = '设置 - 外观 / 数据 / 帮助';
    // 统一刷新三态视图（list / wizard / editor）
    if (typeof renderTemplateView === 'function') renderTemplateView();
    else {
      document.getElementById('tpl-feature-list').style.display = 'block';
      document.getElementById('tpl-editor').style.display = 'none';
    }
  } else if (mode === 'center') {
    statusText.textContent = '结果中心 - 各模式结果自动汇总，可勾选合并导出到同一个 Excel';
    renderCenterList();
  } else if (mode === 'kb') {
    statusText.textContent = '知识库 - 先学习本地 Excel 结构，再用大白话找到你要的数据';
    if (typeof renderKbStatus === 'function') renderKbStatus();
  } else if (mode === 'text') {
    statusText.textContent = '就绪 - 输入关键字开始搜索';
  }
}

// 侧边栏点击：优先聚焦已打开的标签，否则新开一个标签
sidebarItems.forEach(item => {
  item.addEventListener('click', () => {
    const mode = panelMap[item.dataset.target];
    if (mode) openTab(mode);   // 设置也是标签页模式：优先聚焦已开标签，否则新建
  });
});

// 设置入口（侧边栏下方，不在 .sidebar-item 列表里，单独绑定）
const sidebarSettingsBtn = document.getElementById('sidebar-settings');
if (sidebarSettingsBtn) {
  sidebarSettingsBtn.addEventListener('click', () => openTab('settings'));   // 设置是标签页模式：优先聚焦已开设置标签，否则新建
}

// ============================================================
// 顶部栏：全局工具（深色模式 / 清空索引 / 使用帮助）
// ============================================================

const btnThemeToggle = document.getElementById('btn-theme-toggle');
const btnClearIndexGlobal = document.getElementById('btn-clear-index-global');
const btnOpenHelp = document.getElementById('btn-open-help');

// 深色 / 浅色主题切换（记住用户选择）
function applyTheme(dark) {
  document.documentElement.setAttribute('data-theme', dark ? 'dark' : 'light');
  btnThemeToggle.textContent = dark ? ' 浅色模式' : ' 深色模式';
  try { localStorage.setItem('fs-theme', dark ? 'dark' : 'light'); } catch (e) { /* 存储失败不影响使用 */ }
}
let savedTheme = 'dark';   // 默认深色主题（深色/浅色互换：深色为主，浅色可切换）
try { savedTheme = localStorage.getItem('fs-theme') || 'dark'; } catch (e) { /* 读取失败用深色 */ }
applyTheme(savedTheme === 'dark');
btnThemeToggle.addEventListener('click', () => {
  applyTheme(document.documentElement.getAttribute('data-theme') !== 'dark');
});

btnClearIndexGlobal.addEventListener('click', () => clearAllIndexes(btnClearIndexGlobal));

// 使用帮助：打开智能模式（里面有示例与操作引导）
btnOpenHelp.addEventListener('click', () => openTab('assistant'));

// ---- 侧边栏展开 / 收起（默认展开，按钮切换，记住用户选择） ----
const sidebarEl = document.getElementById('sidebar');
const sidebarToggle = document.getElementById('sidebar-toggle');
function applySidebar(collapsed) {
  if (!sidebarEl || !sidebarToggle) return;
  sidebarEl.classList.toggle('collapsed', collapsed);
  sidebarToggle.textContent = collapsed ? '»' : '«';
  sidebarToggle.title = collapsed ? '展开侧边栏' : '收起侧边栏';
  try { localStorage.setItem('fs-sidebar', collapsed ? 'collapsed' : 'expanded'); } catch (e) { /* 存储失败不影响使用 */ }
}
let savedSidebar = 'expanded';
try { savedSidebar = localStorage.getItem('fs-sidebar') || 'expanded'; } catch (e) { /* 读取失败默认展开 */ }
applySidebar(savedSidebar === 'collapsed');
if (sidebarToggle) sidebarToggle.addEventListener('click', () => applySidebar(!sidebarEl.classList.contains('collapsed')));

// ============================================================
// 智能模式（医院财务）：意图识别 + 操作建议 + 自动执行
// ============================================================

// ---- 文本提取工具 ----
function assistantExtractPath(q) {
  const m = q.match(/[A-Za-z]:[\\/][^\s,，。;；'"]+/);
  return m ? m[0].replace(/[）)】\]。]+$/, '') : '';
}

function assistantExtractKeyword(q) {
  // 优先匹配"搜索/查找/查一下…"后面的词，停在 的/标点 前
  let m = q.match(/(?:搜索|查找|查询|检索|查一下|搜一下|找一下|查查|搜|查|找)[:：\s]*([^\s，。；;的]{1,30})/);
  if (m && m[1].trim().length > 0) return m[1].trim();
  m = q.match(/[“"']([^”"']{1,30})[”"']/);
  if (m) return m[1].trim();
  m = q.match(/(?:住院号|编号|病历号|ID)[:：\s]*([A-Za-z0-9\-]+)/i);
  if (m) return m[1].trim();
  return '';
}

function assistantExtractFilter(q) {
  const known = ['医生', '科室', '病人类别', '性别', '年龄', '病种', '疾病', '支付方式', '医保类型', '结算方式', '收费项目'];
  for (const f of known) {
    let m = q.match(new RegExp(f + '\\s*(?:为|是|叫|=|：|:)\\s*([^\\s，。；;的]{1,20})'));
    if (m) return { field: f, value: m[1].trim() };
    m = q.match(new RegExp('([^\\s，。；;]{2,8})的' + f));
    if (m) return { field: f, value: m[1].trim() };
  }
  // 特例：口语"张三医生" → 医生=张三（避免把"每个科室"这类误判为筛选）
  const m = q.match(/([^\s，。；;]{2,6})医生/);
  if (m && !['每个', '各', '该', '这些', '那些', '一个'].includes(m[1])) {
    let v = m[1].trim();
    // 剥掉前面的动词（如"统计张三医生" → "张三"）
    for (const verb of ['统计', '查看', '看看', '查询', '搜索', '查', '找', '看']) {
      if (v.startsWith(verb)) { v = v.slice(verb.length); break; }
    }
    if (v.length >= 1) return { field: '医生', value: v };
  }
  return null;
}

function assistantExtractCategory(q) {
  const known = ['病人类别', '科室', '病种', '疾病', '性别', '年龄', '支付方式', '医保类型', '结算方式', '收费项目', '项目名称', '项目类别', '类别'];
  for (const f of known) {
    if (q.includes(f)) return f;
  }
  const m = q.match(/(?:按|根据|按照|分成?)([^\s，。；;]{2,8})(?:分类|分组|归类|统计)/);
  if (m) return m[1].trim();
  return '病人类别';
}

function assistantExtractNumericField(q, kind) {
  const money = ['营业额', '收入', '金额', '费用', '花费', '押金', '余额', '支出', '收费', '报销', '合计'];
  const count = ['人次', '人数', '数量', '天数', '件数', '次数'];
  for (const f of (kind === 'money' ? money : count)) {
    if (q.includes(f)) return f;
  }
  return null;
}

// ---- 自动执行 ----
function setFieldValue(id, value) {
  const keyMap = {
    'guide-input-keyword': 'keyword',
    'guide-input-depth': 'searchDepth',
    'guide-input-search-dir': 'searchDir',
    'guide-input-search-file': 'searchFile',
    'guide-input-search-cols': 'searchCols',
    'guide-input-search-sheets': 'searchSheets',
  };
  // 分析模式（问答式）的答案映射：元素可能不在当前步骤，直接写入 answers，渲染时会回填
  const analyzeKeyMap = {
    'ana-guide-goal': 'goal',
    'ana-cat-dir': 'searchDir',
    'ana-cat-depth': 'searchDepth',
    'ana-cat-filter-field': 'filterField',
    'ana-cat-filter-value': 'filterValue',
    'ana-cat-field': 'categoryField',
    'ana-cat-sum': 'sumFields',
    'ana-corr-dir': 'searchDir',
    'ana-corr-depth': 'searchDepth',
    'ana-corr-a': 'corrA',
    'ana-corr-b': 'corrB',
    'ana-corr-target': 'corrTarget',
  };
  const el = document.getElementById(id);
  if (el) {
    if (el.type === 'checkbox') {
      el.checked = !!value;
      el.dispatchEvent(new Event('change', { bubbles: true }));
      return;
    }
    el.value = value;
    el.dispatchEvent(new Event('input', { bubbles: true }));
  }
  // 查询模式的元素可能不在当前步骤：直接写入 answers，渲染时会回填
  if (keyMap[id]) guide.answers[keyMap[id]] = value;
  if (analyzeKeyMap[id]) analyzeGuide.answers[analyzeKeyMap[id]] = value;
}

function applyAssistantStep(step) {
  const a = step.action || {};
  if (a.tab) {
    openTab(a.tab);
  }
  if (a.search) {
    assistantRunSearch(a.search);
    return;
  }
  (a.fills || []).forEach(([id, v]) => setFieldValue(id, v));
  if (a.focus) {
    const el = document.getElementById(a.focus);
    if (el) { el.scrollIntoView({ behavior: 'smooth', block: 'center' }); el.focus(); }
  }
  if (a.click) {
    if (a.click === 'ana-guide-run') {
      if (typeof analyzeGuide !== 'undefined') analyzeGuide.run();
      return;
    }
    const el = document.getElementById(a.click);
    if (el) el.click();
  }
}

// 助手直接执行 Excel 搜索：不用打开高级模式，结果直接显示在助手面板
async function assistantRunSearch(opts) {
  const box = document.getElementById('assistant-result');
  if (!box) return;
  box.style.display = 'block';
  box.classList.add('assistant-search-result');
  box.dataset.opOwner = String(activeTabId);   // 标记结果归属的标签（后台完成时转存）
  box.innerHTML = '<div class="placeholder">⌕ 正在搜索，请稍候...</div>';
  statusText.textContent = '⌕ 正在搜索...';
  const dirs = (opts.dirs || []).filter(Boolean);
  const keywords = String(opts.keywords || '').split(/[;；\r\n]+/).map(s => s.trim()).filter(s => s.length > 0);
  try {
    if (keywords.length === 0) {
      box.innerHTML = '<div class="placeholder">⚠ 缺少关键字：请说明要搜索/判断/统计的关键字（多个用分号分隔）</div>';
      statusText.textContent = '⚠ 缺少关键字，请补充后重试';
      return;
    }
    if (dirs.length === 0) {
      box.innerHTML = '<div class="placeholder">⚠ 缺少搜索目录：请在问题里带上 Excel 文件夹路径（如 D:\\医院数据\\2026年）</div>';
      statusText.textContent = '⚠ 缺少搜索目录，请补充后重试';
      return;
    }
    const config = {
      keywords,
      root_dirs: dirs,
      enable_associative: false,
      associative_columns: '',
      case_sensitive: false,
      max_results: 5000,
      use_index: true,
      search_columns: opts.searchCols || '',
      search_sheets: opts.searchSheets || '',
      search_depth: parseInt(opts.depth, 10) || 0,
      enable_count: !!opts.count,
      enable_presence: !!opts.presence,
      enable_aggregate: !!opts.aggregate,
      sum_fields: opts.sumFields || '',
      distinct_fields: opts.distinctFields || '',
      total_fields: opts.totalFields || '',
      link_source_col: opts.linkSourceCol || '',
      link_target_col: opts.linkTargetCol || '',
      link_threshold: parseFloat(opts.linkThreshold) || 0.5,
      dedup_keywords: true,
    };
    let data;
    if (opts.batch) {
      config.source_file = opts.batch.sourceFile;
      config.source_sheet = opts.batch.sourceSheet || '';
      config.cell_range = opts.batch.cellRange;
      data = await invoke('batch_search_excel', { config });
    } else {
      data = await invoke('search_excel', { config });
    }
    lastExcelResults = data;
    if (opts.batch) {
      if (stashBackgroundResult(box, () => renderBatchResults(data, box), ['assistant-result'])) return;
      renderBatchResults(data, box);
    } else if (data.presence_mode) {
      if (stashBackgroundResult(box, () => renderPresenceResults(data, box), ['assistant-result'])) return;
      renderPresenceResults(data, box);
    } else if (data.aggregate_mode) {
      if (stashBackgroundResult(box, () => renderAggregateResults(data, box), ['assistant-result'])) return;
      renderAggregateResults(data, box);
    } else if (data.count_mode) {
      if (stashBackgroundResult(box, () => renderCountResults(data, box), ['assistant-result'])) return;
      renderCountResults(data, box);
    } else {
      if (stashBackgroundResult(box, () => renderMultiKeywordResults(data, box), ['assistant-result'])) return;
      renderMultiKeywordResults(data, box);
    }
    statusText.textContent = '✓ 搜索完成，结果已在智能模式中显示';
  } catch (e) {
    if (!stashBackgroundResult(box, () => { box.innerHTML = `<div class="placeholder">✕ ${escapeHtml(String(e))}</div>`; }, ['assistant-result'])) {
      box.innerHTML = `<div class="placeholder">✕ ${escapeHtml(String(e))}</div>`;
      statusText.textContent = `✕ 搜索出错: ${e}`;
    }
  }
}

async function assistantRunAll(steps) {
  statusText.textContent = ' 正在自动执行...';
  for (let i = 0; i < steps.length; i++) {
    applyAssistantStep(steps[i]);
    await new Promise(r => setTimeout(r, 400));
  }
  statusText.textContent = '✓ 已按建议自动执行，请检查页面内容后确认';
}

// ---- 意图规则 ----
// 打分机制：命中关键词按「长度」加分（更具体的词权重大），
// 每个规则可带 custom(q) 额外加权（如"每个科室的数量"→分类统计）；
// 得分最高的规则胜出；全部为 0 则走"没听懂"兜底。
// 规则可随时扩充：改关键词、加 custom、或新增规则对象即可。
const ASSISTANT_RULES = [
  {
    id: 'recommend',
    title: '指标提升建议',
    keywords: ['怎么提升', '如何提升', '怎么提高', '如何提高', '提升', '提高', '增收入', '建议', '优化', '改善', '怎么增加', '怎么涨'],
    custom(q) {
      // 同时出现"提升/建议/增长"等动作词 + 指标类名词 → 高分
      if (['提升', '提高', '建议', '增长', '改善', '优化', '怎么涨', '怎么增加', '增收入'].some(k => q.includes(k)) &&
          ['营业额', '收入', '金额', '利润', '人次', '数量', '费用', '检查', '指标', '业绩', '营收'].some(k => q.includes(k))) return 5;
      return 0;
    },
    explain: '这是「✦ 建议模式」能做的事：告诉软件你想提升的指标（如 营业额），它会综合分析数据里与该指标相关的关系，给出提升建议。',
    build(q) {
      const path = assistantExtractPath(q);
      const money = assistantExtractNumericField(q, 'money') || '营业额';
      const steps = [];
      steps.push({ text: '打开「✦ 建议模式」', action: { tab: 'recommend' } });
      if (path) {
        steps.push({ text: '数据目录已填：' + path, action: { fills: [['rec-dir', path]] } });
      } else {
        steps.push({ text: '在「数据目录/文件」填 Excel 文件夹路径（如 D:\\医院数据\\2026年）', action: { focus: 'rec-dir' } });
      }
      steps.push({ text: '想提升的指标填「' + money + '」', action: { fills: [['rec-target', money]] } });
      steps.push({ text: '点「✦ 生成建议」', action: { click: 'btn-rec-run' } });
      return steps;
    },
  },
  {
    id: 'category_stats',
    title: '快速分类统计',
    keywords: ['分类', '分几类', '每类', '占比', '归类', '分成几类', '多少类', '有哪些', '怎么分', '分组', '多少种'],
    custom(q) {
      // "每个科室/病人类别……数量/人数/多少" 也按分类统计处理
      const known = ['病人类别', '科室', '病种', '疾病', '性别', '年龄', '支付方式', '医保类型', '结算方式', '收费项目', '项目名称', '项目类别', '类别'];
      if ((q.includes('数量') || q.includes('人数') || q.includes('多少') || q.includes('每个')) && known.some(f => q.includes(f))) return 4;
      return 0;
    },
    explain: '这是「分析模式 → 快速分类统计」能做的事：先按条件筛出一批记录（如某个医生的病人），再按字段（病人类别/科室等）分组统计数量、占比和金额。',
    build(q) {
      const filter = assistantExtractFilter(q);
      const cat = assistantExtractCategory(q);
      const path = assistantExtractPath(q);
      const money = assistantExtractNumericField(q, 'money');
      const steps = [];
      steps.push({ text: '打开「▤ 分析模式」', action: { tab: 'analyze' } });
      steps.push({ text: '第 1 步选择「∑ 快速分类统计」', action: { fills: [['ana-guide-goal', 'category']] } });
      if (path) {
        steps.push({ text: '数据目录已填：' + path, action: { fills: [['ana-cat-dir', path]] } });
      } else {
        steps.push({ text: '在「数据在哪里？」填 Excel 文件夹路径（如 D:\\医院数据\\2026年）', action: { focus: 'ana-input-dir' } });
      }
      if (filter) {
        steps.push({ text: '筛选字段填「' + filter.field + '」、筛选值填「' + filter.value + '」', action: { fills: [['ana-cat-filter-field', filter.field], ['ana-cat-filter-value', filter.value]] } });
      }
      steps.push({ text: '分类字段填「' + cat + '」', action: { fills: [['ana-cat-field', cat]] } });
      steps.push({ text: '（可选）求和字段填金额类字段，如 ' + (money || '金额'), action: { fills: [['ana-cat-sum', money || '金额']] } });
      steps.push({ text: '已填好所有条件，点「▶ 开始分析」', action: { click: 'ana-guide-run' } });
      return steps;
    },
  },
  {
    id: 'presence',
    title: '判断是否出现',
    keywords: ['是否出现', '有没有', '出现过', '在不在', '是否在', '找到没', '出现过没有'],
    explain: '判断一批关键字（名单/住院号）在 Excel 里是否出现，输出每个关键字的 是/否 清单。',
    build(q) {
      const kw = assistantExtractKeyword(q);
      const path = assistantExtractPath(q);
      const steps = [];
      if (kw && path) {
        steps.push({ text: `判断「${kw}」是否出现在：${path}（可多个关键字用分号分隔，如：${kw};另一个名字）`, action: { search: { keywords: kw, dirs: [path], presence: true } } });
      } else {
        steps.push({ text: '请告诉我：① 要判断的名单/关键字（多个用分号分隔） ② Excel 文件夹路径（如 D:\\医院数据\\2026年）', action: { focus: 'assistant-question' } });
      }
      return steps;
    },
  },
  {
    id: 'count',
    title: '统计出现次数',
    keywords: ['出现多少次', '出现几次', '次数', '统计几次', '几回', '多少次'],
    explain: '统计每个关键字在 Excel 里出现多少行（次数）。',
    build(q) {
      const kw = assistantExtractKeyword(q);
      const path = assistantExtractPath(q);
      const steps = [];
      if (kw && path) {
        steps.push({ text: `统计「${kw}」在 ${path} 中出现多少次`, action: { search: { keywords: kw, dirs: [path], count: true } } });
      } else {
        steps.push({ text: '请告诉我：① 要统计次数的关键字（多个用分号分隔） ② Excel 文件夹路径', action: { focus: 'assistant-question' } });
      }
      return steps;
    },
  },
  {
    id: 'aggregate',
    title: '聚合统计（求和/合计/去重）',
    keywords: ['合计', '汇总', '加总', '求和', '平均', '总收入', '总金额', '总额', '总费用', '收费', '费用', '收入'],
    explain: '对匹配行做求和、去重统计、合计。例如：统计每个科室的总金额、统计住院号有多少种。',
    build(q) {
      const path = assistantExtractPath(q);
      const kw = assistantExtractKeyword(q);
      const money = assistantExtractNumericField(q, 'money');
      const steps = [];
      if (kw && path) {
        steps.push({ text: `对「${kw}」匹配的行做聚合统计：求和「${money || '金额'}」、去重「姓名,住院号」`, action: { search: { keywords: kw, dirs: [path], aggregate: true, sumFields: money || '金额', distinctFields: '姓名,住院号' } } });
      } else {
        steps.push({ text: '请告诉我：① 匹配条件/关键字（多个用分号分隔） ② Excel 文件夹路径 ③（可选）要统计的金额字段', action: { focus: 'assistant-question' } });
      }
      return steps;
    },
  },
  {
    id: 'batch_search',
    title: '批量搜索（从 Excel 范围读关键字）',
    keywords: ['批量', '名单', '从文件读', '读关键字', '范围里的', '一大批', '好多'],
    explain: '当关键字很多（成百上千）时，从某个 Excel 的指定区域读取关键字，再逐一到目标文件里搜索。',
    build(q) {
      const steps = [];
      steps.push({ text: '打开「⌖ 查询模式」，第 1 步选「▦ 区域内的所有关键字」', action: { tab: 'guide' } });
      steps.push({ text: '按提示填：关键字所在源文件 + 工作表 + 单元格范围（如 G1:G110000）', action: {} });
      steps.push({ text: '再填要搜索的 Excel 文件夹/文件，走完剩余步骤即可', action: {} });
      return steps;
    },
  },
  {
    id: 'correlation',
    title: '相关性分析',
    keywords: ['相关', '关系', '有关', '原因', '为什么', '下降', '影响因素', '跟什么', '关联', '有关系', '因素', '趋势', '走向'],
    custom(q) {
      // "什么因素/影响/原因" 之类问法优先走相关性
      if (['因素', '影响', '原因', '为什么', '下降', '趋势', '走向'].some(k => q.includes(k))) return 3;
      return 0;
    },
    explain: '分析两列数值的关系（相关系数 r），或找出与目标列（如营业额）最相关的字段，辅助判断「营业额下降跟什么有关」。',
    build(q) {
      const path = assistantExtractPath(q);
      const money = assistantExtractNumericField(q, 'money');
      const steps = [];
      steps.push({ text: '打开「▤ 分析模式」', action: { tab: 'analyze' } });
      if (money) {
        steps.push({ text: '第 1 步选择「◎ 找相关字段」', action: { fills: [['ana-guide-goal', 'corrTarget']] } });
      } else {
        steps.push({ text: '第 1 步选择「↗ 相关性分析」', action: { fills: [['ana-guide-goal', 'corr']] } });
      }
      if (path) steps.push({ text: '数据目录已填：' + path, action: { fills: [['ana-corr-dir', path]] } });
      else steps.push({ text: '在「数据在哪里？」填 Excel 文件夹路径', action: { focus: 'ana-input-dir' } });
      if (money) {
        steps.push({ text: '目标列填「' + money + '」', action: { fills: [['ana-corr-target', money]] } });
      } else {
        steps.push({ text: '列 A 填要分析的字段（如 营业额），列 B 填另一字段（如 门诊人次）', action: { fills: [['ana-corr-a', '营业额'], ['ana-corr-b', '门诊人次']] } });
      }
      steps.push({ text: '已填好所有条件，点「▶ 开始分析」', action: { click: 'ana-guide-run' } });
      return steps;
    },
  },
  {
    id: 'search_detail',
    title: '普通搜索（查看明细）',
    keywords: ['搜索', '查找', '查询', '记录', '明细', '搜一下', '找一下', '查一下', '查查', '看看', '找找', '调一下'],
    explain: '在 Excel 里查找包含关键字的每一行明细，可导出 Excel/Word。',
    build(q) {
      const kw = assistantExtractKeyword(q);
      const path = assistantExtractPath(q);
      const steps = [];
      if (kw && path) {
        steps.push({ text: `搜索「${kw}」在 ${path} 中的匹配明细（多个关键字用分号分隔，如：${kw};另一个）`, action: { search: { keywords: kw, dirs: [path] } } });
      } else {
        steps.push({ text: '请告诉我：① 要搜索的关键字（多个用分号分隔） ② Excel 文件夹路径', action: { focus: 'assistant-question' } });
      }
      return steps;
    },
  },
  {
    id: 'export',
    title: '导出结果',
    keywords: ['导出', '保存结果', '下载结果', '存成', '保存', '另存', '存到'],
    custom(q) {
      if (q.includes('导出') && (q.includes('结果') || q.includes('Excel') || q.includes('文件') || q.includes('保存'))) return 3;
      return 0;
    },
    explain: '搜索结果页和统计结果都有「导出 Excel」按钮；分析模式结果目前可复制，后续可加导出。',
    build(q) {
      const steps = [];
      steps.push({ text: '先完成一次搜索或统计，得到结果', action: {} });
      steps.push({ text: '在结果区点「↓ 导出 Excel」（查询模式 / 智能模式）', action: {} });
      steps.push({ text: '选择保存位置即可', action: {} });
      return steps;
    },
  },
  {
    id: 'index',
    title: '索引维护',
    keywords: ['索引', '重建', '清空索引', '卡', '慢', '变慢', '很慢'],
    explain: '首次搜索某个目录会自动建索引；索引过期会自动增量更新。如果感觉搜索慢或数据对不上，可以手动重建。',
    build(q) {
      const steps = [];
      steps.push({ text: '点「⌫ 清空索引」（下次搜索自动重建）', action: { click: 'btn-clear-index' } });
      return steps;
    },
  },
];

function matchAssistant(q) {
  let best = null;
  let bestScore = 0;
  for (const rule of ASSISTANT_RULES) {
    let score = 0;
    for (const kw of rule.keywords) {
      if (q.includes(kw)) score += kw.length;
    }
    if (rule.custom) score += rule.custom(q) || 0;
    if (score > bestScore) {
      bestScore = score;
      best = rule;
    }
  }
  return { rule: best, score: bestScore };
}

const ASSISTANT_EXAMPLES = [
  '统计张三医生的病人分为几类，每类多少',
  '统计每个科室的病人数量',
  '看看哪些人在名单里出现过',
  '搜索住院号12345的记录',
  '统计住院号12345出现多少次',
  '统计2026年每个月的收入合计',
  '营业额下降，和哪些字段最相关',
  '把搜索结果导出成 Excel',
];

function renderAssistantExamples() {
  const box = document.getElementById('assistant-example-list');
  if (!box) return;
  box.innerHTML = '';
  ASSISTANT_EXAMPLES.forEach(ex => {
    const b = document.createElement('button');
    b.className = 'btn btn-small';
    b.style.margin = '3px 6px 3px 0';
    b.textContent = ex;
    b.title = '点击填入问题框';
    b.addEventListener('click', () => {
      const q = document.getElementById('assistant-question');
      q.value = ex;
      q.focus();
    });
    box.appendChild(b);
  });
}

function renderAssistantResult(q, res) {
  const box = document.getElementById('assistant-result');
  box.style.display = 'block';
  let html = '<div class="ana-note" style="font-weight:600;">⌕ 你的问题：' + escapeHtml(q) + '</div>';
  if (!res.rule) {
    html += '<div style="margin-top:8px;font-size:21px;">我暂时没听懂你的意思  可以换一种更直白的说法（比如带「统计/搜索/是否出现/相关」这些词），或者点下方示例试试。</div>';
    html += '<div style="margin-top:10px;font-size:21px;color:var(--text-secondary);">也可以直接打开对应页面：'
      + '<button class="btn btn-small" data-tab="guide">⌖ 查询模式</button> '
      + '<button class="btn btn-small" data-tab="analyze">▤ 分析模式</button></div>';
    box.innerHTML = html;
    box.querySelectorAll('[data-tab]').forEach(b => b.addEventListener('click', () => openTab(b.dataset.tab)));
    return;
  }
  const r = res.rule;
  const steps = r.build(q);
  html += '<div style="margin-top:8px;font-size:22px;">✦ 我理解你想做：<strong>' + escapeHtml(r.title) + '</strong></div>';
  html += '<div style="margin-top:4px;font-size:21px;color:var(--text-secondary);">' + escapeHtml(r.explain) + '</div>';
  html += '<div style="margin-top:10px;font-weight:600;">操作步骤：</div>';
  html += '<ol style="margin:6px 0 0 18px;padding:0;font-size:21px;">';
  steps.forEach((s, i) => {
    html += '<li style="margin:6px 0;">' + escapeHtml(s.text)
      + ' <button class="btn btn-small" data-step="' + i + '">▶ 执行此步</button></li>';
  });
  html += '</ol>';
  html += '<div style="margin-top:10px;"><button id="btn-assistant-run-all" class="btn btn-primary"> 一键自动执行全部</button></div>';
  html += '<div style="margin-top:6px;font-size:19px;color:var(--text-muted);">自动执行 = 自动切换页面/填写内容，或直接在后台运行搜索，结果会显示在这里。</div>';
  box.innerHTML = html;
  box.querySelectorAll('[data-step]').forEach(b => b.addEventListener('click', () => {
    const s = steps[parseInt(b.dataset.step, 10)];
    applyAssistantStep(s);
    statusText.textContent = '✓ 已执行：' + s.text;
  }));
  const runAll = document.getElementById('btn-assistant-run-all');
  if (runAll) runAll.addEventListener('click', () => assistantRunAll(steps));
}

document.getElementById('btn-assistant-ask').addEventListener('click', () => {
  const q = document.getElementById('assistant-question').value.trim();
  if (!q) { statusText.textContent = '⚠ 请先输入你想做的事'; return; }
  renderAssistantResult(q, matchAssistant(q));
  statusText.textContent = '✳ 已生成操作建议';
});

renderAssistantExamples();

// ============================================================
// 分析模式（医院财务，问答式分析）：像查询模式一样一问一答
//   提供三类分析：快速分类统计 / 相关性分析 / 找相关字段
//   （双目录/文件对比功能已移除）
// ============================================================

// 目录浏览按钮（面板内所有 .ana-browse-dir，建议模式仍在使用）
document.querySelectorAll('.ana-browse-dir').forEach(btn => {
  btn.addEventListener('click', async () => {
    const input = btn.closest('.dir-input').querySelector('input');
    const selected = await invoke('plugin:dialog|open', {
      options: { directory: true, multiple: false, title: '选择目录（如需单文件可直接在输入框填写路径）' }
    });
    if (selected) input.value = selected;
  });
});

// analyzeGuide 与查询模式同构：
//   step    - 当前步骤索引
//   answers - 用户答案（key=步骤key, value=答案）。特殊键：
//              _results - 分析结果 {loading, error, data}
//   steps   - 步骤定义，每步有 condition() 控制是否显示（条件分支）
// 【流程】start()->填步骤->next()->条件跳转->confirm->run()->results步骤显示结果
// 【条件保留】切换标签页再回来，step 和 answers 都保留，不重置
var analyzeGuide = {
  step: 0,
  answers: {},
  steps: [
    // 步骤0: 您想做什么？（第一步先让用户搞清自己的目标）
    { key: 'goal', title: '您想做什么？', desc: '选择这次想分析什么：把数据分类统计，还是研究数字之间的关系', type: 'choice',
      options: [
        { value: 'category', label: '∑ 快速分类统计', desc: '例：筛选 医生=张三，按 病人类别 分组，看每类病人多少' },
        { value: 'corr', label: '↗ 相关性分析', desc: '看两列数字有没有关系（如 营业额 和 门诊人次）' },
        { value: 'corrTarget', label: '◎ 找相关字段', desc: '给定一个指标（如 营业额），找出和它最相关的其它字段' },
        { value: 'trend', label: '▤ 趋势分析', desc: '看某个金额/数量列随时间的变化（月份从文件名/表名自动识别）' }
      ] },
    // 步骤1: 数据范围
    { key: 'scope', title: '数据在哪里？', desc: '选择或输入 Excel 目录/文件，可选搜索深度（0=不限）', type: 'scopeInput' },
    // 步骤2: 分类统计专用：筛选
    { key: 'filter', title: '要先筛出一部分数据吗？', desc: '可选：只统计符合条件的一类记录（如 医生=张三）。不需要就点「跳过」', type: 'filterInput',
      condition: () => analyzeGuide.answers.goal === 'category' },
    // 步骤3: 分类统计专用：分类字段
    { key: 'category', title: '按哪个字段分类？', desc: '填写分类字段名（如 病人类别 / 科室 / 收费项目）', type: 'categoryInput',
      condition: () => analyzeGuide.answers.goal === 'category' },
    // 步骤4: 分类统计专用：求和
    { key: 'sum', title: '每类要加总哪些金额？', desc: '可选：对每类加总金额字段（逗号分隔）。不需要就点「跳过」', type: 'sumInput',
      condition: () => analyzeGuide.answers.goal === 'category' },
    // 步骤5: 相关性专用：两列
    { key: 'corrCols', title: '比较哪两列？', desc: '填写两个数值列名（如 营业额 和 门诊人次）', type: 'corrColsInput',
      condition: () => analyzeGuide.answers.goal === 'corr' },
    // 步骤6: 找相关字段专用：目标列
    { key: 'corrTarget', title: '目标指标是哪一列？', desc: '填写要研究的指标列名（如 营业额）', type: 'corrTargetInput',
      condition: () => analyzeGuide.answers.goal === 'corrTarget' },
    // 步骤7: 趋势分析专用：数值列
    { key: 'trendField', title: '要观察趋势的数值列？', desc: '填写要分析趋势的数值列名（如 金额 / 门诊收入 / 检查人次）', type: 'trendInput',
      condition: () => analyzeGuide.answers.goal === 'trend' },
    // 步骤8: 确认
    { key: 'confirm', title: '确认并开始分析', desc: '请确认以下设置无误', type: 'confirm' },
    { key: 'results', title: '分析结果', desc: '', type: 'results' }
  ],

  start() {
    this.step = 0;
    renderAnalyzeGuide();
    updateAnalyzeNav();
  },

  reset() {
    this.step = 0;
    this.answers = {};
    renderAnalyzeGuide();
    updateAnalyzeNav();
  },

  prev() {
    if (this.step > 0) {
      this.step = findPrevAnalyzeStep(this.step);
      renderAnalyzeGuide();
      updateAnalyzeNav();
    }
  },

  next() {
    const s = this.steps[this.step];
    if (s.type === 'choice' && !this.answers[s.key]) return;
    if (s.type === 'confirm') { this.run(); return; }
    const next = findNextAnalyzeStep(this.step);
    if (next < this.steps.length) {
      this.step = next;
      renderAnalyzeGuide();
      updateAnalyzeNav();
    } else {
      this.run();
    }
  },

  skip() {
    this.answers[this.steps[this.step].key] = '';
    const next = findNextAnalyzeStep(this.step);
    if (next < this.steps.length) {
      this.step = next;
      renderAnalyzeGuide();
      updateAnalyzeNav();
    } else {
      this.run();
    }
  },

  run() {
    const a = this.answers;
    const goal = a.goal;
    const root = (a.searchFile || a.searchDir || '').trim();
    const depth = parseInt(a.searchDepth, 10) || 0;
    if (!['category', 'corr', 'corrTarget', 'trend'].includes(goal)) { statusText.textContent = '⚠ 请先在第一步选择要做什么'; return; }
    if (!root) { statusText.textContent = '⚠ 请填写数据目录/文件'; return; }
    if (goal === 'category' && !(a.categoryField || '').trim()) { statusText.textContent = '⚠ 请填写分类字段'; return; }
    if (goal === 'corr' && (!(a.corrA || '').trim() || !(a.corrB || '').trim())) { statusText.textContent = '⚠ 请填写列 A 和列 B'; return; }
    if (goal === 'corrTarget' && !(a.corrTarget || '').trim()) { statusText.textContent = '⚠ 请填写目标列'; return; }
    if (goal === 'trend' && !(a.trendField || '').trim()) { statusText.textContent = '⚠ 请填写要分析趋势的数值列'; return; }

    let config;
    if (goal === 'category') {
      config = {
        root_dirs: [root],
        search_depth: depth,
        filter_field: (a.filterField || '').trim(),
        filter_value: (a.filterValue || '').trim(),
        category_field: (a.categoryField || '').trim(),
        category_fields: (a.categoryFields || '').split(/[,，;；]/).map(s => s.trim()).filter(Boolean),
        sum_fields: (a.sumFields || '').split(/[,，;；]/).map(s => s.trim()).filter(Boolean),
      };
    } else if (goal === 'corr') {
      config = {
        root_dirs: [root],
        search_depth: depth,
        col_a: (a.corrA || '').trim(),
        col_b: (a.corrB || '').trim(),
      };
    } else if (goal === 'corrTarget') {
      config = {
        root_dirs: [root],
        search_depth: depth,
        target_col: (a.corrTarget || '').trim(),
        max_columns: 40,
      };
    } else {
      config = {
        root_dirs: [root],
        search_depth: depth,
        value_field: (a.trendField || '').trim(),
      };
    }

    // 显示"分析中"步骤
    this.answers._results = { loading: true, error: null, data: null };
    this.step = this.steps.length - 1; // 结果步骤
    renderAnalyzeGuide();
    updateAnalyzeNav();

    // 记录发起分析的标签：完成后如果该标签已不在前台，写进它的存档，不污染当前标签
    const ownerTabId = this._ownerTab || activeTabId;
    const applyResult = (result) => {
      if (ownerTabId === activeTabId) {
        this.answers._results = result;
        this.step = this.steps.length - 1;
        renderAnalyzeGuide();
        updateAnalyzeNav();
      } else {
        const owner = tabs.find(t => t.id === ownerTabId);
        if (owner) {
          owner.state = owner.state || { mode: 'analyze' };
          owner.state.analyze = owner.state.analyze || { step: 0, answers: {} };
          owner.state.analyze.answers._results = result;
          owner.state.analyze.step = this.steps.length - 1;
        }
        statusText.textContent = '✓ 后台标签的分析已完成，切过去即可查看';
      }
    };
    const doRun = async () => {
      try {
        let data;
        if (goal === 'category') {
          data = await invoke('analyze_category_stats', { config });
        } else if (goal === 'corr') {
          data = await invoke('analyze_correlation', { config });
        } else if (goal === 'corrTarget') {
          data = await invoke('analyze_correlation_target', { config });
        } else {
          data = await invoke('analyze_trend', { config });
        }
        applyResult({ loading: false, error: null, data });
      } catch (e) {
        applyResult({ loading: false, error: String(e), data: null });
      }
    };
    doRun();
  }
};

function findNextAnalyzeStep(current) {
  for (let i = current + 1; i < analyzeGuide.steps.length; i++) {
    if (!analyzeGuide.steps[i].condition || analyzeGuide.steps[i].condition()) return i;
  }
  return analyzeGuide.steps.length;
}
function findPrevAnalyzeStep(current) {
  for (let i = current - 1; i >= 0; i--) {
    if (!analyzeGuide.steps[i].condition || analyzeGuide.steps[i].condition()) return i;
  }
  return 0;
}
function renderAnalyzeGuide() {
  const content = document.getElementById('ana-guide-content');
  if (!content) { console.error('ana-guide-content 不存在'); return; }
  const s = analyzeGuide.steps[analyzeGuide.step];
  if (!s) { console.error('analyzeGuide.step 无效:', analyzeGuide.step); return; }

  // 进度条（复用查询模式的样式类）
  let idx = 0;
  document.getElementById('ana-progress').innerHTML = analyzeGuide.steps.map((st, i) => {
    if (st.condition && !st.condition()) return '';
    const cur = idx++;
    const cls = cur < analyzeGuide.step ? 'done' : cur === analyzeGuide.step ? 'active' : '';
    const line = i < analyzeGuide.steps.length - 1 ? '<div class="guide-step-line' + (cur < analyzeGuide.step ? ' done' : '') + '"></div>' : '';
    return '<div class="guide-dot ' + cls + '">' + (cur + 1) + '</div>' + line;
  }).join('');

  // 问题卡片
  let html = '<div class="guide-card"><h4>' + s.title + '</h4><p>' + s.desc + '</p>';

  if (s.type === 'choice') {
    html += '<div class="guide-options">';
    s.options.forEach(o => {
      const sel = analyzeGuide.answers[s.key] === o.value ? ' selected' : '';
      html += '<div class="guide-option' + sel + '" data-value="' + o.value + '">' + o.label + '<br><small style="font-weight:400;font-size:18px;color:var(--text-muted);">' + o.desc + '</small></div>';
    });
    html += '</div>';
  } else if (s.type === 'scopeInput') {
    html += '<div class="guide-row">';
    html += '<div><label style="font-size:19px;font-weight:600;color:var(--text-secondary);">▸ 数据目录 / 文件</label><input type="text" id="ana-input-dir" placeholder="选择或输入 Excel 目录/文件..." value="' + escapeHtml(analyzeGuide.answers.searchDir || '') + '" /><button class="btn btn-small" id="ana-browse-dir">▸ 浏览</button></div>';
    html += '<div><label style="font-size:19px;font-weight:600;color:var(--text-secondary);">¶ 指定文件（可选，填了只分析该文件）</label><input type="text" id="ana-input-file" placeholder="指定 Excel 文件路径..." value="' + escapeHtml(analyzeGuide.answers.searchFile || '') + '" /><button class="btn btn-small" id="ana-browse-file">▸ 浏览</button></div>';
    html += '<div><label style="font-size:19px;font-weight:600;color:var(--text-secondary);">⏬ 搜索深度</label><input type="number" id="ana-input-depth" value="' + (analyzeGuide.answers.searchDepth || '1') + '" min="0" max="20" style="width:80px;" title="1=只搜根目录，2=进一层子文件夹，0=不限" /></div>';
    html += '</div>';
  } else if (s.type === 'filterInput') {
    html += '<div class="guide-row">';
    html += '<div><label style="font-size:19px;font-weight:600;color:var(--text-secondary);">筛选字段（可选）</label><input type="text" id="ana-input-filter-field" placeholder="如: 医生" value="' + escapeHtml(analyzeGuide.answers.filterField || '') + '" /></div>';
    html += '<div><label style="font-size:19px;font-weight:600;color:var(--text-secondary);">筛选值（可选）</label><input type="text" id="ana-input-filter-value" placeholder="如: 张三" value="' + escapeHtml(analyzeGuide.answers.filterValue || '') + '" /></div>';
    html += '</div>';
  } else if (s.type === 'categoryInput') {
    html += '<div><label style="font-size:19px;font-weight:600;color:var(--text-secondary);">▤ 分类字段</label><input type="text" id="ana-input-category-field" placeholder="如: 病人类别 / 科室 / 收费项目" value="' + escapeHtml(analyzeGuide.answers.categoryField || '') + '" /></div>';
    html += '<div style="margin-top:8px;"><label style="font-size:19px;font-weight:600;color:var(--text-secondary);">▦ 多字段透视（可选，分号分隔多个分类字段）</label><input type="text" id="ana-input-category-fields" placeholder="如: 科室；病人类别（填了则按多个字段的组合分组，如 内科·医保）" value="' + escapeHtml(analyzeGuide.answers.categoryFields || '') + '" /></div>';
  } else if (s.type === 'sumInput') {
    html += '<div><label style="font-size:19px;font-weight:600;color:var(--text-secondary);">+ 求和字段（可选，逗号分隔）</label><input type="text" id="ana-input-sum-fields" placeholder="如: 金额,押金" value="' + escapeHtml(analyzeGuide.answers.sumFields || '') + '" /></div>';
  } else if (s.type === 'corrColsInput') {
    html += '<div class="guide-row">';
    html += '<div><label style="font-size:19px;font-weight:600;color:var(--text-secondary);">列 A</label><input type="text" id="ana-input-corr-a" placeholder="如: 营业额" value="' + escapeHtml(analyzeGuide.answers.corrA || '') + '" /></div>';
    html += '<div><label style="font-size:19px;font-weight:600;color:var(--text-secondary);">列 B</label><input type="text" id="ana-input-corr-b" placeholder="如: 门诊人次" value="' + escapeHtml(analyzeGuide.answers.corrB || '') + '" /></div>';
    html += '</div>';
  } else if (s.type === 'corrTargetInput') {
    html += '<div><label style="font-size:19px;font-weight:600;color:var(--text-secondary);">◎ 目标列</label><input type="text" id="ana-input-corr-target" placeholder="如: 营业额" value="' + escapeHtml(analyzeGuide.answers.corrTarget || '') + '" /></div>';
  } else if (s.type === 'trendInput') {
    html += '<div><label style="font-size:19px;font-weight:600;color:var(--text-secondary);">▤ 数值列</label><input type="text" id="ana-input-trend-field" placeholder="如: 金额 / 门诊收入 / 检查人次" value="' + escapeHtml(analyzeGuide.answers.trendField || '') + '" /></div>';
    html += '<p style="font-size:18px;color:var(--text-muted);margin:8px 0 0 0;">时间点从文件名 / 表名自动识别（如 <strong>2026年1月.xlsx</strong>、表名 <strong>7月</strong>）；识别不到足够月份时会退化为按文件/表排序展示。</p>';
  } else if (s.type === 'confirm') {
    html += '<div class="ana-note" style="line-height:1.9;">' + buildAnalyzeConfirmSummary() + '</div>';
  } else if (s.type === 'results') {
    html += renderAnalyzeResults();
  }

  html += '</div>';
  content.innerHTML = html;

  // 绑定事件
  if (s.type === 'choice') {
    content.querySelectorAll('.guide-option').forEach(el => {
      el.addEventListener('click', () => {
        content.querySelectorAll('.guide-option').forEach(opt => opt.classList.remove('selected'));
        el.classList.add('selected');
        analyzeGuide.answers[s.key] = el.dataset.value;
      });
    });
  }
  if (s.type === 'scopeInput') {
    const dirEl = document.getElementById('ana-input-dir');
    if (dirEl) dirEl.addEventListener('input', () => { analyzeGuide.answers.searchDir = dirEl.value; });
    const fileEl = document.getElementById('ana-input-file');
    if (fileEl) fileEl.addEventListener('input', () => { analyzeGuide.answers.searchFile = fileEl.value; });
    const depthEl = document.getElementById('ana-input-depth');
    if (depthEl) depthEl.addEventListener('input', () => { analyzeGuide.answers.searchDepth = depthEl.value; });
    const browseDirBtn = document.getElementById('ana-browse-dir');
    if (browseDirBtn) {
      browseDirBtn.addEventListener('click', async () => {
        const selected = await invoke('plugin:dialog|open', { options: { directory: true, title: '选择数据目录' } });
        if (selected) {
          document.getElementById('ana-input-dir').value = selected;
          analyzeGuide.answers.searchDir = selected;
        }
      });
    }
    const browseFileBtn = document.getElementById('ana-browse-file');
    if (browseFileBtn) {
      browseFileBtn.addEventListener('click', async () => {
        const selected = await invoke('plugin:dialog|open', { options: { title: '选择 Excel 文件' } });
        if (selected) {
          document.getElementById('ana-input-file').value = selected;
          analyzeGuide.answers.searchFile = selected;
        }
      });
    }
  }
  if (s.type === 'filterInput') {
    const fEl = document.getElementById('ana-input-filter-field');
    if (fEl) fEl.addEventListener('input', () => { analyzeGuide.answers.filterField = fEl.value; });
    const vEl = document.getElementById('ana-input-filter-value');
    if (vEl) vEl.addEventListener('input', () => { analyzeGuide.answers.filterValue = vEl.value; });
  }
  if (s.type === 'categoryInput') {
    const el = document.getElementById('ana-input-category-field');
    if (el) el.addEventListener('input', () => { analyzeGuide.answers.categoryField = el.value; });
    const fieldsEl = document.getElementById('ana-input-category-fields');
    if (fieldsEl) fieldsEl.addEventListener('input', () => { analyzeGuide.answers.categoryFields = fieldsEl.value; });
  }
  if (s.type === 'sumInput') {
    const el = document.getElementById('ana-input-sum-fields');
    if (el) el.addEventListener('input', () => { analyzeGuide.answers.sumFields = el.value; });
  }
  if (s.type === 'corrColsInput') {
    const aEl = document.getElementById('ana-input-corr-a');
    if (aEl) aEl.addEventListener('input', () => { analyzeGuide.answers.corrA = aEl.value; });
    const bEl = document.getElementById('ana-input-corr-b');
    if (bEl) bEl.addEventListener('input', () => { analyzeGuide.answers.corrB = bEl.value; });
  }
  if (s.type === 'corrTargetInput') {
    const el = document.getElementById('ana-input-corr-target');
    if (el) el.addEventListener('input', () => { analyzeGuide.answers.corrTarget = el.value; });
  }
  if (s.type === 'trendInput') {
    const el = document.getElementById('ana-input-trend-field');
    if (el) el.addEventListener('input', () => { analyzeGuide.answers.trendField = el.value; });
  }
}

function buildAnalyzeConfirmSummary() {
  const a = analyzeGuide.answers;
  const goalLabels = { category: '∑ 快速分类统计', corr: '↗ 相关性分析', corrTarget: '◎ 找相关字段', trend: '▤ 趋势分析' };
  const path = (a.searchFile || a.searchDir || '').trim();
  const depth = parseInt(a.searchDepth, 10) || 0;
  let rows = [];
  rows.push('目标：' + (goalLabels[a.goal] || '未选择'));
  rows.push('数据：' + escapeHtml(path || '（未填）') + '（深度 ' + (depth === 0 ? '不限' : depth) + '）');
  if (a.goal === 'category') {
    rows.push('筛选：' + (a.filterField ? escapeHtml(a.filterField + '=' + a.filterValue) : '不过滤'));
    rows.push('分类字段：' + escapeHtml(a.categoryField || '（未填）') + (a.categoryFields ? '（多字段透视：' + escapeHtml(a.categoryFields) + '）' : ''));
    rows.push('求和字段：' + (a.sumFields ? escapeHtml(a.sumFields) : '不加总'));
  } else if (a.goal === 'corr') {
    rows.push('比较：' + escapeHtml((a.corrA || '?') + ' ↔ ' + (a.corrB || '?')));
  } else if (a.goal === 'corrTarget') {
    rows.push('目标列：' + escapeHtml(a.corrTarget || '（未填）'));
  } else if (a.goal === 'trend') {
    rows.push('数值列：' + escapeHtml(a.trendField || '（未填）'));
  }
  return rows.join('<br>');
}

function renderAnalyzeResults() {
  const r = analyzeGuide.answers._results;
  if (!r) return '<div class="placeholder">请先完成前面的设置，点「下一步」开始分析</div>';
  if (r.loading) return '<div class="placeholder">⏳ 正在分析（首次使用该目录会自动建索引，之后很快）...</div>';
  if (r.error) return '<div style="color:#dc2626;">✕ ' + escapeHtml(r.error) + '</div>';
  const d = r.data;
  const goal = analyzeGuide.answers.goal;
  const centerEntry = analyzeDataToCenter(d, goal);
  if (centerEntry) saveToResultCenter(centerEntry);
  if (goal === 'category') return renderCategoryStatsHtml(d);
  if (goal === 'corr') return renderCorrPairHtml(d);
  if (goal === 'trend') return renderTrendHtml(d);
  return renderCorrTargetHtml(d, analyzeGuide.answers.corrTarget || '');
}

function renderCategoryStatsHtml(data) {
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
  return html;
}

function renderCorrPairHtml(d) {
  let html = '<div class="ana-note">' + escapeHtml(d.col_a) + ' ↔ ' + escapeHtml(d.col_b) + ' ｜ 两列都有数值的行：' + d.pair_count + '</div>';
  if (d.pearson_r == null) {
    html += '<div style="color:#b45309;white-space:pre-line;line-height:1.7;">' + escapeHtml(d.note) + '</div>';
  } else {
    html += '<table class="excel-table"><thead><tr><th>指标</th><th>值</th></tr></thead><tbody>';
    html += '<tr><td>Pearson 相关系数 r</td><td style="font-weight:bold;color:#0284c7;">' + d.pearson_r.toFixed(3) + '</td></tr>';
    html += '<tr><td>决定系数 R²</td><td>' + d.r2.toFixed(3) + '</td></tr>';
    html += '<tr><td>列 A 均值</td><td>' + d.mean_a.toFixed(2) + '</td></tr>';
    html += '<tr><td>列 B 均值</td><td>' + d.mean_b.toFixed(2) + '</td></tr>';
    html += '</tbody></table>';
    html += '<div style="margin-top:6px;font-size:21px;"> ' + escapeHtml(d.note) + '</div>';
  }
  return html;
}

function renderCorrTargetHtml(list, target) {
  if (!list.length) {
    return '<div class="ana-note">没有找到足够数值样本的其它字段（需要目标列与另一字段至少 3 行同时有数值）</div>';
  }
  let html = '<div class="ana-note">与「' + escapeHtml(target) + '」最相关的字段（按 |r| 从大到小）：</div>';
  html += '<table class="excel-table"><thead><tr><th>字段</th><th>r</th><th>R²</th><th>样本行数</th><th>解读</th></tr></thead><tbody>';
  for (const p of list) {
    html += '<tr><td>' + escapeHtml(p.field) + '</td><td style="font-weight:bold">' + p.pearson_r.toFixed(3) + '</td><td>' + p.r2.toFixed(3) + '</td><td>' + p.pair_count + '</td><td>' + corrLabel(p.pearson_r) + '</td></tr>';
  }
  html += '</tbody></table>';
  return html;
}

/** 趋势分析结果渲染：总体 → 相邻变化 → 时间/来源表 → 贡献最大的来源 */
function renderTrendHtml(data) {
  let html = '<div class="ana-note">▤ 数值列：' + escapeHtml(data.value_field) +
    ' ｜ 维度：' + escapeHtml(data.dimension) +
    ' ｜ 合计：' + fmtMoney(data.total) + '</div>';
  html += '<div style="margin-top:6px;font-size:21px;color:var(--text-muted);line-height:1.7;">' + escapeHtml(data.note) + '</div>';
  if (!data.points.length) return html;

  html += '<table class="excel-table"><thead><tr><th>时间 / 来源</th><th>合计</th><th>数值行数</th><th>每行平均</th></tr></thead><tbody>';
  for (const p of data.points) {
    html += '<tr><td>' + escapeHtml(p.label) + '</td><td style="font-weight:bold;color:#0284c7;">' + fmtMoney(p.sum) + '</td><td>' + p.count + '</td><td>' + fmtMoney(p.avg) + '</td></tr>';
  }
  html += '</tbody></table>';

  // 相邻变化（环比）：只对按月识别出的时间序列有意义
  if (data.dimension.indexOf('月份') === 0 && data.points.length >= 2) {
    const deltas = [];
    for (let i = 1; i < data.points.length; i++) {
      const prev = data.points[i - 1].sum;
      const cur = data.points[i].sum;
      if (prev === 0) continue;
      const diff = cur - prev;
      deltas.push({
        label: data.points[i - 1].label + ' → ' + data.points[i].label,
        diff,
        pct: (diff / prev) * 100,
      });
    }
    if (deltas.length) {
      html += '<div style="font-weight:600;margin:8px 0 4px;">↗ 相邻变化</div>';
      html += '<table class="excel-table"><thead><tr><th>时间段</th><th>变化额</th><th>变化率</th></tr></thead><tbody>';
      for (const dl of deltas) {
        const up = dl.diff >= 0;
        html += '<tr><td>' + escapeHtml(dl.label) + '</td><td style="font-weight:bold;color:' + (up ? '#059669' : '#dc2626') + ';">' + (up ? '+' : '') + fmtMoney(dl.diff) + '</td><td style="color:' + (up ? '#059669' : '#dc2626') + ';">' + (up ? '+' : '') + dl.pct.toFixed(1) + '%</td></tr>';
      }
      html += '</tbody></table>';
    }
  }

  if (data.top_sources && data.top_sources.length) {
    html += '<div style="font-weight:600;margin:8px 0 4px;">▣ 贡献最大的来源（文件 :: 表）</div>';
    html += '<table class="excel-table"><thead><tr><th>来源</th><th>合计</th><th>数值行数</th><th>占比</th></tr></thead><tbody>';
    for (const s of data.top_sources) {
      html += '<tr><td>' + escapeHtml(s.source) + '</td><td>' + fmtMoney(s.sum) + '</td><td>' + s.count + '</td><td>' + s.share.toFixed(1) + '%</td></tr>';
    }
    html += '</tbody></table>';
  }
  return html;
}

/** 分析模式结果 → 结果中心条目（分类/相关性/找相关/趋势） */
function analyzeDataToCenter(d, goal) {
  if (!d) return null;
  if (goal === 'category') {
    const sumFields = [];
    for (const st of d.stats || []) for (const s of st.sums || []) if (!sumFields.includes(s.field)) sumFields.push(s.field);
    return {
      modeName: '分析·分类统计',
      title: '按「' + (d.category_field || '') + '」分类（' + (d.stats || []).length + ' 类）',
      summary: '总行数 ' + d.total_rows + '，筛选：' + d.filter_desc,
      sheet: {
        name: '分类统计',
        headers: ['分类', '行数', '占比(%)', ...sumFields.map(f => f + ' 求和')],
        rows: (d.stats || []).map(st => [
          st.category, st.row_count, st.percent.toFixed(1),
          ...sumFields.map(f => { const it = st.sums.find(x => x.field === f); return it ? it.sum : ''; })
        ]),
      },
    };
  }
  if (goal === 'corr') {
    return {
      modeName: '分析·相关性',
      title: d.col_a + ' ↔ ' + d.col_b,
      summary: d.pearson_r == null ? d.note : 'Pearson r = ' + d.pearson_r.toFixed(3) + '，样本 ' + d.pair_count + ' 行',
      sheet: {
        name: '相关性',
        headers: ['列A', '列B', '样本行数', 'Pearson r', 'R²', '解读'],
        rows: d.pearson_r == null ? [] : [[d.col_a, d.col_b, d.pair_count, d.pearson_r, d.r2, corrLabel(d.pearson_r)]],
      },
    };
  }
  if (goal === 'trend') {
    return {
      modeName: '分析·趋势',
      title: '「' + d.value_field + '」趋势（' + (d.points || []).length + ' 个时间点）',
      summary: d.note,
      sheet: {
        name: '趋势分析',
        headers: ['时间/来源', '合计', '数值行数', '每行平均'],
        rows: (d.points || []).map(p => [p.label, p.sum, p.count, p.avg]),
      },
    };
  }
  // corrTarget
  return {
    modeName: '分析·找相关',
    title: '与「' + ((analyzeGuide && analyzeGuide.answers && analyzeGuide.answers.corrTarget) || '') + '」最相关的字段',
    summary: '共 ' + (d.length || 0) + ' 个字段',
    sheet: {
      name: '相关字段',
      headers: ['字段', 'r', 'R²', '样本行数', '解读'],
      rows: (d || []).map(p => [p.field, p.pearson_r, p.r2, p.pair_count, corrLabel(p.pearson_r)]),
    },
  };
}

/** 相关系数的通俗解读（正/负 + 强弱） */
function corrLabel(r) {
  const a = Math.abs(r);
  const strength = a >= 0.8 ? '强相关' : a >= 0.5 ? '中等相关' : a >= 0.3 ? '弱相关' : '几乎无关';
  return (r >= 0 ? '正向' : '负向') + strength;
}

function updateAnalyzeNav() {
  const s = analyzeGuide.steps[analyzeGuide.step];
  if (!s) return;
  const prevBtn = document.getElementById('ana-prev');
  const nextBtn = document.getElementById('ana-next');
  const skipBtn = document.getElementById('ana-skip');
  const resetBtn = document.getElementById('ana-reset');
  const isResults = s.type === 'results';
  const isConfirm = s.type === 'confirm';
  prevBtn.style.visibility = (analyzeGuide.step > 0) ? 'visible' : 'hidden';
  resetBtn.style.visibility = (analyzeGuide.step > 0 && !isResults) ? 'visible' : 'hidden';
  nextBtn.style.display = isResults ? 'none' : '';
  nextBtn.textContent = isConfirm ? '▶ 开始分析' : '下一步 →';
  skipBtn.style.visibility = (isConfirm || isResults) ? 'hidden' : 'visible';
}

// 上一步/下一步/跳过/重新开始
document.getElementById('ana-prev').addEventListener('click', () => analyzeGuide.prev());
document.getElementById('ana-next').addEventListener('click', () => analyzeGuide.next());
document.getElementById('ana-skip').addEventListener('click', () => analyzeGuide.skip());
document.getElementById('ana-reset').addEventListener('click', () => {
  if (confirm('确定要清空所有已填条件，重新开始吗？')) analyzeGuide.reset();
});


// ============================================================
// 工具4: 建议模式（指标提升建议，医院财务）
// ============================================================

document.getElementById('btn-rec-run').addEventListener('click', runRecommend);

// ============================================================
// 建议模式 AI 解读（V3 7.2）：
// 建议模式用本地 Excel 精确算出「目标指标画像 + 相关字段杠杆 + 分类贡献」，
// 但输出是表格/JSON，财务人员想直接看到「下一步怎么办」。
// 于是把最近一次分析结果（lastRecommendData）交给本地小模型（llm_recommendations），
// 生成大白话提升建议。数字全部来自软件精确计算，模型只负责翻译与排序。
// 相关后端：knowledge::interpret_recommendations；反馈收集（👍/👎）见下方 7.3 区域。
// ============================================================

// V3 7.2：保存最近一次建议模式分析结果，供"AI 解读"按钮转交本地小模型
let lastRecommendData = null;

/** 金额格式化：保留两位小数、千分位，非数字显示 — */
function fmtMoney(v) {
  if (v == null || isNaN(v)) return '—';
  return v.toLocaleString('zh-CN', { maximumFractionDigits: 2 });
}

/** 建议模式主流程：把 目标指标+数据范围 交给后端综合分析 */
async function runRecommend() {
  const root = document.getElementById('rec-dir').value.trim();
  const target = document.getElementById('rec-target').value.trim();
  if (!root) { statusText.textContent = '⚠ 请填写数据目录/文件'; return; }
  if (!target) { statusText.textContent = '⚠ 请填写想提升的指标'; return; }
  const config = {
    root_dirs: [root],
    search_depth: parseInt(document.getElementById('rec-depth').value, 10) || 0,
    target_col: target,
    max_columns: 60,
  };
  const box = document.getElementById('rec-result');
  box.dataset.opOwner = String(activeTabId);   // 标记结果归属的标签
  box.innerHTML = '<div class="placeholder">⏳ 正在综合分析（需扫描各字段与目标的相关性，首次建索引稍慢）...</div>';
  statusText.textContent = '✦ 正在生成建议...';
  try {
    const d = await invoke('analyze_recommendations', { config });
    lastRecommendData = d;   // 供 AI 解读使用（数字全部来自精确计算）
    if (stashBackgroundResult(box, () => renderRecommend(box, d), ['rec-result'])) return;
    renderRecommend(box, d);
    statusText.textContent = '✓ 建议生成完成';
  } catch (e) {
    if (stashBackgroundResult(box, () => { box.innerHTML = '<div style="color:#dc2626;">✕ ' + escapeHtml(String(e)) + '</div>'; }, ['rec-result'])) return;
    box.innerHTML = '<div style="color:#dc2626;">✕ ' + escapeHtml(String(e)) + '</div>';
    statusText.textContent = '✕ 建议生成失败';
  }
}

/** 渲染建议结果：总体画像 → 建议清单 → 相关字段证据 → 分类洞察 → 注意事项 */
function renderRecommend(box, d) {
  const centerEntry = recommendDataToCenter(d);
  if (centerEntry) saveToResultCenter(centerEntry);
  let html = '<div class="ana-note">◎ 目标指标：' + escapeHtml(d.target) +
    ' ｜ 有效数值行：' + d.target_valid_rows +
    ' ｜ 合计：' + fmtMoney(d.target_sum) +
    ' ｜ 每行平均：' + fmtMoney(d.target_mean) + '</div>';

  // 总体结论（分析师式的总结语）
  html += '<div style="margin:10px 0;padding:12px 14px;background:var(--accent-light);border-left:4px solid var(--accent);border-radius:6px;font-size:22px;line-height:1.7;"> ' + escapeHtml(d.summary) + '</div>';

  // 双向归因：指标上升时看什么 / 下降时查什么
  if (d.rise_insights && d.rise_insights.length) {
    html += '<div style="font-weight:600;margin:8px 0 4px;">↗ 指标上升时（驱动因素）</div>';
    html += '<div style="padding:10px 12px;background:rgba(16,185,129,.08);border-left:4px solid #10b981;border-radius:6px;font-size:21px;line-height:1.8;">';
    for (const s of d.rise_insights) html += '· ' + escapeHtml(s) + '<br>';
    html += '</div>';
  }
  if (d.fall_insights && d.fall_insights.length) {
    html += '<div style="font-weight:600;margin:8px 0 4px;">↘ 指标下降时（优先排查方向）</div>';
    html += '<div style="padding:10px 12px;background:rgba(245,158,11,.08);border-left:4px solid #f59e0b;border-radius:6px;font-size:21px;line-height:1.8;">';
    for (const s of d.fall_insights) html += '· ' + escapeHtml(s) + '<br>';
    html += '</div>';
  }

  // 提升建议清单（最可操作的部分）
  if (d.suggestions.length) {
    html += '<div style="font-weight:600;margin:8px 0 4px;">✓ 提升建议</div><ol style="margin:0 0 8px 20px;line-height:1.8;">';
    for (const s of d.suggestions) html += '<li>' + escapeHtml(s) + '</li>';
    html += '</ol>';
  }

  // 相关字段证据表（精确关系）
  if (d.related_fields.length) {
    html += '<div style="font-weight:600;margin:8px 0 4px;">↔ 相关字段证据（与目标指标的关系）</div>';
    html += '<table class="excel-table"><thead><tr><th>字段</th><th>方向</th><th>强度</th><th>r</th><th>R²</th><th>成对样本</th><th>字段均值</th><th>分析</th></tr></thead><tbody>';
    for (const f of d.related_fields) {
      html += '<tr><td>' + escapeHtml(f.field) + '</td><td>' + f.direction + '</td><td>' + f.strength +
        '</td><td style="font-weight:bold">' + f.pearson_r.toFixed(3) +
        '</td><td>' + f.r2.toFixed(3) +
        '</td><td>' + f.pair_count +
        '</td><td>' + fmtMoney(f.field_mean) +
        '</td><td style="font-size:19px;color:var(--text-muted);max-width:360px;">' + escapeHtml(f.advice) + '</td></tr>';
    }
    html += '</tbody></table>';
  }

  // 分类洞察（重点类别 + 高/低价值类别，模糊关系）
  for (const ci of d.category_insights) {
    html += '<div style="font-weight:600;margin:10px 0 4px;">▤ 分类洞察（' + escapeHtml(ci.field) + '）</div>';
    html += '<div style="padding:10px 12px;background:rgba(16,185,129,.08);border-left:4px solid #10b981;border-radius:6px;font-size:21px;line-height:1.7;">' + escapeHtml(ci.insight) + '</div>';
    html += '<table class="excel-table" style="margin-top:6px;"><thead><tr><th>分类</th><th>行数</th><th>合计</th><th>占比</th><th>每行均值</th></tr></thead><tbody>';
    for (const t of ci.top) {
      html += '<tr><td>' + escapeHtml(t.category) + '</td><td>' + t.row_count +
        '</td><td>' + fmtMoney(t.sum) +
        '</td><td>' + t.share.toFixed(1) + '%</td><td>' + fmtMoney(t.avg) + '</td></tr>';
    }
    html += '</tbody></table>';
  }

  // 注意事项（数据质量问题）
  if (d.warnings.length) {
    html += '<div style="font-weight:600;margin:10px 0 4px;">⚠ 注意事项</div>';
    for (const w of d.warnings) html += '<div style="color:#b45309;font-size:21px;line-height:1.7;">· ' + escapeHtml(w) + '</div>';
  }
  box.innerHTML = html;
}

/** AI 解读（V3 7.2）：把最近一次建议分析结果交给本地小模型，生成"下一步怎么办" */
async function runRecommendAi() {
  const btn = document.getElementById('btn-rec-ai');
  const box = document.getElementById('rec-ai-result');
  if (!btn || !box) return;
  if (!lastRecommendData) {
    box.innerHTML = '<div style="color:var(--text-muted);font-size:19px;">请先点击「✦ 生成建议」得到分析结果，再让 AI 解读。</div>';
    return;
  }
  const q = (document.getElementById('rec-ai-question')?.value || '').trim();
  btn.disabled = true;
  box.innerHTML = '<div style="color:var(--text-muted);font-size:19px;">✳ 正在用本地小模型解读（首次需下载模型并加载，约 30~60 秒，请耐心等待）...</div>';
  try {
    const answer = await invoke('llm_recommendations', { question: q, result: lastRecommendData });
    box.innerHTML = escapeHtml(answer);
    // V3 7.3：解读成功后显示 👍/👎，让用户把满意答案沉淀进本地语料库
    const fbQ = q || ('全面分析目标指标：' + (lastRecommendData?.target || '建议模式结果'));
    showFeedbackBar('rec', fbQ, answer);
  } catch (e) {
    box.innerHTML = '<div style="color:#dc2626;font-size:19px;">✕ AI 解读失败: ' + escapeHtml(e?.message || e) + '</div>';
  } finally {
    btn.disabled = false;
  }
}
document.getElementById('btn-rec-ai')?.addEventListener('click', runRecommendAi);
document.getElementById('rec-ai-question')?.addEventListener('keydown', (e) => { if (e.key === 'Enter') runRecommendAi(); });

// ============================================================
// 反馈语料（V3 7.3）：AI 解读结果下方显示 👍/👎
// 用户点👍 → 把「问题 + 答案 + rating=1」追加进本地语料库（供 V4 微调）；
// 点👎 → rating=0，微调时做负样本。完全本地保存，不上传任何数据。
// ============================================================

// 最近一次解读内容：source='kb'（知识库智能解读）/ 'rec'（建议模式 AI 解读）
const lastFeedback = {};

/** 解读成功后调用：显示对应来源的反馈栏，记录本次问题+答案 */
function showFeedbackBar(source, question, answer, history) {
  // history：当前轮之前的对话历史（V3 7.6 追问），随反馈一起存进语料库供 sharegpt 导出
  lastFeedback[source] = { question, answer, history: history || [] };
  const bar = document.getElementById(source === 'kb' ? 'llm-feedback' : 'rec-ai-feedback');
  const msg = document.getElementById(source === 'kb' ? 'llm-feedback-msg' : 'rec-ai-feedback-msg');
  if (bar) bar.style.display = 'flex';
  if (msg) { msg.textContent = ''; msg.style.color = '#10b981'; }
}

/** 点👍/👎：把本次问题+答案写入本地反馈语料库 */
async function sendFeedback(source, rating) {
  const fb = lastFeedback[source];
  if (!fb || !fb.answer) return;
  const msg = document.getElementById(source === 'kb' ? 'llm-feedback-msg' : 'rec-ai-feedback-msg');
  try {
    const tip = await invoke('feedback_log', { source, question: fb.question, answer: fb.answer, rating, history: fb.history || [] });
    if (msg) msg.textContent = '✓ ' + tip;
    try { statusText.textContent = '✓ ' + tip; } catch (_) {}
  } catch (e) {
    if (msg) { msg.style.color = '#dc2626'; msg.textContent = '✕ 保存失败: ' + (e?.message || e); }
  }
}

// 绑定两个解读区的 👍/👎 按钮（面板 DOM 是单实例，绑定一次即可）
document.getElementById('btn-rec-ai-like')?.addEventListener('click', () => sendFeedback('rec', 1));
document.getElementById('btn-rec-ai-dislike')?.addEventListener('click', () => sendFeedback('rec', 0));
document.getElementById('btn-llm-like')?.addEventListener('click', () => sendFeedback('kb', 1));
document.getElementById('btn-llm-dislike')?.addEventListener('click', () => sendFeedback('kb', 0));

// ============================================================
// 语料反哺（V3 7.4）：把本地反馈语料导出成微调数据，供 V4 训练本地小模型
//   - alpaca：rating=1 的满意反馈 → LLaMA-Factory SFT 数据集（instruction=input=output）
//   - dpo：同一问题同时有👍/👎 → 偏好对齐训练集（chosen=👍答案、rejected=👎答案）
// 完全本地操作，导出到用户自选目录（文件名带时间戳，不覆盖旧文件）。
// 对应后端：feedback_export_alpaca / feedback_export_dpo（见 knowledge.rs）。
// ============================================================

const feedbackStatsEl = document.getElementById('feedback-stats');
const feedbackExportMsg = document.getElementById('feedback-export-msg');
const feedbackExportAlpacaBtn = document.getElementById('feedback-export-alpaca-btn');
const feedbackExportDpoBtn = document.getElementById('feedback-export-dpo-btn');
const feedbackExportSharegptBtn = document.getElementById('feedback-export-sharegpt-btn');

/** 刷新语料统计：总条数 / 👍 / 👎 / 来源分布（kb=知识库、rec=建议模式） */
async function refreshFeedbackStats() {
  if (!feedbackStatsEl) return;
  try {
    const s = await invoke('feedback_stats');
    feedbackStatsEl.innerHTML = '已收集 <b>' + s.count + '</b> 条反馈（有用 ' + s.up +
      ' / 没用 ' + s.down + '，知识库 ' + s.kb + ' / 建议模式 ' + s.rec + '）';
  } catch (e) {
    feedbackStatsEl.textContent = '语料统计失败: ' + (e?.message || e);
  }
}

/** 导出微调语料：kind='alpaca'（SFT 正样本）或 'dpo'（偏好对） */
async function exportFeedback(kind) {
  if (!window.__TAURI__) {
    if (feedbackExportMsg) feedbackExportMsg.textContent = '⚠ 非 Tauri 环境无法导出';
    return;
  }
  // 先让用户选导出目录（与知识库"选择要学习的目录"同一套对话框）
  const selected = await invoke('plugin:dialog|open', {
    options: { directory: true, multiple: false, title: '选择导出目录（微调语料 JSON 将写入这里）' },
  }).catch(() => null);
  if (!selected) return; // 用户取消选择
  if (feedbackExportMsg) feedbackExportMsg.textContent = '⏳ 正在导出，请稍候...';
  try {
    const msg = kind === 'dpo'
      ? await invoke('feedback_export_dpo', { outDir: String(selected) })
      : kind === 'sharegpt'
        ? await invoke('feedback_export_sharegpt', { outDir: String(selected) })
        : await invoke('feedback_export_alpaca', { outDir: String(selected) });
    if (feedbackExportMsg) { feedbackExportMsg.style.color = '#10b981'; feedbackExportMsg.textContent = msg; }
    try { statusText.textContent = '✓ ' + msg.split('\n')[0]; } catch (_) {}
    await refreshFeedbackStats();
  } catch (e) {
    if (feedbackExportMsg) { feedbackExportMsg.style.color = '#dc2626'; feedbackExportMsg.textContent = '✕ ' + (e?.message || e); }
  }
}

if (feedbackExportAlpacaBtn) feedbackExportAlpacaBtn.addEventListener('click', () => exportFeedback('alpaca'));
if (feedbackExportDpoBtn) feedbackExportDpoBtn.addEventListener('click', () => exportFeedback('dpo'));
if (feedbackExportSharegptBtn) feedbackExportSharegptBtn.addEventListener('click', () => exportFeedback('sharegpt'));
refreshFeedbackStats();

/** 建议模式结果 → 结果中心条目（相关字段证据表 + 分类洞察表） */
function recommendDataToCenter(d) {
  if (!d) return null;
  const sheets = [];
  if (d.related_fields && d.related_fields.length) {
    sheets.push({
      name: '相关字段证据',
      headers: ['字段', '方向', '强度', 'r', 'R²', '成对样本', '字段均值', '分析'],
      rows: d.related_fields.map(f => [f.field, f.direction, f.strength, f.pearson_r, f.r2, f.pair_count, f.field_mean, f.advice]),
    });
  }
  for (const ci of (d.category_insights || [])) {
    sheets.push({
      name: '分类洞察-' + ci.field,
      headers: ['分类', '行数', '合计', '占比(%)', '每行均值'],
      rows: (ci.top || []).map(t => [t.category, t.row_count, t.sum, t.share.toFixed(1), t.avg]),
    });
  }
  if (!sheets.length) return null;
  return {
    modeName: '建议',
    title: '目标指标：' + d.target,
    summary: '有效数值行 ' + d.target_valid_rows + '，合计 ' + fmtMoney(d.target_sum),
    sheet: sheets.length === 1 ? sheets[0] : {
      name: '建议综合',
      headers: ['内容'],
      rows: [],
    },
    sheets,   // 多表：导出时用 sheets（见 exportCenterSelected）
  };
}


// ============================================================
// 结果中心（阶段A）：各模式结果自动汇总 → 勾选合并导出到同一个 Excel
// ============================================================

const resultCenterItems = [];   // { id, time, modeName, title, summary, sheet }
const resultCenterSavedKeys = new Set();   // 去重：同一份结果重复渲染时不重复入中心
let resultCenterSeq = 0;

/** 把一份结果存入结果中心（重复渲染同一份结果会自动去重） */
function saveToResultCenter(entry) {
  if (!entry) return;
  const sheets = entry.sheets && entry.sheets.length ? entry.sheets : (entry.sheet ? [entry.sheet] : []);
  if (!sheets.length) return;
  const key = entry.modeName + '|' + JSON.stringify(sheets);
  if (resultCenterSavedKeys.has(key)) return;
  resultCenterSavedKeys.add(key);
  if (resultCenterSavedKeys.size > 500) resultCenterSavedKeys.clear();
  resultCenterItems.unshift({
    id: ++resultCenterSeq,
    time: new Date(),
    modeName: entry.modeName || '结果',
    title: entry.title || '',
    summary: entry.summary || '',
    sheets,
  });
  if (resultCenterItems.length > 200) resultCenterItems.length = 200;
  renderCenterList();
}

/** 渲染结果中心列表（勾选框 + 标题 + 摘要） */
function renderCenterList() {
  const list = document.getElementById('center-list');
  if (!list) return;
  if (!resultCenterItems.length) {
    list.innerHTML = '<div class="placeholder">还没有结果。在查询 / 分析 / 建议 / 智能 / 文本 模式中完成一次操作后，结果会自动出现在这里。</div>';
    return;
  }
  let html = '';
  for (const item of resultCenterItems) {
    html += '<div class="center-item" data-id="' + item.id + '">' +
      '<label class="center-check"><input type="checkbox" class="center-item-check" data-id="' + item.id + '" /></label>' +
      '<div class="center-body">' +
        '<div class="center-head">' +
          '<span class="center-mode">' + escapeHtml(item.modeName) + '</span>' +
          '<span class="center-title">' + escapeHtml(item.title) + '</span>' +
          '<span class="center-time">' + item.time.toLocaleTimeString('zh-CN', { hour12: false }) + '</span>' +
        '</div>' +
        '<div class="center-summary">' + escapeHtml(item.summary) + '</div>' +
      '</div>' +
    '</div>';
  }
  list.innerHTML = html;
}

/** 导出勾选的结果：每个结果写入同一个 Excel 的一个工作表 */
async function exportCenterSelected() {
  const checks = Array.from(document.querySelectorAll('.center-item-check:checked'));
  if (!checks.length) { statusText.textContent = '⚠ 请先勾选要导出的结果'; return; }
  const ids = new Set(checks.map(c => parseInt(c.dataset.id, 10)));
  const items = resultCenterItems.filter(it => ids.has(it.id));
  const sheets = [];
  for (const it of items) {
    if (it.sheets && it.sheets.length > 1) {
      // 一个结果含多个工作表（如建议模式：相关字段 + 分类洞察）：各自保留表名
      for (const sh of it.sheets) sheets.push({ name: sh.name || '结果', headers: sh.headers, rows: sh.rows });
    } else {
      const sh = (it.sheets && it.sheets[0]) || { headers: [], rows: [] };
      sheets.push({
        name: (it.modeName.replace(/\s+/g, '') + '-' + it.title).slice(0, 31) || '结果',
        headers: sh.headers,
        rows: sh.rows,
      });
    }
  }
  // 工作表名去重：同名时自动加 -2、-3（Excel 不允许同名表）
  const usedNames = new Set();
  for (const sh of sheets) {
    let base = (sh.name || '结果').slice(0, 31);
    let name = base;
    let n = 2;
    while (usedNames.has(name)) {
      const suffix = '-' + n;
      name = base.slice(0, 31 - suffix.length) + suffix;
      n++;
    }
    usedNames.add(name);
    sh.name = name;
  }
  try {
    statusText.textContent = '↓ 正在导出...';
    const selected = await invoke('plugin:dialog|save', {
      options: {
        title: '保存合并导出 Excel',
        defaultPath: '结果中心导出.xlsx',
        filters: [{ name: 'Excel 文件', extensions: ['xlsx'] }]
      }
    });
    if (!selected) { statusText.textContent = '已取消导出'; return; }
    const result = await invoke('export_results_to_excel', { sheets, outputPath: selected });
    statusText.textContent = '✓ ' + result;
  } catch (e) {
    statusText.textContent = '✕ 导出失败: ' + e;
  }
}

document.getElementById('center-export').addEventListener('click', exportCenterSelected);
document.getElementById('center-select-all').addEventListener('click', () => {
  const checks = document.querySelectorAll('.center-item-check');
  const allChecked = checks.length > 0 && Array.from(checks).every(c => c.checked);
  checks.forEach(c => { c.checked = !allChecked; });
});
document.getElementById('center-clear').addEventListener('click', () => {
  if (!resultCenterItems.length) return;
  if (!confirm('确定清空结果中心列表吗？')) return;
  resultCenterItems.length = 0;
  resultCenterSavedKeys.clear();
  renderCenterList();
});

/** 普通搜索明细 → 工作表（列名自动收集，与高级模式表格一致） */
function exactSheetFromResults(results, name) {
  const allColumns = [];
  const seen = new Set();
  for (const r of results) {
    for (const col of Object.keys(r.row_data || {})) {
      if (!seen.has(col)) { seen.add(col); allColumns.push(col); }
    }
  }
  return {
    name,
    headers: ['文件名', '工作表', '行号', '匹配列', ...allColumns],
    rows: results.map(r => [
      r.filename, r.sheet_name, r.row_number, r.matched_column,
      ...allColumns.map(c => (r.row_data || {})[c] || '')
    ]),
  };
}

/** 聚合统计 → 工作表（求和 / 去重种类 / Σ合计 展平为行） */
function aggregateSheet(aggregations) {
  const rows = [];
  for (const ag of aggregations) {
    for (const s of (ag.sums || [])) rows.push([ag.keyword, '求和', s.field, s.sum, s.count]);
    for (const dc of (ag.distinct_counts || [])) rows.push([ag.keyword, '去重种类', dc.field, dc.distinct_count, dc.total_count]);
    if (ag.grand_total) rows.push([ag.keyword, 'Σ合计', '—', ag.grand_total.total, '']);
  }
  return { name: '聚合统计', headers: ['关键字', '类型', '字段', '值', '数值个数'], rows };
}

/** 查询模式结果 → 结果中心条目（判断/统计/聚合/明细） */
function guideDataToCenter(d) {
  if (d.presence_mode && d.presence) {
    const yes = d.presence.filter(p => p.present === '是').length;
    return { modeName: '查询·判断', title: '判断是否出现（' + d.presence.length + ' 项）', summary: '出现 ' + yes + ' 项 / 未出现 ' + (d.presence.length - yes) + ' 项', sheet: { name: '判断是否出现', headers: ['关键字', '是否出现'], rows: d.presence.map(p => [p.keyword, p.present]) } };
  }
  if (d.count_mode && d.counts) {
    return { modeName: '查询·统计', title: '统计出现次数（' + d.counts.length + ' 项）', summary: '共统计 ' + d.counts.length + ' 个关键字', sheet: { name: '统计次数', headers: ['关键字', '次数'], rows: d.counts.map(c => [c.keyword, c.count]) } };
  }
  if (d.aggregate_mode && d.aggregations) {
    return { modeName: '查询·聚合', title: '聚合统计（' + d.aggregations.length + ' 个关键字）', summary: '共统计 ' + d.aggregations.length + ' 个关键字', sheet: aggregateSheet(d.aggregations) };
  }
  const resultsList = d.multi_results || d.batch_results;
  if (resultsList && resultsList.length) {
    const allExact = resultsList.flatMap(r => r.exact_results || []);
    if (allExact.length) {
      return { modeName: '查询·明细', title: '搜索明细（' + allExact.length + ' 条）', summary: '精确匹配 ' + allExact.length + ' 条', sheet: exactSheetFromResults(allExact, '搜索明细') };
    }
  }
  return null;
}

/** 智能模式搜索结果 → 结果中心（复用查询模式的转换逻辑，只改模式名） */
function saveSearchDataToCenter(data, modeName) {
  const entry = guideDataToCenter(data);
  if (!entry) return;
  entry.modeName = modeName;
  saveToResultCenter(entry);
}

// ============================================================
// 模板模式（阶段D）：粘贴一段「目标/数据/比较…」描述，
// 解析后自动在后台生成一个标签页执行（不跳转、不打断当前页面）
// ============================================================

/** 软件每个功能对应的模板窗口：进入后展示该功能的模板文字框 */
const TEMPLATE_FEATURES = [
  { id: 'corr', icon: '↗', name: '相关性分析', group: '分析模式', desc: '看两个数值列有没有关系（如 营业额 ↔ 门诊人次）', skeleton: '目标：↗ 相关性分析\n数据：\n比较： ↔ ', example: '目标：↗ 相关性分析\n数据：D:\\医院数据\\2026年（深度 不限）\n比较：营业额 ↔ 门诊人次' },
  { id: 'corrTarget', icon: '◎', name: '找相关字段', group: '分析模式', desc: '给定一个指标，找出和它最相关的字段', skeleton: '目标：◎ 找相关字段\n数据：\n目标列：', example: '目标：◎ 找相关字段\n数据：D:\\医院数据\\2026年\n目标列：营业额' },
  { id: 'category', icon: '∑', name: '快速分类统计', group: '分析模式', desc: '按字段分组统计数量 / 占比 / 金额', skeleton: '目标：∑ 快速分类统计\n数据：\n分类字段：\n筛选：\n求和字段：', example: '目标：∑ 快速分类统计\n数据：D:\\医院数据\\2026年\n筛选：医生=张三\n分类字段：病人类别\n求和字段：金额' },
  { id: 'trend', icon: '▤', name: '趋势分析', group: '分析模式', desc: '看金额 / 数量随时间（月份）变化', skeleton: '目标：▤ 趋势分析\n数据：\n数值列：', example: '目标：▤ 趋势分析\n数据：D:\\医院数据\\2026年（深度 不限）\n数值列：金额' },
  { id: 'recommend', icon: '✦', name: '建议模式', group: '建议模式', desc: '告诉软件想提升的指标，给出提升建议', skeleton: '目标：✦ 建议模式\n数据：\n指标：', example: '目标：✦ 建议模式\n数据：D:\\医院数据\\2026年\n指标：营业额' },
  { id: 'presence', icon: '✓', name: '判断是否出现', group: '查询模式', desc: '名单里的人 / 号是否在这些 Excel 里出现', skeleton: '目标：✓ 判断是否出现\n数据：\n关键字：', example: '目标：✓ 判断是否出现\n数据：D:\\医院数据\\2026年\n关键字：张三；住院号12345' },
  { id: 'count', icon: '#', name: '统计出现次数', group: '查询模式', desc: '每个关键字在这些 Excel 里出现多少行', skeleton: '目标：# 统计出现次数\n数据：\n关键字：', example: '目标：# 统计出现次数\n数据：D:\\医院数据\\2026年\n关键字：张三；李四' },
  { id: 'aggregate', icon: '▤', name: '聚合统计', group: '查询模式', desc: '对匹配行求和 / 合计 / 去重', skeleton: '目标：▤ 聚合统计\n数据：\n关键字：\n求和字段：', example: '目标：▤ 聚合统计\n数据：D:\\医院数据\\2026年\n关键字：内科；外科\n求和字段：金额' },
  { id: 'search', icon: '¶', name: '普通搜索', group: '查询模式', desc: '查看匹配的每一条明细记录', skeleton: '目标：¶ 普通搜索\n数据：\n关键字：', example: '目标：¶ 普通搜索\n数据：D:\\医院数据\\2026年\n关键字：张三' },
  { id: 'text', icon: '⌕', name: '文本搜索', group: '文本搜索', desc: '在 txt / md / 代码等文本文件里搜文字', skeleton: '目标：¶ 文本搜索\n数据：\n关键字：', example: '目标：¶ 文本搜索\n数据：D:\\资料\\报告\n关键字：检查报告' },
  { id: 'smart', icon: '✳', name: '财务分析大师', group: '智能', desc: '用大白话说想分析什么，自动识别功能并预填好参数，你确认后后台运行', skeleton: '目标：✳ 财务分析大师\n数据：\n问题：', example: '目标：✳ 财务分析大师\n数据：D:\\医院数据\\2026年\n问题：营业额下降，和哪些字段最相关' },
];

let templateCurrentFeature = null;   // 当前正在编辑的功能 id（null=在功能列表）
const templateDrafts = {};           // 每个功能各自的草稿（返回列表再进入时保留）

/** 渲染功能模板列表（展示板式网格） */
function renderTemplateFeatureList() {
  const grid = document.getElementById('tpl-feature-grid');
  if (!grid) return;
  let html = '';
  for (const f of TEMPLATE_FEATURES) {
    html += '<div class="tpl-feature-card" data-id="' + f.id + '">' +
      '<span class="tpl-feature-icon">' + f.icon + '</span>' +
      '<span class="tpl-feature-name">' + f.name + '</span>' +
      '<span class="tpl-feature-group">' + f.group + '</span>' +
      '<span class="tpl-feature-desc">' + escapeHtml(f.desc) + '</span>' +
      '<span class="tpl-feature-skeleton">' + escapeHtml(f.skeleton) + '</span>' +
    '</div>';
  }
  grid.innerHTML = html;
  grid.querySelectorAll('.tpl-feature-card').forEach(card => {
    card.addEventListener('click', () => openTemplateFeature(card.dataset.id));
  });
}

/** 进入某个功能：默认打开「逐步引导」界面（智慧入口），
 *  没有引导定义的功能退回旧版模板文字编辑器。
 *  模板文字草稿(templateDrafts)与引导草稿(templateWizardDrafts)各自独立保存。 */
function openTemplateFeature(id) {
  const f = TEMPLATE_FEATURES.find(x => x.id === id);
  if (!f) return;
  templateCurrentFeature = id;
  document.getElementById('tpl-title').textContent = f.icon + ' ' + f.name + ' — ' + f.desc;
  const ta = document.getElementById('tpl-input');
  ta.value = templateDrafts[id] !== undefined ? templateDrafts[id] : f.skeleton;
  if (TEMPLATE_GUIDES[id]) {
    // 进入引导界面：恢复该功能的引导草稿（没有则从头开始，预填步骤默认值）
    templateView = 'wizard';
    templateWizard.featureId = id;
    templateWizard.step = 0;
    templateWizard.answers = templateWizardDrafts[id] ? JSON.parse(JSON.stringify(templateWizardDrafts[id])) : {};
    for (const st of TEMPLATE_GUIDES[id].steps) {
      if (st.default !== undefined && templateWizard.answers[st.key] === undefined) templateWizard.answers[st.key] = st.default;
    }
  } else {
    templateView = 'editor';
  }
  renderTemplateView();
}

/** 返回功能列表（分别保存 模板文字草稿 + 引导草稿） */
function backTemplateFeatureList() {
  const ta = document.getElementById('tpl-input');
  if (templateCurrentFeature) {
    templateDrafts[templateCurrentFeature] = ta.value;
    if (TEMPLATE_GUIDES[templateCurrentFeature]) {
      templateWizardDrafts[templateCurrentFeature] = JSON.parse(JSON.stringify(templateWizard.answers || {}));
    }
  }
  templateCurrentFeature = null;
  templateView = 'list';
  templateWizard.step = 0;
  templateWizard.featureId = null;
  document.getElementById('tpl-editor').style.display = 'none';
  document.getElementById('tpl-wizard').style.display = 'none';
  document.getElementById('tpl-feature-list').style.display = 'block';
  renderTemplateFeatureList();
}

document.getElementById('tpl-back').addEventListener('click', backTemplateFeatureList);

/** 识别目标行 → 对应模式与目标类型 */
function detectTemplateGoal(text) {
  if (text.includes('找相关') || text.includes('最相关')) return { mode: 'analyze', goal: 'corrTarget' };
  if (text.includes('相关性分析') || text.includes('相关')) return { mode: 'analyze', goal: 'corr' };
  if (text.includes('分类统计') || text.includes('分类')) return { mode: 'analyze', goal: 'category' };
  if (text.includes('趋势')) return { mode: 'analyze', goal: 'trend' };
  if (text.includes('建议') || text.includes('提升') || text.includes('提高') || text.includes('怎么涨')) return { mode: 'recommend', goal: 'recommend' };
  if (text.includes('判断是否出现') || text.includes('是否出现') || text.includes('在不在')) return { mode: 'guide', goal: 'presence' };
  if (text.includes('出现多少次') || text.includes('出现几次') || text.includes('次数')) return { mode: 'guide', goal: 'count' };
  if (text.includes('聚合') || text.includes('求和') || text.includes('合计')) return { mode: 'guide', goal: 'aggregate' };
  if (text.includes('文本搜索')) return { mode: 'text', goal: 'text' };
  if (text.includes('搜索')) return { mode: 'guide', goal: 'search' };
  return null;
}

/** 从「数据」行提取路径与深度：D:\...xlsx（深度 不限） */
function extractTemplatePathAndDepth(line) {
  let path = line;
  let depth = null;
  const m = line.match(/[（(]\s*深度\s*[:：]?\s*([^\s）)]+)\s*[）)]/);
  if (m) {
    const d = m[1];
    depth = (d === '不限' || d === '无限' || d === '0') ? 0 : (parseInt(d, 10) || 0);
    path = line.replace(m[0], '').trim();
  } else {
    const m2 = line.match(/深度\s*[:：]?\s*([^\s]+)/);
    if (m2) {
      const d = m2[1];
      depth = (d === '不限' || d === '无限' || d === '0') ? 0 : (parseInt(d, 10) || 0);
      path = line.replace(m2[0], '').trim();
    }
  }
  return { path, depth };
}

/** 拆「比较」行：病种 ↔ 医保 → ['病种','医保'] */
function splitTemplateCompare(v) {
  return v.split(/\s*(?:↔|←|→|vs\.?|VS\.?|和|与|、|,|，|;|；)\s*/).map(s => s.trim()).filter(Boolean);
}

/** 拆「筛选」行：医生=张三 → { field, value } */
function splitTemplateFilter(v) {
  const m = v.match(/^([^=＝:：]+)\s*[=＝:：]\s*(.+)$/);
  return m ? { field: m[1].trim(), value: m[2].trim() } : null;
}

/**
 * 解析模板文本（整段可编辑的自由文字）。
 * 返回 { goal, mode, goalText, cards, answers, error }
 * cards 用于展示板：{ key, value, start, end }，start/end 是整段文本中的字符偏移。
 */
function parseTemplateText(text) {
  const norm = String(text || '').replace(/\r\n/g, '\n').replace(/\r/g, '\n');
  const rawLines = norm.split('\n');
  const kv = {};
  const cards = [];
  let offset = 0;
  for (const raw of rawLines) {
    const line = raw.trim();
    const m = line.match(/^([^\s:：]+)\s*[:：]\s*(.*)$/);
    if (m && m[2].trim()) {
      const key = m[1].trim();
      kv[key] = m[2].trim();
      cards.push({ key, value: m[2].trim(), start: offset, end: offset + raw.length });
    }
    offset += raw.length + 1;
  }
  const goalText = (kv['目标'] || '').trim();
  const detected = goalText ? detectTemplateGoal(goalText) : null;
  const dataLine = (kv['数据'] || kv['目录'] || '').trim();
  const { path, depth } = extractTemplatePathAndDepth(dataLine);
  const answers = { searchDir: path, searchDepth: depth };
  if (kv['深度'] !== undefined) {
    const d = (kv['深度'] || '').trim();
    answers.searchDepth = (d === '不限' || d === '无限' || d === '0') ? 0 : (parseInt(d, 10) || 0);
  }

  if (!detected) {
    return { goal: null, mode: null, goalText, cards, answers, error: goalText ? '无法识别目标（示例：目标：↗ 相关性分析 / ∑ 快速分类统计 / ✦ 建议模式 / ✓ 判断是否出现）' : '缺少「目标」行（示例：目标：↗ 相关性分析）' };
  }

  const a = answers;
  const g = detected.goal;
  if (g === 'corr') {
    const cols = splitTemplateCompare(kv['比较'] || '');
    a.corrA = cols[0] || '';
    a.corrB = cols[1] || '';
  } else if (g === 'corrTarget') {
    a.corrTarget = (kv['目标列'] || kv['指标'] || '').trim();
  } else if (g === 'category') {
    a.categoryField = (kv['分类字段'] || '').trim();
    a.categoryFields = (kv['透视'] || '').trim();
    const f = splitTemplateFilter(kv['筛选'] || '');
    a.filterField = f ? f.field : '';
    a.filterValue = f ? f.value : '';
    a.sumFields = (kv['求和字段'] || '').trim();
  } else if (g === 'trend') {
    a.trendField = (kv['数值列'] || kv['指标'] || '').trim();
  } else if (g === 'recommend') {
    a.target = (kv['指标'] || kv['目标列'] || kv['想提升的指标'] || '').trim();
  } else if (g === 'aggregate') {
    a.keywords = (kv['关键字'] || '').trim();
    a.sumFields = (kv['求和字段'] || '').trim();
  } else if (g === 'presence' || g === 'count' || g === 'search') {
    a.keywords = (kv['关键字'] || '').trim();
  } else if (g === 'text') {
    a.keywords = (kv['关键字'] || '').trim();
  }

  // 校验必填项
  let error = '';
  if (!a.searchDir) error = '缺少「数据」（示例：数据：D:\\医院数据\\2026年，或具体文件路径）';
  else if (g === 'corr' && (!a.corrA || !a.corrB)) error = '缺少「比较」两列（示例：比较：病种 ↔ 医保）';
  else if (g === 'category' && !a.categoryField) error = '缺少「分类字段」（示例：分类字段：病人类别）';
  else if (g === 'corrTarget' && !a.corrTarget) error = '缺少「目标列」（示例：目标列：营业额）';
  else if (g === 'trend' && !a.trendField) error = '缺少「数值列」（示例：数值列：金额）';
  else if (g === 'recommend' && !a.target) error = '缺少「指标」（示例：指标：营业额）';
  else if ((g === 'presence' || g === 'count' || g === 'search' || g === 'text') && !a.keywords) error = '缺少「关键字」（多个用分号分隔）';
  else if (g === 'aggregate' && !a.keywords) error = '缺少「关键字」（多个用分号分隔）';

  return { goal: g, mode: detected.mode, goalText, cards, answers: a, error };
}

/** 展示板：把模板文本解析成一张张字段卡片，点击卡片定位到对应文字 */
function renderTemplateCards() {
  const area = document.getElementById('tpl-cards');
  const ta = document.getElementById('tpl-input');
  if (!area || !ta) return;
  const parsed = parseTemplateText(ta.value);
  if (!parsed.cards.length) {
    area.innerHTML = '<div class="placeholder">还没有字段。在左边大框里写「目标：… / 数据：… / 比较：…」，这里会自动变成可点击的字段卡片。</div>';
    return;
  }
  let html = '';
  for (const c of parsed.cards) {
    const isGoal = c.key === '目标';
    html += '<div class="tpl-card" data-start="' + c.start + '" data-end="' + c.end + '">' +
      '<span class="tpl-card-key">' + escapeHtml(c.key) + '</span>' +
      '<div style="flex:1;min-width:0;">' +
        '<div class="tpl-card-value">' + escapeHtml(c.value) + '</div>' +
        (isGoal && !parsed.goal ? '<div class="tpl-card-hint" style="color:#dc2626;">⚠ ' + escapeHtml(parsed.error || '无法识别') + '</div>' : '') +
      '</div>' +
      '<span style="font-size:17px;color:var(--text-muted);align-self:center;flex-shrink:0;">✎ 点击编辑</span>' +
    '</div>';
  }
  area.innerHTML = html;
  area.querySelectorAll('.tpl-card').forEach(card => {
    card.addEventListener('click', () => {
      ta.focus();
      ta.setSelectionRange(parseInt(card.dataset.start, 10), parseInt(card.dataset.end, 10));
      const lineStart = ta.value.slice(0, parseInt(card.dataset.start, 10)).split('\n').length;
      const lineHeight = parseFloat(getComputedStyle(ta).lineHeight) || 24;
      ta.scrollTop = Math.max(0, (lineStart - 3) * lineHeight);
    });
  });
}

document.getElementById('tpl-run').addEventListener('click', runTemplate);
document.getElementById('tpl-example').addEventListener('click', () => {
  const f = TEMPLATE_FEATURES.find(x => x.id === templateCurrentFeature);
  document.getElementById('tpl-input').value = f ? (f.example || f.skeleton) : '';
  renderTemplateCards();
});
document.getElementById('tpl-input').addEventListener('input', renderTemplateCards);

/** 模板模式主流程：解析 → 后台创建标签页 → 自动执行（不跳转） */
async function runTemplate() {
  if (!templateCurrentFeature) { statusText.textContent = '⚠ 请先从功能列表选择一个功能模板'; return; }
  const ta = document.getElementById('tpl-input');
  const parsed = parseTemplateText(ta.value);
  if (!parsed.goal) { statusText.textContent = '⚠ ' + (parsed.error || '无法解析模板'); return; }
  if (parsed.error) { statusText.textContent = '⚠ ' + parsed.error; return; }
  const tab = createTab(parsed.mode, { background: true });
  if (!tab) { statusText.textContent = '⚠ 创建后台标签失败'; return; }
  statusText.textContent = ' 正在后台生成「' + MODE_META[parsed.mode].name + '」标签页并执行...';
  try {
    await runBackgroundTemplateTab(tab, parsed);
    statusText.textContent = '✓ 已在后台生成「' + MODE_META[parsed.mode].name + '」标签页并执行完成，切过去即可查看';
  } catch (e) {
    statusText.textContent = '✕ 后台执行失败: ' + e;
  }
}

/** 后台执行：把解析结果写入新标签的存档，invoke 完成后结果留在该标签，切换时自动渲染 */
async function runBackgroundTemplateTab(tab, parsed) {
  const a = parsed.answers;
  const depth = (a.searchDepth === null || a.searchDepth === undefined) ? null : a.searchDepth;
  if (parsed.mode === 'analyze') {
    const defDepth = (depth === null) ? 1 : depth;
    const stateAnswers = {
      goal: parsed.goal,
      searchDir: a.searchDir || '',
      searchFile: '',
      searchDepth: String(defDepth),
      filterField: a.filterField || '',
      filterValue: a.filterValue || '',
      categoryField: a.categoryField || '',
      categoryFields: a.categoryFields || '',
      sumFields: a.sumFields || '',
      corrA: a.corrA || '',
      corrB: a.corrB || '',
      corrTarget: a.corrTarget || '',
      trendField: a.trendField || '',
      _results: { loading: true, error: null, data: null },
    };
    tab.state = { mode: 'analyze', analyze: { step: analyzeGuide.steps.length - 1, answers: stateAnswers } };
    let config;
    if (parsed.goal === 'category') {
      config = {
        root_dirs: [a.searchDir], search_depth: defDepth,
        filter_field: a.filterField || '', filter_value: a.filterValue || '',
        category_field: a.categoryField || '',
        category_fields: (a.categoryFields || '').split(/[,，;；]/).map(s => s.trim()).filter(Boolean),
        sum_fields: (a.sumFields || '').split(/[,，;；]/).map(s => s.trim()).filter(Boolean),
      };
    } else if (parsed.goal === 'corr') {
      config = { root_dirs: [a.searchDir], search_depth: defDepth, col_a: a.corrA, col_b: a.corrB };
    } else if (parsed.goal === 'corrTarget') {
      config = { root_dirs: [a.searchDir], search_depth: defDepth, target_col: a.corrTarget, max_columns: 40 };
    } else {
      config = { root_dirs: [a.searchDir], search_depth: defDepth, value_field: a.trendField };
    }
    try {
      let data;
      if (parsed.goal === 'category') data = await invoke('analyze_category_stats', { config });
      else if (parsed.goal === 'corr') data = await invoke('analyze_correlation', { config });
      else if (parsed.goal === 'corrTarget') data = await invoke('analyze_correlation_target', { config });
      else data = await invoke('analyze_trend', { config });
      const result = { loading: false, error: null, data };
      if (tab.id === activeTabId) {
        analyzeGuide.answers._results = result;
        analyzeGuide.step = analyzeGuide.steps.length - 1;
        renderAnalyzeGuide();
        updateAnalyzeNav();
      } else {
        tab.state.analyze.answers._results = result;
      }
    } catch (e) {
      const result = { loading: false, error: String(e), data: null };
      if (tab.id === activeTabId) {
        analyzeGuide.answers._results = result;
        analyzeGuide.step = analyzeGuide.steps.length - 1;
        renderAnalyzeGuide();
        updateAnalyzeNav();
      } else {
        tab.state.analyze.answers._results = result;
      }
    }
    return;
  }

  if (parsed.mode === 'guide') {
    const defDepth = (depth === null) ? 1 : depth;
    // 区域关键字（恢复 v2.3 能力）：从源文件指定区域读取名单，再逐一到搜索范围里判断
    const isRange = a.keywordSource === 'range';
    tab.state = {
      mode: 'guide',
      guide: {
        step: guide.steps.length - 1,
        answers: {
          mode: parsed.goal,
          searchType: isRange ? 'range' : 'single',
          keyword: a.keywords || '',
          sourceFile: a.sourceFile || '',
          sourceSheet: a.sourceSheet || '',
          sourceRange: a.sourceRange || '',
          searchDir: a.searchDir || '',
          searchFile: '',
          searchSheets: (a.searchSheets || '').trim(),
          searchCols: (a.searchCols || '').trim(),
          searchDepth: String(defDepth),
          sumFields: a.sumFields || '',
          distinctFields: a.distinctFields || '',
          totalFields: a.totalFields || '',
          linkSourceCol: (a.linkSourceCol || '').trim(),
          linkTargetCol: (a.linkTargetCol || '').trim(),
          linkThreshold: (a.linkThreshold || '0.5'),
          _results: { loading: true, error: null, data: null },
        },
      },
    };
    const config = {
      keywords: isRange ? [] : (a.keywords || '').split(/[;；\r\n]+/).map(s => s.trim()).filter(Boolean),
      root_dirs: [a.searchDir],
      enable_associative: false,
      associative_columns: '',
      case_sensitive: false,
      max_results: 5000,
      use_index: true,
      search_columns: (a.searchCols || '').trim(),
      search_sheets: (a.searchSheets || '').trim(),
      search_depth: defDepth,
      enable_count: parsed.goal === 'count',
      enable_presence: parsed.goal === 'presence',
      enable_aggregate: parsed.goal === 'aggregate',
      sum_fields: a.sumFields || '',
      distinct_fields: a.distinctFields || '',
      total_fields: a.totalFields || '',
    };
    if (isRange) {
      // 区域关键字：走 batch_search_excel（源文件+表+范围）；逐行展开不去重（与 v2.3 引导默认一致）
      config.source_file = a.sourceFile;
      config.source_sheet = a.sourceSheet || '';
      config.cell_range = a.sourceRange;
      config.search_dirs = [a.searchDir];
      // 关联校验（可选，v2.3 引导同款）：源文件列 + 被搜索文件列都填了才启用
      config.link_source_col = (a.linkSourceCol || '').trim();
      config.link_target_col = (a.linkTargetCol || '').trim();
      config.link_threshold = parseFloat(a.linkThreshold) || 0.5;
      config.dedup_keywords = false;
    }
    try {
      const data = isRange ? await invoke('batch_search_excel', { config }) : await invoke('search_excel', { config });
      const result = { loading: false, error: null, data };
      if (tab.id === activeTabId) {
        guide.answers._results = result;
        guide.step = guide.steps.length - 1;
        renderGuide();
        updateGuideNav();
      } else {
        tab.state.guide.answers._results = result;
      }
    } catch (e) {
      const result = { loading: false, error: String(e), data: null };
      if (tab.id === activeTabId) {
        guide.answers._results = result;
        guide.step = guide.steps.length - 1;
        renderGuide();
        updateGuideNav();
      } else {
        tab.state.guide.answers._results = result;
      }
    }
    return;
  }

  if (parsed.mode === 'recommend') {
    const defDepth = (depth === null) ? 0 : depth;
    tab.state = {
      mode: 'recommend',
      controls: [
        { id: 'rec-dir', kind: 'value', value: a.searchDir || '' },
        { id: 'rec-depth', kind: 'value', value: String(defDepth) },
        { id: 'rec-target', kind: 'value', value: a.target || '' },
      ],
    };
    try {
      const d = await invoke('analyze_recommendations', {
        config: { root_dirs: [a.searchDir], search_depth: defDepth, target_col: a.target, max_columns: 60 },
      });
      if (tab.id === activeTabId) {
        renderRecommend(document.getElementById('rec-result'), d);
      } else {
        tab.state.pending = [{ render() { renderRecommend(document.getElementById('rec-result'), d); return ['rec-result']; } }];
      }
    } catch (e) {
      const renderErr = () => { const box = document.getElementById('rec-result'); box.innerHTML = '<div style="color:#dc2626;">✕ ' + escapeHtml(String(e)) + '</div>'; return ['rec-result']; };
      if (tab.id === activeTabId) renderErr();
      else tab.state.pending = [{ render: renderErr }];
    }
    return;
  }

  // text 文本搜索
  const defDepth = (depth === null) ? 3 : depth;
  const keyword = (a.keywords || '').split(/[;；]/)[0] || '';
  tab.state = {
    mode: 'text',
    controls: [
      { id: 'input-keyword', kind: 'value', value: keyword },
      { id: 'input-root', kind: 'value', value: a.searchDir || '' },
    ],
  };
  try {
    const results = await invoke('search_files', {
      config: {
        keyword, root_dir: a.searchDir, use_regex: false, case_sensitive: false,
        file_extensions: '', max_file_size_mb: 10, max_results: 5000, max_depth: defDepth,
      },
    });
    if (tab.id === activeTabId) {
      renderResults(results, keyword, false);
    } else {
      tab.state.pending = [{ render() { renderResults(results, keyword, false); return ['results-list']; } }];
    }
  } catch (e) {
    const renderErr = () => { const box = document.getElementById('results-list'); box.innerHTML = '<div style="color:#dc2626;">✕ ' + escapeHtml(String(e)) + '</div>'; return ['results-list']; };
    if (tab.id === activeTabId) renderErr();
    else tab.state.pending = [{ render: renderErr }];
  }
}


// ============================================================
// 智慧入口引导界面（v2.11）：模板模式功能卡片 → 逐步引导
// 每个功能在 TEMPLATE_GUIDES 里定义一串引导步骤；收集完答案后
// 构造与 parseTemplateText 相同结构的 parsed 对象，复用
// runBackgroundTemplateTab 在后台生成标签页自动执行（不跳转）。
// 视图三态：list(功能列表) / wizard(引导，默认) / editor(旧版模板文字)
// ============================================================

/** 引导答案 → 数字（搜索深度等；填错/留空时用默认值） */
function wizNum(v, dft) {
  const n = parseInt(v, 10);
  return isNaN(n) ? dft : n;
}

/** 模板面板当前视图：list=功能列表 / wizard=逐步引导 / editor=模板文字 */
let templateView = 'list';
/** 引导界面状态（当前功能、步骤、答案） */
const templateWizard = { featureId: null, step: 0, answers: {} };
/** 每个功能的引导草稿（返回列表再进入时保留已填内容） */
const templateWizardDrafts = {};

/**
 * 每个功能的引导步骤定义。
 * 步骤类型：dir=目录/文件输入 / number=数字 / text=单行文字 /
 *          filter=筛选字段+筛选值(两个输入并排) / choice=选项 / confirm=确认页
 * required: false 表示可选（默认必填）。
 * build(answers) 生成 runBackgroundTemplateTab 需要的 parsed.answers 字段。
 */
const TEMPLATE_GUIDES = {
  corr: {
    mode: 'analyze', goal: 'corr', icon: '↗', title: '相关性分析',
    desc: '看两个数值列有没有关系（如 营业额 ↔ 门诊人次）',
    steps: [
      { key: 'searchDir', label: '数据目录/文件', title: '数据在哪里？', desc: '选择或输入 Excel 文件夹 / 单个文件（如 D:\\医院数据\\2026年 或 xxx.xlsx）', type: 'dir' },
      { key: 'searchDepth', label: '搜索深度', title: '搜索深度', desc: '0=不限，1=只搜根目录，2=再进一层…（文件越多建议先试 1）', type: 'number', default: '1' },
      { key: 'corrA', label: '列 A', title: '比较：列 A', desc: '输入第一个数值列的名字', type: 'text', placeholder: '如：营业额 / 门诊收入' },
      { key: 'corrB', label: '列 B', title: '比较：列 B', desc: '输入第二个数值列的名字', type: 'text', placeholder: '如：门诊人次' },
      { key: 'confirm', title: '确认并后台运行', desc: '确认无误后点「后台运行」，软件会在新标签页执行，不打断当前页面', type: 'confirm' },
    ],
    build(a) { return { searchDir: (a.searchDir || '').trim(), searchDepth: wizNum(a.searchDepth, 1), corrA: (a.corrA || '').trim(), corrB: (a.corrB || '').trim() }; },
  },
  corrTarget: {
    mode: 'analyze', goal: 'corrTarget', icon: '◎', title: '找相关字段',
    desc: '给定一个指标，找出和它最相关的字段',
    steps: [
      { key: 'searchDir', label: '数据目录/文件', title: '数据在哪里？', desc: '选择或输入 Excel 文件夹 / 单个文件', type: 'dir' },
      { key: 'searchDepth', label: '搜索深度', title: '搜索深度', desc: '0=不限，1=只搜根目录，2=再进一层…', type: 'number', default: '1' },
      { key: 'corrTarget', label: '目标列', title: '目标指标是哪一列？', desc: '输入你想找相关字段的指标列名', type: 'text', placeholder: '如：营业额' },
      { key: 'confirm', title: '确认并后台运行', desc: '确认无误后点「后台运行」', type: 'confirm' },
    ],
    build(a) { return { searchDir: (a.searchDir || '').trim(), searchDepth: wizNum(a.searchDepth, 1), corrTarget: (a.corrTarget || '').trim() }; },
  },
  category: {
    mode: 'analyze', goal: 'category', icon: '∑', title: '快速分类统计',
    desc: '按字段分组统计数量 / 占比 / 金额',
    steps: [
      { key: 'searchDir', label: '数据目录/文件', title: '数据在哪里？', desc: '选择或输入 Excel 文件夹 / 单个文件', type: 'dir' },
      { key: 'searchDepth', label: '搜索深度', title: '搜索深度', desc: '0=不限，1=只搜根目录，2=再进一层…', type: 'number', default: '1' },
      { key: 'filter', title: '筛选（可选）', desc: '只统计满足条件的行，如 医生=张三；不填则统计全部', type: 'filter' },
      { key: 'categoryField', label: '分类字段', title: '按哪个字段分类？', desc: '输入要分组的字段名', type: 'text', placeholder: '如：病人类别 / 科室 / 收费项目' },
      { key: 'categoryFields', label: '多字段透视（可选）', title: '需要按多个字段组合分类吗？（可选）', desc: '填了则按多个字段的组合分组，如 科室；病人类别 → 内科·医保', type: 'text', required: false, placeholder: '如：科室；病人类别（可留空）' },
      { key: 'sumFields', label: '求和字段（可选）', title: '需要同时求和金额吗？（可选）', desc: '对匹配行按这些数值字段求和，逗号分隔', type: 'text', required: false, placeholder: '如：金额,押金（可留空）' },
      { key: 'confirm', title: '确认并后台运行', desc: '确认无误后点「后台运行」', type: 'confirm' },
    ],
    build(a) {
      return {
        searchDir: (a.searchDir || '').trim(), searchDepth: wizNum(a.searchDepth, 1),
        filterField: (a.filterField || '').trim(), filterValue: (a.filterValue || '').trim(),
        categoryField: (a.categoryField || '').trim(), categoryFields: (a.categoryFields || '').trim(),
        sumFields: (a.sumFields || '').trim(),
      };
    },
  },
  trend: {
    mode: 'analyze', goal: 'trend', icon: '▤', title: '趋势分析',
    desc: '看金额 / 数量随时间（月份）变化',
    steps: [
      { key: 'searchDir', label: '数据目录/文件', title: '数据在哪里？', desc: '选择或输入 Excel 文件夹 / 单个文件', type: 'dir' },
      { key: 'searchDepth', label: '搜索深度', title: '搜索深度', desc: '0=不限，1=只搜根目录，2=再进一层…', type: 'number', default: '1' },
      { key: 'trendField', label: '数值列', title: '看哪个数值列的趋势？', desc: '输入要统计的数值字段名（时间从文件名/表名推断）', type: 'text', placeholder: '如：金额 / 门诊收入 / 检查人次' },
      { key: 'confirm', title: '确认并后台运行', desc: '确认无误后点「后台运行」', type: 'confirm' },
    ],
    build(a) { return { searchDir: (a.searchDir || '').trim(), searchDepth: wizNum(a.searchDepth, 1), trendField: (a.trendField || '').trim() }; },
  },
  recommend: {
    mode: 'recommend', goal: 'recommend', icon: '✦', title: '建议模式',
    desc: '告诉软件想提升的指标，给出提升建议',
    steps: [
      { key: 'searchDir', label: '数据目录/文件', title: '数据在哪里？', desc: '选择或输入 Excel 文件夹 / 单个文件', type: 'dir' },
      { key: 'searchDepth', label: '搜索深度', title: '搜索深度', desc: '建议填 0=不限，分析整个目录', type: 'number', default: '0' },
      { key: 'target', label: '指标', title: '想提升哪个指标？', desc: '输入你想提升的数值列名', type: 'text', placeholder: '如：营业额' },
      { key: 'confirm', title: '确认并后台运行', desc: '确认无误后点「后台运行」', type: 'confirm' },
    ],
    build(a) { return { searchDir: (a.searchDir || '').trim(), searchDepth: wizNum(a.searchDepth, 0), target: (a.target || '').trim() }; },
  },
  presence: {
    mode: 'guide', goal: 'presence', icon: '✓', title: '判断是否出现',
    desc: '名单里的人 / 号是否在这些 Excel 里出现',
    steps: [
      { key: 'searchDir', label: '数据目录/文件', title: '数据在哪里？', desc: '选择或输入 Excel 文件夹 / 单个文件', type: 'dir' },
      { key: 'searchDepth', label: '搜索深度', title: '搜索深度', desc: '0=不限，1=只搜根目录，2=再进一层…', type: 'number', default: '1' },
      { key: 'keywordSource', label: '关键字来源', title: '关键字从哪里来？', desc: '手动输入，或从 Excel 文件指定区域读取（适合大量名单）', type: 'choice',
        options: [
          { value: 'manual', label: '⌨ 手动输入', desc: '输入一个或多个关键字，分号分隔' },
          { value: 'range', label: '▦ 从 Excel 区域读取', desc: '从某个文件的某个工作表区域读取所有名字 / 号码（如 G1:G10000）' }
        ] },
      { key: 'source', label: '关键字来源区域', title: '关键字在哪个区域？', desc: '源文件 + 工作表 + 单元格范围（如 G1:G10000）', type: 'source', condition: (a) => a.keywordSource === 'range' },
      { key: 'keywords', label: '关键字', title: '要判断哪些关键字？', desc: '多个用分号分隔，逐一判断是否出现', type: 'text', placeholder: '如：张三；住院号12345', condition: (a) => a.keywordSource !== 'range' },
      { key: 'scope', label: '搜索范围（可选）', title: '指定列 / 指定表？（可选）', desc: '限制只在某个列（如 D 或 姓名）或某个工作表里搜索，能大幅提速；留空=搜索全部', type: 'scope', required: false },
      { key: 'link', label: '关联校验（可选）', title: '需要关联校验吗？（可选）', desc: '匹配关键字后，再校验两列值一致或高度相似；留空则跳过。源文件列=与关键字同行的列（如 住院号），目标列=被搜索文件里的对应列', type: 'link', required: false },
      { key: 'confirm', title: '确认并后台运行', desc: '确认无误后点「后台运行」', type: 'confirm' },
    ],
    build(a) { return { searchDir: (a.searchDir || '').trim(), searchDepth: wizNum(a.searchDepth, 1), keywords: (a.keywords || '').trim(), keywordSource: a.keywordSource || 'manual', sourceFile: (a.sourceFile || '').trim(), sourceSheet: (a.sourceSheet || '').trim(), sourceRange: (a.sourceRange || '').trim(), searchCols: (a.searchCols || '').trim(), searchSheets: (a.searchSheets || '').trim(), linkSourceCol: (a.linkSourceCol || '').trim(), linkTargetCol: (a.linkTargetCol || '').trim(), linkThreshold: (a.linkThreshold || '').trim() }; },
  },
  count: {
    mode: 'guide', goal: 'count', icon: '#', title: '统计出现次数',
    desc: '每个关键字在这些 Excel 里出现多少行',
    steps: [
      { key: 'searchDir', label: '数据目录/文件', title: '数据在哪里？', desc: '选择或输入 Excel 文件夹 / 单个文件', type: 'dir' },
      { key: 'searchDepth', label: '搜索深度', title: '搜索深度', desc: '0=不限，1=只搜根目录，2=再进一层…', type: 'number', default: '1' },
      { key: 'keywordSource', label: '关键字来源', title: '关键字从哪里来？', desc: '手动输入，或从 Excel 文件指定区域读取（适合大量名单）', type: 'choice',
        options: [
          { value: 'manual', label: '⌨ 手动输入', desc: '输入一个或多个关键字，分号分隔' },
          { value: 'range', label: '▦ 从 Excel 区域读取', desc: '从某个文件的某个工作表区域读取所有名字 / 号码（如 G1:G10000）' }
        ] },
      { key: 'source', label: '关键字来源区域', title: '关键字在哪个区域？', desc: '源文件 + 工作表 + 单元格范围（如 G1:G10000）', type: 'source', condition: (a) => a.keywordSource === 'range' },
      { key: 'keywords', label: '关键字', title: '要统计哪些关键字？', desc: '多个用分号分隔，逐一统计出现行数', type: 'text', placeholder: '如：张三；李四', condition: (a) => a.keywordSource !== 'range' },
      { key: 'scope', label: '搜索范围（可选）', title: '指定列 / 指定表？（可选）', desc: '限制只在某个列（如 D 或 姓名）或某个工作表里搜索，能大幅提速；留空=搜索全部', type: 'scope', required: false },
      { key: 'link', label: '关联校验（可选）', title: '需要关联校验吗？（可选）', desc: '匹配关键字后，再校验两列值一致或高度相似；留空则跳过。源文件列=与关键字同行的列（如 住院号），目标列=被搜索文件里的对应列', type: 'link', required: false },
      { key: 'confirm', title: '确认并后台运行', desc: '确认无误后点「后台运行」', type: 'confirm' },
    ],
    build(a) { return { searchDir: (a.searchDir || '').trim(), searchDepth: wizNum(a.searchDepth, 1), keywords: (a.keywords || '').trim(), keywordSource: a.keywordSource || 'manual', sourceFile: (a.sourceFile || '').trim(), sourceSheet: (a.sourceSheet || '').trim(), sourceRange: (a.sourceRange || '').trim(), searchCols: (a.searchCols || '').trim(), searchSheets: (a.searchSheets || '').trim(), linkSourceCol: (a.linkSourceCol || '').trim(), linkTargetCol: (a.linkTargetCol || '').trim(), linkThreshold: (a.linkThreshold || '').trim() }; },
  },
  aggregate: {
    mode: 'guide', goal: 'aggregate', icon: '▤', title: '聚合统计',
    desc: '对匹配行求和 / 合计 / 去重',
    steps: [
      { key: 'searchDir', label: '数据目录/文件', title: '数据在哪里？', desc: '选择或输入 Excel 文件夹 / 单个文件', type: 'dir' },
      { key: 'searchDepth', label: '搜索深度', title: '搜索深度', desc: '0=不限，1=只搜根目录，2=再进一层…', type: 'number', default: '1' },
      { key: 'keywordSource', label: '关键字来源', title: '关键字从哪里来？', desc: '手动输入，或从 Excel 文件指定区域读取（适合大量名单）', type: 'choice',
        options: [
          { value: 'manual', label: '⌨ 手动输入', desc: '输入一个或多个关键字，分号分隔' },
          { value: 'range', label: '▦ 从 Excel 区域读取', desc: '从某个文件的某个工作表区域读取所有名字 / 号码（如 G1:G10000）' }
        ] },
      { key: 'source', label: '关键字来源区域', title: '关键字在哪个区域？', desc: '源文件 + 工作表 + 单元格范围（如 G1:G10000）', type: 'source', condition: (a) => a.keywordSource === 'range' },
      { key: 'keywords', label: '关键字', title: '按哪些关键字聚合？', desc: '多个用分号分隔，每个关键字一组统计', type: 'text', placeholder: '如：内科；外科', condition: (a) => a.keywordSource !== 'range' },
      { key: 'scope', label: '搜索范围（可选）', title: '指定列 / 指定表？（可选）', desc: '限制只在某个列（如 D 或 姓名）或某个工作表里搜索，能大幅提速；留空=搜索全部', type: 'scope', required: false },
      { key: 'agg', label: '聚合字段', title: '聚合统计字段（可选）', desc: '对匹配行求和 / 去重 / 合计，逗号分隔；留空则只统计行数', type: 'aggInput', required: false },
      { key: 'link', label: '关联校验（可选）', title: '需要关联校验吗？（可选）', desc: '匹配关键字后，再校验两列值一致或高度相似；留空则跳过。源文件列=与关键字同行的列（如 住院号），目标列=被搜索文件里的对应列', type: 'link', required: false },
      { key: 'confirm', title: '确认并后台运行', desc: '确认无误后点「后台运行」', type: 'confirm' },
    ],
    build(a) { return { searchDir: (a.searchDir || '').trim(), searchDepth: wizNum(a.searchDepth, 1), keywords: (a.keywords || '').trim(), sumFields: (a.sumFields || '').trim(), distinctFields: (a.distinctFields || '').trim(), totalFields: (a.totalFields || '').trim(), keywordSource: a.keywordSource || 'manual', sourceFile: (a.sourceFile || '').trim(), sourceSheet: (a.sourceSheet || '').trim(), sourceRange: (a.sourceRange || '').trim(), searchCols: (a.searchCols || '').trim(), searchSheets: (a.searchSheets || '').trim(), linkSourceCol: (a.linkSourceCol || '').trim(), linkTargetCol: (a.linkTargetCol || '').trim(), linkThreshold: (a.linkThreshold || '').trim() }; },
  },
  search: {
    mode: 'guide', goal: 'search', icon: '¶', title: '普通搜索',
    desc: '查看匹配的每一条明细记录',
    steps: [
      { key: 'searchDir', label: '数据目录/文件', title: '数据在哪里？', desc: '选择或输入 Excel 文件夹 / 单个文件', type: 'dir' },
      { key: 'searchDepth', label: '搜索深度', title: '搜索深度', desc: '0=不限，1=只搜根目录，2=再进一层…', type: 'number', default: '1' },
      { key: 'keywordSource', label: '关键字来源', title: '关键字从哪里来？', desc: '手动输入，或从 Excel 文件指定区域读取（适合大量名单）', type: 'choice',
        options: [
          { value: 'manual', label: '⌨ 手动输入', desc: '输入一个或多个关键字，分号分隔' },
          { value: 'range', label: '▦ 从 Excel 区域读取', desc: '从某个文件的某个工作表区域读取所有名字 / 号码（如 G1:G10000）' }
        ] },
      { key: 'source', label: '关键字来源区域', title: '关键字在哪个区域？', desc: '源文件 + 工作表 + 单元格范围（如 G1:G10000）', type: 'source', condition: (a) => a.keywordSource === 'range' },
      { key: 'keywords', label: '关键字', title: '搜索什么关键字？', desc: '多个用分号分隔，分别搜索', type: 'text', placeholder: '如：张三', condition: (a) => a.keywordSource !== 'range' },
      { key: 'scope', label: '搜索范围（可选）', title: '指定列 / 指定表？（可选）', desc: '限制只在某个列（如 D 或 姓名）或某个工作表里搜索，能大幅提速；留空=搜索全部', type: 'scope', required: false },
      { key: 'link', label: '关联校验（可选）', title: '需要关联校验吗？（可选）', desc: '匹配关键字后，再校验两列值一致或高度相似；留空则跳过。源文件列=与关键字同行的列（如 住院号），目标列=被搜索文件里的对应列', type: 'link', required: false },
      { key: 'confirm', title: '确认并后台运行', desc: '确认无误后点「后台运行」', type: 'confirm' },
    ],
    build(a) { return { searchDir: (a.searchDir || '').trim(), searchDepth: wizNum(a.searchDepth, 1), keywords: (a.keywords || '').trim(), keywordSource: a.keywordSource || 'manual', sourceFile: (a.sourceFile || '').trim(), sourceSheet: (a.sourceSheet || '').trim(), sourceRange: (a.sourceRange || '').trim(), searchCols: (a.searchCols || '').trim(), searchSheets: (a.searchSheets || '').trim(), linkSourceCol: (a.linkSourceCol || '').trim(), linkTargetCol: (a.linkTargetCol || '').trim(), linkThreshold: (a.linkThreshold || '').trim() }; },
  },
  text: {
    mode: 'text', goal: 'text', icon: '⌕', title: '文本搜索',
    desc: '在 txt / md / 代码等文本文件里搜文字',
    steps: [
      { key: 'searchDir', label: '数据目录', title: '在哪里搜索？', desc: '选择或输入文本文件所在的目录', type: 'dir' },
      { key: 'searchDepth', label: '搜索深度', title: '搜索深度', desc: '0=不限，3=进入 3 层子目录…', type: 'number', default: '3' },
      { key: 'keywords', label: '关键字', title: '搜索什么文字？', desc: '输入要搜索的关键字', type: 'text', placeholder: '如：检查报告' },
      { key: 'confirm', title: '确认并后台运行', desc: '确认无误后点「后台运行」', type: 'confirm' },
    ],
    build(a) { return { searchDir: (a.searchDir || '').trim(), searchDepth: wizNum(a.searchDepth, 3), keywords: (a.keywords || '').trim() }; },
  },
  smart: {
    mode: 'smart', goal: 'smart', icon: '✳', title: '财务分析大师',
    desc: '用大白话说你想分析什么，软件自动识别功能并预填参数',
    steps: [
      { key: 'question', label: '你的问题', title: '你想分析什么？', desc: '用大白话描述，例如：统计张三医生的病人分为几类；营业额下降，和哪些字段最相关', type: 'textarea' },
      { key: 'searchDir', label: '数据目录/文件', title: '数据在哪里？（可选）', desc: '问题里已经带路径可以跳过；否则在这里选择 Excel 文件夹 / 文件', type: 'dir', required: false },
      { key: 'confirm', title: '确认并交给大师', desc: '确认后软件会：识别问题 → 匹配功能 → 自动填好参数 → 你检查后点后台运行', type: 'confirm' },
    ],
    build(a) { return { question: (a.question || '').trim(), searchDir: (a.searchDir || '').trim() }; },
  },
};

/** 助手意图 id → 模板功能 id（财务分析大师的映射表） */
const SMART_FEATURE_MAP = {
  recommend: 'recommend',
  category_stats: 'category',
  presence: 'presence',
  count: 'count',
  aggregate: 'aggregate',
  batch_search: 'search',
  correlation: 'corr',
  search_detail: 'search',
};

/** 模板文字目标类型 goal → 功能 id（兜底识别用） */
const GOAL_TO_FEATURE = {
  corr: 'corr', corrTarget: 'corrTarget', category: 'category', trend: 'trend',
  recommend: 'recommend', presence: 'presence', count: 'count', aggregate: 'aggregate',
  search: 'search', text: 'text',
};

/** 按功能抽取问题里的字段（复用智能助手的抽取函数） */
function smartExtractAnswers(featureId, q) {
  const ans = {};
  if (featureId === 'category') {
    const filter = assistantExtractFilter(q);
    if (filter) { ans.filterField = filter.field; ans.filterValue = filter.value; }
    ans.categoryField = assistantExtractCategory(q);
    const money = assistantExtractNumericField(q, 'money');
    if (money) ans.sumFields = money;
  } else if (featureId === 'recommend') {
    ans.target = assistantExtractNumericField(q, 'money') || '营业额';
  } else if (featureId === 'corr') {
    const money = assistantExtractNumericField(q, 'money');
    if (money) ans.corrA = money;
    ans.corrB = '';
  } else if (featureId === 'corrTarget') {
    ans.corrTarget = assistantExtractNumericField(q, 'money') || '';
  } else if (featureId === 'trend') {
    ans.trendField = assistantExtractNumericField(q, 'money') || assistantExtractNumericField(q, 'count') || '金额';
  } else if (featureId === 'presence' || featureId === 'count' || featureId === 'search' || featureId === 'text') {
    const kw = assistantExtractKeyword(q);
    if (kw) ans.keywords = kw;
  } else if (featureId === 'aggregate') {
    const kw = assistantExtractKeyword(q);
    if (kw) ans.keywords = kw;
    const money = assistantExtractNumericField(q, 'money');
    if (money) ans.sumFields = money;
  }
  return ans;
}

/** 财务分析大师主流程：识别问题 → 匹配功能 → 预填引导参数（不直接运行，交给用户确认） */
function smartMasterRun() {
  const a = templateWizard.answers;
  const q = (a.question || '').trim();
  if (!q) { statusText.textContent = '⚠ 请先描述你想分析什么'; return; }
  const path = assistantExtractPath(q) || (a.searchDir || '').trim();
  // 1. 先按智能助手意图匹配
  const res = matchAssistant(q);
  let featureId = res.rule ? SMART_FEATURE_MAP[res.rule.id] : null;
  if (!featureId) {
    // 2. 兜底：按模板文字目标词识别（趋势/找相关等）
    const g = detectTemplateGoal('目标：' + q);
    if (g) featureId = GOAL_TO_FEATURE[g.goal] || null;
  }
  if (!featureId) {
    statusText.textContent = ' 没听懂，试试带「统计/搜索/相关/建议/分类/趋势」等词，或换个说法';
    return;
  }
  // 3. 抽取字段 + 合并目录 → 切到该功能的引导界面（预填参数，用户确认后后台运行）
  const answers = smartExtractAnswers(featureId, q);
  if (path) answers.searchDir = path;
  const f = TEMPLATE_FEATURES.find(x => x.id === featureId);
  templateCurrentFeature = featureId;
  templateView = 'wizard';
  templateWizard.step = 0;
  templateWizard.answers = answers;
  for (const st of TEMPLATE_GUIDES[featureId].steps) {
    if (st.default !== undefined && answers[st.key] === undefined) answers[st.key] = st.default;
  }
  renderTemplateView();
  statusText.textContent = '✳ 已识别为「' + (f ? f.name : featureId) + '」，参数已自动填好，检查后点「后台运行」';
}

/** 按 当前功能+视图 刷新模板面板（list / wizard / editor） */
function renderTemplateView() {
  const list = document.getElementById('tpl-feature-list');
  const wiz = document.getElementById('tpl-wizard');
  const ed = document.getElementById('tpl-editor');
  if (!templateCurrentFeature) {
    list.style.display = 'block'; wiz.style.display = 'none'; ed.style.display = 'none';
    renderTemplateFeatureList();
  } else if (templateView === 'editor') {
    list.style.display = 'none'; wiz.style.display = 'none'; ed.style.display = 'block';
    renderTemplateCards();
  } else {
    list.style.display = 'none'; wiz.style.display = 'block'; ed.style.display = 'none';
    renderTemplateWizard();
  }
}

/** 确认页摘要：逐行列出已填写的字段 */
function buildWizardSummary(g, a) {
  const rows = [];
  for (const st of g.steps) {
    if (st.type === 'confirm') continue;
    // 跳过 condition 不满足的步骤（如"区域关键字"只在选中后显示）
    if (st.condition && !st.condition(a)) continue;
    if (st.type === 'filter') {
      const f = (a.filterField || '').trim(), v = (a.filterValue || '').trim();
      if (f || v) rows.push('<strong>筛选：</strong>' + escapeHtml(f + (f && v ? ' = ' : '') + v));
      continue;
    }
    if (st.type === 'source') {
      // 源文件 + 工作表 + 单元格范围（区域关键字）
      const parts = [];
      if ((a.sourceFile || '').trim()) parts.push('文件 ' + escapeHtml(a.sourceFile.trim()));
      if ((a.sourceSheet || '').trim()) parts.push('表 ' + escapeHtml(a.sourceSheet.trim()));
      if ((a.sourceRange || '').trim()) parts.push('范围 ' + escapeHtml(a.sourceRange.trim()));
      if (parts.length) rows.push('<strong>' + escapeHtml(st.label || st.title) + '：</strong>' + parts.join(' · '));
      continue;
    }
    if (st.type === 'aggInput') {
      // 聚合字段：求和 / 去重 / 合计（有填才显示）
      const parts = [];
      if ((a.sumFields || '').trim()) parts.push('求和 ' + escapeHtml(a.sumFields.trim()));
      if ((a.distinctFields || '').trim()) parts.push('去重 ' + escapeHtml(a.distinctFields.trim()));
      if ((a.totalFields || '').trim()) parts.push('合计 ' + escapeHtml(a.totalFields.trim()));
      if (parts.length) rows.push('<strong>聚合字段：</strong>' + parts.join(' · '));
      continue;
    }
    if (st.type === 'link') {
      // 关联校验（可选）：两列都填才生效，阈值默认 0.5
      const ls = (a.linkSourceCol || '').trim(), lt = (a.linkTargetCol || '').trim();
      if (ls || lt) {
        rows.push('<strong>关联校验：</strong>' + escapeHtml(ls + (ls && lt ? ' → ' : '') + lt) +
          (a.linkThreshold ? '，阈值 ' + escapeHtml(String(a.linkThreshold)) : ''));
      }
      continue;
    }
    if (st.type === 'scope') {
      // 搜索范围（可选）：指定列 / 指定表，有填才显示
      const parts = [];
      if ((a.searchCols || '').trim()) parts.push('列 ' + escapeHtml(a.searchCols.trim()));
      if ((a.searchSheets || '').trim()) parts.push('表 ' + escapeHtml(a.searchSheets.trim()));
      if (parts.length) rows.push('<strong>搜索范围：</strong>' + parts.join(' · '));
      continue;
    }
    if (st.key === 'keywordSource') {
      // 关键字来源：显示友好文字而不是原始值 range/manual
      const label = a.keywordSource === 'range' ? '▦ 从 Excel 区域读取' : '⌨ 手动输入';
      rows.push('<strong>' + escapeHtml(st.label || st.title) + '：</strong>' + label);
      continue;
    }
    const v = a[st.key];
    if (v === undefined || v === null || String(v).trim() === '') continue;
    rows.push('<strong>' + escapeHtml(st.label || st.title) + '：</strong>' + escapeHtml(String(v)));
  }
  return rows.length ? rows.join('<br>') : '还没有填写任何内容';
}

/** 渲染当前引导步骤 */
function renderTemplateWizard() {
  const g = TEMPLATE_GUIDES[templateCurrentFeature];
  const wrap = document.getElementById('tpl-wizard');
  if (!g || !wrap) return;
  const s = g.steps[templateWizard.step];
  if (!s) return;
  const a = templateWizard.answers;

  // 顶部标题
  const titleEl = document.getElementById('tpl-wizard-title');
  if (titleEl) titleEl.textContent = g.icon + ' ' + g.title + ' — ' + g.desc;

  // 进度条（复用查询模式的 guide-dot 样式；跳过 condition 不满足的步骤，如"区域关键字"只在选中后显示）
  const progress = document.getElementById('tpl-wizard-progress');
  if (progress) {
    const shown = [];
    for (let i = 0; i < g.steps.length; i++) {
      if (tplWizStepOk(g, i, a)) shown.push(i);
    }
    const curIdx = shown.indexOf(templateWizard.step);
    progress.innerHTML = shown.map((idx, k) => {
      const cur = k < curIdx ? 'done' : k === curIdx ? 'active' : '';
      const line = k < shown.length - 1 ? '<div class="guide-step-line' + (k < curIdx ? ' done' : '') + '"></div>' : '';
      return '<div class="guide-dot ' + cur + '" title="' + escapeHtml(g.steps[idx].title) + '">' + (k + 1) + '</div>' + line;
    }).join('');
  }

  // 步骤内容
  const content = document.getElementById('tpl-wizard-content');
  let html = '<div class="guide-card"><h4>' + escapeHtml(s.title) + '</h4><p>' + escapeHtml(s.desc || '') + '</p>';
  if (s.type === 'choice') {
    html += '<div class="guide-options">';
    for (const o of (s.options || [])) {
      const sel = a[s.key] === o.value ? ' selected' : '';
      html += '<div class="guide-option' + sel + '" data-value="' + escapeHtml(o.value) + '">' + escapeHtml(o.label) +
        '<br><small style="font-weight:400;font-size:18px;color:var(--text-muted);">' + escapeHtml(o.desc || '') + '</small></div>';
    }
    html += '</div>';
  } else if (s.type === 'dir') {
    html += '<div class="guide-row">' +
      '<input type="text" id="tpl-wiz-dir" placeholder="选择或输入 Excel 目录 / 文件路径..." value="' + escapeHtml(a.searchDir || '') + '" />' +
      '<button class="btn btn-small" id="tpl-wiz-browse-dir">▸ 浏览目录</button>' +
      '<button class="btn btn-small" id="tpl-wiz-browse-file">¶ 选择文件</button></div>';
  } else if (s.type === 'number') {
    html += '<input type="number" id="tpl-wiz-' + s.key + '" value="' + escapeHtml(String(a[s.key] !== undefined ? a[s.key] : (s.default || '1'))) + '" min="0" max="20" style="width:160px;" />';
  } else if (s.type === 'text') {
    html += '<input type="text" id="tpl-wiz-' + s.key + '" placeholder="' + escapeHtml(s.placeholder || '') + '" value="' + escapeHtml(a[s.key] || '') + '" />';
  } else if (s.type === 'textarea') {
    html += '<textarea id="tpl-wiz-' + s.key + '" rows="4" placeholder="' + escapeHtml(s.placeholder || '') + '" style="width:100%;box-sizing:border-box;padding:8px 12px;border:1.5px solid #d1d5db;border-radius:6px;font-size:21px;outline:none;resize:vertical;">' + escapeHtml(a[s.key] || '') + '</textarea>';
  } else if (s.type === 'source') {
    // 关键字来源区域：源文件 + 工作表 + 单元格范围（恢复 v2.3 的区域关键字能力）
    html += '<div class="guide-row">' +
      '<div><label style="font-size:19px;font-weight:600;color:var(--text-secondary);">源文件（含关键字的 Excel）</label>' +
      '<input type="text" id="tpl-wiz-source-file" placeholder="选择或输入 Excel 文件路径..." value="' + escapeHtml(a.sourceFile || '') + '" />' +
      '<button class="btn btn-small" id="tpl-wiz-browse-source">▸ 浏览</button></div>' +
      '<div><label style="font-size:19px;font-weight:600;color:var(--text-secondary);">工作表名（留空=遍历所有表）</label>' +
      '<input type="text" id="tpl-wiz-source-sheet" placeholder="如: 1月" value="' + escapeHtml(a.sourceSheet || '') + '" /></div>' +
      '<div><label style="font-size:19px;font-weight:600;color:var(--text-secondary);">单元格范围</label>' +
      '<input type="text" id="tpl-wiz-source-range" placeholder="如: G1:G10000" value="' + escapeHtml(a.sourceRange || '') + '" /></div>' +
      '</div>';
  } else if (s.type === 'aggInput') {
    // 聚合统计字段（可选）：求和 / 去重 / 合计，全部可留空（留空则只统计行数）
    html += '<div class="guide-row">' +
      '<div><label style="font-size:19px;font-weight:600;color:var(--text-secondary);">Σ 求和字段（逗号分隔）</label>' +
      '<input type="text" id="tpl-wiz-sum-fields" placeholder="如: 金额,押金（可留空）" value="' + escapeHtml(a.sumFields || '') + '" /></div>' +
      '<div><label style="font-size:19px;font-weight:600;color:var(--text-secondary);"># 去重统计字段（逗号分隔）</label>' +
      '<input type="text" id="tpl-wiz-distinct-fields" placeholder="如: 姓名,身份证号（可留空）" value="' + escapeHtml(a.distinctFields || '') + '" /></div>' +
      '<div><label style="font-size:19px;font-weight:600;color:var(--text-secondary);">Σ 合计字段（求和字段的子集）</label>' +
      '<input type="text" id="tpl-wiz-total-fields" placeholder="如: 红会金额,押金（可留空）" value="' + escapeHtml(a.totalFields || '') + '" /></div>' +
      '</div>';
  } else if (s.type === 'link') {
    // 关联校验（可选，v2.3 引导同款）：源文件关联列 + 被搜索文件对应列 + 相似阈值；全部留空则跳过
    html += '<div class="guide-row">' +
      '<div><label style="font-size:19px;font-weight:600;color:var(--text-secondary);">↔ 源文件关联列（与关键字同行）</label>' +
      '<input type="text" id="tpl-wiz-link-source" placeholder="如: K 或 住院号（可留空）" value="' + escapeHtml(a.linkSourceCol || '') + '" /></div>' +
      '<div><label style="font-size:19px;font-weight:600;color:var(--text-secondary);">↔ 被搜索文件对应列</label>' +
      '<input type="text" id="tpl-wiz-link-target" placeholder="如: G 或 住院号（可留空）" value="' + escapeHtml(a.linkTargetCol || '') + '" /></div>' +
      '<div><label style="font-size:19px;font-weight:600;color:var(--text-secondary);">相似阈值</label>' +
      '<input type="number" id="tpl-wiz-link-threshold" value="' + escapeHtml(String(a.linkThreshold || '0.5')) + '" min="0" max="1" step="0.1" style="width:70px;" title="电话号自动容错1-2位，不受此值影响" /></div>' +
      '</div><p style="font-size:18px;color:var(--text-muted);margin:8px 0 0 0;">电话号自动容错 1-2 位 / 地址类看公共子串占比（不填则跳过）</p>';
  } else if (s.type === 'scope') {
    // 搜索范围（可选）：指定列 / 指定表，留空=搜索全部（恢复 v2.3 引导的"指定列/指定表"能力）
    html += '<div class="guide-row">' +
      '<div><label style="font-size:19px;font-weight:600;color:var(--text-secondary);">◎ 指定列（逗号分隔，可留空）</label>' +
      '<input type="text" id="tpl-wiz-search-cols" placeholder="如: D 或 姓名（留空=全部列）" value="' + escapeHtml(a.searchCols || '') + '" /></div>' +
      '<div><label style="font-size:19px;font-weight:600;color:var(--text-secondary);">▦ 指定工作表（逗号分隔，可留空）</label>' +
      '<input type="text" id="tpl-wiz-search-sheets" placeholder="如: 1月（留空=全部表）" value="' + escapeHtml(a.searchSheets || '') + '" /></div>' +
      '</div><p style="font-size:18px;color:var(--text-muted);margin:8px 0 0 0;">常用：只搜姓名列 D，能大幅提速并避免其它列的干扰</p>';
  } else if (s.type === 'filter') {
    html += '<div class="guide-row">' +
      '<input type="text" id="tpl-wiz-filter-field" placeholder="筛选字段，如：医生（可留空）" value="' + escapeHtml(a.filterField || '') + '" />' +
      '<input type="text" id="tpl-wiz-filter-value" placeholder="筛选值，如：张三（可留空）" value="' + escapeHtml(a.filterValue || '') + '" /></div>';
  } else if (s.type === 'confirm') {
    html += '<div class="guide-summary">' + buildWizardSummary(g, a) + '</div>';
    html += '<div style="margin-top:10px;font-size:19px;color:var(--text-muted);">点击「▶ 后台运行」后，软件会在新标签页执行，完成后可到结果中心查看汇总。</div>';
  }
  html += '</div>';
  content.innerHTML = html;

  // ---- 绑定当前步骤的输入 / 选项事件 ----
  if (s.type === 'choice') {
    content.querySelectorAll('.guide-option').forEach(el => {
      el.addEventListener('click', () => { a[s.key] = el.dataset.value; renderTemplateWizard(); });
    });
  } else if (s.type === 'dir') {
    const dirInput = document.getElementById('tpl-wiz-dir');
    if (dirInput) dirInput.addEventListener('input', () => { a.searchDir = dirInput.value; });
    const btnDir = document.getElementById('tpl-wiz-browse-dir');
    if (btnDir) btnDir.addEventListener('click', async () => {
      const selected = await invoke('plugin:dialog|open', { options: { directory: true, title: '选择数据目录' } });
      if (selected) { a.searchDir = selected; renderTemplateWizard(); }
    });
    const btnFile = document.getElementById('tpl-wiz-browse-file');
    if (btnFile) btnFile.addEventListener('click', async () => {
      const selected = await invoke('plugin:dialog|open', { options: { title: '选择 Excel 文件' } });
      if (selected) { a.searchDir = selected; renderTemplateWizard(); }
    });
  } else if (s.type === 'number' || s.type === 'text' || s.type === 'textarea') {
    const el = document.getElementById('tpl-wiz-' + s.key);
    if (el) el.addEventListener('input', () => { a[s.key] = el.value; });
  } else if (s.type === 'source') {
    const sf = document.getElementById('tpl-wiz-source-file');
    const ss = document.getElementById('tpl-wiz-source-sheet');
    const sr = document.getElementById('tpl-wiz-source-range');
    if (sf) sf.addEventListener('input', () => { a.sourceFile = sf.value; });
    if (ss) ss.addEventListener('input', () => { a.sourceSheet = ss.value; });
    if (sr) sr.addEventListener('input', () => { a.sourceRange = sr.value; });
    const btn = document.getElementById('tpl-wiz-browse-source');
    if (btn) btn.addEventListener('click', async () => {
      const selected = await invoke('plugin:dialog|open', { options: { title: '选择包含关键字的 Excel 文件' } });
      if (selected) { a.sourceFile = selected; renderTemplateWizard(); }
    });
  } else if (s.type === 'aggInput') {
    // 聚合字段：求和 / 去重 / 合计（三个都可留空）
    ['sumFields', 'distinctFields', 'totalFields'].forEach(k => {
      const el = document.getElementById('tpl-wiz-' + k.replace(/([A-Z])/g, '-$1').toLowerCase());
      if (el) el.addEventListener('input', () => { a[k] = el.value; });
    });
  } else if (s.type === 'link') {
    // 关联校验（可选）：源文件列 / 目标列 / 阈值，全部留空则跳过
    const ls = document.getElementById('tpl-wiz-link-source');
    const lt = document.getElementById('tpl-wiz-link-target');
    const th = document.getElementById('tpl-wiz-link-threshold');
    if (ls) ls.addEventListener('input', () => { a.linkSourceCol = ls.value; });
    if (lt) lt.addEventListener('input', () => { a.linkTargetCol = lt.value; });
    if (th) th.addEventListener('input', () => { a.linkThreshold = th.value; });
  } else if (s.type === 'scope') {
    // 搜索范围（可选）：指定列 / 指定表，留空则搜索全部
    const sc = document.getElementById('tpl-wiz-search-cols');
    const ss = document.getElementById('tpl-wiz-search-sheets');
    if (sc) sc.addEventListener('input', () => { a.searchCols = sc.value; });
    if (ss) ss.addEventListener('input', () => { a.searchSheets = ss.value; });
  } else if (s.type === 'filter') {
    const f = document.getElementById('tpl-wiz-filter-field');
    const v = document.getElementById('tpl-wiz-filter-value');
    if (f) f.addEventListener('input', () => { a.filterField = f.value; });
    if (v) v.addEventListener('input', () => { a.filterValue = v.value; });
  }

  // ---- 导航按钮状态 ----
  const prevBtn = document.getElementById('tpl-wizard-prev');
  const nextBtn = document.getElementById('tpl-wizard-next');
  const resetBtn = document.getElementById('tpl-wizard-reset');
  if (prevBtn) prevBtn.style.visibility = tplWizPrevIndex(g, templateWizard.step, a) !== templateWizard.step ? 'visible' : 'hidden';
  if (nextBtn) nextBtn.textContent = (s.type === 'confirm' || templateWizard.step >= tplWizLastIndex(g, a)) ? '▶ 后台运行' : '下一步 →';
  if (resetBtn) resetBtn.style.visibility = (templateWizard.step > 0 || Object.keys(a).length > 0) ? 'visible' : 'hidden';
}

/** 判断某个引导步骤当前是否有效（condition 为空或满足；如"区域关键字"只在选中后显示） */
function tplWizStepOk(g, i, a) {
  const st = g.steps[i];
  return !!st && (!st.condition || st.condition(a));
}
/** 找下一个有效步骤下标（找不到返回 g.steps.length = 结束） */
function tplWizNextIndex(g, cur, a) {
  for (let i = cur + 1; i < g.steps.length; i++) if (tplWizStepOk(g, i, a)) return i;
  return g.steps.length;
}
/** 找上一个有效步骤下标（找不到返回自身，表示已在第一步） */
function tplWizPrevIndex(g, cur, a) {
  for (let i = cur - 1; i >= 0; i--) if (tplWizStepOk(g, i, a)) return i;
  return cur;
}
/** 最后一个有效步骤下标（确认页） */
function tplWizLastIndex(g, a) {
  for (let i = g.steps.length - 1; i >= 0; i--) if (tplWizStepOk(g, i, a)) return i;
  return 0;
}

function templateWizardPrev() {
  const g = TEMPLATE_GUIDES[templateCurrentFeature];
  if (!g) return;
  templateWizard.step = tplWizPrevIndex(g, templateWizard.step, templateWizard.answers);
  renderTemplateWizard();
}

function templateWizardReset() {
  const g = TEMPLATE_GUIDES[templateCurrentFeature];
  templateWizard.step = 0;
  templateWizard.answers = {};
  if (g) for (const st of g.steps) {
    if (st.default !== undefined) templateWizard.answers[st.key] = st.default;
  }
  renderTemplateWizard();
}

function templateWizardNext() {
  const g = TEMPLATE_GUIDES[templateCurrentFeature];
  if (!g) return;
  const s = g.steps[templateWizard.step];
  const a = templateWizard.answers;
  const missing = (key) => !String(a[key] || '').trim();
  if (s.type === 'choice' && !a[s.key]) { statusText.textContent = '⚠ 请先选择：' + s.title; return; }
  if (s.type === 'dir' && missing('searchDir')) { statusText.textContent = '⚠ 请先填写数据目录或文件'; return; }
  if (s.type === 'text' && s.required !== false && missing(s.key)) { statusText.textContent = '⚠ 请填写：' + s.title; return; }
  if (s.type === 'number') {
    const n = parseInt(a[s.key], 10);
    if (isNaN(n) || n < 0) { statusText.textContent = '⚠ 深度请填 0~20 的数字（0=不限）'; return; }
  }
  if (s.type === 'source') {
    if (missing('sourceFile')) { statusText.textContent = '⚠ 请先选择包含关键字的源文件'; return; }
    if (missing('sourceRange')) { statusText.textContent = '⚠ 请填写单元格范围（如 G1:G10000）'; return; }
  }
  if (s.type === 'confirm' || templateWizard.step >= tplWizLastIndex(g, a)) { runTemplateWizard(); return; }
  templateWizard.step = tplWizNextIndex(g, templateWizard.step, a);
  renderTemplateWizard();
}

/** 引导界面收集完毕 → 构造 parsed → 后台生成标签页执行（不跳转） */
async function runTemplateWizard() {
  const g = TEMPLATE_GUIDES[templateCurrentFeature];
  if (!g) return;
  // 保存本次引导草稿，返回列表再进入时保留
  templateWizardDrafts[templateCurrentFeature] = JSON.parse(JSON.stringify(templateWizard.answers || {}));
  if (templateCurrentFeature === 'smart') { smartMasterRun(); return; }   // 财务分析大师：先识别再预填
  const parsed = { mode: g.mode, goal: g.goal, answers: g.build(templateWizard.answers) };
  const tab = createTab(parsed.mode, { background: true });
  if (!tab) { statusText.textContent = '⚠ 创建后台标签失败'; return; }
  statusText.textContent = ' 正在后台生成「' + MODE_META[parsed.mode].name + '」标签页并执行...';
  try {
    await runBackgroundTemplateTab(tab, parsed);
    statusText.textContent = '✓ 已在后台生成「' + MODE_META[parsed.mode].name + '」标签页并执行完成，切过去即可查看';
  } catch (e) {
    statusText.textContent = '✕ 后台执行失败: ' + e;
  }
}

// 引导界面静态按钮（HTML 里固定存在，只需绑定一次）
const tplWizBack = document.getElementById('tpl-wizard-back');
if (tplWizBack) tplWizBack.addEventListener('click', backTemplateFeatureList);
const tplWizPrev = document.getElementById('tpl-wizard-prev');
if (tplWizPrev) tplWizPrev.addEventListener('click', templateWizardPrev);
const tplWizNext = document.getElementById('tpl-wizard-next');
if (tplWizNext) tplWizNext.addEventListener('click', templateWizardNext);
const tplWizReset = document.getElementById('tpl-wizard-reset');
if (tplWizReset) tplWizReset.addEventListener('click', templateWizardReset);
const tplWizToEditor = document.getElementById('tpl-wizard-to-editor');
if (tplWizToEditor) tplWizToEditor.addEventListener('click', () => { templateView = 'editor'; renderTemplateView(); });
const tplEdToWizard = document.getElementById('tpl-editor-to-wizard');
if (tplEdToWizard) tplEdToWizard.addEventListener('click', () => { templateView = 'wizard'; renderTemplateView(); });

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
      statusText.textContent = `▸ ${result.path}:${result.line_number}`;
    });
    resultsList.appendChild(item);
  }
  saveToResultCenter({
    modeName: '文本搜索',
    title: '「' + keyword + '」 ' + results.length + ' 条匹配',
    summary: '共 ' + results.length + ' 条匹配',
    sheet: {
      name: '文本搜索',
      headers: ['文件路径', '行号', '匹配内容', '大小'],
      rows: results.map(r => [r.path, r.line_number, r.line_content, formatFileSize(r.file_size)]),
    },
  });
}

async function startSearch() {
  if (isSearching) { statusText.textContent = '⏳ 已有搜索在进行中（同一时刻只允许一个搜索任务），请稍候'; return; }
  const keyword = inputKeyword.value.trim();
  if (!keyword) { statusText.textContent = '⚠ 请输入搜索关键字'; return; }
  const rootDir = inputRoot.value.trim();
  if (!rootDir) { statusText.textContent = '⚠ 请选择搜索目录'; return; }

  isSearching = true;
  btnSearch.disabled = true;
  statusText.textContent = '⌕ 搜索中...';
  statusStats.textContent = '';
  resultsList.dataset.opOwner = String(activeTabId);   // 标记结果归属的标签（后台完成时转存到该标签）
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
    if (stashBackgroundResult(resultsList, () => renderResults(results, keyword, config.use_regex), ['results-list'])) return;
    renderResults(results, keyword, config.use_regex);
    statusText.textContent = '✓ 搜索完成';
    statusStats.textContent = `共找到 ${results.length} 条匹配`;
  } catch (error) {
    if (stashBackgroundResult(resultsList, () => { resultsList.innerHTML = `<div class="placeholder">✕ ${escapeHtml(String(error))}</div>`; }, ['results-list'])) return;
    statusText.textContent = `✕ 搜索出错: ${error}`;
    resultsList.innerHTML = `<div class="placeholder">✕ ${escapeHtml(String(error))}</div>`;
  } finally {
    isSearching = false;
    btnSearch.disabled = false;
  }
}

// ============================================================
// 第六部分：Excel 搜索
// ============================================================

function renderMultiKeywordResults(data, container) {
  // 确保 Excel 模式（data-mode 控制显隐，渲染时确认是 excel 模式）
  const target = container || excelResultsList;
  if (!container) document.getElementById('results-panel').dataset.mode = 'excel';
  target.innerHTML = '';

  const { multi_results, total_keywords, stats } = data;

  // 导出按钮
  const exportBar = document.createElement('div');
  exportBar.className = 'export-bar';
  exportBar.innerHTML = `
    <button class="btn btn-small btn-export-excel">↓ 导出 Excel</button>
    <button class="btn btn-small btn-export-word">✎ 导出 Word 报告</button>
  `;
  target.appendChild(exportBar);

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
    <div class="summary-item"> 搜索关键字数：<strong>${total_keywords}</strong> 个</div>
    <div class="summary-item">▤ 扫描 Excel 文件：<strong>${stats.files_scanned}</strong> 个</div>
    <div class="summary-item">✓ 精确匹配：<strong>${stats.exact_matches}</strong> 条</div>
    <div class="summary-item">↔ 关联匹配：<strong>${stats.associative_matches}</strong> 条</div>
    <div class="summary-item">⏱ 耗时：<strong>${(stats.elapsed_ms / 1000).toFixed(2)}</strong> 秒</div>
  `;
  target.appendChild(summary);

  // 按关键字分组显示
  for (const result of multi_results) {
    const section = document.createElement('div');
    section.className = 'excel-section';

    const hasResults = result.exact_results.length > 0 || result.associative_results.length > 0;
    const icon = hasResults ? '✓' : '✕';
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
            <span class="assoc-primary">↔ 关联：${escapeHtml(assoc.linked_by)} = ${escapeHtml(assoc.linked_value)}</span>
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

    target.appendChild(section);
  }
  saveSearchDataToCenter(data, '智能·明细');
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
function renderCountResults(data, container) {
  const target = container || excelResultsList;
  if (!container) document.getElementById('results-panel').dataset.mode = 'excel';
  target.innerHTML = '';
  lastExcelResults = data;

  const exportBar = document.createElement('div');
  exportBar.className = 'export-bar';
  exportBar.innerHTML = `<button class="btn btn-small btn-export-excel">↓ 导出 Excel</button>`;
  target.appendChild(exportBar);

  exportBar.querySelector('.btn-export-excel').addEventListener('click', async () => {
    try {
      statusText.textContent = '↓ 正在导出...';
      const selected = await invoke('plugin:dialog|save', {
        options: { title: '保存 Excel 文件', defaultPath: '统计结果.xlsx', filters: [{ name: 'Excel 文件', extensions: ['xlsx'] }] }
      });
      if (!selected) { statusText.textContent = '已取消导出'; return; }
      await invoke('export_count', { counts: data.counts, outputPath: selected });
      statusText.textContent = '✓ 统计结果已导出';
    } catch (e) { statusText.textContent = `✕ 导出失败: ${e}`; }
  });

  const summary = document.createElement('div');
  summary.className = 'excel-summary';
  summary.innerHTML = `<div class="summary-item">▤ 统计完成 — <strong>${data.counts.length}</strong> 个字段</div>`;
  target.appendChild(summary);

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
  target.appendChild(table);
  saveSearchDataToCenter(data, '智能·统计');
}

/// 渲染"判断是否出现"结果（两列：字段 | 是/否）
function renderPresenceResults(data, container) {
  const target = container || excelResultsList;
  if (!container) document.getElementById('results-panel').dataset.mode = 'excel';
  target.innerHTML = '';
  lastExcelResults = data;

  // 导出按钮
  const exportBar = document.createElement('div');
  exportBar.className = 'export-bar';
  exportBar.innerHTML = `<button class="btn btn-small btn-export-excel">↓ 导出 Excel</button>`;
  target.appendChild(exportBar);
  exportBar.querySelector('.btn-export-excel').addEventListener('click', async () => {
    try {
      statusText.textContent = '↓ 正在导出...';
      const selected = await invoke('plugin:dialog|save', {
        options: { title: '保存 Excel 文件', defaultPath: '出现判断.xlsx', filters: [{ name: 'Excel 文件', extensions: ['xlsx'] }] }
      });
      if (!selected) { statusText.textContent = '已取消导出'; return; }
      await invoke('export_presence', { presence: data.presence, outputPath: selected });
      statusText.textContent = '✓ 出现判断结果已导出';
    } catch (e) { statusText.textContent = `✕ 导出失败: ${e}`; }
  });

  const summary = document.createElement('div');
  summary.className = 'excel-summary';
  summary.innerHTML = `<div class="summary-item">⌕ 判断完成 — <strong>${data.presence.length}</strong> 个字段</div>`;
  target.appendChild(summary);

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
  target.appendChild(table);
  saveSearchDataToCenter(data, '智能·判断');
}

/// 渲染聚合统计结果（求和、去重种类、合计）
function renderAggregateResults(data, container) {
  const target = container || excelResultsList;
  if (!container) document.getElementById('results-panel').dataset.mode = 'excel';
  target.innerHTML = '';
  lastExcelResults = data;

  // 导出按钮
  const exportBar = document.createElement('div');
  exportBar.className = 'export-bar';
  exportBar.innerHTML = `<button class="btn btn-small btn-export-excel">↓ 导出 Excel</button>`;
  target.appendChild(exportBar);
  exportBar.querySelector('.btn-export-excel').addEventListener('click', async () => {
    try {
      statusText.textContent = '↓ 正在导出...';
      const selected = await invoke('plugin:dialog|save', {
        options: { title: '保存 Excel 文件', defaultPath: '聚合统计.xlsx', filters: [{ name: 'Excel 文件', extensions: ['xlsx'] }] }
      });
      if (!selected) { statusText.textContent = '已取消导出'; return; }
      await invoke('export_aggregate', { aggregations: data.aggregations, outputPath: selected });
      statusText.textContent = '✓ 聚合统计已导出';
    } catch (e) { statusText.textContent = `✕ 导出失败: ${e}`; }
  });

  for (const agg of data.aggregations) {
    const section = document.createElement('div');
    section.className = 'excel-section';

    // 标题
    const h3 = document.createElement('h3');
    h3.innerHTML = `▤ 关键字：<mark>${escapeHtml(agg.keyword)}</mark> · 匹配 <strong>${agg.total_rows}</strong> 行`;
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
      cap.textContent = '+ 求和';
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
      cap.textContent = '# 去重种类统计';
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
      tr.innerHTML = `<td style="font-weight:bold">${escapeHtml(agg.grand_total.fields)}</td><td style="font-weight:bold;font-size:24px;color:#C00000">${formatNum(agg.grand_total.total)}</td>`;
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
    target.appendChild(section);
  }
  saveSearchDataToCenter(data, '智能·聚合');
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
    caption.textContent = `¶ ${primary.filename} · ${primary.sheet_name}`;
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
  if (isSearching) { statusText.textContent = '⏳ 已有搜索在进行中（同一时刻只允许一个搜索任务），请稍候'; return; }
  const rawText = inputExcelKeywords.value.trim();
  if (!rawText) { statusText.textContent = '⚠ 请输入搜索关键字'; return; }
  const keywords = rawText.split(/[;；\r\n]+/).map(s => s.trim()).filter(s => s.length > 0);
  if (keywords.length === 0) { statusText.textContent = '⚠ 请输入搜索关键字'; return; }
  const rootDirs = getExcelDirs();
  if (rootDirs.length === 0) { statusText.textContent = '⚠ 请至少添加一个 Excel 目录'; return; }

  isSearching = true;
  btnExcelSearch.disabled = true;
  statusText.textContent = `⌕ 正在搜索 ${keywords.length} 个关键字...`;
  statusStats.textContent = '';
  excelResultsList.dataset.opOwner = String(activeTabId);   // 标记结果归属的标签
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
      if (stashBackgroundResult(excelResultsList, () => renderPresenceResults(data), ['excel-results-list'])) return;
      renderPresenceResults(data);
      statusText.textContent = '✓ 判断完成';
      statusStats.textContent = `${keywords.length} 个字段`;
      return;
    }

    if (data.aggregate_mode) {
      if (stashBackgroundResult(excelResultsList, () => renderAggregateResults(data), ['excel-results-list'])) return;
      renderAggregateResults(data);
      statusText.textContent = '✓ 聚合统计完成';
      statusStats.textContent = `${keywords.length} 个关键字`;
      return;
    }

    if (data.count_mode) {
      if (stashBackgroundResult(excelResultsList, () => renderCountResults(data), ['excel-results-list'])) return;
      renderCountResults(data);
      statusText.textContent = '✓ 统计完成';
      statusStats.textContent = `${keywords.length} 个字段`;
      return;
    }

    if (stashBackgroundResult(excelResultsList, () => renderMultiKeywordResults(data), ['excel-results-list'])) return;
    renderMultiKeywordResults(data);
    statusText.textContent = '✓ Excel 搜索完成';
    statusStats.textContent = `${keywords.length} 个关键字 | 精确 ${data.stats.exact_matches} 条 | 关联 ${data.stats.associative_matches} 条`;
  } catch (error) {
    if (stashBackgroundResult(excelResultsList, () => { excelResultsList.innerHTML = `<div class="placeholder">✕ ${escapeHtml(String(error))}</div>`; }, ['excel-results-list'])) return;
    statusText.textContent = `✕ 搜索出错: ${error}`;
    excelResultsList.innerHTML = `<div class="placeholder">✕ ${escapeHtml(String(error))}</div>`;
  } finally {
    isSearching = false;
    btnExcelSearch.disabled = false;
  }
}

// ============================================================
// 第七部分：批量搜索
// ============================================================

function renderBatchResults(data, container) {
  // 确保 Excel 模式（data-mode 控制显隐，渲染时确认是 excel 模式）
  const target = container || excelResultsList;
  if (!container) document.getElementById('results-panel').dataset.mode = 'excel';
  target.innerHTML = '';

  const { batch_results, total_keywords, stats } = data;

  // 导出按钮
  const exportBar = document.createElement('div');
  exportBar.className = 'export-bar';
  exportBar.innerHTML = `
    <button class="btn btn-small btn-export-excel">↓ 导出 Excel</button>
    <button class="btn btn-small btn-export-word">✎ 导出 Word 报告</button>
  `;
  target.appendChild(exportBar);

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
    <div class="summary-item"> 搜索关键字数：<strong>${total_keywords}</strong> 个</div>
    <div class="summary-item">✓ 精确匹配：<strong>${stats.exact_matches}</strong> 条</div>
    <div class="summary-item">↔ 关联匹配：<strong>${stats.associative_matches}</strong> 条</div>
    <div class="summary-item">⏱ 耗时：<strong>${(stats.elapsed_ms / 1000).toFixed(2)}</strong> 秒</div>
  `;
  target.appendChild(summary);

  // 按关键字分组显示
  for (const batch of batch_results) {
    const section = document.createElement('div');
    section.className = 'excel-section';

    const hasResults = batch.exact_results.length > 0 || batch.associative_results.length > 0;
    const icon = hasResults ? '✓' : '✕';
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
            <span class="assoc-primary">↔ 关联：${escapeHtml(assoc.linked_by)} = ${escapeHtml(assoc.linked_value)}</span>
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

    target.appendChild(section);
  }
  saveSearchDataToCenter(data, '智能·批量明细');
}

async function startBatchSearch() {
  if (isSearching) { statusText.textContent = '⏳ 已有搜索在进行中（同一时刻只允许一个搜索任务），请稍候'; return; }
  const sourceFile = inputSourceFile.value.trim();
  if (!sourceFile) { statusText.textContent = '⚠ 请选择源 Excel 文件'; return; }
  const sourceSheet = inputSourceSheet.value.trim();
  // 工作表留空 = 遍历所有表（不阻断）
  const cellRange = inputCellRange.value.trim();
  if (!cellRange) { statusText.textContent = '⚠ 请输入单元格范围'; return; }
  const searchDirs = getExcelDirs();
  if (searchDirs.length === 0) { statusText.textContent = '⚠ 请至少添加一个 Excel 搜索目录'; return; }

  isSearching = true;
  btnBatchSearch.disabled = true;
  statusText.textContent = '⌕ 正在批量搜索...';
  statusStats.textContent = '';
  excelResultsList.dataset.opOwner = String(activeTabId);   // 标记结果归属的标签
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
      if (stashBackgroundResult(excelResultsList, () => renderPresenceResults(data), ['excel-results-list'])) return;
      renderPresenceResults(data);
      statusText.textContent = '✓ 判断完成';
      statusStats.textContent = `${data.presence.length} 个字段`;
      return;
    }
    if (data.aggregate_mode) {
      if (stashBackgroundResult(excelResultsList, () => renderAggregateResults(data), ['excel-results-list'])) return;
      renderAggregateResults(data);
      statusText.textContent = '✓ 聚合统计完成';
      statusStats.textContent = `${data.aggregations.length} 个关键字`;
      return;
    }
    if (stashBackgroundResult(excelResultsList, () => renderBatchResults(data), ['excel-results-list'])) return;
    renderBatchResults(data);
    statusText.textContent = '✓ 批量搜索完成';
    statusStats.textContent = `${data.total_keywords} 个关键字 | 精确 ${data.stats.exact_matches} 条 | 关联 ${data.stats.associative_matches} 条`;
  } catch (error) {
    if (stashBackgroundResult(excelResultsList, () => { excelResultsList.innerHTML = `<div class="placeholder">✕ ${escapeHtml(String(error))}</div>`; }, ['excel-results-list'])) return;
    statusText.textContent = `✕ 批量搜索出错: ${error}`;
    excelResultsList.innerHTML = `<div class="placeholder">✕ ${escapeHtml(String(error))}</div>`;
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
    statusText.textContent = '↓ 正在导出 Excel...';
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
      keyword: data.exact_results.length > 0 ? '搜索' : inputExcelKeywords.value.trim().split(/[;；\r\n]+/)[0] || '搜索',
      originalMode: isOriginalMode(),
    });
    statusText.textContent = '✓ ' + result;
  } catch (error) {
    statusText.textContent = `✕ 导出 Excel 失败: ${error}`;
  }
}

async function exportToWord(data) {
  try {
    statusText.textContent = '✎ 正在生成 Word 报告...';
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
      keyword: inputExcelKeywords.value.trim().split(/[;；\r\n]+/)[0] || '搜索',
    });
    statusText.textContent = '✓ ' + result;
  } catch (error) {
    statusText.textContent = `✕ 导出 Word 失败: ${error}`;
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
  statusText.textContent = '▸ 正在打开文件选择器...';
  try {
    const selected = await invoke('plugin:dialog|open', {
      options: { directory: true, multiple: false, title: '选择搜索目录' }
    });
    if (selected) { inputRoot.value = selected; statusText.textContent = '就绪'; }
    else { statusText.textContent = '已取消选择'; }
  } catch (e) {
    statusText.textContent = '✕ 错误: ' + (e?.message || e);
  }
});

btnExcelBrowse.addEventListener('click', async () => {
  statusText.textContent = '▸ 正在打开文件选择器...';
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
    statusText.textContent = '✕ 错误: ' + (e?.message || e);
  }
});

// 批量搜索事件绑定
btnSourceBrowse.addEventListener('click', async () => {
  statusText.textContent = '▸ 正在打开文件选择器...';
  try {
    const selected = await invoke('plugin:dialog|open', {
      options: { directory: false, multiple: false, title: '选择源 Excel 文件',
        filters: [{ name: 'Excel 文件', extensions: ['xlsx', 'xls', 'xlsm'] }] }
    });
    if (selected) { inputSourceFile.value = selected; statusText.textContent = '就绪'; }
    else { statusText.textContent = '已取消选择'; }
  } catch (e) {
    statusText.textContent = '✕ 错误: ' + (e?.message || e);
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
    statusText.textContent = `⌕ 已扫描 ${progress.files_searched} 个文件...`;
    statusStats.textContent = progress.current_file;
  });

  await listen('search-complete', (event) => {
    const stats = event.payload;
    console.log(`搜索完成: ${stats.files_searched} 个文件, ${stats.matches_found} 条匹配, ${stats.elapsed_ms}ms`);
  });

  // Excel 搜索进度
  await listen('excel-progress', (event) => {
    const progress = event.payload;
    statusText.textContent = `▤ ${progress.stage}`;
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

// 默认显示查询模式（延迟一帧确保 DOM 就绪）
setTimeout(() => { try { guide.start(); } catch (e) { console.error('查询模式初始化失败:', e); } }, 50);

statusText.textContent = '就绪 - 输入关键字搜索 Excel';
console.log('Flash Searcher v2.10.0 已加载');

// ============================================================
// 问答式提问界面
// ============================================================
// 问答式提问界面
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
    { key: 'mode', title: '您想做什么？', desc: '选择这次要做什么：判断是否出现 / 统计次数 / 聚合统计 / 查看明细', type: 'choice',
      options: [
        { value: 'presence', label: '✓ 判断是否出现', desc: '名单里的人/号是否在这些 Excel 里出现（输出 是/否）' },
        { value: 'count', label: '# 统计出现次数', desc: '每个名字/号码在这些 Excel 里出现多少次' },
        { value: 'aggregate', label: '▤ 聚合统计', desc: '对匹配行求和、统计种类数（如：每个科室的总金额）' },
        { value: 'search', label: '¶ 普通搜索', desc: '查看匹配的每一条明细记录（可导出 Excel）' }
      ] },
    // 步骤1: 搜索类型
    { key: 'searchType', title: '您想搜索什么？', desc: '选择关键字从哪来：手动输入，或从 Excel 区域读取（适合大量名单）', type: 'choice',
      options: [
        { value: 'single', label: '⌕ 手动输入关键字', desc: '输入一个或多个关键字，多个用分号分隔，逐一搜索' },
        { value: 'range', label: '▦ 区域内的所有关键字', desc: '从 Excel 文件指定区域读取多个关键字，逐一搜索' }
      ] },
    // 步骤2: 关键字来源（区域模式）
    { key: 'source', title: '关键字在哪个文件中？', desc: '请指定包含关键字的文件、工作表和单元格范围', type: 'sourceInput',
      condition: () => guide.answers.searchType === 'range' },
    // 步骤3: 手动输入关键字
    { key: 'keyword', title: '请输入关键字', desc: '输入一个或多个关键字，多个用分号分隔（如：张三；住院号12345；7月份）', type: 'keywordInput',
      condition: () => guide.answers.searchType === 'single' },
    // 步骤4: 搜索范围
    { key: 'scope', title: '您想在哪里搜索？', desc: '指定搜索目录（如 D:\\医院数据\\2026年），可选限制工作表或列', type: 'scopeInput' },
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
      keywords: a.searchType === 'single' ? a.keyword.split(/[;；\r\n]+/).map(s => s.trim()).filter(s => s.length > 0) : [],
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

    // 记录发起搜索的标签：结果完成后如果该标签已不在前台，写进它的存档，不污染当前标签
    const ownerTabId = guide._ownerTab || activeTabId;
    const applyResult = (result) => {
      if (ownerTabId === activeTabId) {
        // 发起标签仍在前台：正常渲染
        this.answers._results = result;
        this.step = this.steps.length - 1;
        renderGuide();
        updateGuideNav();
      } else {
        // 后台完成：把结果寄放到发起标签自己的存档，切回去时自动恢复
        const owner = tabs.find(t => t.id === ownerTabId);
        if (owner) {
          owner.state = owner.state || { mode: 'guide' };
          owner.state.guide = owner.state.guide || { step: 0, answers: {} };
          owner.state.guide.answers._results = result;
          owner.state.guide.step = this.steps.length - 1;
        }
        statusText.textContent = '✓ 后台标签的搜索已完成，切过去即可查看';
      }
    };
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
        applyResult({ loading: false, error: null, data });
      } catch (e) {
        applyResult({ loading: false, error: String(e), data: null });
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
      html += '<div class="guide-option' + sel + '" data-value="' + o.value + '">' + o.label + '<br><small style="font-weight:400;font-size:18px;color:var(--text-muted);">' + o.desc + '</small></div>';
    });
    html += '</div>';
  } else if (s.type === 'keywordInput') {
    html += '<input type="text" id="guide-input-keyword" placeholder="多个关键字用分号分隔，如：张三；住院号12345；7月份" value="' + escapeHtml(guide.answers.keyword || '') + '" style="width:100%;box-sizing:border-box;padding:8px 12px;background:var(--bg-primary);border:1px solid var(--border);border-radius:6px;color:var(--text-primary);font-size:21px;font-family:var(--font-sans);outline:none;" />';
  } else if (s.type === 'sourceInput') {
    html += '<div class="guide-row">';
    html += '<div><label style="font-size:19px;font-weight:600;color:var(--text-secondary);">文件路径</label><input type="text" id="guide-input-source-file" placeholder="选择或输入 Excel 文件路径..." value="' + escapeHtml(guide.answers.sourceFile || '') + '" /><button class="btn btn-small" id="guide-browse-source">▸ 浏览</button></div>';
    html += '<div><label style="font-size:19px;font-weight:600;color:var(--text-secondary);">工作表名（留空=遍历所有表）</label><input type="text" id="guide-input-source-sheet" placeholder="如: 1月" value="' + escapeHtml(guide.answers.sourceSheet || '') + '" /></div>';
    html += '<div><label style="font-size:19px;font-weight:600;color:var(--text-secondary);">单元格范围</label><input type="text" id="guide-input-source-range" placeholder="如: G9:G10000" value="' + escapeHtml(guide.answers.sourceRange || '') + '" /></div>';
    html += '</div>';
  } else if (s.type === 'scopeInput') {
    html += '<div class="guide-row">';
    html += '<div><label style="font-size:19px;font-weight:600;color:var(--text-secondary);">▸ 搜索目录</label><input type="text" id="guide-input-search-dir" placeholder="选择或输入搜索目录，如 D:\\医院数据\\2026年" value="' + escapeHtml(guide.answers.searchDir || '') + '" /><button class="btn btn-small" id="guide-browse-dir">▸ 浏览</button></div>';
    html += '<div><label style="font-size:19px;font-weight:600;color:var(--text-secondary);">¶ 指定文件（可选，填了只搜该文件）</label><input type="text" id="guide-input-search-file" placeholder="指定 Excel 文件路径..." value="' + escapeHtml(guide.answers.searchFile || '') + '" /><button class="btn btn-small" id="guide-browse-file">▸ 浏览</button></div>';
    html += '<div><label style="font-size:19px;font-weight:600;color:var(--text-secondary);">▦ 指定表（可选）</label><input type="text" id="guide-input-search-sheets" placeholder="表名: 7月份" value="' + escapeHtml(guide.answers.searchSheets || '') + '" /></div>';
    html += '<div><label style="font-size:19px;font-weight:600;color:var(--text-secondary);">◎ 指定列（可选）</label><input type="text" id="guide-input-search-cols" placeholder="列名或字母: 姓名,A" value="' + escapeHtml(guide.answers.searchCols || '') + '" /></div>';
    html += '<div><label style="font-size:19px;font-weight:600;color:var(--text-secondary);">⏬ 搜索深度</label><input type="number" id="guide-input-depth" value="' + (guide.answers.searchDepth || '1') + '" min="0" max="20" style="width:80px;" title="1=只搜根目录，2=进一层子文件夹，0=不限" /></div>';
    html += '</div>';
  } else if (s.type === 'aggregateInput') {
    html += '<div><label style="font-size:19px;font-weight:600;color:var(--text-secondary);">+ 求和字段（逗号分隔）</label><input type="text" id="guide-input-sum-fields" placeholder="如: 红会金额,押金" value="' + escapeHtml(guide.answers.sumFields || '') + '" /></div>';
    html += '<div><label style="font-size:19px;font-weight:600;color:var(--text-secondary);"># 去重统计字段（逗号分隔）</label><input type="text" id="guide-input-distinct-fields" placeholder="如: 姓名,身份证号" value="' + escapeHtml(guide.answers.distinctFields || '') + '" /></div>';
    html += '<div><label style="font-size:19px;font-weight:600;color:var(--text-secondary);">Σ 合计字段（求和字段的子集）</label><input type="text" id="guide-input-total-fields" placeholder="如: 红会金额,押金" value="' + escapeHtml(guide.answers.totalFields || '') + '" /></div>';
  } else if (s.type === 'linkInput') {
    html += '<div class="guide-row">';
    html += '<div><label style="font-size:19px;font-weight:600;color:var(--text-secondary);">↔ 源关联列</label><input type="text" id="guide-input-link-source" placeholder="源文件列: K 或 联系电话" value="' + escapeHtml(guide.answers.linkSourceCol || '') + '" /></div>';
    html += '<div><label style="font-size:19px;font-weight:600;color:var(--text-secondary);">↔ 范围关联列</label><input type="text" id="guide-input-link-target" placeholder="命中行列: G 或 联系电话" value="' + escapeHtml(guide.answers.linkTargetCol || '') + '" /></div>';
    html += '<div><label style="font-size:19px;font-weight:600;color:var(--text-secondary);">相似阈值</label><input type="number" id="guide-input-link-threshold" value="' + (guide.answers.linkThreshold || '0.5') + '" min="0" max="1" step="0.1" style="width:70px;" title="电话号自动容错1-2位，不受此值影响" /></div>';
    html += '</div><p style="font-size:18px;color:var(--text-muted);margin:8px 0 0 0;">电话号自动容错1-2位 / 地址类看公共子串占比（填了关联列才生效，留空则跳过）</p>';
  } else if (s.type === 'confirm') {
    const a = guide.answers;
    html += '<div class="guide-summary">';
    if (a.searchType === 'single') {
    const kws = (a.keyword || '').split(/[;；\r\n]+/).map(s => s.trim()).filter(s => s.length > 0);
    html += '<div>⌕ 关键字（' + kws.length + ' 个）：<strong>' + escapeHtml(kws.join('、')) + '</strong></div>';
    } else {
      html += '<div>▦ 源文件：<strong>' + escapeHtml(a.sourceFile) + '</strong> · 表 <strong>' + (a.sourceSheet || '全部') + '</strong> · 范围 <strong>' + (a.sourceRange || '') + '</strong></div>';
    }
    if (a.searchFile?.trim()) {
      html += '<div>¶ 指定文件：<strong>' + escapeHtml(a.searchFile) + '</strong></div>';
    } else {
      html += '<div>▸ 搜索目录：<strong>' + escapeHtml(a.searchDir) + '</strong></div>';
    }
    if (a.searchSheets) html += '<div>▦ 指定表：<strong>' + escapeHtml(a.searchSheets) + '</strong></div>';
    if (a.searchCols) html += '<div>◎ 指定列：<strong>' + escapeHtml(a.searchCols) + '</strong></div>';
    html += '<div>▤ 模式：<strong>' + ({ presence:'判断是否出现', count:'统计出现次数', aggregate:'聚合统计', search:'普通搜索' }[a.mode] || '普通搜索') + '</strong></div>';
    html += '<div>⏬ 搜索深度：<strong>' + (a.searchDepth === '0' ? '不限' : (a.searchDepth || '1')) + '</strong></div>';
    if (a.linkSourceCol || a.linkTargetCol) {
      html += '<div>↔ 关联校验：<strong>' + escapeHtml(a.linkSourceCol || '(未填)') + ' → ' + escapeHtml(a.linkTargetCol || '(未填)') + '</strong>，阈值 <strong>' + (a.linkThreshold || '0.5') + '</strong></div>';
    }
    html += '</div>';
  } else if (s.type === 'results') {
    const r = guide.answers._results;
    if (!r) {
      html += '<p style="color:var(--text-muted);text-align:center;padding:30px 0;">尚未搜索</p>';
    } else if (r.loading) {
      html += '<div style="text-align:center;padding:20px 0;"><div style="display:inline-block;width:32px;height:32px;border:3px solid #e2e8f0;border-top-color:#0284c7;border-radius:50%;animation:spin 0.8s linear infinite;"></div><p style="color:var(--text-muted);margin-top:12px;">⌕ 搜索中，请稍候...</p></div>';
    } else if (r.error) {
      html += '<div style="background:#fef2f2;border:1px solid #fca5a5;border-radius:8px;padding:14px;color:#991b1b;">✕ 搜索出错：' + escapeHtml(r.error) + '</div>';
    } else if (r.data) {
      const d = r.data;
      const centerEntry = guideDataToCenter(d);
      if (centerEntry) saveToResultCenter(centerEntry);
      // 通用顶部栏：导出 + 去重切换
      const dedupChecked = guide.answers._dedupKeywords === true;
      html += '<div style="display:flex;align-items:center;gap:8px;margin-bottom:8px;flex-wrap:wrap;">';
      html += '<span style="font-size:21px;color:var(--text-secondary);">共 <strong>' + (d.presence?.length || d.counts?.length || d.aggregations?.length || d.stats?.exact_matches || 0) + '</strong> 条</span>';
      html += '<button id="guide-export-btn" class="btn btn-small" style="margin-left:auto;">↓ 导出 Excel</button>';
      html += '<label style="font-size:19px;display:flex;align-items:center;gap:4px;cursor:pointer;"><input type="checkbox" id="guide-dedup-check" ' + (dedupChecked ? 'checked' : '') + ' />去重</label></div>';
      html += '<div style="max-height:400px;overflow-y:auto;border:1px solid #e2e8f0;border-radius:8px;padding:8px;">';
      if (d.presence_mode && d.presence) {
        html += '<table class="excel-table"><thead><tr><th>字段</th><th>是否出现</th></tr></thead><tbody>';
        for (const p of d.presence) {
          const ok = p.present === '是';
          html += '<tr><td>' + escapeHtml(p.keyword) + '</td><td style="color:' + (ok?'#059669':'#dc2626') + ';font-weight:bold">' + p.present + '</td></tr>';
        }
        html += '</tbody></table>';
      } else if (d.count_mode && d.counts) {
        html += '<div style="margin-bottom:8px;font-size:21px;color:var(--text-secondary);">共 <strong>' + d.counts.length + '</strong> 个字段</div>';
        html += '<table class="excel-table"><thead><tr><th>字段</th><th>次数</th></tr></thead><tbody>';
        for (const c of d.counts) {
          html += '<tr><td>' + escapeHtml(c.keyword) + '</td><td style="font-weight:bold">' + c.count + '</td></tr>';
        }
        html += '</tbody></table>';
      } else if (d.aggregate_mode && d.aggregations) {
        html += '<div style="margin-bottom:8px;font-size:21px;color:var(--text-secondary);">共 <strong>' + d.aggregations.length + '</strong> 个关键字</div>';
        for (const ag of d.aggregations) {
          html += '<div style="margin:8px 0;font-weight:600;color:#0f172a;">▤ ' + escapeHtml(ag.keyword) + '</div>';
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
            html += '<div style="margin-top:4px;padding:6px 10px;background:#f0fdf4;border-radius:6px;font-size:21px;font-weight:600;">Σ 合计：<span style="color:#dc2626;">' + (typeof ag.grand_total.total === 'number' ? ag.grand_total.total.toFixed(2) : ag.grand_total.total) + '</span></div>';
          }
        }
      } else {
        // 普通搜索：汇总方式切换 + 完整表格
        // 【注意】数据源兼容：普通搜索返回 multi_results，批量搜索返回 batch_results
        const mode = guide.answers._summaryMode || "original";
        html += '<div style="display:flex;align-items:center;gap:8px;margin-bottom:4px;"><span style="font-size:19px;color:var(--text-secondary);">▦ 汇总方式</span>';
        html += '<select id="guide-summary-mode" style="padding:2px 6px;border:1px solid #d1d5db;border-radius:4px;font-size:19px;">';
        html += '<option value="merged"' + (mode==='merged'?' selected':'') + '>汇总模式</option>';
        html += '<option value="original"' + (mode==='original'?' selected':'') + '>原表模式</option></select></div>';
        const resultsList = d.multi_results || d.batch_results;
        if (resultsList) {
          for (const mr of resultsList) {
            const exact = mr.exact_results || [];
            if (exact.length > 0) {
              html += '<div style="margin:6px 0;font-weight:600;font-size:21px;">⌕ 关键字：<mark>' + escapeHtml(mr.keyword || '') + '</mark></div>';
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
      html += '<div style="margin-top:12px;font-size:19px;color:var(--text-muted);">⏱ 耗时 ' + ((d.stats?.elapsed_ms || 0) / 1000).toFixed(2) + ' 秒</div>';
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
          statusText.textContent = '↓ 正在导出...';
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
          statusText.textContent = '✓ 已导出';
        } catch (e) { statusText.textContent = `✕ 导出失败: ${e}`; }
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
  nextBtn.textContent = isConfirm ? '▶ 开始搜索' : '下一步 →';
  skipBtn.style.visibility = 'visible';
  skipBtn.textContent = '跳过';
  skipBtn.onclick = () => guide.skip();
}

// 查询模式切换

// 上一步/下一步/重新开始
document.getElementById('guide-prev').addEventListener('click', () => guide.prev());
document.getElementById('guide-next').addEventListener('click', () => guide.next());
document.getElementById('guide-reset').addEventListener('click', () => {
  if (confirm('确定要清空所有已填条件，重新开始吗？')) guide.reset();
});

// 启动时默认打开「智慧入口」(模板模式)——入口已从查询模式改为模板模式
openTab('template');

// 启动分离窗口支持：主窗口注册"并入"监听；分离窗口认领自己的标签数据
initDetachedWindow();

// ============================================================
// 知识库（V1）：让软件学习本地 Excel 结构画像，用大白话查询
// ============================================================
// 说明：学习 = 扫描目录把 文件→表→列 的结构统计写进 AppData 的知识库
//       （SQLite）；查询 = 关键字 + 同义词打分（V2 将叠加向量语义检索）。
//       数据完全本地，不上传任何服务器。

const kbDirList = document.getElementById('kb-dir-list');
const kbAddDir = document.getElementById('kb-add-dir');
const kbLearnBtn = document.getElementById('kb-learn-btn');
const kbDepth = document.getElementById('kb-depth');
const kbProgress = document.getElementById('kb-progress');
const kbProgressText = document.getElementById('kb-progress-text');
const kbProgressBar = document.getElementById('kb-progress-bar');
const kbStatus = document.getElementById('kb-status');
const kbQueryInput = document.getElementById('kb-query');
const kbQueryBtn = document.getElementById('kb-query-btn');
const kbClearBtn = document.getElementById('kb-clear-btn');
const kbResults = document.getElementById('kb-results');
const kbVectorBtn = document.getElementById('kb-vector-btn');
const kbVectorProgress = document.getElementById('kb-vector-progress');
const kbVectorProgressText = document.getElementById('kb-vector-progress-text');
const kbVectorProgressBar = document.getElementById('kb-vector-progress-bar');
const kbModelSelect = document.getElementById('kb-model');
const kbMirror = document.getElementById('kb-mirror');
const kbSemantic = document.getElementById('kb-semantic');
const kbRerankModelSelect = document.getElementById('kb-rerank-model');
const kbRerankBtn = document.getElementById('kb-rerank-btn');
const kbRerankProgress = document.getElementById('kb-rerank-progress');
const kbRerankProgressText = document.getElementById('kb-rerank-progress-text');
const kbRerankProgressBar = document.getElementById('kb-rerank-progress-bar');
const kbRerank = document.getElementById('kb-rerank');

// 目录输入行（与搜索模式同款交互：可输入可浏览）
let kbDirSeq = 0;
function addKbDirInput(value = '') {
  const row = document.createElement('div');
  row.className = 'dir-input';
  const inputId = 'kb-dir-input-' + (++kbDirSeq);
  row.innerHTML = `
    <input type="text" id="${inputId}" placeholder="选择或输入目录路径..." value="${escapeHtml(value)}" />
    <button class="btn btn-small dir-browse-btn">▸ 浏览</button>
    <button class="dir-remove-btn">✕</button>
  `;
  row.querySelector('.dir-browse-btn').addEventListener('click', async () => {
    try {
      const selected = await invoke('plugin:dialog|open', {
        options: { directory: true, multiple: false, title: '选择要学习的目录' }
      });
      if (selected) row.querySelector('input').value = selected;
    } catch (e) {
      statusText.textContent = '✕ 错误: ' + (e?.message || e);
    }
  });
  row.querySelector('.dir-remove-btn').addEventListener('click', () => row.remove());
  kbDirList.appendChild(row);
}
kbAddDir.addEventListener('click', () => addKbDirInput());

function getKbDirs() {
  const inputs = kbDirList.querySelectorAll('.dir-input input[type="text"]');
  const dirs = [];
  for (const inp of inputs) {
    const v = inp.value.trim();
    if (v) dirs.push(v);
  }
  return dirs;
}

// 监听 Rust 端学习进度事件（kb-progress）
async function listenKbProgress() {
  try {
    await listen('kb-progress', (e) => {
      const p = e.payload || {};
      kbProgress.style.display = 'block';
      kbProgressText.textContent = `⌘ 学习中 ${p.done}/${p.total}：${p.message || ''}`;
      if (p.total > 0) kbProgressBar.style.width = Math.round((p.done / p.total) * 100) + '%';
    });
  } catch (_) { /* 非 Tauri 环境（如纯浏览器测试）忽略 */ }
}

// 开始学习：扫描目录 → 结构画像入库（增量：未变化的文件自动跳过）
async function kbLearn() {
  const dirs = getKbDirs();
  if (!dirs.length) {
    statusText.textContent = '⚠ 请先添加要学习的目录或文件';
    return;
  }
  kbLearnBtn.disabled = true;
  kbProgress.style.display = 'block';
  kbProgressBar.style.width = '0%';
  kbProgressText.textContent = '⏳ 正在扫描文件...';
  kbResults.innerHTML = '';
  try {
    const stats = await invoke('kb_learn', { rootDirs: dirs, searchDepth: parseInt(kbDepth.value, 10) || 0 });
    kbProgressBar.style.width = '100%';
    kbProgressText.textContent = `✓ 学习完成：扫描 ${stats.files_scanned} 个文件，新增/更新 ${stats.files_learned}，跳过 ${stats.files_skipped}，失败 ${stats.files_failed}；学到 ${stats.sheets_learned} 张表 / ${stats.columns_learned} 列 / ${stats.rows_scanned} 行，耗时 ${(stats.elapsed_ms / 1000).toFixed(1)} 秒`;
    await renderKbStatus();
    await renderKbVectorStatus();
    if (stats.errors && stats.errors.length) {
      kbResults.innerHTML = '<div style="color:#dc2626;font-size:19px;">⚠ 以下文件读取失败（格式不支持或已损坏）：<br>' +
        stats.errors.slice(0, 5).map(escapeHtml).join('<br>') + '</div>';
    }
  } catch (e) {
    kbProgressText.textContent = '✕ 学习失败: ' + (e?.message || e);
  } finally {
    kbLearnBtn.disabled = false;
  }
}
kbLearnBtn.addEventListener('click', kbLearn);

// 展示知识库状态（文件/表/列/行数 + 库大小）
async function renderKbStatus() {
  if (!kbStatus) return;
  try {
    renderKbVectorStatus();
    renderKbRerankStatus();
    const st = await invoke('kb_status');
    if (st.file_count === 0) {
      kbStatus.style.display = 'block';
      kbStatus.innerHTML = '<div style="color:var(--text-muted);font-size:19px;">知识库还是空的：先在上方选择目录并点击「⌘ 开始学习」</div>';
      return;
    }
    kbStatus.style.display = 'block';
    kbStatus.innerHTML = '<div style="font-size:19px;color:var(--text-secondary);">▣ 已学习 <b style="color:var(--text-primary);">' + st.file_count +
      '</b> 个文件 · <b>' + st.sheet_count + '</b> 张表 · <b>' + st.column_count + '</b> 列 · 共 <b>' +
      st.total_rows.toLocaleString() + '</b> 行数据（库文件 ' + formatFileSize(st.db_size_bytes) + '）</div>';
  } catch (e) {
    kbStatus.style.display = 'block';
    kbStatus.innerHTML = '<div style="color:#dc2626;font-size:19px;">✕ 获取知识库状态失败: ' + escapeHtml(e?.message || e) + '</div>';
  }
}

// 查询知识库：用大白话找到最相关的 文件/表/列
async function kbQuery() {
  const q = kbQueryInput.value.trim();
  if (!q) {
    kbResults.innerHTML = '<div style="color:var(--text-muted);font-size:19px;">请输入要查找的内容，例如：门诊收入 / 病人类别 / 医保报销</div>';
    return;
  }
  kbQueryBtn.disabled = true;
  kbResults.innerHTML = '<div style="color:var(--text-muted);font-size:19px;">⌕ 正在搜索知识库...</div>';
  try {
    const useSemantic = kbSemantic ? kbSemantic.checked : true;
    // 精排只在语义搜索开启时有意义（后端仅在语义路径使用重排）
    const useRerank = kbRerank ? (kbRerank.checked && useSemantic) : false;
    const hits = await invoke('kb_query', { query: q, limit: 20, semantic: useSemantic, rerank: useRerank });
    if (!hits || !hits.length) {
      kbResults.innerHTML = '<div style="color:var(--text-muted);font-size:19px;">没有找到相关内容。可以先「⌘ 开始学习」再搜索；也可以换个说法（如：金额 / 收入 / 病人）。</div>';
      return;
    }
    const typeLabel = { numeric: '数字', date: '日期', id: '流水号', text: '文本', empty: '空' };
    let html = '<div style="font-size:19px;color:var(--text-secondary);margin-bottom:8px;">找到 ' + hits.length + ' 个相关结果（按相关度排序）：</div>';
    html += '<table style="width:100%;border-collapse:collapse;">';
    html += '<tr style="text-align:left;"><th style="padding:6px;">相关度</th><th style="padding:6px;">文件</th><th style="padding:6px;">表</th><th style="padding:6px;">列</th><th style="padding:6px;">类型</th><th style="padding:6px;">样例</th><th style="padding:6px;">时间</th><th style="padding:6px;">原因</th></tr>';
    for (const h of hits) {
      const samples = (h.samples || []).slice(0, 3).map(escapeHtml).join('、') || '—';
      const type = typeLabel[h.value_type] || h.value_type || '—';
      html += '<tr style="border-top:1px solid var(--border);">' +
        '<td style="padding:6px;">' + Math.round(h.score) + '</td>' +
        '<td style="padding:6px;word-break:break-all;">' + escapeHtml(h.file) + '</td>' +
        '<td style="padding:6px;">' + escapeHtml(h.sheet) + '</td>' +
        '<td style="padding:6px;font-weight:600;">' + escapeHtml(h.column) + (h.column_index ? '（第' + h.column_index + '列）' : '') + '</td>' +
        '<td style="padding:6px;">' + type + '</td>' +
        '<td style="padding:6px;color:var(--text-secondary);">' + samples + '</td>' +
        '<td style="padding:6px;">' + escapeHtml(h.time_hint || '—') + '</td>' +
        '<td style="padding:6px;color:var(--text-muted);font-size:17px;">' + escapeHtml(h.why) + '</td></tr>';
    }
    html += '</table>';
    kbResults.innerHTML = html;
  } catch (e) {
    kbResults.innerHTML = '<div style="color:#dc2626;font-size:19px;">✕ 搜索失败: ' + escapeHtml(e?.message || e) + '</div>';
  } finally {
    kbQueryBtn.disabled = false;
  }
}
kbQueryBtn.addEventListener('click', kbQuery);
kbQueryInput.addEventListener('keydown', (e) => { if (e.key === 'Enter') kbQuery(); });

// 清空知识库
kbClearBtn.addEventListener('click', async () => {
  if (!confirm('确定清空知识库吗？\n\n这会删除软件学习到的全部结构画像，不影响你的 Excel 文件。')) return;
  try {
    const r = await invoke('kb_clear');
    statusText.textContent = '✓ ' + r;
    kbResults.innerHTML = '';
    kbStatus.innerHTML = '<div style="color:var(--text-muted);font-size:19px;">知识库已清空，可以重新选择目录学习。</div>';
    kbStatus.style.display = 'block';
  } catch (e) {
    statusText.textContent = '✕ 清空失败: ' + (e?.message || e);
  }
});

// ---------- 语义向量索引（V2）：列 → 向量 → 语义搜索 ----------
// 说明：首次使用要下载中文向量模型（bge-small-zh 约 100MB），下载与向量化
//       都在 Rust 后台线程执行，这里只监听进度事件 + 展示状态。

// 监听 Rust 端向量化进度事件（kb-vector-progress：load 加载模型 / embed 生成向量 / done 完成）
async function listenKbVectorProgress() {
  try {
    await listen('kb-vector-progress', (e) => {
      const p = e.payload || {};
      if (!kbVectorProgress) return;
      kbVectorProgress.style.display = 'block';
      kbVectorProgressText.textContent = (p.message || '') + (p.total > 0 && p.done != null ? '（' + p.done + '/' + p.total + '）' : '');
      if (p.phase === 'load') kbVectorProgressBar.style.width = '15%';
      else if (p.phase === 'done') kbVectorProgressBar.style.width = '100%';
      else if (p.total > 0 && p.done != null) kbVectorProgressBar.style.width = Math.round((p.done / p.total) * 100) + '%';
    });
  } catch (_) { /* 非 Tauri 环境忽略 */ }
}

// 生成向量索引：为知识库所有列生成语义向量
async function kbVectorize() {
  if (!kbVectorBtn) return;
  kbVectorBtn.disabled = true;
  kbVectorProgress.style.display = 'block';
  kbVectorProgressBar.style.width = '0%';
  kbVectorProgressText.textContent = '⏳ 正在准备...（首次需要下载模型，请耐心等待）';
  try {
    const stats = await invoke('kb_vectorize', { model: kbModelSelect.value, mirror: kbMirror.value.trim() });
    kbVectorProgressBar.style.width = '100%';
    kbVectorProgressText.textContent = '✓ 向量化完成：' + stats.columns_embedded + ' 列新生成向量（跳过已有 ' + stats.columns_skipped +
      ' 列，共 ' + stats.columns_total + ' 列，维度 ' + stats.dim + '，耗时 ' + (stats.elapsed_ms / 1000).toFixed(1) + ' 秒）';
    await renderKbStatus();
  } catch (e) {
    kbVectorProgressText.textContent = '✕ 向量化失败: ' + (e?.message || e) + '（如下载失败，可填写镜像地址如 https://hf-mirror.com 后重试）';
  } finally {
    kbVectorBtn.disabled = false;
  }
}
if (kbVectorBtn) kbVectorBtn.addEventListener('click', kbVectorize);

// 展示向量状态（已向量化多少列 / 用的模型 / 模型是否加载）
async function renderKbVectorStatus() {
  const el = document.getElementById('kb-vector-status');
  if (!el) return;
  try {
    const vs = await invoke('kb_model_status');
    const modelLabel = vs.model === 'large' ? 'bge-large-zh' : (vs.model === 'small' ? 'bge-small-zh' : (vs.model === 'm3' ? 'BGE-M3' : '尚未向量化'));
    const loaded = vs.model_loaded ? '✓ 模型已加载' : '⏳ 模型未加载（首次语义搜索时自动下载）';
    el.innerHTML = '<div style="font-size:19px;color:var(--text-secondary);margin-top:6px;">⌘ 语义向量：<b style="color:var(--text-primary);">' + vs.vectors + '</b>/' + vs.columns_total +
      ' 列已向量化（模型 ' + modelLabel + (vs.dim ? '，' + vs.dim + ' 维' : '') + '）· ' + loaded + '</div>';
  } catch (e) {
    el.innerHTML = '<div style="font-size:19px;color:#dc2626;margin-top:6px;">✕ 获取向量状态失败: ' + escapeHtml(e?.message || e) + '</div>';
  }
}

// ---------- 交叉重排（V2.1）：向量粗排后再精排，纠正误召回 ----------
// 说明：重排模型是交叉编码器（query+列文本拼接一次前向），比向量余弦更准；
//       首次使用要下载 bge-reranker-base 约 1.1GB，下载在 Rust 后台线程执行。

// 监听 Rust 端重排模型加载进度（kb-rerank-progress：load 加载 / done 完成）
async function listenKbRerankProgress() {
  try {
    await listen('kb-rerank-progress', (e) => {
      const p = e.payload || {};
      if (!kbRerankProgress) return;
      kbRerankProgress.style.display = 'block';
      kbRerankProgressText.textContent = p.message || '';
      if (p.phase === 'load') kbRerankProgressBar.style.width = '15%';
      else if (p.phase === 'done') kbRerankProgressBar.style.width = '100%';
    });
  } catch (_) { /* 非 Tauri 环境忽略 */ }
}

// 重排模型元信息（下拉展示用）：模型名 → 名称 + 体积提示
function rerankModelMeta(model) {
  const map = {
    'base': { label: 'bge-reranker-base（FP32）', size: '约 1.1GB' },
    'v2m3': { label: 'bge-reranker-v2-m3（FP32）', size: '约 2.3GB' },
    'base-int8': { label: 'bge-reranker-base（INT8 量化）', size: '约 279MB' },
    'base-fp16': { label: 'bge-reranker-base（FP16 半精度）', size: '约 531MB' },
    'v2m3-int8': { label: 'bge-reranker-v2-m3（INT8 量化）', size: '约 570MB' },
  };
  return map[model] || { label: 'bge-reranker-base（FP32）', size: '约 1.1GB' };
}

// 加载重排模型（首次需下载约 1.1GB，请耐心等待）
async function kbLoadRerank() {
  if (!kbRerankBtn) return;
  kbRerankBtn.disabled = true;
  kbRerankProgress.style.display = 'block';
  kbRerankProgressBar.style.width = '0%';
  const meta = rerankModelMeta(kbRerankModelSelect.value);
  kbRerankProgressText.textContent = '⏳ 正在准备...（首次需要下载 ' + meta.size + '，请耐心等待）';
  try {
    const st = await invoke('kb_load_rerank', { model: kbRerankModelSelect.value, mirror: kbMirror.value.trim() });
    kbRerankProgressBar.style.width = '100%';
    kbRerankProgressText.textContent = '✓ 重排模型加载完成，搜索时勾选「⟳ 精排」即可使用';
    await renderKbRerankStatus();
  } catch (e) {
    kbRerankProgressText.textContent = '✕ 加载重排模型失败: ' + (e?.message || e) + '（如下载失败，可填写镜像地址如 https://hf-mirror.com 后重试）';
  } finally {
    kbRerankBtn.disabled = false;
  }
}
if (kbRerankBtn) kbRerankBtn.addEventListener('click', kbLoadRerank);

// 展示重排模型状态（是否已加载 / 用哪个模型）
async function renderKbRerankStatus() {
  const el = document.getElementById('kb-rerank-status');
  if (!el) return;
  try {
    const st = await invoke('kb_rerank_status');
    const modelLabel = rerankModelMeta(st.model).label;
    const loaded = st.loaded ? '✓ 已加载' : '⏳ 未加载（可点上方「⟳ 加载重排模型」，或搜索时自动加载）';
    el.innerHTML = '<div style="font-size:19px;color:var(--text-secondary);margin-top:6px;">⟳ 重排模型：' + modelLabel + ' · ' + loaded + '</div>';
  } catch (e) {
    el.innerHTML = '<div style="font-size:19px;color:#dc2626;margin-top:6px;">✕ 获取重排状态失败: ' + escapeHtml(e?.message || e) + '</div>';
  }
}

// 初始化：默认给一个空目录行；监听学习进度
addKbDirInput();
listenKbProgress();
listenKbVectorProgress();
listenKbRerankProgress();
renderKbRerankStatus();

// ---------- 本地智能解读（V3）：知识库召回 + 本地小模型离线生成财务解读 ----------
// 说明：引擎用 llamafile（40MB 自包含），模型用 Qwen2.5-1.5B 量化版（约 1.1GB）；
//       下载与解读都在 Rust 后台线程执行，这里只负责状态展示与按钮交互。
const llmDownloadBtn = document.getElementById('llm-download-btn');
const llmStatusBtn = document.getElementById('llm-status-btn');
const llmMirror = document.getElementById('llm-mirror');
// V4 闭环：导入微调模型 / 恢复默认模型（导入的 GGUF 复制进 llm 目录并切换激活模型）
const llmImportBtn = document.getElementById('llm-import-btn');
const llmResetBtn = document.getElementById('llm-reset-btn');
const llmStatusText = document.getElementById('llm-status-text');
const llmProgress = document.getElementById('llm-progress');
const llmProgressText = document.getElementById('llm-progress-text');
const llmProgressBar = document.getElementById('llm-progress-bar');
const llmQuestion = document.getElementById('llm-question');
const llmInterpretBtn = document.getElementById('llm-interpret-btn');
const llmResult = document.getElementById('llm-result');

// 字节数格式化（下载进度展示用）
function fmtBytes(n) {
  if (!n) return '0 B';
  if (n >= 1 << 30) return (n / (1 << 30)).toFixed(2) + ' GB';
  if (n >= 1 << 20) return (n / (1 << 20)).toFixed(1) + ' MB';
  return Math.round(n / (1 << 10)) + ' KB';
}

// 本地模型状态 → 状态行片段数组（纯函数，便于测试：见 tests/llm-import.test.cjs）
function llmStatusParts(st) {
  const parts = [];
  parts.push(st.engine_downloaded ? '✓ 引擎已下载' : '↓ 引擎未下载');
  if (st.model_downloaded) parts.push('✓ 模型已下载（' + (st.model_file || '') + '，' + fmtBytes(st.model_size) + '）');
  else if (st.model_partial) parts.push('⏳ 模型下载中（' + fmtBytes(st.model_size) + '，约 ' + Math.round(st.model_size / 1117320736 * 100) + '%）');
  else parts.push('↓ 模型未下载');
  if (st.model_is_custom) parts.push(' 当前为导入的微调模型');
  parts.push(st.server_running ? '● 本地服务运行中' : '○ 本地服务未启动（解读时自动启动）');
  return parts;
}

// 刷新状态卡：引擎/模型是否已下载、本地服务是否在跑、是否使用导入的微调模型
async function refreshLlmStatus() {
  if (!llmStatusText) return;
  try {
    const st = await invoke('llm_status');
    const parts = llmStatusParts(st);
    llmStatusText.innerHTML = '<span style="color:var(--text-secondary);">' + parts.join(' · ') + '</span>';
    // 只有使用导入的微调模型时才显示「恢复默认模型」按钮
    if (llmResetBtn) llmResetBtn.style.display = st.model_is_custom ? '' : 'none';
  } catch (e) {
    llmStatusText.innerHTML = '<span style="color:#dc2626;">✕ 检测状态失败: ' + escapeHtml(e?.message || e) + '</span>';
  }
}

// 导入微调模型（V4 闭环）：选 GGUF → 复制进 llm 目录 → 切换激活模型 → 重启服务加载
async function llmImport() {
  if (!llmImportBtn) return;
  const selected = await invoke('plugin:dialog|open', {
    options: {
      multiple: false,
      title: '选择微调好的 GGUF 模型（LLaMA-Factory 导出的 .gguf 文件）',
      filters: [{ name: 'GGUF 模型', extensions: ['gguf'] }],
    },
  }).catch(() => null);
  if (!selected) return; // 用户取消选择
  llmImportBtn.disabled = true;
  if (llmStatusText) llmStatusText.innerHTML = '<span style="color:var(--text-secondary);">⏳ 正在导入并加载模型（复制 + 模型加载约 30~60 秒，请耐心等待）...</span>';
  try {
    const st = await invoke('llm_import_model', { source: String(selected) });
    if (llmStatusText) llmStatusText.innerHTML = '<span style="color:#10b981;">✓ 导入成功：当前使用 ' + escapeHtml(st.model_file || '') + '</span>';
  } catch (e) {
    if (llmStatusText) llmStatusText.innerHTML = '<span style="color:#dc2626;">✕ 导入失败: ' + escapeHtml(e?.message || e) + '</span>';
  } finally {
    llmImportBtn.disabled = false;
    await refreshLlmStatus();
  }
}

// 恢复默认模型：切回下载的 Qwen2.5-1.5B 并重新加载
async function llmReset() {
  if (!llmResetBtn) return;
  llmResetBtn.disabled = true;
  if (llmStatusText) llmStatusText.innerHTML = '<span style="color:var(--text-secondary);">⏳ 正在恢复默认模型并重新加载（约 30 秒）...</span>';
  try {
    const st = await invoke('llm_reset_model');
    if (llmStatusText) llmStatusText.innerHTML = '<span style="color:#10b981;">✓ 已恢复默认模型：' + escapeHtml(st.model_file || '') + '</span>';
  } catch (e) {
    if (llmStatusText) llmStatusText.innerHTML = '<span style="color:#dc2626;">✕ 恢复失败: ' + escapeHtml(e?.message || e) + '</span>';
  } finally {
    llmResetBtn.disabled = false;
    await refreshLlmStatus();
  }
}

// 下载引擎 + 模型（约 1.14GB，支持断点续传与镜像；进度走 llm-progress 事件）
async function llmDownload() {
  if (!llmDownloadBtn) return;
  llmDownloadBtn.disabled = true;
  llmProgress.style.display = 'block';
  llmProgressBar.style.width = '0%';
  llmProgressText.textContent = '⏳ 正在准备下载...';
  try {
    const msg = await invoke('llm_download', { mirror: llmMirror ? llmMirror.value.trim() : '' });
    llmProgressBar.style.width = '100%';
    llmProgressText.textContent = '✓ ' + msg;
    await refreshLlmStatus();
  } catch (e) {
    llmProgressText.textContent = '✕ 下载失败: ' + (e?.message || e) +
      '（可填写镜像 https://hf-mirror.com 或 https://modelscope.cn 后重试；下载支持断点续传，重试会从断点继续）';
  } finally {
    llmDownloadBtn.disabled = false;
  }
}

// 监听 Rust 端下载/解读进度（llm-progress）
async function listenLlmProgress() {
  try {
    await listen('llm-progress', (e) => {
      const p = e.payload || {};
      if (!llmProgress) return;
      llmProgress.style.display = 'block';
      if (p.done != null && p.total > 0 && p.done < p.total) {
        const pct = Math.max(2, Math.round((p.done / p.total) * 100));
        llmProgressBar.style.width = pct + '%';
        llmProgressText.textContent = (p.message || '下载中') + '（' + fmtBytes(p.done) + ' / ' + fmtBytes(p.total) + '，' + pct + '%）';
      } else if (p.message) {
        llmProgressText.textContent = p.message;
      }
    });
  } catch (_) { /* 非 Tauri 环境忽略 */ }
}

// 智能解读：知识库召回 top-6 字段 → 本地小模型生成财务解读
// 多轮追问（V3 7.6）：每个知识库解读区独立维护对话历史（WeakMap 以结果容器为键，
// 多标签页各自有独立面板 DOM，互不串扰）
const llmConversations = new WeakMap();
function getLlmConv() {
  if (!llmResult) return [];
  if (!llmConversations.has(llmResult)) llmConversations.set(llmResult, []);
  return llmConversations.get(llmResult);
}

// 对话历史 → 展示 HTML（纯函数，便于测试：tests/llm-multiturn.test.cjs）
function llmConvHtml(conv) {
  const blocks = [];
  for (const m of conv) {
    if (m && m.role === 'user') {
      blocks.push('<div style="margin-top:8px;"><span style="font-weight:600;color:var(--accent);"> 问：</span><span>' + escapeHtml(m.content || '') + '</span></div>');
    } else if (m && m.role === 'assistant') {
      blocks.push('<div style="margin-top:6px;background:var(--bg-secondary,#f1f5f9);border-radius:6px;padding:8px 10px;white-space:pre-wrap;line-height:1.7;"><span style="font-weight:600;color:#10b981;">✳ 答：</span>' + escapeHtml(m.content || '') + '</div>');
    }
  }
  return blocks.join('\n');
}

// 反馈时取"当前轮之前"的历史（去掉末尾 user/assistant，避免把刚答完的这轮重复带进语料）
function llmConvPrior(conv) {
  return conv.length >= 2 ? conv.slice(0, conv.length - 2) : [];
}

async function llmInterpret() {
  if (!llmQuestion || !llmInterpretBtn) return;
  const q = llmQuestion.value.trim();
  if (!q) {
    llmResult.innerHTML = '<div style="color:var(--text-muted);font-size:19px;">请先输入你想分析的问题，例如：为什么这个月营业额下降了？</div>';
    return;
  }
  const conv = getLlmConv();
  llmInterpretBtn.disabled = true;
  llmProgress.style.display = 'block';
  llmProgressBar.style.width = '0%';
  llmProgressText.textContent = '⏳ 正在启动本地模型并检索知识库（首次约 30~60 秒，请耐心等待）...';
  llmResult.innerHTML = (conv.length ? llmConvHtml(conv) : '') + '<div style="color:var(--text-muted);font-size:19px;margin-top:8px;">✳ 正在分析，请稍候...</div>';
  try {
    // 多轮追问：把历史对话一并交给本地模型（后端只保留最近 3 轮）
    const answer = await invoke('llm_interpret', { question: q, history: conv, limit: 6, semantic: true, rerank: false });
    conv.push({ role: 'user', content: q }, { role: 'assistant', content: answer });
    llmResult.innerHTML = llmConvHtml(conv);
    llmProgressBar.style.width = '100%';
    llmProgressText.textContent = '✓ 解读完成（完全在本机离线完成，未上传任何数据）';
    // V3 7.3：解读成功后显示 👍/👎，收集满意答案进本地语料库（含上一轮对话供 sharegpt 导出）
    showFeedbackBar('kb', q, answer, llmConvPrior(conv));
    await refreshLlmStatus();
  } catch (e) {
    llmResult.innerHTML = (conv.length ? llmConvHtml(conv) : '') + '<div style="color:#dc2626;font-size:19px;margin-top:8px;">✕ 解读失败: ' + escapeHtml(e?.message || e) + '</div>';
  } finally {
    llmInterpretBtn.disabled = false;
  }
}

// 新对话：清空当前知识库对话历史与结果区
function llmNewConversation() {
  if (llmResult) {
    llmConversations.set(llmResult, []);
    llmResult.innerHTML = '<div style="color:var(--text-muted);font-size:19px;">已开始新对话——直接输入新问题开始分析吧</div>';
  }
  const bar = document.getElementById('llm-feedback');
  if (bar) bar.style.display = 'none';
  if (llmQuestion) llmQuestion.value = '';
}

if (llmDownloadBtn) llmDownloadBtn.addEventListener('click', llmDownload);
if (llmStatusBtn) llmStatusBtn.addEventListener('click', refreshLlmStatus);
if (llmImportBtn) llmImportBtn.addEventListener('click', llmImport);
if (llmResetBtn) llmResetBtn.addEventListener('click', llmReset);
if (llmInterpretBtn) llmInterpretBtn.addEventListener('click', llmInterpret);
if (llmQuestion) llmQuestion.addEventListener('keydown', (e) => { if (e.key === 'Enter') llmInterpret(); });
const llmNewBtn = document.getElementById('llm-new-btn');
if (llmNewBtn) llmNewBtn.addEventListener('click', llmNewConversation);

// 初始化：检测本地模型状态 + 监听进度事件
refreshLlmStatus();
listenLlmProgress();

// ============================================================
// 调试钩子（CDP 自动化验证 / 控制台排查用）：
// 把模块内部状态暴露到 window.__FS__，方便脚本读取与断言
// ============================================================
window.__FS__ = {
  get tabs() { return tabs; },
  get activeTabId() { return activeTabId; },
  get currentMode() { return currentMode; },
  get templateView() { return templateView; },
  get templateWizard() { return templateWizard; },
  get templateCurrentFeature() { return templateCurrentFeature; },
  get guide() { return guide; },
  get analyzeGuide() { return analyzeGuide; },
  get kbDirs() { return getKbDirs(); },
  get kbStatusEl() { return kbStatus ? kbStatus.innerHTML : ''; },
  get kbResultsEl() { return kbResults ? kbResults.innerHTML : ''; },
  get kbVectorStatusEl() { const el = document.getElementById('kb-vector-status'); return el ? el.innerHTML : ''; },
  get kbSemanticChecked() { return kbSemantic ? kbSemantic.checked : true; },
  showFeedbackBar,
  sendFeedback,
  exportFeedback,
  refreshFeedbackStats,
  get lastFeedback() { return lastFeedback; },
};
