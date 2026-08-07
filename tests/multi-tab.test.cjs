// ============================================================
// 多标签页逻辑测试（v2.9 多实例版）
// 运行方式：node tests/multi-tab.test.cjs
// 说明：从 src/main.js 抽取"多标签页 + 模式切换"代码段，
//       用最小 DOM 桩在 Node 里执行，验证：
//       开/关/聚焦/新建菜单 + 同模式多开（查询模式 x2）
//       + 标签状态存档/恢复 + 后台结果归属（stashBackgroundResult）
// ============================================================
const fs = require('fs');
const path = require('path');

const srcPath = path.join(__dirname, '..', 'src', 'main.js');
const src = fs.readFileSync(srcPath, 'utf8');
const start = src.indexOf("const sidebarItems = document.querySelectorAll('.sidebar-item');");
const end = src.indexOf('// 智能模式（医院财务）');
if (start < 0 || end < 0 || end <= start) {
  console.error('❌ 无法在 main.js 中找到多标签代码段，请检查代码结构');
  process.exit(1);
}

// ---- 最小 DOM 桩 ----
function makeEl(id) {
  const el = {
    id,
    style: {},
    dataset: {},
    className: '',
    textContent: '',
    value: '',
    children: [],
    appendChild(child) { this.children.push(child); },
    addEventListener() {},
    contains() { return false; },
    remove() {},
    classList: { toggle() {}, add() {}, remove() {}, contains() { return false; } },
    querySelectorAll() { return []; },
  };
  let _html = '';
  Object.defineProperty(el, 'innerHTML', {
    get() { return _html; },
    set(v) { _html = v; if (v === '') el.children = []; },
  });
  return el;
}

const els = {};
const documentStub = {
  getElementById(id) {
    if (!els[id]) els[id] = makeEl(id);
    return els[id];
  },
  querySelectorAll() { return []; },
  addEventListener() {},
  createElement() { return makeEl('created'); },
  createDocumentFragment() { return { children: [], appendChild(c) { this.children.push(c); } }; },
  documentElement: { setAttribute() {}, getAttribute() { return 'light'; } },
};
const localStorageStub = { getItem() { return null; }, setItem() {} };
// eval 代码段里引用的是 document / localStorage，这里映射到桩
const document = documentStub;
const localStorage = localStorageStub;
const statusText = makeEl('status-text');
const statusStats = makeEl('status-stats');
let currentMode = 'guide';
const guidePanel = makeEl('guide-panel');
const panelExcel = makeEl('search-panel-excel');
const panelText = makeEl('search-panel-text');
const panelAnalyze = makeEl('analyze-panel');
const panelAssistant = makeEl('assistant-panel');
const panelRecommend = makeEl('recommend-panel');
const panelCenter = makeEl('center-panel');
const panelTemplate = makeEl('template-panel');
const panelKb = makeEl('kb-panel'); // 知识库面板桩（与主程序 MODE_META 对应）
const panelSettings = makeEl('settings-panel'); // 设置面板桩（入口在侧边栏下方）
// 查询模式全局状态桩（主程序里定义于更后面，这里按测试需要补一个）
const guide = { step: 0, answers: {}, steps: [] };
function renderGuide() {}
function updateGuideNav() {}
// 分析模式（问答式）全局状态桩
const analyzeGuide = { step: 0, answers: {}, steps: [] };
function renderAnalyzeGuide() {}
function updateAnalyzeNav() {}

// 把多标签内部状态显式导出（eval 里的 const/let 不会泄漏到外部作用域）
const evalCode = src.slice(start, end) + '\n;globalThis.__multiTabTest = { get tabs() { return tabs; }, get activeTabId() { return activeTabId; }, get tabListEl() { return tabListEl; }, get tabMenuEl() { return tabMenuEl; }, openTab, createTab, closeTab, focusTab, renderTabMenu, renderTabs, captureTabState, restoreTabState, stashBackgroundResult, tabDisplayName, commitRename, reorderTab, computeTabDragShifts, computeTabDragOrder, serializeTabStateForDetach, removeTabAfterDetach, shouldDetachTab, get renamingTabId() { return renamingTabId; }, set renamingTabId(v) { renamingTabId = v; }, get renamingInput() { return renamingInput; }, set renamingInput(v) { renamingInput = v; } };';
eval(evalCode);

const T = globalThis.__multiTabTest;
if (!T) {
  console.error('❌ 多标签测试句柄未导出，请检查代码结构');
  process.exit(1);
}

let passed = 0;
let failed = 0;
const failures = [];
function check(name, actual, expected) {
  const ok = JSON.stringify(actual) === JSON.stringify(expected);
  if (ok) { passed++; console.log('  ✅ ' + name); }
  else { failed++; failures.push(name); console.log('  ❌ ' + name + ' => 期望 ' + JSON.stringify(expected) + '，实际 ' + JSON.stringify(actual)); }
}

console.log('== 多标签页逻辑测试（多实例版） ==');

// ---- 1. 打开第一个标签（智慧入口：默认模板模式） ----
T.openTab('template');
check('初始：1 个标签', T.tabs.length, 1);
check('初始：标签是模板模式(智慧入口)', T.tabs[0].mode, 'template');
check('初始：activeTabId 指向它', T.activeTabId, T.tabs[0].id);
check('初始：标签栏渲染 1 个', T.tabListEl.children.length, 1);

// ---- 2. 同模式多开：智慧入口(模板) + 新建一个查询标签 ----
T.createTab('guide');
check('新建查询：2 个标签', T.tabs.length, 2);
check('新建查询：模式为 [模板(智慧入口), 查询]', T.tabs.map(t => t.mode), ['template', 'guide']);
check('新建查询：激活新标签', T.activeTabId, T.tabs[1].id);
check('单开查询标签：不带序号（同模式仅 1 个）', T.tabListEl.children.map(c => c.children.find(ch => ch.className === 'tab-label').textContent.includes('(')), [false, false]);

// ---- 3. openTab 对已开模式只聚焦不新建 ----
T.openTab('guide');
check('openTab 已开：仍 2 个标签', T.tabs.length, 2);
check('openTab 已开：聚焦第一个查询标签', T.activeTabId, T.tabs.find(t => t.mode === 'guide').id);

// ---- 4. 新建文本搜索模式 ----
T.createTab('text');
check('新建文本：3 个标签', T.tabs.length, 3);
check('新建文本：激活文本', T.tabs.find(t => t.id === T.activeTabId).mode, 'text');

// ---- 5. 关闭当前激活标签 → 焦点转移 ----
const closedId = T.activeTabId;
T.closeTab(closedId);
check('关闭激活：剩 2 个', T.tabs.length, 2);
check('关闭激活：焦点在相邻标签', T.tabs.some(t => t.id === T.activeTabId), true);
check('关闭激活：已移除', T.tabs.some(t => t.id === closedId), false);

// ---- 6. 关闭非激活标签 → 焦点不变 ----
const nonActiveId = T.tabs.find(t => t.id !== T.activeTabId).id;
const activeBefore = T.activeTabId;
T.closeTab(nonActiveId);
check('关闭非激活：焦点不变', T.activeTabId, activeBefore);
check('关闭非激活：剩 1 个', T.tabs.length, 1);

// ---- 7. 最后一个标签不可关闭 ----
T.closeTab(T.activeTabId);
check('最后一个不可关闭：仍 1 个', T.tabs.length, 1);

// ---- 8. 新建标签菜单（智慧入口：只列 模板模式 + 结果中心；其它模式入口隐藏但功能保留） ----
T.createTab('guide');   // 再开一个查询标签（入口隐藏，不影响打开）
T.renderTabMenu();
check('菜单：只列 模板模式 + 结果中心 2 项', T.tabMenuEl.children.length, 2);
check('菜单：不列查询模式', T.tabMenuEl.children.some(c => c.innerHTML.includes('查询模式')), false);
check('菜单：模板模式无徽标（当前未开）', T.tabMenuEl.children.some(c => c.innerHTML.includes('模板模式') && !c.innerHTML.includes('已开')), true);

// ---- 9. 查询标签状态存档 / 恢复 ----
T.focusTab(T.tabs[0].id);
guide.step = 3;
guide.answers = { searchType: 'single', keyword: '张三' };
T.createTab('text');   // 切走：触发对当前查询标签的存档
check('切走时已存档 step', T.tabs[0].state && T.tabs[0].state.guide.step, 3);
check('切走时已存档 answers', T.tabs[0].state && T.tabs[0].state.guide.answers.keyword, '张三');
T.focusTab(T.tabs[0].id);
check('切回后恢复 step', guide.step, 3);
check('切回后恢复 answers', guide.answers.keyword, '张三');

// ---- 10. 后台结果归属：发起标签不在前台 → 寄放 state.pending，切回时重放 ----
T.createTab('text');          // 第二个文本标签（前台）
const ownerTab = T.tabs.find(t => t.mode === 'text');   // 第一个文本标签（后台发起者）
const frontTab = T.tabs[T.tabs.length - 1];             // 当前前台
const box = document.getElementById('results-list');
box.dataset.opOwner = String(ownerTab.id);
let replayed = false;
const stashed = T.stashBackgroundResult(box, () => { replayed = true; }, ['results-list']);
check('后台完成：返回 true', stashed, true);
check('后台完成：未立即渲染', replayed, false);
check('结果寄存在发起标签 pending', Array.isArray(ownerTab.state.pending) && ownerTab.state.pending.length, 1);
T.focusTab(ownerTab.id);
check('切回后自动重放渲染', replayed, true);
check('重放后 pending 清空', ownerTab.state.pending === null, true);

// ---- 11. 发起标签已关闭 → 结果丢弃，不渲染当前前台 ----
const ghostBox = document.getElementById('results-list');
ghostBox.dataset.opOwner = 'ghost-tab';
let ghostRendered = false;
const ghostRender = () => { ghostRendered = true; };
const stashed2 = T.stashBackgroundResult(ghostBox, ghostRender, ['results-list']);
check('幽灵标签：返回 true（丢弃）', stashed2, true);
check('幽灵标签：不渲染', ghostRendered, false);

// ---- 12. 前台完成：返回 false → 调用方自行渲染（模拟真实调用方逻辑） ----
ghostBox.dataset.opOwner = String(T.activeTabId);
const stashed3 = T.stashBackgroundResult(ghostBox, ghostRender, ['results-list']);
check('前台完成：返回 false', stashed3, false);
if (!stashed3) ghostRender();   // 真实代码里：stash 返回 false 就继续正常渲染
check('前台完成：立即渲染', ghostRendered, true);

// ---- 13. 标签重命名（标题逻辑） ----
// 此时 tabs = [查询, 文本(1), 文本(2)]
const renameTarget = T.tabs.find(t => t.mode === 'text');
check('默认标题带序号：文本搜索 (1)', T.tabDisplayName(renameTarget), '文本搜索 (1)');
T.tabs[0].title = '我的搜索';
T.renderTabs();
check('自定义标题生效', T.tabDisplayName(T.tabs[0]), '我的搜索');
check('标签栏显示自定义标题', T.tabListEl.children[0].children.find(ch => ch.className === 'tab-label').textContent, '我的搜索');
delete T.tabs[0].title;
T.renderTabs();
check('删除标题后恢复默认', T.tabDisplayName(T.tabs[0]), '查询模式 (1)');
check('同模式序号不受自定义标题影响', T.tabDisplayName(T.tabs.find(t => t.mode === 'text')), '文本搜索 (1)');

// ---- 14. 重命名提交 / 取消逻辑 ----
T.renamingTabId = renameTarget.id;
T.renamingInput = { value: '  张三搜索  ' };
T.commitRename();
check('commitRename 写入去空格标题', renameTarget.title, '张三搜索');
T.renamingTabId = renameTarget.id;
T.renamingInput = { value: '   ' };
T.commitRename();
check('空标题恢复默认（删除 title）', renameTarget.title, undefined);
T.renamingTabId = null;
T.renamingInput = null;

// ---- 15. 模板模式：后台创建标签不跳转 ----
const prevActive = T.activeTabId;
const prevCount = T.tabs.length;
const bgTab = T.createTab('template', { background: true });
check('后台创建：返回新标签对象', typeof bgTab, 'object');
check('后台创建：标签数 +1', T.tabs.length, prevCount + 1);
check('后台创建：不跳转（激活标签不变）', T.activeTabId, prevActive);
check('后台创建：新标签模式为模板', bgTab.mode, 'template');
T.closeTab(bgTab.id);

// ---- 16. 标签拖拽排序 ----
const g1 = T.tabs[0];
const g2 = T.tabs.find(t => t.id !== g1.id && t.mode === 'guide');
T.reorderTab(g2.id, g1.id);   // 把 g2 拖到 g1 的位置
check('拖拽排序：g2 移到最前', T.tabs[0].id, g2.id);
check('拖拽排序：g1 顺移到后', T.tabs[1].id, g1.id);
T.reorderTab(g1.id, g2.id);   // 拖回
check('拖拽排序：还原顺序', [T.tabs[0].id, T.tabs[1].id], [g1.id, g2.id]);
T.reorderTab(g1.id, g1.id);   // 拖到自己：无变化
check('拖拽排序：拖到自己不变化', T.tabs[0].id, g1.id);

// ---- 17. 幽灵拖拽：让位位移计算（核心算法，等宽标签） ----
// 等宽 w=100、间距 2，槽位左缘 = 0,102,204,306...
const eqBase = [0, 102, 204, 306];
const eqW = [100, 100, 100, 100];
const GAP = 2;
// 把第 3 个（下标 2）拖到最前（目标 0）：它前面两个标签各右移 102
check('让位位移：往左拖，被拖标签到槽0、右侧让位', T.computeTabDragShifts(eqBase, eqW, 2, 0, GAP), [102, 102, -204, 0]);
// 把第 2 个（下标 1）拖到最后（目标 3）：它后面两个标签各左移 102
check('让位位移：往右拖，被拖标签到槽3', T.computeTabDragShifts(eqBase, eqW, 1, 3, GAP), [0, 204, -102, -102]);
// 拖到自己：全 0
check('让位位移：拖到自己全 0', T.computeTabDragShifts(eqBase, eqW, 1, 1, GAP), [0, 0, 0, 0]);

// ---- 18. 幽灵拖拽：让位位移计算（宽度不同也落位准确） ----
// 宽度 [80, 120, 100, 90]、间距 2：左缘 = 0, 82, 204, 306
const mixBase = [0, 82, 204, 306];
const mixW = [80, 120, 100, 90];
// 把第 4 个（下标 3）拖到第 2 位（目标 1）：
// 被拖标签目标左缘 = L1 = 82 → 位移 82 - 306 = -224；中间两个标签各右移 wd+gap = 92
check('让位位移：宽窄不一，被拖标签落位', T.computeTabDragShifts(mixBase, mixW, 3, 1, GAP), [0, 92, 92, -224]);
// 把第 1 个（下标 0）拖到第 4 位（目标 3）：
// 被拖标签目标左缘 = L3 + w3 - wd = 306 + 90 - 80 = 316 → 位移 316；后面三个各左移 82
check('让位位移：宽窄不一，向右拖', T.computeTabDragShifts(mixBase, mixW, 0, 3, GAP), [316, -82, -82, -82]);
// 落位自洽：任何标签的「当前位置 + 位移」都等于最终布局里的精确左缘
{
  let selfConsistent = true;
  const ids = [11, 22, 33, 44];
  for (let from = 0; from < 4; from++) {
    for (let target = 0; target < 4; target++) {
      const order = T.computeTabDragOrder(ids, from, target);
      const shifts = T.computeTabDragShifts(mixBase, mixW, from, target, GAP);
      // 用位移推出最终左缘：base + shift
      const finalLefts = mixBase.map((b, i) => b + shifts[i]);
      // 用纯 flex 布局推导：按新顺序累加宽度+间距
      const expectLefts = [];
      let x = 0;
      for (const id of order) {
        const idx = ids.indexOf(id);
        expectLefts[idx] = x;
        x += mixW[idx] + GAP;
      }
      for (let i = 0; i < 4; i++) {
        if (Math.abs(finalLefts[i] - expectLefts[i]) > 1e-9) { selfConsistent = false; break; }
      }
    }
  }
  check('让位位移：16 种拖法全部落位自洽', selfConsistent, true);
}

// ---- 19. 拖出判定：鼠标高出标签栏顶部超过阈值 → 进入拖出预备 ----
check('拖出判定：高出 31px 进入预备', T.shouldDetachTab(100, 131, 30), true);
check('拖出判定：恰好 30px 不进入', T.shouldDetachTab(101, 131, 30), false);
check('拖出判定：标签栏内不进入', T.shouldDetachTab(200, 131, 30), false);
check('拖出判定：阈值 0 时贴边即进入', T.shouldDetachTab(130, 131, 0), true);

// ---- 20. 标签状态序列化：跨窗口 JSON 往返（轻量表单迁移，v2.10） ----
// 注：只迁移表单配置，结果（_results / results HTML）刻意不迁，避免大 payload 卡死
{
  const g = T.tabs.find(t => t.mode === 'guide');
  T.focusTab(g.id);
  guide.step = 2;
  guide.answers = { searchType: 'single', keyword: '张三', searchDir: 'D:\\医院', _results: { data: { count_mode: true, counts: [1, 2, 3] } } };
  const ser = T.serializeTabStateForDetach(g);
  const rt = JSON.parse(JSON.stringify(ser));   // 模拟跨窗口传输（经过 JSON 序列化）
  check('序列化：mode 保留', rt.mode, 'guide');
  check('序列化：title 为 null', rt.title, null);
  check('序列化：step 往返', rt.state.guide.step, 2);
  check('序列化：表单 answers 往返', rt.state.guide.answers.keyword, '张三');
  check('序列化：剔除 _results（不随标签迁移）', rt.state.guide.answers._results, undefined);
  check('序列化：无函数残留（pending 被丢弃）', rt.state.pending, undefined);
}
{
  // 非激活标签：用存档状态，只带控件值，不带结果盒子
  const t1 = T.tabs.find(t => t.mode === 'text');
  t1.state = {
    mode: 'text',
    controls: [{ id: 'input-keyword', kind: 'value', value: '李四' }],
    results: {
      'results-list': { frag: { childNodes: [] }, display: 'block' },
      'results-panel-mode': { value: 'excel' },
    },
  };
  const ser2 = JSON.parse(JSON.stringify(T.serializeTabStateForDetach(t1)));
  check('序列化文本：控件往返', ser2.state.controls, [{ id: 'input-keyword', kind: 'value', value: '李四' }]);
  check('序列化文本：不迁移结果盒子', ser2.state.results, undefined);
  check('序列化文本：JSON 往返无节点残留', typeof ser2.state.controls[0], 'object');
}

// ---- 21. 分离后移除标签：焦点转移 / 移空自动补默认标签 ----
{
  const before = T.tabs.length;
  const actId = T.activeTabId;
  T.removeTabAfterDetach(actId);
  check('分离移除：标签数 -1', T.tabs.length, before - 1);
  check('分离移除：焦点在剩余标签', T.tabs.some(t => t.id === T.activeTabId), true);
  check('分离移除：原标签已不在列表', T.tabs.some(t => t.id === actId), false);
}
{
  // 清到只剩一个再移除 → 自动新建默认标签（智慧入口=模板模式）
  while (T.tabs.length > 1) T.removeTabAfterDetach(T.tabs[T.tabs.length - 1].id);
  const onlyId = T.tabs[0].id;
  T.removeTabAfterDetach(onlyId);
  check('分离移除最后一个：自动补默认标签', T.tabs.length, 1);
  check('分离移除最后一个：默认是模板模式(智慧入口)', T.tabs[0].mode, 'template');
}

console.log('');
console.log('结果：' + passed + ' 通过，' + failed + ' 失败');
if (failed > 0) {
  console.log('失败用例：' + failures.join(' / '));
  process.exit(1);
}
