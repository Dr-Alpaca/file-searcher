// ============================================================
// 多标签页逻辑测试（浏览器风格标签栏）
// 运行方式：node tests/multi-tab.test.cjs
// 说明：从 src/main.js 抽取"多标签页 + 模式切换"代码段，
//       用最小 DOM 桩在 Node 里执行，验证 开/关/聚焦/菜单 行为。
// ============================================================
const fs = require('fs');
const path = require('path');

const srcPath = path.join(__dirname, '..', 'src', 'main.js');
const src = fs.readFileSync(srcPath, 'utf8');
const start = src.indexOf("const sidebarItems = document.querySelectorAll('.sidebar-item');");
const end = src.indexOf('// 智能助手（医院财务）');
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
  documentElement: { setAttribute() {}, getAttribute() { return 'light'; } },
};
const localStorageStub = { getItem() { return null; }, setItem() {} };
// eval 代码段里引用的是 document / localStorage，这里映射到桩
const document = documentStub;
const localStorage = localStorageStub;
const statusText = makeEl('status-text');
const statusStats = makeEl('status-stats');
let currentMode = 'excel';
const guidePanel = makeEl('guide-panel');
const panelExcel = makeEl('search-panel-excel');
const panelText = makeEl('search-panel-text');
const panelAnalyze = makeEl('analyze-panel');
const panelAssistant = makeEl('assistant-panel');
const panelRecommend = makeEl('recommend-panel');
function renderGuide() {}
function updateGuideNav() {}

// 把多标签内部状态显式导出（eval 里的 const/let 不会泄漏到外部作用域）
const evalCode = src.slice(start, end) + '\n;globalThis.__multiTabTest = { get openTabs() { return openTabs; }, get activeTabId() { return activeTabId; }, get tabListEl() { return tabListEl; }, get tabMenuEl() { return tabMenuEl; }, openTab, closeTab, focusTab, renderTabMenu };';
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

console.log('== 多标签页逻辑测试 ==');

// 1. 初始打开引导模式
T.openTab('guide');
check('初始：openTabs=[guide]', T.openTabs, ['guide']);
check('初始：activeTabId=guide', T.activeTabId, 'guide');
check('初始：标签栏渲染 1 个', T.tabListEl.children.length, 1);

// 2. 新开高级模式
T.openTab('advanced');
check('打开后：openTabs=[guide,advanced]', T.openTabs, ['guide', 'advanced']);
check('打开后：activeTabId=advanced', T.activeTabId, 'advanced');
check('打开后：标签栏渲染 2 个', T.tabListEl.children.length, 2);

// 3. 重复打开已开的标签 → 只聚焦不新增
T.openTab('guide');
check('重复打开：仍是 2 个标签', T.openTabs.length, 2);
check('重复打开：activeTabId=guide', T.activeTabId, 'guide');

// 4. 关闭当前激活标签 → 激活相邻标签（左侧 guide）
T.closeTab('guide');
check('关闭后：openTabs=[advanced]', T.openTabs, ['advanced']);
check('关闭后：activeTabId=advanced', T.activeTabId, 'advanced');

// 5. 只剩一个标签时关闭 → 无效（至少保留一个）
T.closeTab('advanced');
check('最后一个标签不可关闭', T.openTabs, ['advanced']);

// 6. 打开全部 6 个页面（此时 advanced 已开，补开其余 5 个）
for (const m of ['analyze', 'assistant', 'recommend', 'text', 'guide']) T.openTab(m);
check('全开：共 6 个标签', T.openTabs.length, 6);
T.renderTabMenu();
check('全开：菜单提示已全部打开', T.tabMenuEl.innerHTML.includes('都已打开'), true);

// 7. 关闭非激活标签（text，当前激活 guide）
T.closeTab('text');
check('关非激活：activeTabId 不变', T.activeTabId, 'guide');
check('关非激活：openTabs 少一个', T.openTabs.length, 5);
T.renderTabMenu();
check('菜单列出未开：文本搜索', T.tabMenuEl.children.some(c => c.innerHTML.includes('文本搜索')), true);

console.log('');
console.log('结果：' + passed + ' 通过，' + failed + ' 失败');
if (failed > 0) {
  console.log('失败用例：' + failures.join(' / '));
  process.exit(1);
}