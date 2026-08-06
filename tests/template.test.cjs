// ============================================================
// 模板模式解析测试（阶段D）
// 运行方式：node tests/template.test.cjs
// 说明：从 src/main.js 抽取模板解析代码段，用最小 DOM 桩执行，
//       验证「目标/数据/比较…」描述能正确解析成后台执行所需的字段。
// ============================================================
const fs = require('fs');
const path = require('path');

const srcPath = path.join(__dirname, '..', 'src', 'main.js');
const src = fs.readFileSync(srcPath, 'utf8');
const start = src.indexOf('// 模板模式（阶段D）');
const end = src.indexOf('// ============================================================\n// 第五部分：文本搜索（原有功能）');
if (start < 0 || end < 0 || end <= start) {
  console.error('❌ 无法在 main.js 中找到模板代码段，请检查代码结构');
  process.exit(1);
}

function makeEl(id) {
  return {
    id, style: {}, dataset: {}, className: '', textContent: '', value: '',
    children: [], innerHTML: '', scrollTop: 0,
    appendChild(c) { this.children.push(c); },
    addEventListener() {}, contains() { return false; }, remove() {},
    querySelectorAll() { return []; },
    classList: { toggle() {}, add() {}, remove() {}, contains() { return false; } },
    focus() {}, setSelectionRange() {},
  };
}
const els = {};
const document = {
  getElementById(id) { if (!els[id]) els[id] = makeEl(id); return els[id]; },
  querySelectorAll() { return []; },
  addEventListener() {}, createElement() { return makeEl('c'); },
  createDocumentFragment() { return { children: [], appendChild(c) { this.children.push(c); } }; },
  documentElement: { setAttribute() {}, getAttribute() { return 'light'; } },
};
const localStorage = { getItem() { return null; }, setItem() {} };
const statusText = makeEl('status-text');
function escapeHtml(text) { return String(text).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;'); }

const evalCode = src.slice(start, end) + '\n;globalThis.__tplTest = { parseTemplateText, detectTemplateGoal, extractTemplatePathAndDepth, splitTemplateCompare, splitTemplateFilter, renderTemplateCards, TEMPLATE_FEATURES, openTemplateFeature, backTemplateFeatureList, renderTemplateFeatureList, get templateDrafts() { return templateDrafts; }, get templateCurrentFeature() { return templateCurrentFeature; } };';
eval(evalCode);
const T = globalThis.__tplTest;
if (!T) { console.error('❌ 模板测试句柄未导出'); process.exit(1); }

let passed = 0;
let failed = 0;
function check(name, actual, expected) {
  const ok = JSON.stringify(actual) === JSON.stringify(expected);
  if (ok) { passed++; console.log('  ✅ ' + name); }
  else { failed++; console.log('  ❌ ' + name + ' => 期望 ' + JSON.stringify(expected) + '，实际 ' + JSON.stringify(actual)); }
}

console.log('== 模板模式解析测试（阶段D） ==');

// ---- 1. 用户示例：相关性分析 ----
const p1 = T.parseTemplateText('目标：📈 相关性分析\n数据：D:\\正式1\\2026\\2026年患者检查汇总.xlsx（深度 不限）\n比较：病种 ↔ 医保');
check('示例：识别为 相关性分析(corr)', p1.goal, 'corr');
check('示例：模式为 analyze', p1.mode, 'analyze');
check('示例：数据路径', p1.answers.searchDir, 'D:\\正式1\\2026\\2026年患者检查汇总.xlsx');
check('示例：深度 不限 → 0', p1.answers.searchDepth, 0);
check('示例：比较拆出两列', [p1.answers.corrA, p1.answers.corrB], ['病种', '医保']);
check('示例：无错误', p1.error, '');
check('示例：展示板 3 张卡片', p1.cards.length, 3);
check('示例：卡片键', p1.cards.map(c => c.key), ['目标', '数据', '比较']);
check('示例：卡片偏移 end>start', p1.cards.every(c => c.end > c.start), true);

// ---- 2. 分类统计 ----
const p2 = T.parseTemplateText('目标：🧮 快速分类统计\n数据：D:\\医院数据\\2026年\n筛选：医生=张三\n分类字段：病人类别\n求和字段：金额,押金');
check('分类统计：goal', p2.goal, 'category');
check('分类统计：筛选拆解', [p2.answers.filterField, p2.answers.filterValue], ['医生', '张三']);
check('分类统计：分类字段', p2.answers.categoryField, '病人类别');
check('分类统计：求和字段', p2.answers.sumFields, '金额,押金');
check('分类统计：深度缺省为 null', p2.answers.searchDepth, null);

// ---- 3. 找相关字段 / 趋势 / 建议 ----
const p3 = T.parseTemplateText('目标：🎯 找相关字段\n数据：D:\\x（深度 2）\n目标列：营业额');
check('找相关字段：goal', p3.goal, 'corrTarget');
check('找相关字段：目标列', p3.answers.corrTarget, '营业额');
check('找相关字段：深度 2', p3.answers.searchDepth, 2);

const p4 = T.parseTemplateText('目标：📊 趋势分析\n数据：D:\\x\n数值列：金额');
check('趋势分析：goal', p4.goal, 'trend');
check('趋势分析：数值列', p4.answers.trendField, '金额');

const p5 = T.parseTemplateText('目标：💡 建议模式\n数据：D:\\x\n指标：营业额');
check('建议模式：mode', p5.mode, 'recommend');
check('建议模式：指标', p5.answers.target, '营业额');

// ---- 4. 查询类 ----
const p6 = T.parseTemplateText('目标：✅ 判断是否出现\n数据：D:\\x\n关键字：张三；李四');
check('判断：goal', p6.goal, 'presence');
check('判断：关键字', p6.answers.keywords, '张三；李四');

const p7 = T.parseTemplateText('目标：🔢 统计出现次数\n数据：D:\\x\n关键字：张三');
check('次数：goal', p7.goal, 'count');

const p8 = T.parseTemplateText('目标：📊 聚合统计\n数据：D:\\x\n关键字：内科\n求和字段：金额');
check('聚合：goal', p8.goal, 'aggregate');
check('聚合：求和字段', p8.answers.sumFields, '金额');

const p9 = T.parseTemplateText('目标：📄 文本搜索\n数据：D:\\x\n关键字：报告');
check('文本搜索：mode', p9.mode, 'text');

// ---- 5. 校验与兜底 ----
const p10 = T.parseTemplateText('目标：📈 相关性分析\n比较：A ↔ B');
check('缺数据 → 报错', p10.error.includes('缺少「数据」'), true);

const p11 = T.parseTemplateText('目标：📈 相关性分析\n数据：D:\\x');
check('缺比较 → 报错', p11.error.includes('缺少「比较」'), true);

const p12 = T.parseTemplateText('目标：今天天气怎么样\n数据：D:\\x');
check('无法识别目标 → 报错', p12.error.includes('无法识别目标'), true);
check('无法识别目标 → goal 为 null', p12.goal, null);

const p13 = T.parseTemplateText('');
check('空文本 → 缺少目标', p13.error.includes('缺少「目标」'), true);

// ---- 6. 深度行单独写 ----
const p14 = T.parseTemplateText('目标：📈 相关性分析\n数据：D:\\x\n深度：不限\n比较：A 和 B');
check('单独深度行：不限 → 0', p14.answers.searchDepth, 0);
check('「A 和 B」拆两列', [p14.answers.corrA, p14.answers.corrB], ['A', 'B']);

// ---- 7. 功能模板列表（每个功能一个窗口） ----
check('功能列表：10 个功能', T.TEMPLATE_FEATURES.length, 10);
check('功能列表：每个都有骨架', T.TEMPLATE_FEATURES.every(f => f.skeleton && f.skeleton.includes('目标：')), true);
check('功能列表：每个都有示例', T.TEMPLATE_FEATURES.every(f => f.example), true);
check('功能列表：id 唯一', new Set(T.TEMPLATE_FEATURES.map(f => f.id)).size, T.TEMPLATE_FEATURES.length);

// ---- 8. 进入功能 → 编辑 → 返回（草稿保留） ----
T.openTemplateFeature('corr');
check('进入功能：当前功能为 corr', T.templateCurrentFeature, 'corr');
check('进入功能：编辑器文本为骨架', document.getElementById('tpl-input').value.includes('目标：📈 相关性分析'), true);
// 用户修改
document.getElementById('tpl-input').value = '目标：📈 相关性分析\n数据：D:\\x\n比较：A ↔ B';
T.backTemplateFeatureList();
check('返回列表：当前功能清空', T.templateCurrentFeature, null);
check('返回列表：草稿已保存', T.templateDrafts['corr'].includes('D:\\x'), true);
T.openTemplateFeature('corr');
check('再次进入：草稿恢复', document.getElementById('tpl-input').value.includes('D:\\x'), true);
T.openTemplateFeature('category');
check('切换功能：不串草稿', document.getElementById('tpl-input').value.includes('分类字段：'), true);
check('切换功能：骨架含分类字段行', document.getElementById('tpl-input').value.includes('分类字段：'), true);

console.log('\n结果：' + passed + ' 通过，' + failed + ' 失败');
process.exit(failed > 0 ? 1 : 0);
