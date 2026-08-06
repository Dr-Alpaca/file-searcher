// ============================================================
// 智能助手意图识别测试（无框架，纯 Node 运行）
// 运行方式：node tests/assistant-intents.test.js
// 说明：从 src/main.js 中抽取"纯函数"部分（不含 DOM 绑定）进行测试，
//       覆盖：意图识别 / 字段抽取 / 步骤生成。
// ============================================================
const fs = require('fs');
const path = require('path');

const srcPath = path.join(__dirname, '..', 'src', 'main.js');
const src = fs.readFileSync(srcPath, 'utf8');
const start = src.indexOf('function assistantExtractPath');
const end = src.indexOf('function renderAssistantExamples');
if (start < 0 || end < 0) {
  console.error('❌ 无法在 main.js 中找到助手代码标记，请检查代码结构');
  process.exit(1);
}
// 注意：不用 'use strict'，保证 eval 中的函数声明能被外部调用
eval(src.slice(start, end));

let passed = 0;
let failed = 0;
const failures = [];

function check(name, actual, expected) {
  const ok = JSON.stringify(actual) === JSON.stringify(expected);
  if (ok) {
    passed++;
    console.log('  ✅ ' + name);
  } else {
    failed++;
    failures.push(name);
    console.log('  ❌ ' + name + ' => 期望 ' + JSON.stringify(expected) + '，实际 ' + JSON.stringify(actual));
  }
}

function checkIntent(q, expectedId) {
  const r = matchAssistant(q);
  const got = r.rule ? r.rule.id : 'NO_MATCH';
  check('意图[' + q + ']', got, expectedId);
}

console.log('== 一、意图识别（21 例）==');
checkIntent('统计张三医生的病人分为几类，每类多少', 'category_stats');
checkIntent('统计每个科室的病人数量', 'category_stats');
checkIntent('病人有哪些类别', 'category_stats');
checkIntent('看看哪些人在名单里出现过', 'presence');
checkIntent('张三在不在这些Excel里', 'presence');
checkIntent('搜索住院号12345的记录', 'search_detail');
checkIntent('查一下李四的所有记录', 'search_detail');
checkIntent('统计住院号12345出现多少次', 'count');
checkIntent('这个名单里每个人出现几回', 'count');
checkIntent('统计2026年每个月的收入合计', 'aggregate');
checkIntent('费用总额是多少', 'aggregate');
checkIntent('对比 D:\\数据\\2025年 和 D:\\数据\\2026年 两个文件夹，字段哪里对不上', 'compare_dirs');
checkIntent('核对一下两边数据有什么不一样', 'compare_dirs');
checkIntent('营业额下降，和哪些字段最相关', 'correlation');
checkIntent('什么因素影响收入', 'correlation');
checkIntent('把搜索结果导出成 Excel', 'export');
checkIntent('清空一下索引，太卡了', 'index');
checkIntent('怎么提升营业额', 'recommend');
checkIntent('营业额下降怎么办，给点建议', 'recommend');
checkIntent('如何提高门诊收入', 'recommend');
checkIntent('今天天气怎么样', 'NO_MATCH');

console.log('== 二、字段抽取（8 例）==');
check('筛选：张三医生的病人', assistantExtractFilter('统计张三医生的病人分为几类'), { field: '医生', value: '张三' });
check('筛选：医生：王五', assistantExtractFilter('医生：王五的病人'), { field: '医生', value: '王五' });
check('筛选：每个科室不误判', assistantExtractFilter('统计每个科室的病人数量'), null);
check('分类：科室', assistantExtractCategory('统计每个科室的病人数量'), '科室');
check('分类：默认病人类别', assistantExtractCategory('统计一下有多少种病人'), '病人类别');
check('关键字：搜索住院号', assistantExtractKeyword('搜索住院号12345的记录'), '住院号12345');
check('路径：D盘目录', assistantExtractPath('对比 D:\\数据\\2025年 和 B 文件夹'), 'D:\\数据\\2025年');
check('金额字段：营业额', assistantExtractNumericField('营业额下降了', 'money'), '营业额');

console.log('== 三、步骤生成（抽查 4 例）==');
const r1 = matchAssistant('统计张三医生的病人分为几类，每类多少');
const s1 = r1.rule.build('统计张三医生的病人分为几类，每类多少');
check('分类步骤数（应为6步）', s1.length, 6);
check('分类步骤含筛选张三', s1.some(s => s.text.includes('张三')), true);
check('分类步骤含分类字段', s1.some(s => s.text.includes('分类字段填')), true);

const r2 = matchAssistant('营业额下降，和哪些字段最相关');
const s2 = r2.rule.build('营业额下降，和哪些字段最相关');
check('相关步骤含目标列', s2.some(s => s.text.includes('营业额')), true);
check('相关步骤含找相关字段', s2.some(s => s.action && s.action.click === 'btn-ana-corr-target'), true);

const r3 = matchAssistant('对比 D:\\数据\\2025年 和 D:\\数据\\2026年 两个文件夹，字段哪里对不上');
const s3 = r3.rule.build('对比 D:\\数据\\2025年 和 D:\\数据\\2026年 两个文件夹，字段哪里对不上');
check('对比步骤含A目录', s3.some(s => s.text.includes('2025年')), true);
check('对比步骤含B目录', s3.some(s => s.text.includes('2026年')), true);

const r4 = matchAssistant('怎么提升营业额');
const s4 = r4.rule.build('怎么提升营业额');
check('建议步骤数（应为4步）', s4.length, 4);
check('建议步骤切到建议模式', s4.some(s => s.text.includes('建议模式')), true);
check('建议步骤填目标指标', s4.some(s => s.text.includes('营业额')), true);
check('建议步骤点生成建议', s4.some(s => s.text.includes('生成建议')), true);

console.log('');
console.log('结果：' + passed + ' 通过，' + failed + ' 失败');
if (failed > 0) {
  console.log('失败用例：');
  for (const f of failures) console.log('  - ' + f);
  process.exit(1);
}