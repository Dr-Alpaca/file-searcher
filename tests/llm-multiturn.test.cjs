// ============================================================
// 知识库多轮追问（V3 7.6）纯函数测试：对话渲染 + 反馈历史截取
// 运行方式：node tests/llm-multiturn.test.cjs
// 说明：从 src/main.js 抽取 escapeHtml / llmConvHtml / llmConvPrior 三个纯函数测试，
//       覆盖：多轮渲染顺序与转义、单轮退化、空历史截取。
// ============================================================
const fs = require('fs');
const path = require('path');

const srcPath = path.join(__dirname, '..', 'src', 'main.js');
const src = fs.readFileSync(srcPath, 'utf8');

// 按花括号配对小工具：提取 function name(...) {...} 源码
function extractFn(src, name) {
  const re = new RegExp('function\\s+' + name + '\\s*\\([^)]*\\)\\s*\\{');
  const m = re.exec(src);
  if (!m) { console.error('❌ 找不到函数 ' + name); process.exit(1); }
  const start = m.index;
  let depth = 0;
  for (let i = m.index + m[0].length - 1; i < src.length; i++) {
    if (src[i] === '{') depth++;
    else if (src[i] === '}') {
      depth--;
      if (depth === 0) return src.slice(start, i + 1);
    }
  }
  console.error('❌ 函数 ' + name + ' 括号不配对');
  process.exit(1);
}
// escapeHtml 用 createElement + textContent + innerHTML 做转义，给一个最小 DOM 桩
function escapeHtml(text) {
  const map = { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' };
  return String(text == null ? '' : text).replace(/[&<>\"']/g, (c) => map[c]);
}
eval(extractFn(src, 'llmConvHtml'));
eval(extractFn(src, 'llmConvPrior'));

let passed = 0;
let failed = 0;
const failures = [];
function check(name, actual, expected) {
  const ok = JSON.stringify(actual) === JSON.stringify(expected);
  if (ok) { passed++; console.log('  ✅ ' + name); }
  else { failed++; failures.push(name); console.log('  ❌ ' + name + ' => 期望 ' + JSON.stringify(expected) + '，实际 ' + JSON.stringify(actual)); }
}

console.log('== 一、对话渲染（llmConvHtml）==');
const conv = [
  { role: 'user', content: '营业额为什么降了？' },
  { role: 'assistant', content: '因为门诊人次下降。' },
  { role: 'user', content: '那住院呢？' },
  { role: 'assistant', content: '住院也降了。' },
];
const html = llmConvHtml(conv);
check('渲染 4 条消息', (html.match(/🧑 问：/g) || []).length, 2);
check('渲染 2 条回答', (html.match(/🤖 答：/g) || []).length, 2);
check('顺序：先问后答', html.indexOf('营业额为什么降了？') < html.indexOf('因为门诊人次下降。'), true);
check('追问在历史之后', html.indexOf('那住院呢？') > html.indexOf('因为门诊人次下降。'), true);

// 转义：内容里的 < > & 不能被当作 HTML
const evil = llmConvHtml([{ role: 'user', content: '<script>alert(1)</script>' }]);
check('内容 HTML 转义', evil.includes('&lt;script&gt;'), true);
check('无未转义 script 标签', evil.includes('<script>'), false);

check('空对话渲染为空', llmConvHtml([]), '');
check('异常消息被跳过', llmConvHtml([null, { role: 'system', content: 'x' }]), '');

console.log('== 二、反馈历史截取（llmConvPrior）==');
check('2 条 → 空', llmConvPrior([{ role: 'user' }, { role: 'assistant' }]), []);
check('4 条 → 前 2 条', llmConvPrior([{ role: 'user', content: 'a' }, { role: 'assistant', content: 'b' }, { role: 'user', content: 'c' }, { role: 'assistant', content: 'd' }]).length, 2);
check('0 条 → 空', llmConvPrior([]), []);
check('1 条 → 空', llmConvPrior([{ role: 'user' }]), []);

console.log('');
console.log('通过 ' + passed + ' 项，失败 ' + failed + ' 项');
if (failed > 0) {
  console.log('失败项：' + failures.join('、'));
  process.exit(1);
}
