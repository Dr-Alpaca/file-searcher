// ============================================================
// 本地小模型「导入微调模型」状态行测试（V4 闭环，纯 Node 运行）
// 运行方式：node tests/llm-import.test.cjs
// 说明：从 src/main.js 抽取 llmStatusParts（状态行纯函数）与 fmtBytes 进行测试，
//       覆盖：默认模型 / 导入的微调模型 / 下载中 / 未下载 四种状态行。
// ============================================================
const fs = require('fs');
const path = require('path');

const srcPath = path.join(__dirname, '..', 'src', 'main.js');
const src = fs.readFileSync(srcPath, 'utf8');
const start = src.indexOf('function fmtBytes');
const end = src.indexOf('async function llmDownload');
if (start < 0 || end < 0) {
  console.error('❌ 无法在 main.js 中找到 llmStatusParts/fmtBytes 标记，请检查代码结构');
  process.exit(1);
}
eval(src.slice(start, end));

let passed = 0;
let failed = 0;
const failures = [];

function check(name, actual, expected) {
  const ok = JSON.stringify(actual) === JSON.stringify(expected);
  if (ok) { passed++; console.log('  ✅ ' + name); }
  else { failed++; failures.push(name); console.log('  ❌ ' + name + ' => 期望 ' + JSON.stringify(expected) + '，实际 ' + JSON.stringify(actual)); }
}

console.log('== 一、状态行片段（llmStatusParts）==');

// 1. 默认模型：引擎/模型就绪 + 服务运行中，不显示"微调模型"
const stDefault = {
  engine_downloaded: true, model_downloaded: true, model_partial: false,
  model_file: 'qwen2.5-1.5b-instruct-q4_k_m.gguf', model_size: 1117320736,
  model_is_custom: false, server_running: true,
};
const p1 = llmStatusParts(stDefault).join(' · ');
check('默认模型含引擎已下载', p1.includes('✅ 引擎已下载'), true);
check('默认模型含模型已下载+文件名', p1.includes('qwen2.5-1.5b-instruct-q4_k_m.gguf'), true);
check('默认模型不含微调模型标记', p1.includes('🧪 当前为导入的微调模型'), false);
check('默认模型含服务运行中', p1.includes('🟢 本地服务运行中'), true);

// 2. 导入的微调模型：显示文件名 + 微调模型标记
const stCustom = {
  engine_downloaded: true, model_downloaded: true, model_partial: false,
  model_file: 'finetuned-20260807-120000.gguf', model_size: 900000000,
  model_is_custom: true, server_running: false,
};
const p2 = llmStatusParts(stCustom).join(' · ');
check('微调模型含导入文件名', p2.includes('finetuned-20260807-120000.gguf'), true);
check('微调模型显示微调标记', p2.includes('🧪 当前为导入的微调模型'), true);
check('微调模型含服务未启动提示', p2.includes('⚪ 本地服务未启动'), true);

// 3. 下载中（默认模型半截）：显示下载百分比
const stPartial = {
  engine_downloaded: true, model_downloaded: false, model_partial: true,
  model_file: 'qwen2.5-1.5b-instruct-q4_k_m.gguf', model_size: 558660368,
  model_is_custom: false, server_running: false,
};
const p3 = llmStatusParts(stPartial).join(' · ');
check('下载中显示百分比', p3.includes('模型下载中'), true);

// 4. 未下载：引擎/模型都没有
const stNone = {
  engine_downloaded: false, model_downloaded: false, model_partial: false,
  model_file: null, model_size: 0, model_is_custom: false, server_running: false,
};
const p4 = llmStatusParts(stNone).join(' · ');
check('未下载显示引擎未下载', p4.includes('⬇ 引擎未下载'), true);
check('未下载显示模型未下载', p4.includes('⬇ 模型未下载'), true);

console.log('');
console.log('通过 ' + passed + ' 项，失败 ' + failed + ' 项');
if (failed > 0) {
  console.log('失败项：' + failures.join('、'));
  process.exit(1);
}
