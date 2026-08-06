// 知识库重排 A/B 验证脚本（Windows + WebView2 远程调试）
// 用法：node scripts/kb-rerank-ab.mjs "医保" [rerank=true/false]
// 作用：连 CDP 调 kb_query（semantic=true, rerank=按参数），打印 top 8 命中的
//       列名/分数/命中原因，便于对比 FP32 与 INT8 量化重排模型的精度差异。
import http from 'node:http';
function getTargets() {
  return new Promise((resolve, reject) => {
    http.get('http://127.0.0.1:9222/json', (res) => {
      let d = '';
      res.on('data', (c) => { d += c; });
      res.on('end', () => { try { resolve(JSON.parse(d)); } catch (e) { reject(e); } });
    }).on('error', reject);
  });
}
async function main() {
  const targets = await getTargets();
  const page = targets.find((t) => t.type === 'page');
  if (!page) { console.error('未找到 page target'); process.exit(1); }
  const ws = new WebSocket(page.webSocketDebuggerUrl);
  let id = 0;
  const pending = new Map();
  ws.onmessage = (ev) => {
    const msg = JSON.parse(ev.data);
    if (msg.id && pending.has(msg.id)) { pending.get(msg.id)(msg); pending.delete(msg.id); }
  };
  await new Promise((res, rej) => { ws.onopen = res; ws.onerror = rej; });
  const send = (method, params) => new Promise((resolve) => {
    const mid = ++id;
    pending.set(mid, resolve);
    ws.send(JSON.stringify({ id: mid, method, params }));
  });
  const query = process.argv[2] || '医保';
  const rerank = process.argv[3] !== 'false';
  const expr = `(async () => {
    const r = await window.__TAURI__.core.invoke('kb_query', { query: ${JSON.stringify(query)}, limit: 10, semantic: true, rerank: ${rerank} });
    return r.slice(0, 8).map(h => ({ column: h.column, sheet: h.sheet, score: Math.round(h.score * 100) / 100, why: h.why }));
  })()`;
  const r = await send('Runtime.evaluate', { expression: expr, awaitPromise: true, returnByValue: true });
  if (r.result && r.result.exceptionDetails) {
    console.error('❌ 表达式异常:', JSON.stringify(r.result.exceptionDetails, null, 2));
  } else {
    console.log('问题: ' + query + '  rerank=' + rerank);
    console.log(JSON.stringify(r.result && r.result.result ? r.result.result.value : r.result, null, 2));
  }
  ws.close();
}
main();
