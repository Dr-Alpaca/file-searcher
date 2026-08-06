// CDP 验证助手（Windows + WebView2 远程调试）
// 用法：node scripts/cdp-eval.mjs "JS表达式"
// 前置：以 WEBVIEW2_ADDITIONAL_BROWSER_ARGUMENTS=--remote-debugging-port=9222 启动 tauri dev
// 作用：连到 http://127.0.0.1:9222/json 的第一个 page，执行表达式并打印结果（便于自动化验证 UI）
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
  const expr = process.argv[2] || '1+1';
  const r = await send('Runtime.evaluate', { expression: expr, awaitPromise: true, returnByValue: true });
  if (r.result && r.result.exceptionDetails) {
    console.error('❌ 表达式异常:', JSON.stringify(r.result.exceptionDetails, null, 2));
  } else {
    console.log(JSON.stringify(r.result && r.result.result ? r.result.result.value : r.result, null, 2));
  }
  ws.close();
}
main().catch((e) => { console.error(e); process.exit(1); });
