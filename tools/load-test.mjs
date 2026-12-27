// 壓力測試：依序用不同人數同時開啟網頁，列出回應時間與失敗率。只送 GET，不寫入資料。
// 用法：node tools/load-test.mjs --url <Web App /exec 網址> [--levels 10,100,1000]
import { parseArgs } from 'node:util';

const { values } = parseArgs({
  options: {
    url: { type: 'string' },
    levels: { type: 'string', default: '10,100,1000' },
    timeout: { type: 'string', default: '60' },
  },
});
const levels = values.levels.split(',').map(Number);
if (!values.url || levels.some((n) => !Number.isInteger(n) || n < 1)) {
  console.error('用法：node tools/load-test.mjs --url <網址> [--levels 10,100,1000] [--timeout 60]');
  process.exit(1);
}

async function visit() {
  const start = performance.now();
  let result;
  try {
    const res = await fetch(values.url, { signal: AbortSignal.timeout(values.timeout * 1000) });
    await res.arrayBuffer();
    result = res.ok ? 'ok' : `HTTP ${res.status}`;
  } catch (err) {
    result = err.name === 'TimeoutError' ? 'timeout' : (err.cause?.code ?? err.name);
  }
  return { ms: performance.now() - start, result };
}

for (const users of levels) {
  const visits = await Promise.all(Array.from({ length: users }, visit));
  const times = visits.map((v) => v.ms).sort((a, b) => a - b);
  const at = (p) => Math.round(times[Math.ceil(times.length * p) - 1]);
  const failed = visits.filter((v) => v.result !== 'ok');
  const reasons = Object.entries(Object.groupBy(failed, (v) => v.result)).map(([k, v]) => `${k}×${v.length}`).join(', ');
  const rate = failed.length / users;
  console.log(`${users} 人同時：中位數 ${at(0.5)}ms，95% 在 ${at(0.95)}ms 內，最慢 ${at(1)}ms，失敗 ${(rate * 100).toFixed(1)}%${reasons ? `（${reasons}）` : ''}`);
  if (rate > 0.2) {
    console.log('失敗率超過 20%，停止測試。');
    break;
  }
}
