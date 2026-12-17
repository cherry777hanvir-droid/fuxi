import fs from 'node:fs';

const BASE = 'file:///D:/DevHome/deepseek/%E9%A1%B9%E7%9B%AE1/%E6%9C%9F%E6%9C%AB%E4%BD%9C%E6%88%98%E5%AE%A4/index.html';
const OUT = 'D:/DevHome/deepseek/项目1/期末作战室/screenshots';

const list = await (await fetch('http://127.0.0.1:9222/json/list')).json();
const page = list.find(x => x.type === 'page' && x.url.includes('index.html'));
if (!page) { console.error('no page'); process.exit(1); }
const ws = new WebSocket(page.webSocketDebuggerUrl);
await new Promise((res, rej) => { ws.onopen = res; ws.onerror = rej; });
let id = 0;
function send(method, params = {}) {
  return new Promise((resolve) => {
    const my = ++id;
    const handler = (ev) => {
      const msg = JSON.parse(ev.data);
      if (msg.id === my) { ws.removeEventListener('message', handler); resolve(msg); }
    };
    ws.addEventListener('message', handler);
    ws.send(JSON.stringify({ id: my, method, params }));
  });
}
const sleep = (ms) => new Promise(r => setTimeout(r, ms));
await send('Page.enable');
await send('Runtime.enable');

async function setViewport(width, height, mobile = true) {
  await send('Emulation.setDeviceMetricsOverride', { width, height, deviceScaleFactor: 2, mobile });
}

let scriptId = null;
async function fixedClock(iso) {
  if (scriptId) { await send('Page.removeScriptToEvaluateOnNewDocument', { identifier: scriptId }); scriptId = null; }
  if (!iso) return;
  const res = await send('Page.addScriptToEvaluateOnNewDocument', {
    source: `(() => {
      const RealDate = Date;
      const fixed = new RealDate(${JSON.stringify(iso)}).getTime();
      class MockDate extends RealDate {
        constructor(...args) { if (args.length === 0) super(fixed); else super(...args); }
        static now() { return fixed; }
      }
      window.Date = MockDate;
    })();`
  });
  scriptId = res.result?.identifier || null;
}

async function load(date, hash = '#today', fixed = null, preview = false) {
  await fixedClock(preview ? null : fixed);
  const url = `${BASE}?date=${date}${hash}`;
  await send('Page.navigate', { url });
  await sleep(900);
  await send('Runtime.evaluate', { expression: 'localStorage.clear()' });
  await send('Page.reload');
  await sleep(1000);
}

async function evalJs(expression) {
  await send('Runtime.evaluate', { expression, awaitPromise: true, returnByValue: true });
  await sleep(400);
}

async function shot(name, full = false) {
  let data;
  if (!full) {
    const res = await send('Page.captureScreenshot', { format: 'png', fromSurface: true });
    data = res.result.data;
  } else {
    // 整页截图时固定底栏会出现在页面中段，先隐藏；吸顶栏留在顶部即可。
    await send('Runtime.evaluate', { expression: `(() => { const t = document.querySelector('.tabbar'); if (t) t.style.display = 'none'; })()` });
    await sleep(250);
    const m = await send('Page.getLayoutMetrics');
    const size = m.result.cssContentSize || m.result.contentSize;
    const width = Math.ceil(size.width);
    const height = Math.ceil(size.height);
    const res = await send('Page.captureScreenshot', {
      format: 'png',
      fromSurface: true,
      captureBeyondViewport: true,
      clip: { x: 0, y: 0, width, height, scale: 1 },
    });
    data = res.result.data;
  }
  fs.writeFileSync(`${OUT}/${name}`, Buffer.from(data, 'base64'));
  console.log('wrote', name);
}

// mobile 390x844
const mobileShots = [
  ['today-mobile.png', '2026-12-18', '#today', '2026-12-18T10:00:00+08:00', false],
  ['today-mobile-prep-1217.png', '2026-12-17', '#today', '2026-12-17T21:45:00+08:00', false],
  ['today-mobile-pe-1219.png', '2026-12-19', '#today', '2026-12-19T10:00:00+08:00', false],
  ['today-mobile-pe-1220.png', '2026-12-20', '#today', '2026-12-20T10:00:00+08:00', false],
  ['today-mobile-exam-1227.png', '2026-12-27', '#today', '2026-12-27T10:00:00+08:00', false],
  ['today-mobile-double-0112.png', '2027-01-12', '#today', '2027-01-12T10:00:00+08:00', false],
  ['today-mobile-last-0113.png', '2027-01-13', '#today', '2027-01-13T10:00:00+08:00', false],
  ['today-mobile-0105.png', '2027-01-05', '#today', '2027-01-05T10:00:00+08:00', false],
  ['today-mobile-0107.png', '2027-01-07', '#today', '2027-01-07T10:00:00+08:00', false],
  ['today-mobile-preview-1227.png', '2026-12-27', '#today', null, true],
];
await setViewport(390, 844, true);
for (const [name, date, hash, fixed, preview] of mobileShots) {
  await load(date, hash, fixed, preview);
  await shot(name, false);
}

// plan B expanded
await load('2026-12-18', '#today', '2026-12-18T10:00:00+08:00');
await evalJs(`(() => { const d = document.querySelector('details.planb-card'); if (d) { d.open = true; d.scrollIntoView({block: 'start'}); } window.scrollBy(0, -8); })()`);
await shot('today-mobile-planb.png', false);

// fallback marked
await load('2026-12-18', '#today', '2026-12-18T10:00:00+08:00');
await evalJs(`(() => { document.querySelector('.fallback-head')?.click(); })()`);
await evalJs(`(() => { document.querySelector('[data-action="toggle-fallback-mark"]')?.click(); document.querySelector('.fallback-head')?.scrollIntoView({block:'center'}); })()`);
await shot('today-mobile-fallback.png', false);

// done full
await load('2026-12-18', '#today', '2026-12-18T10:00:00+08:00');
await send('Runtime.evaluate', { expression: `(async () => { for (let i = 0; i < 3; i++) { const el = document.querySelectorAll('.task-check')[i]; if (el && !el.checked) el.click(); await new Promise(r => setTimeout(r, 400)); } window.scrollTo(0,0); })()`, awaitPromise: true });
await sleep(500);
await shot('today-mobile-done-full.png', true);

// desktop 1440x900
await setViewport(1440, 900, false);
await load('2026-12-18', '#today', '2026-12-18T10:00:00+08:00');
await shot('today-desktop.png', false);
await shot('today-desktop-full.png', true);

// full table
await setViewport(390, 844, true);
await load('2026-12-18', '#all', '2026-12-18T10:00:00+08:00');
await shot('fulltable-mobile.png', false);
await shot('fulltable-mobile-full.png', true);

await setViewport(1440, 900, false);
await load('2026-12-18', '#all', '2026-12-18T10:00:00+08:00');
await shot('fulltable-desktop.png', false);
await shot('fulltable-desktop-full.png', true);

// method
await setViewport(390, 844, true);
await load('2026-12-18', '#method', '2026-12-18T10:00:00+08:00');
await shot('method-mobile.png', false);
await shot('method-mobile-full.png', true);
await evalJs(`(() => { const d = document.querySelector('details.planb-card'); if (d) { d.open = true; d.scrollIntoView({block:'start'}); } window.scrollBy(0, -8); })()`);
await shot('method-planb-mobile.png', false);

await setViewport(1440, 900, false);
await load('2026-12-18', '#method', '2026-12-18T10:00:00+08:00');
await shot('method-desktop.png', false);

// exam
await setViewport(390, 844, true);
await load('2026-12-18', '#exam', '2026-12-18T10:00:00+08:00');
await shot('exam-mobile.png', false);
await shot('exam-mobile-full.png', true);

await setViewport(1440, 900, false);
await load('2026-12-18', '#exam', '2026-12-18T10:00:00+08:00');
await shot('exam-desktop.png', false);

if (scriptId) await send('Page.removeScriptToEvaluateOnNewDocument', { identifier: scriptId });
ws.close();
