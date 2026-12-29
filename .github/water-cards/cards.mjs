// 停水圖卡產生器（GitHub Actions 每 10 分鐘跑一次，見 .github/workflows/water-cards.yml）
//   node cards.mjs plan   <CARDS_DIR>   讀台水停水查詢（公開資料），找出範圍蓋到廍子里的；還沒做圖的寫到 plan.json
//   node cards.mjs render <CARDS_DIR>   用瀏覽器把 plan.json 裡的圖卡截成 JPG，更新 manifest.json
// 取樣點、通知單備註直接讀 LINE 小幫手的 Code.gs（BUZI_WATER_PTS、WATER_NOTES），比對方式跟小幫手一樣。
// 檔名（小幫手用同樣規則找圖）：
//   還沒結束的  <案件編號>-<開始YYYYMMDDHHMM>-<結束YYYYMMDDHHMM>.jpg
//   提早恢復的  <案件編號>-done-<實際恢復YYYYMMDDHHMM>.jpg（12 小時內、比公告結束早 15 分鐘以上）
import fs from 'node:fs';
import path from 'node:path';
import crypto from 'node:crypto';
import { cardHtml } from './card.mjs';

const [mode, dir = 'cards'] = process.argv.slice(2);
const ROOT = path.resolve(path.dirname(new URL(import.meta.url).pathname), '../..');
const API = 'https://web.water.gov.tw/wateroffapi';
const MAN = path.join(dir, 'manifest.json'), PLAN = path.join(dir, '..', 'water-plan.json');
// 停水結束後台水開放資料會拿掉那筆的文字：進行中先記下範圍、原因、電話（cases.json），做「已恢復」圖卡時用
const MEM = path.join(dir, 'cases.json');

function fromCode() {
  const code = fs.readFileSync(path.join(ROOT, 'line-bot/apps-script/Code.gs'), 'utf8');
  const pts = new Function('return ' + code.match(/const BUZI_WATER_PTS = (\[[\s\S]*?\n\]);/)[1])();
  const notes = new Function('return ' + code.match(/const WATER_NOTES = (\{[\s\S]*?\n\});/)[1])();
  return { pts, notes };
}
const merc = (lat, lon) => [lon * 20037508.34 / 180, Math.log(Math.tan((90 + lat) * Math.PI / 360)) * 6378137];
function inRing(x, y, ring) {
  let c = false;
  for (let i = 0, j = ring.length - 1; i < ring.length; j = i++) {
    const [xi, yi] = ring[i], [xj, yj] = ring[j];
    if ((yi > y) !== (yj > y) && x < (xj - xi) * (y - yi) / (yj - yi) + xi) c = !c;
  }
  return c;
}
function hits(g, pts) {
  if (!g || !Array.isArray(g.coordinates)) return false;
  const polys = g.type === 'MultiPolygon' ? g.coordinates : g.type === 'Polygon' ? [g.coordinates] : [];
  return polys.some((poly) => {
    const o = poly && poly[0];
    if (!Array.isArray(o) || o.length < 3) return false;
    let x0 = Infinity, x1 = -Infinity, y0 = Infinity, y1 = -Infinity;
    o.forEach((p) => { x0 = Math.min(x0, p[0]); x1 = Math.max(x1, p[0]); y0 = Math.min(y0, p[1]); y1 = Math.max(y1, p[1]); });
    return pts.some((p) => p[0] >= x0 && p[0] <= x1 && p[1] >= y0 && p[1] <= y1 && inRing(p[0], p[1], o) && !poly.slice(1).some((h) => inRing(p[0], p[1], h)));
  });
}
const twDate = (iso) => new Date(Date.parse(String(iso).replace(/([+-]\d\d)(\d\d)$/, '$1:$2')) + 8 * 3600e3).toISOString().slice(0, 10);
const twMin = (iso) => new Date(Date.parse(String(iso).replace(/([+-]\d\d)(\d\d)$/, '$1:$2')) + 8 * 3600e3).toISOString().slice(0, 16).replace('T', ' ');
function caseTime(dateIso, hms) {
  const m = String(hms || '').match(/^(\d{1,2}):(\d{2})/);
  if (!dateIso || !m) return null;
  const t = twDate(dateIso) + ' ' + m[1].padStart(2, '0') + ':' + m[2];
  return { t, ms: Date.parse(t.replace(' ', 'T') + ':00+08:00') };
}
const compact = (t) => t.replace(/\D/g, '');
const clean = (v) => { const x = String(v == null ? '' : v).replace(/^\[|\]$/g, '').trim(); return x === 'null' ? '' : x; };

async function getJson(u) {
  const r = await fetch(u, { headers: { 'User-Agent': 'Mozilla/5.0 (buzi-water-cards)' } });
  if (!r.ok) throw new Error(u + ' HTTP ' + r.status);
  return JSON.parse((await r.text()).replace(/^\uFEFF/, ''));
}

async function plan() {
  const { pts: raw, notes } = fromCode();
  const pts = raw.map(([a, b]) => merc(a, b));
  const [all, open] = await Promise.all([getJson(API + '/f/case/summary'), getJson(API + '/openData/export/json').catch(() => [])]);
  const byNo = {};
  (Array.isArray(open) ? open : []).forEach((o) => { if (o && o['案件編號']) byNo[String(o['案件編號'])] = o; });
  const now = Date.now(), cards = [];
  const mem = fs.existsSync(MEM) ? JSON.parse(fs.readFileSync(MEM, 'utf8')) : {};
  const memBefore = JSON.stringify(mem);
  for (const c of all) {
    if (!c || !c.no) continue;
    const s = caseTime(c.startDate, c.startTime), e = caseTime(c.endDate, c.endTime);
    if (!s || !e) continue;
    const off = hits(c.waterOffArea, pts), low = !off && hits(c.pressureDownArea, pts);
    if (!off && !low) continue;
    const kind = off ? '停水' : '降壓', o = byNo[String(c.no)] || {}, n = notes[String(c.no)] || {};
    let phone = clean(o['連絡電話']) || n.phone || '';
    if (/^\d{7,8}$/.test(phone)) phone = '04-' + phone;
    const base = {
      no: String(c.no), kind, start: s.t, end: e.t, hours: Math.round((e.ms - s.ms) / 36e5),
      type: clean(o['案件類型']) || ({ 1: '非計畫性', 2: '計畫性', 3: '災害' })[c.type] || '',
      area: clean(kind === '降壓' ? o['降壓地區'] : o['停水地區']) || n.area || '',
      reason: clean(kind === '降壓' ? o['降壓原因'] : o['停水原因']) || n.reason || '',
      office: [clean(o['區處']), clean(o['場所'])].filter(Boolean).join(' ') || n.office || '', phone,
    };
    const keep = ['type', 'area', 'reason', 'office', 'phone'];
    if (base.area || base.reason) mem[base.no] = Object.assign({ end: e.t }, ...keep.map((k) => ({ [k]: base[k] })));
    else if (mem[base.no]) keep.forEach((k) => { if (!base[k]) base[k] = mem[base.no][k] || ''; });
    if (c.actualEndTime) {
      const a = Date.parse(String(c.actualEndTime).replace(/([+-]\d\d)(\d\d)$/, '$1:$2'));
      if (now - a < 12 * 36e5 && a < e.ms - 15 * 6e4) {
        const actualEnd = twMin(c.actualEndTime);
        cards.push(Object.assign({}, base, { state: 'restored', actualEnd, file: `${base.no}-done-${compact(actualEnd)}.jpg` }));
      }
    } else if (e.ms >= now) {
      cards.push(Object.assign({}, base, { state: 'live', file: `${base.no}-${compact(s.t)}-${compact(e.t)}.jpg` }));
    }
  }
  const man = fs.existsSync(MAN) ? JSON.parse(fs.readFileSync(MAN, 'utf8')) : {};
  const todo = cards.map((c) => Object.assign(c, { hash: crypto.createHash('sha1').update(JSON.stringify(c)).digest('hex').slice(0, 12) }))
    .filter((c) => man[c.file] !== c.hash);
  fs.writeFileSync(PLAN, JSON.stringify(todo, null, 1));
  // 結束超過 30 天的記錄拿掉；有變才寫（沒變就不會多一筆 commit）
  for (const k of Object.keys(mem)) if (Date.parse(String(mem[k].end).replace(' ', 'T') + ':00+08:00') < now - 30 * 864e5) delete mem[k];
  if (JSON.stringify(mem) !== memBefore) fs.writeFileSync(MEM, JSON.stringify(mem, null, 1));
  console.log(`cases ${cards.length}, to render ${todo.length}`, todo.map((c) => c.file).join(' '));
  if (process.env.GITHUB_OUTPUT) fs.appendFileSync(process.env.GITHUB_OUTPUT, `need=${todo.length ? 'true' : 'false'}\n`);
}

async function render() {
  const todo = JSON.parse(fs.readFileSync(PLAN, 'utf8'));
  if (!todo.length) return;
  const { chromium } = await import('playwright');
  const b = await chromium.launch();
  const p = await b.newPage({ viewport: { width: 1080, height: 1350 }, deviceScaleFactor: 1 });
  const man = fs.existsSync(MAN) ? JSON.parse(fs.readFileSync(MAN, 'utf8')) : {};
  for (const c of todo) {
    await p.setContent(cardHtml(c), { waitUntil: 'load' });
    await p.screenshot({ path: path.join(dir, c.file), type: 'jpeg', quality: 88 });
    man[c.file] = c.hash;
    console.log('rendered', c.file);
  }
  await b.close();
  // 結束超過 14 天的圖拿掉
  const old = Date.now() - 14 * 864e5;
  for (const f of Object.keys(man)) {
    const m = f.match(/-(\d{12})\.jpg$/);
    if (m && Date.parse(`${m[1].slice(0, 4)}-${m[1].slice(4, 6)}-${m[1].slice(6, 8)}T${m[1].slice(8, 10)}:${m[1].slice(10, 12)}:00+08:00`) < old) {
      try { fs.unlinkSync(path.join(dir, f)); } catch {}
      delete man[f];
    }
  }
  fs.writeFileSync(MAN, JSON.stringify(man, null, 1));
}

if (mode === 'plan') await plan();
else if (mode === 'render') await render();
else { console.error('用法：node cards.mjs plan|render <cards 資料夾>'); process.exit(1); }
