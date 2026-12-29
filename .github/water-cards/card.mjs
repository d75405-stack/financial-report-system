// 停水圖卡（里長 12/29「製作停水用的圖片」）：1080×1350 的 HTML，用瀏覽器截圖成 JPG。
// c = { kind:'停水'|'降壓', state:'live'|'restored', start:'YYYY-MM-DD HH:MM', end, actualEnd?, hours, type, area, reason, office, phone }
const WD = '日一二三四五六';
const esc = (s) => String(s == null ? '' : s).replace(/[&<>"']/g, (ch) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' })[ch]);
const md = (t) => { const d = new Date(t.slice(0, 10) + 'T12:00:00+08:00'); return `${+t.slice(5, 7)}/${+t.slice(8, 10)}（${WD[d.getUTCDay()]}）`; };
const hm = (t) => t.slice(11, 16);

/** 範圍：只留有廍子里（或北屯區）的那一段，「臺中市/北屯區/路名」改成「北屯區：路名」。 */
export function cardArea(area) {
  const a = String(area || '').replace(/[。；;]\s*$/, '');
  if (!a) return '';
  const parts = a.split(/(?=[(（][一二三四五六七八九十]+[)）])/);
  let s = parts.find((x) => /廍子里/.test(x)) || parts.find((x) => /北屯/.test(x)) || a;
  s = s.replace(/臺中市\//g, '').replace(/台中市\//g, '').replace(/([^\s、，,/]{1,3}區)\//g, '$1：').replace(/[。；;]\s*$/, '');
  return s.length > 300 ? s.slice(0, 300) + '…等' : s + (s !== a.replace(/臺中市\//g, '').replace(/([^\s、，,/]{1,3}區)\//g, '$1：') && !/等$/.test(s) ? '…等' : '');
}

const ICON = {
  drop: '<svg viewBox="0 0 24 24"><path d="M12 2.5c-3.8 5-6.5 8.6-6.5 12A6.5 6.5 0 0 0 18.5 14.5c0-3.4-2.7-7-6.5-12z" fill="currentColor"/></svg>',
  plug: '<svg viewBox="0 0 24 24"><path d="M8 3v5M16 3v5M6 8h12v3a6 6 0 0 1-12 0V8zM12 17v4" stroke="currentColor" stroke-width="2.2" fill="none" stroke-linecap="round"/></svg>',
  up: '<svg viewBox="0 0 24 24"><path d="M4 20h16M7 20V10l5-5 5 5v10" stroke="currentColor" stroke-width="2.2" fill="none" stroke-linejoin="round"/></svg>',
  tap: '<svg viewBox="0 0 24 24"><path d="M4 9h9a4 4 0 0 1 4 4v1M4 6v6M17 17c0 1.5-1 3-1 3s-1-1.5-1-3a1 1 0 0 1 2 0z" stroke="currentColor" stroke-width="2.2" fill="none" stroke-linecap="round"/></svg>',
  phone: '<svg viewBox="0 0 24 24"><path d="M6.6 3.5l3 3-1.8 2.3a12 12 0 0 0 7.4 7.4l2.3-1.8 3 3-2.2 2.6C10.4 19.6 4.4 13.6 4 5.7z" fill="currentColor"/></svg>',
};

export function cardHtml(c) {
  const done = c.state === 'restored', low = c.kind === '降壓';
  const title = done ? '已恢復供水' : low ? '水壓降低通知' : '停水通知';
  const chip = done ? '比公告提早恢復' : (c.type === '計畫性' ? (low ? '計畫性降壓' : '計畫性停水') : '臨時查修') + (low ? '・可能間歇性無水' : '');
  const sameDay = c.start.slice(0, 10) === c.end.slice(0, 10);
  const area = cardArea(c.area) || '廍子里在台水公告的範圍內（詳細範圍請看台水停水查詢）';
  const areaSize = area.length <= 70 ? 38 : area.length <= 140 ? 32 : area.length <= 220 ? 28 : 25;
  const when = done
    ? `<div class="big">${md(c.actualEnd)} <b>${hm(c.actualEnd)}</b></div><div class="mid">已恢復供水</div>
       <div class="was">原公告：${md(c.start)} ${hm(c.start)} 起，到 ${sameDay ? '' : md(c.end) + ' '}${hm(c.end)} 止</div>`
    : sameDay
      ? `<div class="big">${md(c.start)}</div><div class="mid"><b>${hm(c.start)}</b> 起 → <b>${hm(c.end)}</b> 止${c.hours ? `<span class="hrs in">共 ${c.hours} 小時</span>` : ''}</div>`
      : `<div class="two"><span>${md(c.start)} <b>${hm(c.start)}</b> 起</span><span>${md(c.end)} <b>${hm(c.end)}</b> 止</span></div>`;
  const hours = !done && !sameDay && c.hours ? `<div class="hrs">共 ${c.hours} 小時</div>` : '';
  const tips = done
    ? [['tap', '剛恢復時水可能比較混濁，先開水龍頭放一下'], ['up', '高樓層、管線末端可能比較晚恢復正常水壓']]
    : [['drop', '提前儲水備用'], ['plug', '停水期間關閉抽水機電源，避免馬達空轉損壞'], ['up', '管線末端、地勢高的地方會比較晚來水']];
  const office = c.phone && c.phone !== '1910' ? `<span>${esc(String(c.office || '').replace(/^台水\s*/, '').replace(/^第.區管理處\s*/, ''))} ${esc(c.phone)}</span>` : '';
  return `<!doctype html><html lang="zh-Hant"><head><meta charset="utf-8"><style>
*{box-sizing:border-box;margin:0;padding:0}
html,body{width:1080px;height:1350px}
body{font-family:"Noto Sans CJK TC","Noto Sans TC","WenQuanYi Zen Hei",sans-serif;color:#0b2545;
  background:${done ? 'linear-gradient(160deg,#0f7b5f 0%,#1fa37a 55%,#7fd6b5 100%)' : 'linear-gradient(160deg,#0a3d7a 0%,#1565c0 55%,#4fa3f0 100%)'};position:relative;overflow:hidden}
.wave{position:absolute;left:0;right:0;bottom:0;height:200px}
.wrap{position:relative;padding:56px 60px 0}
.top{display:flex;align-items:center;justify-content:space-between;color:#fff}
.brand{font-size:30px;font-weight:900;letter-spacing:.06em;background:rgba(255,255,255,.18);border:2px solid rgba(255,255,255,.5);border-radius:999px;padding:8px 22px}
.src{font-size:24px;font-weight:700;opacity:.9}
h1{margin-top:24px;color:#fff;font-size:${done ? 100 : 94}px;font-weight:900;letter-spacing:.04em;line-height:1.1;text-shadow:0 6px 24px rgba(0,0,0,.18)}
.chip{display:inline-block;margin-top:14px;background:${done ? '#fff' : '#ffd43b'};color:#0b2545;font-size:32px;font-weight:900;border-radius:999px;padding:10px 28px}
.card{margin-top:26px;background:#fff;border-radius:36px;padding:32px 42px;box-shadow:0 30px 60px -30px rgba(0,0,0,.45)}
.big{font-size:70px;font-weight:900;line-height:1.15}.big b{color:${done ? '#0f7b5f' : '#1565c0'}}
.mid{margin-top:4px;font-size:44px;font-weight:900}.mid b{color:${done ? '#0f7b5f' : '#1565c0'};font-size:54px}
.two{display:flex;flex-direction:column;gap:4px;font-size:48px;font-weight:900}.two b{color:#1565c0}
.hrs.in{margin:0 0 0 18px;vertical-align:6px}
.hrs{margin-top:10px;display:inline-block;background:#e8f1fd;color:#1565c0;font-size:30px;font-weight:900;border-radius:14px;padding:6px 18px}
.was{margin-top:14px;font-size:28px;font-weight:700;color:#5b6b7f}
.lbl{display:table;margin-top:22px;font-size:28px;font-weight:900;color:#fff;background:${done ? '#0f7b5f' : '#1565c0'};border-radius:12px;padding:4px 16px}
.area{margin-top:10px;font-size:${areaSize}px;font-weight:700;line-height:1.5;display:-webkit-box;-webkit-line-clamp:4;-webkit-box-orient:vertical;overflow:hidden}
.reason{margin-top:12px;font-size:25px;font-weight:700;color:#5b6b7f;line-height:1.45;display:-webkit-box;-webkit-line-clamp:2;-webkit-box-orient:vertical;overflow:hidden}
.tips{margin-top:24px;display:flex;flex-direction:column;gap:10px;color:#fff}
.tip{display:flex;align-items:center;gap:14px;font-size:31px;font-weight:900}
.tip i{flex:0 0 50px;height:50px;border-radius:50%;background:rgba(255,255,255,.22);display:flex;align-items:center;justify-content:center}
.tip svg{width:28px;height:28px;color:#fff}
.foot{position:absolute;left:60px;right:60px;bottom:40px;color:#0b2545}
.tel{display:flex;flex-wrap:wrap;gap:8px 26px;align-items:center;font-size:32px;font-weight:900}
.tel svg{width:32px;height:32px;vertical-align:-6px;margin-right:6px;color:${done ? '#0f7b5f' : '#1565c0'}}
.tel .free{font-size:23px;font-weight:700;opacity:.8}
.url{margin-top:8px;font-size:22px;font-weight:700;opacity:.8}
</style></head><body>
<svg class="wave" viewBox="0 0 1080 200" preserveAspectRatio="none"><path d="M0 40 C 180 0 360 80 540 40 S 900 0 1080 40 V200 H0Z" fill="#fff" opacity=".35"/><path d="M0 62 C 200 30 380 100 560 62 S 920 30 1080 62 V200 H0Z" fill="#fff"/></svg>
<div class="wrap">
  <div class="top"><span class="brand">廍子里大小事</span><span class="src">台水公告・北屯區</span></div>
  <h1>${title}</h1>
  <span class="chip">${esc(chip)}</span>
  <div class="card">
    ${when}${hours}
    <div class="lbl">範圍</div>
    <div class="area">${esc(area)}</div>
    ${c.reason ? `<div class="reason">原因：${esc(String(c.reason).slice(0, 70))}</div>` : ''}
  </div>
  <div class="tips">${tips.map(([ic, t]) => `<div class="tip"><i>${ICON[ic]}</i><span>${esc(t)}</span></div>`).join('')}</div>
</div>
<div class="foot">
  <div class="tel"><span>${ICON.phone}台水客服 1910 <span class="free">（免付費）</span></span>${office}</div>
  <div class="url">資料來源：台灣自來水公司停水查詢・ccs2024taiwan.pages.dev/water</div>
</div>
</body></html>`;
}
