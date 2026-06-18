# -*- coding: utf-8 -*-
"""📸 生成煊煊成长日记静态网页"""
import json, openpyxl
from pathlib import Path

SRC = '/Volumes/USB/Doreen.xlsx'
OUT = Path(__file__).parent / 'index.html'

# ===== 读取 Excel =====
wb = openpyxl.load_workbook(SRC)
def parse(ws):
    headers = [c.value for c in next(ws.iter_rows(min_row=1, max_row=1))]
    rows = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        d = {}
        for i, h in enumerate(headers):
            v = row[i]
            if v is not None:
                d[h] = str(v).strip()
        if d.get('时间'):
            rows.append(d)
    return rows
all_rows = parse(wb['0-1岁']) + parse(wb['1-2岁'])

# ===== 构建数据 =====
timeline = []
for m in all_rows:
    t = m['时间'].split('/')
    if len(t) < 2: continue
    y, mo = int(t[0]), int(t[1])
    timeline.append({
        'y': y, 'm': mo,
        'age': m.get('年龄',''), 'summary': m.get('事件纪要',''),
        'likes': m.get('喜欢的东西',''),
        'motor': m.get('运动与大动作',''), 'lang': m.get('语言与认知',''),
        'social': m.get('社交与模仿',''), 'life': m.get('生活与自理',''),
        'world': m.get('看世界',''),
    })

# ===== 扫描照片 =====
photos = {}
pd = Path(__file__).parent / 'photos'
if pd.exists():
    for yd in sorted(pd.iterdir()):
        if not yd.is_dir() or not yd.name.isdigit(): continue
        for md in sorted(yd.iterdir()):
            if not md.is_dir() or not md.name.isdigit(): continue
            fs = sorted([f.name for f in md.iterdir() if f.suffix.lower() in ('.jpg','.jpeg','.png','.gif','.webp','.heic','.heif')])
            if fs:
                photos[f"{yd.name}-{md.name}"] = fs

data_json = json.dumps(timeline, ensure_ascii=False)
photos_json = json.dumps(photos, ensure_ascii=False)

# ===== 生成 HTML =====
HTML_TMPL = r'''<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width,initial-scale=1.0">
<title>✨ 煊煊 Doreen · 成长日记</title>
<style>
*{margin:0;padding:0;box-sizing:border-box}
body{font-family:-apple-system,"PingFang SC","Noto Sans SC",sans-serif;background:#faf5f0;color:#3d2c2e}
.hero{background:linear-gradient(135deg,#fce4ec,#f3e5f5 50%,#e8eaf6);padding:60px 20px 44px;text-align:center;position:relative;overflow:hidden}
.hero .d{position:absolute;font-size:36px;opacity:.2;animation:f 6s ease-in-out infinite;pointer-events:none}
.hero .d1{top:12px;left:6%}.hero .d2{bottom:10px;right:6%;animation-delay:2s}
@keyframes f{0%,100%{transform:translateY(0)rotate(0)}50%{transform:translateY(-8px)rotate(6deg)}}
.hero h1{font-size:38px;color:#4a2c3e}
.hero h1 .en{font-size:18px;font-weight:400;color:#7e5a72;display:block;margin-top:3px}
.hero .sub{margin-top:10px;font-size:15px;color:#8d6e63;letter-spacing:2px}
.hero .birth{margin-top:8px;font-size:13px;color:#ab47bc}
.stats{display:flex;justify-content:center;gap:32px;padding:14px 20px;background:#fff8f0;border-bottom:1px solid #f0e0d6;flex-wrap:wrap}
.stats .n{text-align:center}.stats .n .v{font-size:22px;font-weight:700;color:#ab47bc}.stats .n .l{font-size:12px;color:#a1887f;margin-top:1px}
.nav{display:flex;background:#fff;border-bottom:2px solid #f0e0d6;position:sticky;top:0;z-index:100}
.nav a{flex:1;text-align:center;padding:13px 8px;text-decoration:none;font-size:14px;font-weight:600;color:#bcaaa4;border-bottom:3px solid transparent;transition:.2s}
.nav a.a{color:#ab47bc;border-bottom-color:#ab47bc}
.s{max-width:920px;margin:0 auto;padding:36px 20px 60px}
.s .yl{font-size:26px;font-weight:700;color:#5d4037;margin-bottom:4px}
.s .yd{font-size:13px;color:#bcaaa4;margin-bottom:24px}
.e{background:#fff;border-radius:16px;padding:26px 22px;margin-bottom:22px;box-shadow:0 2px 10px rgba(0,0,0,.04);border:1px solid #f0e0d6}
.eh{display:flex;align-items:center;gap:10px;margin-bottom:14px;flex-wrap:wrap}
.eh .ej{font-size:28px}.eh .ym{font-size:20px;font-weight:700;color:#5d4037}
.eh .ab{font-size:12px;background:#f3e5f5;color:#7b1fa2;padding:2px 10px;border-radius:10px;font-weight:500}
.lb{background:#fff8e1;border-radius:10px;padding:12px 14px;margin-bottom:12px;border:1px solid #ffe082}
.lb .l{font-size:12px;font-weight:600;color:#f57f17;margin-bottom:4px}.lb .c{font-size:14px;line-height:1.7;color:#4a4a4a;white-space:pre-wrap}
.ds{margin-bottom:12px}.ds:last-child{margin-bottom:0}
.ds .l{font-size:12px;font-weight:600;color:#ab47bc;display:inline-block;padding:2px 9px;background:#f3e5f5;border-radius:6px;margin-bottom:5px}
.ds .c{font-size:14px;line-height:1.8;color:#4a4a4a;white-space:pre-wrap}
.ds .c li{padding:1px 0 1px 18px;position:relative;list-style:none}
.ds .c li::before{content:"•";position:absolute;left:2px;color:#ce93d8}
.ws{margin-top:12px;padding:10px 14px;background:#e8f5e9;border-radius:10px;border:1px solid #c8e6c9}
.ws .l{font-size:12px;font-weight:600;color:#2e7d32;margin-bottom:3px}
.ws .c{font-size:14px;line-height:1.7;color:#4a4a4a;white-space:pre-wrap}
.ep{display:grid;grid-template-columns:repeat(auto-fill,minmax(150px,1fr));gap:8px;margin-top:12px}
.ep img{width:100%;aspect-ratio:1;object-fit:cover;border-radius:8px;cursor:pointer;transition:transform .15s;background:#f5ebe5}
.ep img:active{transform:scale(.97)}
.lb2{display:none;position:fixed;inset:0;z-index:1000;background:rgba(0,0,0,.9);justify-content:center;align-items:center;padding:16px}
.lb2.a{display:flex}.lb2 img{max-width:95%;max-height:85vh;border-radius:6px;object-fit:contain}
.lb2 .x{position:absolute;top:14px;right:18px;font-size:34px;color:#fff;opacity:.7;cursor:pointer;background:none;border:none}
footer{text-align:center;padding:28px 20px;color:#bcaaa4;font-size:12px;border-top:1px solid #f0e0d6}
@media(max-width:600px){.hero h1{font-size:28px}.hero{padding:40px 14px 28px}
.e{padding:18px 14px}.eh .ym{font-size:17px}.ep{grid-template-columns:repeat(auto-fill,minmax(110px,1fr))}
.stats{gap:16px}.stats .n .v{font-size:18px}.s{padding:20px 12px 40px}}
</style>
</head>
<body>
<div class="hero">
<span class="d d1">👶</span><span class="d d2">🌸</span>
<h1>✨ 煊煊 Doreen<br><span class="en">💖 成长日记</span></h1>
<div class="sub">用文字和镜头，记录你成长的每一天</div>
<div class="birth">🎂 2024年8月 · 来到这个世界</div>
</div>
<div class="stats" id="stats"></div>
<div class="nav" id="nav"></div>
<div id="content"></div>
<footer>✨ 煊煊 Doreen · 成长日记 · 💕 爸爸妈妈永远爱你</footer>
<div class="lb2" id="lb"><button class="x" id="lbX">&times;</button><img id="lbI" src="" alt=""></div>
<script>
const D = {{DATA_JSON}};
const P = {{PHOTOS_JSON}};
const ME = {1:'🎄',2:'🏮',3:'🌸',4:'🌷',5:'🌺',6:'🌻',7:'🌊',8:'🍑',9:'🌕',10:'🎃',11:'🍂',12:'⛄'};
const YD = {2024:'从出生的那一刻起，世界因你而不同 💕',2025:'从爬行到走路，从咿呀学语到叫出第一声爸爸妈妈',2026:'越来越活泼，越来越有自己的小个性 🌟'};

function r() {
  const c = document.getElementById('content');
  const ys = {};
  D.forEach(d => { if(!ys[d.y]) ys[d.y]=[]; ys[d.y].push(d); });
  const sy = Object.keys(ys).sort((a,b)=>b-a);
  // Stats
  document.getElementById('stats').innerHTML = sy.map(y => `<div class="n"><div class="v">${ys[y].length}</div><div class="l">${y}年 ${ys[y].length}条记录</div></div>`).join('') +
    `<div class="n"><div class="v">${D.length}</div><div class="l">📅 总记录</div></div>` +
    `<div class="n"><div class="v">${sy.length}</div><div class="l">🎂 记录年份</div></div>`;
  // Nav
  document.getElementById('nav').innerHTML = sy.map(y => `<a href="#y${y}">${y==2024?'0岁 · ':y==2025?'1岁 · ':'2岁 · '}${y}</a>`).join('');
  // Content
  let h = '';
  sy.forEach(y => {
    const ms = ys[y].sort((a,b)=>a.m-b.m);
    h += `<div class="s" id="y${y}"><div class="yl">🌟 ${y}年</div><div class="yd">${YD[y]||''}</div>`;
    ms.forEach(d => h += e(d));
    h += '</div>';
  });
  c.innerHTML = h;
  // Nav highlight
  document.querySelectorAll('.nav a').forEach(a => {
    a.addEventListener('click', function(){ document.querySelectorAll('.nav a').forEach(x=>x.classList.remove('a')); this.classList.add('a'); });
  });
  document.querySelectorAll('.s').forEach(s => {
    const ob = new IntersectionObserver(es => { es.forEach(e => { if(e.isIntersecting){ document.querySelectorAll('.nav a').forEach(x=>x.classList.remove('a')); document.querySelector(`.nav a[href="#${s.id}"]`)?.classList.add('a'); } }); }, {threshold:.3});
    ob.observe(s);
  });
  // Lightbox
  document.querySelectorAll('.ep img').forEach(el => { el.onclick = () => { document.getElementById('lbI').src=el.src; document.getElementById('lb').classList.add('a'); document.body.style.overflow='hidden'; }; });
  document.getElementById('lbX').onclick = () => { document.getElementById('lb').classList.remove('a'); document.body.style.overflow=''; };
  document.getElementById('lb').onclick = e => { if(e.target===e.currentTarget){ document.getElementById('lb').classList.remove('a'); document.body.style.overflow=''; } };
}

function e(d) {
  const em = ME[d.m]||'📅';
  let h = `<div class="e"><div class="eh"><span class="ej">${em}</span><span class="ym">${d.y}年${d.m}月</span>`;
  if(d.age) h += `<span class="ab">${d.age}</span>`;
  h += '</div>';
  if(d.likes) h += `<div class="lb"><div class="l">💝 这个月喜欢</div><div class="c">${fc(d.likes)}</div></div>`;
  if(d.summary) h += `<div class="ds"><div class="l">📝 成长记录</div><div class="c">${fc(d.summary)}</div></div>`;
  if(d.motor) h += `<div class="ds"><div class="l">🏃 运动与大动作</div><div class="c">${fc(d.motor)}</div></div>`;
  if(d.lang) h += `<div class="ds"><div class="l">🗣️ 语言与认知</div><div class="c">${fc(d.lang)}</div></div>`;
  if(d.social) h += `<div class="ds"><div class="l">👋 社交与模仿</div><div class="c">${fc(d.social)}</div></div>`;
  if(d.life) h += `<div class="ds"><div class="l">💪 生活与自理</div><div class="c">${fc(d.life)}</div></div>`;
  if(d.world) h += `<div class="ws"><div class="l">🌍 看世界</div><div class="c">${fc(d.world)}</div></div>`;
  const pk = d.y+'-'+d.m;
  const ps = P[pk]||[];
  if(ps.length){
    h += '<div class="ep">';
    ps.forEach(p => { h += `<img src="photos/${pk}/${p}" alt="" loading="lazy">`; });
    h += '</div>';
  }
  h += '</div>';
  return h;
}

function fc(t){
  if(!t)return '';
  const ls = t.split('\n').filter(l=>l.trim());
  let html='', inUl=false;
  ls.forEach(l => {
    const s=l.trim();
    if(!s)return;
    if(/^\d+[、.．]/.test(s)||/^[（(]\d+[)）]/.test(s)){
      html += `<li>${s}</li>`; inUl=true;
    } else {
      if(inUl){ html = '</ul>'+html; inUl=false; }
      html += `<p>${s}</p>`;
    }
  });
  return html;
}
document.addEventListener('DOMContentLoaded',r);
</script>
</body>
</html>'''

# 替换占位符
html = HTML_TMPL.replace('{{DATA_JSON}}', data_json).replace('{{PHOTOS_JSON}}', photos_json)

OUT.write_text(html, encoding='utf-8')
print(f"✅ 网页已生成: {OUT}")
print(f"📊 共 {len(timeline)} 个月份的日记记录")
print(f"📸 {sum(len(v) for v in photos.values())} 张照片已关联")
