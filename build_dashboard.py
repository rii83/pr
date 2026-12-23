"""يقرأ ملف الطلبة ويولّد dashboard.html
التشغيل:  pip install pandas openpyxl
          python build_dashboard.py
"""
import json
from pathlib import Path
import pandas as pd

HERE = Path(__file__).parent
SOURCE = Path("/Users/dana/Downloads/بيانات_الطلبة_المستجدين.xlsx")
OUTPUT = HERE / "dashboard.html"
COLUMNS = ["اسم الطالب/الطالبة", "الرقم الجامعي", "الكلية", "هل استلم البطاقة الجامعية؟"]

TEMPLATE = r"""<!doctype html><html lang="ar" dir="rtl"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1,viewport-fit=cover">
<title>تقرير الطلبة المستجدين</title>
<meta name="claude:search" content="لوحة معلومات عربية للطلبة المستجدين واستلام البطاقة الجامعية. تعرض المؤشرات ورسوماً حسب الكلية وجدولاً قابلاً للبحث والتصدير، بتصميم زجاجي دافئ.">
<link href="https://fonts.googleapis.com/css2?family=IBM+Plex+Sans+Arabic:wght@400;500;700&display=swap" rel="stylesheet">
<style>
:root{color-scheme:light;--ink:#171311;--mut:#5f544d;--glass:rgba(255,250,246,.42);--line:rgba(255,255,255,.65);--a:#e8533b;--b1:#cbb8aa;--b2:#8d7363;--b3:#e6ddd5;box-sizing:border-box;padding-top:env(safe-area-inset-top,0px);padding-bottom:env(safe-area-inset-bottom,0px)}
@media(prefers-color-scheme:dark){:root:not([data-theme=light]){color-scheme:dark;--ink:#f6efe9;--mut:#c5b7ad;--glass:rgba(50,38,31,.5);--line:rgba(255,255,255,.14);--b1:#2e241e;--b2:#4d3b30;--b3:#1d1714}}
:root[data-theme=dark]{color-scheme:dark;--ink:#f6efe9;--mut:#c5b7ad;--glass:rgba(50,38,31,.5);--line:rgba(255,255,255,.14);--b1:#2e241e;--b2:#4d3b30;--b3:#1d1714}
*{box-sizing:border-box;margin:0}html{scroll-behavior:smooth;scroll-padding-top:env(safe-area-inset-top,0px)}
body{font-family:'IBM Plex Sans Arabic',Tahoma,sans-serif;color:var(--ink);background:radial-gradient(40% 35% at 45% 30%,var(--b2),transparent),radial-gradient(50% 50% at 90% 80%,var(--b3),transparent),var(--b1) fixed;padding:20px 84px 90px 20px;min-height:100%}
main{max-width:1150px;margin:auto;display:grid;gap:14px}
.g{background:var(--glass);border:1px solid var(--line);border-radius:18px;backdrop-filter:blur(22px);-webkit-backdrop-filter:blur(22px);padding:18px;min-width:0}
header{display:flex;flex-wrap:wrap;gap:12px;align-items:end;justify-content:space-between}h1{font-size:2rem}h2{font-size:1rem;margin-bottom:8px}small,.m{color:var(--mut)}
button,input{font:inherit;color:inherit}button{border:0;background:none;cursor:pointer;border-radius:99px;padding:6px 16px}
.seg{display:inline-flex;background:var(--glass);border:1px solid var(--line);border-radius:99px;padding:3px}
.on,.dk{background:var(--ink);color:var(--b3)}
.k{display:grid;grid-template-columns:repeat(4,1fr);gap:14px}.k b{display:block;font-size:1.9rem;margin:6px 0}
.row{display:grid;grid-template-columns:1.7fr 1fr;gap:14px}
svg{width:100%;height:auto;display:block;direction:ltr}svg text{fill:var(--mut);font:12px 'IBM Plex Sans Arabic',sans-serif}
.lg{display:grid;grid-template-columns:10px 9em 1fr 3em;gap:8px;align-items:center;font-size:.78rem;margin-top:6px}
.lg i{width:9px;height:9px;border-radius:9px}.bar{height:4px;background:var(--line);border-radius:9px}.bar u{display:block;height:100%;border-radius:9px}
input{width:100%;background:var(--glass);border:1px solid var(--line);border-radius:99px;padding:8px 16px;margin-bottom:8px}
.tb{max-height:360px;overflow:auto}table{width:100%;border-collapse:collapse;font-size:.88rem}td,th{text-align:right;padding:9px 8px;border-bottom:1px solid var(--line);white-space:nowrap}
nav{position:fixed;z-index:5}nav a{color:inherit;text-decoration:none;display:grid;place-items:center;border-radius:99px}
.rail{right:16px;top:25%;display:grid;gap:8px;padding:8px}.rail a{width:36px;height:36px}
.dock{bottom:calc(14px + env(safe-area-inset-bottom,0px));left:50%;transform:translateX(-50%);display:flex;gap:4px;padding:5px;white-space:nowrap}.dock a{padding:5px 18px}nav a:hover{background:var(--line)}
@media(max-width:800px){body{padding:14px 12px 90px}.rail{display:none}.k{grid-template-columns:1fr 1fr}.row{grid-template-columns:minmax(0,1fr)}}
#tip{position:fixed;z-index:9;pointer-events:none;background:var(--ink);color:var(--b3);border-radius:10px;padding:6px 10px;font-size:.8rem;display:none;white-space:pre}
.lg{cursor:pointer;border-radius:8px;padding:2px 4px}.lg:hover,.lg.sel{background:var(--line)}
[data-c]{cursor:pointer}circle[data-c]{transition:stroke-width .2s}#dn circle:hover{stroke-width:25}
.k .g{transition:transform .2s}.k .g:hover{transform:translateY(-3px)}
.draw{stroke-dasharray:1;animation:d 1s ease both}@keyframes d{from{stroke-dashoffset:1}to{stroke-dashoffset:0}}
th{cursor:pointer;user-select:none}
@media(prefers-reduced-motion:reduce){*{animation:none!important;transition:none!important}}
.two{display:grid;grid-template-columns:minmax(0,1fr) minmax(0,1fr);gap:14px}@media(max-width:800px){.two{grid-template-columns:minmax(0,1fr)}}
.grow{transform-box:fill-box;transform-origin:bottom;animation:g .7s ease both}@keyframes g{from{transform:scaleY(0)}}
</style></head><body>
<nav class="rail g" aria-label="أقسام"><a href="#top" title="المؤشرات">⌂</a><a href="#ch" title="الرسوم">◔</a><a href="#st" title="الطلبة">≡</a></nav>
<main id="top">
<div id="tip"></div><header><div><h1>التقارير</h1><small>الطلبة المستجدون واستلام البطاقة الجامعية</small></div>
<div><button id="rs" hidden>✕ كل الكليات</button> <span class="seg" id="seg"><button class="on" data-f="">الكل</button><button data-f="نعم">استلموا</button><button data-f="لا">لم يستلموا</button></span> <button class="dk" id="exp">⤓ تصدير CSV</button></div></header>
<section class="k" id="k"></section>
<section class="row" id="ch"><div class="g"><h2>المستلمون وغير المستلمين حسب الكلية</h2><small><span style="color:var(--a)">●</span> استلموا &nbsp; ● لم يستلموا</small><svg id="ln" viewBox="0 0 640 310" role="img" aria-label="المستلمون وغير المستلمين لكل كلية"></svg></div>
<div class="g"><h2>توزيع الطلبة على الكليات</h2><svg id="dn" viewBox="0 0 200 180" style="max-width:220px;margin:auto"></svg><div id="lg"></div></div></section>
<section class="two"><div class="g"><h2>نسبة الاستلام حسب الكلية</h2><div id="rt"></div></div><div class="g"><h2>نسبة الاستلام</h2><svg id="gg" viewBox="0 0 200 125" style="max-width:320px;margin:auto"></svg></div></section>
<section class="two"><div class="g"><h2>أعداد المستلمين وغير المستلمين</h2><svg id="br" viewBox="0 0 640 260"></svg></div><div class="g"><h2>من أين يأتي غير المستلمين؟</h2><div id="ms"></div></div></section>
<section class="g" id="st"><h2>قائمة الطلبة <small id="n"></small></h2><input id="q" placeholder="ابحث بالاسم أو الرقم الجامعي أو الكلية" aria-label="بحث"><div class="tb"><table><thead><tr><th>الاسم<th>الرقم الجامعي<th>الكلية<th>البطاقة</tr></thead><tbody id="tb"></tbody></table></div></section>
</main>
<nav class="dock g"><a href="#top">نظرة عامة</a><a href="#ch">الرسوم</a><a href="#st">الطلبة</a></nav>
<script>
const D=__DATA__,$=i=>document.getElementById(i);
const esc=s=>String(s).replace(/[&<>"]/g,c=>'&#'+c.charCodeAt(0)+';');
const col=['#e8533b','#171311','#f2b01e','#3d73e8','#2f9e60','#8a5cc7','#1a9aa8','#c2668a'];
const C={};D.forEach(r=>{const c=C[r[2]]??={t:0,y:0};c.t++;if(r[3]=='نعم')c.y++});
const L=Object.entries(C).sort((a,b)=>b[1].t-a[1].t),N=D.length;
const sh=s=>s.replace('كلية ','').split(' و')[0],pc=(a,b)=>b?(a/b*100).toFixed(1)+'%':'0%';
let f='',col_='',sort=null,asc=1,rows=D;
function kpis(){const d=D.filter(r=>!col_||r[2]==col_),t=d.length,y=d.filter(r=>r[3]=='نعم').length,w=col_||'كل الكليات';
$('k').innerHTML=[['إجمالي المستجدين',t,w],['استلموا البطاقة',y,'من '+t],['لم يستلموا',t-y,pc(t-y,t)+' من الإجمالي'],['نسبة الاستلام',pc(y,t),w]].map(a=>`<div class="g"><small>${a[0]}</small><b>${a[1]}</b><small>${esc(a[2])}</small></div>`).join('')}
function line(){const y=L.map(x=>x[1].y),no=L.map(x=>x[1].t-x[1].y),max=Math.ceil(Math.max(...y,...no,1)/5)*5,X=i=>600-i*(555/Math.max(1,L.length-1)),V=v=>250-v/max*230;
const path=a=>a.map((v,i)=>i?`C${(X(i-1)+X(i))/2} ${V(a[i-1])} ${(X(i-1)+X(i))/2} ${V(v)} ${X(i)} ${V(v)}`:`M${X(0)} ${V(v)}`).join('');
let s='';for(let i=0;i<=5;i++){const v=max*i/5;s+=`<line x1="40" x2="610" y1="${V(v)}" y2="${V(v)}" stroke="var(--line)"/><text x="5" y="${V(v)+4}">${v}</text>`}
s+=`<path d="${path(y)}V250H${X(L.length-1)<X(0)?X(0):600}Z" fill="var(--a)" opacity=".1"/>`;
if(f!='لا')s+=`<path class="draw" pathLength="1" d="${path(y)}" fill="none" stroke="var(--a)" stroke-width="2.5"/>`;
if(f!='نعم')s+=`<path class="draw" pathLength="1" d="${path(no)}" fill="none" stroke="var(--ink)" stroke-width="2.5"/>`;
L.forEach(([n,c],i)=>{const tip=esc(`${n}\nاستلم: ${c.y} | لم يستلم: ${c.t-c.y}\nالنسبة: ${pc(c.y,c.t)}`),on=col_==n;
s+=`<g data-c="${i}" data-tip="${tip}"><rect x="${X(i)-30}" y="10" width="60" height="290" fill="var(--line)" opacity="${on?.6:0}"/><circle cx="${X(i)}" cy="${V(c.y)}" r="${on?6:4}" fill="var(--a)"/><circle cx="${X(i)}" cy="${V(c.t-c.y)}" r="${on?6:4}" fill="var(--ink)"/><text text-anchor="middle" x="${X(i)}" y="${i%2?290:272}">${esc(sh(n))}</text></g>`});$('ln').innerHTML=s}
function donut(){let o=0;const sel=col_?C[col_].t:N;
$('dn').innerHTML=L.map(([n,c],i)=>{const p=c.t/N*100,h=`<circle data-c="${i}" data-tip="${esc(n+'\n'+c.t+' ('+pc(c.t,N)+')')}" cx="100" cy="90" r="70" fill="none" stroke="${col[i%8]}" stroke-width="${col_==n?26:18}" opacity="${col_&&col_!=n?.35:1}" pathLength="100" stroke-dasharray="${p-.8} ${100-p+.8}" stroke-dashoffset="${-o}" transform="rotate(-90 100 90)"/>`;o+=p;return h}).join('')+`<text x="100" y="92" text-anchor="middle" style="font-size:30px;font-weight:700;fill:var(--ink)">${sel}</text><text x="100" y="112" text-anchor="middle">طالب وطالبة</text>`;
$('lg').innerHTML=L.map(([n,c],i)=>`<div class="lg ${col_==n?'sel':''}" data-c="${i}" tabindex="0" role="button"><i style="background:${col[i%8]}"></i><span title="${esc(n)}">${esc(sh(n))}</span><div class="bar"><u style="width:${c.t/L[0][1].t*100}%;background:${col[i%8]}"></u></div><span>${pc(c.t,N)}</span></div>`).join('')}
const row=(n,i,w,v,color)=>`<div class="lg ${col_==n?'sel':''}" data-c="${i}" tabindex="0" role="button"><i style="background:${color}"></i><span title="${esc(n)}">${esc(sh(n))}</span><div class="bar"><u style="width:${w}%;background:${color}"></u></div><span>${v}</span></div>`;
function extra(){const miss=c=>c.t-c.y,M=L.reduce((a,[,c])=>a+miss(c),0);
$('rt').innerHTML=L.map(([n,c],i)=>[n,c,i]).sort((a,b)=>b[1].y/b[1].t-a[1].y/a[1].t).map(([n,c,i])=>row(n,i,c.y/c.t*100,pc(c.y,c.t),col[i%8])).join('');
$('ms').innerHTML=L.map(([n,c],i)=>[n,c,i]).sort((a,b)=>miss(b[1])-miss(a[1])).map(([n,c,i])=>row(n,i,M?miss(c)/M*100:0,miss(c),col[i%8])).join('');
const c=col_?C[col_]:{t:N,y:D.filter(r=>r[3]=='نعم').length},arc='M20 105A80 80 0 0 1 180 105';
$('gg').innerHTML=`<path d="${arc}" fill="none" stroke="var(--line)" stroke-width="20"/><path d="${arc}" fill="none" stroke="var(--a)" stroke-width="20" pathLength="100" stroke-dasharray="${c.y/c.t*100} 100"/><text x="100" y="98" text-anchor="middle" style="font-size:28px;font-weight:700;fill:var(--ink)">${pc(c.y,c.t)}</text><text x="100" y="120" text-anchor="middle">${c.y} من ${c.t}</text>`;
const max=Math.max(...L.map(([,c])=>Math.max(c.y,miss(c))),1),w=620/L.length;
$('br').innerHTML=L.map(([n,c],i)=>{const x=630-(i+1)*w,bar=(v,dx,color)=>{const h=v/max*190;return `<rect class="grow" x="${x+w/2+dx}" y="${220-h}" width="18" height="${h}" rx="5" fill="${color}"/><text x="${x+w/2+dx+9}" y="${214-h}" text-anchor="middle">${v}</text>`};
return `<g data-c="${i}" data-tip="${esc(n+'\nاستلم: '+c.y+' | لم يستلم: '+miss(c))}" opacity="${col_&&col_!=n?.35:1}">${bar(c.y,1,'var(--a)')}${bar(miss(c),-19,'var(--ink)')}<text x="${x+w/2}" y="244" text-anchor="middle">${esc(sh(n))}</text></g>`}).join('')}
function table(){const q=$('q').value.trim();rows=D.filter(r=>(!f||r[3]==f)&&(!col_||r[2]==col_)&&r.slice(0,3).join(' ').includes(q));
if(sort!==null)rows=[...rows].sort((a,b)=>a[sort].localeCompare(b[sort],'ar')*asc);
$('n').textContent='('+rows.length+')';
$('tb').innerHTML=rows.map(r=>`<tr><td>${esc(r[0])}<td>${esc(r[1])}<td>${esc(r[2])}<td style="${r[3]=='لا'?'color:var(--a);font-weight:700':''}">${r[3]=='نعم'?'استلم':'لم يستلم'}</tr>`).join('')||'<tr><td colspan="4">لا توجد نتائج، جرّب كلمة أخرى.</tr>'}
function all(){kpis();line();donut();extra();table();$('rs').hidden=!col_}
function pick(e){const x=e.target.closest('[data-c]');if(!x)return;const n=L[x.dataset.c][0];col_=col_==n?'':n;all()}
['ln','dn','lg','rt','ms','br'].forEach(i=>$(i).onclick=pick);['lg','rt','ms'].forEach(i=>$(i).onkeydown=e=>{if(e.key=='Enter')pick(e)});
$('rs').onclick=()=>{col_='';all()};$('q').oninput=table;
$('seg').onclick=e=>{const b=e.target.closest('button');if(!b)return;f=b.dataset.f;for(const x of $('seg').children)x.className=x==b?'on':'';line();table()};
document.querySelectorAll('th').forEach((h,i)=>h.onclick=()=>{asc=sort===i?-asc:1;sort=i;table()});
document.onmousemove=e=>{const x=e.target.closest?.('[data-tip]'),t=$('tip');t.style.display=x?'block':'none';if(x){t.textContent=x.dataset.tip;t.style.left=Math.max(8,Math.min(e.clientX+12,innerWidth-t.offsetWidth-8))+'px';t.style.top=e.clientY+14+'px'}};
$('exp').onclick=()=>{const csv='\ufeff'+[['الاسم','الرقم الجامعي','الكلية','استلم البطاقة'],...rows].map(r=>r.map(v=>'"'+String(v).replace(/"/g,'""')+'"').join(',')).join('\n');
const a=document.createElement('a');a.href=URL.createObjectURL(new Blob([csv],{type:'text/csv'}));a.download='students.csv';a.click()};
all();
</script></body></html>"""

df = pd.read_excel(SOURCE, dtype=str).dropna(how="all").fillna("")
df = df[COLUMNS].apply(lambda c: c.str.strip())
data = json.dumps(df.values.tolist(), ensure_ascii=False).replace("<", "\\u003c")
OUTPUT.write_text(TEMPLATE.replace("__DATA__", data), encoding="utf-8")
print(f"تم: {OUTPUT.name} ({len(df)} طالب وطالبة)")
