# Запуск: python gen.py таблиця.xlsx template.html [https://ваш-домен.com.ua]
# Потрібно один раз: pip install openpyxl
import sys,re,os,html,json,shutil,collections,openpyxl
START_YEAR=2026   # рік першого стовпця «листопад»
ws=openpyxl.load_workbook(sys.argv[1],data_only=True).worksheets[0]
tpl=open(sys.argv[2],encoding='utf-8').read()
base=sys.argv[3].rstrip('/') if len(sys.argv)>3 else ''
out='site'; shutil.rmtree(out,ignore_errors=True); os.makedirs(out)
def part(p): return re.search(p,tpl,re.S).group(1)
css=part(r'<style>(.*?)</style>')+'.page{max-width:760px}.page img{width:100%;border-radius:12px;margin:12px 0}h2 a{color:inherit}.status{font-weight:700}.free{color:#11633c}.busy{color:#a03030}'
header=part(r'(<header>.*?</header>)'); nav=part(r'(<nav class="mobile-contact".*?</nav>)')
e=lambda v: html.escape(re.sub(r'\s+',' ',str(v)).strip()) if v is not None else ''
T=dict(zip('абвгґдеєжзиіїйклмнопрстуфхцчшщюя',"a b v h g d e ie zh z y i i i k l m n o p r s t u f kh ts ch sh shch iu ia".split()))
def slug(s): return re.sub(r'[^a-z0-9]+','-',''.join(T.get(c,c) for c in s.lower() if c not in "’'ь")).strip('-')
rows=[]
for r in ws.iter_rows(min_row=5):
    if r[0].value is None or not r[1].value: continue
    code=r[0].value; code=str(int(code)) if isinstance(code,float) else str(code).strip()
    link=lambda c: e(c.hyperlink.target) if c.hyperlink else ''
    # стовпець K (клієнти) навмисно не читається
    marks='--'+''.join({'X':'X','Х':'X','R':'R','N':'N'}.get(str(c.value or '').strip().upper(),'-') for c in r[13:39])
    pid=re.search(r'/d/([\w-]+)',link(r[6]))
    typ=re.sub(r'\s*-\s*',' - ',e(r[1].value)).replace('Сіті - лайт','Сіті-лайт')
    city=re.sub(r'обл(?!\.|а)','обл.',e(r[3].value))
    price=r[9].value
    rows.append(dict(code=e(code),type=typ,size=e(r[2].value),city=city,addr=e(r[4].value),side=e(r[5].value),ori=e(r[8].value),
      price=f'{int(price):,} грн/міс.'.replace(',',' ') if isinstance(price,(int,float)) else 'Ціна за запитом',
      photo=f'https://drive.google.com/thumbnail?id={pid.group(1)}&amp;sz=w1200' if pid else '',map=link(r[7]),marks=marks))
contact=re.search(r'<a class="call".*?Viber</a>',tpl,re.S).group(0)
G=collections.OrderedDict()
for d in rows: G.setdefault((d['city'],d['addr'],d['ori'],d['type'],d['size']),[]).append(d)
status=lambda d: f'<p class="status" data-marks="{d["marks"]}"></p>'
js='''<script>
const Y=%d,now=new Date(),M=['січня','лютого','березня','квітня','травня','червня','липня','серпня','вересня','жовтня','листопада','грудня'];
const i=(now.getFullYear()-Y)*24+(now.getMonth()-10)*2+(now.getDate()>15?1:0);
document.querySelectorAll('.status').forEach(el=>{const m=el.dataset.marks;let t='Наявність уточнюйте',free=false;
if(i>=0&&i<m.length){if(m[i]==='-'){t='Вільна зараз';free=true}else{t=m[i]==='R'?'Зарезервована':m[i]==='N'?'Неактивна':'Заброньована';const j=m.indexOf('-',i);if(j>=0){const mo=10+Math.floor(j/2);t+=', вільна з '+(j%%2?16:1)+' '+M[mo%%12]+' '+(Y+Math.floor(mo/12))}}}
el.textContent=t;el.classList.add(free?'free':'busy');el.closest('[data-code]')?.setAttribute('data-free',free?'1':'')});
</script>''' % START_YEAR
def head(title,desc,url):
    return f'<!doctype html><html lang="uk"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>{title}</title><meta name="description" content="{desc}">'+(f'<link rel="canonical" href="{base}/{url}">' if base else '')+f'<style>{css}</style></head><body>'
foot='<footer>Ціни за місяць, без ПДВ. Наявність уточнюйте телефоном.</footer>'
cards=[];urls=['']
for (city,addr,ori,typ,size),L in G.items():
    town=city.split(',')[0]; place=addr or ori
    name=slug(f"{typ.split(' - ')[0]}-{town}-{html.unescape(place)}-{L[0]['code']}")+'.html'; urls.append(name)
    body=''
    for d in L:
        img=f'<img loading="lazy" src="{d["photo"]}" alt="{typ}, {town}, {place}, код {d["code"]}">' if d['photo'] else ''
        mp=f'<a class="map" href="{d["map"]}" target="_blank" rel="noopener">Відкрити карту ↗</a>' if d['map'] else ''
        body+=f'<div><h2>Код {d["code"]}, сторона {d["side"] or "—"} — {d["price"]}</h2>{status(d)}{img}<div class="links">{mp}</div></div>'
        cards.append(f'<article class="card" data-city="{city}" data-type="{typ}" data-code="{d["code"]}">'+(img or '<div class="noimg">Без фото</div>')+f'<div class="body"><div class="top"><span class="code">Код {d["code"]}</span><span class="price">{d["price"]}</span></div><h2><a href="{name}">{typ} →</a></h2><p class="size">{size}</p><p><b>{city}</b><br>{addr}</p><p class="muted">Сторона: {d["side"]} · Орієнтир: {ori}</p>{status(d)}<div class="links">{mp}</div></div></article>')
    desc=f'Оренда: {typ}, {size}, {city}, {place}'+(f', орієнтир: {ori}' if ori and addr else '')
    open(f'{out}/{name}','w',encoding='utf-8').write(head(f'Оренда — {typ}: {town}, {place}',desc,name)+f'<main class="wrap page"><p><a href="index.html">← Усі площини</a></p><h1>{typ}: {town}, {place}</h1><p>{desc}.</p>{body}<p><b>Бронювання та консультації:</b></p><div class="links">{contact}</div></main>{nav}{foot}{js}</body></html>')
opts=lambda k,first: f'<option value="">{first}</option>'+''.join(f'<option value="{v}">{v}</option>' for v in dict.fromkeys(d[k] for d in rows))
filt='''<script>const q=id=>document.getElementById(id),cards=[...document.querySelectorAll('.card')];
function flt(){let n=0;cards.forEach(x=>{const ok=(!q('city').value||x.dataset.city===q('city').value)&&(!q('type').value||x.dataset.type===q('type').value)&&(!q('free').checked||x.dataset.free)&&x.innerText.toLowerCase().includes(q('search').value.toLowerCase());x.style.display=ok?'':'none';if(ok)n++});q('count').textContent='Показано '+n+' із '+cards.length+' площин'}
['search','city','type','free'].forEach(i=>q(i).addEventListener('input',flt));flt();</script>'''
open(f'{out}/index.html','w',encoding='utf-8').write(head('Каталог рекламних площин — Фандера','Оренда білбордів і сіті-лайтів: Хмельницька область','')+header+f'<main class="wrap"><div class="filters"><input id="search" placeholder="Пошук за кодом, адресою…"><select id="city">{opts("city","Усі міста")}</select><select id="type">{opts("type","Усі типи")}</select><label><input type="checkbox" id="free" style="min-width:0"> Тільки вільні зараз</label></div><div id="count"></div><section class="grid">{"".join(cards)}</section></main>{nav}{foot}{js}{filt}</body></html>')
if base:
    open(f'{out}/sitemap.xml','w').write('<?xml version="1.0" encoding="UTF-8"?><urlset xmlns="http://www.sitemaps.org/schemas/sitemap/0.9">'+''.join(f'<url><loc>{base}/{u}</loc></url>' for u in urls)+'</urlset>')
    open(f'{out}/robots.txt','w').write(f'User-agent: *\nAllow: /\nSitemap: {base}/sitemap.xml\n')
print('Площин:',len(rows),'Сторінок:',len(G),'Типи:',set(d['type'] for d in rows))
print('Вільних на 16-31.12.2026:',sum(d['marks'][3]=='-' for d in rows))
