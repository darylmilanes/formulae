const $=s=>document.querySelector(s), esc=s=>String(s).replaceAll('&','&amp;').replaceAll('<','&lt;').replaceAll('>','&gt;').replaceAll('"','&quot;')
const bank=[], panel=$('#panel'), q=$('#q'), cat=$('#category')
let platform=localStorage.platform||'All', timer, results=[], limit=40
const copyIcon='<svg width=20 height=20 viewBox="0 0 24 24"><rect x=8 y=8 width=12 height=13 rx=3 /><path d="M15 5Q15 3 12 3H6Q3 3 3 6V13Q3 16 5 16"/></svg>'
function toast(msg){
 const o=$('output');(panel.open?panel:document.body).append(o);o.textContent=msg;o.hidden=false
 clearTimeout(timer);timer=setTimeout(()=>o.hidden=true,2200)
}
function modal(html){
 document.body.append($('output'))
 panel.innerHTML='<button style="float:right" aria-label="Close" onclick="panel.close()">✕</button>'+html
 panel.showModal();panel.scrollTop=0
}
panel.onclick=e=>{if(e.target===panel&&e.clientY<panel.getBoundingClientRect().top)panel.close()}
function parse(data){
 let group
 for(const line of data.trim().split(/\r?\n/)){
 if(line.startsWith('#')){group=line.slice(1);continue}
 if(!line)continue
 const [title,f,tags='',app='',range='']=line.split('|')
 bank.push({title,f:'='+f,tags,app,range,group})
 }
}
function options(){
 cat.innerHTML=['All categories',...new Set(bank.map(x=>x.group))].map(c=>'<option>'+esc(c)+'</option>').join('')
}
function choose(p){localStorage.platform=platform=p;render()}
function matches(x,terms){
 const hay=Object.values(x).join(' ').toLowerCase()
 return terms.every(t=>hay.includes(t))
}
function render(reset=true){
 if(reset){limit=40;window.scrollTo(0,0)}
 $('#platform').innerHTML=['All','Excel','Sheets'].map(p=>`<button class="${p===platform?'active':''}" onclick="choose(this.textContent)">${p}</button>`).join('')
 const terms=q.value.toLowerCase().trim().split(/\s+/)
 results=bank.filter(x=>(!x.app||platform==='All'||platform===x.app)&&(!cat.selectedIndex||cat.value===x.group)&&matches(x,terms))
 $('#summary').textContent=results.length+' formulas · '+cat.value
 $('#list').innerHTML=results.slice(0,limit).map((x,i)=>`<article><button class=item onclick="detail(${i})"><small>${esc(x.group)}${x.app?' · '+x.app:''}</small><br>${esc(x.title)}<code>${esc(x.f)}</code></button><button aria-label="Copy formula" onclick="copy(results[${i}])">${copyIcon}</button></article>`).join('')||'<article>No matches. Try fewer words or another category.</article>'
 $('#end').innerHTML=results.length>limit?'<button onclick="limit+=40;render(false)">Show more</button>':''
}
async function copy(x){
 try{await navigator.clipboard.writeText(x.f);toast('Formula copied')}
 catch{modal('<h2>Select and copy</h2><code>'+esc(x.f)+'</code>')}
}
function detail(i){
 const x=results[i]
 modal(`<small>${esc(x.group)} · ${x.app||'Excel & Google Sheets'}</small><h2>${esc(x.title)}</h2><code>${esc(x.f)}</code><button class=primary onclick="copy(results[${i}])">Copy formula</button><div id=extra></div>`)
 if(x.range) preview(x)
 $("#extra").innerHTML+=`<button onclick="build(results[${i}])">Customize</button>`
}
q.oninput=cat.onchange=()=>render()
fetch('bank.txt').then(r=>r.text()).then(data=>{parse(data);options();render()}).catch(()=>$('#list').textContent='Reconnect and reload to get formulas.')
if('serviceWorker' in navigator)navigator.serviceWorker.register('./sw.js')
function preview(x){
 const [rows,hits]=x.tags.split(';')
 $('#extra').innerHTML=`<p>Apply to <b>${x.range}</b> · Example in rows 2–4</p><table>${rows.split(',').map((r,i)=>'<tr class="'+(hits.includes(i+1)?'hit':'')+'"><th>'+(i+2)+'</th><td>'+r.split('/').join('</td><td>')+'</td></tr>').join('')}</table>
 <p><b>Excel</b> · Select the range → Home → Conditional Formatting → New Rule → Use a formula.</p>
 <p><b>Sheets</b> · Select the range → Format → Conditional formatting → Custom formula is.</p>Paste the formula, choose a fill and confirm. Keep the row number aligned with the first selected row. A $ before a column keeps that column fixed across the row.`
}
const templates={IF:['Condition','If true','If false'],COUNTIF:['Range','Criterion'],SUMIF:['Range','Criterion','Sum range'],VLOOKUP:['Search key','Table','Column number','Approximate match'],IFERROR:['Expression','Fallback'],SUMIFS:['Sum range','First range','First criterion','Second range','Second criterion']}
function splitFormula(f){
 const m=f.match(/^=([A-Z]+)\((.*)\)$/)
 if(!m)return ['', [f.slice(1)]]
 let depth=0,quoted=false,parts=['']
 for(const c of m[2]){
 if(c==='"')quoted=!quoted
 if(!quoted){
 if(c==='(')depth++
 if(c===')'&&--depth<0)return ['', [f.slice(1)]]
 if(c===','&&!depth){parts.push('');continue}
 }
 parts[parts.length-1]+=c
 }
 return [m[1],parts]
}
let draft
function build(x){
 const [fn,args]=splitFormula(x.f)
 draft={...x,fn,args}
 modal(`<h2>Formula builder</h2><select style="max-width:100%" onchange="build(bank.find(x=>x.f.startsWith('='+this.value+'(')))"><option disabled selected>${esc(x.title)}</option>${Object.keys(templates).map(t=>'<option>'+t+'</option>').join('')}</select>
 <p>Use cell references or expressions without a leading =. Put text in double quotes. Use "" for a blank.</p>
 ${args.map((v,i)=>`<label>${fn?templates[fn]?.[i]||fn+' argument '+(i+1):'Expression'}<input autocomplete=off autocapitalize=off value="${esc(v)}" oninput="changeArg(${i},this.value)"></label>`).join('')}
 <code id=out>${esc(x.f)}</code><button class=primary onclick="copy(draft)">Copy formula</button>`)
}
function changeArg(i,v){
 draft.args[i]=v
 draft.f='='+(draft.fn?draft.fn+'('+draft.args.join(',')+')':v)
 $('#out').textContent=draft.f
}
