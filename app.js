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
 if(!panel.open)panel.showModal();panel.scrollTop=0
}
panel.onclick=e=>{if(e.target===panel&&(e.clientY<panel.getBoundingClientRect().top||e.clientY>panel.getBoundingClientRect().bottom||e.clientX<panel.getBoundingClientRect().left||e.clientX>panel.getBoundingClientRect().right))panel.close()}
function parse(data){
 let group
 for(const line of data.trim().split(/\r?\n/)){
 if(line.startsWith('#')){group=line.slice(1);continue}
 if(!line)continue
 const [title,f,tags='',app='',range='']=line.split('|')
 const search=[title,f,range?'':tags,app,group].join(' ').toLowerCase()
 bank.push({search,title,f:'='+f,tags,app,range,group})
 }
}
function options(){
 cat.innerHTML=['All categories',...new Set(bank.map(x=>x.group))].map(c=>'<option>'+esc(c)+'</option>').join('')
}
function choose(p){localStorage.platform=platform=p;render()}
function matches(x,terms){
 const hay=x.search
 return terms.every(t=>t.some(word=>hay.includes(word)))
}
function render(reset=true){
 if(reset){limit=40;window.scrollTo(0,0)}
 $('#platform').innerHTML=['All','Excel','Sheets'].map(p=>`<button class="${p===platform?'active':''}" onclick="choose(this.textContent)">${p}</button>`).join('')
 const terms=keywords(q.value).map(synonyms)
 results=bank.filter(x=>(!x.app||platform==='All'||platform===x.app)&&(!cat.selectedIndex||cat.value===x.group)&&matches(x,terms))
 if(q.value.trim()){
 const term=q.value.trim().toLowerCase().replace(/^=/,"")
 const score=x=>x.f.toLowerCase().startsWith("="+term+"(")?3:x.title.toLowerCase().includes(term)?2:x.search.includes(term)?1:0
 results.sort((a,b)=>score(b)-score(a))
 }
 $('#summary').textContent=results.length+' formulas · '+cat.value
 $('#list').innerHTML=results.slice(0,limit).map((x,i)=>`<article><button class=item onclick="detail(${i})"><small>${esc(x.group)}${x.app?' · '+x.app:''}</small><br>${esc(x.title)}<code>${esc(x.f)}</code></button><button aria-label="Copy formula" onclick="copy(results[${i}])">${copyIcon}</button></article>`).join('')||'<article>No matches. Try fewer words or another category.</article>'
 $('#end').innerHTML=results.length>limit?'<button onclick="limit+=40;render(false)">Show more</button>':''
}
async function copy(x){
 try{await navigator.clipboard.writeText(x.f);recordItem("copied",x);toast('Formula copied')}
 catch{modal('<h2>Select and copy</h2><code>'+esc(x.f)+'</code>')}
}
function detail(i){showEntry(results[i])}
let current
function showEntry(x){
 current=x;recordItem("viewed",x)
 modal(`<small>${esc(x.group)} · ${x.app||'Excel & Google Sheets'}</small><h2>${esc(x.title)}</h2><code>${esc(x.f)}</code><button class=primary onclick="copy(current)">Copy formula</button><div id=extra></div>`)
 if(x.range) preview(x)
 if(x.group==='Validation') $('#extra').textContent='Select A2:A100. Under Data validation choose Custom (Excel) or Custom formula is (Sheets). Paste the rule and choose whether to reject invalid input.'
 $("#extra").innerHTML+=`<button onclick="build(current)">Customize</button><button onclick="favorite()">${isFav(x)?"★ Unfavorite":"☆ Favorite"}</button><button onclick="saveForm(current)">Save as…</button>`
}
q.oninput=cat.onchange=()=>render()
fetch('bank.txt').then(r=>r.text()).then(data=>{parse(data);options();render()}).catch(()=>$('#list').textContent='Reconnect and reload to get formulas.')
if('serviceWorker' in navigator){
 const installed=!!navigator.serviceWorker.controller
 navigator.serviceWorker.register('./sw.js')
 navigator.serviceWorker.oncontrollerchange=()=>{if(installed)toast('Update ready · reopen Formulae')}
}
function preview(x){
 const [rows,hits]=x.tags.split(';')
 $('#extra').innerHTML=`<p>Apply to <b>${x.range}</b> · Example in rows 2–4</p><table>${rows.split(',').map((r,i)=>'<tr class="'+(hits.includes(i+1)?'hit':'')+'"><th>'+(i+2)+'</th><td>'+r.split('/').join('</td><td>')+'</td></tr>').join('')}</table>
 <p><b>Excel</b> · Select the range → Home → Conditional Formatting → New Rule → Use a formula.</p>
 <p><b>Sheets</b> · Select the range → Format → Conditional formatting → Custom formula is.</p>Paste the formula, choose a fill and confirm. Keep the row number aligned with the first selected row. A $ before a column keeps that column fixed across the row.`
}
const templates={IF:['Condition','If true','If false'],COUNTIF:['Range','Criterion'],SUMIF:['Range','Criterion','Sum range'],VLOOKUP:['Search key','Table','Column number','Approximate match'],IFERROR:['Expression','Fallback'],SUMIFS:['Sum range','First range','First criterion','Second range','Second criterion']}
function splitFormula(f){
 const m=f.match(/^=([A-Z]+)\((.*)\)$/)
 if(!m||!m[2]||m[2].includes("{"))return ['', [f.slice(1)]]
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
 const [fn,args]=x.group==='Personal'||!bank.some(a=>a.f===x.f)?['',[x.f.slice(1)]]:splitFormula(x.f)
 draft={...x,fn,args}
 modal(`<h2>Formula builder</h2><select style="max-width:100%" onchange="build(bank.find(x=>x.f.startsWith('='+this.value+'(')))"><option disabled selected>${esc(x.title)}</option>${Object.keys(templates).map(t=>'<option>'+t+'</option>').join('')}</select>
 <p>Use cell references or expressions without a leading =. Put text in double quotes. Use "" for a blank.</p>
 ${args.map((v,i)=>`<label>${fn?templates[fn]?.[i]||fn+' argument '+(i+1):'Expression'}<input autocomplete=off autocapitalize=off value="${esc(v)}" oninput="changeArg(${i},this.value)"></label>`).join('')}
 <code id=out>${esc(x.f)}</code><button class=primary onclick="copy(draft)">Copy formula</button><button onclick="saveForm(draft)">Save as…</button>`)
}
function changeArg(i,v){
 if(draft.args[i]!==v){draft.range='';draft.tags=''}
 draft.args[i]=v
 draft.f='='+(draft.fn?draft.fn+'('+draft.args.join(',')+')':v)
 $('#out').textContent=draft.f
}
let db=JSON.parse(localStorage.formulae||'null')||{favorites:[],viewed:[],copied:[],personal:[]}
function persist(){try{localStorage.formulae=JSON.stringify(db);return true}catch{toast('Storage full · export a backup');return false}}
function compact(x){return {title:x.title,f:x.f,group:x.group,app:x.app||'',tags:x.tags||'',range:x.range||''}}
function recordItem(k,x){
 db[k]=[compact(x),...db[k].filter(a=>a.f!==x.f)].slice(0,50);persist()
}
const isFav=x=>db.favorites.some(a=>a.f===x.f)
function favorite(){
 if(isFav(current))db.favorites=db.favorites.filter(x=>x.f!==current.f)
 else db.favorites.unshift(compact(current))
 persist();showEntry(current)
}
let savedRows
function library(k='favorites',collection=''){
 savedRows=db[k].filter(x=>!collection||x.group===collection)
 modal(`<h2>My library</h2><p>Stored on this device</p><button onclick="backup()">Export JSON</button><button onclick="$('#importFile').click()">Import JSON</button><input hidden type=file id=importFile accept=".json,application/json" onchange="restore(this.files[0])"><br>${Object.keys(db).map(t=>`<button class="${t===k?'active':''}" onclick="library('${t}')">${t[0].toUpperCase()+t.slice(1)}</button>`).join('')}
 <div><button onclick="saveForm()">＋ New formula</button>${k==='personal'?`<select onchange="library('personal',this.value)"><option value="">All collections</option>${[...new Set(db.personal.map(x=>x.group))].map(c=>'<option '+(c===collection?'selected':'')+'>'+esc(c)+'</option>').join('')}</select>`:''}</div>
 ${savedRows.map((x,i)=>`<article><button class=item onclick="showEntry(savedRows[${i}])"><small>${esc(x.group)}</small><br>${esc(x.title)}<code>${esc(x.f)}</code></button>${k==='personal'?`<button onclick="saveForm(savedRows[${i}],true)">Edit</button>`:''}<button aria-label="Remove" onclick="removeItem('${k}',${i})">×</button></article>`).join('')||'<p>Nothing saved here yet.</p>'}`)
}
function removeItem(k,i){
 const x=savedRows[i]
 modal('<h2>Remove '+esc(x.title)+'?</h2><button onclick="library(\''+k+'\')">Cancel</button><button id=remove>Remove</button>')
 $('#remove').onclick=()=>{db[k]=db[k].filter(a=>a!==x);persist();library(k)}
}
function saveForm(x={},edit=false){
 modal(`<h2>Personal formula</h2><label>Name<input id=name value="${esc(x.title||'')}"></label><label>Collection<input id=folder value="${esc(x.group||'My formulas')}" list=folders></label><datalist id=folders>${db.personal.map(a=>'<option>'+esc(a.group)+'</option>').join('')}</datalist><label>Formula<textarea id=formula autocapitalize=off>${esc(x.f||'=')}</textarea></label><button id=save class=primary>Save</button>`)
 $('#save').onclick=()=>{
 const title=$('#name').value.trim(),group=$('#folder').value.trim()||'My formulas',f=$('#formula').value.trim()
 if(!title||!/^=.+/.test(f))return toast('Enter a name and a formula starting with =')
 if(edit)db.personal=db.personal.filter(a=>a!==x)
 db.personal.unshift({title,group,f});if(persist())library('personal',group)
 }
}
const aliases=['empty blank missing no','highlight shade color formatting conditional','sum add total','count tally','duplicates duplicate repeated repeating','find lookup search match vlookup xlookup','average mean','days day','weekend weekends','overdue late past','amount amounts value values','remove strip delete','business working weekdays','percent percentage rate','difference variance mismatch mismatched','join combine concatenate','row rows','dates date','error errors','reconcile reconciliation','name names','extract get','hide leave','invoice invoices','unique distinct','price cost']
function synonyms(t){return aliases.find(a=>a.split(' ').includes(t))?.split(' ')||[t]}
function keywords(s){return s.toLowerCase().trim().split(/\s+/).filter(t=>!['a','an','to','the','in','how','when','is','if','cell','cells','of','with','that','has','entire','another','formula','for'].includes(t)||s.trim().toLowerCase()===t)}
function guide(){
 modal(`<h2>Quick reference</h2>
 <details open><summary>Lock a row or column</summary><p>Copy from B2 to C3 to see how the references move.</p><table><tr><th>From</th><th>To</th><th>Fixed</th></tr><tr><td>A1</td><td>B2</td><td>Neither</td></tr><tr><td>$A1</td><td>$A2</td><td>Column</td></tr><tr><td>A$1</td><td>B$1</td><td>Row</td></tr><tr><td>$A$1</td><td>$A$1</td><td>Both</td></tr></table></details>
 <details><summary>Conditions and wildcards</summary><p>&lt;&gt; means unequal. Double quotes enclose text. "" returns empty text, which still counts in COUNTA. Use &amp; to join text or attach a comparison to a reference.</p><code>=COUNTIF(A2:A100,">"&amp;C2)</code>In COUNTIF, * matches any number of characters, ? matches one, and ~ escapes a literal wildcard.</details>
 <details><summary>Fix spreadsheet errors</summary>
 <p><b>#N/A</b> Check lookup spelling, spaces, number types and exact match settings.</p>
 <p><b>#REF!</b> Restore deleted references or correct the return column. In Sheets check access to linked workbooks.</p>
 <p><b>#VALUE!</b> Check for text in numeric cells and mismatched range lengths.</p>
 <p><b>#DIV/0!</b> Check the denominator before dividing.</p><code>=IF(B2=0,"",A2/B2)</code>
 <p><b>#NAME?</b> Check function spelling, version support and quotes around text.</p>
 <p><b>#SPILL!</b> Clear cells blocking the result and unmerge cells in its path.</p>
 <p><b>Formula parse error</b> Check parentheses and whether your locale needs semicolons instead of commas.</p></details>
 <details><summary>Dates, rates and compatibility</summary><p>Enter rates as 10% or 0.1. Format ratios as percentages and date serial numbers as dates. Use actual date cells for date rules.</p><p>Examples use English function names and comma separators. For Excel use Microsoft 365 for newer functions such as FILTER and UNIQUE. Leave space for results that expand into nearby cells.</p></details>
 <details><summary>Install and work offline</summary><p>On iPhone open in Safari, tap Share and choose Add to Home Screen. Load once online. Personal data belongs to this browser or installed app and can be lost if you clear site data.</p></details>`)
}
function backup(){
 const a=document.createElement('a')
 a.href=URL.createObjectURL(new Blob([JSON.stringify({formulae:2,data:db},null,2)],{type:'application/json'}))
 a.download='formulae-'+new Date().toISOString().slice(0,10)+'.json'
 document.body.append(a);a.click();a.remove()
 setTimeout(()=>URL.revokeObjectURL(a.href),30000)
}
function mergeBackup(input){
 if(input?.formulae!==2)throw Error()
 const next={}
 for(const k of Object.keys(db)){
 const incoming=input.data[k]
 if(!Array.isArray(incoming))throw Error()
 const key=x=>k==='personal'?JSON.stringify([x.title,x.group,x.f]):x.f
 const seen=new Set(db[k].map(key))
 next[k]=[...db[k]]
 for(const x of incoming){
 if(![x.title,x.group,x.f].every(t=>typeof t==='string'&&t.trim())||!/^=.+/.test(x.f))throw Error()
 if(seen.has(key(x)))continue
 seen.add(key(x))
 const original=k!=='personal'&&bank.find(a=>a.f===x.f&&a.title===x.title)
 next[k].push(original?compact(original):{title:x.title,group:x.group,f:x.f})
 }
 if(['viewed','copied'].includes(k))next[k]=next[k].slice(0,50)
 }
 return next
}
async function restore(file){
 if(!file)return
 try{
 const next=mergeBackup(JSON.parse(await file.text()))
 localStorage.formulae=JSON.stringify(next);db=next
 library('personal');toast('Backup merged')
 }catch{toast('Import failed · check file or storage')}
}
