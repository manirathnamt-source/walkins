/* Turns greytHR's Employee Swipes download into rows for the Attendance tab: one row per person per day.
 * node scripts/punches.js <sheet1.xml from the .xlsx> <config.json> <yyyy-mm-dd> <out.tsv>
 * Each door is matched to the store where most of its punching staff work, so no door list is kept here. */
const fs=require('fs'),[xml,cfgFile,day,out]=process.argv.slice(2);
const dec=s=>s.replace(/&lt;/g,'<').replace(/&gt;/g,'>').replace(/&quot;/g,'"').replace(/&apos;/g,"'").replace(/&#(\d+);/g,(_,n)=>String.fromCodePoint(+n)).replace(/&amp;/g,'&');
const col=r=>{let n=0;for(const c of r.replace(/\d/g,''))n=n*26+c.charCodeAt(0)-64;return n-1};
const R=[...fs.readFileSync(xml,'utf8').matchAll(/<row[^>]*>([\s\S]*?)<\/row>/g)].map(m=>{const r=[];for(const c of m[1].matchAll(/<c r="([A-Z]+\d+)"[^>]*?(?:\/>|>([\s\S]*?)<\/c>)/g)){const b=c[2]||'',t=[...b.matchAll(/<t[^>]*>([\s\S]*?)<\/t>/g)].map(k=>k[1]).join(''),v=b.match(/<v>([\s\S]*?)<\/v>/);r[col(c[1])]=dec(t||(v?v[1]:'')).replace(/\s+/g,' ').trim()}return r});
const H=R[0],C=n=>{const i=H.indexOf(n);if(i<0)throw Error('Column missing in the download: '+n);return i};
const cNo=C('Employee No'),cName=C('Employee Name'),cDate=C('Swipe Date'),cDoor=C('Door/Address'),cSt=C('Status'),MN='JanFebMarAprMayJunJulAugSepOctNovDec';
const cfg=JSON.parse(fs.readFileSync(cfgFile,'utf8')),by={},doors={};let used=0,otherDay=0,notOk=0;
for(const p of cfg.staff)if(!p.removed&&p.code)(by[p.code]=by[p.code]||new Set()).add(p.store);
const P=[];for(const r of R.slice(1)){if(!r[cNo])continue;
  const m=(r[cDate]||'').match(/^(\d{1,2}) (\w{3}) (\d{4}) (\d\d:\d\d):\d\d$/);if(!m)throw Error('Unreadable swipe date: '+r[cDate]);
  const d=m[3]+'-'+String(MN.indexOf(m[2])/3+1).padStart(2,'0')+'-'+m[1].padStart(2,'0');
  if(d!==day){otherDay++;continue}if(r[cSt]&&r[cSt]!=='Approved'){notOk++;continue}
  P.push({c:r[cNo],n:r[cName]||'',t:m[4],door:r[cDoor]||''});used++;
  for(const s of by[r[cNo]]||[]){const o=doors[r[cDoor]]=doors[r[cDoor]]||{};(o[s]=o[s]||new Set()).add(r[cNo])}}
const map={};for(const d in doors)map[d]=Object.entries(doors[d]).sort((a,b)=>b[1].size-a[1].size)[0][0];
const claimed={};for(const d in map){if(claimed[map[d]])throw Error(`Two doors match one store: ${claimed[map[d]]} and ${d}`);claimed[map[d]]=d}
const G={};for(const p of P){const g=G[p.c]=G[p.c]||{n:p.n,t:[],s:{}};g.t.push(p.t);const s=map[p.door]||'?'+p.door;g.s[s]=(g.s[s]||0)+1}
const rows=Object.keys(G).sort().map(c=>{const g=G[c];return[day+'|'+c,day,c,g.n,Object.entries(g.s).sort((a,b)=>b[1]-a[1]).map(x=>x[0]).join(' '),g.t.sort().join(' ')]});
fs.writeFileSync(out,rows.map(r=>r.join('\t')).join('\r\n'));
console.log(JSON.stringify({day,rows:rows.length,punches:used,otherDay,notApproved:notOk,stores:Object.keys(claimed).length,doorsWithoutStore:[...new Set(P.map(p=>p.door))].filter(d=>!map[d])}));
