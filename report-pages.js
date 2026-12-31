(function(root){
'use strict';
const H=root.HBWorkbook;
const key='handball-reports-v1';
const outcomes=new Set(['goal','save','miss']);
const names={goal:'得点',save:'GKセーブ',miss:'シュートミス',assist:'アシスト',steal:'スティール',turnover:'ミス',block:'ブロック',seven:'PT獲得',penalty:'罰則',push:'押し込み',shot:'位置記録'};
const eventsOf=s=>(Array.isArray(s.events)?s.events:[]).filter(e=>e&&e.playerTeam&&e.type);
const period=e=>Number(e.period)===2?2:1;
const category=e=>e.shotCategory==='PT'?'PT':e.attack==='速攻'?'速攻':e.shotCategory||'未分類';
const clean=v=>typeof v==='string'||typeof v==='number'?v:'';
const teamName=(s,t)=>clean(s.teams?.[t]?.name)||t+'チーム';
const sum=(a,p)=>a.filter(p).length;
const goal=(e)=>e.type==='goal';
const mmss=e=>{let t=Math.max(0,Math.floor(Number(e.elapsedSeconds)||0));return String(Math.floor(t/60)).padStart(2,'0')+':'+String(t%60).padStart(2,'0')};
function cell(s,a,v){s.cells[a]=v}
function timelineRow(e){
 const b=e.playerTeam==='B',cat=category(e);
 if(e.type==='penalty')return b?39:4;
 if(e.type==='turnover')return e.attack==='速攻'?(b?29:13):(b?30:14);
 if(e.type==='push')return b?30:14;
 if(e.type==='seven')return b?38:6;
 if(!outcomes.has(e.type))return null;
 if(e.type==='goal'){const a={PT:6,'速攻':7,'ロング':8,'カットイン':9,'サイド':10,'ポスト':11};let r=a[cat]||12;return b?44-r:r;}
 const a={ロング:15,カットイン:16,サイド:17,ポスト:18,PT:19,速攻:20};let r=a[cat];return r?(b?43-r:r):null;
}
function normalizeTimeline(t,s,p){
 const selected=eventsOf(s).filter(e=>period(e)===p);const markers={};
 cell(t,'D1',clean(s.match));cell(t,'D2',clean(s.venue));cell(t,'R2',teamName(s,'A'));cell(t,'AC2',teamName(s,'B'));cell(t,'X2',sum(selected,e=>goal(e)&&e.playerTeam==='A'));cell(t,'Z2',sum(selected,e=>goal(e)&&e.playerTeam==='B'));cell(t,'Y2','対');cell(t,'A4',teamName(s,'A'));cell(t,'A22',teamName(s,'B'));
 // original 0–30 minute grid; exact second remains in the event list.
 for(let e of selected){const r=timelineRow(e);if(!r)continue;const min=Math.min(30,Math.max(0,Math.floor((Number(e.elapsedSeconds)||0)/60)));const a=H.addr(r,4+min);let label=String(e.playerNumber??'–');if(goal(e)&&e.shotZone)label+=' 〔'+e.shotZone+'〕';if(e.type==='turnover')label+=' '+(e.missCategory||'ミス');if(e.type==='penalty')label+=' '+(e.penaltyLabel||'罰則');if(e.type==='push'||e.type==='seven')label+=' '+names[e.type];if(e.type==='save')label+=' GK';markers[a]=e.playerTeam;cell(t,a,(t.cells[a]?t.cells[a]+'\n':'')+label)}
 return {records:selected,markers};
}
function summarize(t,s,team){
 const ev=eventsOf(s).filter(e=>e.playerTeam===team),sh=ev.filter(e=>outcomes.has(e.type));
 const p=(r)=>sum(ev,e=>e.type==='goal'&&period(e)===r);
 cell(t,'R3',teamName(s,team));cell(t,'R2',clean(s.match));cell(t,'R3',teamName(s,team)+'　'+clean(s.venue));cell(t,'AC4',p(1));cell(t,'AC5',p(2));cell(t,'AE4',sum(eventsOf(s),e=>goal(e)&&period(e)===1&&e.playerTeam!==team));cell(t,'AE5',sum(eventsOf(s),e=>goal(e)&&period(e)===2&&e.playerTeam!==team));
 for(let i=1;i<=2;i++){
   const z=sh.filter(e=>period(e)===i), miss=sum(ev,e=>period(e)===i&&(e.type==='turnover'||e.type==='push'));
   cell(t,i===1?'C10':'F10',miss);
   for(let [r,kind] of [[9,'セット'],[10,'速攻'],[11,'PT']]){
    const q=z.filter(e=>kind==='PT'?category(e)==='PT':kind==='速攻'?category(e)==='速攻':category(e)!=='PT'&&category(e)!=='速攻');
    cell(t,(i===1?'R':'AC')+r,q.length);cell(t,(i===1?'U':'AD')+r,sum(q,goal));
   }
 }
 const players=(s.teams?.[team]?.players||[]).slice(0,20);
 const columns={ポスト:['C','E'],サイド:['F','H'],ロング:['I','K'],カットイン:['L','N'],REB:['O','Q'],速攻:['R','T'],PT:['Z','AB']};
 for(let j=0;j<20;j++){const player=players[j];if(!player)continue;const r=j+16;cell(t,'A'+r,clean(player.number));cell(t,'B'+r,clean(player.name));const q=ev.filter(e=>String(e.playerNumber)===String(player.number)),shots=q.filter(e=>outcomes.has(e.type));
  for(const [k,[a,b]] of Object.entries(columns)){const f=shots.filter(e=>category(e)===k);if(f.length){cell(t,a+r,f.length);cell(t,b+r,sum(f,goal))}}
  const missed=q.filter(e=>e.type==='turnover'||e.type==='push'),col=e=>e.missCategory==='ライン'?'AE':e.missCategory==='オーバー'?'AF':['パス','キャッチ'].includes(e.missCategory)?'AG':'AH';
  for(let c of ['AE','AF','AG','AH']){let n=sum(missed,e=>e.type==='turnover'&&col(e)===c);if(n)cell(t,c+r,n)}
  for(let [c,n] of [['Y',sum(q,e=>e.type==='seven')],['AI',sum(q,e=>e.type==='push')],['AJ',sum(q,e=>e.type==='penalty'&&e.penaltyLabel==='警告'&&period(e)===1)],['AK',sum(q,e=>e.type==='penalty'&&e.penaltyLabel==='警告'&&period(e)===2)],['AL',sum(q,e=>e.type==='penalty'&&e.penaltyLabel==='退場'&&period(e)===1)],['AM',sum(q,e=>e.type==='penalty'&&e.penaltyLabel==='退場'&&period(e)===2)]])if(n)cell(t,c+r,n);
 }
 return {records:ev,unclassified:sum(sh,e=>!Object.hasOwn(columns,category(e)))};
}
root.HBReports={timelineRow,normalizeTimeline,summarize,category};
if(typeof document==='undefined')return;
const mode=document.body.dataset.mode;let template;
const $=id=>document.getElementById(id);
const read=()=>{try{return JSON.parse(localStorage.getItem(key)||'null')||{events:[],teams:{}}}catch{return {events:[],teams:{}}}};
function draw(s,markers={}){
 const table=document.createElement('table');table.className='sheet '+mode;
 const colgroup=document.createElement('colgroup');
 for(let c=1;c<=s.cols;c++){let el=document.createElement('col');let w=s.widths[c]|| (mode==='timeline'?35:44);if(mode==='timeline'&&c>=4)w=Math.max(44,w);el.style.width=w+'px';colgroup.append(el)}table.append(colgroup);
 const body=document.createElement('tbody'),anchors=new Map(),covered=new Set();
 for(const [r,c,rr,cc] of s.merges){anchors.set(H.addr(r,c),[rr-r+1,cc-c+1]);for(let y=r;y<=rr;y++)for(let x=c;x<=cc;x++)if(y!==r||x!==c)covered.add(H.addr(y,x))}
 const engine=new H.Engine({sheets:[s]});
 for(let r=1;r<=s.rows;r++){const tr=document.createElement('tr');tr.style.height=Math.max(12,Math.round((s.heights[r]||20)*.83))+'px';
 for(let c=1;c<=s.cols;c++){let a=H.addr(r,c);if(covered.has(a))continue;let td=document.createElement('td');td.dataset.ref=a;let m=anchors.get(a);if(m){td.rowSpan=m[0];td.colSpan=m[1]}let st=s.styleDefs[s.styles[a]]||{};for(let k of ['top','right','bottom','left'])if(st[k])td.style['border'+k[0].toUpperCase()+k.slice(1)]=st[k][0]+'px solid '+st[k][1];td.style.fontSize=Math.min(13,st.size||10)+'px';td.style.fontWeight=st.bold?'bold':'normal';td.style.textAlign=['left','right','center'].includes(st.align)?st.align:'center';td.style.color=st.fg||'#161616';if(st.bg)td.style.backgroundColor=st.bg;
 const v=engine.get(s.name,a);td.textContent=H.isErr(v)?(v.error==='#DIV/0!'?'—':v.error):H.format(v,st.fmt||'');if(markers[a])td.className='event '+(markers[a]==='B'?'b':'a');if(mode==='timeline'&&a==='A1'){let grid=document.createElement('div');grid.style.cssText='display:grid;grid-template-columns:repeat(3,1fr);font-size:10px;border:1px solid #555';for(let i=1;i<=9;i++){let span=document.createElement('span');span.textContent=i;span.style.border='1px solid #555';grid.append(span)}td.append(grid)}
 tr.append(td)}body.append(tr)}table.append(body);$('sheet').replaceChildren(table)
}
function detail(records){
 if(mode!=='timeline'){$('details').replaceChildren();return}
 const table=document.createElement('table');table.className='eventlog';let head=document.createElement('tr');for(let v of ['時間','チーム','背番号','選手','結果','攻撃','分類','地点','コース']){let th=document.createElement('th');th.textContent=v;head.append(th)}table.append(head);
 for(let e of records){let tr=document.createElement('tr');for(let v of [mmss(e),e.playerTeam,e.playerNumber,e.playerName,e.penaltyLabel||names[e.type]||e.type,e.attack,e.type==='turnover'?e.missCategory:category(e),e.shotOrigin,e.shotZone]){let td=document.createElement('td');td.textContent=clean(v);tr.append(td)}table.append(tr)}$('details').replaceChildren(table)
}
function render(){if(!template)return;const s=read(),t=JSON.parse(JSON.stringify(template)),f=$('filter').value;
 const result=mode==='timeline'?normalizeTimeline(t,s,Number(f)):summarize(t,s,f);
 draw(t,result.markers);detail(result.records);$('status').textContent=result.records.length+'件のプレー記録';$('note').textContent=mode==='summary'?'分析画面から入力したプレーのみ集計。シュート未分類 '+result.unclassified+'件はチーム集計に含みますが、個人の分類別欄には含めません。':'分析画面から入力したプレーを分単位で表示。表の下に全件の詳細を表示します。元の公式記録の仮データは対象外です。';
 if(mode==='summary'){$('filter').options[0].textContent=teamName(s,'A');$('filter').options[1].textContent=teamName(s,'B')}
}
$('filter').onchange=render;$('print').onclick=()=>window.print();
root.addEventListener('storage',e=>{if(e.key===key)render()});root.addEventListener('focus',render);
fetch(mode+'-template.json').then(r=>{if(!r.ok)throw Error('テンプレートが見つかりません');return r.json()}).then(t=>{template=t;render()}).catch(e=>{$('error').textContent=e.message;$('status').textContent='読み込みエラー'});
})(globalThis);
