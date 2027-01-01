(function(root){
'use strict';
const H=root.HBWorkbook;
const key='handball-reports-v1';
const outcomes=new Set(['goal','save','miss']);
const names={goal:'得点',save:'GKセーブ',miss:'シュートミス',assist:'アシスト',steal:'スティール',turnover:'ミス',teamTurnover:'チームミス',timeout:'タイムアウト',block:'ブロック',seven:'PT獲得',penalty:'罰則',push:'押し込み',shot:'位置記録'};
const eventsOf=s=>(Array.isArray(s.events)?s.events:[]).filter(e=>e&&['A','B'].includes(e.playerTeam)&&e.type&&e.type!=='timeout');
const isTurnover=e=>['turnover','teamTurnover','push'].includes(e.type);
const missLabel=e=>e.type==='push'?'押し込み':e.missCategory||'ミス';
const countsAttack=e=>outcomes.has(e.type)||isTurnover(e);
const periodLabels=["前半","後半","第1延長前半","第1延長後半","第2延長前半","第2延長後半","7mTC"];
const period=e=>[1,2,3,4,5,6,7].includes(Number(e.period))?Number(e.period):1;
const category=e=>e.shotCategory==='PT'?'PT':e.shotCategory==='REB'?'REB':e.attack==='速攻'?'速攻':e.shotCategory||'未分類';
const clean=v=>typeof v==='string'||typeof v==='number'?v:'';
const teamName=(s,t)=>clean(s.teams?.[t]?.name)||t+'チーム';
const sum=(a,p)=>a.filter(p).length;
const goal=(e)=>e.type==='goal';
const penaltyDisplay=v=>v==='退場'?'2分間退場':v==='失格報告書'?'失格（報告書）':v;
const mmss=e=>{let t=Math.max(0,Math.floor(Number(e.elapsedSeconds)||0));return String(Math.floor(t/60)).padStart(2,'0')+':'+String(t%60).padStart(2,'0')};
function cell(s,a,v){s.cells[a]=v}
function timelineRow(e){
 const b=e.playerTeam==='B',cat=category(e);
 if(e.type==='penalty')return b?39:4;
 if(isTurnover(e))return e.attack==='速攻'?(b?29:13):(b?30:14);
 if(e.type==='seven')return b?38:6;
 if(!outcomes.has(e.type))return b?32:12;
 if(e.type==='goal'){const a={PT:6,'速攻':7,'ロング':8,'カットイン':9,'サイド':10,'ポスト':11};let r=a[cat]||12;return b?44-r:r;}
 const a={ロング:15,カットイン:16,サイド:17,ポスト:18,PT:19,速攻:20};let r=a[cat];return r?(b?43-r:r):(b?32:12);
}
const elapsedOf=e=>Math.max(0,Math.floor(Number(e.elapsedSeconds)||0));
function normalizeTimeline(t,s,p,windowStart=0){
 const all=eventsOf(s).filter(e=>period(e)===p),selected=all.filter(e=>{
  const seconds=elapsedOf(e);
  return (windowStart===0?seconds>=0:seconds>windowStart)&&seconds<=windowStart+1800;
 }),markers={},lines=[];
 for(let i=0;i<=30;i++)cell(t,H.addr(21,4+i),windowStart/60+i);
 cell(t,'D1',clean(s.match));cell(t,'D2',clean(s.venue));cell(t,'R2',teamName(s,'A'));cell(t,'AC2',teamName(s,'B'));cell(t,'X2',sum(all,e=>goal(e)&&e.playerTeam==='A'));cell(t,'Z2',sum(all,e=>goal(e)&&e.playerTeam==='B'));cell(t,'Y2','対');cell(t,'A4',teamName(s,'A'));cell(t,'A22',teamName(s,'B'));
 for(let e of selected){
  const r=timelineRow(e),seconds=elapsedOf(e)-windowStart;if(!r)continue;
  const min=Math.floor(seconds/60),a=H.addr(r,4+min),cat=category(e);
  let label=e.type==='teamTurnover'?'チーム':e.penaltyRecipient==='other'?'その他（役員等）':String(e.playerNumber??'–');
  
  if(isTurnover(e))label+=' '+missLabel(e);
  else if(e.type==='penalty')label+=' '+(penaltyDisplay(e.penaltyLabel)||'罰則');
  else if(!outcomes.has(e.type))label+=' '+(names[e.type]||e.type);
  else if(e.type==='save')label+=' GK';
  else if(e.type==='miss')label+=' ×';
  if(outcomes.has(e.type)){
   const shortCourse={'左上枠外':'左上外','上枠外':'上外','右上枠外':'右上外','左枠外':'左外','右枠外':'右外','左枠外（上段）':'左外上','左枠外（中段）':'左外中','左枠外（下段）':'左外下','右枠外（上段）':'右外上','右枠外（中段）':'右外中','右枠外（下段）':'右外下','左ポスト':'左柱','右ポスト':'右柱','左ポスト（上段）':'左柱上','左ポスト（中段）':'左柱中','左ポスト（下段）':'左柱下','右ポスト（上段）':'右柱上','右ポスト（中段）':'右柱中','右ポスト（下段）':'右柱下','クロスバー':'バー','クロスバー（左）':'バー左','クロスバー（中央）':'バー中','クロスバー（右）':'バー右'};
   const course=e.shotZone||shortCourse[e.shotPosition]||e.shotPosition;
   if(course)label+=' 〔'+course+'〕';
  }
  if(outcomes.has(e.type)&&['REB','その他','未分類'].includes(cat))label+=' '+cat;
  markers[a]=e.playerTeam;cell(t,a,(t.cells[a]?t.cells[a]+'\n':'')+label);
  lines.push({cell:a,seconds,team:e.playerTeam,attack:countsAttack(e),label:label+' '+mmss(e)});
 }
 return {records:selected,markers,lines,attacks:{A:sum(selected,e=>e.playerTeam==='A'&&countsAttack(e)),B:sum(selected,e=>e.playerTeam==='B'&&countsAttack(e))}};
}
function summarize(t,s,team){
 const ev=eventsOf(s).filter(e=>e.playerTeam===team),sh=ev.filter(e=>outcomes.has(e.type));
 const p=(r)=>sum(ev,e=>e.type==='goal'&&period(e)===r);
 cell(t,'R3',teamName(s,team));cell(t,'R2',clean(s.match));cell(t,'R3',teamName(s,team)+'　'+clean(s.venue));cell(t,'AC4',p(1));cell(t,'AC5',p(2));cell(t,'AE4',sum(eventsOf(s),e=>goal(e)&&period(e)===1&&e.playerTeam!==team));cell(t,'AE5',sum(eventsOf(s),e=>goal(e)&&period(e)===2&&e.playerTeam!==team));
 for(let i=1;i<=2;i++){
   const z=sh.filter(e=>period(e)===i), miss=sum(ev,e=>period(e)===i&&isTurnover(e));
   cell(t,i===1?'C5':'F5',sum(ev,e=>period(e)===i&&countsAttack(e)));
   cell(t,i===1?'C10':'F10',miss);
   for(let [r,kind] of [[9,'セット'],[10,'速攻'],[11,'PT']]){
    const q=z.filter(e=>kind==='PT'?category(e)==='PT':kind==='速攻'?category(e)!=='PT'&&e.attack==='速攻'&&category(e)!=='REB':category(e)!=='PT'&&(e.attack!=='速攻'||category(e)==='REB'));
    cell(t,(i===1?'R':'AC')+r,q.length);cell(t,(i===1?'U':'AD')+r,sum(q,goal));
   }
 }
 const extended=ev.filter(e=>period(e)>2),allExtended=eventsOf(s).filter(e=>period(e)>2);
 if(allExtended.length){
  cell(t,'Z4',sum(ev,goal));cell(t,'AF4',sum(eventsOf(s),e=>goal(e)&&e.playerTeam!==team));
  cell(t,'I5',sum(ev,countsAttack));cell(t,'I6',sum(ev,goal));cell(t,'I10',sum(ev,isTurnover));
  for(const [r,kind] of [[9,'セット'],[10,'速攻'],[11,'PT']]){
   const q=sh.filter(e=>kind==='PT'?category(e)==='PT':kind==='速攻'?category(e)!=='PT'&&e.attack==='速攻'&&category(e)!=='REB':category(e)!=='PT'&&(e.attack!=='速攻'||category(e)==='REB'));
   cell(t,'AH'+r,q.length);cell(t,'AI'+r,sum(q,goal));
  }
  cell(t,'AH12',sh.length);cell(t,'AI12',sum(sh,goal));
 }
 const extraPeriods=periodLabels.slice(2).map((label,i)=>{const q=extended.filter(e=>period(e)===i+3),shots=q.filter(e=>outcomes.has(e.type));return {label,records:q.length,attacks:sum(q,countsAttack),shots:shots.length,goals:sum(shots,goal),misses:sum(q,isTurnover),saves:sum(shots,e=>e.type==='save'),shotMisses:sum(shots,e=>e.type==='miss'),penalties:sum(q,e=>e.type==='penalty')};});
 const teamMisses=sum(ev,e=>e.type==='teamTurnover'),teamPushes=sum(ev,e=>e.type==='teamTurnover'&&missLabel(e)==='押し込み'),teamPassive=sum(ev,e=>e.type==='teamTurnover'&&missLabel(e)==='パッシブ');
 if(teamMisses){cell(t,'AD36',teamMisses);if(teamMisses-teamPushes)cell(t,'AH36',teamMisses-teamPushes);if(teamPushes)cell(t,'AI36',teamPushes)}
 const staffPenalties=['警告','退場','失格','失格報告書'].map(label=>[penaltyDisplay(label),sum(ev,e=>e.type==='penalty'&&e.penaltyRecipient==='other'&&e.penaltyLabel===label)]);
 const players=(s.teams?.[team]?.players||[]).slice(0,20);
 const columns={ポスト:['C','E'],サイド:['F','H'],ロング:['I','K'],カットイン:['L','N'],REB:['O','Q'],速攻:['R','T'],PT:['Z','AB']};
 for(let j=0;j<20;j++){const player=players[j];if(!player)continue;const r=j+16;cell(t,'A'+r,clean(player.number));cell(t,'B'+r,clean(player.name));const q=ev.filter(e=>!['teamTurnover','timeout'].includes(e.type)&&e.playerNumber!=null&&String(e.playerNumber)===String(player.number)),shots=q.filter(e=>outcomes.has(e.type));
  for(const [k,[a,b]] of Object.entries(columns)){const f=shots.filter(e=>category(e)===k);if(f.length){cell(t,a+r,f.length);cell(t,b+r,sum(f,goal))}}
  const missed=q.filter(isTurnover),col=e=>missLabel(e)==='押し込み'?'AI':['ライン','ラインクロス'].includes(missLabel(e))?'AE':['オーバー','オーバーステップ','オーバータイム'].includes(missLabel(e))?'AF':['パス','キャッチ'].includes(missLabel(e))?'AG':'AH';
  for(let c of ['AE','AF','AG','AH','AI']){let n=sum(missed,e=>col(e)===c);if(n)cell(t,c+r,n)}
  if(missed.length)cell(t,'AD'+r,missed.length);
  for(let [c,n] of [['Y',sum(q,e=>e.type==='seven')],['AJ',sum(q,e=>e.type==='penalty'&&e.penaltyLabel==='警告'&&period(e)===1)],['AK',sum(q,e=>e.type==='penalty'&&e.penaltyLabel==='警告'&&period(e)===2)],['AL',sum(q,e=>e.type==='penalty'&&e.penaltyLabel==='退場'&&period(e)===1)],['AM',sum(q,e=>e.type==='penalty'&&e.penaltyLabel==='退場'&&period(e)===2)]])if(n)cell(t,c+r,n);
 }
 const faced=eventsOf(s).filter(e=>e.playerTeam!==team&&['goal','save'].includes(e.type));
 return {records:ev,extraPeriods,teamPushes,teamPassive,staffPenalties,unclassified:sum(sh,e=>!Object.hasOwn(columns,category(e))),teamMisses,attacks:sum(ev,countsAttack),saves:sum(faced,e=>e.type==='save'),onTarget:faced.length,ownSaved:sum(sh,e=>e.type==='save'),ownMiss:sum(sh,e=>e.type==='miss'),disqualifications:sum(ev,e=>e.type==='penalty'&&String(e.penaltyLabel||'').startsWith('失格'))};
}
root.HBReports={timelineRow,normalizeTimeline,summarize,category,countsAttack,eventsOf};
if(typeof document==='undefined')return;
const mode=document.body.dataset.mode;let template;
const $=id=>document.getElementById(id);
const read=()=>{try{return JSON.parse(localStorage.getItem(key)||'null')||{events:[],teams:{}}}catch{return {events:[],teams:{}}}};
function draw(s,markers={},lines=[]){
 const table=document.createElement('table');table.className='sheet '+mode;
 const colgroup=document.createElement('colgroup');
 for(let c=1;c<=s.cols;c++){let el=document.createElement('col');let w=s.widths[c]|| (mode==='timeline'?35:44);if(mode==='timeline'&&c>=4)w=Math.max(44,w);el.style.width=w+'px';colgroup.append(el)}table.append(colgroup);
 const body=document.createElement('tbody'),anchors=new Map(),covered=new Set();
 for(const [r,c,rr,cc] of s.merges){anchors.set(H.addr(r,c),[rr-r+1,cc-c+1]);for(let y=r;y<=rr;y++)for(let x=c;x<=cc;x++)if(y!==r||x!==c)covered.add(H.addr(y,x))}
 const engine=new H.Engine({sheets:[s]});
 for(let r=1;r<=s.rows;r++){const tr=document.createElement('tr');tr.style.height=Math.max(12,Math.round((s.heights[r]||20)*.83))+'px';
 for(let c=1;c<=s.cols;c++){let a=H.addr(r,c);if(covered.has(a))continue;let td=document.createElement('td');td.dataset.ref=a;let m=anchors.get(a);if(m){td.rowSpan=m[0];td.colSpan=m[1]}let st=s.styleDefs[s.styles[a]]||{};for(let k of ['top','right','bottom','left'])if(st[k])td.style['border'+k[0].toUpperCase()+k.slice(1)]=st[k][0]+'px solid '+st[k][1];td.style.fontSize=Math.min(13,st.size||10)+'px';td.style.fontWeight=st.bold?'bold':'normal';td.style.textAlign=['left','right','center'].includes(st.align)?st.align:'center';td.style.color=st.fg||'#161616';if(st.bg)td.style.backgroundColor=st.bg;
 const v=engine.get(s.name,a);td.textContent=H.isErr(v)?(v.error==='#DIV/0!'?'—':v.error):H.format(v,st.fmt||'');if(markers[a])td.className='event '+(markers[a]==='B'?'b':'a');if(mode==='timeline'&&a==='A1'){let grid=document.createElement('div');grid.style.cssText='display:grid;grid-template-columns:repeat(3,1fr);font-size:10px;border:1px solid #555';for(let i=1;i<=9;i++){let span=document.createElement('span');span.textContent=i;span.style.border='1px solid #555';grid.append(span)}td.append(grid)}
 tr.append(td)}body.append(tr)}table.append(body);$('sheet').replaceChildren(table);if(mode==='timeline'){const panel=document.createElement('div');panel.className='attack-lines';$('sheet').append(panel);const redraw=()=>drawLines(table,panel,lines);redraw();if(typeof ResizeObserver!=='undefined'){if(root.hbLineObserver)root.hbLineObserver.disconnect();root.hbLineObserver=new ResizeObserver(redraw);root.hbLineObserver.observe(table)}}
}
function drawLines(table,panel,lines){
 panel.replaceChildren();const base=table.getBoundingClientRect(),axis=table.querySelector('[data-ref="D21"]');if(!axis||!base.width)return;
 const timeline=axis.getBoundingClientRect(),seen=new Map();
 for(const l of lines){
  const anchor=table.querySelector('[data-ref="'+l.cell+'"]'),minute=Math.floor(l.seconds/60);
  const mark=table.querySelector('[data-ref="'+H.addr(21,4+minute)+'"]');if(!anchor||!mark)continue;
  const m=mark.getBoundingClientRect(),next=table.querySelector('[data-ref="'+H.addr(21,Math.min(34,5+minute))+'"]')?.getBoundingClientRect()||m;
  const x=m.left+m.width/2+(next.left+next.width/2-m.left-m.width/2)*(l.seconds%60/60);
  const k=l.team+'-'+l.seconds,n=seen.get(k)||0;seen.set(k,n+1);
  const r=anchor.getBoundingClientRect(),from=l.team==='A'?r.bottom:r.top,to=l.team==='A'?timeline.top:timeline.bottom;
  const line=document.createElement('div');line.className='attack-bar '+(l.team==='B'?'bar-b':'bar-a')+(l.attack?'':' bar-no-count');line.dataset.attack=String(l.attack);line.dataset.team=l.team;line.title=l.label;
  line.style.cssText='left:'+(x-base.left+(n%5)*2)+'px;top:'+(Math.min(from,to)-base.top)+'px;height:'+Math.max(1,Math.abs(to-from))+'px';panel.append(line);
 }
}
function detail(records){
 if(mode!=='timeline'){$('details').replaceChildren();return}
 const table=document.createElement('table');table.className='eventlog';let head=document.createElement('tr');for(let v of ['時間','チーム','背番号','選手','結果','攻撃','分類','地点','コース']){let th=document.createElement('th');th.textContent=v;head.append(th)}table.append(head);
 for(let e of records){let tr=document.createElement('tr');for(let v of [mmss(e),e.playerTeam,e.playerNumber,e.playerName,penaltyDisplay(e.penaltyLabel)||names[e.type]||e.type,e.attack,isTurnover(e)?missLabel(e):category(e),e.shotOrigin?(e.shotOrigin+(e.shotDistance?'（'+e.shotDistance+'）':'')):'',e.shotPosition?(e.shotPosition+(e.shotZone?'（'+e.shotZone+'番）':'')):(e.shotZone||'')]){let td=document.createElement('td');td.textContent=clean(v);tr.append(td)}table.append(tr)}$('details').replaceChildren(table)
}
function render(){if(!template)return;const s=read(),t=JSON.parse(JSON.stringify(template)),f=$('filter').value;
 let start=0;
 if(mode==='timeline'&&$('timeWindow')){
  const picker=$('timeWindow'),last=Math.max(0,...eventsOf(s).filter(e=>period(e)===Number(f)).map(elapsedOf));
  const count=Math.max(1,Math.ceil(last/1800));
  const old=Number(picker.value)||0;
  picker.replaceChildren();for(let i=0;i<count;i++){const opt=document.createElement('option');opt.value=String(i*1800);opt.textContent=(i*30)+'〜'+((i+1)*30)+'分';picker.append(opt)}
  start=Math.min(old,(count-1)*1800);picker.value=String(start);$('timeWindowLabel').hidden=count===1;
 }
 const result=mode==='timeline'?normalizeTimeline(t,s,Number(f),start):summarize(t,s,f);
 draw(t,result.markers,result.lines);detail(result.records);$('status').textContent=result.records.length+'件のプレー記録'+(mode==='timeline'?' ｜ 攻撃 A '+result.attacks.A+'回 / B '+result.attacks.B+'回':' ｜ 攻撃 '+result.attacks+'回');$('note').textContent=mode==='summary'?'分析画面から入力したプレーのみ集計。シュート未分類 '+result.unclassified+'件はチーム集計に含みますが、個人の分類別欄には含めません。':'分析画面から入力したプレーを分単位で表示。実線は攻撃回数、破線は罰則など（攻撃回数に含めない）。タイムアウトは公式記録用紙だけに反映します。元の公式記録の仮データは対象外です。'+(mode==='timeline'&&!$('timeWindowLabel')?.hidden?'　30分を超える記録は表示時間で切り替えられます。':'');
 if(mode==='summary'){$('filter').options[0].textContent=teamName(s,'A');$('filter').options[1].textContent=teamName(s,'B');const box=document.createElement('div');box.className='report-extra';const h=document.createElement('h2');h.textContent='補足集計';box.append(h);const table=document.createElement('table');table.className='eventlog';for(const [label,v] of [['チームのターンオーバー',result.teamMisses],['チームの押し込み',result.teamPushes],['チームのパッシブ',result.teamPassive],...result.staffPenalties.map(([label,n])=>['その他（役員等） '+label,n]),['シュート失敗（GKセーブ）',result.ownSaved],['シュートミス',result.ownMiss],['GKセーブ数（相手シュート）',result.saves],['GKセーブ率',result.onTarget?(100*result.saves/result.onTarget).toFixed(1)+'%':'—'],['失格',result.disqualifications]]){const tr=document.createElement('tr');for(const x of [label,v]){const td=document.createElement('td');td.textContent=x;tr.append(td)}table.append(tr)}box.append(table);if(result.extraPeriods.some(p=>p.records)){const title=document.createElement('h2');title.textContent='延長・7mTC 区分別集計';box.append(title);const extraTable=document.createElement('table');extraTable.className='eventlog';for(const row of [['試合期','攻撃','シュート','得点','ターンオーバー','GKセーブ','シュートミス','罰則'],...result.extraPeriods.map(p=>[p.label,p.attacks,p.shots,p.goals,p.misses,p.saves,p.shotMisses,p.penalties])]){const tr=document.createElement('tr');for(const v of row){const td=document.createElement('td');td.textContent=v;tr.append(td)}extraTable.append(tr)}box.append(extraTable);const note=document.createElement('p');note.textContent='全体欄は延長・7mTCも含む現行の集計方式です。前半・後半欄とは別に表示します。';box.append(note)}$('details').replaceChildren(box)}
}
$('filter').onchange=()=>{if($('timeWindow'))$('timeWindow').value='0';render()};if($('timeWindow'))$('timeWindow').onchange=render;$('print').onclick=()=>window.print();
root.addEventListener('storage',e=>{if(e.key===key)render()});root.addEventListener('focus',render);
fetch(mode+'-template.json').then(r=>{if(!r.ok)throw Error('テンプレートが見つかりません');return r.json()}).then(t=>{template=t;render()}).catch(e=>{$('error').textContent=e.message;$('status').textContent='読み込みエラー'});
})(globalThis);
