(function(){
'use strict';
const H=globalThis.HBWorkbook;let data,engine,sheetIndex=0,range=[1,1,53,16],selected='A1',changes={},synced={},loading=null,selectedPeriod='前半';
const $w=id=>document.getElementById(id), make=(tag,text)=>{const e=document.createElement(tag);if(text!==undefined)e.textContent=text;return e};
const STORAGE='handball-workbook-v2';
let selectionEnd=null,selectionContext='',dragging=false,editor=null,undoStack=[],redoStack=[],manualApplying=false;
let appearance={cells:{},cols:{},rows:{}},zoom=100,clipboardMemory=null,resizeDrag=null,combinedFirst=true,virtualRows=null,virtualFrame=0;
const firstBlocks=[[1,1,1083,58,'試合情報とサイン用①印刷']];
const ranges=[[[1,1,50,16,'試合情報・選手'],[53,1,105,18,'チーム・選手マスター'],[554,28,609,58,'公式記録用紙']],[[1,1,55,33,'記録入力'],[55,1,110,33,'記録入力（続き）'],[110,1,165,33,'記録入力（続き）'],[189,107,243,136,'重ね印刷']],[[1,1,55,31,'公式記録用紙']],[[1,1,66,31,'ランニングスコア']],[[1,1,66,31,'ランニングスコア2']]];
const style=document.createElement('style');style.textContent=`
#hbWorkbook[hidden]{display:none!important}#hbWorkbook{position:fixed;inset:0;z-index:10000;background:#fff;color:#172033;display:flex;flex-direction:column;font-family:-apple-system,BlinkMacSystemFont,'Helvetica Neue',sans-serif;text-align:left}
#hbWorkbook *{box-sizing:border-box}#hbWorkbook button{border:1px solid #cbd5e1;background:#fff;padding:7px 10px;border-radius:5px;white-space:nowrap;font-size:13px}#hbWorkbook button.hb-primary{background:#1769aa;color:#fff;border-color:#1769aa}#hbWorkbook button:disabled{opacity:.45;cursor:not-allowed}#hbWorkbook input,#hbWorkbook select{border:1px solid #bac8d6;background:#fff;padding:5px 6px;font-size:13px;border-radius:4px;min-width:0}
.hb-head{background:#123b63;color:#fff;display:flex;align-items:center;gap:8px;padding:11px 14px;flex-wrap:wrap}.hb-head strong{font-size:17px;margin-right:auto}.hb-tools,.hb-formula,.hb-nav{padding:8px 12px;display:flex;align-items:center;flex-wrap:wrap;gap:6px;background:#f6f8fa;border-bottom:1px solid #d6dee8}.hb-tools small{font-size:12px;color:#475569}.hb-formula{flex-wrap:nowrap}.hb-formula #hbFormula{flex:1}.hb-formula #hbAddress{width:75px}.hb-nav{font-size:12px}.hb-nav #hbRange{width:130px}.hb-sheet-scroll{flex:1;overflow:auto;min-height:0;background:#fff;overscroll-behavior:contain}.hb-grid{border-collapse:collapse;table-layout:fixed;width:max-content;font-size:13px;background:white}.hb-grid td,.hb-grid th{padding:1px 3px;overflow:hidden;white-space:pre;box-sizing:border-box;border:1px solid #dbe2e7;line-height:1.15;text-align:left;min-width:0;font-weight:400}.hb-grid th{background:#eef2f5;color:#526273;text-align:center;font-size:11px;position:sticky;z-index:1;top:0}.hb-grid tbody th{left:0;top:auto}.hb-grid td[data-ref]{cursor:cell;outline:none;max-width:190px}.hb-grid td.hb-cell-active{outline:2px solid #1769aa;outline-offset:-2px;background-image:linear-gradient(#1769aa16,#1769aa16)!important;position:relative}.hb-grid td.hb-error{color:#b91c1c!important}.hb-grid td.hb-formula-cell{color:#43586b}.hb-tabs{display:flex;overflow-x:auto;background:#edf2f6;border-top:1px solid #ccd7e2;padding:5px 8px;gap:3px}.hb-tabs button[aria-selected=true]{background:white;color:#123b63;border-bottom:3px solid #1769aa;font-weight:800}.hb-status{padding:6px 12px;color:#475569;font-size:12px;min-height:26px;background:#f8fafc}.hb-cell-visible{white-space:normal!important;overflow-wrap:anywhere}.hb-open-button{margin-top:0;font-weight:bold;background:#fff;color:#123b63;border-radius:8px;padding:8px 14px}.hb-optional-upload{display:none}
#hbWorkbook .hb-edit-tools{background:#fff;gap:6px;padding:7px 12px}.hb-edit-tools .hb-group{display:flex;gap:4px;align-items:center}.hb-edit-tools .hb-group+.hb-group{border-left:1px solid #d6dee8;padding-left:8px}.hb-edit-tools small{color:#536679;font-size:11px}.hb-grid{user-select:none;-webkit-user-select:none}.hb-grid thead th{position:sticky;top:0;z-index:3}.hb-grid tbody th{position:sticky;left:0;z-index:2}.hb-grid thead th:first-child{left:0;z-index:4}.hb-grid td.hb-cell-range{box-shadow:inset 0 0 0 1000px #2476bd22}.hb-grid td.hb-cell-active{box-shadow:none}.hb-grid th.hb-selected-header{background:#d3e7fa;color:#123b63;font-weight:bold}.hb-inline-editor{position:fixed;z-index:10002;box-shadow:0 3px 12px #17203326;border:2px solid #1769aa!important;border-radius:0!important;padding:3px 5px!important;outline:0;min-height:26px}.hb-formula span{font-style:italic;color:#536679}.hb-status{display:flex;justify-content:space-between}
.hb-format-bar{display:flex;align-items:center;gap:6px;flex-wrap:wrap;padding:6px 12px;border-bottom:1px solid #d6dee8;background:#f8fafc;font-size:12px}.hb-format-bar[hidden]{display:none!important}.hb-format-bar label{display:flex;align-items:center;gap:4px}.hb-format-bar input[type=color]{width:27px;height:26px;padding:2px!important;cursor:pointer}.hb-format-bar button[aria-pressed=true]{background:#e2effb!important;border-color:#1769aa!important;color:#123b63}.hb-zoom{margin-left:auto;display:flex;align-items:center;gap:4px}.hb-resize-col,.hb-resize-row{position:absolute;z-index:5;touch-action:none}.hb-resize-col{right:0;top:0;bottom:0;width:7px;cursor:col-resize}.hb-resize-row{left:0;right:0;bottom:0;height:7px;cursor:row-resize}.hb-resize-col:hover,.hb-resize-row:hover{background:#1769aa77}.hb-grid td.hb-cell-active{background-image:linear-gradient(#1769aa16,#1769aa16)!important;background-blend-mode:normal}.hb-grid td.hb-cell-range{box-shadow:inset 0 0 0 1000px #2476bd18}.hb-grid td[data-ref]{max-width:none}.hb-grid td.hb-cell-visible{white-space:normal!important}
 .hb-sheet-combined{background:#f4f7fa;padding:0 0 12px}.hb-sheet-part{width:max-content;min-width:100%;padding-bottom:12px;background:#fff}.hb-sheet-part-title{position:sticky;left:0;width:max-content;padding:9px 12px;color:#123b63;font-weight:700;font-size:13px;background:#fff;border-bottom:1px solid #dbe2e7}.hb-sheet-part+.hb-sheet-part{margin-top:12px}.hb-sheet-part .hb-grid th{scroll-margin-top:4px}.hb-sheet-part .hb-grid td{scroll-margin-top:26px}#hbWorkbook #hbPrev[hidden],#hbWorkbook #hbNext[hidden]{display:none!important}
.hb-sheet-full{overflow-anchor:none;scrollbar-gutter:stable}.hb-virtual-spacer{width:1px;pointer-events:none}.hb-grid-virtual td,.hb-grid-virtual th{padding:0!important}.hb-grid-virtual thead th{height:24px;line-height:22px}.hb-virtual-cell-text{box-sizing:border-box;overflow:hidden;padding:0 3px;white-space:pre;line-height:1.15;width:100%;min-width:0}.hb-grid-virtual tbody th{overflow:hidden}
#hbMasterTip{padding:7px 12px;background:#eef7ff;border-bottom:1px solid #c5daf0;display:flex;align-items:center;gap:10px;flex-wrap:wrap;color:#174f82;font-size:12px}#hbMasterTip[hidden]{display:none!important}#hbMasterTip button{font-weight:700}.hb-legend-player,.hb-legend-officer{padding:5px 8px;border-radius:4px;font-weight:750;white-space:nowrap}.hb-legend-player{background:#fff2bd;color:#6d4d03}.hb-legend-officer{background:#cbeeff;color:#07527c}.hb-legend-help{color:#536679}.hb-grid td.hb-master-player{border-color:#dfd4a7}.hb-grid td.hb-master-officer{border-color:#b9dced}.hb-grid td.hb-master-helper{background:#eef1f4!important;color:#788593!important;cursor:default!important}.hb-grid td.hb-master-heading{font-weight:750!important;font-size:12px!important;color:#172033!important}.hb-grid td.hb-master-index{color:#778497}.hb-grid td.hb-master-role{color:#174f82;font-weight:600}#hbRosterDialog[hidden]{display:none!important}#hbRosterDialog{position:fixed;inset:0;z-index:10020;background:#10263c99;display:flex;align-items:center;justify-content:center;padding:16px;color:#172033;font-family:-apple-system,BlinkMacSystemFont,'Helvetica Neue',sans-serif;text-align:left}#hbRosterDialog *{box-sizing:border-box}#hbRosterDialog .hb-roster-panel{width:min(1120px,100%);height:min(92vh,850px);background:#fff;border-radius:14px;display:flex;flex-direction:column;box-shadow:0 12px 45px #08172755;overflow:hidden}#hbRosterDialog .hb-roster-head,#hbRosterDialog .hb-roster-footer{padding:12px 18px;display:flex;gap:10px;align-items:center;flex-wrap:wrap;background:#f7f9fb;border-bottom:1px solid #dae2ea}#hbRosterDialog .hb-roster-head strong{font-size:18px;margin-right:auto}#hbRosterDialog button{border:1px solid #b9c9d8;border-radius:7px;background:#fff;color:#173b60;font-size:13px;padding:8px 12px;cursor:pointer}#hbRosterDialog button[hidden]{display:none!important}#hbRosterDialog button.hb-primary{background:#1769aa;color:white;border-color:#1769aa;font-weight:700}#hbRosterDialog .hb-roster-body{overflow:auto;flex:1;min-height:0;padding:14px 18px}#hbRosterDialog .hb-roster-teams{display:grid;grid-template-columns:1fr 1fr;gap:16px}#hbRosterDialog .hb-roster-team{border:1px solid #dae2ea;border-radius:10px;overflow:hidden;min-width:0}#hbRosterDialog .hb-roster-title{padding:10px 12px;background:#e9f3fb;color:#174f82;font-size:15px;font-weight:750;display:flex;justify-content:space-between}#hbRosterDialog .hb-roster-team[data-team=B] .hb-roster-title{background:#fff0ef;color:#9b3434}#hbRosterDialog .hb-roster-info{display:grid;gap:7px;padding:10px 12px}#hbRosterDialog .hb-roster-info label{display:grid;grid-template-columns:85px 1fr;align-items:center;gap:6px;font-size:12px;font-weight:600}#hbRosterDialog input,#hbRosterDialog select{display:block;width:100%;min-width:0;border:1px solid #bdcbd7;border-radius:5px;padding:7px 8px;font-size:14px;background:white;color:#172033}#hbRosterDialog input:focus,#hbRosterDialog select:focus{outline:2px solid #1769aa55;border-color:#1769aa}#hbRosterDialog .hb-roster-table{width:100%;border-collapse:collapse;table-layout:fixed;font-size:12px}#hbRosterDialog .hb-roster-table th{padding:6px 4px;background:#f0f4f8;color:#4c6176;text-align:left}#hbRosterDialog .hb-roster-table td{padding:4px 5px;border-bottom:1px solid #e7edf2}#hbRosterDialog .hb-roster-table th:nth-child(1){width:35px;text-align:center}#hbRosterDialog .hb-roster-table th:nth-child(2){width:70px}#hbRosterDialog .hb-roster-table th:nth-child(4){width:52px;text-align:center}#hbRosterDialog .hb-roster-table td:first-child{text-align:center;color:#77889b}#hbRosterDialog input[type=checkbox]{width:18px;height:18px;margin:auto;accent-color:#1769aa}#hbRosterDialog .hb-roster-footer{border-top:1px solid #dae2ea;border-bottom:0;justify-content:flex-end}#hbRosterDialog .hb-roster-message{font-size:12px;color:#963b29;flex:1;white-space:pre-wrap}#hbRosterDialog .hb-roster-help{margin:0 0 12px;color:#536679;font-size:13px}#hbRosterDialog .hb-roster-count{font-size:12px;font-weight:500}#hbRosterDialog .hb-roster-officials{padding:12px;display:grid;gap:6px;border-top:1px solid #dae2ea;background:#f7fafc}#hbRosterDialog .hb-roster-officials strong{font-size:13px;color:#173b60}#hbRosterDialog .hb-official-row{display:grid;grid-template-columns:66px 1fr;align-items:center;gap:8px;font-size:12px}#hbRosterDialog .hb-roster-officials details{font-size:12px;color:#536679}#hbRosterDialog .hb-roster-officials details .hb-official-row{margin-top:6px}#hbRosterDialog .hb-roster-officials summary{cursor:pointer}@media(max-width:720px){#hbRosterDialog{padding:0}#hbRosterDialog .hb-roster-panel{border-radius:0;height:100dvh}#hbRosterDialog .hb-roster-teams{grid-template-columns:1fr}#hbRosterDialog .hb-roster-body{padding:10px}#hbRosterDialog .hb-roster-head,#hbRosterDialog .hb-roster-footer{padding:10px}}@media print{#hbRosterDialog,#hbMasterTip{display:none!important}}
@media print{.hb-sheet-part-title,.hb-format-bar,.hb-resize-col,.hb-resize-row,.hb-edit-tools,.hb-inline-editor{display:none!important}.hb-grid td.hb-cell-range{box-shadow:none!important}body>*{display:none!important}body>#hbWorkbook{display:block!important;position:static;overflow:visible;background:#fff}.hb-head,.hb-tools,.hb-formula,.hb-nav,.hb-tabs,.hb-status,.hb-grid th{display:none!important}.hb-sheet-scroll{overflow:visible}.hb-grid{font-size:9px;print-color-adjust:exact;-webkit-print-color-adjust:exact}.hb-grid td{outline:none!important}.hb-grid td.hb-cell-active{background:transparent!important}@page{size:landscape;margin:7mm}}
`;document.head.append(style);
const opener=make('button','記録用紙・Excel編集');opener.className='hb-open-button';opener.type='button';(document.querySelector('header nav')||document.querySelector('header'))?.appendChild(opener);
const section=make('section');section.id='hbWorkbook';section.hidden=true;section.setAttribute('aria-label','試合記録用紙の編集');section.innerHTML=`<div class="hb-head"><strong>試合記録用紙</strong><button id="hbClose" type="button">分析画面に戻る</button></div><div class="hb-tools"><button class="hb-primary" id="hbQuickRoster">選手・役員をまとめて登録</button><button id="hbApply">選手登録を分析に反映</button><button id="hbSync">分析画面と再同期</button><button id="hbExport">Excel出力（簡易）</button><button id="hbPrint">表示範囲を印刷</button><small>分析の記録は自動反映・入力はこのブラウザに保存</small></div><div class="hb-tools hb-edit-tools"><div class="hb-group"><button id="hbEditCell">セル編集</button><button id="hbCopy">コピー</button><button id="hbPaste">貼り付け</button><button id="hbDelete">クリア</button></div><div class="hb-group"><button id="hbUndo" disabled>↶ 元に戻す</button><button id="hbRedo" disabled>↷ やり直す</button></div><div class="hb-group"><button id="hbFillDown" title="範囲の先頭行を下へコピー（数式は相対参照を調整）">下へコピー</button><button id="hbStyleToggle" aria-expanded="false">書式 ▾</button></div></div><div class="hb-format-bar" id="hbFormatBar" hidden><label>サイズ <select id="hbFontSize" aria-label="文字サイズ"><option value="">選択</option><option>8</option><option>9</option><option>10</option><option>11</option><option>12</option><option>14</option><option>16</option><option>18</option><option>20</option><option>24</option></select></label><button id="hbBold" aria-label="太字" title="太字"><b>B</b></button><button id="hbItalic" aria-label="斜体" title="斜体"><i>I</i></button><label>文字色 <input id="hbFontColor" type="color" value="#172033"></label><label>背景色 <input id="hbFillColor" type="color" value="#ffffff"></label><select id="hbAlign" aria-label="配置"><option value="">配置</option><option value="left">左揃え</option><option value="center">中央揃え</option><option value="right">右揃え</option></select><button id="hbWrap">折り返し</button><select id="hbBorder" aria-label="罫線"><option value="">罫線</option><option value="all">格子</option><option value="outer">外枠</option><option value="none">なし</option></select><button id="hbStyleReset">元の書式</button></div><div class="hb-formula"><input id="hbAddress" aria-label="セル番地" value="A1"><span>fx</span><input id="hbFormula" aria-label="セル値・数式" placeholder="セルを選択して直接入力"><button id="hbCommit">入力</button></div><div class="hb-nav"><select id="hbPreset" aria-label="表示範囲"></select><button id="hbPrev">前の行</button><button id="hbNext">次の行</button><input id="hbRange" aria-label="セル範囲" placeholder="A1:P50"><button id="hbGo">移動</button><label><input id="hbHidden" type="checkbox"><span id="hbHiddenLabel">非表示列も表示</span></label><label class="hb-zoom">表示倍率 <select id="hbZoom" aria-label="表示倍率"><option value="60">60%</option><option value="75">75%</option><option value="90">90%</option><option value="100" selected>100%</option><option value="125">125%</option><option value="150">150%</option></select></label></div><div class="hb-master-tip" id="hbMasterTip" hidden><span class="hb-legend-player">黄色｜選手名簿</span><span class="hb-legend-officer">青｜役員名簿</span><span class="hb-legend-help">氏名・背番号を入力。自動計算列は編集不要。</span><button id="hbMasterOpen" type="button">まとめて登録</button></div><div class="hb-sheet-scroll" id="hbGrid" tabindex="0" aria-label="編集可能な記録用紙"></div><div class="hb-tabs" id="hbTabs" role="tablist"></div><div class="hb-status" id="hbStatus" role="status">読み込み中…</div>`;document.body.append(section);
const status=t=>$w('hbStatus').textContent=t;const grid=$w('hbGrid');
const curr=()=>data.sheets[sheetIndex],name=()=>curr().name;
function archiveSnapshot(){if(!engine)return null;return JSON.parse(JSON.stringify({version:2,changes,synced,appearance,events:state.events,remaining:state.remaining,duration:matchDuration,timerFractionMs,shotPoints,reportPeriod:document.getElementById('reportPeriod')?.value}));}
function store(){try{localStorage.setItem(STORAGE,JSON.stringify(archiveSnapshot()));return true}catch(e){status('ブラウザに保存できませんでした。Excel出力で控えを保存してください。');return false}}
function applyChange(i,a,v){if(engine&&!manualApplying){undoStack=[];redoStack=[];updateHistoryButtons()}const s=data.sheets[i];const key=i+'!'+a;changes[key]=v; if(v===null||v==='')delete s.cells[a];else s.cells[a]=v}
function saveChanges(){engine.reset();refreshAnalysis();return store()}
async function init(){if(engine)return;if(loading)return loading;loading=(async()=>{
if(!H)throw Error('計算機能の読み込みに失敗しました。');
const get=async path=>{let r=await fetch('publish-workbook/'+path);if(!r.ok)throw Error('記録用紙の読み込みに失敗しました。');return r.json()};
data=await get('manifest.json');
await Promise.all(data.sheets.map(async sheet=>{sheet.cells={};sheet.styles={};const parts=await Promise.all(sheet.parts.map(get));for(let part of parts)for(let [a,v,st] of part){if(v!==null)sheet.cells[a]=v;if(st)sheet.styles[a]=st}}));
try{const saved=JSON.parse(localStorage.getItem(STORAGE)||'null');if(saved?.version===2){for(let[k,v]of Object.entries(saved.changes||{})){const m=/^([0-4])!([A-Z]+\d+)$/.exec(k);if(m&&(v===null||typeof v==='string'||typeof v==='number'||typeof v==='boolean'))applyChange(+m[1],m[2],v)}synced=saved.synced||{};appearance=readAppearance(saved.appearance);state.events=Array.isArray(saved.events)?saved.events:[];if(Number.isFinite(saved.remaining))state.remaining=saved.remaining;if(Number.isFinite(saved.duration))matchDuration=saved.duration;if(Number.isFinite(saved.timerFractionMs)&&saved.timerFractionMs>=0&&saved.timerFractionMs<1000)timerFractionMs=saved.timerFractionMs;shotPoints=Array.isArray(saved.shotPoints)?saved.shotPoints:[];if(['1','2','3','4','5','6','7'].includes(saved.reportPeriod))document.getElementById('reportPeriod').value=saved.reportPeriod}}catch(e){}
engine=new H.Engine(data);setupTabs();setSheet(0);refreshAnalysis();opener.textContent='記録用紙・Excel編集';})();try{await loading}catch(e){data=null;loading=null;throw e}}
function setupTabs(){let box=$w('hbTabs');box.replaceChildren();data.sheets.forEach((s,i)=>{let b=make('button',s.name);b.type='button';b.setAttribute('role','tab');b.dataset.sheet=i;b.onclick=()=>setSheet(i);box.append(b)})}
function setSheet(i){finishEdit(true);selectionEnd=null;sheetIndex=i;combinedFirst=i===0;$w('hbHiddenLabel').textContent=i===0?'自動計算列も表示（閲覧のみ）':'非表示列も表示';if(i===0)$w('hbHidden').checked=false;$w('hbPrint').textContent=i===0?'公式記録用紙を1枚印刷':'表示範囲を印刷';range=ranges[i][0].slice(0,4);selected=H.addr(range[0],range[1]);$w('hbTabs').querySelectorAll('button').forEach((b,j)=>b.setAttribute('aria-selected',String(i===j)));let preset=$w('hbPreset');preset.replaceChildren();if(i===0){const all=make('option','① 全体表示');all.value='all';preset.append(all);const custom=make('option','指定範囲（全体表示に戻れます）');custom.value='custom';custom.disabled=true;preset.append(custom)}else ranges[i].forEach((r,k)=>{let o=make('option',r[4]);o.value=String(k);preset.append(o)});grid.scrollLeft=grid.scrollTop=0;showRange();grid.scrollLeft=grid.scrollTop=0;status('ダブルクリックでセル編集。ドラッグで範囲選択、Ctrl/Cmd+C・Vでコピー・貼り付け。')}

const masterHelpers=new Set([17,18,26,27]),masterWidth={11:46,12:130,13:105,14:150,15:54,16:65,20:46,21:130,22:105,23:150,24:54,25:85};
function protectedMasterCell(a){const p=H.coords(a);return sheetIndex===0&&p&&p[0]>=54&&masterHelpers.has(p[1])}
function columnVisible(c){return $w('hbHidden').checked||(!curr().widths[c]?.hidden&&!(sheetIndex===0&&masterHelpers.has(c)))}
function displayColumnWidth(c){const original=colWidth(sheetIndex,c),explicit=appearance.cols[sheetIndex+'!'+c]!=null;return sheetIndex===0&&!explicit?Math.max(original,masterWidth[c]||0):original}
function masterDisplay(td,r,c,a,display,raw){
 if(sheetIndex!==0||r<53)return display;const group=c>=11&&c<=16?'player':c>=20&&c<=25?'officer':null;
 if(masterHelpers.has(c)&&r>=54){td.classList.add('hb-master-helper');td.title='自動計算：編集不要';return display}
 if(!group)return display;td.classList.add('hb-master-'+group);
 const override=appearance.cells['0!'+a]?.bg;
 if(r===53){td.classList.add('hb-master-heading');if(!override)td.style.background=group==='player'?'#ffe68a':'#9bdcf6';const headings={11:'No.',12:'参加チーム名',13:'チーム略名',14:'選手氏名',15:'主将',16:'背番号',20:'No.',21:'参加チーム名',22:'チーム略名',23:'役員氏名',24:'主将',25:'役員番号'};return headings[c]||display}
 if(c===11||c===20){td.classList.add('hb-master-index');if(!override)td.style.background='#f4f6f8'}
 else if(!override)td.style.background=group==='player'?'#fffdf3':'#f2faff';
 if((c===15||c===24)&&String(raw).toLowerCase()==='c')return '○';
 if(c===25&&Number.isInteger(Number(raw))&&Number(raw)>=101&&Number(raw)<=107){td.classList.add('hb-master-role');return String.fromCharCode(65+Number(raw)-101)+' ('+raw+')'}
 return display;
}
function updateMasterTipFromSelection(){const p=H.coords(selected),selectedMaster=sheetIndex===0&&p&&p[0]>=53&&p[0]<=1083&&p[1]>=11&&p[1]<=27,scrolledMaster=isCombined()&&virtualRows&&virtualRows.start>=40&&grid.scrollLeft>200;$w('hbMasterTip').hidden=!(selectedMaster||scrolledMaster)}

function buildRangeTable(block,virtual=false){const s=curr();let [r1,c1,r2,c2]=block;let visible=[];for(let c=c1;c<=c2;c++)if(columnVisible(c))visible.push(c);if(!visible.length)return null;let table=make('table');table.className='hb-grid'+(virtual?' hb-grid-virtual':'');table.dataset.bounds=[r1,c1,r2,c2].join(',');table.style.zoom=String(zoom/100);table.style.width=(38+visible.reduce((sum,c)=>sum+Math.max(8,Math.min(600,displayColumnWidth(c))),0))+'px';let colgroup=make('colgroup');let corner=make('col');corner.style.width='38px';colgroup.append(corner);for(let c of visible){let col=make('col');col.style.width=Math.max(8,Math.min(600,displayColumnWidth(c)))+'px';colgroup.append(col)}table.append(colgroup);let head=make('thead'),headrow=make('tr');headrow.append(make('th',''));for(let c of visible){const th=make('th',H.colName(c));th.dataset.col=c;const handle=make('span');handle.className='hb-resize-col';handle.dataset.resize='cols';handle.dataset.index=c;handle.title='ドラッグで列幅を変更・ダブルクリックで元に戻す';th.append(handle);headrow.append(th)};head.append(headrow);table.append(head);let body=make('tbody');const mergeByCell=new Map(),covered=new Set();for(let m of s.merges){const [ar,ac,br,bc]=m;if(ar<r1||ar>r2||ac<c1||ac>c2||!visible.includes(ac))continue;const vc=visible.filter(c=>c>=ac&&c<=bc);const rs=Math.min(br,r2)-ar+1;mergeByCell.set(H.addr(ar,ac),[rs,vc.length]);for(let rr=ar;rr<ar+rs;rr++)for(let cc of vc)if(rr!==ar||cc!==ac)covered.add(H.addr(rr,cc))}
for(let r=r1;r<=r2;r++){if(s.heights[r]?.hidden&&!$w('hbHidden').checked)continue;let tr=make('tr');tr.style.height=(virtual?virtualRowHeight(r):Math.max(4,rowHeight(sheetIndex,r)))+'px';let rowh=make('th',String(r));rowh.dataset.row=r;if(virtual){rowh.style.height=virtualRowHeight(r)+'px';rowh.style.lineHeight=Math.max(1,virtualRowHeight(r)-2)+'px'}const handle=make('span');handle.className='hb-resize-row';handle.dataset.resize='rows';handle.dataset.index=r;handle.title='ドラッグで行の高さを変更・ダブルクリックで元に戻す';rowh.append(handle);tr.append(rowh);for(let c of visible){let a=H.addr(r,c);if(covered.has(a))continue;let td=make('td');td.dataset.ref=a;td.tabIndex=-1;let span=mergeByCell.get(a);if(span){td.rowSpan=span[0];td.colSpan=span[1]};let st=effectiveStyle(sheetIndex,a);if(st.sz)td.style.fontSize=Math.max(6,st.sz*1.333)+'px';if(st.b)td.style.fontWeight='bold';if(st.i)td.style.fontStyle='italic';if(st.bg)td.style.background=st.bg;if(st.fg)td.style.color=st.fg;if(st.align&&['left','right','center','justify'].includes(st.align))td.style.textAlign=st.align;if(st.valign)td.style.verticalAlign=st.valign==='center'?'middle':st.valign;if(st.wrap)td.classList.add('hb-cell-visible');for(let [side,b]of Object.entries(st.borders||{}))td.style.setProperty('border-'+side,b[0]+'px solid '+b[1]);let raw=engine.raw(name(),a),v=engine.get(name(),a);if(typeof raw==='string'&&raw.startsWith('='))td.classList.add('hb-formula-cell');if(H.isErr(v))td.classList.add('hb-error');const display=masterDisplay(td,r,c,a,H.format(v,st.fmt),raw);if(virtual){const inner=make('div',display);inner.className='hb-virtual-cell-text';let h=0;for(let rr=r;rr<r+(span?.[0]||1);rr++)h+=virtualRowHeight(rr);inner.style.height=Math.max(1,h-4)+'px';inner.style.display='flex';inner.style.alignItems=st.valign==='top'?'flex-start':st.valign==='bottom'?'flex-end':'center';inner.style.justifyContent=st.align==='center'?'center':st.align==='right'?'flex-end':'flex-start';if(st.wrap)inner.style.whiteSpace='normal';td.append(inner)}else td.textContent=display;if(display&&!protectedMasterCell(a))td.title=display;tr.append(td)}body.append(tr)}table.append(body);return table}
function isCombined(){return sheetIndex===0&&combinedFirst}
function activeBlocks(){return isCombined()?firstBlocks:[range]}
function includesPoint(b,p){return p[0]>=b[0]&&p[0]<=b[2]&&p[1]>=b[1]&&p[1]<=b[3]}
function blockFor(a){const p=H.coords(a);return p?activeBlocks().find(b=>includesPoint(b,p)):null}
function virtualRowHeight(r){return curr().heights[r]?.hidden&&!$w('hbHidden').checked?0:Math.max(18,rowHeight(sheetIndex,r))}
function rowOffsets(){const offsets=[0];for(let r=1;r<=curr().rows;r++)offsets.push(offsets.at(-1)+virtualRowHeight(r));return offsets}
function rowAt(offsets,y){let l=1,h=offsets.length-1;while(l<h){const mid=Math.floor((l+h)/2);if(offsets[mid]<=y)l=mid+1;else h=mid}return l}
function virtualBounds(offsets,scrollTop,viewport){const ratio=zoom/100;let top=rowAt(offsets,Math.max(0,scrollTop/ratio)),bottom=rowAt(offsets,Math.max(0,(scrollTop+Math.max(1,viewport))/ratio));let start=Math.max(1,top-25),end=Math.min(curr().rows,bottom+30);for(const m of curr().merges){if(m[0]<start&&m[2]>=start)start=m[0];if(m[0]<=end&&m[2]>end)end=m[2]}return {start,end,top,bottom}}
function renderVirtual(force=false,at=null){if(!engine||!isCombined())return;const offsets=rowOffsets(),ratio=zoom/100,requested=at===null?grid.scrollTop:at,scrollTop=Math.max(0,Math.min(requested,offsets.at(-1)*ratio+24*ratio-(grid.clientHeight||650))),left=grid.scrollLeft,how=virtualBounds(offsets,scrollTop,grid.clientHeight||650);if(!force&&virtualRows&&how.top>=virtualRows.start+8&&how.bottom<=virtualRows.end-8)return;if(!force&&virtualRows&&how.start===virtualRows.start&&how.end===virtualRows.end)return;if(editor&&!force){finishEdit(true);return}
 const table=buildRangeTable([how.start,1,how.end,curr().cols],true);if(!table)return;const top=make('div'),bottom=make('div');top.className='hb-virtual-spacer';bottom.className='hb-virtual-spacer';top.style.height=offsets[how.start-1]*ratio+'px';bottom.style.height=(offsets.at(-1)-offsets[how.end])*ratio+'px';
 const wasFocused=grid.contains(document.activeElement);grid.replaceChildren(top,table,bottom);virtualRows={start:how.start,end:how.end};grid.scrollTop=scrollTop;grid.scrollLeft=left;paintSelection(false);
 if(wasFocused){const td=cellElement(selected);(td||grid).focus({preventScroll:true})}
}
function showRange(){const scrollTop=grid.scrollTop,scrollLeft=grid.scrollLeft,combined=isCombined();grid.classList.toggle('hb-sheet-combined',false);grid.classList.toggle('hb-sheet-full',combined);$w('hbPrev').hidden=combined;$w('hbNext').hidden=combined;$w('hbRange').value=combined?'':H.addr(range[0],range[1])+':'+H.addr(range[2],range[3]);$w('hbRange').placeholder='セル範囲 (例 A1:R105)';$w('hbGo').textContent='範囲移動';
 const context=sheetIndex+':'+(combined?'all':range.join(','));if(selectionContext!==context){selectionEnd=null;selectionContext=context}
 if(combined){const pos=H.coords(selected);if(pos&&!columnVisible(pos[1])){selected=H.addr(pos[0],pos[1]<=18?16:25);selectionEnd=null}virtualRows=null;renderVirtual(true,scrollTop);return}
 virtualRows=null;const table=buildRangeTable(range);if(table)grid.replaceChildren(table);if(!cellElement(selected)){const first=grid.querySelector('[data-ref]');if(first)selected=first.dataset.ref;selectionEnd=null}paintSelection(false);grid.scrollTop=scrollTop;grid.scrollLeft=scrollLeft;
}
function scrollFullTo(a,extend=false){const p=H.coords(a);if(!p)return;const offsets=rowOffsets(),ratio=zoom/100;let y=offsets[p[0]-1]*ratio;renderVirtual(true,y);selectCell(a,true,extend)}
grid.addEventListener('scroll',()=>{if(!isCombined()||virtualFrame)return;virtualFrame=requestAnimationFrame(()=>{virtualFrame=0;renderVirtual()})});

function cellElement(a){return grid.querySelector('[data-ref="'+a+'"]')}
const mergeAnchors=new WeakMap();
function cellBounds(a){const sheet=curr();if(!mergeAnchors.has(sheet))mergeAnchors.set(sheet,new Map(sheet.merges.map(m=>[H.addr(m[0],m[1]),m])));const [r,c]=H.coords(a);return mergeAnchors.get(sheet).get(a)||[r,c,r,c]}
function selectionBox(){const a=cellBounds(selected),b=cellBounds(selectionEnd||selected);return [Math.min(a[0],b[0]),Math.min(a[1],b[1]),Math.max(a[2],b[2]),Math.max(a[3],b[3])]}
function intersects(a,b){return a[0]<=b[2]&&a[2]>=b[0]&&a[1]<=b[3]&&a[3]>=b[1]}
const mergedCovered=new WeakMap();
function visibleRef(a){const p=H.coords(a),sheet=curr();if(!p||p[0]<1||p[1]<1||p[0]>sheet.rows||p[1]>sheet.cols)return false;if(!columnVisible(p[1])||(!$w('hbHidden').checked&&sheet.heights[p[0]]?.hidden))return false;if(!mergedCovered.has(sheet)){const covered=new Set();for(const [r,c,rr,cc] of sheet.merges)for(let y=r;y<=rr;y++)for(let x=c;x<=cc;x++)if(y!==r||x!==c)covered.add(H.addr(y,x));mergedCovered.set(sheet,covered)}return !mergedCovered.get(sheet).has(a)}
function selectedRefs(){if(!isCombined())return selectedCells().map(td=>td.dataset.ref);const [r,c,rr,cc]=selectionBox(),out=[];for(let y=r;y<=rr;y++)for(let x=c;x<=cc;x++){const a=H.addr(y,x);if(visibleRef(a))out.push(a)}return out}
function selectedCells(){const bounds=selectionBox(),scope=cellElement(selected)?.closest('table')||grid;return Array.from(scope.querySelectorAll('[data-ref]')).filter(td=>intersects(cellBounds(td.dataset.ref),bounds))}
function paintSelection(focus){if(!engine)return;const bounds=selectionBox(), cells=selectedCells();$w('hbAddress').value=selectionEnd&&selectionEnd!==selected?H.addr(bounds[0],bounds[1])+':'+H.addr(bounds[2],bounds[3]):selected;$w('hbFormula').value=String(engine.raw(name(),selected)??'');grid.querySelectorAll('.hb-cell-active,.hb-cell-range,.hb-selected-header').forEach(el=>{el.classList.remove('hb-cell-active','hb-cell-range','hb-selected-header');if(el.dataset.ref)el.tabIndex=-1});for(const td of cells)td.classList.add('hb-cell-range');(cellElement(selected)?.closest('table')||grid).querySelectorAll('th[data-row],th[data-col]').forEach(th=>{const r=Number(th.dataset.row),c=Number(th.dataset.col);if((r>=bounds[0]&&r<=bounds[2])||(c>=bounds[1]&&c<=bounds[3]))th.classList.add('hb-selected-header')});const td=cellElement(selected);if(td){td.classList.add('hb-cell-active');td.tabIndex=0;if(focus){td.focus({preventScroll:true});td.scrollIntoView({block:'nearest',inline:'nearest'})}}syncStyleControls();updateMasterTipFromSelection()}
function selectCell(a,focus,extend=false){a=a.toUpperCase();if(extend&&isCombined()&&blockFor(a)!==blockFor(selected))return;selected=extend?selected:a;selectionEnd=extend?a:null;paintSelection(focus)}
function readAppearance(input){
 const result={cells:{},cols:{},rows:{}};
 if(!input||typeof input!=='object')return result;
 for(const kind of ['cells','cols','rows']){
  for(const [k,v] of Object.entries(input[kind]||{}).slice(0,20000)){
   if(kind==='cells'){
    const m=/^([0-4])!([A-Z]+\d+)$/.exec(k);if(!m||!v||typeof v!=='object')continue;
    const p=H.coords(m[2]),sheet=data.sheets[+m[1]];if(!p||p[0]<1||p[1]<1||p[0]>sheet.rows||p[1]>sheet.cols)continue;
    const clean={};for(const a of ['b','i','wrap'])if(typeof v[a]==='boolean')clean[a]=v[a];
    if(Number.isFinite(v.sz)&&v.sz>=6&&v.sz<=36)clean.sz=v.sz;
    for(const a of ['fg','bg'])if(typeof v[a]==='string'&&/^#[a-f0-9]{6}$/i.test(v[a]))clean[a]=v[a];
    if(['left','center','right'].includes(v.align))clean.align=v.align;
    if(v.borders&&typeof v.borders==='object'){
     clean.borders={};for(const side of ['top','bottom','left','right']){const b=v.borders[side];if(Array.isArray(b)&&b[0]===1&&b[1]==='#222')clean.borders[side]=[1,'#222']}
    }
    if(Object.keys(clean).length)result.cells[k]=clean;
   }else{
    const m=/^([0-4])!(\d+)$/.exec(k);if(!m)continue;
    const n=+m[2],sheet=data.sheets[+m[1]],max=kind==='cols'?sheet.cols:sheet.rows;
    if(n>=1&&n<=max&&Number.isFinite(v)&&v>=4&&v<=600)result[kind][k]=v;
   }
  }
 }
 return result;
}
function effectiveStyle(i,a,fallback={}){const sheet=data.sheets[i];return {...(data.styles[sheet.styles[a]]||fallback),...(appearance.cells[i+'!'+a]||{})}}
function colWidth(i,c){return appearance.cols[i+'!'+c]??data.sheets[i].widths[c]?.w??72}
function rowHeight(i,r){return appearance.rows[i+'!'+r]??data.sheets[i].heights[r]?.h??21}
function syncStyleControls(){if(!engine)return;const st=effectiveStyle(sheetIndex,selected);$w('hbBold').setAttribute('aria-pressed',String(!!st.b));$w('hbItalic').setAttribute('aria-pressed',String(!!st.i));$w('hbWrap').setAttribute('aria-pressed',String(!!st.wrap));$w('hbFontSize').value=String(st.sz||'');$w('hbAlign').value=st.align||'';$w('hbFontColor').value=/^#[a-f0-9]{6}$/i.test(st.fg||'')?st.fg:'#172033';$w('hbFillColor').value=/^#[a-f0-9]{6}$/i.test(st.bg||'')?st.bg:'#ffffff'}
function appearanceBatch(kind,items,message){if(!engine)return;const sheet=sheetIndex,patch=[];for(const [a,after] of items){const k=sheet+'!'+a,before=appearance[kind][k]??null;if(JSON.stringify(before)===JSON.stringify(after))continue;patch.push({a,before,after});if(after===null)delete appearance[kind][k];else appearance[kind][k]=after}if(!patch.length)return;undoStack.push({sheet,kind,patch});if(undoStack.length>40)undoStack.shift();redoStack=[];updateHistoryButtons();const ok=store();showRange();if(ok)status(message)}
function styleSelection(patch){if(!engine)return;const list=selectedRefs().map(a=>{return [a,{...(appearance.cells[sheetIndex+'!'+a]||{}),...patch}]});appearanceBatch('cells',list,'選択したセルの書式を変更しました。')}
function setBorders(mode){if(!engine||!mode)return;const bounds=selectionBox(),edge=[1,'#222'];const items=selectedRefs().map(a=>{const b=cellBounds(a),borders={};if(mode==='all'||mode==='outer'){if(mode==='all'||b[0]===bounds[0])borders.top=edge;if(mode==='all'||b[1]===bounds[1])borders.left=edge;if(mode==='all'||b[2]===bounds[2])borders.bottom=edge;if(mode==='all'||b[3]===bounds[3])borders.right=edge}return [a,{...(appearance.cells[sheetIndex+'!'+a]||{}),borders}]});appearanceBatch('cells',items,'罫線を変更しました。')}
$w('hbStyleToggle').onclick=()=>{const bar=$w('hbFormatBar');bar.hidden=!bar.hidden;$w('hbStyleToggle').setAttribute('aria-expanded',String(!bar.hidden));$w('hbStyleToggle').textContent=bar.hidden?'書式 ▾':'書式 ▴'};
$w('hbBold').onclick=()=>engine&&styleSelection({b:!effectiveStyle(sheetIndex,selected).b});$w('hbItalic').onclick=()=>engine&&styleSelection({i:!effectiveStyle(sheetIndex,selected).i});$w('hbWrap').onclick=()=>engine&&styleSelection({wrap:!effectiveStyle(sheetIndex,selected).wrap});
$w('hbFontSize').onchange=e=>{if(e.target.value)styleSelection({sz:Number(e.target.value)})};$w('hbAlign').onchange=e=>{if(e.target.value)styleSelection({align:e.target.value})};
$w('hbFontColor').onchange=e=>styleSelection({fg:e.target.value});$w('hbFillColor').onchange=e=>styleSelection({bg:e.target.value});$w('hbBorder').onchange=e=>{setBorders(e.target.value);e.target.value=''};
$w('hbStyleReset').onclick=()=>engine&&appearanceBatch('cells',selectedRefs().map(a=>[a,null]),'選択したセルを元の書式に戻しました。');
$w('hbZoom').onchange=e=>{const old=zoom;zoom=Number(e.target.value)||100;if(isCombined()){const at=grid.scrollTop*zoom/old;renderVirtual(true,at)}else grid.querySelectorAll('table').forEach(table=>table.style.zoom=String(zoom/100))};
grid.addEventListener('pointerdown',e=>{const handle=e.target.closest('[data-resize]');if(!engine||!handle||e.button!==0)return;e.preventDefault();e.stopImmediatePropagation();finishEdit(true);const kind=handle.dataset.resize,index=Number(handle.dataset.index),start=kind==='cols'?e.clientX:e.clientY,size=kind==='cols'?displayColumnWidth(index):rowHeight(sheetIndex,index);resizeDrag={kind,index,start,size,sheet:sheetIndex,next:size};document.body.style.cursor=kind==='cols'?'col-resize':'row-resize'},true);
window.addEventListener('pointermove',e=>{if(!resizeDrag)return;const d=resizeDrag;d.next=Math.max(d.kind==='cols'?8:4,Math.min(600,Math.round(d.size+((d.kind==='cols'?e.clientX:e.clientY)-d.start)/(zoom/100))));status((d.kind==='cols'?'列幅：':'行の高さ：')+d.next+' px')});
window.addEventListener('pointerup',()=>{if(!resizeDrag)return;const d=resizeDrag;resizeDrag=null;document.body.style.cursor='';if(d.sheet===sheetIndex&&d.next!==d.size)appearanceBatch(d.kind,[[String(d.index),d.next]],'サイズを変更しました。')});
window.addEventListener('pointercancel',()=>{resizeDrag=null;document.body.style.cursor=''});
grid.addEventListener('dblclick',e=>{const h=e.target.closest('[data-resize]');if(!engine||!h)return;e.preventDefault();e.stopImmediatePropagation();appearanceBatch(h.dataset.resize,[[h.dataset.index,null]],'元のサイズに戻しました。')},true);

function updateHistoryButtons(){$w('hbUndo').disabled=!undoStack.length;$w('hbRedo').disabled=!redoStack.length}
function editBatch(items,message,focus=true){if(!engine)return;const sheet=sheetIndex,patch=[];let ignored=0;for(const [a,v] of new Map(items)){if(protectedMasterCell(a)){ignored++;continue}const before=engine.raw(name(),a)??null;if(before!==v)patch.push({a,before,after:v})}if(!patch.length){status(ignored?'自動計算セルは編集不要です。':'変更はありません。');return}if(ignored)message+=' 自動計算セルは変更しませんでした。';manualApplying=true;try{for(const p of patch)applyChange(sheet,p.a,p.after)}finally{manualApplying=false}undoStack.push({sheet,patch});if(undoStack.length>40)undoStack.shift();redoStack=[];updateHistoryButtons();const ok=saveChanges();showRange();if(ok)status(message);if(focus)cellElement(selected)?.focus({preventScroll:true})}
function historyStep(redo){if(!engine)return;finishEdit(true);const source=redo?redoStack:undoStack,target=redo?undoStack:redoStack,entry=source.pop();if(!entry)return;const key=redo?'after':'before',expected=redo?'before':'after';if(entry.kind){for(const p of entry.patch){const k=entry.sheet+'!'+p.a,v=p[key];if(v===null)delete appearance[entry.kind][k];else appearance[entry.kind][k]=v}target.push(entry);updateHistoryButtons();if(sheetIndex!==entry.sheet)setSheet(entry.sheet);if(entry.kind==='cells')move(entry.patch[0].a);showRange();if(store())status(redo?'書式・サイズをやり直しました。':'書式・サイズを元に戻しました。');return}if(entry.patch.some(p=>(engine.raw(data.sheets[entry.sheet].name,p.a)??null)!==p[expected])){undoStack=[];redoStack=[];updateHistoryButtons();status('別の操作で記録が更新されたため履歴をリセットしました。');return}manualApplying=true;try{for(const p of entry.patch)applyChange(entry.sheet,p.a,p[key])}finally{manualApplying=false}target.push(entry);updateHistoryButtons();const ok=saveChanges();if(sheetIndex!==entry.sheet)setSheet(entry.sheet);move(entry.patch[0].a);showRange();if(ok)status(redo?'変更をやり直しました。':'変更を元に戻しました。');cellElement(selected)?.focus({preventScroll:true})}
function positionEditor(){if(!editor)return;const td=cellElement(editor.dataset.ref);if(!td)return;const rect=td.getBoundingClientRect();editor.style.left=Math.max(0,rect.left)+'px';editor.style.top=Math.max(0,Math.min(rect.top,innerHeight-30))+'px';editor.style.width=Math.min(Math.max(120,rect.width),Math.max(60,innerWidth-rect.left-8))+'px';editor.style.height=Math.max(26,rect.height)+'px'}
function beginEdit(replacement){if(!engine||!cellElement(selected))return;if(protectedMasterCell(selected)){status('この列は自動計算用です。編集する必要はありません。');return}finishEdit(true);const input=make('input');input.className='hb-inline-editor';input.setAttribute('aria-label',selected+' の編集');input.dataset.ref=selected;input.value=replacement===undefined?String(engine.raw(name(),selected)??''):replacement;section.append(input);editor=input;positionEditor();input.focus();input.setSelectionRange(input.value.length,input.value.length);input.addEventListener('keydown',e=>{if(e.isComposing||e.keyCode===229)return;if(e.key==='Escape'){e.preventDefault();finishEdit(false);cellElement(selected)?.focus({preventScroll:true})}else if(e.key==='Enter'||e.key==='Tab'){e.preventDefault();finishEdit(true);stepCell(e.key==='Enter'?(e.shiftKey?-1:1):0,e.key==='Tab'?(e.shiftKey?-1:1):0,false)}});input.addEventListener('blur',()=>{if(editor===input)finishEdit(true,false)})}
function finishEdit(commit,focus=true){if(!editor)return;const input=editor,a=input.dataset.ref,value=input.value;editor=null;input.remove();if(commit){editBatch([[a,parseInput(value,sheetIndex,a)]],'セル '+a+' を更新しました。',focus)}}
function parseInput(v,i,a){if(v==='')return null;if(v.startsWith('='))return v;if(i===0){const p=H.coords(a),t=v.trim().normalize('NFKC');if(p&&p[0]>=54){if(p[1]===25){const role=/^(?:役員\s*)?([A-G])(?:\s*\(10[1-7]\))?$/i.exec(t);if(role)return 101+role[1].toUpperCase().charCodeAt(0)-65}if((p[1]===15||p[1]===24)&&/^(?:c|○|〇|主将)$/i.test(t))return 'c'}}if(/^\d{4}-\d{2}-\d{2}$/.test(v)){let d=new Date(v+'T00:00:00Z');if(!isNaN(+d))return Math.round((+d-Date.UTC(1899,11,30))/86400000)}if(i===1&&/^E\d+$/.test(a))return v;if(/^-?(?:0|[1-9]\d*)(?:\.\d+)?$/.test(v))return Number(v);return v}
function commitValue(){if(!engine||!H.coords(selected))return;let v=parseInput($w('hbFormula').value,sheetIndex,selected);editBatch([[selected,v]],'セル '+selected+' を更新しました。')}
function move(a){
 if(!engine)return;let p=H.coords(a);if(!p||p[0]<1||p[1]<1||p[0]>curr().rows||p[1]>curr().cols){status('シート内のセル番地を入力してください。');return}
 const merge=curr().merges.find(x=>includesPoint(x,p)),target=merge?H.addr(merge[0],merge[1]):a;
 if(cellElement(target)){selectCell(target,true);return}
 if(isCombined()){const pos=H.coords(target);if(!columnVisible(pos[1])){status('非表示の列です。「自動計算列も表示」で確認できます。');return}scrollFullTo(target);return}
 if(blockFor(a)){status('非表示のセルです。非表示列も表示を選択してください。');return}
 if(sheetIndex===0){combinedFirst=false;$w('hbPreset').value='custom'}
 range=[p[0],Math.max(1,p[1]-2),Math.min(curr().rows,p[0]+49),Math.min(curr().cols,p[1]+24)];selected=target;selectionEnd=null;showRange();grid.scrollTop=grid.scrollLeft=0;cellElement(selected)?.focus({preventScroll:true});
}
function jumpFirst(value){finishEdit(true);combinedFirst=true;$w('hbPreset').value='all';selectionEnd=null;const block=value==='all'?[1,1]:ranges[0][Number(value)];if(!block)return;selected=H.addr(block[0],block[1]);selectionContext='0:all';grid.classList.add('hb-sheet-full');$w('hbPrev').hidden=$w('hbNext').hidden=true;$w('hbRange').value='';virtualRows=null;scrollFullTo(selected);if(value==='all')grid.scrollLeft=0}
$w('hbPreset').onchange=()=>{if(sheetIndex===0){jumpFirst($w('hbPreset').value);return}range=ranges[sheetIndex][+$w('hbPreset').value].slice(0,4);selected=H.addr(range[0],range[1]);showRange();grid.scrollLeft=grid.scrollTop=0};$w('hbHidden').onchange=()=>showRange();$w('hbCommit').onclick=commitValue;$w('hbFormula').onkeydown=e=>{if(e.key==='Enter'&&!e.isComposing){e.preventDefault();commitValue();stepCell(e.shiftKey?-1:1,0,false)}else if(e.key==='Escape'){e.preventDefault();paintSelection(true)}};$w('hbAddress').onkeydown=e=>{if(e.key==='Enter'){e.preventDefault();const parts=$w('hbAddress').value.trim().toUpperCase().split(':');if(parts.length===2&&isCombined()&&visibleRef(parts[0])&&visibleRef(parts[1])){selected=parts[0];selectionEnd=null;scrollFullTo(parts[1],true)}else if(parts.length===2&&cellElement(parts[0])&&cellElement(parts[1])){selectCell(parts[0],false);selectCell(parts[1],true,true)}else move(parts[0])}};$w('hbGo').onclick=()=>{let m=$w('hbRange').value.toUpperCase().split(':').map(H.coords);if(!m[0]){status('A1:P50 のように範囲を指定してください。');return}let a=m[0],b=m[1]||[a[0]+49,a[1]+24];if(!b||a[0]<1||a[1]<1||a[0]>curr().rows||a[1]>curr().cols||b[0]<a[0]||b[1]<a[1])return;if(sheetIndex===0){combinedFirst=false;$w('hbPreset').value='custom'}range=[a[0],a[1],Math.min(curr().rows,b[0],a[0]+89),Math.min(curr().cols,b[1],a[1]+75)];selected=H.addr(...a);showRange();grid.scrollLeft=grid.scrollTop=0};function pageRows(delta){let n=range[2]-range[0]+1,r=Math.max(1,Math.min(curr().rows-n+1,range[0]+delta*n));range=[r,range[1],Math.min(curr().rows,r+n-1),range[3]];selected=H.addr(r,range[1]);showRange();grid.scrollTop=0}$w('hbPrev').onclick=()=>pageRows(-1);$w('hbNext').onclick=()=>pageRows(1);
function stepCell(dr,dc,extend){if(!engine)return;const from=extend?(selectionEnd||selected):selected,bounds=cellBounds(from),block=blockFor(from)||range;let [r,c]=H.coords(from);if(dr>0)r=bounds[2];if(dc>0)c=bounds[3];for(let i=0;i<Math.max(curr().rows,curr().cols);i++){r+=dr;c+=dc;if(isCombined()&&!includesPoint(block,[r,c])){if(!extend&&dr){const blocks=activeBlocks(),next=blocks[blocks.indexOf(block)+(dr>0?1:-1)];if(next){const nextRow=dr>0?next[0]:next[2],nextCol=Math.max(next[1],Math.min(c,next[3]));move(H.addr(nextRow,nextCol))}}return}if(r<1||c<1||r>curr().rows||c>curr().cols)return;const a=H.addr(r,c);if(cellElement(a)){selectCell(a,true,extend);return}if(isCombined()&&visibleRef(a)){scrollFullTo(a,extend);return}if(!includesPoint(block,[r,c])){if(!extend)move(a);return}}}
function clearCells(){finishEdit(true);if(!engine)return;const cells=selectedRefs();editBatch(cells.map(a=>[a,null]),cells.length+' セルをクリアしました。')}
function quoteTSV(v){return /[\t\n\r"]/.test(v)?'"'+v.replace(/"/g,'""')+'"':v}
function shiftFormula(value,dr,dc){
 if(typeof value!=='string'||!value.startsWith('=')||(!dr&&!dc))return value;
 // Ignore text literals and sheet names, preserve absolute references.
 return value.replace(/"(?:[^"]|"")*"|'(?:[^']|'')*'|\$?[A-Za-z]{1,3}\$?\d+|[A-Za-z_][A-Za-z0-9_.]*/g,(token,offset,whole)=>{
  if(token.startsWith('"')||token.startsWith("'"))return token;
  const m=/^(\$?)([A-Za-z]{1,3})(\$?)(\d+)$/.exec(token);if(!m)return token;
  const prev=whole[offset-1]||'',next=whole.slice(offset+token.length);
  if(/[A-Za-z0-9_.]/.test(prev)||/^[A-Za-z0-9_.!]/.test(next)||/^\s*\(/.test(next))return token;
  const col=H.colNum(m[2]),row=+m[4];if(col>16384||row>1048576||row<1)return token;
  const cc=col+(m[1]?0:dc),rr=row+(m[3]?0:dr);if(cc<1||cc>16384||rr<1||rr>1048576)return '#REF!';
  return m[1]+H.colName(cc)+m[3]+rr;
 });
}
function copyText(){if(!engine)return '';const [r,c,rr,cc]=selectionBox(),values=[],rows=[];for(let y=r;y<=rr;y++){const line=[],typed=[];for(let x=c;x<=cc;x++){const a=H.addr(y,x),raw=(isCombined()?visibleRef(a):!!cellElement(a))?(engine.raw(name(),a)??null):null;typed.push(raw);line.push(quoteTSV(raw===null?'':String(raw)))}values.push(typed);rows.push(line.join('\t'))}const text=rows.join('\n');clipboardMemory={text,values,row:r,col:c,time:Date.now()};return text}
function fillDown(){if(!engine)return;const [r,c,rr,cc]=selectionBox();if(rr===r){status('元のセルとコピー先を縦に選択してください。');return}const items=[];for(let y=r+1;y<=rr;y++)for(let x=c;x<=cc;x++){const a=H.addr(y,x),from=H.addr(r,x);if(isCombined()?(!visibleRef(a)||!visibleRef(from)):(!cellElement(a)||!cellElement(from)))continue;items.push([a,shiftFormula(engine.raw(name(),from)??null,y-r,0)])}editBatch(items,items.length+' セルに先頭行の値・数式をコピーしました。')}
$w('hbFillDown').onclick=fillDown;
function parseTSV(text){const rows=[];let row=[],v='',quoted=false;for(let i=0;i<text.length;i++){const ch=text[i];if(quoted){if(ch==='"'&&text[i+1]==='"'){v+='"';i++}else if(ch==='"')quoted=false;else v+=ch;continue}if(ch==='"'&&v===''){quoted=true;continue}if(ch==='\t'){row.push(v);v='';continue}if(ch==='\r'||ch==='\n'){if(ch==='\r'&&text[i+1]==='\n')i++;row.push(v);rows.push(row);row=[];v='';continue}v+=ch}if(row.length||v!==''||!rows.length){row.push(v);rows.push(row)}return rows}
function pasteText(txt){if(!engine)return;const [r,c]=H.coords(selected),memory=clipboardMemory&&clipboardMemory.text===txt&&Date.now()-clipboardMemory.time<600000?clipboardMemory:null,rows=memory?memory.values:parseTSV(txt),items=[];let skipped=0;rows.slice(0,500).forEach((line,dy)=>line.slice(0,80).forEach((v,dx)=>{const y=r+dy,x=c+dx;if(y>curr().rows||x>curr().cols){skipped++;return}const merged=curr().merges.find(m=>m[0]<=y&&m[2]>=y&&m[1]<=x&&m[3]>=x);if(merged&&(merged[0]!==y||merged[1]!==x)){skipped++;return}const a=H.addr(y,x);if(protectedMasterCell(a)){skipped++;return}items.push([a,memory?shiftFormula(v,r-memory.row,c-memory.col):parseInput(v,sheetIndex,a)])}));if(rows.length>500||rows.some(row=>row.length>80))skipped++;editBatch(items,items.length+' セルに貼り付けました。'+(skipped?' 結合セル・自動計算セル・範囲外などは省略しました。':''))}
grid.addEventListener('pointerdown',e=>{if(e.button!==0||e.pointerType==='touch')return;const td=e.target.closest('[data-ref]');if(!td)return;e.preventDefault();const a=td.dataset.ref;finishEdit(true);selectCell(a,true,e.shiftKey);dragging=true});grid.addEventListener('pointerover',e=>{if(!dragging||!e.buttons)return;const td=e.target.closest('[data-ref]');if(td&&selectionEnd!==td.dataset.ref)selectCell(td.dataset.ref,false,true)});window.addEventListener('pointerup',()=>dragging=false);window.addEventListener('pointercancel',()=>dragging=false);grid.addEventListener('click',e=>{if(e.pointerType==='touch'||e.detail===0){const td=e.target.closest('[data-ref]');if(td)selectCell(td.dataset.ref,true,e.shiftKey)}});grid.addEventListener('dblclick',e=>{const td=e.target.closest('[data-ref]');if(td){selectCell(td.dataset.ref,false);beginEdit()}});
grid.addEventListener('keydown',e=>{if(!engine||e.isComposing||e.keyCode===229)return;const mod=e.ctrlKey||e.metaKey,k=e.key.toLowerCase();if(mod&&k==='d'){e.preventDefault();fillDown();return}if(mod&&(k==='z'||k==='y')){e.preventDefault();historyStep(k==='y'||e.shiftKey);return}const d={ArrowUp:[-1,0],ArrowDown:[1,0],ArrowLeft:[0,-1],ArrowRight:[0,1],Enter:[e.shiftKey?-1:1,0],Tab:[0,e.shiftKey?-1:1]}[e.key];if(d){e.preventDefault();stepCell(d[0],d[1],e.shiftKey&&e.key.startsWith('Arrow'));return}if(e.key==='Delete'||e.key==='Backspace'){e.preventDefault();clearCells()}else if(e.key==='F2'){e.preventDefault();beginEdit()}else if(e.key.length===1&&!mod&&!e.altKey){e.preventDefault();beginEdit(e.key)}});
grid.addEventListener('copy',e=>{if(!engine)return;e.preventDefault();e.clipboardData?.setData('text/plain',copyText());status('選択したセルの値・数式をコピーしました。')});grid.addEventListener('paste',e=>{if(!engine)return;const txt=e.clipboardData?.getData('text/plain');if(txt==null)return;e.preventDefault();pasteText(txt)});
grid.addEventListener('scroll',positionEditor);grid.addEventListener('scroll',()=>{if(engine)updateMasterTipFromSelection()});window.addEventListener('resize',positionEditor);
$w('hbEditCell').onclick=()=>beginEdit();$w('hbDelete').onclick=clearCells;$w('hbUndo').onclick=()=>historyStep(false);$w('hbRedo').onclick=()=>historyStep(true);$w('hbCopy').onclick=async()=>{if(!engine)return;try{await navigator.clipboard.writeText(copyText());status('選択したセルの値・数式をコピーしました。')}catch(e){cellElement(selected)?.focus();status('Ctrl/Cmd+C でコピーしてください。')}};$w('hbPaste').onclick=async()=>{if(!engine)return;try{const txt=await navigator.clipboard.readText();pasteText(txt)}catch(e){cellElement(selected)?.focus();status('Ctrl/Cmd+V で貼り付けてください。')}};
function close(){finishEdit(true);section.hidden=true;document.body.style.overflow=''};$w('hbClose').onclick=close;
async function openWorkbook(first=false){section.hidden=false;document.body.style.overflow='hidden';try{await init();if(data){if(first)setSheet(0);else showRange()}}catch(e){status(e.message||'読み込みに失敗しました。')}}
opener.onclick=()=>openWorkbook();$w('editRoster')?.addEventListener('click',()=>openRosterDialog());$w('hbQuickRoster').onclick=()=>openRosterDialog();$w('hbMasterOpen').onclick=()=>openRosterDialog();
// Apply selected match roster, not hidden master roster, to the analysis view.
function roster(team){let s=data.sheets[0].name, cols=team==='A'?['A','B','C']:['D','E','F'],result=[];for(let r=18;r<=33;r++){let [num,n,cap]=cols.map(c=>engine.get(s,c+r));if(n===0||n===null||n===''||H.isErr(n)||!/^\d{1,2}$/.test(String(num)))continue;result.push({number:String(num),name:String(n),captain:String(cap).toLowerCase()==='c',team})}return result}

const ROSTER_LIMIT=16,MASTER_START=54,MASTER_END=1083;let rosterDialog=null,rosterDraft=null;
const txtVal=v=>v==null||v===''||H.isErr(v)?'':String(v).trim();
function masterTeams(sheet){const out=[];for(let r=55;r<=91;r++){const id=sheet.cells['A'+r];if(id==null||id==='')continue;const full=txtVal(sheet.cells['B'+r]),short=txtVal(sheet.cells['C'+r]);out.push({row:r,id,full,short,registered:!!(full||short)})}return out}
function masterPlayers(sheet,short){const list=[];if(!short)return list;for(let r=MASTER_START;r<=MASTER_END;r++){if(txtVal(sheet.cells['M'+r])!==short)continue;const number=txtVal(sheet.cells['P'+r]),name=txtVal(sheet.cells['N'+r]);if(/^\d{1,2}$/.test(number))list.push({number,name,captain:String(sheet.cells['O'+r]||'').toLowerCase()==='c'})}return list}
function masterOfficials(sheet,full,short){const roles=Array.from({length:7},()=>({name:'',captain:false}));if(!full&&!short)return roles;for(let r=MASTER_START;r<=MASTER_END;r++){const f=txtVal(sheet.cells['U'+r]),sh=txtVal(sheet.cells['V'+r]),n=Number(sheet.cells['Y'+r]);if(n<101||n>107||!Number.isInteger(n)||!(f===full&&!!full||sh===short&&!!short))continue;const name=txtVal(sheet.cells['W'+r]);if(name&&!roles[n-101].name)roles[n-101]={name,captain:String(sheet.cells['X'+r]||'').toLowerCase()==='c'}}return roles}
function currentRosterDraft(team){const sheet=data.sheets[0],n=sheet.name,id=engine.get(n,team==='A'?'B8':'B10'),slot=masterTeams(sheet).find(t=>String(t.id)===String(id)&&t.registered),full=txtVal(engine.get(n,team==='A'?'C8':'C10')),short=txtVal(engine.get(n,team==='A'?'C9':'C11')),known=masterPlayers(sheet,short),official=roster(team),players=[];
 // Keep jersey numbers already entered in the yellow roster, even if names have not been typed yet.
 if(official.length===0&&known.length)players.push(...known.slice(0,ROSTER_LIMIT));
 else{const numCol=team==='A'?'A':'D';for(let r=18;r<=33;r++){const raw=engine.get(n,numCol+r);if(raw==null||raw===''||!/^\d{1,2}$/.test(String(raw)))continue;const p=official.find(p=>Number(p.number)===Number(raw))||known.find(p=>Number(p.number)===Number(raw));if(p&&!players.some(x=>Number(x.number)===Number(raw)))players.push({number:String(raw),name:p.name,captain:p.captain})}for(const p of known)if(players.length<ROSTER_LIMIT&&!p.name&&!players.some(x=>Number(x.number)===Number(p.number)))players.push(p)}
 return {slot:slot?String(slot.row):'new',full,short,players,officials:masterOfficials(sheet,full,short)}
}
function planRosterRegistration(sheet,drafts){
 const slots=masterTeams(sheet),patch=new Map(),usedSlots=new Set(),chosen=[],plain=(v,label)=>{const t=String(v??'').trim();if(!t||t.startsWith('=')||t.length>100)throw Error(label+'を確認してください。');return t};
 for(const [i,d] of drafts.entries()){
  const label=i===0?'Aチーム':'Bチーム',full=plain(d.full,label+'名'),short=plain(d.short||full,label+'略称'),players=[],numbers=new Set();let caps=0;
  for(const [ri,p] of d.players.entries()){const n=String(p.number??'').trim().normalize('NFKC'),name=String(p.name??'').trim();if(!n&&!name)continue;if(!/^\d{1,2}$/.test(n)||!name||name.startsWith('=')||name.length>100)throw Error(label+' '+(ri+1)+'行目：背番号（0〜99）と選手名を入力してください。');const num=Number(n);if(numbers.has(num))throw Error(label+'：背番号 '+num+' が重複しています。');numbers.add(num);if(p.captain)caps++;players.push({number:num,name,captain:!!p.captain})}
  if(players.length>ROSTER_LIMIT||caps>1)throw Error(label+'：選手は16人まで、主将は1人までです。');
  const slot=d.slot==='new'?slots.find(x=>!x.registered&&!usedSlots.has(x.row)):slots.find(x=>String(x.row)===String(d.slot)&&x.registered);
  if(!slot||usedSlots.has(slot.row))throw Error('同じチームを両側に登録できません。空きチーム枠も確認してください。');usedSlots.add(slot.row);const officials=Array.from({length:7},(_,j)=>{const p=d.officials?.[j]||{},name=String(p.name??'').trim();if(name.startsWith('=')||name.length>100)throw Error(label+'：役員'+String.fromCharCode(65+j)+'の氏名を確認してください。');return {name,captain:!!p.captain}});chosen.push({label,full,short,players,slot,officials});
 }
 if(chosen[0].short===chosen[1].short||chosen[0].full===chosen[1].full)throw Error('A・Bチームは異なる名前・略称にしてください。');
 for(const t of chosen){if(slots.some(x=>x.registered&&x.row!==t.slot.row&&(x.short===t.short||x.full===t.full)))throw Error(t.label+'：同じチーム名または略称が既に登録されています。既存チームを選んでください。')}
 const usedRows=new Set(),usedOfficerRows=new Set();for(let r=MASTER_START;r<=MASTER_END;r++){if(['L','M','N','O','P'].some(c=>sheet.cells[c+r]!=null&&sheet.cells[c+r]!==''))usedRows.add(r);if(['U','V','W','X','Y'].some(c=>sheet.cells[c+r]!=null&&sheet.cells[c+r]!==''))usedOfficerRows.add(r)}
 for(const [i,t] of chosen.entries()){
  const old=t.slot,rows=[],reserves=[],selectedNums=new Set(t.players.map(p=>p.number));
  if(old.registered&&old.short)for(let r=MASTER_START;r<=MASTER_END;r++)if(txtVal(sheet.cells['M'+r])===old.short){rows.push(r);const raw=sheet.cells['P'+r],num=Number(raw),nm=txtVal(sheet.cells['N'+r]);if(raw!=null&&Number.isInteger(num)&&num>=0&&num<=99&&!selectedNums.has(num)&&!reserves.some(p=>p.number===num))reserves.push({number:num,name:nm,captain:!t.players.some(p=>p.captain)&&String(sheet.cells['O'+r]||'').toLowerCase()==='c'})}
  const list=[...t.players,...reserves];for(let r=MASTER_START;rows.length<list.length&&r<=MASTER_END;r++)if(!usedRows.has(r)){rows.push(r);usedRows.add(r)}
  if(rows.length<list.length)throw Error('選手マスターの空きが足りません。');rows.sort((a,b)=>a-b);
  rows.forEach((r,j)=>{const p=list[j];for(const [c,v] of Object.entries(p?{L:t.full,M:t.short,N:p.name,O:p.captain?'c':null,P:p.number}:{L:null,M:null,N:null,O:null,P:null}))patch.set(c+r,v)});
  const isA=i===0,nc=isA?'A':'D',nn=isA?'B':'E',cp=isA?'C':'F',ln=isA?'I':'M',lm=isA?'J':'N',lc=isA?'K':'O',tid=isA?'B8':'B10';
  patch.set(tid,old.id);patch.set('B'+old.row,t.full);patch.set('C'+old.row,t.short);patch.set(isA?'C8':'C10','=VLOOKUP('+tid+',A55:C91,2)');patch.set(isA?'C9':'C11','=VLOOKUP('+tid+',A55:C91,3)');
  for(let j=0;j<ROSTER_LIMIT;j++){const r=18+j,p=t.players[j],lookup=(col)=>'=IF('+nc+r+'="","",IFERROR(INDEX($'+col+'$18:$'+col+'$42,MATCH('+nc+r+',$'+ln+'$18:$'+ln+'$42,0)),""))';patch.set(nc+r,p?p.number:null);patch.set(nn+r,lookup(lm));patch.set(cp+r,lookup(lc))}
  const officerRows=[];if(old.registered)for(let r=MASTER_START;r<=MASTER_END;r++){const f=txtVal(sheet.cells['U'+r]),sh=txtVal(sheet.cells['V'+r]),code=Number(sheet.cells['Y'+r]);if(code>=101&&code<=107&&(old.full&&f===old.full||old.short&&sh===old.short))officerRows.push(r)}
  const roleValues=t.officials.map((p,j)=>({...p,code:101+j})).filter(p=>p.name);
  for(let r=MASTER_START;officerRows.length<roleValues.length&&r<=MASTER_END;r++)if(!usedOfficerRows.has(r)){officerRows.push(r);usedOfficerRows.add(r)}
  if(officerRows.length<roleValues.length)throw Error('役員マスターの空きが足りません。');officerRows.sort((a,b)=>a-b);officerRows.forEach((r,j)=>{const p=roleValues[j];for(const [c,v] of Object.entries(p?{U:t.full,V:t.short,W:p.name,X:p.captain?'c':null,Y:p.code}:{U:null,V:null,W:null,X:null,Y:null}))patch.set(c+r,v)});
  for(let j=0;j<7;j++){const r=34+j,p=t.officials[j],lookup=col=>'=IF('+nc+r+'="","",IFERROR(INDEX($'+col+'$44:$'+col+'$50,MATCH('+nc+r+',$'+ln+'$44:$'+ln+'$50,0)),""))';patch.set(nc+r,p.name?101+j:null);patch.set(nn+r,lookup(lm));patch.set(cp+r,lookup(lc))}
 }
 return {patch:[...patch],teams:chosen};
}
function recordedRosterGuard(teams){
 const first=data.sheets[0].name,second=data.sheets[1].name,prior=[txtVal(engine.get(first,'C9')),txtVal(engine.get(first,'C11'))],used=[new Set(),new Set()];let recorded=state.events.length>0;
 for(const e of state.events)if(e.playerNumber!=null&&/^\d{1,2}$/.test(String(e.playerNumber)))used[e.playerTeam==='B'?1:0].add(Number(e.playerNumber));
 for(let r=10;r<=155;r++){const team=txtVal(engine.get(second,'B'+r)),action=txtVal(engine.get(second,'D'+r));if(!team||!action||team==='period')continue;recorded=true;const i=prior.indexOf(team),n=engine.get(second,'C'+r);if(i>=0&&/^\d{1,2}$/.test(String(n)))used[i].add(Number(n))}
 if(recorded)for(let i=0;i<2;i++){if(teams[i].short!==prior[i])throw Error('試合記録があるため、チーム略称は変更できません。別の試合は保存してから新規試合にしてください。');const nums=new Set(teams[i].players.map(p=>p.number));for(const n of used[i])if(!nums.has(n))throw Error(teams[i].label+' の背番号 '+n+' は記録済みです。登録から外せません。')}
}
function makeRosterDialog(){const d=make('section');d.id='hbRosterDialog';d.hidden=true;d.setAttribute('role','dialog');d.setAttribute('aria-modal','true');d.setAttribute('aria-label','選手・チーム登録');d.innerHTML='<div class="hb-roster-panel"><div class="hb-roster-head"><strong>選手・役員登録</strong><button id="hbRosterWorkbook" type="button">記録用紙を開く</button><button id="hbRosterCancel" type="button">閉じる</button></div><div class="hb-roster-body"><p class="hb-roster-help">チーム名は1度だけ入力。背番号と選手名、役員名を登録できます。Excelの名前列だけ、または背番号と名前の2列を貼り付けられます。</p><div id="hbRosterTeams" class="hb-roster-teams"></div></div><div class="hb-roster-footer"><div id="hbRosterMessage" class="hb-roster-message" role="status"></div><button id="hbRosterResetMatch" type="button" hidden>試合記録をリセット</button><button id="hbRosterSave" class="hb-primary" type="button">登録して分析に反映</button></div></div>';document.body.append(d);$w('hbRosterCancel').onclick=closeRosterDialog;$w('hbRosterWorkbook').onclick=()=>{closeRosterDialog();openWorkbook(true)};$w('hbRosterSave').onclick=saveRosterDialog;$w('hbRosterResetMatch').onclick=()=>{resetMatch();rosterMessage('リセットした場合は「登録して分析に反映」をもう一度押してください。')};return d}
function rosterMessage(t){$w('hbRosterMessage').textContent=t}
function renderRosterTeam(i){
 const holder=$w('hbRosterTeams'),d=rosterDraft[i],team=i===0?'A':'B',sheet=data.sheets[0],panel=make('div');panel.className='hb-roster-team';panel.dataset.team=team;
 const title=make('div');title.className='hb-roster-title';title.append(make('span',team+'チーム'));const count=make('span');count.className='hb-roster-count';title.append(count);
 const info=make('div');info.className='hb-roster-info';function label(t,el){const l=make('label');l.append(make('span',t),el);info.append(l)}
 const select=make('select');select.setAttribute('aria-label',team+'チーム選択');const blank=make('option','新しいチームを登録');blank.value='new';select.append(blank);for(const x of masterTeams(sheet).filter(x=>x.registered)){const o=make('option',x.full||x.short);o.value=String(x.row);select.append(o)}select.value=d.slot;
 const full=make('input'),short=make('input');full.placeholder='例：神戸大学';full.value=d.full;short.placeholder='例：神戸大（省略可）';short.value=d.short;full.oninput=()=>d.full=full.value;short.oninput=()=>d.short=short.value;label('登録済チーム',select);label('チーム名',full);label('略称',short);
 select.onchange=()=>{const slot=masterTeams(sheet).find(x=>String(x.row)===select.value);rosterDraft[i]=slot?{slot:String(slot.row),full:slot.full,short:slot.short,players:masterPlayers(sheet,slot.short).slice(0,ROSTER_LIMIT),officials:masterOfficials(sheet,slot.full,slot.short)}:{slot:'new',full:'',short:'',players:[],officials:[]};renderRosterTeam(i);rosterMessage('')};
 const table=make('table');table.className='hb-roster-table';const head=make('thead'),tr=make('tr');for(const t of ['','背番号','選手名','主将'])tr.append(make('th',t));head.append(tr);table.append(head);const body=make('tbody'),update=()=>count.textContent=d.players.filter(p=>String(p.number).trim()&&String(p.name).trim()).length+' / 16人';
 for(let j=0;j<ROSTER_LIMIT;j++){if(!d.players[j])d.players[j]={number:'',name:'',captain:false};const p=d.players[j],row=make('tr'),num=make('input'),nm=make('input'),cap=make('input');num.inputMode='numeric';num.maxLength=2;num.placeholder='No.';num.value=p.number;nm.placeholder='選手名';nm.value=p.name;cap.type='checkbox';cap.checked=p.captain;num.setAttribute('aria-label',team+' '+(j+1)+' 背番号');nm.setAttribute('aria-label',team+' '+(j+1)+' 選手名');cap.setAttribute('aria-label',team+' '+(j+1)+' 主将');
 num.oninput=()=>{const slot=masterTeams(sheet).find(x=>String(x.row)===d.slot),list=slot?masterPlayers(sheet,slot.short):[],oldKnown=list.find(k=>String(k.number)===String(p.number)),known=list.find(k=>Number(k.number)===Number(num.value)&&num.value!=='');p.number=num.value;if(known&&(!nm.value.trim()||oldKnown?.name===nm.value)){nm.value=p.name=known.name}update()};num.addEventListener('paste',e=>{const text=e.clipboardData?.getData('text/plain');if(!text||!/[\t\n\r]/.test(text))return;e.preventDefault();const rows=parseTSV(text);rows.slice(0,ROSTER_LIMIT-j).forEach((r,k)=>{const item=d.players[j+k];item.number=r[0]??'';if(r.length>1)item.name=r[1]??'';if(r[2]!=null)item.captain=/^(c|○|主将|true|1)$/i.test(r[2].trim())});let captainFound=false;for(const item of d.players){if(item.captain&&captainFound)item.captain=false;else if(item.captain)captainFound=true}renderRosterTeam(i);rosterMessage(rows.length>ROSTER_LIMIT-j?'16人分まで貼り付けました。':'選手を貼り付けました。')});nm.oninput=()=>{p.name=nm.value;update()};nm.addEventListener('paste',e=>{const text=e.clipboardData?.getData('text/plain');if(!text||!/[\n\r]/.test(text))return;e.preventDefault();const rows=parseTSV(text);rows.slice(0,ROSTER_LIMIT-j).forEach((r,k)=>d.players[j+k].name=r[0]??'');renderRosterTeam(i);rosterMessage('選手名をまとめて貼り付けました。')});cap.onchange=()=>{d.players.forEach((x,k)=>{if(k!==j)x.captain=false});p.captain=cap.checked;panel.querySelectorAll('input[type=checkbox]').forEach((x,k)=>x.checked=!!d.players[k].captain)};row.append(make('td',String(j+1)));for(const el of [num,nm,cap]){const td=make('td');td.append(el);row.append(td)}body.append(row)}
 table.append(body);const officers=make('div');officers.className='hb-roster-officials';officers.append(make('strong','チーム役員（任意）'));const extra=make('details');extra.append(make('summary','役員E〜Gを表示'));if(!d.officials)d.officials=[];for(let j=0;j<7;j++){if(!d.officials[j])d.officials[j]={name:'',captain:false};const p=d.officials[j],l=make('label');l.className='hb-official-row';const letter=String.fromCharCode(65+j),input=make('input');input.placeholder='役員氏名';input.value=p.name;input.oninput=()=>p.name=input.value;l.append(make('span','役員'+letter),input);(j<4?officers:extra).append(l)}if(d.officials.slice(4).some(p=>p.name))extra.open=true;officers.append(extra);panel.append(title,info,table,officers);const old=holder.querySelector('[data-team="'+team+'"]');if(old)old.replaceWith(panel);else holder.append(panel);update();
}
async function openRosterDialog(){if(!rosterDialog)rosterDialog=makeRosterDialog();rosterDialog.hidden=false;document.body.style.overflow='hidden';$w('hbRosterSave').disabled=true;$w('hbRosterResetMatch').hidden=true;rosterMessage('読み込み中…');try{await init();if(rosterDialog.hidden)return;rosterDraft=[currentRosterDraft('A'),currentRosterDraft('B')];$w('hbRosterTeams').replaceChildren();renderRosterTeam(0);renderRosterTeam(1);rosterMessage('');$w('hbRosterSave').disabled=false}catch(e){rosterMessage(e.message||'選手登録を読み込めません。')}}
function closeRosterDialog(){if(!rosterDialog)return;rosterDialog.hidden=true;if(section.hidden)document.body.style.overflow=''}
function saveRosterDialog(){if(!engine||!rosterDraft)return;try{const result=planRosterRegistration(data.sheets[0],rosterDraft);recordedRosterGuard(result.teams);const patch=result.patch.map(([a,after])=>({a,after,before:engine.raw(data.sheets[0].name,a)??null})).filter(p=>p.before!==p.after);if(patch.length){manualApplying=true;try{for(const p of patch)applyChange(0,p.a,p.after)}finally{manualApplying=false}undoStack.push({sheet:0,patch});if(undoStack.length>40)undoStack.shift();redoStack=[];updateHistoryButtons();if(!saveChanges()){rosterMessage('反映しましたがブラウザへの保存に失敗しました。');return}}if(!section.hidden)showRange();closeRosterDialog();if(!section.hidden)status('選手・チーム登録を反映しました。')}catch(e){const msg=e.message||'選手登録を反映できませんでした。';$w('hbRosterResetMatch').hidden=!/試合記録がある|記録済みです/.test(msg);rosterMessage(msg)}}

// Read the selected official roster and calculated scores directly from the workbook.
const stats0=()=>({goal:0,save:0,miss:0,assist:0,steal:0,turnover:0,block:0,seven:0,penalty:0});
const good=v=>v!=null&&!H.isErr(v)&&v!=='';
const nval=v=>good(v)&&Number.isFinite(Number(v))?Number(v):0;
function renderRunningPreview(){
 const target=$w('runningPreview');if(!target||!engine)return;
 const sheet=data.sheets[3],source=data.sheets[1],table=make('table');table.className='running-preview-table';
 const halves=[[],[]];let half=0;
 for(let r=10;r<=155;r++){
 const team=engine.get(source.name,'B'+r);
 if(team==='period'){const marker=String(engine.get(source.name,'E'+r)||'').replace(/[\s　]/g,'');half=marker==='前半'?0:1;}
 if(team!==null&&team!==undefined&&team!==''&&team!==0)halves[half].push(r);
 }
 const covered=new Set(),merges=new Map();
 for(const [ar,ac,br,bc] of sheet.merges){if(ar<9||ar>10||ac<15||bc>31||br>10)continue;merges.set(H.addr(ar,ac),[br-ar+1,bc-ac+1]);for(let r=ar;r<=br;r++)for(let c=ac;c<=bc;c++)if(r!==ar||c!==ac)covered.add(H.addr(r,c));}
 const title=make('tr');for(const label of ['前半','','後半']){const td=make('td',label);td.colSpan=label?8:1;td.style.fontWeight='bold';title.append(td);}table.append(title);
 for(let r=9;r<=Math.max(66,10+halves[0].length,10+halves[1].length);r++){const tr=make('tr');for(let c=15;c<=31;c++){const addr=H.addr(r,c);if(covered.has(addr))continue;const td=make('td');const span=merges.get(addr);if(span){td.rowSpan=span[0];td.colSpan=span[1];}const st=data.styles[sheet.styles[addr]]||{};let v=null;if(r<=10)v=engine.get(sheet.name,addr);else if(c!==23){const h=c<23?0:1,sourceRow=halves[h][r-11];if(sourceRow)v=engine.get(source.name,H.addr(sourceRow,9+c-(h?24:15)));}td.textContent=H.format(v,st.fmt);if(st.bg)td.style.background=st.bg;if(st.fg)td.style.color=st.fg;if(st.b||r<=10)td.style.fontWeight='bold';tr.append(td);}table.append(tr);}
 target.replaceChildren(table);
}
function refreshAnalysis(){
 if(!engine)return;
 const first=data.sheets[0].name,second=data.sheets[1].name;
 const a=roster('A'),b=roster('B');
 const ta=engine.get(first,'C9'),tb=engine.get(first,'C11');
 window.matchRegistration={A:{shortName:ta,players:a},B:{shortName:tb,players:b}};
 const old=state.players;
 state.players=[...a,...b].map(p=>{
   const id=(p.team==='B'?2000:1000)+Number(p.number), stats=stats0();
   const prior=old.find(x=>x.team===p.team&&Number(x.number)===Number(p.number));
   const r0=p.team==='A'?'R':'Y',gcol=p.team==='A'?'S':'Z';
   for(let r=10;r<=25;r++)if(Number(engine.get(second,r0+r))===Number(p.number)){stats.goal=nval(engine.get(second,gcol+r));break;}
   for(const e of state.events)if(e.playerTeam===p.team&&e.playerNumber!=null&&Number(e.playerNumber)===Number(p.number)&&e.type!=='goal'&&stats[e.type]!==undefined)stats[e.type]++;
   return {...p,id:prior?.id??id,stats};
 });
 state.our=nval(engine.get(second,'S27'));state.opp=nval(engine.get(second,'Z27'));
 const periodScores=Array.from({length:7},()=>[0,0]);
 const periodNames=['前半','後半','第1延長前半','第1延長後半','第2延長前半','第2延長後半','7mTC'];
 let periodIndex=0;
 for(let row=10;row<=155;row++){
   const team=engine.get(second,'B'+row);
   if(team==='period'){const i=periodNames.indexOf(String(engine.get(second,'E'+row)||'').replace(/[\s　]/g,'').replace(/[１２７ｍＴＣ]/g,c=>({'１':'1','２':'2','７':'7','ｍ':'m','Ｔ':'T','Ｃ':'C'}[c])));if(i>=0)periodIndex=i;continue;}
   const action=engine.get(second,'D'+row);
   if(action!=='得点'&&action!=='7m得点')continue;
   if(good(ta)&&team===ta)periodScores[periodIndex][0]++;
   else if(good(tb)&&team===tb)periodScores[periodIndex][1]++;
 }
 window.hbPeriodScores=periodScores;
 renderRunningPreview();
 document.getElementById('goalTeamA').previousElementSibling.textContent=good(ta)?String(ta):'Aチーム';
 document.getElementById('goalTeamB').previousElementSibling.textContent=good(tb)?String(tb):'Bチーム';
 render();
 try{localStorage.setItem('handball-reports-v1',JSON.stringify({teams:{A:{name:ta,players:a},B:{name:tb,players:b}},score:{A:state.our,B:state.opp},match:engine.get(first,'E2'),venue:engine.get(first,'E1'),events:state.events,period:Number(document.getElementById('reportPeriod')?.value||1)}))}catch(e){}
}
function rowUsed(r){return ['B','C','D','E','F','G','H'].some(c=>{let v=engine.raw(data.sheets[1].name,c+r);return v!==undefined&&v!==null&&v!==''})}
const labels={goal:'得点',save:'GKセーブ',miss:'シュートミス',assist:'アシスト',steal:'スティール',turnover:'ミス',block:'ブロック',seven:'7mスロー獲得',penalty:'警告'};
function addLinked(e){
 if(!engine){alert('記録用紙を読み込み中です。少し待ってください。');return false}
 // Official sheets contain only goals, penalties and team timeouts.
 if(!['goal','penalty','timeout'].includes(e.type))return true;
 const team=e.playerTeam==='B'?'B':'A',first=data.sheets[0].name,second=data.sheets[1].name;
 const short=engine.get(first,team==='A'?'C9':'C11');
 const otherPenalty=e.type==='penalty'&&e.penaltyRecipient==='other';
 if(!good(short)||(e.type!=='timeout'&&!otherPenalty&&!roster(team).some(p=>Number(p.number)===Number(e.playerNumber)))){alert('選手名簿を確認してください。');return false}
 let row=10;for(let r=11;r<=155;r++)if(rowUsed(r))row=r;
 const seconds=Math.max(0,Math.floor(e.elapsedSeconds||0)),tm=String(Math.floor(seconds/60)).padStart(2,'0')+String(seconds%60).padStart(2,'0');
 let extra={};
 if(e.type==='timeout'){
   const slots=team==='A'?['D6','E6','G6']:['L6','M6','O6'];
   const slot=slots.find(a=>{const v=engine.raw(second,a);return v==null||v===''});
   if(!slot){alert('記録用紙のタイムアウト欄（3回分）がいっぱいです。');return false}
   extra[slot]=((['前','後','第1延前','第1延後','第2延前','第2延後','7mTC'][Number(e.period)-1]||'前')+' ')+tm.slice(0,2)+':'+tm.slice(2);
 }
 // Mark a change of half before the next official event; keep it part of undo.
 const periods=["前半","後半","第1延長前半","第1延長後半","第2延長前半","第2延長後半","7mTC"];let lastPeriod=1;
 for(let r=10;r<=row;r++)if(engine.raw(second,'B'+r)==='period'){const marker=String(engine.raw(second,'E'+r)||'').replace(/[\s　]/g,'');lastPeriod=periods.indexOf(marker)+1||1;}
 const newPeriod=Number(e.period)>=1&&Number(e.period)<=7?Number(e.period):1;
 if(row+(newPeriod!==lastPeriod?2:1)>155){alert('記録用紙の入力欄がいっぱいです。');return false}
 if(newPeriod!==lastPeriod){row++;extra['B'+row]='period';extra['E'+row]=newPeriod===1?'前　半':newPeriod===2?'後　半':periods[newPeriod-1]}
 row++;
 const vals={B:short,D:e.type==='timeout'?'タイムアウト':e.type==='penalty'?(e.penaltyLabel||'警告'):e.shotCategory==='PT'?'7m得点':'得点',E:tm};
 if(e.type!=='timeout')vals.C=otherPenalty?'その他':Number(e.playerNumber);
 for(let [a,v]of Object.entries(extra))applyChange(1,a,v);
 for(let [c,v]of Object.entries(vals))applyChange(1,c+row,v);
 synced[e.id]={row,vals,extra};engine.reset();return true;
}
function removeLinked(e){
 const rec=synced[e.id];if(!rec)return true;
 if(!engine)return false;
 const second=data.sheets[1].name,fields={...Object.fromEntries(Object.entries(rec.vals||{}).map(([c,v])=>[c+rec.row,v])),...(rec.extra||{})};
 if(Object.entries(fields).some(([a,v])=>engine.raw(second,a)!==v)){alert('シート側で該当記録が編集されています。シートで直接修正してください。');return false}
 for(let a of Object.keys(fields))applyChange(1,a,null);
 delete synced[e.id];engine.reset();return true;
}
function clearMatch(){
 if(!engine)return false;
 for(let r=11;r<=155;r++)for(let c of ['B','C','D','E','F','G','H'])if(engine.raw(data.sheets[1].name,c+r)!=null)applyChange(1,c+r,null);
 for(let c of ['B','C','D','E','F','G','H','J','K','L','M','N','O','P'])applyChange(1,c+'4',null);
 for(let a of ['D6','E6','F6','G6','L6','M6','N6','O6'])applyChange(1,a,null);
 synced={};engine.reset();return true;
}
window.HBLink={add:addLinked,remove:removeLinked,clear:clearMatch,refresh:()=>{refreshAnalysis();store()},ready:()=>!!engine,archiveSnapshot,saveTimer:()=>{if(engine)return store()}};
$w('hbApply').onclick=()=>{if(!engine)return;refreshAnalysis();store();close();};
$w('hbSync').onclick=()=>{if(!engine)return;refreshAnalysis();showRange();status('分析画面と記録用紙を再同期しました。');};
opener.textContent='記録用紙を準備中…';
init().catch(e=>{opener.textContent='記録用紙・Excel編集（再試行）';status(e.message)});
// Print the source workbook's official signature form, not the editing grid.
const SIGN_PRINT_RANGE=[554,28,609,58];
function signatureLayout(sheet){
 const [r1,c1,r2,c2]=SIGN_PRINT_RANGE,x=[0],y=[0];
 for(let c=c1;c<=c2;c++)x.push(x[x.length-1]+(sheet.widths[c]?.w??72));
 for(let r=r1;r<=r2;r++)y.push(y[y.length-1]+(sheet.heights[r]?.h??21));
 const width=x.at(-1),height=y.at(-1),scale=Math.min(194*96/25.4/width,280*96/25.4/height);
 const anchors=new Map(),covered=new Set();
 for(const m of sheet.merges){const [ar,ac,br,bc]=m;if(ar<r1||ac<c1||br>r2||bc>c2)continue;anchors.set(H.addr(ar,ac),m);for(let r=ar;r<=br;r++)for(let c=ac;c<=bc;c++)if(r!==ar||c!==ac)covered.add(H.addr(r,c))}
 const cells=[];
 for(let r=r1;r<=r2;r++)for(let c=c1;c<=c2;c++){
  const a=H.addr(r,c);if(covered.has(a))continue;const [, ,br,bc]=anchors.get(a)||[r,c,r,c];
  cells.push({a,r,c,br,bc,left:x[c-c1],top:y[r-r1],width:x[bc-c1+1]-x[c-c1],height:y[br-r1+1]-y[r-r1]});
 }
 return {cells,width,height,scale,x,y};
}
function signatureFallback(r,c,br,bc){
 const edge=[1,'#222'],full={top:edge,bottom:edge,left:edge,right:edge};
 // Some source style indices are absent in the published workbook; keep its geometry
 // and restore only the basic frame lines in those cells.
 if(r>=573&&r<=595)return {sz:10.5,align:'center',valign:'center',borders:full};
 if(r===597)return {sz:11,align:'center',valign:'center',borders:full};
 if(r===564||r===566||r===568||r===571||r===602||r===604||r===606||r===554||r===555)return {sz:10.5,align:'center',valign:'center',borders:full};
 if(r===559||r===560||r===569)return {sz:10,align:'center',valign:'center',borders:br!==r||bc!==c?full:undefined};
 if(r===567||r===570)return {sz:9,align:'center',valign:'center',borders:full};
 return {sz:10,align:'center',valign:'center'};
}
function signaturePrint(){
 const sheet=data.sheets[0],layout=signatureLayout(sheet),page=make('div'),canvas=make('div');
 page.id='hbSignaturePrintPage';page.setAttribute('aria-label','公式記録用紙・署名欄');
 canvas.className='hb-signature-canvas';Object.assign(canvas.style,{width:layout.width+'px',height:layout.height+'px',transform:'scale('+layout.scale+')',left:((194*96/25.4-layout.width*layout.scale)/2)+'px'});
 const labels=[],measure=document.createElement('canvas').getContext('2d');
 for(const p of layout.cells){
  const {a,r,c,br,bc,left,top,width,height}=p,styleId=sheet.styles[a],known=data.styles[styleId],st=effectiveStyle(0,a,known||(styleId?signatureFallback(r,c,br,bc):{}));
  const raw=engine.get(sheet.name,a),dateFormats={AP559:'yyyy',AU559:'m',AY559:'d'},fmt=st.fmt||(typeof raw==='number'&&raw>10000?dateFormats[a]:undefined),value=H.format(raw,fmt);const box=make('div');box.className='hb-signature-cell';box.dataset.ref=a;
  Object.assign(box.style,{left:left+'px',top:top+'px',width:width+'px',height:height+'px',background:st.bg||'transparent'});
  const borders={...(st.borders||{})};
  // Merged cells can store their outer border on the underlying edge cells.
  for(const side of ['top','bottom','left','right']){
   if(borders[side]||appearance.cells['0!'+a]?.borders)continue;const edge=[];
   if(side==='top'||side==='bottom')for(let cc=c;cc<=bc;cc++)edge.push(H.addr(side==='top'?r:br,cc));
   else for(let rr=r;rr<=br;rr++)edge.push(H.addr(rr,side==='left'?c:bc));
   const choices=edge.map(k=>data.styles[sheet.styles[k]]?.borders?.[side]).filter(Boolean);
   if(choices.length)borders[side]=choices.reduce((a,b)=>a[0]>=b[0]?a:b);
  }
  for(const [side,b] of Object.entries(borders))box.style.setProperty('border-'+side,b[0]+'px solid '+b[1]);
  if(Object.keys(borders).length||st.bg)canvas.append(box);
  if(value==='')continue;
  let textWidth=width,align=st.align==='right'?'right':st.align==='center'||st.align==='distributed'?'center':typeof raw==='number'?'right':'left';
  // Excel lets short headings extend into neighboring empty cells.
  if(r<=560&&align==='left'&&bc===c&&!borders.right){
   for(let cc=c+1;cc<=58;cc++){
    const next=H.addr(r,cc),nstyle=data.styles[sheet.styles[next]];
    if(sheet.cells[next]!=null||nstyle?.borders?.left||nstyle?.borders?.right||sheet.merges.some(m=>m[0]<=r&&m[2]>=r&&m[1]<=cc&&m[3]>=cc))break;
    textWidth+=sheet.widths[cc]?.w??72;
   }
  }
  const label=make('div',value);label.className='hb-signature-label';label.dataset.ref=a;
  let font=(st.sz||10.5)*4/3;const lines=String(value).split('\n');
  const fontSpec=n=>(st.i?'italic ':'')+(st.b?'bold ':'')+n+'px Arial, sans-serif';
  if(measure){measure.font=fontSpec(font);const max=Math.max(...lines.map(t=>measure.measureText(t).width));if(max>textWidth-4&&max>0)font=Math.max(6,font*(textWidth-4)/max)}
  font=Math.max(5,Math.min(font,(height-1)/Math.max(1,lines.length)/1.05));
  Object.assign(label.style,{left:left+'px',top:top+'px',width:textWidth+'px',height:height+'px',fontSize:font+'px',fontWeight:st.b?'bold':'normal',fontStyle:st.i?'italic':'normal',color:st.fg||'#111',textAlign:align,justifyContent:st.valign==='top'?'flex-start':st.valign==='bottom'?'flex-end':'center'});
  labels.push(label);
 }
 canvas.append(...labels);page.append(canvas);
 const printStyle=make('style');printStyle.textContent='@page{size:A4 portrait;margin:7mm}#hbSignaturePrintPage{display:none}@media print{html,body{margin:0!important;padding:0!important;min-width:0!important;min-height:0!important;width:auto!important;height:auto!important;max-width:none!important;max-height:none!important;display:block!important;position:static!important;overflow:visible!important;background:#fff!important}body.hb-signature-print>*{display:none!important}body.hb-signature-print>#hbWorkbook{display:none!important}body.hb-signature-print>#hbSignaturePrintPage{display:block!important;position:relative!important;width:194mm;height:'+((layout.height*layout.scale)*25.4/96).toFixed(3)+'mm;overflow:hidden;break-inside:avoid;page-break-inside:avoid;background:#fff!important;color:#111!important;margin:0 auto!important;print-color-adjust:exact;-webkit-print-color-adjust:exact}.hb-signature-canvas{position:absolute;top:0;transform-origin:top left;font-family:Arial,"Noto Sans JP",Meiryo,sans-serif}.hb-signature-cell,.hb-signature-label{position:absolute;box-sizing:border-box;overflow:hidden}.hb-signature-label{padding:0 2px;white-space:pre;display:flex;flex-direction:column;line-height:1.05}}';
 const oldPage=$w('hbSignaturePrintPage');if(oldPage)oldPage.remove();$w('hbSignaturePrintStyle')?.remove();printStyle.id='hbSignaturePrintStyle';
 document.head.append(printStyle);document.body.append(page);document.body.classList.add('hb-signature-print');
 const cleanup=()=>{document.body.classList.remove('hb-signature-print');page.remove();printStyle.remove();window.removeEventListener('afterprint',cleanup)};
 window.addEventListener('afterprint',cleanup,{once:true});
 try{window.print()}catch(e){cleanup();status('印刷を開始できませんでした。'+e.message)}
}
$w('hbPrint').onclick=()=>{if(!engine)return;if(sheetIndex===0){finishEdit(true);signaturePrint()}else window.print()};

$w('hbExport').onclick=()=>{if(!engine)return;if(!globalThis.XLSX){status('Excel出力ライブラリを読み込めません。ブラウザ保存と印刷は利用できます。');return}try{let book=XLSX.utils.book_new();data.sheets.forEach(s=>{let ws={};for(let[a,v]of Object.entries(s.cells)){if(typeof v==='string'&&v.startsWith('=')){let val=engine.get(s.name,a);ws[a]={f:v.slice(1),t:typeof val==='number'?'n':typeof val==='boolean'?'b':'s',v:H.isErr(val)?val.error:val??''}}else ws[a]={t:typeof v==='number'?'n':typeof v==='boolean'?'b':'s',v};let fmt=effectiveStyle(data.sheets.indexOf(s),a).fmt;if(fmt)ws[a].z=fmt}ws['!ref']='A1:'+H.addr(s.rows,s.cols);ws['!merges']=s.merges.map(([r,c,rr,cc])=>({s:{r:r-1,c:c-1},e:{r:rr-1,c:cc-1}}));ws['!cols']=Array.from({length:s.cols},(_,i)=>({wpx:colWidth(data.sheets.indexOf(s),i+1),hidden:!!s.widths[i+1]?.hidden}));ws['!rows']=Array.from({length:s.rows},(_,i)=>({hpx:rowHeight(data.sheets.indexOf(s),i+1),hidden:!!s.heights[i+1]?.hidden}));XLSX.utils.book_append_sheet(book,ws,s.name)});book.Workbook={CalcPr:{calcMode:'auto',fullCalcOnLoad:true}};XLSX.writeFile(book,'ハンドボール記録用紙.xlsx');status('5シートをExcel出力しました。色・罫線・印刷設定などは簡易版です。') }catch(e){status('Excel出力に失敗しました：'+e.message)}};
})();
