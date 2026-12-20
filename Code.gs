/**
 * CHANCE LAB V14.2. Owner-only, standalone Apps Script project.
 * This script only opens the dedicated CHANCE_LAB_ONLY spreadsheet.
 */
const CHANCE_SHEET_ID = "1l-Pdx382WqwFANi2WDzYRWeiImUPhK68HajlpxG5lwE";
const CHANCE_PROJECT = "CHANCE_LAB_ONLY";
const CHANCE_SCHEMA = 14;
const CHANCE_TZ = "Asia/Jerusalem";
const BASE_LAST = 54086;
const HIST_ROWS = 51087;
const CSV_URL = "https://www.pais.co.il/chance/chance_resultsDownload.aspx";
const ARCHIVE_URL = "https://www.pais.co.il/chance/archive.aspx";
const RANKS = ["7","8","9","10","J","Q","K","A"];
const SUITS = ["תלתן","יהלום","לב","עלה"];
const TABS = {Draws:12,Predictions:19,Competition:16,Learning:11,UserSettings:4};
const FORMULA_RULE = "user_lag_7d_8h_8d_v1";
function ensureFormulaHeaders_(book){
 const groups=[["Predictions",17,["formula_rule","formula_target_draw","formula_ranks_json"]],["Competition",14,["formula_target_draw","formula_hits","formula_status"]]];
 for(const [name,start,headers] of groups){const s=book.getSheetByName(name),range=s.getRange(1,start,1,headers.length),existing=range.getValues()[0];if(existing.every(x=>x===""))range.setValues([headers]);else if(existing.some((x,i)=>x!==headers[i]))throw Error("Unexpected columns in CHANCE LAB "+name+"; refusing overwrite");}
}
function lagFormula_(target,extra){
 const a=extra.find(r=>r[1]===target-7),b=extra.find(r=>r[1]===target-8),f={rule:FORMULA_RULE,target,ranks:[]};
 if(!a||!b||a[0]<b[0])return f;
 const first=(a[2]>>3)&7,heart=(b[2]>>6)&7,diamond=(b[2]>>3)&7,second=first===heart?diamond:heart;
 if(first!==second)f.ranks=[first,second];
 return f;
}
function formulaSame_(a,b){return !a&&!b||!!a&&!!b&&a.rule===b.rule&&a.target===b.target&&Array.isArray(a.ranks)&&Array.isArray(b.ranks)&&a.ranks.length===b.ranks.length&&a.ranks.every((r,i)=>r===b.ranks[i]);}
function formulaResult_(p,r){const f=p.formula;if(!f)return ["","","legacy"];if(f.ranks.length!==2)return [f.target,"","no_two_distinct_or_source"];if(f.target!==r[1])return [f.target,"","target_mismatch"];return [f.target,f.ranks.reduce((n,v)=>n+rankHits_(r[2],v),0),"scored"];}

function chanceBook_(){
 const book=SpreadsheetApp.openById(CHANCE_SHEET_ID), cfg=book.getSheetByName("Config");
 if(!cfg||cfg.getRange("C6").getDisplayValue()!==CHANCE_PROJECT||Number(cfg.getRange("C7").getValue())!==CHANCE_SCHEMA)throw Error("Wrong project/database. Refusing access.");
 Object.keys(TABS).forEach(name=>{if(!book.getSheetByName(name))throw Error("Missing CHANCE LAB tab: "+name)});
 ensureFormulaHeaders_(book);return book;
}
function doGet(){chanceBook_();return HtmlService.createHtmlOutputFromFile("Index").setTitle("CHANCE LAB V14.2");}
function withChanceLock_(fn){const l=LockService.getScriptLock();l.waitLock(30000);try{return fn()}finally{l.releaseLock()}}
function iso_(d){return new Date(d*86400000).toISOString().slice(0,10)}
function day_(s){if(typeof s!=="string"||!/^\d{4}-\d{2}-\d{2}$/.test(s))throw Error("Invalid date");const d=Date.parse(s+"T00:00:00Z")/86400000;if(!Number.isInteger(d)||iso_(d)!==s)throw Error("Invalid date");return d}
function time_(t){return typeof t==="string"&&/^(?:[01]\d|2[0-3]):[0-5]\d$/.test(t)}
function rank_(r){return Number.isInteger(r)&&r>=0&&r<8}
function key_(d,t){return iso_(d)+"|"+t}
function serverStamp_(){return new Date().toISOString()}
function isBefore_(d,t,stamp){return iso_(d)+"T"+t>Utilities.formatDate(stamp?new Date(stamp):new Date(),CHANCE_TZ,"yyyy-MM-dd'T'HH:mm")}
function rows_(s,n,start){start=start||2;let count=s.getLastRow()-start+1;return count>0?s.getRange(start,1,count,n).getValues():[]}
function writeRows_(s,start,values){if(!values.length)return;const end=start+values.length-1;if(s.getMaxRows()<end)s.insertRowsAfter(s.getMaxRows(),end-s.getMaxRows());s.getRange(start,1,values.length,values[0].length).setValues(values)}
function str_(v){return v==null?"":String(v)}
function dateText_(v){return v instanceof Date?Utilities.formatDate(v,CHANCE_TZ,"yyyy-MM-dd"):str_(v)}
function clock_(v){if(v instanceof Date)return Utilities.formatDate(v,CHANCE_TZ,"HH:mm");if(typeof v==="number"&&v>=0&&v<1){let m=Math.round(v*1440)%1440;return String(Math.floor(m/60)).padStart(2,"0")+":"+String(m%60).padStart(2,"0")}return str_(v)}
function stamp_(v){return v instanceof Date?v.toISOString():str_(v)}
function drawRow_(r){return [iso_(r[0])+"|"+r[1],iso_(r[0]),r[1],...Array.from({length:4},(_,i)=>RANKS[(r[2]>>(3*i))&7]),r[3]||"",r[4],r[5]||"",r[2],r[0]]}
function readExtras_(book){
 const s=book.getSheetByName("Draws");
 if(s.getLastRow()<HIST_ROWS+1||Number(s.getRange(HIST_ROWS+1,3).getValue())!==BASE_LAST)throw Error("Historical baseline missing or altered.");
 let last=BASE_LAST;return rows_(s,12,HIST_ROWS+2).map(r=>{const x=[Number(r[11]),Number(r[2]),Number(r[10]),clock_(r[7])||null,str_(r[8]),str_(r[9])||null];if(x[1]!==++last||!Number.isInteger(x[0])||!Number.isInteger(x[2])||x[2]<0||x[2]>4095||x[3]&&!time_(x[3]))throw Error("Invalid draw sequence");return x})
}
function readPredictions_(book){
 let out={};rows_(book.getSheetByName("Predictions"),19).forEach(r=>{
  let d=day_(dateText_(r[1])),t=clock_(r[2]),k=key_(d,t);
  if(str_(r[0])!==k||out[k])throw Error("Duplicate or invalid locked prediction.");
  out[k]={day:d,time:t,at:stamp_(r[3]),user:str_(r[4])===""?null:RANKS.indexOf(str_(r[4])),rank:RANKS.indexOf(str_(r[5])),ch:RANKS.indexOf(str_(r[6])),mode:str_(r[7]),modelId:str_(r[8]),modelName:str_(r[9]),score:Number(r[10]),snapshot:Number(r[11]),snapshotDay:Number(r[12]),slot:Number(r[13]),horizon:Number(r[14]),origin:str_(r[15])}
  if(r[16]!==""){const f={rule:str_(r[16]),target:Number(r[17]),ranks:JSON.parse(str_(r[18]))};if(f.rule!==FORMULA_RULE||f.target!==out[k].snapshot+out[k].horizon||!Array.isArray(f.ranks)||!(f.ranks.length===0||f.ranks.length===2&&f.ranks.every(rank_)&&f.ranks[0]!==f.ranks[1]))throw Error("Invalid stored user formula");out[k].formula=f;}
 });
 return out;
}
function readSettings_(book){let out={custom:{},drafts:{},bindings:{}};rows_(book.getSheetByName("UserSettings"),4).forEach(r=>{let type=str_(r[0]),k=str_(r[1]);if(!Object.prototype.hasOwnProperty.call(out,type)||!k)return;const v=JSON.parse(str_(r[2]));if(v!==null)out[type][k]=v});return out}
function snapshot_(book){const draws=readExtras_(book),p=readPredictions_(book),setting=readSettings_(book);return JSON.stringify({project:CHANCE_PROJECT,schema:CHANCE_SCHEMA,rows:draws,predictions:p,...setting,serverAt:serverStamp_()})}
function getCloudState(){return withChanceLock_(()=>snapshot_(chanceBook_()))}
function safeLabel_(v){return typeof v==="string"&&v.length<180&&!/^[=+\-@]/.test(v)}
function validatePred_(p,k,last,book){
 if(!p||!Number.isInteger(p.day)||!time_(p.time)||key_(p.day,p.time)!==k||p.user!==null&&!rank_(p.user)||!rank_(p.rank)||!rank_(p.ch)||!["morning","rolling"].includes(p.mode)||!safeLabel_(p.modelId)||!safeLabel_(p.modelName)||!Number.isFinite(p.score)||p.score<0||p.score>1||!Number.isInteger(p.snapshot)||p.snapshot<BASE_LAST||p.snapshot>last||!Number.isInteger(p.snapshotDay)||p.snapshotDay>p.day||!Number.isInteger(p.slot)||p.slot<0||p.slot>11||!Number.isInteger(p.horizon)||p.horizon<1||p.horizon>12)throw Error("Invalid prediction.");
 // Model id/name must be a model from this dedicated database.
 const models=rows_(book.getSheetByName("Learning"),11);if(!models.some(r=>r[0]===p.mode&&r[1]===p.modelId&&r[2]===p.modelName))throw Error("Unknown model.");
}
function predictionRow_(k,p,at){return [k,iso_(p.day),p.time,at,p.user===null?"":RANKS[p.user],RANKS[p.rank],RANKS[p.ch],p.mode,p.modelId,p.modelName,p.score,p.snapshot,p.snapshotDay,p.slot,p.horizon,"cloud",p.formula.rule,p.formula.target,JSON.stringify(p.formula.ranks)]}
function samePred_(a,b){return ["day","time","user","rank","ch","mode","modelId","snapshot","snapshotDay","slot","horizon"].every(k=>a[k]===b[k])&&formulaSame_(a.formula,b.formula)}
function submitPredictions(payload){
 return withChanceLock_(()=>{const book=chanceBook_(),p=JSON.parse(payload),input=p.predictions;if(p.project!==CHANCE_PROJECT||!input||typeof input!=="object")throw Error("Wrong project");
 const existing=readPredictions_(book),extra=readExtras_(book),latest=extra.length?extra[extra.length-1][1]:BASE_LAST,stamp=serverStamp_(),add=[];
 if(Object.keys(input).length>12)throw Error("Maximum 12 predictions per request.");
 for(const [k,v] of Object.entries(input)){
   validatePred_(v,k,latest,book);
   if(existing[k]){if(!samePred_(existing[k],v))throw Error("Prediction already locked on another device: "+k);continue}
   if(!isBefore_(v.day,v.time,stamp)||extra.some(r=>r[0]===v.day&&r[3]===v.time))throw Error("Draw already closed: "+k);
   if(v.snapshot!==latest)throw Error("A new draw is available. Sync and lock again.");
   const expected=lagFormula_(v.snapshot+v.horizon,extra);if(!formulaSame_(expected,v.formula))throw Error("User formula does not match available source draws.");v.formula=expected;
   add.push(predictionRow_(k,v,stamp));
 }
 const s=book.getSheetByName("Predictions");writeRows_(s,s.getLastRow()+1,add);refreshCompetition_(book);
 return snapshot_(book);
 })
}
function validateExtra_(r){return Array.isArray(r)&&Number.isInteger(r[0])&&Number.isInteger(r[1])&&Number.isInteger(r[2])&&r[1]>BASE_LAST&&r[2]>=0&&r[2]<=4095&&(!r[3]||time_(r[3]))}
function mergeDraws_(book,incoming,src){
 let existing=readExtras_(book),map=new Map(existing.map(r=>[r[1],r.slice()])),updates=[];
 for(const rr of incoming){
  if(!validateExtra_(rr))throw Error("Invalid incoming draw");
  let r=[rr[0],rr[1],rr[2],rr[3]||null,src,rr[3]?src:null],old=map.get(r[1]);
  if(!old){map.set(r[1],r);continue}
  if(old[0]!==r[0]||old[2]!==r[2]||old[3]&&r[3]&&old[3]!==r[3])throw Error("Published data conflict: "+r[1]);
  let changed=false;if(!old[3]&&r[3]){old[3]=r[3];old[5]=src;changed=true}
  if(src==="archive"&&old[4]!=="archive"){old[4]="archive";changed=true}
  if(src==="archive"&&r[3]&&old[5]!=="archive"){old[5]="archive";changed=true}
  if(changed)updates.push(old);
 }
 const results=[...map.values()].sort((a,b)=>a[1]-b[1]);let prev=BASE_LAST,day=0,seen=new Set;
 for(const r of results){if(r[1]!==++prev||r[0]<day)throw Error("Missing draw or wrong date: "+r[1]);day=r[0];if(r[3]){let k=key_(r[0],r[3]);if(seen.has(k))throw Error("Two draws at same time");seen.add(k)}}
 let s=book.getSheetByName("Draws"),newRows=results.slice(existing.length);
 for(const r of updates)if(r[1]<=BASE_LAST+existing.length)writeRows_(s,HIST_ROWS+1+(r[1]-BASE_LAST),[drawRow_(r)]);
 writeRows_(s,HIST_ROWS+2+existing.length,newRows.map(drawRow_));
}
function submitDraws(payload){return withChanceLock_(()=>{const book=chanceBook_(),p=JSON.parse(payload);if(p.project!==CHANCE_PROJECT||!Array.isArray(p.rows)||!["manual","csv"].includes(p.source))throw Error("Wrong project or source");if(p.rows.length>10000)throw Error("Too many rows in one update");for(const r of p.rows)if(!validateExtra_(r)||iso_(r[0])>Utilities.formatDate(new Date(),CHANCE_TZ,"yyyy-MM-dd")||r[3]&&isBefore_(r[0],r[3]))throw Error("Invalid or future result");mergeDraws_(book,p.rows,p.source);refreshCompetition_(book);return snapshot_(book)})}
function saveSetting(payload){return withChanceLock_(()=>{let book=chanceBook_(),p=JSON.parse(payload),k=p.key,type=p.kind,v=p.value;
 if(p.project!==CHANCE_PROJECT||!["custom","drafts","bindings"].includes(type)||typeof k!=="string")throw Error("Wrong project or setting.");
 if(type==="custom"){day_(k);if(!Array.isArray(v)||v.length>24||v.some(t=>!time_(t)))throw Error("Invalid hours")}
 else{let [date,t]=k.split("|");if(!time_(t)||key_(day_(date),t)!==k)throw Error("Invalid slot");let preds=readPredictions_(book);
 if(type==="drafts"&&v!==null&&!rank_(v))throw Error("Invalid draft");
 if(type==="drafts"&&preds[k])return snapshot_(book);
 if(type==="bindings"){if(!preds[k]||!Number.isInteger(v))throw Error("Invalid manual binding");let r=readExtras_(book).find(x=>x[1]===v&&iso_(x[0])===date&&(!x[3]||x[3]===t));if(!r||isBefore_(day_(date),t))throw Error("Binding does not match result");
 let bindings=readSettings_(book).bindings;if(Object.entries(bindings).some(([i,n])=>i!==k&&n===v))throw Error("Draw already bound to another prediction.");
 if(readExtras_(book).some(x=>x[0]===r[0]&&x[3]===t&&x[1]!==v))throw Error("Conflicting exact time.");}}
 let s=book.getSheetByName("UserSettings"),all=rows_(s,4),index=all.findIndex(r=>r[0]===type&&r[1]===k),row=[type,k,JSON.stringify(v),serverStamp_()];writeRows_(s,index<0?s.getLastRow()+1:index+2,[row]);refreshCompetition_(book);return snapshot_(book);
 })}
function rankHits_(code,r){for(let i=0;i<4;i++)if(((code>>(3*i))&7)===r)return 1;return 0}
function refreshCompetition_(book){
 const p=readPredictions_(book),extra=readExtras_(book),bindings=readSettings_(book).bindings,bykey=new Map,byId=new Map;
 extra.forEach(r=>{byId.set(r[1],r);if(r[3])bykey.set(key_(r[0],r[3]),r)});
 const s=book.getSheetByName("Competition"),old=rows_(s,16),oldKeys=new Map(old.map((r,i)=>[str_(r[0]),i+2])),next=[],metrics=new Map();
 const stamp=serverStamp_();for(const [k,v] of Object.entries(p)){
  let r=bykey.get(k),manual=false;if(!r&&bindings[k]){r=byId.get(bindings[k]);if(!r||r[0]!==v.day||r[3]&&r[3]!==v.time)r=null;else manual=true}
  if(!r){const idx=oldKeys.get(k);if(idx&&old[idx-2][10]!=="pending")writeRows_(s,idx,[[k,iso_(v.day),v.time,"",v.user===null?"":RANKS[v.user],RANKS[v.rank],RANKS[v.ch],"","","","pending","",stamp,v.formula?.target||"","","pending"]]);continue}let u=v.user===null?"":rankHits_(r[2],v.user),a=rankHits_(r[2],v.rank),c=rankHits_(r[2],v.ch),out=v.user===null?(a?"model_only_hit":"model_only_miss"):a&&u?"both":a?"model":u?"user":"neither";
  let data=[k,iso_(v.day),v.time,r[1],v.user===null?"":RANKS[v.user],RANKS[v.rank],RANKS[v.ch],u,a,c,out,manual||r[5]!=="archive"?"manual_match":r[4],stamp,...formulaResult_(v,r)];
  const idx=oldKeys.get(k);if(idx){if(JSON.stringify(old[idx-2].slice(3,12))!==JSON.stringify(data.slice(3,12))||JSON.stringify(old[idx-2].slice(13,16))!==JSON.stringify(data.slice(13,16)))writeRows_(s,idx,[data])}else next.push(data);
  for(const [id,hit] of [[v.modelId,a],["suitmark3",c]].filter((x,i,arr)=>i===0||x[0]!==arr[0][0])){let mk=v.mode+"|"+id,m=metrics.get(mk)||[0,0];m[0]++;m[1]+=hit;metrics.set(mk,m)}
 }
 writeRows_(s,s.getLastRow()+1,next);
 let ls=book.getSheetByName("Learning"),models=rows_(ls,11);if(models.length)ls.getRange(2,9,models.length,2).setValues(models.map(r=>metrics.get(r[0]+"|"+r[1])||[0,0]));
}
function parseCsv_(raw){
 const table=Utilities.parseCsv(raw.replace(/^\uFEFF/,""),raw.split(/\r?\n/)[0].includes(";")?";":","),headers=table.shift().map(x=>x.trim()),c=["תאריך","הגרלה",...SUITS].map(x=>headers.indexOf(x));if(c.some(x=>x<0))throw Error("Unexpected official CSV headers.");
 let rows=[];for(const v of table){let num=Number(v[c[1]]);if(!Number.isInteger(num)||num<=BASE_LAST)continue;let m=String(v[c[0]]).match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);if(!m)throw Error("Wrong published date");let d=day_(m[3]+"-"+m[2].padStart(2,"0")+"-"+m[1].padStart(2,"0")),rs=c.slice(2).map(i=>RANKS.indexOf(String(v[i]).trim()));if(rs.some(x=>x<0))throw Error("Wrong published card");rows.push([d,num,rs.reduce((a,v,i)=>a|(v<<(3*i)),0),null])}return rows.sort((a,b)=>a[1]-b[1])
}
function parseArchiveTimes_(html,rows){
 let map=new Map(rows.map(r=>[r[1],r])),re=/<script\b[^>]*type=["']application\/ld\+json["'][^>]*>([\s\S]*?)<\/script>/gi,match;
 while((match=re.exec(html))){let obj;try{obj=JSON.parse(match[1])}catch(e){continue}let items=Array.isArray(obj)?obj:obj["@graph"]||[obj];for(const event of items){
  if(event?.["@type"]!=="Event")continue;let n=Number(event.identifier);if(!Number.isInteger(n)||n<=BASE_LAST||!event.startDate)continue;
  let d=new Date(event.startDate);if(isNaN(+d)||+d>Date.now())continue;
  let day=day_(Utilities.formatDate(d,CHANCE_TZ,"yyyy-MM-dd")),t=Utilities.formatDate(d,CHANCE_TZ,"HH:mm");
  let prop=(event.additionalProperty||[]).find(x=>x.name==="קלפים זוכים");if(!prop)continue;
  let cards={},rr=/\[(תלתן|יהלום|לב|עלה) (7|8|9|10|J|Q|K|A)\]/g,x;while((x=rr.exec(prop.value)))cards[x[1]]=x[2];if(Object.keys(cards).length!==4)continue;
  let code=SUITS.reduce((a,s,i)=>a|(RANKS.indexOf(cards[s])<<(i*3)),0),r=map.get(n);
  if(r&&(r[0]!==day||r[2]!==code||r[3]&&r[3]!==t))throw Error("Official CSV/archive conflict #"+n);
  if(r)r[3]=t;else map.set(n,[day,n,code,t]);
 }}
 return [...map.values()].sort((a,b)=>a[1]-b[1]);
}
function syncOfficial(){
 // Fetch outside lock; CSV may lag the event archive. Never erase a confirmed draw.
 let csv=UrlFetchApp.fetch(CSV_URL,{muteHttpExceptions:true}),html=UrlFetchApp.fetch(ARCHIVE_URL,{muteHttpExceptions:true});if(csv.getResponseCode()!==200||html.getResponseCode()!==200)throw Error("Public source not available");
 let raw=csv.getContentText("UTF-8");if(!raw.includes("תאריך"))raw=csv.getContentText("windows-1255");
 let rows=parseArchiveTimes_(html.getContentText("UTF-8"),parseCsv_(raw));
 if(!rows.length||rows[0][1]!==BASE_LAST+1)throw Error("Missing official archive after baseline");
 // mergeDraws_ checks all stored/incoming codes, times, duplicates and gaps before writing.
 return withChanceLock_(()=>{let book=chanceBook_();mergeDraws_(book,rows,"archive");refreshCompetition_(book);return snapshot_(book)})
}
function installChanceSync(){const book=chanceBook_();const existing=ScriptApp.getProjectTriggers().filter(t=>t.getHandlerFunction()==="syncOfficial");if(!existing.length)ScriptApp.newTrigger("syncOfficial").timeBased().everyMinutes(15).create();book.getSheetByName("Config").getRange("C15").setValue("Apps Script trigger configured; live sync requires source availability.");return "CHANCE LAB sync trigger configured. No other spreadsheet touched."}
