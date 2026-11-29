"use strict";
const {counties, top: nationalTop, reviewTop, priority: nationalPriority, tests: testCount,reviewMethod} = window.ATLAS;
const regions = [
  ["北部",["10017","63000","65000","68000","10018","10004","10002"]],
  ["中部",["10005","66000","10007","10008","10009"]],
  ["南部",["10020","10010","67000","64000","10013"]],
  ["東部",["10015","10014"]],["離島",["10016","09020","09007"]]
];
const countyByCode = Object.fromEntries(counties.map(c=>[c.code,c]));
window.STATIONS = Object.create(null);
const loading = new Map();
function thresholdCell(station){
  return station[14].length ? '<td><span class="badge">已達門檻</span></td>' : '<td>未達門檻</td>';
}
const fmt = v => Number(v).toLocaleString("zh-TW");
const pct = v => v == null ? "—" : (100*v).toFixed(2)+"%";
const reviewFormula = '投票率相對落差 ＋ 候選人原始離群分數';
const e = value => String(value ?? "").replace(/[&<>"']/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"})[c]);
const scoreText = v => v==null ? "—" : v.toFixed(2);
const pText = score => {
  if (score==null) return "—";
  if (score < 3) return +(10**(-score)).toPrecision(3)+"";
  const exponent = -Math.ceil(score);
  return (10**(-score-exponent)).toFixed(2)+" × 10<sup>"+exponent+"</sup>";
};
const main = document.querySelector("main");
const dialog = document.querySelector("#station-dialog");
const sum = key=>counties.reduce((n,c)=>n+c.summary[key],0);
let state = {code:null, all:false, query:"", page:1};
let revision = 0;

function loadCounty(code){
  if(window.STATIONS[code]) return Promise.resolve(window.STATIONS[code]);
  if(!loading.has(code)){
    loading.set(code,new Promise((resolve,reject)=>{
      const script=document.createElement("script");
      script.src="data/"+code+".js";
      const failed=()=>{loading.delete(code);script.remove();reject(new Error("縣市統計資料載入失敗"));};
      script.onload=()=>Array.isArray(window.STATIONS[code])?resolve(window.STATIONS[code]):failed();
      script.onerror=failed;
      document.head.append(script);
    }));
  }
  return loading.get(code);
}
function menu(open){
  document.body.classList.toggle("menu-open",open);
  document.querySelector("#shade").hidden=!open;
  const btn=document.querySelector("#menu-toggle");
  btn.setAttribute("aria-expanded",String(open));
  btn.setAttribute("aria-label",open?"關閉選單":"開啟選單");
}
function setupNavigation(){
  const lists=regions.map(([name,codes])=>'<div class="nav-group">'+name+'</div><div class="nav-list">'+codes.map(code=>{
    const c=countyByCode[code];
    return '<a href="#county/'+code+'">'+c.name+(c.summary.review?'<span class="risk-dot" aria-label="建議驗票複核"></span>':'')+'</a>';
  }).join("")+'</div>').join("");
  document.querySelector("#navigation").innerHTML='<a class="nav-home" href="#home">全國總覽</a>'+lists;
}
function metric(label,value,unit,warm=false){
  return '<div class="stat'+(warm?' warm':'')+'"><span class="stat-label">'+label+'</span><div class="stat-value">'+fmt(value)+'<small>'+unit+'</small></div></div>';
}
function rowHtml(code,s,rank,national=false){
  const [id,district,village,valid,lead,score,,k,baseline]=s;
  const c=countyByCode[code];
  const loc=(national?c.name+" ":"")+district;
  return '<tr class="'+(score>5.33?'flagged':'')+'"><td class="rnk">'+rank+'</td><td class="loc"><strong>'+e(loc)+'</strong><small>'+e(village)+'</small></td><td><button class="plainbtn" data-station="'+e(id)+'" data-county="'+code+'">第 '+e(id)+' 所</button></td><td>'+e(c.candidates[lead]||"—")+'</td><td class="num">'+pct(lead!=null && valid?k/valid:null)+'</td><td class="num">'+pct(baseline)+'</td><td class="num score">'+scoreText(score)+'</td>'+thresholdCell(s)+'</tr>';
}
function table(entries,national=false,byReviewScore=false){
  const rows=entries.map(([code,s,rank])=>{
    if(!byReviewScore)return rowHtml(code,s,rank,national);
    const loc=(national?countyByCode[code].name+' ':'')+s[1];
    return '<tr><td class="rnk">'+rank+'</td><td class="loc"><strong>'+e(loc)+'</strong><small>'+e(s[2])+'</small></td><td><button class="plainbtn" data-county="'+code+'" data-station="'+e(s[0])+'">第 '+e(s[0])+' 所</button></td><td class="num">'+pct(s[15].rate)+'</td><td class="num">'+scoreText(s[17])+'</td><td class="num">'+scoreText(s[18])+'</td><td class="num score"><strong>'+scoreText(s[16])+'</strong></td>'+thresholdCell(s)+'</tr>';
  }).join("");
  const adjustmentHeader='<th scope="col">是否達覆核門檻</th>';
  const columns=byReviewScore?'<th scope="col" class="num">本所投票率</th><th scope="col" class="num">投票率相對落差（%）</th><th scope="col" class="num">原始離群分數</th><th scope="col" class="num">綜合分數</th>':'<th scope="col">最離群候選人</th><th scope="col" class="num">得票率</th><th scope="col" class="num">參照均值</th><th scope="col" class="num">離群分數</th>';
  return '<div class="tablewrap"><table><thead><tr><th class="rnk" scope="col">排名</th><th scope="col">行政區・村里</th><th scope="col">投開票所</th>'+columns+adjustmentHeader+'</tr></thead><tbody>'+rows+'</tbody></table></div>';
}
function rankSelector(){
  return '<select class="rank-select" aria-label="排名指標" id="rank-by"><option value="review">綜合覆核分數</option><option value="candidate">候選人離群分數</option></select>';
}
function reviewOrder(a,b){return (b[16]??-Infinity)-(a[16]??-Infinity)||Number(a[0])-Number(b[0]);}
function priorityPanel(entries,national=false){
  const n=entries.length;
  return '<section class="panel priority-panel"><div class="priority-download">'+(national?'<a class="filelink" href="excel/priority.xlsx" download="全國建議優先核對.xlsx">下載全國核對清單 Excel</a>':'<a class="filelink" href="#method">判定方式</a>')+'</div><details class="detailpane"><summary>建議優先核對 '+fmt(n)+' 所</summary>'+
    '<p>綜合分數＝'+reviewFormula+'。達 '+reviewMethod.threshold+' 分即列入，依分數由高至低排列。</p>'+
    (n?'<div class="priority-table">'+table(entries.map(([code,s],i)=>[code,s,i+1]),national,true)+'</div>':'<p>本縣市沒有投開票所達到覆核門檻。</p>')+'</details></section>';
}
function nationalRanking(){
  const byReviewScore=document.querySelector('#rank-by').value==='review';
  document.querySelector('#national-rank-title').textContent=byReviewScore?'全國綜合覆核分數前十名':'全國候選人離群分數前十名';
  document.querySelector('#national-rows').innerHTML=table((byReviewScore?reviewTop:nationalTop).map(([code,s],i)=>[code,s,i+1]),true,byReviewScore);
}
function home(){
  const review=counties.filter(c=>c.summary.review);
  const regionLinks=regions.map(([label,codes])=>'<div class="region-row"><h3>'+label+'</h3><div class="region-links">'+codes.map(code=>{
    const c=countyByCode[code];return '<a class="'+(c.summary.review?'risk':'')+'" href="#county/'+code+'">'+c.name+'</a>';
  }).join("")+'</div></div>').join("");
  main.innerHTML='<div class="page-heading"><h1>全國投開票所總覽</h1><button class="jumplink" data-jump>查看全國前十名</button></div>'+
    '<section class="stats" aria-label="全國統計">'+metric("投開票所",sum("count"),"所")+metric("離群分數逾 5.33",sum("flagged"),"所")+metric("建議優先核對",sum("priority"),"所")+metric("離群所投票數",sum("flagCast"),"票")+'</section>'+
    '<section class="panel"><div class="panel-heading"><h2>縣市快速導覽</h2><span class="risk-line"><i class="risk-dot"></i>建議驗票複核</span></div><div class="map-layout"><div class="map-area" id="map"></div><div class="region-groups">'+regionLinks+'</div></div>'+
    (review.length?'<div class="review-note">'+review.map(c=>'<a href="#county/'+c.code+'">'+c.name+'</a>的離群所票數可能影響名次，點選縣市查看票差。').join(" ")+'</div>':'')+'</section>'+
    priorityPanel(nationalPriority,true)+'<section class="panel" id="national-ranking"><div class="panel-heading"><h2 id="national-rank-title"></h2>'+rankSelector()+'</div><div id="national-rows"></div></section>';
  nationalRanking();
  const map=document.querySelector("#geo-template").content.cloneNode(true);
  map.querySelectorAll("a[data-code]").forEach(a=>{const c=countyByCode[a.dataset.code];if(c?.summary.review){a.classList.add("is-risk");a.setAttribute("aria-label",c.name+"，建議驗票複核");}a.removeAttribute("target");});
  document.querySelector("#map").append(map);
}
function countyPage(c){
  const s=c.summary, runner=c.candidates[s.runner], winner=c.candidates[s.winner];
  const impact=s.impacts.find(i=>i.possible)||s.impacts[0];
  main.innerHTML='<div class="page-heading"><h1>'+c.name+'投開票所</h1><a class="download" href="excel/'+c.code+'.xlsx" download="'+c.name+'投開票所統計.xlsx">下載統計 Excel</a></div>'+
    '<section class="stats" aria-label="'+c.name+'統計">'+metric("投開票所",s.count,"所")+metric("建議優先核對",s.priority,"所")+metric("離群分數逾 5.33",s.flagged,"所")+metric("前兩名票差",s.margin,"票",s.review)+'</section>'+
    (s.review?'<div class="county-review"><strong>建議驗票複核</strong>'+e(winner)+'與'+e(c.candidates[impact.candidate])+'相差 '+fmt(impact.gap)+' 票，離群所重計對兩人的票差最多可變動 '+fmt(impact.maxSwing)+' 票。</div>':'')+
    '<section class="panel" aria-label="縣市票差"><details class="detailpane"><summary>票數與驗票判斷</summary><p>'+e(winner)+' '+fmt(s.totals[s.winner])+' 票，'+e(runner)+' '+fmt(s.totals[s.runner])+' 票。全縣市 '+fmt(s.cast)+' 張投票中，離群所有效票 '+fmt(s.flagValid)+' 張、無效票 '+fmt(s.flagInvalid)+' 張。</p>'+
    '<p>離群所全部選票重計時，與第二名的票差最多變動 '+fmt(s.impacts[0].maxSwing)+' 票。'+(s.review?'票數規模足以追平或超越領先差距。':'依此上限，各對手皆無法追平。')+' <a class="filelink" href="#method">計算方式</a></p></details></section>'+
    priorityPanel(window.STATIONS[c.code].filter(row=>row[14].length).sort(reviewOrder).map(row=>[c.code,row]))+
    '<section class="panel" id="county-results"><div class="result-heading"><h2 id="results-title"></h2>'+rankSelector()+'</div><div class="results-actions"><button class="action" id="toggle-all" aria-expanded="false">顯示全部 '+fmt(s.count)+' 所</button><input id="search" aria-label="搜尋行政區、村里或投開票所編號" placeholder="搜尋行政區、村里或投開票所編號" type="search" hidden></div><div id="result-body"></div></section>';
  renderRows();
}
function normalize(text){return String(text).normalize("NFKC").toLowerCase().replaceAll("台","臺");}
function matchStation(s,query,c){
  const parts=normalize(query).trim().split(/\s+/).filter(Boolean);
  const base=normalize(c.name+s[1]+s[2]);
  return parts.every(token=>{
    const m=token.match(/^(?:第)?0*(\d+)(?:投開票所|投票所|開票所|所)?$/);
    if(m)return Number(m[1])===Number(s[0]);
    const combined=token.match(/^(.*?)(?:第)?0*(\d+)(?:投開票所|投票所|開票所|所)?$/);
    if(combined)return base.includes(combined[1])&&Number(combined[2])===Number(s[0]);
    return base.includes(token);
  });
}
function renderRows(){
  const c=countyByCode[state.code], rows=window.STATIONS[state.code];
  const byReviewScore=document.querySelector('#rank-by').value==='review';
  const sorted=byReviewScore?rows.slice().sort(reviewOrder):rows;
  const matches=sorted.map((s,i)=>[s,byReviewScore&&s[16]==null?'—':i+1]).filter(([s])=>!state.all||matchStation(s,state.query,c));
  const pages=Math.max(1,Math.ceil(matches.length/20));
  state.page=Math.max(1,Math.min(state.page,pages));
  const start=state.all?(state.page-1)*20:0;
  const pageRows=matches.slice(start,start+(state.all?20:10));
  const content=pageRows.length?table(pageRows.map(([s,rank])=>[c.code,s,rank]),false,byReviewScore):'<p class="empty">查無符合條件的投開票所。</p>';
  const pager='<div class="pagination"><span role="status">'+fmt(matches.length)+' 筆・第 '+state.page+'／'+pages+' 頁</span><button data-page="-1" '+(state.page===1?'disabled':'')+'>上一頁</button><button data-page="1" '+(state.page>=pages?'disabled':'')+'>下一頁</button></div>';
  document.querySelector("#result-body").innerHTML=content+(state.all?pager:"");
  document.querySelector("#results-title").textContent=state.all?"全部投開票所":(byReviewScore?"綜合覆核分數前十名":"候選人離群分數前十名");
  document.querySelector("#toggle-all").textContent=state.all?"收合為前十名":"顯示全部 "+fmt(rows.length)+" 所";
  document.querySelector("#toggle-all").setAttribute("aria-expanded",String(state.all));
  document.querySelector("#search").hidden=!state.all;
}
function methodology(){
  const flagged=sum("flagged"), rare=sum("significant");
  const {206:sihu,507:douliu}=window.ATLAS.yunlinExamples;
  main.innerHTML='<div class="page-heading"><h1>計算方式</h1></div><article class="panel method">'+
    '<h2>「建議優先核對」是什麼意思？</h2>'+
    '<p>網站將縣市長選舉的投票率相對落差與候選人原始離群分數直接相加，<strong>綜合覆核分數達 '+reviewMethod.threshold+' 分</strong>即列入。可先調閱該所原始投開票報告表及領票紀錄，核對差異後再評估是否需要重新驗票。分數無法判定作票或漏報。</p>'+
    '<h2>綜合分數怎麼算？</h2><ol><li><strong>投票率相對落差。</strong>本所縣市長投票率＝（有效票＋無效票）÷ 選舉人數。同區參照投票率＝同鄉鎮市區其他所的總投票數 ÷ 其選舉人數總和。相對落差＝100 ×（1 − 本所投票率 ÷ 同區參照投票率）。比同區低 10% 時取 10，比同區高 10% 時取 −10。</li>'+
    '<li><strong>候選人原始離群分數。</strong>取本所所有候選人中最高的原始離群分數。這個數值同時反映得票率偏高或偏低，可以超過 100 分。</li>'+
    '<li><strong>綜合覆核分數。</strong>'+reviewFormula+'。計算時保留原始精度，綜合分數達 '+reviewMethod.threshold+' 分即列入。議員票數僅供查閱。</li></ol>'+
    '<p>例如，雲林四湖鄉第 206 所的投票率是 '+pct(sihu[15].rate)+'，同鄉其他 '+fmt(sihu[15].peers)+' 所為 '+pct(sihu[15].peerRate)+'。相對落差為 '+scoreText(sihu[17])+'%，原始離群分數為 '+scoreText(sihu[18])+'，綜合為 <strong>'+scoreText(sihu[16])+' 分</strong>。斗六市第 507 所的相對落差為 '+scoreText(douliu[17])+'%，原始離群分數為 '+scoreText(douliu[18])+'，綜合為 <strong>'+scoreText(douliu[16])+' 分</strong>。</p>'+
    '<h2>這次選舉有多少所建議優先核對？</h2>'+
    '<p>全國 '+fmt(sum("count"))+' 所中，'+fmt(sum("reviewScored"))+' 所可計算綜合分數，共 <strong>'+fmt(sum("priority"))+' 所建議優先核對</strong>。若缺少同區投票率參照或可用的候選人離群分數，則保留原始紀錄，綜合分數留白。</p>'+
    '<p>單看候選人得票率，這次全國有 '+fmt(flagged)+' 所原始離群分數超過 5.33。全國共進行 '+fmt(testCount)+' 次候選人比較，以 Holm 方法調整後，其中 '+fmt(rare)+' 所的 p 值達到 0.05 以下（含）。這項校正結果另列於明細，綜合計分使用原始離群分數。</p>'+
    '<h2>一所一筆，取最高分排序</h2><p>每位候選人的得票率為得票數除以該所有效票。同一所取所有候選人中最高離群分數作代表；二人競選時兩人的雙尾分數相同，以號次較小者顯示。同分的投開票所依縣市代碼、所號排序。</p>'+
    '<h2>與同區其他所比較</h2><p>逐所排除自身，取同一鄉鎮市區其他投開票所得票率的等權平均（μ）及樣本變異數（v）。設 h 為各參照所有效票數倒數的平均，以 ρ = max(0, (v / [μ(1−μ)] − h) / (1−h)) 估計所際差異。同區可參照者少於兩所、或候選人的基準全為 0 或 1 時，改用同縣市其他所；明細會標示參照範圍。</p>'+
    '<h2>離群分數怎麼算？</h2><p>以該所有效票數建立貝他－二項分布；ρ 接近零時用二項分布。雙尾 p 值取上下尾較小者的兩倍，上限為 1。離群分數 = −log₁₀(p)。各縣市頁面以暖色標示未四捨五入分數大於 5.33 的投開票所。</p>'+
    '<p>各縣市 Excel 另列只計入該縣市比較次數的結果。</p>'+
    '<h2>離群所票數與驗票提示</h2><p>投開票所的「建議優先核對」提示查核順序。縣市的「建議驗票複核」則看離群所的選票是否足以改變名次。每個超過 5.33 分的投開票所只計一次。離群所投票數包含有效及無效票。對每位對手，票差最多可變動的票數 = 離群所投票數＋領先者在這些所的票數−對手在這些所的票數。這相當於讓該批選票全數計給該對手。只要有一位對手可追平或超越，縣市即標為「建議驗票複核」。</p>'+
    '<p class="subtle">方法參考　<a href="https://mc-stan.org/docs/functions-reference/bounded_discrete_distributions.html">貝他－二項分布</a> · <a href="https://stat.ethz.ch/R-manual/R-devel/library/stats/html/p.adjust.html">Holm 校正</a></p></article>';
}
function sources(){
  main.innerHTML='<div class="page-heading"><h1>資料來源</h1></div><article class="panel method"><h2>縣市長與議員選舉原始計票表</h2><p>採用民國 115 年縣表 3-1 與 3-2，依縣市、鄉鎮市區與所號比對兩種選舉。以下可下載原表。</p><div class="source-list">'+regions.flatMap(r=>r[1]).map(code=>{const c=countyByCode[code];return '<a href="sources/'+code+'.xls" download="'+e(c.source)+'">'+c.name+' 縣市長計票表 <small>縣表 3-1 · XLS</small></a><a href="sources/'+code+'-council.xls" download="'+e(c.councilSource)+'">'+c.name+' 議員計票表 <small>縣表 3-2 · XLS</small></a>';}).join("")+'</div></article><article class="panel method"><h2>行政區地圖</h2><p>內政部國土測繪中心縣市界線（114 年 3 月 18 日版），依政府資料開放授權條款第 1 版繪製，離島另框顯示。</p><p><a href="https://data.gov.tw/dataset/7442">縣市界線資料集</a> · <a href="https://data.gov.tw/license">授權條款</a></p></article>';
}
async function stationDetails(code,id){
  const stamp=revision;
  const rows=await loadCounty(code);
  if(stamp!==revision)return;
  const s=rows.find(row=>row[0]===id),c=countyByCode[code];
  if(!s)return;
  const scope=s[9]==="county"?"同縣市":"同行政區";
  const candidate=c.candidates[s[4]];
  const comparison=candidate && s[8]!=null && s[13]!=null
    ? '參照'+scope+fmt(s[13])+'所，'+e(candidate)+'平均得票率'+pct(s[8])+'。'
    : '缺少可用的參照資料。';
  const reasons=s[14],t=s[15];
  const countText=n=>n==null?'—':fmt(n);
  const reasonText='<strong>'+(reasons.length?'已達門檻':'未達門檻')+'</strong>。'+(s[16]==null?'缺少可用參照，無法計算綜合分數。':'綜合覆核分數 <strong>'+scoreText(s[16])+'</strong> 分（門檻 '+reviewMethod.threshold+' 分）。')+
    '<br>投票率相對落差 '+(s[17]==null?'—':scoreText(s[17])+'%')+'，候選人原始離群分數 '+scoreText(s[18])+'。';
  const turnoutRows=[['縣市長',t.eligible,s[11],t.rate],['議員',t.councilEligible,t.councilCast,t.councilRate]];
  document.querySelector("#dialog-content").innerHTML='<h2>'+e(c.name+s[1])+' 第 '+e(id)+' 所</h2><p class="dialog-summary">'+e(s[2])+'・有效 '+fmt(s[3])+' 票・無效 '+fmt(s[10])+' 票</p><p class="dialog-verdict">'+reasonText+'</p><div class="dialog-table"><table><thead><tr><th>候選人</th><th class="num">得票</th><th class="num">得票率</th></tr></thead><tbody>'+c.candidates.map((name,i)=>'<tr><td>'+e(name)+'</td><td class="num">'+fmt(s[12][i])+'</td><td class="num">'+pct(s[3]?s[12][i]/s[3]:null)+'</td></tr>').join("")+'</tbody></table></div><p class="dialog-summary">最高離群分數 '+scoreText(s[5])+'（調整後 p 值 '+pText(s[6])+'）。'+comparison+'</p>'+
    '<h3>同所投票數與投票率</h3><div class="dialog-table"><table><thead><tr><th>選舉</th><th class="num">應投票人數</th><th class="num">實際投票數</th><th class="num">投票率</th></tr></thead><tbody>'+turnoutRows.map(([label,n,cast,rate])=>'<tr><td>'+label+'</td><td class="num">'+countText(n)+'</td><td class="num">'+countText(cast)+'</td><td class="num">'+pct(rate)+'</td></tr>').join('')+'</tbody></table></div>'+
    '<p class="dialog-summary">'+
    (t.relativeGap==null?'同區缺少可用的參照，無法計算投票率相對落差。':'同區其他 '+fmt(t.peers)+' 所的縣市長投票率為 '+pct(t.peerRate)+'。'+(t.relativeGap===0?'本所投票率與同區相同。':'本所投票率比同區相對'+(t.relativeGap>0?'低 ':'高 ')+scoreText(Math.abs(t.relativeGap))+'%。'))+'</p><a class="filelink" href="#county/'+code+'">'+c.name+'統計</a>';
  dialog.showModal();
}
async function route(){
  const request=++revision;
  const path=location.hash.slice(1)||"home";
  const code=path.startsWith("county/")?path.slice(7):null;
  const c=countyByCode[code];
  const place=c?c.name:path==="method"?"計算方式":path==="sources"?"資料來源":"全國總覽";
  state={code:c?code:null,all:false,query:"",page:1};
  if(dialog.open)dialog.close();
  menu(false);
  document.querySelector("#crumb").textContent=place;
  document.title=place+"｜臺灣選票觀測";
  document.querySelectorAll("#sidebar a").forEach(a=>{const active=a.hash==="#"+(c||["sources","method"].includes(path)?path:"home");a.classList.toggle("active",active);if(active)a.setAttribute("aria-current","page");else a.removeAttribute("aria-current");});
  if(c){
    if(!window.STATIONS[code])main.innerHTML='<p class="empty">正在讀取'+c.name+'統計…</p>';
    try{await loadCounty(code);if(request!==revision)return;countyPage(c);}catch{if(request===revision)main.innerHTML='<p class="empty">無法讀取縣市資料。<button class="action" data-retry>重新載入</button></p>';}
  }else if(path==="method")methodology();
  else if(path==="sources")sources();
  else home();
  window.scrollTo(0,0);
}
document.addEventListener("click",event=>{
  const el=event.target.closest("a,button");
  if(!el)return;
  if(el.id==="skiplink"){event.preventDefault();main.focus();return;}
  if(el.id==="menu-toggle")menu(!document.body.classList.contains("menu-open"));
  if(el.id==="shade"||el.closest("#sidebar")&&el.hash===location.hash)menu(false);
  if(el.hasAttribute("data-jump"))document.querySelector("#national-ranking").scrollIntoView({block:"start"});
  if(el.hasAttribute("data-station"))stationDetails(el.dataset.county,el.dataset.station);
  if(el.id==="close-dialog"||el.closest("#dialog-content")&&el.hash)dialog.close();
  if(el.id==="toggle-all"){state.all=!state.all;state.page=1;state.query="";document.querySelector("#search").value="";renderRows();if(state.all)document.querySelector("#search").focus();}
  if(el.dataset.page){state.page+=Number(el.dataset.page);renderRows();}
  if(el.hasAttribute("data-retry"))route();
});
document.addEventListener("input",event=>{if(event.target.id==="search"){state.query=event.target.value;state.page=1;renderRows();}});
document.addEventListener("change",event=>{if(event.target.id==="rank-by"){state.page=1;if(state.code)renderRows();else nationalRanking();}});
document.addEventListener("keydown",event=>{if(event.key==="Escape")menu(false);});
window.addEventListener("hashchange",route);
setupNavigation();route();
