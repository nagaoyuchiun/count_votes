// 使用工作區提供的 Node.js 執行，NODE_PATH 可指向其 node_modules。
import fs from 'node:fs/promises';
import path from 'node:path';
import { spawnSync } from 'node:child_process';
import { createRequire } from 'node:module';
import { fileURLToPath, pathToFileURL } from 'node:url';

const script = fileURLToPath(import.meta.url);
const root = path.resolve(path.dirname(script), '..');
const inputDir = path.join(root, 'work', 'analysis');
const outputDir = path.join(root, 'site', 'dist', 'excel');
const scoreCutoff = 5.33;
const significantScore = -Math.log10(0.05);
const font = 'Microsoft JhengHei';
const headerColor = '#215852';
const percent = '0.00%';
const integer = '#,##0';
const decimal = '0.0000';
const pFormat = '0.000E+00';
function reviewRules(method) {
  return [
    ['綜合覆核分數達門檻', '兩項均可計分時，按未四捨五入的綜合覆核分數判定。分數 ≥ '+method.threshold+' 即納入，每所列一次。'],
    ['綜合覆核分數', '投票率相對落差 ＋ 候選人原始離群分數。兩項以原值直接相加。'],
    ['投票率相對落差', '100 ×（1 − 本所縣市長投票率 ÷ 同行政區其他所合併投票率）。本所低於參照一成記為 10，高於一成記為 −10。'],
    ['參照所合併投票率', '同鄉鎮市區其他所合計投票數除以合計選舉人數。參照至少一所，合計投票數與選舉人數均須大於 0。'],
    ['候選人原始離群分數', '逐所取各候選人 −log₁₀（雙尾原始 p 值）的最大值。「縣市內候選人離群排名」依此分數排列，5.33 分為候選人離群觀察線。'],
    ['議員票對照', '兩選舉各以本身投票數除以選舉人數。表中的差值用議員減縣市長，供查閱同所投票情形。']
  ];
}

// 讓縣市排名與全國清單使用相同欄位、單位和排序數值。
const rankColumns = [
  ['縣市內綜合覆核排名',27,integer],['行政區',15],['村里',22],['投開票所編號',19],
  ['是否達覆核門檻',21],['納入原因',30],['綜合覆核分數',19,decimal],['投票率相對落差（%）',26,decimal],
  ['候選人原始離群分數',26,decimal],['縣市內候選人離群排名',29,integer],
  ['最離群候選人',19],['候選人得票',17,integer],
  ['得票率',14,percent],['基準得票率',17,percent],
  ['超過5.33分',17],['全國校正p值',18,pFormat],['全國校正顯著',19],['縣市校正p值',18,pFormat],
  ['有效票',14,integer],['無效票',14,integer],['投票數',14,integer],['原表列號',15,integer],
  ['縣市長選舉人數',21,integer],['縣市長投票率',19,percent],
  ['議員選舉人數',19,integer],['議員投票數',17,integer],['議員投票率',17,percent],
  ['兩選舉票數差',19,integer],['投票率差（百分點）',25,decimal],
  ['同行政區參照所數',23,integer],['參照所合計投票數',23,integer],['參照所合計選舉人數',25,integer],
  ['參照所合併投票率',23,percent]
];

// 以科學記號保留低於 Excel 浮點數範圍的機率。
function probability(score) {
  if (score == null) return null;
  if (score < 307) return 10 ** -score;
  const exponent = Math.floor(-score);
  const coefficient = 10 ** (-score - exponent);
  return coefficient.toFixed(5) + 'E' + exponent;
}

function passed(score, cutoff, strict = false) {
  if (score == null) return '未評分';
  return (strict ? score > cutoff : score >= cutoff) ? '是' : '否';
}

function col(n) {
  let value = n + 1;
  let out = '';
  while (value > 0) {
    value--;
    out = String.fromCharCode(65 + value % 26) + out;
    value = Math.floor(value / 26);
  }
  return out;
}

function setHeader(sheet, address) {
  const cells = sheet.getRange(address);
  cells.format = {fill: headerColor, font: {name: font, color: '#FFFFFF', bold: true, size: 11},
    horizontalAlignment: 'center', verticalAlignment: 'center', rowHeight: 25};
}

function dataSheet(wb, name, headers, widths, formats, records, tableName) {
  if (headers.length !== widths.length || records.some(row => row.length !== headers.length)) {
    throw new Error(name + ' 欄位數不一致');
  }
  const sheet = wb.worksheets.add(name);
  sheet.showGridLines = false;
  const lastColumn = col(headers.length - 1);
  const lastRow = records.length + 1;
  sheet.getRange('A1:' + lastColumn + '1').values = [headers];
  for (let pos = 0; pos < records.length; pos += 1000) {
    const block = records.slice(pos, pos + 1000);
    sheet.getRange('A' + (pos + 2) + ':' + lastColumn + (pos + 1 + block.length)).values = block;
  }
  const table = sheet.tables.add('A1:' + lastColumn + lastRow, true, tableName);
  table.style = 'TableStyleLight9';
  table.showFilterButton = true;
  table.showBandedRows = false;
  setHeader(sheet, 'A1:' + lastColumn + '1');
  widths.forEach((width, i) => {
    const letter = col(i);
    const sizeToName = ['村里','最離群候選人','候選人'].includes(headers[i]);
    const widestName = sizeToName ? records.reduce((n,row)=>Math.max(n,String(row[i]??'').length),0) : 0;
    sheet.getRange(letter + '1').format.columnWidth = Math.max(width,widestName*2.2+3);
    if (formats[i] && lastRow >= 2) {
      sheet.getRange(letter + '2:' + letter + lastRow).setNumberFormat(formats[i]);
    }
  });
  sheet.freezePanes.freezeRows(1);
  return sheet;
}

function markScores(sheet, address) {
  sheet.getRange(address).conditionalFormats.add('cellIs', {
    operator: 'greaterThan', formula: scoreCutoff,
    format: {fill: '#FFF0D0', font: {bold: true, color: '#963D05'}}
  });
}

function formatScope(scope) {
  if (scope == null) return null;
  return ({district:'同行政區',county:'同縣市'})[scope] ?? scope;
}

function stationRows(county) {
  const candidateOrder = county.stations.filter(s=>s.score!=null).sort((a,b)=>b.score-a.score || Number(a.id)-Number(b.id));
  const candidateRanks = new Map(candidateOrder.map((s,i)=>[s.id,i+1]));
  return county.stations.map((s, i) => {
    const test = s.leader == null ? null : s.tests[s.leader];
    const votes = test == null ? null : s.votes[s.leader];
    const reasons = s.priorityReasons;
    if (!Array.isArray(reasons)) throw new Error(county.name + '第 ' + s.id + ' 所缺少覆核判定');
    const t = s.turnout;
    return [s.reviewScore == null ? null : i + 1, s.district, s.village, s.id,
      reasons.length ? '已達門檻' : '未達門檻', reasons.length ? reasons.join('、') : null,
      s.reviewScore ?? null,s.turnoutPoints ?? null,s.candidatePoints ?? null,candidateRanks.get(s.id) ?? null,
      test ? county.candidates[s.leader] : null, votes, votes == null || !s.valid ? null : votes / s.valid,
      test?.mean ?? null, passed(s.score, scoreCutoff, true), probability(s.adjScore),
      passed(s.adjScore, significantScore), probability(test?.countyAdjScore),
      s.valid, s.invalid, s.cast, s.row, t?.eligible ?? null, t?.rate ?? null,
      t?.councilEligible ?? null, t?.councilCast ?? null, t?.councilRate ?? null,
      t?.voteGap ?? null,t?.rateGap ?? null,t?.peers ?? null,t?.peerCast ?? null,
      t?.peerEligible ?? null,t?.peerRate ?? null];
  });
}

function rankingsTable(wb, name, columns, rows, tableName, method) {
  const sheet = dataSheet(wb,name,columns.map(c=>c[0]),columns.map(c=>c[1]),
    columns.map(c=>c[2]),rows,tableName);
  if (rows.length) {
    const letter = col(columns.findIndex(c=>c[0]==='候選人原始離群分數'));
    markScores(sheet,letter+'2:'+letter+(rows.length+1));
    const combined = col(columns.findIndex(c=>c[0]==='綜合覆核分數'));
    sheet.getRange(combined+'2:'+combined+(rows.length+1)).conditionalFormats.add('cellIs',{
      operator:'greaterThanOrEqual', formula:method.threshold,format:{fill:'#FFF0D0',font:{bold:true,color:'#963D05'}}});
    const review = col(columns.findIndex(c=>c[0]==='是否達覆核門檻'));
    sheet.getRange(review+'2:'+review+(rows.length+1)).conditionalFormats.addCustom(
      '='+review+'2="已達門檻"',{fill:'#FFF0D0',font:{bold:true,color:'#963D05'}});
  }
  return sheet;
}

function candidateRows(county) {
  return county.stations.flatMap(s => county.candidates.map((name, i) => {
    const t = s.tests[i];
    return [s.district, s.village, s.id, s.row, i + 1, name, s.votes[i], s.valid,
      s.valid ? s.votes[i] / s.valid : null, formatScope(t?.scope), t?.peers ?? null, t?.mean ?? null,
      t?.rho ?? null, t?.score ?? null, probability(t?.score), t?.countyAdjScore ?? null,
      probability(t?.countyAdjScore), t?.adjScore ?? null, probability(t?.adjScore),
      passed(t?.adjScore, significantScore)];
  }));
}

function summarySheet(wb, county) {
  const sheet = wb.worksheets.add('縣市摘要');
  sheet.showGridLines = false;
  const totals = county.summary;
  const tally = county.candidates.map((name, i) => [name, totals.totals[i]]);
  const summary = [
    ['縣市', county.name], ['投開票所數', totals.count], ['候選人可評分所數', totals.scored],
    ['綜合可評分所數', totals.reviewScored], ['已達覆核門檻所數', totals.priority],
    ['超過 5.33 分所數', totals.flagged], ['全國校正顯著所數', totals.significant],
    ['離群所投票數', totals.flagCast], ['離群所有效票', totals.flagValid],
    ['離群所無效票', totals.flagInvalid], ['全縣市投票數', totals.cast],
    ['全縣市有效票', totals.valid], ['全縣市無效票', totals.invalid],
    ['第一、二名票差', totals.margin], ['超過 5.33 分所的票差影響', totals.review ? '影響上限可及票差，建議驗票' : '影響上限低於票差']
  ];
  sheet.getRange('A2').values = [[county.name + '長選舉離群統計']];
  sheet.getRange('A2').format.font = {name: font, size: 16, bold: true, color:'#184F48'};
  const start = 4;
  sheet.getRange('A' + start + ':B' + (start + summary.length - 1)).values = summary;
  sheet.getRange('B5:B' + (start + summary.length - 2)).setNumberFormat(integer);
  let row = start + summary.length + 1;
  sheet.getRange('A' + row + ':B' + row).values = [['候選人（號次順序）', '全縣市得票']];
  setHeader(sheet, 'A' + row + ':B' + row);
  row++;
  sheet.getRange('A' + row + ':B' + (row+tally.length-1)).values = tally;
  sheet.getRange('B' + row + ':B' + (row+tally.length-1)).setNumberFormat(integer);
  row += tally.length + 1;
  if (totals.impacts.length) {
    sheet.getRange('A' + row + ':D' + row).values = [['與第一名比較','票差','票差變動上限','上限可及票差']];
    setHeader(sheet, 'A' + row + ':D' + row);
    row++;
    const impactRows = totals.impacts.map(v => [county.candidates[v.candidate],v.gap,v.maxSwing,v.possible?'是':'否']);
    sheet.getRange('A' + row + ':D' + (row+impactRows.length-1)).values = impactRows;
    sheet.getRange('B' + row + ':C' + (row+impactRows.length-1)).setNumberFormat(integer);
    row += impactRows.length + 1;
  }
  const notes = [
    ['原始資料', path.basename(county.source.replaceAll('\\', '/'))],
    ['議員選舉原表', path.basename(county.councilSource.replaceAll('\\', '/'))],
    ['得票率', '候選人得票除以該所有效票。'],
    ['排名', '投開票所依綜合覆核分數由高至低排列，同分依所號排序。無法計分的所列在最後。可使用欄位篩選鈕改依候選人原始離群分數或投票率相對落差排序。'],
    ['全國顯著門檻', '全國可檢定的候選人與投開票所組合經 Holm 校正後，p 值 ≤ 0.05。'],
    ['票差變動上限', '離群所投票數加第一名於離群所得票，再減比較對手於離群所得票。上限涵蓋可能平手的情況。'],
    ['科學記號', '極小 p 值以文字科學記號保存。分數欄保留數值，可用於排序。'],
    ['明細對照', '以「原表列號」定位縣市長選舉來源。「基準得票率」與「所際相關係數」為候選人模型參數。'],
    ...reviewRules(county.reviewMethod)
  ];
  sheet.getRange('A' + row + ':B' + (row+notes.length-1)).values = notes;
  sheet.getRange('A1').format.columnWidth = 39;
  sheet.getRange('B1').format.columnWidth = 38;
  sheet.getRange('C1:D1').format.columnWidth = 21;
  for (let j = row; j < row+notes.length; j++) sheet.mergeCells('B'+j+':D'+j);
  sheet.getRange('A1:B' + (row + notes.length-1)).format.rowHeight = 24;
  sheet.getRange('B' + row + ':B' + (row+notes.length-1)).format.wrapText = true;
  sheet.getRange('A' + row + ':B' + (row+notes.length-1)).format.rowHeight = 38;
  return sheet;
}

async function artifactTools() {
  return import(pathToFileURL(createRequire(import.meta.url).resolve('@oai/artifact-tool')).href);
}

async function loadCounty(file) {
  const county = JSON.parse(await fs.readFile(file, 'utf8'));
  county.stations.sort((a,b) => Number(a.reviewScore == null) - Number(b.reviewScore == null)
    || (b.reviewScore ?? 0) - (a.reviewScore ?? 0) || Number(a.id) - Number(b.id));
  return county;
}

async function exportCounty(file, dest) {
  const { Workbook } = await artifactTools();
  const county = await loadCounty(file);
  const wb = Workbook.create();
  const rows = stationRows(county);
  rankingsTable(wb, '投開票所排名',rankColumns,rows,'StationRanks',county.reviewMethod);
  const candidates = candidateRows(county);
  const detail = dataSheet(wb, '候選人明細',
    ['行政區','村里','投開票所編號','原表列號','候選人號次','候選人','得票數','有效票','得票率','比較範圍','比較所數','基準得票率','所際相關係數','離群分數','原始p值','縣市校正分數','縣市校正p值','全國校正分數','全國校正p值','全國校正顯著'],
    [15,19,19,15,17,18,13,13,14,17,15,17,19,15,18,19,18,19,18,19],
    {3:integer,4:integer,6:integer,7:integer,8:percent,10:integer,11:percent,12:'0.000000',13:decimal,14:pFormat,15:decimal,16:pFormat,17:decimal,18:pFormat},
    candidates, 'CandidateDetail');
  markScores(detail, 'N2:N' + (candidates.length+1));
  summarySheet(wb, county);
  wb.recalculate();
  const check = await wb.inspect({kind:'table',range:'投開票所排名!A1:I3',tableMaxRows:3,tableMaxCols:9,maxChars:1800});
  if (!check.ndjson.includes('投開票所編號')) throw new Error('排名表頭未匯出');
  const previewDir = process.env.EXCEL_PREVIEW_DIR;
  if (previewDir) {
    await fs.mkdir(previewDir, {recursive:true});
    for (const [sheetName, address, key] of [['投開票所排名','A1:J7','ranks'],['投開票所排名','V1:AG7','turnout'],
      ['候選人明細','A1:M7','detail'],['縣市摘要','A1:D' + (39 + county.candidates.length + county.summary.impacts.length),'summary']]) {
      const preview = await wb.render({sheetName,range:address,format:'png',scale:1});
      await fs.writeFile(path.join(previewDir,county.code+'-'+key+'.png'),new Uint8Array(await preview.arrayBuffer()));
    }
  }
  await saveWorkbook(wb,county.code,dest);
  console.log(county.code, county.name, rows.length, candidates.length);
}

async function saveWorkbook(wb,code,dest) {
  const {SpreadsheetFile} = await artifactTools();
  await fs.mkdir(dest,{recursive:true});
  const stage = path.join(root, 'work', 'excel-tool', 'exports');
  await fs.mkdir(stage, {recursive:true});
  const stagingFile = path.join(stage, code + '.xlsx');
  await (await SpreadsheetFile.exportXlsx(wb)).save(stagingFile);
  await fs.copyFile(stagingFile, path.join(dest, code + '.xlsx'));
  // 匯出工具會在暫存檔旁另寫診斷紀錄。
  await fs.rm(stagingFile);
  await fs.rm(stagingFile + '.inspect.ndjson', {force:true});
}

async function exportPriority(filenames) {
  const {Workbook} = await artifactTools();
  const wb = Workbook.create();
  const entries = [];
  const sources = [];
  let method;
  for (const filename of filenames) {
    const c = await loadCounty(path.join(inputDir,filename));
    method ??= c.reviewMethod;
    if (method.threshold!==c.reviewMethod.threshold) throw new Error(c.name+'與其他縣市的覆核門檻不一致');
    const rows = stationRows(c);
    const matched = c.stations.flatMap((s,i) => s.priorityReasons.length
      ? [{code:c.code, id:s.id, score:s.reviewScore, values:[c.code,c.name,...rows[i]]}] : []);
    if (matched.length !== c.summary.priority) throw new Error(c.name+'覆核所數與縣市摘要不符');
    entries.push(...matched);
    sources.push([c.code,c.name,c.summary.priority,c.summary.significant,c.summary.reviewScored,
      path.basename(c.source.replaceAll('\\','/')),path.basename(c.councilSource.replaceAll('\\','/'))]);
  }
  entries.sort((a,b)=>b.score-a.score||a.code.localeCompare(b.code)||Number(a.id)-Number(b.id));
  const columns = [['全國清單序位',19,integer],['縣市代碼',15,'@'],['縣市',15],...rankColumns];
  rankingsTable(wb,'全國覆核清單',columns,entries.map((e,i)=>[i+1,...e.values]),'PriorityStations',method);
  const rules = wb.worksheets.add('判定規則');
  rules.showGridLines=false;
  rules.getRange('A2').values=[['投開票所覆核門檻']];
  rules.getRange('A2').format.font={name:font,size:16,bold:true,color:'#184F48'};
  rules.getRange('A2:B2').format.rowHeight=28;
  rules.getRange('A4:B4').values=[['全國達門檻所數',entries.length]];
  rules.getRange('A6:B6').values=[['指標','計算與判定']];
  setHeader(rules,'A6:B6');
  const notes=[...reviewRules(method),['全國排序','按未四捨五入的綜合覆核分數由高至低排列，同分依縣市代碼、投開票所編號排序。']];
  rules.getRange('A7:B'+(6+notes.length)).values=notes;
  rules.getRange('A1').format.columnWidth=40;
  rules.getRange('B1').format.columnWidth=85;
  rules.getRange('A7:B'+(6+notes.length)).format.rowHeight=48;
  rules.getRange('B7:B'+(6+notes.length)).format.wrapText=true;
  dataSheet(wb,'縣市來源',['縣市代碼','縣市','達覆核門檻所數','候選人校正顯著所數','綜合可評分所數','縣市長選舉原表','議員選舉原表'],
    [15,15,21,27,27,98,98],{0:'@',2:integer,3:integer,4:integer},sources,'CountySources');
  wb.recalculate();
  const check=await wb.inspect({kind:'table',range:'全國覆核清單!A1:J3',tableMaxRows:3,tableMaxCols:10,maxChars:2200});
  if (entries.length && !check.ndjson.includes('已達門檻')) throw new Error('全國清單缺少達門檻資料');
  if (process.env.EXCEL_PREVIEW_DIR) {
    await fs.mkdir(process.env.EXCEL_PREVIEW_DIR,{recursive:true});
    for(const [sheetName,range,key] of [['全國覆核清單','A1:L7','list'],['判定規則','A1:B'+(6+notes.length),'rules'],['縣市來源','A1:F8','sources']]) {
      const preview=await wb.render({sheetName,range,format:'png',scale:1});
      await fs.writeFile(path.join(process.env.EXCEL_PREVIEW_DIR,'priority-'+key+'.png'),new Uint8Array(await preview.arrayBuffer()));
    }
  }
  await saveWorkbook(wb,'priority',outputDir);
  console.log('全國覆核清單',entries.length);
}

if (process.argv[2] === '--file') {
  await exportCounty(path.resolve(process.argv[3]), path.resolve(process.argv[4] ?? outputDir));
} else {
  const filenames = (await fs.readdir(inputDir)).filter(f => /^\d{5}\.json$/.test(f)).sort();
  if (filenames.length !== 22) throw new Error('應有 22 份獨立縣市資料，目前為 ' + filenames.length);
  for (const name of (process.argv[2]==='--priority'?[]:filenames)) {
    // 每個縣市完成後釋放轉圖與匯出的記憶體。
    const child = spawnSync(process.execPath, [script,'--file', path.join(inputDir,name),outputDir], {stdio:'inherit'});
    if (child.status !== 0) process.exit(child.status ?? 1);
  }
  await exportPriority(filenames);
}
