/**
 * 個資偵探社｜教師評量管理系統
 * 綁定老師的 Google 試算表後，部署為 Apps Script 網頁應用程式。
 */
const SHEET_RECORDS = "學生作答紀錄";
const SHEET_ROSTER = "學生名冊";
const SHEET_DASH = "教師儀表板";
const SHEET_QUESTIONS = "題目分析";
const SHEET_INCOMPLETE = "尚未完成名單";

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("個資偵探社")
    .addItem("更新教師統計儀表板", "refreshDashboard")
    .addItem("建立／檢查名冊工作表", "setupRosterSheet")
    .addToUi();
}

function doGet() {
  ensureBaseSheets_();
  return HtmlService.createHtmlOutputFromFile("Index")
    .setTitle("個資偵探社：我的一天，洩漏了多少秘密？")
    .addMetaTag("viewport", "width=device-width, initial-scale=1");
}

function ensureBaseSheets_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error("找不到綁定的 Google 試算表。");
  let records = ss.getSheetByName(SHEET_RECORDS);
  if (!records) {
    records = ss.insertSheet(SHEET_RECORDS);
    records.appendRow([
      "送出時間","班級","座號","總分",
      "第1關選項","第1關全對","第2關選項","第2關全對",
      "第3關選項","第3關全對","第4關選項","第4關全對",
      "第5關選項","第5關全對"
    ]);
    styleHeader_(records, 14);
  }
  setupRosterSheet();
  return ss;
}

function setupRosterSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_ROSTER);
  if (!sh) sh = ss.insertSheet(SHEET_ROSTER);
  if (sh.getLastRow() === 0) {
    sh.appendRow(["班級","座號"]);
    styleHeader_(sh, 2);
    sh.setFrozenRows(1);
    sh.setColumnWidths(1, 2, 110);
    sh.getRange("A2:B").setNumberFormat("@");
  } else if (sh.getLastRow() >= 1 && sh.getRange(1,1).getValue() !== "班級") {
    sh.insertRowBefore(1);
    sh.getRange(1,1,1,2).setValues([["班級","座號"]]);
    styleHeader_(sh, 2);
  }
  return "名冊工作表已備妥。";
}

function saveQuizResult(data) {
  if (!data || typeof data !== "object") throw new Error("沒有收到有效作答資料。");
  const className = String(data.className || "").trim();
  const seatNumber = String(data.seatNumber || "").trim();
  const score = Number(data.score);
  const answers = Array.isArray(data.answers) ? data.answers : [];

  if (!/^[0-9A-Za-z\u4e00-\u9fff-]{1,10}$/.test(className)) throw new Error("班級格式不正確。");
  if (!/^\d{1,2}$/.test(seatNumber) || Number(seatNumber) < 1 || Number(seatNumber) > 60) throw new Error("座號格式不正確。");
  if (!Number.isInteger(score) || score < 0 || score > 5 || answers.length !== 5) throw new Error("作答資料不完整，請完成五關。");

  const ss = ensureBaseSheets_();
  const sh = ss.getSheetByName(SHEET_RECORDS);
  const row = [new Date(), safeText_(className), safeText_(seatNumber), score];
  for (let i = 0; i < 5; i++) {
    const a = answers[i] || {};
    row.push(String(a.selected || ""));
    row.push(a.correct === true ? "是" : "否");
  }
  sh.appendRow(row);

  // 每次送出後同步更新儀表板；若名冊尚未匯入，仍可看到已提交資料的統計。
  refreshDashboard();
  return {success: true, message: "作答紀錄已寫入試算表。"};
}

function refreshDashboard() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error("找不到綁定的 Google 試算表。");
  ensureBaseSheets_();

  const recordsSh = ss.getSheetByName(SHEET_RECORDS);
  const rosterSh = ss.getSheetByName(SHEET_ROSTER);
  const records = recordsSh.getLastRow() > 1
    ? recordsSh.getRange(2,1,recordsSh.getLastRow()-1,14).getValues() : [];
  const rosterRows = rosterSh.getLastRow() > 1
    ? rosterSh.getRange(2,1,rosterSh.getLastRow()-1,2).getDisplayValues() : [];

  // 名冊以「班級＋座號」為唯一學生鍵。
  const rosterMap = new Map();
  rosterRows.forEach(r => {
    const c = String(r[0] || "").trim(), s = normalizeSeat_(r[1]);
    if (c && s) rosterMap.set(c + "|" + s, {className:c, seat:s});
  });

  // 同一學生多次挑戰時，儀表板以最新一次作答計算；原始紀錄仍全部保留。
  const latest = new Map();
  records.forEach(r => {
    const c = String(r[1] || "").trim(), s = normalizeSeat_(r[2]);
    if (!c || !s) return;
    const key = c + "|" + s;
    const ts = r[0] instanceof Date ? r[0].getTime() : new Date(r[0]).getTime();
    const old = latest.get(key);
    if (!old || (Number.isFinite(ts) && ts >= old.ts)) latest.set(key, {row:r, ts:Number.isFinite(ts)?ts:0, className:c, seat:s});
  });

  const allKeys = new Set([...rosterMap.keys(), ...latest.keys()]);
  const classNames = [...new Set([
    ...[...rosterMap.values()].map(x=>x.className),
    ...[...latest.values()].map(x=>x.className)
  ])].sort((a,b)=>a.localeCompare(b,"zh-Hant",{numeric:true}));

  const completed = [...latest.keys()];
  const registeredCount = rosterMap.size;
  const completedRegistered = completed.filter(k=>rosterMap.has(k)).length;
  const completionRate = registeredCount ? completedRegistered/registeredCount : null;
  const latestScores = [...latest.values()].map(x=>Number(x.row[3])).filter(n=>Number.isFinite(n));
  const avgScore = latestScores.length ? latestScores.reduce((a,b)=>a+b,0)/latestScores.length : 0;

  // 總覽儀表板
  let dash = getOrCreate_(ss, SHEET_DASH);
  dash.clear();
  dash.getCharts().forEach(ch=>dash.removeChart(ch));
  dash.getRange("A1:F1").merge().setValue("個資偵探社｜教師教學評量儀表板");
  dash.getRange("A1").setFontSize(16).setFontWeight("bold").setFontColor("#ffffff").setBackground("#7055a5");
  dash.getRange("A3:B7").setValues([
    ["統計指標","目前結果"],
    ["名冊學生人數",registeredCount],
    ["已完成學生人數",completedRegistered],
    ["尚未完成學生人數",Math.max(0,registeredCount-completedRegistered)],
    ["最新一次平均得分",Number(avgScore.toFixed(2))]
  ]);
  dash.getRange("D3:E4").setValues([
    ["整體完成率", completionRate === null ? "尚未匯入名冊" : completionRate],
    ["累計提交次數", records.length]
  ]);
  dash.getRange("A3:B3").setFontWeight("bold").setBackground("#eee6f8");
  dash.getRange("D3:E3").setFontWeight("bold").setBackground("#eee6f8");
  dash.getRange("E3").setNumberFormat("0.0%");
  dash.getRange("A9:F9").setValues([["班級","名冊人數","已完成","尚未完成","完成率","最新平均分"]]);
  const classRows = classNames.map(c=>{
    const rosterCount = [...rosterMap.values()].filter(x=>x.className===c).length;
    const doneKeys = [...latest.keys()].filter(k=>k.startsWith(c+"|") && rosterMap.has(k));
    const scores = [...latest.values()].filter(x=>x.className===c).map(x=>Number(x.row[3])).filter(n=>Number.isFinite(n));
    return [c,rosterCount,doneKeys.length,Math.max(0,rosterCount-doneKeys.length),rosterCount?doneKeys.length/rosterCount:"",scores.length?Number((scores.reduce((a,b)=>a+b,0)/scores.length).toFixed(2)):""];
  });
  if (classRows.length) dash.getRange(10,1,classRows.length,6).setValues(classRows);
  if (classRows.length) dash.getRange(10,5,classRows.length,1).setNumberFormat("0.0%");
  dash.getRange("A9:F9").setFontWeight("bold").setBackground("#eee6f8");
  dash.setFrozenRows(9);
  dash.autoResizeColumns(1,6);

  // 題目正確率：以每位學生最新一次作答為基礎。
  let qsh = getOrCreate_(ss, SHEET_QUESTIONS);
  qsh.clear();
  qsh.getRange(1,1,1,4).setValues([["關卡","有效作答人數","答對人數","正確率"]]);
  const qRows = [];
  for (let i=0;i<5;i++) {
    const valid = [...latest.values()].filter(x=>String(x.row[5+i*2]||"")==="是" || String(x.row[4+i*2]||"").trim()!=="");
    const right = valid.filter(x=>String(x.row[5+i*2]||"")==="是").length;
    qRows.push(["第"+(i+1)+"關",valid.length,right,valid.length?right/valid.length:0]);
  }
  qsh.getRange(2,1,qRows.length,4).setValues(qRows);
  qsh.getRange(1,1,1,4).setFontWeight("bold").setBackground("#eee6f8");
  qsh.getRange(2,4,5,1).setNumberFormat("0.0%");
  qsh.autoResizeColumns(1,4);

  // 尚未完成名單：必須先填妥學生名冊，才可判斷誰尚未完成。
  let ish = getOrCreate_(ss, SHEET_INCOMPLETE);
  ish.clear();
  ish.getRange(1,1,1,3).setValues([["班級","座號","狀態"]]);
  const incomplete = [...rosterMap.entries()]
    .filter(([k])=>!latest.has(k))
    .map(([k,v])=>[v.className,v.seat,"尚未完成"]);
  if (incomplete.length) ish.getRange(2,1,incomplete.length,3).setValues(incomplete);
  ish.getRange(1,1,1,3).setFontWeight("bold").setBackground("#eee6f8");
  ish.autoResizeColumns(1,3);

  // 圖表
  if (classRows.length) {
    const chart = dash.newChart().asColumnChart()
      .addRange(dash.getRange(9,1,Math.max(2,classRows.length+1),1))
      .addRange(dash.getRange(9,3,Math.max(2,classRows.length+1),1))
      .setPosition(3,8,0,0).setOption("title","各班已完成闖關人數")
      .setOption("legend",{position:"none"}).build();
    dash.insertChart(chart);
  }
  const qChart = qsh.newChart().asBarChart()
    .addRange(qsh.getRange(1,1,6,1))
    .addRange(qsh.getRange(1,4,6,1))
    .setPosition(2,6,0,0).setOption("title","五關答題正確率")
    .setOption("hAxis",{format:"0%"}).setOption("legend",{position:"none"}).build();
  qsh.insertChart(qChart);

  dash.getRange("A17:F18").merge()
    .setValue("統計口徑：同一班級座號重複作答時，以最新一次作答計算；原始紀錄全部保留。尚未完成名單需先在「學生名冊」填入全班班級與座號。")
    .setWrap(true).setFontColor("#665b73");
  dash.setColumnWidths(1,6,120);
  return {success:true, message:"教師儀表板已更新。"};
}

function getOrCreate_(ss, name) {
  return ss.getSheetByName(name) || ss.insertSheet(name);
}
function styleHeader_(sh, cols) {
  sh.getRange(1,1,1,cols).setFontWeight("bold").setBackground("#eee6f8");
  sh.setFrozenRows(1);
}
function normalizeSeat_(v) {
  const s=String(v||"").trim();
  if (!s) return "";
  const n=Number(s);
  return Number.isFinite(n) ? String(n) : s;
}
function safeText_(s) {
  s=String(s);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}
