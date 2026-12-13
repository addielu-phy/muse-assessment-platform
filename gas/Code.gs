/**
 * AI 智慧評量與診斷協作平台 後端（Google Apps Script）
 * 由 Muse 協助製作
 *
 * 功能：
 *  - doPost action=submit：接收學生作答，寫入「作答紀錄」工作表
 *  - doPost action=saveTools：教師把評量工具 JSON 存入「評量工具」工作表（需教師權杖）
 *  - doGet  action=tools：回傳開放中的評量工具清單（學生端讀取）
 *  - doGet  action=results：回傳作答紀錄（需教師權杖）
 *
 * 去識別化原則：作答紀錄含班級座號姓名供教師查詢；若未來接 Gemini AI 批閱，
 * 送往 AI 的內容只含題目與作答文字，不含姓名、座號、信箱（見 gradeWithAI 預留函式）。
 */

// 部署前請改成自訂權杖，並在前端教師後台「設定」填入相同字串
var TEACHER_TOKEN = 'change-me-teacher-token';

var SHEET_RESULTS = '作答紀錄';
var SHEET_TOOLS = '評量工具';
var RESULT_HEADERS = ['時間', '班級', '座號', '姓名', 'Gmail', '工具ID', '評量工具',
  '答對題數', '計分題數', '各題答案(JSON)', '各題對錯(JSON)', '迷思概念'];

function doGet(e) {
  var action = (e.parameter.action || '');
  if (action === 'tools') return jsonOut({ ok: true, tools: readTools() });
  if (action === 'results') {
    if (!checkToken(e.parameter.token)) return jsonOut({ ok: false, error: '教師權杖不正確' });
    return jsonOut({ ok: true, results: readResults() });
  }
  return jsonOut({ ok: true, service: 'muse-assessment-platform', message: '後端運作中' });
}

function doPost(e) {
  var body = {};
  try { body = JSON.parse(e.postData.contents); } catch (err) {
    return jsonOut({ ok: false, error: 'JSON 格式錯誤' });
  }
  if (body.action === 'submit') {
    appendResult(body.record || {});
    return jsonOut({ ok: true });
  }
  if (body.action === 'saveTools') {
    if (!checkToken(body.token)) return jsonOut({ ok: false, error: '教師權杖不正確' });
    saveTools(body.tools || []);
    return jsonOut({ ok: true, count: (body.tools || []).length });
  }
  return jsonOut({ ok: false, error: '未知 action' });
}

function checkToken(token) {
  return token && token === TEACHER_TOKEN && TEACHER_TOKEN !== 'change-me-teacher-token';
}

function getSheet(name, headers) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
    if (headers) sheet.appendRow(headers);
  }
  return sheet;
}

function appendResult(r) {
  var sheet = getSheet(SHEET_RESULTS, RESULT_HEADERS);
  sheet.appendRow([
    r.time || new Date(), r.cls || '', r.seat || '', r.name || '', r.email || '',
    r.toolId || '', r.toolTitle || '', r.correct || 0, r.scored || 0,
    JSON.stringify(r.answers || []), JSON.stringify(r.grades || []),
    (r.misconceptions || []).join('；')
  ]);
}

function readResults() {
  var sheet = getSheet(SHEET_RESULTS, RESULT_HEADERS);
  var values = sheet.getDataRange().getValues();
  var out = [];
  for (var i = 1; i < values.length; i++) {
    var v = values[i];
    if (!v[0]) continue;
    out.push({
      time: String(v[0]), cls: String(v[1]), seat: String(v[2]), name: String(v[3]),
      email: String(v[4]), toolId: String(v[5]), toolTitle: String(v[6]),
      correct: Number(v[7]) || 0, scored: Number(v[8]) || 0,
      answers: safeParse(v[9], []), grades: safeParse(v[10], []),
      misconceptions: v[11] ? String(v[11]).split('；') : []
    });
  }
  return out;
}

function saveTools(tools) {
  var sheet = getSheet(SHEET_TOOLS, ['工具ID', '標題', '開放', '工具JSON', '更新時間']);
  sheet.clearContents();
  sheet.appendRow(['工具ID', '標題', '開放', '工具JSON', '更新時間']);
  tools.forEach(function (t) {
    sheet.appendRow([t.id, t.title, t.open ? '是' : '否', JSON.stringify(t), new Date()]);
  });
}

function readTools() {
  var sheet = getSheet(SHEET_TOOLS, ['工具ID', '標題', '開放', '工具JSON', '更新時間']);
  var values = sheet.getDataRange().getValues();
  var out = [];
  for (var i = 1; i < values.length; i++) {
    if (!values[i][3]) continue;
    var t = safeParse(values[i][3], null);
    if (t) out.push(t);
  }
  return out;
}

function safeParse(text, fallback) {
  try { return JSON.parse(text); } catch (e) { return fallback; }
}

function jsonOut(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

/**
 * 預留：Gemini AI 批閱建構反應題（本版未啟用）
 * 啟用方式：專案設定 > 指令碼屬性新增 GEMINI_API_KEY，
 * 再於 doPost 新增 action=grade 分支呼叫本函式。
 * 去識別化：prompt 只放題目、規準與作答文字，不放姓名座號信箱。
 */
function gradeWithAI(questionStem, rubric, studentAnswer) {
  var key = PropertiesService.getScriptProperties().getProperty('GEMINI_API_KEY');
  if (!key) return { ok: false, error: '尚未設定 GEMINI_API_KEY' };
  var prompt = '你是物理教師的評量助理。依四階規準評閱以下作答，' +
    '回傳 JSON：{"levels":{"向度":階級},"feedback":"具體回饋","nextStep":"下一步建議"}。\n' +
    '題目：' + questionStem + '\n規準：' + JSON.stringify(rubric) +
    '\n學生作答：' + studentAnswer;
  var resp = UrlFetchApp.fetch(
    'https://generativelanguage.googleapis.com/v1beta/models/gemini-2.0-flash:generateContent?key=' + key,
    { method: 'post', contentType: 'application/json',
      payload: JSON.stringify({ contents: [{ parts: [{ text: prompt }] }] }),
      muteHttpExceptions: true });
  return { ok: resp.getResponseCode() === 200, raw: resp.getContentText() };
}
