// ============================================================
// 나의 가계부 — 공용 배포용 Google Apps Script JSON API + AI 주간 리포트 연동 (v15 Public)
// ============================================================

// ★ 아래 비밀번호를 본인만 아는 값으로 꼭 변경한 뒤 배포하세요!
const API_SECRET = '1234';
const VERSION_PROP_KEY = 'LEDGER_LAST_MODIFIED_V1';
const GEMINI_KEY_PROP = 'LEDGER_GEMINI_API_KEY_V1';
const REPORT_DOC_PROP = 'LEDGER_REPORT_DOC_URL_V1';
const GEMINI_MODEL = 'gemini-2.5-flash';

// (선택) 아래에 직접 입력하거나, 웹앱 [리포트] 탭의 AI 연결 설정에서 저장할 수 있습니다.
const DEFAULT_GEMINI_API_KEY = '';
const DEFAULT_REPORT_DOC_URL = '';

function getGeminiApiKey_() {
  const saved = PropertiesService.getDocumentProperties().getProperty(GEMINI_KEY_PROP);
  return String(saved || DEFAULT_GEMINI_API_KEY || '').trim();
}

function getReportDocUrl_() {
  const saved = PropertiesService.getDocumentProperties().getProperty(REPORT_DOC_PROP);
  return String(saved || DEFAULT_REPORT_DOC_URL || '').trim();
}

function getAutoReportEnabled_(ssOpt) {
  try {
    const ss = ssOpt || SpreadsheetApp.getActiveSpreadsheet();
    const rSheet = ss.getSheetByName('주간_리포트');
    if (!rSheet) return true;
    const val = rSheet.getRange('L1').getValue();
    if (val === false) return false;
    const s = String(val).trim().toUpperCase();
    if (s === 'FALSE' || s === 'OFF' || s === '0') return false;
    return true;
  } catch (e) {
    return true;
  }
}

function setAutoReportEnabled_(enabled) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const rSheet = ss.getSheetByName('주간_리포트');
  if (!rSheet) throw new Error('주간_리포트 시트를 찾을 수 없습니다.');
  const flag = !!enabled;
  const cell = rSheet.getRange('L1');
  if (!cell.getDataValidation()) {
    cell.insertCheckboxes();
  }
  cell.setValue(flag);
  return flag;
}

function getReportSignature_() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const rSheet = ss.getSheetByName('주간_리포트');
    if (!rSheet) return '0';
    const enabledBit = getAutoReportEnabled_(ss) ? '1' : '0';
    const lastRow = rSheet.getLastRow();
    if (lastRow < 2) return '1_' + enabledBit;
    const lastCells = rSheet.getRange(lastRow, 1, 1, 2).getDisplayValues()[0];
    return lastRow + '_' + enabledBit + '_' + String(lastCells[0] || '').trim() + '_' + String(lastCells[1] || '').trim().slice(0, 20);
  } catch (e) {
    return '0';
  }
}

function getVersion_() {
  const props = PropertiesService.getDocumentProperties();
  let v = props.getProperty(VERSION_PROP_KEY);
  if (!v) {
    v = String(Date.now());
    props.setProperty(VERSION_PROP_KEY, v);
  }
  return v + '|r:' + getReportSignature_();
}

function bumpVersion_() {
  const v = String(Date.now());
  PropertiesService.getDocumentProperties().setProperty(VERSION_PROP_KEY, v);
  return v + '|r:' + getReportSignature_();
}

// 1) GET 요청: 수정시간(version) 비교 후 변경 시에만 시트 전체 로드
function doGet(e) {
  try {
    const params = (e && e.parameter) || {};
    if (String(params.token || '') !== API_SECRET) {
      return jsonResponse_({ ok: false, error: '비밀번호가 일치하지 않습니다.' });
    }

    const since = String(params.since || '');
    const force = String(params.force || '') === '1';
    const currentVersion = getVersion_();

    // 수정시간이 동일하고 강제 새로고침이 아니면 시트를 읽지 않고 즉시 응답 (초고속)
    if (!force && since && since === currentVersion) {
      return jsonResponse_({ ok: true, unchanged: true, version: currentVersion });
    }

    const data = getLedgerData_();
    return jsonResponse_({ ok: true, unchanged: false, version: currentVersion, data: data });
  } catch (err) {
    return jsonResponse_({ ok: false, error: err.message });
  }
}

// 2) POST 요청: 거래 추가 / 검증 기반 삭제 / 예산 수정
function doPost(e) {
  try {
    const raw = e && e.postData && e.postData.contents ? e.postData.contents : '{}';
    const body = JSON.parse(raw);

    if (String(body.token || '') !== API_SECRET) {
      return jsonResponse_({ ok: false, error: '비밀번호가 일치하지 않습니다.' });
    }

    if (body.action === 'add') {
      addTransaction_(body.payload || {});
      const ver = bumpVersion_();
      return jsonResponse_({ ok: true, version: ver, data: getLedgerData_() });
    }

    if (body.action === 'delete') {
      const deleted = deleteTransactionVerified_(
        body.type,
        Number(body.rowNum),
        String(body.expectedDate || ''),
        Number(body.expectedAmount) || 0,
        String(body.expectedCategory || '')
      );
      if (!deleted) {
        return jsonResponse_({
          ok: false,
          conflict: true,
          error: '다른 기기에서 내역이 변경되어 삭제를 취소하고 최신 목록을 불러왔습니다.',
          version: getVersion_(),
          data: getLedgerData_()
        });
      }
      const ver = bumpVersion_();
      return jsonResponse_({ ok: true, version: ver, data: getLedgerData_() });
    }

    if (body.action === 'update') {
      const updated = updateTransactionVerified_(
        body.type,
        Number(body.rowNum),
        String(body.expectedDate || ''),
        Number(body.expectedAmount) || 0,
        String(body.expectedCategory || ''),
        body.payload || {}
      );
      if (!updated) {
        return jsonResponse_({
          ok: false,
          conflict: true,
          error: '다른 기기에서 내역이 변경되어 수정을 취소하고 최신 목록을 불러왔습니다.',
          version: getVersion_(),
          data: getLedgerData_()
        });
      }
      const ver = bumpVersion_();
      return jsonResponse_({ ok: true, version: ver, data: getLedgerData_() });
    }

    if (body.action === 'updateBudget') {
      updateBudget_(body);
      const ver = bumpVersion_();
      return jsonResponse_({ ok: true, version: ver, data: getLedgerData_() });
    }

    if (body.action === 'toggleAutoReport') {
      const enabled = setAutoReportEnabled_(body.enabled);
      const ver = bumpVersion_();
      return jsonResponse_({ ok: true, enabled: enabled, version: ver, data: getLedgerData_() });
    }

    if (body.action === 'saveReportConfig') {
      const props = PropertiesService.getDocumentProperties();
      if (typeof body.geminiApiKey === 'string') {
        const k = body.geminiApiKey.trim();
        if (k) props.setProperty(GEMINI_KEY_PROP, k);
        else props.deleteProperty(GEMINI_KEY_PROP);
      }
      if (typeof body.reportDocUrl === 'string') {
        const u = body.reportDocUrl.trim();
        if (u) props.setProperty(REPORT_DOC_PROP, u);
        else props.deleteProperty(REPORT_DOC_PROP);
      }
      const ver = bumpVersion_();
      return jsonResponse_({ ok: true, version: ver, data: getLedgerData_() });
    }

    if (body.action === 'generateReport') {
      const result = runWeeklyAiReport_(true);
      const ver = bumpVersion_();
      return jsonResponse_({ ok: true, reportResult: result, version: ver, data: getLedgerData_() });
    }

    return jsonResponse_({ ok: false, error: '알 수 없는 요청입니다.' });
  } catch (err) {
    return jsonResponse_({ ok: false, error: err.message });
  }
}

function jsonResponse_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

// 3) 시트 데이터 로드
function getLedgerData_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const tz = Session.getScriptTimeZone() || 'Asia/Seoul';

  const expSheet = ss.getSheetByName('지출_입력');
  const incSheet = ss.getSheetByName('수입_입력');
  const setSheet = ss.getSheetByName('설정_카테고리');

  const expenseCategories = [];
  const incomeCategories = [];
  const budgetTypeMap = {};

  if (setSheet) {
    const catValues = setSheet.getRange('A4:F16').getValues();
    for (let i = 0; i < catValues.length; i++) {
      const kind = String(catValues[i][0] || '').trim();
      const name = String(catValues[i][1] || '').trim();
      const subStr = String(catValues[i][3] || '').trim();
      const budgetType = String(catValues[i][5] || '생활비').trim();
      if (!name) continue;
      const subs = subStr
        ? subStr.split(',').map(function (s) { return s.trim(); }).filter(Boolean).slice(0, 6)
        : [];
      if (kind === '지출') {
        expenseCategories.push({ name: name, budgetType: budgetType || '생활비', subs: subs });
        budgetTypeMap[name] = budgetType || '생활비';
      } else if (kind === '수입') {
        incomeCategories.push({ name: name, subs: subs });
      }
    }
  }

  let defaultFixedBudget = 0;
  let defaultLivingBudget = 0;
  const monthlyBudgets = {};

  if (setSheet) {
    defaultFixedBudget = Number(setSheet.getRange('H3').getValue()) || 0;
    defaultLivingBudget = Number(setSheet.getRange('I3').getValue()) || 0;
    const bRows = setSheet.getRange('G5:I30').getValues();
    for (let i = 0; i < bRows.length; i++) {
      let ym = bRows[i][0];
      if (!ym) continue;
      if (ym instanceof Date) {
        ym = Utilities.formatDate(ym, tz, 'yyyy-MM');
      } else {
        ym = String(ym).trim();
      }
      monthlyBudgets[ym] = {
        fixed: Number(bRows[i][1]) || 0,
        living: Number(bRows[i][2]) || 0
      };
    }
  }

  function readRows(sheet, type) {
    if (!sheet) return [];
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) return [];
    const numCols = type === 'expense' ? 8 : 5;
    const data = sheet.getRange(2, 1, lastRow - 1, numCols).getValues();
    const list = [];
    for (let i = 0; i < data.length; i++) {
      const rawDate = data[i][0];
      const amount = Number(data[i][1]) || 0;
      if (!rawDate || amount <= 0) continue;
      let dateStr = '';
      if (rawDate instanceof Date) {
        dateStr = Utilities.formatDate(rawDate, tz, 'yyyy-MM-dd');
      } else {
        dateStr = String(rawDate).trim().slice(0, 10);
      }
      if (!/^\d{4}-\d{2}-\d{2}$/.test(dateStr)) continue;
      const category = String(data[i][2] || '').trim();
      const subCategory = String(data[i][3] || '').trim();
      const description = String(data[i][4] || '').trim();
      let budgetType = '수입';
      if (type === 'expense') {
        const colH = String(data[i][7] || '').trim();
        budgetType = colH || budgetTypeMap[category] || '생활비';
      }
      list.push({
        rowNum: i + 2,
        type: type,
        date: dateStr,
        amount: amount,
        category: category,
        subCategory: subCategory,
        description: description,
        budgetType: budgetType
      });
    }
    return list;
  }

  function readWeeklyReports() {
    const rSheet = ss.getSheetByName('주간_리포트');
    if (!rSheet) return [];
    const lastRow = rSheet.getLastRow();
    if (lastRow < 2) return [];
    const rows = rSheet.getRange(2, 1, lastRow - 1, 9).getValues();
    const list = [];
    for (let i = 0; i < rows.length; i++) {
      const r = rows[i];
      const rawDate = r[0];
      const period = String(r[1] || '').trim();
      if (!rawDate && !period) continue;
      let dateStr = '';
      if (rawDate instanceof Date) {
        dateStr = Utilities.formatDate(rawDate, tz, 'yyyy-MM-dd');
      } else {
        dateStr = String(rawDate || '').trim().slice(0, 10);
      }
      const living = Number(r[3]) || 0;
      const fixed = Number(r[4]) || 0;
      const totalExpense = Number(r[5]) || (living + fixed);
      list.push({
        rowNum: i + 2,
        reportDate: dateStr,
        period: period,
        income: Number(r[2]) || 0,
        living: living,
        fixed: fixed,
        totalExpense: totalExpense,
        livingBalance: Number(r[6]) || 0,
        topCategory: String(r[7] || '').trim(),
        insight: String(r[8] || '').trim()
      });
    }
    return list;
  }

  const expenses = readRows(expSheet, 'expense');
  const incomes = readRows(incSheet, 'income');
  const weeklyReports = readWeeklyReports();
  const todayStr = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');

  return {
    today: todayStr,
    defaultFixedBudget: defaultFixedBudget,
    defaultLivingBudget: defaultLivingBudget,
    monthlyBudgets: monthlyBudgets,
    expenseCategories: expenseCategories,
    incomeCategories: incomeCategories,
    transactions: expenses.concat(incomes),
    weeklyReports: weeklyReports,
    autoReportEnabled: getAutoReportEnabled_(ss),
    reportDocUrl: getReportDocUrl_(),
    hasGeminiKey: !!getGeminiApiKey_()
  };
}

// 4) 예산 수정 API
function updateBudget_(body) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const tz = Session.getScriptTimeZone() || 'Asia/Seoul';
  const setSheet = ss.getSheetByName('설정_카테고리');
  if (!setSheet) throw new Error('설정_카테고리 시트를 찾을 수 없습니다.');

  const fixed = Math.max(0, Math.round(Number(body.fixed) || 0));
  const living = Math.max(0, Math.round(Number(body.living) || 0));
  const scope = String(body.scope || 'month');
  const ym = String(body.ym || '').trim();

  if (scope === 'default') {
    setSheet.getRange('H3').setValue(fixed);
    setSheet.getRange('I3').setValue(living);
    return;
  }

  if (!/^\d{4}-\d{2}$/.test(ym)) {
    throw new Error('올바른 연월(yyyy-MM) 형식이 아닙니다.');
  }

  const rows = setSheet.getRange('G5:G30').getValues();
  let targetRow = -1;
  let firstEmpty = -1;

  for (let i = 0; i < rows.length; i++) {
    let val = rows[i][0];
    if (!val) {
      if (firstEmpty === -1) firstEmpty = i + 5;
      continue;
    }
    let key = val instanceof Date ? Utilities.formatDate(val, tz, 'yyyy-MM') : String(val).trim();
    if (key === ym) {
      targetRow = i + 5;
      break;
    }
  }

  if (targetRow !== -1) {
    setSheet.getRange(targetRow, 8, 1, 2).setValues([[fixed, living]]);
  } else {
    const writeRow = firstEmpty !== -1 ? firstEmpty : 31;
    setSheet.getRange(writeRow, 7, 1, 3).setValues([[ym, fixed, living]]);
  }
}

function addTransaction_(payload) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const targetName = payload.type === 'income' ? '수입_입력' : '지출_입력';
  const sheet = ss.getSheetByName(targetName);
  if (!sheet) throw new Error(targetName + ' 시트를 찾을 수 없습니다.');

  const parts = String(payload.date || '').split('-').map(Number);
  if (parts.length !== 3) throw new Error('올바른 날짜를 선택해 주세요.');
  const dateObj = new Date(parts[0], parts[1] - 1, parts[2]);
  const amount = Number(payload.amount) || 0;
  if (amount <= 0) throw new Error('금액을 1원 이상 입력해 주세요.');

  const nextRow = findNextEmptyRow_(sheet);
  sheet.getRange(nextRow, 1, 1, 5).setValues([[
    dateObj,
    amount,
    String(payload.category || '').trim(),
    String(payload.subCategory || '').trim(),
    String(payload.description || '').trim()
  ]]);
}

// 5) 삭제 전 날짜·금액·카테고리 일치 검증 (충돌 방지)
function deleteTransactionVerified_(type, rowNum, expectedDate, expectedAmount, expectedCategory) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const tz = Session.getScriptTimeZone() || 'Asia/Seoul';
  const targetName = type === 'income' ? '수입_입력' : '지출_입력';
  const sheet = ss.getSheetByName(targetName);
  if (!sheet || rowNum < 2) return false;

  const lastDataRow = findNextEmptyRow_(sheet) - 1;
  if (rowNum > lastDataRow) return false;

  // 실제 시트 행의 날짜·금액·카테고리가 요청과 일치하는지 확인
  const actual = sheet.getRange(rowNum, 1, 1, 3).getValues()[0];
  const actualDate = actual[0] instanceof Date
    ? Utilities.formatDate(actual[0], tz, 'yyyy-MM-dd')
    : String(actual[0] || '').trim().slice(0, 10);
  const actualAmount = Number(actual[1]) || 0;
  const actualCategory = String(actual[2] || '').trim();

  if (actualDate !== expectedDate || actualAmount !== expectedAmount || actualCategory !== expectedCategory) {
    return false; // 충돌 감지 -> 삭제 취소
  }

  if (rowNum < lastDataRow) {
    const belowValues = sheet.getRange(rowNum + 1, 1, lastDataRow - rowNum, 5).getValues();
    sheet.getRange(rowNum, 1, belowValues.length, 5).setValues(belowValues);
    sheet.getRange(lastDataRow, 1, 1, 5).clearContent();
  } else {
    sheet.getRange(rowNum, 1, 1, 5).clearContent();
  }
  return true;
}

// 5-2) 수정 전 날짜·금액·카테고리 일치 검증 후 해당 행 직접 수정 (충돌 방지)
function updateTransactionVerified_(type, rowNum, expectedDate, expectedAmount, expectedCategory, payload) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const tz = Session.getScriptTimeZone() || 'Asia/Seoul';
  const targetName = type === 'income' ? '수입_입력' : '지출_입력';
  const sheet = ss.getSheetByName(targetName);
  if (!sheet || rowNum < 2) return false;

  const lastDataRow = findNextEmptyRow_(sheet) - 1;
  if (rowNum > lastDataRow) return false;

  const actual = sheet.getRange(rowNum, 1, 1, 3).getValues()[0];
  const actualDate = actual[0] instanceof Date
    ? Utilities.formatDate(actual[0], tz, 'yyyy-MM-dd')
    : String(actual[0] || '').trim().slice(0, 10);
  const actualAmount = Number(actual[1]) || 0;
  const actualCategory = String(actual[2] || '').trim();

  if (actualDate !== expectedDate || actualAmount !== expectedAmount || actualCategory !== expectedCategory) {
    return false;
  }

  const parts = String(payload.date || '').split('-').map(Number);
  if (parts.length !== 3) throw new Error('올바른 날짜를 선택해 주세요.');
  const dateObj = new Date(parts[0], parts[1] - 1, parts[2]);
  const amount = Number(payload.amount) || 0;
  if (amount <= 0) throw new Error('금액을 1원 이상 입력해 주세요.');

  sheet.getRange(rowNum, 1, 1, 5).setValues([[
    dateObj,
    amount,
    String(payload.category || '').trim(),
    String(payload.subCategory || '').trim(),
    String(payload.description || '').trim()
  ]]);
  return true;
}

function findNextEmptyRow_(sheet) {
  const colA = sheet.getRange('A2:A').getValues();
  for (let i = 0; i < colA.length; i++) {
    if (colA[i][0] === '' || colA[i][0] === null) {
      return i + 2;
    }
  }
  return colA.length + 2;
}

// ============================================================
// 기존 스프레드시트 트리거 (시트 직접 수정 시에도 수정시간 자동 갱신)
// ============================================================

function onOpen() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('홈_달력');
  if (!sheet) return;

  sheet.getRange('C1').setFormula('=DATE(YEAR(TODAY()),MONTH(TODAY()),1)');
  sheet.getRange('B33').setFormula('=TODAY()');
  sheet.getRange('B34').setFormula('=TODAY()');
  sheet.getRange('C37').setFormula('=TODAY()');
}

function onEdit(e) {
  if (!e || !e.range) return;

  const sheet = e.range.getSheet();
  const sheetName = sheet.getName();

  // 시트에서 직접 데이터나 예산을 수정한 경우 버전 타임스탬프 갱신
  if (sheetName === '지출_입력' || sheetName === '수입_입력' || sheetName === '설정_카테고리' || sheetName === '주간_리포트') {
    bumpVersion_();
    return;
  }

  if (sheetName !== '홈_달력') return;

  const row = e.range.getRow();
  const col = e.range.getColumn();

  if (col !== 7 || (row !== 33 && row !== 34)) return;
  if (e.range.getValue() !== true) return;

  const ss = e.source || SpreadsheetApp.getActiveSpreadsheet();
  const targetName = row === 33 ? '지출_입력' : '수입_입력';
  const targetSheet = ss.getSheetByName(targetName);
  const inputRange = sheet.getRange(row, 2, 1, 5);
  const values = inputRange.getValues()[0];
  const statusCell = sheet.getRange('A35');

  if (!values[0] || !values[1]) {
    e.range.setValue(false);
    statusCell.setValue('⚠️ 일자와 금액을 먼저 입력해 주세요.');
    return;
  }

  const nextRow = findNextEmptyRow_(targetSheet);
  targetSheet.getRange(nextRow, 1, 1, 5).setValues([values]);
  sheet.getRange(row, 3, 1, 4).clearContent();
  e.range.setValue(false);
  bumpVersion_();

  const typeLabel = row === 33 ? '지출' : '수입';
  const timeStr = Utilities.formatDate(new Date(), 'Asia/Seoul', 'HH:mm');
  statusCell.setValue('✅ ' + typeLabel + ' 등록 완료 (' + timeStr + ')');
}

function onSelectionChange(e) {
  if (!e || !e.range) return;

  const sheet = e.range.getSheet();
  if (sheet.getName() !== '홈_달력') return;

  const row = e.range.getRow();
  const col = e.range.getColumn();

  if (col < 1 || col > 7 || row < 6 || row > 29) return;

  const dateRow = 6 + Math.floor((row - 6) / 4) * 4;
  const dateVal = sheet.getRange(dateRow, col).getValue();

  if (!(dateVal instanceof Date)) return;

  const targetCell = sheet.getRange('C37');
  const currentVal = targetCell.getValue();
  if (!(currentVal instanceof Date && currentVal.getTime() === dateVal.getTime())) {
    targetCell.setValue(dateVal);
  }

  sheet.getRange('B33:B34').setValues([[dateVal], [dateVal]]);
}


// ============================================================
// (선택) Gemini API 기반 주간 AI 리포트 자동 생성
// Apps Script 트리거에서 runWeeklyAiReport 함수를 매주 실행하도록 연결할 수 있습니다.
// ============================================================

function runWeeklyAiReport() {
  return runWeeklyAiReport_(false);
}

function runWeeklyAiReport_(forceRun) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!forceRun && !getAutoReportEnabled_(ss)) {
    return { skipped: true, reason: '자동 리포트 스위치가 꺼져 있습니다.' };
  }

  const apiKey = getGeminiApiKey_();
  if (!apiKey) {
    throw new Error('Gemini API 키가 설정되지 않았습니다. 웹앱 리포트 탭 또는 Code.gs에 API 키를 입력해 주세요.');
  }

  const tz = Session.getScriptTimeZone() || 'Asia/Seoul';
  const data = getLedgerData_();
  const now = new Date();
  const endStr = Utilities.formatDate(now, tz, 'yyyy-MM-dd');
  const startDate = new Date(now.getTime() - 6 * 24 * 60 * 60 * 1000);
  const startStr = Utilities.formatDate(startDate, tz, 'yyyy-MM-dd');
  const curYm = endStr.slice(0, 7);

  let weekInc = 0;
  let weekLiving = 0;
  let weekFixed = 0;
  let monthLiving = 0;
  const catTotals = {};

  data.transactions.forEach(function (t) {
    if (t.date.slice(0, 7) === curYm && t.type === 'expense' && t.budgetType !== '고정비') {
      monthLiving += t.amount;
    }
    if (t.date >= startStr && t.date <= endStr) {
      if (t.type === 'income') {
        weekInc += t.amount;
      } else {
        if (t.budgetType === '고정비') weekFixed += t.amount;
        else weekLiving += t.amount;
        const c = t.category || '기타';
        catTotals[c] = (catTotals[c] || 0) + t.amount;
      }
    }
  });

  const curBudget = (data.monthlyBudgets && data.monthlyBudgets[curYm])
    ? data.monthlyBudgets[curYm].living
    : data.defaultLivingBudget;
  const livingBalance = (Number(curBudget) || 0) - monthLiving;

  let topCat = '내역 없음';
  let topAmt = 0;
  Object.keys(catTotals).forEach(function (k) {
    if (catTotals[k] > topAmt) {
      topAmt = catTotals[k];
      topCat = k + ' (₩' + topAmt.toLocaleString('ko-KR') + ')';
    }
  });

  const promptText = [
    '당신은 개인 가계부 소비 분석 어시스턴트입니다. 아래 최근 7일 데이터를 바탕으로 핵심 분석과 절약 포인트를 한국어 2~3문장으로 간결하게 작성하세요.',
    '분석 기간: ' + startStr + ' ~ ' + endStr,
    '주간 수입: ₩' + weekInc.toLocaleString('ko-KR'),
    '주간 생활비: ₩' + weekLiving.toLocaleString('ko-KR'),
    '주간 고정비: ₩' + weekFixed.toLocaleString('ko-KR'),
    '당월 생활비 잔액: ₩' + livingBalance.toLocaleString('ko-KR') + ' (예산 ₩' + (Number(curBudget) || 0).toLocaleString('ko-KR') + ')',
    '최다 지출 카테고리: ' + topCat,
    '카테고리별 지출: ' + JSON.stringify(catTotals)
  ].join('\n');

  const apiUrl = 'https://generativelanguage.googleapis.com/v1beta/models/' + encodeURIComponent(GEMINI_MODEL) + ':generateContent?key=' + encodeURIComponent(apiKey);
  const res = UrlFetchApp.fetch(apiUrl, {
    method: 'post',
    contentType: 'application/json',
    muteHttpExceptions: true,
    payload: JSON.stringify({
      contents: [{ parts: [{ text: promptText }] }]
    })
  });

  const statusCode = res.getResponseCode();
  const resJson = JSON.parse(res.getContentText() || '{}');
  if (statusCode < 200 || statusCode >= 300) {
    const errMsg = (resJson.error && resJson.error.message) ? resJson.error.message : ('HTTP ' + statusCode);
    throw new Error('Gemini API 호출 실패: ' + errMsg);
  }

  let insight = '';
  try {
    insight = String(resJson.candidates[0].content.parts[0].text || '').trim().replace(/\s+/g, ' ');
  } catch (e) {
    insight = '주간 소비 분석을 생성했습니다.';
  }

  let rSheet = ss.getSheetByName('주간_리포트');
  if (!rSheet) {
    rSheet = ss.insertSheet('주간_리포트');
    rSheet.getRange('A1:I1').setValues([[
      '리포트 일자', '분석 기간', '주간 수입', '주간 생활비', '주간 고정비', '주간 총지출', '당월 생활비 잔액', '최다 지출 카테고리', '핵심 분석 및 절약 포인트'
    ]]);
  }

  const nextRow = findNextEmptyRow_(rSheet);
  const periodLabel = startStr + ' ~ ' + endStr;
  rSheet.getRange(nextRow, 1, 1, 9).setValues([[
    endStr,
    periodLabel,
    weekInc,
    weekLiving,
    weekFixed,
    '=D' + nextRow + '+E' + nextRow,
    livingBalance,
    topCat,
    insight
  ]]);

  return { skipped: false, period: periodLabel, rowNum: nextRow };
}
