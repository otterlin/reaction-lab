/**
 * ============================================================
 * 國中自然第一冊 4-1 反應時間測定 × 神經路徑排序測驗 × 線上議課建議 整合 Apps Script
 * 搭配網站：
 *  1. 公開授課入口網與線上議課建議表：https://otterlin.github.io/reaction-lesson-hub/
 *  2. 五合一反應時間綜合實驗室（含神經路徑排序遊戲）：https://otterlin.github.io/reaction-lab/
 * ============================================================
 * 【3 步驟快速部署】
 * 1. 新增一份空白 Google 試算表 →「擴充功能」→「Apps Script」。
 * 2. 將本檔案程式碼完整貼上並儲存（Ctrl+S）。
 * 3. 點右上角「部署」→「新增部署作業」→「網頁應用程式」：
 *    - 執行身分：我
 *    - 誰可以存取：所有人
 * 4. 複製產生的 /exec 網址，即可同時串接：
 *    「學生四合一反應數據」、「神經傳導路徑排序測驗正確率」與「教師線上議課建議表」！
 */

const DATA_SHEET_NAME = '反應時間數據';
const DASHBOARD_SHEET_NAME = '全班統計與圖表';
const PATHWAY_SHEET_NAME = '神經路徑測驗';
const NERVOUS_SHEET_NAME = '中樞周圍填圖測驗';
const FEEDBACK_SHEET_NAME = '議課建議紀錄';

const HEADERS = [
  '上傳時間', '班級座號', '學生姓名', '測定模式',
  '第1次(ms)', '第2次(ms)', '第3次(ms)', '第4次(ms)', '第5次(ms)',
  '五次平均(ms)', '標準差SD(ms)', '第5-第1變化(ms)', '補充數值(環數/平均cm)'
];

const PATHWAY_HEADERS = [
  '送出時間', '班級座號', '學生姓名', '總分(100)', '首次答對題數(4)', '正確率(%)',
  'Q1_視覺接尺', 'Q2_聽覺聲音', 'Q3_神槍手小腦', 'Q4_縮手反射', '耗時(秒)', '錯誤迷思與診斷紀錄'
];

const NERVOUS_HEADERS = [
  '送出時間', '班級座號', '學生姓名', '總分(100)', '答對格數(8)', '錯題數',
  '①大腦', '②小腦', '③腦幹', '④脊髓', '⑤腦神經', '⑥脊神經', '⑦中樞神經', '⑧周圍神經',
  '耗時(秒)', '錯題與迷思摘要'
];

const FEEDBACK_HEADERS = [
  '送出時間', '觀課教師姓名', '服務學校/領域',
  '維度1_自主定標(1-5)', '維度2_變因選關(1-5)', '維度3_大數據論證(1-5)', '維度4_素養反思(1-5)',
  '最值得肯定的亮點', '觀察到的學生困難或迷思', '議課精進與推廣建議'
];

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('📊 反應時間實驗室')
    .addItem('1. 初始化全部資料表（反應數據＋神經路徑測驗＋議課紀錄）', 'setupClassDashboard')
    .addItem('2. 清空學生反應測試數據（保留標題）', 'clearAllRecords')
    .addToUi();
}

function getOrCreateDataSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(DATA_SHEET_NAME);
  if (!sheet) sheet = ss.insertSheet(DATA_SHEET_NAME);
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(HEADERS);
    sheet.getRange(1, 1, 1, HEADERS.length)
      .setBackground('#0F172A').setFontColor('#FFFFFF').setFontWeight('bold').setHorizontalAlignment('center');
    sheet.setFrozenRows(1);
  } else if (sheet.getLastColumn() < HEADERS.length) {
    sheet.getRange(1, 13).setValue(HEADERS[12])
      .setBackground('#0F172A').setFontColor('#FFFFFF').setFontWeight('bold').setHorizontalAlignment('center');
  }
  return sheet;
}

function getOrCreatePathwaySheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(PATHWAY_SHEET_NAME);
  if (!sheet) sheet = ss.insertSheet(PATHWAY_SHEET_NAME);
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(PATHWAY_HEADERS);
    sheet.getRange(1, 1, 1, PATHWAY_HEADERS.length)
      .setBackground('#831843').setFontColor('#FFFFFF').setFontWeight('bold').setHorizontalAlignment('center');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function getOrCreateNervousSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(NERVOUS_SHEET_NAME);
  if (!sheet) sheet = ss.insertSheet(NERVOUS_SHEET_NAME);
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(NERVOUS_HEADERS);
    sheet.getRange(1, 1, 1, NERVOUS_HEADERS.length)
      .setBackground('#065F46').setFontColor('#FFFFFF').setFontWeight('bold').setHorizontalAlignment('center');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function getOrCreateFeedbackSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(FEEDBACK_SHEET_NAME);
  if (!sheet) sheet = ss.insertSheet(FEEDBACK_SHEET_NAME);
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(FEEDBACK_HEADERS);
    sheet.getRange(1, 1, 1, FEEDBACK_HEADERS.length)
      .setBackground('#7C2D12').setFontColor('#FFFFFF').setFontWeight('bold').setHorizontalAlignment('center');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    const data = JSON.parse(raw);
    const tz = Session.getScriptTimeZone() || 'Asia/Taipei';
    const timestamp = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm:ss');

    // 分流零：教師管理後台遠端指令（初始化全部工作表／清空測試資料）
    if (data.type === 'admin_action') {
      const ss = SpreadsheetApp.getActiveSpreadsheet();
      const action = String(data.action || '');
      if (action === 'init_sheets') {
        getOrCreateDataSheet();
        getOrCreatePathwaySheet();
        getOrCreateNervousSheet();
        getOrCreateFeedbackSheet();
        return jsonResponse({
          ok: true,
          sheetName: ss.getName(),
          sheetUrl: ss.getUrl(),
          message: '✅ 已在 Google 試算表完成初始化全部 4 張工作表（反應時間數據、神經路徑測驗、中樞周圍填圖測驗、議課建議紀錄）！'
        });
      }
      if (action === 'clear_sheet') {
        if (String(data.confirm || '') !== 'CLEAR') {
          return jsonResponse({ ok: false, error: '缺少清空確認碼 CLEAR' });
        }
        const target = String(data.target || '');
        const sheetGetterMap = {
          reaction: { fn: getOrCreateDataSheet, label: DATA_SHEET_NAME },
          pathway: { fn: getOrCreatePathwaySheet, label: PATHWAY_SHEET_NAME },
          nervous: { fn: getOrCreateNervousSheet, label: NERVOUS_SHEET_NAME },
          feedback: { fn: getOrCreateFeedbackSheet, label: FEEDBACK_SHEET_NAME }
        };
        const entry = sheetGetterMap[target];
        if (!entry) return jsonResponse({ ok: false, error: '未知的工作表目標：' + target });
        const sh = entry.fn();
        const lr = sh.getLastRow();
        if (lr >= 2) sh.deleteRows(2, lr - 1);
        return jsonResponse({
          ok: true,
          cleared: entry.label,
          message: `🧹 已清空「${entry.label}」全部測試資料（保留標題列）！`
        });
      }
      return jsonResponse({ ok: false, error: '未知的管理動作：' + action });
    }

    // 分流一：教師線上議課建議表提交
    if (data.type === 'feedback') {
      const teacherName = String(data.teacherName || '').trim();
      if (!teacherName) return jsonResponse({ ok: false, error: '請填寫觀課教師姓名' });
      const school = String(data.school || '').trim();
      const d1 = Number(data.d1 || 5), d2 = Number(data.d2 || 5), d3 = Number(data.d3 || 5), d4 = Number(data.d4 || 5);
      const highlight = String(data.highlight || '').trim();
      const difficulty = String(data.difficulty || '').trim();
      const suggestion = String(data.suggestion || '').trim();

      const fbSheet = getOrCreateFeedbackSheet();
      fbSheet.appendRow([timestamp, teacherName, school, d1, d2, d3, d4, highlight, difficulty, suggestion]);
      return jsonResponse({
        ok: true,
        message: '議課建議已成功送出至 Google 試算表！',
        feedback: { timestamp, teacherName, school, scores: [d1, d2, d3, d4], highlight, difficulty, suggestion }
      });
    }

    // 分流二：學生神經傳導路徑排序遊戲測驗結果提交
    if (data.type === 'pathway') {
      const name = String(data.name || '').trim();
      if (!name) return jsonResponse({ ok: false, error: '請填寫學生姓名' });
      const seat = String(data.seat || '').trim();
      const results = Array.isArray(data.results) ? data.results.map(v => Boolean(v)) : [false, false, false, false];
      while (results.length < 4) results.push(false);
      const correctCount = results.slice(0, 4).filter(Boolean).length;
      const accuracy = Math.round((correctCount / 4) * 100);
      const score = data.score !== undefined ? Number(data.score) : accuracy;
      const durationSec = Number(data.durationSec || 0);
      const misconception = String(data.misconception || '無錯誤').trim();

      const pwSheet = getOrCreatePathwaySheet();
      pwSheet.appendRow([
        timestamp, seat, name, score, correctCount, accuracy,
        results[0] ? '✅正確' : '❌錯誤',
        results[1] ? '✅正確' : '❌錯誤',
        results[2] ? '✅正確' : '❌錯誤',
        results[3] ? '✅正確' : '❌錯誤',
        durationSec, misconception
      ]);
      return jsonResponse({
        ok: true,
        message: '神經路徑排序測驗結果已成功寫入 Google 試算表！',
        record: {
          timestamp, seat, name, score, correctCount, accuracy,
          results: results.slice(0, 4), durationSec, misconception
        }
      });
    }

    // 分流二B：學生中樞神經及周圍神經填圖測驗（8格）提交
    if (data.type === 'nervous_map') {
      const name = String(data.name || '').trim();
      if (!name) return jsonResponse({ ok: false, error: '請填寫學生姓名' });
      const seat = String(data.seat || '').trim();
      const results = Array.isArray(data.results) ? data.results.map(v => Boolean(v)) : new Array(8).fill(false);
      while (results.length < 8) results.push(false);
      const r8 = results.slice(0, 8);
      const correctCount = r8.filter(Boolean).length;
      const wrongCount = 8 - correctCount;
      const score = Number(((correctCount / 8) * 100).toFixed(1));
      const durationSec = Number(data.durationSec || 0);
      const wrongSummary = String(data.wrongSummary || (wrongCount === 0 ? '✨ 全部答對' : '')).trim();

      const nsSheet = getOrCreateNervousSheet();
      nsSheet.appendRow([
        timestamp, seat, name, score, correctCount, wrongCount,
        r8[0] ? '✅正確' : '❌錯誤', r8[1] ? '✅正確' : '❌錯誤',
        r8[2] ? '✅正確' : '❌錯誤', r8[3] ? '✅正確' : '❌錯誤',
        r8[4] ? '✅正確' : '❌錯誤', r8[5] ? '✅正確' : '❌錯誤',
        r8[6] ? '✅正確' : '❌錯誤', r8[7] ? '✅正確' : '❌錯誤',
        durationSec, wrongSummary
      ]);
      return jsonResponse({
        ok: true,
        message: '中樞與周圍神經填圖測驗結果已成功寫入 Google 試算表！',
        record: { timestamp, seat, name, score, correctCount, wrongCount, results: r8, durationSec, wrongSummary }
      });
    }

    // 分流三：學生四合一反應時間數據上傳
    const name = String(data.name || '').trim();
    if (!name) return jsonResponse({ ok: false, error: '請填寫學生姓名' });

    const seat = String(data.seat || '').trim();
    const modeRaw = String(data.mode || 'visual');
    const modeMap = { ruler: '實體接尺', visual: '視覺變色', audio: '聽覺聲音', shooting: '射擊標靶' };
    const modeLabel = modeMap[modeRaw] || '視覺變色';

    const times = Array.isArray(data.times) ? data.times.map(Number) : [];
    if (times.length !== 5 || times.some(isNaN)) {
      return jsonResponse({ ok: false, error: '需要完整的 5 次反應時間數值' });
    }

    const rTimes = times.map(t => Math.round(t));
    const avg = Number((rTimes.reduce((a, b) => a + b, 0) / 5).toFixed(1));
    const sd = Number(Math.sqrt(rTimes.reduce((acc, v) => acc + Math.pow(v - avg, 2), 0) / 5).toFixed(1));
    const diff51 = rTimes[4] - rTimes[0];

    let extraVal = '-';
    if (modeRaw === 'shooting' && data.avgRing !== undefined && data.avgRing !== null && !isNaN(Number(data.avgRing))) {
      extraVal = Number(data.avgRing).toFixed(1) + '環';
    } else if (modeRaw === 'ruler' && data.avgCm !== undefined && data.avgCm !== null && !isNaN(Number(data.avgCm))) {
      extraVal = Number(data.avgCm).toFixed(1) + 'cm';
    } else if (data.extra !== undefined && data.extra !== null && String(data.extra).trim() !== '') {
      extraVal = String(data.extra).trim();
    }

    const sheet = getOrCreateDataSheet();
    sheet.appendRow([timestamp, seat, name, modeLabel, rTimes[0], rTimes[1], rTimes[2], rTimes[3], rTimes[4], avg, sd, diff51, extraVal]);

    return jsonResponse({
      ok: true,
      message: '已成功寫入 Google 試算表',
      record: { timestamp, seat, name, mode: modeLabel, times: rTimes, avg, sd, diff51, extra: extraVal }
    });
  } catch (err) {
    return jsonResponse({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function doGet(e) {
  try {
    const tz = Session.getScriptTimeZone() || 'Asia/Taipei';
    const reqType = (e && e.parameter && e.parameter.type) ? String(e.parameter.type) : 'reaction';

    // 分流零：教師管理後台一次讀取全部 4 張 Google 工作表總覽與試算表連結
    if (reqType === 'admin_summary') {
      const ss = SpreadsheetApp.getActiveSpreadsheet();
      const updatedAt = Utilities.formatDate(new Date(), tz, 'HH:mm:ss');

      // 1. 反應時間數據
      const rSheet = getOrCreateDataSheet();
      const rRecords = [];
      if (rSheet.getLastRow() >= 2) {
        const colCnt = Math.max(rSheet.getLastColumn(), HEADERS.length);
        const rVals = rSheet.getRange(2, 1, rSheet.getLastRow() - 1, colCnt).getValues();
        for (let i = 0; i < rVals.length; i++) {
          const row = rVals[i];
          const name = String(row[2] || '').trim();
          if (!name) continue;
          const modeLabel = String(row[3] || '視覺變色');
          let modeCode = 'visual';
          if (modeLabel.indexOf('接尺') >= 0) modeCode = 'ruler';
          else if (modeLabel.indexOf('聽覺') >= 0) modeCode = 'audio';
          else if (modeLabel.indexOf('射擊') >= 0) modeCode = 'shooting';
          const times = [Number(row[4]), Number(row[5]), Number(row[6]), Number(row[7]), Number(row[8])];
          const avg = Number(row[9]);
          if (times.some(isNaN) || isNaN(avg)) continue;
          rRecords.push({
            timestamp: String(row[0]), seat: String(row[1] || ''), name, mode: modeCode, modeLabel,
            times, avg, diff51: Number(row[11]) || (times[4] - times[0]), extra: String(row[12] || '-')
          });
        }
      }

      // 2. 神經路徑測驗
      const pSheet = getOrCreatePathwaySheet();
      const pRecords = [];
      const pQCorrect = [0, 0, 0, 0];
      let pAccSum = 0;
      if (pSheet.getLastRow() >= 2) {
        const pVals = pSheet.getRange(2, 1, pSheet.getLastRow() - 1, PATHWAY_HEADERS.length).getValues();
        for (let i = 0; i < pVals.length; i++) {
          const r = pVals[i];
          const name = String(r[2] || '').trim();
          if (!name) continue;
          const resArr = [6,7,8,9].map(c => String(r[c]).indexOf('✅') >= 0 || String(r[c]).indexOf('正確') >= 0);
          resArr.forEach((ok, idx) => { if (ok) pQCorrect[idx]++; });
          const cc = resArr.filter(Boolean).length;
          const acc = Math.round((cc / 4) * 100);
          pAccSum += acc;
          pRecords.push({
            timestamp: String(r[0]), seat: String(r[1] || ''), name, correctCount: cc, accuracy: acc,
            results: resArr, durationSec: Number(r[10]) || 0, misconception: String(r[11] || '')
          });
        }
      }

      // 3. 中樞周圍填圖測驗
      const nSheet = getOrCreateNervousSheet();
      const nRecords = [];
      const nWrong = [0, 0, 0, 0, 0, 0, 0, 0];
      let nScoreSum = 0;
      if (nSheet.getLastRow() >= 2) {
        const nVals = nSheet.getRange(2, 1, nSheet.getLastRow() - 1, NERVOUS_HEADERS.length).getValues();
        for (let i = 0; i < nVals.length; i++) {
          const r = nVals[i];
          const name = String(r[2] || '').trim();
          if (!name) continue;
          const resArr = [];
          for (let k = 0; k < 8; k++) {
            const ok = String(r[6 + k]).indexOf('✅') >= 0 || String(r[6 + k]).indexOf('正確') >= 0;
            resArr.push(ok);
            if (!ok) nWrong[k]++;
          }
          const cc = resArr.filter(Boolean).length;
          const sc = Number(((cc / 8) * 100).toFixed(1));
          nScoreSum += sc;
          nRecords.push({
            timestamp: String(r[0]), seat: String(r[1] || ''), name, score: sc,
            correctCount: cc, wrongCount: 8 - cc, results: resArr,
            durationSec: Number(r[14]) || 0, wrongSummary: String(r[15] || '')
          });
        }
      }

      // 4. 議課建議紀錄
      const fSheet = getOrCreateFeedbackSheet();
      const fRecords = [];
      const fSums = [0, 0, 0, 0];
      if (fSheet.getLastRow() >= 2) {
        const fVals = fSheet.getRange(2, 1, fSheet.getLastRow() - 1, FEEDBACK_HEADERS.length).getValues();
        for (let i = 0; i < fVals.length; i++) {
          const r = fVals[i];
          const teacherName = String(r[1] || '').trim();
          if (!teacherName) continue;
          const sc = [Number(r[3])||5, Number(r[4])||5, Number(r[5])||5, Number(r[6])||5];
          for (let k = 0; k < 4; k++) fSums[k] += sc[k];
          fRecords.push({
            timestamp: String(r[0]), teacherName, school: String(r[2] || ''),
            scores: sc, highlight: String(r[7] || ''), difficulty: String(r[8] || ''), suggestion: String(r[9] || '')
          });
        }
      }

      return jsonResponse({
        ok: true,
        sheetName: ss.getName(),
        sheetUrl: ss.getUrl(),
        updatedAt,
        counts: {
          reaction: rRecords.length,
          pathway: pRecords.length,
          nervous: nRecords.length,
          feedback: fRecords.length
        },
        reaction: { records: rRecords.slice().reverse() },
        pathway: {
          avgAccuracy: pRecords.length ? Number((pAccSum / pRecords.length).toFixed(1)) : 0,
          qRates: pRecords.length ? pQCorrect.map(c => Number(((c / pRecords.length) * 100).toFixed(1))) : [0,0,0,0],
          records: pRecords.slice().reverse()
        },
        nervous: {
          avgScore: nRecords.length ? Number((nScoreSum / nRecords.length).toFixed(1)) : 0,
          wrongCounts: nWrong,
          records: nRecords.slice().reverse()
        },
        feedback: {
          dimMeans: fRecords.length ? fSums.map(s => Number((s / fRecords.length).toFixed(2))) : [0,0,0,0],
          feedbacks: fRecords.slice().reverse()
        }
      });
    }

    // 分流一：讀取全部線上議課建議回饋牆
    if (reqType === 'feedback') {
      const fbSheet = getOrCreateFeedbackSheet();
      const lastRow = fbSheet.getLastRow();
      const feedbacks = [];
      const sums = [0, 0, 0, 0];
      if (lastRow >= 2) {
        const vals = fbSheet.getRange(2, 1, lastRow - 1, FEEDBACK_HEADERS.length).getValues();
        for (let i = 0; i < vals.length; i++) {
          const r = vals[i];
          const teacherName = String(r[1] || '').trim();
          if (!teacherName) continue;
          const sc = [Number(r[3]) || 5, Number(r[4]) || 5, Number(r[5]) || 5, Number(r[6]) || 5];
          for (let k = 0; k < 4; k++) sums[k] += sc[k];
          feedbacks.push({
            timestamp: String(r[0]),
            teacherName: teacherName,
            school: String(r[2] || ''),
            scores: sc,
            highlight: String(r[7] || ''),
            difficulty: String(r[8] || ''),
            suggestion: String(r[9] || '')
          });
        }
      }
      const cnt = feedbacks.length;
      const dimMeans = cnt > 0 ? sums.map(s => Number((s / cnt).toFixed(2))) : [0, 0, 0, 0];
      return jsonResponse({
        ok: true,
        updatedAt: Utilities.formatDate(new Date(), tz, 'HH:mm:ss'),
        count: cnt,
        dimMeans: dimMeans,
        feedbacks: feedbacks.slice().reverse()
      });
    }

    // 分流二：讀取全班神經傳導路徑排序測驗結果
    if (reqType === 'pathway') {
      const pwSheet = getOrCreatePathwaySheet();
      const lastRow = pwSheet.getLastRow();
      const records = [];
      const qCorrect = [0, 0, 0, 0];
      let accSum = 0, fullCount = 0;
      if (lastRow >= 2) {
        const vals = pwSheet.getRange(2, 1, lastRow - 1, PATHWAY_HEADERS.length).getValues();
        for (let i = 0; i < vals.length; i++) {
          const r = vals[i];
          const name = String(r[2] || '').trim();
          if (!name) continue;
          const resArr = [
            String(r[6]).indexOf('✅') >= 0 || String(r[6]).indexOf('正確') >= 0,
            String(r[7]).indexOf('✅') >= 0 || String(r[7]).indexOf('正確') >= 0,
            String(r[8]).indexOf('✅') >= 0 || String(r[8]).indexOf('正確') >= 0,
            String(r[9]).indexOf('✅') >= 0 || String(r[9]).indexOf('正確') >= 0
          ];
          resArr.forEach((ok, idx) => { if (ok) qCorrect[idx]++; });
          const correctCount = resArr.filter(Boolean).length;
          const accuracy = Math.round((correctCount / 4) * 100);
          accSum += accuracy;
          if (correctCount === 4) fullCount++;
          records.push({
            timestamp: String(r[0]),
            seat: String(r[1] || ''),
            name: name,
            score: Number(r[3]) || accuracy,
            correctCount: correctCount,
            accuracy: accuracy,
            results: resArr,
            durationSec: Number(r[10]) || 0,
            misconception: String(r[11] || '無錯誤')
          });
        }
      }
      const cnt = records.length;
      return jsonResponse({
        ok: true,
        updatedAt: Utilities.formatDate(new Date(), tz, 'HH:mm:ss'),
        count: cnt,
        avgAccuracy: cnt > 0 ? Number((accSum / cnt).toFixed(1)) : 0,
        fullCount: fullCount,
        qRates: cnt > 0 ? qCorrect.map(c => Number(((c / cnt) * 100).toFixed(1))) : [0, 0, 0, 0],
        records: records.slice().reverse()
      });
    }

    // 分流二B：讀取全班中樞及周圍神經填圖測驗與各題錯題人數統計
    if (reqType === 'nervous_map') {
      const nsSheet = getOrCreateNervousSheet();
      const lastRow = nsSheet.getLastRow();
      const records = [];
      const wrongCounts = [0, 0, 0, 0, 0, 0, 0, 0];
      let scoreSum = 0, fullCount = 0;
      if (lastRow >= 2) {
        const vals = nsSheet.getRange(2, 1, lastRow - 1, NERVOUS_HEADERS.length).getValues();
        for (let i = 0; i < vals.length; i++) {
          const r = vals[i];
          const name = String(r[2] || '').trim();
          if (!name) continue;
          const resArr = [];
          for (let k = 0; k < 8; k++) {
            const ok = String(r[6 + k]).indexOf('✅') >= 0 || String(r[6 + k]).indexOf('正確') >= 0;
            resArr.push(ok);
            if (!ok) wrongCounts[k]++;
          }
          const correctCount = resArr.filter(Boolean).length;
          const wrongCount = 8 - correctCount;
          const score = Number(((correctCount / 8) * 100).toFixed(1));
          scoreSum += score;
          if (correctCount === 8) fullCount++;
          records.push({
            timestamp: String(r[0]),
            seat: String(r[1] || ''),
            name: name,
            score: score,
            correctCount: correctCount,
            wrongCount: wrongCount,
            results: resArr,
            durationSec: Number(r[14]) || 0,
            wrongSummary: String(r[15] || (wrongCount === 0 ? '✨ 全部答對' : ''))
          });
        }
      }
      const cnt = records.length;
      return jsonResponse({
        ok: true,
        updatedAt: Utilities.formatDate(new Date(), tz, 'HH:mm:ss'),
        count: cnt,
        avgScore: cnt > 0 ? Number((scoreSum / cnt).toFixed(1)) : 0,
        fullCount: fullCount,
        wrongCounts: wrongCounts,
        records: records.slice().reverse()
      });
    }

    // 分流三：讀取全班四模式反應時間數據
    const modeFilter = (e && e.parameter && e.parameter.mode) ? String(e.parameter.mode) : 'all';
    const sheet = getOrCreateDataSheet();
    const lastRow = sheet.getLastRow();
    const colCount = Math.max(sheet.getLastColumn(), HEADERS.length);

    const records = [];
    if (lastRow >= 2) {
      const values = sheet.getRange(2, 1, lastRow - 1, colCount).getValues();
      for (let i = 0; i < values.length; i++) {
        const row = values[i];
        const name = String(row[2] || '').trim();
        if (!name) continue;
        const modeLabel = String(row[3] || '視覺變色');
        let modeCode = 'visual';
        if (modeLabel.indexOf('接尺') >= 0) modeCode = 'ruler';
        else if (modeLabel.indexOf('聽覺') >= 0) modeCode = 'audio';
        else if (modeLabel.indexOf('射擊') >= 0) modeCode = 'shooting';

        const t1 = Number(row[4]), t2 = Number(row[5]), t3 = Number(row[6]), t4 = Number(row[7]), t5 = Number(row[8]);
        const avg = Number(row[9]), sd = Number(row[10]), diff51 = Number(row[11]);
        const extraRaw = row[12] !== undefined ? String(row[12]).trim() : '-';

        let avgRing = null, avgCm = null;
        if (modeCode === 'shooting') { const n = parseFloat(extraRaw); if (!isNaN(n)) avgRing = Number(n.toFixed(1)); }
        else if (modeCode === 'ruler') { const n = parseFloat(extraRaw); if (!isNaN(n)) avgCm = Number(n.toFixed(1)); }

        if ([t1, t2, t3, t4, t5, avg].some(isNaN)) continue;

        records.push({
          timestamp: String(row[0]), seat: String(row[1] || ''), name, mode: modeCode, modeLabel,
          times: [t1, t2, t3, t4, t5], avg, sd: isNaN(sd) ? 0 : sd, diff51: isNaN(diff51) ? (t5 - t1) : diff51,
          extra: extraRaw || '-', avgRing, avgCm
        });
      }
    }

    const filtered = modeFilter === 'all' ? records : records.filter(r => r.mode === modeFilter);
    const calcStats = (list) => {
      if (!list.length) return { count: 0, roundMeans: [0,0,0,0,0], overallMean: 0, bestAvg: 0, worstAvg: 0, improveMean: 0, avgRingMean: null, avgCmMean: null };
      const roundSums = [0,0,0,0,0];
      let avgSum = 0, best = Infinity, worst = -Infinity, ringSum = 0, ringCnt = 0, cmSum = 0, cmCnt = 0;
      list.forEach(item => {
        for (let k = 0; k < 5; k++) roundSums[k] += item.times[k];
        avgSum += item.avg;
        if (item.avg < best) best = item.avg;
        if (item.avg > worst) worst = item.avg;
        if (item.avgRing !== null) { ringSum += item.avgRing; ringCnt++; }
        if (item.avgCm !== null) { cmSum += item.avgCm; cmCnt++; }
      });
      const roundMeans = roundSums.map(s => Number((s / list.length).toFixed(1)));
      return {
        count: list.length, roundMeans, overallMean: Number((avgSum / list.length).toFixed(1)),
        bestAvg: Number(best.toFixed(1)), worstAvg: Number(worst.toFixed(1)),
        improveMean: Number((roundMeans[4] - roundMeans[0]).toFixed(1)),
        avgRingMean: ringCnt > 0 ? Number((ringSum / ringCnt).toFixed(1)) : null,
        avgCmMean: cmCnt > 0 ? Number((cmSum / cmCnt).toFixed(1)) : null
      };
    };

    return jsonResponse({
      ok: true,
      updatedAt: Utilities.formatDate(new Date(), tz, 'HH:mm:ss'),
      modeFilter,
      stats: calcStats(filtered),
      byMode: {
        all: calcStats(records),
        ruler: calcStats(records.filter(r => r.mode === 'ruler')),
        visual: calcStats(records.filter(r => r.mode === 'visual')),
        audio: calcStats(records.filter(r => r.mode === 'audio')),
        shooting: calcStats(records.filter(r => r.mode === 'shooting'))
      },
      records: filtered.slice().reverse()
    });
  } catch (err) {
    return jsonResponse({ ok: false, error: String(err) });
  }
}

function jsonResponse(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function setupClassDashboard() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  getOrCreateDataSheet();
  getOrCreatePathwaySheet();
  getOrCreateNervousSheet();
  getOrCreateFeedbackSheet();

  let dash = ss.getSheetByName(DASHBOARD_SHEET_NAME);
  if (dash) {
    dash.clear();
    dash.getCharts().forEach(c => dash.removeChart(c));
  } else {
    dash = ss.insertSheet(DASHBOARD_SHEET_NAME);
  }

  dash.getRange('A1:G1').merge()
    .setValue('📊 國中自然 4-1 全班反應時間四合一即時統計看板（實體接尺 × 視覺 × 聽覺 × 神槍手）')
    .setBackground('#0F172A').setFontColor('#FFFFFF').setFontSize(13).setFontWeight('bold').setHorizontalAlignment('center');

  const summaryRows = [
    ['統計項目', '全班整體', '📏 實體接尺', '👁️ 視覺變色', '🎧 聽覺聲音', '🎯 射擊標靶', '說明'],
    ['上傳人次', `=COUNTA('${DATA_SHEET_NAME}'!C2:C)`, `=COUNTIF('${DATA_SHEET_NAME}'!D2:D,"實體接尺")`, `=COUNTIF('${DATA_SHEET_NAME}'!D2:D,"視覺變色")`, `=COUNTIF('${DATA_SHEET_NAME}'!D2:D,"聽覺聲音")`, `=COUNTIF('${DATA_SHEET_NAME}'!D2:D,"射擊標靶")`, '完成5次人數'],
    ['五次總平均(ms)', `=IFERROR(AVERAGE('${DATA_SHEET_NAME}'!J2:J),0)`, `=IFERROR(AVERAGEIF('${DATA_SHEET_NAME}'!D2:D,"實體接尺",'${DATA_SHEET_NAME}'!J2:J),0)`, `=IFERROR(AVERAGEIF('${DATA_SHEET_NAME}'!D2:D,"視覺變色",'${DATA_SHEET_NAME}'!J2:J),0)`, `=IFERROR(AVERAGEIF('${DATA_SHEET_NAME}'!D2:D,"聽覺聲音",'${DATA_SHEET_NAME}'!J2:J),0)`, `=IFERROR(AVERAGEIF('${DATA_SHEET_NAME}'!D2:D,"射擊標靶",'${DATA_SHEET_NAME}'!J2:J),0)`, '全班平均反應時間'],
    ['第5-第1變化(ms)', `=IFERROR(AVERAGE('${DATA_SHEET_NAME}'!L2:L),0)`, `=IFERROR(AVERAGEIF('${DATA_SHEET_NAME}'!D2:D,"實體接尺",'${DATA_SHEET_NAME}'!L2:L),0)`, `=IFERROR(AVERAGEIF('${DATA_SHEET_NAME}'!D2:D,"視覺變色",'${DATA_SHEET_NAME}'!L2:L),0)`, `=IFERROR(AVERAGEIF('${DATA_SHEET_NAME}'!D2:D,"聽覺聲音",'${DATA_SHEET_NAME}'!L2:L),0)`, `=IFERROR(AVERAGEIF('${DATA_SHEET_NAME}'!D2:D,"射擊標靶",'${DATA_SHEET_NAME}'!L2:L),0)`, '負值＝練習變快']
  ];
  dash.getRange(3, 1, summaryRows.length, 7).setValues(summaryRows);
  dash.getRange('A3:G3').setBackground('#1E3A8A').setFontColor('#FFFFFF').setFontWeight('bold');
  dash.getRange('B5:F6').setNumberFormat('0.0');

  const trendRows = [
    ['次別', '📏 實體接尺(ms)', '👁️ 視覺變色(ms)', '🎧 聽覺聲音(ms)', '🎯 射擊標靶(ms)'],
    ['第1次', `=IFERROR(AVERAGEIF('${DATA_SHEET_NAME}'!D2:D,"實體接尺",'${DATA_SHEET_NAME}'!E2:E),0)`, `=IFERROR(AVERAGEIF('${DATA_SHEET_NAME}'!D2:D,"視覺變色",'${DATA_SHEET_NAME}'!E2:E),0)`, `=IFERROR(AVERAGEIF('${DATA_SHEET_NAME}'!D2:D,"聽覺聲音",'${DATA_SHEET_NAME}'!E2:E),0)`, `=IFERROR(AVERAGEIF('${DATA_SHEET_NAME}'!D2:D,"射擊標靶",'${DATA_SHEET_NAME}'!E2:E),0)`],
    ['第2次', `=IFERROR(AVERAGEIF('${DATA_SHEET_NAME}'!D2:D,"實體接尺",'${DATA_SHEET_NAME}'!F2:F),0)`, `=IFERROR(AVERAGEIF('${DATA_SHEET_NAME}'!D2:D,"視覺變色",'${DATA_SHEET_NAME}'!F2:F),0)`, `=IFERROR(AVERAGEIF('${DATA_SHEET_NAME}'!D2:D,"聽覺聲音",'${DATA_SHEET_NAME}'!F2:F),0)`, `=IFERROR(AVERAGEIF('${DATA_SHEET_NAME}'!D2:D,"射擊標靶",'${DATA_SHEET_NAME}'!F2:F),0)`],
    ['第3次', `=IFERROR(AVERAGEIF('${DATA_SHEET_NAME}'!D2:D,"實體接尺",'${DATA_SHEET_NAME}'!G2:G),0)`, `=IFERROR(AVERAGEIF('${DATA_SHEET_NAME}'!D2:D,"視覺變色",'${DATA_SHEET_NAME}'!G2:G),0)`, `=IFERROR(AVERAGEIF('${DATA_SHEET_NAME}'!D2:D,"聽覺聲音",'${DATA_SHEET_NAME}'!G2:G),0)`, `=IFERROR(AVERAGEIF('${DATA_SHEET_NAME}'!D2:D,"射擊標靶",'${DATA_SHEET_NAME}'!G2:G),0)`],
    ['第4次', `=IFERROR(AVERAGEIF('${DATA_SHEET_NAME}'!D2:D,"實體接尺",'${DATA_SHEET_NAME}'!H2:H),0)`, `=IFERROR(AVERAGEIF('${DATA_SHEET_NAME}'!D2:D,"視覺變色",'${DATA_SHEET_NAME}'!H2:H),0)`, `=IFERROR(AVERAGEIF('${DATA_SHEET_NAME}'!D2:D,"聽覺聲音",'${DATA_SHEET_NAME}'!H2:H),0)`, `=IFERROR(AVERAGEIF('${DATA_SHEET_NAME}'!D2:D,"射擊標靶",'${DATA_SHEET_NAME}'!H2:H),0)`],
    ['第5次', `=IFERROR(AVERAGEIF('${DATA_SHEET_NAME}'!D2:D,"實體接尺",'${DATA_SHEET_NAME}'!I2:I),0)`, `=IFERROR(AVERAGEIF('${DATA_SHEET_NAME}'!D2:D,"視覺變色",'${DATA_SHEET_NAME}'!I2:I),0)`, `=IFERROR(AVERAGEIF('${DATA_SHEET_NAME}'!D2:D,"聽覺聲音",'${DATA_SHEET_NAME}'!I2:I),0)`, `=IFERROR(AVERAGEIF('${DATA_SHEET_NAME}'!D2:D,"射擊標靶",'${DATA_SHEET_NAME}'!I2:I),0)`]
  ];
  dash.getRange(9, 1, trendRows.length, 5).setValues(trendRows);
  dash.getRange('A9:E9').setBackground('#047857').setFontColor('#FFFFFF').setFontWeight('bold');
  dash.getRange('B10:E14').setNumberFormat('0.0');

  const trendChart = dash.newChart()
    .setChartType(Charts.ChartType.LINE)
    .addRange(dash.getRange('A9:E14'))
    .setPosition(16, 1, 0, 0)
    .setOption('title', '📈 全班第 1 ～ 5 次反應時間四模式趨勢對照 (ms)')
    .setOption('pointSize', 7)
    .setOption('vAxis', { title: '平均反應時間 (ms)' })
    .setOption('legend', { position: 'bottom' })
    .setOption('width', 680).setOption('height', 340)
    .build();
  dash.insertChart(trendChart);

  dash.autoResizeColumns(1, 7);
  SpreadsheetApp.getUi().alert('✅ 已完成初始化：「反應時間數據」、「全班統計與圖表」、「神經路徑測驗」及「議課建議紀錄」！');
}

function clearAllRecords() {
  const sheet = getOrCreateDataSheet();
  const lastRow = sheet.getLastRow();
  if (lastRow >= 2) sheet.deleteRows(2, lastRow - 1);
  SpreadsheetApp.getUi().alert('🧹 已清空學生反應數據紀錄。');
}
