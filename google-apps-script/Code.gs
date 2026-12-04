/**
 * ============================================================
 * 國中自然第一冊 4-1 反應時間測定 — 四合一全班數據蒐集與視覺化 Apps Script
 * 搭配整合網站：https://otterlin.github.io/reaction-lab/
 * 同時支援四大模式（同一份 Google 試算表通用）：
 *  1. 📏 實體接尺（滑落距離 cm 自動換算 ms）
 *  2. 👁️ 視覺變色
 *  3. 🎧 聽覺聲音
 *  4. 🎯 神槍手射擊（含命中環數）
 * ============================================================
 * 【3 步驟快速部署】
 * 1. 新增一份空白 Google 試算表 → 上方選單「擴充功能」→「Apps Script」。
 * 2. 貼上本程式碼並儲存（Ctrl+S）。
 * 3. 右上角「部署」→「新增部署作業」→「網頁應用程式」：
 *    - 執行身分：我
 *    - 誰可以存取：所有人
 * 4. 複製 /exec 網址貼到網站右上角「📊 全班統計看板」即可連線！
 */

const DATA_SHEET_NAME = '反應時間數據';
const DASHBOARD_SHEET_NAME = '全班統計與圖表';

const HEADERS = [
  '上傳時間',
  '班級座號',
  '學生姓名',
  '測定模式',
  '第1次(ms)',
  '第2次(ms)',
  '第3次(ms)',
  '第4次(ms)',
  '第5次(ms)',
  '五次平均(ms)',
  '標準差SD(ms)',
  '第5-第1變化(ms)',
  '補充數值(環數/平均cm)'
];

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('📊 反應時間實驗室')
    .addItem('1. 初始化資料表與全班統計圖表', 'setupClassDashboard')
    .addItem('2. 清空測試數據（保留標題）', 'clearAllRecords')
    .addToUi();
}

function getOrCreateDataSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(DATA_SHEET_NAME);
  if (!sheet) sheet = ss.insertSheet(DATA_SHEET_NAME);

  if (sheet.getLastRow() === 0) {
    sheet.appendRow(HEADERS);
    sheet.getRange(1, 1, 1, HEADERS.length)
      .setBackground('#0F172A')
      .setFontColor('#FFFFFF')
      .setFontWeight('bold')
      .setHorizontalAlignment('center');
    sheet.setFrozenRows(1);
  } else if (sheet.getLastColumn() < HEADERS.length) {
    sheet.getRange(1, 13).setValue(HEADERS[12])
      .setBackground('#0F172A')
      .setFontColor('#FFFFFF')
      .setFontWeight('bold')
      .setHorizontalAlignment('center');
  }
  return sheet;
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    const data = JSON.parse(raw);

    const name = String(data.name || '').trim();
    if (!name) return jsonResponse({ ok: false, error: '請填寫學生姓名' });

    const seat = String(data.seat || '').trim();
    const modeRaw = String(data.mode || 'visual');
    const modeMap = {
      ruler: '實體接尺',
      visual: '視覺變色',
      audio: '聽覺聲音',
      shooting: '射擊標靶'
    };
    const modeLabel = modeMap[modeRaw] || '視覺變色';

    const times = Array.isArray(data.times) ? data.times.map(Number) : [];
    if (times.length !== 5 || times.some(isNaN)) {
      return jsonResponse({ ok: false, error: '需要完整的 5 次反應時間數值' });
    }

    const rTimes = times.map(t => Math.round(t));
    const avg = Number((rTimes.reduce((a, b) => a + b, 0) / 5).toFixed(1));
    const variance = rTimes.reduce((acc, v) => acc + Math.pow(v - avg, 2), 0) / 5;
    const sd = Number(Math.sqrt(variance).toFixed(1));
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
    const timestamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone() || 'Asia/Taipei', 'yyyy-MM-dd HH:mm:ss');

    sheet.appendRow([
      timestamp, seat, name, modeLabel,
      rTimes[0], rTimes[1], rTimes[2], rTimes[3], rTimes[4],
      avg, sd, diff51, extraVal
    ]);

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

        let avgRing = null;
        let avgCm = null;
        if (modeCode === 'shooting') {
          const num = parseFloat(extraRaw);
          if (!isNaN(num)) avgRing = Number(num.toFixed(1));
        } else if (modeCode === 'ruler') {
          const num = parseFloat(extraRaw);
          if (!isNaN(num)) avgCm = Number(num.toFixed(1));
        }

        if ([t1, t2, t3, t4, t5, avg].some(isNaN)) continue;

        records.push({
          timestamp: String(row[0]),
          seat: String(row[1] || ''),
          name: name,
          mode: modeCode,
          modeLabel: modeLabel,
          times: [t1, t2, t3, t4, t5],
          avg: avg,
          sd: isNaN(sd) ? 0 : sd,
          diff51: isNaN(diff51) ? (t5 - t1) : diff51,
          extra: extraRaw || '-',
          avgRing: avgRing,
          avgCm: avgCm
        });
      }
    }

    const filtered = modeFilter === 'all' ? records : records.filter(r => r.mode === modeFilter);

    const calcStats = (list) => {
      if (!list.length) {
        return { count: 0, roundMeans: [0,0,0,0,0], overallMean: 0, bestAvg: 0, worstAvg: 0, improveMean: 0, avgRingMean: null, avgCmMean: null };
      }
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
        count: list.length,
        roundMeans: roundMeans,
        overallMean: Number((avgSum / list.length).toFixed(1)),
        bestAvg: Number(best.toFixed(1)),
        worstAvg: Number(worst.toFixed(1)),
        improveMean: Number((roundMeans[4] - roundMeans[0]).toFixed(1)),
        avgRingMean: ringCnt > 0 ? Number((ringSum / ringCnt).toFixed(1)) : null,
        avgCmMean: cmCnt > 0 ? Number((cmSum / cmCnt).toFixed(1)) : null
      };
    };

    return jsonResponse({
      ok: true,
      updatedAt: Utilities.formatDate(new Date(), Session.getScriptTimeZone() || 'Asia/Taipei', 'HH:mm:ss'),
      modeFilter: modeFilter,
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
  SpreadsheetApp.getUi().alert('✅ 已成功建立四合一全班統計儀表板（含實體接尺、視覺、聽覺、神槍手）！');
}

function clearAllRecords() {
  const sheet = getOrCreateDataSheet();
  const lastRow = sheet.getLastRow();
  if (lastRow >= 2) sheet.deleteRows(2, lastRow - 1);
  SpreadsheetApp.getUi().alert('🧹 已清空所有學生數據紀錄。');
}
