/**
 * ============================================================
 * 國中自然第一冊 4-1 反應時間測定 — 全班數據蒐集與視覺化 Apps Script
 * 支援三大測定模式（同一份 Google 試算表通用，也可獨立分開使用）：
 *  1. 👁️ 視覺變色 & 🎧 聽覺聲音：https://otterlin.github.io/reaction-color-game/
 *  2. 🎯 神槍手射擊標靶（含命中環數）：https://otterlin.github.io/reaction-shooting-game/
 * ============================================================
 * 【3 步驟快速部署】
 * 1. 新增一份空白 Google 試算表 → 上方選單「擴充功能」→「Apps Script」。
 * 2. 將本程式碼完整貼上並儲存（Ctrl+S）。
 * 3. 點右上角「部署」→「新增部署作業」→ 類型選「網頁應用程式」：
 *    - 執行身分：我（您的帳號）
 *    - 誰可以存取：所有人
 * 4. 複製產生的「網頁應用程式網址」（結尾 /exec），貼到
 *    神槍手射擊網站（或變色測定網站）右上角「📊 全班統計看板」即可連線！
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
  '平均環數(環)'
];

/**
 * 開啟試算表時自動加入自訂教師選單
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('📊 反應時間實驗室')
    .addItem('1. 初始化資料表與全班統計圖表', 'setupClassDashboard')
    .addItem('2. 清空測試數據（保留標題）', 'clearAllRecords')
    .addToUi();
}

/**
 * 取得或自動建立「反應時間數據」工作表（自動相容舊版 12 欄並補上第 13 欄平均環數）
 */
function getOrCreateDataSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(DATA_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(DATA_SHEET_NAME);
  }
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(HEADERS);
    const headerRange = sheet.getRange(1, 1, 1, HEADERS.length);
    headerRange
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

/**
 * 接收學生網頁端上傳的五次反應時間數據（POST）
 * 支援視覺變色、聽覺聲音與神槍手射擊（含 avgRing 環數），使用 LockService 防併發衝突
 */
function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    const data = JSON.parse(raw);

    const name = String(data.name || '').trim();
    if (!name) {
      return jsonResponse({ ok: false, error: '請填寫學生姓名' });
    }

    const seat = String(data.seat || '').trim();
    const modeRaw = String(data.mode || 'visual');
    const modeLabel = modeRaw === 'audio' ? '聽覺聲音' : (modeRaw === 'shooting' ? '射擊標靶' : '視覺變色');

    const times = Array.isArray(data.times) ? data.times.map(Number) : [];
    if (times.length !== 5 || times.some(isNaN)) {
      return jsonResponse({ ok: false, error: '需要完整的 5 次反應時間數值' });
    }

    const rTimes = times.map(t => Math.round(t));
    const avg = Number((rTimes.reduce((a, b) => a + b, 0) / 5).toFixed(1));
    const variance = rTimes.reduce((acc, v) => acc + Math.pow(v - avg, 2), 0) / 5;
    const sd = Number(Math.sqrt(variance).toFixed(1));
    const diff51 = rTimes[4] - rTimes[0]; // 負值代表第5次變快（練習效應）

    let avgRingVal = '-';
    if (data.avgRing !== undefined && data.avgRing !== null && data.avgRing !== '' && !isNaN(Number(data.avgRing))) {
      avgRingVal = Number(Number(data.avgRing).toFixed(1));
    }

    const sheet = getOrCreateDataSheet();
    const timestamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone() || 'Asia/Taipei', 'yyyy-MM-dd HH:mm:ss');

    sheet.appendRow([
      timestamp,
      seat,
      name,
      modeLabel,
      rTimes[0],
      rTimes[1],
      rTimes[2],
      rTimes[3],
      rTimes[4],
      avg,
      sd,
      diff51,
      avgRingVal
    ]);

    return jsonResponse({
      ok: true,
      message: '已成功寫入 Google 試算表',
      record: { timestamp, seat, name, mode: modeLabel, times: rTimes, avg, sd, diff51, avgRing: avgRingVal }
    });
  } catch (err) {
    return jsonResponse({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

/**
 * 提供網頁儀表板即時讀取全班統計數據（GET）
 * 支援篩選參數：?mode=all | visual | audio | shooting
 */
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
        const modeCode = modeLabel.indexOf('聽覺') >= 0
          ? 'audio'
          : (modeLabel.indexOf('射擊') >= 0 ? 'shooting' : 'visual');

        const t1 = Number(row[4]);
        const t2 = Number(row[5]);
        const t3 = Number(row[6]);
        const t4 = Number(row[7]);
        const t5 = Number(row[8]);
        const avg = Number(row[9]);
        const sd = Number(row[10]);
        const diff51 = Number(row[11]);
        const ringRaw = row[12];
        const avgRing = (ringRaw !== '' && ringRaw !== '-' && ringRaw !== undefined && !isNaN(Number(ringRaw)))
          ? Number(Number(ringRaw).toFixed(1))
          : null;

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
          avgRing: avgRing
        });
      }
    }

    const filtered = modeFilter === 'all'
      ? records
      : records.filter(r => r.mode === modeFilter);

    const calcStats = (list) => {
      if (list.length === 0) {
        return {
          count: 0,
          roundMeans: [0, 0, 0, 0, 0],
          overallMean: 0,
          bestAvg: 0,
          worstAvg: 0,
          improveMean: 0,
          avgRingMean: null
        };
      }
      const roundSums = [0, 0, 0, 0, 0];
      let avgSum = 0;
      let best = Infinity;
      let worst = -Infinity;
      let ringSum = 0;
      let ringCnt = 0;

      list.forEach(item => {
        for (let k = 0; k < 5; k++) roundSums[k] += item.times[k];
        avgSum += item.avg;
        if (item.avg < best) best = item.avg;
        if (item.avg > worst) worst = item.avg;
        if (item.avgRing !== null) {
          ringSum += item.avgRing;
          ringCnt++;
        }
      });

      const roundMeans = roundSums.map(s => Number((s / list.length).toFixed(1)));
      const overallMean = Number((avgSum / list.length).toFixed(1));
      const improveMean = Number((roundMeans[4] - roundMeans[0]).toFixed(1));
      const avgRingMean = ringCnt > 0 ? Number((ringSum / ringCnt).toFixed(1)) : null;

      return {
        count: list.length,
        roundMeans: roundMeans,
        overallMean: overallMean,
        bestAvg: Number(best.toFixed(1)),
        worstAvg: Number(worst.toFixed(1)),
        improveMean: improveMean,
        avgRingMean: avgRingMean
      };
    };

    const visualList = records.filter(r => r.mode === 'visual');
    const audioList = records.filter(r => r.mode === 'audio');
    const shootingList = records.filter(r => r.mode === 'shooting');

    return jsonResponse({
      ok: true,
      updatedAt: Utilities.formatDate(new Date(), Session.getScriptTimeZone() || 'Asia/Taipei', 'HH:mm:ss'),
      modeFilter: modeFilter,
      stats: calcStats(filtered),
      byMode: {
        all: calcStats(records),
        visual: calcStats(visualList),
        audio: calcStats(audioList),
        shooting: calcStats(shootingList)
      },
      records: filtered.slice().reverse() // 最新上傳排最前面
    });
  } catch (err) {
    return jsonResponse({ ok: false, error: String(err) });
  }
}

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

/**
 * 一鍵在 Google 試算表內建立「全班統計與圖表」工作表（支援視覺、聽覺、神槍手射擊）
 */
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

  // 標題
  dash.getRange('A1:F1').merge()
    .setValue('📊 國中自然 4-1 全班反應時間即時統計與五次趨勢儀表板（含神槍手射擊）')
    .setBackground('#0F172A')
    .setFontColor('#FFFFFF')
    .setFontSize(14)
    .setFontWeight('bold')
    .setHorizontalAlignment('center');

  // 摘要區
  const summaryRows = [
    ['統計項目', '全班整體', '👁️ 視覺變色', '🎧 聽覺聲音', '🎯 射擊標靶', '說明'],
    ['上傳人次', `=COUNTA('${DATA_SHEET_NAME}'!C2:C)`, `=COUNTIF('${DATA_SHEET_NAME}'!D2:D,"視覺變色")`, `=COUNTIF('${DATA_SHEET_NAME}'!D2:D,"聽覺聲音")`, `=COUNTIF('${DATA_SHEET_NAME}'!D2:D,"射擊標靶")`, '已完成5次測定人數'],
    ['全班五次總平均 (ms)', `=IFERROR(AVERAGE('${DATA_SHEET_NAME}'!J2:J),0)`, `=IFERROR(AVERAGEIF('${DATA_SHEET_NAME}'!D2:D,"視覺變色",'${DATA_SHEET_NAME}'!J2:J),0)`, `=IFERROR(AVERAGEIF('${DATA_SHEET_NAME}'!D2:D,"聽覺聲音",'${DATA_SHEET_NAME}'!J2:J),0)`, `=IFERROR(AVERAGEIF('${DATA_SHEET_NAME}'!D2:D,"射擊標靶",'${DATA_SHEET_NAME}'!J2:J),0)`, '全班平均反應時間'],
    ['最快五次平均 (ms)', `=IFERROR(MIN('${DATA_SHEET_NAME}'!J2:J),0)`, `=IFERROR(MINIFS('${DATA_SHEET_NAME}'!J2:J,'${DATA_SHEET_NAME}'!D2:D,"視覺變色"),0)`, `=IFERROR(MINIFS('${DATA_SHEET_NAME}'!J2:J,'${DATA_SHEET_NAME}'!D2:D,"聽覺聲音"),0)`, `=IFERROR(MINIFS('${DATA_SHEET_NAME}'!J2:J,'${DATA_SHEET_NAME}'!D2:D,"射擊標靶"),0)`, '班上最快5次平均'],
    ['第5次 - 第1次變化 (ms)', `=IFERROR(AVERAGE('${DATA_SHEET_NAME}'!L2:L),0)`, `=IFERROR(AVERAGEIF('${DATA_SHEET_NAME}'!D2:D,"視覺變色",'${DATA_SHEET_NAME}'!L2:L),0)`, `=IFERROR(AVERAGEIF('${DATA_SHEET_NAME}'!D2:D,"聽覺聲音",'${DATA_SHEET_NAME}'!L2:L),0)`, `=IFERROR(AVERAGEIF('${DATA_SHEET_NAME}'!D2:D,"射擊標靶",'${DATA_SHEET_NAME}'!L2:L),0)`, '負值代表練習後變快'],
    ['神槍手平均準度 (環)', '-', '-', '-', `=IFERROR(AVERAGEIF('${DATA_SHEET_NAME}'!D2:D,"射擊標靶",'${DATA_SHEET_NAME}'!M2:M),0)`, '滿分 10 環紅心']
  ];
  dash.getRange(3, 1, summaryRows.length, 6).setValues(summaryRows);
  dash.getRange('A3:F3').setBackground('#1E3A8A').setFontColor('#FFFFFF').setFontWeight('bold');
  dash.getRange('B5:E8').setNumberFormat('0.0');

  // 全班第 1 ~ 5 次各次平均趨勢表（供圖表使用）
  const trendRows = [
    ['測定次別', '全班各次平均(ms)', '👁️ 視覺平均(ms)', '🎧 聽覺平均(ms)', '🎯 射擊平均(ms)'],
    ['第1次', `=IFERROR(AVERAGE('${DATA_SHEET_NAME}'!E2:E),0)`, `=IFERROR(AVERAGEIF('${DATA_SHEET_NAME}'!D2:D,"視覺變色",'${DATA_SHEET_NAME}'!E2:E),0)`, `=IFERROR(AVERAGEIF('${DATA_SHEET_NAME}'!D2:D,"聽覺聲音",'${DATA_SHEET_NAME}'!E2:E),0)`, `=IFERROR(AVERAGEIF('${DATA_SHEET_NAME}'!D2:D,"射擊標靶",'${DATA_SHEET_NAME}'!E2:E),0)`],
    ['第2次', `=IFERROR(AVERAGE('${DATA_SHEET_NAME}'!F2:F),0)`, `=IFERROR(AVERAGEIF('${DATA_SHEET_NAME}'!D2:D,"視覺變色",'${DATA_SHEET_NAME}'!F2:F),0)`, `=IFERROR(AVERAGEIF('${DATA_SHEET_NAME}'!D2:D,"聽覺聲音",'${DATA_SHEET_NAME}'!F2:F),0)`, `=IFERROR(AVERAGEIF('${DATA_SHEET_NAME}'!D2:D,"射擊標靶",'${DATA_SHEET_NAME}'!F2:F),0)`],
    ['第3次', `=IFERROR(AVERAGE('${DATA_SHEET_NAME}'!G2:G),0)`, `=IFERROR(AVERAGEIF('${DATA_SHEET_NAME}'!D2:D,"視覺變色",'${DATA_SHEET_NAME}'!G2:G),0)`, `=IFERROR(AVERAGEIF('${DATA_SHEET_NAME}'!D2:D,"聽覺聲音",'${DATA_SHEET_NAME}'!G2:G),0)`, `=IFERROR(AVERAGEIF('${DATA_SHEET_NAME}'!D2:D,"射擊標靶",'${DATA_SHEET_NAME}'!G2:G),0)`],
    ['第4次', `=IFERROR(AVERAGE('${DATA_SHEET_NAME}'!H2:H),0)`, `=IFERROR(AVERAGEIF('${DATA_SHEET_NAME}'!D2:D,"視覺變色",'${DATA_SHEET_NAME}'!H2:H),0)`, `=IFERROR(AVERAGEIF('${DATA_SHEET_NAME}'!D2:D,"聽覺聲音",'${DATA_SHEET_NAME}'!H2:H),0)`, `=IFERROR(AVERAGEIF('${DATA_SHEET_NAME}'!D2:D,"射擊標靶",'${DATA_SHEET_NAME}'!H2:H),0)`],
    ['第5次', `=IFERROR(AVERAGE('${DATA_SHEET_NAME}'!I2:I),0)`, `=IFERROR(AVERAGEIF('${DATA_SHEET_NAME}'!D2:D,"視覺變色",'${DATA_SHEET_NAME}'!I2:I),0)`, `=IFERROR(AVERAGEIF('${DATA_SHEET_NAME}'!D2:D,"聽覺聲音",'${DATA_SHEET_NAME}'!I2:I),0)`, `=IFERROR(AVERAGEIF('${DATA_SHEET_NAME}'!D2:D,"射擊標靶",'${DATA_SHEET_NAME}'!I2:I),0)`]
  ];
  dash.getRange(11, 1, trendRows.length, 5).setValues(trendRows);
  dash.getRange('A11:E11').setBackground('#047857').setFontColor('#FFFFFF').setFontWeight('bold');
  dash.getRange('B12:E16').setNumberFormat('0.0');

  // 圖表 1：全班第 1~5 次反應時間趨勢折線圖
  const trendChart = dash.newChart()
    .setChartType(Charts.ChartType.LINE)
    .addRange(dash.getRange('A11:E16'))
    .setPosition(3, 7, 10, 0)
    .setOption('title', '📈 全班第 1 ～ 5 次反應時間趨勢平均（視覺 × 聽覺 × 神槍手射擊）')
    .setOption('curveType', 'none')
    .setOption('pointSize', 7)
    .setOption('vAxis', { title: '反應時間 (ms)' })
    .setOption('hAxis', { title: '測定次別' })
    .setOption('legend', { position: 'bottom' })
    .setOption('width', 600)
    .setOption('height', 320)
    .build();
  dash.insertChart(trendChart);

  // 圖表 2：神槍手射擊各發平均長條圖
  const barChart = dash.newChart()
    .setChartType(Charts.ChartType.COLUMN)
    .addRange(dash.getRange('A11:A16'))
    .addRange(dash.getRange('E11:E16'))
    .setPosition(20, 7, 10, 0)
    .setOption('title', '🎯 神槍手射擊：全班第 1 ～ 5 發平均反應時間 (ms)')
    .setOption('vAxis', { title: '平均反應時間 (ms)', minValue: 0 })
    .setOption('legend', { position: 'none' })
    .setOption('colors', ['#00B8D4'])
    .setOption('width', 600)
    .setOption('height', 280)
    .build();
  dash.insertChart(barChart);

  dash.autoResizeColumns(1, 6);
  SpreadsheetApp.getUi().alert('✅ 已成功建立「反應時間數據」與「全班統計與圖表」（含神槍手射擊環數統計）！');
}

/**
 * 清空舊測試數據（保留第 1 列標題）
 */
function clearAllRecords() {
  const sheet = getOrCreateDataSheet();
  const lastRow = sheet.getLastRow();
  if (lastRow >= 2) {
    sheet.deleteRows(2, lastRow - 1);
  }
  SpreadsheetApp.getUi().alert('🧹 已清空所有學生數據紀錄（標題列已保留）。');
}
