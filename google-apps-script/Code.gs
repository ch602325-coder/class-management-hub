/**
 * 班級經營數位工作站 — 教師個人專屬 Google 雲端資料庫串接腳本 (Code.gs)
 *
 * 【使用方式】
 * 1. 在您自己的 Google 雲端硬碟建立一份新的 Google 試算表。
 * 2. 點選試算表上方選單「擴充功能」→「Apps Script」。
 * 3. 將此程式碼完整貼上覆蓋原有內容，按 Ctrl+S 儲存。
 * 4. 點右上角「部署」→「新增部署作業」→ 類型選「網頁應用程式」：
 *    - 執行身分：我（您的 Google 帳號）
 *    - 誰可以存取：所有人（本程式內建教師密碼驗證，無密碼無法讀寫）
 * 5. 部署並授權完成後，複製「網頁應用程式網址」，回到班級經營網站登入即可！
 *
 * 預設教師後台密碼：1234（登入網站後可隨時於後台修改密碼）
 */

const DEFAULT_PASSWORD = '1234';
const STATE_SHEET_NAME = '_系統同步狀態';
const CHUNK_SIZE = 40000; // Google Sheets 單一儲存格上限為 50,000 字元，切塊保存確保不溢位

function getStoredPassword() {
  const props = PropertiesService.getScriptProperties();
  return props.getProperty('TEACHER_PASSWORD') || DEFAULT_PASSWORD;
}

function jsonOut(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet() {
  return jsonOut({
    ok: true,
    service: 'Class Management Hub Cloud Sync',
    message: '雲端同步服務運作正常！請回到「班級經營數位工作站」網頁輸入此網址與教師密碼登入。'
  });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) {
    return jsonOut({ ok: false, error: '雲端忙碌中，請稍後再試' });
  }

  try {
    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    const body = JSON.parse(raw);
    const action = String(body.action || '');
    const password = String(body.password || '').trim();
    const expectedPw = getStoredPassword();

    if (!password || password !== expectedPw) {
      return jsonOut({ ok: false, error: '教師管理密碼錯誤，請重新確認！' });
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheetUrl = ss.getUrl();

    if (action === 'load') {
      const loaded = loadStateFromSheet(ss);
      return jsonOut({
        ok: true,
        hasData: loaded.data !== null,
        data: loaded.data,
        updatedAt: loaded.updatedAt,
        sheetUrl: sheetUrl,
        sheetName: ss.getName()
      });
    }

    if (action === 'save') {
      const data = body.data;
      if (!data || typeof data !== 'object') {
        return jsonOut({ ok: false, error: '缺少有效的班級資料' });
      }
      const nowStr = Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyy/MM/dd HH:mm:ss');
      saveStateToSheet(ss, data, nowStr);
      syncReadableSheets(ss, data, nowStr);
      return jsonOut({
        ok: true,
        updatedAt: nowStr,
        sheetUrl: sheetUrl,
        sheetName: ss.getName()
      });
    }

    if (action === 'change_password') {
      const newPassword = String(body.newPassword || '').trim();
      if (newPassword.length < 4) {
        return jsonOut({ ok: false, error: '新密碼長度請至少設定 4 個字元' });
      }
      PropertiesService.getScriptProperties().setProperty('TEACHER_PASSWORD', newPassword);
      return jsonOut({ ok: true, message: '教師雲端密碼已更新成功' });
    }

    return jsonOut({ ok: false, error: '不支援的操作類型：' + action });
  } catch (err) {
    return jsonOut({ ok: false, error: '雲端執行錯誤：' + String(err) });
  } finally {
    lock.releaseLock();
  }
}

function getOrCreateSheet(ss, name) {
  let sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
  }
  return sheet;
}

function loadStateFromSheet(ss) {
  const sheet = ss.getSheetByName(STATE_SHEET_NAME);
  if (!sheet) {
    return { data: null, updatedAt: '' };
  }
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) {
    return { data: null, updatedAt: '' };
  }
  const updatedAt = String(sheet.getRange(1, 2).getValue() || '');
  const chunkValues = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  const jsonStr = chunkValues.map(function(r) { return String(r[0] || ''); }).join('');
  if (!jsonStr) {
    return { data: null, updatedAt: updatedAt };
  }
  return {
    data: JSON.parse(jsonStr),
    updatedAt: updatedAt
  };
}

function saveStateToSheet(ss, data, nowStr) {
  const sheet = getOrCreateSheet(ss, STATE_SHEET_NAME);
  const jsonStr = JSON.stringify(data);
  const rows = [['最後同步時間', nowStr]];
  for (let i = 0; i < jsonStr.length; i += CHUNK_SIZE) {
    rows.push([jsonStr.slice(i, i + CHUNK_SIZE), '']);
  }
  sheet.clearContents();
  sheet.getRange(1, 1, rows.length, 2).setValues(rows);
}

function syncReadableSheets(ss, data, nowStr) {
  const attLabels = {
    present: '出席',
    late: '遲到',
    personal: '事假',
    sick: '病假',
    official: '公假'
  };

  // 1. 學生名單與積分
  const stuSheet = getOrCreateSheet(ss, '學生名單與積分');
  const students = Array.isArray(data.students) ? data.students : [];
  const attendance = data.attendance || {};
  const stuRows = [['座號', '姓名', '組別', '目前積分', '今日出席狀態', '最後更新時間']];
  students.forEach(function(s) {
    const stKey = attendance[s.id] || 'present';
    stuRows.push([
      String(s.seat || ''),
      String(s.name || ''),
      '第 ' + (s.group || 1) + ' 組',
      Number(s.points || 0),
      attLabels[stKey] || '出席',
      nowStr
    ]);
  });
  writeTable(stuSheet, stuRows, '#0f766e');

  // 2. 加扣分紀錄
  const logSheet = getOrCreateSheet(ss, '加扣分紀錄');
  const logs = Array.isArray(data.pointsLog) ? data.pointsLog : [];
  const logRows = [['時間', '對象', '分數變動', '事由']];
  logs.forEach(function(item) {
    logRows.push([
      String(item.time || ''),
      String(item.target || ''),
      Number(item.delta || 0),
      String(item.reason || '')
    ]);
  });
  writeTable(logSheet, logRows, '#0d9488');

  // 3. 班級公告與行事倒數
  const annSheet = getOrCreateSheet(ss, '班級公告與行事');
  const anns = Array.isArray(data.announcements) ? data.announcements : [];
  const cds = Array.isArray(data.countdowns) ? data.countdowns : [];
  const annRows = [['類別', '標題', '標籤', '日期', '內容 / 置頂']];
  cds.forEach(function(c) {
    annRows.push(['行事倒數', String(c.title || ''), '倒數日', String(c.date || ''), '']);
  });
  anns.forEach(function(a) {
    annRows.push([
      '班級公告',
      String(a.title || ''),
      String(a.tag || ''),
      String(a.date || ''),
      (a.pinned ? '[置頂] ' : '') + String(a.content || '')
    ]);
  });
  writeTable(annSheet, annRows, '#d97706');

  // 4. 導師觀察與輔導日誌
  const guideSheet = getOrCreateSheet(ss, '導師輔導日誌');
  const notes = Array.isArray(data.guidanceNotes) ? data.guidanceNotes : [];
  const stuMap = {};
  students.forEach(function(s) { stuMap[s.id] = s; });
  const typeMap = {
    praise: '亮點讚美',
    learning: '學習觀察',
    parent: '親師聯繫',
    care: '情緒關懷'
  };
  const guideRows = [['日期', '座號', '姓名', '類型', '觀察與輔導內容']];
  notes.forEach(function(n) {
    const s = stuMap[n.studentId] || {};
    guideRows.push([
      String(n.date || ''),
      String(s.seat || ''),
      String(s.name || ''),
      typeMap[n.type] || String(n.type || ''),
      String(n.content || '')
    ]);
  });
  writeTable(guideSheet, guideRows, '#475569');
}

function writeTable(sheet, rows, headerBg) {
  sheet.clearContents();
  if (rows.length === 0) return;
  sheet.getRange(1, 1, rows.length, rows[0].length).setValues(rows);
  sheet.getRange(1, 1, 1, rows[0].length)
    .setBackground(headerBg)
    .setFontColor('#ffffff')
    .setFontWeight('bold');
  sheet.setFrozenRows(1);
}
