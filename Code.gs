// FitTrack Google Apps Script Backend
// 貼到 Google Apps Script 編輯器 → 部署 → 管理部署作業 → 編輯 → 版本選「新版本」→ 部署（網址不變）

const SPREADSHEET_ID = '1gNKESR6ehk24Pqbzy0unsN9PYgVaX_rE8V5kIKZXfao'
const SHEET_NAME = 'WorkoutLogs'
const DETAIL_NAME = '明細'
const LOG_HEADER = ['id', '日期', '課表', '動作', '時長(分)', 'data_json']
const DETAIL_HEADER = ['log_id', '日期', '類型', '課表', '動作', '部位', '第幾組', '重量kg', '次數', '有氧分鐘', '痠痛部位', '可練時間(分)', '當日調整', '備註']

// 取得分頁；沒有就建立；第 1 列不是表頭就補一列表頭（舊資料下移，不會遺失）
function ensureSheet(name, header) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID)
  let sheet = ss.getSheetByName(name)
  if (!sheet) sheet = ss.insertSheet(name)
  const first = sheet.getLastRow() > 0 ? String(sheet.getRange(1, 1).getValue()) : ''
  if (first !== header[0]) {
    if (sheet.getLastRow() > 0) sheet.insertRowBefore(1)
    sheet.getRange(1, 1, 1, header.length).setValues([header]).setFontWeight('bold')
    sheet.setFrozenRows(1)
  }
  return sheet
}

function getSheet() {
  const sheet = ensureSheet(SHEET_NAME, LOG_HEADER)
  sheet.setColumnWidth(6, 600)
  return sheet
}

function doGet(e) {
  try {
    const sheet = getSheet()
    const logs = sheet.getDataRange().getValues()
      .filter(r => r[0] && r[0] !== 'id' && r[5])
      .map(r => { try { return JSON.parse(r[5]) } catch (err) { return null } })
      .filter(Boolean)
      .sort((a, b) => new Date(b.date) - new Date(a.date))
    return ok({ logs })
  } catch (err) {
    return fail(err.message)
  }
}

function doPost(e) {
  try {
    const log = JSON.parse(e.postData.contents)
    if (!log || !log.id) return fail('invalid payload')
    const sheet = getSheet()
    const exists = sheet.getDataRange().getValues().some(r => String(r[0]) === String(log.id))
    if (exists) return ok({ saved: false, reason: 'duplicate' })
    const date = Utilities.formatDate(new Date(log.date), 'Asia/Taipei', 'yyyy/MM/dd')
    const durMin = Math.round((log.durationMs || 0) / 60000)
    const exNames = (log.exercises || []).map(x => x.name.split(' ')[0]).join(', ')
    sheet.appendRow([log.id, date, log.dayLabel + ' ' + log.dayName, exNames, durMin, JSON.stringify(log)])
    appendDetail(log)
    return ok({ saved: true })
  } catch (err) {
    return fail(err.message)
  }
}

// 一筆訓練 → 每組一列（方便樞紐分析、給 Claude 讀）
function detailRows(log) {
  const date = Utilities.formatDate(new Date(log.date), 'Asia/Taipei', 'yyyy/MM/dd')
  const st = log.status || {}
  const type = log.type === 'free' ? '自由' : ((log.changes || []).length ? '課表(調整)' : '課表')
  const rows = []
  ;(log.exercises || []).forEach(ex => {
    const cardio = ex.kind === 'cardio'
    ;(ex.sets || []).forEach((s, i) => {
      rows.push([
        log.id, date, type, log.dayLabel + ' ' + log.dayName,
        ex.name.split(' ')[0], ex.muscle || '', i + 1,
        cardio ? '' : num(s.weight), cardio ? '' : num(s.reps), cardio ? num(s.minutes) : '',
        (st.sore || []).join('、'), st.timeLimit || '', (log.changes || []).join('，'),
        [st.note, cardio ? s.note : ''].filter(Boolean).join('；')
      ])
    })
  })
  return rows
}

function appendDetail(log) {
  const rows = detailRows(log)
  if (!rows.length) return
  const sheet = ensureSheet(DETAIL_NAME, DETAIL_HEADER)
  sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, DETAIL_HEADER.length).setValues(rows)
}

// 手動執行一次：依 WorkoutLogs 全部重建「明細」分頁（第一次部署後先跑這個）
function rebuildDetail() {
  const logs = getSheet().getDataRange().getValues()
    .filter(r => r[0] && r[0] !== 'id' && r[5])
    .map(r => { try { return JSON.parse(r[5]) } catch (err) { return null } })
    .filter(Boolean)
    .sort((a, b) => new Date(a.date) - new Date(b.date))
  const sheet = ensureSheet(DETAIL_NAME, DETAIL_HEADER)
  if (sheet.getLastRow() > 1) sheet.getRange(2, 1, sheet.getLastRow() - 1, DETAIL_HEADER.length).clearContent()
  const rows = logs.flatMap(detailRows)
  if (rows.length) sheet.getRange(2, 1, rows.length, DETAIL_HEADER.length).setValues(rows)
}

function num(v) {
  const n = parseFloat(v)
  return isNaN(n) ? (v || '') : n
}

function ok(data) {
  return ContentService
    .createTextOutput(JSON.stringify({ ok: true, ...data }))
    .setMimeType(ContentService.MimeType.JSON)
}

function fail(msg) {
  return ContentService
    .createTextOutput(JSON.stringify({ ok: false, error: msg }))
    .setMimeType(ContentService.MimeType.JSON)
}
