function doGet(e) {
  try {
    if (!e.parameter.data) {
      return ContentService.createTextOutput('OK');
    }
    const data = JSON.parse(e.parameter.data);
    // 同じ送信が通信の再送で2回届くことがあるため、1件ずつ順番に処理して重複を確認する
    const lock = LockService.getScriptLock();
    lock.waitLock(30000);
    try {
      const sheet = getSheet();
      const svcLabel = data.serviceType==='taxi' ? '福祉タクシー' : data.serviceType==='kyuen' ? '付添い' : data.type==='odo' ? '（ODO記録）' : '待機';
      if (data.savedAt && alreadyWritten(sheet, data.savedAt, svcLabel)) {
        return ContentService.createTextOutput('OK');
      }
      sheet.appendRow([data.date||'',data.staff||'',data.customer||'',svcLabel,data.departure||'',data.destination||'',data.paxMale||'',data.paxFemale||'',data.disabilityDiscount||'',data.duration||'',data.fee||'',data.vehicle||'',data.departTime||'',data.departKm||'',data.arriveTime||'',data.arriveKm||'',data.travelKm||'',data.memo||'',data.savedAt||'']);
      SpreadsheetApp.flush();
    } finally {
      lock.releaseLock();
    }
    return ContentService.createTextOutput('OK');
  } catch(err) {
    return ContentService.createTextOutput('ERROR: ' + err.message);
  }
}

function getSheet() {
  const ssName = '運転日報_ゆるり';
  let ss;
  const files = DriveApp.getFilesByName(ssName);
  if (files.hasNext()) {
    ss = SpreadsheetApp.open(files.next());
  } else {
    ss = SpreadsheetApp.create(ssName);
  }
  let sheet = ss.getSheetByName('運転日報');
  if (!sheet) {
    sheet = ss.insertSheet('運転日報');
    const headers = ['日付','担当者','お客様名','サービス種別','出発地','目的地','乗車人数(男)','乗車人数(女)','障害者割引','合計時間(分)','合計料金(円)','車両','出庫時間','出庫km','帰庫時間','帰庫km','走行距離(km)','メモ','保存日時'];
    sheet.appendRow(headers);
    sheet.getRange(1,1,1,headers.length).setFontWeight('bold').setBackground('#d0e4f7');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function cellText(v) {
  return v instanceof Date ? v.toISOString() : String(v);
}

// 直近200行に、保存日時と種別が同じ行があるか
function alreadyWritten(sheet, savedAt, svcLabel) {
  const last = sheet.getLastRow();
  if (last < 2) return false;
  const n = Math.min(200, last - 1);
  const rows = sheet.getRange(last - n + 1, 1, n, 19).getValues();
  return rows.some(r => cellText(r[18]) === savedAt && cellText(r[3]) === svcLabel);
}

// 一度だけ手動で実行：すでに入っている重複行（全項目が同じで保存日時がある行）を、最初の1行だけ残して削除する
function removeDuplicateRows() {
  const sheet = getSheet();
  const last = sheet.getLastRow();
  if (last < 2) return;
  const rows = sheet.getRange(2, 1, last - 1, 19).getValues();
  const seen = new Set();
  const dupRowNumbers = [];
  rows.forEach((r, i) => {
    if (!cellText(r[18])) return;
    const key = r.map(cellText).join('\u0001');
    if (seen.has(key)) dupRowNumbers.push(i + 2);
    else seen.add(key);
  });
  dupRowNumbers.reverse().forEach(n => sheet.deleteRow(n));
  Logger.log('重複を ' + dupRowNumbers.length + ' 行削除しました');
}
