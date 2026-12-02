const BREAKDOWN_HEADERS = ['タクシー運賃','付添い料','待機料'];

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
      sheet.appendRow([data.date||'',data.staff||'',data.customer||'',svcLabel,data.departure||'',data.destination||'',data.paxMale||'',data.paxFemale||'',data.disabilityDiscount||'',data.duration||'',data.fee||'',data.vehicle||'',data.departTime||'',data.departKm||'',data.arriveTime||'',data.arriveKm||'',data.travelKm||'',data.memo||'',data.savedAt||'',
        amount(data.taxiFee),amount(data.kyuenFee),amount(data.taikiFee)]);
      SpreadsheetApp.flush();
    } finally {
      lock.releaseLock();
    }
    return ContentService.createTextOutput('OK');
  } catch(err) {
    return ContentService.createTextOutput('ERROR: ' + err.message);
  }
}

// 内訳を送らない記録（出退庫や古いアプリ）は空欄、0円は0と書く
function amount(v) {
  return (v === undefined || v === null || v === '') ? '' : v;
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
    const headers = ['日付','担当者','お客様名','サービス種別','出発地','目的地','乗車人数(男)','乗車人数(女)','障害者割引','合計時間(分)','合計料金(円)','車両','出庫時間','出庫km','帰庫時間','帰庫km','走行距離(km)','メモ','保存日時'].concat(BREAKDOWN_HEADERS);
    sheet.appendRow(headers);
    sheet.getRange(1,1,1,headers.length).setFontWeight('bold').setBackground('#d0e4f7');
    sheet.setFrozenRows(1);
  }
  if (sheet.getRange(1, 20).getValue() === '') {
    sheet.getRange(1, 20, 1, 3).setValues([BREAKDOWN_HEADERS]);
    sheet.getRange(1, 19).copyTo(sheet.getRange(1, 20, 1, 3), SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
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

// 一度だけ手動で実行：月別集計に内訳の列を足し、車両別の月次集計シートを作る（どちらも既存のデータは変更しない）
function setupSummaries() {
  Logger.log(addMonthlyBreakdown());
  Logger.log(addVehicleMonthlySheet());
}

function monthRange(y, mo) {
  const ny = mo === 12 ? y + 1 : y, nm = mo === 12 ? 1 : mo + 1;
  return `'運転日報'!$A:$A,">="&DATE(${y},${mo},1),'運転日報'!$A:$A,"<"&DATE(${ny},${nm},1)`;
}

// 月別集計のF〜I列に、タクシー運賃・付添い料・待機料・合計を追加する（内訳のない月は空欄）
function addMonthlyBreakdown() {
  const summary = getSheet().getParent().getSheetByName('月別集計');
  const head = summary.getRange(1, 6, 1, 4);
  if (head.getValues()[0].some(v => v !== '')) {
    return '月別集計：F〜I列にすでに何か入っているため、変更しませんでした';
  }
  head.setValues([BREAKDOWN_HEADERS.concat(['合計'])]);
  summary.getRange(1, 5).copyTo(head, SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
  const last = summary.getLastRow();
  const labels = summary.getRange(2, 1, last - 1, 1).getDisplayValues();
  labels.forEach(([label], i) => {
    const m = label.match(/(\d+)年(\d+)月/);
    if (!m) return;
    const inMonth = monthRange(Number(m[1]), Number(m[2]));
    const row = i + 2;
    const formulas = ['T','U','V'].map(c =>
      `=IF(COUNTIFS(${inMonth},'運転日報'!$${c}:$${c},"<>")=0,"",SUMIFS('運転日報'!$${c}:$${c},${inMonth}))`);
    formulas.push(`=IF(F${row}="","",F${row}+G${row}+H${row})`);
    summary.getRange(row, 6, 1, 4).setFormulas([formulas]);
    summary.getRange(row, 3).copyTo(summary.getRange(row, 6, 1, 4), SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
  });
  return '月別集計：内訳の列を追加しました';
}

// 車両別月次集計シートを新しく作る（2026年5月〜2027年12月。1か月＝各車両・その他・合計の5行）
// 走行距離は出退庫（ODO記録）の行、時間・売上は送迎の行から集計する
// 「その他」は車両欄が空か複数台の記録で、5行目の合計は月別集計の売上合計と一致する
function addVehicleMonthlySheet() {
  const ss = getSheet().getParent();
  const name = '車両別月次集計';
  if (ss.getSheetByName(name)) return name + '：すでにあるため、変更しませんでした';
  const sheet = ss.insertSheet(name);
  const headers = ['月','車両','走行距離(km)','稼働時間(時間)','売上合計(円)','タクシー運賃','付添い料','待機料'];
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold').setBackground('#d0e4f7');
  sheet.setFrozenRows(1);
  const vehicles = ['ヴェルファイア','タント','エブリィワゴン'];
  const src = { km: 'Q', min: 'J', fee: 'K', taxi: 'T', kyuen: 'U', taiki: 'V' };
  const sum = (col, inMonth, extra) => `SUMIFS('運転日報'!$${col}:$${col},${inMonth}${extra})`;
  const odo = `,'運転日報'!$D:$D,"（ODO記録）"`;
  const breakdown = (col, inMonth, extra) =>
    `=IF(COUNTIFS(${inMonth}${extra},'運転日報'!$${col}:$${col},"<>")=0,"",${sum(col, inMonth, extra)})`;
  const values = [], bold = [];
  let row = 2;
  for (let y = 2026, mo = 5; y < 2028; mo === 12 ? (y++, mo = 1) : mo++) {
    const label = `${y}年${mo}月`, inMonth = monthRange(y, mo), first = row;
    vehicles.forEach(v => {
      const veh = `,'運転日報'!$L:$L,"${v}"`;
      values.push([label, v, '=' + sum(src.km, inMonth, odo + veh), `=${sum(src.min, inMonth, veh)}/60`, '=' + sum(src.fee, inMonth, veh),
        breakdown(src.taxi, inMonth, veh), breakdown(src.kyuen, inMonth, veh), breakdown(src.taiki, inMonth, veh)]);
      row++;
    });
    const above = c => `SUM(${c}${first}:${c}${row - 1})`;
    const other = (c, total) => `=${total}-${above(c)}`;
    const otherB = (c, col) => `=IF(COUNTIFS(${inMonth},'運転日報'!$${col}:$${col},"<>")=0,"",${sum(col, inMonth, '')}-${above(c)})`;
    values.push([label, 'その他', other('C', sum(src.km, inMonth, odo)), other('D', `${sum(src.min, inMonth, '')}/60`), other('E', sum(src.fee, inMonth, '')),
      otherB('F', src.taxi), otherB('G', src.kyuen), otherB('H', src.taiki)]);
    row++;
    const tot = c => `=SUM(${c}${first}:${c}${row - 1})`;
    const totB = c => `=IF(COUNT(${c}${first}:${c}${row - 1})=0,"",SUM(${c}${first}:${c}${row - 1}))`;
    values.push([label, '合計', tot('C'), tot('D'), tot('E'), totB('F'), totB('G'), totB('H')]);
    bold.push(row);
    row++;
  }
  sheet.getRange(2, 1, values.length, headers.length).setFormulas(values);
  sheet.getRange(2, 3, values.length, 1).setNumberFormat('#,##0');
  sheet.getRange(2, 4, values.length, 1).setNumberFormat('0.0');
  sheet.getRange(2, 5, values.length, 4).setNumberFormat('#,##0');
  bold.forEach(r => sheet.getRange(r, 1, 1, headers.length).setFontWeight('bold').setBackground('#f3f3f3'));
  sheet.autoResizeColumns(1, headers.length);
  return name + '：シートを作りました';
}

// 一度だけ手動で実行：すでに入っている重複行（全項目が同じで保存日時がある行）を、最初の1行だけ残して削除する
function removeDuplicateRows() {
  const sheet = getSheet();
  const last = sheet.getLastRow();
  if (last < 2) return;
  const rows = sheet.getRange(2, 1, last - 1, 22).getValues();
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
