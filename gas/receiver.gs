// ══════════════════════════════════════════════════════════
//  運転日報_ゆるり ： アプリからの受け取り と 売上の内訳
//
//  はじめに1回だけ「setupStep1」を実行すると、
//  控えの作成 → 列とシートの追加 → お試し4件 → 前後の確認 まで行います。
//  今ある金額は書き換えません。
// ══════════════════════════════════════════════════════════
const SS_NAME     = '運転日報_ゆるり';
const DAILY       = '運転日報';
const MONTHLY     = '月別集計';
const REPORT      = '陸運局報告用';
const TODO        = '要確認一覧';
const DELETED     = '削除した記録';
const CHECK       = '確認結果';
const UNKNOWN     = '要確認';
const ODO_LABEL   = '（ODO記録）';
const BASE_HEADERS = ['日付','担当者','お客様名','種別','出発地','目的地','乗車人数(男)','乗車人数(女)','障害者割引','合計時間(分)','合計料金(円)','車両','出庫時間','出庫km','帰庫時間','帰庫km','走行距離(km)','メモ','保存日時'];
const NEW_HEADERS  = ['福祉タクシー売上(円)','付添い売上(円)','待機売上(円)','救援事業売上(円)'];
const TODO_HEADERS = ['行番号','日付','担当者','お客様名','メモ','合計時間(分)','合計料金(円)','福祉タクシー(円)','付添い(円)','待機(円)','状態','保存日時'];
const COL = { date:1, staff:2, customer:3, serviceType:4, departure:5, destination:6, paxMale:7, paxFemale:8,
  disabilityDiscount:9, duration:10, fee:11, vehicle:12, departTime:13, departKm:14, arriveTime:15, arriveKm:16,
  travelKm:17, memo:18, savedAt:19, taxi:20, kyuen:21, taiki:22, rescue:23 };

// ── アプリからの受け取り ──
function doGet(e) {
  try {
    if (!e || !e.parameter || !e.parameter.data) return reply('OK v2');
    const data = JSON.parse(e.parameter.data);
    // 同じ送信が2回届くことがあるため、1件ずつ順番に処理する
    const lock = LockService.getScriptLock();
    lock.waitLock(30000);
    try {
      const sheet = getSheet();
      let result;
      if      (data.type === 'update')   result = updateJob(sheet, data);
      else if (data.type === 'delete')   result = deleteJob(sheet, data);
      else if (data.type === 'backfill') result = 'OK ' + backfill(sheet, data.items || []);
      else                               result = addJob(sheet, data);
      SpreadsheetApp.flush();
      return reply(result);
    } finally {
      lock.releaseLock();
    }
  } catch (err) {
    return reply('ERROR: ' + err.message);
  }
}

function reply(text) { return ContentService.createTextOutput(text); }

function labelOf(data) {
  if (data.type === 'odo') return ODO_LABEL;
  return data.serviceType === 'taxi' ? '福祉タクシー' : data.serviceType === 'kyuen' ? '付添い' : '待機';
}

function isYen(v) { return typeof v === 'number' && isFinite(v); }

// 合計とぴったり合う内訳だけを使う。合わない・無い時は null
function validBreakdown(b, fee) {
  if (!b || !isYen(b.taxi) || !isYen(b.kyuen) || !isYen(b.taiki)) return null;
  return b.taxi + b.kyuen + b.taiki === Number(fee || 0) ? b : null;
}

function writeBreakdown(sheet, row, b) {
  sheet.getRange(row, COL.taxi, 1, 3).setValues([b ? [b.taxi, b.kyuen, b.taiki] : [UNKNOWN, UNKNOWN, UNKNOWN]]);
  sheet.getRange(row, COL.rescue).setFormula(rescueFormula(row));
}

function rescueFormula(row) {
  return '=IF(COUNT(T' + row + ':V' + row + ')=3,U' + row + '+V' + row + ',"' + UNKNOWN + '")';
}

function addJob(sheet, data) {
  const label = labelOf(data);
  if (data.savedAt && alreadyWritten(sheet, data.savedAt, label)) return 'OK';
  const g = k => data[k] || '';
  sheet.appendRow([g('date'),g('staff'),g('customer'),label,g('departure'),g('destination'),g('paxMale'),g('paxFemale'),g('disabilityDiscount'),g('duration'),data.type === 'odo' ? '' : Number(data.fee || 0),g('vehicle'),g('departTime'),g('departKm'),g('arriveTime'),g('arriveKm'),g('travelKm'),g('memo'),g('savedAt')]);
  if (data.type !== 'odo') {
    const b = validBreakdown(data.breakdown, data.fee);
    writeBreakdown(sheet, sheet.getLastRow(), b);
    if (!b) refreshTodoList(sheet);
  }
  return 'OK';
}

// 保存日時が同じ仕事の行をさがす（1行に決まらない時は 0）
function findJobRow(sheet, savedAt) {
  const last = sheet.getLastRow();
  if (!savedAt || last < 2) return 0;
  const rows = sheet.getRange(2, 1, last - 1, COL.savedAt).getValues();
  const hit = [];
  rows.forEach((r, i) => {
    if (cellText(r[COL.savedAt - 1]) === savedAt && r[COL.serviceType - 1] !== ODO_LABEL && r[COL.fee - 1] !== '') hit.push(i + 2);
  });
  return hit.length === 1 ? hit[0] : 0;
}

// アプリで後から直した項目だけを書きかえる
function updateJob(sheet, data) {
  const row = findJobRow(sheet, data.savedAt);
  if (!row) return 'NOTFOUND';
  const f = data.fields || {};
  Object.keys(f).forEach(k => {
    if (k === 'breakdown' || k === 'date' || k === 'savedAt' || !(k in COL) || COL[k] >= COL.taxi) return;
    const v = k === 'serviceType' ? labelOf(f) : k === 'fee' ? Number(f.fee || 0) : (f[k] || '');
    sheet.getRange(row, COL[k]).setValue(v);
  });
  if ('fee' in f) {
    writeBreakdown(sheet, row, validBreakdown(f.breakdown, f.fee));
    refreshTodoList(sheet);
  }
  return 'OK';
}

// 行を「削除した記録」シートに移してから消す
function deleteJob(sheet, data) {
  const row = findJobRow(sheet, data.savedAt);
  if (!row) return 'NOTFOUND';
  const ss = sheet.getParent();
  const values = sheet.getRange(row, 1, 1, COL.rescue).getValues()[0];
  const bin = sheetOf(ss, DELETED, ['削除した日時'].concat(BASE_HEADERS, NEW_HEADERS));
  bin.appendRow([new Date()].concat(values));
  sheet.deleteRow(row);
  refreshTodoList(sheet);
  return 'OK';
}

// スマホに残っていた記録から「要確認」の行をうめる。items = [保存日時, 合計, タクシー, 付添い, 待機]
function backfill(sheet, items) {
  const last = sheet.getLastRow();
  if (last < 2) return 0;
  const rows = sheet.getRange(2, 1, last - 1, COL.rescue).getValues();
  const index = {};
  rows.forEach((r, i) => {
    const key = cellText(r[COL.savedAt - 1]);
    if (key && r[COL.serviceType - 1] !== ODO_LABEL && r[COL.fee - 1] !== '') (index[key] = index[key] || []).push(i);
  });
  let n = 0;
  items.forEach(it => {
    const hit = index[it[0]] || [];
    if (hit.length !== 1) return;
    const r = rows[hit[0]];
    const b = validBreakdown({ taxi: it[2], kyuen: it[3], taiki: it[4] }, it[1]);
    if (!b || Number(r[COL.fee - 1]) !== it[1] || !isUntouched(r)) return;
    writeBreakdown(sheet, hit[0] + 2, b);
    r[COL.taxi - 1] = b.taxi;
    n++;
  });
  if (n) refreshTodoList(sheet);
  return n;
}

// 内訳の3マスに、まだ数字が1つも入っていない行か
function isUntouched(r) { return !r.slice(COL.taxi - 1, COL.taiki).some(isYen); }

// 内訳がすべて入り、合計と合っている行か
function isSettled(r) {
  const b = r.slice(COL.taxi - 1, COL.taiki);
  return b.every(isYen) && b[0] + b[1] + b[2] === Number(r[COL.fee - 1]);
}

// ── シートを開く ──
function getBook() {
  const files = DriveApp.getFilesByName(SS_NAME);
  while (files.hasNext()) {
    const f = files.next();
    if (!f.isTrashed()) return SpreadsheetApp.open(f);
  }
  throw new Error('「' + SS_NAME + '」が見つかりません');
}

function getSheet() {
  const sheet = getBook().getSheetByName(DAILY);
  if (!sheet) throw new Error('「' + DAILY + '」シートが見つかりません');
  return sheet;
}

function sheetOf(ss, name, headers) {
  let s = ss.getSheetByName(name);
  if (!s) {
    s = ss.insertSheet(name, ss.getNumSheets());
    s.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold').setBackground('#d0e4f7');
    s.setFrozenRows(1);
  }
  return s;
}

function cellText(v) { return v instanceof Date ? v.toISOString() : String(v); }

function alreadyWritten(sheet, savedAt, label) {
  const last = sheet.getLastRow();
  if (last < 2) return false;
  return sheet.getRange(2, 1, last - 1, COL.savedAt).getValues()
    .some(r => cellText(r[COL.savedAt - 1]) === savedAt && (r[COL.serviceType - 1] === ODO_LABEL) === (label === ODO_LABEL));
}

// ── 要確認一覧 ──
function rowKey(date, customer, fee, savedAt) { return [cellText(date), customer, fee, cellText(savedAt)].join('\u0001'); }
function dailyKey(r) { return rowKey(r[COL.date - 1], r[COL.customer - 1], r[COL.fee - 1], r[COL.savedAt - 1]); }
function todoKey(t)  { return rowKey(t[1], t[3], t[6], t[11]); }

// 運転日報の「要確認」の行を一覧の下に足し、すんだ行の状態を直す（入力中の行は動かさない）
function refreshTodoList(sheet) {
  const ss = sheet.getParent();
  const todo = sheetOf(ss, TODO, TODO_HEADERS);
  const last = sheet.getLastRow();
  const rows = last < 2 ? [] : sheet.getRange(2, 1, last - 1, COL.rescue).getValues();
  const byKey = {};
  rows.forEach((r, i) => {
    if (!(r[COL.fee - 1] > 0) || r[COL.serviceType - 1] === ODO_LABEL) return;
    const k = dailyKey(r);
    (byKey[k] = byKey[k] || []).push({ row: i + 2, settled: isSettled(r) });
  });

  const tLast = todo.getLastRow();
  if (tLast > 1) {
    const range = todo.getRange(2, 1, tLast - 1, TODO_HEADERS.length);
    const list = range.getValues();
    const found = list.map(() => null);
    // 行番号まで同じものを先に決め、ずれた分は残りから順に合わせる
    list.forEach((t, i) => {
      const c = byKey[todoKey(t)] || [];
      const at = c.findIndex(x => x.row === t[0]);
      if (at >= 0) found[i] = c.splice(at, 1)[0];
    });
    list.forEach((t, i) => { if (!found[i]) found[i] = (byKey[todoKey(t)] || []).shift() || null; });
    const nums = [], states = [];
    list.forEach((t, i) => {
      const f = found[i];
      nums.push([f ? f.row : '']);
      const typed = t.slice(7, 10).some(v => v !== '');
      states.push([!f ? '表に行がありません（変更または削除ずみ）' : f.settled ? '✅ 反映ずみ' : typed && t[10] ? t[10] : '未入力']);
    });
    todo.getRange(2, 1, nums.length, 1).setValues(nums);
    todo.getRange(2, 11, states.length, 1).setValues(states);
  }

  const add = [];
  Object.keys(byKey).forEach(k => byKey[k].forEach(x => { if (!x.settled) add.push(x.row); }));
  add.sort((a, b) => a - b);
  if (add.length) {
    const values = add.map(n => {
      const r = rows[n - 2];
      return [n, r[0], r[1], r[2], r[COL.memo - 1], r[COL.duration - 1], r[COL.fee - 1], '', '', '', '未入力', cellText(r[COL.savedAt - 1])];
    });
    const start = todo.getLastRow() + 1;
    todo.getRange(start, 1, values.length, TODO_HEADERS.length).setValues(values);
    todo.getRange(start, 2, values.length, 1).setNumberFormat('yyyy-mm-dd');
    todo.getRange(start, 7, values.length, 4).setNumberFormat('#,##0');
    todo.getRange(start, 8, values.length, 3).setBackground('#fff9c4');
  }
}

// 毎朝、表に手で足した行なども一覧にのせる
function dailyRefresh() {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try { refreshTodoList(getSheet()); } finally { lock.releaseLock(); }
}

// 要確認一覧に金額を入れると自動で動く
function onTodoEdit(e) {
  const range = e && e.range;
  if (!range || range.getSheet().getName() !== TODO) return;
  if (range.getLastColumn() < 8 || range.getColumn() > 10) return;
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const todo = range.getSheet();
    const from = Math.max(2, range.getRow()), to = Math.min(range.getLastRow(), todo.getLastRow());
    for (let n = from; n <= to; n++) applyTodoRow(todo, n);
  } finally {
    lock.releaseLock();
  }
}

function applyTodoRow(todo, n) {
  const t = todo.getRange(n, 1, 1, TODO_HEADERS.length).getValues()[0];
  const state = todo.getRange(n, 11);
  const input = t.slice(7, 10);
  if (input.every(v => v === '')) return;
  if (input.some(v => v !== '' && !(isYen(v) && v >= 0))) { state.setValue('⚠️ 数字だけを入れてください'); return; }
  const b = input.map(v => v === '' ? 0 : v);
  const diff = Number(t[6]) - (b[0] + b[1] + b[2]);
  if (diff !== 0) {
    state.setValue(diff > 0 ? '入力中：あと' + diff + '円' : '⚠️ 合計より' + (-diff) + '円多いです');
    return;
  }
  const sheet = todo.getParent().getSheetByName(DAILY);
  const last = sheet.getLastRow();
  const rows = last < 2 ? [] : sheet.getRange(2, 1, last - 1, COL.rescue).getValues();
  let row = 0;
  if (t[0] >= 2 && rows[t[0] - 2] && dailyKey(rows[t[0] - 2]) === todoKey(t)) {
    row = t[0];
  } else {
    const hit = [];
    rows.forEach((r, i) => { if (dailyKey(r) === todoKey(t)) hit.push(i + 2); });
    if (hit.length === 1) row = hit[0];
  }
  if (!row) { state.setValue('⚠️ 表の行が見つかりません'); return; }
  writeBreakdown(sheet, row, { taxi: b[0], kyuen: b[1], taiki: b[2] });
  todo.getRange(n, 1).setValue(row);
  state.setValue('✅ 反映ずみ');
}

// ── 集計の計算式 ──
// 今ある「売上合計」と同じ条件（日付がその月・合計料金が0より大きい）で数える。
// 内訳の3マスがすべて数字の行だけを「わかっている仕事」とし、残りを要確認とする。
function formulasFor(from, to) {
  const c = x => "'" + DAILY + "'!$" + x + ':$' + x;
  const month = c('A') + ',">="&' + from + ',' + c('A') + ',"<"&' + to + ',' + c('K') + ',">0"';
  const known = month + ',' + ['T', 'U', 'V'].map(x => c(x) + ',">=0"').join(',');
  const sum = (x, cond) => 'SUMIFS(' + c(x) + ',' + cond + ')';
  const cnt = cond => 'COUNTIFS(' + cond + ')';
  const pos = x => ',' + c(x) + ',">0"';
  return {
    taxiCount:    '=' + cnt(known + pos('T')),
    taxi:         '=' + sum('T', known),
    rescueCount:  '=' + cnt(known + pos('U')) + '+' + cnt(known + pos('V')) + '-' + cnt(known + pos('U') + pos('V')),
    rescue:       '=' + sum('W', known),
    knownCount:   '=' + cnt(known),
    unknownCount: '=' + cnt(month) + '-' + cnt(known),
    unknown:      '=' + sum('K', month) + '-' + sum('K', known),
    total:        '=' + sum('K', month),
  };
}

function setupDaily(sheet) {
  const last = sheet.getLastRow();
  if (sheet.getMaxColumns() < COL.rescue) sheet.insertColumnsAfter(sheet.getMaxColumns(), COL.rescue - sheet.getMaxColumns());
  const head = sheet.getRange(1, COL.taxi, 1, 4);
  const now = head.getValues()[0];
  if (now.some((v, i) => v !== '' && v !== NEW_HEADERS[i])) throw new Error('T〜W列に別の内容があります。何も変えずに止めました');
  head.setValues([NEW_HEADERS]).setFontWeight('bold').setBackground('#d0e4f7');
  if (last < 2) return;
  const rows = sheet.getRange(2, 1, last - 1, COL.rescue).getValues();
  const vals = [], forms = [];
  rows.forEach((r, i) => {
    const job = r[COL.fee - 1] > 0 && r[COL.serviceType - 1] !== ODO_LABEL;
    vals.push(r.slice(COL.taxi - 1, COL.taiki).map(v => job && v === '' ? UNKNOWN : v));
    forms.push([job ? rescueFormula(i + 2) : '']);
  });
  sheet.getRange(2, COL.taxi, vals.length, 3).setValues(vals);
  sheet.getRange(2, COL.rescue, forms.length, 1).setFormulas(forms);
  sheet.getRange(2, COL.taxi, vals.length, 4).setNumberFormat('#,##0');
}

function monthOf(v) {
  if (v instanceof Date) return [v.getFullYear(), v.getMonth() + 1];
  const m = String(v).match(/(\d{4})年\s*(\d{1,2})月/);
  return m ? [Number(m[1]), Number(m[2])] : null;
}

function setupMonthly(ss) {
  const s = ss.getSheetByName(MONTHLY);
  if (s.getMaxColumns() < 8) s.insertColumnsAfter(s.getMaxColumns(), 8 - s.getMaxColumns());
  const heads = ['福祉タクシー', '救援事業', UNKNOWN];
  const head = s.getRange(1, 6, 1, 3);
  if (head.getValues()[0].some((v, i) => v !== '' && v !== heads[i])) throw new Error('月別集計のF〜H列に別の内容があります');
  head.setValues([heads]).setFontWeight('bold').setBackground('#d0e4f7');
  const months = s.getRange(2, 1, s.getLastRow() - 1, 1).getValues();
  months.forEach((r, i) => {
    const m = monthOf(r[0]);
    if (!m) return;
    const f = formulasFor('DATE(' + m[0] + ',' + m[1] + ',1)', 'DATE(' + m[0] + ',' + (m[1] + 1) + ',1)');
    s.getRange(i + 2, 6, 1, 3).setFormulas([[f.taxi, f.rescue, f.unknown]]).setNumberFormat('#,##0');
  });
}

function fiscalYearNow() {
  const d = new Date();
  return d.getMonth() >= 3 ? d.getFullYear() : d.getFullYear() - 1;
}

function setupReport(ss) {
  let s = ss.getSheetByName(REPORT);
  const year = s && s.getRange('B1').getValue() ? s.getRange('B1').getValue() : fiscalYearNow();
  if (!s) s = ss.insertSheet(REPORT, ss.getNumSheets());
  s.getRange('A1:C1').setValues([['年度（4月〜翌年3月）', year, '← 数字を変えると、その年度の表になります']]);
  s.getRange('B1').setBackground('#fff9c4').setFontWeight('bold');
  const head = ['月','福祉タクシー 件数','福祉タクシー 金額(円)','救援事業 件数','救援事業 金額(円)','合計 件数','合計 金額(円)','要確認 件数','要確認 金額(円)','売上合計(円)','確認'];
  s.getRange(3, 1, 1, head.length).setValues([head]).setFontWeight('bold').setBackground('#d0e4f7').setWrap(true);
  const out = [];
  for (let i = 0; i < 12; i++) {
    const r = 4 + i;
    const f = formulasFor('$A' + r, 'EDATE($A' + r + ',1)');
    out.push(['=DATE($B$1,' + (4 + i) + ',1)', f.taxiCount, f.taxi, f.rescueCount, f.rescue, f.knownCount, '=C' + r + '+E' + r, f.unknownCount, f.unknown, f.total, checkFormula(r)]);
  }
  out.push(['="年度合計"'].concat('BCDEFGHIJ'.split('').map(c => '=SUM(' + c + '4:' + c + '15)'), checkFormula(16)));
  s.getRange(4, 1, 13, head.length).setFormulas(out);
  s.getRange(4, 1, 12, 1).setNumberFormat('yyyy"年"m"月"');
  s.getRange(4, 2, 13, 9).setNumberFormat('#,##0');
  s.getRange(16, 1, 1, head.length).setFontWeight('bold').setBackground('#e8f5e9');
  s.getRange(18, 1, 5, 1).setValues([
    ['・福祉タクシーの金額には、介助料・ワゴン料・高速代を含みます。障害者割引は引いたあとの金額です。'],
    ['・救援事業は、付添いと待機の合計です。'],
    ['・両方を使った仕事は、福祉タクシー1件・救援事業1件・合計1件と数えます（両方を足すと合計より多くなります）。'],
    ['・要確認は、内訳がまだわからない仕事です。「要確認一覧」に入力すると、福祉タクシーと救援事業に移ります。'],
    ['・確認が「✅」なら、福祉タクシー＋救援事業＋要確認＝売上合計 です。'],
  ]);
  s.setFrozenRows(3);
}

function checkFormula(r) { return '=IF(C' + r + '+E' + r + '+I' + r + '=J' + r + ',"✅","⚠️ 合いません")'; }

// ── はじめに1回だけ実行 ──
function setupStep1() {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const sheet = getSheet();
    const ss = sheet.getParent();

    // 1. 控え
    const stamp = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd_HHmm');
    const copy = ss.copy(SS_NAME + '_控え_' + stamp);

    // 2. 列とシートを足す
    const before = monthlyTotals(ss);
    setupDaily(sheet);
    setupMonthly(ss);
    setupReport(ss);
    refreshTodoList(sheet);
    sheetOf(ss, DELETED, ['削除した日時'].concat(BASE_HEADERS, NEW_HEADERS));
    SpreadsheetApp.flush();

    // 3. お試し → 消す → 前後を比べる
    const tests = runTests(sheet);
    SpreadsheetApp.flush();
    writeCheck(ss, before, monthlyRows(ss), tests, copy.getName());

    // 4. 自動で動くしかけ（一覧に入力した時・毎朝）
    ScriptApp.getProjectTriggers().forEach(t => {
      if (['onTodoEdit', 'dailyRefresh'].includes(t.getHandlerFunction())) ScriptApp.deleteTrigger(t);
    });
    ScriptApp.newTrigger('onTodoEdit').forSpreadsheet(ss).onEdit().create();
    ScriptApp.newTrigger('dailyRefresh').timeBased().everyDays(1).atHour(5).create();
    Logger.log('できました。スプレッドシートの「' + CHECK + '」シートを見てください');
  } finally {
    lock.releaseLock();
  }
}

function monthlyRows(ss) {
  SpreadsheetApp.flush();
  const s = ss.getSheetByName(MONTHLY);
  return s.getRange(2, 1, s.getLastRow() - 1, 8).getValues();
}
function monthlyTotals(ss) {
  const s = ss.getSheetByName(MONTHLY);
  return s.getRange(2, 1, s.getLastRow() - 1, 3).getValues();
}

// 4種類の仕事を入れて、列に正しく分かれるか見てから消す
function runTests(sheet) {
  const base = Date.now();
  const cases = [
    ['タクシーだけ',     { taxi: 3040, kyuen: 0,    taiki: 0 }],
    ['付添いだけ',       { taxi: 0,    kyuen: 4000, taiki: 0 }],
    ['待機だけ',         { taxi: 0,    kyuen: 0,    taiki: 1500 }],
    ['全部混ざった仕事', { taxi: 6080, kyuen: 2000, taiki: 1500 }],
  ];
  const results = [];
  const ids = cases.map((c, i) => new Date(base + i).toISOString());
  const today = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd');
  try {
    cases.forEach((c, i) => {
      const b = c[1], fee = b.taxi + b.kyuen + b.taiki;
      addJob(sheet, { type: 'service', date: today, savedAt: ids[i], customer: 'お試し（自動で消えます）',
        serviceType: b.taxi ? 'taxi' : b.kyuen ? 'kyuen' : 'taiki', fee: fee, breakdown: b });
      SpreadsheetApp.flush();
      const got = sheet.getRange(findJobRow(sheet, ids[i]), COL.taxi, 1, 4).getValues()[0];
      const want = [b.taxi, b.kyuen, b.taiki, b.kyuen + b.taiki];
      results.push([c[0], fee].concat(got, [want.every((v, k) => v === got[k]) ? '✅' : '⚠️ 合いません']));
    });
  } finally {
    ids.forEach(id => { const r = findJobRow(sheet, id); if (r) sheet.deleteRow(r); });
  }
  return results;
}

function writeCheck(ss, before, after, tests, copyName) {
  const old = ss.getSheetByName(CHECK);
  if (old) ss.deleteSheet(old);
  const s = ss.insertSheet(CHECK, ss.getNumSheets());
  const out = [['控えの名前', copyName, '', '', '', '', '', ''], ['', '', '', '', '', '', '', ''],
    ['月', '直す前の売上合計', '直した後の売上合計', '前と同じ？', '福祉タクシー', '救援事業', UNKNOWN, '3つの合計＝売上合計？']];
  after.forEach((a, i) => out.push([a[0], before[i][2], a[2], before[i][2] === a[2] ? '✅' : '⚠️ ちがいます', a[5], a[6], a[7],
    a[5] + a[6] + a[7] === a[2] ? '✅' : '⚠️ 合いません']));
  out.push(['', '', '', '', '', '', '', '']);
  out.push(['お試し（データは消しました）', '合計', '福祉タクシー', '付添い', '待機', '救援事業', '結果', '']);
  tests.forEach(t => out.push(t.concat([''])));
  s.getRange(1, 1, out.length, 8).setValues(out);
  s.getRange(3, 1, 1, 8).setFontWeight('bold').setBackground('#d0e4f7');
  s.getRange(5 + after.length, 1, 1, 8).setFontWeight('bold').setBackground('#d0e4f7');
  s.getRange(4, 2, out.length - 3, 6).setNumberFormat('#,##0');
}

// 全項目が同じで保存日時がある行を、最初の1行だけ残して消す（必要な時だけ手動で実行）
function removeDuplicateRows() {
  const sheet = getSheet();
  const last = sheet.getLastRow();
  if (last < 2) return;
  const seen = new Set(), dup = [];
  sheet.getRange(2, 1, last - 1, COL.savedAt).getValues().forEach((r, i) => {
    if (!cellText(r[COL.savedAt - 1])) return;
    const key = r.map(cellText).join('\u0001');
    if (seen.has(key)) dup.push(i + 2); else seen.add(key);
  });
  dup.reverse().forEach(n => sheet.deleteRow(n));
  Logger.log('重複 ' + dup.length + ' 行を削除しました');
}
