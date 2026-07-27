/**
 * ============================================================================
 * 放課後等デイサービス 送迎管理スプレッドシート 自動化スクリプト
 * ============================================================================
 *
 * 【運用の流れ】
 *  1. 「HUGコピペ」シートに、HUGの送迎データをその日ぶん貼り付ける
 *  2. メニュー「🚌 送迎表」→「② 日別シートを作成（HUG取込）」を実行
 *     → 「テンプレート」シートを元に日別シート（例:「7月15日」）が作られ、
 *       右側に「調整テーブル」（対象者名/区分/開始/終了/役割）が自動展開される
 *  3. 調整テーブルの時間・役割を手で修正すると、左側の10分刻みタイムライン
 *     （9:00〜18:00）が onEdit で自動的に塗り直される
 *     （メニュー「③ タイムラインを更新」でも手動更新できる）
 *
 * 【タイムラインの表示ルール】
 *  - 役割が「運転手」「添乗員」の指導員 … 行全体を薄グレー（＝フロア在室）、
 *    調整テーブルで指定した時間帯だけ白抜き＋「送迎」の文字（複数回の送迎もOK）
 *  - 役割が「在室」の生徒 … 開始〜終了の時間帯に「在」の文字
 *  - 白黒印刷でも判読できる配色・文字ベースの表現
 */

//============================================================================
// 設定（シート名・レイアウトを変えたいときはここを編集）
//============================================================================
const CONFIG = {
  SHEET_HUG: 'HUGコピペ',         // HUGからの貼り付け用シート名
  SHEET_TEMPLATE: 'テンプレート',  // 日別シートの雛形シート名
  DAILY_NAME_FORMAT: 'M月d日',     // 日別シート名の形式（例: 7月15日）

  // タイムライン（左側グリッド）: A列＝名前、上部＝時間軸
  TL: {
    START_HOUR: 9,   // タイムライン開始時刻
    END_HOUR: 18,    // タイムライン終了時刻
    SLOT_MIN: 10,    // 刻み（分）
    HEADER_ROW: 3,   // 時間軸ヘッダーを置く行
    NAME_COL: 1,     // 名前列（A列）
    FIRST_COL: 2,    // 最初の時間列（B列）
    SLOT_WIDTH: 32,  // 時間列の幅(px)
  },

  SECTION_STAFF: '【指導員】',
  SECTION_STUDENT: '【生徒】',

  // テンプレート新規作成時に投入する指導員名簿（作成後はシート上で自由に編集可）
  DEFAULT_STAFF: ['中野', '池上', '茨木', '中川', '吉岡', '木瀬', '村田',
                  '重留', '奥村', '留田', '髙中父', '髙中娘', '松倉', '森'],

  // 調整テーブル（タイムラインの右側に自動展開される表）
  ADJ: {
    MARKER: '■調整テーブル',  // 表の目印セル（この文字を頼りに位置を特定する）
    GAP_COLS: 2,               // タイムライン終端から表までの空き列数
    SPARE_ROWS: 10,            // 追記用の予備行数（指導員の2回目の送迎など）
    HEADERS: ['対象者名', '区分', '開始/お迎え時間', '終了/フロア戻り時間', '役割'],
  },

  KUBUN_STUDENT: '生徒',
  KUBUN_STAFF: '指導員',
  ROLE_ZAI: '在室',
  ROLE_DRIVER: '運転手',
  ROLE_ESCORT: '添乗員',

  COLOR: {
    GRAY: '#d9d9d9',    // 指導員の在室（ベース）
    WHITE: '#ffffff',   // 送迎中の白抜き
    BAND: '#efefef',    // セクション帯（【指導員】【生徒】）
    HEADER: '#f3f3f3',  // ヘッダー背景
    BORDER: '#cccccc',  // 罫線
  },
  TEXT_SOGEI: '送迎',
  TEXT_ZAI: '在',

  // 週間表（④ 週間表を作成）: 行＝生徒 / 列＝曜日 / 出席○・欠席空欄。
  // カリキュラムとタブレットを曜日ごとに施設全体で交互提供する前提。
  WEEKLY: {
    SHEET_PREFIX: '週間',                     // 生成シート名の接頭辞（例: 週間 7月20日〜）
    DAYS: 6,                                   // 月〜土=6（日曜も含めるなら7）
    ACTIVITIES: ['カリキュラム', 'タブレット'], // 交互に提供する活動
    ACTIVITY_COLORS: ['#fce5cd', '#cfe2f3'],   // 活動帯の色（ACTIVITIESと対応）
    START_ACTIVITY_INDEX: 0,                   // 週初日(月)の活動: 0=カリキュラム, 1=タブレット
    TEXT_PRESENT: '○',                        // 出席マーク（欠席は空欄）
  },
};

//============================================================================
// メニュー・トリガー
//============================================================================

/** スプレッドシートを開いたときにカスタムメニューを追加する */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('🚌 送迎表')
    .addItem('① 初期セットアップ（HUGコピペ・テンプレート作成）', 'setupWorkbook')
    .addItem('② 日別シートを作成（HUG取込）', 'createDailySheetFromHug')
    .addItem('③ タイムラインを更新（このシート）', 'redrawTimelineForActiveSheet')
    .addSeparator()
    .addItem('④ 週間表を作成（出席＋カリキュラム/タブレット）', 'createWeeklySheet')
    .addToUi();
}

/**
 * セル編集時に自動実行されるシンプルトリガー。
 * 日別シートの「調整テーブル」またはA列の名前が編集されたら、
 * そのシートのタイムラインを塗り直す。
 */
function onEdit(e) {
  try {
    if (!e || !e.range) return;
    const sheet = e.range.getSheet();
    const name = sheet.getName();
    if (name === CONFIG.SHEET_HUG || name === CONFIG.SHEET_TEMPLATE) return;

    const marker = findAdjustMarker_(sheet);
    if (!marker) return; // 調整テーブルが無い＝日別シートではない

    const tCol = marker.getColumn();
    const tLastCol = tCol + CONFIG.ADJ.HEADERS.length - 1;
    const r = e.range;

    const touchesTable =
      r.getLastColumn() >= tCol && r.getColumn() <= tLastCol &&
      r.getLastRow() >= marker.getRow() + 1;
    const touchesNames =
      r.getColumn() <= CONFIG.TL.NAME_COL && r.getLastColumn() >= CONFIG.TL.NAME_COL &&
      r.getLastRow() > CONFIG.TL.HEADER_ROW;

    if (touchesTable || touchesNames) paintTimeline_(sheet);
  } catch (err) {
    // シンプルトリガー内のエラーは通知せず握りつぶす（編集操作を妨げないため）
  }
}

//============================================================================
// ① 初期セットアップ
//============================================================================

/** 「HUGコピペ」「テンプレート」シートが無ければ作成する（何度実行してもOK） */
function setupWorkbook() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const created = [];
  if (!ss.getSheetByName(CONFIG.SHEET_HUG)) {
    createHugSheet_(ss);
    created.push(CONFIG.SHEET_HUG);
  }
  if (!ss.getSheetByName(CONFIG.SHEET_TEMPLATE)) {
    createTemplateSheet_(ss);
    created.push(CONFIG.SHEET_TEMPLATE);
  }
  const msg = created.length
    ? '「' + created.join('」「') + '」シートを作成しました。テンプレートの指導員名簿は自由に編集してください。'
    : '「' + CONFIG.SHEET_HUG + '」「' + CONFIG.SHEET_TEMPLATE + '」は既に存在します。';
  ss.toast(msg, '送迎表セットアップ', 10);
}

/** HUG貼り付け用シートを作成する */
function createHugSheet_(ss) {
  const sh = ss.insertSheet(CONFIG.SHEET_HUG);
  sh.getRange('A1').setValue('対象日').setFontWeight('bold');
  sh.getRange('B1').setValue(new Date()).setNumberFormat('yyyy/mm/dd')
    .setNote('作成する日別シートの日付です。空欄なら実行した日の日付を使います。');
  sh.getRange('A3:B3').setValues([['氏名', 'お迎え時間']])
    .setBackground(CONFIG.COLOR.HEADER).setFontWeight('bold');
  sh.getRange('A3').setNote(
    'この行の下（4行目以降）にHUGの送迎データを貼り付けてください。\n' +
    '・HUGの表をヘッダー行ごとそのまま貼り付けてもOK（列は自動判別します）\n' +
    '・「氏名」「お迎え時間」の2列だけを貼り付けてもOK\n' +
    '・「欠席」「キャンセル」「お休み」を含む行は自動で除外されます');
  sh.setColumnWidths(1, 8, 130);
  sh.setFrozenRows(3);
  return sh;
}

/** タイムラインの雛形（テンプレート）シートを作成する */
function createTemplateSheet_(ss) {
  const sh = ss.insertSheet(CONFIG.SHEET_TEMPLATE);
  const t = CONFIG.TL;
  const minutes = buildTimeMinutes_();
  const slotCount = minutes.length;
  const lastSlotCol = t.FIRST_COL + slotCount - 1;
  const tableEndCol = lastSlotCol + CONFIG.ADJ.GAP_COLS + CONFIG.ADJ.HEADERS.length;

  // 列数を確保し、余分な行を削除してシートを軽くする
  if (sh.getMaxColumns() < tableEndCol + 2) {
    sh.insertColumnsAfter(sh.getMaxColumns(), tableEndCol + 2 - sh.getMaxColumns());
  }
  if (sh.getMaxRows() > 120) {
    sh.deleteRows(121, sh.getMaxRows() - 120);
  }

  // タイトル・凡例
  sh.getRange(1, 1).setValue('（「② 日別シートを作成」を実行すると日付が入ります）')
    .setFontWeight('bold').setFontSize(12);
  sh.getRange(2, t.FIRST_COL).setValue(
    'グレー＝指導員 在室（フロア） ／ 白抜き＋「送迎」＝送迎中 ／ 「在」＝生徒 在室' +
    '　※右側の調整テーブルを編集すると自動で反映されます')
    .setFontSize(9).setFontColor('#666666');

  // 時間軸ヘッダー（文字列として書き込む。日付値への自動変換を防ぐため先に表示形式を設定）
  const headerRange = sh.getRange(t.HEADER_ROW, t.FIRST_COL, 1, slotCount);
  headerRange.setNumberFormat('@');
  headerRange.setValues([minutes.map(formatMinutes_)]);
  headerRange.setBackground(CONFIG.COLOR.HEADER).setFontWeight('bold')
    .setFontSize(8).setHorizontalAlignment('center');
  sh.getRange(t.HEADER_ROW, t.NAME_COL).setValue('名前')
    .setFontWeight('bold').setBackground(CONFIG.COLOR.HEADER);

  // セクション帯と指導員名簿
  let row = t.HEADER_ROW + 1;
  writeSectionBand_(sh, row, lastSlotCol, CONFIG.SECTION_STAFF);
  row++;
  const staff = CONFIG.DEFAULT_STAFF;
  if (staff.length > 0) {
    sh.getRange(row, t.NAME_COL, staff.length, 1).setValues(staff.map(function (n) { return [n]; }));
    row += staff.length;
  }
  writeSectionBand_(sh, row, lastSlotCol, CONFIG.SECTION_STUDENT);
  // 【生徒】帯の下は空けておく（日別シート作成時にHUGの生徒名がここへ入る）

  // 体裁
  sh.setColumnWidth(t.NAME_COL, 90);
  sh.setColumnWidths(t.FIRST_COL, slotCount, t.SLOT_WIDTH);
  sh.getRange(t.HEADER_ROW + 1, t.FIRST_COL, 100, slotCount)
    .setFontSize(9).setHorizontalAlignment('center').setVerticalAlignment('middle');
  sh.setFrozenRows(t.HEADER_ROW);
  sh.setFrozenColumns(t.NAME_COL);
  return sh;
}

/** セクション帯（【指導員】【生徒】）の行を書く */
function writeSectionBand_(sheet, row, lastSlotCol, label) {
  sheet.getRange(row, 1, 1, lastSlotCol).setBackground(CONFIG.COLOR.BAND);
  sheet.getRange(row, CONFIG.TL.NAME_COL).setValue(label).setFontWeight('bold').setFontSize(9);
}

//============================================================================
// ② 日別シートの作成（HUG取込）
//============================================================================

/**
 * 「HUGコピペ」シートを解析し、「テンプレート」を複製して日別シートを作成する。
 * 生徒名をタイムラインに並べ、右側に調整テーブルを展開して初回描画まで行う。
 */
function createDailySheetFromHug() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const ui = SpreadsheetApp.getUi();

  const hug = ss.getSheetByName(CONFIG.SHEET_HUG);
  const tpl = ss.getSheetByName(CONFIG.SHEET_TEMPLATE);
  if (!hug || !tpl) {
    ui.alert('準備ができていません',
      '先にメニュー「① 初期セットアップ」を実行して、「' + CONFIG.SHEET_HUG +
      '」「' + CONFIG.SHEET_TEMPLATE + '」シートを用意してください。',
      ui.ButtonSet.OK);
    return;
  }

  const parsed = parseHugSheet_(hug);
  if (parsed.students.length === 0) {
    const res = ui.alert('HUGデータが見つかりません',
      '「' + CONFIG.SHEET_HUG + '」シートに生徒データが見つかりませんでした。\n' +
      '生徒なしで日別シートを作成しますか？',
      ui.ButtonSet.YES_NO);
    if (res !== ui.Button.YES) return;
  }

  const tz = ss.getSpreadsheetTimeZone();
  const sheetName = Utilities.formatDate(parsed.date, tz, CONFIG.DAILY_NAME_FORMAT);
  const existing = ss.getSheetByName(sheetName);
  if (existing) {
    const res = ui.alert('シートの作り直し',
      '「' + sheetName + '」は既に存在します。削除して作り直しますか？\n' +
      '（既存シートへの手入力内容は失われます）',
      ui.ButtonSet.YES_NO);
    if (res !== ui.Button.YES) return;
    ss.deleteSheet(existing);
  }

  const sheet = tpl.copyTo(ss).setName(sheetName);
  ss.setActiveSheet(sheet);
  ss.moveActiveSheet(1);

  // タイトル（例: 2026年7月15日（水） 送迎表）
  const wday = ['日', '月', '火', '水', '木', '金', '土'][parsed.date.getDay()];
  sheet.getRange(1, 1).setValue(
    Utilities.formatDate(parsed.date, tz, 'yyyy年M月d日') + '（' + wday + '） 送迎表');

  // タイムラインの構造を確認
  const axis = findTimeAxis_(sheet);
  if (!axis) {
    throw new Error('テンプレートに時間軸（' + CONFIG.TL.START_HOUR + ':00〜' +
      CONFIG.TL.END_HOUR + ':00 のヘッダー行）が見つかりません。');
  }
  const studentLabel = findCellInNameCol_(sheet, CONFIG.SECTION_STUDENT);
  if (!studentLabel) {
    throw new Error('テンプレートのA列に「' + CONFIG.SECTION_STUDENT + '」の行が見つかりません。');
  }

  // 生徒名をタイムライン（【生徒】帯の下）へ書き込む
  if (parsed.students.length > 0) {
    ensureRows_(sheet, studentLabel.getRow() + parsed.students.length);
    sheet.getRange(studentLabel.getRow() + 1, CONFIG.TL.NAME_COL, parsed.students.length, 1)
      .setValues(parsed.students.map(function (s) { return [s.name]; }));
  }

  // 調整テーブルを展開して初回描画
  const staffNames = readStaffNames_(sheet, axis, studentLabel);
  buildAdjustTable_(sheet, axis, parsed.students, staffNames);
  paintTimeline_(sheet);

  ss.toast('「' + sheetName + '」を作成しました。右側の調整テーブルで時間・役割を調整してください。',
    '送迎表', 10);
}

/** 「HUGコピペ」シートを読み取り、対象日と生徒リストを返す */
function parseHugSheet_(sheet) {
  const values = sheet.getDataRange().getValues();
  const students = extractStudentsFromValues_(values);

  // 対象日はB1セル（空欄・解釈不能なら今日）
  let date = null;
  const b1 = (values.length > 0 && values[0].length > 1) ? values[0][1] : null;
  if (b1 instanceof Date) {
    date = new Date(b1.getFullYear(), b1.getMonth(), b1.getDate(), 12);
  } else if (b1 != null && b1 !== '') {
    const m = String(b1).match(/(\d{1,2})[\/月](\d{1,2})/);
    if (m) {
      const now = new Date();
      date = new Date(now.getFullYear(), Number(m[1]) - 1, Number(m[2]), 12);
    }
  }
  if (!date) {
    const now = new Date();
    date = new Date(now.getFullYear(), now.getMonth(), now.getDate(), 12);
  }
  return { date: date, students: students };
}

// --- HUG貼り付けデータの解析（形式のゆれに寛容なパーサ） ---------------------

const HUG_NAME_HEADER = /^(氏名|名前|利用者名?|児童名?|生徒名?|お名前)$/;
const HUG_TIME_HEADER = /^(お?迎え?時間|お?迎え?時刻|お迎え|迎え|開始時間|開始時刻|開始)$/;
const HUG_SKIP_WORD = /(欠席|キャンセル|お休み)/;
const HUG_SKIP_EXACT = /^(休|欠|休み)$/;
const HUG_NG_NAME = /^(氏名|名前|利用者|児童|生徒|お名前|お?迎え|時間|時刻|学校|備考|住所|車両|運転者|運転手|添乗員|送迎|区分|状態|対象日|曜日|コース|便|場所|クラス|担当)/;
const HUG_NG_SUFFIX = /(学校|学園|幼稚園|保育園|支援|クラブ|教室|センター)$/;
const HUG_JP_CHAR = /[぀-ヿ㐀-鿿豈-﫿]/;

/**
 * 貼り付けられた2次元配列から生徒（名前＋お迎え時間）を抽出する。
 * ・「氏名」「お迎え時間」等のヘッダー行があれば列位置を学習し、その列だけを読む
 *   （お迎え時間の列が空欄なら空欄のまま。「お送り時間」等を誤って拾わない）
 * ・ヘッダーが無ければ「日本語の名前らしいセル」「行内で最初の時刻セル」で推定する
 * ・ヘッダーを学習したのに1人も見つからない場合は、推定モードでもう一度読み直す
 * 返り値: [{name, start(分), timeText}, ...]
 */
function extractStudentsFromValues_(values) {
  let students = extractStudentsPass_(values, false);
  if (students.length === 0) students = extractStudentsPass_(values, true);
  return students;
}

/** 抽出の1パス。forceGuess=true ならヘッダーで学習した列を使わず行内推定だけで読む */
function extractStudentsPass_(values, forceGuess) {
  const students = [];
  const idx = {};
  let nameCol = -1;
  let timeCol = -1;

  for (let r = 1; r < values.length; r++) { // 1行目（対象日の行）は飛ばす
    const row = values[r];

    // ヘッダー行なら列位置を覚えて次の行へ
    let isHeader = false;
    for (let c = 0; c < row.length; c++) {
      const s = String(row[c] == null ? '' : row[c]).trim();
      if (HUG_NAME_HEADER.test(s)) { nameCol = c; isHeader = true; }
      if (HUG_TIME_HEADER.test(s)) { timeCol = c; }
    }
    if (isHeader) continue;

    // 欠席・キャンセル行はスキップ
    let skip = false;
    for (let c = 0; c < row.length; c++) {
      const s = String(row[c] == null ? '' : row[c]).trim();
      if (s && (HUG_SKIP_WORD.test(s) || HUG_SKIP_EXACT.test(s))) { skip = true; break; }
    }
    if (skip) continue;

    // 名前（学習済みならその列だけを信じる。未学習なら行内から推定）
    let name = '';
    if (!forceGuess && nameCol >= 0) {
      const cand = nameCol < row.length ? String(row[nameCol] == null ? '' : row[nameCol]).trim() : '';
      if (isNameLike_(cand)) name = cand;
    } else {
      for (let c = 0; c < row.length; c++) {
        const cand = String(row[c] == null ? '' : row[c]).trim();
        if (isNameLike_(cand)) { name = cand; break; }
      }
    }
    if (!name) continue;

    // お迎え時間（学習済みならその列だけ。未学習なら行内で最初の時刻）
    let time = null;
    if (!forceGuess && timeCol >= 0) {
      if (timeCol < row.length) time = parseTimeValue_(row[timeCol]);
    } else {
      for (let c = 0; c < row.length; c++) {
        const t = parseTimeValue_(row[c]);
        if (t != null) { time = t; break; }
      }
    }

    // 同じ名前は1件にまとめる（時間が空なら後の行で補完）
    const norm = normalizeName_(name);
    if (idx[norm] !== undefined) {
      const prev = students[idx[norm]];
      if (prev.start == null && time != null) {
        prev.start = time;
        prev.timeText = formatMinutes_(time);
      }
      continue;
    }
    idx[norm] = students.length;
    students.push({ name: name, start: time, timeText: time != null ? formatMinutes_(time) : '' });
  }
  return students;
}

/** セルの文字列が「人の名前らしい」かどうかを判定する */
function isNameLike_(s) {
  if (!s) return false;
  const compact = normalizeName_(s);
  if (compact.length < 2 || compact.length > 12) return false;
  if (!HUG_JP_CHAR.test(compact)) return false;
  if (HUG_NG_NAME.test(compact)) return false;
  if (HUG_NG_SUFFIX.test(compact)) return false;
  if (isSectionLabel_(compact)) return false;
  if (parseTimeValue_(compact) != null) return false;
  return true;
}

//============================================================================
// 調整テーブルの展開
//============================================================================

/**
 * タイムラインの右側に調整テーブル（対象者名/区分/開始/終了/役割）を展開する。
 * 生徒はHUGのお迎え時間入り・役割「在室」で、指導員は時間空欄で並べる。
 */
function buildAdjustTable_(sheet, axis, students, staffNames) {
  const a = CONFIG.ADJ;
  const col = axis.firstCol + axis.slotCount + a.GAP_COLS;
  const markerRow = Math.max(1, axis.headerRow - 1);
  const headerRow = markerRow + 1;
  const firstDataRow = headerRow + 1;

  sheet.getRange(markerRow, col).setValue(a.MARKER).setFontWeight('bold').setNote(
    'この表を編集すると左のタイムラインが自動で塗り直されます。\n' +
    '・時間は「11:40」のように入力してください\n' +
    '・同じ指導員が複数回送迎に行く場合は、下の空行に同じ名前でもう1行追加してください\n' +
    '・行が足りなければ、表のすぐ下に書き足せばそのまま反映されます');

  const rows = [];
  students.forEach(function (s) {
    rows.push([s.name, CONFIG.KUBUN_STUDENT, s.timeText || '', '', CONFIG.ROLE_ZAI]);
  });
  staffNames.forEach(function (n) {
    rows.push([n, CONFIG.KUBUN_STAFF, '', '', '']);
  });
  for (let i = 0; i < a.SPARE_ROWS; i++) rows.push(['', '', '', '', '']);

  ensureRows_(sheet, firstDataRow + rows.length - 1);
  sheet.getRange(headerRow, col, 1, a.HEADERS.length)
    .setValues([a.HEADERS]).setFontWeight('bold')
    .setBackground(CONFIG.COLOR.HEADER).setFontSize(9);

  // 時間列は「11:40」等の文字列のまま保持したいので、先に表示形式をテキストにする
  sheet.getRange(firstDataRow, col + 2, rows.length, 2).setNumberFormat('@');
  sheet.getRange(firstDataRow, col, rows.length, a.HEADERS.length)
    .setValues(rows).setFontSize(9);
  sheet.getRange(headerRow, col, rows.length + 1, a.HEADERS.length)
    .setBorder(true, true, true, true, true, true, CONFIG.COLOR.BORDER, SpreadsheetApp.BorderStyle.SOLID);

  // 区分・役割はドロップダウンで入力できるようにする
  const vKubun = SpreadsheetApp.newDataValidation()
    .requireValueInList([CONFIG.KUBUN_STUDENT, CONFIG.KUBUN_STAFF], true)
    .setAllowInvalid(true).build();
  const vRole = SpreadsheetApp.newDataValidation()
    .requireValueInList([CONFIG.ROLE_ZAI, CONFIG.ROLE_DRIVER, CONFIG.ROLE_ESCORT], true)
    .setAllowInvalid(true).build();
  sheet.getRange(firstDataRow, col + 1, rows.length, 1).setDataValidation(vKubun);
  sheet.getRange(firstDataRow, col + 4, rows.length, 1).setDataValidation(vRole);

  sheet.setColumnWidth(col, 110);
  sheet.setColumnWidth(col + 1, 60);
  sheet.setColumnWidths(col + 2, 2, 130);
  sheet.setColumnWidth(col + 4, 80);
}

/** テンプレート由来の指導員名（【指導員】帯〜【生徒】帯の間のA列）を読む */
function readStaffNames_(sheet, axis, studentLabel) {
  const first = axis.headerRow + 1;
  const last = studentLabel.getRow() - 1;
  if (last < first) return [];
  return sheet.getRange(first, CONFIG.TL.NAME_COL, last - first + 1, 1).getValues()
    .map(function (r) { return String(r[0] == null ? '' : r[0]).trim(); })
    .filter(function (v) { return v && !isSectionLabel_(v); });
}

//============================================================================
// ④ 週間表の作成（出席＋カリキュラム/タブレット交互）
//============================================================================

/**
 * 対象週（月曜〜）の各「日別シート」から出席（＝その日の生徒）を集約し、
 * 行＝生徒 / 列＝曜日 の週間表シートを作成する。
 * カリキュラムとタブレットは曜日ごとに施設全体で交互（CONFIG.WEEKLY で調整）。
 */
function createWeeklySheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const ui = SpreadsheetApp.getUi();
  const tz = ss.getSpreadsheetTimeZone();

  // 対象週の月曜日を尋ねる（空欄なら今週の月曜）
  const defaultMonday = getMondayOfWeek_(new Date());
  const res = ui.prompt('週間表を作成',
    '対象週の「月曜日」の日付を入力してください（例: ' +
      Utilities.formatDate(defaultMonday, tz, 'yyyy/MM/dd') + '）。\n' +
      '空欄なら今週（' + Utilities.formatDate(defaultMonday, tz, 'M月d日') + '〜）で作成します。',
    ui.ButtonSet.OK_CANCEL);
  if (res.getSelectedButton() !== ui.Button.OK) return;

  let monday = defaultMonday;
  const input = res.getResponseText().trim();
  if (input) {
    const parsed = parseDateInput_(input);
    if (!parsed) {
      ui.alert('日付を読み取れません',
        '「2026/07/20」や「7/20」のような形式で入力してください。', ui.ButtonSet.OK);
      return;
    }
    monday = getMondayOfWeek_(parsed);
  }

  // 曜日ぶんの日付を作り、各日の日別シートから生徒（＝出席）を集約する
  const weekDates = [];
  for (let i = 0; i < CONFIG.WEEKLY.DAYS; i++) {
    weekDates.push(new Date(monday.getFullYear(), monday.getMonth(), monday.getDate() + i, 12));
  }

  const presenceByDay = [];  // 各曜日の { 正規化名: true } 出席マップ
  const orderedNames = [];   // 表示順の生徒名（初出順）
  const seen = {};
  let foundAnyDay = false;
  weekDates.forEach(function (d) {
    const dailyName = Utilities.formatDate(d, tz, CONFIG.DAILY_NAME_FORMAT);
    const daySheet = ss.getSheetByName(dailyName);
    const map = {};
    if (daySheet) {
      foundAnyDay = true;
      readStudentNames_(daySheet).forEach(function (nm) {
        const norm = normalizeName_(nm);
        if (!norm) return;
        map[norm] = true;
        if (!seen[norm]) { seen[norm] = true; orderedNames.push(nm); }
      });
    }
    presenceByDay.push(map);
  });

  if (!foundAnyDay) {
    const proceed = ui.alert('日別シートが見つかりません',
      'この週（' + Utilities.formatDate(monday, tz, 'M月d日') + '〜）の日別シートが\n' +
      '1つも見つかりませんでした。空の週間表を作成しますか？（あとで手入力できます）',
      ui.ButtonSet.YES_NO);
    if (proceed !== ui.Button.YES) return;
  }

  // シート作成（既存があれば作り直し確認）
  const sheetName = CONFIG.WEEKLY.SHEET_PREFIX + ' ' +
    Utilities.formatDate(monday, tz, 'M月d日') + '〜';
  const existing = ss.getSheetByName(sheetName);
  if (existing) {
    const r = ui.alert('シートの作り直し',
      '「' + sheetName + '」は既に存在します。削除して作り直しますか？\n' +
      '（既存シートへの手入力内容は失われます）',
      ui.ButtonSet.YES_NO);
    if (r !== ui.Button.YES) return;
    ss.deleteSheet(existing);
  }
  const sheet = ss.insertSheet(sheetName);
  ss.setActiveSheet(sheet);
  ss.moveActiveSheet(1);

  writeWeeklyGrid_(sheet, weekDates, orderedNames, presenceByDay, tz);

  ss.toast('「' + sheetName + '」を作成しました。' +
    (foundAnyDay ? '' : '（対象週の日別シートが無いため空です）'), '週間表', 8);
}

/**
 * 日別シートから生徒名（＝その日の出席者）を読む。
 * 調整テーブルの区分「生徒」を優先し、無ければ【生徒】帯の下のA列で代替する。
 */
function readStudentNames_(sheet) {
  const marker = findAdjustMarker_(sheet);
  if (marker) {
    const names = readAdjustEntries_(sheet, marker)
      .filter(function (en) { return en.kubun === CONFIG.KUBUN_STUDENT; })
      .map(function (en) { return en.name; });
    if (names.length > 0) return names;
  }
  // フォールバック: 【生徒】帯の下（A列）を読む
  const studentLabel = findCellInNameCol_(sheet, CONFIG.SECTION_STUDENT);
  if (!studentLabel) return [];
  const first = studentLabel.getRow() + 1;
  const last = sheet.getLastRow();
  if (last < first) return [];
  return sheet.getRange(first, CONFIG.TL.NAME_COL, last - first + 1, 1).getValues()
    .map(function (r) { return String(r[0] == null ? '' : r[0]).trim(); })
    .filter(function (v) { return v && !isSectionLabel_(v); });
}

/** 週間表シートに、ヘッダー・活動帯・生徒×曜日の出席グリッドを描画する */
function writeWeeklyGrid_(sheet, weekDates, orderedNames, presenceByDay, tz) {
  const w = CONFIG.WEEKLY;
  const days = weekDates.length;
  const WDAY = ['日', '月', '火', '水', '木', '金', '土'];
  const nameCol = 1;
  const firstDayCol = 2;

  const titleRow = 1;
  const headerRow = 2;
  const activityRow = 3;
  const firstDataRow = 4;

  // タイトル
  sheet.getRange(titleRow, nameCol).setValue(
    Utilities.formatDate(weekDates[0], tz, 'yyyy年M月d日') + '週　週間予定表（' +
    w.ACTIVITIES.join('／') + '）')
    .setFontWeight('bold').setFontSize(13);

  // 曜日＋日付ヘッダー
  sheet.getRange(headerRow, nameCol).setValue('名前')
    .setFontWeight('bold').setBackground(CONFIG.COLOR.HEADER)
    .setHorizontalAlignment('center');
  const headerVals = weekDates.map(function (d) {
    return WDAY[d.getDay()] + '\n' + Utilities.formatDate(d, tz, 'M/d');
  });
  sheet.getRange(headerRow, firstDayCol, 1, days).setValues([headerVals])
    .setFontWeight('bold').setBackground(CONFIG.COLOR.HEADER)
    .setHorizontalAlignment('center').setWrap(true);

  // 活動帯（曜日ごとにカリキュラム/タブレットを交互）
  sheet.getRange(activityRow, nameCol).setValue('活動')
    .setFontWeight('bold').setBackground(CONFIG.COLOR.BAND)
    .setHorizontalAlignment('center');
  const actVals = [];
  const actColors = [];
  for (let i = 0; i < days; i++) {
    const ai = (w.START_ACTIVITY_INDEX + i) % w.ACTIVITIES.length;
    actVals.push(w.ACTIVITIES[ai]);
    actColors.push(w.ACTIVITY_COLORS[ai % w.ACTIVITY_COLORS.length]);
  }
  sheet.getRange(activityRow, firstDayCol, 1, days)
    .setValues([actVals]).setBackgrounds([actColors])
    .setFontWeight('bold').setHorizontalAlignment('center').setWrap(true);

  // 生徒ごとの出席グリッド
  if (orderedNames.length > 0) {
    ensureRows_(sheet, firstDataRow + orderedNames.length - 1);
    sheet.getRange(firstDataRow, nameCol, orderedNames.length, 1)
      .setValues(orderedNames.map(function (nm) { return [nm]; }));

    const gridVals = orderedNames.map(function (nm) {
      const norm = normalizeName_(nm);
      const row = [];
      for (let c = 0; c < days; c++) row.push(presenceByDay[c][norm] ? w.TEXT_PRESENT : '');
      return row;
    });
    sheet.getRange(firstDataRow, firstDayCol, orderedNames.length, days)
      .setValues(gridVals).setHorizontalAlignment('center');
  }

  // 罫線・体裁
  const lastRow = orderedNames.length > 0 ? firstDataRow + orderedNames.length - 1 : activityRow;
  sheet.getRange(headerRow, nameCol, lastRow - headerRow + 1, days + 1)
    .setBorder(true, true, true, true, true, true, CONFIG.COLOR.BORDER, SpreadsheetApp.BorderStyle.SOLID);
  sheet.setColumnWidth(nameCol, 110);
  sheet.setColumnWidths(firstDayCol, days, 72);
  sheet.setFrozenRows(activityRow);
  sheet.setFrozenColumns(nameCol);
}

/** その日付を含む週の月曜日（正午）を返す */
function getMondayOfWeek_(date) {
  const d = new Date(date.getFullYear(), date.getMonth(), date.getDate(), 12);
  const dow = d.getDay();                 // 0=日, 1=月, ... 6=土
  const diff = (dow === 0) ? -6 : (1 - dow); // 直近の月曜へ寄せる
  d.setDate(d.getDate() + diff);
  return d;
}

/** 「2026/07/20」「7/20」等の入力を Date にする（読めなければ null） */
function parseDateInput_(s) {
  if (!s) return null;
  const t = String(s).trim()
    .replace(/[０-９]/g, function (ch) { return String.fromCharCode(ch.charCodeAt(0) - 0xFEE0); });
  let m = t.match(/^(\d{4})[\/\-年.](\d{1,2})[\/\-月.](\d{1,2})/);
  if (m) return new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]), 12);
  m = t.match(/^(\d{1,2})[\/\-月.](\d{1,2})/);
  if (m) {
    const now = new Date();
    return new Date(now.getFullYear(), Number(m[1]) - 1, Number(m[2]), 12);
  }
  return null;
}

//============================================================================
// ③ タイムラインの描画
//============================================================================

/** メニュー・図形ボタン用：アクティブシートのタイムラインを塗り直す */
function redrawTimelineForActiveSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getActiveSheet();
  if (paintTimeline_(sheet)) {
    ss.toast('タイムラインを更新しました。', '送迎表', 5);
  } else {
    const ui = SpreadsheetApp.getUi();
    ui.alert('このシートは日別シートではないようです',
      '時間軸ヘッダーと「' + CONFIG.ADJ.MARKER + '」が見つかりませんでした。\n' +
      '「② 日別シートを作成」で作ったシート上で実行してください。',
      ui.ButtonSet.OK);
  }
}

/**
 * 調整テーブルの内容を読み取り、タイムライン全体を塗り直す。
 * 日別シートでなければ false を返す。
 */
function paintTimeline_(sheet) {
  const axis = findTimeAxis_(sheet);
  if (!axis) return false;
  const marker = findAdjustMarker_(sheet);
  if (!marker) return false;

  const entries = readAdjustEntries_(sheet, marker);

  // A列の名前リストを読む
  const firstDataRow = axis.headerRow + 1;
  const maxRow = Math.max(sheet.getLastRow(), firstDataRow);
  const aVals = sheet.getRange(firstDataRow, CONFIG.TL.NAME_COL, maxRow - firstDataRow + 1, 1)
    .getValues().map(function (r) { return String(r[0] == null ? '' : r[0]).trim(); });
  let lastIdx = -1; // 最後に名前（またはセクション帯）が入っている位置
  for (let i = 0; i < aVals.length; i++) if (aVals[i] !== '') lastIdx = i;
  let rowVals = aVals.slice(0, lastIdx + 1);

  // 調整テーブルにあるがA列に無い名前は、タイムライン最下部へ自動追加
  const knownNorms = {};
  rowVals.forEach(function (v) {
    const n = normalizeName_(v);
    if (n && !isSectionLabel_(v)) knownNorms[n] = true;
  });
  const toAppend = [];
  const queued = {};
  entries.forEach(function (en) {
    if (en.name && !knownNorms[en.norm] && !queued[en.norm]) {
      queued[en.norm] = true;
      toAppend.push(en.name);
    }
  });
  if (toAppend.length > 0) {
    ensureRows_(sheet, firstDataRow + rowVals.length + toAppend.length - 1);
    sheet.getRange(firstDataRow + rowVals.length, CONFIG.TL.NAME_COL, toAppend.length, 1)
      .setValues(toAppend.map(function (n) { return [n]; }));
    rowVals = rowVals.concat(toAppend);
  }
  if (rowVals.length === 0) return true; // 名前が1つも無ければ塗るものが無い

  // 背景色・テキストの2次元配列を組み立てて一括書き込み
  const rowInfos = rowVals.map(function (v) {
    return { norm: normalizeName_(v), band: isSectionLabel_(v) };
  });
  const grid = buildTimelineArrays_(rowInfos, axis.times, entries);
  const region = sheet.getRange(firstDataRow, axis.firstCol, rowInfos.length, axis.slotCount);
  region.setBackgrounds(grid.bg);
  region.setValues(grid.txt);

  // 罫線（名前列〜最終時間列）
  const lastSlotCol = axis.firstCol + axis.slotCount - 1;
  sheet.getRange(firstDataRow, CONFIG.TL.NAME_COL, rowInfos.length, lastSlotCol - CONFIG.TL.NAME_COL + 1)
    .setBorder(true, true, true, true, true, true, CONFIG.COLOR.BORDER, SpreadsheetApp.BorderStyle.SOLID);
  return true;
}

/**
 * タイムラインの背景色・テキスト配列を組み立てる（純粋ロジック）。
 * @param {Array<{norm:string, band:boolean}>} rowInfos タイムライン各行の情報
 * @param {Array<number>} times 各時間列の開始時刻（分）
 * @param {Array<Object>} entries 調整テーブルの行
 * @return {{bg: Array<Array<?string>>, txt: Array<Array<string>>}}
 */
function buildTimelineArrays_(rowInfos, times, entries) {
  const n = rowInfos.length;
  const m = times.length;
  const slotMin = CONFIG.TL.SLOT_MIN;
  const bg = [];
  const txt = [];
  for (let i = 0; i < n; i++) {
    const base = rowInfos[i].band ? CONFIG.COLOR.BAND : null;
    const bgRow = [];
    const txtRow = [];
    for (let j = 0; j < m; j++) { bgRow.push(base); txtRow.push(''); }
    bg.push(bgRow);
    txt.push(txtRow);
  }

  const rowIndexByName = {};
  rowInfos.forEach(function (r, i) {
    if (r.norm && !r.band && rowIndexByName[r.norm] === undefined) rowIndexByName[r.norm] = i;
  });

  // 運転手・添乗員の行が1つでもある人は、まず行全体を薄グレー（＝フロア在室）
  entries.forEach(function (en) {
    if (en.role === CONFIG.ROLE_DRIVER || en.role === CONFIG.ROLE_ESCORT) {
      const ri = rowIndexByName[en.norm];
      if (ri !== undefined) {
        for (let j = 0; j < m; j++) bg[ri][j] = CONFIG.COLOR.GRAY;
      }
    }
  });

  // 各行の時間帯を塗る
  entries.forEach(function (en) {
    const ri = rowIndexByName[en.norm];
    if (ri === undefined) return;
    const isSogei = en.role === CONFIG.ROLE_DRIVER || en.role === CONFIG.ROLE_ESCORT;
    // 役割が空欄でも区分が「生徒」なら在室として扱う
    const isZai = en.role === CONFIG.ROLE_ZAI || (!en.role && en.kubun === CONFIG.KUBUN_STUDENT);
    if (!isSogei && !isZai) return;

    let s = en.start;
    let e = en.end;
    if (s == null && e == null) return;
    if (isSogei) {
      // 送迎は開始・終了のどちらかだけでも、その枠1コマを白抜きにして見えるようにする
      if (s == null) s = e;
      if (e == null || e <= s) e = s + slotMin;
    } else {
      // 在室は開始が無ければ先頭から、終了が無ければ最後まで
      if (s == null) s = times[0];
      if (e == null) e = times[m - 1] + slotMin;
      if (e <= s) e = s + slotMin;
    }

    // 各コマ（[t, t+10分)）が [s, e) と重なるかで判定
    // → 開始は10分切り捨て・終了は10分切り上げ相当になる
    for (let j = 0; j < m; j++) {
      const t = times[j];
      if (t < e && t + slotMin > s) {
        if (isSogei) {
          bg[ri][j] = CONFIG.COLOR.WHITE;
          txt[ri][j] = CONFIG.TEXT_SOGEI;
        } else {
          txt[ri][j] = CONFIG.TEXT_ZAI;
        }
      }
    }
  });

  return { bg: bg, txt: txt };
}

/** 調整テーブルの行を読み取って解析する */
function readAdjustEntries_(sheet, marker) {
  const col = marker.getColumn();
  const firstDataRow = marker.getRow() + 2; // マーカー行→ヘッダー行→データ行
  const lastRow = sheet.getLastRow();
  if (lastRow < firstDataRow) return [];
  const vals = sheet.getRange(firstDataRow, col, lastRow - firstDataRow + 1, CONFIG.ADJ.HEADERS.length)
    .getValues();
  const entries = [];
  vals.forEach(function (r) {
    const name = String(r[0] == null ? '' : r[0]).trim();
    if (!name) return;
    entries.push({
      name: name,
      norm: normalizeName_(name),
      kubun: String(r[1] == null ? '' : r[1]).trim(),
      start: parseTimeValue_(r[2]),
      end: parseTimeValue_(r[3]),
      role: String(r[4] == null ? '' : r[4]).trim(),
    });
  });
  return entries;
}

//============================================================================
// 位置検出・共通ユーティリティ
//============================================================================

/**
 * シート上部から時間軸ヘッダー行を探す。
 * 「時刻として読めるセルが6個以上、昇順で連続している行」を時間軸とみなす。
 * @return {?{headerRow:number, firstCol:number, times:Array<number>, slotCount:number}}
 */
function findTimeAxis_(sheet) {
  const scanRows = Math.min(10, sheet.getLastRow());
  const width = sheet.getLastColumn();
  if (scanRows < 1 || width < 2) return null;
  const vals = sheet.getRange(1, 1, scanRows, width).getValues();

  for (let r = 0; r < scanRows; r++) {
    let runStart = -1;
    let runTimes = [];
    let best = null;
    for (let c = 0; c <= width; c++) { // c === width は番兵（走査の締め）
      const t = c < width ? parseTimeValue_(vals[r][c]) : null;
      const continues = t != null && (runTimes.length === 0 || t > runTimes[runTimes.length - 1]);
      if (continues) {
        if (runStart < 0) runStart = c;
        runTimes.push(t);
      } else {
        if (runTimes.length >= 6 && (!best || runTimes.length > best.times.length)) {
          best = { firstCol: runStart + 1, times: runTimes.slice() };
        }
        runStart = -1;
        runTimes = [];
        if (t != null) { runStart = c; runTimes = [t]; } // このセルから新しい連続が始まる
      }
    }
    if (best) {
      return { headerRow: r + 1, firstCol: best.firstCol, times: best.times, slotCount: best.times.length };
    }
  }
  return null;
}

/** 調整テーブルの目印セル（■調整テーブル）を探す */
function findAdjustMarker_(sheet) {
  return sheet.createTextFinder(CONFIG.ADJ.MARKER).matchEntireCell(true).findNext();
}

/** A列（名前列）から指定の値のセルを探す */
function findCellInNameCol_(sheet, text) {
  const lastRow = Math.max(sheet.getLastRow(), 1);
  return sheet.getRange(1, CONFIG.TL.NAME_COL, lastRow, 1)
    .createTextFinder(text).matchEntireCell(true).findNext();
}

/**
 * 時刻らしい値を「0:00からの分数」に変換する。読めなければ null。
 * 対応: "11:40" / "１１：４０" / "9時40分" / Dateオブジェクト / シリアル値(0〜1)
 */
function parseTimeValue_(v) {
  if (v == null || v === '') return null;
  if (v instanceof Date) return v.getHours() * 60 + v.getMinutes();
  if (typeof v === 'number') {
    if (v > 0 && v < 1) return Math.round(v * 24 * 60) % (24 * 60);
    return null;
  }
  let s = String(v).trim();
  if (!s) return null;
  s = s.replace(/[０-９]/g, function (ch) { return String.fromCharCode(ch.charCodeAt(0) - 0xFEE0); })
    .replace(/：/g, ':')
    .replace(/時/g, ':')
    .replace(/分/g, '')
    .replace(/[　\s]/g, '');
  const m = s.match(/^(\d{1,2}):(\d{1,2})/);
  if (!m) return null;
  const h = Number(m[1]);
  const mi = Number(m[2]);
  if (h > 23 || mi > 59) return null;
  return h * 60 + mi;
}

/** 分数を "H:mm" 形式の文字列にする */
function formatMinutes_(minutes) {
  const h = Math.floor(minutes / 60);
  const m = minutes % 60;
  return h + ':' + (m < 10 ? '0' : '') + m;
}

/** 名前を比較用に正規化する（前後・途中の空白を除去） */
function normalizeName_(v) {
  if (v == null) return '';
  return String(v).replace(/[　\s]/g, '');
}

/** 【指導員】【生徒】のようなセクション帯ラベルか */
function isSectionLabel_(v) {
  return /^【.+】$/.test(String(v == null ? '' : v).trim());
}

/** 指定行まで書き込めるよう、足りなければシートに行を追加する */
function ensureRows_(sheet, neededRow) {
  const max = sheet.getMaxRows();
  if (neededRow > max) sheet.insertRowsAfter(max, neededRow - max);
}

/** タイムラインの各コマの開始時刻（分）一覧を作る */
function buildTimeMinutes_() {
  const t = CONFIG.TL;
  const arr = [];
  for (let m = t.START_HOUR * 60; m <= t.END_HOUR * 60; m += t.SLOT_MIN) arr.push(m);
  return arr;
}
