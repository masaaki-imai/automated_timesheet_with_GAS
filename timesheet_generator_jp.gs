/**
 * 勤務表 自動生成スクリプト（Google スプレッドシート用）
 *
 * 「年月」セル（例: 2026年5月）を変更すると、自動で下の表を再生成します。
 *   - シート（タブ）名を YYYYMM 形式に変更（例: 202606）
 *   - 日付・曜日を自動入力
 *   - 土日・祝日は「〇」を立て、時刻は空欄（休日扱い）
 *   - 平日は 始業9:00 / 終業18:00 / 休憩1:00 を初期値で入力（Sample）
 *   - 当日実働(H)・累計(I) の数式を自動セット
 *
 * 【トリガー設定が必須】祝日カレンダーを使うため、インストール型トリガーが必要です。
 *   Apps Scriptエディタ → 時計アイコン（トリガー）→ トリガーを追加
 *     - 実行する関数        : onEditYearMonth
 *     - 実行するデプロイ    : Head
 *     - イベントのソース    : スプレッドシートから
 *     - イベントの種類      : 編集時
 *   → 保存 → 権限を承認（カレンダー / スプレッドシート）
 */

// ===== 設定（自分の表に合わせて変更） =====
const YEAR_MONTH_CELL = 'E5';   // 「2026年5月」が入っているセル
const FIRST_ROW = 9;            // 「1日」の行（=この表では9行目）
const MAX_DAYS = 31;            // 1〜31日ぶんの行（9〜39行目）

const COL = {        // 列番号（A=1, B=2, …）
  day: 2,      // B 日
  dow: 3,      // C 曜日
  holiday: 4,  // D 休日（〇）
  start: 5,    // E 始業時刻
  end: 6,      // F 終業時刻
  brk: 7,      // G 休憩時間
  work: 8,     // H 実働時間(当日)
  cum: 9,      // I 実働時間(累計)
  comment: 10  // J コメント
};

// 勤務ルール（時, 分）
const START_H = 9,  START_M = 0;    // 始業 9:00
const END_H = 18,   END_M = 0;      // 終業 18:00（全平日共通）
const BREAK_H = 1,  BREAK_M = 0;    // 休憩 1:00

// 日本の祝日カレンダー（言語設定によりIDが en / ja どちらかになるため両方試す）
const HOLIDAY_CAL_IDS = [
  'en.japanese#holiday@group.v.calendar.google.com',
  'ja.japanese#holiday@group.v.calendar.google.com'
];

// コメント列の扱い
const CLEAR_COMMENTS = true;        // 再生成時にコメントを一旦クリアするか
const WRITE_HOLIDAY_NAMES = true;   // 祝日名をコメント欄に書き込むか

// シート（タブ）名の自動変更
const RENAME_SHEET = true;          // タブ名を年月に合わせて変えるか
// ==========================================


/**
 * 「年月」セルを編集したら自動で再生成。
 * ※ インストール型トリガー（編集時）に登録して使う。関数名を onEdit にしないこと。
 */
function onEditYearMonth(e) {
  if (!e || !e.range) return;
  if (e.range.getA1Notation() !== YEAR_MONTH_CELL) return;

  const sheet = e.range.getSheet();
  const ym = parseYearMonth(e.range.getValue());
  if (!ym) return;  // 年月の形式でなければ何もしない

  buildMonth(sheet, ym.year, ym.month);
}


/** 「2026年5月」→ {year, month} に変換 */
function parseYearMonth(v) {
  if (v instanceof Date) return { year: v.getFullYear(), month: v.getMonth() + 1 };
  const m = String(v).match(/(\d{4})\D+(\d{1,2})/);
  return m ? { year: +m[1], month: +m[2] } : null;
}

/** h時m分 → 「1日のうちの割合」（時刻セル用の数値） */
function frac(h, m) { return (h * 60 + m) / 1440; }

/** 祝日カレンダーを取得（en / ja どちらのIDでも拾えるようにする） */
function getHolidayCalendar() {
  for (const id of HOLIDAY_CAL_IDS) {
    const cal = CalendarApp.getCalendarById(id);
    if (cal) return cal;
  }
  return null;
}

/** 当月の祝日を {日番号: 祝日名} で取得 */
function getHolidays(year, month) {
  const map = {};
  try {
    const cal = getHolidayCalendar();
    if (!cal) {
      console.error('祝日カレンダーが見つかりませんでした（IDを確認）');
      SpreadsheetApp.getActiveSpreadsheet().toast(
        '祝日カレンダーが見つかりません。土日のみ反映します。', '注意', 5
      );
      return map;
    }
    const from = new Date(year, month - 1, 1); // 当月1日
    const to = new Date(year, month, 1);       // 翌月1日（この日未満まで探す）
    cal.getEvents(from, to).forEach(function (ev) {
      const d = ev.getAllDayStartDate();        // 祝日は終日イベント
      if (d.getFullYear() === year && d.getMonth() === month - 1) {
        map[d.getDate()] = ev.getTitle();
      }
    });
  } catch (err) {
    // 祝日が取れなくても処理は止めず、画面に通知だけ出す
    console.error('祝日カレンダーの取得に失敗: ' + err.message);
    SpreadsheetApp.getActiveSpreadsheet().toast(
      '祝日カレンダーを取得できませんでした。土日のみ反映します。', '注意', 5
    );
  }
  return map;
}

/** シート（タブ）名を YYYYMM 形式に変更（例: 202606） */
function renameSheet(sheet, year, month) {
  const newName = year + ('0' + month).slice(-2); // 月を2桁ゼロ埋め
  if (sheet.getName() === newName) return;         // 既に同名なら何もしない

  const ss = sheet.getParent();
  // 同名タブが既にあると改名でエラーになるので、その場合は通知して中止
  if (ss.getSheetByName(newName)) {
    ss.toast('「' + newName + '」というタブが既にあるため、名前は変更しませんでした。', '注意', 5);
    return;
  }
  sheet.setName(newName);
}

/** 本体：当月の表を生成 */
function buildMonth(sheet, year, month) {
  if (RENAME_SHEET) renameSheet(sheet, year, month);

  const daysInMonth = new Date(year, month, 0).getDate(); // 当月の日数
  const DOW = ['日', '月', '火', '水', '木', '金', '土'];
  const holidays = getHolidays(year, month);

  for (let day = 1; day <= MAX_DAYS; day++) {
    const r = FIRST_ROW + (day - 1); // day日目の行 = 先頭行 +（日数-1）

    // 当月に存在しない日（例：30日の月の31日）→ 行をまるごとクリア
    if (day > daysInMonth) {
      sheet.getRange(r, COL.day, 1, COL.comment - COL.day + 1).clearContent();
      continue;
    }

    const date = new Date(year, month - 1, day);
    const dow = date.getDay();                 // 0=日, 6=土
    const isWeekend = (dow === 0 || dow === 6);
    const holidayName = holidays[day] || '';
    const isOff = isWeekend || !!holidayName;   // 休日かどうか

    sheet.getRange(r, COL.day).setValue(day);
    sheet.getRange(r, COL.dow).setValue(DOW[dow]);

    if (isOff) {
      sheet.getRange(r, COL.holiday).setValue('〇');
      sheet.getRange(r, COL.start, 1, 3).clearContent(); // E,F,G を空欄に
    } else {
      sheet.getRange(r, COL.holiday).clearContent();
      sheet.getRange(r, COL.start).setValue(frac(START_H, START_M));
      sheet.getRange(r, COL.end).setValue(frac(END_H, END_M));
      sheet.getRange(r, COL.brk).setValue(frac(BREAK_H, BREAK_M));
    }

    // 当日実働(H) = 終業 − 始業 − 休憩（始業が空なら0）
    sheet.getRange(r, COL.work).setFormula(
      '=IF(' + cell(COL.start, r) + '="",0,' +
      cell(COL.end, r) + '-' + cell(COL.start, r) + '-' + cell(COL.brk, r) + ')'
    );

    // 累計(I)
    sheet.getRange(r, COL.cum).setFormula(
      day === 1
        ? '=' + cell(COL.work, r)
        : '=' + cell(COL.cum, r - 1) + '+' + cell(COL.work, r)
    );

    // コメント
    if (CLEAR_COMMENTS) sheet.getRange(r, COL.comment).clearContent();
    if (WRITE_HOLIDAY_NAMES && holidayName) {
      sheet.getRange(r, COL.comment).setValue(holidayName);
    }
  }
}

/** 列番号・行番号 → "E9" のA1表記 */
function cell(col, row) { return columnToLetter(col) + row; }

/** 列番号 → アルファベット（1→A, 5→E, 10→J）。26列以内ならこれで十分 */
function columnToLetter(col) {
  return 'ABCDEFGHIJKLMNOPQRSTUVWXYZ'[col - 1];
}