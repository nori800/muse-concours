/**
 * ScoringSheets.js
 * タイムテーブルから参加者データを取得・グルーピングするユーティリティ関数
 *
 * 依存:
 *   - Config.js: CONFIG.SHEET_NAMES.TIMETABLE
 *   - Timetable.js: TT_ 定数
 *
 * 利用元:
 *   - ScoringTable.js: getParticipantsFromTimetable_(), groupParticipantsFromTimetable_()
 */

/* eslint-disable no-unused-vars */

/**
 * 採点ルール照合用に、セル由来の不可視空白を除いた文字列にする。
 * @param {*} t
 * @returns {string}
 * @private
 */
function normalizeTimetableTextForScoring_(t) {
  return String(t || '')
    .trim()
    .replace(/\u00a0/g, '')
    .replace(/\u3000/g, '');
}

// ===========================================================================
// タイムテーブルからの参加者データ取得
// ===========================================================================

/**
 * 03_タイムテーブルから参加者データを取得する。
 *
 * 休憩行・成績発表行・セクション見出し行は除外し、
 * 参加者行のみを演奏順のまま返す。
 *
 * @returns {Object[]} 参加者オブジェクトの配列
 * @private
 */
function getParticipantsFromTimetable_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(CONFIG.SHEET_NAMES.TIMETABLE);

  if (!sheet) {
    throw new Error(
      '03_タイムテーブルシートが見つかりません。' +
      '先に「タイムスケジュール下書き生成」を実行してください。'
    );
  }

  var lastRow = sheet.getLastRow();
  if (lastRow < 2) {
    return [];
  }

  var data = sheet.getRange(2, 1, lastRow - 1, 13).getValues();
  var participants = [];

  for (var i = 0; i < data.length; i++) {
    var row = data[i];
    var orderValue = String(row[TT_.ORDER] || '').trim();
    var receptionNo = String(row[TT_.RECEPTION_NO] || '').trim();

    // 休憩行・成績発表行・セクション見出し行（受付番号が空）は除外
    if (!receptionNo) continue;
    if (orderValue === '＜休憩＞' || orderValue === '成績発表') continue;

    participants.push({
      order:       orderValue,
      receptionNo: receptionNo,
      name:        String(row[TT_.NAME] || '').trim(),
      division:    normalizeTimetableTextForScoring_(row[TT_.DIVISION]),
      category:    normalizeTimetableTextForScoring_(row[TT_.CATEGORY]),
      course:      normalizeTimetableTextForScoring_(row[TT_.COURSE]),
    });
  }

  return participants;
}

/**
 * タイムテーブルから取得した参加者を (部門, 種別, コース) でグルーピングする。
 *
 * 演奏順を保持するため、出現順でグループを作成する。
 *
 * @param {Object[]} participants getParticipantsFromTimetable_() の結果
 * @returns {Object.<string, {division: string, category: string, course: string, members: Object[]}>}
 * @private
 */
function groupParticipantsFromTimetable_(participants) {
  var groups = {};
  var groupOrder = [];  // グループの出現順を保持

  for (var i = 0; i < participants.length; i++) {
    var p = participants[i];
    if (!p.division || !p.course) continue;

    var key = p.division + '|' + p.category + '|' + p.course;
    if (!groups[key]) {
      groups[key] = {
        division: p.division,
        category: p.category,
        course:   p.course,
        members:  [],
      };
      groupOrder.push(key);
    }
    groups[key].members.push(p);
  }

  // 出現順でソートされたグループを返す（Object.keys の順序を保証するため）
  var orderedGroups = {};
  for (var j = 0; j < groupOrder.length; j++) {
    var k = groupOrder[j];
    orderedGroups[k] = groups[k];
  }

  return orderedGroups;
}
