/**
 * AwardAnnouncement.js
 * 受賞発表の読み上げ用の紙 + 受賞者一覧
 *
 * 機能1: collectAwardAnnouncementData_()
 *   06_表彰状データ に03_タイムテーブルの演奏順を組み合わせて、
 *   「コース → 賞 → 演奏順」の構造に組み立てる内部関数（両出力の共通材料）。
 *
 * 機能2: generateAwardAnnouncementReadingInternal_()
 *   コースごとに賞名を見出しにして、演奏番号＋氏名を演奏順に並べた
 *   読み上げ用の紙（10_受賞発表_読み上げ用）を作る。
 *   同じ賞の中は必ず演奏順（点数順・順位順にしない）。
 *
 * 機能3: generateAwardListInternal_()
 *   演奏番号／氏名／部門／コース／賞 の一覧（11_受賞者一覧）を作る。
 *   順位は出さない。
 *
 * 依存:
 *   - Config.js: CONFIG.SHEET_NAMES, CONFIG.AWARD_OPTIONS
 *   - Certificate.js: buildReceptionNoToOrderLookup_(), normalizeFullWidthDigits_()
 *   - Utils.js: getDisplayOrderMaster()
 */

/* eslint-disable no-unused-vars */

// ===========================================================================
// 共通データ組み立て
// ===========================================================================

/**
 * 06_表彰状データ を読み、各受賞者に演奏順を付けたデータを
 * 「コース → 賞 → 受賞者」の構造に組み立てる。
 *
 * 処理フロー:
 *   1. 06_表彰状データ を読み取る（空なら「先に何をすればいいか」を含むエラー）
 *   2. buildReceptionNoToOrderLookup_() で受付番号→演奏順を引く
 *   3. 04_表示順マスタがあればコースの並び順に使う（無ければ出現順）
 *   4. コースごと・賞ごと（AWARD_OPTIONS順、「該当なし」は除外）にグルーピング
 *   5. 各賞の中は演奏順の昇順でソート。演奏順が引けなかった受賞者は
 *      その賞グループの末尾に置き、落とさない（★同賞内を点数順にしないことが要件の核心）
 *
 * @returns {{
 *   courses: Array.<{
 *     course: string,
 *     awardGroups: Array.<{ award: string, entries: Array.<{
 *       receptionNo: string, name: string, division: string, course: string,
 *       award: string, order: (number|null), orderLabel: string, matched: boolean
 *     }> }>
 *   }>,
 *   unmatched: Array.<{ receptionNo: string, name: string, division: string, course: string, award: string }>
 * }}
 * @private
 */
function collectAwardAnnouncementData_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(CONFIG.SHEET_NAMES.CERTIFICATE_DATA);
  if (!sheet) {
    throw new Error(
      CONFIG.SHEET_NAMES.CERTIFICATE_DATA + ' シートが見つかりません。\n' +
      '運営管理シートに「' + CONFIG.SHEET_NAMES.CERTIFICATE_DATA + '」シートを作成してください。'
    );
  }

  var lastRow = sheet.getLastRow();
  if (lastRow < 2) {
    throw new Error(
      CONFIG.SHEET_NAMES.CERTIFICATE_DATA + ' にデータがありません。\n' +
      '先に「賞状｜表彰状データを更新」（collectScoringResults）を実行し、\n' +
      '採点表の賞の入力が終わっていることを確認してください。'
    );
  }

  var data = sheet.getRange(2, 1, lastRow - 1, 8).getValues();

  // --- 有効な賞の一覧と並び順（AWARD_OPTIONS順、「該当なし」を除く） ---
  var awardOrder = [];
  for (var a = 0; a < CONFIG.AWARD_OPTIONS.length; a++) {
    if (CONFIG.AWARD_OPTIONS[a] !== '該当なし') {
      awardOrder.push(CONFIG.AWARD_OPTIONS[a]);
    }
  }
  var validAwards = {};
  for (var v = 0; v < awardOrder.length; v++) {
    validAwards[awardOrder[v]] = true;
  }

  // --- 受付番号→演奏順の逆引き（既存関数を再利用） ---
  var receptionNoToOrder = buildReceptionNoToOrderLookup_();

  // --- コースの表示順（04_表示順マスタがあれば従う。無ければ出現順） ---
  var courseDisplayOrder = getCourseDisplayOrderMap_();

  var courseIndex = {}; // course名 -> { course, sortKey, awardGroups: {賞名: entries[]} }
  var courseList = [];
  var appearanceCounter = 0;
  var unmatched = [];

  for (var i = 0; i < data.length; i++) {
    var row = data[i];
    var receptionNo = String(row[0] || '').trim();
    var name        = String(row[1] || '').trim();
    var division    = String(row[2] || '').trim();
    var course      = String(row[3] || '').trim();
    var award       = String(row[5] || '').trim();

    if (!name || !award) continue;
    if (!validAwards[award]) continue; // 「該当なし」・未入力・想定外の賞名は対象外

    if (!courseIndex[course]) {
      appearanceCounter++;
      var sortKey = (course in courseDisplayOrder)
        ? courseDisplayOrder[course]
        : (100000 + appearanceCounter); // マスタに無いコースは出現順で末尾側へ
      courseIndex[course] = {
        course: course,
        sortKey: sortKey,
        awardGroups: {},
      };
      courseList.push(courseIndex[course]);
    }

    var courseEntry = courseIndex[course];
    if (!courseEntry.awardGroups[award]) {
      courseEntry.awardGroups[award] = [];
    }

    var rawOrder = receptionNoToOrder[receptionNo];
    var orderNum = rawOrder ? Number(normalizeFullWidthDigits_(rawOrder)) : NaN;
    var matched = !!rawOrder && !isNaN(orderNum);

    var entry = {
      receptionNo: receptionNo,
      name: name,
      division: division,
      course: course,
      award: award,
      order: matched ? orderNum : null,
      orderLabel: matched ? String(orderNum) : '(不明)',
      matched: matched,
    };

    courseEntry.awardGroups[award].push(entry);

    if (!matched) {
      unmatched.push(entry);
    }
  }

  // --- コースを表示順でソート ---
  courseList.sort(function(x, y) { return x.sortKey - y.sortKey; });

  // --- 各コース内: 賞をAWARD_OPTIONS順、賞の中は演奏順昇順（未確定は末尾） ---
  var courses = [];
  for (var c = 0; c < courseList.length; c++) {
    var cItem = courseList[c];
    var awardGroups = [];

    for (var ao = 0; ao < awardOrder.length; ao++) {
      var awardName = awardOrder[ao];
      var entries = cItem.awardGroups[awardName];
      if (!entries || entries.length === 0) continue;

      entries.sort(function(x1, y1) {
        if (x1.matched && y1.matched) return x1.order - y1.order;
        if (x1.matched && !y1.matched) return -1;
        if (!x1.matched && y1.matched) return 1;
        return 0;
      });

      awardGroups.push({ award: awardName, entries: entries });
    }

    if (awardGroups.length > 0) {
      courses.push({ course: cItem.course, awardGroups: awardGroups });
    }
  }

  if (courses.length === 0) {
    throw new Error(
      CONFIG.SHEET_NAMES.CERTIFICATE_DATA + ' に有効な受賞データがありません。\n' +
      '賞の列が「該当なし」や空欄のままになっていないか確認してください。'
    );
  }

  if (unmatched.length > 0) {
    var unmatchedLog = unmatched.map(function(e) {
      return e.receptionNo + ' ' + e.name;
    }).join(', ');
    Logger.log(
      '受賞発表: 演奏順が確認できなかった受賞者（末尾に配置）: ' + unmatchedLog + '\n' +
      '03_タイムテーブルに該当する演奏順の記載があるか確認してください。'
    );
  }

  return { courses: courses, unmatched: unmatched };
}

/**
 * 04_表示順マスタからコース名→表示順のマップを作る。
 *
 * 04_表示順マスタは division/category/course の組で表示順を持つが、
 * 06_表彰状データにはcourse（コース）しか残っていないため、
 * コース名だけで引けるようにする（同名コースが複数の種別にまたがる場合は
 * 先に見つかった表示順を採用する）。
 *
 * マスタが無い・空・データ不整合などで取得できない場合はログだけ残し、
 * 空のマップを返す（呼び出し側は出現順にフォールバックする）。
 *
 * @returns {Object.<string, number>}
 * @private
 */
function getCourseDisplayOrderMap_() {
  var map = {};
  try {
    var master = getDisplayOrderMaster();
    for (var i = 0; i < master.length; i++) {
      var course = master[i].course;
      if (course && !(course in map)) {
        map[course] = master[i].displayOrder;
      }
    }
  } catch (e) {
    Logger.log(
      '受賞発表: 04_表示順マスタが利用できないため、コースは06_表彰状データの出現順で並べます。(' +
      e.message + ')'
    );
  }
  return map;
}

// ===========================================================================
// 出力1: 受賞発表の読み上げ用の紙
// ===========================================================================

// 列構成（インデントは全角スペースではなく列位置で表現する）
var AWARD_READING_COL_COURSE_ = 1; // コース見出し
var AWARD_READING_COL_AWARD_  = 2; // 賞見出し・要確認欄の本文
var AWARD_READING_COL_ENTRY_  = 3; // 演奏番号＋氏名
var AWARD_READING_TOTAL_COLS_ = 3;

// コース間の空行数（印刷時にコースの途中でページが割れるのを避けるための余白。
// 【重要】Google Apps Script には Sheets の改ページ位置を制御するAPIが無いため、
// 空行と罫線で「割れにくくする」対策のみ。完全に防げるわけではなく、
// 完了ダイアログで印刷プレビュー確認を必ず案内する）
var AWARD_READING_BLANK_ROWS_BETWEEN_COURSES_ = 3;

/**
 * 受賞発表の読み上げ用の紙（10_受賞発表_読み上げ用）を作る。
 *
 * コースごとに賞名を見出しにし、演奏番号＋氏名を演奏順（昇順）に並べる。
 * 階層（コース＞賞＞受賞者）は全角スペースではなく列位置で表現する。
 * 演奏順が引けなかった受賞者は、通常の並びには出さず（順番が保証できないため）、
 * シート末尾に「読み上げ厳禁」の見た目で区別した要確認欄にまとめて出す。落とさない。
 *
 * @returns {{sheetName: string, awardCount: number, unmatchedParticipants: Array.<{name: string, receptionNo: string}>}}
 */
function generateAwardAnnouncementReadingInternal_() {
  var data = collectAwardAnnouncementData_();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheetName = CONFIG.SHEET_NAMES.AWARD_ANNOUNCEMENT_READING;

  var sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
  }
  sheet.clear(); // 内容と書式（前回実行時の色・罫線）の両方をクリアする
  // clear()はセル結合を解除しないため明示的に解除する。
  // 要確認欄は未一致者の有無・件数で行数が変わり、結合セルが残っていると
  // 次回実行時に setValues() が「Cannot change part of a merged cell」で
  // 落ちる、あるいは前回の結合・赤枠だけが残る事故につながる（保険的対応）。
  sheet.getRange(1, 1, sheet.getMaxRows(), sheet.getMaxColumns()).breakApart();

  var COL_COURSE = AWARD_READING_COL_COURSE_;
  var COL_AWARD  = AWARD_READING_COL_AWARD_;
  var COL_ENTRY  = AWARD_READING_COL_ENTRY_;
  var TOTAL_COLS = AWARD_READING_TOTAL_COLS_;

  var rows = [];  // 各行 = [コース列, 賞列, 受賞者列]
  var jobs = [];  // 書式適用ジョブ（{ row, type, startRow? }）
  var awardCount = 0;

  // --- タイトル行 ---
  rows.push(['受賞発表　読み上げ用', '', '']);
  jobs.push({ row: rows.length, type: 'title' });
  rows.push(['', '', '']); // タイトル下の空行

  // --- コースごとの本編 ---
  for (var c = 0; c < data.courses.length; c++) {
    var courseGroup = data.courses[c];

    if (c > 0) {
      for (var b = 0; b < AWARD_READING_BLANK_ROWS_BETWEEN_COURSES_; b++) {
        rows.push(['', '', '']);
      }
    }

    rows.push([courseGroup.course, '', '']);
    jobs.push({ row: rows.length, type: 'course' });

    var courseHasMatchedEntry = false;

    for (var a = 0; a < courseGroup.awardGroups.length; a++) {
      var awardGroup = courseGroup.awardGroups[a];

      // 演奏順が引けた受賞者だけをこの並びに出す（未確定を混ぜると順番の意味が崩れるため）
      var matchedEntries = [];
      for (var e = 0; e < awardGroup.entries.length; e++) {
        if (awardGroup.entries[e].matched) {
          matchedEntries.push(awardGroup.entries[e]);
        }
      }
      if (matchedEntries.length === 0) continue;

      courseHasMatchedEntry = true;

      rows.push(['', '【' + awardGroup.award + '】', '']);
      jobs.push({ row: rows.length, type: 'award' });

      for (var m = 0; m < matchedEntries.length; m++) {
        var entry = matchedEntries[m];
        rows.push(['', '', entry.orderLabel + '番　' + entry.name]);
        jobs.push({ row: rows.length, type: 'entry' });
        awardCount++;
      }
    }

    // このコースの受賞者が全員「演奏順不明」で要確認欄に回った場合、
    // 見出しだけが残り中身が空になる（司会者が「このコースだけ空白」と誤解する）。
    // 賞見出し・受賞者が1件も出せなかったコースには、その場で分かる注記を出す。
    if (!courseHasMatchedEntry) {
      rows.push(['', '', 'このコースの受賞者は演奏順未確定のため、末尾の「要確認」欄をご確認ください。']);
      jobs.push({ row: rows.length, type: 'courseNote' });
    }

    // コースブロックの下に区切りの罫線を1本引く
    jobs.push({ row: rows.length, type: 'courseEnd' });
  }

  // --- 演奏順が確認できなかった受賞者（要確認欄。本編と明確に見た目を変える） ---
  if (data.unmatched.length > 0) {
    for (var b2 = 0; b2 < AWARD_READING_BLANK_ROWS_BETWEEN_COURSES_; b2++) {
      rows.push(['', '', '']);
    }

    var unmatchedStartRow = rows.length + 1;

    rows.push(['演奏順が確認できなかった受賞者（要確認）', '', '']);
    jobs.push({ row: rows.length, type: 'unmatchedHeader' });

    rows.push(['この欄は読み上げないでください', '', '']);
    jobs.push({ row: rows.length, type: 'unmatchedNote' });

    rows.push(['演奏順を確認のうえ、上記の該当コース・賞の欄へ転記してください', '', '']);
    jobs.push({ row: rows.length, type: 'unmatchedNote' });

    for (var u = 0; u < data.unmatched.length; u++) {
      var um = data.unmatched[u];
      rows.push(['', '・' + um.course + '／' + um.award + '／' + um.name + '（受付番号: ' + um.receptionNo + '）', '']);
      jobs.push({ row: rows.length, type: 'unmatchedEntry' });
      awardCount++;
    }

    jobs.push({ row: rows.length, type: 'unmatchedBox', startRow: unmatchedStartRow });
  }

  sheet.getRange(1, 1, rows.length, TOTAL_COLS).setValues(rows);

  // --- 列幅・折り返し（印刷して使うための体裁） ---
  // 長いコース名・氏名が隣の列にはみ出して印刷で切れないよう、列幅を広めにとった上で
  // 折り返し（WRAP）を有効にする。固定幅だけに頼らない。
  sheet.setColumnWidth(COL_COURSE, 300);
  sheet.setColumnWidth(COL_AWARD, 260);
  sheet.setColumnWidth(COL_ENTRY, 460);
  sheet.getRange(1, 1, rows.length, TOTAL_COLS).setWrap(true);

  // --- 書式適用 ---
  for (var j = 0; j < jobs.length; j++) {
    var job = jobs[j];

    if (job.type === 'title') {
      sheet.getRange(job.row, 1, 1, TOTAL_COLS).merge();
      sheet.getRange(job.row, 1)
        .setFontSize(16).setFontWeight('bold').setHorizontalAlignment('center');

    } else if (job.type === 'course') {
      // コース見出し
      sheet.getRange(job.row, COL_COURSE).setFontSize(14).setFontWeight('bold');

    } else if (job.type === 'award') {
      // 賞見出し
      sheet.getRange(job.row, COL_AWARD).setFontSize(13).setFontWeight('bold');

    } else if (job.type === 'entry') {
      // 実際に読み上げる本文。壇上で離れた位置から緊張状態で読む一番大事なテキストのため、
      // 見出し（コース14pt・賞13pt太字）よりも小さくしない。太字にして視認性を上げる。
      sheet.getRange(job.row, COL_ENTRY).setFontSize(14).setFontWeight('bold');

    } else if (job.type === 'courseNote') {
      // 受賞者が全員「演奏順不明」で要確認欄に回ったコースの注記。
      // 見出しでも読み上げ本文でもないと分かるよう、控えめな見た目にする。
      sheet.getRange(job.row, COL_ENTRY)
        .setFontSize(11).setFontStyle('italic').setFontColor('#666666');

    } else if (job.type === 'courseEnd') {
      // コース区切りの罫線
      sheet.getRange(job.row, 1, 1, TOTAL_COLS)
        .setBorder(false, false, true, false, false, false, '#999999', SpreadsheetApp.BorderStyle.SOLID);

    } else if (job.type === 'unmatchedHeader') {
      // 本編と明確に区別できる見た目（赤字・背景色）にする
      sheet.getRange(job.row, 1, 1, TOTAL_COLS).merge();
      sheet.getRange(job.row, 1)
        .setFontSize(13).setFontWeight('bold').setFontColor('#cc0000')
        .setBackground('#ffe5e5').setHorizontalAlignment('center');

    } else if (job.type === 'unmatchedNote') {
      sheet.getRange(job.row, 1, 1, TOTAL_COLS).merge();
      sheet.getRange(job.row, 1)
        .setFontSize(11).setFontColor('#cc0000').setFontStyle('italic')
        .setBackground('#ffe5e5').setHorizontalAlignment('center');

    } else if (job.type === 'unmatchedEntry') {
      sheet.getRange(job.row, 1, 1, TOTAL_COLS).setBackground('#fff5f5');
      sheet.getRange(job.row, COL_AWARD).setFontSize(11).setFontColor('#990000');

    } else if (job.type === 'unmatchedBox') {
      // 要確認欄全体を赤い囲み罫線で囲い、本編と混同しないようにする
      sheet.getRange(job.startRow, 1, job.row - job.startRow + 1, TOTAL_COLS)
        .setBorder(true, true, true, true, false, false, '#cc0000', SpreadsheetApp.BorderStyle.SOLID_MEDIUM);
    }
  }

  sheet.setFrozenRows(0);

  // 折り返し（WRAP）で2行以上になったセルの続きが隠れて印刷に出ないよう、
  // 罫線・書式の適用が全部終わった最後に行の高さを自動調整する。
  sheet.autoResizeRows(1, rows.length);

  var unmatchedParticipants = data.unmatched.map(function(e) {
    return { name: e.name, receptionNo: e.receptionNo };
  });

  Logger.log(
    '受賞発表の読み上げ用の紙を作成完了: ' + sheetName +
    ' (受賞者=' + awardCount + '件, 演奏順不明=' + unmatchedParticipants.length + '件)'
  );

  return {
    sheetName: sheetName,
    awardCount: awardCount,
    unmatchedParticipants: unmatchedParticipants,
  };
}

// ===========================================================================
// 出力2: 受賞者一覧
// ===========================================================================

/**
 * 受賞者一覧（11_受賞者一覧）を作る。
 *
 * 項目: 演奏番号 / 氏名 / 部門 / コース / 賞。順位は出さない。
 * 演奏順が引けなかった受賞者も一覧からは落とさず、演奏番号列に「(不明)」と出す。
 *
 * @returns {{sheetName: string, awardCount: number, unmatchedParticipants: Array.<{name: string, receptionNo: string}>}}
 */
function generateAwardListInternal_() {
  var data = collectAwardAnnouncementData_();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheetName = CONFIG.SHEET_NAMES.AWARD_LIST;

  var sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
  }
  sheet.clear();
  // clear()はセル結合を解除しない。この一覧は現状セル結合を使っていないが、
  // 将来の変更でも同じ事故（結合セル残留による書き込みエラー）を踏まないよう、
  // 読み上げ用の紙と同じ保険を入れておく。
  sheet.getRange(1, 1, sheet.getMaxRows(), sheet.getMaxColumns()).breakApart();

  var headers = ['演奏番号', '氏名', '部門', 'コース', '賞'];
  var rows = [headers];

  for (var c = 0; c < data.courses.length; c++) {
    var courseGroup = data.courses[c];
    for (var a = 0; a < courseGroup.awardGroups.length; a++) {
      var awardGroup = courseGroup.awardGroups[a];
      for (var e = 0; e < awardGroup.entries.length; e++) {
        var entry = awardGroup.entries[e];
        rows.push([entry.orderLabel, entry.name, entry.division, entry.course, entry.award]);
      }
    }
  }

  sheet.getRange(1, 1, rows.length, headers.length).setValues(rows);
  sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold');
  sheet.setFrozenRows(1);
  sheet.autoResizeColumns(1, headers.length);
  // 長い氏名・コース名が折り返された場合に隠れないよう、最後に行の高さを自動調整する。
  sheet.autoResizeRows(1, rows.length);

  var unmatchedParticipants = data.unmatched.map(function(e) {
    return { name: e.name, receptionNo: e.receptionNo };
  });

  Logger.log(
    '受賞者一覧を作成完了: ' + sheetName +
    ' (受賞者=' + (rows.length - 1) + '件, 演奏順不明=' + unmatchedParticipants.length + '件)'
  );

  return {
    sheetName: sheetName,
    awardCount: rows.length - 1,
    unmatchedParticipants: unmatchedParticipants,
  };
}

// ===========================================================================
// エラーメッセージ共通化
// ===========================================================================

/**
 * 受賞発表関連（読み上げ用の紙・受賞者一覧）のエラーメッセージに、
 * 現場向けの対処案内を付け足す。
 *
 * buildCertificateErrorMessage_()（賞状生成向け・_OnOpen.js）と同じ考え方だが、
 * こちらは会場フォルダへのファイル出力ではなく運営管理シート内への書き込みのため、
 * 「途中まで作られたファイル」ではなく「シートへの書き込み」に文言を合わせている。
 *
 * @param {Error} e
 * @returns {string}
 * @private
 */
function buildAwardAnnouncementErrorMessage_(e) {
  return (e && e.message ? e.message : String(e)) +
    '\n\n━━━━━━━━━━━━━━━━━━━━━━━━━━\n' +
    '解決しない場合は操作を止めて、開発担当に連絡してください。\n' +
    '対象のシートに途中まで書き込まれている可能性があります。';
}
