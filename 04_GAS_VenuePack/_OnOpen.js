/**
 * _OnOpen.js
 * カスタムメニュー定義 + 各機能のエントリポイント
 *
 * バインド先: 運営管理シート（Google Sheets）
 */

/**
 * スプレッドシートを開いた時に自動実行され、
 * メニューバーに「会場審査」「動画審査」メニューを追加する。
 *
 * メニュー項目は「カテゴリ｜操作名」の形式で整理し、
 * カテゴリ間にセパレータを挿入している。
 */
function onOpen() {
  var ui = SpreadsheetApp.getUi();

  ui.createMenu('会場審査')
    .addItem('日程｜タイムスケジュール下書き生成', 'runGenerateTimetableDraft')
    .addItem('日程｜タイムテーブル時刻再計算',     'runRecalculateTimetable')
    .addItem('日程｜日程表を生成',                 'runGenerateSchedule')
    .addSeparator()
    .addItem('名簿｜参加者受付名簿を生成', 'runGenerateReceptionList')
    .addItem('名簿｜参加者名簿を生成',     'runGenerateDetailedList')
    .addItem('名簿｜指導者名簿を生成',     'runGenerateInstructorList')
    .addItem('名簿｜演奏曲目リストを生成', 'generateProgramList')
    .addSeparator()
    .addItem('審査｜審査員用採点用紙を生成', 'runGenerateScoringPaper')
    .addItem('審査｜採点表を生成',           'runGenerateScoringTables')
    .addSeparator()
    .addItem('賞状｜【事前】賞状を生成（演奏順・賞名なし）', 'runGenerateCertificateInPerformanceOrder')
    .addItem('賞状｜【当日①】表彰状データを更新（確定賞を入力したら最初に押す）', 'updateCertificateData')
    .addSeparator()
    .addItem('受賞発表｜【当日②】読み上げ用の紙を作成', 'runGenerateAwardAnnouncementReading')
    .addItem('受賞発表｜【当日③】受賞者一覧を作成',     'runGenerateAwardList')
    .addToUi();

  ui.createMenu('動画審査')
    .addItem('審査｜採点表を生成',           'runGenerateVideoScoringTables')
    .addItem('審査｜審査員用採点用紙を生成', 'runGenerateVideoScoringPaper')
    .addSeparator()
    .addItem('賞状｜賞状を生成',           'generateVideoCertificatePDF')
    .addItem('賞状｜指導者宛送付状を生成', 'runGenerateVideoInstructorCoverLetters')
    .addToUi();
}

// ===========================================================================
// タイムスケジュール関連
// ===========================================================================

/**
 * タイムスケジュール下書き生成のエントリポイント。
 *
 * 既存の03_タイムテーブルを上書きするため確認ダイアログを表示する。
 * 前提: 00_設定, 01_参加者一覧, 04_表示順マスタ が設定済み
 */
function runGenerateTimetableDraft() {
  var ui = SpreadsheetApp.getUi();
  try {
    // Step 1: 04_表示順マスタの確認を促すダイアログ
    var previewInfo = getDisplayOrderPreview_();
    var previewText = previewInfo.courses.length > 0
      ? previewInfo.courses.map(function(c, i) {
          return (i + 1) + '. ' + c.division + '｜' + c.category + '｜' + c.course;
        }).join('\n')
      : '（コースが登録されていません）';

    var preConfirm = ui.alert(
      '【事前確認】04_表示順マスタの並び順',
      '以下の順番でタイムテーブルが生成されます。\n' +
      '並び順を変更する場合は「キャンセル」を押して\n' +
      '04_表示順マスタのE列（表示順）を修正してください。\n\n' +
      '━━━━━━━━━━━━━━━━━━━━━━━━━━\n' +
      '【現在の表示順】\n' +
      '━━━━━━━━━━━━━━━━━━━━━━━━━━\n' +
      previewText + '\n\n' +
      '━━━━━━━━━━━━━━━━━━━━━━━━━━\n' +
      '参加者数: ' + previewInfo.participantCount + '名\n\n' +
      'この順番で生成しますか？',
      ui.ButtonSet.OK_CANCEL
    );
    if (preConfirm !== ui.Button.OK) return;

    // Step 2: 上書き確認ダイアログ
    var confirm = ui.alert(
      '確認',
      'タイムスケジュール下書きを生成します。\n' +
      '03_タイムテーブルの既存データは全て上書きされます。\n\n' +
      '実行しますか？',
      ui.ButtonSet.OK_CANCEL
    );
    if (confirm !== ui.Button.OK) return;

    assertEnvironment();
    showProgress('タイムスケジュール下書きを生成しています…');
    var result = generateTimetableDraft();

    // マッチしなかった参加者がいる場合は警告を表示
    if (result && result.unmatchedParticipants && result.unmatchedParticipants.length > 0) {
      var warningList = result.unmatchedParticipants.map(function(p) {
        return '・' + p.receptionNo + ' ' + p.name + '\n  （' + p.division + '/' + p.category + '/' + p.course + '）';
      }).join('\n');

      ui.alert(
        '⚠️ 警告: 一部の参加者が含まれていません',
        '以下の参加者は04_表示順マスタに該当するコースがないため、\n' +
        'タイムテーブルに含まれていません。\n\n' +
        warningList + '\n\n' +
        '━━━━━━━━━━━━━━━━━━━━━━━━━━\n' +
        '【原因と対処方法】\n' +
        '━━━━━━━━━━━━━━━━━━━━━━━━━━\n\n' +
        '原因: 運営DBの「名簿｜生徒」シートの「コース名」と\n' +
        '      04_表示順マスタの「コース」が一致していません。\n\n' +
        '対処方法（いずれかを実施）:\n\n' +
        '【方法A】04_表示順マスタにコースを追加\n' +
        '  1. 04_表示順マスタを開く\n' +
        '  2. 該当コースの行を追加\n' +
        '  3. E列（表示順）に番号を設定\n\n' +
        '【方法B】運営DBのコース名を修正\n' +
        '  1. 運営DBの「名簿｜生徒」シートを開く\n' +
        '  2. 該当参加者の「コース名」を\n' +
        '     04_表示順マスタと同じ表記に修正\n\n' +
        '修正後、再度「タイムスケジュール下書き生成」を実行してください。',
        ui.ButtonSet.OK
      );
    }

    // 成績発表時刻をフォーマット
    var resultTimeMsg = '';
    if (result && result.resultStartTime) {
      var startTimeStr = formatTimeForDisplay_(result.resultStartTime);
      var endTimeStr = formatTimeForDisplay_(result.resultEndTime);
      resultTimeMsg = '\n成績発表: ' + startTimeStr + ' 〜 ' + endTimeStr;
    }

    var countMsg = result ? '（参加者 ' + result.participantCount + '名）' : '';
    ui.alert(
      '下書き生成完了',
      'タイムスケジュール下書きを生成しました。\n' + countMsg + resultTimeMsg + '\n\n' +
      '━━━━━━━━━━━━━━━━━━━━━━━━━━\n' +
      '【休憩の追加方法】\n' +
      '━━━━━━━━━━━━━━━━━━━━━━━━━━\n\n' +
      '1. 休憩を入れたい行の L列（休憩）に\n' +
      '   休憩時間（分）を入力してください\n' +
      '   例: 15（15分休憩）\n\n' +
      '2. 入力後、メニュー > ミューズ >\n' +
      '   「タイムテーブル時刻再計算」を実行\n\n' +
      '3. 自動で以下が行われます:\n' +
      '   ・休憩時間を入力した行の下に休憩行を挿入\n' +
      '   ・全行の開始・終了時間を再計算\n\n' +
      '━━━━━━━━━━━━━━━━━━━━━━━━━━\n' +
      '※ K列（インターバル）は個別に変更可能です',
      ui.ButtonSet.OK
    );
  } catch (e) {
    ui.alert('エラー', e.message, ui.ButtonSet.OK);
    Logger.log('runGenerateTimetableDraft エラー: ' + e.message + '\n' + e.stack);
  }
}

/**
 * タイムテーブル時刻再計算のエントリポイント。
 *
 * C列（開始時間）・D列（終了時間）のみを再計算する。
 * 人間が行挿入や演奏時間の修正を行った後に実行する。
 */
function runRecalculateTimetable() {
  var ui = SpreadsheetApp.getUi();
  try {
    showProgress('タイムテーブル時刻を再計算しています…');
    recalculateTimetable();
    ui.alert(
      '再計算完了',
      'タイムテーブルを更新しました。\n\n' +
      '【実行された処理】\n' +
      '・L列（休憩）に入力があった行の下に休憩行を挿入\n' +
      '・最下部に成績発表行を追加\n' +
      '・全行の開始時間・終了時間を再計算\n\n' +
      '※ 再度休憩を追加する場合は、L列に時間を入力して\n' +
      '   もう一度このボタンを押してください。',
      ui.ButtonSet.OK
    );
  } catch (e) {
    ui.alert('エラー', e.message, ui.ButtonSet.OK);
    Logger.log('runRecalculateTimetable エラー: ' + e.message + '\n' + e.stack);
  }
}

// ===========================================================================
// 参加者名簿関連
// ===========================================================================

/**
 * 参加者受付名簿を部門別に生成するエントリポイント。
 *
 * TEMPLATE_参加者受付名簿 を部門ごとにコピーし、
 * 差し込みフィールドを置換して参加者データを転記する。
 * 前提: 00_設定, 01_参加者一覧, 03_タイムテーブル が設定済み
 */
function runGenerateReceptionList() {
  var ui = SpreadsheetApp.getUi();
  try {
    var confirm = ui.alert(
      '確認',
      '参加者受付名簿を部門別に生成します。\n' +
      '同名のファイルが既に存在する場合は上書きされます。\n\n' +
      '実行しますか？',
      ui.ButtonSet.OK_CANCEL
    );
    if (confirm !== ui.Button.OK) return;

    assertEnvironment();
    showProgress('参加者受付名簿を生成しています…');
    var result = generateReceptionDocuments();

    var fileList = '';
    for (var i = 0; i < result.files.length; i++) {
      fileList += '・' + result.files[i].name + '\n';
    }

    ui.alert(
      '完了',
      '参加者受付名簿を ' + result.files.length + ' 件生成しました。\n\n' +
      '【生成ファイル】\n' + fileList + '\n' +
      'このファイルと同じフォルダに保存されています。',
      ui.ButtonSet.OK
    );
  } catch (e) {
    ui.alert('エラー', e.message, ui.ButtonSet.OK);
    Logger.log('runGenerateReceptionList エラー: ' + e.message + '\n' + e.stack);
  }
}

/**
 * 参加者名簿を部門別に生成するエントリポイント。
 *
 * TEMPLATE_参加者名簿 を部門ごとにコピーし、
 * 差し込みフィールドを置換して参加者データを転記する。
 * 前提: 00_設定, 01_参加者一覧, 03_タイムテーブル が設定済み
 */
function runGenerateDetailedList() {
  var ui = SpreadsheetApp.getUi();
  try {
    var confirm = ui.alert(
      '確認',
      '参加者名簿を部門別に生成します。\n' +
      '同名のファイルが既に存在する場合は上書きされます。\n\n' +
      '実行しますか？',
      ui.ButtonSet.OK_CANCEL
    );
    if (confirm !== ui.Button.OK) return;

    assertEnvironment();
    showProgress('参加者名簿を生成しています…');
    var result = generateDetailedDocuments();

    var fileList = '';
    for (var i = 0; i < result.files.length; i++) {
      fileList += '・' + result.files[i].name + '\n';
    }

    ui.alert(
      '完了',
      '参加者名簿を ' + result.files.length + ' 件生成しました。\n\n' +
      '【生成ファイル】\n' + fileList + '\n' +
      'このファイルと同じフォルダに保存されています。',
      ui.ButtonSet.OK
    );
  } catch (e) {
    ui.alert('エラー', e.message, ui.ButtonSet.OK);
    Logger.log('runGenerateDetailedList エラー: ' + e.message + '\n' + e.stack);
  }
}

/**
 * 指導者名簿生成のエントリポイント。
 */
function runGenerateInstructorList() {
  var ui = SpreadsheetApp.getUi();
  try {
    var confirm = ui.alert(
      '確認',
      '指導者名簿を生成します。\n' +
      '同名のファイルが既に存在する場合は上書きされます。\n\n' +
      '実行しますか？',
      ui.ButtonSet.OK_CANCEL
    );
    if (confirm !== ui.Button.OK) return;

    assertEnvironment();
    showProgress('指導者名簿を生成しています…');
    var result = generateInstructorListInternal_();

    ui.alert(
      '完了',
      '指導者名簿を生成しました。\n\n' +
      '【生成ファイル】\n' +
      '・' + result.fileName + '\n' +
      '・指導者数: ' + result.instructorCount + '名\n\n' +
      'このファイルと同じフォルダに保存されています。',
      ui.ButtonSet.OK
    );
  } catch (e) {
    ui.alert('エラー', e.message, ui.ButtonSet.OK);
    Logger.log('runGenerateInstructorList エラー: ' + e.message + '\n' + e.stack);
  }
}

// ===========================================================================
// フェーズ2以降で実装する機能のスタブ関数
// ===========================================================================

/** ③ 演奏曲目リストを生成する（自由曲の部のみ） */
function generateProgramList() {
  var ui = SpreadsheetApp.getUi();
  try {
    var confirm = ui.alert(
      '確認',
      '演奏曲目リストを生成します。\n' +
      '（課題曲は曲名固定のため生成されません）\n' +
      '同名のファイルが既に存在する場合は上書きされます。\n\n' +
      '実行しますか？',
      ui.ButtonSet.OK_CANCEL
    );
    if (confirm !== ui.Button.OK) return;

    assertEnvironment();
    showProgress('演奏曲目リストを生成しています…');
    var result = generateProgramListInternal_();

    var fileList = result.files.map(function(f) {
      return '・' + f.name;
    }).join('\n');

    ui.alert(
      '完了',
      '演奏曲目リストを ' + result.files.length + ' 件生成しました。\n\n' +
      '【生成ファイル】\n' + fileList + '\n\n' +
      'このファイルと同じフォルダに保存されています。',
      ui.ButtonSet.OK
    );
  } catch (e) {
    ui.alert('エラー', e.message, ui.ButtonSet.OK);
    Logger.log('generateProgramList エラー: ' + e.message + '\n' + e.stack);
  }
}

/** ④ 日程表を生成する */
function runGenerateSchedule() {
  var ui = SpreadsheetApp.getUi();
  try {
    var confirm = ui.alert(
      '確認',
      '日程表を生成します。\n' +
      '同名のファイルが既に存在する場合は上書きされます。\n\n' +
      '実行しますか？',
      ui.ButtonSet.OK_CANCEL
    );
    if (confirm !== ui.Button.OK) return;

    assertEnvironment();
    showProgress('日程表を生成しています…');
    var result = generateSchedule();
    ui.alert(
      '完了',
      '日程表を生成しました。\n\n' +
      '【生成ファイル】\n' +
      '・' + result.fileName + '\n\n' +
      'このファイルと同じフォルダに保存されています。',
      ui.ButtonSet.OK
    );
  } catch (e) {
    ui.alert('エラー', e.message, ui.ButtonSet.OK);
    Logger.log('runGenerateSchedule エラー: ' + e.message + '\n' + e.stack);
  }
}

/**
 * 採点表ファイルを生成するエントリポイント。
 *
 * TEMPLATE_採点表をコース別にコピーし、3シート（点数入力/演奏順/順位順）をセットアップする。
 * 前提: 00_設定, 03_タイムテーブル, 02_審査員一覧 が設定済み
 */
function runGenerateScoringTables() {
  var ui = SpreadsheetApp.getUi();
  try {
    var confirm = ui.alert(
      '確認',
      '採点表ファイルをコース別に生成します。\n' +
      '同名のファイルが既に存在する場合は上書きされます。\n\n' +
      '実行しますか？',
      ui.ButtonSet.OK_CANCEL
    );
    if (confirm !== ui.Button.OK) return;

    assertEnvironment();
    showProgress('採点表ファイルを生成しています…');
    var result = generateScoringTables();

    var fileList = '';
    for (var i = 0; i < result.files.length; i++) {
      fileList += '・' + result.files[i].name + '\n';
    }

    var newSheetInfo = '';
    if (result.newlyCreatedSheets && Object.keys(result.newlyCreatedSheets).length > 0) {
      newSheetInfo = '\n【注意】以下のファイルでシートを新規作成しました:\n';
      var fileNames = Object.keys(result.newlyCreatedSheets);
      for (var j = 0; j < fileNames.length; j++) {
        var fn = fileNames[j];
        newSheetInfo += '・' + fn + ': ' + result.newlyCreatedSheets[fn].join(', ') + '\n';
      }
      newSheetInfo += '\n※ テンプレートに該当シートがなかったため新規作成しました。\n';
    }

    ui.alert(
      '完了',
      '採点表ファイルを ' + result.files.length + ' 件生成しました。\n\n' +
      '【生成ファイル】\n' + fileList +
      newSheetInfo +
      '\n会場フォルダに保存されています。',
      ui.ButtonSet.OK
    );
  } catch (e) {
    ui.alert('エラー', e.message, ui.ButtonSet.OK);
    Logger.log('runGenerateScoringTables エラー: ' + e.message + '\n' + e.stack);
  }
}

/**
 * 審査員用採点用紙を生成するエントリポイント。
 *
 * TEMPLATE_審査員用採点用紙を審査員ごとにコピーし、
 * 演奏順ごとにシートを作成して差し込みフィールドを置換する。
 * 前提: 00_設定, 02_審査員一覧, 03_タイムテーブル が設定済み
 */
function runGenerateScoringPaper() {
  var ui = SpreadsheetApp.getUi();
  try {
    var confirm = ui.alert(
      '確認',
      '審査員用採点用紙を審査員ごとに生成します。\n' +
      '同名のファイルが既に存在する場合は上書きされます。\n\n' +
      '実行しますか？',
      ui.ButtonSet.OK_CANCEL
    );
    if (confirm !== ui.Button.OK) return;

    assertEnvironment();
    showProgress('審査員用採点用紙を生成しています…');
    var result = generateScoringPaper();

    var fileList = '';
    for (var i = 0; i < result.files.length; i++) {
      fileList += '・' + result.files[i].name + '\n';
    }

    ui.alert(
      '完了',
      '審査員用採点用紙を ' + result.files.length + ' 件生成しました。\n\n' +
      '【生成ファイル】\n' + fileList + '\n' +
      'このファイルと同じフォルダに保存されています。',
      ui.ButtonSet.OK
    );
  } catch (e) {
    ui.alert('エラー', e.message, ui.ButtonSet.OK);
    Logger.log('runGenerateScoringPaper エラー: ' + e.message + '\n' + e.stack);
  }
}

/**
 * 動画審査用の採点表ファイルを生成するエントリポイント。
 *
 * 01_参加者一覧から動画審査参加者を取得し、コース別の採点表ファイルを生成する。
 * ロジックは会場審査の generateScoringTables() と同じ。
 * 前提: 00_設定, 01_参加者一覧, 02_審査員一覧 が設定済み
 */
function runGenerateVideoScoringTables() {
  var ui = SpreadsheetApp.getUi();
  try {
    var confirm = ui.alert(
      '確認',
      '動画審査用の採点表ファイルをコース別に生成します。\n\n' +
      '【対象】01_参加者一覧の動画審査参加者\n\n' +
      '同名のファイルが既に存在する場合は上書きされます。\n\n' +
      '実行しますか？',
      ui.ButtonSet.OK_CANCEL
    );
    if (confirm !== ui.Button.OK) return;

    assertEnvironment();
    showProgress('動画審査用採点表ファイルを生成しています…');
    var result = generateVideoScoringTables();

    var fileList = '';
    for (var i = 0; i < result.files.length; i++) {
      fileList += '・' + result.files[i].name + '\n';
    }

    var newSheetInfo = '';
    if (result.newlyCreatedSheets && Object.keys(result.newlyCreatedSheets).length > 0) {
      newSheetInfo = '\n【注意】以下のファイルでシートを新規作成しました:\n';
      var fileNames = Object.keys(result.newlyCreatedSheets);
      for (var j = 0; j < fileNames.length; j++) {
        var fn = fileNames[j];
        newSheetInfo += '・' + fn + ': ' + result.newlyCreatedSheets[fn].join(', ') + '\n';
      }
      newSheetInfo += '\n※ テンプレートに該当シートがなかったため新規作成しました。\n';
    }

    ui.alert(
      '完了',
      '動画審査用採点表ファイルを ' + result.files.length + ' 件生成しました。\n\n' +
      '【生成ファイル】\n' + fileList +
      newSheetInfo +
      '\n会場フォルダに保存されています。',
      ui.ButtonSet.OK
    );
  } catch (e) {
    ui.alert('エラー', e.message, ui.ButtonSet.OK);
    Logger.log('runGenerateVideoScoringTables エラー: ' + e.message + '\n' + e.stack);
  }
}

/**
 * 動画審査用採点用紙を生成するエントリポイント。
 *
 * 30_動画_審査員用採点用紙を審査員ごとにコピーし、
 * 動画審査参加者ごとにシートを作成して差し込みフィールドを置換する。
 * 前提: 00_設定, 01_参加者一覧, 02_審査員一覧 が設定済み
 */
function runGenerateVideoScoringPaper() {
  var ui = SpreadsheetApp.getUi();
  try {
    var confirm = ui.alert(
      '確認',
      '動画審査用採点用紙を審査員ごとに生成します。\n' +
      '（01_参加者一覧の動画審査参加者が対象）\n' +
      '同名のファイルが既に存在する場合は上書きされます。\n\n' +
      '実行しますか？',
      ui.ButtonSet.OK_CANCEL
    );
    if (confirm !== ui.Button.OK) return;

    assertEnvironment();
    showProgress('動画審査用採点用紙を生成しています…');
    var result = generateVideoScoringPaper();

    var fileList = '';
    for (var i = 0; i < result.files.length; i++) {
      fileList += '・' + result.files[i].name + '\n';
    }

    ui.alert(
      '完了',
      '動画審査用採点用紙を ' + result.files.length + ' 件生成しました。\n\n' +
      '【生成ファイル】\n' + fileList + '\n' +
      'このファイルと同じフォルダに保存されています。',
      ui.ButtonSet.OK
    );
  } catch (e) {
    ui.alert('エラー', e.message, ui.ButtonSet.OK);
    Logger.log('runGenerateVideoScoringPaper エラー: ' + e.message + '\n' + e.stack);
  }
}

/**
 * 表彰状データを更新するエントリポイント。
 *
 * 05_採点ファイル一覧に記録された各採点ファイルの「順位順」シートから
 * 受賞者データを取得し、06_表彰状データに集約転記する。
 * 前提: 採点表を生成済み、各ファイルで賞の入力が完了していること
 */
function updateCertificateData() {
  var ui = SpreadsheetApp.getUi();
  try {
    var confirm = ui.alert(
      '確認',
      '全採点ファイルから受賞者データを収集し、\n' +
      '06_表彰状データに転記します。\n\n' +
      '※ 全コースの賞入力が完了してから実行してください。\n' +
      '※ 06_表彰状データの既存データは全て上書きされます。\n\n' +
      '実行しますか？',
      ui.ButtonSet.OK_CANCEL
    );
    if (confirm !== ui.Button.OK) return;

    assertEnvironment();
    showProgress('表彰状データを更新しています…');
    var result = collectScoringResults();

    ui.alert(
      '完了',
      '表彰状データを更新しました。\n\n' +
      '【集計結果】\n' +
      '・処理ファイル数: ' + result.fileCount + '\n' +
      '・受賞者数: ' + result.awardCount + '\n' +
      (result.skippedFiles.length > 0
        ? '\n【スキップされたファイル】\n' +
          result.skippedFiles.join('\n') + '\n'
        : '') +
      '\n06_表彰状データシートを確認してください。',
      ui.ButtonSet.OK
    );
  } catch (e) {
    ui.alert('エラー', e.message, ui.ButtonSet.OK);
    Logger.log('updateCertificateData エラー: ' + e.message + '\n' + e.stack);
  }
}

/**
 * ⑦ 賞状ファイル（Google Docs）を生成する
 *
 * 01_参加者一覧の全参加者について、TEMPLATE_表彰状をコピーして
 * 差し込みフィールドを置換し、1ファイルに全参加者分の賞状を生成する。
 */
function generateCertificatePDF() {
  var ui = SpreadsheetApp.getUi();
  try {
    var confirm = ui.alert(
      '確認',
      '賞状ファイル（通常・当日用）を生成します。\n' +
      '（01_参加者一覧の全参加者が対象）\n' +
      '同名のファイルが既に存在する場合は上書きされます。\n\n' +
      '人数が多い場合は数分かかります。処理中は画面を触らずお待ちください。\n\n' +
      '実行しますか？',
      ui.ButtonSet.OK_CANCEL
    );
    if (confirm !== ui.Button.OK) return;

    assertEnvironment();
    showProgress('賞状ファイルを生成しています…');

    var result = generateCertificateDocsInternal_();

    ui.alert(
      '完了',
      '賞状ファイルを生成しました。\n\n' +
      '【生成ファイル】\n' +
      '・' + result.fileName + '\n' +
      '・参加者数: ' + result.participantCount + '名\n\n' +
      'このファイルと同じフォルダに保存されています。\n\n' +
      '【次のステップ】\n' +
      '1. 生成されたファイルを開く\n' +
      '2. 印刷して当日使用\n' +
      '3. 当日、賞が決定したら「賞名」を入力して再印刷',
      ui.ButtonSet.OK
    );
  } catch (e) {
    ui.alert('エラー', buildCertificateErrorMessage_(e), ui.ButtonSet.OK);
    Logger.log('generateCertificatePDF エラー: ' + e.message + '\n' + e.stack);
  }
}

/**
 * 演奏順・賞名なしの賞状ファイル（Google Docs）を生成するエントリポイント。
 *
 * 01_参加者一覧の全参加者について、03_タイムテーブルの演奏順に並べ替え、
 * 19_表彰状_賞名なしをコピーして差し込む（賞名は空欄のまま）。
 * 事前に印刷しておき、当日は賞名だけを差し込んで再印刷する運用。
 * 演奏順が引けなかった参加者は末尾にまとめて生成し、完了ダイアログで知らせる。
 */
function runGenerateCertificateInPerformanceOrder() {
  var ui = SpreadsheetApp.getUi();
  try {
    var confirm = ui.alert(
      '確認',
      '演奏順・賞名なしの賞状ファイル（事前印刷用）を生成します。\n' +
      '（01_参加者一覧の全参加者が対象、03_タイムテーブルの演奏順で並びます）\n' +
      '賞名は空欄のまま生成されます（当日、賞が決まってから差し込みます）。\n' +
      '同名のファイルが既に存在する場合は上書きされます。\n\n' +
      '人数が多い場合は数分かかります。処理中は画面を触らずお待ちください。\n\n' +
      '実行しますか？',
      ui.ButtonSet.OK_CANCEL
    );
    if (confirm !== ui.Button.OK) return;

    assertEnvironment();
    showProgress('賞状ファイルを生成しています（演奏順・賞名なし）…');

    var result = generateCertificateDocsInPerformanceOrder_();

    // 演奏順が確認できなかった参加者がいる場合は、完了ダイアログより先に
    // 単独の「要確認」アラートを出す（完了の安心感で読み飛ばされるのを防ぐため）。
    if (result.unmatchedParticipants && result.unmatchedParticipants.length > 0) {
      var unmatchedList = result.unmatchedParticipants.map(function(p) {
        return '・' + p.receptionNo + ' ' + p.name;
      }).join('\n');

      ui.alert(
        '要確認：演奏順が確認できなかった参加者がいます',
        '対象: ' + result.unmatchedParticipants.length + '名\n\n' +
        unmatchedList + '\n\n' +
        'この方たちは生成には含まれていますが、演奏順が確認できなかったため\n' +
        'ファイルの末尾に配置されています（落としてはいません）。\n\n' +
        '03_タイムテーブルに該当する演奏順の記載があるか確認してください。\n' +
        '確認しないまま当日を迎えると、その方の賞状だけ順番が合わない状態になります。',
        ui.ButtonSet.OK
      );
    }

    ui.alert(
      '完了',
      '賞状ファイル（演奏順・賞名なし）を生成しました。\n\n' +
      '【生成ファイル】\n' +
      '・' + result.fileName + '\n' +
      '・参加者数: ' + result.participantCount + '名\n\n' +
      'このファイルと同じフォルダに保存されています。\n\n' +
      '【次のステップ】\n' +
      '1. 生成されたファイルを開いて試し刷りを1枚する\n' +
      '2. 18_表彰状で刷ったものと重ねて位置ズレを確認\n' +
      '3. 問題なければ演奏順に印刷して当日使用\n' +
      '4. 当日、賞が決まったら「02_表彰状_賞名のみ」の該当ページを開く\n' +
      '5. 事前に刷った賞状からその賞の人の紙を選び、コースと氏名を確認する\n' +
      '6. プリンターにセットして印刷する（賞ごとに4〜6を繰り返す）',
      ui.ButtonSet.OK
    );
  } catch (e) {
    ui.alert('エラー', buildCertificateErrorMessage_(e), ui.ButtonSet.OK);
    Logger.log('runGenerateCertificateInPerformanceOrder エラー: ' + e.message + '\n' + e.stack);
  }
}

// ===========================================================================
// 受賞発表（読み上げ用の紙／受賞者一覧）
// ===========================================================================

/**
 * 受賞発表の読み上げ用の紙（10_受賞発表_読み上げ用）を作るエントリポイント。
 *
 * 06_表彰状データ と 03_タイムテーブルの演奏順から、コースごと・賞ごとに
 * 演奏番号＋氏名を並べた読み上げ用の紙を作る（同じ賞の中は必ず演奏順）。
 * 前提: 06_表彰状データ が作成済み（先に「賞状｜表彰状データを更新」を実行）
 */
function runGenerateAwardAnnouncementReading() {
  var ui = SpreadsheetApp.getUi();
  try {
    // 押し忘れ防止: 確定賞を入力したのに表彰状データの更新を忘れていると
    // 06_表彰状データが古いまま読み上げ紙が空になるため、ここで必ず確認する。
    var updateConfirm = ui.alert(
      '確認：表彰状データを更新してから作成しますか？',
      '受賞発表の読み上げ用の紙を作成します。\n\n' +
      '確定賞を入力したあと、まだ表彰状データを更新していない場合は\n' +
      '「はい」を選んでください（更新してから作成します）。\n' +
      '既に更新済みの場合は「いいえ」を選ぶと、今の06_表彰状データを\n' +
      'そのまま使って作成します。\n\n' +
      '（06_表彰状データが対象、03_タイムテーブルの演奏順で並びます）\n' +
      '「' + CONFIG.SHEET_NAMES.AWARD_ANNOUNCEMENT_READING + '」シートが既にある場合は内容を洗い替えます。\n\n' +
      '人数が多い場合は数分かかります。処理中は画面を触らずお待ちください。',
      ui.ButtonSet.YES_NO_CANCEL
    );
    if (updateConfirm === ui.Button.CANCEL || updateConfirm === ui.Button.CLOSE) return;

    assertEnvironment();

    var updateResult = null;
    if (updateConfirm === ui.Button.YES) {
      showProgress('表彰状データを更新しています…');
      // 中身は変えず呼び出すだけ（既存関数）。
      updateResult = collectScoringResults();
    }

    showProgress('受賞発表の読み上げ用の紙を作成しています…');

    var result = generateAwardAnnouncementReadingInternal_();

    // 演奏順が確認できなかった受賞者がいる場合は、完了ダイアログより先に
    // 単独の「要確認」アラートを出す（賞状の演奏順印刷と同じ作法）。
    if (result.unmatchedParticipants && result.unmatchedParticipants.length > 0) {
      var unmatchedList = result.unmatchedParticipants.map(function(p) {
        return '・' + p.receptionNo + ' ' + p.name;
      }).join('\n');

      ui.alert(
        '要確認：演奏順が確認できなかった受賞者がいます',
        '対象: ' + result.unmatchedParticipants.length + '名\n\n' +
        unmatchedList + '\n\n' +
        'この方たちはシート末尾の「要確認」欄にまとめています（落としてはいません）。\n' +
        '通常の並びには入れていないため、演奏順を確認してから読み上げ順を決めてください。\n\n' +
        '03_タイムテーブルに該当する演奏順の記載があるか確認してください。',
        ui.ButtonSet.OK
      );
    }

    var updateResultMsg = updateResult
      ? '【表彰状データの更新結果】\n' +
        '・処理ファイル数: ' + updateResult.fileCount + '\n' +
        '・受賞者数: ' + updateResult.awardCount + '\n' +
        (updateResult.skippedFiles.length > 0
          ? '・スキップされたファイル:\n' + updateResult.skippedFiles.join('\n') + '\n'
          : '') +
        '\n'
      : '';

    ui.alert(
      '完了',
      '受賞発表の読み上げ用の紙を作成しました。\n\n' +
      updateResultMsg +
      '【出力先】\n' +
      '・' + result.sheetName + ' シート\n' +
      '・受賞者数: ' + result.awardCount + '名\n\n' +
      '【次のステップ】\n' +
      '1. ' + result.sheetName + ' シートを開いて内容を確認する\n' +
      '2. 印刷プレビューで各コースが途中で切れていないか必ず確認する\n' +
      '　（Google Apps Scriptではスプレッドシートの改ページ位置を制御できないため、\n' +
      '　　空行と罫線で割れにくくしていますが、完全には防げません）\n' +
      '3. 問題なければ印刷して当日使用',
      ui.ButtonSet.OK
    );
  } catch (e) {
    ui.alert('エラー', buildAwardAnnouncementErrorMessage_(e), ui.ButtonSet.OK);
    Logger.log('runGenerateAwardAnnouncementReading エラー: ' + e.message + '\n' + e.stack);
  }
}

/**
 * 受賞者一覧（11_受賞者一覧）を作るエントリポイント。
 *
 * 06_表彰状データ と 03_タイムテーブルの演奏順から、
 * 演奏番号／氏名／部門／コース／賞 の一覧を作る（順位は出さない）。
 * 前提: 06_表彰状データ が作成済み（先に「賞状｜表彰状データを更新」を実行）
 */
function runGenerateAwardList() {
  var ui = SpreadsheetApp.getUi();
  try {
    // 押し忘れ防止: 確定賞を入力したのに表彰状データの更新を忘れていると
    // 06_表彰状データが古いまま受賞者一覧が空になるため、ここで必ず確認する。
    var updateConfirm = ui.alert(
      '確認：表彰状データを更新してから作成しますか？',
      '受賞者一覧を作成します。\n\n' +
      '確定賞を入力したあと、まだ表彰状データを更新していない場合は\n' +
      '「はい」を選んでください（更新してから作成します）。\n' +
      '既に更新済みの場合は「いいえ」を選ぶと、今の06_表彰状データを\n' +
      'そのまま使って作成します。\n\n' +
      '（06_表彰状データが対象。演奏番号／氏名／部門／コース／賞の一覧です。順位は出しません）\n' +
      '「' + CONFIG.SHEET_NAMES.AWARD_LIST + '」シートが既にある場合は内容を洗い替えます。\n\n' +
      '人数が多い場合は数分かかります。処理中は画面を触らずお待ちください。',
      ui.ButtonSet.YES_NO_CANCEL
    );
    if (updateConfirm === ui.Button.CANCEL || updateConfirm === ui.Button.CLOSE) return;

    assertEnvironment();

    var updateResult = null;
    if (updateConfirm === ui.Button.YES) {
      showProgress('表彰状データを更新しています…');
      // 中身は変えず呼び出すだけ（既存関数）。
      updateResult = collectScoringResults();
    }

    showProgress('受賞者一覧を作成しています…');

    var result = generateAwardListInternal_();

    if (result.unmatchedParticipants && result.unmatchedParticipants.length > 0) {
      var unmatchedList = result.unmatchedParticipants.map(function(p) {
        return '・' + p.receptionNo + ' ' + p.name;
      }).join('\n');

      ui.alert(
        '要確認：演奏順が確認できなかった受賞者がいます',
        '対象: ' + result.unmatchedParticipants.length + '名\n\n' +
        unmatchedList + '\n\n' +
        'この方たちは一覧には含まれていますが、演奏番号列が「(不明)」になっています（落としてはいません）。\n' +
        '03_タイムテーブルに該当する演奏順の記載があるか確認してください。',
        ui.ButtonSet.OK
      );
    }

    var updateResultMsg = updateResult
      ? '【表彰状データの更新結果】\n' +
        '・処理ファイル数: ' + updateResult.fileCount + '\n' +
        '・受賞者数: ' + updateResult.awardCount + '\n' +
        (updateResult.skippedFiles.length > 0
          ? '・スキップされたファイル:\n' + updateResult.skippedFiles.join('\n') + '\n'
          : '') +
        '\n'
      : '';

    ui.alert(
      '完了',
      '受賞者一覧を作成しました。\n\n' +
      updateResultMsg +
      '【出力先】\n' +
      '・' + result.sheetName + ' シート\n' +
      '・受賞者数: ' + result.awardCount + '名\n\n' +
      '【次のステップ】\n' +
      '1. ' + result.sheetName + ' シートを開いて内容を確認する',
      ui.ButtonSet.OK
    );
  } catch (e) {
    ui.alert('エラー', buildAwardAnnouncementErrorMessage_(e), ui.ButtonSet.OK);
    Logger.log('runGenerateAwardList エラー: ' + e.message + '\n' + e.stack);
  }
}

/**
 * 動画審査用賞状ファイル（Google Docs）を生成する
 *
 * 01_参加者一覧の動画審査参加者について、31_動画_表彰状をコピーして
 * 差し込みフィールドを置換し、1ファイルに全参加者分の賞状を生成する。
 *
 * 【通常の賞状生成との違い】
 * - テンプレート: 31_動画_表彰状
 * - 対象: 動画審査の参加者のみ
 */
function generateVideoCertificatePDF() {
  var ui = SpreadsheetApp.getUi();
  try {
    var confirm = ui.alert(
      '確認',
      '動画審査用賞状ファイルを生成します。\n' +
      '（01_参加者一覧の動画審査参加者が対象）\n' +
      '同名のファイルが既に存在する場合は上書きされます。\n\n' +
      '実行しますか？',
      ui.ButtonSet.OK_CANCEL
    );
    if (confirm !== ui.Button.OK) return;

    assertEnvironment();
    showProgress('動画審査用賞状ファイルを生成しています…');

    var result = generateVideoCertificateDocsInternal_();

    ui.alert(
      '完了',
      '動画審査用賞状ファイルを生成しました。\n\n' +
      '【生成ファイル】\n' +
      '・' + result.fileName + '\n' +
      '・参加者数: ' + result.participantCount + '名\n\n' +
      'このファイルと同じフォルダに保存されています。\n\n' +
      '【次のステップ】\n' +
      '1. 生成されたファイルを開く\n' +
      '2. 印刷して当日使用\n' +
      '3. 当日、賞が決定したら「賞名」を入力して再印刷',
      ui.ButtonSet.OK
    );
  } catch (e) {
    ui.alert('エラー', e.message, ui.ButtonSet.OK);
    Logger.log('generateVideoCertificatePDF エラー: ' + e.message + '\n' + e.stack);
  }
}

// ===========================================================================
// 動画審査指導者宛送付状
// ===========================================================================

/**
 * 動画審査指導者宛送付状を生成するエントリポイント。
 *
 * TEMPLATE_動画審査指導者宛_送付状を指導者ごとにコピーし、
 * 差し込みフィールドを置換して送付状を生成する。
 * 前提: 00_設定, 08_生徒・指導者紐付け一覧 が設定済み
 */
function runGenerateVideoInstructorCoverLetters() {
  var ui = SpreadsheetApp.getUi();
  try {
    var confirm = ui.alert(
      '確認',
      '動画審査指導者宛送付状を指導者ごとに生成します。\n\n' +
      '【データ取得元】\n' +
      '・08_生徒・指導者紐付け一覧\n\n' +
      '【差し込み項目】\n' +
      '・大会回数（運営DB > 大会マスタ）\n' +
      '・審査回数（00_設定）\n' +
      '・指導者名\n' +
      '・受賞者一覧（生徒名、動画受付番号、賞名）\n\n' +
      '※ 賞名は現時点で「賞名」固定です。後で手修正してください。\n' +
      '※ 同名のファイルが既に存在する場合は上書きされます。\n\n' +
      '実行しますか？',
      ui.ButtonSet.OK_CANCEL
    );
    if (confirm !== ui.Button.OK) return;

    showProgress('動画審査指導者宛送付状を生成しています…');
    var result = generateVideoInstructorCoverLetters();

    var fileList = '';
    for (var i = 0; i < result.files.length; i++) {
      var f = result.files[i];
      fileList += '・' + f.name + '（' + f.studentCount + '名）\n';
    }

    ui.alert(
      '完了',
      '動画審査指導者宛送付状を ' + result.files.length + ' 件生成しました。\n\n' +
      '【生成ファイル】\n' + fileList + '\n' +
      '【生徒総数】' + result.totalStudents + '名\n\n' +
      'このファイルと同じフォルダに保存されています。\n\n' +
      '【注意】\n' +
      '賞名は「賞名」固定で出力されています。\n' +
      '各ファイルを開いて、正しい賞名に修正してください。',
      ui.ButtonSet.OK
    );
  } catch (e) {
    ui.alert('エラー', e.message, ui.ButtonSet.OK);
    Logger.log('runGenerateVideoInstructorCoverLetters エラー: ' + e.message + '\n' + e.stack);
  }
}

// ===========================================================================
// ヘルパー関数
// ===========================================================================

/**
 * 賞状生成のエラーメッセージに、現場向けの対処案内を付け足す。
 *
 * 会場名未設定・テンプレート未検出のような想定内エラーは e.message が既に
 * 具体的な対処法を含んでいるが、想定外の例外（プロパティ未定義など）は
 * 技術的なメッセージがそのまま出てしまい、当日現場では判断できない。
 * そのため、どちらの場合でも末尾に共通の案内を必ず添える。
 *
 * @param {Error} e
 * @returns {string}
 * @private
 */
function buildCertificateErrorMessage_(e) {
  return (e && e.message ? e.message : String(e)) +
    '\n\n━━━━━━━━━━━━━━━━━━━━━━━━━━\n' +
    '解決しない場合は操作を止めて、開発担当に連絡してください。\n' +
    '途中まで作られたファイルが会場フォルダに残っている可能性があります。' +
    '連絡の際は生成中だったファイル名も伝えてください。';
}

/**
 * 04_表示順マスタの内容をプレビュー用に取得する。
 *
 * @returns {{courses: Array.<{division: string, category: string, course: string}>, participantCount: number}}
 * @private
 */
function getDisplayOrderPreview_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var displayOrderSheet = ss.getSheetByName(CONFIG.SHEET_NAMES.DISPLAY_ORDER_MASTER);
  var participantSheet = ss.getSheetByName(CONFIG.SHEET_NAMES.PARTICIPANTS);

  var courses = [];
  var participantCount = 0;

  // 04_表示順マスタからコース一覧を取得（E列=表示順でソート済み想定）
  if (displayOrderSheet) {
    var lastRow = displayOrderSheet.getLastRow();
    if (lastRow >= 2) {
      var data = displayOrderSheet.getRange(2, 1, lastRow - 1, 5).getValues();
      // E列（表示順）でソート
      data.sort(function(a, b) {
        var orderA = a[4] || 9999;
        var orderB = b[4] || 9999;
        return orderA - orderB;
      });
      for (var i = 0; i < data.length; i++) {
        var row = data[i];
        var division = String(row[0] || '').trim();
        var category = String(row[1] || '').trim();
        var course = String(row[2] || '').trim();
        var order = row[4];
        if (division && course && order) {
          courses.push({
            division: division,
            category: category,
            course: course,
          });
        }
      }
    }
  }

  // 01_参加者一覧から参加者数を取得
  if (participantSheet) {
    var pLastRow = participantSheet.getLastRow();
    if (pLastRow >= 2) {
      participantCount = pLastRow - 1;
    }
  }

  return {
    courses: courses,
    participantCount: participantCount,
  };
}

/**
 * 時刻値を HH:MM 形式の文字列に変換する。
 * Date オブジェクト、文字列、数値（Excel シリアル値）に対応。
 *
 * @param {*} value 時刻値
 * @returns {string} HH:MM 形式の文字列
 * @private
 */
function formatTimeForDisplay_(value) {
  if (!value) return '';

  // Date オブジェクトの場合
  if (typeof value === 'object' && typeof value.getHours === 'function') {
    var h = value.getHours();
    var m = value.getMinutes();
    return String(h).padStart(2, '0') + ':' + String(m).padStart(2, '0');
  }

  // 文字列の場合（既に HH:MM 形式など）
  var s = String(value).trim();
  var match = s.match(/^(\d{1,2}):(\d{2})(?::\d{2})?$/);
  if (match) {
    return String(parseInt(match[1], 10)).padStart(2, '0') + ':' + match[2];
  }

  // 数値の場合（Excel シリアル値）
  if (typeof value === 'number' && value < 1) {
    var totalMinutes = Math.round(value * 24 * 60);
    var hours = Math.floor(totalMinutes / 60) % 24;
    var mins = totalMinutes % 60;
    return String(hours).padStart(2, '0') + ':' + String(mins).padStart(2, '0');
  }

  return String(value);
}
