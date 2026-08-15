/**
 * 申込完了メール（フォーム送信時）
 * トリガーは Common.js の onFormSubmit から呼ばれる想定（採番の後でシート上の受付番号を参照できるようマージする）
 */
function sendApplicationCompleteEmailOnFormSubmit_(e) {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const settingSheet = ss.getSheetByName('設定');
    if (!settingSheet) {
      throw new Error('「設定」シートが見つかりません。');
    }

    // A列キー優先（00_申し込み管理シートの設定）、無ければ従来の B7/B8
    let docId = getSettingValue_(settingSheet, '50_申込完了｜自動応答メール本文ファイルID');
    if (!docId) docId = String(settingSheet.getRange('B7').getValue() || '').trim();
    docId = parseGoogleDocIdFromSetting_(docId) || docId;
    let subject = getSettingValue_(settingSheet, '自動応答メール件名（申し込み時）');
    if (!subject) subject = String(settingSheet.getRange('B8').getValue() || '').trim();
  
    const values = buildMergedValuesForEmail_(e);
  
    const to = getValue_(values, 'メールアドレス');
    if (!to) {
      throw new Error('送信先メールアドレスが取得できません。項目名「メールアドレス」を確認してください。');
    }
  
    let body = DocumentApp.openById(docId).getBody().getText();
  
    const leaderInfo = buildLeaderInfo_(values);
    const participantInfo = buildParticipantBlocks_(values);
    const movieNoLine = buildMovieNoLine_(values);
  
    const replacements = {
      '指導者情報': leaderInfo,
      '参加内容一覧': participantInfo,
      '受付番号': getValue_(values, '受付番号'),
      '動画受付番号行': movieNoLine
    };
  
    for (const key in replacements) {
      const pattern = new RegExp('{{' + escapeRegExp_(key) + '}}', 'g');
      body = body.replace(pattern, replacements[key]);
    }

    // 受信者に表示される送信者名（Gmail の「名前」欄）。実際の送信元アカウントはスクリプト実行ユーザー。
    const MAIL_SENDER_DISPLAY_NAME = 'ミューズ事務局';

    // ---------- Bcc（本番までオフ） ----------
    // 入力する場所: 下の BCC_MAIL_ADDRESS_1 / BCC_MAIL_ADDRESS_2 にメールアドレス（文字列）を入れる。
    // 本番で Bcc を有効にする: USE_BCC_ON_SEND を true に変更（false の間は Bcc しません＝コメントアウトと同じ運用）。
    const BCC_MAIL_ADDRESS_1 = 'yohaku.office2025@gmail.com';
    const BCC_MAIL_ADDRESS_2 = '';
    const USE_BCC_ON_SEND = true; // 本番: true

    const sendOptions = {
      name: MAIL_SENDER_DISPLAY_NAME
    };
    if (USE_BCC_ON_SEND) {
      const bccList = [BCC_MAIL_ADDRESS_1, BCC_MAIL_ADDRESS_2]
        .map(function (a) { return String(a || '').trim(); })
        .filter(function (a) { return a; });
      if (bccList.length) {
        sendOptions.bcc = bccList.join(',');
      }
    }

    GmailApp.sendEmail(to, subject, body, sendOptions);
  }

  /**
   * メール本文の材料は「Form回答_正本」の1行だけから作る。
   *
   * かつては e.namedValues（フォームの生回答）に正本行を上書きマージしていたが、
   * 空セルはスキップする実装だったため、振り替えで空のままになった正本の c.* 等に
   * 生回答の c.*（意味が違う同名列）が残り、参加内容が二重に出ていた（2026-08-13 修正）。
   * 生回答は一切混ぜない。正本行が取れないときは送信せず例外にする。
   */
  function buildMergedValuesForEmail_(e) {
    var resolved = null;
    if (typeof resolveCanonicalSourceRowForFollowup_ === 'function') {
      resolved = resolveCanonicalSourceRowForFollowup_(e);
    }
    if (!resolved || !resolved.sheet || !(resolved.row > 1)) {
      throw new Error('正本（Form回答_正本）の対象行を特定できませんでした。メール本文を組み立てられないため送信を中止します。');
    }

    var sheet = resolved.sheet;
    var row = resolved.row;
    var lastCol = sheet.getLastColumn();
    if (!lastCol) {
      throw new Error('正本シートに列がありません: ' + sheet.getName());
    }

    var headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
    var rowVals = sheet.getRange(row, 1, 1, lastCol).getValues()[0];
    var tz = null;
    try {
      tz = Session.getScriptTimeZone();
    } catch (tzErr) {
      tz = 'Asia/Tokyo';
    }

    var values = {};
    for (var i = 0; i < lastCol && i < headers.length; i++) {
      var key = String(headers[i] || '').trim();
      if (!key) continue;
      var v = rowVals[i];
      if (v === '' || v === null || v === undefined) continue;

      var cellStr = '';
      if (key.indexOf('演奏時間') >= 0 && typeof durationLikeToDisplayString_ === 'function') {
        cellStr = durationLikeToDisplayString_(v);
      } else if (key.indexOf('電話番号') >= 0 && typeof normalizePhoneDigitsLeadingZero_ === 'function') {
        // 既存行がセルの都合で数値化していても、読み出し側で先頭0を補う
        cellStr = normalizePhoneDigitsLeadingZero_(v);
      } else if (v instanceof Date) {
        cellStr = Utilities.formatDate(v, tz, 'yyyy/MM/dd HH:mm:ss');
      } else {
        cellStr = String(v).trim();
      }
      if (!cellStr) continue;
      values[key] = [cellStr];
    }
    return values;
  }
  
  function buildLeaderInfo_(values) {
    const lines = [];
  
    const fullName = joinWithSpace_(
      getValue_(values, '性（漢字）'),
      getValue_(values, '名（漢字）')
    );
    const fullKana = joinWithSpace_(
      getValue_(values, 'セイ（フリガナ）'),
      getValue_(values, 'メイ（フリガナ）')
    );
  
    addLineIfValue_(lines, 'お名前', fullName);
    addLineIfValue_(lines, 'フリガナ', fullKana);
    addLineIfValue_(lines, '電話番号', getValue_(values, '電話番号（ハイフンなし）'));
    addLineIfValue_(lines, '郵便番号', getValue_(values, '郵便番号（ハイフンなし・7桁）'));
    addLineIfValue_(lines, '住所', getValue_(values, '住所（都道府県から）'));
    addLineIfValue_(lines, 'メールアドレス', getValue_(values, 'メールアドレス'));
  
    return lines.join('\n');
  }
  
  function buildParticipantBlocks_(values) {
    const blocks = [];
  
    const defs = [
      {
        key: 'a',
        title: '参加内容1',
        checkFields: ['a.コース', 'a.性（漢字）', 'a.名（漢字）'],
        fields: [
          ['参加種別', 'a.参加種別'],
          ['会場', 'a.参加会場'],
          ['学年', 'a.学年'],
          ['コース', 'a.コース'],
          ['お名前', null, ['a.性（漢字）', 'a.名（漢字）']],
          ['フリガナ', null, ['a.セイ（フリガナ）', 'a.メイ（フリガナ）']],
          ['生年月日', 'a.生年月日（8桁）'],
          ['電話番号', 'a.電話番号（ハイフンなし）'],
          ['郵便番号', 'a.郵便番号（ハイフンなし・7桁）'],
          ['住所', 'a.住所（都道府県から）']
        ]
      },
      {
        key: 'b',
        title: '参加内容2',
        checkFields: ['b.コース', 'b.曲名', 'b.性（漢字）', 'b.名（漢字）'],
        fields: [
          ['参加種別', 'b.参加種別'],
          ['会場', 'b.参加会場'],
          ['学年', 'b.学年'],
          ['コース', 'b.コース'],
          ['曲名', 'b.曲名'],
          ['作曲者', 'b.作曲者'],
          ['演奏時間', 'b.演奏時間（分:秒）'],
          ['お名前', null, ['b.性（漢字）', 'b.名（漢字）']],
          ['フリガナ', null, ['b.セイ（フリガナ）', 'b.メイ（フリガナ）']],
          ['生年月日', 'b.生年月日（8桁）'],
          ['電話番号', 'b.電話番号（ハイフンなし）'],
          ['郵便番号', 'b.郵便番号（ハイフンなし・7桁）'],
          ['住所', 'b.住所（都道府県から）']
        ]
      },
      {
        key: 'c',
        title: '参加内容3',
        checkFields: ['c.コース', 'c.曲目', 'c.性（漢字）', 'c.名（漢字）'],
        fields: [
          ['会場', 'c.参加会場'],
          ['学年', 'c.学年'],
          ['コース', 'c.コース'],
          ['曲目', 'c.曲目'],
          ['作曲者', 'c.作曲者'],
          ['演奏時間', 'c.演奏時間（分:秒）'],
          ['お名前', null, ['c.性（漢字）', 'c.名（漢字）']],
          ['フリガナ', null, ['c.セイ（フリガナ）', 'c.メイ（フリガナ）']],
          ['生年月日', 'c.生年月日（YYYYMMDD）'],
          ['電話番号', 'c.電話番号（ハイフンなし）'],
          ['郵便番号', 'c.郵便番号（ハイフンなし・7桁）'],
          ['住所', 'c.住所（都道府県から）']
        ]
      },
      {
        key: 'd',
        title: '参加内容4',
        checkFields: ['d.コース', 'd.性（漢字）', 'd.名（漢字）', 'd.動画審査時期'],
        fields: [
          ['参加種別', 'd.参加種別'],
          ['学年', 'd.学年'],
          ['コース', 'd.コース'],
          ['動画審査時期', 'd.動画審査時期'],
          ['お名前', null, ['d.性（漢字）', 'd.名（漢字）']],
          ['フリガナ', null, ['d.セイ（フリガナ）', 'd.メイ（フリガナ）']],
          ['生年月日', 'd.生年月日（YYYYMMDD）'],
          ['電話番号', 'd.電話番号（ハイフンなし）'],
          ['郵便番号', 'd.郵便番号（ハイフンなし・7桁）'],
          ['住所', 'd.住所（都道府県から）']
        ]
      },
      {
        key: 'e',
        title: '参加内容5',
        checkFields: ['e.コース', 'e.曲目', 'e.性（漢字）', 'e.名（漢字）', 'e.動画審査時期'],
        fields: [
          ['参加種別', 'e.参加種別'],
          ['学年', 'e.学年'],
          ['コース', 'e.コース'],
          ['曲目', 'e.曲目'],
          ['作曲者', 'e.作曲者'],
          ['演奏時間', 'e.演奏時間（分:秒）'],
          ['動画審査時期', 'e.動画審査時期'],
          ['お名前', null, ['e.性（漢字）', 'e.名（漢字）']],
          ['フリガナ', null, ['e.セイ（フリガナ）', 'e.メイ（フリガナ）']],
          ['生年月日', 'e.生年月日（YYYYMMDD）'],
          ['電話番号', 'e.電話番号（ハイフンなし）'],
          ['郵便番号', 'e.郵便番号（ハイフンなし・7桁）'],
          ['住所', 'e.住所（都道府県から）']
        ]
      }
    ];
  
    defs.forEach(def => {
      if (!hasAnyValue_(values, def.checkFields)) return;
  
      const lines = [];
  
      def.fields.forEach(field => {
        const label = field[0];
        const key = field[1];
        const pairKeys = field[2];
  
        if (pairKeys) {
          const joined = joinWithSpace_(
            getValue_(values, pairKeys[0]),
            getValue_(values, pairKeys[1])
          );
          addLineIfValue_(lines, label, joined);
        } else {
          let val = getValue_(values, key);
          if (key && key.indexOf('演奏時間') >= 0 && typeof durationLikeToDisplayString_ === 'function') {
            val = durationLikeToDisplayString_(val);
          }
          addLineIfValue_(lines, label, val);
        }
      });
  
      blocks.push(lines.join('\n'));
    });
  
    const parts = [];
    const divisionForMail = stripDivisionBracketPrefix_(
      getValue_(values, '参加部門（選択）')
    );
    if (divisionForMail) {
      parts.push('審査部門：' + divisionForMail);
    }
    if (blocks.length) {
      parts.push(blocks.join('\n\n'));
    } else {
      parts.push('参加内容はありません。');
    }
    return parts.join('\n');
  }
  
  function buildMovieNoLine_(values) {
    const movieNo = getValue_(values, '動画受付番号');
    return movieNo ? '動画受付番号：' + movieNo : '';
  }
  
  function getValue_(values, key) {
    return values[key] && values[key][0] ? String(values[key][0]).trim() : '';
  }
  
  function hasAnyValue_(values, keys) {
    return keys.some(key => getValue_(values, key) !== '');
  }
  
  function addLineIfValue_(lines, label, value) {
    if (value !== '') {
      lines.push(label + '：' + value);
    }
  }
  
  function joinWithSpace_(v1, v2) {
    return [v1, v2].filter(v => v && v !== '').join(' ');
  }
  
  function escapeRegExp_(text) {
    return String(text).replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  }

  /**
   * 参加部門の先頭 【a】〜【i】 等をメール表示から除く
   */
  function stripDivisionBracketPrefix_(text) {
    return String(text || '')
      .trim()
      .replace(/^【[A-Za-z0-9]+】\s*/, '');
  }

/**
 * 設定セル（共有 URL または純 ID）から Google ドキュメントのファイル ID を取り出す。
 * @param {string} raw
 * @returns {string}
 */
function parseGoogleDocIdFromSetting_(raw) {
  const s = String(raw || '').trim();
  if (!s) return '';
  const m = s.match(/\/document\/d\/([a-zA-Z0-9_-]+)/i);
  if (m) return m[1];
  if (!/[\/]/.test(s) && /^[a-zA-Z0-9_-]+$/.test(s)) return s;
  return '';
}