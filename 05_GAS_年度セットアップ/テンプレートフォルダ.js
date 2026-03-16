/*************************************************
 * 00_新年度セットアップ管理
 * 年度フォルダ・テンプレートファイル自動作成
 *************************************************/

const SHEET_SETTINGS = '設定';
const SHEET_MASTER = '作成マスタ';

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('初期セットアップ')
    .addItem('テンプレートフォルダのコピー', 'runYearSetup')
    .addToUi();
}

function runYearSetup() {
  // 実行前に設定チェックを行う
  validateSetup();

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const settings = getSettings_(ss);
  const masterRows = getMasterRows_(ss);
  const masterSheet = ss.getSheetByName(SHEET_MASTER);

  const rootFolder = DriveApp.getFolderById(settings.parentFolderId);
  const folderMap = {
    ROOT: rootFolder
  };
  const idMap = {}; // 各キーのIDを記録するマップ

  const unresolved = masterRows.map((row, index) => ({
    rowNumber: index + 2,
    data: row
  }));

  let safetyCounter = 0;

  while (unresolved.length > 0) {
    safetyCounter++;
    if (safetyCounter > 20) {
      throw new Error('処理が完了しませんでした。親キー不備や循環参照の可能性があります。');
    }

    let progressed = false;

    for (let i = unresolved.length - 1; i >= 0; i--) {
      const item = unresolved[i];
      const row = item.data;

      const type = normalize_(row['種別']);
      const key = normalize_(row['キー']);
      const parentKey = normalize_(row['親キー']);
      const createName = replacePlaceholders_(row['作成名'], settings);
      const sourceFileId = String(row['元ファイルID'] || '').trim();
      const copyFileName = replacePlaceholders_(row['コピー後ファイル名'], settings);

      if (!folderMap[parentKey]) {
        continue;
      }

      const parentFolder = folderMap[parentKey];

      try {
        let newId = '';
        if (type === 'FOLDER') {
          const folder = getOrCreateFolder_(parentFolder, createName);
          folderMap[key] = folder;
          newId = folder.getId();
        } else if (type === 'COPY_FILE' || type === 'COPY_FORM') {
          const copiedFile = copyFileIfNotExists_(sourceFileId, copyFileName, parentFolder);
          newId = copiedFile.id;
        } else {
          throw new Error(`未対応の種別です: ${type}`);
        }

        // IDを記録
        if (newId) {
          idMap[key] = newId;
          // 作成マスタの「コピー後ID」（7列目）に反映
          masterSheet.getRange(item.rowNumber, 7).setValue(newId);
        }

        unresolved.splice(i, 1);
        progressed = true;
      } catch (err) {
        masterSheet.getRange(item.rowNumber, 7).setValue('ERROR: ' + err.message);
        unresolved.splice(i, 1);
        progressed = true;
      }
    }

    if (!progressed) {
      const remain = unresolved.map(x => `行${x.rowNumber}:${x.data['キー']}`).join(', ');
      throw new Error('親フォルダ未解決の行があります: ' + remain);
    }
  }

  // 作成された管理用ファイル（申し込み管理・運営管理）への転記処理を実行
  const targetKeys = ['APPLY_SHEET', 'OPS_SHEET'];
  targetKeys.forEach(key => {
    if (idMap[key]) {
      setupSettingSheet_(idMap[key], idMap, settings);
    }
  });

  SpreadsheetApp.getUi().alert('テンプレートフォルダのコピーと管理ファイルへの転記が完了しました。');
}

/**
 * 指定されたファイルの「設定」シートにID類を転記する
 */
function setupSettingSheet_(fileId, idMap, settings) {
  try {
    const ss = SpreadsheetApp.openById(fileId);
    let sheet = ss.getSheetByName('設定');
    if (!sheet) {
      sheet = ss.insertSheet('設定');
    }

    // 既存のデータを取得して、特定の項目を保持する
    const range = sheet.getDataRange();
    const values = range.getValues();
    let existingJudgeId = '';

    // 「03_審査テンプレートフォルダID」という項目を探す
    for (let i = 0; i < values.length; i++) {
      if (String(values[i][0]).trim() === '03_審査テンプレートフォルダID') {
        existingJudgeId = values[i][1];
        break;
      }
    }

    // もし既存の値がなければ、今回の idMap から取得（バックアップ）
    if (!existingJudgeId) {
      existingJudgeId = idMap['JUDGE'] || '未作成';
    }

    // 転記データの準備（03_審査テンプレートフォルダID は既存の値を優先）
    const data = [
      ['項目', '設定値'],
      ['03_審査テンプレートフォルダID', existingJudgeId],
      ['10_会場審査フォルダID', idMap['VENUE'] || '未作成'],
      ['30_動画審査フォルダID', idMap['VIDEO'] || '未作成'],
      ['年度', settings.year]
    ];

    // シートの左上（A1:B5）に書き込み
    sheet.getRange(1, 1, data.length, 2).setValues(data);

  } catch (err) {
    console.error(`ファイルID(${fileId})への転記中にエラーが発生しました: ` + err.message);
  }
}

function validateSetup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const settings = getSettings_(ss);
  const masterRows = getMasterRows_(ss);

  validateRequiredSettings_(settings);
  validateMasterRows_(masterRows);
}

function getSettings_(ss) {
  const sheet = ss.getSheetByName(SHEET_SETTINGS);
  if (!sheet) {
    throw new Error(`シート「${SHEET_SETTINGS}」がありません。`);
  }

  const values = sheet.getDataRange().getValues();
  const map = {};

  for (let i = 1; i < values.length; i++) {
    const key = String(values[i][0] || '').trim();
    const value = String(values[i][1] || '').trim();
    if (key) {
      map[key] = value;
    }
  }

  return {
    parentFolderId: map['親フォルダID'] || '',
    year: map['年度'] || ''
  };
}

function getMasterRows_(ss) {
  const sheet = ss.getSheetByName(SHEET_MASTER);
  if (!sheet) {
    throw new Error(`シート「${SHEET_MASTER}」がありません。`);
  }

  const values = sheet.getDataRange().getValues();
  if (values.length < 2) {
    throw new Error(`シート「${SHEET_MASTER}」にデータがありません。`);
  }

  const headers = values[0].map(v => String(v).trim());
  const rows = [];

  for (let i = 1; i < values.length; i++) {
    const rowValues = values[i];
    const isEmpty = rowValues.every(v => String(v).trim() === '');
    if (isEmpty) continue;

    const rowObj = {};
    headers.forEach((header, idx) => {
      rowObj[header] = rowValues[idx];
    });
    rows.push(rowObj);
  }

  return rows;
}

function validateRequiredSettings_(settings) {
  if (!settings.parentFolderId) {
    throw new Error('設定シートの「親フォルダID」が未入力です。');
  }
  if (!settings.year) {
    throw new Error('設定シートの「年度」が未入力です。');
  }
}

function validateMasterRows_(rows) {
  const requiredHeaders = ['種別', 'キー', '親キー', '作成名', '元ファイルID', 'コピー後ファイル名', 'コピー後ID', '備考'];

  rows.forEach((row, idx) => {
    requiredHeaders.forEach(header => {
      if (!(header in row)) {
        throw new Error(`作成マスタの列「${header}」が見つかりません。`);
      }
    });

    const type = normalize_(row['種別']);
    const key = normalize_(row['キー']);
    const parentKey = normalize_(row['親キー']);

    if (!type) {
      throw new Error(`作成マスタ ${idx + 2}行目: 種別が空です。`);
    }
    if (!key) {
      throw new Error(`作成マスタ ${idx + 2}行目: キーが空です。`);
    }
    if (!parentKey) {
      throw new Error(`作成マスタ ${idx + 2}行目: 親キーが空です。`);
    }

    if (type === 'FOLDER') {
      if (!String(row['作成名'] || '').trim()) {
        throw new Error(`作成マスタ ${idx + 2}行目: FOLDER は作成名が必須です。`);
      }
    }

    if (type === 'COPY_FILE' || type === 'COPY_FORM') {
      if (!String(row['元ファイルID'] || '').trim()) {
        throw new Error(`作成マスタ ${idx + 2}行目: ${type} は元ファイルIDが必須です。`);
      }
      if (!String(row['コピー後ファイル名'] || '').trim()) {
        throw new Error(`作成マスタ ${idx + 2}行目: ${type} はコピー後ファイル名が必須です。`);
      }
    }
  });
}

function getOrCreateFolder_(parentFolder, folderName) {
  const folders = parentFolder.getFoldersByName(folderName);
  if (folders.hasNext()) {
    return folders.next();
  }
  return parentFolder.createFolder(folderName);
}

function copyFileIfNotExists_(sourceFileId, newFileName, destinationFolder) {
  const existingFiles = destinationFolder.getFilesByName(newFileName);
  if (existingFiles.hasNext()) {
    const existing = existingFiles.next();
    return {
      status: 'SKIP（同名ファイルあり）',
      id: existing.getId()
    };
  }

  const sourceFile = DriveApp.getFileById(sourceFileId);
  const copied = sourceFile.makeCopy(newFileName, destinationFolder);

  return {
    status: 'OK',
    id: copied.getId()
  };
}

function replacePlaceholders_(value, settings) {
  let text = String(value || '').trim();
  text = text.replace(/\{\{年度\}\}/g, settings.year);
  return text;
}

function normalize_(value) {
  return String(value || '').trim().toUpperCase();
}
