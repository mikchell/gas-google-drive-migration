const CONFIG = {
  ROOT_URL: "https://drive.google.com/drive/folders/YOUR_FOLDER_ID",
  TARGET_OWNERS: ["external-user@example.com"],
  LOG_SS_URL: "https://docs.google.com/spreadsheets/d/YOUR_SPREADSHEET_ID/edit",
  TRASH_CAN_ID: "YOUR_TRASH_FOLDER_ID",
  TIME_LIMIT_MS: 5.5 * 60 * 1000,
  BATCH_SIZE: 100,
};

// ==========================================
// フェーズ1：スキャン ＆ 抽出
// ==========================================

// 一番最初に実行してください
function startExtraction() {
  removeAllTriggers();
  const ss = SpreadsheetApp.openByUrl(CONFIG.LOG_SS_URL);
  const rootId = extractId(CONFIG.ROOT_URL);

  let rootName = "不明なフォルダ";
  try {
    rootName = DriveApp.getFolderById(rootId).getName();
  } catch (e) {
    console.warn(
      "ルートフォルダ名の取得に失敗しました。デフォルト名を使用します。",
    );
  }

  const resultSheetName = `フォルダURL変更ログ_(救出対象リスト_${rootName})`;
  const queueSheetName = `進捗管理キュー_${rootName}（後で削除する）`;

  const resultSheet = initSheet(ss, resultSheetName, [
    "ID",
    "フォルダパス",
    "オーナー",
    "新URL",
    "状況",
  ]);
  const queueSheet = initSheet(ss, queueSheetName, [
    "ID",
    "Path",
    "Status",
    "Owner",
  ]);
  queueSheet.appendRow([rootId, rootName, "未処理", ""]);

  const props = PropertiesService.getScriptProperties();
  props.deleteAllProperties();
  props.setProperty("CURRENT_RESULT_SHEET", resultSheetName);
  props.setProperty("CURRENT_QUEUE_SHEET", queueSheetName);

  console.log(`--- スキャン開始：${resultSheetName} ---`);
  executeScan();
}

function executeScan() {
  const startTime = Date.now();
  const props = PropertiesService.getScriptProperties();
  const ss = SpreadsheetApp.openByUrl(CONFIG.LOG_SS_URL);
  const resultSheet = ss.getSheetByName(
    props.getProperty("CURRENT_RESULT_SHEET"),
  );
  const queueSheet = ss.getSheetByName(
    props.getProperty("CURRENT_QUEUE_SHEET"),
  );

  if (!queueSheet) return;
  let queueData = queueSheet.getDataRange().getValues();
  let resultsBuffer = [];
  let targetIndex = queueData.findIndex(
    (row, idx) => idx > 0 && row[2] === "未処理",
  );

  if (targetIndex === -1) {
    console.log(
      "全スキャン完了。次は startRescueFromList を実行してください。",
    );
    return;
  }

  for (let i = targetIndex; i < queueData.length; i++) {
    if (Date.now() - startTime > CONFIG.TIME_LIMIT_MS) {
      saveScannerData(queueSheet, queueData, resultSheet, resultsBuffer);
      ScriptApp.newTrigger("executeScan")
        .timeBased()
        .after(60 * 1000)
        .create();
      return;
    }
    if (queueData[i][2] !== "未処理") continue;
    try {
      const result = Drive.Files.list({
        q: `'${queueData[i][0]}' in parents and mimeType = 'application/vnd.google-apps.folder' and trashed = false`,
        fields: "files(id, name, owners)",
        pageSize: 1000,
      });
      if (result.files) {
        result.files.forEach((file) => {
          const owner =
            file.owners && file.owners.length > 0
              ? file.owners[0].emailAddress
              : "不明";
          if (CONFIG.TARGET_OWNERS.includes(owner)) {
            resultsBuffer.push([
              file.id,
              queueData[i][1] + " > " + file.name,
              owner,
              "",
              "未着手",
            ]);
          }
          queueData.push([
            file.id,
            queueData[i][1] + " > " + file.name,
            "未処理",
            owner,
          ]);
        });
      }
      queueData[i][2] = "完了";
    } catch (e) {
      queueData[i][2] = "エラー";
    }
    if (i % CONFIG.BATCH_SIZE === 0)
      (saveScannerData(queueSheet, queueData, resultSheet, resultsBuffer),
        (resultsBuffer = []));
  }
  saveScannerData(queueSheet, queueData, resultSheet, resultsBuffer);
}

// ==========================================
// フェーズ2：ファイルコピー ＆ 所有権変更
// ==========================================

// フェーズ1が「全スキャン完了」になった後に実行してください。
function startRescueFromList() {
  removeAllTriggers();
  const props = PropertiesService.getScriptProperties();
  const sourceSheetName = props.getProperty("CURRENT_RESULT_SHEET");
  const rootId = extractId(CONFIG.ROOT_URL);

  let rootName = "不明なフォルダ";
  try {
    rootName = DriveApp.getFolderById(rootId).getName();
  } catch (e) {
    console.warn(
      "ルートフォルダ名の取得に失敗しました。デフォルト名を使用します。",
    );
  }

  const ss = SpreadsheetApp.openByUrl(CONFIG.LOG_SS_URL);
  const sourceSheet = ss.getSheetByName(sourceSheetName);

  if (!sourceSheet) {
    console.error(
      `出力シート「${sourceSheetName}」が見つかりません。先にstartExtractionを行ってください。`,
    );
    return;
  }

  const sourceData = sourceSheet.getDataRange().getValues();
  const timestamp = Utilities.formatDate(new Date(), "JST", "MMdd_HHmm");
  const logSheetName = `ファイルURL変更ログ_${rootName}_${timestamp}`;
  const queueSheetName = `救出進捗_(後に削除)_${timestamp}`;

  initSheet(ss, logSheetName, [
    "日時",
    "パス",
    "ファイル名",
    "旧オーナー",
    "救出オーナー",
    "状況",
  ]);
  const queueSheet = initSheet(ss, queueSheetName, [
    "ID",
    "Path",
    "Status",
    "Owner",
  ]);

  const queueItems = sourceData
    .slice(1)
    .filter((row) => row[4] === "未着手")
    .map((row) => [row[0], row[1], "未処理", row[2]]);

  if (queueItems.length > 0) {
    queueSheet.getRange(2, 1, queueItems.length, 4).setValues(queueItems);
  } else {
    console.log("処理すべきフォルダ（未着手）がありません。");
    return;
  }

  props.setProperty("LOG_SHEET_NAME", logSheetName);
  props.setProperty("RESCUE_QUEUE_SHEET", queueSheetName);
  props.setProperty("TOTAL_RESCUED", "0");

  console.log(`--- 救出開始（ソース：${sourceSheetName}） ---`);
  executeRescueProcess();
}

function executeRescueProcess() {
  const startTime = Date.now();
  const props = PropertiesService.getScriptProperties();
  const myEmail = Session.getActiveUser().getEmail();
  const ss = SpreadsheetApp.openByUrl(CONFIG.LOG_SS_URL);
  const logSheet = ss.getSheetByName(props.getProperty("LOG_SHEET_NAME"));
  const queueSheet = ss.getSheetByName(props.getProperty("RESCUE_QUEUE_SHEET"));

  if (!queueSheet || !logSheet) return;
  let data = queueSheet.getDataRange().getValues();
  let logBuffer = [];
  let totalRescued = parseInt(props.getProperty("TOTAL_RESCUED") || "0");

  let targetIndex = data.findIndex(
    (row, idx) => idx > 0 && row[2] === "未処理",
  );
  if (targetIndex === -1) {
    console.log(
      `フェーズ2完了。合計救出: ${totalRescued}件。最後に runMigrationFromList を実行してください。`,
    );
    removeAllTriggers();
    return;
  }

  for (let i = targetIndex; i < data.length; i++) {
    if (Date.now() - startTime > CONFIG.TIME_LIMIT_MS) {
      saveRescueData(queueSheet, data, logSheet, logBuffer);
      props.setProperty("TOTAL_RESCUED", totalRescued.toString());
      ScriptApp.newTrigger("executeRescueProcess")
        .timeBased()
        .after(60 * 1000)
        .create();
      return;
    }
    if (data[i][2] !== "未処理") continue;
    try {
      const folder = DriveApp.getFolderById(data[i][0]);
      const files = folder.getFiles();
      while (files.hasNext()) {
        const file = files.next();
        let fOwner = "";
        try {
          fOwner = file.getOwner().getEmail();
        } catch (e) {}
        if (CONFIG.TARGET_OWNERS.includes(fOwner)) {
          const newFile = file.makeCopy(file.getName(), folder);
          if (newFile) {
            folder.removeFile(file);
            totalRescued++;
            logBuffer.push([
              new Date(),
              data[i][1],
              file.getName(),
              fOwner,
              myEmail,
              "完了",
            ]);
          }
        }
      }
      data[i][2] = "完了";
    } catch (e) {
      data[i][2] = "エラー";
    }
    if (i % CONFIG.BATCH_SIZE === 0)
      (saveRescueData(queueSheet, data, logSheet, logBuffer), (logBuffer = []));
  }
  saveRescueData(queueSheet, data, logSheet, logBuffer);
  props.setProperty("TOTAL_RESCUED", totalRescued.toString());
}

// ==========================================
// フェーズ3：移行 ＆ 再構築
// ==========================================

// フェーズ2完了後に実行してください。
function runMigrationFromList() {
  removeAllTriggers();
  const startTime = Date.now();
  const props = PropertiesService.getScriptProperties();
  const sheetName = props.getProperty("CURRENT_RESULT_SHEET");
  const ss = SpreadsheetApp.openByUrl(CONFIG.LOG_SS_URL);
  const sheet = ss.getSheetByName(sheetName);

  if (!sheet) return console.error("リストが見つかりません。");

  let data = sheet.getDataRange().getValues();
  console.log(`--- フェーズ3：フォルダ移行開始（ソース：${sheetName}） ---`);

  for (let i = 1; i < data.length; i++) {
    if (Date.now() - startTime > CONFIG.TIME_LIMIT_MS) {
      sheet.getRange(1, 1, data.length, data[0].length).setValues(data);
      ScriptApp.newTrigger("runMigrationFromList")
        .timeBased()
        .after(60 * 1000)
        .create();
      return;
    }
    if (data[i][4] !== "未着手") continue;
    try {
      const oldFolder = DriveApp.getFolderById(data[i][0]);
      const parent = oldFolder.getParents().hasNext()
        ? oldFolder.getParents().next()
        : DriveApp.getRootFolder();
      const newFolder = parent.createFolder(oldFolder.getName());
      const newFolderId = newFolder.getId();

      let pageToken = null;
      do {
        const children = Drive.Files.list({
          q: `'${data[i][0]}' in parents and trashed = false`,
          fields: "nextPageToken, files(id)",
          pageSize: 1000,
          pageToken: pageToken,
        });
        if (children.files)
          children.files.forEach((c) =>
            Drive.Files.update({}, c.id, null, {
              addParents: newFolderId,
              removeParents: data[i][0],
            }),
          );
        pageToken = children.nextPageToken;
      } while (pageToken);

      data[i][3] = newFolder.getUrl();
      data[i][4] = "完了";
      try {
        Drive.Files.update({}, data[i][0], null, {
          addParents: CONFIG.TRASH_CAN_ID,
          removeParents: parent.getId(),
        });
      } catch (e) {}
    } catch (e) {
      data[i][4] = "エラー";
    }
  }
  sheet.getRange(1, 1, data.length, data[0].length).setValues(data);
  console.log("すべての工程が完了しました！");
}

// ==========================================
// 共通補助関数群
// ==========================================

function saveScannerData(qSheet, qData, rSheet, rBuffer) {
  if (qData.length > 0)
    qSheet.getRange(1, 1, qData.length, qData[0].length).setValues(qData);
  if (rBuffer && rBuffer.length > 0)
    rSheet
      .getRange(rSheet.getLastRow() + 1, 1, rBuffer.length, rBuffer[0].length)
      .setValues(rBuffer);
  SpreadsheetApp.flush();
}

function saveRescueData(qSheet, qData, lSheet, lBuffer) {
  if (qData.length > 0)
    qSheet.getRange(1, 1, qData.length, qData[0].length).setValues(qData);
  if (lBuffer.length > 0)
    lSheet
      .getRange(lSheet.getLastRow() + 1, 1, lBuffer.length, lBuffer[0].length)
      .setValues(lBuffer);
  SpreadsheetApp.flush();
}

function initSheet(ss, name, header) {
  let sh = ss.getSheetByName(name) || ss.insertSheet(name);
  sh.clear().appendRow(header).setFrozenRows(1);
  sh.getRange(1, 1, 1, header.length)
    .setBackground("#f3f3f3")
    .setFontWeight("bold");
  return sh;
}

function removeAllTriggers() {
  ScriptApp.getProjectTriggers().forEach((t) => ScriptApp.deleteTrigger(t));
}
function extractId(url) {
  const match = url.match(/[-\w]{25,}/);
  return match ? match[0] : null;
}