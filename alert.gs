// ============================================================
// alert.gs - 在庫不足アラート・在庫サマリ更新
// ============================================================

/**
 * 在庫不足の商品を確認してアラートを表示する（メニュー公開）
 */
function checkLowStock() {
  var ui = SpreadsheetApp.getUi();
  try {
    var lowItems = getLowStockItems_();
    if (lowItems.length === 0) {
      ui.alert('在庫確認', '✅ 在庫不足の商品はありません。', ui.ButtonSet.OK);
    } else {
      var message = '⚠️ 以下の商品が在庫不足です:\n\n';
      for (var i = 0; i < lowItems.length; i++) {
        var item = lowItems[i];
        var status = (item.current <= 0) ? '【在庫なし】' : '【不足】';
        message += status + ' ' + item.name + '\n';
        message += '   現在庫: ' + item.current + item.unit +
                   ' / 安全在庫: ' + item.threshold + item.unit + '\n';
      }
      ui.alert('在庫不足アラート', message, ui.ButtonSet.OK);
    }
  } catch (e) {
    ui.alert('エラー', e.message, ui.ButtonSet.OK);
    Logger.log('checkLowStock エラー: ' + e.message);
  }
}

/**
 * 在庫サマリシートを全商品で再描画する（メニュー公開）
 */
function refreshStockSummary() {
  var ui = SpreadsheetApp.getUi();
  try {
    refreshStockSummary_();
    ui.alert('完了', '在庫サマリを更新しました。', ui.ButtonSet.OK);
  } catch (e) {
    ui.alert('エラー', e.message, ui.ButtonSet.OK);
    Logger.log('refreshStockSummary エラー: ' + e.message);
  }
}

// ============================================================
// 内部共有関数
// ============================================================

/**
 * 在庫不足の商品リストを返す（内部共有関数）
 * @return {Array} [{productId, name, unit, current, threshold}, ...]
 */
function getLowStockItems_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var masterSheet = ss.getSheetByName('商品マスタ');
  var historySheet = ss.getSheetByName('入出庫履歴');

  if (!masterSheet || !historySheet) {
    throw new Error('シートが見つかりません。初回セットアップを実行してください。');
  }

  var masterLastRow = masterSheet.getLastRow();
  if (masterLastRow < 2) return [];

  var masterData = masterSheet.getRange(2, 1, masterLastRow - 1, 5).getValues();
  var historyLastRow = historySheet.getLastRow();

  // 入出庫履歴の商品IDと数量変動を取得（C列=商品ID, E列=数量変動）
  var stockMap = {};
  if (historyLastRow >= 2) {
    var historyData = historySheet.getRange(2, 1, historyLastRow - 1, 5).getValues();
    for (var h = 0; h < historyData.length; h++) {
      var pid = historyData[h][2]; // C列: 商品ID
      var delta = historyData[h][4]; // E列: 数量変動
      if (pid) {
        stockMap[pid] = (stockMap[pid] || 0) + delta;
      }
    }
  }

  var lowItems = [];
  for (var i = 0; i < masterData.length; i++) {
    var productId = masterData[i][0];
    var productName = masterData[i][1];
    var unit = masterData[i][2];
    var threshold = masterData[i][3];

    if (!productId || threshold <= 0) continue;

    var current = stockMap[productId] || 0;
    if (current <= threshold) {
      lowItems.push({
        productId: productId,
        name: productName,
        unit: unit,
        current: current,
        threshold: threshold,
      });
    }
  }

  return lowItems;
}

/**
 * 在庫サマリシートを全商品で再描画する（内部共有関数）
 */
function refreshStockSummary_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var masterSheet = ss.getSheetByName('商品マスタ');
  var historySheet = ss.getSheetByName('入出庫履歴');
  var summarySheet = ss.getSheetByName('在庫サマリ');

  if (!masterSheet || !historySheet || !summarySheet) {
    throw new Error('シートが見つかりません。初回セットアップを実行してください。');
  }

  var masterLastRow = masterSheet.getLastRow();
  if (masterLastRow < 2) return;

  var masterData = masterSheet.getRange(2, 1, masterLastRow - 1, 5).getValues();
  var historyLastRow = historySheet.getLastRow();

  // 商品IDごとの在庫集計
  var stockMap = {};
  if (historyLastRow >= 2) {
    var historyData = historySheet.getRange(2, 1, historyLastRow - 1, 5).getValues();
    for (var h = 0; h < historyData.length; h++) {
      var pid = historyData[h][2];
      var delta = historyData[h][4];
      if (pid) {
        stockMap[pid] = (stockMap[pid] || 0) + delta;
      }
    }
  }

  // 既存データをクリア（ヘッダー以外）
  if (summarySheet.getLastRow() > 1) {
    summarySheet.getRange(2, 1, summarySheet.getLastRow() - 1, 6).clearContent();
    summarySheet.getRange(2, 1, summarySheet.getLastRow() - 1, 6).clearFormat();
  }

  var rows = [];
  var rowColors = [];

  for (var i = 0; i < masterData.length; i++) {
    var productId = masterData[i][0];
    var productName = masterData[i][1];
    var unit = masterData[i][2];
    var threshold = masterData[i][3];

    if (!productId) continue;

    var current = stockMap[productId] || 0;
    var status, bgColor;

    if (current <= 0) {
      status = '⚠️ 在庫なし';
      bgColor = '#FFCCCC';
    } else if (threshold > 0 && current <= threshold) {
      status = '⚠️ 在庫不足';
      bgColor = '#FFF2CC';
    } else {
      status = '✅ 正常';
      bgColor = '#E2EFDA';
    }

    rows.push([productId, productName, unit, current, threshold, status]);
    rowColors.push(bgColor);
  }

  if (rows.length > 0) {
    summarySheet.getRange(2, 1, rows.length, 6).setValues(rows);
    summarySheet.getRange(2, 4, rows.length, 1).setNumberFormat('#,##0');
    summarySheet.getRange(2, 5, rows.length, 1).setNumberFormat('#,##0');

    // 状態列に色付け
    for (var r = 0; r < rows.length; r++) {
      summarySheet.getRange(r + 2, 6).setBackground(rowColors[r]);
    }
  }
}
