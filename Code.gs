// ============================================================
// Code.gs - メインロジック
// 在庫管理ツール
// ============================================================

/**
 * スプレッドシートを開いたときにメニューを追加する
 */
function onOpen() {
  var ui = SpreadsheetApp.getUi();
  ui.createMenu('📦 在庫管理ツール')
    .addItem('入出庫を記録する', 'recordStock')
    .addItem('フォームをリセット', 'clearForm')
    .addSeparator()
    .addItem('在庫不足を確認', 'checkLowStock')
    .addItem('在庫サマリを更新', 'refreshStockSummary')
    .addSeparator()
    .addItem('初回セットアップ', 'initializeSpreadsheet')
    .addItem('使い方を見る', 'showHelp')
    .addToUi();
}

// ============================================================
// メインフロー
// ============================================================

/**
 * 入出庫フォームの内容を検証して履歴に記録する（メニュー公開）
 */
function recordStock() {
  var ui = SpreadsheetApp.getUi();
  var ss = SpreadsheetApp.getActiveSpreadsheet();

  try {
    // 1. フォームデータ取得
    var formData = getFormData_();

    // 2. バリデーション
    var validationError = validateFormData_(formData);
    if (validationError) {
      ui.alert('入力エラー', validationError, ui.ButtonSet.OK);
      return;
    }

    // 3. 商品マスタから商品情報取得
    var productInfo = getProductInfo_(ss, formData.productName);
    if (!productInfo) {
      ui.alert('エラー', '商品マスタに「' + formData.productName + '」が見つかりません。', ui.ButtonSet.OK);
      return;
    }

    // 4. 現在庫計算
    var currentStock = getCurrentStock_(ss, productInfo.productId);

    // 5. 出庫超過チェック
    if (formData.type === '出庫' && formData.quantity > currentStock) {
      ui.alert(
        '出庫エラー',
        '出庫数量が現在庫を超えています。\n\n' +
        '現在庫: ' + currentStock + productInfo.unit + '\n' +
        '出庫数量: ' + formData.quantity + productInfo.unit,
        ui.ButtonSet.OK
      );
      return;
    }

    // 6. 採番
    var transactionId = getNextTransactionId_(ss, formData.type);

    // 7. 数量変動（符号付き）
    var delta = (formData.type === '入庫') ? formData.quantity : -formData.quantity;
    var afterStock = currentStock + delta;

    // 8. 履歴に追記
    appendToHistory_(ss, {
      transactionId: transactionId,
      productId: productInfo.productId,
      productName: formData.productName,
      delta: delta,
      type: formData.type,
      afterStock: afterStock,
      remarks: formData.remarks,
    });

    // 9. 在庫サマリ更新
    refreshStockSummary_();

    // 10. アラート確認
    var lowItems = getLowStockItems_();

    // 11. 完了メッセージ
    var message = '✅ 記録しました。\n\n' +
      '管理番号: ' + transactionId + '\n' +
      '商品: ' + formData.productName + '\n' +
      '種別: ' + formData.type + '  数量: ' + formData.quantity + productInfo.unit + '\n' +
      '操作後在庫: ' + afterStock + productInfo.unit;

    if (lowItems.length > 0) {
      message += '\n\n⚠️ 在庫不足の商品があります:\n';
      for (var i = 0; i < lowItems.length; i++) {
        message += '・' + lowItems[i].name +
          '（現在: ' + lowItems[i].current + lowItems[i].unit + '）\n';
      }
    }

    ui.alert('記録完了', message, ui.ButtonSet.OK);

    // 12. フォームリセット
    clearFormSilent_(ss);

  } catch (e) {
    ui.alert('エラー', e.message, ui.ButtonSet.OK);
    Logger.log('recordStock エラー: ' + e.message + '\n' + e.stack);
  }
}

/**
 * 入出庫フォームをリセットする（メニュー公開）
 */
function clearForm() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  clearFormSilent_(ss);
  SpreadsheetApp.getUi().alert('フォームをリセットしました。', '', SpreadsheetApp.getUi().ButtonSet.OK);
}

/**
 * 使い方ヘルプを表示する（メニュー公開）
 */
function showHelp() {
  var message =
    '【在庫管理ツール 使い方】\n\n' +
    '■ 基本の流れ\n' +
    '1. 「入出庫フォーム」を開く\n' +
    '2. 種別（入庫 / 出庫）を選択\n' +
    '3. 商品名をプルダウンから選択\n' +
    '4. 数量を入力\n' +
    '5. メニュー「入出庫を記録する」を実行\n\n' +
    '■ 商品マスタの追加\n' +
    '「商品マスタ」シートに行を追加してください。\n' +
    '安全在庫数を設定すると在庫不足アラートが機能します。\n\n' +
    '■ 在庫確認\n' +
    '「在庫サマリ」シートで全商品の在庫状況を確認できます。\n' +
    '「在庫不足を確認」でアラートを即時チェックできます。\n\n' +
    '■ 色の説明\n' +
    '黄色 = 入力してください\n' +
    '緑色 = 自動表示（入力不要）\n' +
    '青色 = 操作後の予測在庫';

  SpreadsheetApp.getUi().alert('使い方', message, SpreadsheetApp.getUi().ButtonSet.OK);
}

// ============================================================
// 内部ヘルパー関数
// ============================================================

/**
 * 入出庫フォームからデータを読み取る（内部関数）
 */
function getFormData_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('入出庫フォーム');
  if (!sheet) throw new Error('「入出庫フォーム」シートが見つかりません。');

  return {
    type:        sheet.getRange('C3').getValue().toString().trim(),
    productName: sheet.getRange('C5').getValue().toString().trim(),
    quantity:    sheet.getRange('C7').getValue(),
    remarks:     sheet.getRange('C11').getValue().toString().trim(),
  };
}

/**
 * フォームデータを検証する（内部関数）
 * @return {string|null} エラーメッセージ、問題なければ null
 */
function validateFormData_(formData) {
  if (!formData.type) {
    return '種別（入庫 / 出庫）を選択してください。';
  }
  if (formData.type !== '入庫' && formData.type !== '出庫') {
    return '種別には「入庫」または「出庫」を選択してください。';
  }
  if (!formData.productName) {
    return '商品名を選択してください。';
  }
  if (!formData.quantity || formData.quantity <= 0 || !Number.isInteger(Number(formData.quantity))) {
    return '数量には1以上の整数を入力してください。';
  }
  return null;
}

/**
 * 商品マスタから商品情報を取得する（内部関数）
 * @return {Object|null} {productId, unit} または null
 */
function getProductInfo_(ss, productName) {
  var masterSheet = ss.getSheetByName('商品マスタ');
  if (!masterSheet || masterSheet.getLastRow() < 2) return null;

  var data = masterSheet.getRange(2, 1, masterSheet.getLastRow() - 1, 5).getValues();
  for (var i = 0; i < data.length; i++) {
    if (data[i][1] === productName) {
      return {
        productId: data[i][0],
        unit: data[i][2],
        threshold: data[i][3],
      };
    }
  }
  return null;
}

/**
 * 入出庫履歴を集計して現在庫を返す（内部関数）
 * @return {number} 現在庫数
 */
function getCurrentStock_(ss, productId) {
  var historySheet = ss.getSheetByName('入出庫履歴');
  if (!historySheet || historySheet.getLastRow() < 2) return 0;

  var data = historySheet.getRange(2, 3, historySheet.getLastRow() - 1, 3).getValues();
  var total = 0;
  for (var i = 0; i < data.length; i++) {
    if (data[i][0] === productId) {
      total += Number(data[i][2]) || 0;
    }
  }
  return total;
}

/**
 * 管理番号を採番する（内部関数）
 * フォーマット: IN-YYYYMMDD-001 / OUT-YYYYMMDD-001
 */
function getNextTransactionId_(ss, type) {
  var prefix = (type === '入庫') ? 'IN' : 'OUT';
  var today = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyyMMdd');
  var searchPrefix = prefix + '-' + today + '-';

  var historySheet = ss.getSheetByName('入出庫履歴');
  var maxNum = 0;

  if (historySheet && historySheet.getLastRow() >= 2) {
    var data = historySheet.getRange(2, 1, historySheet.getLastRow() - 1, 1).getValues();
    for (var i = 0; i < data.length; i++) {
      var existing = data[i][0].toString();
      if (existing.indexOf(searchPrefix) === 0) {
        var numPart = parseInt(existing.substring(searchPrefix.length), 10);
        if (numPart > maxNum) maxNum = numPart;
      }
    }
  }

  var nextNum = maxNum + 1;
  var numStr = ('000' + nextNum).slice(-3);
  return prefix + '-' + today + '-' + numStr;
}

/**
 * 入出庫履歴に1行追記する（内部関数）
 */
function appendToHistory_(ss, record) {
  var historySheet = ss.getSheetByName('入出庫履歴');
  if (!historySheet) throw new Error('「入出庫履歴」シートが見つかりません。');

  var now = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm:ss');
  var nextRow = historySheet.getLastRow() + 1;

  historySheet.getRange(nextRow, 1, 1, 8).setValues([[
    record.transactionId,
    now,
    record.productId,
    record.productName,
    record.delta,
    record.type,
    record.afterStock,
    record.remarks,
  ]]);

  // 数量変動の書式
  var deltaCell = historySheet.getRange(nextRow, 5);
  if (record.delta > 0) {
    deltaCell.setFontColor('#0070C0');
    deltaCell.setValue('+' + record.delta);
  } else {
    deltaCell.setFontColor('#CC0000');
  }
}

/**
 * フォームをサイレントリセットする（内部関数・確認なし）
 */
function clearFormSilent_(ss) {
  var sheet = ss.getSheetByName('入出庫フォーム');
  if (!sheet) return;
  sheet.getRange('C3').clearContent();
  sheet.getRange('C5').clearContent();
  sheet.getRange('C7').clearContent();
  sheet.getRange('C11').clearContent();
}
