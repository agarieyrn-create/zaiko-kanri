// ============================================================
// setup.gs - 初回セットアップ・シート初期化
// 在庫管理ツール
// ============================================================

/**
 * スプレッドシートの全シートを初期化する
 * GASエディタから手動で1回だけ実行してください
 */
function initializeSpreadsheet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var ui = SpreadsheetApp.getUi();

  try {
    // --- 既存データの確認 ---
    var existingSheets = ['商品マスタ', '入出庫履歴'];
    var hasData = false;
    for (var s = 0; s < existingSheets.length; s++) {
      var existing = ss.getSheetByName(existingSheets[s]);
      if (existing && existing.getLastRow() > 1) {
        hasData = true;
        break;
      }
    }
    if (hasData) {
      var confirm = ui.alert(
        '⚠️ データが上書きされます',
        '「商品マスタ」「入出庫履歴」などの既存データがすべて削除されます。\n\n' +
        '本当に初期化しますか？\n（実行前にデータをバックアップしてください）',
        ui.ButtonSet.YES_NO
      );
      if (confirm !== ui.Button.YES) return;
    }

    // --- 1. 商品マスタ ---
    var masterSheet = getOrCreateSheet_(ss, '商品マスタ');
    setupProductMaster_(masterSheet);

    // --- 2. 入出庫フォーム ---
    var formSheet = getOrCreateSheet_(ss, '入出庫フォーム');
    setupInputForm_(ss, formSheet);

    // --- 3. 在庫サマリ ---
    var summarySheet = getOrCreateSheet_(ss, '在庫サマリ');
    setupStockSummary_(summarySheet);

    // --- 4. 入出庫履歴 ---
    var historySheet = getOrCreateSheet_(ss, '入出庫履歴');
    setupHistorySheet_(historySheet);

    // --- デフォルトの「シート1」を削除（存在する場合） ---
    var defaultSheet = ss.getSheetByName('シート1');
    if (defaultSheet && ss.getSheets().length > 1) {
      ss.deleteSheet(defaultSheet);
    }

    // 入出庫フォームをアクティブにする
    ss.setActiveSheet(ss.getSheetByName('入出庫フォーム'));

    ui.alert(
      '初期化完了',
      'スプレッドシートの初期化が完了しました。\n\n' +
      '次のステップ:\n' +
      '1. 「商品マスタ」シートに管理したい商品を追加\n' +
      '2. 「入出庫フォーム」から入庫・出庫を記録\n' +
      '3. 「在庫サマリ」で現在の在庫状況を確認',
      ui.ButtonSet.OK
    );

  } catch (e) {
    ui.alert('初期化エラー', e.message, ui.ButtonSet.OK);
    Logger.log('initializeSpreadsheet エラー: ' + e.message + '\n' + e.stack);
  }
}

// ============================================================
// シート初期化の内部関数
// ============================================================

/**
 * シートを取得する。存在しなければ新規作成する（内部関数）
 */
function getOrCreateSheet_(ss, sheetName) {
  var sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
  } else {
    sheet.clear();
    sheet.clearFormats();
  }
  return sheet;
}

/**
 * 商品マスタシートを設定する（内部関数）
 */
function setupProductMaster_(sheet) {
  var headers = ['商品ID', '商品名', '単位', '安全在庫数', '備考'];
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold');
  sheet.getRange(1, 1, 1, headers.length).setBackground('#4472C4');
  sheet.getRange(1, 1, 1, headers.length).setFontColor('#FFFFFF');

  var sampleData = [
    ['P001', 'ボールペン（黒）', '本', 20, '事務用品'],
    ['P002', 'A4コピー用紙', '箱', 5, '500枚入り'],
    ['P003', 'クリアファイル', '枚', 30, ''],
    ['P004', 'ホッチキス針', '箱', 3, ''],
    ['P005', 'セロテープ', '個', 5, ''],
  ];
  sheet.getRange(2, 1, sampleData.length, sampleData[0].length).setValues(sampleData);

  sheet.setColumnWidth(1, 80);
  sheet.setColumnWidth(2, 220);
  sheet.setColumnWidth(3, 60);
  sheet.setColumnWidth(4, 100);
  sheet.setColumnWidth(5, 200);
  sheet.getRange(2, 4, sampleData.length, 1).setNumberFormat('#,##0');
  sheet.setFrozenRows(1);
}

/**
 * 入出庫フォームシートを設定する（内部関数）
 */
function setupInputForm_(ss, sheet) {
  sheet.setColumnWidth(1, 20);   // A: 余白
  sheet.setColumnWidth(2, 120);  // B: ラベル
  sheet.setColumnWidth(3, 160);  // C: 入力欄
  sheet.setColumnWidth(4, 110);  // D: ラベル2
  sheet.setColumnWidth(5, 110);  // E: 自動表示

  // --- タイトル ---
  var titleRange = sheet.getRange('B1:E1');
  titleRange.merge();
  titleRange.setValue('在庫管理ツール 入出庫フォーム');
  titleRange.setFontSize(16);
  titleRange.setFontWeight('bold');
  titleRange.setBackground('#4472C4');
  titleRange.setFontColor('#FFFFFF');
  titleRange.setHorizontalAlignment('center');

  // --- 操作ガイド ---
  var guideRange = sheet.getRange('B2:E2');
  guideRange.merge();
  guideRange.setValue(
    '【操作手順】 ① 種別を選択 → ② 商品を選択 → ③ 数量を入力 → ' +
    '④ メニュー「📦 在庫管理ツール」→「入出庫を記録する」'
  );
  guideRange.setFontSize(9);
  guideRange.setFontColor('#333333');
  guideRange.setBackground('#E8F0FE');
  guideRange.setWrap(true);
  sheet.setRowHeight(2, 36);

  // --- 種別 ---
  sheet.getRange('B3').setValue('種別');
  sheet.getRange('B3').setFontWeight('bold');
  var typeRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(['入庫', '出庫'], true)
    .setAllowInvalid(false)
    .build();
  sheet.getRange('C3').setDataValidation(typeRule);
  sheet.getRange('C3').setBackground('#FFF2CC');

  sheet.getRange('D3').setValue('操作日:');
  sheet.getRange('D3').setFontSize(9);
  sheet.getRange('D3').setFontColor('#666666');
  sheet.getRange('D3').setHorizontalAlignment('right');
  sheet.getRange('E3').setFormula('=TEXT(TODAY(),"yyyy/MM/dd")');
  sheet.getRange('E3').setBackground('#E2EFDA');
  sheet.getRange('E3').setHorizontalAlignment('center');

  // --- 商品名 ---
  sheet.getRange('B5').setValue('商品名');
  sheet.getRange('B5').setFontWeight('bold');
  var masterSheet = ss.getSheetByName('商品マスタ');
  var productLastRow = Math.max(masterSheet.getLastRow(), 2);
  var productRule = SpreadsheetApp.newDataValidation()
    .requireValueInRange(masterSheet.getRange('B2:B' + productLastRow), true)
    .setAllowInvalid(false)
    .build();
  sheet.getRange('C5').setDataValidation(productRule);
  sheet.getRange('C5').setBackground('#FFF2CC');

  sheet.getRange('D5').setValue('商品ID:');
  sheet.getRange('D5').setFontSize(9);
  sheet.getRange('D5').setFontColor('#666666');
  sheet.getRange('D5').setHorizontalAlignment('right');
  sheet.getRange('E5').setFormula(
    '=IFERROR(INDEX(商品マスタ!A:A,MATCH(C5,商品マスタ!B:B,0)),"")'
  );
  sheet.getRange('E5').setBackground('#E2EFDA');
  sheet.getRange('E5').setFontSize(9);
  sheet.getRange('E5').setFontColor('#555555');

  // --- 数量 ---
  sheet.getRange('B7').setValue('数量');
  sheet.getRange('B7').setFontWeight('bold');
  sheet.getRange('C7').setBackground('#FFF2CC');
  sheet.getRange('C7').setNumberFormat('#,##0');

  sheet.getRange('D7').setValue('現在庫数:');
  sheet.getRange('D7').setFontSize(9);
  sheet.getRange('D7').setFontColor('#666666');
  sheet.getRange('D7').setHorizontalAlignment('right');
  // 商品IDで入出庫履歴を集計して現在庫数を表示
  sheet.getRange('E7').setFormula(
    '=IFERROR(SUMIF(入出庫履歴!C:C,E5,入出庫履歴!E:E),0)'
  );
  sheet.getRange('E7').setBackground('#E2EFDA');
  sheet.getRange('E7').setNumberFormat('#,##0');
  sheet.getRange('E7').setFontWeight('bold');

  // --- 操作後在庫（予測） ---
  sheet.getRange('B9').setValue('操作後在庫');
  sheet.getRange('B9').setFontWeight('bold');
  sheet.getRange('B9').setFontSize(9);
  sheet.getRange('C9').setFormula(
    '=IF(OR(C7="",C7<=0),"",IF(C3="入庫",E7+C7,E7-C7))'
  );
  sheet.getRange('C9').setBackground('#D9E2F3');
  sheet.getRange('C9').setNumberFormat('#,##0');
  sheet.getRange('C9').setFontWeight('bold');
  sheet.getRange('C9').setFontSize(13);

  // 在庫不足の事前警告（閾値チェック）
  sheet.getRange('D9:E9').merge();
  sheet.getRange('D9').setFormula(
    '=IF(AND(C9<>"",ISNUMBER(C9),' +
    'IFERROR(INDEX(商品マスタ!D:D,MATCH(C5,商品マスタ!B:B,0)),0)>0,' +
    'C9<=IFERROR(INDEX(商品マスタ!D:D,MATCH(C5,商品マスタ!B:B,0)),0)),' +
    '"⚠️ 安全在庫を下回ります","")'
  );
  sheet.getRange('D9').setFontColor('#CC0000');
  sheet.getRange('D9').setFontSize(9);
  sheet.getRange('D9').setFontWeight('bold');

  // --- 備考 ---
  sheet.getRange('B11').setValue('備考（任意）');
  sheet.getRange('B11').setFontWeight('bold');
  var remarksArea = sheet.getRange('C11:E12');
  remarksArea.merge();
  remarksArea.setBackground('#FFF2CC');
  remarksArea.setVerticalAlignment('top');
  remarksArea.setWrap(true);
  remarksArea.setBorder(true, true, true, true, null, null);

  // --- 罫線 ---
  sheet.getRange('B3:C3').setBorder(null, null, true, null, null, null);
  sheet.getRange('B5:C5').setBorder(null, null, true, null, null, null);
  sheet.getRange('B7:C7').setBorder(null, null, true, null, null, null);
  sheet.getRange('B9:C9').setBorder(null, null, true, null, null, null);

  // --- 凡例 ---
  var legendRow = 14;
  sheet.getRange('B' + legendRow + ':E' + legendRow).merge();
  sheet.getRange('B' + legendRow).setValue(
    '【色の説明】  ■ 黄色 = 入力してください　■ 緑色 = 自動表示（入力不要）　■ 青色 = 操作後の予測在庫'
  );
  sheet.getRange('B' + legendRow).setFontSize(9);
  sheet.getRange('B' + legendRow).setFontColor('#666666');
  sheet.getRange('B' + legendRow).setBackground('#F5F5F5');

  sheet.setFrozenRows(2);
}

/**
 * 在庫サマリシートの初期ヘッダーを設定する（内部関数）
 * 実データはrefreshStockSummary()が書き込む
 */
function setupStockSummary_(sheet) {
  var headers = ['商品ID', '商品名', '単位', '現在庫数', '安全在庫数', '状態'];
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold');
  sheet.getRange(1, 1, 1, headers.length).setBackground('#4472C4');
  sheet.getRange(1, 1, 1, headers.length).setFontColor('#FFFFFF');

  sheet.setColumnWidth(1, 80);
  sheet.setColumnWidth(2, 220);
  sheet.setColumnWidth(3, 60);
  sheet.setColumnWidth(4, 100);
  sheet.setColumnWidth(5, 100);
  sheet.setColumnWidth(6, 120);
  sheet.setFrozenRows(1);
}

/**
 * 入出庫履歴シートを設定する（内部関数）
 */
function setupHistorySheet_(sheet) {
  var headers = ['管理番号', '操作日時', '商品ID', '商品名', '数量変動', '種別', '操作後在庫', '備考'];
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold');
  sheet.getRange(1, 1, 1, headers.length).setBackground('#4472C4');
  sheet.getRange(1, 1, 1, headers.length).setFontColor('#FFFFFF');

  sheet.setColumnWidth(1, 160);
  sheet.setColumnWidth(2, 160);
  sheet.setColumnWidth(3, 80);
  sheet.setColumnWidth(4, 220);
  sheet.setColumnWidth(5, 80);
  sheet.setColumnWidth(6, 60);
  sheet.setColumnWidth(7, 100);
  sheet.setColumnWidth(8, 200);
  sheet.setFrozenRows(1);
}
