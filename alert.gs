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
function getLowStockItems_(){
  return boardData().items.filter(p=>p.threshold>0&&p.current<=p.threshold);
}

function refreshStockSummary_(){
  const items=boardData().items;
  const sheet=SpreadsheetApp.getActiveSpreadsheet().getSheetByName('在庫サマリ');
  if(!sheet)throw Error('在庫サマリがありません。');
  const old=sheet.getLastRow()-1;
  if(items.length){
    const rows=items.map(p=>[p.productId,p.name,p.unit,p.current,p.threshold,p.current<=0?'⚠️ 在庫なし':p.current<=p.threshold?'⚠️ 在庫不足':'✅ 正常']);
    sheet.getRange(2,1,rows.length,6).setValues(rows);
    sheet.getRange(2,4,rows.length,2).setNumberFormat('#,##0');
    sheet.getRange(2,6,rows.length,1).setBackgrounds(items.map(p=>[p.current<=0?'#FFCCCC':p.current<=p.threshold?'#FFF2CC':'#E2EFDA']));
  }
  if(old>items.length)sheet.getRange(items.length+2,1,old-items.length,6).clearContent().clearFormat();
}
