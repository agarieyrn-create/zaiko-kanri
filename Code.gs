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
    .addItem('在庫ボードを開く', 'openBoard')
    .addItem('商品候補を更新', 'updateProductList')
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
  const ui=SpreadsheetApp.getUi();
  let message;
  try {
    const form=getFormData_();
    const result=saveStock(form);
    message=result.message+warningText_(result.warnings);
  } catch(e) { message=e.message; }
  ui.alert(message);
}

function openBoard(){
  SpreadsheetApp.getUi().showModalDialog(HtmlService.createHtmlOutputFromFile('Board').setWidth(1050).setHeight(700),'在庫管理ツール');
}

function boardData(){
  const ss=SpreadsheetApp.getActiveSpreadsheet();
  const read=(name,n)=>{
    const sheet=ss.getSheetByName(name);
    if(!sheet)throw Error(name+' がありません。初回セットアップを確認してください。');
    return sheet.getLastRow()<2?[]:sheet.getRange(2,1,sheet.getLastRow()-1,n).getValues();
  };
  const history=read('入出庫履歴',8);
  return buildBoard_(read('商品マスタ',5),history);
}

function saveStock(form){
  const lock=LockService.getDocumentLock();
  lock.waitLock(10000);
  let written=false;
  try{
    const ss=SpreadsheetApp.getActiveSpreadsheet();
    const fromSheet=form.version===undefined;
    if(fromSheet && JSON.stringify(form)!==JSON.stringify(getFormData_()))throw Error('入力内容が変更されました。確認してください。');
    const data=boardData();
    const r=movement_(data,form);
    r.transactionId=getNextTransactionId_(ss,r.type);
    appendToHistory_(ss,r);
    written=true;
    SpreadsheetApp.flush();
    if(fromSheet && JSON.stringify(form)===JSON.stringify(getFormData_()))clearFormSilent_(ss);
    refreshStockSummary_();
    SpreadsheetApp.flush();
    const next=boardData();
    next.message=r.transactionId+'  '+r.productName+' を'+Math.abs(r.delta)+r.unit+r.type+'しました。現在庫 '+r.afterStock+r.unit+(r.threshold>0&&r.afterStock<=r.threshold?'（要補充）':'');
    return next;
  }catch(e){
    if(written)throw Error('履歴に記録済みです。再送せず履歴とサマリを確認してください。'+e.message);
    throw e;
  }finally{lock.releaseLock()}
}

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
  if (!formData.quantity || formData.quantity <= 0 || !Number.isSafeInteger(Number(formData.quantity)) || !/^[0-9]+$/.test(String(formData.quantity))) {
    return '数量には1以上の整数を入力してください。';
  }
  return null;
}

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
  var numStr = String(nextNum).padStart(3,'0');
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
  ensureRows_(historySheet, nextRow);

  // 商品ID「001」や商品名「3-5」が数値・日付に変換されないよう文字列書式にしてから書く
  historySheet.getRange(nextRow,3,1,2).setNumberFormat('@');

  historySheet.getRange(nextRow,5).setNumberFormat('"+"0;-0;0').setFontColor(record.delta>0?'#0070C0':'#CC0000');
  historySheet.getRange(nextRow, 1, 1, 8).setValues([[
    record.transactionId,
    now,
    record.productId,
    record.productName,
    record.delta,
    record.type,
    record.afterStock,
    /^\s*=/.test(record.remarks) ? "'"+record.remarks : record.remarks,
  ]]);
}

// 行が足りないときだけ末尾に追加する（内部関数）
function ensureRows_(sheet, lastRow) {
  const max = sheet.getMaxRows();
  if (lastRow > max) sheet.insertRowsAfter(max, lastRow - max + 499);
}

function clearFormSilent_(ss) {
  var sheet = ss.getSheetByName('入出庫フォーム');
  if (!sheet) return;
  sheet.getRange('C3').clearContent();
  sheet.getRange('C5').clearContent();
  sheet.getRange('C7').clearContent();
  sheet.getRange('C11').clearContent();
}

// 在庫の集計。問題のある行だけを warnings に出し、ほかの商品は止めない。
// 数量が読めない履歴がある商品は在庫が確定できないため、error を付けて記録だけ止める。
function buildBoard_(master,history){
  const map=new Map(),names=new Set(),short=new Map(),warnings=[],orphans=new Map();
  // 旧版で「001」が「1」として記録された履歴も、該当する商品が1つだけなら読み替える
  const digits=id=>/^[0-9]+$/.test(id)?id.replace(/^0+(?=[0-9])/,''):null;
  master.forEach(([raw,label,unit,limit],i)=>{
    const id=String(raw).trim(),name=String(label).trim(),where='商品マスタ '+(i+2)+'行目';
    if(!id&&!name)return;
    if(!id||!name){warnings.push(where+': 商品IDか商品名が空欄のため除外しました。');return}
    if([id,name,String(unit)].some(x=>/^=/.test(x.trim()))){warnings.push(where+': 先頭が等号のため除外しました。');return}
    if(map.has(id)||names.has(name)){
      map.forEach(p=>{if(p.productId===id||p.name===name)p.error='商品マスタで商品IDか商品名が重複しています。'});
      warnings.push(where+': 「'+name+'」は商品IDか商品名が重複しています。直すまで記録できません。');
      return;
    }
    let threshold=Number(limit);
    if(!Number.isSafeInteger(threshold)||threshold<0){
      warnings.push(where+': 「'+name+'」の安全在庫数が0以上の整数ではないため、0（通知なし）として扱います。');
      threshold=0;
    }
    names.add(name);
    const item={productId:id,name,unit:String(unit),threshold,current:0};
    map.set(id,item);
    const d=digits(id);
    if(d!==null)short.set(d,short.has(d)?null:item);
  });
  history.forEach((r,i)=>{
    if(r[2]===''&&r[4]==='')return;
    const id=String(r[2]).trim(),p=map.get(id)||short.get(digits(id)),n=Number(r[4]);
    if(!p){orphans.set(id,(orphans.get(id)||0)+1);return}
    if(r[4]===''||!Number.isSafeInteger(n)||!n||!Number.isSafeInteger(p.current+n)){
      p.error='入出庫履歴 '+(i+2)+'行目の数量を確認してください。';
      warnings.push('入出庫履歴 '+(i+2)+'行目: 「'+p.name+'」の数量が読み取れません。直すまで記録できません。');
      return;
    }
    p.current+=n;
  });
  orphans.forEach((n,id)=>warnings.push('商品マスタにない商品ID「'+(id||'空欄')+'」の履歴が'+n+'件あります（集計から除外）。'));
  return {items:Array.from(map.values()),warnings,version:history.length,recent:history.slice(-30).reverse().map(r=>r.map(x=>x instanceof Date?Utilities.formatDate(x,'Asia/Tokyo','yyyy/MM/dd HH:mm:ss'):String(x)))};
}
// メニューの完了表示に付ける注意書き
function warningText_(warnings){
  return warnings.length?'\n\n【確認してください】\n'+warnings.slice(0,10).join('\n')+(warnings.length>10?'\nほか'+(warnings.length-10)+'件':''):'';
}
function movement_(data,form){
  const error=validateFormData_(form);
  if(error)throw Error(error);
  if(form.version!==undefined && form.version!==data.version)throw Error('別の記録が追加されました。更新して再確認してください。');
  const p=data.items.find(x=>x.name===form.productName);
  if(!p||form.id!==undefined&&p.productId!==form.id)throw Error('商品マスタを確認してください。');
  if(p.error)throw Error(p.error);
  const delta=Number(form.quantity)*(form.type==='入庫'?1:-1),afterStock=p.current+delta;
  if(delta<0&&afterStock<0)throw Error('在庫を超える出庫はできません。現在庫 '+p.current+p.unit);
  if(!Number.isSafeInteger(afterStock))throw Error('数量が大きすぎます。');
  return {productId:p.productId,productName:p.name,unit:p.unit,threshold:p.threshold,delta,type:form.type,afterStock,remarks:String(form.remarks||'').slice(0,200)};
}

function updateProductList(){
  const ss=SpreadsheetApp.getActiveSpreadsheet();
  const rule=SpreadsheetApp.newDataValidation().requireValueInRange(ss.getSheetByName('商品マスタ').getRange('B2:B'),true).setAllowInvalid(false).build();
  ss.getSheetByName('入出庫フォーム').getRange('C5').setDataValidation(rule);
  ss.toast('商品候補を更新しました。');
}
