const vm=require('node:vm'),fs=require('node:fs'),assert=require('node:assert/strict');
const w={Utilities:{formatDate:()=>'20261215'}};vm.createContext(w);
for(let f of ['Code.gs','alert.gs','setup.gs'])vm.runInContext(fs.readFileSync(f,'utf8'),w);
for(let f of ['Board.html','index.html'].filter(f=>fs.existsSync(f)))for(let m of fs.readFileSync(f,'utf8').matchAll(/<script>([\s\S]*?)<\/script>/g))new vm.Script(m[1]);
const master=[['P001','ペン','本',20,'']],hist=[['IN-20261215-999','日付','P001','ペン','+23','入庫',23,'']];
const sheets={'商品マスタ':[[],...master],'入出庫履歴':[[],...hist],'在庫サマリ':[[]]};
const ss={getSheetByName:name=>({getMaxRows:()=>1000,getLastRow:()=>sheets[name].length,getRange:(r,c,h=1,n=1)=>({getValues:()=>sheets[name].slice(r-1,r-1+h).map(row=>row.slice(c-1,c-1+n)),setValues:rows=>rows.forEach((row,i)=>sheets[name][r-1+i]=row),setNumberFormat(){return this},setFontColor(){},setBackgrounds(){}})})};
let locked=false;
w.SpreadsheetApp={getActiveSpreadsheet:()=>ss,flush(){}};
w.LockService={getDocumentLock:()=>({waitLock(){locked=true},releaseLock(){locked=false}})};
let form={version:1,productName:'ペン',id:'P001',type:'出庫',quantity:'3',remarks:'テスト'};
assert.equal(w.boardData().items[0].current,23);
assert.equal(w.getNextTransactionId_(ss,'入庫'),'IN-20261215-1000');
for(let q of ['0','-1','1.5','24','abc','1e2'])assert.throws(()=>w.saveStock({...form,quantity:q}));
assert.equal(w.saveStock(form).items[0].current,20);
assert.equal(w.getLowStockItems_().length,1);
assert.throws(()=>w.saveStock(form));
assert.equal(w.saveStock({...form,type:'入庫',version:2}).items[0].current,23);
assert.equal(sheets['在庫サマリ'][1][3],23);
assert.equal(w.getLowStockItems_().length,0);
assert.equal(locked,false);

// 重複した商品だけ記録を止め、ほかの商品は使える
let b=w.buildBoard_([...master,...master,['P002','紙','箱','10箱','']],hist);
assert.equal(b.items.length,2);assert.equal(b.warnings.length,2);
assert.throws(()=>w.movement_(b,{productName:'ペン',type:'入庫',quantity:1}));
assert.equal(w.movement_(b,{productName:'紙',type:'入庫',quantity:1}).afterStock,1);
// IDと名前がそれぞれ別の商品と重なる行は、両方の記録を止める
assert.equal(w.buildBoard_([['A','甲','個',0],['B','乙','個',0],['A','乙','個',0]],[]).items.filter(p=>p.error).length,2);
// マスタから消した商品の履歴、数量の壊れた履歴
b=w.buildBoard_([...master,['P002','紙','箱',5,'']],[...hist,['','','P999','廃番',4,'入庫',4,''],['','','P002','紙','二','入庫','','']]);
assert.equal(b.items[0].current,23);assert.equal(b.warnings.length,2);
assert.equal(w.getLowStockItems_(b).length,0); // 在庫が確定できない商品は不足として数えない
assert.throws(()=>w.movement_(b,{productName:'紙',type:'入庫',quantity:1}));
// 旧版で 1 と記録された 001。候補が2つあるときは読み替えない
assert.equal(w.buildBoard_([['001','ペン','本',5]],[['','','1','ペン',7]]).items[0].current,7);
assert.equal(w.buildBoard_([['001','ペン','本',5],['01','紙','箱',5]],[['',''  ,1,'ペン',7]]).warnings.length,1);

// シートの動きを再現（数字だけの文字列は自動で数値化、行数に上限あり）
function sheetEnv(master,hist,max){
  const S={'商品マスタ':[[],...master],'入出庫履歴':[[],...hist],'在庫サマリ':[[]]},M={},F={};
  const ss={getSheetByName:n=>{M[n]??=max;F[n]??={};return{
    getLastRow:()=>S[n].length,getMaxRows:()=>M[n],insertRowsAfter:(at,k)=>{assert.equal(at,M[n]);M[n]+=k},
    getRange:(r,c,h=1,k=1)=>{if(r+h-1>M[n])throw Error('範囲外');const o={
      getValues:()=>S[n].slice(r-1,r-1+h).map(x=>x.slice(c-1,c-1+k)),
      setValues:q=>(q.forEach((x,i)=>S[n][r-1+i]=x.map((v,j)=>typeof v==='string'&&/^\d+$/.test(v)&&F[n][(r+i)+','+(c+j)]!=='@'?Number(v):v)),o),
      setNumberFormat:f=>{for(let i=0;i<h;i++)for(let j=0;j<k;j++)F[n][(r+i)+','+(c+j)]=f;return o},
      setFontColor:()=>o,setBackgrounds:()=>o};return o}}}};
  w.SpreadsheetApp={getActiveSpreadsheet:()=>ss,flush(){}};return {S,M};
}
let e=sheetEnv([['001','ペン','本',5,'']],[],1000);
for(let v of [0,1])w.saveStock({id:'001',productName:'ペン',version:v,type:'入庫',quantity:'10',remarks:''});
assert.equal(e.S['入出庫履歴'][1][2],'001');assert.equal(w.boardData().items[0].current,20);assert.equal(e.S['在庫サマリ'][1][0],'001');
e=sheetEnv([['P1','ペン','本',5,'']],Array.from({length:999},(_,i)=>['IN-'+i,'d','P1','ペン',1,'入庫',i+1,'']),1000);
assert.equal(w.saveStock({id:'P1',productName:'ペン',version:999,type:'入庫',quantity:'1',remarks:''}).items[0].current,1000);
assert.equal(e.M['入出庫履歴'],1500);
console.log('revision checks OK');
