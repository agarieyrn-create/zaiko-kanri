// ============================================================
// test.js - コアロジックのユニットテスト（Node.js実行用）
// GASのシート操作を除いた純粋なロジックを検証する
// ============================================================

let passed = 0;
let failed = 0;

function assert(label, actual, expected) {
  const ok = JSON.stringify(actual) === JSON.stringify(expected);
  if (ok) {
    console.log(`  ✅ ${label}`);
    passed++;
  } else {
    console.log(`  ❌ ${label}`);
    console.log(`     期待値: ${JSON.stringify(expected)}`);
    console.log(`     実際値: ${JSON.stringify(actual)}`);
    failed++;
  }
}

// ============================================================
// テスト対象ロジック（GASから抽出）
// ============================================================

function validateFormData_(formData) {
  if (!formData.type) return '種別（入庫 / 出庫）を選択してください。';
  if (formData.type !== '入庫' && formData.type !== '出庫') {
    return '種別には「入庫」または「出庫」を選択してください。';
  }
  if (!formData.productName) return '商品名を選択してください。';
  if (!formData.quantity || formData.quantity <= 0 || !Number.isInteger(Number(formData.quantity))) {
    return '数量には1以上の整数を入力してください。';
  }
  return null;
}

function getCurrentStock_(historyData, productId) {
  let total = 0;
  for (const row of historyData) {
    if (row[2] === productId) total += Number(row[4]) || 0;
  }
  return total;
}

function getNextTransactionId_(type, historyData, today) {
  const prefix = (type === '入庫') ? 'IN' : 'OUT';
  const searchPrefix = prefix + '-' + today + '-';
  let maxNum = 0;
  for (const row of historyData) {
    const existing = (row[0] || '').toString();
    if (existing.startsWith(searchPrefix)) {
      const numPart = parseInt(existing.substring(searchPrefix.length), 10);
      if (numPart > maxNum) maxNum = numPart;
    }
  }
  const numStr = ('000' + (maxNum + 1)).slice(-3);
  return prefix + '-' + today + '-' + numStr;
}

function getLowStockItems_(masterData, stockMap) {
  const low = [];
  for (const row of masterData) {
    const [productId, name, unit, threshold] = row;
    if (!productId || threshold <= 0) continue;
    const current = stockMap[productId] || 0;
    if (current <= threshold) {
      low.push({ productId, name, unit, current, threshold });
    }
  }
  return low;
}

function calcStockAfter_(type, currentStock, quantity) {
  return type === '入庫' ? currentStock + quantity : currentStock - quantity;
}

// ============================================================
// テスト実行
// ============================================================

// --- [1] バリデーション ---
console.log('\n[1] バリデーション');
assert('種別なし → エラー',
  validateFormData_({ type: '', productName: 'ボールペン', quantity: 5 }),
  '種別（入庫 / 出庫）を選択してください。'
);
assert('不正な種別 → エラー',
  validateFormData_({ type: '廃棄', productName: 'ボールペン', quantity: 5 }),
  '種別には「入庫」または「出庫」を選択してください。'
);
assert('商品名なし → エラー',
  validateFormData_({ type: '入庫', productName: '', quantity: 5 }),
  '商品名を選択してください。'
);
assert('数量0 → エラー',
  validateFormData_({ type: '入庫', productName: 'ボールペン', quantity: 0 }),
  '数量には1以上の整数を入力してください。'
);
assert('数量マイナス → エラー',
  validateFormData_({ type: '入庫', productName: 'ボールペン', quantity: -3 }),
  '数量には1以上の整数を入力してください。'
);
assert('数量が小数 → エラー',
  validateFormData_({ type: '入庫', productName: 'ボールペン', quantity: 1.5 }),
  '数量には1以上の整数を入力してください。'
);
assert('入庫・正常 → OK',
  validateFormData_({ type: '入庫', productName: 'ボールペン', quantity: 10 }),
  null
);
assert('出庫・正常 → OK',
  validateFormData_({ type: '出庫', productName: 'A4コピー用紙', quantity: 2 }),
  null
);

// --- [2] 在庫計算 ---
console.log('\n[2] 在庫計算（SUMIF相当）');
const history = [
  ['IN-20261206-001', '2026/12/01', 'P001', 'ボールペン', 50, '入庫', 50, ''],
  ['IN-20261206-002', '2026/12/02', 'P002', 'A4用紙', 10, '入庫', 10, ''],
  ['OUT-20261206-001', '2026/12/03', 'P001', 'ボールペン', -20, '出庫', 30, ''],
  ['IN-20261206-003', '2026/12/04', 'P001', 'ボールペン', 5, '入庫', 35, ''],
];
assert('P001 在庫: 50-20+5=35',  getCurrentStock_(history, 'P001'), 35);
assert('P002 在庫: 10',          getCurrentStock_(history, 'P002'), 10);
assert('P999 在庫: 履歴なし→0', getCurrentStock_(history, 'P999'), 0);
assert('空履歴 → 0',            getCurrentStock_([], 'P001'), 0);

// --- [3] 操作後在庫計算 ---
console.log('\n[3] 操作後在庫（入庫/出庫）');
assert('入庫: 現在庫35 + 入庫10 = 45', calcStockAfter_('入庫', 35, 10), 45);
assert('出庫: 現在庫35 - 出庫5  = 30', calcStockAfter_('出庫', 35, 5),  30);
assert('入庫: 現在庫0 + 入庫100 = 100', calcStockAfter_('入庫', 0, 100), 100);
assert('出庫: 現在庫10 - 出庫10 = 0（ちょうど0）', calcStockAfter_('出庫', 10, 10), 0);

// --- [4] 採番ロジック ---
console.log('\n[4] 管理番号採番');
const TODAY = '20261206';
assert('入庫・履歴なし → IN-20261206-001',
  getNextTransactionId_('入庫', [], TODAY),
  'IN-20261206-001'
);
assert('入庫・同日1件あり → IN-20261206-002',
  getNextTransactionId_('入庫', [['IN-20261206-001']], TODAY),
  'IN-20261206-002'
);
assert('出庫・同日なし → OUT-20261206-001',
  getNextTransactionId_('出庫', [['IN-20261206-001']], TODAY),
  'OUT-20261206-001'
);
assert('入庫・同日9件→10',
  getNextTransactionId_('入庫', [
    ['IN-20261206-001'],['IN-20261206-002'],['IN-20261206-003'],
    ['IN-20261206-004'],['IN-20261206-005'],['IN-20261206-006'],
    ['IN-20261206-007'],['IN-20261206-008'],['IN-20261206-009'],
  ], TODAY),
  'IN-20261206-010'
);
assert('別日の履歴は無視される',
  getNextTransactionId_('入庫', [['IN-20261205-001'],['IN-20261204-003']], TODAY),
  'IN-20261206-001'
);

// --- [5] 在庫不足アラート ---
console.log('\n[5] 在庫不足アラート');
const master = [
  ['P001', 'ボールペン', '本', 20],
  ['P002', 'A4用紙', '箱', 5],
  ['P003', 'クリアファイル', '枚', 0], // 安全在庫なし（アラート対象外）
  ['P004', 'ホッチキス針', '箱', 3],
];

// 全商品が正常在庫
assert('全商品正常 → 空配列',
  getLowStockItems_(master, { P001: 25, P002: 10, P003: 50, P004: 5 }),
  []
);
// P001が不足
assert('P001が不足（21→閾値20以下） → 1件',
  getLowStockItems_(master, { P001: 20, P002: 10, P003: 50, P004: 5 }).map(i => i.productId),
  ['P001']
);
// P002が在庫なし
assert('P002が在庫なし（0） → 1件',
  getLowStockItems_(master, { P001: 25, P002: 0, P003: 50, P004: 5 }).map(i => i.productId),
  ['P002']
);
// P003は安全在庫=0なのでアラート対象外
assert('P003は安全在庫=0なのでアラート対象外',
  getLowStockItems_(master, { P001: 25, P002: 10, P003: 0, P004: 5 }).map(i => i.productId),
  []
);
// 複数商品が同時に不足
assert('P001・P004が同時不足',
  getLowStockItems_(master, { P001: 15, P002: 10, P003: 50, P004: 2 }).map(i => i.productId),
  ['P001', 'P004']
);
// 在庫マップになし = 履歴なし = 在庫0 → 不足
assert('履歴なし（在庫0）の商品も不足として検出',
  getLowStockItems_(master, {}).map(i => i.productId),
  ['P001', 'P002', 'P004'] // P003は安全在庫=0なので除外
);

// --- [6] 統合シナリオ ---
console.log('\n[6] 統合シナリオ');

// シナリオ: 入庫→出庫→アラート確認
const scenario = [
  { type: '入庫', productId: 'P001', delta: 50 },
  { type: '入庫', productId: 'P002', delta: 8  },
  { type: '出庫', productId: 'P001', delta: -35 },
  { type: '出庫', productId: 'P002', delta: -5  },
];
const scenarioStock = {};
scenario.forEach(r => {
  scenarioStock[r.productId] = (scenarioStock[r.productId] || 0) + r.delta;
});
assert('P001: 50-35=15（在庫不足・閾値20）', scenarioStock['P001'], 15);
assert('P002: 8-5=3（正常・閾値5以下）',     scenarioStock['P002'], 3);

// 閾値20のP001はアラート対象
const alertItems = getLowStockItems_(
  [['P001', 'ボールペン', '本', 20], ['P002', 'A4用紙', '箱', 5]],
  scenarioStock
);
assert('シナリオ後 P001（15≤20）・P002（3≤5）がアラート対象',
  alertItems.map(i => ({ id: i.productId, current: i.current })),
  [{ id: 'P001', current: 15 }, { id: 'P002', current: 3 }]
);

// ============================================================
// 結果サマリー
// ============================================================
console.log('\n' + '='.repeat(50));
console.log(`テスト結果: ${passed + failed}件中 ${passed}件成功 / ${failed}件失敗`);
if (failed === 0) {
  console.log('🎉 全テスト通過！');
} else {
  console.log(`⚠️  ${failed}件のテストが失敗しました。`);
  process.exit(1);
}
