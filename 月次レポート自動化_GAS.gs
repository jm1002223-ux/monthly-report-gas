/**
 * 月次レポート自動化システム ── Googleスプレッドシート + GAS（デモ）
 *
 * 「案件データを手で集計して月次レポートに転記する」業務を、データを正規化して
 * 「入力 → 集計 → 提出レポート」が自動反映される形に設計したデモ実装。
 * ※データ・社名はすべて架空のサンプルです。
 *
 * ■ シート構成
 *   設定          : 当月/年度/受任基準日/目標予算/区分マッピング（ここを変えると全体に反映）
 *   DB1_案件マスタ : 1案件1行。ステータス列で「見込み/受注済み」を統合（=転記レス）
 *   DB2_紹介      : 案件IDで紐づく紹介情報（フィー金額・区分）
 *   DB3_外注      : 案件IDで紐づく外注明細（1対多）
 *   DB4_損益      : 1行=対象年月 の横持ち損益
 *   集計          : SUMIFS/COUNTIFS による中間集計
 *   提出用        : 集計を参照する月次レポート
 *
 * ■ 使い方
 *   新規スプレッドシート → 拡張機能 > Apps Script に貼付 → 再読込 →
 *   メニュー「📊 月次レポート」>「① 初期セットアップ」
 */

const SHEETS = {
  CONFIG: '設定', DB1: 'DB1_案件マスタ', DB2: 'DB2_紹介',
  DB3: 'DB3_外注', DB4: 'DB4_損益', AGG: '集計', REPORT: '提出用',
};
const BUF = 200;
const GREEN = '#1f3d2b', HEAD = '#2e6e4e';

function onOpen() {
  SpreadsheetApp.getUi().createMenu('📊 月次レポート')
    .addItem('① 初期セットアップ（シート生成）', 'setup')
    .addSeparator()
    .addItem('選択中の「見込み」案件を受注済みにする', 'promoteToReceived')
    .addItem('レポート整合チェック', 'checkConsistency')
    .addToUi();
}

function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  Object.values(SHEETS).forEach(n => { const s = ss.getSheetByName(n); if (s) ss.deleteSheet(s); });
  buildConfig_(ss); buildDB1_(ss); buildDB2_(ss); buildDB3_(ss); buildDB4_(ss); buildAgg_(ss); buildReport_(ss);
  const d = ss.getSheetByName('シート1') || ss.getSheetByName('Sheet1');
  if (d && ss.getSheets().length > 1) ss.deleteSheet(d);
  ss.setActiveSheet(ss.getSheetByName(SHEETS.REPORT));
  SpreadsheetApp.getUi().alert('セットアップ完了。「提出用」に当月レポートが自動生成されています。');
}

function header_(sheet, row, values) {
  const r = sheet.getRange(row, 1, 1, values.length);
  r.setValues([values]).setFontColor('#ffffff').setBackground(HEAD).setFontWeight('bold')
    .setHorizontalAlignment('center').setWrap(true);
}

function buildConfig_(ss) {
  const sh = ss.insertSheet(SHEETS.CONFIG);
  sh.getRange('A1').setValue('設定（ここを変更すると全体に反映）').setFontWeight('bold').setFontColor(GREEN).setFontSize(13);
  sh.getRange(2, 1, 6, 2).setValues([
    ['当月：年', 2026], ['当月：月', 5], ['年度開始月', 4], ['対象年度', 2026],
    ['受任基準日', '依頼日'], ['目標予算', 50000000],
  ]);
  sh.getRange(2, 1, 6, 1).setFontWeight('bold');
  sh.getRange('A9').setValue('当月年月').setFontWeight('bold');
  sh.getRange('B9').setFormula('=B2*100+B3');
  header_(sh, 11, ['案件種別', '案件カテゴリ']);
  sh.getRange(12, 1, 6, 2).setValues([
    ['新規', 'A案件'], ['更新', 'B案件'], ['保守', 'C案件'],
    ['スポット', 'その他'], ['コンサル', 'コンサル'], ['その他', 'その他'],
  ]);
  sh.getRange('B6').setDataValidation(SpreadsheetApp.newDataValidation()
    .requireValueInList(['依頼日', '売上計上日'], true).build());
  sh.setColumnWidth(1, 140); sh.setColumnWidth(2, 130);
}

function buildDB1_(ss) {
  const sh = ss.insertSheet(SHEETS.DB1);
  const H = ['案件ID', 'ステータス', '案件種別', '案件名', '取引先', '報酬額', '依頼日', '売上計上日', '部署', '見込み金額',
    '_カテゴリ', '_売上年月', '_受任基準日', '_受任年月', '_売上年度'];
  header_(sh, 1, H);
  const d = (y, m, day) => new Date(y, m - 1, day);
  const data = [
    ['C001', '受注済み', '新規', 'A案件1', '株式会社サンプルA', 1500000, d(2026, 4, 10), d(2026, 5, 18), '第1営業部', ''],
    ['C002', '受注済み', '更新', 'B案件1', '株式会社サンプルB', 900000, d(2026, 5, 2), d(2026, 5, 20), '第2営業部', ''],
    ['C003', '受注済み', 'コンサル', 'コンサル案件', '株式会社サンプルC', 540000, d(2026, 4, 20), d(2026, 4, 28), '第1営業部', ''],
    ['C004', '受注済み', '新規', 'A案件2', '株式会社サンプルD', 1200000, d(2026, 5, 15), d(2026, 5, 25), '第1営業部', ''],
    ['M001', '見込み', '新規', '見込み案件1', '株式会社サンプルE', '', '', '', '', 800000],
    ['M002', '見込み', '更新', '見込み案件2', '株式会社サンプルF', '', '', '', '', 300000],
  ];
  sh.getRange(2, 1, data.length, 10).setValues(data);
  for (let r = 2; r <= BUF; r++) {
    sh.getRange(r, 11).setFormula(`=IFERROR(VLOOKUP(C${r},'${SHEETS.CONFIG}'!$A$12:$B$17,2,FALSE),"その他")`);
    sh.getRange(r, 12).setFormula(`=IF(ISNUMBER(H${r}),YEAR(H${r})*100+MONTH(H${r}),"")`);
    sh.getRange(r, 13).setFormula(`=IF('${SHEETS.CONFIG}'!$B$6="依頼日",IF(ISNUMBER(G${r}),G${r},IF(ISNUMBER(H${r}),H${r},"")),IF(ISNUMBER(H${r}),H${r},""))`);
    sh.getRange(r, 14).setFormula(`=IF(ISNUMBER(M${r}),YEAR(M${r})*100+MONTH(M${r}),"")`);
    sh.getRange(r, 15).setFormula(`=IF(L${r}="","",IF(MOD(L${r},100)>='${SHEETS.CONFIG}'!$B$4,INT(L${r}/100),INT(L${r}/100)-1))`);
  }
  sh.getRange(2, 2, BUF - 1, 1).setDataValidation(SpreadsheetApp.newDataValidation()
    .requireValueInList(['受注済み', '見込み'], true).build());
  sh.getRange(2, 3, BUF - 1, 1).setDataValidation(SpreadsheetApp.newDataValidation()
    .requireValueInList(['新規', '更新', '保守', 'スポット', 'コンサル', 'その他'], true).build());
  sh.getRange('G2:H' + BUF).setNumberFormat('yyyy/mm/dd');
  sh.getRange('F2:F' + BUF).setNumberFormat('#,##0');
  sh.getRange('J2:J' + BUF).setNumberFormat('#,##0');
  sh.getRange(1, 11, 1, 5).setBackground('#7a7a7a');
}

function buildDB2_(ss) {
  const sh = ss.insertSheet(SHEETS.DB2);
  header_(sh, 1, ['案件ID', '紹介有無', '紹介者', '紹介フィー金額', 'フィー区分']);
  sh.getRange(2, 1, 1, 5).setValues([['C001', '該当', '紹介者A', 50000, '経費']]);
  sh.getRange('B2:B' + BUF).setDataValidation(SpreadsheetApp.newDataValidation()
    .requireValueInList(['該当', '×'], true).build());
  sh.getRange('E2:E' + BUF).setDataValidation(SpreadsheetApp.newDataValidation()
    .requireValueInList(['収益', '経費'], true).build());
}

function buildDB3_(ss) {
  const sh = ss.insertSheet(SHEETS.DB3);
  header_(sh, 1, ['案件ID', '外注先', '外注費', '支払日']);
  sh.getRange(2, 1, 2, 4).setValues([
    ['C002', '外注先X', 120000, new Date(2026, 4, 30)],
    ['C002', '外注先Y', 80000, new Date(2026, 5, 5)],
  ]);
  sh.getRange('D2:D' + BUF).setNumberFormat('yyyy/mm/dd');
}

function buildDB4_(ss) {
  const sh = ss.insertSheet(SHEETS.DB4);
  header_(sh, 1, ['対象年', '対象月', '売上高', '給料手当', '販管費計', '営業利益', '_年月', '_年度']);
  sh.getRange(2, 1, 2, 6).setValues([
    [2026, 4, 7756000, 2000000, 3000000, 4756000],
    [2026, 5, 5670000, 2000000, 2800000, 2870000],
  ]);
  for (let r = 2; r <= 13; r++) {
    sh.getRange(r, 7).setFormula(`=IF(A${r}="","",A${r}*100+B${r})`);
    sh.getRange(r, 8).setFormula(`=IF(G${r}="","",IF(MOD(G${r},100)>='${SHEETS.CONFIG}'!$B$4,INT(G${r}/100),INT(G${r}/100)-1))`);
  }
  sh.getRange('C2:F13').setNumberFormat('#,##0');
  sh.getRange(1, 7, 1, 2).setBackground('#7a7a7a');
}

function buildAgg_(ss) {
  const sh = ss.insertSheet(SHEETS.AGG);
  sh.getRange('A1').setValue('集計（提出用が参照する中間集計）').setFontWeight('bold').setFontColor(GREEN).setFontSize(13);
  const C = `'${SHEETS.CONFIG}'`, D1 = `'${SHEETS.DB1}'`, D4 = `'${SHEETS.DB4}'`;
  const CURYM = `${C}!$B$9`, FY = `${C}!$B$5`, FYSTART = `${C}!$B$4`, CY = `${C}!$B$2`, CM = `${C}!$B$3`, BUDGET = `${C}!$B$6`;
  sh.getRange(3, 1, 5, 2).setValues([
    ['当月売上高', ''], ['累計売上高(FY)', ''], ['当月受注件数', ''], ['進捗率(対予算)', ''], ['見込み合計(未受注)', ''],
  ]);
  sh.getRange('B3').setFormula(`=SUMIFS(${D1}!$F:$F,${D1}!$L:$L,${CURYM})`);
  sh.getRange('B4').setFormula(`=SUMIFS(${D1}!$F:$F,${D1}!$O:$O,${FY},${D1}!$L:$L,"<="&${CURYM})`);
  sh.getRange('B5').setFormula(`=COUNTIFS(${D1}!$N:$N,${CURYM})`);
  sh.getRange('B6').setFormula(`=IFERROR(B3/${BUDGET},0)`).setNumberFormat('0.0%');
  sh.getRange('B7').setFormula(`=SUMIFS(${D1}!$J:$J,${D1}!$B:$B,"見込み")`);
  sh.getRange(3, 1, 5, 1).setFontWeight('bold');
  sh.getRange('B3:B5').setNumberFormat('#,##0'); sh.getRange('B7').setNumberFormat('#,##0');
  header_(sh, 9, ['カテゴリ', '当月実績', '年度内見込(FY実績)']);
  ['A案件', 'B案件', 'C案件', 'コンサル', 'その他'].forEach((cat, i) => {
    const r = 10 + i;
    sh.getRange(r, 1).setValue(cat);
    sh.getRange(r, 2).setFormula(`=SUMIFS(${D1}!$F:$F,${D1}!$K:$K,$A${r},${D1}!$L:$L,${CURYM})`);
    sh.getRange(r, 3).setFormula(`=SUMIFS(${D1}!$F:$F,${D1}!$K:$K,$A${r},${D1}!$O:$O,${FY})`);
  });
  sh.getRange(15, 1).setValue('合計').setFontWeight('bold');
  sh.getRange(15, 2).setFormula('=SUM(B10:B14)'); sh.getRange(15, 3).setFormula('=SUM(C10:C14)');
  sh.getRange('B10:C15').setNumberFormat('#,##0');
  header_(sh, 17, ['損益(サマリー)', '当月', '累計(FY)']);
  [['売上高', 'C'], ['給料手当', 'D'], ['販管費計', 'E'], ['営業利益', 'F']].forEach(([label, col], i) => {
    const r = 18 + i;
    sh.getRange(r, 1).setValue(label);
    sh.getRange(r, 2).setFormula(`=SUMIFS(${D4}!$${col}:$${col},${D4}!$A:$A,${CY},${D4}!$B:$B,${CM})`);
    sh.getRange(r, 3).setFormula(`=SUMIFS(${D4}!$${col}:$${col},${D4}!$H:$H,${FY},${D4}!$G:$G,"<="&${CURYM})`);
  });
  sh.getRange('B18:C21').setNumberFormat('#,##0');
  sh.setColumnWidth(1, 150); sh.setColumnWidth(2, 130); sh.setColumnWidth(3, 150);
}

function buildReport_(ss) {
  const sh = ss.insertSheet(SHEETS.REPORT);
  const A = `'${SHEETS.AGG}'`, C = `'${SHEETS.CONFIG}'`;
  const man = a => `=TEXT(${a}/10000,"#,##0")&"万円"`;
  sh.getRange('B2').setFormula(`=${C}!B2&"年 "&${C}!B3&"月  月次業務報告書"`).setFontWeight('bold').setFontSize(16).setFontColor(GREEN);
  sh.getRange('B4').setValue('■ サマリー').setFontWeight('bold').setFontColor(HEAD);
  sh.getRange(5, 2, 5, 2).setValues([['当月売上高', ''], ['累計売上高(FY)', ''], ['進捗率(対予算)', ''], ['当月受注件数', ''], ['受注見込(未受注)', '']]);
  sh.getRange('C5').setFormula(man(`${A}!B3`)); sh.getRange('C6').setFormula(man(`${A}!B4`));
  sh.getRange('C7').setFormula(`=${A}!B6`).setNumberFormat('0.0%');
  sh.getRange('C8').setFormula(`=${A}!B5&"件"`); sh.getRange('C9').setFormula(man(`${A}!B7`));
  sh.getRange(5, 2, 5, 1).setFontWeight('bold');
  sh.getRange('B11').setValue('■ 売上状況（カテゴリ別）').setFontWeight('bold').setFontColor(HEAD);
  header_(sh, 12, ['', 'カテゴリ', '当月実績', '年度内見込']);
  sh.getRange('B12').setValue('項目');
  ['A案件', 'B案件', 'C案件', 'コンサル', 'その他'].forEach((cat, i) => {
    const r = 13 + i, ar = 10 + i;
    sh.getRange(r, 2).setValue(cat);
    sh.getRange(r, 3).setFormula(man(`${A}!B${ar}`)); sh.getRange(r, 4).setFormula(man(`${A}!C${ar}`));
  });
  sh.getRange(18, 2).setValue('合計').setFontWeight('bold');
  sh.getRange(18, 3).setFormula(man(`${A}!B15`)); sh.getRange(18, 4).setFormula(man(`${A}!C15`));
  sh.getRange('B20').setValue('■ 損益（当月 / 累計FY）').setFontWeight('bold').setFontColor(HEAD);
  ['売上高', '給料手当', '販管費計', '営業利益'].forEach((label, i) => {
    const r = 21 + i, ar = 18 + i;
    sh.getRange(r, 2).setValue(label);
    sh.getRange(r, 3).setFormula(man(`${A}!B${ar}`)); sh.getRange(r, 4).setFormula(man(`${A}!C${ar}`));
  });
  sh.getRange('B25').setValue('※ 数値はDB1〜DB4と設定シートを参照して自動計算（サンプルデータ）。')
    .setFontColor('#888888').setFontStyle('italic');
  sh.setColumnWidth(1, 30); sh.setColumnWidth(2, 160); sh.setColumnWidth(3, 140); sh.setColumnWidth(4, 140);
}

/** 見込み → 受注済み を1クリックで（Excel数式では実現できない双方向操作） */
function promoteToReceived() {
  const ss = SpreadsheetApp.getActiveSpreadsheet(), sh = ss.getActiveSheet(), ui = SpreadsheetApp.getUi();
  if (sh.getName() !== SHEETS.DB1) { ui.alert('「DB1_案件マスタ」で対象行を選択してから実行してください。'); return; }
  const row = sh.getActiveRange().getRow();
  if (row < 2) { ui.alert('データ行を選択してください。'); return; }
  if (sh.getRange(row, 2).getValue() !== '見込み') { ui.alert('この案件は「見込み」ではありません。'); return; }
  const name = sh.getRange(row, 4).getValue();
  const fee = ui.prompt(`「${name}」を受注済みにします。\n確定した報酬額（円）を入力してください。`, ui.ButtonSet.OK_CANCEL);
  if (fee.getSelectedButton() !== ui.Button.OK) return;
  const amount = Number(String(fee.getResponseText()).replace(/[^\d.]/g, '')) || 0;
  sh.getRange(row, 2).setValue('受注済み');
  sh.getRange(row, 6).setValue(amount);
  sh.getRange(row, 7).setValue(new Date());
  sh.getRange(row, 10).setValue('');
  ss.toast(`「${name}」を受注済みに変換しました（報酬 ${amount.toLocaleString()}円）。`, '完了', 5);
}

function checkConsistency() {
  const ss = SpreadsheetApp.getActiveSpreadsheet(), sh = ss.getSheetByName(SHEETS.DB1);
  const last = sh.getLastRow(); if (last < 2) { SpreadsheetApp.getUi().alert('データがありません。'); return; }
  const vals = sh.getRange(2, 3, last - 1, 9).getValues(); const issues = [];
  vals.forEach((r, i) => {
    const bumon = r[0], cat = r[8];
    if (bumon && cat === 'その他' && !['スポット', 'その他'].includes(bumon))
      issues.push(`行${i + 2}: 案件種別「${bumon}」が「その他」に落ちています（設定の対応表を確認）`);
  });
  SpreadsheetApp.getUi().alert(issues.length ? '要確認:\n\n' + issues.join('\n') : '整合性チェック: 問題は見つかりませんでした。');
}
