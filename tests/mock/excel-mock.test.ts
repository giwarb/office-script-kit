// tests/mock/excel-mock.ts (MockWorkbook 等) 自体の単体テスト。
// このファイルは tests/ に .test.ts を置くだけでテストが拾われることの
// 実例も兼ねている。

import { test } from "node:test";
import assert from "node:assert/strict";
import { MockWorkbook } from "./excel-mock";

test("addWorksheet / getWorksheet / getWorksheets", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const added = workbook.addWorksheet("Data");

  assert.equal(added.getName(), "Data");
  assert.equal(workbook.getWorksheets().length, 2);
  assert.equal(workbook.getWorksheet("Data") !== undefined, true);
  assert.equal(workbook.getWorksheet("NoSuchSheet"), undefined);
});

test("addWorksheet は重複名でエラーになる", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  assert.throws(function () {
    workbook.addWorksheet("Sheet1");
  });
});

test("getActiveWorksheet はデフォルトで先頭シート", function () {
  const workbook = new MockWorkbook(["First", "Second"]);
  assert.equal(workbook.getActiveWorksheet().getName(), "First");

  workbook.setActiveWorksheet("Second");
  assert.equal(workbook.getActiveWorksheet().getName(), "Second");
});

test("getRange: シート名あり/なし/単一セルを解決できる", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = workbook.getWorksheet("Sheet1")!;

  const range1 = sheet.getRange("A1:B2");
  assert.equal(range1.getRowCount(), 2);
  assert.equal(range1.getColumnCount(), 2);
  assert.equal(range1.getAddress(), "Sheet1!A1:B2");

  const range2 = sheet.getRange("Sheet1!C3");
  assert.equal(range2.getRowCount(), 1);
  assert.equal(range2.getColumnCount(), 1);
  assert.equal(range2.getAddress(), "Sheet1!C3");
});

test("getRange: 他シート宛のアドレスを渡すとエラーになる", function () {
  const workbook = new MockWorkbook(["Sheet1", "Sheet2"]);
  const sheet1 = workbook.getWorksheet("Sheet1")!;
  assert.throws(function () {
    sheet1.getRange("Sheet2!A1");
  });
});

test("setValues / getValues の往復と未設定セルの既定値", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = workbook.getWorksheet("Sheet1")!;
  const range = sheet.getRange("A1:B2");

  range.setValues([
    ["名前", "点数"],
    ["太郎", 90],
  ]);

  assert.deepEqual(sheet.getRange("A1:B2").getValues(), [
    ["名前", "点数"],
    ["太郎", 90],
  ]);
  // 未設定セルは空文字列
  assert.deepEqual(sheet.getRange("D4").getValues(), [[""]]);
});

test("setValues は寸法が合わないとエラーになる", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = workbook.getWorksheet("Sheet1")!;
  const range = sheet.getRange("A1:B2");

  assert.throws(function () {
    range.setValues([["only one row and one col"]]);
  });
});

test("setFormulas は values と独立して保持され、評価はされない", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = workbook.getWorksheet("Sheet1")!;

  sheet.getRange("A1").setValues([[10]]);
  sheet.getRange("A2").setValues([[20]]);
  sheet.getRange("A3").setFormulas([["=A1+A2"]]);

  // 数式文字列がそのまま保持される(評価されて 30 になったりはしない)
  assert.deepEqual(sheet.getRange("A3").getFormulas(), [["=A1+A2"]]);
  assert.deepEqual(sheet.getRange("A3").getValues(), [[""]]);

  // 数式を設定していないセルの getFormulas() は値の文字列表現を返す
  assert.deepEqual(sheet.getRange("A1").getFormulas(), [["10"]]);
});

test("getUsedRange: 空シートは undefined、値/数式があれば範囲を返す", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = workbook.getWorksheet("Sheet1")!;

  assert.equal(sheet.getUsedRange(), undefined);

  sheet.getRange("B2").setValues([["x"]]);
  sheet.getRange("D5").setFormulas([["=1"]]);

  const used = sheet.getUsedRange()!;
  assert.equal(used.getAddress(), "Sheet1!B2:D5");
});

test("getRowIndex / getColumnIndex は 0-based の絶対位置を返す", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = workbook.getWorksheet("Sheet1")!;
  const range = sheet.getRange("C5:E8");

  assert.equal(range.getRowIndex(), 4);
  assert.equal(range.getColumnIndex(), 2);
});

test("setActiveWorksheet でアクティブシートを切り替えた後に setName でリネームしても追従する", function () {
  // T002 レビュー [nit]: activeSheetName を文字列で保持すると setName() に追従できなかった問題の再発防止。
  // MockWorkbook は現在シートを配列インデックスで保持するため、リネームの影響を受けない。
  const workbook = new MockWorkbook(["First", "Second"]);
  workbook.setActiveWorksheet("Second");

  const second = workbook.getWorksheet("Second")!;
  second.setName("Renamed");

  assert.equal(workbook.getActiveWorksheet().getName(), "Renamed");
});

test("getVisibility の既定は Visible、setVisibility で変更できる", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = workbook.getWorksheet("Sheet1")!;

  assert.equal(sheet.getVisibility(), "Visible");
  sheet.setVisibility("Hidden");
  assert.equal(sheet.getVisibility(), "Hidden");
});

test("getNumberFormats / setNumberFormats の往復と既定値 General", function () {
  // 実際の ExcelScript では getNumberFormat()(単数形)は先頭セルの値だけを
  // 返す別メンバであり、複数セル分をまとめて読み書きできるのは
  // getNumberFormats()/setNumberFormats()(複数形)。本プロジェクトはこの
  // 複数形の bulk API だけを使うため、モックも複数形のみを実装している。
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = workbook.getWorksheet("Sheet1")!;
  const range = sheet.getRange("A1:B1");

  assert.deepEqual(range.getNumberFormats(), [["General", "General"]]);

  range.setNumberFormats([["yyyy-mm-dd", "0.00"]]);
  assert.deepEqual(range.getNumberFormats(), [["yyyy-mm-dd", "0.00"]]);
});

test("getFormat().getFont()/.getFill() の setColor/setBold はレンジ全体に一括適用され、getColor()/getBold() で読み取れる", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = workbook.getWorksheet("Sheet1")!;
  const range = sheet.getRange("A1:A2");

  range.getFormat().getFont().setColor("#0070C0");
  range.getFormat().getFont().setBold(true);
  range.getFormat().getFill().setColor("#FFFF00");

  // getColor()/getBold() は実際の ExcelScript と同様、複数セルにまたがる
  // レンジでは先頭セル(行0・列0)の値だけを返す。
  assert.equal(range.getFormat().getFont().getColor(), "#0070C0");
  assert.equal(range.getFormat().getFont().getBold(), true);
  assert.equal(range.getFormat().getFill().getColor(), "#FFFF00");

  // セル単位で読みたい場合は getCell(row, column) で 1x1 レンジを取ってから読む。
  assert.equal(range.getCell(1, 0).getFormat().getFont().getColor(), "#0070C0");

  // 書式未設定のセルは色空文字・bold false が既定値。
  const untouched = sheet.getRange("C1");
  assert.equal(untouched.getFormat().getFont().getColor(), "");
  assert.equal(untouched.getFormat().getFont().getBold(), false);
  assert.equal(untouched.getFormat().getFill().getColor(), "");
});

test("getCell(row, column): レンジの左上セルからの相対位置で単一セルのレンジを取得する", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = workbook.getWorksheet("Sheet1")!;
  const range = sheet.getRange("B2:D4");

  const cell = range.getCell(1, 2); // 相対 (row=1, col=2) → 絶対 B2 起点なので D3
  assert.equal(cell.getAddress(), "Sheet1!D3");
  assert.equal(cell.getRowCount(), 1);
  assert.equal(cell.getColumnCount(), 1);
});

test("Worksheet.addTable: 範囲・ヘッダを保持し、名前はワークブック全体で一意に自動採番される", function () {
  const workbook = new MockWorkbook(["Sheet1", "Sheet2"]);
  const sheet1 = workbook.getWorksheet("Sheet1")!;
  const sheet2 = workbook.getWorksheet("Sheet2")!;

  sheet1.getRange("A1:B3").setValues([
    ["名前", "点数"],
    ["太郎", 90],
    ["花子", 80],
  ]);
  const table1 = sheet1.addTable("A1:B3", true);
  const table2 = sheet2.addTable("A1:A2", true);

  assert.notEqual(table1.getName(), table2.getName());
  assert.equal(table1.getRange().getAddress(), "Sheet1!A1:B3");
  assert.equal(table1.getHeaderRowRange().getAddress(), "Sheet1!A1:B1");
  assert.equal(table1.getRangeBetweenHeaderAndTotal().getAddress(), "Sheet1!A2:B3");
  assert.deepEqual(table1.getHeaderRowRange().getValues(), [["名前", "点数"]]);

  assert.equal(sheet1.getTables().length, 1);
  assert.equal(sheet1.getTable(table1.getName()) !== undefined, true);

  table1.setName("Scores");
  assert.equal(sheet1.getTable("Scores") !== undefined, true);
});

test("Table.getHeaderRowRange: ヘッダなしテーブルは例外になる", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = workbook.getWorksheet("Sheet1")!;
  const table = sheet.addTable("A1:B2", false);

  assert.throws(function () {
    table.getHeaderRowRange();
  });
  // ヘッダが無い場合、getRangeBetweenHeaderAndTotal はテーブル全体を返す。
  assert.equal(table.getRangeBetweenHeaderAndTotal().getAddress(), "Sheet1!A1:B2");
});

test("Range.getColumn: レンジ内の相対列位置から列レンジを取得する", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = workbook.getWorksheet("Sheet1")!;
  const range = sheet.getRange("B2:D4");

  const col = range.getColumn(1); // 相対列1 → 絶対列 C
  assert.equal(col.getAddress(), "Sheet1!C2:C4");
  assert.equal(col.getRowCount(), 3);
  assert.equal(col.getColumnCount(), 1);
});

test("Range.getWorksheet: このレンジが属するシートを取得する", function () {
  const workbook = new MockWorkbook(["Sheet1", "Sheet2"]);
  const sheet2 = workbook.getWorksheet("Sheet2")!;
  const range = sheet2.getRange("A1");

  assert.equal(range.getWorksheet().getName(), "Sheet2");
});

test("Range.clear: contents/formats/all で値・書式を個別または一括でクリアできる", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = workbook.getWorksheet("Sheet1")!;
  const range = sheet.getRange("A1:A1");
  range.setValues([[42]]);
  range.getFormat().getFont().setColor("#0070C0");

  sheet.getRange("A1").clear("contents");
  assert.deepEqual(sheet.getRange("A1").getValues(), [[""]]);
  assert.equal(sheet.getRange("A1").getFormat().getFont().getColor(), "#0070C0");

  sheet.getRange("A1").setValues([[7]]);
  sheet.getRange("A1").clear("formats");
  assert.deepEqual(sheet.getRange("A1").getValues(), [[7]]);
  assert.equal(sheet.getRange("A1").getFormat().getFont().getColor(), "");

  sheet.getRange("A1").getFormat().getFont().setColor("#FF0000");
  sheet.getRange("A1").clear("all");
  assert.deepEqual(sheet.getRange("A1").getValues(), [[""]]);
  assert.equal(sheet.getRange("A1").getFormat().getFont().getColor(), "");
});

test("Range.merge / getMergedAreas: 結合領域を登録し、重なるレンジから検出できる", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = workbook.getWorksheet("Sheet1")!;
  sheet.getRange("A1:B2").merge();

  const overlapping = sheet.getRange("A1:C3").getMergedAreas();
  assert.notEqual(overlapping, undefined);
  assert.equal(overlapping!.getAreaCount(), 1);
  assert.equal(overlapping!.getAreas()[0].getAddress(), "Sheet1!A1:B2");
  assert.equal(overlapping!.getAddress(), "Sheet1!A1:B2");

  const nonOverlapping = sheet.getRange("D4:E5").getMergedAreas();
  assert.equal(nonOverlapping, undefined);
});

test("Worksheet.addComment: 単一セルにコメントを追加できる。複数セルはエラー", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = workbook.getWorksheet("Sheet1")!;

  sheet.addComment("A1", "注記です");
  assert.equal((sheet as any)._getCommentText(0, 0), "注記です");

  assert.throws(function () {
    sheet.addComment(sheet.getRange("A1:B2"), "だめ");
  });
});

test("Table.addRow / addRows / getRowCount: 末尾追加でデータ行数が増える", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = workbook.getWorksheet("Sheet1")!;
  sheet.getRange("A1:B2").setValues([
    ["名前", "点数"],
    ["太郎", 90],
  ]);
  const table = sheet.addTable("A1:B2", true);

  assert.equal(table.getRowCount(), 1);
  table.addRow(-1, ["花子", 80]);
  assert.equal(table.getRowCount(), 2);
  assert.deepEqual(table.getRangeBetweenHeaderAndTotal().getValues(), [
    ["太郎", 90],
    ["花子", 80],
  ]);

  table.addRows(-1, [["次郎", 70], ["三郎", 60]]);
  assert.equal(table.getRowCount(), 4);
  assert.deepEqual(table.getRangeBetweenHeaderAndTotal().getValues(), [
    ["太郎", 90],
    ["花子", 80],
    ["次郎", 70],
    ["三郎", 60],
  ]);
});

test("Workbook.getNames / addNamedItem", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  assert.deepEqual(workbook.getNames(), []);

  workbook.addNamedItem("TaxRate", "=0.1");
  const names = workbook.getNames();
  assert.equal(names.length, 1);
  assert.equal(names[0].getName(), "TaxRate");
  assert.equal(names[0].getFormula(), "=0.1");

  assert.throws(function () {
    workbook.addNamedItem("TaxRate", "=0.2");
  });
});
