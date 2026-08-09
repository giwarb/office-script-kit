// ExcelScript の in-memory モック実装。
//
// tests/harness.ts が src/meta-ops.ts の main() に MockWorkbook を注入して
// テストする。実際の Excel 計算エンジンは持たないため、以下を明確な制約
// として割り切っている(詳細は tests/README.md 参照):
//
//   - 数式は「評価」しない。setFormulas() は文字列を保持するだけで、
//     参照先セルの値からの再計算などは一切行わない。
//   - values(値)と formulas(数式)は独立した内部ストレージ。
//     setValues() は values のみ、setFormulas() は formulas のみを更新する
//     (実際の Excel のように「値を書くと数式ビューも追従する」動作はしない)。
//   - セルは疎な Map で保持する(巨大な2次元配列を確保しない)。
//     未設定セルの値は "" として返す。

/** A1 形式のセル参照(例 "B3")を 0-based の行・列に変換した結果。 */
interface CellPosition {
  row: number;
  col: number;
}

/** A1 形式のレンジアドレス(シート名込み)を解析した結果。 */
interface ParsedAddress {
  sheetName: string;
  rowStart: number;
  rowEnd: number;
  colStart: number;
  colEnd: number;
}

/** 列文字("A", "Z", "AA" 等)を 0-based の列インデックスに変換する。 */
function columnLettersToIndex(letters: string): number {
  let result = 0;
  for (let i = 0; i < letters.length; i++) {
    const code = letters.charCodeAt(i) - 64; // 'A' -> 1
    result = result * 26 + code;
  }
  return result - 1;
}

/** 0-based の列インデックスを列文字に変換する。 */
function indexToColumnLetters(index: number): string {
  let n = index + 1;
  let letters = "";
  while (n > 0) {
    const rem = (n - 1) % 26;
    letters = String.fromCharCode(65 + rem) + letters;
    n = Math.floor((n - 1) / 26);
  }
  return letters;
}

/** "B3" のような単一セル参照を解析する。 */
function parseCellRef(ref: string): CellPosition {
  const m = /^([A-Za-z]+)(\d+)$/.exec(ref.trim());
  if (!m) {
    throw new Error("不正なセル参照です: " + ref);
  }
  return {
    col: columnLettersToIndex(m[1].toUpperCase()),
    row: parseInt(m[2], 10) - 1,
  };
}

/**
 * "Sheet1!A1:B3" / "'My Sheet'!A1" / "A1:B3" / "A1" 形式のアドレスを解析する。
 * シート名省略時は defaultSheetName を使う。
 */
function parseAddress(address: string, defaultSheetName: string): ParsedAddress {
  let sheetName = defaultSheetName;
  let rangePart = address;

  const bangIndex = address.indexOf("!");
  if (bangIndex >= 0) {
    let rawSheet = address.slice(0, bangIndex);
    if (rawSheet.length >= 2 && rawSheet.startsWith("'") && rawSheet.endsWith("'")) {
      rawSheet = rawSheet.slice(1, -1).replace(/''/g, "'");
    }
    sheetName = rawSheet;
    rangePart = address.slice(bangIndex + 1);
  }

  const parts = rangePart.split(":");
  if (parts.length === 1) {
    const cell = parseCellRef(parts[0]);
    return { sheetName: sheetName, rowStart: cell.row, rowEnd: cell.row, colStart: cell.col, colEnd: cell.col };
  }
  if (parts.length === 2) {
    const c1 = parseCellRef(parts[0]);
    const c2 = parseCellRef(parts[1]);
    return {
      sheetName: sheetName,
      rowStart: Math.min(c1.row, c2.row),
      rowEnd: Math.max(c1.row, c2.row),
      colStart: Math.min(c1.col, c2.col),
      colEnd: Math.max(c1.col, c2.col),
    };
  }
  throw new Error("不正なアドレスです: " + address);
}

export class MockRange implements ExcelScript.Range {
  private sheet: MockWorksheet;
  private rowStart: number;
  private rowEnd: number;
  private colStart: number;
  private colEnd: number;

  constructor(sheet: MockWorksheet, rowStart: number, colStart: number, rowEnd: number, colEnd: number) {
    this.sheet = sheet;
    this.rowStart = rowStart;
    this.rowEnd = rowEnd;
    this.colStart = colStart;
    this.colEnd = colEnd;
  }

  getValues(): ExcelScript.CellValue[][] {
    const rows: ExcelScript.CellValue[][] = [];
    for (let r = this.rowStart; r <= this.rowEnd; r++) {
      const row: ExcelScript.CellValue[] = [];
      for (let c = this.colStart; c <= this.colEnd; c++) {
        row.push(this.sheet._getValue(r, c));
      }
      rows.push(row);
    }
    return rows;
  }

  setValues(values: ExcelScript.CellValue[][]): void {
    const rowCount = this.getRowCount();
    const colCount = this.getColumnCount();
    const actualCols = values.length > 0 ? values[0].length : 0;
    const dimensionsMatch =
      values.length === rowCount && values.every(function (row) { return row.length === colCount; });
    if (!dimensionsMatch) {
      throw new Error(
        "setValues: 値の寸法(" + values.length + "x" + actualCols + ")がレンジの寸法(" +
          rowCount + "x" + colCount + ")と一致しません: " + this.getAddress()
      );
    }
    for (let r = 0; r < rowCount; r++) {
      for (let c = 0; c < colCount; c++) {
        this.sheet._setValue(this.rowStart + r, this.colStart + c, values[r][c]);
      }
    }
  }

  getFormulas(): string[][] {
    const rows: string[][] = [];
    for (let r = this.rowStart; r <= this.rowEnd; r++) {
      const row: string[] = [];
      for (let c = this.colStart; c <= this.colEnd; c++) {
        row.push(this.sheet._getFormula(r, c));
      }
      rows.push(row);
    }
    return rows;
  }

  setFormulas(formulas: string[][]): void {
    const rowCount = this.getRowCount();
    const colCount = this.getColumnCount();
    const actualCols = formulas.length > 0 ? formulas[0].length : 0;
    const dimensionsMatch =
      formulas.length === rowCount && formulas.every(function (row) { return row.length === colCount; });
    if (!dimensionsMatch) {
      throw new Error(
        "setFormulas: 値の寸法(" + formulas.length + "x" + actualCols + ")がレンジの寸法(" +
          rowCount + "x" + colCount + ")と一致しません: " + this.getAddress()
      );
    }
    for (let r = 0; r < rowCount; r++) {
      for (let c = 0; c < colCount; c++) {
        this.sheet._setFormula(this.rowStart + r, this.colStart + c, formulas[r][c]);
      }
    }
  }

  getRowCount(): number {
    return this.rowEnd - this.rowStart + 1;
  }

  getColumnCount(): number {
    return this.colEnd - this.colStart + 1;
  }

  getAddress(): string {
    const sheetName = this.sheet.getName();
    const start = indexToColumnLetters(this.colStart) + (this.rowStart + 1);
    if (this.rowStart === this.rowEnd && this.colStart === this.colEnd) {
      return sheetName + "!" + start;
    }
    const end = indexToColumnLetters(this.colEnd) + (this.rowEnd + 1);
    return sheetName + "!" + start + ":" + end;
  }
}

export class MockWorksheet implements ExcelScript.Worksheet {
  private workbook: MockWorkbook;
  private name: string;
  private values: Map<string, ExcelScript.CellValue> = new Map();
  private formulas: Map<string, string> = new Map();
  private tables: MockTable[] = [];

  constructor(workbook: MockWorkbook, name: string) {
    this.workbook = workbook;
    this.name = name;
  }

  getName(): string {
    return this.name;
  }

  setName(name: string): void {
    this.name = name;
  }

  getRange(address?: string): ExcelScript.Range {
    if (address === undefined) {
      throw new Error(
        "MockWorksheet.getRange(): アドレス省略時(シート全体)の取得はこのモックでは未実装です。target を明示してください。"
      );
    }
    const parsed = parseAddress(address, this.name);
    if (parsed.sheetName !== this.name) {
      throw new Error(
        "MockWorksheet.getRange(): アドレスのシート名 '" + parsed.sheetName +
          "' が現在のシート '" + this.name + "' と一致しません。workbook.getWorksheet() で対象シートを解決してから呼び出してください。"
      );
    }
    return new MockRange(this, parsed.rowStart, parsed.colStart, parsed.rowEnd, parsed.colEnd);
  }

  getUsedRange(): ExcelScript.Range | undefined {
    let minRow = Infinity;
    let minCol = Infinity;
    let maxRow = -Infinity;
    let maxCol = -Infinity;

    const consider = function (key: string) {
      const parts = key.split(",");
      const r = Number(parts[0]);
      const c = Number(parts[1]);
      if (r < minRow) minRow = r;
      if (c < minCol) minCol = c;
      if (r > maxRow) maxRow = r;
      if (c > maxCol) maxCol = c;
    };
    this.values.forEach(function (_value, key) { consider(key); });
    this.formulas.forEach(function (_value, key) { consider(key); });

    if (minRow === Infinity) {
      return undefined;
    }
    return new MockRange(this, minRow, minCol, maxRow, maxCol);
  }

  getTables(): ExcelScript.Table[] {
    return this.tables.slice();
  }

  getTable(name: string): ExcelScript.Table | undefined {
    return this.tables.find(function (t) { return t.getName() === name; });
  }

  // --- 以下は MockRange / テストコードから使う内部ヘルパー(ExcelScript API ではない) ---

  _getValue(row: number, col: number): ExcelScript.CellValue {
    const v = this.values.get(row + "," + col);
    return v === undefined ? "" : v;
  }

  _setValue(row: number, col: number, value: ExcelScript.CellValue): void {
    this.values.set(row + "," + col, value);
  }

  _getFormula(row: number, col: number): string {
    const f = this.formulas.get(row + "," + col);
    if (f !== undefined) {
      return f;
    }
    const v = this._getValue(row, col);
    return v === "" ? "" : String(v);
  }

  _setFormula(row: number, col: number, formula: string): void {
    this.formulas.set(row + "," + col, formula);
  }
}

/**
 * 最小限の Table モック。現時点では createTable 相当の操作を持たないため
 * インスタンス化する経路はないが、型の置き場所として用意しておく
 * (T003 以降でテーブル操作を実装する際に育てる)。
 */
export class MockTable implements ExcelScript.Table {
  private name: string;

  constructor(name: string) {
    this.name = name;
  }

  getName(): string {
    return this.name;
  }
}

export class MockWorkbook implements ExcelScript.Workbook {
  private worksheets: MockWorksheet[] = [];
  private activeSheetName: string;

  constructor(sheetNames?: string[]) {
    const names = sheetNames && sheetNames.length > 0 ? sheetNames : ["Sheet1"];
    for (const name of names) {
      this.worksheets.push(new MockWorksheet(this, name));
    }
    this.activeSheetName = names[0];
  }

  getWorksheets(): ExcelScript.Worksheet[] {
    return this.worksheets.slice();
  }

  getWorksheet(name: string): ExcelScript.Worksheet | undefined {
    return this.worksheets.find(function (w) { return w.getName() === name; });
  }

  getActiveWorksheet(): ExcelScript.Worksheet {
    const sheet = this.getWorksheet(this.activeSheetName);
    if (!sheet) {
      throw new Error("MockWorkbook: アクティブシート '" + this.activeSheetName + "' が見つかりません。");
    }
    return sheet;
  }

  addWorksheet(name?: string): ExcelScript.Worksheet {
    const finalName = name || this._generateSheetName();
    if (this.getWorksheet(finalName)) {
      throw new Error("MockWorkbook.addWorksheet: シート名 '" + finalName + "' は既に存在します。");
    }
    const sheet = new MockWorksheet(this, finalName);
    this.worksheets.push(sheet);
    return sheet;
  }

  /** テスト用ヘルパー: アクティブシートを切り替える(ExcelScript 標準 API にはない)。 */
  setActiveWorksheet(name: string): void {
    if (!this.getWorksheet(name)) {
      throw new Error("MockWorkbook.setActiveWorksheet: シート '" + name + "' が見つかりません。");
    }
    this.activeSheetName = name;
  }

  private _generateSheetName(): string {
    let i = this.worksheets.length + 1;
    while (this.getWorksheet("Sheet" + i)) {
      i++;
    }
    return "Sheet" + i;
  }
}
