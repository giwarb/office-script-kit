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

/** MockWorksheet が保持する結合セル領域(0-based の絶対行・列範囲)。 */
interface MergedArea {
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

  getRowIndex(): number {
    return this.rowStart;
  }

  getColumnIndex(): number {
    return this.colStart;
  }

  getNumberFormats(): string[][] {
    const rows: string[][] = [];
    for (let r = this.rowStart; r <= this.rowEnd; r++) {
      const row: string[] = [];
      for (let c = this.colStart; c <= this.colEnd; c++) {
        row.push(this.sheet._getNumberFormat(r, c));
      }
      rows.push(row);
    }
    return rows;
  }

  setNumberFormats(numberFormats: string[][]): void {
    const rowCount = this.getRowCount();
    const colCount = this.getColumnCount();
    const dimensionsMatch =
      numberFormats.length === rowCount && numberFormats.every(function (row) { return row.length === colCount; });
    if (!dimensionsMatch) {
      throw new Error("setNumberFormats: 値の寸法がレンジの寸法と一致しません: " + this.getAddress());
    }
    for (let r = 0; r < rowCount; r++) {
      for (let c = 0; c < colCount; c++) {
        this.sheet._setNumberFormat(this.rowStart + r, this.colStart + c, numberFormats[r][c]);
      }
    }
  }

  getFormat(): ExcelScript.RangeFormat {
    return new MockRangeFormat(this.sheet, this.rowStart, this.colStart, this.rowEnd, this.colEnd);
  }

  /**
   * このレンジの左上セルからの相対位置(0-based)で単一セルのレンジを返す。
   * 実際の ExcelScript の Range.getCell() と同じ、範囲外(ワークシート内で
   * あれば)も許容する仕様(このモックでは境界チェックは省略)。
   */
  getCell(row: number, column: number): ExcelScript.Range {
    const r = this.rowStart + row;
    const c = this.colStart + column;
    return new MockRange(this.sheet, r, c, r, c);
  }

  /** レンジ内の指定列(0-based、このレンジ内での相対位置)を返す。 */
  getColumn(column: number): ExcelScript.Range {
    const c = this.colStart + column;
    return new MockRange(this.sheet, this.rowStart, c, this.rowEnd, c);
  }

  getWorksheet(): ExcelScript.Worksheet {
    return this.sheet;
  }

  /**
   * 値・書式をクリアする。このモックでは "contents"(値・数式のみ)、
   * "formats"(フォント色・塗り・表示形式のみ)、"all"(両方)のみ対応する
   * (本プロジェクトが実際に使う3種類。他の ClearApplyTo 値は未対応)。
   */
  clear(applyTo?: ExcelScript.RangeClearApplyTo): void {
    const mode = applyTo === undefined ? "all" : applyTo;
    for (let r = this.rowStart; r <= this.rowEnd; r++) {
      for (let c = this.colStart; c <= this.colEnd; c++) {
        if (mode === "contents" || mode === "all") {
          this.sheet._clearValue(r, c);
        }
        if (mode === "formats" || mode === "all") {
          this.sheet._clearFormat(r, c);
        }
      }
    }
  }

  /**
   * このレンジに重なる結合セル領域を返す。重なりが無ければ undefined
   * (実際の ExcelScript の Range.getMergedAreas() の仕様どおり)。
   */
  getMergedAreas(): ExcelScript.RangeAreas | undefined {
    const areas = this.sheet._getMergedAreasOverlapping(this.rowStart, this.colStart, this.rowEnd, this.colEnd);
    if (areas.length === 0) {
      return undefined;
    }
    const ranges = areas.map((a) => new MockRange(this.sheet, a.rowStart, a.colStart, a.rowEnd, a.colEnd));
    return new MockRangeAreas(this.sheet, ranges);
  }

  /**
   * このレンジのセルを1つの結合セルにする。across: true は行ごとに個別結合。
   * テスト用フィクスチャ(MERGED_CELL 検証)として最小限のみ実装する。
   */
  merge(across?: boolean): void {
    if (across) {
      for (let r = this.rowStart; r <= this.rowEnd; r++) {
        this.sheet._addMergedArea(r, this.colStart, r, this.colEnd);
      }
    } else {
      this.sheet._addMergedArea(this.rowStart, this.colStart, this.rowEnd, this.colEnd);
    }
  }
}

/**
 * Range.getMergedAreas() の戻り値。本プロジェクトで使うメンバ(getAreas/
 * getAreaCount/getAddress)だけを実装する。
 */
class MockRangeAreas implements ExcelScript.RangeAreas {
  private sheet: MockWorksheet;
  private ranges: MockRange[];

  constructor(sheet: MockWorksheet, ranges: MockRange[]) {
    this.sheet = sheet;
    this.ranges = ranges;
  }

  getAreas(): ExcelScript.Range[] {
    return this.ranges.slice();
  }

  getAreaCount(): number {
    return this.ranges.length;
  }

  getAddress(): string {
    return this.ranges.map((r) => r.getAddress()).join(", ");
  }
}

/**
 * Range.getFormat() の戻り値。フォント・塗りつぶしの設定用オブジェクトを
 * 束ねるだけで、状態は持たない(実体は MockWorksheet の Map)。
 */
class MockRangeFormat implements ExcelScript.RangeFormat {
  private sheet: MockWorksheet;
  private rowStart: number;
  private colStart: number;
  private rowEnd: number;
  private colEnd: number;

  constructor(sheet: MockWorksheet, rowStart: number, colStart: number, rowEnd: number, colEnd: number) {
    this.sheet = sheet;
    this.rowStart = rowStart;
    this.colStart = colStart;
    this.rowEnd = rowEnd;
    this.colEnd = colEnd;
  }

  getFont(): ExcelScript.RangeFont {
    return new MockRangeFont(this.sheet, this.rowStart, this.colStart, this.rowEnd, this.colEnd);
  }

  getFill(): ExcelScript.RangeFill {
    return new MockRangeFill(this.sheet, this.rowStart, this.colStart, this.rowEnd, this.colEnd);
  }
}

class MockRangeFont implements ExcelScript.RangeFont {
  private sheet: MockWorksheet;
  private rowStart: number;
  private colStart: number;
  private rowEnd: number;
  private colEnd: number;

  constructor(sheet: MockWorksheet, rowStart: number, colStart: number, rowEnd: number, colEnd: number) {
    this.sheet = sheet;
    this.rowStart = rowStart;
    this.colStart = colStart;
    this.rowEnd = rowEnd;
    this.colEnd = colEnd;
  }

  /**
   * 実際の ExcelScript と同様、複数セルにまたがるレンジでは先頭セル
   * (行0・列0)の値だけを返す(混在していても検知できない、という
   * 実機の制約をそのまま再現している)。
   */
  getColor(): string {
    return this.sheet._getFontColor(this.rowStart, this.colStart);
  }

  setColor(color: string): void {
    for (let r = this.rowStart; r <= this.rowEnd; r++) {
      for (let c = this.colStart; c <= this.colEnd; c++) {
        this.sheet._setFontColor(r, c, color);
      }
    }
  }

  getBold(): boolean {
    return this.sheet._getBold(this.rowStart, this.colStart);
  }

  setBold(bold: boolean): void {
    for (let r = this.rowStart; r <= this.rowEnd; r++) {
      for (let c = this.colStart; c <= this.colEnd; c++) {
        this.sheet._setBold(r, c, bold);
      }
    }
  }
}

class MockRangeFill implements ExcelScript.RangeFill {
  private sheet: MockWorksheet;
  private rowStart: number;
  private colStart: number;
  private rowEnd: number;
  private colEnd: number;

  constructor(sheet: MockWorksheet, rowStart: number, colStart: number, rowEnd: number, colEnd: number) {
    this.sheet = sheet;
    this.rowStart = rowStart;
    this.colStart = colStart;
    this.rowEnd = rowEnd;
    this.colEnd = colEnd;
  }

  /** 複数セルにまたがるレンジでは先頭セル(行0・列0)の値だけを返す(RangeFont.getColor() と同様)。 */
  getColor(): string {
    return this.sheet._getFillColor(this.rowStart, this.colStart);
  }

  setColor(color: string): void {
    for (let r = this.rowStart; r <= this.rowEnd; r++) {
      for (let c = this.colStart; c <= this.colEnd; c++) {
        this.sheet._setFillColor(r, c, color);
      }
    }
  }
}

export class MockWorksheet implements ExcelScript.Worksheet {
  private workbook: MockWorkbook;
  private name: string;
  private visibility: ExcelScript.SheetVisibility = "Visible";
  private values: Map<string, ExcelScript.CellValue> = new Map();
  private formulas: Map<string, string> = new Map();
  private fontColors: Map<string, string> = new Map();
  private bold: Map<string, boolean> = new Map();
  private fillColors: Map<string, string> = new Map();
  private numberFormats: Map<string, string> = new Map();
  private tables: MockTable[] = [];
  private mergedAreas: MergedArea[] = [];
  private comments: Map<string, MockComment> = new Map();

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

  getVisibility(): ExcelScript.SheetVisibility {
    return this.visibility;
  }

  setVisibility(visibility: ExcelScript.SheetVisibility): void {
    this.visibility = visibility;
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

  addTable(address: string, hasHeaders: boolean): ExcelScript.Table {
    const parsed = parseAddress(address, this.name);
    if (parsed.sheetName !== this.name) {
      throw new Error(
        "MockWorksheet.addTable(): アドレスのシート名 '" + parsed.sheetName +
          "' が現在のシート '" + this.name + "' と一致しません。"
      );
    }
    const name = this.workbook._generateTableName();
    const table = new MockTable(this, name, parsed.rowStart, parsed.colStart, parsed.rowEnd, parsed.colEnd, hasHeaders);
    this.tables.push(table);
    return table;
  }

  /**
   * 指定セルにコメントを追加する。cellAddress が単一セルでない場合は
   * 実際の ExcelScript(InvalidArgument)と同様にエラーにする。
   */
  addComment(cellAddress: ExcelScript.Range | string, content: string, contentType?: ExcelScript.CommentContentType): ExcelScript.Comment {
    let row: number;
    let col: number;
    if (typeof cellAddress === "string") {
      const parsed = parseAddress(cellAddress, this.name);
      if (parsed.sheetName !== this.name) {
        throw new Error(
          "MockWorksheet.addComment(): アドレスのシート名 '" + parsed.sheetName +
            "' が現在のシート '" + this.name + "' と一致しません。"
        );
      }
      row = parsed.rowStart;
      col = parsed.colStart;
      if (parsed.rowStart !== parsed.rowEnd || parsed.colStart !== parsed.colEnd) {
        throw new Error("MockWorksheet.addComment(): cellAddress は単一セルを指定してください: " + cellAddress);
      }
    } else {
      if (cellAddress.getRowCount() !== 1 || cellAddress.getColumnCount() !== 1) {
        throw new Error("MockWorksheet.addComment(): cellAddress は単一セルを指定してください: " + cellAddress.getAddress());
      }
      row = cellAddress.getRowIndex();
      col = cellAddress.getColumnIndex();
    }
    const comment = new MockComment(content, contentType || "plain");
    this.comments.set(row + "," + col, comment);
    return comment;
  }

  // --- 以下は MockRange / テストコードから使う内部ヘルパー(ExcelScript API ではない) ---

  _clearValue(row: number, col: number): void {
    this.values.delete(row + "," + col);
    this.formulas.delete(row + "," + col);
  }

  _clearFormat(row: number, col: number): void {
    this.fontColors.delete(row + "," + col);
    this.bold.delete(row + "," + col);
    this.fillColors.delete(row + "," + col);
    this.numberFormats.delete(row + "," + col);
  }

  _addMergedArea(rowStart: number, colStart: number, rowEnd: number, colEnd: number): void {
    this.mergedAreas.push({ rowStart: rowStart, colStart: colStart, rowEnd: rowEnd, colEnd: colEnd });
  }

  /** このシートに登録済みの結合領域のうち、指定した矩形と重なるものだけを返す。 */
  _getMergedAreasOverlapping(rowStart: number, colStart: number, rowEnd: number, colEnd: number): MergedArea[] {
    return this.mergedAreas.filter(function (a) {
      return a.rowStart <= rowEnd && a.rowEnd >= rowStart && a.colStart <= colEnd && a.colEnd >= colStart;
    });
  }

  /** テスト用ヘルパー: 指定セルに付いたコメント本文を取得する(ExcelScript API ではない)。 */
  _getCommentText(row: number, col: number): string | undefined {
    const c = this.comments.get(row + "," + col);
    return c ? c.getContent() : undefined;
  }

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

  _getFontColor(row: number, col: number): string {
    const v = this.fontColors.get(row + "," + col);
    return v === undefined ? "" : v;
  }

  _setFontColor(row: number, col: number, color: string): void {
    this.fontColors.set(row + "," + col, color);
  }

  _getBold(row: number, col: number): boolean {
    const v = this.bold.get(row + "," + col);
    return v === undefined ? false : v;
  }

  _setBold(row: number, col: number, bold: boolean): void {
    this.bold.set(row + "," + col, bold);
  }

  _getFillColor(row: number, col: number): string {
    const v = this.fillColors.get(row + "," + col);
    return v === undefined ? "" : v;
  }

  _setFillColor(row: number, col: number, color: string): void {
    this.fillColors.set(row + "," + col, color);
  }

  _getNumberFormat(row: number, col: number): string {
    const v = this.numberFormats.get(row + "," + col);
    return v === undefined ? "General" : v;
  }

  _setNumberFormat(row: number, col: number, format: string): void {
    this.numberFormats.set(row + "," + col, format);
  }
}

/**
 * Table モック。MockWorksheet.addTable() 経由でのみ生成する
 * (createTable 相当の op 自体は C 群であり T003 のスコープ外だが、
 * 観察系のテスト用フィクスチャとしてテーブルを用意できる必要があるため
 * addTable だけ先行実装している)。
 */
export class MockTable implements ExcelScript.Table {
  private sheet: MockWorksheet;
  private name: string;
  private rowStart: number;
  private colStart: number;
  private rowEnd: number;
  private colEnd: number;
  private hasHeaders: boolean;

  constructor(
    sheet: MockWorksheet,
    name: string,
    rowStart: number,
    colStart: number,
    rowEnd: number,
    colEnd: number,
    hasHeaders: boolean
  ) {
    this.sheet = sheet;
    this.name = name;
    this.rowStart = rowStart;
    this.colStart = colStart;
    this.rowEnd = rowEnd;
    this.colEnd = colEnd;
    this.hasHeaders = hasHeaders;
  }

  getName(): string {
    return this.name;
  }

  setName(name: string): void {
    this.name = name;
  }

  getRange(): ExcelScript.Range {
    return new MockRange(this.sheet, this.rowStart, this.colStart, this.rowEnd, this.colEnd);
  }

  getHeaderRowRange(): ExcelScript.Range {
    if (!this.hasHeaders) {
      throw new Error("MockTable.getHeaderRowRange(): テーブル '" + this.name + "' はヘッダを持ちません。");
    }
    return new MockRange(this.sheet, this.rowStart, this.colStart, this.rowStart, this.colEnd);
  }

  getRangeBetweenHeaderAndTotal(): ExcelScript.Range {
    const dataRowStart = this.hasHeaders ? this.rowStart + 1 : this.rowStart;
    if (dataRowStart > this.rowEnd) {
      throw new Error("MockTable.getRangeBetweenHeaderAndTotal(): テーブル '" + this.name + "' にデータ行がありません。");
    }
    return new MockRange(this.sheet, dataRowStart, this.colStart, this.rowEnd, this.colEnd);
  }

  getRowCount(): number {
    return this.rowEnd - this.rowStart + 1 - (this.hasHeaders ? 1 : 0);
  }

  addRow(index?: number, values?: ExcelScript.CellValue[]): void {
    this.addRows(index, values ? [values] : undefined);
  }

  /**
   * index 省略/null/-1 は末尾追加。それ以外はデータ本体内(0-based)への
   * 挿入とし、挿入位置以降の既存行をシート上で下にシフトしてから書き込む。
   * 本プロジェクトの appendRows は末尾追加のみ使うが、実際の
   * ExcelScript.Table.addRows の index 引数もサポートしておく。
   */
  addRows(index?: number, values?: ExcelScript.CellValue[][]): void {
    if (!values || values.length === 0) {
      return;
    }
    const dataRowCount = this.getRowCount();
    const insertOffset =
      index === undefined || index === null || index === -1
        ? dataRowCount
        : Math.max(0, Math.min(index, dataRowCount));
    const dataStartRow = this.hasHeaders ? this.rowStart + 1 : this.rowStart;
    const insertRow = dataStartRow + insertOffset;
    const rowsToInsert = values.length;

    if (insertOffset < dataRowCount) {
      for (let r = this.rowEnd; r >= insertRow; r--) {
        for (let c = this.colStart; c <= this.colEnd; c++) {
          this.sheet._setValue(r + rowsToInsert, c, this.sheet._getValue(r, c));
          this.sheet._setFormula(r + rowsToInsert, c, this.sheet._getFormula(r, c));
        }
      }
    }
    for (let i = 0; i < rowsToInsert; i++) {
      const row = values[i];
      for (let c = 0; c <= this.colEnd - this.colStart; c++) {
        this.sheet._setValue(insertRow + i, this.colStart + c, c < row.length ? row[c] : "");
      }
    }
    this.rowEnd += rowsToInsert;
  }
}

/** Worksheet.addComment() が返すコメントモック。本プロジェクトで使う面(getContent)だけを実装する。 */
class MockComment implements ExcelScript.Comment {
  private content: string;
  private contentType: ExcelScript.CommentContentType;

  constructor(content: string, contentType: ExcelScript.CommentContentType) {
    this.content = content;
    this.contentType = contentType;
  }

  getContent(): string {
    return this.content;
  }

  /** テスト用ヘルパー: コンテンツ種別を取得する(ExcelScript API ではない)。 */
  _getContentType(): ExcelScript.CommentContentType {
    return this.contentType;
  }
}

/** Workbook.getNames() が返す定義名モック。 */
export class MockNamedItem implements ExcelScript.NamedItem {
  private name: string;
  private reference: string;
  private comment?: string;

  constructor(name: string, reference: string, comment?: string) {
    this.name = name;
    this.reference = reference;
    this.comment = comment;
  }

  getName(): string {
    return this.name;
  }

  getFormula(): string {
    return this.reference;
  }

  /** テスト用ヘルパー: コメントを取得する(ExcelScript API ではない)。 */
  _getComment(): string | undefined {
    return this.comment;
  }
}

export class MockWorkbook implements ExcelScript.Workbook {
  private worksheets: MockWorksheet[] = [];
  // アクティブシートはシート名の文字列ではなく配列内インデックスで保持する。
  // 名前で保持すると MockWorksheet.setName() でシート名を変更した際に
  // 追従できず、以後 getActiveWorksheet() が例外を投げてしまう
  // (T002 レビュー [nit] で指摘済み)。インデックス保持ならリネームの影響を
  // 受けない。
  private activeSheetIndex: number = 0;
  private namedItems: MockNamedItem[] = [];
  private tableNameSeq: number = 1;

  constructor(sheetNames?: string[]) {
    const names = sheetNames && sheetNames.length > 0 ? sheetNames : ["Sheet1"];
    for (const name of names) {
      this.worksheets.push(new MockWorksheet(this, name));
    }
    this.activeSheetIndex = 0;
  }

  getWorksheets(): ExcelScript.Worksheet[] {
    return this.worksheets.slice();
  }

  getWorksheet(name: string): ExcelScript.Worksheet | undefined {
    return this.worksheets.find(function (w) { return w.getName() === name; });
  }

  getActiveWorksheet(): ExcelScript.Worksheet {
    const sheet = this.worksheets[this.activeSheetIndex];
    if (!sheet) {
      throw new Error("MockWorkbook: アクティブシート(index " + this.activeSheetIndex + ")が見つかりません。");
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

  getNames(): ExcelScript.NamedItem[] {
    return this.namedItems.slice();
  }

  addNamedItem(name: string, reference: string, comment?: string): ExcelScript.NamedItem {
    if (this.namedItems.some(function (n) { return n.getName() === name; })) {
      throw new Error("MockWorkbook.addNamedItem: 定義名 '" + name + "' は既に存在します。");
    }
    const item = new MockNamedItem(name, reference, comment);
    this.namedItems.push(item);
    return item;
  }

  /** テスト用ヘルパー: アクティブシートを切り替える(ExcelScript 標準 API にはない)。 */
  setActiveWorksheet(name: string): void {
    const index = this.worksheets.findIndex(function (w) { return w.getName() === name; });
    if (index < 0) {
      throw new Error("MockWorkbook.setActiveWorksheet: シート '" + name + "' が見つかりません。");
    }
    this.activeSheetIndex = index;
  }

  /** MockWorksheet.addTable() から呼ばれる、ワークブック全体で一意なテーブル名を採番する内部ヘルパー。 */
  _generateTableName(): string {
    let name = "Table" + this.tableNameSeq;
    while (this._isTableNameTaken(name)) {
      this.tableNameSeq++;
      name = "Table" + this.tableNameSeq;
    }
    this.tableNameSeq++;
    return name;
  }

  private _isTableNameTaken(name: string): boolean {
    return this.worksheets.some(function (w) {
      return w.getTables().some(function (t) { return t.getName() === name; });
    });
  }

  private _generateSheetName(): string {
    let i = this.worksheets.length + 1;
    while (this.getWorksheet("Sheet" + i)) {
      i++;
    }
    return "Sheet" + i;
  }
}
