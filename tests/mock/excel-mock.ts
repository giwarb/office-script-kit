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

/** MockWorksheet が保持するフリーズペイン状態(行・列とも 0 は固定なし)。 */
interface FreezePanesState {
  rows: number;
  columns: number;
}

/** 列幅・行の既定値。実際の Excel の既定列幅(約 8.43 文字 = 64px 相当)を単純化した定数。 */
var DEFAULT_COLUMN_WIDTH = 64;

// 実際の Excel のシート最大行数・列数(XFD列 = 16384列、1048576行)。
// getEntireRow()/getEntireColumn() で「シート全体の行/列」を表現する際の
// 上限値としてのみ使う(この行数・列数分のセルを実際に確保するわけではなく、
// 疎な Map 上の座標として扱うだけなので、この定数を使っても巨大な配列は
// 生成されない)。
var MAX_MOCK_ROWS = 1048576;
var MAX_MOCK_COLUMNS = 16384;

/**
 * insert/delete 系の行・列シフトで、Map<"row,col"[,rest], V> 形式のキーを
 * 持つ内部ストレージを一括で書き換えるための共通ヘルパー。
 * mapKeyTransform(row, col) が { keep:false } を返したエントリは削除し、
 * { keep:true, newRow?, newCol? } を返したエントリは新しい座標に移動する
 * (未指定の座標は元の値のまま)。3要素以上のキー("row,col,index" 等)は
 * 先頭2要素だけを座標として解釈し、残りはそのまま引き継ぐ。
 */
function shiftKeyedMap(
  map: Map<string, unknown>,
  mapKeyTransform: (row: number, col: number) => { keep: boolean; newRow?: number; newCol?: number }
): void {
  const moves: Array<{ oldKey: string; newKey: string | null; value: unknown }> = [];
  map.forEach(function (value, key) {
    const parts = key.split(",");
    const row = Number(parts[0]);
    const col = Number(parts[1]);
    const rest = parts.length > 2 ? "," + parts.slice(2).join(",") : "";
    const result = mapKeyTransform(row, col);
    if (!result.keep) {
      moves.push({ oldKey: key, newKey: null, value: value });
      return;
    }
    if (result.newRow === undefined && result.newCol === undefined) {
      return; // 座標変更なし。何もしない。
    }
    const newRow = result.newRow === undefined ? row : result.newRow;
    const newCol = result.newCol === undefined ? col : result.newCol;
    moves.push({ oldKey: key, newKey: newRow + "," + newCol + rest, value: value });
  });
  for (const m of moves) {
    map.delete(m.oldKey);
  }
  for (const m of moves) {
    if (m.newKey !== null) {
      map.set(m.newKey, m.value);
    }
  }
}

/**
 * 矩形領域(MergedArea 形状)を insert(行方向)に合わせてシフトする共通
 * ヘルパー。結合セル領域(mergedAreas)と条件付き書式の対象領域
 * (conditionalFormats[].area)の両方で使う(レビュー Round 1 [must 1] 対応:
 * 以前は conditionalFormats がシフト対象から漏れていた)。
 */
function shiftAreaForInsertRows(a: MergedArea, colStart: number, colEnd: number, rowIndex: number, count: number): MergedArea {
  if (a.colEnd < colStart || a.colStart > colEnd) {
    return a; // 列範囲が重ならないので無関係
  }
  if (a.rowStart >= rowIndex) {
    return { rowStart: a.rowStart + count, rowEnd: a.rowEnd + count, colStart: a.colStart, colEnd: a.colEnd };
  }
  if (a.rowEnd >= rowIndex) {
    // 挿入位置が領域の途中に来るケース(挿入位置より下側だけ延びる、簡易な扱い)。
    return { rowStart: a.rowStart, rowEnd: a.rowEnd + count, colStart: a.colStart, colEnd: a.colEnd };
  }
  return a;
}

/** shiftAreaForInsertRows の列版(insertColumns 用)。 */
function shiftAreaForInsertColumns(a: MergedArea, rowStart: number, rowEnd: number, colIndex: number, count: number): MergedArea {
  if (a.rowEnd < rowStart || a.rowStart > rowEnd) {
    return a;
  }
  if (a.colStart >= colIndex) {
    return { rowStart: a.rowStart, rowEnd: a.rowEnd, colStart: a.colStart + count, colEnd: a.colEnd + count };
  }
  if (a.colEnd >= colIndex) {
    return { rowStart: a.rowStart, rowEnd: a.rowEnd, colStart: a.colStart, colEnd: a.colEnd + count };
  }
  return a;
}

/**
 * 矩形領域を delete(行方向)に合わせてシフト・縮小する共通ヘルパー。
 * レビュー Round 1 [must 2] 対応: 削除範囲が領域の内部だけを削るケース
 * (部分オーバーラップ)でも、領域の寸法を正しく縮める。戻り値 null は
 * 「領域が削除範囲に完全に含まれ、消滅した」ことを示す。
 *
 * 部分オーバーラップの縮小式(delete 範囲 [rowIndex, deleteEnd]、count 行削除):
 *   newRowStart = rowStart < rowIndex ? rowStart : rowIndex
 *   newRowEnd   = rowEnd <= deleteEnd ? rowIndex - 1 : rowEnd - count
 * (削除範囲の前後どちらか片方だけが重なるケース、両側とも重ならず領域が
 * 削除範囲を完全に包含するケースのいずれでも、この2式で正しい結果になる。
 * 削除で失われる中間部分を取り除いた上で、削除範囲より後ろに残る部分だけ
 * count 行分シフトする、という考え方に基づく)。
 */
function shiftAreaForDeleteRows(
  a: MergedArea,
  colStart: number,
  colEnd: number,
  rowIndex: number,
  deleteEnd: number,
  count: number
): MergedArea | null {
  if (a.colEnd < colStart || a.colStart > colEnd) {
    return a; // 列範囲が重ならないので無関係
  }
  if (a.rowStart >= rowIndex && a.rowEnd <= deleteEnd) {
    return null; // 削除範囲に完全に含まれる → 消滅
  }
  if (a.rowEnd < rowIndex) {
    return a; // 削除範囲より完全に前 → 無関係
  }
  if (a.rowStart > deleteEnd) {
    return { rowStart: a.rowStart - count, rowEnd: a.rowEnd - count, colStart: a.colStart, colEnd: a.colEnd }; // 完全に後ろ → シフトのみ
  }
  // 部分オーバーラップ: 重なった分だけ縮める
  const newRowStart = a.rowStart < rowIndex ? a.rowStart : rowIndex;
  const newRowEnd = a.rowEnd <= deleteEnd ? rowIndex - 1 : a.rowEnd - count;
  return { rowStart: newRowStart, rowEnd: newRowEnd, colStart: a.colStart, colEnd: a.colEnd };
}

/** shiftAreaForDeleteRows の列版(deleteColumns 用)。 */
function shiftAreaForDeleteColumns(
  a: MergedArea,
  rowStart: number,
  rowEnd: number,
  colIndex: number,
  deleteEnd: number,
  count: number
): MergedArea | null {
  if (a.rowEnd < rowStart || a.rowStart > rowEnd) {
    return a;
  }
  if (a.colStart >= colIndex && a.colEnd <= deleteEnd) {
    return null;
  }
  if (a.colEnd < colIndex) {
    return a;
  }
  if (a.colStart > deleteEnd) {
    return { rowStart: a.rowStart, rowEnd: a.rowEnd, colStart: a.colStart - count, colEnd: a.colEnd - count };
  }
  const newColStart = a.colStart < colIndex ? a.colStart : colIndex;
  const newColEnd = a.colEnd <= deleteEnd ? colIndex - 1 : a.colEnd - count;
  return { rowStart: a.rowStart, rowEnd: a.rowEnd, colStart: newColStart, colEnd: newColEnd };
}

/** clear(formats/all) で罫線を一括削除する際に走査する BorderIndex 全種。 */
var BORDER_INDEXES: ExcelScript.BorderIndex[] = [
  "edgeTop",
  "edgeBottom",
  "edgeLeft",
  "edgeRight",
  "insideHorizontal",
  "insideVertical",
  "diagonalDown",
  "diagonalUp",
];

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

/**
 * ソート用の1フィールド比較。ブランク("")は昇順・降順を問わず常に末尾
 * (実際の Excel の挙動どおり)。それ以外は数値同士のみ数値比較、それ以外は
 * 文字列比較(真偽値は "TRUE"/"FALSE" として比較)という簡易実装
 * (ロケール依存の照合順序等は再現しない。tests/README.md 参照)。
 */
function compareForSortField(va: ExcelScript.CellValue, vb: ExcelScript.CellValue, ascending: boolean | undefined): number {
  const aBlank = va === "";
  const bBlank = vb === "";
  if (aBlank || bBlank) {
    if (aBlank && bBlank) {
      return 0;
    }
    return aBlank ? 1 : -1;
  }
  const aNum = typeof va === "number";
  const bNum = typeof vb === "number";
  var cmp: number;
  if (aNum && bNum) {
    cmp = (va as number) - (vb as number);
  } else if (aNum !== bNum) {
    cmp = aNum ? -1 : 1;
  } else {
    const as = typeof va === "boolean" ? (va ? "TRUE" : "FALSE") : String(va);
    const bs = typeof vb === "boolean" ? (vb ? "TRUE" : "FALSE") : String(vb);
    cmp = as < bs ? -1 : as > bs ? 1 : 0;
  }
  return ascending === false ? -cmp : cmp;
}

/** 値の配列フィルタ("Values" filter)・カスタムフィルタの状態(MockTable が列ごとに保持)。 */
interface ColumnFilterState {
  type: "values" | "custom";
  values?: string[];
  criterion1?: string;
  criterion2?: string;
  oper?: ExcelScript.FilterOperator;
}

/**
 * criterion 文字列(例 ">50"、"*text*"、"=abc")をセル値に照合する。
 * 先頭の比較演算子(">="/"<="/"<>"/">"/"<"/"=")を除いた残りをワイルドカード
 * ("*"/"?")付き文字列として扱うか、数値として扱うかを自動判定する
 * 簡易実装(実際の Excel の AutoFilter 構文の完全な再現ではない。
 * src/meta-ops.ts の buildCustomFilterCriterion が生成する形式のみを
 * 正しく解釈できれば十分、という割り切り。tests/README.md 参照)。
 */
/**
 * comparand に「エスケープされていない」`*`/`?`(ワイルドカードとして機能する
 * もの)が含まれるかどうかを判定する。`~*`/`~?`/`~~` はエスケープ済みの
 * リテラル文字として扱い、ワイルドカードとはみなさない(T006 レビュー
 * Round 1 [must] 対応。src/meta-ops.ts の buildCustomFilterCriterion が
 * 生成するチルダエスケープ済み criterion を正しく解釈するための対。
 * 単純な `indexOf("*")` 判定では、リテラル値としてエスケープされた `~*` も
 * ワイルドカードと誤検出してしまっていた)。
 */
function hasUnescapedWildcard(text: string): boolean {
  for (let i = 0; i < text.length; i++) {
    const ch = text.charAt(i);
    if (ch === "~") {
      i++; // 次の1文字(エスケープ対象)を読み飛ばす。
      continue;
    }
    if (ch === "*" || ch === "?") {
      return true;
    }
  }
  return false;
}

/** チルダエスケープ(`~*`→`*`、`~?`→`?`、`~~`→`~`)を解除し、リテラル文字列に戻す。 */
function unescapeFilterCriterionValue(text: string): string {
  var result = "";
  for (let i = 0; i < text.length; i++) {
    const ch = text.charAt(i);
    if (ch === "~" && i + 1 < text.length) {
      const next = text.charAt(i + 1);
      if (next === "*" || next === "?" || next === "~") {
        result += next;
        i++;
        continue;
      }
    }
    result += ch;
  }
  return result;
}

function matchesCriterion(cellValue: ExcelScript.CellValue, criterion: string): boolean {
  const m = /^(>=|<=|<>|>|<|=)?([\s\S]*)$/.exec(criterion);
  const op = m && m[1] ? m[1] : "=";
  const comparand = m ? m[2] : criterion;

  if (hasUnescapedWildcard(comparand)) {
    const isMatch = wildcardToRegExp(comparand).test(String(cellValue));
    return op === "<>" ? !isMatch : isMatch;
  }

  // ワイルドカードを含まない(チルダエスケープ済みのリテラルを含む)場合は、
  // エスケープを解除したリテラル文字列で比較する。
  const literalComparand = unescapeFilterCriterionValue(comparand);
  const cellNum = typeof cellValue === "number" ? cellValue : cellValue !== "" && !isNaN(Number(cellValue)) ? Number(cellValue) : null;
  const compNum = literalComparand !== "" && !isNaN(Number(literalComparand)) ? Number(literalComparand) : null;

  if (op === "=") {
    if (cellNum !== null && compNum !== null) {
      return cellNum === compNum;
    }
    return String(cellValue).toLowerCase() === literalComparand.toLowerCase();
  }
  if (op === "<>") {
    if (cellNum !== null && compNum !== null) {
      return cellNum !== compNum;
    }
    return String(cellValue).toLowerCase() !== literalComparand.toLowerCase();
  }
  if (cellNum === null || compNum === null) {
    return false;
  }
  switch (op) {
    case ">":
      return cellNum > compNum;
    case ">=":
      return cellNum >= compNum;
    case "<":
      return cellNum < compNum;
    case "<=":
      return cellNum <= compNum;
    default:
      return false;
  }
}

/**
 * 正規表現の特殊文字1文字をエスケープする(wildcardToRegExp の内部ヘルパー)。
 * `*`/`?` も含める(通常の正規表現特殊文字に加え、wildcardToRegExp では
 * チルダエスケープ経由でリテラルの `*`/`?` をこの関数に渡すため。この文字
 * クラスから `*`/`?` が漏れていると、リテラル指定のはずが正規表現の
 * ワイルドカードとして再解釈されてしまう)。
 */
function escapeRegExpChar(ch: string): string {
  return ch.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
}

/**
 * "*"/"?" を含むワイルドカードパターンを大文字小文字無視の正規表現に変換する。
 * `~*`/`~?`/`~~` のチルダエスケープを解釈し、エスケープされた `*`/`?`/`~` は
 * ワイルドカードではなくリテラル文字として正規表現に埋め込む(T006 レビュー
 * Round 1 [must] 対応。src/meta-ops.ts の escapeFilterCriterionValue と対称)。
 */
function wildcardToRegExp(pattern: string): RegExp {
  var out = "";
  for (let i = 0; i < pattern.length; i++) {
    const ch = pattern.charAt(i);
    if (ch === "~" && i + 1 < pattern.length) {
      const next = pattern.charAt(i + 1);
      if (next === "*" || next === "?" || next === "~") {
        out += escapeRegExpChar(next);
        i++;
        continue;
      }
    }
    if (ch === "*") {
      out += ".*";
      continue;
    }
    if (ch === "?") {
      out += ".";
      continue;
    }
    out += escapeRegExpChar(ch);
  }
  return new RegExp("^" + out + "$", "i");
}

/** 列フィルタ1件(値一覧 or カスタム)にセル値が一致するかどうかを判定する。 */
function matchesColumnFilter(cellValue: ExcelScript.CellValue, state: ColumnFilterState): boolean {
  if (state.type === "values") {
    return (state.values || []).some(function (v) {
      return v === String(cellValue);
    });
  }
  const pass1 = matchesCriterion(cellValue, state.criterion1 || "");
  if (state.criterion2 === undefined) {
    return pass1;
  }
  const pass2 = matchesCriterion(cellValue, state.criterion2);
  return state.oper === "or" ? pass1 || pass2 : pass1 && pass2;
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

  /**
   * このレンジの位置にセルを挿入し、既存セルを shift 方向にずらす。
   * insertRows/insertColumns は、このレンジを getEntireRow()/
   * getEntireColumn() で拡張してから呼び出す想定(そうすることで
   * colStart/colEnd または rowStart/rowEnd がシート全体になり、
   * 「行全体/列全体の挿入」を表現できる)。
   */
  insert(shift: ExcelScript.InsertShiftDirection): ExcelScript.Range {
    if (shift === "down") {
      this.sheet._insertRows(this.rowStart, this.getRowCount(), this.colStart, this.colEnd);
    } else {
      this.sheet._insertColumns(this.colStart, this.getColumnCount(), this.rowStart, this.rowEnd);
    }
    return new MockRange(this.sheet, this.rowStart, this.colStart, this.rowEnd, this.colEnd);
  }

  /** このレンジのセルを削除し、周囲のセルを shift 方向にずらす(insert と対になる実装)。 */
  delete(shift: ExcelScript.DeleteShiftDirection): void {
    if (shift === "up") {
      this.sheet._deleteRows(this.rowStart, this.getRowCount(), this.colStart, this.colEnd);
    } else {
      this.sheet._deleteColumns(this.colStart, this.getColumnCount(), this.rowStart, this.rowEnd);
    }
  }

  /**
   * レンジ内の全行が非表示かどうか。実際の ExcelScript は一部だけ非表示の
   * 場合 null を返すが、このモックの型は簡略化し「全行が非表示なら true、
   * それ以外(全て表示・一部のみ非表示のいずれも)は false」とする。
   */
  getRowHidden(): boolean {
    for (let r = this.rowStart; r <= this.rowEnd; r++) {
      if (!this.sheet._isRowHidden(r)) {
        return false;
      }
    }
    return true;
  }

  setRowHidden(hidden: boolean): void {
    for (let r = this.rowStart; r <= this.rowEnd; r++) {
      this.sheet._setRowHidden(r, hidden);
    }
  }

  /** レンジ内の全列が非表示かどうか(getRowHidden と同様の簡略化)。 */
  getColumnHidden(): boolean {
    for (let c = this.colStart; c <= this.colEnd; c++) {
      if (!this.sheet._isColumnHidden(c)) {
        return false;
      }
    }
    return true;
  }

  setColumnHidden(hidden: boolean): void {
    for (let c = this.colStart; c <= this.colEnd; c++) {
      this.sheet._setColumnHidden(c, hidden);
    }
  }

  /** レンジ内の指定行(0-based、このレンジ内での相対位置)を取得する。 */
  getRow(row: number): ExcelScript.Range {
    const r = this.rowStart + row;
    return new MockRange(this.sheet, r, this.colStart, r, this.colEnd);
  }

  /**
   * このレンジが含む行を、シート全体の行として拡張したレンジを取得する
   * (行の範囲(rowStart/rowEnd)は維持し、列を 0〜MAX_MOCK_COLUMNS-1 に
   * 拡張する。実際の ExcelScript の仕様どおり)。
   */
  getEntireRow(): ExcelScript.Range {
    return new MockRange(this.sheet, this.rowStart, 0, this.rowEnd, MAX_MOCK_COLUMNS - 1);
  }

  /**
   * このレンジが含む列を、シート全体の列として拡張したレンジを取得する
   * (列の範囲(colStart/colEnd)は維持し、行を 0〜MAX_MOCK_ROWS-1 に拡張する)。
   */
  getEntireColumn(): ExcelScript.Range {
    return new MockRange(this.sheet, 0, this.colStart, MAX_MOCK_ROWS - 1, this.colEnd);
  }

  /**
   * レンジを PNG 画像としてレンダリングする。実際の Excel 描画エンジンは
   * 持たないため、固定文字列を返す(brief.md 指示どおり。実機検証は
   * クラウド側の統合テストに委ねる)。
   */
  getImage(): string {
    return MOCK_RANGE_IMAGE_BASE64;
  }

  /** このレンジに条件付き書式を追加する。 */
  addConditionalFormat(type: ExcelScript.ConditionalFormatType): ExcelScript.ConditionalFormat {
    return this.sheet._addConditionalFormat(this.rowStart, this.colStart, this.rowEnd, this.colEnd, type);
  }

  /** このレンジに重なる条件付き書式の一覧を取得する(テスト用の検証手段としても使う)。 */
  getConditionalFormats(): ExcelScript.ConditionalFormat[] {
    return this.sheet._getConditionalFormatsOverlapping(this.rowStart, this.colStart, this.rowEnd, this.colEnd);
  }

  /** このレンジのソート操作を管理するオブジェクトを取得する。 */
  getSort(): ExcelScript.RangeSort {
    return new MockRangeSort(this.sheet, this.rowStart, this.colStart, this.rowEnd, this.colEnd);
  }
}

/**
 * Range.getSort() の戻り値。実際に行の並べ替えを行う(src/meta-ops.ts の
 * sortRange から使われる)。値・数式は行単位で一緒に移動するが、書式
 * (フォント色・塗り・罫線・数値書式等)は移動しない、という割り切りを
 * 実装している(理由・トレードオフは tests/README.md 参照)。
 */
class MockRangeSort implements ExcelScript.RangeSort {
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

  apply(fields: ExcelScript.SortField[]): void {
    this.sheet._sortRows(this.rowStart, this.rowEnd, this.colStart, this.colEnd, fields);
  }
}

/**
 * Range.getImage() が返す固定のプレースホルダ文字列。実際の PNG データでは
 * ないが、「base64文字列が返ってくる」という契約だけをローカルで検証する
 * 目的には十分(brief.md「ローカルではモックが固定文字列を返す形でよい」)。
 */
var MOCK_RANGE_IMAGE_BASE64 = "MOCK_PNG_BASE64_PLACEHOLDER";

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

  /**
   * レンジ内の全列の幅を取得する。実際の ExcelScript は列幅が均一でない
   * 場合 null を返すが、このモックの型は簡略化して number のみ扱うため、
   * 先頭列の幅を返す(不均一な場合の厳密な再現はしない)。
   */
  getColumnWidth(): number {
    return this.sheet._getColumnWidth(this.colStart);
  }

  setColumnWidth(columnWidth: number): void {
    for (let c = this.colStart; c <= this.colEnd; c++) {
      this.sheet._setColumnWidth(c, columnWidth);
    }
  }

  /** 列の内容に合わせて列幅を自動調整する(簡易シミュレーション。tests/mock/excel-mock.ts の _autofitColumn 参照)。 */
  autofitColumns(): void {
    for (let c = this.colStart; c <= this.colEnd; c++) {
      this.sheet._autofitColumn(c, this.rowStart, this.rowEnd);
    }
  }

  getHorizontalAlignment(): ExcelScript.HorizontalAlignment {
    return this.sheet._getHorizontalAlignment(this.rowStart, this.colStart);
  }

  setHorizontalAlignment(horizontalAlignment: ExcelScript.HorizontalAlignment): void {
    for (let r = this.rowStart; r <= this.rowEnd; r++) {
      for (let c = this.colStart; c <= this.colEnd; c++) {
        this.sheet._setHorizontalAlignment(r, c, horizontalAlignment);
      }
    }
  }

  getVerticalAlignment(): ExcelScript.VerticalAlignment {
    return this.sheet._getVerticalAlignment(this.rowStart, this.colStart);
  }

  setVerticalAlignment(verticalAlignment: ExcelScript.VerticalAlignment): void {
    for (let r = this.rowStart; r <= this.rowEnd; r++) {
      for (let c = this.colStart; c <= this.colEnd; c++) {
        this.sheet._setVerticalAlignment(r, c, verticalAlignment);
      }
    }
  }

  getWrapText(): boolean {
    return this.sheet._getWrapText(this.rowStart, this.colStart);
  }

  setWrapText(wrapText: boolean): void {
    for (let r = this.rowStart; r <= this.rowEnd; r++) {
      for (let c = this.colStart; c <= this.colEnd; c++) {
        this.sheet._setWrapText(r, c, wrapText);
      }
    }
  }

  getRangeBorder(index: ExcelScript.BorderIndex): ExcelScript.RangeBorder {
    return new MockRangeBorder(this.sheet, this.rowStart, this.colStart, this.rowEnd, this.colEnd, index);
  }

  getTextOrientation(): number {
    return this.sheet._getTextOrientation(this.rowStart, this.colStart);
  }

  setTextOrientation(textOrientation: number): void {
    for (let r = this.rowStart; r <= this.rowEnd; r++) {
      for (let c = this.colStart; c <= this.colEnd; c++) {
        this.sheet._setTextOrientation(r, c, textOrientation);
      }
    }
  }
}

/**
 * RangeFormat.getRangeBorder() の戻り値。指定した1つの罫線位置(index)に
 * 対する style/color の getter/setter だけを実装する(本プロジェクトが
 * applyFormat の borders プリセットで使うのは setStyle のみ)。
 */
class MockRangeBorder implements ExcelScript.RangeBorder {
  private sheet: MockWorksheet;
  private rowStart: number;
  private colStart: number;
  private rowEnd: number;
  private colEnd: number;
  private index: ExcelScript.BorderIndex;

  constructor(sheet: MockWorksheet, rowStart: number, colStart: number, rowEnd: number, colEnd: number, index: ExcelScript.BorderIndex) {
    this.sheet = sheet;
    this.rowStart = rowStart;
    this.colStart = colStart;
    this.rowEnd = rowEnd;
    this.colEnd = colEnd;
    this.index = index;
  }

  getColor(): string {
    return this.sheet._getBorderColor(this.rowStart, this.colStart, this.index);
  }

  setColor(color: string): void {
    for (let r = this.rowStart; r <= this.rowEnd; r++) {
      for (let c = this.colStart; c <= this.colEnd; c++) {
        this.sheet._setBorderColor(r, c, this.index, color);
      }
    }
  }

  getStyle(): ExcelScript.BorderLineStyle {
    return this.sheet._getBorderStyle(this.rowStart, this.colStart, this.index);
  }

  setStyle(style: ExcelScript.BorderLineStyle): void {
    for (let r = this.rowStart; r <= this.rowEnd; r++) {
      for (let c = this.colStart; c <= this.colEnd; c++) {
        this.sheet._setBorderStyle(r, c, this.index, style);
      }
    }
  }
}

/**
 * Worksheet.getFreezePanes() の戻り値。1シート1状態(rows/columns)だけを
 * 保持する簡易実装。freezeRows/freezeColumns はそれぞれ自分の次元だけを
 * 更新し、もう一方は直前の状態を維持する(実際の Excel の「単一の凍結
 * 矩形」モデルの正確な合成規則は非公開のため、本プロジェクトが呼び出す
 * 範囲(rows/columns いずれか一方、または freezeAt での同時指定)でのみ
 * 正しく動作すればよいという割り切り。詳細は report.md 参照)。
 */
class MockWorksheetFreezePanes implements ExcelScript.WorksheetFreezePanes {
  private sheet: MockWorksheet;

  constructor(sheet: MockWorksheet) {
    this.sheet = sheet;
  }

  freezeRows(count?: number): void {
    const rows = count === undefined ? 0 : count;
    const prev = this.sheet._getFreezePanesState();
    this.sheet._setFreezePanesState({ rows: rows, columns: prev.columns });
  }

  freezeColumns(count?: number): void {
    const columns = count === undefined ? 0 : count;
    const prev = this.sheet._getFreezePanesState();
    this.sheet._setFreezePanesState({ rows: prev.rows, columns: columns });
  }

  freezeAt(frozenRange: ExcelScript.Range | string): void {
    if (typeof frozenRange === "string") {
      throw new Error(
        "MockWorksheetFreezePanes.freezeAt(): 文字列アドレスはこのモックでは未対応です。Range オブジェクトを渡してください。"
      );
    }
    this.sheet._setFreezePanesState({ rows: frozenRange.getRowIndex(), columns: frozenRange.getColumnIndex() });
  }

  getLocation(): ExcelScript.Range | undefined {
    const state = this.sheet._getFreezePanesState();
    if (state.rows === 0 && state.columns === 0) {
      return undefined;
    }
    const rowEnd = Math.max(0, state.rows - 1);
    const colEnd = Math.max(0, state.columns - 1);
    return new MockRange(this.sheet, 0, 0, rowEnd, colEnd);
  }

  unfreeze(): void {
    this.sheet._setFreezePanesState({ rows: 0, columns: 0 });
  }
}

/**
 * Range.addConditionalFormat() が返す条件付き書式オブジェクト。
 * 本プロジェクトが対応する3プリセットのうち、ルール設定が必要なのは
 * cellValue のみ(colorScale/dataBar は Excel既定のまま使う最小実装)。
 */
class MockConditionalFormat implements ExcelScript.ConditionalFormat {
  private cfType: ExcelScript.ConditionalFormatType;
  private cellValueImpl: MockCellValueConditionalFormat | undefined;

  constructor(type: ExcelScript.ConditionalFormatType) {
    this.cfType = type;
    if (type === "cellValue") {
      this.cellValueImpl = new MockCellValueConditionalFormat();
    }
  }

  getCellValue(): ExcelScript.CellValueConditionalFormat | undefined {
    return this.cellValueImpl;
  }

  getColorScale(): ExcelScript.ColorScaleConditionalFormat | undefined {
    return this.cfType === "colorScale" ? {} : undefined;
  }

  getDataBar(): ExcelScript.DataBarConditionalFormat | undefined {
    return this.cfType === "dataBar" ? {} : undefined;
  }

  getType(): ExcelScript.ConditionalFormatType {
    return this.cfType;
  }
}

class MockCellValueConditionalFormat implements ExcelScript.CellValueConditionalFormat {
  private rule: ExcelScript.ConditionalCellValueRule | undefined;
  private fillColor = "";

  getFormat(): ExcelScript.ConditionalRangeFormat {
    const self = this;
    return {
      getFill(): ExcelScript.ConditionalRangeFill {
        return {
          getColor(): string {
            return self.fillColor;
          },
          setColor(color: string): void {
            self.fillColor = color;
          },
          clear(): void {
            self.fillColor = "";
          },
        };
      },
    };
  }

  getRule(): ExcelScript.ConditionalCellValueRule {
    if (!this.rule) {
      throw new Error("MockCellValueConditionalFormat.getRule(): ルールが未設定です(setRule を先に呼んでください)。");
    }
    return this.rule;
  }

  setRule(rule: ExcelScript.ConditionalCellValueRule): void {
    this.rule = rule;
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

  /** 複数セルにまたがるレンジでは先頭セル(行0・列0)の値だけを返す(getColor/getBold と同様)。 */
  getItalic(): boolean {
    return this.sheet._getItalic(this.rowStart, this.colStart);
  }

  setItalic(italic: boolean): void {
    for (let r = this.rowStart; r <= this.rowEnd; r++) {
      for (let c = this.colStart; c <= this.colEnd; c++) {
        this.sheet._setItalic(r, c, italic);
      }
    }
  }

  /** 複数セルにまたがるレンジでは先頭セル(行0・列0)の値だけを返す。 */
  getSize(): number {
    return this.sheet._getFontSize(this.rowStart, this.colStart);
  }

  setSize(size: number): void {
    for (let r = this.rowStart; r <= this.rowEnd; r++) {
      for (let c = this.colStart; c <= this.colEnd; c++) {
        this.sheet._setFontSize(r, c, size);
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

  /** 塗りつぶしをクリアする(空文字列 = 塗りなしに戻す)。 */
  clear(): void {
    for (let r = this.rowStart; r <= this.rowEnd; r++) {
      for (let c = this.colStart; c <= this.colEnd; c++) {
        this.sheet._setFillColor(r, c, "");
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
  private italic: Map<string, boolean> = new Map();
  private fontSizes: Map<string, number> = new Map();
  private fillColors: Map<string, string> = new Map();
  private numberFormats: Map<string, string> = new Map();
  private textOrientations: Map<string, number> = new Map();
  private borderStyles: Map<string, ExcelScript.BorderLineStyle> = new Map();
  private borderColors: Map<string, string> = new Map();
  private hAlignments: Map<string, ExcelScript.HorizontalAlignment> = new Map();
  private vAlignments: Map<string, ExcelScript.VerticalAlignment> = new Map();
  private wrapTexts: Map<string, boolean> = new Map();
  private tables: MockTable[] = [];
  private mergedAreas: MergedArea[] = [];
  private comments: Map<string, MockComment> = new Map();
  // 行・列単位の状態(セル単位ではなく行/列インデックスをキーにした Map。
  // 実際の ExcelScript でも非表示・列幅・フリーズペインは行/列単位の
  // プロパティであり、セル単位には存在しない)。
  private hiddenRows: Set<number> = new Set();
  private hiddenColumns: Set<number> = new Set();
  private columnWidths: Map<number, number> = new Map();
  private freezePanesState: FreezePanesState = { rows: 0, columns: 0 };
  private conditionalFormats: Array<{ area: MergedArea; cf: MockConditionalFormat }> = [];
  private charts: MockChart[] = [];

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

  /** ワークシートをブックから削除する。 */
  delete(): void {
    this.workbook._removeWorksheet(this);
  }

  /** ブック内でのこのワークシートの位置(0-based)を取得する。 */
  getPosition(): number {
    return this.workbook._indexOfWorksheet(this);
  }

  /** ブック内の指定位置(0-based)にこのワークシートを移動する。 */
  setPosition(position: number): void {
    this.workbook._moveWorksheet(this, position);
  }

  /** 開始行・開始列インデックス(0-based)と行数・列数を指定してレンジを取得する。 */
  getRangeByIndexes(startRow: number, startColumn: number, rowCount: number, columnCount: number): ExcelScript.Range {
    if (rowCount <= 0 || columnCount <= 0) {
      throw new Error("MockWorksheet.getRangeByIndexes(): rowCount/columnCount は正の整数で指定してください。");
    }
    return new MockRange(this, startRow, startColumn, startRow + rowCount - 1, startColumn + columnCount - 1);
  }

  /** ウィンドウ枠の固定(フリーズペイン)を操作するオブジェクトを取得する。 */
  getFreezePanes(): ExcelScript.WorksheetFreezePanes {
    return new MockWorksheetFreezePanes(this);
  }

  /** 新しいグラフを作成する(seriesBy は本プロジェクトでは未使用)。 */
  addChart(type: ExcelScript.ChartType, sourceData: ExcelScript.Range, seriesBy?: ExcelScript.ChartSeriesBy): ExcelScript.Chart {
    const name = this.workbook._generateChartName();
    const chart = new MockChart(name, type, sourceData.getAddress());
    this.charts.push(chart);
    return chart;
  }

  /** このシートに属するグラフ一覧を取得する。 */
  getCharts(): ExcelScript.Chart[] {
    return this.charts.slice();
  }

  // --- 以下は MockRange / テストコードから使う内部ヘルパー(ExcelScript API ではない) ---

  /** セル単位で "row,col" キーを持つ内部ストレージ一覧(insert/delete の一括シフト対象)。 */
  private _cellKeyedMaps(): Map<string, unknown>[] {
    return [
      this.values,
      this.formulas,
      this.fontColors,
      this.bold,
      this.italic,
      this.fontSizes,
      this.fillColors,
      this.numberFormats,
      this.textOrientations,
      this.hAlignments,
      this.vAlignments,
      this.wrapTexts,
      this.comments,
    ];
  }

  /** "row,col,index" のような複合キーを持つ内部ストレージ一覧(insert/delete の一括シフト対象)。 */
  private _compositeKeyedMaps(): Map<string, unknown>[] {
    return [this.borderStyles, this.borderColors];
  }

  /**
   * rowIndex(0-based)の位置に count 行分の空行を挿入し、[colStart, colEnd]
   * の列範囲に含まれるセルデータを下にシフトする(Range.insert(down) の
   * 実装本体。呼び出し元(MockRange.insert)が getEntireRow() 経由で
   * colStart=0, colEnd=MAX_MOCK_COLUMNS-1 を渡せば「行全体の挿入」になる)。
   */
  _insertRows(rowIndex: number, count: number, colStart: number, colEnd: number): void {
    const maps = this._cellKeyedMaps().concat(this._compositeKeyedMaps());
    for (const map of maps) {
      shiftKeyedMap(map, function (row, col) {
        if (col < colStart || col > colEnd || row < rowIndex) {
          return { keep: true };
        }
        return { keep: true, newRow: row + count };
      });
    }
    const newHidden = new Set<number>();
    this.hiddenRows.forEach(function (r) {
      newHidden.add(r >= rowIndex ? r + count : r);
    });
    this.hiddenRows = newHidden;
    this.mergedAreas = this.mergedAreas.map(function (a) {
      return shiftAreaForInsertRows(a, colStart, colEnd, rowIndex, count);
    });
    // 条件付き書式の対象領域も結合セル領域と同じルールでシフトする
    // (レビュー Round 1 [must 1] 対応: 以前はここが漏れていた)。
    this.conditionalFormats = this.conditionalFormats.map(function (e) {
      return { area: shiftAreaForInsertRows(e.area, colStart, colEnd, rowIndex, count), cf: e.cf };
    });
  }

  /** colIndex(0-based)の位置に count 列分の空列を挿入する(_insertRows の列版)。 */
  _insertColumns(colIndex: number, count: number, rowStart: number, rowEnd: number): void {
    const maps = this._cellKeyedMaps().concat(this._compositeKeyedMaps());
    for (const map of maps) {
      shiftKeyedMap(map, function (row, col) {
        if (row < rowStart || row > rowEnd || col < colIndex) {
          return { keep: true };
        }
        return { keep: true, newCol: col + count };
      });
    }
    const newColumnWidths = new Map<number, number>();
    this.columnWidths.forEach(function (width, col) {
      newColumnWidths.set(col >= colIndex ? col + count : col, width);
    });
    this.columnWidths = newColumnWidths;
    const newHidden = new Set<number>();
    this.hiddenColumns.forEach(function (c) {
      newHidden.add(c >= colIndex ? c + count : c);
    });
    this.hiddenColumns = newHidden;
    this.mergedAreas = this.mergedAreas.map(function (a) {
      return shiftAreaForInsertColumns(a, rowStart, rowEnd, colIndex, count);
    });
    this.conditionalFormats = this.conditionalFormats.map(function (e) {
      return { area: shiftAreaForInsertColumns(e.area, rowStart, rowEnd, colIndex, count), cf: e.cf };
    });
  }

  /**
   * [rowIndex, rowIndex+count-1] の行を削除し、[colStart, colEnd] の列範囲に
   * 含まれるセルデータを上にシフトする(Range.delete(up) の実装本体)。
   */
  _deleteRows(rowIndex: number, count: number, colStart: number, colEnd: number): void {
    const deleteEnd = rowIndex + count - 1;
    const maps = this._cellKeyedMaps().concat(this._compositeKeyedMaps());
    for (const map of maps) {
      shiftKeyedMap(map, function (row, col) {
        if (col < colStart || col > colEnd) {
          return { keep: true };
        }
        if (row >= rowIndex && row <= deleteEnd) {
          return { keep: false };
        }
        if (row > deleteEnd) {
          return { keep: true, newRow: row - count };
        }
        return { keep: true };
      });
    }
    const newHidden = new Set<number>();
    this.hiddenRows.forEach(function (r) {
      if (r >= rowIndex && r <= deleteEnd) {
        return;
      }
      newHidden.add(r > deleteEnd ? r - count : r);
    });
    this.hiddenRows = newHidden;
    // 削除範囲が領域を完全に含む(消滅)/完全に避ける(無関係 or シフトのみ)/
    // 部分的にしか重ならない(縮小)の3パターンを shiftAreaForDeleteRows に
    // 一元化している(レビュー Round 1 [must 2] 対応: 以前は部分オーバーラップ
    // のケースで寸法が縮まらないまま残っていた)。
    this.mergedAreas = this.mergedAreas
      .map(function (a) {
        return shiftAreaForDeleteRows(a, colStart, colEnd, rowIndex, deleteEnd, count);
      })
      .filter(function (a): a is MergedArea {
        return a !== null;
      });
    // 条件付き書式の対象領域も同じルールで縮小・シフトする(レビュー Round 1 [must 1] 対応)。
    this.conditionalFormats = this.conditionalFormats
      .map(function (e) {
        const newArea = shiftAreaForDeleteRows(e.area, colStart, colEnd, rowIndex, deleteEnd, count);
        return newArea ? { area: newArea, cf: e.cf } : null;
      })
      .filter(function (e): e is { area: MergedArea; cf: MockConditionalFormat } {
        return e !== null;
      });
  }

  /** [colIndex, colIndex+count-1] の列を削除する(_deleteRows の列版)。 */
  _deleteColumns(colIndex: number, count: number, rowStart: number, rowEnd: number): void {
    const deleteEnd = colIndex + count - 1;
    const maps = this._cellKeyedMaps().concat(this._compositeKeyedMaps());
    for (const map of maps) {
      shiftKeyedMap(map, function (row, col) {
        if (row < rowStart || row > rowEnd) {
          return { keep: true };
        }
        if (col >= colIndex && col <= deleteEnd) {
          return { keep: false };
        }
        if (col > deleteEnd) {
          return { keep: true, newCol: col - count };
        }
        return { keep: true };
      });
    }
    const newColumnWidths = new Map<number, number>();
    this.columnWidths.forEach(function (width, col) {
      if (col >= colIndex && col <= deleteEnd) {
        return;
      }
      newColumnWidths.set(col > deleteEnd ? col - count : col, width);
    });
    this.columnWidths = newColumnWidths;
    const newHidden = new Set<number>();
    this.hiddenColumns.forEach(function (c) {
      if (c >= colIndex && c <= deleteEnd) {
        return;
      }
      newHidden.add(c > deleteEnd ? c - count : c);
    });
    this.hiddenColumns = newHidden;
    this.mergedAreas = this.mergedAreas
      .map(function (a) {
        return shiftAreaForDeleteColumns(a, rowStart, rowEnd, colIndex, deleteEnd, count);
      })
      .filter(function (a): a is MergedArea {
        return a !== null;
      });
    this.conditionalFormats = this.conditionalFormats
      .map(function (e) {
        const newArea = shiftAreaForDeleteColumns(e.area, rowStart, rowEnd, colIndex, deleteEnd, count);
        return newArea ? { area: newArea, cf: e.cf } : null;
      })
      .filter(function (e): e is { area: MergedArea; cf: MockConditionalFormat } {
        return e !== null;
      });
  }

  /** 条件付き書式を追加する(Range.addConditionalFormat の実装本体)。 */
  _addConditionalFormat(
    rowStart: number,
    colStart: number,
    rowEnd: number,
    colEnd: number,
    type: ExcelScript.ConditionalFormatType
  ): MockConditionalFormat {
    const cf = new MockConditionalFormat(type);
    this.conditionalFormats.push({ area: { rowStart: rowStart, colStart: colStart, rowEnd: rowEnd, colEnd: colEnd }, cf: cf });
    return cf;
  }

  /** 指定範囲に重なる条件付き書式一覧を取得する(Range.getConditionalFormats の実装本体)。 */
  _getConditionalFormatsOverlapping(rowStart: number, colStart: number, rowEnd: number, colEnd: number): MockConditionalFormat[] {
    return this.conditionalFormats
      .filter(function (e) {
        return e.area.rowStart <= rowEnd && e.area.rowEnd >= rowStart && e.area.colStart <= colEnd && e.area.colEnd >= colStart;
      })
      .map(function (e) {
        return e.cf;
      });
  }

  _clearValue(row: number, col: number): void {
    this.values.delete(row + "," + col);
    this.formulas.delete(row + "," + col);
  }

  _clearFormat(row: number, col: number): void {
    this.fontColors.delete(row + "," + col);
    this.bold.delete(row + "," + col);
    this.italic.delete(row + "," + col);
    this.fontSizes.delete(row + "," + col);
    this.fillColors.delete(row + "," + col);
    this.numberFormats.delete(row + "," + col);
    this.textOrientations.delete(row + "," + col);
    this.hAlignments.delete(row + "," + col);
    this.vAlignments.delete(row + "," + col);
    this.wrapTexts.delete(row + "," + col);
    for (const index of BORDER_INDEXES) {
      this.borderStyles.delete(row + "," + col + "," + index);
      this.borderColors.delete(row + "," + col + "," + index);
    }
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

  _getItalic(row: number, col: number): boolean {
    const v = this.italic.get(row + "," + col);
    return v === undefined ? false : v;
  }

  _setItalic(row: number, col: number, italic: boolean): void {
    this.italic.set(row + "," + col, italic);
  }

  _getFontSize(row: number, col: number): number {
    const v = this.fontSizes.get(row + "," + col);
    return v === undefined ? 11 : v;
  }

  _setFontSize(row: number, col: number, size: number): void {
    this.fontSizes.set(row + "," + col, size);
  }

  _getTextOrientation(row: number, col: number): number {
    const v = this.textOrientations.get(row + "," + col);
    return v === undefined ? 0 : v;
  }

  _setTextOrientation(row: number, col: number, orientation: number): void {
    this.textOrientations.set(row + "," + col, orientation);
  }

  _getBorderStyle(row: number, col: number, index: ExcelScript.BorderIndex): ExcelScript.BorderLineStyle {
    const v = this.borderStyles.get(row + "," + col + "," + index);
    return v === undefined ? "none" : v;
  }

  _setBorderStyle(row: number, col: number, index: ExcelScript.BorderIndex, style: ExcelScript.BorderLineStyle): void {
    this.borderStyles.set(row + "," + col + "," + index, style);
  }

  _getBorderColor(row: number, col: number, index: ExcelScript.BorderIndex): string {
    const v = this.borderColors.get(row + "," + col + "," + index);
    return v === undefined ? "" : v;
  }

  _setBorderColor(row: number, col: number, index: ExcelScript.BorderIndex, color: string): void {
    this.borderColors.set(row + "," + col + "," + index, color);
  }

  _getHorizontalAlignment(row: number, col: number): ExcelScript.HorizontalAlignment {
    const v = this.hAlignments.get(row + "," + col);
    return v === undefined ? "general" : v;
  }

  _setHorizontalAlignment(row: number, col: number, align: ExcelScript.HorizontalAlignment): void {
    this.hAlignments.set(row + "," + col, align);
  }

  _getVerticalAlignment(row: number, col: number): ExcelScript.VerticalAlignment {
    const v = this.vAlignments.get(row + "," + col);
    return v === undefined ? "bottom" : v;
  }

  _setVerticalAlignment(row: number, col: number, align: ExcelScript.VerticalAlignment): void {
    this.vAlignments.set(row + "," + col, align);
  }

  _getWrapText(row: number, col: number): boolean {
    const v = this.wrapTexts.get(row + "," + col);
    return v === undefined ? false : v;
  }

  _setWrapText(row: number, col: number, wrap: boolean): void {
    this.wrapTexts.set(row + "," + col, wrap);
  }

  /** 行が非表示かどうか(単一行、0-based)。 */
  _isRowHidden(row: number): boolean {
    return this.hiddenRows.has(row);
  }

  _setRowHidden(row: number, hidden: boolean): void {
    if (hidden) {
      this.hiddenRows.add(row);
    } else {
      this.hiddenRows.delete(row);
    }
  }

  /** 列が非表示かどうか(単一列、0-based)。 */
  _isColumnHidden(col: number): boolean {
    return this.hiddenColumns.has(col);
  }

  _setColumnHidden(col: number, hidden: boolean): void {
    if (hidden) {
      this.hiddenColumns.add(col);
    } else {
      this.hiddenColumns.delete(col);
    }
  }

  _getColumnWidth(col: number): number {
    const v = this.columnWidths.get(col);
    return v === undefined ? DEFAULT_COLUMN_WIDTH : v;
  }

  _setColumnWidth(col: number, width: number): void {
    this.columnWidths.set(col, width);
  }

  /**
   * 列の内容に合わせて列幅を自動調整する(簡易シミュレーション)。実際の
   * Excel のフォント計測は再現せず、「セル内の文字列表現のうち最長のもの」
   * を元にした単純な計算式で近似する(このモックでの相対比較にのみ使える
   * 近似値であり、実機の px 値とは一致しない)。
   */
  _autofitColumn(col: number, rowStart: number, rowEnd: number): void {
    let maxLen = 0;
    for (let r = rowStart; r <= rowEnd; r++) {
      const v = this._getValue(r, col);
      const len = v === "" ? 0 : String(v).length;
      if (len > maxLen) {
        maxLen = len;
      }
    }
    const width = Math.max(DEFAULT_COLUMN_WIDTH, maxLen * 7 + 12);
    this._setColumnWidth(col, width);
  }

  _getFreezePanesState(): FreezePanesState {
    return this.freezePanesState;
  }

  _setFreezePanesState(state: FreezePanesState): void {
    this.freezePanesState = state;
  }

  /**
   * [rowStart, rowEnd] の行を fields の条件で並べ替える(Range.getSort().apply()
   * / Table.getSort().apply() の実装本体)。[colStart, colEnd] の列範囲に
   * 含まれる値・数式だけを行単位で一緒に移動する。書式(フォント色・塗り・
   * 罫線・数値書式・配置・折り返し・テキスト方向)は移動しない(実装コストと
   * のトレードオフとして意図的に割り切っている。詳細は tests/README.md)。
   * 数式は「明示的に setFormulas されていたセルかどうか」を保ったまま移動
   * する(未設定セルに空のフォールバック文字列を書き込まないよう、
   * 生の Map エントリの有無で判定する)。
   */
  _sortRows(rowStart: number, rowEnd: number, colStart: number, colEnd: number, fields: ExcelScript.SortField[]): void {
    const rowCount = rowEnd - rowStart + 1;
    const width = colEnd - colStart + 1;
    interface SnapshotRow {
      values: ExcelScript.CellValue[];
      formulas: Array<string | undefined>;
    }
    const snapshot: SnapshotRow[] = [];
    for (let r = rowStart; r <= rowEnd; r++) {
      const values: ExcelScript.CellValue[] = [];
      const formulas: Array<string | undefined> = [];
      for (let c = colStart; c <= colEnd; c++) {
        values.push(this._getValue(r, c));
        formulas.push(this.formulas.get(r + "," + c));
      }
      snapshot.push({ values: values, formulas: formulas });
    }

    const order: number[] = [];
    for (let i = 0; i < rowCount; i++) {
      order.push(i);
    }
    order.sort(function (ia, ib) {
      for (let i = 0; i < fields.length; i++) {
        const f = fields[i];
        const cmp = compareForSortField(snapshot[ia].values[f.key], snapshot[ib].values[f.key], f.ascending);
        if (cmp !== 0) {
          return cmp;
        }
      }
      return ia - ib; // 安定ソート(同値は元の順序を保つ)。
    });

    for (let i = 0; i < rowCount; i++) {
      const src = snapshot[order[i]];
      const destRow = rowStart + i;
      for (let c = 0; c < width; c++) {
        const destCol = colStart + c;
        this._setValue(destRow, destCol, src.values[c]);
        const f = src.formulas[c];
        if (f === undefined) {
          this.formulas.delete(destRow + "," + destCol);
        } else {
          this._setFormula(destRow, destCol, f);
        }
      }
    }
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
  // 列オフセット(0-based、テーブル内の相対位置)ごとのフィルタ状態。
  // filterTable/clearFilters(sortTable のソート後の再計算含む)で使う。
  private columnFilters: Map<number, ColumnFilterState> = new Map();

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

  /** このテーブルのソート操作を管理するオブジェクトを取得する。 */
  getSort(): ExcelScript.TableSort {
    return new MockTableSort(this);
  }

  /**
   * 列名(ヘッダ文字列との完全一致)または列 ID(0-based のテーブル内相対
   * オフセットとして扱う簡易実装)からテーブル列オブジェクトを取得する。
   * ヘッダを持たないテーブルへの文字列指定は undefined を返す。
   */
  getColumn(key: number | string): ExcelScript.TableColumn | undefined {
    if (typeof key === "number") {
      if (key < 0 || key > this.colEnd - this.colStart) {
        return undefined;
      }
      return new MockTableColumn(this, key);
    }
    if (!this.hasHeaders) {
      return undefined;
    }
    const headerValues = this.getHeaderRowRange().getValues()[0];
    for (let i = 0; i < headerValues.length; i++) {
      if (String(headerValues[i]) === key) {
        return new MockTableColumn(this, i);
      }
    }
    return undefined;
  }

  /** このテーブルに現在適用されている全ての列フィルタを解除する。 */
  clearFilters(): void {
    this.columnFilters.clear();
    this._recomputeFilterVisibility();
  }

  /** MockTableSort.apply() から呼ばれる実装本体。ソート後、有効なフィルタがあれば可視状態を再計算する。 */
  _applySort(fields: ExcelScript.SortField[]): void {
    const dataRowStart = this.hasHeaders ? this.rowStart + 1 : this.rowStart;
    this.sheet._sortRows(dataRowStart, this.rowEnd, this.colStart, this.colEnd, fields);
    if (this.columnFilters.size > 0) {
      this._recomputeFilterVisibility();
    }
  }

  /** MockFilter.applyValuesFilter()/applyCustomFilter() から呼ばれる実装本体。 */
  _setColumnFilter(offset: number, state: ColumnFilterState): void {
    this.columnFilters.set(offset, state);
    this._recomputeFilterVisibility();
  }

  /** MockFilter.clear() から呼ばれる実装本体。 */
  _clearColumnFilter(offset: number): void {
    this.columnFilters.delete(offset);
    this._recomputeFilterVisibility();
  }

  /**
   * 現在の columnFilters(列ごとの条件)を全データ行に適用し直し、条件を
   * 満たさない行を非表示にする(実際の Excel の AutoFilter と同様、複数列に
   * フィルタがある場合は全条件の AND)。Range.getRowHidden()/setRowHidden()
   * と同じ行非表示状態(MockWorksheet.hiddenRows)を再利用しているため、
   * テストからは対象行の Range.getRowHidden() で検証できる。
   */
  private _recomputeFilterVisibility(): void {
    const dataRowStart = this.hasHeaders ? this.rowStart + 1 : this.rowStart;
    for (let r = dataRowStart; r <= this.rowEnd; r++) {
      let visible = true;
      this.columnFilters.forEach((state, offset) => {
        if (!visible) {
          return;
        }
        const cellValue = this.sheet._getValue(r, this.colStart + offset);
        if (!matchesColumnFilter(cellValue, state)) {
          visible = false;
        }
      });
      this.sheet._setRowHidden(r, !visible);
    }
  }
}

/** Table.getSort() の戻り値。実装は MockWorksheet._sortRows() を、テーブルのデータ本体範囲に限定して呼び出す。 */
class MockTableSort implements ExcelScript.TableSort {
  private table: MockTable;

  constructor(table: MockTable) {
    this.table = table;
  }

  apply(fields: ExcelScript.SortField[]): void {
    this.table._applySort(fields);
  }
}

/** Table.getColumn() の戻り値。本プロジェクトが使う面(フィルタ取得)だけを実装する。 */
class MockTableColumn implements ExcelScript.TableColumn {
  private table: MockTable;
  private offset: number;

  constructor(table: MockTable, offset: number) {
    this.table = table;
    this.offset = offset;
  }

  getFilter(): ExcelScript.Filter {
    return new MockFilter(this.table, this.offset);
  }
}

/**
 * TableColumn.getFilter() の戻り値。適用した条件を MockTable に記録し、
 * 実際にデータ行を評価して非表示状態(Range.getRowHidden())を更新する
 * (「フィルタをかけた」という状態だけを記録するのではなく、実際に絞り込み
 * 結果を再現する実装。tests/README.md 参照)。
 */
class MockFilter implements ExcelScript.Filter {
  private table: MockTable;
  private offset: number;

  constructor(table: MockTable, offset: number) {
    this.table = table;
    this.offset = offset;
  }

  applyValuesFilter(values: Array<string | ExcelScript.FilterDatetime>): void {
    const strValues = values.map(function (v) {
      return typeof v === "string" ? v : String(v.date);
    });
    this.table._setColumnFilter(this.offset, { type: "values", values: strValues });
  }

  applyCustomFilter(criteria1: string, criteria2?: string, oper?: ExcelScript.FilterOperator): void {
    this.table._setColumnFilter(this.offset, { type: "custom", criterion1: criteria1, criterion2: criteria2, oper: oper });
  }

  clear(): void {
    this.table._clearColumnFilter(this.offset);
  }
}

/**
 * Worksheet.addChart() が返すグラフモック。実際の描画は行わず、
 * 種類・タイトル・位置・ソースレンジのアドレスを保持するだけの状態オブジェクト
 * (本プロジェクトが addChart で使う面のみ実装)。
 */
class MockChart implements ExcelScript.Chart {
  private name: string;
  private chartType: ExcelScript.ChartType;
  private sourceRangeAddress: string;
  private title: MockChartTitle = new MockChartTitle();
  private positionAddress: string | null = null;

  constructor(name: string, chartType: ExcelScript.ChartType, sourceRangeAddress: string) {
    this.name = name;
    this.chartType = chartType;
    this.sourceRangeAddress = sourceRangeAddress;
  }

  getName(): string {
    return this.name;
  }

  getChartType(): ExcelScript.ChartType {
    return this.chartType;
  }

  getTitle(): ExcelScript.ChartTitle {
    return this.title;
  }

  setPosition(startCell: ExcelScript.Range | string, endCell?: ExcelScript.Range | string): void {
    this.positionAddress = typeof startCell === "string" ? startCell : startCell.getAddress();
  }

  /** テスト用ヘルパー: グラフのソースデータのアドレスを取得する(ExcelScript API ではない)。 */
  _getSourceRangeAddress(): string {
    return this.sourceRangeAddress;
  }

  /** テスト用ヘルパー: setPosition() で設定された配置先アドレスを取得する(ExcelScript API ではない)。 */
  _getPositionAddress(): string | null {
    return this.positionAddress;
  }
}

/** Chart.getTitle() の戻り値。テキストと表示状態だけを保持する。 */
class MockChartTitle implements ExcelScript.ChartTitle {
  private text = "";
  private visible = false;

  getText(): string {
    return this.text;
  }

  setText(text: string): void {
    this.text = text;
  }

  getVisible(): boolean {
    return this.visible;
  }

  setVisible(visible: boolean): void {
    this.visible = visible;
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
  // アクティブシートは、シート名の文字列でも配列内インデックスでもなく
  // MockWorksheet オブジェクトへの参照そのもので保持する。
  // 名前で保持すると setName() でのリネームに追従できず(T002 レビュー
  // [nit] で指摘済み)、インデックスで保持すると T005 で追加した
  // setPosition()(配列内での並べ替え)や delete()(配列からの除去)で
  // 別のシートを指してしまう。オブジェクト参照ならどちらの影響も受けない。
  private activeWorksheet: MockWorksheet;
  private namedItems: MockNamedItem[] = [];
  private tableNameSeq: number = 1;
  private chartNameSeq: number = 1;

  constructor(sheetNames?: string[]) {
    const names = sheetNames && sheetNames.length > 0 ? sheetNames : ["Sheet1"];
    for (const name of names) {
      this.worksheets.push(new MockWorksheet(this, name));
    }
    this.activeWorksheet = this.worksheets[0];
  }

  getWorksheets(): ExcelScript.Worksheet[] {
    return this.worksheets.slice();
  }

  getWorksheet(name: string): ExcelScript.Worksheet | undefined {
    return this.worksheets.find(function (w) { return w.getName() === name; });
  }

  getActiveWorksheet(): ExcelScript.Worksheet {
    return this.activeWorksheet;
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
    const sheet = this.worksheets.find(function (w) { return w.getName() === name; });
    if (!sheet) {
      throw new Error("MockWorkbook.setActiveWorksheet: シート '" + name + "' が見つかりません。");
    }
    this.activeWorksheet = sheet as MockWorksheet;
  }

  /** MockWorksheet.getPosition()/delete()/setPosition() から呼ばれる内部ヘルパー: 配列内でのインデックスを返す。 */
  _indexOfWorksheet(sheet: MockWorksheet): number {
    return this.worksheets.indexOf(sheet);
  }

  /**
   * MockWorksheet.setPosition() の実装本体。position は範囲外なら
   * 配列の先頭/末尾にクランプする(実際の ExcelScript の厳密な境界動作は
   * 非公開のため、本プロジェクトが使う範囲での妥当な近似)。
   */
  _moveWorksheet(sheet: MockWorksheet, position: number): void {
    const current = this.worksheets.indexOf(sheet);
    if (current < 0) {
      throw new Error("MockWorkbook._moveWorksheet: 対象のワークシートがこのブックに属していません。");
    }
    this.worksheets.splice(current, 1);
    const clamped = Math.max(0, Math.min(position, this.worksheets.length));
    this.worksheets.splice(clamped, 0, sheet);
  }

  /**
   * MockWorksheet.delete() の実装本体。アクティブシートを削除した場合は、
   * 実際の Excel と同様に別のシートへアクティブを切り替える
   * (削除位置の次のシート、無ければ直前のシート)。
   */
  _removeWorksheet(sheet: MockWorksheet): void {
    const index = this.worksheets.indexOf(sheet);
    if (index < 0) {
      throw new Error("MockWorkbook._removeWorksheet: 対象のワークシートがこのブックに属していません。");
    }
    this.worksheets.splice(index, 1);
    if (this.activeWorksheet === sheet) {
      const fallback = this.worksheets[index] || this.worksheets[index - 1];
      if (!fallback) {
        throw new Error("MockWorkbook._removeWorksheet: 最後のワークシートは削除できません。");
      }
      this.activeWorksheet = fallback;
    }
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

  /** MockWorksheet.addChart() から呼ばれる、ワークブック全体で一意なグラフ名を採番する内部ヘルパー。 */
  _generateChartName(): string {
    let name = "Chart" + this.chartNameSeq;
    while (this._isChartNameTaken(name)) {
      this.chartNameSeq++;
      name = "Chart" + this.chartNameSeq;
    }
    this.chartNameSeq++;
    return name;
  }

  private _isChartNameTaken(name: string): boolean {
    return this.worksheets.some(function (w) {
      return w.getCharts().some(function (c) { return c.getName() === name; });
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
