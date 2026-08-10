// Excel メタ命令セット インタプリタ (Office Scripts)
//
// 仕様: docs/SPEC.md
//
// Office Scripts の制約により、このファイルは単一ファイル・import/export
// なしで完結させる。参照できるのは ExcelScript API と言語組み込み機能
// (JSON, Array, Math など)のみ。
//
// ローカルでは tests/harness.ts がこのファイルをテキストとして読み込み、
// TypeScript の transpile API で JS 化した上で `main` を取り出して
// tests/mock/excel-mock.ts の MockWorkbook を注入して実行する。

// ---- 型定義(コンパイル時のみ。Office Scripts 実行には影響しない) ----

interface MetaOp {
  id: string;
  op: string;
  target?: string;
  [key: string]: unknown;
}

interface MetaOptions {
  stopOnError?: boolean;
  dryRun?: boolean;
  maxCellsPerRead?: number;
}

interface MetaRequestEnvelope {
  version?: string;
  options?: MetaOptions;
  ops?: MetaOp[];
}

interface ErrorObj {
  code: string;
  message: string;
  hint?: string;
}

interface OpResult {
  id: string;
  ok: boolean;
  data?: unknown;
  error?: ErrorObj;
  skipped?: boolean;
}

interface Summary {
  total: number;
  succeeded: number;
  failed: number;
  skipped: number;
}

interface ResponseEnvelope {
  version: string;
  results: OpResult[];
  summary: Summary;
}

interface MetaErrorLike extends Error {
  code: string;
  hint?: string;
}

// ---- エントリポイント ----

function main(workbook: ExcelScript.Workbook, payload: string): string {
  let req: MetaRequestEnvelope;
  try {
    req = JSON.parse(payload);
  } catch (e) {
    // payload 自体が壊れている場合は ops を実行しようがないので、
    // 単一の合成結果("_parse")としてエラー封筒を返す。
    const parseResult: OpResult = {
      id: "_parse",
      ok: false,
      error: toErrorObj(e, "INVALID_PARAMS"),
    };
    return JSON.stringify({
      version: "0.1",
      results: [parseResult],
      summary: summarize([parseResult]),
    });
  }

  const ops = req && req.ops ? req.ops : [];
  const options = req && req.options ? req.options : {};
  const results: OpResult[] = [];
  let aborted = false;

  for (let i = 0; i < ops.length; i++) {
    const op = ops[i];
    if (aborted) {
      results.push({ id: op.id, ok: false, skipped: true });
      continue;
    }
    try {
      const data = dispatch(workbook, op, options);
      results.push({ id: op.id, ok: true, data: data });
    } catch (e) {
      results.push({ id: op.id, ok: false, error: toErrorObj(e) });
      if (options.stopOnError !== false) {
        aborted = true;
      }
    }
  }

  const response: ResponseEnvelope = {
    version: "0.1",
    results: results,
    summary: summarize(results),
  };
  return JSON.stringify(response);
}

// ---- ディスパッチ ----

function dispatch(workbook: ExcelScript.Workbook, op: MetaOp, options: MetaOptions): unknown {
  switch (op.op) {
    // A. 観察系(docs/SPEC.md 参照)。
    case "getWorkbookInfo":
      return getWorkbookInfo(workbook);
    case "getSheetSchema":
      return getSheetSchema(workbook, op);
    case "readRange":
      return readRange(workbook, op, options);
    case "scanFormulaErrors":
      return scanFormulaErrors(workbook, op);
    case "sampleRows":
      return sampleRows(workbook, op);
    case "findCells":
      return findCells(workbook, op);
    // B. 書き込み系(docs/SPEC.md 参照)。C〜E 群のハンドラは以降のタスクで追加していく。
    case "writeRange":
      return writeRange(workbook, op, options);
    case "setFormulas":
      return setFormulas(workbook, op, options);
    case "fillFormulaColumn":
      return fillFormulaColumn(workbook, op, options);
    case "appendRows":
      return appendRows(workbook, op, options);
    case "clearRange":
      return clearRange(workbook, op, options);
    // C. 構造系(docs/SPEC.md 参照)。
    case "addSheet":
      return addSheet(workbook, op, options);
    case "renameSheet":
      return renameSheet(workbook, op, options);
    case "deleteSheet":
      return deleteSheet(workbook, op, options);
    case "createTable":
      return createTable(workbook, op, options);
    case "insertRows":
      return insertRows(workbook, op, options);
    case "insertColumns":
      return insertColumns(workbook, op, options);
    case "deleteRows":
      return deleteRows(workbook, op, options);
    case "deleteColumns":
      return deleteColumns(workbook, op, options);
    // D. 整形系(docs/SPEC.md 参照)。
    case "applyFormat":
      return applyFormat(workbook, op, options);
    case "autofitColumns":
      return autofitColumns(workbook, op, options);
    case "setColumnWidth":
      return setColumnWidth(workbook, op, options);
    case "freezePanes":
      return freezePanes(workbook, op, options);
    case "conditionalFormat":
      return conditionalFormatOp(workbook, op, options);
    // E. 集計・応用系(docs/SPEC.md 参照)。
    case "sortRange":
      return sortRangeOp(workbook, op, options);
    case "sortTable":
      return sortTableOp(workbook, op, options);
    case "filterTable":
      return filterTableOp(workbook, op, options);
    case "clearFilters":
      return clearFiltersOp(workbook, op, options);
    case "addChart":
      return addChartOp(workbook, op, options);
    // A. 観察系の残り(docs/SPEC.md 参照)。
    case "getLayoutMap":
      return getLayoutMap(workbook, op);
    case "captureRangeImage":
      return captureRangeImage(workbook, op);
    // F. メタ(docs/SPEC.md 参照)。
    case "assert":
      return assertOp(workbook, op);
    case "comment":
      return commentOp(op);
    case "addCellComment":
      return addCellComment(workbook, op);
    default:
      throw metaError("UNKNOWN_OP", "未知の命令です: " + op.op, "対応している op 名か確認してください。");
  }
}

// ---- A. 観察系ハンドラ ----

interface WorkbookInfoSheet {
  name: string;
  visibility: ExcelScript.SheetVisibility;
  usedRange: { address: string; rowCount: number; columnCount: number } | null;
}

interface WorkbookInfoTable {
  name: string;
  sheet: string;
  range: string;
}

interface WorkbookInfoDefinedName {
  name: string;
  formula: string;
}

interface WorkbookInfo {
  sheets: WorkbookInfoSheet[];
  tables: WorkbookInfoTable[];
  definedNames: WorkbookInfoDefinedName[];
}

function getWorkbookInfo(workbook: ExcelScript.Workbook): WorkbookInfo {
  const worksheets = workbook.getWorksheets();

  const sheets: WorkbookInfoSheet[] = [];
  const tables: WorkbookInfoTable[] = [];
  for (let i = 0; i < worksheets.length; i++) {
    const sheet = worksheets[i];
    const used = sheet.getUsedRange();
    sheets.push({
      name: sheet.getName(),
      visibility: sheet.getVisibility(),
      usedRange: used
        ? { address: used.getAddress(), rowCount: used.getRowCount(), columnCount: used.getColumnCount() }
        : null,
    });

    const sheetTables = sheet.getTables();
    for (let j = 0; j < sheetTables.length; j++) {
      const t = sheetTables[j];
      tables.push({ name: t.getName(), sheet: sheet.getName(), range: t.getRange().getAddress() });
    }
  }

  // 参照式(formula)も返すことで、AI が定義名の意味を名前だけでなく
  // 参照先からも推測できるようにする(レビュー指摘対応)。
  const definedNames = workbook.getNames().map(function (n) {
    return { name: n.getName(), formula: n.getFormula() };
  });

  return { sheets: sheets, tables: tables, definedNames: definedNames };
}

interface SheetSchemaColumn {
  index: number;
  letter: string;
  header: ExcelScript.CellValue | null;
  type: "number" | "text" | "date" | "mixed" | "empty";
}

interface SheetSchemaInputCell {
  address: string;
  reasons: string[];
}

interface SheetSchemaInputCells {
  candidates: SheetSchemaInputCell[];
  scannedCells: number;
  totalDataCells: number;
  truncated: boolean;
}

interface SheetSchema {
  sheet: string;
  hasData: boolean;
  headerRow: number | null;
  rowCount: number;
  columns: SheetSchemaColumn[];
  emptyColumns: string[];
  // T008: 書式ベースの入力セル検出は既定で実行しない(オプトイン)。既定では
  // このフィールド自体を省略する(下の MAX_FORMAT_SCAN_CELLS のコメント参照)。
  inputCells?: SheetSchemaInputCells;
}

// getSheetSchema の書式ベース入力セル検出で、セル単位に読み取る書式の
// 上限件数。実際の ExcelScript には RangeFont/RangeFill の値をセル単位で
// 一括取得する API が無く(Range.getCellProperties() のような bulk API は
// ExcelScript には存在しない。Office アドイン用の Excel JavaScript API
// にのみ存在する別 API 面であり、当初これと混同していたのが T003 レビュー
// Round 1 の [must] 指摘だった)、RangeFont.getColor()/RangeFill.getColor()
// はレンジ全体では先頭セルの値しか返さない(複数セルの書式混在を検知
// できない)。そのため Range.getCell(row, column) によるセル単位の読み取り
// が唯一の手段になるが、brief.md の「セル単位ループでの API 呼び出し禁止」
// の趣旨(同期コストの青天井化を避ける)を守るため、走査するセル数に
// 固定上限を設ける。上限に達したら打ち切り、truncated: true で「全セルは
// 見ていない」ことを AI に伝える(readRange/findCells/scanFormulaErrors の
// truncated と同じ、エラーにせず不完全さを申告する設計)。
//
// T008: 実機計測(docs/TESTING.md「実機検証の申し送り事項への結論」)で
// 300セル上限の書式走査自体がフロー往復込み約35秒かかることが判明し、AI の
// インタラクティブなループ用途には重すぎると確認された。上限値そのものは
// 据え置き、代わりに走査を `detectInputCells: true` 指定時のみ実行する
// オプトインに変更した(既定 false)。既定では getCell() を一切呼ばず、
// ヘッダ推定・型推定・行数・空列といった軽量な観察だけを返す。
var MAX_FORMAT_SCAN_CELLS = 300;

function getSheetSchema(workbook: ExcelScript.Workbook, op: MetaOp): SheetSchema {
  const sheetName = requireString(op, "sheet");
  const detectInputCells = optionalBoolean(op, "detectInputCells", false);
  const sheet = resolveWorksheet(workbook, sheetName);
  const used = sheet.getUsedRange();

  if (!used) {
    const emptyResult: SheetSchema = {
      sheet: sheetName,
      hasData: false,
      headerRow: null,
      rowCount: 0,
      columns: [],
      emptyColumns: [],
    };
    if (detectInputCells) {
      emptyResult.inputCells = { candidates: [], scannedCells: 0, totalDataCells: 0, truncated: false };
    }
    return emptyResult;
  }

  const values = used.getValues();
  const numberFormats = used.getNumberFormats();
  const rowIndex0 = used.getRowIndex();
  const colIndex0 = used.getColumnIndex();
  const colCount = used.getColumnCount();

  const headerDetected = isHeaderRow(values[0]);
  const dataStart = headerDetected ? 1 : 0;
  const dataValues = values.slice(dataStart);
  const dataFormats = numberFormats.slice(dataStart);

  // 「空列」= データ行(ヘッダ除く)に値が1つも無い列。ヘッダ文字列の
  // 有無は問わない(ヘッダだけあってまだ何も入力されていないテンプレート
  // 列を検出したいため)。classifyColumn() が既に非空セルの有無を判定して
  // いる("empty" 型)ので、そのままそれを「空列」の判定にも流用する。
  const columns: SheetSchemaColumn[] = [];
  const emptyColumns: string[] = [];
  for (let c = 0; c < colCount; c++) {
    const letter = columnIndexToLetters(colIndex0 + c);
    const header = headerDetected ? values[0][c] : null;
    const type = classifyColumn(dataValues, dataFormats, c);
    columns.push({ index: c + 1, letter: letter, header: header, type: type });
    if (type === "empty") {
      emptyColumns.push(letter);
    }
  }

  const result: SheetSchema = {
    sheet: sheetName,
    hasData: true,
    headerRow: headerDetected ? rowIndex0 + 1 : null,
    rowCount: dataValues.length,
    columns: columns,
    emptyColumns: emptyColumns,
  };

  // 書式ベースの入力セル検出は detectInputCells: true のときのみ実行する
  // (既定 false。理由は MAX_FORMAT_SCAN_CELLS 直前のコメント参照)。
  // RangeFont/RangeFill にセル単位の一括読み取り API が無いため、
  // Range.getCell(row, column) で 1 セルずつ読む
  // (MAX_FORMAT_SCAN_CELLS で上限を切り、超えたら truncated: true)。
  if (detectInputCells) {
    const dataRowCount = values.length - dataStart;
    const totalDataCells = dataRowCount * colCount;
    const candidates: SheetSchemaInputCell[] = [];
    let scanned = 0;
    let scanLimitReached = false;
    for (let r = dataStart; r < values.length && !scanLimitReached; r++) {
      for (let c = 0; c < colCount; c++) {
        if (scanned >= MAX_FORMAT_SCAN_CELLS) {
          scanLimitReached = true;
          break;
        }
        scanned++;
        const cell = used.getCell(r, c);
        const format = cell.getFormat();
        const reasons: string[] = [];
        if (isBlueFontColor(format.getFont().getColor())) {
          reasons.push("blueFont");
        }
        if (isHighlightFill(format.getFill().getColor())) {
          reasons.push("fill");
        }
        if (reasons.length > 0) {
          candidates.push({ address: cellAddress(sheetName, rowIndex0 + r, colIndex0 + c), reasons: reasons });
        }
      }
    }

    result.inputCells = {
      candidates: candidates,
      scannedCells: scanned,
      totalDataCells: totalDataCells,
      truncated: scanned < totalDataCells,
    };
  }

  return result;
}

/** ヘッダ行推定: 行内に空でないセルが1つ以上あり、かつ空でないセルが全て文字列なら「ヘッダ行らしい」と判定する。 */
function isHeaderRow(row: ExcelScript.CellValue[]): boolean {
  let hasNonEmpty = false;
  for (let i = 0; i < row.length; i++) {
    const v = row[i];
    if (v === "") {
      continue;
    }
    hasNonEmpty = true;
    if (typeof v !== "string") {
      return false;
    }
  }
  return hasNonEmpty;
}

/** 列の型推定: number/text/date/mixed/empty。空セルは判定材料から除外する。 */
function classifyColumn(
  dataValues: ExcelScript.CellValue[][],
  dataFormats: string[][],
  colIndex: number
): "number" | "text" | "date" | "mixed" | "empty" {
  let hasNumber = false;
  let hasText = false;
  let hasDate = false;
  let any = false;

  for (let r = 0; r < dataValues.length; r++) {
    const v = dataValues[r][colIndex];
    if (v === "") {
      continue;
    }
    any = true;
    if (typeof v === "number") {
      const fmt = dataFormats[r] ? dataFormats[r][colIndex] : "";
      if (isDateFormat(fmt)) {
        hasDate = true;
      } else {
        hasNumber = true;
      }
    } else {
      // 文字列・真偽値は "text" 扱い(spec の型カテゴリに boolean が無いため)。
      hasText = true;
    }
  }

  if (!any) {
    return "empty";
  }
  const kindCount = (hasNumber ? 1 : 0) + (hasText ? 1 : 0) + (hasDate ? 1 : 0);
  if (kindCount > 1) {
    return "mixed";
  }
  if (hasDate) {
    return "date";
  }
  if (hasNumber) {
    return "number";
  }
  return "text";
}

/** 表示形式の文字列が日付らしいかどうかの簡易判定。 */
function isDateFormat(fmt: string): boolean {
  if (!fmt || fmt.toLowerCase() === "general") {
    return false;
  }
  return /[dmy]/i.test(fmt) && /[\/\-]/.test(fmt);
}

interface ParsedRgb {
  r: number;
  g: number;
  b: number;
}

function parseHexColor(hex: string | undefined): ParsedRgb | null {
  if (!hex || typeof hex !== "string") {
    return null;
  }
  const m = /^#?([0-9a-fA-F]{6})$/.exec(hex.trim());
  if (!m) {
    return null;
  }
  const n = parseInt(m[1], 16);
  return { r: (n >> 16) & 255, g: (n >> 8) & 255, b: n & 255 };
}

/** 「青文字=入力セル」の慣習検出: 青チャンネルが赤・緑より明確に強い色を「青文字」とみなす。 */
function isBlueFontColor(hex: string | undefined): boolean {
  const rgb = parseHexColor(hex);
  if (!rgb) {
    return false;
  }
  return rgb.b > rgb.r + 20 && rgb.b > rgb.g + 20 && rgb.b > 100;
}

/** 「黄色塗り等=入力セル」の慣習検出: 赤・緑チャンネルが強く青が弱い(白は除外)色を「ハイライト」とみなす。 */
function isHighlightFill(hex: string | undefined): boolean {
  const rgb = parseHexColor(hex);
  if (!rgb) {
    return false;
  }
  if (rgb.r === 255 && rgb.g === 255 && rgb.b === 255) {
    return false;
  }
  return rgb.r > 200 && rgb.g > 200 && rgb.b < 180;
}

interface ReadRangeResult {
  address: string;
  rowCount: number;
  columnCount: number;
  truncated: boolean;
  values?: ExcelScript.CellValue[][];
  formulas?: string[][];
}

function readRange(workbook: ExcelScript.Workbook, op: MetaOp, options: MetaOptions): ReadRangeResult {
  const target = requireString(op, "target");
  const mode = optionalEnum(op, "mode", ["values", "formulas", "both"], "both");
  const ceiling = typeof options.maxCellsPerRead === "number" ? options.maxCellsPerRead : 5000;
  const maxCells = optionalPositiveInteger(op, "maxCells", ceiling);
  if (maxCells > ceiling) {
    throw metaError(
      "LIMIT_EXCEEDED",
      "maxCells(" + maxCells + ")が options.maxCellsPerRead の上限(" + ceiling + ")を超えています。",
      "maxCells を " + ceiling + " 以下にするか、options.maxCellsPerRead を引き上げてください。"
    );
  }

  const range = resolveTargetRange(workbook, target);
  const rowCount = range.getRowCount();
  const colCount = range.getColumnCount();
  const totalCells = rowCount * colCount;

  let values: ExcelScript.CellValue[][] | undefined;
  let formulas: string[][] | undefined;
  if (mode !== "formulas") {
    values = range.getValues();
  }
  if (mode !== "values") {
    formulas = range.getFormulas();
  }

  let truncated = false;
  let returnedRowCount = rowCount;
  if (totalCells > maxCells) {
    truncated = true;
    returnedRowCount = Math.max(1, Math.floor(maxCells / colCount));
    if (values) {
      values = values.slice(0, returnedRowCount);
    }
    if (formulas) {
      formulas = formulas.slice(0, returnedRowCount);
    }
  }

  const result: ReadRangeResult = {
    address: range.getAddress(),
    rowCount: returnedRowCount,
    columnCount: colCount,
    truncated: truncated,
  };
  if (values) {
    result.values = values;
  }
  if (formulas) {
    result.formulas = formulas;
  }
  return result;
}

// Excel の代表的なエラー値。scanFormulaErrors / findCells は string として
// 得られたセル値をこのパターンと照合してエラーセルを検出する。
var ERROR_VALUE_PATTERN = /^#(NULL!|DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A|SPILL!|CALC!|GETTING_DATA|FIELD!|CONNECT!|BLOCKED!|BUSY!|UNKNOWN!)$/;

interface FormulaErrorHit {
  sheet: string;
  address: string;
  errorType: string;
}

interface ScanFormulaErrorsResult {
  errors: FormulaErrorHit[];
  count: number;
  truncated: boolean;
}

function scanFormulaErrors(workbook: ExcelScript.Workbook, op: MetaOp): ScanFormulaErrorsResult {
  const sheetParam = op.sheet;
  let sheetsToScan: ExcelScript.Worksheet[];
  if (sheetParam === undefined) {
    sheetsToScan = workbook.getWorksheets();
  } else {
    if (typeof sheetParam !== "string") {
      throw metaError("INVALID_PARAMS", "パラメータ 'sheet' は文字列で指定してください。");
    }
    sheetsToScan = [resolveWorksheet(workbook, sheetParam)];
  }

  const errors: FormulaErrorHit[] = [];
  let truncated = false;
  for (let s = 0; s < sheetsToScan.length && !truncated; s++) {
    const sheet = sheetsToScan[s];
    const used = sheet.getUsedRange();
    if (!used) {
      continue;
    }
    const values = used.getValues();
    const rowIndex0 = used.getRowIndex();
    const colIndex0 = used.getColumnIndex();
    for (let r = 0; r < values.length; r++) {
      for (let c = 0; c < values[r].length; c++) {
        const v = values[r][c];
        if (typeof v === "string" && ERROR_VALUE_PATTERN.test(v)) {
          if (errors.length >= 100) {
            truncated = true;
            break;
          }
          errors.push({
            sheet: sheet.getName(),
            address: cellAddress(sheet.getName(), rowIndex0 + r, colIndex0 + c),
            errorType: v,
          });
        }
      }
      if (truncated) {
        break;
      }
    }
  }

  return { errors: errors, count: errors.length, truncated: truncated };
}

interface FindCellsHit {
  address: string;
  value: ExcelScript.CellValue;
}

interface FindCellsResult {
  hits: FindCellsHit[];
  count: number;
  truncated: boolean;
}

function findCells(workbook: ExcelScript.Workbook, op: MetaOp): FindCellsResult {
  const sheetName = requireString(op, "sheet");
  const query = requireString(op, "query");
  const matchCase = optionalBoolean(op, "matchCase", false);
  const entireCell = optionalBoolean(op, "entireCell", false);
  const sheet = resolveWorksheet(workbook, sheetName);
  const used = sheet.getUsedRange();

  const hits: FindCellsHit[] = [];
  let truncated = false;
  if (used) {
    const values = used.getValues();
    const rowIndex0 = used.getRowIndex();
    const colIndex0 = used.getColumnIndex();
    const needle = matchCase ? query : query.toLowerCase();
    for (let r = 0; r < values.length && !truncated; r++) {
      for (let c = 0; c < values[r].length; c++) {
        const raw = values[r][c];
        if (raw === "") {
          continue;
        }
        const text = String(raw);
        const compareText = matchCase ? text : text.toLowerCase();
        const isMatch = entireCell ? compareText === needle : compareText.indexOf(needle) >= 0;
        if (isMatch) {
          if (hits.length >= 100) {
            truncated = true;
            break;
          }
          hits.push({ address: cellAddress(sheetName, rowIndex0 + r, colIndex0 + c), value: raw });
        }
      }
    }
  }

  return { hits: hits, count: hits.length, truncated: truncated };
}

interface SampleRowsRow {
  rowNumber: number;
  values: ExcelScript.CellValue[];
}

interface SampleRowsResult {
  source: { sheet: string } | { table: string; sheet: string };
  header: ExcelScript.CellValue[] | null;
  headerRowNumber: number | null;
  // true の場合、header はヒューリスティック判定や実際のテーブル設定では
  // なく「先頭行を機械的にヘッダとみなした」推測値であることを示す
  // (sheet 指定時のみ true になりうる。table 指定時はテーブル自身の
  // ヘッダ有無設定を見ているので常に false)。ヘッダ行の無い生データ
  // シート(例: 数値だけが並ぶ行)に sheet 指定で呼ぶと、本来のデータ
  // 1 行目が header として扱われ rows から欠落する既知の制約があるため、
  // AI がこのフラグを見て解釈を誤らないようにする
  // (T003 レビュー Round 1 [should] 対応)。
  headerAssumed: boolean;
  rows: SampleRowsRow[];
  count: number;
  returnedCount: number;
  position: string;
}

function sampleRows(workbook: ExcelScript.Workbook, op: MetaOp): SampleRowsResult {
  const count = optionalPositiveInteger(op, "count", 5);
  const position = optionalEnum(op, "position", ["head", "tail", "random"], "head");

  const tableParam = op.table;
  const sheetParam = op.sheet;

  let header: ExcelScript.CellValue[] | null;
  let headerRowNumber: number | null;
  let headerAssumed = false;
  let dataValues: ExcelScript.CellValue[][];
  let dataRowIndex0: number;
  let source: { sheet: string } | { table: string; sheet: string };

  if (typeof tableParam === "string" && tableParam.length > 0) {
    const found = findTable(workbook, tableParam);
    if (!found) {
      throw metaError(
        "TABLE_NOT_FOUND",
        "テーブル '" + tableParam + "' が見つかりません。",
        "getWorkbookInfo でテーブル一覧を確認してください。"
      );
    }
    const sheetName = found.sheet.getName();
    let dataRange: ExcelScript.Range;
    try {
      const headerRange = found.table.getHeaderRowRange();
      header = headerRange.getValues()[0];
      headerRowNumber = headerRange.getRowIndex() + 1;
      dataRange = found.table.getRangeBetweenHeaderAndTotal();
    } catch (e) {
      header = null;
      headerRowNumber = null;
      dataRange = found.table.getRange();
    }
    dataValues = dataRange.getValues();
    dataRowIndex0 = dataRange.getRowIndex();
    source = { table: tableParam, sheet: sheetName };
  } else if (typeof sheetParam === "string" && sheetParam.length > 0) {
    const sheet = resolveWorksheet(workbook, sheetParam);
    const used = sheet.getUsedRange();
    if (!used) {
      return {
        source: { sheet: sheetParam },
        header: null,
        headerRowNumber: null,
        headerAssumed: false,
        rows: [],
        count: count,
        returnedCount: 0,
        position: position,
      };
    }
    // sheet 指定時は getSheetSchema のようなヘッダ行推定ヒューリスティック
    // (isHeaderRow)は使わず、usedRange の先頭行を常にヘッダとみなす
    // (docs/SPEC.md に sampleRows 用のヘッダ有無切り替えパラメータが無い
    // ための単純化。数値だけが並ぶヘッダ無しシートに対して呼ぶと、本来の
    // データ1行目が header 側に取られる既知の制約がある。呼び出し側は
    // headerAssumed: true を見て、必要なら getSheetSchema の headerRow で
    // 実際にヘッダがあるか確認してから解釈すること)。
    const values = used.getValues();
    header = values[0];
    headerRowNumber = used.getRowIndex() + 1;
    headerAssumed = true;
    dataValues = values.slice(1);
    dataRowIndex0 = used.getRowIndex() + 1;
    source = { sheet: sheetParam };
  } else {
    throw metaError(
      "INVALID_PARAMS",
      "'sheet' か 'table' のいずれかを指定してください。",
      "op に \"sheet\": \"Sheet1\" または \"table\": \"テーブル名\" を追加してください。"
    );
  }

  const indices = pickRowIndices(dataValues.length, count, position);
  const rows: SampleRowsRow[] = indices.map(function (i) {
    return { rowNumber: dataRowIndex0 + i + 1, values: dataValues[i] };
  });

  return {
    source: source,
    header: header,
    headerRowNumber: headerRowNumber,
    headerAssumed: headerAssumed,
    rows: rows,
    count: count,
    returnedCount: rows.length,
    position: position,
  };
}

function findTable(workbook: ExcelScript.Workbook, name: string): { table: ExcelScript.Table; sheet: ExcelScript.Worksheet } | null {
  const sheets = workbook.getWorksheets();
  for (let i = 0; i < sheets.length; i++) {
    const t = sheets[i].getTable(name);
    if (t) {
      // sheets[i] をそのまま「テーブルの所属シート」として返さない。実機の
      // Worksheet.getTable(name) はテーブル名がブック全体で一意であることを
      // 前提に、呼び出したシートに関わらずブック内のどこにあるテーブルでも
      // 見つけて返す(=そのシート固有の検索ではない)ことが T007 のクラウド
      // 統合テストで判明した。ローカルの ExcelScript モックはシート単位の
      // 検索として実装されていたため、この差異はローカルテストでは検出でき
      // なかった(常に最初に走査したシート、たいてい先頭シートが誤って
      // "所属シート"として返り、fillFormulaColumn 等の所属チェックが実機で
      // 常に失敗する不具合を引き起こしていた。詳細は report.md 参照)。
      // 真の所属シートは t.getRange().getWorksheet() で取得する。
      return { table: t, sheet: t.getRange().getWorksheet() };
    }
  }
  return null;
}

/** position に応じて、length 件のデータからサンプリングする 0-based インデックス一覧を返す。 */
function pickRowIndices(length: number, count: number, position: string): number[] {
  const n = Math.min(count, length);
  if (n <= 0) {
    return [];
  }
  if (position === "head") {
    const result: number[] = [];
    for (let i = 0; i < n; i++) {
      result.push(i);
    }
    return result;
  }
  if (position === "tail") {
    const result: number[] = [];
    for (let i = length - n; i < length; i++) {
      result.push(i);
    }
    return result;
  }
  // random: Fisher-Yates で全体をシャッフルしてから先頭 n 件を取り、
  // 元データとの対応が追いやすいよう行順に並べ直す。
  const pool: number[] = [];
  for (let i = 0; i < length; i++) {
    pool.push(i);
  }
  for (let i = pool.length - 1; i > 0; i--) {
    const j = Math.floor(Math.random() * (i + 1));
    const tmp = pool[i];
    pool[i] = pool[j];
    pool[j] = tmp;
  }
  const picked = pool.slice(0, n);
  picked.sort(function (a, b) { return a - b; });
  return picked;
}

// ---- 観察系ハンドラ共通ヘルパー ----

function resolveWorksheet(workbook: ExcelScript.Workbook, sheetName: string): ExcelScript.Worksheet {
  const sheet = workbook.getWorksheet(sheetName);
  if (!sheet) {
    throw sheetNotFoundError(workbook, sheetName);
  }
  return sheet;
}

function sheetNotFoundError(workbook: ExcelScript.Workbook, sheetName: string): MetaErrorLike {
  const names = workbook.getWorksheets().map(function (w) { return w.getName(); }).join(", ");
  return metaError(
    "SHEET_NOT_FOUND",
    "シート '" + sheetName + "' が見つかりません。",
    "存在するシート: " + names + "。getWorkbookInfo で確認してください。"
  );
}

interface ParsedTarget {
  sheetName: string;
  rangeAddress: string;
}

/** "Sheet1!A1:B3" / "'My Sheet'!A1" / "A1:B3"(シート名省略時はアクティブシート) を分解する。 */
function splitTarget(target: string, activeSheetName: string): ParsedTarget {
  const bangIndex = target.indexOf("!");
  if (bangIndex < 0) {
    return { sheetName: activeSheetName, rangeAddress: target };
  }
  let rawSheet = target.slice(0, bangIndex);
  if (rawSheet.length >= 2 && rawSheet.charAt(0) === "'" && rawSheet.charAt(rawSheet.length - 1) === "'") {
    rawSheet = rawSheet.slice(1, -1).replace(/''/g, "'");
  }
  const rangeAddress = target.slice(bangIndex + 1);
  if (rangeAddress.length === 0) {
    throw metaError(
      "INVALID_RANGE",
      "不正なターゲットです: " + target,
      "'シート名!A1' または 'A1' の形式で指定してください。"
    );
  }
  return { sheetName: rawSheet, rangeAddress: rangeAddress };
}

function resolveTargetRange(workbook: ExcelScript.Workbook, target: string): ExcelScript.Range {
  const parsed = splitTarget(target, workbook.getActiveWorksheet().getName());
  const sheet = resolveWorksheet(workbook, parsed.sheetName);
  try {
    return sheet.getRange(parsed.rangeAddress);
  } catch (e) {
    throw metaError(
      "INVALID_RANGE",
      "不正なレンジアドレスです: " + target,
      "A1 形式(例 'A1' や 'A1:B10')で指定してください。"
    );
  }
}

/** 0-based の列インデックスを列文字("A", "Z", "AA" 等)に変換する。 */
function columnIndexToLetters(index: number): string {
  let n = index + 1;
  let letters = "";
  while (n > 0) {
    const rem = (n - 1) % 26;
    letters = String.fromCharCode(65 + rem) + letters;
    n = Math.floor((n - 1) / 26);
  }
  return letters;
}

/** シート名 + 0-based 行・列インデックスから "Sheet1!B3" 形式のアドレス文字列を組み立てる。 */
function cellAddress(sheetName: string, rowIndex: number, colIndex: number): string {
  return sheetName + "!" + columnIndexToLetters(colIndex) + (rowIndex + 1);
}

// ---- B. 書き込み系ハンドラ(docs/SPEC.md 参照)----
//
// 横断的な設計原則(docs/SPEC.md「AIにとって使いやすいブック操作の原則」)を
// この節にまとめて実装する:
//   - dryRun: options.dryRun: true のとき実際の書き込みをスキップし、
//     結果に "何をするはずだったか" を返す(全ハンドラで dryRun: boolean を
//     結果に含めて一貫させる)
//   - MERGED_CELL: 結合セルの非アンカー部分への書き込みをエラーにする
//     (checkMergedCellWrite)
//   - シート名の自動クオート: 数式内の空白入りシート名を自動でシングル
//     クオートする(autoQuoteSheetNames)
//   - 数式エコーバック: setFormulas/fillFormulaColumn は書き込み後に
//     getValues() で読み戻した値を結果に含める(echoFirstCells)。モックは
//     数式を評価しないため、実際の計算値ではなく「書き込みが保持され
//     読み戻せること」の確認に留まる(tests/README.md 参照)

function isDryRun(options: MetaOptions): boolean {
  return !!(options && options.dryRun);
}

interface WriteRangeResult {
  address: string;
  rowCount: number;
  columnCount: number;
  dryRun: boolean;
}

function writeRange(workbook: ExcelScript.Workbook, op: MetaOp, options: MetaOptions): WriteRangeResult {
  const target = requireString(op, "target");
  const grid = requireValuesGrid(op, "values");
  const range = resolveWriteRange(workbook, target, grid.rowCount, grid.colCount);
  checkMergedCellWrite(range, range.getWorksheet().getName());

  const dryRun = isDryRun(options);
  if (!dryRun) {
    range.setValues(grid.arr);
  }
  return {
    address: range.getAddress(),
    rowCount: grid.rowCount,
    columnCount: grid.colCount,
    dryRun: dryRun,
  };
}

// setFormulas のエコーバックで読み戻す先頭セル数。「先頭数セル分」
// (docs/SPEC.md)の具体値として本プロジェクトが定めた定数。
var SET_FORMULAS_ECHO_MAX_CELLS = 5;

interface SetFormulasResult {
  address: string;
  rowCount: number;
  columnCount: number;
  dryRun: boolean;
  preview: EchoCell[];
}

function setFormulas(workbook: ExcelScript.Workbook, op: MetaOp, options: MetaOptions): SetFormulasResult {
  const target = requireString(op, "target");
  const grid = requireFormulasGrid(op, "formulas");
  const range = resolveWriteRange(workbook, target, grid.rowCount, grid.colCount);
  checkMergedCellWrite(range, range.getWorksheet().getName());

  const quoted = grid.arr.map(function (row) {
    return row.map(function (f) { return autoQuoteSheetNames(f); });
  });

  const dryRun = isDryRun(options);
  var preview: EchoCell[] = [];
  if (!dryRun) {
    range.setFormulas(quoted);
    preview = echoFirstCells(range, range.getWorksheet().getName(), SET_FORMULAS_ECHO_MAX_CELLS);
  }
  return {
    address: range.getAddress(),
    rowCount: grid.rowCount,
    columnCount: grid.colCount,
    dryRun: dryRun,
    preview: preview,
  };
}

// fillFormulaColumn のエコーバック行数。docs/SPEC.md 「結果に先頭3行の
// 計算値をエコーバック」を固定値として実装する。
var FILL_FORMULA_COLUMN_ECHO_ROWS = 3;

interface FillFormulaColumnResult {
  sheet: string;
  table?: string;
  headerName: string;
  column: string;
  address: string;
  rowCount: number;
  dryRun: boolean;
  preview: EchoCell[];
}

function fillFormulaColumn(workbook: ExcelScript.Workbook, op: MetaOp, options: MetaOptions): FillFormulaColumnResult {
  const sheetName = requireString(op, "sheet");
  const headerName = requireString(op, "headerName");
  const formulaTemplate = requireString(op, "formula");
  const tableParam = op.table;
  const sheet = resolveWorksheet(workbook, sheetName);

  var dataRange: ExcelScript.Range;
  var tableName: string | undefined;

  if (typeof tableParam === "string" && tableParam.length > 0) {
    const found = findTable(workbook, tableParam);
    if (!found) {
      throw metaError(
        "TABLE_NOT_FOUND",
        "テーブル '" + tableParam + "' が見つかりません。",
        "getWorkbookInfo でテーブル一覧を確認してください。"
      );
    }
    if (found.sheet.getName() !== sheetName) {
      throw metaError(
        "INVALID_PARAMS",
        "テーブル '" + tableParam + "' はシート '" + sheetName + "' に属していません(所属: '" + found.sheet.getName() + "')。",
        "sheet にテーブルの所属シート名を指定してください。"
      );
    }
    var headerValues: ExcelScript.CellValue[];
    try {
      headerValues = found.table.getHeaderRowRange().getValues()[0];
    } catch (e) {
      throw metaError(
        "INVALID_PARAMS",
        "テーブル '" + tableParam + "' はヘッダを持たないため headerName で列を特定できません。",
        "テーブルにヘッダ行がある場合のみ headerName を使えます。"
      );
    }
    const colOffset = findHeaderColumnOffset(headerValues, headerName);
    if (colOffset < 0) {
      throw metaError(
        "INVALID_PARAMS",
        "テーブル '" + tableParam + "' に列 '" + headerName + "' が見つかりません。",
        "sampleRows でテーブルの列名を確認してください。"
      );
    }
    try {
      dataRange = found.table.getRangeBetweenHeaderAndTotal().getColumn(colOffset);
    } catch (e) {
      throw metaError(
        "INVALID_PARAMS",
        "テーブル '" + tableParam + "' にデータ行がありません。",
        "先にデータ行を追加してから fillFormulaColumn を呼んでください。"
      );
    }
    tableName = tableParam;
  } else {
    const used = sheet.getUsedRange();
    if (!used) {
      throw metaError(
        "INVALID_PARAMS",
        "シート '" + sheetName + "' にデータがありません。",
        "先に writeRange でヘッダとデータを作成してから fillFormulaColumn を呼んでください。"
      );
    }
    const headerRowValues = used.getValues()[0];
    const colOffset = findHeaderColumnOffset(headerRowValues, headerName);
    if (colOffset < 0) {
      throw metaError(
        "INVALID_PARAMS",
        "シート '" + sheetName + "' に列 '" + headerName + "' が見つかりません(1行目をヘッダとして探索しています)。",
        "getSheetSchema や sampleRows でヘッダ名を確認してください。"
      );
    }
    const fullColumn = used.getColumn(colOffset);
    if (fullColumn.getRowCount() <= 1) {
      throw metaError(
        "INVALID_PARAMS",
        "シート '" + sheetName + "' の列 '" + headerName + "' にデータ行がありません(ヘッダ行のみ)。",
        "先にデータ行を追加してから fillFormulaColumn を呼んでください。"
      );
    }
    dataRange = fullColumn.getCell(1, 0);
    if (fullColumn.getRowCount() > 2) {
      const lastCell = fullColumn.getCell(fullColumn.getRowCount() - 1, 0);
      const startAddr = columnIndexToLetters(dataRange.getColumnIndex()) + (dataRange.getRowIndex() + 1);
      const endAddr = columnIndexToLetters(lastCell.getColumnIndex()) + (lastCell.getRowIndex() + 1);
      dataRange = sheet.getRange(startAddr + ":" + endAddr);
    }
  }

  checkMergedCellWrite(dataRange, sheetName);

  const rowCount = dataRange.getRowCount();
  const baseFormula = autoQuoteSheetNames(formulaTemplate);
  const formulas: string[][] = [];
  for (let r = 0; r < rowCount; r++) {
    formulas.push([shiftFormulaRows(baseFormula, r)]);
  }

  const dryRun = isDryRun(options);
  var preview: EchoCell[] = [];
  if (!dryRun) {
    dataRange.setFormulas(formulas);
    preview = echoFirstCells(dataRange, sheetName, FILL_FORMULA_COLUMN_ECHO_ROWS);
  }

  const result: FillFormulaColumnResult = {
    sheet: sheetName,
    headerName: headerName,
    column: columnIndexToLetters(dataRange.getColumnIndex()),
    address: dataRange.getAddress(),
    rowCount: rowCount,
    dryRun: dryRun,
    preview: preview,
  };
  if (tableName !== undefined) {
    result.table = tableName;
  }
  return result;
}

/** ヘッダ値配列から headerName と一致する列の 0-based オフセットを探す。見つからなければ -1。 */
function findHeaderColumnOffset(headerValues: ExcelScript.CellValue[], headerName: string): number {
  for (let i = 0; i < headerValues.length; i++) {
    if (String(headerValues[i]) === headerName) {
      return i;
    }
  }
  return -1;
}

interface AppendRowsResult {
  target: { sheet: string } | { table: string };
  address?: string;
  addedRowCount: number;
  dryRun: boolean;
}

function appendRows(workbook: ExcelScript.Workbook, op: MetaOp, options: MetaOptions): AppendRowsResult {
  const grid = requireValuesGrid(op, "values");
  const tableParam = op.table;
  const sheetParam = op.sheet;
  const dryRun = isDryRun(options);

  if (typeof tableParam === "string" && tableParam.length > 0) {
    const found = findTable(workbook, tableParam);
    if (!found) {
      throw metaError(
        "TABLE_NOT_FOUND",
        "テーブル '" + tableParam + "' が見つかりません。",
        "getWorkbookInfo でテーブル一覧を確認してください。"
      );
    }
    if (!dryRun) {
      found.table.addRows(-1, grid.arr);
    }
    return { target: { table: tableParam }, addedRowCount: grid.rowCount, dryRun: dryRun };
  }

  if (typeof sheetParam === "string" && sheetParam.length > 0) {
    const sheet = resolveWorksheet(workbook, sheetParam);
    const used = sheet.getUsedRange();
    const startRow0 = used ? used.getRowIndex() + used.getRowCount() : 0;
    const startCol0 = used ? used.getColumnIndex() : 0;
    const startAddr = columnIndexToLetters(startCol0) + (startRow0 + 1);
    const endAddr = columnIndexToLetters(startCol0 + grid.colCount - 1) + (startRow0 + grid.rowCount);
    var range: ExcelScript.Range;
    try {
      range = sheet.getRange(startAddr === endAddr ? startAddr : startAddr + ":" + endAddr);
    } catch (e) {
      throw metaError("INVALID_RANGE", "追記先レンジの算出に失敗しました: " + startAddr + ":" + endAddr);
    }
    if (!dryRun) {
      range.setValues(grid.arr);
    }
    return { target: { sheet: sheetParam }, address: range.getAddress(), addedRowCount: grid.rowCount, dryRun: dryRun };
  }

  throw metaError(
    "INVALID_PARAMS",
    "'sheet' か 'table' のいずれかを指定してください。",
    "op に \"sheet\": \"Sheet1\" または \"table\": \"テーブル名\" を追加してください。"
  );
}

interface ClearRangeResult {
  address: string;
  what: string;
  dryRun: boolean;
}

function clearRange(workbook: ExcelScript.Workbook, op: MetaOp, options: MetaOptions): ClearRangeResult {
  const target = requireString(op, "target");
  // 破壊的操作のため、既定値には倒さず明示指定を必須にする
  // (docs/SPEC.md の表で他の任意パラメータと異なり "?" が付いていない
  // ことからも、この命令に限り必須パラメータとして解釈した)。
  const what = requireEnum(op, "what", ["contents", "formats", "all"]);
  const range = resolveTargetRange(workbook, target);

  const dryRun = isDryRun(options);
  if (!dryRun) {
    range.clear(what as ExcelScript.RangeClearApplyTo);
  }
  return { address: range.getAddress(), what: what, dryRun: dryRun };
}

// ---- B群共通ヘルパー ----

/**
 * target を書き込み先レンジに解決する。target が単一セル(コロン無し)の
 * 場合は values/formulas の寸法から範囲を自動決定し、target が明示範囲
 * (コロン有り)の場合は寸法が一致するか検証して不一致なら SIZE_MISMATCH を
 * 投げる(docs/SPEC.md writeRange 参照。setFormulas にも同じ規約を適用する)。
 *
 * 戻り値は ExcelScript.Range を直接返す(シート名も含めて `{ range, sheetName }`
 * のような自前のオブジェクトで包んで返さない)。実機のクラウド統合テスト
 * (T007)で、`{ range: ExcelScript.Range; sheetName: string }` という自前の
 * インターフェースで包んで返し、呼び出し側で `resolved.range` のようにプロパ
 * ティ経由で取り出して**別の関数の引数として渡す**(例:
 * `checkMergedCellWrite(resolved.range, resolved.sheetName)`)と、Office
 * Scripts の実行環境(RunScriptProdV2)のリンタが
 * `Linter error: ... Aliasing or assignment of Office Scripts APIs is not
 * allowed.` でコンパイル自体を拒否することが判明した(ローカルの `tsc` /
 * `ts.transpileModule` ではこの制約は検出されず、実機でしか再現しない)。
 * `resolved.range.getAddress()` のように**取得した直後にメソッドを直接
 * チェーンする**分には問題なく、問題になるのは「自前オブジェクトのプロパ
 * ティから取り出した API オブジェクトを、変数に代入する/別関数の引数として
 * 渡す」場合だけと実機で切り分け済み(詳細は report.md 参照)。そのため本
 * 関数は Range を直接返す設計にし、呼び出し側でシート名が必要な場合は
 * `range.getWorksheet().getName()`(文字列を返すので代入しても問題ない)を
 * その都度呼び出す。
 */
function resolveWriteRange(workbook: ExcelScript.Workbook, target: string, rowCount: number, colCount: number): ExcelScript.Range {
  const parsed = splitTarget(target, workbook.getActiveWorksheet().getName());
  const sheet = resolveWorksheet(workbook, parsed.sheetName);
  const isExplicitRange = parsed.rangeAddress.indexOf(":") >= 0;

  if (!isExplicitRange) {
    var anchor: ExcelScript.Range;
    try {
      anchor = sheet.getRange(parsed.rangeAddress);
    } catch (e) {
      throw metaError(
        "INVALID_RANGE",
        "不正なターゲットです: " + target,
        "A1 形式(例 'A1' や 'A1:B10')で指定してください。"
      );
    }
    if (rowCount === 1 && colCount === 1) {
      return anchor;
    }
    const startRow0 = anchor.getRowIndex();
    const startCol0 = anchor.getColumnIndex();
    const startAddr = columnIndexToLetters(startCol0) + (startRow0 + 1);
    const endAddr = columnIndexToLetters(startCol0 + colCount - 1) + (startRow0 + rowCount);
    try {
      return sheet.getRange(startAddr + ":" + endAddr);
    } catch (e) {
      throw metaError(
        "INVALID_RANGE",
        "書き込み範囲の算出に失敗しました: " + startAddr + ":" + endAddr,
        "target またはデータの寸法を見直してください。"
      );
    }
  }

  var range: ExcelScript.Range;
  try {
    range = sheet.getRange(parsed.rangeAddress);
  } catch (e) {
    throw metaError(
      "INVALID_RANGE",
      "不正なターゲットです: " + target,
      "A1 形式(例 'A1' や 'A1:B10')で指定してください。"
    );
  }
  if (range.getRowCount() !== rowCount || range.getColumnCount() !== colCount) {
    throw metaError(
      "SIZE_MISMATCH",
      "対象範囲(" + range.getRowCount() + "x" + range.getColumnCount() + ")と書き込むデータの寸法(" +
        rowCount + "x" + colCount + ")が一致しません: " + target,
      "target を左上セルのみの指定にするか、データの寸法を range に合わせてください。"
    );
  }
  return range;
}

/**
 * 書き込み対象レンジに結合セルの一部だけが含まれる場合に MERGED_CELL を
 * 投げる(docs/SPEC.md 原則8)。Range.getMergedAreas() はレンジ単位の
 * 一括呼び出し(セル単位ループではない)なので、書き込み系ハンドラ1回の
 * 呼び出しにつき1回だけ実行すれば済む。
 *
 * 判定は「結合領域全体が書き込み範囲に完全に含まれているか」で行う
 * (アンカーだけが範囲内にあるかどうかではない)。T004 レビュー Round 1
 * [should] 指摘: 当初はアンカーの包含だけを見ており、結合領域の一部が
 * 書き込み範囲からはみ出すケース(例: 結合領域 A1:B2 に対して書き込み範囲
 * A1:C1 — アンカー A1 は範囲内だが結合領域の残り B2 が範囲外)を検出できて
 * いなかった。「結合領域全体を含む範囲に対してのみ書き込みを許可する」
 * ルールに強化することで、非アンカーセル単体への書き込み(旧来のケース)も
 * このはみ出しケースも同じ条件式で検出できる(結合領域が範囲に完全に
 * 含まれていれば、アンカーも自動的に範囲に含まれるため)。
 */
function checkMergedCellWrite(range: ExcelScript.Range, sheetName: string): void {
  const mergedAreas = range.getMergedAreas();
  if (!mergedAreas) {
    return;
  }
  const areas = mergedAreas.getAreas();
  const rStart = range.getRowIndex();
  const rEnd = rStart + range.getRowCount() - 1;
  const cStart = range.getColumnIndex();
  const cEnd = cStart + range.getColumnCount() - 1;
  for (let i = 0; i < areas.length; i++) {
    const a = areas[i];
    const mergeRowStart = a.getRowIndex();
    const mergeRowEnd = mergeRowStart + a.getRowCount() - 1;
    const mergeColStart = a.getColumnIndex();
    const mergeColEnd = mergeColStart + a.getColumnCount() - 1;
    const fullyContained =
      mergeRowStart >= rStart && mergeRowEnd <= rEnd && mergeColStart >= cStart && mergeColEnd <= cEnd;
    if (!fullyContained) {
      throw metaError(
        "MERGED_CELL",
        "書き込み対象範囲に結合セルの一部だけが含まれています(結合領域全体を含んでいません)。",
        "アンカーセル " + cellAddress(sheetName, mergeRowStart, mergeColStart) +
          " を含む結合領域全体(" + a.getAddress() + ")を含む範囲に対して書き込んでください。"
      );
    }
  }
}

interface EchoCell {
  address: string;
  value: ExcelScript.CellValue;
}

/** レンジの左上から行優先順で最大 maxCells 個のセル(アドレス+値)を読み戻す。数式エコーバック用。 */
function echoFirstCells(range: ExcelScript.Range, sheetName: string, maxCells: number): EchoCell[] {
  const rowCount = range.getRowCount();
  const colCount = range.getColumnCount();
  const values = range.getValues();
  const rowIndex0 = range.getRowIndex();
  const colIndex0 = range.getColumnIndex();
  const cells: EchoCell[] = [];
  for (let r = 0; r < rowCount && cells.length < maxCells; r++) {
    for (let c = 0; c < colCount && cells.length < maxCells; c++) {
      cells.push({ address: cellAddress(sheetName, rowIndex0 + r, colIndex0 + c), value: values[r][c] });
    }
  }
  return cells;
}

/**
 * 数式の構文上の区切り文字(演算子・括弧・引数区切り・レンジ演算子・
 * クオート類)。autoQuoteSheetNames のシート名候補「ラン」検出は、この
 * 集合に**含まれない**文字を素通りさせる除外方式で行う(下記参照)。
 */
var FORMULA_BOUNDARY_CHARS = "!()+-*/^&=<>,;:{}%\"'";

function isFormulaBoundaryChar(ch: string): boolean {
  return FORMULA_BOUNDARY_CHARS.indexOf(ch) >= 0;
}

/**
 * 数式文字列内の、空白等を含む未クオートのシート名参照にシングルクオートを
 * 付与する(docs/SPEC.md 原則9)。二重引用符の文字列リテラル("...")と
 * 既にクオート済みのシート名('...')はそのまま素通りさせ、その外側だけを
 * 走査する。
 *
 * シート名候補の「ラン」検出は、`/[A-Za-z0-9_ ]/` のような ASCII 限定の
 * 許可リスト方式ではなく、`FORMULA_BOUNDARY_CHARS`(演算子・括弧・区切り・
 * クオート)に**含まれない**文字は全てラン継続とみなす除外方式にしている
 * (T004 レビュー Round 1 [must] 対応)。ASCII 限定の許可リスト方式だと、
 * 空白を含む日本語シート名(例 "売上 集計")の文字("売"等)がそもそも
 * ランの構成文字として認識されず、自動クオートが機能しなかった。除外方式
 * なら本プロジェクトの主戦場である日本語シート名はもちろん、その他の
 * 非ASCII文字を含むシート名も同じロジックでクオートできる。
 */
function autoQuoteSheetNames(formula: string): string {
  if (typeof formula !== "string" || formula.indexOf("!") < 0) {
    return formula;
  }
  var result = "";
  var i = 0;
  const n = formula.length;
  while (i < n) {
    const ch = formula.charAt(i);
    if (ch === '"') {
      const end = skipQuoted(formula, i, '"');
      result += formula.slice(i, end);
      i = end;
      continue;
    }
    if (ch === "'") {
      const end = skipQuoted(formula, i, "'");
      result += formula.slice(i, end);
      i = end;
      continue;
    }
    if (isFormulaBoundaryChar(ch)) {
      result += ch;
      i++;
      continue;
    }
    var j = i;
    while (j < n && !isFormulaBoundaryChar(formula.charAt(j))) {
      j++;
    }
    const run = formula.slice(i, j);
    if (formula.charAt(j) === "!" && /\s/.test(run)) {
      result += "'" + run.replace(/'/g, "''") + "'";
    } else {
      result += run;
    }
    i = j;
  }
  return result;
}

/**
 * formula の row 番目(0-based。0 は基準行=変更なし)の展開formulaを、
 * fillFormulaColumn の「先頭データ行基準で行方向に自動展開」規則に従って
 * 生成する(docs/SPEC.md)。実際の ExcelScript には Excel の「フィル
 * ダウン」に相当する自動調整 API が無いため、相対参照の行番号をこの
 * インタプリタ自身でオフセットする。絶対参照($行)はオフセットしない。
 * 名前付き範囲がセル参照と同じ表記(例 "Q1")になっているとこの単純な
 * 走査では区別できない既知の限界がある(report.md に記録)。
 */
function shiftFormulaRows(formula: string, rowOffset: number): string {
  if (rowOffset === 0) {
    return formula;
  }
  var result = "";
  var i = 0;
  const n = formula.length;
  while (i < n) {
    const ch = formula.charAt(i);
    if (ch === '"' || ch === "'") {
      const end = skipQuoted(formula, i, ch);
      result += formula.slice(i, end);
      i = end;
      continue;
    }
    var next = i;
    while (next < n && formula.charAt(next) !== '"' && formula.charAt(next) !== "'") {
      next++;
    }
    result += shiftFormulaRowsInSegment(formula.slice(i, next), rowOffset);
    i = next;
  }
  return result;
}

var CELL_REF_PATTERN = /(\$?)([A-Za-z]{1,3})(\$?)([0-9]+)/g;

function shiftFormulaRowsInSegment(segment: string, rowOffset: number): string {
  return segment.replace(CELL_REF_PATTERN, function (match, colDollar, colLetters, rowDollar, rowDigits, offset) {
    const before = offset > 0 ? segment.charAt(offset - 1) : "";
    const afterIndex = offset + match.length;
    const after = afterIndex < segment.length ? segment.charAt(afterIndex) : "";
    const boundaryOk = !/[A-Za-z0-9_.]/.test(before) && !/[A-Za-z0-9_.(]/.test(after);
    if (!boundaryOk || rowDollar === "$") {
      // 絶対行参照、または識別子の一部(関数名・名前付き範囲等)と区別が
      // つかない場合はオフセットしない(安全側に倒す)。
      return match;
    }
    const newRow = parseInt(rowDigits, 10) + rowOffset;
    if (newRow < 1) {
      return match;
    }
    return colDollar + colLetters + rowDollar + String(newRow);
  });
}

/** quoteChar (' または ") で始まる引用符区間の終端インデックス(直後の位置)を返す。連続する quoteChar 2つはエスケープとして扱う。 */
function skipQuoted(text: string, start: number, quoteChar: string): number {
  var j = start + 1;
  const n = text.length;
  while (j < n) {
    if (text.charAt(j) === quoteChar) {
      if (text.charAt(j + 1) === quoteChar) {
        j += 2;
        continue;
      }
      j++;
      break;
    }
    j++;
  }
  return j;
}

interface ValuesGrid {
  arr: ExcelScript.CellValue[][];
  rowCount: number;
  colCount: number;
}

/** 空でない矩形の2次元配列(セルは string/number/boolean)であることを検証する。writeRange/appendRows の values 用。 */
function requireValuesGrid(op: MetaOp, name: string): ValuesGrid {
  const raw = (op as { [key: string]: unknown })[name];
  validateGridShape(raw, name);
  const rows = raw as unknown[][];
  const colCount = rows[0].length;
  for (let r = 0; r < rows.length; r++) {
    for (let c = 0; c < rows[r].length; c++) {
      const v = rows[r][c];
      if (typeof v !== "string" && typeof v !== "number" && typeof v !== "boolean") {
        throw metaError(
          "INVALID_PARAMS",
          "パラメータ '" + name + "' のセル値は文字列/数値/真偽値のいずれかで指定してください(行" + (r + 1) + " 列" + (c + 1) + ")。"
        );
      }
    }
  }
  return { arr: rows as ExcelScript.CellValue[][], rowCount: rows.length, colCount: colCount };
}

interface FormulasGrid {
  arr: string[][];
  rowCount: number;
  colCount: number;
}

/** 空でない矩形の2次元配列(セルは全て文字列)であることを検証する。setFormulas の formulas 用。 */
function requireFormulasGrid(op: MetaOp, name: string): FormulasGrid {
  const raw = (op as { [key: string]: unknown })[name];
  validateGridShape(raw, name);
  const rows = raw as unknown[][];
  const colCount = rows[0].length;
  for (let r = 0; r < rows.length; r++) {
    for (let c = 0; c < rows[r].length; c++) {
      if (typeof rows[r][c] !== "string") {
        throw metaError(
          "INVALID_PARAMS",
          "パラメータ '" + name + "' のセルは数式文字列で指定してください(行" + (r + 1) + " 列" + (c + 1) + ")。"
        );
      }
    }
  }
  return { arr: rows as string[][], rowCount: rows.length, colCount: colCount };
}

/** 空でない矩形の2次元配列(各行の列数が揃っている)かどうかだけを検証する共通部分。 */
function validateGridShape(raw: unknown, name: string): void {
  if (!Array.isArray(raw) || raw.length === 0 || !Array.isArray(raw[0]) || raw[0].length === 0) {
    throw metaError(
      "INVALID_PARAMS",
      "パラメータ '" + name + "' は空でない2次元配列で指定してください。",
      "\"" + name + "\": [[...]] の形式で指定してください。"
    );
  }
  const colCount = (raw[0] as unknown[]).length;
  for (let r = 0; r < (raw as unknown[]).length; r++) {
    const row = (raw as unknown[])[r];
    if (!Array.isArray(row) || row.length !== colCount) {
      throw metaError(
        "INVALID_PARAMS",
        "パラメータ '" + name + "' の各行の列数が揃っていません(行" + (r + 1) + ")。"
      );
    }
  }
}

/** 必須の enum パラメータ。省略・不正値はどちらも INVALID_PARAMS(clearRange のような破壊的操作でデフォルト値に倒さないためのヘルパー)。 */
function requireEnum(op: MetaOp, name: string, allowed: string[]): string {
  const v = (op as { [key: string]: unknown })[name];
  if (typeof v !== "string" || allowed.indexOf(v) < 0) {
    throw metaError(
      "INVALID_PARAMS",
      "パラメータ '" + name + "' は " + allowed.join("/") + " のいずれかで必須指定してください。",
      "op に \"" + name + "\": \"" + allowed[0] + "\" のように指定してください。"
    );
  }
  return v;
}

// ---- C. 構造系ハンドラ(docs/SPEC.md 参照)----
//
// 破壊的操作(deleteSheet/deleteRows/deleteColumns)は confirm: true を必須と
// する(requireConfirm)。ただし confirm のチェックは dryRun のときはスキップ
// する(dryRun はブックを一切変更しないため、確定前に安全に中身を覗く目的を
// 損なわないよう、実行時(dryRun でないとき)のみ確認する。レビュー Round 1
// [should] 対応。詳細な理由は report.md「confirm と dryRun の実行順序」参照)。
// 他のパラメータ検証(sheet 存在確認・at/count の型など)は他の操作と同様に
// dryRun でも必ず実行する。

/** 破壊的操作の暴発防止。confirm: true が明示されていなければ CONFIRM_REQUIRED。 */
function requireConfirm(op: MetaOp): void {
  if ((op as { [key: string]: unknown }).confirm !== true) {
    throw metaError(
      "CONFIRM_REQUIRED",
      "この操作は破壊的です。confirm: true を指定して再実行してください。",
      "op に \"confirm\": true を追加してください。誤操作防止のため既定では実行されません。"
    );
  }
}

interface AddSheetResult {
  name: string;
  position: number | null;
  dryRun: boolean;
}

function addSheet(workbook: ExcelScript.Workbook, op: MetaOp, options: MetaOptions): AddSheetResult {
  const name = requireString(op, "name");
  const position = optionalNonNegativeInteger(op, "position", undefined);
  if (workbook.getWorksheet(name)) {
    throw metaError(
      "SHEET_EXISTS",
      "シート '" + name + "' は既に存在します。",
      "別の名前を指定するか、renameSheet で既存シートをリネームしてください。"
    );
  }

  const dryRun = isDryRun(options);
  if (dryRun) {
    return { name: name, position: position === undefined ? null : position, dryRun: true };
  }
  const sheet = workbook.addWorksheet(name);
  if (position !== undefined) {
    sheet.setPosition(position);
  }
  return { name: name, position: sheet.getPosition(), dryRun: false };
}

interface RenameSheetResult {
  sheet: string;
  newName: string;
  dryRun: boolean;
}

function renameSheet(workbook: ExcelScript.Workbook, op: MetaOp, options: MetaOptions): RenameSheetResult {
  const sheetName = requireString(op, "sheet");
  const newName = requireString(op, "newName");
  const sheet = resolveWorksheet(workbook, sheetName);
  if (newName !== sheetName && workbook.getWorksheet(newName)) {
    throw metaError(
      "SHEET_EXISTS",
      "シート '" + newName + "' は既に存在します。",
      "別の名前を指定してください。"
    );
  }

  const dryRun = isDryRun(options);
  if (!dryRun) {
    sheet.setName(newName);
  }
  return { sheet: sheetName, newName: newName, dryRun: dryRun };
}

interface DeleteSheetResult {
  sheet: string;
  dryRun: boolean;
}

function deleteSheet(workbook: ExcelScript.Workbook, op: MetaOp, options: MetaOptions): DeleteSheetResult {
  const sheetName = requireString(op, "sheet");
  const sheet = resolveWorksheet(workbook, sheetName);

  // confirm は実行時のみ必須にする(dryRun はブックを変更しないため、確定前の
  // 安全なプレビューを妨げない。レビュー Round 1 [should] 対応。詳細は
  // report.md「confirm と dryRun の実行順序」参照)。
  const dryRun = isDryRun(options);
  if (!dryRun) {
    requireConfirm(op);
    sheet.delete();
  }
  return { sheet: sheetName, dryRun: dryRun };
}

interface CreateTableResult {
  target: string;
  name: string | null;
  hasHeaders: boolean;
  dryRun: boolean;
}

function createTable(workbook: ExcelScript.Workbook, op: MetaOp, options: MetaOptions): CreateTableResult {
  const target = requireString(op, "target");
  const hasHeaders = optionalBoolean(op, "hasHeaders", true);
  const nameParam = (op as { [key: string]: unknown }).name;
  if (nameParam !== undefined && (typeof nameParam !== "string" || nameParam.length === 0)) {
    throw metaError("INVALID_PARAMS", "パラメータ 'name' は空でない文字列で指定してください。");
  }
  const name = nameParam as string | undefined;
  // docs/SPEC.md のエラーコード一覧に「テーブル名重複」用のコードは無いため、
  // INVALID_PARAMS として扱う(report.md に設計判断として記録)。
  if (name && findTable(workbook, name)) {
    throw metaError(
      "INVALID_PARAMS",
      "テーブル名 '" + name + "' は既に使われています。",
      "別のテーブル名を指定するか、name を省略して自動採番させてください。"
    );
  }

  const parsed = splitTarget(target, workbook.getActiveWorksheet().getName());
  const sheet = resolveWorksheet(workbook, parsed.sheetName);
  var range: ExcelScript.Range;
  try {
    range = sheet.getRange(parsed.rangeAddress);
  } catch (e) {
    throw metaError(
      "INVALID_RANGE",
      "不正なターゲットです: " + target,
      "A1 形式(例 'A1:C10')で、ヘッダを含む範囲を指定してください。"
    );
  }

  const dryRun = isDryRun(options);
  if (dryRun) {
    return { target: range.getAddress(), name: name || null, hasHeaders: hasHeaders, dryRun: true };
  }

  var table: ExcelScript.Table;
  try {
    // sheet.addTable() の address 引数はそのシート内のローカルなアドレス
    // (シート名の接頭辞なし)を渡す。range.getAddress() はシート名接頭辞つき
    // ("Data!A1:D4" 等)を返すため、これをそのまま渡すと(呼び出し先の sheet
    // オブジェクトとは無関係に)テーブルがアクティブシート側に作成されてしまう
    // 実機の不具合を T007 のクラウド統合テストで発見した(ローカルの
    // ExcelScript モックは接頭辞の有無を区別しないため検出できなかった。
    // 詳細は report.md 参照)。ローカルアドレス(parsed.rangeAddress)を渡す。
    table = sheet.addTable(parsed.rangeAddress, hasHeaders);
  } catch (e) {
    throw metaError(
      "INVALID_RANGE",
      "テーブルを作成できませんでした: " + (e instanceof Error ? e.message : String(e)),
      "対象範囲が他のテーブルと重なっていないか、getWorkbookInfo で確認してください。"
    );
  }
  if (name) {
    table.setName(name);
  }
  return { target: range.getAddress(), name: table.getName(), hasHeaders: hasHeaders, dryRun: false };
}

interface InsertRowsResult {
  sheet: string;
  at: number;
  count: number;
  address: string | null;
  dryRun: boolean;
}

function insertRows(workbook: ExcelScript.Workbook, op: MetaOp, options: MetaOptions): InsertRowsResult {
  const sheetName = requireString(op, "sheet");
  const at = requirePositiveInteger(op, "at");
  const count = requirePositiveInteger(op, "count");
  const sheet = resolveWorksheet(workbook, sheetName);

  const dryRun = isDryRun(options);
  if (dryRun) {
    return { sheet: sheetName, at: at, count: count, address: null, dryRun: true };
  }
  const target = sheet.getRangeByIndexes(at - 1, 0, count, 1).getEntireRow();
  const inserted = target.insert("down");
  return { sheet: sheetName, at: at, count: count, address: inserted.getAddress(), dryRun: false };
}

interface InsertColumnsResult {
  sheet: string;
  at: number;
  count: number;
  address: string | null;
  dryRun: boolean;
}

function insertColumns(workbook: ExcelScript.Workbook, op: MetaOp, options: MetaOptions): InsertColumnsResult {
  const sheetName = requireString(op, "sheet");
  const at = requirePositiveInteger(op, "at");
  const count = requirePositiveInteger(op, "count");
  const sheet = resolveWorksheet(workbook, sheetName);

  const dryRun = isDryRun(options);
  if (dryRun) {
    return { sheet: sheetName, at: at, count: count, address: null, dryRun: true };
  }
  const target = sheet.getRangeByIndexes(0, at - 1, 1, count).getEntireColumn();
  const inserted = target.insert("right");
  return { sheet: sheetName, at: at, count: count, address: inserted.getAddress(), dryRun: false };
}

interface DeleteRowsResult {
  sheet: string;
  at: number;
  count: number;
  dryRun: boolean;
}

function deleteRows(workbook: ExcelScript.Workbook, op: MetaOp, options: MetaOptions): DeleteRowsResult {
  const sheetName = requireString(op, "sheet");
  const at = requirePositiveInteger(op, "at");
  const count = requirePositiveInteger(op, "count");
  const sheet = resolveWorksheet(workbook, sheetName);

  // confirm は実行時のみ必須(deleteSheet と同じ方針。report.md 参照)。
  const dryRun = isDryRun(options);
  if (!dryRun) {
    requireConfirm(op);
    const target = sheet.getRangeByIndexes(at - 1, 0, count, 1).getEntireRow();
    target.delete("up");
  }
  return { sheet: sheetName, at: at, count: count, dryRun: dryRun };
}

interface DeleteColumnsResult {
  sheet: string;
  at: number;
  count: number;
  dryRun: boolean;
}

function deleteColumns(workbook: ExcelScript.Workbook, op: MetaOp, options: MetaOptions): DeleteColumnsResult {
  const sheetName = requireString(op, "sheet");
  const at = requirePositiveInteger(op, "at");
  const count = requirePositiveInteger(op, "count");
  const sheet = resolveWorksheet(workbook, sheetName);

  // confirm は実行時のみ必須(deleteSheet と同じ方針。report.md 参照)。
  const dryRun = isDryRun(options);
  if (!dryRun) {
    requireConfirm(op);
    const target = sheet.getRangeByIndexes(0, at - 1, 1, count).getEntireColumn();
    target.delete("left");
  }
  return { sheet: sheetName, at: at, count: count, dryRun: dryRun };
}

// ---- D. 整形系ハンドラ(docs/SPEC.md 参照)----

var H_ALIGN_VALUES = ["general", "left", "center", "right", "fill", "justify", "centerAcrossSelection", "distributed"];
var V_ALIGN_VALUES = ["top", "center", "bottom", "justify", "distributed"];
var BORDERS_PRESET_VALUES = ["all", "outline", "none"];
var BORDER_EDGE_INDEXES: ExcelScript.BorderIndex[] = ["edgeTop", "edgeBottom", "edgeLeft", "edgeRight"];
var BORDER_INSIDE_INDEXES: ExcelScript.BorderIndex[] = ["insideHorizontal", "insideVertical"];

interface ApplyFormatResult {
  address: string;
  applied: string[];
  dryRun: boolean;
}

/**
 * applyFormat: format オブジェクトの各フィールドを検証してから(dryRun でも
 * 検証は必ず行う。他ハンドラと同じ方針)、dryRun でなければレンジに適用する。
 * SPEC の format フィールド(numberFormat/bold/italic/fontSize/fontColor/
 * fill/hAlign/vAlign/wrap/borders)を1命令で束ねて適用する複合命令。
 */
function applyFormat(workbook: ExcelScript.Workbook, op: MetaOp, options: MetaOptions): ApplyFormatResult {
  const target = requireString(op, "target");
  const formatParam = (op as { [key: string]: unknown }).format;
  if (!formatParam || typeof formatParam !== "object" || Array.isArray(formatParam)) {
    throw metaError(
      "INVALID_PARAMS",
      "パラメータ 'format' はオブジェクトで指定してください。",
      "op に \"format\": { \"bold\": true } のように指定してください。"
    );
  }
  const format = formatParam as { [key: string]: unknown };
  const range = resolveTargetRange(workbook, target);
  const applied: string[] = [];

  var numberFormat: string | undefined;
  if (format.numberFormat !== undefined) {
    if (typeof format.numberFormat !== "string") {
      throw metaError("INVALID_PARAMS", "format.numberFormat は文字列で指定してください。");
    }
    numberFormat = format.numberFormat;
    applied.push("numberFormat");
  }
  var bold: boolean | undefined;
  if (format.bold !== undefined) {
    if (typeof format.bold !== "boolean") {
      throw metaError("INVALID_PARAMS", "format.bold は真偽値で指定してください。");
    }
    bold = format.bold;
    applied.push("bold");
  }
  var italic: boolean | undefined;
  if (format.italic !== undefined) {
    if (typeof format.italic !== "boolean") {
      throw metaError("INVALID_PARAMS", "format.italic は真偽値で指定してください。");
    }
    italic = format.italic;
    applied.push("italic");
  }
  var fontSize: number | undefined;
  if (format.fontSize !== undefined) {
    if (typeof format.fontSize !== "number" || !isFinite(format.fontSize) || format.fontSize <= 0) {
      throw metaError("INVALID_PARAMS", "format.fontSize は正の数値で指定してください。");
    }
    fontSize = format.fontSize;
    applied.push("fontSize");
  }
  var fontColor: string | undefined;
  if (format.fontColor !== undefined) {
    if (typeof format.fontColor !== "string") {
      throw metaError("INVALID_PARAMS", "format.fontColor は文字列で指定してください。");
    }
    fontColor = format.fontColor;
    applied.push("fontColor");
  }
  var fill: string | undefined;
  if (format.fill !== undefined) {
    if (typeof format.fill !== "string") {
      throw metaError("INVALID_PARAMS", "format.fill は文字列(色コードまたは \"none\")で指定してください。");
    }
    fill = format.fill;
    applied.push("fill");
  }
  var hAlign: string | undefined;
  if (format.hAlign !== undefined) {
    if (typeof format.hAlign !== "string" || H_ALIGN_VALUES.indexOf(format.hAlign) < 0) {
      throw metaError("INVALID_PARAMS", "format.hAlign は " + H_ALIGN_VALUES.join("/") + " のいずれかで指定してください。");
    }
    hAlign = format.hAlign;
    applied.push("hAlign");
  }
  var vAlign: string | undefined;
  if (format.vAlign !== undefined) {
    if (typeof format.vAlign !== "string" || V_ALIGN_VALUES.indexOf(format.vAlign) < 0) {
      throw metaError("INVALID_PARAMS", "format.vAlign は " + V_ALIGN_VALUES.join("/") + " のいずれかで指定してください。");
    }
    vAlign = format.vAlign;
    applied.push("vAlign");
  }
  var wrap: boolean | undefined;
  if (format.wrap !== undefined) {
    if (typeof format.wrap !== "boolean") {
      throw metaError("INVALID_PARAMS", "format.wrap は真偽値で指定してください。");
    }
    wrap = format.wrap;
    applied.push("wrap");
  }
  var borders: string | undefined;
  if (format.borders !== undefined) {
    if (typeof format.borders !== "string" || BORDERS_PRESET_VALUES.indexOf(format.borders) < 0) {
      throw metaError("INVALID_PARAMS", "format.borders は " + BORDERS_PRESET_VALUES.join("/") + " のいずれかで指定してください。");
    }
    borders = format.borders;
    applied.push("borders");
  }

  if (applied.length === 0) {
    throw metaError(
      "INVALID_PARAMS",
      "パラメータ 'format' に少なくとも1つの書式指定が必要です。",
      "numberFormat/bold/italic/fontSize/fontColor/fill/hAlign/vAlign/wrap/borders のいずれかを指定してください。"
    );
  }

  const dryRun = isDryRun(options);
  if (!dryRun) {
    const rf = range.getFormat();
    if (numberFormat !== undefined) {
      const rows = range.getRowCount();
      const cols = range.getColumnCount();
      const grid: string[][] = [];
      for (let r = 0; r < rows; r++) {
        const row: string[] = [];
        for (let c = 0; c < cols; c++) {
          row.push(numberFormat);
        }
        grid.push(row);
      }
      range.setNumberFormats(grid);
    }
    if (bold !== undefined) {
      rf.getFont().setBold(bold);
    }
    if (italic !== undefined) {
      rf.getFont().setItalic(italic);
    }
    if (fontSize !== undefined) {
      rf.getFont().setSize(fontSize);
    }
    if (fontColor !== undefined) {
      rf.getFont().setColor(fontColor);
    }
    if (fill !== undefined) {
      if (fill === "none") {
        rf.getFill().clear();
      } else {
        rf.getFill().setColor(fill);
      }
    }
    if (hAlign !== undefined) {
      rf.setHorizontalAlignment(hAlign as ExcelScript.HorizontalAlignment);
    }
    if (vAlign !== undefined) {
      rf.setVerticalAlignment(vAlign as ExcelScript.VerticalAlignment);
    }
    if (wrap !== undefined) {
      rf.setWrapText(wrap);
    }
    if (borders !== undefined) {
      applyBordersPreset(rf, borders);
    }
  }

  return { address: range.getAddress(), applied: applied, dryRun: dryRun };
}

/** borders プリセットを RangeFormat に適用する。"none" は全罫線を消し、"outline" は外枠のみ、"all" は外枠+内側。 */
function applyBordersPreset(rf: ExcelScript.RangeFormat, preset: string): void {
  if (preset === "none") {
    const allIndexes = BORDER_EDGE_INDEXES.concat(BORDER_INSIDE_INDEXES);
    for (let i = 0; i < allIndexes.length; i++) {
      rf.getRangeBorder(allIndexes[i]).setStyle("none");
    }
    return;
  }
  for (let i = 0; i < BORDER_EDGE_INDEXES.length; i++) {
    rf.getRangeBorder(BORDER_EDGE_INDEXES[i]).setStyle("continuous");
  }
  if (preset === "all") {
    for (let i = 0; i < BORDER_INSIDE_INDEXES.length; i++) {
      rf.getRangeBorder(BORDER_INSIDE_INDEXES[i]).setStyle("continuous");
    }
  }
}

/** "A" や "A:F" のような列指定を 0-based の開始・終了列インデックスに変換する。 */
interface ColumnSpanIndices {
  startCol0: number;
  endCol0: number;
}

function parseColumnsSpec(spec: string): ColumnSpanIndices {
  const m = /^([A-Za-z]+)(?::([A-Za-z]+))?$/.exec(spec.trim());
  if (!m) {
    throw metaError(
      "INVALID_PARAMS",
      "パラメータ 'columns' は列指定('A' または 'A:F' 形式)で指定してください: " + spec,
      "\"columns\": \"A:F\" のように列文字で指定してください。"
    );
  }
  const start = columnLettersToIndex(m[1].toUpperCase());
  const end = m[2] ? columnLettersToIndex(m[2].toUpperCase()) : start;
  return { startCol0: Math.min(start, end), endCol0: Math.max(start, end) };
}

/** 列文字("A", "AA" 等)を 0-based の列インデックスに変換する(columnIndexToLetters の逆変換)。 */
function columnLettersToIndex(letters: string): number {
  let result = 0;
  for (let i = 0; i < letters.length; i++) {
    const code = letters.charCodeAt(i) - 64; // 'A' -> 1
    result = result * 26 + code;
  }
  return result - 1;
}

interface AutofitColumnsResult {
  sheet: string;
  columns: string | null;
  dryRun: boolean;
}

function autofitColumns(workbook: ExcelScript.Workbook, op: MetaOp, options: MetaOptions): AutofitColumnsResult {
  const sheetName = requireString(op, "sheet");
  const sheet = resolveWorksheet(workbook, sheetName);
  const columnsParam = (op as { [key: string]: unknown }).columns;
  if (columnsParam !== undefined && typeof columnsParam !== "string") {
    throw metaError("INVALID_PARAMS", "パラメータ 'columns' は文字列で指定してください。");
  }

  const used = sheet.getUsedRange();
  var startCol0: number;
  var endCol0: number;
  var resolvedColumns: string;
  if (typeof columnsParam === "string" && columnsParam.length > 0) {
    const span = parseColumnsSpec(columnsParam);
    startCol0 = span.startCol0;
    endCol0 = span.endCol0;
    resolvedColumns = columnsParam;
  } else if (used) {
    startCol0 = used.getColumnIndex();
    endCol0 = startCol0 + used.getColumnCount() - 1;
    resolvedColumns =
      startCol0 === endCol0
        ? columnIndexToLetters(startCol0)
        : columnIndexToLetters(startCol0) + ":" + columnIndexToLetters(endCol0);
  } else {
    // データが無いシートで columns も未指定なら、対象範囲が定まらないため no-op として成功扱いにする
    // (autofit は破壊的操作ではなく、対象が無いこと自体はエラーにする必要がないと判断)。
    return { sheet: sheetName, columns: null, dryRun: isDryRun(options) };
  }

  const dryRun = isDryRun(options);
  if (!dryRun) {
    const rowStart0 = used ? used.getRowIndex() : 0;
    const rowCount = used ? used.getRowCount() : 1;
    const range = sheet.getRangeByIndexes(rowStart0, startCol0, rowCount, endCol0 - startCol0 + 1);
    range.getFormat().autofitColumns();
  }
  return { sheet: sheetName, columns: resolvedColumns, dryRun: dryRun };
}

interface SetColumnWidthResult {
  sheet: string;
  columns: string;
  width: number;
  dryRun: boolean;
}

function setColumnWidth(workbook: ExcelScript.Workbook, op: MetaOp, options: MetaOptions): SetColumnWidthResult {
  const sheetName = requireString(op, "sheet");
  const columnsParam = requireString(op, "columns");
  const widthParam = (op as { [key: string]: unknown }).width;
  if (typeof widthParam !== "number" || !isFinite(widthParam) || widthParam < 0) {
    throw metaError("INVALID_PARAMS", "パラメータ 'width' は0以上の数値で指定してください。");
  }
  const sheet = resolveWorksheet(workbook, sheetName);
  const span = parseColumnsSpec(columnsParam);

  const dryRun = isDryRun(options);
  if (!dryRun) {
    const range = sheet.getRangeByIndexes(0, span.startCol0, 1, span.endCol0 - span.startCol0 + 1);
    range.getFormat().setColumnWidth(widthParam);
  }
  return { sheet: sheetName, columns: columnsParam, width: widthParam, dryRun: dryRun };
}

interface FreezePanesResult {
  sheet: string;
  rows: number | null;
  columns: number | null;
  dryRun: boolean;
}

function freezePanes(workbook: ExcelScript.Workbook, op: MetaOp, options: MetaOptions): FreezePanesResult {
  const sheetName = requireString(op, "sheet");
  const sheet = resolveWorksheet(workbook, sheetName);
  const rows = optionalNonNegativeInteger(op, "rows", undefined);
  const columns = optionalNonNegativeInteger(op, "columns", undefined);
  if (rows === undefined && columns === undefined) {
    throw metaError(
      "INVALID_PARAMS",
      "'rows' か 'columns' の少なくとも一方を指定してください。",
      "op に \"rows\": 1 または \"columns\": 1 を指定してください。"
    );
  }

  const dryRun = isDryRun(options);
  if (!dryRun) {
    const fp = sheet.getFreezePanes();
    if (rows !== undefined && columns !== undefined) {
      fp.freezeAt(sheet.getRangeByIndexes(rows, columns, 1, 1));
    } else if (rows !== undefined) {
      fp.freezeRows(rows);
    } else {
      fp.freezeColumns(columns as number);
    }
  }
  return {
    sheet: sheetName,
    rows: rows === undefined ? null : rows,
    columns: columns === undefined ? null : columns,
    dryRun: dryRun,
  };
}

var CONDITIONAL_FORMAT_PRESETS = ["colorScale", "dataBar", "cellValue"];
var CELL_VALUE_OPERATORS = [
  "between",
  "equalTo",
  "greaterThan",
  "greaterThanOrEqual",
  "lessThan",
  "lessThanOrEqual",
  "notBetween",
  "notEqualTo",
];

interface ConditionalFormatResult {
  address: string;
  preset: string;
  dryRun: boolean;
}

/**
 * conditionalFormat: docs/SPEC.md の方針どおり、フル仕様(ルールの完全な
 * カスタマイズ)は再現せず、3プリセットの最小実装のみ提供する。
 * colorScale/dataBar は Excel既定のグラデーション/データバーをそのまま
 * 使い(追加設定なし)、cellValue のみ rule(演算子・比較値・任意の塗り色)
 * を受け取る。
 */
function conditionalFormatOp(workbook: ExcelScript.Workbook, op: MetaOp, options: MetaOptions): ConditionalFormatResult {
  const target = requireString(op, "target");
  const preset = requireEnum(op, "preset", CONDITIONAL_FORMAT_PRESETS);
  const range = resolveTargetRange(workbook, target);

  interface CellValueRuleInput {
    operator: string;
    formula1: string;
    formula2?: string;
    fill?: string;
  }
  var rule: CellValueRuleInput | undefined;
  if (preset === "cellValue") {
    const ruleParam = (op as { [key: string]: unknown }).rule;
    if (!ruleParam || typeof ruleParam !== "object" || Array.isArray(ruleParam)) {
      throw metaError(
        "INVALID_PARAMS",
        "preset: \"cellValue\" には 'rule' が必須です。",
        "rule: { \"operator\": \"greaterThan\", \"formula1\": \"50\" } のように指定してください。"
      );
    }
    const r = ruleParam as { [key: string]: unknown };
    if (typeof r.operator !== "string" || CELL_VALUE_OPERATORS.indexOf(r.operator) < 0) {
      throw metaError(
        "INVALID_PARAMS",
        "rule.operator は " + CELL_VALUE_OPERATORS.join("/") + " のいずれかで指定してください。"
      );
    }
    if (typeof r.formula1 !== "string" || r.formula1.length === 0) {
      throw metaError("INVALID_PARAMS", "rule.formula1 は必須の文字列です。");
    }
    const needsFormula2 = r.operator === "between" || r.operator === "notBetween";
    if (needsFormula2 && (typeof r.formula2 !== "string" || r.formula2.length === 0)) {
      throw metaError(
        "INVALID_PARAMS",
        "rule.operator が between/notBetween の場合、rule.formula2 も必須です。"
      );
    }
    if (r.fill !== undefined && typeof r.fill !== "string") {
      throw metaError("INVALID_PARAMS", "rule.fill は文字列(色コード)で指定してください。");
    }
    rule = {
      operator: r.operator,
      formula1: r.formula1,
      formula2: typeof r.formula2 === "string" ? r.formula2 : undefined,
      fill: typeof r.fill === "string" ? r.fill : undefined,
    };
  }

  const dryRun = isDryRun(options);
  if (!dryRun) {
    const cf = range.addConditionalFormat(preset as ExcelScript.ConditionalFormatType);
    if (preset === "cellValue" && rule) {
      const cellValue = cf.getCellValue();
      if (!cellValue) {
        throw metaError("INTERNAL_ERROR", "cellValue 条件付き書式の取得に失敗しました。");
      }
      cellValue.setRule({
        operator: rule.operator as ExcelScript.ConditionalCellValueOperator,
        formula1: rule.formula1,
        formula2: rule.formula2,
      });
      if (rule.fill) {
        cellValue.getFormat().getFill().setColor(rule.fill);
      }
    } else if (preset === "colorScale") {
      cf.getColorScale();
    } else if (preset === "dataBar") {
      cf.getDataBar();
    }
  }

  return { address: range.getAddress(), preset: preset, dryRun: dryRun };
}

// ---- E. 集計・応用系ハンドラ(docs/SPEC.md 参照)----
//
// 設計判断(詳細は report.md に記録):
//   - sortRange.keys[].column: 対象範囲内の1-based列番号(number)。target が
//     ヘッダの有無を問わない任意のレンジであるため、insertRows/insertColumns
//     の at や parseColumnsSpec と同じ「1-based の位置指定」の流儀に揃えた。
//   - sortTable.keys[].column / filterTable.column: ヘッダ名(string)。
//     テーブルは原則ヘッダを持つ構造化データであり、fillFormulaColumn の
//     headerName と同じ流儀に揃えた。
//   - filterTable.criteria の {operator, value} は実在の FilterOperator
//     (and/or。2つの criterion 文字列を結合するだけの演算子であり、比較演算
//     子ではない)にはマップできないため、本プロジェクト独自の比較演算子語彙
//     (FILTER_OPERATORS)を定義し、Filter.applyCustomFilter() が受け取る
//     「比較演算子+比較値」の criterion 文字列(例 ">50"、"*text*")に変換
//     して渡す(buildCustomFilterCriterion)。対応外の operator は
//     INVALID_PARAMS + hint。
//   - addChart.chartType の "line"/"bar"/"pie"/"scatter" は実在の
//     ExcelScript.ChartType のメンバ名と1:1ではないため、CHART_TYPE_MAP で
//     変換する。"bar" は横棒の "barClustered" ではなく、一般的な「bar chart」
//     の語感(縦棒)に合わせて "columnClustered" に対応させた。

/** keys 配列(空でない配列であること)の共通検証。sortRange/sortTable で共有する。 */
function requireKeysArray(op: MetaOp): Array<{ [key: string]: unknown }> {
  const raw = (op as { [key: string]: unknown }).keys;
  if (!Array.isArray(raw) || raw.length === 0) {
    throw metaError(
      "INVALID_PARAMS",
      "パラメータ 'keys' は空でない配列で指定してください。",
      "\"keys\": [{ \"column\": 1, \"ascending\": true }] のように指定してください。"
    );
  }
  return raw as Array<{ [key: string]: unknown }>;
}

/** keys[i].ascending の共通検証(column は呼び出し元で型ごとに検証する)。 */
function requireKeyAscending(key: { [k: string]: unknown }, index: number): boolean {
  if (typeof key.ascending !== "boolean") {
    throw metaError(
      "INVALID_PARAMS",
      "keys[" + index + "].ascending は真偽値で指定してください。",
      "\"ascending\": true または false を指定してください。"
    );
  }
  return key.ascending;
}

interface SortRangeKey {
  column: number;
  ascending: boolean;
}

interface SortRangeResult {
  address: string;
  keys: SortRangeKey[];
  dryRun: boolean;
}

function sortRangeOp(workbook: ExcelScript.Workbook, op: MetaOp, options: MetaOptions): SortRangeResult {
  const target = requireString(op, "target");
  const rawKeys = requireKeysArray(op);
  const range = resolveTargetRange(workbook, target);
  const colCount = range.getColumnCount();

  const keys: SortRangeKey[] = rawKeys.map(function (k, i) {
    if (!k || typeof k !== "object") {
      throw metaError("INVALID_PARAMS", "keys[" + i + "] はオブジェクトで指定してください。");
    }
    const kk = k as { [key: string]: unknown };
    if (typeof kk.column !== "number" || !isFinite(kk.column) || kk.column <= 0 || Math.floor(kk.column) !== kk.column) {
      throw metaError(
        "INVALID_PARAMS",
        "keys[" + i + "].column は1以上の整数(対象範囲内の1-based列番号)で指定してください。",
        "sortRange の column は target の左端からの1-based列番号です。"
      );
    }
    if (kk.column > colCount) {
      throw metaError(
        "INVALID_PARAMS",
        "keys[" + i + "].column(" + kk.column + ")が対象範囲の列数(" + colCount + ")を超えています。"
      );
    }
    return { column: kk.column as number, ascending: requireKeyAscending(kk, i) };
  });

  const fields: ExcelScript.SortField[] = keys.map(function (k) {
    return { key: k.column - 1, ascending: k.ascending };
  });

  const dryRun = isDryRun(options);
  if (!dryRun) {
    range.getSort().apply(fields);
  }
  return { address: range.getAddress(), keys: keys, dryRun: dryRun };
}

interface SortTableKey {
  column: string;
  ascending: boolean;
}

interface SortTableResult {
  table: string;
  keys: SortTableKey[];
  dryRun: boolean;
}

function sortTableOp(workbook: ExcelScript.Workbook, op: MetaOp, options: MetaOptions): SortTableResult {
  const tableName = requireString(op, "table");
  const rawKeys = requireKeysArray(op);
  const found = findTable(workbook, tableName);
  if (!found) {
    throw metaError(
      "TABLE_NOT_FOUND",
      "テーブル '" + tableName + "' が見つかりません。",
      "getWorkbookInfo でテーブル一覧を確認してください。"
    );
  }

  var headerValues: ExcelScript.CellValue[];
  try {
    headerValues = found.table.getHeaderRowRange().getValues()[0];
  } catch (e) {
    throw metaError(
      "INVALID_PARAMS",
      "テーブル '" + tableName + "' はヘッダを持たないため、column(ヘッダ名)で列を特定できません。",
      "テーブルにヘッダ行がある場合のみ sortTable を使えます。"
    );
  }

  const keys: SortTableKey[] = rawKeys.map(function (k, i) {
    if (!k || typeof k !== "object") {
      throw metaError("INVALID_PARAMS", "keys[" + i + "] はオブジェクトで指定してください。");
    }
    const kk = k as { [key: string]: unknown };
    if (typeof kk.column !== "string" || kk.column.length === 0) {
      throw metaError(
        "INVALID_PARAMS",
        "keys[" + i + "].column は空でない文字列(ヘッダ名)で指定してください。",
        "sortTable の column はテーブルのヘッダ名です。"
      );
    }
    return { column: kk.column, ascending: requireKeyAscending(kk, i) };
  });

  const fields: ExcelScript.SortField[] = keys.map(function (k) {
    const offset = findHeaderColumnOffset(headerValues, k.column);
    if (offset < 0) {
      throw metaError(
        "INVALID_PARAMS",
        "テーブル '" + tableName + "' に列 '" + k.column + "' が見つかりません。",
        "sampleRows でテーブルの列名を確認してください。"
      );
    }
    return { key: offset, ascending: k.ascending };
  });

  const dryRun = isDryRun(options);
  if (!dryRun) {
    found.table.getSort().apply(fields);
  }
  return { table: tableName, keys: keys, dryRun: dryRun };
}

// filterTable.criteria の {operator, value} 用の独自演算子語彙。実在の
// FilterOperator(and/or)は2つの criterion 文字列を結合する演算子であり、
// 比較演算子ではないため、ここでの operator とは別物(前掲コメント参照)。
var FILTER_OPERATORS = [
  "equals",
  "notEquals",
  "greaterThan",
  "greaterThanOrEqual",
  "lessThan",
  "lessThanOrEqual",
  "contains",
  "beginsWith",
  "endsWith",
];

/** FILTER_OPERATORS の1つ + 比較値から、Filter.applyCustomFilter() 用の criterion 文字列を組み立てる。 */
/**
 * Excel のカスタムオートフィルタ criterion 構文で `*`/`?` はワイルドカードとして
 * 解釈される。value 自体にこれらの文字が含まれる場合(型番・注記等)に
 * リテラルとして扱わせるには `~` によるチルダエスケープが必要(`~*`/`~?`、
 * エスケープ文字自身は `~~`)。equals/notEquals/contains/beginsWith/endsWith は
 * 最終的な criterion にワイルドカード構文の文脈で value を埋め込むため、
 * 埋め込み前にエスケープする(T006 レビュー Round 1 [must] 対応。
 * 詳細な再現手順・修正方針は report.md 参照)。
 *
 * 順序が重要: 先に `~`→`~~` を変換しないと、後から追加したエスケープ用の
 * `~` 自体が誤って再エスケープされてしまう。
 */
function escapeFilterCriterionValue(value: string): string {
  return value.replace(/~/g, "~~").replace(/\*/g, "~*").replace(/\?/g, "~?");
}

function buildCustomFilterCriterion(operator: string, value: string): string {
  switch (operator) {
    case "equals":
      return "=" + escapeFilterCriterionValue(value);
    case "notEquals":
      return "<>" + escapeFilterCriterionValue(value);
    case "greaterThan":
      // 比較演算子(>/>=/</<=)は Excel のカスタムオートフィルタ構文上
      // ワイルドカードを解釈しないため、エスケープ不要(数値・文字列の
      // 単純比較のみ)。
      return ">" + value;
    case "greaterThanOrEqual":
      return ">=" + value;
    case "lessThan":
      return "<" + value;
    case "lessThanOrEqual":
      return "<=" + value;
    case "contains":
      return "*" + escapeFilterCriterionValue(value) + "*";
    case "beginsWith":
      return escapeFilterCriterionValue(value) + "*";
    case "endsWith":
      return "*" + escapeFilterCriterionValue(value);
    default:
      // requireEnum 相当の検証を呼び出し元で済ませているため到達しない防御的分岐。
      throw metaError("INVALID_PARAMS", "未対応の operator です: " + operator);
  }
}

interface FilterTableResult {
  table: string;
  column: string;
  mode: "values" | "custom";
  criteria: string[] | { criterion: string };
  dryRun: boolean;
}

function filterTableOp(workbook: ExcelScript.Workbook, op: MetaOp, options: MetaOptions): FilterTableResult {
  const tableName = requireString(op, "table");
  const columnName = requireString(op, "column");
  const found = findTable(workbook, tableName);
  if (!found) {
    throw metaError(
      "TABLE_NOT_FOUND",
      "テーブル '" + tableName + "' が見つかりません。",
      "getWorkbookInfo でテーブル一覧を確認してください。"
    );
  }
  const column = found.table.getColumn(columnName);
  if (!column) {
    throw metaError(
      "INVALID_PARAMS",
      "テーブル '" + tableName + "' に列 '" + columnName + "' が見つかりません。",
      "sampleRows でテーブルの列名を確認してください。"
    );
  }

  const criteriaParam = (op as { [key: string]: unknown }).criteria;
  var mode: "values" | "custom";
  var values: string[] = [];
  var criterion = "";
  if (Array.isArray(criteriaParam)) {
    if (criteriaParam.length === 0) {
      throw metaError("INVALID_PARAMS", "パラメータ 'criteria' の配列は空にできません。");
    }
    values = criteriaParam.map(function (v, i) {
      if (typeof v !== "string" && typeof v !== "number" && typeof v !== "boolean") {
        throw metaError("INVALID_PARAMS", "criteria[" + i + "] は文字列/数値/真偽値のいずれかで指定してください。");
      }
      return String(v);
    });
    mode = "values";
  } else if (criteriaParam && typeof criteriaParam === "object") {
    const c = criteriaParam as { [key: string]: unknown };
    if (typeof c.operator !== "string" || FILTER_OPERATORS.indexOf(c.operator) < 0) {
      throw metaError(
        "INVALID_PARAMS",
        "criteria.operator は " + FILTER_OPERATORS.join("/") + " のいずれかで指定してください。",
        "対応外の operator です。値の配列指定(criteria: [...])も使えます。"
      );
    }
    if (c.value === undefined || (typeof c.value !== "string" && typeof c.value !== "number" && typeof c.value !== "boolean")) {
      throw metaError("INVALID_PARAMS", "criteria.value は文字列/数値/真偽値で指定してください。");
    }
    criterion = buildCustomFilterCriterion(c.operator, String(c.value));
    mode = "custom";
  } else {
    throw metaError(
      "INVALID_PARAMS",
      "パラメータ 'criteria' は値の配列、または { operator, value } オブジェクトで指定してください。",
      "criteria: [\"A\", \"B\"] または criteria: { \"operator\": \"greaterThan\", \"value\": 50 } のように指定してください。"
    );
  }

  const dryRun = isDryRun(options);
  if (!dryRun) {
    const filter = column.getFilter();
    if (mode === "values") {
      filter.applyValuesFilter(values);
    } else {
      filter.applyCustomFilter(criterion);
    }
  }

  return {
    table: tableName,
    column: columnName,
    mode: mode,
    criteria: mode === "values" ? values : { criterion: criterion },
    dryRun: dryRun,
  };
}

interface ClearFiltersResult {
  table: string;
  dryRun: boolean;
}

function clearFiltersOp(workbook: ExcelScript.Workbook, op: MetaOp, options: MetaOptions): ClearFiltersResult {
  const tableName = requireString(op, "table");
  const found = findTable(workbook, tableName);
  if (!found) {
    throw metaError(
      "TABLE_NOT_FOUND",
      "テーブル '" + tableName + "' が見つかりません。",
      "getWorkbookInfo でテーブル一覧を確認してください。"
    );
  }
  const dryRun = isDryRun(options);
  if (!dryRun) {
    found.table.clearFilters();
  }
  return { table: tableName, dryRun: dryRun };
}

// addChart.chartType の独自語彙 → 実在の ExcelScript.ChartType の対応表
// (理由は report.md 参照)。
var CHART_TYPES = ["line", "bar", "pie", "scatter"];
var CHART_TYPE_MAP: { [key: string]: ExcelScript.ChartType } = {
  line: "line",
  bar: "columnClustered",
  pie: "pie",
  scatter: "xyscatter",
};

interface AddChartResult {
  sheet: string;
  name: string | null;
  chartType: string;
  sourceRange: string;
  title: string | null;
  position: string | null;
  dryRun: boolean;
}

function addChartOp(workbook: ExcelScript.Workbook, op: MetaOp, options: MetaOptions): AddChartResult {
  const sheetName = requireString(op, "sheet");
  const sourceRangeParam = requireString(op, "sourceRange");
  const chartTypeParam = requireEnum(op, "chartType", CHART_TYPES);
  const sheet = resolveWorksheet(workbook, sheetName);

  var sourceRange: ExcelScript.Range;
  try {
    sourceRange = sheet.getRange(sourceRangeParam);
  } catch (e) {
    throw metaError(
      "INVALID_RANGE",
      "不正な sourceRange です: " + sourceRangeParam,
      "A1 形式(例 'A1:C10'、シート名の接頭辞は付けない)で指定してください。"
    );
  }

  const titleParam = (op as { [key: string]: unknown }).title;
  if (titleParam !== undefined && typeof titleParam !== "string") {
    throw metaError("INVALID_PARAMS", "パラメータ 'title' は文字列で指定してください。");
  }
  const positionParam = (op as { [key: string]: unknown }).position;
  if (positionParam !== undefined && typeof positionParam !== "string") {
    throw metaError("INVALID_PARAMS", "パラメータ 'position' は文字列で指定してください。");
  }
  var positionRange: ExcelScript.Range | undefined;
  if (typeof positionParam === "string" && positionParam.length > 0) {
    try {
      positionRange = sheet.getRange(positionParam);
    } catch (e) {
      throw metaError(
        "INVALID_RANGE",
        "不正な position です: " + positionParam,
        "配置先のアンカーセルを A1 形式(例 'F1'、シート名の接頭辞は付けない)で指定してください。"
      );
    }
  }

  const dryRun = isDryRun(options);
  if (dryRun) {
    return {
      sheet: sheetName,
      name: null,
      chartType: chartTypeParam,
      sourceRange: sourceRange.getAddress(),
      title: typeof titleParam === "string" ? titleParam : null,
      position: typeof positionParam === "string" ? positionParam : null,
      dryRun: true,
    };
  }

  const chart = sheet.addChart(CHART_TYPE_MAP[chartTypeParam], sourceRange);
  if (typeof titleParam === "string") {
    chart.getTitle().setText(titleParam);
    chart.getTitle().setVisible(true);
  }
  if (positionRange) {
    chart.setPosition(positionRange);
  }

  return {
    sheet: sheetName,
    name: chart.getName(),
    chartType: chartTypeParam,
    sourceRange: sourceRange.getAddress(),
    title: typeof titleParam === "string" ? titleParam : null,
    position: typeof positionParam === "string" ? positionParam : null,
    dryRun: false,
  };
}

// ---- A. 観察系の残り2命令(docs/SPEC.md 参照)----
//
// getLayoutMap/captureRangeImage は観察系(読み取り専用)のため、B〜D群と
// 異なり dryRun フィールドは持たない(他の A群ハンドラと同じ)。

interface CaptureRangeImageResult {
  address: string;
  image: string;
  maxSize: number | null;
}

function captureRangeImage(workbook: ExcelScript.Workbook, op: MetaOp): CaptureRangeImageResult {
  const target = requireString(op, "target");
  const maxSizeParam = (op as { [key: string]: unknown }).maxSize;
  var maxSize: number | undefined;
  if (maxSizeParam !== undefined) {
    if (typeof maxSizeParam !== "number" || !isFinite(maxSizeParam) || maxSizeParam <= 0) {
      throw metaError("INVALID_PARAMS", "パラメータ 'maxSize' は正の数値で指定してください。");
    }
    maxSize = maxSizeParam;
  }

  const range = resolveTargetRange(workbook, target);
  // Range.getImage() による PNG(base64)取得。ローカルのモックは固定文字列を
  // 返す(brief.md 指示どおり)。実機での見た目・maxSize によるリサイズ挙動の
  // 検証は T006 のクラウド統合テストに委ねる(report.md に記録)。
  const image = range.getImage();
  return { address: range.getAddress(), image: image, maxSize: maxSize === undefined ? null : maxSize };
}

// getLayoutMap のスキャン上限。非表示行・非表示列・列幅の走査は行/列単位の
// 呼び出し(MAX_LAYOUT_SCAN_LINES)、塗り・罫線・テキスト方向は
// Range.getCell() によるセル単位の呼び出し(MAX_LAYOUT_SCAN_CELLS、
// getSheetSchema の書式スキャンと同じ「上限 + truncated」パターン)。
var MAX_LAYOUT_SCAN_LINES = 200;
var MAX_LAYOUT_SCAN_CELLS = 400;
var MAX_LAYOUT_TEXT_ORIENTATIONS = 50;

interface LayoutMergedArea {
  address: string;
  anchorAddress: string;
  rowCount: number;
  columnCount: number;
}

interface LayoutFillRegion {
  address: string;
  color: string;
}

interface LayoutBorderedRegion {
  address: string;
}

interface LayoutLineRange {
  from: number;
  to: number;
}

interface LayoutColumnLineRange {
  from: string;
  to: string;
}

interface LayoutTextOrientation {
  address: string;
  orientation: number;
}

interface LayoutColumnWidthsSummary {
  mode: number;
  extreme: Array<{ column: string; width: number }>;
}

interface GetLayoutMapResult {
  sheet: string;
  range: string;
  mergedAreas: LayoutMergedArea[];
  fillRegions: LayoutFillRegion[];
  borderedRegions: LayoutBorderedRegion[];
  hiddenRows: LayoutLineRange[];
  hiddenColumns: LayoutColumnLineRange[];
  columnWidths: LayoutColumnWidthsSummary;
  textOrientations: LayoutTextOrientation[];
  scannedRows: number;
  scannedColumns: number;
  scannedCells: number;
  truncated: boolean;
}

/**
 * getLayoutMap: 「視覚構造の構造化表現」(docs/SPEC.md)。セル単位の羅列では
 * なく、結合セル・塗り・罫線を領域単位(矩形の連結成分)に要約し、
 * 非表示行・列や極端な列幅は行/列番号の範囲として返す。トークン効率を
 * 優先し、AI の観察エスカレーションパス(原則10: getSheetSchema →
 * getLayoutMap → captureRangeImage)の中間段階として使う想定。
 */
function getLayoutMap(workbook: ExcelScript.Workbook, op: MetaOp): GetLayoutMapResult {
  const sheetName = requireString(op, "sheet");
  const sheet = resolveWorksheet(workbook, sheetName);
  const rangeParam = (op as { [key: string]: unknown }).range;
  if (rangeParam !== undefined && typeof rangeParam !== "string") {
    throw metaError("INVALID_PARAMS", "パラメータ 'range' は文字列で指定してください。");
  }

  var scanRange: ExcelScript.Range | undefined;
  if (typeof rangeParam === "string" && rangeParam.length > 0) {
    try {
      scanRange = sheet.getRange(rangeParam);
    } catch (e) {
      throw metaError(
        "INVALID_RANGE",
        "不正な range です: " + rangeParam,
        "A1 形式(例 'A1:D20'、シート名の接頭辞は付けない)で指定してください。"
      );
    }
  } else {
    scanRange = sheet.getUsedRange();
  }

  if (!scanRange) {
    return {
      sheet: sheetName,
      range: "",
      mergedAreas: [],
      fillRegions: [],
      borderedRegions: [],
      hiddenRows: [],
      hiddenColumns: [],
      columnWidths: { mode: 0, extreme: [] },
      textOrientations: [],
      scannedRows: 0,
      scannedColumns: 0,
      scannedCells: 0,
      truncated: false,
    };
  }

  const rowIndex0 = scanRange.getRowIndex();
  const colIndex0 = scanRange.getColumnIndex();
  const rowCount = scanRange.getRowCount();
  const colCount = scanRange.getColumnCount();
  var truncated = false;

  // 結合セル領域: RangeAreas による1回の bulk 呼び出しで取得する(このコード
  // 自体に走査上限は設けていない)。ただし公式リファレンスには「結合領域が
  // 512 を超えるとこのメソッドは失敗する」という実機側の上限が明記されて
  // おり(excelscript.range.yml の getMergedAreas)、その場合は例外が
  // dispatch() の catch で捕捉され INTERNAL_ERROR として返る(専用のハンドリ
  // ングはしていない。レビュー Round 1 [nit] 対応: 以前のコメントの
  // 「上限なし」は不正確だった)。

  const mergedAreas: LayoutMergedArea[] = [];
  const mergedRangeAreas = scanRange.getMergedAreas();
  if (mergedRangeAreas) {
    const areas = mergedRangeAreas.getAreas();
    for (let i = 0; i < areas.length; i++) {
      const a = areas[i];
      mergedAreas.push({
        address: a.getAddress(),
        anchorAddress: cellAddress(sheetName, a.getRowIndex(), a.getColumnIndex()),
        rowCount: a.getRowCount(),
        columnCount: a.getColumnCount(),
      });
    }
  }

  // 非表示行: 行単位の呼び出し(1行1回)。上限あり。
  const hiddenRowLines: number[] = [];
  const rowScanCount = Math.min(rowCount, MAX_LAYOUT_SCAN_LINES);
  if (rowScanCount < rowCount) {
    truncated = true;
  }
  for (let r = 0; r < rowScanCount; r++) {
    if (scanRange.getRow(r).getRowHidden()) {
      hiddenRowLines.push(rowIndex0 + r + 1);
    }
  }
  const hiddenRows = mergeConsecutiveNumbers(hiddenRowLines);

  // 非表示列・列幅: 列単位の呼び出し(1列2回)。上限あり。
  const hiddenColumnLines: number[] = [];
  const colWidths: number[] = [];
  const colScanCount = Math.min(colCount, MAX_LAYOUT_SCAN_LINES);
  if (colScanCount < colCount) {
    truncated = true;
  }
  for (let c = 0; c < colScanCount; c++) {
    const colRange = scanRange.getColumn(c);
    if (colRange.getColumnHidden()) {
      hiddenColumnLines.push(colIndex0 + c);
    }
    colWidths.push(colRange.getFormat().getColumnWidth());
  }
  const hiddenColumns = mergeConsecutiveNumbers(hiddenColumnLines).map(function (line) {
    return { from: columnIndexToLetters(line.from), to: columnIndexToLetters(line.to) };
  });
  const columnWidths = summarizeColumnWidths(colWidths, colIndex0);

  // 塗り・罫線・テキスト方向: セル単位の呼び出し(Range.getCell、上限あり)。
  // 罫線の有無は edgeTop/edgeLeft の2辺のみ確認する簡易判定
  // (罫線が引かれた領域を「格子状に区切られている」とみなす近似。厳密な
  // 4辺+内側の完全一致判定はしない。report.md に記録)。
  const scannedFillGrid: (string | null)[][] = [];
  const scannedBorderGrid: (string | null)[][] = [];
  const textOrientations: LayoutTextOrientation[] = [];
  var scannedCells = 0;
  var actualScannedRows = 0;
  for (let r = 0; r < rowCount; r++) {
    if (scannedCells + colCount > MAX_LAYOUT_SCAN_CELLS) {
      truncated = true;
      break;
    }
    const fillRow: (string | null)[] = [];
    const borderRow: (string | null)[] = [];
    for (let c = 0; c < colCount; c++) {
      scannedCells++;
      const cell = scanRange.getCell(r, c);
      const fmt = cell.getFormat();
      const fillColor = fmt.getFill().getColor();
      fillRow.push(fillColor && fillColor.toUpperCase() !== "#FFFFFF" ? fillColor : null);
      const hasBorder =
        fmt.getRangeBorder("edgeTop").getStyle() !== "none" || fmt.getRangeBorder("edgeLeft").getStyle() !== "none";
      borderRow.push(hasBorder ? "border" : null);
      const orientation = fmt.getTextOrientation();
      if (orientation !== 0 && textOrientations.length < MAX_LAYOUT_TEXT_ORIENTATIONS) {
        textOrientations.push({ address: cellAddress(sheetName, rowIndex0 + r, colIndex0 + c), orientation: orientation });
      }
    }
    scannedFillGrid.push(fillRow);
    scannedBorderGrid.push(borderRow);
    actualScannedRows = r + 1;
  }
  if (actualScannedRows < rowCount) {
    truncated = true;
  }

  const fillRegions: LayoutFillRegion[] = mergeRegions(actualScannedRows, colCount, function (r, c) {
    return scannedFillGrid[r][c];
  }).map(function (m) {
    return { address: regionAddress(sheetName, rowIndex0, colIndex0, m), color: m.key };
  });

  const borderedRegions: LayoutBorderedRegion[] = mergeRegions(actualScannedRows, colCount, function (r, c) {
    return scannedBorderGrid[r][c];
  }).map(function (m) {
    return { address: regionAddress(sheetName, rowIndex0, colIndex0, m) };
  });

  return {
    sheet: sheetName,
    range: scanRange.getAddress(),
    mergedAreas: mergedAreas,
    fillRegions: fillRegions,
    borderedRegions: borderedRegions,
    hiddenRows: hiddenRows,
    hiddenColumns: hiddenColumns,
    columnWidths: columnWidths,
    textOrientations: textOrientations,
    scannedRows: actualScannedRows,
    scannedColumns: colCount,
    scannedCells: scannedCells,
    truncated: truncated,
  };
}

/** 昇順の整数配列を、連続する数の範囲(from-to)にまとめる。 */
function mergeConsecutiveNumbers(nums: number[]): LayoutLineRange[] {
  const result: LayoutLineRange[] = [];
  for (let i = 0; i < nums.length; i++) {
    if (i > 0 && nums[i] === nums[i - 1] + 1) {
      result[result.length - 1].to = nums[i];
    } else {
      result.push({ from: nums[i], to: nums[i] });
    }
  }
  return result;
}

/**
 * 列幅の一覧から最頻値(mode)を求め、mode の2倍を超える/半分未満の列を
 * 「極端な列幅」として報告する(方眼紙のような均一な狭幅列の検出にも、
 * 逆に一部だけ極端に広い/狭い列の検出にも使える単純なヒューリスティック)。
 */
function summarizeColumnWidths(widths: number[], colIndex0: number): LayoutColumnWidthsSummary {
  if (widths.length === 0) {
    return { mode: 0, extreme: [] };
  }
  const counts: { [width: string]: number } = {};
  for (let i = 0; i < widths.length; i++) {
    const key = String(widths[i]);
    counts[key] = (counts[key] || 0) + 1;
  }
  var mode = widths[0];
  var modeCount = 0;
  for (const key in counts) {
    if (counts[key] > modeCount) {
      modeCount = counts[key];
      mode = Number(key);
    }
  }
  const extreme: Array<{ column: string; width: number }> = [];
  if (mode > 0) {
    for (let i = 0; i < widths.length; i++) {
      const w = widths[i];
      if (w > mode * 2 || w < mode * 0.5) {
        extreme.push({ column: columnIndexToLetters(colIndex0 + i), width: w });
      }
    }
  }
  return { mode: mode, extreme: extreme };
}

interface MergedRegion {
  rowStart: number;
  rowEnd: number;
  colStart: number;
  colEnd: number;
  key: string;
}

/**
 * rowCount x colCount の格子を keyAt(r, c) の戻り値(null は「対象外」)で
 * 走査し、同じ key を持つ矩形の連結成分(横方向のラン→縦方向に同じ幅・同じ
 * key のランが連続していればまとめる)を検出する。getLayoutMap の
 * 「セル単位の羅列ではなく領域単位の要約」を実現する共通アルゴリズム。
 * 斜めや L字型のつながりまでは1領域にまとめない(矩形の集まりとして
 * 報告する。厳密な連結成分検出ではない、という単純化)。
 */
function mergeRegions(rowCount: number, colCount: number, keyAt: (row: number, col: number) => string | null): MergedRegion[] {
  interface ActiveRegion {
    rowStart: number;
    rowEnd: number;
    colStart: number;
    colEnd: number;
    key: string;
  }
  const finished: MergedRegion[] = [];
  var active: ActiveRegion[] = [];

  for (let r = 0; r < rowCount; r++) {
    const runs: Array<{ colStart: number; colEnd: number; key: string }> = [];
    let c = 0;
    while (c < colCount) {
      const key = keyAt(r, c);
      if (key === null) {
        c++;
        continue;
      }
      let end = c;
      while (end + 1 < colCount && keyAt(r, end + 1) === key) {
        end++;
      }
      runs.push({ colStart: c, colEnd: end, key: key });
      c = end + 1;
    }

    const matched: boolean[] = active.map(function () {
      return false;
    });
    const nextActive: ActiveRegion[] = [];
    for (let i = 0; i < runs.length; i++) {
      const run = runs[i];
      var didMatch = false;
      for (let j = 0; j < active.length; j++) {
        if (
          !matched[j] &&
          active[j].colStart === run.colStart &&
          active[j].colEnd === run.colEnd &&
          active[j].key === run.key &&
          active[j].rowEnd === r - 1
        ) {
          active[j].rowEnd = r;
          matched[j] = true;
          nextActive.push(active[j]);
          didMatch = true;
          break;
        }
      }
      if (!didMatch) {
        nextActive.push({ rowStart: r, rowEnd: r, colStart: run.colStart, colEnd: run.colEnd, key: run.key });
      }
    }
    for (let j = 0; j < active.length; j++) {
      if (!matched[j]) {
        finished.push(active[j]);
      }
    }
    active = nextActive;
  }
  for (let i = 0; i < active.length; i++) {
    finished.push(active[i]);
  }
  return finished;
}

/** 領域(相対座標の MergedRegion)を、シート上の絶対アドレス文字列に変換する。 */
function regionAddress(sheetName: string, rowIndex0: number, colIndex0: number, m: MergedRegion): string {
  const start = cellAddress(sheetName, rowIndex0 + m.rowStart, colIndex0 + m.colStart);
  if (m.rowStart === m.rowEnd && m.colStart === m.colEnd) {
    return start;
  }
  const endAddr = columnIndexToLetters(colIndex0 + m.colEnd) + (rowIndex0 + m.rowEnd + 1);
  return start + ":" + endAddr;
}

// ---- F. メタハンドラ(docs/SPEC.md 参照)----

interface AssertResult {
  conditionType: string;
  passed: true;
  message: string;
}

function assertOp(workbook: ExcelScript.Workbook, op: MetaOp): AssertResult {
  const condition = (op as { [key: string]: unknown }).condition;
  if (!condition || typeof condition !== "object" || typeof (condition as { [key: string]: unknown }).type !== "string") {
    throw metaError(
      "INVALID_PARAMS",
      "パラメータ 'condition' は type を含むオブジェクトで指定してください。",
      "condition: { type: \"sheetExists\", sheet: \"...\" } のように指定してください。"
    );
  }
  const c = condition as { [key: string]: unknown };
  const type = c.type as string;

  if (type === "sheetExists") {
    const sheetName = requireConditionString(c, "sheet");
    if (!workbook.getWorksheet(sheetName)) {
      throw assertFailed(
        "シート '" + sheetName + "' が存在しません。",
        "getWorkbookInfo でシート一覧を確認してください。"
      );
    }
    return { conditionType: type, passed: true, message: "シート '" + sheetName + "' は存在します。" };
  }

  if (type === "tableExists") {
    const tableName = requireConditionString(c, "table");
    if (!findTable(workbook, tableName)) {
      throw assertFailed(
        "テーブル '" + tableName + "' が存在しません。",
        "getWorkbookInfo でテーブル一覧を確認してください。"
      );
    }
    return { conditionType: type, passed: true, message: "テーブル '" + tableName + "' は存在します。" };
  }

  if (type === "rangeNotEmpty") {
    const target = requireConditionString(c, "target");
    const range = resolveTargetRange(workbook, target);
    const values = range.getValues();
    const hasValue = values.some(function (row) {
      return row.some(function (v) { return v !== ""; });
    });
    if (!hasValue) {
      throw assertFailed(
        "範囲 '" + target + "' は空です。",
        "readRange や sampleRows で実際のデータ範囲を確認してください。"
      );
    }
    return { conditionType: type, passed: true, message: "範囲 '" + target + "' にはデータがあります。" };
  }

  if (type === "headerEquals") {
    const target = requireConditionString(c, "target");
    const expected = c.headers;
    if (!Array.isArray(expected)) {
      throw metaError(
        "INVALID_PARAMS",
        "condition.headers は文字列配列で指定してください。",
        "condition: { type: \"headerEquals\", target: \"Sheet1!A1:C1\", headers: [\"名前\", \"点数\"] } のように指定してください。"
      );
    }
    const range = resolveTargetRange(workbook, target);
    const actual = range.getValues()[0] || [];
    const matches =
      expected.length === actual.length &&
      expected.every(function (h: unknown, i: number) { return String(actual[i]) === String(h); });
    if (!matches) {
      throw assertFailed(
        "範囲 '" + target + "' のヘッダが期待値と一致しません(期待: [" + expected.join(", ") + "] / 実際: [" + actual.join(", ") + "])。",
        "readRange で実際のヘッダを確認し、condition.headers を修正してください。"
      );
    }
    return { conditionType: type, passed: true, message: "範囲 '" + target + "' のヘッダは期待値と一致します。" };
  }

  throw metaError(
    "INVALID_PARAMS",
    "condition.type '" + type + "' は未対応です。",
    "sheetExists/tableExists/rangeNotEmpty/headerEquals のいずれかを指定してください。"
  );
}

function assertFailed(message: string, hint: string): MetaErrorLike {
  return metaError("ASSERT_FAILED", message, hint);
}

function requireConditionString(condition: { [key: string]: unknown }, name: string): string {
  const v = condition[name];
  if (typeof v !== "string" || v.length === 0) {
    throw metaError(
      "INVALID_PARAMS",
      "condition." + name + " は必須の文字列です。",
      "condition に \"" + name + "\": \"...\" を指定してください。"
    );
  }
  return v;
}

interface CommentResult {
  text: string;
}

function commentOp(op: MetaOp): CommentResult {
  const text = requireString(op, "text");
  return { text: text };
}

interface AddCellCommentResult {
  address: string;
  text: string;
}

function addCellComment(workbook: ExcelScript.Workbook, op: MetaOp): AddCellCommentResult {
  const target = requireString(op, "target");
  const text = requireString(op, "text");
  const range = resolveTargetRange(workbook, target);
  if (range.getRowCount() !== 1 || range.getColumnCount() !== 1) {
    throw metaError(
      "INVALID_RANGE",
      "addCellComment の target は単一セルを指定してください: " + target,
      "セル1つのアドレス(例 'Sheet1!A1')を指定してください。"
    );
  }
  const sheet = range.getWorksheet();
  sheet.addComment(range, text);
  return { address: range.getAddress(), text: text };
}

// ---- パラメータ検証ヘルパー(INVALID_PARAMS を共通の仕組みで投げる) ----

function requireString(op: MetaOp, name: string): string {
  const v = (op as { [key: string]: unknown })[name];
  if (typeof v !== "string" || v.length === 0) {
    throw metaError(
      "INVALID_PARAMS",
      "パラメータ '" + name + "' は必須の文字列です。",
      "op に \"" + name + "\": \"...\" を指定してください。"
    );
  }
  return v;
}

function optionalBoolean(op: MetaOp, name: string, defaultValue: boolean): boolean {
  const v = (op as { [key: string]: unknown })[name];
  if (v === undefined) {
    return defaultValue;
  }
  if (typeof v !== "boolean") {
    throw metaError("INVALID_PARAMS", "パラメータ '" + name + "' は真偽値で指定してください。");
  }
  return v;
}

function optionalEnum(op: MetaOp, name: string, allowed: string[], defaultValue: string): string {
  const v = (op as { [key: string]: unknown })[name];
  if (v === undefined) {
    return defaultValue;
  }
  if (typeof v !== "string" || allowed.indexOf(v) < 0) {
    throw metaError(
      "INVALID_PARAMS",
      "パラメータ '" + name + "' は " + allowed.join("/") + " のいずれかで指定してください。"
    );
  }
  return v;
}

function optionalPositiveInteger(op: MetaOp, name: string, defaultValue: number): number {
  const v = (op as { [key: string]: unknown })[name];
  if (v === undefined) {
    return defaultValue;
  }
  if (typeof v !== "number" || !isFinite(v) || v <= 0 || Math.floor(v) !== v) {
    throw metaError("INVALID_PARAMS", "パラメータ '" + name + "' は正の整数で指定してください。");
  }
  return v;
}

/** 必須の正の整数パラメータ。C群の at/count(insertRows 等)のように既定値に倒せない場面で使う。 */
function requirePositiveInteger(op: MetaOp, name: string): number {
  const v = (op as { [key: string]: unknown })[name];
  if (typeof v !== "number" || !isFinite(v) || v <= 0 || Math.floor(v) !== v) {
    throw metaError(
      "INVALID_PARAMS",
      "パラメータ '" + name + "' は正の整数で指定してください。",
      "op に \"" + name + "\": 1 のように指定してください。"
    );
  }
  return v;
}

/** 任意の0以上の整数パラメータ。省略時は defaultValue(undefined も可)。addSheet の position / freezePanes の rows・columns で使う。 */
function optionalNonNegativeInteger(op: MetaOp, name: string, defaultValue: number | undefined): number | undefined {
  const v = (op as { [key: string]: unknown })[name];
  if (v === undefined) {
    return defaultValue;
  }
  if (typeof v !== "number" || !isFinite(v) || v < 0 || Math.floor(v) !== v) {
    throw metaError("INVALID_PARAMS", "パラメータ '" + name + "' は0以上の整数で指定してください。");
  }
  return v;
}

// ---- ヘルパー ----

function metaError(code: string, message: string, hint?: string): MetaErrorLike {
  const err = new Error(message) as MetaErrorLike;
  err.code = code;
  if (hint !== undefined) {
    err.hint = hint;
  }
  return err;
}

function toErrorObj(e: unknown, fallbackCode?: string): ErrorObj {
  if (e && typeof e === "object" && "code" in e && "message" in e) {
    const me = e as MetaErrorLike;
    const obj: ErrorObj = { code: me.code, message: me.message };
    if (me.hint !== undefined) {
      obj.hint = me.hint;
    }
    return obj;
  }
  const message = e instanceof Error ? e.message : String(e);
  return { code: fallbackCode || "INTERNAL_ERROR", message: message };
}

function summarize(results: OpResult[]): Summary {
  let succeeded = 0;
  let failed = 0;
  let skipped = 0;
  for (let i = 0; i < results.length; i++) {
    const r = results[i];
    if (r.skipped) {
      skipped++;
    } else if (r.ok) {
      succeeded++;
    } else {
      failed++;
    }
  }
  return { total: results.length, succeeded: succeeded, failed: failed, skipped: skipped };
}
