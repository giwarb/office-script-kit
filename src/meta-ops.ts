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
  inputCells: SheetSchemaInputCells;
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
var MAX_FORMAT_SCAN_CELLS = 300;

function getSheetSchema(workbook: ExcelScript.Workbook, op: MetaOp): SheetSchema {
  const sheetName = requireString(op, "sheet");
  const sheet = resolveWorksheet(workbook, sheetName);
  const used = sheet.getUsedRange();

  if (!used) {
    return {
      sheet: sheetName,
      hasData: false,
      headerRow: null,
      rowCount: 0,
      columns: [],
      emptyColumns: [],
      inputCells: { candidates: [], scannedCells: 0, totalDataCells: 0, truncated: false },
    };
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

  // 書式ベースの入力セル検出。RangeFont/RangeFill にセル単位の一括読み取り
  // API が無いため、Range.getCell(row, column) で 1 セルずつ読む
  // (MAX_FORMAT_SCAN_CELLS で上限を切り、超えたら truncated: true)。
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

  return {
    sheet: sheetName,
    hasData: true,
    headerRow: headerDetected ? rowIndex0 + 1 : null,
    rowCount: dataValues.length,
    columns: columns,
    emptyColumns: emptyColumns,
    inputCells: {
      candidates: candidates,
      scannedCells: scanned,
      totalDataCells: totalDataCells,
      truncated: scanned < totalDataCells,
    },
  };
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
      return { table: t, sheet: sheets[i] };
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
  const resolved = resolveWriteRange(workbook, target, grid.rowCount, grid.colCount);
  checkMergedCellWrite(resolved.range, resolved.sheetName);

  const dryRun = isDryRun(options);
  if (!dryRun) {
    resolved.range.setValues(grid.arr);
  }
  return {
    address: resolved.range.getAddress(),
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
  const resolved = resolveWriteRange(workbook, target, grid.rowCount, grid.colCount);
  checkMergedCellWrite(resolved.range, resolved.sheetName);

  const quoted = grid.arr.map(function (row) {
    return row.map(function (f) { return autoQuoteSheetNames(f); });
  });

  const dryRun = isDryRun(options);
  var preview: EchoCell[] = [];
  if (!dryRun) {
    resolved.range.setFormulas(quoted);
    preview = echoFirstCells(resolved.range, resolved.sheetName, SET_FORMULAS_ECHO_MAX_CELLS);
  }
  return {
    address: resolved.range.getAddress(),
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

interface WriteTarget {
  range: ExcelScript.Range;
  sheetName: string;
}

/**
 * target を書き込み先レンジに解決する。target が単一セル(コロン無し)の
 * 場合は values/formulas の寸法から範囲を自動決定し、target が明示範囲
 * (コロン有り)の場合は寸法が一致するか検証して不一致なら SIZE_MISMATCH を
 * 投げる(docs/SPEC.md writeRange 参照。setFormulas にも同じ規約を適用する)。
 */
function resolveWriteRange(workbook: ExcelScript.Workbook, target: string, rowCount: number, colCount: number): WriteTarget {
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
      return { range: anchor, sheetName: parsed.sheetName };
    }
    const startRow0 = anchor.getRowIndex();
    const startCol0 = anchor.getColumnIndex();
    const startAddr = columnIndexToLetters(startCol0) + (startRow0 + 1);
    const endAddr = columnIndexToLetters(startCol0 + colCount - 1) + (startRow0 + rowCount);
    try {
      return { range: sheet.getRange(startAddr + ":" + endAddr), sheetName: parsed.sheetName };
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
  return { range: range, sheetName: parsed.sheetName };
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
