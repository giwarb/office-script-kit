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
    // A. 観察系(docs/SPEC.md 参照)。B〜F 群のハンドラは以降のタスクで追加していく。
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
