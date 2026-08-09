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
    // 各命令のハンドラは T003 以降でここに追加していく(docs/SPEC.md の命令カタログ参照)。
    default:
      throw metaError("UNKNOWN_OP", "未知の命令です: " + op.op, "対応している op 名か確認してください。");
  }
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
