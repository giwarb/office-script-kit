// Node.js / node:test の最小 ambient 型宣言。
//
// このプロジェクトは devDependencies を typescript のみに限定しているため
// @types/node を導入できない。tests/ 配下と自作テストハーネスが実際に使う
// Node 組み込み API・node:test API だけを手書きしている。
// (types/excelscript.d.ts と同じ「使う分だけ育てる」方針)
//
// 必要な API が増えたら、このファイルに追記していく。

declare const __dirname: string;

declare module "node:fs" {
  export function readFileSync(path: string, encoding: "utf8"): string;
  export function existsSync(path: string): boolean;
}

declare module "node:path" {
  export function join(...parts: string[]): string;
  export function resolve(...parts: string[]): string;
}

declare module "node:test" {
  export interface TestContext {
    name: string;
  }
  export type TestFn = (t: TestContext) => void | Promise<void>;
  export function test(name: string, fn: TestFn): void;
  export function describe(name: string, fn: () => void): void;
}

declare module "node:assert/strict" {
  interface StrictAssert {
    (value: unknown, message?: string | Error): asserts value;
    ok(value: unknown, message?: string | Error): asserts value;
    equal(actual: unknown, expected: unknown, message?: string | Error): void;
    notEqual(actual: unknown, expected: unknown, message?: string | Error): void;
    deepEqual(actual: unknown, expected: unknown, message?: string | Error): void;
    throws(fn: () => unknown, message?: string | Error): void;
    doesNotThrow(fn: () => unknown, message?: string | Error): void;
    match(value: string, regExp: RegExp, message?: string | Error): void;
  }
  const assert: StrictAssert;
  export default assert;
}
