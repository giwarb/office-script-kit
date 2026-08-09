// ExcelScript (Office Scripts) の最小 ambient 型宣言。
//
// 公式の型パッケージ(@types/office-scripts 相当)は使わず、本プロジェクトが
// 実際に使う API 面だけを手書きしている。実装(src/meta-ops.ts)の進行に
// 合わせて、必要になった型・メンバをこのファイルに追加していく方針。
//
// import/export を持たないため、このファイルはグローバルな ambient 宣言
// (import/export のない .ts ファイルはスクリプトとして扱われ、宣言はすべて
// グローバルスコープに入る)。Office Scripts の実行環境と同様に、
// src/meta-ops.ts からは import なしでそのまま `ExcelScript` 名前空間を
// 参照できる。

declare namespace ExcelScript {
  /**
   * セルに入る値の型。Office Scripts の実際の型はこれより広い
   * (EntityValue など)が、現時点で使う範囲に絞っている。
   */
  type CellValue = string | number | boolean;

  interface Workbook {
    /** ブック内の全ワークシートを取得する。 */
    getWorksheets(): Worksheet[];
    /** 指定名のワークシートを取得する。存在しない場合は undefined。 */
    getWorksheet(name: string): Worksheet | undefined;
    /** アクティブなワークシートを取得する。 */
    getActiveWorksheet(): Worksheet;
    /** 新しいワークシートを追加する。名前省略時は自動採番。 */
    addWorksheet(name?: string): Worksheet;
  }

  interface Worksheet {
    /** シート名を取得する。 */
    getName(): string;
    /** シート名を変更する。 */
    setName(name: string): void;
    /**
     * A1 形式のアドレスからレンジを取得する。
     * シート名を含めても含めなくてもよい(含めた場合はこのシートのものと
     * 一致している必要がある)。
     */
    getRange(address?: string): Range;
    /**
     * 値または書式を持つセルの最小範囲を取得する。
     * 何も入力されていないシートでは undefined を返す。
     */
    getUsedRange(): Range | undefined;
    /** このシートに属するテーブル一覧を取得する。 */
    getTables(): Table[];
    /** 指定名のテーブルを取得する。存在しない場合は undefined。 */
    getTable(name: string): Table | undefined;
  }

  interface Range {
    /** レンジの値(2次元配列)を取得する。 */
    getValues(): CellValue[][];
    /** レンジに値(2次元配列)を書き込む。寸法はレンジと一致させる。 */
    setValues(values: CellValue[][]): void;
    /** レンジの数式(2次元配列、文字列)を取得する。数式のないセルは値の文字列表現。 */
    getFormulas(): string[][];
    /** レンジに数式(2次元配列)を書き込む。 */
    setFormulas(formulas: string[][]): void;
    /** レンジの行数。 */
    getRowCount(): number;
    /** レンジの列数。 */
    getColumnCount(): number;
    /** シート名を含む A1 形式のアドレス("Sheet1!A1:B3")を取得する。 */
    getAddress(): string;
  }

  interface Table {
    /** テーブル名を取得する。 */
    getName(): string;
  }
}
