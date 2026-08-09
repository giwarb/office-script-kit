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

  /** シートの可視性。VeryHidden は UI からは再表示できない非表示状態。 */
  type SheetVisibility = "Visible" | "Hidden" | "VeryHidden";

  /**
   * Range.clear() の対象。公式リファレンス(excelscript.clearapplyto.yml)には
   * このほか "hyperlinks"/"removeHyperlinks"/"resetContents" もあるが、
   * 本プロジェクトが使うのは "all"/"contents"/"formats" の3つ(docs/SPEC.md
   * clearRange 参照)なので、型としては全メンバを宣言しつつ実装側では
   * その3つのみを許可する。
   */
  type RangeClearApplyTo = "all" | "contents" | "formats" | "hyperlinks" | "removeHyperlinks" | "resetContents";

  /** Worksheet.addComment() 等が受け取るコメント本文の種別。本プロジェクトは "plain" のみ使う。 */
  type CommentContentType = "plain" | "mention";

  interface Workbook {
    /** ブック内の全ワークシートを取得する。 */
    getWorksheets(): Worksheet[];
    /** 指定名のワークシートを取得する。存在しない場合は undefined。 */
    getWorksheet(name: string): Worksheet | undefined;
    /** アクティブなワークシートを取得する。 */
    getActiveWorksheet(): Worksheet;
    /** 新しいワークシートを追加する。名前省略時は自動採番。 */
    addWorksheet(name?: string): Worksheet;
    /** ブックに定義されている名前(定義名)一覧を取得する。 */
    getNames(): NamedItem[];
    /** 定義名を追加する。reference は数式文字列("=Sheet1!$A$1:$B$2" 等)。 */
    addNamedItem(name: string, reference: string, comment?: string): NamedItem;
  }

  interface Comment {
    /** コメント本文(プレーンテキスト)を取得する。 */
    getContent(): string;
  }

  interface Worksheet {
    /** シート名を取得する。 */
    getName(): string;
    /** シート名を変更する。 */
    setName(name: string): void;
    /** シートの可視性を取得する。 */
    getVisibility(): SheetVisibility;
    /** シートの可視性を設定する。 */
    setVisibility(visibility: SheetVisibility): void;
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
    /** 指定範囲(ヘッダ含む)からテーブルを作成する。名前は自動採番、setName で変更する。 */
    addTable(address: string, hasHeaders: boolean): Table;
    /**
     * 指定セルにコメントを追加する。cellAddress が単一セルでない範囲の場合は
     * 例外(InvalidArgument)になる(公式リファレンス
     * excelscript.worksheet.yml の addComment 参照)。contentType 省略時は
     * "plain"。
     */
    addComment(cellAddress: Range | string, content: string, contentType?: CommentContentType): Comment;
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
    /** シート内での 0-based 開始行インデックス。 */
    getRowIndex(): number;
    /** シート内での 0-based 開始列インデックス。 */
    getColumnIndex(): number;
    /**
     * レンジの表示形式(数値書式)を 2 次元配列で取得する(実在の bulk API。
     * 単数形の `getNumberFormat()` は先頭セルの値だけを返す別メンバであり、
     * 本プロジェクトでは使わないため宣言していない)。
     */
    getNumberFormats(): string[][];
    /** レンジの表示形式(数値書式)を 2 次元配列で設定する。寸法はレンジと一致させる。 */
    setNumberFormats(numberFormats: string[][]): void;
    /** レンジの書式(フォント・塗りつぶし等)を操作するオブジェクトを取得する。 */
    getFormat(): RangeFormat;
    /**
     * レンジ内の行・列インデックス(このレンジの左上セルからの相対位置)を
     * 指定して単一セルのレンジを取得する。セル単位の書式読み取りが必要な
     * 場面(getSheetSchema の書式ベース入力セル検出)でのみ、上限を設けた
     * 上で使う(brief.md の「セル単位ループでの API 呼び出し禁止」は
     * getValues/setValues 等の一括操作の話であり、実在の ExcelScript には
     * セル単位の書式を一括取得する API が無いための已むを得ない例外。
     * 詳細は tasks/T003-interpreter-observation/report.md 参照)。
     */
    getCell(row: number, column: number): Range;
    /** レンジ内の指定列(0-based、このレンジ内での相対位置)を取得する(実在の bulk API)。 */
    getColumn(column: number): Range;
    /** このレンジが属するワークシートを取得する。 */
    getWorksheet(): Worksheet;
    /**
     * レンジの値・書式をクリアする。applyTo 省略時は "all"(実在 API 上の
     * 既定値。公式リファレンスに明記はないが、本プロジェクトでは
     * clearRange の `what` を必須パラメータにしているため省略時の挙動には
     * 依存しない)。
     */
    clear(applyTo?: RangeClearApplyTo): void;
    /**
     * このレンジに重なる結合セル領域を返す。結合が無ければ undefined
     * (公式リファレンス excelscript.range.yml の getMergedAreas 参照:
     * 「RangeAreas オブジェクトが存在しない場合は undefined を返す」)。
     */
    getMergedAreas(): RangeAreas | undefined;
    /** レンジのセルを1つの結合セルにする。across: true で行ごとに個別結合。 */
    merge(across?: boolean): void;
  }

  /**
   * 複数の矩形範囲(結合セル領域など)をまとめて表すオブジェクト。
   * 本プロジェクトでは Range.getMergedAreas() の戻り値としてのみ使う。
   * 公式リファレンスにあるメンバのうち、実際に使う面だけを宣言している。
   */
  interface RangeAreas {
    /** この RangeAreas を構成する矩形レンジの一覧を取得する。 */
    getAreas(): Range[];
    /** 矩形レンジの数を取得する。 */
    getAreaCount(): number;
    /** シート名込みの A1 形式アドレス(複数矩形はカンマ区切り)を取得する。 */
    getAddress(): string;
  }

  interface RangeFormat {
    /** フォント書式を操作するオブジェクトを取得する。 */
    getFont(): RangeFont;
    /** 塗りつぶし書式を操作するオブジェクトを取得する。 */
    getFill(): RangeFill;
  }

  interface RangeFont {
    /**
     * フォント色を "#RRGGBB" 形式で取得する。複数セルにまたがるレンジに
     * 対して呼び出した場合、先頭セル(行0・列0)の値を返す(実際の
     * ExcelScript の仕様どおり。複数セルの書式が混在していても検知は
     * できない)。
     */
    getColor(): string;
    /** フォント色を "#RRGGBB" 形式で設定する。レンジ全体に一括適用される。 */
    setColor(color: string): void;
    /** 太字かどうかを取得する。複数セルにまたがる場合は先頭セルの値を返す。 */
    getBold(): boolean;
    /** 太字を設定する。レンジ全体に一括適用される。 */
    setBold(bold: boolean): void;
  }

  interface RangeFill {
    /**
     * 塗りつぶし色を "#RRGGBB" 形式で取得する。複数セルにまたがるレンジに
     * 対して呼び出した場合、先頭セル(行0・列0)の値を返す。
     */
    getColor(): string;
    /** 塗りつぶし色を "#RRGGBB" 形式で設定する。レンジ全体に一括適用される。 */
    setColor(color: string): void;
  }

  interface Table {
    /** テーブル名を取得する。 */
    getName(): string;
    /** テーブル名を変更する。 */
    setName(name: string): void;
    /** テーブル全体(ヘッダ含む、集計行は対象外)のレンジを取得する。 */
    getRange(): Range;
    /** ヘッダ行のレンジを取得する。ヘッダなしテーブルでは例外を投げる。 */
    getHeaderRowRange(): Range;
    /** ヘッダ行を除いたデータ本体のレンジを取得する。 */
    getRangeBetweenHeaderAndTotal(): Range;
    /** テーブルのデータ行数(ヘッダ・集計行は含まない)を取得する。 */
    getRowCount(): number;
    /** テーブルに1行追加する。index 省略/null/-1 は末尾に追加。 */
    addRow(index?: number, values?: CellValue[]): void;
    /** テーブルに複数行追加する。index 省略/null/-1 は末尾に追加。 */
    addRows(index?: number, values?: CellValue[][]): void;
  }

  interface NamedItem {
    /** 定義名を取得する。 */
    getName(): string;
    /** 定義名の参照式("=Sheet1!$A$1:$B$2" 等)を取得する。 */
    getFormula(): string;
  }
}
