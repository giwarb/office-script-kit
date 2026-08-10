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

  /**
   * Range.insert() が受け取る、挿入時に既存セルをどちらへシフトするか
   * (公式リファレンス excelscript.insertshiftdirection.yml。メンバは
   * down/right の2つのみ実在)。
   */
  type InsertShiftDirection = "down" | "right";

  /**
   * Range.delete() が受け取る、削除時に周囲のセルをどちらへシフトするか
   * (公式リファレンス excelscript.deleteshiftdirection.yml。メンバは
   * left/up の2つのみ実在)。
   */
  type DeleteShiftDirection = "left" | "up";

  /** RangeFormat の水平方向の配置(公式リファレンス excelscript.horizontalalignment.yml、全メンバ実在)。 */
  type HorizontalAlignment =
    | "general"
    | "left"
    | "center"
    | "right"
    | "fill"
    | "justify"
    | "centerAcrossSelection"
    | "distributed";

  /** RangeFormat の垂直方向の配置(公式リファレンス excelscript.verticalalignment.yml、全メンバ実在)。 */
  type VerticalAlignment = "top" | "center" | "bottom" | "justify" | "distributed";

  /**
   * RangeFormat.getRangeBorder() が受け取る罫線位置の指定
   * (公式リファレンス excelscript.borderindex.yml、全メンバ実在)。本プロジェクトが
   * applyFormat の borders プリセットで使うのは edge4方向 + inside2方向のみ
   * (diagonalDown/diagonalUp は未使用)。
   */
  type BorderIndex =
    | "edgeTop"
    | "edgeBottom"
    | "edgeLeft"
    | "edgeRight"
    | "insideHorizontal"
    | "insideVertical"
    | "diagonalDown"
    | "diagonalUp";

  /**
   * RangeBorder の線種(公式リファレンス excelscript.borderlinestyle.yml、
   * 全メンバ実在)。本プロジェクトが使うのは "continuous"(罫線を引く)と
   * "none"(罫線を消す)のみ。
   */
  type BorderLineStyle =
    | "continuous"
    | "dash"
    | "dashDot"
    | "dashDotDot"
    | "dot"
    | "double"
    | "none"
    | "slantDashDot";

  /**
   * 条件付き書式の種別(公式リファレンス excelscript.conditionalformattype.yml、
   * 全メンバ実在)。docs/SPEC.md の conditionalFormat が対応するプリセットは
   * "colorScale"/"dataBar"/"cellValue" の3つのみ(他は未使用)。
   */
  type ConditionalFormatType =
    | "cellValue"
    | "colorScale"
    | "containsText"
    | "custom"
    | "dataBar"
    | "iconSet"
    | "presetCriteria"
    | "topBottom";

  /**
   * CellValueConditionalFormat のルールで使う比較演算子
   * (公式リファレンス excelscript.conditionalcellvalueoperator.yml)。
   * "invalid" はエラー状態を表すメンバであり、書き込み用途では使わないため
   * 宣言から除外している。
   */
  type ConditionalCellValueOperator =
    | "between"
    | "equalTo"
    | "greaterThan"
    | "greaterThanOrEqual"
    | "lessThan"
    | "lessThanOrEqual"
    | "notBetween"
    | "notEqualTo";

  /**
   * CellValueConditionalFormat.setRule() に渡すルール
   * (公式リファレンス excelscript.conditionalcellvaluerule.yml 実在)。
   */
  interface ConditionalCellValueRule {
    formula1: string;
    formula2?: string;
    operator: ConditionalCellValueOperator;
  }

  /**
   * ソート条件1件を表す(公式リファレンス excelscript.sortfield.yml)。
   * 実在の SortField は他に color/dataOption/icon/sortOn/subField も持つが、
   * 本プロジェクトの sortRange/sortTable は列指定+昇順降順のみのシンプルな
   * ソートしか提供しないため、その2メンバのみ宣言している(未使用メンバは
   * 他の入力オブジェクト型と同じ方針で宣言を省略。ConditionalCellValueRule
   * 等と同様)。
   */
  interface SortField {
    key: number;
    ascending?: boolean;
  }

  /**
   * Filter.applyCustomFilter() の第3引数(2つの criterion 文字列を
   * 結合する演算子。公式リファレンス excelscript.filteroperator.yml、
   * 全メンバ実在)。本プロジェクトの filterTable は単一 criterion のみ
   * 生成するため実際には渡さないが、関数シグネチャの型としては必要。
   */
  type FilterOperator = "and" | "or";

  /**
   * FilterDatetime.specificity が取る値(公式リファレンス
   * excelscript.filterdatetimespecificity.yml、全メンバ実在)。
   * 本プロジェクトは日付フィルタ(FilterDatetime)自体を使わないが、
   * Filter.applyValuesFilter() のシグネチャに含まれるため型として宣言する。
   */
  type FilterDatetimeSpecificity = "day" | "hour" | "minute" | "month" | "second" | "year";

  /**
   * Filter.applyValuesFilter() が受け取れる日付フィルタ条件
   * (公式リファレンス excelscript.filterdatetime.yml 実在)。本プロジェクトの
   * filterTable は文字列の values 配列のみサポートし、この型のインスタンスは
   * 生成しない(シグネチャ上宣言するのみ)。
   */
  interface FilterDatetime {
    date: string;
    specificity: FilterDatetimeSpecificity;
  }

  /**
   * Worksheet.addChart() が受け取るグラフの種類(公式リファレンス
   * excelscript.charttype.yml)。"invalid" はエラー状態を表すメンバであり、
   * ConditionalCellValueOperator と同じ理由で宣言から除外している。
   * addChart の chartType パラメータ("line"/"bar"/"pie"/"scatter")は
   * この実在メンバへの独自の対応表(CHART_TYPE_MAP、src/meta-ops.ts)を
   * 経由するため、ここでは実在する全メンバを宣言しておく。
   */
  type ChartType =
    | "area"
    | "areaStacked"
    | "areaStacked100"
    | "barClustered"
    | "barOfPie"
    | "barStacked"
    | "barStacked100"
    | "boxwhisker"
    | "bubble"
    | "bubble3DEffect"
    | "columnClustered"
    | "columnStacked"
    | "columnStacked100"
    | "coneBarClustered"
    | "coneBarStacked"
    | "coneBarStacked100"
    | "coneCol"
    | "coneColClustered"
    | "coneColStacked"
    | "coneColStacked100"
    | "cylinderBarClustered"
    | "cylinderBarStacked"
    | "cylinderBarStacked100"
    | "cylinderCol"
    | "cylinderColClustered"
    | "cylinderColStacked"
    | "cylinderColStacked100"
    | "doughnut"
    | "doughnutExploded"
    | "funnel"
    | "histogram"
    | "line"
    | "lineMarkers"
    | "lineMarkersStacked"
    | "lineMarkersStacked100"
    | "lineStacked"
    | "lineStacked100"
    | "pareto"
    | "pie"
    | "pieExploded"
    | "pieOfPie"
    | "pyramidBarClustered"
    | "pyramidBarStacked"
    | "pyramidBarStacked100"
    | "pyramidCol"
    | "pyramidColClustered"
    | "pyramidColStacked"
    | "pyramidColStacked100"
    | "radar"
    | "radarFilled"
    | "radarMarkers"
    | "regionMap"
    | "stockHLC"
    | "stockOHLC"
    | "stockVHLC"
    | "stockVOHLC"
    | "sunburst"
    | "surface"
    | "surfaceTopView"
    | "surfaceTopViewWireframe"
    | "surfaceWireframe"
    | "treemap"
    | "waterfall"
    | "xyscatter"
    | "xyscatterLines"
    | "xyscatterLinesNoMarkers"
    | "xyscatterSmooth"
    | "xyscatterSmoothNoMarkers";

  /**
   * Worksheet.addChart() / Chart.setData() が受け取る、系列を行/列どちらから
   * 取るかの指定(公式リファレンス excelscript.chartseriesby.yml、全メンバ
   * 実在)。本プロジェクトの addChart は常に省略(Excel既定の "auto" 相当)
   * するため実際には渡さないが、関数シグネチャの型としては必要。
   */
  type ChartSeriesBy = "auto" | "columns" | "rows";

  interface Workbook {
    /** ブック内の全ワークシートを取得する。 */
    getWorksheets(): Worksheet[];
    /** 指定名のワークシートを取得する。存在しない場合は undefined。 */
    getWorksheet(name: string): Worksheet | undefined;
    /** アクティブなワークシートを取得する。 */
    getActiveWorksheet(): Worksheet;
    /** 新しいワークシートを追加する(末尾に追加される)。名前省略時は自動採番。 */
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
    /**
     * ワークシートをブックから削除する(公式リファレンス
     * excelscript.worksheet.yml の delete 参照。VeryHidden シートは削除前に
     * 可視性を変更する必要があるが、本プロジェクトでは扱わない)。
     */
    delete(): void;
    /** ブック内でのワークシートの位置(0-based)を取得する。 */
    getPosition(): number;
    /** ワークシートをブック内の指定位置(0-based)に移動する。 */
    setPosition(position: number): void;
    /** 開始行・開始列インデックス(0-based)と行数・列数を指定してレンジを取得する。 */
    getRangeByIndexes(startRow: number, startColumn: number, rowCount: number, columnCount: number): Range;
    /** ウィンドウ枠の固定(フリーズペイン)を操作するオブジェクトを取得する。 */
    getFreezePanes(): WorksheetFreezePanes;
    /**
     * 新しいグラフを作成する(公式リファレンス excelscript.worksheet.yml の
     * addChart 参照)。seriesBy は本プロジェクトでは未使用(省略時は Excel
     * 既定の "auto" 相当)。
     */
    addChart(type: ChartType, sourceData: Range, seriesBy?: ChartSeriesBy): Chart;
    /** このシートに属するグラフ一覧を取得する(addChart のテスト検証用にも使う)。 */
    getCharts(): Chart[];
  }

  /**
   * ウィンドウ枠の固定(フリーズペイン)を操作するオブジェクト
   * (公式リファレンス excelscript.worksheetfreezepanes.yml 実在)。
   */
  interface WorksheetFreezePanes {
    /** 先頭 count 行を固定する。0 は固定解除。 */
    freezeRows(count?: number): void;
    /** 先頭 count 列を固定する。0 は固定解除。 */
    freezeColumns(count?: number): void;
    /** frozenRange の左上を基準に行・列を同時に固定する。 */
    freezeAt(frozenRange: Range | string): void;
    /** 現在固定されている範囲を取得する。固定なしなら undefined。 */
    getLocation(): Range | undefined;
    /** 固定をすべて解除する。 */
    unfreeze(): void;
  }

  /**
   * グラフオブジェクト(公式リファレンス excelscript.chart.yml 実在)。
   * 本プロジェクトの addChart が使う面(名前・種類・タイトル・位置)だけを
   * 宣言している。
   */
  interface Chart {
    /** グラフ名(自動採番)を取得する。 */
    getName(): string;
    /** グラフの種類を取得する。 */
    getChartType(): ChartType;
    /** グラフのタイトルオブジェクト(テキスト・表示状態)を取得する。 */
    getTitle(): ChartTitle;
    /**
     * グラフをワークシート上のセル位置に配置する(公式リファレンス
     * excelscript.chart.yml の setPosition 参照。endCell は本プロジェクトでは
     * 未使用)。
     */
    setPosition(startCell: Range | string, endCell?: Range | string): void;
  }

  /** グラフのタイトルオブジェクト(公式リファレンス excelscript.charttitle.yml)。本プロジェクトが使う面のみ宣言。 */
  interface ChartTitle {
    /** タイトルの文字列を取得する。 */
    getText(): string;
    /** タイトルの文字列を設定する。 */
    setText(text: string): void;
    /** タイトルが表示されているかどうかを取得する。 */
    getVisible(): boolean;
    /** タイトルの表示・非表示を設定する。 */
    setVisible(visible: boolean): void;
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
    /**
     * このレンジの位置にセルを挿入し、既存セルを shift 方向にずらす。
     * 戻り値は挿入されて空になった新しいレンジ(公式リファレンス
     * excelscript.range.yml の insert 参照)。
     */
    insert(shift: InsertShiftDirection): Range;
    /** このレンジのセルを削除し、周囲のセルを shift 方向にずらす。 */
    delete(shift: DeleteShiftDirection): void;
    /**
     * レンジ内の全行が非表示かどうか(実際の ExcelScript は「一部だけ非表示」の
     * 場合 null を返すが、本プロジェクトの型は簡略化して boolean のみ扱う。
     * 詳細は tests/mock/excel-mock.ts のコメント参照)。
     */
    getRowHidden(): boolean;
    /** レンジ内の全行の非表示状態を設定する。 */
    setRowHidden(hidden: boolean): void;
    /** レンジ内の全列が非表示かどうか(getRowHidden と同様の簡略化)。 */
    getColumnHidden(): boolean;
    /** レンジ内の全列の非表示状態を設定する。 */
    setColumnHidden(hidden: boolean): void;
    /** レンジ内の指定行(0-based、このレンジ内での相対位置)を取得する。 */
    getRow(row: number): Range;
    /** このレンジが含む行を、シート全体の行として拡張したレンジを取得する。 */
    getEntireRow(): Range;
    /** このレンジが含む列を、シート全体の列として拡張したレンジを取得する。 */
    getEntireColumn(): Range;
    /** レンジを Base64 エンコードされた PNG 画像としてレンダリングする。 */
    getImage(): string;
    /** このレンジに条件付き書式を追加する。 */
    addConditionalFormat(type: ConditionalFormatType): ConditionalFormat;
    /** このレンジに重なる条件付き書式の一覧を取得する。 */
    getConditionalFormats(): ConditionalFormat[];
    /** このレンジのソート操作を管理するオブジェクトを取得する(公式リファレンス excelscript.range.yml の getSort 参照)。 */
    getSort(): RangeSort;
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

  /**
   * レンジのソート操作を管理するオブジェクト(公式リファレンス
   * excelscript.rangesort.yml 実在)。実際の apply() は matchCase/hasHeaders/
   * orientation/method も受け取るが、本プロジェクトの sortRange は列指定+
   * 昇順降順のみのシンプルなソートしか提供しないため、fields のみの
   * オーバーロードとして宣言している(未使用の追加パラメータを渡さずに
   * 呼び出すのは実在シグネチャ上も有効)。
   */
  interface RangeSort {
    apply(fields: SortField[]): void;
  }

  interface RangeFormat {
    /** フォント書式を操作するオブジェクトを取得する。 */
    getFont(): RangeFont;
    /** 塗りつぶし書式を操作するオブジェクトを取得する。 */
    getFill(): RangeFill;
    /**
     * レンジ内の全列の幅を取得する(列幅が均一でない場合、実際の
     * ExcelScript は null を返すが、本プロジェクトの型は簡略化して number
     * のみ扱う)。
     */
    getColumnWidth(): number;
    /** レンジが含む列全ての幅を設定する。 */
    setColumnWidth(columnWidth: number): void;
    /** レンジが含む列の幅を、内容に合わせて自動調整する。 */
    autofitColumns(): void;
    /** 水平方向の配置を取得する。 */
    getHorizontalAlignment(): HorizontalAlignment;
    /** 水平方向の配置を設定する。 */
    setHorizontalAlignment(horizontalAlignment: HorizontalAlignment): void;
    /** 垂直方向の配置を取得する。 */
    getVerticalAlignment(): VerticalAlignment;
    /** 垂直方向の配置を設定する。 */
    setVerticalAlignment(verticalAlignment: VerticalAlignment): void;
    /** 折り返して全体を表示するかどうかを取得する。 */
    getWrapText(): boolean;
    /** 折り返して全体を表示するかどうかを設定する。 */
    setWrapText(wrapText: boolean): void;
    /** 指定位置(上下左右・内側)の罫線オブジェクトを取得する。 */
    getRangeBorder(index: BorderIndex): RangeBorder;
    /**
     * テキストの回転角度(-90〜90、または縦書きの180)を取得する。均一でない
     * 場合、実際の ExcelScript は null を返すが、本プロジェクトの型は
     * 簡略化して number のみ扱う。
     */
    getTextOrientation(): number;
    /** テキストの回転角度を設定する(getLayoutMap のテスト用フィクスチャ作成に使う)。 */
    setTextOrientation(textOrientation: number): void;
  }

  /**
   * 罫線オブジェクト(公式リファレンス excelscript.rangeborder.yml 実在)。
   * 本プロジェクトでは applyFormat の borders プリセットで getStyle/setStyle
   * のみ使う(getColor/setColor は getLayoutMap での罫線有無判定には不要だが、
   * 実在確認のため型として宣言しておく)。
   */
  interface RangeBorder {
    /** 罫線の色を "#RRGGBB" 形式で取得する。 */
    getColor(): string;
    /** 罫線の色を "#RRGGBB" 形式で設定する。 */
    setColor(color: string): void;
    /** 罫線の線種を取得する。 */
    getStyle(): BorderLineStyle;
    /** 罫線の線種を設定する。 */
    setStyle(style: BorderLineStyle): void;
  }

  /**
   * 条件付き書式オブジェクト(公式リファレンス excelscript.conditionalformat.yml
   * 実在)。本プロジェクトが使うのはプリセット3種に対応する
   * getCellValue/getColorScale/getDataBar のみ。
   */
  interface ConditionalFormat {
    /** このオブジェクトが cellValue 型の場合、その詳細設定オブジェクトを返す。 */
    getCellValue(): CellValueConditionalFormat | undefined;
    /** このオブジェクトが colorScale 型の場合、その詳細設定オブジェクトを返す。 */
    getColorScale(): ColorScaleConditionalFormat | undefined;
    /** このオブジェクトが dataBar 型の場合、その詳細設定オブジェクトを返す。 */
    getDataBar(): DataBarConditionalFormat | undefined;
    /** この条件付き書式の種別を取得する。 */
    getType(): ConditionalFormatType;
  }

  /** cellValue 条件付き書式の詳細設定(公式リファレンス excelscript.cellvalueconditionalformat.yml 実在)。 */
  interface CellValueConditionalFormat {
    /** 条件を満たしたセルに適用する書式を取得する。 */
    getFormat(): ConditionalRangeFormat;
    /** 現在のルールを取得する。 */
    getRule(): ConditionalCellValueRule;
    /** ルール(演算子・比較値)を設定する。 */
    setRule(rule: ConditionalCellValueRule): void;
  }

  /**
   * colorScale 条件付き書式の詳細設定(公式リファレンス
   * excelscript.colorscaleconditionalformat.yml 実在)。本プロジェクトは
   * Excel既定のグラデーションをそのまま使う最小実装のため、メンバは
   * 呼び出さない(プリセットのフル再現はしない、という SPEC の方針どおり)。
   */
  interface ColorScaleConditionalFormat {}

  /**
   * dataBar 条件付き書式の詳細設定(公式リファレンス
   * excelscript.databarconditionalformat.yml 実在)。ColorScale と同様、
   * Excel既定のデータバーをそのまま使う最小実装のため、メンバは呼び出さない。
   */
  interface DataBarConditionalFormat {}

  /** 条件付き書式が条件成立時に適用する書式オブジェクト(公式リファレンス excelscript.conditionalrangeformat.yml)。 */
  interface ConditionalRangeFormat {
    /** 塗りつぶし書式を操作するオブジェクトを取得する。 */
    getFill(): ConditionalRangeFill;
  }

  /** 条件付き書式用の塗りつぶし(公式リファレンス excelscript.conditionalrangefill.yml)。 */
  interface ConditionalRangeFill {
    /** 塗りつぶし色を取得する。 */
    getColor(): string;
    /** 塗りつぶし色を設定する。 */
    setColor(color: string): void;
    /** 塗りつぶしをクリアする。 */
    clear(): void;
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
    /** イタリックかどうかを取得する。複数セルにまたがる場合は先頭セルの値を返す。 */
    getItalic(): boolean;
    /** イタリックを設定する。レンジ全体に一括適用される。 */
    setItalic(italic: boolean): void;
    /** フォントサイズ(ポイント)を取得する。複数セルにまたがる場合は先頭セルの値を返す。 */
    getSize(): number;
    /** フォントサイズ(ポイント)を設定する。レンジ全体に一括適用される。 */
    setSize(size: number): void;
  }

  interface RangeFill {
    /**
     * 塗りつぶし色を "#RRGGBB" 形式で取得する。複数セルにまたがるレンジに
     * 対して呼び出した場合、先頭セル(行0・列0)の値を返す。
     */
    getColor(): string;
    /** 塗りつぶし色を "#RRGGBB" 形式で設定する。レンジ全体に一括適用される。 */
    setColor(color: string): void;
    /** 塗りつぶしをクリアする(塗りなしに戻す)。 */
    clear(): void;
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
    /** このテーブルのソート操作を管理するオブジェクトを取得する。 */
    getSort(): TableSort;
    /**
     * 列名または列 ID からテーブル列オブジェクトを取得する。存在しない場合は
     * undefined(公式リファレンス excelscript.table.yml の getColumn 参照。
     * `getColumnByName`/`getColumnById` も実在するが、本プロジェクトは名前
     * 指定のみ使うためこの1メンバに絞っている)。
     */
    getColumn(key: number | string): TableColumn | undefined;
    /** このテーブルに現在適用されている全ての列フィルタを解除する。 */
    clearFilters(): void;
  }

  /**
   * テーブルのソート操作を管理するオブジェクト(公式リファレンス
   * excelscript.tablesort.yml 実在)。実際の apply() は matchCase/method も
   * 受け取るが、RangeSort と同じ理由で fields のみのオーバーロードとして
   * 宣言している。
   */
  interface TableSort {
    apply(fields: SortField[]): void;
  }

  /**
   * テーブルの列オブジェクト(公式リファレンス excelscript.tablecolumn.yml
   * 実在)。本プロジェクトが使う面(フィルタ取得)のみ宣言している。
   */
  interface TableColumn {
    /** この列に適用されているフィルタを取得する。 */
    getFilter(): Filter;
  }

  /**
   * テーブル列のフィルタを管理するオブジェクト(公式リファレンス
   * excelscript.filter.yml 実在)。本プロジェクトの filterTable が使う
   * 3メンバ(値一覧フィルタ・カスタムフィルタ・クリア)のみ宣言している。
   */
  interface Filter {
    /** 指定した値一覧のいずれかに一致する行だけを表示する「値」フィルタを適用する。 */
    applyValuesFilter(values: Array<string | FilterDatetime>): void;
    /**
     * criterion 文字列(例 ">50"、"*text*")によるカスタムフィルタを適用する。
     * criteria2/oper(2条件の and/or 結合)は本プロジェクトの filterTable は
     * 単一条件のみ生成するため実際には渡さない。
     */
    applyCustomFilter(criteria1: string, criteria2?: string, oper?: FilterOperator): void;
    /** この列のフィルタを解除する。 */
    clear(): void;
  }

  interface NamedItem {
    /** 定義名を取得する。 */
    getName(): string;
    /** 定義名の参照式("=Sheet1!$A$1:$B$2" 等)を取得する。 */
    getFormula(): string;
  }
}
