import type * as Condition from './core/conditional-formatting.js';
import type * as Visual from './core/visual-rules.js';
import type * as StyleRecord from './core/style.js';
import type { Editable } from './core/field-editor.js';
import type { WrittenBytes } from './workbook.js';

export * as config from './config.js';
export { ModelContainer } from './model-container.js';
/** Written bytes, or an ArrayBuffer. Either fits BlobPart, as in ExcelJS. */
export type Buffer = WrittenBytes | ArrayBuffer;
export * as stream from './stream/index.js';
export { Workbook } from './workbook.js';
export type { Column, ColumnDefinition } from './core/column.js';
export type { ColumnGroup } from './core/column-groups.js';
export type { Worksheet, WorksheetState, RowIterationOptions } from './core/worksheet.js';
export type { Row, RowValues } from './core/row.js';
export type { RowSortKey, RowSortOptions } from './core/row-sort.js';
export type {
  PivotTable,
  NewPivotTable,
  LoadedPivotTable,
  PivotTableOptions,
  PivotValue,
  PivotValueOptions,
  PivotFunction,
  PivotLayout,
  PivotSource,
} from './core/pivot-table.js';
export type { Cell, CellValue } from './core/cell.js';

export * from './core/enums.js';
export { PaperSize } from './core/page-setup.js';
export type { PageSetup, Margins, RowBreak } from './core/page-setup.js';
export type { IgnoredError } from './core/ignored-errors.js';

export type { CellStyle, BorderStyle, FillPatterns } from './core/style.js';
export type { EditableFont as Font, EditableStyle as Style } from './core/field-editor.js';
export type Color = Editable<StyleRecord.Color>;
export type Alignment = Editable<StyleRecord.Alignment>;
export type Protection = Editable<StyleRecord.Protection>;
export type Border = Editable<StyleRecord.Border>;
export type BorderDiagonal = Editable<StyleRecord.BorderDiagonal>;
export type Borders = Editable<StyleRecord.Borders>;
export type GradientStop = Editable<StyleRecord.GradientStop>;
export type FillPattern = Editable<StyleRecord.FillPattern>;
export type FillGradientAngle = Editable<StyleRecord.FillGradientAngle>;
export type FillGradientPath = Editable<StyleRecord.FillGradientPath>;
export type Fill = Editable<StyleRecord.Fill>;

export type { AddedChart, Chart, ChartModel, ChartPosition, LoadedChart } from './core/chart.js';
export type { AddedShape, Shape, ShapeModel, ShapePosition, LoadedShape } from './core/shape.js';
export type {
  ShapeAlign,
  ShapeColor,
  ShapeLine,
  ShapeOptions,
  ShapeType,
  LoadedShapeOptions,
} from './core/shape-options.js';
export type {
  ChartAxis,
  ChartColor,
  ChartDataLabels,
  ChartOptions,
  ChartSeries,
  ChartText,
  ChartType,
  LoadedChartOptions,
  LoadedChartSeries,
} from './core/chart-options.js';

export type { Location } from './core/range.js';
export type { Range } from './core/dimensions.js';
export type {
  FrozenView,
  WorksheetView,
  WorksheetViewCommon,
  WorksheetViewFrozen,
  WorksheetViewNormal,
  WorksheetViewSplit,
} from './core/views.js';
export type {
  CellFormulaValue,
  CellSharedFormulaValue,
  CellHyperlinkValue,
  Scalar,
  CellErrorValue,
  CellImage,
  CellImageValue,
  CellJsonValue,
  EditableRichText as RichText,
  EditableRichTextValue as CellRichTextValue,
  FormulaResult,
} from './core/value.js';
export type { WorkbookPart, PartSheet, PartName } from './xlsx/reader/parts.js';
export type { XlsxReconcileModel } from './xlsx/reader/reconcile-model.js';
export type { XlsxPartSink } from './xlsx/part-writers.js';
export type { Xlsx, WrittenBytes, WorkbookProperties, AddWorksheetOptions } from './workbook.js';
export {
  XlsxReadError,
  type XlsxErrorCode,
  type XlsxReadLimits,
  type XlsxReadOptions,
} from './xlsx/reader/budget.js';
export type { ByteSink } from './platform/streams.js';
export type { WorkbookView, CalculationProperties } from './xlsx/workbook-views.js';
export type { WorksheetProperties } from './core/properties.js';
export type { HeaderFooter } from './core/header-footer.js';
export type { HeaderFooterPicture, HeaderPictureSet, HeaderSide } from './core/header-pictures.js';
export type { AutoFilter } from './core/filter.js';
export type {
  DataValidation,
  DataValidationInput,
  DataValidationOperator,
  DataValidations,
} from './core/validation.js';
export type {
  DefinedNames,
  DefinedNamesModel,
  DefinedNamesRanges,
  DefinedNameConstant,
  DefinedNameFormula,
  LocalDefinedName,
  NamedAddress,
} from './core/defined-names.js';
export type {
  Csv,
  HeaderArray,
  HeaderTransformFunction,
  QuoteColumnMap,
  QuoteColumns,
  RowArray,
  RowHashArray,
  RowMap,
  Rows,
  RowTransformCallback,
  RowTransformFunction,
  CsvReadOptions,
  CsvWriteOptions,
  FastCsvFormatterOptionsArgs,
  FastCsvParserOptionsArgs,
} from './csv/types.js';

export type { Address } from './core/address.js';

export type {
  CellIsOperators,
  ContainsTextOperators,
  TimePeriodTypes,
} from './core/conditional-formatting.js';
export type { CfvoTypes, IconSetTypes } from './core/visual-rules.js';
export type ConditionalFormattingBaseRule = Editable<Condition.ConditionalFormattingBaseRule>;
export type ExpressionRuleType = Editable<Condition.ExpressionRuleType>;
export type CellIsRuleType = Editable<Condition.CellIsRuleType>;
export type Top10RuleType = Editable<Condition.Top10RuleType>;
export type AboveAverageRuleType = Editable<Condition.AboveAverageRuleType>;
export type DuplicateValuesRuleType = Editable<Condition.DuplicateValuesRuleType>;
export type ContainsTextRuleType = Editable<Condition.ContainsTextRuleType>;
export type TimePeriodRuleType = Editable<Condition.TimePeriodRuleType>;
export type ConditionalFormattingRule = Editable<Condition.ConditionalFormattingRule>;
export type ConditionalFormattingOptions = Editable<Condition.ConditionalFormattingOptions>;
export type ColorScaleRuleType = Editable<Visual.ColorScaleRuleType>;
export type IconSetRuleType = Editable<Visual.IconSetRuleType>;
export type DataBarRuleType = Editable<Visual.DataBarRuleType>;
export type Cvfo = Editable<Visual.Cvfo>;

export type {
  WorksheetProtection,
  SheetProtection,
  WorkbookProtection,
  WorkbookProtectionOptions,
} from './core/protection.js';

export type {
  Table,
  TableProperties,
  TableModel,
  TableColumn,
  TableColumnProperties,
  TableStyleProperties,
} from './core/table.js';

export type {
  Comment,
  CommentMargins,
  CommentProtection,
  CommentEditAs,
  CellNote,
} from './core/note.js';

export { Anchor, type IAnchor, type AnchorWorksheet } from './core/anchor.js';
export type {
  Image,
  Media,
  WorkbookImage,
  ImageRange,
  ImagePosition,
  ImageHyperlinkValue,
  ImagePlacement,
  ImagePlacementModel,
} from './core/image.js';

export type { JSZipGeneratorOptions, XlsxWriteOptions } from './xlsx/write-options.js';

export type { CellMatrix, MatrixAddress } from './core/cell-matrix.js';

export type { RowModelInput } from './core/row.js';
export type { CellModel, CellModelInput, RowModel } from './core/cell-model.js';

export type {
  WorksheetModel,
  WorksheetModelInput,
  WorksheetModelAssignment,
} from './core/worksheet-model.js';
export type { WorkbookModel, WorkbookModelInput } from './workbook-model.js';
export type { NamedCellStyle } from './xlsx/cell-styles.js';
