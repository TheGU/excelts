export enum ValueType {
  Null = 0,
  Merge = 1,
  Number = 2,
  String = 3,
  Date = 4,
  Hyperlink = 5,
  Formula = 6,
  SharedString = 7,
  RichText = 8,
  Boolean = 9,
  Error = 10,
}
export enum FormulaType {
  None = 0,
  Master = 1,
  Shared = 2,
}
export enum ErrorValue {
  NotApplicable = '#N/A',
  Ref = '#REF!',
  Name = '#NAME?',
  DivZero = '#DIV/0!',
  Null = '#NULL!',
  Value = '#VALUE!',
  Num = '#NUM!',
}
export enum DocumentType {
  Xlsx = 1,
}
export enum ReadingOrder {
  LeftToRight = 1,
  RightToLeft = 2,
}
export enum RelationshipType {
  None = 0,
  OfficeDocument = 1,
  Worksheet = 2,
  CalcChain = 3,
  SharedStrings = 4,
  Styles = 5,
  Theme = 6,
  Hyperlink = 7,
}

// ExcelJS enums are plain name to value maps, so Object.keys(ValueType)[type]
// names a type. Drop the reverse entries TypeScript adds to numeric enums.
for (const table of [ValueType, FormulaType, DocumentType, ReadingOrder, RelationshipType])
  for (const key of Object.keys(table)) if (/^\d/.test(key)) Reflect.deleteProperty(table, key);
