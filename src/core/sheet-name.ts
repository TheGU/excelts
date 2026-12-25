export function sheetNameOrDefault(name: string | undefined, id: number): string {
  return name === undefined ? `sheet${id}` : name;
}

// Messages and truncation follow the ExcelJS name setter. Names that Excel
// could not store or would repair stay invalid.
export function assignedSheetName(name: string): string {
  if (typeof name !== 'string') throw new RangeError('The name has to be a string.');
  if (name === '') throw new RangeError("The name can't be empty.");
  if (name === 'History')
    throw new RangeError('The name "History" is protected. Please use a different name.');
  if (/[*?:/\\[\]]/.test(name))
    throw new RangeError(
      `Worksheet name ${name} cannot include any of the following characters: * ? : \\ / [ ]`,
    );
  if (!name.isWellFormed() || /[\p{Cc}\uFFFE\uFFFF]/u.test(name))
    throw new RangeError('Worksheet name cannot include control characters or unpaired surrogates');
  checkQuotes(name);
  if (name.length <= 31) return name;
  console.warn(`Worksheet name ${name} exceeds 31 chars. This will be truncated`);
  let short = name.slice(0, 31);
  if (!short.isWellFormed()) short = short.slice(0, -1);
  checkQuotes(short);
  return short;
}

function checkQuotes(name: string): void {
  if (name.startsWith("'") || name.endsWith("'"))
    throw new RangeError(
      `The first or last character of worksheet name cannot be a single quotation mark: ${name}`,
    );
}

/** References to a sheet are never truncated. */
export function checkedSheetName(name: string): string {
  if (typeof name === 'string' && name.length > 31) throw new RangeError('Invalid worksheet name');
  return assignedSheetName(name);
}
