export function sheetNameOrDefault(name: string | undefined, id: number): string {
  return name === undefined ? `sheet${id}` : name;
}

export function checkedSheetName(name: string): string {
  if (
    typeof name !== 'string' ||
    !name.isWellFormed() ||
    name.length < 1 ||
    name.length > 31 ||
    /[*?:/\\[\]\p{Cc}\uFFFE\uFFFF]/u.test(name) ||
    name.startsWith("'") ||
    name.endsWith("'") ||
    name.toLowerCase() === 'history'
  ) {
    throw new RangeError('Invalid worksheet name');
  }
  return name;
}
