/** @internal Excel's spelling rule, shared by defined names and table names. */
export const namePattern = /^[_\\\p{L}][_\\.\p{L}\p{N}\p{M}]*$/u;
export function checkName(name: string): void {
  if (
    typeof name !== 'string' ||
    !name.isWellFormed() ||
    name.length > 255 ||
    !namePattern.test(name) ||
    /^_xlnm\./i.test(name)
  )
    throw new RangeError('Invalid defined name');
}
