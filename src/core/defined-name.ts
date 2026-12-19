export function checkName(name: string): void {
  if (
    typeof name !== 'string' ||
    !name.isWellFormed() ||
    name.length > 255 ||
    !/^[_\\\p{L}][_\\.\p{L}\p{N}\p{M}]*$/u.test(name) ||
    /^_xlnm\./i.test(name)
  )
    throw new RangeError('Invalid defined name');
}
