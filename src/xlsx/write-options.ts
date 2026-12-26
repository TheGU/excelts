import type { ZipOptions } from 'fflate';
import { looseFlag } from '../core/loose.js';
import { defaultCellLimit } from '../core/limits.js';
import type { ByteSink } from '../platform/streams.js';

export interface JSZipGeneratorOptions {
  compression: 'STORE' | 'DEFLATE';
  compressionOptions: null | { level: number };
}

export const defaultImplicitStyleLimit = defaultCellLimit;

export function checkImplicitStyleLimit(value: number): void {
  if (!Number.isSafeInteger(value) || value < 0)
    throw new RangeError('Invalid implicit style cell limit');
}

export interface XlsxWriteOptions {
  useStyles?: boolean;
  /** Workbook-wide limit on generated cells for implicit merge formatting. */
  maxImplicitStyleCells?: number;
  useSharedStrings?: boolean;
  /** Give linked cells without a font the built-in cell style Hyperlink. */
  linkStyle?: boolean;
  zip?: Partial<JSZipGeneratorOptions>;
  /** Encrypt the file. An empty password writes a plain one. */
  password?: string;
  /** Buffered methods always use their explicit destination. */
  stream?: ByteSink;
  filename?: string;
}

/** Refuse a password where no encryption follows, or the content would leak. */
export function refusePassword(password: unknown): void {
  if (password != null && password !== '')
    throw new TypeError('This writer cannot encrypt. Use xlsx.write, writeFile or writeBuffer');
}

export function writeSettings(options: XlsxWriteOptions = {}, encrypts = false) {
  const {
    useStyles = true,
    maxImplicitStyleCells = defaultImplicitStyleLimit,
    useSharedStrings = true,
    linkStyle,
    zip = {},
    password: secret,
  } = options;
  if (!encrypts) refusePassword(secret);
  else if (secret != null && typeof secret !== 'string')
    throw new TypeError('Expected a password string');
  const password = secret || undefined;
  const links = looseFlag(linkStyle) ?? false;
  checkImplicitStyleLimit(maxImplicitStyleCells);
  if (
    typeof useStyles !== 'boolean' ||
    typeof useSharedStrings !== 'boolean' ||
    typeof links !== 'boolean'
  )
    throw new TypeError('Expected boolean XLSX write options');
  if (typeof zip !== 'object' || !zip || Array.isArray(zip))
    throw new TypeError('Invalid ZIP options');
  const { compression = 'DEFLATE', compressionOptions } = zip;
  if (compression !== 'STORE' && compression !== 'DEFLATE')
    throw new RangeError('Invalid ZIP compression');
  const level = compressionOptions == null ? 6 : compressionOptions.level;
  if (!Number.isInteger(level) || level < 0 || level > 9)
    throw new RangeError('Invalid ZIP compression level');
  return {
    password,
    useStyles,
    maxImplicitStyleCells,
    useSharedStrings,
    linkStyle: links,
    level: (compression === 'STORE' ? 0 : level) as NonNullable<ZipOptions['level']>,
  };
}
