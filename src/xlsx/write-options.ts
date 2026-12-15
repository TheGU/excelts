import type { ZipOptions } from 'fflate';
import type { ByteSink } from '../platform/streams.js';

export interface JSZipGeneratorOptions {
  compression: 'STORE' | 'DEFLATE';
  compressionOptions: null | { level: number };
}

export interface XlsxWriteOptions {
  useStyles?: boolean;
  useSharedStrings?: boolean;
  zip?: Partial<JSZipGeneratorOptions>;
  /** Buffered methods always use their explicit destination. */
  stream?: ByteSink;
  filename?: string;
}

export function writeSettings({
  useStyles = true,
  useSharedStrings = true,
  zip = {},
}: XlsxWriteOptions = {}) {
  if (typeof useStyles !== 'boolean' || typeof useSharedStrings !== 'boolean')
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
    useStyles,
    useSharedStrings,
    level: (compression === 'STORE' ? 0 : level) as NonNullable<ZipOptions['level']>,
  };
}
