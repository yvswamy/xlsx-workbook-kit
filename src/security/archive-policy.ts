import { InvalidWorkbookError, ResourceLimitError } from '../errors.js';

export interface ArchiveEntryMetadata {
  filename: string;
  compressedSize: number;
  uncompressedSize: number;
}

export interface ArchiveLimits {
  maxInputBytes: number;
  maxEntries: number;
  maxEntryUncompressedBytes: number;
  maxTotalUncompressedBytes: number;
  maxCompressionRatio: number;
  maxWorksheets: number;
  maxRows: number;
  maxCells: number;
  maxSharedStringBytes: number;
}

export const DEFAULT_ARCHIVE_LIMITS: Readonly<ArchiveLimits> = Object.freeze({
  maxInputBytes: 50 * 1024 * 1024,
  maxEntries: 1_000,
  maxEntryUncompressedBytes: 25 * 1024 * 1024,
  maxTotalUncompressedBytes: 200 * 1024 * 1024,
  maxCompressionRatio: 200,
  maxWorksheets: 100,
  maxRows: 100_000,
  maxCells: 500_000,
  maxSharedStringBytes: 50 * 1024 * 1024,
});

export function validateArchiveEntries(
  entries: readonly ArchiveEntryMetadata[],
  limits: ArchiveLimits = DEFAULT_ARCHIVE_LIMITS
): void {
  if (entries.length > limits.maxEntries) {
    throw new ResourceLimitError(`Archive has ${entries.length} entries; limit is ${limits.maxEntries}.`);
  }

  const seen = new Set<string>();
  let totalUncompressedBytes = 0;

  for (const entry of entries) {
    validateArchiveEntryName(entry.filename);
    const normalized = entry.filename.toLocaleLowerCase();
    if (seen.has(normalized)) throw new InvalidWorkbookError(`Archive contains a duplicate entry: ${entry.filename}.`);
    seen.add(normalized);

    if (!Number.isSafeInteger(entry.compressedSize) || entry.compressedSize < 0) {
      throw new InvalidWorkbookError(`Archive entry has an invalid compressed size: ${entry.filename}.`);
    }
    if (!Number.isSafeInteger(entry.uncompressedSize) || entry.uncompressedSize < 0) {
      throw new InvalidWorkbookError(`Archive entry has an invalid uncompressed size: ${entry.filename}.`);
    }
    if (entry.uncompressedSize > limits.maxEntryUncompressedBytes) {
      throw new ResourceLimitError(`Archive entry exceeds the size limit: ${entry.filename}.`);
    }

    const ratio = entry.compressedSize === 0 ? (entry.uncompressedSize === 0 ? 1 : Infinity) : entry.uncompressedSize / entry.compressedSize;
    if (ratio > limits.maxCompressionRatio) {
      throw new ResourceLimitError(`Archive entry exceeds the compression-ratio limit: ${entry.filename}.`);
    }

    totalUncompressedBytes += entry.uncompressedSize;
    if (!Number.isSafeInteger(totalUncompressedBytes) || totalUncompressedBytes > limits.maxTotalUncompressedBytes) {
      throw new ResourceLimitError('Archive exceeds the total uncompressed-size limit.');
    }
  }
}

export function validateArchiveEntryName(filename: string): void {
  if (filename.length === 0 || filename.includes('\\') || filename.startsWith('/') || /^[A-Za-z]:/.test(filename)) {
    throw new InvalidWorkbookError(`Archive entry has an unsafe path: ${filename}.`);
  }
  const segments = filename.split('/');
  if (segments.some(segment => segment === '..' || segment === '.')) {
    throw new InvalidWorkbookError(`Archive entry has an unsafe path: ${filename}.`);
  }
}

export function assertInputSize(input: ArrayBuffer, limits: ArchiveLimits = DEFAULT_ARCHIVE_LIMITS): void {
  if (input.byteLength > limits.maxInputBytes) {
    throw new ResourceLimitError(`Workbook input exceeds ${limits.maxInputBytes} bytes.`);
  }
}
