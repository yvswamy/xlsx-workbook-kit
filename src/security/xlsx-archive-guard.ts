import { Uint8ArrayReader, ZipReader } from '@zip.js/zip.js';
import type { Entry } from '@zip.js/zip.js';
import { InvalidWorkbookError, ResourceLimitError, UnsupportedFeatureError } from '../errors.js';
import {
  assertInputSize,
  DEFAULT_ARCHIVE_LIMITS,
  validateArchiveEntries,
  type ArchiveEntryMetadata,
  type ArchiveLimits,
} from './archive-policy.js';

/**
 * Validates XLSX ZIP metadata and resource limits without extracting archive entries.
 * Use this as a preflight before passing an upload to another XLSX parser.
 */
export async function assertSafeXlsx(input: ArrayBuffer, limits: ArchiveLimits = DEFAULT_ARCHIVE_LIMITS): Promise<void> {
  assertInputSize(input, limits);
  const reader = new ZipReader(new Uint8ArrayReader(new Uint8Array(input)), { useWebWorkers: false });
  try {
    const entries: Entry[] = [];
    for await (const entry of reader.getEntriesGenerator()) {
      if (entries.length >= limits.maxEntries) {
        throw new ResourceLimitError(`Archive has more than ${limits.maxEntries} entries.`);
      }
      entries.push(entry);
    }
    assertSafeXlsxEntries(entries, limits);
  } catch (error) {
    if (error instanceof InvalidWorkbookError || error instanceof ResourceLimitError || error instanceof UnsupportedFeatureError) throw error;
    throw new InvalidWorkbookError('The XLSX archive is malformed or could not be inspected.', { cause: error });
  } finally {
    await reader.close();
  }
}

/** Shared metadata validation for standalone preflight and the package reader. */
export function assertSafeXlsxEntries(entries: readonly Entry[], limits: ArchiveLimits): void {
  const metadata: ArchiveEntryMetadata[] = entries.map(entry => ({
    filename: entry.filename,
    compressedSize: entry.compressedSize,
    uncompressedSize: entry.uncompressedSize,
  }));
  validateArchiveEntries(metadata, limits);

  const files = new Set(entries.filter(entry => !entry.directory).map(entry => entry.filename));
  for (const requiredPart of ['[Content_Types].xml', 'xl/workbook.xml']) {
    if (!files.has(requiredPart)) throw new InvalidWorkbookError(`Required XLSX part is missing: ${requiredPart}.`);
  }
}
