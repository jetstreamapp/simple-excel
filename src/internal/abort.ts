import { XlsxError } from '../errors';

/** Ends a read with `XlsxError('ABORTED')` once the caller's signal has fired; checked between chunks. */
export function throwIfAborted(signal: AbortSignal | undefined): void {
  if (signal?.aborted === true) {
    throw new XlsxError('ABORTED', 'Reading this spreadsheet was cancelled.');
  }
}
