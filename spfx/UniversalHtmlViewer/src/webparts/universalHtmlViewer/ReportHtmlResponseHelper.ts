import { isGzipReportPath } from './ReportFileExtensionHelper';

const MIB = 1024 * 1024;
export const DEFAULT_MAX_INFLATED_REPORT_MIB = 256;
export const MAX_INFLATED_REPORT_MIB = 512;
const CHARSET_SAMPLE_BYTES = 1024;
const COMPRESSED_CHUNK_BYTES = 8 * 1024;
type BodyBytes = Uint8Array<ArrayBuffer>;

export interface IGzipReportProgress {
  inflatedBytes: number;
}

export interface IReportHtmlReadOptions {
  maxInflatedBytes?: number;
  signal?: AbortSignal;
  onGzipProgress?: (progress: IGzipReportProgress) => void;
}

export class GzipReportError extends Error {
  public constructor(message: string) {
    super(message);
    Object.setPrototypeOf(this, GzipReportError.prototype);
    this.name = 'GzipReportError';
  }
}

export function getInflatedReportLimitBytes(mib?: number): number {
  return (typeof mib === 'number' && Number.isFinite(mib) && mib >= 1
    ? Math.min(MAX_INFLATED_REPORT_MIB, Math.floor(mib))
    : DEFAULT_MAX_INFLATED_REPORT_MIB) * MIB;
}

export function throwIfReportAborted(signal?: AbortSignal): void {
  if (signal?.aborted) {
    throw signal.reason ?? new DOMException('Report loading was cancelled.', 'AbortError');
  }
}

export async function readReportHtml(
  response: Pick<Response, 'headers' | 'text'> & Partial<Pick<Response, 'body'>>,
  path: string,
  options: IReportHtmlReadOptions = {},
): Promise<string> {
  const { signal, onGzipProgress } = options;
  const namedGzip = isGzipReportPath(path);
  throwIfReportAborted(signal);
  if (!response.body) {
    if (namedGzip) {
      throw new GzipReportError('This browser cannot stream gzip reports. Open the report in a current browser.');
    }
    const html = await response.text();
    throwIfReportAborted(signal);
    return html;
  }

  const reader = response.body.getReader();
  const cancel = (): void => {
    reader.cancel().catch(() => { /* The response may already be closed or failed. */ });
  };
  signal?.addEventListener('abort', cancel, { once: true });

  try {
    const initialChunks = await peekGzipHeader(reader);
    throwIfReportAborted(signal);
    const first = initialChunks[0];
    const magic = first?.[0] === 0x1f &&
      (first.length > 1 ? first[1] : initialChunks[1]?.[0]) === 0x8b;
    const contentEncoding = response.headers?.get('Content-Encoding') || '';
    const decodedByFetch = namedGzip && /(?:^|,)\s*(?:x-)?gzip\s*(?:,|$)/i.test(contentEncoding);

    if (namedGzip && !magic && !decodedByFetch) {
      throw new GzipReportError('The report is not a valid gzip file.');
    }

    const stream = replayReportBody(reader, initialChunks, magic);
    if (!magic && !decodedByFetch) {
      // Response.text() decodes plain reports as UTF-8, regardless of their declared charset.
      const html = await new Response(stream).text();
      throwIfReportAborted(signal);
      return html;
    }

    onGzipProgress?.({ inflatedBytes: 0 });
    let htmlStream = stream;
    if (magic) {
      try {
        htmlStream = stream.pipeThrough(new DecompressionStream('gzip'));
      } catch {
        throw new GzipReportError('This browser cannot decompress gzip reports. Open the report in a current browser.');
      }
    }

    return await decodeInflatedHtml(
      htmlStream,
      response.headers?.get('Content-Type') || '',
      options,
    );
  } finally {
    signal?.removeEventListener('abort', cancel);
    await reader.cancel().catch(() => { /* Preserve the original error. */ });
    reader.releaseLock();
  }
}

async function peekGzipHeader(
  reader: ReadableStreamDefaultReader<BodyBytes>,
): Promise<BodyBytes[]> {
  const chunks: BodyBytes[] = [];
  let bytes = 0;
  while (bytes < 2) {
    const { done, value } = await reader.read();
    if (done) {
      break;
    }
    if (value.byteLength > 0) {
      chunks.push(value);
      bytes += value.byteLength;
    }
  }
  return chunks;
}

function replayReportBody(
  reader: ReadableStreamDefaultReader<BodyBytes>,
  initialChunks: BodyBytes[],
  decompress: boolean,
): ReadableStream<BodyBytes> {
  let remaining: BodyBytes | undefined;
  const enqueue = (controller: ReadableStreamDefaultController<BodyBytes>, chunk: BodyBytes): void => {
    // Limit the amount of inflated data that a single write can queue.
    if (decompress && chunk.byteLength > COMPRESSED_CHUNK_BYTES) {
      controller.enqueue(chunk.subarray(0, COMPRESSED_CHUNK_BYTES));
      remaining = chunk.subarray(COMPRESSED_CHUNK_BYTES);
    } else {
      controller.enqueue(chunk);
      remaining = undefined;
    }
  };
  return new ReadableStream<BodyBytes>({
    async pull(controller) {
      const pending = remaining || initialChunks.shift();
      if (pending) {
        enqueue(controller, pending);
        return;
      }
      const result = await reader.read();
      if (result.done) {
        controller.close();
      } else {
        enqueue(controller, result.value);
      }
    },
    cancel: () => reader.cancel(),
  }, { highWaterMark: 0 });
}

async function decodeInflatedHtml(
  stream: ReadableStream<BodyBytes>,
  contentType: string,
  options: IReportHtmlReadOptions,
): Promise<string> {
  const limit = options.maxInflatedBytes ?? getInflatedReportLimitBytes();
  const reader = stream.getReader();
  const sample = new Uint8Array(CHARSET_SAMPLE_BYTES);
  const textChunks: string[] = [];
  let sampleLength = 0;
  let inflatedBytes = 0;
  let decoder: TextDecoder | undefined;

  try {
    for (;;) {
      throwIfReportAborted(options.signal);
      let result: ReadableStreamReadResult<BodyBytes>;
      try {
        result = await reader.read();
      } catch {
        throwIfReportAborted(options.signal);
        throw new GzipReportError('The gzip report is corrupt, incomplete, or could not be read.');
      }
      throwIfReportAborted(options.signal);
      if (result.done) {
        break;
      }

      let chunk = result.value;
      inflatedBytes += chunk.byteLength;
      if (inflatedBytes > limit) {
        throw new GzipReportError(`The gzip report exceeds the ${limit / MIB} MiB inflated size limit.`);
      }
      options.onGzipProgress?.({ inflatedBytes });

      if (!decoder) {
        const copyLength = Math.min(sample.byteLength - sampleLength, chunk.byteLength);
        sample.set(chunk.subarray(0, copyLength), sampleLength);
        sampleLength += copyLength;
        if (sampleLength < sample.byteLength) {
          continue;
        }
        decoder = getReportDecoder(sample, contentType);
        textChunks.push(decoder.decode(sample, { stream: true }));
        chunk = chunk.subarray(copyLength);
      }
      if (chunk.byteLength > 0) {
        textChunks.push(decoder.decode(chunk, { stream: true }));
      }
    }

    if (!decoder) {
      const prefix = sample.subarray(0, sampleLength);
      return getReportDecoder(prefix, contentType).decode(prefix);
    }
    textChunks.push(decoder.decode());
    return textChunks.join('');
  } finally {
    // Cancel on limit or abort. Do not await pipe cancellation, which may wait
    // for an upstream read. The outer reader closes the network body.
    reader.cancel().catch(() => { /* Preserve the original error. */ });
    reader.releaseLock();
  }
}

function getReportDecoder(prefix: Uint8Array, contentType: string): TextDecoder {
  if (prefix[0] === 0xef && prefix[1] === 0xbb && prefix[2] === 0xbf) {
    return new TextDecoder('utf-8');
  }
  if (prefix[0] === 0xff && prefix[1] === 0xfe) {
    return new TextDecoder('utf-16le');
  }
  if (prefix[0] === 0xfe && prefix[1] === 0xff) {
    return new TextDecoder('utf-16be');
  }

  const getCharset = (value: string): string | undefined =>
    /\bcharset\s*=\s*["']?([\w-]+)/i.exec(value)?.[1];
  const head = new TextDecoder('windows-1252').decode(prefix).replace(/<!--[\s\S]*?-->/g, '');
  const meta = head.match(/<meta\b[^>]*>/gi)?.map(getCharset).find(Boolean);
  for (const charset of [getCharset(contentType), meta]) {
    if (charset) {
      try {
        return new TextDecoder(charset);
      } catch {
        // Ignore labels the browser does not recognize.
      }
    }
  }
  return new TextDecoder();
}
