import type { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';
import { isPlainHtmlReportPath } from './ReportFileExtensionHelper';
import { IReportHtmlReadOptions, readReportHtml, throwIfReportAborted } from './ReportHtmlResponseHelper';
import { buildSharePointFileByPathApiUrl } from './SharePointResourcePathHelper';
import { isUrlAllowed, UrlValidationOptions } from './UrlHelper';

// SPFx strips its runtime body getter from the public declaration because it is alpha.
type StreamingSharePointResponse = SPHttpClientResponse & Partial<Pick<Response, 'body'>>;

export interface ISharePointReportReadOptions extends IReportHtmlReadOptions {
  validationOptions?: UrlValidationOptions;
  maxRetryAttempts?: number;
  retryBaseDelayMs?: number;
  retryMaxDelayMs?: number;
}

export class SharePointReportFileError extends Error {
  public constructor(
    public readonly status: number,
    statusText: string,
    public readonly alternateFileUrl?: string,
  ) {
    super(`SharePoint API returned ${status} ${statusText || ''}`.trim());
    Object.setPrototypeOf(this, SharePointReportFileError.prototype);
    this.name = 'SharePointReportFileError';
  }
}

const DEFAULT_MAX_RETRY_ATTEMPTS = 3;
const DEFAULT_RETRY_BASE_DELAY_MS = 750;
const DEFAULT_RETRY_MAX_DELAY_MS = 8000;

export async function readSharePointReport(
  spHttpClient: SPHttpClient,
  webAbsoluteUrl: string,
  path: string,
  configuration: unknown,
  options?: ISharePointReportReadOptions,
): Promise<string> {
  const get = (filePath: string): Promise<StreamingSharePointResponse> => getInlineHtmlResponseWithRetry(
    spHttpClient,
    buildSharePointFileByPathApiUrl(webAbsoluteUrl, filePath, '/$value'),
    configuration,
    options,
  );

  let filePath = path;
  let alternateFileUrl: string | undefined;
  let response = await get(filePath);
  if (response.status === 404 && isPlainHtmlReportPath(path) && options?.validationOptions) {
    const sibling = `${path}.gz`;
    const encodedSibling = sibling.split('/').map(encodeURIComponent).join('/');
    if (isUrlAllowed(encodedSibling, options.validationOptions)) {
      await response.body?.cancel().catch(() => { /* The response may already be closed. */ });
      response = await get(sibling);
      filePath = sibling;
      alternateFileUrl = encodedSibling;
    }
  }

  if (!response.ok) {
    throw new SharePointReportFileError(response.status, response.statusText, alternateFileUrl);
  }
  return readReportHtml(response, filePath, options);
}

async function getInlineHtmlResponseWithRetry(
  spHttpClient: SPHttpClient,
  apiUrl: string,
  spHttpClientConfiguration?: unknown,
  options?: ISharePointReportReadOptions,
): Promise<StreamingSharePointResponse> {
  const maxRetryAttempts = normalizeMaxRetryAttempts(options?.maxRetryAttempts);
  const retryBaseDelayMs = normalizeRetryDelayMs(
    options?.retryBaseDelayMs,
    DEFAULT_RETRY_BASE_DELAY_MS,
  );
  const retryMaxDelayMs = normalizeRetryDelayMs(
    options?.retryMaxDelayMs,
    DEFAULT_RETRY_MAX_DELAY_MS,
  );
  let response: StreamingSharePointResponse | undefined;

  for (let attempt = 1; attempt <= maxRetryAttempts; attempt += 1) {
    throwIfReportAborted(options?.signal);
    try {
      response = await spHttpClient.get(apiUrl, spHttpClientConfiguration as never, {
        ...(options?.signal ? { signal: options.signal } : {}),
        headers: {
          Accept: 'text/html,*/*',
          'Cache-Control': 'no-cache',
          Pragma: 'no-cache',
        },
      });
    } catch (error) {
      const isFinalAttempt = attempt >= maxRetryAttempts;
      if (isFinalAttempt || isAbortRequestError(error)) {
        throw error;
      }
      const computedBackoffMs = getRetryBackoffDelayMs(
        attempt,
        retryBaseDelayMs,
        retryMaxDelayMs,
      );
      await sleep(computedBackoffMs, options?.signal);
      continue;
    }

    if (response.ok) {
      return response;
    }

    const isFinalAttempt = attempt >= maxRetryAttempts;
    if (isFinalAttempt || !isRetryableStatusCode(response.status)) {
      return response;
    }

    const retryAfterMs = tryGetRetryAfterDelayMs(response);
    const boundedRetryAfterMs = clampRetryAfterDelayMs(retryAfterMs, retryMaxDelayMs);
    const computedBackoffMs = getRetryBackoffDelayMs(
      attempt,
      retryBaseDelayMs,
      retryMaxDelayMs,
    );
    const delayMs = boundedRetryAfterMs !== undefined ? boundedRetryAfterMs : computedBackoffMs;
    await response.body?.cancel().catch(() => { /* The response may already be closed. */ });
    await sleep(delayMs, options?.signal);
  }

  if (!response) {
    throw new Error('SharePoint API call did not produce a response.');
  }

  return response;
}

function normalizeMaxRetryAttempts(value?: number): number {
  if (typeof value !== 'number' || !Number.isFinite(value)) {
    return DEFAULT_MAX_RETRY_ATTEMPTS;
  }

  const rounded = Math.floor(value);
  if (rounded <= 1) {
    return 1;
  }

  if (rounded > 5) {
    return 5;
  }

  return rounded;
}

function normalizeRetryDelayMs(value: number | undefined, fallback: number): number {
  if (typeof value !== 'number' || !Number.isFinite(value)) {
    return fallback;
  }

  if (value <= 0) {
    return 0;
  }

  return Math.round(value);
}

function isRetryableStatusCode(statusCode: number): boolean {
  return statusCode === 429 || statusCode === 502 || statusCode === 503 || statusCode === 504;
}

function tryGetRetryAfterDelayMs(response: SPHttpClientResponse): number | undefined {
  const headers = response.headers;
  const retryAfterRaw = headers?.get?.('Retry-After');
  if (!retryAfterRaw) {
    return undefined;
  }

  const retryAfter = retryAfterRaw.trim();
  if (!retryAfter) {
    return undefined;
  }

  const retryAfterSeconds = Number(retryAfter);
  if (Number.isFinite(retryAfterSeconds) && retryAfterSeconds >= 0) {
    return Math.round(retryAfterSeconds * 1000);
  }

  const retryDateMs = Date.parse(retryAfter);
  if (!Number.isFinite(retryDateMs)) {
    return undefined;
  }

  const deltaMs = retryDateMs - Date.now();
  if (deltaMs <= 0) {
    return 0;
  }

  return Math.round(deltaMs);
}

function getRetryBackoffDelayMs(
  attempt: number,
  retryBaseDelayMs: number,
  retryMaxDelayMs: number,
): number {
  if (retryBaseDelayMs <= 0) {
    return 0;
  }

  const exponent = Math.max(0, attempt - 1);
  const computedDelay = retryBaseDelayMs * Math.pow(2, exponent);
  if (retryMaxDelayMs <= 0) {
    return Math.round(computedDelay);
  }

  return Math.round(Math.min(computedDelay, retryMaxDelayMs));
}

function clampRetryAfterDelayMs(delayMs: number | undefined, retryMaxDelayMs: number): number | undefined {
  if (delayMs === undefined) {
    return undefined;
  }

  if (delayMs <= 0) {
    return 0;
  }

  if (retryMaxDelayMs <= 0) {
    return 0;
  }

  return Math.round(Math.min(delayMs, retryMaxDelayMs));
}

function isAbortRequestError(error: unknown): boolean {
  const source = error as
    | {
        name?: unknown;
        code?: unknown;
      }
    | undefined;
  const name = typeof source?.name === 'string' ? source.name.toLowerCase() : '';
  if (name === 'aborterror') {
    return true;
  }

  const code = typeof source?.code === 'string' ? source.code.toUpperCase() : '';
  return code === 'ABORT_ERR';
}

function sleep(delayMs: number, signal?: AbortSignal): Promise<void> {
  throwIfReportAborted(signal);
  if (delayMs <= 0) {
    return Promise.resolve();
  }

  return new Promise((resolve, reject) => {
    const timer = setTimeout(onDelay, delayMs);
    const abort = (): void => {
      clearTimeout(timer);
      try {
        throwIfReportAborted(signal);
      } catch (error) {
        reject(error);
      }
    };
    signal?.addEventListener('abort', abort, { once: true });

    function onDelay(): void {
      signal?.removeEventListener('abort', abort);
      resolve();
    }
  });
}
