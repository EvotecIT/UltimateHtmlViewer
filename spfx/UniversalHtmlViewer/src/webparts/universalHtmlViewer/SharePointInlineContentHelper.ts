import type { SPHttpClient } from '@microsoft/sp-http';
import {
  prepareInlineHtmlForBlobUrl,
  prepareInlineHtmlForSrcDoc,
} from './InlineHtmlTransformHelper';
import {
  clearExternalScriptInliningCacheForTests,
  inlineAllowedExternalScripts,
} from './ExternalScriptInliningHelper';
import {
  buildInlineHtmlCacheKey,
  InlineHtmlRenderMode,
} from './InlineHtmlCacheKeyHelper';

import { throwIfReportAborted } from './ReportHtmlResponseHelper';
import { ISharePointReportReadOptions, readSharePointReport } from './SharePointFileResponseHelper';
import { isUrlAllowed } from './UrlHelper';

interface IInlineHtmlCacheEntry {
  html: string;
  expiresAt: number;
}

export interface ILoadSharePointInlineContentOptions extends ISharePointReportReadOptions {
  cacheTtlMs?: number;
  bypassCache?: boolean;
  enforceStrictInlineCsp?: boolean;
  inlineExternalScripts?: boolean;
  inlineExternalScriptAllowedHosts?: string[];
  inlineCspScriptAllowedHosts?: string[];
  inlineCspStyleAllowedHosts?: string[];
  inlineCspImageAllowedHosts?: string[];
  rewriteInlineAnchorHrefs?: boolean;
  rewriteInlineAnchorAllowedFileExtensions?: string[];
  rewriteInlineAnchorAllowedPathPrefixes?: string[];
  rewriteInlineAnchorDeepLinkQueryParamName?: string;
  rewriteInlineAnchorPreservedHostQueryParamNames?: string[];
}

const DEFAULT_INLINE_HTML_CACHE_TTL_MS = 15000;
const INLINE_HTML_CACHE_MAX_ENTRIES = 120;
const MAX_CACHED_HTML_CHARS = 2 * 1024 * 1024;
const inlineHtmlCache = new Map<string, IInlineHtmlCacheEntry>();
const inlineHtmlInFlightRequests = new Map<string, Promise<string>>();
const latestCacheLoads = new Map<string, symbol>();

export async function loadSharePointFileContentForInline(
  spHttpClient: SPHttpClient,
  webAbsoluteUrl: string,
  sourceUrl: string,
  baseUrlForRelativeLinks: string,
  pageUrl: string,
  spHttpClientConfiguration?: unknown,
  options?: ILoadSharePointInlineContentOptions,
): Promise<string> {
  return loadSharePointFileContent(
    spHttpClient,
    webAbsoluteUrl,
    sourceUrl,
    baseUrlForRelativeLinks,
    pageUrl,
    spHttpClientConfiguration,
    options,
    'SrcDoc',
  );
}

export async function loadSharePointFileContentForBlobUrl(
  spHttpClient: SPHttpClient,
  webAbsoluteUrl: string,
  sourceUrl: string,
  baseUrlForRelativeLinks: string,
  pageUrl: string,
  spHttpClientConfiguration?: unknown,
  options?: ILoadSharePointInlineContentOptions,
): Promise<string> {
  return loadSharePointFileContent(
    spHttpClient,
    webAbsoluteUrl,
    sourceUrl,
    baseUrlForRelativeLinks,
    pageUrl,
    spHttpClientConfiguration,
    options,
    'BlobUrl',
  );
}

async function loadSharePointFileContent(
  spHttpClient: SPHttpClient,
  webAbsoluteUrl: string,
  sourceUrl: string,
  baseUrlForRelativeLinks: string,
  pageUrl: string,
  spHttpClientConfiguration?: unknown,
  options?: ILoadSharePointInlineContentOptions,
  renderMode: InlineHtmlRenderMode = 'SrcDoc',
): Promise<string> {
  throwIfReportAborted(options?.signal);
  const serverRelativePath = getServerRelativePathForSharePointFile(sourceUrl, pageUrl);

  if (!serverRelativePath) {
    throw new Error(
      'SharePoint file API mode requires a same-tenant URL or a site-relative URL.',
    );
  }

  if (options?.validationOptions && !isUrlAllowed(sourceUrl, options.validationOptions)) {
    throw new Error('The report URL is invalid or not allowed.');
  }

  const cacheKey = buildInlineHtmlCacheKey(
    webAbsoluteUrl,
    sourceUrl,
    baseUrlForRelativeLinks,
    pageUrl,
    renderMode,
    options?.enforceStrictInlineCsp === true,
    options?.inlineExternalScripts === true,
    options?.inlineExternalScriptAllowedHosts || [],
    options?.inlineCspScriptAllowedHosts || [],
    options?.inlineCspStyleAllowedHosts || [],
    options?.inlineCspImageAllowedHosts || [],
    options?.rewriteInlineAnchorHrefs === true,
    options?.rewriteInlineAnchorAllowedFileExtensions || [],
    options?.rewriteInlineAnchorAllowedPathPrefixes || [],
    options?.rewriteInlineAnchorDeepLinkQueryParamName || '',
    options?.rewriteInlineAnchorPreservedHostQueryParamNames || [],
  ) + `|${options?.maxInflatedBytes ?? ''}|${JSON.stringify(options?.validationOptions || {})}`;
  const bypassCache = options?.bypassCache === true;
  const cacheTtlMs = normalizeCacheTtlMs(options?.cacheTtlMs);
  const useResponseCache = !bypassCache && cacheTtlMs > 0;

  if (useResponseCache) {
    const cachedHtml = tryGetCachedInlineHtml(cacheKey);
    if (cachedHtml) {
      return cachedHtml;
    }
  }

  // A caller's abort signal and progress belong to that caller only.
  const shareInFlight = useResponseCache && !options?.signal && !options?.onGzipProgress;
  if (shareInFlight) {
    const inFlightRequest = inlineHtmlInFlightRequests.get(cacheKey);
    if (inFlightRequest) {
      return inFlightRequest;
    }
  }

  const cacheLoad = Symbol();
  if (useResponseCache) {
    latestCacheLoads.set(cacheKey, cacheLoad);
  }
  let isGzip = false;
  const loadRequest = loadSharePointInlineHtmlFromApi(
    spHttpClient,
    webAbsoluteUrl,
    serverRelativePath,
    baseUrlForRelativeLinks,
    pageUrl,
    spHttpClientConfiguration,
    {
      ...options,
      onGzipProgress: (progress) => {
        isGzip = true;
        options?.onGzipProgress?.(progress);
      },
    },
    renderMode,
  )
    .then((preparedHtml) => {
      if (latestCacheLoads.get(cacheKey) === cacheLoad && !isGzip && preparedHtml.length <= MAX_CACHED_HTML_CHARS) {
        setCachedInlineHtml(cacheKey, preparedHtml, cacheTtlMs);
      }
      return preparedHtml;
    })
    .finally(() => {
      if (latestCacheLoads.get(cacheKey) === cacheLoad) {
        latestCacheLoads.delete(cacheKey);
      }
      if (shareInFlight && inlineHtmlInFlightRequests.get(cacheKey) === loadRequest) {
        inlineHtmlInFlightRequests.delete(cacheKey);
      }
    });

  if (shareInFlight) {
    inlineHtmlInFlightRequests.set(cacheKey, loadRequest);
  }

  return loadRequest;
}

export function clearInlineHtmlCacheForTests(): void {
  inlineHtmlCache.clear();
  inlineHtmlInFlightRequests.clear();
  latestCacheLoads.clear();
  clearExternalScriptInliningCacheForTests();
}

async function loadSharePointInlineHtmlFromApi(
  spHttpClient: SPHttpClient,
  webAbsoluteUrl: string,
  serverRelativePath: string,
  baseUrlForRelativeLinks: string,
  pageUrl: string,
  spHttpClientConfiguration?: unknown,
  options?: ILoadSharePointInlineContentOptions,
  renderMode: InlineHtmlRenderMode = 'SrcDoc',
): Promise<string> {
  const html = await readSharePointReport(
    spHttpClient, webAbsoluteUrl, serverRelativePath, spHttpClientConfiguration, options,
  );
  if (!html || html.trim().length === 0) {
    throw new Error('SharePoint API returned empty HTML content.');
  }

  const htmlWithInlinedScripts = await inlineAllowedExternalScripts(
    html,
    baseUrlForRelativeLinks,
    pageUrl,
    {
      enabled: options?.inlineExternalScripts === true,
      signal: options?.signal,
      allowedHosts: options?.inlineExternalScriptAllowedHosts,
      cacheTtlMs: options?.cacheTtlMs,
      bypassCache: options?.bypassCache === true,
    },
  );

  throwIfReportAborted(options?.signal);
  if (renderMode === 'BlobUrl') {
    return prepareInlineHtmlForBlobUrl(htmlWithInlinedScripts, baseUrlForRelativeLinks, pageUrl, {
      rewriteInlineAnchorHrefs: options?.rewriteInlineAnchorHrefs === true,
      rewriteInlineAnchorAllowedFileExtensions:
        options?.rewriteInlineAnchorAllowedFileExtensions,
      rewriteInlineAnchorAllowedPathPrefixes:
        options?.rewriteInlineAnchorAllowedPathPrefixes,
      rewriteInlineAnchorDeepLinkQueryParamName:
        options?.rewriteInlineAnchorDeepLinkQueryParamName,
      rewriteInlineAnchorPreservedHostQueryParamNames:
        options?.rewriteInlineAnchorPreservedHostQueryParamNames,
    });
  }

  return prepareInlineHtmlForSrcDoc(htmlWithInlinedScripts, baseUrlForRelativeLinks, pageUrl, {
    enforceStrictInlineCsp: options?.enforceStrictInlineCsp === true,
    additionalScriptSrcHosts: options?.inlineCspScriptAllowedHosts,
    additionalStyleSrcHosts: options?.inlineCspStyleAllowedHosts,
    additionalImageSrcHosts: options?.inlineCspImageAllowedHosts,
    rewriteInlineAnchorHrefs: options?.rewriteInlineAnchorHrefs === true,
    rewriteInlineAnchorAllowedFileExtensions:
      options?.rewriteInlineAnchorAllowedFileExtensions,
    rewriteInlineAnchorAllowedPathPrefixes:
      options?.rewriteInlineAnchorAllowedPathPrefixes,
    rewriteInlineAnchorDeepLinkQueryParamName:
      options?.rewriteInlineAnchorDeepLinkQueryParamName,
    rewriteInlineAnchorPreservedHostQueryParamNames:
      options?.rewriteInlineAnchorPreservedHostQueryParamNames,
  });
}

export async function loadSharePointReportForDownload(
  spHttpClient: SPHttpClient,
  webAbsoluteUrl: string,
  sourceUrl: string,
  pageUrl: string,
  spHttpClientConfiguration: unknown,
  options: ILoadSharePointInlineContentOptions,
): Promise<string> {
  const path = getServerRelativePathForSharePointFile(sourceUrl, pageUrl);
  if (!path || !options.validationOptions || !isUrlAllowed(sourceUrl, options.validationOptions)) {
    throw new Error('The report URL is invalid or not allowed.');
  }
  return readSharePointReport(spHttpClient, webAbsoluteUrl, path, spHttpClientConfiguration, options);
}

function tryGetCachedInlineHtml(cacheKey: string): string | undefined {
  const cached = inlineHtmlCache.get(cacheKey);
  if (!cached) {
    return undefined;
  }

  if (cached.expiresAt <= Date.now()) {
    inlineHtmlCache.delete(cacheKey);
    return undefined;
  }

  // Keep most-recently used entries at the tail.
  inlineHtmlCache.delete(cacheKey);
  inlineHtmlCache.set(cacheKey, cached);
  return cached.html;
}

function setCachedInlineHtml(cacheKey: string, html: string, cacheTtlMs: number): void {
  if (!cacheKey || !html) {
    return;
  }

  inlineHtmlCache.delete(cacheKey);
  inlineHtmlCache.set(cacheKey, {
    html,
    expiresAt: Date.now() + cacheTtlMs,
  });
  trimInlineHtmlCache();
}

function trimInlineHtmlCache(): void {
  if (inlineHtmlCache.size <= INLINE_HTML_CACHE_MAX_ENTRIES) {
    return;
  }

  const now = Date.now();
  inlineHtmlCache.forEach((entry, key) => {
    if (entry.expiresAt <= now) {
      inlineHtmlCache.delete(key);
    }
  });

  while (inlineHtmlCache.size > INLINE_HTML_CACHE_MAX_ENTRIES) {
    const firstKey = inlineHtmlCache.keys().next().value as string | undefined;
    if (!firstKey) {
      break;
    }
    inlineHtmlCache.delete(firstKey);
  }
}

function normalizeCacheTtlMs(cacheTtlMs?: number): number {
  if (typeof cacheTtlMs !== 'number' || !Number.isFinite(cacheTtlMs)) {
    return DEFAULT_INLINE_HTML_CACHE_TTL_MS;
  }
  if (cacheTtlMs <= 0) {
    return 0;
  }

  return Math.round(cacheTtlMs);
}

function getServerRelativePathForSharePointFile(
  sourceUrl: string,
  pageUrl: string,
): string | undefined {
  const normalizedSourceUrl = (sourceUrl || '').trim();
  if (!normalizedSourceUrl) {
    return undefined;
  }
  if (normalizedSourceUrl.startsWith('//') || normalizedSourceUrl.startsWith('\\\\')) {
    return undefined;
  }

  if (normalizedSourceUrl.startsWith('/')) {
    const serverRelativePath = tryDecodeUriComponent(
      stripQueryAndHashFromPath(normalizedSourceUrl),
    );
    return isSafeServerRelativePath(serverRelativePath) ? serverRelativePath : undefined;
  }

  try {
    const targetUrl = new URL(normalizedSourceUrl);
    const currentUrl = new URL(pageUrl);
    const normalizedProtocol = (targetUrl.protocol || '').toLowerCase();
    if (normalizedProtocol !== 'https:' && normalizedProtocol !== 'http:') {
      return undefined;
    }
    if (targetUrl.host.toLowerCase() !== currentUrl.host.toLowerCase()) {
      return undefined;
    }

    const decodedPath = decodeURIComponent(targetUrl.pathname);
    return isSafeServerRelativePath(decodedPath) ? decodedPath : undefined;
  } catch {
    return undefined;
  }
}

function isSafeServerRelativePath(pathname: string): boolean {
  const normalizedPath = normalizePathForTraversalCheck(pathname);
  if (!normalizedPath || !normalizedPath.startsWith('/')) {
    return false;
  }

  return !hasDotSegmentsForTraversalCheck(normalizedPath);
}

function normalizePathForTraversalCheck(pathname: string): string {
  let normalizedPath = (pathname || '').trim();
  if (!normalizedPath) {
    return '';
  }

  normalizedPath = normalizedPath.replace(/\\/g, '/');
  if (!normalizedPath.startsWith('/')) {
    normalizedPath = `/${normalizedPath}`;
  }

  while (normalizedPath.includes('//')) {
    normalizedPath = normalizedPath.replace(/\/{2,}/g, '/');
  }

  return normalizedPath.toLowerCase();
}

function hasDotSegmentsForTraversalCheck(pathname: string): boolean {
  const segments = pathname
    .replace(/\\/g, '/')
    .split('/')
    .filter((segment) => segment.length > 0);

  return segments.some((segment) => {
    const decodedSegment = decodePathSegment(segment);
    const decodedSubSegments = decodedSegment
      .replace(/\\/g, '/')
      .split('/')
      .filter((subSegment) => subSegment.length > 0);

    return decodedSubSegments.some(
      (subSegment) => subSegment === '.' || subSegment === '..',
    );
  });
}

function decodePathSegment(segment: string): string {
  let decoded = segment;
  for (let iteration = 0; iteration < 3; iteration += 1) {
    try {
      const nextDecoded = decodeURIComponent(decoded);
      if (nextDecoded === decoded) {
        return decoded;
      }
      decoded = nextDecoded;
    } catch {
      return decoded;
    }
  }

  return decoded;
}

function tryDecodeUriComponent(value: string): string {
  try {
    return decodeURIComponent(value);
  } catch {
    return value;
  }
}

function stripQueryAndHashFromPath(value: string): string {
  const hashIndex = value.indexOf('#');
  const queryIndex = value.indexOf('?');

  if (hashIndex === -1 && queryIndex === -1) {
    return value;
  }

  const cutIndex =
    hashIndex === -1
      ? queryIndex
      : queryIndex === -1
        ? hashIndex
        : Math.min(hashIndex, queryIndex);

  return value.substring(0, cutIndex);
}
