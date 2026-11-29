/** @jest-environment node */

import type { SPHttpClient } from '@microsoft/sp-http';
import { gzipSync } from 'zlib';
import { clearInlineHtmlCacheForTests, loadSharePointFileContentForInline, loadSharePointReportForDownload } from '../SharePointInlineContentHelper';
import { getGzipReportDownloadName } from '../ReportFileExtensionHelper';
import { isUrlAllowed, UrlValidationOptions } from '../UrlHelper';

const web = 'https://contoso.sharepoint.com/sites/Reports';
const page = `${web}/SitePages/Viewer.aspx`;
const path = '/sites/Reports/SiteAssets/folder/Report #1.html';
const encodedPath = path.replace(' #', '%20%23');
const html = '<!doctype html><html><head><title>Demo</title></head><body><h1>Report</h1></body></html>';
const validationOptions: UrlValidationOptions = {
  currentPageUrl: page,
  securityMode: 'StrictTenant',
  allowedPathPrefixes: ['/sites/Reports/SiteAssets'],
  allowedFileExtensions: ['.html'],
};

function gzipResponse(): Response {
  return new Response(new Uint8Array(gzipSync(html)), {
    headers: { 'Content-Type': 'application/gzip', 'Content-Disposition': 'attachment' },
  });
}

function clientReturning(...responses: Response[]): { client: SPHttpClient; get: jest.Mock } {
  const get = jest.fn();
  responses.forEach((response) => get.mockResolvedValueOnce(response));
  return { client: { get } as unknown as SPHttpClient, get };
}

describe('SharePoint gzip reports', () => {
  it('keeps the newer cached report when an independent older load finishes last', async () => {
    clearInlineHtmlCacheForTests();
    let finishOlder: (value: Response) => void;
    const olderResponse = new Promise<Response>((resolve) => { finishOlder = resolve; });
    const response = (title: string): Response => new Response(`<html><head><title>${title}</title></head></html>`);
    const get = jest.fn().mockReturnValueOnce(olderResponse).mockResolvedValueOnce(response('Newer'));
    const load = (signal?: AbortSignal): Promise<string> => loadSharePointFileContentForInline(
      { get } as unknown as SPHttpClient, web, encodedPath, encodedPath, page, undefined, { signal },
    );

    const older = load(new AbortController().signal);
    await expect(load(new AbortController().signal)).resolves.toContain('<title>Newer</title>');
    finishOlder(response('Older'));
    await expect(older).resolves.toContain('<title>Older</title>');
    await expect(load()).resolves.toContain('<title>Newer</title>');
    expect(get).toHaveBeenCalledTimes(2);
  });

  it('renders an authorized gzip sibling after a 404 and downloads the expanded original separately', async () => {
    const { client, get } = clientReturning(new Response(null, { status: 404 }), gzipResponse(), gzipResponse());
    const result = await loadSharePointFileContentForInline(client, web, encodedPath, encodedPath, page, undefined, {
      validationOptions,
      enforceStrictInlineCsp: true,
    });

    expect(new URL(get.mock.calls[0][0]).searchParams.get('@p1')).toBe(`'${path}'`);
    expect(new URL(get.mock.calls[1][0]).searchParams.get('@p1')).toBe(`'${path}.gz'`);
    expect(result).toContain('<base href="' + web + '/SiteAssets/folder/Report%20%231.html">');
    expect(result).toContain('data-uhv-inline-csp="1"');
    expect(result).toContain('<h1>Report</h1>');
    await expect(loadSharePointReportForDownload(client, web, encodedPath + '.gz', page, undefined, {
      validationOptions,
    })).resolves.toBe(html);
  });

  it('identifies the compressed file when a missing plain report has a denied gzip sibling', async () => {
    const { client } = clientReturning(new Response(null, { status: 404 }), new Response(null, { status: 403 }));
    await expect(loadSharePointFileContentForInline(client, web, encodedPath, encodedPath, page, undefined, {
      validationOptions,
    })).rejects.toMatchObject({ status: 403, alternateFileUrl: encodedPath + '.gz' });
  });

  it('uses the HTML filename when the SharePoint path contains a literal percent sign', () => {
    expect(getGzipReportDownloadName('/sites/Reports/SiteAssets/50%FF Complete.html.gz', page))
      .toBe('50%FF Complete.html');
  });

  it('does not try a compressed sibling when SharePoint denies access', async () => {
    const { client, get } = clientReturning(new Response(null, { status: 403 }));
    await expect(loadSharePointFileContentForInline(client, web, encodedPath, encodedPath, page, undefined, {
      validationOptions,
    })).rejects.toThrow('403');
    expect(get).toHaveBeenCalledTimes(1);
  });

  it('does not fetch a blocked gzip path for a download', async () => {
    const { client, get } = clientReturning(gzipResponse());
    const disallowedPath = '/sites/Reports/Private/Report.html.gz';
    await expect(loadSharePointReportForDownload(client, web, disallowedPath, page, undefined, {
      validationOptions,
    })).rejects.toThrow('not allowed');
    expect(get).not.toHaveBeenCalled();
  });

  it('accepts gzip only for allowed report extensions and paths', () => {
    expect(isUrlAllowed(encodedPath + '.gz?v=1#section', validationOptions)).toBe(true);
    expect(isUrlAllowed(encodedPath.replace('.html', '.htm.gz'), validationOptions)).toBe(false);
    expect(isUrlAllowed('/sites/Reports/Private/Report.html.gz', validationOptions)).toBe(false);
  });
});
