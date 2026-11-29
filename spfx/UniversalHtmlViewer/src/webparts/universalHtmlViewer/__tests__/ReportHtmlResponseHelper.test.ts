/** @jest-environment node */

import { gzipSync } from 'zlib';
import { getInflatedReportLimitBytes, readReportHtml } from '../ReportHtmlResponseHelper';

const report = '<!doctype html><title>Résumé</title><table><tr><td>Größe</td></tr></table>';

function gzip(body: string | Buffer): Uint8Array<ArrayBuffer> {
  return new Uint8Array(gzipSync(body));
}

describe('reading report HTML', () => {
  it('detects gzip under a plain name when the magic bytes arrive in separate chunks', async () => {
    const bytes = gzip(report);
    const response = new Response(new ReadableStream<Uint8Array<ArrayBuffer>>({
      start(controller) {
        controller.enqueue(bytes.subarray(0, 1));
        controller.enqueue(bytes.subarray(1));
        controller.close();
      },
    }), { headers: { 'Content-Type': 'application/octet-stream' } });

    const progress: number[] = [];
    await expect(readReportHtml(response, '/report.html', {
      onGzipProgress: ({ inflatedBytes }) => progress.push(inflatedBytes),
    })).resolves.toBe(report);
    expect(progress[0]).toBe(0);
    expect(progress[progress.length - 1]).toBe(Buffer.byteLength(report));
  });

  it('keeps plain fetch text decoding and leaves the gzip limit out of plain reads', async () => {
    const response = new Response(report, {
      headers: { 'Content-Type': 'text/html; charset=windows-1252' },
    });
    await expect(readReportHtml(response, '/report.html', { maxInflatedBytes: 1 })).resolves.toBe(report);
  });

  it('treats Fetch-decoded HTTP gzip as a single gzip decode and still enforces the limit', async () => {
    const response = new Response(report, { headers: { 'Content-Encoding': 'gzip' } });
    await expect(readReportHtml(response.clone(), '/report.htm.gz')).resolves.toBe(report);
    await expect(readReportHtml(response, '/report.htm.gz', { maxInflatedBytes: 1 })).rejects.toThrow('inflated size limit');
  });

  it('decodes a legacy charset declared in the HTML when the file API serves binary data', async () => {
    const markup = '<meta charset="windows-1252"><p>Résumé</p>';
    const legacyBytes = Buffer.from(markup, 'latin1');
    await expect(readReportHtml(new Response(gzip(legacyBytes)), '/report.html.gz')).resolves.toBe(markup);
  });

  it('ignores charset text in unrelated meta attributes', async () => {
    const markup = '<meta name="description" content="Example: charset=windows-1252">' +
      '<meta charset="utf-8"><p>café</p>';
    await expect(readReportHtml(new Response(gzip(markup)), '/report.html.gz')).resolves.toBe(markup);
  });

  it('recognizes a legacy content-type declaration with the pragma after content', async () => {
    const markup = '<meta content="text/html; charset=windows-1252" http-equiv="Content-Type"><p>Résumé</p>';
    await expect(readReportHtml(new Response(gzip(Buffer.from(markup, 'latin1'))), '/report.html.gz'))
      .resolves.toBe(markup);
  });

  it('gives the BOM precedence over a conflicting response charset', async () => {
    const encoded = Buffer.from('\uFEFF' + report, 'utf16le');
    const response = new Response(gzip(encoded), {
      headers: { 'Content-Type': 'text/html; charset=windows-1252' },
    });
    await expect(readReportHtml(response, '/report.html.gz')).resolves.toBe(report);
  });

  it('reports invalid magic and a corrupt gzip trailer as read failures', async () => {
    const invalid = new Response('gzip file missing');
    await expect(readReportHtml(invalid, '/report.html.gz')).rejects.toThrow('not a valid gzip file');
    const corrupt = gzip(report);
    corrupt[corrupt.length - 8] ^= 0xff;
    await expect(readReportHtml(new Response(corrupt), '/report.html.gz')).rejects.toThrow('corrupt');
  });

  it('cancels the network body when inflated bytes exceed the configured limit', async () => {
    const cancel = jest.fn();
    const response = new Response(new ReadableStream<Uint8Array<ArrayBuffer>>({
      start(controller) {
        controller.enqueue(gzip('x'.repeat(1024 * 1024)));
      },
      cancel,
    }));
    await expect(readReportHtml(response, '/report.html.gz', { maxInflatedBytes: 64 * 1024 }))
      .rejects.toThrow('inflated size limit');
    expect(cancel).toHaveBeenCalledTimes(1);
  });

  it('cancels a pending response read when a user stops the report', async () => {
    const controller = new AbortController();
    const cancel = jest.fn();
    const response = new Response(new ReadableStream<Uint8Array<ArrayBuffer>>({ cancel }));
    const pending = readReportHtml(response, '/report.html.gz', { signal: controller.signal });
    controller.abort();
    await expect(pending).rejects.toMatchObject({ name: 'AbortError' });
    expect(cancel).toHaveBeenCalledTimes(1);
  });

  it('explains missing browser decompression support without affecting plain reports', async () => {
    const saved = globalThis.DecompressionStream;
    try {
      globalThis.DecompressionStream = undefined;
      await expect(readReportHtml(new Response(gzip(report)), '/report.html.gz')).rejects.toThrow('cannot decompress');
      await expect(readReportHtml(new Response(report), '/report.html')).resolves.toBe(report);
    } finally {
      globalThis.DecompressionStream = saved;
    }
  });

  it('uses the uncompressed byte count, including multibyte data, at the exact boundary', async () => {
    const bytes = Buffer.byteLength(report);
    const response = new Response(gzip(report));
    await expect(readReportHtml(response.clone(), '/report.html.gz', { maxInflatedBytes: bytes })).resolves.toBe(report);
    await expect(readReportHtml(response, '/report.html.gz', { maxInflatedBytes: bytes - 1 })).rejects.toThrow('inflated size limit');

  });

  it('honors fractional MiB settings and caps the configurable maximum', async () => {
    const mib = 1024 * 1024;
    const markup = 'x'.repeat(1.25 * mib);
    const response = new Response(gzip(markup));
    await expect(readReportHtml(response, '/report.html.gz', {
      maxInflatedBytes: getInflatedReportLimitBytes(1.5),
    })).resolves.toHaveLength(markup.length);
    expect(getInflatedReportLimitBytes(1000)).toBe(384 * mib);
  });
});
