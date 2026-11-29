export const DEFAULT_REPORT_EXTENSIONS = ['.html', '.htm', '.aspx'];

export function isGzipReportPath(path: string): boolean {
  return /\.html?\.gz$/i.test(path);
}

export function isPlainHtmlReportPath(path: string): boolean {
  return /\.html?$/i.test(path);
}

export function getReportPathExtension(path: string): string {
  const normalized = path.toLowerCase();
  if (isGzipReportPath(normalized)) {
    return normalized.endsWith('.html.gz') ? '.html.gz' : '.htm.gz';
  }
  const dot = normalized.lastIndexOf('.');
  return dot > normalized.lastIndexOf('/') ? normalized.slice(dot) : '';
}

export function matchesReportExtension(path: string, extensions = DEFAULT_REPORT_EXTENSIONS): boolean {
  const extension = getReportPathExtension(path);
  return !!extension && (extensions.includes(extension) || (
    isGzipReportPath(extension) &&
    (extensions.includes(extension.slice(0, -3)) || extensions.includes('.gz'))
  ));
}

export function expandReportExtensions(extensions: string[]): string[] {
  const expanded = new Set(extensions);
  for (const extension of extensions) {
    if (isPlainHtmlReportPath(extension)) {
      expanded.add(`${extension}.gz`);
    }
  }
  return Array.from(expanded);
}

export function getGzipReportDownloadName(sourceUrl: string, pageUrl: string): string {
  // Server-relative sources can contain literal characters returned by SharePoint.
  let path = sourceUrl.startsWith('/') ? sourceUrl.split(/[?#]/, 1)[0] : new URL(sourceUrl, pageUrl).pathname;
  try {
    path = decodeURIComponent(path);
  } catch {
    // Keep the same literal path the SharePoint file loader accepts.
  }
  const name = path.slice(path.lastIndexOf('/') + 1);
  if (isGzipReportPath(name)) {
    return name.slice(0, -3);
  }
  return isPlainHtmlReportPath(name) ? name : 'report.html';
}
