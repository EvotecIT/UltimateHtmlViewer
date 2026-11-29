/* eslint-disable @typescript-eslint/no-explicit-any, @typescript-eslint/no-var-requires */
jest.mock('@microsoft/sp-core-library', () => ({
  Version: {
    parse: () => ({}),
  },
}));
jest.mock('@microsoft/sp-http', () => ({
  SPHttpClient: {
    configurations: {
      v1: {},
    },
  },
}));
jest.mock('@microsoft/sp-lodash-subset', () => ({
  escape: (value: string): string => value,
}));
jest.mock('@microsoft/sp-property-pane', () => ({
  PropertyPaneDropdown: jest.fn(),
  PropertyPaneSlider: jest.fn(),
  PropertyPaneTextField: jest.fn(),
  PropertyPaneToggle: jest.fn(),
}));
jest.mock('@microsoft/sp-webpart-base', () => ({
  BaseClientSideWebPart: class {},
}));

const {
  default: UniversalHtmlViewerWebPart,
}: {
  default: any;
} = require('../UniversalHtmlViewerWebPart');

describe('UniversalHtmlViewerWebPart inline content options', () => {
  it('passes inferred validation prefixes to the in-frame navigation bridge', () => {
    const webPart = Object.create(UniversalHtmlViewerWebPart.prototype) as any;
    const options = webPart.getInlineContentOptions(
      {
        allowedFileExtensions: '.html,.htm',
        allowedPathPrefixes: '',
        allowQueryStringPageOverride: true,
      },
      false,
      { allowedPathPrefixes: ['/sites/Test/Shared Documents/Reports/'] },
    );

    expect(options.rewriteInlineAnchorAllowedPathPrefixes).toEqual([
      '/sites/Test/Shared Documents/Reports/',
    ]);
  });
});

describe('UniversalHtmlViewerWebPart gzip report lifecycle', () => {
  const pageUrl = 'https://contoso.sharepoint.com/sites/Reports/SitePages/Viewer.aspx';
  const reportUrl = '/sites/Reports/SiteAssets/Inventory.html.gz';
  const properties = { contentDeliveryMode: 'SharePointFileContent', showLoadingIndicator: false };

  it('starts the iframe timeout after the report is ready to replace the current iframe', async () => {
    const webPart = Object.create(UniversalHtmlViewerWebPart.prototype) as any;
    webPart.domElement = document.createElement('div');
    webPart.domElement.innerHTML = '<iframe sandbox="allow-scripts"></iframe>';
    const iframe = webPart.domElement.querySelector('iframe');
    const html = '<html><head><title>New report</title></head></html>';
    let finish: ((value: Response) => void) | undefined;
    webPart.context = {
      pageContext: { web: { absoluteUrl: 'https://contoso.sharepoint.com/sites/Reports' } },
      spHttpClient: { get: () => new Promise<Response>((resolve) => { finish = resolve; }) },
    };
    // The frame timeout starts after the file API finishes for either encoding.
    const source = reportUrl.slice(0, -3);
    webPart.setupIframeLoadFallback = jest.fn(() => {
      expect(iframe.srcdoc).toBe('');
    });
    const pending = webPart.trySetIframeSrcDocFromSource(iframe, source, pageUrl, properties, true, undefined, true);
    expect(webPart.setupIframeLoadFallback).not.toHaveBeenCalled();
    finish?.({ ok: true, text: async () => html } as Response);
    await expect(pending).resolves.toBe(true);
    expect(webPart.setupIframeLoadFallback).toHaveBeenCalledWith(source, properties, undefined, true);
    expect(iframe.srcdoc).toContain('<title>New report</title>');
  });

  it('preserves a download across a same-file refresh and cancels it when the source changes', () => {
    const webPart = Object.create(UniversalHtmlViewerWebPart.prototype) as any;
    webPart.domElement = document.createElement('div');
    webPart.domElement.innerHTML = '<div class="chromeRight"></div>';
    webPart.syncGzipReportDownloadAction(true, reportUrl, pageUrl, properties);
    const selector = '[data-uhv-action="download-html"]';
    const firstButton = webPart.domElement.querySelector(selector);
    expect(firstButton).not.toBeNull();
    const download = new AbortController();
    webPart.reportDownloadController = download;

    webPart.syncGzipReportDownloadAction(true, reportUrl + '?v=2', pageUrl, properties);
    expect(webPart.domElement.querySelector(selector)).toBe(firstButton);
    expect(download.signal.aborted).toBe(false);

    webPart.syncGzipReportDownloadAction(true, reportUrl.replace('Inventory', 'Summary'), pageUrl, properties);
    expect(webPart.domElement.querySelector(selector)).not.toBe(firstButton);
    expect(download.signal.aborted).toBe(true);
  });
});

export {};
