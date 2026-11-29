const {
  loadSharePointFileContentForInline,
  loadSharePointFileContentForBlobUrl,
} = require('../../lib/webparts/universalHtmlViewer/SharePointInlineContentHelper');
const { applyInlineModeBehaviors } = require('../../lib/webparts/universalHtmlViewer/InlineModeBehaviorHelper');
const { prepareInlineNavigationSessionHtml } = require('../../lib/webparts/universalHtmlViewer/InlineNavigationSessionTokenHelper');

const query = new URLSearchParams(location.search);
const mode = query.get('mode') === 'blob' ? 'SharePointFileBlobUrl' : 'SharePointFileContent';
const load = mode === 'SharePointFileBlobUrl'
  ? loadSharePointFileContentForBlobUrl : loadSharePointFileContentForInline;
const spHttpClient = { get: (url, _configuration, options) => fetch(url, options) };
const validationOptions = {
  currentPageUrl: location.href,
  securityMode: 'StrictTenant',
  allowHttp: true,
  allowedFileExtensions: ['.html', '.htm'],
  allowedPathPrefixes: ['/reports'],
};
const root = document.querySelector('main');
let dispose;
let objectUrl;

async function open(source) {
  const start = performance.timeOrigin + performance.now();
  const html = await load(spHttpClient, location.origin, source, source, location.href, undefined, {
    cacheTtlMs: 0,
    validationOptions,
    rewriteInlineAnchorHrefs: query.get('large') !== '1',
    rewriteInlineAnchorAllowedPathPrefixes: validationOptions.allowedPathPrefixes,
  });
  const session = prepareInlineNavigationSessionHtml(html);
  dispose?.();
  if (objectUrl) URL.revokeObjectURL(objectUrl);
  const frame = document.createElement('iframe');
  frame.dataset.uhvInlineNavToken = session.navigationToken;
  frame.title = 'Report';
  frame.setAttribute('sandbox', query.get('nested') === '1' ? 'allow-scripts allow-same-origin' : 'allow-scripts');
  frame.style.cssText = 'width:100%;height:540px;border:0';
  const onMessage = (event) => {
    if (event.source !== frame.contentWindow || event.data?.type !== 'fixture-painted') return;
    window.removeEventListener('message', onMessage);
    root.dataset.paintMs = (event.data.at - start).toFixed(1);
    root.dataset.paintMetric = event.data.metric;
  };
  delete root.dataset.paintMs;
  window.addEventListener('message', onMessage);
  if (mode === 'SharePointFileBlobUrl') {
    objectUrl = URL.createObjectURL(new Blob([session.html], { type: 'text/html;charset=utf-8' }));
    frame.src = objectUrl;
  } else {
    frame.srcdoc = session.html;
  }
  root.replaceChildren(frame);
  dispose = applyInlineModeBehaviors({
    domElement: root, contentDeliveryMode: mode, pageUrl: location.href, validationOptions,
    cacheBusterMode: 'None', cacheBusterParamName: 'v', heightMode: 'Fixed',
    fixedHeightPx: 540, fitContentWidth: false,
    onNavigate: (target) => { open(target).catch(fail); },
    loadInlineHtml: (target, base, signal) => loadSharePointFileContentForInline(
      spHttpClient, location.origin, target, base, location.href, undefined,
      { validationOptions, signal },
    ),
  });
}

function fail(error) {
  root.textContent = error.message;
  console.error(error);
}

open(query.get('uhvPage') || '/reports/compact.html').catch(fail);
