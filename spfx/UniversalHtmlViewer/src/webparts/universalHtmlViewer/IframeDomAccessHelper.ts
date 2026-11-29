export function hasOpaqueIframeSandbox(iframe: HTMLIFrameElement): boolean {
  const sandbox = iframe.getAttribute?.('sandbox');
  return typeof sandbox === 'string' &&
    !sandbox.toLowerCase().split(/\s+/).includes('allow-same-origin');
}

export function tryGetIframeDocument(iframe: HTMLIFrameElement): Document | undefined {
  if (hasOpaqueIframeSandbox(iframe)) {
    return undefined;
  }
  try {
    return iframe.contentDocument || undefined;
  } catch {
    return undefined;
  }
}
