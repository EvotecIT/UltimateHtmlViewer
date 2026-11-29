import { CacheBusterMode, HeightMode, UrlValidationOptions } from './UrlHelper';
import {
  ContentDeliveryMode,
  isInlineContentDeliveryMode,
} from './UniversalHtmlViewerTypes';
import { wireInlineFrameLayout } from './InlineFrameLayoutHelper';
import { wireInlineIframeNavigation } from './InlineNavigationHelper';
import {
  NestedIframeHydrationDiagnosticEvent,
  wireNestedIframeHydration,
} from './NestedIframeHydrationHelper';

export interface IInlineModeBehaviorOptions {
  contentDeliveryMode: ContentDeliveryMode;
  domElement: HTMLElement;
  pageUrl: string;
  validationOptions: UrlValidationOptions;
  cacheBusterParamName: string;
  cacheBusterMode: CacheBusterMode;
  heightMode: HeightMode;
  fixedHeightPx: number;
  fitContentWidth: boolean;
  rewriteAnchorHrefs?: boolean;
  deepLinkQueryParamName?: string;
  preservedHostQueryParamNames?: string[];
  onNavigate: (targetUrl: string, cacheBusterMode: CacheBusterMode) => void;
  loadInlineHtml: (
    sourceUrl: string,
    baseUrlForRelativeLinks: string,
    signal?: AbortSignal,
  ) => Promise<string | undefined>;
  onNestedDiagnosticsEvent?: (eventName: NestedIframeHydrationDiagnosticEvent) => void;
}

export function applyInlineModeBehaviors(
  options: IInlineModeBehaviorOptions,
): (() => void) | undefined {
  if (!isInlineContentDeliveryMode(options.contentDeliveryMode)) {
    return undefined;
  }

  const iframe: HTMLIFrameElement | null = options.domElement.querySelector('iframe');
  if (!iframe) {
    return undefined;
  }

  const navigationCleanup = wireInlineIframeNavigation({
    iframe,
    currentPageUrl: options.pageUrl,
    validationOptions: options.validationOptions,
    cacheBusterParamName: options.cacheBusterParamName,
    rewriteAnchorHrefs: options.rewriteAnchorHrefs,
    hostPageUrl: options.pageUrl,
    deepLinkQueryParamName: options.deepLinkQueryParamName,
    preservedHostQueryParamNames: options.preservedHostQueryParamNames,
    onNavigate: (targetUrl: string) => {
      options.onNavigate(targetUrl, options.cacheBusterMode);
    },
  });

  const hydrationCleanup = wireNestedIframeHydration({
    iframe,
    currentPageUrl: options.pageUrl,
    validationOptions: options.validationOptions,
    cacheBusterParamName: options.cacheBusterParamName,
    loadInlineHtml: options.loadInlineHtml,
    onDiagnosticsEvent: options.onNestedDiagnosticsEvent,
  });

  const layoutCleanup = wireInlineFrameLayout({
    iframe,
    heightMode: options.heightMode,
    fixedHeightPx: options.fixedHeightPx,
    fitContentWidth: options.fitContentWidth,
  });

  return (): void => {
    navigationCleanup();
    hydrationCleanup();
    layoutCleanup();
  };
}
