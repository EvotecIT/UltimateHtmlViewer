import { DEFAULT_MAX_INFLATED_REPORT_MIB, MAX_INFLATED_REPORT_MIB } from './ReportHtmlResponseHelper';
import { IUniversalHtmlViewerWebPartProps } from './UniversalHtmlViewerTypes';

const enumValues: Record<string, string[]> = {
  configurationPreset: [
    'Custom',
    'SharePointLibraryRelaxed',
    'SharePointLibraryFullPage',
    'SharePointLibraryStrict',
    'AllowlistCDN',
    'AnyHttps',
  ],
  contentDeliveryMode: ['DirectUrl', 'SharePointFileContent', 'SharePointFileBlobUrl'],
  htmlSourceMode: [
    'FullUrl',
    'SharePointReportBrowser',
    'BasePathAndRelativePath',
    'BasePathAndDashboardId',
  ],
  heightMode: ['Fixed', 'Viewport', 'Auto'],
  securityMode: ['StrictTenant', 'Allowlist', 'AnyHttps'],
  tenantConfigMode: ['Merge', 'Override'],
  cacheBusterMode: ['None', 'Timestamp', 'FileLastModified'],
  sandboxPreset: ['None', 'Relaxed', 'Strict', 'Custom'],
  iframeLoading: ['', 'lazy', 'eager'],
  iframeReferrerPolicy: [
    '',
    'no-referrer',
    'no-referrer-when-downgrade',
    'origin',
    'origin-when-cross-origin',
    'same-origin',
    'strict-origin',
    'strict-origin-when-cross-origin',
    'unsafe-url',
  ],
  chromeDensity: ['Comfortable', 'Compact'],
  reportBrowserDefaultView: ['Folders', 'Files'],
};

const numberRanges: Record<string, { min: number; max: number }> = {
  fixedHeightPx: { min: 200, max: 2000 },
  iframeLoadTimeoutSeconds: { min: 0, max: 60 },
  refreshIntervalMinutes: { min: 0, max: 120 },
  inlineContentCacheTtlSeconds: { min: 0, max: 300 },
  maxInflatedReportMiB: { min: 1, max: MAX_INFLATED_REPORT_MIB },
  reportBrowserMaxItems: { min: 1, max: 1000 },
};

const booleanKeys = new Set<string>([
  'lockPresetSettings',
  'allowHttp',
  'enableExpertSecurityModes',
  'showDiagnostics',
  'showChrome',
  'fitContentWidth',
  'showOpenInNewTab',
  'showRefreshButton',
  'showStatus',
  'showLastUpdated',
  'syncPageTitle',
  'showLoadingIndicator',
  'showConfigActions',
  'showDashboardSelector',
  'allowQueryStringPageOverride',
  'enforceStrictInlineCsp',
  'inlineExternalScripts',
  'showReportBrowser',
]);

const numberKeys = new Set<string>([
  'fixedHeightPx',
  'iframeLoadTimeoutSeconds',
  'refreshIntervalMinutes',
  'inlineContentCacheTtlSeconds',
  'maxInflatedReportMiB',
  'reportBrowserMaxItems',
]);

const stringKeys = new Set<string>([
  'configurationPreset',
  'contentDeliveryMode',
  'htmlSourceMode',
  'fullUrl',
  'basePath',
  'relativePath',
  'dashboardId',
  'dashboardList',
  'defaultFileName',
  'queryStringParamName',
  'inlineDeepLinkParamName',
  'heightMode',
  'securityMode',
  'allowedHosts',
  'allowedPathPrefixes',
  'allowedFileExtensions',
  'tenantConfigUrl',
  'tenantConfigMode',
  'cacheBusterMode',
  'cacheBusterParamName',
  'inlineExternalScriptAllowedHosts',
  'inlineCspScriptAllowedHosts',
  'inlineCspStyleAllowedHosts',
  'inlineCspImageAllowedHosts',
  'sandboxPreset',
  'iframeSandbox',
  'iframeAllow',
  'iframeReferrerPolicy',
  'iframeLoading',
  'iframeTitle',
  'chromeTitle',
  'chromeSubtitle',
  'chromeDensity',
  'reportBrowserRootPath',
  'reportBrowserDefaultView',
]);

const allSupportedKeys = new Set<string>([
  ...Array.from(booleanKeys),
  ...Array.from(numberKeys),
  ...Array.from(stringKeys),
]);

const enumValueLookup: Record<string, Map<string, string>> = {};
Object.keys(enumValues).forEach((key) => {
  enumValueLookup[key] = new Map(
    enumValues[key].map((value) => [value.toLowerCase(), value]),
  );
});

export interface IConfigImportIssue {
  key: string;
  reason: string;
  value: unknown;
}

export interface IConfigImportResult {
  appliedKeys: string[];
  ignoredEntries: IConfigImportIssue[];
}

export function applyImportedConfigToProps(
  propsRecord: Record<string, unknown>,
  config: Record<string, unknown>,
): IConfigImportResult {
  const result: IConfigImportResult = {
    appliedKeys: [],
    ignoredEntries: [],
  };

  Object.entries(config).forEach(([key, value]) => {
    if (value === undefined || value === null) {
      return;
    }

    if (!allSupportedKeys.has(key)) {
      result.ignoredEntries.push({
        key,
        value,
        reason: 'Unsupported key.',
      });
      return;
    }

    if (booleanKeys.has(key)) {
      const parsedBoolean = parseBoolean(value);
      if (parsedBoolean === undefined) {
        result.ignoredEntries.push({
          key,
          value,
          reason: 'Expected a boolean value.',
        });
        return;
      }
      propsRecord[key] = parsedBoolean;
      result.appliedKeys.push(key);
      return;
    }

    if (numberKeys.has(key)) {
      const parsed = typeof value === 'number' ? value : Number(value);
      if (!Number.isFinite(parsed)) {
        result.ignoredEntries.push({
          key,
          value,
          reason: 'Expected a numeric value.',
        });
        return;
      }

      const range = numberRanges[key];
      if (range && (parsed < range.min || parsed > range.max)) {
        result.ignoredEntries.push({
          key,
          value,
          reason: `Value must be in range ${range.min}-${range.max}.`,
        });
        return;
      }

      propsRecord[key] = parsed;
      result.appliedKeys.push(key);
      return;
    }

    if (stringKeys.has(key)) {
      const enumLookup = enumValueLookup[key];
      if (enumLookup) {
        const normalizedInput = String(value).trim().toLowerCase();
        const canonical = enumLookup.get(normalizedInput);
        if (!canonical) {
          result.ignoredEntries.push({
            key,
            value,
            reason: 'Value is not in the allowed set.',
          });
          return;
        }
        propsRecord[key] = canonical;
        result.appliedKeys.push(key);
        return;
      }

      propsRecord[key] = String(value);
      result.appliedKeys.push(key);
    }
  });

  return result;
}

export function buildConfigExport(
  props: IUniversalHtmlViewerWebPartProps,
): Record<string, unknown> {
  return {
    configurationPreset: props.configurationPreset || 'Custom',
    lockPresetSettings: !!props.lockPresetSettings,
    contentDeliveryMode: props.contentDeliveryMode || 'SharePointFileContent',
    htmlSourceMode: props.htmlSourceMode,
    fullUrl: props.fullUrl || '',
    basePath: props.basePath || '',
    relativePath: props.relativePath || '',
    dashboardId: props.dashboardId || '',
    dashboardList: props.dashboardList || '',
    defaultFileName: props.defaultFileName || '',
    queryStringParamName: props.queryStringParamName || '',
    heightMode: props.heightMode,
    fixedHeightPx: props.fixedHeightPx,
    fitContentWidth: props.fitContentWidth === true,
    securityMode: props.securityMode || 'StrictTenant',
    enableExpertSecurityModes: props.enableExpertSecurityModes === true,
    allowHttp: !!props.allowHttp,
    allowedHosts: props.allowedHosts || '',
    allowedPathPrefixes: props.allowedPathPrefixes || '',
    allowedFileExtensions: props.allowedFileExtensions || '',
    tenantConfigUrl: props.tenantConfigUrl || '',
    tenantConfigMode: props.tenantConfigMode || 'Merge',
    cacheBusterMode: props.cacheBusterMode || 'None',
    cacheBusterParamName: props.cacheBusterParamName || 'v',
    inlineContentCacheTtlSeconds: props.inlineContentCacheTtlSeconds ?? 15,
    maxInflatedReportMiB: props.maxInflatedReportMiB ?? DEFAULT_MAX_INFLATED_REPORT_MIB,
    enforceStrictInlineCsp: props.enforceStrictInlineCsp === true,
    inlineExternalScripts: props.inlineExternalScripts === true,
    inlineExternalScriptAllowedHosts: props.inlineExternalScriptAllowedHosts || '',
    inlineCspScriptAllowedHosts: props.inlineCspScriptAllowedHosts || '',
    inlineCspStyleAllowedHosts: props.inlineCspStyleAllowedHosts || '',
    inlineCspImageAllowedHosts: props.inlineCspImageAllowedHosts || '',
    sandboxPreset: props.sandboxPreset || 'None',
    iframeSandbox: props.iframeSandbox || '',
    iframeAllow: props.iframeAllow || '',
    iframeReferrerPolicy: props.iframeReferrerPolicy || '',
    iframeLoading: props.iframeLoading || '',
    iframeTitle: props.iframeTitle || '',
    iframeLoadTimeoutSeconds: props.iframeLoadTimeoutSeconds ?? 10,
    refreshIntervalMinutes: props.refreshIntervalMinutes ?? 0,
    showDiagnostics: !!props.showDiagnostics,
    showChrome: props.showChrome !== false,
    chromeTitle: props.chromeTitle || '',
    chromeSubtitle: props.chromeSubtitle || '',
    showOpenInNewTab: props.showOpenInNewTab !== false,
    showRefreshButton: props.showRefreshButton !== false,
    showStatus: props.showStatus !== false,
    showLastUpdated: props.showLastUpdated !== false,
    syncPageTitle: props.syncPageTitle === true,
    chromeDensity: props.chromeDensity || 'Comfortable',
    showLoadingIndicator: props.showLoadingIndicator !== false,
    showConfigActions: props.showConfigActions === true,
    showDashboardSelector: props.showDashboardSelector === true,
    allowQueryStringPageOverride: props.allowQueryStringPageOverride === true,
    inlineDeepLinkParamName: props.inlineDeepLinkParamName || 'uhvPage',
    showReportBrowser: props.showReportBrowser === true,
    reportBrowserRootPath: props.reportBrowserRootPath || '',
    reportBrowserDefaultView: props.reportBrowserDefaultView || 'Folders',
    reportBrowserMaxItems: props.reportBrowserMaxItems ?? 300,
  };
}

function parseBoolean(value: unknown): boolean | undefined {
  if (typeof value === 'boolean') {
    return value;
  }

  if (typeof value === 'number') {
    if (value === 1) {
      return true;
    }
    if (value === 0) {
      return false;
    }
    return undefined;
  }

  if (typeof value === 'string') {
    const normalized = value.trim().toLowerCase();
    if (normalized === 'true' || normalized === '1' || normalized === 'yes') {
      return true;
    }
    if (normalized === 'false' || normalized === '0' || normalized === 'no') {
      return false;
    }
  }

  return undefined;
}
