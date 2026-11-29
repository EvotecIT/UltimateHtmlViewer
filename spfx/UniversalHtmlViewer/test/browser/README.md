# Compressed report browser check

The local server returns report files through the same request shape as the SharePoint file API. It serves gzip with an attachment header. The host uses the viewer's file loader, HTML transforms, inline navigation, and nested-frame hydration.

From `spfx/UniversalHtmlViewer`, install the locked dependencies and build with Node 22.14.0. Start the loopback server in one terminal and leave it running.

```powershell
npx -y -p node@22.14.0 -c "node test/browser/gzip-report-server.cjs ./temp/gzip-browser 4248 --large"
```

In a second terminal, run the check with the .NET 10 SDK.

```powershell
dotnet run --project test/browser/GzipReportBrowserCheck.csproj --artifacts-path ./temp/gzip-browser-dotnet -- http://127.0.0.1:4248
dotnet run --project test/browser/GzipReportBrowserCheck.csproj --artifacts-path ./temp/gzip-browser-dotnet -- http://127.0.0.1:4248 --large
```

The first command checks a compact dataset and an HTML bundle in Chromium and WebKit, with and without a nonce-based host CSP, using both srcdoc and blob rendering. It verifies that the grid changes order, links work in both directions, replacing a sandboxed blob frame preserves history, a report can read its manifest, and a nested gzip frame loads when the viewer can access the parent frame's document. Use `--hfx-assets <folder>` on the server to run the same compact dataset fixture with HtmlForgeX 3's `page.js` and `report.js` from `HtmlForgeX/Core/Assets`. The local check used [the HtmlForgeX 3 source at be6ea14](https://github.com/EvotecIT/HtmlForgeX/tree/be6ea14da5d7c48c9c446712d8a3dcb191ca8c6a/HtmlForgeX/Core/Assets).

The large option generates a 150.7 MB PSWriteHTML-style inventory with paged table data on disk. The same report is 23.7 MB in gzip. Each variant gets a fresh browser and uses the blob renderer over loopback with the browser cache disabled. The timer starts before the file request. Chromium reports frame first contentful paint. WebKit uses the second animation frame as an estimate. On Windows the runner samples the working set of the browser and driver processes every 100 ms. This includes shared pages and is an estimate of process memory. The report renders 20 rows at startup.

## Local measurements

| Browser | Plain time | Gzip time | Plain working set peak | Gzip working set peak |
| --- | ---: | ---: | ---: | ---: |
| Chromium 153 | 837 ms | 668 ms | 1,201 MiB | 1,374 MiB |
| WebKit 26.6 | 1,456 ms | 1,266 ms | 1,849 MiB | 1,967 MiB |

These are individual Windows loopback runs. Results depend on the machine, browser, network, and report. The measurements do not run as CI limits.
