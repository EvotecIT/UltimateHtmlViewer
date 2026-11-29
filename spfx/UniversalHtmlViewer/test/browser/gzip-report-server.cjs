const { createReadStream, createWriteStream, mkdirSync, existsSync, readFileSync, statSync, writeFileSync } = require('node:fs');
const { createServer } = require('node:http');
const { join, resolve, sep } = require('node:path');
const { pipeline } = require('node:stream/promises');
const { createGzip, gzipSync } = require('node:zlib');
const webpack = require('webpack');

const output = resolve(process.argv[2]);
const port = Number(process.argv[3] || 4248);
const reports = join(output, 'reports');
mkdirSync(reports, { recursive: true });

const wrap = (body, script = '') =>
  `<!doctype html><html lang="en"><head><meta charset="utf-8"><title>Report</title></head><body>${body}
<script>${script}
requestAnimationFrame(() => requestAnimationFrame(() => {
  const paint = performance.getEntriesByName('first-contentful-paint')[0];
  parent.postMessage({ type: 'fixture-painted', at: performance.timeOrigin + (paint?.startTime ?? performance.now()),
    metric: paint ? 'first-contentful-paint' : 'second-animation-frame' }, '*');
}));
</script></body></html>`;

function writeReport(name, html, compressedOnly = false) {
  const file = join(reports, name);
  if (!compressedOnly) writeFileSync(file, html);
  writeFileSync(file + '.gz', gzipSync(html));
}

function writeFixtures() {
  const hfxAssetsIndex = process.argv.indexOf('--hfx-assets');
  const hfxAssets = hfxAssetsIndex === -1 ? '' : ['page.js', 'report.js'].map(file =>
    `<script>${readFileSync(join(process.argv[hfxAssetsIndex + 1], file), 'utf8').replace(/<\/script/gi, '<\\/script')}</script>`,
  ).join('\n');
  const payload = gzipSync(JSON.stringify({
    columns: ['name', 'status'],
    rows: [['mail', 'Mail', 'Ready'], ['directory', 'Directory', 'Ready']],
  })).toString('base64');
  writeReport('compact.html', wrap(`
<h1>Compact report</h1>
<button id="reverse">Reverse rows</button><table><tbody id="grid"></tbody></table>
<a id="next" href="details.htm">Details</a>
<script type="application/octet-stream" data-hfx-dataset="services">${payload}</script>
${hfxAssets}`,
  `(async () => {
  const columns = ['name', 'status'];
  const rows = window.hfxReport
    ? (await window.hfxReport.rows('services', columns)).map(row => columns.map(column => row.cells[column]))
    : (await readFixtureData()).rows.map(row => row.slice(1));
  async function readFixtureData() {
    const encoded = document.querySelector('[data-hfx-dataset]').textContent.trim();
    const bytes = Uint8Array.from(atob(encoded), c => c.charCodeAt(0));
    return new Response(new Blob([bytes]).stream().pipeThrough(new DecompressionStream('gzip'))).json();
  }
  const show = () => {
    document.querySelector('#grid').replaceChildren(...rows.map(row => {
      const tr = document.createElement('tr');
      row.forEach(value => { tr.insertCell().textContent = value; });
      return tr;
    }));
  };
  document.querySelector('#reverse').onclick = () => { rows.reverse(); show(); };
  show();
})();`));
  writeReport('details.htm', wrap('<h1>Details page</h1><a href="compact.html.gz">Back to report</a>'), true);
  writeFileSync(join(reports, 'manifest.json'), JSON.stringify({ pages: ['bundle.html', 'details.htm'] }));
  writeReport('bundle.html', wrap('<h1>Bundle report</h1><p id="manifest"></p><iframe title="Details" src="details.htm.gz"></iframe>',
    `fetch(new URL('manifest.json', document.baseURI)).then(response => response.json()).then(manifest => {
      document.querySelector('#manifest').textContent = manifest.pages.join(', ');
      const link = document.createElement('a');
      link.href = manifest.pages[1];
      link.textContent = 'Open details from manifest';
      document.body.append(link);
    });`), true);
}

// Generate a large table with script-backed data. Only the first page is materialized
// as DOM rows, as it would be for a paged report. No large artifact is checked in.
function largeReport() {
  const target = 150_000_000;
  const sections = [];
  let size = 0;
  let seed = 0xc0ffee;
  const nextValue = () => {
    seed = (Math.imul(seed, 1664525) + 1013904223) >>> 0;
    return seed.toString(16).padStart(8, '0');
  };
  for (let page = 0; size < target; page += 1) {
    const rows = [];
    for (let index = 0; index < 4096; index += 1) {
      rows.push([`host-${nextValue()}`, `OU=Inventory,OU=Managed Devices,DC=corp,DC=example`,
        'Windows Server', 'Last check completed. No configuration changes.',
        `${nextValue()}-${nextValue()}-${nextValue()}-${nextValue()}`]);
    }
    const section = `<script type="application/json" data-page="${page}">${JSON.stringify(rows)}</script>\n`;
    sections.push(section);
    size += section.length;
  }
  return wrap(`<h1>PSWriteHTML-style inventory</h1><table><tbody id="grid"></tbody></table>${sections.join('')}`,
    `for (const row of JSON.parse(document.querySelector('[data-page="0"]').textContent).slice(0, 20)) {
      const tr = document.querySelector('#grid').insertRow();
      row.forEach(value => { tr.insertCell().textContent = value; });
    }`);
}

async function main() {
  writeFixtures();
  if (process.argv.includes('--large')) {
    const html = largeReport();
    const file = join(reports, 'inventory.html');
    writeFileSync(file, html);
    await pipeline(createReadStream(file), createGzip(), createWriteStream(file + '.gz'));
    console.log(JSON.stringify({ plain: statSync(file).size, gzip: statSync(file + '.gz').size }));
  }

  await new Promise((accept, reject) => {
    webpack({
      mode: 'development', devtool: false,
      entry: join(__dirname, 'gzip-report-host.js'),
      output: { path: output, filename: 'host.js' },
    }, (error, stats) => {
      if (error || stats.hasErrors()) reject(error || new Error(stats.toString()));
      else accept();
    });
  });

  const nonce = 'uhv-browser-fixture';
  createServer((request, response) => {
    const url = new URL(request.url, 'http://localhost');
    if (url.pathname === '/') {
      if (url.searchParams.get('csp') === '1') {
        response.setHeader('Content-Security-Policy', `default-src 'self'; script-src 'nonce-${nonce}'; frame-src 'self' blob:; style-src 'unsafe-inline'; connect-src 'self'`);
      }
      response.setHeader('Content-Type', 'text/html; charset=utf-8');
      response.end(`<!doctype html><title>Report browser fixture</title><main></main><script nonce="${url.searchParams.get('csp') === '1' ? nonce : ''}" src="/host.js"></script>`);
      return;
    }
    if (url.pathname === '/favicon.ico') {
      response.writeHead(204).end();
      return;
    }
    const restPath = url.searchParams.get('@p1')?.slice(1, -1).replace(/''/g, "'");
    const path = restPath || decodeURIComponent(url.pathname);
    const file = resolve(output, '.' + path);
    if (!file.startsWith(output + sep) || !existsSync(file) || !statSync(file).isFile()) {
      response.writeHead(404).end();
      return;
    }
    const gzip = file.endsWith('.gz');
    response.setHeader('Content-Type', gzip ? 'application/gzip' : file.endsWith('.js') ? 'text/javascript' : 'text/html; charset=utf-8');
    if (gzip) response.setHeader('Content-Disposition', 'attachment');
    if (file.endsWith('.json')) response.setHeader('Content-Type', 'application/json');
    response.setHeader('Content-Length', statSync(file).size);
    response.setHeader('Cache-Control', 'no-store');
    const input = createReadStream(file);
    response.on('close', () => input.destroy());
    input.pipe(response);
  }).listen(port, '127.0.0.1', () => console.log(`Listening on http://127.0.0.1:${port}`));
}

main().catch(error => { console.error(error); process.exitCode = 1; });
