using System.Collections.Concurrent;
using System.Diagnostics;
using System.Runtime.InteropServices;
using HtmlTinkerX;
using Microsoft.Playwright;

var origin = args.FirstOrDefault() ?? "http://127.0.0.1:4248";
foreach (var engine in new[] { HtmlBrowserEngine.Chromium, HtmlBrowserEngine.WebKit }) {
    if (args.Contains("--large")) {
        foreach (var suffix in new[] { "", ".gz" }) {
            await using var session = await Open(engine);
            using var memory = new BrowserMemorySampler();
            var page = session.Page;
            await page.GotoAsync(origin + "/?large=1&mode=blob&uhvPage=/reports/inventory.html" + suffix);
            var frame = page.FrameLocator("iframe");
            await Assertions.Expect(frame.Locator("#grid tr")).ToHaveCountAsync(20, new() { Timeout = 60_000 });
            var result = await Paint(page);
            await page.WaitForTimeoutAsync(250);
            var workingSet = OperatingSystem.IsWindows()
                ? $", peak sampled process-tree working set {memory.PeakMiB:F0} MiB"
                : "";
            Console.WriteLine($"{engine} {session.Browser?.Version} inventory{suffix}: {result} ms{workingSet}");
        }
        continue;
    }

    foreach (var mode in new[] { "srcdoc", "blob" }) {
        foreach (var csp in new[] { 0, 1 }) {
            await using var session = await Open(engine);
            var page = session.Page;
            var errors = new ConcurrentQueue<string>();
            page.PageError += (_, error) => errors.Enqueue(error);
            page.Console += (_, message) => {
                if (message.Type == "error" && !message.Text.Contains("404")) errors.Enqueue(message.Text);
            };
            var route = $"{origin}/?mode={mode}&csp={csp}&uhvPage=/reports/";
            foreach (var suffix in new[] { "", ".gz" }) {
                await page.GotoAsync(route + "compact.html" + suffix);
                var frame = page.FrameLocator("iframe");
                var firstRow = frame.Locator("#grid tr").First;
                await Assertions.Expect(firstRow).ToContainTextAsync("Mail");
                await frame.Locator("#reverse").ClickAsync();
                await Assertions.Expect(firstRow).ToContainTextAsync("Directory");
                await frame.Locator("#next").ClickAsync();
                await Assertions.Expect(frame.Locator("h1")).ToHaveTextAsync("Details page");
                await frame.GetByRole(AriaRole.Link, new() { Name = "Back to report" }).ClickAsync();
                await Assertions.Expect(firstRow).ToContainTextAsync("Mail");
            }
            if (mode == "blob") {
                var previousLength = await page.EvaluateAsync<int>("history.length");
                await page.EvaluateAsync("""
                    () => {
                        const url = URL.createObjectURL(new Blob(['<h1>Updated report</h1>'], { type: 'text/html' }));
                        document.querySelector('iframe').contentWindow.location.replace(url);
                    }
                    """);
                await Assertions.Expect(page.FrameLocator("iframe").Locator("h1")).ToHaveTextAsync("Updated report");
                if (await page.EvaluateAsync<int>("history.length") != previousLength) {
                    throw new InvalidOperationException("Replacing the sandboxed blob report added a history entry.");
                }
            }
            await page.GotoAsync(route + "bundle.html.gz&nested=1");
            await Assertions.Expect(page.FrameLocator("iframe").Locator("#manifest"))
                .ToHaveTextAsync("bundle.html, details.htm");
            await Assertions.Expect(page.FrameLocator("iframe").FrameLocator("iframe").Locator("h1"))
                .ToHaveTextAsync("Details page");
            await page.FrameLocator("iframe").GetByRole(AriaRole.Link, new() { Name = "Open details from manifest" }).ClickAsync();
            await Assertions.Expect(page.FrameLocator("iframe").Locator("h1")).ToHaveTextAsync("Details page");
            if (!errors.IsEmpty) throw new InvalidOperationException(string.Join(Environment.NewLine, errors));
            Console.WriteLine($"{engine} {session.Browser?.Version} {mode}, CSP {csp}: grid, navigation and gzip child passed");
        }
    }
}

Task<HtmlBrowserSession> Open(HtmlBrowserEngine engine) =>
    HtmlBrowser.OpenSessionAsync("about:blank", new HtmlBrowserLaunchOptions { Browser = engine });

static async Task<string> Paint(IPage page) {
    var results = page.Locator("main[data-paint-ms]");
    await results.WaitForAsync(new() { State = WaitForSelectorState.Attached, Timeout = 60_000 });
    return $"{await results.GetAttributeAsync("data-paint-ms")} ({await results.GetAttributeAsync("data-paint-metric")})";
}

// Windows only. Sample the working set of this runner's browser and driver
// descendants together. Working sets include shared pages and are not JS heap sizes.
sealed class BrowserMemorySampler : IDisposable {
    private long peak;
    private readonly Timer? timer;
    public double PeakMiB => Interlocked.Read(ref peak) / (1024.0 * 1024);

    public BrowserMemorySampler() {
        if (OperatingSystem.IsWindows()) timer = new Timer(_ => Sample(), null, 0, 100);
    }

    private void Sample() {
        var snapshot = CreateToolhelp32Snapshot(2, 0);
        if (snapshot == new IntPtr(-1)) return;
        try {
            var parents = new Dictionary<uint, uint>();
            var entry = new ProcessEntry { Size = (uint)Marshal.SizeOf<ProcessEntry>() };
            if (Process32FirstW(snapshot, ref entry)) {
                do {
                    parents[entry.Id] = entry.Parent;
                } while (Process32NextW(snapshot, ref entry));
            }
            var pending = new Queue<uint>();
            pending.Enqueue((uint)Environment.ProcessId);
            long bytes = 0;
            while (pending.TryDequeue(out var parent)) {
                foreach (var child in parents.Where(pair => pair.Value == parent).Select(pair => pair.Key)) {
                    pending.Enqueue(child);
                    try {
                        using var process = Process.GetProcessById((int)child);
                        bytes += process.WorkingSet64;
                    } catch (ArgumentException) { } catch (InvalidOperationException) { }
                }
            }
            long previous;
            do {
                previous = Interlocked.Read(ref peak);
                if (previous >= bytes) return;
            } while (Interlocked.CompareExchange(ref peak, bytes, previous) != previous);
        } finally {
            CloseHandle(snapshot);
        }
    }

    public void Dispose() => timer?.Dispose();

    [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
    private struct ProcessEntry {
        public uint Size, Usage, Id;
        public UIntPtr Heap;
        public uint Module, Threads, Parent;
        public int Priority;
        public uint Flags;
        [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 260)] public string Exe;
    }

    [DllImport("kernel32.dll")] private static extern IntPtr CreateToolhelp32Snapshot(uint flags, uint id);
    [DllImport("kernel32.dll")] private static extern bool Process32FirstW(IntPtr snapshot, ref ProcessEntry entry);
    [DllImport("kernel32.dll")] private static extern bool Process32NextW(IntPtr snapshot, ref ProcessEntry entry);
    [DllImport("kernel32.dll")] private static extern bool CloseHandle(IntPtr handle);
}
