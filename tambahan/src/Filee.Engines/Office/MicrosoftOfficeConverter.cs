// Versi kita (bukan bagian Filee resmi): memakai Word, Excel, dan PowerPoint yang terpasang di PC untuk dokumen Office,
// supaya tata letaknya sama dengan "Save as PDF" di Office dan format lama (DOC, XLS, PPT) tidak butuh LibreOffice.
//
// Aturannya:
//  * File asli tidak pernah dibuka. Office menerima salinan di folder kerja, lalu hasilnya dipindah ke tujuan.
//  * Makro dimatikan. Tautan ke internet atau komputer lain (gambar, template) diputus di salinan itu.
//  * Office berjalan tanpa jendela, satu file pada satu waktu. Dialog yang muncul di sana ditutup (DialogCloser), dan
//    Office yang macet dihentikan sesudah batas waktu.
//  * Word, Excel, dan PowerPoint yang sedang dipakai pengguna tidak pernah ditutup.
//  * Kalau Office menolak sebuah file, cara bawaan Filee yang mengerjakannya (UseBuiltInAsync).
//
// Hanya aktif di Filee.exe dan filee-cli.exe. Uji bawaan Filee memeriksa jalur resminya, jadi di sana mesin ini mati
// kecuali FILEE_OFFICE=1. FILEE_OFFICE=0 mematikannya di mana saja.

using System.IO.Compression;
using System.Runtime.InteropServices;
using System.Runtime.Versioning;
using System.Text;
using System.Xml.Linq;
using Filee.Core.Conversion;
using Filee.Core.Formats;
using Filee.Core.Presets;
using Filee.Engines.Infrastructure;
using Microsoft.Extensions.Logging;
using Microsoft.Extensions.Logging.Abstractions;

namespace Filee.Engines.Office;

/// <summary>Word, Excel and PowerPoint installed on this PC, driven without a window.</summary>
/// <param name="env">For the built-in engines that take over a file Office refuses; without it such a file fails.</param>
public sealed partial class MicrosoftOfficeConverter(EngineEnvironment? env = null, ILogger? logger = null) : IConverter
{
    /// <summary>"1" turns the engine on in any program, "0" turns it off.</summary>
    public const string SwitchVariable = "FILEE_OFFICE";

    /// <summary>"1": PDF → DOCX is done by Word instead of Filee's own reader (the "Kirim ke" menu sets it).</summary>
    public const string PdfVariable = "FILEE_OFFICE_PDF";

    private const int WordPdf = 17;
    private const int ForceDisableMacros = 3;

    /// <summary>Given instead of a password, so that Office fails rather than asks. Excel takes at most 15 characters.</summary>
    private const string WrongPassword = "filee";


    private static readonly string[] WordSources = ["doc", "dot", "docx", "docm", "dotx", "dotm", "rtf", "odt"];
    private static readonly string[] ExcelSources = ["xls", "xlt", "xlsx", "xlsm", "xltx", "xlsb", "ods"];
    private static readonly string[] PowerPointSources = ["ppt", "pptx", "pptm", "potx", "potm", "ppsx", "ppsm", "odp"];

    /// <summary>Format numbers of the applications' SaveAs.</summary>
    private static readonly Dictionary<string, int> WordFormats = new() { ["docx"] = 16, ["doc"] = 0, ["rtf"] = 6, ["odt"] = 23 };
    private static readonly Dictionary<string, int> ExcelFormats = new() { ["xlsx"] = 51, ["xls"] = 56, ["ods"] = 60 };
    private static readonly Dictionary<string, int> PowerPointFormats = new() { ["pdf"] = 32, ["pptx"] = 24, ["ppt"] = 1, ["odp"] = 35 };

    private readonly ILogger _logger = logger ?? NullLogger.Instance;
    private IReadOnlyList<ConversionEdge>? _edges;

    /// <summary>How long one file may take. Tests shorten it.</summary>
    internal TimeSpan Limit { get; init; } = TimeSpan.FromMinutes(5);

    /// <summary>On in any program, for this engine's own tests.</summary>
    internal bool AlwaysOn { get; init; }

    public string Id => "msoffice";
    public string DisplayName => "Microsoft Office";
    public int MaxParallelism => 1;

    /// <summary>None while the engine is off: a route planner may look at the edges without asking for the status.</summary>
    public IReadOnlyList<ConversionEdge> Edges => _edges ??=
        AlwaysOn || IsTurnedOn(Environment.GetEnvironmentVariable(SwitchVariable), Environment.ProcessPath)
            ? BuildEdges(IsInstalled, Environment.GetEnvironmentVariable(PdfVariable) == "1")
            : [];

    public EngineStatus GetStatus() =>
        Edges.Count > 0 ? EngineStatus.Available("Word, Excel, PowerPoint") : EngineStatus.Unavailable("engine.reason.not_installed");

    internal static bool IsTurnedOn(string? setting, string? program) => OperatingSystem.IsWindows() && setting switch
    {
        "1" => true,
        "0" => false,
        _ => Path.GetFileNameWithoutExtension(program)?.ToLowerInvariant() is "filee" or "filee-cli",
    };

    private static bool IsInstalled(string application) =>
        OperatingSystem.IsWindows() && Type.GetTypeFromProgID(application + ".Application") is not null;

    /// <summary>
    /// Every edge names its sources: Office is for Office files themselves, never a hop for a web page or an e-book that
    /// another engine turned into DOCX. Cost 0 makes it win over the built-in routes (about 30) wherever it is in the
    /// engine list (at most 9 more).
    /// </summary>
    internal static List<ConversionEdge> BuildEdges(Func<string, bool> installed, bool pdfThroughWord)
    {
        var edges = new List<ConversionEdge>();
        void Add(string application, string[] family, string[] sources, params string[] targets)
        {
            if (!installed(application))
                return;
            foreach (var from in sources)
                foreach (var to in targets)
                    if (from != to)
                        edges.Add(new ConversionEdge(from, to, 0, Sources: family));
        }

        Add("Word", WordSources, WordSources, "pdf");
        Add("Word", WordSources, ["doc", "dot", "rtf", "odt"], "docx");
        Add("Word", WordSources, ["docx", "docm", "doc"], "doc", "rtf", "odt");
        Add("Excel", ExcelSources, ExcelSources, "pdf");
        Add("Excel", ExcelSources, ["xls", "xlt", "xlsb"], "xlsx");
        Add("Excel", ExcelSources, ["xlsx", "xlsm"], "xls");
        Add("PowerPoint", PowerPointSources, PowerPointSources, "pdf");
        Add("PowerPoint", PowerPointSources, ["ppt", "odp"], "pptx");
        Add("PowerPoint", PowerPointSources, ["pptx", "pptm"], "ppt", "odp");
        if (pdfThroughWord)
            Add("Word", ["pdf"], ["pdf"], "docx");
        return edges;
    }

    public async Task<IReadOnlyList<string>> ConvertAsync(ConversionStep step, IProgress<double>? progress, CancellationToken cancellationToken)
    {
        if (!OperatingSystem.IsWindows())
            throw new PlatformNotSupportedException();
        if (IsEncryptedPackage(step.InputPath))
            throw new ConversionRefusedException("Dokumen ini dikunci kata sandi. Buka di Office, hapus sandinya, lalu coba lagi");
        if (step.From == "pdf" && !LooksLikePdf(step.InputPath))
            throw new ConversionRefusedException("PDF ini rusak atau tidak lengkap, jadi tidak bisa diubah ke Word");

        progress?.Report(0.1);
        var folder = Path.Combine(step.WorkDirectory, "office-" + Guid.NewGuid().ToString("N")[..8]);
        Directory.CreateDirectory(folder);
        var input = Path.Combine(folder, SafeName(step.InputPath, step.From, folder.Length));
        File.Copy(step.InputPath, input);
        File.SetAttributes(input, FileAttributes.Normal);
        if (CutRemoteLinks(input))
            _logger.LogInformation("{File}: links to other computers were cut in the copy for Office", step.InputPath);
        Directory.CreateDirectory(Path.Combine(folder, "hasil"));
        var produced = Path.Combine(folder, "hasil", Path.GetFileNameWithoutExtension(input) + "." + step.To);

        try
        {
            await RunOnOwnThreadAsync(step, input, produced, cancellationToken);
            if (!File.Exists(produced) || new FileInfo(produced).Length == 0)
                throw new ConversionRefusedException("Microsoft Office tidak menghasilkan file");
        }
        catch (Exception e) when (e is not OperationCanceledException)
        {
            _logger.LogWarning("{File}: Office failed, trying the built-in engines: {Message}", step.InputPath, e.Message);
            if (await UseBuiltInAsync(step, input, cancellationToken) is not { } other)
                throw;
            produced = other;
            step.Notice?.Invoke("Office tidak bisa membuka file ini, jadi dikerjakan cara bawaan Filee. Periksa tampilannya");
        }
        if (OfficeMacros.In(step.InputPath))
            step.Notice?.Invoke("notice.macros_not_run");

        var target = step.Output.Allocate(step.To);
        if (target is null)
            return [];
        File.Move(produced, target, overwrite: true);
        progress?.Report(1);
        return [target];
    }

    /// <summary>The conversion by Filee's own engines, for a file Office refuses; null when they can't do it either.</summary>
    private async Task<string?> UseBuiltInAsync(ConversionStep step, string input, CancellationToken cancellationToken)
    {
        if (env is null || step.From == "pdf")
            return null;
        try
        {
            var folder = Path.Combine(Path.GetDirectoryName(input)!, "bawaan");
            Directory.CreateDirectory(folder);
            var copy = Path.Combine(folder, Path.GetFileName(input));
            File.Copy(step.InputPath, copy);
            var engines = EngineRegistry.CreateAll(env).Where(c => c is not MicrosoftOfficeConverter).ToList();
            await using var queue = new JobQueue(new ConverterCatalog(engines));
            var preset = new Preset { TargetFormat = step.To };
            preset.Document.PdfA = step.Preset.Document.PdfA;
            var job = new ConversionJob([copy], preset, "bawaan");
            using var limit = CancellationTokenSource.CreateLinkedTokenSource(cancellationToken);
            limit.CancelAfter(Limit);
            using var stop = limit.Token.Register(job.Cancel);
            await queue.RunAsync(job);
            cancellationToken.ThrowIfCancellationRequested();
            return job.State == JobState.Completed ? job.Outputs.SingleOrDefault() : null;
        }
        catch (Exception e) when (!cancellationToken.IsCancellationRequested)
        {
            _logger.LogWarning("{File}: the built-in engines failed too: {Message}", step.InputPath, e.Message);
            return null;
        }
    }

    /// <summary>Office's objects live on a thread of their own (STA), which also holds the one-at-a-time lock.</summary>
    [SupportedOSPlatform("windows")]
    private Task RunOnOwnThreadAsync(ConversionStep step, string input, string produced, CancellationToken cancellationToken)
    {
        var done = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        var thread = new Thread(() =>
        {
            try
            {
                // The app and the command line take turns too: which Office process is ours is told by who started last.
                using var turn = new Mutex(false, @"Local\FileeMicrosoftOffice");
                WaitForTurn(turn, cancellationToken);
                try
                {
                    Convert(step, input, produced, cancellationToken);
                }
                finally
                {
                    // Lets go of the COM objects of Convert, which has returned, so that Office can end.
                    GC.Collect();
                    GC.WaitForPendingFinalizers();
                    turn.ReleaseMutex();
                }
                done.SetResult();
            }
            catch (OperationCanceledException)
            {
                done.TrySetCanceled(cancellationToken);
            }
            catch (Exception e)
            {
                done.TrySetException(e);
            }
        })
        { IsBackground = true, Name = "Microsoft Office" };
        thread.SetApartmentState(ApartmentState.STA);
        thread.Start();
        return done.Task;
    }

    private static void WaitForTurn(Mutex turn, CancellationToken cancellationToken)
    {
        while (true)
        {
            cancellationToken.ThrowIfCancellationRequested();
            try
            {
                if (turn.WaitOne(250))
                    return;
            }
            catch (AbandonedMutexException)
            {
                return; // the other Filee ended in the middle; the turn is ours
            }
        }
    }

    [SupportedOSPlatform("windows")]
    private void Convert(ConversionStep step, string input, string produced, CancellationToken cancellationToken)
    {
        var (application, program) = WordSources.Contains(step.From) || step.From == "pdf" ? ("Word", "WINWORD")
            : ExcelSources.Contains(step.From) ? ("Excel", "EXCEL") : ("PowerPoint", "POWERPNT");
        var before = OfficeProcess.Ids(program);
        dynamic app = Activator.CreateInstance(Type.GetTypeFromProgID(application + ".Application", throwOnError: true)!)!;
        // PowerPoint is one process for everybody: when the user has it open, this is theirs.
        using var guard = new OfficeProcess(OfficeProcess.NewSince(program, before), Limit, acceptDialogs: step.From == "pdf",
            _logger, cancellationToken);
        try
        {
            switch (application)
            {
                case "Word": Word(app, step, input, produced, guard); break;
                case "Excel": Excel(app, step, input, produced, guard); break;
                default: PowerPoint(app, step, input, produced, guard); break;
            }
        }
        catch (Exception e) when (e is COMException or InvalidComObjectException or InvalidCastException)
        {
            cancellationToken.ThrowIfCancellationRequested();
            _logger.LogWarning(e, "{File}: {Application} failed", step.InputPath, application);
            throw guard.TimedOut
                ? new ConversionRefusedException($"{application} tidak selesai dalam {Limit.TotalMinutes:0} menit, jadi dihentikan")
                : new ConversionRefusedException($"{application} tidak bisa membuka atau menyimpan dokumen ini. File mungkin rusak atau dikunci kata sandi",
                    guard.LastDialog ?? e.Message.Trim());
        }
        finally
        {
            guard.Finish(() => Quit(app, application), () => Marshal.FinalReleaseComObject(app));
        }
    }

    [SupportedOSPlatform("windows")]
    private static void Word(dynamic app, ConversionStep step, string input, string produced, OfficeProcess guard)
    {
        var missing = Type.Missing;
        guard.Call(() => app.Visible = false);
        guard.Call(() => app.DisplayAlerts = 0);
        guard.Call(() => app.AutomationSecurity = ForceDisableMacros);
        guard.Call(() => app.Options.UpdateLinksAtOpen = false);
        // The password is ignored by a document without one; with one it fails at once instead of asking.
        dynamic document = guard.Call(() => app.Documents.Open(input, false, true, false, WrongPassword, WrongPassword, false,
            WrongPassword, WrongPassword, 0, missing, false, false, missing, true));
        try
        {
            if (step.To == "pdf")
                guard.Call(() => document.ExportAsFixedFormat(produced, WordPdf, false, 0, 0, 1, 1, 0, true, true, 1, true, true,
                    step.Preset.Document.PdfA));
            else
                guard.Call(() => document.SaveAs2(produced, WordFormats[step.To], missing, missing, false));
        }
        finally
        {
            guard.Try(() => document.Close(0));
        }
    }

    [SupportedOSPlatform("windows")]
    private static void Excel(dynamic app, ConversionStep step, string input, string produced, OfficeProcess guard)
    {
        var missing = Type.Missing;
        guard.Call(() => app.Visible = false);
        guard.Call(() => app.DisplayAlerts = false);
        guard.Call(() => app.AutomationSecurity = ForceDisableMacros);
        guard.Call(() => app.EnableEvents = false);
        guard.Call(() => app.AskToUpdateLinks = false);
        dynamic book = guard.Call(() => app.Workbooks.Open(input, 0, true, missing, WrongPassword, WrongPassword, true,
            missing, missing, false, false, missing, false));
        try
        {
            if (step.To == "pdf")
                guard.Call(() => book.ExportAsFixedFormat(0, produced, 0, true, false));
            else
            {
                guard.Call(() => book.CheckCompatibility = false);
                guard.Call(() => book.SaveAs(produced, ExcelFormats[step.To]));
            }
        }
        finally
        {
            guard.Try(() => book.Close(false));
        }
    }

    [SupportedOSPlatform("windows")]
    private static void PowerPoint(dynamic app, ConversionStep step, string input, string produced, OfficeProcess guard)
    {
        // Their PowerPoint keeps its own settings afterwards.
        int security = guard.Call(() => (int)app.AutomationSecurity);
        int alerts = guard.Call(() => (int)app.DisplayAlerts);
        guard.Call(() => app.AutomationSecurity = ForceDisableMacros);
        guard.Call(() => app.DisplayAlerts = 1);
        try
        {
            // PowerPoint takes a password only behind the file name; a file without one ignores it.
            dynamic show = guard.Call(() => app.Presentations.Open($"{input}::{WrongPassword}::", -1, 0, 0));
            try
            {
                guard.Call(() => show.SaveAs(produced, PowerPointFormats[step.To], -2));
            }
            finally
            {
                guard.Try(() => show.Close());
            }
        }
        finally
        {
            guard.Try(() => app.AutomationSecurity = security);
            guard.Try(() => app.DisplayAlerts = alerts);
        }
    }

    /// <summary>
    /// Ends the Office that was started for this file. A document the user opened meanwhile lands in the same process
    /// (Windows hands it to the running one): then it becomes an ordinary window and stays.
    /// </summary>
    private static bool Quit(dynamic app, string application)
    {
        int open = application switch
        {
            "Word" => app.Documents.Count,
            "Excel" => app.Workbooks.Count,
            _ => app.Presentations.Count,
        };
        if (open > 0)
        {
            if (application == "Word")
                app.DisplayAlerts = -1;
            else if (application == "Excel")
            {
                app.DisplayAlerts = true;
                app.EnableEvents = true;
            }
            app.AutomationSecurity = 1;
            app.Visible = -1;
            return false;
        }
        if (application == "Word")
            app.Quit(0);
        else
            app.Quit();
        return true;
    }

    /// <summary>
    /// The user's file name, because headers and footers can print it, unless the path would be too long: Excel opens
    /// at most 218 characters.
    /// </summary>
    internal static string SafeName(string path, string from, int folderLength)
    {
        var name = FormatRegistry.NameWithoutExtension(path);
        var extension = FormatRegistry.ExtensionOf(path) is { Length: > 0 } own ? own : from;
        // "::" separates PowerPoint's password, and Excel refuses square brackets.
        name = name.Replace('[', '(').Replace(']', ')');
        var room = 195 - folderLength - extension.Length;
        if (name.Length > room)
            name = room > 12 ? name[..room].TrimEnd(' ', '.') : "dokumen";
        return $"{name}.{extension}";
    }

    /// <summary>
    /// A PDF's first line and the pointer to its table of contents at the end. Word opens a file without them as plain
    /// text and "converts" the garbage.
    /// </summary>
    internal static bool LooksLikePdf(string path)
    {
        using var stream = File.OpenRead(path);
        var start = new byte[1024];
        var read = stream.ReadAtLeast(start, start.Length, throwOnEndOfStream: false);
        if (start.AsSpan(0, read).IndexOf("%PDF-"u8) < 0)
            return false;
        var end = new byte[(int)Math.Min(stream.Length, 64 * 1024)];
        stream.Seek(-end.Length, SeekOrigin.End);
        stream.ReadExactly(end);
        return end.AsSpan().IndexOf("startxref"u8) >= 0;
    }

    /// <summary>An Office Open XML file with a password: an OLE file with the stream "EncryptedPackage".</summary>
    internal static bool IsEncryptedPackage(string path)
    {
        using var stream = File.OpenRead(path);
        var head = new byte[8];
        if (stream.ReadAtLeast(head, 8, throwOnEndOfStream: false) < 8 || !head.AsSpan().SequenceEqual((ReadOnlySpan<byte>)[0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1]))
            return false;
        var wanted = Encoding.Unicode.GetBytes("EncryptedPackage");
        var buffer = new byte[1 << 20];
        var kept = 0;
        int read;
        while ((read = stream.Read(buffer, kept, buffer.Length - kept)) > 0)
        {
            var length = kept + read;
            if (buffer.AsSpan(0, length).IndexOf(wanted) >= 0)
                return true;
            kept = Math.Min(wanted.Length - 1, length);
            buffer.AsSpan(length - kept, kept).CopyTo(buffer);
        }
        return false;
    }

    /// <summary>
    /// Points links to a web address or another computer (pictures, an attached template) at a file that doesn't exist,
    /// so Office contacts nobody. They are changed, not removed: Office calls a document with a missing relationship
    /// damaged. Hyperlinks stay, and links to files on this PC stay.
    /// </summary>
    internal static bool CutRemoteLinks(string path)
    {
        XNamespace ns = "http://schemas.openxmlformats.org/package/2006/relationships";
        var changed = false;
        try
        {
            using var zip = ZipFile.Open(path, ZipArchiveMode.Update);
            foreach (var entry in zip.Entries.Where(e => e.FullName.EndsWith(".rels", StringComparison.OrdinalIgnoreCase)).ToList())
            {
                XDocument document;
                using (var stream = entry.Open())
                    document = XDocument.Load(stream, LoadOptions.PreserveWhitespace);
                var remote = document.Root?.Elements(ns + "Relationship")
                    .Where(r => string.Equals((string?)r.Attribute("TargetMode"), "External", StringComparison.OrdinalIgnoreCase)
                                && !((string?)r.Attribute("Type") ?? "").EndsWith("/hyperlink", StringComparison.OrdinalIgnoreCase)
                                && IsRemote((string?)r.Attribute("Target") ?? ""))
                    .ToList() ?? [];
                if (remote.Count == 0)
                    continue;
                foreach (var relationship in remote)
                    relationship.SetAttributeValue("Target", "file:///C:/filee-tautan-diputus");
                using (var stream = entry.Open())
                {
                    stream.SetLength(0);
                    document.Save(stream, SaveOptions.DisableFormatting);
                }
                changed = true;
            }
        }
        catch (Exception e) when (e is InvalidDataException or System.Xml.XmlException)
        {
            return changed; // not a package (DOC, RTF), or one Office will call damaged itself
        }
        return changed;
    }

    internal static bool IsRemote(string target)
    {
        var value = Uri.UnescapeDataString(target.Trim()).Replace('\\', '/');
        if (value.StartsWith("file:", StringComparison.OrdinalIgnoreCase))
        {
            value = value[5..];
            // file:///C:/x is this PC, file://server/x and file://///server/x are not.
            var path = value.TrimStart('/');
            return !(path.Length > 1 && char.IsAsciiLetter(path[0]) && path[1] is ':' or '|') && value.StartsWith("//", StringComparison.Ordinal);
        }
        if (value.StartsWith("//", StringComparison.Ordinal))
            return true;
        var colon = value.IndexOf(':');
        return colon > 1 && value[..colon].All(c => char.IsAsciiLetterOrDigit(c) || c is '+' or '-' or '.');
    }
}
