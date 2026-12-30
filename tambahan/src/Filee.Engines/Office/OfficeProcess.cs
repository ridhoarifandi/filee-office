// Versi kita (bukan bagian Filee resmi): menjaga proses Office yang dinyalakan MicrosoftOfficeConverter. Mengulang
// panggilan yang ditolak karena Office sedang sibuk, menutup dialog yang tidak akan pernah dilihat pengguna, dan
// menghentikan Office yang macet. Proses yang dipakai pengguna tidak disentuh.

using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Runtime.Versioning;
using System.Text;
using Microsoft.Extensions.Logging;

namespace Filee.Engines.Office;

/// <summary>Watches one Office process while it converts a file.</summary>
[SupportedOSPlatform("windows")]
internal sealed partial class OfficeProcess : IDisposable
{
    private const int CallRejected = unchecked((int)0x80010001);
    private const int RetryLater = unchecked((int)0x8001010A);
    private const uint WmClose = 0x0010;
    private const uint WmCommand = 0x0111;
    private const int Ok = 1, Cancel = 2, No = 7;

    private readonly int? _id;
    private readonly bool _acceptDialogs;
    private readonly ILogger _logger;
    private readonly CancellationToken _cancellation;
    private readonly CancellationTokenSource _deadline;
    private readonly CancellationTokenRegistration _stop;
    private readonly Timer _watch;

    /// <param name="id">The process started for this file, or null when it is the user's own.</param>
    /// <param name="acceptDialogs">Answer a dialog with OK (Word's "this PDF will be converted") instead of No or Cancel.</param>
    public OfficeProcess(int? id, TimeSpan limit, bool acceptDialogs, ILogger logger, CancellationToken cancellation)
    {
        _id = id;
        _acceptDialogs = acceptDialogs;
        _logger = logger;
        _cancellation = cancellation;
        _deadline = CancellationTokenSource.CreateLinkedTokenSource(cancellation);
        _deadline.CancelAfter(limit);
        _stop = _deadline.Token.Register(Kill);
        _watch = new Timer(_ => CloseDialogs(), null, 300, 300);
    }

    public bool TimedOut => _deadline.IsCancellationRequested && !_cancellation.IsCancellationRequested;

    /// <summary>The text of the last dialog that was closed: usually the reason a file failed.</summary>
    public string? LastDialog { get; private set; }

    public static HashSet<int> Ids(string program)
    {
        var processes = Process.GetProcessesByName(program);
        try
        {
            return [.. processes.Select(p => p.Id)];
        }
        finally
        {
            foreach (var process in processes)
                process.Dispose();
        }
    }

    /// <summary>The one process that wasn't there before; null when there is none or it can't be told which.</summary>
    public static int? NewSince(string program, HashSet<int> before) =>
        Ids(program).Except(before).Where(id => !HasUserWindow(id)).ToList() is [var only] ? only : null;

    /// <summary>Calls Office, again and again while it says that it is busy (a rejected call did nothing).</summary>
    public T Call<T>(Func<T> call)
    {
        while (true)
        {
            _cancellation.ThrowIfCancellationRequested();
            try
            {
                return call();
            }
            catch (COMException e) when (e.HResult is CallRejected or RetryLater && !_deadline.IsCancellationRequested)
            {
                Thread.Sleep(200);
            }
        }
    }

    public void Call(Action call) => Call(() => { call(); return true; });

    /// <summary>Tidying up: a failure here must not hide the conversion's own result.</summary>
    public void Try(Action call)
    {
        try
        {
            Call(call);
        }
        catch (Exception e) when (e is COMException or InvalidComObjectException or OperationCanceledException)
        {
            _logger.LogInformation("Office tidy-up: {Message}", e.Message);
        }
    }

    /// <summary>Quits the Office started for this file, and makes sure that it is gone.</summary>
    /// <param name="quit">Asks Office to end; false when it holds a document of the user's and stays.</param>
    /// <param name="release">Lets go of the application object. Excel ends only when nobody holds any of its objects.</param>
    public void Finish(Func<bool> quit, Action release)
    {
        var ending = true;
        if (_id is not null)
            Try(() => ending = quit());
        release();
        GC.Collect();
        GC.WaitForPendingFinalizers();
        if (_id is not { } id || !ending)
            return;
        try
        {
            using var process = Process.GetProcessById(id);
            if (!process.WaitForExit(8000))
                Kill();
        }
        catch (ArgumentException)
        {
            // gone already
        }
    }

    private void Kill()
    {
        if (_id is not { } id || HasUserWindow(id))
            return;
        try
        {
            using var process = Process.GetProcessById(id);
            process.Kill();
            _logger.LogWarning("Stopped the Office process {Id} started for a conversion", id);
        }
        catch (Exception e) when (e is ArgumentException or InvalidOperationException or System.ComponentModel.Win32Exception)
        {
            // ended by itself
        }
    }

    private void CloseDialogs()
    {
        if (_id is not { } id)
            return;
        foreach (var (window, kind) in Windows(id).Where(w => IsWindowVisible(w.Window)))
        {
            if (kind == "#32770")
            {
                var text = new StringBuilder();
                var buttons = new HashSet<int>();
                EnumChildWindows(window, (child, _) =>
                {
                    if (ClassOf(child) == "Button")
                        buttons.Add(GetDlgCtrlID(child));
                    else if (TextOf(child) is { Length: > 8 } line)
                        text.Append(line).Append(' ');
                    return true;
                }, 0);
                LastDialog = text.ToString().Trim();
                int[] order = _acceptDialogs ? [Ok, Cancel, No] : [Cancel, No, Ok];
                PostMessage(window, WmCommand, order.FirstOrDefault(buttons.Contains, Cancel), 0);
            }
            else if (kind == "NUIDialog" || kind.StartsWith("bosa_sdm", StringComparison.Ordinal))
            {
                LastDialog = TextOf(window);
                PostMessage(window, WmClose, 0, 0);
            }
            else
            {
                continue;
            }
            _logger.LogInformation("Closed a dialog of Office: {Text}", LastDialog);
        }
    }

    /// <summary>A window the user can see that isn't a dialog: they are working in this process.</summary>
    private static bool HasUserWindow(int id) =>
        Windows(id).Any(w => w.Kind is "OpusApp" or "XLMAIN" or "PPTFrameClass" && IsWindowVisible(w.Window));

    private static List<(nint Window, string Kind)> Windows(int id)
    {
        var found = new List<(nint, string)>();
        EnumWindows((window, _) =>
        {
            GetWindowThreadProcessId(window, out var owner);
            if (owner == id)
                found.Add((window, ClassOf(window)));
            return true;
        }, 0);
        return found;
    }

    private static string ClassOf(nint window)
    {
        var text = new char[256];
        return new string(text, 0, GetClassName(window, text, text.Length));
    }

    private static string TextOf(nint window)
    {
        var text = new char[1024];
        return new string(text, 0, GetWindowText(window, text, text.Length));
    }

    public void Dispose()
    {
        using (var stopped = new ManualResetEvent(false))
        {
            if (_watch.Dispose(stopped))
                stopped.WaitOne(2000);
        }
        _stop.Dispose();
        _deadline.Dispose();
    }

    private delegate bool EnumProc(nint window, nint parameter);

    [DllImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool EnumWindows(EnumProc callback, nint parameter);

    [DllImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool EnumChildWindows(nint parent, EnumProc callback, nint parameter);

    [DllImport("user32.dll")]
    private static extern uint GetWindowThreadProcessId(nint window, out int processId);

    [DllImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool IsWindowVisible(nint window);

    [DllImport("user32.dll")]
    private static extern int GetDlgCtrlID(nint window);

    [DllImport("user32.dll", CharSet = CharSet.Unicode)]
    private static extern int GetClassName(nint window, [Out] char[] text, int size);

    [DllImport("user32.dll", CharSet = CharSet.Unicode)]
    private static extern int GetWindowText(nint window, [Out] char[] text, int size);

    [DllImport("user32.dll", CharSet = CharSet.Unicode)]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool PostMessage(nint window, uint message, nint wide, nint @long);
}
