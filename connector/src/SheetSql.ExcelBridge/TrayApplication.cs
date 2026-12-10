using Microsoft.Win32;
using System.Drawing;
using System.Windows.Forms;

namespace SheetSql.ExcelBridge;

public sealed class TrayApplication : IDisposable
{
    private const string StartupKeyPath = @"Software\Microsoft\Windows\CurrentVersion\Run";
    private const string StartupValueName = "SheetSQL Excel Bridge";

    private readonly PairingService _pairing;
    private readonly Action _requestShutdown;
    private readonly Thread _uiThread;
    private readonly TaskCompletionSource<SynchronizationContext> _ready =
        new(TaskCreationOptions.RunContinuationsAsynchronously);
    private SynchronizationContext? _uiContext;
    private ApplicationContext? _applicationContext;
    private NotifyIcon? _notifyIcon;
    private Icon? _applicationIcon;
    private ToolStripMenuItem? _statusItem;
    private ToolStripMenuItem? _copyCodeItem;
    private ToolStripMenuItem? _startupItem;
    private bool _isRunning;
    private int _disposed;

    public TrayApplication(PairingService pairing, Action requestShutdown)
    {
        ArgumentNullException.ThrowIfNull(pairing);
        ArgumentNullException.ThrowIfNull(requestShutdown);

        _pairing = pairing;
        _requestShutdown = requestShutdown;
        _uiThread = new Thread(RunMessageLoop)
        {
            IsBackground = false,
            Name = "SheetSQL tray"
        };
        _uiThread.SetApartmentState(ApartmentState.STA);
        _uiThread.Start();

        if (!_ready.Task.Wait(TimeSpan.FromSeconds(10)))
        {
            throw new TimeoutException("The SheetSQL tray icon did not start in time.");
        }

        _uiContext = _ready.Task.GetAwaiter().GetResult();
    }

    public void MarkRunning()
    {
        Post(() =>
        {
            _isRunning = true;
            UpdateMenuState();
        });
    }

    public void ShowStartupError(Exception exception)
    {
        ArgumentNullException.ThrowIfNull(exception);
        using var shown = new ManualResetEventSlim();
        Post(() =>
        {
            try
            {
                MessageBox.Show(
                    $"The SheetSQL Excel Bridge could not start.\n\n{exception.Message}",
                    "SheetSQL Excel Bridge",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error);
            }
            finally
            {
                shown.Set();
            }
        });
        shown.Wait(TimeSpan.FromSeconds(30));
    }

    public void Dispose()
    {
        if (Interlocked.Exchange(ref _disposed, 1) != 0)
        {
            return;
        }

        Post(() => _applicationContext?.ExitThread());
        if (Thread.CurrentThread != _uiThread)
        {
            _uiThread.Join(TimeSpan.FromSeconds(5));
        }
    }

    private void RunMessageLoop()
    {
        try
        {
            Application.SetHighDpiMode(HighDpiMode.SystemAware);
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);

            var synchronizationContext = new WindowsFormsSynchronizationContext();
            SynchronizationContext.SetSynchronizationContext(synchronizationContext);
            _applicationContext = new ApplicationContext();

            var menu = BuildMenu();
            _applicationIcon = Icon.ExtractAssociatedIcon(Application.ExecutablePath);
            _notifyIcon = new NotifyIcon
            {
                ContextMenuStrip = menu,
                Icon = _applicationIcon ?? SystemIcons.Application,
                Text = "SheetSQL Excel Bridge — starting",
                Visible = true
            };
            _notifyIcon.DoubleClick += (_, _) => ShowStatus();

            _ready.TrySetResult(synchronizationContext);
            Application.Run(_applicationContext);

            _notifyIcon.Visible = false;
            _notifyIcon.Dispose();
            _applicationIcon?.Dispose();
            _applicationIcon = null;
            menu.Dispose();
            synchronizationContext.Dispose();
        }
        catch (Exception exception)
        {
            if (!_ready.TrySetException(exception))
            {
                MessageBox.Show(
                    $"The SheetSQL tray icon stopped unexpectedly.\n\n{exception.Message}",
                    "SheetSQL Excel Bridge",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error);
            }
        }
    }

    private ContextMenuStrip BuildMenu()
    {
        var menu = new ContextMenuStrip();
        menu.Items.Add(new ToolStripMenuItem("SheetSQL Excel Bridge") { Enabled = false });

        _statusItem = new ToolStripMenuItem { Enabled = false };
        menu.Items.Add(_statusItem);
        menu.Items.Add(new ToolStripMenuItem("Show status…", null, (_, _) => ShowStatus()));

        _copyCodeItem = new ToolStripMenuItem("Copy fallback pairing code", null, (_, _) => CopyPairingCode());
        menu.Items.Add(_copyCodeItem);
        menu.Items.Add(new ToolStripSeparator());

        _startupItem = new ToolStripMenuItem("Start with Windows", null, (_, _) => ToggleStartup());
        menu.Items.Add(_startupItem);
        menu.Items.Add(new ToolStripSeparator());
        menu.Items.Add(new ToolStripMenuItem("Exit", null, (_, _) => _requestShutdown()));

        menu.Opening += (_, _) => UpdateMenuState();
        UpdateMenuState();
        return menu;
    }

    private void UpdateMenuState()
    {
        if (_statusItem is null || _copyCodeItem is null || _startupItem is null)
        {
            return;
        }

        var sessionCount = _pairing.ActiveSessionCount;
        _statusItem.Text = _isRunning
            ? $"Running — {sessionCount} browser session{(sessionCount == 1 ? string.Empty : "s")}"
            : "Starting…";
        _copyCodeItem.Enabled = DateTimeOffset.UtcNow < _pairing.PairingExpiresAt;
        _startupItem.Checked = IsStartupEnabled();

        if (_notifyIcon is not null)
        {
            _notifyIcon.Text = _isRunning
                ? "SheetSQL Excel Bridge — running"
                : "SheetSQL Excel Bridge — starting";
        }
    }

    private void ShowStatus()
    {
        var sessionCount = _pairing.ActiveSessionCount;
        var fallbackStatus = DateTimeOffset.UtcNow < _pairing.PairingExpiresAt
            ? $"available until {_pairing.PairingExpiresAt.ToLocalTime():g}"
            : "expired";
        MessageBox.Show(
            $"Status: {(_isRunning ? "Running" : "Starting")}\n" +
            $"Address: http://127.0.0.1:{BridgeProtocol.Port}\n" +
            $"Browser sessions: {sessionCount}\n" +
            $"Fallback pairing code: {fallbackStatus}\n\n" +
            "The bridge reads and writes open Excel workbooks after you approve access.",
            $"SheetSQL Excel Bridge {BridgeProtocol.ConnectorVersion}",
            MessageBoxButtons.OK,
            MessageBoxIcon.Information);
    }

    private void CopyPairingCode()
    {
        if (DateTimeOffset.UtcNow >= _pairing.PairingExpiresAt)
        {
            MessageBox.Show(
                "The fallback pairing code has expired. Restart the bridge only if you need the fallback flow; normal browser approval remains available.",
                "SheetSQL Excel Bridge",
                MessageBoxButtons.OK,
                MessageBoxIcon.Information);
            return;
        }

        try
        {
            Clipboard.SetText(_pairing.PairingCode);
        }
        catch (System.Runtime.InteropServices.ExternalException exception)
        {
            MessageBox.Show(
                $"Windows could not copy the code to the clipboard.\n\n{exception.Message}",
                "SheetSQL Excel Bridge",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error);
        }
    }

    private void ToggleStartup()
    {
        if (_startupItem is null)
        {
            return;
        }

        try
        {
            SetStartupEnabled(!IsStartupEnabled());
            _startupItem.Checked = IsStartupEnabled();
        }
        catch (Exception exception) when (exception is UnauthorizedAccessException or IOException or System.Security.SecurityException)
        {
            MessageBox.Show(
                $"Windows could not update the start-at-login setting.\n\n{exception.Message}",
                "SheetSQL Excel Bridge",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error);
            _startupItem.Checked = IsStartupEnabled();
        }
    }

    private static bool IsStartupEnabled()
    {
        try
        {
            using var key = Registry.CurrentUser.OpenSubKey(StartupKeyPath, writable: false);
            return string.Equals(key?.GetValue(StartupValueName) as string, StartupCommand(), StringComparison.Ordinal);
        }
        catch (Exception exception) when (exception is UnauthorizedAccessException or IOException or System.Security.SecurityException)
        {
            return false;
        }
    }

    private static void SetStartupEnabled(bool enabled)
    {
        using var key = Registry.CurrentUser.CreateSubKey(StartupKeyPath, writable: true)
            ?? throw new IOException("The current-user startup registry key is unavailable.");
        if (enabled)
        {
            key.SetValue(StartupValueName, StartupCommand(), RegistryValueKind.String);
        }
        else
        {
            key.DeleteValue(StartupValueName, throwOnMissingValue: false);
        }
    }

    private static string StartupCommand()
    {
        var executablePath = Environment.ProcessPath;
        if (string.IsNullOrWhiteSpace(executablePath))
        {
            throw new IOException("The bridge executable path is unavailable.");
        }

        return $"\"{executablePath}\"";
    }

    private void Post(Action action)
    {
        var context = _uiContext;
        if (context is null)
        {
            return;
        }

        context.Post(_ => action(), null);
    }
}
