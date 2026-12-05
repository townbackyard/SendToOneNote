using System.Diagnostics;
using System.IO;
using System.Windows;
using H.NotifyIcon;
using H.NotifyIcon.Core;
using SendToOneNote.Core.Auth;
using SendToOneNote.Core.Backends;
using SendToOneNote.Core.Desktop;
using SendToOneNote.Core.OneNote;
using SendToOneNote.Core.Storage;
using SendToOneNote.Core.Watch;
using SendToOneNote.Logging;

namespace SendToOneNote;

public sealed class TrayContext : IDisposable
{
    private readonly JsonFileStore _store = new();
    private readonly FileLog _log;
    private readonly StaComWorker _comWorker = new();
    private TaskbarIcon? _icon;
    // Owned here: the HICON must outlive the TaskbarIcon that displays it.
    private System.Drawing.Icon? _trayIcon;
    private DropFolderWatcher? _watcher;
    // Null in desktop-OneNote mode — nothing to sign in to, so no "Sign in again" menu item.
    private MsalTokenProvider? _tokens;
    private IOneNoteBackend? _backend;
    private SavePipeline? _pipeline;
    private string? _lastUrl;

    public TrayContext() => _log = new FileLog(Path.Combine(_store.RootDir, "logs"));

    public void Run()
    {
        var settings = _store.LoadSettings();
        BackendChoice choice;
        try
        {
            choice = BackendSelector.Choose(settings.Backend,
                () => _comWorker.RunAsync(() => DesktopOneNoteProbe.IsAvailable()).GetAwaiter().GetResult());
        }
        catch (InvalidOperationException ex)
        {
            MessageBox.Show(ex.Message, "SendToOneNote");
            Application.Current.Shutdown();
            return;
        }
        _log.Info($"Backend: {choice.Kind} — {choice.Reason}");

        ITokenProvider? tokens = null;
        if (choice.Kind == BackendKind.Desktop)
        {
            _backend = new DesktopOneNoteBackend(_comWorker);
        }
        else
        {
            _tokens = new MsalTokenProvider(_store.RootDir, settings.ClientIdOverride);
            tokens = _tokens;
            _backend = new GraphBackend(new OneNoteClient(_tokens));
        }

        if (settings.DropFolder is null)
        {
            var first = new FirstRunWindow(tokens, settings);
            first.ShowDialog();
            if (!first.Completed) { Application.Current.Shutdown(); return; }
            _store.SaveSettings(settings);
        }

        _pipeline = new SavePipeline(_store, _backend, _log);
        _pipeline.Saved += (msg, url) => Notify("SendToOneNote", msg, url, NotificationIcon.Info);
        _pipeline.Failed += msg => Notify("SendToOneNote — failed", msg, null, NotificationIcon.Error);

        _watcher = new DropFolderWatcher(settings.DropFolder!);
        _watcher.EmlReady += p => _ = _pipeline.HandleEmlAsync(p);
        _watcher.NonEmlIgnored += p =>
        {
            _log.Info($"Ignored non-eml: {p}");
            if (IgnoredFileNotice.For(p) is { } notice) Notify("SendToOneNote — not saved", notice, null);
        };
        _watcher.WatchError += msg => { _log.Error(msg); Notify("SendToOneNote — problem", msg, null); };
        _watcher.Start();

        _trayIcon = AppIcon.LoadForTray();
        _icon = new TaskbarIcon
        {
            ToolTipText = (choice.Kind == BackendKind.Desktop
                ? "SendToOneNote — desktop OneNote"
                : "SendToOneNote — cloud (Graph)") + AppIcon.TooltipSuffix,
            Icon = _trayIcon
        };
        // Subscribe once — the handler always opens whatever page the most recent
        // notification pointed at (null means the last toast carried no page URL).
        _icon.TrayBalloonTipClicked += (_, _) =>
        {
            if (_lastUrl is { } url)
                Process.Start(new ProcessStartInfo(url) { UseShellExecute = true });
        };

        void OpenDropFolder() =>
            Process.Start(new ProcessStartInfo("explorer.exe", $"\"{settings.DropFolder}\"") { UseShellExecute = true });
        // Single left-click is the default action; the context menu stays on right-click.
        _icon.TrayLeftMouseUp += (_, _) => OpenDropFolder();

        var menu = new System.Windows.Controls.ContextMenu();
        AddItem(menu, "Open drop folder", OpenDropFolder);
        if (_tokens is { } signIn)
        {
            AddItem(menu, "Sign in again", async () =>
            {
                try { await signIn.GetAccessTokenAsync(interactiveAllowed: true); }
                catch (Exception ex)
                {
                    _log.Error("Interactive sign-in failed", ex);
                    Notify("SendToOneNote — sign-in failed", ex.Message, null);
                }
            });
        }
        AddItem(menu, "Exit", () => Application.Current.Shutdown());
        _icon.ContextMenu = menu;
        // Creates the native notification-area icon. Without this the icon never
        // appears and ShowNotification throws "TrayIcon is not created".
        _icon.ForceCreate();
        _log.Info("Started");
    }

    private static void AddItem(System.Windows.Controls.ContextMenu menu, string header, Action act)
    {
        var mi = new System.Windows.Controls.MenuItem { Header = header };
        mi.Click += (_, _) => act();
        menu.Items.Add(mi);
    }

    private void Notify(string title, string message, string? url, NotificationIcon icon = NotificationIcon.Warning)
    {
        // A toast is a courtesy — a notification failure must never propagate
        // into whatever pipeline path asked for it.
        try
        {
            Application.Current.Dispatcher.Invoke(() =>
            {
                _lastUrl = url;
                _icon?.ShowNotification(title, message, icon);
            });
        }
        catch (Exception ex) { _log.Error($"Toast failed: {title} — {message}", ex); }
    }

    public void Dispose()
    {
        _icon?.Dispose();
        _trayIcon?.Dispose();
        _watcher?.Dispose();
        _comWorker.Dispose();
        _tokens = null;
    }

    private static readonly Lazy<FileLog> StaticLog = new(() => new FileLog(Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData),
        "SendToOneNote", "logs")));

    /// <summary>
    /// Best-effort logging for global exception handlers that run outside any
    /// TrayContext instance (or before one exists). Never throws.
    /// </summary>
    public static void TryLogStatic(string msg, Exception? ex)
    {
        try { StaticLog.Value.Error(msg, ex); }
        catch { /* never throw from a global exception handler */ }
    }
}
