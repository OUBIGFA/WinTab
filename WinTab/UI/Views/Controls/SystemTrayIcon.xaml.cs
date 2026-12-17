using System;
using System.Drawing;
using System.Windows;
using System.Windows.Controls;
using Hardcodet.Wpf.TaskbarNotification;
using WinTab.Helpers;
using WinTab.Hooks;
using WinTab.Managers;
using WinTab.UI.Localization;

namespace WinTab.UI.Views.Controls;

internal interface ITrayIconSurface : IDisposable
{
    string ToolTipText { set; }
    void ShowBalloonTip(string title, string message, BalloonIcon symbol);
}

/// <summary>
/// Creates the underlying tray icon only while visible and disposes it when hidden.
/// Hardcodet.NotifyIcon.Wpf recreates its Win32 icon on every TaskbarCreated broadcast
/// without checking Visibility, so merely collapsing it lets Explorer restarts resurrect it.
/// </summary>
internal sealed class TrayIconHost : IDisposable
{
    private readonly Func<ITrayIconSurface> _createSurface;
    private readonly Action? _beforeHide;
    private ITrayIconSurface? _surface;
    private string _toolTipText = string.Empty;
    private bool _disposed;

    public TrayIconHost(Func<ITrayIconSurface> createSurface, Action? beforeHide = null)
    {
        _createSurface = createSurface;
        _beforeHide = beforeHide;
    }

    public bool IsActive => _surface != null;

    public void SetVisible(bool visible)
    {
        if (_disposed)
            return;

        if (visible)
        {
            if (_surface != null)
                return;
            _surface = _createSurface();
            _surface.ToolTipText = _toolTipText;
            return;
        }

        DestroySurface();
    }

    public void SetToolTipText(string text)
    {
        _toolTipText = text;
        if (_surface != null)
            _surface.ToolTipText = text;
    }

    public bool TryShowBalloonTip(string title, string message, BalloonIcon symbol)
    {
        if (_disposed || _surface == null)
            return false;
        _surface.ShowBalloonTip(title, message, symbol);
        return true;
    }

    public void Dispose()
    {
        if (_disposed)
            return;
        _disposed = true;
        DestroySurface();
    }

    private void DestroySurface()
    {
        var surface = _surface;
        if (surface == null)
            return;
        _surface = null;
        _beforeHide?.Invoke();
        surface.Dispose();
    }
}

public partial class SystemTrayIcon : UserControl, IDisposable
{
    private readonly HookManager _hookManager;
    private readonly Action _showWindowAction;
    private readonly Action _exitAction;
    private readonly ContextMenu _contextMenu;
    private readonly Icon? _icon;
    private readonly TrayIconHost _trayHost;
    private bool _disposed;

    /// <summary>
    /// Startup lives in the registry, not in <see cref="SettingsManager"/>, so it is the only
    /// tray change the main window cannot learn about from <see cref="SettingsManager.StaticPropertyChanged"/>.
    /// </summary>
    public event EventHandler? StartupChanged;

    public SystemTrayIcon(HookManager hookManager, Action showWindowAction, Action exitAction)
    {
        InitializeComponent();

        _hookManager = hookManager;
        _showWindowAction = showWindowAction;
        _exitAction = exitAction;
        _contextMenu = TrayContextMenu;
        // Detach from the UserControl so TaskbarIcon can own and release the shared menu cleanly.
        ContextMenu = null;
        _icon = Helper.GetIcon();
        _trayHost = new TrayIconHost(
            () => new NativeTrayIconSurface(_icon, _contextMenu, OnNotifyIconDoubleClick),
            () => _contextMenu.IsOpen = false);

        ApplyLanguage();

        OpenSettingsMenu.Click += (_, _) => _showWindowAction();
        WindowHookMenu.Click += (_, _) => _hookManager.SetWindowHook(WindowHookMenu.IsChecked);
        ReuseTabsMenu.Click += (_, _) => _hookManager.SetReuseTabs(ReuseTabsMenu.IsChecked);
        DoubleClickCloseMenu.Click += (_, _) => _hookManager.SetDoubleClickClose(DoubleClickCloseMenu.IsChecked);
        MiddleClickForegroundMenu.Click += (_, _) => _hookManager.SetMiddleClickForeground(MiddleClickForegroundMenu.IsChecked);
        DoubleClickEmptyAreaMenu.Click += (_, _) => _hookManager.SetDoubleClickEmptyArea(DoubleClickEmptyAreaMenu.IsChecked);
        WheelSwitchMenu.Click += (_, _) => _hookManager.SetWheelSwitch(WheelSwitchMenu.IsChecked);
        RestoreGroupMenu.Click += async (_, _) => await _hookManager.ExecuteSessionCommandAsync(true);
        ReopenTabMenu.Click += async (_, _) => await _hookManager.ExecuteSessionCommandAsync(false);
        RecordClosedTabsMenu.Click += (_, _) => _hookManager.SetReopenClosedTab(RecordClosedTabsMenu.IsChecked);
        _hookManager.SessionCommandFinished += SessionCommandFinished;
        StartupMenu.Click += StartupMenu_Click;
        AutoUpdateMenu.Click += (_, _) => SettingsManager.AutoUpdate = AutoUpdateMenu.IsChecked;
        ShowTrayIconMenu.Click += (_, _) => SettingsManager.ShowTrayIcon = ShowTrayIconMenu.IsChecked;
        CheckUpdatesMenu.Click += (_, _) => UpdateManager.CheckForUpdates();
        ExitMenu.Click += (_, _) => _exitAction();

        _hookManager.StateChanged += RefreshState;
        _hookManager.ShellInitialized += RefreshState;
        RefreshState();
    }

    public void ApplyLanguage()
    {
        _trayHost.SetToolTipText(UiStrings.TrayTooltip);
        OpenSettingsMenu.Header = UiStrings.TrayOpen;
        WindowHookMenu.Header = UiStrings.TrayWindowHook;
        ReuseTabsMenu.Header = UiStrings.TrayReuseTabs;
        DoubleClickCloseMenu.Header = UiStrings.TrayDoubleClickClose;
        MiddleClickForegroundMenu.Header = UiStrings.TrayMiddleClickForeground;
        DoubleClickEmptyAreaMenu.Header = UiStrings.DoubleClickEmptyAreaTitle;
        WheelSwitchMenu.Header = UiStrings.TrayWheelSwitch;
        RestoreGroupMenu.Header = UiStrings.RestoreGroupCommand;
        ReopenTabMenu.Header = UiStrings.ReopenTabCommand;
        RecordClosedTabsMenu.Header = UiStrings.RecordClosedTabs;
        RecordClosedTabsMenu.ToolTip = UiStrings.RecordClosedTabsHint;
        StartupMenu.Header = UiStrings.TrayStartup;
        AutoUpdateMenu.Header = UiStrings.TrayAutoUpdate;
        ShowTrayIconMenu.Header = UiStrings.TrayShowTrayIcon;
        CheckUpdatesMenu.Header = UiStrings.TrayCheckUpdates;
        ExitMenu.Header = UiStrings.TrayExit;
    }

    public void RefreshState()
    {
        if (_disposed)
            return;

        WindowHookMenu.IsChecked = SettingsManager.IsWindowHookActive;
        ReuseTabsMenu.IsChecked = SettingsManager.ReuseTabs;
        DoubleClickCloseMenu.IsChecked = SettingsManager.DoubleClickCloseTab;
        MiddleClickForegroundMenu.IsChecked = SettingsManager.MiddleClickForegroundTab;
        DoubleClickEmptyAreaMenu.IsChecked = SettingsManager.DoubleClickEmptyArea;
        WheelSwitchMenu.IsChecked = SettingsManager.WheelSwitchTab;
        RestoreGroupMenu.IsEnabled = _hookManager.IsShellReady;
        ReopenTabMenu.IsEnabled = _hookManager.IsShellReady && SettingsManager.ShouldRecordClosedTabs;
        RecordClosedTabsMenu.IsChecked = SettingsManager.ShouldRecordClosedTabs;
        RecordClosedTabsMenu.IsEnabled = !SettingsManager.ReopenTabShortcutEnabled;
        RestoreGroupMenu.InputGestureText = SettingsManager.RestoreGroupShortcutEnabled ? SettingsManager.RestoreGroupShortcut : string.Empty;
        ReopenTabMenu.InputGestureText = SettingsManager.ReopenTabShortcutEnabled ? SettingsManager.ReopenTabShortcut : string.Empty;
        StartupMenu.IsChecked = RegistryManager.IsStartupEnabled;
        AutoUpdateMenu.IsChecked = SettingsManager.AutoUpdate;
        ShowTrayIconMenu.IsChecked = SettingsManager.ShowTrayIcon;
        _trayHost.SetVisible(SettingsManager.ShowTrayIcon);
    }

    private void SessionCommandFinished(SessionCommandResult result)
    {
        // Successful recovery is already visible in Explorer; avoid stealing focus with a success dialog.
        if (_disposed || result == SessionCommandResult.Completed) return;
        if (SettingsManager.ShowTrayIcon &&
            _trayHost.TryShowBalloonTip(UiStrings.RecoveryTitle, UiStrings.SessionResult(result), BalloonIcon.Info))
            return;
        else
            MessageBox.Show(UiStrings.SessionResult(result), UiStrings.RecoveryTitle, MessageBoxButton.OK, MessageBoxImage.Information);
    }

    private void StartupMenu_Click(object sender, RoutedEventArgs e)
    {
        RegistryManager.ToggleStartup();
        StartupMenu.IsChecked = RegistryManager.IsStartupEnabled;
        StartupChanged?.Invoke(this, EventArgs.Empty);
    }

    private void OnNotifyIconDoubleClick(object sender, RoutedEventArgs e) => _showWindowAction();

    public void Dispose()
    {
        if (_disposed)
            return;

        _disposed = true;
        _hookManager.SessionCommandFinished -= SessionCommandFinished;
        _hookManager.StateChanged -= RefreshState;
        _hookManager.ShellInitialized -= RefreshState;
        _trayHost.Dispose();
        _icon?.Dispose();
        GC.SuppressFinalize(this);
    }

    private sealed class NativeTrayIconSurface : ITrayIconSurface
    {
        private readonly TaskbarIcon _taskbarIcon;
        private readonly RoutedEventHandler _doubleClickHandler;

        public NativeTrayIconSurface(Icon? icon, ContextMenu contextMenu, RoutedEventHandler doubleClickHandler)
        {
            _doubleClickHandler = doubleClickHandler;
            _taskbarIcon = new TaskbarIcon
            {
                Icon = icon,
                ContextMenu = contextMenu
            };
            _taskbarIcon.TrayMouseDoubleClick += _doubleClickHandler;
        }

        public string ToolTipText
        {
            set => _taskbarIcon.ToolTipText = value;
        }

        public void ShowBalloonTip(string title, string message, BalloonIcon symbol) =>
            _taskbarIcon.ShowBalloonTip(title, message, symbol);

        public void Dispose()
        {
            _taskbarIcon.TrayMouseDoubleClick -= _doubleClickHandler;
            _taskbarIcon.ContextMenu = null;
            _taskbarIcon.Dispose();
        }
    }
}
