using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Automation;
using WinTab.Helpers;
using WinTab.WinAPI;

namespace WinTab.Hooks;

/// <summary>
/// Result of inspecting a WinUI 3 <c>PopupWindowSiteBridge</c> via UI Automation.
/// Only <see cref="Empty"/> permits hiding; <see cref="Unknown"/> always fails safe.
/// </summary>
internal enum PopupContentState
{
    Empty,
    HasContent,
    Unknown
}

/// <summary>
/// Native/UIA boundary for <see cref="ExplorerPopupGuard"/> so lifecycle and decision rules can be
/// verified deterministically without touching the user's File Explorer windows.
/// </summary>
internal interface IExplorerPopupGuardEnvironment
{
    bool IsPopupWindow(nint handle);
    nint GetOwnerWindow(nint popup);
    bool IsExplorerWindow(nint handle);
    bool IsZombieCandidate(nint popup, nint owner);
    IEnumerable<nint> FindVisibleOwnedPopups(nint owner);
    IEnumerable<nint> GetAllExplorerWindows();
    Func<bool> CaptureLiveness(nint handle);
    PopupContentState ReadPopupContentState(nint popup);
    bool HidePopup(nint popup);
}

/// <summary>
/// Guards File Explorer against zombie WinUI 3 <c>Microsoft.UI.Content.PopupWindowSiteBridge</c>
/// overlays resurrected by Win32 <c>WFHIDDENPOPUP</c>.
/// When a File Explorer window is minimized or hidden while an address-bar or command-bar popup is
/// open, USER32 hides the owned popup with <c>WFHIDDENPOPUP</c>; XAML then closes the logical popup
/// and tears down its visual/UIA tree, but calling <c>ShowWindow(SW_HIDE)</c> on an already-hidden
/// window leaves <c>WFHIDDENPOPUP</c> set. Restoring the frame (<c>SW_RESTORE</c>,
/// <c>SW_SHOWNOACTIVATE</c>, or <c>SW_HIDE</c> + <c>SW_SHOWNA</c>) therefore re-shows an invisible,
/// contentless popup HWND that intercepts <c>WM_NCHITTEST</c> over the file list.
/// All WinEvent entry points perform only fast Win32 checks and hand off UIA verification to
/// ThreadPool workers; hiding requires two consecutive empty confirmations and live window identities.
/// </summary>
internal sealed class ExplorerPopupGuard : IDisposable
{
    internal const string PopupClassName = "Microsoft.UI.Content.PopupWindowSiteBridge";
    internal const string InputSiteClassName = "InputSiteWindowClass";
    internal const int DefaultSettleDelayMs = 120;
    internal const int DefaultConfirmDelayMs = 40;

    private readonly IExplorerPopupGuardEnvironment _environment;
    private readonly int _settleDelayMs;
    private readonly int _confirmDelayMs;
    private readonly ConcurrentDictionary<nint, byte> _inFlight = new();
    private readonly CancellationTokenSource _lifetime = new();
    private volatile bool _disposed;

    public ExplorerPopupGuard()
        : this(NativeExplorerPopupGuardEnvironment.Instance, DefaultSettleDelayMs, DefaultConfirmDelayMs)
    {
    }

    internal ExplorerPopupGuard(IExplorerPopupGuardEnvironment environment, int settleDelayMs = DefaultSettleDelayMs,
        int confirmDelayMs = DefaultConfirmDelayMs)
    {
        _environment = environment;
        _settleDelayMs = Math.Max(0, settleDelayMs);
        _confirmDelayMs = Math.Max(0, confirmDelayMs);
    }

    /// <summary>
    /// Called on the WinEvent thread for <c>EVENT_OBJECT_SHOW</c> (<c>OBJID_WINDOW</c>/<c>CHILDID_SELF</c>).
    /// Never performs cross-process UIA on the hook thread.
    /// </summary>
    public void ObserveWindowShow(nint handle)
    {
        if (_disposed || handle == 0 || !_environment.IsPopupWindow(handle))
            return;

        var owner = _environment.GetOwnerWindow(handle);
        if (owner == 0 || !_environment.IsExplorerWindow(owner))
            return;

        SchedulePopupInspection(handle, owner);
    }

    /// <summary>
    /// Called on the WinEvent thread for <c>EVENT_SYSTEM_FOREGROUND</c>.
    /// Does pure Win32 owner matching and spawns zero background work when no popup is visible.
    /// </summary>
    public void ObserveOwnerForeground(nint handle)
    {
        if (_disposed || handle == 0 || !_environment.IsExplorerWindow(handle))
            return;

        ScheduleOwnerSweep(handle);
    }

    /// <summary>
    /// Sweeps any currently visible candidate WinUI popups owned by <paramref name="owner"/>.
    /// Safe to invoke after restoring a minimized or concealed Explorer frame.
    /// </summary>
    public void ScheduleOwnerSweep(nint owner)
    {
        if (_disposed || owner == 0 || !_environment.IsExplorerWindow(owner))
            return;

        foreach (var popup in _environment.FindVisibleOwnedPopups(owner))
            SchedulePopupInspection(popup, owner);
    }

    /// <summary>Sweeps already-open File Explorer windows when WinTab starts or reconnects to the shell.</summary>
    public void ScheduleSweepAllExplorerWindows()
    {
        if (_disposed)
            return;

        foreach (var owner in _environment.GetAllExplorerWindows())
            ScheduleOwnerSweep(owner);
    }

    private void SchedulePopupInspection(nint popup, nint owner)
    {
        if (_disposed || popup == 0 || owner == 0 || !_inFlight.TryAdd(popup, 0))
            return;

        var token = _lifetime.Token;
        _ = Task.Run(async () =>
        {
            try
            {
                await InspectAndHideIfZombieAsync(popup, owner, token).ConfigureAwait(false);
            }
            catch (OperationCanceledException)
            {
            }
            catch (Exception exception)
            {
                ExplorerDebugLog.Write($"Explorer popup inspection failed hwnd={popup} owner={owner} error={exception.GetType().Name}");
            }
            finally
            {
                _inFlight.TryRemove(popup, out _);
            }
        }, token);
    }

    /// <summary>
    /// Performs two-phase settle + confirm inspection off the hook thread.
    /// A legitimate popup that is still mounting or a transient shell bridge that closes itself
    /// before the confirm pass is never hidden.
    /// </summary>
    internal async Task<bool> InspectAndHideIfZombieAsync(nint popup, nint owner, CancellationToken cancellationToken)
    {
        var popupAlive = _environment.CaptureLiveness(popup);
        var ownerAlive = _environment.CaptureLiveness(owner);
        if (!popupAlive() || !ownerAlive())
            return false;

        if (_settleDelayMs > 0)
            await Task.Delay(_settleDelayMs, cancellationToken).ConfigureAwait(false);

        if (!IsStillCandidate(popup, owner, popupAlive, ownerAlive))
            return false;

        if (_environment.ReadPopupContentState(popup) != PopupContentState.Empty)
            return false;

        if (_confirmDelayMs > 0)
            await Task.Delay(_confirmDelayMs, cancellationToken).ConfigureAwait(false);

        if (!IsStillCandidate(popup, owner, popupAlive, ownerAlive))
            return false;

        if (_environment.ReadPopupContentState(popup) != PopupContentState.Empty)
            return false;

        // Re-verify native identity and visibility immediately before hiding so a recycled HWND
        // or newly closed popup is never touched.
        if (!IsStillCandidate(popup, owner, popupAlive, ownerAlive))
            return false;

        var hidden = _environment.HidePopup(popup);
        if (hidden)
            ExplorerDebugLog.Write($"Hidden stale Explorer popup hwnd={popup} owner={owner}");
        return hidden;
    }

    private bool IsStillCandidate(nint popup, nint owner, Func<bool> popupAlive, Func<bool> ownerAlive) =>
        !_disposed && popupAlive() && ownerAlive() && _environment.IsZombieCandidate(popup, owner);

    public void Dispose()
    {
        if (_disposed)
            return;
        _disposed = true;
        _lifetime.Cancel();
        _lifetime.Dispose();
    }

    private sealed class NativeExplorerPopupGuardEnvironment : IExplorerPopupGuardEnvironment
    {
        public static readonly NativeExplorerPopupGuardEnvironment Instance = new();

        public bool IsPopupWindow(nint handle) =>
            handle != 0 && WinApi.IsWindowHasClassName(handle, PopupClassName, StringComparison.Ordinal);

        public nint GetOwnerWindow(nint popup) =>
            popup != 0 ? WinApi.GetWindow(popup, WinApi.GW_OWNER) : 0;

        public bool IsExplorerWindow(nint handle) =>
            ExplorerWindowDiscovery.IsFileExplorerWindow(handle);

        public bool IsZombieCandidate(nint popup, nint owner)
        {
            if (popup == 0 || owner == 0 || !WinApi.IsWindowVisible(popup))
                return false;
            if (!IsPopupWindow(popup) || GetOwnerWindow(popup) != owner)
                return false;
            if (!IsExplorerWindow(owner) || !WinApi.IsWindowVisible(owner) || WinApi.IsIconic(owner))
                return false;
            if ((WinApi.GetWindowLong(popup, WinApi.GWL_EXSTYLE) & WinApi.WS_EX_TRANSPARENT) != 0)
                return false;
            return WinApi.GetWindowRect(popup, out var rect) && rect.Right > rect.Left && rect.Bottom > rect.Top;
        }

        public IEnumerable<nint> FindVisibleOwnedPopups(nint owner)
        {
            if (owner == 0)
                yield break;
            foreach (var popup in WinApi.FindAllWindowsEx(PopupClassName))
            {
                if (IsZombieCandidate(popup, owner))
                    yield return popup;
            }
        }

        public IEnumerable<nint> GetAllExplorerWindows() =>
            ExplorerWindowDiscovery.GetAllExplorerWindows();

        public Func<bool> CaptureLiveness(nint handle)
        {
            var identity = WindowIdentity.Capture(handle);
            return () => identity.IsCurrent;
        }

        public PopupContentState ReadPopupContentState(nint popup)
        {
            try
            {
                var root = AutomationElement.FromHandle(popup);
                if (root == null)
                    return PopupContentState.Unknown;

                var walker = TreeWalker.RawViewWalker;
                var sawInputSite = false;
                for (var child = walker.GetFirstChild(root); child != null; child = walker.GetNextSibling(child))
                {
                    if (!string.Equals(child.Current.ClassName, InputSiteClassName, StringComparison.Ordinal))
                        return PopupContentState.HasContent;

                    sawInputSite = true;
                    // Any XAML element mounted beneath InputSiteWindowClass (Popup, Menu, List,
                    // ToolTip, etc.) means XAML considers this popup live.
                    if (walker.GetFirstChild(child) != null)
                        return PopupContentState.HasContent;
                }

                // Require observing the InputSiteWindowClass shell before calling the bridge empty;
                // an uninitialized or unreachable bridge fails safe as Unknown.
                return sawInputSite ? PopupContentState.Empty : PopupContentState.Unknown;
            }
            catch (Exception exception) when (exception is ElementNotAvailableException or COMException or InvalidOperationException or TimeoutException)
            {
                return PopupContentState.Unknown;
            }
        }

        public bool HidePopup(nint popup) =>
            WinApi.ShowWindowAsync(popup, WinApi.SW_HIDE);
    }
}
