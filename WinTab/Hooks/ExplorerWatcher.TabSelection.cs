using SHDocVw;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading;
using System.Threading.Tasks;
using WinTab.Helpers;
using WinTab.Models;
using WinTab.WinAPI;

namespace WinTab.Hooks;

using WindowEntry = DualKeyEntry<InternetExplorer, nint?, WindowInfo>;

/// <summary>
/// Finding an open tab for a location and switching a window to one of its tabs.
/// </summary>
public partial class ExplorerWatcher
{
    private bool TrySearchForTab(string targetPath, nint excludedTopLevelWindow, out nint tabHandle,
        out InternetExplorer? foundWindow)
    {
        nint targetPidl = 0;
        tabHandle = 0;
        foundWindow = null;
        if (ExplorerLocationPolicy.IsControlPanel(targetPath))
            return false;
        try
        {
            var normalizedTargetPath = Helper.NormalizeLocation(targetPath);
            var targetPidlAttempted = false;
            var candidates = new List<ExplorerTabReuseCandidate>();
            var candidateOwners = new Dictionary<nint, (InternetExplorer Window, WindowInfo Info, WindowIdentity TabIdentity)>();

            // Hold the lock for the whole scan: concurrent .Add/.Remove during enumeration would
            // throw and the outer catch would silently fail the search.
            lock (_windowEntryDictLock)
            {
                foreach (var (window, windowInfo, _) in ((IEnumerable<WindowEntry>)_windowEntryDict).ToArray())
                {
                    if (!TryGetKnownTabHandle(window, out var tab) || windowInfo.Closed)
                        continue;

                    var topLevelWindow = windowInfo.Identity.Handle;
                    if (IsControlPanelWindow(topLevelWindow))
                        continue;
                    if (excludedTopLevelWindow != 0 && topLevelWindow == excludedTopLevelWindow)
                        continue;
                    // Another merge's concealed or closing source is on its way out; a tab there would be lost
                    // with it, and two such sources could otherwise reuse each other and both close.
                    if (IsMergeSourceWindow(topLevelWindow))
                        continue;
                    if (!candidateOwners.TryAdd(tab, (window, windowInfo, windowInfo.TabIdentity)))
                        continue;

                    candidates.Add(new ExplorerTabReuseCandidate(
                        tab,
                        windowInfo.Location,
                        () => TryGetLocation(window),
                        location => windowInfo.Location = location));
                }
            }

            bool AreEquivalent(string left, string right)
            {
                // A live fallback can discover a Control Panel navigation before its event updated the cache.
                if (ExplorerLocationPolicy.IsControlPanel(right))
                    return false;
                if (StringComparer.OrdinalIgnoreCase.Equals(left, right))
                    return true;

                if (StringComparer.OrdinalIgnoreCase.Equals(
                        normalizedTargetPath,
                        Helper.NormalizeLocation(right)))
                    return true;

                if (!targetPidlAttempted)
                {
                    targetPidlAttempted = true;
                    targetPidl = _shellPathComparer.GetPidlFromPath(left);
                }

                return targetPidl != 0 && _shellPathComparer.IsEquivalent(left, right, targetPidl);
            }

            while (candidates.Count > 0)
            {
                if (!ExplorerTabReuseMatcher.TryFind(targetPath, candidates, AreEquivalent, out var matchedTabHandle))
                    return false;

                WindowInfo? matchedInfo;
                lock (_windowEntryDictLock)
                {
                    if (!_windowEntryDict.TryGetValue(matchedTabHandle, out foundWindow) || foundWindow == null)
                        return false;
                    if (!_windowEntryDict.TryGetValue(foundWindow, out matchedInfo) ||
                        !IsCurrentWindow(foundWindow, matchedInfo) || !IsCurrentTab(matchedInfo, matchedTabHandle) ||
                        IsMergeSourceWindow(matchedInfo.Identity.Handle) || IsControlPanelWindow(matchedInfo.Identity.Handle))
                        return false;
                    var owner = candidateOwners[matchedTabHandle];
                    if (!ReferenceEquals(foundWindow, owner.Window) || !ReferenceEquals(matchedInfo, owner.Info) || !owner.TabIdentity.IsCurrent)
                        return false;
                }

                // Confirm the single matched tab's live location so a stale cache entry never hijacks
                // a folder open into a tab that navigated elsewhere, while transient COM errors still
                // keep cached reuse working.
                if (TryReadLiveLocation(foundWindow, out var liveLocation) && !string.IsNullOrWhiteSpace(liveLocation))
                {
                    matchedInfo.Location = liveLocation;
                    if (!AreEquivalent(targetPath, liveLocation))
                    {
                        ExplorerDebugLog.Write($"Tab reuse skipped stale cache tab={matchedTabHandle} live={liveLocation} target={targetPath}");
                        candidates.RemoveAll(candidate => candidate.TabHandle == matchedTabHandle);
                        foundWindow = null;
                        continue;
                    }
                }

                tabHandle = matchedTabHandle;
                return true;
            }

            return false;
        }
        catch (COMException exception) when (!IsDisconnectedShell(exception))
        {
            ExplorerDebugLog.Write($"Tab search temporarily unavailable error={exception.HResult:X8}");
            tabHandle = 0;
            return false;
        }
        finally
        {
            if (targetPidl != 0)
                Marshal.FreeCoTaskMem(targetPidl);
        }
    }
    private int _tabSelectionsInProgress;
    private int _ignoreNativeFocusThrough = Environment.TickCount;

    public async Task<bool> SelectTabByHandle(nint windowHandle, nint tabHandle, int timeoutMs = 2_500, bool bringToFront = true)
    {
        if (windowHandle == 0 || tabHandle == 0)
            return false;
        Interlocked.Increment(ref _tabSelectionsInProgress);
        try
        {
            var parentIdentity = WindowIdentity.Capture(windowHandle);
            var tabIdentity = WindowIdentity.Capture(tabHandle);
            EnsureWindowIdentity(parentIdentity);
            EnsureWindowIdentity(tabIdentity);
            ExplorerDebugLog.Write($"SelectTab hwnd={windowHandle} tab={tabHandle} foreground={WinApi.GetForegroundWindow()} bringToFront={bringToFront}");
            if (bringToFront)
            {
                var wasMinimized = WinApi.IsIconic(windowHandle);
                _restoreWindowToForeground(windowHandle);
                if (wasMinimized)
                {
                    _popupGuard.ScheduleOwnerSweep(windowHandle);
                    // Restoring a minimized frame is asynchronous. Do not race its old-view focus
                    // restoration with tab-switch commands while it is still coming to the foreground.
                    var foreground = await Helper.DoUntilConditionAsync(ExplorerNavigationAccess.ForegroundFrame,
                        handle => handle == windowHandle, 500, 10, CurrentCancellation);
                    EnsureWindowIdentity(parentIdentity);
                    EnsureWindowIdentity(tabIdentity);
                    if (foreground != windowHandle)
                        return false;
                }
            }
            else if (WinApi.IsIconic(windowHandle))
                return false;
            var selected = await TabSelectionEngine.CycleToTabAsync(tabHandle,
                () => ExplorerWindowDiscovery.GetAllExplorerTabs(windowHandle).ToArray(),
                () => GetActiveTabHandle(windowHandle),
                index => TryPostTabSwitch(parentIdentity, tabIdentity, index),
                totalTimeoutMs: timeoutMs, firstStepTimeoutMs: 250, cancellationToken: CurrentCancellation);
            EnsureWindowIdentity(parentIdentity);
            EnsureWindowIdentity(tabIdentity);
            return selected;
        }
        catch (TimeoutException)
        {
            ExplorerDebugLog.Write($"Tab switch timed out hwnd={windowHandle}");
            return false;
        }
        catch (OperationCanceledException)
        {
            return false;
        }
        finally
        {
            // Switching by index can focus intermediate tabs. Delayed WinEvents from those commands are
            // not new native file-location requests, even if delivered after this method has returned.
            Volatile.Write(ref _ignoreNativeFocusThrough, Environment.TickCount);
            Interlocked.Decrement(ref _tabSelectionsInProgress);
        }
    }

    /// <summary>Only search for a reordered tab if Explorer actually switched to a different tab.</summary>
    private async Task<bool> SelectKnownTabAsync(WindowIdentity frame, WindowIdentity tab, int index)
    {
        EnsureWindowIdentity(frame);
        EnsureWindowIdentity(tab);
        var previous = GetActiveTabHandle(frame.Handle);
        if (previous == tab.Handle)
            return true;
        if (previous == 0 || !TryPostTabSwitch(frame, tab, index))
            return false;

        var active = await Helper.DoUntilConditionAsync(() => GetActiveTabHandle(frame.Handle),
            handle => handle != 0 && handle != previous, AppendedTabActivationWaitMs, 20, CurrentCancellation);
        EnsureWindowIdentity(frame);
        EnsureWindowIdentity(tab);
        if (active == tab.Handle)
            return true;
        ExplorerDebugLog.Write($"Tab switch not observed at requested index hwnd={frame.Handle} tab={tab.Handle} index={index} active={active}");
        return active != 0 && active != previous && await SelectTabByHandle(frame.Handle, tab.Handle, bringToFront: false);
    }

    private bool TryPostTabSwitch(WindowIdentity frame, WindowIdentity tab, int index)
    {
        // A synchronous WM_COMMAND can reenter Explorer during view initialization. Probe without side
        // effects, then leave the switch to its normal message loop. The caller observes the active HWND.
        EnsureWindowIdentity(frame);
        if (!IsWindowAnswering(frame.Handle))
        {
            ExplorerDebugLog.Write($"Tab switch skipped; frame not answering hwnd={frame.Handle} index={index}");
            return false;
        }
        EnsureWindowIdentity(frame);
        EnsureWindowIdentity(tab);
        if (WinApi.GetParent(tab.Handle) != frame.Handle ||
            !ExplorerWindowDiscovery.GetAllExplorerTabs(frame.Handle).Skip(index).Any())
            return false;
        if (GetActiveTabHandle(frame.Handle) == tab.Handle)
            return true;
        if (WinApi.PostMessage(frame.Handle, WinApi.WM_COMMAND, 0xA221, index + 1))
            return true;
        ExplorerDebugLog.Write($"Tab switch could not be posted hwnd={frame.Handle} index={index} error={Marshal.GetLastWin32Error()}");
        return false;
    }
}
