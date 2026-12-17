using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using WinTab.Helpers;
using WinTab.Models;
using WinTab.WinAPI;
using WinTab.Hooks;
using Fixture = ExplorerTabLifetimeTests.Fixture;

/// <summary>
/// A merged folder is opened as a tab that Explorer creates at the folder itself, appended in the background,
/// and brought to the front only once it is there; the window never shows a default page in between. Where
/// Explorer does not understand the request it answers with a window or with nothing, and the classic new-tab
/// command takes over for good.
/// </summary>
internal static class ExplorerDirectTabTests
{
    public static IEnumerable<(string Name, Func<Task> Body)> All()
    {
        yield return ("an unrelated preloaded frame cannot complete an accepted direct request", PreloadedFrameDoesNotAnswerRequest);
        yield return ("a tab Explorer appends for a direct request is the one returned", AppendedTabIsReturned);
        yield return ("direct tab creation refuses two concurrent additions", () => AmbiguousTabsAreNotClaimed(false, false));
        yield return ("classic tab creation refuses two concurrent additions", () => AmbiguousTabsAreNotClaimed(true, false));
        yield return ("direct tab creation refuses a replaced old tab", () => AmbiguousTabsAreNotClaimed(false, true));
        yield return ("classic tab creation refuses a replaced old tab", () => AmbiguousTabsAreNotClaimed(true, true));
        yield return ("classic tab creation returns the unique addition", ClassicUniqueTabIsReturned);
        yield return ("a direct tab at another location is never redirected", DirectTabAtAnotherLocationIsNotNavigated);
        yield return ("no answer to a direct tab request retires direct tab creation", NoAnswerRetiresDirectTabs);
        yield return ("a retired direct request is not issued again", RetiredRequestIsNotIssued);
        yield return ("a window without a tracked tab gets the classic command without retiring direct tabs", UntrackedWindowKeepsDirectTabs);
        yield return ("a tab created at its location is not navigated a second time", TabCreatedAtLocationIsNotNavigatedAgain);
        yield return ("a tab created elsewhere is navigated to the location", TabCreatedElsewhereIsNavigated);
        yield return ("direct merge waits for the folder view after the path appears", () => WaitsForFolderView(true));
        yield return ("classic merge waits for the folder view after the path appears", () => WaitsForFolderView(false));
        yield return ("reuse waits for the matched folder view before switching", ReuseWaitsForFolderView);
        yield return ("appended tab activation runs in Explorer's message loop", () => SelectionRunsInMessageLoop(true));
        yield return ("reused tab activation runs in Explorer's message loop", () => SelectionRunsInMessageLoop(false));
        yield return ("an unobserved appended tab switch sends no fallback switches", UnobservedSwitchStops);
        yield return ("an observed stale appended index still finds the requested tab", ChangedIndexCanRecover);
        yield return ("a blocked merge target receives no delayed tab switches", BlockedTargetIsLeftAlone);
        yield return ("registration restores the original folder when the target cannot switch", RegistrationKeepsSource);
        yield return ("failed merge cleanup preserves the active tab and a background tab", BackgroundTabIsNotClosed);
        yield return ("empty navigation URL refreshes cached location so virtual folders do not stay stale", EmptyNavigationClearsStaleLocation);
        yield return ("stale cached tab location is rejected by live check and falls through to a real match", StaleCachedTabFallsThrough);
    }

    private static Task PreloadedFrameDoesNotAnswerRequest() => ExplorerTabLifetimeTests.WithFixture(async fixture =>
    {
        var window = fixture.Window;
        var knownTabs = new HashSet<nint>(ExplorerWindowDiscovery.GetAllExplorerTabs(window.Handle));
        var windows = new List<nint> { window.Handle };
        fixture.SetExplorerWindowSource(() => windows.ToArray());
        var wait = (Task<nint>)fixture.Invoke("WaitForTabAtLocationAsync", window.Handle, knownTabs,
            new HashSet<nint>(windows), Fixture.Location, 2_000)!;
        using var preloaded = new RemoteExplorerFrame(visible: false);
        windows.Add(preloaded.Handle);
        await Task.Delay(500);
        var appended = window.AddTab();
        Check.Equal(appended, await wait, "An unrelated hidden frame must not cause a second new-tab command before the real tab arrives.");
        Check.That(!fixture.DirectTabUnsupported, "Preloading does not mean direct tabs are unsupported.");
    }, tabCount: 1);

    private static Task AppendedTabIsReturned() => ExplorerTabLifetimeTests.WithFixture(async fixture =>
    {
        var window = fixture.Window;
        var knownTabs = new HashSet<nint>(ExplorerWindowDiscovery.GetAllExplorerTabs(window.Handle));
        fixture.SetExplorerWindowSource(() => [window.Handle]);
        var knownWindows = new HashSet<nint> { window.Handle };

        var wait = (Task<nint>)fixture.Invoke("WaitForTabAtLocationAsync", window.Handle, knownTabs, knownWindows, Fixture.Location, 2_000)!;
        await Task.Delay(150);
        Check.That(!wait.IsCompleted, "The wait must not finish before Explorer has appended a tab.");
        var appended = window.AddTab();

        Check.Equal(appended, await wait, "The appended tab must be the one returned.");
        Check.That(!fixture.DirectTabUnsupported, "A successful request must keep direct tab creation enabled.");
        Check.Equal(0, fixture.Statuses.Count, "A successful request must not report anything: " + string.Join(" | ", fixture.Statuses));
    }, tabCount: 1);

    private static Task AmbiguousTabsAreNotClaimed(bool classic, bool replaceOld) => ExplorerTabLifetimeTests.WithFixture(async fixture =>
    {
        var window = fixture.Window;
        var knownTabs = new HashSet<nint>(ExplorerWindowDiscovery.GetAllExplorerTabs(window.Handle));
        fixture.SetExplorerWindowSource(() => [window.Handle]);
        var wait = classic
            ? ExplorerWindowDiscovery.ListenForNewExplorerTabAsync(window.Handle, knownTabs, 500)
            : (Task<nint>)fixture.Invoke("WaitForTabAtLocationAsync", window.Handle, knownTabs,
                new HashSet<nint> { window.Handle }, Fixture.Location, 500)!;
        var first = window.AddTab();
        var second = window.AddTab();
        if (replaceOld)
            Check.That(WinTab.WinAPI.WinApi.TrySendMessage(window.FirstTab, WinTab.WinAPI.WinApi.WM_CLOSE, 0, 0),
                "The old tab must close before the next observation.");
        var rejected = false;
        try { await wait; }
        catch (InvalidOperationException) { rejected = true; }
        Check.That(rejected, "Competing tab changes must abort the merge rather than claim a user's tab.");
        var remaining = ExplorerWindowDiscovery.GetAllExplorerTabs(window.Handle).ToArray();
        Check.That(remaining.Contains(first) && remaining.Contains(second), "Neither unowned new tab may be closed.");
        Check.That(!fixture.DirectTabUnsupported, "A competing user action must not disable direct tab support or request a fallback tab.");
    }, tabCount: 1);

    private static Task ClassicUniqueTabIsReturned() => ExplorerTabLifetimeTests.WithFixture(async fixture =>
    {
        var window = fixture.Window;
        var wait = ExplorerWindowDiscovery.ListenForNewExplorerTabAsync(window.Handle,
            ExplorerWindowDiscovery.GetAllExplorerTabs(window.Handle).ToArray(), 500);
        var appended = window.AddTab();
        Check.Equal(appended, await wait, "A unique new tab must still be claimed on the classic path.");
    }, tabCount: 1);

    private static Task DirectTabAtAnotherLocationIsNotNavigated() => ExplorerTabLifetimeTests.WithFixture(async fixture =>
    {
        var navigations = 0;
        var browser = fixture.CreateBrowser((method, _) => method switch
        {
            "get_HWND" => (long)fixture.Window.Handle,
            "get_LocationURL" => "file:///C:/Users",
            "get_Document" => null,
            "Navigate2" => Count(ref navigations),
            "add_NavigateComplete2" or "remove_NavigateComplete2" => null,
            _ => throw new InvalidOperationException("Unexpected browser call: " + method)
        });
        Check.That(!await (Task<bool>)fixture.Invoke("NavigateNewTabToTargetAsync", browser, Fixture.Location, true)!,
            "A direct tab that never reaches the requested location must not count as the merge's result.");
        Check.Equal(0, navigations, "An unconfirmed direct tab may belong to the user and must never be redirected.");
    });

    private static Task NoAnswerRetiresDirectTabs() => ExplorerTabLifetimeTests.WithFixture(async fixture =>
    {
        var window = fixture.Window;
        var knownTabs = new HashSet<nint>(ExplorerWindowDiscovery.GetAllExplorerTabs(window.Handle));
        fixture.SetExplorerWindowSource(() => [window.Handle]);
        var knownWindows = new HashSet<nint> { window.Handle };

        var tab = await (Task<nint>)fixture.Invoke("WaitForTabAtLocationAsync", window.Handle, knownTabs, knownWindows, Fixture.Location, 300)!;

        Check.Equal<nint>(0, tab, "Without a tab nothing can be returned.");
        Check.That(fixture.DirectTabUnsupported, "Explorer answering with nothing must retire direct tab creation.");
        Check.Equal(1, fixture.Statuses.Count, "The fallback must be reported once: " + string.Join(" | ", fixture.Statuses));
    }, tabCount: 1);

    private static Task RetiredRequestIsNotIssued() => ExplorerTabLifetimeTests.WithFixture(async fixture =>
    {
        var window = fixture.Window;
        fixture.AddBrowser(out _, window.FirstTab);
        fixture.DirectTabUnsupported = true;
        var tabs = ExplorerWindowDiscovery.GetAllExplorerTabs(window.Handle).ToArray();

        var tab = await (Task<nint>)fixture.Invoke("CreateTabAtLocationAsync", window.Handle, WindowIdentity.Capture(window.Handle), tabs, Fixture.Location)!;

        Check.Equal<nint>(0, tab, "A retired request must hand over to the classic command at once.");
        Check.Equal(0, fixture.Statuses.Count, "Nothing new must be reported: " + string.Join(" | ", fixture.Statuses));
    }, tabCount: 1);

    private static Task UntrackedWindowKeepsDirectTabs() => ExplorerTabLifetimeTests.WithFixture(async fixture =>
    {
        var window = fixture.Window;
        var tabs = ExplorerWindowDiscovery.GetAllExplorerTabs(window.Handle).ToArray();

        var tab = await (Task<nint>)fixture.Invoke("CreateTabAtLocationAsync", window.Handle, WindowIdentity.Capture(window.Handle), tabs, Fixture.Location)!;

        Check.Equal<nint>(0, tab, "Without a tracked tab there is no browser to ask.");
        Check.That(!fixture.DirectTabUnsupported, "A window that is not tracked yet says nothing about Explorer's support.");
        Check.Equal(0, fixture.Statuses.Count, "Nothing must be reported: " + string.Join(" | ", fixture.Statuses));
    }, tabCount: 1);

    private static Task TabCreatedAtLocationIsNotNavigatedAgain() => ExplorerTabLifetimeTests.WithFixture(async fixture =>
    {
        var reads = 0;
        var browser = fixture.CreateBrowser((method, _) => method switch
        {
            "get_HWND" => (long)fixture.Window.Handle,
            // Explorer is still on its way to the folder for the first reads.
            "get_LocationURL" => ++reads < 4 ? string.Empty : "file:///C:/WinTab-lifetime",
            "get_Document" => null,
            "get_Busy" => false,
            "get_ReadyState" => 4,
            "Navigate2" => throw new InvalidOperationException("A tab created at its location must not be navigated again."),
            _ => throw new InvalidOperationException("Unexpected browser call: " + method)
        });

        var navigated = await (Task<bool>)fixture.Invoke("NavigateNewTabToTargetAsync", browser, Fixture.Location, true)!;

        Check.That(navigated, "Arriving at the location on its own must count as navigated.");
        Check.That(reads >= 4, "The location must have been observed until it arrived.");
    });

    private static Task TabCreatedElsewhereIsNavigated() => ExplorerTabLifetimeTests.WithFixture(async fixture =>
    {
        var navigations = 0;
        var browser = fixture.CreateBrowser((method, _) => method switch
        {
            "get_HWND" => (long)fixture.Window.Handle,
            "get_LocationURL" => navigations == 0 ? string.Empty : "file:///C:/WinTab-lifetime",
            "get_Document" => null,
            "get_Busy" => false,
            "get_ReadyState" => 4,
            "Navigate2" => Count(ref navigations),
            "add_NavigateComplete2" or "remove_NavigateComplete2" => null,
            _ => throw new InvalidOperationException("Unexpected browser call: " + method)
        });

        var navigated = await (Task<bool>)fixture.Invoke("NavigateNewTabToTargetAsync", browser, Fixture.Location, false)!;

        Check.That(navigated, "A tab that is not at the location must be navigated there.");
        Check.Equal(1, navigations, "The tab must be navigated exactly once.");
    });

    private static object? Count(ref int counter)
    {
        counter++;
        return null;
    }

    private static Task WaitsForFolderView(bool direct) => ExplorerTabLifetimeTests.WithFixture(async fixture =>
    {
        var ownerThread = Environment.CurrentManagedThreadId;
        var busy = true;
        var readyState = 4; // READYSTATE_COMPLETE can coexist with a busy browser.
        var readState = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        var browser = fixture.AddBrowser(out _, isBusy: () => busy, readyState: () =>
        {
            Check.Equal(ownerThread, Environment.CurrentManagedThreadId, "Read the browser on its Shell STA.");
            readState.TrySetResult();
            return readyState;
        });
        var arrived = (Task<bool>)fixture.Invoke("NavigateNewTabToTargetAsync", browser, Fixture.Location, direct)!;
        Check.That(!arrived.IsCompleted, "Publishing the folder path while Busy must not finish the merge.");
        readyState = 3; // READYSTATE_INTERACTIVE
        busy = false;
        await readState.Task.WaitAsync(TimeSpan.FromSeconds(2));
        Check.That(!arrived.IsCompleted, "An idle browser with an initializing view must not finish the merge.");
        readyState = 4; // READYSTATE_COMPLETE
        Check.That(await arrived, "The merge may proceed when the requested folder view is ready.");
    });

    private static Task ReuseWaitsForFolderView() => ExplorerTabLifetimeTests.WithFixture(async fixture =>
    {
        var window = fixture.Window;
        window.SetActive(0);
        var busy = true;
        var readBusy = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        fixture.AddBrowser(out _, window.TabAt(1), isBusy: () => { readBusy.TrySetResult(); return busy; });
        var merge = (Task<bool>)fixture.Invoke("OpenTabNavigateWithSelection", new WindowRecord(Fixture.Location), window.Handle)!;
        await Task.WhenAny(merge, readBusy.Task).WaitAsync(TimeSpan.FromSeconds(3));
        Check.That(!merge.IsCompleted && window.ActiveTab == window.FirstTab, "A matching cached path must not activate a busy tab.");
        busy = false;
        Check.That(await merge && window.ActiveTab == window.TabAt(1), "Reuse must still activate the ready tab.");
    });

    private static Task SelectionRunsInMessageLoop(bool appended) => ExplorerTabLifetimeTests.WithFixture(async fixture =>
    {
        using var frame = new RemoteExplorerFrame(visible: false, tabCount: 3);
        frame.SetActive(0);
        var target = frame.TabAt(2);
        var selected = appended ? await Activate(fixture, frame, target, 2) :
            await fixture.Watcher.SelectTabByHandle(frame.Handle, target, bringToFront: false);
        Check.That(selected && frame.ActiveTab == target, "Selection must be confirmed by the active tab handle.");
        Check.That(!frame.SwitchCommands.IsEmpty, "Explorer must actually handle a switch.");
        Check.Equal(0, frame.SentSwitchCommands, "Switching must not reenter Explorer while it is initializing a view.");
    });

    private static Task UnobservedSwitchStops() => ExplorerTabLifetimeTests.WithFixture(async fixture =>
    {
        using var frame = new RemoteExplorerFrame(visible: false, tabCount: 3);
        frame.SetActive(0);
        // A stale index may name the already active tab. An unchanged HWND cannot acknowledge the command.
        var selected = await Activate(fixture, frame, frame.TabAt(2), 0);
        Check.That(!selected && frame.SwitchCommands.SequenceEqual([0]),
            "Do not cycle through other tabs after a switch with no observable result.");
    });

    private static Task ChangedIndexCanRecover() => ExplorerTabLifetimeTests.WithFixture(async fixture =>
    {
        using var frame = new RemoteExplorerFrame(visible: false, tabCount: 3);
        frame.SetActive(0);
        Check.That(await Activate(fixture, frame, frame.TabAt(2), 1) && frame.ActiveTab == frame.TabAt(2),
            "Once a different tab actually activates, a reordered target may still be found by handle.");
    });

    private static Task BlockedTargetIsLeftAlone() => ExplorerTabLifetimeTests.WithFixture(async fixture =>
    {
        using var frame = new RemoteExplorerFrame(visible: false, tabCount: 2);
        frame.SetActive(0);
        await frame.BlockMessagesAsync(1_300);
        var selected = await Activate(fixture, frame, frame.TabAt(1), 1);
        // This harmless cross-thread round trip waits for the original blockage to clear.
        Check.That(WinApi.TrySendMessage(frame.Handle, WinApi.WM_NULL, 0, 0, 3_000),
            "The frame must have resumed processing messages.");
        Check.That(!selected && frame.SwitchCommands.IsEmpty && frame.ActiveTab == frame.TabAt(0),
            "An unresponsive frame must keep its original tab without a pending switch.");
    });

    private static Task RegistrationKeepsSource() => ExplorerTabLifetimeTests.WithFixture(async fixture =>
    {
        using var source = new RemoteExplorerFrame(visible: false, explorerClass: true);
        using var target = new RemoteExplorerFrame(visible: false, tabCount: 2);
        target.SetActive(0);
        var sourceWasConcealed = false;
        var browser = fixture.AddBrowser(out var info, source.Tab, handle: source.Handle,
            readLocation: () => sourceWasConcealed |= ExplorerWindowVisibility.Contains(source.Handle));
        fixture.AddBrowser(out _, target.TabAt(1), handle: target.Handle);
        fixture.SetExplorerWindows(source.Handle, target.Handle);
        fixture.SetShownExplorerWindows(source.Handle, target.Handle);
        fixture.EnableMerging();
        await target.BlockMessagesAsync(1_500);

        await (Task)fixture.Invoke("ProcessRegisteredShellWindowAsync", browser, info)!;

        Check.That(sourceWasConcealed && !ExplorerWindowVisibility.Contains(source.Handle) && fixture.MergeSourceCount == 0,
            "Registration must undo concealment when the merge cannot activate its target.");
        Check.That(source.IsAlive && source.CloseCommandCount == 0 && info.EventsHooked && target.SwitchCommands.IsEmpty,
            "The original folder must remain registered and open without sending the stalled frame another command.");
    });

    private static Task BackgroundTabIsNotClosed() => ExplorerTabLifetimeTests.WithFixture(async fixture =>
    {
        using var frame = new RemoteExplorerFrame(visible: false, tabCount: 2);
        frame.SetActive(0);
        var target = WindowIdentity.Capture(frame.TabAt(1));
        await (Task)fixture.Invoke("CloseFailedNewTabAsync", WindowIdentity.Capture(frame.Handle), target)!;
        Check.That(target.IsCurrent && frame.CloseTabCommandCount == 0 && frame.ActiveTab == frame.TabAt(0),
            "Explorer can apply a background close to the active file view; preserve both tabs on uncertain activation.");
    });

    private static Task EmptyNavigationClearsStaleLocation() => ExplorerTabLifetimeTests.WithFixture(fixture =>
    {
        typeof(ExplorerWatcher).GetField("_selectionWork",
            System.Reflection.BindingFlags.Instance | System.Reflection.BindingFlags.NonPublic)!
            .SetValue(fixture.Watcher, new CoalescingAsyncWork(() => Task.CompletedTask));
        var liveUrl = "file:///C:/WinTab-lifetime";
        var browser = fixture.AddBrowser(out var info, fixture.Window.FirstTab, locationUrl: () => liveUrl);
        fixture.Invoke("HookWindowEvents", browser, info);
        Check.Equal(Fixture.Location, info.Location, "Initial location must match the tracked folder.");

        // Virtual namespaces such as Home or This PC fire NavigateComplete2 with an empty URL.
        liveUrl = string.Empty;
        var handler = (Delegate)typeof(WindowInfo).GetProperty("OnNavigateHandler")!.GetValue(info)!;
        handler.DynamicInvoke(browser, string.Empty);

        Check.Equal(string.Empty, info.Location,
            "Navigating to a virtual folder with an empty URL must clear the stale previous folder path.");
        return Task.CompletedTask;
    }, tabCount: 1);

    private static Task StaleCachedTabFallsThrough() => ExplorerTabLifetimeTests.WithFixture(fixture =>
    {
        var staleTab = fixture.Window.TabAt(0);
        var realTab = fixture.Window.TabAt(1);
        fixture.AddBrowser(out var staleInfo, staleTab, locationUrl: () => "file:///C:/Navigated-Elsewhere");
        fixture.AddBrowser(out var realInfo, realTab, locationUrl: () => "file:///C:/WinTab-lifetime");
        staleInfo.Location = Fixture.Location;
        realInfo.Location = @"C:\Other-Folder";

        var searchMethod = typeof(ExplorerWatcher).GetMethod("TrySearchForTab",
            System.Reflection.BindingFlags.Instance | System.Reflection.BindingFlags.NonPublic)!;
        object?[] args = [Fixture.Location, (nint)0, (nint)0, null];
        var found = (bool)searchMethod.Invoke(fixture.Watcher, args)!;

        Check.That(found, "Search must still find the real matching tab after rejecting a stale cache entry.");
        Check.Equal(realTab, (nint)args[2]!, "Reuse must select the tab that actually holds the target folder.");
        Check.Equal(@"C:\Navigated-Elsewhere", staleInfo.Location, "The stale tab's cached location must be refreshed.");

        // When no tab actually holds the requested folder, search must return false instead of reusing the stale tab.
        realInfo.Location = @"C:\Other-Folder";
        var noMatchArgs = new object?[] { @"C:\Brand-New-Folder", (nint)0, (nint)0, null };
        staleInfo.Location = @"C:\Brand-New-Folder";
        Check.That(!(bool)searchMethod.Invoke(fixture.Watcher, noMatchArgs)!,
            "A stale cached path must not hijack reuse when no tab actually shows the folder.");
        return Task.CompletedTask;
    }, tabCount: 2);

    private static Task<bool> Activate(Fixture fixture, RemoteExplorerFrame frame, nint tab, int index) =>
        (Task<bool>)fixture.Invoke("ActivateAppendedTabAsync", frame.Handle, WindowIdentity.Capture(frame.Handle),
            tab, WindowIdentity.Capture(tab), index)!;
}
