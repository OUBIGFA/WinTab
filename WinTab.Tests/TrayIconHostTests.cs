using System;
using System.Collections.Generic;
using System.Threading.Tasks;
using Hardcodet.Wpf.TaskbarNotification;
using WinTab.UI.Views.Controls;

internal static class TrayIconHostTests
{
    public static IEnumerable<(string Name, Func<Task> Body)> All()
    {
        yield return ("hidden tray icon does not create a taskbar icon on startup", HiddenStartupCreatesNoIcon);
        yield return ("hiding tray icon closes menu before disposing the taskbar icon", HideDisposesIconAndClosesMenu);
        yield return ("re-showing tray icon recreates a fresh taskbar icon with updated tooltip", ReShowRecreatesIconWithTooltip);
        yield return ("disposed tray icon host releases the icon and ignores later updates", DisposedHostIgnoresLaterUpdates);
    }

    private static Task HiddenStartupCreatesNoIcon()
    {
        var created = 0;
        using var host = new TrayIconHost(() =>
        {
            created++;
            return new FakeTrayIconSurface();
        });

        host.SetToolTipText("WinTab");
        host.SetVisible(false);

        Check.Equal(0, created, "Starting with tray icon disabled must never instantiate TaskbarIcon.");
        Check.That(!host.IsActive, "Hidden tray icon host must not report an active surface.");
        Check.That(!host.TryShowBalloonTip("Title", "Body", BalloonIcon.Info),
            "Balloon tips must not be sent while the tray icon is hidden.");
        return Task.CompletedTask;
    }

    private static Task HideDisposesIconAndClosesMenu()
    {
        var events = new List<string>();
        FakeTrayIconSurface? surface = null;
        using var host = new TrayIconHost(
            () => surface = new FakeTrayIconSurface(() => events.Add("dispose")),
            () => events.Add("close-menu"));

        host.SetToolTipText("WinTab");
        host.SetVisible(true);
        Check.That(host.IsActive && surface != null && surface.ToolTipText == "WinTab",
            "Showing the tray icon must create the surface and apply the current tooltip.");

        host.SetVisible(false);
        host.SetVisible(false);

        Check.That(!host.IsActive, "Hiding the tray icon must clear the active surface.");
        Check.That(surface!.Disposed, "Hiding must dispose TaskbarIcon so TaskbarCreated cannot resurrect it.");
        Check.That(string.Join(",", events) == "close-menu,dispose",
            "An open context menu must be closed before disposing the taskbar icon: " + string.Join(",", events));
        return Task.CompletedTask;
    }

    private static Task ReShowRecreatesIconWithTooltip()
    {
        var surfaces = new List<FakeTrayIconSurface>();
        using var host = new TrayIconHost(() =>
        {
            var created = new FakeTrayIconSurface();
            surfaces.Add(created);
            return created;
        });

        host.SetToolTipText("WinTab v1");
        host.SetVisible(true);
        host.SetVisible(false);
        host.SetToolTipText("WinTab v2");
        host.SetVisible(true);

        Check.Equal(2, surfaces.Count, "Re-enabling the tray icon must create a fresh TaskbarIcon.");
        Check.That(surfaces[0].Disposed && !surfaces[1].Disposed, "Only the current tray icon may remain active.");
        Check.Equal("WinTab v2", surfaces[1].ToolTipText, "Tooltip changes while hidden must apply on re-show.");
        Check.That(host.TryShowBalloonTip("Recovery", "Done", BalloonIcon.Info) && surfaces[1].BalloonCount == 1,
            "Balloon tips must route to the recreated tray icon.");
        return Task.CompletedTask;
    }

    private static Task DisposedHostIgnoresLaterUpdates()
    {
        var created = 0;
        FakeTrayIconSurface? surface = null;
        var host = new TrayIconHost(() =>
        {
            created++;
            return surface = new FakeTrayIconSurface();
        });

        host.SetVisible(true);
        host.Dispose();
        host.SetVisible(true);
        host.SetToolTipText("After dispose");

        Check.Equal(1, created, "A disposed tray icon host must never create a new TaskbarIcon.");
        Check.That(surface!.Disposed && !host.IsActive, "Disposing the host must dispose its active surface.");
        Check.That(!host.TryShowBalloonTip("Title", "Body", BalloonIcon.Info),
            "A disposed host must refuse balloon tips.");
        return Task.CompletedTask;
    }

    private sealed class FakeTrayIconSurface(Action? onDispose = null) : ITrayIconSurface
    {
        public string ToolTipText { get; set; } = string.Empty;
        public int BalloonCount { get; private set; }
        public bool Disposed { get; private set; }

        public void ShowBalloonTip(string title, string message, BalloonIcon symbol) => BalloonCount++;

        public void Dispose()
        {
            if (Disposed)
                return;
            Disposed = true;
            onDispose?.Invoke();
        }
    }
}
