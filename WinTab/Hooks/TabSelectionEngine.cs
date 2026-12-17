using System;
using System.Threading;
using System.Threading.Tasks;

namespace WinTab.Hooks;

internal static class TabSelectionEngine
{
    public static async Task<bool> CycleToTabAsync(
        nint targetTab,
        Func<nint[]> getAllTabs,
        Func<nint> getActiveTab,
        Func<int, bool> trySelectByIndex,
        int totalTimeoutMs = 500,
        int pollSleepMs = 5,
        int firstStepTimeoutMs = 0,
        CancellationToken cancellationToken = default)
    {
        if (targetTab == 0) return false;

        var tabs = getAllTabs();
        if (Array.IndexOf(tabs, targetTab) < 0) return false;

        if (getActiveTab() == targetTab) return true;

        var firstStep = firstStepTimeoutMs > 0
            ? firstStepTimeoutMs
            : Math.Max(20, totalTimeoutMs / Math.Max(1, tabs.Length));

        var startedAt = Environment.TickCount64;
        var globalDeadline = startedAt + totalTimeoutMs;
        var delayedFirstStep = false;

        for (var i = 0; i < tabs.Length; i++)
        {
            if (cancellationToken.IsCancellationRequested)
                return false;

            var activeTab = getActiveTab();
            if (activeTab == targetTab)
                return true;

            if (Environment.TickCount64 >= globalDeadline)
                return getActiveTab() == targetTab;

            if (!trySelectByIndex(i))
                return false;

            var previousTab = activeTab;
            // Index zero may already be active. Every subsequent index must change the active HWND
            // before another switch is queued; a slow Explorer keeps the remaining selection budget.
            var stepDeadline = i == 0 ? Math.Min(globalDeadline, Environment.TickCount64 + firstStep) : globalDeadline;
            var observedChange = false;
            while (Environment.TickCount64 < stepDeadline)
            {
                if (cancellationToken.IsCancellationRequested)
                    return false;

                var observed = getActiveTab();
                if (observed == targetTab)
                    return true;

                if (observed != previousTab && observed != 0)
                {
                    observedChange = true;
                    break;
                }

                await Task.Delay(pollSleepMs, cancellationToken).ConfigureAwait(false);
            }

            if (i == 0 && !observedChange)
                delayedFirstStep = true;
        }

        // If index zero took longer than firstStepTimeoutMs, each later step may have observed the
        // previous queued switch while its own command was still in flight. Wait for the trailing switch.
        if (delayedFirstStep)
        {
            var settledTab = getActiveTab();
            while (settledTab != targetTab && Environment.TickCount64 < globalDeadline)
            {
                if (cancellationToken.IsCancellationRequested)
                    return false;

                await Task.Delay(pollSleepMs, cancellationToken).ConfigureAwait(false);
                var observed = getActiveTab();
                if (observed == targetTab)
                    return true;
                if (observed != settledTab && observed != 0)
                    break;
            }
        }

        return getActiveTab() == targetTab;
    }
}
