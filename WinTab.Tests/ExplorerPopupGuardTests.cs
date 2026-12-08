using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using WinTab.Hooks;

/// <summary>
/// Exercises <see cref="ExplorerPopupGuard"/> zombie-popup detection, two-phase UIA confirmation,
/// window-identity safety, deduplication, and zero-UIA owner sweeps without touching live Explorer.
/// </summary>
internal static class ExplorerPopupGuardTests
{
    public static IEnumerable<(string Name, Func<Task> Body)> All()
    {
        yield return ("zombie Explorer popup confirmed empty twice is hidden", ZombiePopupConfirmedEmptyTwiceIsHidden);
        yield return ("live Explorer popup with XAML content is never hidden", LivePopupWithContentIsNeverHidden);
        yield return ("slow-mounting popup that populates before confirm pass is never hidden", SlowMountingPopupIsNeverHidden);
        yield return ("transient popup that closes before confirm pass is never hidden", TransientPopupClosingItselfIsNeverHidden);
        yield return ("UIA read failure fails safe and never hides popup", UiaFailureFailsSafeWithoutHiding);
        yield return ("recycled popup identity before hide aborts cleanup", RecycledPopupIdentityAbortsHide);
        yield return ("recycled owner identity before hide aborts cleanup", RecycledOwnerIdentityAbortsHide);
        yield return ("duplicate show notifications for one popup coalesce into one inspection", DuplicateNotificationsCoalesce);
        yield return ("owner sweep with no visible candidate popups performs zero UIA reads", OwnerSweepWithNoCandidatesDoesZeroUiaWork);
        yield return ("disposal cancels pending popup inspection without hiding", DisposalCancelsPendingInspection);
    }

    private static async Task ZombiePopupConfirmedEmptyTwiceIsHidden()
    {
        var env = new FakePopupEnvironment();
        env.AddPopup(popup: 0x1001, owner: 0x2001, PopupContentState.Empty, PopupContentState.Empty);
        using var guard = new ExplorerPopupGuard(env, settleDelayMs: 5, confirmDelayMs: 5);

        var hidden = await guard.InspectAndHideIfZombieAsync(0x1001, 0x2001, CancellationToken.None);

        Check.That(hidden, "Confirmed zombie popup must be hidden.");
        Check.Equal(1, env.HiddenPopups.Count, "Popup must be hidden exactly once.");
        Check.Equal((nint)0x1001, env.HiddenPopups[0], "The exact zombie popup handle must be hidden.");
        Check.Equal(2, env.ReadCount, "Two confirmation UIA reads must run before hiding.");
    }

    private static async Task LivePopupWithContentIsNeverHidden()
    {
        var env = new FakePopupEnvironment();
        env.AddPopup(popup: 0x1002, owner: 0x2001, PopupContentState.HasContent);
        using var guard = new ExplorerPopupGuard(env, settleDelayMs: 5, confirmDelayMs: 5);

        var hidden = await guard.InspectAndHideIfZombieAsync(0x1002, 0x2001, CancellationToken.None);

        Check.That(!hidden, "Live popup with XAML content must never be hidden.");
        Check.Equal(0, env.HiddenPopups.Count, "Live popup must not receive SW_HIDE.");
        Check.Equal(1, env.ReadCount, "First HasContent reading should stop immediately.");
    }

    private static async Task SlowMountingPopupIsNeverHidden()
    {
        var env = new FakePopupEnvironment();
        env.AddPopup(popup: 0x1003, owner: 0x2001, PopupContentState.Empty, PopupContentState.HasContent);
        using var guard = new ExplorerPopupGuard(env, settleDelayMs: 5, confirmDelayMs: 5);

        var hidden = await guard.InspectAndHideIfZombieAsync(0x1003, 0x2001, CancellationToken.None);

        Check.That(!hidden, "A popup that mounts XAML content before confirm pass must not be hidden.");
        Check.Equal(0, env.HiddenPopups.Count, "Slow-mounting popup must not receive SW_HIDE.");
        Check.Equal(2, env.ReadCount, "Both settle and confirm reads must execute.");
    }

    private static async Task TransientPopupClosingItselfIsNeverHidden()
    {
        var env = new FakePopupEnvironment();
        env.AddPopup(popup: 0x1004, owner: 0x2001, PopupContentState.Empty, PopupContentState.Empty);
        env.OnAfterRead = readIndex =>
        {
            if (readIndex == 1)
                env.SetCandidate(0x1004, false);
        };
        using var guard = new ExplorerPopupGuard(env, settleDelayMs: 5, confirmDelayMs: 5);

        var hidden = await guard.InspectAndHideIfZombieAsync(0x1004, 0x2001, CancellationToken.None);

        Check.That(!hidden, "A transient popup that closes itself before confirm pass must not be hidden.");
        Check.Equal(0, env.HiddenPopups.Count, "Already-closed popup must not receive SW_HIDE.");
    }

    private static async Task UiaFailureFailsSafeWithoutHiding()
    {
        var env = new FakePopupEnvironment();
        env.AddPopup(popup: 0x1005, owner: 0x2001, PopupContentState.Empty, PopupContentState.Unknown);
        using var guard = new ExplorerPopupGuard(env, settleDelayMs: 5, confirmDelayMs: 5);

        var hidden = await guard.InspectAndHideIfZombieAsync(0x1005, 0x2001, CancellationToken.None);

        Check.That(!hidden, "Unknown UIA result must fail safe and never hide the popup.");
        Check.Equal(0, env.HiddenPopups.Count, "UIA failure must not trigger SW_HIDE.");
    }

    private static async Task RecycledPopupIdentityAbortsHide()
    {
        var env = new FakePopupEnvironment();
        env.AddPopup(popup: 0x1006, owner: 0x2001, PopupContentState.Empty, PopupContentState.Empty);
        env.OnAfterRead = readIndex =>
        {
            if (readIndex == 2)
                env.InvalidateLiveness(0x1006);
        };
        using var guard = new ExplorerPopupGuard(env, settleDelayMs: 5, confirmDelayMs: 5);

        var hidden = await guard.InspectAndHideIfZombieAsync(0x1006, 0x2001, CancellationToken.None);

        Check.That(!hidden, "A recycled popup HWND must abort immediately before SW_HIDE.");
        Check.Equal(0, env.HiddenPopups.Count, "Recycled popup HWND must never be hidden.");
    }

    private static async Task RecycledOwnerIdentityAbortsHide()
    {
        var env = new FakePopupEnvironment();
        env.AddPopup(popup: 0x1007, owner: 0x2001, PopupContentState.Empty, PopupContentState.Empty);
        env.OnAfterRead = readIndex =>
        {
            if (readIndex == 2)
                env.InvalidateLiveness(0x2001);
        };
        using var guard = new ExplorerPopupGuard(env, settleDelayMs: 5, confirmDelayMs: 5);

        var hidden = await guard.InspectAndHideIfZombieAsync(0x1007, 0x2001, CancellationToken.None);

        Check.That(!hidden, "A recycled owner HWND must abort immediately before SW_HIDE.");
        Check.Equal(0, env.HiddenPopups.Count, "Popup whose owner changed identity must never be hidden.");
    }

    private static async Task DuplicateNotificationsCoalesce()
    {
        var env = new FakePopupEnvironment();
        env.AddPopup(popup: 0x1008, owner: 0x2001, PopupContentState.Empty, PopupContentState.Empty);
        using var hiddenSignal = new ManualResetEventSlim();
        env.OnHide = _ => hiddenSignal.Set();
        using var guard = new ExplorerPopupGuard(env, settleDelayMs: 30, confirmDelayMs: 10);

        guard.ObserveWindowShow(0x1008);
        guard.ObserveWindowShow(0x1008);
        guard.ObserveOwnerForeground(0x2001);
        guard.ScheduleOwnerSweep(0x2001);

        Check.That(hiddenSignal.Wait(2_000), "Coalesced inspection must complete and hide the zombie popup.");
        await Task.Delay(50);
        Check.Equal(1, env.HiddenPopups.Count, "Concurrent triggers for one popup must coalesce into one hide.");
        Check.Equal(2, env.ReadCount, "Coalesced triggers must only run one two-phase UIA pass.");
    }

    private static Task OwnerSweepWithNoCandidatesDoesZeroUiaWork()
    {
        var env = new FakePopupEnvironment();
        env.RegisterExplorer(0x2002);
        using var guard = new ExplorerPopupGuard(env, settleDelayMs: 5, confirmDelayMs: 5);

        guard.ObserveOwnerForeground(0x2002);
        guard.ScheduleSweepAllExplorerWindows();

        Check.Equal(0, env.ReadCount, "Sweeping Explorer windows with no visible popups must perform zero UIA reads.");
        Check.Equal(0, env.HiddenPopups.Count, "No hide calls may occur when there are no candidate popups.");
        return Task.CompletedTask;
    }

    private static async Task DisposalCancelsPendingInspection()
    {
        var env = new FakePopupEnvironment();
        env.AddPopup(popup: 0x1009, owner: 0x2001, PopupContentState.Empty, PopupContentState.Empty);
        var guard = new ExplorerPopupGuard(env, settleDelayMs: 150, confirmDelayMs: 50);

        guard.ObserveWindowShow(0x1009);
        await Task.Delay(20);
        guard.Dispose();
        await Task.Delay(220);

        Check.Equal(0, env.ReadCount, "Disposing during settle wait must prevent UIA reads.");
        Check.Equal(0, env.HiddenPopups.Count, "Disposing must cancel pending hides.");
    }

    private sealed class FakePopupEnvironment : IExplorerPopupGuardEnvironment
    {
        private readonly HashSet<nint> _explorers = [];
        private readonly Dictionary<nint, nint> _owners = [];
        private readonly Dictionary<nint, bool> _candidates = [];
        private readonly Dictionary<nint, Queue<PopupContentState>> _states = [];
        private readonly ConcurrentDictionary<nint, bool> _alive = new();
        private int _readCount;

        public List<nint> HiddenPopups { get; } = [];
        public int ReadCount => Volatile.Read(ref _readCount);
        public Action<int>? OnAfterRead { get; set; }
        public Action<nint>? OnHide { get; set; }

        public void RegisterExplorer(nint owner)
        {
            _explorers.Add(owner);
            _alive[owner] = true;
        }

        public void AddPopup(nint popup, nint owner, params PopupContentState[] states)
        {
            RegisterExplorer(owner);
            _owners[popup] = owner;
            _candidates[popup] = true;
            _alive[popup] = true;
            _states[popup] = new Queue<PopupContentState>(states);
        }

        public void SetCandidate(nint popup, bool isCandidate) => _candidates[popup] = isCandidate;
        public void InvalidateLiveness(nint handle) => _alive[handle] = false;

        public bool IsPopupWindow(nint handle) => _owners.ContainsKey(handle);
        public nint GetOwnerWindow(nint popup) => _owners.TryGetValue(popup, out var owner) ? owner : 0;
        public bool IsExplorerWindow(nint handle) => _explorers.Contains(handle);
        public bool IsZombieCandidate(nint popup, nint owner) =>
            _owners.TryGetValue(popup, out var actualOwner) && actualOwner == owner &&
            _candidates.TryGetValue(popup, out var candidate) && candidate;

        public IEnumerable<nint> FindVisibleOwnedPopups(nint owner) =>
            _owners.Where(pair => pair.Value == owner && IsZombieCandidate(pair.Key, owner)).Select(pair => pair.Key).ToArray();

        public IEnumerable<nint> GetAllExplorerWindows() => _explorers.ToArray();
        public Func<bool> CaptureLiveness(nint handle) => () => _alive.TryGetValue(handle, out var alive) && alive;

        public PopupContentState ReadPopupContentState(nint popup)
        {
            var index = Interlocked.Increment(ref _readCount);
            var state = _states.TryGetValue(popup, out var queue) && queue.Count > 0
                ? queue.Dequeue()
                : PopupContentState.Unknown;
            OnAfterRead?.Invoke(index);
            return state;
        }

        public bool HidePopup(nint popup)
        {
            HiddenPopups.Add(popup);
            _candidates[popup] = false;
            OnHide?.Invoke(popup);
            return true;
        }
    }
}
