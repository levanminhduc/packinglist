namespace ExcelController.UI;

public sealed class BusyGate
{
    private static readonly TimeSpan WaitPoll = TimeSpan.FromMilliseconds(25);

    private int _busy;
    private long _generation;

    public event EventHandler<bool>? BusyChanged;

    public bool IsBusy => Volatile.Read(ref _busy) == 1;

    public IDisposable? TryEnter() => Acquire(announce: true);

    public IDisposable? TryEnterQuiet() => Acquire(announce: false);

    public async Task<IDisposable?> WaitEnterAsync(TimeSpan timeout)
    {
        var deadline = DateTime.UtcNow + timeout;
        while (true)
        {
            var lease = TryEnter();
            if (lease is not null) return lease;

            var remaining = deadline - DateTime.UtcNow;
            if (remaining <= TimeSpan.Zero) return null;

            await Task.Delay(remaining < WaitPoll ? remaining : WaitPoll);
        }
    }

    private IDisposable? Acquire(bool announce)
    {
        if (Interlocked.CompareExchange(ref _busy, 1, 0) != 0) return null;

        var generation = Interlocked.Increment(ref _generation);
        if (announce) BusyChanged?.Invoke(this, true);
        return new Lease(this, generation, announce);
    }

    private void Release(long generation, bool announce)
    {
        if (Interlocked.Read(ref _generation) != generation) return;
        if (Interlocked.CompareExchange(ref _busy, 0, 1) != 1) return;
        if (announce) BusyChanged?.Invoke(this, false);
    }

    private sealed class Lease : IDisposable
    {
        private readonly BusyGate _gate;
        private readonly long _generation;
        private readonly bool _announce;
        private int _released;

        public Lease(BusyGate gate, long generation, bool announce)
        {
            _gate = gate;
            _generation = generation;
            _announce = announce;
        }

        public void Dispose()
        {
            if (Interlocked.Exchange(ref _released, 1) == 1) return;
            _gate.Release(_generation, _announce);
        }
    }
}
