using ExcelController.UI;
using Xunit;

namespace ExcelController.UI.Tests;

public class BusyGateWaitTests
{
    private static readonly TimeSpan Generous = TimeSpan.FromSeconds(5);

    [Fact]
    public async Task EntersAtOnceWhenTheGateIsFree()
    {
        var gate = new BusyGate();

        using var lease = await gate.WaitEnterAsync(Generous);

        Assert.NotNull(lease);
        Assert.True(gate.IsBusy);
    }

    [Fact]
    public async Task EntersOnceTheHolderReleasesWithinTheTimeout()
    {
        var gate = new BusyGate();
        var holder = gate.TryEnterQuiet()!;

        var waiting = gate.WaitEnterAsync(Generous);
        await Task.Delay(100);
        Assert.False(waiting.IsCompleted);
        holder.Dispose();

        using var lease = await waiting.WaitAsync(Generous);

        Assert.NotNull(lease);
        Assert.True(gate.IsBusy);
    }

    [Fact]
    public async Task GivesUpWithNullWhenTheGateStaysHeldPastTheTimeout()
    {
        var gate = new BusyGate();
        using var holder = gate.TryEnter();

        var lease = await gate.WaitEnterAsync(TimeSpan.FromMilliseconds(150));

        Assert.Null(lease);
    }

    [Fact]
    public async Task TheHolderKeepsTheGateAfterAWaiterGivesUp()
    {
        var gate = new BusyGate();
        using var holder = gate.TryEnter();

        await gate.WaitEnterAsync(TimeSpan.FromMilliseconds(100));

        Assert.True(gate.IsBusy);
        Assert.Null(gate.TryEnter());
    }

    [Fact]
    public async Task TheGateOpensAgainWhenTheWaitersLeaseIsDisposed()
    {
        var gate = new BusyGate();

        var lease = await gate.WaitEnterAsync(Generous);
        lease!.Dispose();

        Assert.False(gate.IsBusy);
        Assert.NotNull(gate.TryEnter());
    }

    [Fact]
    public async Task OnlyOneOfTwoWaitersGetsInWhileTheFirstIsWorking()
    {
        var gate = new BusyGate();
        var holder = gate.TryEnterQuiet()!;

        var first = gate.WaitEnterAsync(TimeSpan.FromMilliseconds(400));
        var second = gate.WaitEnterAsync(TimeSpan.FromMilliseconds(400));
        await Task.Delay(50);
        holder.Dispose();

        var leases = await Task.WhenAll(first, second).WaitAsync(Generous);

        Assert.Equal(1, leases.Count(l => l is not null));
        foreach (var lease in leases) lease?.Dispose();
    }
}
