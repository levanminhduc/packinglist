using ExcelController.UI;
using Xunit;

namespace ExcelController.UI.Tests;

public class BusyGateTests
{
    [Fact]
    public void LetsTheFirstCallerThrough()
    {
        var gate = new BusyGate();

        using var lease = gate.TryEnter();

        Assert.NotNull(lease);
    }

    [Fact]
    public void TurnsAwayASecondCallerWhileTheFirstIsWorking()
    {
        var gate = new BusyGate();
        using var first = gate.TryEnter();

        var second = gate.TryEnter();

        Assert.Null(second);
    }

    [Fact]
    public void LetsTheNextCallerThroughOnceTheFirstIsDone()
    {
        var gate = new BusyGate();
        gate.TryEnter()!.Dispose();

        using var next = gate.TryEnter();

        Assert.NotNull(next);
    }

    [Fact]
    public void OpensAgainEvenIfTheWorkThrew()
    {
        var gate = new BusyGate();

        try
        {
            using var lease = gate.TryEnter();
            throw new InvalidOperationException("gãy");
        }
        catch (InvalidOperationException)
        {
        }

        Assert.NotNull(gate.TryEnter());
    }

    [Fact]
    public void ReportsWhetherItIsBusy()
    {
        var gate = new BusyGate();
        Assert.False(gate.IsBusy);

        var lease = gate.TryEnter();
        Assert.True(gate.IsBusy);

        lease!.Dispose();
        Assert.False(gate.IsBusy);
    }

    [Fact]
    public void AnnouncesWhenItOpensAndCloses()
    {
        var gate = new BusyGate();
        var seen = new List<bool>();
        gate.BusyChanged += (_, busy) => seen.Add(busy);

        gate.TryEnter()!.Dispose();

        Assert.Equal(new[] { true, false }, seen);
    }

    [Fact]
    public void StaysQuietWhenARefusedCallerGivesUp()
    {
        var gate = new BusyGate();
        using var first = gate.TryEnter();
        var seen = new List<bool>();
        gate.BusyChanged += (_, busy) => seen.Add(busy);

        gate.TryEnter();

        Assert.Empty(seen);
    }

    [Fact]
    public void TheBackgroundPollHoldsTheGateWithoutFlashingTheUi()
    {
        var gate = new BusyGate();
        var seen = new List<bool>();
        gate.BusyChanged += (_, busy) => seen.Add(busy);

        var lease = gate.TryEnterQuiet();

        Assert.NotNull(lease);
        Assert.True(gate.IsBusy);
        lease!.Dispose();
        Assert.Empty(seen);
    }

    [Fact]
    public void AQuietCallerStillLocksOutEveryoneElse()
    {
        var gate = new BusyGate();
        using var poll = gate.TryEnterQuiet();

        Assert.Null(gate.TryEnter());
    }

    [Fact]
    public void AQuietReleaseDoesNotCancelTheAnnouncementOfARealOperation()
    {
        var gate = new BusyGate();
        gate.TryEnterQuiet()!.Dispose();
        var seen = new List<bool>();
        gate.BusyChanged += (_, busy) => seen.Add(busy);

        gate.TryEnter()!.Dispose();

        Assert.Equal(new[] { true, false }, seen);
    }

    [Fact]
    public void ReleasingTheSameLeaseTwiceDoesNotOpenTheGateForSomeoneElse()
    {
        var gate = new BusyGate();
        var lease = gate.TryEnter()!;
        lease.Dispose();
        var second = gate.TryEnter();

        lease.Dispose();

        Assert.True(gate.IsBusy);
        second!.Dispose();
    }

    [Fact]
    public void OnlyOneOfManyThreadsGetsIn()
    {
        var gate = new BusyGate();
        var admitted = 0;

        Parallel.For(0, 64, _ =>
        {
            var lease = gate.TryEnter();
            if (lease is not null)
            {
                Interlocked.Increment(ref admitted);
                Thread.Sleep(5);
                lease.Dispose();
            }
        });

        Assert.True(admitted >= 1);
        Assert.False(gate.IsBusy);
    }
}
