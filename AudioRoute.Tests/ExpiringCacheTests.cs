using System;
using System.Threading;
using Xunit;

namespace AudioRoute.Tests;

public sealed class ExpiringCacheTests
{
    [Fact]
    public void SetAndTryGetValue_ReturnsStoredItemBeforeExpiry()
    {
        var cache = new ExpiringCache<string, int>(TimeSpan.FromMinutes(1), capacity: 4, StringComparer.OrdinalIgnoreCase);

        cache.Set("alpha", 42);

        Assert.True(cache.TryGetValue("ALPHA", out var value));
        Assert.Equal(42, value);
    }

    [Fact]
    public void TryGetValue_ReturnsFalseAfterExpiration()
    {
        var cache = new ExpiringCache<string, string>(TimeSpan.FromMilliseconds(20), capacity: 4);

        cache.Set("k", "v");
        Thread.Sleep(50);

        Assert.False(cache.TryGetValue("k", out _));
    }

    [Fact]
    public void Set_EvictsLeastRecentlyUsedWhenCapacityExceeded()
    {
        var cache = new ExpiringCache<string, int>(TimeSpan.FromMinutes(5), capacity: 2);

        cache.Set("a", 1);
        cache.Set("b", 2);
        Assert.True(cache.TryGetValue("a", out _)); // Touch "a" so "b" is LRU
        cache.Set("c", 3);

        Assert.True(cache.TryGetValue("a", out _));
        Assert.False(cache.TryGetValue("b", out _));
        Assert.True(cache.TryGetValue("c", out _));
    }

    [Fact]
    public void RemoveWhere_RemovesMatchingEntriesOnly()
    {
        var cache = new ExpiringCache<int, string>(TimeSpan.FromMinutes(5), capacity: 10);
        cache.Set(1, "odd");
        cache.Set(2, "even");
        cache.Set(3, "odd");

        cache.RemoveWhere(k => k % 2 == 1);

        Assert.False(cache.TryGetValue(1, out _));
        Assert.True(cache.TryGetValue(2, out var evenVal));
        Assert.Equal("even", evenVal);
        Assert.False(cache.TryGetValue(3, out _));
    }
}
