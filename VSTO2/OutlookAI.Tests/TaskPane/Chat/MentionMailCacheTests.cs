using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using OutlookAI.Services.Tools;
using OutlookAI.TaskPane.Chat;
using Xunit;

namespace OutlookAI.Tests.TaskPane.Chat
{
    public class MentionMailCacheTests
    {
        [Fact]
        public void Filter_EmptyQuery_ReturnsFirst20()
        {
            MentionMailCache.SeedForTests(Enumerable.Range(1, 25).Select(Make).ToList());
            try
            {
                var results = MentionMailCache.Filter("");

                Assert.Equal(20, results.Count);
                Assert.Equal("id1", (string)results[0]["id"]);
                Assert.Equal("Subject 1", (string)results[0]["subject"]);
            }
            finally
            {
                MentionMailCache.SeedForTests(null);
            }
        }

        [Fact]
        public void Filter_Query_MatchesSubjectOrFromCaseInsensitively()
        {
            MentionMailCache.SeedForTests(new[]
            {
                Make(1), Make(2),
                new MessageSummary { Id = "id3", Subject = "Budget Q3", From = "Dana Levi", ReceivedAt = DateTimeOffset.Now },
            });
            try
            {
                var bySubject = MentionMailCache.Filter("budget");
                var byFrom = MentionMailCache.Filter("DANA");

                Assert.Single(bySubject);
                Assert.Equal("id3", (string)bySubject[0]["id"]);
                Assert.Single(byFrom);
                Assert.Equal("id3", (string)byFrom[0]["id"]);
            }
            finally
            {
                MentionMailCache.SeedForTests(null);
            }
        }

        [Fact]
        public void Filter_NoMatch_ReturnsEmpty()
        {
            MentionMailCache.SeedForTests(new[] { Make(1) });
            try
            {
                Assert.Empty(MentionMailCache.Filter("zzz-no-match"));
                Assert.Empty(MentionMailCache.Filter(null).Where(r => (string)r["id"] != "id1"));
            }
            finally
            {
                MentionMailCache.SeedForTests(null);
            }
        }

        [Fact]
        public async Task Preload_LoadsInBackground_AndTrimsTo20()
        {
            MentionMailCache.SeedForTests(null);
            Assert.False(MentionMailCache.HasLoaded);
            var loaded = new TaskCompletionSource<bool>(TaskCreationOptions.RunContinuationsAsynchronously);
            Action onPreloaded = () => loaded.TrySetResult(true);
            MentionMailCache.Preloaded += onPreloaded;
            try
            {
                MentionMailCache.PreloadAsync(
                    () => Enumerable.Range(1, 30).Select(Make).ToList(), "Tests");

                var done = await Task.WhenAny(loaded.Task, Task.Delay(TimeSpan.FromSeconds(5)));
                Assert.Same(loaded.Task, done);
                Assert.True(MentionMailCache.HasLoaded);
                Assert.Equal(20, MentionMailCache.Snapshot().Count);
            }
            finally
            {
                MentionMailCache.Preloaded -= onPreloaded;
                MentionMailCache.SeedForTests(null);
            }
        }

        [Fact]
        public async Task Preload_Failure_KeepsPreviousCache()
        {
            var previous = new[] { Make(7) };
            MentionMailCache.SeedForTests(previous);
            var attempted = new TaskCompletionSource<bool>(TaskCreationOptions.RunContinuationsAsynchronously);
            try
            {
                MentionMailCache.PreloadAsync(() =>
                {
                    attempted.TrySetResult(true);
                    throw new InvalidOperationException("search blew up");
                }, "Tests");

                var done = await Task.WhenAny(attempted.Task, Task.Delay(TimeSpan.FromSeconds(5)));
                Assert.Same(attempted.Task, done);
                // Give the loop a moment to record the failure; cache must survive.
                await Task.Delay(200);
                Assert.Equal("id7", MentionMailCache.Snapshot()[0].Id);
            }
            finally
            {
                MentionMailCache.SeedForTests(null);
            }
        }

        [Fact]
        public async Task Preload_CoalescesConcurrentRequests_AndRunsLatestDelegate()
        {
            MentionMailCache.SeedForTests(null);
            var firstStarted = new ManualResetEventSlim(false);
            var releaseFirst = new ManualResetEventSlim(false);
            var activeCount = 0;
            var maxActive = 0;
            var secondCalls = 0;
            var thirdCalls = 0;
            var loaded = new TaskCompletionSource<bool>(TaskCreationOptions.RunContinuationsAsynchronously);
            Action onPreloaded = () => loaded.TrySetResult(true);
            MentionMailCache.Preloaded += onPreloaded;

            try
            {
                MentionMailCache.PreloadAsync(() =>
                {
                    var active = Interlocked.Increment(ref activeCount);
                    if (active > maxActive) maxActive = active;
                    firstStarted.Set();
                    releaseFirst.Wait(TimeSpan.FromSeconds(5));
                    Interlocked.Decrement(ref activeCount);
                    return new[] { Make(1) };
                }, "Tests");

                Assert.True(firstStarted.Wait(TimeSpan.FromSeconds(5)));

                // Queue two newer requests while the first is in flight.
                // Neither may run concurrently with the first, and the third
                // (latest) must supersede the second.
                MentionMailCache.PreloadAsync(() =>
                {
                    Interlocked.Increment(ref secondCalls);
                    return new[] { Make(2) };
                }, "Tests");

                MentionMailCache.PreloadAsync(() =>
                {
                    var active = Interlocked.Increment(ref activeCount);
                    if (active > maxActive) maxActive = active;
                    Interlocked.Increment(ref thirdCalls);
                    Interlocked.Decrement(ref activeCount);
                    return new[] { Make(3) };
                }, "Tests");

                releaseFirst.Set();

                var done = await Task.WhenAny(loaded.Task, Task.Delay(TimeSpan.FromSeconds(5)));
                Assert.Same(loaded.Task, done);
                Assert.Equal(1, maxActive);
                Assert.Equal(0, Volatile.Read(ref secondCalls));
                Assert.Equal(1, Volatile.Read(ref thirdCalls));
                Assert.Single(MentionMailCache.Snapshot());
                Assert.Equal("id3", MentionMailCache.Snapshot()[0].Id);
            }
            finally
            {
                releaseFirst.Set();
                MentionMailCache.Preloaded -= onPreloaded;
                MentionMailCache.SeedForTests(null);
            }
        }

        [Fact]
        public async Task Preload_RaisesPreloadedOutsideLock_NoDeadlockAcrossThreads()
        {
            MentionMailCache.SeedForTests(null);
            var handlerRan = new TaskCompletionSource<bool>(TaskCreationOptions.RunContinuationsAsynchronously);
            Action onPreloaded = () =>
            {
                // Access Snapshot() from a DIFFERENT thread synchronously inside
                // the Preloaded handler; if Preloaded were invoked while holding
                // Sync, this would deadlock.
                var count = Task.Run(() => MentionMailCache.Snapshot().Count).GetAwaiter().GetResult();
                if (count == 1) handlerRan.TrySetResult(true);
            };
            MentionMailCache.Preloaded += onPreloaded;

            try
            {
                MentionMailCache.PreloadAsync(() => new[] { Make(42) }, "Tests");
                var done = await Task.WhenAny(handlerRan.Task, Task.Delay(TimeSpan.FromSeconds(5)));
                Assert.Same(handlerRan.Task, done);
            }
            finally
            {
                MentionMailCache.Preloaded -= onPreloaded;
                MentionMailCache.SeedForTests(null);
            }
        }

        [Fact]
        public async Task SeedForTests_DuringInFlightPreload_IsNotClobbered()
        {
            MentionMailCache.SeedForTests(null);
            var firstStarted = new ManualResetEventSlim(false);
            var releaseFirst = new ManualResetEventSlim(false);
            var invocations = 0;

            try
            {
                MentionMailCache.PreloadAsync(() =>
                {
                    Interlocked.Increment(ref invocations);
                    firstStarted.Set();
                    releaseFirst.Wait(TimeSpan.FromSeconds(5));
                    return new[] { Make(1) };
                }, "Tests");

                Assert.True(firstStarted.Wait(TimeSpan.FromSeconds(5)));
                MentionMailCache.SeedForTests(new[] { Make(99) });
                releaseFirst.Set();

                await Task.Delay(150);
                Assert.Equal(1, Volatile.Read(ref invocations));
                Assert.Single(MentionMailCache.Snapshot());
                Assert.Equal("id99", MentionMailCache.Snapshot()[0].Id);
            }
            finally
            {
                releaseFirst.Set();
                MentionMailCache.SeedForTests(null);
            }
        }

        private static MessageSummary Make(int n)
        {
            return new MessageSummary
            {
                Id = "id" + n,
                Subject = "Subject " + n,
                From = "Sender " + n,
                ReceivedAt = new DateTimeOffset(2026, 1, 1, 0, 0, 0, TimeSpan.Zero).AddSeconds(n),
            };
        }
    }
}
