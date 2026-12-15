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

            var results = MentionMailCache.Filter("");

            Assert.Equal(20, results.Count);
            Assert.Equal("id1", (string)results[0]["id"]);
            Assert.Equal("Subject 1", (string)results[0]["subject"]);
        }

        [Fact]
        public void Filter_Query_MatchesSubjectOrFromCaseInsensitively()
        {
            MentionMailCache.SeedForTests(new[]
            {
                Make(1), Make(2),
                new MessageSummary { Id = "id3", Subject = "Budget Q3", From = "Dana Levi", ReceivedAt = DateTimeOffset.Now },
            });

            var bySubject = MentionMailCache.Filter("budget");
            var byFrom = MentionMailCache.Filter("DANA");

            Assert.Single(bySubject);
            Assert.Equal("id3", (string)bySubject[0]["id"]);
            Assert.Single(byFrom);
            Assert.Equal("id3", (string)byFrom[0]["id"]);
        }

        [Fact]
        public void Filter_NoMatch_ReturnsEmpty()
        {
            MentionMailCache.SeedForTests(new[] { Make(1) });

            Assert.Empty(MentionMailCache.Filter("zzz-no-match"));
            Assert.Empty(MentionMailCache.Filter(null).Where(r => (string)r["id"] != "id1"));
        }

        [Fact]
        public async Task Preload_LoadsInBackground_AndTrimsTo20()
        {
            MentionMailCache.SeedForTests(null);
            var loaded = new TaskCompletionSource<bool>();
            MentionMailCache.Preloaded += () => loaded.TrySetResult(true);
            try
            {
                MentionMailCache.PreloadAsync(
                    () => Enumerable.Range(1, 30).Select(Make).ToList(), "Tests");

                var done = await Task.WhenAny(loaded.Task, Task.Delay(TimeSpan.FromSeconds(5)));
                Assert.Same(loaded.Task, done);
                Assert.Equal(20, MentionMailCache.Snapshot().Count);
            }
            finally
            {
                MentionMailCache.SeedForTests(null);
            }
        }

        [Fact]
        public async Task Preload_Failure_KeepsPreviousCache()
        {
            var previous = new[] { Make(7) };
            MentionMailCache.SeedForTests(previous);
            var attempted = new TaskCompletionSource<bool>();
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
            MentionMailCache.SeedForTests(null);
        }

        private static MessageSummary Make(int n)
        {
            return new MessageSummary
            {
                Id = "id" + n,
                Subject = "Subject " + n,
                From = "Sender " + n,
                ReceivedAt = new DateTimeOffset(2026, 1, 1, 0, 0, n, TimeSpan.Zero),
            };
        }
    }
}
