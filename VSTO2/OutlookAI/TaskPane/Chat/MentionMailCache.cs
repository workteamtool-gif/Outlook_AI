using System;
using System.Collections.Generic;
using System.Threading;
using System.Threading.Tasks;
using Newtonsoft.Json.Linq;
using OutlookAI.Diagnostics;
using OutlookAI.Services.Tools;

namespace OutlookAI.TaskPane.Chat
{
    /// <summary>
    /// Preloaded first-20 mail titles for the @-mention dropdown.
    ///
    /// Why: typing @ used to fire a live AdvancedSearch per keystroke.
    /// Even off the UI thread that search marshals folder enumeration and
    /// projection onto the Outlook UI thread, so typing still felt stuck
    /// (and an empty query returned whatever AdvancedSearch surfaced
    /// first, not the newest mails). Instead the controllers preload the
    /// 20 newest mails of the current folder once (on ready / folder
    /// switch, background thread, deduplicated + coalesced), and every
    /// @ keystroke is answered instantly from this in-memory list by
    /// filtering subject/sender locally. No COM work happens while typing.
    ///
    /// The cache is process-wide (static) so the Inbox Copilot and every
    /// compose pane share one preload. It holds only short ids + display
    /// strings (subject/sender/date) — never bodies.
    /// </summary>
    internal static class MentionMailCache
    {
        internal const int MaxPreloaded = 20;

        private static readonly object Sync = new object();
        private static List<MessageSummary> _mails = new List<MessageSummary>();
        private static Task _preloadTask;
        private static int _preloadGeneration;

        /// <summary>Raised (background thread) after the cache is (re)loaded. Handlers must marshal to the UI thread themselves (controllers do via RunScript).</summary>
        internal static event Action Preloaded;

        /// <summary>Snapshot of the preloaded mails (newest first). Never null.</summary>
        internal static IReadOnlyList<MessageSummary> Snapshot()
        {
            lock (Sync)
            {
                return _mails.ToArray();
            }
        }

        /// <summary>
        /// (Re)preload the newest <see cref="MaxPreloaded"/> mails. At most
        /// one preload runs at a time; a call made while one is in flight
        /// only bumps the generation so the newest request wins and stale
        /// results are discarded. <paramref name="load"/> runs the actual
        /// search (blocking, background thread) and returns summaries.
        /// </summary>
        internal static void PreloadAsync(Func<IReadOnlyList<MessageSummary>> load, string logSource)
        {
            if (load == null) return;
            TaskCompletionSource<object> starter = null;
            lock (Sync)
            {
                _preloadGeneration++;
                if (_preloadTask != null && !_preloadTask.IsCompleted)
                {
                    return; // in flight; its completion starts the latest load
                }
                starter = new TaskCompletionSource<object>();
                _preloadTask = starter.Task;
            }
            _ = RunPreloadLoopAsync(load, logSource, starter);
        }

        private static async Task RunPreloadLoopAsync(
            Func<IReadOnlyList<MessageSummary>> load, string logSource, TaskCompletionSource<object> gate)
        {
            try
            {
                while (true)
                {
                    int generation;
                    lock (Sync) { generation = _preloadGeneration; }
                    gate.TrySetResult(null);

                    IReadOnlyList<MessageSummary> loaded = null;
                    Exception failure = null;
                    try
                    {
                        loaded = await Task.Run(() => load()).ConfigureAwait(false);
                    }
                    catch (Exception ex)
                    {
                        failure = ex;
                    }

                    lock (Sync)
                    {
                        if (generation == _preloadGeneration)
                        {
                            bool raised = false;
                            if (failure == null && loaded != null)
                            {
                                _mails = Trim(loaded);
                                TraceLog.Write("MentionMailCache preloaded count=" + _mails.Count, logSource);
                                raised = true;
                            }
                            else if (failure != null)
                            {
                                TraceLog.Write("MentionMailCache preload failed: " + failure.Message, logSource);
                            }
                            if (_preloadTask == gate.Task) _preloadTask = null;
                            if (raised)
                            {
                                try { Preloaded?.Invoke(); }
                                catch (Exception raiseEx) { TraceLog.Write("MentionMailCache Preloaded handler failed: " + raiseEx.Message, logSource); }
                            }
                            return;
                        }
                        // A newer preload was requested while we loaded:
                        // discard these results and load again for it.
                    }
                }
            }
            catch (Exception ex)
            {
                TraceLog.Write("MentionMailCache preload loop failed: " + ex.Message, logSource);
                lock (Sync)
                {
                    if (_preloadTask == gate.Task) _preloadTask = null;
                }
            }
        }

        /// <summary>
        /// Answer an @ query from the cache: empty query = first 20;
        /// otherwise subject/sender substring match (case-insensitive),
        /// newest first, capped at <see cref="MaxPreloaded"/>.
        /// </summary>
        internal static JArray Filter(string query)
        {
            var q = (query ?? "").Trim();
            var results = new JArray();
            foreach (var m in Snapshot())
            {
                if (results.Count >= MaxPreloaded) break;
                if (q.Length > 0
                    && (m.Subject ?? "").IndexOf(q, StringComparison.OrdinalIgnoreCase) < 0
                    && (m.From ?? "").IndexOf(q, StringComparison.OrdinalIgnoreCase) < 0)
                {
                    continue;
                }
                results.Add(new JObject(
                    new JProperty("id", m.Id ?? ""),
                    new JProperty("subject", m.Subject ?? ""),
                    new JProperty("from", m.From ?? ""),
                    new JProperty("received_at", m.ReceivedAt.ToString("o"))));
            }
            return results;
        }

        /// <summary>Test seam: replace the cached list and cancel any in-flight preload.</summary>
        internal static void SeedForTests(IEnumerable<MessageSummary> mails)
        {
            lock (Sync)
            {
                _preloadGeneration++;
                _preloadTask = null;
                _mails = mails != null ? new List<MessageSummary>(mails) : new List<MessageSummary>();
            }
        }

        private static List<MessageSummary> Trim(IReadOnlyList<MessageSummary> loaded)
        {
            var result = new List<MessageSummary>();
            foreach (var m in loaded)
            {
                if (m == null || string.IsNullOrEmpty(m.Id)) continue;
                result.Add(m);
                if (result.Count >= MaxPreloaded) break;
            }
            return result;
        }
    }
}
