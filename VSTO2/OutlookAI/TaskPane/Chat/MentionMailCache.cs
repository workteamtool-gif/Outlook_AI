using System;
using System.Collections.Generic;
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
        private static bool _hasLoaded;
        private static bool _running;
        private static Func<IReadOnlyList<MessageSummary>> _pendingLoad;
        private static string _pendingLogSource;
        private static int _preloadGeneration;

        /// <summary>Raised (background thread, outside any lock) after the cache is (re)loaded. Handlers must marshal to the UI thread themselves (controllers do via RunScript).</summary>
        internal static event Action Preloaded;

        /// <summary>True once at least one preload has completed (even if the folder had 0 mails) or tests seeded the cache.</summary>
        internal static bool HasLoaded
        {
            get
            {
                lock (Sync)
                {
                    return _hasLoaded;
                }
            }
        }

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
        /// replaces the pending delegate and bumps the generation so the
        /// newest request wins and stale results are discarded.
        /// <paramref name="load"/> runs the actual read (blocking, background
        /// thread) and returns summaries.
        /// </summary>
        internal static void PreloadAsync(Func<IReadOnlyList<MessageSummary>> load, string logSource)
        {
            if (load == null) return;
            lock (Sync)
            {
                _preloadGeneration++;
                _pendingLoad = load;
                _pendingLogSource = logSource;
                if (_running)
                {
                    return; // in flight; loop will run the latest pending load next
                }
                _running = true;
            }
            _ = RunPreloadLoopAsync();
        }

        private static async Task RunPreloadLoopAsync()
        {
            try
            {
                while (true)
                {
                    Func<IReadOnlyList<MessageSummary>> load;
                    string logSource;
                    int generation;
                    lock (Sync)
                    {
                        if (_pendingLoad == null)
                        {
                            _running = false;
                            return;
                        }
                        load = _pendingLoad;
                        logSource = _pendingLogSource;
                        generation = _preloadGeneration;
                        _pendingLoad = null;
                        _pendingLogSource = null;
                    }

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

                    Action handlersToInvoke = null;
                    bool done = false;
                    lock (Sync)
                    {
                        if (generation == _preloadGeneration)
                        {
                            if (failure == null && loaded != null)
                            {
                                _mails = Trim(loaded);
                                _hasLoaded = true;
                                TraceLog.Write("MentionMailCache preloaded count=" + _mails.Count, logSource);
                                handlersToInvoke = Preloaded;
                            }
                            else if (failure != null)
                            {
                                TraceLog.Write("MentionMailCache preload failed: " + failure.Message, logSource);
                            }
                            _running = false;
                            done = true;
                        }
                        else if (_pendingLoad == null)
                        {
                            // Invalidated without a replacement load (e.g. SeedForTests):
                            // discard stale result and exit cleanly.
                            _running = false;
                            done = true;
                        }
                        // Otherwise a newer preload was requested while we loaded:
                        // discard these results and loop to run the latest _pendingLoad.
                    }

                    if (handlersToInvoke != null)
                    {
                        foreach (Action handler in handlersToInvoke.GetInvocationList())
                        {
                            try { handler(); }
                            catch (Exception raiseEx) { TraceLog.Write("MentionMailCache Preloaded handler failed: " + raiseEx.Message, logSource); }
                        }
                    }

                    if (done) return;
                }
            }
            catch (Exception ex)
            {
                TraceLog.Write("MentionMailCache preload loop failed: " + ex.Message, "MentionMailCache");
                lock (Sync)
                {
                    _running = false;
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
                _pendingLoad = null;
                _pendingLogSource = null;
                _mails = mails != null ? new List<MessageSummary>(mails) : new List<MessageSummary>();
                _hasLoaded = mails != null;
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
