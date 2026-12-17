using System;
using System.Collections.Generic;
using System.IO;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;
using Newtonsoft.Json.Linq;
using OutlookAI.Services.Export;
using OutlookAI.Services.Tools;
using OutlookAI.TaskPane.Chat;
using OutlookAI.Tests.Helpers;
using OutlookAI.Tests.Services.Tools;
using Xunit;

namespace OutlookAI.Tests.TaskPane.Chat
{
    public class ExportBridgeTests
    {
        [Fact]
        public async Task ExportPdf_PostsBackFileCardScript()
        {
            var scripts = new List<string>();
            var surface = new Surface { Result = SavedResult() };
            var bridge = new ExportBridge(surface, new Policy(), s => { scripts.Add(s); return Task.CompletedTask; });

            var handled = await bridge.HandleAsync("export_pdf", new JObject(
                new JProperty("message_id", "msg_1"),
                new JProperty("filename_hint", "Report"),
                new JProperty("content_markdown", "# Hello")), CancellationToken.None);

            Assert.True(handled);
            Assert.Equal(1, surface.CallCount);
            Assert.Equal("Report", surface.ObservedArgs.FilenameHint);
            Assert.Equal("# Hello", surface.ObservedArgs.ContentMarkdown);
            Assert.Single(scripts);
            Assert.Contains("outlookai.onFileSaved", scripts[0]);
            Assert.Contains("msg_1", scripts[0]);
            Assert.Contains("Quotes.pdf", scripts[0]);
        }

        [Fact]
        public async Task ExportPdf_DoesNotBlockCaller_WhileRenderInFlight()
        {
            // Regression: the per-message PDF button froze Outlook because
            // ExportPdf ran synchronously on the UI/bridge thread (incl. a
            // .GetResult() on the WebView2 render). HandleAsync must return
            // control while the render is in flight, run it off the caller
            // thread, and still post onFileSaved when it completes.
            var scripts = new List<string>();
            var surface = new Surface
            {
                Result = SavedResult(),
                Gate = new TaskCompletionSource<object>(),
                Started = new TaskCompletionSource<bool>(),
            };
            var bridge = new ExportBridge(surface, new Policy(), s => { scripts.Add(s); return Task.CompletedTask; });
            int callerThreadId = -1;
            Task<bool> handledTask = null;

            // Invoke HandleAsync from a dedicated non-ThreadPool thread so
            // ThreadPool worker reuse after await cannot falsely match callerThreadId.
            await Task.Factory.StartNew(() =>
            {
                callerThreadId = Thread.CurrentThread.ManagedThreadId;
                handledTask = bridge.HandleAsync("export_pdf", new JObject(
                    new JProperty("message_id", "msg_slow"),
                    new JProperty("filename_hint", "Report"),
                    new JProperty("content_markdown", "# Hello")), CancellationToken.None);
            }, CancellationToken.None, TaskCreationOptions.LongRunning, TaskScheduler.Default);

            // The render has started but not finished: the caller must not
            // be blocked waiting for it.
            var started = await Task.WhenAny(surface.Started.Task, Task.Delay(TimeSpan.FromSeconds(5)));
            Assert.Same(surface.Started.Task, started);
            Assert.False(handledTask.IsCompleted);
            Assert.NotEqual(callerThreadId, surface.ObservedThreadId);

            surface.Gate.TrySetResult(null);
            Assert.True(await handledTask);
            Assert.Contains(scripts, s => s.Contains("outlookai.onFileSaved") && s.Contains("msg_slow"));
        }

        [Fact]
        public void ExportPdf_OnWinFormsSyncContext_StillRunsOffUiThread()
        {
            // Regression: await Task.Yield() posts back onto WindowsFormsSynchronizationContext,
            // so synchronous pre-render work inside ExportPdfAsync still ran on the Outlook UI thread.
            var scripts = new List<string>();
            var surface = new Surface
            {
                Result = SavedResult(),
                Started = new TaskCompletionSource<bool>(),
            };
            var bridge = new ExportBridge(surface, new Policy(), s => { scripts.Add(s); return Task.CompletedTask; });
            int uiThreadId = -1;
            bool handled = false;

            Sta.Run(() =>
            {
                uiThreadId = Thread.CurrentThread.ManagedThreadId;
                var prevCtx = SynchronizationContext.Current;
                var winFormsCtx = new WindowsFormsSynchronizationContext();
                SynchronizationContext.SetSynchronizationContext(winFormsCtx);
                try
                {
                    var task = bridge.HandleAsync("export_pdf", new JObject(
                        new JProperty("message_id", "msg_ui"),
                        new JProperty("filename_hint", "Report"),
                        new JProperty("content_markdown", "# Hello")), CancellationToken.None);
                    Assert.True(task.Wait(TimeSpan.FromSeconds(5)));
                    handled = task.Result;
                }
                finally
                {
                    SynchronizationContext.SetSynchronizationContext(prevCtx);
                    winFormsCtx.Dispose();
                }
            });

            Assert.True(handled);
            Assert.NotEqual(uiThreadId, surface.ObservedThreadId);
            Assert.Contains(scripts, s => s.Contains("outlookai.onFileSaved") && s.Contains("msg_ui"));
        }

        [Fact]
        public async Task ExportPdf_OnExceptionPostsErrorCard()
        {
            var scripts = new List<string>();
            var surface = new Surface { Exception = new ExportException("pdf_render_failed", "boom") };
            var bridge = new ExportBridge(surface, new Policy(), s => { scripts.Add(s); return Task.CompletedTask; });

            var handled = await bridge.HandleAsync("export_pdf", new JObject(
                new JProperty("message_id", "msg_2"),
                new JProperty("content_markdown", "body")), CancellationToken.None);

            Assert.True(handled);
            Assert.Single(scripts);
            Assert.Contains("outlookai.onExportError", scripts[0]);
            Assert.Contains("msg_2", scripts[0]);
            Assert.Contains("pdf_render_failed", scripts[0]);
            Assert.Contains("boom", scripts[0]);
        }

        [Fact]
        public async Task OpenFile_ValidatesPathThenLaunches()
        {
            var policy = new Policy();
            var launched = new List<string>();
            var bridge = new ExportBridge(new Surface(), policy, _ => Task.CompletedTask, launched.Add);

            var handled = await bridge.HandleAsync("open_file", new JObject(
                new JProperty("path", @"C:\Reports\Quotes.pdf")), CancellationToken.None);

            Assert.True(handled);
            Assert.Equal(new[] { @"C:\Reports\Quotes.pdf" }, policy.Paths);
            Assert.Equal(new[] { @"C:\Reports\Quotes.pdf" }, launched);
        }

        [Fact]
        public async Task OpenFile_RejectedPathDoesNotLaunchAndPostsError()
        {
            var scripts = new List<string>();
            var launched = new List<string>();
            var policy = new Policy { Exception = new UnauthorizedExportPathException("blocked") };
            var bridge = new ExportBridge(new Surface(), policy, s => { scripts.Add(s); return Task.CompletedTask; }, launched.Add);

            var handled = await bridge.HandleAsync("open_file", new JObject(
                new JProperty("path", @"C:\Windows\cmd.exe")), CancellationToken.None);

            Assert.True(handled);
            Assert.Empty(launched);
            Assert.Single(scripts);
            Assert.Contains("outlookai.onExportError", scripts[0]);
            Assert.Contains("open_file_failed", scripts[0]);
        }

        [Fact]
        public async Task Reveal_ValidatesPathThenLaunches()
        {
            var policy = new Policy();
            var launched = new List<string>();
            var bridge = new ExportBridge(new Surface(), policy, _ => Task.CompletedTask, null, launched.Add);

            var handled = await bridge.HandleAsync("reveal_in_explorer", new JObject(
                new JProperty("path", @"C:\Reports\Quotes.pdf")), CancellationToken.None);

            Assert.True(handled);
            Assert.Equal(new[] { @"C:\Reports\Quotes.pdf" }, policy.Paths);
            Assert.Equal(new[] { @"C:\Reports\Quotes.pdf" }, launched);
        }

        [Fact]
        public async Task UnknownType_NotHandled()
        {
            var bridge = new ExportBridge(new Surface(), new Policy(), _ => Task.CompletedTask);

            Assert.False(await bridge.HandleAsync("nope", new JObject(), CancellationToken.None));
            Assert.False(await bridge.HandleAsync(null, new JObject(), CancellationToken.None));
        }

        [Fact]
        public void Constructor_NullGuards()
        {
            Assert.Throws<ArgumentNullException>(() => new ExportBridge(null, new Policy(), _ => Task.CompletedTask));
            Assert.Throws<ArgumentNullException>(() => new ExportBridge(new Surface(), null, _ => Task.CompletedTask));
            Assert.Throws<ArgumentNullException>(() => new ExportBridge(new Surface(), new Policy(), null));
        }

        [Fact]
        public void OpenWithDefaultApp_SetsLocalWorkingDirectory_ToAvoidUncFailure()
        {
            var source = File.ReadAllText(FindSourceFile("OutlookAI", "TaskPane", "Chat", "ExportBridge.cs"));
            var openStart = source.IndexOf("private static void OpenWithDefaultApp", StringComparison.Ordinal);
            Assert.True(openStart >= 0, "OpenWithDefaultApp method declaration should exist.");

            var nextMethod = source.IndexOf("private static void RevealWithExplorer", openStart, StringComparison.Ordinal);
            var openMethod = nextMethod > openStart ? source.Substring(openStart, nextMethod - openStart) : source.Substring(openStart);
            Assert.Contains("WorkingDirectory = Path.GetTempPath()", openMethod);
        }

        [Fact]
        public void RevealWithExplorer_SetsLocalWorkingDirectory_ToAvoidUncFailure()
        {
            var source = File.ReadAllText(FindSourceFile("OutlookAI", "TaskPane", "Chat", "ExportBridge.cs"));
            var revealStart = source.IndexOf("private static void RevealWithExplorer", StringComparison.Ordinal);
            Assert.True(revealStart >= 0, "RevealWithExplorer method declaration should exist.");

            var revealMethod = source.Substring(revealStart);
            Assert.Contains("WorkingDirectory = Path.GetTempPath()", revealMethod);
        }

        [Theory]
        [InlineData("Chat", "ChatController.cs")]
        [InlineData("InboxCopilot", "InboxCopilotController.cs")]
        [InlineData("InboxReports", "InboxReportsController.cs")]
        public void Controllers_ObserveEntireAsyncHostMessageHandler(string folder, string fileName)
        {
            var source = File.ReadAllText(FindSourceFile("OutlookAI", "TaskPane", folder, fileName));
            var methodStart = source.IndexOf("private async Task HandleHostMessageAsync", StringComparison.Ordinal);
            var methodEnd = source.IndexOf("private static IExportPathPolicy CreateExportPathPolicy", methodStart, StringComparison.Ordinal);
            var method = source.Substring(methodStart, methodEnd - methodStart);

            var exportBridgeIndex = method.IndexOf("_exportBridge.HandleAsync", StringComparison.Ordinal);
            var switchIndex = method.IndexOf("switch (type)", StringComparison.Ordinal);
            var catchIndex = method.IndexOf("catch (Exception ex)", StringComparison.Ordinal);

            Assert.True(exportBridgeIndex >= 0, fileName + " should call ExportBridge.");
            Assert.True(switchIndex > exportBridgeIndex, fileName + " should preserve existing switch after bridge.");
            Assert.True(catchIndex > switchIndex, fileName + " should catch exceptions after the switch body.");
        }

        [Theory]
        [InlineData("Chat", "ChatController.cs")]
        [InlineData("InboxCopilot", "InboxCopilotController.cs")]
        public void MentionLookup_UsesPreloadedCache_NoLiveSearchPerKeystroke(string folder, string fileName)
        {
            var source = File.ReadAllText(FindSourceFile("OutlookAI", "TaskPane", folder, fileName)).Replace("\r\n", "\n");
            var start = source.IndexOf("private void HandleSearchMails", StringComparison.Ordinal);
            Assert.True(start >= 0, fileName + " should have HandleSearchMails.");
            var end = source.IndexOf("private void PreloadMentionMails", start, StringComparison.Ordinal);
            var method = source.Substring(start, end - start);

            Assert.Contains("MentionMailCache.Filter(query)", method);
            Assert.DoesNotContain("SearchMessages", method);
            Assert.DoesNotContain("Task.Run", method);
            Assert.Contains("PreloadMentionMails();", source);
            Assert.Contains("MentionMailCache.MaxPreloaded", source);
            // Preload must use the lightweight Table read, never the
            // AdvancedSearch-backed SearchMessages (which parked the
            // Outlook UI thread: "Outlook not responding" on ready).
            var preloadStart = source.IndexOf("private void PreloadMentionMails", StringComparison.Ordinal);
            Assert.True(preloadStart >= 0, fileName + " should have PreloadMentionMails.");
            var preloadEnd = source.IndexOf("\n        }\n", preloadStart, StringComparison.Ordinal);
            Assert.True(preloadEnd > preloadStart, fileName + " PreloadMentionMails closing brace not found.");
            var preload = source.Substring(preloadStart, preloadEnd - preloadStart);
            Assert.Contains("ListRecentInCurrentFolder(MentionMailCache.MaxPreloaded)", preload);
            Assert.DoesNotContain("surface.SearchMessages", preload);
        }

        private static FileSavedResult SavedResult()
        {
            return new FileSavedResult
            {
                Path = @"C:\Exports\Quotes.pdf",
                FileUrl = "file:///C:/Exports/Quotes.pdf",
                Format = "pdf",
                Bytes = 12345,
                Filename = "Quotes.pdf",
            };
        }

        private static string FindSourceFile(params string[] relativeParts)
        {
            var current = new DirectoryInfo(Directory.GetCurrentDirectory());
            while (current != null)
            {
                var candidate = Path.Combine(current.FullName, Path.Combine(relativeParts));
                if (File.Exists(candidate)) return candidate;

                current = current.Parent;
            }

            throw new FileNotFoundException("Could not find source file.", Path.Combine(relativeParts));
        }

        private sealed class Surface : MinimalSurface
        {
            public FileSavedResult Result { get; set; }
            public Exception Exception { get; set; }
            public ExportPdfArgs ObservedArgs { get; private set; }
            public int CallCount { get; private set; }

            public override FileSavedResult ExportPdf(ExportPdfArgs args, CancellationToken ct = default(CancellationToken))
            {
                CallCount++;
                ObservedArgs = args;
                if (Exception != null) throw Exception;
                return Result;
            }

            public override async Task<FileSavedResult> ExportPdfAsync(ExportPdfArgs args, CancellationToken ct = default(CancellationToken))
            {
                CallCount++;
                ObservedArgs = args;
                ObservedThreadId = Thread.CurrentThread.ManagedThreadId;
                if (Started != null) Started.TrySetResult(true);
                if (Gate != null) await Gate.Task.ConfigureAwait(false);
                if (Exception != null) throw Exception;
                return Result;
            }

            public TaskCompletionSource<object> Gate { get; set; }
            public TaskCompletionSource<bool> Started { get; set; }
            public int ObservedThreadId { get; private set; }
        }

        private sealed class Policy : IExportPathPolicy
        {
            private readonly List<string> _paths = new List<string>();

            public Exception Exception { get; set; }
            public IReadOnlyList<string> Paths => _paths;

            public void RequireInsideReportsDir(string path)
            {
                _paths.Add(path);
                if (Exception != null) throw Exception;
            }
        }
    }
}
