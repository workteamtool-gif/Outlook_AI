using System;
using System.Collections.Generic;
using System.IO;
using System.Net;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using OutlookAI.Services;
using Newtonsoft.Json.Linq;
using OutlookAI.Services.Chat;
using OutlookAI.Tests.Helpers;
using Xunit;

namespace OutlookAI.Tests.Services
{
    [Collection("Config")]
    public class CodexChatServiceMultiRoundTests : IDisposable
    {
        private readonly ConfigStateScope _scope = new ConfigStateScope();

        public CodexChatServiceMultiRoundTests()
        {
            Config.CustomBaseUrl = "https://custom.example.com/v1";
            Config.CustomApiKey = "sk-test";
            Config.CustomModel = "test-model";
            Config.ReasoningEffort = "Auto";
        }

        public void Dispose()
        {
            _scope.Dispose();
        }

        private static string ContentDelta(string text)
        {
            return "data: {\"choices\":[{\"index\":0,\"delta\":{\"content\":\"" + text + "\"}}]}\n\n";
        }

        private static string ToolCallDelta(int index, string id, string name, string args)
        {
            var fn = new JObject(new JProperty("arguments", args ?? ""));
            if (name != null) fn.AddFirst(new JProperty("name", name));
            var tc = new JObject(
                new JProperty("index", index),
                new JProperty("type", "function"),
                new JProperty("function", fn));
            if (id != null) tc.AddFirst(new JProperty("id", id));
            var frame = new JObject(
                new JProperty("choices", new JArray(
                    new JObject(
                        new JProperty("index", 0),
                        new JProperty("delta", new JObject(
                            new JProperty("tool_calls", new JArray(tc))))))));
            return "data: " + frame.ToString(Newtonsoft.Json.Formatting.None) + "\n\n";
        }

        [Fact]
        public async Task RunTurnAsync_SingleRound_NoToolCalls_ReturnsCompleted()
        {
            var fake = new FakeHttpMessageHandler();
            fake.QueueSse(HttpStatusCode.OK, ContentDelta("hello") + "data: [DONE]\n\n");
            using (var chatHttp = new HttpClient(fake))
            using (var chat = new CodexChatService(chatHttp))
            {
                var ctx = new ConversationContext { SystemInstructions = "Be brief." };
                var sink = new CapturingChatEventSink();
                var tools = new FakeToolHost();

                var result = await chat.RunTurnAsync(ctx, "say hi", tools, sink, CancellationToken.None);

                Assert.Equal(StopReason.Completed, result.StopReason);
                Assert.Equal("hello", result.FinalAssistantText);
                Assert.Equal(1, result.RoundsUsed);
                Assert.Equal("hello", sink.StreamedText.ToString());
                Assert.Single(sink.AssistantMessageFinalTexts);
                Assert.Empty(tools.Calls);
                Assert.Equal(2, ctx.History.Count);
                Assert.Single(result.AppendedItems);
                Assert.Equal(1, sink.RoundBoundaries);
                Assert.Single(fake.Requests);
                Assert.Equal("Bearer sk-test", fake.Requests[0].Headers.Authorization.ToString());
                Assert.Equal("https://custom.example.com/v1/chat/completions", fake.Requests[0].RequestUri.ToString());
                Assert.Contains("\"model\":\"test-model\"", fake.RequestBodies[0]);
                Assert.Contains("\"parallel_tool_calls\":true", fake.RequestBodies[0]);
                Assert.Contains("\"stream\":true", fake.RequestBodies[0]);
                Assert.DoesNotContain("\"store\":", fake.RequestBodies[0]);
                Assert.Contains("\"tools\":[", fake.RequestBodies[0]);
                Assert.Contains("outlook_get_current_compose_state", fake.RequestBodies[0]);
                Assert.Contains("\"type\":\"function\"", fake.RequestBodies[0]);
            }
        }

        /// <summary>
        /// Wire-format test: ReasoningEffortOverride value end-to-end ->
        /// request body's reasoning_effort field, lowercased.
        /// </summary>
        [Theory]
        [InlineData("Low",     "\"reasoning_effort\":\"low\"")]
        [InlineData("Medium",  "\"reasoning_effort\":\"medium\"")]
        [InlineData("High",    "\"reasoning_effort\":\"high\"")]
        [InlineData("XHigh",   "\"reasoning_effort\":\"xhigh\"")]
        [InlineData("Minimal", "\"reasoning_effort\":\"minimal\"")]
        [InlineData("Max",     "\"reasoning_effort\":\"max\"")]
        public async Task RunTurnAsync_PerTurnEffortOverride_LowercasedOnWire(string uiValue, string expectedJson)
        {
            var fake = new FakeHttpMessageHandler();
            fake.QueueSse(HttpStatusCode.OK, ContentDelta("ok") + "data: [DONE]\n\n");
            using (var chatHttp = new HttpClient(fake))
            using (var chat = new CodexChatService(chatHttp))
            {
                var ctx = new ConversationContext
                {
                    SystemInstructions = "test",
                    ReasoningEffortOverride = uiValue
                };
                await chat.RunTurnAsync(ctx, "hi", new FakeToolHost(), new CapturingChatEventSink(), CancellationToken.None);
                Assert.Contains(expectedJson, fake.RequestBodies[0]);
            }
        }

        /// <summary>
        /// When override is "Auto" (or its legacy spelling "None", or null with
        /// Config.ReasoningEffort at its default Auto), the wire body omits
        /// reasoning_effort, so the provider's default applies.
        /// </summary>
        [Theory]
        [InlineData("Auto")]
        [InlineData("None")]
        [InlineData(null)]
        public async Task RunTurnAsync_AutoEffort_OmitsReasoningEffort(string uiValue)
        {
            Config.ReasoningEffort = "Auto";
            var fake = new FakeHttpMessageHandler();
            fake.QueueSse(HttpStatusCode.OK, ContentDelta("ok") + "data: [DONE]\n\n");
            using (var chatHttp = new HttpClient(fake))
            using (var chat = new CodexChatService(chatHttp))
            {
                var ctx = new ConversationContext
                {
                    SystemInstructions = "test",
                    ReasoningEffortOverride = uiValue
                };
                await chat.RunTurnAsync(ctx, "hi", new FakeToolHost(), new CapturingChatEventSink(), CancellationToken.None);
                Assert.DoesNotContain("\"reasoning_effort\":", fake.RequestBodies[0]);
            }
        }

        private static async Task<string> CaptureFirstRequestBodyAsync(ConversationContext ctx)
        {
            var fake = new FakeHttpMessageHandler();
            fake.QueueSse(HttpStatusCode.OK, ContentDelta("ok") + "data: [DONE]\n\n");
            using (var chatHttp = new HttpClient(fake))
            using (var chat = new CodexChatService(chatHttp))
            {
                await chat.RunTurnAsync(ctx, "hi", new FakeToolHost(), new CapturingChatEventSink(), CancellationToken.None);
                return fake.RequestBodies[0];
            }
        }

        [Fact]
        public async Task RunTurnAsync_ToolCall_UsesIdField_RoundTrips()
        {
            var fake = new FakeHttpMessageHandler();
            fake.QueueSse(HttpStatusCode.OK,
                ToolCallDelta(0, "call_abc", "outlook_count_messages", "{\"query\":\"x\"}")
                + "data: [DONE]\n\n");
            fake.QueueSse(HttpStatusCode.OK, ContentDelta("42") + "data: [DONE]\n\n");
            using (var chatHttp = new HttpClient(fake))
            using (var chat = new CodexChatService(chatHttp))
            {
                var ctx = new ConversationContext();
                var sink = new CapturingChatEventSink();
                var tools = new FakeToolHost();
                tools.Queue("outlook_count_messages", "{\"count\":42}");

                var result = await chat.RunTurnAsync(ctx, "count them", tools, sink, CancellationToken.None);

                Assert.Equal(StopReason.Completed, result.StopReason);
                Assert.Equal("call_abc", sink.ToolStarts[0].CallId);
                var fc = ctx.History[1];
                var fco = ctx.History[2];
                Assert.Equal("function_call", (string)fc["type"]);
                Assert.Equal("call_abc", (string)fc["call_id"]);
                Assert.Null((string)fc["id"]);
                Assert.Equal("function_call_output", (string)fco["type"]);
                Assert.Equal("call_abc", (string)fco["call_id"]);

                var round2 = fake.RequestBodies[1];
                Assert.Contains("\"tool_call_id\":\"call_abc\"", round2);
                Assert.Contains("\"tool_calls\":", round2);
            }
        }

        /// <summary>
        /// Chat Completions streams function-call arguments across multiple
        /// delta chunks; the parser must concatenate them.
        /// </summary>
        [Fact]
        public async Task RunTurnAsync_StreamedFunctionCallArgs_AreAccumulated_AndDispatchedWithFullArgs()
        {
            var fake = new FakeHttpMessageHandler();
            fake.QueueSse(HttpStatusCode.OK,
                ToolCallDelta(0, "call_xyz", "outlook_search_messages", "{\"query\"")
                + ToolCallDelta(0, null, null, ":\"EIN\",\"date_to\":\"2020-01-01T00:00:00Z\"}")
                + "data: [DONE]\n\n");
            fake.QueueSse(HttpStatusCode.OK, ContentDelta("Found it.") + "data: [DONE]\n\n");
            using (var chatHttp = new HttpClient(fake))
            using (var chat = new CodexChatService(chatHttp))
            {
                var ctx = new ConversationContext();
                var sink = new CapturingChatEventSink();
                var tools = new FakeToolHost();
                tools.Queue("outlook_search_messages", "{\"messages\":[]}");

                var result = await chat.RunTurnAsync(
                    ctx, "find emails from before 2020 with the EIN", tools, sink, CancellationToken.None);

                Assert.Equal(StopReason.Completed, result.StopReason);
                Assert.Single(tools.Calls);
                Assert.Equal("{\"query\":\"EIN\",\"date_to\":\"2020-01-01T00:00:00Z\"}", tools.Calls[0].ArgsJson);
            }
        }

        [Fact]
        public async Task RunTurnAsync_ToolCall_DispatchesAndAppendsFunctionOutput_ThenCompletes()
        {
            var fake = new FakeHttpMessageHandler();
            fake.QueueSse(HttpStatusCode.OK,
                ToolCallDelta(0, "call_1", "outlook_get_current_compose_state", "{}")
                + "data: [DONE]\n\n");
            fake.QueueSse(HttpStatusCode.OK, ContentDelta("Subject was X") + "data: [DONE]\n\n");
            using (var chatHttp = new HttpClient(fake))
            using (var chat = new CodexChatService(chatHttp))
            {
                var ctx = new ConversationContext { SystemInstructions = "Be brief." };
                var sink = new CapturingChatEventSink();
                var tools = new FakeToolHost();
                tools.Queue("outlook_get_current_compose_state", "{\"subject\":\"X\"}");

                var result = await chat.RunTurnAsync(ctx, "what's the subject", tools, sink, CancellationToken.None);

                Assert.Equal(StopReason.Completed, result.StopReason);
                Assert.Equal(2, result.RoundsUsed);
                Assert.Equal("Subject was X", result.FinalAssistantText);
                Assert.Single(tools.Calls);
                Assert.Equal("outlook_get_current_compose_state", tools.Calls[0].Name);
                Assert.Equal("{}", tools.Calls[0].ArgsJson);
                Assert.Equal(2, sink.RoundBoundaries);
                Assert.Single(sink.ToolStarts);
                Assert.Equal("call_1", sink.ToolStarts[0].CallId);
                Assert.Single(sink.ToolResults);
                Assert.True(sink.ToolResults[0].Ok);
                Assert.Equal(4, ctx.History.Count);
                Assert.Equal("function_call", (string)ctx.History[1]["type"]);
                Assert.Equal("function_call_output", (string)ctx.History[2]["type"]);
                Assert.Equal("call_1", (string)ctx.History[2]["call_id"]);
                Assert.Equal("call_1", (string)ctx.History[1]["call_id"]);
                Assert.Null((string)ctx.History[1]["id"]);
                Assert.Equal("{\"subject\":\"X\"}", (string)ctx.History[2]["output"]);
                Assert.Equal(2, fake.Requests.Count);
            }
        }

        [Fact]
        public void FormatTraceArgs_TruncatesAtFiveHundredCharacters()
        {
            var input = new string('x', 501);

            var formatted = CodexChatService.FormatTraceArgs(input);

            Assert.Equal(503, formatted.Length);
            Assert.EndsWith("...", formatted);
            Assert.Equal(new string('x', 500), formatted.Substring(0, 500));
        }

        [Fact]
        public async Task RunTurnAsync_ParallelToolCalls_AreDispatchedConcurrently_AndBothLogged()
        {
            var fake = new FakeHttpMessageHandler();
            fake.QueueSse(HttpStatusCode.OK,
                ToolCallDelta(0, "call_a", "outlook_list_folders", "{}")
                + ToolCallDelta(1, "call_b", "outlook_count_messages", "{\"query\":\"x\"}")
                + "data: [DONE]\n\n");
            fake.QueueSse(HttpStatusCode.OK, ContentDelta("done") + "data: [DONE]\n\n");
            using (var chatHttp = new HttpClient(fake))
            using (var chat = new CodexChatService(chatHttp))
            {
                var ctx = new ConversationContext();
                var sink = new CapturingChatEventSink();
                var tools = new FakeToolHost();
                tools.Queue("outlook_list_folders", "{\"folders\":[]}");
                tools.Queue("outlook_count_messages", "{\"count\":3}");

                var result = await chat.RunTurnAsync(ctx, "do both", tools, sink, CancellationToken.None);

                Assert.Equal(StopReason.Completed, result.StopReason);
                Assert.Equal(2, result.RoundsUsed);
                Assert.Equal(2, tools.Calls.Count);
                Assert.Equal(2, sink.ToolStarts.Count);
                Assert.Equal(2, sink.ToolResults.Count);
                var fcalls = ctx.History.FindAll(it => (string)it["type"] == "function_call");
                var fouts = ctx.History.FindAll(it => (string)it["type"] == "function_call_output");
                Assert.Equal(2, fcalls.Count);
                Assert.Equal(2, fouts.Count);
            }
        }

        [Fact]
        public async Task RunTurnAsync_MaxRoundsReached_WhenModelLoopsForever()
        {
            const int maxRounds = 16; // mirror CodexChatService.MaxToolRounds
            var fake = new FakeHttpMessageHandler();
            for (int i = 0; i < maxRounds + 1; i++)
            {
                fake.QueueSse(HttpStatusCode.OK,
                    ToolCallDelta(0, "call_" + i, "outlook_list_folders", "{}")
                    + "data: [DONE]\n\n");
            }
            using (var chatHttp = new HttpClient(fake))
            using (var chat = new CodexChatService(chatHttp))
            {
                var ctx = new ConversationContext();
                var sink = new CapturingChatEventSink();
                var tools = new FakeToolHost();
                for (int i = 0; i < maxRounds; i++)
                {
                    tools.Queue("outlook_list_folders", "{\"folders\":[]}");
                }

                var result = await chat.RunTurnAsync(ctx, "loop forever", tools, sink, CancellationToken.None);

                Assert.Equal(StopReason.MaxRoundsReached, result.StopReason);
                Assert.Equal(maxRounds, result.RoundsUsed);
                Assert.Equal(maxRounds, tools.Calls.Count);
                Assert.Equal(maxRounds, fake.Requests.Count);
            }
        }

        [Fact]
        public async Task RunTurnAsync_Cancellation_AfterFirstDelta_PreservesPartialText()
        {
            var fake = new FakeHttpMessageHandler();
            var gate = new SemaphoreSlim(0, 1);
            const string chunk1 =
                "data: {\"choices\":[{\"index\":0,\"delta\":{\"content\":\"partial \"}}]}\n\n";
            const string chunk2 =
                "data: {\"choices\":[{\"index\":0,\"delta\":{\"content\":\"never seen\"}}]}\n\n"
                + "data: [DONE]\n\n";
            fake.QueueRaw(HttpStatusCode.OK, new StreamContent(new PausableStream(chunk1, chunk2, gate))
            {
                Headers = { ContentType = new MediaTypeHeaderValue("text/event-stream") }
            });

            var cts = new CancellationTokenSource();
            var firstDeltaSeen = new TaskCompletionSource<bool>(TaskCreationOptions.RunContinuationsAsynchronously);
            var sink = new FirstDeltaSignallingSink(firstDeltaSeen);

            try
            {
                using (var chatHttp = new HttpClient(fake))
                using (var chat = new CodexChatService(chatHttp))
                {
                    var ctx = new ConversationContext();
                    var tools = new FakeToolHost();

                    var runTask = chat.RunTurnAsync(ctx, "long answer please", tools, sink, cts.Token);

                    await firstDeltaSeen.Task;

                    cts.Cancel();
                    gate.Release();

                    var result = await runTask;

                    Assert.Equal(StopReason.Cancelled, result.StopReason);
                    Assert.Equal("partial ", result.FinalAssistantText);
                    Assert.Equal(2, ctx.History.Count);
                    Assert.Equal("assistant", (string)ctx.History[1]["role"]);
                    Assert.Equal("partial ", (string)ctx.History[1]["content"]);
                    Assert.Single(sink.AssistantMessageFinalTexts);
                    Assert.Equal("partial ", sink.AssistantMessageFinalTexts[0]);
                }
            }
            finally
            {
                gate.Dispose();
            }
        }

        private sealed class FirstDeltaSignallingSink : CapturingChatEventSink
        {
            private readonly TaskCompletionSource<bool> _firstDelta;
            private int _seen;
            public FirstDeltaSignallingSink(TaskCompletionSource<bool> firstDelta) { _firstDelta = firstDelta; }
            public override void OnTokenDelta(string delta)
            {
                base.OnTokenDelta(delta);
                if (Interlocked.Exchange(ref _seen, 1) == 0)
                {
                    _firstDelta.TrySetResult(true);
                }
            }
        }

        private sealed class PausableStream : Stream
        {
            private readonly byte[] _chunk1;
            private readonly byte[] _chunk2;
            private readonly SemaphoreSlim _gate;
            private int _pos1;
            private int _pos2;
            private bool _passedGate;

            public PausableStream(string chunk1, string chunk2, SemaphoreSlim gate)
            {
                _chunk1 = Encoding.UTF8.GetBytes(chunk1);
                _chunk2 = Encoding.UTF8.GetBytes(chunk2);
                _gate = gate;
            }

            public override async Task<int> ReadAsync(byte[] buffer, int offset, int count, CancellationToken ct)
            {
                if (_pos1 < _chunk1.Length)
                {
                    int n = Math.Min(count, _chunk1.Length - _pos1);
                    Buffer.BlockCopy(_chunk1, _pos1, buffer, offset, n);
                    _pos1 += n;
                    return n;
                }
                if (!_passedGate)
                {
                    await _gate.WaitAsync(ct).ConfigureAwait(false);
                    _passedGate = true;
                }
                if (_pos2 < _chunk2.Length)
                {
                    int n = Math.Min(count, _chunk2.Length - _pos2);
                    Buffer.BlockCopy(_chunk2, _pos2, buffer, offset, n);
                    _pos2 += n;
                    return n;
                }
                return 0;
            }

            public override int Read(byte[] buffer, int offset, int count) =>
                ReadAsync(buffer, offset, count, CancellationToken.None).GetAwaiter().GetResult();
            public override bool CanRead => true;
            public override bool CanSeek => false;
            public override bool CanWrite => false;
            public override long Length => throw new NotSupportedException();
            public override long Position
            {
                get => throw new NotSupportedException();
                set => throw new NotSupportedException();
            }
            public override void Flush() { }
            public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
            public override void SetLength(long value) => throw new NotSupportedException();
            public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();
        }

        [Fact]
        public async Task RunTurnAsync_ToolThrows_ProducesErrorEnvelope_AndContinuesNextRound()
        {
            var fake = new FakeHttpMessageHandler();
            fake.QueueSse(HttpStatusCode.OK,
                ToolCallDelta(0, "call_x", "outlook_read_message", "{\"message_id\":\"abc\"}")
                + "data: [DONE]\n\n");
            fake.QueueSse(HttpStatusCode.OK, ContentDelta("could not read") + "data: [DONE]\n\n");
            using (var chatHttp = new HttpClient(fake))
            using (var chat = new CodexChatService(chatHttp))
            {
                var ctx = new ConversationContext();
                var sink = new CapturingChatEventSink();
                var tools = new FakeToolHost();
                tools.QueueThrow("outlook_read_message", new InvalidOperationException("boom"));

                var result = await chat.RunTurnAsync(ctx, "read it", tools, sink, CancellationToken.None);

                Assert.Equal(StopReason.Completed, result.StopReason);
                Assert.Single(sink.ToolResults);
                Assert.False(sink.ToolResults[0].Ok);
                var fout = ctx.History.Find(it => (string)it["type"] == "function_call_output");
                Assert.NotNull(fout);
                Assert.Contains("\"error\"", (string)fout["output"]);
            }
        }
    }
}
