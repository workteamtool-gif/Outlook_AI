using System;
using System.Collections.Generic;
using System.IO;
using System.Net;
using System.Net.Http;
using System.Threading;
using System.Threading.Tasks;
using Newtonsoft.Json.Linq;
using OutlookAI.Services;
using OutlookAI.Services.Chat;
using OutlookAI.Tests.Helpers;
using Xunit;

namespace OutlookAI.Tests.Services
{
    [Collection("Config")]
    public class CustomLlmProviderTests : IDisposable
    {
        private readonly ConfigStateScope _scope = new ConfigStateScope();
        private readonly string _dir = Path.Combine(Path.GetTempPath(), "outlookai-custom-llm", Path.GetRandomFileName());

        public void Dispose()
        {
            _scope.Dispose();
            try { Directory.Delete(_dir, recursive: true); } catch { }
        }

        private sealed class StubToolHost : IToolHost
        {
            public string LastName { get; private set; }
            public string LastArgs { get; private set; }

            public Task<string> DispatchAsync(string name, string argsJson, CancellationToken ct)
            {
                LastName = name;
                LastArgs = argsJson;
                return Task.FromResult("{\"ok\":true}");
            }
        }

        private CodexAuthService CreateSignedOutAuth()
        {
            Directory.CreateDirectory(_dir);
            return new CodexAuthService(Path.Combine(_dir, "auth.json"), new HttpClient(new FakeHttpMessageHandler()), ownsHttp: true);
        }

        [Theory]
        [InlineData("https://api.openai.com/v1", "https://api.openai.com/v1/chat/completions")]
        [InlineData("https://api.openai.com/v1/", "https://api.openai.com/v1/chat/completions")]
        [InlineData("http://localhost:11434/v1", "http://localhost:11434/v1/chat/completions")]
        [InlineData("https://proxy.example.com/v1/chat/completions", "https://proxy.example.com/v1/chat/completions")]
        public void BuildChatCompletionsUrl_NormalizesTrailingSlashAndSuffix(string input, string expected)
        {
            Assert.Equal(expected, CustomLlmEndpoint.BuildChatCompletionsUrl(input));
        }

        [Theory]
        [InlineData("https://api.openai.com/v1", "https://api.openai.com/v1/models")]
        [InlineData("https://proxy.example.com/v1/chat/completions", "https://proxy.example.com/v1/models")]
        public void BuildModelsUrl_DerivesModelsEndpoint(string input, string expected)
        {
            Assert.Equal(expected, CustomLlmEndpoint.BuildModelsUrl(input));
        }

        [Theory]
        [InlineData("")]
        [InlineData("   ")]
        [InlineData("ftp://example.com/v1")]
        [InlineData("not-a-url")]
        public void NormalizeBaseUrl_RejectsMissingOrInvalidUrls(string input)
        {
            Assert.Throws<InvalidOperationException>(() => CustomLlmEndpoint.NormalizeBaseUrl(input));
        }

        [Fact]
        public void BuildMessages_CoalescesAssistantTextAndToolCallsBeforeToolOutputs()
        {
            var history = new List<JObject>
            {
                new JObject(new JProperty("type", "message"), new JProperty("role", "user"), new JProperty("content", "Hi")),
                new JObject(new JProperty("type", "message"), new JProperty("role", "assistant"), new JProperty("content", "Checking...")),
                new JObject(new JProperty("type", "function_call"), new JProperty("call_id", "c1"), new JProperty("name", "tool_a"), new JProperty("arguments", "{\"x\":1}")),
                new JObject(new JProperty("type", "function_call_output"), new JProperty("call_id", "c1"), new JProperty("output", "{\"r\":1}")),
                new JObject(new JProperty("type", "function_call"), new JProperty("call_id", "c2"), new JProperty("name", "tool_b"), new JProperty("arguments", "{\"y\":2}")),
                new JObject(new JProperty("type", "function_call_output"), new JProperty("call_id", "c2"), new JProperty("output", "{\"r\":2}"))
            };

            var msgs = CustomLlmEndpoint.BuildMessages("sys", history);

            Assert.Equal(5, msgs.Count);
            Assert.Equal("system", (string)msgs[0]["role"]);
            Assert.Equal("user", (string)msgs[1]["role"]);
            Assert.Equal("assistant", (string)msgs[2]["role"]);
            Assert.Equal("Checking...", (string)msgs[2]["content"]);
            Assert.Equal(2, ((JArray)msgs[2]["tool_calls"]).Count);
            Assert.Equal("tool", (string)msgs[3]["role"]);
            Assert.Equal("c1", (string)msgs[3]["tool_call_id"]);
            Assert.Equal("tool", (string)msgs[4]["role"]);
            Assert.Equal("c2", (string)msgs[4]["tool_call_id"]);
        }

        [Fact]
        public void Config_SaveAndLoad_PreservesCustomProviderAndBlankApiKey()
        {
            Directory.CreateDirectory(_dir);
            var shared = Path.Combine(_dir, "shared.xml");

            Config.LlmProvider = Config.ProviderCustom;
            Config.CustomBaseUrl = "http://localhost:11434/v1";
            Config.CustomApiKey = "secret-key";
            Config.CustomModel = "llama3.1";

            var err = Config.SaveSettingsTo(shared, new[] { "LlmProvider", "CustomBaseUrl", "CustomApiKey", "CustomModel" });
            Assert.Null(err);

            // Clear API key (valid for local servers) and verify save persists empty value.
            Config.CustomApiKey = "";
            err = Config.SaveSettingsTo(shared, new[] { "CustomApiKey" });
            Assert.Null(err);

            Config.ResetDefaults();
            Config.LoadConfigFromPaths(null, shared, null);

            Assert.True(Config.IsCustomProvider);
            Assert.Equal("http://localhost:11434/v1", Config.CustomBaseUrl);
            Assert.Equal("", Config.CustomApiKey);
            Assert.Equal("llama3.1", Config.CustomModel);
            Assert.Equal("llama3.1", Config.EffectiveModel);
            Assert.True(Config.IsCustomProviderConfigured());
        }

        [Fact]
        public async Task RunTurnAsync_CustomProvider_StreamsAndDispatchesToolCallsWithoutCodexAuth()
        {
            Config.LlmProvider = Config.ProviderCustom;
            Config.CustomBaseUrl = "https://custom.example.com/v1";
            Config.CustomApiKey = "sk-custom-123";
            Config.CustomModel = "my-custom-model";

            var handler = new FakeHttpMessageHandler();
            handler.QueueSse(HttpStatusCode.OK,
                "data: {\"choices\":[{\"index\":0,\"delta\":{\"tool_calls\":[{\"index\":0,\"id\":\"call_abc\",\"type\":\"function\",\"function\":{\"name\":\"outlook_list_folders\",\"arguments\":\"\"}}]}}]}\n\n" +
                "data: {\"choices\":[{\"index\":0,\"delta\":{\"tool_calls\":[{\"index\":0,\"function\":{\"arguments\":\"{}\"}}]}}]}\n\n" +
                "data: [DONE]\n\n");
            handler.QueueSse(HttpStatusCode.OK,
                "data: {\"choices\":[{\"index\":0,\"delta\":{\"content\":\"Hello \"}}]}\n\n" +
                "data: {\"choices\":[{\"index\":0,\"delta\":{\"content\":\"world!\"}}]}\n\n" +
                "data: [DONE]\n\n");

            using (var auth = CreateSignedOutAuth())
            using (var http = new HttpClient(handler))
            using (var chat = new CodexChatService(auth, http))
            {
                var ctx = new ConversationContext { SystemInstructions = "Be helpful." };
                var toolHost = new StubToolHost();
                var result = await chat.RunTurnAsync(ctx, "List my folders", toolHost, new ChatEventSink(), CancellationToken.None);

                Assert.Equal(StopReason.Completed, result.StopReason);
                Assert.Equal(2, result.RoundsUsed);
                Assert.Equal("Hello world!", result.FinalAssistantText);
                Assert.Equal("outlook_list_folders", toolHost.LastName);

                Assert.Equal(2, handler.Requests.Count);
                Assert.Equal("https://custom.example.com/v1/chat/completions", handler.Requests[0].RequestUri.ToString());
                Assert.Equal("Bearer", handler.Requests[0].Headers.Authorization.Scheme);
                Assert.Equal("sk-custom-123", handler.Requests[0].Headers.Authorization.Parameter);
                Assert.False(handler.Requests[0].Headers.Contains("ChatGPT-Account-ID"));

                var req1 = JObject.Parse(handler.RequestBodies[0]);
                Assert.Equal("my-custom-model", (string)req1["model"]);
                Assert.Equal("function", (string)req1["tools"][0]["type"]);
                Assert.NotNull(req1["tools"][0]["function"]);

                var req2 = JObject.Parse(handler.RequestBodies[1]);
                var msgs = (JArray)req2["messages"];
                Assert.Equal("tool", (string)msgs[msgs.Count - 1]["role"]);
                Assert.Equal("call_abc", (string)msgs[msgs.Count - 1]["tool_call_id"]);
            }
        }

        [Fact]
        public async Task ProcessEmailAsync_CustomProvider_OmitsAuthHeaderWhenApiKeyEmpty()
        {
            Config.LlmProvider = Config.ProviderCustom;
            Config.CustomBaseUrl = "http://localhost:11434/v1";
            Config.CustomApiKey = "";
            Config.CustomModel = "llama3.1";

            var handler = new FakeHttpMessageHandler();
            handler.QueueJson(HttpStatusCode.OK, "{\"choices\":[{\"message\":{\"content\":\"Revised text.\"}}]}");

            using (var auth = CreateSignedOutAuth())
            using (var http = new HttpClient(handler))
            using (var chat = new CodexChatService(auth, http))
            {
                var reply = await chat.ProcessEmailAsync(CodexChatService.ActionType.Proofread, "Helo wrld");
                Assert.Equal("Revised text.", reply);
                Assert.Null(handler.Requests[0].Headers.Authorization);
            }
        }

        [Fact]
        public async Task CompleteStructuredAsync_CustomProvider_ConvertsImagePartsAndResponseFormat()
        {
            Config.LlmProvider = Config.ProviderCustom;
            Config.CustomBaseUrl = "https://custom.example.com/v1";
            Config.CustomApiKey = "sk-test";
            Config.CustomModel = "gpt-4o";

            var handler = new FakeHttpMessageHandler();
            handler.QueueJson(HttpStatusCode.OK, "{\"choices\":[{\"message\":{\"content\":\"{\\\"ok\\\":true}\"}}]}");

            var parts = new List<JObject>
            {
                new JObject(new JProperty("type", "input_text"), new JProperty("text", "Plan")),
                new JObject(new JProperty("type", "input_image"), new JProperty("image_url", "data:image/jpeg;base64,AAA="))
            };
            var schema = new JObject(new JProperty("type", "object"));

            using (var auth = CreateSignedOutAuth())
            using (var http = new HttpClient(handler))
            using (var chat = new CodexChatService(auth, http))
            {
                var reply = await chat.CompleteStructuredAsync("sys", parts, "plan_schema", schema, "Auto", CancellationToken.None);
                Assert.Equal("{\"ok\":true}", reply);

                var req = JObject.Parse(handler.RequestBodies[0]);
                Assert.Equal("json_schema", (string)req["response_format"]["type"]);
                Assert.Equal("text", (string)req["messages"][1]["content"][0]["type"]);
                Assert.Equal("image_url", (string)req["messages"][1]["content"][1]["type"]);
                Assert.Equal("data:image/jpeg;base64,AAA=", (string)req["messages"][1]["content"][1]["image_url"]["url"]);
            }
        }
    }
}
