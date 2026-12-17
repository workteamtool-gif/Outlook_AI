using System;
using System.Collections.Generic;
using System.Net;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Threading;
using System.Threading.Tasks;
using Newtonsoft.Json.Linq;
using OutlookAI.Services;
using OutlookAI.Tests.Helpers;
using Xunit;

namespace OutlookAI.Tests.Services
{
    [Collection("Config")]
    public class CodexChatServiceTests : IDisposable
    {
        private readonly ConfigStateScope _scope = new ConfigStateScope();

        public CodexChatServiceTests()
        {
            Config.CustomBaseUrl = "https://custom.example.com/v1";
            Config.CustomApiKey = "sk-test";
            Config.CustomModel = "test-model";
        }

        public void Dispose()
        {
            _scope.Dispose();
        }

        [Fact]
        public async Task ProcessEmailAsync_SendsChatCompletionsRequestWithBearer()
        {
            var fake = new FakeHttpMessageHandler();
            fake.QueueJson(HttpStatusCode.OK,
                "{\"choices\":[{\"message\":{\"content\":\"Hello world\"}}]}");
            using (var chatHttp = new HttpClient(fake))
            using (var chat = new CodexChatService(chatHttp))
            {
                var result = await chat.ProcessEmailAsync(
                    CodexChatService.ActionType.Proofread, "helo world");

                Assert.Equal("Hello world", result);
                Assert.Single(fake.Requests);
                Assert.Equal("https://custom.example.com/v1/chat/completions",
                    fake.Requests[0].RequestUri.ToString());
                Assert.Equal("Bearer sk-test",
                    fake.Requests[0].Headers.Authorization.ToString());
                Assert.Contains("\"model\":\"test-model\"", fake.RequestBodies[0]);
                Assert.Contains("\"stream\":false", fake.RequestBodies[0]);
            }
        }

        [Fact]
        public async Task ProcessEmailAsync_ThrowsWithBackendErrorBody_OnNonSuccess()
        {
            var fake = new FakeHttpMessageHandler();
            fake.QueueText((HttpStatusCode)429, // TooManyRequests
                "{\"detail\":\"rate limited\"}");
            using (var chatHttp = new HttpClient(fake))
            using (var chat = new CodexChatService(chatHttp))
            {
                var ex = await Assert.ThrowsAsync<CodexBackendException>(
                    () => chat.ProcessEmailAsync(
                        CodexChatService.ActionType.Proofread, "x"));

                Assert.Equal(429, (int)ex.StatusCode);
                Assert.Contains("Custom LLM provider error", ex.Message);
                Assert.Contains("rate limited", ex.Message);
            }
        }

        private static IReadOnlyList<JObject> TextAndImage() => new List<JObject>
        {
            new JObject(new JProperty("type", "input_text"), new JProperty("text", "Plan the cleanup of this image.")),
            new JObject(new JProperty("type", "input_image"), new JProperty("image_url", "data:image/jpeg;base64,AAAA")),
        };

        private static JObject Schema() => JObject.Parse("{\"type\":\"object\",\"additionalProperties\":false,\"required\":[\"ok\"],\"properties\":{\"ok\":{\"type\":\"boolean\"}}}");

        [Fact]
        public async Task CompleteStructuredAsync_SendsTheImageAndAStrictSchema()
        {
            var fake = new FakeHttpMessageHandler();
            fake.QueueJson(HttpStatusCode.OK,
                "{\"choices\":[{\"message\":{\"content\":\"{\\\"ok\\\":true}\"}}]}");
            using (var chatHttp = new HttpClient(fake))
            using (var chat = new CodexChatService(chatHttp))
            {
                var text = await chat.CompleteStructuredAsync("instructions here", TextAndImage(), "page_plan", Schema(), "Low", CancellationToken.None);

                Assert.Equal("{\"ok\":true}", text);
                var body = JObject.Parse(fake.RequestBodies[0]);
                Assert.Equal("test-model", (string)body["model"]);
                var messages = (JArray)body["messages"];
                Assert.Equal("instructions here", (string)messages[0]["content"]);
                var content = (JArray)messages[1]["content"];
                Assert.Equal("text", (string)content[0]["type"]);
                Assert.Equal("image_url", (string)content[1]["type"]);
                Assert.StartsWith("data:image/jpeg;base64,", (string)content[1]["image_url"]["url"]);
                var format = body["response_format"]["json_schema"];
                Assert.Equal("json_schema", (string)body["response_format"]["type"]);
                Assert.Equal("page_plan", (string)format["name"]);
                Assert.True((bool)format["strict"]);
                Assert.True(JToken.DeepEquals(Schema(), format["schema"]));
                Assert.Equal("low", (string)body["reasoning_effort"]);
                Assert.False((bool)body["stream"]);
                Assert.Null(body["tools"]);
            }
        }

        [Fact]
        public async Task CompleteStructuredAsync_AutoEffort_OmitsReasoningEffort()
        {
            var fake = new FakeHttpMessageHandler();
            fake.QueueJson(HttpStatusCode.OK,
                "{\"choices\":[{\"message\":{\"content\":\"{}\"}}]}");
            using (var chatHttp = new HttpClient(fake))
            using (var chat = new CodexChatService(chatHttp))
            {
                await chat.CompleteStructuredAsync("i", TextAndImage(), "page_plan", Schema(), "Auto", CancellationToken.None);

                Assert.Null(JObject.Parse(fake.RequestBodies[0])["reasoning_effort"]);
            }
        }

        [Fact]
        public async Task CompleteStructuredAsync_RateLimited_ThrowsWithStatusAndRetryAfter()
        {
            var fake = new FakeHttpMessageHandler();
            fake.Queue(_ =>
            {
                var response = new HttpResponseMessage((HttpStatusCode)429) { Content = new StringContent("{\"detail\":\"slow down\"}") };
                response.Headers.RetryAfter = new RetryConditionHeaderValue(TimeSpan.FromSeconds(7));
                return response;
            });
            using (var chatHttp = new HttpClient(fake))
            using (var chat = new CodexChatService(chatHttp))
            {
                var ex = await Assert.ThrowsAsync<CodexBackendException>(
                    () => chat.CompleteStructuredAsync("i", TextAndImage(), "page_plan", Schema(), "Low", CancellationToken.None));

                Assert.Equal(429, (int)ex.StatusCode);
                Assert.Equal(TimeSpan.FromSeconds(7), ex.RetryAfter);
                Assert.Contains("slow down", ex.Message);
            }
        }
    }
}
