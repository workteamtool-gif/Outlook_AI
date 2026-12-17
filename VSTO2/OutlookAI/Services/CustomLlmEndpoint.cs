using System;
using System.Collections.Generic;
using System.Linq;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Threading;
using System.Threading.Tasks;
using Newtonsoft.Json.Linq;

namespace OutlookAI.Services
{
    /// <summary>
    /// Helpers for OpenAI-compatible custom LLM providers: URL normalization,
    /// message/content conversion from internal Responses-API history, and
    /// optional <c>GET /models</c> discovery.
    /// </summary>
    internal static class CustomLlmEndpoint
    {
        public static string NormalizeBaseUrl(string baseUrl)
        {
            if (string.IsNullOrWhiteSpace(baseUrl))
            {
                throw new InvalidOperationException(
                    "Custom LLM Base URL is not configured. Open Settings to configure it.");
            }
            var trimmed = baseUrl.Trim().TrimEnd('/');
            if (!Uri.TryCreate(trimmed, UriKind.Absolute, out var uri)
                || (uri.Scheme != Uri.UriSchemeHttp && uri.Scheme != Uri.UriSchemeHttps))
            {
                throw new InvalidOperationException(
                    "Custom LLM Base URL must be a valid http:// or https:// URL.");
            }
            return trimmed;
        }

        public static string BuildChatCompletionsUrl(string baseUrl)
        {
            var normalized = NormalizeBaseUrl(baseUrl);
            if (normalized.EndsWith("/chat/completions", StringComparison.OrdinalIgnoreCase))
            {
                return normalized;
            }
            return normalized + "/chat/completions";
        }

        public static string BuildModelsUrl(string baseUrl)
        {
            var normalized = NormalizeBaseUrl(baseUrl);
            const string suffix = "/chat/completions";
            if (normalized.EndsWith(suffix, StringComparison.OrdinalIgnoreCase))
            {
                normalized = normalized.Substring(0, normalized.Length - suffix.Length);
            }
            return normalized + "/models";
        }

        public static void ApplyAuthHeader(HttpRequestMessage request, string apiKey)
        {
            if (!string.IsNullOrWhiteSpace(apiKey))
            {
                request.Headers.Authorization = new AuthenticationHeaderValue("Bearer", apiKey.Trim());
            }
        }

        /// <summary>
        /// Converts <see cref="Services.Chat.ConversationContext"/> instructions
        /// and Responses-shaped history items into OpenAI Chat Completions
        /// <c>messages</c>, coalescing each round's assistant text +
        /// <c>function_call</c> items into a single assistant message with
        /// <c>tool_calls</c> before emitting <c>tool</c> responses.
        /// </summary>
        public static JArray BuildMessages(string systemInstructions, IReadOnlyList<JObject> history)
        {
            var messages = new JArray();
            if (!string.IsNullOrEmpty(systemInstructions))
            {
                messages.Add(new JObject(
                    new JProperty("role", "system"),
                    new JProperty("content", systemInstructions)));
            }

            string pendingAssistantText = null;
            var pendingToolCalls = new List<JObject>();
            var pendingToolOutputs = new List<JObject>();

            void FlushAssistantRound()
            {
                if (pendingAssistantText == null && pendingToolCalls.Count == 0 && pendingToolOutputs.Count == 0)
                {
                    return;
                }

                if (pendingAssistantText != null || pendingToolCalls.Count > 0)
                {
                    var assistantMsg = new JObject(new JProperty("role", "assistant"));
                    if (pendingAssistantText != null)
                    {
                        assistantMsg.Add(new JProperty("content", pendingAssistantText));
                    }
                    else
                    {
                        assistantMsg.Add(new JProperty("content", JValue.CreateNull()));
                    }
                    if (pendingToolCalls.Count > 0)
                    {
                        assistantMsg.Add(new JProperty("tool_calls", new JArray(pendingToolCalls)));
                    }
                    messages.Add(assistantMsg);
                }

                foreach (var toolOutput in pendingToolOutputs)
                {
                    messages.Add(toolOutput);
                }

                pendingAssistantText = null;
                pendingToolCalls.Clear();
                pendingToolOutputs.Clear();
            }

            if (history != null)
            {
                foreach (var item in history)
                {
                    if (item == null) continue;
                    var type = (string)item["type"];
                    var role = (string)item["role"];

                    if (type == "function_call")
                    {
                        var callId = (string)item["call_id"] ?? (string)item["id"] ?? "";
                        var name = (string)item["name"] ?? "";
                        var args = (string)item["arguments"] ?? "{}";
                        pendingToolCalls.Add(new JObject(
                            new JProperty("id", callId),
                            new JProperty("type", "function"),
                            new JProperty("function", new JObject(
                                new JProperty("name", name),
                                new JProperty("arguments", args)))));
                    }
                    else if (type == "function_call_output")
                    {
                        var callId = (string)item["call_id"] ?? (string)item["id"] ?? "";
                        var output = (string)item["output"] ?? "";
                        pendingToolOutputs.Add(new JObject(
                            new JProperty("role", "tool"),
                            new JProperty("tool_call_id", callId),
                            new JProperty("content", output)));
                    }
                    else if (string.Equals(role, "assistant", StringComparison.OrdinalIgnoreCase))
                    {
                        if (pendingToolCalls.Count > 0 || pendingToolOutputs.Count > 0)
                        {
                            FlushAssistantRound();
                        }
                        var content = item["content"];
                        var text = content != null && content.Type == JTokenType.String
                            ? (string)content
                            : (content != null ? content.ToString() : "");
                        pendingAssistantText = pendingAssistantText == null
                            ? text
                            : pendingAssistantText + text;
                    }
                    else
                    {
                        FlushAssistantRound();
                        var effectiveRole = string.IsNullOrEmpty(role) ? "user" : role;
                        var content = item["content"];
                        messages.Add(new JObject(
                            new JProperty("role", effectiveRole),
                            new JProperty("content", content ?? "")));
                    }
                }
            }

            FlushAssistantRound();
            return messages;
        }

        /// <summary>
        /// Converts Responses-API content parts (<c>input_text</c>,
        /// <c>input_image</c>) into Chat Completions content parts
        /// (<c>text</c>, <c>image_url</c>).
        /// </summary>
        public static JArray ConvertContentParts(IReadOnlyList<JObject> responsesParts)
        {
            var result = new JArray();
            if (responsesParts == null) return result;

            foreach (var part in responsesParts)
            {
                if (part == null) continue;
                var type = (string)part["type"];
                if (type == "input_text" || type == "text")
                {
                    result.Add(new JObject(
                        new JProperty("type", "text"),
                        new JProperty("text", (string)part["text"] ?? "")));
                }
                else if (type == "input_image")
                {
                    result.Add(new JObject(
                        new JProperty("type", "image_url"),
                        new JProperty("image_url", new JObject(
                            new JProperty("url", (string)part["image_url"] ?? "")))));
                }
                else
                {
                    result.Add(part);
                }
            }
            return result;
        }

        public static async Task<List<string>> FetchModelsAsync(
            HttpClient http,
            string baseUrl,
            string apiKey,
            CancellationToken cancellationToken)
        {
            var url = BuildModelsUrl(baseUrl);
            using (var request = new HttpRequestMessage(HttpMethod.Get, url))
            {
                ApplyAuthHeader(request, apiKey);
                request.Headers.Accept.ParseAdd("application/json");
                using (var response = await http.SendAsync(request, cancellationToken).ConfigureAwait(false))
                {
                    var body = await response.Content.ReadAsStringAsync().ConfigureAwait(false);
                    if (!response.IsSuccessStatusCode)
                    {
                        throw new CodexBackendException(
                            response.StatusCode,
                            null,
                            "Provider returned HTTP " + (int)response.StatusCode + ": " + body);
                    }

                    return ParseModelIds(body);
                }
            }
        }

        internal static List<string> ParseModelIds(string json)
        {
            var ids = new List<string>();
            if (string.IsNullOrWhiteSpace(json)) return ids;

            var token = JToken.Parse(json);
            JArray array = null;
            if (token is JObject obj)
            {
                array = (obj["data"] as JArray) ?? (obj["models"] as JArray);
            }
            else if (token is JArray arr)
            {
                array = arr;
            }

            if (array == null) return ids;

            var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (var item in array)
            {
                string id = null;
                if (item is JObject entry)
                {
                    id = (string)entry["id"] ?? (string)entry["name"];
                }
                else if (item.Type == JTokenType.String)
                {
                    id = (string)item;
                }
                if (!string.IsNullOrWhiteSpace(id) && seen.Add(id.Trim()))
                {
                    ids.Add(id.Trim());
                }
            }
            ids.Sort(StringComparer.OrdinalIgnoreCase);
            return ids;
        }
    }
}
