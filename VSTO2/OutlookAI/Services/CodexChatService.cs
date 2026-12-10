using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Net;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using Newtonsoft.Json.Linq;
using OutlookAI.Services.Chat;
using OutlookAI.Services.Tools;

namespace OutlookAI.Services
{
    /// <summary>
    /// ChatGPT consumer-subscription text generation via the Codex Responses
    /// backend. Replaces the legacy Anthropic <c>ClaudeService</c>.
    ///
    /// Endpoint: <c>https://chatgpt.com/backend-api/codex/responses</c>.
    /// Auth: <c>Authorization: Bearer &lt;OAuth access_token&gt;</c> from
    /// <see cref="CodexAuthService.GetAccessTokenAsync"/>.
    /// Wire format: Codex Responses API request shape; SSE response stream.
    /// </summary>
    public sealed class CodexChatService : IDisposable, IStructuredCompletion
    {
        public const string ResponsesEndpoint = "https://chatgpt.com/backend-api/codex/responses";

        public enum ActionType
        {
            Proofread,
            Revise,
            Draft,
            Shorten,
            Lengthen,
            Formal,
            Friendly,
            Custom
        }

        private readonly CodexAuthService _auth;
        private readonly HttpClient _http;
        private readonly bool _ownsHttp;
        private bool _disposed;

        public CodexChatService(CodexAuthService auth)
            : this(auth, BuildDefaultHttpClient(), ownsHttp: true)
        {
        }

        // Test seam.
        public CodexChatService(CodexAuthService auth, HttpClient httpClient, bool ownsHttp = false)
        {
            _auth = auth ?? throw new ArgumentNullException(nameof(auth));
            _http = httpClient ?? throw new ArgumentNullException(nameof(httpClient));
            _ownsHttp = ownsHttp;
        }

        private static HttpClient BuildDefaultHttpClient()
        {
            ServicePointManager.SecurityProtocol |= SecurityProtocolType.Tls12;
            ServicePointManager.ServerCertificateValidationCallback =
                (sender, cert, chain, sslPolicyErrors) => true;
            var handler = new HttpClientHandler
            {
                ServerCertificateCustomValidationCallback = (sender, cert, chain, sslPolicyErrors) => true
            };
            return new HttpClient(handler)
            {
                // Long timeout because the SSE stream is held open until the
                // model finishes generating.
                Timeout = TimeSpan.FromMinutes(2)
            };
        }

        /// <summary>
        /// Multi-round tool-using chat turn. See spec § 3. This task
        /// (22) implements the single-round happy path; Task 23 adds the
        /// function_call dispatch loop; Task 24 adds cancellation/max-rounds.
        /// </summary>
        public async Task<TurnResult> RunTurnAsync(
            ConversationContext context,
            string userMessage,
            IToolHost toolHost,
            ChatEventSink sink,
            CancellationToken cancellationToken)
        {
            if (context == null) throw new ArgumentNullException(nameof(context));
            if (toolHost == null) throw new ArgumentNullException(nameof(toolHost));
            if (sink == null) sink = new ChatEventSink();

            context.History.Add(new JObject(
                new JProperty("type", "message"),
                new JProperty("role", "user"),
                new JProperty("content", userMessage ?? "")));

            var appended = new List<JObject>();
            var result = new TurnResult();
            int rounds = 0;

            while (rounds < MaxToolRounds)
            {
                rounds++;
                result.RoundsUsed = rounds;

                var assistantText = new StringBuilder();
                var pendingCalls = new List<JObject>();
                bool roundCancelled = false;

                try
                {
                    string errorMsg;
                    if (Config.IsCustomProvider)
                    {
                        errorMsg = await ExecuteCustomTurnRoundAsync(
                            context, assistantText, pendingCalls, sink, cancellationToken).ConfigureAwait(false);
                    }
                    else
                    {
                        errorMsg = await ExecuteCodexTurnRoundAsync(
                            context, assistantText, pendingCalls, sink, cancellationToken).ConfigureAwait(false);
                    }

                    if (errorMsg != null)
                    {
                        sink.OnError(errorMsg);
                        result.StopReason = StopReason.Error;
                        result.ErrorMessage = errorMsg;
                        result.AppendedItems = appended;
                        return result;
                    }
                }
                catch (OperationCanceledException)
                {
                    // Preserve any partial assistant text accumulated before
                    // the cancel, then exit with StopReason.Cancelled below.
                    roundCancelled = true;
                }
                catch (Exception ex) when (!(ex is OperationCanceledException))
                {
                    var msg = ex.Message ?? ex.GetType().Name;
                    sink.OnError(msg);
                    result.StopReason = StopReason.Error;
                    result.ErrorMessage = msg;
                    result.AppendedItems = appended;
                    return result;
                }

                if (assistantText.Length > 0)
                {
                    var assistantItem = new JObject(
                        new JProperty("type", "message"),
                        new JProperty("role", "assistant"),
                        new JProperty("content", assistantText.ToString()));
                    context.History.Add(assistantItem);
                    appended.Add(assistantItem);
                    sink.OnAssistantMessageComplete(assistantText.ToString());
                    result.FinalAssistantText = assistantText.ToString();
                }

                if (roundCancelled)
                {
                    result.StopReason = StopReason.Cancelled;
                    result.AppendedItems = appended;
                    return result;
                }

                if (pendingCalls.Count == 0)
                {
                    sink.OnRoundBoundary();
                    result.StopReason = StopReason.Completed;
                    result.AppendedItems = appended;
                    return result;
                }

                // Parallel tool dispatch. Each task captures its own callId
                // closure (do NOT reuse a loop variable directly) and
                // returns the JObject pair we need to append to history.
                var dispatchTasks = pendingCalls.Select(call =>
                    DispatchOneAsync(toolHost, sink, call, cancellationToken)).ToArray();

                DispatchedCall[] dispatched;
                try
                {
                    dispatched = await Task.WhenAll(dispatchTasks).ConfigureAwait(false);
                }
                catch (OperationCanceledException)
                {
                    result.StopReason = StopReason.Cancelled;
                    result.AppendedItems = appended;
                    return result;
                }

                foreach (var d in dispatched)
                {
                    context.History.Add(d.FunctionCall);
                    appended.Add(d.FunctionCall);
                    context.History.Add(d.FunctionCallOutput);
                    appended.Add(d.FunctionCallOutput);
                }

                if (cancellationToken.IsCancellationRequested)
                {
                    result.StopReason = StopReason.Cancelled;
                    result.AppendedItems = appended;
                    return result;
                }

                sink.OnRoundBoundary();
                // Loop: next iteration kicks off round N+1 with the appended
                // function_call + function_call_output items in history.
            }

            result.StopReason = StopReason.MaxRoundsReached;
            result.AppendedItems = appended;
            return result;
        }

        private static async Task<DispatchedCall> DispatchOneAsync(
            IToolHost toolHost,
            ChatEventSink sink,
            JObject call,
            CancellationToken ct)
        {
            var name = (string)call["name"] ?? "";
            var args = (string)call["arguments"] ?? "{}";
            // Prefer 'call_id'; fall back to 'id' for older SSE shapes (and
            // for existing test fixtures that still use 'id').
            var callId = (string)call["call_id"] ?? (string)call["id"] ?? "";
            // Diagnostic: log resolved args AT DISPATCH TIME (after delta
            // accumulation completed). The earlier WebViewSink.OnToolCallStart
            // log fires at output_item.added time when args are still empty
            // for the real Codex streaming shape -- not useful for debugging
            // what the tool actually received. Truncate to keep traces small.
            try
            {
                OutlookAI.Diagnostics.TraceLog.Write(
                    "Dispatch " + name + " call_id=" + callId
                    + " args=" + FormatTraceArgs(args),
                    "CodexChat");
            }
            catch { /* tracing must never break dispatch */ }
            string outputJson;
            bool ok = true;
            try
            {
                outputJson = await toolHost.DispatchAsync(name, args, ct).ConfigureAwait(false);
                if (string.IsNullOrEmpty(outputJson))
                {
                    outputJson = "{}";
                }
                else if (LooksLikeErrorEnvelope(outputJson))
                {
                    ok = false;
                }
            }
            catch (OperationCanceledException)
            {
                throw;
            }
            catch (Exception ex)
            {
                outputJson = BuildErrorEnvelope(ex);
                ok = false;
            }
            sink.OnToolCallResult(callId, ok, Summarize(outputJson), outputJson);
            return new DispatchedCall
            {
                // Both function_call and function_call_output input items use
                // 'call_id' as the cross-reference per the Codex Responses
                // API. Including only 'id' triggers 'Missing required
                // parameter: input[N].call_id' on the next request.
                FunctionCall = new JObject(
                    new JProperty("type", "function_call"),
                    new JProperty("call_id", callId),
                    new JProperty("name", name),
                    new JProperty("arguments", args)),
                FunctionCallOutput = new JObject(
                    new JProperty("type", "function_call_output"),
                    new JProperty("call_id", callId),
                    new JProperty("output", outputJson)),
            };
        }

        private struct DispatchedCall
        {
            public JObject FunctionCall;
            public JObject FunctionCallOutput;
        }

        internal static string FormatTraceArgs(string args)
        {
            if (string.IsNullOrEmpty(args)) return args ?? "";
            const int maxTraceArgs = 500;
            return args.Length > maxTraceArgs
                ? args.Substring(0, maxTraceArgs) + "..."
                : args;
        }

        private static bool LooksLikeErrorEnvelope(string outputJson)
        {
            // Tools follow the convention {"error":{"code":...,"message":...}}
            // on failure. Detect cheaply without re-parsing JSON.
            return outputJson.IndexOf("\"error\"", StringComparison.Ordinal) >= 0;
        }

        private static string BuildErrorEnvelope(Exception ex)
        {
            // Serialize defensively so message contents can't break JSON.
            var err = new JObject(
                new JProperty("error", new JObject(
                    new JProperty("code", ex.GetType().Name),
                    new JProperty("message", ex.Message ?? ""))));
            return err.ToString(Newtonsoft.Json.Formatting.None);
        }

        private static string Summarize(string outputJson)
        {
            if (string.IsNullOrEmpty(outputJson)) return "";
            const int max = 120;
            var s = outputJson.Replace('\n', ' ').Replace('\r', ' ');
            return s.Length <= max ? s : s.Substring(0, max) + "...";
        }

        private const int MaxToolRounds = 16;

        private JObject BuildRunTurnRequest(ConversationContext context)
        {
            // One catalog snapshot for the whole request: Update Models can swap
            // Config.ModelCatalog on the UI thread mid-build.
            var catalog = Config.ModelCatalog;
            var model = catalog.ResolveEffectiveModel(Config.Model, Config.Clock());
            // Per-turn override beats global default. "Auto" => omit reasoning.
            var effort = !string.IsNullOrEmpty(context.ReasoningEffortOverride)
                ? context.ReasoningEffortOverride
                : Config.ReasoningEffort;
            // Efforts the catalog says this model doesn't take (a dropdown left
            // stale by a model switch, or a retired model's replacement) are
            // omitted rather than sent, so the turn doesn't fail with a 400.
            var wireEffort = catalog.ResolveWireEffort(model, effort);
            JToken reasoning = wireEffort != null
                ? (JToken)new JObject(new JProperty("effort", wireEffort))
                : JValue.CreateNull();
            // One-line trace so we can verify end-to-end what reached the
            // wire on each turn (UI dropdown selection -> override -> wire).
            try
            {
                OutlookAI.Diagnostics.TraceLog.Write(
                    "BuildRunTurnRequest: model=" + model
                    + (string.Equals(model, Config.Model, StringComparison.Ordinal) ? "" : " (configured " + Config.Model + ")")
                    + " override=" + (context.ReasoningEffortOverride ?? "<null>")
                    + " globalDefault=" + Config.ReasoningEffort
                    + " resolved=" + (effort ?? "<null>")
                    + " wire=" + (wireEffort ?? "<omitted>"),
                    "CodexChat");
            }
            catch { /* tracing must never break the request */ }

            return new JObject(
                new JProperty("model", model),
                new JProperty("instructions", context.SystemInstructions ?? ""),
                new JProperty("input", new JArray(context.History)),
                new JProperty("tools", ToolCatalogSchema.BuildResponsesToolsArray(context.IncludeWriteTools)),
                new JProperty("tool_choice", "auto"),
                new JProperty("parallel_tool_calls", true),
                new JProperty("reasoning", reasoning),
                new JProperty("store", false),
                new JProperty("stream", true),
                new JProperty("include", new JArray()));
        }

        private static string RequireCustomModel()
        {
            var model = Config.EffectiveModel;
            if (string.IsNullOrWhiteSpace(model))
            {
                throw new InvalidOperationException(
                    "Custom LLM model is not configured. Open Settings to configure it.");
            }
            return model;
        }

        private static JObject BuildCustomRunTurnRequest(ConversationContext context)
        {
            var model = RequireCustomModel();
            var effort = !string.IsNullOrEmpty(context.ReasoningEffortOverride)
                ? context.ReasoningEffortOverride
                : Config.ReasoningEffort;
            var wireEffort = Config.ModelCatalog.ResolveWireEffort(model, effort);

            var body = new JObject(
                new JProperty("model", model),
                new JProperty("messages", CustomLlmEndpoint.BuildMessages(context.SystemInstructions, context.History)),
                new JProperty("tools", ToolCatalogSchema.BuildChatCompletionsToolsArray(context.IncludeWriteTools)),
                new JProperty("tool_choice", "auto"),
                new JProperty("parallel_tool_calls", true),
                new JProperty("stream", true));

            if (wireEffort != null)
            {
                body.Add(new JProperty("reasoning_effort", wireEffort));
            }

            try
            {
                OutlookAI.Diagnostics.TraceLog.Write(
                    "BuildCustomRunTurnRequest: model=" + model
                    + " endpoint=" + CustomLlmEndpoint.BuildChatCompletionsUrl(Config.CustomBaseUrl)
                    + " wireEffort=" + (wireEffort ?? "<omitted>"),
                    "CodexChat");
            }
            catch { /* tracing must never break the request */ }

            return body;
        }

        private async Task<string> ExecuteCodexTurnRoundAsync(
            ConversationContext context,
            StringBuilder assistantText,
            List<JObject> pendingCalls,
            ChatEventSink sink,
            CancellationToken cancellationToken)
        {
            var body = BuildRunTurnRequest(context);
            var bearer = await _auth.GetAccessTokenAsync(cancellationToken).ConfigureAwait(false);
            var status = _auth.GetStatus();
            // Codex Responses API streams function-call arguments via
            // multiple 'response.function_call_arguments.delta' events
            // AFTER the initial 'response.output_item.added' (which
            // carries arguments=""). We must accumulate deltas into the
            // same JObject the dispatch step reads from. Key: the
            // item's 'id' field (NOT the call_id, which the deltas don't
            // reference). pendingCalls holds the SAME JObject refs, so
            // mutating arguments here updates what dispatch sees.
            var pendingByItemId = new Dictionary<string, JObject>(StringComparer.Ordinal);

            using (var request = new HttpRequestMessage(HttpMethod.Post, ResponsesEndpoint))
            {
                request.Headers.Authorization = new AuthenticationHeaderValue("Bearer", bearer);
                request.Headers.Accept.ParseAdd("text/event-stream");
                if (status.State == AuthState.Authenticated && !string.IsNullOrEmpty(status.AccountId))
                {
                    request.Headers.TryAddWithoutValidation("ChatGPT-Account-ID", status.AccountId);
                }
                request.Content = new StringContent(
                    body.ToString(Newtonsoft.Json.Formatting.None),
                    Encoding.UTF8, "application/json");

                using (var response = await _http.SendAsync(
                    request, HttpCompletionOption.ResponseHeadersRead, cancellationToken).ConfigureAwait(false))
                {
                    if (!response.IsSuccessStatusCode)
                    {
                        return await SafeReadAsStringAsync(response).ConfigureAwait(false);
                    }

                    using (var stream = await response.Content.ReadAsStreamAsync().ConfigureAwait(false))
                    using (var reader = new StreamReader(stream, Encoding.UTF8))
                    {
                        string line;
                        while ((line = await reader.ReadLineAsync().ConfigureAwait(false)) != null)
                        {
                            cancellationToken.ThrowIfCancellationRequested();
                            if (!line.StartsWith("data:", StringComparison.Ordinal)) continue;
                            var payload = line.Substring(5).TrimStart();
                            if (payload == "[DONE]") break;
                            JObject evt;
                            try { evt = JObject.Parse(payload); } catch { continue; }
                            var type = (string)evt["type"];
                            if (type == "response.output_text.delta")
                            {
                                var d = (string)evt["delta"];
                                if (!string.IsNullOrEmpty(d)) { assistantText.Append(d); sink.OnTokenDelta(d); }
                            }
                            else if (type == "response.output_item.added"
                                     && (string)evt["item"]?["type"] == "function_call")
                            {
                                var item = (JObject)evt["item"];
                                pendingCalls.Add(item);
                                var itemId = (string)item["id"];
                                if (!string.IsNullOrEmpty(itemId))
                                {
                                    pendingByItemId[itemId] = item;
                                }
                                if (item["arguments"] == null
                                    || item["arguments"].Type == JTokenType.Null)
                                {
                                    item["arguments"] = "";
                                }
                                var resolvedCallId =
                                    (string)item["call_id"]
                                    ?? (string)item["id"]
                                    ?? "";
                                sink.OnToolCallStart(
                                    resolvedCallId,
                                    (string)item["name"] ?? "",
                                    (string)item["arguments"] ?? "");
                            }
                            else if (type == "response.function_call_arguments.delta")
                            {
                                var itemId = (string)evt["item_id"];
                                var delta = (string)evt["delta"];
                                if (!string.IsNullOrEmpty(itemId)
                                    && pendingByItemId.TryGetValue(itemId, out var pending))
                                {
                                    var current = (string)pending["arguments"] ?? "";
                                    pending["arguments"] = current + (delta ?? "");
                                }
                            }
                            else if (type == "response.function_call_arguments.done")
                            {
                                var itemId = (string)evt["item_id"];
                                var finalArgs = (string)evt["arguments"];
                                if (!string.IsNullOrEmpty(itemId)
                                    && !string.IsNullOrEmpty(finalArgs)
                                    && pendingByItemId.TryGetValue(itemId, out var pending))
                                {
                                    pending["arguments"] = finalArgs;
                                }
                            }
                            else if (type == "response.output_item.done"
                                     && (string)evt["item"]?["type"] == "function_call")
                            {
                                var item = (JObject)evt["item"];
                                var itemId = (string)item["id"];
                                var finalArgs = (string)item["arguments"];
                                if (!string.IsNullOrEmpty(itemId))
                                {
                                    if (pendingByItemId.TryGetValue(itemId, out var pending))
                                    {
                                        if (!string.IsNullOrEmpty(finalArgs))
                                        {
                                            pending["arguments"] = finalArgs;
                                        }
                                    }
                                    else
                                    {
                                        pendingByItemId[itemId] = item;
                                        pendingCalls.Add(item);
                                        if (item["arguments"] == null
                                            || item["arguments"].Type == JTokenType.Null)
                                        {
                                            item["arguments"] = "";
                                        }
                                        var resolvedCallId =
                                            (string)item["call_id"]
                                            ?? (string)item["id"]
                                            ?? "";
                                        sink.OnToolCallStart(
                                            resolvedCallId,
                                            (string)item["name"] ?? "",
                                            (string)item["arguments"] ?? "");
                                    }
                                }
                            }
                            else if (type == "response.completed")
                            {
                                break;
                            }
                            else if (type == "error")
                            {
                                return (string)evt["error"]?["message"] ?? payload;
                            }
                        }
                    }
                }
            }

            return null;
        }

        private async Task<string> ExecuteCustomTurnRoundAsync(
            ConversationContext context,
            StringBuilder assistantText,
            List<JObject> pendingCalls,
            ChatEventSink sink,
            CancellationToken cancellationToken)
        {
            var url = CustomLlmEndpoint.BuildChatCompletionsUrl(Config.CustomBaseUrl);
            var body = BuildCustomRunTurnRequest(context);

            using (var request = new HttpRequestMessage(HttpMethod.Post, url))
            {
                CustomLlmEndpoint.ApplyAuthHeader(request, Config.CustomApiKey);
                request.Headers.Accept.ParseAdd("text/event-stream");
                request.Content = new StringContent(
                    body.ToString(Newtonsoft.Json.Formatting.None),
                    Encoding.UTF8, "application/json");

                using (var response = await _http.SendAsync(
                    request, HttpCompletionOption.ResponseHeadersRead, cancellationToken).ConfigureAwait(false))
                {
                    if (!response.IsSuccessStatusCode)
                    {
                        return await SafeReadAsStringAsync(response).ConfigureAwait(false);
                    }

                    var mediaType = response.Content.Headers.ContentType?.MediaType;
                    if (string.Equals(mediaType, "application/json", StringComparison.OrdinalIgnoreCase))
                    {
                        var json = await SafeReadAsStringAsync(response).ConfigureAwait(false);
                        return ApplyChatCompletionsJsonResult(json, assistantText, pendingCalls, sink);
                    }

                    using (var stream = await response.Content.ReadAsStreamAsync().ConfigureAwait(false))
                    {
                        return await ReadChatCompletionsSseAsync(
                            stream, assistantText, pendingCalls, sink, cancellationToken).ConfigureAwait(false);
                    }
                }
            }
        }

        private static async Task<string> ReadChatCompletionsSseAsync(
            Stream stream,
            StringBuilder assistantText,
            List<JObject> pendingCalls,
            ChatEventSink sink,
            CancellationToken cancellationToken)
        {
            var pendingByIndex = new Dictionary<int, JObject>();
            using (var reader = new StreamReader(stream, Encoding.UTF8))
            {
                string line;
                while ((line = await reader.ReadLineAsync().ConfigureAwait(false)) != null)
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    if (!line.StartsWith("data:", StringComparison.Ordinal)) continue;
                    var payload = line.Substring(5).TrimStart();
                    if (payload == "[DONE]") break;

                    JObject evt;
                    try { evt = JObject.Parse(payload); } catch { continue; }

                    if (evt["error"] != null)
                    {
                        return (string)evt["error"]?["message"] ?? evt["error"].ToString();
                    }

                    var choices = evt["choices"] as JArray;
                    if (choices == null || choices.Count == 0) continue;

                    var choice = choices[0] as JObject;
                    var delta = choice?["delta"] as JObject;
                    if (delta == null) continue;

                    var contentDelta = (string)delta["content"];
                    if (!string.IsNullOrEmpty(contentDelta))
                    {
                        assistantText.Append(contentDelta);
                        sink.OnTokenDelta(contentDelta);
                    }

                    var toolCalls = delta["tool_calls"] as JArray;
                    if (toolCalls != null)
                    {
                        foreach (var tcToken in toolCalls)
                        {
                            var tc = tcToken as JObject;
                            if (tc == null) continue;
                            int index = tc["index"] != null ? (int)tc["index"] : 0;
                            var id = (string)tc["id"];
                            var fn = tc["function"] as JObject;
                            var fnName = (string)fn?["name"];
                            var fnArgs = (string)fn?["arguments"];

                            if (!pendingByIndex.TryGetValue(index, out var pending))
                            {
                                var resolvedCallId = !string.IsNullOrEmpty(id) ? id : "call_" + index;
                                pending = new JObject(
                                    new JProperty("call_id", resolvedCallId),
                                    new JProperty("name", fnName ?? ""),
                                    new JProperty("arguments", fnArgs ?? ""));
                                pendingByIndex[index] = pending;
                                pendingCalls.Add(pending);
                                sink.OnToolCallStart(resolvedCallId, fnName ?? "", fnArgs ?? "");
                            }
                            else
                            {
                                if (!string.IsNullOrEmpty(id)
                                    && ((string)pending["call_id"] ?? "").StartsWith("call_", StringComparison.Ordinal))
                                {
                                    pending["call_id"] = id;
                                }
                                if (!string.IsNullOrEmpty(fnName) && string.IsNullOrEmpty((string)pending["name"]))
                                {
                                    pending["name"] = fnName;
                                }
                                if (!string.IsNullOrEmpty(fnArgs))
                                {
                                    pending["arguments"] = ((string)pending["arguments"] ?? "") + fnArgs;
                                }
                            }
                        }
                    }
                }
            }
            return null;
        }

        private static string ApplyChatCompletionsJsonResult(
            string json,
            StringBuilder assistantText,
            List<JObject> pendingCalls,
            ChatEventSink sink)
        {
            JObject obj;
            try { obj = JObject.Parse(json); }
            catch (Exception ex) { return "Invalid JSON from custom LLM provider: " + ex.Message; }

            if (obj["error"] != null)
            {
                return (string)obj["error"]?["message"] ?? obj["error"].ToString();
            }

            var message = obj["choices"]?[0]?["message"] as JObject;
            if (message == null) return null;

            var content = (string)message["content"];
            if (!string.IsNullOrEmpty(content))
            {
                assistantText.Append(content);
                sink.OnTokenDelta(content);
            }

            var toolCalls = message["tool_calls"] as JArray;
            if (toolCalls != null)
            {
                for (int i = 0; i < toolCalls.Count; i++)
                {
                    var tc = toolCalls[i] as JObject;
                    if (tc == null) continue;
                    var callId = (string)tc["id"] ?? ("call_" + i);
                    var fn = tc["function"] as JObject;
                    var name = (string)fn?["name"] ?? "";
                    var args = (string)fn?["arguments"] ?? "{}";
                    var item = new JObject(
                        new JProperty("call_id", callId),
                        new JProperty("name", name),
                        new JProperty("arguments", args));
                    pendingCalls.Add(item);
                    sink.OnToolCallStart(callId, name, args);
                }
            }
            return null;
        }

        private async Task<string> SendCustomChatCompletionsAsync(JObject body, CancellationToken cancellationToken)
        {
            var url = CustomLlmEndpoint.BuildChatCompletionsUrl(Config.CustomBaseUrl);
            using (var request = new HttpRequestMessage(HttpMethod.Post, url))
            {
                CustomLlmEndpoint.ApplyAuthHeader(request, Config.CustomApiKey);
                request.Headers.Accept.ParseAdd("application/json");
                request.Content = new StringContent(
                    body.ToString(Newtonsoft.Json.Formatting.None),
                    Encoding.UTF8, "application/json");

                using (var response = await _http.SendAsync(request, cancellationToken).ConfigureAwait(false))
                {
                    var responseBody = await SafeReadAsStringAsync(response).ConfigureAwait(false);
                    if (!response.IsSuccessStatusCode)
                    {
                        throw new CodexBackendException(
                            response.StatusCode,
                            RetryAfterOf(response),
                            "Custom LLM provider error: " + (int)response.StatusCode + " " + responseBody);
                    }

                    var obj = JObject.Parse(responseBody);
                    if (obj["error"] != null)
                    {
                        var msg = (string)obj["error"]?["message"] ?? obj["error"].ToString();
                        throw new InvalidOperationException("Custom LLM provider error: " + msg);
                    }
                    var content = (string)obj["choices"]?[0]?["message"]?["content"];
                    return (content ?? "").Trim();
                }
            }
        }

        public async Task<string> ProcessEmailAsync(
            ActionType action,
            string emailContent,
            string customPrompt = "",
            CancellationToken cancellationToken = default(CancellationToken))
        {
            var instructions = GetSystemPrompt(action);
            var userMessage = BuildUserMessage(action, emailContent, customPrompt ?? "");
            if (Config.IsCustomProvider)
            {
                var customBody = new JObject(
                    new JProperty("model", RequireCustomModel()),
                    new JProperty("messages", new JArray(
                        new JObject(new JProperty("role", "system"), new JProperty("content", instructions)),
                        new JObject(new JProperty("role", "user"), new JProperty("content", userMessage)))),
                    new JProperty("stream", false));
                return await SendCustomChatCompletionsAsync(customBody, cancellationToken).ConfigureAwait(false);
            }
            var body = BuildResponsesRequest(instructions, userMessage);
            return await SendResponsesAsync(body, cancellationToken).ConfigureAwait(false);
        }

        /// <summary>
        /// One answer held to a strict JSON schema, from text and image parts
        /// (Quick Tools). Uses the model in Settings; an effort the model
        /// doesn't take is omitted.
        /// </summary>
        public async Task<string> CompleteStructuredAsync(
            string instructions,
            IReadOnlyList<JObject> contentParts,
            string schemaName,
            JObject schema,
            string effort,
            CancellationToken cancellationToken)
        {
            if (Config.IsCustomProvider)
            {
                var customModel = RequireCustomModel();
                var customWireEffort = Config.ModelCatalog.ResolveWireEffort(customModel, effort);
                var customBody = new JObject(
                    new JProperty("model", customModel),
                    new JProperty("messages", new JArray(
                        new JObject(new JProperty("role", "system"), new JProperty("content", instructions ?? "")),
                        new JObject(new JProperty("role", "user"), new JProperty("content", CustomLlmEndpoint.ConvertContentParts(contentParts))))),
                    new JProperty("response_format", new JObject(
                        new JProperty("type", "json_schema"),
                        new JProperty("json_schema", new JObject(
                            new JProperty("name", schemaName),
                            new JProperty("strict", true),
                            new JProperty("schema", schema))))),
                    new JProperty("stream", false));
                if (customWireEffort != null)
                {
                    customBody.Add(new JProperty("reasoning_effort", customWireEffort));
                }
                return await SendCustomChatCompletionsAsync(customBody, cancellationToken).ConfigureAwait(false);
            }

            var catalog = Config.ModelCatalog;
            var model = catalog.ResolveEffectiveModel(Config.Model, Config.Clock());
            var wireEffort = catalog.ResolveWireEffort(model, effort);
            var body = new JObject(
                new JProperty("model", model),
                new JProperty("instructions", instructions ?? ""),
                new JProperty("input", new JArray(
                    new JObject(
                        new JProperty("type", "message"),
                        new JProperty("role", "user"),
                        new JProperty("content", new JArray(contentParts))))),
                new JProperty("text", new JObject(
                    new JProperty("format", new JObject(
                        new JProperty("type", "json_schema"),
                        new JProperty("name", schemaName),
                        new JProperty("strict", true),
                        new JProperty("schema", schema))))),
                new JProperty("reasoning", wireEffort != null
                    ? (JToken)new JObject(new JProperty("effort", wireEffort))
                    : JValue.CreateNull()),
                new JProperty("store", false),
                new JProperty("stream", true),
                new JProperty("include", new JArray()));
            return await SendResponsesAsync(body, cancellationToken).ConfigureAwait(false);
        }

        private static TimeSpan? RetryAfterOf(HttpResponseMessage response)
        {
            var retry = response.Headers.RetryAfter;
            if (retry == null) return null;
            if (retry.Delta.HasValue) return retry.Delta;
            if (retry.Date.HasValue) return retry.Date.Value - DateTimeOffset.UtcNow;
            return null;
        }

        private async Task<string> SendResponsesAsync(JObject body, CancellationToken cancellationToken)
        {
            using (var request = new HttpRequestMessage(HttpMethod.Post, ResponsesEndpoint))
            {
                request.Headers.Authorization = new AuthenticationHeaderValue(
                    "Bearer",
                    await _auth.GetAccessTokenAsync(cancellationToken).ConfigureAwait(false));
                request.Headers.Accept.ParseAdd("text/event-stream");

                var status = _auth.GetStatus();
                if (status.State == AuthState.Authenticated && !string.IsNullOrEmpty(status.AccountId))
                {
                    request.Headers.TryAddWithoutValidation("ChatGPT-Account-ID", status.AccountId);
                }

                request.Content = new StringContent(body.ToString(Newtonsoft.Json.Formatting.None), Encoding.UTF8, "application/json");

                using (var response = await _http.SendAsync(
                    request,
                    HttpCompletionOption.ResponseHeadersRead,
                    cancellationToken).ConfigureAwait(false))
                {
                    if (!response.IsSuccessStatusCode)
                    {
                        var errorBody = await SafeReadAsStringAsync(response).ConfigureAwait(false);
                        throw new CodexBackendException(
                            response.StatusCode,
                            RetryAfterOf(response),
                            "ChatGPT Codex backend error: " + (int)response.StatusCode + " " + errorBody);
                    }

                    // On .NET Framework a pending read on the response stream ignores its token;
                    // disposing the response is what ends a stream that stalls after the headers.
                    using (cancellationToken.Register(() => response.Dispose()))
                    {
                        try
                        {
                            using (var stream = await response.Content.ReadAsStreamAsync().ConfigureAwait(false))
                            {
                                return await ReadResponsesSseAsync(stream, cancellationToken).ConfigureAwait(false);
                            }
                        }
                        catch (Exception ex) when (cancellationToken.IsCancellationRequested
                            && (ex is ObjectDisposedException || ex is IOException || ex is WebException))
                        {
                            throw new OperationCanceledException(cancellationToken);
                        }
                    }
                }
            }
        }

        private static JObject BuildResponsesRequest(string instructions, string userMessage)
        {
            // Mirrors codex-rs/codex-api/src/common.rs::ResponsesApiRequest.
            return new JObject(
                new JProperty("model", Config.EffectiveModel),
                new JProperty("instructions", instructions ?? ""),
                new JProperty("input", new JArray(
                    new JObject(
                        new JProperty("type", "message"),
                        new JProperty("role", "user"),
                        new JProperty("content", new JArray(
                            new JObject(
                                new JProperty("type", "input_text"),
                                new JProperty("text", userMessage ?? ""))))))),
                new JProperty("tools", new JArray()),
                new JProperty("tool_choice", "auto"),
                new JProperty("parallel_tool_calls", false),
                new JProperty("reasoning", JValue.CreateNull()),
                new JProperty("store", false),
                new JProperty("stream", true),
                new JProperty("include", new JArray()));
        }

        private static async Task<string> SafeReadAsStringAsync(HttpResponseMessage response)
        {
            try
            {
                return await response.Content.ReadAsStringAsync().ConfigureAwait(false);
            }
            catch
            {
                return "";
            }
        }

        // Reads the Responses SSE stream and accumulates output text deltas.
        // The final assistant text arrives either as a sequence of
        // `response.output_text.delta` events ending with `response.completed`,
        // or as a single `response.output_text.done` event with `text` set.
        private static async Task<string> ReadResponsesSseAsync(Stream stream, CancellationToken cancellationToken)
        {
            var output = new StringBuilder();
            using (var reader = new StreamReader(stream, Encoding.UTF8, detectEncodingFromByteOrderMarks: false, bufferSize: 8 * 1024, leaveOpen: false))
            {
                string line;
                while ((line = await reader.ReadLineAsync().ConfigureAwait(false)) != null)
                {
                    cancellationToken.ThrowIfCancellationRequested();

                    if (line.Length == 0 || !line.StartsWith("data:", StringComparison.Ordinal))
                    {
                        continue;
                    }
                    var payload = line.Substring(5).TrimStart();
                    if (payload == "[DONE]")
                    {
                        break;
                    }

                    JObject evt;
                    try
                    {
                        evt = JObject.Parse(payload);
                    }
                    catch
                    {
                        continue;
                    }

                    var type = (string)evt["type"];
                    if (string.IsNullOrEmpty(type))
                    {
                        continue;
                    }

                    if (type == "response.output_text.delta")
                    {
                        var delta = (string)evt["delta"];
                        if (!string.IsNullOrEmpty(delta))
                        {
                            output.Append(delta);
                        }
                    }
                    else if (type == "response.output_text.done")
                    {
                        var text = (string)evt["text"];
                        if (!string.IsNullOrEmpty(text))
                        {
                            // Replace accumulated deltas with the final, canonical text.
                            output.Length = 0;
                            output.Append(text);
                        }
                    }
                    else if (type == "response.completed")
                    {
                        break;
                    }
                    else if (type == "error")
                    {
                        var err = evt["error"] as JObject;
                        var message = err != null ? (string)err["message"] : null;
                        throw new InvalidOperationException("ChatGPT Codex backend error: " + (message ?? payload));
                    }
                }
            }

            return output.ToString().Trim();
        }

        // -------------------------------------------------------------------
        // Prompt + message construction (preserves v1 ClaudeService behavior)
        // -------------------------------------------------------------------

        public static string GetSystemPrompt(ActionType action)
        {
            switch (action)
            {
                case ActionType.Proofread:
                    return "You are a professional editor. Review the email for grammar, spelling, punctuation, and clarity issues. Return the corrected email text only. Do not add any explanations.";
                case ActionType.Revise:
                    return "You are a professional writing assistant. Improve the email clarity, flow, and impact. Return only the revised email text without any explanations.";
                case ActionType.Draft:
                    return "You are a professional email writer. Write a clear, professional email based on the instructions. If replying to an email thread, write only your reply - do not include the previous messages. Return only the email text you are composing.";
                case ActionType.Shorten:
                    return "You are a professional editor. Condense this email to be more concise while keeping essential information. Return only the shortened email text.";
                case ActionType.Lengthen:
                    return "You are a professional writer. Expand this email with more detail while maintaining professionalism. Return only the expanded email text.";
                case ActionType.Formal:
                    return "You are a professional editor. Rewrite this email in a more formal tone suitable for business. Return only the rewritten email text.";
                case ActionType.Friendly:
                    return "You are a professional editor. Rewrite this email in a warmer, friendlier tone while remaining professional. Return only the rewritten email text.";
                case ActionType.Custom:
                default:
                    return "You are a professional email writing assistant. Help the user with their email based on their instructions. Return only the result.";
            }
        }

        public static string BuildUserMessage(ActionType action, string emailContent, string customPrompt)
        {
            if (action == ActionType.Draft)
            {
                if (!string.IsNullOrWhiteSpace(emailContent))
                {
                    return "Write a reply email based on these instructions:\n\n" + customPrompt +
                           "\n\n--- Email thread for context (do NOT include this in your response, just use it for context) ---\n\n" + emailContent;
                }
                return "Write an email based on these instructions:\n\n" + customPrompt;
            }
            if (action == ActionType.Custom)
            {
                return "Email content:\n\n" + emailContent + "\n\nInstructions: " + customPrompt;
            }
            return "Email to " + action.ToString().ToLowerInvariant() + ":\n\n" + emailContent;
        }

        public void Dispose()
        {
            if (_disposed)
            {
                return;
            }
            _disposed = true;
            if (_ownsHttp)
            {
                _http.Dispose();
            }
        }
    }
}
