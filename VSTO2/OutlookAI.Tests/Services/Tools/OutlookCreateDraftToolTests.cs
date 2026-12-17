using System;
using System.Threading;
using System.Threading.Tasks;
using OutlookAI.Services.Tools;
using Xunit;

namespace OutlookAI.Tests.Services.Tools
{
    public class OutlookCreateDraftToolTests
    {
        [Fact]
        public async Task Execute_PassesArgsAndProjectsDraftId()
        {
            CreateDraftArgs observed = null;
            var surface = new Surface
            {
                OnCreate = a =>
                {
                    observed = a;
                    return new CreatedDraft { DraftId = "d1", Location = "Drafts" };
                }
            };
            var tool = new OutlookCreateDraftTool();
            var json = await tool.ExecuteAsync(
                "{\"subject\":\"Hi\",\"body_plaintext\":\"body\",\"to\":[\"a@b.com\"],\"in_reply_to_message_id\":\"m1\"}",
                surface, CancellationToken.None);
            Assert.Contains("\"draft_id\":\"d1\"", json);
            Assert.Contains("\"location\":\"Drafts\"", json);
            Assert.Equal("Hi", observed.Subject);
            Assert.Equal("body", observed.BodyPlaintext);
            Assert.Equal("a@b.com", observed.To[0]);
            Assert.Equal("m1", observed.InReplyToMessageId);
        }

        [Fact]
        public async Task Execute_ReturnsErrorWhenRequiredFieldsMissing()
        {
            var surface = new Surface { OnCreate = _ => new CreatedDraft() };
            var tool = new OutlookCreateDraftTool();
            var json = await tool.ExecuteAsync(
                "{\"subject\":\"\"}", surface, CancellationToken.None);
            Assert.Contains("\"code\":\"invalid_arguments\"", json);
        }

        [Fact]
        public async Task Execute_AllowsOmittedSubjectWhenReplying_AndPassesReplyAll()
        {
            CreateDraftArgs observed = null;
            var surface = new Surface
            {
                OnCreate = a =>
                {
                    observed = a;
                    return new CreatedDraft { DraftId = "d2", Location = "Drafts" };
                }
            };
            var tool = new OutlookCreateDraftTool();
            var json = await tool.ExecuteAsync(
                "{\"body_plaintext\":\"Thanks!\",\"in_reply_to_message_id\":\"m1\",\"reply_all\":true}",
                surface, CancellationToken.None);

            Assert.Contains("\"draft_id\":\"d2\"", json);
            Assert.Null(observed.Subject);
            Assert.Equal("Thanks!", observed.BodyPlaintext);
            Assert.Equal("m1", observed.InReplyToMessageId);
            Assert.True(observed.ReplyAll);
        }

        [Fact]
        public async Task Execute_SupportsForwardMessageIdWithoutSubjectOrBody()
        {
            CreateDraftArgs observed = null;
            var surface = new Surface
            {
                OnCreate = a =>
                {
                    observed = a;
                    return new CreatedDraft { DraftId = "d3", Location = "Drafts" };
                }
            };
            var tool = new OutlookCreateDraftTool();
            var json = await tool.ExecuteAsync(
                "{\"forward_message_id\":\"m9\",\"to\":[\"bob@example.com\"]}",
                surface, CancellationToken.None);

            Assert.Contains("\"draft_id\":\"d3\"", json);
            Assert.Equal("m9", observed.ForwardMessageId);
            Assert.Equal("bob@example.com", observed.To[0]);
            Assert.Equal("", observed.BodyPlaintext);
        }

        [Fact]
        public async Task Execute_RejectsBothReplyAndForwardIds()
        {
            var surface = new Surface { OnCreate = _ => new CreatedDraft() };
            var tool = new OutlookCreateDraftTool();
            var json = await tool.ExecuteAsync(
                "{\"body_plaintext\":\"hi\",\"in_reply_to_message_id\":\"m1\",\"forward_message_id\":\"m2\"}",
                surface, CancellationToken.None);

            Assert.Contains("\"code\":\"invalid_arguments\"", json);
        }

        [Fact]
        public void PrependReplyToHtmlBody_PreservesQuotedThreadAndEncodesLines()
        {
            var existing = "<html><body lang=\"EN-US\"><div class=\"WordSection1\"><p>Original quoted</p></div></body></html>";
            var result = LiveOutlookSurface.PrependReplyToHtmlBody(existing, "Hi <Alice>,\nLine 2");

            Assert.Contains("<body lang=\"EN-US\"><div dir=\"ltr\"", result);
            Assert.Contains(">Hi &lt;Alice&gt;,</p>", result);
            Assert.Contains(">Line 2</p>", result);
            Assert.Contains("<div class=\"WordSection1\"><p>Original quoted</p></div>", result);
        }

        [Fact]
        public void BuildHtmlDocument_SetsRtlForHebrew_AndLtrForEnglish()
        {
            var hebrew = BidirectionalHtml.BuildHtmlDocument("שלום דני,\nבדוק את OutlookAI בבקשה.");
            Assert.Contains("<body dir=\"rtl\"", hebrew);
            Assert.Contains("direction:rtl;text-align:right;", hebrew);
            Assert.Contains("<p dir=\"rtl\" style=\"direction:rtl;text-align:right;", hebrew);

            var english = BidirectionalHtml.BuildHtmlDocument("Hello Danny,\nPlease review this.");
            Assert.Contains("<body dir=\"ltr\"", english);
            Assert.Contains("direction:ltr;text-align:left;", english);
            Assert.Contains("<p dir=\"ltr\" style=\"direction:ltr;text-align:left;", english);
        }

        [Fact]
        public void BuildDirectionalFragment_SupportsMixedHebrewAndEnglishParagraphs()
        {
            var mixed = BidirectionalHtml.BuildDirectionalFragment("שלום עולם\nHello world");
            Assert.Contains("<p dir=\"rtl\" style=\"direction:rtl;text-align:right;margin:0 0 8pt 0;\">שלום עולם</p>", mixed);
            Assert.Contains("<p dir=\"ltr\" style=\"direction:ltr;text-align:left;margin:0 0 8pt 0;\">Hello world</p>", mixed);
        }

        private sealed class Surface : MinimalSurface
        {
            public Func<CreateDraftArgs, CreatedDraft> OnCreate { get; set; }
            public override CreatedDraft CreateDraft(CreateDraftArgs args) => OnCreate(args);
        }
    }
}
