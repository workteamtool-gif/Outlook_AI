using System;
using System.IO;
using Xunit;

namespace OutlookAI.Tests.Services.Export
{
    public class PdfRendererSourceTests
    {
        [Fact]
        public void EnsureInitialized_UsesPdfSpecificWebView2DataFolder()
        {
            var source = File.ReadAllText(FindSourceFile("OutlookAI", "Services", "Export", "PdfRenderer.cs"));

            Assert.Contains("var pdfDataFolder = WebView2Bootstrap.PdfWebView2DataFolder", source);
            Assert.Contains("Directory.CreateDirectory(pdfDataFolder)", source);
            Assert.Contains("CoreWebView2Environment.CreateAsync(null, pdfDataFolder, null)", source);
            Assert.DoesNotContain("CoreWebView2Environment.CreateAsync(null, WebView2Bootstrap.WebView2DataFolder, null)", source);
            Assert.DoesNotContain("Directory.CreateDirectory(WebView2Bootstrap.WebView2DataFolder)", source);
        }

        [Fact]
        public void EnsureInitialized_LogsWebView2InitializationStages()
        {
            var source = File.ReadAllText(FindSourceFile("OutlookAI", "Services", "Export", "PdfRenderer.cs"));

            Assert.Contains("Initializing WebView2 dataFolder=", source);
            Assert.Contains(">> CoreWebView2Environment.CreateAsync", source);
            Assert.Contains("<< CoreWebView2Environment.CreateAsync", source);
            Assert.Contains(">> _webView.EnsureCoreWebView2Async", source);
            Assert.Contains("<< _webView.EnsureCoreWebView2Async", source);
        }

        [Fact]
        public void RenderAsync_LogsElapsedTime()
        {
            var source = File.ReadAllText(FindSourceFile("OutlookAI", "Services", "Export", "PdfRenderer.cs"));

            Assert.Contains("elapsedMs=", source);
        }

        [Fact]
        public void LiveSurface_ExportPdfAsync_AwaitsRenderInsteadOfBlocking()
        {
            var source = File.ReadAllText(FindSourceFile("OutlookAI", "Services", "Tools", "LiveOutlookSurface.cs"));

            Assert.Contains("ExportPdfAsync(ExportPdfArgs args", source);
            Assert.Contains("await pdfRenderer.RenderAsync(html, tempPath, ct).ConfigureAwait(false);", source);
            Assert.DoesNotContain("pdfRenderer.RenderAsync(html, tempPath, ct).GetAwaiter().GetResult()", source);
        }

        [Fact]
        public void LiveSurface_ListRecent_UsesSingleTableRead_NoAdvancedSearch()
        {
            var source = File.ReadAllText(FindSourceFile("OutlookAI", "Services", "Tools", "LiveOutlookSurface.cs"));
            var start = source.IndexOf("private List<MessageSummary> ListRecentInCurrentFolderOnUi", StringComparison.Ordinal);
            Assert.True(start >= 0, "ListRecentInCurrentFolderOnUi should exist.");
            var end = source.IndexOf("public MessageDetail ReadMessage", start, StringComparison.Ordinal);
            var method = source.Substring(start, end - start);

            Assert.Contains("folder.GetTable(", method);
            Assert.Contains("table.Sort(\"ReceivedTime\", Outlook.OlSortOrder.olDescending)", method);
            Assert.DoesNotContain("_runner.RunAsync", method);
            Assert.DoesNotContain("AdvancedSearch", method);
            Assert.DoesNotContain("ResolveSearchFolders", method);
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
    }
}
