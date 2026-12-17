using System;
using System.Net;
using System.Text;
using System.Text.RegularExpressions;

namespace OutlookAI.Services.Tools
{
    /// <summary>
    /// Converts plaintext email content into Outlook-friendly HTML with explicit
    /// per-paragraph <c>dir</c> and <c>text-align</c> attributes so Hebrew/Arabic
    /// text renders RTL/right-aligned and English/Latin text renders LTR/left-aligned.
    /// </summary>
    internal static class BidirectionalHtml
    {
        private const string FontStyle = "font-family:Calibri,Arial,sans-serif;font-size:11pt;";

        public static bool IsRtlChar(char c)
        {
            // Hebrew (0590-05FF), Arabic (0600-06FF), Syriac/Thaana (0700-07BF),
            // Arabic Extended (08A0-08FF), Hebrew/Arabic presentation forms (FB1D-FDFF, FE70-FEFF).
            return (c >= '\u0590' && c <= '\u05FF')
                || (c >= '\u0600' && c <= '\u06FF')
                || (c >= '\u0700' && c <= '\u07BF')
                || (c >= '\u08A0' && c <= '\u08FF')
                || (c >= '\uFB1D' && c <= '\uFDFF')
                || (c >= '\uFE70' && c <= '\uFEFF');
        }

        /// <summary>
        /// Determines whether <paramref name="text"/> is predominantly RTL
        /// (comparing RTL vs LTR letters, breaking ties by the first strong letter).
        /// </summary>
        public static bool IsRtlText(string text)
        {
            if (string.IsNullOrEmpty(text)) return false;

            int rtlCount = 0;
            int ltrCount = 0;
            bool? firstStrongRtl = null;

            foreach (char c in text)
            {
                if (IsRtlChar(c))
                {
                    rtlCount++;
                    if (!firstStrongRtl.HasValue) firstStrongRtl = true;
                }
                else if (char.IsLetter(c))
                {
                    ltrCount++;
                    if (!firstStrongRtl.HasValue) firstStrongRtl = false;
                }
            }

            if (rtlCount > ltrCount) return true;
            if (ltrCount > rtlCount) return false;
            return firstStrongRtl ?? false;
        }

        public static string BuildDirectionalFragment(string plaintext)
        {
            var normalized = (plaintext ?? "").Replace("\r\n", "\n").Replace("\r", "\n");
            var lines = normalized.Split('\n');
            var overallDir = IsRtlText(normalized) ? "rtl" : "ltr";
            var overallAlign = overallDir == "rtl" ? "right" : "left";

            var sb = new StringBuilder();
            sb.Append("<div dir=\"").Append(overallDir).Append("\" style=\"")
              .Append(FontStyle)
              .Append("direction:").Append(overallDir).Append(";text-align:").Append(overallAlign).Append(";\">");

            foreach (var line in lines)
            {
                if (string.IsNullOrWhiteSpace(line))
                {
                    sb.Append("<p style=\"margin:0 0 8pt 0;\">&nbsp;</p>");
                }
                else
                {
                    var dir = IsRtlText(line) ? "rtl" : "ltr";
                    var align = dir == "rtl" ? "right" : "left";
                    sb.Append("<p dir=\"").Append(dir).Append("\" style=\"direction:")
                      .Append(dir).Append(";text-align:").Append(align)
                      .Append(";margin:0 0 8pt 0;\">")
                      .Append(WebUtility.HtmlEncode(line))
                      .Append("</p>");
                }
            }

            sb.Append("</div>");
            return sb.ToString();
        }

        public static string BuildHtmlDocument(string plaintext)
        {
            var normalized = (plaintext ?? "").Replace("\r\n", "\n").Replace("\r", "\n");
            var dir = IsRtlText(normalized) ? "rtl" : "ltr";
            var align = dir == "rtl" ? "right" : "left";

            return "<html><body dir=\"" + dir + "\" style=\"" + FontStyle
                + "direction:" + dir + ";text-align:" + align + ";\">"
                + BuildDirectionalFragment(normalized)
                + "</body></html>";
        }

        public static string PrependToHtmlBody(string existingHtml, string plaintext)
        {
            var fragment = BuildDirectionalFragment(plaintext) + "<br>";
            if (string.IsNullOrEmpty(existingHtml))
            {
                return BuildHtmlDocument(plaintext);
            }

            var bodyMatch = Regex.Match(existingHtml, "<body[^>]*>", RegexOptions.IgnoreCase);
            if (bodyMatch.Success)
            {
                int insertAt = bodyMatch.Index + bodyMatch.Length;
                return existingHtml.Insert(insertAt, fragment);
            }
            return fragment + existingHtml;
        }
    }
}
