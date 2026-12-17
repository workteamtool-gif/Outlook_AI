using System;

namespace OutlookAI.Services.Models
{
    /// <summary>
    /// Spelling of reasoning efforts. Providers use lowercase wire values
    /// ("xhigh"); dropdowns and config.xml use the display spelling ("XHigh").
    /// <see cref="Auto"/> is the app's own option meaning "omit the reasoning
    /// field": the model then uses its default (medium on current models).
    /// There is no per-model catalog: <see cref="All"/> is the generic list
    /// offered for every model, and an effort a provider does not accept is
    /// its own error to report.
    /// </summary>
    public static class ReasoningEffortNames
    {
        public const string Auto = "Auto";

        /// <summary>
        /// What <see cref="Auto"/> was called before v2.2.1. It read like "no
        /// reasoning" but always meant "omit the field". It is accepted as a
        /// synonym, and config.xml still stores Auto under this name
        /// (<see cref="ToConfigValue"/>).
        /// </summary>
        public const string LegacyNone = "None";

        /// <summary>Every effort the dropdowns offer, Auto first.</summary>
        public static readonly string[] All =
        {
            Auto, "Minimal", "Low", "Medium", "High", "XHigh", "Max"
        };

        public static string ToDisplay(string wire)
        {
            if (string.IsNullOrEmpty(wire)) return wire;
            switch (wire)
            {
                case "none": return "None";
                case "minimal": return "Minimal";
                case "low": return "Low";
                case "medium": return "Medium";
                case "high": return "High";
                case "xhigh": return "XHigh";
                case "max": return "Max";
                default: return char.ToUpperInvariant(wire[0]) + wire.Substring(1);
            }
        }

        /// <summary>True for "omit the reasoning field": blank, Auto or the legacy None.</summary>
        public static bool IsAuto(string effort)
        {
            if (string.IsNullOrWhiteSpace(effort)) return true;
            var trimmed = effort.Trim();
            return string.Equals(trimmed, Auto, StringComparison.OrdinalIgnoreCase)
                || string.Equals(trimmed, LegacyNone, StringComparison.OrdinalIgnoreCase);
        }

        /// <summary>
        /// The spelling config.xml stores. Auto is saved as "None", which every
        /// OutlookAI version reads as "omit the field"; v2.2.0 and older would
        /// ignore "Auto", e.g. in a roaming profile on a server not yet updated.
        /// </summary>
        public static string ToConfigValue(string effort)
        {
            return IsAuto(effort) ? LegacyNone : effort;
        }

        /// <summary>
        /// Canonical display spelling when <paramref name="effort"/> is Auto
        /// (or its legacy name None) or one of <see cref="All"/> (wire values
        /// like "xhigh" included); otherwise null.
        /// </summary>
        public static string NormalizeEffort(string effort)
        {
            if (string.IsNullOrWhiteSpace(effort)) return null;
            if (IsAuto(effort)) return Auto;
            var trimmed = effort.Trim();
            foreach (var display in All)
            {
                if (string.Equals(display, trimmed, StringComparison.OrdinalIgnoreCase))
                {
                    return display;
                }
            }
            var fromWire = ToDisplay(trimmed.ToLowerInvariant());
            foreach (var display in All)
            {
                if (string.Equals(display, fromWire, StringComparison.OrdinalIgnoreCase))
                {
                    return display;
                }
            }
            return null;
        }

        /// <summary>
        /// Wire value for <paramref name="effort"/>, or null for Auto or an
        /// unrecognized value (omit the field, so the provider's default applies).
        /// </summary>
        public static string ToWireValue(string effort)
        {
            var normalized = NormalizeEffort(effort);
            if (normalized == null || IsAuto(normalized)) return null;
            return normalized.ToLowerInvariant();
        }
    }
}
