using System.Collections.Generic;

namespace OutlookAI.TaskPane.InboxCopilot
{
    /// <summary>
    /// A pre-canned prompt rendered as a clickable chip above the Inbox
    /// Copilot composer. Clicking a chip pre-fills the textarea and
    /// auto-sends (per Phase 3a spec). The set is computed server-side
    /// based on how many messages the user has selected in the active
    /// Explorer.
    /// </summary>
    public sealed class QuickActionChip
    {
        public string Label { get; set; }    // shown on the button
        public string Prompt { get; set; }   // pre-filled into the textarea

        /// <summary>
        /// Build the default chip set for a given selection count.
        /// Three static chips plus 0 or 2 dynamic chips:
        ///   0 selected -> static only
        ///   1 selected -> static + "Summarize this thread" + "Draft a reply"
        ///   2+ selected -> static + "Summarize all selected" + "Triage selected"
        /// </summary>
        public static IReadOnlyList<QuickActionChip> ComputeChipsForSelectionCount(int selectionCount)
        {
            var list = new List<QuickActionChip>
            {
                new QuickActionChip
                {
                    Label = "מה דורש תשומת לב?",
                    Prompt = "בדוק את תיבת הדואר הנכנס וספר לי מה דורש תשומת לב. תעדף לפי עדכניות, חשיבות ושולח. היה תמציתי.",
                },
                new QuickActionChip
                {
                    Label = "סכם שלא נקראו",
                    Prompt = "סכם את כל ההודעות שלא נקראו. קבץ לפי שולח או נושא. היה תמציתי.",
                },
                new QuickActionChip
                {
                    Label = "מיילים מהיום",
                    Prompt = "הצג לי את כל מה שקיבלתי היום, מקובץ לפי שולח. הדגש כל דבר שנראה דחוף.",
                },
            };

            if (selectionCount == 1)
            {
                list.Add(new QuickActionChip
                {
                    Label = "סכם שרשור זה",
                    Prompt = "סכם את ההודעה הנבחרת ואת שאר שרשור השיחה שלה.",
                });
                list.Add(new QuickActionChip
                {
                    Label = "נסח תשובה",
                    Prompt = "נסח טיוטת תשובה להודעה הנבחרת. התאם את הטון לשולח.",
                });
            }
            else if (selectionCount >= 2)
            {
                list.Add(new QuickActionChip
                {
                    Label = "סכם נבחרים",
                    Prompt = "סכם את כל ההודעות הנבחרות.",
                });
                list.Add(new QuickActionChip
                {
                    Label = "מיין נבחרים",
                    Prompt = "מיין את ההודעות הנבחרות — אילו דורשות פעולה, אילו ניתן להעביר לארכיון, ואילו ניתן לסמן כנקראו?",
                });
            }

            return list;
        }
    }
}
