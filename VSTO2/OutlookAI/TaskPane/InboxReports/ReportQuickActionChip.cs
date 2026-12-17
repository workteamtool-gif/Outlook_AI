using System.Collections.Generic;

namespace OutlookAI.TaskPane.InboxReports
{
    /// <summary>
    /// One quick-action chip in the Inbox Reports pane. Clicking the chip
    /// prefills the chat input with TemplateText. The user can edit
    /// any [placeholders] before sending; the system prompt instructs
    /// the model to ask for clarification if a placeholder is still
    /// present at tool-call time.
    /// </summary>
    public sealed class ReportQuickActionChip
    {
        public string Label { get; set; }
        public string TemplateText { get; set; }

        public static IReadOnlyList<ReportQuickActionChip> Defaults()
        {
            return new[]
            {
                new ReportQuickActionChip {
                    Label = "\uD83D\uDCC5 סיכום שבועי",
                    TemplateText = "סכם את מה שהגיע לתיבת הדואר הנכנס ב-7 הימים האחרונים. קבץ לפי שולח או נושא. הדגש פריטים דחופים ומיילים שממוענים אליי ישירות.",
                },
                new ReportQuickActionChip {
                    Label = "\uD83D\uDCAC סיכום שיחה",
                    TemplateText = "סכם את שיחות הדוא\"ל האחרונות שלי עם [שם או כתובת מייל]. הצג רצף כרונולוגי והחלטות/נושאים מרכזיים.",
                },
                new ReportQuickActionChip {
                    Label = "\u2713 משימות לביצוע",
                    TemplateText = "מצא משימות שעליי לבצע מתוך מיילים ב-7 הימים האחרונים. קרא את ההודעות הרלוונטיות, חלץ משימות/דדליינים/בקשות, וקבץ לפי מי ממתין למה.",
                },
                new ReportQuickActionChip {
                    Label = "\uD83D\uDCC1 סטטוס פרויקט",
                    TemplateText = "סכם את הסטטוס של [נושא/שם פרויקט]. מצא מיילים רלוונטיים, קרא את העדכניים ביותר, והצג: עדכון אחרון, שאלות פתוחות, משימות ומשתתפים מרכזיים.",
                },
                new ReportQuickActionChip {
                    Label = "\uD83D\uDCCA סטטיסטיקת מיילים",
                    TemplateText = "תן לי סטטיסטיקת מיילים ל-30 הימים האחרונים: 10 השולחים המובילים, ימים עמוסים ביותר ופילוח לפי תיקיות. השתמש ב-outlook_aggregate_messages.",
                },
                new ReportQuickActionChip {
                    Label = "\uD83C\uDFD6\uFE0F בזמן שנעדרתי",
                    TemplateText = "נעדרתי מ-[תאריך התחלה] עד [תאריך סיום]. הצג לי מה חשוב בטווח הזמן הזה: פריטים דחופים, בקשות ישירות ותשובות נדרשות. הפחת עדיפות של ניוזלטרים ומיילים אוטומטיים.",
                },
            };
        }
    }
}
