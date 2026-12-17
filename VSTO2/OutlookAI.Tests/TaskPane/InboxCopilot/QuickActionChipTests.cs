using OutlookAI.TaskPane.InboxCopilot;
using Xunit;

namespace OutlookAI.Tests.TaskPane.InboxCopilot
{
    public class QuickActionChipTests
    {
        [Fact]
        public void NoSelection_ReturnsThreeStaticChips()
        {
            var chips = QuickActionChip.ComputeChipsForSelectionCount(0);
            Assert.Equal(3, chips.Count);
            Assert.Contains(chips, c => c.Label == "מה דורש תשומת לב?");
            Assert.Contains(chips, c => c.Label == "סכם שלא נקראו");
            Assert.Contains(chips, c => c.Label == "מיילים מהיום");
        }

        [Fact]
        public void SingleSelection_AddsSingleSelectionChips()
        {
            var chips = QuickActionChip.ComputeChipsForSelectionCount(1);
            Assert.Equal(5, chips.Count);
            Assert.Contains(chips, c => c.Label == "סכם שרשור זה");
            Assert.Contains(chips, c => c.Label == "נסח תשובה");
            // Static three still present:
            Assert.Contains(chips, c => c.Label == "מיילים מהיום");
        }

        [Fact]
        public void MultiSelection_AddsMultiSelectionChips()
        {
            var chips = QuickActionChip.ComputeChipsForSelectionCount(3);
            Assert.Equal(5, chips.Count);
            Assert.Contains(chips, c => c.Label == "סכם נבחרים");
            Assert.Contains(chips, c => c.Label == "מיין נבחרים");
            Assert.Contains(chips, c => c.Label == "מה דורש תשומת לב?");
            Assert.DoesNotContain(chips, c => c.Label == "סכם שרשור זה");
            Assert.DoesNotContain(chips, c => c.Label == "נסח תשובה");
        }

        [Fact]
        public void Prompts_AreNotEmpty()
        {
            foreach (var n in new[] { 0, 1, 5 })
            {
                var chips = QuickActionChip.ComputeChipsForSelectionCount(n);
                Assert.All(chips, c => Assert.False(string.IsNullOrWhiteSpace(c.Prompt)));
                Assert.All(chips, c => Assert.False(string.IsNullOrWhiteSpace(c.Label)));
            }
        }
    }
}
