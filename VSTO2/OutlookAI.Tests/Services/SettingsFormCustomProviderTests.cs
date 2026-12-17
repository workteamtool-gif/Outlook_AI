using System;
using System.Collections.Generic;
using System.Linq;
using System.Reflection;
using System.Windows.Forms;
using OutlookAI.Tests.Helpers;
using Xunit;

namespace OutlookAI.Tests.Services
{
    [Collection("Config")]
    public class SettingsFormCustomProviderTests : IDisposable
    {
        private readonly ConfigStateScope _scope = new ConfigStateScope();

        public SettingsFormCustomProviderTests()
        {
            // Save validates the custom provider; give every test a valid one.
            Config.CustomBaseUrl = "https://custom.example.com/v1";
            Config.CustomModel = "test-model";
        }

        public void Dispose()
        {
            _scope.Dispose();
        }

        private static T Field<T>(object owner, string name)
        {
            return (T)owner.GetType().GetField(name, BindingFlags.NonPublic | BindingFlags.Instance).GetValue(owner);
        }

        // What an admin's pick records (the effort dropdown's
        // SelectionChangeCommitted, which setting SelectedItem doesn't raise).
        private static void Pick(SettingsForm form, string combo, string value)
        {
            Field<ComboBox>(form, combo).SelectedItem = value;
            typeof(SettingsForm).GetField("_intendedEffort", BindingFlags.NonPublic | BindingFlags.Instance).SetValue(form, value);
        }

        private static List<string[]> Saves(Action<SettingsForm> steps)
        {
            var saves = new List<string[]>();
            var save = SettingsForm.SaveSettings;
            SettingsForm.SaveSettings = (changed, toolsBefore) => { saves.Add(changed); return null; };
            try
            {
                Sta.Run(() =>
                {
                    using (var form = new SettingsForm())
                    {
                        typeof(SettingsForm).GetField("_authenticated", BindingFlags.NonPublic | BindingFlags.Instance).SetValue(form, true);
                        steps(form);
                    }
                });
            }
            finally
            {
                SettingsForm.SaveSettings = save;
            }
            return saves;
        }

        private static void Save(SettingsForm form)
        {
            typeof(SettingsForm).GetMethod("BtnSaveAiSettings_Click", BindingFlags.NonPublic | BindingFlags.Instance)
                .Invoke(form, new object[] { null, EventArgs.Empty });
        }

        private static void Reload(SettingsForm form)
        {
            typeof(SettingsForm).GetMethod("ShowReloadedSettings", BindingFlags.NonPublic | BindingFlags.Instance).Invoke(form, null);
        }

        private static object Shown(SettingsForm form, string combo)
        {
            return Field<ComboBox>(form, combo).SelectedItem;
        }

        private static CheckedListBox Tools(SettingsForm form)
        {
            return Field<CheckedListBox>(form, "_clbWriteTools");
        }

        private static void SetCustomModel(SettingsForm form, string value)
        {
            Field<ComboBox>(form, "_cmbCustomModel").Text = value;
        }

        [Fact]
        public void SaveAiSettings_SavesOnlyWhatWasChangedInTheDialog()
        {
            // Another admin may have saved other settings for every user since
            // this dialog opened; saving them all again would undo that.
            Config.ResetDefaults();
            Config.CustomBaseUrl = "https://custom.example.com/v1";
            Config.CustomModel = "test-model";
            Config.ReasoningEffort = "High";

            var saves = Saves(form =>
            {
                // Re-picking what's saved, or unchecking and rechecking a tool, isn't a change.
                Pick(form, "_cmbReasoningEffort", "High");
                Tools(form).SetItemChecked(1, false);
                Tools(form).SetItemChecked(1, true);
                Save(form);
                Pick(form, "_cmbReasoningEffort", "Low");
                Save(form);
                Tools(form).SetItemChecked(0, false);
                Save(form);
            });

            Assert.Empty(saves[0]);
            Assert.Equal(new[] { "ReasoningEffort" }, saves[1]);
            Assert.Equal(new[] { "EnabledWriteTools", "WriteToolsEnabled" }, saves[2]);
        }

        [Fact]
        public void SaveAiSettings_SavesCustomProviderEditsOnly()
        {
            Config.ResetDefaults();
            Config.CustomBaseUrl = "https://custom.example.com/v1";
            Config.CustomModel = "test-model";

            var saves = Saves(form =>
            {
                Save(form);
                Field<TextBox>(form, "_txtCustomBaseUrl").Text = "http://localhost:11434/v1";
                Field<TextBox>(form, "_txtCustomApiKey").Text = "sk-local";
                SetCustomModel(form, "llama3.1");
                Save(form);
            });

            Assert.Empty(saves[0]);
            Assert.Equal(new[] { "CustomBaseUrl", "CustomApiKey", "CustomModel" }, saves[1]);
            Assert.Equal("http://localhost:11434/v1", Config.CustomBaseUrl);
            Assert.Equal("sk-local", Config.CustomApiKey);
            Assert.Equal("llama3.1", Config.CustomModel);
        }

        [Fact]
        public void WriteToolsSwitchedOff_ShowNoneChecked_AndAnUnrelatedSaveLeavesThemOff()
        {
            Config.ResetDefaults();
            Config.CustomBaseUrl = "https://custom.example.com/v1";
            Config.CustomModel = "test-model";
            Config.ReasoningEffort = "High";
            Config.WriteToolsEnabled = false;

            var saves = Saves(form =>
            {
                Assert.Empty(Tools(form).CheckedItems);
                Pick(form, "_cmbReasoningEffort", "Low");
                Save(form);
            });

            Assert.Equal(new[] { "ReasoningEffort" }, saves[0]);
            Assert.False(Config.WriteToolsEnabled);
        }

        [Fact]
        public void AfterAReload_UntouchedControlsFollowIt_AndTheAdminsEditsStay()
        {
            Config.ResetDefaults();
            Config.CustomBaseUrl = "https://custom.example.com/v1";
            Config.CustomModel = "test-model";
            Config.ReasoningEffort = "High";

            var saves = Saves(form =>
            {
                Pick(form, "_cmbReasoningEffort", "Low");

                Config.WriteToolsEnabled = false;   // reloaded: another admin's change
                Config.EnabledWriteTools = new HashSet<string>();
                Reload(form);

                Assert.Empty(Tools(form).CheckedItems);
                Assert.Equal("Low", Shown(form, "_cmbReasoningEffort"));
                Save(form);
            });

            Assert.Equal(new[] { "ReasoningEffort" }, saves[0]);
        }

        [Fact]
        public void AfterAReload_TheAdminsCustomModelAndToolEditsStay()
        {
            Config.ResetDefaults();
            Config.CustomBaseUrl = "https://custom.example.com/v1";
            Config.CustomModel = "test-model";

            var saves = Saves(form =>
            {
                SetCustomModel(form, "my-model");
                Tools(form).SetItemChecked(0, false);

                Config.CustomModel = "other-model";   // reloaded: another admin's change
                Reload(form);

                Assert.Equal("my-model", Field<ComboBox>(form, "_cmbCustomModel").Text);
                Assert.False(Tools(form).GetItemChecked(0));
                Save(form);
            });

            Assert.Equal(new[] { "CustomModel", "EnabledWriteTools", "WriteToolsEnabled" }, saves[0]);
            Assert.Equal("my-model", Config.CustomModel);
        }

        [Theory]
        [InlineData("custommodel")]
        [InlineData("effort")]
        [InlineData("tools")]
        public void AnEditTheAdminUndid_FollowsAReload_SoAnUnrelatedSaveKeepsAnotherAdminsChange(string setting)
        {
            Config.ResetDefaults();
            Config.CustomBaseUrl = "https://custom.example.com/v1";
            Config.CustomModel = "test-model";
            Config.ReasoningEffort = "High";

            var saves = Saves(form =>
            {
                var tools = Tools(form);
                switch (setting)
                {
                    case "custommodel":
                        SetCustomModel(form, "other-model");
                        SetCustomModel(form, "test-model");
                        Config.CustomModel = "other-model";
                        break;
                    case "effort":
                        Pick(form, "_cmbReasoningEffort", "Low");
                        Pick(form, "_cmbReasoningEffort", "High");
                        Config.ReasoningEffort = "Max";
                        break;
                    default:
                        tools.SetItemChecked(0, false);
                        tools.SetItemChecked(0, true);
                        Config.WriteToolsEnabled = false;
                        Config.EnabledWriteTools = new HashSet<string>();
                        break;
                }
                Reload(form);

                Assert.Equal(Config.CustomModel, Field<ComboBox>(form, "_cmbCustomModel").Text);
                Assert.Equal(Config.ReasoningEffort, Shown(form, "_cmbReasoningEffort"));
                Assert.Equal(Config.WriteToolsEnabled ? tools.Items.Count : 0, tools.CheckedItems.Count);
                if (setting == "tools") Pick(form, "_cmbReasoningEffort", "Low");
                else tools.SetItemChecked(0, false);
                Save(form);
            });

            Assert.Equal(setting == "tools" ? new[] { "ReasoningEffort" } : new[] { "EnabledWriteTools", "WriteToolsEnabled" }, saves[0]);
        }

        [Theory]
        [InlineData("custommodel")]
        [InlineData("effort")]
        [InlineData("tools")]
        public void AfterAReload_AnEditCountsAgainstWhatWasReloaded(string setting)
        {
            Config.ResetDefaults();
            Config.CustomBaseUrl = "https://custom.example.com/v1";
            Config.CustomModel = "test-model";
            Config.ReasoningEffort = "High";

            var saves = Saves(form =>
            {
                var tools = Tools(form);
                switch (setting)
                {
                    case "custommodel":
                        SetCustomModel(form, "other-model");
                        Config.CustomModel = "other-model";
                        Reload(form);
                        SetCustomModel(form, "test-model");
                        break;
                    case "effort":
                        Pick(form, "_cmbReasoningEffort", "Low");
                        Config.ReasoningEffort = "Low";
                        Reload(form);
                        Pick(form, "_cmbReasoningEffort", "High");
                        break;
                    default:
                        tools.SetItemChecked(0, false);
                        var others = new HashSet<string>(Config.EnabledWriteTools);
                        others.Remove(tools.Items[0].ToString());
                        Config.EnabledWriteTools = others;
                        Reload(form);
                        tools.SetItemChecked(0, true);
                        break;
                }
                Save(form);
            });

            Assert.Equal(
                setting == "custommodel" ? new[] { "CustomModel" }
                    : setting == "effort" ? new[] { "ReasoningEffort" }
                    : new[] { "EnabledWriteTools", "WriteToolsEnabled" },
                saves[0]);
            Assert.Equal("test-model", Config.CustomModel);
            Assert.Equal("High", Config.ReasoningEffort);
            Assert.Equal(Config.AllWriteTools.Length, Config.EnabledWriteTools.Count);
        }

        [Fact]
        public void AfterASave_ChangingASettingBack_IsAChange()
        {
            Config.ResetDefaults();
            Config.CustomBaseUrl = "https://custom.example.com/v1";
            Config.CustomModel = "test-model";
            Config.ReasoningEffort = "High";

            var saves = Saves(form =>
            {
                SetCustomModel(form, "other-model");
                Save(form);
                SetCustomModel(form, "test-model");
                Save(form);
                Pick(form, "_cmbReasoningEffort", "Low");
                Save(form);
                Pick(form, "_cmbReasoningEffort", "High");
                Save(form);
                Tools(form).SetItemChecked(0, false);
                Save(form);
                Tools(form).SetItemChecked(0, true);
                Save(form);
                Save(form);
            });

            Assert.Equal(new[] { "CustomModel" }, saves[0]);
            Assert.Equal(new[] { "CustomModel" }, saves[1]);
            Assert.Equal(new[] { "ReasoningEffort" }, saves[2]);
            Assert.Equal(new[] { "ReasoningEffort" }, saves[3]);
            Assert.Equal(new[] { "EnabledWriteTools", "WriteToolsEnabled" }, saves[4]);
            Assert.Equal(new[] { "EnabledWriteTools", "WriteToolsEnabled" }, saves[5]);
            Assert.Empty(saves[6]);
            Assert.Equal("test-model", Config.CustomModel);
            Assert.Equal("High", Config.ReasoningEffort);
        }

        [Theory]
        [InlineData("BtnSaveAiSettings_Click")]
        [InlineData("BtnSavePassword_Click")]
        public void AFailedSave_PutsThisSessionsSettingsBack(string handler)
        {
            Config.ResetDefaults();
            Config.CustomBaseUrl = "https://custom.example.com/v1";
            Config.CustomModel = "test-model";
            Config.ReasoningEffort = "High";
            Config.AdminPassword = "old";
            Config.WriteToolsEnabled = false;
            Config.EnabledWriteTools = new HashSet<string>();
            string reported = null;
            var save = SettingsForm.SaveSettings;
            var report = SettingsForm.ReportSaveFailed;
            SettingsForm.SaveSettings = (changed, toolsBefore) => "The disk is full.";
            SettingsForm.ReportSaveFailed = (owner, reason) => reported = reason;
            try
            {
                Sta.Run(() =>
                {
                    using (var form = new SettingsForm())
                    {
                        var flags = BindingFlags.NonPublic | BindingFlags.Instance;
                        typeof(SettingsForm).GetField("_authenticated", flags).SetValue(form, true);
                        Pick(form, "_cmbReasoningEffort", "Low");
                        Field<CheckedListBox>(form, "_clbWriteTools").SetItemChecked(0, true);
                        Field<TextBox>(form, "_txtNewPassword").Text = "new";
                        typeof(SettingsForm).GetMethod(handler, flags).Invoke(form, new object[] { null, EventArgs.Empty });
                    }
                });
            }
            finally
            {
                SettingsForm.SaveSettings = save;
                SettingsForm.ReportSaveFailed = report;
            }

            Assert.Equal("The disk is full.", reported);
            Assert.Equal("High", Config.ReasoningEffort);
            Assert.Equal("old", Config.AdminPassword);
            Assert.False(Config.WriteToolsEnabled);
            Assert.Empty(Config.EnabledWriteTools);
        }

        [Fact]
        public void SettingsLoadedUnderneathTheDialog_AreNotWrittenBack_AndShowAfterASave()
        {
            Config.ResetDefaults();
            Config.CustomBaseUrl = "https://custom.example.com/v1";
            Config.CustomModel = "test-model";
            Config.ReasoningEffort = "High";

            var saves = Saves(form =>
            {
                Config.WriteToolsEnabled = false;
                Config.EnabledWriteTools = new HashSet<string>();
                Config.CustomModel = "other-model";
                Pick(form, "_cmbReasoningEffort", "Low");
                Save(form);

                Assert.Empty(Tools(form).CheckedItems);
                Assert.Equal("other-model", Field<ComboBox>(form, "_cmbCustomModel").Text);
                Assert.Equal("Low", Shown(form, "_cmbReasoningEffort"));
                Save(form);
            });

            Assert.Equal(new[] { "ReasoningEffort" }, saves[0]);
            Assert.Empty(saves[1]);
            Assert.False(Config.WriteToolsEnabled);
            Assert.Equal("other-model", Config.CustomModel);
        }

        [Fact]
        public void SaveAiSettings_SendsTheToolsTheAdminStartedFrom_AndShowsWhatWasSaved()
        {
            var t = Config.AllWriteTools;
            Config.ResetDefaults();
            Config.CustomBaseUrl = "https://custom.example.com/v1";
            Config.CustomModel = "test-model";
            ISet<string> sent = null;
            var save = SettingsForm.SaveSettings;
            SettingsForm.SaveSettings = (changed, toolsBefore) =>
            {
                sent = new HashSet<string>(toolsBefore);
                Config.EnabledWriteTools = new HashSet<string> { t[2], t[3] };   // what the merge saved
                return null;
            };
            try
            {
                Sta.Run(() =>
                {
                    using (var form = new SettingsForm())
                    {
                        typeof(SettingsForm).GetField("_authenticated", BindingFlags.NonPublic | BindingFlags.Instance).SetValue(form, true);
                        Config.EnabledWriteTools = new HashSet<string>(t.Skip(1));
                        Tools(form).SetItemChecked(1, false);
                        Save(form);

                        Assert.Equal(new[] { t[2], t[3] }, Tools(form).CheckedItems.Cast<string>());
                    }
                });
            }
            finally
            {
                SettingsForm.SaveSettings = save;
            }

            Assert.Equal(new HashSet<string>(t), sent);
        }

        [Fact]
        public void AfterAReload_EachToolTheAdminDidNotChange_FollowsIt()
        {
            Config.ResetDefaults();
            Config.CustomBaseUrl = "https://custom.example.com/v1";
            Config.CustomModel = "test-model";

            var saves = Saves(form =>
            {
                Tools(form).SetItemChecked(0, false);
                var others = new HashSet<string>(Config.EnabledWriteTools);
                others.Remove(Config.AllWriteTools[1]);
                Config.EnabledWriteTools = others;   // reloaded: another admin's change
                Reload(form);

                Assert.False(Tools(form).GetItemChecked(0));
                Assert.False(Tools(form).GetItemChecked(1));
                Assert.True(Tools(form).GetItemChecked(2));
                Save(form);
            });

            Assert.Equal(new[] { "EnabledWriteTools", "WriteToolsEnabled" }, saves[0]);
            Assert.DoesNotContain(Config.AllWriteTools[0], Config.EnabledWriteTools);
            Assert.DoesNotContain(Config.AllWriteTools[1], Config.EnabledWriteTools);
            Assert.Equal(Config.AllWriteTools.Length - 2, Config.EnabledWriteTools.Count);
        }
    }
}
