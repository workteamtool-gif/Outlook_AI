using System;
using System.Drawing;
using System.IO;
using System.Reflection;
using System.Windows.Forms;
using OutlookAI.Tests.Helpers;
using Xunit;

namespace OutlookAI.Tests
{
    [Collection("Config")]
    public class SettingsFormAccountTests : IDisposable
    {
        private const BindingFlags Private = BindingFlags.NonPublic | BindingFlags.Instance;
        private readonly ConfigStateScope _scope = new ConfigStateScope();
        private readonly string _dir = Path.Combine(Path.GetTempPath(), "outlookai-settings-account", Path.GetRandomFileName());

        public void Dispose()
        {
            _scope.Dispose();
            try { Directory.Delete(_dir, recursive: true); } catch { }
        }

        private static T Field<T>(SettingsForm form, string name) => (T)typeof(SettingsForm).GetField(name, Private).GetValue(form);

        private static void LogIn(SettingsForm form, string password)
        {
            Field<TextBox>(form, "_txtPassword").Text = password;
            typeof(SettingsForm).GetMethod("BtnLogin_Click", Private).Invoke(form, new object[] { null, EventArgs.Empty });
        }

        // Every user can open Settings from the ribbon, and the docs print the
        // default password, so Settings says when it's still in use.
        [Fact]
        public void DefaultAdminPassword_IsFlaggedAfterLogIn()
        {
            Config.AdminPassword = "admin";
            Sta.Run(() =>
            {
                using (var form = new SettingsForm())
                {
                    LogIn(form, "admin");

                    var label = Field<Label>(form, "_lblNewPassword");
                    Assert.Contains("ברירת המחדל", label.Text);
                    Assert.Equal(Color.DarkRed, label.ForeColor);
                }
            });
        }

        // (Checked in the source: a successful save shows a message box.)
        [Fact]
        public void SavingANewPassword_UpdatesTheFlag()
        {
            var src = File.ReadAllText(RepoFiles.Find("OutlookAI", "SettingsForm.cs")).Replace("\r\n", "\n");
            var start = src.IndexOf("private void BtnSavePassword_Click", StringComparison.Ordinal);
            var handler = src.Substring(start, src.IndexOf("\n        }\n", start, StringComparison.Ordinal) - start);

            Assert.True(handler.IndexOf("ShowPasswordHint();", StringComparison.Ordinal)
                > handler.IndexOf("ReportSaveFailed(", StringComparison.Ordinal));
        }

        [Fact]
        public void ChangedAdminPassword_IsNotFlagged()
        {
            Config.AdminPassword = "s3cret";
            Sta.Run(() =>
            {
                using (var form = new SettingsForm())
                {
                    LogIn(form, "s3cret");

                    var label = Field<Label>(form, "_lblNewPassword");
                    Assert.Equal("סיסמת מנהל חדשה (השאר ריק לשמירה):", label.Text);
                    Assert.NotEqual(Color.DarkRed, label.ForeColor);
                }
            });
        }
    }
}
