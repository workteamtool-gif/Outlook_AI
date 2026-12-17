using System;
using System.Collections.Generic;

namespace OutlookAI.Tests.Helpers
{
    /// <summary>
    /// Restores the Config statics a test may change (custom provider fields,
    /// effort, admin password, write tools) on Dispose. Use only from
    /// [Collection("Config")] classes.
    /// </summary>
    internal sealed class ConfigStateScope : IDisposable
    {
        private readonly string _customBaseUrl;
        private readonly string _customApiKey;
        private readonly string _customModel;
        private readonly string _effort;
        private readonly string _adminPassword;
        private readonly string _voiceModel;
        private readonly bool _writeToolsEnabled;
        private readonly HashSet<string> _enabledWriteTools;

        public ConfigStateScope()
        {
            _customBaseUrl = Config.CustomBaseUrl;
            _customApiKey = Config.CustomApiKey;
            _customModel = Config.CustomModel;
            _effort = Config.ReasoningEffort;
            _adminPassword = Config.AdminPassword;
            _voiceModel = Config.VoiceModel;
            _writeToolsEnabled = Config.WriteToolsEnabled;
            _enabledWriteTools = Config.EnabledWriteTools == null
                ? null
                : new HashSet<string>(Config.EnabledWriteTools, StringComparer.Ordinal);
        }

        public void Dispose()
        {
            Config.CustomBaseUrl = _customBaseUrl;
            Config.CustomApiKey = _customApiKey;
            Config.CustomModel = _customModel;
            Config.ReasoningEffort = _effort;
            Config.AdminPassword = _adminPassword;
            Config.VoiceModel = _voiceModel;
            Config.WriteToolsEnabled = _writeToolsEnabled;
            Config.EnabledWriteTools = _enabledWriteTools;
        }
    }
}
