using System;
using System.IO;
using ExcelCalibrationAddin.Core.Models;
using Newtonsoft.Json;

namespace ExcelCalibrationAddin.Core.Services
{
    public sealed class GenerationConfigurationStore
    {
        private readonly ConfigurationLoader _loader;
        private readonly string _userConfigurationPath;

        public GenerationConfigurationStore()
            : this(new ConfigurationLoader())
        {
        }

        public GenerationConfigurationStore(ConfigurationLoader loader, string userConfigurationPath = null)
        {
            _loader = loader ?? new ConfigurationLoader();
            _userConfigurationPath = userConfigurationPath;
        }

        public string GetUserConfigurationPath()
        {
            if (!string.IsNullOrWhiteSpace(_userConfigurationPath)) return _userConfigurationPath;
            var localAppData = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
            return Path.Combine(localAppData, "ExcelCalibrationAddin", "random-generation.json");
        }

        public GenerationConfiguration Load(string baseConfigPath)
        {
            var configuration = _loader.Load(baseConfigPath).Generation ?? new GenerationConfiguration();
            var userConfigurationPath = GetUserConfigurationPath();
            if (File.Exists(userConfigurationPath))
            {
                try
                {
                    var content = File.ReadAllText(userConfigurationPath);
                    var saved = JsonConvert.DeserializeObject<GenerationConfiguration>(content);
                    if (saved != null) configuration = saved;
                }
                catch (Exception error) when (error is IOException || error is UnauthorizedAccessException || error is JsonException || error is Newtonsoft.Json.JsonReaderException)
                {
                    // Keep the last valid base configuration usable and preserve
                    // the damaged file for diagnosis instead of silently replacing it.
                    TryQuarantineCorruptFile(userConfigurationPath);
                }
            }

            return Normalize(configuration);
        }

        public void Save(GenerationConfiguration configuration)
        {
            var normalized = Normalize(configuration);
            var path = GetUserConfigurationPath();
            var directory = Path.GetDirectoryName(path);
            if (!string.IsNullOrWhiteSpace(directory))
            {
                Directory.CreateDirectory(directory);
            }

            var temporary = path + ".tmp";
            var bytes = new System.Text.UTF8Encoding(false).GetBytes(JsonConvert.SerializeObject(normalized, Formatting.Indented));
            using (var stream = new FileStream(temporary, FileMode.Create, FileAccess.Write, FileShare.None, 4096, FileOptions.WriteThrough))
            { stream.Write(bytes, 0, bytes.Length); stream.Flush(true); }
            if (File.Exists(path)) File.Replace(temporary, path, path + ".bak");
            else File.Move(temporary, path);
        }

        private static void TryQuarantineCorruptFile(string path)
        {
            try
            {
                var target = path + ".corrupt-" + DateTime.UtcNow.ToString("yyyyMMddHHmmssfff") + ".json";
                File.Move(path, target);
            }
            catch
            {
                // Loading the base configuration remains the safe fallback when
                // the original file cannot be moved because another process owns it.
            }
        }

        public GenerationConfiguration Clone(GenerationConfiguration configuration)
        {
            var normalized = Normalize(configuration);
            return new GenerationConfiguration
            {
                GenerateShortcutKey = normalized.GenerateShortcutKey,
                ConfigurationVersion = normalized.ConfigurationVersion,
                SelectedPreset = normalized.SelectedPreset,
                OverriddenProperties = normalized.OverriddenProperties == null ? null : new System.Collections.Generic.List<string>(normalized.OverriddenProperties),
                ResolvedSources = normalized.ResolvedSources == null ? null : new System.Collections.Generic.Dictionary<string, string>(normalized.ResolvedSources),
                DefaultDistribution = normalized.DefaultDistribution,
                ResultCalculationMethod = normalized.ResultCalculationMethod,
                StandardValueReference = normalized.StandardValueReference,
                DirectUpperLimitTargetRatio = normalized.DirectUpperLimitTargetRatio,
                DirectLowerLimitTargetRatio = normalized.DirectLowerLimitTargetRatio,
                DirectLimitRelativeFluctuation = normalized.DirectLimitRelativeFluctuation,
                UseSameDeviationDirection = normalized.UseSameDeviationDirection,
                UseIndependentDeviationControl = normalized.UseIndependentDeviationControl,
                UnifiedErrorMinimumCoefficient = normalized.UnifiedErrorMinimumCoefficient,
                UnifiedErrorMaximumCoefficient = normalized.UnifiedErrorMaximumCoefficient,
                PositiveErrorMinimumCoefficient = normalized.PositiveErrorMinimumCoefficient,
                PositiveErrorMaximumCoefficient = normalized.PositiveErrorMaximumCoefficient,
                NegativeErrorMinimumCoefficient = normalized.NegativeErrorMinimumCoefficient,
                NegativeErrorMaximumCoefficient = normalized.NegativeErrorMaximumCoefficient,
                AbsoluteErrorMinimumCoefficient = normalized.AbsoluteErrorMinimumCoefficient,
                AbsoluteErrorMaximumCoefficient = normalized.AbsoluteErrorMaximumCoefficient,
                MinimumRequirementMinimumCoefficient = normalized.MinimumRequirementMinimumCoefficient,
                MinimumRequirementMaximumCoefficient = normalized.MinimumRequirementMaximumCoefficient,
                UseDecimalPlacesForResolution = normalized.UseDecimalPlacesForResolution,
                MeasurementGroupMinimumFluctuationCoefficient = normalized.MeasurementGroupMinimumFluctuationCoefficient,
                MeasurementGroupMaximumFluctuationCoefficient = normalized.MeasurementGroupMaximumFluctuationCoefficient,
                ResultGroupMinimumFluctuationCoefficient = normalized.ResultGroupMinimumFluctuationCoefficient,
                ResultGroupMaximumFluctuationCoefficient = normalized.ResultGroupMaximumFluctuationCoefficient,
                ResponseTimeThresholdSeconds = normalized.ResponseTimeThresholdSeconds,
                ResponseTimeBelowThresholdMaximumDifferenceSeconds = normalized.ResponseTimeBelowThresholdMaximumDifferenceSeconds,
                ResponseTimeAboveThresholdMaximumDifferenceSeconds = normalized.ResponseTimeAboveThresholdMaximumDifferenceSeconds
            };
        }

        public GenerationConfiguration Normalize(GenerationConfiguration configuration)
        {
            if (configuration == null)
            {
                configuration = new GenerationConfiguration();
            }

            if (string.IsNullOrWhiteSpace(configuration.DefaultDistribution))
            {
                configuration.DefaultDistribution = "Normal";
            }

            configuration.GenerateShortcutKey = NormalizeShortcutKey(configuration.GenerateShortcutKey);
            ValidateDirectLimitConfiguration(configuration);

            if (string.Equals(configuration.DefaultDistribution, "TruncatedNormal", StringComparison.OrdinalIgnoreCase))
            {
                configuration.DefaultDistribution = "Normal";
            }

            if (string.IsNullOrWhiteSpace(configuration.ResultCalculationMethod))
            {
                configuration.ResultCalculationMethod = "FormulaBackCalculation";
            }

            if (string.IsNullOrWhiteSpace(configuration.StandardValueReference))
            {
                configuration.StandardValueReference = "RecognizedStandardValueRange";
            }

            GenerationConfigurationResolver.Validate(configuration);
            configuration.UseDecimalPlacesForResolution = true;
            return configuration;
        }

        public static void ValidateDirectLimitConfiguration(GenerationConfiguration configuration)
        {
            if (double.IsNaN(configuration.DirectUpperLimitTargetRatio) || double.IsInfinity(configuration.DirectUpperLimitTargetRatio) ||
                configuration.DirectUpperLimitTargetRatio <= 0 || configuration.DirectUpperLimitTargetRatio >= 1 ||
                double.IsNaN(configuration.DirectLowerLimitTargetRatio) || double.IsInfinity(configuration.DirectLowerLimitTargetRatio) ||
                configuration.DirectLowerLimitTargetRatio <= 1 ||
                double.IsNaN(configuration.DirectLimitRelativeFluctuation) || double.IsInfinity(configuration.DirectLimitRelativeFluctuation) ||
                configuration.DirectLimitRelativeFluctuation < 0 || configuration.DirectLimitRelativeFluctuation >= 1)
                throw new InvalidOperationException("直接限值配置无效：上限目标比例须在 0–1 之间，下限目标比例须大于 1，独立波动须在 0–1 之间。");
        }

        private static string NormalizeShortcutKey(string value)
        {
            if (string.IsNullOrWhiteSpace(value))
            {
                return string.Empty;
            }

            var parts = value.Trim().Split(new[] { '+' }, StringSplitOptions.RemoveEmptyEntries);
            if (parts.Length == 0)
            {
                return "F6";
            }

            var useControl = false;
            var useAlt = false;
            var useShift = false;
            for (var index = 0; index < parts.Length - 1; index++)
            {
                var modifier = parts[index].Trim();
                if (string.Equals(modifier, "Ctrl", StringComparison.OrdinalIgnoreCase) ||
                    string.Equals(modifier, "Control", StringComparison.OrdinalIgnoreCase))
                {
                    if (useControl)
                    {
                        return "F6";
                    }

                    useControl = true;
                }
                else if (string.Equals(modifier, "Alt", StringComparison.OrdinalIgnoreCase))
                {
                    if (useAlt)
                    {
                        return "F6";
                    }

                    useAlt = true;
                }
                else if (string.Equals(modifier, "Shift", StringComparison.OrdinalIgnoreCase))
                {
                    if (useShift)
                    {
                        return "F6";
                    }

                    useShift = true;
                }
                else
                {
                    return "F6";
                }
            }

            var key = parts[parts.Length - 1].Trim();
            if (string.IsNullOrWhiteSpace(key) || key.IndexOfAny(new[] { '+', ' ' }) >= 0)
            {
                return "F6";
            }

            if (!useControl && !useAlt && !useShift && !IsFunctionKey(key))
            {
                return "F6";
            }

            var modifiers = new System.Collections.Generic.List<string>();
            if (useControl) modifiers.Add("Ctrl");
            if (useAlt) modifiers.Add("Alt");
            if (useShift) modifiers.Add("Shift");
            modifiers.Add(NormalizeKeyName(key));
            return string.Join("+", modifiers);
        }

        private static bool IsFunctionKey(string value)
        {
            var normalized = value.Trim().ToUpperInvariant();
            for (var index = 1; index <= 12; index++)
            {
                if (string.Equals(normalized, "F" + index, StringComparison.Ordinal))
                {
                    return true;
                }
            }

            return false;
        }

        private static string NormalizeKeyName(string value)
        {
            var normalized = value.Trim();
            if (normalized.Length == 1 || IsFunctionKey(normalized))
            {
                return normalized.ToUpperInvariant();
            }

            return normalized;
        }

    }
}
