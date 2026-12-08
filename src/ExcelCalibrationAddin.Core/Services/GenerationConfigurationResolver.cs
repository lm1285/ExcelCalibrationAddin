using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Reflection;
using ExcelCalibrationAddin.Contracts;
using ExcelCalibrationAddin.Core.Models;
using Newtonsoft.Json;

namespace ExcelCalibrationAddin.Core.Services
{
    public sealed class ResolvedGenerationConfiguration
    {
        public GenerationConfiguration Configuration { get; set; }
        public Dictionary<string, string> Sources { get; set; }
        public string Snapshot { get; set; }
    }

    public static class GenerationConfigurationResolver
    {
        private static readonly PropertyInfo[] Properties = typeof(GenerationConfiguration).GetProperties()
            .Where(property => property.CanWrite && property.Name != nameof(GenerationConfiguration.OverriddenProperties) &&
                property.Name != nameof(GenerationConfiguration.ResolvedSources) &&
                property.Name != nameof(GenerationConfiguration.ConfigurationVersion) &&
                property.Name != nameof(GenerationConfiguration.UseDecimalPlacesForResolution) &&
                property.Name != nameof(GenerationConfiguration.ResultGroupFluctuationCoefficient) &&
                property.Name != nameof(GenerationConfiguration.MeasurementGroupFluctuationCoefficient) &&
                property.Name != nameof(GenerationConfiguration.SameStandardValueFluctuationCoefficient) &&
                property.Name != nameof(GenerationConfiguration.CrossStandardValueFluctuationCoefficient)).ToArray();

        public static ResolvedGenerationConfiguration Resolve(GenerationConfiguration global, GenerationConfiguration template = null,
            GenerationConfigurationPatch project = null)
        {
            var configuration = Copy(global ?? new GenerationConfiguration());
            var sources = Properties.ToDictionary(property => property.Name, property =>
                global?.ResolvedSources != null && global.ResolvedSources.TryGetValue(property.Name, out var source) ? source : "全局");
            if (template != null)
            {
                var unknown = template.OverriddenProperties?.FirstOrDefault(name => !Properties.Any(property => property.Name == name));
                if (unknown != null) throw new InvalidOperationException("未知模板覆盖项：" + unknown);
                foreach (var property in Properties.Where(property => template.OverriddenProperties == null || template.OverriddenProperties.Contains(property.Name)))
                { property.SetValue(configuration, property.GetValue(template)); sources[property.Name] = "模板"; }
                configuration.ConfigurationVersion += "/" + template.ConfigurationVersion;
            }
            if (project != null)
            {
                if (project.Values == null || string.IsNullOrWhiteSpace(project.Version))
                    throw new InvalidOperationException("校准项配置缺少覆盖值或版本。");
                foreach (var value in project.Values)
                {
                    var property = Properties.SingleOrDefault(item => item.Name == value.Key);
                    if (property == null || property.Name == nameof(GenerationConfiguration.GenerateShortcutKey))
                        throw new InvalidOperationException("未知或不允许的校准项配置：" + value.Key);
                    try { property.SetValue(configuration, Convert.ChangeType(value.Value, property.PropertyType, CultureInfo.InvariantCulture)); }
                    catch (Exception error) { throw new InvalidOperationException("校准项配置值无效：" + value.Key, error); }
                    sources[property.Name] = "校准项";
                }
                configuration.ConfigurationVersion += "/" + project.Version;
            }
            Validate(configuration);
            configuration.ResolvedSources = new Dictionary<string, string>(sources);
            return new ResolvedGenerationConfiguration { Configuration = configuration, Sources = sources,
                Snapshot = JsonConvert.SerializeObject(configuration, Formatting.None) };
        }

        public static GenerationConfigurationPatch Difference(GenerationConfiguration inherited, GenerationConfiguration edited)
        {
            Validate(edited);
            return new GenerationConfigurationPatch { Values = Properties
                .Where(property => property.Name != nameof(GenerationConfiguration.GenerateShortcutKey) &&
                    !Equals(property.GetValue(inherited), property.GetValue(edited)))
                .ToDictionary(property => property.Name, property => Convert.ToString(property.GetValue(edited), CultureInfo.InvariantCulture)) };
        }

        public static GenerationConfiguration Copy(GenerationConfiguration source)
        {
            var copy = JsonConvert.DeserializeObject<GenerationConfiguration>(JsonConvert.SerializeObject(source));
            if (copy != null && source?.ResolvedSources != null)
                copy.ResolvedSources = new Dictionary<string, string>(source.ResolvedSources);
            return copy;
        }

        public static void Validate(GenerationConfiguration configuration)
        {
            GenerationConfigurationStore.ValidateDirectLimitConfiguration(configuration);
            if (configuration.SelectedPreset != "较小偏差" && configuration.SelectedPreset != "常规" && configuration.SelectedPreset != "接近限值")
                throw new InvalidOperationException("未知的随机配置预设。");
            foreach (var property in Properties.Where(property => property.PropertyType == typeof(double)))
            {
                var value = (double)property.GetValue(configuration);
                if (double.IsNaN(value) || double.IsInfinity(value) || value < 0)
                    throw new InvalidOperationException("随机配置必须为非负有限数：" + property.Name);
                if (property.Name.Contains("Minimum"))
                {
                    var maximum = Properties.SingleOrDefault(item => item.Name == property.Name.Replace("Minimum", "Maximum"));
                    if (maximum != null && value > (double)maximum.GetValue(configuration))
                        throw new InvalidOperationException("随机配置下限不能大于上限：" + property.Name);
                }
                if (property.Name.EndsWith("Coefficient", StringComparison.Ordinal) &&
                    !property.Name.StartsWith("MinimumRequirement", StringComparison.Ordinal) && value > 1)
                    throw new InvalidOperationException("偏差及波动比例不能大于 1：" + property.Name);
            }
            if (configuration.DefaultDistribution != "Normal" && configuration.DefaultDistribution != "Uniform" &&
                configuration.DefaultDistribution != "Triangular" && configuration.DefaultDistribution != "TruncatedNormal")
                throw new InvalidOperationException("未知的随机分布配置。");
        }

        public static void ApplyPreset(GenerationConfiguration configuration, string preset)
        {
            switch (preset)
            {
                case "较小偏差": configuration.AbsoluteErrorMinimumCoefficient = 0.10; configuration.AbsoluteErrorMaximumCoefficient = 0.35;
                    configuration.MinimumRequirementMinimumCoefficient = 1.30; configuration.MinimumRequirementMaximumCoefficient = 1.50; break;
                case "常规": configuration.AbsoluteErrorMinimumCoefficient = 0.35; configuration.AbsoluteErrorMaximumCoefficient = 0.80;
                    configuration.MinimumRequirementMinimumCoefficient = 1.10; configuration.MinimumRequirementMaximumCoefficient = 1.30; break;
                case "接近限值": configuration.AbsoluteErrorMinimumCoefficient = 0.70; configuration.AbsoluteErrorMaximumCoefficient = 0.95;
                    configuration.MinimumRequirementMinimumCoefficient = 1.10; configuration.MinimumRequirementMaximumCoefficient = 1.20; break;
                default: throw new InvalidOperationException("未知的随机配置预设。");
            }
            configuration.SelectedPreset = preset;
        }
    }
}
