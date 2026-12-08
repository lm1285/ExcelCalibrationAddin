using System;
using System.Collections.Generic;
using System.Linq;
using ExcelCalibrationAddin.Contracts;
using ExcelCalibrationAddin.Host.Controllers;
using ExcelCalibrationAddin.Host.Generation;
using Newtonsoft.Json.Linq;

namespace ExcelCalibrationAddin.Host.Services
{
    public sealed class TemplateMatchValidationException : InvalidOperationException
    {
        public TemplateMatchValidationException(string message) : base(message) { }
        public TemplateMatchValidationException(string message, Exception innerException) : base(message, innerException) { }
    }

    public static class TemplateGenerationWriteGuard
    {
        public static IReadOnlyList<MeasurementRule> ValidateAndRebase(
            RecognitionAndDraftResult current, IReadOnlyList<MeasurementRule> submitted)
        {
            if (current?.ItemMatch?.Success != true)
                throw new TemplateMatchValidationException("写入前模板复核失败：" + current?.ItemMatch?.Diagnostic);
            var fresh = current.DraftRules;
            if (fresh == null || submitted == null || fresh.Count == 0 || fresh.Count != submitted.Count)
                throw new TemplateMatchValidationException("写入前校准项集合已变化，请重新匹配。");
            var result = new List<MeasurementRule>();
            for (var index = 0; index < fresh.Count; index++)
            {
                var expected = fresh[index];
                var requested = submitted[index];
                if (requested?.MatchContract == null ||
                    !JToken.DeepEquals(JToken.FromObject(expected.MatchContract), JToken.FromObject(requested.MatchContract)) ||
                    !JToken.DeepEquals(Addresses(expected), Addresses(requested)))
                    throw new TemplateMatchValidationException("写入前项目身份、结构或地址已变化，请重新匹配：" + expected.FieldName);

                // Fresh recognition is authoritative. Only documented single-use overrides survive.
                var rule = MeasurementRuleCloner.Clone(expected);
                rule.GenerationCoefficientOverride = MeasurementRuleCloner.Clone(requested).GenerationCoefficientOverride;
                rule.GenerationSettings = GenerationConfigurationPatch.Clone(requested.GenerationSettings);
                if (requested.FormatRule != null && rule.FormatRule != null)
                {
                    rule.FormatRule.DecimalPlaces = requested.FormatRule.DecimalPlaces;
                    rule.FormatRule.DecimalPlacesExplicitlyConfigured = requested.FormatRule.DecimalPlacesExplicitlyConfigured;
                }
                if (GenerationRuleValidator.IsAlarmRule(rule)) rule.FixedStandardValue = requested.FixedStandardValue;
                result.Add(rule);
            }
            return result;
        }

        private static JToken Addresses(MeasurementRule rule) => JToken.FromObject(new
        {
            rule.TargetRange,
            rule.WritableCells,
            Sources = new[] { rule.SetpointSource?.Range, rule.StandardValueSource?.Range, rule.AverageSource?.Range,
                rule.ErrorSource?.Range, rule.MpeSource?.Range, rule.RangeSource?.Range,
                rule.UncertaintySource?.Range, rule.ResultSource?.Range },
            AdditionalSources = ConstraintAddresses(rule.AdditionalJudgementConstraints),
            Rows = rule.RowMappings?.Select(row => new
            {
                row.Row, row.RowOrdinal, row.StandardValueOrdinal, row.RepeatMeasurementOrdinal,
                row.SetpointValueRange, row.StandardValueRange, row.MeasurementCells, row.AverageRange,
                row.ErrorRange, row.TechnicalRequirementRange, row.RangeValueRange, row.UncertaintyRange, row.ResultRange,
                AdditionalSources = ConstraintAddresses(row.AdditionalJudgementConstraints)
            }).ToArray()
        });

        private static CellRange[][] ConstraintAddresses(IEnumerable<MeasurementJudgementConstraint> constraints) =>
            constraints?.Select(item => new[] { item?.ErrorSource?.Range, item?.MpeSource?.Range, item?.ResultSource?.Range }).ToArray();
    }
}
