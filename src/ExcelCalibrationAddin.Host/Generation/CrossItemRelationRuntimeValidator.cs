using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using ExcelCalibrationAddin.Contracts;
using ExcelCalibrationAddin.Core.Services;
using ExcelCalibrationAddin.Host.Services;
using ExcelCalibrationAddin.Host.UseCases;

namespace ExcelCalibrationAddin.Host.Generation
{
    internal static class CrossItemRelationRuntimeValidator
    {
        public static void Validate(IReadOnlyList<MeasurementRule> rules, IReadOnlyList<RulePreview> previews, WorkbookSnapshot snapshot)
        {
            var relationEntries = (rules ?? Array.Empty<MeasurementRule>())
                .Where(rule => rule != null)
                .SelectMany(rule => rule.CrossItemRelations ?? new List<CrossItemRelationDefinition>())
                .Where(relation => relation?.Enabled == true)
                .ToList();
            if (relationEntries.Count == 0) return;

            var keyedRules = (rules ?? Array.Empty<MeasurementRule>())
                .Where(rule => rule != null)
                .SelectMany(rule => ResolveKeys(rule).Select(key => new { key, rule }))
                .GroupBy(item => item.key, StringComparer.OrdinalIgnoreCase)
                .ToDictionary(group => group.Key, group => group.Select(item => item.rule).Distinct().ToList(), StringComparer.OrdinalIgnoreCase);
            var graph = CrossItemRelationGraph.Build(keyedRules.Keys, relationEntries.Select(ToCoreRelation));
            if (!graph.IsValid) throw new InvalidOperationException(string.Join(Environment.NewLine, graph.Errors));

            var previewByRule = (previews ?? Array.Empty<RulePreview>())
                .Where(preview => preview?.Rule != null)
                .GroupBy(preview => preview.Rule)
                .ToDictionary(group => group.Key, group => group.First());
            foreach (var relation in relationEntries)
            {
                var source = ResolveRule(keyedRules, relation.SourceItemKey);
                var target = ResolveRule(keyedRules, relation.TargetItemKey);
                if (source == null || target == null)
                    throw new InvalidOperationException($"跨项关系引用了不存在或不唯一的项目：{relation.SourceItemKey}→{relation.TargetItemKey}。");
                if (!previewByRule.TryGetValue(source, out var sourcePreview) || !previewByRule.TryGetValue(target, out var targetPreview))
                    throw new InvalidOperationException($"跨项关系缺少可验证候选：{relation.SourceItemKey}→{relation.TargetItemKey}。");

                var sourceError = ResolveError(source, sourcePreview, snapshot);
                var targetError = ResolveError(target, targetPreview, snapshot);
                if (!sourceError.HasValue || !targetError.HasValue)
                    throw new InvalidOperationException($"跨项关系缺少有效误差值：{relation.SourceItemKey}→{relation.TargetItemKey}。");
                ValidateUnits(source, target, relation);
                var coefficient = relation.Coefficient;
                if (double.IsNaN(coefficient) || double.IsInfinity(coefficient) || coefficient < 0)
                    throw new InvalidOperationException("跨项关系系数必须为非负有限值。");
                switch (relation.Kind)
                {
                    case CrossItemRelationKindDefinition.SameDirection:
                        if (Math.Sign(sourceError.Value) != Math.Sign(targetError.Value) || Math.Abs(targetError.Value) <= 1e-12)
                            throw new InvalidOperationException($"跨项关系不满足同向约束：{relation.SourceItemKey}→{relation.TargetItemKey}。");
                        break;
                    case CrossItemRelationKindDefinition.GreaterAbsoluteError:
                        if (Math.Abs(targetError.Value) + 1e-12 < Math.Abs(sourceError.Value) * Math.Max(1d, coefficient))
                            throw new InvalidOperationException($"跨项关系不满足绝对误差更大约束：{relation.SourceItemKey}→{relation.TargetItemKey}。");
                        break;
                    case CrossItemRelationKindDefinition.ErrorRatio:
                        var sourceMagnitude = Math.Abs(sourceError.Value);
                        if (sourceMagnitude <= 1e-12 || Math.Abs(Math.Abs(targetError.Value) / sourceMagnitude - coefficient) > 1e-6)
                            throw new InvalidOperationException($"跨项关系不满足误差倍数约束：{relation.SourceItemKey}→{relation.TargetItemKey}。");
                        break;
                    case CrossItemRelationKindDefinition.Difference:
                        var difference = Math.Abs(targetError.Value - sourceError.Value);
                        if (relation.MinimumDifference.HasValue && difference + 1e-12 < relation.MinimumDifference.Value ||
                            relation.MaximumDifference.HasValue && difference - 1e-12 > relation.MaximumDifference.Value)
                            throw new InvalidOperationException($"跨项关系不满足误差差值范围：{relation.SourceItemKey}→{relation.TargetItemKey}。");
                        break;
                }
            }
        }

        private static CrossItemRelation ToCoreRelation(CrossItemRelationDefinition relation)
        {
            return new CrossItemRelation
            {
                SourceItemId = relation.SourceItemKey,
                TargetItemId = relation.TargetItemKey,
                Kind = (CrossItemRelationKind)Enum.Parse(typeof(CrossItemRelationKind), relation.Kind.ToString()),
                Coefficient = relation.Coefficient,
                MinimumDifference = relation.MinimumDifference,
                MaximumDifference = relation.MaximumDifference,
                Enabled = relation.Enabled,
                Unit = relation.Unit
            };
        }

        private static IEnumerable<string> ResolveKeys(MeasurementRule rule)
        {
            return new[] { rule.MatchContract?.ItemKey, rule.InstanceKey, rule.FieldName, rule.FieldAlias }
                .Where(value => !string.IsNullOrWhiteSpace(value)).Distinct(StringComparer.OrdinalIgnoreCase);
        }

        private static MeasurementRule ResolveRule(IDictionary<string, List<MeasurementRule>> keyedRules, string key)
        {
            return keyedRules.TryGetValue(key ?? string.Empty, out var matches) && matches.Count == 1 ? matches[0] : null;
        }

        private static double? ResolveError(MeasurementRule rule, RulePreview preview, WorkbookSnapshot snapshot)
        {
            var standard = rule.FixedStandardValue;
            if (!standard.HasValue && rule.StandardValueSource?.Range != null)
                standard = ReadFirstNumber(snapshot, rule.StandardValueSource.Range);
            if (!standard.HasValue || preview.RawValues == null || preview.RawValues.Count == 0) return null;
            return preview.RawValues.Average() - standard.Value;
        }

        private static double? ReadFirstNumber(WorkbookSnapshot snapshot, CellRange range)
        {
            var sheet = snapshot?.Sheets?.FirstOrDefault(item => string.Equals(item.Name, range.SheetName, StringComparison.OrdinalIgnoreCase));
            if (sheet == null) return null;
            foreach (var cell in sheet.Cells.Where(cell => cell.Row >= range.StartRow && cell.Row <= range.EndRow && cell.Column >= range.StartColumn && cell.Column <= range.EndColumn).OrderBy(cell => cell.Row).ThenBy(cell => cell.Column))
            {
                if (double.TryParse(cell.RawValueText, NumberStyles.Float, CultureInfo.InvariantCulture, out var value)) return value;
                if (double.TryParse(cell.Text, NumberStyles.Float, CultureInfo.InvariantCulture, out value)) return value;
            }
            return null;
        }

        private static void ValidateUnits(MeasurementRule source, MeasurementRule target, CrossItemRelationDefinition relation)
        {
            var sourceUnit = ResolveUnit(source);
            var targetUnit = ResolveUnit(target);
            if (!string.IsNullOrWhiteSpace(relation.Unit) &&
                (!string.Equals(sourceUnit, relation.Unit.Trim(), StringComparison.OrdinalIgnoreCase) ||
                 !string.Equals(targetUnit, relation.Unit.Trim(), StringComparison.OrdinalIgnoreCase)))
                throw new InvalidOperationException($"跨项关系单位不兼容：{relation.SourceItemKey}→{relation.TargetItemKey}。");
            if (!string.IsNullOrWhiteSpace(sourceUnit) && !string.IsNullOrWhiteSpace(targetUnit) &&
                !string.Equals(sourceUnit, targetUnit, StringComparison.OrdinalIgnoreCase))
                throw new InvalidOperationException($"跨项关系单位不兼容：{sourceUnit} 与 {targetUnit}。");
            var sourceScale = source.ErrorFormula?.Scale ?? ErrorFormulaScale.Absolute;
            var targetScale = target.ErrorFormula?.Scale ?? ErrorFormulaScale.Absolute;
            if (sourceScale != targetScale)
                throw new InvalidOperationException($"跨项关系误差尺度不兼容：{sourceScale} 与 {targetScale}。");
        }

        private static string ResolveUnit(MeasurementRule rule)
        {
            var unit = rule?.FormatRule?.UnitSuffix?.Trim() ?? string.Empty;
            if (!string.IsNullOrWhiteSpace(unit)) return unit;
            return MpeValuePatternCodec.Parse(rule?.MpeSource?.ValuePattern)?.Unit?.Trim() ?? string.Empty;
        }
    }
}
