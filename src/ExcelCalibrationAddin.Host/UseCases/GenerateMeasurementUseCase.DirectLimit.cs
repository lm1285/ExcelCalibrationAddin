using System;
using System.Linq;
using System.Collections.Generic;
using ExcelCalibrationAddin.Contracts;
using ExcelCalibrationAddin.Host.Generation;

namespace ExcelCalibrationAddin.Host.UseCases
{
    public sealed partial class GenerateMeasurementUseCase
    {
        private RulePreview GenerateDirectLimitPreview(MeasurementRule rule, IReadOnlyList<CellAddress> cells,
            MeasurementGenerationSession session)
        {
            GenerationRuleValidator.ValidateFormulaDependencies(rule);
            if (cells == null || cells.Count == 0 || !(rule.FixedMpe > 0) || double.IsInfinity(rule.FixedMpe.Value))
                throw new InvalidOperationException("直接限值项目缺少可写测量区域或有效的正技术要求。");
            if (rule.AdditionalJudgementConstraints.Count > 0)
                throw new InvalidOperationException("直接限值项目的多判据尚需明确测量组绑定，请修订映射后生成。");
            var places = ResolveDecimalPlaces(session, rule, cells);
            var lower = rule.RequirementOperator == TechnicalRequirementOperator.GreaterThan ||
                        rule.RequirementOperator == TechnicalRequirementOperator.GreaterThanOrEqual;
            var ratio = lower ? _generationConfiguration.DirectLowerLimitTargetRatio : _generationConfiguration.DirectUpperLimitTargetRatio;
            var threshold = GenerationRuleValidator.ResolveDirectLimitThreshold(rule);
            var center = threshold * ratio;
            var values = cells.Select((cell, index) => Math.Round(center *
                (1 + (_random.NextDouble() * 2 - 1) * _generationConfiguration.DirectLimitRelativeFluctuation), places[index])).ToList();
            if (values.Any(value => value < 0 || !MeasurementRuleSemantics.Satisfies(value, threshold, rule.RequirementOperator) ||
                (rule.MeasurementLowerBound.HasValue && value < rule.MeasurementLowerBound) ||
                (rule.MeasurementUpperBound.HasValue && value > rule.MeasurementUpperBound)))
                throw new InvalidOperationException("直接限值目标在当前精度/波动配置下不满足技术要求，请修改目标比例或精度。");
            var result = BuildGenerationResult(values, places, 0);
            return new RulePreview { Rule = rule, TargetRange = rule.TargetRange, WritableCells = CloneCellAddresses(cells),
                RawValues = result.RawValues, DisplayValues = result.DisplayValues };
        }
    }
}
