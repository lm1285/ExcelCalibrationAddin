using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using ExcelCalibrationAddin.Contracts;
using ExcelCalibrationAddin.Core.Models;
using ExcelCalibrationAddin.Host.Generation;

namespace ExcelCalibrationAddin.Host.UseCases
{
    public sealed partial class GenerateMeasurementUseCase
    {
        private RulePreview GenerateCalibrationCurvePreview(
            MeasurementRule rule,
            WorkbookSnapshot snapshot,
            MeasurementGenerationSession session,
            IReadOnlyList<CellAddress> writableCells,
            string writableFailureReason)
        {
            var regions = rule?.TemplateDefinition?.Regions ?? new List<TemplateRegionDefinition>();
            var standardRange = regions.FirstOrDefault(item => item?.Role == TemplateRegionRole.CurveStandardSeries)?.Range;
            var measurementRange = regions.FirstOrDefault(item => item?.Role == TemplateRegionRole.CurveMeasurementSeries)?.Range;
            var slopeRange = regions.FirstOrDefault(item => item?.Role == TemplateRegionRole.CurveSlope)?.Range;
            var interceptRange = regions.FirstOrDefault(item => item?.Role == TemplateRegionRole.CurveIntercept)?.Range;
            if (!GenerationRuleValidator.HasValidRange(standardRange) ||
                !GenerationRuleValidator.HasValidRange(measurementRange) ||
                !GenerationRuleValidator.HasValidRange(slopeRange) ||
                !GenerationRuleValidator.HasValidRange(interceptRange))
            {
                throw new InvalidOperationException($"“{GenerationRuleValidator.ResolveRuleName(rule)}”校准曲线必须包含标准系列、测量系列、斜率和截距区域。");
            }

            var standards = ReadCurveNumbers(snapshot, standardRange);
            var cells = (writableCells ?? Array.Empty<CellAddress>()).OrderBy(cell => cell.Row).ThenBy(cell => cell.Column).ToList();
            if (standards.Count < 2)
                throw new InvalidOperationException($"“{GenerationRuleValidator.ResolveRuleName(rule)}”标准系列至少需要两个有效数值点。");
            if (cells.Count != standards.Count)
                throw new InvalidOperationException($"“{GenerationRuleValidator.ResolveRuleName(rule)}”标准系列点数 {standards.Count} 与测量系列可写点数 {cells.Count} 不一致。" +
                    (string.IsNullOrWhiteSpace(writableFailureReason) ? string.Empty : " 原因：" + writableFailureReason));

            var minimum = Math.Max(0.01, Math.Min(0.05, _generationConfiguration?.MeasurementGroupMinimumFluctuationCoefficient ?? 0.01));
            var maximum = Math.Max(minimum, Math.Min(0.05, _generationConfiguration?.MeasurementGroupMaximumFluctuationCoefficient ?? 0.05));
            var baseCoefficient = minimum + _random.NextDouble() * (maximum - minimum);
            var baseDirection = _random.Next(0, 2) == 0 ? -1d : 1d;
            var values = standards.Select(standard =>
            {
                var scale = Math.Abs(standard) > 1e-12 ? Math.Abs(standard) : 1d;
                var pointCoefficient = 0.01 + _random.NextDouble() * 0.04;
                var pointDirection = _random.Next(0, 2) == 0 ? -1d : 1d;
                return standard + baseDirection * scale * baseCoefficient + pointDirection * scale * pointCoefficient;
            }).ToList();
            var decimals = ResolveDecimalPlaces(session, rule, cells);
            var result = BuildGenerationResult(values, decimals, 0);
            return new RulePreview
            {
                Rule = rule,
                TargetRange = rule.TargetRange ?? measurementRange,
                DisplayValues = result.DisplayValues,
                RawValues = result.RawValues,
                WritableCells = CloneCellAddresses(cells),
                WarningMessages = new[] { "校准曲线使用统一基准波动并叠加点级 1%–5% 波动，斜率、截距和相关系数由 Excel 本轮重算验证。" }
            };
        }

        private static List<double> ReadCurveNumbers(WorkbookSnapshot snapshot, CellRange range)
        {
            var sheet = snapshot?.Sheets?.FirstOrDefault(item => string.Equals(item.Name, range.SheetName, StringComparison.OrdinalIgnoreCase));
            if (sheet == null) return new List<double>();
            return sheet.Cells.Where(cell => cell.Row >= range.StartRow && cell.Row <= range.EndRow &&
                    cell.Column >= range.StartColumn && cell.Column <= range.EndColumn)
                .OrderBy(cell => cell.Row).ThenBy(cell => cell.Column)
                .Select(ResolveCurveNumber)
                .Where(value => value.HasValue && !double.IsNaN(value.Value) && !double.IsInfinity(value.Value))
                .Select(value => value.Value)
                .ToList();
        }

        private static double? ResolveCurveNumber(CellMeta cell)
        {
            var text = string.IsNullOrWhiteSpace(cell?.RawValueText) ? cell?.Text : cell.RawValueText;
            if (double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out var value)) return value;
            return double.TryParse(cell?.DisplayText, NumberStyles.Float, CultureInfo.InvariantCulture, out value) ? value : (double?)null;
        }
    }
}
