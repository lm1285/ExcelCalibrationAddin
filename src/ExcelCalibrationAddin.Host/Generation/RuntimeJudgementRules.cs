using System;
using System.Collections.Generic;
using System.Linq;
using System.Globalization;
using ExcelCalibrationAddin.Contracts;
using ExcelCalibrationAddin.Host.Recognition;
using ExcelCalibrationAddin.Host.Services;

namespace ExcelCalibrationAddin.Host.Generation
{
    internal static class RuntimeJudgementRules
    {
        public static IEnumerable<MeasurementRule> Expand(MeasurementRule source)
        {
            var mappings = (source.RowMappings ?? new List<MeasurementRowMapping>())
                .Where(mapping => mapping != null && mapping.MeasurementCells.Count > 0 &&
                    (source.WritableCells.Count == 0 || mapping.MeasurementCells.Any(cell =>
                        source.WritableCells.Any(written => written.Row == cell.Row && written.Column == cell.Column))))
                .ToList();
            if (mappings.Count == 0) { yield return MeasurementRuleCloner.Clone(source); yield break; }
            foreach (var mapping in mappings)
            {
                var rule = MeasurementRuleCloner.Clone(source);
                rule.TemplateDefinition = null;
                rule.RowMappings = new List<MeasurementRowMapping>();
                rule.WritableCells = mapping.MeasurementCells;
                rule.StandardValueSource = Source(source.StandardValueSource, mapping.StandardValueRange);
                rule.AverageSource = Source(source.AverageSource, mapping.AverageRange);
                rule.ErrorSource = Source(source.ErrorSource, mapping.ErrorRange);
                rule.MpeSource = Source(source.MpeSource, mapping.TechnicalRequirementRange);
                rule.ResultSource = Source(source.ResultSource, mapping.ResultRange);
                rule.RangeSource = Source(source.RangeSource, mapping.RangeValueRange);
                rule.UncertaintySource = Source(source.UncertaintySource, mapping.UncertaintyRange);
                rule.AdditionalJudgementConstraints = MeasurementRuleCloner.CloneJudgementConstraints(mapping.AdditionalJudgementConstraints);
                yield return rule;
            }
        }

        private static ParameterSource Source(ParameterSource source, CellRange range)
        {
            return range == null ? null : new ParameterSource { Name = source?.Name, Range = range, ValuePattern = source?.ValuePattern };
        }

        public static void VerifyCurrentLimits(WorkbookSnapshot snapshot, MeasurementRule rule)
        {
            var ranges = new[] { rule.MpeSource?.Range }
                .Concat((rule.AdditionalJudgementConstraints ?? new List<MeasurementJudgementConstraint>())
                    .Select(item => item?.MpeSource?.Range)).Where(range => range != null);
            foreach (var range in ranges)
            {
                var sheet = snapshot.Sheets.FirstOrDefault(item => string.Equals(item.Name, range.SheetName, StringComparison.OrdinalIgnoreCase));
                var cells = sheet == null ? new List<CellMeta>() : MergedCellLogicalRangeResolver.GetContentCells(sheet, range)
                    .Select(item => item.Anchor).Where(cell => cell != null).ToList();
                if (cells.Count == 0) throw new InvalidOperationException("未读取到本轮技术要求：" + range);
                foreach (var cell in cells)
                {
                    var raw = cell.RawValueText?.Trim();
                    double numeric;
                    if ((!string.IsNullOrWhiteSpace(cell.Formula) && string.IsNullOrWhiteSpace(raw)) ||
                        (!string.IsNullOrWhiteSpace(raw) && (raw.StartsWith("#", StringComparison.Ordinal) ||
                            string.Equals(raw, "NaN", StringComparison.OrdinalIgnoreCase) || raw.IndexOf("Infinity", StringComparison.OrdinalIgnoreCase) >= 0)) ||
                        (double.TryParse(raw, NumberStyles.Float, CultureInfo.InvariantCulture, out numeric) &&
                            (double.IsNaN(numeric) || double.IsInfinity(numeric))))
                        throw new InvalidOperationException($"本轮技术要求结果不可用：{range.SheetName}!R{cell.Row}C{cell.Column}。");
                }
            }
        }

        public static void VerifyConclusions(WorkbookSnapshot snapshot, MeasurementRule rule)
        {
            var ranges = new[] { rule.ResultSource?.Range }
                .Concat((rule.AdditionalJudgementConstraints ?? new List<MeasurementJudgementConstraint>()).Select(item => item?.ResultSource?.Range))
                .Where(range => range != null).GroupBy(range => range.ToString()).Select(group => group.First());
            foreach (var range in ranges)
            {
                var sheet = snapshot.Sheets.FirstOrDefault(item => string.Equals(item.Name, range.SheetName, StringComparison.OrdinalIgnoreCase));
                var cells = sheet == null ? new List<CellMeta>() : MergedCellLogicalRangeResolver.GetContentCells(sheet, range)
                    .Select(item => item.Anchor).Where(cell => cell != null).ToList();
                if (cells.Count == 0) throw new InvalidOperationException("未读取到本轮结论：" + range);
                foreach (var cell in cells)
                {
                    var result = cell.RawValueText?.Trim();
                    if (string.IsNullOrWhiteSpace(cell.Formula) ||
                        !(string.Equals(result, "P", StringComparison.OrdinalIgnoreCase) ||
                          string.Equals(result, "PASS", StringComparison.OrdinalIgnoreCase) ||
                          string.Equals(result, "OK", StringComparison.OrdinalIgnoreCase) ||
                          string.Equals(result, "Y", StringComparison.OrdinalIgnoreCase) ||
                          string.Equals(result, "TRUE", StringComparison.OrdinalIgnoreCase) ||
                          result == "1" || result == "合格" || result == "符合" ||
                          result == "符合要求" || result == "通过" || result == "√"))
                    {
                        throw new InvalidOperationException($"“{GenerationRuleValidator.ResolveRuleName(rule)}”本轮结论未通过或无法解释：{range.SheetName}!R{cell.Row}C{cell.Column}={result}。");
                    }
                }
            }
        }

        public static void VerifyDirectLimit(WorkbookSnapshot snapshot, MeasurementRule rule)
        {
            if (!MeasurementRuleSemantics.IsDirectLimit(rule)) return;
            var range = rule.TargetRange;
            var sheet = snapshot.Sheets.FirstOrDefault(item => string.Equals(item.Name, range?.SheetName, StringComparison.OrdinalIgnoreCase));
            if (sheet == null) throw new InvalidOperationException("未读取到本轮直接限值测量值工作表。");
            var cells = rule.WritableCells.Count > 0
                ? rule.WritableCells.Select(address => sheet.Cells.FirstOrDefault(cell => cell.Row == address.Row && cell.Column == address.Column)).ToList()
                : MergedCellLogicalRangeResolver.GetContentCells(sheet, range).Select(item => item.Anchor).ToList();
            if (cells.Count == 0) throw new InvalidOperationException("未读取到本轮直接限值测量值。");
            foreach (var cell in cells)
            {
                double value;
                var raw = string.IsNullOrWhiteSpace(cell?.RawValueText) ? cell?.Text : cell.RawValueText;
                if (!double.TryParse(raw, NumberStyles.Float, CultureInfo.InvariantCulture, out value) ||
                    !MeasurementRuleSemantics.Satisfies(value, GenerationRuleValidator.ResolveDirectLimitThreshold(rule), rule.RequirementOperator))
                    throw new InvalidOperationException($"“{GenerationRuleValidator.ResolveRuleName(rule)}”本轮测量值不满足直接限值：{range.SheetName}!R{cell?.Row}C{cell?.Column}。");
            }
        }
    }
}
