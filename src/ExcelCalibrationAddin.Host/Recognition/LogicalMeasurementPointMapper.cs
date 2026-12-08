using System;
using System.Collections.Generic;
using System.Linq;
using ExcelCalibrationAddin.Contracts;
using ExcelCalibrationAddin.Core.Services;
using ExcelCalibrationAddin.Host.Generation;
using ExcelCalibrationAddin.Host.Services;

namespace ExcelCalibrationAddin.Host.Recognition
{
    /// <summary>Maps standard series and writable regions into logical points.</summary>
    internal static class LogicalMeasurementPointMapper
    {
        public static List<MeasurementRowMapping> TryBuild(SheetSnapshot sheet, MeasurementRule rule)
        {
            var standard = rule?.StandardValueSource?.Range;
            var target = rule?.TargetRange;
            if (sheet == null || standard == null || target == null || rule.WritableCells == null || rule.WritableCells.Count == 0)
                return null;
            if (standard.StartRow == standard.EndRow && standard.StartColumn < standard.EndColumn && target.StartRow < target.EndRow)
                return BuildColumnPoints(sheet, rule, standard);
            if (standard.StartColumn == standard.EndColumn && standard.StartRow < standard.EndRow && target.StartColumn < target.EndColumn)
                return BuildRowPoints(sheet, rule, standard);
            return null;
        }

        private static List<MeasurementRowMapping> BuildColumnPoints(SheetSnapshot sheet, MeasurementRule rule, CellRange standard)
        {
            var anchors = GetAnchors(sheet, standard, HeaderAxis.Column);
            if (anchors.Count == 0) return null;
            var mappings = new List<MeasurementRowMapping>();
            for (var index = 0; index < anchors.Count; index++)
            {
                var anchor = anchors[index];
                var start = anchor.Column;
                var end = index + 1 < anchors.Count ? anchors[index + 1].Column - 1 : standard.EndColumn;
                var cells = rule.WritableCells.Where(cell => cell.Column >= start && cell.Column <= end)
                    .OrderBy(cell => cell.Row).ThenBy(cell => cell.Column).ToList();
                mappings.Add(BuildMapping(sheet, rule, index + 1, HeaderAxis.Column, start, end, cells, SliceColumns(sheet, standard, start, end)));
            }
            CompleteUnassignedCheck(mappings, rule.WritableCells);
            return mappings;
        }

        private static List<MeasurementRowMapping> BuildRowPoints(SheetSnapshot sheet, MeasurementRule rule, CellRange standard)
        {
            var anchors = GetAnchors(sheet, standard, HeaderAxis.Row);
            if (anchors.Count == 0) return null;
            var mappings = new List<MeasurementRowMapping>();
            for (var index = 0; index < anchors.Count; index++)
            {
                var anchor = anchors[index];
                var start = anchor.Row;
                var end = index + 1 < anchors.Count ? anchors[index + 1].Row - 1 : standard.EndRow;
                var cells = rule.WritableCells.Where(cell => cell.Row >= start && cell.Row <= end)
                    .OrderBy(cell => cell.Column).ThenBy(cell => cell.Row).ToList();
                mappings.Add(BuildMapping(sheet, rule, index + 1, HeaderAxis.Row, start, end, cells, SliceRows(sheet, standard, start, end)));
            }
            CompleteUnassignedCheck(mappings, rule.WritableCells);
            return mappings;
        }

        private static MeasurementRowMapping BuildMapping(SheetSnapshot sheet, MeasurementRule rule, int ordinal, HeaderAxis axis,
            int start, int end, List<CellAddress> cells, CellRange standardRange)
        {
            var mapping = new MeasurementRowMapping
            {
                Row = cells.FirstOrDefault()?.Row ?? rule.TargetRange.StartRow,
                Column = cells.FirstOrDefault()?.Column,
                Axis = axis,
                RowOrdinal = ordinal,
                StandardValueOrdinal = ordinal,
                RepeatMeasurementOrdinal = cells.Count > 1 ? 1 : (int?)null,
                MeasurementPointId = BuildPointId(rule, axis, ordinal, start),
                MeasurementGroupId = "GROUP:" + TemplateTextNormalizer.NormalizeTitle(rule.FieldAlias ?? rule.FieldName),
                InstanceKey = rule.InstanceKey,
                AssociationKey = BuildPointId(rule, axis, ordinal, start),
                StandardValueRange = standardRange,
                StandardValueCells = GetAddresses(sheet, standardRange),
                MeasurementCells = cells,
                SetpointValueRange = SliceSourceRange(sheet, rule.SetpointSource, axis, start, end),
                AverageRange = SliceSourceRange(sheet, rule.AverageSource, axis, start, end),
                ErrorRange = SliceSourceRange(sheet, rule.ErrorSource, axis, start, end),
                TechnicalRequirementRange = SliceSourceRange(sheet, rule.MpeSource, axis, start, end),
                RangeValueRange = SliceSourceRange(sheet, rule.RangeSource, axis, start, end),
                UncertaintyRange = SliceSourceRange(sheet, rule.UncertaintySource, axis, start, end),
                ResultRange = SliceSourceRange(sheet, rule.ResultSource, axis, start, end),
                AdditionalJudgementConstraints = CloneConstraints(rule.AdditionalJudgementConstraints, sheet, axis, start, end)
            };
            mapping.AverageCells = GetAddresses(sheet, mapping.AverageRange);
            mapping.ErrorCells = GetAddresses(sheet, mapping.ErrorRange);
            mapping.TechnicalRequirementCells = GetAddresses(sheet, mapping.TechnicalRequirementRange);

            var missing = new List<string>();
            var directLimit = MeasurementRuleSemantics.IsDirectLimit(rule);
            var alarm = GenerationRuleValidator.IsAlarmRule(rule);
            if (cells.Count == 0) missing.Add("测量组");
            if (!directLimit && !alarm && mapping.StandardValueRange == null) missing.Add("标准值");
            if (!directLimit && !alarm && !ErrorFormulaClassifier.IsMaximumError(rule) && mapping.ErrorRange == null) missing.Add("误差");
            if (!alarm && mapping.TechnicalRequirementRange == null) missing.Add("技术要求");
            foreach (var extra in mapping.AdditionalJudgementConstraints)
                if (extra.ErrorSource?.Range == null || extra.MpeSource?.Range == null) missing.Add("附属判据");
            AddCrossPointFormulaDiagnostics(sheet, rule, mapping, cells, missing);
            if (!string.IsNullOrWhiteSpace(rule.RecognitionError)) missing.Add(rule.RecognitionError);
            mapping.RecognitionError = string.Join("、", missing.Distinct());
            mapping.IsComplete = missing.Count == 0;
            mapping.StatusMessage = mapping.IsComplete ? "逻辑测量点映射完整" : "缺少/冲突：" + mapping.RecognitionError;
            return mapping;
        }

        private static void AddCrossPointFormulaDiagnostics(SheetSnapshot sheet, MeasurementRule rule,
            MeasurementRowMapping mapping, IReadOnlyList<CellAddress> cells, List<string> missing)
        {
            var roots = new[] { mapping.AverageRange, mapping.ErrorRange }
                .Concat(mapping.AdditionalJudgementConstraints.Select(item => item.ErrorSource?.Range)).Where(range => range != null);
            foreach (var root in roots)
            foreach (var formulaCell in sheet.Cells.Where(cell => In(cell.Row, cell.Column, root) && !string.IsNullOrWhiteSpace(cell.Formula)))
            foreach (var reference in TemplateFormulaParser.ExtractReferencedRanges(formulaCell.Formula, sheet.Name))
            {
                if (!string.Equals(reference.SheetName, sheet.Name, StringComparison.OrdinalIgnoreCase)) continue;
                if (rule.WritableCells.Any(cell => In(cell.Row, cell.Column, reference) &&
                    !cells.Any(allowed => allowed.Row == cell.Row && allowed.Column == cell.Column)))
                    missing.Add("公式引用其他测量组");
            }
        }

        private static List<CellMeta> GetAnchors(SheetSnapshot sheet, CellRange range, HeaderAxis axis)
        {
            return sheet.Cells.Where(cell => In(cell.Row, cell.Column, range))
                .Select(cell => MergedCellLogicalRangeResolver.ResolveAnchorCell(sheet, cell)).Where(cell => cell != null)
                .GroupBy(cell => cell.Row + ":" + cell.Column).Select(group => group.First())
                .OrderBy(cell => axis == HeaderAxis.Column ? cell.Column : cell.Row)
                .ThenBy(cell => axis == HeaderAxis.Column ? cell.Row : cell.Column).ToList();
        }

        private static ParameterSource CloneSource(ParameterSource source, CellRange range)
        {
            return range == null ? null : new ParameterSource { Name = source?.Name ?? string.Empty, ValuePattern = source?.ValuePattern ?? string.Empty, Range = range };
        }

        private static CellRange SliceSourceRange(SheetSnapshot sheet, ParameterSource source, HeaderAxis axis, int start, int end)
        {
            return source == null ? null : axis == HeaderAxis.Column
                ? SliceColumns(sheet, source.Range, start, end) : SliceRows(sheet, source.Range, start, end);
        }

        private static ParameterSource SliceSource(SheetSnapshot sheet, ParameterSource source, HeaderAxis axis, int start, int end)
        {
            return source == null ? null : CloneSource(source, SliceSourceRange(sheet, source, axis, start, end));
        }

        private static List<MeasurementJudgementConstraint> CloneConstraints(IEnumerable<MeasurementJudgementConstraint> constraints,
            SheetSnapshot sheet, HeaderAxis axis, int start, int end)
        {
            return (constraints ?? Enumerable.Empty<MeasurementJudgementConstraint>()).Where(item => item != null).Select(item =>
            {
                var copy = MeasurementRuleCloner.CloneJudgementConstraints(new[] { item }).Single();
                copy.ErrorSource = SliceSource(sheet, item.ErrorSource, axis, start, end);
                copy.MpeSource = SliceSource(sheet, item.MpeSource, axis, start, end);
                copy.ResultSource = SliceSource(sheet, item.ResultSource, axis, start, end);
                return copy;
            }).ToList();
        }

        private static CellRange SliceColumns(SheetSnapshot sheet, CellRange source, int start, int end)
        {
            if (source == null || source.StartColumn > end || source.EndColumn < start) return null;
            var candidates = sheet.Cells.Where(cell => In(cell.Row, cell.Column, source))
                .Select(cell => MergedCellLogicalRangeResolver.ResolveEffectiveRange(cell))
                .Where(range => range.StartColumn <= end && range.EndColumn >= start)
                .GroupBy(range => range.ToString()).Select(group => group.First()).ToList();
            return candidates.Count == 0
                ? new CellRange { SheetName = source.SheetName, StartRow = source.StartRow, EndRow = source.EndRow, StartColumn = Math.Max(start, source.StartColumn), EndColumn = Math.Min(end, source.EndColumn) }
                : new CellRange { SheetName = source.SheetName, StartRow = candidates.Min(range => range.StartRow), EndRow = candidates.Max(range => range.EndRow), StartColumn = candidates.Min(range => range.StartColumn), EndColumn = candidates.Max(range => range.EndColumn) };
        }

        private static CellRange SliceRows(SheetSnapshot sheet, CellRange source, int start, int end)
        {
            if (source == null || source.StartRow > end || source.EndRow < start) return null;
            var candidates = sheet.Cells.Where(cell => In(cell.Row, cell.Column, source))
                .Select(cell => MergedCellLogicalRangeResolver.ResolveEffectiveRange(cell))
                .Where(range => range.StartRow <= end && range.EndRow >= start)
                .GroupBy(range => range.ToString()).Select(group => group.First()).ToList();
            return candidates.Count == 0
                ? new CellRange { SheetName = source.SheetName, StartRow = Math.Max(start, source.StartRow), EndRow = Math.Min(end, source.EndRow), StartColumn = source.StartColumn, EndColumn = source.EndColumn }
                : new CellRange { SheetName = source.SheetName, StartRow = candidates.Min(range => range.StartRow), EndRow = candidates.Max(range => range.EndRow), StartColumn = candidates.Min(range => range.StartColumn), EndColumn = candidates.Max(range => range.EndColumn) };
        }

        private static List<CellAddress> GetAddresses(SheetSnapshot sheet, CellRange range)
        {
            if (range == null) return new List<CellAddress>();
            return sheet.Cells.Where(cell => In(cell.Row, cell.Column, range)).Select(cell => new CellAddress { Row = cell.Row, Column = cell.Column })
                .Distinct(new CellAddressComparer()).ToList();
        }

        private static string BuildPointId(MeasurementRule rule, HeaderAxis axis, int ordinal, int anchor)
        {
            var name = TemplateTextNormalizer.NormalizeTitle(string.IsNullOrWhiteSpace(rule.FieldAlias) ? rule.FieldName : rule.FieldAlias);
            return name + "|" + axis + "|point:" + ordinal + "|anchor:" + anchor;
        }

        private static void CompleteUnassignedCheck(List<MeasurementRowMapping> mappings, IReadOnlyList<CellAddress> writable)
        {
            if (mappings.Sum(mapping => mapping.MeasurementCells.Count) == (writable?.Count ?? 0)) return;
            foreach (var mapping in mappings)
            {
                mapping.IsComplete = false;
                mapping.RecognitionError = string.IsNullOrWhiteSpace(mapping.RecognitionError) ? "存在未绑定的测量单元格" : mapping.RecognitionError + "、存在未绑定的测量单元格";
                mapping.StatusMessage = "缺少/冲突：" + mapping.RecognitionError;
            }
        }

        private static bool In(int row, int column, CellRange range) => range != null && row >= range.StartRow && row <= range.EndRow && column >= range.StartColumn && column <= range.EndColumn;

        private sealed class CellAddressComparer : IEqualityComparer<CellAddress>
        {
            public bool Equals(CellAddress left, CellAddress right) => left != null && right != null && left.Row == right.Row && left.Column == right.Column;
            public int GetHashCode(CellAddress value) => value == null ? 0 : (value.Row * 397) ^ value.Column;
        }
    }
}
