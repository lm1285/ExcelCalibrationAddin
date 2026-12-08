using System;
using System.Collections.Generic;
using System.Linq;
using ExcelCalibrationAddin.Contracts;
using ExcelCalibrationAddin.Host.Generation;

namespace ExcelCalibrationAddin.Host.Recognition
{
    public sealed class RowMappingBuilder
    {
        public void Apply(WorkbookSnapshot snapshot, IReadOnlyList<MeasurementRule> rules)
        {
            foreach (var rule in rules ?? Array.Empty<MeasurementRule>())
            {
                rule.RowMappings = Build(snapshot, rule);
            }
        }

        public List<MeasurementRowMapping> Build(WorkbookSnapshot snapshot, MeasurementRule rule)
        {
            if (snapshot == null || rule?.TargetRange == null)
            {
                return new List<MeasurementRowMapping>();
            }

            var sheet = snapshot.Sheets.FirstOrDefault(item =>
                string.Equals(item.Name, rule.TargetRange.SheetName, StringComparison.OrdinalIgnoreCase));
            if (sheet == null)
            {
                return new List<MeasurementRowMapping>();
            }

            var columnMappings = LogicalMeasurementPointMapper.TryBuild(sheet, rule);
            if (columnMappings != null) return columnMappings;

            var measurementCells = (rule.WritableCells ?? new List<CellAddress>())
                .Where(cell => cell != null)
                .GroupBy(cell => cell.Row)
                .ToDictionary(group => group.Key, group => group.OrderBy(cell => cell.Column).ToList());
            var usesMaximumError = ErrorFormulaClassifier.IsMaximumError(rule);
            var isAlarmRule = GenerationRuleValidator.IsAlarmRule(rule);
            var result = new List<MeasurementRowMapping>();
            var orderedRows = measurementCells.Keys.OrderBy(value => value).ToList();
            for (var rowIndex = 0; rowIndex < orderedRows.Count; rowIndex++)
            {
                var row = orderedRows[rowIndex];
                var mapping = new MeasurementRowMapping
                {
                    Row = row,
                    RowOrdinal = rowIndex + 1,
                    StandardValueOrdinal = rowIndex + 1,
                    AssociationKey = string.Join("|", new[]
                    {
                        rule.FieldName ?? string.Empty,
                        rule.BlockOrdinal?.ToString() ?? string.Empty,
                        (rowIndex + 1).ToString(System.Globalization.CultureInfo.InvariantCulture)
                    }),
                    SetpointValueRange = ResolveRangeForRow(sheet, rule.SetpointSource?.Range, row),
                    StandardValueRange = ResolveRangeForRow(sheet, rule.StandardValueSource?.Range, row),
                    MeasurementCells = measurementCells[row],
                    AverageRange = ResolveRangeForRow(sheet, rule.AverageSource?.Range, row),
                    ErrorRange = ResolveRangeForRow(sheet, rule.ErrorSource?.Range, row),
                    TechnicalRequirementRange = ResolveRangeForRow(sheet, rule.MpeSource?.Range, row),
                    RangeValueRange = ResolveRangeForRow(sheet, rule.RangeSource?.Range, row),
                    UncertaintyRange = ResolveRangeForRow(sheet, rule.UncertaintySource?.Range, row),
                    ResultRange = ResolveRangeForRow(sheet, rule.ResultSource?.Range, row),
                    AdditionalJudgementConstraints = (rule.AdditionalJudgementConstraints ?? new List<MeasurementJudgementConstraint>())
                        .Where(item => item != null)
                        .Select(item => new MeasurementJudgementConstraint
                        {
                            Name = item.Name,
                            ErrorSource = SliceSource(item.ErrorSource, sheet, row),
                            MpeSource = SliceSource(item.MpeSource, sheet, row),
                            ResultSource = SliceSource(item.ResultSource, sheet, row),
                            ErrorType = item.ErrorType,
                            FixedMpe = item.FixedMpe,
                            FixedNegativeTolerance = item.FixedNegativeTolerance,
                            FixedPositiveTolerance = item.FixedPositiveTolerance,
                            RequirementOperator = item.RequirementOperator,
                            ErrorFormula = item.ErrorFormula
                        })
                        .ToList()
                };
                var missing = BuildMissingFields(mapping, usesMaximumError, MeasurementRuleSemantics.IsDirectLimit(rule), isAlarmRule);
                if (!string.IsNullOrWhiteSpace(rule.RecognitionError))
                {
                    missing.Add(rule.RecognitionError);
                }
                mapping.RecognitionError = rule.RecognitionError ?? string.Empty;
                mapping.IsComplete = missing.Count == 0;
                mapping.StatusMessage = mapping.IsComplete
                    ? "行级映射完整"
                    : "缺少" + string.Join("、", missing);
                result.Add(mapping);
            }

            return result;
        }

        private static ParameterSource SliceSource(ParameterSource source, SheetSnapshot sheet, int row)
        {
            var range = ResolveRangeForRow(sheet, source?.Range, row);
            if (range == null)
            {
                return null;
            }

            return new ParameterSource
            {
                Name = source?.Name ?? string.Empty,
                Range = range,
                ValuePattern = source?.ValuePattern ?? string.Empty
            };
        }

        private static CellRange ResolveRangeForRow(SheetSnapshot sheet, CellRange source, int row)
        {
            if (source == null || row < source.StartRow || row > source.EndRow)
            {
                return null;
            }

            var logical = MergedCellLogicalRangeResolver.GetContentCells(sheet, source)
                .FirstOrDefault(item => row >= item.Range.StartRow && row <= item.Range.EndRow);
            if (logical != null)
            {
                return CloneRange(logical.Range, source.SheetName);
            }

            return new CellRange
            {
                SheetName = source.SheetName,
                StartRow = row,
                EndRow = row,
                StartColumn = source.StartColumn,
                EndColumn = source.EndColumn
            };
        }

        private static List<string> BuildMissingFields(MeasurementRowMapping mapping, bool usesMaximumError, bool directLimit, bool isAlarmRule)
        {
            var missing = new List<string>();
            if (!isAlarmRule && !directLimit && mapping.StandardValueRange == null) missing.Add("标准值");
            if (mapping.MeasurementCells.Count == 0) missing.Add("测量值");
            if (!isAlarmRule && !directLimit && !usesMaximumError && mapping.ErrorRange == null) missing.Add("误差");
            if (!isAlarmRule && mapping.TechnicalRequirementRange == null) missing.Add("技术要求");
            foreach (var constraint in mapping.AdditionalJudgementConstraints ?? new List<MeasurementJudgementConstraint>())
            {
                if (constraint == null || constraint.ErrorSource?.Range == null) missing.Add("附属误差");
                if (constraint == null || constraint.MpeSource?.Range == null) missing.Add("附属技术要求/MPE");
            }
            return missing;
        }

        private static CellRange CloneRange(CellRange range, string fallbackSheetName)
        {
            return new CellRange
            {
                SheetName = string.IsNullOrWhiteSpace(range.SheetName) ? fallbackSheetName : range.SheetName,
                StartRow = range.StartRow,
                EndRow = range.EndRow,
                StartColumn = range.StartColumn,
                EndColumn = range.EndColumn
            };
        }
    }
}
