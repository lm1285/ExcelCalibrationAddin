using System;
using System.Collections.Generic;
using System.Linq;
using ExcelCalibrationAddin.Contracts;
using ExcelCalibrationAddin.Core.Services;
using ExcelCalibrationAddin.Host.Services;
using ExcelCalibrationAddin.Host.UseCases;

namespace ExcelCalibrationAddin.Host.Recognition
{
    public sealed class TemplateMeasurementRuleFactory
    {
        private readonly NumberFormatInterpreter _numberFormatInterpreter;
        private readonly TemplateFieldDefinitionBuilder _templateDefinitionBuilder;

        public TemplateMeasurementRuleFactory(NumberFormatInterpreter numberFormatInterpreter)
        {
            _numberFormatInterpreter = numberFormatInterpreter;
            _templateDefinitionBuilder = new TemplateFieldDefinitionBuilder(numberFormatInterpreter);
        }

        public IReadOnlyList<MeasurementRule> BuildDraftRules(
            RecognitionResult recognition,
            IReadOnlyList<TemplateRegionMapping> mappings)
        {
            return (mappings ?? new List<TemplateRegionMapping>())
                .Select(mapping => BuildRuleFromMapping(recognition, mapping))
                .Where(rule => rule != null)
                .ToList();
        }

        public MeasurementRule BuildRuleFromMapping(RecognitionResult recognition, TemplateRegionMapping mapping)
        {
            var isTextDescription = MeasurementRuleSemantics.IsTextDescription(mapping);
            if (mapping == null || (mapping.MeasurementValueRange == null && !isTextDescription))
            {
                return null;
            }

            var sheetName = mapping.MeasurementValueRange?.SheetName ?? mapping.SectionRange?.SheetName;
            var sheet = recognition.Snapshot.Sheets.FirstOrDefault(item => item.Name == sheetName);
            if (sheet == null)
            {
                return null;
            }

            if (isTextDescription && mapping.MeasurementValueRange == null)
            {
                var textRule = new MeasurementRule
                {
                    FieldName = mapping.ProjectName,
                    FieldAlias = mapping.ProjectName,
                    BlockOrdinal = mapping.BlockOrdinal,
                    BlockRuleOrdinal = mapping.BlockRuleOrdinal,
                    BlockRange = CloneRange(mapping.BlockRange),
                    BlockStructureSignature = mapping.BlockStructureSignature,
                    BlockItemStructureSignature = mapping.BlockItemStructureSignature,
                    IsEnabled = false,
                    IsTextDescription = true,
                    TextDescriptionOverride = mapping.TextDescriptionOverride,
                    ItemKind = TemplateTextNormalizer.SuggestItemKind(mapping.ProjectName),
                    InstanceKey = TemplateTextNormalizer.NormalizeTitle(mapping.ProjectName),
                    // Text descriptions deliberately ignore numeric field and
                    // structure diagnostics; only the title is used for matching.
                    RecognitionError = string.Empty,
                    TemplateDefinition = _templateDefinitionBuilder.Build(sheet, mapping)
                };
                textRule.MeasurementGroups = textRule.TemplateDefinition?.MeasurementGroups ?? new List<MeasurementGroup>();
                textRule.InstanceKey = textRule.TemplateDefinition?.InstanceKey ?? textRule.InstanceKey;
                return textRule;
            }

            var formatSourceCell = sheet?.Cells.FirstOrDefault(item =>
                item.Row >= mapping.MeasurementValueRange.StartRow &&
                item.Row <= mapping.MeasurementValueRange.EndRow &&
                item.Column >= mapping.MeasurementValueRange.StartColumn &&
                item.Column <= mapping.MeasurementValueRange.EndColumn &&
                !string.IsNullOrWhiteSpace(item.NumberFormat));
            var formatRule = _numberFormatInterpreter.Interpret(formatSourceCell?.NumberFormat ?? string.Empty);

            var writableCells = ResolveWritableTemplateCells(sheet, mapping.MeasurementValueRange);

            var rule = new MeasurementRule
            {
                FieldName = mapping.ProjectName,
                FieldAlias = mapping.ProjectName,
                BlockOrdinal = mapping.BlockOrdinal,
                BlockRuleOrdinal = mapping.BlockRuleOrdinal,
                BlockRange = CloneRange(mapping.BlockRange),
                BlockStructureSignature = mapping.BlockStructureSignature,
                BlockItemStructureSignature = mapping.BlockItemStructureSignature,
                TargetRange = CloneRange(mapping.MeasurementValueRange),
                ManualRangeFields = mapping.ManualRangeFields?.ToList() ?? new List<string>(),
                ManualSectionAnchor = CloneRange(mapping.ManualSectionAnchor),
                ErrorType = ErrorType.Absolute,
                FillMode = FillMode.Block,
                DistributionMode = DistributionMode.TruncatedNormal,
                FormatRule = formatRule,
                SetpointSource = BuildParameterSource("\u8BBE\u5B9A\u503C", mapping.SetpointValueRange),
                TwoInputOperation = mapping.ProjectName?.IndexOf("比值", StringComparison.OrdinalIgnoreCase) >= 0 ||
                    mapping.ProjectName?.IndexOf("比例", StringComparison.OrdinalIgnoreCase) >= 0
                    ? TwoInputRelationOperation.Ratio
                    : TwoInputRelationOperation.Difference,
                StandardValueSource = BuildParameterSource("\u6807\u51C6\u503C", mapping.StandardValueRange),
                AverageSource = BuildParameterSource("\u5E73\u5747\u503C", mapping.AverageValueRange),
                ErrorSource = BuildParameterSource("\u8BEF\u5DEE", mapping.ErrorValueRange),
                MpeSource = BuildParameterSource("\u6280\u672F\u8981\u6C42", mapping.TechnicalRequirementRange),
                RangeSource = BuildParameterSource("\u91CF\u7A0B", mapping.RangeValueRange),
                UncertaintySource = BuildParameterSource("\u4E0D\u786E\u5B9A\u5EA6", mapping.UncertaintyRange),
                ResultSource = BuildParameterSource("\u7ED3\u8BBA", mapping.ResultRange),
                AdditionalJudgementConstraints = CloneJudgementConstraints(mapping.AdditionalJudgementConstraints),
                RecognitionError = mapping.RecognitionError ?? string.Empty,
                WritableCells = writableCells,
                GroupSize = writableCells.Count > 0
                    ? writableCells.Count
                    : CountRangeCells(mapping.MeasurementValueRange),
                IsTextDescription = isTextDescription,
                TextDescriptionOverride = mapping.TextDescriptionOverride,
                ItemKind = TemplateTextNormalizer.SuggestItemKind(mapping.ProjectName),
                InstanceKey = TemplateTextNormalizer.NormalizeTitle(mapping.ProjectName)
            };
            rule.TemplateDefinition = _templateDefinitionBuilder.Build(sheet, mapping);
            rule.MeasurementGroups = rule.TemplateDefinition?.MeasurementGroups ?? new List<MeasurementGroup>();
            rule.InstanceKey = rule.TemplateDefinition?.InstanceKey ?? rule.InstanceKey;
            var curveDiagnostic = ValidateCurveDefinition(rule.TemplateDefinition, rule.ItemKind);
            if (!string.IsNullOrWhiteSpace(curveDiagnostic))
                rule.RecognitionError = string.IsNullOrWhiteSpace(rule.RecognitionError)
                    ? curveDiagnostic
                    : rule.RecognitionError + "、" + curveDiagnostic;
            return rule;
        }

        private static string ValidateCurveDefinition(TemplateFieldDefinition definition, TemplateItemKind kind)
        {
            if (kind != TemplateItemKind.CalibrationCurve || definition == null)
                return string.Empty;

            var required = new[]
            {
                new { Role = TemplateRegionRole.CurveStandardSeries, Name = "标准系列" },
                new { Role = TemplateRegionRole.CurveMeasurementSeries, Name = "测量系列" },
                new { Role = TemplateRegionRole.CurveSlope, Name = "斜率" },
                new { Role = TemplateRegionRole.CurveIntercept, Name = "截距" },
            };
            var missing = required.Where(item => !(definition.Regions ?? new List<TemplateRegionDefinition>())
                .Any(region => region?.Role == item.Role && region.Range != null))
                .Select(item => item.Name)
                .ToList();
            return missing.Count == 0 ? string.Empty : "校准曲线缺少" + string.Join("、", missing);
        }

        private static List<MeasurementJudgementConstraint> CloneJudgementConstraints(
            IEnumerable<MeasurementJudgementConstraint> constraints)
        {
            return MeasurementRuleCloner.CloneJudgementConstraints(constraints);
        }

        private static ParameterSource BuildParameterSource(string name, CellRange range)
        {
            if (range == null)
            {
                return null;
            }

            return new ParameterSource
            {
                Name = name,
                Range = CloneRange(range)
            };
        }

        private static CellRange CloneRange(CellRange range)
        {
            if (range == null)
            {
                return null;
            }

            return new CellRange
            {
                SheetName = range.SheetName,
                StartRow = range.StartRow,
                EndRow = range.EndRow,
                StartColumn = range.StartColumn,
                EndColumn = range.EndColumn
            };
        }

        private static int CountRangeCells(CellRange range)
        {
            if (range == null ||
                range.EndRow < range.StartRow ||
                range.EndColumn < range.StartColumn)
            {
                return 0;
            }

            return (range.EndRow - range.StartRow + 1) * (range.EndColumn - range.StartColumn + 1);
        }

        private static List<CellAddress> ResolveWritableTemplateCells(SheetSnapshot sheet, CellRange range)
        {
            var result = new List<CellAddress>();
            if (sheet == null || range == null)
            {
                return result;
            }

            var seen = new HashSet<string>(StringComparer.Ordinal);
            foreach (var cell in sheet.Cells
                         .Where(cell =>
                             cell.Row >= range.StartRow &&
                             cell.Row <= range.EndRow &&
                             cell.Column >= range.StartColumn &&
                             cell.Column <= range.EndColumn)
                         .OrderBy(cell => cell.Row)
                         .ThenBy(cell => cell.Column))
            {
                var effectiveRange = MergedCellLogicalRangeResolver.ResolveEffectiveRange(cell);
                if (effectiveRange.EndRow < range.StartRow ||
                    effectiveRange.StartRow > range.EndRow ||
                    effectiveRange.EndColumn < range.StartColumn ||
                    effectiveRange.StartColumn > range.EndColumn)
                {
                    continue;
                }

                var anchor = MergedCellLogicalRangeResolver.ResolveAnchorCell(sheet, cell);
                if (anchor == null || !string.IsNullOrWhiteSpace(anchor.Formula))
                {
                    continue;
                }

                var key = $"{effectiveRange.StartRow}:{effectiveRange.StartColumn}:{effectiveRange.EndRow}:{effectiveRange.EndColumn}";
                if (!seen.Add(key))
                {
                    continue;
                }

                result.Add(new CellAddress
                {
                    Row = effectiveRange.StartRow,
                    Column = effectiveRange.StartColumn
                });
            }

            return result;
        }
    }
}
