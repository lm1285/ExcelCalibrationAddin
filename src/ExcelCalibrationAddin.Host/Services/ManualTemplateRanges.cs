using System;
using System.Collections.Generic;
using System.Linq;
using ExcelCalibrationAddin.Contracts;
using ExcelCalibrationAddin.Core.Services;

namespace ExcelCalibrationAddin.Host.Services
{
    internal static class ManualTemplateRanges
    {
        internal static bool Apply(WorkbookSnapshot snapshot, IReadOnlyList<TemplateRegionMapping> mappings,
            IReadOnlyList<MeasurementRule> savedRules, bool allowLegacy)
        {
            var current = mappings.Where(mapping => !MeasurementRuleSemantics.IsTextDescription(mapping) &&
                mapping.SectionRange != null).ToList();
            var applied = false;
            foreach (var saved in savedRules.Where(rule => rule?.MatchContract?.EvidenceComplete == true &&
                rule.TemplateDefinition?.SectionRange != null && !MeasurementRuleSemantics.IsTextDescription(rule)))
            {
                var fields = saved.ManualRangeFields ?? new List<string>();
                var legacy = fields.Count == 0 && allowLegacy;
                if (!legacy && fields.Count == 0) continue;
                var manualSection = fields.Contains("Section");
                var candidates = current.Where(mapping => MatchesIdentity(snapshot, mapping, saved, manualSection)).ToList();
                if (candidates.Count != 1) continue;
                var mappingToUpdate = candidates[0];
                current.Remove(mappingToUpdate);
                ApplyFields(snapshot, mappingToUpdate, saved, fields, legacy);
                applied = true;
            }
            return applied;
        }

        private static bool MatchesIdentity(WorkbookSnapshot snapshot, TemplateRegionMapping mapping,
            MeasurementRule saved, bool manualSection)
        {
            var section = mapping.SectionRange;
            if (!string.Equals(section.SheetName, saved.TemplateDefinition.SectionRange.SheetName, StringComparison.OrdinalIgnoreCase)
                || mapping.BlockOrdinal != saved.BlockOrdinal)
                return false;

            var identity = new MeasurementRule
            {
                FieldName = mapping.ProjectName,
                TargetRange = mapping.MeasurementValueRange ?? section,
                BlockRange = mapping.BlockRange,
                TemplateDefinition = new TemplateFieldDefinition { SectionRange = section }
            };
            var titlePath = TemplateMatchEvidenceBuilder.BuildTitlePath(snapshot, identity);
            if (manualSection)
                return titlePath.SequenceEqual(saved.MatchContract.TitlePath ?? new List<string>(), StringComparer.Ordinal);

            var sheet = snapshot.Sheets.FirstOrDefault(item => string.Equals(item.Name, section.SheetName, StringComparison.OrdinalIgnoreCase));
            var instance = TemplateTextNormalizer.BuildInstanceKey(mapping.ProjectName,
                sheet?.Cells.Where(cell => cell.Row >= section.StartRow && cell.Row <= section.EndRow).Select(cell => cell.Text));
            return string.Equals(saved.MatchContract.ItemKey,
                TemplateMatchEvidenceBuilder.NumericItemKey(section.SheetName, titlePath, mapping.BlockOrdinal, instance),
                StringComparison.Ordinal);
        }

        private static void ApplyFields(WorkbookSnapshot snapshot, TemplateRegionMapping mapping, MeasurementRule saved,
            List<string> fields, bool legacy)
        {
            var anchor = saved.ManualSectionAnchor ?? saved.TemplateDefinition.SectionRange;
            var currentSection = mapping.SectionRange;
            var rowOffset = legacy ? 0 : currentSection.StartRow - anchor.StartRow;
            var columnOffset = legacy ? 0 : currentSection.StartColumn - anchor.StartColumn;

            CellRange Move(CellRange range)
            {
                if (range == null) return null;
                var local = string.Equals(range.SheetName, anchor.SheetName, StringComparison.OrdinalIgnoreCase);
                var moved = new CellRange
                {
                    SheetName = local ? currentSection.SheetName : range.SheetName,
                    StartRow = range.StartRow + (local ? rowOffset : 0),
                    EndRow = range.EndRow + (local ? rowOffset : 0),
                    StartColumn = range.StartColumn + (local ? columnOffset : 0),
                    EndColumn = range.EndColumn + (local ? columnOffset : 0)
                };
                return moved;
            }

            void Replace(string field, CellRange range, Action<CellRange> assign)
            {
                if (!legacy && !fields.Contains(field)) return;
                var moved = Move(range);
                if (moved != null && (moved.StartRow < 1 || moved.StartColumn < 1 ||
                    moved.EndRow > 1048576 || moved.EndColumn > 16384 || !snapshot.Sheets.Any(sheet =>
                    string.Equals(sheet.Name, moved.SheetName, StringComparison.OrdinalIgnoreCase) &&
                    sheet.Cells.Any(cell => cell.Row >= moved.StartRow && cell.Row <= moved.EndRow &&
                        cell.Column >= moved.StartColumn && cell.Column <= moved.EndColumn))))
                    throw new InvalidOperationException($"“{mapping.ProjectName}”的人工捕捉字段 {field} 超出当前工作簿已读取的区域。");
                assign(moved);
            }

            Replace("Section", saved.TemplateDefinition.SectionRange, range => mapping.SectionRange = range);
            Replace("Measurement", saved.TargetRange, range => mapping.MeasurementValueRange = range);
            Replace("Setpoint", saved.SetpointSource?.Range, range => mapping.SetpointValueRange = range);
            Replace("Standard", saved.StandardValueSource?.Range, range => mapping.StandardValueRange = range);
            Replace("Average", saved.AverageSource?.Range, range => mapping.AverageValueRange = range);
            Replace("Error", saved.ErrorSource?.Range, range => mapping.ErrorValueRange = range);
            Replace("Requirement", saved.MpeSource?.Range, range => mapping.TechnicalRequirementRange = range);
            Replace("Range", saved.RangeSource?.Range, range => mapping.RangeValueRange = range);
            Replace("Uncertainty", saved.UncertaintySource?.Range, range => mapping.UncertaintyRange = range);
            Replace("Result", saved.ResultSource?.Range, range => mapping.ResultRange = range);

            var savedConstraints = saved.AdditionalJudgementConstraints ?? new List<MeasurementJudgementConstraint>();
            if (legacy) mapping.AdditionalJudgementConstraints.Clear();
            for (var index = 0; index < savedConstraints.Count; index++)
            {
                var source = savedConstraints[index];
                if (source == null || (!legacy && !new[] { "AdditionalError", "AdditionalMpe", "AdditionalResult" }
                    .Any(field => fields.Contains(field + index)))) continue;
                while (mapping.AdditionalJudgementConstraints.Count <= index)
                    mapping.AdditionalJudgementConstraints.Add(new MeasurementJudgementConstraint());
                var constraint = mapping.AdditionalJudgementConstraints[index];
                constraint.Name = source.Name;
                Replace("AdditionalError" + index, source.ErrorSource?.Range, range => constraint.ErrorSource = Source(source.ErrorSource, range));
                Replace("AdditionalMpe" + index, source.MpeSource?.Range, range => constraint.MpeSource = Source(source.MpeSource, range));
                Replace("AdditionalResult" + index, source.ResultSource?.Range, range => constraint.ResultSource = Source(source.ResultSource, range));
            }

            mapping.ManualRangeFields = fields.ToList();
            mapping.ManualSectionAnchor = saved.ManualSectionAnchor != null ? currentSection : null;
            if (legacy || fields.Contains("Error") || fields.Contains("Requirement") ||
                fields.Any(field => field.StartsWith("Additional", StringComparison.Ordinal)))
                RefreshPairingDiagnostic(mapping);
        }

        internal static void RefreshPairingDiagnostic(TemplateRegionMapping mapping)
        {
            var errors = (mapping.ErrorValueRange == null ? 0 : 1) +
                mapping.AdditionalJudgementConstraints.Count(item => item?.ErrorSource?.Range != null);
            var limits = (mapping.TechnicalRequirementRange == null ? 0 : 1) +
                mapping.AdditionalJudgementConstraints.Count(item => item?.MpeSource?.Range != null);
            if (errors == limits && !string.IsNullOrWhiteSpace(mapping.RecognitionError))
                mapping.RecognitionError = string.Join("；", mapping.RecognitionError.Split('；')
                    .Where(message => !message.Contains("同一校准项内误差区域(")));
        }

        private static ParameterSource Source(ParameterSource original, CellRange range) =>
            range == null ? null : new ParameterSource { Name = original?.Name, Range = range };
    }
}
