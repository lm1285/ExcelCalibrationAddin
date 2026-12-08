using System;
using System.Collections.Generic;
using System.Linq;
using ExcelCalibrationAddin.Contracts;
using ExcelCalibrationAddin.Core.Models;
using ExcelCalibrationAddin.Core.Repositories;
using ExcelCalibrationAddin.Core.Services;
using ExcelCalibrationAddin.Host.Services;
using ExcelCalibrationAddin.Host.Recognition;
using ExcelCalibrationAddin.Host.UseCases;

namespace ExcelCalibrationAddin.Host.Controllers
{
    public sealed class AddinWorkflowController
    {
        private readonly PluginWorkflowOrchestrator _orchestrator;
        private readonly MeasurementRuleDraftBuilder _draftBuilder;
        private readonly MeasurementRuleParameterResolver _parameterResolver;
        private readonly MeasurementRuleStructureAnalyzer _structureAnalyzer = new MeasurementRuleStructureAnalyzer();
        private readonly RowMappingBuilder _rowMappingBuilder = new RowMappingBuilder();

        public AddinWorkflowController(
            PluginWorkflowOrchestrator orchestrator,
            MeasurementRuleDraftBuilder draftBuilder,
            MeasurementRuleParameterResolver parameterResolver)
        {
            _orchestrator = orchestrator;
            _draftBuilder = draftBuilder;
            _parameterResolver = parameterResolver;
        }

        public RecognitionAndDraftResult RecognizeLocal(
            IReadOnlyDictionary<string, bool> textDescriptionOverrides = null, bool forceDraftRules = false)
        {
            var result = _orchestrator.RecognizeAndMatchLocal();
            return BuildRecognitionAndDraftResult(result, forceDraftRules, textDescriptionOverrides);
        }

        private RecognitionAndDraftResult BuildRecognitionAndDraftResult(
            LocalRecognitionResult result,
            bool forceDraftRules = false,
            IReadOnlyDictionary<string, bool> textDescriptionOverrides = null)
        {
            var mappings = _draftBuilder.BuildMappings(result.Recognition);
            ApplySavedTextDescriptionOverrides(result.Local, mappings, textDescriptionOverrides);
            var draftRules = BuildCurrentRules(result.Recognition, mappings);
            var layouts = new Dictionary<CachedTemplateRule, (IReadOnlyList<TemplateRegionMapping> Mappings, IReadOnlyList<MeasurementRule> Rules)>();
            var match = forceDraftRules ? null : _orchestrator.MatchCurrentItems(template =>
            {
                var direct = MatchLayout(template, mappings, draftRules);
                var hasManualFields = template.Rules.Any(rule => rule?.ManualRangeFields?.Count > 0);
                var exactFingerprint = string.Equals(template.ExactFingerprint,
                    result.Recognition.Fingerprint.ExactFingerprint, StringComparison.Ordinal);
                var legacyOutcome = !exactFingerprint && draftRules.Any(rule =>
                    rule.MatchContract?.LegacyStructureHashes?.Count > 1 && template.Rules.Any(saved =>
                        saved?.MatchContract?.SchemaVersion == 1 && saved.MatchContract.ItemKey == rule.MatchContract.ItemKey));
                var legacy = !hasManualFields && !direct.Success && (exactFingerprint || legacyOutcome);
                if (!legacy && !hasManualFields)
                    return direct;

                var candidateMappings = _draftBuilder.BuildMappings(result.Recognition);
                ApplySavedTextDescriptionOverrides(template, candidateMappings, textDescriptionOverrides);
                try
                {
                    if (!ManualTemplateRanges.Apply(result.Recognition.Snapshot, candidateMappings, template.Rules, legacy))
                    {
                        if (direct.Success && direct.SelectedRules.Any(rule => rule?.ManualRangeFields?.Count > 0))
                            return new TemplateItemMatchResult { Template = template, Diagnostic = "无法定位当前项目的人工捕捉区域。" };
                        return direct;
                    }
                }
                catch (InvalidOperationException ex)
                {
                    return new TemplateItemMatchResult { Template = template, Diagnostic = ex.Message };
                }

                var candidateRules = BuildCurrentRules(result.Recognition, candidateMappings);
                var candidateMatch = MatchLayout(template, candidateMappings, candidateRules);
                // A changed fingerprint permits legacy ranges only when the
                // complete match required recovering a v1 conclusion outcome.
                if (legacy && !exactFingerprint && (!candidateMatch.Success ||
                    !candidateMatch.SelectedRules.Where((saved, index) =>
                        saved.MatchContract.SchemaVersion == 1 &&
                        candidateRules[index].MatchContract.LegacyStructureHashes.Skip(1)
                            .Contains(saved.MatchContract.StructureHash, StringComparer.Ordinal)).Any()))
                    return direct;
                if (candidateMatch.Success && candidateMatch.SelectedRules.Where((rule, index) =>
                    !(rule.ManualRangeFields ?? new List<string>()).SequenceEqual(candidateRules[index].ManualRangeFields)).Any())
                    return new TemplateItemMatchResult { Template = template, Diagnostic = "无法定位当前项目的人工捕捉区域。" };
                if (candidateMatch.Success) layouts.Add(template, (candidateMappings, candidateRules));
                return candidateMatch;
            });
            if (!forceDraftRules && result.Local != null && result.Local.Status != TemplateLifecycleStatus.Enabled)
                match = new ExcelCalibrationAddin.Core.Repositories.TemplateItemMatchResult { Diagnostic = "当前模板已停用或废止，禁止生成。" };
            // Fingerprints only select candidates; every generation uses verified local rules.
            result.Local = match?.Success == true ? match.Template : (forceDraftRules ? result.Local : null);
            if (match?.Success == true)
            {
                if (layouts.TryGetValue(match.Template, out var layout))
                {
                    mappings = layout.Mappings;
                    draftRules = layout.Rules;
                }
                draftRules = draftRules.Select((rule, index) => UseCurrentRuleWithSavedGenerationSettings(match.SelectedRules[index], rule)).ToList();
            }

            return new RecognitionAndDraftResult
            {
                Recognition = result.Recognition,
                Local = result.Local,
                Mappings = mappings,
                DraftRules = draftRules,
                ItemMatch = match
            };
        }

        private IReadOnlyList<MeasurementRule> BuildCurrentRules(RecognitionResult recognition, IReadOnlyList<TemplateRegionMapping> mappings)
        {
            var snapshot = recognition.Snapshot;
            var rules = _parameterResolver.Apply(snapshot, _draftBuilder.BuildDraftRules(recognition, mappings));
            _structureAnalyzer.Apply(snapshot, rules);
            rules = _parameterResolver.Apply(snapshot, rules);
            PopulateWritableCells(snapshot, rules);
            _rowMappingBuilder.Apply(snapshot, rules);
            RefreshNumericTemplateDefinitions(snapshot, rules);
            TemplateMatchEvidenceBuilder.Apply(snapshot, rules);
            return rules;
        }

        private static TemplateItemMatchResult MatchLayout(CachedTemplateRule template,
            IReadOnlyList<TemplateRegionMapping> mappings, IReadOnlyList<MeasurementRule> rules)
        {
            var numericMappings = mappings.Where(mapping => !MeasurementRuleSemantics.IsTextDescription(mapping)).ToList();
            if (numericMappings.Count != rules.Count(rule => !MeasurementRuleSemantics.IsTextDescription(rule)) ||
                numericMappings.Any(mapping => !string.IsNullOrWhiteSpace(mapping.RecognitionError)))
                return new TemplateItemMatchResult { Template = template, Diagnostic = "当前校准项未全部建立有效字段映射。" };
            return TemplateItemMatcher.Match(template, rules);
        }

        internal static void RefreshNumericTemplateDefinitions(WorkbookSnapshot snapshot, IReadOnlyList<MeasurementRule> rules)
        {
            var builder = new TemplateFieldDefinitionBuilder(new NumberFormatInterpreter());
            foreach (var rule in rules.Where(rule => rule.TargetRange != null && !MeasurementRuleSemantics.IsTextDescription(rule)))
            {
                var sheet = snapshot.Sheets.FirstOrDefault(item =>
                    string.Equals(item.Name, rule.TargetRange.SheetName, StringComparison.OrdinalIgnoreCase));
                if (sheet != null)
                    rule.TemplateDefinition = builder.Build(sheet, rule);
            }
        }

        private static void ApplySavedTextDescriptionOverrides(
            ExcelCalibrationAddin.Core.Repositories.CachedTemplateRule local,
            IReadOnlyList<TemplateRegionMapping> mappings,
            IReadOnlyDictionary<string, bool> currentOverrides = null)
        {
            if (mappings == null)
            {
                return;
            }

            var savedTextTitles = new HashSet<string>(
                (local?.Rules ?? new List<MeasurementRule>())
                    .Where(rule => rule != null && MeasurementRuleSemantics.IsTextDescription(rule))
                    .Select(rule => MeasurementRuleSemantics.TextDescriptionTitleKey(rule.FieldAlias ?? rule.FieldName))
                    .Where(key => !string.IsNullOrWhiteSpace(key)),
                StringComparer.OrdinalIgnoreCase);
            var explicitOverrides = (local?.Rules ?? new List<MeasurementRule>())
                .Where(rule => rule != null && rule.TextDescriptionOverride.HasValue)
                .GroupBy(rule => MeasurementRuleSemantics.TextDescriptionTitleKey(rule.FieldAlias ?? rule.FieldName), StringComparer.OrdinalIgnoreCase)
                .ToDictionary(group => group.Key, group => group.Last().TextDescriptionOverride.Value, StringComparer.OrdinalIgnoreCase);
            foreach (var mapping in mappings)
            {
                if (mapping == null)
                {
                    continue;
                }

                var titleKey = MeasurementRuleSemantics.TextDescriptionTitleKey(mapping.ProjectName);
                if (currentOverrides != null && currentOverrides.TryGetValue(titleKey, out var currentValue))
                {
                    mapping.IsTextDescription = currentValue;
                    mapping.TextDescriptionOverride = currentValue;
                }
                else if (explicitOverrides.TryGetValue(titleKey, out var explicitValue))
                {
                    mapping.IsTextDescription = explicitValue;
                    mapping.TextDescriptionOverride = explicitValue;
                }
                else if (savedTextTitles.Contains(titleKey))
                {
                    mapping.IsTextDescription = true;
                    mapping.TextDescriptionOverride = true;
                }
            }
        }

        private static MeasurementRule UseCurrentRuleWithSavedGenerationSettings(
            MeasurementRule savedRule,
            MeasurementRule currentLayoutRule)
        {
            var current = MeasurementRuleCloner.Clone(currentLayoutRule);
            if (savedRule == null)
            {
                return current;
            }

            current.IsEnabled = savedRule.IsEnabled;
            current.IsTextDescription = savedRule.IsTextDescription;
            current.TextDescriptionOverride = savedRule.TextDescriptionOverride;
            current.MatchContract = TemplateItemMatchContract.Clone(savedRule.MatchContract);
            current.FillMode = savedRule.FillMode;
            current.DistributionMode = savedRule.DistributionMode;
            current.PositiveDirectionOnly = savedRule.PositiveDirectionOnly;
            current.NegativeDirectionOnly = savedRule.NegativeDirectionOnly;
            current.GenerationCoefficientOverride = CloneCoefficientOverride(savedRule.GenerationCoefficientOverride);
            current.GenerationSettings = GenerationConfigurationPatch.Clone(savedRule.GenerationSettings);
            if ((savedRule.ManualStandardValues ?? new List<ManualStandardValue>()).Count > 0)
            {
                current.ManualStandardValues = (savedRule.ManualStandardValues ?? new List<ManualStandardValue>())
                    .Where(item => item != null)
                    .Select(item => new ManualStandardValue { PointIndex = item.PointIndex, Value = item.Value })
                    .ToList();
                current.FixedStandardValue = current.ManualStandardValues
                    .Where(item => item.Value.HasValue)
                    .OrderBy(item => item.PointIndex)
                    .Select(item => item.Value)
                    .FirstOrDefault();
                current.MeasurementLowerBound = savedRule.MeasurementLowerBound;
                current.MeasurementUpperBound = savedRule.MeasurementUpperBound;
            }
            return current;
        }

        private static MeasurementGenerationCoefficientOverride CloneCoefficientOverride(MeasurementGenerationCoefficientOverride value)
        {
            if (value == null)
            {
                return null;
            }

            return new MeasurementGenerationCoefficientOverride
            {
                NegativeMinimumCoefficient = value.NegativeMinimumCoefficient,
                NegativeMaximumCoefficient = value.NegativeMaximumCoefficient,
                PositiveMinimumCoefficient = value.PositiveMinimumCoefficient,
                PositiveMaximumCoefficient = value.PositiveMaximumCoefficient,
                AbsoluteMinimumCoefficient = value.AbsoluteMinimumCoefficient,
                AbsoluteMaximumCoefficient = value.AbsoluteMaximumCoefficient
            };
        }

        private static void PopulateWritableCells(WorkbookSnapshot snapshot, IReadOnlyList<MeasurementRule> rules)
        {
            if (snapshot == null || rules == null)
            {
                return;
            }

            foreach (var rule in rules.Where(item => item?.TargetRange != null))
            {
                var cells = ResolveWritableCells(snapshot, rule.TargetRange);
                if (cells.Count == 0)
                {
                    continue;
                }

                rule.WritableCells = cells;
                rule.GroupSize = cells.Count;
            }
        }

        private static List<CellAddress> ResolveWritableCells(WorkbookSnapshot snapshot, CellRange range)
        {
            var result = new List<CellAddress>();
            if (snapshot == null || range == null)
            {
                return result;
            }

            var sheet = snapshot.Sheets.FirstOrDefault(item =>
                string.Equals(item.Name, range.SheetName, StringComparison.OrdinalIgnoreCase));
            var cellLookup = sheet?.Cells.ToDictionary(cell => BuildCellKey(cell.Row, cell.Column), cell => cell);

            for (var row = range.StartRow; row <= range.EndRow; row++)
            {
                for (var column = range.StartColumn; column <= range.EndColumn; column++)
                {
                    CellMeta cell = null;
                    cellLookup?.TryGetValue(BuildCellKey(row, column), out cell);
                    if (cell?.MergeRange != null &&
                        (cell.MergeRange.StartRow != row || cell.MergeRange.StartColumn != column))
                    {
                        continue;
                    }

                    result.Add(new CellAddress { Row = row, Column = column });
                }
            }

            return result;
        }

        private static string BuildCellKey(int row, int column)
        {
            return row + ":" + column;
        }

        public GenerationWriteResult Write(IReadOnlyList<MeasurementRule> rules)
        {
            return _orchestrator.WriteGeneration(rules);
        }

        public void SetSampleDataPoints(IEnumerable<SampleDataPoint> points)
        {
            _orchestrator.SetSampleDataPoints(points);
        }

        public GenerationWriteResult Write(IReadOnlyList<MeasurementRule> rules, GenerationConfiguration generationConfiguration,
            Action verifyBeforeCommit = null)
        {
            return _orchestrator.WriteGeneration(rules, generationConfiguration, verifyBeforeCommit);
        }

        public GenerationWriteResult WriteResolved(IReadOnlyList<MeasurementRule> rules, GenerationConfiguration generationConfiguration)
        {
            return _orchestrator.WriteResolvedGeneration(rules, generationConfiguration);
        }

        public GenerationWriteResult WritePreResolved(IReadOnlyList<MeasurementRule> rules, GenerationConfiguration generationConfiguration)
        {
            return _orchestrator.WritePreResolvedGeneration(rules, generationConfiguration);
        }
    }

    public sealed class RecognitionAndDraftResult
    {
        public ExcelCalibrationAddin.Core.Repositories.TemplateItemMatchResult ItemMatch { get; set; }
        public RecognitionResult Recognition { get; set; }
        public ExcelCalibrationAddin.Core.Repositories.CachedTemplateRule Local { get; set; }
        public IReadOnlyList<MeasurementRule> DraftRules { get; set; }
        public IReadOnlyList<TemplateRegionMapping> Mappings { get; set; }
    }
}
