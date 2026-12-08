using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Linq;
using System.Threading.Tasks;
using ExcelCalibrationAddin.Contracts;
using ExcelCalibrationAddin.Core.Models;
using ExcelCalibrationAddin.Core.Repositories;
using ExcelCalibrationAddin.Core.Services;
using ExcelCalibrationAddin.Host.Controllers;
using ExcelCalibrationAddin.Host.Generation;
using ExcelCalibrationAddin.Host.Interop;
using ExcelCalibrationAddin.Host.Services;
using ExcelCalibrationAddin.Host.UseCases;
using ExcelCalibrationAddin.Host.ViewModels;
using Newtonsoft.Json;

namespace ExcelCalibrationAddin.Host.Vsto
{
    public sealed partial class VstoAddinFacade
    {
        private readonly PluginBootstrapper _bootstrapper;
        private long? _activeSampleVersionId;
        private string _activeSampleTemplateFingerprint = string.Empty;

        public VstoAddinFacade(PluginConfiguration configuration)
        {
            _bootstrapper = new PluginBootstrapper(configuration);
        }

        public TaskPaneState Recognize(dynamic workbook, Action<int, string> progressReporter = null)
        {
            RecognitionProgress.SetReporter(progressReporter);

            try
            {
                Trace.WriteLine($"[Host] Recognize enter. Workbook={workbook?.Name}");
                AddinWorkflowController controller = CreateController(workbook, null, false);
                RecognitionAndDraftResult result = controller.RecognizeLocal();
                var mappings = result.Mappings;

                Trace.WriteLine(
                    $"[Host] Recognize exit. " +
                    $"Fields={result.Recognition.RecognizedFields.Count}, " +
                    $"Mappings={mappings.Count}");

                var state = BuildTaskPaneState(
                    result,
                    result.DraftRules,
                    HasMatchedGenerationRules(result),
                    ResolveAppliedGenerationConfiguration(result),
                    HasTemplateGenerationConfiguration(result));
                _ = new DiagnosticPackageService().AppendSummaryAsync("recognition", new
                {
                    state.WorkbookName,
                    state.ExactFingerprint,
                    state.MatchStatus,
                    rule_count = state.DraftRules?.Count ?? 0,
                    mapping_count = state.MappingItems?.Count ?? 0,
                    field_regions = state.MappingItems,
                    row_mappings = state.DraftRules?.Select(rule => new
                    {
                        name = rule?.FieldAlias ?? rule?.FieldName,
                        rows = rule?.RowMappings
                    }),
                    formulas = state.DraftRules?.Select(rule => new
                    {
                        name = rule?.FieldAlias ?? rule?.FieldName,
                        rule?.ErrorFormula
                    })
                });
                return state;
            }
            finally
            {
                RecognitionProgress.ClearReporter();
            }
        }

        public TaskPaneState RecognizeDraft(dynamic workbook, Action<int, string> progressReporter = null)
        {
            RecognitionProgress.SetReporter(progressReporter);

            try
            {
                Trace.WriteLine($"[Host] RecognizeDraft enter. Workbook={workbook?.Name}");
                var controller = CreateController(workbook, null, false);
                var result = controller.RecognizeLocal(forceDraftRules: true);
                var state = BuildTaskPaneState(
                    result,
                    result.DraftRules,
                    false,
                    ResolveCurrentGenerationConfiguration(),
                    false);
                Trace.WriteLine(
                    $"[Host] RecognizeDraft exit. Workbook={state.WorkbookName}, " +
                    $"Rules={state.DraftRules?.Count ?? 0}, Mappings={state.MappingItems?.Count ?? 0}");
                return state;
            }
            finally
            {
                RecognitionProgress.ClearReporter();
            }
        }

        public Task<TaskPaneState> GenerateFromTemplateLibraryAsync(
            dynamic workbook,
            Action<int, string> progressReporter = null,
            MeasurementGenerationOverride generationOverride = null)
        {
            RecognitionProgress.SetReporter(progressReporter);

            try
            {
                Trace.WriteLine($"[Host] GenerateFromTemplateLibrary enter. Workbook={workbook?.Name}");
                var controller = CreateController(workbook, null, false);
                var recognition = controller.RecognizeLocal();
                if (!HasMatchedGenerationRules(recognition))
                {
                    return Task.FromResult(BuildTaskPaneState(recognition, recognition.DraftRules, false));
                }

                var appliedConfiguration = ResolveAppliedGenerationConfiguration(recognition);
                var rulesToWrite = ApplyGenerationOverride(recognition.DraftRules, generationOverride);
                ConfigureActiveSampleData(controller, recognition.Recognition?.Fingerprint?.ExactFingerprint);
                var writeResult = WriteRules(workbook, rulesToWrite, appliedConfiguration,
                    recognition.Recognition?.Fingerprint?.ExactFingerprint);
                var state = BuildTaskPaneState(
                    recognition,
                    rulesToWrite,
                    true,
                    appliedConfiguration,
                    HasTemplateGenerationConfiguration(recognition));
                state.GenerationWarningMessages = writeResult?.WarningMessages ?? new List<string>();
                return Task.FromResult(state);
            }
            finally
            {
                RecognitionProgress.ClearReporter();
            }
        }

        public Task<TaskPaneState> MatchTemplateLibraryAsync(
            dynamic workbook,
            Action<int, string> progressReporter = null,
            IReadOnlyDictionary<string, bool> textDescriptionOverrides = null)
        {
            RecognitionProgress.SetReporter(progressReporter);

            try
            {
                Trace.WriteLine($"[Host] MatchTemplateLibrary enter. Workbook={workbook?.Name}");
                TaskPaneState fallbackState = null;
                foreach (var sheetName in ResolveAutomaticMatchSheetNames(workbook))
                {
                    var controller = CreateController(workbook, sheetName, false);
                    var recognition = controller.RecognizeLocal(textDescriptionOverrides);
                    var canGenerate = HasMatchedGenerationRules(recognition);
                    var state = BuildTaskPaneState(
                        recognition,
                        recognition.DraftRules,
                        canGenerate,
                        ResolveAppliedGenerationConfiguration(recognition),
                        HasTemplateGenerationConfiguration(recognition));
                    fallbackState = fallbackState ?? state;
                    Trace.WriteLine(
                        $"[Host] MatchTemplateLibrary attempt. Workbook={state.WorkbookName}, " +
                        $"Sheet={sheetName}, Fingerprint={state.ExactFingerprint}, " +
                        $"CanGenerate={state.CanGenerate}, Rules={state.DraftRules?.Count ?? 0}");
                    if (canGenerate)
                    {
                        return Task.FromResult(state);
                    }
                }

                return Task.FromResult(fallbackState ?? new TaskPaneState
                {
                    WorkbookName = Convert.ToString(workbook?.Name) ?? string.Empty
                });
            }
            finally
            {
                RecognitionProgress.ClearReporter();
            }
        }

        private IReadOnlyList<string> ResolveAutomaticMatchSheetNames(dynamic workbook)
        {
            var workbookSheetNames = new List<string>();
            foreach (var worksheet in workbook.Worksheets)
            {
                var name = Convert.ToString(worksheet.Name) ?? string.Empty;
                if (!string.IsNullOrWhiteSpace(name))
                {
                    workbookSheetNames.Add(name);
                }
            }

            var templateSheetNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var hasTemplateWithoutSheetMetadata = false;
            var enabledTemplates = _bootstrapper.LocalTemplateRuleCacheRepository.ListSavedTemplates()
                .Where(item => item != null &&
                    item.Status == TemplateLifecycleStatus.Enabled &&
                    item.Rules != null &&
                    item.Rules.Count > 0)
                .ToList();
            foreach (var template in enabledTemplates)
            {
                var names = (template.Fingerprint?.SheetNames ?? new List<string>())
                    .Concat(template.Rules
                        .Where(rule => rule?.TargetRange != null)
                        .Select(rule => rule.TargetRange.SheetName))
                    .Where(name => !string.IsNullOrWhiteSpace(name))
                    .ToList();
                hasTemplateWithoutSheetMetadata = hasTemplateWithoutSheetMetadata || names.Count == 0;
                foreach (var name in names)
                {
                    templateSheetNames.Add(name);
                }
            }

            var candidates = AutomaticMatchSheetSelector.Select(
                workbookSheetNames,
                templateSheetNames,
                enabledTemplates.Count > 0,
                hasTemplateWithoutSheetMetadata);
            Trace.WriteLine(
                $"[Host] Auto match preflight. WorkbookSheets={workbookSheetNames.Count}, " +
                $"EnabledTemplates={enabledTemplates.Count}, CandidateSheets={candidates.Count}");
            return candidates;
        }

        public GenerationWriteResult WriteRules(
            dynamic workbook,
            IReadOnlyList<MeasurementRule> rules,
            GenerationConfiguration generationConfiguration = null,
            string templateFingerprint = null)
        {
            Trace.WriteLine($"[Host] WriteRules enter. Workbook={workbook?.Name}, Rules={rules?.Count ?? 0}");
            var sheets = (rules ?? new List<MeasurementRule>()).Select(rule => rule?.TargetRange?.SheetName)
                .Where(name => !string.IsNullOrWhiteSpace(name)).Distinct(StringComparer.OrdinalIgnoreCase).ToList();
            if (sheets.Count != 1)
                throw new TemplateMatchValidationException("写入前无法确定唯一目标工作表，请重新匹配。");
            AddinWorkflowController controller = CreateController(workbook, sheets[0], false);
            RecognitionAndDraftResult recognition;
            try { recognition = controller.RecognizeLocal(BuildTextDescriptionOverrides(rules)); }
            catch (Exception exception)
            {
                throw new TemplateMatchValidationException("写入前重新识别失败：" + exception.Message, exception);
            }
            var verifiedRules = TemplateGenerationWriteGuard.ValidateAndRebase(recognition, rules);
            ConfigureActiveSampleData(controller, recognition.Recognition?.Fingerprint?.ExactFingerprint);
            var enabledRules = verifiedRules.Where(rule => rule.IsEnabled && !MeasurementRuleSemantics.IsTextDescription(rule)).ToList();
            var provider = new ExcelInteropSnapshotProvider(workbook, sheets[0], false);
            var ranges = MeasurementRuleSnapshotRangeCollector.Collect(enabledRules);
            var calculationSnapshot = provider.Capture(ranges);
            TemplateMatchEvidenceBuilder.CompleteDependencies(calculationSnapshot, provider);
            var calculation = new ExcelGenerationCalculation(calculationSnapshot);
            calculation.Calculate(workbook, false);

            var verificationStarted = false;
            GenerationWriteResult result;
            try
            {
                result = controller.Write(verifiedRules, generationConfiguration ?? ResolveAppliedGenerationConfiguration(recognition), () =>
                {
                    verificationStarted = true;
                    calculation.Calculate(workbook, true);
                    new FormulaResultVerifier().Verify(provider.Capture(ranges), enabledRules);
                    GenerationAuditSession.Current?.SetStatus("ExcelVerified");
                });
            }
            catch (Exception error) when (verificationStarted && !(error is GenerationRecoveryException))
            {
                try { calculation.Calculate(workbook, false); }
                catch (Exception recoveryError)
                {
                    throw new GenerationRecoveryException(new[] { "恢复试算前的公式结果：" + recoveryError.Message });
                }
                throw;
            }
            Trace.WriteLine("[Host] WriteRules exit.");
            return result;
        }

        private static IReadOnlyDictionary<string, bool> BuildTextDescriptionOverrides(
            IReadOnlyList<MeasurementRule> rules)
        {
            return (rules ?? new List<MeasurementRule>())
                .Where(rule => rule != null && rule.TextDescriptionOverride.HasValue)
                .Select(rule => new
                {
                    Key = MeasurementRuleSemantics.TextDescriptionTitleKey(
                        string.IsNullOrWhiteSpace(rule.FieldAlias) ? rule.FieldName : rule.FieldAlias),
                    Value = rule.TextDescriptionOverride.Value
                })
                .Where(item => !string.IsNullOrWhiteSpace(item.Key))
                .GroupBy(item => item.Key, StringComparer.OrdinalIgnoreCase)
                .ToDictionary(group => group.Key, group => group.Last().Value, StringComparer.OrdinalIgnoreCase);
        }

        public SampleDataCaptureResult SaveSampleData(dynamic workbook, string templateFingerprint, IReadOnlyList<MeasurementRule> rules, ISet<string> selectedNames = null)
        {
            if (workbook == null) throw new InvalidOperationException("请先打开一个工作 Excel。");
            var provider = new ExcelInteropSnapshotProvider(workbook);
            var result = _bootstrapper.CreateSampleDataUseCase(provider).CaptureAndSave(templateFingerprint, rules, selectedNames);
            Trace.WriteLine($"[Host] Sample data saved. Fingerprint={templateFingerprint}, Items={result.SavedItemCount}, Skipped={result.SkippedItems.Count}");
            return result;
        }

        public IReadOnlyList<SampleDataVersion> ListSampleDataVersions(string templateFingerprint) => _bootstrapper.LocalTemplateRuleCacheRepository.ListSampleDataVersions(templateFingerprint);
        public bool DeleteSampleDataVersion(long versionId)
        {
            var deleted = _bootstrapper.LocalTemplateRuleCacheRepository.DeleteSampleDataVersion(versionId);
            if (deleted && _activeSampleVersionId == versionId)
            {
                _activeSampleVersionId = null;
            }
            return deleted;
        }
        public long? ActiveSampleVersionId => _activeSampleVersionId;

        public bool SelectSampleDataVersion(string templateFingerprint, long? versionId)
        {
            if (!versionId.HasValue)
            {
                _activeSampleVersionId = null;
                _activeSampleTemplateFingerprint = templateFingerprint ?? string.Empty;
                return true;
            }

            var version = _bootstrapper.LocalTemplateRuleCacheRepository.GetSampleDataVersion(versionId.Value);
            if (version == null || !string.Equals(
                version.TemplateFingerprint,
                templateFingerprint,
                StringComparison.Ordinal))
            {
                return false;
            }

            _activeSampleVersionId = version.Id;
            _activeSampleTemplateFingerprint = version.TemplateFingerprint;
            return true;
        }

        private void ConfigureActiveSampleData(AddinWorkflowController controller, string templateFingerprint)
        {
            if (controller == null || !_activeSampleVersionId.HasValue ||
                !string.Equals(_activeSampleTemplateFingerprint, templateFingerprint, StringComparison.Ordinal))
            {
                controller?.SetSampleDataPoints(null);
                return;
            }

            var version = _bootstrapper.LocalTemplateRuleCacheRepository.GetSampleDataVersion(_activeSampleVersionId.Value);
            controller.SetSampleDataPoints((version?.Items ?? new List<TemplateSampleData>())
                .Where(item => item != null)
                .SelectMany(item => (item.Points ?? new List<SampleDataPoint>())
                    .Where(point => point != null)
                    .Select(point =>
                    {
                        point.CalibrationItemName = item.CalibrationItemName;
                        return point;
                    })));
        }

        public GenerationWriteResult WritePreResolvedRules(
            dynamic workbook,
            IReadOnlyList<MeasurementRule> rules,
            GenerationConfiguration generationConfiguration,
            string templateFingerprint = null)
        {
            Trace.WriteLine($"[Host] WritePreResolvedRules enter. Workbook={workbook?.Name}, Rules={rules?.Count ?? 0}");
            var result = WriteRules(workbook, rules, generationConfiguration, templateFingerprint);
            Trace.WriteLine("[Host] WritePreResolvedRules exit.");
            return result;
        }

        public void VerifyFormulaResults(dynamic workbook, IReadOnlyList<MeasurementRule> rules)
        {
            var formulaRules = (rules ?? new List<MeasurementRule>())
                .Where(rule => rule?.IsEnabled == true)
                .ToList();
            if (formulaRules.Count == 0)
            {
                return;
            }

            var verificationRanges = MeasurementRuleSnapshotRangeCollector.Collect(formulaRules);
            var snapshot = new ExcelInteropSnapshotProvider(workbook, calculateBeforeCapture: false).Capture(verificationRanges);
            new FormulaResultVerifier().Verify(snapshot, formulaRules);
        }

        public TemplateSaveResult SaveTemplate(
            string templateName,
            TemplateFingerprint fingerprint,
            IReadOnlyList<MeasurementRule> rules,
            GenerationConfiguration generationConfiguration = null,
            bool createNew = false,
            TemplateDirectoryMetadata directoryMetadata = null,
            string targetTemplateId = null)
        {
            Trace.WriteLine($"[Host] SaveTemplate enter. Name={templateName}, Rules={rules?.Count ?? 0}");
            return _bootstrapper.TemplateSaveService.Save(
                templateName,
                fingerprint,
                rules,
                generationConfiguration,
                createNew,
                directoryMetadata,
                targetTemplateId);
        }

        public IReadOnlyList<SavedTemplateInfo> ListSavedTemplates()
        {
            return _bootstrapper.LocalTemplateRuleCacheRepository.ListSavedTemplates()
                .Select(item => new SavedTemplateInfo
                {
                    TemplateId = item.TemplateId,
                    TemplateName = item.TemplateName,
                    DirectoryMetadata = item.DirectoryMetadata,
                    ExactFingerprint = item.ExactFingerprint,
                    RuleCount = item.Rules?.Count ?? 0,
                    Version = item.Version,
                    DeletedAt = item.DeletedAt,
                    UpdatedAt = item.UpdatedAt,
                    Status = item.Status,
                    HasGenerationConfigurationOverride = item.GenerationConfiguration != null
                })
                .ToList();
        }

        public TaskPaneState BuildSavedTemplateEditorState(string exactFingerprint, string templateId = null)
        {
            var template = string.IsNullOrWhiteSpace(templateId)
                ? _bootstrapper.LocalTemplateRuleCacheRepository.FindByExactFingerprint(exactFingerprint)
                : _bootstrapper.LocalTemplateRuleCacheRepository.FindByTemplateId(templateId);
            if (template == null)
            {
                return null;
            }

            var rules = template.Rules ?? new List<MeasurementRule>();
            var fingerprint = template.Fingerprint ?? new TemplateFingerprint();
            fingerprint.ExactFingerprint = string.IsNullOrWhiteSpace(fingerprint.ExactFingerprint)
                ? template.ExactFingerprint
                : fingerprint.ExactFingerprint;
            return new TaskPaneState
            {
                WorkbookName = string.Empty,
                ExactFingerprint = template.ExactFingerprint,
                TemplateId = template.TemplateId,
                TemplateName = template.TemplateName,
                TemplateStatus = "Matched",
                TemplateDetail = "已从模板库加载，可直接编辑",
                MatchStatus = "Normal",
                MatchStatusDetail = "模板库编辑模式",
                LocalTemplateStatus = template.Status,
                LocalTemplateStatusDetail = $"本地模板状态: {TranslateTemplateStatus(template.Status)}",
                Fingerprint = fingerprint,
                AppliedGenerationConfiguration = template.GenerationConfiguration,
                UsesTemplateGenerationConfiguration = template.GenerationConfiguration != null,
                IsFeatureBlocked = false,
                CanGenerate = rules.Any(rule => rule?.IsEnabled == true && !MeasurementRuleSemantics.IsTextDescription(rule)) &&
                    !rules.Any(rule => rule != null &&
                        !MeasurementRuleSemantics.IsTextDescription(rule) &&
                        !string.IsNullOrWhiteSpace(rule.RecognitionError)),
                MappingItems = BuildMappingsFromRules(rules),
                DraftRules = rules
            };
        }

        private static IReadOnlyList<TemplateRegionMapping> BuildMappingsFromRules(IEnumerable<MeasurementRule> rules)
        {
            return (rules ?? Enumerable.Empty<MeasurementRule>())
                .Where(rule => rule != null)
                .Select(rule => new TemplateRegionMapping
                {
                    ProjectName = string.IsNullOrWhiteSpace(rule.FieldAlias) ? rule.FieldName : rule.FieldAlias,
                    ManualRangeFields = rule.ManualRangeFields?.ToList() ?? new List<string>(),
                    ManualSectionAnchor = CloneSavedTemplateRange(rule.ManualSectionAnchor),
                    IsTextDescription = MeasurementRuleSemantics.IsTextDescription(rule),
                    TextDescriptionOverride = rule.TextDescriptionOverride,
                    SectionRange = CloneSavedTemplateRange(rule.TemplateDefinition?.SectionRange),
                    SetpointValueRange = CloneSavedTemplateRange(rule.SetpointSource?.Range),
                    StandardValueRange = CloneSavedTemplateRange(rule.StandardValueSource?.Range),
                    MeasurementValueRange = CloneSavedTemplateRange(rule.TargetRange),
                    AverageValueRange = CloneSavedTemplateRange(rule.AverageSource?.Range),
                    ErrorValueRange = CloneSavedTemplateRange(rule.ErrorSource?.Range),
                    TechnicalRequirementRange = CloneSavedTemplateRange(rule.MpeSource?.Range),
                    RangeValueRange = CloneSavedTemplateRange(rule.RangeSource?.Range),
                    UncertaintyRange = CloneSavedTemplateRange(rule.UncertaintySource?.Range),
                    ResultRange = CloneSavedTemplateRange(rule.ResultSource?.Range),
                    AdditionalJudgementConstraints = MeasurementRuleCloner.CloneJudgementConstraints(rule.AdditionalJudgementConstraints),
                    RecognitionError = rule.RecognitionError
                })
                .ToList();
        }

        private static CellRange CloneSavedTemplateRange(CellRange range)
        {
            return range == null ? null : new CellRange
            {
                SheetName = range.SheetName,
                StartRow = range.StartRow,
                EndRow = range.EndRow,
                StartColumn = range.StartColumn,
                EndColumn = range.EndColumn
            };
        }

        public bool UpdateSavedTemplateStatus(string exactFingerprint, TemplateLifecycleStatus status)
        {
            return _bootstrapper.LocalTemplateRuleCacheRepository.UpdateTemplateStatus(exactFingerprint, status);
        }

        public bool DeleteSavedTemplate(string exactFingerprint)
        {
            return _bootstrapper.LocalTemplateRuleCacheRepository.DeleteTemplate(exactFingerprint);
        }

        public IReadOnlyList<FormulaRuleDefinition> ListFormulaRuleDefinitions()
        {
            return _bootstrapper.LocalTemplateRuleCacheRepository.ListFormulaRuleDefinitions();
        }

        public void SaveFormulaRuleDefinition(FormulaRuleDefinition definition)
        {
            _bootstrapper.LocalTemplateRuleCacheRepository.SaveFormulaRuleDefinition(definition);
        }

        public bool ExportDiagnostics(string outputPath, TaskPaneState state)
        {
            var input = new DiagnosticPackageInput
            {
                WorkbookName = state?.WorkbookName ?? string.Empty,
                TemplateName = state?.TemplateName ?? string.Empty,
                Fingerprint = state?.ExactFingerprint ?? string.Empty,
                MatchResultJson = JsonConvert.SerializeObject(new
                {
                    state?.MatchStatus,
                    state?.MatchStatusDetail,
                    state?.TemplateStatus,
                    state?.TemplateDetail,
                    state?.LocalTemplateStatus,
                    state?.LocalTemplateStatusDetail
                }, Formatting.Indented),
                RecognitionResultJson = JsonConvert.SerializeObject(new
                {
                    fields = state?.RecognizedFields ?? new List<RecognizedField>(),
                    mappings = state?.MappingItems ?? new List<TemplateRegionMapping>(),
                    rules = (state?.DraftRules ?? new List<MeasurementRule>()).Select(rule => new
                    {
                        name = rule?.FieldAlias ?? rule?.FieldName,
                        rule?.RowMappings,
                        rule?.ErrorFormula,
                        requirement_pattern = rule?.MpeSource?.ValuePattern
                    })
                }, Formatting.Indented),
                SummaryJson = JsonConvert.SerializeObject(new
                {
                    state?.WorkbookName,
                    state?.ExactFingerprint,
                    state?.DraftRuleStatusDetail,
                    rule_count = state?.DraftRules?.Count ?? 0,
                    mapping_count = state?.MappingItems?.Count ?? 0,
                    field_regions = state?.MappingItems,
                    row_mapping_status = state?.DraftRules?.Select(rule => new
                    {
                        name = rule?.FieldAlias ?? rule?.FieldName,
                        total = rule?.RowMappings?.Count ?? 0,
                        complete = rule?.RowMappings?.Count(item => item?.IsComplete == true) ?? 0
                    }),
                    formula_status = state?.DraftRules?.Select(rule => new
                    {
                        name = rule?.FieldAlias ?? rule?.FieldName,
                        error = rule?.ErrorFormula?.HasFormula == true,
                        requirement = rule?.ErrorFormula?.TechnicalRequirementFormulaResolved == true,
                        result = rule?.ErrorFormula?.ResultFormulaResolved == true
                    }),
                    state?.LocalTemplateStatus
                }, Formatting.Indented)
            };
            new DiagnosticPackageService().Export(outputPath, input);
            return true;
        }

        public GenerationConfiguration GetSavedTemplateGenerationConfiguration(string exactFingerprint)
        {
            var template = _bootstrapper.LocalTemplateRuleCacheRepository.FindByExactFingerprint(exactFingerprint);
            return template?.GenerationConfiguration;
        }

        public bool UpdateSavedTemplateGenerationConfiguration(string exactFingerprint, GenerationConfiguration generationConfiguration)
        {
            return _bootstrapper.LocalTemplateRuleCacheRepository.UpdateTemplateGenerationConfiguration(exactFingerprint, generationConfiguration);
        }

    }
}
