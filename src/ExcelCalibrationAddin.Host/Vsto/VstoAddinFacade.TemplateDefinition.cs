using System;
using System.Collections.Generic;
using System.Linq;
using ExcelCalibrationAddin.Contracts;
using ExcelCalibrationAddin.Core.Services;
using ExcelCalibrationAddin.Host.Controllers;
using ExcelCalibrationAddin.Host.Generation;
using ExcelCalibrationAddin.Host.Interop;
using ExcelCalibrationAddin.Host.Recognition;
using ExcelCalibrationAddin.Host.Services;
using ExcelCalibrationAddin.Host.UseCases;

namespace ExcelCalibrationAddin.Host.Vsto
{
    public sealed partial class VstoAddinFacade
    {
        public IReadOnlyList<MeasurementRule> PrepareRulesForTemplateSave(
            dynamic workbook,
            IReadOnlyList<MeasurementRule> rules, string expectedWorkbookFingerprint = null)
        {
            if (workbook == null && string.IsNullOrEmpty(expectedWorkbookFingerprint))
                return (rules ?? new List<MeasurementRule>()).Select(MeasurementRuleCloner.Clone).ToList();
            var provider = workbook == null ? null : new ExcelInteropSnapshotProvider(workbook);
            return PrepareRulesForTemplateSaveSnapshot(provider, rules, expectedWorkbookFingerprint);
        }

        public static IReadOnlyList<MeasurementRule> PrepareRulesForTemplateSaveSnapshot(
            IWorkbookSnapshotProvider provider, IReadOnlyList<MeasurementRule> rules, string expectedWorkbookFingerprint = null)
        {
            var prepared = (rules ?? new List<MeasurementRule>())
                .Where(rule => rule != null)
                .Select(MeasurementRuleCloner.Clone)
                .ToList();
            var snapshot = provider?.Capture();
            if (!string.IsNullOrEmpty(expectedWorkbookFingerprint) &&
                (snapshot == null || !string.Equals(new TemplateFingerprintBuilder().Build(snapshot).ExactFingerprint,
                    expectedWorkbookFingerprint, StringComparison.Ordinal)))
                throw new InvalidOperationException("请打开该模板对应的工作簿并切换到目标工作表，再保存人工捕捉区域。");
            if (snapshot == null || prepared.Count == 0) return prepared;

            TemplateMatchEvidenceBuilder.CompleteDependencies(snapshot, provider);
            var structureAnalyzer = new MeasurementRuleStructureAnalyzer();
            var rowMappingBuilder = new RowMappingBuilder();
            foreach (var rule in prepared)
            {
                var sheetName = rule.TargetRange?.SheetName;
                var sheet = snapshot.Sheets.FirstOrDefault(item =>
                    string.Equals(item.Name, sheetName, StringComparison.OrdinalIgnoreCase));
                if (sheet == null) continue;
                var writableResolution = WritableCellResolver.Resolve(snapshot, rule.TargetRange);
                rule.WritableCells = writableResolution.Cells;
                rule.GroupSize = writableResolution.Cells.Count;
                rule.ErrorFormula = null;
                structureAnalyzer.Apply(snapshot, new[] { rule });
                rowMappingBuilder.Apply(snapshot, new[] { rule });
            }

            AddinWorkflowController.RefreshNumericTemplateDefinitions(snapshot, prepared);
            TemplateMatchEvidenceBuilder.Apply(snapshot, prepared);
            return prepared;
        }
    }
}
