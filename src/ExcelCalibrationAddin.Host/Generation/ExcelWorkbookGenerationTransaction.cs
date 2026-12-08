using System;
using System.Collections.Generic;
using System.Linq;
using ExcelCalibrationAddin.Contracts;
using ExcelCalibrationAddin.Host.UseCases;

namespace ExcelCalibrationAddin.Host.Generation
{
    public sealed class ExcelWorkbookGenerationTransaction : IWorkbookWriteTransaction
    {
        private readonly GenerationRecoveryTransaction _recovery;

        public ExcelWorkbookGenerationTransaction(dynamic workbook, IEnumerable<MeasurementRule> rules,
            Action<GenerationRecoveryException> onRecoveryFailure = null)
        {
            if (workbook == null) throw new ArgumentNullException(nameof(workbook));
            var actions = new List<GenerationRestoreAction>();
            var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (var range in (rules ?? Enumerable.Empty<MeasurementRule>())
                .Where(rule => rule?.IsEnabled == true && rule.TargetRange != null).Select(rule => rule.TargetRange))
            {
                dynamic sheet = workbook.Worksheets[range.SheetName];
                for (var row = range.StartRow; row <= range.EndRow; row++)
                    for (var column = range.StartColumn; column <= range.EndColumn; column++)
                    {
                        dynamic cell = sheet.Cells[row, column];
                        if (Convert.ToBoolean(cell.MergeCells)) cell = cell.MergeArea.Cells[1, 1];
                        var key = range.SheetName + "!R" + Convert.ToInt32(cell.Row) + "C" + Convert.ToInt32(cell.Column);
                        if (!seen.Add(key)) continue;
                        // Restoring each merge anchor independently also works
                        // for mixed merged ranges and locates individual failures.
                        object original = cell.Formula;
                        dynamic capturedCell = cell;
                        actions.Add(new GenerationRestoreAction { Location = key, Restore = () => capturedCell.Formula = original });
                    }
            }
            _recovery = new GenerationRecoveryTransaction(actions, onRecoveryFailure);
        }

        public void Commit() => _recovery.Commit();
        public void Dispose() => _recovery.Dispose();
    }
}
