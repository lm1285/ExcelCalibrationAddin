using System;
using System.Collections.Generic;
using ExcelCalibrationAddin.Contracts;
using ExcelCalibrationAddin.Host.Generation;
using Excel = Microsoft.Office.Interop.Excel;

namespace ExcelCalibrationAddin.Vsto
{
    internal sealed class ExcelGenerationTransaction : IDisposable
    {
        private readonly ExcelWorkbookGenerationTransaction _recovery;

        public ExcelGenerationTransaction(Excel.Workbook workbook, IEnumerable<MeasurementRule> rules,
            Action<GenerationRecoveryException> onRecoveryFailure = null)
        {
            _recovery = new ExcelWorkbookGenerationTransaction(workbook, rules, onRecoveryFailure);
        }

        public void Commit()
        {
            _recovery.Commit();
        }

        public void Dispose()
        {
            _recovery.Dispose();
        }

    }
}
