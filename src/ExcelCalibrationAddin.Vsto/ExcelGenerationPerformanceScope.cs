using System;
using ExcelCalibrationAddin.Host.Generation;
using Excel = Microsoft.Office.Interop.Excel;

namespace ExcelCalibrationAddin.Vsto
{
    internal sealed class ExcelGenerationPerformanceScope : IDisposable
    {
        private readonly Excel.Application _application;
        private readonly bool _screenUpdating;
        private readonly bool _enableEvents;
        private readonly bool _displayAlerts;
        private readonly Excel.XlCalculation _calculation;
        private bool _disposed;
        private readonly GenerationRecoveryTransaction _recovery;

        public ExcelGenerationPerformanceScope(Excel.Application application, Action<GenerationRecoveryException> onRecoveryFailure = null)
        {
            _application = application;
            if (_application == null)
            {
                return;
            }

            _screenUpdating = _application.ScreenUpdating;
            _enableEvents = _application.EnableEvents;
            _displayAlerts = _application.DisplayAlerts;
            _calculation = _application.Calculation;
            CalculationWasAutomatic = _calculation == Excel.XlCalculation.xlCalculationAutomatic;
            _recovery = new GenerationRecoveryTransaction(new[] {
                new GenerationRestoreAction { Location = "Excel.Application.EnableEvents", Restore = () => _application.EnableEvents = _enableEvents },
                new GenerationRestoreAction { Location = "Excel.Application.ScreenUpdating", Restore = () => _application.ScreenUpdating = _screenUpdating },
                new GenerationRestoreAction { Location = "Excel.Application.DisplayAlerts", Restore = () => _application.DisplayAlerts = _displayAlerts },
                new GenerationRestoreAction { Location = "Excel.Application.Calculation", Restore = () => _application.Calculation = _calculation }
            }, onRecoveryFailure);
            try
            {
                _application.EnableEvents = false;
                _application.ScreenUpdating = false;
                _application.DisplayAlerts = false;
                _application.Calculation = Excel.XlCalculation.xlCalculationManual;
            }
            catch { _recovery.Dispose(); throw; }
        }

        public bool CalculationWasAutomatic { get; }

        public void Dispose()
        {
            if (_disposed || _application == null)
            {
                return;
            }

            _disposed = true;
            _recovery.Dispose();
        }

    }
}
