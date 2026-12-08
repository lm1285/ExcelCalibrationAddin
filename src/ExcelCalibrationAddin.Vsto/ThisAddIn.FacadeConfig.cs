using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Threading.Tasks;
using ExcelCalibrationAddin.Contracts;
using ExcelCalibrationAddin.Core.Models;
using ExcelCalibrationAddin.Core.Services;
using ExcelCalibrationAddin.Host.ViewModels;
using ExcelCalibrationAddin.Host.Vsto;
using ExcelCalibrationAddin.Vsto.TaskPane;
using Microsoft.Office.Tools;

namespace ExcelCalibrationAddin.Vsto
{
    public partial class ThisAddIn
    {
        private void EnsureFacade()
        {
            if (_facade != null)
            {
                return;
            }

            lock (_facadeInitializationLock)
            {
                if (_facade != null)
                {
                    return;
                }

                var loader = new ConfigurationLoader();
                var configuration = loader.Load(_configPath);
                configuration.Generation = LoadGenerationConfiguration();
                _facade = new VstoAddinFacade(configuration);
                Trace.WriteLine($"[VSTO] Facade initialized. Config={_configPath}");
            }
        }

        private GenerationConfiguration LoadGenerationConfiguration()
        {
            if (_generationConfiguration == null)
            {
                _generationConfiguration = new GenerationConfigurationStore().Load(_configPath);
            }

            return _generationConfiguration;
        }

        private static bool IsSameRange(CellRange left, CellRange right)
        {
            if (left == null || right == null)
            {
                return false;
            }

            return string.Equals(left.SheetName, right.SheetName, StringComparison.OrdinalIgnoreCase) &&
                left.StartRow == right.StartRow &&
                left.EndRow == right.EndRow &&
                left.StartColumn == right.StartColumn &&
                left.EndColumn == right.EndColumn;
        }

    }
}
