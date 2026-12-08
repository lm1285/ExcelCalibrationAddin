using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Linq;
using ExcelCalibrationAddin.Contracts;
using ExcelCalibrationAddin.Core.Models;
using ExcelCalibrationAddin.Core.Services;
using ExcelCalibrationAddin.Host.Generation;
using ExcelCalibrationAddin.Host.Interop;
using ExcelCalibrationAddin.Host.Recognition;
using ExcelCalibrationAddin.Host.Services;
using ExcelCalibrationAddin.Host.UseCases;

public static class ExcelConfirmedRequirementsProbe
{
    private static CellRange R(string sheet, int firstRow, int lastRow, int firstColumn, int lastColumn)
    { return new CellRange { SheetName = sheet, StartRow = firstRow, EndRow = lastRow, StartColumn = firstColumn, EndColumn = lastColumn }; }
    private static ParameterSource S(string sheet, int row, int firstColumn, int lastColumn)
    { return new ParameterSource { Range = R(sheet, row, row, firstColumn, lastColumn) }; }
    private static void Require(bool condition, string message) { if (!condition) throw new Exception(message); }
    private static void Calculate(dynamic workbook)
    {
        workbook.Application.CalculateFull();
        var timer = Stopwatch.StartNew();
        while (Convert.ToInt32(workbook.Application.CalculationState) != 0)
        { if (timer.Elapsed.TotalSeconds > 30) throw new Exception("Excel calculation timeout"); System.Threading.Thread.Sleep(20); }
    }
    public static string Fourier(object workbookObject, string auditDirectory)
    {
        dynamic workbook = workbookObject;
        const string sheet = "原始记录";
        var rule = new MeasurementRule { FieldName = "二、波数示值误差及重复性", TargetRange = R(sheet, 5, 7, 9, 33),
            StandardValueSource = S(sheet, 4, 9, 33), AverageSource = S(sheet, 8, 9, 33),
            ErrorSource = S(sheet, 9, 9, 33), MpeSource = S(sheet, 11, 9, 33), ResultSource = S(sheet, 12, 9, 33),
            FormatRule = new FormatRule { DecimalPlaces = 2 },
            AdditionalJudgementConstraints = new List<MeasurementJudgementConstraint> { new MeasurementJudgementConstraint {
                Name = "波数重复性", ErrorSource = S(sheet, 10, 9, 33), MpeSource = S(sheet, 14, 9, 33), ResultSource = S(sheet, 15, 9, 33) } } };
        var provider = new ExcelInteropSnapshotProvider(workbookObject, sheet);
        var ranges = new[] { R(sheet, 4, 15, 9, 33) };
        WorkbookSnapshot snapshot = provider.Capture(ranges);
        new MeasurementRuleStructureAnalyzer().Apply(snapshot, new[] { rule });
        rule = new MeasurementRuleParameterResolver().Apply(snapshot, new[] { rule }).Single();
        rule.WritableCells = WritableCellResolver.Resolve(snapshot, rule.TargetRange).Cells.ToList();
        rule.RowMappings = new RowMappingBuilder().Build(snapshot, rule);
        Require(rule.RowMappings.Count == 5 && rule.RowMappings.All(mapping => mapping.IsComplete), "Fourier mappings failed: " + rule.RowMappings.Count + " / " +
            string.Join("; ", rule.RowMappings.Select(mapping => mapping.StatusMessage)));
        var useCase = new GenerateMeasurementUseCase(c => new MeasurementValueGenerator(c, new Random(211)),
            new GenerationConfiguration(), new ExcelInteropWriter(workbookObject), provider, new MeasurementRuleParameterResolver());
        using (var audit = new GenerationAuditSession(Convert.ToString(workbook.Name), "probe", auditDirectory))
        using (var transaction = new ExcelWorkbookGenerationTransaction(workbookObject, new[] { rule }))
        {
            useCase.WritePreResolved(new[] { rule });
            Calculate(workbook);
            new FormulaResultVerifier().Verify(provider.Capture(ranges), new[] { rule });
            dynamic worksheet = workbook.Worksheets[sheet];
            for (var point = 0; point < 5; point++)
            {
                var column = 9 + point * 5;
                Require(Convert.ToString(worksheet.Cells[12, column].Value2) == "P", "Fourier indication failed");
                Require(Convert.ToString(worksheet.Cells[15, column].Value2) == "P", "Fourier repeatability failed");
            }
            audit.SetStatus("ExcelVerified");
            transaction.Commit();
            audit.SetStatus("Committed");
        }
        return "PASS: Fourier 5 logical points / 15 measurements / 10 Excel conclusions";
    }

    public static string DirectLimitAndRecovery(object workbookObject)
    {
        dynamic workbook = workbookObject;
        dynamic sheet = workbook.Worksheets.Add();
        sheet.Name = "限值与恢复探针";
        string sheetName = sheet.Name;
        sheet.Range["C5:D5"].Merge();
        sheet.Range["C5"].Value2 = 123.456;
        sheet.Range["C5"].NumberFormat = "0.00";
        double originalValue = Convert.ToDouble(sheet.Range["C5"].Value2);
        sheet.Range["E5"].Formula = "=2+3";
        sheet.Range["F5"].Value2 = 50d;
        sheet.Range["G5"].Formula = "=IF(C5<F5,\"P\",\"F\")";
        var rule = new MeasurementRule { FieldName = "无标准直接限值", TargetRange = R(sheetName, 5, 5, 3, 3),
            MpeSource = S(sheetName, 5, 6, 6), ResultSource = S(sheetName, 5, 7, 7),
            RequirementOperator = TechnicalRequirementOperator.LessThan, FixedMpe = 50,
            FormatRule = new FormatRule { DecimalPlaces = 2 } };
        var provider = new ExcelInteropSnapshotProvider(workbookObject, sheetName);
        var useCase = new GenerateMeasurementUseCase(c => new MeasurementValueGenerator(c, new Random(7)),
            new GenerationConfiguration(), new ExcelInteropWriter(workbookObject), provider, new MeasurementRuleParameterResolver());
        using (var transaction = new ExcelWorkbookGenerationTransaction(workbookObject, new[] { rule }))
        {
            useCase.WritePreResolved(new[] { rule });
            Calculate(workbook);
            Require(Math.Abs(Convert.ToDouble(sheet.Range["C5"].Value2) - 10d) < 1e-10, "Direct target is not 10");
            new FormulaResultVerifier().Verify(provider.Capture(new[] { R(sheetName, 5, 5, 3, 7) }), new[] { rule });
            // Force a fresh failing formula limit and prove rollback rather than cached pass.
            sheet.Range["F5"].Formula = "=1/0";
            Calculate(workbook);
            bool rejected = false;
            try { new FormulaResultVerifier().Verify(provider.Capture(new[] { R(sheetName, 5, 5, 3, 7) }), new[] { rule }); }
            catch (InvalidOperationException) { rejected = true; }
            Require(rejected, "Formula error limit was not rejected");
        }
        Require(Math.Abs(Convert.ToDouble(sheet.Range["C5"].Value2) - originalValue) < 1e-10, "Merged anchor not restored: " + Convert.ToString(sheet.Range["C5"].Value2));
        var restoreRule = new MeasurementRule { TargetRange = R(sheetName, 5, 5, 3, 5) };
        using (var transaction = new ExcelWorkbookGenerationTransaction(workbookObject, new[] { restoreRule }))
        { sheet.Range["C5"].Value2 = 8d; sheet.Range["E5"].Value2 = 9d; }
        Require(Convert.ToString(sheet.Range["E5"].Formula) == "=2+3", "Formula not restored");
        Require(Math.Abs(Convert.ToDouble(sheet.Range["C5"].Value2) - originalValue) < 1e-10, "Mixed range not restored");
        return "PASS: direct limit / current formula error rejection / mixed merged anchors and formula rollback";
    }

    public static string PrecisionAndLowerLimit(object workbookObject)
    {
        dynamic workbook = workbookObject;
        dynamic sheet = workbook.Worksheets.Add();
        sheet.Name = "精度探针";
        string name = sheet.Name;
        var formats = new[] { "0", "0.000", "0.0%", "0.00E+00", "0.00" };
        var limits = new[] { 51d, 50.123d, 0.05d, 0.00617d, 50d };
        var expected = new[] { 10d, 10.025d, 0.01d, 0.00123d, 55d };
        var provider = new ExcelInteropSnapshotProvider(workbookObject, name);
        var useCase = new GenerateMeasurementUseCase(c => new MeasurementValueGenerator(c, new Random(17)),
            new GenerationConfiguration(), new ExcelInteropWriter(workbookObject), provider, new MeasurementRuleParameterResolver());
        for (int index = 0; index < formats.Length; index++)
        {
            var row = index + 5;
            try { sheet.Cells[row, 3].NumberFormat = formats[index]; }
            catch (Exception error) { throw new Exception("Target NumberFormat " + formats[index] + " / " + name, error); }
            // Scientific notation needs a current magnitude or explicit business magnitude.
            sheet.Cells[row, 3].Value2 = expected[index];
            sheet.Cells[row, 6].Value2 = limits[index];
            try { sheet.Cells[row, 6].NumberFormat = index == 2 ? "0.000%" : "0.00000000"; }
            catch (Exception error) { throw new Exception("Limit NumberFormat index=" + index, error); }
            sheet.Cells[row, 7].Formula = "=IF(C" + row + (index == 4 ? ">" : "<") + "F" + row + ",\"P\",\"F\")";
            var rule = new MeasurementRule { FieldName = formats[index], TargetRange = R(name, row, row, 3, 3),
                MpeSource = S(name, row, 6, 6), ResultSource = S(name, row, 7, 7), FixedMpe = limits[index],
                RequirementOperator = index == 4 ? TechnicalRequirementOperator.GreaterThan : TechnicalRequirementOperator.LessThan };
            useCase.WritePreResolved(new[] { rule });
            Calculate(workbook);
            Require(Math.Abs(Convert.ToDouble(sheet.Cells[row, 3].Value2) - expected[index]) < 1e-10, "Precision mismatch: " + formats[index]);
            new FormulaResultVerifier().Verify(provider.Capture(new[] { R(name, row, row, 3, 7) }), new[] { rule });
        }
        // A newly inserted sheet uses General by default; retain it. Chinese
        // Excel can reject assigning the English General token through COM.
        var unknown = new MeasurementRule { TargetRange = R(name, 12, 12, 3, 3), FixedMpe = 50,
            RequirementOperator = TechnicalRequirementOperator.LessThan,
            FormatRule = new FormatRule { RawNumberFormat = "0.0", DecimalPlaces = 1 } };
        bool rejected = false;
        try { useCase.WritePreResolved(new[] { unknown }); } catch (InvalidOperationException) { rejected = true; }
        Require(rejected, "General reused old one-place precision");

        sheet.Range["C15"].NumberFormat = "0";
        sheet.Range["D15:E15"].Merge();
        sheet.Range["D15:E15"].NumberFormat = "0.000";
        sheet.Range["C15"].Value2 = 10.9d;
        sheet.Range["D15"].Value2 = 10.9d;
        string integerFormat = sheet.Range["C15"].NumberFormatLocal;
        string decimalFormat = sheet.Range["D15"].NumberFormatLocal;
        sheet.Range["F15"].Formula = "=ABS(C15-10)+ABS(D15-10.025)";
        var mixed = new MeasurementRule { TargetRange = R(name, 15, 15, 3, 5), FixedMpe = 50.123d,
            RequirementOperator = TechnicalRequirementOperator.LessThan,
            FormatRule = new FormatRule { DecimalPlaces = 1, DecimalPlacesExplicitlyConfigured = true } };
        useCase.WritePreResolved(new[] { mixed });
        Calculate(workbook);
        Require(sheet.Range["C15"].Value2 is double && sheet.Range["D15"].Value2 is double,
            "Mixed-format target values are not numeric");
        double formulaError = (double)sheet.Range["F15"].Value2;
        Require(Math.Abs(formulaError) < 1e-12, string.Format(
            "Formula received hidden decimals or wrong precision: integer={0:R}, decimal={1:R}, error={2:R}",
            (double)sheet.Range["C15"].Value2, (double)sheet.Range["D15"].Value2, formulaError));
        Require((string)sheet.Range["C15"].NumberFormatLocal == integerFormat &&
            (string)sheet.Range["D15"].NumberFormatLocal == decimalFormat && (bool)sheet.Range["D15:E15"].MergeCells,
            "Mixed number formats or merge changed during generation");
        return "PASS: integer / decimal / percentage / scientific / lower-limit 55 / General rejection / mixed and merged target format preservation";
    }

    public static string FaultInjection(object workbookObject)
    {
        dynamic workbook = workbookObject;
        dynamic sheet = workbook.Worksheets.Add();
        sheet.Name = "故障注入探针";
        string name = sheet.Name;
        sheet.Cells[5, 3].Value2 = 10d;
        sheet.Cells[5, 5].Formula = "=2+3";
        var rule = new MeasurementRule { TargetRange = R(name, 5, 5, 3, 5) };
        try
        {
            using (var transaction = new ExcelWorkbookGenerationTransaction(workbookObject, new[] { rule }))
            { sheet.Cells[5, 3].Value2 = 77d; throw new OperationCanceledException("probe cancellation"); }
        }
        catch (OperationCanceledException) { }
        Require(Convert.ToDouble(sheet.Cells[5, 3].Value2) == 10d, "Cancellation did not restore");
        var blocked = false;
        var transactionWithFault = new ExcelWorkbookGenerationTransaction(workbookObject, new[] { rule }, failure => blocked = true);
        sheet.Cells[5, 3].Value2 = 88d;
        sheet.Cells[5, 5].Value2 = 99d;
        sheet.Protect("probe-only");
        try
        {
            bool rejected = false;
            try { transactionWithFault.Dispose(); }
            catch (GenerationRecoveryException failure)
            {
                rejected = failure.FailedLocations.Any(location => location.Contains("R5C3")) &&
                    failure.FailedLocations.Any(location => location.Contains("R5C5"));
            }
            Require(blocked && rejected, "Recovery failure did not identify each cell and invoke blocking callback");
        }
        finally { sheet.Unprotect("probe-only"); }
        sheet.Cells[5, 3].Value2 = 10d;
        sheet.Cells[5, 5].Formula = "=2+3";
        return "PASS: cancellation rollback / protected-sheet COM recovery failures / exact locations / blocking callback";
    }
}
