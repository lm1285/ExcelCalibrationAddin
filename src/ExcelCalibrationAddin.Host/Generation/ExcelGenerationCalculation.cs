using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Linq;
using System.Runtime.InteropServices;
using ExcelCalibrationAddin.Contracts;
using ExcelCalibrationAddin.Host.Services;

namespace ExcelCalibrationAddin.Host.Generation
{
    internal sealed class ExcelGenerationCalculation
    {
        private static readonly TimeSpan CalculationBudget = TimeSpan.FromSeconds(30);
        private readonly List<(string Sheet, CellMeta Cell)> _formulas = new List<(string, CellMeta)>();

        internal ExcelGenerationCalculation(WorkbookSnapshot snapshot)
        {
            if (!string.IsNullOrWhiteSpace(snapshot.MatchEvidenceDiagnostic))
                throw new InvalidOperationException(snapshot.MatchEvidenceDiagnostic);

            var sheets = snapshot.Sheets.ToDictionary(sheet => sheet.Name,
                sheet => sheet.Cells.ToDictionary(cell => (cell.Row, cell.Column)), StringComparer.OrdinalIgnoreCase);
            var finished = new HashSet<(string, int, int)>();
            var active = new HashSet<(string, int, int)>();
            foreach (var sheet in sheets)
                foreach (var cell in sheet.Value.Values.Where(cell => !string.IsNullOrWhiteSpace(cell.Formula)))
                    Visit(sheet.Key, cell, 0);

            void Visit(string sheet, CellMeta cell, int depth)
            {
                if (string.IsNullOrWhiteSpace(cell.Formula)) return;
                var key = (sheet.ToUpperInvariant(), cell.Row, cell.Column);
                if (finished.Contains(key)) return;
                if (depth > TemplateMatchEvidenceBuilder.MaxDepth || !active.Add(key))
                    throw new InvalidOperationException($"公式依赖循环或超出深度上限：{sheet}!R{cell.Row}C{cell.Column}。");

                foreach (var reference in TemplateMatchEvidenceBuilder.GetEvidenceReferences(sheet, cell))
                {
                    var range = reference.Range;
                    var size = (long)(range.EndRow - range.StartRow + 1) * (range.EndColumn - range.StartColumn + 1);
                    if (size > TemplateMatchEvidenceBuilder.MaxReferenceCells)
                        throw new InvalidOperationException("公式依赖区域超限：" + range);
                    if (!sheets.TryGetValue(range.SheetName, out var cells))
                        throw new InvalidOperationException("公式依赖工作表未读取：" + range.SheetName);
                    for (var row = range.StartRow; row <= range.EndRow; row++)
                        for (var column = range.StartColumn; column <= range.EndColumn; column++)
                        {
                            if (!cells.TryGetValue((row, column), out var dependency))
                                throw new InvalidOperationException($"公式依赖未读取：{range.SheetName}!R{row}C{column}。");
                            Visit(range.SheetName, dependency, depth + 1);
                        }
                }
                active.Remove(key);
                finished.Add(key);
                _formulas.Add((sheet, cell));
            }
        }

        internal void Calculate(dynamic workbook, bool verifyResults)
        {
            var watch = Stopwatch.StartNew();
            var worksheets = new Dictionary<string, object>(StringComparer.OrdinalIgnoreCase);
            foreach (var formula in _formulas)
            {
                if (!worksheets.TryGetValue(formula.Sheet, out var worksheet))
                    worksheets[formula.Sheet] = worksheet = workbook.Worksheets[formula.Sheet];
                dynamic sheet = worksheet;
                dynamic cell = sheet.Cells[formula.Cell.Row, formula.Cell.Column];
                var address = $"{formula.Sheet}!R{formula.Cell.Row}C{formula.Cell.Column}";
                if (!string.Equals(Convert.ToString(cell.Formula)?.Trim(), formula.Cell.Formula, StringComparison.Ordinal))
                    throw new InvalidOperationException("本轮重算时公式已变化：" + address);

                // Range.Calculate returns after the targeted calculation. The
                // application-wide state can remain pending for other cells.
                cell.Calculate();
                if (watch.Elapsed > CalculationBudget)
                    throw new InvalidOperationException("Excel 本轮公式重算超过 30 秒：" + address);
                if (verifyResults)
                {
                    object value = cell.Value2;
                    if (value is ErrorWrapper || value is int error && (error & unchecked((int)0xFFFF0000)) == unchecked((int)0x800A0000) ||
                        value is double number && (double.IsNaN(number) || double.IsInfinity(number)))
                        throw new InvalidOperationException("本轮 Excel 公式返回错误：" + address);
                }
            }
            Trace.WriteLine($"[Host] Scoped Excel calculation: formulas={_formulas.Count}, verification={verifyResults}, elapsed={watch.ElapsedMilliseconds}ms.");
        }
    }
}
