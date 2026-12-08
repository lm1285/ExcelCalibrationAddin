using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using ExcelCalibrationAddin.Contracts;

namespace ExcelCalibrationAddin.Host.Services
{
    public sealed class FormulaCapabilityInspector
    {
        public void Apply(WorkbookSnapshot snapshot, IEnumerable<MeasurementRule> rules)
        {
            foreach (var rule in rules ?? Enumerable.Empty<MeasurementRule>())
                foreach (var region in (rule?.TemplateDefinition?.Regions ?? new List<TemplateRegionDefinition>()).Where(item => item?.Range != null))
                    foreach (var formula in new[] { region.Formula }.Concat(region.FormulaVariants ?? new List<TemplateFormulaDefinition>()).Where(item => item != null))
                    {
                        var sheet = snapshot?.Sheets.FirstOrDefault(item => string.Equals(item.Name, region.Range?.SheetName, StringComparison.OrdinalIgnoreCase));
                        var cell = sheet?.Cells.FirstOrDefault(item => item.Row >= region.Range.StartRow && item.Row <= region.Range.EndRow &&
                            item.Column >= region.Range.StartColumn && item.Column <= region.Range.EndColumn && item.Formula == formula.Formula);
                        formula.Capabilities = Inspect(snapshot, sheet?.Name ?? region.Range?.SheetName, cell);
                    }
        }

        public FormulaCapabilityReport Inspect(WorkbookSnapshot snapshot, string sheetName, CellMeta cell, bool candidateVerified = false)
        {
            var report = new FormulaCapabilityReport { Location = sheetName + "!R" + cell?.Row + "C" + cell?.Column, Formula = cell?.Formula };
            if (string.IsNullOrWhiteSpace(cell?.Formula))
            { report.Structure = report.Evidence = "不是公式"; return report; }
            string diagnostic;
            report.Structure = TemplateFormulaParser.HasSupportedSyntax(cell.Formula, out diagnostic) ? "受限语法可解析" : "不支持";
            if (!string.IsNullOrWhiteSpace(diagnostic)) report.Diagnostics.Add(diagnostic);
            try
            {
                if (!string.IsNullOrWhiteSpace(snapshot?.MatchEvidenceDiagnostic)) throw new InvalidOperationException(snapshot.MatchEvidenceDiagnostic);
                Visit(snapshot, sheetName, cell, new HashSet<string>(StringComparer.OrdinalIgnoreCase), new HashSet<string>(StringComparer.OrdinalIgnoreCase), 0);
                report.Evidence = "内部依赖证据完整";
            }
            catch (InvalidOperationException error) { report.Evidence = "不完整"; report.Diagnostics.Add(error.Message); }
            var raw = cell.RawValueText?.Trim();
            double value;
            var available = !string.IsNullOrWhiteSpace(raw) && !raw.StartsWith("#", StringComparison.Ordinal) &&
                !string.Equals(raw, "NaN", StringComparison.OrdinalIgnoreCase) && raw.IndexOf("Infinity", StringComparison.OrdinalIgnoreCase) < 0 &&
                (!double.TryParse(raw, NumberStyles.Float, CultureInfo.InvariantCulture, out value) || (!double.IsNaN(value) && !double.IsInfinity(value)));
            report.CurrentValue = available ? "当前值可取得（不代表合格）" : "不可取得";
            report.CandidateValidation = candidateVerified && available && report.Structure != "不支持" && report.Evidence != "不完整"
                ? "本轮 Excel 候选验证通过" : "待本轮 Excel 试算";
            return report;
        }

        private static void Visit(WorkbookSnapshot snapshot, string sheet, CellMeta cell, ISet<string> visited, ISet<string> visiting, int depth)
        {
            if (snapshot == null) throw new InvalidOperationException("尚未采集当前工作簿依赖");
            var key = sheet + "!" + cell.Row + ":" + cell.Column;
            if (visiting.Contains(key)) throw new InvalidOperationException("循环依赖：" + key);
            if (visited.Contains(key)) return;
            if (depth > 32 || visited.Count >= 2000) throw new InvalidOperationException("依赖证据超预算");
            visited.Add(key);
            if (string.IsNullOrWhiteSpace(cell.Formula)) return;
            visiting.Add(key);
            var unresolved = TemplateFormulaParser.FindUnresolvedDependencies(cell.Formula);
            if (unresolved.Count > 0) throw new InvalidOperationException(string.Join("、", unresolved));
            foreach (var range in TemplateFormulaParser.ExtractReferencedRanges(cell.Formula, sheet))
            {
                if ((long)(range.EndRow - range.StartRow + 1) * (range.EndColumn - range.StartColumn + 1) > 4096)
                    throw new InvalidOperationException("依赖区域超预算");
                var target = snapshot.Sheets.FirstOrDefault(item => string.Equals(item.Name, range.SheetName, StringComparison.OrdinalIgnoreCase));
                for (int row = range.StartRow; row <= range.EndRow; row++)
                    for (int column = range.StartColumn; column <= range.EndColumn; column++)
                    {
                        var dependency = target?.Cells.FirstOrDefault(item => item.Row == row && item.Column == column);
                        if (dependency == null) throw new InvalidOperationException("依赖尚未读取：" + range.SheetName + "!R" + row + "C" + column);
                        Visit(snapshot, range.SheetName, dependency, visited, visiting, depth + 1);
                    }
            }
            visiting.Remove(key);
        }
    }
}
