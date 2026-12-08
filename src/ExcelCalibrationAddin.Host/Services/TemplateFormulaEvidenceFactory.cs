using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using ExcelCalibrationAddin.Contracts;

namespace ExcelCalibrationAddin.Host.Services
{
    public static class TemplateFormulaEvidenceFactory
    {
        public static TemplateFormulaEvidence Capture(
            SheetSnapshot sheet,
            CellMeta formulaCell,
            IReadOnlyDictionary<TemplateRegionRole, CellRange> roleRanges,
            string templateFingerprint,
            string calibrationItemKey,
            string outputRole)
        {
            var parsed = TemplateFormulaParser.Parse(sheet, formulaCell, roleRanges);
            if (parsed == null)
            {
                return null;
            }

            var evidence = new TemplateFormulaEvidence
            {
                TemplateFingerprint = templateFingerprint ?? string.Empty,
                CalibrationItemKey = calibrationItemKey ?? string.Empty,
                WorksheetName = sheet?.Name ?? string.Empty,
                OutputRole = outputRole ?? string.Empty,
                OutputRangeA1 = ToA1(formulaCell, sheet?.Name),
                FormulaA1 = parsed.Formula,
                FormulaR1C1 = parsed.FormulaR1C1,
                NormalizedStructure = BuildStructureSignature(parsed),
                Capabilities = TemplateDefinitionCloner.CloneCapabilities(parsed.Capabilities),
                CapturedAtUtc = DateTime.UtcNow,
                ReviewStatus = FormulaEvidenceReviewStatus.Captured
            };

            evidence.References = parsed.References
                .Where(item => item != null && item.Range != null)
                .Select(item => new FormulaReferenceBinding
                {
                    WorksheetName = item.SheetName ?? string.Empty,
                    RangeA1 = ToA1(item.Range),
                    SemanticRole = item.Role.ToString()
                })
                .ToList();
            return evidence;
        }

        private static string BuildStructureSignature(TemplateFormulaDefinition formula)
        {
            var roles = string.Join(",", (formula.References ?? new List<TemplateFormulaReference>())
                .Where(item => item != null)
                .Select(item => item.Role.ToString()));
            return string.Format(
                "CONDITIONAL:{0};PARSED:{1};REFERENCES:{2};FORMULA:{3}",
                formula.IsConditional ? "1" : "0",
                formula.IsFullyParsed ? "1" : "0",
                roles,
                NormalizeFormula(formula.Formula));
        }

        private static string NormalizeFormula(string formula)
        {
            return new string((formula ?? string.Empty)
                .Where(character => !char.IsWhiteSpace(character))
                .ToArray())
                .ToUpperInvariant();
        }

        private static string ToA1(CellMeta cell, string sheetName)
        {
            if (cell == null)
            {
                return string.Empty;
            }

            return ToA1(new CellRange
            {
                SheetName = sheetName ?? string.Empty,
                StartRow = cell.Row,
                EndRow = cell.Row,
                StartColumn = cell.Column,
                EndColumn = cell.Column
            });
        }

        private static string ToA1(CellRange range)
        {
            if (range == null || range.StartRow < 1 || range.StartColumn < 1)
            {
                return string.Empty;
            }

            var start = Interop.ExcelAddressHelper.ToColumnName(range.StartColumn) + range.StartRow;
            var end = Interop.ExcelAddressHelper.ToColumnName(Math.Max(range.StartColumn, range.EndColumn)) + Math.Max(range.StartRow, range.EndRow);
            return string.Equals(start, end, StringComparison.OrdinalIgnoreCase) ? start : start + ":" + end;
        }
    }
}
