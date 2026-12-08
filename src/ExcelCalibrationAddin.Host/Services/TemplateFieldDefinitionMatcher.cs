using System;
using System.Collections.Generic;
using System.Linq;
using ExcelCalibrationAddin.Contracts;

namespace ExcelCalibrationAddin.Host.Services
{
    public static class TemplateFieldDefinitionMatcher
    {
        private static readonly TemplateRegionRole[] CriticalRoles =
        {
            TemplateRegionRole.SetpointValue,
            TemplateRegionRole.StandardValue,
            TemplateRegionRole.MeasurementValue,
            TemplateRegionRole.ErrorValue,
            TemplateRegionRole.TechnicalRequirement,
            TemplateRegionRole.RangeValue,
            TemplateRegionRole.CurveStandardSeries,
            TemplateRegionRole.CurveMeasurementSeries,
            TemplateRegionRole.CurveSlope,
            TemplateRegionRole.CurveIntercept,
            TemplateRegionRole.CurveCorrelation
        };

        public static bool IsCompatible(TemplateFieldDefinition saved, TemplateFieldDefinition current)
        {
            if (saved == null || current == null)
            {
                return true;
            }

            if (!string.Equals(Normalize(saved.ProjectName), Normalize(current.ProjectName), StringComparison.Ordinal))
            {
                return false;
            }

            if (saved.ItemKind != TemplateItemKind.Unknown && current.ItemKind != TemplateItemKind.Unknown &&
                saved.ItemKind != current.ItemKind)
            {
                return false;
            }

            foreach (var role in CriticalRoles)
            {
                var savedRegion = FindRegion(saved, role);
                var currentRegion = FindRegion(current, role);
                if (savedRegion == null && currentRegion == null) continue;
                if (savedRegion == null || currentRegion == null) return false;
                if (!SameRelativeRange(saved.SectionRange, savedRegion.Range, current.SectionRange, currentRegion.Range))
                {
                    return false;
                }
                if (savedRegion.Axis != HeaderAxis.Unknown && currentRegion.Axis != HeaderAxis.Unknown &&
                    savedRegion.Axis != currentRegion.Axis)
                {
                    return false;
                }
                if (savedRegion.Cardinality != FieldCardinality.Unknown && currentRegion.Cardinality != FieldCardinality.Unknown &&
                    savedRegion.Cardinality != currentRegion.Cardinality)
                {
                    return false;
                }

                // Template persistence intentionally removes workbook-dependent
                // headers, units and formulas. In that form the saved
                // definition is a layout contract, so compare ranges only and
                // let the current workbook rebuild dynamic metadata.
                if (!IsPersistedLayoutOnly(saved))
                {
                    if (!SameHeaderPath(savedRegion.HeaderPath, currentRegion.HeaderPath))
                    {
                        return false;
                    }

                    if (!SameFormulaSet(savedRegion, currentRegion))
                    {
                        return false;
                    }

                    if (!HasCompatibleUnits(savedRegion, currentRegion))
                    {
                        return false;
                    }
                }
            }

            if (!SameHeaderDefinitions(saved.RowHeaders, current.RowHeaders, saved.SectionRange, current.SectionRange))
            {
                return false;
            }

            return true;
        }

        private static bool SameHeaderDefinitions(
            IReadOnlyList<TemplateHeaderDefinition> saved,
            IReadOnlyList<TemplateHeaderDefinition> current,
            CellRange savedSection,
            CellRange currentSection)
        {
            var left = (saved ?? new List<TemplateHeaderDefinition>()).Where(item => item != null)
                .Select(item => new { item.Axis, item.Level, Row = item.Row - (savedSection?.StartRow ?? 1), Column = item.Column - (savedSection?.StartColumn ?? 1), Shape = Shape(item.Range, savedSection) })
                .OrderBy(item => item.Axis).ThenBy(item => item.Level).ThenBy(item => item.Row).ThenBy(item => item.Column).ToList();
            var right = (current ?? new List<TemplateHeaderDefinition>()).Where(item => item != null)
                .Select(item => new { item.Axis, item.Level, Row = item.Row - (currentSection?.StartRow ?? 1), Column = item.Column - (currentSection?.StartColumn ?? 1), Shape = Shape(item.Range, currentSection) })
                .OrderBy(item => item.Axis).ThenBy(item => item.Level).ThenBy(item => item.Row).ThenBy(item => item.Column).ToList();
            return left.Count == 0 || right.Count == 0 || left.SequenceEqual(right);
        }

        private static string Shape(CellRange range, CellRange section)
        {
            if (range == null) return string.Empty;
            var row = range.StartRow - (section?.StartRow ?? 1);
            var column = range.StartColumn - (section?.StartColumn ?? 1);
            return row + ":" + column + ":" + (range.EndRow - range.StartRow + 1) + ":" + (range.EndColumn - range.StartColumn + 1);
        }

        private static bool IsPersistedLayoutOnly(TemplateFieldDefinition definition)
        {
            if (definition == null)
            {
                return false;
            }

            return (definition.Headers ?? new List<TemplateHeaderDefinition>())
                .All(header => header == null ||
                    string.IsNullOrWhiteSpace(header.Text) &&
                    string.IsNullOrWhiteSpace(header.Unit) &&
                    string.IsNullOrWhiteSpace(header.NumberFormat)) &&
                (definition.Regions ?? new List<TemplateRegionDefinition>())
                .All(region => region == null ||
                    (region.HeaderPath ?? new List<string>()).Count == 0 &&
                    string.IsNullOrWhiteSpace(region.Unit) &&
                    (region.Units ?? new List<string>()).Count == 0 &&
                    string.IsNullOrWhiteSpace(region.NumberFormat) &&
                    region.Formula == null &&
                    (region.FormulaVariants ?? new List<TemplateFormulaDefinition>()).Count == 0 &&
                    (region.RequirementValues ?? new List<TemplateRequirementValue>()).Count == 0 &&
                    region.OperatorRange == null &&
                    region.ValueRange == null);
        }

        private static bool SameRelativeRange(
            CellRange savedSection,
            CellRange saved,
            CellRange currentSection,
            CellRange current)
        {
            if (saved == null || current == null) return saved == null && current == null;
            var savedRowOffset = saved.StartRow - (savedSection?.StartRow ?? 1);
            var savedColumnOffset = saved.StartColumn - (savedSection?.StartColumn ?? 1);
            var currentRowOffset = current.StartRow - (currentSection?.StartRow ?? 1);
            var currentColumnOffset = current.StartColumn - (currentSection?.StartColumn ?? 1);
            return savedRowOffset == currentRowOffset &&
                savedColumnOffset == currentColumnOffset &&
                RowCount(saved) == RowCount(current) &&
                ColumnCount(saved) == ColumnCount(current);
        }

        private static bool SameHeaderPath(IReadOnlyList<string> saved, IReadOnlyList<string> current)
        {
            var savedPath = NormalizePath(saved);
            var currentPath = NormalizePath(current);
            return savedPath.Count == 0 || currentPath.Count == 0 || savedPath.SequenceEqual(currentPath);
        }

        private static bool SameFormulaSet(TemplateRegionDefinition saved, TemplateRegionDefinition current)
        {
            var savedFormulas = FormulaSet(saved);
            var currentFormulas = FormulaSet(current);
            return savedFormulas.Count == currentFormulas.Count && savedFormulas.SetEquals(currentFormulas);
        }

        private static HashSet<string> FormulaSet(TemplateRegionDefinition region)
        {
            var formulas = (region?.FormulaVariants ?? new List<TemplateFormulaDefinition>())
                .Where(formula => formula != null)
                .ToList();
            if (region?.Formula != null)
            {
                formulas.Add(region.Formula);
            }

            return new HashSet<string>(formulas.Select(formula => NormalizeFormula(
                    string.IsNullOrWhiteSpace(formula.FormulaR1C1) ? formula.Formula : formula.FormulaR1C1)),
                StringComparer.OrdinalIgnoreCase);
        }

        private static bool HasCompatibleUnits(TemplateRegionDefinition saved, TemplateRegionDefinition current)
        {
            var savedBranchUnits = BranchUnits(saved);
            var currentBranchUnits = BranchUnits(current);
            if (savedBranchUnits.Count > 0 || currentBranchUnits.Count > 0)
            {
                return savedBranchUnits.SetEquals(currentBranchUnits);
            }

            return TemplateUnitParser.SameUnitFamily(saved.Unit, current.Unit);
        }

        private static HashSet<string> BranchUnits(TemplateRegionDefinition region)
        {
            var formulas = (region?.FormulaVariants ?? new List<TemplateFormulaDefinition>()).ToList();
            if (formulas.Count == 0 && region?.Formula != null) formulas.Add(region.Formula);
            return new HashSet<string>(formulas
                .SelectMany(formula => formula?.Branches ?? new List<TemplateFormulaBranch>())
                .Select(branch => Normalize(branch?.Unit))
                .Where(unit => !string.IsNullOrWhiteSpace(unit)), StringComparer.OrdinalIgnoreCase);
        }

        private static TemplateRegionDefinition FindRegion(TemplateFieldDefinition definition, TemplateRegionRole role)
        {
            return (definition?.Regions ?? new List<TemplateRegionDefinition>())
                .FirstOrDefault(region => region?.Role == role);
        }

        private static List<string> NormalizePath(IEnumerable<string> path)
        {
            return (path ?? Enumerable.Empty<string>())
                .Select(Normalize)
                .Where(value => !string.IsNullOrWhiteSpace(value))
                .Distinct()
                .ToList();
        }

        private static string NormalizeFormula(string value)
        {
            return Normalize(value).Replace(" ", string.Empty);
        }

        private static string Normalize(string value)
        {
            return new string((value ?? string.Empty)
                .Trim()
                .Replace("％", "%")
                .Where(character => !char.IsWhiteSpace(character))
                .ToArray())
                .ToUpperInvariant();
        }

        private static int RowCount(CellRange range) => range.EndRow - range.StartRow + 1;
        private static int ColumnCount(CellRange range) => range.EndColumn - range.StartColumn + 1;
    }
}
