using System;
using System.Collections.Generic;
using System.Linq;
using System.Security.Cryptography;
using System.Text;
using System.Text.RegularExpressions;
using ExcelCalibrationAddin.Contracts;
using Newtonsoft.Json;
using ExcelCalibrationAddin.Host.UseCases;
using ExcelCalibrationAddin.Core.Services;

namespace ExcelCalibrationAddin.Host.Services
{
    public static class TemplateMatchEvidenceBuilder
    {
        private const int MaxNodes = 2000;
        private const int MaxLegacyHashes = 64;
        internal const int MaxDepth = 32, MaxReferenceCells = 4096, MaxCapturedCells = 32768;
        private static readonly NumberFormatInterpreter NumberFormats = new NumberFormatInterpreter();
        private static readonly HashSet<string> SupportedFunctions = new HashSet<string>(
            new[] { "ABS", "ROUND", "IF", "AND", "OR", "NOT", "SUM", "AVERAGE", "MIN", "MAX", "COUNT", "COUNTIF", "IFERROR", "SQRT", "POWER", "STDEV", "STDEV.S", "STDEVP", "SLOPE", "INTERCEPT", "CORREL", "CORRELATION" }, StringComparer.OrdinalIgnoreCase);

        public static void CompleteDependencies(WorkbookSnapshot snapshot, IWorkbookSnapshotProvider provider)
        {
            if (snapshot == null || provider == null) return;
            var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            long capturedCells = 0;
            try
            {
                for (var depth = 0; depth <= MaxDepth; depth++)
                {
                    var missing = new List<CellRange>();
                    foreach (var sheet in snapshot.Sheets.ToList())
                        foreach (var cell in sheet.Cells.Where(c => !string.IsNullOrWhiteSpace(c.Formula)).ToList())
                        {
                            var key = sheet.Name + "!" + cell.Row + ":" + cell.Column;
                            if (!seen.Add(key)) continue;
                            if (seen.Count > MaxNodes) throw new InvalidOperationException("公式依赖节点超限");
                            foreach (var reference in TemplateFormulaParser.ExtractReferences(cell.Formula, sheet.Name, null))
                            {
                                var range = reference.Range;
                                var size = (long)(range.EndRow - range.StartRow + 1) * (range.EndColumn - range.StartColumn + 1);
                                if (size > MaxReferenceCells) throw new InvalidOperationException("公式依赖区域超限");
                                var target = snapshot.Sheets.FirstOrDefault(s => string.Equals(s.Name, range.SheetName, StringComparison.OrdinalIgnoreCase));
                                if (target == null || target.Cells.Count(c => Contains(range, c.Row, c.Column)) < size)
                                    missing.Add(range);
                            }
                        }
                    if (missing.Count == 0) return;
                    if (depth == MaxDepth || missing.Count > MaxNodes) throw new InvalidOperationException("公式依赖深度或区域数超限");
                    missing = missing.GroupBy(r => JsonConvert.SerializeObject(r), StringComparer.OrdinalIgnoreCase).Select(g => g.First()).ToList();
                    capturedCells += missing.Sum(r => (long)(r.EndRow - r.StartRow + 1) * (r.EndColumn - r.StartColumn + 1));
                    if (capturedCells > MaxCapturedCells) throw new InvalidOperationException("公式依赖累计读取单元格超限");
                    var captured = provider.Capture(missing);
                    foreach (var range in missing)
                    {
                        var sheet = captured?.Sheets?.FirstOrDefault(s => string.Equals(s.Name, range.SheetName, StringComparison.OrdinalIgnoreCase));
                        var cells = sheet?.Cells?.Where(c => Contains(range, c.Row, c.Column)).ToList();
                        var expected = (long)(range.EndRow - range.StartRow + 1) * (range.EndColumn - range.StartColumn + 1);
                        if (cells == null || cells.Count != expected) throw new InvalidOperationException("公式依赖读取不完整: " + range);
                        var target = snapshot.Sheets.FirstOrDefault(s => string.Equals(s.Name, range.SheetName, StringComparison.OrdinalIgnoreCase));
                        if (target == null) { target = new SheetSnapshot { Name = range.SheetName }; snapshot.Sheets.Add(target); }
                        foreach (var cell in cells)
                        {
                            var existing = target.Cells.FirstOrDefault(c => c.Row == cell.Row && c.Column == cell.Column);
                            if (existing == null) target.Cells.Add(cell);
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                snapshot.MatchEvidenceDiagnostic = "公式依赖证据未完成: " + ex.Message;
            }
        }

        public static void Apply(WorkbookSnapshot snapshot, IReadOnlyList<MeasurementRule> rules)
        {
            if (snapshot == null || rules == null) return;
            var items = rules.Where(r => r != null).ToList();
            new FormulaCapabilityInspector().Apply(snapshot, items);
            foreach (var item in items)
            {
                var identity = new TemplateItemMatchContract();
                identity.TitlePath = BuildTitlePath(snapshot, item);
                identity.ItemKey = MeasurementRuleSemantics.IsTextDescription(item)
                    ? TextDescriptionItemKey(item)
                    : NumericItemKey(item.TargetRange?.SheetName, identity.TitlePath, item.BlockOrdinal, item.InstanceKey);
                item.MatchContract = identity;
            }
            foreach (var rule in items)
            {
                var contract = new TemplateItemMatchContract
                {
                    SchemaVersion = TemplateItemMatchContract.CurrentSchemaVersion,
                    TitlePath = rule.MatchContract.TitlePath.ToList(),
                    ItemKey = ItemKey(rule)
                };
                try
                {
                    if (MeasurementRuleSemantics.IsTextDescription(rule))
                    {
                        contract.StructureHash = TextDescriptionTitleKey(rule);
                        contract.RequiredItemKeys = new List<string>();
                        contract.EvidenceComplete = true;
                        rule.MatchContract = contract;
                        continue;
                    }
                    if (!string.IsNullOrWhiteSpace(snapshot.MatchEvidenceDiagnostic))
                        throw new InvalidOperationException(snapshot.MatchEvidenceDiagnostic);
                    if (rule.TemplateDefinition?.SectionRange == null || rule.TargetRange == null ||
                        !string.IsNullOrWhiteSpace(rule.RecognitionError))
                        throw new InvalidOperationException("项目结构或识别证据不完整");
                    var section = rule.TemplateDefinition.SectionRange;
                    var sheet = snapshot.Sheets.Single(s => string.Equals(s.Name, section.SheetName, StringComparison.OrdinalIgnoreCase));
                    var parts = new List<string> { contract.ItemKey };
                    var legacyRegions = new Dictionary<int, IReadOnlyList<string>>();
                    parts.Add(Shape(section, section));
                    foreach (var region in (rule.TemplateDefinition.Regions ?? new List<TemplateRegionDefinition>())
                        .Where(r => r != null).OrderBy(r => r.Role).ThenBy(r => r.Range?.StartRow).ThenBy(r => r.Range?.StartColumn))
                    {
                        legacyRegions.Add(parts.Count, LegacyRegionEvidence(region, section));
                        parts.Add(StableRegionEvidence(region, section));
                        // Only literal technical requirements are fixed template values.
                        foreach (var value in region.RequirementValues ?? new List<TemplateRequirementValue>())
                        {
                            if (value?.Range == null) continue;
                            var cell = sheet.Cells.FirstOrDefault(c => c.Row == value.Range.StartRow && c.Column == value.Range.StartColumn);
                            if (string.IsNullOrWhiteSpace(cell?.Formula))
                                parts.Add(JsonConvert.SerializeObject(new object[] { Shape(value.Range, section), value.Operator, value.Value, value.NegativeValue, value.PositiveValue, value.Unit }));
                        }
                    }
                    foreach (var header in (rule.TemplateDefinition.Headers ?? new List<TemplateHeaderDefinition>()).Where(h => h != null))
                        parts.Add(JsonConvert.SerializeObject(new object[] { header.Level,
                            header.Row - section.StartRow, header.Column - section.StartColumn, header.Axis,
                            Shape(header.Range, section), header.Text, header.Unit }));
                    foreach (var header in (rule.TemplateDefinition.RowHeaders ?? new List<TemplateHeaderDefinition>()).Where(h => h != null))
                        parts.Add(JsonConvert.SerializeObject(new object[] { "ROW-HEADER", header.Level,
                            header.Row - section.StartRow, header.Column - section.StartColumn,
                            Shape(header.Range, section), header.Text, header.Unit }));
                    foreach (var group in rule.TemplateDefinition.MeasurementGroups ?? new List<MeasurementGroup>())
                    {
                        parts.Add(JsonConvert.SerializeObject(new object[] { "GROUP", group.GroupId, group.Kind,
                            group.PrimaryAxis, group.Status, group.SharedBy }));
                        foreach (var point in group.Points ?? new List<MeasurementPoint>())
                            parts.Add(JsonConvert.SerializeObject(new object[] { "POINT", point.PointId, point.InstanceKey,
                                point.Ordinal, point.Status, point.MeasurementCells?.Select(c => new[] { c.Row - section.StartRow, c.Column - section.StartColumn }).ToArray() }));
                    }
                    foreach (var row in rule.RowMappings ?? new List<MeasurementRowMapping>())
                    {
                        if (row == null || !row.IsComplete) throw new InvalidOperationException("行映射不完整");
                        parts.Add(JsonConvert.SerializeObject(new object[] { row.Row - section.StartRow, row.RowOrdinal, row.StandardValueOrdinal, row.RepeatMeasurementOrdinal,
                            Shape(row.StandardValueRange, section), Shape(row.SetpointValueRange, section), Shape(row.AverageRange, section),
                            Shape(row.ErrorRange, section), Shape(row.TechnicalRequirementRange, section), Shape(row.ResultRange, section),
                            Shape(row.RangeValueRange, section), Shape(row.UncertaintyRange, section),
                            row.MeasurementCells?.Select(c => new[] { c.Row - section.StartRow, c.Column - section.StartColumn }).ToArray() }));
                        foreach (var constraint in row.AdditionalJudgementConstraints ?? new List<MeasurementJudgementConstraint>())
                            parts.Add(JsonConvert.SerializeObject(new object[] { "ROW-JUDGEMENT", constraint.Name,
                                Shape(constraint.ErrorSource?.Range, section), Shape(constraint.MpeSource?.Range, section),
                                Shape(constraint.ResultSource?.Range, section), constraint.ErrorType, constraint.RequirementOperator }));
                    }
                    if ((rule.RowMappings?.Count ?? 0) == 0) throw new InvalidOperationException("缺少行级映射证据");
                    foreach (var address in rule.WritableCells ?? new List<CellAddress>())
                        parts.Add("WRITE:" + (address.Row - section.StartRow) + ":" + (address.Column - section.StartColumn));
                    foreach (var merge in sheet.Cells.Where(c => c.MergeRange != null && Overlaps(c.MergeRange, section))
                        .Select(c => Shape(c.MergeRange, section)).Distinct().OrderBy(x => x, StringComparer.Ordinal)) parts.Add("MERGE:" + merge);
                    var visited = new HashSet<string>();
                    var visiting = new HashSet<string>();
                    var nodes = new SortedDictionary<string, string>(StringComparer.Ordinal);
                    foreach (var cell in sheet.Cells.Where(c => Contains(section, c.Row, c.Column) && !string.IsNullOrWhiteSpace(c.Formula)))
                        Visit(snapshot, items, rule, sheet.Name, cell, contract, visited, visiting, nodes, 0);
                    // Sheet summaries outside individual sections can depend on omitted items.
                    foreach (var cell in sheet.Cells.Where(c => !string.IsNullOrWhiteSpace(c.Formula) &&
                        !items.Any(item => Contains(item.TemplateDefinition?.SectionRange, c.Row, c.Column))))
                        Visit(snapshot, items, rule, sheet.Name, cell, contract, visited, visiting, nodes, 0);
                    foreach (var node in nodes) parts.Add(node.Key + "=" + node.Value);
                    using (var sha = SHA256.Create())
                    {
                        contract.StructureHash = Hash(sha, parts);
                        contract.LegacyStructureHashes = LegacyHashes(sha, parts, legacyRegions);
                    }
                    contract.RequiredItemKeys = contract.RequiredItemKeys.Distinct(StringComparer.Ordinal).OrderBy(x => x, StringComparer.Ordinal).ToList();
                    contract.EvidenceComplete = true;
                }
                catch (Exception ex) when (ex is InvalidOperationException)
                {
                    contract.Diagnostic = ex.Message;
                }
                rule.MatchContract = contract;
            }
        }

        private static string StableRegionEvidence(TemplateRegionDefinition region, CellRange section)
        {
            var format = TemplateFieldDefinitionBuilder.ResolveFormatUnit(NumberFormats, region.NumberFormat);
            var header = TemplateUnitParser.Extract(region.HeaderPath);
            var hasFormula = region.Formula != null || region.FormulaVariants?.Count > 0;
            var literalParameter = region.Role == TemplateRegionRole.StandardValue || region.Role == TemplateRegionRole.SetpointValue ||
                region.Role == TemplateRegionRole.TechnicalRequirement || region.Role == TemplateRegionRole.RangeValue ||
                region.Role == TemplateRegionRole.CurveStandardSeries;
            var explicitUnit = region.Role != TemplateRegionRole.Result &&
                (region.UnitSource == TemplateUnitSource.None || region.UnitSource == TemplateUnitSource.FieldHeader ||
                    region.UnitSource == TemplateUnitSource.CellDisplay && literalParameter && !hasFormula)
                ? region.Unit : string.Empty;
            var units = new[] { explicitUnit, format, header }.Where(unit => !string.IsNullOrWhiteSpace(unit))
                .Distinct(StringComparer.OrdinalIgnoreCase).ToList();
            return RegionEvidence(region, section, units.FirstOrDefault() ?? string.Empty, units);
        }

        private static IReadOnlyList<string> LegacyRegionEvidence(TemplateRegionDefinition region, CellRange section)
        {
            var current = RegionEvidence(region, section, region.Unit, region.Units);
            if (region.Role != TemplateRegionRole.Result || region.Formula == null)
                return new[] { current };

            // V1 treated a calculated result, such as P or F, as the unit.
            // Rebuild only result alternatives supported by the current formula.
            var formulaUnits = (region.FormulaVariants ?? new List<TemplateFormulaDefinition>())
                .SelectMany(formula => formula.Branches).Select(branch => branch.Unit).ToList();
            var literalResultUnits = (region.FormulaVariants ?? new List<TemplateFormulaDefinition>())
                .SelectMany(formula => formula.Branches)
                .Where(branch => Regex.IsMatch(branch.ValueExpression ?? string.Empty, "^\"(?:[^\"]|\"\")*\"$"))
                .Select(branch => branch.Unit).Where(unit => !string.IsNullOrWhiteSpace(unit));
            var format = TemplateFieldDefinitionBuilder.ResolveFormatUnit(NumberFormats, region.NumberFormat);
            var header = TemplateUnitParser.Extract(region.HeaderPath);
            var branchUnit = region.Formula.Branches.Select(branch => branch.Unit).FirstOrDefault(unit => !string.IsNullOrWhiteSpace(unit));
            return new[] { current }.Concat(new[] { string.Empty }.Concat(literalResultUnits).Select(display =>
            {
                var unit = new[] { display, format, header, branchUnit }.FirstOrDefault(value => !string.IsNullOrWhiteSpace(value)) ?? string.Empty;
                var units = new[] { display, format, header, unit }.Concat(formulaUnits)
                    .Where(value => !string.IsNullOrWhiteSpace(value)).Distinct(StringComparer.OrdinalIgnoreCase).ToList();
                return RegionEvidence(region, section, unit, units);
            })).Distinct(StringComparer.Ordinal).ToList();
        }

        private static string RegionEvidence(TemplateRegionDefinition region, CellRange section, string unit, List<string> units) =>
            JsonConvert.SerializeObject(new object[] { region.Role, Shape(region.Range, section),
                Shape(region.HeaderRange, section), region.HeaderPath, unit, units,
                region.Axis, region.Cardinality, region.BindingId });

        private static IReadOnlyList<string> LegacyHashes(HashAlgorithm sha, List<string> parts,
            Dictionary<int, IReadOnlyList<string>> regions)
        {
            var legacy = parts.ToArray();
            foreach (var region in regions) legacy[region.Key] = region.Value[0];
            var variants = regions.Where(region => region.Value.Count > 1).ToList();
            var hashes = new List<string>();
            AddVariants(0);
            return hashes;

            void AddVariants(int index)
            {
                if (index == variants.Count)
                {
                    hashes.Add(Hash(sha, legacy));
                    return;
                }
                var region = variants[index];
                foreach (var value in region.Value)
                {
                    if (hashes.Count >= MaxLegacyHashes) break;
                    legacy[region.Key] = value;
                    AddVariants(index + 1);
                }
            }
        }

        private static string Hash(HashAlgorithm sha, IEnumerable<string> parts) =>
            Convert.ToBase64String(sha.ComputeHash(Encoding.UTF8.GetBytes(JsonConvert.SerializeObject(parts))));

        public static string ItemKey(MeasurementRule rule)
        {
            if (!string.IsNullOrWhiteSpace(rule.MatchContract?.ItemKey)) return rule.MatchContract.ItemKey;
            if (MeasurementRuleSemantics.IsTextDescription(rule)) return TextDescriptionItemKey(rule);
            return JsonConvert.SerializeObject(new object[] { rule.TargetRange?.SheetName,
                string.IsNullOrWhiteSpace(rule.FieldAlias) ? rule.FieldName : rule.FieldAlias, rule.BlockOrdinal,
                rule.InstanceKey });
        }

        internal static string NumericItemKey(string sheetName, IEnumerable<string> titlePath, int? blockOrdinal, string instanceKey) =>
            JsonConvert.SerializeObject(new object[] { sheetName, titlePath, blockOrdinal, instanceKey });

        private static string TextDescriptionItemKey(MeasurementRule rule)
        {
            var instance = string.IsNullOrWhiteSpace(rule?.InstanceKey)
                ? string.Empty
                : TemplateTextNormalizer.NormalizeTitle(rule.InstanceKey);
            return "TEXT:" + TextDescriptionTitleKey(rule) + "|" + instance;
        }

        private static string TextDescriptionTitleKey(MeasurementRule rule)
        {
            return MeasurementRuleSemantics.TextDescriptionTitleKey(
                string.IsNullOrWhiteSpace(rule?.FieldAlias) ? rule?.FieldName : rule.FieldAlias);
        }

        internal static List<string> BuildTitlePath(WorkbookSnapshot snapshot, MeasurementRule rule)
        {
            var path = new List<string>();
            var section = rule.TemplateDefinition?.SectionRange;
            var sheetName = rule.TargetRange?.SheetName ?? rule.TemplateDefinition?.SectionRange?.SheetName;
            var sheet = snapshot.Sheets.FirstOrDefault(s => string.Equals(s.Name, sheetName, StringComparison.OrdinalIgnoreCase));
            var name = string.IsNullOrWhiteSpace(rule.FieldAlias) ? rule.FieldName : rule.FieldAlias;
            if (sheet != null && section != null)
            {
                if (rule.BlockRange != null)
                    path.AddRange(sheet.Cells.Where(c => c.Row == rule.BlockRange.StartRow && !string.IsNullOrWhiteSpace(c.Text))
                        .OrderBy(c => c.Column).Select(c => c.Text.Trim()));
                var child = Regex.Match(name ?? string.Empty, @"^\s*(?<number>\d+(?:\.\d+)+)");
                if (child.Success)
                {
                    var number = child.Groups["number"].Value;
                    var ancestors = sheet.Cells.Where(c => c.Column <= 2 && c.Row < section.StartRow && !string.IsNullOrWhiteSpace(c.Text))
                        .Select(c => new { Cell = c, Match = Regex.Match(c.Text, @"^\s*(?<number>\d+(?:\.\d+)*)(?:[、)）:：]|\s)") })
                        .Where(x => x.Match.Success && number.StartsWith(x.Match.Groups["number"].Value + ".", StringComparison.Ordinal))
                        .GroupBy(x => x.Match.Groups["number"].Value).Select(g => g.OrderByDescending(x => x.Cell.Row).First())
                        .OrderBy(x => x.Match.Groups["number"].Value.Count(c => c == '.'));
                    path.AddRange(ancestors.Select(x => x.Cell.Text.Trim()));
                }
            }
            path.Add(name ?? string.Empty);
            return path;
        }

        private static void Visit(WorkbookSnapshot snapshot, List<MeasurementRule> items, MeasurementRule root, string sheetName, CellMeta cell,
            TemplateItemMatchContract contract, HashSet<string> visited, HashSet<string> visiting, SortedDictionary<string, string> nodes, int depth)
        {
            var address = sheetName + "!" + cell.Row + ":" + cell.Column;
            if (visiting.Contains(address)) throw new InvalidOperationException("公式循环依赖: " + address);
            if (visited.Contains(address)) return;
            if (depth > MaxDepth || visited.Count >= MaxNodes) throw new InvalidOperationException("公式依赖超出采集上限");
            visited.Add(address);
            if (string.IsNullOrWhiteSpace(cell.Formula)) return;
            visiting.Add(address);
            var replacements = new Dictionary<string, string>(StringComparer.Ordinal);
            foreach (var reference in GetEvidenceReferences(sheetName, cell))
            {
                var range = reference.Range;
                if ((long)(range.EndRow - range.StartRow + 1) * (range.EndColumn - range.StartColumn + 1) > MaxReferenceCells)
                    throw new InvalidOperationException("公式引用区域超限: " + reference.Token);
                var owners = items.Where(r => Overlaps(r.TemplateDefinition?.SectionRange, range)).ToList();
                foreach (var owner in owners.Where(r => r != root)) contract.RequiredItemKeys.Add(ItemKey(owner));
                var addressToken = reference.Token.Substring(reference.Token.LastIndexOf('!') + 1);
                var modes = Regex.Replace(addressToken, @"[A-Za-z0-9]+", "X");
                replacements[reference.Token] = "{" + Bind(range, items) + ";" + modes + "}";
                var referencedSheet = snapshot.Sheets.SingleOrDefault(s => string.Equals(s.Name, range.SheetName, StringComparison.OrdinalIgnoreCase));
                if (referencedSheet == null) throw new InvalidOperationException("公式依赖工作表未读取: " + range.SheetName);
                for (var row = range.StartRow; row <= range.EndRow; row++)
                    for (var column = range.StartColumn; column <= range.EndColumn; column++)
                    {
                        var target = referencedSheet.Cells.FirstOrDefault(c => c.Row == row && c.Column == column);
                        if (target == null) throw new InvalidOperationException("公式依赖未读取: " + range.SheetName + "!" + row + ":" + column);
                        Visit(snapshot, items, root, referencedSheet.Name, target, contract, visited, visiting, nodes, depth + 1);
                    }
            }
            // Preserve quoted strings, case and Excel-significant whitespace exactly.
            var canonical = Regex.Replace(cell.Formula, "\"(?:[^\"]|\"\")*\"|" +
                (replacements.Count == 0 ? "(?!)" : string.Join("|", replacements.Keys.OrderByDescending(x => x.Length).Select(Regex.Escape))),
                m => m.Value.StartsWith("\"", StringComparison.Ordinal) ? m.Value : replacements[m.Value]);
            var output = new CellRange { SheetName = sheetName, StartRow = cell.Row, EndRow = cell.Row, StartColumn = cell.Column, EndColumn = cell.Column };
            nodes[Bind(output, items)] = canonical;
            visiting.Remove(address);
        }

        internal static IReadOnlyList<TemplateFormulaReference> GetEvidenceReferences(string sheetName, CellMeta cell)
        {
            var address = sheetName + "!" + cell.Row + ":" + cell.Column;
            var unresolved = TemplateFormulaParser.FindUnresolvedDependencies(cell.Formula);
            if (unresolved.Count > 0) throw new InvalidOperationException(address + ": " + string.Join("、", unresolved));
            var masked = MaskStrings(cell.Formula);
            foreach (Match function in Regex.Matches(masked, @"([A-Za-z_][A-Za-z0-9_.]*)\s*\("))
                if (!SupportedFunctions.Contains(function.Groups[1].Value))
                    throw new InvalidOperationException("匹配证据不支持函数: " + function.Groups[1].Value);
            var references = TemplateFormulaParser.ExtractReferences(cell.Formula, sheetName, null);
            var residual = masked;
            foreach (var reference in references.OrderByDescending(item => item.Token.Length))
                residual = residual.Replace(reference.Token, "0");
            if (Regex.IsMatch(residual, @"[!:$\[\]#']")) throw new InvalidOperationException("公式引用语法未完整支持: " + address);
            return references;
        }

        private static string MaskStrings(string formula) => Regex.Replace(formula ?? string.Empty, "\"(?:[^\"]|\"\")*\"", m => new string(' ', m.Length));
        private static string Bind(CellRange range, List<MeasurementRule> items)
        {
            var owners = items.Where(r => ContainsRange(r.TemplateDefinition?.SectionRange, range)).ToList();
            return owners.Count == 1 ? ItemKey(owners[0]) + Shape(range, owners[0].TemplateDefinition.SectionRange)
                : JsonConvert.SerializeObject(range);
        }
        private static string Shape(CellRange range, CellRange origin) => range == null ? "-" :
            JsonConvert.SerializeObject(new[] { range.StartRow - origin.StartRow, range.StartColumn - origin.StartColumn, range.EndRow - origin.StartRow, range.EndColumn - origin.StartColumn });
        private static bool Contains(CellRange range, int row, int column) => range != null && row >= range.StartRow && row <= range.EndRow && column >= range.StartColumn && column <= range.EndColumn;
        private static bool ContainsRange(CellRange outer, CellRange inner) => Overlaps(outer, inner) && Contains(outer, inner.StartRow, inner.StartColumn) && Contains(outer, inner.EndRow, inner.EndColumn);
        private static bool Overlaps(CellRange a, CellRange b) => a != null && b != null && string.Equals(a.SheetName, b.SheetName, StringComparison.OrdinalIgnoreCase) &&
            a.StartRow <= b.EndRow && b.StartRow <= a.EndRow && a.StartColumn <= b.EndColumn && b.StartColumn <= a.EndColumn;
    }
}
