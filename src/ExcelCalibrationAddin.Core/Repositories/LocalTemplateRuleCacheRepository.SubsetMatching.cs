using System;
using System.Collections.Generic;
using System.Linq;
using ExcelCalibrationAddin.Contracts;

namespace ExcelCalibrationAddin.Core.Repositories
{
    public sealed partial class LocalTemplateRuleCacheRepository
    {
        public CachedTemplateRule FindBestSubsetMatch(IReadOnlyList<MeasurementRule> currentRules)
        {
            var match = MatchCurrentItems(currentRules);
            return match.Success ? match.Template : null;
        }

        public TemplateItemMatchResult MatchCurrentItems(IReadOnlyList<MeasurementRule> currentRules)
        {
            return MatchCurrentItems(template => TemplateItemMatcher.Match(template, currentRules));
        }

        public TemplateItemMatchResult MatchCurrentItems(Func<CachedTemplateRule, TemplateItemMatchResult> matchTemplate)
        {
            var results = ListSavedTemplates().Where(t => t != null && !t.DeletedAt.HasValue)
                .Select(matchTemplate).ToList();
            var matches = results.Where(r => r.Success && r.Template.Status == TemplateLifecycleStatus.Enabled).ToList();
            if (matches.Count > 1)
                return new TemplateItemMatchResult { Diagnostic = "存在多个可匹配模板，禁止自动选择：" +
                    string.Join("、", matches.Select(r => r.Template.TemplateName + " v" + r.Template.Version)),
                    CandidateNames = matches.Select(r => r.Template.TemplateName).ToList() };
            if (matches.Count == 1)
            {
                var match = matches[0];
                if (results.Any(r => r.Success && r.Template.Status != TemplateLifecycleStatus.Enabled))
                    return new TemplateItemMatchResult { Diagnostic = "同时命中停用或废止模板，请核对版本状态后重新识别。" };
                match.Template.MatchScore = 100;
                match.Template.MatchReason = match.Diagnostic;
                return match;
            }
            return new TemplateItemMatchResult { Diagnostic = results.Count == 0 ? "本地没有可匹配模板。" :
                string.Join(Environment.NewLine, results.Select(r => r.Template.TemplateName + "：" +
                    (r.Success ? "模板已停用或废止，不能生成。" : r.Diagnostic))) };
        }
    }

    public sealed class TemplateItemMatchResult
    {
        public bool Success { get; set; }
        public CachedTemplateRule Template { get; set; }
        // Selected rules have the same order as current rules. Never rematch by name.
        public List<MeasurementRule> SelectedRules { get; set; } = new List<MeasurementRule>();
        public List<string> MissingItemKeys { get; set; } = new List<string>();
        public List<string> CandidateNames { get; set; } = new List<string>();
        public string Diagnostic { get; set; } = string.Empty;
    }

    public static class TemplateItemMatcher
    {
        public static TemplateItemMatchResult Match(CachedTemplateRule template, IReadOnlyList<MeasurementRule> current)
        {
            var result = new TemplateItemMatchResult { Template = template };
            var saved = template?.Rules;
            if (current == null || current.Count == 0 || saved == null || saved.Count == 0)
                return Fail(result, "没有可匹配的校准项。");
            if (saved.Concat(current).Any(r => r?.MatchContract == null ||
                (r.MatchContract.SchemaVersion != 1 && r.MatchContract.SchemaVersion != TemplateItemMatchContract.CurrentSchemaVersion) ||
                !r.MatchContract.EvidenceComplete || string.IsNullOrWhiteSpace(r.MatchContract.ItemKey) || string.IsNullOrWhiteSpace(r.MatchContract.StructureHash)))
                return Fail(result, "缺少完整匹配证据，请重新识别并发布模板。" + string.Join("；", current.Where(r => !string.IsNullOrWhiteSpace(r?.MatchContract?.Diagnostic)).Select(r => r.FieldAlias + "：" + r.MatchContract.Diagnostic)));
            var savedText = saved.Where(IsTextRule).ToList();
            var currentText = current.Where(IsTextRule).ToList();
            var savedNumeric = saved.Where(rule => !IsTextRule(rule)).ToList();
            var currentNumeric = current.Where(rule => !IsTextRule(rule)).ToList();
            if (savedNumeric.GroupBy(r => r.MatchContract.ItemKey, StringComparer.Ordinal).Any(g => g.Count() != 1) ||
                currentNumeric.GroupBy(r => r.MatchContract.ItemKey, StringComparer.Ordinal).Any(g => g.Count() != 1) ||
                savedText.GroupBy(TextTitleKey, StringComparer.OrdinalIgnoreCase).Any(g => g.Count() != 1) ||
                currentText.GroupBy(TextTitleKey, StringComparer.OrdinalIgnoreCase).Any(g => g.Count() != 1))
                return Fail(result, "同名校准项实例身份不唯一，请补充分组或完整标题路径。");
            var byKey = savedNumeric.ToDictionary(r => r.MatchContract.ItemKey, StringComparer.Ordinal);
            var present = new HashSet<string>(current.Select(r => r.MatchContract.ItemKey), StringComparer.Ordinal);
            var matchedSaved = new HashSet<MeasurementRule>();
            foreach (var item in current)
            {
                MeasurementRule source;
                if (IsTextRule(item))
                {
                    var candidates = savedText.Where(rule => string.Equals(TextTitleKey(rule), TextTitleKey(item), StringComparison.OrdinalIgnoreCase)).ToList();
                    if (candidates.Count == 0)
                        return Fail(result, "当前文本说明项不在模板中：" + Name(item));
                    source = candidates[0];
                }
                else if (!byKey.TryGetValue(item.MatchContract.ItemKey, out source))
                {
                    return Fail(result, "当前校准项不在模板中：" + Name(item));
                }

                matchedSaved.Add(source);
                if (IsTextRule(item))
                {
                    result.SelectedRules.Add(source);
                    continue;
                }
                var dependencies = (source.MatchContract.RequiredItemKeys ?? new List<string>())
                    .Concat(item.MatchContract.RequiredItemKeys ?? new List<string>()).Where(k => !present.Contains(k)).ToList();
                if (dependencies.Count > 0) return Fail(result, "校准项依赖缺失：" + Name(item) + " → " + string.Join("、", dependencies));
                if (!StructureMatches(source.MatchContract, item.MatchContract))
                    return Fail(result, "校准项结构、公式或单位证据发生变化：" + Name(item));
                result.SelectedRules.Add(source);
            }
            var missing = saved.Where(r => !matchedSaved.Contains(r)).ToList();
            result.MissingItemKeys = missing.Select(r => r.MatchContract.ItemKey).ToList();
            result.Success = true;
            result.Diagnostic = "唯一项目映射；本次项目：" + string.Join("、", current.Select(Name)) +
                (missing.Count == 0 ? "；无缺项" : "；允许缺省：" + string.Join("、", missing.Select(Name))) +
                "；模板版本 v" + template.Version;
            return result;
        }

        private static bool StructureMatches(TemplateItemMatchContract saved, TemplateItemMatchContract current)
        {
            if (saved.SchemaVersion == current.SchemaVersion)
                return string.Equals(saved.StructureHash, current.StructureHash, StringComparison.Ordinal);

            return saved.SchemaVersion == 1 &&
                current.LegacyStructureHashes?.Contains(saved.StructureHash, StringComparer.Ordinal) == true;
        }

        private static bool IsTextRule(MeasurementRule rule)
        {
            return MeasurementRuleSemantics.IsTextDescription(rule);
        }

        private static string TextTitleKey(MeasurementRule rule)
        {
            return MeasurementRuleSemantics.TextDescriptionTitleKey(Name(rule));
        }

        private static TemplateItemMatchResult Fail(TemplateItemMatchResult result, string message)
        {
            result.Success = false;
            result.SelectedRules.Clear();
            result.Diagnostic = message;
            return result;
        }
        private static string Name(MeasurementRule rule) => string.IsNullOrWhiteSpace(rule.FieldAlias) ? rule.FieldName : rule.FieldAlias;
    }
}
