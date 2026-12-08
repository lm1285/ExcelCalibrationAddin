using System;
using System.Linq;
using System.Text.RegularExpressions;

namespace ExcelCalibrationAddin.Contracts
{
    public static class MeasurementRuleSemantics
    {
        public static bool IsTextDescription(MeasurementRule rule)
        {
            return rule?.TextDescriptionOverride ?? (rule?.IsTextDescription == true ||
                IsTextDescriptionName(rule?.FieldAlias) || IsTextDescriptionName(rule?.FieldName));
        }

        public static bool IsTextDescription(TemplateRegionMapping mapping)
        {
            return mapping?.TextDescriptionOverride ?? (mapping?.IsTextDescription == true ||
                IsTextDescriptionName(mapping?.ProjectName));
        }

        public static bool IsTextDescriptionName(string name)
        {
            if (string.IsNullOrWhiteSpace(name)) return false;
            var value = name.Trim();
            return value.IndexOf("外观", StringComparison.OrdinalIgnoreCase) >= 0 ||
                value.IndexOf("标志", StringComparison.OrdinalIgnoreCase) >= 0 ||
                value.IndexOf("标识", StringComparison.OrdinalIgnoreCase) >= 0 ||
                value.IndexOf("通电检查", StringComparison.OrdinalIgnoreCase) >= 0 ||
                value.IndexOf("功能检查", StringComparison.OrdinalIgnoreCase) >= 0 ||
                value.IndexOf("目视检查", StringComparison.OrdinalIgnoreCase) >= 0 ||
                value.IndexOf("铭牌", StringComparison.OrdinalIgnoreCase) >= 0;
        }

        public static string TextDescriptionTitleKey(string value)
        {
            var text = (value ?? string.Empty).Trim();
            text = Regex.Replace(text,
                @"^\s*(?:\d+(?:\.\d+)*|[一二三四五六七八九十百千万]+)\s*[、.．)）:\：-]?\s*",
                string.Empty);
            return new string(text.Where(character => !char.IsWhiteSpace(character)).ToArray())
                .ToUpperInvariant();
        }

        public static bool IsDirectLimit(MeasurementRule rule)
        {
            if (rule == null || rule.StandardValueSource?.Range != null || rule.FixedStandardValue.HasValue ||
                rule.ManualStandardValues.Any(item => item?.Value.HasValue == true)) return false;
            if (!IsOrderedLimit(rule.RequirementOperator)) return false;
            var expression = (rule.ErrorFormula?.Formula ?? "").Trim();
            return expression.Length == 0 || Regex.IsMatch(expression,
                @"^=?\s*(?:\$?[A-Z]{1,3}\$?\d+|AVERAGE\(\s*\$?[A-Z]{1,3}\$?\d+(?:\s*:\s*\$?[A-Z]{1,3}\$?\d+)?\s*\))\s*$",
                RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
        }

        public static bool IsOrderedLimit(TechnicalRequirementOperator op)
        {
            return op == TechnicalRequirementOperator.LessThan || op == TechnicalRequirementOperator.LessThanOrEqual ||
                   op == TechnicalRequirementOperator.GreaterThan || op == TechnicalRequirementOperator.GreaterThanOrEqual;
        }

        public static bool IsCalibrationCurve(MeasurementRule rule)
        {
            return rule?.ItemKind == TemplateItemKind.CalibrationCurve;
        }

        public static bool IsTwoInputRelation(MeasurementRule rule)
        {
            return rule?.ItemKind == TemplateItemKind.TwoInputRelation;
        }

        public static TwoInputRelationOperation ResolveTwoInputOperation(MeasurementRule rule)
        {
            var name = (rule?.FieldAlias ?? rule?.FieldName ?? string.Empty);
            return name.IndexOf("比值", StringComparison.OrdinalIgnoreCase) >= 0 ||
                name.IndexOf("比例", StringComparison.OrdinalIgnoreCase) >= 0
                ? TwoInputRelationOperation.Ratio
                : TwoInputRelationOperation.Difference;
        }

        public static bool Satisfies(double value, double limit, TechnicalRequirementOperator op)
        {
            if (double.IsNaN(value) || double.IsInfinity(value) || double.IsNaN(limit) || double.IsInfinity(limit)) return false;
            switch (op)
            {
                case TechnicalRequirementOperator.LessThan: return value < limit;
                case TechnicalRequirementOperator.LessThanOrEqual: return value <= limit;
                case TechnicalRequirementOperator.GreaterThan: return value > limit;
                case TechnicalRequirementOperator.GreaterThanOrEqual: return value >= limit;
                default: return false;
            }
        }
    }
}
