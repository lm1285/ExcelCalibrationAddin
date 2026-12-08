using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using ExcelCalibrationAddin.Contracts;

namespace ExcelCalibrationAddin.Core.Services
{
    public static class TemplateTextNormalizer
    {
        private static readonly Regex NumberPrefix = new Regex(
            @"^\s*(?:第\s*)?(?:\d+(?:\s*[.．]\s*\d+)*|[一二三四五六七八九十百]+)\s*[、.．)）:：-]?\s*",
            RegexOptions.Compiled);

        private static readonly Regex Whitespace = new Regex(@"\s+", RegexOptions.Compiled);

        public static string Normalize(string text)
        {
            if (string.IsNullOrWhiteSpace(text)) return string.Empty;
            var value = text.Replace('\r', ' ').Replace('\n', ' ')
                .Replace('（', '(').Replace('）', ')')
                .Replace('：', ':').Replace('，', ',').Replace('％', '%')
                .Replace('－', '-').Replace('–', '-').Replace('—', '-');
            value = Whitespace.Replace(value, " ").Trim();
            return value.ToUpperInvariant();
        }

        public static string RemoveNumberPrefix(string text)
        {
            return NumberPrefix.Replace(Normalize(text), string.Empty).Trim();
        }

        public static string NormalizeTitle(string text)
        {
            var value = RemoveNumberPrefix(text);
            return new string(value.Where(character => !char.IsWhiteSpace(character)).ToArray());
        }

        public static IReadOnlyList<string> BuildTitlePath(IEnumerable<string> values)
        {
            return (values ?? Enumerable.Empty<string>())
                .Select(NormalizeTitle)
                .Where(value => !string.IsNullOrWhiteSpace(value))
                .ToList();
        }

        public static string BuildInstanceKey(string title, IEnumerable<string> context)
        {
            var baseKey = NormalizeTitle(title);
            var values = (context ?? Enumerable.Empty<string>())
                .Select(Normalize)
                .Where(value => !string.IsNullOrWhiteSpace(value))
                .SelectMany(ExtractLabeledValues)
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .OrderBy(value => value, StringComparer.OrdinalIgnoreCase)
                .ToList();
            return values.Count == 0 ? baseKey : baseKey + "|" + string.Join("|", values);
        }

        private static IEnumerable<string> ExtractLabeledValues(string value)
        {
            var match = Regex.Match(value,
                @"(?<label>ELEMENT|CHANNEL|WAVELENGTH|BAND|GAS|元素|通道|波长|波段|气体)\s*[:：=]?\s*(?<value>[A-Z0-9_.+\-/]+)",
                RegexOptions.IgnoreCase);
            if (match.Success && !string.IsNullOrWhiteSpace(match.Groups["value"].Value))
            {
                var label = match.Groups["label"].Value.ToUpperInvariant();
                switch (label)
                {
                    case "元素": label = "ELEMENT"; break;
                    case "通道": label = "CHANNEL"; break;
                    case "波长": label = "WAVELENGTH"; break;
                    case "波段": label = "BAND"; break;
                    case "气体": label = "GAS"; break;
                }
                yield return label + ":" + match.Groups["value"].Value.Trim().ToUpperInvariant();
            }
        }

        public static TemplateItemKind SuggestItemKind(string title)
        {
            var value = NormalizeTitle(title);
            if (string.IsNullOrWhiteSpace(value)) return TemplateItemKind.Unknown;
            if (ContainsAny(value, "外观", "标志", "标识", "通电检查", "功能检查"))
                return TemplateItemKind.TextDescription;
            if (ContainsAny(value, "曲线", "线性", "相关系数", "斜率", "截距"))
                return TemplateItemKind.CalibrationCurve;
            if (ContainsAny(value, "重复性", "稳定性", "漂移"))
                return TemplateItemKind.Repeatability;
            if (ContainsAny(value, "配套性", "差值", "比值", "差异"))
                return TemplateItemKind.TwoInputRelation;
            if (ContainsAny(value, "响应时间", "报警", "噪声", "杂散光", "平直度", "分辨力", "检出限"))
                return TemplateItemKind.DirectLimit;
            return TemplateItemKind.StandardComparison;
        }

        private static bool ContainsAny(string value, params string[] words)
        {
            return words.Any(word => value.IndexOf(word, StringComparison.OrdinalIgnoreCase) >= 0);
        }
    }
}
