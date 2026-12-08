using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Linq;
using System.Threading.Tasks;
using ExcelCalibrationAddin.Contracts;
using ExcelCalibrationAddin.Core.Models;
using ExcelCalibrationAddin.Host.Controllers;
using ExcelCalibrationAddin.Host.Interop;
using ExcelCalibrationAddin.Host.UseCases;
using ExcelCalibrationAddin.Host.ViewModels;

namespace ExcelCalibrationAddin.Host.Vsto
{
    public sealed partial class VstoAddinFacade
    {
        private static bool ShouldBlockFeatures(RecognitionAndDraftResult result)
        {
            return HasFingerprintFailure(result) || HasInactiveLocalTemplate(result);
        }

        private static bool HasFingerprintFailure(RecognitionAndDraftResult result)
        {
            return string.IsNullOrWhiteSpace(result?.Recognition?.Fingerprint?.ExactFingerprint);
        }

        private static bool HasInactiveLocalTemplate(RecognitionAndDraftResult result)
        {
            return result?.Local != null &&
                result.Local.Status != TemplateLifecycleStatus.Enabled;
        }

        private static string BuildTemplateDetail(RecognitionAndDraftResult result)
        {
            if (result.Local != null)
            {
                var detail = string.IsNullOrWhiteSpace(result.Local.TemplateName)
                    ? "命中本地模板"
                    : $"命中本地模板 {result.Local.TemplateName}";

                if (result.Local.Status == TemplateLifecycleStatus.Obsolete ||
                    result.Local.Status == TemplateLifecycleStatus.Disabled)
                {
                    return $"{detail} | 状态: {TranslateTemplateStatus(result.Local.Status)}";
                }

                if (result.Local.MatchScore < 100)
                {
                    return $"{detail} | 候选匹配, 需要用户确认后另存或重新识别";
                }

                return $"{detail} | 状态: 启用";
            }

            return result.Recognition.RecognizedFields.Count > 0
                ? "已提取模板字段, 但模板库中未找到足够接近的模板"
                : "未提取到可用于匹配的模板字段";
        }
        private static string ResolveTemplateId(RecognitionAndDraftResult result)
        {
            return result.Local?.TemplateId ?? string.Empty;
        }

        private static string ResolveTemplateName(RecognitionAndDraftResult result)
        {
            return result.Local?.TemplateName ?? string.Empty;
        }

        private GenerationConfiguration ResolveAppliedGenerationConfiguration(ExcelCalibrationAddin.Core.Repositories.CachedTemplateRule localTemplate)
        {
            return ExcelCalibrationAddin.Core.Services.GenerationConfigurationResolver.Resolve(
                _bootstrapper.Configuration?.Generation, localTemplate?.GenerationConfiguration).Configuration;
        }

        private GenerationConfiguration ResolveAppliedGenerationConfiguration(RecognitionAndDraftResult result)
        {
            return ExcelCalibrationAddin.Core.Services.GenerationConfigurationResolver.Resolve(_bootstrapper.Configuration?.Generation,
                result?.Local?.GenerationConfiguration).Configuration;
        }

        private static bool HasTemplateGenerationConfiguration(RecognitionAndDraftResult result)
        {
            return result?.Local?.GenerationConfiguration != null;
        }

        private static bool HasMatchedGenerationRules(RecognitionAndDraftResult result)
        {
            if (result?.ItemMatch?.Success != true || result?.DraftRules == null ||
                result.DraftRules.Count == 0 ||
                !result.DraftRules.Any(rule => rule?.IsEnabled == true && !MeasurementRuleSemantics.IsTextDescription(rule)) ||
                result.DraftRules.Any(rule => rule != null &&
                    !MeasurementRuleSemantics.IsTextDescription(rule) &&
                    !string.IsNullOrWhiteSpace(rule.RecognitionError)))
            {
                return false;
            }

            return result?.Local?.Rules != null &&
                    result.Local.Rules.Count > 0 &&
                    result.Local.Status == TemplateLifecycleStatus.Enabled &&
                    result.Local.MatchScore >= 100;
        }

        private static string TranslateTemplateStatus(TemplateLifecycleStatus status)
        {
            switch (status)
            {
                case TemplateLifecycleStatus.Disabled:
                    return "停用";
                case TemplateLifecycleStatus.Obsolete:
                    return "废止";
                default:
                    return "启用";
            }
        }

        private GenerationConfiguration ResolveCurrentGenerationConfiguration()
        {
            var store = new ExcelCalibrationAddin.Core.Services.GenerationConfigurationStore();
            return store.Clone(_bootstrapper.Configuration?.Generation);
        }

    }
}
