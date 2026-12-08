using System;
using System.Collections.Generic;
using System.Diagnostics;
using ExcelCalibrationAddin.Contracts;
using ExcelCalibrationAddin.Core.Models;
using ExcelCalibrationAddin.Core.Repositories;

namespace ExcelCalibrationAddin.Host.UseCases
{
    public sealed class PluginWorkflowOrchestrator
    {
        private readonly TemplateRecognitionUseCase _recognitionUseCase;
        private readonly GenerateMeasurementUseCase _generationUseCase;
        private readonly LocalTemplateRuleCacheRepository _cacheRepository;

        public PluginWorkflowOrchestrator(
            TemplateRecognitionUseCase recognitionUseCase,
            GenerateMeasurementUseCase generationUseCase,
            LocalTemplateRuleCacheRepository cacheRepository)
        {
            _recognitionUseCase = recognitionUseCase;
            _generationUseCase = generationUseCase;
            _cacheRepository = cacheRepository;
        }

        public LocalRecognitionResult RecognizeAndMatchLocal()
        {
            RecognitionProgress.Report(5, "开始读取当前工作表...");
            var recognition = _recognitionUseCase.Execute();
            RecognitionProgress.Report(65, "正在匹配本机模板库...");
            var local = _cacheRepository.FindByExactOrLegacyCompatibleFingerprint(recognition.Fingerprint);
            RecognitionProgress.Report(100, "识别完成");

            return new LocalRecognitionResult
            {
                Recognition = recognition,
                Local = local
            };
        }

        public TemplateItemMatchResult MatchCurrentItems(IReadOnlyList<MeasurementRule> currentRules)
        {
            return _cacheRepository.MatchCurrentItems(currentRules);
        }

        internal TemplateItemMatchResult MatchCurrentItems(Func<CachedTemplateRule, TemplateItemMatchResult> matchTemplate)
        {
            return _cacheRepository.MatchCurrentItems(matchTemplate);
        }

        public CachedTemplateRule MatchLocalSubset(IReadOnlyList<MeasurementRule> currentRules)
        {
            return _cacheRepository.FindBestSubsetMatch(currentRules);
        }

        public GenerationWriteResult WriteGeneration(IReadOnlyList<MeasurementRule> rules)
        {
            return _generationUseCase.Write(rules);
        }

        public void SetSampleDataPoints(IEnumerable<SampleDataPoint> points)
        {
            _generationUseCase.SetSampleDataPoints(points);
        }

        public GenerationWriteResult WriteGeneration(IReadOnlyList<MeasurementRule> rules, GenerationConfiguration generationConfiguration,
            Action verifyBeforeCommit = null)
        {
            _generationUseCase.SetGenerationConfiguration(generationConfiguration);
            return _generationUseCase.Write(rules, verifyBeforeCommit);
        }

        public GenerationWriteResult WriteResolvedGeneration(IReadOnlyList<MeasurementRule> rules, GenerationConfiguration generationConfiguration)
        {
            _generationUseCase.SetGenerationConfiguration(generationConfiguration);
            return _generationUseCase.WriteResolved(rules);
        }

        public GenerationWriteResult WritePreResolvedGeneration(IReadOnlyList<MeasurementRule> rules, GenerationConfiguration generationConfiguration)
        {
            _generationUseCase.SetGenerationConfiguration(generationConfiguration);
            return _generationUseCase.WritePreResolved(rules);
        }
    }

    public static class RecognitionProgress
    {
        [ThreadStatic]
        private static Action<int, string> _currentReporter;

        public static void SetReporter(Action<int, string> reporter)
        {
            _currentReporter = reporter;
        }

        public static void ClearReporter()
        {
            _currentReporter = null;
        }

        public static void Report(int percent, string message)
        {
            Trace.WriteLine($"[Host] Progress {percent}% - {message}");
            _currentReporter?.Invoke(percent, message);
        }
    }

    public sealed class LocalRecognitionResult
    {
        public RecognitionResult Recognition { get; set; }
        public CachedTemplateRule Local { get; set; }
    }
}

