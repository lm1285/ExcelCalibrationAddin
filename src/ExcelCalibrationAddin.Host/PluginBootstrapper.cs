using ExcelCalibrationAddin.Core.Models;
using ExcelCalibrationAddin.Core.Repositories;
using ExcelCalibrationAddin.Core.Services;
using ExcelCalibrationAddin.Host.Services;
using ExcelCalibrationAddin.Host.Templates;
using ExcelCalibrationAddin.Host.UseCases;

namespace ExcelCalibrationAddin.Host
{
    public sealed class PluginBootstrapper
    {
        public PluginBootstrapper(PluginConfiguration configuration)
        {
            Configuration = configuration;
            FingerprintBuilder = new TemplateFingerprintBuilder();
            FieldMatcher = new FieldMatcher();
            ParameterValueParser = new ParameterValueParser();
            NumberFormatInterpreter = new NumberFormatInterpreter();
            MeasurementRuleParameterResolver = new MeasurementRuleParameterResolver();
            LocalTemplateRuleCacheRepository = new LocalTemplateRuleCacheRepository(configuration.Cache.SqliteFile);
            LocalTemplateRuleCacheRepository.Initialize();
            MeasurementRuleDraftBuilder = new MeasurementRuleDraftBuilder(NumberFormatInterpreter);
            TemplateSaveService = new TemplateSaveService(LocalTemplateRuleCacheRepository);
        }

        public PluginConfiguration Configuration { get; }
        public TemplateFingerprintBuilder FingerprintBuilder { get; }
        public FieldMatcher FieldMatcher { get; }
        public ParameterValueParser ParameterValueParser { get; }
        public NumberFormatInterpreter NumberFormatInterpreter { get; }
        public MeasurementRuleParameterResolver MeasurementRuleParameterResolver { get; }
        public LocalTemplateRuleCacheRepository LocalTemplateRuleCacheRepository { get; }
        public MeasurementRuleDraftBuilder MeasurementRuleDraftBuilder { get; }
        public TemplateSaveService TemplateSaveService { get; }

        public SampleDataUseCase CreateSampleDataUseCase(IWorkbookSnapshotProvider snapshotProvider)
        {
            return new SampleDataUseCase(snapshotProvider, LocalTemplateRuleCacheRepository);
        }

        public PluginWorkflowOrchestrator CreateWorkflowOrchestrator(IWorkbookSnapshotProvider snapshotProvider, IWorkbookWriter workbookWriter)
        {
            var recognitionUseCase = new TemplateRecognitionUseCase(snapshotProvider, FingerprintBuilder, FieldMatcher);
            var generationUseCase = new GenerateMeasurementUseCase(
                generationConfiguration => new MeasurementValueGenerator(generationConfiguration),
                Configuration.Generation,
                workbookWriter,
                snapshotProvider,
                MeasurementRuleParameterResolver);
            return new PluginWorkflowOrchestrator(recognitionUseCase, generationUseCase, LocalTemplateRuleCacheRepository);
        }

    }
}
