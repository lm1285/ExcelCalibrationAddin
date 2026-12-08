using System;
using System.Collections.Generic;
using ExcelCalibrationAddin.Contracts;
using ExcelCalibrationAddin.Core.Models;
using ExcelCalibrationAddin.Core.Repositories;
using ExcelCalibrationAddin.Host.ViewModels;

namespace ExcelCalibrationAddin.Host.Templates
{
    public sealed class TemplateSaveService
    {
        private readonly LocalTemplateRuleCacheRepository _repository;

        public TemplateSaveService(LocalTemplateRuleCacheRepository repository)
        {
            _repository = repository ?? throw new ArgumentNullException(nameof(repository));
        }

        public TemplateSaveResult Save(
            string templateName,
            TemplateFingerprint fingerprint,
            IReadOnlyList<MeasurementRule> rules,
            GenerationConfiguration generationConfiguration,
            bool createNew,
            TemplateDirectoryMetadata directoryMetadata = null,
            string targetTemplateId = null)
        {
            _repository.ValidateTemplateForSave(rules);
            _repository.SaveTemplate(templateName, fingerprint, TemplateRulePersistencePreparer.Prepare(rules),
                generationConfiguration, createNew, directoryMetadata, targetTemplateId);
            return new TemplateSaveResult { SavedToLocal = true, Message = "模板已保存到本机模板库。" };
        }
    }
}
