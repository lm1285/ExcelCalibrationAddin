using System;
using ExcelCalibrationAddin.Contracts;
using ExcelCalibrationAddin.Core.Services;
using ExcelCalibrationAddin.Host.ViewModels;

namespace ExcelCalibrationAddin.Host.Vsto
{
    public sealed partial class VstoAddinFacade
    {
        public string ExportTemplatePackage(string exactFingerprint, string path)
        {
            var template = _bootstrapper.LocalTemplateRuleCacheRepository.FindByExactFingerprint(exactFingerprint);
            if (template == null) throw new InvalidOperationException("未找到要导出的本地模板版本。");
            return new TemplatePackageExchangeService().Export(template, template.GenerationConfiguration, path);
        }

        public TemplateSaveResult ImportTemplatePackage(string path, bool createNew = true)
        {
            var package = new TemplatePackageExchangeService().Import(path);
            var template = package.Template;
            if (_bootstrapper.LocalTemplateRuleCacheRepository.FindByExactFingerprint(template.ExactFingerprint) != null)
                throw new InvalidOperationException("本机已存在相同模板指纹。请先在模板库中另存为新模板或明确处理当前版本，再导入模板包。");
            _bootstrapper.TemplateSaveService.Save(template.TemplateName, template.Fingerprint,
                template.Rules, package.Configuration ?? template.GenerationConfiguration, false,
                template.DirectoryMetadata, null);
            return new TemplateSaveResult { SavedToLocal = true, Message = "模板包已校验并导入本机模板库。" };
        }
    }
}
