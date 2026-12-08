using System;
using System.IO;
using System.Linq;
using System.Security.Cryptography;
using System.Text;
using ExcelCalibrationAddin.Core.Models;
using ExcelCalibrationAddin.Core.Repositories;
using Newtonsoft.Json;

namespace ExcelCalibrationAddin.Core.Services
{
    public sealed class TemplatePackage
    {
        public int SchemaVersion { get; set; } = 1;
        public string PackageId { get; set; } = Guid.NewGuid().ToString("N");
        public DateTime CreatedUtc { get; set; } = DateTime.UtcNow;
        public string ContentHash { get; set; } = string.Empty;
        public CachedTemplateRule Template { get; set; }
        public GenerationConfiguration Configuration { get; set; }
    }

    public sealed class TemplatePackageExchangeService
    {
        private const int CurrentSchemaVersion = 1;
        private const long MaxPackageBytes = 10 * 1024 * 1024;

        public string Export(CachedTemplateRule template, GenerationConfiguration configuration, string path)
        {
            if (template == null) throw new ArgumentNullException(nameof(template));
            if (string.IsNullOrWhiteSpace(path)) throw new ArgumentException("导出路径不能为空。", nameof(path));
            ValidateTemplate(template);
            var package = new TemplatePackage { Template = template, Configuration = configuration ?? template.GenerationConfiguration };
            package.ContentHash = ComputeHash(package);
            WriteAtomic(path, package);
            return package.ContentHash;
        }

        public TemplatePackage Import(string path)
        {
            if (string.IsNullOrWhiteSpace(path) || !File.Exists(path)) throw new FileNotFoundException("模板包不存在。", path);
            var info = new FileInfo(path);
            if (info.Length <= 0 || info.Length > MaxPackageBytes) throw new InvalidOperationException("模板包大小超出允许范围。");
            TemplatePackage package;
            try { package = JsonConvert.DeserializeObject<TemplatePackage>(File.ReadAllText(path, Encoding.UTF8)); }
            catch (Exception error) { throw new InvalidOperationException("模板包不是有效的 JSON。", error); }
            if (package == null || package.SchemaVersion != CurrentSchemaVersion || package.Template == null) throw new InvalidOperationException("模板包版本或内容无效。");
            var expected = package.ContentHash;
            package.ContentHash = string.Empty;
            var actual = ComputeHash(package);
            package.ContentHash = expected;
            if (!string.Equals(expected, actual, StringComparison.OrdinalIgnoreCase)) throw new InvalidOperationException("模板包内容哈希校验失败。");
            ValidateTemplate(package.Template);
            return package;
        }

        private static void ValidateTemplate(CachedTemplateRule template)
        {
            if (string.IsNullOrWhiteSpace(template.TemplateId) || template.Version <= 0 || string.IsNullOrWhiteSpace(template.ExactFingerprint)) throw new InvalidOperationException("模板包缺少不可变版本标识或指纹。");
            if (template.Rules == null || template.Rules.Count == 0) throw new InvalidOperationException("模板包没有规则。");
        }

        private static string ComputeHash(TemplatePackage package)
        {
            var payload = new { package.SchemaVersion, package.PackageId, package.CreatedUtc, package.Template, package.Configuration };
            using (var sha = SHA256.Create()) return Convert.ToBase64String(sha.ComputeHash(Encoding.UTF8.GetBytes(JsonConvert.SerializeObject(payload, Formatting.None))));
        }

        private static void WriteAtomic(string path, TemplatePackage package)
        {
            var directory = Path.GetDirectoryName(Path.GetFullPath(path));
            if (!string.IsNullOrWhiteSpace(directory)) Directory.CreateDirectory(directory);
            var temporary = path + ".tmp-" + Guid.NewGuid().ToString("N");
            try
            {
                var bytes = Encoding.UTF8.GetBytes(JsonConvert.SerializeObject(package, Formatting.Indented));
                using (var stream = new FileStream(temporary, FileMode.CreateNew, FileAccess.Write, FileShare.None, 4096, FileOptions.WriteThrough)) { stream.Write(bytes, 0, bytes.Length); stream.Flush(true); }
                if (File.Exists(path)) File.Replace(temporary, path, path + ".bak", true); else File.Move(temporary, path);
            }
            finally { if (File.Exists(temporary)) File.Delete(temporary); }
        }
    }
}
