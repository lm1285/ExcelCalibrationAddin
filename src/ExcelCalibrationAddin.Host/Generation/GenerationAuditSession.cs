using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading;
using ExcelCalibrationAddin.Host.UseCases;
using Newtonsoft.Json;

namespace ExcelCalibrationAddin.Host.Generation
{
    public sealed class GenerationAuditRecord
    {
        public int SchemaVersion { get; set; } = 1;
        public string OperationId { get; set; }
        public string AlgorithmVersion { get; set; } = "local-generation-2026-10-24-v1";
        public string AddinVersion { get; set; }
        public string Workbook { get; set; }
        public string TemplateFingerprint { get; set; }
        public DateTime StartedAtUtc { get; set; } = DateTime.UtcNow;
        public DateTime UpdatedAtUtc { get; set; }
        public string Status { get; set; } = "Prepared";
        public string Diagnostic { get; set; }
        public List<GenerationAuditAttempt> Attempts { get; set; } = new List<GenerationAuditAttempt>();
    }

    public sealed class GenerationAuditAttempt
    {
        public int Number { get; set; }
        public DateTime PreparedAtUtc { get; set; } = DateTime.UtcNow;
        // Exact candidates, addresses, resolved rule inputs and configuration
        // provide equivalent replay evidence without relying on Random internals.
        public List<RulePreview> Candidates { get; set; }
        public string Status { get; set; } = "CandidatesPrepared";
        public string Diagnostic { get; set; }
    }

    public sealed class GenerationAuditSession : IDisposable
    {
        private static readonly AsyncLocal<GenerationAuditSession> Ambient = new AsyncLocal<GenerationAuditSession>();
        private readonly GenerationAuditSession _previous;
        private readonly GenerationAuditRecord _record;
        private bool _disposed;
        public static GenerationAuditSession Current => Ambient.Value;
        public string RecordPath { get; }

        public GenerationAuditSession(string workbook, string addinVersion, string directory = null)
        {
            directory = directory ?? Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                "ExcelCalibrationAddin", "generation-audit");
            Directory.CreateDirectory(directory);
            _record = new GenerationAuditRecord { OperationId = Guid.NewGuid().ToString("N"), Workbook = workbook, AddinVersion = addinVersion };
            RecordPath = Path.Combine(directory, _record.OperationId + ".json");
            Persist(); // Refuse generation before writing when intent cannot be saved.
            _previous = Ambient.Value;
            Ambient.Value = this;
        }

        public void RecordCandidates(IReadOnlyList<RulePreview> previews, string fingerprint = null)
        {
            EnsureOpen();
            if (!string.IsNullOrWhiteSpace(fingerprint)) _record.TemplateFingerprint = fingerprint;
            // Freeze now: later rule edits must not rewrite previous attempts.
            var candidates = JsonConvert.DeserializeObject<List<RulePreview>>(JsonConvert.SerializeObject(previews));
            _record.Attempts.Add(new GenerationAuditAttempt { Number = _record.Attempts.Count + 1, Candidates = candidates });
            _record.Status = "CandidatesPrepared";
            Persist();
        }

        public void SetStatus(string status, string diagnostic = null)
        {
            EnsureOpen();
            _record.Status = status;
            _record.Diagnostic = diagnostic;
            var attempt = _record.Attempts.LastOrDefault();
            if (attempt != null) { attempt.Status = status; attempt.Diagnostic = diagnostic; }
            Persist();
        }

        public void SetTemplateFingerprint(string fingerprint)
        {
            EnsureOpen();
            _record.TemplateFingerprint = fingerprint;
            Persist();
        }

        private void EnsureOpen()
        {
            if (_disposed) throw new ObjectDisposedException(nameof(GenerationAuditSession));
        }

        private void Persist()
        {
            _record.UpdatedAtUtc = DateTime.UtcNow;
            var temporary = RecordPath + ".tmp";
            var bytes = new UTF8Encoding(false).GetBytes(JsonConvert.SerializeObject(_record, Formatting.Indented));
            using (var stream = new FileStream(temporary, FileMode.Create, FileAccess.Write, FileShare.None, 4096, FileOptions.WriteThrough))
            { stream.Write(bytes, 0, bytes.Length); stream.Flush(true); }
            if (File.Exists(RecordPath)) File.Replace(temporary, RecordPath, null);
            else File.Move(temporary, RecordPath);
        }

        public void Dispose()
        {
            if (_disposed) return;
            _disposed = true;
            Ambient.Value = _previous;
            // Nonterminal records survive crashes and are explicitly unresolved;
            // restarting must never replay them automatically.
        }
    }
}
