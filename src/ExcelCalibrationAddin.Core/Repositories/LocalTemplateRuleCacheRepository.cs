using System;
using System.Collections.Generic;
using System.Data.SQLite;
using System.IO;
using System.Linq;
using ExcelCalibrationAddin.Contracts;
using ExcelCalibrationAddin.Core.Models;
using Newtonsoft.Json;

namespace ExcelCalibrationAddin.Core.Repositories
{
    public sealed partial class LocalTemplateRuleCacheRepository
    {
        private const string SelectTemplates = @"SELECT template_name, exact_fingerprint, fuzzy_fingerprint,
    fingerprint_json, directory_metadata_json, rule_json, generation_config_json, status,
    template_id, template_version, deleted_at, updated_at";

        private readonly string _connectionString;

        public LocalTemplateRuleCacheRepository(string sqliteFilePath)
        {
            var fullPath = Path.GetFullPath(sqliteFilePath);
            Directory.CreateDirectory(Path.GetDirectoryName(fullPath) ?? ".");
            _connectionString = new SQLiteConnectionStringBuilder
            {
                DataSource = fullPath,
                Version = 3
            }.ConnectionString;
        }

        public void Initialize()
        {
            using (var connection = OpenConnection())
            using (var command = connection.CreateCommand())
            {
                command.CommandText = Services.LocalRuleCacheSchema.CreateRulesTable;
                command.ExecuteNonQuery();
                EnsureColumn(connection, "local_template_rules", "fingerprint_json", "TEXT");
                EnsureColumn(connection, "local_template_rules", "directory_metadata_json", "TEXT");
                EnsureColumn(connection, "local_template_rules", "generation_config_json", "TEXT");
                EnsureColumn(connection, "local_template_rules", "status", "INTEGER NOT NULL DEFAULT 0");
                EnsureColumn(connection, "local_template_rules", "deleted_at", "TEXT");
                MigrateLegacyTemplateColumns(connection);
                EnsureColumn(connection, "local_template_rules", "template_id", "TEXT");
                EnsureColumn(connection, "local_template_rules", "template_version", "INTEGER");
                command.CommandText = Services.LocalRuleCacheSchema.CreateTemplateVersionHistoryTable;
                command.ExecuteNonQuery();
                command.CommandText = Services.LocalRuleCacheSchema.CreateTemplateStatusHistoryTable;
                command.ExecuteNonQuery();
                command.CommandText = Services.LocalRuleCacheSchema.CreateSampleDataTables;
                command.ExecuteNonQuery();
                command.CommandText = Services.LocalRuleCacheSchema.CreateFormulaCatalogTables;
                command.ExecuteNonQuery();
                EnsureColumn(connection, "formula_rule_definitions", "Category", "TEXT NOT NULL DEFAULT 'Custom'");
                EnsureColumn(connection, "formula_rule_definitions", "SubCategory", "TEXT");
                EnsureColumn(connection, "template_formula_evidence", "MatchConfidence", "REAL DEFAULT 0.0");
                EnsureColumn(connection, "template_formula_evidence", "UserConfirmed", "INTEGER");
                command.CommandText = "CREATE INDEX IF NOT EXISTS IX_FormulaRule_Category ON formula_rule_definitions(Category, Status);";
                command.ExecuteNonQuery();
                command.CommandText = "PRAGMA foreign_keys = ON;";
                command.ExecuteNonQuery();
            }
        }

        public CachedTemplateRule FindByExactFingerprint(string exactFingerprint)
        {
            using (var connection = OpenConnection())
            using (var command = connection.CreateCommand())
            {
                command.CommandText = SelectTemplates + @"
FROM local_template_rules
WHERE exact_fingerprint = @exactFingerprint
ORDER BY updated_at DESC
LIMIT 1;";
                command.Parameters.AddWithValue("@exactFingerprint", exactFingerprint);

                using (var reader = command.ExecuteReader())
                {
                    if (!reader.Read())
                    {
                        return null;
                    }

                    return ReadCachedTemplateRule(reader);
                }
            }
        }

        public CachedTemplateRule FindByTemplateId(string templateId)
        {
            if (string.IsNullOrWhiteSpace(templateId))
            {
                return null;
            }

            using (var connection = OpenConnection())
            using (var command = connection.CreateCommand())
            {
                command.CommandText = SelectTemplates + @"
FROM local_template_rules
WHERE template_id = @templateId
ORDER BY updated_at DESC
LIMIT 1;";
                command.Parameters.AddWithValue("@templateId", templateId);
                using (var reader = command.ExecuteReader())
                {
                    return reader.Read() ? ReadCachedTemplateRule(reader) : null;
                }
            }
        }

        public CachedTemplateRule FindByExactOrLegacyCompatibleFingerprint(TemplateFingerprint fingerprint)
        {
            var exact = FindByExactFingerprint(fingerprint?.ExactFingerprint ?? string.Empty);
            if (exact != null)
            {
                exact.MatchScore = 100;
                exact.MatchReason = "exact fingerprint";
                return exact;
            }

            foreach (var candidate in ListSavedTemplates())
            {
                if (IsStructureCompatibleFingerprint(fingerprint, candidate?.Fingerprint))
                {
                    candidate.MatchScore = 100;
                    candidate.MatchReason = "structure signature";
                    return candidate;
                }

                if (!IsLegacyCompatibleFingerprint(fingerprint, candidate?.Fingerprint, candidate?.FuzzyFingerprint))
                {
                    continue;
                }

                candidate.MatchScore = 100;
                candidate.MatchReason = "legacy compatible fingerprint";
                return candidate;
            }

            return null;
        }

        public CachedTemplateRule FindBestMatch(TemplateFingerprint fingerprint, double minimumScore = 60)
        {
            var exact = FindByExactFingerprint(fingerprint?.ExactFingerprint ?? string.Empty);
            if (exact != null)
            {
                exact.MatchScore = 100;
                exact.MatchReason = "exact fingerprint";
                return exact;
            }

            using (var connection = OpenConnection())
            using (var command = connection.CreateCommand())
            {
                command.CommandText = SelectTemplates + @"
FROM local_template_rules
ORDER BY updated_at DESC;";

                CachedTemplateRule best = null;
                using (var reader = command.ExecuteReader())
                {
                    while (reader.Read())
                    {
                        var candidate = ReadCachedTemplateRule(reader);

                        var score = ScoreFingerprint(fingerprint, candidate.Fingerprint, candidate.FuzzyFingerprint);
                        if (score < minimumScore || (best != null && score <= best.MatchScore))
                        {
                            continue;
                        }

                        candidate.MatchScore = score;
                        candidate.MatchReason = "local fingerprint similarity";
                        best = candidate;
                    }
                }

                return best;
            }
        }

        public IReadOnlyList<CachedTemplateRule> ListSavedTemplates()
        {
            var templates = new List<CachedTemplateRule>();
            using (var connection = OpenConnection())
            using (var command = connection.CreateCommand())
            {
                command.CommandText = SelectTemplates + @"
FROM local_template_rules
ORDER BY updated_at DESC;";

                using (var reader = command.ExecuteReader())
                {
                    while (reader.Read())
                    {
                        templates.Add(ReadCachedTemplateRule(reader));
                    }
                }
            }

            return templates;
        }

        public void SaveTemplate(
            string templateName,
            TemplateFingerprint fingerprint,
            IReadOnlyList<MeasurementRule> rules,
            GenerationConfiguration generationConfiguration = null,
            bool createNew = false,
            TemplateDirectoryMetadata directoryMetadata = null,
            string targetTemplateId = null)
        {
            if (string.IsNullOrWhiteSpace(templateName))
            {
                throw new ArgumentException("模板名称不能为空。", nameof(templateName));
            }

            if (string.IsNullOrWhiteSpace(fingerprint?.ExactFingerprint))
            {
                throw new InvalidOperationException("当前识别结果缺少有效模板指纹，无法保存。");
            }

            var safeRules = (rules ?? new List<MeasurementRule>())
                .Where(rule => rule != null)
                .Select(CloneTemplateRule)
                .ToList();
            ValidateSavableTemplate(safeRules);

            var now = DateTime.UtcNow.ToString("o");
            var normalizedDirectoryMetadata = NormalizeDirectoryMetadata(directoryMetadata, templateName);
            var previous = string.IsNullOrWhiteSpace(targetTemplateId)
                ? FindByExactFingerprint(fingerprint.ExactFingerprint)
                : FindByTemplateId(targetTemplateId);
            var templateId = createNew
                ? $"template:{Guid.NewGuid():N}"
                : string.IsNullOrWhiteSpace(previous?.TemplateId)
                    ? fingerprint.ExactFingerprint
                    : previous.TemplateId;
            var version = Math.Max(1, (previous?.Version ?? 0) + 1);
            using (var connection = OpenConnection())
            using (var transaction = connection.BeginTransaction())
            using (var command = connection.CreateCommand())
            {
                command.Transaction = transaction;
                ArchiveTemplateVersion(connection, transaction, previous);
                if (!createNew && !string.IsNullOrWhiteSpace(targetTemplateId))
                {
                    command.CommandText = "DELETE FROM local_template_rules WHERE template_id = @targetTemplateId;";
                    command.Parameters.AddWithValue("@targetTemplateId", targetTemplateId);
                    command.ExecuteNonQuery();
                    command.Parameters.Clear();
                }

                if (!createNew)
                {
                    command.CommandText = @"
DELETE FROM local_template_rules
WHERE template_name = @templateName
  AND exact_fingerprint <> @exactFingerprint;";
                    command.Parameters.AddWithValue("@templateName", templateName.Trim());
                    command.Parameters.AddWithValue("@exactFingerprint", fingerprint.ExactFingerprint);
                    command.ExecuteNonQuery();
                    command.Parameters.Clear();
                }

                command.CommandText = @"
INSERT OR REPLACE INTO local_template_rules (
    id,
    template_name,
    exact_fingerprint,
    fuzzy_fingerprint,
    fingerprint_json,
    directory_metadata_json,
    rule_json,
    generation_config_json,
    status,
    template_id,
    template_version,
    deleted_at,
    updated_at
) VALUES (
    @id,
    @templateName,
    @exactFingerprint,
    @fuzzyFingerprint,
    @fingerprintJson,
    @directoryMetadataJson,
    @ruleJson,
    @generationConfigurationJson,
    @status,
    @templateId,
    @version,
    @deletedAt,
    @updatedAt
);";
                command.Parameters.AddWithValue("@id", createNew
                    ? $"{fingerprint.ExactFingerprint}:{Guid.NewGuid():N}"
                    : string.IsNullOrWhiteSpace(previous?.TemplateId)
                        ? fingerprint.ExactFingerprint
                        : previous.TemplateId);
                command.Parameters.AddWithValue("@templateName", templateName.Trim());
                command.Parameters.AddWithValue("@exactFingerprint", fingerprint.ExactFingerprint);
                command.Parameters.AddWithValue("@fuzzyFingerprint", fingerprint.FuzzyFingerprint ?? string.Empty);
                command.Parameters.AddWithValue("@fingerprintJson", JsonConvert.SerializeObject(fingerprint));
                command.Parameters.AddWithValue("@directoryMetadataJson", JsonConvert.SerializeObject(normalizedDirectoryMetadata));
                command.Parameters.AddWithValue("@ruleJson", JsonConvert.SerializeObject(safeRules));
                command.Parameters.AddWithValue(
                    "@generationConfigurationJson",
                    generationConfiguration == null ? string.Empty : JsonConvert.SerializeObject(generationConfiguration));
                command.Parameters.AddWithValue("@status", (int)TemplateLifecycleStatus.Enabled);
                command.Parameters.AddWithValue("@templateId", templateId);
                command.Parameters.AddWithValue("@version", version);
                command.Parameters.AddWithValue("@deletedAt", string.Empty);
                command.Parameters.AddWithValue("@updatedAt", now);
                command.ExecuteNonQuery();
                transaction.Commit();
            }
        }

        public bool UpdateTemplateGenerationConfiguration(string exactFingerprint, GenerationConfiguration generationConfiguration)
        {
            if (string.IsNullOrWhiteSpace(exactFingerprint))
            {
                return false;
            }

            using (var connection = OpenConnection())
            using (var command = connection.CreateCommand())
            {
                command.CommandText = @"
UPDATE local_template_rules
SET generation_config_json = @generationConfigurationJson,
    updated_at = @updatedAt
WHERE exact_fingerprint = @exactFingerprint;";
                command.Parameters.AddWithValue(
                    "@generationConfigurationJson",
                    generationConfiguration == null ? string.Empty : JsonConvert.SerializeObject(generationConfiguration));
                command.Parameters.AddWithValue("@updatedAt", DateTime.UtcNow.ToString("o"));
                command.Parameters.AddWithValue("@exactFingerprint", exactFingerprint);
                return command.ExecuteNonQuery() > 0;
            }
        }

        public bool UpdateTemplateStatus(string exactFingerprint, TemplateLifecycleStatus status)
        {
            if (string.IsNullOrWhiteSpace(exactFingerprint))
            {
                return false;
            }

            if (!Enum.IsDefined(typeof(TemplateLifecycleStatus), status)) return false;

            using (var connection = OpenConnection())
            using (var transaction = connection.BeginTransaction())
            using (var command = connection.CreateCommand())
            {
                command.Transaction = transaction;
                command.CommandText = @"SELECT status, template_id, template_version FROM local_template_rules WHERE exact_fingerprint = @exactFingerprint LIMIT 1;";
                command.Parameters.AddWithValue("@exactFingerprint", exactFingerprint);
                TemplateLifecycleStatus currentStatus;
                string templateId;
                int templateVersion;
                using (var reader = command.ExecuteReader())
                {
                    if (!reader.Read()) return false;
                    currentStatus = Enum.IsDefined(typeof(TemplateLifecycleStatus), Convert.ToInt32(reader[0]))
                        ? (TemplateLifecycleStatus)Convert.ToInt32(reader[0]) : TemplateLifecycleStatus.Enabled;
                    templateId = Convert.ToString(reader[1]);
                    templateVersion = reader[2] == DBNull.Value ? 0 : Convert.ToInt32(reader[2]);
                }
                if (currentStatus == status) { transaction.Commit(); return true; }
                if (currentStatus == TemplateLifecycleStatus.Obsolete && status != TemplateLifecycleStatus.Obsolete) return false;
                command.Parameters.Clear();
                command.CommandText = @"INSERT INTO local_template_status_history
 (id, exact_fingerprint, template_id, template_version, old_status, new_status, changed_at)
 VALUES (@id, @exactFingerprint, @templateId, @templateVersion, @oldStatus, @newStatus, @changedAt);";
                command.Parameters.AddWithValue("@id", Guid.NewGuid().ToString("N"));
                command.Parameters.AddWithValue("@exactFingerprint", exactFingerprint);
                command.Parameters.AddWithValue("@templateId", templateId ?? string.Empty);
                command.Parameters.AddWithValue("@templateVersion", templateVersion);
                command.Parameters.AddWithValue("@oldStatus", (int)currentStatus);
                command.Parameters.AddWithValue("@newStatus", (int)status);
                command.Parameters.AddWithValue("@changedAt", DateTime.UtcNow.ToString("o"));
                command.ExecuteNonQuery();
                command.Parameters.Clear();
                command.CommandText = @"
UPDATE local_template_rules
SET status = @status,
    deleted_at = @deletedAt,
    updated_at = @updatedAt
WHERE exact_fingerprint = @exactFingerprint
  AND NOT (status = @obsolete AND @status = @enabled);";
                command.Parameters.AddWithValue("@status", (int)status);
                command.Parameters.AddWithValue("@enabled", (int)TemplateLifecycleStatus.Enabled);
                command.Parameters.AddWithValue("@obsolete", (int)TemplateLifecycleStatus.Obsolete);
                command.Parameters.AddWithValue("@deletedAt", status == TemplateLifecycleStatus.Obsolete ? DateTime.UtcNow.ToString("o") : string.Empty);
                command.Parameters.AddWithValue("@updatedAt", DateTime.UtcNow.ToString("o"));
                command.Parameters.AddWithValue("@exactFingerprint", exactFingerprint);
                var updated = command.ExecuteNonQuery() > 0;
                if (updated) transaction.Commit();
                return updated;
            }
        }

        public bool DeleteTemplate(string exactFingerprint)
        {
            if (string.IsNullOrWhiteSpace(exactFingerprint))
            {
                return false;
            }

            // Retire the version in place so the published rule remains available
            // for audit and historical matching diagnostics.
            return UpdateTemplateStatus(exactFingerprint, TemplateLifecycleStatus.Obsolete);
        }

    }

    public sealed class CachedTemplateRule
    {
        public string TemplateName { get; set; } = string.Empty;
        public TemplateDirectoryMetadata DirectoryMetadata { get; set; } = new TemplateDirectoryMetadata();
        public string ExactFingerprint { get; set; } = string.Empty;
        public string FuzzyFingerprint { get; set; } = string.Empty;
        public TemplateFingerprint Fingerprint { get; set; }
        public List<MeasurementRule> Rules { get; set; } = new List<MeasurementRule>();
        public GenerationConfiguration GenerationConfiguration { get; set; }
        public string TemplateId { get; set; } = string.Empty;
        public int Version { get; set; }
        public DateTime? DeletedAt { get; set; }
        public DateTime UpdatedAt { get; set; }
        public TemplateLifecycleStatus Status { get; set; } = TemplateLifecycleStatus.Enabled;
        public double MatchScore { get; set; }
        public string MatchReason { get; set; } = string.Empty;
    }
}
