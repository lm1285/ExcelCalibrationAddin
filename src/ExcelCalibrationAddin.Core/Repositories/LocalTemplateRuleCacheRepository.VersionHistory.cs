using System;
using System.Collections.Generic;
using System.Data.SQLite;
using System.Linq;

namespace ExcelCalibrationAddin.Core.Repositories
{
    public sealed partial class LocalTemplateRuleCacheRepository
    {
        private static void ArchiveTemplateVersion(SQLiteConnection connection, SQLiteTransaction transaction, CachedTemplateRule previous)
        {
            if (previous == null || string.IsNullOrWhiteSpace(previous.TemplateId) || previous.Version <= 0) return;
            using (var command = connection.CreateCommand())
            {
                command.Transaction = transaction;
                command.CommandText = @"
INSERT OR IGNORE INTO local_template_rule_versions
 (id, template_name, exact_fingerprint, fuzzy_fingerprint, fingerprint_json, directory_metadata_json,
  rule_json, generation_config_json, status, template_id, template_version, deleted_at, updated_at, archived_at)
SELECT template_id || ':' || template_version, template_name, exact_fingerprint, fuzzy_fingerprint, fingerprint_json, directory_metadata_json,
       rule_json, generation_config_json, status, template_id, template_version, deleted_at, updated_at, @archivedAt
FROM local_template_rules
WHERE template_id = @templateId AND template_version = @version;";
                command.Parameters.AddWithValue("@templateId", previous.TemplateId);
                command.Parameters.AddWithValue("@version", previous.Version);
                command.Parameters.AddWithValue("@archivedAt", DateTime.UtcNow.ToString("o"));
                command.ExecuteNonQuery();
            }
        }

        public IReadOnlyList<CachedTemplateRule> ListTemplateVersions(string templateId)
        {
            if (string.IsNullOrWhiteSpace(templateId)) return new List<CachedTemplateRule>();
            var result = new List<CachedTemplateRule>();
            using (var connection = OpenConnection())
            using (var command = connection.CreateCommand())
            {
                command.CommandText = SelectTemplates + @"
FROM local_template_rule_versions
WHERE template_id = @templateId
ORDER BY template_version DESC;";
                command.Parameters.AddWithValue("@templateId", templateId);
                using (var reader = command.ExecuteReader()) while (reader.Read()) result.Add(ReadCachedTemplateRule(reader));
            }
            var current = FindByTemplateId(templateId);
            if (current != null && result.All(item => item.Version != current.Version)) result.Insert(0, current);
            return result;
        }

        public CachedTemplateRule FindTemplateVersion(string templateId, int version)
        {
            if (string.IsNullOrWhiteSpace(templateId) || version <= 0) return null;
            var current = FindByTemplateId(templateId);
            if (current != null && current.Version == version) return current;
            using (var connection = OpenConnection())
            using (var command = connection.CreateCommand())
            {
                command.CommandText = SelectTemplates + @"
FROM local_template_rule_versions
WHERE template_id = @templateId AND template_version = @version
LIMIT 1;";
                command.Parameters.AddWithValue("@templateId", templateId);
                command.Parameters.AddWithValue("@version", version);
                using (var reader = command.ExecuteReader()) return reader.Read() ? ReadCachedTemplateRule(reader) : null;
            }
        }
    }
}
