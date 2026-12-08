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
        private SQLiteConnection OpenConnection()
        {
            var connection = new SQLiteConnection(_connectionString);
            connection.Open();
            using (var command = connection.CreateCommand())
            {
                command.CommandText = "PRAGMA foreign_keys = ON;";
                command.ExecuteNonQuery();
            }
            return connection;
        }

        private static void EnsureColumn(SQLiteConnection connection, string tableName, string columnName, string columnType)
        {
            if (HasColumn(connection, tableName, columnName)) return;

            using (var command = connection.CreateCommand())
            {
                command.CommandText = $"ALTER TABLE {tableName} ADD COLUMN {columnName} {columnType};";
                command.ExecuteNonQuery();
            }
        }

        private static bool HasColumn(SQLiteConnection connection, string tableName, string columnName)
        {
            using (var command = connection.CreateCommand())
            {
                command.CommandText = $"PRAGMA table_info({tableName});";
                using (var reader = command.ExecuteReader())
                {
                    while (reader.Read())
                        if (string.Equals(reader["name"].ToString(), columnName, StringComparison.OrdinalIgnoreCase))
                            return true;
                }
            }
            return false;
        }

        private static void MigrateLegacyTemplateColumns(SQLiteConnection connection)
        {
            using (var transaction = connection.BeginTransaction())
            using (var command = connection.CreateCommand())
            {
                command.Transaction = transaction;
                const string table = "local_template_rules";
                if (HasColumn(connection, table, "remote_template_id"))
                {
                    if (HasColumn(connection, table, "local_sync_status"))
                    {
                        // The previous schema used status 2 for an unresolved sync conflict.
                        command.CommandText = "UPDATE local_template_rules SET status = @disabled WHERE status = @enabled AND local_sync_status = 2;";
                        command.Parameters.AddWithValue("@disabled", (int)TemplateLifecycleStatus.Disabled);
                        command.Parameters.AddWithValue("@enabled", (int)TemplateLifecycleStatus.Enabled);
                        command.ExecuteNonQuery();
                    }
                    command.CommandText = "ALTER TABLE local_template_rules RENAME COLUMN remote_template_id TO template_id;";
                    command.ExecuteNonQuery();
                }
                if (HasColumn(connection, table, "remote_version"))
                {
                    command.CommandText = "ALTER TABLE local_template_rules RENAME COLUMN remote_version TO template_version;";
                    command.ExecuteNonQuery();
                }
                transaction.Commit();
            }
        }

        private static TemplateFingerprint DeserializeFingerprint(string raw)
        {
            if (string.IsNullOrWhiteSpace(raw))
            {
                return null;
            }

            try
            {
                return JsonConvert.DeserializeObject<TemplateFingerprint>(raw);
            }
            catch
            {
                return null;
            }
        }

        private static TemplateDirectoryMetadata DeserializeDirectoryMetadata(string raw, string fallbackTemplateName)
        {
            try
            {
                var metadata = string.IsNullOrWhiteSpace(raw)
                    ? null
                    : JsonConvert.DeserializeObject<TemplateDirectoryMetadata>(raw);
                return NormalizeDirectoryMetadata(metadata, fallbackTemplateName);
            }
            catch
            {
                return NormalizeDirectoryMetadata(null, fallbackTemplateName);
            }
        }

        private static TemplateDirectoryMetadata NormalizeDirectoryMetadata(
            TemplateDirectoryMetadata metadata,
            string fallbackTemplateName)
        {
            metadata = metadata ?? new TemplateDirectoryMetadata();
            return new TemplateDirectoryMetadata
            {
                MeasurementDomain = string.IsNullOrWhiteSpace(metadata.MeasurementDomain)
                    ? "未分类"
                    : metadata.MeasurementDomain.Trim(),
                TemplateName = string.IsNullOrWhiteSpace(metadata.TemplateName)
                    ? (fallbackTemplateName ?? string.Empty).Trim()
                    : metadata.TemplateName.Trim(),
                VariantName = string.IsNullOrWhiteSpace(metadata.VariantName)
                    ? "默认方案"
                    : metadata.VariantName.Trim(),
                TemplateCode = (metadata.TemplateCode ?? string.Empty).Trim()
            };
        }

    }
}
