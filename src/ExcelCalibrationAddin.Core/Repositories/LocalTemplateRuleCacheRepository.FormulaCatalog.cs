using System;
using System.Collections.Generic;
using System.Data.SQLite;
using System.Linq;
using ExcelCalibrationAddin.Contracts;
using Newtonsoft.Json;

namespace ExcelCalibrationAddin.Core.Repositories
{
    public sealed partial class LocalTemplateRuleCacheRepository
    {
        public void SaveFormulaRuleDefinition(FormulaRuleDefinition definition)
        {
            ValidateFormulaRuleDefinition(definition);
            if (definition.Status == FormulaRuleLifecycleStatus.Approved)
            {
                var approvalCheck = new Services.FormulaRuleCatalogService().Validate(definition);
                if (approvalCheck.Status != FormulaRuleCheckStatus.Valid)
                {
                    throw new InvalidOperationException("公式规则未满足批准条件：" + string.Join("；", approvalCheck.Errors));
                }
            }

            definition.UpdatedAtUtc = DateTime.UtcNow;
            var json = JsonConvert.SerializeObject(definition);

            using (var connection = OpenConnection())
            using (var command = connection.CreateCommand())
            {
                command.CommandText = @"
INSERT OR REPLACE INTO formula_rule_definitions(RuleId,Version,Status,DefinitionJson,UpdatedAt)
VALUES(@ruleId,@version,@status,@json,@updatedAt);";
                command.Parameters.AddWithValue("@ruleId", definition.RuleId.Trim());
                command.Parameters.AddWithValue("@version", definition.Version);
                command.Parameters.AddWithValue("@status", (int)definition.Status);
                command.Parameters.AddWithValue("@json", json);
                command.Parameters.AddWithValue("@updatedAt", definition.UpdatedAtUtc.ToString("o"));
                command.ExecuteNonQuery();
            }
        }

        public FormulaRuleDefinition GetFormulaRuleDefinition(string ruleId, int version)
        {
            if (string.IsNullOrWhiteSpace(ruleId) || version < 1)
            {
                return null;
            }

            using (var connection = OpenConnection())
            using (var command = connection.CreateCommand())
            {
                command.CommandText = "SELECT DefinitionJson FROM formula_rule_definitions WHERE RuleId=@ruleId AND Version=@version;";
                command.Parameters.AddWithValue("@ruleId", ruleId.Trim());
                command.Parameters.AddWithValue("@version", version);
                var json = command.ExecuteScalar() as string;
                return string.IsNullOrWhiteSpace(json) ? null : JsonConvert.DeserializeObject<FormulaRuleDefinition>(json);
            }
        }

        public IReadOnlyList<FormulaRuleDefinition> ListFormulaRuleDefinitions(FormulaRuleLifecycleStatus? status = null)
        {
            var results = new List<FormulaRuleDefinition>();
            using (var connection = OpenConnection())
            using (var command = connection.CreateCommand())
            {
                command.CommandText = status.HasValue
                    ? "SELECT DefinitionJson FROM formula_rule_definitions WHERE Status=@status ORDER BY RuleId,Version DESC;"
                    : "SELECT DefinitionJson FROM formula_rule_definitions ORDER BY RuleId,Version DESC;";
                if (status.HasValue)
                {
                    command.Parameters.AddWithValue("@status", (int)status.Value);
                }

                using (var reader = command.ExecuteReader())
                {
                    while (reader.Read())
                    {
                        var json = Convert.ToString(reader[0]);
                        var definition = JsonConvert.DeserializeObject<FormulaRuleDefinition>(json);
                        if (definition != null)
                        {
                            results.Add(definition);
                        }
                    }
                }
            }

            return results;
        }

        public void SaveTemplateFormulaEvidence(TemplateFormulaEvidence evidence)
        {
            ValidateTemplateFormulaEvidence(evidence);
            evidence.EvidenceId = evidence.EvidenceId.Trim();
            evidence.CapturedAtUtc = evidence.CapturedAtUtc == default(DateTime) ? DateTime.UtcNow : evidence.CapturedAtUtc;
            var json = JsonConvert.SerializeObject(evidence);

            using (var connection = OpenConnection())
            using (var command = connection.CreateCommand())
            {
                command.CommandText = @"
INSERT OR REPLACE INTO template_formula_evidence(EvidenceId,TemplateFingerprint,CalibrationItemKey,ReviewStatus,EvidenceJson,CapturedAt)
VALUES(@evidenceId,@fingerprint,@itemKey,@status,@json,@capturedAt);";
                command.Parameters.AddWithValue("@evidenceId", evidence.EvidenceId);
                command.Parameters.AddWithValue("@fingerprint", evidence.TemplateFingerprint.Trim());
                command.Parameters.AddWithValue("@itemKey", evidence.CalibrationItemKey ?? string.Empty);
                command.Parameters.AddWithValue("@status", (int)evidence.ReviewStatus);
                command.Parameters.AddWithValue("@json", json);
                command.Parameters.AddWithValue("@capturedAt", evidence.CapturedAtUtc.ToString("o"));
                command.ExecuteNonQuery();
            }
        }

        public IReadOnlyList<TemplateFormulaEvidence> ListTemplateFormulaEvidence(string templateFingerprint, string calibrationItemKey = null)
        {
            if (string.IsNullOrWhiteSpace(templateFingerprint))
            {
                return new List<TemplateFormulaEvidence>();
            }

            var results = new List<TemplateFormulaEvidence>();
            using (var connection = OpenConnection())
            using (var command = connection.CreateCommand())
            {
                command.CommandText = string.IsNullOrWhiteSpace(calibrationItemKey)
                    ? "SELECT EvidenceJson FROM template_formula_evidence WHERE TemplateFingerprint=@fingerprint ORDER BY CapturedAt;"
                    : "SELECT EvidenceJson FROM template_formula_evidence WHERE TemplateFingerprint=@fingerprint AND CalibrationItemKey=@itemKey ORDER BY CapturedAt;";
                command.Parameters.AddWithValue("@fingerprint", templateFingerprint.Trim());
                if (!string.IsNullOrWhiteSpace(calibrationItemKey))
                {
                    command.Parameters.AddWithValue("@itemKey", calibrationItemKey.Trim());
                }

                using (var reader = command.ExecuteReader())
                {
                    while (reader.Read())
                    {
                        var json = Convert.ToString(reader[0]);
                        var evidence = JsonConvert.DeserializeObject<TemplateFormulaEvidence>(json);
                        if (evidence != null)
                        {
                            results.Add(evidence);
                        }
                    }
                }
            }

            return results;
        }

        private static void ValidateFormulaRuleDefinition(FormulaRuleDefinition definition)
        {
            if (definition == null) throw new ArgumentNullException(nameof(definition));
            if (string.IsNullOrWhiteSpace(definition.RuleId)) throw new ArgumentException("公式规则 ID 不能为空。", nameof(definition));
            if (definition.Version < 1) throw new ArgumentOutOfRangeException(nameof(definition), "公式规则版本必须大于零。");
            if (string.IsNullOrWhiteSpace(definition.DisplayName)) throw new ArgumentException("公式规则名称不能为空。", nameof(definition));
            if (string.IsNullOrWhiteSpace(definition.CategoryKey)) throw new ArgumentException("公式规则类别不能为空。", nameof(definition));
            if (definition.Expression == null) throw new ArgumentException("公式规则表达式不能为空。", nameof(definition));
        }

        private static void ValidateTemplateFormulaEvidence(TemplateFormulaEvidence evidence)
        {
            if (evidence == null) throw new ArgumentNullException(nameof(evidence));
            if (string.IsNullOrWhiteSpace(evidence.EvidenceId)) throw new ArgumentException("公式样本 ID 不能为空。", nameof(evidence));
            if (string.IsNullOrWhiteSpace(evidence.TemplateFingerprint)) throw new ArgumentException("模板指纹不能为空。", nameof(evidence));
            if (string.IsNullOrWhiteSpace(evidence.WorksheetName)) throw new ArgumentException("工作表名称不能为空。", nameof(evidence));
            if (string.IsNullOrWhiteSpace(evidence.OutputRangeA1)) throw new ArgumentException("公式结果区域不能为空。", nameof(evidence));
            if (string.IsNullOrWhiteSpace(evidence.FormulaA1) && string.IsNullOrWhiteSpace(evidence.FormulaR1C1))
            {
                throw new ArgumentException("至少需要保存一种 Excel 公式表示。", nameof(evidence));
            }
        }
    }
}
