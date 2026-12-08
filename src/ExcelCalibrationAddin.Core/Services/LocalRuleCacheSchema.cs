namespace ExcelCalibrationAddin.Core.Services
{
    public static class LocalRuleCacheSchema
    {
        public const string CreateRulesTable = @"
CREATE TABLE IF NOT EXISTS local_template_rules (
    id TEXT PRIMARY KEY,
    template_name TEXT NOT NULL,
    exact_fingerprint TEXT NOT NULL,
    fuzzy_fingerprint TEXT,
    fingerprint_json TEXT,
    directory_metadata_json TEXT,
    rule_json TEXT NOT NULL,
    generation_config_json TEXT,
    status INTEGER NOT NULL DEFAULT 0,
    template_id TEXT,
    template_version INTEGER,
    deleted_at TEXT,
    updated_at TEXT NOT NULL
);";

        public const string CreateTemplateVersionHistoryTable = @"
CREATE TABLE IF NOT EXISTS local_template_rule_versions (
    id TEXT PRIMARY KEY,
    template_name TEXT NOT NULL,
    exact_fingerprint TEXT NOT NULL,
    fuzzy_fingerprint TEXT,
    fingerprint_json TEXT,
    directory_metadata_json TEXT,
    rule_json TEXT NOT NULL,
    generation_config_json TEXT,
    status INTEGER NOT NULL DEFAULT 0,
    template_id TEXT,
    template_version INTEGER NOT NULL,
    deleted_at TEXT,
    updated_at TEXT NOT NULL,
    archived_at TEXT NOT NULL,
    UNIQUE(template_id, template_version)
);";

        public const string CreateTemplateStatusHistoryTable = @"
CREATE TABLE IF NOT EXISTS local_template_status_history (
    id TEXT PRIMARY KEY,
    exact_fingerprint TEXT NOT NULL,
    template_id TEXT,
    template_version INTEGER,
    old_status INTEGER NOT NULL,
    new_status INTEGER NOT NULL,
    changed_at TEXT NOT NULL
); ";

        public const string CreateSampleDataTables = @"
CREATE TABLE IF NOT EXISTS SampleDataVersion (
    Id INTEGER PRIMARY KEY AUTOINCREMENT,
    TemplateFingerprint TEXT NOT NULL,
    CreatedAt TEXT NOT NULL,
    Remark TEXT
);
CREATE TABLE IF NOT EXISTS TemplateSampleData (
    Id INTEGER PRIMARY KEY AUTOINCREMENT,
    VersionId INTEGER NOT NULL,
    CalibrationItemName TEXT NOT NULL,
    CalibrationItemKey TEXT,
    FOREIGN KEY (VersionId) REFERENCES SampleDataVersion(Id) ON DELETE CASCADE
);
CREATE TABLE IF NOT EXISTS SampleDataPoint (
    Id INTEGER PRIMARY KEY AUTOINCREMENT,
    SampleDataId INTEGER NOT NULL,
    PointIndex INTEGER NOT NULL,
    SourceRow INTEGER,
    SourceColumn INTEGER,
    StandardValue REAL NULL,
    MeasurementValues TEXT NOT NULL,
    DecimalPlaces INTEGER NOT NULL,
    FOREIGN KEY (SampleDataId) REFERENCES TemplateSampleData(Id) ON DELETE CASCADE
);
CREATE INDEX IF NOT EXISTS IX_SampleDataVersion_Template ON SampleDataVersion(TemplateFingerprint, CreatedAt);
CREATE INDEX IF NOT EXISTS IX_TemplateSampleData_Version ON TemplateSampleData(VersionId);
CREATE INDEX IF NOT EXISTS IX_SampleDataPoint_Item ON SampleDataPoint(SampleDataId, PointIndex);";

        public const string CreateFormulaCatalogTables = @"
CREATE TABLE IF NOT EXISTS formula_rule_definitions (
    RuleId TEXT NOT NULL,
    Version INTEGER NOT NULL,
    Status INTEGER NOT NULL,
    Category TEXT NOT NULL DEFAULT 'Custom',
    SubCategory TEXT,
    DefinitionJson TEXT NOT NULL,
    UpdatedAt TEXT NOT NULL,
    PRIMARY KEY (RuleId, Version)
);
CREATE TABLE IF NOT EXISTS template_formula_evidence (
    EvidenceId TEXT PRIMARY KEY,
    TemplateFingerprint TEXT NOT NULL,
    CalibrationItemKey TEXT NOT NULL DEFAULT '',
    ReviewStatus INTEGER NOT NULL DEFAULT 0,
    MatchConfidence REAL DEFAULT 0.0,
    UserConfirmed INTEGER DEFAULT NULL,
    EvidenceJson TEXT NOT NULL,
    CapturedAt TEXT NOT NULL
);
CREATE INDEX IF NOT EXISTS IX_FormulaEvidence_TemplateItem ON template_formula_evidence(TemplateFingerprint, CalibrationItemKey);";
    }
}
