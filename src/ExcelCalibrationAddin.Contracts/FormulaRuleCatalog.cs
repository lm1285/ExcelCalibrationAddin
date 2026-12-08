using System;
using System.Collections.Generic;

namespace ExcelCalibrationAddin.Contracts
{
    public enum FormulaRuleLifecycleStatus
    {
        Draft,
        InReview,
        Approved,
        Retired
    }

    public enum FormulaEvidenceReviewStatus
    {
        Captured,
        Reviewed,
        Rejected
    }

    public enum FormulaExpressionNodeKind
    {
        Input,
        Constant,
        UnaryOperator,
        BinaryOperator,
        Function
    }

    public enum FormulaRuleCheckStatus
    {
        Valid,
        Invalid,
        NotReady
    }

    public sealed class FormulaRuleDefinition
    {
        public string RuleId { get; set; } = string.Empty;
        public int Version { get; set; } = 1;
        public string DisplayName { get; set; } = string.Empty;
        public string CategoryKey { get; set; } = string.Empty;
        public FormulaRuleLifecycleStatus Status { get; set; } = FormulaRuleLifecycleStatus.Draft;
        public string Description { get; set; } = string.Empty;
        public List<FormulaRuleInput> Inputs { get; set; } = new List<FormulaRuleInput>();
        public string OutputRole { get; set; } = string.Empty;
        public string OutputUnit { get; set; } = string.Empty;
        public FormulaExpressionNode Expression { get; set; }
        public List<FormulaRuleTestCase> TestCases { get; set; } = new List<FormulaRuleTestCase>();
        public string SourceReference { get; set; } = string.Empty;
        public DateTime UpdatedAtUtc { get; set; }
    }

    public sealed class FormulaRuleInput
    {
        public string Role { get; set; } = string.Empty;
        public string DisplayName { get; set; } = string.Empty;
        public string Unit { get; set; } = string.Empty;
        public bool IsRequired { get; set; } = true;
    }

    public sealed class FormulaExpressionNode
    {
        public FormulaExpressionNodeKind Kind { get; set; }
        public string Token { get; set; } = string.Empty;
        public string InputRole { get; set; } = string.Empty;
        public double? ConstantValue { get; set; }
        public List<FormulaExpressionNode> Arguments { get; set; } = new List<FormulaExpressionNode>();
    }

    public sealed class FormulaRuleTestCase
    {
        public string Name { get; set; } = string.Empty;
        public Dictionary<string, double> Inputs { get; set; } = new Dictionary<string, double>(StringComparer.OrdinalIgnoreCase);
        public double ExpectedResult { get; set; }
        public double AbsoluteTolerance { get; set; }
    }

    public sealed class TemplateFormulaEvidence
    {
        public string EvidenceId { get; set; } = Guid.NewGuid().ToString("N");
        public string TemplateFingerprint { get; set; } = string.Empty;
        public string CalibrationItemKey { get; set; } = string.Empty;
        public string WorksheetName { get; set; } = string.Empty;
        public string OutputRole { get; set; } = string.Empty;
        public string OutputRangeA1 { get; set; } = string.Empty;
        public string FormulaA1 { get; set; } = string.Empty;
        public string FormulaR1C1 { get; set; } = string.Empty;
        public string NormalizedStructure { get; set; } = string.Empty;
        public FormulaCapabilityReport Capabilities { get; set; }
        public List<FormulaReferenceBinding> References { get; set; } = new List<FormulaReferenceBinding>();
        public string RuleId { get; set; } = string.Empty;
        public int? RuleVersion { get; set; }
        public FormulaEvidenceReviewStatus ReviewStatus { get; set; } = FormulaEvidenceReviewStatus.Captured;
        public DateTime CapturedAtUtc { get; set; }
        public string Notes { get; set; } = string.Empty;
    }

    public sealed class FormulaReferenceBinding
    {
        public string WorksheetName { get; set; } = string.Empty;
        public string RangeA1 { get; set; } = string.Empty;
        public string SemanticRole { get; set; } = string.Empty;
    }
}
