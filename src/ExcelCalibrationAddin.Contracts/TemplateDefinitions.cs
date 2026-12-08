using System.Collections.Generic;
using System.Linq;

namespace ExcelCalibrationAddin.Contracts
{
    public enum TemplateRegionRole
    {
        Unknown,
        StandardValue,
        MeasurementValue,
        AverageValue,
        ErrorValue,
        TechnicalRequirement,
        RangeValue,
        Uncertainty,
        Result,
        SetpointValue,
        CurveStandardSeries,
        CurveMeasurementSeries,
        CurveSlope,
        CurveIntercept,
        CurveCorrelation
    }

    public enum TemplateUnitSource
    {
        None,
        CellDisplay,
        CellFormat,
        RegionHeader,
        FieldHeader,
        FormulaBranch
    }

    public sealed class TemplateFieldDefinition
    {
        // Version 2 denotes a location-only template.  Runtime values such as
        // current formulas, units and requirement values are read from the
        // workbook during generation and must not be treated as authoritative
        // persisted data.
        public int SchemaVersion { get; set; } = 2;
        public int RecognitionSchemaVersion { get; set; } = 1;
        public string ProjectName { get; set; } = string.Empty;
        public TemplateItemKind ItemKind { get; set; } = TemplateItemKind.Unknown;
        public string InstanceKey { get; set; } = string.Empty;
        public CellRange SectionRange { get; set; }
        public List<TemplateHeaderDefinition> Headers { get; set; } = new List<TemplateHeaderDefinition>();
        public List<TemplateHeaderDefinition> RowHeaders { get; set; } = new List<TemplateHeaderDefinition>();
        public List<TemplateRegionDefinition> Regions { get; set; } = new List<TemplateRegionDefinition>();
        public List<MeasurementGroup> MeasurementGroups { get; set; } = new List<MeasurementGroup>();
        public List<FieldBinding> Bindings { get; set; } = new List<FieldBinding>();
        public List<string> Diagnostics { get; set; } = new List<string>();
    }

    /// <summary>Stable field role persisted by template recognition.</summary>
    public sealed class TemplateFieldLocation
    {
        public TemplateRegionRole Role { get; set; }
        public CellRange Range { get; set; }
        public CellRange HeaderRange { get; set; }
        public int? RowOrdinal { get; set; }
        public int? ColumnOrdinal { get; set; }
        public string AssociationKey { get; set; } = string.Empty;
        public HeaderAxis Axis { get; set; } = HeaderAxis.Unknown;
        public FieldCardinality Cardinality { get; set; } = FieldCardinality.Unknown;
    }

    public sealed class TemplateHeaderDefinition
    {
        public int Level { get; set; }
        public int Row { get; set; }
        public int Column { get; set; }
        public HeaderAxis Axis { get; set; } = HeaderAxis.Column;
        public CellRange Range { get; set; }
        public string Text { get; set; } = string.Empty;
        public string Unit { get; set; } = string.Empty;
        public string NumberFormat { get; set; } = string.Empty;
    }

    public sealed class TemplateRegionDefinition
    {
        public TemplateRegionRole Role { get; set; }
        public HeaderAxis Axis { get; set; } = HeaderAxis.Unknown;
        public FieldCardinality Cardinality { get; set; } = FieldCardinality.Unknown;
        public string BindingId { get; set; } = string.Empty;
        public CellRange Range { get; set; }
        public CellRange HeaderRange { get; set; }
        public List<string> HeaderPath { get; set; } = new List<string>();
        public string Unit { get; set; } = string.Empty;
        public List<string> Units { get; set; } = new List<string>();
        public TemplateUnitSource UnitSource { get; set; }
        public string NumberFormat { get; set; } = string.Empty;
        public CellRange OperatorRange { get; set; }
        public CellRange ValueRange { get; set; }
        public List<TemplateRequirementValue> RequirementValues { get; set; } = new List<TemplateRequirementValue>();
        public TemplateFormulaDefinition Formula { get; set; }
        public List<TemplateFormulaDefinition> FormulaVariants { get; set; } = new List<TemplateFormulaDefinition>();
    }

    public sealed class TemplateRequirementValue
    {
        public CellRange Range { get; set; }
        public TechnicalRequirementOperator Operator { get; set; }
        public double? Value { get; set; }
        public double? NegativeValue { get; set; }
        public double? PositiveValue { get; set; }
        public string Unit { get; set; } = string.Empty;
        public string DisplayText { get; set; } = string.Empty;
        public string NumberFormat { get; set; } = string.Empty;
    }

    public sealed class TemplateFormulaDefinition
    {
        public string Formula { get; set; } = string.Empty;
        public string FormulaR1C1 { get; set; } = string.Empty;
        public bool IsConditional { get; set; }
        public bool IsFullyParsed { get; set; }
        public FormulaCapabilityReport Capabilities { get; set; }
        public List<TemplateFormulaReference> References { get; set; } = new List<TemplateFormulaReference>();
        public List<TemplateFormulaBranch> Branches { get; set; } = new List<TemplateFormulaBranch>();
    }

    public sealed class TemplateFormulaReference
    {
        public string Token { get; set; } = string.Empty;
        public string SheetName { get; set; } = string.Empty;
        public CellRange Range { get; set; }
        public TemplateRegionRole Role { get; set; }
    }

    public sealed class TemplateFormulaBranch
    {
        public string Condition { get; set; } = string.Empty;
        public string ValueExpression { get; set; } = string.Empty;
        public string DisplayText { get; set; } = string.Empty;
        public double? NumericValue { get; set; }
        public TechnicalRequirementOperator Operator { get; set; }
        public string Unit { get; set; } = string.Empty;
    }

    public static class TemplateDefinitionCloner
    {
        public static TemplateFieldDefinition Clone(TemplateFieldDefinition source)
        {
            if (source == null)
            {
                return null;
            }

            return new TemplateFieldDefinition
            {
                SchemaVersion = source.SchemaVersion,
                RecognitionSchemaVersion = source.RecognitionSchemaVersion,
                ProjectName = source.ProjectName,
                ItemKind = source.ItemKind,
                InstanceKey = source.InstanceKey,
                SectionRange = CloneRange(source.SectionRange),
                Headers = (source.Headers ?? new List<TemplateHeaderDefinition>())
                    .Where(item => item != null)
                    .Select(CloneHeader)
                    .ToList(),
                RowHeaders = (source.RowHeaders ?? new List<TemplateHeaderDefinition>())
                    .Where(item => item != null)
                    .Select(CloneHeader)
                    .ToList(),
                Regions = (source.Regions ?? new List<TemplateRegionDefinition>())
                    .Where(item => item != null)
                    .Select(CloneRegion)
                    .ToList(),
                MeasurementGroups = (source.MeasurementGroups ?? new List<MeasurementGroup>())
                    .Where(item => item != null)
                    .Select(CloneMeasurementGroup)
                    .ToList(),
                Bindings = (source.Bindings ?? new List<FieldBinding>())
                    .Where(item => item != null)
                    .Select(CloneBinding)
                    .ToList(),
                Diagnostics = new List<string>(source.Diagnostics ?? new List<string>())
            };
        }

        private static TemplateHeaderDefinition CloneHeader(TemplateHeaderDefinition source)
        {
            return new TemplateHeaderDefinition
            {
                Level = source.Level,
                Row = source.Row,
                Column = source.Column,
                Axis = source.Axis,
                Range = CloneRange(source.Range),
                Text = source.Text,
                Unit = source.Unit,
                NumberFormat = source.NumberFormat
            };
        }

        private static TemplateRegionDefinition CloneRegion(TemplateRegionDefinition source)
        {
            return new TemplateRegionDefinition
            {
                Role = source.Role,
                Axis = source.Axis,
                Cardinality = source.Cardinality,
                BindingId = source.BindingId,
                Range = CloneRange(source.Range),
                HeaderRange = CloneRange(source.HeaderRange),
                HeaderPath = (source.HeaderPath ?? new List<string>()).ToList(),
                Unit = source.Unit,
                Units = (source.Units ?? new List<string>()).ToList(),
                UnitSource = source.UnitSource,
                NumberFormat = source.NumberFormat,
                OperatorRange = CloneRange(source.OperatorRange),
                ValueRange = CloneRange(source.ValueRange),
                RequirementValues = (source.RequirementValues ?? new List<TemplateRequirementValue>())
                    .Where(item => item != null)
                    .Select(item => new TemplateRequirementValue
                    {
                        Range = CloneRange(item.Range),
                        Operator = item.Operator,
                        Value = item.Value,
                        NegativeValue = item.NegativeValue,
                        PositiveValue = item.PositiveValue,
                        Unit = item.Unit,
                        DisplayText = item.DisplayText,
                        NumberFormat = item.NumberFormat
                    })
                    .ToList(),
                Formula = CloneFormula(source.Formula),
                FormulaVariants = (source.FormulaVariants ?? new List<TemplateFormulaDefinition>())
                    .Where(item => item != null)
                    .Select(CloneFormula)
                    .ToList()
            };
        }

        private static TemplateFormulaDefinition CloneFormula(TemplateFormulaDefinition source)
        {
            if (source == null)
            {
                return null;
            }

            return new TemplateFormulaDefinition
            {
                Formula = source.Formula,
                FormulaR1C1 = source.FormulaR1C1,
                IsConditional = source.IsConditional,
                IsFullyParsed = source.IsFullyParsed,
                Capabilities = CloneCapabilities(source.Capabilities),
                References = (source.References ?? new List<TemplateFormulaReference>())
                    .Where(item => item != null)
                    .Select(item => new TemplateFormulaReference
                    {
                        Token = item.Token,
                        SheetName = item.SheetName,
                        Range = CloneRange(item.Range),
                        Role = item.Role
                    })
                    .ToList(),
                Branches = (source.Branches ?? new List<TemplateFormulaBranch>())
                    .Where(item => item != null)
                    .Select(item => new TemplateFormulaBranch
                    {
                        Condition = item.Condition,
                        ValueExpression = item.ValueExpression,
                        DisplayText = item.DisplayText,
                        NumericValue = item.NumericValue,
                        Operator = item.Operator,
                        Unit = item.Unit
                    })
                    .ToList()
            };
        }

        private static CellRange CloneRange(CellRange source)
        {
            if (source == null)
            {
                return null;
            }

            return new CellRange
            {
                SheetName = source.SheetName,
                StartRow = source.StartRow,
                EndRow = source.EndRow,
                StartColumn = source.StartColumn,
                EndColumn = source.EndColumn
            };
        }

        public static FormulaCapabilityReport CloneCapabilities(FormulaCapabilityReport source)
        {
            if (source == null) return null;
            return new FormulaCapabilityReport { Location = source.Location, Formula = source.Formula, Evidence = source.Evidence,
                Structure = source.Structure, CurrentValue = source.CurrentValue, FeasibleDomain = source.FeasibleDomain,
                CandidateValidation = source.CandidateValidation, Diagnostics = new List<string>(source.Diagnostics) };
        }

        private static FieldBinding CloneBinding(FieldBinding source)
        {
            return new FieldBinding
            {
                BindingId = source.BindingId,
                Role = source.Role,
                Region = CloneRange(source.Region),
                LogicalCells = (source.LogicalCells ?? new List<CellAddress>()).Where(item => item != null)
                    .Select(item => new CellAddress { Row = item.Row, Column = item.Column }).ToList(),
                HeaderPath = new List<string>(source.HeaderPath ?? new List<string>()),
                Axis = source.Axis,
                Cardinality = source.Cardinality,
                Unit = source.Unit,
                NumberFormat = source.NumberFormat,
                Source = source.Source,
                Status = source.Status,
                Confidence = source.Confidence,
                FormulaEvidence = new List<string>(source.FormulaEvidence ?? new List<string>()),
                Diagnostics = new List<string>(source.Diagnostics ?? new List<string>())
            };
        }

        private static MeasurementGroup CloneMeasurementGroup(MeasurementGroup source)
        {
            return new MeasurementGroup
            {
                GroupId = source.GroupId,
                Kind = source.Kind,
                PrimaryAxis = source.PrimaryAxis,
                Points = (source.Points ?? new List<MeasurementPoint>()).Where(item => item != null)
                    .Select(CloneMeasurementPoint).ToList(),
                Bindings = (source.Bindings ?? new List<FieldBinding>()).Where(item => item != null)
                    .Select(CloneBinding).ToList(),
                Judgements = TemplateDefinitionCloner.CloneJudgements(source.Judgements),
                SharedBy = new List<string>(source.SharedBy ?? new List<string>()),
                Status = source.Status,
                Diagnostics = new List<string>(source.Diagnostics ?? new List<string>())
            };
        }

        private static MeasurementPoint CloneMeasurementPoint(MeasurementPoint source)
        {
            return new MeasurementPoint
            {
                PointId = source.PointId,
                ItemId = source.ItemId,
                GroupId = source.GroupId,
                InstanceKey = source.InstanceKey,
                Ordinal = source.Ordinal,
                Bindings = (source.Bindings ?? new List<FieldBinding>()).Where(item => item != null)
                    .Select(CloneBinding).ToList(),
                MeasurementCells = (source.MeasurementCells ?? new List<CellAddress>()).Where(item => item != null)
                    .Select(item => new CellAddress { Row = item.Row, Column = item.Column }).ToList(),
                Diagnostics = new List<string>(source.Diagnostics ?? new List<string>()),
                Status = source.Status
            };
        }

        private static List<MeasurementJudgementConstraint> CloneJudgements(IEnumerable<MeasurementJudgementConstraint> source)
        {
            return (source ?? Enumerable.Empty<MeasurementJudgementConstraint>()).Where(item => item != null)
                .Select(item => new MeasurementJudgementConstraint
                {
                    Name = item.Name,
                    ErrorSource = CloneParameterSource(item.ErrorSource),
                    MpeSource = CloneParameterSource(item.MpeSource),
                    ResultSource = CloneParameterSource(item.ResultSource),
                    ErrorType = item.ErrorType,
                    FixedMpe = item.FixedMpe,
                    FixedNegativeTolerance = item.FixedNegativeTolerance,
                    FixedPositiveTolerance = item.FixedPositiveTolerance,
                    RequirementOperator = item.RequirementOperator,
                    ErrorFormula = CloneErrorFormula(item.ErrorFormula)
                }).ToList();
        }

        private static ParameterSource CloneParameterSource(ParameterSource source)
        {
            return source == null ? null : new ParameterSource
            {
                Name = source.Name,
                Range = CloneRange(source.Range),
                ValuePattern = source.ValuePattern
            };
        }

        private static ErrorFormulaInfo CloneErrorFormula(ErrorFormulaInfo source)
        {
            if (source == null) return null;
            return new ErrorFormulaInfo
            {
                HasFormula = source.HasFormula,
                Formula = source.Formula,
                ReferencesMeasurement = source.ReferencesMeasurement,
                ReferencesStandardValue = source.ReferencesStandardValue,
                ReferencesAverage = source.ReferencesAverage,
                AverageFormulaResolved = source.AverageFormulaResolved,
                AverageFormula = source.AverageFormula,
                TechnicalRequirementFormulaResolved = source.TechnicalRequirementFormulaResolved,
                TechnicalRequirementFormula = source.TechnicalRequirementFormula,
                UncertaintyFormulaResolved = source.UncertaintyFormulaResolved,
                UncertaintyFormula = source.UncertaintyFormula,
                ResultFormulaResolved = source.ResultFormulaResolved,
                ResultFormula = source.ResultFormula,
                Scale = source.Scale,
                FormulaMultipliesBy100 = source.FormulaMultipliesBy100,
                FormulaDividesByReferenceRange = source.FormulaDividesByReferenceRange,
                DependencyRanges = (source.DependencyRanges ?? new List<CellRange>()).Select(CloneRange).ToList(),
                UnresolvedDependencies = new List<string>(source.UnresolvedDependencies ?? new List<string>())
            };
        }
    }
}
