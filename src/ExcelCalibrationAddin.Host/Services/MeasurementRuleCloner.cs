using System.Collections.Generic;
using System.Linq;
using ExcelCalibrationAddin.Contracts;

namespace ExcelCalibrationAddin.Host.Services
{
    public static class MeasurementRuleCloner
    {
        public static MeasurementRule Clone(MeasurementRule rule)
        {
            if (rule == null)
            {
                return null;
            }

            var templateDefinition = TemplateDefinitionCloner.Clone(rule.TemplateDefinition);
            return new MeasurementRule
            {
                MatchContract = TemplateItemMatchContract.Clone(rule.MatchContract),
                FieldName = rule.FieldName,
                FieldAlias = rule.FieldAlias,
                BlockOrdinal = rule.BlockOrdinal,
                BlockRuleOrdinal = rule.BlockRuleOrdinal,
                BlockRange = CloneRange(rule.BlockRange),
                BlockStructureSignature = rule.BlockStructureSignature,
                BlockItemStructureSignature = rule.BlockItemStructureSignature,
                TargetRange = CloneRange(rule.TargetRange),
                ErrorType = rule.ErrorType,
                FillMode = rule.FillMode,
                DistributionMode = rule.DistributionMode,
                FormatRule = CloneFormatRule(rule.FormatRule),
                SetpointSource = CloneParameterSource(rule.SetpointSource),
                TwoInputOperation = rule.TwoInputOperation,
                StandardValueSource = CloneParameterSource(rule.StandardValueSource),
                AverageSource = CloneParameterSource(rule.AverageSource),
                ErrorSource = CloneParameterSource(rule.ErrorSource),
                MpeSource = CloneParameterSource(rule.MpeSource),
                RangeSource = CloneParameterSource(rule.RangeSource),
                UncertaintySource = CloneParameterSource(rule.UncertaintySource),
                ResultSource = CloneParameterSource(rule.ResultSource),
                FixedStandardValue = rule.FixedStandardValue,
                ManualStandardValues = CloneManualStandardValues(rule.ManualStandardValues),
                FixedMpe = rule.FixedMpe,
                FixedNegativeTolerance = rule.FixedNegativeTolerance,
                FixedPositiveTolerance = rule.FixedPositiveTolerance,
                RequirementOperator = rule.RequirementOperator,
                FixedReferenceRange = rule.FixedReferenceRange,
                MeasurementLowerBound = rule.MeasurementLowerBound,
                MeasurementUpperBound = rule.MeasurementUpperBound,
                WritableCells = CloneCellAddresses(rule.WritableCells),
                RowMappings = CloneRowMappings(rule.RowMappings),
                GroupSize = rule.GroupSize,
                IsEnabled = rule.IsEnabled,
                IsTextDescription = rule.IsTextDescription,
                TextDescriptionOverride = rule.TextDescriptionOverride,
                PositiveDirectionOnly = rule.PositiveDirectionOnly,
                NegativeDirectionOnly = rule.NegativeDirectionOnly,
                GenerationCoefficientOverride = CloneCoefficientOverride(rule.GenerationCoefficientOverride),
                GenerationSettings = GenerationConfigurationPatch.Clone(rule.GenerationSettings),
                ErrorFormula = CloneErrorFormula(rule.ErrorFormula),
                AdditionalJudgementConstraints = CloneJudgementConstraints(rule.AdditionalJudgementConstraints),
                CrossItemRelations = (rule.CrossItemRelations ?? new List<CrossItemRelationDefinition>())
                    .Where(item => item != null)
                    .Select(item => new CrossItemRelationDefinition
                    {
                        SourceItemKey = item.SourceItemKey,
                        TargetItemKey = item.TargetItemKey,
                        Kind = item.Kind,
                        Coefficient = item.Coefficient,
                        MinimumDifference = item.MinimumDifference,
                        MaximumDifference = item.MaximumDifference,
                        Enabled = item.Enabled,
                        Unit = item.Unit
                    }).ToList(),
                RecognitionError = rule.RecognitionError,
                TemplateDefinition = templateDefinition,
                ItemKind = rule.ItemKind,
                InstanceKey = rule.InstanceKey,
                CrossItemAssociationKey = rule.CrossItemAssociationKey,
                ManualRangeFields = rule.ManualRangeFields?.ToList() ?? new List<string>(),
                ManualSectionAnchor = CloneRange(rule.ManualSectionAnchor),
                MeasurementGroups = templateDefinition?.MeasurementGroups ??
                    new List<MeasurementGroup>()
            };
        }

        public static List<MeasurementJudgementConstraint> CloneJudgementConstraints(
            IEnumerable<MeasurementJudgementConstraint> constraints)
        {
            return (constraints ?? Enumerable.Empty<MeasurementJudgementConstraint>())
                .Where(item => item != null)
                .Select(CloneJudgementConstraint)
                .ToList();
        }

        internal static MeasurementJudgementConstraint CloneJudgementConstraint(MeasurementJudgementConstraint constraint)
        {
            if (constraint == null)
            {
                return null;
            }

            return new MeasurementJudgementConstraint
            {
                Name = constraint.Name,
                ErrorSource = CloneParameterSource(constraint.ErrorSource),
                MpeSource = CloneParameterSource(constraint.MpeSource),
                ResultSource = CloneParameterSource(constraint.ResultSource),
                ErrorType = constraint.ErrorType,
                FixedMpe = constraint.FixedMpe,
                FixedNegativeTolerance = constraint.FixedNegativeTolerance,
                FixedPositiveTolerance = constraint.FixedPositiveTolerance,
                RequirementOperator = constraint.RequirementOperator,
                ErrorFormula = CloneErrorFormula(constraint.ErrorFormula)
            };
        }

        private static MeasurementGenerationCoefficientOverride CloneCoefficientOverride(MeasurementGenerationCoefficientOverride value)
        {
            if (value == null)
            {
                return null;
            }

            return new MeasurementGenerationCoefficientOverride
            {
                NegativeMinimumCoefficient = value.NegativeMinimumCoefficient,
                NegativeMaximumCoefficient = value.NegativeMaximumCoefficient,
                PositiveMinimumCoefficient = value.PositiveMinimumCoefficient,
                PositiveMaximumCoefficient = value.PositiveMaximumCoefficient,
                AbsoluteMinimumCoefficient = value.AbsoluteMinimumCoefficient,
                AbsoluteMaximumCoefficient = value.AbsoluteMaximumCoefficient
            };
        }

        private static FormatRule CloneFormatRule(FormatRule value)
        {
            if (value == null)
            {
                return null;
            }

            return new FormatRule
            {
                DecimalPlaces = value.DecimalPlaces,
                IsScientificNotation = value.IsScientificNotation,
                IsPercentage = value.IsPercentage,
                UnitSuffix = value.UnitSuffix,
                RawNumberFormat = value.RawNumberFormat,
                DecimalPlacesExplicitlyConfigured = value.DecimalPlacesExplicitlyConfigured
            };
        }

        private static ErrorFormulaInfo CloneErrorFormula(ErrorFormulaInfo info)
        {
            if (info == null)
            {
                return null;
            }

            return new ErrorFormulaInfo
            {
                HasFormula = info.HasFormula,
                Formula = info.Formula,
                ReferencesMeasurement = info.ReferencesMeasurement,
                ReferencesStandardValue = info.ReferencesStandardValue,
                ReferencesAverage = info.ReferencesAverage,
                AverageFormulaResolved = info.AverageFormulaResolved,
                AverageFormula = info.AverageFormula,
                TechnicalRequirementFormulaResolved = info.TechnicalRequirementFormulaResolved,
                TechnicalRequirementFormula = info.TechnicalRequirementFormula,
                UncertaintyFormulaResolved = info.UncertaintyFormulaResolved,
                UncertaintyFormula = info.UncertaintyFormula,
                ResultFormulaResolved = info.ResultFormulaResolved,
                ResultFormula = info.ResultFormula,
                Scale = info.Scale,
                FormulaMultipliesBy100 = info.FormulaMultipliesBy100,
                FormulaDividesByReferenceRange = info.FormulaDividesByReferenceRange,
                DependencyRanges = (info.DependencyRanges ?? new List<CellRange>())
                    .Select(CloneRange)
                    .ToList(),
                UnresolvedDependencies = new List<string>(info.UnresolvedDependencies ?? new List<string>())
            };
        }

        private static ParameterSource CloneParameterSource(ParameterSource source)
        {
            if (source == null)
            {
                return null;
            }

            return new ParameterSource
            {
                Name = source.Name,
                Range = CloneRange(source.Range),
                ValuePattern = source.ValuePattern
            };
        }

        private static CellRange CloneRange(CellRange range)
        {
            if (range == null)
            {
                return null;
            }

            return new CellRange
            {
                SheetName = range.SheetName,
                StartRow = range.StartRow,
                EndRow = range.EndRow,
                StartColumn = range.StartColumn,
                EndColumn = range.EndColumn
            };
        }

        private static List<CellAddress> CloneCellAddresses(IEnumerable<CellAddress> cells)
        {
            return (cells ?? Enumerable.Empty<CellAddress>())
                .Where(cell => cell != null && cell.Row > 0 && cell.Column > 0)
                .Select(cell => new CellAddress { Row = cell.Row, Column = cell.Column })
                .ToList();
        }

        private static List<ManualStandardValue> CloneManualStandardValues(IEnumerable<ManualStandardValue> values)
        {
            return (values ?? Enumerable.Empty<ManualStandardValue>())
                .Where(item => item != null)
                .Select(item => new ManualStandardValue { PointIndex = item.PointIndex, Value = item.Value })
                .ToList();
        }

        private static List<MeasurementRowMapping> CloneRowMappings(IEnumerable<MeasurementRowMapping> mappings)
        {
            return (mappings ?? Enumerable.Empty<MeasurementRowMapping>())
                .Where(item => item != null)
                .Select(item => new MeasurementRowMapping
                {
                    Row = item.Row,
                    RowOrdinal = item.RowOrdinal,
                    StandardValueOrdinal = item.StandardValueOrdinal,
                    RepeatMeasurementOrdinal = item.RepeatMeasurementOrdinal,
                    AssociationKey = item.AssociationKey,
                    SetpointValueRange = CloneRange(item.SetpointValueRange),
                    StandardValueRange = CloneRange(item.StandardValueRange),
                    MeasurementCells = CloneCellAddresses(item.MeasurementCells),
                    AverageRange = CloneRange(item.AverageRange),
                    ErrorRange = CloneRange(item.ErrorRange),
                    TechnicalRequirementRange = CloneRange(item.TechnicalRequirementRange),
                    RangeValueRange = CloneRange(item.RangeValueRange),
                    UncertaintyRange = CloneRange(item.UncertaintyRange),
                    ResultRange = CloneRange(item.ResultRange),
                    AdditionalJudgementConstraints = CloneJudgementConstraints(item.AdditionalJudgementConstraints),
                    IsComplete = item.IsComplete,
                    StatusMessage = item.StatusMessage,
                    RecognitionError = item.RecognitionError,
                    Column = item.Column,
                    Axis = item.Axis,
                    MeasurementPointId = item.MeasurementPointId,
                    MeasurementGroupId = item.MeasurementGroupId,
                    InstanceKey = item.InstanceKey,
                    StandardValueCells = CloneCellAddresses(item.StandardValueCells),
                    AverageCells = CloneCellAddresses(item.AverageCells),
                    ErrorCells = CloneCellAddresses(item.ErrorCells),
                    TechnicalRequirementCells = CloneCellAddresses(item.TechnicalRequirementCells)
                })
                .ToList();
        }
    }
}
