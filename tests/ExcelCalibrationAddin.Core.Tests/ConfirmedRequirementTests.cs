using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using ExcelCalibrationAddin.Contracts;
using ExcelCalibrationAddin.Core.Models;
using ExcelCalibrationAddin.Core.Services;
using ExcelCalibrationAddin.Host.Generation;
using ExcelCalibrationAddin.Host.Recognition;
using ExcelCalibrationAddin.Host.Services;
using ExcelCalibrationAddin.Host.UseCases;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace ExcelCalibrationAddin.Core.Tests
{
    public sealed partial class CoreBehaviorTests
    {
        [TestMethod]
        public void ConclusionCannotPassUsingDisplayWhenCurrentRawValueIsMissing()
        {
            var snapshot = new WorkbookSnapshot { Sheets = new List<SheetSnapshot> { new SheetSnapshot { Name = "Sheet1",
                Cells = new List<CellMeta> { new CellMeta { Row = 5, Column = 6, Formula = "=IF(C5<50,\"P\",\"F\")",
                    RawValueText = "", Text = "P", DisplayText = "P" } } } } };
            var rule = new MeasurementRule { ResultSource = new ParameterSource { Range = TestRange(5, 5, 6, 6) } };
            Assert.ThrowsException<InvalidOperationException>(() => new FormulaResultVerifier().Verify(snapshot, new[] { rule }));
        }

        [TestMethod]
        public void FluctuationIntervalsParticipateInAllConfigurationLevels()
        {
            var global = new GenerationConfiguration();
            var template = new GenerationConfiguration { MeasurementGroupMinimumFluctuationCoefficient = 0.03,
                MeasurementGroupMaximumFluctuationCoefficient = 0.04, OverriddenProperties = new List<string> {
                    nameof(GenerationConfiguration.MeasurementGroupMinimumFluctuationCoefficient),
                    nameof(GenerationConfiguration.MeasurementGroupMaximumFluctuationCoefficient) } };
            var patch = new GenerationConfigurationPatch { Values = new Dictionary<string, string> {
                { nameof(GenerationConfiguration.MeasurementGroupMaximumFluctuationCoefficient), "0.05" } } };
            var resolved = GenerationConfigurationResolver.Resolve(global, template, patch);
            Assert.AreEqual(0.03, resolved.Configuration.MeasurementGroupMinimumFluctuationCoefficient);
            Assert.AreEqual(0.05, resolved.Configuration.MeasurementGroupMaximumFluctuationCoefficient);
            Assert.AreEqual("模板", resolved.Sources[nameof(GenerationConfiguration.MeasurementGroupMinimumFluctuationCoefficient)]);
            Assert.AreEqual("校准项", resolved.Sources[nameof(GenerationConfiguration.MeasurementGroupMaximumFluctuationCoefficient)]);
            patch.Values[nameof(GenerationConfiguration.MeasurementGroupMaximumFluctuationCoefficient)] = "0.02";
            Assert.ThrowsException<InvalidOperationException>(() => GenerationConfigurationResolver.Resolve(global, template, patch));
        }

        [TestMethod]
        public void GlobalConfigurationIsAtomicBackedUpAndRejectsInvalidValues()
        {
            var directory = System.IO.Path.Combine(System.IO.Path.GetTempPath(), "generation-config-" + Guid.NewGuid().ToString("N"));
            var path = System.IO.Path.Combine(directory, "random-generation.json");
            var store = new GenerationConfigurationStore(new ConfigurationLoader(), path);
            store.Save(new GenerationConfiguration { ConfigurationVersion = "first", DirectUpperLimitTargetRatio = 0.3 });
            store.Save(new GenerationConfiguration { ConfigurationVersion = "second", DirectUpperLimitTargetRatio = 0.4 });
            var old = Newtonsoft.Json.JsonConvert.DeserializeObject<GenerationConfiguration>(System.IO.File.ReadAllText(path + ".bak"));
            Assert.AreEqual("first", old.ConfigurationVersion);
            Assert.AreEqual(0.3, old.DirectUpperLimitTargetRatio);
            var reloaded = new GenerationConfigurationStore(new ConfigurationLoader(), path).Load(null);
            Assert.AreEqual("second", reloaded.ConfigurationVersion);
            Assert.AreEqual(0.4, reloaded.DirectUpperLimitTargetRatio);
            Assert.ThrowsException<InvalidOperationException>(() => store.Save(new GenerationConfiguration { AbsoluteErrorMaximumCoefficient = 1.2 }));
            Assert.AreEqual("second", store.Load(null).ConfigurationVersion);
        }

        [TestMethod]
        public void MissingLimitInOneEnabledItemBlocksEntirePreview()
        {
            var valid = new MeasurementRule { FieldName = "有效项", TargetRange = TestRange(5, 5, 3, 3), FixedMpe = 50,
                RequirementOperator = TechnicalRequirementOperator.LessThan, FormatRule = new FormatRule { DecimalPlaces = 2 } };
            var invalid = new MeasurementRule { FieldName = "限值已失效", TargetRange = TestRange(6, 6, 3, 3),
                RequirementOperator = TechnicalRequirementOperator.LessThan, FormatRule = new FormatRule { DecimalPlaces = 2 } };
            var useCase = new GenerateMeasurementUseCase(c => new MeasurementValueGenerator(c, new Random(7)),
                new GenerationConfiguration(), new RecordingWorkbookWriter(), null, null);
            Assert.ThrowsException<InvalidOperationException>(() => useCase.WritePreResolved(new[] { valid, invalid }));
        }

        [DataTestMethod]
        [DataRow("=ABS(A1-B1)", true)]
        [DataRow("=IF(A1>0,2,3)", true)]
        [DataRow("=AVERAGE(A1:B1)", true)]
        [DataRow("=MYSTERY(A1)", false)]
        [DataRow("=VLOOKUP(A1,A2:B4,2,FALSE)", false)]
        [DataRow("=A1+*B1", false)]
        [DataRow("=A1 B1", false)]
        [DataRow("=INDIRECT(\"A1\")", false)]
        public void FormulaCapabilitySeparatesSyntaxFromOtherLayers(string formula, bool supported)
        {
            var sheet = new SheetSnapshot { Name = "Sheet1", Cells = new List<CellMeta> {
                new CellMeta { Row = 1, Column = 1, Text = "1", RawValueText = "1" },
                new CellMeta { Row = 1, Column = 2, Text = "2", RawValueText = "2" } } };
            var output = new CellMeta { Row = 1, Column = 3, Formula = formula, RawValueText = "0.1" };
            sheet.Cells.Add(output);
            var snapshot = new WorkbookSnapshot { Sheets = new List<SheetSnapshot> { sheet } };
            var report = new FormulaCapabilityInspector().Inspect(snapshot, sheet.Name, output);
            Assert.AreEqual(supported ? "受限语法可解析" : "不支持", report.Structure);
            Assert.AreEqual("当前值可取得（不代表合格）", report.CurrentValue);
            Assert.AreEqual("未声明求逆能力", report.FeasibleDomain);
            Assert.AreEqual("待本轮 Excel 试算", report.CandidateValidation);
            var evidence = TemplateFormulaEvidenceFactory.Capture(sheet, output, null, "test", "item", "error");
            if (!supported) StringAssert.Contains(evidence.NormalizedStructure, "PARSED:0");
            Assert.AreEqual(report.Structure, evidence.Capabilities.Structure);
        }

        [TestMethod]
        public void FormulaCapabilityReportsMissingAndCircularDependencies()
        {
            var a = new CellMeta { Row = 1, Column = 1, Formula = "=B1", RawValueText = "1" };
            var sheet = new SheetSnapshot { Name = "Sheet1", Cells = new List<CellMeta> { a } };
            var snapshot = new WorkbookSnapshot { Sheets = new List<SheetSnapshot> { sheet } };
            Assert.AreEqual("不完整", new FormulaCapabilityInspector().Inspect(snapshot, sheet.Name, a).Evidence);
            sheet.Cells.Add(new CellMeta { Row = 1, Column = 2, Formula = "=A1", RawValueText = "1" });
            var report = new FormulaCapabilityInspector().Inspect(snapshot, sheet.Name, a);
            Assert.AreEqual("不完整", report.Evidence);
            StringAssert.Contains(string.Join("", report.Diagnostics), "循环依赖");
        }

        [TestMethod]
        public void GeneralCannotReuseOldRecognizedPrecisionButExplicitOverrideWorks()
        {
            var old = new NumberFormatInterpreter().Interpret("0.0");
            var current = new CellMeta { NumberFormat = "General" };
            Assert.ThrowsException<InvalidOperationException>(() => MeasurementPrecisionResolver.Resolve(current, old));
            old.DecimalPlaces = 4;
            old.DecimalPlacesExplicitlyConfigured = true;
            Assert.AreEqual(4, MeasurementPrecisionResolver.Resolve(current, old).DecimalPlaces);
            current.NumberFormat = "0.0%";
            Assert.AreEqual(3, MeasurementPrecisionResolver.Resolve(current, old).DecimalPlaces);
        }

        [DataTestMethod]
        [DataRow("#DIV/0!")]
        [DataRow("NaN")]
        [DataRow("Infinity")]
        [DataRow("")]
        public void DynamicLimitCannotUseCachedLimitOrOldDisplay(string raw)
        {
            var snapshot = new WorkbookSnapshot { Sheets = new List<SheetSnapshot> { new SheetSnapshot { Name = "Sheet1",
                Cells = new List<CellMeta> { new CellMeta { Row = 5, Column = 6, Formula = "=A5*0.1",
                    RawValueText = raw, Text = "50", DisplayText = "50" } } } } };
            var rule = new MeasurementRule { TargetRange = TestRange(5, 5, 3, 3),
                MpeSource = new ParameterSource { Range = TestRange(5, 5, 6, 6) }, FixedMpe = 50 };
            Assert.ThrowsException<InvalidOperationException>(() => new FormulaResultVerifier().Verify(snapshot, new[] { rule }));
        }

        [TestMethod]
        public void BoundMissingLimitClearsAllCachedTolerances()
        {
            var rule = new MeasurementRule { TargetRange = TestRange(5, 5, 3, 3),
                MpeSource = new ParameterSource { Range = TestRange(5, 5, 6, 6) },
                FixedMpe = 50, FixedNegativeTolerance = 40, FixedPositiveTolerance = 50 };
            var resolved = new MeasurementRuleParameterResolver().Apply(new WorkbookSnapshot(), new[] { rule }).Single();
            Assert.IsNull(resolved.FixedMpe);
            Assert.IsNull(resolved.FixedNegativeTolerance);
            Assert.IsNull(resolved.FixedPositiveTolerance);
        }

        [TestMethod]
        public void CurrentLimitUsesRawPrecisionAndInternalSheet()
        {
            var limit = TestRange(5, 5, 6, 6); limit.SheetName = "隐藏限值";
            var snapshot = new WorkbookSnapshot { Sheets = new List<SheetSnapshot> {
                new SheetSnapshot { Name = "Sheet1" },
                new SheetSnapshot { Name = "隐藏限值", Cells = new List<CellMeta> { new CellMeta { Row = 5, Column = 6,
                    Formula = "=0.0149", RawValueText = "0.0149", Text = "1%", DisplayText = "1%", NumberFormat = "0%" } } } } };
            var rule = new MeasurementRule { TargetRange = TestRange(5, 5, 3, 3), MpeSource = new ParameterSource { Range = limit }, FixedMpe = 50 };
            var resolved = new MeasurementRuleParameterResolver().Apply(snapshot, new[] { rule }).Single();
            Assert.AreEqual(0.0149, resolved.FixedMpe.Value, 1e-12);
        }

        [TestMethod]
        public void ResolvedTemplateSourcesSurvivePreviewConfigurationCopies()
        {
            var resolved = GenerationConfigurationResolver.Resolve(new GenerationConfiguration(), new GenerationConfiguration {
                DirectUpperLimitTargetRatio = 0.3, OverriddenProperties = new List<string> { nameof(GenerationConfiguration.DirectUpperLimitTargetRatio) } });
            var useCase = new GenerateMeasurementUseCase(c => new MeasurementValueGenerator(c, new Random(71)),
                resolved.Configuration, new RecordingWorkbookWriter(), null, null);
            var preview = useCase.PreviewPreResolved(new[] { new MeasurementRule { TargetRange = TestRange(5, 5, 3, 3),
                FixedMpe = 50, RequirementOperator = TechnicalRequirementOperator.LessThanOrEqual, FormatRule = new FormatRule { DecimalPlaces = 2 } } }).Single();
            Assert.AreEqual("模板", preview.ConfigurationSources[nameof(GenerationConfiguration.DirectUpperLimitTargetRatio)]);
            Assert.AreEqual(15d, preview.RawValues.Single(), 1e-10);
        }

        [TestMethod]
        public void AuditPersistsCandidatesBeforeWriteAndRetainsAttemptsAcrossRestart()
        {
            var directory = System.IO.Path.Combine(System.IO.Path.GetTempPath(), "generation-audit-" + Guid.NewGuid().ToString("N"));
            string recordPath;
            var rule = new MeasurementRule { TargetRange = TestRange(5, 5, 3, 3), FixedMpe = 50,
                RequirementOperator = TechnicalRequirementOperator.LessThanOrEqual, FormatRule = new FormatRule { DecimalPlaces = 2 } };
            using (var audit = new GenerationAuditSession("test.xlsx", "test-v1", directory))
            {
                recordPath = audit.RecordPath;
                var useCase = new GenerateMeasurementUseCase(c => new MeasurementValueGenerator(c, new Random(71)),
                    new GenerationConfiguration(), new RecordingWorkbookWriter(), null, null);
                useCase.WritePreResolved(new[] { rule });
                audit.SetStatus("RetryRequired", "display zero");
                useCase.WritePreResolved(new[] { rule });
                audit.SetStatus("RolledBack", "test cancellation");
            }
            Assert.IsNull(GenerationAuditSession.Current);
            var record = Newtonsoft.Json.JsonConvert.DeserializeObject<GenerationAuditRecord>(System.IO.File.ReadAllText(recordPath));
            Assert.AreEqual("RolledBack", record.Status);
            Assert.AreEqual(2, record.Attempts.Count);
            Assert.AreEqual("RetryRequired", record.Attempts[0].Status);
            Assert.AreEqual(10d, record.Attempts[1].Candidates.Single().RawValues.Single(), 1e-12);
            StringAssert.Contains(record.Attempts[1].Candidates.Single().ConfigurationSnapshot, "ConfigurationVersion");
            Assert.IsFalse(string.IsNullOrWhiteSpace(record.OperationId));
            using (var second = new GenerationAuditSession("test.xlsx", "test-v1", directory))
                Assert.AreNotEqual(recordPath, second.RecordPath);
        }

        [DataTestMethod]
        [DataRow("0", "12.34", 0)]
        [DataRow("0.000", "12.34", 3)]
        [DataRow("0.0%", "0.1234", 3)]
        [DataRow("0.00E+00", "0.001234", 5)]
        [DataRow("0.00E+00", "12.34", 1)]
        public void MeasurementPrecisionUsesStoredValueScale(string format, string raw, int expected)
        {
            var precision = MeasurementPrecisionResolver.Resolve(new CellMeta { NumberFormat = format, RawValueText = raw },
                new FormatRule { DecimalPlaces = 1 });
            Assert.AreEqual(expected, precision.DecimalPlaces);
            Assert.AreEqual("target.NumberFormat", precision.Source);
        }

        [DataTestMethod]
        [DataRow("")]
        [DataRow("General")]
        public void UnknownPrecisionDoesNotInferResolutionFromOldDisplay(string format)
        {
            var cell = new CellMeta { Row = 5, Column = 3, NumberFormat = format, DisplayText = "12.345", RawValueText = "12.345" };
            Assert.ThrowsException<InvalidOperationException>(() => MeasurementPrecisionResolver.Resolve(cell));
            Assert.AreEqual(4, MeasurementPrecisionResolver.Resolve(cell, new FormatRule { DecimalPlaces = 4 }).DecimalPlaces);
        }

        [DataTestMethod]
        [DataRow(TechnicalRequirementOperator.LessThanOrEqual, 10d)]
        [DataRow(TechnicalRequirementOperator.LessThan, 10d)]
        [DataRow(TechnicalRequirementOperator.GreaterThanOrEqual, 55d)]
        [DataRow(TechnicalRequirementOperator.GreaterThan, 55d)]
        public void DirectLimitWithoutStandardUsesConfirmedTargetRatio(TechnicalRequirementOperator op, double expected)
        {
            var rule = new MeasurementRule { FieldName = "无标准值直接限值", TargetRange = TestRange(5, 5, 3, 5), GroupSize = 3,
                FixedMpe = 50, RequirementOperator = op, FormatRule = new FormatRule { DecimalPlaces = 2 } };
            var useCase = new GenerateMeasurementUseCase(c => new MeasurementValueGenerator(c, new Random(71)),
                new GenerationConfiguration(), new RecordingWorkbookWriter(), null, null);
            var preview = useCase.PreviewPreResolved(new[] { rule }).Single();
            Assert.IsNull(rule.FixedStandardValue);
            Assert.IsNull(rule.StandardValueSource);
            Assert.AreEqual(3, preview.RawValues.Count);
            Assert.IsTrue(preview.RawValues.All(value => Math.Abs(value - expected) < 1e-10));
        }

        [TestMethod]
        public void DirectLimitConfigurationSurvivesCloneAndRejectsInvalidRatios()
        {
            var store = new GenerationConfigurationStore();
            var copy = store.Clone(new GenerationConfiguration { DirectUpperLimitTargetRatio = 0.3,
                DirectLowerLimitTargetRatio = 1.2, DirectLimitRelativeFluctuation = 0.02 });
            Assert.AreEqual(0.3, copy.DirectUpperLimitTargetRatio);
            Assert.AreEqual(1.2, copy.DirectLowerLimitTargetRatio);
            Assert.AreEqual(0.02, copy.DirectLimitRelativeFluctuation);
            Assert.ThrowsException<InvalidOperationException>(() => store.Clone(new GenerationConfiguration { DirectUpperLimitTargetRatio = 1.2 }));
        }

        [TestMethod]
        public void TwoMeasurementDifferenceIsNotMistakenForDirectMeasurementLimit()
        {
            Assert.IsFalse(MeasurementRuleSemantics.IsDirectLimit(new MeasurementRule
            {
                RequirementOperator = TechnicalRequirementOperator.LessThanOrEqual,
                ErrorFormula = new ErrorFormulaInfo { HasFormula = true, Formula = "=ABS(C5-D5)" }
            }));
        }

        [TestMethod]
        public void RecoveryAttemptsEveryLocationAndReportsFailuresBeforeBlocking()
        {
            var restored = new List<string>();
            bool blocked = false;
            var transaction = new GenerationRecoveryTransaction(new[]
            {
                new GenerationRestoreAction { Location = "Sheet1!C5", Restore = () => restored.Add("C5") },
                new GenerationRestoreAction { Location = "Sheet1!D5", Restore = () => throw new InvalidOperationException("COM failure") },
                new GenerationRestoreAction { Location = "Sheet1!E5", Restore = () => restored.Add("E5") }
            }, error => blocked = true);
            var failure = Assert.ThrowsException<GenerationRecoveryException>(() => transaction.Dispose());
            Assert.IsTrue(blocked);
            CollectionAssert.AreEqual(new[] { "E5", "C5" }, restored);
            StringAssert.Contains(failure.Message, "Sheet1!D5");
            transaction.Dispose();
            Assert.AreEqual(2, restored.Count);
        }

        [TestMethod]
        public void CancelledGenerationRestoresOriginalValuesAndCommittedGenerationKeepsValues()
        {
            int value = 1;
            try
            {
                using (var transaction = new GenerationRecoveryTransaction(new[]
                { new GenerationRestoreAction { Location = "Sheet1!C5", Restore = () => value = 1 } }))
                { value = 2; throw new OperationCanceledException(); }
            }
            catch (OperationCanceledException) { }
            Assert.AreEqual(1, value);
            using (var transaction = new GenerationRecoveryTransaction(new[]
            { new GenerationRestoreAction { Location = "Sheet1!C5", Restore = () => value = 1 } }))
            { value = 3; transaction.Commit(); }
            Assert.AreEqual(3, value);
        }

        [DataTestMethod]
        [DataRow("P", true)]
        [DataRow("合格", true)]
        [DataRow("F", false)]
        [DataRow("不合格", false)]
        [DataRow("#VALUE!", false)]
        [DataRow("", false)]
        public void RuntimeVerificationReadsConclusionEvenWithoutPrimaryError(string conclusion, bool valid)
        {
            var snapshot = new WorkbookSnapshot { Sheets = new List<SheetSnapshot> { new SheetSnapshot { Name = "Sheet1",
                Cells = new List<CellMeta> { new CellMeta { Row = 5, Column = 6, Formula = "=IF(C5<50,\"P\",\"F\")",
                    RawValueText = conclusion, Text = conclusion } } } } };
            var rule = new MeasurementRule { FieldName = "直接限值", ResultSource = new ParameterSource { Range = TestRange(5, 5, 6, 6) } };
            if (valid) new FormulaResultVerifier().Verify(snapshot, new[] { rule });
            else Assert.ThrowsException<InvalidOperationException>(() => new FormulaResultVerifier().Verify(snapshot, new[] { rule }));
        }

        [DataTestMethod]
        [DataRow("#DIV/0!")]
        [DataRow("NaN")]
        [DataRow("Infinity")]
        public void RuntimeVerificationCannotReplaceInvalidRawResultWithDisplay(string raw)
        {
            var snapshot = new WorkbookSnapshot { Sheets = new List<SheetSnapshot> { new SheetSnapshot { Name = "Sheet1",
                Cells = new List<CellMeta> { new CellMeta { Row = 5, Column = 4, Formula = "=C5-A5",
                    RawValueText = raw, Text = "0.1", DisplayText = "0.1" } } } } };
            var rule = new MeasurementRule { ErrorSource = new ParameterSource { Range = Range("D5:D5") }, FixedMpe = 1,
                ErrorFormula = new ErrorFormulaInfo { HasFormula = true } };
            Assert.ThrowsException<InvalidOperationException>(() => new FormulaResultVerifier().Verify(snapshot, new[] { rule }));
        }

        [TestMethod]
        public void FourierFiveHorizontalStandardsMapToVerticalRepeatsAndBothJudgements()
        {
            var snapshot = BuildFourierPointSnapshot();
            var rule = FourierPointRule();
            new MeasurementRuleStructureAnalyzer().Apply(snapshot, new[] { rule });
            rule = new MeasurementRuleParameterResolver().Apply(snapshot, new[] { rule }).Single();
            rule.RowMappings = new RowMappingBuilder().Build(snapshot, rule);
            Assert.AreEqual(5, rule.RowMappings.Count);
            Assert.IsTrue(rule.RowMappings.All(mapping => mapping.IsComplete),
                string.Join(";", rule.RowMappings.Select(mapping => mapping.StatusMessage)));
            for (int index = 0; index < 5; index++)
            {
                var mapping = rule.RowMappings[index];
                Assert.AreEqual(9 + index * 5, mapping.StandardValueRange.StartColumn);
                Assert.AreEqual(3, mapping.MeasurementCells.Count);
                Assert.AreEqual(8, mapping.AverageRange.StartRow);
                Assert.AreEqual(9, mapping.ErrorRange.StartRow);
                Assert.AreEqual(10, mapping.AdditionalJudgementConstraints.Single().ErrorSource.Range.StartRow);
            }
            var useCase = new GenerateMeasurementUseCase(c => new MeasurementValueGenerator(c, new Random(211)),
                new GenerationConfiguration(), new RecordingWorkbookWriter(), new StaticSnapshotProvider(snapshot), new MeasurementRuleParameterResolver());
            var preview = useCase.PreviewPreResolved(new[] { rule }).Single();
            Assert.AreEqual(15, preview.RawValues.Count);
            Assert.AreEqual(15, preview.WritableCells.Count);
            for (int point = 0; point < 5; point++)
            {
                var measurements = preview.RawValues.Skip(point * 3).Take(3).ToArray();
                var standard = new[] { 3026.15, 2849.93, 1601.31, 1028.43, 906.84 }[point];
                Assert.IsTrue(Math.Abs(measurements.Average() - standard) <= (point < 2 ? 5 : 1));
                Assert.IsTrue(measurements.Max() - measurements.Min() <= (point < 3 ? 2.5 : 0.5) + 1e-10);
            }
        }

        [TestMethod]
        public void RuntimeVerificationReadsFourierSummariesBelowMeasurementRows()
        {
            var snapshot = BuildFourierPointSnapshot();
            var rule = FourierPointRule();
            rule.RowMappings = new RowMappingBuilder().Build(snapshot, rule);
            foreach (var cell in snapshot.Sheets[0].Cells)
            {
                if (cell.Row == 8) cell.Text = cell.RawValueText = "100";
                if (cell.Row == 9) cell.Text = cell.RawValueText = "0.2";
                if (cell.Row == 10) cell.Text = cell.RawValueText = "0.1";
                if (cell.Row == 12 || cell.Row == 15) cell.Text = cell.RawValueText = "P";
            }
            new FormulaResultVerifier().Verify(snapshot, new[] { rule });
            var error = snapshot.Sheets[0].Cells.Single(cell => cell.Row == 10 && cell.Column == 29);
            error.RawValueText = error.Text = "0.6";
            Assert.ThrowsException<InvalidOperationException>(() => new FormulaResultVerifier().Verify(snapshot, new[] { rule }));
        }

        [TestMethod]
        public void LogicalPointWithFormulaReferencingAnotherPointIsIncomplete()
        {
            var snapshot = BuildFourierPointSnapshot();
            snapshot.Sheets[0].Cells.Single(cell => cell.Row == 8 && cell.Column == 9).Formula = "=AVERAGE(I5:R7)";
            var mappings = new RowMappingBuilder().Build(snapshot, FourierPointRule());
            Assert.IsFalse(mappings[0].IsComplete);
            StringAssert.Contains(mappings[0].StatusMessage, "其他测量组");
        }

        private static MeasurementRule FourierPointRule()
        {
            return new MeasurementRule { FieldName = "二、波数示值误差及重复性", TargetRange = TestRange(5, 7, 9, 33),
                StandardValueSource = new ParameterSource { Range = TestRange(4, 4, 9, 33) },
                AverageSource = new ParameterSource { Range = TestRange(8, 8, 9, 33) },
                ErrorSource = new ParameterSource { Range = TestRange(9, 9, 9, 33) },
                MpeSource = new ParameterSource { Range = TestRange(11, 11, 9, 33) },
                ResultSource = new ParameterSource { Range = TestRange(12, 12, 9, 33) },
                FormatRule = new FormatRule { DecimalPlaces = 2 },
                WritableCells = Enumerable.Range(0, 5).SelectMany(point => Enumerable.Range(5, 3)
                    .Select(row => new CellAddress { Row = row, Column = 9 + point * 5 })).ToList(),
                AdditionalJudgementConstraints = new List<MeasurementJudgementConstraint> { new MeasurementJudgementConstraint
                { Name = "波数重复性", ErrorSource = new ParameterSource { Range = TestRange(10, 10, 9, 33) },
                    MpeSource = new ParameterSource { Range = TestRange(14, 14, 9, 33) },
                    ResultSource = new ParameterSource { Range = TestRange(15, 15, 9, 33) } } } };
        }

        [TestMethod]
        public void ThreeLevelConfigurationInheritsUnsetValuesAndReportsSources()
        {
            var global = new GenerationConfiguration { DefaultDistribution = "Uniform", DirectUpperLimitTargetRatio = 0.2 };
            var template = new GenerationConfiguration { DirectUpperLimitTargetRatio = 0.3,
                OverriddenProperties = new List<string> { nameof(GenerationConfiguration.DirectUpperLimitTargetRatio) } };
            var project = new GenerationConfigurationPatch { Values = new Dictionary<string, string>
                { { nameof(GenerationConfiguration.DirectLowerLimitTargetRatio), "1.25" } } };
            var resolved = GenerationConfigurationResolver.Resolve(global, template, project);
            Assert.AreEqual("Uniform", resolved.Configuration.DefaultDistribution);
            Assert.AreEqual(0.3, resolved.Configuration.DirectUpperLimitTargetRatio);
            Assert.AreEqual(1.25, resolved.Configuration.DirectLowerLimitTargetRatio);
            Assert.AreEqual("全局", resolved.Sources[nameof(GenerationConfiguration.DefaultDistribution)]);
            Assert.AreEqual("模板", resolved.Sources[nameof(GenerationConfiguration.DirectUpperLimitTargetRatio)]);
            Assert.AreEqual("校准项", resolved.Sources[nameof(GenerationConfiguration.DirectLowerLimitTargetRatio)]);
            Assert.AreEqual(0.2, global.DirectUpperLimitTargetRatio);
            StringAssert.Contains(resolved.Snapshot, "1.25");
        }

        [DataTestMethod]
        [DataRow("较小偏差", 0.10, 0.35, 1.30, 1.50)]
        [DataRow("常规", 0.35, 0.80, 1.10, 1.30)]
        [DataRow("接近限值", 0.70, 0.95, 1.10, 1.20)]
        public void NamedPresetsKeepConfirmedRangesAndManualEdits(string name, double min, double max, double lowerMin, double lowerMax)
        {
            var configuration = new GenerationConfiguration();
            GenerationConfigurationResolver.ApplyPreset(configuration, name);
            Assert.AreEqual(min, configuration.AbsoluteErrorMinimumCoefficient);
            Assert.AreEqual(max, configuration.AbsoluteErrorMaximumCoefficient);
            Assert.AreEqual(lowerMin, configuration.MinimumRequirementMinimumCoefficient);
            Assert.AreEqual(lowerMax, configuration.MinimumRequirementMaximumCoefficient);
            configuration.AbsoluteErrorMaximumCoefficient = 0.96;
            var copy = new GenerationConfigurationStore().Clone(configuration);
            Assert.AreEqual(name, copy.SelectedPreset);
            Assert.AreEqual(0.96, copy.AbsoluteErrorMaximumCoefficient);
        }

        [DataTestMethod]
        [DataRow("AbsoluteErrorMaximumCoefficient", "NaN")]
        [DataRow("AbsoluteErrorMaximumCoefficient", "1.2")]
        [DataRow("AbsoluteErrorMinimumCoefficient", "0.9")]
        [DataRow("UnsupportedSetting", "1")]
        public void InvalidProjectOverridesAreRejectedWithoutChangingParent(string key, string value)
        {
            var parent = new GenerationConfiguration();
            var patch = new GenerationConfigurationPatch { Values = new Dictionary<string, string> { { key, value } } };
            Assert.ThrowsException<InvalidOperationException>(() => GenerationConfigurationResolver.Resolve(parent, null, patch));
            Assert.AreEqual(0.8, parent.AbsoluteErrorMaximumCoefficient);
        }

        [TestMethod]
        public void ProjectConfigurationSurvivesCacheReloadAndControlsGeneratedValues()
        {
            var repository = CreateRepository();
            var rule = Rule("项目级配置", 10);
            rule.GenerationSettings = new GenerationConfigurationPatch { Values = new Dictionary<string, string>
                { { nameof(GenerationConfiguration.DefaultDistribution), "Uniform" } } };
            repository.SaveTemplate("项目级配置", Fingerprint("project-configuration-reload"), new[] { rule }, new GenerationConfiguration(), true);
            var reloaded = repository.FindByExactFingerprint("project-configuration-reload").Rules.Single();
            Assert.AreEqual("Uniform", reloaded.GenerationSettings.Values[nameof(GenerationConfiguration.DefaultDistribution)]);
            Assert.AreEqual(rule.GenerationSettings.Version, reloaded.GenerationSettings.Version);
            var direct = new MeasurementRule { FieldName = "无标准值", TargetRange = TestRange(5, 5, 3, 3), FixedMpe = 50,
                RequirementOperator = TechnicalRequirementOperator.LessThan, FormatRule = new FormatRule { DecimalPlaces = 2 },
                GenerationSettings = new GenerationConfigurationPatch { Values = new Dictionary<string, string>
                { { nameof(GenerationConfiguration.DirectUpperLimitTargetRatio), "0.3" } } } };
            var useCase = new GenerateMeasurementUseCase(c => new MeasurementValueGenerator(c, new Random(91)),
                new GenerationConfiguration(), new RecordingWorkbookWriter(), null, null);
            var preview = useCase.PreviewPreResolved(new[] { direct }).Single();
            Assert.AreEqual(15d, preview.RawValues.Single());
            StringAssert.Contains(preview.ConfigurationSnapshot, "0.3");
        }

        private static CellRange TestRange(int startRow, int endRow, int startColumn, int endColumn) => new CellRange
        { SheetName = "Sheet1", StartRow = startRow, EndRow = endRow, StartColumn = startColumn, EndColumn = endColumn };

        private static WorkbookSnapshot BuildFourierPointSnapshot()
        {
            // Coordinates/formulas reproduce the supplied 傅立叶模板.xlsx 原始记录 I4:AG15.
            var sheet = new SheetSnapshot { Name = "Sheet1" };
            var standards = new[] { 3026.15, 2849.93, 1601.31, 1028.43, 906.84 };
            var labels = new[] { "I", "N", "S", "X", "AC" };
            var ends = new[] { "M", "R", "W", "AB", "AG" };
            for (int index = 0; index < 5; index++)
            for (int row = 4; row <= 15; row++)
            {
                int column = 9 + index * 5;
                string label = labels[index];
                var cell = new CellMeta { Row = row, Column = column, NumberFormat = "0.00", IsMerged = true,
                    MergeRange = TestRange(row, row, column, column + 4) };
                if (row == 4) cell.Text = cell.RawValueText = standards[index].ToString(CultureInfo.InvariantCulture);
                if (row >= 5 && row <= 7) cell.Text = cell.RawValueText = (standards[index] - 0.1).ToString(CultureInfo.InvariantCulture);
                if (row == 8) cell.Formula = $"=AVERAGE({label}5:{ends[index]}7)";
                if (row == 9) cell.Formula = $"={label}8-{label}4";
                if (row == 10) cell.Formula = $"=MAX({label}5:{label}7)-MIN({label}5:{label}7)";
                if (row == 11) cell.Text = cell.RawValueText = index < 2 ? "5" : "1";
                if (row == 12) cell.Formula = $"=IF(ABS({label}9)<={label}11,\"P\",\"F\")";
                if (row == 14) cell.Text = cell.RawValueText = index < 3 ? "2.5" : "0.5";
                if (row == 15) cell.Formula = $"=IF(ABS({label}10)<={label}14,\"P\",\"F\")";
                sheet.Cells.Add(cell);
            }
            return new WorkbookSnapshot { Sheets = new List<SheetSnapshot> { sheet } };
        }
    }
}
