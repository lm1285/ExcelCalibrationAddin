using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using ExcelCalibrationAddin.Contracts;
using ExcelCalibrationAddin.Core.Repositories;
using ExcelCalibrationAddin.Core.Services;
using ExcelCalibrationAddin.Host.Services;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace ExcelCalibrationAddin.Core.Tests
{
    [TestClass]
    public sealed class FormulaRuleCatalogTests
    {
        [TestMethod]
        public void FormulaDefinitionsAndTemplateEvidencePersistSeparately()
        {
            var repository = CreateRepository();
            var definition = new FormulaRuleDefinition
            {
                RuleId = "signed-indication-error",
                Version = 1,
                DisplayName = "带符号示值误差",
                CategoryKey = "error.signed",
                Status = FormulaRuleLifecycleStatus.Draft,
                OutputRole = "Error",
                Expression = new FormulaExpressionNode
                {
                    Kind = FormulaExpressionNodeKind.BinaryOperator,
                    Token = "Subtract",
                    Arguments = new List<FormulaExpressionNode>
                    {
                        new FormulaExpressionNode { Kind = FormulaExpressionNodeKind.Input, InputRole = "AverageMeasurement" },
                        new FormulaExpressionNode { Kind = FormulaExpressionNodeKind.Input, InputRole = "StandardValue" }
                    }
                },
                Inputs = new List<FormulaRuleInput>
                {
                    new FormulaRuleInput { Role = "AverageMeasurement", IsRequired = true },
                    new FormulaRuleInput { Role = "StandardValue", IsRequired = true }
                },
                TestCases = new List<FormulaRuleTestCase>
                {
                    new FormulaRuleTestCase
                    {
                        Name = "positive signed error",
                        Inputs = new Dictionary<string, double> { ["AverageMeasurement"] = 10.2, ["StandardValue"] = 10 },
                        ExpectedResult = 0.2,
                        AbsoluteTolerance = 0.000001
                    }
                }
            };
            repository.SaveFormulaRuleDefinition(definition);
            repository.SaveTemplateFormulaEvidence(new TemplateFormulaEvidence
            {
                EvidenceId = "evidence-1",
                TemplateFingerprint = "fingerprint-1",
                CalibrationItemKey = "item-1",
                WorksheetName = "校准数据",
                OutputRole = "Error",
                OutputRangeA1 = "F8:F10",
                FormulaA1 = "=AVERAGE(C8:E8)-B8",
                FormulaR1C1 = "=AVERAGE(RC[-3]:RC[-1])-RC[-4]",
                References = new List<FormulaReferenceBinding>
                {
                    new FormulaReferenceBinding { WorksheetName = "校准数据", RangeA1 = "B8:B10", SemanticRole = "StandardValue" },
                    new FormulaReferenceBinding { WorksheetName = "校准数据", RangeA1 = "C8:E10", SemanticRole = "MeasurementValue" }
                }
            });

            var loadedDefinition = repository.GetFormulaRuleDefinition("signed-indication-error", 1);
            var evidence = repository.ListTemplateFormulaEvidence("fingerprint-1", "item-1").Single();

            Assert.IsNotNull(loadedDefinition);
            Assert.AreEqual(FormulaRuleLifecycleStatus.Draft, loadedDefinition.Status);
            Assert.AreEqual("Subtract", loadedDefinition.Expression.Token);
            Assert.AreEqual(2, loadedDefinition.Expression.Arguments.Count);
            Assert.AreEqual(1, loadedDefinition.TestCases.Count);
            Assert.AreEqual("=AVERAGE(C8:E8)-B8", evidence.FormulaA1);
            Assert.AreEqual(FormulaEvidenceReviewStatus.Captured, evidence.ReviewStatus);
            Assert.AreEqual(2, evidence.References.Count);
        }

        [TestMethod]
        public void FormulaRuleDefinitionsCanBeFilteredByLifecycleStatus()
        {
            var repository = CreateRepository();
            repository.SaveFormulaRuleDefinition(new FormulaRuleDefinition
            {
                RuleId = "draft-rule",
                DisplayName = "草案",
                CategoryKey = "error.pending",
                Expression = new FormulaExpressionNode { Kind = FormulaExpressionNodeKind.Input, InputRole = "MeasurementValue" }
            });

            var drafts = repository.ListFormulaRuleDefinitions(FormulaRuleLifecycleStatus.Draft);
            var approved = repository.ListFormulaRuleDefinitions(FormulaRuleLifecycleStatus.Approved);

            Assert.AreEqual(1, drafts.Count);
            Assert.AreEqual("draft-rule", drafts[0].RuleId);
            Assert.AreEqual(0, approved.Count);
        }

        [TestMethod]
        public void FormulaEvidenceWithoutWorkbookFormulaIsRejected()
        {
            var repository = CreateRepository();

            Assert.ThrowsException<ArgumentException>(() => repository.SaveTemplateFormulaEvidence(new TemplateFormulaEvidence
            {
                EvidenceId = "empty-formula",
                TemplateFingerprint = "fingerprint-1",
                WorksheetName = "校准数据",
                OutputRangeA1 = "F8"
            }));
        }

        [TestMethod]
        public void FormulaRuleServiceEvaluatesDraftWithoutActivatingIt()
        {
            var definition = new FormulaRuleDefinition
            {
                RuleId = "signed-error",
                DisplayName = "带符号误差",
                CategoryKey = "error.signed",
                Status = FormulaRuleLifecycleStatus.Draft,
                Inputs = new List<FormulaRuleInput>
                {
                    new FormulaRuleInput { Role = "AverageMeasurement" },
                    new FormulaRuleInput { Role = "StandardValue" }
                },
                Expression = new FormulaExpressionNode
                {
                    Kind = FormulaExpressionNodeKind.BinaryOperator,
                    Token = "Subtract",
                    Arguments = new List<FormulaExpressionNode>
                    {
                        new FormulaExpressionNode { Kind = FormulaExpressionNodeKind.Input, InputRole = "AverageMeasurement" },
                        new FormulaExpressionNode { Kind = FormulaExpressionNodeKind.Input, InputRole = "StandardValue" }
                    }
                },
                TestCases = new List<FormulaRuleTestCase>
                {
                    new FormulaRuleTestCase
                    {
                        Name = "signed",
                        Inputs = new Dictionary<string, double> { ["AverageMeasurement"] = 10.2, ["StandardValue"] = 10 },
                        ExpectedResult = 0.2,
                        AbsoluteTolerance = 0.000001
                    }
                }
            };

            var service = new FormulaRuleCatalogService();
            var validation = service.Validate(definition);
            var execution = service.ExecuteTestCases(definition);

            Assert.AreEqual(FormulaRuleCheckStatus.Valid, validation.Status);
            Assert.AreEqual(FormulaRuleCheckStatus.Valid, execution.Status);
            Assert.IsTrue(execution.Outcomes.Single().Passed);
            Assert.AreEqual("SUBTRACT(INPUT(AVERAGEMEASUREMENT),INPUT(STANDARDVALUE))", service.BuildCanonicalStructure(definition.Expression));
            Assert.AreEqual(FormulaRuleLifecycleStatus.Draft, definition.Status);
        }

        [TestMethod]
        public void ApprovedRuleWithoutTestCasesIsNotReady()
        {
            var definition = new FormulaRuleDefinition
            {
                RuleId = "unverified",
                DisplayName = "未验证规则",
                CategoryKey = "pending",
                Status = FormulaRuleLifecycleStatus.Approved,
                Inputs = new List<FormulaRuleInput> { new FormulaRuleInput { Role = "MeasurementValue" } },
                Expression = new FormulaExpressionNode { Kind = FormulaExpressionNodeKind.Input, InputRole = "MeasurementValue" }
            };

            var result = new FormulaRuleCatalogService().Validate(definition);

            Assert.AreEqual(FormulaRuleCheckStatus.NotReady, result.Status);
            StringAssert.Contains(result.Errors.Single(), "测试案例");
        }

        [TestMethod]
        public void FormulaRuleRejectsUnsupportedFunctionAndWrongArity()
        {
            var definition = new FormulaRuleDefinition
            {
                RuleId = "unsupported",
                DisplayName = "未支持表达式",
                CategoryKey = "test",
                Inputs = new List<FormulaRuleInput> { new FormulaRuleInput { Role = "Value" } },
                Expression = new FormulaExpressionNode
                {
                    Kind = FormulaExpressionNodeKind.Function,
                    Token = "VLOOKUP",
                    Arguments = new List<FormulaExpressionNode>
                    {
                        new FormulaExpressionNode { Kind = FormulaExpressionNodeKind.Input, InputRole = "Value" }
                    }
                }
            };

            var result = new FormulaRuleCatalogService().Validate(definition);

            Assert.AreEqual(FormulaRuleCheckStatus.Invalid, result.Status);
            StringAssert.Contains(result.Errors.Single(), "不支持的函数");
        }

        [TestMethod]
        public void RepositoryDoesNotAllowApprovalWithoutPassingCases()
        {
            var repository = CreateRepository();
            var definition = new FormulaRuleDefinition
            {
                RuleId = "failed-approval",
                DisplayName = "失败案例规则",
                CategoryKey = "test",
                Status = FormulaRuleLifecycleStatus.Approved,
                Inputs = new List<FormulaRuleInput> { new FormulaRuleInput { Role = "Value" } },
                Expression = new FormulaExpressionNode { Kind = FormulaExpressionNodeKind.Input, InputRole = "Value" },
                TestCases = new List<FormulaRuleTestCase>
                {
                    new FormulaRuleTestCase
                    {
                        Name = "incorrect expected value",
                        Inputs = new Dictionary<string, double> { ["Value"] = 1 },
                        ExpectedResult = 2,
                        AbsoluteTolerance = 0
                    }
                }
            };

            Assert.ThrowsException<InvalidOperationException>(() => repository.SaveFormulaRuleDefinition(definition));
            Assert.IsNull(repository.GetFormulaRuleDefinition("failed-approval", 1));
        }

        [TestMethod]
        public void TemplateFormulaEvidenceFactoryCapturesFormulaAndSemanticReferences()
        {
            var sheet = new SheetSnapshot { Name = "校准数据" };
            var formulaCell = new CellMeta
            {
                Row = 8,
                Column = 6,
                Formula = "=AVERAGE(C8:E8)-B8",
                FormulaR1C1 = "=AVERAGE(RC[-3]:RC[-1])-RC[-4]"
            };
            var roleRanges = new Dictionary<TemplateRegionRole, CellRange>
            {
                [TemplateRegionRole.StandardValue] = new CellRange { SheetName = "校准数据", StartRow = 8, EndRow = 10, StartColumn = 2, EndColumn = 2 },
                [TemplateRegionRole.MeasurementValue] = new CellRange { SheetName = "校准数据", StartRow = 8, EndRow = 10, StartColumn = 3, EndColumn = 5 }
            };

            var evidence = TemplateFormulaEvidenceFactory.Capture(
                sheet,
                formulaCell,
                roleRanges,
                "fingerprint-2",
                "item-2",
                "ErrorValue");

            Assert.IsNotNull(evidence);
            Assert.AreEqual("F8", evidence.OutputRangeA1);
            Assert.AreEqual("=AVERAGE(C8:E8)-B8", evidence.FormulaA1);
            Assert.AreEqual(2, evidence.References.Count);
            CollectionAssert.AreEqual(
                new[] { "MeasurementValue", "StandardValue" },
                evidence.References.Select(item => item.SemanticRole).ToArray());
            StringAssert.Contains(evidence.NormalizedStructure, "FORMULA:=AVERAGE(C8:E8)-B8");
            Assert.AreEqual(FormulaEvidenceReviewStatus.Captured, evidence.ReviewStatus);
        }

        private static LocalTemplateRuleCacheRepository CreateRepository()
        {
            var path = Path.Combine(Path.GetTempPath(), "ExcelCalibrationAddin.Tests", Guid.NewGuid().ToString("N") + ".sqlite");
            var repository = new LocalTemplateRuleCacheRepository(path);
            repository.Initialize();
            return repository;
        }
    }
}
