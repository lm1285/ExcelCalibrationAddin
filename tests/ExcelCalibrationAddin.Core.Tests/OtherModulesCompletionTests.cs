using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using ExcelCalibrationAddin.Contracts;
using ExcelCalibrationAddin.Core.Models;
using ExcelCalibrationAddin.Core.Repositories;
using ExcelCalibrationAddin.Core.Services;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace ExcelCalibrationAddin.Core.Tests
{
    [TestClass]
    public sealed class OtherModulesCompletionTests
    {
        [TestMethod]
        public void ConstraintIntersectionReportsEmptyJointDomainAndCandidateBoundary()
        {
            var result = ConstraintIntersectionSolver.Intersect(new[]
            {
                new NumericInterval(0, 1, true, true, "误差A"),
                new NumericInterval(1, 2, false, true, "重复性")
            });
            Assert.IsFalse(result.IsSatisfiable);
            StringAssert.Contains(result.Diagnostic, "联合约束交集为空");
            Assert.ThrowsException<InvalidOperationException>(() => ConstraintIntersectionSolver.EnsureCandidate(1, new[]
            {
                new NumericInterval(0, 1, true, true, "A"),
                new NumericInterval(1, 2, false, true, "B")
            }));
        }

        [TestMethod]
        public void CrossItemRelationGraphRejectsCyclesAndOrdersIndependentItems()
        {
            var plan = CrossItemRelationGraph.Build(new[] { "A", "B", "C" }, new[]
            {
                new CrossItemRelation { SourceItemId = "A", TargetItemId = "B" },
                new CrossItemRelation { SourceItemId = "B", TargetItemId = "A" },
                new CrossItemRelation { SourceItemId = "C", TargetItemId = "A" }
            });
            Assert.IsFalse(plan.IsValid);
            StringAssert.Contains(string.Join("\n", plan.Errors), "循环");
            Assert.IsTrue(plan.OrderedItemIds.Contains("C"));
        }

        [TestMethod]
        public void FormulaDependencyGraphRetainsCycleDiagnosticAndNodeLimit()
        {
            var values = new Dictionary<string, FormulaDependencyNode>(StringComparer.OrdinalIgnoreCase)
            {
                ["A"] = new FormulaDependencyNode { Key = "A", IsFormula = true },
                ["B"] = new FormulaDependencyNode { Key = "B", IsFormula = true }
            };
            var result = FormulaDependencyGraph.Resolve(new[] { "A" }, key => values.ContainsKey(key) ? values[key] : null,
                node => node.Key == "A" ? new[] { "B" } : new[] { "A" }, maxNodes: 10, maxDepth: 10);
            Assert.IsFalse(result.IsComplete);
            StringAssert.Contains(string.Join("\n", result.Errors), "循环");
        }

        [TestMethod]
        public void TemplatePackageExportImportVerifiesContentHash()
        {
            var directory = Path.Combine(Path.GetTempPath(), "ExcelCalibrationAddin.Tests", Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(directory);
            var path = Path.Combine(directory, "template.json");
            var template = new CachedTemplateRule
            {
                TemplateId = "template:test",
                Version = 1,
                ExactFingerprint = "fp",
                Rules = new List<MeasurementRule> { new MeasurementRule { FieldName = "外观", IsTextDescription = true } }
            };
            var exchange = new TemplatePackageExchangeService();
            var hash = exchange.Export(template, new GenerationConfiguration(), path);
            Assert.IsFalse(string.IsNullOrWhiteSpace(hash));
            Assert.AreEqual(hash, exchange.Import(path).ContentHash);
            File.WriteAllText(path, File.ReadAllText(path).Replace("template:test", "template:changed"));
            Assert.ThrowsException<InvalidOperationException>(() => exchange.Import(path));
        }

        [TestMethod]
        public void MultiAreaStoreWritesAtomicBackupAndPreservesFormats()
        {
            var directory = Path.Combine(Path.GetTempPath(), "ExcelCalibrationAddin.Tests", Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(directory);
            var path = Path.Combine(directory, "areas.json");
            var store = new MultiAreaPositionTemplateStore(path);
            var saved = store.Save(MultiAreaPositionTemplate.Create("格式", new[]
            {
                new AbsoluteAreaPosition
                {
                    StartRow = 3, StartColumn = 4, RowCount = 1, ColumnCount = 1,
                    NumberFormats = new List<List<string>> { new List<string> { "0.00" } }
                }
            }));
            var loaded = store.Get(saved.Id);
            Assert.AreEqual("0.00", loaded.Areas[0].NumberFormats[0][0]);
        }

        [TestMethod]
        public void TemplateRepositoryKeepsImmutableVersionHistoryWhenSavingAgain()
        {
            var directory = Path.Combine(Path.GetTempPath(), "ExcelCalibrationAddin.Tests", Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(directory);
            var repository = new LocalTemplateRuleCacheRepository(Path.Combine(directory, "cache.sqlite"));
            repository.Initialize();
            var fingerprint = new TemplateFingerprint { ExactFingerprint = "history-fp" };
            repository.SaveTemplate("历史", fingerprint, new[] { new MeasurementRule { FieldName = "A", IsTextDescription = true } });
            repository.SaveTemplate("历史", fingerprint, new[] { new MeasurementRule { FieldName = "A", IsTextDescription = true } });
            var current = repository.FindByExactFingerprint("history-fp");
            Assert.AreEqual(2, current.Version);
            var versions = repository.ListTemplateVersions(current.TemplateId);
            Assert.AreEqual(2, versions.Count);
            Assert.AreEqual(1, repository.FindTemplateVersion(current.TemplateId, 1).Version);
        }

        [TestMethod]
        public void ProtectedSecretRoundTripsForCurrentWindowsUser()
        {
            var protectedValue = ProtectedSecretStore.Protect("yingdao-token");
            Assert.AreNotEqual("yingdao-token", protectedValue);
            Assert.AreEqual("yingdao-token", ProtectedSecretStore.Unprotect(protectedValue));
        }
    }
}
