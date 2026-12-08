using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using ExcelCalibrationAddin.Contracts;
using ExcelCalibrationAddin.Core.Repositories;
using ExcelCalibrationAddin.Host.Services;
using ExcelCalibrationAddin.Host.Recognition;
using ExcelCalibrationAddin.Host.UseCases;
using ExcelCalibrationAddin.Host.Controllers;
using ExcelCalibrationAddin.Core.Services;
using ExcelCalibrationAddin.Host.Templates;
using ExcelCalibrationAddin.Host.Vsto;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace ExcelCalibrationAddin.Core.Tests
{
    [TestClass]
    public sealed class TemplateItemMatchingTests
    {
        [DataTestMethod]
        [DataRow(false)]
        [DataRow(true)]
        public void RenamedOrReorderedBlockContextCannotSelectAnotherSameNameInstance(bool reorder)
        {
            var original = Fixture(10);
            var changed = Fixture(10);
            foreach (var fixture in new[] { original, changed })
            {
                fixture.Rule.BlockOrdinal = 1;
                fixture.Rule.BlockRange = Range(1, 1, 3);
                fixture.Snapshot.Sheets[0].Cells.Add(new CellMeta { Row = 1, Column = 1, Text = "1、气体 CO" });
            }
            Capture(original);
            if (reorder) changed.Rule.BlockOrdinal = 2;
            else changed.Snapshot.Sheets[0].Cells.Single(c => c.Row == 1).Text = "1、气体 CO2";
            Capture(changed);
            Assert.AreNotEqual(original.Rule.MatchContract.ItemKey, changed.Rule.MatchContract.ItemKey);
            Assert.IsFalse(TemplateItemMatcher.Match(new CachedTemplateRule { Rules = new List<MeasurementRule> { original.Rule } },
                new[] { changed.Rule }).Success);
        }

        [TestMethod]
        public void DependencyCaptureBudgetFailsBeforeReadingAnOversizedBatch()
        {
            var fixture = Fixture(10);
            fixture.Snapshot.Sheets[0].Cells[2].Formula = "=" + string.Join("+",
                Enumerable.Range(0, 9).Select(i => "SUM(Params!" + (char)('A' + i) + "1:" + (char)('A' + i) + "4096)"));
            var provider = new MutableProvider();
            TemplateMatchEvidenceBuilder.CompleteDependencies(fixture.Snapshot, provider);
            Assert.AreEqual(0, provider.RangeReadCount);
            StringAssert.Contains(fixture.Snapshot.MatchEvidenceDiagnostic, "累计读取");
            TemplateMatchEvidenceBuilder.Apply(fixture.Snapshot, new[] { fixture.Rule });
            Assert.IsFalse(fixture.Rule.MatchContract.EvidenceComplete);
        }

        [TestMethod]
        public void SavePreparationMatchesRuntimeWithAllItemsAbsentByDefault()
        {
            var repository = Repository();
            var provider = new MutableProvider { Snapshot = RuntimeSheet(true) };
            var draft = Controller(repository, provider).RecognizeLocal();
            var prepared = VstoAddinFacade.PrepareRulesForTemplateSaveSnapshot(provider, draft.DraftRules);
            var save = new TemplateSaveService(repository);
            var response = save.Save("Prepared", Fingerprint("prepared"), prepared, null, true);
            Assert.IsTrue(response.SavedToLocal, response.Message);
            provider.Snapshot = RuntimeSheet(false);
            var current = Controller(repository, provider).RecognizeLocal();
            Assert.IsTrue(current.ItemMatch.Success, current.ItemMatch.Diagnostic);
        }

        [TestMethod]
        public void SaveAndMatchUseStandardColumnReferencedByErrorFormula()
        {
            var repository = Repository();
            var snapshot = RuntimeSheet(false);
            var cells = snapshot.Sheets.Single().Cells;
            cells.Single(cell => cell.Row == 3 && cell.Column == 3).Formula = "=B3-E3";
            cells.Add(new CellMeta { Row = 2, Column = 5, Text = "换算后浓度" });
            cells.Add(new CellMeta { Row = 3, Column = 5, Text = "99", RawValueText = "99" });
            var provider = new MutableProvider { Snapshot = snapshot };
            var controller = Controller(repository, provider);
            var draft = controller.RecognizeLocal();
            var indication = draft.DraftRules.Single(rule => rule.FieldAlias == "示值误差");
            Assert.AreEqual(5, indication.StandardValueSource.Range.StartColumn);
            Assert.AreEqual(5, indication.TemplateDefinition.Regions
                .Single(region => region.Role == TemplateRegionRole.StandardValue).Range.StartColumn);

            var prepared = VstoAddinFacade.PrepareRulesForTemplateSaveSnapshot(provider, draft.DraftRules);
            new TemplateSaveService(repository).Save("Prepared", draft.Recognition.Fingerprint, prepared, null, false);
            var matched = controller.RecognizeLocal();
            Assert.IsTrue(matched.ItemMatch.Success, matched.ItemMatch.Diagnostic);
        }

        [TestMethod]
        public void TemplateSaveRejectsDisabledRuleWithMissingStructuralMapping()
        {
            var repository = Repository();
            var rule = Rules("A").Single();
            rule.IsEnabled = false;
            rule.TargetRange = null;

            var exception = Assert.ThrowsException<InvalidOperationException>(() =>
                repository.SaveTemplate("Incomplete", Fingerprint("disabled-incomplete"), new[] { rule }));

            StringAssert.Contains(exception.Message, "A");
            StringAssert.Contains(exception.Message, "测量值");
        }

        [TestMethod]
        public void TextDescriptionRuleMayOmitMeasurementRange()
        {
            var repository = Repository();
            var rule = new MeasurementRule
            {
                FieldName = "二、标志和标识",
                FieldAlias = "二、标志和标识",
                IsEnabled = false,
                TemplateDefinition = new TemplateFieldDefinition
                {
                    ProjectName = "二、标志和标识",
                    SectionRange = Range(1, 1, 1)
                }
            };

            repository.SaveTemplate("Text-only", Fingerprint("text-only"), new[] { rule });

            Assert.IsNotNull(repository.FindByExactFingerprint("text-only"));
        }

        [TestMethod]
        public void TextDescriptionMatchingUsesTitleWithoutSequenceOrStructure()
        {
            var saved = new MeasurementRule
            {
                FieldName = "二、标志和标识",
                FieldAlias = "二、标志和标识",
                IsEnabled = false,
                IsTextDescription = true,
                MatchContract = new TemplateItemMatchContract
                {
                    ItemKey = "TEXT:标志和标识",
                    StructureHash = "saved-structure",
                    EvidenceComplete = true
                }
            };
            var current = new MeasurementRule
            {
                FieldName = "三、标志和标识",
                FieldAlias = "三、标志和标识",
                IsEnabled = false,
                IsTextDescription = true,
                MatchContract = new TemplateItemMatchContract
                {
                    ItemKey = "TEXT:标志和标识",
                    StructureHash = "changed-structure",
                    EvidenceComplete = true
                }
            };

            var match = TemplateItemMatcher.Match(
                new CachedTemplateRule { Rules = new List<MeasurementRule> { saved } },
                new[] { current });

            Assert.IsTrue(match.Success, match.Diagnostic);
        }

        [TestMethod]
        public void TextDescriptionOverrideCanTurnOffNameSuggestion()
        {
            var rule = new MeasurementRule
            {
                FieldName = "外观",
                TextDescriptionOverride = false
            };

            Assert.IsFalse(MeasurementRuleSemantics.IsTextDescription(rule));
        }

        [TestMethod]
        public void FinalWriteGuardRejectsStaleAddressesEvidenceChangesAndRevokedTemplate()
        {
            var repository = Repository();
            var provider = new MutableProvider { Snapshot = RuntimeSheet(true) };
            var controller = Controller(repository, provider);
            var draft = controller.RecognizeLocal();
            repository.SaveTemplate("Full", Fingerprint("published"), draft.DraftRules);
            var stale = controller.RecognizeLocal().DraftRules;
            provider.Snapshot = RuntimeSheet(false);
            var current = controller.RecognizeLocal();
            Assert.ThrowsException<TemplateMatchValidationException>(() => TemplateGenerationWriteGuard.ValidateAndRebase(current, stale));
            var requested = current.DraftRules.Select(MeasurementRuleCloner.Clone).ToList();
            requested.Last().TargetRange.StartRow++;
            Assert.ThrowsException<TemplateMatchValidationException>(() => TemplateGenerationWriteGuard.ValidateAndRebase(current, requested));
            requested = current.DraftRules.Select(MeasurementRuleCloner.Clone).ToList();
            requested[0].MatchContract.StructureHash = "tampered";
            Assert.ThrowsException<TemplateMatchValidationException>(() => TemplateGenerationWriteGuard.ValidateAndRebase(current, requested));
            current.ItemMatch.Success = false;
            Assert.ThrowsException<TemplateMatchValidationException>(() => TemplateGenerationWriteGuard.ValidateAndRebase(current, current.DraftRules));
        }

        [TestMethod]
        public void FinalWriteGuardPreservesSingleUseOverridesAndReadsFreshStandardValues()
        {
            var repository = Repository();
            var provider = new MutableProvider { Snapshot = RuntimeSheet(true) };
            var controller = Controller(repository, provider);
            repository.SaveTemplate("Full", Fingerprint("published"), controller.RecognizeLocal().DraftRules);
            var cached = controller.RecognizeLocal().DraftRules;
            var requested = VstoAddinFacade.ApplyGenerationOverride(cached, new MeasurementGenerationOverride
            {
                FieldName = cached[0].FieldName, DecimalPlaces = 5,
                CoefficientOverride = new MeasurementGenerationCoefficientOverride { AbsoluteMaximumCoefficient = 0.5 }
            });
            provider.Snapshot.Sheets[0].Cells.Single(c => c.Row == 3 && c.Column == 1).Text = "200";
            provider.Snapshot.Sheets[0].Cells.Single(c => c.Row == 3 && c.Column == 1).RawValueText = "200";
            var verified = TemplateGenerationWriteGuard.ValidateAndRebase(controller.RecognizeLocal(), requested);
            Assert.AreEqual(200.0, verified[0].FixedStandardValue);
            Assert.AreEqual(5, verified[0].FormatRule.DecimalPlaces);
            Assert.AreEqual(0.5, verified[0].GenerationCoefficientOverride.AbsoluteMaximumCoefficient);
        }

        [DataTestMethod]
        [DataRow(false)]
        [DataRow(true)]
        public void SavedManualErrorRangeWinsOverAutomaticRangeAndStillChecksLiveFormula(bool legacy)
        {
            var repository = Repository();
            var provider = new MutableProvider { Snapshot = RuntimeSheet(true) };
            var sheet = provider.Snapshot.Sheets[0];
            sheet.Cells.Add(new CellMeta { Row = 2, Column = 5, Text = "人工结果" });
            var manualError = new CellMeta { Row = 3, Column = 5, Formula = "=B3-A3" };
            sheet.Cells.Add(manualError);
            var controller = Controller(repository, provider);
            var draft = controller.RecognizeLocal();
            Assert.AreEqual(3, draft.DraftRules[0].ErrorSource.Range.StartColumn);
            var rule = draft.DraftRules[0];
            rule.ErrorSource.Range = Range(3, 5, 5);
            if (!legacy) rule.ManualRangeFields.Add("Error");
            var prepared = VstoAddinFacade.PrepareRulesForTemplateSaveSnapshot(provider, draft.DraftRules);
            Assert.IsTrue(prepared[0].MatchContract.EvidenceComplete, prepared[0].MatchContract.Diagnostic);
            new TemplateSaveService(repository).Save("Manual", draft.Recognition.Fingerprint, prepared, null, false);

            var matched = controller.RecognizeLocal();
            Assert.IsTrue(matched.ItemMatch.Success, matched.ItemMatch.Diagnostic);
            Assert.AreEqual(5, matched.Mappings[0].ErrorValueRange.StartColumn);
            var verified = TemplateGenerationWriteGuard.ValidateAndRebase(controller.RecognizeLocal(),
                VstoAddinFacade.ApplyGenerationOverride(matched.DraftRules, null));
            Assert.AreEqual(5, verified[0].ErrorSource.Range.StartColumn);
            Assert.AreEqual(5, verified[0].RowMappings[0].ErrorRange.StartColumn);

            manualError.Formula = "=B3+A3";
            var changed = controller.RecognizeLocal();
            Assert.IsFalse(changed.ItemMatch.Success);
            Assert.ThrowsException<TemplateMatchValidationException>(() =>
                TemplateGenerationWriteGuard.ValidateAndRebase(changed, matched.DraftRules));
        }

        [TestMethod]
        public void ManualRangesMoveWithTheirItemAndKeepExplicitClears()
        {
            var repository = Repository();
            var provider = new MutableProvider { Snapshot = WithManualFields(true, 11) };
            var controller = Controller(repository, provider);
            var draft = controller.RecognizeLocal();
            var rule = draft.DraftRules.Last();
            Assert.AreEqual(6, rule.ResultSource.Range.StartColumn);
            rule.ErrorSource.Range = Range(11, 5, 5);
            rule.ResultSource = null;
            rule.ManualRangeFields.AddRange(new[] { "Error", "Result" });
            var prepared = VstoAddinFacade.PrepareRulesForTemplateSaveSnapshot(provider, draft.DraftRules,
                draft.Recognition.Fingerprint.ExactFingerprint);
            new TemplateSaveService(repository).Save("Manual", draft.Recognition.Fingerprint, prepared, null, false);

            provider.Snapshot = WithManualFields(false, 7);
            var matched = controller.RecognizeLocal();
            Assert.IsTrue(matched.ItemMatch.Success, matched.ItemMatch.Diagnostic);
            var moved = matched.DraftRules.Last();
            Assert.AreEqual(7, moved.ErrorSource.Range.StartRow);
            Assert.AreEqual(5, moved.ErrorSource.Range.StartColumn);
            Assert.IsNull(moved.ResultSource);
            Assert.IsNull(matched.Mappings.Last().ResultRange);
            Assert.IsNull(moved.RowMappings.Single().ResultRange);
            Assert.ThrowsException<InvalidOperationException>(() => VstoAddinFacade.PrepareRulesForTemplateSaveSnapshot(
                provider, draft.DraftRules, draft.Recognition.Fingerprint.ExactFingerprint));

            provider.Snapshot.Sheets[0].Cells.RemoveAll(cell => cell.Row == 7 && cell.Column == 5);
            var missing = controller.RecognizeLocal();
            Assert.IsFalse(missing.ItemMatch.Success);
            StringAssert.Contains(missing.ItemMatch.Diagnostic, "超出当前工作簿已读取的区域");
        }

        [DataTestMethod]
        [DataRow(false)]
        [DataRow(true)]
        public void ClearingMeasurementsKeepsSavedLayoutDespiteChangedFormulaResult(bool legacy)
        {
            var repository = Repository();
            var provider = new MutableProvider { Snapshot = WithManualFields(true, 3) };
            var cells = provider.Snapshot.Sheets[0].Cells;
            var measurement = cells.Single(cell => cell.Row == 3 && cell.Column == 2);
            measurement.Text = measurement.RawValueText = "101";
            var conclusion = cells.Single(cell => cell.Row == 3 && cell.Column == 6);
            conclusion.Formula = "=IF(ABS(E3)<=1,\"P\",\"F\")";
            conclusion.Text = conclusion.RawValueText = "P";
            conclusion.NumberFormat = "0.0%";
            var controller = Controller(repository, provider);
            var draft = controller.RecognizeLocal();
            var rule = draft.DraftRules.First();
            rule.ErrorSource.Range = Range(3, 5, 5);
            if (!legacy) rule.ManualRangeFields.Add("Error");
            var prepared = VstoAddinFacade.PrepareRulesForTemplateSaveSnapshot(provider, draft.DraftRules);
            if (legacy)
            {
                foreach (var saved in prepared)
                {
                    saved.MatchContract.SchemaVersion = 1;
                    saved.MatchContract.StructureHash = saved.MatchContract.LegacyStructureHashes[0];
                }
            }
            new TemplateSaveService(repository).Save("Cleared measurements", draft.Recognition.Fingerprint, prepared, null, false);

            measurement.Text = measurement.RawValueText = string.Empty;
            conclusion.Text = conclusion.RawValueText = "#DIV/0!";
            var matched = controller.RecognizeLocal();
            Assert.AreNotEqual(draft.Recognition.Fingerprint.ExactFingerprint, matched.Recognition.Fingerprint.ExactFingerprint);
            Assert.IsTrue(matched.ItemMatch.Success, matched.ItemMatch.Diagnostic);
            Assert.AreEqual(5, matched.DraftRules.First().ErrorSource.Range.StartColumn);
            var verified = TemplateGenerationWriteGuard.ValidateAndRebase(controller.RecognizeLocal(), matched.DraftRules);
            Assert.AreEqual(2, verified.First().WritableCells.Single().Column);

            conclusion.Formula = "=IF(ABS(E3)<1,\"P\",\"F\")";
            var changed = controller.RecognizeLocal();
            Assert.IsFalse(changed.ItemMatch.Success);
            Assert.ThrowsException<TemplateMatchValidationException>(() =>
                TemplateGenerationWriteGuard.ValidateAndRebase(changed, matched.DraftRules));

            conclusion.Formula = "=IF(ABS(E3)<=1,\"P\",\"F\")";
            cells.Single(cell => cell.Row == 2 && cell.Column == 6).Text = "结论（%FS）";
            Assert.IsFalse(controller.RecognizeLocal().ItemMatch.Success);
        }

        private static WorkbookSnapshot WithManualFields(bool includeMiddle, int row)
        {
            var snapshot = RuntimeSheet(includeMiddle);
            snapshot.Sheets[0].Cells.AddRange(new[]
            {
                new CellMeta { Row = row - 1, Column = 5, Text = "人工结果" },
                new CellMeta { Row = row, Column = 5, Formula = $"=B{row}-A{row}" },
                new CellMeta { Row = row - 1, Column = 6, Text = "结论" },
                new CellMeta { Row = row, Column = 6, Text = "合格", RawValueText = "合格" }
            });
            return snapshot;
        }

        [TestMethod]
        public void RuntimeRecognitionMatchesOptionalDeletionAtMovedCoordinatesAndRejectsFormulaChanges()
        {
            var repository = Repository();
            var provider = new MutableProvider { Snapshot = RuntimeSheet(true) };
            var controller = Controller(repository, provider);
            var draft = controller.RecognizeLocal();
            Assert.AreEqual(3, draft.DraftRules.Count);
            foreach (var rule in draft.DraftRules) Assert.IsTrue(rule.MatchContract.EvidenceComplete, rule.FieldName + rule.MatchContract.Diagnostic);
            repository.SaveTemplate("Full", Fingerprint("published"), draft.DraftRules);
            provider.Snapshot = RuntimeSheet(false);
            var matched = controller.RecognizeLocal();
            Assert.IsTrue(matched.ItemMatch.Success, matched.ItemMatch.Diagnostic);
            Assert.AreEqual(2, matched.DraftRules.Count);
            Assert.AreEqual(7, matched.DraftRules.Last().TargetRange.StartRow);
            provider.Snapshot.Sheets[0].Cells.Single(c => c.Row == 7 && c.Column == 3).Formula = "=B7+A7";
            var changed = controller.RecognizeLocal();
            Assert.IsFalse(changed.ItemMatch.Success);
        }

        [TestMethod]
        public void LocalSaveRoundTripPreserveMatchEvidenceWhileRemovingBusinessValues()
        {
            var repository = Repository();
            var provider = new MutableProvider { Snapshot = RuntimeSheet(true) };
            var draft = Controller(repository, provider).RecognizeLocal();
            var service = new TemplateSaveService(repository);
            var saved = service.Save("Full", Fingerprint("published"), draft.DraftRules, null, true);
            Assert.IsTrue(saved.SavedToLocal, saved.Message);
            var loaded = repository.ListSavedTemplates().Single();
            Assert.IsTrue(loaded.Rules.All(r => r.MatchContract.EvidenceComplete));
            Assert.IsTrue(loaded.Rules.All(r => !r.FixedStandardValue.HasValue && r.ErrorFormula == null));
            Assert.IsTrue(loaded.Rules.All(r => r.TemplateDefinition.Regions.All(region => region.Formula == null)));
            provider.Snapshot = RuntimeSheet(false);
            var match = Controller(repository, provider).RecognizeLocal();
            Assert.IsTrue(match.ItemMatch.Success, match.ItemMatch.Diagnostic);
        }

        [TestMethod]
        public void SharedSummaryDependencyBlocksMissingOptionalItem()
        {
            var fixture = Fixture(10);
            var other = Fixture(20).Rule;
            other.FieldName = other.FieldAlias = "Other";
            var second = Fixture(20).Snapshot.Sheets[0].Cells;
            fixture.Snapshot.Sheets[0].Cells.AddRange(second);
            fixture.Snapshot.Sheets[0].Cells.Add(new CellMeta { Row = 30, Column = 3, Formula = "=C10+C20" });
            TemplateMatchEvidenceBuilder.Apply(fixture.Snapshot, new[] { fixture.Rule, other });
            Assert.IsTrue(fixture.Rule.MatchContract.EvidenceComplete, fixture.Rule.MatchContract.Diagnostic);
            CollectionAssert.Contains(fixture.Rule.MatchContract.RequiredItemKeys, TemplateMatchEvidenceBuilder.ItemKey(other));
        }

        [TestMethod]
        public void DependencyCaptureReadsOnlyReferencedRangesAndDetectsTruncation()
        {
            var fixture = Fixture(10);
            fixture.Snapshot.Sheets[0].Cells[2].Formula = "=B10-A10+'Param Sheet'!A1";
            var provider = new MutableProvider { Snapshot = new WorkbookSnapshot { Sheets = new List<SheetSnapshot> { new SheetSnapshot { Name = "Param Sheet", Cells = new List<CellMeta> { new CellMeta { Row = 1, Column = 1, Formula = "=1+1" } } } } } };
            TemplateMatchEvidenceBuilder.CompleteDependencies(fixture.Snapshot, provider);
            Assert.AreEqual(1, provider.RangeReadCount);
            Assert.AreEqual(string.Empty, fixture.Snapshot.MatchEvidenceDiagnostic);
            Capture(fixture);
            var missing = Fixture(10);
            missing.Snapshot.Sheets[0].Cells[2].Formula = "=Params!A1";
            TemplateMatchEvidenceBuilder.CompleteDependencies(missing.Snapshot, provider);
            Assert.IsFalse(string.IsNullOrWhiteSpace(missing.Snapshot.MatchEvidenceDiagnostic));
        }

        private static AddinWorkflowController Controller(LocalTemplateRuleCacheRepository repository, MutableProvider provider)
        {
            var recognition = new TemplateRecognitionUseCase(provider, new TemplateFingerprintBuilder(), new FieldMatcher());
            return new AddinWorkflowController(new PluginWorkflowOrchestrator(recognition, null, repository),
                new MeasurementRuleDraftBuilder(new NumberFormatInterpreter()), new MeasurementRuleParameterResolver());
        }
        private static WorkbookSnapshot RuntimeSheet(bool includeMiddle)
        {
            var names = includeMiddle ? new[] { "示值误差", "基本误差", "响应时间" } : new[] { "示值误差", "响应时间" };
            var cells = new List<CellMeta>();
            for (var i = 0; i < names.Length; i++)
            {
                var start = i * 4 + 1;
                cells.Add(new CellMeta { Row = start, Column = 1, Text = names[i] });
                for (var column = 1; column <= 4; column++)
                    cells.Add(new CellMeta { Row = start + 1, Column = column, Text = new[] { "标准值", "测量值", "误差", "技术要求" }[column - 1] });
                cells.Add(new CellMeta { Row = start + 2, Column = 1, Text = "100", RawValueText = "100" });
                cells.Add(new CellMeta { Row = start + 2, Column = 2, NumberFormat = "0.00" });
                cells.Add(new CellMeta { Row = start + 2, Column = 3, Formula = "=B" + (start + 2) + "-A" + (start + 2) });
                cells.Add(new CellMeta { Row = start + 2, Column = 4, Text = "±1", RawValueText = "±1" });
            }
            return new WorkbookSnapshot { WorkbookName = "Runtime.xlsx", Sheets = new List<SheetSnapshot> { new SheetSnapshot { Name = "Sheet1", Cells = cells } } };
        }
        private sealed class MutableProvider : IWorkbookSnapshotProvider
        {
            public WorkbookSnapshot Snapshot { get; set; }
            public int RangeReadCount { get; private set; }
            public WorkbookSnapshot Capture() => Snapshot;
            public WorkbookSnapshot Capture(IEnumerable<CellRange> ranges) { RangeReadCount++; return Snapshot; }
            public string GetActiveSheetName() => "Sheet1";
        }
        [DataTestMethod]
        [DataRow("{}")]
        [DataRow("{\"AllowAbsent\":false}")]
        [DataRow("{\"AllowAbsent\":true}")]
        public void AllItemsMayBeAbsentWithoutConfigurationIncludingLegacyFlags(string legacyJson)
        {
            var saved = Rules("A", "B", "C");
            var contract = Newtonsoft.Json.JsonConvert.DeserializeObject<TemplateItemMatchContract>(legacyJson);
            contract.ItemKey = saved[1].MatchContract.ItemKey;
            contract.StructureHash = saved[1].MatchContract.StructureHash;
            contract.EvidenceComplete = true;
            saved[1].MatchContract = contract;
            var template = new CachedTemplateRule { Rules = saved };
            foreach (var names in new[] { new[] { "A", "C" }, new[] { "B" }, new[] { "C" } })
            {
                var matched = TemplateItemMatcher.Match(template, Rules(names));
                Assert.IsTrue(matched.Success, matched.Diagnostic);
                CollectionAssert.AreEqual(names, matched.SelectedRules.Select(r => r.FieldName).ToArray());
                CollectionAssert.AreEquivalent(new[] { "A", "B", "C" }.Except(names).ToArray(), matched.MissingItemKeys);
            }
            Assert.IsFalse(TemplateItemMatcher.Match(template, Rules()).Success);
        }

        [TestMethod]
        public void DependencyOnMissingOptionalItemStillBlocks()
        {
            var saved = Rules("A", "B", "C");
            saved[2].MatchContract.RequiredItemKeys.Add("B");
            var result = TemplateItemMatcher.Match(new CachedTemplateRule { Rules = saved }, Rules("A", "C"));
            Assert.IsFalse(result.Success);
            StringAssert.Contains(result.Diagnostic, "依赖缺失");
        }

        [TestMethod]
        public void ExtraItemsDuplicateIdentitiesAndLegacyEvidenceAreBlocked()
        {
            var template = new CachedTemplateRule { Rules = Rules("A") };
            Assert.IsFalse(TemplateItemMatcher.Match(template, Rules("A", "D")).Success);
            Assert.IsFalse(TemplateItemMatcher.Match(template, Rules("A", "A")).Success);
            template.Rules[0].MatchContract = null;
            Assert.IsFalse(TemplateItemMatcher.Match(template, Rules("A")).Success);
        }

        [TestMethod]
        public void MultipleTemplatesNeverUseRecencyOrExtraItemCountToChoose()
        {
            var repository = Repository();
            var larger = Rules("A", "B");
            repository.SaveTemplate("Full", Fingerprint("full"), larger);
            repository.SaveTemplate("Small", Fingerprint("small"), Rules("A"));
            var match = repository.MatchCurrentItems(Rules("A"));
            Assert.IsFalse(match.Success);
            Assert.AreEqual(2, match.CandidateNames.Count);
            Assert.IsNull(repository.FindBestSubsetMatch(Rules("A")));
        }

        [TestMethod]
        public void ContractSurvivesCloningAndCacheRoundTrip()
        {
            var rule = Rules("A")[0];
            rule.MatchContract.RequiredItemKeys.Add("B");
            var clone = MeasurementRuleCloner.Clone(rule);
            clone.MatchContract.RequiredItemKeys.Clear();
            Assert.AreEqual(1, rule.MatchContract.RequiredItemKeys.Count);
            var repository = Repository();
            repository.SaveTemplate("Full", Fingerprint("full"), new[] { rule });
            var loaded = repository.ListSavedTemplates().Single().Rules.Single().MatchContract;
            Assert.AreEqual(rule.MatchContract.StructureHash, loaded.StructureHash);
            CollectionAssert.AreEqual(new[] { "B" }, loaded.RequiredItemKeys);
        }

        [TestMethod]
        public void EvidenceAllowsMovedRowsAndChangedBusinessValuesAndPrecision()
        {
            var first = Fixture(10);
            var moved = Fixture(4);
            moved.Snapshot.Sheets[0].Cells.Single(c => c.Column == 1).RawValueText = "200";
            moved.Snapshot.Sheets[0].Cells.Single(c => c.Column == 2).NumberFormat = "0.00000";
            Capture(first); Capture(moved);
            Assert.AreEqual(first.Rule.MatchContract.StructureHash, moved.Rule.MatchContract.StructureHash);
            Assert.IsTrue(TemplateItemMatcher.Match(new CachedTemplateRule { Rules = new List<MeasurementRule> { first.Rule } }, new[] { moved.Rule }).Success);
        }

        [DataTestMethod]
        [DataRow("formula")]
        [DataRow("unit")]
        [DataRow("merge")]
        [DataRow("row")]
        [DataRow("absolute")]
        public void ChangedStructuralEvidenceIsBlocked(string change)
        {
            var original = Fixture(10); var changed = Fixture(10);
            Capture(original);
            if (change == "formula") changed.Snapshot.Sheets[0].Cells.Single(c => c.Column == 3).Formula = "=B10+A10";
            if (change == "absolute") changed.Snapshot.Sheets[0].Cells.Single(c => c.Column == 3).Formula = "=B10-$A$10";
            if (change == "unit") changed.Rule.TemplateDefinition.Regions[0].Unit = "mV";
            if (change == "merge") changed.Snapshot.Sheets[0].Cells[0].MergeRange = Range(10, 1, 2);
            if (change == "row") changed.Rule.RowMappings[0].StandardValueOrdinal = 2;
            Capture(changed);
            Assert.IsFalse(TemplateItemMatcher.Match(new CachedTemplateRule { Rules = new List<MeasurementRule> { original.Rule } }, new[] { changed.Rule }).Success);
        }

        [TestMethod]
        public void StringsAreNotReferencesAndLiteralCaseAndSpacesRemainSignificant()
        {
            var a = Fixture(10); var b = Fixture(10);
            a.Snapshot.Sheets[0].Cells[2].Formula = "=IF(B10>A10,\"A1 Yes\",\"No\")";
            b.Snapshot.Sheets[0].Cells[2].Formula = "=IF(B10>A10,\"A1 yes\",\"No\")";
            Capture(a); Capture(b);
            Assert.AreNotEqual(a.Rule.MatchContract.StructureHash, b.Rule.MatchContract.StructureHash);
        }

        [DataTestMethod]
        [DataRow("=INDIRECT(\"A10\")")]
        [DataRow("=C10")]
        [DataRow("=UnknownName")]
        [DataRow("=MyUdf(A10)")]
        [DataRow("=SUM(A:A)")]
        public void UnprovenOrCircularDependenciesNeverProduceCompleteEvidence(string formula)
        {
            var fixture = Fixture(10);
            fixture.Snapshot.Sheets[0].Cells[2].Formula = formula;
            TemplateMatchEvidenceBuilder.Apply(fixture.Snapshot, new[] { fixture.Rule });
            Assert.IsFalse(fixture.Rule.MatchContract.EvidenceComplete);
        }

        [TestMethod]
        public void AuxiliaryFormulaChangesAndCrossItemDependencyAreCaptured()
        {
            var fixture = Fixture(10);
            fixture.Snapshot.Sheets[0].Cells[2].Formula = "=B10-A10+Params!A1";
            fixture.Snapshot.Sheets.Add(new SheetSnapshot { Name = "Params", Cells = new List<CellMeta> { new CellMeta { Row = 1, Column = 1, Formula = "=1+1" } } });
            Capture(fixture);
            var hash = fixture.Rule.MatchContract.StructureHash;
            fixture.Snapshot.Sheets[1].Cells[0].Formula = "=1+2";
            Capture(fixture);
            Assert.AreNotEqual(hash, fixture.Rule.MatchContract.StructureHash);
            var other = Rules("Other")[0];
            other.TargetRange = Range(1, 1, 1, "Params");
            other.TemplateDefinition = new TemplateFieldDefinition { SectionRange = Range(1, 1, 1, "Params") };
            TemplateMatchEvidenceBuilder.Apply(fixture.Snapshot, new[] { fixture.Rule, other });
            CollectionAssert.Contains(fixture.Rule.MatchContract.RequiredItemKeys, TemplateMatchEvidenceBuilder.ItemKey(other));
        }

        private static void Capture((WorkbookSnapshot Snapshot, MeasurementRule Rule) fixture)
        {
            TemplateMatchEvidenceBuilder.Apply(fixture.Snapshot, new[] { fixture.Rule });
            Assert.IsTrue(fixture.Rule.MatchContract.EvidenceComplete, fixture.Rule.MatchContract.Diagnostic);
        }
        private static (WorkbookSnapshot Snapshot, MeasurementRule Rule) Fixture(int row)
        {
            var rule = Rules("示值误差")[0];
            rule.TargetRange = Range(row, 2, 2);
            rule.WritableCells = new List<CellAddress> { new CellAddress { Row = row, Column = 2 } };
            rule.RowMappings = new List<MeasurementRowMapping> { new MeasurementRowMapping { Row = row, IsComplete = true, RowOrdinal = 1, StandardValueOrdinal = 1, StandardValueRange = Range(row, 1, 1), MeasurementCells = rule.WritableCells, ErrorRange = Range(row, 3, 3) } };
            rule.TemplateDefinition = new TemplateFieldDefinition { ProjectName = rule.FieldName, SectionRange = Range(row, 1, 3), Regions = new List<TemplateRegionDefinition> { new TemplateRegionDefinition { Role = TemplateRegionRole.StandardValue, Range = Range(row, 1, 1), Unit = "V" }, new TemplateRegionDefinition { Role = TemplateRegionRole.MeasurementValue, Range = Range(row, 2, 2), Unit = "V" }, new TemplateRegionDefinition { Role = TemplateRegionRole.ErrorValue, Range = Range(row, 3, 3), Unit = "V" } } };
            var snapshot = new WorkbookSnapshot { Sheets = new List<SheetSnapshot> { new SheetSnapshot { Name = "Sheet1", Cells = new List<CellMeta> { new CellMeta { Row = row, Column = 1, RawValueText = "100" }, new CellMeta { Row = row, Column = 2, RawValueText = "100.1" }, new CellMeta { Row = row, Column = 3, Formula = "=B" + row + "-A" + row } } } } };
            return (snapshot, rule);
        }
        private static List<MeasurementRule> Rules(params string[] names) => names.Select((name, i) => new MeasurementRule { FieldName = name, FieldAlias = name, TargetRange = Range(i + 1, 2, 2), FixedStandardValue = 10, FixedMpe = 1, ErrorSource = new ParameterSource { Range = Range(i + 1, 3, 3) }, MatchContract = new TemplateItemMatchContract { ItemKey = name, StructureHash = "verified-" + name, EvidenceComplete = true } }).ToList();
        private static CellRange Range(int row, int start, int end, string sheet = "Sheet1") => new CellRange { SheetName = sheet, StartRow = row, EndRow = row, StartColumn = start, EndColumn = end };
        private static TemplateFingerprint Fingerprint(string key) => new TemplateFingerprint { ExactFingerprint = key };
        private static LocalTemplateRuleCacheRepository Repository()
        {
            var repository = new LocalTemplateRuleCacheRepository(Path.Combine(Path.GetTempPath(), "ExcelCalibrationAddin.Tests", Guid.NewGuid().ToString("N") + ".sqlite"));
            repository.Initialize(); return repository;
        }
    }
}
