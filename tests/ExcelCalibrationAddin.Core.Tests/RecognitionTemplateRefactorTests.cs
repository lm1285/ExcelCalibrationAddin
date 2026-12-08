using System.Collections.Generic;
using System.Linq;
using ExcelCalibrationAddin.Contracts;
using ExcelCalibrationAddin.Core.Services;
using ExcelCalibrationAddin.Host.Recognition;
using ExcelCalibrationAddin.Host.Services;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace ExcelCalibrationAddin.Core.Tests
{
    [TestClass]
    public sealed class RecognitionTemplateRefactorTests
    {
        [TestMethod]
        public void TextNormalizationKeepsRawMeaningAndBuildsStableInstanceKey()
        {
            Assert.AreEqual("响应时间(S)", TemplateTextNormalizer.NormalizeTitle(" 1、响应时间（s）\r\n"));
            var key = TemplateTextNormalizer.BuildInstanceKey("示值误差", new[] { "元素：Cu", "波长=324.7nm" });
            StringAssert.Contains(key, "ELEMENT:CU");
            StringAssert.Contains(key, "WAVELENGTH:324.7NM");
        }

        [TestMethod]
        public void HorizontalStandardSeriesMapsEachColumnToVerticalMeasurements()
        {
            var sheet = new SheetSnapshot { Name = "Sheet1", Cells = new List<CellMeta>() };
            for (var column = 1; column <= 5; column++)
                sheet.Cells.Add(new CellMeta { Row = 1, Column = column, RawValueText = column.ToString() });
            for (var row = 2; row <= 4; row++)
                for (var column = 1; column <= 5; column++)
                    sheet.Cells.Add(new CellMeta { Row = row, Column = column });

            var rule = new MeasurementRule
            {
                FieldName = "傅立叶示值误差",
                FieldAlias = "傅立叶示值误差",
                StandardValueSource = new ParameterSource { Range = Range(1, 1, 1, 5) },
                TargetRange = Range(2, 1, 4, 5),
                WritableCells = Enumerable.Range(2, 3).SelectMany(row => Enumerable.Range(1, 5)
                    .Select(column => new CellAddress { Row = row, Column = column })).ToList(),
                ErrorSource = new ParameterSource { Range = Range(5, 1, 5, 5) },
                MpeSource = new ParameterSource { Range = Range(6, 1, 6, 5) }
            };
            var mappings = new RowMappingBuilder().Build(new WorkbookSnapshot { Sheets = new List<SheetSnapshot> { sheet } }, rule);

            Assert.AreEqual(5, mappings.Count);
            Assert.IsTrue(mappings.All(mapping => mapping.Axis == HeaderAxis.Column && mapping.MeasurementCells.Count == 3));
            Assert.AreEqual(5, mappings.Select(mapping => mapping.MeasurementPointId).Distinct().Count());
            rule.RowMappings = mappings;
            var definition = new TemplateFieldDefinitionBuilder(new NumberFormatInterpreter()).Build(sheet, rule);
            Assert.AreEqual(5, definition.MeasurementGroups.Single().Points.Count);
        }

        [TestMethod]
        public void VerticalStandardSeriesMapsEachRowToHorizontalMeasurements()
        {
            var sheet = new SheetSnapshot { Name = "Sheet1", Cells = new List<CellMeta>() };
            for (var row = 1; row <= 5; row++)
                sheet.Cells.Add(new CellMeta { Row = row, Column = 1, RawValueText = row.ToString() });
            for (var row = 1; row <= 5; row++)
                for (var column = 2; column <= 4; column++)
                    sheet.Cells.Add(new CellMeta { Row = row, Column = column });

            var rule = new MeasurementRule
            {
                FieldName = "示值误差",
                FieldAlias = "示值误差",
                StandardValueSource = new ParameterSource { Range = Range(1, 1, 5, 1) },
                TargetRange = Range(1, 2, 5, 4),
                WritableCells = Enumerable.Range(1, 5).SelectMany(row => Enumerable.Range(2, 3)
                    .Select(column => new CellAddress { Row = row, Column = column })).ToList(),
                ErrorSource = new ParameterSource { Range = Range(1, 5, 5, 5) },
                MpeSource = new ParameterSource { Range = Range(1, 6, 5, 6) }
            };
            var mappings = new RowMappingBuilder().Build(new WorkbookSnapshot { Sheets = new List<SheetSnapshot> { sheet } }, rule);

            Assert.AreEqual(5, mappings.Count);
            Assert.IsTrue(mappings.All(mapping => mapping.Axis == HeaderAxis.Row && mapping.MeasurementCells.Count == 3));
        }

        [TestMethod]
        public void CurveRolesAndFormulaEvidenceArePersistedTogether()
        {
            var sheet = new SheetSnapshot
            {
                Name = "Sheet1",
                Cells = new List<CellMeta>
                {
                    new CellMeta { Row = 1, Column = 1, Text = "标准系列" },
                    new CellMeta { Row = 1, Column = 2, Text = "测量系列" },
                    new CellMeta { Row = 2, Column = 1, RawValueText = "1" },
                    new CellMeta { Row = 2, Column = 2, RawValueText = "2" },
                    new CellMeta { Row = 3, Column = 1, RawValueText = "2" },
                    new CellMeta { Row = 3, Column = 2, RawValueText = "4" },
                    new CellMeta { Row = 2, Column = 3, Formula = "=SLOPE(A2:A3,B2:B3)" }
                }
            };
            var mapping = new TemplateRegionMapping
            {
                ProjectName = "校准曲线",
                SectionRange = Range(1, 1, 3, 3),
                MeasurementValueRange = Range(2, 2, 3, 2),
                CurveStandardSeriesRange = Range(2, 1, 3, 1),
                CurveMeasurementSeriesRange = Range(2, 2, 3, 2),
                CurveSlopeRange = Range(2, 3, 2, 3),
                CurveInterceptRange = Range(2, 3, 2, 3),
                CurveCorrelationRange = Range(2, 3, 2, 3)
            };
            var definition = new TemplateFieldDefinitionBuilder(new NumberFormatInterpreter()).Build(sheet, mapping);
            Assert.IsTrue(definition.Regions.Any(region => region.Role == TemplateRegionRole.CurveStandardSeries));
            Assert.IsTrue(definition.Regions.Any(region => region.Role == TemplateRegionRole.CurveMeasurementSeries));
            Assert.IsTrue(definition.Regions.Any(region => region.Role == TemplateRegionRole.CurveSlope));

            var rule = new MeasurementRule
            {
                FieldName = "校准曲线",
                FieldAlias = "校准曲线",
                TargetRange = Range(2, 2, 3, 2),
                WritableCells = new List<CellAddress> { new CellAddress { Row = 2, Column = 2 }, new CellAddress { Row = 3, Column = 2 } },
                RowMappings = new List<MeasurementRowMapping> { new MeasurementRowMapping { Row = 2, IsComplete = true } },
                TemplateDefinition = definition
            };
            TemplateMatchEvidenceBuilder.Apply(new WorkbookSnapshot { Sheets = new List<SheetSnapshot> { sheet } }, new[] { rule });
            Assert.IsTrue(rule.MatchContract.EvidenceComplete, rule.MatchContract.Diagnostic);
        }

        private static CellRange Range(int startRow, int startColumn, int endRow, int endColumn)
        {
            return new CellRange { SheetName = "Sheet1", StartRow = startRow, StartColumn = startColumn, EndRow = endRow, EndColumn = endColumn };
        }
    }
}
