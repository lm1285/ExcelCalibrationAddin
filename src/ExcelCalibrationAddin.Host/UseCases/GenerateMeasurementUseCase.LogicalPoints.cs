using System;
using System.Collections.Generic;
using System.Linq;
using ExcelCalibrationAddin.Contracts;
using ExcelCalibrationAddin.Core.Services;
using ExcelCalibrationAddin.Host.Generation;
using ExcelCalibrationAddin.Host.Services;

namespace ExcelCalibrationAddin.Host.UseCases
{
    public sealed partial class GenerateMeasurementUseCase
    {
        private RulePreview GenerateLogicalMappedPreview(MeasurementRule rule, MeasurementValueGenerator generator,
            WorkbookSnapshot snapshot, MeasurementGenerationSession session)
        {
            if (snapshot == null || rule.RowMappings.Any(mapping => mapping == null || !mapping.IsComplete))
                throw new InvalidOperationException("逻辑测量点映射不完整，不能生成。");
            var values = new List<double>();
            var display = new List<string>();
            var cells = new List<CellAddress>();
            foreach (var pointRule in RuntimeJudgementRules.Expand(rule))
            {
                _structureAnalyzer.Apply(snapshot, new[] { pointRule });
                var current = new MeasurementRuleParameterResolver().Apply(snapshot, new[] { pointRule }).Single();
                if (!current.FixedStandardValue.HasValue)
                    throw new InvalidOperationException("逻辑测量点的当前标准值为空或无效。");
                GenerationRuleValidator.ValidateFormulaDependencies(current);
                var key = session.BuildTrendKey(current, ResolveMeasurementUnit(session, current));
                var point = GeneratePointValues(current, generator, snapshot, current.WritableCells,
                    current.FixedStandardValue.Value, null, null, session, LoadTrendErrors(session, key, current), key);
                values.AddRange(point.Result.RawValues);
                display.AddRange(point.Result.DisplayValues);
                cells.AddRange(current.WritableCells);
            }
            return new RulePreview { Rule = rule, TargetRange = rule.TargetRange, WritableCells = cells,
                RawValues = values, DisplayValues = display, WarningMessages = BuildGenerationWarnings(rule) };
        }
    }
}
