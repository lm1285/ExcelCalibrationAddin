using System;
using System.Globalization;
using ExcelCalibrationAddin.Contracts;

namespace ExcelCalibrationAddin.Core.Services
{
    public sealed class MeasurementPrecision
    {
        public int DecimalPlaces { get; set; }
        public string Source { get; set; }
    }

    /// <summary>Resolves precision in stored-value units, including Excel's percent scale.</summary>
    public static class MeasurementPrecisionResolver
    {
        public static MeasurementPrecision Resolve(CellMeta cell, FormatRule configured = null, double? magnitude = null)
        {
            var format = new NumberFormatInterpreter().Interpret(cell?.NumberFormat);
            if (format.DecimalPlaces.HasValue)
            {
                var places = format.DecimalPlaces.Value + (format.IsPercentage ? 2 : 0);
                if (format.IsScientificNotation)
                {
                    double value;
                    if (!double.TryParse(cell?.RawValueText, NumberStyles.Float, CultureInfo.InvariantCulture, out value) || value == 0)
                    {
                        value = magnitude.GetValueOrDefault();
                    }
                    if (value == 0 || double.IsNaN(value) || double.IsInfinity(value))
                    {
                        throw new InvalidOperationException("科学计数格式缺少有效数量级，请明确配置业务精度。");
                    }
                    places -= (int)Math.Floor(Math.Log10(Math.Abs(value)));
                }
                return Checked(places, "target.NumberFormat");
            }

            if (configured?.DecimalPlacesExplicitlyConfigured == true && configured.DecimalPlaces.HasValue)
                return Checked(configured.DecimalPlaces.Value + (format.IsPercentage ? 2 : 0), "configuration.ExplicitDecimalPlaces");

            // General and empty cells do not establish a business resolution. A saved,
            // explicit decimal setting is allowed, but displayed old values are not evidence.
            if (configured?.DecimalPlaces.HasValue == true && string.IsNullOrWhiteSpace(configured.RawNumberFormat))
            {
                return Checked(configured.DecimalPlaces.Value + (configured.IsPercentage ? 2 : 0), "configuration.DecimalPlaces");
            }
            throw new InvalidOperationException(
                $"R{cell?.Row ?? 0}C{cell?.Column ?? 0} 的 General/空白格式无法确定生成精度，请设置数字格式或明确配置小数位数。");
        }

        private static MeasurementPrecision Checked(int places, string source)
        {
            if (places < 0 || places > 15)
            {
                throw new InvalidOperationException("当前格式要求的数值精度超出支持的 0–15 位，请明确配置业务分辨力。");
            }
            return new MeasurementPrecision { DecimalPlaces = places, Source = source };
        }
    }
}
