using System;
using System.Collections.Generic;
using System.Linq;
using ExcelCalibrationAddin.Contracts;

namespace ExcelCalibrationAddin.Core.Services
{
    public sealed class NumericInterval
    {
        public double Lower { get; }
        public double Upper { get; }
        public bool IncludesLower { get; }
        public bool IncludesUpper { get; }
        public string Source { get; }

        public NumericInterval(double lower, double upper, bool includesLower = true, bool includesUpper = true, string source = null)
        {
            if (double.IsNaN(lower) || double.IsInfinity(lower) || double.IsNaN(upper) || double.IsInfinity(upper) || lower > upper)
                throw new ArgumentException("数值区间必须为有限值且下限不能大于上限。");
            Lower = lower;
            Upper = upper;
            IncludesLower = includesLower;
            IncludesUpper = includesUpper;
            Source = source ?? string.Empty;
        }

        public bool Contains(double value)
        {
            if (double.IsNaN(value) || double.IsInfinity(value)) return false;
            return (value > Lower || IncludesLower && value == Lower) &&
                   (value < Upper || IncludesUpper && value == Upper);
        }
    }

    public sealed class ConstraintIntersectionResult
    {
        public bool IsSatisfiable { get; internal set; }
        public NumericInterval Interval { get; internal set; }
        public IReadOnlyList<string> Conflicts { get; internal set; } = new List<string>();
        public string Diagnostic { get; internal set; } = string.Empty;
    }

    /// <summary>Combines independently declared limits before a candidate is generated.</summary>
    public static class ConstraintIntersectionSolver
    {
        public static ConstraintIntersectionResult Intersect(IEnumerable<NumericInterval> intervals)
        {
            var items = (intervals ?? Enumerable.Empty<NumericInterval>()).Where(item => item != null).ToList();
            if (items.Count == 0)
            {
                return new ConstraintIntersectionResult
                {
                    IsSatisfiable = true,
                    Interval = null,
                    Diagnostic = "没有声明数值区间。"
                };
            }

            var lower = items.OrderByDescending(item => item.Lower).First();
            var upper = items.OrderBy(item => item.Upper).First();
            var includesLower = items.Where(item => item.Lower == lower.Lower).All(item => item.IncludesLower);
            var includesUpper = items.Where(item => item.Upper == upper.Upper).All(item => item.IncludesUpper);
            var valid = lower.Lower < upper.Upper || lower.Lower == upper.Upper && includesLower && includesUpper;
            if (valid)
            {
                return new ConstraintIntersectionResult
                {
                    IsSatisfiable = true,
                    Interval = new NumericInterval(lower.Lower, upper.Upper, includesLower, includesUpper,
                        string.Join(" ∩ ", items.Select(item => item.Source).Where(source => !string.IsNullOrWhiteSpace(source)))),
                    Diagnostic = "联合约束存在可行交集。"
                };
            }

            var conflicts = items.Select(item => item.Source).Where(source => !string.IsNullOrWhiteSpace(source)).Distinct().ToList();
            return new ConstraintIntersectionResult
            {
                IsSatisfiable = false,
                Conflicts = conflicts,
                Diagnostic = "联合约束交集为空。" + (conflicts.Count == 0 ? string.Empty : " 来源：" + string.Join("、", conflicts))
            };
        }

        public static NumericInterval FromRequirement(double center, double tolerance, TechnicalRequirementOperator op, string source = null)
        {
            if (double.IsNaN(center) || double.IsInfinity(center) || double.IsNaN(tolerance) || double.IsInfinity(tolerance) || tolerance < 0)
                throw new ArgumentException("约束中心和容差必须为有限值，容差不能为负数。");
            switch (op)
            {
                case TechnicalRequirementOperator.PlusMinus:
                    return new NumericInterval(center - tolerance, center + tolerance, true, true, source);
                case TechnicalRequirementOperator.LessThan:
                    return new NumericInterval(double.MinValue, center + tolerance, false, false, source);
                case TechnicalRequirementOperator.LessThanOrEqual:
                    return new NumericInterval(double.MinValue, center + tolerance, false, true, source);
                case TechnicalRequirementOperator.GreaterThan:
                    return new NumericInterval(center + tolerance, double.MaxValue, false, false, source);
                case TechnicalRequirementOperator.GreaterThanOrEqual:
                    return new NumericInterval(center + tolerance, double.MaxValue, true, false, source);
                default:
                    throw new ArgumentException("无法从空技术要求运算符建立区间。", nameof(op));
            }
        }

        public static void EnsureCandidate(double value, IEnumerable<NumericInterval> intervals)
        {
            var result = Intersect(intervals);
            if (!result.IsSatisfiable) throw new InvalidOperationException(result.Diagnostic);
            if (result.Interval != null && !result.Interval.Contains(value))
                throw new InvalidOperationException("候选值不在联合技术要求交集内。" +
                    (string.IsNullOrWhiteSpace(result.Interval.Source) ? string.Empty : " 来源：" + result.Interval.Source));
        }
    }
}
