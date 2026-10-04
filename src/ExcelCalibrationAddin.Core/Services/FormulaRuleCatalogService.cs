using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using ExcelCalibrationAddin.Contracts;

namespace ExcelCalibrationAddin.Core.Services
{
    public sealed class FormulaRuleCatalogService
    {
        public FormulaRuleValidationResult Validate(FormulaRuleDefinition definition)
        {
            var errors = new List<string>();
            if (definition == null)
            {
                errors.Add("公式规则不能为空。");
                return new FormulaRuleValidationResult(FormulaRuleCheckStatus.Invalid, errors);
            }

            var inputs = (definition.Inputs ?? new List<FormulaRuleInput>())
                .Where(item => item != null)
                .ToList();
            var inputRoles = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (var input in inputs)
            {
                if (string.IsNullOrWhiteSpace(input.Role))
                {
                    errors.Add("输入角色不能为空。");
                }
                else if (!inputRoles.Add(input.Role.Trim()))
                {
                    errors.Add("输入角色重复：" + input.Role.Trim());
                }
            }

            if (definition.Expression == null)
            {
                errors.Add("结构化表达式不能为空。");
            }
            else
            {
                ValidateExpression(definition.Expression, inputRoles, errors, "表达式");
            }

            foreach (var testCase in definition.TestCases ?? new List<FormulaRuleTestCase>())
            {
                if (testCase == null)
                {
                    errors.Add("测试案例不能为空。");
                    continue;
                }

                foreach (var requiredInput in inputs.Where(item => item.IsRequired))
                {
                    if (testCase.Inputs == null || !testCase.Inputs.Keys.Any(role => string.Equals(role, requiredInput.Role, StringComparison.OrdinalIgnoreCase)))
                    {
                        errors.Add($"测试案例“{testCase.Name}”缺少输入：{requiredInput.Role}。");
                    }
                }
            }

            if (errors.Count > 0)
            {
                return new FormulaRuleValidationResult(FormulaRuleCheckStatus.Invalid, errors);
            }

            if (definition.Status == FormulaRuleLifecycleStatus.Approved && (definition.TestCases == null || definition.TestCases.Count == 0))
            {
                return new FormulaRuleValidationResult(
                    FormulaRuleCheckStatus.NotReady,
                    new[] { "已批准规则必须至少包含一个测试案例。" });
            }

            if (definition.Status == FormulaRuleLifecycleStatus.Approved)
            {
                var failedCase = ExecuteCases(definition).FirstOrDefault(item => !item.Passed);
                if (failedCase != null)
                {
                    return new FormulaRuleValidationResult(
                        FormulaRuleCheckStatus.NotReady,
                        new[] { $"测试案例“{failedCase.Name}”未通过：{failedCase.Error}" });
                }
            }

            return new FormulaRuleValidationResult(FormulaRuleCheckStatus.Valid, errors);
        }

        public FormulaRuleExecutionResult ExecuteTestCases(FormulaRuleDefinition definition)
        {
            var validation = Validate(definition);
            if (validation.Status != FormulaRuleCheckStatus.Valid)
            {
                return FormulaRuleExecutionResult.NotExecuted(validation.Errors);
            }

            var outcomes = ExecuteCases(definition);
            return new FormulaRuleExecutionResult
            {
                Status = outcomes.All(item => item.Passed) ? FormulaRuleCheckStatus.Valid : FormulaRuleCheckStatus.Invalid,
                Outcomes = outcomes
            };
        }

        private List<FormulaRuleTestCaseOutcome> ExecuteCases(FormulaRuleDefinition definition)
        {
            var outcomes = new List<FormulaRuleTestCaseOutcome>();
            foreach (var testCase in definition.TestCases ?? new List<FormulaRuleTestCase>())
            {
                try
                {
                    var actual = Evaluate(definition.Expression, testCase.Inputs ?? new Dictionary<string, double>());
                    var tolerance = Math.Max(0, testCase.AbsoluteTolerance);
                    var passed = !double.IsNaN(actual) && !double.IsInfinity(actual) &&
                                 !double.IsNaN(testCase.ExpectedResult) && !double.IsInfinity(testCase.ExpectedResult) &&
                                 Math.Abs(actual - testCase.ExpectedResult) <= tolerance;
                    outcomes.Add(new FormulaRuleTestCaseOutcome
                    {
                        Name = testCase.Name ?? string.Empty,
                        Passed = passed,
                        ActualResult = actual,
                        ExpectedResult = testCase.ExpectedResult,
                        Error = passed ? string.Empty : "结果超出允许误差或不是有限数值。"
                    });
                }
                catch (Exception exception)
                {
                    outcomes.Add(new FormulaRuleTestCaseOutcome
                    {
                        Name = testCase.Name ?? string.Empty,
                        Passed = false,
                        ExpectedResult = testCase.ExpectedResult,
                        Error = exception.Message
                    });
                }
            }

            return outcomes;
        }

        public string BuildCanonicalStructure(FormulaExpressionNode expression)
        {
            if (expression == null)
            {
                return string.Empty;
            }

            switch (expression.Kind)
            {
                case FormulaExpressionNodeKind.Input:
                    return "INPUT(" + NormalizeToken(expression.InputRole) + ")";
                case FormulaExpressionNodeKind.Constant:
                    return "CONST(" + (expression.ConstantValue ?? 0).ToString("R", CultureInfo.InvariantCulture) + ")";
                case FormulaExpressionNodeKind.UnaryOperator:
                    return NormalizeToken(expression.Token) + "(" + JoinArguments(expression.Arguments) + ")";
                case FormulaExpressionNodeKind.BinaryOperator:
                    return NormalizeToken(expression.Token) + "(" + JoinArguments(expression.Arguments) + ")";
                case FormulaExpressionNodeKind.Function:
                    return "FUNCTION(" + NormalizeToken(expression.Token) + ":" + JoinArguments(expression.Arguments) + ")";
                default:
                    return string.Empty;
            }
        }

        private double Evaluate(FormulaExpressionNode expression, IReadOnlyDictionary<string, double> inputs)
        {
            if (expression == null)
            {
                throw new InvalidOperationException("表达式节点不能为空。");
            }

            switch (expression.Kind)
            {
                case FormulaExpressionNodeKind.Input:
                    double inputValue;
                    if (string.IsNullOrWhiteSpace(expression.InputRole) || !TryGetInput(inputs, expression.InputRole, out inputValue))
                    {
                        throw new InvalidOperationException("缺少输入：" + expression.InputRole);
                    }
                    return inputValue;
                case FormulaExpressionNodeKind.Constant:
                    if (!expression.ConstantValue.HasValue) throw new InvalidOperationException("常量节点缺少数值。");
                    return expression.ConstantValue.Value;
                case FormulaExpressionNodeKind.UnaryOperator:
                    return EvaluateUnary(expression.Token, expression.Arguments, inputs);
                case FormulaExpressionNodeKind.BinaryOperator:
                    return EvaluateBinary(expression.Token, expression.Arguments, inputs);
                case FormulaExpressionNodeKind.Function:
                    return EvaluateFunction(expression.Token, expression.Arguments, inputs);
                default:
                    throw new InvalidOperationException("不支持的表达式节点类型。");
            }
        }

        private double EvaluateUnary(string token, IReadOnlyList<FormulaExpressionNode> arguments, IReadOnlyDictionary<string, double> inputs)
        {
            EnsureArgumentCount(token, arguments, 1);
            var value = Evaluate(arguments[0], inputs);
            switch (NormalizeToken(token))
            {
                case "NEGATE": return -value;
                case "ABS": return Math.Abs(value);
                default: throw new InvalidOperationException("不支持的一元运算：" + token);
            }
        }

        private double EvaluateBinary(string token, IReadOnlyList<FormulaExpressionNode> arguments, IReadOnlyDictionary<string, double> inputs)
        {
            EnsureArgumentCount(token, arguments, 2);
            var left = Evaluate(arguments[0], inputs);
            var right = Evaluate(arguments[1], inputs);
            switch (NormalizeToken(token))
            {
                case "ADD": return left + right;
                case "SUBTRACT": return left - right;
                case "MULTIPLY": return left * right;
                case "DIVIDE":
                    if (right == 0) throw new InvalidOperationException("除数不能为零。");
                    return left / right;
                default: throw new InvalidOperationException("不支持的二元运算：" + token);
            }
        }

        private double EvaluateFunction(string token, IReadOnlyList<FormulaExpressionNode> arguments, IReadOnlyDictionary<string, double> inputs)
        {
            var values = (arguments ?? new List<FormulaExpressionNode>()).Select(item => Evaluate(item, inputs)).ToList();
            if (values.Count == 0) throw new InvalidOperationException("函数缺少参数：" + token);
            switch (NormalizeToken(token))
            {
                case "ABS": return Math.Abs(values[0]);
                case "AVERAGE": return values.Average();
                case "MAX": return values.Max();
                case "MIN": return values.Min();
                default: throw new InvalidOperationException("不支持的函数：" + token);
            }
        }

        private void ValidateExpression(FormulaExpressionNode expression, ISet<string> inputRoles, ICollection<string> errors, string path)
        {
            if (expression == null)
            {
                errors.Add(path + "不能为空。");
                return;
            }

            if (expression.Kind == FormulaExpressionNodeKind.Input)
            {
                if (string.IsNullOrWhiteSpace(expression.InputRole) || !inputRoles.Contains(expression.InputRole))
                {
                    errors.Add(path + "引用了未声明输入：" + expression.InputRole);
                }
                return;
            }

            if (expression.Kind == FormulaExpressionNodeKind.Constant)
            {
                if (!expression.ConstantValue.HasValue) errors.Add(path + "常量缺少数值。");
                return;
            }

            var arguments = expression.Arguments ?? new List<FormulaExpressionNode>();
            var token = NormalizeToken(expression.Token);
            int? expectedArguments = null;
            if (expression.Kind == FormulaExpressionNodeKind.UnaryOperator)
            {
                if (token == "NEGATE" || token == "ABS") expectedArguments = 1;
                else errors.Add(path + "包含不支持的一元运算：" + expression.Token);
            }
            else if (expression.Kind == FormulaExpressionNodeKind.BinaryOperator)
            {
                if (token == "ADD" || token == "SUBTRACT" || token == "MULTIPLY" || token == "DIVIDE") expectedArguments = 2;
                else errors.Add(path + "包含不支持的二元运算：" + expression.Token);
            }
            else if (expression.Kind == FormulaExpressionNodeKind.Function)
            {
                if (token == "ABS") expectedArguments = 1;
                else if (token == "AVERAGE" || token == "MAX" || token == "MIN")
                {
                    if (arguments.Count == 0) errors.Add(path + "函数至少需要一个参数。");
                }
                else errors.Add(path + "包含不支持的函数：" + expression.Token);
            }
            else
            {
                errors.Add(path + "包含不支持的表达式节点类型。");
            }

            if (expectedArguments.HasValue && arguments.Count != expectedArguments.Value)
            {
                errors.Add($"{path}参数数量错误，应为 {expectedArguments.Value} 个。");
            }

            for (var index = 0; index < arguments.Count; index++)
            {
                ValidateExpression(arguments[index], inputRoles, errors, path + "." + index);
            }
        }

        private static string JoinArguments(IReadOnlyList<FormulaExpressionNode> arguments)
        {
            var service = new FormulaRuleCatalogService();
            return string.Join(",", (arguments ?? new List<FormulaExpressionNode>()).Select(service.BuildCanonicalStructure));
        }

        private static string NormalizeToken(string token)
        {
            return (token ?? string.Empty).Trim().Replace("_", string.Empty).Replace(" ", string.Empty).ToUpperInvariant();
        }

        private static void EnsureArgumentCount(string token, IReadOnlyList<FormulaExpressionNode> arguments, int count)
        {
            if (arguments == null || arguments.Count != count) throw new InvalidOperationException($"运算 {token} 需要 {count} 个参数。");
        }

        private static bool TryGetInput(IReadOnlyDictionary<string, double> inputs, string role, out double value)
        {
            if (inputs.TryGetValue(role, out value)) return true;
            foreach (var item in inputs)
            {
                if (string.Equals(item.Key, role, StringComparison.OrdinalIgnoreCase))
                {
                    value = item.Value;
                    return true;
                }
            }

            value = 0;
            return false;
        }
    }

    public sealed class FormulaRuleValidationResult
    {
        public FormulaRuleValidationResult(FormulaRuleCheckStatus status, IEnumerable<string> errors)
        {
            Status = status;
            Errors = (errors ?? Enumerable.Empty<string>()).ToList();
        }

        public FormulaRuleCheckStatus Status { get; }
        public IReadOnlyList<string> Errors { get; }
    }

    public sealed class FormulaRuleExecutionResult
    {
        public FormulaRuleCheckStatus Status { get; set; }
        public List<FormulaRuleTestCaseOutcome> Outcomes { get; set; } = new List<FormulaRuleTestCaseOutcome>();
        public IReadOnlyList<string> Errors { get; set; } = new List<string>();

        public static FormulaRuleExecutionResult NotExecuted(IReadOnlyList<string> errors)
        {
            return new FormulaRuleExecutionResult { Status = FormulaRuleCheckStatus.NotReady, Errors = errors ?? new List<string>() };
        }
    }

    public sealed class FormulaRuleTestCaseOutcome
    {
        public string Name { get; set; } = string.Empty;
        public bool Passed { get; set; }
        public double ExpectedResult { get; set; }
        public double ActualResult { get; set; }
        public string Error { get; set; } = string.Empty;
    }
}
