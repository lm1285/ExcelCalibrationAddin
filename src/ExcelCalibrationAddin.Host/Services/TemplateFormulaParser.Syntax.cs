using System;
using System.Collections.Generic;
using System.Text.RegularExpressions;

namespace ExcelCalibrationAddin.Host.Services
{
    internal static partial class TemplateFormulaParser
    {
        internal static readonly HashSet<string> StructuralFunctions = new HashSet<string>(new[] {
            "ABS", "ROUND", "IF", "AND", "OR", "NOT", "SUM", "AVERAGE", "MIN", "MAX", "COUNT", "COUNTIF", "IFERROR",
            "SQRT", "POWER", "STDEV", "STDEV.S", "STDEVP", "SLOPE", "INTERCEPT", "CORREL", "CORRELATION" }, StringComparer.OrdinalIgnoreCase);

        public static bool HasSupportedSyntax(string formula, out string diagnostic)
        {
            try { new SyntaxReader(formula).Read(); diagnostic = string.Empty; return true; }
            catch (InvalidOperationException error) { diagnostic = error.Message; return false; }
        }

        // This recognizes a restricted expression grammar; it does not evaluate
        // Excel functions or imply that a feasible domain can be inverted.
        private sealed class SyntaxReader
        {
            private static readonly Regex Atom = new Regex(@"\G(?:""(?:[^""]|"")*""|(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][-+]?\d+)?|[A-Za-z_][A-Za-z0-9_.]*)");
            private readonly string _formula;
            private readonly List<string> _tokens = new List<string>();
            private int _position;
            private int _depth;
            public SyntaxReader(string formula) { _formula = (formula ?? string.Empty).Trim().TrimStart('='); }
            public void Read()
            {
                for (int index = 0; index < _formula.Length;)
                {
                    if (char.IsWhiteSpace(_formula[index])) { index++; continue; }
                    var reference = ReferenceRegex.Match(_formula, index);
                    if (reference.Success && reference.Index == index)
                    { _tokens.Add("@reference"); index += reference.Length; continue; }
                    var atom = Atom.Match(_formula, index);
                    if (atom.Success) { _tokens.Add(atom.Value); index += atom.Length; continue; }
                    if (index + 1 < _formula.Length && (_formula.Substring(index, 2) == "<=" ||
                        _formula.Substring(index, 2) == ">=" || _formula.Substring(index, 2) == "<>"))
                    { _tokens.Add(_formula.Substring(index, 2)); index += 2; continue; }
                    if ("+-*/^&%=<>() ,;".IndexOf(_formula[index]) >= 0)
                    { _tokens.Add(_formula[index++].ToString()); continue; }
                    throw new InvalidOperationException("未支持的公式语法：" + _formula[index]);
                }
                Expression(0);
                if (_position != _tokens.Count) throw new InvalidOperationException("公式包含未绑定名称、引用交集或多余表达式");
            }
            private string Current => _position < _tokens.Count ? _tokens[_position] : string.Empty;
            private void Expression(int minimum)
            {
                if (++_depth > 64) throw new InvalidOperationException("公式语法嵌套超限");
                if (Current == "+" || Current == "-") { _position++; Expression(5); }
                else if (Current == "(") { _position++; Expression(0); Expect(")"); }
                else
                {
                    var token = Current;
                    if (string.IsNullOrEmpty(token)) throw new InvalidOperationException("公式缺少操作数");
                    _position++;
                    if (Current == "(")
                    {
                        if (!StructuralFunctions.Contains(token)) throw new InvalidOperationException("未支持的函数：" + token);
                        _position++;
                        if (Current != ")")
                        {
                            Expression(0);
                            while (Current == "," || Current == ";") { _position++; Expression(0); }
                        }
                        Expect(")");
                    }
                    else if (token != "@reference" && !token.StartsWith("\"", StringComparison.Ordinal) &&
                        !Regex.IsMatch(token, @"^(?:\d|\.\d)") && !string.Equals(token, "TRUE", StringComparison.OrdinalIgnoreCase) &&
                        !string.Equals(token, "FALSE", StringComparison.OrdinalIgnoreCase))
                        throw new InvalidOperationException("未支持的名称或操作数：" + token);
                }
                while (Current == "%") _position++;
                int precedence;
                while ((precedence = Precedence(Current)) >= minimum)
                { _position++; Expression(precedence + 1); }
                _depth--;
            }
            private static int Precedence(string token)
            {
                switch (token) {
                    case "=": case "<>": case "<": case ">": case "<=": case ">=": return 0;
                    case "&": return 1;
                    case "+": case "-": return 2;
                    case "*": case "/": return 3;
                    case "^": return 4;
                    default: return -1;
                }
            }
            private void Expect(string token)
            { if (Current != token) throw new InvalidOperationException("公式缺少 " + token); _position++; }
        }
    }
}
