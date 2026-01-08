using AccessToExcel.Models;
using System;
using System.Collections.Generic;
using System.Data;
using System.Globalization;
using System.Text.RegularExpressions;

namespace AccessToExcel.Services
{
    public static class MappingEvaluator
    {
        public static string Evaluate(MappingRule rule, DataRow row)
        {
            try
            {
                switch (rule.RuleType)
                {
                    case RuleType.Constant:
                        return rule.ConstantValue ?? rule.DefaultValue ?? "";

                    case RuleType.Template:
                        return EvaluateTemplate(rule.Template, row, rule.DefaultValue);

                    case RuleType.Expression:
                        return EvaluateExpression(rule.Expression, row, rule.DefaultValue);

                    case RuleType.SourceField:
                    default:
                        if (!string.IsNullOrWhiteSpace(rule.SourceColumn) && row.Table.Columns.Contains(rule.SourceColumn))
                        {
                            var v = row[rule.SourceColumn];
                            return v == null || v is DBNull ? (rule.DefaultValue ?? "") : (v.ToString() ?? rule.DefaultValue ?? "");
                        }
                        return rule.DefaultValue ?? "";
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"MappingEvaluator.Evaluate error: {ex.Message}");
                return rule.DefaultValue ?? "";
            }
        }

        // 强化后的模板替换：
        // - 大小写不敏感、去除占位符内前后空格
        // - 字段缺失时保留原占位符以便定位，而不是整体返回空
        // - 所有引用为空且模板本身为空时才回退 DefaultValue
        private static string EvaluateTemplate(string? template, DataRow row, string? defaultValue)
        {
            if (string.IsNullOrWhiteSpace(template))
                return defaultValue ?? "";

            // 为提升性能与匹配鲁棒性，先构建列名 -> 值 的字典（大小写不敏感）
            var valueMap = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            foreach (DataColumn col in row.Table.Columns)
            {
                var val = row[col.ColumnName];
                valueMap[col.ColumnName] = (val == null || val is DBNull) ? "" : (val.ToString() ?? "");
            }

            bool allReplacementsEmpty = true;

            string result = Regex.Replace(template, @"\{(?<name>[^}]+)\}", m =>
            {
                var raw = m.Groups["name"].Value;
                var name = raw.Trim(); // 允许写 {  管径  } 之类的
                if (valueMap.TryGetValue(name, out var s))
                {
                    if (!string.IsNullOrEmpty(s)) allReplacementsEmpty = false;
                    return s;
                }
                else
                {
                    // 字段不存在：保留原占位符，方便用户从结果中看出问题
                    // 若你希望直接替换为空，把 return "" 即可
                    return m.Value;
                }
            });

            // 如果模板替换后仍是空白（且所有替换为空），回退到默认值
            if (string.IsNullOrWhiteSpace(result) && allReplacementsEmpty)
                return defaultValue ?? "";

            return result;
        }

        // 表达式计算保持之前的实现（自定义解析），这里略去不变部分
        private static string EvaluateExpression(string? expression, DataRow sourceRow, string? defaultValue)
        {
            if (string.IsNullOrWhiteSpace(expression)) return defaultValue ?? "";

            try
            {
                var fieldRefs = new Dictionary<string, double>(StringComparer.OrdinalIgnoreCase);
                foreach (Match match in Regex.Matches(expression, @"\{(?<name>[^}]+)\}"))
                {
                    var fieldName = match.Groups["name"].Value.Trim();
                    if (!fieldRefs.ContainsKey(fieldName))
                    {
                        double fieldValue = 0.0;
                        if (sourceRow.Table.Columns.Contains(fieldName))
                        {
                            var rawValue = sourceRow[fieldName];
                            fieldValue = ConvertToDouble(rawValue);
                        }
                        fieldRefs[fieldName] = fieldValue;
                    }
                }

                string processed = expression;
                foreach (var kv in fieldRefs)
                {
                    processed = processed.Replace("{" + kv.Key + "}", kv.Value.ToString(CultureInfo.InvariantCulture));
                }

                double result = EvaluateMathExpression(processed);
                return FormatResult(result);
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"Expression evaluate error: {ex.Message}");
                return defaultValue ?? "";
            }
        }

        private static double ConvertToDouble(object? value)
        {
            if (value == null || value is DBNull) return 0.0;
            if (value is double d) return d;
            if (value is float f) return f;
            if (value is int i) return i;
            if (value is long l) return l;
            if (value is decimal dc) return (double)dc;

            var s = value.ToString()?.Trim();
            if (string.IsNullOrEmpty(s)) return 0.0;
            s = s.Replace(",", "");
            if (double.TryParse(s, NumberStyles.Float, CultureInfo.InvariantCulture, out var r)) return r;
            return 0.0;
        }

        // 简单的 + - * / () 解析器
        private static double EvaluateMathExpression(string expr)
        {
            expr = expr.Replace(" ", "");
            var p = new MathExpressionParser(expr);
            return p.Parse();
        }

        private static string FormatResult(double v)
        {
            if (Math.Abs(v - Math.Round(v)) < 1e-10)
                return Math.Round(v).ToString(CultureInfo.InvariantCulture);
            return Math.Round(v, 6).ToString(CultureInfo.InvariantCulture);
        }
    }

    internal class MathExpressionParser
    {
        private readonly string _s;
        private int _i;
        public MathExpressionParser(string s) { _s = s ?? throw new ArgumentNullException(nameof(s)); _i = 0; }
        public double Parse()
        {
            var r = ParseExpr();
            if (_i < _s.Length) throw new InvalidOperationException($"Unexpected char at {_i}: '{_s[_i]}'");
            return r;
        }
        private double ParseExpr()
        {
            double r = ParseTerm();
            while (_i < _s.Length)
            {
                char op = _s[_i];
                if (op == '+' || op == '-')
                {
                    _i++;
                    double right = ParseTerm();
                    r = op == '+' ? r + right : r - right;
                }
                else break;
            }
            return r;
        }
        private double ParseTerm()
        {
            double r = ParseFactor();
            while (_i < _s.Length)
            {
                char op = _s[_i];
                if (op == '*' || op == '/')
                {
                    _i++;
                    double right = ParseFactor();
                    if (op == '*') r *= right;
                    else
                    {
                        if (Math.Abs(right) < 1e-12) throw new DivideByZeroException();
                        r /= right;
                    }
                }
                else break;
            }
            return r;
        }
        private double ParseFactor()
        {
            if (_i >= _s.Length) throw new InvalidOperationException("Unexpected end");
            if (_s[_i] == '-') { _i++; return -ParseFactor(); }
            if (_s[_i] == '+') { _i++; return ParseFactor(); }
            if (_s[_i] == '(')
            {
                _i++;
                double r = ParseExpr();
                if (_i >= _s.Length || _s[_i] != ')') throw new InvalidOperationException("Missing ')'");
                _i++;
                return r;
            }
            return ParseNumber();
        }
        private double ParseNumber()
        {
            int start = _i;
            while (_i < _s.Length && (char.IsDigit(_s[_i]) || _s[_i] == '.')) _i++;
            if (_i == start) throw new InvalidOperationException($"Expected number at {_i}");
            var num = _s.Substring(start, _i - start);
            if (!double.TryParse(num, NumberStyles.Float, CultureInfo.InvariantCulture, out var r))
                throw new InvalidOperationException($"Invalid number '{num}'");
            return r;
        }
    }
}