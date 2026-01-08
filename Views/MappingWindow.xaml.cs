using AccessToExcel.Models;
using AccessToExcel.ViewModels;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.RegularExpressions;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;

namespace AccessToExcel.Views
{
    public partial class MappingWindow : Window
    {
        public MappingWindow()
        {
            InitializeComponent();
        }

        // 双击左侧字段：插入到当前选中规则的编辑器或设置源字段
        private void FieldsList_MouseDoubleClick(object sender, MouseButtonEventArgs e)
        {
            if (FieldsList.SelectedItem is not ColumnSchema field) return;
            if (RulesDataGrid.SelectedItem is not MappingRule rule)
            {
                MessageBox.Show("请先在右侧选择一条要编辑的映射规则。", "提示", MessageBoxButton.OK, MessageBoxImage.Information);
                return;
            }

            string token = $"{{{field.Name}}}";

            var row = (DataGridRow)RulesDataGrid.ItemContainerGenerator.ContainerFromItem(rule);
            if (row == null)
            {
                RulesDataGrid.ScrollIntoView(rule);
                row = (DataGridRow)RulesDataGrid.ItemContainerGenerator.ContainerFromItem(rule);
                if (row == null) return;
            }

            switch (rule.RuleType)
            {
                case RuleType.SourceField:
                    var sourceCombo = FindChildByTag<ComboBox>(row, "SourceFieldCombo");
                    if (sourceCombo != null) sourceCombo.SelectedValue = field.Name;
                    else rule.SourceColumn = field.Name;
                    break;

                case RuleType.Template:
                    var tplTb = FindChildByTag<TextBox>(row, "TemplateEditor");
                    if (tplTb != null) InsertAtCaret(tplTb, token);
                    else rule.Template = (rule.Template ?? string.Empty) + token;
                    // 轻量校验：模板中是否包含不存在的字段
                    WarnIfTemplateInvalid(rule.Template);
                    break;

                case RuleType.Expression:
                    if (!IsNumericType(field.DataType))
                    {
                        MessageBox.Show($"字段“{field.Name}”的数据类型为 {field.DataType}，不适合参与表达式的数值计算。", "类型不匹配", MessageBoxButton.OK, MessageBoxImage.Warning);
                    }
                    var exprTb = FindChildByTag<TextBox>(row, "ExpressionEditor");
                    if (exprTb != null) InsertAtCaret(exprTb, token);
                    else rule.Expression = (rule.Expression ?? string.Empty) + token;
                    break;

                case RuleType.Constant:
                    var constTb = FindChildByTag<TextBox>(row, "ConstantEditor");
                    if (constTb != null) InsertAtCaret(constTb, token);
                    else rule.ConstantValue = (rule.ConstantValue ?? string.Empty) + token;
                    break;
            }
        }

        private void TemplateEditor_LostFocus(object sender, RoutedEventArgs e)
        {
            if (sender is not TextBox tb) return;
            if (tb.DataContext is not MappingRule rule) return;
            if (DataContext is not MappingViewModel vm) return;

            var errors = ValidateTemplate(rule.Template ?? string.Empty, vm.SourceColumns);
            if (!string.IsNullOrEmpty(errors))
            {
                MessageBox.Show(errors!, "模板校验", MessageBoxButton.OK, MessageBoxImage.Warning);
            }
        }

        private void ExpressionEditor_LostFocus(object sender, RoutedEventArgs e)
        {
            if (sender is not TextBox tb) return;
            if (tb.DataContext is not MappingRule rule) return;
            if (DataContext is not MappingViewModel vm) return;

            var errors = ValidateExpression(rule.Expression ?? string.Empty, vm.SourceColumns);
            if (!string.IsNullOrEmpty(errors))
            {
                MessageBox.Show(errors!, "表达式校验", MessageBoxButton.OK, MessageBoxImage.Warning);
            }
        }

        private static void InsertAtCaret(TextBox tb, string text)
        {
            int caret = tb.CaretIndex;
            tb.Text = tb.Text.Insert(caret, text);
            tb.CaretIndex = caret + text.Length;
            tb.Focus();
        }

        private static T? FindChildByTag<T>(DependencyObject parent, string tag) where T : FrameworkElement
        {
            if (parent == null) return null;
            int count = VisualTreeHelper.GetChildrenCount(parent);
            for (int i = 0; i < count; i++)
            {
                var child = VisualTreeHelper.GetChild(parent, i);
                if (child is T fe && fe.Tag is string s && s == tag)
                    return fe;

                var result = FindChildByTag<T>(child, tag);
                if (result != null) return result;
            }
            return null;
        }

        // 轻量提示：模板中是否存在未识别的字段名
        private void WarnIfTemplateInvalid(string? template)
        {
            if (DataContext is not MappingViewModel vm) return;
            var msg = ValidateTemplate(template ?? string.Empty, vm.SourceColumns);
            if (!string.IsNullOrEmpty(msg))
                MessageBox.Show(msg!, "模板校验", MessageBoxButton.OK, MessageBoxImage.Warning);
        }

        // 校验：模板只检测字段是否存在
        private static string? ValidateTemplate(string template, IEnumerable<ColumnSchema> columns)
        {
            if (string.IsNullOrWhiteSpace(template)) return null;

            var nameSet = new HashSet<string>(columns.Select(c => c.Name.Trim()), StringComparer.OrdinalIgnoreCase);
            var refs = ExtractPlaceholders(template);

            var missing = refs.Where(r => !nameSet.Contains(r)).ToList();
            if (missing.Count > 0)
                return $"模板中存在未找到的字段：{string.Join(", ", missing)}。请检查字段名是否正确。";
            return null;
        }

        // 校验：表达式要求字段存在且为数值型
        private static string? ValidateExpression(string expr, IEnumerable<ColumnSchema> columns)
        {
            if (string.IsNullOrWhiteSpace(expr)) return null;

            var map = columns.ToDictionary(c => c.Name.Trim(), c => c.DataType ?? "String", StringComparer.OrdinalIgnoreCase);
            var refs = ExtractPlaceholders(expr);

            var missing = refs.Where(r => !map.ContainsKey(r)).ToList();
            var nonNumeric = refs.Where(r => map.ContainsKey(r) && !IsNumericType(map[r])).ToList();

            var problems = new List<string>();
            if (missing.Count > 0) problems.Add("未找到的字段：" + string.Join(", ", missing));
            if (nonNumeric.Count > 0) problems.Add("非数值字段（不适合参与计算）：" + string.Join(", ", nonNumeric));

            if (problems.Count > 0)
                return "表达式中存在问题：\n- " + string.Join("\n- ", problems);
            return null;
        }

        private static List<string> ExtractPlaceholders(string text)
        {
            var list = new List<string>();
            foreach (Match m in Regex.Matches(text ?? string.Empty, @"\{(?<name>[^}]+)\}"))
            {
                var name = m.Groups["name"].Value.Trim();
                if (!string.IsNullOrEmpty(name)) list.Add(name);
            }
            return list;
        }

        private static bool IsNumericType(string? typeName)
        {
            if (string.IsNullOrWhiteSpace(typeName)) return false;
            typeName = typeName.Trim();
            var numeric = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
            {
                "Double","Single","Float","Decimal",
                "Int16","Int32","Int64","UInt16","UInt32","UInt64",
                "Byte","SByte","Number","Integer","Long","Short"
            };
            return numeric.Contains(typeName);
        }
    }
}