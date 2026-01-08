namespace AccessToExcel.Models
{
    public class MappingRule
    {
        // 目标 Excel 列名
        public string TargetColumn { get; set; } = "";

        // 规则类型
        public RuleType RuleType { get; set; } = RuleType.SourceField;

        // 源字段（RuleType=SourceField 时使用）
        public string? SourceColumn { get; set; }

        // 常量值（RuleType=Constant 时使用；也可作为优先值）
        public string? ConstantValue { get; set; }

        // 模板字符串（RuleType=Template 时使用），例如 "{起点点号}-{终点点号}"
        public string? Template { get; set; }

        // 表达式（RuleType=Expression 时使用），例如 "{管径} * 3.1416"
        public string? Expression { get; set; }

        // 默认值（当源字段为空、模板替换结果为空或表达式计算失败时的回退）
        public string? DefaultValue { get; set; }

        public string? Comment { get; set; }
    }
}