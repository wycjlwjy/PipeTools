namespace AccessToExcel.Models
{
    public enum RuleType
    {
        SourceField,   // 从单个源字段映射
        Constant,      // 使用常量
        Template,      // 使用模板字符串（{字段名} 占位符）
        Expression     // 使用表达式（支持 + - * / ()，引用 {字段名})
    }
}