using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace AccessToExcel.Models
{
    public class MappingDefinition
    {
        // 表名，例如 TR_POINT 或 TR_LINE
        public string TableName { get; set; } = "";

        // 规则顺序决定列顺序
        public List<MappingRule> Rules { get; set; } = new();
    }
}
