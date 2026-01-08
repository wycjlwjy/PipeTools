using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace AccessToExcel.Models
{
    public class ColumnSchema
    {
        public int Index { get; set; }
        public string Name { get; set; } = "";
        public string DataType { get; set; } = "";
    }
}
