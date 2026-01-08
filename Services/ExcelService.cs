using System.Data;
using ClosedXML.Excel;
using AccessToExcel.Models;

namespace AccessToExcel.Services
{
    public class ExcelService
    {
        public void ExportToExcel(string outPath, System.Collections.Generic.Dictionary<string, (DataTable Table, MappingDefinition Mapping, string SheetName)> tableData)
        {
            using var wb = new XLWorkbook();

            foreach (var kv in tableData)
            {
                var dataTable = kv.Value.Table;
                var mapping = kv.Value.Mapping;
                var sheetName = kv.Value.SheetName;

                var ws = wb.Worksheets.Add(sheetName);

                // 表头
                for (int c = 0; c < mapping.Rules.Count; c++)
                    ws.Cell(1, c + 1).Value = mapping.Rules[c].TargetColumn;

                // 数据
                for (int r = 0; r < dataTable.Rows.Count; r++)
                {
                    var srcRow = dataTable.Rows[r];
                    for (int c = 0; c < mapping.Rules.Count; c++)
                    {
                        var rule = mapping.Rules[c];
                        var text = MappingEvaluator.Evaluate(rule, srcRow);
                        ws.Cell(r + 2, c + 1).Value = text;
                    }
                }

                ws.RangeUsed()?.Style.Alignment.SetHorizontal(XLAlignmentHorizontalValues.Left);
                ws.Columns().AdjustToContents();
            }

            wb.SaveAs(outPath);
        }
    }
}