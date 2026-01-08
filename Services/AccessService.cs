using System;
using System.Collections.Generic;
using System.Data;
using System.Data.OleDb;
using AccessToExcel.Models;

namespace AccessToExcel.Services
{
    public class AccessService
    {
        // 使用 ACE OLEDB Provider
        private string BuildConnectionString(string mdbPath)
        {
            return $"Provider=Microsoft.ACE.OLEDB.12.0;Data Source={mdbPath};Persist Security Info=False;";
        }

        public List<string> GetTableNames(string mdbPath)
        {
            var result = new List<string>();
            string connStr = BuildConnectionString(mdbPath);
            using var conn = new OleDbConnection(connStr);
            conn.Open();

            DataTable tables = conn.GetSchema("Tables");
            foreach (DataRow row in tables.Rows)
            {
                string tableType = row["TABLE_TYPE"]?.ToString() ?? "";
                if (tableType.Equals("TABLE", StringComparison.OrdinalIgnoreCase))
                {
                    string name = row["TABLE_NAME"]?.ToString() ?? "";
                    // 排除系统表
                    if (!name.StartsWith("MSys", StringComparison.OrdinalIgnoreCase))
                        result.Add(name);
                }
            }
            return result;
        }

        public List<ColumnSchema> GetTableSchema(string mdbPath, string tableName)
        {
            var list = new List<ColumnSchema>();
            string connStr = BuildConnectionString(mdbPath);
            using var conn = new OleDbConnection(connStr);
            conn.Open();

            using var cmd = conn.CreateCommand();
            cmd.CommandText = $"SELECT * FROM [{tableName}] WHERE 1=0";

            // 获取 schema（SchemaOnly 足够），部分驱动在不同的标志下会返回不同列，
            // 加上 KeyInfo 有时能返回更多信息，但不是必须
            using var reader = cmd.ExecuteReader(CommandBehavior.SchemaOnly | CommandBehavior.KeyInfo);
            var schema = reader.GetSchemaTable();
            if (schema == null) return list;

            int idx = 0;
            foreach (DataRow row in schema.Rows)
            {
                idx++;

                string colName = row.Table.Columns.Contains("ColumnName") ? row["ColumnName"]?.ToString() ?? "" : "";
                string dataType = "";

                // 优先使用 DataTypeName（如果存在）
                if (schema.Columns.Contains("DataTypeName") && row["DataTypeName"] != null)
                {
                    dataType = row["DataTypeName"]?.ToString() ?? "";
                }
                // 回退使用 DataType（通常是 System.Type）
                else if (schema.Columns.Contains("DataType") && row["DataType"] != null)
                {
                    var dtObj = row["DataType"];
                    if (dtObj is Type t)
                        dataType = t.Name;
                    else
                        dataType = dtObj?.ToString() ?? "";
                }
                // 再回退尝试 ProviderType / DataTypeColumn
                else if (schema.Columns.Contains("ProviderType") && row["ProviderType"] != null)
                {
                    dataType = row["ProviderType"]?.ToString() ?? "";
                }
                else
                {
                    dataType = "";
                }

                list.Add(new ColumnSchema
                {
                    Index = idx,
                    Name = colName,
                    DataType = dataType
                });
            }

            return list;
        }

        public DataTable ReadTable(string mdbPath, string tableName)
        {
            var dt = new DataTable();
            string connStr = BuildConnectionString(mdbPath);
            using var conn = new OleDbConnection(connStr);
            conn.Open();
            using var adapter = new OleDbDataAdapter($"SELECT * FROM [{tableName}]", conn);
            adapter.Fill(dt);
            return dt;
        }
    }
}