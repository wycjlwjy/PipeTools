using AccessToExcel.Models;
using AccessToExcel.Services;
using AccessToExcel.Views;
using Microsoft.Win32;
using System;
using System.Collections.ObjectModel;
using System.Data;
using System.IO;
using System.Linq;
using System.Windows;
using System.Windows.Input;

namespace AccessToExcel.ViewModels
{
    public class MainViewModel : ObservableObject
    {
        private readonly AccessService _accessService = new();
        private readonly ExcelService _excelService = new();
        private readonly MappingService _mappingService = new();

        public MainViewModel()
        {
            BrowseMdbCommand = new RelayCommand(BrowseMdb);
            LoadTablesCommand = new RelayCommand(LoadTables);
            EditMappingCommand = new RelayCommand(EditMapping, () => !string.IsNullOrEmpty(SelectedTable));
            ExportCommand = new RelayCommand(Export, CanExport);
            LoadMappingCommand = new RelayCommand(LoadMapping);
            SaveMappingCommand = new RelayCommand(SaveMapping);

            AvailableTables = new ObservableCollection<string>();
            CurrentTableColumns = new ObservableCollection<ColumnSchema>();
            PreviewTable = new DataTable();
        }

        private string _mdbPath = "";
        public string MdbPath
        {
            get => _mdbPath;
            set { SetProperty(ref _mdbPath, value); ((RelayCommand)ExportCommand).RaiseCanExecuteChanged(); }
        }

        public ObservableCollection<string> AvailableTables { get; }

        private string? _selectedTable;
        public string? SelectedTable
        {
            get => _selectedTable;
            set { SetProperty(ref _selectedTable, value); ((RelayCommand)EditMappingCommand).RaiseCanExecuteChanged(); LoadCurrentTableSchema(); }
        }

        public ObservableCollection<ColumnSchema> CurrentTableColumns { get; }

        private DataTable _previewTable;
        public DataTable PreviewTable { get => _previewTable; private set => SetProperty(ref _previewTable, value); }

        private string _log = "";
        public string Log { get => _log; set => SetProperty(ref _log, value); }

        private readonly System.Collections.Generic.Dictionary<string, MappingDefinition> _mappings = new();

        public ICommand BrowseMdbCommand { get; }
        public ICommand LoadTablesCommand { get; }
        public ICommand EditMappingCommand { get; }
        public ICommand ExportCommand { get; }
        public ICommand LoadMappingCommand { get; }
        public ICommand SaveMappingCommand { get; }

        private void BrowseMdb()
        {
            var dlg = new OpenFileDialog { Filter = "Access 数据库 (*.mdb;*.accdb)|*.mdb;*.accdb|All files|*.*" };
            if (dlg.ShowDialog() == true) MdbPath = dlg.FileName;
        }

        private void LoadTables()
        {
            try
            {
                if (string.IsNullOrEmpty(MdbPath) || !File.Exists(MdbPath))
                { MessageBox.Show("请选择有效的 MDB/ACCDB 文件。"); return; }

                var tables = _accessService.GetTableNames(MdbPath);
                AvailableTables.Clear();
                foreach (var t in tables) AvailableTables.Add(t);
                Log += $"已加载 {tables.Count} 张表。{Environment.NewLine}";

                if (tables.Contains("TR_POINT")) SelectedTable = "TR_POINT";
                else if (tables.Count > 0) SelectedTable = tables[0];
            }
            catch (Exception ex)
            {
                MessageBox.Show("载入表失败：" + ex.Message);
                Log += $"载入表失败：{ex}{Environment.NewLine}";
            }
        }

        private void LoadCurrentTableSchema()
        {
            CurrentTableColumns.Clear();
            PreviewTable = new DataTable();
            if (string.IsNullOrEmpty(SelectedTable) || !File.Exists(MdbPath)) return;
            try
            {
                var cols = _accessService.GetTableSchema(MdbPath, SelectedTable);
                foreach (var c in cols) CurrentTableColumns.Add(c);

                if (_mappings.TryGetValue(SelectedTable, out var mapping))
                {
                    var dt = _accessService.ReadTable(MdbPath, SelectedTable);
                    GeneratePreview(mapping, dt);
                }
            }
            catch (Exception ex)
            {
                Log += $"读取当前表结构失败：{ex}{Environment.NewLine}";
            }
        }

        private void EditMapping()
        {
            if (string.IsNullOrEmpty(SelectedTable)) return;
            var mapping = _mappings.ContainsKey(SelectedTable) ? _mappings[SelectedTable] : new MappingDefinition { TableName = SelectedTable ?? "" };
            var vm = new MappingViewModel(mapping, _accessService.GetTableSchema(MdbPath, SelectedTable));
            var wnd = new Views.MappingWindow { DataContext = vm, Owner = Application.Current.MainWindow };
            vm.RequestClose += (s, ok) =>
            {
                if (ok)
                {
                    _mappings[SelectedTable!] = vm.Mapping;
                    Log += $"已保存映射：{SelectedTable} => {vm.Mapping.Rules.Count} 列{Environment.NewLine}";
                    var dt = _accessService.ReadTable(MdbPath, SelectedTable);
                    GeneratePreview(vm.Mapping, dt);
                    ((RelayCommand)ExportCommand).RaiseCanExecuteChanged();
                }
                wnd.Close();
            };
            wnd.ShowDialog();
        }

        private void GeneratePreview(MappingDefinition mapping, DataTable sourceTable)
        {
            try
            {
                var preview = new DataTable();
                foreach (var rule in mapping.Rules)
                    preview.Columns.Add(rule.TargetColumn, typeof(string));

                int rows = Math.Min(sourceTable.Rows.Count, 100);
                for (int r = 0; r < rows; r++)
                {
                    var srcRow = sourceTable.Rows[r];
                    var newRow = preview.NewRow();
                    for (int c = 0; c < mapping.Rules.Count; c++)
                    {
                        var rule = mapping.Rules[c];
                        newRow[c] = MappingEvaluator.Evaluate(rule, srcRow);
                    }
                    preview.Rows.Add(newRow);
                }
                PreviewTable = preview;
            }
            catch (Exception ex)
            {
                Log += $"生成预览失败：{ex}{Environment.NewLine}";
            }
        }

        private bool CanExport() => !string.IsNullOrEmpty(MdbPath) && File.Exists(MdbPath);

        private void Export()
        {
            try
            {
                if (string.IsNullOrEmpty(MdbPath) || !File.Exists(MdbPath))
                { MessageBox.Show("请选择有效的 MDB/ACCDB 文件。"); return; }

                bool needPoint = !_mappings.ContainsKey("TR_POINT") || _mappings["TR_POINT"].Rules.Count == 0;
                bool needLine = !_mappings.ContainsKey("TR_LINE") || _mappings["TR_LINE"].Rules.Count == 0;

                if (needPoint || needLine)
                {
                    var res = MessageBox.Show("TR_POINT/TR_LINE 未配置映射。是否自动按同名字段生成默认映射并继续导出？", "提示", MessageBoxButton.YesNo, MessageBoxImage.Question);
                    if (res != MessageBoxResult.Yes) return;

                    if (needPoint)
                    {
                        var cols = _accessService.GetTableSchema(MdbPath, "TR_POINT");
                        _mappings["TR_POINT"] = CreateDefaultMapping("TR_POINT", cols);
                        Log += "已为 TR_POINT 自动生成默认映射。" + Environment.NewLine;
                    }
                    if (needLine)
                    {
                        var cols = _accessService.GetTableSchema(MdbPath, "TR_LINE");
                        _mappings["TR_LINE"] = CreateDefaultMapping("TR_LINE", cols);
                        Log += "已为 TR_LINE 自动生成默认映射。" + Environment.NewLine;
                    }
                    ((RelayCommand)ExportCommand).RaiseCanExecuteChanged();
                }

                if (!_mappings.ContainsKey("TR_POINT") || !_mappings.ContainsKey("TR_LINE"))
                { MessageBox.Show("导出需要 TR_POINT 与 TR_LINE 的映射。"); return; }

                var saveDlg = new SaveFileDialog { Filter = "Excel 工作簿 (*.xlsx)|*.xlsx", FileName = "output.xlsx" };
                if (saveDlg.ShowDialog() != true) return;
                var outPath = saveDlg.FileName;

                var dict = new System.Collections.Generic.Dictionary<string, (DataTable, MappingDefinition, string)>();
                var dtPoint = _accessService.ReadTable(MdbPath, "TR_POINT");
                var dtLine = _accessService.ReadTable(MdbPath, "TR_LINE");

                dict["TR_POINT"] = (dtPoint, _mappings["TR_POINT"], "点表");
                dict["TR_LINE"] = (dtLine, _mappings["TR_LINE"], "线表");

                _excelService.ExportToExcel(outPath, dict);
                MessageBox.Show("导出成功: " + outPath, "完成", MessageBoxButton.OK, MessageBoxImage.Information);
                Log += $"导出成功：{outPath}{Environment.NewLine}";
            }
            catch (Exception ex)
            {
                MessageBox.Show("导出失败：" + ex.Message, "错误", MessageBoxButton.OK, MessageBoxImage.Error);
                Log += $"导出失败：{ex}{Environment.NewLine}";
            }
        }

        private MappingDefinition CreateDefaultMapping(string tableName, System.Collections.Generic.List<ColumnSchema> cols)
        {
            var m = new MappingDefinition { TableName = tableName };
            foreach (var c in cols)
                m.Rules.Add(new MappingRule { TargetColumn = c.Name, RuleType = RuleType.SourceField, SourceColumn = c.Name });
            return m;
        }

        private void LoadMapping()
        {
            var dlg = new OpenFileDialog { Filter = "映射定义 (*.json)|*.json|All files|*.*" };
            if (dlg.ShowDialog() != true) return;
            try
            {
                var mapping = _mappingService.LoadMapping(dlg.FileName);
                _mappings[mapping.TableName] = mapping;
                Log += $"已加载映射文件：{dlg.FileName} (表 {mapping.TableName}){Environment.NewLine}";
                ((RelayCommand)ExportCommand).RaiseCanExecuteChanged();

                if (mapping.TableName == SelectedTable)
                {
                    var dt = _accessService.ReadTable(MdbPath, SelectedTable);
                    GeneratePreview(mapping, dt);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("加载映射失败：" + ex.Message);
            }
        }

        private void SaveMapping()
        {
            if (string.IsNullOrEmpty(SelectedTable) || !_mappings.ContainsKey(SelectedTable))
            { MessageBox.Show("请选择表并确保已有映射。"); return; }

            var dlg = new SaveFileDialog { Filter = "映射定义 (*.json)|*.json|All files|*.*", FileName = $"{SelectedTable}_mapping.json" };
            if (dlg.ShowDialog() != true) return;

            try
            {
                _mappingService.SaveMapping(dlg.FileName, _mappings[SelectedTable]);
                Log += $"已保存映射到：{dlg.FileName}{Environment.NewLine}";
            }
            catch (Exception ex)
            {
                MessageBox.Show("保存映射失败：" + ex.Message);
            }
        }
    }
}