using AccessToExcel.Models;
using System;
using System.Collections.ObjectModel;
using System.Collections.Specialized;
using System.Linq;
using System.Windows;
using System.Windows.Input;
using System.Collections.Generic;

namespace AccessToExcel.ViewModels
{
    public class MappingViewModel : ObservableObject
    {
        public MappingDefinition Mapping { get; private set; }
        public string TableName => Mapping.TableName;

        public ObservableCollection<ColumnSchema> SourceColumns { get; } = new();
        public ObservableCollection<MappingRule> Rules { get; } = new();

        private MappingRule? _selectedRule;
        public MappingRule? SelectedRule
        {
            get => _selectedRule;
            set { SetProperty(ref _selectedRule, value); UpdateCommandStates(); }
        }

        public event EventHandler<bool>? RequestClose;

        public MappingViewModel()
        {
            Mapping = new MappingDefinition { TableName = "DesignTable" };
            SourceColumns.Add(new ColumnSchema { Index = 1, Name = "Field1", DataType = "Text" });
            SourceColumns.Add(new ColumnSchema { Index = 2, Name = "Field2", DataType = "Double" });

            Rules.Add(new MappingRule { TargetColumn = "Col1", RuleType = RuleType.SourceField, SourceColumn = "Field1" });
            Rules.Add(new MappingRule { TargetColumn = "Col2", RuleType = RuleType.SourceField, SourceColumn = "Field2" });

            InitializeCommands();
            Rules.CollectionChanged += Rules_CollectionChanged;
            SelectedRule = Rules.FirstOrDefault();
            UpdateCommandStates();
        }

        public MappingViewModel(MappingDefinition mapping, List<ColumnSchema> sourceCols)
        {
            Mapping = mapping ?? new MappingDefinition();
            foreach (var c in sourceCols) SourceColumns.Add(c);
            foreach (var r in mapping.Rules) Rules.Add(r);

            InitializeCommands();
            Rules.CollectionChanged += Rules_CollectionChanged;
            SelectedRule = Rules.FirstOrDefault();
            UpdateCommandStates();
        }

        private void InitializeCommands()
        {
            AddRuleCommand = new RelayCommand(AddRule);
            RemoveRuleCommand = new RelayCommand(RemoveRule, () => SelectedRule != null);
            MoveUpCommand = new RelayCommand(MoveUp, () => SelectedRule != null && Rules.IndexOf(SelectedRule) > 0);
            MoveDownCommand = new RelayCommand(MoveDown, () => SelectedRule != null && Rules.IndexOf(SelectedRule) < Rules.Count - 1);
            ClearAllCommand = new RelayCommand(ClearAllRules, () => Rules.Count > 0);
            SaveCommand = new RelayCommand(Save);
            CancelCommand = new RelayCommand(Cancel);
            CreateTargetFromSourceCommand = new RelayCommand(CreateTargetFromSource);
        }

        public ICommand AddRuleCommand { get; private set; } = null!;
        public ICommand RemoveRuleCommand { get; private set; } = null!;
        public ICommand MoveUpCommand { get; private set; } = null!;
        public ICommand MoveDownCommand { get; private set; } = null!;
        public ICommand ClearAllCommand { get; private set; } = null!;
        public ICommand SaveCommand { get; private set; } = null!;
        public ICommand CancelCommand { get; private set; } = null!;
        public ICommand CreateTargetFromSourceCommand { get; private set; } = null!;

        private void Rules_CollectionChanged(object? sender, NotifyCollectionChangedEventArgs e)
        {
            UpdateCommandStates();
        }

        private void UpdateCommandStates()
        {
            (RemoveRuleCommand as RelayCommand)?.RaiseCanExecuteChanged();
            (MoveUpCommand as RelayCommand)?.RaiseCanExecuteChanged();
            (MoveDownCommand as RelayCommand)?.RaiseCanExecuteChanged();
            (ClearAllCommand as RelayCommand)?.RaiseCanExecuteChanged();
        }

        private void AddRule()
        {
            var newRule = new MappingRule
            {
                TargetColumn = "NewColumn",
                RuleType = RuleType.SourceField,
                SourceColumn = SourceColumns.FirstOrDefault()?.Name,
                DefaultValue = ""
            };
            Rules.Add(newRule);
            SelectedRule = newRule;
        }

        private void RemoveRule()
        {
            if (SelectedRule == null) return;
            int idx = Rules.IndexOf(SelectedRule);
            if (idx < 0) return;

            Rules.RemoveAt(idx);
            SelectedRule = Rules.Count == 0 ? null : Rules[Math.Max(0, idx - 1)];
            UpdateCommandStates();
        }

        private void MoveUp()
        {
            if (SelectedRule == null) return;
            int idx = Rules.IndexOf(SelectedRule);
            if (idx <= 0) return;
            Rules.Move(idx, idx - 1);
            SelectedRule = Rules[idx - 1];
        }

        private void MoveDown()
        {
            if (SelectedRule == null) return;
            int idx = Rules.IndexOf(SelectedRule);
            if (idx < 0 || idx >= Rules.Count - 1) return;
            Rules.Move(idx, idx + 1);
            SelectedRule = Rules[idx + 1];
        }

        private void ClearAllRules()
        {
            if (Rules.Count == 0) return;
            var res = MessageBox.Show("确定要清空当前所有映射规则吗？此操作不可撤销。", "确认清空", MessageBoxButton.YesNo, MessageBoxImage.Warning);
            if (res != MessageBoxResult.Yes) return;

            Rules.Clear();
            SelectedRule = null;
            UpdateCommandStates();
        }

        private void Save()
        {
            if (Rules.Count == 0)
            {
                if (MessageBox.Show("没有配置任何目标列，确定保存？", "确认", MessageBoxButton.YesNo) != MessageBoxResult.Yes) return;
            }
            Mapping.Rules = Rules.ToList();
            RequestClose?.Invoke(this, true);
        }

        private void Cancel() => RequestClose?.Invoke(this, false);

        // 快速创建：每个源字段生成一个目标列（SourceField 规则）
        private void CreateTargetFromSource()
        {
            Rules.Clear();
            foreach (var s in SourceColumns)
            {
                Rules.Add(new MappingRule
                {
                    TargetColumn = s.Name,
                    RuleType = RuleType.SourceField,
                    SourceColumn = s.Name,
                    DefaultValue = ""
                });
            }
            SelectedRule = Rules.FirstOrDefault();
            UpdateCommandStates();
        }
    }
}