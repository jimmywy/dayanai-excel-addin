using System;
using System.Collections.Generic;

namespace DataPrism.ExcelAddin
{
    public enum FieldSemanticRole
    {
        Dimension,
        Measure,
        Identifier
    }

    public enum AggKind
    {
        SUM,
        AVG,
        COUNT,
        COUNT_DISTINCT,
        MIN,
        MAX
    }

    public enum DynamicCalcKind
    {
        None,
        PctOfColTotal,
        RankDesc,
        RunningSum,
        NormalizeFirstRow100
    }

    public enum ZeroSuppressionMode
    {
        None,
        RowsOnly,
        RowsAndCols
    }

    public enum MemberDisplayMode
    {
        TextOnly,
        KeyOnly,
        KeyAndText,
        TextAndKey
    }

    public enum WorkStatusState
    {
        Draft,
        Submitted,
        Approved
    }

    public enum CalcOperator
    {
        Subtract,
        Add,
        Multiply,
        Divide,
        PctVariance
    }

    public enum MeasureFilterOp
    {
        TopN,
        BottomN,
        GreaterOrEqual,
        LessOrEqual
    }

    public enum ReportThemeStyle
    {
        ClassicBlue,
        EmeraldFinance,
        MinimalAudit
    }

    [Serializable]
    public class DataColumnDef
    {
        public string Key { get; set; }
        public string DisplayName { get; set; }
        public FieldSemanticRole Role { get; set; }
        public bool IsDate { get; set; }
        public bool IsPercent { get; set; }
        public string CodeColumnKey { get; set; }
        public string ParentHierarchyKey { get; set; }
        public string ChildHierarchyKey { get; set; }
        public string GovernanceNote { get; set; }
        public string SourceTableOrFile { get; set; }
        public string SourceColumnName { get; set; }
        public string SqlExpression { get; set; }
        public string FormulaExpression { get; set; }
        public string LogicDescription { get; set; }

        public DataColumnDef Clone()
        {
            return (DataColumnDef)this.MemberwiseClone();
        }
    }

    [Serializable]
    public class AnalysisDataset
    {
        public string DatasetId { get; set; }
        public string Name { get; set; }
        public string SourceType { get; set; } // BUILTIN, LOCAL_EXCEL, MYSQL, SQLITE
        public string OriginSourceSheetName { get; set; } // When sourced from a live sheet in ActiveWorkbook
        public string SourceFilePath { get; set; }
        public string SourceSheetName { get; set; }
        public string SqliteTableName { get; set; }
        public string MysqlDatabase { get; set; }
        public string MysqlObjectName { get; set; }
        public bool IsTruncated { get; set; }
        public int SourceRowLimit { get; set; }
        public string TruncatedMessage { get; set; }
        public string Description { get; set; }
        public List<DataColumnDef> Columns { get; set; }
        public List<Dictionary<string, object>> Rows { get; set; }
        public List<string> GovernanceLogs { get; set; }
        public DateTime LoadedAt { get; set; }

        public AnalysisDataset()
        {
            Columns = new List<DataColumnDef>();
            Rows = new List<Dictionary<string, object>>();
            GovernanceLogs = new List<string>();
            LoadedAt = DateTime.Now;
        }

        public DataColumnDef FindColumn(string key)
        {
            if (string.IsNullOrEmpty(key)) return null;
            for (int i = 0; i < Columns.Count; i++)
            {
                if (string.Equals(Columns[i].Key, key, StringComparison.OrdinalIgnoreCase))
                    return Columns[i];
            }
            for (int i = 0; i < Columns.Count; i++)
            {
                if (string.Equals(Columns[i].DisplayName, key, StringComparison.OrdinalIgnoreCase) ||
                    string.Equals(Columns[i].SourceColumnName, key, StringComparison.OrdinalIgnoreCase))
                    return Columns[i];
            }
            return null;
        }
    }

    [Serializable]
    public class SelectedMeasureItem
    {
        public string FieldKey { get; set; }
        public string Label { get; set; }
        public AggKind Aggregation { get; set; }
        public bool IsCustomCalc { get; set; }
        public CustomCalculatedMeasure CustomCalc { get; set; }

        public SelectedMeasureItem Clone()
        {
            SelectedMeasureItem copy = (SelectedMeasureItem)this.MemberwiseClone();
            if (CustomCalc != null)
            {
                copy.CustomCalc = CustomCalc.Clone();
            }
            return copy;
        }
    }

    [Serializable]
    public class CustomCalculatedMeasure
    {
        public string Id { get; set; }
        public string Name { get; set; }
        public string LeftMeasureKey { get; set; }
        public AggKind LeftAgg { get; set; }
        public string RightMeasureKey { get; set; }
        public AggKind RightAgg { get; set; }
        public bool UseConstantRight { get; set; }
        public double ConstantRight { get; set; }
        public CalcOperator Operator { get; set; }

        public CustomCalculatedMeasure()
        {
            LeftAgg = AggKind.SUM;
            RightAgg = AggKind.SUM;
        }

        public CustomCalculatedMeasure Clone()
        {
            return (CustomCalculatedMeasure)this.MemberwiseClone();
        }
    }

    [Serializable]
    public class MeasureFilterRule
    {
        public string MeasureKey { get; set; }
        public MeasureFilterOp Operator { get; set; }
        public double Value { get; set; }

        public MeasureFilterRule Clone()
        {
            return (MeasureFilterRule)this.MemberwiseClone();
        }
    }

    [Serializable]
    public class AlertThresholdRule
    {
        public bool Enabled { get; set; }
        public string Name { get; set; }
        public string MeasureKey { get; set; }
        public double BadBelowValue { get; set; }
        public double GoodAboveValue { get; set; }

        public AlertThresholdRule Clone()
        {
            return (AlertThresholdRule)this.MemberwiseClone();
        }
    }

    [Serializable]
    public class PromptVariableSet
    {
        public string RegionFilter { get; set; }
        public string PeriodFrom { get; set; }
        public string PeriodTo { get; set; }
        public double CurrencyFactor { get; set; }
        public string CurrencyLabel { get; set; }
        public double MinAmountThreshold { get; set; }

        public PromptVariableSet()
        {
            RegionFilter = "ALL";
            PeriodFrom = "";
            PeriodTo = "";
            CurrencyFactor = 1.0;
            CurrencyLabel = "CNY (×1.00)";
            MinAmountThreshold = 0.0;
        }

        public PromptVariableSet Clone()
        {
            return (PromptVariableSet)this.MemberwiseClone();
        }
    }

    [Serializable]
    public class SavedPromptVariant
    {
        public string Name { get; set; }
        public PromptVariableSet Variables { get; set; }
        public string SavedAt { get; set; }
    }

    [Serializable]
    public class SemanticCommentEntry
    {
        public string SemanticKey { get; set; }
        public string DatasetId { get; set; }
        public string RowKey { get; set; }
        public string ColKey { get; set; }
        public string MeasureKey { get; set; }
        public string Author { get; set; }
        public string UpdatedAt { get; set; }
        public string Text { get; set; }
    }

    [Serializable]
    public class LayoutSnapshot
    {
        public bool IsDetailMode { get; set; }
        public List<string> RowDimensions { get; set; }
        public List<string> ColDimensions { get; set; }
        public List<SelectedMeasureItem> Measures { get; set; }
        public Dictionary<string, HashSet<string>> AllowedMembersByField { get; set; }
        public Dictionary<string, HashSet<string>> ExcludedMembersByField { get; set; }
        public MeasureFilterRule MeasureFilter { get; set; }
        public string SortTargetKey { get; set; }
        public string SortColTupleKey { get; set; }
        public bool SortAscending { get; set; }
        public bool SortBreakHierarchy { get; set; }
        public DynamicCalcKind DynamicCalc { get; set; }
        public MemberDisplayMode MemberDisplay { get; set; }
        public int DecimalPlaces { get; set; }
        public string NumberFormatKind { get; set; } // STANDARD, CURRENCY, PERCENT
        public double ScalingDivisor { get; set; } // 1, 1000, 10000
        public bool ShowGrandTotalRow { get; set; }
        public bool ShowRowTotalCol { get; set; }
        public bool TotalsAtTop { get; set; }
        public bool HideSingleMemberSubtotals { get; set; }
        public bool CompactHierarchyInRows { get; set; }
        public ZeroSuppressionMode SuppressZeros { get; set; }
        public AlertThresholdRule ExceptionRule { get; set; }
        public bool ShowActiveFilterBanner { get; set; }
        public ReportThemeStyle Theme { get; set; }
        public PromptVariableSet Prompts { get; set; }

        public LayoutSnapshot()
        {
            IsDetailMode = false;
            RowDimensions = new List<string>();
            ColDimensions = new List<string>();
            Measures = new List<SelectedMeasureItem>();
            AllowedMembersByField = new Dictionary<string, HashSet<string>>(StringComparer.OrdinalIgnoreCase);
            ExcludedMembersByField = new Dictionary<string, HashSet<string>>(StringComparer.OrdinalIgnoreCase);
            SortTargetKey = "";
            SortColTupleKey = "";
            SortAscending = false;
            SortBreakHierarchy = false;
            DynamicCalc = DynamicCalcKind.None;
            MemberDisplay = MemberDisplayMode.TextOnly;
            DecimalPlaces = 2;
            NumberFormatKind = "STANDARD";
            ScalingDivisor = 1.0;
            ShowGrandTotalRow = true;
            ShowRowTotalCol = true;
            TotalsAtTop = false;
            HideSingleMemberSubtotals = false;
            CompactHierarchyInRows = false;
            SuppressZeros = ZeroSuppressionMode.None;
            ExceptionRule = null;
            ShowActiveFilterBanner = true;
            Theme = ReportThemeStyle.ClassicBlue;
            Prompts = new PromptVariableSet();
        }

        public LayoutSnapshot Clone()
        {
            LayoutSnapshot s = new LayoutSnapshot();
            s.IsDetailMode = IsDetailMode;
            s.RowDimensions = new List<string>(RowDimensions);
            s.ColDimensions = new List<string>(ColDimensions);
            for (int i = 0; i < Measures.Count; i++)
            {
                s.Measures.Add(Measures[i].Clone());
            }
            foreach (KeyValuePair<string, HashSet<string>> kv in AllowedMembersByField)
            {
                s.AllowedMembersByField[kv.Key] = new HashSet<string>(kv.Value, StringComparer.OrdinalIgnoreCase);
            }
            foreach (KeyValuePair<string, HashSet<string>> kv in ExcludedMembersByField)
            {
                s.ExcludedMembersByField[kv.Key] = new HashSet<string>(kv.Value, StringComparer.OrdinalIgnoreCase);
            }
            if (MeasureFilter != null) s.MeasureFilter = MeasureFilter.Clone();
            s.SortTargetKey = SortTargetKey;
            s.SortColTupleKey = SortColTupleKey;
            s.SortAscending = SortAscending;
            s.SortBreakHierarchy = SortBreakHierarchy;
            s.DynamicCalc = DynamicCalc;
            s.MemberDisplay = MemberDisplay;
            s.DecimalPlaces = DecimalPlaces;
            s.NumberFormatKind = NumberFormatKind;
            s.ScalingDivisor = ScalingDivisor;
            s.ShowGrandTotalRow = ShowGrandTotalRow;
            s.ShowRowTotalCol = ShowRowTotalCol;
            s.TotalsAtTop = TotalsAtTop;
            s.HideSingleMemberSubtotals = HideSingleMemberSubtotals;
            s.CompactHierarchyInRows = CompactHierarchyInRows;
            s.SuppressZeros = SuppressZeros;
            if (ExceptionRule != null) s.ExceptionRule = ExceptionRule.Clone();
            s.ShowActiveFilterBanner = ShowActiveFilterBanner;
            s.Theme = Theme;
            s.Prompts = Prompts != null ? Prompts.Clone() : new PromptVariableSet();
            return s;
        }
    }

    public enum RenderedCellRole
    {
        TitleOrInfo,
        RowDimHeader,
        ColDimHeader,
        MeasureHeader,
        RowMember,
        ColMember,
        DataCell,
        RowTotalCell,
        ColTotalCell,
        GrandTotalCell
    }

    public class CellSemanticMeta
    {
        public string AddressA1 { get; set; }
        public int SheetRow { get; set; } // 1-based Excel row
        public int SheetCol { get; set; } // 1-based Excel col
        public RenderedCellRole CellRole { get; set; }
        public string DimensionKey { get; set; }
        public string MemberRawValue { get; set; }
        public string RowTupleKey { get; set; }
        public string ColTupleKey { get; set; }
        public Dictionary<string, string> DimensionFilterContext { get; set; }
        public string MeasureKey { get; set; }
        public string MeasureLabel { get; set; }
        public double NumericValue { get; set; }
        public string SemanticIntersectionKey { get; set; }
        public bool IsSystemLogicTooltip { get; set; }

        public CellSemanticMeta()
        {
            DimensionFilterContext = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        }
    }

    public class SheetReportBinding
    {
        public string WorkbookSessionId { get; set; }
        public string SheetName { get; set; }
        public string SheetCodeName { get; set; }
        public string DatasetId { get; set; }
        public LayoutSnapshot InitialLayout { get; set; }
        public LayoutSnapshot CurrentLayout { get; set; }
        public Stack<LayoutSnapshot> UndoStack { get; set; }
        public Stack<LayoutSnapshot> RedoStack { get; set; }
        public bool PauseRefresh { get; set; }
        public bool PlanningEditMode { get; set; }
        public WorkStatusState WorkStatus { get; set; }
        public HashSet<string> LockedSemanticKeys { get; set; }
        public Dictionary<string, double> UnsavedPlanningDeltaBySemanticKey { get; set; }
        public Dictionary<string, double> SavedPlanningDeltaBySemanticKey { get; set; }
        public Dictionary<string, CellSemanticMeta> RenderedCellsByA1 { get; set; }
        public HashSet<string> SystemLogicCommentCells { get; set; }
        public int LastStartRow { get; set; }
        public int LastEndRow { get; set; }
        public int LastEndCol { get; set; }
        public int InitialPassiveEndRow { get; set; }
        public int InitialPassiveEndCol { get; set; }
        public DateTime LastRefreshedAt { get; set; }
        public bool IsPassiveDetailBinding { get; set; }
        public string PassiveSignature { get; set; }

        public SheetReportBinding()
        {
            CurrentLayout = new LayoutSnapshot();
            UndoStack = new Stack<LayoutSnapshot>();
            RedoStack = new Stack<LayoutSnapshot>();
            PauseRefresh = false;
            PlanningEditMode = false;
            WorkStatus = WorkStatusState.Draft;
            LockedSemanticKeys = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            UnsavedPlanningDeltaBySemanticKey = new Dictionary<string, double>(StringComparer.OrdinalIgnoreCase);
            SavedPlanningDeltaBySemanticKey = new Dictionary<string, double>(StringComparer.OrdinalIgnoreCase);
            RenderedCellsByA1 = new Dictionary<string, CellSemanticMeta>(StringComparer.OrdinalIgnoreCase);
            SystemLogicCommentCells = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            LastStartRow = 1;
            LastEndRow = 1;
            LastEndCol = 1;
            LastRefreshedAt = DateTime.Now;
        }

        public void PushUndoSnapshot()
        {
            if (UndoStack.Count >= 30)
            {
                LayoutSnapshot[] arr = UndoStack.ToArray();
                UndoStack.Clear();
                for (int i = Math.Min(arr.Length - 1, 28); i >= 0; i--)
                {
                    UndoStack.Push(arr[i]);
                }
            }
            UndoStack.Push(CurrentLayout.Clone());
            RedoStack.Clear();
        }
    }

    public class SystemLogMessage
    {
        public DateTime Timestamp { get; set; }
        public string Level { get; set; } // INFO, WARN, SUCCESS, ERROR
        public string Category { get; set; }
        public string Message { get; set; }
    }
}
