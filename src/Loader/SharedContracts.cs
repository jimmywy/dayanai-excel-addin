using System;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using Microsoft.Office.Core;
using Excel = Microsoft.Office.Interop.Excel;

namespace DataPrism.ExcelAddin
{
    [ComVisible(true)]
    [Guid("3A7C9E12-6B4D-4F81-9E25-8D1A4C6B2E90")]
    public interface IDataPrismAutomation
    {
        string GetMachineFingerprintId();
        string GetLicenseStatusReport();
        string ActivateMonthlyKey(string licenseKey);

        string GetHealthSummary();
        string InsertBuiltinSalesBudgetReport();
        string CreateAndGovernMessyDemoSheet();
        string ImportExternalFileToReport(string filePath);
        string SwapAxesActiveReport();
        string UndoActiveReport();
        string RedoActiveReport();
        string ExpandHierarchyActiveReport();
        string CollapseHierarchyActiveReport();
        string AddVarianceCalculationColumn();
        string AddSemanticCommentAtCell(string addressA1, string text);
        string SaveAllComments();
        string EnablePlanningChangeMode(bool enable);
        string ToggleLockAtCell(string addressA1);
        string RecalculatePlanningOnActiveSheet();
        string SavePlanningDataOnActiveSheet();
        string SetWorkStatusOnActiveSheet(string statusName);
        void ToggleTaskPane(bool visible);
        void ShowTaskPaneTab(int tabIndex);
        bool IsTaskPaneVisible();
        bool GetFieldDescriptionsEnabled();
        void SetFieldDescriptionsEnabled(bool enabled);
        string MoveOrDropField(string fieldKey, string targetAxis, int insertIndex);
        string GetFieldHoverExplanation(string fieldKey, bool isMeasure);
        string GetCellHoverTooltipText(string addressA1);

        // Cross-Sheet & AI Office Automation API
        string GenerateCrossSheetDemoWorkbook();
        string ExecuteCrossSheetLookup(string targetSheet, string targetKeyHeader, string sourceSheet, string sourceKeyHeader, string returnHeadersCsv, bool asFormula);
        string ConsolidateMultipleSheets(string sheetNamesCsv, string outputSheetName, bool bindOlap);
        string ReconcileTwoSheets(string sheetAName, string sheetBName, string keyHeader, string compareMeasureHeader);
        string GenerateAiFormulaFromPrompt(string naturalPrompt, string targetCellA1, bool fillDownColumn);
        string DiagnoseAndFixSheetFormulaErrors(bool autoWrapIfError);
        string GenerateAiExecutiveInsightDashboard();
        string BroadcastActiveFiltersToAllSheets();
        string GenerateWorkbookTocSheet();
        string ExecuteAiCopilotPrompt(string userPrompt);

        // Multi-Dimensional Navigation & Reversible Cancel API
        string KeepSelectedMemberAtCell(string addressA1, bool removeDimFromAxis);
        string ExcludeSelectedMemberAtCell(string addressA1);
        string RemoveFilterForDimension(string dimKeyOrCellA1);
        string ClearAllFiltersAndConditions();
        string BackToInitialState();
        string SetZeroSuppression(string mode);
        string ApplyConditionTopN(int topN, bool isBottom);
        string ApplyAlertRule(double badBelow, double goodAbove, bool enable);
        string TestAiApiConnection();
        string RunAiAgentTask(string userInstruction);
        string GetTaskPaneFieldsSummary();
        string ConnectMysqlAndLoadReport(string host, int port, string user, string password, string database, string objectName);
        string ExportActiveReportToFile(string outputPath);
        string AnalyzeSqlCheckpointsJson(string sql);
        string ExecuteSqlAtPositionJson(string sql, int caretOffset, string engineMode, string targetDbOrPath, int maxRows);
        string OpenSqlDebuggerWithSql(string initialSql);
    }

    public interface ICoreEngineBridge
    {
        void InitializeHost(Excel.Application excelApp, IRibbonUI ribbon);
        void ShutdownHost();
        void SetRibbon(IRibbonUI ribbon);
        void MountTaskPaneUI(Control hostContainer, int selectTabIndex);
        Bitmap GetRibbonIcon(string controlId);
        bool GetPauseRefreshPressed();
        bool GetFieldDescriptionsEnabled();
        void SetFieldDescriptionsEnabled(bool enabled);
        string MoveOrDropField(string fieldKey, string targetAxis, int insertIndex);
        void DispatchRibbonAction(string controlId, bool togglePressed, bool isToggle);

        string GetCoreHealthSummary();
        string InsertBuiltinSalesBudgetReport();
        string CreateAndGovernMessyDemoSheet();
        string ImportExternalFileToReport(string filePath);
        string SwapAxesActiveReport();
        string UndoActiveReport();
        string RedoActiveReport();
        string ExpandHierarchyActiveReport();
        string CollapseHierarchyActiveReport();
        string AddVarianceCalculationColumn();
        string AddSemanticCommentAtCell(string addressA1, string text);
        string SaveAllComments();
        string EnablePlanningChangeMode(bool enable);
        string ToggleLockAtCell(string addressA1);
        string RecalculatePlanningOnActiveSheet();
        string SavePlanningDataOnActiveSheet();
        string SetWorkStatusOnActiveSheet(string statusName);
        string GetFieldHoverExplanation(string fieldKey, bool isMeasure);
        string GetCellHoverTooltipText(string addressA1);

        string GenerateCrossSheetDemoWorkbook();
        string ExecuteCrossSheetLookup(string targetSheet, string targetKeyHeader, string sourceSheet, string sourceKeyHeader, string returnHeadersCsv, bool asFormula);
        string ConsolidateMultipleSheets(string sheetNamesCsv, string outputSheetName, bool bindOlap);
        string ReconcileTwoSheets(string sheetAName, string sheetBName, string keyHeader, string compareMeasureHeader);
        string GenerateAiFormulaFromPrompt(string naturalPrompt, string targetCellA1, bool fillDownColumn);
        string DiagnoseAndFixSheetFormulaErrors(bool autoWrapIfError);
        string GenerateAiExecutiveInsightDashboard();
        string BroadcastActiveFiltersToAllSheets();
        string GenerateWorkbookTocSheet();
        string ExecuteAiCopilotPrompt(string userPrompt);

        // Multi-Dimensional Navigation & Reversible Cancel API
        string KeepSelectedMemberAtCell(string addressA1, bool removeDimFromAxis);
        string ExcludeSelectedMemberAtCell(string addressA1);
        string RemoveFilterForDimension(string dimKeyOrCellA1);
        string ClearAllFiltersAndConditions();
        string BackToInitialState();
        string SetZeroSuppression(string mode);
        string ApplyConditionTopN(int topN, bool isBottom);
        string ApplyAlertRule(double badBelow, double goodAbove, bool enable);
        string TestAiApiConnection();
        string RunAiAgentTask(string userInstruction);
        string GetTaskPaneFieldsSummary();
        string ConnectMysqlAndLoadReport(string host, int port, string user, string password, string database, string objectName);
        string ExportActiveReportToFile(string outputPath);
        string AnalyzeSqlCheckpointsJson(string sql);
        string ExecuteSqlAtPositionJson(string sql, int caretOffset, string engineMode, string targetDbOrPath, int maxRows);
        string OpenSqlDebuggerWithSql(string initialSql);
    }
}
